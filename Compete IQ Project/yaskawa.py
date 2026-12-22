#!/usr/bin/env python3
"""
YASKAWA FULL AUTO PRODUCT DOCUMENT SCRAPER - INLINE FIX
================================

Reads Yaskawa rows from:
    Asset Product List.xlsx

Target folders:
    Datasheet
    Manual
    Brochure
    Catalogue

Official source strategy:
    Exact Yaskawa product page
        -> Documents
        -> Core Manuals
        -> Manuals - All
        -> Specification Guides
        -> Sales Literature

The scraper follows those product-specific Yaskawa sections and downloads the
PRIMARY English PDF for each matching document number from Yaskawa's official:
    /delegate/getAttachment?cmd=documents&documentId=...

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Yaskawa\\
    <Product Name>\\
        Datasheet\\
        Manual\\
        Brochure\\
        Catalogue\\

Local names:
    Datasheet 1.pdf
    Manual 1.pdf
    Brochure 1.pdf
    Catalogue 1.pdf

Accuracy rules:
    - product page is the source of truth
    - English documents only
    - exact product/family match required in title/document number
    - reject generic accessories, transition guides, software manuals,
      certificates, drawings, success stories, training, etc.
    - on rows with multiple files, only the primary file matching the row's
      document number is downloaded
    - exact content duplicates are removed by SHA-256
    - per-product manifest supports resume

Install:
    python -m pip install pandas openpyxl playwright
    python -m playwright install chromium

Run:
    python yaskawa_fixed.py
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import time
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import (
    parse_qs,
    quote,
    unquote,
    urljoin,
    urlparse,
)

import pandas as pd
from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError,
)


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR = "Yaskawa"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)
COMPETITOR_FOLDER = "Yaskawa"

RESULTS_FILE = BASE_DIR / "yaskawa_auto_results.xlsx"
ERROR_LOG = BASE_DIR / "yaskawa_auto_errors.log"
DEBUG_FOLDER = BASE_DIR / "yaskawa_auto_debug"

# Test first 5 products. Change to None after checking accuracy.
TEST_LIMIT = None

# Optional one-product test:
# ONLY_PRODUCT = "GA800"
ONLY_PRODUCT = None

HEADLESS = True
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
DOWNLOAD_TIMEOUT_MS = 180000
PRODUCT_DELAY_SECONDS = 1.0
DOWNLOAD_DELAY_SECONDS = 0.10

MAX_SECTION_PAGES = 30
MAX_FILE_MB = 400

CATEGORIES = (
    "Datasheet",
    "Manual",
    "Brochure",
    "Catalogue",
)

RESULT_COLUMNS = [
    "Competitor",
    "Product Name",
    "Datasheet",
    "Manual",
    "Brochure",
    "Catalogue",
    "Total",
    "Status",
    "Remarks",
]

TARGET_SECTION_NAMES = (
    "Core Manuals",
    "Manuals - All",
    "Specification Guides",
    "Sales Literature",
)


# ============================================================
# FILTER RULES
# ============================================================

DATASHEET_TERMS = (
    "data sheet",
    "datasheet",
    "specification guide",
    "specifications guide",
    "specification sheet",
    "technical data",
)

CATALOGUE_TERMS = (
    "catalog",
    "catalogue",
    "selection guide",
    "selection - design guide",
)

BROCHURE_TERMS = (
    "brochure",
    "flyer",
    "cut sheet",
    "product profile",
    "product overview",
)

MANUAL_TERMS = (
    "manual",
    "technical reference",
    "programming",
    "installation and primary operation",
    "installation",
    "primary operation",
    "maintenance and troubleshooting",
    "maintenance",
    "troubleshooting",
    "quick setup",
    "quick reference",
    "user guide",
    "operating",
)

NON_TARGET_TERMS = (
    "transition guide",
    "custom software",
    "drive software",
    "software supplement",
    "application software",
    "application custom",
    "option installation",
    "option manual",
    "fan replacement",
    "replacement procedure",
    "back-up capacitor",
    "backup capacitor",
    "arc flash",
    "ppe manual",
    "communication option",
    "network option",
    "success story",
    "case study",
    "training",
    "certificate",
    "certification",
    "declaration",
    "drawing",
    "mechanical submittal",
    "photo",
    "video",
)


# ============================================================
# BASIC HELPERS
# ============================================================

def clean_name(value: str) -> str:
    value = str(value or "").strip()
    value = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        value,
    )
    return value.rstrip(". ")[:160]


def normalize_space(value) -> str:
    return re.sub(
        r"\s+",
        " ",
        str(value or ""),
    ).strip()


def normalized(value: str) -> str:
    return re.sub(
        r"[^a-z0-9]+",
        "",
        str(value or "").lower(),
    )


def log_error(message: str) -> None:
    stamp = time.strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    with open(
        ERROR_LOG,
        "a",
        encoding="utf-8",
    ) as file:
        file.write(
            f"[{stamp}] {message}\n"
        )


def is_yaskawa_url(url: str) -> bool:
    try:
        host = (
            urlparse(url).hostname
            or ""
        ).lower()
    except Exception:
        return False

    return (
        host == "yaskawa.com"
        or host.endswith(".yaskawa.com")
    )


def clean_url(
    raw_url: str,
    base: str = "",
) -> str:
    if not raw_url:
        return ""

    value = str(
        raw_url
    ).strip()

    if value.lower() in {
        "",
        "nan",
        "none",
        "#",
        "javascript:void(0)",
        "javascript:;",
    }:
        return ""

    try:
        url = urljoin(
            base,
            value,
        )

        parsed = urlparse(
            url
        )

        if parsed.scheme not in {
            "http",
            "https",
        }:
            return ""

        return url

    except Exception:
        return ""


def is_attachment_url(
    url: str,
) -> bool:
    if not url or not is_yaskawa_url(
        url
    ):
        return False

    parsed = urlparse(
        url
    )

    return (
        parsed.path.lower()
        ==
        "/delegate/getattachment"
        and
        "documents"
        in parse_qs(
            parsed.query
        ).get(
            "cmd",
            [],
        )
    )


# ============================================================
# PRODUCT MATCHING
# ============================================================

SPECIAL_ALIASES = {
    "U1000 (Matrix)": [
        "U1000",
        "U1000 Industrial Matrix",
    ],

    "U1000": [
        "U1000",
        "U1000 Industrial Matrix",
    ],

    "U1000 Industrial Configured": [
        "U1000 Industrial Configured",
        "U1000 Configured",
    ],

    "G7 Configured": [
        "G7 Configured",
    ],

    "FP605 Enclosed Configured": [
        "FP605 Enclosed Configured",
        "FP605 Configured",
    ],

    "FP605 Enclosed Bypass": [
        "FP605 Enclosed Bypass",
        "FP605 Bypass",
    ],

    "D1000 (regen)": [
        "D1000",
        "D1000 Regenerative Converter",
    ],

    "R1000 (regen)": [
        "R1000",
        "R1000 Regenerative Unit",
    ],

    "Z1000U": [
        "Z1000U",
        "Z1000U Matrix",
    ],

    "iQpump605": [
        "iQpump605",
        "iQpump 605",
    ],

    "iQpump1000": [
        "iQpump1000",
        "iQpump 1000",
    ],

    "iQpump Micro": [
        "iQpump Micro",
    ],

    "U1000 iQpump": [
        "U1000 iQpump",
    ],

    "MV1000 NEMA 3R": [
        "MV1000 NEMA 3R",
        "MV1000",
    ],
}


def product_aliases(
    product_name: str,
    product_url: str = "",
) -> list[str]:
    name = normalize_space(
        product_name
    )

    aliases = [
        name,
    ]

    aliases.extend(
        SPECIAL_ALIASES.get(
            name,
            [],
        )
    )

    # Remove explanatory parentheticals.
    stripped = re.sub(
        r"\s*\([^)]*\)\s*",
        " ",
        name,
    )

    stripped = normalize_space(
        stripped
    )

    if stripped:
        aliases.append(
            stripped
        )

    # Configured/enclosed suffixes should keep full name, but core drive token
    # is useful for exact document numbers such as TOE...GA800...
    model_tokens = re.findall(
        r"\b(?:"
        r"GA\d+[A-Z0-9-]*|"
        r"A\d{4}|"
        r"V\d{4}(?:-4X)?|"
        r"U\d{4}|"
        r"G7|"
        r"FP\d+|"
        r"P\d{4}|"
        r"D\d{4}|"
        r"R\d{4}|"
        r"HV\d+|"
        r"Z\d{4}U?|"
        r"L\d{4}[AE]?|"
        r"MV\d+"
        r")\b",
        name.upper(),
    )

    aliases.extend(
        model_tokens
    )

    # URL slug often contains the clearest model.
    if product_url:
        slug = unquote(
            urlparse(
                product_url
            ).path
        )

        slug_tokens = re.findall(
            r"(?:"
            r"ga\d+[a-z0-9-]*|"
            r"a1000|"
            r"v1000(?:-4x)?|"
            r"u1000|"
            r"g7|"
            r"fp605|"
            r"p1000|"
            r"d1000|"
            r"r1000|"
            r"hv600|"
            r"hv305|"
            r"z1000u?|"
            r"iqpump605|"
            r"iqpump1000|"
            r"iqpump-micro|"
            r"l1000[ae]|"
            r"mv1000"
            r")",
            slug,
            flags=re.IGNORECASE,
        )

        aliases.extend(
            token.replace(
                "-",
                " "
            )
            for token
            in slug_tokens
        )

    return list(
        dict.fromkeys(
            normalize_space(
                alias
            )
            for alias
            in aliases
            if normalize_space(
                alias
            )
        )
    )


def alias_regex(
    alias: str,
) -> re.Pattern:
    chunks = re.findall(
        r"[A-Za-z]+|\d+",
        alias,
    )

    if not chunks:
        return re.compile(
            r"a^"
        )

    body = r"[\s_/\-.]*".join(
        re.escape(
            chunk
        )
        for chunk
        in chunks
    )

    return re.compile(
        rf"(?<![A-Za-z0-9])"
        rf"{body}"
        rf"(?![A-Za-z0-9])",
        re.IGNORECASE,
    )


def text_matches_product(
    product_name: str,
    product_url: str,
    text: str,
) -> bool:
    value = str(
        text
        or ""
    )

    for alias in product_aliases(
        product_name,
        product_url,
    ):
        try:
            if alias_regex(
                alias
            ).search(
                value
            ):
                return True
        except Exception:
            continue

    return False


# ============================================================
# DOCUMENT PARSING / CLASSIFICATION
# ============================================================

DOCNUM_RE = re.compile(
    r"\b("
    r"(?:"
    r"[A-Z]{1,8}(?:[.-][A-Z0-9]+)+"
    r"|"
    r"[A-Z]{2,8}\d[A-Z0-9.-]*"
    r")"
    r")\b",
    re.IGNORECASE,
)


def docnum_from_row(
    row_text: str,
) -> str:
    """
    Prefer Yaskawa document-number patterns found near the beginning of the row.
    Examples:
        BL.GA800.01
        DT.GA800.01
        SL.GA800.01
        TOEPC71061737
        TOEPYAIGA8002
        SIEPC71061737
    """

    candidates = DOCNUM_RE.findall(
        row_text
    )

    ignore = {
        "ENGLISH",
        "INVERTER",
        "DRIVES",
        "MANUALS",
        "GUIDES",
    }

    for candidate in candidates:
        upper = candidate.upper()

        if upper in ignore:
            continue

        if (
            re.search(
                r"\d",
                upper,
            )
            and
            (
                "." in upper
                or
                upper.startswith(
                    (
                        "TOE",
                        "SIE",
                        "TM",
                        "BL",
                        "DT",
                        "FL",
                        "SL",
                        "SG",
                        "PL",
                        "EZZ",
                    )
                )
            )
        ):
            return candidate

    return ""


def category_from_text(
    title: str,
    row_text: str,
    section_name: str,
) -> str | None:
    title_lower = normalize_space(
        title
    ).lower()

    all_lower = normalize_space(
        f"{title} {row_text} {section_name}"
    ).lower()

    if any(
        term in title_lower
        for term in NON_TARGET_TERMS
    ):
        return None

    # Strong title rules first.
    if any(
        term in title_lower
        for term in DATASHEET_TERMS
    ):
        return "Datasheet"

    if any(
        term in title_lower
        for term in CATALOGUE_TERMS
    ):
        return "Catalogue"

    if any(
        term in title_lower
        for term in BROCHURE_TERMS
    ):
        return "Brochure"

    if any(
        term in title_lower
        for term in MANUAL_TERMS
    ):
        return "Manual"

    # Yaskawa metadata fallback.
    if (
        "doc subtype: data sheets"
        in all_lower
        or
        "data sheets"
        in all_lower
    ):
        return "Datasheet"

    if (
        "selection - design guides"
        in all_lower
        or
        "doc subtype: catalogs"
        in all_lower
    ):
        return "Catalogue"

    if (
        "brochures - bulletins"
        in all_lower
        or
        "flyer - cut sheets"
        in all_lower
    ):
        return "Brochure"

    if (
        "manuals - user guides"
        in all_lower
        and
        "software manuals"
        not in all_lower
    ):
        return "Manual"

    if section_name.casefold() in {
        "core manuals",
        "manuals - all",
    }:
        return "Manual"

    if section_name.casefold() == "specification guides":
        return "Datasheet"

    return None


def title_from_row(
    row_text: str,
    docnum: str,
) -> str:
    text = normalize_space(
        row_text
    )

    # Most Yaskawa rows begin:
    # "Title DOCNUM Image ... Rev Date:..."
    boundary = re.search(
        r"\b(?:Rev Date:|Description:)",
        text,
        re.IGNORECASE,
    )

    if boundary:
        text = text[
            :boundary.start()
        ]

    # Remove repeated generic UI noise.
    text = re.sub(
        r"\bImage\b",
        " ",
        text,
        flags=re.IGNORECASE,
    )

    text = re.sub(
        r"\b\d+(?:\.\d+)?"
        r"(?:KB|MB|GB)\b",
        " ",
        text,
        flags=re.IGNORECASE,
    )

    text = normalize_space(
        text
    )

    if docnum:
        match = re.search(
            re.escape(
                docnum
            ),
            text,
            re.IGNORECASE,
        )

        if match:
            left = normalize_space(
                text[
                    :match.start()
                ]
            )

            if left:
                return left

    return text[:280]


def row_is_english(
    row_text: str,
) -> bool:
    lower = row_text.lower()

    if "language:" not in lower:
        return True

    # Exact product sections are normally English; reject only when another
    # language is explicitly listed and English is absent.
    return (
        "language: english"
        in lower
        or
        re.search(
            r"language:\s*english\b",
            lower,
        )
        is not None
    )


# ============================================================
# DOCUMENT MODEL / STORE
# ============================================================

@dataclass
class YaskawaDocument:
    title: str
    document_number: str
    category: str
    url: str
    section: str
    context: str

    @property
    def identity(
        self,
    ) -> str:
        stable = (
            self.document_number.casefold()
            if self.document_number
            else self.url.casefold()
        )

        return hashlib.sha1(
            (
                self.category
                + "|"
                + stable
            ).encode(
                "utf-8"
            )
        ).hexdigest()


class DocumentStore:
    def __init__(
        self,
        product_name: str,
        product_url: str,
    ):
        self.product_name = product_name
        self.product_url = product_url
        self.documents: dict[
            str,
            YaskawaDocument
        ] = {}

    def add(
        self,
        title: str,
        document_number: str,
        category: str,
        url: str,
        section: str,
        context: str,
    ) -> None:
        if category not in CATEGORIES:
            return

        title = normalize_space(
            title
        )

        document_number = normalize_space(
            document_number
        )

        context = normalize_space(
            context
        )

        if not document_number:
            return

        if not row_is_english(
            context
        ):
            return

        # Product Line metadata is strongest when present.
        product_line = metadata_value(
            context,
            "Product Line",
        )

        if product_line:
            if not text_matches_product(
                self.product_name,
                self.product_url,
                (
                    f"{title} "
                    f"{product_line}"
                ),
            ):
                return
        else:
            # Exact product-page rows may use the core drive name instead of
            # the configured/enclosed marketing name, so aliases include both.
            if not text_matches_product(
                self.product_name,
                self.product_url,
                (
                    f"{title} "
                    f"{document_number}"
                ),
            ):
                return

        if not is_attachment_url(
            url
        ):
            url = build_primary_pdf_url(
                document_number
            )

        if not is_attachment_url(
            url
        ):
            return

        document = YaskawaDocument(
            title=title,
            document_number=document_number,
            category=category,
            url=url,
            section=section,
            context=context,
        )

        self.documents[
            document.identity
        ] = document

    def values(
        self,
    ) -> list[YaskawaDocument]:
        return list(
            self.documents.values()
        )


# ============================================================
# INLINE DOCUMENTS-TAB FIX
# ============================================================

def build_primary_pdf_url(
    document_number: str,
) -> str:
    document_number = normalize_space(
        document_number
    )

    if not document_number:
        return ""

    return (
        "https://www.yaskawa.com/"
        "delegate/getAttachment"
        "?cmd=documents"
        "&documentId="
        + quote(
            document_number,
            safe=".-_",
        )
        + "&documentName="
        + quote(
            document_number
            + ".pdf",
            safe=".-_",
        )
    )


def build_details_url(
    document_number: str,
) -> str:
    return (
        "https://www.yaskawa.com/"
        "downloads/search-index/details"
        "?docnum="
        + quote(
            document_number,
            safe=".-_",
        )
        + "&showType=details"
    )


def metadata_value(
    text: str,
    label: str,
) -> str:
    pattern = re.compile(
        rf"\\b{re.escape(label)}\\s*:\\s*"
        rf"(.+?)"
        rf"(?=\\s+(?:"
        rf"Rev Number|Language|Product Group|Product Line|"
        rf"Doc Type|Doc SubType|Description|Rev Date"
        rf")\\s*:|$)",
        re.IGNORECASE,
    )

    match = pattern.search(
        normalize_space(
            text
        )
    )

    return (
        normalize_space(
            match.group(1)
        )
        if match
        else ""
    )


def click_documents_tab(
    page,
) -> None:
    controls = page.get_by_text(
        re.compile(
            r"^Documents$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            controls.count(),
            20,
        )
    ):
        control = controls.nth(
            index
        )

        try:
            if not control.is_visible():
                continue

            control.scroll_into_view_if_needed(
                timeout=3500
            )

            control.click(
                force=True,
                timeout=3500,
            )

            page.wait_for_timeout(
                800
            )

            return

        except Exception:
            continue


def click_expand_all(
    page,
) -> None:
    controls = page.get_by_text(
        re.compile(
            r"^\\+?\\s*Expand All$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            controls.count(),
            20,
        )
    ):
        control = controls.nth(
            index
        )

        try:
            if not control.is_visible():
                continue

            control.scroll_into_view_if_needed(
                timeout=3500
            )

            control.click(
                force=True,
                timeout=3500,
            )

            page.wait_for_timeout(
                900
            )

            return

        except Exception:
            continue


def scroll_document_page(
    page,
) -> None:
    last_height = 0
    unchanged = 0

    for _ in range(
        24
    ):
        try:
            height = page.evaluate(
                "document.body.scrollHeight"
            )
        except Exception:
            height = 0

        if height == last_height:
            unchanged += 1
        else:
            unchanged = 0
            last_height = height

        try:
            page.mouse.wheel(
                0,
                800,
            )
        except Exception:
            pass

        page.wait_for_timeout(
            180
        )

        if unchanged >= 5:
            break


def extract_inline_blocks(
    page,
) -> list[dict]:
    """
    Read rendered Yaskawa rows directly from the Documents tab.

    IMPORTANT: no direct attachment URL is required here.
    """

    script = r"""
    () => {
        const selectors = [
            'tr',
            '[role="row"]',
            'li',
            '[class*="search" i]',
            '[class*="result" i]',
            '[class*="document" i]',
            '[class*="entry" i]',
            '[class*="item" i]'
        ];

        const output = [];
        const visited = new Set();

        for (const selector of selectors) {
            for (const node of document.querySelectorAll(selector)) {
                if (visited.has(node)) continue;
                visited.add(node);

                const text =
                    (node.innerText || '')
                    .replace(/\\s+/g, ' ')
                    .trim();

                if (
                    !text ||
                    text.length < 12 ||
                    text.length > 12000
                ) {
                    continue;
                }

                const hasDocNumber =
                    /\\b(?:SIE|TOE|TOB|TOEP|SIEP|TM|EZZ|UDA)[A-Z0-9._-]*\\d[A-Z0-9._-]*\\b/i.test(text)
                    ||
                    /\\b(?:BL|DT|FL|SL|SG|PL)\\.[A-Z0-9._-]+\\b/i.test(text);

                if (!hasDocNumber) continue;

                const hasRowSignal =
                    /Rev Date:/i.test(text)
                    ||
                    /Language:/i.test(text)
                    ||
                    /Doc Type:/i.test(text)
                    ||
                    /\\b\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)\\b/i.test(text);

                if (!hasRowSignal) continue;

                output.push({text});
            }
        }

        output.sort((a, b) => a.text.length - b.text.length);
        return output;
    }
    """

    try:
        value = page.evaluate(
            script
        )

        return (
            value
            if isinstance(
                value,
                list,
            )
            else []
        )

    except Exception:
        return []


def dedupe_inline_blocks(
    blocks: list[dict],
) -> list[dict]:
    best = {}

    for block in blocks:
        row_text = normalize_space(
            block.get(
                "text",
                "",
            )
        )

        docnum = docnum_from_row(
            row_text
        )

        if not docnum:
            continue

        key = normalized(
            docnum
        )

        existing = best.get(
            key
        )

        if (
            existing is None
            or
            len(row_text)
            <
            len(
                existing.get(
                    "text",
                    "",
                )
            )
        ):
            best[
                key
            ] = block

    return list(
        best.values()
    )


def collect_inline_documents(
    context,
    product_name: str,
    product_url: str,
    store,
) -> int:
    before = len(
        store.values()
    )

    page = context.new_page()

    try:
        print(
            "  Reading inline Yaskawa Documents tab..."
        )

        response = page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1400
        )

        if (
            response is not None
            and
            response.status >= 400
        ):
            return 0

        click_documents_tab(
            page
        )

        click_expand_all(
            page
        )

        scroll_document_page(
            page
        )

        # Try expanding per-row detail arrows/buttons so Product Line,
        # Language and Doc SubType become part of the rendered row text.
        try:
            controls = page.locator(
                "tr button, "
                "tr [role='button'], "
                "[class*='result' i] button, "
                "[class*='result' i] [role='button']"
            )

            for index in range(
                min(
                    controls.count(),
                    350,
                )
            ):
                control = controls.nth(
                    index
                )

                try:
                    if not control.is_visible():
                        continue

                    label = normalize_space(
                        (
                            control.get_attribute(
                                "aria-label"
                            )
                            or
                            ""
                        )
                        +
                        " "
                        +
                        (
                            control.get_attribute(
                                "title"
                            )
                            or
                            ""
                        )
                    ).lower()

                    if any(
                        bad in label
                        for bad in (
                            "sort",
                            "print",
                            "login",
                        )
                    ):
                        continue

                    control.click(
                        force=True,
                        timeout=650,
                    )

                except Exception:
                    continue

            page.wait_for_timeout(
                450
            )

        except Exception:
            pass

        blocks = dedupe_inline_blocks(
            extract_inline_blocks(
                page
            )
        )

        print(
            f"    Rendered document rows detected: "
            f"{len(blocks)}"
        )

        for block in blocks:
            row_text = normalize_space(
                block.get(
                    "text",
                    "",
                )
            )

            if not row_is_english(
                row_text
            ):
                continue

            docnum = docnum_from_row(
                row_text
            )

            if not docnum:
                continue

            title = title_from_row(
                row_text,
                docnum,
            )

            section_hint = ""

            for section_name in TARGET_SECTION_NAMES:
                if section_name.lower() in row_text.lower():
                    section_hint = section_name
                    break

            category = category_from_text(
                title,
                row_text,
                section_hint,
            )

            if category not in CATEGORIES:
                continue

            primary_url = build_primary_pdf_url(
                docnum
            )

            store.add(
                title=title,
                document_number=docnum,
                category=category,
                url=primary_url,
                section=(
                    section_hint
                    or
                    "Inline Documents"
                ),
                context=row_text,
            )

        return (
            len(
                store.values()
            )
            - before
        )

    except Exception as error:
        log_error(
            f"{product_name} | "
            f"{product_url} | "
            f"inline Documents | "
            f"{error}"
        )

        return 0

    finally:
        try:
            page.close()
        except Exception:
            pass


def resolve_primary_attachment(
    context,
    document_number: str,
) -> str:
    """
    Open Yaskawa's official Details page and choose ONLY the primary file
    whose documentId / filename matches the document number.
    """

    page = context.new_page()

    try:
        page.goto(
            build_details_url(
                document_number
            ),
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            700
        )

        anchors = page.locator(
            "a[href]"
        )

        for index in range(
            min(
                anchors.count(),
                2000,
            )
        ):
            anchor = anchors.nth(
                index
            )

            try:
                full_url = clean_url(
                    anchor.get_attribute(
                        "href"
                    ),
                    page.url,
                )

                if not is_attachment_url(
                    full_url
                ):
                    continue

                query = parse_qs(
                    urlparse(
                        full_url
                    ).query
                )

                document_id = (
                    query.get(
                        "documentId",
                        [""],
                    )[0]
                )

                document_name = (
                    query.get(
                        "documentName",
                        [""],
                    )[0]
                )

                if (
                    normalized(
                        document_id
                    )
                    ==
                    normalized(
                        document_number
                    )
                    or
                    normalized(
                        Path(
                            document_name
                        ).stem
                    )
                    ==
                    normalized(
                        document_number
                    )
                ):
                    return full_url

            except Exception:
                continue

        return ""

    except Exception:
        return ""

    finally:
        try:
            page.close()
        except Exception:
            pass

# ============================================================
# PRODUCT PAGE -> SECTION URL DISCOVERY
# ============================================================

def discover_section_urls(
    context,
    product_name: str,
    product_url: str,
) -> list[
    tuple[
        str,
        str,
    ]
]:
    page = context.new_page()

    output = []

    try:
        print(
            f"  Product page: "
            f"{product_url}"
        )

        response = page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1400
        )

        if (
            response is not None
            and
            response.status >= 400
        ):
            return []

        anchors = page.locator(
            "a[href]"
        )

        for index in range(
            min(
                anchors.count(),
                6000,
            )
        ):
            anchor = anchors.nth(
                index
            )

            try:
                text = normalize_space(
                    anchor.inner_text(
                        timeout=400
                    )
                )

                if text not in TARGET_SECTION_NAMES:
                    continue

                href = anchor.get_attribute(
                    "href"
                )

                full_url = clean_url(
                    href,
                    page.url,
                )

                if not is_yaskawa_url(
                    full_url
                ):
                    continue

                output.append(
                    (
                        text,
                        full_url,
                    )
                )

            except Exception:
                continue

        return list(
            dict.fromkeys(
                output
            )
        )

    except Exception as error:
        log_error(
            f"{product_name} | "
            f"{product_url} | "
            f"section discovery | "
            f"{error}"
        )

        return []

    finally:
        page.close()


# ============================================================
# SECTION CARD / ROW EXTRACTION
# ============================================================

def closest_document_block(
    anchor,
) -> str:
    try:
        return normalize_space(
            anchor.evaluate(
                """
                el => {
                    const selectors = [
                        'tr',
                        'li',
                        '[class*="search" i]',
                        '[class*="result" i]',
                        '[class*="document" i]',
                        '[class*="entry" i]',
                        '[class*="item" i]'
                    ];

                    for (const selector of selectors) {
                        const node = el.closest(selector);
                        if (!node) continue;

                        const text =
                            (node.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (
                            text
                            &&
                            /Rev Date:|Description:|Language:|Doc Type:/i.test(text)
                            &&
                            text.length <= 9000
                        ) {
                            return text;
                        }
                    }

                    let node = el;

                    for (
                        let i = 0;
                        i < 8 && node;
                        i++, node = node.parentElement
                    ) {
                        const text =
                            (node.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (
                            text
                            &&
                            /Rev Date:|Description:|Language:|Doc Type:/i.test(text)
                            &&
                            text.length <= 9000
                        ) {
                            return text;
                        }
                    }

                    return '';
                }
                """
            )
        )

    except Exception:
        return ""


def attachment_document_id(
    url: str,
) -> str:
    try:
        query = parse_qs(
            urlparse(
                url
            ).query
        )

        values = query.get(
            "documentId",
            [],
        )

        return (
            values[0]
            if values
            else ""
        )

    except Exception:
        return ""


def collect_current_section_page(
    page,
    product_name: str,
    product_url: str,
    section_name: str,
    store: DocumentStore,
) -> int:
    before = len(
        store.values()
    )

    anchors = page.locator(
        "a[href]"
    )

    # Group attachment links by their closest document block.
    block_map = {}

    for index in range(
        min(
            anchors.count(),
            10000,
        )
    ):
        anchor = anchors.nth(
            index
        )

        try:
            href = anchor.get_attribute(
                "href"
            )

            full_url = clean_url(
                href,
                page.url,
            )

            if not is_attachment_url(
                full_url
            ):
                continue

            block = closest_document_block(
                anchor
            )

            if not block:
                continue

            key = hashlib.sha1(
                block.encode(
                    "utf-8"
                )
            ).hexdigest()

            item = block_map.setdefault(
                key,
                {
                    "text": block,
                    "links": [],
                },
            )

            item[
                "links"
            ].append(
                full_url
            )

        except Exception:
            continue

    for item in block_map.values():
        row_text = item[
            "text"
        ]

        if not row_is_english(
            row_text
        ):
            continue

        docnum = docnum_from_row(
            row_text
        )

        title = title_from_row(
            row_text,
            docnum,
        )

        category = category_from_text(
            title,
            row_text,
            section_name,
        )

        if category not in CATEGORIES:
            continue

        # Strict product relevance.
        if not text_matches_product(
            product_name,
            product_url,
            f"{title} {docnum}",
        ):
            continue

        # Choose PRIMARY attachment whose documentId == row document number.
        primary_url = ""

        for candidate in item[
            "links"
        ]:
            candidate_id = (
                attachment_document_id(
                    candidate
                )
            )

            if (
                docnum
                and
                normalized(
                    candidate_id
                )
                ==
                normalized(
                    docnum
                )
            ):
                primary_url = (
                    candidate
                )
                break

        # If Yaskawa's row did not expose a perfect match, construct the
        # standard official primary-document URL from the document number.
        if (
            not primary_url
            and
            docnum
        ):
            primary_url = (
                "https://www.yaskawa.com/"
                "delegate/getAttachment"
                "?cmd=documents"
                "&documentId="
                + quote(
                    docnum,
                    safe=".-_",
                )
                + "&documentName="
                + quote(
                    docnum
                    + ".pdf",
                    safe=".-_",
                )
            )

        if not primary_url:
            continue

        store.add(
            title=title,
            document_number=docnum,
            category=category,
            url=primary_url,
            section=section_name,
            context=row_text,
        )

    return (
        len(
            store.values()
        )
        - before
    )


def click_next_page(
    page,
) -> bool:
    """
    Yaskawa sections show "Previous Page / Page1 / Next Page".
    Click the next visible enabled control and verify content changes.
    """

    try:
        before = normalize_space(
            page.locator(
                "body"
            ).inner_text(
                timeout=4000
            )
        )

    except Exception:
        before = ""

    candidates = page.get_by_text(
        re.compile(
            r"^Next Page$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            candidates.count(),
            10,
        )
    ):
        control = candidates.nth(
            index
        )

        try:
            if not control.is_visible():
                continue

            disabled = (
                control.get_attribute(
                    "disabled"
                )
                is not None
                or
                control.get_attribute(
                    "aria-disabled"
                )
                == "true"
            )

            if disabled:
                continue

            control.scroll_into_view_if_needed(
                timeout=2500
            )

            control.click(
                force=True,
                timeout=4000,
            )

            page.wait_for_timeout(
                1000
            )

            after = normalize_space(
                page.locator(
                    "body"
                ).inner_text(
                    timeout=4000
                )
            )

            if (
                after
                and
                after != before
            ):
                return True

        except Exception:
            continue

    return False


def collect_section(
    context,
    product_name: str,
    product_url: str,
    section_name: str,
    section_url: str,
    store: DocumentStore,
) -> int:
    page = context.new_page()

    before = len(
        store.values()
    )

    try:
        print(
            f"  Section: "
            f"{section_name}"
        )

        page.goto(
            section_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1000
        )

        seen_signatures = set()

        for _ in range(
            MAX_SECTION_PAGES
        ):
            try:
                body = normalize_space(
                    page.locator(
                        "body"
                    ).inner_text(
                        timeout=5000
                    )
                )

            except Exception:
                body = ""

            signature = hashlib.sha1(
                body.encode(
                    "utf-8"
                )
            ).hexdigest()

            if signature in seen_signatures:
                break

            seen_signatures.add(
                signature
            )

            collect_current_section_page(
                page,
                product_name,
                product_url,
                section_name,
                store,
            )

            if not click_next_page(
                page
            ):
                break

        return (
            len(
                store.values()
            )
            - before
        )

    except Exception as error:
        log_error(
            f"{product_name} | "
            f"{section_name} | "
            f"{section_url} | "
            f"{error}"
        )

        return 0

    finally:
        page.close()


# ============================================================
# DOWNLOAD
# ============================================================

def _request_yaskawa_pdf(
    context,
    url: str,
    referer: str,
) -> bytes | None:
    headers = {
        "Accept":
            "application/pdf,"
            "application/octet-stream;q=0.9,"
            "*/*;q=0.8",
    }

    if referer:
        headers[
            "Referer"
        ] = referer

    try:
        response = context.request.get(
            url,
            headers=headers,
            timeout=DOWNLOAD_TIMEOUT_MS,
            fail_on_status_code=False,
            max_redirects=15,
        )

        if response.status >= 400:
            return None

        body = response.body()

        if (
            not body
            or
            len(body)
            >
            MAX_FILE_MB
            * 1024
            * 1024
        ):
            return None

        if body.startswith(
            b"%PDF"
        ):
            return body

        return None

    except Exception:
        return None


def fetch_pdf(
    context,
    document: YaskawaDocument,
    referer: str,
) -> bytes | None:
    """
    Try the direct primary URL generated from the row's document number.
    If that fails, use the official Details page to resolve the exact primary
    attachment.  Supplements with different document IDs are ignored.
    """

    candidates = [
        build_primary_pdf_url(
            document.document_number
        )
    ]

    resolved = resolve_primary_attachment(
        context,
        document.document_number,
    )

    if resolved:
        candidates.append(
            resolved
        )

    candidates = list(
        dict.fromkeys(
            url
            for url in candidates
            if url
        )
    )

    for url in candidates:
        print(
            f"    Trying primary PDF: "
            f"{url}"
        )

        body = _request_yaskawa_pdf(
            context,
            url,
            referer,
        )

        if body:
            return body

    return None


# ============================================================
# FOLDERS / MANIFEST
# ============================================================

def create_product_folders(
    product_name: str,
):
    base = (
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
        / clean_name(
            product_name
        )
    )

    base.mkdir(
        parents=True,
        exist_ok=True,
    )

    folders = {}

    for category in CATEGORIES:
        folder = (
            base
            / category
        )

        folder.mkdir(
            parents=True,
            exist_ok=True,
        )

        folders[
            category
        ] = folder

    return (
        base,
        folders,
    )


def manifest_path(
    base: Path,
) -> Path:
    return (
        base
        / "_yaskawa_manifest_FIXED.json"
    )


def load_manifest(
    base: Path,
) -> dict:
    path = manifest_path(
        base
    )

    if not path.exists():
        return {
            "documents": {},
            "hashes": {},
        }

    try:
        data = json.loads(
            path.read_text(
                encoding="utf-8"
            )
        )

        if not isinstance(
            data,
            dict,
        ):
            raise ValueError(
                "Invalid manifest"
            )

        data.setdefault(
            "documents",
            {},
        )

        data.setdefault(
            "hashes",
            {},
        )

        return data

    except Exception:
        return {
            "documents": {},
            "hashes": {},
        }


def save_manifest(
    base: Path,
    manifest: dict,
) -> None:
    path = manifest_path(
        base
    )

    temp = path.with_name(
        path.name
        + ".tmp"
    )

    temp.write_text(
        json.dumps(
            manifest,
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    os.replace(
        temp,
        path,
    )


def next_number(
    folder: Path,
    category: str,
) -> int:
    pattern = re.compile(
        rf"^{re.escape(category)}"
        rf"\s+(\d+)$",
        re.IGNORECASE,
    )

    values = []

    for file in folder.iterdir():
        if not file.is_file():
            continue

        match = pattern.match(
            file.stem
        )

        if match:
            values.append(
                int(
                    match.group(1)
                )
            )

    return (
        max(
            values,
            default=0,
        )
        + 1
    )


def existing_hash_record(
    manifest: dict,
    file_hash: str,
    folders: dict[
        str,
        Path,
    ],
) -> tuple[
    str,
    str,
] | None:
    record = (
        manifest[
            "hashes"
        ].get(
            file_hash
        )
    )

    if not record:
        return None

    category = record.get(
        "category"
    )

    filename = record.get(
        "filename"
    )

    if (
        category in folders
        and
        filename
    ):
        path = (
            folders[
                category
            ]
            / filename
        )

        if path.exists():
            return (
                category,
                filename,
            )

    return None


def save_download(
    body: bytes,
    document: YaskawaDocument,
    folders: dict[
        str,
        Path,
    ],
    manifest: dict,
) -> tuple[
    str,
    bool,
    str,
]:
    file_hash = hashlib.sha256(
        body
    ).hexdigest()

    duplicate = existing_hash_record(
        manifest,
        file_hash,
        folders,
    )

    if duplicate:
        _, filename = duplicate

        return (
            filename,
            False,
            file_hash,
        )

    number = next_number(
        folders[
            document.category
        ],
        document.category,
    )

    filename = (
        f"{document.category} "
        f"{number}.pdf"
    )

    destination = (
        folders[
            document.category
        ]
        / filename
    )

    destination.write_bytes(
        body
    )

    return (
        filename,
        True,
        file_hash,
    )


# ============================================================
# RESULTS
# ============================================================

def load_results() -> pd.DataFrame:
    if not RESULTS_FILE.exists():
        return pd.DataFrame(
            columns=RESULT_COLUMNS
        )

    try:
        df = pd.read_excel(
            RESULTS_FILE
        )

        for column in RESULT_COLUMNS:
            if column not in df.columns:
                df[
                    column
                ] = ""

        return df[
            RESULT_COLUMNS
        ]

    except Exception:
        return pd.DataFrame(
            columns=RESULT_COLUMNS
        )


def save_result(
    df: pd.DataFrame,
    row: dict,
) -> pd.DataFrame:
    if not df.empty:
        df = df[
            ~(
                (
                    df[
                        "Competitor"
                    ].astype(
                        str
                    )
                    ==
                    str(
                        row[
                            "Competitor"
                        ]
                    )
                )
                &
                (
                    df[
                        "Product Name"
                    ].astype(
                        str
                    )
                    ==
                    str(
                        row[
                            "Product Name"
                        ]
                    )
                )
            )
        ]

    df = pd.concat(
        [
            df,
            pd.DataFrame(
                [row]
            ),
        ],
        ignore_index=True,
    )

    try:
        df.to_excel(
            RESULTS_FILE,
            index=False,
        )

    except PermissionError:
        raise RuntimeError(
            f"{RESULTS_FILE.name} is open in Excel. "
            "Close it and rerun."
        )

    return df


def product_is_complete(
    df: pd.DataFrame,
    product_name: str,
) -> bool:
    if df.empty:
        return False

    rows = df[
        (
            df[
                "Competitor"
            ].astype(
                str
            )
            .str.strip()
            .str.casefold()
            ==
            TARGET_COMPETITOR.casefold()
        )
        &
        (
            df[
                "Product Name"
            ].astype(
                str
            )
            ==
            str(
                product_name
            )
        )
    ]

    if rows.empty:
        return False

    return (
        str(
            rows.iloc[-1][
                "Status"
            ]
        )
        .strip()
        .casefold()
        ==
        "complete"
    )


# ============================================================
# DEBUG
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    section_urls: list[
        tuple[
            str,
            str,
        ]
    ],
    documents: list[
        YaskawaDocument
    ],
    records: list[
        dict
    ],
) -> None:
    DEBUG_FOLDER.mkdir(
        parents=True,
        exist_ok=True,
    )

    path = (
        DEBUG_FOLDER
        / (
            clean_name(
                product_name
            )
            + "_documents.txt"
        )
    )

    lines = [
        f"PRODUCT: {product_name}",
        f"PRODUCT URL: {product_url}",
        f"ALIASES: {product_aliases(product_name, product_url)}",
        "",
        "SECTION URLS:",
    ]

    for section, url in section_urls:
        lines.append(
            f"- {section}: {url}"
        )

    lines.extend(
        [
            "",
            f"TARGET DOCUMENTS: {len(documents)}",
            "",
        ]
    )

    for index, document in enumerate(
        documents,
        1,
    ):
        lines.extend(
            [
                (
                    f"{index}. "
                    f"[{document.category}] "
                    f"{document.title}"
                ),
                (
                    f"Document Number: "
                    f"{document.document_number}"
                ),
                (
                    f"Section: "
                    f"{document.section}"
                ),
                f"URL: {document.url}",
                "",
            ]
        )

    lines.extend(
        [
            "=" * 78,
            "DOWNLOAD RESULTS",
            "=" * 78,
            "",
        ]
    )

    for index, record in enumerate(
        records,
        1,
    ):
        lines.extend(
            [
                (
                    f"{index}. "
                    f"[{record.get('category','')}] "
                    f"{record.get('title','')}"
                ),
                (
                    f"Document Number: "
                    f"{record.get('document_number','')}"
                ),
                (
                    f"Status: "
                    f"{record.get('status','')}"
                ),
                (
                    f"Local: "
                    f"{record.get('filename','')}"
                ),
                (
                    f"Remark: "
                    f"{record.get('remark','')}"
                ),
                "",
            ]
        )

    path.write_text(
        "\n".join(
            lines
        ),
        encoding="utf-8",
    )


# ============================================================
# PROCESS PRODUCT
# ============================================================

def process_product(
    browser,
    product_name: str,
    product_url: str,
):
    base, folders = create_product_folders(
        product_name
    )

    manifest = load_manifest(
        base
    )

    context = browser.new_context(
        viewport={
            "width": 1500,
            "height": 1000,
        },
        locale="en-US",
        accept_downloads=True,
    )

    records = []

    try:
        print(
            f"  Aliases: "
            f"{product_aliases(product_name, product_url)}"
        )

        store = DocumentStore(
            product_name,
            product_url,
        )

        inline_added = collect_inline_documents(
            context,
            product_name,
            product_url,
            store,
        )

        print(
            f"  Inline Documents-tab target rows: "
            f"+{inline_added}"
        )

        # Keep the original section-page scraper as a backup.  Some Yaskawa
        # pages still expose Core Manuals / Manuals - All as separate URLs.
        section_urls = discover_section_urls(
            context,
            product_name,
            product_url,
        )

        print(
            f"  Separate document section URLs found: "
            f"{len(section_urls)}"
        )

        for (
            section_name,
            section_url,
        ) in section_urls:
            added = collect_section(
                context,
                product_name,
                product_url,
                section_name,
                section_url,
                store,
            )

            print(
                f"    Backup {section_name}: "
                f"+{added}"
            )

        documents = store.values()

        grouped = {
            category: []
            for category
            in CATEGORIES
        }

        for document in documents:
            grouped[
                document.category
            ].append(
                document
            )

        print()
        print(
            "YASKAWA DOCUMENTS DISCOVERED"
        )

        for category in CATEGORIES:
            print(
                f"  {category}: "
                f"{len(grouped[category])}"
            )

        stats = {
            category: {
                "found":
                    len(
                        grouped[
                            category
                        ]
                    ),
                "available":
                    0,
                "failed":
                    0,
                "duplicates":
                    0,
            }
            for category
            in CATEGORIES
        }

        for category in CATEGORIES:
            print()
            print(
                "=" * 72
            )

            print(
                f"DOWNLOADING "
                f"{category.upper()} "
                f"({len(grouped[category])})"
            )

            print(
                "=" * 72
            )

            for document in grouped[
                category
            ]:
                print(
                    f"  {document.title}"
                )

                print(
                    f"    Doc: "
                    f"{document.document_number}"
                )

                previous = (
                    manifest[
                        "documents"
                    ].get(
                        document.identity
                    )
                )

                if previous:
                    filename = previous.get(
                        "filename"
                    )

                    old_category = previous.get(
                        "category"
                    )

                    if (
                        filename
                        and
                        old_category
                        in folders
                        and
                        (
                            folders[
                                old_category
                            ]
                            / filename
                        ).exists()
                    ):
                        stats[
                            category
                        ][
                            "available"
                        ] += 1

                        records.append(
                            {
                                "category":
                                    category,
                                "title":
                                    document.title,
                                "document_number":
                                    document.document_number,
                                "status":
                                    "Existing",
                                "filename":
                                    filename,
                                "remark":
                                    "",
                            }
                        )

                        print(
                            f"    EXISTS: "
                            f"{filename}"
                        )

                        continue

                body = fetch_pdf(
                    context,
                    document,
                    referer=product_url,
                )

                if not body:
                    stats[
                        category
                    ][
                        "failed"
                    ] += 1

                    records.append(
                        {
                            "category":
                                category,
                            "title":
                                document.title,
                            "document_number":
                                document.document_number,
                            "status":
                                "Failed",
                            "filename":
                                "",
                            "remark":
                                "Official Yaskawa PDF was discovered "
                                "but could not be downloaded.",
                        }
                    )

                    print(
                        "    DOWNLOAD FAILED"
                    )

                    continue

                (
                    filename,
                    saved_new,
                    file_hash,
                ) = save_download(
                    body,
                    document,
                    folders,
                    manifest,
                )

                print(
                    f"    "
                    f"{'SAVED' if saved_new else 'EXACT DUPLICATE'}: "
                    f"{filename}"
                )

                manifest[
                    "documents"
                ][
                    document.identity
                ] = {
                    "category":
                        category,
                    "filename":
                        filename,
                    "title":
                        document.title,
                    "document_number":
                        document.document_number,
                    "source_url":
                        document.url,
                    "section":
                        document.section,
                    "sha256":
                        file_hash,
                }

                manifest[
                    "hashes"
                ][
                    file_hash
                ] = {
                    "category":
                        category,
                    "filename":
                        filename,
                }

                save_manifest(
                    base,
                    manifest,
                )

                stats[
                    category
                ][
                    "available"
                ] += 1

                records.append(
                    {
                        "category":
                            category,
                        "title":
                            document.title,
                        "document_number":
                            document.document_number,
                        "status":
                            (
                                "Saved"
                                if saved_new
                                else
                                "Exact duplicate"
                            ),
                        "filename":
                            filename,
                        "remark":
                            "",
                    }
                )

                time.sleep(
                    DOWNLOAD_DELAY_SECONDS
                )

        counts = {
            category:
                stats[
                    category
                ][
                    "available"
                ]
            for category
            in CATEGORIES
        }

        counts[
            "Total"
        ] = sum(
            counts.values()
        )

        total_found = sum(
            stats[
                category
            ][
                "found"
            ]
            for category
            in CATEGORIES
        )

        total_failed = sum(
            stats[
                category
            ][
                "failed"
            ]
            for category
            in CATEGORIES
        )

        remarks = []

        if not section_urls:
            remarks.append(
                "No Yaskawa product document sections were detected."
            )

        if total_found == 0:
            remarks.append(
                "No exact-product Datasheet/Manual/"
                "Brochure/Catalogue documents were detected."
            )

        if total_failed:
            parts = []

            for category in CATEGORIES:
                failed = stats[
                    category
                ][
                    "failed"
                ]

                if failed:
                    parts.append(
                        f"{category} {failed}"
                    )

            remarks.append(
                "Download failures: "
                + ", ".join(
                    parts
                )
            )

        status = (
            "Complete"
            if (
                total_found > 0
                and
                total_failed == 0
            )
            else
            "Review"
        )

        write_debug_report(
            product_name,
            product_url,
            section_urls,
            documents,
            records,
        )

        return (
            counts,
            status,
            "; ".join(
                dict.fromkeys(
                    remarks
                )
            ),
        )

    finally:
        context.close()


# ============================================================
# MAIN
# ============================================================

def main() -> None:
    OUTPUT_ROOT.mkdir(
        parents=True,
        exist_ok=True,
    )

    (
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
    ).mkdir(
        parents=True,
        exist_ok=True,
    )

    DEBUG_FOLDER.mkdir(
        parents=True,
        exist_ok=True,
    )

    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"Could not find "
            f"{INPUT_FILE}"
        )

    dataframe = pd.read_excel(
        INPUT_FILE,
        dtype=str,
    ).fillna(
        ""
    )

    required = {
        "Competitor",
        "Product Name",
        "Link",
    }

    if not required.issubset(
        dataframe.columns
    ):
        raise ValueError(
            "Asset Product List.xlsx must contain "
            "Competitor, Product Name, and Link."
        )

    target = dataframe[
        dataframe[
            "Competitor"
        ]
        .astype(
            str
        )
        .str.strip()
        .str.casefold()
        ==
        TARGET_COMPETITOR.casefold()
    ].copy()

    target = target.drop_duplicates(
        subset=[
            "Product Name",
            "Link",
        ],
        keep="first",
    )

    if ONLY_PRODUCT:
        target = target[
            target[
                "Product Name"
            ]
            .str.strip()
            .str.casefold()
            ==
            ONLY_PRODUCT
            .strip()
            .casefold()
        ].copy()

    full_count = len(
        target
    )

    if TEST_LIMIT is not None:
        target = target.head(
            TEST_LIMIT
        )

    results = load_results()

    print(
        "=" * 76
    )
    print(
        "YASKAWA FULL AUTO PRODUCT DOCUMENT SCRAPER"
    )
    print(
        "=" * 76
    )

    print(
        f"Yaskawa products in workbook: "
        f"{full_count}"
    )

    print(
        f"Products selected this run: "
        f"{len(target)}"
    )

    print(
        f"TEST_LIMIT: "
        f"{TEST_LIMIT}"
    )

    print(
        f"Output: "
        f"{OUTPUT_ROOT / COMPETITOR_FOLDER}"
    )

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            headless=HEADLESS,
            args=[
                "--disable-pdf-extension",
            ],
        )

        try:
            total_products = len(
                target
            )

            for (
                position,
                (_, row),
            ) in enumerate(
                target.iterrows(),
                start=1,
            ):
                company = normalize_space(
                    row[
                        "Competitor"
                    ]
                )

                product_name = normalize_space(
                    row[
                        "Product Name"
                    ]
                )

                product_url = normalize_space(
                    row[
                        "Link"
                    ]
                )

                print()
                print(
                    "#" * 76
                )

                print(
                    f"PRODUCT "
                    f"{position}/"
                    f"{total_products}: "
                    f"{product_name}"
                )

                print(
                    "#" * 76
                )

                if (
                    not product_url
                    or
                    not is_yaskawa_url(
                        product_url
                    )
                ):
                    result_row = {
                        "Competitor":
                            company,
                        "Product Name":
                            product_name,
                        "Datasheet":
                            0,
                        "Manual":
                            0,
                        "Brochure":
                            0,
                        "Catalogue":
                            0,
                        "Total":
                            0,
                        "Status":
                            "Review",
                        "Remarks":
                            "Missing or invalid official Yaskawa product URL.",
                    }

                    results = save_result(
                        results,
                        result_row,
                    )

                    continue

                if (
                    SKIP_COMPLETED_PRODUCTS
                    and
                    product_is_complete(
                        results,
                        product_name,
                    )
                ):
                    print(
                        "Already Complete - skipping."
                    )

                    continue

                try:
                    (
                        counts,
                        status,
                        remarks,
                    ) = process_product(
                        browser,
                        product_name,
                        product_url,
                    )

                    result_row = {
                        "Competitor":
                            company,
                        "Product Name":
                            product_name,
                        "Datasheet":
                            counts[
                                "Datasheet"
                            ],
                        "Manual":
                            counts[
                                "Manual"
                            ],
                        "Brochure":
                            counts[
                                "Brochure"
                            ],
                        "Catalogue":
                            counts[
                                "Catalogue"
                            ],
                        "Total":
                            counts[
                                "Total"
                            ],
                        "Status":
                            status,
                        "Remarks":
                            remarks,
                    }

                except Exception as error:
                    log_error(
                        f"{product_name} | "
                        f"{product_url} | "
                        f"{error}"
                    )

                    result_row = {
                        "Competitor":
                            company,
                        "Product Name":
                            product_name,
                        "Datasheet":
                            0,
                        "Manual":
                            0,
                        "Brochure":
                            0,
                        "Catalogue":
                            0,
                        "Total":
                            0,
                        "Status":
                            "Error",
                        "Remarks":
                            str(
                                error
                            )[:2000],
                    }

                results = save_result(
                    results,
                    result_row,
                )

                print()
                print(
                    "FINAL RESULT"
                )

                print(
                    f"  Datasheet: "
                    f"{result_row['Datasheet']}"
                )

                print(
                    f"  Manual:    "
                    f"{result_row['Manual']}"
                )

                print(
                    f"  Brochure:  "
                    f"{result_row['Brochure']}"
                )

                print(
                    f"  Catalogue: "
                    f"{result_row['Catalogue']}"
                )

                print(
                    f"  Total:     "
                    f"{result_row['Total']}"
                )

                print(
                    f"  Status:    "
                    f"{result_row['Status']}"
                )

                if result_row[
                    "Remarks"
                ]:
                    print(
                        f"  Remarks:   "
                        f"{result_row['Remarks']}"
                    )

                if (
                    position
                    < total_products
                ):
                    time.sleep(
                        PRODUCT_DELAY_SECONDS
                    )

        finally:
            browser.close()

    print()
    print(
        "=" * 76
    )
    print(
        "YASKAWA RUN FINISHED"
    )
    print(
        "=" * 76
    )

    print(
        f"Documents: "
        f"{OUTPUT_ROOT / COMPETITOR_FOLDER}"
    )

    print(
        f"Results: "
        f"{RESULTS_FILE}"
    )

    print(
        f"Debug: "
        f"{DEBUG_FOLDER}"
    )


if __name__ == "__main__":
    main()
