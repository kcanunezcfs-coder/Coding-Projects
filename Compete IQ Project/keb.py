#!/usr/bin/env python3
"""
KEB PRODUCT DOCUMENT SCRAPER
============================

Accuracy-first scraper for the KEB rows in "Asset Product List.xlsx".

Workbook competitor:
    KEB

Target categories:
    Datasheet
    Manual
    Brochure
    Catalogue

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\KEB\\
    [Product Name]\\
        Datasheet\\
        Manual\\
        Brochure\\
        Catalogue\\

Filename format:
    Datasheet 1.pdf
    Manual 1.pdf
    Brochure 1.pdf
    Catalogue 1.pdf

Important KEB behavior
----------------------
KEB product pages expose a product-specific "Documentation" area with sections
such as:
    Catalogs
    Manuals
    CAD data
    Certificates
    EPLAN
    FAQ
    Software
    Techinfo

This scraper ONLY accepts:
    Catalogs / Catalogues     -> Catalogue
    Manuals                   -> Manual
    Brochures / Flyers        -> Brochure
    Datasheets / Data sheets  -> Datasheet

It ignores CAD, certificates, EPLAN, FAQ, software and Techinfo.

Some KEB documents explicitly show:
    "Login required!"

The scraper records those as Restricted and does not attempt to bypass KEB's
login/membership access controls.

The KEB R6 / H6-AIC / F5-AIC products share one web page.  This scraper applies
model-aware filtering to that page so each workbook row only receives documents
that belong to that particular product.

Install:
    python -m pip install pandas openpyxl playwright
    python -m playwright install chromium

Run:
    python keb_scraper.py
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
    parse_qsl,
    urlencode,
    unquote,
    urldefrag,
    urljoin,
    urlparse,
    urlunparse,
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

TARGET_COMPETITOR = "KEB"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)

COMPETITOR_FOLDER = "KEB"

RESULTS_FILE = BASE_DIR / "keb_scraping_results.xlsx"
ERROR_LOG = BASE_DIR / "keb_scraping_errors.log"
DEBUG_FOLDER = BASE_DIR / "keb_scraper_debug"

# Start with the first five KEB products.
# Change to None after validating them.
TEST_LIMIT = 5

# Optional exact product test:
# ONLY_PRODUCT = "COMBIVERT F6"
ONLY_PRODUCT = None

# Keep the browser visible while validating.
HEADLESS = False

# During initial testing keep False.
SKIP_COMPLETED_PRODUCTS = False

# KEB English/US pages normally expose English documents.
# This setting rejects documents explicitly marked as another language.
ENGLISH_ONLY = True

PAGE_TIMEOUT_MS = 90000
PAGE_WAIT_MS = 1800
DOWNLOAD_TIMEOUT_MS = 12000
PRODUCT_DELAY_SECONDS = 2
DOWNLOAD_DELAY_SECONDS = 0.20

MAX_FILE_MB = 220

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

FILE_EXTENSIONS = {
    ".pdf",
    ".zip",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".txt",
    ".rtf",
    ".html",
    ".htm",
}

KEB_HOSTS = (
    "keb-automation.com",
    "data.keb.de",
)

TARGET_SECTION_PATTERNS = (
    (
        re.compile(
            r"^\s*(?:catalogs?|catalogues?)"
            r"(?:\s*\(\s*\d+\s*\))?\s*$",
            re.IGNORECASE,
        ),
        "Catalogue",
    ),
    (
        re.compile(
            r"^\s*manuals?"
            r"(?:\s*\(\s*\d+\s*\))?\s*$",
            re.IGNORECASE,
        ),
        "Manual",
    ),
    (
        re.compile(
            r"^\s*(?:brochures?|flyers?|leaflets?)"
            r"(?:\s*\(\s*\d+\s*\))?\s*$",
            re.IGNORECASE,
        ),
        "Brochure",
    ),
    (
        re.compile(
            r"^\s*(?:datasheets?|data\s*sheets?)"
            r"(?:\s*\(\s*\d+\s*\))?\s*$",
            re.IGNORECASE,
        ),
        "Datasheet",
    ),
)

NON_TARGET_SECTION_TERMS = (
    "cad data",
    "certificates",
    "certificate",
    "eplan",
    "faq",
    "software",
    "techinfo",
    "technical info",
    "technical information",
)


# ============================================================
# GENERAL HELPERS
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


def is_keb_url(url: str) -> bool:
    try:
        host = (
            urlparse(
                url
            ).hostname
            or ""
        ).lower()

    except Exception:
        return False

    return any(
        host == allowed
        or host.endswith(
            "." + allowed
        )
        for allowed
        in KEB_HOSTS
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
            value.replace(
                "&amp;",
                "&",
            ),
        )

        url = urldefrag(
            url
        )[0]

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


def canonical_url(
    raw_url: str,
    base: str = "",
) -> str:
    """
    Remove tracking parameters but keep meaningful download parameters.

    KEB's /securedl/ paths contain signed tokens in the PATH itself, so those
    URLs are not suitable as a long-term manifest identity.  The manifest uses
    category/title/version metadata instead.
    """

    url = clean_url(
        raw_url,
        base,
    )

    if not url:
        return ""

    parsed = urlparse(
        url
    )

    params = []

    for key, value in parse_qsl(
        parsed.query,
        keep_blank_values=True,
    ):
        lower = key.lower()

        if (
            lower.startswith(
                "utm_"
            )
            or lower.startswith(
                "_gl"
            )
            or lower in {
                "gclid",
                "fbclid",
            }
        ):
            continue

        params.append(
            (
                key,
                value,
            )
        )

    return urlunparse(
        (
            parsed.scheme.lower(),
            parsed.netloc.lower(),
            parsed.path,
            "",
            urlencode(
                sorted(
                    params
                )
            ),
            "",
        )
    )


def strip_tracking_from_product_url(
    url: str,
) -> str:
    """
    Preserve the #fragment because H6-AIC and F5-AIC use fragments to point at
    their section on the shared R6/H6/F5 page.
    """

    parsed = urlparse(
        str(
            url
            or ""
        )
    )

    params = []

    for key, value in parse_qsl(
        parsed.query,
        keep_blank_values=True,
    ):
        lower = key.lower()

        if (
            lower.startswith(
                "utm_"
            )
            or lower.startswith(
                "_gl"
            )
            or lower in {
                "gclid",
                "fbclid",
            }
        ):
            continue

        params.append(
            (
                key,
                value,
            )
        )

    return urlunparse(
        (
            parsed.scheme,
            parsed.netloc,
            parsed.path,
            "",
            urlencode(
                params
            ),
            parsed.fragment,
        )
    )


def looks_like_file_url(
    url: str,
) -> bool:
    if not url:
        return False

    if not is_keb_url(
        url
    ):
        return False

    parsed = urlparse(
        url
    )

    path = unquote(
        parsed.path
    ).lower()

    extension = Path(
        path
    ).suffix.lower()

    if extension in FILE_EXTENSIONS:
        return True

    if (
        "/securedl/"
        in path
        or
        "/fileadmin"
        in path
    ):
        return True

    return False


# ============================================================
# PRODUCT MODEL FILTERING
# ============================================================

def product_aliases(
    product_name: str,
) -> list[str]:
    """
    Strict KEB model aliases.

    The last three workbook rows share one KEB page:
        COMBIVERT R6
        COMBIVERT H6-AIC
        COMBIVERT F5-AIC

    KEB documents sometimes call F5-AIC "F5 AFE".
    """

    name = normalize_space(
        product_name
    ).upper()

    aliases = []

    special = {
        "COMBIVERT F6": [
            "F6",
        ],

        "COMBIVERT S6": [
            "S6",
        ],

        "COMBIVERT T6 APD": [
            "T6 APD",
            "T6",
        ],

        "COMBIVERT P6": [
            "P6",
        ],

        "COMBIVERT G6": [
            "G6",
        ],

        "COMBIVERT H6": [
            "H6",
        ],

        "COMBIVERT R6": [
            "R6",
            "R5/R6",
            "R5 R6",
        ],

        "COMBIVERT H6-AIC": [
            "H6-AIC",
            "H6 AIC",
            "H6 AFE",
            "H6",
        ],

        "COMBIVERT F5-AIC": [
            "F5-AIC",
            "F5 AIC",
            "F5-AFE",
            "F5 AFE",
            "F5",
        ],
    }

    if name in special:
        aliases.extend(
            special[
                name
            ]
        )

    # Generic COMBIVERT model token fallback.
    for match in re.findall(
        r"\b(?:F|S|T|P|G|H|R)\d"
        r"(?:[- ]?(?:AIC|AFE|APD))?\b",
        name,
        re.IGNORECASE,
    ):
        aliases.append(
            match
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

    body = r"[\s_/\-]*".join(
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


def document_matches_product(
    product_name: str,
    title: str,
    context: str = "",
) -> bool:
    searchable = (
        f"{title} {context}"
    )

    aliases = product_aliases(
        product_name
    )

    if not aliases:
        return True

    for alias in aliases:
        try:
            if alias_regex(
                alias
            ).search(
                searchable
            ):
                return True

        except Exception:
            continue

    return False


def shared_page_needs_strict_filter(
    product_name: str,
    product_url: str,
) -> bool:
    name = normalize_space(
        product_name
    ).upper()

    return (
        name
        in {
            "COMBIVERT R6",
            "COMBIVERT H6-AIC",
            "COMBIVERT F5-AIC",
        }
        or
        "active-infeed-converter-combivert-r6"
        in product_url.lower()
    )


# ============================================================
# LANGUAGE FILTER
# ============================================================

def language_allowed(
    title: str,
    context: str,
) -> bool:
    if not ENGLISH_ONLY:
        return True

    combined = (
        f"{title} {context}"
    ).lower()

    # Explicit KEB language markers.
    non_english_markers = (
        "(de)",
        "(it)",
        "(fr)",
        "(es)",
        "(jp)",
        "(ja)",
        "(zh)",
        "(cn)",
        "(ko)",
        " german ",
        " french ",
        " italian ",
        " spanish ",
        " japanese ",
        " chinese ",
        " korean ",
    )

    if any(
        marker in combined
        for marker
        in non_english_markers
    ):
        # Keep multilingual/English rows.
        if (
            "(en)"
            in combined
            or
            " english "
            in combined
        ):
            return True

        return False

    return True


# ============================================================
# DOCUMENT / CARD MODEL
# ============================================================

@dataclass
class KEBDocument:
    category: str
    title: str
    version: str
    metadata: str
    url: str
    restricted: bool
    source_context: str

    @property
    def identity(self) -> str:
        stable = "|".join(
            [
                self.category,
                normalized(
                    self.title
                ),
                normalized(
                    self.version
                ),
                normalized(
                    self.metadata
                ),
            ]
        )

        return hashlib.sha1(
            stable.encode(
                "utf-8"
            )
        ).hexdigest()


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
        / "_keb_manifest.json"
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
            return {
                "documents": {},
            }

        data.setdefault(
            "documents",
            {},
        )

        return data

    except Exception:
        return {
            "documents": {},
        }


def save_manifest(
    base: Path,
    manifest: dict,
) -> None:
    path = manifest_path(
        base
    )

    temporary = (
        path.parent
        / (
            path.name
            + ".tmp"
        )
    )

    temporary.write_text(
        json.dumps(
            manifest,
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    os.replace(
        temporary,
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

    numbers = []

    for file in folder.iterdir():
        if not file.is_file():
            continue

        match = pattern.match(
            file.stem
        )

        if match:
            numbers.append(
                int(
                    match.group(1)
                )
            )

    return (
        max(
            numbers,
            default=0,
        )
        + 1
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
                    ].astype(str)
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
                    ].astype(str)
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
                [
                    row
                ]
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
            "Close it and rerun the scraper."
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
            ].astype(str)
            .str.casefold()
            ==
            TARGET_COMPETITOR.casefold()
        )
        &
        (
            df[
                "Product Name"
            ].astype(str)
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
# DOCUMENTATION SECTION HELPERS
# ============================================================

def category_from_heading(
    text: str,
) -> str | None:
    text = normalize_space(
        text
    )

    for pattern, category in (
        TARGET_SECTION_PATTERNS
    ):
        if pattern.match(
            text
        ):
            return category

    return None


def nearest_documentation_category(
    element,
) -> str | None:
    """
    Use DOM order: find the last preceding heading whose text is one of our
    target Documentation categories.

    This works for KEB's Documentation section because document items follow
    their category heading in DOM order.
    """

    try:
        heading_text = element.evaluate(
            """
            el => {
                const headings =
                    Array.from(
                        document.querySelectorAll(
                            'h1,h2,h3,h4,h5,h6'
                        )
                    );

                let best = '';

                for (
                    const heading
                    of headings
                ) {
                    const relation =
                        heading.compareDocumentPosition(
                            el
                        );

                    // The element follows the heading.
                    if (
                        relation
                        &
                        Node.DOCUMENT_POSITION_FOLLOWING
                    ) {
                        const text =
                            (heading.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (
                            text
                            &&
                            text.length <= 200
                        ) {
                            best = text;
                        }
                    }
                }

                return best;
            }
            """
        )

    except Exception:
        heading_text = ""

    return category_from_heading(
        heading_text
    )


def nearest_heading_text(
    element,
) -> str:
    try:
        return normalize_space(
            element.evaluate(
                """
                el => {
                    const headings =
                        Array.from(
                            document.querySelectorAll(
                                'h1,h2,h3,h4,h5,h6'
                            )
                        );

                    let best = '';

                    for (
                        const heading
                        of headings
                    ) {
                        const relation =
                            heading.compareDocumentPosition(
                                el
                            );

                        if (
                            relation
                            &
                            Node.DOCUMENT_POSITION_FOLLOWING
                        ) {
                            const text =
                                (heading.innerText || '')
                                .replace(/\\s+/g, ' ')
                                .trim();

                            if (
                                text
                                &&
                                text.length <= 200
                            ) {
                                best = text;
                            }
                        }
                    }

                    return best;
                }
                """
            )
        )

    except Exception:
        return ""


def documentation_item_context(
    element,
) -> str:
    """
    KEB document entries are usually small list/card blocks.  Prefer the
    smallest ancestor that contains file metadata such as:
        (pdf, 16.05.2025, 5 MB)
    """

    try:
        return normalize_space(
            element.evaluate(
                """
                el => {
                    let node = el;
                    let fallback = '';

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
                            !text
                            ||
                            text.length < 3
                            ||
                            text.length > 1800
                        ) {
                            continue;
                        }

                        if (
                            !fallback
                        ) {
                            fallback = text;
                        }

                        if (
                            /\\((pdf|zip|docx?|xlsx?|pptx?|html|step|eds|exe)\\s*,/i
                            .test(text)
                        ) {
                            return text;
                        }

                        if (
                            /Login required!/i
                            .test(text)
                            &&
                            text.length <= 1000
                        ) {
                            return text;
                        }
                    }

                    return fallback;
                }
                """
            )
        )

    except Exception:
        return ""


def extract_version(
    context: str,
    title: str,
) -> str:
    """
    Pull KEB's version/revision line when available.
    """

    text = normalize_space(
        context
    )

    # V13, v01, Rev.1B, 001, 11/2025, etc.
    patterns = [
        r"\b(?:V|v)\d{1,3}(?:\.\d+)*\b",
        r"\bRev\.\s*[A-Za-z0-9.]+\b",
        r"\bRev\s*[A-Za-z0-9.]+\b",
        r"\b\d{2}/\d{4}\b",
    ]

    without_title = (
        text.replace(
            title,
            " ",
            1,
        )
        if title
        else text
    )

    for pattern in patterns:
        match = re.search(
            pattern,
            without_title,
            re.IGNORECASE,
        )

        if match:
            return normalize_space(
                match.group(0)
            )

    return ""


def extract_file_metadata(
    context: str,
) -> str:
    match = re.search(
        r"\("
        r"(?:pdf|zip|docx?|xlsx?|pptx?|html|step|eds|exe)"
        r"\s*,"
        r"[^)]*"
        r"\)",
        context,
        re.IGNORECASE,
    )

    if match:
        return normalize_space(
            match.group(0)
        )

    return ""


def best_document_title(
    anchor_text: str,
    context: str,
) -> str:
    anchor_text = normalize_space(
        anchor_text
    )

    if (
        anchor_text
        and
        "login required"
        not in anchor_text.lower()
    ):
        return anchor_text

    text = str(
        context
        or ""
    )

    # Remove common metadata chunks.
    text = re.sub(
        r"\([^)]*(?:KB|MB|GB|pdf|zip)[^)]*\)",
        " ",
        text,
        flags=re.IGNORECASE,
    )

    text = re.sub(
        r"»?\s*Login required!?",
        " ",
        text,
        flags=re.IGNORECASE,
    )

    text = normalize_space(
        text
    )

    # Version/revision normally trails the title. Cut before it when possible.
    version_match = re.search(
        r"\s+"
        r"(?:V\d+|v\d+|Rev\.?\s*[A-Za-z0-9.]+)"
        r"\b",
        text,
        re.IGNORECASE,
    )

    if version_match:
        candidate = normalize_space(
            text[
                :version_match.start()
            ]
        )

        if candidate:
            return candidate

    return text[:300]


# ============================================================
# DISCOVER PUBLIC / RESTRICTED DOCUMENTS
# ============================================================

def discover_keb_documents(
    page,
    product_name: str,
    product_url: str,
) -> list[KEBDocument]:
    product_url = strip_tracking_from_product_url(
        product_url
    )

    page.goto(
        product_url,
        wait_until="domcontentloaded",
        timeout=PAGE_TIMEOUT_MS,
    )

    page.wait_for_timeout(
        PAGE_WAIT_MS
    )

    # Scroll through lazy documentation.
    for _ in range(
        14
    ):
        try:
            page.mouse.wheel(
                0,
                700,
            )

        except Exception:
            pass

        page.wait_for_timeout(
            170
        )

    page.wait_for_timeout(
        700
    )

    docs: dict[
        str,
        KEBDocument
    ] = {}

    strict_shared = (
        shared_page_needs_strict_filter(
            product_name,
            product_url,
        )
    )

    # --------------------------------------------------------
    # A) Public / normal links
    # --------------------------------------------------------

    anchors = page.locator(
        "a[href]"
    )

    for index in range(
        anchors.count()
    ):
        anchor = anchors.nth(
            index
        )

        try:
            category = nearest_documentation_category(
                anchor
            )

            if not category:
                continue

            href = anchor.get_attribute(
                "href"
            )

            full_url = clean_url(
                href,
                page.url,
            )

            if not full_url:
                continue

            try:
                anchor_text = normalize_space(
                    anchor.inner_text(
                        timeout=500
                    )
                )

            except Exception:
                anchor_text = ""

            context = documentation_item_context(
                anchor
            )

            restricted = (
                "login required"
                in (
                    f"{anchor_text} {context}"
                ).lower()
            )

            title = best_document_title(
                anchor_text,
                context,
            )

            if not title:
                continue

            if not language_allowed(
                title,
                context,
            ):
                continue

            # R6/H6-AIC/F5-AIC share one page, so model matching is mandatory.
            if strict_shared:
                if not document_matches_product(
                    product_name,
                    title,
                    context,
                ):
                    continue

            # For ordinary product pages, require a model match only when the
            # text exposes a recognizable KEB drive code. Product-page scope
            # itself remains authoritative for generic "System for Safety" docs.
            else:
                exposed_codes = re.findall(
                    r"(?<![A-Za-z0-9])"
                    r"(?:F|S|T|P|G|H|R)\d"
                    r"(?![A-Za-z0-9])",
                    f"{title} {context}",
                    re.IGNORECASE,
                )

                if (
                    exposed_codes
                    and
                    not document_matches_product(
                        product_name,
                        title,
                        context,
                    )
                ):
                    # Shared F6/S6 documents are valid on both pages, and the
                    # matcher recognizes whichever current product appears.
                    continue

            # Ignore login navigation or unrelated non-file links unless the
            # item is explicitly restricted.
            if (
                not restricted
                and
                not (
                    looks_like_file_url(
                        full_url
                    )
                    or
                    "/securedl/"
                    in full_url.lower()
                )
            ):
                continue

            version = extract_version(
                context,
                title,
            )

            metadata = extract_file_metadata(
                context
            )

            doc = KEBDocument(
                category=category,
                title=title,
                version=version,
                metadata=metadata,
                url=(
                    ""
                    if restricted
                    else full_url
                ),
                restricted=restricted,
                source_context=context,
            )

            docs[
                doc.identity
            ] = doc

        except Exception:
            continue

    # --------------------------------------------------------
    # B) Restricted rows where the actual title is plain text
    #    and only "Login required!" is a clickable link.
    # --------------------------------------------------------

    try:
        restricted_controls = page.get_by_text(
            re.compile(
                r"Login required!?",
                re.IGNORECASE,
            )
        )

    except Exception:
        restricted_controls = page.locator(
            "text=Login required!"
        )

    for index in range(
        min(
            restricted_controls.count(),
            500,
        )
    ):
        control = restricted_controls.nth(
            index
        )

        try:
            category = nearest_documentation_category(
                control
            )

            if not category:
                continue

            context = documentation_item_context(
                control
            )

            if not context:
                continue

            title = best_document_title(
                "",
                context,
            )

            if not title:
                continue

            if not language_allowed(
                title,
                context,
            ):
                continue

            if strict_shared:
                if not document_matches_product(
                    product_name,
                    title,
                    context,
                ):
                    continue

            else:
                exposed_codes = re.findall(
                    r"(?<![A-Za-z0-9])"
                    r"(?:F|S|T|P|G|H|R)\d"
                    r"(?![A-Za-z0-9])",
                    f"{title} {context}",
                    re.IGNORECASE,
                )

                if (
                    exposed_codes
                    and
                    not document_matches_product(
                        product_name,
                        title,
                        context,
                    )
                ):
                    continue

            version = extract_version(
                context,
                title,
            )

            metadata = extract_file_metadata(
                context
            )

            doc = KEBDocument(
                category=category,
                title=title,
                version=version,
                metadata=metadata,
                url="",
                restricted=True,
                source_context=context,
            )

            docs[
                doc.identity
            ] = doc

        except Exception:
            continue

    return list(
        docs.values()
    )


# ============================================================
# DOWNLOAD
# ============================================================

def fetch_with_context_request(
    context,
    url: str,
) -> tuple[
    bytes,
    str,
] | None:
    try:
        response = context.request.get(
            url,
            timeout=150000,
            fail_on_status_code=False,
            max_redirects=10,
        )

    except Exception:
        return None

    if response.status >= 400:
        return None

    final_url = (
        response.url
        or url
    )

    content_type = (
        response.headers.get(
            "content-type",
            "",
        )
        .lower()
    )

    body = response.body()

    if not body:
        return None

    if (
        len(
            body
        )
        >
        MAX_FILE_MB
        * 1024
        * 1024
    ):
        return None

    # KEB login/error pages must never be saved as PDFs.
    if (
        "text/html"
        in content_type
    ):
        sample = body[:4000].decode(
            "utf-8",
            errors="ignore",
        ).lower()

        if (
            "login"
            in sample
            or
            "sign in"
            in sample
        ):
            return None

        # HTML target document is allowed only when URL itself is .html.
        if (
            Path(
                urlparse(
                    final_url
                ).path
            ).suffix.lower()
            not in {
                ".html",
                ".htm",
            }
        ):
            return None

    disposition = (
        response.headers.get(
            "content-disposition",
            "",
        )
    )

    filename = ""

    match = re.search(
        r'filename\*?='
        r'(?:UTF-8\'\')?'
        r'["\']?'
        r'([^"\';]+)',
        disposition,
        re.IGNORECASE,
    )

    if match:
        filename = unquote(
            match.group(1)
        ).strip()

    if not filename:
        filename = unquote(
            Path(
                urlparse(
                    final_url
                ).path
            ).name
        )

    return (
        body,
        filename,
    )


def click_document_link(
    page,
    context,
    document: KEBDocument,
) -> tuple[
    bytes,
    str,
] | None:
    """
    Fallback if the signed href cannot be fetched directly.
    Find the document title on the product page and click it.
    """

    try:
        matches = page.get_by_text(
            document.title,
            exact=True,
        )

    except Exception:
        return None

    for index in range(
        min(
            matches.count(),
            20,
        )
    ):
        item = matches.nth(
            index
        )

        try:
            if not item.is_visible():
                continue

        except Exception:
            continue

        # Prefer the title link itself; otherwise locate a link in its item.
        if (
            item.evaluate(
                "el => el.tagName.toLowerCase()"
            )
            == "a"
        ):
            control = item

        else:
            try:
                container = item.locator(
                    "xpath=ancestor-or-self::*"
                    "[.//a][1]"
                )

                links = container.locator(
                    "a[href]"
                )

                if links.count() == 0:
                    continue

                control = links.first

            except Exception:
                continue

        try:
            href = control.get_attribute(
                "href"
            )

            full_url = clean_url(
                href,
                page.url,
            )

            if full_url:
                direct = fetch_with_context_request(
                    context,
                    full_url,
                )

                if direct:
                    return direct

        except Exception:
            pass

        before_pages = set(
            context.pages
        )

        try:
            with page.expect_download(
                timeout=DOWNLOAD_TIMEOUT_MS,
            ) as info:
                control.click(
                    force=True,
                    timeout=5000,
                )

            download = info.value

            try:
                failure = download.failure()

            except Exception:
                failure = None

            if not failure:
                temp = download.path()

                if temp:
                    body = Path(
                        temp
                    ).read_bytes()

                    if body:
                        return (
                            body,
                            download.suggested_filename,
                        )

        except PlaywrightTimeoutError:
            pass

        except Exception:
            pass

        page.wait_for_timeout(
            1000
        )

        new_pages = [
            opened
            for opened
            in context.pages
            if opened
            not in before_pages
        ]

        for opened in new_pages:
            try:
                opened.wait_for_load_state(
                    "domcontentloaded",
                    timeout=7000,
                )

            except Exception:
                pass

            opened_url = (
                opened.url
            )

            result = None

            if is_keb_url(
                opened_url
            ):
                result = fetch_with_context_request(
                    context,
                    opened_url,
                )

            try:
                opened.close()

            except Exception:
                pass

            if result:
                return result

    return None


# ============================================================
# SAVE DOCUMENT
# ============================================================

def extension_for_file(
    body: bytes,
    suggested_filename: str,
) -> str:
    extension = Path(
        suggested_filename
        or ""
    ).suffix.lower()

    if extension in FILE_EXTENSIONS:
        return extension

    if body.startswith(
        b"%PDF"
    ):
        return ".pdf"

    if body.startswith(
        b"PK"
    ):
        return ".zip"

    sample = body[:200].lstrip().lower()

    if (
        sample.startswith(
            b"<!doctype html"
        )
        or
        sample.startswith(
            b"<html"
        )
    ):
        return ".html"

    return ".bin"


def save_document_file(
    body: bytes,
    suggested_filename: str,
    category: str,
    folders: dict[str, Path],
) -> str:
    extension = extension_for_file(
        body,
        suggested_filename,
    )

    number = next_number(
        folders[
            category
        ],
        category,
    )

    filename = (
        f"{category} "
        f"{number}"
        f"{extension}"
    )

    destination = (
        folders[
            category
        ]
        / filename
    )

    destination.write_bytes(
        body
    )

    return filename


# ============================================================
# DEBUG REPORT
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    documents: list[KEBDocument],
    records: list[dict],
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
        f"MODEL ALIASES: {product_aliases(product_name)}",
        "",
        f"TARGET DOCUMENT ITEMS: {len(documents)}",
        "",
    ]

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
                f"Version: {document.version}",
                f"Metadata: {document.metadata}",
                f"Restricted: {document.restricted}",
                f"URL: {document.url}",
                f"Context: {document.source_context[:1200]}",
                "",
            ]
        )

    lines.extend(
        [
            "=" * 75,
            "PROCESSING RESULTS",
            "=" * 75,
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
                f"Status: {record.get('status','')}",
                f"Local: {record.get('filename','')}",
                f"Remark: {record.get('remark','')}",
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
# PROCESS ONE PRODUCT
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

    page = context.new_page()

    records = []

    try:
        clean_product_url = strip_tracking_from_product_url(
            product_url
        )

        print(
            f"  Product aliases: "
            f"{product_aliases(product_name)}"
        )

        documents = discover_keb_documents(
            page,
            product_name,
            clean_product_url,
        )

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
            "KEB DOCUMENTS DISCOVERED"
        )

        for category in CATEGORIES:
            public_count = sum(
                1
                for document
                in grouped[
                    category
                ]
                if not document.restricted
            )

            restricted_count = sum(
                1
                for document
                in grouped[
                    category
                ]
                if document.restricted
            )

            print(
                f"  {category}: "
                f"{len(grouped[category])} "
                f"({public_count} public, "
                f"{restricted_count} restricted)"
            )

        stats = {
            category: {
                "saved":
                    0,

                "restricted":
                    0,

                "failed":
                    0,
            }
            for category
            in CATEGORIES
        }

        for category in CATEGORIES:
            print()
            print(
                "=" * 68
            )

            print(
                f"PROCESSING "
                f"{category.upper()} "
                f"({len(grouped[category])})"
            )

            print(
                "=" * 68
            )

            for document in grouped[
                category
            ]:
                print(
                    f"  {document.title}"
                )

                if document.version:
                    print(
                        f"    Version: "
                        f"{document.version}"
                    )

                identity = (
                    document.identity
                )

                previous = (
                    manifest[
                        "documents"
                    ].get(
                        identity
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
                    ):
                        existing = (
                            folders[
                                old_category
                            ]
                            / filename
                        )

                        if existing.exists():
                            stats[
                                category
                            ][
                                "saved"
                            ] += 1

                            records.append(
                                {
                                    "category":
                                        category,
                                    "title":
                                        document.title,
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

                if document.restricted:
                    stats[
                        category
                    ][
                        "restricted"
                    ] += 1

                    records.append(
                        {
                            "category":
                                category,
                            "title":
                                document.title,
                            "status":
                                "Restricted",
                            "filename":
                                "",
                            "remark":
                                "KEB marks this item as Login required.",
                        }
                    )

                    print(
                        "    RESTRICTED: "
                        "KEB login required."
                    )

                    continue

                result = None

                if document.url:
                    result = fetch_with_context_request(
                        context,
                        document.url,
                    )

                if not result:
                    result = click_document_link(
                        page,
                        context,
                        document,
                    )

                if not result:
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
                            "status":
                                "Failed",
                            "filename":
                                "",
                            "remark":
                                "Public KEB document was discovered but the file could not be downloaded.",
                        }
                    )

                    print(
                        "    DOWNLOAD FAILED"
                    )

                    continue

                body, suggested_filename = (
                    result
                )

                filename = save_document_file(
                    body=body,
                    suggested_filename=(
                        suggested_filename
                    ),
                    category=category,
                    folders=folders,
                )

                manifest[
                    "documents"
                ][
                    identity
                ] = {
                    "category":
                        category,

                    "filename":
                        filename,

                    "title":
                        document.title,

                    "version":
                        document.version,

                    "metadata":
                        document.metadata,

                    "source_url":
                        document.url,
                }

                save_manifest(
                    base,
                    manifest,
                )

                stats[
                    category
                ][
                    "saved"
                ] += 1

                records.append(
                    {
                        "category":
                            category,
                        "title":
                            document.title,
                        "status":
                            "Saved",
                        "filename":
                            filename,
                        "remark":
                            "",
                    }
                )

                print(
                    f"    SAVED: "
                    f"{filename}"
                )

                time.sleep(
                    DOWNLOAD_DELAY_SECONDS
                )

        counts = {
            category:
                stats[
                    category
                ][
                    "saved"
                ]
            for category
            in CATEGORIES
        }

        counts[
            "Total"
        ] = sum(
            counts.values()
        )

        total_restricted = sum(
            values[
                "restricted"
            ]
            for values
            in stats.values()
        )

        total_failed = sum(
            values[
                "failed"
            ]
            for values
            in stats.values()
        )

        remarks = []

        if total_restricted:
            parts = []

            for category in CATEGORIES:
                count = stats[
                    category
                ][
                    "restricted"
                ]

                if count:
                    parts.append(
                        f"{category} {count}"
                    )

            remarks.append(
                "KEB login required for: "
                + ", ".join(
                    parts
                )
            )

        if total_failed:
            parts = []

            for category in CATEGORIES:
                count = stats[
                    category
                ][
                    "failed"
                ]

                if count:
                    parts.append(
                        f"{category} {count}"
                    )

            remarks.append(
                "Public download failures: "
                + ", ".join(
                    parts
                )
            )

        if not documents:
            remarks.append(
                "No target Catalog/Manual/Brochure/Datasheet "
                "items were detected in this KEB product page's "
                "Documentation section."
            )

        if (
            counts[
                "Total"
            ]
            == 0
            and
            documents
            and
            not total_restricted
            and
            not total_failed
        ):
            remarks.append(
                "No public target document files were saved."
            )

        status = (
            "Complete"
            if (
                counts[
                    "Total"
                ]
                > 0
                and
                total_restricted
                == 0
                and
                total_failed
                == 0
            )
            else
            "Review"
        )

        write_debug_report(
            product_name,
            clean_product_url,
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

    if TEST_LIMIT is not None:
        target = target.head(
            TEST_LIMIT
        )

    results = load_results()

    print(
        "=" * 72
    )

    print(
        "KEB PRODUCT DOCUMENT SCRAPER"
    )

    print(
        "=" * 72
    )

    print(
        f"KEB products selected: "
        f"{len(target)}"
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
                    "#" * 72
                )

                print(
                    f"PRODUCT "
                    f"{position}/"
                    f"{total_products}: "
                    f"{product_name}"
                )

                print(
                    "#" * 72
                )

                if (
                    not product_url
                    or
                    not is_keb_url(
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
                            "Missing or invalid official "
                            "KEB product URL.",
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
        "=" * 72
    )

    print(
        "RUN FINISHED"
    )

    print(
        "=" * 72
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
