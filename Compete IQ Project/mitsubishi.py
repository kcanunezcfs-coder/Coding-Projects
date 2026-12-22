#!/usr/bin/env python3
"""
MITSUBISHI ELECTRIC PRODUCT DOCUMENT SCRAPER
============================================

Accuracy-first scraper for the Mitsubishi Electric rows in
"Asset Product List.xlsx".

Workbook competitor:
    Mitsubishi Electric

Target categories:
    Datasheet
    Manual
    Brochure
    Catalogue

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Mitsubishi Electric\\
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

Mitsubishi Electric FA structure
--------------------------------
Mitsubishi Electric exposes product documentation through official FA download
search pages such as:

    https://www.mitsubishielectric.com/fa/download/search.page
        ?kisyu=/servo&mode=manual&category1=MR-J5

and:

    https://www.mitsubishielectric.com/fa/download/search.page
        ?kisyu=/inv&mode=manual&category1=FREQROL-E800

Those result pages expose direct official PDFs under:
    https://www.mitsubishielectric.com/dl/fa/document/...
or:
    https://dl.mitsubishielectric.com/dl/fa/document/...

This scraper:
    1. Reads the exact Mitsubishi Electric product page from the workbook.
    2. Discovers any product-specific Mitsubishi FA download-search links.
    3. Adds known official family-filtered search URLs for completeness.
    4. Collects ALL English PDF manuals and catalog/brochure items from those
       exact family-filtered result pages.
    5. Rejects technical bulletins, CAD, software, e-Manual-only artifacts,
       Japanese/Chinese/etc. documents, and unrelated product families.
    6. Keeps different manuals/revisions but removes exact file duplicates.
    7. Uses simple local file names:
           Manual 1.pdf
           Catalogue 1.pdf
           Brochure 1.pdf
           Datasheet 1.pdf
    8. Resumes safely using a per-product manifest.

Install:
    python -m pip install pandas openpyxl playwright
    python -m playwright install chromium

Run:
    python mitsubishi_electric_scraper.py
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
    parse_qsl,
    quote,
    urlencode,
    unquote,
    urljoin,
    urlparse,
    urlunparse,
)

import pandas as pd
from playwright.sync_api import (
    sync_playwright,
)


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR = "Mitsubishi Electric"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)
COMPETITOR_FOLDER = "Mitsubishi Electric"

RESULTS_FILE = BASE_DIR / "mitsubishi_electric_scraping_results.xlsx"
ERROR_LOG = BASE_DIR / "mitsubishi_electric_scraping_errors.log"
DEBUG_FOLDER = BASE_DIR / "mitsubishi_electric_scraper_debug"

# Validate the first five products first.
# Change to None after checking the results.
TEST_LIMIT = 5

# Optional exact one-product test:
# ONLY_PRODUCT = "MELSERVO-J5"
ONLY_PRODUCT = None

HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
PAGE_WAIT_MS = 1600
PRODUCT_DELAY_SECONDS = 1.3
DOWNLOAD_DELAY_SECONDS = 0.15

MAX_FILE_MB = 350
MAX_SCROLL_ROUNDS = 18
MAX_RESULT_LINKS = 6000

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

OFFICIAL_HOST_SUFFIXES = (
    "mitsubishielectric.com",
)

PDF_EXTENSIONS = (
    ".pdf",
)


# ============================================================
# KNOWN OFFICIAL DOWNLOAD FILTERS
# ============================================================

# category1 values are the official Mitsubishi FA download-search filters.
#
# Some workbook rows represent a broader family page that contains more than
# one current/subfamily.  Those rows intentionally use multiple category1
# filters so the scraper covers the whole family represented by the workbook.
PRODUCT_FILTERS = {
    "MELSERVO-J5": {
        "kisyu": "/servo",
        "categories": [
            "MR-J5",
        ],
        "aliases": [
            "MELSERVO-J5",
            "MR-J5",
        ],
    },

    "MELSERVO-JET": {
        "kisyu": "/servo",
        "categories": [
            "MR-JET",
        ],
        "aliases": [
            "MELSERVO-JET",
            "MR-JET",
        ],
    },

    "MELSERVO-J4": {
        "kisyu": "/servo",
        "categories": [
            "MR-J4",
        ],
        "aliases": [
            "MELSERVO-J4",
            "MR-J4",
        ],
    },

    "MELSERVO-JE": {
        "kisyu": "/servo",
        "categories": [
            "MR-JE",
        ],
        "aliases": [
            "MELSERVO-JE",
            "MR-JE",
        ],
    },

    "FR-A800 Series": {
        "kisyu": "/inv",
        "categories": [
            "FREQROL-A800",
        ],
        "aliases": [
            "FR-A800",
            "FREQROL-A800",
        ],
    },

    "FR-A800 Plus Series": {
        "kisyu": "/inv",
        "categories": [
            "FREQROL-A800 Plus",
            "FREQROL-A800 PLUS",
            "FR-A800 Plus Series",
        ],
        "aliases": [
            "FR-A800 Plus",
            "FREQROL-A800 Plus",
            "FR-A800-P",
        ],
    },

    "FR-F Series": {
        "kisyu": "/inv",
        "categories": [
            "FREQROL-F800",
            "FREQROL-F700PJ",
        ],
        "aliases": [
            "FR-F800",
            "FREQROL-F800",
            "FR-F700PJ",
            "FREQROL-F700PJ",
        ],
    },

    "FR-E Series": {
        "kisyu": "/inv",
        "categories": [
            "FREQROL-E800",
        ],
        "aliases": [
            "FR-E800",
            "FREQROL-E800",
        ],
    },

    "FR-D Series": {
        "kisyu": "/inv",
        "categories": [
            "FREQROL-D800",
            "FREQROL-D700",
        ],
        "aliases": [
            "FR-D800",
            "FREQROL-D800",
            "FR-D700",
            "FREQROL-D700",
        ],
    },

    "FR-CS Series": {
        "kisyu": "/inv",
        "categories": [
            "FREQROL-CS80",
            "FR-CS80 Series",
        ],
        "aliases": [
            "FR-CS80",
            "FREQROL-CS80",
        ],
    },

    "FR-XC Series": {
        "kisyu": "/inv",
        "categories": [
            "FR-XC Series",
            "FREQROL-XC",
            "FR-XC",
        ],
        "aliases": [
            "FR-XC",
            "FREQROL-XC",
        ],
    },
}


# ============================================================
# CLASSIFICATION
# ============================================================

BROCHURE_TERMS = (
    "brochure",
    "leaflet",
    "flyer",
    "product guide",
    "selection guide",
    "function guide",
)

DATASHEET_TERMS = (
    "datasheet",
    "data sheet",
    "technical data sheet",
    "specification sheet",
)

NON_TARGET_TERMS = (
    "technical bulletin",
    "sales and service",
    "new product release",
    "information for replacement",
    "cad data",
    "cad",
    "software",
    "sample library",
    "firmware",
    "certificate",
    "declaration",
    "e-manual",
    "emual",
)

# Some general manuals appear in filtered family results but are not truly
# product-specific.  Keep installation/safety manuals only when the result card
# or category filter identifies the current family.
MANUAL_TERMS = (
    "manual",
    "instruction",
    "instructions",
    "guideline",
    "guide",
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


def is_mitsubishi_url(url: str) -> bool:
    try:
        host = (
            urlparse(url).hostname
            or ""
        ).lower()
    except Exception:
        return False

    return (
        host == "mitsubishielectric.com"
        or host.endswith(
            ".mitsubishielectric.com"
        )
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


def canonical_url(
    raw_url: str,
    base: str = "",
) -> str:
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


def is_official_pdf(
    url: str,
) -> bool:
    if not url:
        return False

    if not is_mitsubishi_url(
        url
    ):
        return False

    parsed = urlparse(
        url
    )

    path = unquote(
        parsed.path
    ).lower()

    return (
        path.endswith(
            ".pdf"
        )
        and
        (
            "/dl/fa/document/"
            in path
            or
            "/fa/document/"
            in path
        )
    )


# ============================================================
# PRODUCT ALIASES / MATCHING
# ============================================================

def product_config(
    product_name: str,
) -> dict:
    config = PRODUCT_FILTERS.get(
        product_name
    )

    if config:
        return config

    # Conservative fallback derived from product naming.
    lower = product_name.lower()

    if "melservo" in lower:
        kisyu = "/servo"
    else:
        kisyu = "/inv"

    return {
        "kisyu":
            kisyu,

        "categories":
            [],

        "aliases":
            [
                product_name,
            ],
    }


def product_aliases(
    product_name: str,
) -> list[str]:
    config = product_config(
        product_name
    )

    aliases = [
        product_name,
        *config.get(
            "aliases",
            [],
        ),
    ]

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


def text_matches_product(
    product_name: str,
    text: str,
) -> bool:
    text = str(
        text
        or ""
    )

    for alias in product_aliases(
        product_name
    ):
        try:
            if alias_regex(
                alias
            ).search(
                text
            ):
                return True
        except Exception:
            continue

    return False


# ============================================================
# SEARCH URL GENERATION
# ============================================================

SEARCH_BASE = (
    "https://www.mitsubishielectric.com/"
    "fa/download/search.page"
)


def build_search_url(
    kisyu: str,
    mode: str,
    category1: str = "",
    word: str = "",
) -> str:
    params = {
        "kisyu": kisyu,
        "mode": mode,
        "lang": "2",
        "sort": "0",
        "style": "0",
    }

    if category1:
        params[
            "category1"
        ] = category1

    if word:
        params[
            "word"
        ] = word

    return (
        SEARCH_BASE
        + "?"
        + urlencode(
            params
        )
    )


def generated_search_urls(
    product_name: str,
) -> list[
    tuple[
        str,
        str,
        str,
    ]
]:
    """
    Returns tuples:
        (url, mode, filter_label)
    """

    config = product_config(
        product_name
    )

    kisyu = config[
        "kisyu"
    ]

    categories = config.get(
        "categories",
        [],
    )

    output = []

    for category in categories:
        for mode in (
            "manual",
            "catalog",
        ):
            output.append(
                (
                    build_search_url(
                        kisyu=kisyu,
                        mode=mode,
                        category1=category,
                    ),
                    mode,
                    category,
                )
            )

    # Word-search fallback. Useful if Mitsubishi changes a category1 label.
    primary_alias = (
        product_aliases(
            product_name
        )[1]
        if len(
            product_aliases(
                product_name
            )
        ) > 1
        else product_name
    )

    for mode in (
        "manual",
        "catalog",
    ):
        output.append(
            (
                build_search_url(
                    kisyu=kisyu,
                    mode=mode,
                    word=primary_alias,
                ),
                mode,
                f"word:{primary_alias}",
            )
        )

    # Deduplicate URLs.
    seen = set()
    unique = []

    for item in output:
        key = canonical_url(
            item[0]
        )

        if key in seen:
            continue

        seen.add(
            key
        )
        unique.append(
            item
        )

    return unique


# ============================================================
# DOCUMENT MODEL
# ============================================================

@dataclass
class MitsubishiDocument:
    title: str
    category: str
    url: str
    source_url: str
    source_mode: str
    filter_label: str
    context: str

    @property
    def identity(
        self,
    ) -> str:
        return hashlib.sha1(
            canonical_url(
                self.url
            ).encode(
                "utf-8"
            )
        ).hexdigest()


class DocumentStore:
    def __init__(
        self,
        product_name: str,
    ):
        self.product_name = (
            product_name
        )

        self.documents: dict[
            str,
            MitsubishiDocument
        ] = {}

    def add(
        self,
        title: str,
        url: str,
        source_url: str,
        source_mode: str,
        filter_label: str,
        context: str,
        authoritative_filter: bool,
    ) -> None:
        url = clean_url(
            url
        )

        if not is_official_pdf(
            url
        ):
            return

        title = normalize_space(
            title
        )

        context = normalize_space(
            context
        )

        if not title:
            title = unquote(
                Path(
                    urlparse(
                        url
                    ).path
                ).name
            )

        lower_title = (
            title.lower()
        )

        lower_context = (
            context.lower()
        )

        if any(
            term in lower_title
            for term
            in NON_TARGET_TERMS
        ):
            return

        # Search pages are explicitly English (lang=2), but also require the
        # rendered card to identify English where Mitsubishi shows it.
        if (
            "japanese"
            in lower_context
            or
            "chinese"
            in lower_context
        ) and (
            "english"
            not in lower_context
        ):
            return

        if source_mode == "manual":
            category = "Manual"

        elif source_mode == "catalog":
            if any(
                term in lower_title
                for term
                in BROCHURE_TERMS
            ):
                category = "Brochure"

            elif any(
                term in lower_title
                for term
                in DATASHEET_TERMS
            ):
                category = "Datasheet"

            else:
                category = "Catalogue"

        else:
            # Product-page direct link fallback.
            if any(
                term in lower_title
                for term
                in BROCHURE_TERMS
            ):
                category = "Brochure"

            elif any(
                term in lower_title
                for term
                in DATASHEET_TERMS
            ):
                category = "Datasheet"

            elif "catalog" in lower_title:
                category = "Catalogue"

            elif any(
                term in lower_title
                for term
                in MANUAL_TERMS
            ):
                category = "Manual"

            else:
                return

        # A valid category1 filter is authoritative for the FAMILY.
        # Word-search fallback must explicitly contain the exact model/family.
        if not authoritative_filter:
            match_text = (
                f"{title} "
                f"{context} "
                f"{unquote(urlparse(url).path)}"
            )

            if not text_matches_product(
                self.product_name,
                match_text,
            ):
                return

        document = MitsubishiDocument(
            title=title,
            category=category,
            url=url,
            source_url=source_url,
            source_mode=source_mode,
            filter_label=filter_label,
            context=context,
        )

        key = (
            document.identity
        )

        if key in self.documents:
            existing = self.documents[
                key
            ]

            if (
                len(
                    document.title
                )
                >
                len(
                    existing.title
                )
            ):
                existing.title = (
                    document.title
                )

            return

        self.documents[
            key
        ] = document

    def values(
        self,
    ) -> list[
        MitsubishiDocument
    ]:
        return list(
            self.documents.values()
        )


# ============================================================
# DOM HELPERS
# ============================================================

def slow_scroll(
    page,
) -> None:
    last_height = 0
    unchanged = 0

    for _ in range(
        MAX_SCROLL_ROUNDS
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
                750,
            )
        except Exception:
            pass

        page.wait_for_timeout(
            160
        )

        if unchanged >= 4:
            break


def result_card_context(
    anchor,
) -> str:
    """
    Mitsubishi search-result PDFs live inside repeated result blocks containing:
        Title
        Published
        family/category
        version/language
        PDF
        document number/file size
        Target products

    Climb to the smallest useful ancestor containing several of those signals.
    """

    try:
        return normalize_space(
            anchor.evaluate(
                """
                el => {
                    let node = el;
                    let fallback = '';

                    for (
                        let i = 0;
                        i < 10 && node;
                        i++, node = node.parentElement
                    ) {
                        const text =
                            (node.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (
                            !text
                            ||
                            text.length < 5
                            ||
                            text.length > 8000
                        ) {
                            continue;
                        }

                        if (
                            !fallback
                            &&
                            text.length <= 2500
                        ) {
                            fallback = text;
                        }

                        let score = 0;

                        if (/Published/i.test(text)) score++;
                        if (/English/i.test(text)) score++;
                        if (/Target products/i.test(text)) score++;
                        if (/PDF/i.test(text)) score++;
                        if (/Ver\\./i.test(text)) score++;

                        if (
                            score >= 3
                            &&
                            text.length <= 5000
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


def title_from_card(
    context: str,
    anchor_text: str,
    url: str,
) -> str:
    context = str(
        context
        or ""
    )

    anchor_text = normalize_space(
        anchor_text
    )

    if (
        anchor_text
        and
        anchor_text.casefold()
        not in {
            "pdf",
            "download",
            "file",
        }
        and
        not re.fullmatch(
            r"[A-Z0-9()\-]+"
            r"\s*\(\d+(?:\.\d+)?MB\)",
            anchor_text,
            re.IGNORECASE,
        )
    ):
        return anchor_text

    # Search-result card text is flattened.  The title normally appears before
    # "Published".
    match = re.search(
        r"^\s*(.+?)\s+"
        r"Published[:：]",
        context,
        re.IGNORECASE,
    )

    if match:
        title = normalize_space(
            match.group(1)
        )

        if title:
            return title

    # If "Published" is omitted, try before version/language marker.
    match = re.search(
        r"^\s*(.+?)\s+"
        r"(?:Ver\.|English\b)",
        context,
        re.IGNORECASE,
    )

    if match:
        title = normalize_space(
            match.group(1)
        )

        if title:
            return title

    return unquote(
        Path(
            urlparse(
                url
            ).path
        ).name
    )


# ============================================================
# PRODUCT PAGE SEARCH-LINK DISCOVERY
# ============================================================

def discover_search_links_from_product_page(
    context,
    product_name: str,
    product_url: str,
) -> list[
    tuple[
        str,
        str,
        str,
    ]
]:
    page = context.new_page()

    output = []

    try:
        print(
            f"  Opening product page: "
            f"{product_url}"
        )

        page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            PAGE_WAIT_MS
        )

        slow_scroll(
            page
        )

        anchors = page.locator(
            "a[href]"
        )

        for index in range(
            min(
                anchors.count(),
                5000,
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

                if (
                    not full_url
                    or
                    not is_mitsubishi_url(
                        full_url
                    )
                ):
                    continue

                parsed = urlparse(
                    full_url
                )

                if (
                    "/fa/download/search.page"
                    not in parsed.path.lower()
                ):
                    continue

                query = parse_qs(
                    parsed.query
                )

                mode = (
                    query.get(
                        "mode",
                        [""],
                    )[0]
                    .strip()
                    .lower()
                )

                if mode not in {
                    "manual",
                    "catalog",
                }:
                    # Infer from nearby link label.
                    try:
                        label = normalize_space(
                            anchor.inner_text(
                                timeout=400
                            )
                        ).lower()
                    except Exception:
                        label = ""

                    if "manual" in label:
                        mode = "manual"

                    elif "catalog" in label:
                        mode = "catalog"

                    else:
                        continue

                category1 = (
                    query.get(
                        "category1",
                        [""],
                    )[0]
                )

                output.append(
                    (
                        full_url,
                        mode,
                        (
                            category1
                            or
                            "product-page"
                        ),
                    )
                )

            except Exception:
                continue

        return output

    except Exception as error:
        log_error(
            f"{product_name} | "
            f"{product_url} | "
            f"product page | "
            f"{error}"
        )

        return []

    finally:
        page.close()


# ============================================================
# SEARCH RESULT PAGE PARSING
# ============================================================

def collect_search_page(
    context,
    product_name: str,
    search_url: str,
    mode: str,
    filter_label: str,
    store: DocumentStore,
) -> int:
    page = context.new_page()

    before = len(
        store.values()
    )

    try:
        print(
            f"  {mode.upper()} filter: "
            f"{filter_label}"
        )

        page.goto(
            search_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1800
        )

        slow_scroll(
            page
        )

        anchors = page.locator(
            "a[href]"
        )

        # A category1 URL is authoritative only if the rendered result page
        # appears to recognize that exact category/family. If Mitsubishi ignores
        # an invalid category label and returns broad results, switch to strict
        # per-card product matching.
        authoritative_filter = False

        if (
            filter_label
            and
            not filter_label.startswith(
                "word:"
            )
        ):
            try:
                body_preview = page.locator(
                    "body"
                ).inner_text(
                    timeout=5000
                )

            except Exception:
                body_preview = ""

            authoritative_filter = (
                text_matches_product(
                    product_name,
                    body_preview[:12000],
                )
                or
                normalized(
                    filter_label
                )
                in normalized(
                    body_preview[:12000]
                )
            )

        for index in range(
            min(
                anchors.count(),
                MAX_RESULT_LINKS,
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

                if not is_official_pdf(
                    full_url
                ):
                    continue

                # Ignore e-manual and non-PDF representations.
                lower_url = (
                    full_url.lower()
                )

                if (
                    "emanual"
                    in lower_url
                    or
                    "/ema/"
                    in lower_url
                ):
                    continue

                context_text = result_card_context(
                    anchor
                )

                try:
                    anchor_text = normalize_space(
                        anchor.inner_text(
                            timeout=400
                        )
                    )

                except Exception:
                    anchor_text = ""

                title = title_from_card(
                    context_text,
                    anchor_text,
                    full_url,
                )

                # Avoid other language variants on broad/word searches.
                if (
                    "english"
                    not in context_text.lower()
                    and
                    re.search(
                        r"(?:japanese|chinese|korean|german|french)",
                        context_text,
                        re.IGNORECASE,
                    )
                ):
                    continue

                store.add(
                    title=title,
                    url=full_url,
                    source_url=search_url,
                    source_mode=mode,
                    filter_label=filter_label,
                    context=context_text,
                    authoritative_filter=authoritative_filter,
                )

            except Exception:
                continue

        return (
            len(
                store.values()
            )
            - before
        )

    except Exception as error:
        log_error(
            f"{product_name} | "
            f"{search_url} | "
            f"search page | "
            f"{error}"
        )

        return 0

    finally:
        page.close()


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
        / "_mitsubishi_electric_manifest.json"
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


# ============================================================
# RESULTS XLSX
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
# DOWNLOAD
# ============================================================

def fetch_document(
    context,
    document: MitsubishiDocument,
) -> tuple[
    bytes,
    str,
] | None:
    try:
        response = context.request.get(
            document.url,
            timeout=180000,
            fail_on_status_code=False,
            max_redirects=12,
            headers={
                "Referer":
                    document.source_url,
            },
        )

    except Exception:
        return None

    if response.status >= 400:
        return None

    body = response.body()

    if not body:
        return None

    if (
        len(body)
        >
        MAX_FILE_MB
        * 1024
        * 1024
    ):
        return None

    content_type = (
        response.headers.get(
            "content-type",
            "",
        )
        .lower()
    )

    if (
        "text/html"
        in content_type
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
                    response.url
                    or document.url
                ).path
            ).name
        )

    return (
        body,
        filename,
    )


def determine_extension(
    body: bytes,
    suggested_filename: str,
) -> str:
    extension = Path(
        suggested_filename
        or ""
    ).suffix.lower()

    if extension == ".pdf":
        return ".pdf"

    if body.startswith(
        b"%PDF"
    ):
        return ".pdf"

    return ".bin"


def existing_hash_record(
    manifest: dict,
    file_hash: str,
    folders: dict[str, Path],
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
    suggested_filename: str,
    document: MitsubishiDocument,
    folders: dict[str, Path],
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

    extension = determine_extension(
        body,
        suggested_filename,
    )

    number = next_number(
        folders[
            document.category
        ],
        document.category,
    )

    filename = (
        f"{document.category} "
        f"{number}"
        f"{extension}"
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
# DEBUG REPORT
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    search_urls: list[
        tuple[
            str,
            str,
            str,
        ]
    ],
    documents: list[
        MitsubishiDocument
    ],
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
        f"ALIASES: {product_aliases(product_name)}",
        f"CONFIG: {json.dumps(product_config(product_name), ensure_ascii=False)}",
        "",
        f"SEARCH PAGES: {len(search_urls)}",
        "",
    ]

    for index, item in enumerate(
        search_urls,
        1,
    ):
        url, mode, label = item

        lines.extend(
            [
                (
                    f"{index}. "
                    f"{mode.upper()} | "
                    f"{label}"
                ),
                url,
                "",
            ]
        )

    lines.extend(
        [
            "=" * 80,
            f"TARGET DOCUMENTS: {len(documents)}",
            "=" * 80,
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
                f"Filter: {document.filter_label}",
                f"Mode: {document.source_mode}",
                f"URL: {document.url}",
                f"Context: {document.context[:1200]}",
                "",
            ]
        )

    lines.extend(
        [
            "=" * 80,
            "DOWNLOAD RESULTS",
            "=" * 80,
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

    records = []

    try:
        print(
            f"  Product aliases: "
            f"{product_aliases(product_name)}"
        )

        store = DocumentStore(
            product_name
        )

        # 1) Search links actually embedded by the product page.
        product_links = (
            discover_search_links_from_product_page(
                context,
                product_name,
                product_url,
            )
        )

        # 2) Known official filtered URLs + word-search fallback.
        generated = (
            generated_search_urls(
                product_name
            )
        )

        all_searches = []
        seen = set()

        for item in (
            product_links
            + generated
        ):
            key = canonical_url(
                item[0]
            )

            if key in seen:
                continue

            seen.add(
                key
            )

            all_searches.append(
                item
            )

        print(
            f"  Mitsubishi FA search pages: "
            f"{len(all_searches)}"
        )

        for (
            search_url,
            mode,
            filter_label,
        ) in all_searches:
            collect_search_page(
                context,
                product_name,
                search_url,
                mode,
                filter_label,
                store,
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
            "MITSUBISHI ELECTRIC DOCUMENTS DISCOVERED"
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
                                "available"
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

                result = fetch_document(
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
                                "Official Mitsubishi Electric PDF was found "
                                "but the file request failed.",
                        }
                    )

                    print(
                        "    DOWNLOAD FAILED"
                    )

                    continue

                (
                    body,
                    suggested_filename,
                ) = result

                (
                    filename,
                    saved_new,
                    file_hash,
                ) = save_download(
                    body=body,
                    suggested_filename=(
                        suggested_filename
                    ),
                    document=document,
                    folders=folders,
                    manifest=manifest,
                )

                if saved_new:
                    print(
                        f"    SAVED: "
                        f"{filename}"
                    )

                else:
                    stats[
                        category
                    ][
                        "duplicates"
                    ] += 1

                    print(
                        f"    EXACT DUPLICATE: "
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

                    "source_url":
                        document.url,

                    "search_url":
                        document.source_url,

                    "filter":
                        document.filter_label,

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

        if total_found == 0:
            remarks.append(
                "No target Mitsubishi Electric Datasheet/Manual/"
                "Brochure/Catalogue was discovered."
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
            all_searches,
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
        "=" * 78
    )
    print(
        "MITSUBISHI ELECTRIC PRODUCT DOCUMENT SCRAPER"
    )
    print(
        "=" * 78
    )

    print(
        f"Mitsubishi Electric products selected: "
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
                    "#" * 78
                )

                print(
                    f"PRODUCT "
                    f"{position}/"
                    f"{total_products}: "
                    f"{product_name}"
                )

                print(
                    "#" * 78
                )

                if (
                    not product_url
                    or
                    not is_mitsubishi_url(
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
                            "Missing or invalid official Mitsubishi Electric "
                            "product URL.",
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
        "=" * 78
    )

    print(
        "RUN FINISHED"
    )

    print(
        "=" * 78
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
