#!/usr/bin/env python3
"""
BOSCH REXROTH PRODUCT DOCUMENT SCRAPER
======================================

Reads Bosch Rexroth rows from:
    Asset Product List.xlsx

IMPORTANT:
The current workbook spells the competitor as:
    Bosch Rexorth

This script accepts:
    Bosch Rexorth
    Bosch Rexroth
    Bosch Rexort

Current workbook products:
    XCS2-F single-axis converter
    XCS2-H single-axis converter
    XCD Double-Axis Converter
    XMV DC/DC Converter
    HMU05 Universal Converter
    HDD

Target folders:
    Datasheet
    Manual
    Brochure
    Catalogue

Official sources only:
    store.boschrexroth.com
    www.boschrexroth.com
    docs.automation.boschrexroth.com
    apps.boschrexroth.com

Discovery strategy:
    1. Exact Bosch Rexroth Store product page from the workbook.
    2. Official links exposed by that page.
    3. Official Bosch Rexroth documentation/download discovery using the exact
       product/family name.
    4. Strict official-domain search fallback for Bosch Rexroth documents only.

The script recognizes shared family documents where Bosch Rexroth itself uses
one manual for several products, for example:
    ctrlX DRIVE Drive Systems - Project Planning Manual
    R911386579

and:
    ctrlX DRIVE DC/DC Converter XMV - Application Manual
    R911413650

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Bosch Rexroth\\
    <Product Name>\\
        Datasheet\\
        Manual\\
        Brochure\\
        Catalogue\\

Local filenames:
    Datasheet 1.pdf
    Manual 1.pdf
    Brochure 1.pdf
    Catalogue 1.pdf

Install:
    python -m pip install pandas openpyxl requests playwright
    python -m playwright install chromium

Run:
    python bosch_rexroth.py
"""

from __future__ import annotations

import hashlib
import html
import json
import os
import re
import time
import xml.etree.ElementTree as ET

from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import (
    parse_qs,
    parse_qsl,
    quote_plus,
    urlencode,
    unquote,
    urljoin,
    urlparse,
    urlunparse,
)

import pandas as pd
import requests
from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError,
    Error as PlaywrightError,
)
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR_KEYS = {
    "bosch rexorth",
    "bosch rexroth",
    "bosch rexort",
}

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)
COMPETITOR_FOLDER = "Bosch Rexroth"

RESULTS_FILE = BASE_DIR / "bosch_rexroth_scraping_results.xlsx"
ERROR_LOG = BASE_DIR / "bosch_rexroth_scraping_errors.log"
DEBUG_FOLDER = BASE_DIR / "bosch_rexroth_scraper_debug"

# Test five first. Change to None to process all six.
TEST_LIMIT = 5

# Example:
# ONLY_PRODUCT = "XMV DC/DC Converter"
ONLY_PRODUCT = None

HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
DOWNLOAD_TIMEOUT_MS = 180000
PRODUCT_DELAY_SECONDS = 1.0
DOWNLOAD_DELAY_SECONDS = 0.10

MAX_FILE_MB = 500
MAX_SEARCH_RESULTS = 60
MAX_PAGE_LINKS = 7000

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

OFFICIAL_HOSTS = {
    "store.boschrexroth.com",
    "www.boschrexroth.com",
    "boschrexroth.com",
    "docs.automation.boschrexroth.com",
    "apps.boschrexroth.com",
}


# ============================================================
# PRODUCT CONFIG
# ============================================================

PRODUCT_CONFIG = {
    "XCS2-F single-axis converter": {
        "aliases": [
            "XCS2-F",
            "XCS2 F",
            "ctrlX DRIVE XCS2-F",
            "ctrlX DRIVE compact XCS2-F",
        ],
        "family_terms": [
            "ctrlX DRIVE Drive Systems",
            "ctrlX DRIVE product information servo drives",
            "ctrlX DRIVE Product information",
        ],
        "material_numbers": [
            "R911386579",
        ],
    },

    "XCS2-H single-axis converter": {
        "aliases": [
            "XCS2-H",
            "XCS2 H",
            "ctrlX DRIVE XCS2-H",
            "ctrlX DRIVE compact XCS2-H",
        ],
        "family_terms": [
            "ctrlX DRIVE Drive Systems",
            "ctrlX DRIVE product information servo drives",
            "ctrlX DRIVE Product information",
        ],
        "material_numbers": [
            "R911386579",
        ],
    },

    "XCD Double-Axis Converter": {
        "aliases": [
            "XCD",
            "XCD2",
            "ctrlX DRIVE XCD",
            "ctrlX DRIVE XCD2",
            "double-axis converter XCD",
            "double-axis converter XCD2",
        ],
        "family_terms": [
            "ctrlX DRIVE Drive Systems",
            "ctrlX DRIVE product information servo drives",
            "ctrlX DRIVE Product information",
        ],
        "material_numbers": [
            "R911386579",
        ],
    },

    "XMV DC/DC Converter": {
        "aliases": [
            "XMV",
            "XMV2",
            "ctrlX DRIVE XMV",
            "ctrlX DRIVE XMV2",
            "DC/DC converter XMV",
            "DC/DC converter XMV2",
        ],
        "family_terms": [
            "ctrlX DRIVE DC/DC converter XMV",
            "ctrlX DRIVE Drive Systems",
            "ctrlX DRIVE Product information",
        ],
        "material_numbers": [
            "R911413650",
            "R911386579",
        ],
    },

    "HMU05 Universal Converter": {
        "aliases": [
            "HMU05",
            "HMU05 Universal Converter",
            "HMU05 universal inverter",
            "IndraDrive ML HMU05",
        ],
        "family_terms": [
            "IndraDrive ML Drive Systems with HMU05",
            "Rexroth IndraDrive ML HMU05",
            "DOK-INDRV*-HXX05",
        ],
        "material_numbers": [
            "R911344279",
        ],
    },

    "HDD": {
        "aliases": [
            "HDD",
            "HDD02",
            "HDD02.2",
            "DIAX04 HDD",
            "Diax 04 HDD",
        ],
        "family_terms": [
            "Diax 04 HDD and HDS Controllers",
            "DIAX04 HDD and HDS",
            "DOK-DIAX04-HDD+HDS",
        ],
        "material_numbers": [],
    },
}


# ============================================================
# CLASSIFICATION
# ============================================================

MANUAL_TERMS = (
    "manual",
    "project planning",
    "application manual",
    "application description",
    "operating instructions",
    "operating instruction",
    "instruction manual",
    "installation",
    "commissioning",
    "reference manual",
    "functional description",
)

DATASHEET_TERMS = (
    "technical data",
    "product information",
    "data sheet",
    "datasheet",
    "specification",
    "specifications",
)

BROCHURE_TERMS = (
    "brochure",
    "fact sheet",
    "flyer",
    "product overview",
)

CATALOGUE_TERMS = (
    "catalog",
    "catalogue",
    "selection guide",
)

NON_TARGET_TERMS = (
    "security guideline",
    "security instructions",
    "release notes",
    "release note",
    "firmware",
    "software",
    "eplan",
    "cad",
    "drawing",
    "certificate",
    "certification",
    "declaration",
    "repair",
    "spare part",
    "spare parts",
    "community",
    "how-to",
    "how to",
    "faq",
    "whitepaper",
    "white paper",
)

NON_ENGLISH_MARKERS = (
    "-de-p",
    "_de.",
    "_de_",
    "lang=deu",
    "lang=ger",
    "-fr-p",
    "_fr.",
    "_fr_",
    "lang=fra",
    "-it-p",
    "_it.",
    "_it_",
    "-es-p",
    "_es.",
    "_es_",
    "-pt-p",
    "_pt.",
    "_pt_",
    "-zh-p",
    "_zh.",
    "_zh_",
    "-cn-p",
    "_cn.",
    "_cn_",
    "-ja-p",
    "_ja.",
    "_ja_",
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


def clean_url(
    raw_url: str,
    base: str = "",
) -> str:
    if not raw_url:
        return ""

    value = html.unescape(
        str(raw_url)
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
) -> str:
    url = clean_url(
        raw_url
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


def is_official_url(
    url: str,
) -> bool:
    try:
        host = (
            urlparse(
                url
            ).hostname
            or ""
        ).lower()
    except Exception:
        return False

    return (
        host in OFFICIAL_HOSTS
        or host.endswith(
            ".boschrexroth.com"
        )
    )


def is_store_url(
    url: str,
) -> bool:
    try:
        host = (
            urlparse(
                url
            ).hostname
            or ""
        ).lower()
    except Exception:
        return False

    return (
        host
        ==
        "store.boschrexroth.com"
    )


def looks_downloadable(
    url: str,
) -> bool:
    if (
        not url
        or
        not is_official_url(
            url
        )
    ):
        return False

    parsed = urlparse(
        url
    )

    path = unquote(
        parsed.path
    ).lower()

    host = (
        parsed.hostname
        or ""
    ).lower()

    if (
        host
        ==
        "docs.automation.boschrexroth.com"
        and
        "/pdf/document/"
        in path
    ):
        return True

    if (
        path.endswith(
            ".pdf"
        )
        or
        ".pdf/"
        in path
    ):
        return True

    if (
        host.endswith(
            "boschrexroth.com"
        )
        and
        "/documents/"
        in path
    ):
        return True

    return False


def english_allowed(
    url: str,
    title: str,
) -> bool:
    text = (
        f"{unquote(url)} "
        f"{title}"
    ).lower()

    if any(
        marker in text
        for marker in NON_ENGLISH_MARKERS
    ):
        return False

    # Explicit English indicators are strongly preferred.
    if (
        "lang=eng"
        in text
        or
        "-en-p"
        in text
        or
        "_en."
        in text
        or
        "_en_"
        in text
        or
        "english"
        in text
    ):
        return True

    # Bosch's English store/search pages often serve URLs without language
    # suffixes, so unknown language is allowed unless another language is
    # explicitly marked.
    return True


# ============================================================
# PRODUCT MATCHING
# ============================================================

def product_config(
    product_name: str,
) -> dict:
    return PRODUCT_CONFIG.get(
        product_name,
        {
            "aliases": [
                product_name,
            ],
            "family_terms": [],
            "material_numbers": [],
        },
    )


def product_aliases(
    product_name: str,
) -> list[str]:
    return list(
        dict.fromkeys(
            normalize_space(
                item
            )
            for item
            in (
                [
                    product_name,
                ]
                +
                product_config(
                    product_name
                ).get(
                    "aliases",
                    [],
                )
            )
            if normalize_space(
                item
            )
        )
    )


def family_terms(
    product_name: str,
) -> list[str]:
    return product_config(
        product_name
    ).get(
        "family_terms",
        [],
    )


def material_numbers(
    product_name: str,
) -> list[str]:
    return product_config(
        product_name
    ).get(
        "material_numbers",
        [],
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

    body = r"[\s_/\-*+.]*".join(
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
    value = str(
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
                value
            ):
                return True
        except Exception:
            continue

    for term in family_terms(
        product_name
    ):
        if normalized(
            term
        ) in normalized(
            value
        ):
            return True

    for material in material_numbers(
        product_name
    ):
        if material.casefold() in value.casefold():
            return True

    return False


# ============================================================
# CLASSIFICATION
# ============================================================

def classify_document(
    title: str,
    url: str,
    context: str = "",
) -> str | None:
    title_lower = normalize_space(
        title
    ).lower()

    all_lower = normalize_space(
        f"{title} {context} {unquote(url)}"
    ).lower()

    if any(
        term in title_lower
        for term in NON_TARGET_TERMS
    ):
        return None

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

    # URL/context fallback.
    if any(
        term in all_lower
        for term in DATASHEET_TERMS
    ):
        return "Datasheet"

    if any(
        term in all_lower
        for term in CATALOGUE_TERMS
    ):
        return "Catalogue"

    if any(
        term in all_lower
        for term in BROCHURE_TERMS
    ):
        return "Brochure"

    if any(
        term in all_lower
        for term in MANUAL_TERMS
    ):
        return "Manual"

    return None


# ============================================================
# DOCUMENT STORE
# ============================================================

@dataclass
class BoschDocument:
    title: str
    category: str
    url: str
    source: str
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
            BoschDocument
        ] = {}

    def add(
        self,
        title: str,
        url: str,
        source: str,
        context: str = "",
        authoritative: bool = False,
    ) -> None:
        url = clean_url(
            url
        )

        if (
            not looks_downloadable(
                url
            )
            or
            not english_allowed(
                url,
                title,
            )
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

        category = classify_document(
            title,
            url,
            context,
        )

        if category not in CATEGORIES:
            return

        if not authoritative:
            if not text_matches_product(
                self.product_name,
                (
                    f"{title} "
                    f"{context} "
                    f"{unquote(url)}"
                ),
            ):
                return

        document = BoschDocument(
            title=title,
            category=category,
            url=url,
            source=source,
            context=context,
        )

        self.documents[
            document.identity
        ] = document

    def values(
        self,
    ) -> list[
        BoschDocument
    ]:
        return list(
            self.documents.values()
        )


# ============================================================
# HTTP SESSION
# ============================================================

def create_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=4,
        connect=4,
        read=3,
        status=3,
        backoff_factor=0.7,
        status_forcelist=[
            429,
            500,
            502,
            503,
            504,
        ],
        allowed_methods=[
            "GET",
        ],
    )

    adapter = HTTPAdapter(
        max_retries=retry,
        pool_connections=12,
        pool_maxsize=12,
    )

    session.mount(
        "https://",
        adapter,
    )

    session.headers.update(
        {
            "User-Agent":
                "Mozilla/5.0 "
                "(Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 "
                "(KHTML, like Gecko) "
                "Chrome/140.0 Safari/537.36",

            "Accept-Language":
                "en-US,en;q=0.9",
        }
    )

    return session


# ============================================================
# EXACT STORE PAGE
# ============================================================

def nearest_context(
    anchor,
) -> str:
    try:
        return normalize_space(
            anchor.evaluate(
                """
                el => {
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
                            text.length <= 4000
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


def collect_store_page(
    context,
    product_name: str,
    product_url: str,
    store: DocumentStore,
) -> int:
    page = context.new_page()
    before = len(
        store.values()
    )

    try:
        print(
            f"  Store page: "
            f"{product_url}"
        )

        response = page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1600
        )

        if (
            response is not None
            and
            response.status >= 400
        ):
            return 0

        # Click likely documentation/download tabs.
        controls = page.get_by_text(
            re.compile(
                r"^(?:"
                r"Documents?|"
                r"Documentation|"
                r"Downloads?|"
                r"Manuals?|"
                r"Product information"
                r")$",
                re.IGNORECASE,
            )
        )

        for index in range(
            min(
                controls.count(),
                50,
            )
        ):
            control = controls.nth(
                index
            )

            try:
                if not control.is_visible():
                    continue

                control.click(
                    force=True,
                    timeout=2000,
                )

                page.wait_for_timeout(
                    250
                )

            except Exception:
                continue

        # Trigger lazy loading.
        for _ in range(
            14
        ):
            try:
                page.mouse.wheel(
                    0,
                    750,
                )
            except Exception:
                pass

            page.wait_for_timeout(
                130
            )

        anchors = page.locator(
            "a[href]"
        )

        for index in range(
            min(
                anchors.count(),
                MAX_PAGE_LINKS,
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

                if not looks_downloadable(
                    full_url
                ):
                    continue

                try:
                    title = normalize_space(
                        anchor.inner_text(
                            timeout=400
                        )
                    )
                except Exception:
                    title = ""

                context_text = nearest_context(
                    anchor
                )

                if (
                    not title
                    or
                    title.casefold()
                    in {
                        "download",
                        "pdf",
                        "open",
                        "view",
                    }
                ):
                    title = context_text

                # Exact product page links are authoritative, but generic
                # security/software/CAD documents are still rejected by the
                # category filters.
                store.add(
                    title=title,
                    url=full_url,
                    source="exact-store-page",
                    context=context_text,
                    authoritative=True,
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
            f"{product_url} | "
            f"store page | "
            f"{error}"
        )

        return 0

    finally:
        page.close()


# ============================================================
# BOSCH DOWNLOAD SEARCH PAGE
# ============================================================

DOWNLOAD_SEARCH_URLS = (
    "https://www.boschrexroth.com/en/us/downloads/",
    "https://www.boschrexroth.com/en/gb/downloads/",
)


def collect_download_search(
    context,
    product_name: str,
    store: DocumentStore,
) -> int:
    """
    Uses Bosch Rexroth's own Downloads page.

    The page is dynamic and its input names can change, so this uses visible
    input/button heuristics rather than hard-coded internal API parameters.
    """

    before = len(
        store.values()
    )

    terms = (
        product_aliases(
            product_name
        )[:3]
        +
        material_numbers(
            product_name
        )
    )

    for term in list(
        dict.fromkeys(
            terms
        )
    ):
        if not term:
            continue

        page = context.new_page()

        try:
            loaded = False

            for search_url in DOWNLOAD_SEARCH_URLS:
                try:
                    response = page.goto(
                        search_url,
                        wait_until="domcontentloaded",
                        timeout=PAGE_TIMEOUT_MS,
                    )

                    page.wait_for_timeout(
                        1000
                    )

                    if (
                        response is None
                        or
                        response.status < 400
                    ):
                        loaded = True
                        break

                except Exception:
                    continue

            if not loaded:
                continue

            print(
                f"  Bosch Downloads search: "
                f"{term}"
            )

            # Inputs around "Enter Search term or Document ID".
            inputs = page.locator(
                "input"
            )

            chosen = None

            for index in range(
                min(
                    inputs.count(),
                    80,
                )
            ):
                inp = inputs.nth(
                    index
                )

                try:
                    if not inp.is_visible():
                        continue

                    placeholder = normalize_space(
                        inp.get_attribute(
                            "placeholder"
                        )
                    )

                    aria = normalize_space(
                        inp.get_attribute(
                            "aria-label"
                        )
                    )

                    name = normalize_space(
                        inp.get_attribute(
                            "name"
                        )
                    )

                    descriptor = (
                        f"{placeholder} "
                        f"{aria} "
                        f"{name}"
                    ).lower()

                    if (
                        "search"
                        in descriptor
                        or
                        "document"
                        in descriptor
                        or
                        "term"
                        in descriptor
                    ):
                        chosen = inp
                        break

                except Exception:
                    continue

            # Fallback: first visible text/search input in lower half.
            if chosen is None:
                for index in range(
                    min(
                        inputs.count(),
                        80,
                    )
                ):
                    inp = inputs.nth(
                        index
                    )

                    try:
                        if not inp.is_visible():
                            continue

                        input_type = (
                            inp.get_attribute(
                                "type"
                            )
                            or
                            "text"
                        ).lower()

                        if input_type in {
                            "text",
                            "search",
                        }:
                            chosen = inp
                            break

                    except Exception:
                        continue

            if chosen is None:
                continue

            chosen.fill(
                term
            )

            # Prefer button near search form.
            submitted = False

            try:
                chosen.press(
                    "Enter"
                )

                submitted = True

            except Exception:
                pass

            if not submitted:
                buttons = page.get_by_text(
                    re.compile(
                        r"^Find$",
                        re.IGNORECASE,
                    )
                )

                for index in range(
                    min(
                        buttons.count(),
                        20,
                    )
                ):
                    button = buttons.nth(
                        index
                    )

                    try:
                        if not button.is_visible():
                            continue

                        button.click(
                            force=True,
                            timeout=2500,
                        )

                        submitted = True
                        break

                    except Exception:
                        continue

            page.wait_for_timeout(
                1800
            )

            # Scroll search results.
            for _ in range(
                10
            ):
                try:
                    page.mouse.wheel(
                        0,
                        700,
                    )
                except Exception:
                    pass

                page.wait_for_timeout(
                    120
                )

            anchors = page.locator(
                "a[href]"
            )

            for index in range(
                min(
                    anchors.count(),
                    MAX_PAGE_LINKS,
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

                    if not looks_downloadable(
                        full_url
                    ):
                        continue

                    context_text = nearest_context(
                        anchor
                    )

                    try:
                        title = normalize_space(
                            anchor.inner_text(
                                timeout=400
                            )
                        )
                    except Exception:
                        title = ""

                    if not title:
                        title = context_text

                    store.add(
                        title=title,
                        url=full_url,
                        source="bosch-download-search",
                        context=context_text,
                        authoritative=False,
                    )

                except Exception:
                    continue

        except Exception as error:
            log_error(
                f"{product_name} | "
                f"downloads search {term} | "
                f"{error}"
            )

        finally:
            page.close()

    return (
        len(
            store.values()
        )
        - before
    )


# ============================================================
# PUBLIC SEARCH FALLBACK - OFFICIAL BOSCH DOMAINS ONLY
# ============================================================

class LinkParser(
    HTMLParser
):
    def __init__(
        self,
    ):
        super().__init__()
        self.links = []
        self.current_href = None
        self.current_text = []

    def handle_starttag(
        self,
        tag,
        attrs,
    ):
        if tag.lower() != "a":
            return

        data = dict(
            attrs
        )

        href = data.get(
            "href"
        )

        if href:
            self.current_href = href
            self.current_text = []

    def handle_data(
        self,
        data,
    ):
        if self.current_href is not None:
            self.current_text.append(
                data
            )

    def handle_endtag(
        self,
        tag,
    ):
        if (
            tag.lower()
            ==
            "a"
            and
            self.current_href
            is not None
        ):
            self.links.append(
                (
                    self.current_href,
                    normalize_space(
                        " ".join(
                            self.current_text
                        )
                    ),
                )
            )

            self.current_href = None
            self.current_text = []


def unwrap_ddg(
    raw_url: str,
) -> str:
    url = html.unescape(
        str(
            raw_url
            or ""
        )
    )

    parsed = urlparse(
        url
    )

    query = parse_qs(
        parsed.query
    )

    if "uddg" in query:
        try:
            return unquote(
                query[
                    "uddg"
                ][0]
            )
        except Exception:
            pass

    return url


def search_bing_rss(
    session: requests.Session,
    query: str,
) -> list[dict]:
    url = (
        "https://www.bing.com/search"
        "?format=rss&q="
        + quote_plus(
            query
        )
    )

    try:
        response = session.get(
            url,
            timeout=25,
        )

        response.raise_for_status()

        root = ET.fromstring(
            response.content
        )

        output = []

        for item in root.findall(
            ".//item"
        ):
            link = normalize_space(
                item.findtext(
                    "link"
                )
            )

            title = normalize_space(
                item.findtext(
                    "title"
                )
            )

            snippet = normalize_space(
                item.findtext(
                    "description"
                )
            )

            if link:
                output.append(
                    {
                        "url": link,
                        "title": title,
                        "snippet": snippet,
                    }
                )

        return output[
            :MAX_SEARCH_RESULTS
        ]

    except Exception as error:
        log_error(
            f"Bing RSS | "
            f"{query} | "
            f"{error}"
        )

        return []


def search_duckduckgo(
    session: requests.Session,
    query: str,
) -> list[dict]:
    url = (
        "https://html.duckduckgo.com/html/"
        "?q="
        + quote_plus(
            query
        )
    )

    try:
        response = session.get(
            url,
            timeout=25,
        )

        response.raise_for_status()

        parser = LinkParser()

        parser.feed(
            response.text
        )

        output = []

        for href, text in parser.links:
            target = clean_url(
                unwrap_ddg(
                    href
                )
            )

            if target:
                output.append(
                    {
                        "url": target,
                        "title": text,
                        "snippet": text,
                    }
                )

        return output[
            :MAX_SEARCH_RESULTS
        ]

    except Exception as error:
        log_error(
            f"DuckDuckGo | "
            f"{query} | "
            f"{error}"
        )

        return []


def search_queries(
    product_name: str,
) -> list[str]:
    terms = (
        product_aliases(
            product_name
        )[:3]
        +
        family_terms(
            product_name
        )[:2]
        +
        material_numbers(
            product_name
        )
    )

    queries = []

    for term in terms:
        if not term:
            continue

        queries.extend(
            [
                (
                    'site:docs.automation.boschrexroth.com/'
                    f'pdf/document "{term}"'
                ),
                (
                    'site:boschrexroth.com/documents '
                    f'"{term}" manual pdf'
                ),
                (
                    'site:apps.boschrexroth.com '
                    f'"{term}" pdf'
                ),
            ]
        )

    return list(
        dict.fromkeys(
            queries
        )
    )


def collect_search_fallback(
    session: requests.Session,
    product_name: str,
    store: DocumentStore,
) -> dict:
    before = len(
        store.values()
    )

    bing_count = 0
    ddg_count = 0

    for query in search_queries(
        product_name
    ):
        bing = search_bing_rss(
            session,
            query,
        )

        ddg = search_duckduckgo(
            session,
            query,
        )

        bing_count += len(
            bing
        )

        ddg_count += len(
            ddg
        )

        for result in (
            bing
            +
            ddg
        ):
            url = clean_url(
                result.get(
                    "url",
                    "",
                )
            )

            if not looks_downloadable(
                url
            ):
                continue

            title = normalize_space(
                result.get(
                    "title",
                    "",
                )
            )

            snippet = normalize_space(
                result.get(
                    "snippet",
                    "",
                )
            )

            store.add(
                title=title,
                url=url,
                source="official-web-search",
                context=snippet,
                authoritative=False,
            )

    return {
        "added":
            len(
                store.values()
            )
            - before,

        "bing_results":
            bing_count,

        "duckduckgo_results":
            ddg_count,
    }


# ============================================================
# KNOWN OFFICIAL SEED DOCUMENTS
# ============================================================

def add_seed_documents(
    product_name: str,
    store: DocumentStore,
) -> int:
    """
    These are official Bosch Rexroth documents with stable, public URLs.

    They are intentionally limited to documents clearly applicable to the
    corresponding product family.
    """

    before = len(
        store.values()
    )

    # ctrlX DRIVE technical/product information covers XCS2-F, XCS2-H, XCD2,
    # and the broader ctrlX DRIVE family.
    ctrlx_products = {
        "XCS2-F single-axis converter",
        "XCS2-H single-axis converter",
        "XCD Double-Axis Converter",
        "XMV DC/DC Converter",
    }

    if product_name in ctrlx_products:
        store.add(
            title=(
                "ctrlX DRIVE Product information servo drives "
                "Technical Data"
            ),
            url=(
                "https://apps.boschrexroth.com/"
                "microsites/ctrlx-automation/files/ctrlx/"
                "Downloadable%20Assets/Product%20Information/"
                "ctrlX%20DRIVE/"
                "ctrlX_DRIVE_Product_information_servo_drives_EN_202312.pdf"
            ),
            source="official-seed",
            context=(
                "Bosch Rexroth ctrlX DRIVE technical data covering "
                "XCS2, XCD2 and ctrlX DRIVE power units."
            ),
            authoritative=True,
        )

    return (
        len(
            store.values()
        )
        - before
    )


# ============================================================
# PDF DOWNLOAD
# ============================================================

def valid_pdf(
    body: bytes,
) -> bool:
    return (
        bool(
            body
        )
        and
        body.startswith(
            b"%PDF"
        )
        and
        len(
            body
        )
        <=
        MAX_FILE_MB
        * 1024
        * 1024
    )


def browser_download(
    context,
    url: str,
) -> bytes | None:
    page = context.new_page()

    try:
        safe = (
            url.replace(
                "&",
                "&amp;",
            )
            .replace(
                '"',
                "&quot;",
            )
        )

        page.set_content(
            '<!doctype html>'
            '<html><body>'
            f'<a id="download" href="{safe}">'
            'Download'
            '</a>'
            '</body></html>',
            wait_until="domcontentloaded",
        )

        try:
            with page.expect_download(
                timeout=30000,
            ) as info:
                page.locator(
                    "#download"
                ).click(
                    force=True,
                )

            path = info.value.path()

            if not path:
                return None

            body = Path(
                path
            ).read_bytes()

            return (
                body
                if valid_pdf(
                    body
                )
                else None
            )

        except Exception:
            return None

    finally:
        try:
            page.close()
        except Exception:
            pass


def fetch_pdf(
    context,
    document: BoschDocument,
    referer: str = "",
) -> tuple[
    bytes,
    str,
] | None:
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

    print(
        f"    Trying PDF: "
        f"{document.url}"
    )

    # 1) Same Playwright browser context request.
    try:
        response = context.request.get(
            document.url,
            headers=headers,
            timeout=DOWNLOAD_TIMEOUT_MS,
            fail_on_status_code=False,
            max_redirects=15,
        )

        if response.status < 400:
            body = response.body()

            if valid_pdf(
                body
            ):
                return (
                    body,
                    response.url
                    or
                    document.url,
                )

    except Exception:
        pass

    # 2) Real browser navigation response.
    page = context.new_page()

    try:
        try:
            response = page.goto(
                document.url,
                wait_until="commit",
                timeout=30000,
            )

            if (
                response is not None
                and
                response.status < 400
            ):
                try:
                    body = response.body()

                    if valid_pdf(
                        body
                    ):
                        return (
                            body,
                            document.url,
                        )
                except Exception:
                    pass

        except Exception:
            pass

    finally:
        try:
            page.close()
        except Exception:
            pass

    # 3) Download event fallback.
    body = browser_download(
        context,
        document.url,
    )

    if body:
        return (
            body,
            document.url,
        )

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
        / "_bosch_rexroth_manifest.json"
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
    record = manifest[
        "hashes"
    ].get(
        file_hash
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
        and
        (
            folders[
                category
            ]
            / filename
        ).exists()
    ):
        return (
            category,
            filename,
        )

    return None


def save_download(
    body: bytes,
    document: BoschDocument,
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

    (
        folders[
            document.category
        ]
        / filename
    ).write_bytes(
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
                &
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


# ============================================================
# DEBUG REPORT
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    store_count: int,
    download_search_count: int,
    search_info: dict,
    seed_count: int,
    documents: list[
        BoschDocument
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
        f"FAMILY TERMS: {family_terms(product_name)}",
        f"MATERIAL NUMBERS: {material_numbers(product_name)}",
        "",
        f"Exact store page added: {store_count}",
        f"Bosch Downloads search added: {download_search_count}",
        f"Official web fallback: {json.dumps(search_info, indent=2)}",
        f"Official seed docs added: {seed_count}",
        "",
        f"TARGET DOCUMENTS: {len(documents)}",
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
                f"Source: {document.source}",
                f"URL: {document.url}",
                f"Context: {document.context[:1200]}",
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
                f"Status: {record.get('status','')}",
                f"Local: {record.get('filename','')}",
                f"Resolved URL: {record.get('resolved_url','')}",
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
    session: requests.Session,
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
        store = DocumentStore(
            product_name
        )

        print(
            f"  Aliases: "
            f"{product_aliases(product_name)}"
        )

        store_count = collect_store_page(
            context,
            product_name,
            product_url,
            store,
        )

        seed_count = add_seed_documents(
            product_name,
            store,
        )

        download_search_count = collect_download_search(
            context,
            product_name,
            store,
        )

        search_info = collect_search_fallback(
            session,
            product_name,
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
            "BOSCH REXROTH DOCUMENTS DISCOVERED"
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

                previous = manifest[
                    "documents"
                ].get(
                    document.identity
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
                                "status":
                                    "Existing",
                                "filename":
                                    filename,
                                "resolved_url":
                                    previous.get(
                                        "source_url",
                                        "",
                                    ),
                                "remark":
                                    "",
                            }
                        )

                        print(
                            f"    EXISTS: "
                            f"{filename}"
                        )

                        continue

                result = fetch_pdf(
                    context,
                    document,
                    referer=product_url,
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
                            "resolved_url":
                                "",
                            "remark":
                                "Official Bosch Rexroth document was "
                                "discovered but its PDF download failed.",
                        }
                    )

                    print(
                        "    DOWNLOAD FAILED"
                    )

                    continue

                (
                    body,
                    resolved_url,
                ) = result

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
                    "source_url":
                        resolved_url,
                    "source":
                        document.source,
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
                        "resolved_url":
                            resolved_url,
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
                "No exact-product Bosch Rexroth "
                "Datasheet/Manual/Brochure/Catalogue was discovered."
            )

        if total_failed:
            failures = []

            for category in CATEGORIES:
                failed = stats[
                    category
                ][
                    "failed"
                ]

                if failed:
                    failures.append(
                        f"{category} {failed}"
                    )

            remarks.append(
                "Download failures: "
                + ", ".join(
                    failures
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
            store_count,
            download_search_count,
            search_info,
            seed_count,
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
        .isin(
            TARGET_COMPETITOR_KEYS
        )
    ].copy()

    target = target.drop_duplicates(
        subset=[
            "Product Name",
            "Link",
        ],
        keep="first",
    )

    full_count = len(
        target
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
    session = create_session()

    print(
        "=" * 78
    )

    print(
        "BOSCH REXROTH PRODUCT DOCUMENT SCRAPER"
    )

    print(
        "=" * 78
    )

    print(
        f"Bosch Rexroth products in workbook: "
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
                workbook_competitor = normalize_space(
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
                    f"  Workbook label: "
                    f"{workbook_competitor}"
                )

                print(
                    "#" * 78
                )

                if (
                    not product_url
                    or
                    not is_store_url(
                        product_url
                    )
                ):
                    result_row = {
                        "Competitor":
                            COMPETITOR_FOLDER,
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
                            "Missing or invalid Bosch Rexroth Store URL.",
                    }

                    results = save_result(
                        results,
                        result_row,
                    )

                    continue

                try:
                    (
                        counts,
                        status,
                        remarks,
                    ) = process_product(
                        browser,
                        session,
                        product_name,
                        product_url,
                    )

                    result_row = {
                        "Competitor":
                            COMPETITOR_FOLDER,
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
                            COMPETITOR_FOLDER,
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
        "BOSCH REXROTH RUN FINISHED"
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
