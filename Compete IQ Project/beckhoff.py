#!/usr/bin/env python3
"""
BECKHOFF PRODUCT DOCUMENT SCRAPER
=================================

Accuracy-first scraper for the Beckhoff rows in "Asset Product List.xlsx".

Workbook competitor:
    Beckhoff

Target categories:
    Datasheet
    Manual
    Brochure
    Catalogue

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Beckhoff\\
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

Beckhoff structure
------------------
Beckhoff exposes product documentation through exact beckhoff.com product pages
and the official public download server:

    https://download.beckhoff.com/download/document/motion/
    https://download.beckhoff.com/download/document/catalog/

This scraper:
    1. Opens the exact product page from Asset Product List.xlsx.
    2. Collects only official Beckhoff downloadable files linked there.
    3. Uses Beckhoff's official Motion/Catalog directory listings as a fallback.
    4. Keeps only English or English-inclusive documents.
    5. Requires exact model/family matching for fallback files.
    6. Ignores CAD/technical drawings, certificates, ecodesign reports,
       open-source declarations, software, and unrelated product families.
    7. Removes exact file duplicates by SHA-256.
    8. Resumes through a per-product manifest.

Install:
    python -m pip install pandas openpyxl playwright requests
    python -m playwright install chromium

Run:
    python beckhoff_scraper.py
"""

from __future__ import annotations

import hashlib
import html
import json
import os
import re
import time

from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import (
    parse_qsl,
    urlencode,
    unquote,
    urljoin,
    urlparse,
    urlunparse,
)

import pandas as pd
import requests
from playwright.sync_api import sync_playwright
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR = "Beckhoff"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)
COMPETITOR_FOLDER = "Beckhoff"

RESULTS_FILE = BASE_DIR / "beckhoff_scraping_results.xlsx"
ERROR_LOG = BASE_DIR / "beckhoff_scraping_errors.log"
DEBUG_FOLDER = BASE_DIR / "beckhoff_scraper_debug"

# Validate the first five products first.
# Change to None after checking the files/counts.
TEST_LIMIT = 5

# Optional one-product test:
# ONLY_PRODUCT = "AX5000"
ONLY_PRODUCT = None

HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
PAGE_WAIT_MS = 1500
PRODUCT_DELAY_SECONDS = 1.25
DOWNLOAD_DELAY_SECONDS = 0.15

MAX_FILE_MB = 350
MAX_SCROLL_ROUNDS = 14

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
    ".chm",
}

OFFICIAL_MOTION_INDEXES = (
    "https://download.beckhoff.com/download/document/motion/",
    "https://download.beckhoff.com/download/Document/motion/",
)

OFFICIAL_CATALOG_INDEXES = (
    "https://download.beckhoff.com/download/document/catalog/",
    "https://download.beckhoff.com/download/Document/Catalog/",
)

NON_TARGET_TERMS = (
    "ecodesign",
    "open-source-software",
    "opensource_software",
    "open source software",
    "softwaredeclaration",
    "software declaration",
    "fullreport",
    "shortreport",
    "certificate",
    "certificat",
    "declaration",
    "technical_drawing",
    "technical-drawing",
    "technical drawing",
    "cad",
    "step",
    ".stp",
    "application_note",
    "application-note",
)

DATASHEET_TERMS = (
    "datasheet",
    "data_sheet",
    "data-sheet",
    "data sheet",
    "technical_data",
    "technical-data",
    "technical data",
    "specification",
    "specifications",
    "spec sheet",
)

MANUAL_TERMS = (
    "_ba_",
    "_ba.",
    "manual",
    "operating instructions",
    "operating_instruction",
    "operating-instruction",
    "installation",
    "startup",
    "start-up",
    "quickstart",
    "quick_start",
    "quick-start",
    "functional_description",
    "functional-description",
    "functional description",
    "system_manual",
    "system-manual",
    "system manual",
    "idn_description",
    "idn-description",
    "idn description",
    "diag_messages",
    "diagnostic",
    "diagnostics",
    "_diags_",
    "_diags.",
    "_objects_",
    "_objects.",
    "_object_",
    "_object.",
    "object description",
    "cogging_compensation",
    "field_weakening",
    "gantry_brake",
    "emv-handbuch",
    "emc manual",
    "brake_module",
    "brake-module",
    "user manual",
)

BROCHURE_TERMS = (
    "brochure",
    "flyer",
    "leaflet",
    "product_overview",
    "product-overview",
    "product overview",
)

CATALOGUE_TERMS = (
    "catalog",
    "catalogue",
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


def is_beckhoff_url(url: str) -> bool:
    try:
        host = (
            urlparse(url).hostname
            or ""
        ).lower()
    except Exception:
        return False

    return (
        host == "beckhoff.com"
        or host.endswith(".beckhoff.com")
    )


def is_official_download_url(url: str) -> bool:
    try:
        parsed = urlparse(url)
        host = (parsed.hostname or "").lower()
        path = unquote(parsed.path).lower()
    except Exception:
        return False

    if host != "download.beckhoff.com":
        return False

    if not path.startswith(
        "/download/"
    ):
        return False

    extension = Path(path).suffix.lower()

    return extension in FILE_EXTENSIONS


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

        parsed = urlparse(url)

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

    parsed = urlparse(url)

    params = []

    for key, value in parse_qsl(
        parsed.query,
        keep_blank_values=True,
    ):
        lower = key.lower()

        if (
            lower.startswith("utm_")
            or lower.startswith("_gl")
            or lower in {
                "gclid",
                "fbclid",
            }
        ):
            continue

        params.append(
            (key, value)
        )

    return urlunparse(
        (
            parsed.scheme.lower(),
            parsed.netloc.lower(),
            parsed.path,
            "",
            urlencode(
                sorted(params)
            ),
            "",
        )
    )


# ============================================================
# PRODUCT MATCHING
# ============================================================

def product_aliases(
    product_name: str,
) -> list[str]:
    name = normalize_space(
        product_name
    )

    upper = name.upper()

    aliases = [
        name,
    ]

    # Main Beckhoff product codes from this project's asset list.
    model_codes = re.findall(
        r"\b(?:"
        r"AM\d+[A-Z0-9-]*|"
        r"AX\d+[A-Z0-9-]*|"
        r"AF\d+[A-Z0-9-]*|"
        r"AMP\d+[A-Z0-9-]*|"
        r"AMI\d+[A-Z0-9-]*|"
        r"ASI\d+[A-Z0-9-]*"
        r")\b",
        upper,
    )

    aliases.extend(
        model_codes
    )

    # Family filenames on the Beckhoff server.
    special = {
        "AX8000": [
            "AX8000",
            "AX8XXX",
        ],

        "AMP8000": [
            "AMP8000",
            "AMP8000 AMP8500",
        ],

        "AMP8500": [
            "AMP8500",
            "AMP8000 AMP8500",
        ],

        "AMI8100": [
            "AMI8100",
            "AMI81XX",
        ],

        "ASI8100": [
            "ASI8100",
            "ASI81XX",
        ],

        "AM1000": [
            "AM1000",
            "AM10XX",
        ],
    }

    for code in model_codes:
        aliases.extend(
            special.get(
                code,
                []
            )
        )

    return list(
        dict.fromkeys(
            normalize_space(alias)
            for alias in aliases
            if normalize_space(alias)
        )
    )


def alias_regex(
    alias: str,
) -> re.Pattern:
    # Preserve XXX family wildcard as alphanumeric wildcard.
    escaped = re.escape(
        alias
    )

    escaped = escaped.replace(
        "XXX",
        r"[A-Z0-9]{3}"
    )

    escaped = escaped.replace(
        r"\ ",
        r"[\s_/\-]*"
    )

    escaped = escaped.replace(
        r"\-",
        r"[\s_/\-]*"
    )

    return re.compile(
        rf"(?<![A-Za-z0-9])"
        rf"{escaped}"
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
# LANGUAGE / CLASSIFICATION
# ============================================================

def language_allowed(
    filename: str,
    title: str = "",
) -> bool:
    lower = (
        f"{filename} {title}"
    ).lower()

    # Explicit English.
    if re.search(
        r"(?:^|[_\-.])en(?:[_\-.]|$)",
        lower,
    ):
        return True

    if "english" in lower:
        return True

    # Common Beckhoff English catalog suffix.
    if re.search(
        r"_e\.pdf$",
        lower,
    ):
        return True

    # Explicit German/French/other-only variants.
    if re.search(
        r"(?:^|[_\-.])"
        r"(?:de|fr|zh|cn|jp|ja|ko|es|pt|it|ru)"
        r"(?:[_\-.]|$)",
        lower,
    ):
        return False

    # Some Beckhoff English marketing PDFs have no language suffix.
    return True


def classify_document(
    title: str,
    url: str,
    source_kind: str,
) -> str | None:
    filename = unquote(
        Path(
            urlparse(url).path
        ).name
    )

    text = normalize_space(
        f"{title} {filename}"
    ).lower()

    if any(
        term in text
        for term in NON_TARGET_TERMS
    ):
        return None

    if any(
        term in text
        for term in DATASHEET_TERMS
    ):
        return "Datasheet"

    if any(
        term in text
        for term in BROCHURE_TERMS
    ):
        return "Brochure"

    if any(
        term in text
        for term in CATALOGUE_TERMS
    ):
        return "Catalogue"

    if any(
        term in text
        for term in MANUAL_TERMS
    ):
        return "Manual"

    # Beckhoff catalog directory often uses:
    #     Beckhoff_AMP8000_e.pdf
    # for a product brochure without the word "brochure".
    if (
        source_kind
        == "catalog-directory"
        and
        re.match(
            r"^beckhoff_.+_e\.pdf$",
            filename,
            re.IGNORECASE,
        )
    ):
        return "Brochure"

    return None


# ============================================================
# DOCUMENT MODEL / STORE
# ============================================================

@dataclass
class BeckhoffDocument:
    title: str
    category: str
    url: str
    source: str

    @property
    def identity(self) -> str:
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
        self.product_name = product_name

        self.documents: dict[
            str,
            BeckhoffDocument
        ] = {}

    def add(
        self,
        title: str,
        url: str,
        source: str,
        authoritative_product_page: bool,
        source_kind: str,
    ) -> None:
        url = clean_url(
            url
        )

        if (
            not url
            or
            not is_official_download_url(
                url
            )
        ):
            return

        filename = unquote(
            Path(
                urlparse(url).path
            ).name
        )

        title = normalize_space(
            title
        )

        if not title:
            title = filename

        if not language_allowed(
            filename,
            title,
        ):
            return

        # Fallback directory files must be exact-model/family matches.
        if not authoritative_product_page:
            if not text_matches_product(
                self.product_name,
                f"{title} {filename}",
            ):
                return

        category = classify_document(
            title,
            url,
            source_kind,
        )

        if category not in CATEGORIES:
            return

        document = BeckhoffDocument(
            title=title,
            category=category,
            url=url,
            source=source,
        )

        self.documents[
            document.identity
        ] = document

    def values(
        self,
    ) -> list[BeckhoffDocument]:
        return list(
            self.documents.values()
        )


# ============================================================
# DIRECTORY PARSER
# ============================================================

class LinkParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.links: list[
            tuple[str, str]
        ] = []

        self._current_href = None
        self._current_text = []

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
            self._current_href = href
            self._current_text = []

    def handle_data(
        self,
        data,
    ):
        if self._current_href is not None:
            self._current_text.append(
                data
            )

    def handle_endtag(
        self,
        tag,
    ):
        if (
            tag.lower() == "a"
            and
            self._current_href is not None
        ):
            self.links.append(
                (
                    self._current_href,
                    normalize_space(
                        " ".join(
                            self._current_text
                        )
                    ),
                )
            )

            self._current_href = None
            self._current_text = []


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
        backoff_factor=0.8,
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
        pool_connections=10,
        pool_maxsize=10,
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
# PRODUCT PAGE COLLECTION
# ============================================================

def product_page_variants(
    product_url: str,
) -> list[str]:
    variants = [
        product_url,
    ]

    parsed = urlparse(
        product_url
    )

    match = re.match(
        r"^/([a-z]{2}-[a-z]{2})(/.*)$",
        parsed.path,
        re.IGNORECASE,
    )

    if match:
        tail = match.group(2)

        for locale in (
            "en-en",
            "en-us",
            "en-ph",
            "en-gb",
        ):
            candidate = urlunparse(
                (
                    parsed.scheme,
                    parsed.netloc,
                    f"/{locale}{tail}",
                    "",
                    "",
                    "",
                )
            )

            variants.append(
                candidate
            )

    return list(
        dict.fromkeys(
            variants
        )
    )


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
            180
        )

        if unchanged >= 4:
            break


def expand_download_sections(
    page,
) -> None:
    try:
        controls = page.get_by_text(
            re.compile(
                r"^(?:"
                r"Downloads?|"
                r"Documents?|"
                r"Documentation|"
                r"Manuals?|"
                r"Brochures?|"
                r"Product information"
                r")$",
                re.IGNORECASE,
            )
        )
    except Exception:
        return

    for index in range(
        min(
            controls.count(),
            80,
        )
    ):
        control = controls.nth(
            index
        )

        try:
            if not control.is_visible():
                continue

            control.scroll_into_view_if_needed(
                timeout=2500
            )

            control.click(
                force=True,
                timeout=2000,
            )

            page.wait_for_timeout(
                250
            )

        except Exception:
            continue


def collect_product_page(
    context,
    product_name: str,
    product_url: str,
    store: DocumentStore,
) -> int:
    found_before = len(
        store.values()
    )

    for variant in product_page_variants(
        product_url
    ):
        page = context.new_page()

        try:
            print(
                f"  Beckhoff product page: "
                f"{variant}"
            )

            response = page.goto(
                variant,
                wait_until="domcontentloaded",
                timeout=PAGE_TIMEOUT_MS,
            )

            page.wait_for_timeout(
                PAGE_WAIT_MS
            )

            if (
                response is not None
                and
                response.status >= 400
            ):
                continue

            if not is_beckhoff_url(
                page.url
            ):
                continue

            expand_download_sections(
                page
            )

            slow_scroll(
                page
            )

            expand_download_sections(
                page
            )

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
                    href = anchor.get_attribute(
                        "href"
                    )

                    full_url = clean_url(
                        href,
                        page.url,
                    )

                    if not is_official_download_url(
                        full_url
                    ):
                        continue

                    try:
                        title = normalize_space(
                            anchor.inner_text(
                                timeout=500
                            )
                        )
                    except Exception:
                        title = ""

                    if (
                        not title
                        or
                        title.casefold()
                        in {
                            "download",
                            "pdf",
                            "file",
                            "open",
                        }
                    ):
                        title = unquote(
                            Path(
                                urlparse(
                                    full_url
                                ).path
                            ).name
                        )

                    store.add(
                        title=title,
                        url=full_url,
                        source="exact-product-page",
                        authoritative_product_page=True,
                        source_kind="product-page",
                    )

                except Exception:
                    continue

            # Also capture embedded download.beckhoff.com file URLs in scripts.
            try:
                source_html = html.unescape(
                    page.content()
                )
            except Exception:
                source_html = ""

            if source_html:
                pattern = (
                    r'https?://download\.beckhoff\.com/'
                    r'download/'
                    r'[^"\'<>\s\\]+'
                )

                for match in re.findall(
                    pattern,
                    source_html,
                    flags=re.IGNORECASE,
                ):
                    candidate = clean_url(
                        match.replace(
                            "\\/",
                            "/",
                        )
                    )

                    if not is_official_download_url(
                        candidate
                    ):
                        continue

                    filename = unquote(
                        Path(
                            urlparse(
                                candidate
                            ).path
                        ).name
                    )

                    # Embedded links lack reliable card context, so require
                    # product matching.
                    if not text_matches_product(
                        product_name,
                        filename,
                    ):
                        continue

                    store.add(
                        title=filename,
                        url=candidate,
                        source="product-page-html",
                        authoritative_product_page=False,
                        source_kind="product-page",
                    )

        except Exception as error:
            log_error(
                f"{product_name} | "
                f"{variant} | "
                f"product page | "
                f"{error}"
            )

        finally:
            page.close()

    return (
        len(
            store.values()
        )
        - found_before
    )


# ============================================================
# OFFICIAL DIRECTORY FALLBACK
# ============================================================

def read_directory_links(
    session: requests.Session,
    index_url: str,
) -> list[
    tuple[str, str]
]:
    try:
        response = session.get(
            index_url,
            timeout=35,
        )

        response.raise_for_status()

    except Exception:
        return []

    parser = LinkParser()

    try:
        parser.feed(
            response.text
        )
    except Exception:
        return []

    output = []

    for href, text in parser.links:
        candidate = clean_url(
            href,
            index_url,
        )

        if not candidate:
            continue

        output.append(
            (
                candidate,
                text,
            )
        )

    return output


def collect_motion_directory(
    session: requests.Session,
    product_name: str,
    store: DocumentStore,
) -> int:
    """
    Read Beckhoff's official /download/document/motion directory.

    This is NOT an internet-wide search.  It is a single official directory
    listing maintained by Beckhoff.
    """

    found_before = len(
        store.values()
    )

    links = []

    for index_url in OFFICIAL_MOTION_INDEXES:
        links = read_directory_links(
            session,
            index_url,
        )

        if links:
            break

    for candidate, anchor_text in links:
        if not is_official_download_url(
            candidate
        ):
            continue

        filename = unquote(
            Path(
                urlparse(
                    candidate
                ).path
            ).name
        )

        if not text_matches_product(
            product_name,
            filename,
        ):
            continue

        store.add(
            title=(
                anchor_text
                or filename
            ),
            url=candidate,
            source="official-motion-directory",
            authoritative_product_page=False,
            source_kind="motion-directory",
        )

    return (
        len(
            store.values()
        )
        - found_before
    )


def collect_catalog_directory(
    session: requests.Session,
    product_name: str,
    store: DocumentStore,
) -> int:
    """
    Read Beckhoff's official Catalog directory and keep only filenames that
    explicitly identify this product.

    Generic Beckhoff product overview catalogs are intentionally NOT assigned to
    every product unless the exact product page linked them directly.
    """

    found_before = len(
        store.values()
    )

    links = []

    for index_url in OFFICIAL_CATALOG_INDEXES:
        links = read_directory_links(
            session,
            index_url,
        )

        if links:
            break

    for candidate, anchor_text in links:
        if not is_official_download_url(
            candidate
        ):
            continue

        filename = unquote(
            Path(
                urlparse(
                    candidate
                ).path
            ).name
        )

        if not text_matches_product(
            product_name,
            filename,
        ):
            continue

        store.add(
            title=(
                anchor_text
                or filename
            ),
            url=candidate,
            source="official-catalog-directory",
            authoritative_product_page=False,
            source_kind="catalog-directory",
        )

    return (
        len(
            store.values()
        )
        - found_before
    )


# ============================================================
# DOWNLOAD
# ============================================================

def fetch_document(
    session: requests.Session,
    document: BeckhoffDocument,
) -> tuple[
    bytes,
    str,
] | None:
    try:
        response = session.get(
            document.url,
            timeout=180,
            allow_redirects=True,
        )

        response.raise_for_status()

    except Exception:
        return None

    body = response.content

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
            "Content-Type",
            "",
        )
        .lower()
    )

    if "text/html" in content_type:
        return None

    disposition = (
        response.headers.get(
            "Content-Disposition",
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


# ============================================================
# SAVE / MANIFEST / EXACT DEDUPE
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
        / "_beckhoff_manifest.json"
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
        path.name + ".tmp"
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


def determine_extension(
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
    document: BeckhoffDocument,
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
# DEBUG REPORT
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    page_count: int,
    motion_count: int,
    catalog_count: int,
    documents: list[
        BeckhoffDocument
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
        "",
        f"From exact product page: {page_count}",
        f"Added from official motion directory: {motion_count}",
        f"Added from official catalog directory: {catalog_count}",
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
                "",
            ]
        )

    lines.extend(
        [
            "=" * 75,
            "DOWNLOAD RESULTS",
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
# PROCESS PRODUCT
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
        print(
            f"  Product aliases: "
            f"{product_aliases(product_name)}"
        )

        store = DocumentStore(
            product_name
        )

        page_count = collect_product_page(
            context,
            product_name,
            product_url,
            store,
        )

        motion_count = collect_motion_directory(
            session,
            product_name,
            store,
        )

        catalog_count = collect_catalog_directory(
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
            "BECKHOFF DOCUMENTS DISCOVERED"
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
                "=" * 70
            )

            print(
                f"DOWNLOADING "
                f"{category.upper()} "
                f"({len(grouped[category])})"
            )

            print(
                "=" * 70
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
                    session,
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
                                "Official Beckhoff file was discovered "
                                "but could not be downloaded.",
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
                "No exact-product Beckhoff Datasheet/Manual/"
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
            page_count,
            motion_count,
            catalog_count,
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
    session = create_session()

    print(
        "=" * 74
    )

    print(
        "BECKHOFF PRODUCT DOCUMENT SCRAPER"
    )

    print(
        "=" * 74
    )

    print(
        f"Beckhoff products selected: "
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
                    "#" * 74
                )

                print(
                    f"PRODUCT "
                    f"{position}/"
                    f"{total_products}: "
                    f"{product_name}"
                )

                print(
                    "#" * 74
                )

                if (
                    not product_url
                    or
                    not is_beckhoff_url(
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
                            "Missing or invalid official Beckhoff product URL.",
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
                        session,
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
        "=" * 74
    )

    print(
        "RUN FINISHED"
    )

    print(
        "=" * 74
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
