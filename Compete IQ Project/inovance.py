#!/usr/bin/env python3
"""
INOVANCE DOCUMENT SCRAPER
=========================

Reads "Asset Product List.xlsx" and processes only rows where
Competitor == "Inovance".

Handles both official Inovance website families used in the workbook:
  1) https://www.inovance.com/global/...
  2) https://www.inovance.eu/...

Target folders:
  Datasheet
  Manual
  Brochure
  Catalogue

Output structure:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\
    Inovance\
        [Product Name]\
            Datasheet\
            Manual\
            Brochure\
            Catalogue\

The scraper:
- scans product-page Download areas
- listens to relevant JSON/XHR document responses
- uses ONLY the current product page as the source of truth
- downloads only files exposed by that product's own target tabs
- keeps different revisions/languages as separate files
- removes only exact URL duplicates
- uses a per-product manifest so a rerun does not redownload completed files
- marks uncertain/incomplete products as Review instead of pretending they are complete
"""

from __future__ import annotations

import json
import logging
import mimetypes
import os
import re
import time
from collections import OrderedDict
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import (
    parse_qsl,
    urlencode,
    urldefrag,
    unquote,
    urljoin,
    urlparse,
    urlunparse,
)

import pandas as pd
import requests
from bs4 import BeautifulSoup
from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError,
)
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR = "Inovance"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)

COMPETITOR_FOLDER = "Inovance"

RESULTS_FILE = BASE_DIR / "inovance_product_only_results.xlsx"
ERROR_LOG = BASE_DIR / "inovance_product_only_errors.log"
DEBUG_FOLDER = BASE_DIR / "inovance_product_only_debug"

# Test first 5 products.
# Change to None after you verify the first batch.
TEST_LIMIT = 5

# Optional exact product test:
# ONLY_PRODUCT = "MD520"
ONLY_PRODUCT = None

HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
PAGE_WAIT_MS = 2200
DOWNLOAD_DELAY_SECONDS = 0.25
PRODUCT_DELAY_SECONDS = 2

MAX_EXTRA_PAGES = 8
MAX_EXPANSION_ROUNDS = 15
MAX_NO_PROGRESS_ROUNDS = 2
MAX_FILE_MB = 180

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


# ============================================================
# OFFICIAL INOVANCE HOSTS / FILE TYPES
# ============================================================

RELEVANT_HOSTS = (
    "inovance.com",
    "www.inovance.com",
    "portal-file.inovance.com",
    "inovance.eu",
    "www.inovance.eu",
)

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

# Real Inovance file delivery paths commonly look like:
# portal-file.inovance.com/owfile/ProdDoc/...
# inovance.eu/fileadmin/downloads/...
FILE_PATH_HINTS = (
    "/owfile/",
    "/proddoc/",
    "/fileadmin/downloads/",
    "/cms/book/",
)


# ============================================================
# LOGGING
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            ERROR_LOG,
            encoding="utf-8",
        ),
    ],
)

LOG = logging.getLogger("inovance")


# ============================================================
# CLASSIFICATION
# ============================================================

DATASHEET_RE = re.compile(
    r"\b("
    r"data\s*sheet|"
    r"datasheet|"
    r"technical\s*data\s*sheet|"
    r"technical\s*datasheet|"
    r"specification\s*sheet|"
    r"product\s*data"
    r")\b",
    re.IGNORECASE,
)

MANUAL_RE = re.compile(
    r"\b("
    r"manual|"
    r"user\s*guide|"
    r"user\s*manual|"
    r"installation\s*guide|"
    r"installation\s*manual|"
    r"quick\s*installation|"
    r"quick\s*start|"
    r"quick\s*guide|"
    r"parameter\s*guide|"
    r"function\s*guide|"
    r"safety\s*function\s*guide|"
    r"communication\s*guide|"
    r"hardware\s*guide|"
    r"hardware\s*manual|"
    r"programming\s*guide|"
    r"programming\s*manual|"
    r"operating\s*guide|"
    r"operation\s*guide|"
    r"service\s*guide|"
    r"application\s*guide|"
    r"instruction\s*sheet|"
    r"instruction\s*guide|"
    r"instructions?"
    r")\b",
    re.IGNORECASE,
)

BROCHURE_RE = re.compile(
    r"\b("
    r"brochure|"
    r"flyer|"
    r"leaflet|"
    r"color\s*page|"
    r"colour\s*page|"
    r"foldout|"
    r"product\s*brief"
    r")\b",
    re.IGNORECASE,
)

CATALOGUE_RE = re.compile(
    r"\b("
    r"catalogue|"
    r"catalog|"
    r"product\s*catalogue|"
    r"product\s*catalog|"
    r"selection\s*catalogue|"
    r"selection\s*catalog"
    r")\b",
    re.IGNORECASE,
)

NON_TARGET_RE = re.compile(
    r"\b("
    r"certificate|"
    r"ce\s*certificate|"
    r"ul\s*certificate|"
    r"kcc|"
    r"declaration|"
    r"drawing|"
    r"2d|"
    r"3d|"
    r"eplan|"
    r"software|"
    r"debug\s*tool|"
    r"communication\s*configuration\s*file|"
    r"gsdml|"
    r"eds\s*file|"
    r"firmware"
    r")\b",
    re.IGNORECASE,
)


def classify_document(
    title: str,
    type_text: str = "",
    section_text: str = "",
    url: str = "",
) -> str | None:
    """
    Classify only the four requested document types.

    Important Inovance rule:
    BROCHURE&CATALOG is a combined product-page tab/category.
    For a row labelled "Brochure/Catalog":
      - explicit Catalog/Catalogue in the title/filename -> Catalogue
      - explicit Brochure/Flyer/Leaflet/Color page -> Brochure
      - otherwise default to Brochure, because Inovance frequently uses
        Brochure/Catalog as the row category for flyer-style product PDFs.
    """

    title = normalize_space(title)
    type_text = normalize_space(type_text)
    section_text = normalize_space(section_text)

    filename = unquote(
        os.path.basename(
            urlparse(url).path
        )
    )

    title_and_file = " | ".join(
        value
        for value in (
            title,
            filename,
        )
        if value
    )

    strong = " | ".join(
        value
        for value in (
            type_text,
            title,
            filename,
        )
        if value
    )

    full = " | ".join(
        value
        for value in (
            type_text,
            title,
            section_text,
            filename,
        )
        if value
    )

    if type_text and NON_TARGET_RE.search(type_text):
        return None

    if DATASHEET_RE.search(strong):
        return "Datasheet"

    if MANUAL_RE.search(strong):
        return "Manual"

    upper_section = section_text.upper()
    lower_type = type_text.lower().replace(" ", "")

    combined_brochure_catalog = (
        "brochure/catalog" in lower_type
        or "brochure&catalog" in lower_type
        or "brochure/catalogue" in lower_type
        or "brochure&catalogue" in lower_type
        or "BROCHURE&CATALOG" in upper_section
        or "BROCHURE & CATALOG" in upper_section
        or "BROCHURE/CATALOG" in upper_section
    )

    if combined_brochure_catalog:
        if re.search(
            r"\b(catalogue|catalog)\b",
            title_and_file,
            re.IGNORECASE,
        ):
            return "Catalogue"

        if re.search(
            r"\b(brochure|flyer|leaflet|color\s*page|colour\s*page|foldout)\b",
            title_and_file,
            re.IGNORECASE,
        ):
            return "Brochure"

        return "Brochure"

    if CATALOGUE_RE.search(strong):
        return "Catalogue"

    if BROCHURE_RE.search(strong):
        return "Brochure"

    if "PRODUCT MANUAL" in upper_section:
        return "Manual"

    if "MANUALS AND USER GUIDES" in upper_section:
        return "Manual"

    if re.search(r"\bBROCHURES?\b", upper_section):
        return "Brochure"

    if DATASHEET_RE.search(full):
        return "Datasheet"

    if MANUAL_RE.search(full):
        return "Manual"

    if CATALOGUE_RE.search(full):
        return "Catalogue"

    if BROCHURE_RE.search(full):
        return "Brochure"

    return None


# ============================================================
# GENERAL HELPERS
# ============================================================

def safe_name(value: str) -> str:
    value = str(value or "").strip()
    value = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        value,
    )
    return value.rstrip(". ")[:150]


def normalize_space(value) -> str:
    return re.sub(
        r"\s+",
        " ",
        str(value or ""),
    ).strip()


def normalize_product(value: str) -> str:
    return re.sub(
        r"[^a-z0-9]+",
        "",
        str(value or "").lower(),
    )


def host_is_inovance(url: str) -> bool:
    try:
        host = (
            urlparse(url).hostname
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
        in RELEVANT_HOSTS
    )


def clean_url(
    raw_url: str,
    base: str = "",
) -> str:
    if not raw_url:
        return ""

    raw_url = str(raw_url).strip()

    if raw_url.lower() in {
        "nan",
        "none",
        "#",
    }:
        return ""

    url = urljoin(
        base,
        raw_url.replace(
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


def canonical_url(
    raw_url: str,
    base: str = "",
) -> str:
    """
    Exact file identity while removing common tracking parameters.
    Keeps meaningful file/version/query parameters.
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


def looks_like_file_url(
    url: str,
) -> bool:
    if not url:
        return False

    if not host_is_inovance(
        url
    ):
        return False

    parsed = urlparse(
        url
    )

    path = (
        parsed.path
        or ""
    ).lower()

    extension = Path(
        path
    ).suffix.lower()

    if extension in FILE_EXTENSIONS:
        return True

    if any(
        hint in path
        for hint
        in FILE_PATH_HINTS
    ):
        return True

    # Some portal-file URLs use attachment parameters without a .pdf
    # extension at the final redirect stage.
    if (
        "portal-file.inovance.com"
        in (
            parsed.hostname
            or ""
        ).lower()
    ):
        return True

    return False


def product_tokens(
    product_name: str,
) -> list[str]:
    """
    Generate conservative model tokens for relevance checks.

    Examples:
      MD580 Single-Drives -> md580
      MD500+              -> md500, md500plus
      NICE3000+           -> nice3000, nice3000plus
      SV680P/N            -> sv680, sv680p, sv680n
    """

    source = str(
        product_name
        or ""
    ).upper()

    tokens = []

    compact = re.sub(
        r"[^A-Z0-9]+",
        "",
        source,
    )

    if compact:
        tokens.append(
            compact.lower()
        )

    # Model-style leading code.
    match = re.search(
        r"\b([A-Z]{2,6}\d+[A-Z0-9]*)",
        source,
    )

    if match:
        base = match.group(1).lower()
        tokens.append(
            base
        )

        # Remove trailing letters after the numeric core for family matching.
        family = re.match(
            r"([a-z]+\d+)",
            base,
        )

        if family:
            tokens.append(
                family.group(1)
            )

    # + often appears as PLUS on Inovance sites.
    if "+" in source:
        without_plus = re.sub(
            r"[^A-Z0-9]+",
            "",
            source.replace(
                "+",
                "",
            ),
        ).lower()

        if without_plus:
            tokens.append(
                without_plus
            )
            tokens.append(
                without_plus
                + "plus"
            )

    # P/N variants.
    if "/N" in source or "P/N" in source:
        family = re.search(
            r"([A-Z]+\d+)",
            source,
        )
        if family:
            fam = family.group(1).lower()
            tokens.extend(
                [
                    fam,
                    fam + "p",
                    fam + "n",
                ]
            )

    return list(
        dict.fromkeys(
            token
            for token
            in tokens
            if len(token) >= 4
        )
    )


def document_relevant_to_product(
    product_name: str,
    title: str,
    context: str,
    url: str,
) -> bool:
    """
    Product pages themselves are already product-scoped, so this check is
    mostly for central documentation/download fallback pages.
    """

    haystack = normalize_product(
        " ".join(
            [
                title or "",
                context or "",
                unquote(
                    urlparse(
                        url
                    ).path
                ),
            ]
        )
    )

    tokens = product_tokens(
        product_name
    )

    if not tokens:
        return True

    return any(
        normalize_product(
            token
        ) in haystack
        for token
        in tokens
    )


# ============================================================
# DOCUMENT STORE
# ============================================================

@dataclass
class Document:
    url: str
    title: str
    category: str
    type_text: str = ""
    source: str = ""
    section: str = ""

    @property
    def key(self) -> str:
        return canonical_url(
            self.url
        )


class DocumentStore:
    def __init__(
        self,
        product_name: str,
        product_url: str,
    ):
        self.product_name = (
            product_name
        )
        self.product_url = (
            product_url
        )

        self.docs: OrderedDict[
            str,
            Document
        ] = OrderedDict()

    def add(
        self,
        raw_url: str,
        title: str = "",
        type_text: str = "",
        section: str = "",
        source: str = "",
        base_url: str = "",
        enforce_product_match: bool = False,
    ) -> None:
        url = clean_url(
            raw_url,
            base_url
            or self.product_url,
        )

        if (
            not url
            or not looks_like_file_url(
                url
            )
        ):
            return

        title = normalize_space(
            title
        )

        type_text = normalize_space(
            type_text
        )

        section = normalize_space(
            section
        )

        if enforce_product_match:
            if not document_relevant_to_product(
                self.product_name,
                title,
                " ".join(
                    [
                        type_text,
                        section,
                    ]
                ),
                url,
            ):
                return

        category = classify_document(
            title=title,
            type_text=type_text,
            section_text=section,
            url=url,
        )

        if not category:
            return

        key = canonical_url(
            url
        )

        if not key:
            return

        if key in self.docs:
            old = self.docs[
                key
            ]

            # Enrich existing record rather than replacing a good category.
            if (
                len(title)
                > len(old.title)
            ):
                old.title = (
                    title
                )

            if (
                type_text
                and not old.type_text
            ):
                old.type_text = (
                    type_text
                )

            if (
                section
                and not old.section
            ):
                old.section = (
                    section
                )

            return

        self.docs[
            key
        ] = Document(
            url=url,
            title=(
                title
                or Path(
                    unquote(
                        urlparse(
                            url
                        ).path
                    )
                ).name
                or category
            ),
            category=category,
            type_text=type_text,
            source=source,
            section=section,
        )

    def merge(
        self,
        other: "DocumentStore",
    ) -> None:
        for doc in other.docs.values():
            self.add(
                raw_url=doc.url,
                title=doc.title,
                type_text=doc.type_text,
                section=doc.section,
                source=doc.source,
            )

    def by_category(
        self,
    ) -> dict[str, list[Document]]:
        result = {
            category: []
            for category
            in CATEGORIES
        }

        for doc in self.docs.values():
            result[
                doc.category
            ].append(
                doc
            )

        return result


# ============================================================
# MANIFEST / OUTPUT FOLDERS
# ============================================================

def create_product_folders(
    product_name: str,
) -> tuple[
    Path,
    dict[str, Path],
]:
    base = (
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
        / safe_name(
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


def manifest_file(
    base: Path,
) -> Path:
    return (
        base
        / "_inovance_manifest.json"
    )


def load_manifest(
    base: Path,
) -> dict:
    path = manifest_file(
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
            raise ValueError(
                "invalid manifest"
            )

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
    path = manifest_file(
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
    product_name: str,
    category: str,
) -> int:
    pattern = re.compile(
        rf"^{re.escape(safe_name(product_name))}_"
        rf"{re.escape(category)} "
        rf"(\d+)",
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
# HTTP DOWNLOAD SESSION
# ============================================================

def create_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=4,
        connect=4,
        read=3,
        status=3,
        backoff_factor=1.1,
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

    session.mount(
        "http://",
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

            "Accept":
                "application/pdf,"
                "application/zip,"
                "application/octet-stream,"
                "text/html,"
                "*/*;q=0.8",

            "Accept-Language":
                "en-US,en;q=0.9",
        }
    )

    return session


def copy_browser_cookies(
    session: requests.Session,
    context,
) -> None:
    try:
        cookies = context.cookies()
    except Exception:
        return

    for cookie in cookies:
        try:
            domain = (
                cookie.get(
                    "domain",
                    "",
                )
                .lstrip(".")
            )

            session.cookies.set(
                cookie[
                    "name"
                ],
                cookie[
                    "value"
                ],
                domain=(
                    domain
                    or None
                ),
                path=(
                    cookie.get(
                        "path",
                    )
                    or "/"
                ),
            )
        except Exception:
            pass


# ============================================================
# DETERMINE FILE EXTENSION
# ============================================================

def extension_from_response(
    response: requests.Response,
    fallback_url: str,
) -> str:
    disposition = (
        response.headers.get(
            "Content-Disposition",
            "",
        )
    )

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

        extension = Path(
            filename
        ).suffix.lower()

        if extension:
            return extension

    final_extension = Path(
        unquote(
            urlparse(
                response.url
                or fallback_url
            ).path
        )
    ).suffix.lower()

    if final_extension in FILE_EXTENSIONS:
        return final_extension

    content_type = (
        response.headers.get(
            "Content-Type",
            "",
        )
        .split(";")[0]
        .strip()
        .lower()
    )

    mapping = {
        "application/pdf":
            ".pdf",

        "application/zip":
            ".zip",

        "application/x-zip-compressed":
            ".zip",

        "application/msword":
            ".doc",

        "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
            ".docx",

        "application/vnd.ms-excel":
            ".xls",

        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":
            ".xlsx",

        "application/vnd.ms-powerpoint":
            ".ppt",

        "application/vnd.openxmlformats-officedocument.presentationml.presentation":
            ".pptx",

        "text/html":
            ".html",

        "text/plain":
            ".txt",
    }

    if content_type in mapping:
        return mapping[
            content_type
        ]

    guessed = mimetypes.guess_extension(
        content_type
    )

    return (
        guessed
        or ".bin"
    )


# ============================================================
# DOWNLOAD A DOCUMENT
# ============================================================

def download_document(
    session: requests.Session,
    doc: Document,
    product_name: str,
    folders: dict[str, Path],
    base: Path,
    manifest: dict,
) -> tuple[str, str | None]:
    key = doc.key

    previous = (
        manifest[
            "documents"
        ].get(
            key
        )
    )

    if previous:
        filename = previous.get(
            "filename"
        )

        category = previous.get(
            "category"
        )

        if (
            filename
            and category
            in folders
        ):
            existing = (
                folders[
                    category
                ]
                / filename
            )

            if existing.exists():
                return (
                    "existing",
                    filename,
                )

    try:
        response = session.get(
            doc.url,
            timeout=150,
            allow_redirects=True,
        )

        response.raise_for_status()

    except Exception as error:
        LOG.warning(
            "Download failed: %s | %s",
            doc.url,
            error,
        )

        return (
            "failed",
            None,
        )

    if (
        len(
            response.content
        )
        > MAX_FILE_MB
        * 1024
        * 1024
    ):
        LOG.warning(
            "File larger than safety limit: %s",
            doc.url,
        )

        return (
            "failed",
            None,
        )

    content_type = (
        response.headers.get(
            "Content-Type",
            "",
        )
        .lower()
    )

    # Do not silently save an error/login HTML page as a PDF.
    if (
        "text/html"
        in content_type
        and Path(
            urlparse(
                doc.url
            ).path
        ).suffix.lower()
        not in {
            ".html",
            ".htm",
        }
    ):
        # Some Inovance /cms/book/ pages are legitimate HTML wrappers.
        # Keep them only when their title/category clearly identifies them.
        if (
            "/cms/book/"
            not in doc.url.lower()
        ):
            return (
                "failed",
                None,
            )

    extension = extension_from_response(
        response,
        doc.url,
    )

    number = next_number(
        folders[
            doc.category
        ],
        product_name,
        doc.category,
    )

    filename = (
        f"{safe_name(product_name)}_"
        f"{doc.category} "
        f"{number}"
        f"{extension}"
    )

    path = (
        folders[
            doc.category
        ]
        / filename
    )

    temporary = (
        path.parent
        / (
            path.name
            + ".part"
        )
    )

    temporary.write_bytes(
        response.content
    )

    os.replace(
        temporary,
        path,
    )

    manifest[
        "documents"
    ][
        key
    ] = {
        "category":
            doc.category,

        "filename":
            filename,

        "title":
            doc.title,

        "type_text":
            doc.type_text,

        "section":
            doc.section,

        "source":
            doc.source,

        "source_url":
            doc.url,

        "resolved_url":
            response.url,

        "size":
            len(
                response.content
            ),
    }

    save_manifest(
        base,
        manifest,
    )

    time.sleep(
        DOWNLOAD_DELAY_SECONDS
    )

    return (
        "downloaded",
        filename,
    )


# ============================================================
# PLAYWRIGHT HELPERS
# ============================================================

def dismiss_overlays(
    page,
) -> None:
    selectors = [
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Accept cookies")',
        'button:has-text("Accept")',
        'button:has-text("I agree")',
    ]

    for selector in selectors:
        try:
            item = page.locator(
                selector
            )

            if (
                item.count()
                and item.first.is_visible()
            ):
                item.first.click(
                    force=True,
                    timeout=2000,
                )

                page.wait_for_timeout(
                    400
                )

                break

        except Exception:
            pass


def goto_page(
    page,
    url: str,
    label: str,
) -> None:
    last_error = None

    for attempt in range(
        1,
        4,
    ):
        try:
            print(
                f"  Opening {label} "
                f"(attempt {attempt}/3)..."
            )

            page.goto(
                url,
                wait_until="domcontentloaded",
                timeout=PAGE_TIMEOUT_MS,
            )

            page.wait_for_timeout(
                PAGE_WAIT_MS
            )

            dismiss_overlays(
                page
            )

            return

        except Exception as error:
            last_error = error

            page.wait_for_timeout(
                1000
                * attempt
            )

    raise RuntimeError(
        f"Could not open {label}: "
        f"{last_error}"
    )


def slow_scroll(
    page,
    steps: int = 14,
) -> None:
    for _ in range(
        steps
    ):
        try:
            page.mouse.wheel(
                0,
                650,
            )
        except Exception:
            pass

        page.wait_for_timeout(
            220
        )


def link_context(
    link,
) -> str:
    try:
        return normalize_space(
            link.evaluate(
                """
                el => {
                    const selectors = [
                        'tr',
                        'li',
                        'article',
                        'section',
                        '[class*="download" i]',
                        '[class*="document" i]',
                        '[class*="manual" i]',
                        '[class*="brochure" i]',
                        '[class*="catalog" i]',
                        '[class*="file" i]'
                    ];

                    for (const selector of selectors) {
                        const node = el.closest(selector);

                        if (node) {
                            const text =
                                (node.innerText || '').trim();

                            if (
                                text
                                &&
                                text.length < 6000
                            ) {
                                return text;
                            }
                        }
                    }

                    let node = el;

                    for (
                        let i = 0;
                        i < 5 && node;
                        i++,
                        node = node.parentElement
                    ) {
                        const text =
                            (node.innerText || '').trim();

                        if (
                            text
                            &&
                            text.length < 3000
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


# ============================================================
# JSON/XHR HARVESTING
# ============================================================

TITLE_KEYS = (
    "title",
    "name",
    "fileName",
    "filename",
    "file_name",
    "documentName",
    "document_name",
    "docName",
    "doc_name",
)

TYPE_KEYS = (
    "category",
    "type",
    "documentType",
    "document_type",
    "docType",
    "doc_type",
    "className",
    "class_name",
)

URL_KEYS = (
    "url",
    "href",
    "link",
    "downloadUrl",
    "download_url",
    "fileUrl",
    "file_url",
    "path",
    "src",
)


def dict_value(
    obj: dict,
    keys,
) -> str:
    for key in keys:
        value = obj.get(
            key
        )

        if isinstance(
            value,
            (
                str,
                int,
                float,
            ),
        ):
            text = normalize_space(
                value
            )

            if text:
                return text

    lower = {
        str(
            key
        ).lower():
            value
        for key, value
        in obj.items()
    }

    for key in keys:
        value = lower.get(
            str(
                key
            ).lower()
        )

        if isinstance(
            value,
            (
                str,
                int,
                float,
            ),
        ):
            text = normalize_space(
                value
            )

            if text:
                return text

    return ""


def harvest_json(
    obj,
    store: DocumentStore,
    base_url: str,
    section_hint: str = "",
    depth: int = 0,
    enforce_product_match: bool = False,
) -> None:
    if depth > 22:
        return

    if isinstance(
        obj,
        dict,
    ):
        title = dict_value(
            obj,
            TITLE_KEYS,
        )

        type_text = dict_value(
            obj,
            TYPE_KEYS,
        )

        own_section = (
            type_text
            or section_hint
        )

        for value in obj.values():
            if not isinstance(
                value,
                str,
            ):
                continue

            candidate = clean_url(
                value,
                base_url,
            )

            if looks_like_file_url(
                candidate
            ):
                store.add(
                    raw_url=candidate,
                    title=title,
                    type_text=type_text,
                    section=own_section,
                    source="xhr-json",
                    enforce_product_match=enforce_product_match,
                )

        for value in obj.values():
            harvest_json(
                value,
                store,
                base_url,
                section_hint=own_section,
                depth=depth + 1,
                enforce_product_match=enforce_product_match,
            )

    elif isinstance(
        obj,
        list,
    ):
        for value in obj:
            harvest_json(
                value,
                store,
                base_url,
                section_hint=section_hint,
                depth=depth + 1,
                enforce_product_match=enforce_product_match,
            )


# ============================================================
# DOM DOCUMENT COLLECTION
# ============================================================

def collect_dom_documents(
    page,
    store: DocumentStore,
    source: str,
    enforce_product_match: bool = False,
) -> None:
    links = page.locator(
        "a[href]"
    )

    for index in range(
        links.count()
    ):
        link = links.nth(
            index
        )

        try:
            href = link.get_attribute(
                "href"
            )

            if not href:
                continue

            full_url = clean_url(
                href,
                page.url,
            )

            if not looks_like_file_url(
                full_url
            ):
                continue

            try:
                text = normalize_space(
                    link.inner_text(
                        timeout=700
                    )
                )
            except Exception:
                text = ""

            try:
                title_attr = normalize_space(
                    link.get_attribute(
                        "title"
                    )
                )
            except Exception:
                title_attr = ""

            context = link_context(
                link
            )

            combined_title = (
                text
                or title_attr
                or Path(
                    unquote(
                        urlparse(
                            full_url
                        ).path
                    )
                ).name
            )

            # Extract explicit category-like words from context.
            type_text = ""

            type_patterns = [
                r"\bUser Guide\b",
                r"\bInstallation Guide\b",
                r"\bProgramming Guide\b",
                r"\bCommunication Guide\b",
                r"\bManual\b",
                r"\bBrochure\b",
                r"\bCatalog(?:ue)?\b",
                r"\bData ?sheet\b",
            ]

            for pattern in type_patterns:
                match = re.search(
                    pattern,
                    context,
                    re.IGNORECASE,
                )

                if match:
                    type_text = (
                        match.group(0)
                    )
                    break

            section = ""

            upper_context = (
                context.upper()
            )

            for section_name in (
                "BROCHURE&CATALOG",
                "BROCHURE & CATALOG",
                "PRODUCT MANUAL",
                "MANUALS AND USER GUIDES",
                "BROCHURES",
            ):
                if section_name in upper_context:
                    section = section_name
                    break

            store.add(
                raw_url=full_url,
                title=combined_title,
                type_text=type_text,
                section=(
                    section
                    or context[:800]
                ),
                source=source,
                enforce_product_match=enforce_product_match,
            )

        except Exception:
            continue


# ============================================================
# OPEN/COLLECT GLOBAL INOVANCE.COM PRODUCT PAGE
# ============================================================

def collect_global_product_page(
    context,
    product_name: str,
    product_url: str,
) -> DocumentStore:
    """
    Collect ONLY documents shown on this exact product page.

    We intentionally do NOT:
      - scan the "All" tab
      - search the central Inovance documentation library
      - search other products
      - merge broad product/document JSON

    Target product-page tabs:
      BROCHURE&CATALOG
      PRODUCT MANUAL
    """

    page = context.new_page()

    store = DocumentStore(
        product_name,
        product_url,
    )

    try:
        goto_page(
            page,
            product_url,
            product_name,
        )

        # ----------------------------------------------------
        # OPEN THE PRODUCT'S DOWNLOAD TAB
        # ----------------------------------------------------

        download_opened = False

        selectors = [
            '[role="tab"]:has-text("Download")',
            'a:has-text("Download")',
            'button:has-text("Download")',
        ]

        for selector in selectors:
            try:
                items = page.locator(
                    selector
                )

                for index in range(
                    min(
                        items.count(),
                        15,
                    )
                ):
                    item = items.nth(
                        index
                    )

                    if not item.is_visible():
                        continue

                    try:
                        item_text = normalize_space(
                            item.inner_text(
                                timeout=800
                            )
                        )
                    except Exception:
                        item_text = ""

                    # Avoid row-level download icons/buttons.
                    if item_text.casefold() != "download":
                        continue

                    item.click(
                        force=True,
                        timeout=3500,
                    )

                    page.wait_for_timeout(
                        PAGE_WAIT_MS
                    )

                    download_opened = True
                    break

            except Exception:
                continue

            if download_opened:
                break

        slow_scroll(
            page,
            8,
        )

        # ----------------------------------------------------
        # TARGET TABS ONLY
        # ----------------------------------------------------

        target_tabs = [
            "BROCHURE&CATALOG",
            "BROCHURE & CATALOG",
            "PRODUCT MANUAL",
        ]

        processed_logical_tabs = set()

        for label in target_tabs:
            logical = (
                "BROCHURE&CATALOG"
                if "BROCHURE" in label
                else "PRODUCT MANUAL"
            )

            if logical in processed_logical_tabs:
                continue

            try:
                matches = page.get_by_text(
                    re.compile(
                        rf"^{re.escape(label)}$",
                        re.IGNORECASE,
                    )
                )
            except Exception:
                continue

            if matches.count() == 0:
                continue

            tab = None

            for index in range(
                min(
                    matches.count(),
                    10,
                )
            ):
                candidate = matches.nth(
                    index
                )

                try:
                    if candidate.is_visible():
                        tab = candidate
                        break
                except Exception:
                    continue

            if tab is None:
                continue

            try:
                tab.scroll_into_view_if_needed(
                    timeout=3000,
                )
            except Exception:
                pass

            try:
                tab.click(
                    force=True,
                    timeout=3500,
                )
            except Exception:
                try:
                    tab.evaluate(
                        "el => el.click()"
                    )
                except Exception:
                    continue

            processed_logical_tabs.add(
                logical
            )

            page.wait_for_timeout(
                PAGE_WAIT_MS
            )

            slow_scroll(
                page,
                4,
            )

            # ------------------------------------------------
            # COLLECT ONLY ROWS FROM THE CURRENT FILTERED TAB
            # ------------------------------------------------

            # Product download results are table-like rows.
            # First scan direct file links that appear inside those rows.
            links = page.locator(
                "a[href]"
            )

            before_count = len(
                store.docs
            )

            for index in range(
                links.count()
            ):
                link = links.nth(
                    index
                )

                try:
                    if not link.is_visible():
                        continue
                except Exception:
                    continue

                try:
                    href = link.get_attribute(
                        "href"
                    )
                except Exception:
                    href = ""

                if not href:
                    continue

                full_url = clean_url(
                    href,
                    page.url,
                )

                if not looks_like_file_url(
                    full_url
                ):
                    continue

                context_text = link_context(
                    link
                )

                # Reject links outside the currently selected results table.
                # A proper Inovance row normally contains fields like:
                # File name / Category / Version / Size / Data code / Operate.
                lower_context = context_text.lower()

                if not (
                    "brochure/catalog"
                    in lower_context
                    or "user guide"
                    in lower_context
                    or "manual"
                    in lower_context
                    or "instruction"
                    in lower_context
                    or "data code"
                    in lower_context
                    or "version"
                    in lower_context
                ):
                    continue

                try:
                    link_text = normalize_space(
                        link.inner_text(
                            timeout=700
                        )
                    )
                except Exception:
                    link_text = ""

                title = link_text

                if not title:
                    # Try to extract the first meaningful line from the row.
                    lines = [
                        normalize_space(
                            line
                        )
                        for line in context_text.splitlines()
                        if normalize_space(
                            line
                        )
                    ]

                    ignored_labels = {
                        "file name",
                        "category",
                        "version",
                        "size",
                        "data code",
                        "operate",
                        "download",
                        "preview",
                    }

                    for line in lines:
                        if line.casefold() in ignored_labels:
                            continue

                        if re.fullmatch(
                            r"[A-Z]\d{2}",
                            line,
                            re.IGNORECASE,
                        ):
                            continue

                        if re.fullmatch(
                            r"\d+(?:\.\d+)?\s*(?:KB|MB|GB)",
                            line,
                            re.IGNORECASE,
                        ):
                            continue

                        title = line
                        break

                type_text = ""

                type_match = re.search(
                    r"\b("
                    r"Brochure/Catalog|"
                    r"Brochure|"
                    r"Catalog(?:ue)?|"
                    r"User Guide|"
                    r"Installation Guide|"
                    r"Programming Guide|"
                    r"Communication Guide|"
                    r"Safety Instructions|"
                    r"Manual|"
                    r"Data ?sheet"
                    r")\b",
                    context_text,
                    re.IGNORECASE,
                )

                if type_match:
                    type_text = (
                        type_match.group(0)
                    )

                if (
                    logical == "PRODUCT MANUAL"
                    and not type_text
                ):
                    type_text = "Product Manual"

                store.add(
                    raw_url=full_url,
                    title=title,
                    type_text=type_text,
                    section=logical,
                    source=(
                        "product-tab:"
                        + logical
                    ),
                    enforce_product_match=False,
                )

            after_count = len(
                store.docs
            )

            print(
                f"  {logical}: "
                f"{after_count - before_count} "
                f"new target document(s)"
            )

        return store

    finally:
        page.close()


# ============================================================
# OPEN/COLLECT INOVANCE.EU PRODUCT PAGE
# ============================================================

def collect_eu_product_page(
    context,
    product_name: str,
    product_url: str,
) -> DocumentStore:
    page = context.new_page()

    store = DocumentStore(
        product_name,
        product_url,
    )

    try:
        goto_page(
            page,
            product_url,
            product_name,
        )

        slow_scroll(
            page,
            8,
        )

        collect_dom_documents(
            page,
            store,
            source="eu-product-dom",
        )

    finally:
        page.close()

    return store


# ============================================================
# CENTRAL GLOBAL DOCUMENTATION FALLBACK
# ============================================================

GLOBAL_DOCUMENTATION_URL = (
    "https://www.inovance.com/"
    "global/support/"
    "download-documentation.html"
)


def collect_global_documentation_search(
    context,
    product_name: str,
) -> DocumentStore:
    page = context.new_page()

    store = DocumentStore(
        product_name,
        GLOBAL_DOCUMENTATION_URL,
    )

    xhr_store = DocumentStore(
        product_name,
        GLOBAL_DOCUMENTATION_URL,
    )

    seen_json = set()

    def response_listener(
        response,
    ):
        try:
            response_url = response.url

            if response_url in seen_json:
                return

            content_type = (
                response.headers.get(
                    "content-type",
                    "",
                )
                .lower()
            )

            if "json" not in content_type:
                return

            lower = (
                response_url.lower()
            )

            if not any(
                token in lower
                for token in (
                    "search",
                    "download",
                    "document",
                    "file",
                    "resource",
                    "portal",
                )
            ):
                return

            seen_json.add(
                response_url
            )

            harvest_json(
                response.json(),
                xhr_store,
                response_url,
                enforce_product_match=True,
            )

        except Exception:
            pass

    page.on(
        "response",
        response_listener,
    )

    try:
        goto_page(
            page,
            GLOBAL_DOCUMENTATION_URL,
            "Inovance documentation search",
        )

        # The page has a "Search what you want" input.
        inputs = page.locator(
            'input[placeholder*="Search" i]'
        )

        used_input = False

        for index in range(
            min(
                inputs.count(),
                10,
            )
        ):
            item = inputs.nth(
                index
            )

            try:
                if not item.is_visible():
                    continue

                item.fill(
                    product_name
                )

                item.press(
                    "Enter"
                )

                used_input = True

                break

            except Exception:
                continue

        if used_input:
            page.wait_for_timeout(
                3000
            )

        slow_scroll(
            page,
            10,
        )

        collect_dom_documents(
            page,
            store,
            source="global-doc-search-dom",
            enforce_product_match=True,
        )

        store.merge(
            xhr_store
        )

        # Some result rows expose Preview + Download buttons rather than
        # direct filename anchors. Look for hrefs in the same row/container.
        download_controls = page.locator(
            'a:has-text("Download"), '
            'button:has-text("Download"), '
            '[title*="download" i], '
            '[aria-label*="download" i]'
        )

        for index in range(
            min(
                download_controls.count(),
                200,
            )
        ):
            control = download_controls.nth(
                index
            )

            try:
                if not control.is_visible():
                    continue
            except Exception:
                continue

            context_text = link_context(
                control
            )

            if not document_relevant_to_product(
                product_name,
                context_text,
                context_text,
                "",
            ):
                continue

            try:
                href = control.get_attribute(
                    "href"
                )
            except Exception:
                href = ""

            if href:
                full_url = clean_url(
                    href,
                    page.url,
                )

                if looks_like_file_url(
                    full_url
                ):
                    store.add(
                        raw_url=full_url,
                        title=context_text,
                        section=context_text,
                        source="global-doc-search-control",
                        enforce_product_match=True,
                    )

    finally:
        page.close()

    return store


# ============================================================
# CENTRAL INOVANCE.EU DOWNLOADS FALLBACK
# ============================================================

EU_DOWNLOAD_PAGES = (
    "https://www.inovance.eu/downloads",
    "https://www.inovance.eu/south-korea/downloads",
    "https://www.inovance.eu/india/downloads",
)


def collect_eu_downloads(
    context,
    product_name: str,
) -> DocumentStore:
    store = DocumentStore(
        product_name,
        EU_DOWNLOAD_PAGES[0],
    )

    for url in EU_DOWNLOAD_PAGES:
        page = context.new_page()

        try:
            goto_page(
                page,
                url,
                "Inovance EU downloads",
            )

            slow_scroll(
                page,
                8,
            )

            collect_dom_documents(
                page,
                store,
                source=(
                    "eu-downloads:"
                    + url
                ),
                enforce_product_match=True,
            )

        except Exception as error:
            LOG.info(
                "EU downloads fallback skipped %s: %s",
                url,
                error,
            )

        finally:
            page.close()

    return store


# ============================================================
# EXPAND "LOAD MORE" / DYNAMIC RESULTS IF PRESENT
# ============================================================

def expand_page_results(
    page,
) -> None:
    no_progress = 0

    last_count = -1

    for _ in range(
        MAX_EXPANSION_ROUNDS
    ):
        try:
            count = page.locator(
                "a[href]"
            ).count()
        except Exception:
            count = 0

        if count == last_count:
            no_progress += 1
        else:
            no_progress = 0
            last_count = count

        if (
            no_progress
            >= MAX_NO_PROGRESS_ROUNDS
        ):
            break

        clicked = False

        selectors = [
            'button:has-text("Load More")',
            'button:has-text("Show More")',
            'button:has-text("More")',
            'a:has-text("Load More")',
            'a:has-text("Show More")',
        ]

        for selector in selectors:
            try:
                items = page.locator(
                    selector
                )

                for index in range(
                    min(
                        items.count(),
                        10,
                    )
                ):
                    item = items.nth(
                        index
                    )

                    if not item.is_visible():
                        continue

                    item.click(
                        force=True,
                        timeout=2500,
                    )

                    page.wait_for_timeout(
                        1000
                    )

                    clicked = True

                    break

            except Exception:
                continue

            if clicked:
                break

        if not clicked:
            break


# ============================================================
# PRODUCT COLLECTION ORCHESTRATION
# ============================================================

def collect_product_documents(
    browser,
    product_name: str,
    product_url: str,
) -> tuple[
    DocumentStore,
    list[str],
]:
    """
    Product-page-only collection.

    This is intentionally strict.  A document is not collected merely
    because it exists somewhere in Inovance's central library; it must
    be exposed by the exact product URL from Asset Product List.xlsx.
    """

    context = browser.new_context(
        viewport={
            "width": 1480,
            "height": 1000,
        },
        locale="en-US",
        accept_downloads=True,
    )

    combined = DocumentStore(
        product_name,
        product_url,
    )

    notes = []

    try:
        host = (
            urlparse(
                product_url
            ).hostname
            or ""
        ).lower()

        try:
            if (
                host == "inovance.com"
                or host.endswith(
                    ".inovance.com"
                )
            ):
                product_store = (
                    collect_global_product_page(
                        context,
                        product_name,
                        product_url,
                    )
                )

            elif (
                host == "inovance.eu"
                or host.endswith(
                    ".inovance.eu"
                )
            ):
                # EU product pages are already product-specific.
                product_store = (
                    collect_eu_product_page(
                        context,
                        product_name,
                        product_url,
                    )
                )

            else:
                raise RuntimeError(
                    "URL is not an official Inovance "
                    "product host."
                )

            combined.merge(
                product_store
            )

        except Exception as error:
            notes.append(
                "Product page collection: "
                + str(
                    error
                )[:300]
            )

        return (
            combined,
            notes,
        )

    finally:
        context.close()


# ============================================================
# DEBUG DOCUMENT LIST
# ============================================================

def write_debug_documents(
    product_name: str,
    store: DocumentStore,
    notes: list[str],
) -> None:
    DEBUG_FOLDER.mkdir(
        parents=True,
        exist_ok=True,
    )

    path = (
        DEBUG_FOLDER
        / (
            safe_name(
                product_name
            )
            + "_documents.txt"
        )
    )

    grouped = store.by_category()

    lines = [
        f"PRODUCT: {product_name}",
        "",
    ]

    if notes:
        lines.append(
            "NOTES:"
        )

        for note in notes:
            lines.append(
                f"- {note}"
            )

        lines.append(
            ""
        )

    for category in CATEGORIES:
        docs = grouped[
            category
        ]

        lines.extend(
            [
                "=" * 75,
                f"{category.upper()} ({len(docs)})",
                "=" * 75,
            ]
        )

        for index, doc in enumerate(
            docs,
            1,
        ):
            lines.append(
                f"{index}. {doc.title}"
            )

            if doc.type_text:
                lines.append(
                    f"TYPE: {doc.type_text}"
                )

            if doc.section:
                lines.append(
                    f"SECTION: {doc.section[:500]}"
                )

            lines.append(
                f"SOURCE: {doc.source}"
            )

            lines.append(
                f"URL: {doc.url}"
            )

            lines.append(
                ""
            )

    path.write_text(
        "\n".join(
            lines
        ),
        encoding="utf-8",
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
    company = str(
        row[
            "Competitor"
        ]
    )

    product = str(
        row[
            "Product Name"
        ]
    )

    if not df.empty:
        df = df[
            ~(
                (
                    df[
                        "Competitor"
                    ].astype(str)
                    == company
                )
                &
                (
                    df[
                        "Product Name"
                    ].astype(str)
                    == product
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
            "Close it before running the scraper."
        )

    return df


def product_complete(
    df: pd.DataFrame,
    company: str,
    product_name: str,
) -> bool:
    if df.empty:
        return False

    rows = df[
        (
            df[
                "Competitor"
            ].astype(str)
            == str(
                company
            )
        )
        &
        (
            df[
                "Product Name"
            ].astype(str)
            == str(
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
        .lower()
        == "complete"
    )


# ============================================================
# PROCESS ONE PRODUCT
# ============================================================

def process_product(
    browser,
    session: requests.Session,
    product_name: str,
    product_url: str,
) -> tuple[
    dict,
    str,
    str,
]:
    print()
    print(
        "#" * 72
    )

    print(
        f"Inovance - {product_name}"
    )

    print(
        "#" * 72
    )

    base, folders = (
        create_product_folders(
            product_name
        )
    )

    manifest = load_manifest(
        base
    )

    store, notes = (
        collect_product_documents(
            browser,
            product_name,
            product_url,
        )
    )

    write_debug_documents(
        product_name,
        store,
        notes,
    )

    grouped = store.by_category()

    print()
    print(
        "DOCUMENTS DISCOVERED"
    )

    for category in CATEGORIES:
        print(
            f"  {category}: "
            f"{len(grouped[category])}"
        )

    stats = {}

    failures = []

    for category in CATEGORIES:
        downloaded = 0
        existing = 0
        failed = 0

        docs = grouped[
            category
        ]

        print()
        print(
            "=" * 68
        )

        print(
            f"DOWNLOADING {category.upper()} "
            f"({len(docs)})"
        )

        print(
            "=" * 68
        )

        for doc in docs:
            print(
                f"  {doc.title[:100]}"
            )

            status, filename = (
                download_document(
                    session=session,
                    doc=doc,
                    product_name=product_name,
                    folders=folders,
                    base=base,
                    manifest=manifest,
                )
            )

            if status == "downloaded":
                downloaded += 1

                print(
                    f"    SAVED: {filename}"
                )

            elif status == "existing":
                existing += 1

                print(
                    f"    EXISTS: {filename}"
                )

            else:
                failed += 1

                failures.append(
                    f"{category}: {doc.title}"
                )

                print(
                    "    DOWNLOAD FAILED"
                )

        stats[
            category
        ] = {
            "found":
                len(
                    docs
                ),

            "available":
                downloaded
                + existing,

            "downloaded":
                downloaded,

            "existing":
                existing,

            "failed":
                failed,
        }

    total_found = sum(
        data[
            "found"
        ]
        for data
        in stats.values()
    )

    total_available = sum(
        data[
            "available"
        ]
        for data
        in stats.values()
    )

    remarks = []

    if total_found == 0:
        remarks.append(
            "No target Inovance documents "
            "were discovered."
        )

    for category, data in stats.items():
        if (
            data[
                "failed"
            ]
            > 0
        ):
            remarks.append(
                f"{category}: "
                f"{data['failed']} "
                f"download(s) failed"
            )

        if (
            data[
                "found"
            ]
            != data[
                "available"
            ]
        ):
            remarks.append(
                f"{category}: "
                f"{data['found']} discovered, "
                f"{data['available']} "
                f"saved/existing"
            )

    if notes:
        # Notes about a fallback page failure do not necessarily make
        # an otherwise successful product wrong. Record them only when
        # discovery or downloading is incomplete.
        if (
            total_found == 0
            or failures
        ):
            remarks.extend(
                notes[:3]
            )

    status = (
        "Complete"
        if (
            total_found > 0
            and
            total_found
            == total_available
            and
            not failures
        )
        else
        "Review"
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
    ] = total_available

    return (
        counts,
        status,
        "; ".join(
            dict.fromkeys(
                remarks
            )
        ),
    )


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
        "=" * 72
    )

    print(
        "INOVANCE PRODUCT-PAGE-ONLY DOCUMENT SCRAPER"
    )

    print(
        "=" * 72
    )

    print(
        f"Inovance products selected: "
        f"{len(target)}"
    )

    print(
        "Output:"
    )

    print(
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
    )

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            headless=HEADLESS,
        )

        try:
            total_products = len(
                target
            )

            for position, (_, row) in enumerate(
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
                    "=" * 72
                )

                print(
                    f"PRODUCT "
                    f"{position}/"
                    f"{total_products}: "
                    f"{product_name}"
                )

                print(
                    "=" * 72
                )

                if (
                    not product_url
                    or urlparse(
                        product_url
                    ).scheme
                    not in {
                        "http",
                        "https",
                    }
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
                            "Missing or invalid "
                            "Inovance product URL.",
                    }

                    results = save_result(
                        results,
                        result_row,
                    )

                    continue

                if (
                    SKIP_COMPLETED_PRODUCTS
                    and product_complete(
                        results,
                        company,
                        product_name,
                    )
                ):
                    print(
                        "Already Complete - skipping."
                    )

                    continue

                try:
                    counts, status, remarks = (
                        process_product(
                            browser,
                            session,
                            product_name,
                            product_url,
                        )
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
                    LOG.exception(
                        "Product failed: %s",
                        product_name,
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
        "Documents:"
    )

    print(
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
    )

    print(
        "Results:"
    )

    print(
        RESULTS_FILE
    )

    print(
        "Debug:"
    )

    print(
        DEBUG_FOLDER
    )


if __name__ == "__main__":
    main()
