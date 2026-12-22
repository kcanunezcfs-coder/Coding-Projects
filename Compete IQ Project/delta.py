#!/usr/bin/env python3
"""
DELTA FULL AUTO PRODUCT DOCUMENT SCRAPER
==============================

Accuracy-first scraper for the Delta rows in "Asset Product List.xlsx".

It processes only:
    Competitor == "Delta"

It saves only:
    Datasheet
    Manual
    Brochure
    Catalogue

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Delta\\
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

ACCURACY RULES
--------------
1. Start from the exact Delta product URL in Asset Product List.xlsx.
2. Collect exact product-matching Quick Downloads / direct product links.
3. Follow that product page's Download Center link.
4. Search the Download Center using the exact model code.
5. Accept only result rows that still match that exact model.
6. Ignore software, firmware, drawings, certificates, application notes,
   electrical parameter files, and unrelated products.
7. Keep different revisions/documents. Remove only exact duplicate identities.

Install:
    python -m pip install pandas openpyxl requests playwright urllib3
    python -m playwright install chromium

Run:
    python delta_scraper.py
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
import requests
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

TARGET_COMPETITOR = "Delta"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)

COMPETITOR_FOLDER = "Delta"

RESULTS_FILE = BASE_DIR / "delta_auto_results.xlsx"
ERROR_LOG = BASE_DIR / "delta_auto_errors.log"
DEBUG_FOLDER = BASE_DIR / "delta_auto_debug"

# Test first five Delta rows.
# After validating them, change to:
# TEST_LIMIT = None
TEST_LIMIT = None

# Test one exact product if needed:
# ONLY_PRODUCT = "MH300 Series"
ONLY_PRODUCT = None

# Keep browser visible while testing.
HEADLESS = True

# During initial testing keep False.
SKIP_COMPLETED_PRODUCTS = False

# Download Center language behavior:
# Delta publishes many language variants.
# True keeps English / Multilingual when the row exposes a language label.
ENGLISH_PREFERRED_ONLY = True

PAGE_TIMEOUT_MS = 90000
SEARCH_WAIT_MS = 2600
PRODUCT_DELAY_SECONDS = 2
DOWNLOAD_DELAY_SECONDS = 0.25

MAX_FILE_MB = 200
MAX_RESULT_ROWS = 500
MAX_SCROLL_STEPS = 16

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
# DELTA HOSTS / FILE TYPES
# ============================================================

DELTA_HOST_SUFFIXES = (
    "deltaww.com",
)

DIRECT_FILE_HOST_HINTS = (
    "filecenter.deltaww.com",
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

# Documents we intentionally DO NOT save.
NON_TARGET_TERMS = (
    "software",
    "firmware",
    "utility package",
    "electrical parameter",
    "parameter file",
    "certificate",
    "certification",
    "dimension",
    "dimensions",
    "drawing",
    "cad",
    "application note",
    "white paper",
    "optional accessories",
)

DATASHEET_TERMS = (
    "datasheet",
    "data sheet",
    "databrief",
    "data brief",
    "specification sheet",
    "technical data sheet",
)

MANUAL_TERMS = (
    "manual",
    "operation manual",
    "operating manual",
    "user manual",
    "user guide",
    "installation instructions",
    "installation instruction",
    "installation manual",
    "installation guide",
    "quick installation guide",
    "quick start guide",
    "connection manual",
    "communication manual",
    "programming manual",
    "programming guide",
    "technical manual",
    "instruction manual",
    "service manual",
)

BROCHURE_TERMS = (
    "brochure",
    "leaflet",
    "flyer",
    "product brief",
)

CATALOGUE_TERMS = (
    "catalogue",
    "catalog",
)

MANUAL_DATA_TYPES = (
    "operation manual",
    "user manual",
    "installation instructions",
    "installation instruction",
    "quick installation guide",
    "connection manual",
)

DATASHEET_DATA_TYPES = (
    "databrief",
    "data brief",
)

CATALOGUE_DATA_TYPES = (
    "catalog",
    "catalogue",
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


def host_is_delta(url: str) -> bool:
    try:
        host = (
            urlparse(url).hostname
            or ""
        ).lower()

    except Exception:
        return False

    return any(
        host == suffix
        or host.endswith(
            "." + suffix
        )
        for suffix
        in DELTA_HOST_SUFFIXES
    )


def clean_url(
    raw_url: str,
    base: str = "",
) -> str:
    if not raw_url:
        return ""

    text = str(
        raw_url
    ).strip()

    if text.lower() in {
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
            text.replace(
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
            or lower
            in {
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


def is_direct_delta_file(
    url: str,
) -> bool:
    if not url:
        return False

    if not host_is_delta(
        url
    ):
        return False

    parsed = urlparse(
        url
    )

    host = (
        parsed.hostname
        or ""
    ).lower()

    path = unquote(
        parsed.path
    ).lower()

    extension = Path(
        path
    ).suffix.lower()

    if extension in FILE_EXTENSIONS:
        return True

    if any(
        hint in host
        for hint
        in DIRECT_FILE_HOST_HINTS
    ):
        if (
            "/products/download/"
            in path
            or
            "/download/"
            in path
        ):
            return True

    return False


# ============================================================
# PRODUCT MODEL MATCHING
# ============================================================

GENERIC_NAME_WORDS = {
    "series",
    "motion",
    "cpu",
    "open",
    "loop",
    "vector",
    "control",
    "flexible",
    "standard",
    "compact",
    "drive",
    "drives",
    "ac",
    "motor",
    "servo",
    "medium",
    "voltage",
    "plus",
}


def product_model_terms(
    product_name: str,
) -> list[str]:
    """
    Convert workbook names into conservative search/model terms.

    Examples:
        MH300 Series          -> MH300
        VFD-EL-W Series      -> VFD-EL-W
        VFD-L1 Plus Series   -> VFD-L1 Plus, VFD-L1
        C2000 Plus Series    -> C2000 Plus, C2000
        MPD / MP300 Series   -> MPD, MP300
        AX-3 Series Motion CPU -> AX-3
        ASDA-W3 Series       -> ASDA-W3
    """

    source = normalize_space(
        product_name
    )

    source = re.sub(
        r"\bSeries\b",
        "",
        source,
        flags=re.IGNORECASE,
    )

    source = re.sub(
        r"\bMotion CPU\b",
        "",
        source,
        flags=re.IGNORECASE,
    )

    source = normalize_space(
        source
    )

    candidates = []

    # Slash-separated model families such as MPD / MP300.
    if "/" in source:
        for part in source.split("/"):
            part = normalize_space(
                part
            )

            if part:
                candidates.append(
                    part
                )

    candidates.append(
        source
    )

    # Model-like tokens from the source name.
    model_patterns = re.findall(
        r"\b(?:"
        r"VFD-[A-Z0-9-]+|"
        r"ASDA-[A-Z0-9-]+|"
        r"AX-[A-Z0-9-]+|"
        r"GD[A-Z0-9-]*\d[A-Z0-9-]*|"
        r"[A-Z]{1,5}\d[A-Z0-9-]*"
        r")\b",
        source.upper(),
    )

    candidates.extend(
        model_patterns
    )

    # Plus aliases.
    if " plus" in source.lower():
        without_plus = re.sub(
            r"\s+Plus\b",
            "",
            source,
            flags=re.IGNORECASE,
        )

        candidates.append(
            normalize_space(
                without_plus
            )
        )

    cleaned = []

    for item in candidates:
        item = normalize_space(
            item
        ).strip(
            " -/"
        )

        if not item:
            continue

        if (
            len(
                normalized(
                    item
                )
            )
            < 3
        ):
            continue

        cleaned.append(
            item
        )

    # Longest first.
    cleaned = list(
        dict.fromkeys(
            cleaned
        )
    )

    cleaned.sort(
        key=lambda value: len(
            normalized(
                value
            )
        ),
        reverse=True,
    )

    return cleaned


def flexible_model_pattern(
    term: str,
) -> re.Pattern:
    """
    Builds a boundary-safe regex allowing punctuation/spacing variations.

    C200 does NOT match C2000.
    VFD-EL-W matches VFD_EL_W / VFD EL W.
    """

    chunks = re.findall(
        r"[A-Za-z]+|\d+",
        term,
    )

    if not chunks:
        return re.compile(
            r"a^"
        )

    body = r"[\s_\-/+]*".join(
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
    """
    Requires an exact-ish model code match.

    It intentionally avoids loose substring matching because products such as
    C200 and C2000 are both present in the asset list.
    """

    text = str(
        text
        or ""
    )

    terms = product_model_terms(
        product_name
    )

    if not terms:
        return True

    for term in terms:
        try:
            if flexible_model_pattern(
                term
            ).search(
                text
            ):
                return True

        except Exception:
            continue

    return False


def primary_search_term(
    product_name: str,
) -> str:
    terms = product_model_terms(
        product_name
    )

    if not terms:
        return product_name

    # Prefer a short model code rather than a descriptive phrase.
    model_like = []

    for term in terms:
        if re.search(
            r"\d",
            term,
        ):
            model_like.append(
                term
            )

    if model_like:
        model_like.sort(
            key=lambda value: len(
                value
            )
        )

        return model_like[0]

    return terms[0]


# ============================================================
# CLASSIFICATION
# ============================================================

def classify_document(
    title: str,
    type_text: str = "",
    context: str = "",
    url: str = "",
) -> str | None:
    title = normalize_space(
        title
    )

    type_text = normalize_space(
        type_text
    )

    context = normalize_space(
        context
    )

    filename = unquote(
        Path(
            urlparse(
                url
            ).path
        ).name
    )

    title_file = " | ".join(
        value
        for value
        in (
            title,
            filename,
        )
        if value
    ).lower()

    type_lower = (
        type_text.lower()
    )

    all_text = " | ".join(
        value
        for value
        in (
            title,
            type_text,
            context,
            filename,
        )
        if value
    ).lower()

    if any(
        term
        in all_text
        for term
        in NON_TARGET_TERMS
    ):
        return None

    # Explicit title takes priority.
    if any(
        term
        in title_file
        for term
        in DATASHEET_TERMS
    ):
        return "Datasheet"

    if any(
        term
        in title_file
        for term
        in BROCHURE_TERMS
    ):
        return "Brochure"

    if any(
        term
        in title_file
        for term
        in CATALOGUE_TERMS
    ):
        return "Catalogue"

    if any(
        term
        in title_file
        for term
        in MANUAL_TERMS
    ):
        return "Manual"

    # File path category is highly useful on filecenter.deltaww.com.
    path_lower = unquote(
        urlparse(
            url
        ).path
    ).lower()

    if "/catalogue/" in path_lower:
        if any(
            term
            in title_file
            for term
            in BROCHURE_TERMS
        ):
            return "Brochure"

        return "Catalogue"

    if "/manual/" in path_lower:
        return "Manual"

    if "/datasheet/" in path_lower:
        return "Datasheet"

    if "/brochure/" in path_lower:
        return "Brochure"

    # Download Center Data Type.
    if any(
        term
        in type_lower
        for term
        in DATASHEET_DATA_TYPES
    ):
        return "Datasheet"

    if any(
        term
        in type_lower
        for term
        in MANUAL_DATA_TYPES
    ):
        return "Manual"

    if any(
        term
        in type_lower
        for term
        in CATALOGUE_DATA_TYPES
    ):
        if any(
            term
            in title_file
            for term
            in BROCHURE_TERMS
        ):
            return "Brochure"

        return "Catalogue"

    # "Technical Document" is intentionally NOT automatically classified.
    # We accept it only if the title itself says datasheet / manual / etc.
    return None


# ============================================================
# LANGUAGE
# ============================================================

def language_allowed(
    row_text: str,
) -> bool:
    if not ENGLISH_PREFERRED_ONLY:
        return True

    lower = str(
        row_text
        or ""
    ).lower()

    language_markers = (
        "english",
        "traditional chinese",
        "simplified chinese",
        "japanese",
        "korean",
        "portuguese",
        "norwegian",
        "turkish",
        "german",
        "russian",
        "french",
        "spanish",
        "polish",
        "arabic",
        "multilingual",
        "vietnamese",
        "italian",
        "ukraine",
        "bulgarian",
        "croatian",
        "czech",
        "danish",
        "estonian",
        "finnish",
        "hungarian",
        "icelandic",
        "latvian",
        "lithuanian",
        "romanian",
        "serbian",
        "slovak",
        "slovene",
        "swedish",
        "dutch",
    )

    exposed = [
        marker
        for marker
        in language_markers
        if marker in lower
    ]

    # No explicit language in row -> don't reject.
    if not exposed:
        return True

    return (
        "english"
        in exposed
        or
        "multilingual"
        in exposed
    )


# ============================================================
# DOCUMENT MODEL / STORE
# ============================================================

@dataclass
class DeltaDocument:
    title: str
    category: str
    url: str = ""
    action_url: str = ""
    type_text: str = ""
    context: str = ""
    source: str = ""

    @property
    def identity(self) -> str:
        source = (
            canonical_url(
                self.url
            )
            or canonical_url(
                self.action_url
            )
            or (
                f"{self.category}|"
                f"{normalized(self.title)}"
            )
        )

        return hashlib.sha1(
            source.encode(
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
            DeltaDocument
        ] = {}

    def add(
        self,
        title: str,
        url: str = "",
        action_url: str = "",
        type_text: str = "",
        context: str = "",
        source: str = "",
    ) -> None:
        title = normalize_space(
            title
        )

        context = normalize_space(
            context
        )

        url = clean_url(
            url
        )

        action_url = clean_url(
            action_url
        )

        if not title:
            title = unquote(
                Path(
                    urlparse(
                        url
                        or action_url
                    ).path
                ).name
            )

        combined_match_text = (
            title
            + " "
            + context
            + " "
            + unquote(
                urlparse(
                    url
                    or action_url
                ).path
            )
        )

        if not text_matches_product(
            self.product_name,
            combined_match_text,
        ):
            return

        if not language_allowed(
            context
        ):
            return

        category = classify_document(
            title=title,
            type_text=type_text,
            context=context,
            url=url,
        )

        if not category:
            return

        doc = DeltaDocument(
            title=title,
            category=category,
            url=url,
            action_url=action_url,
            type_text=type_text,
            context=context,
            source=source,
        )

        key = doc.identity

        if key in self.documents:
            existing = self.documents[
                key
            ]

            if (
                url
                and not existing.url
            ):
                existing.url = (
                    url
                )

            if (
                action_url
                and not existing.action_url
            ):
                existing.action_url = (
                    action_url
                )

            if (
                len(
                    title
                )
                > len(
                    existing.title
                )
            ):
                existing.title = (
                    title
                )

            return

        self.documents[
            key
        ] = doc

    def values(
        self,
    ) -> list[DeltaDocument]:
        return list(
            self.documents.values()
        )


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
        / "_delta_manifest.json"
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
            return {
                "documents": {},
            }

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
# REQUESTS SESSION
# ============================================================

def create_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=4,
        connect=4,
        read=3,
        status=3,
        backoff_factor=1.0,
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
                "*/*;q=0.8",

            "Accept-Language":
                "en-US,en;q=0.9",
        }
    )

    return session


# ============================================================
# DOWNLOAD HELPERS
# ============================================================

def extension_from_response(
    response: requests.Response,
    source_url: str,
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
        name = unquote(
            match.group(1)
        ).strip()

        extension = Path(
            name
        ).suffix.lower()

        if extension:
            return extension

    final_path = unquote(
        urlparse(
            response.url
            or source_url
        ).path
    )

    extension = Path(
        final_path
    ).suffix.lower()

    if extension in FILE_EXTENSIONS:
        return extension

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

    return mapping.get(
        content_type,
        ".bin",
    )


def save_bytes(
    body: bytes,
    category: str,
    folders: dict[str, Path],
    manifest: dict,
    suggested_filename: str = "",
) -> tuple[str, bool, str]:
    """
    Save using:
        Manual 1.pdf
        Brochure 1.pdf
        Catalogue 1.pdf
        Datasheet 1.pdf

    Different revisions are kept.
    Only exact byte-for-byte duplicates are removed using SHA-256.
    """

    file_hash = hashlib.sha256(
        body
    ).hexdigest()

    previous_hash = (
        manifest
        .setdefault(
            "hashes",
            {},
        )
        .get(
            file_hash
        )
    )

    if previous_hash:
        old_category = previous_hash.get(
            "category"
        )

        old_filename = previous_hash.get(
            "filename"
        )

        if (
            old_category in folders
            and
            old_filename
            and
            (
                folders[
                    old_category
                ]
                / old_filename
            ).exists()
        ):
            return (
                old_filename,
                False,
                file_hash,
            )

    extension = Path(
        suggested_filename
        or ""
    ).suffix.lower()

    if extension not in FILE_EXTENSIONS:
        if body.startswith(
            b"%PDF"
        ):
            extension = ".pdf"

        elif body.startswith(
            b"PK"
        ):
            extension = ".zip"

        else:
            extension = ".bin"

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

    return (
        filename,
        True,
        file_hash,
    )

def download_direct(
    session: requests.Session,
    context,
    url: str,
) -> tuple[
    str,
    bytes | str | None,
    str | None,
]:
    """
    Fetch an official Delta document.

    First tries the normal requests session.
    If Delta treats that differently from the browser, falls back to the
    Playwright BrowserContext request so the current browser session is used.

    Returns:
        ("downloaded", body, suggested_filename)
        ("failed", error_message, None)
    """

    first_error = ""

    try:
        response = session.get(
            url,
            timeout=150,
            allow_redirects=True,
        )

        response.raise_for_status()

        if (
            len(
                response.content
            )
            >
            MAX_FILE_MB
            * 1024
            * 1024
        ):
            return (
                "failed",
                "File exceeds safety size limit.",
                None,
            )

        content_type = (
            response.headers.get(
                "Content-Type",
                "",
            )
            .lower()
        )

        if (
            "text/html"
            not in content_type
        ):
            suggested = (
                Path(
                    unquote(
                        urlparse(
                            response.url
                            or
                            url
                        ).path
                    )
                ).name
                or
                "document.pdf"
            )

            return (
                "downloaded",
                response.content,
                suggested,
            )

        first_error = (
            "Direct URL returned HTML "
            "instead of a document."
        )

    except Exception as error:
        first_error = str(
            error
        )

    try:
        response = context.request.get(
            url,
            timeout=150000,
            fail_on_status_code=False,
            max_redirects=15,
            headers={
                "Accept":
                    "application/pdf,"
                    "application/octet-stream;q=0.9,"
                    "*/*;q=0.8",
            },
        )

        if response.status < 400:
            body = response.body()

            content_type = (
                response.headers.get(
                    "content-type",
                    "",
                )
                .lower()
            )

            if (
                body
                and
                len(
                    body
                )
                <=
                MAX_FILE_MB
                * 1024
                * 1024
                and
                "text/html"
                not in content_type
            ):
                resolved = (
                    response.url
                    or
                    url
                )

                suggested = (
                    Path(
                        unquote(
                            urlparse(
                                resolved
                            ).path
                        )
                    ).name
                    or
                    "document.pdf"
                )

                return (
                    "downloaded",
                    body,
                    suggested,
                )

    except Exception as error:
        return (
            "failed",
            (
                f"{first_error}; "
                f"browser fallback: "
                f"{error}"
            ),
            None,
        )

    return (
        "failed",
        first_error
        or
        "Delta document request failed.",
        None,
    )

# ============================================================
# PLAYWRIGHT HELPERS
# ============================================================

def dismiss_cookies(
    page,
) -> None:
    selectors = [
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Accept")',
        'button:has-text("OK")',
        'button:has-text("I agree")',
    ]

    for selector in selectors:
        try:
            locator = page.locator(
                selector
            )

            if (
                locator.count()
                and
                locator.first.is_visible()
            ):
                locator.first.click(
                    force=True,
                    timeout=2200,
                )

                page.wait_for_timeout(
                    400
                )

                break

        except Exception:
            pass


def slow_scroll(
    page,
    steps: int = MAX_SCROLL_STEPS,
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
            180
        )


def closest_context(
    element,
) -> str:
    """
    Return the FULL Delta download-result card whenever possible.

    Delta result cards contain metadata such as:
        Category
        Document Type
        Language
        Issue Date
        Download

    The Download/File link itself often sits inside a tiny nested footer.
    The old scraper stopped at that footer, so product names such as CP2000
    were missing from the text used for model matching.

    This function climbs upward and prefers the smallest ancestor that has
    the metadata signature of a complete result card. If no such card is
    found, it falls back to a nearby semantic container.
    """

    try:
        return normalize_space(
            element.evaluate(
                """
                el => {
                    function clean(text) {
                        return (text || '')
                            .replace(/\\s+/g, ' ')
                            .trim();
                    }

                    function metadataScore(text) {
                        let score = 0;

                        if (/\\bCategory\\b/i.test(text)) score++;
                        if (/\\bDocument\\s*Type\\b/i.test(text)) score++;
                        if (/\\bLanguage\\b/i.test(text)) score++;
                        if (/\\bIssue\\s*Date\\b/i.test(text)) score++;
                        if (/\\bDownload\\b/i.test(text)) score++;

                        return score;
                    }

                    let node = el;
                    let fallback = '';

                    for (
                        let i = 0;
                        i < 11 && node;
                        i++, node = node.parentElement
                    ) {
                        const text = clean(node.innerText);

                        if (
                            !text ||
                            text.length < 5 ||
                            text.length > 9000
                        ) {
                            continue;
                        }

                        if (!fallback && text.length <= 3000) {
                            fallback = text;
                        }

                        if (
                            metadataScore(text) >= 3 &&
                            /\\bDownload\\b/i.test(text)
                        ) {
                            return text;
                        }
                    }

                    const selectors = [
                        'tr',
                        'li',
                        'article',
                        'section',
                        '[class*="download" i]',
                        '[class*="document" i]',
                        '[class*="resource" i]',
                        '[class*="item" i]',
                        '[class*="card" i]'
                    ];

                    for (const selector of selectors) {
                        const candidate = el.closest(selector);

                        if (!candidate) continue;

                        const text = clean(candidate.innerText);

                        if (
                            text &&
                            text.length >= 5 &&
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


def full_result_card_from_element(
    element,
):
    """
    Return a Playwright Locator for the complete Delta Download Center card.

    Discovery and clicking must use the same card; otherwise the scraper can
    correctly discover CP2000 but later click a tiny unrelated footer.
    """

    current = element
    fallback = None

    for _ in range(11):
        try:
            text = normalize_space(
                current.inner_text(
                    timeout=700
                )
            )

        except Exception:
            text = ""

        if text and 5 <= len(text) <= 9000:
            if fallback is None and len(text) <= 3000:
                fallback = current

            metadata_score = sum(
                1
                for pattern in (
                    r"\\bCategory\\b",
                    r"\\bDocument\\s*Type\\b",
                    r"\\bLanguage\\b",
                    r"\\bIssue\\s*Date\\b",
                    r"\\bDownload\\b",
                )
                if re.search(
                    pattern,
                    text,
                    re.IGNORECASE,
                )
            )

            if (
                metadata_score >= 3
                and re.search(
                    r"\\bDownload\\b",
                    text,
                    re.IGNORECASE,
                )
            ):
                return current

        try:
            parent = current.locator(
                "xpath=.."
            )

            if parent.count() == 0:
                break

            current = parent.first

        except Exception:
            break

    return fallback


def extract_type_from_context(
    context: str,
) -> str:
    text = normalize_space(
        context
    )

    known = (
        "Quick Installation Guide",
        "Installation Instructions",
        "Operation Manual",
        "Connection Manual",
        "User Manual",
        "Technical Document",
        "Application Note",
        "Optional Accessories",
        "Electrical Parameter",
        "Databrief",
        "Catalog",
        "Catalogue",
        "Software",
        "Dimensions",
        "Certification",
        "Firmware",
        "White Paper",
    )

    for item in known:
        if re.search(
            re.escape(
                item
            ),
            text,
            re.IGNORECASE,
        ):
            return item

    return ""


def best_title_from_context(
    context: str,
    fallback: str = "",
) -> str:
    """
    Extract the actual document/model title from a full Delta result card.

    CP2000 example -> "CP2000"
    VFD-EL-C example -> "VFD-EL-C Series User Manual"

    Dates, sizes, metadata labels, languages and lone type badges are ignored.
    """

    lines = [
        normalize_space(line)
        for line in str(context or "").splitlines()
        if normalize_space(line)
    ]

    fallback = normalize_space(fallback)

    if not lines:
        return fallback

    metadata_labels = {
        "category",
        "document type",
        "language",
        "issue date",
        "download",
        "preview",
        "file",
    }

    type_badges = {
        "catalog",
        "catalogue",
        "technical document",
        "operation manual",
        "user manual",
        "installation instructions",
        "installation instruction",
        "quick installation guide",
        "connection manual",
        "application note",
        "optional accessories",
        "electrical parameter",
        "databrief",
        "data brief",
        "software",
        "dimensions",
        "certification",
        "firmware",
        "white paper",
    }

    language_values = {
        "english",
        "multilingual",
        "traditional chinese",
        "simplified chinese",
        "japanese",
        "korean",
        "portuguese",
        "norwegian",
        "turkish",
        "german",
        "russian",
        "french",
        "spanish",
        "polish",
        "arabic",
        "vietnamese",
        "italian",
        "dutch",
    }

    def reject_line(line: str) -> bool:
        lower = line.casefold()

        if lower in metadata_labels:
            return True

        if lower in type_badges:
            return True

        if lower in language_values:
            return True

        if re.fullmatch(
            r"\\d{1,2}[/-]\\d{1,2}[/-]\\d{2,4}",
            line,
        ):
            return True

        if re.fullmatch(
            r"\\d{4}[/-]\\d{1,2}[/-]\\d{1,2}",
            line,
        ):
            return True

        if re.fullmatch(
            r"\\d+(?:\\.\\d+)?\\s*(?:B|KB|MB|GB|TB)",
            line,
            re.IGNORECASE,
        ):
            return True

        if re.fullmatch(
            r"File\\s*\\(\\s*\\d+(?:\\.\\d+)?\\s*(?:B|KB|MB|GB|TB)\\s*\\)",
            line,
            re.IGNORECASE,
        ):
            return True

        if lower.startswith("industrial automation") and "/" in line:
            return True

        return False

    candidates = [
        line
        for line in lines
        if len(line) >= 3 and not reject_line(line)
    ]

    if not candidates:
        return fallback

    # Explicit document title first.
    title_terms = (
        "manual",
        "user guide",
        "operation guide",
        "installation guide",
        "installation instructions",
        "quick start",
        "quick installation",
        "brochure",
        "catalogue",
        "catalog",
        "datasheet",
        "data sheet",
        "databrief",
        "data brief",
    )

    for line in candidates:
        lower = line.lower()

        if any(term in lower for term in title_terms):
            if lower not in type_badges:
                return line

    # Then Delta model-code-looking lines such as CP2000 / MH300 / VFD-EL-C.
    model_pattern = re.compile(
        r"(?<![A-Za-z0-9])"
        r"(?:"
        r"VFD[-_ /]?[A-Z0-9-]+|"
        r"ASDA[-_ /]?[A-Z0-9-]+|"
        r"AX[-_ /]?[A-Z0-9-]+|"
        r"[A-Z]{1,6}[-_]?\\d+[A-Z0-9-]*"
        r")"
        r"(?![A-Za-z0-9])",
        re.IGNORECASE,
    )

    for line in candidates:
        if model_pattern.search(line):
            return line

    concise = [
        line
        for line in candidates
        if len(line) <= 160
    ]

    if concise:
        return concise[0]

    return candidates[0]


# ============================================================
# JSON / NETWORK URL HARVESTING
# ============================================================

URL_KEYS = (
    "url",
    "href",
    "link",
    "downloadUrl",
    "download_url",
    "fileUrl",
    "file_url",
    "docUrl",
    "doc_url",
    "path",
)

TITLE_KEYS = (
    "title",
    "name",
    "fileName",
    "filename",
    "documentName",
    "document_name",
    "docName",
)

TYPE_KEYS = (
    "type",
    "dataType",
    "data_type",
    "documentType",
    "document_type",
    "category",
)


def dict_text(
    obj: dict,
    keys,
) -> str:
    lower_map = {
        str(
            key
        ).lower():
            value
        for key, value
        in obj.items()
    }

    for key in keys:
        value = (
            obj.get(
                key
            )
            if key
            in obj
            else lower_map.get(
                key.lower()
            )
        )

        if isinstance(
            value,
            (
                str,
                int,
                float,
            ),
        ):
            value = normalize_space(
                value
            )

            if value:
                return value

    return ""


def harvest_json(
    obj,
    store: DocumentStore,
    base_url: str,
    source: str,
    depth: int = 0,
) -> None:
    if depth > 18:
        return

    if isinstance(
        obj,
        dict,
    ):
        title = dict_text(
            obj,
            TITLE_KEYS,
        )

        type_text = dict_text(
            obj,
            TYPE_KEYS,
        )

        context = " | ".join(
            normalize_space(
                value
            )
            for value
            in obj.values()
            if isinstance(
                value,
                (
                    str,
                    int,
                    float,
                ),
            )
        )[:4000]

        for key, value in obj.items():
            if not isinstance(
                value,
                str,
            ):
                continue

            key_lower = str(
                key
            ).lower()

            candidate = clean_url(
                value,
                base_url,
            )

            if not candidate:
                continue

            if is_direct_delta_file(
                candidate
            ):
                store.add(
                    title=title,
                    url=candidate,
                    type_text=type_text,
                    context=context,
                    source=source,
                )

            elif (
                "downloadcentercounter"
                in candidate.lower()
                or
                (
                    "download"
                    in key_lower
                    and host_is_delta(
                        candidate
                    )
                )
            ):
                store.add(
                    title=title,
                    action_url=candidate,
                    type_text=type_text,
                    context=context,
                    source=source,
                )

        for value in obj.values():
            harvest_json(
                value,
                store,
                base_url,
                source,
                depth + 1,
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
                source,
                depth + 1,
            )


# ============================================================
# PRODUCT PAGE
# ============================================================

def collect_product_page_documents(
    context,
    product_name: str,
    product_url: str,
) -> tuple[
    DocumentStore,
    str,
]:
    store = DocumentStore(
        product_name
    )

    page = context.new_page()

    network_store = DocumentStore(
        product_name
    )

    def on_response(
        response,
    ):
        try:
            content_type = (
                response.headers.get(
                    "content-type",
                    "",
                )
                .lower()
            )

            response_url = (
                response.url
            )

            if (
                "json"
                not in content_type
            ):
                return

            lower_url = (
                response_url.lower()
            )

            if not any(
                word
                in lower_url
                for word
                in (
                    "download",
                    "resource",
                    "product",
                    "document",
                    "file",
                )
            ):
                return

            harvest_json(
                response.json(),
                network_store,
                response_url,
                "product-page-json",
            )

        except Exception:
            pass

    page.on(
        "response",
        on_response,
    )

    download_center_url = ""

    try:
        page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            2200
        )

        dismiss_cookies(
            page
        )

        slow_scroll(
            page
        )

        # -----------------------------------------------
        # Direct Quick Download / file links
        # -----------------------------------------------

        anchors = page.locator(
            "a[href]"
        )

        for index in range(
            anchors.count()
        ):
            link = anchors.nth(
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

                if not full_url:
                    continue

                try:
                    text = normalize_space(
                        link.inner_text(
                            timeout=500
                        )
                    )

                except Exception:
                    text = ""

                context_text = closest_context(
                    link
                )

                # Product's Download Center link.
                if (
                    "downloadcenter.deltaww.com"
                    in full_url.lower()
                    or
                    "/service-support/download-center"
                    in full_url.lower()
                ):
                    if not download_center_url:
                        download_center_url = (
                            full_url
                        )

                    continue

                if not is_direct_delta_file(
                    full_url
                ):
                    continue

                title = best_title_from_context(
                    context_text,
                    text
                    or unquote(
                        Path(
                            urlparse(
                                full_url
                            ).path
                        ).name
                    ),
                )

                store.add(
                    title=title,
                    url=full_url,
                    type_text=extract_type_from_context(
                        context_text
                    ),
                    context=context_text,
                    source="product-page",
                )

            except Exception:
                continue

        # Merge product-scoped JSON only after model/category filtering.
        for document in network_store.values():
            store.add(
                title=document.title,
                url=document.url,
                action_url=document.action_url,
                type_text=document.type_text,
                context=document.context,
                source=document.source,
            )

        # Fallback official Download Center URL if product page link is present
        # only as a dynamically handled control rather than a normal href.
        if not download_center_url:
            try:
                download_links = page.get_by_text(
                    "Download Center",
                    exact=True,
                )

                for index in range(
                    min(
                        download_links.count(),
                        10,
                    )
                ):
                    item = download_links.nth(
                        index
                    )

                    if not item.is_visible():
                        continue

                    href = item.get_attribute(
                        "href"
                    )

                    if href:
                        download_center_url = clean_url(
                            href,
                            page.url,
                        )

                        if download_center_url:
                            break

            except Exception:
                pass

    finally:
        page.close()

    return (
        store,
        download_center_url,
    )


# ============================================================
# DOWNLOAD CENTER SEARCH
# ============================================================

def find_keyword_input(
    page,
):
    selectors = [
        'input[placeholder*="keyword" i]',
        'input[name*="keyword" i]',
        'input[id*="keyword" i]',
        'input[aria-label*="keyword" i]',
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

                if item.is_visible():
                    return item

        except Exception:
            continue

    # Locate input following the "Keywords" label.
    xpath_selectors = [
        'xpath=//*[normalize-space(text())="Keywords"]/following::input[@type="text"][1]',
        'xpath=//*[contains(translate(normalize-space(text()), "KEYWORDS", "keywords"), "keywords")]/following::input[1]',
    ]

    for selector in xpath_selectors:
        try:
            item = page.locator(
                selector
            ).first

            if (
                item.count()
                and
                item.is_visible()
            ):
                return item

        except Exception:
            continue

    # Last resort: visible text input with a nearby "Keywords" context.
    inputs = page.locator(
        'input[type="text"]'
    )

    for index in range(
        min(
            inputs.count(),
            30,
        )
    ):
        item = inputs.nth(
            index
        )

        try:
            if not item.is_visible():
                continue

            context_text = normalize_space(
                item.evaluate(
                    """
                    el => {
                        let node = el;

                        for (
                            let i = 0;
                            i < 4 && node;
                            i++,
                            node = node.parentElement
                        ) {
                            const text =
                                (node.innerText || '')
                                .trim();

                            if (
                                text
                                &&
                                text.length < 1500
                            ) {
                                if (
                                    /keywords/i.test(
                                        text
                                    )
                                ) {
                                    return text;
                                }
                            }
                        }

                        return '';
                    }
                    """
                )
            )

            if re.search(
                r"keywords",
                context_text,
                re.IGNORECASE,
            ):
                return item

        except Exception:
            continue

    return None


def submit_keyword_search(
    page,
    input_locator,
    search_term: str,
) -> bool:
    try:
        input_locator.fill(
            search_term
        )

    except Exception:
        return False

    # Try nearest Submit / Search button first.
    try:
        parent = input_locator.locator(
            "xpath=ancestor::*[.//button or .//input[@type='submit']][1]"
        )

        controls = parent.locator(
            'button, input[type="submit"], input[type="button"]'
        )

        for index in range(
            min(
                controls.count(),
                12,
            )
        ):
            control = controls.nth(
                index
            )

            try:
                if not control.is_visible():
                    continue

                text = normalize_space(
                    (
                        control.inner_text(
                            timeout=400
                        )
                        if control.evaluate(
                            "el => el.tagName.toLowerCase()"
                        )
                        != "input"
                        else control.get_attribute(
                            "value"
                        )
                        or ""
                    )
                )

                if (
                    "submit"
                    in text.lower()
                    or
                    "search"
                    in text.lower()
                ):
                    control.click(
                        force=True,
                        timeout=3000,
                    )

                    page.wait_for_timeout(
                        SEARCH_WAIT_MS
                    )

                    return True

            except Exception:
                continue

    except Exception:
        pass

    # Enter often submits Delta's keyword search.
    try:
        input_locator.press(
            "Enter"
        )

        page.wait_for_timeout(
            SEARCH_WAIT_MS
        )

        return True

    except Exception:
        pass

    # Global Submit/Search fallback.
    selectors = [
        'button:has-text("Submit")',
        'button:has-text("Search")',
        'input[type="submit"][value*="Submit" i]',
        'input[type="submit"][value*="Search" i]',
    ]

    for selector in selectors:
        try:
            controls = page.locator(
                selector
            )

            for index in range(
                min(
                    controls.count(),
                    10,
                )
            ):
                control = controls.nth(
                    index
                )

                if not control.is_visible():
                    continue

                control.click(
                    force=True,
                    timeout=3000,
                )

                page.wait_for_timeout(
                    SEARCH_WAIT_MS
                )

                return True

        except Exception:
            continue

    return False


def collect_download_center_documents(
    context,
    product_name: str,
    download_center_url: str,
) -> tuple[
    DocumentStore,
    object | None,
]:
    store = DocumentStore(
        product_name
    )

    network_store = DocumentStore(
        product_name
    )

    page = context.new_page()

    def on_response(
        response,
    ):
        try:
            response_url = (
                response.url
            )

            content_type = (
                response.headers.get(
                    "content-type",
                    "",
                )
                .lower()
            )

            lower_url = (
                response_url.lower()
            )

            if (
                "json"
                in content_type
                and
                any(
                    word
                    in lower_url
                    for word
                    in (
                        "download",
                        "search",
                        "document",
                        "file",
                    )
                )
            ):
                harvest_json(
                    response.json(),
                    network_store,
                    response_url,
                    "download-center-json",
                )

        except Exception:
            pass

    page.on(
        "response",
        on_response,
    )

    try:
        page.goto(
            download_center_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1800
        )

        dismiss_cookies(
            page
        )

        search_term = primary_search_term(
            product_name
        )

        print(
            f"  Delta Download Center keyword: "
            f"{search_term}"
        )

        keyword_input = find_keyword_input(
            page
        )

        if keyword_input is None:
            print(
                "  WARNING: Delta keyword input "
                "was not found."
            )

        else:
            if not submit_keyword_search(
                page,
                keyword_input,
                search_term,
            ):
                print(
                    "  WARNING: Delta keyword search "
                    "could not be submitted."
                )

        slow_scroll(
            page,
            10,
        )

        # -----------------------------------------------
        # Scan direct file/action anchors
        # -----------------------------------------------

        anchors = page.locator(
            "a[href]"
        )

        for index in range(
            min(
                anchors.count(),
                3000,
            )
        ):
            link = anchors.nth(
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

                if not full_url:
                    continue

                lower_url = (
                    full_url.lower()
                )

                direct = is_direct_delta_file(
                    full_url
                )

                action = (
                    "downloadcentercounter"
                    in lower_url
                    or
                    "/download-counter"
                    in lower_url
                )

                if not (
                    direct
                    or action
                ):
                    continue

                context_text = closest_context(
                    link
                )

                if not context_text:
                    continue

                if not text_matches_product(
                    product_name,
                    context_text
                    + " "
                    + unquote(
                        urlparse(
                            full_url
                        ).path
                    ),
                ):
                    continue

                if not language_allowed(
                    context_text
                ):
                    continue

                try:
                    link_text = normalize_space(
                        link.inner_text(
                            timeout=500
                        )
                    )

                except Exception:
                    link_text = ""

                title = best_title_from_context(
                    context_text,
                    link_text
                    or unquote(
                        Path(
                            urlparse(
                                full_url
                            ).path
                        ).name
                    ),
                )

                type_text = extract_type_from_context(
                    context_text
                )

                if direct:
                    store.add(
                        title=title,
                        url=full_url,
                        type_text=type_text,
                        context=context_text,
                        source="download-center",
                    )

                else:
                    store.add(
                        title=title,
                        action_url=full_url,
                        type_text=type_text,
                        context=context_text,
                        source="download-center-action",
                    )

            except Exception:
                continue

        # -----------------------------------------------
        # Find visible result rows/cards even if the Download
        # control has no normal href.
        # -----------------------------------------------

        possible_controls = page.locator(
            'button:has-text("Download"), '
            'a:has-text("Download"), '
            '[title*="download" i], '
            '[aria-label*="download" i], '
            '[class*="download" i]'
        )

        for index in range(
            min(
                possible_controls.count(),
                MAX_RESULT_ROWS,
            )
        ):
            control = possible_controls.nth(
                index
            )

            try:
                if not control.is_visible():
                    continue

            except Exception:
                continue

            context_text = closest_context(
                control
            )

            if not context_text:
                continue

            if not text_matches_product(
                product_name,
                context_text,
            ):
                continue

            if not language_allowed(
                context_text
            ):
                continue

            title = best_title_from_context(
                context_text,
                "",
            )

            type_text = extract_type_from_context(
                context_text
            )

            category = classify_document(
                title=title,
                type_text=type_text,
                context=context_text,
            )

            if not category:
                continue

            # Add title-only identity.  If network/anchors already found the
            # direct URL, DocumentStore dedupe logic will preserve that entry.
            store.add(
                title=title,
                type_text=type_text,
                context=context_text,
                source="download-center-visible-row",
            )

        # Merge matching network data.
        for document in network_store.values():
            store.add(
                title=document.title,
                url=document.url,
                action_url=document.action_url,
                type_text=document.type_text,
                context=document.context,
                source=document.source,
            )

        return (
            store,
            page,
        )

    except Exception:
        try:
            page.close()
        except Exception:
            pass

        raise


# ============================================================
# DOWNLOAD CENTER ROW CLICK
# ============================================================

def find_result_container_by_title(
    page,
    title: str,
):
    """
    Locate the complete Delta result card for a discovered document title.
    """

    title = normalize_space(title)

    if not title:
        return None

    locators = []

    try:
        locators.append(
            page.get_by_text(
                title,
                exact=True,
            )
        )

    except Exception:
        pass

    short_title = title[:100] if len(title) > 100 else title

    try:
        locators.append(
            page.get_by_text(
                re.compile(
                    re.escape(short_title),
                    re.IGNORECASE,
                )
            )
        )

    except Exception:
        pass

    for matches in locators:
        try:
            count = min(matches.count(), 30)

        except Exception:
            continue

        for index in range(count):
            item = matches.nth(index)

            try:
                if not item.is_visible():
                    continue

            except Exception:
                continue

            container = full_result_card_from_element(item)

            if container is None:
                continue

            try:
                card_text = normalize_space(
                    container.inner_text(
                        timeout=800
                    )
                )

            except Exception:
                card_text = ""

            if not card_text:
                continue

            # Exact title/model must still be present in this card.
            if (
                normalized(short_title)
                and normalized(short_title)
                not in normalized(card_text)
            ):
                continue

            return container

    return None


def click_download_from_result_row(
    page,
    context,
    document: DeltaDocument,
) -> tuple[
    str,
    bytes | None,
    str | None,
]:
    """
    Returns:
        ("url", None, URL)
        ("bytes", body, suggested_filename)
        ("action_url", None, URL)
        ("failed", None, None)
    """

    container = find_result_container_by_title(
        page,
        document.title,
    )

    if container is None:
        return (
            "failed",
            None,
            None,
        )

    selectors = [
        'a[href*="downloadCenterCounter" i]',
        'a[href*="filecenter.deltaww.com" i]',
        'a[href$=".pdf" i]',
        'a:has-text("Download")',
        'button:has-text("Download")',
        '[title*="download" i]',
        '[aria-label*="download" i]',
        '[class*="download" i]',
    ]

    for selector in selectors:
        try:
            controls = container.locator(
                selector
            )

        except Exception:
            continue

        for index in range(
            min(
                controls.count(),
                10,
            )
        ):
            control = controls.nth(
                index
            )

            try:
                if not control.is_visible():
                    continue

            except Exception:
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

                if is_direct_delta_file(
                    full_url
                ):
                    return (
                        "url",
                        None,
                        full_url,
                    )

                if (
                    "downloadcentercounter"
                    in full_url.lower()
                ):
                    return (
                        "action_url",
                        None,
                        full_url,
                    )

            before_pages = set(
                context.pages
            )

            before_url = page.url

            try:
                with page.expect_download(
                    timeout=7000,
                ) as download_info:
                    control.click(
                        force=True,
                        timeout=5000,
                    )

                download = download_info.value

                try:
                    failure = download.failure()

                except Exception:
                    failure = None

                if not failure:
                    temporary = download.path()

                    if temporary:
                        body = Path(
                            temporary
                        ).read_bytes()

                        if body:
                            return (
                                "bytes",
                                body,
                                download.suggested_filename,
                            )

            except PlaywrightTimeoutError:
                pass

            except Exception:
                pass

            page.wait_for_timeout(
                1200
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
                        timeout=8000,
                    )

                except Exception:
                    pass

                opened_url = (
                    opened.url
                )

                try:
                    opened.close()

                except Exception:
                    pass

                if is_direct_delta_file(
                    opened_url
                ):
                    return (
                        "url",
                        None,
                        opened_url,
                    )

                if (
                    "downloadcentercounter"
                    in opened_url.lower()
                ):
                    return (
                        "action_url",
                        None,
                        opened_url,
                    )

            if (
                page.url
                != before_url
            ):
                current = (
                    page.url
                )

                if is_direct_delta_file(
                    current
                ):
                    return (
                        "url",
                        None,
                        current,
                    )

                if (
                    "downloadcentercounter"
                    in current.lower()
                ):
                    return (
                        "action_url",
                        None,
                        current,
                    )

                try:
                    page.go_back(
                        wait_until="domcontentloaded",
                        timeout=PAGE_TIMEOUT_MS,
                    )

                    page.wait_for_timeout(
                        1000
                    )

                except Exception:
                    pass

    return (
        "failed",
        None,
        None,
    )


# ============================================================
# DELTA EULA / COUNTER PAGE
# ============================================================

def download_from_action_page(
    context,
    action_url: str,
) -> tuple[
    str,
    bytes | None,
    str | None,
]:
    """
    Delta downloadCenterCounter pages may show an end-user license checkbox
    before a document can be downloaded.
    """

    page = context.new_page()

    try:
        page.goto(
            action_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1200
        )

        # Direct redirect to a file.
        if is_direct_delta_file(
            page.url
        ):
            return (
                "url",
                None,
                page.url,
            )

        # Check visible agreement checkbox.
        try:
            checkboxes = page.locator(
                'input[type="checkbox"]'
            )

            for index in range(
                min(
                    checkboxes.count(),
                    10,
                )
            ):
                checkbox = checkboxes.nth(
                    index
                )

                if not checkbox.is_visible():
                    continue

                try:
                    if not checkbox.is_checked():
                        checkbox.check(
                            force=True,
                        )

                except Exception:
                    checkbox.click(
                        force=True,
                    )

                break

        except Exception:
            pass

        # Sometimes a direct file link exists after the checkbox.
        try:
            anchors = page.locator(
                "a[href]"
            )

            for index in range(
                anchors.count()
            ):
                href = anchors.nth(
                    index
                ).get_attribute(
                    "href"
                )

                full_url = clean_url(
                    href,
                    page.url,
                )

                if is_direct_delta_file(
                    full_url
                ):
                    return (
                        "url",
                        None,
                        full_url,
                    )

        except Exception:
            pass

        selectors = [
            'button:has-text("Download")',
            'input[type="button"][value*="Download" i]',
            'input[type="submit"][value*="Download" i]',
            'a:has-text("Download")',
        ]

        for selector in selectors:
            try:
                controls = page.locator(
                    selector
                )

            except Exception:
                continue

            for index in range(
                min(
                    controls.count(),
                    10,
                )
            ):
                control = controls.nth(
                    index
                )

                try:
                    if not control.is_visible():
                        continue

                except Exception:
                    continue

                before_pages = set(
                    context.pages
                )

                before_url = (
                    page.url
                )

                try:
                    with page.expect_download(
                        timeout=10000,
                    ) as info:
                        control.click(
                            force=True,
                            timeout=5000,
                        )

                    download = info.value

                    temporary = download.path()

                    if temporary:
                        body = Path(
                            temporary
                        ).read_bytes()

                        if body:
                            return (
                                "bytes",
                                body,
                                download.suggested_filename,
                            )

                except PlaywrightTimeoutError:
                    pass

                except Exception:
                    pass

                page.wait_for_timeout(
                    1500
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
                            timeout=8000,
                        )

                    except Exception:
                        pass

                    opened_url = (
                        opened.url
                    )

                    try:
                        opened.close()

                    except Exception:
                        pass

                    if is_direct_delta_file(
                        opened_url
                    ):
                        return (
                            "url",
                            None,
                            opened_url,
                        )

                if (
                    page.url
                    != before_url
                    and
                    is_direct_delta_file(
                        page.url
                    )
                ):
                    return (
                        "url",
                        None,
                        page.url,
                    )

        return (
            "failed",
            None,
            None,
        )

    finally:
        try:
            page.close()

        except Exception:
            pass


# ============================================================
# DEBUG OUTPUT
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    documents: list[DeltaDocument],
    download_center_url: str,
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
        f"DOWNLOAD CENTER: {download_center_url}",
        f"SEARCH TERM: {primary_search_term(product_name)}",
        f"TARGET DOCUMENTS DISCOVERED: {len(documents)}",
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
                f"TYPE: {document.type_text}",
                f"DIRECT URL: {document.url}",
                f"ACTION URL: {document.action_url}",
                f"SOURCE: {document.source}",
                f"CONTEXT: {document.context[:1500]}",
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

    download_page = None

    try:
        print(
            f"  Product model terms: "
            f"{product_model_terms(product_name)}"
        )

        product_store, download_center_url = (
            collect_product_page_documents(
                context,
                product_name,
                product_url,
            )
        )

        if download_center_url:
            print(
                "  Product Download Center found."
            )

            try:
                (
                    center_store,
                    download_page,
                ) = collect_download_center_documents(
                    context,
                    product_name,
                    download_center_url,
                )

                for doc in center_store.values():
                    product_store.add(
                        title=doc.title,
                        url=doc.url,
                        action_url=doc.action_url,
                        type_text=doc.type_text,
                        context=doc.context,
                        source=doc.source,
                    )

            except Exception as error:
                log_error(
                    f"{product_name} | "
                    f"Download Center | "
                    f"{error}"
                )

                print(
                    "  WARNING: Download Center "
                    "search failed."
                )

        else:
            print(
                "  WARNING: Product Download Center "
                "link was not found."
            )

        documents = product_store.values()

        write_debug_report(
            product_name,
            product_url,
            documents,
            download_center_url,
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
            "DELTA DOCUMENTS DISCOVERED"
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
                f"DOWNLOADING "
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

                    if filename:
                        existing = (
                            folders[
                                category
                            ]
                            / filename
                        )

                        if existing.exists():
                            stats[
                                category
                            ][
                                "available"
                            ] += 1

                            print(
                                f"    EXISTS: "
                                f"{filename}"
                            )

                            continue

                direct_url = (
                    document.url
                )

                action_url = (
                    document.action_url
                )

                body = None
                suggested = None

                # ---------------------------------------
                # Resolve title-only Download Center row.
                # ---------------------------------------

                if (
                    not direct_url
                    and
                    not action_url
                    and
                    download_page
                    is not None
                ):
                    (
                        status,
                        body,
                        value,
                    ) = click_download_from_result_row(
                        download_page,
                        context,
                        document,
                    )

                    if status == "url":
                        direct_url = (
                            str(
                                value
                                or ""
                            )
                        )

                    elif status == "action_url":
                        action_url = (
                            str(
                                value
                                or ""
                            )
                        )

                    elif status == "bytes":
                        suggested = (
                            str(
                                value
                                or ""
                            )
                        )

                # ---------------------------------------
                # Resolve EULA/action page.
                # ---------------------------------------

                if (
                    body is None
                    and
                    action_url
                ):
                    (
                        status,
                        action_body,
                        value,
                    ) = download_from_action_page(
                        context,
                        action_url,
                    )

                    if (
                        status == "bytes"
                        and action_body
                    ):
                        body = (
                            action_body
                        )

                        suggested = (
                            str(
                                value
                                or ""
                            )
                        )

                    elif status == "url":
                        direct_url = (
                            str(
                                value
                                or ""
                            )
                        )

                # ---------------------------------------
                # Save browser-downloaded bytes.
                # ---------------------------------------

                if body:
                    (
                        filename,
                        saved_new,
                        file_hash,
                    ) = save_bytes(
                        body=body,
                        category=category,
                        folders=folders,
                        manifest=manifest,
                        suggested_filename=(
                            suggested
                            or ""
                        ),
                    )

                    manifest[
                        "documents"
                    ][
                        identity
                    ] = {
                        "title":
                            document.title,

                        "category":
                            category,

                        "filename":
                            filename,

                        "source_url":
                            action_url,

                        "source":
                            document.source,

                        "sha256":
                            file_hash,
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

                    print(
                        f"    "
                        f"{'SAVED' if saved_new else 'EXACT DUPLICATE'}: "
                        f"{filename}"
                    )

                    continue

                # ---------------------------------------
                # Direct file download.
                # ---------------------------------------

                if direct_url:
                    (
                        status,
                        value,
                        suggested_filename,
                    ) = download_direct(
                        session,
                        context,
                        direct_url,
                    )

                    if (
                        status
                        == "downloaded"
                        and
                        isinstance(
                            value,
                            bytes,
                        )
                    ):
                        (
                            filename,
                            saved_new,
                            file_hash,
                        ) = save_bytes(
                            body=value,
                            category=category,
                            folders=folders,
                            manifest=manifest,
                            suggested_filename=(
                                suggested_filename
                                or ""
                            ),
                        )

                        manifest[
                            "documents"
                        ][
                            identity
                        ] = {
                            "title":
                                document.title,

                            "category":
                                category,

                            "filename":
                                filename,

                            "source_url":
                                direct_url,

                            "source":
                                document.source,

                            "sha256":
                                file_hash,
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

                        print(
                            f"    "
                            f"{'SAVED' if saved_new else 'EXACT DUPLICATE'}: "
                            f"{filename}"
                        )

                        continue

                    log_error(
                        f"{product_name} | "
                        f"{category} | "
                        f"{document.title} | "
                        f"{value}"
                    )

                stats[
                    category
                ][
                    "failed"
                ] += 1

                print(
                    "    DOWNLOAD FAILED"
                )

        total_found = sum(
            value[
                "found"
            ]
            for value
            in stats.values()
        )

        total_available = sum(
            value[
                "available"
            ]
            for value
            in stats.values()
        )

        remarks = []

        if total_found == 0:
            remarks.append(
                "No target Delta Datasheet/Manual/"
                "Brochure/Catalogue was discovered "
                "for this exact product."
            )

        for category, values in (
            stats.items()
        ):
            if values[
                "failed"
            ]:
                remarks.append(
                    f"{category}: "
                    f"{values['failed']} "
                    f"download(s) failed"
                )

            if (
                values[
                    "found"
                ]
                !=
                values[
                    "available"
                ]
            ):
                remarks.append(
                    f"{category}: "
                    f"{values['found']} discovered, "
                    f"{values['available']} "
                    f"saved/existing"
                )

        status = (
            "Complete"
            if (
                total_found > 0
                and
                total_found
                == total_available
                and
                not remarks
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
        ] = (
            total_available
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
        if (
            download_page
            is not None
        ):
            try:
                download_page.close()

            except Exception:
                pass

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
        "=" * 72
    )

    print(
        "DELTA PRODUCT DOCUMENT SCRAPER"
    )

    print(
        "=" * 72
    )

    print(
        f"Delta products selected: "
        f"{len(target)}"
    )

    print(
        f"TEST_LIMIT: "
        f"{TEST_LIMIT}"
    )

    print(
        f"HEADLESS: "
        f"{HEADLESS}"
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
            total_products = (
                len(
                    target
                )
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
                    not host_is_delta(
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
                            "Missing or invalid "
                            "official Delta product URL.",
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
