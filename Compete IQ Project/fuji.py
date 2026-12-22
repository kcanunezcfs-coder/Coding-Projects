#!/usr/bin/env python3
"""
FUJI ELECTRIC FULL AUTO PRODUCT DOCUMENT SCRAPER
======================================

Accuracy-first scraper for the Fuji Electric rows in "Asset Product List.xlsx".

It processes only:
    Competitor == "Fuji Electric"

The exact Fuji Electric PRODUCT PAGE from the workbook is the source of truth.

Fuji product pages link to product-scoped records in Fuji's official document
library:
    https://felib.fujielectric.co.jp/

The scraper follows only those product-scoped links. It DOES NOT search the
entire Fuji document library.

Target categories:
    Datasheet
    Manual
    Brochure
    Catalogue

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Fuji Electric\\
    [Product Name]\\
        Datasheet\\
        Manual\\
        Brochure\\
        Catalogue\\

File naming:
    Datasheet 1.pdf
    Manual 1.pdf
    Brochure 1.pdf
    Catalogue 1.pdf

Important Fuji behavior:
- Many catalogs are public ("Login Unnecessary").
- Some manuals in Fuji's global felib library are marked "Login Necessary".
- This scraper DOES NOT bypass Fuji membership/login restrictions.
- Restricted documents are recorded in the results/debug report as Restricted.
- Public documents are downloaded normally.

Install:
    python -m pip install pandas openpyxl playwright requests urllib3
    python -m playwright install chromium

Run:
    python fuji_electric_scraper.py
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

TARGET_COMPETITOR = "Fuji Electric"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)

COMPETITOR_FOLDER = "Fuji Electric"

RESULTS_FILE = BASE_DIR / "fuji_auto_results.xlsx"
ERROR_LOG = BASE_DIR / "fuji_auto_errors.log"
DEBUG_FOLDER = BASE_DIR / "fuji_auto_debug"

# Start with the first five Fuji products.
# After checking the output, change to:
# TEST_LIMIT = None
TEST_LIMIT = None

# Test one exact product only if needed:
# ONLY_PRODUCT = "FRENIC-Mega (G2)"
ONLY_PRODUCT = None

# Keep visible during testing.
HEADLESS = True

# Keep False while validating.
SKIP_COMPLETED_PRODUCTS = False

# English documents only.
ENGLISH_ONLY = True

PAGE_TIMEOUT_MS = 90000
PAGE_WAIT_MS = 1700
PRODUCT_DELAY_SECONDS = 2
DOWNLOAD_DELAY_SECONDS = 0.25

MAX_SEARCH_PAGES = 20
RESULTS_PER_PAGE = 100
MAX_FILE_MB = 200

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

FUJI_HOSTS = (
    "fujielectric.com",
    "fujielectric.co.jp",
)

# Fuji felib category IDs observed on the current site.
PATH_CATEGORY_MAP = {
    "/M10006/M20016/": "Catalogue",
    "/M10007/M20021/": "Manual",   # Instruction Manual
    "/M10007/M20024/": "Manual",   # Users Manual
}


# ============================================================
# HELPERS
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


def is_fuji_url(url: str) -> bool:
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
        in FUJI_HOSTS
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
            parsed.path.rstrip("/"),
            "",
            urlencode(
                sorted(
                    params
                )
            ),
            "",
        )
    )


def query_has_product_scope(
    url: str,
) -> bool:
    parsed = urlparse(
        url
    )

    parameters = dict(
        parse_qsl(
            parsed.query,
            keep_blank_values=True,
        )
    )

    return any(
        key.lower().startswith(
            (
                "product1",
                "product2",
                "product3",
            )
        )
        for key in parameters
    )


def looks_like_file_url(
    url: str,
) -> bool:
    if not url:
        return False

    parsed = urlparse(
        url
    )

    extension = Path(
        unquote(
            parsed.path
        )
    ).suffix.lower()

    return (
        is_fuji_url(
            url
        )
        and extension
        in FILE_EXTENSIONS
    )


def update_search_page(
    url: str,
    page_number: int,
) -> str:
    parsed = urlparse(
        url
    )

    params = dict(
        parse_qsl(
            parsed.query,
            keep_blank_values=True,
        )
    )

    params[
        "page"
    ] = str(
        page_number
    )

    params[
        "count"
    ] = str(
        RESULTS_PER_PAGE
    )

    return urlunparse(
        (
            parsed.scheme,
            parsed.netloc,
            parsed.path,
            "",
            urlencode(
                params,
                doseq=True,
            ),
            "",
        )
    )


# ============================================================
# DOCUMENT CLASSIFICATION
# ============================================================

def category_from_source_text(
    text: str,
    url: str = "",
) -> str | None:
    lower = normalize_space(
        text
    ).lower()

    path = (
        urlparse(
            url
        ).path
    )

    for marker, category in (
        PATH_CATEGORY_MAP.items()
    ):
        if marker.lower() in path.lower():
            return category

    if re.search(
        r"\b("
        r"catalog|"
        r"catalogue"
        r")\b",
        lower,
    ):
        return "Catalogue"

    if re.search(
        r"\b("
        r"instruction manual|"
        r"users manual|"
        r"user'?s manual|"
        r"user manual|"
        r"manual"
        r")\b",
        lower,
    ):
        return "Manual"

    if re.search(
        r"\b("
        r"datasheet|"
        r"data sheet"
        r")\b",
        lower,
    ):
        return "Datasheet"

    if re.search(
        r"\b("
        r"brochure|"
        r"leaflet|"
        r"flyer"
        r")\b",
        lower,
    ):
        return "Brochure"

    return None


def classify_detail(
    title: str,
    body_text: str,
    detail_url: str,
    source_hint: str | None,
) -> str | None:
    path = (
        urlparse(
            detail_url
        ).path
    )

    for marker, category in (
        PATH_CATEGORY_MAP.items()
    ):
        if marker.lower() in path.lower():
            return category

    title_lower = normalize_space(
        title
    ).lower()

    if re.search(
        r"\b("
        r"datasheet|"
        r"data sheet"
        r")\b",
        title_lower,
    ):
        return "Datasheet"

    if re.search(
        r"\b("
        r"brochure|"
        r"leaflet|"
        r"flyer"
        r")\b",
        title_lower,
    ):
        return "Brochure"

    if re.search(
        r"\b("
        r"catalog|"
        r"catalogue"
        r")\b",
        title_lower,
    ):
        return "Catalogue"

    if re.search(
        r"\b("
        r"manual|"
        r"user'?s manual|"
        r"instruction manual|"
        r"guide"
        r")\b",
        title_lower,
    ):
        return "Manual"

    body_lower = (
        body_text.lower()
    )

    if (
        "document category"
        in body_lower
    ):
        if re.search(
            r"\bcatalog(?:ue)?\b",
            body_lower,
        ):
            return "Catalogue"

        if re.search(
            r"\bmanual\b",
            body_lower,
        ):
            return "Manual"

        if re.search(
            r"\bdatasheet\b",
            body_lower,
        ):
            return "Datasheet"

    return source_hint


# ============================================================
# FUJI PRODUCT MATCHING
# ============================================================

def product_core(
    product_name: str,
) -> str:
    """
    Conservative normalized product key.

    Examples:
        FRENIC-Mega (G2)  -> frenicmegag2
        FRENIC-Ace (E3)   -> frenicacee3
        FRENIC4000 Series -> frenic4000
        ALPHA7S           -> alpha7s
    """

    value = str(
        product_name
    )

    value = re.sub(
        r"\bSeries\b",
        "",
        value,
        flags=re.IGNORECASE,
    )

    return normalized(
        value
    )


def detail_matches_product(
    product_name: str,
    title: str,
    body_text: str,
) -> bool:
    """
    Product-scoped felib searches are already authoritative.

    This check is mainly for direct detail links and as protection against
    accidentally following a generic Fuji footer link.
    """

    expected = product_core(
        product_name
    )

    searchable = normalized(
        f"{title} {body_text}"
    )

    if not expected:
        return True

    if expected in searchable:
        return True

    # Conservative aliases for Fuji naming conventions.
    aliases = []

    lower = product_name.lower()

    replacements = {
        "frenic-mega": "frenicmega",
        "frenic-ace": "frenicace",
        "frenic-mini": "frenicmini",
        "frenic-lift": "freniclift",
        "frenic-hvac": "frenichvac",
        "frenic-aqua": "frenicaqua",
        "frenic-eco": "freniceco",
        "frenic-vp": "frenicvp",
        "frenic-ehvac": "frenicehvac",
        "frenic-erhr": "frenicerhr",
        "frenic-erhc": "frenicerhc",
        "fvr-micro": "fvrmicro",
    }

    for key, alias in (
        replacements.items()
    ):
        if key in lower:
            aliases.append(
                alias
            )

    # If a generation code is present, require it when possible.
    generation = re.search(
        r"\(([A-Za-z0-9]+)\)",
        product_name,
    )

    generation_value = (
        normalized(
            generation.group(1)
        )
        if generation
        else ""
    )

    for alias in aliases:
        if alias not in searchable:
            continue

        if (
            generation_value
            and generation_value
            not in searchable
        ):
            continue

        return True

    # Plant inverter and servo names are already distinctive.
    simple = re.sub(
        r"[^A-Za-z0-9]",
        "",
        re.sub(
            r"\bSeries\b",
            "",
            product_name,
            flags=re.IGNORECASE,
        ),
    ).lower()

    if (
        simple
        and simple
        in searchable
    ):
        return True

    return False


# ============================================================
# DATA MODELS
# ============================================================

@dataclass
class FujiSource:
    url: str
    category_hint: str | None
    label: str
    product_scoped: bool


@dataclass
class FujiDetail:
    url: str
    category_hint: str | None
    source_url: str


@dataclass
class FujiDocument:
    detail_url: str
    title: str
    category: str
    document_no: str
    public: bool
    language_ok: bool
    source_url: str

    @property
    def identity(self) -> str:
        return hashlib.sha1(
            canonical_url(
                self.detail_url
            ).encode(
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
        / "_fuji_manifest.json"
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
        pool_connections=10,
        pool_maxsize=10,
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

            "Accept-Language":
                "en-US,en;q=0.9",
        }
    )

    return session


def copy_context_cookies(
    context,
    session: requests.Session,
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
                        "/",
                    )
                    or "/"
                ),
            )

        except Exception:
            pass


# ============================================================
# PRODUCT PAGE SOURCE DISCOVERY
# ============================================================

def discover_product_sources(
    page,
    product_name: str,
    product_url: str,
) -> list[FujiSource]:
    print(
        "  Reading Fuji product-page document links..."
    )

    page.goto(
        product_url,
        wait_until="domcontentloaded",
        timeout=PAGE_TIMEOUT_MS,
    )

    page.wait_for_timeout(
        PAGE_WAIT_MS
    )

    sources: dict[
        str,
        FujiSource
    ] = {}

    anchors = page.locator(
        'a[href*="felib.fujielectric.co.jp"]'
    )

    for index in range(
        anchors.count()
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

            if not full_url:
                continue

            try:
                label = normalize_space(
                    anchor.inner_text(
                        timeout=500
                    )
                )

            except Exception:
                label = ""

            parsed = urlparse(
                full_url
            )

            path_lower = (
                parsed.path.lower()
            )

            is_detail = (
                "/document_detail/"
                in path_lower
            )

            is_search = (
                "/document_search"
                in path_lower
            )

            scoped = (
                query_has_product_scope(
                    full_url
                )
            )

            category_hint = (
                category_from_source_text(
                    label,
                    full_url,
                )
            )

            # Product-specific search links are authoritative.
            if (
                is_search
                and scoped
                and category_hint
            ):
                key = canonical_url(
                    full_url
                )

                sources[
                    key
                ] = FujiSource(
                    url=full_url,
                    category_hint=category_hint,
                    label=label,
                    product_scoped=True,
                )

                continue

            # Direct detail links can also be product-specific.
            # We verify exact product identity after opening the detail page.
            if (
                is_detail
                and category_hint
            ):
                key = canonical_url(
                    full_url
                )

                sources[
                    key
                ] = FujiSource(
                    url=full_url,
                    category_hint=category_hint,
                    label=label,
                    product_scoped=False,
                )

                continue

        except Exception:
            continue

    print(
        f"  Product-scoped/detail Fuji sources: "
        f"{len(sources)}"
    )

    return list(
        sources.values()
    )



def discover_direct_product_files(
    page,
    product_name: str,
    product_url: str,
) -> list[tuple[str, str, str]]:
    """
    Collect direct official Fuji files exposed on the exact product page.

    Returns:
        (url, title/context, category)

    This is intentionally strict and does NOT follow generic Fuji footer
    Datasheet/Manual links unless the URL itself is already a downloadable
    file.
    """

    output = {}

    try:
        page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            PAGE_WAIT_MS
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
                    not looks_like_file_url(
                        full_url
                    )
                ):
                    continue

                try:
                    label = normalize_space(
                        anchor.inner_text(
                            timeout=300
                        )
                    )
                except Exception:
                    label = ""

                try:
                    context_text = normalize_space(
                        anchor.evaluate(
                            """
                            el => {
                                let n = el;
                                for (
                                    let i = 0;
                                    i < 5 && n;
                                    i++, n = n.parentElement
                                ) {
                                    const t =
                                        (n.innerText || '')
                                        .replace(/\\s+/g, ' ')
                                        .trim();

                                    if (
                                        t
                                        &&
                                        t.length <= 1500
                                    ) {
                                        return t;
                                    }
                                }
                                return '';
                            }
                            """
                        )
                    )
                except Exception:
                    context_text = ""

                category = category_from_source_text(
                    f"{label} {context_text}",
                    full_url,
                )

                if category not in CATEGORIES:
                    continue

                if not detail_matches_product(
                    product_name,
                    f"{label} {context_text}",
                    unquote(
                        full_url
                    ),
                ):
                    continue

                output[
                    canonical_url(
                        full_url
                    )
                ] = (
                    full_url,
                    (
                        label
                        or
                        context_text
                        or
                        Path(
                            urlparse(
                                full_url
                            ).path
                        ).name
                    ),
                    category,
                )

            except Exception:
                continue

    except Exception:
        pass

    return list(
        output.values()
    )


# ============================================================
# SEARCH RESULT ENUMERATION
# ============================================================

def enumerate_detail_links(
    page,
    source: FujiSource,
) -> list[FujiDetail]:
    path_lower = (
        urlparse(
            source.url
        ).path.lower()
    )

    if (
        "/document_detail/"
        in path_lower
    ):
        return [
            FujiDetail(
                url=source.url,
                category_hint=(
                    source.category_hint
                ),
                source_url=source.url,
            )
        ]

    if (
        "/document_search"
        not in path_lower
    ):
        return []

    details: dict[
        str,
        FujiDetail
    ] = {}

    empty_rounds = 0

    for page_number in range(
        1,
        MAX_SEARCH_PAGES + 1,
    ):
        page_url = update_search_page(
            source.url,
            page_number,
        )

        try:
            page.goto(
                page_url,
                wait_until="domcontentloaded",
                timeout=PAGE_TIMEOUT_MS,
            )

            page.wait_for_timeout(
                1200
            )

        except Exception as error:
            log_error(
                f"Search page failed | "
                f"{page_url} | {error}"
            )
            break

        links = page.locator(
            'a[href*="/document_detail/"]'
        )

        new_count = 0

        for index in range(
            links.count()
        ):
            try:
                href = links.nth(
                    index
                ).get_attribute(
                    "href"
                )

                detail_url = clean_url(
                    href,
                    page.url,
                )

                if not detail_url:
                    continue

                key = canonical_url(
                    detail_url
                )

                if key in details:
                    continue

                details[
                    key
                ] = FujiDetail(
                    url=detail_url,
                    category_hint=(
                        source.category_hint
                    ),
                    source_url=source.url,
                )

                new_count += 1

            except Exception:
                continue

        if new_count == 0:
            empty_rounds += 1

        else:
            empty_rounds = 0

        if (
            empty_rounds >= 1
            and page_number > 1
        ):
            break

        # If fewer than the requested page size appeared, there should
        # not be another page.
        if (
            links.count()
            < RESULTS_PER_PAGE
        ):
            break

    return list(
        details.values()
    )


# ============================================================
# DETAIL PAGE PARSING
# ============================================================

def parse_document_no(
    body_text: str,
) -> str:
    patterns = [
        r"Document\s*No\.\s*([^\n]+)",
        r"Document\s*No\s*([^\n]+)",
    ]

    for pattern in patterns:
        match = re.search(
            pattern,
            body_text,
            re.IGNORECASE,
        )

        if match:
            return normalize_space(
                match.group(1)
            )[:160]

    return ""


def detail_is_public(
    body_text: str,
) -> bool:
    lower = body_text.lower()

    if (
        "login unnecessary"
        in lower
    ):
        return True

    if (
        "login necessary"
        in lower
        or
        "members only"
        in lower
        or
        "after logging in"
        in lower
    ):
        return False

    # No explicit restriction text: allow the download attempt.
    return True


def detail_language_ok(
    body_text: str,
) -> bool:
    if not ENGLISH_ONLY:
        return True

    lower = body_text.lower()

    # If the page exposes supported-language information, require English.
    if (
        "supported languages"
        in lower
        or
        "supported language"
        in lower
    ):
        return (
            "english"
            in lower
        )

    return True


def parse_detail_page(
    page,
    product_name: str,
    detail: FujiDetail,
) -> FujiDocument | None:
    page.goto(
        detail.url,
        wait_until="domcontentloaded",
        timeout=PAGE_TIMEOUT_MS,
    )

    page.wait_for_timeout(
        1000
    )

    try:
        body_text = page.locator(
            "body"
        ).inner_text(
            timeout=5000
        )

    except Exception:
        body_text = ""

    try:
        title = normalize_space(
            page.locator(
                "h1"
            ).first.inner_text(
                timeout=3000
            )
        )

    except Exception:
        title = ""

    if not title:
        # Best fallback from page title.
        try:
            title = normalize_space(
                page.title()
            ).split("|")[0].strip()

        except Exception:
            title = ""

    if not title:
        return None

    # For product-scoped search results this should always pass.
    # Direct product-page detail links are verified here.
    if not detail_matches_product(
        product_name,
        title,
        body_text,
    ):
        # The source may be product-scoped even when Fuji uses a family
        # category name instead of the exact workbook variant.
        if not query_has_product_scope(
            detail.source_url
        ):
            return None

    category = classify_detail(
        title=title,
        body_text=body_text,
        detail_url=detail.url,
        source_hint=(
            detail.category_hint
        ),
    )

    if category not in CATEGORIES:
        return None

    return FujiDocument(
        detail_url=detail.url,
        title=title,
        category=category,
        document_no=parse_document_no(
            body_text
        ),
        public=detail_is_public(
            body_text
        ),
        language_ok=detail_language_ok(
            body_text
        ),
        source_url=detail.source_url,
    )


# ============================================================
# DOWNLOAD FROM PUBLIC DETAIL PAGE
# ============================================================

def find_direct_file_url(
    page,
) -> str:
    anchors = page.locator(
        "a[href]"
    )

    for index in range(
        anchors.count()
    ):
        try:
            href = anchors.nth(
                index
            ).get_attribute(
                "href"
            )

            full_url = clean_url(
                href,
                page.url,
            )

            if (
                full_url
                and looks_like_file_url(
                    full_url
                )
            ):
                return full_url

        except Exception:
            continue

    return ""


def try_agreement_controls(
    page,
) -> None:
    """
    Public Fuji catalog pages may ask the user to review/agree to cautions
    before the Download control becomes active.
    """

    # Checkboxes first.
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

            try:
                if not checkbox.is_visible():
                    continue

                if not checkbox.is_checked():
                    checkbox.check(
                        force=True,
                    )

            except Exception:
                try:
                    checkbox.click(
                        force=True,
                    )
                except Exception:
                    pass

    except Exception:
        pass

    # Agreement / caution buttons.
    selectors = [
        'button:has-text("I agree")',
        'button:has-text("Agree")',
        'button:has-text("Accept")',
        'a:has-text("I agree")',
        'a:has-text("Agree")',
        'button:has-text("Cautions")',
        'a:has-text("Cautions")',
    ]

    for selector in selectors:
        try:
            controls = page.locator(
                selector
            )

            for index in range(
                min(
                    controls.count(),
                    8,
                )
            ):
                control = controls.nth(
                    index
                )

                if not control.is_visible():
                    continue

                control.click(
                    force=True,
                    timeout=2500,
                )

                page.wait_for_timeout(
                    500
                )

        except Exception:
            continue


def fetch_file_url(
    context,
    file_url: str,
) -> tuple[
    bytes,
    str,
] | None:
    try:
        response = context.request.get(
            file_url,
            timeout=150000,
            fail_on_status_code=False,
            max_redirects=10,
        )

    except Exception:
        return None

    if response.status >= 400:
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
                    or file_url
                ).path
            ).name
        )

    return (
        body,
        filename,
    )


def click_public_download(
    page,
    context,
) -> tuple[
    bytes,
    str,
] | None:
    # Direct PDF/file anchor already present.
    direct_url = find_direct_file_url(
        page
    )

    if direct_url:
        result = fetch_file_url(
            context,
            direct_url,
        )

        if result:
            return result

    try_agreement_controls(
        page
    )

    # Check again after agreement.
    direct_url = find_direct_file_url(
        page
    )

    if direct_url:
        result = fetch_file_url(
            context,
            direct_url,
        )

        if result:
            return result

    selectors = [
        'button:has-text("Download")',
        'a:has-text("Download")',
        '[role="button"]:has-text("Download")',
        '[title*="download" i]',
        '[aria-label*="download" i]',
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
                15,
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

            before_url = page.url

            try:
                with page.expect_download(
                    timeout=8000,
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
                    temporary = download.path()

                    if temporary:
                        body = Path(
                            temporary
                        ).read_bytes()

                        if (
                            body
                            and
                            len(body)
                            <=
                            MAX_FILE_MB
                            * 1024
                            * 1024
                        ):
                            return (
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

            # New tab / inline PDF.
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

                if looks_like_file_url(
                    opened_url
                ):
                    result = fetch_file_url(
                        context,
                        opened_url,
                    )

                    try:
                        opened.close()

                    except Exception:
                        pass

                    if result:
                        return result

                try:
                    opened.close()

                except Exception:
                    pass

            # Same-tab direct file.
            if (
                page.url
                != before_url
                and
                looks_like_file_url(
                    page.url
                )
            ):
                result = fetch_file_url(
                    context,
                    page.url,
                )

                if result:
                    return result

            # Restore detail page when navigation was not a file.
            if (
                page.url
                != before_url
                and
                not looks_like_file_url(
                    page.url
                )
            ):
                try:
                    page.goto(
                        before_url,
                        wait_until="domcontentloaded",
                        timeout=PAGE_TIMEOUT_MS,
                    )

                    page.wait_for_timeout(
                        700
                    )

                except Exception:
                    pass

    return None


# ============================================================
# SAVE FILE
# ============================================================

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


def save_document(
    body: bytes,
    suggested_filename: str,
    category: str,
    folders: dict[str, Path],
    manifest: dict,
) -> tuple[str, bool, str]:
    """
    Save with the user's standard filenames while removing ONLY exact
    byte-for-byte duplicates using SHA-256.

    Returns:
        filename,
        saved_new,
        sha256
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
            old_category
            in folders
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

    extension = determine_extension(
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

    path = (
        folders[
            category
        ]
        / filename
    )

    path.write_bytes(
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

# ============================================================
# DEBUG REPORT
# ============================================================

def write_debug_report(
    product_name: str,
    product_url: str,
    sources: list[FujiSource],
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
        "",
        f"PRODUCT-SCOPED SOURCES: {len(sources)}",
    ]

    for source in sources:
        lines.extend(
            [
                f"- [{source.category_hint}] {source.label}",
                f"  {source.url}",
            ]
        )

    lines.extend(
        [
            "",
            f"DOCUMENT DETAILS: {len(records)}",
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
                f"Document No: {record.get('document_no','')}",
                f"Detail: {record.get('detail_url','')}",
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
        sources = discover_product_sources(
            page,
            product_name,
            product_url,
        )

        if not sources:
            remark = (
                "No product-scoped Fuji felib "
                "Catalog/Manual/Datasheet/Brochure links "
                "were found on the exact product page."
            )

            write_debug_report(
                product_name,
                product_url,
                sources,
                records,
            )

            counts = {
                category: 0
                for category
                in CATEGORIES
            }

            counts[
                "Total"
            ] = 0

            return (
                counts,
                "Review",
                remark,
            )

        # -----------------------------------------------
        # Direct official files exposed on the exact Fuji product page.
        # -----------------------------------------------

        direct_files = discover_direct_product_files(
            page,
            product_name,
            product_url,
        )

        direct_saved_counts = {
            category: 0
            for category
            in CATEGORIES
        }

        for (
            direct_url,
            direct_title,
            direct_category,
        ) in direct_files:
            direct_identity = hashlib.sha1(
                canonical_url(
                    direct_url
                ).encode(
                    "utf-8"
                )
            ).hexdigest()

            previous = (
                manifest[
                    "documents"
                ].get(
                    direct_identity
                )
            )

            if previous:
                filename = previous.get(
                    "filename"
                )

                previous_category = previous.get(
                    "category"
                )

                if (
                    filename
                    and
                    previous_category
                    in folders
                    and
                    (
                        folders[
                            previous_category
                        ]
                        / filename
                    ).exists()
                ):
                    direct_saved_counts[
                        direct_category
                    ] += 1

                    records.append(
                        {
                            "category":
                                direct_category,
                            "title":
                                direct_title,
                            "document_no":
                                "",
                            "detail_url":
                                direct_url,
                            "status":
                                "Existing",
                            "filename":
                                filename,
                            "remark":
                                "Direct exact-product Fuji file.",
                        }
                    )

                    continue

            result = fetch_file_url(
                context,
                direct_url,
            )

            if not result:
                records.append(
                    {
                        "category":
                            direct_category,
                        "title":
                            direct_title,
                        "document_no":
                            "",
                        "detail_url":
                            direct_url,
                        "status":
                            "Failed",
                        "filename":
                            "",
                        "remark":
                            "Direct exact-product Fuji file download failed.",
                    }
                )

                continue

            body, suggested_filename = result

            (
                filename,
                saved_new,
                file_hash,
            ) = save_document(
                body=body,
                suggested_filename=(
                    suggested_filename
                ),
                category=direct_category,
                folders=folders,
                manifest=manifest,
            )

            manifest[
                "documents"
            ][
                direct_identity
            ] = {
                "category":
                    direct_category,
                "filename":
                    filename,
                "title":
                    direct_title,
                "document_no":
                    "",
                "detail_url":
                    direct_url,
                "source_url":
                    product_url,
                "sha256":
                    file_hash,
            }

            save_manifest(
                base,
                manifest,
            )

            direct_saved_counts[
                direct_category
            ] += 1

            records.append(
                {
                    "category":
                        direct_category,
                    "title":
                        direct_title,
                    "document_no":
                        "",
                    "detail_url":
                        direct_url,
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
                        "Direct exact-product Fuji file.",
                }
            )

        # -----------------------------------------------
        # Enumerate unique detail pages from product-scoped lists.
        # -----------------------------------------------

        details: dict[
            str,
            FujiDetail
        ] = {}

        for source in sources:
            found = enumerate_detail_links(
                page,
                source,
            )

            print(
                f"  {source.label or source.category_hint}: "
                f"{len(found)} detail record(s)"
            )

            for detail in found:
                key = canonical_url(
                    detail.url
                )

                if key not in details:
                    details[
                        key
                    ] = detail

        stats = {
            category: {
                "saved":
                    0,

                "restricted":
                    0,

                "failed":
                    0,

                "skipped_language":
                    0,
            }
            for category
            in CATEGORIES
        }

        # -----------------------------------------------
        # Process detail pages.
        # -----------------------------------------------

        for detail in details.values():
            try:
                document = parse_detail_page(
                    page,
                    product_name,
                    detail,
                )

            except Exception as error:
                log_error(
                    f"{product_name} | "
                    f"{detail.url} | "
                    f"detail parse | "
                    f"{error}"
                )

                continue

            if document is None:
                continue

            category = (
                document.category
            )

            print()
            print(
                f"  [{category}] "
                f"{document.title}"
            )

            manifest_key = (
                document.identity
            )

            previous = (
                manifest[
                    "documents"
                ].get(
                    manifest_key
                )
            )

            if previous:
                filename = previous.get(
                    "filename"
                )

                previous_category = previous.get(
                    "category"
                )

                if (
                    filename
                    and
                    previous_category
                    in folders
                ):
                    existing = (
                        folders[
                            previous_category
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
                                "document_no":
                                    document.document_no,
                                "detail_url":
                                    document.detail_url,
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

            if not document.language_ok:
                stats[
                    category
                ][
                    "skipped_language"
                ] += 1

                records.append(
                    {
                        "category":
                            category,
                        "title":
                            document.title,
                        "document_no":
                            document.document_no,
                        "detail_url":
                            document.detail_url,
                        "status":
                            "Skipped language",
                        "filename":
                            "",
                        "remark":
                            "English not listed as a supported language.",
                    }
                )

                print(
                    "    SKIPPED: "
                    "English not supported."
                )

                continue

            if not document.public:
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
                        "document_no":
                            document.document_no,
                        "detail_url":
                            document.detail_url,
                        "status":
                            "Restricted",
                        "filename":
                            "",
                        "remark":
                            "Fuji felib marks this document as Login Necessary.",
                    }
                )

                print(
                    "    RESTRICTED: "
                    "Fuji login/membership required."
                )

                continue

            # Public document.
            try:
                page.goto(
                    document.detail_url,
                    wait_until="domcontentloaded",
                    timeout=PAGE_TIMEOUT_MS,
                )

                page.wait_for_timeout(
                    700
                )

                result = click_public_download(
                    page,
                    context,
                )

            except Exception as error:
                result = None

                log_error(
                    f"{product_name} | "
                    f"{document.detail_url} | "
                    f"download | "
                    f"{error}"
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
                        "document_no":
                            document.document_no,
                        "detail_url":
                            document.detail_url,
                        "status":
                            "Failed",
                        "filename":
                            "",
                        "remark":
                            "Public Fuji detail page found, but the file download could not be resolved.",
                    }
                )

                print(
                    "    DOWNLOAD FAILED"
                )

                continue

            body, suggested_filename = (
                result
            )

            (
                filename,
                saved_new,
                file_hash,
            ) = save_document(
                body=body,
                suggested_filename=(
                    suggested_filename
                ),
                category=category,
                folders=folders,
                manifest=manifest,
            )

            manifest[
                "documents"
            ][
                manifest_key
            ] = {
                "category":
                    category,
                "filename":
                    filename,
                "title":
                    document.title,
                "document_no":
                    document.document_no,
                "detail_url":
                    document.detail_url,
                "source_url":
                    document.source_url,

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
                "saved"
            ] += 1

            records.append(
                {
                    "category":
                        category,
                    "title":
                        document.title,
                    "document_no":
                        document.document_no,
                    "detail_url":
                        document.detail_url,
                    "status":
                        "Saved",
                    "filename":
                        filename,
                    "remark":
                        "",
                }
            )

            print(
                f"    "
                f"{'SAVED' if saved_new else 'EXACT DUPLICATE'}: "
                f"{filename}"
            )

            time.sleep(
                DOWNLOAD_DELAY_SECONDS
            )

        # -----------------------------------------------
        # Final product result.
        # -----------------------------------------------

        counts = {
            category:
                (
                    stats[
                        category
                    ][
                        "saved"
                    ]
                    +
                    direct_saved_counts[
                        category
                    ]
                )
            for category
            in CATEGORIES
        }

        total = sum(
            counts.values()
        )

        counts[
            "Total"
        ] = total

        remarks = []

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

        total_language = sum(
            values[
                "skipped_language"
            ]
            for values
            in stats.values()
        )

        if total_restricted:
            restricted_parts = []

            for category in CATEGORIES:
                value = stats[
                    category
                ][
                    "restricted"
                ]

                if value:
                    restricted_parts.append(
                        f"{category} {value}"
                    )

            remarks.append(
                "Fuji login required for: "
                + ", ".join(
                    restricted_parts
                )
            )

        if total_failed:
            failed_parts = []

            for category in CATEGORIES:
                value = stats[
                    category
                ][
                    "failed"
                ]

                if value:
                    failed_parts.append(
                        f"{category} {value}"
                    )

            remarks.append(
                "Public download failures: "
                + ", ".join(
                    failed_parts
                )
            )

        if total_language:
            remarks.append(
                f"{total_language} non-English "
                f"document(s) skipped"
            )

        if (
            total == 0
            and
            not total_restricted
            and
            not total_failed
        ):
            remarks.append(
                "No public English target documents "
                "were available from the product-scoped Fuji links."
            )

        status = (
            "Complete"
            if (
                total > 0
                and
                total_restricted == 0
                and
                total_failed == 0
            )
            else
            "Review"
        )

        write_debug_report(
            product_name,
            product_url,
            sources,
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
        "FUJI ELECTRIC FULL AUTO PRODUCT DOCUMENT SCRAPER"
    )

    print(
        "=" * 72
    )

    print(
        f"Fuji Electric products selected: "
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
                    not is_fuji_url(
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
                            "Fuji Electric product URL.",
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
