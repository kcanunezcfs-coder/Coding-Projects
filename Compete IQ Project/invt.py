#!/usr/bin/env python3
"""
INVT PRODUCT DOCUMENT SCRAPER
=============================

Accuracy-first INVT scraper for Asset Product List.xlsx.

RULE:
The exact INVT PRODUCT PAGE is the source of truth for which documents belong
to the product.  The global INVT Download Center is NOT used to discover extra
documents.  It may only be used as a resolver for an exact document title that
was already observed on the product page.

Target categories:
    Datasheet
    Manual
    Brochure
    Catalogue

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\INVT\\
    [Product Name]\\
        Datasheet\\
        Manual\\
        Brochure\\
        Catalogue\\

Install:
    python -m pip install pandas openpyxl requests beautifulsoup4 playwright
    python -m playwright install chromium

Run:
    python invt_scraper.py
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import time
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse, urldefrag

import pandas as pd
import requests
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR = "INVT"

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)

COMPETITOR_FOLDER = "INVT"

RESULTS_FILE = BASE_DIR / "invt_scraping_results_fixed.xlsx"
ERROR_LOG = BASE_DIR / "invt_scraping_errors_fixed.log"
DEBUG_FOLDER = BASE_DIR / "invt_scraper_debug_fixed"

# Test the first five INVT rows first.
# Change to None after checking the results.
TEST_LIMIT = 5

# Optional exact single-product test:
# ONLY_PRODUCT = "GD28 Series Flexible"
ONLY_PRODUCT = None

HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
DOWNLOAD_TIMEOUT_MS = 15000
PRODUCT_DELAY_SECONDS = 2
DOWNLOAD_DELAY_SECONDS = 0.25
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

ALLOWED_EXTENSIONS = {
    ".pdf",
    ".html",
    ".htm",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".txt",
    ".rtf",
    ".zip",
    ".rar",
}

# Product-page documents outside these four categories are intentionally ignored.
BLOCKED_TERMS = (
    "certificate",
    "declaration",
    "2d model",
    "3d model",
    "2d drawing",
    "3d drawing",
    "dimension",
    "eplan",
    "software",
    "firmware",
    "configuration file",
    "communication configuration",
    "profinet file",
    "ethercat file",
    "ethernet ip file",
    "powerlink file",
    "gsd",
    "eds file",
)

DATASHEET_TERMS = (
    "datasheet",
    "data sheet",
    "technical data sheet",
    "technical datasheet",
    "specification sheet",
)

MANUAL_TERMS = (
    "manual",
    "user manual",
    "user guide",
    "quick start guide",
    "quick installation guide",
    "installation guide",
    "installation manual",
    "hardware manual",
    "software manual",
    "programming manual",
    "programming guide",
    "operation manual",
    "operating manual",
    "operating guide",
    "service manual",
    "maintenance manual",
    "instruction manual",
    "instruction guide",
    "instructions",
    "technical guide",
)

BROCHURE_TERMS = (
    "brochure",
    "leaflet",
    "leaflets",
    "flyer",
    "flyers",
    "folder",
    "folders",
)

CATALOGUE_TERMS = (
    "catalogue",
    "catalog",
    "catlalog",  # INVT currently has this typo on some product pages.
)


# ============================================================
# BASIC HELPERS
# ============================================================

def clean_name(value: str) -> str:
    value = str(value or "").strip()
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value)
    return value.rstrip(". ")[:160]


def normalize_space(value) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def normalized(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").lower())


def log_error(message: str) -> None:
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    with open(ERROR_LOG, "a", encoding="utf-8") as file:
        file.write(f"[{stamp}] {message}\n")


def canonical_url(raw_url: str, base: str = "") -> str:
    if not raw_url:
        return ""

    try:
        url = urljoin(base, str(raw_url).replace("&amp;", "&").strip())
        url = urldefrag(url)[0]
        parsed = urlparse(url)

        if parsed.scheme not in ("http", "https"):
            return ""

        return url

    except Exception:
        return ""


def is_invt_url(url: str) -> bool:
    try:
        host = (urlparse(url).hostname or "").lower()
    except Exception:
        return False

    return host == "invt.com" or host.endswith(".invt.com")


def looks_like_download_file(url: str) -> bool:
    if not url or not is_invt_url(url):
        return False

    path = unquote(urlparse(url).path).lower()
    ext = Path(path).suffix.lower()

    if ext in ALLOWED_EXTENSIONS:
        return True

    # INVT often serves files from /uploads/file1/...
    if "/uploads/file" in path:
        return True

    return False


def classify_document(title: str, context: str = "", url: str = "") -> str | None:
    title = normalize_space(title)
    context = normalize_space(context)

    filename = unquote(Path(urlparse(url).path).name)

    searchable = " | ".join(
        value
        for value in (title, context, filename)
        if value
    ).lower()

    # Explicitly remove irrelevant product-page assets.
    if any(term in searchable for term in BLOCKED_TERMS):
        return None

    if any(term in searchable for term in DATASHEET_TERMS):
        return "Datasheet"

    if any(term in searchable for term in BROCHURE_TERMS):
        return "Brochure"

    if any(term in searchable for term in CATALOGUE_TERMS):
        return "Catalogue"

    if any(term in searchable for term in MANUAL_TERMS):
        return "Manual"

    return None


def extract_model_tokens(product_name: str, product_url: str = "") -> list[str]:
    """
    Conservative model tokens.

    Example:
        GD28 Series Flexible -> gd28
        GD20-EU Series       -> gd20eu, gd20
        GD350-01H Series     -> gd35001h, gd350
        GD100-PV Series      -> gd100pv, gd100
    """

    source = f"{product_name} {unquote(urlparse(product_url).path)}".upper()

    tokens = []

    matches = re.findall(
        r"\b(?:GD|SP|SPC|BPD)[A-Z0-9-]*\d[A-Z0-9-]*",
        source,
    )

    for match in matches:
        token = normalized(match)

        if len(token) >= 4:
            tokens.append(token)

        family = re.match(r"([a-z]+\d+)", token)

        if family:
            tokens.append(family.group(1))

    return list(dict.fromkeys(tokens))


def title_belongs_to_product(
    product_name: str,
    product_url: str,
    document_title: str,
) -> bool:
    title_norm = normalized(document_title)
    tokens = extract_model_tokens(product_name, product_url)

    if not tokens:
        return True

    # At least one model token from the workbook row must appear in the doc title.
    return any(token in title_norm for token in tokens)


# ============================================================
# DATA MODEL
# ============================================================

@dataclass
class ProductDocument:
    title: str
    category: str
    url: str = ""
    context: str = ""

    @property
    def identity(self) -> str:
        raw = self.url or f"{self.category}|{self.title}"
        return hashlib.sha1(raw.encode("utf-8")).hexdigest()


# ============================================================
# OUTPUT FOLDERS / MANIFEST
# ============================================================

def create_product_folders(product_name: str):
    base = (
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
        / clean_name(product_name)
    )

    base.mkdir(parents=True, exist_ok=True)

    folders = {}

    for category in CATEGORIES:
        folder = base / category
        folder.mkdir(parents=True, exist_ok=True)
        folders[category] = folder

    return base, folders


def manifest_path(base: Path) -> Path:
    return base / "_invt_manifest.json"


def load_manifest(base: Path) -> dict:
    path = manifest_path(base)

    if not path.exists():
        return {"documents": {}}

    try:
        data = json.loads(path.read_text(encoding="utf-8"))

        if not isinstance(data, dict):
            return {"documents": {}}

        data.setdefault("documents", {})
        return data

    except Exception:
        return {"documents": {}}


def save_manifest(base: Path, manifest: dict) -> None:
    path = manifest_path(base)
    temp = path.with_name(path.name + ".tmp")

    temp.write_text(
        json.dumps(
            manifest,
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    os.replace(temp, path)


def next_number(folder: Path, product_name: str, category: str) -> int:
    """
    Number files inside each product/category folder as:

        Manual 1.pdf
        Manual 2.pdf
        Brochure 1.pdf
        Catalogue 1.pdf
        Datasheet 1.pdf

    It also recognizes the older product-prefixed filename style so
    reruns do not accidentally reuse an existing number.
    """

    simple_pattern = re.compile(
        rf"^{re.escape(category)}\s+(\d+)$",
        re.IGNORECASE,
    )

    old_pattern = re.compile(
        rf"^{re.escape(clean_name(product_name))}_"
        rf"{re.escape(category)}\s+(\d+)$",
        re.IGNORECASE,
    )

    values = []

    for file in folder.iterdir():
        if not file.is_file():
            continue

        stem = file.stem

        match = simple_pattern.match(stem)

        if not match:
            match = old_pattern.match(stem)

        if match:
            values.append(
                int(
                    match.group(1)
                )
            )

    return max(values, default=0) + 1


# ============================================================
# RESULTS XLSX
# ============================================================

def load_results() -> pd.DataFrame:
    if not RESULTS_FILE.exists():
        return pd.DataFrame(columns=RESULT_COLUMNS)

    try:
        df = pd.read_excel(RESULTS_FILE)

        for column in RESULT_COLUMNS:
            if column not in df.columns:
                df[column] = ""

        return df[RESULT_COLUMNS]

    except Exception:
        return pd.DataFrame(columns=RESULT_COLUMNS)


def save_result(df: pd.DataFrame, row: dict) -> pd.DataFrame:
    if not df.empty:
        df = df[
            ~(
                (
                    df["Competitor"].astype(str)
                    == str(row["Competitor"])
                )
                &
                (
                    df["Product Name"].astype(str)
                    == str(row["Product Name"])
                )
            )
        ]

    df = pd.concat(
        [df, pd.DataFrame([row])],
        ignore_index=True,
    )

    try:
        df.to_excel(RESULTS_FILE, index=False)

    except PermissionError:
        raise RuntimeError(
            f"{RESULTS_FILE.name} is open in Excel. Close it and rerun."
        )

    return df


def product_is_complete(
    df: pd.DataFrame,
    company: str,
    product_name: str,
) -> bool:
    if df.empty:
        return False

    matches = df[
        (
            df["Competitor"].astype(str)
            == str(company)
        )
        &
        (
            df["Product Name"].astype(str)
            == str(product_name)
        )
    ]

    if matches.empty:
        return False

    return str(matches.iloc[-1]["Status"]).strip().lower() == "complete"


# ============================================================
# HTTP SESSION / FILE SAVING
# ============================================================

def create_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=4,
        connect=4,
        read=3,
        status=3,
        backoff_factor=1.0,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )

    adapter = HTTPAdapter(
        max_retries=retry,
        pool_connections=10,
        pool_maxsize=10,
    )

    session.mount("https://", adapter)
    session.mount("http://", adapter)

    session.headers.update(
        {
            "User-Agent":
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/140.0 Safari/537.36",

            "Accept":
                "application/pdf,application/zip,"
                "application/octet-stream,*/*;q=0.8",

            "Accept-Language":
                "en-US,en;q=0.9",
        }
    )

    return session


def extension_from_response(
    response: requests.Response,
    source_url: str,
) -> str:
    disposition = response.headers.get("Content-Disposition", "")

    match = re.search(
        r'filename\*?=(?:UTF-8\'\')?["\']?([^"\';]+)',
        disposition,
        re.IGNORECASE,
    )

    if match:
        name = unquote(match.group(1)).strip()
        ext = Path(name).suffix.lower()

        if ext:
            return ext

    ext = Path(
        unquote(
            urlparse(response.url or source_url).path
        )
    ).suffix.lower()

    if ext in ALLOWED_EXTENSIONS:
        return ext

    content_type = (
        response.headers
        .get("Content-Type", "")
        .split(";")[0]
        .lower()
        .strip()
    )

    mapping = {
        "application/pdf": ".pdf",
        "application/zip": ".zip",
        "application/x-rar-compressed": ".rar",
        "application/vnd.rar": ".rar",
        "application/msword": ".doc",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
        "text/html": ".html",
        "text/plain": ".txt",
    }

    return mapping.get(content_type, ".bin")


def save_bytes(
    body: bytes,
    suggested_filename: str,
    category: str,
    product_name: str,
    folders: dict[str, Path],
) -> str:
    extension = Path(suggested_filename or "").suffix.lower()

    if extension not in ALLOWED_EXTENSIONS:
        if body.startswith(b"%PDF"):
            extension = ".pdf"
        elif body.startswith(b"PK"):
            extension = ".zip"
        else:
            extension = ".bin"

    number = next_number(
        folders[category],
        product_name,
        category,
    )

    filename = (
        f"{category} "
        f"{number}"
        f"{extension}"
    )

    destination = folders[category] / filename
    destination.write_bytes(body)

    return filename


def download_direct_url(
    session: requests.Session,
    url: str,
    category: str,
    product_name: str,
    folders: dict[str, Path],
) -> tuple[str, str | None]:
    try:
        response = session.get(
            url,
            timeout=150,
            allow_redirects=True,
        )

        response.raise_for_status()

    except Exception as error:
        log_error(
            f"{product_name} | {category} | {url} | {error}"
        )
        return "failed", None

    if len(response.content) > MAX_FILE_MB * 1024 * 1024:
        log_error(
            f"{product_name} | {category} | "
            f"file exceeded {MAX_FILE_MB} MB | {url}"
        )
        return "failed", None

    content_type = response.headers.get("Content-Type", "").lower()

    if "text/html" in content_type:
        # Don't silently save error/login pages as PDFs.
        return "failed", None

    extension = extension_from_response(response, url)

    number = next_number(
        folders[category],
        product_name,
        category,
    )

    filename = (
        f"{category} "
        f"{number}"
        f"{extension}"
    )

    destination = folders[category] / filename
    destination.write_bytes(response.content)

    time.sleep(DOWNLOAD_DELAY_SECONDS)

    return "downloaded", filename


# ============================================================
# PLAYWRIGHT HELPERS
# ============================================================

def dismiss_cookies(page) -> None:
    selectors = [
        'button:has-text("ok")',
        'button:has-text("OK")',
        'button:has-text("Accept")',
        'button:has-text("Accept all")',
        'button:has-text("I agree")',
    ]

    for selector in selectors:
        try:
            locator = page.locator(selector)

            if locator.count() and locator.first.is_visible():
                locator.first.click(
                    force=True,
                    timeout=2000,
                )
                page.wait_for_timeout(400)
                break

        except Exception:
            pass


def open_product_page(
    page,
    product_url: str,
    product_name: str,
) -> None:
    last_error = None

    for attempt in range(1, 4):
        try:
            print(
                f"  Opening {product_name} "
                f"(attempt {attempt}/3)..."
            )

            page.goto(
                product_url,
                wait_until="domcontentloaded",
                timeout=PAGE_TIMEOUT_MS,
            )

            page.wait_for_timeout(2200)
            dismiss_cookies(page)

            return

        except Exception as error:
            last_error = error
            page.wait_for_timeout(attempt * 1000)

    raise RuntimeError(
        f"Could not open product page: {last_error}"
    )


def open_download_section(page) -> bool:
    """
    Open ONLY the product-specific Download tab.

    INVT has another Download link in the global Support navigation.
    The old scraper could click that one and leave the product page.

    This version accepts a Download control only when its nearby tab
    container also contains:
        Features
        Specification
        Application
        Download

    It also rejects any click that navigates away from /products/.
    """

    print("  Opening PRODUCT Download tab...")

    original_url = page.url

    # --------------------------------------------------------
    # Bring the product-tab area into view first.
    # --------------------------------------------------------

    for anchor_text in (
        "Features",
        "Specification",
        "Application",
    ):
        try:
            anchors = page.get_by_text(
                anchor_text,
                exact=True
            )

            for index in range(
                min(
                    anchors.count(),
                    10
                )
            ):
                item = anchors.nth(
                    index
                )

                if not item.is_visible():
                    continue

                item.scroll_into_view_if_needed(
                    timeout=4000
                )

                page.wait_for_timeout(
                    500
                )

                raise StopIteration

        except StopIteration:
            break

        except Exception:
            continue

    # --------------------------------------------------------
    # Find exact Download text controls.
    # --------------------------------------------------------

    try:
        candidates = page.get_by_text(
            "Download",
            exact=True
        )

    except Exception:
        candidates = page.locator(
            'a:has-text("Download"), '
            'button:has-text("Download"), '
            '[role="tab"]:has-text("Download")'
        )

    for index in range(
        min(
            candidates.count(),
            30
        )
    ):
        item = candidates.nth(
            index
        )

        try:
            if not item.is_visible():
                continue

        except Exception:
            continue

        # ----------------------------------------------------
        # The nearby product tab container should be SMALL and
        # contain all four product-tab labels.
        #
        # Limiting text length prevents climbing all the way to
        # <body>, which would also contain these words.
        # ----------------------------------------------------

        try:
            tab_context = item.evaluate(
                """
                el => {
                    let node = el;

                    for (
                        let i = 0;
                        i < 7 && node;
                        i++, node = node.parentElement
                    ) {
                        const text =
                            (node.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (!text) {
                            continue;
                        }

                        if (
                            text.length <= 700
                            &&
                            /\\bFeatures\\b/i.test(text)
                            &&
                            /\\bSpecification\\b/i.test(text)
                            &&
                            /\\bApplication\\b/i.test(text)
                            &&
                            /\\bDownload\\b/i.test(text)
                        ) {
                            return text;
                        }
                    }

                    return '';
                }
                """
            )

        except Exception:
            tab_context = ""

        if not tab_context:
            # This is most likely Support -> Download or a file-level
            # Download control, not the product tab.
            continue

        # ----------------------------------------------------
        # Additional href safety check.
        # ----------------------------------------------------

        try:
            href = item.get_attribute(
                "href"
            ) or ""

        except Exception:
            href = ""

        if href:
            resolved_href = canonical_url(
                href,
                page.url
            )

            lower_href = (
                resolved_href.lower()
                if resolved_href
                else href.lower()
            )

            # Global INVT download-center links are NOT the product tab.
            if (
                "/download" in lower_href
                and
                "/products/" not in lower_href
                and
                not href.startswith("#")
                and
                not href.lower().startswith("javascript")
            ):
                continue

        print(
            "  Product Download tab found."
        )

        # ----------------------------------------------------
        # Click product tab.
        # ----------------------------------------------------

        try:
            item.click(
                force=True,
                timeout=5000
            )

        except Exception:
            try:
                item.evaluate(
                    "el => el.click()"
                )

            except Exception:
                continue

        page.wait_for_timeout(
            1800
        )

        # ----------------------------------------------------
        # Safety: never leave the product page.
        # ----------------------------------------------------

        current_url = page.url

        if (
            "/products/"
            not in current_url.lower()
        ):
            print(
                "  Wrong Download control rejected; "
                "restoring product page."
            )

            try:
                page.goto(
                    original_url,
                    wait_until="domcontentloaded",
                    timeout=PAGE_TIMEOUT_MS
                )

                page.wait_for_timeout(
                    1600
                )

                dismiss_cookies(
                    page
                )

            except Exception:
                pass

            continue

        # ----------------------------------------------------
        # Trigger lazy Download content.
        # ----------------------------------------------------

        for _ in range(
            8
        ):
            try:
                page.mouse.wheel(
                    0,
                    550
                )

            except Exception:
                pass

            page.wait_for_timeout(
                180
            )

        page.wait_for_timeout(
            900
        )

        # ----------------------------------------------------
        # Confirm target document titles exist in the rendered
        # product page.  "Catlalog" is INVT's own typo on GD28.
        # ----------------------------------------------------

        try:
            body_text = page.locator(
                "body"
            ).inner_text(
                timeout=5000
            )

        except Exception:
            body_text = ""

        if re.search(
            r"\b("
            r"manual|"
            r"user guide|"
            r"brochure|"
            r"catalog|"
            r"catalogue|"
            r"catlalog|"
            r"datasheet|"
            r"data sheet"
            r")\b",
            body_text,
            re.IGNORECASE
        ):
            print(
                "  Product documents are visible."
            )

        else:
            print(
                "  Product Download tab opened, "
                "but no target document titles are visible yet."
            )

        return True

    # --------------------------------------------------------
    # Fallback: the documents may already be rendered in HTML
    # even if the tab itself is not clickable.
    # --------------------------------------------------------

    try:
        body_text = page.locator(
            "body"
        ).inner_text(
            timeout=5000
        )

    except Exception:
        body_text = ""

    if (
        "/products/"
        in page.url.lower()
        and
        re.search(
            r"\b("
            r"manual|"
            r"user guide|"
            r"brochure|"
            r"catalog|"
            r"catalogue|"
            r"catlalog|"
            r"datasheet|"
            r"data sheet"
            r")\b",
            body_text,
            re.IGNORECASE
        )
    ):
        print(
            "  Product documents are already present "
            "in the product page HTML."
        )

        # Scroll down so hidden/lazy controls get mounted.
        for _ in range(
            8
        ):
            try:
                page.mouse.wheel(
                    0,
                    550
                )
            except Exception:
                pass

            page.wait_for_timeout(
                180
            )

        return True

    print(
        "  WARNING: product-specific Download tab "
        "could not be located."
    )

    return False


# ============================================================
# PRODUCT-PAGE DOCUMENT DISCOVERY
# ============================================================

def closest_document_context(element) -> str:
    try:
        return normalize_space(
            element.evaluate(
                """
                el => {
                    const selectors = [
                        'tr',
                        'li',
                        'article',
                        'section',
                        '[class*="download" i]',
                        '[class*="file" i]',
                        '[class*="document" i]',
                        '[class*="item" i]'
                    ];

                    for (const selector of selectors) {
                        const node = el.closest(selector);

                        if (!node) continue;

                        const text = (node.innerText || '').trim();

                        if (
                            text
                            && text.length >= 5
                            && text.length <= 2500
                        ) {
                            return text;
                        }
                    }

                    let node = el;

                    for (
                        let i = 0;
                        i < 5 && node;
                        i++, node = node.parentElement
                    ) {
                        const text = (node.innerText || '').trim();

                        if (
                            text
                            && text.length >= 5
                            && text.length <= 1800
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


def find_target_title(context: str) -> str:
    """
    Extract the most likely INVT document title from a product Download row.
    """

    raw_lines = [
        normalize_space(line)
        for line in str(context or "").splitlines()
        if normalize_space(line)
    ]

    if not raw_lines:
        return ""

    # Prefer lines explicitly naming one of our four target document types.
    for line in raw_lines:
        category = classify_document(line)

        if category:
            return line

    # Flattened browser text may not preserve line breaks.
    flat = normalize_space(context)

    # Pull a document-looking phrase ending in a known type.
    patterns = [
        r"([A-Za-z0-9][A-Za-z0-9()\-+/_&., ]{2,140}\b(?:Catalog(?:ue)?|Catlalog))",
        r"([A-Za-z0-9][A-Za-z0-9()\-+/_&., ]{2,140}\b(?:Manual|User Guide|Quick Start Guide|Installation Guide|Technical Guide))",
        r"([A-Za-z0-9][A-Za-z0-9()\-+/_&., ]{2,140}\b(?:Brochure|Leaflets?|Flyers?|Folders?))",
        r"([A-Za-z0-9][A-Za-z0-9()\-+/_&., ]{2,140}\b(?:Datasheet|Data Sheet))",
    ]

    for pattern in patterns:
        match = re.search(
            pattern,
            flat,
            re.IGNORECASE,
        )

        if match:
            return normalize_space(match.group(1))

    return ""


def discover_product_documents(
    page,
    product_name: str,
    product_url: str,
) -> list[ProductDocument]:
    """
    Discover only target documents visible in THIS product's Download section.

    No global INVT library discovery happens here.
    """

    documents: dict[str, ProductDocument] = {}

    # --------------------------------------------------------
    # A) Direct links
    # --------------------------------------------------------

    links = page.locator("a[href]")

    for index in range(links.count()):
        link = links.nth(index)

        try:
            href = link.get_attribute("href")

            if not href:
                continue

            full_url = canonical_url(
                href,
                page.url,
            )

            if not full_url or not looks_like_download_file(full_url):
                continue

            try:
                link_text = normalize_space(
                    link.inner_text(timeout=600)
                )
            except Exception:
                link_text = ""

            context = closest_document_context(link)

            title = (
                find_target_title(context)
                or link_text
                or unquote(Path(urlparse(full_url).path).name)
            )

            category = classify_document(
                title,
                context,
                full_url,
            )

            if not category:
                continue

            if not title_belongs_to_product(
                product_name,
                product_url,
                title,
            ):
                continue

            key = full_url

            documents[key] = ProductDocument(
                title=title,
                category=category,
                url=full_url,
                context=context,
            )

        except Exception:
            continue

    # --------------------------------------------------------
    # B) Visible target document titles without direct href
    # --------------------------------------------------------

    all_text_nodes = page.locator(
        "body *"
    )

    # Safety cap: product pages can contain many DOM nodes.
    node_count = min(
        all_text_nodes.count(),
        4000,
    )

    seen_title_keys = {
        normalized(doc.title)
        for doc in documents.values()
    }

    for index in range(node_count):
        element = all_text_nodes.nth(index)

        try:
            if not element.is_visible():
                continue

            # Only leaf-ish elements; avoids repeatedly collecting huge parents.
            child_count = element.locator(":scope > *").count()

            if child_count > 3:
                continue

            text = normalize_space(
                element.inner_text(timeout=300)
            )

        except Exception:
            continue

        if (
            not text
            or len(text) < 5
            or len(text) > 220
        ):
            continue

        category = classify_document(text)

        if not category:
            continue

        if not title_belongs_to_product(
            product_name,
            product_url,
            text,
        ):
            continue

        title_key = normalized(text)

        if not title_key or title_key in seen_title_keys:
            continue

        # Find the nearest row/container and a possible Download control.
        context = closest_document_context(element)

        # Reject obviously unrelated nav/global Download Center content.
        if (
            context
            and
            normalized(product_name).split("series")[0]
            and
            not title_belongs_to_product(
                product_name,
                product_url,
                context,
            )
        ):
            continue

        synthetic_key = (
            "title:"
            + hashlib.sha1(
                title_key.encode("utf-8")
            ).hexdigest()
        )

        documents[synthetic_key] = ProductDocument(
            title=text,
            category=category,
            url="",
            context=context,
        )

        seen_title_keys.add(title_key)

    return list(documents.values())


# ============================================================
# EXACT OFFICIAL DOWNLOAD-CENTER RESOLVER
# ============================================================

def resolver_url_for_category(category: str) -> str:
    if category == "Manual":
        return "https://www.invt.com/manual-download"

    # INVT puts catalogs, brochures, leaflets/folders in Catalogue.
    if category in ("Catalogue", "Brochure", "Datasheet"):
        return "https://www.invt.com/catalogue-download"

    return "https://www.invt.com/download"


def title_match_score(expected: str, candidate: str) -> float:
    a = normalized(expected)
    b = normalized(candidate)

    if not a or not b:
        return 0.0

    if a == b:
        return 1.0

    if a in b or b in a:
        shorter = min(len(a), len(b))
        longer = max(len(a), len(b))

        if longer:
            return shorter / longer

    # Token containment.
    a_tokens = set(
        re.findall(r"[a-z]+\d+[a-z0-9]*|[a-z]{4,}", expected.lower())
    )

    b_tokens = set(
        re.findall(r"[a-z]+\d+[a-z0-9]*|[a-z]{4,}", candidate.lower())
    )

    if not a_tokens:
        return 0.0

    return len(a_tokens & b_tokens) / len(a_tokens)


def resolve_exact_title_from_download_center(
    context,
    product_name: str,
    product_url: str,
    document: ProductDocument,
) -> str:
    """
    The central Download Center is used ONLY to resolve a file URL for an
    exact title already found on the product page.

    It cannot introduce a new document into the product.
    """

    page = context.new_page()

    try:
        page.goto(
            resolver_url_for_category(
                document.category
            ),
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(1800)
        dismiss_cookies(page)

        # Search by exact product model first; this usually yields the cleanest list.
        search_value = (
            extract_model_tokens(
                product_name,
                product_url,
            )[0]
            if extract_model_tokens(
                product_name,
                product_url,
            )
            else product_name
        )

        inputs = page.locator(
            'input[placeholder*="Search by keyword" i], '
            'input[placeholder*="Search" i]'
        )

        for index in range(min(inputs.count(), 10)):
            item = inputs.nth(index)

            try:
                if not item.is_visible():
                    continue

                item.fill(search_value)
                item.press("Enter")
                page.wait_for_timeout(2200)
                break

            except Exception:
                continue

        # Scan rows/containers containing download links.
        anchors = page.locator("a[href]")

        best_url = ""
        best_score = 0.0

        for index in range(anchors.count()):
            link = anchors.nth(index)

            try:
                href = link.get_attribute("href")

                if not href:
                    continue

                full_url = canonical_url(
                    href,
                    page.url,
                )

                if not looks_like_download_file(full_url):
                    continue

                row_text = closest_document_context(link)

                if not row_text:
                    continue

                candidate_title = (
                    find_target_title(row_text)
                    or row_text
                )

                # Must still belong to the workbook product.
                if not title_belongs_to_product(
                    product_name,
                    product_url,
                    candidate_title,
                ):
                    continue

                candidate_category = classify_document(
                    candidate_title,
                    row_text,
                    full_url,
                )

                if candidate_category != document.category:
                    continue

                score = title_match_score(
                    document.title,
                    candidate_title,
                )

                if score > best_score:
                    best_score = score
                    best_url = full_url

            except Exception:
                continue

        # Require a strong match because this is only a URL resolver.
        if best_score >= 0.60:
            return best_url

        return ""

    finally:
        page.close()


# ============================================================
# PRODUCT-PAGE CLICK FALLBACK
# ============================================================

def click_product_document(
    page,
    context,
    document: ProductDocument,
) -> tuple[str, bytes | None, str | None]:
    """
    Try to click a Download control in the same product-page row/title container.
    Returns (status, bytes, suggested_filename).
    """

    try:
        title_locator = page.get_by_text(
            document.title,
            exact=True,
        )

        if title_locator.count() == 0:
            title_locator = page.get_by_text(
                re.compile(
                    re.escape(
                        document.title[:80]
                    ),
                    re.IGNORECASE,
                )
            )

    except Exception:
        return "failed", None, None

    for title_index in range(
        min(
            title_locator.count(),
            10,
        )
    ):
        title_element = title_locator.nth(title_index)

        try:
            if not title_element.is_visible():
                continue
        except Exception:
            continue

        # Find an ancestor row/card with a download control.
        try:
            container = title_element.locator(
                "xpath=ancestor-or-self::*"
                "[self::tr or self::li or self::div or self::section]"
                "[.//a or .//button][1]"
            )
        except Exception:
            continue

        if container.count() == 0:
            continue

        selectors = [
            'a[download]',
            'a[href*="/uploads/"]',
            'a[href$=".pdf"]',
            'a:has-text("Download")',
            'button:has-text("Download")',
            '[title*="download" i]',
            '[aria-label*="download" i]',
            '[class*="download" i]',
        ]

        for selector in selectors:
            try:
                controls = container.locator(selector)
            except Exception:
                continue

            for control_index in range(
                min(
                    controls.count(),
                    8,
                )
            ):
                control = controls.nth(control_index)

                try:
                    if not control.is_visible():
                        continue
                except Exception:
                    continue

                # If it exposes a direct href, caller will resolve via requests.
                try:
                    href = control.get_attribute("href")

                    if href:
                        full_url = canonical_url(
                            href,
                            page.url,
                        )

                        if looks_like_download_file(full_url):
                            return (
                                "url",
                                None,
                                full_url,
                            )
                except Exception:
                    pass

                before_pages = set(context.pages)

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
                            body = Path(temp).read_bytes()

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

                page.wait_for_timeout(1500)

                # If click opened a direct PDF in a new tab, try that URL.
                new_pages = [
                    opened
                    for opened in context.pages
                    if opened not in before_pages
                ]

                for opened in new_pages:
                    try:
                        opened.wait_for_load_state(
                            "domcontentloaded",
                            timeout=8000,
                        )
                    except Exception:
                        pass

                    opened_url = opened.url

                    if looks_like_download_file(opened_url):
                        try:
                            opened.close()
                        except Exception:
                            pass

                        return (
                            "url",
                            None,
                            opened_url,
                        )

                    try:
                        opened.close()
                    except Exception:
                        pass

    return "failed", None, None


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

    manifest = load_manifest(base)

    context = browser.new_context(
        viewport={
            "width": 1500,
            "height": 1000,
        },
        locale="en-US",
        accept_downloads=True,
    )

    page = context.new_page()

    try:
        open_product_page(
            page,
            product_url,
            product_name,
        )

        open_download_section(page)

        documents = discover_product_documents(
            page,
            product_name,
            product_url,
        )

        # Debug list = exactly what was observed on the product page.
        DEBUG_FOLDER.mkdir(
            parents=True,
            exist_ok=True,
        )

        debug_file = (
            DEBUG_FOLDER
            / f"{clean_name(product_name)}_documents.txt"
        )

        lines = [
            f"PRODUCT: {product_name}",
            f"URL: {product_url}",
            "",
            f"TARGET DOCUMENTS FOUND ON PRODUCT PAGE: {len(documents)}",
            "",
        ]

        for index, doc in enumerate(documents, 1):
            lines.extend(
                [
                    f"{index}. [{doc.category}] {doc.title}",
                    f"Direct URL: {doc.url or '(not exposed)'}",
                    f"Context: {doc.context[:1000]}",
                    "",
                ]
            )

        debug_file.write_text(
            "\n".join(lines),
            encoding="utf-8",
        )

        grouped = {
            category: []
            for category in CATEGORIES
        }

        for doc in documents:
            grouped[doc.category].append(doc)

        print()
        print("PRODUCT-PAGE DOCUMENTS")

        for category in CATEGORIES:
            print(
                f"  {category}: "
                f"{len(grouped[category])}"
            )

        stats = {
            category: {
                "found": len(grouped[category]),
                "available": 0,
                "failed": 0,
            }
            for category in CATEGORIES
        }

        for category in CATEGORIES:
            print()
            print("=" * 68)
            print(
                f"DOWNLOADING {category.upper()} "
                f"({len(grouped[category])})"
            )
            print("=" * 68)

            for doc in grouped[category]:
                print(
                    f"  {doc.title}"
                )

                identity = doc.identity

                previous = (
                    manifest["documents"].get(identity)
                )

                if previous:
                    previous_filename = previous.get(
                        "filename"
                    )

                    if previous_filename:
                        existing_path = (
                            folders[category]
                            / previous_filename
                        )

                        if existing_path.exists():
                            stats[category]["available"] += 1
                            print(
                                f"    EXISTS: {previous_filename}"
                            )
                            continue

                direct_url = doc.url

                # Product page did not expose a direct URL.
                if not direct_url:
                    click_status, body, click_value = (
                        click_product_document(
                            page,
                            context,
                            doc,
                        )
                    )

                    if click_status == "url":
                        direct_url = str(click_value or "")

                    elif (
                        click_status == "bytes"
                        and body
                    ):
                        filename = save_bytes(
                            body=body,
                            suggested_filename=str(
                                click_value
                                or ""
                            ),
                            category=category,
                            product_name=product_name,
                            folders=folders,
                        )

                        manifest[
                            "documents"
                        ][
                            identity
                        ] = {
                            "title": doc.title,
                            "category": category,
                            "filename": filename,
                            "source_url": "",
                            "source": "product-page-click",
                        }

                        save_manifest(
                            base,
                            manifest,
                        )

                        stats[category]["available"] += 1

                        print(
                            f"    SAVED: {filename}"
                        )

                        continue

                # Still unresolved: official Download Center may resolve
                # ONLY this exact product-page title.
                if not direct_url:
                    direct_url = (
                        resolve_exact_title_from_download_center(
                            context,
                            product_name,
                            product_url,
                            doc,
                        )
                    )

                if not direct_url:
                    stats[category]["failed"] += 1

                    print(
                        "    DOWNLOAD FAILED: "
                        "could not resolve this exact "
                        "product-page document."
                    )

                    continue

                status, filename = download_direct_url(
                    session=session,
                    url=direct_url,
                    category=category,
                    product_name=product_name,
                    folders=folders,
                )

                if status == "downloaded":
                    manifest[
                        "documents"
                    ][
                        identity
                    ] = {
                        "title": doc.title,
                        "category": category,
                        "filename": filename,
                        "source_url": direct_url,
                        "source": (
                            "product-page"
                            if doc.url
                            else "exact-download-center-resolution"
                        ),
                    }

                    save_manifest(
                        base,
                        manifest,
                    )

                    stats[category]["available"] += 1

                    print(
                        f"    SAVED: {filename}"
                    )

                else:
                    stats[category]["failed"] += 1

                    print(
                        "    DOWNLOAD FAILED"
                    )

        total_found = sum(
            value["found"]
            for value in stats.values()
        )

        total_available = sum(
            value["available"]
            for value in stats.values()
        )

        remarks = []

        if total_found == 0:
            remarks.append(
                "No target Datasheet/Manual/Brochure/Catalogue "
                "was detected in this product page's Download section."
            )

        for category, data in stats.items():
            if data["failed"]:
                remarks.append(
                    f"{category}: "
                    f"{data['failed']} download(s) failed"
                )

            if (
                data["found"]
                != data["available"]
            ):
                remarks.append(
                    f"{category}: "
                    f"{data['found']} found on product page, "
                    f"{data['available']} saved/existing"
                )

        status = (
            "Complete"
            if (
                total_found > 0
                and
                total_found == total_available
                and
                not remarks
            )
            else
            "Review"
        )

        counts = {
            category: stats[category]["available"]
            for category in CATEGORIES
        }

        counts["Total"] = total_available

        return (
            counts,
            status,
            "; ".join(
                dict.fromkeys(remarks)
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
            f"Could not find {INPUT_FILE}"
        )

    dataframe = pd.read_excel(
        INPUT_FILE,
        dtype=str,
    ).fillna("")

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
        dataframe["Competitor"]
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
            target["Product Name"]
            .str.strip()
            .str.casefold()
            ==
            ONLY_PRODUCT
            .strip()
            .casefold()
        ].copy()

    if TEST_LIMIT is not None:
        target = target.head(TEST_LIMIT)

    results = load_results()
    session = create_session()

    print("=" * 72)
    print("INVT PRODUCT-PAGE DOCUMENT SCRAPER")
    print("=" * 72)

    print(
        f"INVT products selected: "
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
            args=[
                "--disable-pdf-extension",
            ],
        )

        try:
            total_products = len(target)

            for position, (_, row) in enumerate(
                target.iterrows(),
                start=1,
            ):
                company = normalize_space(
                    row["Competitor"]
                )

                product_name = normalize_space(
                    row["Product Name"]
                )

                product_url = normalize_space(
                    row["Link"]
                )

                print()
                print("#" * 72)
                print(
                    f"PRODUCT "
                    f"{position}/{total_products}: "
                    f"{product_name}"
                )
                print("#" * 72)

                if (
                    not product_url
                    or not is_invt_url(
                        product_url
                    )
                ):
                    result_row = {
                        "Competitor": company,
                        "Product Name": product_name,
                        "Datasheet": 0,
                        "Manual": 0,
                        "Brochure": 0,
                        "Catalogue": 0,
                        "Total": 0,
                        "Status": "Review",
                        "Remarks":
                            "Missing or invalid official INVT product URL.",
                    }

                    results = save_result(
                        results,
                        result_row,
                    )

                    continue

                if (
                    SKIP_COMPLETED_PRODUCTS
                    and product_is_complete(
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
                        "Competitor": company,
                        "Product Name": product_name,
                        "Datasheet": counts["Datasheet"],
                        "Manual": counts["Manual"],
                        "Brochure": counts["Brochure"],
                        "Catalogue": counts["Catalogue"],
                        "Total": counts["Total"],
                        "Status": status,
                        "Remarks": remarks,
                    }

                except Exception as error:
                    log_error(
                        f"{product_name} | "
                        f"{product_url} | "
                        f"{error}"
                    )

                    result_row = {
                        "Competitor": company,
                        "Product Name": product_name,
                        "Datasheet": 0,
                        "Manual": 0,
                        "Brochure": 0,
                        "Catalogue": 0,
                        "Total": 0,
                        "Status": "Error",
                        "Remarks": str(error)[:2000],
                    }

                results = save_result(
                    results,
                    result_row,
                )

                print()
                print("FINAL RESULT")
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

                if result_row["Remarks"]:
                    print(
                        f"  Remarks:   "
                        f"{result_row['Remarks']}"
                    )

                if position < total_products:
                    time.sleep(
                        PRODUCT_DELAY_SECONDS
                    )

        finally:
            browser.close()

    print()
    print("=" * 72)
    print("RUN FINISHED")
    print("=" * 72)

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
