import os
import re
import json
import time
import mimetypes
from collections import OrderedDict
from datetime import datetime
from urllib.parse import urljoin, urlparse, unquote

import pandas as pd
import requests
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright


# ============================================================
# SETTINGS
# ============================================================

FILE_NAME = "Asset Product List.xlsx"

TARGET_COMPETITOR = "Danfoss"

OUTPUT_FOLDER = "Downloaded_Documents"
RESULTS_FILE = "danfoss_scraping_results.xlsx"
ERROR_LOG = "danfoss_scraping_errors.log"
DEBUG_FOLDER = "danfoss_scraper_debug"

# Start with 5 products. After you verify the output, change to None.
TEST_LIMIT = 5

# Optional: test one exact product name only.
# Example:
# ONLY_PRODUCT = "VLT AutomationDrive FC 301 / FC 302"
ONLY_PRODUCT = None

# Leave False while validating Danfoss.
SKIP_COMPLETED_PRODUCTS = False

HEADLESS = False

PAGE_LOAD_RETRIES = 3
PAGE_WAIT_MS = 1800
PRODUCT_DELAY_SECONDS = 2
DOWNLOAD_DELAY_SECONDS = 0.25

MAX_SCROLL_STEPS = 25
MAX_PAGINATION_STEPS = 20
MAX_EXTRA_DOCUMENT_PAGES = 8

# Stop trying pagination after this many successful page/control clicks
# add ZERO new target documents.
MAX_EMPTY_PAGINATION_ROUNDS = 2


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
# DANFOSS DOCUMENT CLASSIFICATION
# ============================================================

# IMPORTANT:
# We intentionally keep different/similar documents.
# We only remove an EXACT duplicate URL.

DATASHEET_TERMS = [
    "datasheet",
    "data sheet",
    "fact sheet",
    "factsheet",
    "technical data sheet",
    "technical datasheet",
]

BROCHURE_TERMS = [
    "brochure",
    "product brochure",
    "leaflet",
    "flyer",
]

CATALOGUE_TERMS = [
    "catalogue",
    "catalog",
    "product catalogue",
    "product catalog",
    "selection guide",
]

MANUAL_TERMS = [
    "manual",
    "user manual",
    "operating manual",
    "operation manual",
    "instruction manual",
    "hardware manual",
    "firmware manual",
    "service manual",

    # Danfoss commonly uses these document names.
    "operating guide",
    "operation guide",
    "programming guide",
    "design guide",
    "installation guide",
    "application guide",
    "service guide",
    "user guide",
    "quick guide",

    "installation instruction",
    "installation instructions",
    "operating instruction",
    "operating instructions",
    "instruction guide",
]


DOCUMENT_EXTENSIONS = {
    ".pdf",
    ".html",
    ".htm",
    ".zip",
    ".exe",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".txt",
    ".csv",
    ".xml",
    ".json",
}


# ============================================================
# GENERAL HELPERS
# ============================================================

def clean_name(name):
    name = str(name).strip()
    name = re.sub(r'[<>:"/\\|?*]', "_", name)
    return name.rstrip(". ")


def log_error(message):
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with open(
        ERROR_LOG,
        "a",
        encoding="utf-8"
    ) as file:
        file.write(f"[{stamp}] {message}\n")


def ensure_debug_folder():
    os.makedirs(
        DEBUG_FOLDER,
        exist_ok=True
    )


def normalize_space(text):
    return re.sub(
        r"\s+",
        " ",
        str(text or "")
    ).strip()


def strip_fragment(url):
    if not url:
        return url

    parsed = urlparse(url)

    return parsed._replace(
        fragment=""
    ).geturl()


def classify_danfoss_document(text):
    """
    Convert Danfoss terminology into the four folders requested:
      Datasheet / Manual / Brochure / Catalogue
    """

    searchable = normalize_space(text).lower()

    if any(
        term in searchable
        for term in DATASHEET_TERMS
    ):
        return "Datasheet"

    if any(
        term in searchable
        for term in BROCHURE_TERMS
    ):
        return "Brochure"

    # Do this BEFORE Manual because "Selection guide"
    # is a catalogue-type document for this project.
    if any(
        term in searchable
        for term in CATALOGUE_TERMS
    ):
        return "Catalogue"

    if any(
        term in searchable
        for term in MANUAL_TERMS
    ):
        return "Manual"

    return None


def looks_like_document_url(url):
    if not url:
        return False

    lower = str(url).lower()

    path = urlparse(
        lower
    ).path

    extension = os.path.splitext(
        path
    )[1]

    if "assets.danfoss.com" in lower:
        return True

    if extension in DOCUMENT_EXTENSIONS:
        return True

    if "/documents/" in lower:
        return True

    if "/document/" in lower:
        return True

    if "download" in lower:
        return True

    return False


def document_key(document):
    """
    Exact URL is the identity.
    Similar documents are intentionally NOT deduplicated.
    """
    return str(
        document.get("url") or ""
    ).strip()


# ============================================================
# SIMPLE RESULTS XLSX
# ============================================================

def load_results():
    if not os.path.exists(
        RESULTS_FILE
    ):
        return pd.DataFrame(
            columns=RESULT_COLUMNS
        )

    try:
        df = pd.read_excel(
            RESULTS_FILE
        )

        for column in RESULT_COLUMNS:
            if column not in df.columns:
                df[column] = ""

        return df[
            RESULT_COLUMNS
        ]

    except Exception as error:
        log_error(
            f"Could not read results file: {error}"
        )

        return pd.DataFrame(
            columns=RESULT_COLUMNS
        )


def save_result(
    results_df,
    row
):
    company = str(
        row["Competitor"]
    )

    product_name = str(
        row["Product Name"]
    )

    if not results_df.empty:
        results_df = results_df[
            ~(
                (
                    results_df["Competitor"].astype(str)
                    == company
                )
                &
                (
                    results_df["Product Name"].astype(str)
                    == product_name
                )
            )
        ]

    results_df = pd.concat(
        [
            results_df,
            pd.DataFrame([row])
        ],
        ignore_index=True
    )

    try:
        results_df.to_excel(
            RESULTS_FILE,
            index=False
        )

    except PermissionError:
        raise RuntimeError(
            f"{RESULTS_FILE} is open in Excel. "
            f"Close it before running the scraper."
        )

    return results_df


def product_is_complete(
    results_df,
    company,
    product_name
):
    if results_df.empty:
        return False

    matches = results_df[
        (
            results_df["Competitor"].astype(str)
            == str(company)
        )
        &
        (
            results_df["Product Name"].astype(str)
            == str(product_name)
        )
    ]

    if matches.empty:
        return False

    return (
        str(
            matches.iloc[-1]["Status"]
        )
        .strip()
        .lower()
        == "complete"
    )


# ============================================================
# PRODUCT FOLDERS + MANIFEST
# ============================================================

def product_base_folder(
    company,
    product_name
):
    return os.path.join(
        OUTPUT_FOLDER,
        clean_name(company),
        clean_name(product_name)
    )


def create_product_folders(
    company,
    product_name
):
    base = product_base_folder(
        company,
        product_name
    )

    folders = {}

    for category in [
        "Datasheet",
        "Manual",
        "Brochure",
        "Catalogue"
    ]:
        path = os.path.join(
            base,
            category
        )

        os.makedirs(
            path,
            exist_ok=True
        )

        folders[category] = path

    return base, folders


def manifest_path(
    base_folder
):
    return os.path.join(
        base_folder,
        "_danfoss_document_manifest.json"
    )


def load_manifest(
    base_folder
):
    path = manifest_path(
        base_folder
    )

    if not os.path.exists(path):
        return {
            "Datasheet": {},
            "Manual": {},
            "Brochure": {},
            "Catalogue": {},
        }

    try:
        with open(
            path,
            "r",
            encoding="utf-8"
        ) as file:
            data = json.load(file)

        for category in [
            "Datasheet",
            "Manual",
            "Brochure",
            "Catalogue"
        ]:
            data.setdefault(
                category,
                {}
            )

        return data

    except Exception:
        return {
            "Datasheet": {},
            "Manual": {},
            "Brochure": {},
            "Catalogue": {},
        }


def save_manifest(
    base_folder,
    manifest
):
    with open(
        manifest_path(base_folder),
        "w",
        encoding="utf-8"
    ) as file:
        json.dump(
            manifest,
            file,
            indent=2,
            ensure_ascii=False
        )


def next_available_number(
    folder,
    product_name,
    category
):
    pattern = re.compile(
        rf"^{re.escape(clean_name(product_name))}_"
        rf"{re.escape(category)} (\d+)$",
        re.IGNORECASE
    )

    numbers = []

    if os.path.isdir(folder):
        for filename in os.listdir(
            folder
        ):
            path = os.path.join(
                folder,
                filename
            )

            if not os.path.isfile(path):
                continue

            stem = os.path.splitext(
                filename
            )[0]

            match = pattern.match(
                stem
            )

            if match:
                numbers.append(
                    int(
                        match.group(1)
                    )
                )

    return max(
        numbers,
        default=0
    ) + 1


# ============================================================
# FILE TYPE + DOWNLOAD HELPERS
# ============================================================

def determine_extension(
    response,
    extension_hint=None
):
    content_type = (
        response.headers
        .get("Content-Type", "")
        .split(";")[0]
        .strip()
        .lower()
    )

    content_disposition = (
        response.headers
        .get(
            "Content-Disposition",
            ""
        )
    )

    match = re.search(
        r'filename\*?=(?:UTF-8\'\')?["\']?([^"\';]+)',
        content_disposition,
        flags=re.IGNORECASE
    )

    if match:
        filename = unquote(
            match.group(1)
        ).strip()

        extension = os.path.splitext(
            filename
        )[1]

        if extension:
            return extension.lower()

    url_extension = os.path.splitext(
        urlparse(
            response.url
        ).path
    )[1].lower()

    if url_extension in DOCUMENT_EXTENSIONS:
        return url_extension

    mapping = {
        "application/pdf":
            ".pdf",

        "text/html":
            ".html",

        "text/plain":
            ".txt",

        "application/zip":
            ".zip",

        "application/x-zip-compressed":
            ".zip",

        "application/x-msdownload":
            ".exe",

        "application/vnd.microsoft.portable-executable":
            ".exe",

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

        "application/json":
            ".json",

        "application/xml":
            ".xml",

        "text/xml":
            ".xml",
    }

    if content_type in mapping:
        return mapping[
            content_type
        ]

    if content_type:
        guessed = mimetypes.guess_extension(
            content_type
        )

        if guessed:
            return guessed

    if extension_hint:
        hint = (
            str(extension_hint)
            .strip()
            .lower()
        )

        if hint:
            if not hint.startswith("."):
                hint = "." + hint

            return hint

    return ".bin"


def find_embedded_download_url(
    html,
    current_url
):
    """
    Some links first return an HTML launch/download page.
    Look inside for the real file.
    """

    soup = BeautifulSoup(
        html,
        "html.parser"
    )

    candidates = []

    for meta in soup.find_all(
        "meta"
    ):
        if (
            str(
                meta.get(
                    "http-equiv",
                    ""
                )
            ).lower()
            == "refresh"
        ):
            content = meta.get(
                "content",
                ""
            )

            match = re.search(
                r'url\s*=\s*(.+)',
                content,
                re.IGNORECASE
            )

            if match:
                candidates.append(
                    urljoin(
                        current_url,
                        match.group(1)
                        .strip()
                        .strip("'\"")
                    )
                )

    for tag_name, attribute in [
        ("iframe", "src"),
        ("embed", "src"),
        ("object", "data"),
        ("a", "href"),
    ]:
        for tag in soup.find_all(
            tag_name
        ):
            value = tag.get(
                attribute
            )

            if value:
                candidates.append(
                    urljoin(
                        current_url,
                        value
                    )
                )

    patterns = [
        r'window\.location(?:\.href)?\s*=\s*["\']([^"\']+)["\']',
        r'location\.href\s*=\s*["\']([^"\']+)["\']',
        r'location\.replace\(["\']([^"\']+)["\']\)',
        r'window\.open\(["\']([^"\']+)["\']',
    ]

    for pattern in patterns:
        for match in re.findall(
            pattern,
            html,
            re.IGNORECASE
        ):
            candidates.append(
                urljoin(
                    current_url,
                    match
                )
            )

    cleaned = []
    seen = set()

    for candidate in candidates:
        candidate = (
            candidate
            .replace(
                "&amp;",
                "&"
            )
            .strip()
        )

        if not candidate:
            continue

        if candidate.startswith(
            "javascript:"
        ):
            continue

        if candidate.startswith(
            "mailto:"
        ):
            continue

        if candidate == current_url:
            continue

        if candidate in seen:
            continue

        seen.add(
            candidate
        )

        cleaned.append(
            candidate
        )

    # Strong preference for actual Danfoss asset files.
    for candidate in cleaned:
        if "assets.danfoss.com" in candidate.lower():
            return candidate

    for candidate in cleaned:
        if looks_like_document_url(
            candidate
        ):
            return candidate

    return None


def download_document(
    session,
    document,
    destination_folder,
    product_name,
    category,
    base_folder,
    manifest
):
    key = document_key(
        document
    )

    category_manifest = (
        manifest.setdefault(
            category,
            {}
        )
    )

    # Already downloaded exact URL.
    if key in category_manifest:
        filename = (
            category_manifest[key]
            .get("filename")
        )

        if filename:
            path = os.path.join(
                destination_folder,
                filename
            )

            if os.path.exists(path):
                print(
                    f"    EXISTS: {filename}"
                )

                return "existing", path

    number = next_available_number(
        destination_folder,
        product_name,
        category
    )

    expected_extension = (
        str(
            document.get(
                "extension"
            )
            or ""
        )
        .strip()
        .lower()
        .replace(".", "")
    )

    current_url = document[
        "url"
    ]

    final_response = None

    for _ in range(5):
        try:
            response = session.get(
                current_url,
                timeout=120,
                allow_redirects=True
            )

            response.raise_for_status()

        except Exception as error:
            print(
                f"    DOWNLOAD FAILED: {error}"
            )

            log_error(
                f"{product_name} | "
                f"{category} | "
                f"{document.get('title')} | "
                f"{current_url} | "
                f"{error}"
            )

            return "failed", None

        final_response = response

        content_type = (
            response.headers
            .get(
                "Content-Type",
                ""
            )
            .lower()
        )

        # If it is an HTML launch/landing page but the website
        # claimed a non-HTML file, try to resolve the real file.
        if (
            "text/html"
            in content_type
            and
            expected_extension
            not in {
                "html",
                "htm"
            }
        ):
            embedded = (
                find_embedded_download_url(
                    response.text,
                    response.url
                )
            )

            if (
                embedded
                and
                embedded != current_url
            ):
                current_url = embedded
                continue

        break

    if final_response is None:
        return "failed", None

    extension = determine_extension(
        final_response,
        document.get(
            "extension"
        )
    )

    if expected_extension == "html":
        extension = ".html"

    elif expected_extension == "htm":
        extension = ".htm"

    filename = (
        f"{clean_name(product_name)}_"
        f"{category} {number}"
        f"{extension}"
    )

    filepath = os.path.join(
        destination_folder,
        filename
    )

    try:
        with open(
            filepath,
            "wb"
        ) as file:
            file.write(
                final_response.content
            )

    except Exception as error:
        print(
            f"    SAVE FAILED: {error}"
        )

        log_error(
            f"{product_name} | "
            f"{filename} | "
            f"{error}"
        )

        return "failed", None

    category_manifest[key] = {
        "filename":
            filename,

        "title":
            document.get(
                "title"
            ),

        "url":
            document.get(
                "url"
            ),
    }

    save_manifest(
        base_folder,
        manifest
    )

    print(
        f"    SAVED: {filename}"
    )

    time.sleep(
        DOWNLOAD_DELAY_SECONDS
    )

    return "downloaded", filepath


# ============================================================
# PLAYWRIGHT PAGE HELPERS
# ============================================================

def dismiss_common_overlays(
    page
):
    selectors = [
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Allow all")',
        'button:has-text("I agree")',
        'button:has-text("Agree")',
        'button:has-text("Accept")',
        '[class*="cookie" i] button:has-text("Accept")',
        '[id*="cookie" i] button:has-text("Accept")',
    ]

    for selector in selectors:
        try:
            locator = page.locator(
                selector
            )

            if (
                locator.count() > 0
                and
                locator.first.is_visible()
            ):
                locator.first.evaluate(
                    "el => el.click()"
                )

                page.wait_for_timeout(
                    700
                )

                break

        except Exception:
            pass


def slow_scroll(
    page,
    steps=MAX_SCROLL_STEPS
):
    for _ in range(
        steps
    ):
        try:
            page.mouse.wheel(
                0,
                700
            )

        except Exception:
            pass

        page.wait_for_timeout(
            300
        )


def goto_page_with_retry(
    page,
    url,
    label
):
    last_error = None

    for attempt in range(
        1,
        PAGE_LOAD_RETRIES + 1
    ):
        try:
            print(
                f"  Opening {label} "
                f"(attempt {attempt}/"
                f"{PAGE_LOAD_RETRIES})..."
            )

            page.goto(
                url,
                wait_until="domcontentloaded",
                timeout=90000
            )

            page.wait_for_timeout(
                3500
            )

            dismiss_common_overlays(
                page
            )

            return True

        except Exception as error:
            last_error = error

            print(
                f"  Page load problem: {error}"
            )

            time.sleep(
                2 * attempt
            )

    raise RuntimeError(
        f"Could not load {label}: "
        f"{last_error}"
    )


# ============================================================
# DOCUMENT LINK EXTRACTION
# ============================================================

def get_link_context(
    link
):
    try:
        return normalize_space(
            link.evaluate(
                """
                el => {
                    const selectors = [
                        'tr',
                        '[class*="document" i]',
                        '[class*="asset" i]',
                        '[class*="download" i]',
                        'article',
                        'li',
                        'section'
                    ];

                    for (const selector of selectors) {
                        const node = el.closest(selector);

                        if (node) {
                            const text =
                                (node.innerText || '')
                                .trim();

                            if (
                                text
                                && text.length < 4000
                            ) {
                                return text;
                            }
                        }
                    }

                    let node = el;

                    for (
                        let i = 0;
                        i < 4 && node;
                        i++, node = node.parentElement
                    ) {
                        const text =
                            (node.innerText || '')
                            .trim();

                        if (
                            text
                            && text.length < 2500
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


def collect_documents_from_page(
    page
):
    """
    Scan ALL rendered links. Classification uses:
      - visible link text
      - title
      - aria-label
      - URL
      - surrounding row/card/section text
    """

    documents = {
        "Datasheet": OrderedDict(),
        "Manual": OrderedDict(),
        "Brochure": OrderedDict(),
        "Catalogue": OrderedDict(),
    }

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

            full_url = urljoin(
                page.url,
                href
            )

            text = normalize_space(
                link.inner_text()
            )

            title = normalize_space(
                link.get_attribute(
                    "title"
                )
            )

            aria = normalize_space(
                link.get_attribute(
                    "aria-label"
                )
            )

            context = get_link_context(
                link
            )

            combined = normalize_space(
                " ".join(
                    [
                        text,
                        title,
                        aria,
                        context,
                        full_url,
                    ]
                )
            )

            category = (
                classify_danfoss_document(
                    combined
                )
            )

            # A document must be one of our target types.
            if category is None:
                continue

            # Prefer actual document URLs.
            # If a classified link is not itself a file/download,
            # keep it only if it is on assets.danfoss.com.
            if not looks_like_document_url(
                full_url
            ):
                continue

            parsed_path = urlparse(
                full_url
            ).path

            extension = (
                os.path.splitext(
                    parsed_path
                )[1]
                .replace(".", "")
                .lower()
            )

            if not extension:
                extension = None

            key = full_url

            documents[
                category
            ].setdefault(
                key,
                {
                    "title":
                        text
                        or title
                        or context[:200]
                        or category,

                    "url":
                        full_url,

                    "extension":
                        extension,
                }
            )

        except Exception:
            continue

    return documents


def merge_documents(
    destination,
    source
):
    for category in destination:
        for key, document in source[
            category
        ].items():
            destination[
                category
            ].setdefault(
                key,
                document
            )


def flatten_documents(
    documents
):
    return {
        category:
            list(
                items.values()
            )

        for category, items
        in documents.items()
    }


def document_url_signature(
    page
):
    """
    Used only to verify that a pager/load-more click
    actually changed the rendered document links.
    """
    try:
        return tuple(
            sorted(
                page.eval_on_selector_all(
                    "a[href]",
                    """
                    els => els
                        .map(el => el.href || '')
                        .filter(href =>
                            href.includes('assets.danfoss.com') ||
                            href.toLowerCase().includes('/documents/') ||
                            /\\.(pdf|docx?|xlsx?|pptx?|zip|html?)($|\\?)/i.test(href)
                        )
                    """
                )
            )
        )

    except Exception:
        return tuple()


# ============================================================
# DOCUMENT / DOCUMENTATION NAVIGATION
# ============================================================

def find_documentation_urls(
    page
):
    """
    Find pages such as:
      Find all documentation
      Documents and drawings
      Technical documentation
    These pages can contain more files than the product overview.
    """

    urls = OrderedDict()

    links = page.locator(
        "a[href]"
    )

    navigation_terms = [
        "find all documentation",
        "all documentation",
        "technical documentation",
        "documents and drawings",
        "documentation",
        "documents",
    ]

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

            text = normalize_space(
                link.inner_text()
            ).lower()

            title = normalize_space(
                link.get_attribute(
                    "title"
                )
            ).lower()

            aria = normalize_space(
                link.get_attribute(
                    "aria-label"
                )
            ).lower()

            combined = " ".join(
                [
                    text,
                    title,
                    aria,
                ]
            )

            if not any(
                term in combined
                for term in navigation_terms
            ):
                continue

            full_url = urljoin(
                page.url,
                href
            )

            if full_url.startswith(
                "javascript:"
            ):
                continue

            # Do not add direct asset documents as secondary pages.
            if "assets.danfoss.com" in full_url.lower():
                continue

            # Keep Danfoss/internal links and the occasional
            # linked technical-documentation page.
            urls.setdefault(
                full_url,
                full_url
            )

        except Exception:
            continue

    return list(
        urls.values()
    )[
        :MAX_EXTRA_DOCUMENT_PAGES
    ]


def click_document_tabs_and_buttons(
    page
):
    """
    Danfoss sometimes hides dynamic content behind a Documents tab/button.
    Click likely same-page controls without navigating away.
    """

    texts = [
        "Documents",
        "Documentation",
        "Find all documentation",
        "Documents and drawings",
    ]

    clicked_any = False

    for wanted in texts:
        selectors = [
            f'button:has-text("{wanted}")',
            f'[role="tab"]:has-text("{wanted}")',
            f'a[href^="#"]:has-text("{wanted}")',
        ]

        for selector in selectors:
            try:
                locator = page.locator(
                    selector
                )

                for index in range(
                    min(
                        locator.count(),
                        5
                    )
                ):
                    item = locator.nth(
                        index
                    )

                    if not item.is_visible():
                        continue

                    try:
                        item.evaluate(
                            "el => el.click()"
                        )

                        page.wait_for_timeout(
                            PAGE_WAIT_MS
                        )

                        clicked_any = True

                    except Exception:
                        continue

            except Exception:
                continue

    return clicked_any


# ============================================================
# GENERIC DANFOSS PAGINATION / LOAD-MORE
# ============================================================

def mark_pagination_candidates(
    page,
    next_page_number
):
    """
    Score controls near document/asset/pagination UI.
    A candidate is accepted later ONLY if document links change.
    """

    try:
        return page.evaluate(
            """
            (nextNumber) => {

                document
                    .querySelectorAll(
                        '[data-danfoss-pager-id]'
                    )
                    .forEach(
                        el => el.removeAttribute(
                            'data-danfoss-pager-id'
                        )
                    );

                const elements =
                    Array.from(
                        document.querySelectorAll(
                            'a, button, [role="button"], [onclick], [tabindex]'
                        )
                    );

                function visible(el) {
                    const rect =
                        el.getBoundingClientRect();

                    const style =
                        getComputedStyle(el);

                    return (
                        rect.width > 0 &&
                        rect.height > 0 &&
                        style.display !== 'none' &&
                        style.visibility !== 'hidden'
                    );
                }

                function context(el) {
                    let node = el;
                    let output = '';

                    for (
                        let i = 0;
                        i < 8 && node;
                        i++, node = node.parentElement
                    ) {
                        output +=
                            ' '
                            + (node.id || '')
                            + ' '
                            + String(
                                node.className || ''
                            );

                        const text =
                            (node.innerText || '')
                            .trim();

                        if (
                            text
                            && text.length < 1000
                        ) {
                            output +=
                                ' '
                                + text;
                        }
                    }

                    return output.toLowerCase();
                }

                const candidates = [];

                for (const el of elements) {

                    if (!visible(el)) {
                        continue;
                    }

                    if (
                        el.disabled
                        ||
                        el.getAttribute(
                            'aria-disabled'
                        ) === 'true'
                    ) {
                        continue;
                    }

                    const text =
                        (el.textContent || '')
                        .trim();

                    const lowerText =
                        text.toLowerCase();

                    const aria =
                        (
                            el.getAttribute(
                                'aria-label'
                            )
                            || ''
                        ).toLowerCase();

                    const title =
                        (
                            el.getAttribute(
                                'title'
                            )
                            || ''
                        ).toLowerCase();

                    const className =
                        String(
                            el.className || ''
                        ).toLowerCase();

                    const ctx =
                        context(el);

                    let score = 0;

                    if (
                        /^(next|next page|›|»|>)$/i
                        .test(text)
                    ) {
                        score += 30;
                    }

                    if (
                        /^(load more|show more|more results|view more)$/i
                        .test(text)
                    ) {
                        score += 30;
                    }

                    if (
                        text
                        === String(
                            nextNumber
                        )
                    ) {
                        score += 20;
                    }

                    if (
                        aria.includes('next')
                        ||
                        title.includes('next')
                    ) {
                        score += 20;
                    }

                    if (
                        className.includes(
                            'pagination'
                        )
                        ||
                        className.includes(
                            'pager'
                        )
                    ) {
                        score += 15;
                    }

                    if (
                        ctx.includes(
                            'document'
                        )
                        ||
                        ctx.includes(
                            'asset'
                        )
                    ) {
                        score += 12;
                    }

                    if (
                        ctx.includes(
                            'pagination'
                        )
                        ||
                        ctx.includes(
                            'pager'
                        )
                    ) {
                        score += 15;
                    }

                    if (
                        ctx.includes(
                            'download'
                        )
                    ) {
                        score += 7;
                    }

                    // Do not treat ordinary document-navigation controls
                    // such as "Documents (69)" as pagination.
                    const strongPager =
                        /^(next|next page|›|»|>)$/i.test(text)
                        ||
                        /^(load more|show more|more results|view more)$/i.test(text)
                        ||
                        text === String(nextNumber)
                        ||
                        aria.includes('next')
                        ||
                        title.includes('next')
                        ||
                        className.includes('pagination')
                        ||
                        className.includes('pager')
                        ||
                        ctx.includes('pagination')
                        ||
                        ctx.includes('pager');

                    if (!strongPager) {
                        continue;
                    }

                    if (score < 15) {
                        continue;
                    }

                    candidates.push({
                        el,
                        score,
                        text,
                        aria,
                        title,
                        className
                    });
                }

                candidates.sort(
                    (a, b) =>
                        b.score - a.score
                );

                return candidates
                    .slice(0, 25)
                    .map(
                        (candidate, index) => {

                            const marker =
                                'd'
                                + index;

                            candidate.el
                                .setAttribute(
                                    'data-danfoss-pager-id',
                                    marker
                                );

                            return {
                                marker,
                                score:
                                    candidate.score,

                                text:
                                    candidate.text,

                                aria:
                                    candidate.aria,

                                title:
                                    candidate.title,

                                className:
                                    candidate.className
                            };
                        }
                    );
            }
            """,
            next_page_number
        )

    except Exception:
        return []


def wait_for_document_signature_change(
    page,
    old_signature,
    timeout_seconds=7
):
    deadline = (
        time.time()
        + timeout_seconds
    )

    while time.time() < deadline:
        page.wait_for_timeout(
            400
        )

        new_signature = (
            document_url_signature(
                page
            )
        )

        if (
            new_signature
            and
            new_signature
            != old_signature
        ):
            return True

    return False


def advance_document_pagination(
    page,
    next_page_number
):
    old_signature = (
        document_url_signature(
            page
        )
    )

    try:
        page.evaluate(
            """
            window.scrollTo(
                0,
                document.body.scrollHeight
            )
            """
        )

        page.wait_for_timeout(
            500
        )

    except Exception:
        pass

    candidates = (
        mark_pagination_candidates(
            page,
            next_page_number
        )
    )

    for candidate in candidates:
        marker = candidate.get(
            "marker"
        )

        if not marker:
            continue

        locator = page.locator(
            f'[data-danfoss-pager-id="{marker}"]'
        )

        if locator.count() == 0:
            continue

        try:
            locator.first.evaluate(
                "el => el.click()"
            )

        except Exception:
            continue

        if wait_for_document_signature_change(
            page,
            old_signature
        ):
            label = (
                candidate.get("text")
                or candidate.get("aria")
                or candidate.get("title")
                or candidate.get("className")
            )

            print(
                f"    Pagination advanced using: "
                f"{label}"
            )

            return True

    return False


# ============================================================
# COLLECTION FROM ONE RENDERED PAGE
# ============================================================

def collect_rendered_page_documents(
    page,
    product_name
):
    combined = {
        "Datasheet": OrderedDict(),
        "Manual": OrderedDict(),
        "Brochure": OrderedDict(),
        "Catalogue": OrderedDict(),
    }

    # ========================================================
    # INITIAL RENDERED PAGE
    # ========================================================

    slow_scroll(
        page
    )

    merge_documents(
        combined,
        collect_documents_from_page(
            page
        )
    )

    # ========================================================
    # TRY DOCUMENT / DOCUMENTATION TABS
    # ========================================================

    if click_document_tabs_and_buttons(
        page
    ):
        slow_scroll(
            page,
            steps=10
        )

        merge_documents(
            combined,
            collect_documents_from_page(
                page
            )
        )

    # ========================================================
    # PAGINATION / LOAD MORE
    # ========================================================
    #
    # Important optimization:
    # A Danfoss page can contain controls such as "next" that
    # technically change the page UI but do not add any target
    # Datasheet/Manual/Brochure/Catalogue documents.
    #
    # We stop after MAX_EMPTY_PAGINATION_ROUNDS consecutive
    # successful pagination clicks add zero new target documents.
    # ========================================================

    empty_rounds = 0

    for page_number in range(
        1,
        MAX_PAGINATION_STEPS + 1
    ):
        before = sum(
            len(items)
            for items in combined.values()
        )

        advanced = (
            advance_document_pagination(
                page,
                page_number + 1
            )
        )

        if not advanced:
            print(
                "    No additional pagination "
                "control found."
            )
            break

        # Let newly rendered links appear.
        slow_scroll(
            page,
            steps=5
        )

        new_documents = (
            collect_documents_from_page(
                page
            )
        )

        merge_documents(
            combined,
            new_documents
        )

        after = sum(
            len(items)
            for items in combined.values()
        )

        added = (
            after - before
        )

        print(
            f"    Document collection: "
            f"{before} -> {after} "
            f"(+{added} new)"
        )

        if added == 0:
            empty_rounds += 1

            print(
                f"    No new target documents "
                f"({empty_rounds}/"
                f"{MAX_EMPTY_PAGINATION_ROUNDS})"
            )

        else:
            # Any real progress resets the counter.
            empty_rounds = 0

        if (
            empty_rounds
            >= MAX_EMPTY_PAGINATION_ROUNDS
        ):
            print(
                "    No new target documents after "
                f"{MAX_EMPTY_PAGINATION_ROUNDS} "
                "pagination attempts."
            )

            print(
                "    Stopping pagination for "
                "this page."
            )

            break

    return combined


# ============================================================
# DANFOSS PRODUCT COLLECTION
# ============================================================

def collect_danfoss_product_documents(
    browser,
    product_name,
    product_url
):
    all_documents = {
        "Datasheet": OrderedDict(),
        "Manual": OrderedDict(),
        "Brochure": OrderedDict(),
        "Catalogue": OrderedDict(),
    }

    context = browser.new_context(
        viewport={
            "width": 1440,
            "height": 1000
        }
    )

    page = context.new_page()

    base_url = strip_fragment(
        product_url
    )

    goto_page_with_retry(
        page,
        base_url,
        product_name
    )

    print(
        "  Collecting documents from "
        "the product page..."
    )

    product_documents = (
        collect_rendered_page_documents(
            page,
            product_name
        )
    )

    merge_documents(
        all_documents,
        product_documents
    )

    # Find "Find all documentation" / documentation links.
    documentation_urls = (
        find_documentation_urls(
            page
        )
    )

    # Avoid reopening the exact same page.
    documentation_urls = [
        url
        for url
        in documentation_urls
        if strip_fragment(url)
        != strip_fragment(
            page.url
        )
    ]

    print(
        f"  Extra documentation pages found: "
        f"{len(documentation_urls)}"
    )

    # Explore a limited number of relevant documentation pages.
    for number, doc_url in enumerate(
        documentation_urls,
        start=1
    ):
        extra_page = context.new_page()

        try:
            goto_page_with_retry(
                extra_page,
                doc_url,
                f"documentation page {number}"
            )

            extra_documents = (
                collect_rendered_page_documents(
                    extra_page,
                    product_name
                )
            )

            merge_documents(
                all_documents,
                extra_documents
            )

        except Exception as error:
            print(
                f"  Documentation page skipped: "
                f"{error}"
            )

        finally:
            extra_page.close()

    context.close()

    return flatten_documents(
        all_documents
    )


# ============================================================
# DEBUG
# ============================================================

def write_product_debug(
    product_name,
    documents
):
    ensure_debug_folder()

    path = os.path.join(
        DEBUG_FOLDER,
        f"{clean_name(product_name)}_documents.txt"
    )

    with open(
        path,
        "w",
        encoding="utf-8"
    ) as file:
        for category in [
            "Datasheet",
            "Manual",
            "Brochure",
            "Catalogue"
        ]:
            file.write(
                f"\n{category.upper()} "
                f"({len(documents[category])})\n"
            )

            file.write(
                "=" * 70
                + "\n"
            )

            for number, document in enumerate(
                documents[category],
                start=1
            ):
                file.write(
                    f"{number}. "
                    f"{document.get('title')}\n"
                )

                file.write(
                    f"{document.get('url')}\n\n"
                )


# ============================================================
# PROCESS ONE DANFOSS PRODUCT
# ============================================================

def process_danfoss_product(
    browser,
    session,
    company,
    product_name,
    product_url
):
    print()
    print(
        "#" * 72
    )

    print(
        f"{company} - {product_name}"
    )

    print(
        "#" * 72
    )

    base_folder, folders = (
        create_product_folders(
            company,
            product_name
        )
    )

    manifest = load_manifest(
        base_folder
    )

    documents = (
        collect_danfoss_product_documents(
            browser,
            product_name,
            product_url
        )
    )

    write_product_debug(
        product_name,
        documents
    )

    print()
    print(
        "  DOCUMENTS FOUND"
    )

    for category in [
        "Datasheet",
        "Manual",
        "Brochure",
        "Catalogue"
    ]:
        print(
            f"    {category}: "
            f"{len(documents[category])}"
        )

    stats = {}

    for category in [
        "Datasheet",
        "Manual",
        "Brochure",
        "Catalogue"
    ]:
        found_documents = (
            documents[
                category
            ]
        )

        existing = 0
        downloaded = 0
        failed = 0

        print()
        print(
            "=" * 64
        )

        print(
            f"DOWNLOADING {category.upper()} "
            f"({len(found_documents)})"
        )

        print(
            "=" * 64
        )

        for document in found_documents:
            result, _ = download_document(
                session=session,
                document=document,
                destination_folder=
                    folders[
                        category
                    ],
                product_name=
                    product_name,
                category=
                    category,
                base_folder=
                    base_folder,
                manifest=
                    manifest
            )

            if result == "existing":
                existing += 1

            elif result == "downloaded":
                downloaded += 1

            else:
                failed += 1

        stats[
            category
        ] = {
            "found":
                len(
                    found_documents
                ),

            "available":
                existing
                + downloaded,

            "failed":
                failed,
        }

    remarks = []

    total_found = sum(
        item["found"]
        for item in stats.values()
    )

    total_available = sum(
        item["available"]
        for item in stats.values()
    )

    for category, data in stats.items():
        if (
            data["available"]
            != data["found"]
        ):
            remarks.append(
                f"{category}: "
                f"{data['found']} found, "
                f"{data['available']} saved/existing"
            )

        if data["failed"] > 0:
            remarks.append(
                f"{category}: "
                f"{data['failed']} download(s) failed"
            )

    if total_found == 0:
        status = "Review"

        remarks.append(
            "No target Danfoss documents "
            "were detected."
        )

    elif remarks:
        status = "Review"

    else:
        status = "Complete"

    return (
        stats,
        status,
        "; ".join(
            remarks
        ),
        total_available
    )


# ============================================================
# MAIN
# ============================================================

def main():
    ensure_debug_folder()

    source_df = pd.read_excel(
        FILE_NAME
    )

    target_df = source_df[
        source_df[
            "Competitor"
        ]
        .astype(str)
        .str.strip()
        .str.lower()
        ==
        TARGET_COMPETITOR.lower()
    ].copy()

    if ONLY_PRODUCT:
        target_df = target_df[
            target_df[
                "Product Name"
            ]
            .astype(str)
            .str.strip()
            .str.lower()
            ==
            ONLY_PRODUCT
            .strip()
            .lower()
        ].copy()

    if TEST_LIMIT is not None:
        target_df = target_df.head(
            TEST_LIMIT
        )

    print(
        "=" * 72
    )

    print(
        "DANFOSS DOCUMENT SCRAPER"
    )

    print(
        "=" * 72
    )

    print(
        f"Danfoss products this run: "
        f"{len(target_df)}"
    )

    results_df = load_results()

    session = requests.Session()

    session.headers.update({
        "User-Agent":
            "Mozilla/5.0 "
            "(Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 "
            "(KHTML, like Gecko) "
            "Chrome/140.0 Safari/537.36",

        "Accept":
            "*/*",

        "Accept-Language":
            "en-US,en;q=0.9",
    })

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            headless=HEADLESS
        )

        total_products = len(
            target_df
        )

        for position, (_, row) in enumerate(
            target_df.iterrows(),
            start=1
        ):
            company = str(
                row[
                    "Competitor"
                ]
            ).strip()

            product_name = str(
                row[
                    "Product Name"
                ]
            ).strip()

            product_url = str(
                row[
                    "Link"
                ]
            ).strip()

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

            # Excel NaN becomes the string "nan".
            if (
                not product_url
                or
                product_url.lower()
                == "nan"
            ):
                print(
                    "No website URL - skipping."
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
                        "Review",

                    "Remarks":
                        "No product URL in Asset Product List.xlsx.",
                }

                results_df = save_result(
                    results_df,
                    result_row
                )

                continue

            if (
                SKIP_COMPLETED_PRODUCTS
                and
                product_is_complete(
                    results_df,
                    company,
                    product_name
                )
            ):
                print(
                    "Already Complete "
                    "- skipping."
                )

                continue

            try:
                (
                    stats,
                    status,
                    remarks,
                    total_available
                ) = process_danfoss_product(
                    browser=browser,
                    session=session,
                    company=company,
                    product_name=
                        product_name,
                    product_url=
                        product_url
                )

                result_row = {
                    "Competitor":
                        company,

                    "Product Name":
                        product_name,

                    "Datasheet":
                        stats[
                            "Datasheet"
                        ][
                            "available"
                        ],

                    "Manual":
                        stats[
                            "Manual"
                        ][
                            "available"
                        ],

                    "Brochure":
                        stats[
                            "Brochure"
                        ][
                            "available"
                        ],

                    "Catalogue":
                        stats[
                            "Catalogue"
                        ][
                            "available"
                        ],

                    "Total":
                        total_available,

                    "Status":
                        status,

                    "Remarks":
                        remarks,
                }

                results_df = save_result(
                    results_df,
                    result_row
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

                if remarks:
                    print(
                        f"  Remarks:   "
                        f"{remarks}"
                    )

            except Exception as error:
                print(
                    f"PRODUCT ERROR: {error}"
                )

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
                        str(error),
                }

                results_df = save_result(
                    results_df,
                    result_row
                )

            if (
                position
                < total_products
            ):
                print(
                    f"\nWaiting "
                    f"{PRODUCT_DELAY_SECONDS} "
                    f"seconds..."
                )

                time.sleep(
                    PRODUCT_DELAY_SECONDS
                )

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
        "Results:",
        os.path.abspath(
            RESULTS_FILE
        )
    )

    print(
        "Documents:",
        os.path.abspath(
            OUTPUT_FOLDER
        )
    )

    print(
        "Debug:",
        os.path.abspath(
            DEBUG_FOLDER
        )
    )


if __name__ == "__main__":
    main()
