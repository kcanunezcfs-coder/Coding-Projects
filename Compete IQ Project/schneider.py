import os
import re
import json
import time
import hashlib
from pathlib import Path
from urllib.parse import urljoin, urlparse, unquote, parse_qs

import pandas as pd
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


# ============================================================
# SCHNEIDER ELECTRIC DOCUMENT SCRAPER
# ============================================================
#
# This version is built specifically around Schneider Electric's
# current Documents UI:
#
#   Product page
#       -> Documents tab
#       -> Document Type filters
#       -> filter one type at a time
#       -> read the filtered document cards
#       -> open/click the real Schneider Download control
#       -> save to Datasheet / Manual / Brochure / Catalogue
#
# It deliberately DOES NOT treat Schneider's internal
# /download/download-api/... URLs as downloadable documents.
#
# ============================================================


# ============================================================
# SETTINGS
# ============================================================

SCRIPT_DIR = Path(__file__).resolve().parent

INPUT_FILE = SCRIPT_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR = "Schneider Electric"

# EXACT folder requested by the user.
OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)

COMPETITOR_FOLDER = "Schneider Electric"

RESULTS_FILE = SCRIPT_DIR / "schneider_checkbox_results.xlsx"
ERROR_LOG = SCRIPT_DIR / "schneider_checkbox_errors.log"
DEBUG_FOLDER = SCRIPT_DIR / "schneider_checkbox_debug"

# Test the first 5 Schneider products first.
# Change to None after validation.
TEST_LIMIT = None

# Optional exact single-product test:
# ONLY_PRODUCT = "Altivar 610"
ONLY_PRODUCT = None

# Keep browser visible while validating.
HEADLESS = False

# Keep False during initial testing.
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
DOWNLOAD_TIMEOUT_MS = 12000
PRODUCT_DELAY_SECONDS = 2

MAX_RESULT_PAGES = 20
MAX_NO_PROGRESS_ROUNDS = 2

# If the public Schneider document page loads but Schneider still
# blocks the binary PDF/ZIP, retain that public HTML document page.
SAVE_HTML_FALLBACK = False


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
# SCHNEIDER "DOCUMENT TYPE" FILTERS
# ============================================================
#
# The left-hand Schneider filter contains labels like:
#
#   Brochure (1)
#   Catalog (3)
#   Instruction sheet (11)
#
# We let SCHNEIDER classify the documents for us by clicking those
# filters instead of guessing from random URLs.
#
# ============================================================

SCHNEIDER_FILTERS = {
    "Datasheet": [
        "Product datasheet",
        "Product data sheet",
        "Technical datasheet",
        "Technical data sheet",
        "Data sheet",
        "Datasheet",
        "Technical data",
        "Specifications",
        "Specification sheet",
    ],

    "Manual": [
        "Instruction sheet",
        "Instruction bulletin",
        "Instruction guide",
        "User guide",
        "User manual",
        "Installation guide",
        "Installation manual",
        "Programming guide",
        "Programming manual",
        "Operating guide",
        "Operating manual",
        "Operation guide",
        "Operation manual",
        "Communication guide",
        "Communication manual",
        "Service guide",
        "Service manual",
        "Application guide",
        "Application manual",
        "Quick start guide",
        "Quick guide",
        "Getting started",
        "Commissioning guide",
        "Maintenance guide",
        "Maintenance manual",
        "Hardware manual",
        "Technical guide",
        "Reference manual",
    ],

    "Brochure": [
        "Brochure",
        "Product brochure",
        "Leaflet",
        "Flyer",
    ],

    "Catalogue": [
        "Catalog",
        "Catalogue",
        "Product catalog",
        "Product catalogue",
        "eCatalog",
        "eCatalogue",
    ],
}

# Explicitly excluded Schneider document types.
# These may appear in the same Document Type checkbox list but are NOT part
# of the user's requested Datasheet / Manual / Brochure / Catalogue folders.
SCHNEIDER_IGNORE_TYPES = {
    "cad",
    "circularity profile",
    "customer success story",
    "environmental disclosure",
    "environmental data",
    "certificate",
    "certificates",
    "certification",
    "declaration of conformity",
    "software",
    "firmware",
    "software & firmware",
    "solutions",
    "sustainability",
    "technical drawing",
    "drawing",
    "white paper",
    "whitepaper",
    "faq",
    "video",
}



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
    ".html",
    ".htm",
}


# ============================================================
# BASIC HELPERS
# ============================================================

def clean_name(value):
    value = str(value).strip()
    value = re.sub(r'[<>:"/\\|?*]', "_", value)
    return value.rstrip(". ")


def normalize_space(value):
    return re.sub(
        r"\s+",
        " ",
        str(value or "")
    ).strip()


def log_error(message):
    timestamp = time.strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    with open(
        ERROR_LOG,
        "a",
        encoding="utf-8"
    ) as file:
        file.write(
            f"[{timestamp}] {message}\n"
        )


def ensure_directories():
    OUTPUT_ROOT.mkdir(
        parents=True,
        exist_ok=True
    )

    (
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
    ).mkdir(
        parents=True,
        exist_ok=True
    )

    DEBUG_FOLDER.mkdir(
        parents=True,
        exist_ok=True
    )


# ============================================================
# RESULTS
# ============================================================

def load_results():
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
                df[column] = ""

        return df[
            RESULT_COLUMNS
        ]

    except Exception:
        return pd.DataFrame(
            columns=RESULT_COLUMNS
        )


def save_result(
    results_df,
    result_row
):
    company = str(
        result_row[
            "Competitor"
        ]
    )

    product = str(
        result_row[
            "Product Name"
        ]
    )

    if not results_df.empty:
        results_df = results_df[
            ~(
                (
                    results_df[
                        "Competitor"
                    ].astype(str)
                    == company
                )
                &
                (
                    results_df[
                        "Product Name"
                    ].astype(str)
                    == product
                )
            )
        ]

    results_df = pd.concat(
        [
            results_df,
            pd.DataFrame(
                [result_row]
            )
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
            f"{RESULTS_FILE.name} is open in Excel. "
            "Close it before running the scraper."
        )

    return results_df


def product_is_complete(
    results_df,
    company,
    product
):
    if results_df.empty:
        return False

    rows = results_df[
        (
            results_df[
                "Competitor"
            ].astype(str)
            == str(company)
        )
        &
        (
            results_df[
                "Product Name"
            ].astype(str)
            == str(product)
        )
    ]

    if rows.empty:
        return False

    return (
        str(
            rows.iloc[-1][
                "Status"
            ]
        ).strip().lower()
        == "complete"
    )


# ============================================================
# PRODUCT FOLDERS + MANIFEST
# ============================================================

def create_product_folders(
    product_name
):
    base_folder = (
        OUTPUT_ROOT
        / COMPETITOR_FOLDER
        / clean_name(
            product_name
        )
    )

    base_folder.mkdir(
        parents=True,
        exist_ok=True
    )

    folders = {}

    for category in [
        "Datasheet",
        "Manual",
        "Brochure",
        "Catalogue",
    ]:
        folder = (
            base_folder
            / category
        )

        folder.mkdir(
            parents=True,
            exist_ok=True
        )

        folders[
            category
        ] = folder

    return base_folder, folders


def manifest_path(
    base_folder
):
    return (
        base_folder
        / "_schneider_manifest.json"
    )


def load_manifest(
    base_folder
):
    path = manifest_path(
        base_folder
    )

    if not path.exists():
        return {}

    try:
        data = json.loads(
            path.read_text(
                encoding="utf-8"
            )
        )

        if isinstance(
            data,
            dict
        ):
            return data

    except Exception:
        pass

    return {}


def save_manifest(
    base_folder,
    manifest
):
    path = manifest_path(
        base_folder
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
            ensure_ascii=False
        ),
        encoding="utf-8"
    )

    os.replace(
        temporary,
        path
    )


def next_file_number(
    folder,
    product_name,
    category
):
    pattern = re.compile(
        rf"^{re.escape(clean_name(product_name))}_"
        rf"{re.escape(category)} "
        rf"(\d+)$",
        re.IGNORECASE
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
            default=0
        )
        + 1
    )


# ============================================================
# COOKIE / DOCUMENT TAB
# ============================================================

def dismiss_cookie_banner(
    page
):
    selectors = [
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Accept cookies")',
        'button:has-text("Allow all")',
        'button:has-text("I agree")',
        'button:has-text("Accept")',
    ]

    for selector in selectors:
        try:
            button = page.locator(
                selector
            )

            if (
                button.count()
                and
                button.first.is_visible()
            ):
                button.first.click(
                    force=True,
                    timeout=2500
                )

                page.wait_for_timeout(
                    500
                )

                break

        except Exception:
            pass


def open_documents_tab(
    page,
    product_url
):
    clean_url = (
        str(product_url)
        .split("#")[0]
    )

    page.goto(
        clean_url
        + "#documents",
        wait_until="domcontentloaded",
        timeout=PAGE_TIMEOUT_MS
    )

    page.wait_for_timeout(
        3000
    )

    dismiss_cookie_banner(
        page
    )

    selectors = [
        '[role="tab"]:has-text("Documents")',
        'a:has-text("Documents")',
        'button:has-text("Documents")',
        '[role="tab"]:has-text("Product Documentation")',
        'a:has-text("Product Documentation")',
        'button:has-text("Product Documentation")',
    ]

    clicked = False

    for selector in selectors:
        try:
            items = page.locator(
                selector
            )

            for index in range(
                min(
                    items.count(),
                    10
                )
            ):
                item = items.nth(
                    index
                )

                if not item.is_visible():
                    continue

                text = normalize_space(
                    item.inner_text()
                ).lower()

                if (
                    text == "documents"
                    or
                    "product documentation"
                    in text
                ):
                    item.click(
                        force=True,
                        timeout=3500
                    )

                    page.wait_for_timeout(
                        2200
                    )

                    clicked = True
                    break

            if clicked:
                break

        except Exception:
            continue

    # Trigger lazy document rendering.
    for _ in range(10):
        page.mouse.wheel(
            0,
            650
        )

        page.wait_for_timeout(
            220
        )

    page.wait_for_timeout(
        1200
    )


# ============================================================
# "SHOW 1-20 OF 57 RESULTS"
# ============================================================

RESULT_RANGE_PATTERN = re.compile(
    r"Show\s+"
    r"(\d+)"
    r"\s*[–—-]\s*"
    r"(\d+)"
    r"\s+of\s+"
    r"(\d+)"
    r"\s+Results",
    re.IGNORECASE
)


def get_result_range(
    page
):
    try:
        text = page.locator(
            "body"
        ).inner_text(
            timeout=5000
        )

    except Exception:
        return None

    match = RESULT_RANGE_PATTERN.search(
        text
    )

    if not match:
        return None

    return tuple(
        int(
            value
        )
        for value
        in match.groups()
    )


def wait_for_result_total(
    page,
    expected_total,
    timeout_seconds=12
):
    deadline = (
        time.time()
        + timeout_seconds
    )

    last_range = None

    while (
        time.time()
        < deadline
    ):
        current = get_result_range(
            page
        )

        if current:
            last_range = current

            if (
                expected_total is None
                or
                current[2]
                == expected_total
            ):
                return current

        page.wait_for_timeout(
            400
        )

    return last_range


# ============================================================
# DOCUMENT TYPE FILTER PANEL
# ============================================================

def get_document_type_panel(
    page
):
    try:
        headings = page.get_by_text(
            "Document Type",
            exact=True
        )

        for index in range(
            headings.count()
        ):
            heading = headings.nth(
                index
            )

            try:
                # It may be partly outside the panel's scroll viewport.
                heading.scroll_into_view_if_needed(
                    timeout=3000
                )
            except Exception:
                pass

            try:
                panel = heading.locator(
                    "xpath=ancestor::*[.//input[@type='checkbox']][1]"
                )

                if panel.count():
                    return panel.first

            except Exception:
                continue

    except Exception:
        pass

    # Fallback to whole page.
    return page.locator(
        "body"
    )


def locate_document_type_filter(
    page,
    filter_name
):
    """
    Returns:
        (text_locator, checkbox_locator, expected_count)

    Example Schneider text:
        Instruction sheet (11)
        Catalog (3)
        Brochure (1)
    """

    panel = get_document_type_panel(
        page
    )

    pattern = re.compile(
        rf"^{re.escape(filter_name)}"
        rf"\s*\((\d+)\)\s*$",
        re.IGNORECASE
    )

    try:
        matches = panel.get_by_text(
            pattern
        )

    except Exception:
        return None, None, None

    for index in range(
        matches.count()
    ):
        item = matches.nth(
            index
        )

        try:
            item.scroll_into_view_if_needed(
                timeout=5000
            )
        except Exception:
            pass

        try:
            text = normalize_space(
                item.inner_text()
            )
        except Exception:
            text = ""

        count_match = pattern.match(
            text
        )

        expected = (
            int(
                count_match.group(1)
            )
            if count_match
            else None
        )

        # Find a checkbox associated with this row.
        checkbox = None

        try:
            row = item.locator(
                "xpath=ancestor-or-self::*[self::label or .//input[@type='checkbox']][1]"
            )

            inputs = row.locator(
                'input[type="checkbox"]'
            )

            if inputs.count():
                checkbox = inputs.first

        except Exception:
            checkbox = None

        return (
            item,
            checkbox,
            expected
        )

    return None, None, None


def apply_document_type_filter(
    page,
    filter_name
):
    item, checkbox, expected = (
        locate_document_type_filter(
            page,
            filter_name
        )
    )

    if item is None:
        return False, None

    if expected == 0:
        return False, 0

    try:
        if (
            checkbox is not None
            and
            checkbox.count()
        ):
            try:
                if checkbox.is_checked():
                    return True, expected
            except Exception:
                pass

            checkbox.click(
                force=True,
                timeout=4000
            )

        else:
            item.click(
                force=True,
                timeout=4000
            )

    except Exception:
        try:
            item.evaluate(
                "el => el.click()"
            )
        except Exception:
            return False, expected

    page.wait_for_timeout(
        1800
    )

    wait_for_result_total(
        page,
        expected
    )

    # Scroll document cards into view.
    try:
        first_download = page.locator(
            'button:has-text("Download"), '
            'a:has-text("Download"), '
            '[role="button"]:has-text("Download")'
        ).first

        first_download.scroll_into_view_if_needed(
            timeout=5000
        )

    except Exception:
        pass

    page.wait_for_timeout(
        700
    )

    return True, expected



def normalize_document_type_name(value):
    value = normalize_space(
        value
    )

    value = re.sub(
        r"\s*\(\d+\)\s*$",
        "",
        value
    )

    return value.strip()


def classify_schneider_document_type(type_name):
    """
    Map Schneider's OWN Document Type checkbox label to one of the four
    requested folders.

    We intentionally do not classify arbitrary card text here. Schneider's
    checkbox label is the source of truth.
    """

    clean = normalize_document_type_name(
        type_name
    )

    folded = clean.casefold()

    if folded in SCHNEIDER_IGNORE_TYPES:
        return None

    for category, names in (
        SCHNEIDER_FILTERS.items()
    ):
        for name in names:
            if (
                folded
                ==
                normalize_document_type_name(
                    name
                ).casefold()
            ):
                return category

    return None


def discover_document_type_filters(page):
    """
    Discover every visible Schneider Document Type checkbox and its count.

    Returns:
        [
            {
                "name": "Instruction sheet",
                "count": 11,
                "category": "Manual",
            },
            ...
        ]

    This lets Schneider filter the documents BEFORE the scraper reads cards.
    """

    open_panel = get_document_type_panel(
        page
    )

    discovered = {}

    # Primary path: labels/text ending in "(number)" inside Document Type.
    try:
        candidates = open_panel.locator(
            "label, "
            "[role='checkbox'], "
            "li, "
            "div"
        )

        for index in range(
            min(
                candidates.count(),
                5000
            )
        ):
            item = candidates.nth(
                index
            )

            try:
                text_value = normalize_space(
                    item.inner_text(
                        timeout=250
                    )
                )
            except Exception:
                continue

            match = re.fullmatch(
                r"(.+?)\s*\((\d+)\)",
                text_value
            )

            if not match:
                continue

            name = normalize_space(
                match.group(1)
            )

            count = int(
                match.group(2)
            )

            # Keep the smallest/cleanest entry for a given type.
            if (
                not name
                or
                len(name) > 120
            ):
                continue

            category = classify_schneider_document_type(
                name
            )

            key = name.casefold()

            if key not in discovered:
                discovered[
                    key
                ] = {
                    "name":
                        name,

                    "count":
                        count,

                    "category":
                        category,
                }

    except Exception:
        pass

    # Fallback: use page text around the Document Type heading.
    if not discovered:
        try:
            panel_text = open_panel.inner_text(
                timeout=3000
            )

            for match in re.finditer(
                r"(?m)^\s*(.+?)\s*\((\d+)\)\s*$",
                panel_text
            ):
                name = normalize_space(
                    match.group(1)
                )

                count = int(
                    match.group(2)
                )

                if (
                    not name
                    or
                    len(name) > 120
                ):
                    continue

                discovered[
                    name.casefold()
                ] = {
                    "name":
                        name,

                    "count":
                        count,

                    "category":
                        classify_schneider_document_type(
                            name
                        ),
                }

        except Exception:
            pass

    # Sort requested types first, then alphabetically.
    values = list(
        discovered.values()
    )

    values.sort(
        key=lambda item: (
            item[
                "category"
            ] is None,
            (
                item[
                    "category"
                ]
                or
                ""
            ),
            item[
                "name"
            ].casefold(),
        )
    )

    return values


# ============================================================
# DOCUMENT CARDS
# ============================================================

def get_card_text(
    button
):
    """
    Find the smallest surrounding container that looks like one
    Schneider document card.
    """

    try:
        return button.evaluate(
            """
            el => {
                function downloadCount(node) {
                    return Array
                        .from(
                            node.querySelectorAll(
                                'button,a,[role="button"]'
                            )
                        )
                        .filter(
                            x =>
                                /download/i.test(
                                    (
                                        x.innerText
                                        ||
                                        x.textContent
                                        ||
                                        x.getAttribute('aria-label')
                                        ||
                                        ''
                                    )
                                )
                        )
                        .length;
                }

                let node = el;
                let best = null;

                for (
                    let i = 0;
                    i < 10 && node;
                    i++,
                    node = node.parentElement
                ) {
                    const text =
                        (
                            node.innerText
                            || ''
                        )
                        .trim();

                    if (
                        !text
                        ||
                        text.length > 4000
                    ) {
                        continue;
                    }

                    const metadata =
                        /\\b(pdf|zip|docx?|xlsx?|updated date|language|instruction sheet|user guide|manual|catalog|catalogue|brochure|datasheet|data sheet|guide)\\b/i
                        .test(text);

                    if (
                        downloadCount(node) === 1
                        &&
                        metadata
                    ) {
                        best = text;

                        if (
                            /\\b(pdf|zip|docx?|xlsx?|updated date|language)\\b/i
                            .test(text)
                        ) {
                            return text;
                        }
                    }
                }

                return best;
            }
            """
        )

    except Exception:
        return None


def extract_document_reference(
    card_text
):
    """
    Schneider cards expose document references such as:
        JPS87440
        JPT42330
        EAV64387
        DIA2ED2140702EN
    """

    lines = [
        normalize_space(
            line
        )
        for line
        in str(
            card_text
        ).splitlines()
        if normalize_space(
            line
        )
    ]

    candidates = []

    for line in lines:
        if not (
            5
            <= len(line)
            <= 70
        ):
            continue

        if " " in line:
            continue

        if not re.fullmatch(
            r"[A-Za-z0-9_.-]+",
            line
        ):
            continue

        if not re.search(
            r"[A-Za-z]",
            line
        ):
            continue

        if not re.search(
            r"\d",
            line
        ):
            continue

        candidates.append(
            line
        )

    if not candidates:
        return None

    candidates.sort(
        key=lambda value: (
            0
            if value.upper()
            == value
            else 1,
            len(value)
        )
    )

    return candidates[0]


def get_visible_document_cards(
    page
):
    controls = page.locator(
        'button:has-text("Download"), '
        'a:has-text("Download"), '
        '[role="button"]:has-text("Download")'
    )

    cards = []
    seen = set()

    for index in range(
        controls.count()
    ):
        control = controls.nth(
            index
        )

        try:
            if not control.is_visible():
                continue

        except Exception:
            continue

        card_text = get_card_text(
            control
        )

        if not card_text:
            continue

        reference = extract_document_reference(
            card_text
        )

        identity_source = (
            reference
            if reference
            else normalize_space(
                card_text
            )
        )

        identity = hashlib.sha1(
            identity_source.lower().encode(
                "utf-8"
            )
        ).hexdigest()

        if identity in seen:
            continue

        seen.add(
            identity
        )

        cards.append({
            "control":
                control,

            "text":
                normalize_space(
                    card_text
                ),

            "reference":
                reference,

            "identity":
                identity,
        })

    return cards


# ============================================================
# SCHNEIDER DOCUMENT DETAIL URL
# ============================================================

def locale_prefix(
    url
):
    try:
        parts = [
            part
            for part
            in urlparse(
                url
            ).path.split("/")
            if part
        ]

        if (
            len(parts)
            >= 2
            and
            len(parts[0])
            <= 3
            and
            len(parts[1])
            <= 3
        ):
            return (
                "/"
                + parts[0]
                + "/"
                + parts[1]
            )

    except Exception:
        pass

    return "/ph/en"


def document_detail_url(
    product_url,
    reference
):
    if not reference:
        return None

    return (
        "https://www.se.com"
        + locale_prefix(
            product_url
        )
        + "/download/document/"
        + reference
        + "/"
    )


# ============================================================
# DOWNLOAD HELPERS
# ============================================================

def extract_real_file_url(
    url
):
    if not url:
        return None

    # Chrome PDF viewer:
    # chrome-extension://.../?file=https://...
    if url.startswith(
        "chrome-extension://"
    ):
        try:
            query = parse_qs(
                urlparse(
                    url
                ).query
            )

            values = query.get(
                "file"
            )

            if values:
                return unquote(
                    values[0]
                )

        except Exception:
            return None

    return url


def fetch_binary(
    context,
    url,
    referer=""
):
    url = extract_real_file_url(
        url
    )

    if not url:
        return None

    if url.startswith(
        (
            "blob:",
            "chrome://",
            "chrome-extension://",
            "about:"
        )
    ):
        return None

    if (
        "/download/download-api/"
        in url.lower()
    ):
        return None

    headers = {
        "Accept":
            "application/pdf,"
            "application/zip,"
            "application/octet-stream,"
            "application/msword,"
            "application/vnd.openxmlformats-officedocument,"
            "*/*",

        "Accept-Language":
            "en-US,en;q=0.9",
    }

    if referer:
        headers[
            "Referer"
        ] = referer

    try:
        response = context.request.get(
            url,
            headers=headers,
            timeout=120000,
            fail_on_status_code=False,
            max_redirects=10
        )

    except Exception:
        return None

    if response.status >= 400:
        return None

    final_url = response.url
    lower_final = final_url.lower()

    if (
        "idp.se.com"
        in lower_final
        or
        "/samlp/"
        in lower_final
    ):
        return None

    content_type = (
        response.headers
        .get(
            "content-type",
            ""
        )
        .lower()
    )

    try:
        body = response.body()

    except Exception:
        return None

    if not body:
        return None

    if "text/html" in content_type:
        return None

    filename = None

    disposition = (
        response.headers
        .get(
            "content-disposition",
            ""
        )
    )

    match = re.search(
        r'filename\*?='
        r'(?:UTF-8\'\')?'
        r'["\']?'
        r'([^"\';]+)',
        disposition,
        re.IGNORECASE
    )

    if match:
        filename = unquote(
            match.group(1)
        ).strip()

    if not filename:
        filename = unquote(
            os.path.basename(
                urlparse(
                    final_url
                ).path
            )
        )

    return (
        body,
        filename,
        final_url
    )


def direct_file_links(
    page
):
    results = []

    links = page.locator(
        "a[href]"
    )

    for index in range(
        links.count()
    ):
        try:
            href = links.nth(
                index
            ).get_attribute(
                "href"
            )

            if not href:
                continue

            full_url = urljoin(
                page.url,
                href
            )

            lower = full_url.lower()

            if (
                "/download/download-api/"
                in lower
            ):
                continue

            extension = os.path.splitext(
                urlparse(
                    full_url
                ).path
            )[1].lower()

            if (
                "download.se.com/files"
                in lower
                or
                "download.schneider-electric.com/files"
                in lower
                or
                (
                    "ckm-content.se.com"
                    in lower
                    and
                    "/document/download/"
                    in lower
                )
                or
                "iportal.se.com"
                in lower
                or
                extension
                in FILE_EXTENSIONS
            ):
                results.append(
                    full_url
                )

        except Exception:
            continue

    return list(
        dict.fromkeys(
            results
        )
    )


def popup_candidate_urls(
    opened_page
):
    candidates = []

    try:
        candidates.append(
            opened_page.url
        )
    except Exception:
        pass

    try:
        resources = opened_page.evaluate(
            """
            () => performance
                .getEntriesByType('resource')
                .map(entry => entry.name)
            """
        )

        for resource in resources:
            lower = str(
                resource
            ).lower()

            if (
                ".pdf"
                in lower
                or
                ".zip"
                in lower
                or
                "download.se.com"
                in lower
                or
                "download.schneider-electric.com"
                in lower
                or
                "ckm-content.se.com"
                in lower
                or
                "iportal.se.com"
                in lower
            ):
                candidates.append(
                    resource
                )

    except Exception:
        pass

    return list(
        dict.fromkeys(
            candidates
        )
    )


def download_from_detail_page(
    context,
    detail_url
):
    page = context.new_page()

    try:
        page.goto(
            detail_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS
        )

        page.wait_for_timeout(
            2200
        )

        dismiss_cookie_banner(
            page
        )

        lower_url = page.url.lower()

        if (
            "idp.se.com"
            in lower_url
            or
            "/samlp/"
            in lower_url
        ):
            return (
                "restricted",
                None,
                None,
                page.url
            )

        try:
            body_text = page.locator(
                "body"
            ).inner_text(
                timeout=5000
            ).lower()

        except Exception:
            body_text = ""

        if (
            "create an account or log in"
            in body_text
            or
            "create an account or login"
            in body_text
        ):
            return (
                "restricted",
                None,
                None,
                page.url
            )

        # 1) Direct file URLs already present in rendered page.
        for file_url in direct_file_links(
            page
        ):
            fetched = fetch_binary(
                context,
                file_url,
                referer=page.url
            )

            if fetched:
                body, filename, resolved = (
                    fetched
                )

                return (
                    "binary",
                    body,
                    filename,
                    resolved
                )

        # 2) Real Download controls.
        selectors = [
            'a:has-text("Download")',
            'button:has-text("Download")',
            '[role="button"]:has-text("Download")',
            '[aria-label*="download" i]',
            '[title*="download" i]',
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
                    20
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

                # Normal browser download first.
                try:
                    with page.expect_download(
                        timeout=6500
                    ) as download_info:
                        control.click(
                            force=True,
                            timeout=5000
                        )

                    download = (
                        download_info.value
                    )

                    try:
                        failure = download.failure()
                    except Exception:
                        failure = None

                    if not failure:
                        temp_path = (
                            download.path()
                        )

                        if temp_path:
                            body = Path(
                                temp_path
                            ).read_bytes()

                            if body:
                                return (
                                    "binary",
                                    body,
                                    download.suggested_filename,
                                    page.url
                                )

                except PlaywrightTimeoutError:
                    # Schneider often opens PDFs inline/new tab.
                    pass

                except Exception:
                    pass

                page.wait_for_timeout(
                    2200
                )

                # PDF opened in a new tab / Chrome PDF viewer.
                new_pages = [
                    opened
                    for opened
                    in context.pages
                    if opened
                    not in before_pages
                ]

                candidate_urls = []

                for opened in new_pages:
                    try:
                        opened.wait_for_load_state(
                            "domcontentloaded",
                            timeout=8000
                        )
                    except Exception:
                        pass

                    candidate_urls.extend(
                        popup_candidate_urls(
                            opened
                        )
                    )

                # Same-tab navigation.
                if page.url != before_url:
                    candidate_urls.append(
                        page.url
                    )

                # Href on Download control.
                try:
                    href = control.get_attribute(
                        "href"
                    )

                    if href:
                        candidate = urljoin(
                            before_url,
                            href
                        )

                        if (
                            "/download/download-api/"
                            not in candidate.lower()
                        ):
                            candidate_urls.append(
                                candidate
                            )

                except Exception:
                    pass

                for candidate in list(
                    dict.fromkeys(
                        candidate_urls
                    )
                ):
                    fetched = fetch_binary(
                        context,
                        candidate,
                        referer=detail_url
                    )

                    if fetched:
                        body, filename, resolved = (
                            fetched
                        )

                        for opened in new_pages:
                            try:
                                opened.close()
                            except Exception:
                                pass

                        return (
                            "binary",
                            body,
                            filename,
                            resolved
                        )

                for opened in new_pages:
                    try:
                        opened.close()
                    except Exception:
                        pass

                # Restore document page if click changed it.
                if page.url != before_url:
                    try:
                        page.goto(
                            detail_url,
                            wait_until="domcontentloaded",
                            timeout=PAGE_TIMEOUT_MS
                        )

                        page.wait_for_timeout(
                            1200
                        )
                    except Exception:
                        pass

        if SAVE_HTML_FALLBACK:
            try:
                html = page.content().encode(
                    "utf-8"
                )

                if len(html) > 1000:
                    return (
                        "html",
                        html,
                        "Schneider_document.html",
                        page.url
                    )

            except Exception:
                pass

        return (
            "failed",
            None,
            None,
            page.url
        )

    finally:
        try:
            page.close()
        except Exception:
            pass


def click_card_download(
    context,
    product_page,
    control
):
    """
    Last-resort fallback if reference extraction failed.
    """

    before_pages = set(
        context.pages
    )

    before_url = product_page.url

    try:
        with product_page.expect_download(
            timeout=6500
        ) as download_info:
            control.click(
                force=True,
                timeout=5000
            )

        download = (
            download_info.value
        )

        temp = download.path()

        if temp:
            body = Path(
                temp
            ).read_bytes()

            if body:
                return (
                    "binary",
                    body,
                    download.suggested_filename,
                    product_page.url
                )

    except PlaywrightTimeoutError:
        pass

    except Exception:
        pass

    product_page.wait_for_timeout(
        1800
    )

    new_pages = [
        opened
        for opened
        in context.pages
        if opened
        not in before_pages
    ]

    candidates = []

    for opened in new_pages:
        candidates.extend(
            popup_candidate_urls(
                opened
            )
        )

    if (
        product_page.url
        != before_url
    ):
        candidates.append(
            product_page.url
        )

    for candidate in list(
        dict.fromkeys(
            candidates
        )
    ):
        fetched = fetch_binary(
            context,
            candidate,
            referer=before_url
        )

        if fetched:
            body, filename, resolved = (
                fetched
            )

            for opened in new_pages:
                try:
                    opened.close()
                except Exception:
                    pass

            return (
                "binary",
                body,
                filename,
                resolved
            )

    for opened in new_pages:
        try:
            opened.close()
        except Exception:
            pass

    return (
        "failed",
        None,
        None,
        product_page.url
    )


# ============================================================
# SAVE FILE
# ============================================================

def determine_extension(
    body,
    suggested_filename
):
    if suggested_filename:
        extension = os.path.splitext(
            suggested_filename
        )[1].lower()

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

    sample = (
        body[:200]
        .lstrip()
        .lower()
    )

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


def save_document(
    category,
    product_name,
    folders,
    body,
    suggested_filename
):
    number = next_file_number(
        folders[
            category
        ],
        product_name,
        category
    )

    extension = determine_extension(
        body,
        suggested_filename
    )

    filename = (
        f"{clean_name(product_name)}_"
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

    return filename


# ============================================================
# PROCESS ONE CARD
# ============================================================

def process_card(
    context,
    product_page,
    product_url,
    category,
    card,
    product_name,
    base_folder,
    folders,
    manifest
):
    reference = card[
        "reference"
    ]

    manifest_key = (
        reference
        if reference
        else card[
            "identity"
        ]
    )

    # Already saved on prior run.
    if manifest_key in manifest:
        record = manifest[
            manifest_key
        ]

        filename = record.get(
            "filename"
        )

        saved_category = record.get(
            "category"
        )

        if (
            filename
            and
            saved_category
            in folders
        ):
            existing = (
                folders[
                    saved_category
                ]
                / filename
            )

            if existing.exists():
                return (
                    "existing",
                    filename
                )

    result = (
        "failed",
        None,
        None,
        product_page.url
    )

    detail_url = None

    if reference:
        detail_url = (
            document_detail_url(
                product_url,
                reference
            )
        )

        result = download_from_detail_page(
            context,
            detail_url
        )

    # Last resort: click card button directly.
    if result[0] == "failed":
        result = click_card_download(
            context,
            product_page,
            card[
                "control"
            ]
        )

    status, body, suggested, resolved = (
        result
    )

    if status == "restricted":
        return (
            "restricted",
            None
        )

    if (
        status
        not in {
            "binary",
            "html"
        }
        or
        not body
    ):
        return (
            "failed",
            None
        )

    filename = save_document(
        category,
        product_name,
        folders,
        body,
        suggested
    )

    manifest[
        manifest_key
    ] = {
        "category":
            category,

        "filename":
            filename,

        "reference":
            reference,

        "filter":
            category,

        "detail_url":
            detail_url,

        "resolved_url":
            resolved,

        "html_fallback":
            status == "html",

        "card_text":
            card[
                "text"
            ],
    }

    save_manifest(
        base_folder,
        manifest
    )

    if status == "html":
        return (
            "html_fallback",
            filename
        )

    return (
        "downloaded",
        filename
    )


# ============================================================
# NEXT RESULTS PAGE
# ============================================================

def find_next_results_control(
    page,
    next_page_number
):
    selectors = [
        'button[aria-label*="next" i]',
        'a[aria-label*="next" i]',
        'button[title*="next" i]',
        'a[title*="next" i]',
        'button:has-text("Next")',
        'a:has-text("Next")',
        'button:has-text("›")',
        'a:has-text("›")',
        'button:has-text("»")',
        'a:has-text("»")',
    ]

    for selector in selectors:
        try:
            items = page.locator(
                selector
            )

            for index in range(
                min(
                    items.count(),
                    10
                )
            ):
                item = items.nth(
                    index
                )

                if not item.is_visible():
                    continue

                if (
                    item.get_attribute(
                        "disabled"
                    )
                    is not None
                ):
                    continue

                if (
                    item.get_attribute(
                        "aria-disabled"
                    )
                    == "true"
                ):
                    continue

                return item

        except Exception:
            continue

    # Numeric page fallback.
    try:
        numeric = page.get_by_text(
            str(
                next_page_number
            ),
            exact=True
        )

        for index in range(
            min(
                numeric.count(),
                10
            )
        ):
            item = numeric.nth(
                index
            )

            if item.is_visible():
                return item

    except Exception:
        pass

    return None


def go_to_next_results(
    page,
    old_range,
    next_page_number
):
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
            800
        )

    except Exception:
        pass

    control = find_next_results_control(
        page,
        next_page_number
    )

    if control is None:
        return None

    try:
        control.click(
            force=True,
            timeout=5000
        )

    except Exception:
        return None

    deadline = (
        time.time()
        + 12
    )

    while (
        time.time()
        < deadline
    ):
        page.wait_for_timeout(
            400
        )

        new_range = get_result_range(
            page
        )

        if (
            new_range
            and
            new_range
            != old_range
        ):
            return new_range

    return None


# ============================================================
# PROCESS ONE FILTER TYPE
# ============================================================

def process_filter_type(
    page,
    context,
    product_url,
    product_name,
    base_folder,
    folders,
    manifest,
    category,
    filter_name
):
    """
    Reload Documents tab for each filter so previous Schneider filters
    never leak into the next document type.
    """

    open_documents_tab(
        page,
        product_url
    )

    applied, expected = (
        apply_document_type_filter(
            page,
            filter_name
        )
    )

    if not applied:
        return {
            "filter":
                filter_name,

            "expected":
                0
                if expected == 0
                else None,

            "processed":
                0,

            "available":
                0,

            "downloaded":
                0,

            "existing":
                0,

            "html":
                0,

            "restricted":
                0,

            "failed":
                0,

            "pagination_problem":
                False,

            "present":
                False,
        }

    current_range = get_result_range(
        page
    )

    print()
    print(
        f"  FILTER: {filter_name}"
    )

    print(
        f"  Schneider count: {expected}"
    )

    if current_range:
        print(
            "  Results shown: "
            f"{current_range[0]}-"
            f"{current_range[1]}/"
            f"{current_range[2]}"
        )

    seen = set()

    totals = {
        "downloaded":
            0,

        "existing":
            0,

        "html":
            0,

        "restricted":
            0,

        "failed":
            0,
    }

    pagination_problem = False
    no_progress = 0

    for result_page_number in range(
        1,
        MAX_RESULT_PAGES + 1
    ):
        cards = get_visible_document_cards(
            page
        )

        new_cards = []

        for card in cards:
            if (
                card[
                    "identity"
                ]
                in seen
            ):
                continue

            seen.add(
                card[
                    "identity"
                ]
            )

            new_cards.append(
                card
            )

        print(
            f"  Visible new cards: "
            f"{len(new_cards)}"
        )

        for card in new_cards:
            reference = (
                card[
                    "reference"
                ]
                or
                "no-reference"
            )

            print(
                f"    {reference}"
            )

            try:
                status, filename = process_card(
                    context=context,
                    product_page=page,
                    product_url=product_url,
                    category=category,
                    card=card,
                    product_name=product_name,
                    base_folder=base_folder,
                    folders=folders,
                    manifest=manifest
                )

            except Exception as error:
                log_error(
                    f"{product_name} | "
                    f"{filter_name} | "
                    f"{reference} | "
                    f"{error}"
                )

                status = "failed"
                filename = None

            if status == "downloaded":
                totals[
                    "downloaded"
                ] += 1

                print(
                    f"      SAVED: "
                    f"{filename}"
                )

            elif status == "existing":
                totals[
                    "existing"
                ] += 1

                print(
                    f"      EXISTS: "
                    f"{filename}"
                )

            elif status == "html_fallback":
                totals[
                    "html"
                ] += 1

                print(
                    f"      HTML FALLBACK: "
                    f"{filename}"
                )

            elif status == "restricted":
                totals[
                    "restricted"
                ] += 1

                print(
                    "      SKIPPED: "
                    "Schneider login required"
                )

            else:
                totals[
                    "failed"
                ] += 1

                print(
                    "      DOWNLOAD FAILED"
                )

        if new_cards:
            no_progress = 0

        else:
            no_progress += 1

        current_range = get_result_range(
            page
        )

        if (
            current_range
            and
            current_range[1]
            >= current_range[2]
        ):
            break

        if (
            expected is not None
            and
            len(seen)
            >= expected
        ):
            break

        if (
            no_progress
            >= MAX_NO_PROGRESS_ROUNDS
        ):
            pagination_problem = True
            break

        new_range = go_to_next_results(
            page,
            current_range,
            result_page_number
            + 1
        )

        if new_range is None:
            if (
                current_range
                and
                current_range[1]
                < current_range[2]
            ):
                pagination_problem = True

            break

        print(
            "  Next results: "
            f"{new_range[0]}-"
            f"{new_range[1]}/"
            f"{new_range[2]}"
        )

        page.wait_for_timeout(
            900
        )

    available = (
        totals[
            "downloaded"
        ]
        + totals[
            "existing"
        ]
        + totals[
            "html"
        ]
    )

    return {
        "filter":
            filter_name,

        "expected":
            expected,

        "processed":
            len(
                seen
            ),

        "available":
            available,

        "downloaded":
            totals[
                "downloaded"
            ],

        "existing":
            totals[
                "existing"
            ],

        "html":
            totals[
                "html"
            ],

        "restricted":
            totals[
                "restricted"
            ],

        "failed":
            totals[
                "failed"
            ],

        "pagination_problem":
            pagination_problem,

        "present":
            True,
    }


# ============================================================
# DEBUG REPORT
# ============================================================

def write_debug_report(
    product_name,
    filter_results
):
    path = (
        DEBUG_FOLDER
        / (
            clean_name(
                product_name
            )
            + "_filters.txt"
        )
    )

    lines = [
        f"PRODUCT: {product_name}",
        "",
    ]

    for category, results in filter_results.items():
        lines.append(
            f"===== {category.upper()} ====="
        )

        for result in results:
            lines.append(
                " | ".join(
                    [
                        f"Filter={result['filter']}",
                        f"Present={result['present']}",
                        f"Expected={result['expected']}",
                        f"Processed={result['processed']}",
                        f"Available={result['available']}",
                        f"Downloaded={result['downloaded']}",
                        f"Existing={result['existing']}",
                        f"HTML={result['html']}",
                        f"Restricted={result['restricted']}",
                        f"Failed={result['failed']}",
                        f"PaginationProblem={result['pagination_problem']}",
                    ]
                )
            )

        lines.append(
            ""
        )

    path.write_text(
        "\n".join(
            lines
        ),
        encoding="utf-8"
    )


# ============================================================
# PROCESS ONE PRODUCT
# ============================================================

def process_product(
    browser,
    product_name,
    product_url
):
    base_folder, folders = (
        create_product_folders(
            product_name
        )
    )

    manifest = load_manifest(
        base_folder
    )

    context = browser.new_context(
        accept_downloads=True,
        viewport={
            "width": 1500,
            "height": 1000,
        },
        locale="en-US",
    )

    page = context.new_page()

    filter_results = {
        "Datasheet": [],
        "Manual": [],
        "Brochure": [],
        "Catalogue": [],
    }

    discovered_filters = []

    try:
        # First pass: let the actual Schneider page tell us exactly which
        # Document Type checkboxes exist for this product.
        open_documents_tab(
            page,
            product_url
        )

        discovered_filters = (
            discover_document_type_filters(
                page
            )
        )

        print()
        print(
            "  SCHNEIDER DOCUMENT TYPE CHECKBOXES"
        )

        if discovered_filters:
            for item in discovered_filters:
                marker = (
                    item[
                        "category"
                    ]
                    if item[
                        "category"
                    ]
                    else
                    "IGNORED"
                )

                print(
                    f"    {item['name']} "
                    f"({item['count']}) "
                    f"-> {marker}"
                )

        else:
            print(
                "    No Document Type checkboxes detected."
            )

        # Only click Schneider checkboxes that map to the four requested
        # categories. Everything else stays unchecked/ignored.
        requested_filters = [
            item
            for item
            in discovered_filters
            if (
                item[
                    "category"
                ]
                in filter_results
                and
                item[
                    "count"
                ] > 0
            )
        ]

        for item in requested_filters:
            category = item[
                "category"
            ]

            filter_name = item[
                "name"
            ]

            print()
            print(
                "=" * 68
            )

            print(
                f"CATEGORY: {category}"
            )

            print(
                f"CHECKBOX: "
                f"{filter_name} "
                f"({item['count']})"
            )

            print(
                "=" * 68
            )

            result = process_filter_type(
                page=page,
                context=context,
                product_url=product_url,
                product_name=product_name,
                base_folder=base_folder,
                folders=folders,
                manifest=manifest,
                category=category,
                filter_name=filter_name
            )

            # Use the count we discovered directly from Schneider if the
            # apply step was unable to re-read it after page refresh.
            if (
                result[
                    "expected"
                ]
                is None
            ):
                result[
                    "expected"
                ] = item[
                    "count"
                ]

            filter_results[
                category
            ].append(
                result
            )

            if result[
                "present"
            ]:
                print(
                    f"  RESULT: "
                    f"{result['available']}"
                    f"/{result['expected']} "
                    f"saved/existing for "
                    f"{filter_name}"
                )

    finally:
        context.close()

    write_debug_report(
        product_name,
        filter_results
    )

    category_totals = {
        category:
            sum(
                result[
                    "available"
                ]
                for result
                in results
            )
        for category, results
        in filter_results.items()
    }

    remarks = []

    any_filter_present = False

    requested_discovered = [
        item
        for item
        in discovered_filters
        if item[
            "category"
        ]
        in filter_results
    ]

    for category, results in (
        filter_results.items()
    ):
        for result in results:
            if not result[
                "present"
            ]:
                continue

            any_filter_present = True

            expected = result[
                "expected"
            ]

            if (
                expected is not None
                and
                result[
                    "processed"
                ]
                != expected
            ):
                remarks.append(
                    f"{result['filter']}: "
                    f"Schneider checkbox shows {expected}, "
                    f"scraper inspected "
                    f"{result['processed']}"
                )

            if (
                expected is not None
                and
                result[
                    "available"
                ]
                != expected
            ):
                remarks.append(
                    f"{result['filter']}: "
                    f"{expected} expected, "
                    f"{result['available']} "
                    f"saved/existing"
                )

            if result[
                "restricted"
            ]:
                remarks.append(
                    f"{result['filter']}: "
                    f"{result['restricted']} "
                    f"require Schneider login"
                )

            if result[
                "failed"
            ]:
                remarks.append(
                    f"{result['filter']}: "
                    f"{result['failed']} "
                    f"download(s) failed"
                )

            if result[
                "pagination_problem"
            ]:
                remarks.append(
                    f"{result['filter']}: "
                    "could not reach all "
                    "Schneider result pages"
                )

    total = sum(
        category_totals.values()
    )

    if (
        discovered_filters
        and
        not requested_discovered
    ):
        remarks.append(
            "Schneider Document Type checkboxes were found, "
            "but none matched Datasheet/Manual/Brochure/Catalogue."
        )

    if not discovered_filters:
        remarks.append(
            "Schneider Document Type checkbox panel was not detected."
        )

    if (
        requested_discovered
        and
        not any_filter_present
    ):
        remarks.append(
            "Requested Schneider checkbox types were discovered "
            "but could not be applied."
        )

    if total == 0:
        remarks.append(
            "No requested documents were saved."
        )

    status = (
        "Complete"
        if (
            total > 0
            and
            not remarks
        )
        else
        "Review"
    )

    return (
        category_totals,
        total,
        status,
        "; ".join(
            dict.fromkeys(
                remarks
            )
        )
    )

# ============================================================
# MAIN
# ============================================================

def main():
    ensure_directories()

    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"Could not find: "
            f"{INPUT_FILE}"
        )

    dataframe = pd.read_excel(
        INPUT_FILE
    )

    required = {
        "Competitor",
        "Product Name",
        "Link",
    }

    if not required.issubset(
        set(
            dataframe.columns
        )
    ):
        raise ValueError(
            "Asset Product List.xlsx must contain "
            "Competitor, Product Name, and Link."
        )

    target = dataframe[
        dataframe[
            "Competitor"
        ]
        .astype(str)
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
        keep="first"
    )

    if ONLY_PRODUCT:
        target = target[
            target[
                "Product Name"
            ]
            .astype(str)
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

    results_df = load_results()

    print(
        "=" * 72
    )

    print(
        "SCHNEIDER ELECTRIC CHECKBOX DOCUMENT SCRAPER"
    )

    print(
        "=" * 72
    )

    print(
        f"Schneider products detected: "
        f"{len(target)}"
    )

    print(
        f"TEST_LIMIT: "
        f"{TEST_LIMIT}"
    )

    print(
        f"Output folder: "
        f"{OUTPUT_ROOT / COMPETITOR_FOLDER}"
    )

    with sync_playwright() as playwright:
        # Disable Chrome's built-in PDF viewer so Schneider PDFs are
        # more likely to become real downloads instead of inline tabs.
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

            for position, (_, row) in (
                enumerate(
                    target.iterrows(),
                    start=1
                )
            ):
                company = normalize_space(
                    row[
                        "Competitor"
                    ]
                )

                product = normalize_space(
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
                    f"{product}"
                )

                print(
                    "#" * 72
                )

                if (
                    not product_url
                    or
                    product_url.lower()
                    == "nan"
                ):
                    result_row = {
                        "Competitor":
                            company,

                        "Product Name":
                            product,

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
                            "No Schneider product URL "
                            "in Asset Product List.xlsx.",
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
                        product
                    )
                ):
                    print(
                        "Already Complete - skipping."
                    )

                    continue

                try:
                    (
                        category_totals,
                        total,
                        status,
                        remarks
                    ) = process_product(
                        browser,
                        product,
                        product_url
                    )

                    result_row = {
                        "Competitor":
                            company,

                        "Product Name":
                            product,

                        "Datasheet":
                            category_totals[
                                "Datasheet"
                            ],

                        "Manual":
                            category_totals[
                                "Manual"
                            ],

                        "Brochure":
                            category_totals[
                                "Brochure"
                            ],

                        "Catalogue":
                            category_totals[
                                "Catalogue"
                            ],

                        "Total":
                            total,

                        "Status":
                            status,

                        "Remarks":
                            remarks,
                    }

                except Exception as error:
                    log_error(
                        f"{product} | "
                        f"{product_url} | "
                        f"{error}"
                    )

                    result_row = {
                        "Competitor":
                            company,

                        "Product Name":
                            product,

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
                            ),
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
