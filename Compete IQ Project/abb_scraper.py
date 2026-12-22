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
OUTPUT_FOLDER = "Downloaded_Documents"
RESULTS_FILE = "abb_scraping_results.xlsx"
ERROR_LOG = "abb_scraping_errors.log"
DEBUG_FOLDER = "abb_scraper_debug"

# Start with the first 5 ABB products. Change to None after verification.
TEST_LIMIT = 5

# Keep False for the verification run so every ABB page is checked again.
# Existing files are still reused/skipped when possible.
SKIP_COMPLETED_PRODUCTS = False

PAGE_WAIT = 2500
PRODUCT_DELAY_SECONDS = 3
DOWNLOAD_DELAY_SECONDS = 0.4
PAGE_LOAD_RETRIES = 4
MAX_PAGINATION_STEPS = 60

TARGET_CATEGORIES = {
    "Datasheet": ["Datasheet", "Data sheet"],
    "Manual": ["Manual"],
    "Brochure": ["Brochure"],
    "Catalogue": ["Catalogue", "Catalog"],
}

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
# GENERAL HELPERS
# ============================================================

def clean_name(name):
    name = str(name).strip()
    name = re.sub(r'[<>:"/\\|?*]', "_", name)
    return name.rstrip(". ")


def log_error(message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(ERROR_LOG, "a", encoding="utf-8") as file:
        file.write(f"[{timestamp}] {message}\n")


def ensure_debug_folder():
    os.makedirs(DEBUG_FOLDER, exist_ok=True)


def normalize_kind(value):
    value = str(value or "").strip().lower()
    if value in {"catalog", "catalogue"}:
        return "Catalogue"
    if value in {"datasheet", "data sheet"}:
        return "Datasheet"
    if value == "manual":
        return "Manual"
    if value == "brochure":
        return "Brochure"
    return None


# ============================================================
# RESULTS EXCEL
# ============================================================

def load_results():
    if not os.path.exists(RESULTS_FILE):
        return pd.DataFrame(columns=RESULT_COLUMNS)

    try:
        df = pd.read_excel(RESULTS_FILE)
        for column in RESULT_COLUMNS:
            if column not in df.columns:
                df[column] = ""
        return df[RESULT_COLUMNS]
    except Exception as error:
        log_error(f"Could not load results: {error}")
        return pd.DataFrame(columns=RESULT_COLUMNS)


def save_result(results_df, result_row):
    company = str(result_row["Competitor"])
    product = str(result_row["Product Name"])

    if not results_df.empty:
        results_df = results_df[
            ~(
                (results_df["Competitor"].astype(str) == company)
                & (results_df["Product Name"].astype(str) == product)
            )
        ]

    results_df = pd.concat(
        [results_df, pd.DataFrame([result_row])],
        ignore_index=True,
    )

    try:
        results_df.to_excel(RESULTS_FILE, index=False)
    except PermissionError:
        raise RuntimeError(
            f"{RESULTS_FILE} is open in Excel. Close it before running the scraper."
        )

    return results_df


def product_is_complete(results_df, company, product_name):
    if results_df.empty:
        return False

    matches = results_df[
        (results_df["Competitor"].astype(str) == str(company))
        & (results_df["Product Name"].astype(str) == str(product_name))
    ]

    if matches.empty:
        return False

    return str(matches.iloc[-1]["Status"]).strip().lower() == "complete"


# ============================================================
# PRODUCT FOLDERS + MANIFEST
# ============================================================

def product_base_folder(company, product_name):
    return os.path.join(
        OUTPUT_FOLDER,
        clean_name(company),
        clean_name(product_name),
    )


def create_product_folders(company, product_name):
    base_folder = product_base_folder(company, product_name)
    folders = {}

    for category in TARGET_CATEGORIES:
        folder = os.path.join(base_folder, category)
        os.makedirs(folder, exist_ok=True)
        folders[category] = folder

    return base_folder, folders


def manifest_path(base_folder):
    return os.path.join(base_folder, "_document_manifest.json")


def load_manifest(base_folder):
    path = manifest_path(base_folder)

    if not os.path.exists(path):
        return {category: {} for category in TARGET_CATEGORIES}

    try:
        with open(path, "r", encoding="utf-8") as file:
            data = json.load(file)
        for category in TARGET_CATEGORIES:
            data.setdefault(category, {})
        return data
    except Exception:
        return {category: {} for category in TARGET_CATEGORIES}


def save_manifest(base_folder, manifest):
    with open(manifest_path(base_folder), "w", encoding="utf-8") as file:
        json.dump(manifest, file, indent=2, ensure_ascii=False)


def existing_numbered_file(folder, product_name, category, number):
    wanted_stem = f"{clean_name(product_name)}_{category} {number}"

    if not os.path.isdir(folder):
        return None

    for filename in os.listdir(folder):
        path = os.path.join(folder, filename)
        if not os.path.isfile(path):
            continue
        if os.path.splitext(filename)[0] == wanted_stem:
            return path

    return None


def next_available_number(folder, product_name, category):
    pattern = re.compile(
        rf"^{re.escape(clean_name(product_name))}_{re.escape(category)} (\d+)$",
        re.IGNORECASE,
    )
    numbers = []

    if os.path.isdir(folder):
        for filename in os.listdir(folder):
            stem = os.path.splitext(filename)[0]
            match = pattern.match(stem)
            if match:
                numbers.append(int(match.group(1)))

    return max(numbers, default=0) + 1


# ============================================================
# DOCUMENT IDENTITY
# ============================================================

def document_key(document):
    """
    Do not deduplicate on title alone or DocumentID alone.
    ABB may use the same base DocumentID for different language/part/revision.
    Similar documents are intentionally kept.
    """
    pieces = [
        str(document.get("document_id") or ""),
        str(document.get("document_part") or ""),
        str(document.get("language") or ""),
        str(document.get("revision") or ""),
        str(document.get("url") or ""),
    ]
    return "|".join(pieces)


# ============================================================
# DOWNLOAD HELPERS
# ============================================================

def determine_extension(response, extension_hint=None):
    content_type = (
        response.headers.get("Content-Type", "")
        .split(";")[0]
        .strip()
        .lower()
    )
    content_disposition = response.headers.get("Content-Disposition", "")

    filename_match = re.search(
        r'filename\*?=(?:UTF-8\'\')?["\']?([^"\';]+)',
        content_disposition,
        flags=re.IGNORECASE,
    )

    if filename_match:
        filename = unquote(filename_match.group(1)).strip()
        extension = os.path.splitext(filename)[1]
        if extension:
            return extension.lower()

    url_extension = os.path.splitext(urlparse(response.url).path)[1].lower()
    known_extensions = {
        ".pdf", ".html", ".htm", ".zip", ".exe", ".doc", ".docx",
        ".xls", ".xlsx", ".ppt", ".pptx", ".txt", ".csv", ".xml",
        ".json", ".jpg", ".jpeg", ".png",
    }

    if url_extension in known_extensions:
        return url_extension

    content_type_map = {
        "application/pdf": ".pdf",
        "text/html": ".html",
        "text/plain": ".txt",
        "application/zip": ".zip",
        "application/x-zip-compressed": ".zip",
        "application/x-msdownload": ".exe",
        "application/vnd.microsoft.portable-executable": ".exe",
        "application/msword": ".doc",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
        "application/vnd.ms-excel": ".xls",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
        "application/vnd.ms-powerpoint": ".ppt",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
        "application/json": ".json",
        "application/xml": ".xml",
        "text/xml": ".xml",
        "image/jpeg": ".jpg",
        "image/png": ".png",
    }

    if content_type in content_type_map:
        return content_type_map[content_type]

    if content_type:
        guessed = mimetypes.guess_extension(content_type)
        if guessed:
            return guessed

    if extension_hint:
        extension_hint = str(extension_hint).strip().lower()
        if extension_hint:
            if not extension_hint.startswith("."):
                extension_hint = "." + extension_hint
            return extension_hint

    return ".bin"


def find_embedded_download_url(html, current_url):
    soup = BeautifulSoup(html, "html.parser")
    candidates = []

    for meta in soup.find_all("meta"):
        if str(meta.get("http-equiv", "")).lower() == "refresh":
            content = meta.get("content", "")
            match = re.search(r'url\s*=\s*(.+)', content, re.IGNORECASE)
            if match:
                candidates.append(
                    urljoin(current_url, match.group(1).strip().strip("'\""))
                )

    for tag_name, attribute in [
        ("iframe", "src"),
        ("embed", "src"),
        ("object", "data"),
        ("a", "href"),
    ]:
        for tag in soup.find_all(tag_name):
            value = tag.get(attribute)
            if value:
                candidates.append(urljoin(current_url, value))

    patterns = [
        r'window\.location(?:\.href)?\s*=\s*["\']([^"\']+)["\']',
        r'location\.href\s*=\s*["\']([^"\']+)["\']',
        r'location\.replace\(["\']([^"\']+)["\']\)',
        r'window\.open\(["\']([^"\']+)["\']',
    ]

    for pattern in patterns:
        for match in re.findall(pattern, html, re.IGNORECASE):
            candidates.append(urljoin(current_url, match))

    cleaned = []
    seen = set()

    for candidate in candidates:
        candidate = candidate.replace("&amp;", "&").strip()

        if candidate.startswith("javascript:") or candidate.startswith("mailto:"):
            continue
        if candidate == current_url or candidate in seen:
            continue

        seen.add(candidate)
        cleaned.append(candidate)

    preferred_terms = [
        "library.e.abb.com", ".pdf", ".html", ".htm", ".zip", ".doc",
        ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".exe",
    ]

    for candidate in cleaned:
        lower = candidate.lower()
        if any(term in lower for term in preferred_terms):
            return candidate

    return cleaned[0] if cleaned else None


def download_document(
    session,
    document,
    destination_folder,
    product_name,
    category,
    base_folder,
    manifest,
    preferred_number=None,
):
    key = document_key(document)
    category_manifest = manifest.setdefault(category, {})

    # Exact ABB document already downloaded by this corrected scraper.
    if key in category_manifest:
        old_filename = category_manifest[key].get("filename")
        if old_filename:
            old_path = os.path.join(destination_folder, old_filename)
            if os.path.exists(old_path):
                print(f"  EXISTS: {old_filename}")
                return "existing", old_path

    # Register files produced by the user's older numbered scraper so a
    # correction run does not unnecessarily download the same first files.
    if preferred_number is not None:
        old_path = existing_numbered_file(
            destination_folder,
            product_name,
            category,
            preferred_number,
        )
        if old_path:
            filename = os.path.basename(old_path)
            category_manifest[key] = {
                "filename": filename,
                "title": document.get("title"),
                "url": document.get("url"),
            }
            save_manifest(base_folder, manifest)
            print(f"  EXISTING/REGISTERED: {filename}")
            return "existing", old_path

    number = preferred_number or next_available_number(
        destination_folder,
        product_name,
        category,
    )

    expected_extension = (
        str(document.get("extension") or "")
        .strip()
        .lower()
        .replace(".", "")
    )

    current_url = document["url"]
    final_response = None

    for _ in range(5):
        try:
            response = session.get(
                current_url,
                timeout=120,
                allow_redirects=True,
            )
            response.raise_for_status()
        except Exception as error:
            print("  DOWNLOAD FAILED:", error)
            log_error(
                f"{product_name} | {category} | {document.get('title')} | "
                f"{document.get('url')} | {error}"
            )
            return "failed", None

        final_response = response
        content_type = response.headers.get("Content-Type", "").lower()
        is_launch_page = (
            "search.abb.com/library/download" in response.url.lower()
            or "download.aspx" in response.url.lower()
        )

        if "text/html" in content_type and is_launch_page:
            embedded_url = find_embedded_download_url(
                response.text,
                response.url,
            )
            if embedded_url and embedded_url != current_url:
                current_url = embedded_url
                continue

        # ABB really can provide HTML as the document itself.
        if expected_extension in {"html", "htm"} and "text/html" in content_type:
            break

        if "text/html" not in content_type:
            break

        # Unknown HTML response: preserve it rather than discarding a document.
        break

    if final_response is None:
        return "failed", None

    extension = determine_extension(
        final_response,
        document.get("extension"),
    )

    if expected_extension == "html":
        extension = ".html"
    elif expected_extension == "htm":
        extension = ".htm"

    filename = f"{clean_name(product_name)}_{category} {number}{extension}"
    filepath = os.path.join(destination_folder, filename)

    try:
        with open(filepath, "wb") as file:
            file.write(final_response.content)
    except Exception as error:
        print("  SAVE FAILED:", error)
        log_error(f"{product_name} | {filename} | {error}")
        return "failed", None

    category_manifest[key] = {
        "filename": filename,
        "title": document.get("title"),
        "url": document.get("url"),
    }
    save_manifest(base_folder, manifest)

    print("  SAVED:", filename)
    time.sleep(DOWNLOAD_DELAY_SECONDS)
    return "downloaded", filepath


# ============================================================
# ABB DOCUMENT LIBRARY INITIALIZATION
# ============================================================

def dismiss_common_overlays(page):
    selectors = [
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Allow all")',
        'button:has-text("I agree")',
        'button:has-text("Agree")',
        '[class*="cookie" i] button:has-text("Accept")',
    ]

    for selector in selectors:
        try:
            locator = page.locator(selector)
            if locator.count() > 0 and locator.first.is_visible():
                locator.first.evaluate("el => el.click()")
                page.wait_for_timeout(600)
        except Exception:
            pass


def document_library_ready(page):
    # The hidden select was confirmed by the user's ABB HTML inspection.
    # It is the most reliable marker because it also contains hit counts.
    selectors = [
        "#dsMobileDocumentKind",
        "a.dsDocumentKind",
        "a.dsDocumentLink",
        "span.dsName[data-docdockind]",
    ]

    for selector in selectors:
        try:
            if page.locator(selector).count() > 0:
                return True
        except Exception:
            pass

    return False


def warm_up_document_library(page):
    dismiss_common_overlays(page)

    # Gradual scrolling is intentional. ABB lazy-loads this widget.
    for _ in range(35):
        if document_library_ready(page):
            return True
        try:
            page.mouse.wheel(0, 600)
        except Exception:
            pass
        page.wait_for_timeout(350)

    try:
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    except Exception:
        pass

    for _ in range(24):
        if document_library_ready(page):
            return True
        page.wait_for_timeout(500)

    return document_library_ready(page)


def dump_debug(page, product_name, reason):
    ensure_debug_folder()
    safe_product = clean_name(product_name)
    safe_reason = clean_name(reason)

    try:
        with open(
            os.path.join(DEBUG_FOLDER, f"{safe_product}_{safe_reason}.html"),
            "w",
            encoding="utf-8",
        ) as file:
            file.write(page.content())
    except Exception:
        pass

    try:
        controls = page.evaluate(
            """
            () => Array.from(document.querySelectorAll(
                'a,button,[role="button"],[onclick],[tabindex],select,option'
            )).map(el => ({
                tag: el.tagName,
                text: (el.textContent || '').trim().replace(/\\s+/g,' ').slice(0,250),
                id: el.id || '',
                className: String(el.className || ''),
                aria: el.getAttribute('aria-label') || '',
                title: el.getAttribute('title') || '',
                href: el.getAttribute('href') || '',
                value: el.getAttribute('value') || '',
                hitcount: el.getAttribute('data-hitcount') || ''
            })).filter(x => {
                const s = (
                    x.text + ' ' + x.id + ' ' + x.className + ' ' +
                    x.aria + ' ' + x.title + ' ' + x.href
                ).toLowerCase();
                return s.includes('next') || s.includes('more') ||
                       s.includes('page') || s.includes('pager') ||
                       s.includes('pagination') || s.includes('document') ||
                       s.includes('ds');
            })
            """
        )

        with open(
            os.path.join(DEBUG_FOLDER, f"{safe_product}_{safe_reason}.txt"),
            "w",
            encoding="utf-8",
        ) as file:
            for item in controls:
                file.write(json.dumps(item, ensure_ascii=False) + "\n")
    except Exception:
        pass


def goto_product(page, product_url, product_name):
    """
    Load the product and explicitly wait for ABB's document widget.
    A page load without the widget is a loading failure, NOT zero documents.
    """
    last_error = None

    for attempt in range(1, PAGE_LOAD_RETRIES + 1):
        try:
            print(
                f"  Loading product page / document library "
                f"(attempt {attempt}/{PAGE_LOAD_RETRIES})..."
            )

            try:
                page.goto(
                    product_url,
                    wait_until="domcontentloaded",
                    timeout=90000,
                )
            except Exception as first_error:
                # Some ABB loads throw protocol errors after navigation has
                # already started. Retry once with commit and then wait manually.
                last_error = first_error
                page.goto(
                    product_url,
                    wait_until="commit",
                    timeout=90000,
                )

            page.wait_for_timeout(3000)

            if warm_up_document_library(page):
                print("  ABB document library initialized.")
                return True

            last_error = RuntimeError("ABB document library did not initialize")
            print("  Document library did not appear on this attempt.")

        except Exception as error:
            last_error = error
            print("  Page/library load problem:", error)

        time.sleep(2 * attempt)

    dump_debug(page, product_name, "document_library_missing")

    raise RuntimeError(
        "ABB page could not initialize its document library after "
        f"{PAGE_LOAD_RETRIES} attempts. Last error: {last_error}"
    )


# ============================================================
# ABB FILTER / COUNT HELPERS
# ============================================================

def read_filter_options(page):
    """
    ABB's hidden #dsMobileDocumentKind select contains category names and
    data-hitcount values. Example observed in the user's page:
    Manual (10), Brochure (3), Catalogue (2), etc.
    """
    result = {}
    select = page.locator("#dsMobileDocumentKind")

    if select.count() == 0:
        return result

    options = select.locator("option")

    for index in range(options.count()):
        option = options.nth(index)
        try:
            value = option.get_attribute("value") or option.inner_text().strip()
            hitcount = option.get_attribute("data-hitcount")
            text = option.inner_text().strip()

            count = None
            if hitcount is not None and str(hitcount).strip().isdigit():
                count = int(hitcount)
            else:
                match = re.search(r"\((\d+)\)", text)
                if match:
                    count = int(match.group(1))

            if count is not None:
                result[str(value).strip()] = count
        except Exception:
            continue

    return result


def expected_target_counts(page):
    options = read_filter_options(page)
    counts = {category: 0 for category in TARGET_CATEGORIES}
    show_all_count = 0

    for name, count in options.items():
        lower = name.strip().lower()
        if lower == "show all":
            show_all_count = count
            continue

        normalized = normalize_kind(name)
        if normalized in counts:
            counts[normalized] = max(counts[normalized], count)

    # Desktop fallback if hidden select is incomplete.
    for category, variants in TARGET_CATEGORIES.items():
        if counts[category] > 0:
            continue

        for variant in variants:
            span = page.locator(
                f'a.dsDocumentKind span.dsName[data-docdockind="{variant}"]'
            )
            if span.count() == 0:
                continue

            try:
                hitcount = span.first.get_attribute("data-hitcount")
                if hitcount is not None and str(hitcount).isdigit():
                    counts[category] = int(hitcount)
                    break
            except Exception:
                pass

            try:
                text = span.first.locator("..").inner_text()
                match = re.search(r"\((\d+)\)", text)
                if match:
                    counts[category] = int(match.group(1))
                    break
            except Exception:
                pass

    return counts, show_all_count


def activate_filter(page, values):
    """
    Prefer ABB's hidden select because it avoids the overlay/click problems
    seen earlier. `values` may be one string or several aliases.
    """
    if isinstance(values, str):
        values = [values]

    select = page.locator("#dsMobileDocumentKind")

    if select.count() > 0:
        for value in values:
            try:
                option = select.locator(f'option[value="{value}"]')
                if option.count() == 0:
                    continue

                select.select_option(value=value)
                select.evaluate(
                    """
                    el => {
                        el.dispatchEvent(new Event('input', {bubbles:true}));
                        el.dispatchEvent(new Event('change', {bubbles:true}));
                    }
                    """
                )
                page.wait_for_timeout(PAGE_WAIT)
                return value
            except Exception:
                continue

    # Desktop category link fallback.
    for value in values:
        try:
            span = page.locator(
                f'a.dsDocumentKind span.dsName[data-docdockind="{value}"]'
            )
            if span.count() > 0:
                span.first.locator("..").evaluate("el => el.click()")
                page.wait_for_timeout(PAGE_WAIT)
                return value
        except Exception:
            continue

    return None


# ============================================================
# ABB DOCUMENT PARSING
# ============================================================

def collect_visible_documents(page, required_kind=None):
    locator = page.locator("a.dsDocumentLink")
    documents = []

    for index in range(locator.count()):
        link = locator.nth(index)

        try:
            href = link.get_attribute("href")
            if not href:
                continue

            kind = link.get_attribute("data-dockind")

            if required_kind is not None:
                wanted = normalize_kind(required_kind)
                found = normalize_kind(kind)
                if wanted != found:
                    continue

            title = link.get_attribute("data-doctitle") or link.inner_text().strip()

            documents.append(
                {
                    "title": title,
                    "url": href,
                    "kind": kind,
                    "extension": link.get_attribute("data-docext"),
                    "document_id": link.get_attribute("data-docid"),
                    "document_part": link.get_attribute("data-docpart"),
                    "language": link.get_attribute("data-doclng"),
                    "revision": link.get_attribute("data-docrev"),
                }
            )
        except Exception:
            continue

    return documents


def visible_signature(page, required_kind=None):
    return tuple(
        document_key(document)
        for document in collect_visible_documents(page, required_kind)
    )


# ============================================================
# ABB RESULTS-PER-PAGE OPTIMIZATION
# ============================================================

def maximize_results_per_page(page):
    """
    Some ABB variants expose a page-size dropdown. If present, select the
    largest numeric option. This is an optimization only; pagination remains
    active afterward.
    """
    selects = page.locator("select")

    for index in range(selects.count()):
        select = selects.nth(index)

        try:
            element_id = (select.get_attribute("id") or "").lower()
            if element_id == "dsmobiledocumentkind":
                continue

            outer = select.evaluate("el => el.outerHTML").lower()
            parent_text = select.evaluate(
                "el => (el.parentElement ? el.parentElement.innerText : '')"
            ).lower()
            context = outer + " " + parent_text

            if not any(
                word in context
                for word in ["page", "result", "display", "entries", "items", "show"]
            ):
                continue

            options = select.locator("option")
            numeric_options = []

            for option_index in range(options.count()):
                option = options.nth(option_index)
                text = option.inner_text().strip()
                value = option.get_attribute("value")

                match = re.fullmatch(
                    r"\s*(\d+)\s*(?:per\s*page)?\s*",
                    text,
                    re.IGNORECASE,
                )

                if match:
                    numeric_options.append((int(match.group(1)), value, text))
                elif value and re.fullmatch(r"\d+", value.strip()):
                    numeric_options.append((int(value.strip()), value, text))

            if not numeric_options:
                continue

            numeric_options.sort(reverse=True)
            largest, value, _ = numeric_options[0]

            if largest <= 20:
                continue

            if value is not None:
                select.select_option(value=value)
            else:
                select.select_option(label=str(largest))

            select.evaluate(
                """
                el => {
                    el.dispatchEvent(new Event('input', {bubbles:true}));
                    el.dispatchEvent(new Event('change', {bubbles:true}));
                }
                """
            )
            page.wait_for_timeout(2000)
            print(f"  Results-per-page increased to {largest}.")
            return True

        except Exception:
            continue

    return False


# ============================================================
# ABB PAGINATION - ONLY ACCEPT A CONTROL IF DOCUMENT IDs CHANGE
# ============================================================

def mark_pager_candidates(page, next_page_number):
    """
    Tags likely document-pagination controls. We do NOT trust a click merely
    because the element says Next. The caller accepts it only if the actual
    ABB document set changes afterward.
    """
    try:
        return page.evaluate(
            """
            (nextPageNumber) => {
                document.querySelectorAll('[data-chatgpt-pager-id]')
                    .forEach(el => el.removeAttribute('data-chatgpt-pager-id'));

                const current = new URL(location.href);
                const elements = Array.from(document.querySelectorAll(
                    'a,button,[role="button"],[onclick],[tabindex]'
                ));

                function visible(el) {
                    const r = el.getBoundingClientRect();
                    const s = getComputedStyle(el);
                    return r.width > 0 && r.height > 0 &&
                           s.display !== 'none' && s.visibility !== 'hidden';
                }

                function ancestorContext(el) {
                    let n = el;
                    let out = '';
                    for (let i = 0; i < 10 && n; i++, n = n.parentElement) {
                        out += ' ' + (n.id || '') + ' ' + String(n.className || '');
                    }
                    return out.toLowerCase();
                }

                const candidates = [];

                for (const el of elements) {
                    if (!visible(el)) continue;
                    if (el.disabled || el.getAttribute('aria-disabled') === 'true') continue;

                    const cls = String(el.className || '').toLowerCase();
                    if (cls.includes('dsdocumentlink') || cls.includes('dsdocumentkind')) {
                        continue;
                    }

                    const text = (el.textContent || '').trim();
                    const lowerText = text.toLowerCase();
                    const aria = (el.getAttribute('aria-label') || '').toLowerCase();
                    const title = (el.getAttribute('title') || '').toLowerCase();
                    const id = (el.id || '').toLowerCase();
                    const href = el.getAttribute('href') || '';
                    const ctx = ancestorContext(el);
                    const own = [lowerText, aria, title, cls, id, href.toLowerCase()].join(' ');

                    // Do not click links to another product/page.
                    if (href && !href.startsWith('#') && !href.toLowerCase().startsWith('javascript:')) {
                        try {
                            const u = new URL(href, location.href);
                            if (u.origin !== current.origin || u.pathname !== current.pathname) {
                                continue;
                            }
                        } catch (_) {}
                    }

                    let score = 0;
                    if (/^(next|next page|›|»|>)$/i.test(text)) score += 35;
                    if (/^(load more|show more|more results)$/i.test(text)) score += 35;
                    if (text === String(nextPageNumber)) score += 30;
                    if (aria.includes('next') || title.includes('next')) score += 25;
                    if (own.includes('loadmore') || own.includes('load-more')) score += 22;
                    if (own.includes('showmore') || own.includes('show-more')) score += 22;
                    if (own.includes('pagination') || own.includes('pager')) score += 18;
                    if (own.includes('next') || own.includes('right')) score += 14;
                    if (ctx.includes('pagination') || ctx.includes('pager')) score += 18;
                    if (ctx.includes('document')) score += 9;
                    if (ctx.includes('ds')) score += 6;

                    if (score < 14) continue;

                    candidates.push({el, score, text, cls, id, aria, title, href});
                }

                candidates.sort((a, b) => b.score - a.score);

                return candidates.slice(0, 40).map((item, index) => {
                    const marker = 'pager_' + index;
                    item.el.setAttribute('data-chatgpt-pager-id', marker);
                    return {
                        marker,
                        score: item.score,
                        text: item.text,
                        className: item.cls,
                        id: item.id,
                        aria: item.aria,
                        title: item.title,
                        href: item.href,
                    };
                });
            }
            """,
            next_page_number,
        )
    except Exception:
        return []


def wait_for_signature_change(page, old_signature, required_kind=None, timeout_seconds=9):
    deadline = time.time() + timeout_seconds

    while time.time() < deadline:
        page.wait_for_timeout(450)
        new_signature = visible_signature(page, required_kind)
        if new_signature and new_signature != old_signature:
            return True

    return False


def try_page_select(page, next_page_number, old_signature, required_kind=None):
    selects = page.locator("select")

    for index in range(selects.count()):
        select = selects.nth(index)

        try:
            if (select.get_attribute("id") or "").lower() == "dsmobiledocumentkind":
                continue

            html = select.evaluate("el => el.outerHTML").lower()
            parent_text = select.evaluate(
                "el => (el.parentElement ? el.parentElement.innerText : '')"
            ).lower()
            context = html + " " + parent_text

            if not any(word in context for word in ["page", "pager", "pagination"]):
                continue

            options = select.locator("option")

            for option_index in range(options.count()):
                option = options.nth(option_index)
                text = option.inner_text().strip()
                value = option.get_attribute("value")

                if text != str(next_page_number) and value != str(next_page_number):
                    continue

                if value is not None:
                    select.select_option(value=value)
                else:
                    select.select_option(label=text)

                select.evaluate(
                    """
                    el => {
                        el.dispatchEvent(new Event('input', {bubbles:true}));
                        el.dispatchEvent(new Event('change', {bubbles:true}));
                    }
                    """
                )

                if wait_for_signature_change(
                    page,
                    old_signature,
                    required_kind,
                    timeout_seconds=8,
                ):
                    print(f"  Pager advanced using page dropdown -> {next_page_number}")
                    return True

        except Exception:
            continue

    return False


def advance_pagination(page, next_page_number, required_kind=None):
    old_signature = visible_signature(page, required_kind)

    try:
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(600)
    except Exception:
        pass

    candidates = mark_pager_candidates(page, next_page_number)

    for candidate in candidates:
        marker = candidate.get("marker")
        if not marker:
            continue

        locator = page.locator(f'[data-chatgpt-pager-id="{marker}"]')
        if locator.count() == 0:
            continue

        try:
            locator.first.evaluate("el => el.click()")
        except Exception:
            continue

        if wait_for_signature_change(
            page,
            old_signature,
            required_kind,
            timeout_seconds=8,
        ):
            label = (
                candidate.get("text")
                or candidate.get("aria")
                or candidate.get("title")
                or candidate.get("className")
                or marker
            )
            print(f"  Pager advanced using: {label}")
            return True

    return try_page_select(
        page,
        next_page_number,
        old_signature,
        required_kind,
    )


def collect_paginated_documents(page, expected_count=0, required_kind=None):
    """
    Accumulate documents across pages. ABB often REPLACES the current 20 rows,
    so the DOM itself may never contain all 73 manuals at the same time.
    """
    collected = OrderedDict()
    page_number = 1

    maximize_results_per_page(page)

    for _ in range(MAX_PAGINATION_STEPS):
        page.wait_for_timeout(800)
        visible_docs = collect_visible_documents(page, required_kind)
        before = len(collected)

        for document in visible_docs:
            collected.setdefault(document_key(document), document)

        added = len(collected) - before

        print(
            f"  Page/step {page_number}: "
            f"{len(visible_docs)} visible, {added} new, "
            f"{len(collected)}/{expected_count or '?'} unique collected"
        )

        if expected_count > 0 and len(collected) >= expected_count:
            break

        if not visible_docs:
            # Give dynamic ABB content one more moment before declaring failure.
            page.wait_for_timeout(1500)
            visible_docs = collect_visible_documents(page, required_kind)
            if not visible_docs:
                break

        if not advance_pagination(
            page,
            page_number + 1,
            required_kind,
        ):
            break

        page_number += 1

    return list(collected.values())


# ============================================================
# CATEGORY COLLECTION
# ============================================================

def collect_category(page, product_name, category, variants, expected_count):
    print()
    print("=" * 65)
    print("CATEGORY:", category)
    print("=" * 65)
    print(f"  ABB reports {category}: {expected_count}")

    if expected_count == 0:
        print("  ABB does not list this category.")
        return []

    active_value = activate_filter(page, variants)

    if active_value is None:
        print(f"  Could not activate {category} filter.")
        dump_debug(page, product_name, f"{category}_filter_activation")
        return []

    # Wait for the selected category to actually render.
    for _ in range(16):
        visible = collect_visible_documents(page, category)
        if visible:
            break
        page.wait_for_timeout(500)

    documents = collect_paginated_documents(
        page,
        expected_count=expected_count,
        required_kind=category,
    )

    print(
        f"  FINAL UNIQUE COUNT: {len(documents)}/{expected_count} "
        f"{category} documents"
    )

    if len(documents) != expected_count:
        print("  *** COUNT MISMATCH - PRODUCT WILL BE MARKED REVIEW ***")
        dump_debug(page, product_name, f"{category}_pagination")

    return documents


def collect_show_all_first(page, product_name, counts, show_all_count):
    """
    Fast/accurate first pass: collect every ABB document through Show all once,
    then sort only the target categories. If a target count is still short, the
    caller falls back to that category's own filtered pagination.
    """
    result = {category: OrderedDict() for category in TARGET_CATEGORIES}

    if show_all_count <= 0:
        return result

    active = activate_filter(page, ["Show all"])
    if active is None:
        return result

    print()
    print("=" * 65)
    print(f"SHOW ALL PASS: ABB reports {show_all_count} total documents")
    print("=" * 65)

    documents = collect_paginated_documents(
        page,
        expected_count=show_all_count,
        required_kind=None,
    )

    for document in documents:
        category = normalize_kind(document.get("kind"))
        if category in result:
            result[category].setdefault(document_key(document), document)

    for category in TARGET_CATEGORIES:
        print(
            f"  {category}: {len(result[category])}/{counts.get(category, 0)} "
            f"collected during Show all"
        )

    # Debug only if the overall Show-all traversal itself was incomplete.
    if len(documents) != show_all_count:
        dump_debug(page, product_name, "show_all_pagination")

    return result


# ============================================================
# PROCESS ONE ABB PRODUCT
# ============================================================

def process_abb_product(
    browser,
    session,
    company,
    product_name,
    product_url,
):
    print()
    print("#" * 70)
    print(f"{company} - {product_name}")
    print("#" * 70)

    base_folder, folders = create_product_folders(company, product_name)
    manifest = load_manifest(base_folder)

    context = browser.new_context(
        viewport={"width": 1440, "height": 1000},
    )
    page = context.new_page()

    try:
        goto_product(page, product_url, product_name)

        counts, show_all_count = expected_target_counts(page)

        print("  ABB expected target counts:")
        for category in TARGET_CATEGORIES:
            print(f"    {category}: {counts.get(category, 0)}")

        # If the widget loaded but returned no filter/count information at all,
        # do not silently write a row of zeroes.
        if show_all_count == 0 and not any(counts.values()):
            dump_debug(page, product_name, "counts_missing")
            raise RuntimeError(
                "ABB document library appeared, but no category hit counts "
                "could be read. Refusing to record false zero counts."
            )

        collected = collect_show_all_first(
            page,
            product_name,
            counts,
            show_all_count,
        )

        # Category-specific fallback for anything Show all did not fully obtain.
        for category, variants in TARGET_CATEGORIES.items():
            expected = counts.get(category, 0)
            current = collected[category]

            if expected == 0:
                continue

            if len(current) >= expected:
                continue

            print(
                f"\n  {category} fallback required: "
                f"currently {len(current)}/{expected}"
            )

            fallback_docs = collect_category(
                page,
                product_name,
                category,
                variants,
                expected,
            )

            for document in fallback_docs:
                current.setdefault(document_key(document), document)

        stats = {}

        for category in TARGET_CATEGORIES:
            expected = counts.get(category, 0)
            documents = list(collected[category].values())

            # Do not download extras if ABB's count is smaller than a merged
            # fallback result for some reason. Keep deterministic page order.
            if expected > 0 and len(documents) > expected:
                documents = documents[:expected]

            existing_count = 0
            downloaded_count = 0
            failed_count = 0

            print(
                f"\nDownloading/checking {len(documents)} "
                f"{category} document(s)..."
            )

            for number, document in enumerate(documents, start=1):
                result, _ = download_document(
                    session=session,
                    document=document,
                    destination_folder=folders[category],
                    product_name=product_name,
                    category=category,
                    base_folder=base_folder,
                    manifest=manifest,
                    preferred_number=number,
                )

                if result == "existing":
                    existing_count += 1
                elif result == "downloaded":
                    downloaded_count += 1
                else:
                    failed_count += 1

            stats[category] = {
                "expected": expected,
                "found": len(documents),
                "available": existing_count + downloaded_count,
                "failed": failed_count,
            }

        remarks = []

        for category, data in stats.items():
            if data["found"] != data["expected"]:
                remarks.append(
                    f"{category}: ABB shows {data['expected']}, "
                    f"scraper collected {data['found']}"
                )

            if data["available"] != data["found"]:
                remarks.append(
                    f"{category}: {data['found']} collected but only "
                    f"{data['available']} saved/existing"
                )

            if data["failed"] > 0:
                remarks.append(
                    f"{category}: {data['failed']} download(s) failed"
                )

        total_expected = sum(data["expected"] for data in stats.values())
        total_available = sum(data["available"] for data in stats.values())

        if total_expected == 0:
            status = "Review"
            remarks.append("ABB returned no target documents for this product.")
        elif remarks:
            status = "Review"
        else:
            status = "Complete"

        return stats, status, "; ".join(remarks), total_available

    finally:
        context.close()


# ============================================================
# MAIN
# ============================================================

def main():
    ensure_debug_folder()

    source_df = pd.read_excel(FILE_NAME)

    abb_df = source_df[
        source_df["Competitor"]
        .astype(str)
        .str.strip()
        .str.lower()
        == "abb"
    ].copy()

    if TEST_LIMIT is not None:
        abb_df = abb_df.head(TEST_LIMIT)

    print("=" * 70)
    print("ABB DOCUMENT SCRAPER - FIXED REFERENCE BUILD")
    print("=" * 70)
    print("ABB products this run:", len(abb_df))

    results_df = load_results()

    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/140.0 Safari/537.36"
            ),
            "Accept": "*/*",
            "Accept-Language": "en-US,en;q=0.9",
        }
    )

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,
        )

        total_products = len(abb_df)

        for position, (_, row) in enumerate(abb_df.iterrows(), start=1):
            company = str(row["Competitor"]).strip()
            product_name = str(row["Product Name"]).strip()
            product_url = str(row["Link"]).strip()

            print()
            print("=" * 70)
            print(f"PRODUCT {position}/{total_products}: {product_name}")
            print("=" * 70)

            if not product_url or product_url.lower() == "nan":
                result_row = {
                    "Competitor": company,
                    "Product Name": product_name,
                    "Datasheet": "",
                    "Manual": "",
                    "Brochure": "",
                    "Catalogue": "",
                    "Total": "",
                    "Status": "Review",
                    "Remarks": "No product URL.",
                }
                results_df = save_result(results_df, result_row)
                continue

            if (
                SKIP_COMPLETED_PRODUCTS
                and product_is_complete(results_df, company, product_name)
            ):
                print("Already complete - skipping website check.")
                continue

            try:
                stats, status, remarks, total = process_abb_product(
                    browser=browser,
                    session=session,
                    company=company,
                    product_name=product_name,
                    product_url=product_url,
                )

                result_row = {
                    "Competitor": company,
                    "Product Name": product_name,
                    "Datasheet": stats["Datasheet"]["available"],
                    "Manual": stats["Manual"]["available"],
                    "Brochure": stats["Brochure"]["available"],
                    "Catalogue": stats["Catalogue"]["available"],
                    "Total": total,
                    "Status": status,
                    "Remarks": remarks,
                }

                results_df = save_result(results_df, result_row)

                print("\nFINAL RESULT")
                print("  Datasheet:", result_row["Datasheet"])
                print("  Manual:", result_row["Manual"])
                print("  Brochure:", result_row["Brochure"])
                print("  Catalogue:", result_row["Catalogue"])
                print("  Total:", result_row["Total"])
                print("  Status:", result_row["Status"])
                if remarks:
                    print("  Remarks:", remarks)

            except Exception as error:
                print("PRODUCT ERROR:", error)
                log_error(f"{product_name} | {product_url} | {error}")

                # IMPORTANT: loading failure is not the same thing as zero docs.
                # Leave counts blank so the report cannot falsely imply ABB had 0.
                result_row = {
                    "Competitor": company,
                    "Product Name": product_name,
                    "Datasheet": "",
                    "Manual": "",
                    "Brochure": "",
                    "Catalogue": "",
                    "Total": "",
                    "Status": "Error",
                    "Remarks": str(error),
                }

                results_df = save_result(results_df, result_row)

            if position < total_products:
                print(f"\nWaiting {PRODUCT_DELAY_SECONDS} seconds...")
                time.sleep(PRODUCT_DELAY_SECONDS)

        browser.close()

    print()
    print("=" * 70)
    print("RUN FINISHED")
    print("=" * 70)
    print("Results:", os.path.abspath(RESULTS_FILE))
    print("Documents:", os.path.abspath(OUTPUT_FOLDER))
    print("Debug folder:", os.path.abspath(DEBUG_FOLDER))


if __name__ == "__main__":
    main()
