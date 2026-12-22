#!/usr/bin/env python3
"""
Rockwell Automation document scraper - browser download fix
------------------------------------
Processes ALL Rockwell / Allen-Bradley rows in Asset Product List.xlsx.

Primary source:
  Rockwell product page -> Documentation tab -> publication number

Fallback:
  Official Rockwell Literature Library PDF discovery.

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\Rockwell Automation\\<Product>\\
    Datasheet\
    Manual\
    Brochure\
    Catalogue\

Local filenames:
    Datasheet 1.pdf
    Manual 1.pdf
    Brochure 1.pdf
    Catalogue 1.pdf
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
    parse_qs, parse_qsl, quote_plus, urlencode,
    unquote, urljoin, urlparse, urlunparse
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

TARGET_COMPETITORS = (
    "Rockwell Automation",
    "Rockwell (Allen-Bradley)",
)

TARGET_COMPETITOR_KEYS = {
    value.casefold()
    for value in TARGET_COMPETITORS
}

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)
COMPETITOR_FOLDER = "Rockwell Automation"

RESULTS_FILE = BASE_DIR / "rockwell_scraping_results_BROWSER_FIXED.xlsx"
ERROR_LOG = BASE_DIR / "rockwell_scraping_errors_BROWSER_FIXED.log"
DEBUG_FOLDER = BASE_DIR / "rockwell_scraper_debug_BROWSER_FIXED"

TEST_LIMIT = None          # full Rockwell list
ONLY_PRODUCT = None        # e.g. "Kinetix5500"
HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
MAX_FILE_MB = 350
MAX_SEARCH_RESULTS = 60

CATEGORIES = ("Datasheet", "Manual", "Brochure", "Catalogue")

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

LITERATURE_HOST = "literature.rockwellautomation.com"


# ============================================================
# CURRENT ROCKWELL PRODUCT MAPPINGS
# ============================================================

PRODUCT_CONFIG = {
    "Kinetix5300": {
        "aliases": ["Kinetix 5300", "Kinetix5300"],
        "product_urls": [
            "https://www.rockwellautomation.com/en-us/products/hardware/"
            "motion-control/servo-drives/kinetix-5300-servo-drives.html",
        ],
        "seed_publications": [
            ("Kinetix 5300 Single-axis EtherNet/IP Servo Drives User Manual", "2198-UM005_-EN-P"),
            ("Kinetix 5300 Drive Systems Design Guide", "KNX-RM012_-EN-P"),
            ("Kinetix 5700, 5500, 5300, 5100, and ArmorKinetix Servo Drives Specifications Technical Data", "KNX-TD003_-EN-P"),
            ("Kinetix Motion Control Selection Guide", "KNX-SG001_-EN-P"),
        ],
    },

    "Kinetix5500": {
        "aliases": ["Kinetix 5500", "Kinetix5500"],
        "product_urls": [
            "https://www.rockwellautomation.com/en-us/products/hardware/"
            "motion-control/servo-drives/kinetix-5500-servo-drives.html",
        ],
        "seed_publications": [
            ("Kinetix 5500 Servo Drives User Manual", "2198-UM001_-EN-P"),
            ("Kinetix 5500 Drive Systems Design Guide", "KNX-RM009_-EN-P"),
            ("Kinetix 5700, 5500, 5300, 5100, and ArmorKinetix Servo Drives Specifications Technical Data", "KNX-TD003_-EN-P"),
            ("Kinetix Motion Control Selection Guide", "KNX-SG001_-EN-P"),
            ("Kinetix 5500 Servo Drives Installation Instructions", "2198-IN001_-EN-P"),
        ],
    },

    "Kinetix5700": {
        "aliases": ["Kinetix 5700", "Kinetix5700"],
        "product_urls": [
            "https://www.rockwellautomation.com/en-us/products/hardware/"
            "motion-control/servo-drives/kinetix-5700-servo-drives.html",
        ],
        "seed_publications": [
            ("Kinetix 5700 Servo Drive User Manual", "2198-UM002_-EN-P"),
            ("Kinetix 5700 Drive Systems Design Guide", "KNX-RM010_-EN-P"),
            ("Kinetix 5700, 5500, 5300, 5100, and ArmorKinetix Servo Drives Specifications Technical Data", "KNX-TD003_-EN-P"),
            ("Kinetix Motion Control Selection Guide", "KNX-SG001_-EN-P"),
            ("Kinetix 5700 Safe Monitor Functions Safety Reference Manual", "2198-RM001_-EN-P"),
        ],
    },

    "PowerFlex 270 A DC Drive": {
        "aliases": [
            "PowerFlex DC",
            "PowerFlex DC Drive",
            "PowerFlex 270 A DC Drive",
            "20P21AE270RA0NNN",
        ],
        "product_urls": [
            "https://www.rockwellautomation.com/en-us/products/hardware/"
            "vfds-variable-frequency-drives/powerflex-dc.html",
            "https://www.rockwellautomation.com/en-us/products/"
            "details.20P21AE270RA0NNN.html",
        ],
        "seed_publications": [
            ("PowerFlex Digital DC Drive User Manual", "20P-UM001_-EN-P"),
            ("PowerFlex DC Drive and Field Controller Technical Data", "20P-TD001_-EN-P"),
            ("PowerFlex DC Drive Product Profile", "20P-PP001_-EN-P"),
        ],
    },
}


# ============================================================
# PUBLICATION / CATEGORY RULES
# ============================================================

PUBLICATION_TYPE_MAP = {
    "UM": "Manual",
    "RM": "Manual",
    "IN": "Manual",
    "PM": "Manual",
    "QS": "Manual",
    "GR": "Manual",
    "IG": "Manual",

    "TD": "Datasheet",
    "TS": "Datasheet",

    "PP": "Brochure",
    "BR": "Brochure",

    "SG": "Catalogue",
    "CA": "Catalogue",
}

IGNORED_PUBLICATION_TYPES = {"AT", "RN", "SR"}

MANUAL_TERMS = (
    "user manual", "reference manual", "safety reference manual",
    "design guide", "installation instructions", "installation manual",
    "operating instructions", "programming manual", "configuration manual",
    "commissioning manual", "getting started", "quick start", "manual",
)

DATASHEET_TERMS = (
    "technical data", "technical specifications", "specifications",
    "product specifications", "data sheet", "datasheet",
)

BROCHURE_TERMS = (
    "product profile", "brochure", "flyer", "product overview",
)

CATALOGUE_TERMS = (
    "selection guide", "catalogue", "catalog",
)

NON_TARGET_TERMS = (
    "application technique", "application note", "release note",
    "firmware", "software", "knowledgebase", "certificate",
    "declaration of conformity", "cad", "technical drawing",
    "migration guide", "migration profile", "security advisory",
)


# ============================================================
# HELPERS
# ============================================================

def clean_name(value: str) -> str:
    value = str(value or "").strip()
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value)
    return value.rstrip(". ")[:160]


def normalize_space(value) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def log_error(message: str) -> None:
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    with open(ERROR_LOG, "a", encoding="utf-8") as f:
        f.write(f"[{stamp}] {message}\n")


def clean_url(raw_url: str, base: str = "") -> str:
    if not raw_url:
        return ""
    value = html.unescape(str(raw_url)).strip()
    if value.lower() in {"", "nan", "none", "#", "javascript:void(0)"}:
        return ""
    try:
        url = urljoin(base, value)
        p = urlparse(url)
        if p.scheme not in {"http", "https"}:
            return ""
        return url
    except Exception:
        return ""


def canonical_url(raw_url: str) -> str:
    url = clean_url(raw_url)
    if not url:
        return ""

    p = urlparse(url)
    params = []

    for k, v in parse_qsl(p.query, keep_blank_values=True):
        lk = k.lower()
        if lk.startswith("utm_") or lk.startswith("_gl") or lk in {"gclid", "fbclid"}:
            continue
        params.append((k, v))

    return urlunparse(
        (
            p.scheme.lower(),
            p.netloc.lower(),
            p.path,
            "",
            urlencode(sorted(params)),
            "",
        )
    )


def is_rockwell_page(url: str) -> bool:
    try:
        host = (urlparse(url).hostname or "").lower()
    except Exception:
        return False
    return host == "rockwellautomation.com" or host.endswith(".rockwellautomation.com")


def is_official_literature_pdf(url: str) -> bool:
    try:
        p = urlparse(url)
        host = (p.hostname or "").lower()
        path = unquote(p.path).lower()
    except Exception:
        return False

    return (
        host == LITERATURE_HOST
        and path.endswith(".pdf")
        and "/idc/groups/literature/documents/" in path
    )


def config_for_product(product_name: str) -> dict:
    return PRODUCT_CONFIG.get(
        product_name,
        {
            "aliases": [product_name],
            "product_urls": [],
            "seed_publications": [],
        },
    )


def product_aliases(product_name: str) -> list[str]:
    return list(
        dict.fromkeys(
            normalize_space(x)
            for x in config_for_product(product_name).get("aliases", [product_name])
            if normalize_space(x)
        )
    )


def alias_regex(alias: str) -> re.Pattern:
    chunks = re.findall(r"[A-Za-z]+|\d+", alias)
    if not chunks:
        return re.compile(r"a^")

    body = r"[\s_/\-]*".join(re.escape(x) for x in chunks)
    return re.compile(
        rf"(?<![A-Za-z0-9]){body}(?![A-Za-z0-9])",
        re.IGNORECASE,
    )


def text_matches_product(product_name: str, text: str) -> bool:
    text = str(text or "")
    return any(
        alias_regex(alias).search(text)
        for alias in product_aliases(product_name)
    )


def preferred_search_term(product_name: str) -> str:
    if product_name == "PowerFlex 270 A DC Drive":
        return "PowerFlex DC"
    aliases = product_aliases(product_name)
    return aliases[0] if aliases else product_name


# ============================================================
# PUBLICATION HELPERS
# ============================================================

PUBLICATION_RE = re.compile(
    r"\b([A-Z0-9]+-[A-Z]{2,3}\d+[A-Z]?(?:_-EN-P|-EN-P)?)\b",
    re.IGNORECASE,
)


def publication_from_text(text: str) -> str:
    matches = PUBLICATION_RE.findall(str(text or ""))
    if not matches:
        return ""
    for m in matches:
        if "EN-P" in m.upper():
            return m.upper()
    return matches[0].upper()


def publication_type(publication: str) -> str:
    m = re.search(r"-([A-Z]{2,3})\d+", publication.upper())
    return m.group(1) if m else ""


def normalize_publication_number(publication: str) -> str:
    value = normalize_space(publication).upper().replace(" ", "")
    if not value:
        return ""

    # Convert 2198-UM005E-EN-P -> 2198-UM005_-EN-P later in candidates.
    if not value.endswith("-EN-P"):
        value += "_-EN-P"

    return value


def publication_candidates(publication: str) -> list[str]:
    pub = normalize_publication_number(publication)
    if not pub:
        return []

    ptype = publication_type(pub)
    if not ptype or ptype in IGNORED_PUBLICATION_TYPES:
        return []

    folder = ptype.lower()
    variants = [pub]

    rev = re.match(
        r"^(.+-[A-Z]{2,3}\d+)[A-Z]-EN-P$",
        pub,
        re.IGNORECASE,
    )
    if rev:
        variants.append(rev.group(1) + "_-EN-P")

    plain = re.match(
        r"^(.+-[A-Z]{2,3}\d+)-EN-P$",
        pub,
        re.IGNORECASE,
    )
    if plain:
        variants.append(plain.group(1) + "_-EN-P")

    output = []

    for variant in variants:
        filename = variant.lower() + ".pdf"
        output.append(
            "https://literature.rockwellautomation.com/"
            "idc/groups/literature/documents/"
            f"{folder}/{filename}"
        )

    return list(dict.fromkeys(output))


def classify_title(title: str) -> str | None:
    lower = normalize_space(title).lower()

    if any(x in lower for x in NON_TARGET_TERMS):
        return None
    if any(x in lower for x in MANUAL_TERMS):
        return "Manual"
    if any(x in lower for x in DATASHEET_TERMS):
        return "Datasheet"
    if any(x in lower for x in BROCHURE_TERMS):
        return "Brochure"
    if any(x in lower for x in CATALOGUE_TERMS):
        return "Catalogue"

    return None


def category_from_publication(publication: str, title: str = "") -> str | None:
    ptype = publication_type(publication)

    if ptype in PUBLICATION_TYPE_MAP:
        return PUBLICATION_TYPE_MAP[ptype]

    return classify_title(title)


# ============================================================
# DOCUMENT MODEL
# ============================================================

@dataclass
class RockwellDocument:
    title: str
    category: str
    url: str
    publication: str
    source: str
    context: str

    @property
    def identity(self) -> str:
        stable = canonical_url(self.url) or f"{self.publication}|{self.category}|{self.title}"
        return hashlib.sha1(stable.encode("utf-8")).hexdigest()


class DocumentStore:
    def __init__(self, product_name: str):
        self.product_name = product_name
        self.documents: dict[str, RockwellDocument] = {}

    def add(
        self,
        title: str,
        url: str = "",
        publication: str = "",
        source: str = "",
        context: str = "",
        category: str | None = None,
        authoritative: bool = False,
    ) -> None:
        title = normalize_space(title)
        publication = normalize_space(publication)
        context = normalize_space(context)

        target_category = (
            category
            or category_from_publication(publication, title)
            or classify_title(title)
        )

        if target_category not in CATEGORIES:
            return

        if publication_type(publication) in IGNORED_PUBLICATION_TYPES:
            return

        if not authoritative:
            if not text_matches_product(
                self.product_name,
                f"{title} {context} {publication}",
            ):
                return

        url = clean_url(url)

        if not is_official_literature_pdf(url):
            candidates = publication_candidates(publication)
            if candidates:
                url = candidates[0]

        if not is_official_literature_pdf(url):
            return

        doc = RockwellDocument(
            title=title or publication,
            category=target_category,
            url=url,
            publication=publication,
            source=source,
            context=context,
        )

        self.documents[doc.identity] = doc

    def values(self) -> list[RockwellDocument]:
        return list(self.documents.values())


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
        backoff_factor=0.7,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )

    adapter = HTTPAdapter(
        max_retries=retry,
        pool_connections=12,
        pool_maxsize=12,
    )

    session.mount("https://", adapter)

    session.headers.update(
        {
            "User-Agent":
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/140.0 Safari/537.36",
            "Accept-Language": "en-US,en;q=0.9",
        }
    )

    return session


# ============================================================
# DOCUMENTATION TAB
# ============================================================

def nearest_row_text(element) -> str:
    try:
        return normalize_space(
            element.evaluate(
                """
                el => {
                    const selectors = [
                        'tr',
                        '[role="row"]',
                        'li',
                        '[class*="row" i]',
                        '[class*="document" i]',
                        '[class*="publication" i]'
                    ];

                    for (const selector of selectors) {
                        const node = el.closest(selector);
                        if (!node) continue;

                        const text =
                            (node.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (text && text.length <= 2500) {
                            return text;
                        }
                    }

                    let node = el;

                    for (let i = 0; i < 6 && node; i++, node = node.parentElement) {
                        const text =
                            (node.innerText || '')
                            .replace(/\\s+/g, ' ')
                            .trim();

                        if (text && text.length <= 1800) {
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


def clean_row_title(row_text: str, publication: str) -> str:
    title = re.sub(
        re.escape(publication),
        " ",
        row_text,
        flags=re.IGNORECASE,
    )

    title = re.sub(
        r"\b(?:PUBLICATION|MISCELLANEOUS|MANUALS?|"
        r"TECHNICAL DATA|BROCHURES?|CATALOGS?)\b",
        " ",
        title,
        flags=re.IGNORECASE,
    )

    return normalize_space(title)


def collect_documentation_tab(
    context,
    product_name: str,
    product_url: str,
    store: DocumentStore,
) -> int:
    page = context.new_page()
    before = len(store.values())

    try:
        print(f"  Product page: {product_url}")

        response = page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(1800)

        if response is not None and response.status >= 400:
            return 0

        # Click Documentation tab
        controls = page.get_by_text(
            re.compile(r"^Documentation$", re.IGNORECASE)
        )

        for i in range(min(controls.count(), 12)):
            c = controls.nth(i)
            try:
                if not c.is_visible():
                    continue
                c.scroll_into_view_if_needed(timeout=4000)
                c.click(force=True, timeout=4000)
                page.wait_for_timeout(1200)
                break
            except Exception:
                continue

        # Trigger lazy content
        for _ in range(12):
            try:
                page.mouse.wheel(0, 650)
            except Exception:
                pass
            page.wait_for_timeout(120)

        # Parse anchors
        anchors = page.locator("a[href]")

        for i in range(min(anchors.count(), 6000)):
            a = anchors.nth(i)

            try:
                href = a.get_attribute("href")
                full_url = clean_url(href, page.url)
                row_text = nearest_row_text(a)

                try:
                    anchor_text = normalize_space(
                        a.inner_text(timeout=500)
                    )
                except Exception:
                    anchor_text = ""

                publication = publication_from_text(
                    f"{row_text} {anchor_text} {full_url}"
                )

                if not publication:
                    continue

                title = anchor_text

                if (
                    not title
                    or publication in title.upper()
                    or len(title) < 4
                ):
                    title = clean_row_title(
                        row_text,
                        publication,
                    )

                category = category_from_publication(
                    publication,
                    title,
                )

                if category not in CATEGORIES:
                    continue

                direct_url = (
                    full_url
                    if is_official_literature_pdf(full_url)
                    else ""
                )

                store.add(
                    title=title,
                    url=direct_url,
                    publication=publication,
                    source="documentation-tab",
                    context=row_text,
                    category=category,
                    authoritative=True,
                )

            except Exception:
                continue

        # Parse non-link rows
        rows = page.locator("tr, [role='row']")

        for i in range(min(rows.count(), 2500)):
            r = rows.nth(i)

            try:
                if not r.is_visible():
                    continue
                row_text = normalize_space(
                    r.inner_text(timeout=500)
                )
            except Exception:
                continue

            publication = publication_from_text(row_text)

            if not publication:
                continue

            category = category_from_publication(
                publication,
                row_text,
            )

            if category not in CATEGORIES:
                continue

            title = clean_row_title(
                row_text,
                publication,
            )

            store.add(
                title=title,
                publication=publication,
                source="documentation-tab-row",
                context=row_text,
                category=category,
                authoritative=True,
            )

    except Exception as e:
        log_error(
            f"{product_name} | {product_url} | Documentation | {e}"
        )

    finally:
        page.close()

    return len(store.values()) - before


# ============================================================
# SEED PUBLICATIONS
# ============================================================

def add_seed_publications(
    product_name: str,
    store: DocumentStore,
) -> int:
    before = len(store.values())

    for title, publication in config_for_product(product_name).get(
        "seed_publications",
        [],
    ):
        store.add(
            title=title,
            publication=publication,
            source="official-seed",
            category=category_from_publication(
                publication,
                title,
            ),
            authoritative=True,
        )

    return len(store.values()) - before


# ============================================================
# OFFICIAL SEARCH FALLBACK
# ============================================================

class LinkParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.links = []
        self.current_href = None
        self.current_text = []

    def handle_starttag(self, tag, attrs):
        if tag.lower() != "a":
            return
        data = dict(attrs)
        href = data.get("href")
        if href:
            self.current_href = href
            self.current_text = []

    def handle_data(self, data):
        if self.current_href is not None:
            self.current_text.append(data)

    def handle_endtag(self, tag):
        if tag.lower() == "a" and self.current_href is not None:
            self.links.append(
                (
                    self.current_href,
                    normalize_space(" ".join(self.current_text)),
                )
            )
            self.current_href = None
            self.current_text = []


def unwrap_ddg_redirect(raw_url: str) -> str:
    url = html.unescape(str(raw_url or ""))
    p = urlparse(url)
    q = parse_qs(p.query)

    if "uddg" in q:
        try:
            return unquote(q["uddg"][0])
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
        + quote_plus(query)
    )

    try:
        response = session.get(url, timeout=25)
        response.raise_for_status()
        root = ET.fromstring(response.content)

        out = []

        for item in root.findall(".//item"):
            link = normalize_space(item.findtext("link"))
            title = normalize_space(item.findtext("title"))
            snippet = normalize_space(item.findtext("description"))

            if link:
                out.append(
                    {
                        "url": link,
                        "title": title,
                        "snippet": snippet,
                    }
                )

        return out[:MAX_SEARCH_RESULTS]

    except Exception as e:
        log_error(f"Bing RSS | {query} | {e}")
        return []


def search_duckduckgo(
    session: requests.Session,
    query: str,
) -> list[dict]:
    url = (
        "https://html.duckduckgo.com/html/"
        "?q="
        + quote_plus(query)
    )

    try:
        response = session.get(url, timeout=25)
        response.raise_for_status()

        parser = LinkParser()
        parser.feed(response.text)

        out = []

        for href, text in parser.links:
            target = clean_url(
                unwrap_ddg_redirect(href)
            )

            if target:
                out.append(
                    {
                        "url": target,
                        "title": text,
                        "snippet": text,
                    }
                )

        return out[:MAX_SEARCH_RESULTS]

    except Exception as e:
        log_error(f"DuckDuckGo | {query} | {e}")
        return []


def search_queries(product_name: str) -> list[str]:
    term = preferred_search_term(product_name)

    site = (
        "site:literature.rockwellautomation.com/"
        "idc/groups/literature/documents"
    )

    return [
        f'{site} "{term}" "User Manual"',
        f'{site} "{term}" "Design Guide"',
        f'{site} "{term}" "Installation Instructions"',
        f'{site} "{term}" "Technical Data"',
        f'{site} "{term}" "Product Profile"',
        f'{site} "{term}" "Selection Guide"',
        f'{site} "{term}" brochure',
        f'{site} "{term}" catalog',
    ]


def collect_search_results(
    session: requests.Session,
    product_name: str,
    store: DocumentStore,
) -> dict:
    before = len(store.values())
    bing_count = 0
    ddg_count = 0

    for query in search_queries(product_name):
        bing = search_bing_rss(session, query)
        ddg = search_duckduckgo(session, query)

        bing_count += len(bing)
        ddg_count += len(ddg)

        for result in bing + ddg:
            url = clean_url(result.get("url", ""))

            if not is_official_literature_pdf(url):
                continue

            title = normalize_space(result.get("title", ""))
            snippet = normalize_space(result.get("snippet", ""))

            if not text_matches_product(
                product_name,
                f"{title} {snippet}",
            ):
                continue

            publication = publication_from_text(
                f"{title} {snippet} {url}"
            )

            category = (
                category_from_publication(
                    publication,
                    title,
                )
                or classify_title(title)
            )

            if category not in CATEGORIES:
                continue

            store.add(
                title=title,
                url=url,
                publication=publication,
                source="official-literature-search",
                context=snippet,
                category=category,
                authoritative=False,
            )

    return {
        "added": len(store.values()) - before,
        "bing_results": bing_count,
        "duckduckgo_results": ddg_count,
    }


# ============================================================
# DOWNLOAD / VALIDATION
# ============================================================

def _valid_pdf_bytes(
    body: bytes,
) -> bool:
    if not body:
        return False

    if (
        len(body)
        >
        MAX_FILE_MB
        * 1024
        * 1024
    ):
        return False

    return body.startswith(
        b"%PDF"
    )


def _browser_download_pdf(
    context,
    url: str,
) -> bytes | None:
    """
    Last-resort browser download.

    This intentionally performs the click inside the SAME BrowserContext used
    for the Rockwell product page, so browser cookies/session state are kept.
    """

    page = context.new_page()

    try:
        safe_url = html.escape(
            url,
            quote=True,
        )

        page.set_content(
            '<!doctype html>'
            '<html><body>'
            f'<a id="rockwell_pdf" href="{safe_url}">'
            'Download Rockwell PDF'
            '</a>'
            '</body></html>',
            wait_until="domcontentloaded",
        )

        try:
            with page.expect_download(
                timeout=20000,
            ) as download_info:
                page.locator(
                    "#rockwell_pdf"
                ).click(
                    force=True,
                    timeout=5000,
                )

            download = download_info.value

            try:
                failure = download.failure()
            except Exception:
                failure = None

            if failure:
                return None

            temporary = download.path()

            if not temporary:
                return None

            body = Path(
                temporary
            ).read_bytes()

            if _valid_pdf_bytes(
                body
            ):
                return body

        except PlaywrightTimeoutError:
            pass

        except PlaywrightError:
            pass

        except Exception:
            pass

        return None

    finally:
        try:
            page.close()
        except Exception:
            pass


def _navigation_pdf(
    context,
    url: str,
    referer: str = "",
) -> bytes | None:
    """
    Try a real browser navigation and read the navigation response body.

    Some Rockwell Literature Library URLs allow the browser navigation even
    when a separate Python requests session is denied.
    """

    page = context.new_page()

    try:
        if referer:
            try:
                page.goto(
                    referer,
                    wait_until="domcontentloaded",
                    timeout=30000,
                )

                page.wait_for_timeout(
                    300
                )
            except Exception:
                pass

        try:
            response = page.goto(
                url,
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

                    if _valid_pdf_bytes(
                        body
                    ):
                        return body

                except Exception:
                    pass

        except PlaywrightError:
            # Chromium may report "Download is starting" for a PDF.
            # The dedicated browser-download fallback handles that next.
            pass

        except Exception:
            pass

        return None

    finally:
        try:
            page.close()
        except Exception:
            pass


def fetch_pdf(
    context,
    document: RockwellDocument,
    referer: str = "",
) -> tuple[
    bytes,
    str,
] | None:
    """
    Download a Rockwell Literature Library PDF using the SAME Playwright
    BrowserContext that visited the Rockwell product page.

    Order:
      1) BrowserContext request API (shares browser cookies/session)
      2) Actual browser navigation
      3) Actual browser download event

    Plain requests.get() is deliberately NOT used here.
    """

    urls = [
        document.url,
        *publication_candidates(
            document.publication
        ),
    ]

    urls = list(
        dict.fromkeys(
            url
            for url in urls
            if (
                url
                and
                is_official_literature_pdf(
                    url
                )
            )
        )
    )

    for url in urls:
        print(
            f"    Trying PDF: "
            f"{url}"
        )

        # ----------------------------------------------------
        # 1) Playwright BrowserContext request
        # ----------------------------------------------------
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

        try:
            response = context.request.get(
                url,
                headers=headers,
                timeout=180000,
                fail_on_status_code=False,
                max_redirects=15,
            )

            print(
                f"      Browser request status: "
                f"{response.status}"
            )

            if response.status < 400:
                try:
                    body = response.body()
                except Exception:
                    body = b""

                if _valid_pdf_bytes(
                    body
                ):
                    return (
                        body,
                        response.url
                        or url,
                    )

                content_type = (
                    response.headers.get(
                        "content-type",
                        "",
                    )
                    .lower()
                )

                print(
                    f"      Non-PDF response: "
                    f"{content_type or 'unknown content type'}"
                )

        except Exception as error:
            print(
                f"      Browser request failed: "
                f"{error}"
            )

        # ----------------------------------------------------
        # 2) Real browser navigation
        # ----------------------------------------------------
        body = _navigation_pdf(
            context,
            url,
            referer,
        )

        if body:
            print(
                "      Browser navigation PDF: OK"
            )

            return (
                body,
                url,
            )

        # ----------------------------------------------------
        # 3) Real browser download event
        # ----------------------------------------------------
        body = _browser_download_pdf(
            context,
            url,
        )

        if body:
            print(
                "      Browser download event: OK"
            )

            return (
                body,
                url,
            )

        print(
            "      This PDF candidate failed."
        )

    return None


# ============================================================
# FOLDERS / MANIFEST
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
    return base / "_rockwell_manifest.json"


def load_manifest(base: Path) -> dict:
    path = manifest_path(base)

    if not path.exists():
        return {"documents": {}, "hashes": {}}

    try:
        data = json.loads(
            path.read_text(encoding="utf-8")
        )
        data.setdefault("documents", {})
        data.setdefault("hashes", {})
        return data

    except Exception:
        return {"documents": {}, "hashes": {}}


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


def next_number(folder: Path, category: str) -> int:
    pattern = re.compile(
        rf"^{re.escape(category)}\s+(\d+)$",
        re.IGNORECASE,
    )

    values = []

    for file in folder.iterdir():
        if not file.is_file():
            continue

        m = pattern.match(file.stem)

        if m:
            values.append(int(m.group(1)))

    return max(values, default=0) + 1


def existing_hash_record(
    manifest: dict,
    file_hash: str,
    folders: dict[str, Path],
) -> tuple[str, str] | None:
    record = manifest["hashes"].get(file_hash)

    if not record:
        return None

    category = record.get("category")
    filename = record.get("filename")

    if category in folders and filename:
        path = folders[category] / filename

        if path.exists():
            return category, filename

    return None


def save_download(
    body: bytes,
    document: RockwellDocument,
    folders: dict[str, Path],
    manifest: dict,
) -> tuple[str, bool, str]:
    file_hash = hashlib.sha256(body).hexdigest()

    duplicate = existing_hash_record(
        manifest,
        file_hash,
        folders,
    )

    if duplicate:
        _, filename = duplicate
        return filename, False, file_hash

    number = next_number(
        folders[document.category],
        document.category,
    )

    filename = (
        f"{document.category} "
        f"{number}.pdf"
    )

    (folders[document.category] / filename).write_bytes(body)

    return filename, True, file_hash


# ============================================================
# RESULTS XLSX
# ============================================================

def load_results() -> pd.DataFrame:
    if not RESULTS_FILE.exists():
        return pd.DataFrame(
            columns=RESULT_COLUMNS
        )

    try:
        df = pd.read_excel(RESULTS_FILE)

        for column in RESULT_COLUMNS:
            if column not in df.columns:
                df[column] = ""

        return df[RESULT_COLUMNS]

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

    df.to_excel(
        RESULTS_FILE,
        index=False,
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
            df["Competitor"]
            .astype(str)
            .str.strip()
            .str.casefold()
            .isin(TARGET_COMPETITOR_KEYS)
        )
        &
        (
            df["Product Name"].astype(str)
            == str(product_name)
        )
    ]

    if rows.empty:
        return False

    return (
        str(rows.iloc[-1]["Status"])
        .strip()
        .casefold()
        ==
        "complete"
    )


# ============================================================
# DEBUG
# ============================================================

def write_debug_report(
    product_name: str,
    documents: list[RockwellDocument],
    records: list[dict],
    page_count: int,
    seed_count: int,
    search_info: dict,
) -> None:
    DEBUG_FOLDER.mkdir(
        parents=True,
        exist_ok=True,
    )

    path = (
        DEBUG_FOLDER
        / f"{clean_name(product_name)}_documents.txt"
    )

    lines = [
        f"PRODUCT: {product_name}",
        f"ALIASES: {product_aliases(product_name)}",
        f"Documentation-tab docs: {page_count}",
        f"Seed docs: {seed_count}",
        f"Search info: {json.dumps(search_info, indent=2)}",
        "",
        f"TOTAL TARGET DOCUMENTS: {len(documents)}",
        "",
    ]

    for i, d in enumerate(documents, 1):
        lines.extend(
            [
                f"{i}. [{d.category}] {d.title}",
                f"Publication: {d.publication}",
                f"Source: {d.source}",
                f"URL: {d.url}",
                "",
            ]
        )

    lines.extend(
        [
            "=" * 72,
            "DOWNLOAD RESULTS",
            "=" * 72,
            "",
        ]
    )

    for i, r in enumerate(records, 1):
        lines.extend(
            [
                f"{i}. [{r.get('category','')}] {r.get('title','')}",
                f"Publication: {r.get('publication','')}",
                f"Status: {r.get('status','')}",
                f"Local: {r.get('filename','')}",
                f"Remark: {r.get('remark','')}",
                "",
            ]
        )

    path.write_text(
        "\n".join(lines),
        encoding="utf-8",
    )


# ============================================================
# PROCESS PRODUCT
# ============================================================

def process_product(
    browser,
    session: requests.Session,
    product_name: str,
):
    base, folders = create_product_folders(product_name)
    manifest = load_manifest(base)

    context = browser.new_context(
        viewport={"width": 1500, "height": 1000},
        locale="en-US",
        accept_downloads=True,
    )

    store = DocumentStore(product_name)
    records = []

    try:
        config = config_for_product(product_name)

        page_count = 0

        for product_url in config.get("product_urls", []):
            page_count += collect_documentation_tab(
                context,
                product_name,
                product_url,
                store,
            )

        seed_count = add_seed_publications(
            product_name,
            store,
        )

        search_info = collect_search_results(
            session,
            product_name,
            store,
        )

        documents = store.values()

        grouped = {
            category: []
            for category in CATEGORIES
        }

        for document in documents:
            grouped[document.category].append(document)

        print("\nROCKWELL DOCUMENTS DISCOVERED")
        for category in CATEGORIES:
            print(f"  {category}: {len(grouped[category])}")

        stats = {
            category: {
                "found": len(grouped[category]),
                "available": 0,
                "failed": 0,
                "duplicates": 0,
            }
            for category in CATEGORIES
        }

        for category in CATEGORIES:
            print("\n" + "=" * 70)
            print(
                f"DOWNLOADING {category.upper()} "
                f"({len(grouped[category])})"
            )
            print("=" * 70)

            for document in grouped[category]:
                print(f"  {document.title}")

                previous = manifest["documents"].get(
                    document.identity
                )

                if previous:
                    filename = previous.get("filename")
                    old_category = previous.get("category")

                    if (
                        filename
                        and old_category in folders
                        and (folders[old_category] / filename).exists()
                    ):
                        stats[category]["available"] += 1

                        records.append(
                            {
                                "category": category,
                                "title": document.title,
                                "publication": document.publication,
                                "status": "Existing",
                                "filename": filename,
                                "remark": "",
                            }
                        )

                        print(f"    EXISTS: {filename}")
                        continue

                referer = (
                    config.get(
                        "product_urls",
                        [""],
                    )[0]
                    if config.get(
                        "product_urls"
                    )
                    else ""
                )

                result = fetch_pdf(
                    context,
                    document,
                    referer=referer,
                )

                if not result:
                    stats[category]["failed"] += 1

                    records.append(
                        {
                            "category": category,
                            "title": document.title,
                            "publication": document.publication,
                            "status": "Failed",
                            "filename": "",
                            "remark":
                                "Official Rockwell publication was found, but the "
                                "browser-session PDF download failed.",
                        }
                    )

                    print("    DOWNLOAD FAILED")
                    continue

                body, resolved_url = result
                document.url = resolved_url

                filename, saved_new, file_hash = save_download(
                    body,
                    document,
                    folders,
                    manifest,
                )

                print(
                    f"    {'SAVED' if saved_new else 'EXACT DUPLICATE'}: "
                    f"{filename}"
                )

                manifest["documents"][document.identity] = {
                    "category": category,
                    "filename": filename,
                    "title": document.title,
                    "publication": document.publication,
                    "source_url": resolved_url,
                    "source": document.source,
                    "sha256": file_hash,
                }

                manifest["hashes"][file_hash] = {
                    "category": category,
                    "filename": filename,
                }

                save_manifest(
                    base,
                    manifest,
                )

                stats[category]["available"] += 1

                records.append(
                    {
                        "category": category,
                        "title": document.title,
                        "publication": document.publication,
                        "status":
                            "Saved"
                            if saved_new
                            else
                            "Exact duplicate",
                        "filename": filename,
                        "remark": "",
                    }
                )

                time.sleep(0.1)

        counts = {
            category: stats[category]["available"]
            for category in CATEGORIES
        }

        counts["Total"] = sum(counts.values())

        total_found = sum(
            stats[c]["found"]
            for c in CATEGORIES
        )

        total_failed = sum(
            stats[c]["failed"]
            for c in CATEGORIES
        )

        remarks = []

        if total_found == 0:
            remarks.append(
                "No target Rockwell documents were discovered."
            )

        if total_failed:
            parts = [
                f"{c} {stats[c]['failed']}"
                for c in CATEGORIES
                if stats[c]["failed"]
            ]

            remarks.append(
                "Download failures: "
                + ", ".join(parts)
            )

        status = (
            "Complete"
            if total_found > 0 and total_failed == 0
            else
            "Review"
        )

        write_debug_report(
            product_name,
            documents,
            records,
            page_count,
            seed_count,
            search_info,
        )

        return counts, status, "; ".join(remarks)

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

    df = pd.read_excel(
        INPUT_FILE,
        dtype=str,
    ).fillna("")

    required = {
        "Competitor",
        "Product Name",
        "Link",
    }

    if not required.issubset(df.columns):
        raise ValueError(
            "Asset Product List.xlsx must contain "
            "Competitor, Product Name, and Link."
        )

    target = df[
        df["Competitor"]
        .astype(str)
        .str.strip()
        .str.casefold()
        .isin(TARGET_COMPETITOR_KEYS)
    ].copy()

    target = target.drop_duplicates(
        subset=["Product Name", "Link"],
        keep="first",
    )

    if ONLY_PRODUCT:
        target = target[
            target["Product Name"]
            .str.strip()
            .str.casefold()
            ==
            ONLY_PRODUCT.strip().casefold()
        ].copy()

    if TEST_LIMIT is not None:
        target = target.head(TEST_LIMIT)

    results = load_results()
    session = create_session()

    print("=" * 76)
    print("ROCKWELL AUTOMATION DOCUMENTATION-TAB SCRAPER")
    print("=" * 76)
    print(
        f"Rockwell products detected from workbook: "
        f"{len(target)}"
    )

    label_counts = (
        target["Competitor"]
        .astype(str)
        .str.strip()
        .value_counts()
        .to_dict()
    )

    print(
        "Rockwell workbook labels: "
        + ", ".join(
            f"{label}={count}"
            for label, count
            in label_counts.items()
        )
    )

    print(
        f"Output: "
        f"{OUTPUT_ROOT / COMPETITOR_FOLDER}"
    )

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            headless=HEADLESS,
            args=["--disable-pdf-extension"],
        )

        try:
            total = len(target)

            for position, (_, row) in enumerate(
                target.iterrows(),
                start=1,
            ):
                workbook_competitor = normalize_space(
                    row["Competitor"]
                )

                # Store both Rockwell labels under one output competitor name.
                company = "Rockwell Automation"

                product_name = normalize_space(
                    row["Product Name"]
                )

                workbook_link = normalize_space(
                    row["Link"]
                )

                print("\n" + "#" * 76)
                print(
                    f"PRODUCT {position}/{total}: "
                    f"{product_name}"
                )
                print(
                    f"  Workbook competitor label: "
                    f"{workbook_competitor}"
                )
                print("#" * 76)

                # Dynamically register EVERY Rockwell workbook product.
                # This is the key fix: the scraper is no longer limited to
                # the four hard-coded Rockwell Automation rows.
                config = PRODUCT_CONFIG.setdefault(
                    product_name,
                    {
                        "aliases": [
                            product_name,
                        ],
                        "product_urls": [],
                        "seed_publications": [],
                    },
                )

                # Keep the workbook's exact product page as the primary source.
                if (
                    workbook_link
                    and is_rockwell_page(
                        workbook_link
                    )
                ):
                    urls = config.setdefault(
                        "product_urls",
                        [],
                    )

                    if workbook_link not in urls:
                        urls.insert(
                            0,
                            workbook_link,
                        )

                # Even when a row has no URL, do NOT discard it.
                # The exact-product Literature Library fallback still runs.
                if not config.get(
                    "aliases"
                ):
                    config[
                        "aliases"
                    ] = [
                        product_name,
                    ]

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
                    counts, status, remarks = process_product(
                        browser,
                        session,
                        product_name,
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
                        f"{product_name} | {error}"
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

                print("\nFINAL RESULT")
                print(f"  Datasheet: {result_row['Datasheet']}")
                print(f"  Manual:    {result_row['Manual']}")
                print(f"  Brochure:  {result_row['Brochure']}")
                print(f"  Catalogue: {result_row['Catalogue']}")
                print(f"  Total:     {result_row['Total']}")
                print(f"  Status:    {result_row['Status']}")

                if result_row["Remarks"]:
                    print(
                        f"  Remarks:   "
                        f"{result_row['Remarks']}"
                    )

                if position < total:
                    time.sleep(1.0)

        finally:
            browser.close()

    print("\n" + "=" * 76)
    print("ROCKWELL RUN FINISHED")
    print("=" * 76)
    print(
        f"Documents: "
        f"{OUTPUT_ROOT / COMPETITOR_FOLDER}"
    )
    print(
        f"Results: {RESULTS_FILE}"
    )
    print(
        f"Debug: {DEBUG_FOLDER}"
    )


if __name__ == "__main__":
    main()
