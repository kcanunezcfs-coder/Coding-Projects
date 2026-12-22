#!/usr/bin/env python3
"""
SEW-EURODRIVE SCRAPER - FINAL PRODUCT DOCUMENTATION WORKFLOW
=====================================

This version is designed around SEW-EURODRIVE's ACTUAL current
"Data & Documents" results page.

It does NOT rely on normal PDF <a href> links.

Instead it:
  1. Searches the SEW Data & Documents portal by product.
  2. Opens Documentation.
  3. Clicks "Show all" and "Show other ..." result expanders.
  4. Reads the rendered document rows directly.
  5. Classifies by SEW's own visible section headings:
       Operating instructions       -> Manual
       Catalogs                     -> Catalogue
       System / product manuals     -> Manual
       Manuals                      -> Manual
       Brochures / posters          -> Brochure
       Data sheet                   -> Datasheet
  6. Keeps English rows only.
  7. Clicks each row's own red download control.
  8. If that fails, selects the row and uses
       "Download selection as a ZIP file"
     as a fallback.
  9. Saves:
       Manual 1.pdf
       Brochure 1.pdf
       Catalogue 1.pdf
       Datasheet 1.pdf

Output:
C:\\Users\\Hohaku\\Desktop\\Product_Scraper\\Downloaded_Documents\\SEW-EURODRIVE

Install:
    python -m pip install pandas openpyxl playwright
    python -m playwright install chromium

Run:
    python sew_fixed.py
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
import time
import zipfile

from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote_plus, unquote, urljoin, urlparse

import pandas as pd
from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError,
)


# ============================================================
# SETTINGS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "Asset Product List.xlsx"

TARGET_COMPETITOR_KEYS = {
    "sew eurodrive",
    "sew-eurodrive",
    "sew",
}

OUTPUT_ROOT = Path(
    r"C:\Users\Hohaku\Desktop\Product_Scraper\Downloaded_Documents"
)
COMPETITOR_FOLDER = "SEW-EURODRIVE"

RESULTS_FILE = BASE_DIR / "sew_final_results.xlsx"
ERROR_LOG = BASE_DIR / "sew_final_errors.log"
DEBUG_FOLDER = BASE_DIR / "sew_final_debug"

# Test first 5 products.
# Change to None after checking that the counts/files are correct.
TEST_LIMIT = None

# Example:
# ONLY_PRODUCT = "MOVITRAC® LTP-B"
ONLY_PRODUCT = None

HEADLESS = False
SKIP_COMPLETED_PRODUCTS = False

PAGE_TIMEOUT_MS = 90000
DOWNLOAD_TIMEOUT_MS = 120000
MAX_FILE_MB = 500
PRODUCT_DELAY_SECONDS = 1.0
DOWNLOAD_DELAY_SECONDS = 0.10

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

PORTAL_BASE = "https://www.seweurodrive.com/os/dud/"

# SEW's own visible result sections -> user's requested folders.
SECTION_CATEGORY_MAP = {
    "operating instructions": "Manual",
    "catalogs": "Catalogue",
    "catalogues": "Catalogue",
    "system / product manuals": "Manual",
    "system/product manuals": "Manual",
    "manuals": "Manual",
    "brochures / posters": "Brochure",
    "brochures/posters": "Brochure",
    "data sheet": "Datasheet",
    "data sheets": "Datasheet",
}

TARGET_SECTION_NAMES = tuple(
    SECTION_CATEGORY_MAP.keys()
)


# ============================================================
# PRODUCT ALIASES
# ============================================================

PRODUCT_ALIASES = {
    "MOVITRAC® LTE-B basic inverters": [
        "MOVITRAC LTE-B",
        "MOVITRAC LTE B",
        "MCLTEB",
    ],

    "MOVITRAC® LTP-B": [
        "MOVITRAC LTP-B",
        "MOVITRAC LTP B",
        "MCLTPB",
    ],

    "MOVITRAC® B": [
        "MOVITRAC B",
        "MC07B",
    ],

    "MOVIDRIVE® B": [
        "MOVIDRIVE B",
        "MDX60B",
        "MDX61B",
    ],

    "MOVIAXIS": [
        "MOVIAXIS",
        "MXA",
    ],

    "MOVIDRIVE® MDR": [
        "MOVIDRIVE MDR",
        "MDR60A",
        "MDR61B",
    ],

    "MOVITRAC® LTE-B": [
        "MOVITRAC LTE-B",
        "MOVITRAC LTE B",
        "MCLTEB",
    ],

    "MOVIFIT": [
        "MOVIFIT compact",
        "MOVIFIT",
    ],

    "MOVI-SWITCH": [
        "MOVI-SWITCH",
        "MOVISWITCH",
    ],

    "MOVIFIT® SC": [
        "MOVIFIT SC",
        "MOVIFIT-SC",
    ],

    "MOVIMOT": [
        "MOVIMOT",
    ],

    "MOVIFIT® MC": [
        "MOVIFIT MC",
        "MOVIFIT-MC",
    ],

    "MOVIFIT® FC": [
        "MOVIFIT FC",
        "MOVIFIT-FC",
    ],

    "MOVIPRO® SDC": [
        "MOVIPRO SDC",
        "MOVIPRO-SDC",
    ],

    "MOVIPRO® ADC": [
        "MOVIPRO ADC",
        "MOVIPRO-ADC",
    ],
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


def is_sew_url(url: str) -> bool:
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
        host == "seweurodrive.com"
        or host.endswith(
            ".seweurodrive.com"
        )
        or host == "sew-eurodrive.com"
        or host.endswith(
            ".sew-eurodrive.com"
        )
    )


def aliases_for_product(
    product_name: str,
) -> list[str]:
    aliases = [
        product_name,
    ]

    aliases.extend(
        PRODUCT_ALIASES.get(
            product_name,
            [],
        )
    )

    plain = (
        str(
            product_name
        )
        .replace(
            "®",
            ""
        )
        .replace(
            "™",
            ""
        )
    )

    aliases.append(
        plain
    )

    return list(
        dict.fromkeys(
            normalize_space(
                item
            )
            for item
            in aliases
            if normalize_space(
                item
            )
        )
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

    body = r"[\s_/\-+.®™]*".join(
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

    for alias in aliases_for_product(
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

    return False


def search_terms_for_product(
    product_name: str,
) -> list[str]:
    output = []

    for alias in aliases_for_product(
        product_name
    ):
        value = (
            alias
            .replace(
                "®",
                ""
            )
            .replace(
                "™",
                ""
            )
        )

        value = re.sub(
            r"\b(?:"
            r"basic inverters?|"
            r"standard inverters?|"
            r"inverters?|"
            r"decentralized"
            r")\b",
            " ",
            value,
            flags=re.IGNORECASE,
        )

        value = normalize_space(
            value
        )

        if value:
            output.append(
                value
            )

    return list(
        dict.fromkeys(
            output
        )
    )[:4]


def portal_url(
    search_term: str,
) -> str:
    return (
        PORTAL_BASE
        + "?country=US"
        + "&language=en_us"
        + "&search="
        + quote_plus(
            search_term
        )
        + "&tab=documents"
    )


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


# ============================================================
# DOCUMENT MODEL
# ============================================================

@dataclass
class SewDocument:
    title: str
    document_number: str
    category: str
    section: str
    scrape_id: str
    search_term: str
    row_text: str

    @property
    def identity(
        self,
    ) -> str:
        stable = (
            self.document_number
            or
            (
                self.title
                + "|"
                + self.section
            )
        )

        return hashlib.sha1(
            (
                self.category
                + "|"
                + stable.casefold()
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
            SewDocument
        ] = {}

    def add(
        self,
        document: SewDocument,
    ) -> None:
        if (
            document.category
            not in CATEGORIES
        ):
            return

        if (
            "english"
            not in document.row_text.lower()
        ):
            return

        # Keep exact/family-specific results.
        if not text_matches_product(
            self.product_name,
            (
                f"{document.title} "
                f"{document.row_text}"
            ),
        ):
            return

        self.documents[
            document.identity
        ] = document

    def values(
        self,
    ) -> list[
        SewDocument
    ]:
        return list(
            self.documents.values()
        )


# ============================================================
# PAGE HELPERS
# ============================================================

def slow_scroll(
    page,
    rounds: int = 20,
) -> None:
    last_height = 0
    unchanged = 0

    for _ in range(
        rounds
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
                800,
            )

        except Exception:
            pass

        page.wait_for_timeout(
            150
        )

        if unchanged >= 5:
            break


def fill_search_if_needed(
    page,
    search_term: str,
) -> None:
    """
    URL ?search= usually works.
    This is a fallback when the portal loads the blank search form instead.
    """

    body_text = ""

    try:
        body_text = normalize_space(
            page.locator(
                "body"
            ).inner_text(
                timeout=5000
            )
        )

    except Exception:
        pass

    # If result settings already exist, do not resubmit.
    if (
        "Documentation types"
        in body_text
        or
        "documentation types"
        in body_text.lower()
    ):
        return

    inputs = page.locator(
        "input"
    )

    candidate = None

    for index in range(
        min(
            inputs.count(),
            100,
        )
    ):
        item = inputs.nth(
            index
        )

        try:
            if not item.is_visible():
                continue

            kind = (
                item.get_attribute(
                    "type"
                )
                or
                "text"
            ).lower()

            if kind not in {
                "text",
                "search",
                "",
            }:
                continue

            descriptor = " ".join(
                [
                    normalize_space(
                        item.get_attribute(
                            "placeholder"
                        )
                    ),
                    normalize_space(
                        item.get_attribute(
                            "aria-label"
                        )
                    ),
                    normalize_space(
                        item.get_attribute(
                            "name"
                        )
                    ),
                ]
            ).lower()

            if (
                "product"
                in descriptor
                or
                "search"
                in descriptor
                or
                "document"
                in descriptor
            ):
                candidate = item
                break

            if candidate is None:
                candidate = item

        except Exception:
            continue

    if candidate is None:
        return

    candidate.fill(
        search_term
    )

    try:
        candidate.press(
            "Enter"
        )

        page.wait_for_timeout(
            1800
        )

        return

    except Exception:
        pass

    buttons = page.get_by_text(
        re.compile(
            r"^Find$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            buttons.count(),
            10,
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

            page.wait_for_timeout(
                1800
            )

            return

        except Exception:
            continue


def _checkbox_for_label(
    page,
    label_text: str,
):
    """
    Locate the checkbox associated with a visible SEW filter label.

    Supports:
      <label><input ...> Catalogs (2)</label>
      <input id=...><label for=...>Catalogs (2)</label>
      custom wrapper rows containing checkbox + text
    """

    pattern = re.compile(
        rf"^{re.escape(label_text)}"
        rf"(?:\s*\(\d+\))?$",
        re.IGNORECASE,
    )

    labels = page.get_by_text(
        pattern
    )

    for index in range(
        min(
            labels.count(),
            50,
        )
    ):
        label = labels.nth(index)

        try:
            if not label.is_visible():
                continue

            # Checkbox nested inside label/row.
            nested = label.locator(
                "xpath=ancestor-or-self::*[self::label or self::div or self::li][1]"
            ).locator(
                'input[type="checkbox"]'
            )

            if nested.count():
                return nested.first

            # Standard <label for="...">.
            tag = (
                label.evaluate(
                    "el => el.tagName.toLowerCase()"
                )
                if label.count()
                else ""
            )

            if tag == "label":
                target_id = label.get_attribute(
                    "for"
                )

                if target_id:
                    candidate = page.locator(
                        f'input[type="checkbox"][id="{target_id}"]'
                    )

                    if candidate.count():
                        return candidate.first

            # Sibling checkbox.
            wrapper = label.locator(
                "xpath=.."
            )

            sibling = wrapper.locator(
                'input[type="checkbox"]'
            )

            if sibling.count():
                return sibling.first

        except Exception:
            continue

    return None


def select_target_documentation_types(page) -> None:
    """
    Enable the SEW documentation categories the user wants.

    Searches every frame because SEW can render the Settings panel inside
    an embedded result frame.
    """

    targets = (
        "Operating instructions",
        "Catalogs",
        "System / product manuals",
        "Manuals",
        "Brochures / posters",
        "Data sheet",
    )

    changed = False

    for frame in page.frames:
        for target in targets:
            pattern = re.compile(
                rf"^{re.escape(target)}"
                rf"(?:\s*\(\d+\))?$",
                re.IGNORECASE,
            )

            labels = frame.get_by_text(
                pattern
            )

            for index in range(
                min(
                    labels.count(),
                    50,
                )
            ):
                label = labels.nth(index)

                try:
                    if not label.is_visible():
                        continue

                    checkbox = None

                    wrapper = label.locator(
                        "xpath=ancestor-or-self::*[self::label or self::div or self::li][1]"
                    )

                    nested = wrapper.locator(
                        'input[type="checkbox"]'
                    )

                    if nested.count():
                        checkbox = nested.first

                    if checkbox is None:
                        try:
                            tag = label.evaluate(
                                "el => el.tagName.toLowerCase()"
                            )

                            if tag == "label":
                                target_id = label.get_attribute(
                                    "for"
                                )

                                if target_id:
                                    candidate = frame.locator(
                                        f'input[type="checkbox"][id="{target_id}"]'
                                    )

                                    if candidate.count():
                                        checkbox = candidate.first
                        except Exception:
                            pass

                    if checkbox is None:
                        sibling = label.locator(
                            "xpath=.."
                        ).locator(
                            'input[type="checkbox"]'
                        )

                        if sibling.count():
                            checkbox = sibling.first

                    if checkbox is None:
                        continue

                    if not checkbox.is_checked():
                        checkbox.check(
                            force=True
                        )

                        changed = True
                        page.wait_for_timeout(
                            180
                        )

                    break

                except Exception:
                    continue

        # English filter.
        english_labels = frame.get_by_text(
            re.compile(
                r"^English(?:\s*\(\d+\))?$",
                re.IGNORECASE,
            )
        )

        for index in range(
            min(
                english_labels.count(),
                20,
            )
        ):
            label = english_labels.nth(index)

            try:
                if not label.is_visible():
                    continue

                wrapper = label.locator(
                    "xpath=ancestor-or-self::*[self::label or self::div or self::li][1]"
                )

                checkbox = wrapper.locator(
                    'input[type="checkbox"]'
                ).first

                if checkbox.count():
                    if not checkbox.is_checked():
                        checkbox.check(
                            force=True
                        )

                        changed = True
                        page.wait_for_timeout(
                            180
                        )

                    break

            except Exception:
                continue

    if changed:
        page.wait_for_timeout(
            1600
        )

def click_show_all(page) -> None:
    """
    Expand all SEW result categories in the top-level page and all frames.
    """

    for frame in page.frames:
        controls = frame.get_by_text(
            re.compile(
                r"^\+?\s*Show all$",
                re.IGNORECASE,
            )
        )

        for index in range(
            min(
                controls.count(),
                20,
            )
        ):
            control = controls.nth(index)

            try:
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

    for _ in range(6):
        clicked = 0

        for frame in page.frames:
            expanders = frame.get_by_text(
                re.compile(
                    r"^Show other .+document",
                    re.IGNORECASE,
                )
            )

            for index in range(
                min(
                    expanders.count(),
                    150,
                )
            ):
                item = expanders.nth(index)

                try:
                    if not item.is_visible():
                        continue

                    item.click(
                        force=True,
                        timeout=1800,
                    )

                    clicked += 1
                    page.wait_for_timeout(
                        150
                    )

                except Exception:
                    continue

        if clicked == 0:
            break

# ============================================================
# RENDERED DOCUMENT ROW EXTRACTION
# ============================================================

def extract_rows_from_page(
    page,
    product_name: str,
    search_term: str,
) -> list[
    SewDocument
]:
    """
    FINAL SEW row parser.

    Important changes:
      - scans EVERY frame / iframe
      - does not require one particular SEW DOM layout
      - uses SEW's own section headings as the category source
      - finds rows by English + document number + date/size metadata
      - trusts the exact product-page Documentation filter, so older manuals
        whose title uses a type code instead of the marketing product name
        are not incorrectly thrown away
    """

    section_map_json = json.dumps(
        SECTION_CATEGORY_MAP
    )

    script = f"""
    () => {{
        const SECTION_MAP = {section_map_json};

        const normalize = s =>
            (s || '')
            .replace(/\\s+/g, ' ')
            .trim();

        function ownText(el) {{
            return normalize(
                [...el.childNodes]
                .filter(
                    n =>
                        n.nodeType
                        ===
                        Node.TEXT_NODE
                )
                .map(
                    n =>
                        n.textContent || ''
                )
                .join(' ')
            );
        }}

        const sectionHeadings = [];

        for (
            const el
            of document.querySelectorAll(
                'body *'
            )
        ) {{
            const full =
                normalize(
                    el.innerText
                ).toLowerCase();

            const own =
                ownText(el)
                .toLowerCase();

            let section = '';

            if (SECTION_MAP[full]) {{
                section = full;
            }}
            else if (SECTION_MAP[own]) {{
                section = own;
            }}

            if (section) {{
                sectionHeadings.push({{
                    el,
                    section,
                    category:
                        SECTION_MAP[section]
                }});
            }}
        }}

        function sectionBefore(row) {{
            let best = null;

            for (
                const heading
                of sectionHeadings
            ) {{
                const pos =
                    heading.el
                    .compareDocumentPosition(
                        row
                    );

                if (
                    pos
                    &
                    Node.DOCUMENT_POSITION_FOLLOWING
                ) {{
                    best = heading;
                }}
            }}

            return best;
        }}

        const selectors = [
            'tr',
            'li',
            'article',
            '[role="row"]',
            '[class*="document" i]',
            '[class*="result" i]',
            '[class*="entry" i]',
            '[class*="item" i]',
            '[class*="row" i]',
            '[class*="list" i] > div'
        ];

        const candidates = [];
        const visited = new Set();

        for (
            const selector
            of selectors
        ) {{
            for (
                const node
                of document.querySelectorAll(
                    selector
                )
            ) {{
                if (
                    visited.has(
                        node
                    )
                ) {{
                    continue;
                }}

                visited.add(
                    node
                );

                const text =
                    normalize(
                        node.innerText
                    );

                if (
                    !text
                    ||
                    text.length < 12
                    ||
                    text.length > 5000
                    ||
                    !/\\bEnglish\\b/i.test(text)
                ) {{
                    continue;
                }}

                const numbers =
                    text.match(
                        /\\b\\d{{7,10}}\\b/g
                    )
                    || [];

                const uniqueNumbers =
                    [...new Set(numbers)];

                if (
                    uniqueNumbers.length
                    !==
                    1
                ) {{
                    continue;
                }}

                const hasDate =
                    /\\b\\d{{1,2}}\\/\\d{{4}}\\b/
                    .test(text);

                const hasSize =
                    /\\b\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)\\b/i
                    .test(text);

                if (
                    !hasDate
                    &&
                    !hasSize
                ) {{
                    continue;
                }}

                const section =
                    sectionBefore(
                        node
                    );

                if (!section) {{
                    continue;
                }}

                candidates.push({{
                    node,
                    text,
                    documentNumber:
                        uniqueNumbers[0],
                    section:
                        section.section,
                    category:
                        section.category
                }});
            }}
        }}

        // Fallback: start from exact "English" elements and walk upward.
        for (
            const englishEl
            of document.querySelectorAll(
                'body *'
            )
        ) {{
            const own =
                ownText(
                    englishEl
                );

            const full =
                normalize(
                    englishEl.innerText
                );

            if (
                !/^English$/i.test(own)
                &&
                !/^English$/i.test(full)
            ) {{
                continue;
            }}

            let node = englishEl;

            for (
                let depth = 0;
                depth < 10 && node;
                depth++,
                node = node.parentElement
            ) {{
                const text =
                    normalize(
                        node.innerText
                    );

                if (
                    !text
                    ||
                    text.length < 12
                    ||
                    text.length > 5000
                ) {{
                    continue;
                }}

                const numbers =
                    text.match(
                        /\\b\\d{{7,10}}\\b/g
                    )
                    || [];

                const uniqueNumbers =
                    [...new Set(numbers)];

                if (
                    uniqueNumbers.length
                    !==
                    1
                ) {{
                    continue;
                }}

                const hasMeta =
                    /\\b\\d{{1,2}}\\/\\d{{4}}\\b/
                    .test(text)
                    ||
                    /\\b\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)\\b/i
                    .test(text);

                if (!hasMeta) {{
                    continue;
                }}

                const section =
                    sectionBefore(
                        node
                    );

                if (!section) {{
                    continue;
                }}

                candidates.push({{
                    node,
                    text,
                    documentNumber:
                        uniqueNumbers[0],
                    section:
                        section.section,
                    category:
                        section.category
                }});

                break;
            }}
        }}

        candidates.sort(
            (a, b) =>
                a.text.length
                -
                b.text.length
        );

        const best =
            new Map();

        for (
            const item
            of candidates
        ) {{
            if (
                !best.has(
                    item.documentNumber
                )
            ) {{
                best.set(
                    item.documentNumber,
                    item
                );
            }}
        }}

        const output = [];
        let index = 0;

        for (
            const item
            of best.values()
        ) {{
            const node =
                item.node;

            const scrapeId =
                'sew_doc_'
                +
                Date.now()
                +
                '_'
                +
                Math.random()
                .toString(36)
                .slice(2)
                +
                '_'
                +
                index++;

            node.setAttribute(
                'data-sew-scrape-id',
                scrapeId
            );

            const lines =
                (node.innerText || '')
                .split(/\\n+/)
                .map(normalize)
                .filter(Boolean);

            let title = '';

            for (
                const line
                of lines
            ) {{
                if (
                    /^English$/i.test(
                        line
                    )
                ) {{
                    continue;
                }}

                if (
                    /\\b\\d{{1,2}}\\/\\d{{4}}\\b/
                    .test(line)
                    &&
                    /\\b\\d{{7,10}}\\b/
                    .test(line)
                ) {{
                    continue;
                }}

                if (
                    /^\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)$/i
                    .test(line)
                ) {{
                    continue;
                }}

                if (
                    /^Show other/i.test(
                        line
                    )
                    ||
                    /^Download selection/i.test(
                        line
                    )
                ) {{
                    continue;
                }}

                if (
                    SECTION_MAP[
                        line.toLowerCase()
                    ]
                ) {{
                    continue;
                }}

                title = line;
                break;
            }}

            const controls =
                [...node.querySelectorAll(
                    'a[href],button,[role="button"]'
                )]
                .map(
                    (el, idx) => {{
                        const id =
                            scrapeId
                            +
                            '_ctrl_'
                            +
                            idx;

                        el.setAttribute(
                            'data-sew-control-id',
                            id
                        );

                        return {{
                            id,
                            href:
                                el.href
                                ||
                                '',
                            text:
                                normalize(
                                    el.innerText
                                ),
                            title:
                                normalize(
                                    el.getAttribute(
                                        'title'
                                    )
                                ),
                            aria:
                                normalize(
                                    el.getAttribute(
                                        'aria-label'
                                    )
                                ),
                            className:
                                String(
                                    el.className
                                    ||
                                    ''
                                ),
                            html:
                                String(
                                    el.innerHTML
                                    ||
                                    ''
                                ).slice(
                                    0,
                                    1200
                                ),
                            download:
                                el.hasAttribute(
                                    'download'
                                )
                        }};
                    }}
                );

            output.push({{
                scrapeId,
                title,
                documentNumber:
                    item.documentNumber,
                section:
                    item.section,
                category:
                    item.category,
                text:
                    item.text,
                controls
            }});
        }}

        return output;
    }}
    """

    combined = {}

    for frame_index, frame in enumerate(
        page.frames
    ):
        try:
            rows = frame.evaluate(
                script
            )

        except Exception:
            continue

        for row in rows:
            document_number = normalize_space(
                row.get(
                    "documentNumber",
                    "",
                )
            )

            title = normalize_space(
                row.get(
                    "title",
                    "",
                )
            )

            row_text = normalize_space(
                row.get(
                    "text",
                    "",
                )
            )

            category = normalize_space(
                row.get(
                    "category",
                    "",
                )
            )

            scrape_id = normalize_space(
                row.get(
                    "scrapeId",
                    "",
                )
            )

            if (
                not document_number
                or
                not title
                or
                category not in CATEGORIES
                or
                not scrape_id
            ):
                continue

            key = (
                document_number.casefold()
            )

            candidate = SewDocument(
                title=title,
                document_number=document_number,
                category=category,
                section=normalize_space(
                    row.get(
                        "section",
                        "",
                    )
                ),
                scrape_id=scrape_id,
                search_term=search_term,
                row_text=row_text,
            )

            # Keep the shortest row representation for the same SEW doc no.
            previous = combined.get(
                key
            )

            if (
                previous is None
                or
                len(
                    candidate.row_text
                )
                <
                len(
                    previous.row_text
                )
            ):
                combined[
                    key
                ] = candidate

    return list(
        combined.values()
    )

def get_row_controls(
    page,
    document: SewDocument,
) -> list[dict]:
    """
    Find a document row/control in any SEW frame.
    """

    for frame_index, frame in enumerate(
        page.frames
    ):
        row = frame.locator(
            f'[data-sew-scrape-id="{document.scrape_id}"]'
        )

        if row.count() == 0:
            continue

        try:
            controls = row.evaluate(
                """
                node => [...node.querySelectorAll(
                    'a[href],button,[role="button"]'
                )].map(el => ({
                    selectorId:
                        el.getAttribute(
                            'data-sew-control-id'
                        ) || '',
                    href:
                        el.href || '',
                    text:
                        (el.innerText || '')
                        .replace(/\\s+/g, ' ')
                        .trim(),
                    title:
                        (el.getAttribute('title') || '')
                        .replace(/\\s+/g, ' ')
                        .trim(),
                    aria:
                        (el.getAttribute('aria-label') || '')
                        .replace(/\\s+/g, ' ')
                        .trim(),
                    className:
                        String(el.className || ''),
                    html:
                        String(el.innerHTML || '')
                        .slice(0, 1200),
                    download:
                        el.hasAttribute('download')
                }))
                """
            )

            for control in controls:
                control[
                    "frame_index"
                ] = frame_index

            return controls

        except Exception:
            continue

    return []

def score_control(
    control: dict,
) -> int:
    """
    Screenshot shows two red controls:
      first = download
      second = forward/details

    Rank based on semantic attributes/classes/HTML.
    """

    blob = " ".join(
        [
            str(
                control.get(
                    "text",
                    "",
                )
            ),
            str(
                control.get(
                    "title",
                    "",
                )
            ),
            str(
                control.get(
                    "aria",
                    "",
                )
            ),
            str(
                control.get(
                    "className",
                    "",
                )
            ),
            str(
                control.get(
                    "html",
                    "",
                )
            ),
            str(
                control.get(
                    "href",
                    "",
                )
            ),
        ]
    ).lower()

    score = 0

    if control.get(
        "download"
    ):
        score += 30

    if "download" in blob:
        score += 25

    if "icon-download" in blob:
        score += 25

    if "downloadicon" in blob:
        score += 25

    if "filedownload" in blob:
        score += 20

    if "arrow_down" in blob:
        score += 15

    if "arrow-down" in blob:
        score += 15

    if "fa-download" in blob:
        score += 25

    # Avoid the red forward/details chevrons.
    if "forward" in blob:
        score -= 30

    if "chevron" in blob:
        score -= 10

    if "details" in blob:
        score -= 20

    if "next" in blob:
        score -= 20

    return score


# ============================================================
# DOWNLOAD METHODS
# ============================================================

def pdf_from_direct_url(
    context,
    url: str,
    referer: str,
) -> bytes | None:
    if not url:
        return None

    if not is_sew_url(
        url
    ):
        return None

    try:
        response = context.request.get(
            url,
            headers={
                "Referer":
                    referer,
                "Accept":
                    "application/pdf,"
                    "application/octet-stream;q=0.9,"
                    "*/*;q=0.8",
            },
            timeout=DOWNLOAD_TIMEOUT_MS,
            fail_on_status_code=False,
            max_redirects=15,
        )

        if response.status >= 400:
            return None

        body = response.body()

        if valid_pdf(
            body
        ):
            return body

    except Exception:
        pass

    return None


def click_download_control(
    page,
    document: SewDocument,
) -> bytes | None:
    controls = get_row_controls(
        page,
        document,
    )

    ranked = []

    for control in controls:
        score = score_control(
            control
        )

        if score > 0:
            ranked.append(
                (
                    score,
                    control,
                )
            )

    ranked.sort(
        key=lambda item:
            item[0],
        reverse=True,
    )

    # Direct href first.
    for _, control in ranked:
        href = normalize_space(
            control.get(
                "href",
                "",
            )
        )

        if href:
            body = pdf_from_direct_url(
                page.context,
                href,
                page.url,
            )

            if body:
                return body

    # Click actual control in its frame.
    for _, control in ranked[:6]:
        control_id = normalize_space(
            control.get(
                "selectorId",
                "",
            )
        )

        frame_index = control.get(
            "frame_index"
        )

        if (
            not control_id
            or
            frame_index is None
            or
            frame_index >= len(
                page.frames
            )
        ):
            continue

        frame = page.frames[
            frame_index
        ]

        locator = frame.locator(
            f'[data-sew-control-id="{control_id}"]'
        )

        if locator.count() == 0:
            continue

        try:
            with page.expect_download(
                timeout=18000,
            ) as info:
                locator.click(
                    force=True,
                    timeout=4000,
                )

            download = info.value
            path = download.path()

            if path:
                body = Path(
                    path
                ).read_bytes()

                if valid_pdf(
                    body
                ):
                    return body

        except PlaywrightTimeoutError:
            pass

        except Exception:
            pass

    return None

def zip_selection_fallback(
    page,
    document: SewDocument,
) -> bytes | None:
    """
    Select the exact SEW result row in whichever frame contains it, then use
    'Download selection as a ZIP file' from any frame that exposes the button.
    """

    row_frame = None
    row = None

    for frame in page.frames:
        candidate = frame.locator(
            f'[data-sew-scrape-id="{document.scrape_id}"]'
        )

        if candidate.count():
            row_frame = frame
            row = candidate
            break

    if (
        row_frame is None
        or
        row is None
    ):
        return None

    checkbox = row.locator(
        'input[type="checkbox"]'
    ).first

    try:
        if checkbox.count() == 0:
            return None

        if not checkbox.is_checked():
            checkbox.check(
                force=True
            )

        page.wait_for_timeout(
            250
        )

    except Exception:
        return None

    try:
        for frame in page.frames:
            buttons = frame.get_by_text(
                re.compile(
                    r"^Download selection as a ZIP file$",
                    re.IGNORECASE,
                )
            )

            for index in range(
                min(
                    buttons.count(),
                    10,
                )
            ):
                button = buttons.nth(index)

                try:
                    if not button.is_visible():
                        continue

                    with page.expect_download(
                        timeout=30000,
                    ) as info:
                        button.click(
                            force=True,
                            timeout=4000,
                        )

                    download = info.value
                    path = download.path()

                    if not path:
                        continue

                    blob = Path(
                        path
                    ).read_bytes()

                    if valid_pdf(
                        blob
                    ):
                        return blob

                    if not blob.startswith(
                        b"PK"
                    ):
                        continue

                    with zipfile.ZipFile(
                        io.BytesIO(
                            blob
                        )
                    ) as archive:
                        pdf_members = [
                            name
                            for name
                            in archive.namelist()
                            if name.lower().endswith(
                                ".pdf"
                            )
                        ]

                        if not pdf_members:
                            continue

                        preferred = None

                        for name in pdf_members:
                            if (
                                document.document_number
                                in name
                            ):
                                preferred = name
                                break

                        chosen = (
                            preferred
                            or
                            pdf_members[0]
                        )

                        body = archive.read(
                            chosen
                        )

                        if valid_pdf(
                            body
                        ):
                            return body

                except PlaywrightTimeoutError:
                    continue

                except Exception:
                    continue

    finally:
        try:
            if checkbox.is_checked():
                checkbox.uncheck(
                    force=True
                )
        except Exception:
            pass

    return None

# ============================================================
# PRODUCT PAGE -> DOCUMENTATION OPTION -> FILTERED RESULTS
# ============================================================

def find_download_dropdown(page):
    """
    Find the 'What do you want to download?' selector on an SEW product page.
    Supports both a native <select> and SEW's custom dropdown control.
    """

    # 1) Native select near the question text.
    try:
        question = page.get_by_text(
            re.compile(
                r"^What do you want to download\?$",
                re.IGNORECASE,
            )
        )

        if question.count():
            container = question.first.locator(
                "xpath=ancestor::*[self::section or self::div][1]"
            )

            select = container.locator("select")

            if select.count():
                return {
                    "kind": "select",
                    "locator": select.first,
                }

    except Exception:
        pass

    # 2) Any visible native select with documentation options.
    selects = page.locator("select")

    for index in range(
        min(
            selects.count(),
            40,
        )
    ):
        select = selects.nth(index)

        try:
            if not select.is_visible():
                continue

            options = select.locator("option").all_text_contents()

            if any(
                normalize_space(option).lower().startswith("documentation")
                for option in options
            ):
                return {
                    "kind": "select",
                    "locator": select,
                }

        except Exception:
            continue

    # 3) Custom combobox/button/dropdown near the question.
    candidates = page.locator(
        '[role="combobox"], '
        'button, '
        '[class*="select" i], '
        '[class*="dropdown" i]'
    )

    for index in range(
        min(
            candidates.count(),
            300,
        )
    ):
        item = candidates.nth(index)

        try:
            if not item.is_visible():
                continue

            text_value = normalize_space(
                item.inner_text(
                    timeout=300
                )
            )

            aria = normalize_space(
                item.get_attribute(
                    "aria-label"
                )
            )

            title = normalize_space(
                item.get_attribute(
                    "title"
                )
            )

            blob = (
                f"{text_value} "
                f"{aria} "
                f"{title}"
            ).lower()

            if any(
                keyword in blob
                for keyword in (
                    "cad data",
                    "cae data",
                    "documentation",
                    "product data",
                    "software",
                )
            ):
                return {
                    "kind": "custom",
                    "locator": item,
                }

        except Exception:
            continue

    return None


def get_documentation_options(page) -> list[str]:
    """
    Read every Documentation-related option from the product-page dropdown.

    Examples:
        Documentation
        Documentation: MOVIDRIVE modular
        Documentation: MOVIDRIVE system
        Documentation: MOVIDRIVE technology
    """

    dropdown = find_download_dropdown(page)

    if dropdown is None:
        return []

    options = []

    if dropdown["kind"] == "select":
        select = dropdown["locator"]

        try:
            for option in select.locator("option").all_text_contents():
                value = normalize_space(option)

                if (
                    value
                    and
                    value.lower().startswith("documentation")
                ):
                    options.append(value)

        except Exception:
            pass

        return list(
            dict.fromkeys(options)
        )

    # Custom dropdown.
    control = dropdown["locator"]

    try:
        control.click(
            force=True,
            timeout=3000,
        )

        page.wait_for_timeout(350)

    except Exception:
        return []

    # The screenshot shows the menu options as rendered text.
    matches = page.get_by_text(
        re.compile(
            r"^Documentation(?:\s*:\s*.+)?$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            matches.count(),
            100,
        )
    ):
        item = matches.nth(index)

        try:
            if not item.is_visible():
                continue

            value = normalize_space(
                item.inner_text(
                    timeout=300
                )
            )

            if value.lower().startswith(
                "documentation"
            ):
                options.append(value)

        except Exception:
            continue

    # Close menu if possible.
    try:
        page.keyboard.press("Escape")
    except Exception:
        pass

    return list(
        dict.fromkeys(options)
    )


def select_documentation_option(
    page,
    option_text: str,
) -> bool:
    dropdown = find_download_dropdown(page)

    if dropdown is None:
        return False

    if dropdown["kind"] == "select":
        select = dropdown["locator"]

        try:
            select.select_option(
                label=option_text
            )

            page.wait_for_timeout(250)
            return True

        except Exception:
            # Fallback: exact option text search.
            try:
                options = select.locator("option")

                for index in range(options.count()):
                    option = options.nth(index)

                    label = normalize_space(
                        option.inner_text()
                    )

                    if (
                        label.casefold()
                        ==
                        option_text.casefold()
                    ):
                        value = option.get_attribute(
                            "value"
                        )

                        select.select_option(
                            value=value
                        )

                        page.wait_for_timeout(250)
                        return True

            except Exception:
                pass

            return False

    # Custom dropdown.
    control = dropdown["locator"]

    try:
        control.click(
            force=True,
            timeout=3000,
        )

        page.wait_for_timeout(300)

    except Exception:
        return False

    choices = page.get_by_text(
        re.compile(
            rf"^{re.escape(option_text)}$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            choices.count(),
            50,
        )
    ):
        choice = choices.nth(index)

        try:
            if not choice.is_visible():
                continue

            choice.click(
                force=True,
                timeout=3000,
            )

            page.wait_for_timeout(350)
            return True

        except Exception:
            continue

    return False


def click_product_search(page) -> bool:
    """
    Click the red Search button next to the download selector.
    """

    buttons = page.get_by_text(
        re.compile(
            r"^Search$",
            re.IGNORECASE,
        )
    )

    visible = []

    for index in range(
        min(
            buttons.count(),
            50,
        )
    ):
        button = buttons.nth(index)

        try:
            if button.is_visible():
                visible.append(button)
        except Exception:
            continue

    for button in visible:
        try:
            button.scroll_into_view_if_needed(
                timeout=2000
            )

            button.click(
                force=True,
                timeout=3000,
            )

            return True

        except Exception:
            continue

    return False


def wait_for_document_results(page) -> bool:
    """
    Detect SEW's filtered Data & Documents result page.

    FINAL FIX:
    Search the top-level page AND every embedded frame/iframe.
    Some SEW products render their result list inside a nested frame.
    """

    signals = (
        "documentation types",
        "download selection as a zip file",
        "system / product manuals",
        "brochures / posters",
        "operating instructions",
        "catalogs",
        "manuals",
        "data sheet",
    )

    for _ in range(40):
        for frame in page.frames:
            try:
                body = normalize_space(
                    frame.locator("body").inner_text(
                        timeout=1500
                    )
                ).lower()

            except Exception:
                continue

            if any(
                signal in body
                for signal in signals
            ):
                return True

        page.wait_for_timeout(300)

    return False

def open_filtered_results_for_option(
    context,
    product_url: str,
    option_text: str,
):
    """
    Open the exact SEW product page, choose ONE Documentation option,
    click Search exactly once, and return the resulting Data & Documents page.

    IMPORTANT FIX:
    Older code clicked Search again after context.expect_page() timed out.
    On SEW pages that navigate in the SAME tab, that meant the first click
    already worked and the second click could disturb/replace the result page.
    """

    page = context.new_page()

    try:
        response = page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(1200)

        if (
            response is not None
            and
            response.status >= 400
        ):
            return page, False

        if not select_documentation_option(
            page,
            option_text,
        ):
            return page, False

        new_page = None
        clicked = False

        try:
            with context.expect_page(
                timeout=3500,
            ) as page_info:
                clicked = click_product_search(
                    page
                )

                if not clicked:
                    return page, False

            new_page = page_info.value

        except PlaywrightTimeoutError:
            # Search was already clicked. This is the NORMAL path when SEW
            # navigates/updates in the same browser tab. Do NOT click again.
            if not clicked:
                return page, False

        except Exception:
            if not clicked:
                return page, False

        if new_page is not None:
            try:
                new_page.wait_for_load_state(
                    "domcontentloaded",
                    timeout=PAGE_TIMEOUT_MS,
                )
            except Exception:
                pass

            try:
                page.close()
            except Exception:
                pass

            page = new_page

        else:
            # Same-tab navigation / SPA update.
            try:
                page.wait_for_load_state(
                    "domcontentloaded",
                    timeout=12000,
                )
            except Exception:
                pass

        page.wait_for_timeout(1400)

        success = wait_for_document_results(
            page
        )

        return page, success

    except Exception as error:
        log_error(
            f"open_filtered_results_for_option | "
            f"{option_text} | {error}"
        )

        return page, False

def click_show_all(
    page,
) -> None:
    """
    Expand all documentation categories/results on the filtered results page.
    """

    controls = page.get_by_text(
        re.compile(
            r"^\+?\s*Show all$",
            re.IGNORECASE,
        )
    )

    for index in range(
        min(
            controls.count(),
            20,
        )
    ):
        control = controls.nth(index)

        try:
            if not control.is_visible():
                continue

            control.click(
                force=True,
                timeout=2500,
            )

            page.wait_for_timeout(700)

        except Exception:
            continue

    # Expand "Show other ... document(s)" links in each category.
    for _ in range(5):
        expanders = page.get_by_text(
            re.compile(
                r"^Show other .+document",
                re.IGNORECASE,
            )
        )

        clicked = 0

        for index in range(
            min(
                expanders.count(),
                150,
            )
        ):
            item = expanders.nth(index)

            try:
                if not item.is_visible():
                    continue

                item.click(
                    force=True,
                    timeout=1800,
                )

                page.wait_for_timeout(180)
                clicked += 1

            except Exception:
                continue

        if clicked == 0:
            break


def slow_scroll(
    page,
    rounds: int = 20,
) -> None:
    last_height = 0
    unchanged = 0

    for _ in range(rounds):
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
                800,
            )

        except Exception:
            pass

        page.wait_for_timeout(150)

        if unchanged >= 5:
            break


# ============================================================
# FILTERED DOCUMENT RESULT ROW EXTRACTION
# ============================================================

def extract_rows_from_page(
    page,
    product_name: str,
    documentation_option: str,
) -> list[
    SewDocument
]:
    """
    Robust parser for SEW's filtered Data & Documents result page.

    KEY FIX:
    Do NOT assume a row's section heading is its direct previous sibling.

    Instead:
      1. Find every visible "English" element.
      2. Walk upward to the SMALLEST ancestor containing:
           - exactly one 7-10 digit SEW document number
           - date and/or file-size metadata
      3. Find the LAST target section heading appearing before that row in
         document order, regardless of wrapper/div structure.
      4. Attach scrape IDs to the real row and its clickable controls.

    This handles the alternate DOM used by MOVITRAC B / MOVIDRIVE B.
    """

    section_map_json = json.dumps(
        SECTION_CATEGORY_MAP
    )

    script = f"""
    () => {{
        const SECTION_MAP = {section_map_json};

        const normalize = s =>
            (s || '')
            .replace(/\\s+/g, ' ')
            .trim();

        function ownText(el) {{
            return normalize(
                [...el.childNodes]
                .filter(
                    n =>
                        n.nodeType
                        ===
                        Node.TEXT_NODE
                )
                .map(n => n.textContent || '')
                .join(' ')
            );
        }}

        // Collect section headings in true DOM order.
        const sectionHeadings = [];

        for (
            const el
            of document.querySelectorAll(
                'body *'
            )
        ) {{
            const full =
                normalize(
                    el.innerText
                )
                .toLowerCase();

            const own =
                ownText(el)
                .toLowerCase();

            let section = '';

            if (SECTION_MAP[full]) {{
                // Avoid huge parent containers: exact visible text only.
                section = full;
            }}
            else if (SECTION_MAP[own]) {{
                section = own;
            }}

            if (section) {{
                sectionHeadings.push({{
                    el,
                    section,
                    category:
                        SECTION_MAP[section]
                }});
            }}
        }}

        function sectionBefore(row) {{
            let best = null;

            for (const heading of sectionHeadings) {{
                const pos =
                    heading.el
                    .compareDocumentPosition(
                        row
                    );

                if (
                    pos
                    &
                    Node.DOCUMENT_POSITION_FOLLOWING
                ) {{
                    best = heading;
                }}
            }}

            return best;
        }}

        function candidateRowFromEnglish(
            englishEl
        ) {{
            let node = englishEl;

            for (
                let depth = 0;
                depth < 10 && node;
                depth++,
                node = node.parentElement
            ) {{
                const text =
                    normalize(
                        node.innerText
                    );

                if (
                    !text
                    ||
                    text.length < 12
                    ||
                    text.length > 4500
                ) {{
                    continue;
                }}

                if (!/\\bEnglish\\b/i.test(text)) {{
                    continue;
                }}

                const numbers =
                    text.match(
                        /\\b\\d{{7,10}}\\b/g
                    )
                    || [];

                const uniqueNumbers =
                    [...new Set(numbers)];

                if (
                    uniqueNumbers.length
                    !==
                    1
                ) {{
                    continue;
                }}

                const hasDate =
                    /\\b\\d{{1,2}}\\/\\d{{4}}\\b/
                    .test(text);

                const hasSize =
                    /\\b\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)\\b/i
                    .test(text);

                if (
                    !hasDate
                    &&
                    !hasSize
                ) {{
                    continue;
                }}

                const section =
                    sectionBefore(
                        node
                    );

                if (!section) {{
                    continue;
                }}

                return {{
                    node,
                    text,
                    documentNumber:
                        uniqueNumbers[0],
                    section:
                        section.section,
                    category:
                        section.category
                }};
            }}

            return null;
        }}

        // Find elements whose OWN visible text is exactly "English".
        const englishEls = [];

        for (
            const el
            of document.querySelectorAll(
                'body *'
            )
        ) {{
            const own =
                ownText(el);

            const full =
                normalize(
                    el.innerText
                );

            if (
                /^English$/i.test(own)
                ||
                /^English$/i.test(full)
            ) {{
                englishEls.push(el);
            }}
        }}

        const candidates = [];

        for (
            const englishEl
            of englishEls
        ) {{
            const item =
                candidateRowFromEnglish(
                    englishEl
                );

            if (item) {{
                candidates.push(item);
            }}
        }}

        // Fallback: scan smaller DOM blocks directly if "English" is rendered
        // inside an icon/control wrapper instead of its own element.
        if (!candidates.length) {{
            const selectors = [
                'li',
                'tr',
                'article',
                '[class*="document" i]',
                '[class*="result" i]',
                '[class*="entry" i]',
                '[class*="item" i]',
                '[class*="list" i] > div',
                '[class*="row" i]'
            ];

            const visited =
                new Set();

            for (
                const selector
                of selectors
            ) {{
                for (
                    const node
                    of document.querySelectorAll(
                        selector
                    )
                ) {{
                    if (
                        visited.has(
                            node
                        )
                    ) {{
                        continue;
                    }}

                    visited.add(
                        node
                    );

                    const text =
                        normalize(
                            node.innerText
                        );

                    if (
                        !text
                        ||
                        text.length < 15
                        ||
                        text.length > 4500
                        ||
                        !/\\bEnglish\\b/i.test(text)
                    ) {{
                        continue;
                    }}

                    const numbers =
                        text.match(
                            /\\b\\d{{7,10}}\\b/g
                        )
                        || [];

                    const uniqueNumbers =
                        [...new Set(numbers)];

                    if (
                        uniqueNumbers.length
                        !==
                        1
                    ) {{
                        continue;
                    }}

                    const hasMeta =
                        /\\b\\d{{1,2}}\\/\\d{{4}}\\b/
                        .test(text)
                        ||
                        /\\b\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)\\b/i
                        .test(text);

                    if (!hasMeta) {{
                        continue;
                    }}

                    const section =
                        sectionBefore(
                            node
                        );

                    if (!section) {{
                        continue;
                    }}

                    candidates.push({{
                        node,
                        text,
                        documentNumber:
                            uniqueNumbers[0],
                        section:
                            section.section,
                        category:
                            section.category
                    }});
                }}
            }}
        }}

        // Deduplicate by document number, retaining the smallest real row.
        candidates.sort(
            (a, b) =>
                a.text.length
                -
                b.text.length
        );

        const best =
            new Map();

        for (
            const item
            of candidates
        ) {{
            if (
                !best.has(
                    item.documentNumber
                )
            ) {{
                best.set(
                    item.documentNumber,
                    item
                );
            }}
        }}

        const output = [];
        let index = 0;

        for (
            const item
            of best.values()
        ) {{
            const node =
                item.node;

            const scrapeId =
                'sew_doc_'
                +
                Date.now()
                +
                '_'
                +
                index++;

            node.setAttribute(
                'data-sew-scrape-id',
                scrapeId
            );

            const lines =
                (node.innerText || '')
                .split(/\\n+/)
                .map(normalize)
                .filter(Boolean);

            let title = '';

            for (
                const line
                of lines
            ) {{
                if (
                    /^English$/i.test(
                        line
                    )
                ) {{
                    continue;
                }}

                if (
                    /\\b\\d{{1,2}}\\/\\d{{4}}\\b/
                    .test(line)
                    &&
                    /\\b\\d{{7,10}}\\b/
                    .test(line)
                ) {{
                    continue;
                }}

                if (
                    /^\\d+(?:\\.\\d+)?\\s*(?:KB|MB|GB)$/i
                    .test(line)
                ) {{
                    continue;
                }}

                if (
                    /^Show other/i.test(
                        line
                    )
                ) {{
                    continue;
                }}

                if (
                    /^Download selection/i.test(
                        line
                    )
                ) {{
                    continue;
                }}

                if (
                    SECTION_MAP[
                        line.toLowerCase()
                    ]
                ) {{
                    continue;
                }}

                title = line;
                break;
            }}

            const controls =
                [...node.querySelectorAll(
                    'a[href],button,[role="button"]'
                )]
                .map(
                    (el, idx) => {{
                        const id =
                            scrapeId
                            +
                            '_ctrl_'
                            +
                            idx;

                        el.setAttribute(
                            'data-sew-control-id',
                            id
                        );

                        return {{
                            id,
                            href:
                                el.href
                                ||
                                '',
                            text:
                                normalize(
                                    el.innerText
                                ),
                            title:
                                normalize(
                                    el.getAttribute(
                                        'title'
                                    )
                                ),
                            aria:
                                normalize(
                                    el.getAttribute(
                                        'aria-label'
                                    )
                                ),
                            className:
                                String(
                                    el.className
                                    ||
                                    ''
                                ),
                            html:
                                String(
                                    el.innerHTML
                                    ||
                                    ''
                                ).slice(
                                    0,
                                    1200
                                ),
                            download:
                                el.hasAttribute(
                                    'download'
                                )
                        }};
                    }}
                );

            output.push({{
                scrapeId,
                title,
                documentNumber:
                    item.documentNumber,
                section:
                    item.section,
                category:
                    item.category,
                text:
                    item.text,
                controls
            }});
        }}

        return output;
    }}
    """

    try:
        rows = page.evaluate(
            script
        )

    except Exception as error:
        log_error(
            f"extract_rows_from_page | "
            f"{product_name} | "
            f"{documentation_option} | "
            f"{error}"
        )

        rows = []

    output = []

    for row in rows:
        title = normalize_space(
            row.get(
                "title",
                "",
            )
        )

        row_text = normalize_space(
            row.get(
                "text",
                "",
            )
        )

        if not title:
            continue

        # The result page was reached through the exact product page's
        # Documentation option, so it is already strongly product-filtered.
        #
        # Prefer an explicit product-name match, but do NOT throw away a row
        # solely because an older SEW manual title uses a type code/model code
        # rather than the marketing product name.
        product_match = text_matches_product(
            product_name,
            (
                f"{title} "
                f"{row_text}"
            ),
        )

        if not product_match:
            # Keep filtered product-page results unless they are clearly about
            # a different major SEW product family.
            other_families = (
                "MOVITRAC",
                "MOVIDRIVE",
                "MOVIAXIS",
                "MOVIFIT",
                "MOVIMOT",
                "MOVIPRO",
                "MOVI-SWITCH",
            )

            wanted_tokens = {
                re.sub(
                    r"[^A-Z0-9]+",
                    "",
                    alias.upper(),
                )
                for alias
                in aliases_for_product(
                    product_name
                )
            }

            row_upper = row_text.upper()

            foreign_family = False

            for family in other_families:
                if (
                    family in row_upper
                    and
                    not any(
                        family.replace(
                            "-",
                            ""
                        )
                        in token
                        for token
                        in wanted_tokens
                    )
                ):
                    foreign_family = True
                    break

            if foreign_family:
                continue

        output.append(
            SewDocument(
                title=title,
                document_number=(
                    row.get(
                        "documentNumber",
                        "",
                    )
                ),
                category=(
                    row.get(
                        "category",
                        "",
                    )
                ),
                section=(
                    row.get(
                        "section",
                        "",
                    )
                ),
                scrape_id=(
                    row.get(
                        "scrapeId",
                        "",
                    )
                ),
                search_term=(
                    documentation_option
                ),
                row_text=row_text,
            )
        )

    return output

def get_row_controls(
    page,
    document: SewDocument,
) -> list[dict]:
    row = page.locator(
        f'[data-sew-scrape-id="{document.scrape_id}"]'
    )

    if row.count() == 0:
        return []

    try:
        return row.evaluate(
            """
            node => [...node.querySelectorAll(
                'a[href],button,[role="button"]'
            )].map(el => ({
                selectorId:
                    el.getAttribute(
                        'data-sew-control-id'
                    ) || '',
                href:
                    el.href || '',
                text:
                    (el.innerText || '')
                    .replace(/\\s+/g, ' ')
                    .trim(),
                title:
                    (el.getAttribute('title') || '')
                    .replace(/\\s+/g, ' ')
                    .trim(),
                aria:
                    (el.getAttribute('aria-label') || '')
                    .replace(/\\s+/g, ' ')
                    .trim(),
                className:
                    String(el.className || ''),
                html:
                    String(el.innerHTML || '')
                    .slice(0, 1000),
                download:
                    el.hasAttribute('download')
            }))
            """
        )

    except Exception:
        return []


def score_control(
    control: dict,
) -> int:
    blob = " ".join(
        [
            str(
                control.get(
                    "text",
                    "",
                )
            ),
            str(
                control.get(
                    "title",
                    "",
                )
            ),
            str(
                control.get(
                    "aria",
                    "",
                )
            ),
            str(
                control.get(
                    "className",
                    "",
                )
            ),
            str(
                control.get(
                    "html",
                    "",
                )
            ),
            str(
                control.get(
                    "href",
                    "",
                )
            ),
        ]
    ).lower()

    score = 0

    if control.get(
        "download"
    ):
        score += 30

    if "download" in blob:
        score += 25

    if "icon-download" in blob:
        score += 25

    if "fa-download" in blob:
        score += 25

    if "arrow_down" in blob:
        score += 15

    if "arrow-down" in blob:
        score += 15

    if "forward" in blob:
        score -= 30

    if "details" in blob:
        score -= 20

    if "next" in blob:
        score -= 20

    if "chevron" in blob:
        score -= 10

    return score


# ============================================================
# DOWNLOAD METHODS
# ============================================================

def pdf_from_direct_url(
    context,
    url: str,
    referer: str,
) -> bytes | None:
    if (
        not url
        or
        not is_sew_url(
            url
        )
    ):
        return None

    try:
        response = context.request.get(
            url,
            headers={
                "Referer":
                    referer,
                "Accept":
                    "application/pdf,"
                    "application/octet-stream;q=0.9,"
                    "*/*;q=0.8",
            },
            timeout=DOWNLOAD_TIMEOUT_MS,
            fail_on_status_code=False,
            max_redirects=15,
        )

        if response.status >= 400:
            return None

        body = response.body()

        return (
            body
            if valid_pdf(
                body
            )
            else None
        )

    except Exception:
        return None


def click_download_control(
    page,
    document: SewDocument,
) -> bytes | None:
    controls = get_row_controls(
        page,
        document,
    )

    ranked = []

    for control in controls:
        score = score_control(
            control
        )

        if score > 0:
            ranked.append(
                (
                    score,
                    control,
                )
            )

    ranked.sort(
        key=lambda item:
            item[0],
        reverse=True,
    )

    # Try direct hrefs first.
    for _, control in ranked:
        href = normalize_space(
            control.get(
                "href",
                "",
            )
        )

        if href:
            body = pdf_from_direct_url(
                page.context,
                href,
                page.url,
            )

            if body:
                return body

    # Click likely red download controls.
    for _, control in ranked[:4]:
        control_id = control.get(
            "selectorId",
            "",
        )

        if not control_id:
            continue

        locator = page.locator(
            f'[data-sew-control-id="{control_id}"]'
        )

        if locator.count() == 0:
            continue

        try:
            with page.expect_download(
                timeout=15000,
            ) as info:
                locator.click(
                    force=True,
                    timeout=3500,
                )

            download = info.value

            path = download.path()

            if path:
                body = Path(
                    path
                ).read_bytes()

                if valid_pdf(
                    body
                ):
                    return body

        except PlaywrightTimeoutError:
            pass

        except Exception:
            pass

    return None


def zip_selection_fallback(
    page,
    document: SewDocument,
) -> bytes | None:
    """
    Select one row and use SEW's red:
        Download selection as a ZIP file
    """

    row = page.locator(
        f'[data-sew-scrape-id="{document.scrape_id}"]'
    )

    if row.count() == 0:
        return None

    checkbox = row.locator(
        'input[type="checkbox"]'
    ).first

    try:
        if checkbox.count() == 0:
            return None

        if not checkbox.is_checked():
            checkbox.check(
                force=True,
            )

        page.wait_for_timeout(
            200
        )

    except Exception:
        return None

    try:
        buttons = page.get_by_text(
            re.compile(
                r"^Download selection as a ZIP file$",
                re.IGNORECASE,
            )
        )

        for index in range(
            min(
                buttons.count(),
                10,
            )
        ):
            button = buttons.nth(index)

            try:
                if not button.is_visible():
                    continue

                with page.expect_download(
                    timeout=25000,
                ) as info:
                    button.click(
                        force=True,
                        timeout=3500,
                    )

                download = info.value

                path = download.path()

                if not path:
                    continue

                blob = Path(
                    path
                ).read_bytes()

                if valid_pdf(
                    blob
                ):
                    return blob

                if not blob.startswith(
                    b"PK"
                ):
                    continue

                with zipfile.ZipFile(
                    io.BytesIO(
                        blob
                    )
                ) as archive:
                    pdf_members = [
                        name
                        for name
                        in archive.namelist()
                        if name.lower().endswith(
                            ".pdf"
                        )
                    ]

                    if not pdf_members:
                        continue

                    preferred = None

                    for name in pdf_members:
                        if (
                            document.document_number
                            in name
                        ):
                            preferred = name
                            break

                    chosen = (
                        preferred
                        or
                        pdf_members[0]
                    )

                    body = archive.read(
                        chosen
                    )

                    if valid_pdf(
                        body
                    ):
                        return body

            except Exception:
                continue

    finally:
        try:
            if checkbox.is_checked():
                checkbox.uncheck(
                    force=True,
                )
        except Exception:
            pass

    return None


# ============================================================
# SCRAPE ONE DOCUMENTATION OPTION
# ============================================================

def scrape_documentation_option(
    context,
    product_name: str,
    product_url: str,
    option_text: str,
) -> tuple[
    list[SewDocument],
    object,
]:
    page, success = open_filtered_results_for_option(
        context,
        product_url,
        option_text,
    )

    if not success:
        return [], page

    select_target_documentation_types(
        page
    )

    click_show_all(
        page
    )

    slow_scroll(
        page,
        20,
    )

    documents = extract_rows_from_page(
        page,
        product_name,
        option_text,
    )

    print(
        f"    {option_text}: "
        f"{len(documents)} target English rows"
    )

    if not documents:
        try:
            DEBUG_FOLDER.mkdir(
                parents=True,
                exist_ok=True,
            )

            diagnostic = (
                DEBUG_FOLDER
                /
                (
                    clean_name(
                        product_name
                    )
                    + "_"
                    + clean_name(
                        option_text
                    )
                    + "_ZERO_ROWS.txt"
                )
            )

            parts = [
                f"PRODUCT: {product_name}",
                f"OPTION: {option_text}",
                f"TOP URL: {page.url}",
                "",
            ]

            for frame_index, frame in enumerate(
                page.frames
            ):
                try:
                    body = normalize_space(
                        frame.locator(
                            "body"
                        ).inner_text(
                            timeout=4000
                        )
                    )
                except Exception:
                    body = ""

                parts.extend(
                    [
                        "=" * 80,
                        f"FRAME {frame_index}",
                        f"URL: {frame.url}",
                        "=" * 80,
                        body,
                        "",
                    ]
                )

            diagnostic.write_text(
                "\n".join(
                    parts
                ),
                encoding="utf-8",
            )

        except Exception:
            pass

    return (
        documents,
        page,
    )

def get_product_documentation_options(
    context,
    product_url: str,
) -> list[str]:
    page = context.new_page()

    try:
        response = page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )

        page.wait_for_timeout(
            1100
        )

        if (
            response is not None
            and
            response.status >= 400
        ):
            return []

        options = get_documentation_options(
            page
        )

        return options

    except Exception:
        return []

    finally:
        try:
            page.close()
        except Exception:
            pass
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
        / "_sew_manifest_FIXED.json"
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
    document: SewDocument,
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
                &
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
# DEBUG
# ============================================================

def write_debug_report(
    product_name: str,
    all_documents: list[SewDocument],
    records: list[dict],
    terms: list[str],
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
        f"ALIASES: {aliases_for_product(product_name)}",
        f"DOCUMENTATION OPTIONS: {terms}",
        "",
        f"TARGET DOCUMENT ROWS: {len(all_documents)}",
        "",
    ]

    for index, document in enumerate(
        all_documents,
        1,
    ):
        lines.extend(
            [
                (
                    f"{index}. "
                    f"[{document.category}] "
                    f"{document.title}"
                ),
                (
                    f"SEW Document Number: "
                    f"{document.document_number}"
                ),
                (
                    f"Section: "
                    f"{document.section}"
                ),
                (
                    f"Search term: "
                    f"{document.search_term}"
                ),
                (
                    f"Row: "
                    f"{document.row_text[:1500]}"
                ),
                "",
            ]
        )

    lines.extend(
        [
            "=" * 76,
            "DOWNLOAD RESULTS",
            "=" * 76,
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
                (
                    f"SEW Document Number: "
                    f"{record.get('document_number','')}"
                ),
                (
                    f"Status: "
                    f"{record.get('status','')}"
                ),
                (
                    f"Local: "
                    f"{record.get('filename','')}"
                ),
                (
                    f"Method: "
                    f"{record.get('method','')}"
                ),
                (
                    f"Remark: "
                    f"{record.get('remark','')}"
                ),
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
            "width": 1600,
            "height": 1050,
        },
        locale="en-US",
        accept_downloads=True,
    )

    records = []
    all_documents_by_identity = {}

    try:
        documentation_options = (
            get_product_documentation_options(
                context,
                product_url,
            )
        )

        print(
            f"  Documentation options found: "
            f"{len(documentation_options)}"
        )

        for option in documentation_options:
            print(
                f"    - {option}"
            )

        if not documentation_options:
            remarks = (
                "No Documentation option was detected in the "
                "'What do you want to download?' menu."
            )

            return (
                {
                    "Datasheet": 0,
                    "Manual": 0,
                    "Brochure": 0,
                    "Catalogue": 0,
                    "Total": 0,
                },
                "Review",
                remarks,
            )

        for option_text in documentation_options:
            page = None

            try:
                (
                    documents,
                    page,
                ) = scrape_documentation_option(
                    context,
                    product_name,
                    product_url,
                    option_text,
                )

                for document in documents:
                    all_documents_by_identity[
                        document.identity
                    ] = document

                for document in documents:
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
                            and
                            (
                                folders[
                                    old_category
                                ]
                                / filename
                            ).exists()
                        ):
                            records.append(
                                {
                                    "category":
                                        document.category,
                                    "title":
                                        document.title,
                                    "document_number":
                                        document.document_number,
                                    "status":
                                        "Existing",
                                    "filename":
                                        filename,
                                    "method":
                                        "manifest",
                                    "remark":
                                        "",
                                }
                            )

                            continue

                    print(
                        f"      "
                        f"[{document.category}] "
                        f"{document.title} "
                        f"({document.document_number})"
                    )

                    body = click_download_control(
                        page,
                        document,
                    )

                    method = (
                        "red download control"
                        if body
                        else ""
                    )

                    if not body:
                        body = zip_selection_fallback(
                            page,
                            document,
                        )

                        if body:
                            method = (
                                "SEW ZIP selection fallback"
                            )

                    if not body:
                        records.append(
                            {
                                "category":
                                    document.category,
                                "title":
                                    document.title,
                                "document_number":
                                    document.document_number,
                                "status":
                                    "Failed",
                                "filename":
                                    "",
                                "method":
                                    "",
                                "remark":
                                    "SEW row was detected but the "
                                    "download control and ZIP fallback failed.",
                            }
                        )

                        print(
                            "        DOWNLOAD FAILED"
                        )

                        continue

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
                        f"        "
                        f"{'SAVED' if saved_new else 'EXACT DUPLICATE'}: "
                        f"{filename}"
                    )

                    manifest[
                        "documents"
                    ][
                        document.identity
                    ] = {
                        "category":
                            document.category,
                        "filename":
                            filename,
                        "title":
                            document.title,
                        "document_number":
                            document.document_number,
                        "documentation_option":
                            option_text,
                        "section":
                            document.section,
                        "sha256":
                            file_hash,
                    }

                    manifest[
                        "hashes"
                    ][
                        file_hash
                    ] = {
                        "category":
                            document.category,
                        "filename":
                            filename,
                    }

                    save_manifest(
                        base,
                        manifest,
                    )

                    records.append(
                        {
                            "category":
                                document.category,
                            "title":
                                document.title,
                            "document_number":
                                document.document_number,
                            "status":
                                (
                                    "Saved"
                                    if saved_new
                                    else
                                    "Exact duplicate"
                                ),
                            "filename":
                                filename,
                            "method":
                                method,
                            "remark":
                                "",
                        }
                    )

                    time.sleep(
                        DOWNLOAD_DELAY_SECONDS
                    )

            except Exception as error:
                log_error(
                    f"{product_name} | "
                    f"{option_text} | "
                    f"{error}"
                )

            finally:
                if page is not None:
                    try:
                        page.close()
                    except Exception:
                        pass

        counts = {
            category:
                len(
                    [
                        file
                        for file
                        in folders[
                            category
                        ].glob(
                            f"{category} *.pdf"
                        )
                        if file.is_file()
                    ]
                )
            for category
            in CATEGORIES
        }

        counts[
            "Total"
        ] = sum(
            counts.values()
        )

        all_documents = list(
            all_documents_by_identity.values()
        )

        failed_records = [
            record
            for record
            in records
            if record.get(
                "status"
            )
            ==
            "Failed"
        ]

        remarks = []

        if not all_documents:
            remarks.append(
                "Documentation option(s) were found, but no target English "
                "SEW documents were detected on the filtered result pages."
            )

        if failed_records:
            category_failures = {}

            for record in failed_records:
                category = record[
                    "category"
                ]

                category_failures[
                    category
                ] = (
                    category_failures.get(
                        category,
                        0,
                    )
                    + 1
                )

            remarks.append(
                "Download failures: "
                + ", ".join(
                    f"{category} {count}"
                    for (
                        category,
                        count,
                    )
                    in category_failures.items()
                )
            )

        status = (
            "Complete"
            if (
                all_documents
                and
                not failed_records
            )
            else
            "Review"
        )

        write_debug_report(
            product_name,
            all_documents,
            records,
            documentation_options,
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

    print(
        "=" * 78
    )

    print(
        "SEW-EURODRIVE SCRAPER - FINAL PRODUCT DOCUMENTATION WORKFLOW"
    )

    print(
        "=" * 78
    )

    print(
        f"SEW products in workbook: "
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
                    "#" * 78
                )

                if (
                    not product_url
                    or
                    not is_sew_url(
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
                            "Missing or invalid official SEW product URL.",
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
        "SEW-EURODRIVE RUN FINISHED"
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
