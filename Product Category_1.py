from html import escape
import json
import time
import re
from collections import deque
from pathlib import Path
from urllib.parse import urljoin, urlparse, urlunparse

from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURATION
# ============================================================

START_URL = (
    "https://www.eaton.com/gb/en-gb/products/"
    "asset-maintenance-solutions.html"
)

CTM_URL = (
    "https://www.eaton.com/gb/en-gb/catalog/"
    "asset-maintenance-solutions/"
    "continuous-thermal-monitoring-solutions.html"
)

BRANCHES = {
    "Continuous thermal monitoring solutions": {
        "keywords": [
            "thermal",
            "exertherm",
            "ctm",
            "switchgear-monitoring",
            "mcc-",
            "bus-duct",
        ],
        "seed": CTM_URL,
    },
    "SMP Substation automation platform": {
        "keywords": [
            "smp",
            "substation-automation",
        ],
        "seed": (
            "https://www.eaton.com/gb/en-gb/catalog/"
            "utility-and-grid-solutions/"
            "smp-gateway-automation-platform.html"
        ),
    },
}

EXPECTED_STRUCTURE = {
    "Home": {
        "Products": {
            "Asset maintenance solutions": {
                "Continuous thermal monitoring solutions": {
                    "Eaton Exertherm continuous thermal monitoring solutions": {},
                },
            },
            "Utility & grid solutions": {
                "Grid automation system solutions": {
                    "SMP Substation automation platform": {},
                },
            },
        },
    },
}

EXPECTED_PATHS = {
    "Continuous thermal monitoring solutions": [
        "Home",
        "Products",
        "Asset maintenance solutions",
        "Continuous thermal monitoring solutions",
        "Eaton Exertherm continuous thermal monitoring solutions",
    ],
    "SMP Substation automation platform": [
        "Home",
        "Products",
        "Utility & grid solutions",
        "Grid automation system solutions",
        "SMP Substation automation platform",
    ],
}

EXCLUDED_PATHS = [
    "/company/",
    "/support/",
    "/forms/",
    "/markets/",
    "/digital/",
    "/news-insights/",
]

EXCLUDED_HEADINGS = {
    "home",
    "products",
    "filters",
    "contact us",
    "unexpected error",
    "sign in / register",
}

FILE_EXTENSIONS = (
    ".pdf",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".zip",
)

MAX_DEPTH = 0
MAX_PAGES_PER_BRANCH = 1
PAGE_WAIT_MS = 1800
REQUEST_DELAY = 0.5

OUTPUT_EXCEL = "eaton_asset_maintenance_clean.xlsx"
OUTPUT_JSON = "eaton_asset_maintenance_clean.json"
OUTPUT_HTML = "eaton_asset_maintenance_clean.html"


# ============================================================
# URL FUNCTIONS
# ============================================================

def normalize_url(href, base):

    if not href:
        return ""

    if href.startswith((
        "#",
        "mailto:",
        "tel:",
        "javascript:",
    )):
        return ""

    url = urljoin(base, href)
    parsed = urlparse(url)

    if parsed.netloc.lower() != "www.eaton.com":
        return ""

    if not parsed.path.startswith("/gb/en-gb/"):
        return ""

    return urlunparse((
        "https",
        "www.eaton.com",
        parsed.path,
        "",
        "",
        "",
    ))


def is_document(url):

    return urlparse(url).path.lower().endswith(
        FILE_EXTENSIONS
    )


def is_landing_page_url(url):

    if not url or is_document(url):
        return False

    parsed = urlparse(url)
    path = parsed.path.lower()

    return (
        parsed.netloc.lower() == "www.eaton.com"
        and path.startswith("/gb/en-gb/")
        and "/skupage." not in path
        and not path.endswith(".pdf")
    )


def is_relevant_url(url, branch, parent_url=""):

    if not url or url == START_URL:
        return False

    if is_document(url):
        return False

    path = urlparse(url).path.lower()

    if any(
        excluded in path
        for excluded in EXCLUDED_PATHS
    ):
        return False

    # SKU pages must be discovered from a relevant
    # continuous thermal monitoring page.
    if (
        branch == "Continuous thermal monitoring solutions"
        and "/skupage." in path
    ):
        return bool(
            parent_url
            and parent_url != START_URL
        )

    if "/asset-maintenance-solutions/" not in path:
        return False

    keywords = BRANCHES[branch]["keywords"]

    return any(
        keyword in path
        for keyword in keywords
    )


# ============================================================
# TEXT EXTRACTION
# ============================================================

def clean_text(element):

    if element is None:
        return ""

    return " ".join(
        element.get_text(
            " ",
            strip=True
        ).split()
    )


def normalized_heading(value):

    return re.sub(
        r"[^a-z0-9]+",
        "",
        value.casefold()
    )


def heading_matches(expected, actual):

    expected_text = normalized_heading(expected)
    actual_text = normalized_heading(actual)

    return bool(
        expected_text
        and expected_text in actual_text
    )


def path_matches_expected(expected_path, breadcrumb, page_title):

    breadcrumb_labels = [
        label.strip()
        for label in breadcrumb.split(">")
        if label.strip()
    ]

    actual_index = 0
    for expected_label in expected_path[:-1]:
        while (
            actual_index < len(breadcrumb_labels)
            and not heading_matches(
                expected_label,
                breadcrumb_labels[actual_index]
            )
        ):
            actual_index += 1
        if actual_index >= len(breadcrumb_labels):
            return False
        actual_index += 1

    expected_leaf = expected_path[-1] if expected_path else ""
    return bool(
        expected_leaf
        and (
            heading_matches(expected_leaf, page_title)
            or any(
                heading_matches(expected_leaf, label)
                for label in breadcrumb_labels
            )
        )
    )


def get_main_content(soup):

    selectors = (
        "header, footer, nav, aside, "
        "script, style, noscript, form, "
        '[role="navigation"], '
        '[role="contentinfo"], '
        ".breadcrumb, .breadcrumbs"
    )

    for element in soup.select(selectors):
        element.decompose()

    main = soup.select_one(
        'main, [role="main"], '
        '#main-content, .main-content'
    )

    return main or soup.body or soup


def extract_breadcrumb(soup):

    for selector in (
        ".eaton-breadcrumb",
        ".eaton-breadcrumb__list",
        ".breadcrumb",
        ".breadcrumbs",
        '[aria-label="Breadcrumb"]',
        '[aria-label="breadcrumbs"]',
    ):

        container = soup.select_one(selector)

        if container:

            labels = []

            breadcrumb_items = container.select(
                ".eaton-breadcrumb__list-item, li"
            )
            if not breadcrumb_items:
                breadcrumb_items = container.select("a, span")

            for element in breadcrumb_items:

                label = clean_text(element)

                if (
                    label
                    and label not in labels
                ):
                    labels.append(label)

            if labels:
                return " > ".join(labels)

    return ""


# ============================================================
# DISCOVER THE TWO PRODUCT RESULTS
# ============================================================

def discover_products(page):

    print("\nOpening Asset maintenance solutions...")

    page.goto(
        START_URL,
        wait_until="domcontentloaded",
        timeout=60000
    )

    page.wait_for_timeout(4000)

    # Trigger lazy-loaded product cards.
    for _ in range(5):

        page.mouse.wheel(0, 850)
        page.wait_for_timeout(700)

    soup = BeautifulSoup(
        page.content(),
        "html.parser"
    )

    discovered = {}
    click_targets = {}

    for anchor in soup.select("a[href]"):

        label = clean_text(anchor)
        normalized_label = label.casefold()

        url = normalize_url(
            anchor.get("href"),
            START_URL
        )

        if not url:
            continue

        if (
            "continuous thermal monitoring" in normalized_label
            or "exertherm" in normalized_label
        ):

            branch = (
                "Continuous thermal monitoring solutions"
            )

            if is_landing_page_url(url):
                discovered.setdefault(
                    branch,
                    url
                )
                click_targets.setdefault(
                    branch,
                    {
                        "label": label,
                        "url": url,
                    }
                )

        if (
            "smp" in normalized_label
            or "substation automation platform" in normalized_label
        ):

            branch = (
                "SMP Substation automation platform"
            )

            if is_landing_page_url(url):
                discovered.setdefault(
                    branch,
                    url
                )
                click_targets.setdefault(
                    branch,
                    {
                        "label": label,
                        "url": url,
                    }
                )

    result_records = page.locator(
        "atomic-result"
    ).evaluate_all(
        """elements => elements.map(element => {
            const result = element.data || {};
            const raw = result.raw || {};
            return {
                label: raw.p_navigation_title || result.title || "",
                url: result.clickUri || result.uri || ""
            };
        })"""
    )

    for record in result_records:

        label = record["label"].casefold()
        url = normalize_url(record["url"], START_URL)

        if not url or not is_landing_page_url(url):
            continue

        if "continuous thermal monitoring" in label or "exertherm" in label:
            branch = "Continuous thermal monitoring solutions"
        elif "smp" in label or "substation automation platform" in label:
            branch = "SMP Substation automation platform"
        else:
            continue

        discovered.setdefault(branch, url)

    for branch, config in BRANCHES.items():
        if config["seed"]:
            discovered.setdefault(branch, config["seed"])

    return discovered, click_targets


def verify_product_clicks(page, click_targets):

    audits = []

    for branch in BRANCHES:

        target = click_targets.get(branch)
        audit = {
            "branch": branch,
            "expected_heading": branch,
            "expected_path": " > ".join(
                EXPECTED_PATHS.get(branch, [])
            ),
            "clicked_heading": "",
            "visible_candidate_heading": "",
            "clicked_heading_matches": False,
            "click_performed": False,
            "target_url": target["url"] if target else "",
            "actual_url": "",
            "actual_title": "",
            "actual_breadcrumb": "",
            "matches_expected": False,
            "path_matches_expected": False,
            "redirected": False,
            "status": "not_found",
            "error": "",
        }

        if not target:
            audits.append(audit)
            continue

        try:
            page.goto(
                START_URL,
                wait_until="domcontentloaded",
                timeout=60000
            )
            page.wait_for_timeout(2500)

            anchors = page.locator("a[href]").evaluate_all(
                """elements => elements.map(element => ({
                    href: element.href,
                    label: element.innerText || element.textContent || "",
                    target: element.target || "",
                    visible: !!(
                        element.getClientRects().length
                        && getComputedStyle(element).visibility !== "hidden"
                        && getComputedStyle(element).display !== "none"
                    )
                }))"""
            )

            matching_anchor = None
            matching_index = None
            hidden_heading_found = False
            visible_candidate = None
            visible_candidate_index = None

            for index, anchor in enumerate(anchors):
                anchor_url = normalize_url(
                    anchor["href"],
                    START_URL
                )
                if anchor_url != target["url"]:
                    continue
                if heading_matches(branch, anchor["label"]):
                    if not anchor["visible"]:
                        hidden_heading_found = True
                        continue
                    matching_anchor = anchor
                    matching_index = index
                    break
                if anchor["visible"] and anchor["label"].strip():
                    visible_candidate = anchor
                    visible_candidate_index = index

            if matching_anchor is None:
                if visible_candidate:
                    audit["visible_candidate_heading"] = " ".join(
                        visible_candidate["label"].split()
                    )
                    audit["error"] = (
                        "The expected heading was not visible. The visible "
                        f"link labeled '{audit['visible_candidate_heading']}' "
                        "points to the same destination and will be checked "
                        "separately."
                    )
                    matching_anchor = visible_candidate
                    matching_index = visible_candidate_index
                elif hidden_heading_found:
                    audit["status"] = "not_found"
                    audit["error"] = (
                        "The expected heading exists only in a hidden link; "
                        "no visible matching heading was clicked."
                    )
                else:
                    audit["status"] = "heading_mismatch"
                    audit["error"] = (
                        "No visible link to the destination had the "
                        "expected heading."
                    )
                if matching_anchor is None:
                    audits.append(audit)
                    continue

            audit["clicked_heading"] = " ".join(
                matching_anchor["label"].split()
            )
            audit["clicked_heading_matches"] = heading_matches(
                branch,
                audit["clicked_heading"]
            )
            if not audit["clicked_heading_matches"] and not audit["error"]:
                audit["error"] = (
                    "The visible link heading did not match the expected "
                    f"heading '{branch}'."
                )

            destination_pages = []
            popup_handler = destination_pages.append
            page.on("popup", popup_handler)
            try:
                page.locator("a[href]").nth(matching_index).click(
                    timeout=15000
                )
            finally:
                page.remove_listener("popup", popup_handler)

            audit["click_performed"] = True
            page.wait_for_timeout(PAGE_WAIT_MS)

            destination = (
                destination_pages[-1]
                if destination_pages
                else page
            )
            destination.wait_for_load_state(
                "domcontentloaded",
                timeout=30000
            )

            result = extract_page(
                destination.content(),
                destination.url,
                branch,
                0
            )
            audit["actual_url"] = destination.url
            audit["actual_title"] = result["title"]
            audit["actual_breadcrumb"] = result["breadcrumb"]

            audit["redirected"] = (
                normalize_url(destination.url, START_URL)
                != target["url"]
            )
            expected_path = EXPECTED_PATHS.get(branch, [])
            expected_path_matches = path_matches_expected(
                expected_path,
                result["breadcrumb"],
                result["title"]
            )
            expected_nodes = {
                normalized_heading(label)
                for label in expected_path
            }
            other_expected_nodes = {
                normalized_heading(label)
                for path in EXPECTED_PATHS.values()
                for label in path
                if normalized_heading(label) not in expected_nodes
            }
            wrong_branch_in_breadcrumb = any(
                node in normalized_heading(result["breadcrumb"])
                for node in other_expected_nodes
            )
            audit["path_matches_expected"] = (
                expected_path_matches
                and not audit["redirected"]
                and not wrong_branch_in_breadcrumb
            )
            audit["matches_expected"] = (
                audit["path_matches_expected"]
                and audit["clicked_heading_matches"]
            )
            if (
                audit["redirected"]
                or not expected_path_matches
                or wrong_branch_in_breadcrumb
            ):
                audit["status"] = "redirected"
            elif not audit["clicked_heading_matches"]:
                audit["status"] = "heading_mismatch"
            else:
                audit["status"] = "verified"

            if destination is not page:
                destination.close()

        except Exception as error:
            audit["status"] = "navigation_error"
            audit["error"] = str(error)[:300]

        audits.append(audit)

    return audits


# ============================================================
# PAGE EXTRACTION
# ============================================================

def extract_page(html, url, branch, depth):

    soup = BeautifulSoup(
        html,
        "html.parser"
    )

    title_element = soup.select_one("h1")

    if title_element:
        page_title = clean_text(title_element)
    elif soup.title:
        page_title = clean_text(soup.title)
    else:
        page_title = url

    breadcrumb = extract_breadcrumb(soup)

    main = get_main_content(soup)

    headings = []
    paragraphs = []
    links = []
    resources = []

    seen_headings = set()

    # --------------------------------------------------------
    # HEADINGS
    # --------------------------------------------------------

    heading_elements = [title_element] if title_element else []

    for heading in heading_elements:

        value = clean_text(heading)

        if not value:
            continue

        if len(value) > 250:
            continue

        if value.lower() in EXCLUDED_HEADINGS:
            continue

        key = (
            heading.name,
            value.lower()
        )

        if key in seen_headings:
            continue

        seen_headings.add(key)

        headings.append({
            "level": int(heading.name[1]),
            "heading": value,
        })

    return {
        "branch": branch,
        "title": page_title,
        "breadcrumb": breadcrumb,
        "url": url,
        "depth": depth,
        "headings": headings,
        "paragraphs": paragraphs,
        "links": links,
        "resources": resources,
    }


# ============================================================
# EXCEL EXPORT
# ============================================================

def save_excel(pages, links, resources, errors):

    workbook = Workbook()

    # --------------------------------------------------------
    # HIERARCHY
    # --------------------------------------------------------

    ws = workbook.active
    ws.title = "Hierarchy"

    ws.append([
        "Branch",
        "Breadcrumb",
        "Page Title",
        "Heading Level",
        "Heading",
        "Page URL",
        "Crawl Depth",
    ])

    for page in pages:

        ws.append([
            page["branch"],
            page.get("breadcrumb", ""),
            page["title"],
            1,
            page["title"],
            page["url"],
            page["depth"],
        ])

        for heading in page["headings"]:

            if heading["heading"] == page["title"]:
                continue

            ws.append([
                page["branch"],
                page.get("breadcrumb", ""),
                page["title"],
                heading["level"],
                heading["heading"],
                page["url"],
                page["depth"],
            ])

    # --------------------------------------------------------
    # PAGE CONTENT
    # --------------------------------------------------------

    ws = workbook.create_sheet("Page Content")

    ws.append([
        "Branch",
        "Page Title",
        "Page URL",
        "Crawl Depth",
        "Extracted Text",
    ])

    for page in pages:

        content = "\n".join(
            page["paragraphs"]
        )

        ws.append([
            page["branch"],
            page["title"],
            page["url"],
            page["depth"],
            content[:32000],
        ])

    # --------------------------------------------------------
    # RELEVANT LINKS
    # --------------------------------------------------------

    ws = workbook.create_sheet("Relevant Links")

    ws.append([
        "Branch",
        "Source Page",
        "Link Text",
        "Target URL",
    ])

    for link in links:

        ws.append([
            link["branch"],
            link["source_page"],
            link["label"],
            link["url"],
        ])

    # --------------------------------------------------------
    # RESOURCES
    # --------------------------------------------------------

    ws = workbook.create_sheet("Resources")

    ws.append([
        "Branch",
        "Source Page",
        "Resource Name",
        "Resource URL",
    ])

    for resource in resources:

        ws.append([
            resource["branch"],
            resource["source_page"],
            resource["label"],
            resource["url"],
        ])

    # --------------------------------------------------------
    # CRAWL LOG
    # --------------------------------------------------------

    ws = workbook.create_sheet("Crawl Log")

    ws.append([
        "URL",
        "Status / Error",
    ])

    for error in errors:

        ws.append([
            error["url"],
            error["error"],
        ])

    # --------------------------------------------------------
    # SUMMARY
    # --------------------------------------------------------

    ws = workbook.create_sheet("Summary")

    ws.append([
        "Metric",
        "Count",
    ])

    ws.append([
        "Pages",
        len(pages),
    ])

    ws.append([
        "Headings",
        sum(
            len(page["headings"])
            for page in pages
        ),
    ])

    ws.append([
        "Relevant Links",
        len(links),
    ])

    ws.append([
        "Resources",
        len(resources),
    ])

    ws.append([
        "Warnings",
        len(errors),
    ])

    # --------------------------------------------------------
    # CORRECTED EXCEL FORMATTING
    # --------------------------------------------------------

    for sheet in workbook:

        sheet.freeze_panes = "A2"

        sheet.sheet_view.showGridLines = False

        # Format header row.
        for cell in sheet[1]:

            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="075A9D"
            )

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.alignment = Alignment(
                wrap_text=True
            )

        # Set column widths.
        for col_index, column in enumerate(
            sheet.columns,
            start=1
        ):

            preview = list(column)[:150]

            max_length = max(
                (
                    len(str(cell.value or ""))
                    for cell in preview
                ),
                default=15
            )

            width = min(
                65,
                max(15, max_length + 2)
            )

            letter = get_column_letter(
                col_index
            )

            sheet.column_dimensions[
                letter
            ].width = width

        if sheet.title != "Summary":

            sheet.auto_filter.ref = sheet.dimensions

    workbook.save(OUTPUT_EXCEL)

    print(
        f"\nExcel saved: {Path(OUTPUT_EXCEL).resolve()}"
    )


# ============================================================
# JSON EXPORT
# ============================================================

def save_json(pages, links, resources, errors):

    data = {
        "category": "Asset maintenance solutions",
        "country": "United Kingdom",
        "source": START_URL,
        "pages": pages,
        "links": links,
        "resources": resources,
        "errors": errors,
    }

    with open(
        OUTPUT_JSON,
        "w",
        encoding="utf-8"
    ) as file:

        json.dump(
            data,
            file,
            indent=2,
            ensure_ascii=False
        )

    print(
        f"JSON saved: {Path(OUTPUT_JSON).resolve()}"
    )


def save_html(pages, click_audits):

    page_urls = {}
    for page in pages:
        page_urls[normalized_heading(page["title"])] = page["url"]
        breadcrumb_labels = [
            item.strip()
            for item in page.get("breadcrumb", "").split(">")
            if item.strip()
        ]
        if breadcrumb_labels:
            page_urls[
                normalized_heading(breadcrumb_labels[-1])
            ] = page["url"]

    audits_by_branch = {
        audit["branch"]: audit
        for audit in click_audits
    }
    node_path_matches = {}
    for branch, expected_path in EXPECTED_PATHS.items():
        audit = audits_by_branch.get(branch)
        path_matches = bool(
            audit
            and audit["path_matches_expected"]
        )
        for label in expected_path:
            node_path_matches.setdefault(
                normalized_heading(label),
                []
            ).append(path_matches)

    def render_expected_node(label, children):

        nested = ""
        if children:
            nested_nodes = "".join(
                render_expected_node(child_label, child_children)
                for child_label, child_children in children.items()
            )
            nested = f"<ul>{nested_nodes}</ul>"

        target_url = page_urls.get(normalized_heading(label))
        if target_url:
            label_element = (
                f'<a href="{escape(target_url, quote=True)}">'
                f"{escape(label)}</a>"
            )
        else:
            label_element = f"<span>{escape(label)}</span>"

        path_results = node_path_matches.get(
            normalized_heading(label),
            []
        )
        node_class = (
            "expected-correct"
            if any(path_results)
            else "expected-incorrect"
            if path_results
            else "expected-unknown"
        )

        return (
            f'<li class="expected-node {node_class}">'
            f"{label_element}{nested}</li>"
        )

    expected_tree = "".join(
        render_expected_node(label, children)
        for label, children in EXPECTED_STRUCTURE.items()
    )

    status_labels = {
        "verified": "Expected path and heading match",
        "redirected": "Incorrect destination or redirected path",
        "heading_mismatch": "Expected path observed; heading label differs",
        "not_found": "No expected click path found",
        "navigation_error": "No destination path verified",
    }

    audit_items = []
    for audit in click_audits:
        status = audit["status"]
        if audit["path_matches_expected"]:
            css_class = "audit-success"
        else:
            css_class = "audit-incorrect"

        clicked_heading = (
            escape(audit["clicked_heading"])
            if audit["clicked_heading"]
            else "Not clicked"
        )
        heading_match_label = (
            "MATCH"
            if audit["clicked_heading_matches"]
            else (
                "NO MATCH"
                if audit["clicked_heading"]
                else "NOT CLICKED"
            )
        )
        observed_path = (
            audit["actual_breadcrumb"]
            or audit["actual_title"]
            or "No destination observed"
        )
        observed_path = escape(observed_path)
        expected_path = escape(audit["expected_path"])

        actual_url = audit["actual_url"]
        if actual_url:
            escaped_url = escape(actual_url, quote=True)
            destination = (
                f'<a href="{escaped_url}">{escape(actual_url)}</a>'
            )
        else:
            destination = "No destination URL"

        target_url = audit["target_url"]
        if target_url:
            escaped_target_url = escape(target_url, quote=True)
            clicked_link = (
                f'<a href="{escaped_target_url}">'
                f"{escape(target_url)}</a>"
            )
        else:
            clicked_link = "No matching link URL"

        details = (
            f"<p><strong>Expected path:</strong> {expected_path}</p>"
            f"<p><strong>Expected heading:</strong> "
            f"{escape(audit['expected_heading'])}</p>"
            f"<p><strong>Click performed:</strong> "
            f"{'YES' if audit['click_performed'] else 'NO'}</p>"
            f"<p><strong>Clicked heading:</strong> {clicked_heading} "
            f"({heading_match_label})"
            "</p>"
            f"<p><strong>Visible link candidate:</strong> "
            f"{escape(audit['visible_candidate_heading']) or 'None'}</p>"
            f"<p><strong>Clicked link URL:</strong> {clicked_link}</p>"
            f"<p><strong>Observed destination path:</strong> "
            f"{observed_path}</p>"
            f"<p><strong>Destination URL:</strong> {destination}</p>"
        )
        if audit["error"]:
            details += (
                f"<p><strong>Verification detail:</strong> "
                f"{escape(audit['error'])}</p>"
            )

        audit_items.append(
            f'<li class="{css_class}">'
            f"<h3>{escape(audit['branch'])} — "
            f"{escape(status_labels.get(status, status))}</h3>"
            f"{details}</li>"
        )

    document = (
        "<!doctype html>\n"
        '<html lang="en">\n'
        "<head>\n"
        '  <meta charset="utf-8">\n'
        '  <meta name="viewport" content="width=device-width, initial-scale=1">\n'
        "  <title>Asset maintenance solutions navigation audit</title>\n"
        "  <style>\n"
        "    body { font-family: Arial, sans-serif; margin: 2rem; color: #263746; }\n"
        "    h1 { font-size: 1.8rem; font-weight: 500; }\n"
        "    h2 { margin-top: 2rem; }\n"
        "    .legend { color: #52616b; }\n"
        "    .org-chart, .org-chart ul { display: flex; justify-content: center; "
        "list-style: none; margin: 0; padding: 1.5rem 0 0; position: relative; }\n"
        "    .org-chart { justify-content: flex-start; padding-top: 0; }\n"
        "    .org-chart li { align-items: center; display: flex; flex-direction: "
        "column; padding: 1.5rem .75rem 0; position: relative; text-align: center; }\n"
        "    .org-chart li::before, .org-chart li::after { border-top: 1px solid "
        "#9aa9b5; content: ''; position: absolute; right: 50%; top: 0; width: 50%; }\n"
        "    .org-chart li::after { border-left: 1px solid #9aa9b5; left: 50%; "
        "right: auto; }\n"
        "    .org-chart li:only-child::before, .org-chart li:only-child::after { "
        "display: none; }\n"
        "    .org-chart li:first-child::before, .org-chart li:last-child::after { "
        "border: 0; }\n"
        "    .org-chart ul::before { border-left: 1px solid #9aa9b5; content: ''; "
        "height: 1.5rem; left: 50%; position: absolute; top: 0; }\n"
        "    .org-chart > li { padding-left: 0; }\n"
        "    .org-chart > li::before, .org-chart > li::after { display: none; }\n"
        "    .org-chart span, .org-chart a { background: #e8f5e9; "
        "border: 1px solid #2e7d32; "
        "border-radius: 6px; color: #1b5e20; display: block; "
        "max-width: 260px; padding: .8rem 1rem; text-decoration: none; }\n"
        "    .org-chart .expected-incorrect > span, "
        ".org-chart .expected-incorrect > a { background: #ffebee; "
        "border-color: #c62828; color: #8e0000; }\n"
        "    .audit-list { list-style: none; margin: 0; padding: 0; }\n"
        "    .audit-list li { border: 1px solid; border-radius: 6px; "
        "margin: 1rem 0; padding: .5rem 1rem; overflow-wrap: anywhere; }\n"
        "    .audit-list p { margin: .55rem 0; }\n"
        "    .audit-success { background: #e8f5e9; border-color: #2e7d32 !important; }\n"
        "    .audit-incorrect { background: #ffebee; border-color: #c62828 !important; "
        "color: #8e0000; }\n"
        "    a { overflow-wrap: anywhere; }\n"
        "  </style>\n"
        "</head>\n"
        "<body>\n"
        "  <h1>Asset maintenance solutions navigation audit</h1>\n"
        "  <p class=\"legend\">Green marks an expected path observed after a click. "
        "Red marks a path mismatch or a branch with no matching click path. "
        "The clicked heading label is reported separately.</p>\n"
        "  <h2>Expected structure</h2>\n"
        f'  <ul class="org-chart">{expected_tree}</ul>\n'
        "  <h2>Observed click verification</h2>\n"
        f'  <ul class="audit-list">{"".join(audit_items)}</ul>\n'
        "</body>\n"
        "</html>\n"
    )

    with open(
        OUTPUT_HTML,
        "w",
        encoding="utf-8"
    ) as file:
        file.write(document)

    print(
        f"HTML saved: {Path(OUTPUT_HTML).resolve()}"
    )


# ============================================================
# MAIN CRAWLER
# ============================================================

def crawl():

    pages = []
    links = []
    resources = []
    errors = []

    visited_pages = set()
    recorded_links = set()
    recorded_resources = set()

    print("=" * 60)
    print("EATON UK - ASSET MAINTENANCE SOLUTIONS")
    print("TWO-CATEGORY LANDING-PAGE HIERARCHY")
    print("=" * 60)

    with sync_playwright() as playwright:

        browser = playwright.chromium.launch(
            channel="msedge",
            headless=False
        )

        context = browser.new_context(
            locale="en-GB",
            viewport={
                "width": 1440,
                "height": 900,
            }
        )

        page = context.new_page()

        discovered, click_targets = discover_products(page)
        click_audits = verify_product_clicks(
            page,
            click_targets
        )

        print("\nDiscovered branches:")

        for branch, url in discovered.items():

            print(f"\n{branch}")
            print(url)

        # Record any missing branch.
        for branch in BRANCHES:

            if branch not in discovered:

                errors.append({
                    "url": START_URL,
                    "error": (
                        f"Product card not discovered: {branch}"
                    ),
                })

                print(
                    f"\nWARNING: {branch} was not discovered."
                )

        # ----------------------------------------------------
        # PROCESS EACH BRANCH
        # ----------------------------------------------------

        for branch in BRANCHES:

            seed_url = discovered.get(branch)

            if not seed_url:
                continue

            print("\n" + "=" * 60)
            print(f"PROCESSING: {branch}")
            print("=" * 60)

            queue = deque([
                (seed_url, 0)
            ])

            branch_visited = set()

            while (
                queue
                and len(branch_visited)
                < MAX_PAGES_PER_BRANCH
            ):

                current_url, depth = queue.popleft()

                if depth > MAX_DEPTH:
                    continue

                if current_url in visited_pages:
                    continue

                visited_pages.add(current_url)
                branch_visited.add(current_url)

                try:

                    response = page.goto(
                        current_url,
                        wait_until="domcontentloaded",
                        timeout=60000
                    )

                    page.wait_for_timeout(
                        PAGE_WAIT_MS
                    )

                    if (
                        response is not None
                        and response.status >= 400
                    ):

                        raise RuntimeError(
                            f"HTTP {response.status}"
                        )

                    result = extract_page(
                        page.content(),
                        current_url,
                        branch,
                        depth
                    )

                    pages.append(result)

                    print(
                        f"[Depth {depth}] "
                        f"{result['title'][:80]}"
                    )

                    # ----------------------------------------
                    # RECORD RESOURCES
                    # ----------------------------------------

                    for item in result["resources"]:

                        key = (
                            item["branch"],
                            item["url"]
                        )

                        if key in recorded_resources:
                            continue

                        recorded_resources.add(key)

                        resources.append(item)

                    # ----------------------------------------
                    # RECORD RELEVANT LINKS
                    # ----------------------------------------

                    for item in result["links"]:

                        key = (
                            item["branch"],
                            item["url"]
                        )

                        if key not in recorded_links:

                            recorded_links.add(key)

                            links.append(item)

                        if depth >= MAX_DEPTH:
                            continue

                        if item["url"] in visited_pages:
                            continue

                        queue.append((
                            item["url"],
                            depth + 1
                        ))

                except Exception as error:
                    print(f"\nERROR: {current_url}")
                    print(str(error))

                    errors.append({
                        "url": current_url,
                        "error": str(error)[:300],
                    })

                time.sleep(REQUEST_DELAY)

            if queue:

                errors.append({
                    "url": seed_url,
                    "error": (
                        "Branch page limit reached. "
                        "Some pages may remain unexplored."
                    ),
                })

        browser.close()

    # --------------------------------------------------------
    # EXPORT RESULTS
    # --------------------------------------------------------

    save_json(
        pages,
        links,
        resources,
        errors
    )

    save_html(pages, click_audits)

    save_excel(
        pages,
        links,
        resources,
        errors
    )

    print("\n" + "=" * 60)
    print("EXTRACTION COMPLETED")
    print("=" * 60)

    print(
        f"Pages extracted: {len(pages)}"
    )

    print(
        "Headings extracted:",
        sum(
            len(page["headings"])
            for page in pages
        )
    )

    print(
        f"Relevant links: {len(links)}"
    )

    print(
        f"Resources: {len(resources)}"
    )

    print(
        f"Warnings: {len(errors)}"
    )

    print("\nOutput files:")

    print(
        Path(OUTPUT_EXCEL).resolve()
    )

    print(
        Path(OUTPUT_JSON).resolve()
    )

    print(
        Path(OUTPUT_HTML).resolve()
    )


# ============================================================
# RUN
# ============================================================

if __name__ == "__main__":

    crawl()