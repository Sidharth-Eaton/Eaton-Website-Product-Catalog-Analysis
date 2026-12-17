from html import escape
import json
import re
import webbrowser
from pathlib import Path
from urllib.parse import urljoin, urlparse, urlunparse

from bs4 import BeautifulSoup
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURATION
# ============================================================

START_URL = (
    "https://www.eaton.com/gb/en-gb/products/"
    "electrical-circuit-protection.html"
)

PRODUCT_LINK_SELECTOR = "a.tabbed-menu-list__title.desktop.link"

PRODUCT_CATEGORIES = [
    "Circuit breakers",
    "Electronic protection modules",
    "Fuses and fuse holders",
    "Low voltage air circuit breakers",
    "Protective relays and predictive devices",
    "Surge protection",
]

ROOT_PATH = [
    "Home",
    "Products",
    "Electrical circuit protection",
]

# Presence of these tabs marks a DEAD-END product page.
# The script NEVER clicks these tabs.
DEAD_END_TABS = {"OVERVIEW", "MODELS", "RESOURCES", "SUPPORT", "SOLUTIONS", "SPECIFICATIONS"}

PAGE_WAIT_MS = 1400
MAX_CATEGORY_PAGES = 100

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_HTML = BASE_DIR / "eaton_electrical_protection_tree.html"
OUTPUT_JSON = BASE_DIR / "eaton_electrical_protection_tree.json"
OUTPUT_EXCEL = BASE_DIR / "eaton_electrical_protection_tree.xlsx"


# ============================================================
# URL & TEXT HELPERS
# ============================================================

def normalize_url(href, base):
    if not href:
        return ""
    if href.startswith(("#", "mailto:", "tel:", "javascript:")):
        return ""
    url = urljoin(base, href)
    parsed = urlparse(url)
    if (
        parsed.netloc.lower() != "www.eaton.com"
        or not parsed.path.startswith("/gb/en-gb/")
    ):
        return ""
    return urlunparse((
        "https",
        "www.eaton.com",
        parsed.path,
        "",
        "",
        "",
    ))


def normalize_heading(value):
    return re.sub(r"[^a-z0-9]+", "", (value or "").casefold())


def heading_matches(expected, actual):
    expected_text = normalize_heading(expected)
    actual_text = normalize_heading(actual)
    return bool(expected_text and expected_text in actual_text)


def same_heading(expected, actual):
    return normalize_heading(expected) == normalize_heading(actual)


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
        if not container:
            continue
        items = container.select(".eaton-breadcrumb__list-item, li")
        if not items:
            items = container.select("a, span")
        labels = []
        for item in items:
            label = " ".join(item.get_text(" ", strip=True).split())
            if label and label not in labels:
                labels.append(label)
        if labels:
            return " > ".join(labels)
    return ""


def is_dead_end_page(page):
    """
    Detects the OVERVIEW / MODELS / RESOURCES / SUPPORT bar WITHOUT clicking it.
    """
    # Fast check for Eaton's product tab labels in the DOM
    if page.locator(
        'label[for="overview"], label[for="models"], label[for="resources"], label[for="support"]'
    ).count() >= 2:
        return True

    # Fallback check for tab bar link/button text
    try:
        texts = page.locator(
            ".eaton-product-tabs label, .eaton-sub-navigation a, nav a"
        ).all_inner_texts()
        found = {t.strip().upper() for t in texts if t.strip()}
        return len(DEAD_END_TABS.intersection(found)) >= 2
    except Exception:
        return False


def extract_page_details(page):
    soup = BeautifulSoup(page.content(), "html.parser")
    title_element = soup.select_one("h1")
    if title_element:
        title = " ".join(title_element.get_text(" ", strip=True).split())
    elif soup.title:
        title = " ".join(soup.title.get_text(" ", strip=True).split())
    else:
        title = page.url

    return {
        "title": title,
        "breadcrumb": extract_breadcrumb(soup),
        "url": page.url,
    }


def path_matches_expected(expected_path, breadcrumb):
    actual_labels = [
        item.strip()
        for item in breadcrumb.split(">")
        if item.strip()
    ]
    actual_index = 0
    for expected_label in expected_path:
        while (
            actual_index < len(actual_labels)
            and not heading_matches(expected_label, actual_labels[actual_index])
        ):
            actual_index += 1
        if actual_index >= len(actual_labels):
            return False
        actual_index += 1
    return True


# ============================================================
# CATEGORY DISCOVERY & VERIFICATION
# ============================================================

def inspect_product_links(page):
    print("\nOpening Electrical circuit protection...")
    page.goto(START_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(4500)

    return page.locator(PRODUCT_LINK_SELECTOR).evaluate_all(
        """elements => elements.map((element, index) => ({
            index,
            label: (element.innerText || element.textContent || "")
                .trim().replace(/\\s+/g, " "),
            href: element.href,
            visible: !!(
                element.getClientRects().length
                && getComputedStyle(element).visibility !== "hidden"
                && getComputedStyle(element).display !== "none"
            )
        }))"""
    )


def verify_product_links(page, discovered_links):
    audits = []

    for category in PRODUCT_CATEGORIES:
        category_links = [
            link for link in discovered_links
            if same_heading(category, link["label"]) and link["visible"]
        ]

        if not category_links:
            audits.append({
                "category": category,
                "clicked_heading": "",
                "target_url": "",
                "actual_url": "",
                "actual_title": "",
                "actual_breadcrumb": "",
                "expected_path": " > ".join(ROOT_PATH + [category]),
                "observed_path": "",
                "route_matches": False,
                "heading_matches": False,
                "path_matches": False,
                "redirected": False,
                "error": "No visible category link was found.",
            })
            continue

        for link in category_links:
            audit = {
                "category": category,
                "clicked_heading": link["label"],
                "target_url": normalize_url(link["href"], START_URL),
                "actual_url": "",
                "actual_title": "",
                "actual_breadcrumb": "",
                "expected_path": " > ".join(ROOT_PATH + [category]),
                "observed_path": "",
                "route_matches": False,
                "heading_matches": False,
                "path_matches": False,
                "redirected": False,
                "error": "",
            }

            try:
                page.goto(START_URL, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_timeout(1800)

                current_links = page.locator(PRODUCT_LINK_SELECTOR).evaluate_all(
                    """elements => elements.map((element, index) => ({
                        index,
                        label: (element.innerText || element.textContent || "")
                            .trim().replace(/\\s+/g, " "),
                        href: element.href,
                        visible: !!(
                            element.getClientRects().length
                            && getComputedStyle(element).visibility !== "hidden"
                            && getComputedStyle(element).display !== "none"
                        )
                    }))"""
                )

                matching_link = next(
                    (
                        item for item in current_links
                        if item["visible"]
                        and normalize_url(item["href"], START_URL) == audit["target_url"]
                        and same_heading(category, item["label"])
                    ),
                    None
                )

                if matching_link is None:
                    audit["error"] = "The category heading or link changed before click."
                    audits.append(audit)
                    continue

                audit["clicked_heading"] = matching_link["label"]
                page.locator(PRODUCT_LINK_SELECTOR).nth(
                    matching_link["index"]
                ).click(timeout=15000)
                page.wait_for_load_state("domcontentloaded", timeout=30000)
                page.wait_for_timeout(PAGE_WAIT_MS)

                actual = extract_page_details(page)
                audit["actual_url"] = actual["url"]
                audit["actual_title"] = actual["title"]
                audit["actual_breadcrumb"] = actual["breadcrumb"]
                audit["observed_path"] = (
                    actual["breadcrumb"] or actual["title"] or actual["url"]
                )
                audit["redirected"] = (
                    normalize_url(actual["url"], START_URL) != audit["target_url"]
                )
                audit["route_matches"] = (
                    path_matches_expected(ROOT_PATH + [category], actual["breadcrumb"])
                    and not audit["redirected"]
                )
                audit["heading_matches"] = same_heading(category, actual["title"])
                audit["path_matches"] = audit["route_matches"] and audit["heading_matches"]

            except Exception as error:
                audit["error"] = str(error)[:500]

            audits.append(audit)

    return audits


# ============================================================
# LIGHTWEIGHT IN-DEPTH CRAWLER (STOPS AT DEAD END, NO TAB CLICKS)
# ============================================================

def read_category_results(page):
    results = []
    errors = []
    seen_urls = set()
    page_number = 1

    try:
        page.locator("atomic-result").first.wait_for(
            state="attached",
            timeout=20000,
        )
    except PlaywrightTimeoutError:
        body_text = page.locator("body").inner_text()
        if not re.search(r"0\s+Results|No results", body_text, re.IGNORECASE):
            errors.append("The category result list did not load.")
        return results, errors

    while page_number <= MAX_CATEGORY_PAGES:
        page.wait_for_timeout(PAGE_WAIT_MS)
        current_results = page.locator("atomic-result").evaluate_all(
            """elements => elements.map(element => {
                const result = element.result || {};
                return {
                    title: result.title || "",
                    url: result.clickUri || result.uri || ""
                };
            })"""
        )

        for result in current_results:
            title = " ".join(result["title"].split())
            url = normalize_url(result["url"], page.url)
            if not title or not url or url in seen_urls:
                continue
            seen_urls.add(url)
            results.append({
                "title": title,
                "url": url,
                "listing_page": page_number,
            })

        pager = page.locator("atomic-pager")
        if not pager.count():
            break

        next_button = pager.first.evaluate(
            """element => {
                const button = element.shadowRoot
                    && element.shadowRoot.querySelector('button[aria-label="Next"]');
                if (!button || button.disabled) return null;
                button.click();
                return true;
            }"""
        )
        if not next_button:
            break

        first_title = current_results[0]["title"] if current_results else ""
        page_changed = False
        for _ in range(48):
            page.wait_for_timeout(250)
            first_result = page.locator("atomic-result").first
            if (
                first_result.count()
                and first_result.evaluate(
                    "element => (element.result || {}).title || ''"
                ) != first_title
            ):
                page_changed = True
                break
        if not page_changed:
            errors.append(f"Could not verify transition from listing page {page_number}.")
            break

        page_number += 1

    return results, errors


def crawl_dead_end_page(page, category, listed_product):
    """
    Opens the product page, checks breadcrumb & heading, confirms dead end
    (OVERVIEW/MODELS/RESOURCES/SUPPORT bar present), and STOPS immediately
    without clicking any tab.
    """
    expected_path_list = ROOT_PATH + [category, listed_product["title"]]
    node = {
        "category": category,
        "listed_title": listed_product["title"],
        "listed_url": listed_product["url"],
        "listing_page": listed_product["listing_page"],
        "actual_url": "",
        "actual_title": "",
        "breadcrumb": "",
        "breadcrumb_list": [],
        "expected_path": " > ".join(expected_path_list),
        "observed_path": "",
        "is_dead_end": False,
        "path_matches": False,
        "heading_matches": False,
        "error": "",
    }

    try:
        page.goto(listed_product["url"], wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(PAGE_WAIT_MS)

        details = extract_page_details(page)
        node["actual_url"] = details["url"]
        node["actual_title"] = details["title"]
        node["breadcrumb"] = details["breadcrumb"]
        node["breadcrumb_list"] = [
            item.strip() for item in details["breadcrumb"].split(">") if item.strip()
        ]
        node["observed_path"] = details["breadcrumb"] or details["title"] or details["url"]
        node["is_dead_end"] = is_dead_end_page(page)
        node["heading_matches"] = same_heading(node["listed_title"], node["actual_title"])
        node["path_matches"] = (
            path_matches_expected(expected_path_list, node["breadcrumb"])
            and node["heading_matches"]
            and normalize_url(details["url"], listed_product["url"]) == listed_product["url"]
        )
    except Exception as error:
        node["error"] = str(error)[:400]

    return node


def crawl_categories(page, category_audits):
    crawls = []
    seen_categories = set()

    for audit in category_audits:
        if not audit.get("route_matches", audit["path_matches"]) or not audit["actual_url"]:
            continue

        category_url = normalize_url(audit["actual_url"], START_URL)
        category_key = normalize_heading(audit["category"])
        if category_key in seen_categories:
            continue
        seen_categories.add(category_key)

        category_crawl = {
            "category": audit["category"],
            "category_url": category_url,
            "listing_count": 0,
            "items": [],
            "errors": [],
        }

        try:
            page.goto(category_url, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(3000)
            products, listing_errors = read_category_results(page)
            category_crawl["errors"].extend(listing_errors)
            category_crawl["listing_count"] = len(products)
            print(
                f"\nCrawling {audit['category']}: {len(products)} listed product pages",
                flush=True,
            )

            for index, product in enumerate(products, start=1):
                if index == 1 or index % 10 == 0 or index == len(products):
                    print(
                        f" [{index}/{len(products)}] Checking: {product['title']}",
                        flush=True,
                    )
                category_crawl["items"].append(
                    crawl_dead_end_page(page, audit["category"], product)
                )
        except Exception as error:
            category_crawl["errors"].append(str(error)[:400])

        crawls.append(category_crawl)

    return crawls


# ============================================================
# EXCEL & JSON EXPORTS
# ============================================================

def save_excel(audits, crawls):
    workbook = Workbook()
    ws = workbook.active
    ws.title = "Flow Tree"
    ws.append([
        "Category",
        "Breadcrumb Path",
        "Listed Title",
        "Dead-End H1 Heading",
        "Is Dead End (Tabs Found)",
        "Path Matches",
        "URL",
        "Error",
    ])

    for crawl in crawls:
        for item in crawl["items"]:
            ws.append([
                item["category"],
                item["breadcrumb"],
                item["listed_title"],
                item["actual_title"],
                "YES" if item["is_dead_end"] else "NO",
                "YES" if item["path_matches"] else "NO",
                item["actual_url"] or item["listed_url"],
                item["error"],
            ])

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    for cell in ws[1]:
        cell.fill = PatternFill(fill_type="solid", fgColor="075A9D")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(wrap_text=True)

    for col_index, column in enumerate(ws.columns, start=1):
        preview = list(column)[:150]
        max_len = max((len(str(c.value or "")) for c in preview), default=15)
        ws.column_dimensions[get_column_letter(col_index)].width = min(65, max(15, max_len + 2))

    ws.auto_filter.ref = ws.dimensions
    workbook.save(OUTPUT_EXCEL)
    print(f"Excel saved: {OUTPUT_EXCEL}")


def save_json(audits, crawls):
    with open(OUTPUT_JSON, "w", encoding="utf-8") as file:
        json.dump(
            {
                "category": "Electrical circuit protection",
                "source": START_URL,
                "category_audits": audits,
                "category_crawls": crawls,
            },
            file,
            indent=2,
            ensure_ascii=False,
        )
    print(f"JSON saved: {OUTPUT_JSON}")


# ============================================================
# VISUAL FLOW TREE HTML (GREEN = CORRECT, RED = INCORRECT)
# ============================================================

def build_full_tree(audits, crawls):
    """
    Constructs a nested dict tree combining ROOT_PATH -> Category -> Dead-end product nodes.
    """
    tree = {"name": "Home", "url": "", "status": "ok", "dead_end": False, "children": {}}

    def get_or_add(parent, name, url="", status="ok", dead_end=False):
        if name not in parent["children"]:
            parent["children"][name] = {
                "name": name,
                "url": url,
                "status": status,
                "dead_end": dead_end,
                "children": {},
            }
        return parent["children"][name]

    products_node = get_or_add(tree, "Products")
    ecp_node = get_or_add(products_node, "Electrical circuit protection", START_URL)

    audit_by_cat = {a["category"]: a for a in audits}

    for category in PRODUCT_CATEGORIES:
        audit = audit_by_cat.get(category)
        cat_status = "ok" if (audit and audit["path_matches"]) else "bad"
        cat_url = (audit["actual_url"] or audit["target_url"]) if audit else ""
        cat_node = get_or_add(ecp_node, category, cat_url, cat_status, dead_end=False)

        crawl = next((c for c in crawls if c["category"] == category), None)
        if not crawl:
            continue

        for item in crawl["items"]:
            # If Eaton's breadcrumb inserted intermediate sub-categories, preserve them in the tree
            leaf_status = (
                "ok"
                if cat_node["status"] == "ok" and item["path_matches"]
                else "bad"
            )
            leaf_title = item["actual_title"] or item["listed_title"]
            get_or_add(
                cat_node,
                leaf_title,
                item["actual_url"] or item["listed_url"],
                leaf_status,
                dead_end=item["is_dead_end"],
            )

    return tree


def render_tree_node_html(node):
    css_class = "node-ok" if node["status"] == "ok" else "node-bad"
    badge = '<span class="dead-badge">DEAD END</span>' if node["dead_end"] else ""
    label = escape(node["name"])
    if node["url"]:
        content = f'<a href="{escape(node["url"], quote=True)}" target="_blank">{label}</a>{badge}'
    else:
        content = f"<span>{label}</span>{badge}"

    children_html = ""
    if node["children"]:
        inner = "".join(render_tree_node_html(c) for c in node["children"].values())
        children_html = f"<ul>{inner}</ul>"

    return f'<li class="{css_class}"><div class="box">{content}</div>{children_html}</li>'


def save_html(audits, crawls):
    tree = build_full_tree(audits, crawls)
    tree_html = render_tree_node_html(tree)

    total_leaves = sum(len(c["items"]) for c in crawls)
    total_dead_ends = sum(
        sum(1 for i in c["items"] if i["is_dead_end"]) for c in crawls
    )

    document = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <title>Electrical circuit protection — In-Depth Flow Tree</title>
  <style>
    body {{ font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #263746; background: #fafafa; }}
    h1 {{ font-size: 1.6rem; margin-bottom: 6px; }}
    .legend {{ color: #52616b; font-size: 0.92rem; margin-bottom: 20px; }}
    .legend .dot {{ display: inline-block; width: 12px; height: 12px; border-radius: 3px; margin-right: 4px; vertical-align: middle; }}
    .legend .ok {{ background: #e8f5e9; border: 1px solid #2e7d32; }}
    .legend .bad {{ background: #ffebee; border: 1px solid #c62828; }}

    /* Top-down tree with side-by-side branches and a vertical link to each node. */
    .flow-tree, .flow-tree ul {{ list-style: none; margin: 0; padding: 0; }}
    .tree-controls {{ display: flex; align-items: center; gap: 8px; margin-bottom: 8px; }}
    .tree-controls button {{
      padding: 6px 10px; border: 1px solid #8796a2; border-radius: 4px;
      background: #fff; color: #263746; cursor: pointer;
    }}
    .tree-controls button:hover {{ background: #eef3f6; }}
    .tree-zoom-status {{ color: #52616b; font-size: 0.85rem; }}
    .tree-viewport {{
      width: 100%; height: 75vh; max-height: 75vh; box-sizing: border-box;
      overflow: auto; padding: 12px; background: #fff;
    }}
    .flow-tree {{
      display: flex; justify-content: center; align-items: flex-start;
      width: max-content; margin: 0 auto; box-sizing: border-box;
      padding: 18px 12px 24px;
    }}
    .flow-tree li {{
      display: flex; flex-direction: column; align-items: center;
      position: relative; padding: 24px 10px 0; text-align: center;
    }}
    .flow-tree > li {{ flex: 0 0 auto; margin: 0 auto; padding-top: 0; }}
    .flow-tree > li::before, .flow-tree > li::after {{ display: none; }}
    .flow-tree ul {{
      display: flex; justify-content: center; position: relative;
      padding-top: 24px;
    }}
    .flow-tree ul::before {{
      content: ""; position: absolute; top: 0; left: 50%; height: 24px;
      border-left: 2px solid #9aa9b5;
    }}
    .flow-tree li::before, .flow-tree li::after {{
      content: ""; position: absolute; top: 0; width: 50%; height: 24px;
      border-top: 2px solid #9aa9b5;
    }}
    .flow-tree li::before {{ right: 50%; }}
    .flow-tree li::after {{ left: 50%; border-left: 2px solid #9aa9b5; }}
    .flow-tree li:first-child::before {{ border-top: 0; }}
    .flow-tree li:last-child::after {{ border-top: 0; }}
    .flow-tree li:only-child::before {{ display: none; }}
    .flow-tree li:only-child::after {{ border-top: 0; }}
    .flow-tree li.node-ok::after {{ border-left-color: #2e7d32; }}
    .flow-tree li.node-bad::after {{ border-left-color: #c62828; }}
    .box {{
      display: inline-block; padding: 8px 12px; border-radius: 6px;
      border: 1px solid; font-size: 0.9rem; font-weight: 500;
    }}
    .box a {{ text-decoration: none; color: inherit; }}
    .box a:hover {{ text-decoration: underline; }}
    .node-ok > .box {{ background: #e8f5e9; border-color: #2e7d32; color: #1b5e20; }}
    .node-bad > .box {{ background: #ffebee; border-color: #c62828; color: #8e0000; }}
    .dead-badge {{
      display: inline-block; margin-left: 8px; padding: 2px 6px;
      font-size: 0.7rem; font-weight: 700; border-radius: 4px;
      background: #075a9d; color: #fff; vertical-align: middle;
    }}
  </style>
</head>
<body>
  <h1>Electrical circuit protection — In-Depth Flow Tree</h1>
  <p class="legend">
    <span class="dot ok"></span><strong>Green</strong> = Expected path matched &nbsp;&nbsp;
    <span class="dot bad"></span><strong>Red</strong> = Redirect / mismatch / unverified &nbsp;&nbsp;
    | Crawled <strong>{total_leaves}</strong> product pages (<strong>{total_dead_ends}</strong> confirmed dead ends with Overview/Models/Resources/Support bar — tabs not clicked). Scroll inside the tree to view all branches.
  </p>
  <div class="tree-controls">
    <button id="fit-tree" type="button">Fit full tree</button>
    <button id="reset-tree" type="button">Reset size</button>
    <span id="tree-zoom-status" class="tree-zoom-status" aria-live="polite">100% — scroll to explore</span>
  </div>
  <div id="tree-viewport" class="tree-viewport">
    <ul id="flow-tree" class="flow-tree">{tree_html}</ul>
  </div>
  <script>
    const tree = document.getElementById("flow-tree");
    const viewport = document.getElementById("tree-viewport");
    const zoomStatus = document.getElementById("tree-zoom-status");

    document.getElementById("fit-tree").addEventListener("click", () => {{
      tree.style.zoom = "1";
      const availableWidth = viewport.clientWidth - 24;
      const availableHeight = viewport.clientHeight - 24;
      let scale = 1;
      for (let attempt = 0; attempt < 5; attempt += 1) {{
        tree.style.zoom = String(scale);
        const bounds = tree.getBoundingClientRect();
        const correction = Math.min(
          1,
          availableWidth / bounds.width,
          availableHeight / bounds.height
        );
        if (correction >= 0.999) break;
        scale *= correction;
      }}
      tree.style.zoom = String(scale);
      zoomStatus.textContent = `Fit view: ${{Math.round(scale * 100)}}%`;
      viewport.scrollTo(0, 0);
    }});

    document.getElementById("reset-tree").addEventListener("click", () => {{
      tree.style.zoom = "1";
      zoomStatus.textContent = "100% — scroll to explore";
      viewport.scrollTo(0, 0);
    }});
  </script>
</body>
</html>"""

    with open(OUTPUT_HTML, "w", encoding="utf-8") as file:
        file.write(document)
    print(f"HTML saved: {OUTPUT_HTML}")


# ============================================================
# MAIN
# ============================================================

def main():
    print("=" * 60)
    print("EATON UK - ELECTRICAL CIRCUIT PROTECTION")
    print("IN-DEPTH FLOW TREE (NO TAB CLICKS)")
    print("=" * 60)

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            channel="msedge",
            headless=False,
        )
        try:
            page = browser.new_page(
                locale="en-GB",
                viewport={"width": 1440, "height": 900},
            )
            links = inspect_product_links(page)
            audits = verify_product_links(page, links)
            crawls = crawl_categories(page, audits)
        finally:
            browser.close()

    save_json(audits, crawls)
    save_html(audits, crawls)
    save_excel(audits, crawls)

    print("\n" + "=" * 60)
    print("EXTRACTION COMPLETED")
    print("=" * 60)
    for audit in audits:
        result = "MATCH" if audit["path_matches"] else "INCORRECT"
        print(f"{result}: {audit['category']} | {audit['observed_path'] or audit['error']}")

    try:
        webbrowser.open(OUTPUT_HTML.as_uri(), new=2)
    except webbrowser.Error:
        pass


if __name__ == "__main__":
    main()