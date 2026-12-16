from html import escape
import json
import re
from pathlib import Path
from urllib.parse import urljoin, urlparse, urlunparse
import webbrowser

from bs4 import BeautifulSoup
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


START_URL = (
    "https://www.eaton.com/gb/en-gb/products/"
    "electrical-circuit-protection.html"
)

OUTPUT_HTML = "eaton_electrical_circuit_protection_audit.html"
OUTPUT_JSON = "eaton_electrical_circuit_protection_data.json"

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

PAGE_WAIT_MS = 1400
MAX_CATEGORY_PAGES = 100


def normalize_url(href, base):

    if not href:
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

    return re.sub(
        r"[^a-z0-9]+",
        "",
        value.casefold()
    )


def heading_matches(expected, actual):

    expected_text = normalize_heading(expected)
    actual_text = normalize_heading(actual)

    return bool(
        expected_text
        and expected_text in actual_text
    )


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

        items = container.select(
            ".eaton-breadcrumb__list-item, li"
        )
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
            and not heading_matches(
                expected_label,
                actual_labels[actual_index]
            )
        ):
            actual_index += 1

        if actual_index >= len(actual_labels):
            return False

        actual_index += 1

    return True


def inspect_product_links(page):

    page.goto(
        START_URL,
        wait_until="domcontentloaded",
        timeout=60000
    )
    page.wait_for_timeout(4500)

    return page.locator(
        PRODUCT_LINK_SELECTOR
    ).evaluate_all(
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
            if same_heading(category, link["label"])
            and link["visible"]
        ]

        if not category_links:
            audits.append({
                "category": category,
                "clicked_heading": "",
                "target_url": "",
                "actual_url": "",
                "actual_title": "",
                "actual_breadcrumb": "",
                "expected_path": " > ".join(
                    ROOT_PATH + [category]
                ),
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
                "expected_path": " > ".join(
                    ROOT_PATH + [category]
                ),
                "observed_path": "",
                "route_matches": False,
                "heading_matches": False,
                "path_matches": False,
                "redirected": False,
                "error": "",
            }

            try:
                page.goto(
                    START_URL,
                    wait_until="domcontentloaded",
                    timeout=60000
                )
                page.wait_for_timeout(1800)

                current_links = page.locator(
                    PRODUCT_LINK_SELECTOR
                ).evaluate_all(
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
                        and normalize_url(item["href"], START_URL)
                        == audit["target_url"]
                        and same_heading(category, item["label"])
                    ),
                    None
                )

                if matching_link is None:
                    audit["error"] = (
                        "The category heading or link changed before click."
                    )
                    audits.append(audit)
                    continue

                audit["clicked_heading"] = matching_link["label"]
                page.locator(PRODUCT_LINK_SELECTOR).nth(
                    matching_link["index"]
                ).click(timeout=15000)
                page.wait_for_load_state(
                    "domcontentloaded",
                    timeout=30000
                )
                page.wait_for_timeout(PAGE_WAIT_MS)

                actual = extract_page_details(page)
                audit["actual_url"] = actual["url"]
                audit["actual_title"] = actual["title"]
                audit["actual_breadcrumb"] = actual["breadcrumb"]
                audit["observed_path"] = (
                    actual["breadcrumb"]
                    or actual["title"]
                    or actual["url"]
                )
                audit["redirected"] = (
                    normalize_url(actual["url"], START_URL)
                    != audit["target_url"]
                )
                audit["route_matches"] = (
                    path_matches_expected(
                        ROOT_PATH + [category],
                        actual["breadcrumb"]
                    )
                    and not audit["redirected"]
                )
                audit["heading_matches"] = same_heading(
                    category,
                    actual["title"],
                )
                audit["path_matches"] = (
                    audit["route_matches"]
                    and audit["heading_matches"]
                )

            except Exception as error:
                audit["error"] = str(error)[:500]

            audits.append(audit)

    return audits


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
        if not re.search(
            r"0\s+Results|No results",
            body_text,
            re.IGNORECASE,
        ):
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
                    && element.shadowRoot.querySelector(
                        'button[aria-label="Next"]'
                    );
                if (!button || button.disabled) return null;
                button.click();
                return true;
            }"""
        )
        if not next_button:
            break

        first_title = (
            current_results[0]["title"]
            if current_results
            else ""
        )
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
            errors.append(
                f"Could not verify the transition from listing page "
                f"{page_number} to the next page."
            )
            break

        page_number += 1

    if page_number > MAX_CATEGORY_PAGES:
        errors.append("Stopped at the category pagination safety limit.")

    return results, errors


def extract_family_models(page, family):

    model_tab = page.locator('label[for="models"]')
    if not model_tab.count():
        family["models_status"] = "No Models tab found"
        return

    model_tab.click()
    panels = page.locator(".eaton-product-tabs__tab-panel")
    if panels.count() < 2:
        family["models_status"] = "No Models panel found"
        return

    family.setdefault("models_errors", [])
    try:
        page.wait_for_function(
            """() => {
                const panel = document.querySelectorAll(
                    ".eaton-product-tabs__tab-panel"
                )[1];
                return panel && /\\d[\\d,]*\\s+Results?/i.test(panel.innerText);
            }""",
            timeout=12000,
        )
    except PlaywrightTimeoutError:
        family["models_errors"] = [
            "The Models tab did not finish loading its result summary."
        ]
    model_panel = panels.nth(1)
    panel_text = model_panel.inner_text()
    result_match = re.search(
        r"(\d[\d,]*)\s+Results?\b",
        panel_text,
        re.IGNORECASE,
    )
    expected_count = (
        int(result_match.group(1).replace(",", ""))
        if result_match
        else None
    )
    family["models_expected"] = expected_count

    endpoint = ""
    for _ in range(20):
        endpoint = page.evaluate(
            """() => {
                const urls = performance.getEntriesByType("resource")
                    .map(entry => entry.name)
                    .filter(url => url.includes("product_grid.grid.json"));
                return urls.length ? urls[urls.length - 1] : "";
            }"""
        )
        if endpoint:
            break
        page.wait_for_timeout(500)
    endpoint_base = re.sub(
        r"loadMoreOffset\$\d*$",
        "",
        endpoint,
    )
    if not endpoint_base:
        family["models_errors"].append(
            "The Models tab API endpoint was not found."
        )
        family["models"] = page.locator(
            "a.product-card-sku__url-link"
        ).evaluate_all(
            """elements => elements.map(element => {
                const card = element.closest(".product-card-sku");
                const links = card
                    ? [...card.querySelectorAll(
                        "a.product-card-sku__link-item-link"
                    )]
                    : [];
                const actionUrl = label => {
                    const link = links.find(item =>
                        (item.innerText || item.textContent || "")
                            .trim().toLowerCase().includes(label)
                    );
                    return link ? link.href : "";
                };
                return {
                    title: (element.innerText || element.textContent || "")
                        .trim().replace(/\\s+/g, " "),
                    url: element.href,
                    specifications_url: actionUrl("specifications"),
                    resources_url: actionUrl("resources")
                };
            })"""
        )
        family["models_loaded"] = len(family["models"])
        return

    try:
        first_batch = page.evaluate(
            """async base => {
                const response = await fetch(base + "loadMoreOffset$");
                if (!response.ok) {
                    throw new Error("Initial model request returned HTTP "
                        + response.status);
                }
                const data = await response.json();
                return {
                    total_count: Number(data.totalCount || 0),
                    batch_size: (data.siteSearchResults || []).length,
                    models: (data.siteSearchResults || []).map(item => ({
                        title: item.catalogNumber
                            ? item.catalogNumber
                                + (item.modelCode
                                    ? " | ModelCode: " + item.modelCode
                                    : "")
                            : (item.modelCode || item.skuPageUrl || ""),
                        url: item.skuPageUrl || "",
                        specifications_url:
                            item.skuPageSpecificationUrl || "",
                        resources_url: item.skuPageResourcesUrl || ""
                    }))
                };
            }""",
            endpoint_base,
        )
    except Exception as error:
        family["models_errors"].append(
            f"Model API request failed: {str(error)[:450]}"
        )
        family["models"] = []
        family["models_loaded"] = 0
        family["models_expected"] = None
        return

    expected_count = first_batch["total_count"]
    batch_size = first_batch["batch_size"]
    family["models_expected"] = expected_count
    models = list(first_batch["models"])

    if batch_size:
        offsets = list(range(batch_size, expected_count, batch_size))
        for start in range(0, len(offsets), 4):
            batch_offsets = offsets[start:start + 4]
            batches = page.evaluate(
                """async ({base, offsets}) => Promise.all(
                    offsets.map(async offset => {
                        try {
                            const response = await fetch(
                                base + "loadMoreOffset$" + offset
                            );
                            if (!response.ok) {
                                throw new Error("HTTP " + response.status);
                            }
                            const data = await response.json();
                            return {
                                offset,
                                total_count: Number(data.totalCount || 0),
                                models: (data.siteSearchResults || []).map(
                                    item => ({
                                        title: item.catalogNumber
                                            ? item.catalogNumber
                                                + (item.modelCode
                                                    ? " | ModelCode: "
                                                        + item.modelCode
                                                    : "")
                                            : (item.modelCode
                                                || item.skuPageUrl || ""),
                                        url: item.skuPageUrl || "",
                                        specifications_url:
                                            item.skuPageSpecificationUrl || "",
                                        resources_url:
                                            item.skuPageResourcesUrl || ""
                                    })
                                ),
                                error: ""
                            };
                        } catch (error) {
                            return {
                                offset,
                                models: [],
                                error: String(error)
                            };
                        }
                    })
                )""",
                {"base": endpoint_base, "offsets": batch_offsets},
            )
            for batch in batches:
                if batch["error"]:
                    family["models_errors"].append(
                        f"Model page at offset {batch['offset']} failed: "
                        f"{batch['error'][:350]}"
                    )
                else:
                    models.extend(batch["models"])

    unique_models = {}
    for model in models:
        if model["url"]:
            unique_models.setdefault(model["url"], model)
    family["models"] = list(unique_models.values())
    family["models_loaded"] = len(family["models"])
    if (
        expected_count is not None
        and family["models_loaded"] < expected_count
    ):
        family["models_errors"].append(
            "The model API returned fewer unique models than its total count."
        )


def extract_family_resources(page, family):

    resource_tab = page.locator('label[for="resources"]')
    if not resource_tab.count():
        family["resources_status"] = "No Resources tab found"
        family["resources"] = []
        return

    resource_tab.click()
    page.wait_for_timeout(250)
    panels = page.locator(".eaton-product-tabs__tab-panel")
    if panels.count() < 3:
        family["resources_status"] = "No Resources panel found"
        family["resources"] = []
        return

    resource_panel = page.locator(
        ".eaton-product-tabs__tab-panel"
    ).nth(2)
    headings = resource_panel.locator(
        ".secondary-content-accordion__header"
    )

    for index in range(headings.count()):
        heading = headings.nth(index)
        trigger = heading.locator(
            "div.secondary-content-accordion__header--title"
        )
        controls_id = trigger.get_attribute("aria-controls")
        if controls_id:
            content = resource_panel.locator(f"#{controls_id}")
            if content.count() and not content.is_visible():
                trigger.click()
                page.wait_for_timeout(100)

    family["resources"] = resource_panel.evaluate(
        """panel => {
            const normalize = value =>
                (value || "").trim().replace(/\\s+/g, " ");
            const sections = [...panel.querySelectorAll(
                ".secondary-content-accordion__panel"
            )];
            const output = [];
            for (const section of sections) {
                const heading = normalize(
                    section.querySelector(
                        ".secondary-content-accordion__header"
                    )?.innerText
                );
                const items = [...section.querySelectorAll(
                    "li.resource-list__download-item"
                )];
                for (const item of items) {
                    const title = normalize(
                        item.querySelector(".resource-list__title")?.innerText
                    );
                    const links = [...item.querySelectorAll("a[href]")]
                        .map(link => ({
                            text: normalize(link.innerText || link.textContent),
                            url: link.href
                        }));
                    if (links.length) {
                        output.push({section: heading, title, links});
                    }
                }
            }
            return output;
        }"""
    )


def crawl_family(page, category, listed_product):

    family = {
        "listed_title": listed_product["title"],
        "listed_url": listed_product["url"],
        "listing_page": listed_product["listing_page"],
        "actual_url": "",
        "actual_title": "",
        "breadcrumb": "",
        "expected_path": " > ".join(
            ROOT_PATH + [category, listed_product["title"]]
        ),
        "observed_path": "",
        "path_matches": False,
        "heading_matches": False,
        "overview": "",
        "models": [],
        "resources": [],
        "errors": [],
    }

    try:
        page.goto(
            listed_product["url"],
            wait_until="domcontentloaded",
            timeout=60000,
        )
        page.wait_for_timeout(PAGE_WAIT_MS)
        details = extract_page_details(page)
        family["actual_url"] = details["url"]
        family["actual_title"] = details["title"]
        family["breadcrumb"] = details["breadcrumb"]
        family["observed_path"] = (
            details["breadcrumb"]
            or details["title"]
            or details["url"]
        )
        family["heading_matches"] = same_heading(
            family["listed_title"],
            family["actual_title"],
        )
        family["path_matches"] = (
            path_matches_expected(
                ROOT_PATH + [category, family["listed_title"]],
                family["breadcrumb"],
            )
            and family["heading_matches"]
            and normalize_url(details["url"], listed_product["url"])
            == listed_product["url"]
        )

        overview_tab = page.locator('label[for="overview"]')
        panels = page.locator(".eaton-product-tabs__tab-panel")
        if overview_tab.count():
            overview_tab.click()
            page.wait_for_timeout(150)
            if panels.count():
                family["overview"] = " ".join(
                    panels.first.inner_text().split()
                )
        else:
            family["errors"].append("No Overview tab found.")

        try:
            extract_family_models(page, family)
        except Exception as error:
            family["errors"].append(
                f"Models tab inspection failed: {str(error)[:450]}"
            )
        try:
            extract_family_resources(page, family)
        except Exception as error:
            family["errors"].append(
                f"Resources tab inspection failed: {str(error)[:450]}"
            )
    except Exception as error:
        family["errors"].append(str(error)[:500])

    return family


def crawl_categories(page, category_audits):

    crawls = []
    seen_categories = set()

    for audit in category_audits:
        if (
            not audit.get("route_matches", audit["path_matches"])
            or not audit["actual_url"]
        ):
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
            "families": [],
            "errors": [],
        }
        try:
            page.goto(
                category_url,
                wait_until="domcontentloaded",
                timeout=60000,
            )
            page.wait_for_timeout(3000)
            products, listing_errors = read_category_results(page)
            category_crawl["errors"].extend(listing_errors)
            category_crawl["listing_count"] = len(products)
            print(
                f"Crawling {audit['category']}: "
                f"{len(products)} listed product results",
                flush=True,
            )
            for index, product in enumerate(products, start=1):
                if index == 1 or index % 10 == 0 or index == len(products):
                    print(
                        f"  Product {index}/{len(products)}: "
                        f"{product['title']}",
                        flush=True,
                    )
                category_crawl["families"].append(
                    crawl_family(page, audit["category"], product)
                )
        except Exception as error:
            category_crawl["errors"].append(str(error)[:500])

        crawls.append(category_crawl)

    return crawls


def build_tree(paths):

    root = {}
    for path in paths:
        node = root
        for label in path:
            node = node.setdefault(label, {})
    return root


def render_tree_node(label, children, node_states, force_incorrect=False):

    if force_incorrect:
        node_class = "path-incorrect"
    else:
        states = node_states.get(normalize_heading(label), [])
        node_class = (
            "path-correct"
            if any(states)
            else "path-incorrect"
        )

    label_element = f"<span>{escape(label)}</span>"
    nested = ""
    if children:
        nested_items = "".join(
            render_tree_node(
                child_label,
                child_children,
                node_states,
                force_incorrect
            )
            for child_label, child_children in children.items()
        )
        nested = f"<ul>{nested_items}</ul>"

    return (
        f'<li class="{node_class}">'
        f"{label_element}{nested}</li>"
    )


def render_audit(audit):

    css_class = (
        "audit-correct"
        if audit["path_matches"]
        else "audit-incorrect"
    )
    status = (
        "Expected path matched"
        if audit["path_matches"]
        else "Incorrect or unverified path"
    )

    details = [
        ("Expected path", audit["expected_path"]),
        ("Clicked heading", audit["clicked_heading"] or "Not clicked"),
        ("Displayed page heading", audit["actual_title"] or "Not available"),
        (
            "Heading matches",
            "Yes" if audit.get("heading_matches", False) else "No",
        ),
        (
            "Breadcrumb route matches",
            "Yes" if audit.get("route_matches", audit["path_matches"])
            else "No",
        ),
        ("Clicked URL", audit["target_url"] or "Not found"),
        ("Observed path", audit["observed_path"] or "No destination observed"),
        ("Actual URL", audit["actual_url"] or "No destination URL"),
    ]

    rows = "".join(
        f"<p><strong>{escape(label)}:</strong> {escape(value)}</p>"
        for label, value in details
    )
    if audit["error"]:
        rows += (
            f"<p><strong>Verification detail:</strong> "
            f"{escape(audit['error'])}</p>"
        )

    return (
        f'<li class="{css_class}">'
        f"<h3>{escape(audit['category'])} — {status}</h3>"
        f"{rows}</li>"
    )


def render_web_link(label, url):

    parsed = urlparse(url or "")
    safe_label = escape(label or url or "Open link")
    if parsed.scheme not in ("http", "https"):
        return safe_label

    return (
        f'<a href="{escape(url, quote=True)}" target="_blank" '
        f'rel="noopener noreferrer">{safe_label}</a>'
    )


def render_family(family):

    status_class = (
        "audit-correct"
        if family["path_matches"]
        else "audit-incorrect"
    )
    heading_status = (
        "Heading verified"
        if family["heading_matches"]
        else "Heading mismatch"
    )
    rows = [
        ("Expected path", family["expected_path"]),
        ("Clicked listing heading", family["listed_title"]),
        ("Displayed page heading", family["actual_title"] or "Not available"),
        ("Observed path", family["observed_path"] or "Not available"),
    ]
    details = "".join(
        f"<p><strong>{escape(label)}:</strong> {escape(value)}</p>"
        for label, value in rows
    )
    if family["actual_url"]:
        details += (
            "<p><strong>Product page:</strong> "
            + render_web_link(family["actual_url"], family["actual_url"])
            + "</p>"
        )
    for error in family["errors"]:
        details += (
            f'<p class="error"><strong>Inspection error:</strong> '
            f"{escape(error)}</p>"
        )

    models = family.get("models", [])
    model_items = []
    for model in models:
        model_links = [
            render_web_link("Model page", model.get("url", "")),
            render_web_link(
                "Specifications",
                model.get("specifications_url", ""),
            ),
            render_web_link(
                "Resources",
                model.get("resources_url", ""),
            ),
        ]
        model_items.append(
            "<li><strong>"
            + escape(model.get("title", "Model"))
            + "</strong><br>"
            + " | ".join(link for link in model_links if link)
            + "</li>"
        )

    model_count = len(models)
    expected_count = family.get("models_expected")
    model_summary = f"Models ({model_count} collected"
    if expected_count is not None:
        model_summary += f" of {expected_count}"
    model_summary += ")"
    model_body = "<ul>" + "".join(model_items) + "</ul>"
    for error in family.get("models_errors", []):
        model_body += f'<p class="error">{escape(error)}</p>'

    resource_sections = {}
    for resource in family.get("resources", []):
        section = resource.get("section") or "Other resources"
        resource_sections.setdefault(section, [])
        links = resource.get("links", [])
        rendered_links = []
        for link in links:
            rendered = render_web_link(
                link.get("text") or resource.get("title", ""),
                link.get("url", ""),
            )
            if rendered not in rendered_links:
                rendered_links.append(rendered)
        if rendered_links:
            resource_sections[section].append(
                "<li><strong>"
                + escape(resource.get("title") or "Resource")
                + "</strong>: "
                + " | ".join(rendered_links)
                + "</li>"
            )
    resource_body = "".join(
        f"<h5>{escape(section)}</h5><ul>{''.join(items)}</ul>"
        for section, items in resource_sections.items()
    )
    if not resource_body:
        resource_body = "<p>No resource links were found.</p>"

    overview = family.get("overview", "")
    if len(overview) > 4000:
        overview = overview[:4000] + "..."

    return (
        f'<article class="family-card {status_class}">'
        f"<h4>{escape(family['listed_title'])} — {heading_status}</h4>"
        f"{details}"
        f"<details><summary>Overview</summary>"
        f"<p>{escape(overview or 'No Overview text captured.')}</p></details>"
        f"<details><summary>{escape(model_summary)}</summary>"
        f"{model_body}</details>"
        f"<details><summary>Family Resources "
        f"({sum(len(items) for items in resource_sections.values())} items)"
        f"</summary>{resource_body}</details>"
        "</article>"
    )


def render_crawl(crawls):

    if not crawls:
        return (
            "<h2>Full product-family crawl</h2>"
            '<p class="audit-incorrect">No correctly routed category listing '
            "was available to crawl.</p>"
        )

    sections = []
    total_families = 0
    total_models = 0
    total_resources = 0
    for category in crawls:
        families = category.get("families", [])
        total_families += len(families)
        total_models += sum(
            len(family.get("models", []))
            for family in families
        )
        total_resources += sum(
            len(family.get("resources", []))
            for family in families
        )
        family_cards = "".join(
            render_family(family)
            for family in families
        )
        errors = "".join(
            f'<p class="error">{escape(error)}</p>'
            for error in category.get("errors", [])
        )
        sections.append(
            "<details class=\"category-crawl\" open>"
            f"<summary>{escape(category['category'])} — "
            f"{len(families)} of {category['listing_count']} "
            "listed product families</summary>"
            f"{errors}{family_cards}</details>"
        )

    summary = (
        f"<p>Crawled {total_families} product families, collected "
        f"{total_models} models and {total_resources} family resource entries. "
        "Model page, Specifications, Resources and document links are shown "
        "as terminal links; individual SKU pages and files are not downloaded."
        "</p>"
    )
    return (
        "<h2>Full product-family crawl</h2>"
        + summary
        + "".join(sections)
    )


def save_html(audits, crawls):

    branch_states = {}
    for audit in audits:
        branch_states.setdefault(
            normalize_heading(audit["category"]),
            []
        ).append(audit["path_matches"])

    node_states = {}
    for category in PRODUCT_CATEGORIES:
        state = any(
            branch_states.get(normalize_heading(category), [])
        )
        for label in ROOT_PATH + [category]:
            node_states.setdefault(
                normalize_heading(label),
                []
            ).append(state)

    expected_structure = build_tree(
        [ROOT_PATH + [category] for category in PRODUCT_CATEGORIES]
    )
    expected_html = "".join(
        render_tree_node(label, children, node_states)
        for label, children in expected_structure.items()
    )

    incorrect_paths = []
    for audit in audits:
        if not audit["path_matches"] and audit["observed_path"]:
            incorrect_paths.append(
                [
                    item.strip()
                    for item in audit["observed_path"].split(">")
                    if item.strip()
                ]
            )

    incorrect_html = "".join(
        render_tree_node(
            label,
            children,
            node_states,
            force_incorrect=True
        )
        for label, children in build_tree(incorrect_paths).items()
    )
    audit_html = "".join(render_audit(audit) for audit in audits)

    if not incorrect_paths:
        incorrect_html = (
            '<p class="audit-correct">No incorrect redirects observed.</p>'
        )

    crawl_html = render_crawl(crawls)
    output_path = Path(__file__).resolve().parent / OUTPUT_HTML
    json_path = Path(__file__).resolve().parent / OUTPUT_JSON
    with open(json_path, "w", encoding="utf-8") as file:
        json.dump(
            {
                "category_navigation_audits": audits,
                "category_crawls": crawls,
            },
            file,
            ensure_ascii=False,
            indent=2,
        )

    document = (
        "<!doctype html>\n"
        '<html lang="en">\n'
        "<head>\n"
        '  <meta charset="utf-8">\n'
        '  <meta name="viewport" content="width=device-width, initial-scale=1">\n'
        "  <title>Electrical circuit protection navigation audit</title>\n"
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
        "    .org-chart li:first-child::before, .org-chart li:last-child::after, "
        ".org-chart li:only-child::before, .org-chart li:only-child::after, "
        ".org-chart > li::before, .org-chart > li::after { border: 0; display: none; }\n"
        "    .org-chart ul::before { border-left: 1px solid #9aa9b5; content: ''; "
        "height: 1.5rem; left: 50%; position: absolute; top: 0; }\n"
        "    .org-chart > li { padding-left: 0; }\n"
        "    .org-chart span { border: 1px solid; border-radius: 6px; "
        "display: block; max-width: 260px; padding: .8rem 1rem; }\n"
        "    .path-correct > span { background: #e8f5e9; border-color: #2e7d32; "
        "color: #1b5e20; }\n"
        "    .path-incorrect > span { background: #ffebee; border-color: #c62828; "
        "color: #8e0000; }\n"
        "    .audit-list { list-style: none; margin: 0; padding: 0; }\n"
        "    .audit-list li, .audit-correct { border: 1px solid; border-radius: 6px; "
        "margin: 1rem 0; padding: .5rem 1rem; overflow-wrap: anywhere; }\n"
        "    .audit-list p { margin: .55rem 0; }\n"
        "    .audit-correct { background: #e8f5e9; border-color: #2e7d32; }\n"
        "    .audit-incorrect { background: #ffebee; border-color: #c62828 !important; "
        "color: #8e0000; }\n"
        "    a { overflow-wrap: anywhere; }\n"
        "    .category-crawl { border: 1px solid #9aa9b5; border-radius: 6px; "
        "margin: 1rem 0; padding: 1rem; }\n"
        "    .category-crawl > summary, article > details > summary { "
        "cursor: pointer; font-weight: 700; }\n"
        "    .family-card { border: 1px solid; border-radius: 6px; "
        "margin: 1rem 0; padding: .8rem 1rem; overflow-wrap: anywhere; }\n"
        "    .family-card h4 { margin: .4rem 0 1rem; }\n"
        "    .family-card details { margin: .8rem 0; }\n"
        "    .family-card ul { padding-left: 1.5rem; }\n"
        "    .family-card li { margin: .5rem 0; }\n"
        "    .error { color: #8e0000; }\n"
        "  </style>\n"
        "</head>\n"
        "<body>\n"
        "  <h1>Electrical circuit protection navigation audit</h1>\n"
        "  <p class=\"legend\">Green means the clicked destination follows the "
        "expected path. Red means it reached a different path or no matching "
        "click path was verified.</p>\n"
        "  <h2>Expected product structure</h2>\n"
        f'  <ul class="org-chart expected-structure">{expected_html}</ul>\n'
        "  <h2>Clicked link path checks</h2>\n"
        f'  <ul class="audit-list">{audit_html}</ul>\n'
        "  <h2>Incorrect observed paths</h2>\n"
        f'  <ul class="org-chart">{incorrect_html}</ul>\n'
        f"  {crawl_html}\n"
        "</body>\n"
        "</html>\n"
    )

    with open(output_path, "w", encoding="utf-8") as file:
        file.write(document)

    print(f"HTML saved: {output_path}")
    print(f"JSON data saved: {json_path}")
    return output_path


def main():

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            channel="msedge",
            headless=True
        )
        try:
            page = browser.new_page(
                locale="en-GB",
                viewport={"width": 1440, "height": 1000}
            )
            links = inspect_product_links(page)
            audits = verify_product_links(page, links)
            crawls = crawl_categories(page, audits)
        finally:
            browser.close()

    output_path = save_html(audits, crawls)

    print("\nElectric circuit protection link results:")
    for audit in audits:
        result = (
            "MATCH"
            if audit["path_matches"]
            else "INCORRECT"
        )
        print(
            f"{result}: {audit['category']} | "
            f"{audit['observed_path'] or audit['error']}"
        )

    print("\nProduct-family crawl results:")
    for category in crawls:
        family_count = len(category["families"])
        model_count = sum(
            len(family.get("models", []))
            for family in category["families"]
        )
        incorrect_count = sum(
            not family["path_matches"]
            for family in category["families"]
        )
        print(
            f"{category['category']}: {family_count} families, "
            f"{model_count} models, {incorrect_count} incorrect/unverified "
            "paths"
        )

    try:
        opened = webbrowser.open(output_path.as_uri(), new=2)
    except webbrowser.Error as error:
        print(f"\nCould not open the report in a browser: {error}")
    else:
        if opened:
            print(f"\nOpened report in the default browser: {output_path}")
        else:
            print(
                "\nThe report was saved, but the default browser did not open it."
            )


if __name__ == "__main__":
    main()
