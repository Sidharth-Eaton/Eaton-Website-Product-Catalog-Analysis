#!/usr/bin/env python3
"""
Eaton UK Asset Maintenance Solutions
Deep Hierarchy Extractor

Browser: Microsoft Edge
Website: Eaton UK

Outputs:
    eaton_output/hierarchy.xlsx
    eaton_output/hierarchy.json
    eaton_output/hierarchy.html

Install:
    py -m pip install playwright beautifulsoup4 pandas openpyxl
    py -m playwright install msedge

Run:
    py eaton_hierarchy_deep.py
"""

from __future__ import annotations

import hashlib
import json
import re
import time
import urllib.robotparser

from collections import deque
from pathlib import Path
from urllib.parse import urljoin, urlparse, urldefrag

import pandas as pd

from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright


# ============================================================
# CONFIGURATION
# ============================================================

START_URL = (
    "https://www.eaton.com/gb/en-gb/products/"
    "asset-maintenance-solutions.html"
)

CATEGORY = "Asset maintenance solutions"

OUTPUT_DIR = Path("eaton_output")

MAX_PAGES = 80

DELAY_SECONDS = 1.5

HEADLESS = False

USER_AGENT = (
    "EatonHierarchyResearch/1.0 "
    "(public-site research)"
)

DOC_EXTENSIONS = {
    ".pdf",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".zip",
    ".dwg",
    ".dxf",
    ".csv",
    ".txt"
}

FIELDS = [
    "id",
    "parent_id",
    "type",
    "main_category",
    "subcategory",
    "heading",
    "subheading",
    "file_name",
    "file_type",
    "page_url",
    "download_url",
    "hierarchy_level"
]

BLOCKED_TEXT = {
    "home",
    "products",
    "contact us",
    "search",
    "menu",
    "read more",
    "learn more",
    "download",
    "close",
    "back to top",
    "cookie settings",
    "accept all cookies"
}


# ============================================================
# URL UTILITIES
# ============================================================

def canonical(url):

    return urldefrag(url)[0].rstrip("/")


def allowed(url):

    parsed = urlparse(url)

    return (
        parsed.scheme in ("http", "https")
        and parsed.netloc.lower()
        in ("www.eaton.com", "eaton.com")
        and parsed.path.startswith("/gb/en-gb/")
    )


def is_doc(url):

    extension = Path(
        urlparse(url).path.lower()
    ).suffix

    return extension in DOC_EXTENSIONS


def ident(kind, url, label):

    value = f"{kind}|{url}|{label}"

    return hashlib.sha1(
        value.encode()
    ).hexdigest()[:16]


# ============================================================
# RECORD CREATION
# ============================================================

def record(
    kind,
    parent,
    title,
    page_url,
    depth,
    subheading="",
    file_url="",
    file_type=""
):

    return {
        "id": ident(
            kind,
            file_url or page_url,
            f"{title}|{parent}"
        ),

        "parent_id": parent,

        "type": kind,

        "main_category": "Products",

        "subcategory": CATEGORY,

        "heading": (
            title if kind != "file" else ""
        ),

        "subheading": subheading,

        "file_name": (
            title if kind == "file" else ""
        ),

        "file_type": file_type,

        "page_url": page_url,

        "download_url": file_url,

        "hierarchy_level": depth
    }


# ============================================================
# DEEP PAGE EXTRACTION
# ============================================================

def extract(
    soup,
    url,
    page_parent,
    depth,
    rows,
    edges
):

    # Remove unnecessary elements

    for tag in soup([
        "script",
        "style",
        "noscript",
        "svg",
        "template"
    ]):

        tag.decompose()

    # Identify content area

    root = soup.select_one("main")

    if (
        root is None
        or len(
            root.get_text(" ", strip=True)
        ) < 70
    ):

        root = soup.body or soup

    # Remove navigation elements

    for junk in root.select(
        "header, footer, nav, "
        "[role=navigation], "
        "[aria-hidden=true]"
    ):

        junk.decompose()

    # Identify page title

    title_tag = (
        root.find("h1")
        or soup.find("h1")
    )

    title = (
        title_tag.get_text(" ", strip=True)
        if title_tag
        else ""
    )

    if not title:

        title = (
            soup.title.get_text(
                " ",
                strip=True
            )
            if soup.title
            else urlparse(url).path.split("/")[-1]
        )

    # Create page record

    page_row = record(
        "page",
        page_parent,
        title,
        url,
        depth
    )

    rows.append(page_row)

    page_id = page_row["id"]

    stack = []

    seen_headings = set()

    seen_docs = set()

    seen_links = set()

    # Extract headings and links

    elements = root.find_all([
        "h1",
        "h2",
        "h3",
        "h4",
        "h5",
        "h6",
        "a"
    ])

    for tag in elements:

        text = " ".join(
            tag.stripped_strings
        ).strip()

        # ----------------------------------------------------
        # HEADINGS H1-H6
        # ----------------------------------------------------

        if re.fullmatch(
            r"h[1-6]",
            tag.name
        ):

            if not text or len(text) > 250:
                continue

            level = int(tag.name[1])

            while (
                stack
                and stack[-1][0] >= level
            ):

                stack.pop()

            parent = (
                stack[-1][1]
                if stack
                else page_id
            )

            key = (
                parent,
                level,
                text
            )

            if key in seen_headings:
                continue

            seen_headings.add(key)

            heading_row = record(
                "heading",
                parent,
                text,
                url,
                depth + len(stack) + 1,
                (
                    stack[-1][2]
                    if stack
                    else ""
                )
            )

            rows.append(heading_row)

            stack.append(
                (
                    level,
                    heading_row["id"],
                    text
                )
            )

        # ----------------------------------------------------
        # LINKS AND DOCUMENTS
        # ----------------------------------------------------

        elif tag.name == "a":

            href = tag.get(
                "href",
                ""
            ).strip()

            if not href:
                continue

            if href.startswith((
                "javascript:",
                "mailto:",
                "tel:",
                "#"
            )):
                continue

            target = canonical(
                urljoin(url, href)
            )

            if not allowed(target):
                continue

            parent = (
                stack[-1][1]
                if stack
                else page_id
            )

            # -----------------------------------------------
            # DOCUMENT LINKS
            # -----------------------------------------------

            if is_doc(target):

                if target in seen_docs:
                    continue

                seen_docs.add(target)

                filename = (
                    text
                    or Path(
                        urlparse(target).path
                    ).name
                )

                extension = Path(
                    urlparse(target).path
                ).suffix.lower().lstrip(".")

                rows.append(
                    record(
                        "file",
                        parent,
                        filename,
                        url,
                        depth + len(stack) + 1,
                        file_url=target,
                        file_type=extension
                    )
                )

            # -----------------------------------------------
            # PRODUCT AND CATEGORY LINKS
            # -----------------------------------------------

            elif (
                target != url
                and target not in seen_links
            ):

                seen_links.add(target)

                if (
                    text
                    and text.casefold()
                    not in BLOCKED_TEXT
                    and len(text) <= 140
                ):

                    link_row = record(
                        "link",
                        parent,
                        text,
                        url,
                        depth + len(stack) + 1,
                        file_url=target
                    )

                    link_row["heading"] = text

                    link_row["file_name"] = ""

                    link_row["download_url"] = ""

                    link_row["page_url"] = target

                    rows.append(link_row)

                    edges.append(
                        (
                            target,
                            link_row["id"],
                            text
                        )
                    )

                else:

                    edges.append(
                        (
                            target,
                            page_id,
                            text
                        )
                    )

    return (
        page_id,
        len(seen_headings),
        len(seen_docs),
        len(seen_links)
    )


# ============================================================
# BUILD HIERARCHY TREE
# ============================================================

def build_tree(rows):

    nodes = {}

    for row in rows:

        label = (
            row["file_name"]
            if row["type"] == "file"
            else row["heading"]
        )

        nodes[row["id"]] = {
            "id": row["id"],
            "label": label,
            "type": row["type"],
            "url": (
                row["download_url"]
                or row["page_url"]
            ),
            "children": []
        }

    root = None

    for row in rows:

        node = nodes[row["id"]]

        parent = nodes.get(
            row["parent_id"]
        )

        if parent and parent is not node:

            parent["children"].append(node)

        elif row["type"] == "category":

            root = node

    if root is None:

        root = {
            "label": CATEGORY,
            "url": START_URL,
            "type": "category",
            "children": []
        }

    return root


# ============================================================
# INTERACTIVE HTML OUTPUT
# ============================================================

def write_chart(tree, output_path):

    data = json.dumps(
        tree,
        ensure_ascii=False
    ).replace("</", "<\\/")

    html = """
<!DOCTYPE html>
<html lang="en">

<head>

<meta charset="UTF-8">

<meta name="viewport"
content="width=device-width, initial-scale=1">

<title>Eaton UK Hierarchy</title>

<style>

body {
    font: 14px Arial;
    background: #f5f8fc;
    color: #17212b;
    margin: 0;
}

header {
    position: sticky;
    top: 0;
    background: white;
    padding: 14px;
    border-bottom: 1px solid #ccd5de;
}

button {
    padding: 8px;
    margin-right: 7px;
    cursor: pointer;
}

main {
    padding: 20px;
}

.tree,
.tree ul {
    list-style: none;
    padding-left: 25px;
}

.tree li {
    margin: 8px 0;
}

.node {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    padding: 7px 11px;
    border: 1px solid #bdc8d3;
    border-radius: 6px;
    background: white;
}

.category {
    background: #cfe4fc;
}

.page {
    background: #fff1c7;
}

.heading {
    background: #e3f3df;
}

.link {
    background: #e1f0ff;
}

.file {
    background: #f2e3f8;
}

.collapsed > ul {
    display: none;
}

a {
    color: #005eb8;
    text-decoration: none;
}

a:hover {
    text-decoration: underline;
}

</style>

</head>

<body>

<header>

<strong>
Products → Asset maintenance solutions
</strong>

<button id="expand">
Expand all
</button>

<button id="collapse">
Collapse all
</button>

</header>

<main>

<ul class="tree" id="tree"></ul>

</main>

<script>

const data = __DATA__;

function add(node, parent) {

    let li = document.createElement("li");

    let box = document.createElement("span");

    box.className = "node " + node.type;

    if (node.children.length) {

        let button = document.createElement("button");

        button.textContent = "-";

        button.onclick = () => {

            li.classList.toggle("collapsed");

            button.textContent =
                li.classList.contains("collapsed")
                ? "+"
                : "-";
        };

        box.append(button);
    }

    let link = document.createElement("a");

    link.textContent = node.label;

    link.href = node.url;

    link.target = "_blank";

    link.rel = "noopener noreferrer";

    box.append(link);

    li.append(box);

    if (node.children.length) {

        let ul = document.createElement("ul");

        node.children.forEach(
            child => add(child, ul)
        );

        li.append(ul);
    }

    parent.append(li);
}

add(
    data,
    document.getElementById("tree")
);

document.getElementById("expand").onclick = () => {

    document.querySelectorAll(
        "li.collapsed"
    ).forEach(li => {

        li.classList.remove("collapsed");

        let button = li.querySelector(
            ":scope > .node button"
        );

        if (button) {
            button.textContent = "-";
        }
    });
};

document.getElementById("collapse").onclick = () => {

    document.querySelectorAll("li").forEach(li => {

        if (li.querySelector(":scope > ul")) {

            li.classList.add("collapsed");

            let button = li.querySelector(
                ":scope > .node button"
            );

            if (button) {
                button.textContent = "+";
            }
        }
    });
};

</script>

</body>
</html>
"""

    html = html.replace(
        "__DATA__",
        data
    )

    output_path.write_text(
        html,
        encoding="utf-8"
    )


# ============================================================
# EXPORT OUTPUTS
# ============================================================

def export(rows, errors):

    OUTPUT_DIR.mkdir(
        exist_ok=True,
        parents=True
    )

    unique = list({
        row["id"]: row
        for row in rows
    }.values())

    # --------------------------------------------------------
    # EXCEL
    # --------------------------------------------------------

    excel_path = OUTPUT_DIR / "hierarchy.xlsx"

    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl"
    ) as writer:

        pd.DataFrame(
            unique,
            columns=FIELDS
        ).to_excel(
            writer,
            sheet_name="Hierarchy",
            index=False
        )

        pd.DataFrame(
            errors,
            columns=["url", "error"]
        ).to_excel(
            writer,
            sheet_name="Extraction errors",
            index=False
        )

        summary = pd.DataFrame([
            {
                "type": record_type,
                "count": sum(
                    row["type"] == record_type
                    for row in unique
                )
            }
            for record_type in (
                "category",
                "page",
                "heading",
                "link",
                "file"
            )
        ])

        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

    # --------------------------------------------------------
    # JSON
    # --------------------------------------------------------

    json_path = OUTPUT_DIR / "hierarchy.json"

    payload = {
        "start_url": START_URL,
        "records": unique,
        "errors": errors
    }

    json_path.write_text(
        json.dumps(
            payload,
            indent=2,
            ensure_ascii=False
        ),
        encoding="utf-8"
    )

    # --------------------------------------------------------
    # HTML
    # --------------------------------------------------------

    html_path = OUTPUT_DIR / "hierarchy.html"

    tree = build_tree(unique)

    write_chart(
        tree,
        html_path
    )

    print("\n" + "=" * 60)

    print("EXTRACTION COMPLETED")

    print("=" * 60)

    print(f"Total records: {len(unique)}")

    print(f"Total errors: {len(errors)}")

    print("\nGenerated files:")

    print(excel_path.resolve())

    print(json_path.resolve())

    print(html_path.resolve())

    print("=" * 60)


# ============================================================
# MAIN EXTRACTION
# ============================================================

def main():

    rows = [
        record(
            "category",
            None,
            CATEGORY,
            START_URL,
            1
        )
    ]

    errors = []

    robots = urllib.robotparser.RobotFileParser(
        "https://www.eaton.com/robots.txt"
    )

    try:

        robots.read()

        if robots.mtime() == 0:

            raise RuntimeError(
                "robots.txt could not be retrieved"
            )

    except Exception as exc:

        errors.append({
            "url": robots.url,
            "error": (
                "Cannot verify robots.txt: "
                + str(exc)
            )
        })

        export(rows, errors)

        return

    queue = deque([
        (
            START_URL,
            rows[0]["id"],
            2
        )
    ])

    queued = {START_URL}

    visited = set()

    # --------------------------------------------------------
    # START MICROSOFT EDGE
    # --------------------------------------------------------

    with sync_playwright() as playwright:

        browser = playwright.chromium.launch(
            channel="msedge",
            headless=HEADLESS
        )

        context = browser.new_context(
            locale="en-GB",
            viewport={
                "width": 1440,
                "height": 1000
            },
            user_agent=USER_AGENT
        )

        page = context.new_page()

        try:

            while (
                queue
                and len(visited) < MAX_PAGES
            ):

                url, parent_id, depth = (
                    queue.popleft()
                )

                if url in visited:
                    continue

                if not allowed(url):
                    continue

                visited.add(url)

                if not robots.can_fetch(
                    USER_AGENT,
                    url
                ):

                    errors.append({
                        "url": url,
                        "error": "Disallowed by robots.txt"
                    })

                    continue

                try:

                    time.sleep(DELAY_SECONDS)

                    response = page.goto(
                        url,
                        wait_until="domcontentloaded",
                        timeout=45000
                    )

                    if (
                        response
                        and response.status >= 400
                    ):

                        raise RuntimeError(
                            f"HTTP {response.status}"
                        )

                    # ----------------------------------------
                    # WAIT FOR DYNAMIC CONTENT
                    # ----------------------------------------

                    page.wait_for_timeout(2500)

                    # ----------------------------------------
                    # SCROLL THROUGH PAGE
                    # ----------------------------------------

                    for fraction in (
                        0.25,
                        0.5,
                        0.75,
                        1.0
                    ):

                        page.evaluate(
                            """
                            fraction => window.scrollTo(
                                0,
                                document.body.scrollHeight
                                * fraction
                            )
                            """,
                            fraction
                        )

                        page.wait_for_timeout(500)

                    # Return to top

                    page.evaluate(
                        "window.scrollTo(0, 0)"
                    )

                    final_url = canonical(
                        page.url
                    )

                    if not allowed(final_url):

                        raise RuntimeError(
                            "Redirect outside Eaton UK"
                        )

                    if not robots.can_fetch(
                        USER_AGENT,
                        final_url
                    ):

                        raise RuntimeError(
                            "Redirect disallowed by robots.txt"
                        )

                    # ----------------------------------------
                    # EXTRACT PAGE
                    # ----------------------------------------

                    html = page.content()

                    soup = BeautifulSoup(
                        html,
                        "html.parser"
                    )

                    edges = []

                    (
                        page_id,
                        headings,
                        documents,
                        links
                    ) = extract(
                        soup,
                        final_url,
                        parent_id,
                        depth,
                        rows,
                        edges
                    )

                    print(
                        f"\n[{len(visited)}/{MAX_PAGES}]"
                    )

                    print(
                        f"Page: {final_url}"
                    )

                    print(
                        f"Headings: {headings}"
                    )

                    print(
                        f"Documents: {documents}"
                    )

                    print(
                        f"Links: {links}"
                    )

                    # ----------------------------------------
                    # FOLLOW LINKED PAGES
                    # ----------------------------------------

                    for (
                        target,
                        edge_parent,
                        label
                    ) in edges:

                        if target in queued:
                            continue

                        if target in visited:
                            continue

                        if not allowed(target):
                            continue

                        if is_doc(target):
                            continue

                        if not robots.can_fetch(
                            USER_AGENT,
                            target
                        ):
                            continue

                        queue.append(
                            (
                                target,
                                edge_parent,
                                depth + 1
                            )
                        )

                        queued.add(target)

                except Exception as exc:

                    errors.append({
                        "url": url,
                        "error": str(exc)
                    })

                    print(
                        f"ERROR: {url}: {exc}"
                    )

            if queue:

                errors.append({
                    "url": START_URL,
                    "error": (
                        f"Page limit {MAX_PAGES} reached"
                    )
                })

        finally:

            context.close()

            browser.close()

    # --------------------------------------------------------
    # SAVE RESULTS
    # --------------------------------------------------------

    export(
        rows,
        errors
    )


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":

    main()