import os

import pandas as pd
import requests

from bs4 import BeautifulSoup
from collections import OrderedDict


# CONFIGURATION

OUTPUT_FILE = "wcag_accessibility_report.xlsx"
TIMEOUT = 20

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
    )
}

TEST_PAGES = [
    # HOMEPAGE
    ("Homepage", "https://shoptheworld.in/"),

    # CATEGORY PAGES
    (
        "Category - Home & Kitchen",
        "https://shoptheworld.in/category/home-&-kitchen",
    ),
    (
        "Category - Tools & Home Improvement",
        "https://shoptheworld.in/category/tools-&-home-improvement",
    ),
    (
        "Category - Beauty & Personal Care",
        "https://shoptheworld.in/category/beauty-&-personal-care",
    ),
    (
        "Category - Industrial & Scientific",
        "https://shoptheworld.in/category/industrial-&-scientific",
    ),
    (
        "Category - Sports & Outdoors",
        "https://shoptheworld.in/category/sports-&-outdoors",
    ),
    (
        "Category - Automotive",
        "https://shoptheworld.in/category/automotive",
    ),
    (
        "Category - Baby Products",
        "https://shoptheworld.in/category/baby-products",
    ),

    # PRODUCT DETAIL PAGES
    (
        "Product - Home & Kitchen",
        "https://shoptheworld.in/zelphora-bamboo-double-layer-rack-seasoning-storage-rack-livin/p/b0hdr8ymg4",
    ),
    (
        "Product - Tools & Home Improvement",
        "https://shoptheworld.in/3q0919275a-3q0919275b-front-rear-parking-reversing-radar-senso/p/b0hqbhd3gz",
    ),
    (
        "Product - Beauty & Personal Care",
        "https://shoptheworld.in/nuarin-ganghwa-mugwort-calming-cream-60ml-202-floz-75/p/b0fsrntjpm",
    ),
    (
        "Product - Industrial & Scientific",
        "https://shoptheworld.in/sunline-co-axial-mechanical-stage-microscopes-precision-x-y/p/b078wvgf3c",
    ),
    (
        "Product - Sports & Outdoors",
        "https://shoptheworld.in/whoop-50mg-screenless-fitness-health-sleep-wearable-12-mon/p/b0dy2vvzwz",
    ),
    (
        "Product - Automotive",
        "https://shoptheworld.in/cardone-67-8020-fuel-injection-throttle-body-automotive-replac/p/b06y1jw2mm",
    ),
    (
        "Product - Baby Products",
        "https://shoptheworld.in/rotho-babydesign-top-nappy-pail-lid-11l-0-months-yellow-d/p/b07jmlnnyc",
    ),

    # OTHER WEBSITE PAGES
    ("Search Functionality", "https://shoptheworld.in/"),
    ("Shopping Cart Page", "https://shoptheworld.in/cart"),
    ("Login and Registration Page", "https://shoptheworld.in/login"),
    ("Contact Page", "https://shoptheworld.in/contact"),
]


# Store findings without unnecessary duplicates
all_findings = OrderedDict()


# OUTPUT FILENAME

def get_new_output_file(base_file):
    """Return an unused filename, adding a number if the file already exists."""
    folder = os.path.dirname(base_file)
    filename, extension = os.path.splitext(os.path.basename(base_file))

    candidate = base_file
    number = 1

    while os.path.exists(candidate):
        candidate = os.path.join(
            folder,
            f"{filename}_{number}{extension}",
        )
        number += 1

    return candidate


# PAGE NAME

def get_page_name(label, soup):
    """Return a stable report name, using the configured label for key pages."""

    normalized_label = label.strip().lower()

    # Use fixed names for pages whose labels are already explicit.
    fixed_names = {
        "homepage": "Home Page",
        "contact page": "Contact Page",
        "shopping cart page": "Shopping Cart Page",
        "login and registration page": "Login and Registration Page",
        "search functionality": "Search Functionality",
    }

    if normalized_label in fixed_names:
        return fixed_names[normalized_label]

    # Product pages: prefer the page heading or browser title.
    if normalized_label.startswith("product -"):
        h1 = soup.find("h1")
        heading = h1.get_text(" ", strip=True) if h1 else ""

        html_title = (
            soup.title.get_text(" ", strip=True)
            if soup.title
            else ""
        )

        product_name = heading or html_title

        if not product_name or product_name.lower().startswith("product -"):
            product_name = label.split("-", 1)[-1].strip()

        return f"Product details page - {product_name}"

    # Other pages: prefer a useful heading, then the HTML title, then the label.
    h1 = soup.find("h1")
    if h1:
        heading = h1.get_text(" ", strip=True)
        if heading:
            return heading

    if soup.title:
        html_title = soup.title.get_text(" ", strip=True)
        if html_title:
            return html_title

    return label

    """Choose a consistent, readable name for the report."""

    is_homepage = label.lower() == "homepage"
    is_product_page = label.lower().startswith("product -")

    h1 = soup.find("h1")
    heading = h1.get_text(" ", strip=True) if h1 else ""

    html_title = (
        soup.title.get_text(" ", strip=True)
        if soup.title
        else ""
    )

    # Use a fixed, clear name for the homepage.
    if is_homepage:
        return "Homepage"

    # Product pages: prefer the product heading, then the page title.
    if is_product_page:
        product_name = heading or html_title

        # Avoid using the generic configured label as the product name.
        if not product_name or product_name.lower().startswith("product -"):
            product_name = label.removeprefix("Product -").strip()

        return f"Product details page - {product_name}"

    # For other pages, use the visible heading, then the browser title.
    return heading or html_title or label
    """
    Use the configured label for product pages because their headings may be
    unavailable or incomplete in the HTML returned by a simple HTTP request.

    For other pages, prefer a non-empty H1, then the HTML title, then the label.
    """
    if label.lower().startswith("product -"):
        return label

    h1 = soup.find("h1")
    if h1:
        heading = h1.get_text(" ", strip=True)
        if heading:
            return heading

    if soup.title:
        title = soup.title.get_text(" ", strip=True)
        if title:
            return title

    return label


# ELEMENT IDENTIFICATION

def get_element_name(element):
    tag = element.name

    element_id = element.get("id", "").lower()
    classes = " ".join(element.get("class", [])).lower()
    placeholder = element.get("placeholder", "").strip()
    name = element.get("name", "").strip()
    aria_label = element.get("aria-label", "").strip()
    title = element.get("title", "").strip()
    alt = element.get("alt", "").strip()
    element_type = element.get("type", "").lower()
    text = element.get_text(" ", strip=True)

    # Accessible names first
    if aria_label:
        return aria_label

    if title:
        return title

    # INPUT ELEMENTS
    if tag == "input":
        if placeholder:
            return f"{placeholder} (Input Field)"

        if name:
            return f"{name.replace('_', ' ').title()} Input Field"

        if element_type == "search":
            return "Website Search Input Field"

        if element_type == "email":
            return "Email Address Input Field"

        if element_type == "password":
            return "Password Input Field"

        if element_type == "tel":
            return "Telephone Number Input Field"

        if element_type == "number":
            return "Number Input Field"

        return f"{element_type.title() or 'Text'} Input Field"

    # BUTTON ELEMENTS
    if tag == "button":
        if text:
            return f"{text[:100]} Button"

        if any(word in classes for word in ["menu", "hamburger"]):
            return "Mobile Navigation Menu Toggle Button"

        if any(word in element_id for word in ["menu", "nav"]):
            return "Navigation Menu Toggle Button"

        if "cart" in classes or "cart" in element_id:
            return "Shopping Cart Action Button"

        if "search" in classes or "search" in element_id:
            return "Search Action Button"

        if "close" in classes or "close" in element_id:
            return "Close Dialog or Menu Button"

        svg_classes = " ".join(
            " ".join(svg.get("class", []))
            for svg in element.find_all("svg")
        ).lower()

        if "menu" in svg_classes:
            return "Mobile Navigation Menu Toggle Button"

        if "search" in svg_classes:
            return "Search Action Button"

        if "shopping-cart" in svg_classes:
            return "Shopping Cart Action Button"

        return "Unidentified Icon-Only Button"

    # LINK ELEMENTS
    if tag == "a":
        if text:
            return f"{text[:100]} Navigation Link"

        if alt:
            return f"{alt} Image Link"

        if "cart" in classes or "cart" in element_id:
            return "Shopping Cart Navigation Link"

        if "logo" in classes or "logo" in element_id:
            return "Website Logo Home Link"

        if "account" in classes or "account" in element_id:
            return "User Account Navigation Link"

        if "search" in classes or "search" in element_id:
            return "Search Navigation Link"

        return "Unidentified Icon-Only Navigation Link"

    # IMAGE ELEMENTS
    if tag == "img":
        if alt:
            return f"{alt[:100]} Image"

        if "logo" in classes or "logo" in element_id:
            return "Website Logo Image"

        if "product" in classes or "product" in element_id:
            return "Product Image"

        return "Image Element"

    if tag == "select":
        return "Dropdown Selection Control"

    if tag == "textarea":
        return placeholder or name or "Multiline Text Input Field"

    if tag in ["h1", "h2", "h3", "h4", "h5", "h6"]:
        return text or f"Empty {tag.upper()} Heading"

    if tag == "table":
        return "Data Table"

    return f"{tag.upper()} HTML Element"


def get_css_selector(element):
    tag = element.name
    element_id = element.get("id")
    classes = element.get("class", [])

    selector = tag

    if element_id:
        selector += f"#{element_id}"
    elif classes:
        selector += "." + ".".join(classes)

    if element.get("name"):
        selector += f'[name="{element.get("name")}"]'

    if tag == "input" and element.get("type"):
        selector += f'[type="{element.get("type")}"]'

    return selector


def get_element_details(element):
    return {
        "Element name": get_element_name(element),
        "HTML tag": element.name,
        "CSS selector": get_css_selector(element),
        "HTML element": str(element)[:1000],
    }


# ADD FINDINGS WITH DUPLICATE DETECTION

def add_issue(
    page_name,
    page_url,
    description,
    guideline,
    improvement,
    element=None,
):
    if element is not None:
        details = get_element_details(element)
    else:
        details = {
            "Element name": "Page",
            "HTML tag": "N/A",
            "CSS selector": "N/A",
            "HTML element": "N/A",
        }

    key = (
        page_url,
        description,
        guideline,
        details["CSS selector"],
    )

    if key not in all_findings:
        all_findings[key] = {
            "Page name": page_name,
            "Page URL": page_url,
            "Element name": details["Element name"],
            "HTML tag": details["HTML tag"],
            "CSS selector": details["CSS selector"],
            "HTML element": details["HTML element"],
            "Description of the issue": description,
            "Related WCAG Guidelines": guideline,
            "Suggested improvement": improvement,
            "Affected elements": 1,
        }
    else:
        all_findings[key]["Affected elements"] += 1


# ACCESSIBILITY AUDIT

def audit_page(label, url):
    print(f"\nTesting: {label}")
    print(f"URL: {url}")

    try:
        response = requests.get(
            url,
            headers=HEADERS,
            timeout=TIMEOUT,
        )
        response.raise_for_status()

    except requests.RequestException as error:
        add_issue(
            label,
            url,
            f"Could not access page: {error}",
            "Not assessed",
            "Check that the URL is correct and accessible.",
        )
        return

    soup = BeautifulSoup(response.text, "html.parser")
    page_name = get_page_name(label, soup)

    print(f"Page name: {page_name}")

    # 1. WCAG 1.1.1 - IMAGE ALT TEXT
    for image in soup.find_all("img"):
        if not image.has_attr("alt"):
            add_issue(
                page_name,
                url,
                "Image is missing an alt attribute.",
                "1.1.1 Non-text Content",
                "Add descriptive alt text or alt='' for decorative images.",
                image,
            )

    # 2. WCAG 1.2 - AUDIO AND VIDEO
    for media in soup.find_all(["audio", "video"]):
        add_issue(
            page_name,
            url,
            f"Found <{media.name}> element. Media accessibility requires review.",
            "1.2.1 / 1.2.2 / 1.2.3",
            "Provide applicable transcripts, captions and audio descriptions.",
            media,
        )

    # 3. WCAG 1.3.1 - FORM LABELS
    for control in soup.find_all(["input", "select", "textarea"]):
        if control.get("type", "").lower() in {
            "hidden",
            "submit",
            "button",
            "reset",
            "image",
        }:
            continue

        control_id = control.get("id")

        has_label = bool(
            control_id
            and soup.find("label", attrs={"for": control_id})
        )

        has_wrapping_label = control.find_parent("label") is not None

        has_aria_name = bool(
            control.get("aria-label")
            or control.get("aria-labelledby")
        )

        if not (has_label or has_wrapping_label or has_aria_name):
            add_issue(
                page_name,
                url,
                "Form control may not have an accessible label.",
                "1.3.1 Info and Relationships",
                "Associate the form control with a visible label or accessible name.",
                control,
            )

    # 4. WCAG 1.3.1 - TABLE HEADERS
    for table in soup.find_all("table"):
        if not table.find("th"):
            add_issue(
                page_name,
                url,
                "Table has no header cells. Check whether it contains data.",
                "1.3.1 Info and Relationships",
                "Use appropriate header cells for data tables.",
                table,
            )

    # 5. WCAG 1.3.1 - EMPTY HEADINGS
    for heading in soup.find_all(["h1", "h2", "h3", "h4", "h5", "h6"]):
        if not heading.get_text(" ", strip=True):
            add_issue(
                page_name,
                url,
                f"Empty <{heading.name}> heading found.",
                "1.3.1 Info and Relationships",
                "Add descriptive heading text or remove the empty heading.",
                heading,
            )

    # 6. WCAG 2.4.2 - PAGE TITLE
    html_title = (
        soup.title.get_text(" ", strip=True)
        if soup.title
        else ""
    )

    if not html_title:
        add_issue(
            page_name,
            url,
            "Page is missing a descriptive title.",
            "2.4.2 Page Titled",
            "Add a unique and descriptive title element.",
        )

    # 7. WCAG 2.4.4 - LINK ACCESSIBILITY
    for link in soup.find_all("a", href=True):
        link_text = link.get_text(" ", strip=True)

        has_named_image = any(
            image.get("alt", "").strip()
            for image in link.find_all("img")
        )

        has_aria_name = bool(
            link.get("aria-label")
            or link.get("aria-labelledby")
        )

        if not (link_text or has_named_image or has_aria_name):
            add_issue(
                page_name,
                url,
                "Link may not have a discernible accessible name.",
                "2.4.4 Link Purpose (In Context)",
                "Add descriptive link text or an appropriate accessible name.",
                link,
            )

    # 8. WCAG 4.1.2 - BUTTON ACCESSIBILITY
    for button in soup.find_all("button"):
        button_text = button.get_text(" ", strip=True)

        has_aria_name = bool(
            button.get("aria-label")
            or button.get("aria-labelledby")
        )

        has_named_image = any(
            image.get("alt", "").strip()
            for image in button.find_all("img")
        )

        if not (button_text or has_aria_name or has_named_image):
            add_issue(
                page_name,
                url,
                "Button may not have an accessible name.",
                "4.1.2 Name, Role, Value",
                "Add visible button text or an appropriate accessible name.",
                button,
            )


# GENERATE EXCEL REPORT

def generate_report():
    columns = [
        "Sr. No",
        "Page name",
        "Page URL",
        "Element name",
        "Description of the issue",
        "Related WCAG Guidelines",
        "Suggested improvement",
    ]

    report = pd.DataFrame(all_findings.values())

    if report.empty:
        report = pd.DataFrame([{
            "Page name": "Test Pages",
            "Page URL": "",
            "Element name": "N/A",
            "Description of the issue": (
                "No issues detected by automated checks."
            ),
            "Related WCAG Guidelines": "WCAG",
            "Suggested improvement": (
                "Automated checks did not identify issues. "
                "This does not confirm full WCAG conformance."
            ),
        }])

    report.insert(0, "Sr. No", range(1, len(report) + 1))
    report = report[columns]

    # Create a new filename instead of overwriting an existing report.
    output_file = get_new_output_file(OUTPUT_FILE)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        report.to_excel(
            writer,
            index=False,
            sheet_name="Accessibility Report",
        )

        worksheet = writer.sheets["Accessibility Report"]

        # Automatically adjust column widths
        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter

            for cell in column_cells:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))

            worksheet.column_dimensions[column_letter].width = min(
                max_length + 3,
                60,
            )

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

    print("\n===================================")
    print("ACCESSIBILITY AUDIT COMPLETED")
    print("===================================")
    print(f"Total findings: {len(report)}")
    print(f"Excel report: {output_file}")


# MAIN

def main():
    for label, url in TEST_PAGES:
        audit_page(label, url)

    # Manual-review findings have been removed.
    generate_report()


if __name__ == "__main__":
    main()