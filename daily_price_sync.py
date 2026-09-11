"""
daily_price_sync.py — Cuboid Store → GHL Knowledge Base

Runs daily and updates:

1. FAQ (2 entries, always fresh)
   • Store information
   • Agent rules

2. Product Knowledge Base files
   • cuboid-shopping-index.md
       Small, retrieval-friendly list of currently available products.

   • Category Markdown files
       Products grouped as:
           Category
               Product
                   Variant
                       Price
                       Availability
                       SKU
                       Variant ID
                       Cart Link
                       Product URL

3. Web Crawler
   • Policy pages remain managed manually in GHL.

The product files are generated automatically from Shopify.

Requirements:
    pip install requests

Environment variables:
    GHL_API_KEY
    GHL_LOCATION_ID
    GHL_KB_ID

Run:
    python daily_price_sync.py
"""

import os
import re
import sys
import time
import random
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from collections import defaultdict


# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

STORE_DOMAIN = "cuboidstore.com"
STORE_NAME = "Cuboid Nature Aquarium"
TZ = "America/New_York"

# Safety check — do not overwrite the GHL KB if Shopify returns suspiciously
# few products.
MIN_PRODUCTS = 100

# Output filename
SHOPPING_INDEX_FILENAME = "cuboid-shopping-index.md"
PRODUCT_FILE_PREFIX = "cuboid-products"

# Optional maximum products per category file.
# Set to None if you don't want category files split.
MAX_PRODUCTS_PER_FILE = 500


# ─────────────────────────────────────────────────────────────────────────────
# STORE FALLBACK
# ─────────────────────────────────────────────────────────────────────────────

_STORE_FACTS_FALLBACK = {
    "address": "6637 Easton Rd, Pipersville, PA 18947",
    "phone": "215-794-3474",
    "hours": "Monday–Saturday 11:00 AM – 7:00 PM, Sunday 11:00 AM – 5:00 PM",
}


# ─────────────────────────────────────────────────────────────────────────────
# GHL CREDENTIALS
# ─────────────────────────────────────────────────────────────────────────────

GHL_API_KEY = os.environ["GHL_API_KEY"]
GHL_LOCATION_ID = os.environ["GHL_LOCATION_ID"]
GHL_KB_ID = os.environ["GHL_KB_ID"]

GHL_BASE = "https://services.leadconnectorhq.com"

GHL_HDRS = {
    "Authorization": f"Bearer {GHL_API_KEY}",
    "Version": "2021-07-28",
}

GHL_JSON_HDRS = {
    **GHL_HDRS,
    "Content-Type": "application/json",
}


# ─────────────────────────────────────────────────────────────────────────────
# SHOPIFY HEADERS
# ─────────────────────────────────────────────────────────────────────────────

SHOP_HDRS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
    "Referer": f"https://{STORE_DOMAIN}/",
}


# ─────────────────────────────────────────────────────────────────────────────
# GENERAL HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _safe_text(value) -> str:
    """Convert a value to clean text."""
    if value is None:
        return "N/A"

    text = str(value).strip()

    if not text:
        return "N/A"

    return text


def _safe_filename(value: str) -> str:
    """
    Convert a category name into a safe filename.

    Example:
        "Aquarium Plants" → "aquarium-plants"
    """
    value = value.lower().strip()

    value = re.sub(r"&", "and", value)
    value = re.sub(r"[^a-z0-9]+", "-", value)
    value = re.sub(r"-+", "-", value)
    value = value.strip("-")

    return value or "other"


def _safe_heading(value: str) -> str:
    """Clean text for Markdown headings."""
    value = _safe_text(value)
    return value.replace("\r", " ").replace("\n", " ").strip()


# ─────────────────────────────────────────────────────────────────────────────
# SHOPIFY FETCH
# ─────────────────────────────────────────────────────────────────────────────

def fetch_products() -> list[dict]:
    """
    Fetch all Shopify products using products.json.
    """

    session = requests.Session()
    session.headers.update(SHOP_HDRS)

    all_products = []

    for page in range(1, 60):

        url = (
            f"https://{STORE_DOMAIN}/products.json"
            f"?limit=250&page={page}"
        )

        data = _get_retry(session, url)

        batch = data.get("products", [])

        print(f"  page {page} → {len(batch)} products")

        if not batch:
            break

        all_products.extend(batch)

        time.sleep(random.uniform(2, 4))

    return all_products


def _get_retry(
    session: requests.Session,
    url: str,
    attempts: int = 5
) -> dict:

    for i in range(attempts):

        try:

            r = session.get(url, timeout=30)

            if r.status_code == 429:

                wait = (2 ** i) * 5 + random.uniform(0, 3)

                print(
                    f"    rate limited → waiting {wait:.0f}s"
                )

                time.sleep(wait)

                continue

            r.raise_for_status()

            return r.json()

        except Exception as e:

            if i == attempts - 1:
                raise

            print(
                f"    request failed → retrying "
                f"({i + 1}/{attempts - 1}): {e}"
            )

            time.sleep(5 * (i + 1))

    return {}


# ─────────────────────────────────────────────────────────────────────────────
# STORE INFO
# ─────────────────────────────────────────────────────────────────────────────

def fetch_store_info() -> dict:
    """
    Scrape address, phone, and hours from homepage.
    Falls back field-by-field if scraping fails.
    """

    found = {}

    try:

        r = requests.get(
            f"https://{STORE_DOMAIN}/",
            headers={
                **SHOP_HDRS,
                "Accept": "text/html",
            },
            timeout=30,
        )

        r.raise_for_status()

        text = r.text

        # Address
        m = re.search(
            r"Visit our store at\s+([^<\n\"]+)",
            text
        )

        if m:
            found["address"] = (
                m.group(1)
                .strip()
                .rstrip(".")
            )

        # Phone
        m = re.search(
            r"tel:\+?1?\s*([\d\s()\-\.]{7,})",
            text
        )

        if m:

            digits = re.sub(
                r"\D",
                "",
                m.group(1)
            )

            found["phone"] = (
                f"({digits[:3]}) "
                f"{digits[3:6]}-"
                f"{digits[6:]}"
                if len(digits) == 10
                else m.group(1).strip()
            )

        # Hours
        m = re.search(
            r"(?:Quick Customer Support|Mon[-–]Sat)"
            r"[^\n<]*?"
            r"((?:Mon|Monday)[-–\s].+?"
            r"(?:pm|AM|PM))",
            text,
            re.IGNORECASE | re.DOTALL,
        )

        if m:

            hours = re.sub(
                r"\s+",
                " ",
                m.group(1)
            ).strip().rstrip(".")

            found["hours"] = re.sub(
                r"\s*Phone:.*",
                "",
                hours,
                flags=re.IGNORECASE
            ).strip()

    except Exception as e:

        print(
            f"  Warning: store info scrape failed "
            f"({e}) — using fallback"
        )

    merged = {
        **_STORE_FACTS_FALLBACK,
        **found,
    }

    print(f"  Address : {merged['address']}")
    print(f"  Phone   : {merged['phone']}")
    print(f"  Hours   : {merged['hours']}")

    return merged


# ─────────────────────────────────────────────────────────────────────────────
# PRODUCT PROCESSING
# ─────────────────────────────────────────────────────────────────────────────

def _variant_title(product: dict, variant: dict) -> str:

    title = (
        variant.get("title") or ""
    ).strip()

    return (
        "Default"
        if title in ("", "Default Title")
        else title
    )


def _collect_variant_records(
    products: list[dict],
) -> tuple[list[dict], int, int]:
    """
    Flatten Shopify products into one record per unique variant.
    """

    records = []

    n_in = 0
    n_out = 0

    seen = set()

    for product in products:

        category = (
            product.get("product_type")
            or "Other"
        ).strip()

        product_name = (
            product.get("title")
            or ""
        ).strip()

        if not product_name:
            continue

        handle = product.get(
            "handle",
            ""
        )

        product_url = (
            f"https://{STORE_DOMAIN}/products/{handle}"
            if handle
            else "N/A"
        )

        for variant in product.get(
            "variants",
            []
        ):

            try:

                price = f"{float(variant['price']):.2f}"

            except Exception:

                continue

            variant_name = _variant_title(
                product,
                variant
            )

            variant_id = variant.get("id")

            # Deduplicate exact product/variant/price combinations.
            key = (
                product_name,
                variant_name,
                price,
            )

            if key in seen:
                continue

            seen.add(key)

            available = bool(
                variant.get("available")
            )

            cart_link = (
                f"https://{STORE_DOMAIN}/cart/"
                f"{variant_id}:1"
                if available
                else "N/A"
            )

            if available:
                n_in += 1
            else:
                n_out += 1

            records.append(
                {
                    "product": product_name,
                    "variant": variant_name,
                    "category": category,
                    "sku": _safe_text(
                        variant.get("sku")
                    ),
                    "price": price,
                    "available": (
                        "Yes"
                        if available
                        else "No"
                    ),
                    "variant_id": _safe_text(
                        variant_id
                    ),
                    "cart_link": cart_link,
                    "product_url": product_url,
                }
            )

    return records, n_in, n_out


# ─────────────────────────────────────────────────────────────────────────────
# GROUP PRODUCTS
# ─────────────────────────────────────────────────────────────────────────────

def group_by_category(
    records: list[dict]
) -> dict[str, list[dict]]:
    """
    Category → records
    """

    grouped = defaultdict(list)

    for record in records:

        grouped[
            record["category"]
        ].append(record)

    return dict(grouped)


def group_category_by_product(
    records: list[dict]
) -> dict[str, list[dict]]:
    """
    Product → variants
    """

    grouped = defaultdict(list)

    for record in records:

        grouped[
            record["product"]
        ].append(record)

    return dict(grouped)


# ─────────────────────────────────────────────────────────────────────────────
# MARKDOWN — SHOPPING INDEX
# ─────────────────────────────────────────────────────────────────────────────

def build_shopping_index(
    records: list[dict],
    stamp: str,
) -> bytes:
    """
    Build a compact shopping index containing only currently
    available products.

    This is optimized for queries such as:

        "I want a goldfish"
        "What shrimp do you have?"
        "What plants are in stock?"
        "Do you have filters?"
    """

    available_records = [
        r
        for r in records
        if r["available"] == "Yes"
    ]

    grouped_categories = group_by_category(
        available_records
    )

    lines = []

    lines.append(
        "# CUBOID AQUATICS — CURRENT PRODUCTS"
    )

    lines.append("")

    lines.append(
        f"Last Updated: {stamp}"
    )

    lines.append("")

    lines.append(
        "This index contains products currently "
        "marked as available by the Cuboid Aquatics "
        "online store."
    )

    lines.append("")

    # Sort categories alphabetically.
    for category in sorted(
        grouped_categories.keys(),
        key=str.lower
    ):

        category_records = grouped_categories[
            category
        ]

        lines.append(
            f"## {_safe_heading(category)}"
        )

        lines.append("")

        products = group_category_by_product(
            category_records
        )

        for product_name in sorted(
            products.keys(),
            key=str.lower
        ):

            variants = products[
                product_name
            ]

            lines.append(
                f"### {_safe_heading(product_name)}"
            )

            lines.append("")

            # Sort variants alphabetically.
            for record in sorted(
                variants,
                key=lambda x: x["variant"].lower()
            ):

                variant = record["variant"]

                if variant == "Default":
                    lines.append(
                        f"- ${record['price']}"
                    )
                else:
                    lines.append(
                        f"- {variant} — "
                        f"${record['price']}"
                    )

            lines.append("")

    if not available_records:

        lines.append(
            "No products are currently marked "
            "as available."
        )

    return "\n".join(lines).encode(
        "utf-8"
    )


# ─────────────────────────────────────────────────────────────────────────────
# MARKDOWN — DETAILED CATEGORY FILE
# ─────────────────────────────────────────────────────────────────────────────

def build_category_markdown(
    category: str,
    records: list[dict],
    stamp: str,
    part: int | None = None,
    total_parts: int | None = None,
) -> bytes:
    """
    Build a detailed Markdown file for one category.

    Structure:

        Category
            Product
                Variant
                    Price
                    Availability
                    SKU
                    Variant ID
                    Cart Link
                    Product URL
    """

    lines = []

    title = (
        f"# {STORE_NAME} — "
        f"{_safe_heading(category)}"
    )

    if part is not None and total_parts:
        title += (
            f" (Part {part} of {total_parts})"
        )

    lines.append(title)

    lines.append("")

    lines.append(
        f"Last Updated: {stamp}"
    )

    lines.append("")

    lines.append(
        "Product inventory and variant information "
        "scraped directly from the Cuboid Aquatics "
        "online store."
    )

    lines.append("")

    # Separate available and unavailable products.
    in_stock = [
        r
        for r in records
        if r["available"] == "Yes"
    ]

    out_of_stock = [
        r
        for r in records
        if r["available"] != "Yes"
    ]

    # ──────────────────────────────────────────
    # IN STOCK
    # ──────────────────────────────────────────

    if in_stock:

        lines.append("## CURRENTLY IN STOCK")
        lines.append("")

        products = group_category_by_product(
            in_stock
        )

        for product_name in sorted(
            products.keys(),
            key=str.lower
        ):

            lines.append(
                f"### {_safe_heading(product_name)}"
            )

            lines.append("")

            for record in sorted(
                products[product_name],
                key=lambda x: x["variant"].lower()
            ):

                lines.extend(
                    _format_variant(record)
                )

                lines.append("")

    # ──────────────────────────────────────────
    # OUT OF STOCK
    # ──────────────────────────────────────────

    if out_of_stock:

        lines.append(
            "## CURRENTLY OUT OF STOCK"
        )

        lines.append("")

        products = group_category_by_product(
            out_of_stock
        )

        for product_name in sorted(
            products.keys(),
            key=str.lower
        ):

            lines.append(
                f"### {_safe_heading(product_name)}"
            )

            lines.append("")

            for record in sorted(
                products[product_name],
                key=lambda x: x["variant"].lower()
            ):

                lines.extend(
                    _format_variant(record)
                )

                lines.append("")

    return "\n".join(lines).encode(
        "utf-8"
    )


def _format_variant(
    record: dict
) -> list[str]:
    """
    Format one variant.

    Keeps customer-facing information separate
    from backend/order information.
    """

    lines = []

    variant = record["variant"]

    if variant == "Default":

        lines.append(
            "#### Product"
        )

    else:

        lines.append(
            f"#### Variant: "
            f"{_safe_heading(variant)}"
        )

    lines.append("")

    lines.append(
        f"- Price: ${record['price']}"
    )

    lines.append(
        f"- Availability: "
        f"{'In Stock' if record['available'] == 'Yes' else 'Out of Stock'}"
    )

    lines.append("")

    lines.append(
        "Order Data:"
    )

    lines.append(
        f"- SKU: {record['sku']}"
    )

    lines.append(
        f"- Variant ID: {record['variant_id']}"
    )

    lines.append(
        f"- Cart Link: {record['cart_link']}"
    )

    lines.append(
        f"- Product URL: {record['product_url']}"
    )

    return lines


# ─────────────────────────────────────────────────────────────────────────────
# BUILD ALL MARKDOWN FILES
# ─────────────────────────────────────────────────────────────────────────────

def build_product_markdown_files(
    products: list[dict],
    stamp: str,
) -> tuple[list[tuple[str, bytes]], int, int]:

    records, n_in, n_out = (
        _collect_variant_records(products)
    )

    if not records:
        raise RuntimeError(
            "No valid product variants were generated."
        )

    category_groups = group_by_category(
        records
    )

    files = []

    # ──────────────────────────────────────────
    # 1. SHOPPING INDEX
    # ──────────────────────────────────────────

    shopping_index = build_shopping_index(
        records,
        stamp,
    )

    files.append(
        (
            SHOPPING_INDEX_FILENAME,
            shopping_index,
        )
    )

    # ──────────────────────────────────────────
    # 2. CATEGORY FILES
    # ──────────────────────────────────────────

    for category in sorted(
        category_groups.keys(),
        key=str.lower
    ):

        category_records = category_groups[
            category
        ]

        # Get unique products.
        unique_products = sorted(
            {
                r["product"]
                for r in category_records
            },
            key=str.lower
        )

        # No splitting needed.
        if (
            MAX_PRODUCTS_PER_FILE is None
            or len(unique_products)
            <= MAX_PRODUCTS_PER_FILE
        ):

            filename = (
                f"{PRODUCT_FILE_PREFIX}-"
                f"{_safe_filename(category)}.md"
            )

            content = build_category_markdown(
                category,
                category_records,
                stamp,
            )

            files.append(
                (
                    filename,
                    content,
                )
            )

            continue

        # ──────────────────────────────────────
        # Large category → split by products
        # ──────────────────────────────────────

        total_parts = (
            len(unique_products)
            + MAX_PRODUCTS_PER_FILE
            - 1
        ) // MAX_PRODUCTS_PER_FILE

        for part_number in range(
            1,
            total_parts + 1
        ):

            start = (
                part_number - 1
            ) * MAX_PRODUCTS_PER_FILE

            end = (
                start
                + MAX_PRODUCTS_PER_FILE
            )

            selected_products = set(
                unique_products[start:end]
            )

            part_records = [
                r
                for r in category_records
                if r["product"]
                in selected_products
            ]

            filename = (
                f"{PRODUCT_FILE_PREFIX}-"
                f"{_safe_filename(category)}-"
                f"part{part_number}.md"
            )

            content = build_category_markdown(
                category,
                part_records,
                stamp,
                part_number,
                total_parts,
            )

            files.append(
                (
                    filename,
                    content,
                )
            )

    return files, n_in, n_out


# ─────────────────────────────────────────────────────────────────────────────
# GHL — FAQ API
# ─────────────────────────────────────────────────────────────────────────────

def ghl_list_faqs() -> list[dict]:

    all_faqs = []

    last_id = None

    while True:

        params = {
            "knowledgeBaseId": GHL_KB_ID,
            "locationId": GHL_LOCATION_ID,
            "limit": 100,
        }

        if last_id:
            params["lastFaqId"] = last_id

        r = requests.get(
            f"{GHL_BASE}/knowledge-bases/faqs",
            headers=GHL_JSON_HDRS,
            params=params,
            timeout=30,
        )

        r.raise_for_status()

        data = r.json()

        batch = data.get(
            "faqs",
            []
        )

        all_faqs.extend(batch)

        if (
            not data.get("hasMore")
            or not batch
        ):
            break

        last_id = data.get(
            "lastFaqId"
        )

    return all_faqs


def ghl_delete_faq(
    faq_id: str
) -> None:

    r = requests.delete(
        f"{GHL_BASE}/knowledge-bases/faqs/{faq_id}",
        headers=GHL_JSON_HDRS,
        params={
            "locationId": GHL_LOCATION_ID
        },
        timeout=30,
    )

    r.raise_for_status()


def ghl_create_faq(
    question: str,
    answer: str
) -> None:

    r = requests.post(
        f"{GHL_BASE}/knowledge-bases/faqs",
        headers=GHL_JSON_HDRS,
        json={
            "locationId": GHL_LOCATION_ID,
            "knowledgeBaseId": GHL_KB_ID,
            "question": question,
            "answer": answer,
        },
        timeout=30,
    )

    r.raise_for_status()


def ghl_sync_faqs(
    store: dict,
    stamp: str
) -> None:

    """
    Replace all existing FAQs with:
        1. Store information
        2. Agent rules
    """

    old = ghl_list_faqs()

    print(
        f"  Deleting {len(old)} existing FAQs …"
    )

    for faq in old:

        ghl_delete_faq(
            faq["id"]
        )

        time.sleep(0.3)

    faqs = [

        (
            "What are the store hours, address, and phone number?",

            f"Address: {store['address']}\n"
            f"Phone: {store['phone']}\n"
            f"Hours: {store['hours']}",
        ),

        (
            "How should I handle pricing, stock, invoices, and policy questions?",

            "PRODUCT SEARCH: Use the product knowledge "
            "files in this knowledge base for Cuboid "
            "Aquatics products, variants, prices, and "
            "availability.\n\n"

            "GENERIC PRODUCT REQUESTS: If a customer "
            "asks for a general product type or category "
            "such as goldfish, shrimp, plants, filters, "
            "lights, or food, search the relevant category "
            "and recommend matching products that are "
            "currently in stock. Do not assume a specific "
            "variety, size, color, or variant unless the "
            "customer specifies it.\n\n"

            "PRICING & STOCK: Only quote prices shown in "
            "the product knowledge files. Only recommend "
            "items marked In Stock. For unavailable items, "
            "quote the listed price, explain that it is "
            "currently out of stock, and offer a callback. "
            "Never invent a price or restock date.\n\n"

            "ORDER DATA: When processing an order, use the "
            "exact Variant ID and Cart Link belonging to "
            "the selected variant. Never substitute a "
            "different variant.\n\n"

            "SENDING AN INVOICE: After confirming a "
            "customer's order, use the Cart Link values "
            "for the ordered variants to build the invoice "
            "link sent by SMS. For a single item, use its "
            "Cart Link and adjust the quantity as needed. "
            "For multiple items, combine the Variant IDs "
            "and quantities into one cart URL.\n\n"

            "POLICIES: Shipping, returns, live arrival "
            "guarantee, and FAQ answers are in the web "
            "crawler sources in this knowledge base. "
            "Refer to those sources for policy questions.",
        ),

    ]

    print(
        f"  Creating {len(faqs)} FAQs …"
    )

    for question, answer in faqs:

        ghl_create_faq(
            question,
            answer
        )

        time.sleep(0.5)


# ─────────────────────────────────────────────────────────────────────────────
# GHL — FILES API
# ─────────────────────────────────────────────────────────────────────────────

def ghl_list_files() -> list[dict]:

    r = requests.get(
        f"{GHL_BASE}/knowledge-bases/files",
        headers=GHL_JSON_HDRS,
        params={
            "knowledgeBaseId": GHL_KB_ID,
            "locationId": GHL_LOCATION_ID,
            "limit": 100,
        },
        timeout=30,
    )

    r.raise_for_status()

    return (
        r.json()
        .get("data", {})
        .get("files", [])
    )


def ghl_delete_file(
    file_id: str
) -> None:

    r = requests.delete(
        f"{GHL_BASE}/knowledge-bases/files/{file_id}",
        headers=GHL_HDRS,
        params={
            "locationId": GHL_LOCATION_ID
        },
        timeout=30,
    )

    r.raise_for_status()


def ghl_upload_files(
    files: list[tuple[str, bytes]]
) -> None:

    """
    Delete old product files and upload the
    newly generated Markdown files.
    """

    old_files = ghl_list_files()

    print(
        f"  Deleting {len(old_files)} existing "
        f"file(s) …"
    )

    for file in old_files:

        ghl_delete_file(
            file["id"]
        )

        time.sleep(0.3)

    for filename, content in files:

        print(
            f"  Uploading {filename} "
            f"({len(content):,} bytes) …"
        )

        r = requests.post(
            f"{GHL_BASE}/knowledge-bases/files",

            headers=GHL_HDRS,

            data={
                "locationId": GHL_LOCATION_ID,
                "knowledgeBaseId": GHL_KB_ID,
            },

            files={
                "file": (
                    filename,
                    content,
                    "text/markdown",
                )
            },

            timeout=60,
        )

        r.raise_for_status()

        print(
            f"    → status {r.status_code}"
        )

        time.sleep(1)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main() -> None:

    stamp = datetime.now(
        ZoneInfo(TZ)
    ).strftime(
        "%A %B %d, %Y at %-I:%M %p %Z"
    )

    print(
        f"\n{'=' * 70}"
    )

    print(
        f"  Cuboid Product Sync — {stamp}"
    )

    print(
        f"{'=' * 70}\n"
    )

    # ──────────────────────────────────────────
    # STEP 1
    # ──────────────────────────────────────────

    print(
        "── STEP 1: Fetching Shopify products ──"
    )

    products = fetch_products()

    print(
        f"Total: {len(products)} products"
    )

    if len(products) < MIN_PRODUCTS:

        sys.exit(
            f"Only {len(products)} products scraped — "
            f"aborting to avoid overwriting KB with "
            f"partial data."
        )

    # ──────────────────────────────────────────
    # STEP 2
    # ──────────────────────────────────────────

    print(
        "\n── STEP 2: Scraping store information ──"
    )

    store = fetch_store_info()

    # ──────────────────────────────────────────
    # STEP 3
    # ──────────────────────────────────────────

    print(
        "\n── STEP 3: Building structured "
        "Markdown product files ──"
    )

    files, n_in, n_out = (
        build_product_markdown_files(
            products,
            stamp,
        )
    )

    total_size = sum(
        len(content)
        for _, content in files
    )

    print(
        f"  In stock variants : {n_in}"
    )

    print(
        f"  Out of stock     : {n_out}"
    )

    print(
        f"  Markdown files   : {len(files)}"
    )

    print(
        f"  Total size       : "
        f"{total_size:,} bytes"
    )

    print("")

    for filename, content in files:

        print(
            f"    • {filename} "
            f"({len(content):,} bytes)"
        )

    # ──────────────────────────────────────────
    # STEP 4
    # ──────────────────────────────────────────

    print(
        "\n── STEP 4: Syncing FAQs ──"
    )

    ghl_sync_faqs(
        store,
        stamp,
    )

    # ──────────────────────────────────────────
    # STEP 5
    # ──────────────────────────────────────────

    print(
        "\n── STEP 5: Uploading product "
        "knowledge to GHL ──"
    )

    ghl_upload_files(
        files
    )

    # ──────────────────────────────────────────
    # DONE
    # ──────────────────────────────────────────

    print(
        f"\n{'=' * 70}"
    )

    print(
        "  Done. GHL Knowledge Base updated:"
    )

    print(
        f"  • 2 FAQs — store info + agent rules"
    )

    print(
        f"  • {len(files)} Markdown file(s)"
    )

    print(
        f"  • {n_in} in-stock variants"
    )

    print(
        f"  • {n_out} out-of-stock variants"
    )

    print(
        "  • Web Crawler sources unchanged"
    )

    print(
        f"{'=' * 70}\n"
    )


if __name__ == "__main__":
    main()
