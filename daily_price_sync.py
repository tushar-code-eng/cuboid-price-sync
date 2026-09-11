"""
daily_price_sync.py — Cuboid Store → GHL Knowledge Base
Runs daily and updates two KB source types via API:

  FAQ (2 entries, always fresh):
    • Store info     — address, phone, hours scraped from homepage
    • Agent rules    — how the bot handles price/stock/policy calls + how to send an invoice link

  Table / File upload (1 CSV, replaced daily):
    • Full product list: category, product, variant, SKU, price, availability,
      variant ID, and a pre-built cart link for in-stock items.

  Web Crawler (manual, one-time in GHL UI):
    Add these 6 URLs once — GHL crawls and trains them automatically:
      https://cuboidstore.com/pages/guarantee
      https://cuboidstore.com/pages/shipping-policy
      https://cuboidstore.com/pages/returns-refunds-claims
      https://cuboidstore.com/pages/faq
      https://cuboidstore.com/pages/terms-of-service
      https://cuboidstore.com/pages/privacy-policy

Requirements:
  pip install requests
  (python-docx is no longer needed — CSV uses the built-in csv module)

Credentials (set as GitHub Secrets or local env vars):
  GHL_API_KEY        Private Integration token (Location scope)
  GHL_LOCATION_ID    Sub-account location ID
  GHL_KB_ID          Knowledge Base ID to update

Run locally:
  GHL_API_KEY=xxx GHL_LOCATION_ID=yyy GHL_KB_ID=zzz python daily_price_sync.py

Daily automation:
  Handled by .github/workflows/daily_sync.yml

NOTE ON THE UPLOAD ENDPOINT:
  This still POSTs to /knowledge-base/files, the same endpoint used before
  for the DOCX. GHL's newer "Table Search" Knowledge Base feature is meant
  to auto-detect CSV uploads and index them as a queryable table. If, after
  the first run, the file shows up in GHL as a plain file rather than a
  Table Source, that means Table Sources need a separate endpoint — check
  GHL's API docs or support for the current one, since this feature is new
  and not fully documented publicly yet.
"""

import io, os, re, sys, time, random, requests
from datetime import datetime
from zoneinfo import ZoneInfo
from docx import Document

# ─── CONFIG ──────────────────────────────────────────────────────────────────
STORE_DOMAIN = "cuboidstore.com"
STORE_NAME   = "Cuboid Nature Aquarium"
TZ           = "America/New_York"
MIN_PRODUCTS = 100
PRICE_FILE_BASENAME = "cuboid-live-prices"
CHUNK_SIZE   = 500   # variants per file — keeps each doc small enough for GHL to process

# Fallback — used if homepage scrape fails for any field
_STORE_FACTS_FALLBACK = {
    "address": "6637 Easton Rd, Pipersville, PA 18947",
    "phone":   "215-794-3474",
    "hours":   "Monday–Saturday 11:00 AM – 7:00 PM, Sunday 11:00 AM – 5:00 PM",
}

# GHL credentials from environment
GHL_API_KEY     = os.environ["GHL_API_KEY"]
GHL_LOCATION_ID = os.environ["GHL_LOCATION_ID"]
GHL_KB_ID       = os.environ["GHL_KB_ID"]

GHL_BASE = "https://services.leadconnectorhq.com"
GHL_HDRS = {
    "Authorization": f"Bearer {GHL_API_KEY}",
    "Version":       "2021-07-28",
}
GHL_JSON_HDRS = {**GHL_HDRS, "Content-Type": "application/json"}

SHOP_HDRS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept":  "application/json",
    "Referer": f"https://{STORE_DOMAIN}/",
}

# ─── SHOPIFY FETCH ────────────────────────────────────────────────────────────
def fetch_products() -> list[dict]:
    session = requests.Session()
    session.headers.update(SHOP_HDRS)
    all_products: list[dict] = []
    for page in range(1, 60):
        url = f"https://{STORE_DOMAIN}/products.json?limit=250&page={page}"
        data = _get_retry(session, url)
        batch = data.get("products", [])
        print(f"  page {page} → {len(batch)}")
        if not batch:
            break
        all_products.extend(batch)
        time.sleep(random.uniform(2, 4))
    return all_products


def _get_retry(session: requests.Session, url: str, attempts: int = 5) -> dict:
    for i in range(attempts):
        try:
            r = session.get(url, timeout=30)
            if r.status_code == 429:
                wait = (2 ** i) * 5 + random.uniform(0, 3)
                print(f"    rate limited → waiting {wait:.0f}s")
                time.sleep(wait)
                continue
            r.raise_for_status()
            return r.json()
        except Exception as e:
            if i == attempts - 1:
                raise
            time.sleep(5 * (i + 1))
    return {}


# ─── STORE INFO SCRAPE ────────────────────────────────────────────────────────
def fetch_store_info() -> dict:
    """Scrape address, phone, hours from homepage. Falls back field-by-field."""
    found = {}
    try:
        r = requests.get(
            f"https://{STORE_DOMAIN}/",
            headers={**SHOP_HDRS, "Accept": "text/html"},
            timeout=30,
        )
        r.raise_for_status()
        text = r.text

        m = re.search(r"Visit our store at\s+([^<\n\"]+)", text)
        if m:
            found["address"] = m.group(1).strip().rstrip(".")

        m = re.search(r"tel:\+?1?\s*([\d\s()\-\.]{7,})", text)
        if m:
            digits = re.sub(r"\D", "", m.group(1))
            found["phone"] = (
                f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"
                if len(digits) == 10 else m.group(1).strip()
            )

        m = re.search(
            r"(?:Quick Customer Support|Mon[-–]Sat)[^\n<]*?"
            r"((?:Mon|Monday)[-–\s].+?(?:pm|AM|PM))",
            text, re.IGNORECASE | re.DOTALL,
        )
        if m:
            hours = re.sub(r"\s+", " ", m.group(1)).strip().rstrip(".")
            found["hours"] = re.sub(r"\s*Phone:.*", "", hours, flags=re.IGNORECASE).strip()

    except Exception as e:
        print(f"  Warning: store info scrape failed ({e}) — using fallback")

    merged = {**_STORE_FACTS_FALLBACK, **found}
    print(f"  Address : {merged['address']}")
    print(f"  Phone   : {merged['phone']}")
    print(f"  Hours   : {merged['hours']}")
    return merged


# ─── PRODUCT PROCESSING ───────────────────────────────────────────────────────
def _variant_title(product: dict, variant: dict) -> str:
    t = (variant.get("title") or "").strip()
    return "Default" if t in ("", "Default Title") else t


def _collect_variant_records(products: list[dict]) -> tuple[list[dict], int, int]:
    """Flatten products into one record per unique variant."""
    records = []
    n_in = n_out = 0
    seen = set()

    for p in products:
        cat = p.get("product_type") or "Other"
        handle = p.get("handle", "")
        product_url = f"https://{STORE_DOMAIN}/products/{handle}" if handle else "N/A"

        for v in p.get("variants", []):
            try:
                price = f"{float(v['price']):.2f}"
            except Exception:
                continue

            variant_id = v.get("id")
            key = (p["title"].strip(), _variant_title(p, v), price)
            if key in seen:
                continue
            seen.add(key)

            available = bool(v.get("available"))
            cart_link = f"https://{STORE_DOMAIN}/cart/{variant_id}:1" if available else "N/A"

            if available:
                n_in += 1
            else:
                n_out += 1

            records.append({
                "product": p["title"].strip(),
                "variant": _variant_title(p, v),
                "category": cat,
                "sku": v.get("sku", "N/A"),
                "price": price,
                "available": "Yes" if available else "No",
                "variant_id": variant_id,
                "cart_link": cart_link,
                "product_url": product_url,
            })

    return records, n_in, n_out


def _records_to_docx(records: list[dict], stamp: str, part: int, total_parts: int) -> bytes:
    doc = Document()
    title = f"{STORE_NAME} — Live Product Listing (Part {part} of {total_parts})"
    doc.add_heading(title, level=0)
    doc.add_paragraph(f"Updated: {stamp}")
    doc.add_paragraph("")

    for r in records:
        doc.add_paragraph(f"Product: {r['product']}")
        doc.add_paragraph(f"Variant: {r['variant']}")
        doc.add_paragraph(f"Category: {r['category']}")
        doc.add_paragraph(f"SKU: {r['sku']}")
        doc.add_paragraph(f"Price: ${r['price']}")
        doc.add_paragraph(f"Available: {r['available']}")
        doc.add_paragraph(f"Variant ID: {r['variant_id']}")
        doc.add_paragraph(f"Cart Link: {r['cart_link']}")
        doc.add_paragraph(f"Product URL: {r['product_url']}")
        doc.add_paragraph("---")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_price_docx_chunks(products: list[dict], stamp: str) -> tuple[list[tuple[str, bytes]], int, int]:
    """
    Build multiple smaller DOCX files instead of one giant one — GHL's
    document processor times out on very large files (~4,700+ variants
    in one doc), so this splits into CHUNK_SIZE-variant pieces instead.

    Returns a list of (filename, docx_bytes) pairs, plus in/out-of-stock counts.
    """
    records, n_in, n_out = _collect_variant_records(products)

    chunks = [records[i:i + CHUNK_SIZE] for i in range(0, len(records), CHUNK_SIZE)]
    total_parts = len(chunks)

    files = []
    for i, chunk in enumerate(chunks, start=1):
        filename = f"{PRICE_FILE_BASENAME}-part{i}.docx"
        docx_bytes = _records_to_docx(chunk, stamp, i, total_parts)
        files.append((filename, docx_bytes))

    return files, n_in, n_out


# ─── GHL — FAQ API ────────────────────────────────────────────────────────────
def ghl_list_faqs() -> list[dict]:
    all_faqs: list[dict] = []
    last_id = None
    while True:
        params: dict = {
            "knowledgeBaseId": GHL_KB_ID,
            "locationId":      GHL_LOCATION_ID,
            "limit":           100,
        }
        if last_id:
            params["lastFaqId"] = last_id
        r = requests.get(
            f"{GHL_BASE}/knowledge-bases/faqs",
            headers=GHL_JSON_HDRS, params=params, timeout=30,
        )
        r.raise_for_status()
        data = r.json()
        batch = data.get("faqs", [])
        all_faqs.extend(batch)
        if not data.get("hasMore") or not batch:
            break
        last_id = data.get("lastFaqId")
    return all_faqs


def ghl_delete_faq(faq_id: str) -> None:
    r = requests.delete(
        f"{GHL_BASE}/knowledge-bases/faqs/{faq_id}",
        headers=GHL_JSON_HDRS,
        params={"locationId": GHL_LOCATION_ID},
        timeout=30,
    )
    r.raise_for_status()


def ghl_create_faq(question: str, answer: str) -> None:
    r = requests.post(
        f"{GHL_BASE}/knowledge-bases/faqs",
        headers=GHL_JSON_HDRS,
        json={
            "locationId":      GHL_LOCATION_ID,
            "knowledgeBaseId": GHL_KB_ID,
            "question":        question,
            "answer":          answer,
        },
        timeout=30,
    )
    r.raise_for_status()


def ghl_sync_faqs(store: dict, stamp: str) -> None:
    """Replace all existing FAQs with exactly 2: store info + agent rules."""
    old = ghl_list_faqs()
    print(f"  Deleting {len(old)} existing FAQs …")
    for f in old:
        ghl_delete_faq(f["id"])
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
            "PRICING & STOCK: The full product table (category, product, variant, SKU, "
            "price, availability, variant ID, cart link) is in the uploaded table in this "
            "knowledge base. Only recommend items marked Available = Yes. For unavailable "
            "items, quote the price, say it's not currently in stock, and offer a callback. "
            "Never invent a price. Never promise a restock date.\n\n"
            "SENDING AN INVOICE: After confirming a customer's order, use the Cart Link "
            "value(s) for the ordered variant(s) to build the invoice link sent by SMS. "
            "For a single item, use its Cart Link as-is (edit the quantity at the end, e.g. "
            "':2' for two units). For multiple items, combine the Variant IDs into one link: "
            "https://cuboidstore.com/cart/VARIANTID:QTY,VARIANTID:QTY — do not use an item's "
            "Cart Link if Available = No.\n\n"
            "POLICIES: Shipping, returns, live arrival guarantee, and FAQ answers are in the "
            "web crawler sources in this knowledge base. Refer to those for policy questions.",
        ),
    ]

    print(f"  Creating {len(faqs)} FAQs …")
    for question, answer in faqs:
        ghl_create_faq(question, answer)
        time.sleep(0.5)


# ─── GHL — FILES API ──────────────────────────────────────────────────────────
def ghl_list_files() -> list[dict]:
    r = requests.get(
        f"{GHL_BASE}/knowledge-bases/files",
        headers=GHL_JSON_HDRS,
        params={
            "knowledgeBaseId": GHL_KB_ID,
            "locationId":      GHL_LOCATION_ID,
            "limit":           100,
        },
        timeout=30,
    )
    r.raise_for_status()
    return r.json().get("data", {}).get("files", [])


def ghl_delete_file(file_id: str) -> None:
    r = requests.delete(
        f"{GHL_BASE}/knowledge-bases/files/{file_id}",
        headers=GHL_HDRS,
        params={"locationId": GHL_LOCATION_ID},
        timeout=30,
    )
    r.raise_for_status()


def ghl_upload_files(chunks: list[tuple[str, bytes]]) -> None:
    """Delete all existing files, then upload each chunk as its own document."""
    old_files = ghl_list_files()
    print(f"  Deleting {len(old_files)} existing file(s) …")
    for f in old_files:
        ghl_delete_file(f["id"])
        time.sleep(0.3)

    for filename, docx_bytes in chunks:
        print(f"  Uploading {filename} ({len(docx_bytes):,} bytes) …")
        r = requests.post(
            f"{GHL_BASE}/knowledge-bases/files",
            headers=GHL_HDRS,   # no Content-Type — requests sets multipart boundary
            data={
                "locationId":      GHL_LOCATION_ID,
                "knowledgeBaseId": GHL_KB_ID,
            },
            files={
                "file": (
                    filename,
                    docx_bytes,
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            },
            timeout=60,
        )
        r.raise_for_status()
        print(f"    → status {r.status_code}")
        time.sleep(1)   # brief pause between uploads


# ─── MAIN ─────────────────────────────────────────────────────────────────────
def main() -> None:
    stamp = datetime.now(ZoneInfo(TZ)).strftime("%A %B %d, %Y at %-I:%M %p %Z")
    print(f"\n{'='*60}")
    print(f"  Cuboid Price Sync — {stamp}")
    print(f"{'='*60}\n")

    print("── STEP 1: Fetching Shopify products ──")
    products = fetch_products()
    print(f"Total: {len(products)} products")
    if len(products) < MIN_PRODUCTS:
        sys.exit(f"Only {len(products)} scraped — aborting to avoid overwriting KB with partial data")

    print("\n── STEP 2: Scraping store info ──")
    store = fetch_store_info()

    print("\n── STEP 3: Building product listing DOCX (chunked) ──")
    chunks, n_in, n_out = build_price_docx_chunks(products, stamp)
    total_size = sum(len(b) for _, b in chunks)
    print(f"  In stock: {n_in}  |  Out of stock: {n_out}  |  {len(chunks)} file(s)  |  Total size: {total_size:,} bytes")

    print("\n── STEP 4: Syncing FAQs ──")
    ghl_sync_faqs(store, stamp)

    print("\n── STEP 5: Uploading product listing to GHL KB ──")
    ghl_upload_files(chunks)

    print(f"\n{'='*60}")
    print(f"  Done. KB updated:")
    print(f"  • 2 FAQs  — store info + agent rules (incl. invoice instructions)")
    print(f"  • {len(chunks)} File(s) — {n_in} in-stock, {n_out} out-of-stock variants total")
    print(f"  • Web Crawler sources unchanged (manual, policy pages)")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
