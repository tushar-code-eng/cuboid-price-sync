"""
daily_price_sync.py — Cuboid Store → GHL Knowledge Base
Runs daily and updates two KB source types via API:

  FAQ (2 entries, always fresh):
    • Store info     — address, phone, hours scraped from homepage
    • Agent rules    — how the bot handles price/stock/policy calls

  File upload (1 DOCX, replaced daily):
    • Full in-stock price list by category
    • Full out-of-stock price list by category

  Web Crawler (manual, one-time in GHL UI):
    Add these 6 URLs once — GHL crawls and trains them automatically:
      https://cuboidstore.com/pages/guarantee
      https://cuboidstore.com/pages/shipping-policy
      https://cuboidstore.com/pages/returns-refunds-claims
      https://cuboidstore.com/pages/faq
      https://cuboidstore.com/pages/terms-of-service
      https://cuboidstore.com/pages/privacy-policy

Requirements:
  pip install requests python-docx

Credentials (set as GitHub Secrets or local env vars):
  GHL_API_KEY        Private Integration token (Location scope)
  GHL_LOCATION_ID    Sub-account location ID
  GHL_KB_ID          Knowledge Base ID to update

Run locally:
  GHL_API_KEY=xxx GHL_LOCATION_ID=yyy GHL_KB_ID=zzz python daily_price_sync.py

Daily automation:
  Handled by .github/workflows/daily_sync.yml
"""

import io, os, re, sys, time, random, requests
from datetime import datetime
from zoneinfo import ZoneInfo
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ─── CONFIG ──────────────────────────────────────────────────────────────────
STORE_DOMAIN = "cuboidstore.com"
STORE_NAME   = "Cuboid Nature Aquarium"
TZ           = "America/New_York"
MIN_PRODUCTS = 100
PRICE_FILE_NAME = "cuboid-live-prices.docx"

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

        # Address
        m = re.search(r"Visit our store at\s+([^<\n\"]+)", text)
        if m:
            found["address"] = m.group(1).strip().rstrip(".")

        # Phone (tel: link)
        m = re.search(r"tel:\+?1?\s*([\d\s()\-\.]{7,})", text)
        if m:
            digits = re.sub(r"\D", "", m.group(1))
            found["phone"] = (
                f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"
                if len(digits) == 10 else m.group(1).strip()
            )

        # Hours (features strip)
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
def _label(product: dict, variant: dict) -> str:
    t = (variant.get("title") or "").strip()
    if t in ("", "Default Title"):
        return product["title"].strip()
    return f"{product['title'].strip()} – {t}"


def split_stock(products: list[dict]) -> tuple[dict, dict]:
    ins: dict[str, list] = {}
    out: dict[str, list] = {}
    seen_in, seen_out = set(), set()
    for p in products:
        cat = p.get("product_type") or "Other"
        for v in p.get("variants", []):
            label = _label(p, v)
            try:
                price = f"{float(v['price']):.2f}"
            except Exception:
                continue
            key = (label, price)
            if v.get("available"):
                if key in seen_in: continue
                seen_in.add(key)
                ins.setdefault(cat, []).append((label, price))
            else:
                if key in seen_out: continue
                seen_out.add(key)
                out.setdefault(cat, []).append((label, price))
    for d in (ins, out):
        for c in d: d[c].sort()
    return ins, out


# ─── DOCX BUILDER ─────────────────────────────────────────────────────────────
def build_price_docx(ins: dict, out: dict, store: dict, stamp: str) -> bytes:
    """Build a DOCX price list. Returns raw bytes ready to upload."""
    doc = Document()

    # — Title
    title = doc.add_heading(f"{STORE_NAME} — Live Price List", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(f"Updated: {stamp}").alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("")

    # — Store information
    doc.add_heading("Store Information", level=1)
    doc.add_paragraph(f"Address : {store['address']}")
    doc.add_paragraph(f"Phone   : {store['phone']}")
    doc.add_paragraph(f"Hours   : {store['hours']}")
    doc.add_paragraph("")

    # — Agent instructions
    doc.add_heading("Agent Instructions", level=1)
    for line in [
        "Only recommend items listed under IN STOCK.",
        "For OUT OF STOCK items: quote the known price, say it is unavailable right now, "
        "and offer to take the customer's name and phone number for a callback.",
        "Never invent a price. Never promise a restock date.",
        "A price listed as 'Pair' means two fish — quote Male or Female price for a single fish.",
        "For all policy questions (shipping, returns, guarantee, FAQs) refer to the "
        "policy pages in the knowledge base.",
    ]:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(line)
    doc.add_paragraph("")

    # — In stock
    n_in = sum(len(v) for v in ins.values())
    doc.add_heading(f"IN STOCK — {n_in} items available to order now", level=1)
    for cat in sorted(ins):
        doc.add_heading(f"{cat}  ({len(ins[cat])} items)", level=2)
        for name, price in ins[cat]:
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(f"{name}: ${price}")

    doc.add_paragraph("")

    # — Out of stock
    n_out = sum(len(v) for v in out.values())
    doc.add_heading(
        f"OUT OF STOCK — {n_out} items (price known, not available)", level=1
    )
    doc.add_paragraph(
        "Do not recommend these. Quote the price, say it is not currently in stock, "
        "and offer a callback."
    )
    for cat in sorted(out):
        doc.add_heading(f"{cat}  ({len(out[cat])} items)", level=2)
        for name, price in out[cat]:
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(f"{name}: ${price}")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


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
    # Delete old
    old = ghl_list_faqs()
    print(f"  Deleting {len(old)} existing FAQs …")
    for f in old:
        ghl_delete_faq(f["id"])
        time.sleep(0.3)

    # Create 2 fresh entries
    faqs = [
        (
            "What are the store hours, address, and phone number?",
            f"Address: {store['address']}\n"
            f"Phone: {store['phone']}\n"
            f"Hours: {store['hours']}",
        ),
        (
            "How should I handle pricing, stock, and policy questions?",
            "PRICING & STOCK: The full price list with in-stock and out-of-stock items "
            "is in the uploaded price-list document in this knowledge base. "
            "Only recommend IN STOCK items. For out-of-stock items quote the price, "
            "say it is unavailable, and offer to take a callback. "
            "Never invent a price. Never promise a restock date. "
            "A 'Pair' price is for two fish — quote Male or Female price for one fish.\n\n"
            "POLICIES: Shipping, returns, live arrival guarantee, and FAQ answers "
            "are in the web crawler sources in this knowledge base. "
            "Refer to those for any policy questions.",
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
    return r.json().get("files", [])


def ghl_delete_file(file_id: str) -> None:
    r = requests.delete(
        f"{GHL_BASE}/knowledge-bases/files/{file_id}",
        headers=GHL_HDRS,
        params={"locationId": GHL_LOCATION_ID},
        timeout=30,
    )
    r.raise_for_status()


def ghl_upload_file(docx_bytes: bytes) -> None:
    """Upload price list DOCX, replacing the previous one."""
    # Delete old files first
    old_files = ghl_list_files()
    print(f"  Deleting {len(old_files)} existing file(s) …")
    for f in old_files:
        ghl_delete_file(f["id"])
        time.sleep(0.3)

    # Upload new file
    print(f"  Uploading {PRICE_FILE_NAME} ({len(docx_bytes):,} bytes) …")
    r = requests.post(
        f"{GHL_BASE}/knowledge-bases/files",
        headers=GHL_HDRS,   # no Content-Type — requests sets multipart boundary
        data={
            "locationId":      GHL_LOCATION_ID,
            "knowledgeBaseId": GHL_KB_ID,
        },
        files={
            "file": (
                PRICE_FILE_NAME,
                docx_bytes,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        },
        timeout=60,
    )
    r.raise_for_status()
    print(f"  Upload successful — status {r.status_code}")


# ─── MAIN ─────────────────────────────────────────────────────────────────────
def main() -> None:
    stamp = datetime.now(ZoneInfo(TZ)).strftime("%A %B %d, %Y at %-I:%M %p %Z")
    print(f"\n{'='*60}")
    print(f"  Cuboid Price Sync — {stamp}")
    print(f"{'='*60}\n")

    # 1. Fetch products
    print("── STEP 1: Fetching Shopify products ──")
    products = fetch_products()
    print(f"Total: {len(products)} products")
    if len(products) < MIN_PRODUCTS:
        sys.exit(f"Only {len(products)} scraped — aborting to avoid overwriting KB with partial data")

    ins, out = split_stock(products)
    n_in  = sum(len(v) for v in ins.values())
    n_out = sum(len(v) for v in out.values())
    print(f"In stock: {n_in}  |  Out of stock: {n_out}  |  Categories: {len(set(list(ins)+list(out)))}\n")

    # 2. Scrape store info
    print("── STEP 2: Scraping store info ──")
    store = fetch_store_info()
    print()

    # 3. Build DOCX
    print("── STEP 3: Building price list DOCX ──")
    docx_bytes = build_price_docx(ins, out, store, stamp)
    print(f"  DOCX size: {len(docx_bytes):,} bytes\n")

    # 4. Sync FAQs (store info + agent rules)
    print("── STEP 4: Syncing FAQs ──")
    ghl_sync_faqs(store, stamp)
    print()

    # 5. Upload DOCX (replace old file)
    print("── STEP 5: Uploading price list to GHL KB ──")
    ghl_upload_file(docx_bytes)
    print()

    print(f"{'='*60}")
    print(f"  Done. KB updated:")
    print(f"  • 2 FAQs  — store info + agent rules")
    print(f"  • 1 File  — {PRICE_FILE_NAME} ({n_in} in-stock, {n_out} out-of-stock)")
    print(f"  • Web Crawler sources unchanged (manual, policy pages)")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
