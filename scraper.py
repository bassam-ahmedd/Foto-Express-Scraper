#!/usr/bin/env python3
"""
Fotoexpress Egypt -> Google Sheets scraper.

Pulls the full Shopify catalogue, splits products into category tabs plus an
"Others" tab (everything not in one of the main categories), and writes
name / link / price / availability into a Google Sheet.

Runs daily at 10:00 AM UAE time via GitHub Actions (06:00 UTC).
"""

import os
import sys
import json
import time
import datetime
import requests

BASE = "https://fotoexpresseg.com"

# Tab name  ->  Shopify collection handle.
# Order here is the order the tabs are created in the sheet.
CATEGORIES = [
    ("Cameras",                    "cameras"),
    ("Lenses",                     "all-lenses"),
    ("Lighting",                   "all-light"),
    ("Audio & Microphones",        "all-microphones"),
    ("Stands",                     "all-stands"),
    ("Light Modifiers",            "light-modifiers-1"),
    ("Instax",                     "instax"),
    ("Memory Cards & Accessories", "memory-cards-accessories"),
    ("Tripods",                    "tripods-1"),
    ("Bags & Cases",               "photography-bags-cases"),
    ("Gimbals",                    "all-gimbals"),
    ("Monitors",                   "monitors-1"),
]
OTHERS_TAB = "Others"
SUMMARY_TAB = "Summary"
SITE_URL = "https://fotoexpresseg.com"

HEADERS = ["Product Name", "Product Link", "Price (EGP)", "Availability"]

session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0 (compatible; FotoexpressScraper/1.0)"
})


def _get_json(url, retries=3):
    """GET with small retry/backoff. Returns parsed JSON or None on 404."""
    for attempt in range(retries):
        try:
            r = session.get(url, timeout=30)
            if r.status_code == 404:
                return None
            r.raise_for_status()
            return r.json()
        except Exception as e:
            if attempt == retries - 1:
                raise
            time.sleep(2 * (attempt + 1))
    return None


def fetch_all_products():
    """Return {product_id: product_dict} for the whole store."""
    products = {}
    page = 1
    while True:
        data = _get_json(f"{BASE}/products.json?limit=250&page={page}")
        batch = (data or {}).get("products", [])
        if not batch:
            break
        for p in batch:
            products[p["id"]] = p
        page += 1
        if page > 50:  # safety stop
            break
    return products


def fetch_collection_ids(handle):
    """Return the set of product IDs in a collection (paginated)."""
    ids = set()
    page = 1
    while True:
        data = _get_json(f"{BASE}/collections/{handle}/products.json?limit=250&page={page}")
        if data is None:  # 404 -> handle doesn't exist
            print(f"  WARNING: collection '{handle}' not found (404)")
            break
        batch = data.get("products", [])
        if not batch:
            break
        for p in batch:
            ids.add(p["id"])
        page += 1
        if page > 50:
            break
    return ids


def build_row(p):
    """Turn a product dict into [name, link, price, availability]."""
    name = (p.get("title") or "").strip()
    link = f"{BASE}/products/{p.get('handle', '')}"

    variants = p.get("variants", []) or []
    prices = []
    for v in variants:
        raw = v.get("price")
        if raw not in (None, "", "0.00", "0"):
            try:
                prices.append(float(raw))
            except (TypeError, ValueError):
                pass

    if prices:
        lo, hi = min(prices), max(prices)
        price = lo  # lowest variant price (matches the site's "From LE x")
    else:
        price = ""  # e.g. "Coming Soon" items priced at 0

    available = any(v.get("available") for v in variants)
    availability = "In Stock" if available else "Out of Stock"

    return [name, link, price, availability]


def collect_data():
    """Fetch everything and return ordered dict {tab_name: [rows]}."""
    print("Fetching full catalogue...")
    products = fetch_all_products()
    print(f"  {len(products)} products total")

    categorized_ids = set()
    tabs = {}

    for tab_name, handle in CATEGORIES:
        ids = fetch_collection_ids(handle)
        categorized_ids |= ids
        rows = [build_row(products[i]) for i in ids if i in products]
        rows.sort(key=lambda r: r[0].lower())  # stable A-Z order for clean daily diffs
        tabs[tab_name] = rows
        print(f"  {tab_name:<28} {len(rows)} products")

    # Others = everything not in any of the category collections
    others = [build_row(p) for pid, p in products.items() if pid not in categorized_ids]
    others.sort(key=lambda r: r[0].lower())
    tabs[OTHERS_TAB] = others
    print(f"  {OTHERS_TAB:<28} {len(others)} products")

    covered = len(categorized_ids)
    print(f"\n  In a category: {covered} | Others: {len(others)} | "
          f"Union check: {covered + len(others)} == {len(products)} total")
    return tabs


# ---------------------------------------------------------------------------
# Google Sheets writing
# ---------------------------------------------------------------------------

def write_to_sheets(tabs):
    """Write a Summary tab plus every category tab using batched API calls
    (~6 total) to stay well under Google's 60 write-requests-per-minute quota."""
    import gspread
    from google.oauth2.service_account import Credentials

    creds_info = json.loads(os.environ["GOOGLE_CREDENTIALS"])
    creds = Credentials.from_service_account_info(
        creds_info,
        scopes=["https://www.googleapis.com/auth/spreadsheets"],
    )
    gc = gspread.authorize(creds)
    sh = gc.open_by_key(os.environ["SPREADSHEET_ID"])

    stamp = datetime.datetime.now(datetime.timezone.utc).astimezone(
        datetime.timezone(datetime.timedelta(hours=4))  # UAE / GST
    ).strftime("%Y-%m-%d %H:%M +04")

    data_tabs = [name for name, _ in CATEGORIES] + [OTHERS_TAB]
    all_tabs = [SUMMARY_TAB] + data_tabs  # Summary first

    # 1) Which tabs already exist?
    existing = {ws.title for ws in sh.worksheets()}

    # 2) Create any missing tabs in a single batch call (Summary pinned first)
    add_requests = []
    for name in all_tabs:
        if name not in existing:
            props = {"title": name}
            if name == SUMMARY_TAB:
                props["index"] = 0
            add_requests.append({"addSheet": {"properties": props}})
    if add_requests:
        sh.batch_update({"requests": add_requests})

    # Map tab title -> sheetId (needed for formatting)
    meta = sh.fetch_sheet_metadata()
    sheet_id = {s["properties"]["title"]: s["properties"]["sheetId"]
                for s in meta["sheets"]}

    # 3) Clear all target tabs in one call
    sh.values_batch_clear({"ranges": [f"'{name}'" for name in all_tabs]})

    # 4) Build the Summary table from the category data
    summary_header = ["Category", "Products", "In Stock", "Sold Out"]
    summary_rows = []
    for name in data_tabs:
        rows = tabs[name]
        in_stock = sum(1 for r in rows if r[3] == "In Stock")
        sold_out = sum(1 for r in rows if r[3] == "Out of Stock")
        summary_rows.append([name, len(rows), in_stock, sold_out])

    total_row = None
    summary_values = (
        [summary_header] + summary_rows
        + [[""], ["Last updated", stamp], ["Source", SITE_URL]]
    )

    # 5) Write all values in one call (no per-tab timestamp anymore)
    data = [{"range": f"'{SUMMARY_TAB}'!A1", "values": summary_values}]
    for name in data_tabs:
        data.append({"range": f"'{name}'!A1", "values": [HEADERS] + tabs[name]})
    sh.values_batch_update({"valueInputOption": "USER_ENTERED", "data": data})

    # 6) All formatting in one call
    fmt = []

    # --- Summary tab formatting ---
    sid = sheet_id[SUMMARY_TAB]
    n_cat = len(summary_rows)
    fmt.append({"repeatCell": {
        "range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
                  "startColumnIndex": 0, "endColumnIndex": 4},
        "cell": {"userEnteredFormat": {"textFormat": {"bold": True}}},
        "fields": "userEnteredFormat.textFormat.bold"}})
    fmt.append({"updateSheetProperties": {
        "properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 1}},
        "fields": "gridProperties.frozenRowCount"}})
    # bold the "Last updated"/"Source" labels (two rows after categories + blank row)
    fmt.append({"repeatCell": {
        "range": {"sheetId": sid, "startRowIndex": n_cat + 2, "endRowIndex": n_cat + 4,
                  "startColumnIndex": 0, "endColumnIndex": 1},
        "cell": {"userEnteredFormat": {"textFormat": {"bold": True}}},
        "fields": "userEnteredFormat.textFormat.bold"}})
    # thousands separators for the count columns B:D
    fmt.append({"repeatCell": {
        "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": n_cat + 1,
                  "startColumnIndex": 1, "endColumnIndex": 4},
        "cell": {"userEnteredFormat": {
            "numberFormat": {"type": "NUMBER", "pattern": "#,##0"}}},
        "fields": "userEnteredFormat.numberFormat"}})

    # --- Category tab formatting ---
    for name in data_tabs:
        sid = sheet_id[name]
        n = len(tabs[name])
        fmt.append({"repeatCell": {
            "range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
                      "startColumnIndex": 0, "endColumnIndex": 4},
            "cell": {"userEnteredFormat": {"textFormat": {"bold": True}}},
            "fields": "userEnteredFormat.textFormat.bold"}})
        fmt.append({"updateSheetProperties": {
            "properties": {"sheetId": sid,
                           "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount"}})
        if n > 0:
            fmt.append({"repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": n + 1,
                          "startColumnIndex": 2, "endColumnIndex": 3},
                "cell": {"userEnteredFormat": {
                    "numberFormat": {"type": "NUMBER", "pattern": "#,##0"}}},
                "fields": "userEnteredFormat.numberFormat"}})
    sh.batch_update({"requests": fmt})

    print(f"  wrote {SUMMARY_TAB} ({len(summary_rows)} categories)")
    for name in data_tabs:
        print(f"  wrote {name} ({len(tabs[name])} rows)")

    # 7) Remove the default empty starter sheet if it's still there and unused
    for default in ("Sheet1", "Sheet"):
        if default in sheet_id and default not in all_tabs:
            try:
                ws = sh.worksheet(default)
                if not any(any(c.strip() for c in row) for row in ws.get_all_values()):
                    sh.del_worksheet(ws)
                    print(f"  removed empty default tab '{default}'")
            except Exception:
                pass


def scheduled_slot_is_now():
    """For scheduled runs only: proceed only when it's the 05:xx or 17:xx hour
    in Cairo. Four UTC cron triggers cover both summer (UTC+3) and winter (UTC+2)
    offsets; this gate lets through just the two that land on 5:30 AM / 5:30 PM
    Egypt time, so the schedule stays correct across daylight-saving changes.
    Manual ('Run workflow') and local runs are never gated."""
    if os.environ.get("GITHUB_EVENT_NAME", "") != "schedule":
        return True
    from zoneinfo import ZoneInfo
    hour = datetime.datetime.now(ZoneInfo("Africa/Cairo")).hour
    return hour in (5, 17)


def main():
    if not scheduled_slot_is_now():
        from zoneinfo import ZoneInfo
        now = datetime.datetime.now(ZoneInfo("Africa/Cairo")).strftime("%H:%M")
        print(f"Cairo time is {now} — not a 05:30/17:30 slot. Skipping this trigger.")
        return

    tabs = collect_data()

    if os.environ.get("DRY_RUN") == "1":
        print("\nDRY_RUN=1 -> skipping Google Sheets write.")
        # dump a small sample so we can eyeball the output
        for name in ["Cameras", "Others"]:
            print(f"\n--- sample: {name} ---")
            for row in tabs[name][:5]:
                print(row)
        return

    print("\nWriting to Google Sheet...")
    write_to_sheets(tabs)
    print("Done.")


if __name__ == "__main__":
    main()
