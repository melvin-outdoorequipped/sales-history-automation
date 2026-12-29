import os
import io
import csv
import gzip
import math
import time
import base64
import pickle
from datetime import datetime
from zoneinfo import ZoneInfo
from playwright.sync_api import sync_playwright
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# --- CONFIGURATION ---
SELLER_CENTRAL_URL = os.environ.get(
    "SELLER_CENTRAL_URL",
    "https://sellercentral.amazon.com/myinventory/inventory/views/fix-issues?fulfilledBy=all&page=1&pageSize=100&sort=date_created_desc&status=search_suppressed&ngs_redirect=false"
)
GDRIVE_FOLDER_ID = "1aEF8SZNJTNRGfLbzdftm9VdcNGY6cH_e"
SESSION_FILE = "seller_central_state.json"

PHT_TZ = ZoneInfo("Asia/Manila")
HEADLESS = os.environ.get("HEADLESS", "1").strip() == "1"


def get_drive_service():
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    if not token_b64:
        raise ValueError("❌ GOOGLE_TOKEN_PICKLE_B64 environment variable is missing!")

    creds = pickle.loads(base64.b64decode(token_b64))
    if not creds.valid and creds.expired and creds.refresh_token:
        creds.refresh(Request())

    return build("drive", "v3", credentials=creds)


def upload_csv_to_drive(drive_service, local_path, filename, folder_id):
    """Uploads a new dated CSV to the Drive folder without deleting or replacing previous files."""
    with open(local_path, "rb") as f:
        data = f.read()

    media = MediaIoBaseUpload(io.BytesIO(data), mimetype="text/csv", resumable=True)
    created = drive_service.files().create(
        body={"name": filename, "parents": [folder_id]},
        media_body=media,
        fields="id, name",
        supportsAllDrives=True,
    ).execute()
    print(f"✅ Uploaded to Google Drive: {created.get('name')} (ID: {created.get('id')})")


def restore_session_file():
    """Restores seller_central_state.json from SELLER_CENTRAL_STATE_B64 (supports gzipped or plain base64)."""
    state_b64 = os.environ.get("SELLER_CENTRAL_STATE_B64", "").strip()
    if not state_b64:
        return

    raw = base64.b64decode(state_b64)
    # Gzipped payloads always start with \x1f\x8b
    if raw.startswith(b"\x1f\x8b"):
        raw = gzip.decompress(raw)

    with open(SESSION_FILE, "wb") as f:
        f.write(raw)
    print(f"🍪 Restored Seller Central session ({len(raw)} bytes).")


def get_page_content_signature(page):
    """Snapshot of ASINs on the current page to detect when pagination loads new content."""
    return page.evaluate("""() => {
        const rows = document.querySelectorAll('div[class*="JanusTable-module__tableContentRow"]');
        const items = Array.from(rows).map(row => {
            const text = row.innerText || row.textContent || "";
            const m = text.match(/ASIN\\s+([A-Z0-9]+)/);
            return m ? m[1] : "";
        }).filter(Boolean);
        return items.sort().join("|");
    }""")


def wait_for_page_ready(page, page_num, max_wait_ms=20000):
    """Waits until JanusTable rows appear and stabilize."""
    print(f"⏳ Page {page_num}: Waiting for rows to load...")
    start = time.time()
    last_count = 0
    stable_count = 0

    while (time.time() - start) * 1000 < max_wait_ms:
        count = page.locator('div[class*="JanusTable-module__tableContentRow"]').count()
        if count == last_count and count > 0:
            stable_count += 1
        else:
            stable_count = 0
            last_count = count

        if stable_count >= 2:
            print(f"✅ Page {page_num}: Ready with {count} rows")
            return count
        page.wait_for_timeout(300)

    print(f"⚠️ Page {page_num}: Timed out waiting for rows (found {last_count})")
    return last_count


def scrape_current_page(page, page_num, scrape_date, seen_keys, all_data):
    """Extracts ASIN, SKU, Status, Status_Change_Date, FNSKU, and Product_name."""
    rows_data = page.evaluate("""() => {
        const rows = document.querySelectorAll('div[class*="JanusTable-module__tableContentRow"]');
        return Array.from(rows).map(row => {
            const rowText = row.innerText || row.textContent || "";
            const asinMatch = rowText.match(/ASIN\\s+([A-Z0-9]+)/);
            const skuMatch = rowText.match(/SKU\\s+([\\w\\-_.]+)/);
            const fnskuMatch = rowText.match(/FNSKU\\s+([\\w\\-_.]+)/);

            const productLink = row.querySelector('a[href*="/dp/"]');
            const product_name = productLink ? productLink.innerText.trim() : "";

            let status = "";
            const statusLabel = row.querySelector('kat-label[emphasis]');
            if (statusLabel) {
                status = statusLabel.getAttribute("emphasis") || "";
            }

            let status_change_date = "";
            const tooltipSpan = row.querySelector('.Status-module__tooltipSpan--9rH1d');
            if (tooltipSpan) {
                const dateEl = tooltipSpan.parentElement?.querySelector('.JanusRichText-module__defaultText--pMlk1');
                if (dateEl) {
                    status_change_date = dateEl.innerText.trim();
                }
            }

            return {
                ASIN: asinMatch ? asinMatch[1].trim() : "",
                SKU: skuMatch ? skuMatch[1].trim() : "",
                Status: status,
                Status_Change_Date: status_change_date,
                FNSKU: fnskuMatch ? fnskuMatch[1].trim() : "",
                Product_name: product_name,
            };
        });
    }""")

    new_count = 0
    for item in rows_data:
        asin = item["ASIN"]
        sku = item["SKU"]
        if asin and sku:
            key = f"{asin}|{sku}"
            if key not in seen_keys:
                seen_keys.add(key)
                all_data.append({"Date": scrape_date, **item})
                new_count += 1

    if new_count > 0:
        print(f"   ➕ Page {page_num}: +{new_count} NEW items (Total: {len(all_data)})")
    return new_count


def scroll_and_scrape_page(page, page_num, scrape_date, seen_keys, all_data):
    """Scrolls down incrementally, scraping visible rows at every step so lazy-loaded rows aren't skipped."""
    print(f"📍 Page {page_num}: Scrolling and scraping...")
    page.evaluate("() => window.scrollTo(0, 0)")
    page.wait_for_timeout(400)

    total_new = 0
    no_progress = 0
    last_scroll_y = -1

    for _ in range(60):
        # Scrape whatever rows are currently rendered in the DOM
        new_count = scrape_current_page(page, page_num, scrape_date, seen_keys, all_data)
        total_new += new_count

        metrics = page.evaluate("""() => {
            window.scrollBy(0, 800);
            const remaining = document.documentElement.scrollHeight - window.scrollY - window.innerHeight;
            return { y: window.scrollY, remaining };
        }""")

        if abs(metrics["y"] - last_scroll_y) < 10 and new_count == 0:
            no_progress += 1
        else:
            no_progress = 0
            last_scroll_y = metrics["y"]

        if no_progress >= 4 or metrics["remaining"] < 50:
            # One final scrape at the very bottom
            total_new += scrape_current_page(page, page_num, scrape_date, seen_keys, all_data)
            print(f"✅ Page {page_num} complete: +{total_new} NEW items (Grand Total: {len(all_data)})")
            return total_new

        page.wait_for_timeout(300)

    print(f"✅ Page {page_num} complete (max steps): +{total_new} NEW items (Grand Total: {len(all_data)})")
    return total_new


def get_total_pages(page):
    """Reads kat-pagination total-items and items-per-page."""
    info = page.evaluate("""() => {
        const el = document.querySelector("kat-pagination");
        if (!el) return null;
        return {
            total: el.getAttribute("total-items"),
            perPage: el.getAttribute("items-per-page")
        };
    }""")
    if info and info["total"] and info["perPage"]:
        total_items = int(info["total"])
        items_per_page = int(info["perPage"])
        total_pages = math.ceil(total_items / items_per_page)
        print(f"📄 Total items: {total_items} | Per page: {items_per_page} | Total pages: {total_pages}")
        return total_pages
    return 1


def navigate_to_page(page, page_number):
    """Enters page_number in kat-input and clicks Go button, matching content.js logic."""
    print(f"\n🔄 Navigating to page {page_number}...")
    old_sig = get_page_content_signature(page)

    found = page.evaluate("""(pageNum) => {
        const pageInput = document.querySelector('kat-input.PageSelector-module__pageInput--O-aZA');
        const goButton = document.querySelector('kat-button.PageSelector-module__goButton--WM6vl');
        if (!pageInput || !goButton) return false;

        pageInput.scrollIntoView({ behavior: "smooth" });
        pageInput.setAttribute("value", String(pageNum));
        const innerInput = pageInput.querySelector("input") || pageInput;
        innerInput.value = String(pageNum);
        innerInput.dispatchEvent(new Event("input", { bubbles: true }));
        innerInput.dispatchEvent(new Event("change", { bubbles: true }));

        if (goButton.hasAttribute("disabled") || goButton.getAttribute("disabled") === "true") {
            goButton.removeAttribute("disabled");
        }
        setTimeout(() => goButton.click(), 300);
        return true;
    }""", page_number)

    if not found:
        print("❌ Page input or Go button not found.")
        return False

    page.wait_for_timeout(2500)
    wait_for_page_ready(page, page_number, max_wait_ms=20000)

    new_sig = get_page_content_signature(page)
    if new_sig != old_sig:
        print(f"✅ Page {page_number} content loaded!")
        return True

    print(f"⚠️ Content signature unchanged on page {page_number}, retrying scroll trigger...")
    page.evaluate("() => { window.scrollTo(0, 0); window.scrollBy(0, 200); }")
    page.wait_for_timeout(2000)
    return True


def save_csv(all_data, output_path):
    headers = ["Date", "ASIN", "SKU", "Status", "Status_Change_Date", "FNSKU", "Product_name"]
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=headers)
        writer.writeheader()
        writer.writerows(all_data)
    print(f"💾 Saved {len(all_data)} rows to {output_path}")


def run_scraper():
    restore_session_file()
    now_pht = datetime.now(PHT_TZ)
    scrape_date = now_pht.strftime("%m/%d/%Y")
    dated_filename = f"suppressed_listings {now_pht.strftime('%m.%d.%Y')}.csv"

    all_data = []
    seen_keys = set()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context_kwargs = {
            "viewport": {"width": 1440, "height": 900},
            "user_agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
            ),
        }
        if os.path.exists(SESSION_FILE):
            context_kwargs["storage_state"] = SESSION_FILE

        context = browser.new_context(**context_kwargs)
        page = context.new_page()

        print(f"🌐 Opening {SELLER_CENTRAL_URL} ...")
        page.goto(SELLER_CENTRAL_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(3000)

        if "ap/signin" in page.url or page.locator("input[type='password']").is_visible():
            if HEADLESS:
                raise RuntimeError(
                    "🛑 Seller Central session expired. Run locally with HEADLESS=0, "
                    "encode seller_central_state.json to base64, and update SELLER_CENTRAL_STATE_B64."
                )
            print("🔐 Please complete Seller Central login + 2FA in the browser window...")
            page.wait_for_selector('div[class*="JanusTable-module__tableContentRow"]', timeout=180000)
            context.storage_state(path=SESSION_FILE)
            print(f"✅ Saved Seller Central session to {SESSION_FILE}!")

        max_pages = get_total_pages(page)
        current_page = 1

        while current_page <= max_pages:
            print(f"\n========== PAGE {current_page}/{max_pages} ==========")
            wait_for_page_ready(page, current_page)
            scroll_and_scrape_page(page, current_page, scrape_date, seen_keys, all_data)

            page.evaluate("() => window.scrollTo(0, 0)")
            page.wait_for_timeout(500)

            if current_page < max_pages:
                if not navigate_to_page(page, current_page + 1):
                    break
                current_page += 1
            else:
                break

        context.storage_state(path=SESSION_FILE)
        browser.close()

    if not all_data:
        print("❌ No suppressed listings found.")
        return

    save_csv(all_data, dated_filename)

    # Upload to Google Drive without deleting or replacing previous files
    if os.environ.get("GOOGLE_TOKEN_PICKLE_B64"):
        drive_service = get_drive_service()
        upload_csv_to_drive(drive_service, dated_filename, dated_filename, GDRIVE_FOLDER_ID)
    else:
        print("ℹ️ GOOGLE_TOKEN_PICKLE_B64 not set; skipped Google Drive upload.")


if __name__ == "__main__":
    run_scraper()
