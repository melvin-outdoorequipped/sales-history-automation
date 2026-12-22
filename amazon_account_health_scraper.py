import os
import io
import re
import csv
import json
import base64
import pickle
from datetime import datetime
from zoneinfo import ZoneInfo

import openpyxl
from playwright.sync_api import sync_playwright
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# --- CONFIGURATION ---
DRIVE_FOLDER_ID = "1B73OShpBRSRro63O2sDWDeNPj2Oacae5"
SESSION_FILE_NAME = "_amazon_sc_session.json"

SC_BASE_URL = "https://sellercentral.amazon.com"
DASHBOARD_URL = f"{SC_BASE_URL}/performance/dashboard"

# All 10 unique Policy Compliance categories
CATEGORIES = [
    ("Suspected Intellectual Property Violations", f"{SC_BASE_URL}/performance/account/health/product-policies?t=brand-protection"),
    ("Received Intellectual Property Complaints", f"{SC_BASE_URL}/performance/account/health/product-policies?t=intel"),
    ("Product Authenticity Customer Complaints", f"{SC_BASE_URL}/performance/account/health/product-policies?t=auth"),
    ("Product Condition Customer Complaints", f"{SC_BASE_URL}/performance/account/health/product-policies?t=condition"),
    ("Food and Product Safety Issues", f"{SC_BASE_URL}/performance/account/health/product-policies?t=safe"),
    ("Listing Policy Violations", f"{SC_BASE_URL}/performance/account/health/product-policies?t=list"),
    ("Restricted Product Policy Violations", f"{SC_BASE_URL}/performance/account/health/product-policies?t=restricted"),
    ("Customer Product Reviews Policy Violations", f"{SC_BASE_URL}/performance/detail/product-policies?t=abuse&ref=sp_st_dash_pp_abuse"),
    ("Other Policy Violations", f"{SC_BASE_URL}/performance/detail/product-policies?t=pcx&ref=sp_st_dash_pp_pcx"),
    ("Regulatory Compliance", f"{SC_BASE_URL}/performance/detail/product-policies?t=regulatory-compliance&ref=sp_st_dash_regulatory_compliance"),
]

US_TZ = ZoneInfo("America/New_York")
MAX_PAGES_PER_CATEGORY = 100  # Safety guard against infinite pagination loops


def get_drive_service():
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    if not token_b64:
        raise ValueError("❌ GOOGLE_TOKEN_PICKLE_B64 secret is missing!")
    creds = pickle.loads(base64.b64decode(token_b64))
    if not creds.valid and creds.expired and creds.refresh_token:
        creds.refresh(Request())
    return build("drive", "v3", credentials=creds)


def load_drive_json(drive_service, filename):
    query = f"name='{filename}' and '{DRIVE_FOLDER_ID}' in parents and trashed=false"
    res = drive_service.files().list(
        q=query,
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    files = res.get("files", [])
    if not files:
        return None, None
    file_id = files[0]["id"]
    raw = drive_service.files().get_media(fileId=file_id).execute().decode("utf-8")
    try:
        return file_id, json.loads(raw)
    except Exception:
        return file_id, None


def save_drive_file(drive_service, filename, data_bytes, mimetype, replace_existing=True):
    if replace_existing:
        safe_name = filename.replace("'", "\\'")
        existing = drive_service.files().list(
            q=f"name='{safe_name}' and '{DRIVE_FOLDER_ID}' in parents and trashed=false",
            fields="files(id)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])
        for old in existing:
            drive_service.files().update(
                fileId=old["id"],
                body={"trashed": True},
                supportsAllDrives=True,
            ).execute()

    media = MediaIoBaseUpload(io.BytesIO(data_bytes), mimetype=mimetype, resumable=True)
    created = drive_service.files().create(
        body={"name": filename, "parents": [DRIVE_FOLDER_ID]},
        media_body=media,
        fields="id",
        supportsAllDrives=True,
    ).execute()
    print(f"✅ Uploaded to Google Drive: {filename}")
    return created.get("id")


def clean_sc_text(val):
    """Removes Amazon icon glyphs (private-use Unicode) and collapses extra whitespace."""
    if not val:
        return ""
    cleaned = re.sub(r"[\ue000-\uf8ff]", "", val)
    return re.sub(r"\s+", " ", cleaned).strip()


def verify_amazon_session(page):
    """Confirms saved Amazon cookies are active. Stops cleanly if login/2FA is required."""
    print("🍪 Checking Amazon Seller Central session...")
    page.goto(DASHBOARD_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(4000)

    url_l = page.url.lower()
    if any(k in url_l for k in ("/ap/signin", "/ap/mfa", "/ap/cvf", "signin")):
        raise RuntimeError(
            "🛑 Amazon Seller Central session expired or hit Sign-In/2FA! "
            "Re-export your cookies into '_amazon_sc_session.json' in the Drive folder."
        )
    print(f"✅ Seller Central session active ({page.url})")


def scrape_dashboard_summary(page, scraped_at):
    """Extracts Account Health Rating and issue counts from /performance/dashboard."""
    summary_rows = []
    body_text = page.locator("body").inner_text()

    ahr_match = re.search(r"Account Health Rating\s*[\s\S]{0,120}?(\b\d{1,4}\b)", body_text, re.IGNORECASE)
    ahr_score = ahr_match.group(1) if ahr_match else "N/A"
    summary_rows.append(["Account Health Rating", ahr_score, scraped_at])

    for cat_name, _ in CATEGORIES:
        m = re.search(rf"{re.escape(cat_name)}\s+([\d,]+)", body_text, re.IGNORECASE)
        count_val = m.group(1).replace(",", "") if m else "0"
        summary_rows.append([cat_name, count_val, scraped_at])

    print(f"📊 Dashboard Account Health Rating: {ahr_score}")
    return summary_rows


def try_set_max_page_size(page):
    """Switches the page-size dropdown (standard <select> or <kat-dropdown>) to the largest option."""
    try:
        selects = page.locator("select")
        for i in range(selects.count()):
            sel = selects.nth(i)
            txt = sel.inner_text().lower()
            if "per page" in txt or "25" in txt or "50" in txt or "100" in txt:
                options = sel.locator("option").all_inner_texts()
                numeric = []
                for opt in options:
                    m = re.search(r"(\d+)", opt)
                    if m:
                        numeric.append((int(m.group(1)), opt.strip()))
                if numeric:
                    numeric.sort(reverse=True)
                    best_label = numeric[0][1]
                    sel.select_option(label=best_label)
                    page.wait_for_timeout(3000)
                    print(f"   ↕️ Set page size to: {best_label}")
                    return
    except Exception:
        pass

    try:
        dd = page.locator("text=/\\b(10|25)\\s+per\\s+page\\b/i").first
        if dd.count() > 0 and dd.is_visible(timeout=2000):
            dd.click()
            page.wait_for_timeout(1000)
            for size in ("100 per page", "50 per page", "25 per page"):
                opt = page.locator(f"text=/{size}/i").last
                if opt.count() > 0 and opt.is_visible(timeout=1000):
                    opt.click()
                    page.wait_for_timeout(3000)
                    print(f"   ↕️ Set page size to: {size}")
                    return
    except Exception:
        pass


def get_table_header_map(page):
    """
    Maps column names to their 0-based index dynamically so columns never shift
    if Amazon renders slightly different layouts across categories.
    """
    header_map = {}
    headers = page.locator("table thead th, [role='columnheader']")
    for i in range(headers.count()):
        txt = clean_sc_text(headers.nth(i).inner_text()).lower()
        if "reason" in txt:
            header_map["reason"] = i
        elif "date" in txt:
            header_map["date"] = i
        elif "impacted" in txt or "what was" in txt:
            header_map["impacted"] = i
        elif "at risk" in txt or "sales" in txt:
            header_map["at_risk"] = i
        elif "action taken" in txt:
            header_map["action_taken"] = i
        elif "impact" in txt or "rating" in txt:
            header_map["ahr_impact"] = i
        elif "next step" in txt:
            header_map["next_steps"] = i

    if len(header_map) < 4:
        return {
            "reason": 0,
            "date": 1,
            "impacted": 2,
            "at_risk": 3,
            "action_taken": 4,
            "ahr_impact": 5,
            "next_steps": 6,
        }
    return header_map


def get_first_row_signature(page):
    """Returns a quick fingerprint of the first visible data row to verify page turns."""
    row_loc = page.locator("table tbody tr")
    if row_loc.count() == 0:
        row_loc = page.locator("[role='row']")
    if row_loc.count() == 0:
        return ""
    return clean_sc_text(row_loc.first.inner_text())[:180]


def extract_table_rows_on_current_page(page, category_name, scraped_at, header_map):
    """Extracts clean, header-mapped rows from Amazon's Policy Compliance table."""
    rows_out = []

    row_loc = page.locator("table tbody tr")
    if row_loc.count() == 0:
        row_loc = page.locator("[role='row']")

    count = row_loc.count()
    for i in range(count):
        tr = row_loc.nth(i)
        try:
            cells = tr.locator("td, [role='cell']")
            cell_count = cells.count()
            if cell_count < 4:
                continue

            raw_texts = [cells.nth(j).inner_text().strip() for j in range(cell_count)]
            joined = clean_sc_text(" ".join(raw_texts))
            if not joined or "Zero policy violation warnings" in joined:
                continue

            def cell(key):
                idx = header_map.get(key)
                if idx is None or idx >= len(raw_texts):
                    return ""
                return raw_texts[idx]

            # 1. Reason (drop 'View details' / 'Review details')
            reason_lines = [
                clean_sc_text(ln) for ln in cell("reason").splitlines()
                if clean_sc_text(ln) and not re.match(r"^(view|review)\s+details", clean_sc_text(ln), re.IGNORECASE)
            ]
            reason = reason_lines[0] if reason_lines else ""

            # 2. Date
            date_val = clean_sc_text(cell("date"))

            # 3. Title, ASIN, SKU from 'What was impacted?'
            impacted_raw = cell("impacted")
            asin_m = re.search(r"\bASIN\s*[:#]?\s*([A-Z0-9]{10})\b", impacted_raw, re.IGNORECASE)
            sku_m = re.search(r"\bSKU\s*[:#]?\s*([^\s\n]+)", impacted_raw, re.IGNORECASE)
            asin = asin_m.group(1).upper() if asin_m else ""
            sku = sku_m.group(1).strip() if sku_m else ""

            title_lines = [
                clean_sc_text(ln) for ln in impacted_raw.splitlines()
                if clean_sc_text(ln) and not re.match(r"^(ASIN|SKU)\b", clean_sc_text(ln), re.IGNORECASE)
            ]
            title = " ".join(title_lines)

            # 4. At Risk Sales, Action Taken, AHR Impact
            at_risk = clean_sc_text(cell("at_risk"))
            action_taken = clean_sc_text(cell("action_taken"))
            ahr_impact = clean_sc_text(cell("ahr_impact"))

            # 5. Next Steps Status (drop 'View listing' / 'Submit' button labels)
            next_lines = [
                clean_sc_text(ln) for ln in cell("next_steps").splitlines()
                if clean_sc_text(ln)
                and not re.match(r"^(view\s+listing|submit(\s+appeal)?)$", clean_sc_text(ln), re.IGNORECASE)
            ]
            next_steps = " ".join(next_lines)

            rows_out.append([
                category_name,
                reason,
                date_val,
                title,
                asin,
                sku,
                at_risk,
                action_taken,
                ahr_impact,
                next_steps,
                scraped_at,
            ])
        except Exception:
            continue

    return rows_out


def click_next_page_and_wait(page, current_page_num, prev_first_sig):
    """
    Clicks Next (or explicit page number) and waits until the first row actually changes,
    preventing duplicate scrapes or premature stops on slow network loads.
    """
    clicked = False
    selectors = [
        "button[aria-label*='Next' i]",
        "a[aria-label*='Next' i]",
        "kat-pagination [part='next']",
        "li.kat-pagination-next button",
        "button.pagination-next",
        "[data-testid*='next' i]",
    ]
    for sel in selectors:
        btn = page.locator(sel).last
        try:
            if btn.count() > 0 and btn.is_visible(timeout=1500):
                disabled = btn.get_attribute("disabled")
                aria_dis = (btn.get_attribute("aria-disabled") or "").lower()
                cls = (btn.get_attribute("class") or "").lower()
                if disabled is not None or aria_dis == "true" or "disabled" in cls:
                    return False
                btn.click()
                clicked = True
                break
        except Exception:
            continue

    if not clicked:
        next_num = str(current_page_num + 1)
        try:
            num_btn = page.locator(
                f"kat-pagination a:text-is('{next_num}'), "
                f"kat-pagination button:text-is('{next_num}'), "
                f"nav button:text-is('{next_num}'), "
                f"ul[class*='pagination' i] a:text-is('{next_num}'), "
                f"ul[class*='pagination' i] button:text-is('{next_num}'), "
                f"div[class*='pagination' i] span:text-is('{next_num}'), "
                f"div[class*='pagination' i] button:text-is('{next_num}')"
            ).last
            if num_btn.count() > 0 and num_btn.is_visible(timeout=1500):
                num_btn.click()
                clicked = True
        except Exception:
            pass

    if not clicked:
        return False

    for _ in range(15):
        page.wait_for_timeout(1000)
        new_sig = get_first_row_signature(page)
        if new_sig and new_sig != prev_first_sig:
            return True

    return False


def scrape_category(page, category_name, url, scraped_at, expected_count=None):
    print(f"\n🔎 Scraping: {category_name}")
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(4000)

    if any(k in page.url.lower() for k in ("/ap/signin", "/ap/mfa")):
        raise RuntimeError("🛑 Redirected to Amazon Sign-In mid-run. Stopping safely.")

    body_text = page.locator("body").inner_text()
    if "Zero policy violation warnings" in body_text:
        print("   ℹ️ 0 policy violation warnings.")
        return [], 0

    try_set_max_page_size(page)
    header_map = get_table_header_map(page)

    all_rows = []
    seen_signatures = set()

    for page_num in range(1, MAX_PAGES_PER_CATEGORY + 1):
        first_sig = get_first_row_signature(page)
        page_rows = extract_table_rows_on_current_page(page, category_name, scraped_at, header_map)
        new_count = 0
        for r in page_rows:
            sig = (r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7])
            if sig not in seen_signatures:
                seen_signatures.add(sig)
                all_rows.append(r)
                new_count += 1

        print(f"   📄 Page {page_num}: {new_count} new rows (running total: {len(all_rows)})")

        if new_count == 0 and page_num > 1:
            break

        if not click_next_page_and_wait(page, page_num, first_sig):
            break

    if expected_count is not None:
        status = "✅ EXACT MATCH" if len(all_rows) == expected_count else f"⚠️ DIFF ({len(all_rows)} vs {expected_count})"
        print(f"   🎯 Audit: {status}")

    return all_rows, len(all_rows)


def build_excel_bytes(summary_rows, issue_rows, recon_rows):
    wb = openpyxl.Workbook()

    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Metric / Category", "Count / Value", "Scraped At (US Eastern)"])
    for r in summary_rows:
        ws_sum.append(r)

    ws_rec = wb.create_sheet("Reconciliation")
    ws_rec.append(["Category", "Dashboard Count", "Scraped Rows", "Status"])
    for r in recon_rows:
        ws_rec.append(r)

    ws_all = wb.create_sheet("All Issues")
    headers = [
        "Category",
        "Reason",
        "Date",
        "Title",
        "ASIN",
        "SKU",
        "At Risk Sales",
        "Action Taken",
        "Account Health Rating Impact",
        "Next Steps Status",
        "Scraped At (US Eastern)",
    ]
    ws_all.append(headers)
    for r in issue_rows:
        ws_all.append(r)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_csv_bytes(issue_rows):
    headers = [
        "Category",
        "Reason",
        "Date",
        "Title",
        "ASIN",
        "SKU",
        "At Risk Sales",
        "Action Taken",
        "Account Health Rating Impact",
        "Next Steps Status",
        "Scraped At (US Eastern)",
    ]
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow(headers)
    writer.writerows(issue_rows)
    return buf.getvalue().encode("utf-8")


def main():
    now_us = datetime.now(US_TZ)
    scraped_at = now_us.strftime("%Y-%m-%d %H:%M:%S")
    stamp = now_us.strftime("%Y-%m-%d_%H%M")

    drive_service = get_drive_service()
    session_file_id, saved_state = load_drive_json(drive_service, SESSION_FILE_NAME)
    if not saved_state:
        raise RuntimeError(
            f"❌ '{SESSION_FILE_NAME}' not found in Drive folder {DRIVE_FOLDER_ID}. "
            "Save your logged-in Amazon Seller Central storage_state JSON there first."
        )

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            storage_state=saved_state,
            viewport={"width": 1440, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
            ),
        )
        page = context.new_page()

        verify_amazon_session(page)
        summary_rows = scrape_dashboard_summary(page, scraped_at)

        expected_map = {}
        for row in summary_rows[1:]:
            try:
                expected_map[row[0]] = int(str(row[1]).replace(",", ""))
            except ValueError:
                expected_map[row[0]] = None

        all_issue_rows = []
        recon_rows = []
        for cat_name, url in CATEGORIES:
            exp = expected_map.get(cat_name)
            cat_rows, actual = scrape_category(page, cat_name, url, scraped_at, expected_count=exp)
            all_issue_rows.extend(cat_rows)
            status = "EXACT MATCH" if exp == actual else "REVIEW"
            recon_rows.append([cat_name, exp, actual, status])

        try:
            updated_state = context.storage_state()
            save_drive_file(
                drive_service,
                SESSION_FILE_NAME,
                json.dumps(updated_state, indent=2).encode("utf-8"),
                "application/json",
                replace_existing=True,
            )
        except Exception as e:
            print(f"⚠️ Could not refresh session file: {e}")

        browser.close()

    print(f"\n✅ Total rows scraped across all categories: {len(all_issue_rows):,}")

    xlsx_bytes = build_excel_bytes(summary_rows, all_issue_rows, recon_rows)
    csv_bytes = build_csv_bytes(all_issue_rows)

    save_drive_file(
        drive_service,
        f"Account_Health_{stamp}.xlsx",
        xlsx_bytes,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        replace_existing=False,
    )
    save_drive_file(
        drive_service,
        "Latest_Account_Health.csv",
        csv_bytes,
        "text/csv",
        replace_existing=True,
    )


if __name__ == "__main__":
    main()
