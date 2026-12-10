import os
import io
import re
import time
import base64
import pickle
import httplib2
from datetime import datetime, timezone, timedelta
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# --- CONFIGURATION ---
YARA_BASE_URL = "https://yara.outdoorequippedservice.com"
TOOL_URL = f"{YARA_BASE_URL}/tools/listing-issues-v2"
DOWNLOADS_URL = f"{YARA_BASE_URL}/downloads?page=1&filter=&category=&status="

DEST_FOLDER_ID = "1RfR0S9UXA1wYlYaL-JElKsDwG9P8CYSm"
IMPORT_NAME = "Listing Issues"
START_DATE = "01/01/2026"  # MM/DD/YYYY

# Philippines Timezone (UTC+8)
PHT = timezone(timedelta(hours=8))

# Controls we must never click: delete/trash, refresh/re-run, and the "view" (eye) icon.
DELETE_HINT = re.compile(
    r"delete|trash|remove|destroy|text-red|danger"
    r"|refresh|rotate|retry|rerun|re-run|reprocess|sync|redo"
    r"|lucide-eye|fa-eye|\beye\b|bi-eye",
    re.IGNORECASE,
)
DOWNLOAD_HINT = re.compile(r"download|export|\.csv|\.xlsx|file-down|arrow-down", re.IGNORECASE)


def get_drive_service():
    print("Authenticating with Google Drive via OAuth...")
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    if not token_b64:
        raise ValueError("❌ GOOGLE_TOKEN_PICKLE_B64 environment variable is missing!")

    creds = pickle.loads(base64.b64decode(token_b64))
    if not creds.valid:
        if creds.expired and creds.refresh_token:
            print("Token expired, refreshing...")
            creds.refresh(Request())

    return build('drive', 'v3', credentials=creds)


def execute_resumable(request, max_attempts=6):
    response = None
    attempt = 0
    while response is None:
        try:
            status, response = request.next_chunk(num_retries=5)
            if status:
                print(f"   Upload progress: {int(status.progress() * 100)}%")
        except (OSError, httplib2.HttpLib2Error) as e:
            attempt += 1
            if attempt > max_attempts:
                raise
            wait = min(2 ** attempt, 30)
            print(f"⚠️ Connection problem ({type(e).__name__}); retry {attempt}/{max_attempts} in {wait}s...")
            time.sleep(wait)
    return response


def upload_to_drive(service, file_path, upload_name):
    """
    Uploads the file using its exact original YARA filename to DEST_FOLDER_ID.
    Never deletes or trashes existing files.
    """
    print(f"📁 Target Drive file name: {upload_name}")

    with open(file_path, "rb") as f:
        file_bytes = f.read()

    # Normalize CSV line endings to Windows CRLF (\r\n) for Excel VBA macro compatibility
    if upload_name.lower().endswith(".csv"):
        file_bytes = file_bytes.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")

    mimetype = "text/csv" if upload_name.lower().endswith(".csv") else "application/octet-stream"
    media = MediaIoBaseUpload(
        io.BytesIO(file_bytes),
        mimetype=mimetype,
        chunksize=8 * 1024 * 1024,
        resumable=True
    )

    print(f"Uploading '{upload_name}' to Google Drive...")
    execute_resumable(service.files().create(
        body={'name': upload_name, 'parents': [DEST_FOLDER_ID]},
        media_body=media,
        fields='id',
        supportsAllDrives=True
    ))
    print(f"✅ Successfully uploaded to Google Drive: {upload_name}")


def find_newest_batch_container(page):
    """
    Finds the newest download row/card matching Listing Issues, regardless of whether
    YARA renders rows as <tr>, [role='row'], or flex/grid <div> cards.
    """
    row_pattern = re.compile(r"listing[- ]issues", re.IGNORECASE)
    status_pattern = re.compile(r"(Completed|Processing|Pending|Queued|Failed|Error)", re.IGNORECASE)

    # 1. Standard table or ARIA rows
    for selector in ["tr", "[role='row']"]:
        loc = page.locator(selector).filter(has_text=row_pattern)
        if loc.count() > 0:
            return loc.first

    # 2. Div-based rows/cards that contain both the batch name and a status badge
    div_rows = page.locator("div").filter(has_text=row_pattern).filter(has_text=status_pattern)
    count = div_rows.count()
    if count > 0:
        # Narrowest matching container (deepest in DOM) is the individual row card
        for i in range(count - 1, -1, -1):
            candidate = div_rows.nth(i)
            text = candidate.inner_text()
            if len(text) < 600:
                return candidate

    return None


def pick_download_button(row):
    """
    Choose the Download control in a completed row WITHOUT assuming its position.
    Never returns anything that looks like a delete/trash/remove control.
    Logs every clickable element so the choice is visible in the workflow log.
    """
    clickable = row.locator("a, button, [role='button']")
    n = clickable.count()
    print(f"🔎 Found {n} clickable elements in the row:")

    safe = []          # non-delete elements
    best = None        # non-delete element that looks like a download

    for i in range(n):
        el = clickable.nth(i)
        try:
            meta = el.evaluate(
                """e => [
                    e.tagName,
                    e.getAttribute('title') || '',
                    e.getAttribute('aria-label') || '',
                    e.getAttribute('href') || '',
                    e.hasAttribute('download') ? 'download' : '',
                    (e.className && e.className.toString()) || '',
                    (e.innerText || '').trim(),
                    e.innerHTML
                ].join(' | ')"""
            )
        except Exception as ex:
            print(f"   [{i}] (could not read element: {ex})")
            continue

        is_delete = bool(DELETE_HINT.search(meta))
        is_download = bool(DOWNLOAD_HINT.search(meta))
        print(f"   [{i}] delete={is_delete} download={is_download} :: {meta[:220]}")

        if is_delete:
            continue
        safe.append(el)
        if is_download and best is None:
            best = el

    if best is not None:
        return best

    # No explicit download marker: only fall back if exactly one safe element remains
    if len(safe) == 1:
        print("⚠️ No explicit download marker found; using the only non-delete control.")
        return safe[0]

    return None


def list_candidates(row):
    """
    Every possible action control in the row: buttons/links AND bare icons (svg),
    since YARA's row icons are not real <button>/<a> elements.
    Each candidate is tagged as delete-looking and/or download-looking using its own
    attributes plus those of its nearest clickable parent.
    """
    loc = row.locator("a, button, [role='button'], svg, [onclick], .cursor-pointer")
    n = loc.count()
    print(f"🔎 Found {n} possible action elements in the row:")
    out = []
    for i in range(n):
        el = loc.nth(i)
        try:
            meta = el.evaluate(
                """e => {
                    const p = e.closest('a,button,[role=button],[onclick],.cursor-pointer') || e.parentElement;
                    const pa = p ? [
                        p.tagName,
                        p.getAttribute('title') || '',
                        p.getAttribute('aria-label') || '',
                        p.getAttribute('href') || '',
                        (p.getAttribute('class') || '')
                    ].join(' ') : '';
                    return [e.tagName, pa, e.outerHTML].join(' | ');
                }"""
            )
        except Exception as ex:
            print(f"   [{i}] (could not read element: {ex})")
            continue
        is_delete = bool(DELETE_HINT.search(meta))
        is_download = bool(DOWNLOAD_HINT.search(meta))
        print(f"   [{i}] delete={is_delete} download={is_download} :: {meta[:250]}")
        out.append({"el": el, "delete": is_delete, "download": is_download})
    return out


def try_download(page, row):
    """
    Click candidate icons (never delete-looking ones) until one triggers a file download.
    Delete confirmations are auto-dismissed by the dialog handler, so an unlabelled
    delete icon can't destroy anything.
    """
    try:
        html = row.evaluate("e => e.outerHTML")
        print(f"🧱 Row HTML (first 3000 chars): {html[:3000]}")
    except Exception as e:
        print(f"⚠️ Could not read row HTML: {e}")

    candidates = list_candidates(row)
    ordered = (
        [c for c in candidates if c["download"] and not c["delete"]]
        + [c for c in candidates if not c["download"] and not c["delete"]]
    )

    for idx, c in enumerate(ordered):
        try:
            print(f"👆 Trying candidate {idx + 1}/{len(ordered)}...")
            with page.expect_download(timeout=10000) as info:
                c["el"].click(force=True)
            print("✅ Download started.")
            return info.value
        except PWTimeout:
            print("   No download from this element, trying next...")
        except Exception as e:
            print(f"   Click failed ({type(e).__name__}: {e}), trying next...")
    return None


def save_debug(page, tag):
    """Save a screenshot + HTML so failures are diagnosable from the workflow artifacts."""
    try:
        page.screenshot(path=f"/tmp/debug_{tag}.png", full_page=True)
        with open(f"/tmp/debug_{tag}.html", "w", encoding="utf-8") as f:
            f.write(page.content())
        print(f"🧪 Saved debug files: /tmp/debug_{tag}.png, /tmp/debug_{tag}.html")
    except Exception as e:
        print(f"⚠️ Could not save debug files: {e}")


def run_yara_listing_issues():
    email = os.environ.get("YARA_EMAIL", "").strip()
    password = os.environ.get("YARA_PASSWORD", "").strip()
    if not email or not password:
        raise ValueError("❌ YARA_EMAIL or YARA_PASSWORD secret is missing!")

    today_pht = datetime.now(PHT)
    end_date_str = today_pht.strftime("%m/%d/%Y")

    print(f"📅 Date Range: {START_DATE} -> {end_date_str} (PHT)")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            accept_downloads=True,
            viewport={"width": 1440, "height": 900}
        )
        page = context.new_page()

        # NEVER auto-accept a delete confirmation.
        def handle_dialog(dialog):
            print(f"⚠️ Dialog appeared: {dialog.message}")
            if re.search(r"delete|remove|trash", dialog.message, re.IGNORECASE):
                print("🛑 Dismissing delete confirmation.")
                dialog.dismiss()
            else:
                dialog.accept()

        page.on("dialog", handle_dialog)

        # 1. Navigate to tool URL
        print(f"🌐 Opening {TOOL_URL}...")
        page.goto(TOOL_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)

        # 2. Handle Login if redirected to login screen
        if page.locator("input[type='password']").count() > 0:
            print(f"🔐 Login screen detected ({page.url}). Signing in...")
            email_input = page.locator("input[type='email'], input[name='email'], input[type='text']").first
            pass_input = page.locator("input[type='password']").first

            email_input.fill(email)
            pass_input.fill(password)

            submit_login = page.locator("button[type='submit'], button:has-text('Sign In'), button:has-text('Login'), button:has-text('Log in')").first
            submit_login.click()

            page.locator("input[type='password']").wait_for(state="detached", timeout=30000)
            page.wait_for_timeout(1500)
            print(f"✅ Signed in! Redirected to: {page.url}")

        # Navigate explicitly to Listing Issues V2 after login
        if "/tools/listing-issues-v2" not in page.url:
            print(f"➡️ Navigating to {TOOL_URL}...")
            page.goto(TOOL_URL, wait_until="domcontentloaded", timeout=60000)

        page.get_by_text("Listing Issues V2").first.wait_for(state="visible", timeout=30000)
        page.wait_for_timeout(1000)
        print(f"✅ Listing Issues V2 form loaded ({page.url}).")

        # 3. Fill Import Name
        print(f"✍️ Filling Import Name: '{IMPORT_NAME}'")
        import_input = page.locator(
            "input[placeholder*='Import' i], "
            "label:has-text('Enter Import Name') + input, "
            "div:has(> label:has-text('Enter Import Name')) input"
        ).first

        if import_input.count() == 0:
            import_input = page.locator("input[type='text']:visible, input:not([type]):visible").first

        import_input.fill(IMPORT_NAME)

        # 4. Set Start Date and End Date
        start_el = page.locator(
            "div:has(> label:has-text('Start Date')) input, "
            "label:has-text('Start Date') + input"
        ).first
        end_el = page.locator(
            "div:has(> label:has-text('End Date')) input, "
            "label:has-text('End Date') + input"
        ).first

        if start_el.count() == 0 or end_el.count() == 0:
            date_inputs = page.locator("input[type='date']:visible, input[type='text']:visible")
            start_el = date_inputs.nth(1)
            end_el = date_inputs.nth(2)

        start_type = start_el.get_attribute("type") or "text"
        if start_type == "date":
            start_el.fill("2026-01-01")
            end_el.fill(today_pht.strftime("%Y-%m-%d"))
        else:
            start_el.click()
            start_el.press("Control+a")
            start_el.type(START_DATE, delay=30)

            end_el.click()
            end_el.press("Control+a")
            end_el.type(end_date_str, delay=30)
            end_el.press("Tab")
        print(f"✅ Set Start Date ({START_DATE}) and End Date ({end_date_str}) [input type: {start_type}].")

        # 5. Check all issue checkboxes
        checkboxes = page.locator("input[type='checkbox']")
        cb_count = checkboxes.count()
        print(f"☑️ Found {cb_count} checkboxes. Checking all listing issues...")
        for i in range(cb_count):
            cb = checkboxes.nth(i)
            if not cb.is_checked():
                cb.check(force=True)

        # 6. Click Submit and wait for YARA to redirect to /downloads
        print("🚀 Submitting Listing Issues V2 job...")
        submit_btn = page.locator("button:has-text('Submit'), button[type='submit']").first
        submit_btn.click()

        try:
            page.wait_for_url("**/downloads**", timeout=15000)
        except Exception:
            pass

        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except Exception:
            pass
        page.wait_for_timeout(3000)
        print(f"📍 Post-submit URL: {page.url}")

        if "/downloads" not in page.url:
            print(f"📥 Navigating to Downloads page: {DOWNLOADS_URL}")
            page.goto(DOWNLOADS_URL, wait_until="networkidle", timeout=60000)
            page.wait_for_timeout(3000)

        # 7. Poll until the newest batch completes
        max_wait_seconds = 900  # Wait up to 15 minutes
        poll_interval = 15
        elapsed = 0
        downloaded_path = None
        original_filename = None

        while elapsed < max_wait_seconds:
            target_row = find_newest_batch_container(page)

            if target_row is not None:
                row_text = " | ".join(line.strip() for line in target_row.inner_text().splitlines() if line.strip())
                if "Completed" in row_text:
                    print(f"✅ Batch status is Completed! (Waited {elapsed}s) -> {row_text}")

                    download = try_download(page, target_row)
                    if download is None:
                        save_debug(page, "no_download")
                        browser.close()
                        raise RuntimeError(
                            "❌ No element in the completed row triggered a download. "
                            "See the logged row HTML / candidates above."
                        )

                    original_filename = download.suggested_filename
                    downloaded_path = f"/tmp/{original_filename}"
                    download.save_as(downloaded_path)
                    print(f"💾 Downloaded file locally: {downloaded_path}")
                    break
                elif "Failed" in row_text or "Error" in row_text:
                    save_debug(page, "batch_failed")
                    browser.close()
                    raise RuntimeError(f"❌ YARA batch failed! Row details: {row_text}")
                else:
                    print(f"⏳ Still processing ({elapsed}s elapsed)... [{row_text}]")
            else:
                if elapsed in (0, 30):
                    body_lines = [l.strip() for l in page.locator("body").inner_text().splitlines() if l.strip()][:15]
                    print(f"🔍 Visible page lines preview: {body_lines}")
                print(f"⏳ Waiting for batch row to appear ({elapsed}s elapsed)...")

            time.sleep(poll_interval)
            elapsed += poll_interval
            page.reload(wait_until="domcontentloaded", timeout=60000)
            try:
                page.wait_for_load_state("networkidle", timeout=10000)
            except Exception:
                pass
            page.wait_for_timeout(2000)

        browser.close()

        if not downloaded_path or not os.path.exists(downloaded_path):
            raise TimeoutError("❌ Timed out waiting for YARA Listing Issues batch to complete.")

        # 8. Upload to Google Drive using the exact filename downloaded from YARA
        drive_service = get_drive_service()
        upload_to_drive(drive_service, downloaded_path, original_filename)


if __name__ == "__main__":
    run_yara_listing_issues()
