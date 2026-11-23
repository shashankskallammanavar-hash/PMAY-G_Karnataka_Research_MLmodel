import asyncio
import csv
import logging
import re
import shutil
import time
from collections import deque
from datetime import datetime
from pathlib import Path
from io import StringIO
import pandas as pd
from playwright.async_api import (
    async_playwright,
    TimeoutError as PlaywrightTimeoutError,
    Error as PlaywrightError,
)


# ============================================================
# 1. CONFIGURATION
# ============================================================

REPORTS_PAGE_URL = "https://report.pmayg.dord.gov.in/netiay/newreport.aspx"

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
OUTPUT_DIR = BASE_DIR / "A1_Houses_Completed"

LOG_DIR = OUTPUT_DIR / "logs"
SCREENSHOT_DIR = OUTPUT_DIR / "screenshots"
REJECT_DIR = OUTPUT_DIR / "rejected"
NO_DATA_DIR = OUTPUT_DIR / "no_data"
MANIFEST_FILE = LOG_DIR / "download_manifest.csv"

STATE_NAME = "KARNATAKA"
DISTRICT_NAME = "BAGALKOTE"

# TEST MODE: run one year until one workbook is confirmed.
# Full range:
# YEARS = ["2016-2017", "2017-2018", "2018-2019", "2019-2020",
#          "2020-2021", "2021-2022", "2022-2023", "2023-2024",
#          "2024-2025", "2025-2026", "2026-2027"]
YEARS = ["2018-2019"]

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
EXPORT_TIMEOUT = 300000       # 5 minutes; the portal takes over 60s to generate the export        # how long to wait for the Excel file after clicking
HEADLESS = False

# False: if the workbook text does not contain the taluk name, log a warning
# and keep the file. True: reject such files.
# Leave False until you have opened a real workbook and confirmed the taluk
# name appears in it.
STRICT_TALUK_CHECK = False

FILTER_ORDER_FALLBACK = {
    "year": 0,
    "scheme": 1,
    "state": 2,
    "district": 3,
    "taluk": 4,
}

NO_DATA_PHRASES = [
    "no records found",
    "no record found",
    "no data available",
    "no records available",
    "no data found",
]

SERVER_ERROR_PHRASES = [
    "server error in '/netiay'",
    "object reference not set to an instance",
    "runtime error",
    "system.nullreferenceexception",
]

EXCEL_SELECTOR = (
    "a:visible:has-text('Excel Download'), "
    "button:visible:has-text('Excel Download'), "
    "input:visible[value*='Excel Download' i]"
)

OLE_MAGIC = b"\xD0\xCF\x11\xE0"   # legacy .xls
ZIP_MAGIC = b"PK\x03\x04"         # .xlsx

PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)
NAV_ERROR_HINTS = ("context was destroyed", "navigation")

# Filled by browser-context listeners. They catch exports that open new tabs
# or arrive as server responses rather than page-level downloads.
RECENT_RESPONSES = deque(maxlen=40)
FILE_RESPONSES = []
DOWNLOADS = []
EXPORT_BODIES = []   # every POST response from the portal, with its body

# ============================================================
# 2. DIRECTORIES AND LOGGING
# ============================================================

for directory in (OUTPUT_DIR, LOG_DIR, SCREENSHOT_DIR, REJECT_DIR, NO_DATA_DIR):
    directory.mkdir(parents=True, exist_ok=True)

logger = logging.getLogger("PMAYG")
logger.setLevel(logging.INFO)
logger.handlers.clear()

formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")

file_handler = logging.FileHandler(LOG_DIR / "automation.log", encoding="utf-8")
file_handler.setFormatter(formatter)

stream_handler = logging.StreamHandler()
stream_handler.setFormatter(formatter)

logger.addHandler(file_handler)
logger.addHandler(stream_handler)


def log(message):
    logger.info(message)


def normalize(value):
    return re.sub(r"\s+", " ", str(value).strip().lower())


def safe_filename(value):
    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(value)).strip("_")


def safe_name(text):
    """Windows-safe name that keeps readable characters such as spaces."""
    return re.sub(r'[<>:"/\\|?*]', "_", str(text)).strip().rstrip(".")


async def stable(page, action, attempts=4):
    """Retry only when a page navigation destroyed the execution context."""
    for attempt in range(1, attempts + 1):
        try:
            return await action()
        except PlaywrightError as exc:
            message = str(exc).lower()
            if attempt == attempts or not any(h in message for h in NAV_ERROR_HINTS):
                raise
            log(f"PAGE WAS NAVIGATING; RETRYING ({attempt}/{attempts})")
            await settle(page, 3)


async def select_filter(page, name, requested, exact=True):
    locator = await find_filter(page, name)
    return await choose_option(locator, requested, exact=exact)


# ============================================================
# 3. MANIFEST (RESUME)
# ============================================================

MANIFEST_FIELDS = [
    "financial_year",
    "district",
    "taluk",
    "status",
    "file_path",
    "attempts",
    "message",
    "updated_at",
]


def read_manifest():
    if not MANIFEST_FILE.exists():
        return []
    with open(MANIFEST_FILE, "r", newline="", encoding="utf-8-sig") as file:
        return list(csv.DictReader(file))


def update_manifest(year, taluk, status, file_path="", attempts=0, message=""):
    rows = read_manifest()
    updated = False

    for row in rows:
        if row.get("financial_year") == year and normalize(row.get("taluk", "")) == normalize(taluk):
            row.update({
                "district": DISTRICT_NAME,
                "status": status,
                "file_path": str(file_path),
                "attempts": str(attempts),
                "message": str(message)[:500],
                "updated_at": datetime.now().isoformat(timespec="seconds"),
            })
            updated = True
            break

    if not updated:
        rows.append({
            "financial_year": year,
            "district": DISTRICT_NAME,
            "taluk": taluk,
            "status": status,
            "file_path": str(file_path),
            "attempts": str(attempts),
            "message": str(message)[:500],
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        })

    with open(MANIFEST_FILE, "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=MANIFEST_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def get_manifest_record(year, taluk):
    for row in read_manifest():
        if row.get("financial_year") == year and normalize(row.get("taluk", "")) == normalize(taluk):
            return row
    return None


# ============================================================
# 4. EXCEL VALIDATION
# ============================================================

def verify_excel(filepath, taluk=None):
    """Check that the file is a real workbook and, optionally, mentions the taluk."""
    filepath = Path(filepath)

    if not filepath.exists() or filepath.stat().st_size < 100:
        return False, "File missing or too small", 0

    with open(filepath, "rb") as file:
        head = file.read(8)

    if not (head.startswith(OLE_MAGIC) or head.startswith(ZIP_MAGIC)):
        return False, f"Not an Excel file (starts with {head!r})", 0

    try:
        raw = pd.read_excel(filepath, header=None, sheet_name=0)
    except Exception as exc:
        return False, f"Excel read failed: {exc}", 0

    notes = []

    if taluk:
        target = normalize(taluk)
        cells = [normalize(v) for v in raw.values.ravel() if pd.notna(v)]
        if not any(target in cell for cell in cells):
            if STRICT_TALUK_CHECK:
                return False, f"Taluk '{taluk}' not found in workbook", 0
            notes.append(f"taluk '{taluk}' not found in workbook text")

    data_rows = int(raw.dropna(how="all").shape[0])

    if data_rows == 0:
        return True, "Workbook is empty", 0

    message = "Workbook verified"
    if notes:
        message += "; " + "; ".join(notes)
    return True, message, data_rows


def already_downloaded(year, taluk):
    record = get_manifest_record(year, taluk)

    if not record or record.get("status") != "DOWNLOADED":
        return False

    filepath = Path(record.get("file_path", ""))
    if not filepath.exists():
        return False

    valid, message, rows = verify_excel(filepath, taluk)
    if valid and rows > 0:
        log(f"RESUME SKIP: {year} | {taluk} | {message}")
        return True

    log(f"PREVIOUS FILE FAILED REVALIDATION: {year} | {taluk} | {message}")
    return False


# ============================================================
# 5. PAGE SETTLING, ERRORS, SCREENSHOTS
# ============================================================

async def settle(page, seconds=2):
    """Wait for navigation and any ASP.NET UpdatePanel (async) postback."""
    try:
        await page.wait_for_load_state("domcontentloaded", timeout=15000)
    except PlaywrightTimeoutError:
        pass

    try:
        await page.wait_for_function(
            """() => {
                if (!window.Sys || !Sys.WebForms || !Sys.WebForms.PageRequestManager) {
                    return true;
                }
                return !Sys.WebForms.PageRequestManager.getInstance().get_isInAsyncPostBack();
            }""",
            timeout=20000,
        )
    except PlaywrightTimeoutError:
        log("WARNING: ASP.NET async postback wait timed out")

    try:
        await page.wait_for_load_state("networkidle", timeout=10000)
    except PlaywrightTimeoutError:
        pass

    await page.wait_for_timeout(int(seconds * 1000))


async def detect_page_error(page):
    try:
        body = (await page.locator("body").inner_text()).lower()
    except PlaywrightError:
        return "Unable to read page content"

    for phrase in SERVER_ERROR_PHRASES:
        if phrase in body:
            return f"SERVER ERROR: {phrase}"
    return None


async def detect_no_data(page):
    try:
        body = (await page.locator("body").inner_text()).lower()
    except PlaywrightError:
        return False
    return any(phrase in body for phrase in NO_DATA_PHRASES)


async def save_screenshot(page, name):
    path = SCREENSHOT_DIR / f"{safe_filename(name)}_{int(time.time())}.png"
    try:
        await page.screenshot(path=str(path), full_page=True)
        log(f"SCREENSHOT SAVED: {path}")
    except Exception as exc:
        log(f"SCREENSHOT FAILED: {exc}")


# ============================================================
# 6. BROWSER CAPTURE (downloads and file responses, all tabs)
# ============================================================

def is_file_response(response):
    headers = response.headers
    disposition = headers.get("content-disposition", "").lower()
    content_type = headers.get("content-type", "").lower()

    if "attachment" in disposition:
        return True

    return any(hint in content_type for hint in ("spreadsheet", "ms-excel", "excel", "octet-stream"))


async def _store_body(response):
    """Read the response body right away, before the page can navigate away."""
    try:
        body = await response.body()
        error = ""
    except Exception as exc:
        body = None
        error = str(exc)[:200]

    try:
        post_data = response.request.post_data or ""
    except Exception:
        post_data = ""

    EXPORT_BODIES.append({
        "url": response.url,
        "status": response.status,
        "content_type": response.headers.get("content-type", "-"),
        "disposition": response.headers.get("content-disposition", "-"),
        "post_data": post_data,
        "body": body,
        "error": error,
    })


def attach_capture(context):
    def on_download(download):
        DOWNLOADS.append(download)

    def on_response(response):
        try:
            request = response.request

            # Keep every portal POST, including the Excel postback.
            if request.method == "POST" and "/netiay/" in response.url:
                asyncio.ensure_future(_store_body(response))

            if request.resource_type in ("image", "stylesheet", "font", "media"):
                return

            headers = response.headers
            RECENT_RESPONSES.append(
                f"{request.method} {response.status} | {request.resource_type} | "
                f"{headers.get('content-type', '-')} | "
                f"{headers.get('content-disposition', '-')} | {response.url}"
            )

            if is_file_response(response):
                FILE_RESPONSES.append(response)
        except Exception:
            pass

    def on_page(new_page):
        new_page.on("download", on_download)

    context.on("response", on_response)
    context.on("page", on_page)

    for existing in context.pages:
        existing.on("download", on_download)


# ============================================================
# 7. FIND AND SELECT FILTER DROPDOWNS
# ============================================================

async def inspect_selects(page):
    return await page.locator("select").evaluate_all(
        """selects => selects.map((select, index) => ({
            index,
            id: select.id || "",
            name: select.name || "",
            aria: select.getAttribute("aria-label") || "",
            labels: Array.from(select.labels || [])
                .map(label => label.innerText)
                .join(" "),
            options: Array.from(select.options).map(option => ({
                value: option.value,
                text: option.textContent.trim()
            }))
        }))"""
    )


async def find_filter(page, filter_name):
    metadata = await inspect_selects(page)

    keywords = {
        "year": ["financial year", "select year", "finyear", "year"],
        "scheme": ["select scheme", "scheme"],
        "state": ["select state", "state"],
        "district": ["select district", "district"],
        "taluk": ["select taluk", "taluk", "ddlblock", "block"],
    }

    for item in metadata:
        description = " ".join([item["id"], item["name"], item["aria"], item["labels"]]).lower()

        if any(keyword in description for keyword in keywords[filter_name]):
            log(f"FILTER FOUND: {filter_name} | {item['id']} | index {item['index']}")
            return page.locator("select").nth(item["index"])

    fallback_index = FILTER_ORDER_FALLBACK[filter_name]
    if len(metadata) > fallback_index:
        log(f"FALLBACK FILTER: {filter_name} | index {fallback_index}")
        return page.locator("select").nth(fallback_index)

    raise RuntimeError(f"Could not find {filter_name} dropdown")


async def choose_option(locator, requested, exact=True):
    """Select an option, wait for the postback, then confirm the value stuck."""
    select_id = await locator.get_attribute("id")
    select_name = await locator.get_attribute("name")
    select_index = await locator.evaluate(
        "el => Array.from(document.querySelectorAll('select')).indexOf(el)"
    )

    options = await locator.locator("option").evaluate_all(
        """options => options.map(option => ({
            value: option.value,
            text: option.textContent.trim()
        }))"""
    )

    requested_normalized = normalize(requested)
    selected = None

    for option in options:
        text = normalize(option["text"])
        if not option["value"] or text in ("--select--", "<--select-->", "select"):
            continue
        matches = text == requested_normalized if exact else requested_normalized in text
        if matches:
            selected = option
            break

    if selected is None:
        available = [option["text"] for option in options]
        raise RuntimeError(f"Option '{requested}' not found. Available: {available[:40]}")

    await locator.select_option(value=selected["value"])
    await settle(locator.page, 2)

    if select_id:
        refreshed = locator.page.locator(f"select[id='{select_id}']")
    elif select_name:
        refreshed = locator.page.locator(f"select[name='{select_name}']")
    else:
        refreshed = locator.page.locator("select").nth(select_index)

    await refreshed.wait_for(state="attached", timeout=15000)
    current_value = await refreshed.input_value()
    if current_value != selected["value"]:
        raise RuntimeError(
            f"Selection did not persist for '{requested}': "
            f"expected {selected['value']}, got {current_value}"
        )

    log(f"SELECTED: {selected['text']} (value={selected['value']})")
    return selected


async def get_taluk_list(page):
    locator = await find_filter(page, "taluk")

    options = await locator.locator("option").evaluate_all(
        """options => options.map(option => ({
            value: option.value,
            text: option.textContent.trim()
        }))"""
    )

    taluks = []
    for option in options:
        text = option["text"].strip()
        value = option["value"].strip()

        if not value or normalize(text) in ("--select--", "<--select-->", "select"):
            continue

        taluks.append({"value": value, "name": text})

    if not taluks:
        raise RuntimeError("No taluk/block options found after district selection")

    return taluks


# ============================================================
# 8. OPEN REPORT AND PREPARE FILTERS
# ============================================================

async def open_a1_report(page):
    log("OPENING PMAY-G REPORTS PAGE")

    await page.goto(REPORTS_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await settle(page, 3)

    error = await detect_page_error(page)
    if error:
        raise RuntimeError(error)

    report_link = page.locator(
        "a:visible:has-text('Houses completed in a financial year')"
    ).first
    await report_link.wait_for(state="visible", timeout=20000)

    log("A.1 REPORT LINK FOUND")
    await report_link.click(timeout=20000)
    await settle(page, 4)

    error = await detect_page_error(page)
    if error:
        raise RuntimeError(error)

    log(f"A.1 REPORT PAGE OPENED: {page.url}")


async def prepare_year(page, year):
    await open_a1_report(page)

    await stable(page, lambda: select_filter(page, "year", year))
    await stable(page, lambda: select_filter(page, "scheme", "PRADHAN MANTRI AWAAS", exact=False))
    await stable(page, lambda: select_filter(page, "state", STATE_NAME))
    await stable(page, lambda: select_filter(page, "district", DISTRICT_NAME))

    taluks = await stable(page, lambda: get_taluk_list(page))

    log(f"FINANCIAL YEAR: {year} | STATE: {STATE_NAME} | DISTRICT: {DISTRICT_NAME}")
    log(f"TOTAL TALUKS FOUND: {len(taluks)}")
    for taluk in taluks:
        log(f"TALUK FOUND: {taluk['name']}")

    return taluks


# ============================================================
# 9. SUBMIT REPORT
# ============================================================

async def submit_report(page):
    candidates = page.locator(
        "button:visible, input[type='submit']:visible, input[type='button']:visible"
    )

    for index in range(await candidates.count()):
        element = candidates.nth(index)

        tag_name = await element.evaluate("el => el.tagName")
        if tag_name == "INPUT":
            text = await element.get_attribute("value") or ""
        else:
            text = await element.inner_text()

        if "submit" in normalize(text):
            log("SUBMIT BUTTON FOUND")
            await element.click(timeout=20000)
            await settle(page, 4)

            error = await detect_page_error(page)
            if error:
                raise RuntimeError(error)
            return

    raise RuntimeError("Submit button not found")
# ============================================================
# 10. EXCEL EXPORT
# ============================================================

async def find_excel_button(page):
    button = page.locator(EXCEL_SELECTOR).first
    if await button.count() == 0:
        raise RuntimeError("Visible Excel Download control was not found")
    await button.wait_for(state="visible", timeout=15000)
    return button


async def read_export(source, kind):
    """Return the file's bytes from either a download or a response."""
    if kind == "download":
        failure = await source.failure()
        if failure:
            raise RuntimeError(f"Browser download failed: {failure}")
        path = await source.path()
        if path is None:
            raise RuntimeError("Download finished without a file path")
        return Path(path).read_bytes()

    return await source.body()


async def dump_export_diagnostics(page, year, taluk):
    try:
        html = await page.locator(EXCEL_SELECTOR).first.evaluate("el => el.outerHTML")
    except Exception as exc:
        html = f"not available ({exc})"

    log(f"EXPORT DIAGNOSTIC | button: {html[:800]}")
    log("EXPORT DIAGNOSTIC | open tabs: " + " , ".join(p.url for p in page.context.pages))

    for line in list(RECENT_RESPONSES)[-15:]:
        log(f"EXPORT DIAGNOSTIC | response: {line}")

    await save_screenshot(page, f"{year}_{taluk}_export_diagnostic")





def classify_export(data):
    """Decide the extension from the bytes, not the headers."""
    if data.startswith(OLE_MAGIC):
        return ".xls"
    if data.startswith(ZIP_MAGIC):
        return ".xlsx"
    return None


def visible_text(data, limit=400):
    """Turn an HTML response into readable text so the portal's message appears in the log."""
    html = data.decode("utf-8", errors="ignore")
    html = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    text = re.sub(r"<[^>]+>", " ", html)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:limit]


def classify_export(data):
    """Decide the extension from the bytes, not the headers."""
    if data.startswith(OLE_MAGIC):
        return ".xls"
    if data.startswith(ZIP_MAGIC):
        return ".xlsx"
    return None


def visible_text(data, limit=400):
    """Turn an HTML response into readable text so the portal's message appears in the log."""
    html = data.decode("utf-8", errors="ignore")
    html = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    text = re.sub(r"<[^>]+>", " ", html)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:limit]


async def page_text(page, limit=400):
    """Visible text of the page, for logging what the portal displayed."""
    try:
        text = await page.locator("body").inner_text()
    except PlaywrightError as exc:
        return f"(page unreadable: {exc})"
    return re.sub(r"\s+", " ", text).strip()[:limit]


async def scrape_a1_table(page, year, taluk):
    """Read the A.1 table the portal already rendered for this taluk."""
    year_dir = OUTPUT_DIR / safe_name(year)
    year_dir.mkdir(parents=True, exist_ok=True)

    # Confirm the page is showing the taluk we asked for.
    selected = await page.locator(
        "select[id='ctl00_ContentPlaceHolder1_ddlBlock'] option:checked"
    ).inner_text()
    if normalize(selected) != normalize(taluk):
        raise RuntimeError(f"Page shows taluk '{selected}', expected '{taluk}'")

    tables = pd.read_html(StringIO(await page.content()))
    candidates = [
        t for t in tables
        if any("panchayat" in str(c).lower() for c in t.columns)
    ]
    if not candidates:
        raise RuntimeError("A.1 table not found on the page")

    # The page can hold a header-clone of the table too; keep the largest one.
    table = max(candidates, key=len)

    target = year_dir / f"{safe_name(taluk)}.xlsx"
    tmp = year_dir / f"{safe_name(taluk)}.tmp.xlsx"
    table.to_excel(tmp, index=False)
    tmp.replace(target)

    log(f"TABLE SAVED FROM PAGE: {target} ({len(table)} rows)")
    return target



async def download_excel(page, year, taluk):
    year_dir = OUTPUT_DIR / safe_name(year)
    year_dir.mkdir(parents=True, exist_ok=True)

    button = await find_excel_button(page)
    button_html = await button.evaluate("el => el.outerHTML")
    log(f"EXCEL BUTTON HTML: {button_html[:300]}")

    log(f"CLICKING EXCEL DOWNLOAD: {year} | {taluk}")
    started = time.monotonic()

    try:
        async with page.expect_download(timeout=90000) as info:
            await button.click(force=True)
        download = await info.value
    except PlaywrightTimeoutError:
        log("NO DOWNLOAD FROM EXCEL BUTTON. READING THE TABLE ON THE PAGE INSTEAD.")
        await settle(page, 2)
        return await scrape_a1_table(page, year, taluk)

    log(f"DOWNLOAD STARTED: {download.suggested_filename}")
    data = await read_export(download, "download")
    log(f"EXPORT RECEIVED: {len(data):,} bytes")

    extension = classify_export(data)
    if extension is None:
        debug_path = LOG_DIR / f"{safe_filename(year)}_{safe_filename(taluk)}_download.bin"
        debug_path.write_bytes(data)
        log(f"PORTAL SAID: {visible_text(data)}")
        raise RuntimeError(
            f"Download is not an Excel file (first bytes: {data[:8]!r}). "
            f"Saved for inspection: {debug_path}"
        )

    target = year_dir / f"{safe_name(taluk)}{extension}"
    part = target.with_name(target.name + ".part")
    part.write_bytes(data)
    part.replace(target)

    log(f"DOWNLOAD SAVED: {target} ({len(data):,} bytes)")
    return target

# ============================================================
# 11. PROCESS ONE TALUK
# ============================================================

async def process_taluk(page, year, taluk, taluk_value, attempt):
    log("=" * 65)
    log(f"PROCESSING: {year} | {DISTRICT_NAME} | {taluk}")

    taluk_filter = await find_filter(page, "taluk")
    await taluk_filter.select_option(value=taluk_value)
    await settle(page, 2)

    error = await detect_page_error(page)
    if error:
        raise RuntimeError(error)

    log(f"TALUK SELECTED: {taluk}")

    await submit_report(page)

    error = await detect_page_error(page)
    if error:
        raise RuntimeError(error)

    if await page.locator(EXCEL_SELECTOR).count() == 0 and await detect_no_data(page):
        log(f"NO DATA: {year} | {taluk}")

        update_manifest(
            year, taluk, "NO_DATA",
            attempts=attempt,
            message="Portal displayed a no-data message",
        )

        marker_dir = NO_DATA_DIR / safe_filename(year)
        marker_dir.mkdir(parents=True, exist_ok=True)
        (marker_dir / f"{safe_filename(taluk)}.txt").write_text(
            "Portal displayed a no-data message for this selection.",
            encoding="utf-8",
        )
        return "NO_DATA"

    filepath = await download_excel(page, year, taluk)

    valid, message, rows = verify_excel(filepath, taluk)

    if not valid:
        REJECT_DIR.mkdir(parents=True, exist_ok=True)
        rejected_path = REJECT_DIR / f"{filepath.stem}_{int(time.time())}{filepath.suffix}"
        shutil.move(str(filepath), str(rejected_path))
        raise RuntimeError(f"Downloaded file failed validation: {message}. Moved to {rejected_path}")

    if rows == 0:
        empty_dir = NO_DATA_DIR / safe_filename(year)
        empty_dir.mkdir(parents=True, exist_ok=True)
        shutil.move(str(filepath), str(empty_dir / filepath.name))

        update_manifest(
            year, taluk, "NO_DATA",
            attempts=attempt,
            message="Valid workbook but no data rows",
        )
        log(f"EMPTY WORKBOOK: {year} | {taluk}")
        return "NO_DATA"

    update_manifest(
        year, taluk, "DOWNLOADED",
        file_path=filepath,
        attempts=attempt,
        message=message,
    )

    log(f"SUCCESS: {filepath.name} | {message}")
    return "DOWNLOADED"


# ============================================================
# 12. MAIN
# ============================================================

async def main():
    successful = 0
    no_data = 0
    failed = 0
    skipped = 0

    log("=" * 70)
    log("PMAY-G A1 AUTOMATION STARTED")
    log("=" * 70)
    log(f"PORTAL: {REPORTS_PAGE_URL}")
    log(f"STATE: {STATE_NAME} | DISTRICT: {DISTRICT_NAME}")
    log(f"YEARS: {YEARS}")
    log(f"STRICT_TALUK_CHECK: {STRICT_TALUK_CHECK}")

    async with async_playwright() as playwright:
        browser = await playwright.chromium.launch(headless=HEADLESS, slow_mo=150)
        context = await browser.new_context(accept_downloads=True)

        # Attach listeners before the first page is created.
        attach_capture(context)

        page = await context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)

        for year in YEARS:
            log("=" * 70)
            log(f"STARTING FINANCIAL YEAR: {year}")
            log("=" * 70)

            taluks = None
            for init_attempt in range(1, MAX_RETRIES + 1):
                try:
                    taluks = await prepare_year(page, year)
                    break

                except PROGRAMMING_ERRORS:
                    raise

                except Exception as exc:
                    log(f"YEAR INITIALIZATION FAILED (attempt {init_attempt}): {year} | {repr(exc)}")
                    await save_screenshot(page, f"{year}_init_error_{init_attempt}")
                    if init_attempt < MAX_RETRIES:
                        await asyncio.sleep(5 * init_attempt)

            if taluks is None:
                failed += 1
                log(f"YEAR SKIPPED AFTER {MAX_RETRIES} INITIALIZATION ATTEMPTS: {year}")
                continue

            for item in taluks:
                taluk = item["name"]
                taluk_value = item["value"]

                if already_downloaded(year, taluk):
                    skipped += 1
                    continue

                completed = False

                for attempt in range(1, MAX_RETRIES + 1):
                    log(f"ATTEMPT {attempt}/{MAX_RETRIES}: {year} | {taluk}")

                    try:
                        if attempt > 1:
                            log("REINITIALIZING REPORT AFTER FAILURE")
                            refreshed = await prepare_year(page, year)

                            matched = next(
                                (c for c in refreshed if normalize(c["name"]) == normalize(taluk)),
                                None,
                            )
                            if matched is None:
                                raise RuntimeError(f"Taluk '{taluk}' not found after reinitialization")

                            taluk_value = matched["value"]

                        result = await process_taluk(page, year, taluk, taluk_value, attempt)

                        if result == "DOWNLOADED":
                            successful += 1
                        elif result == "NO_DATA":
                            no_data += 1

                        completed = True
                        break

                    except PROGRAMMING_ERRORS:
                        raise

                    except Exception as exc:
                        log(f"FAILED: {year} | {taluk} | {repr(exc)}")

                        await save_screenshot(page, f"{year}_{taluk}_attempt_{attempt}_error")

                        update_manifest(
                            year, taluk, "FAILED",
                            attempts=attempt,
                            message=repr(exc)[:500],
                        )

                        if attempt < MAX_RETRIES:
                            delay = 5 * attempt
                            log(f"RETRYING AFTER {delay} SECONDS")
                            await asyncio.sleep(delay)

                if not completed:
                    failed += 1
                    log(f"FINAL FAILURE: {year} | {taluk}")

                await asyncio.sleep(2)

        await context.close()
        await browser.close()

    log("=" * 70)
    log("PMAY-G AUTOMATION FINISHED")
    log("=" * 70)
    log(f"SUCCESSFUL DOWNLOADS: {successful}")
    log(f"NO-DATA REPORTS: {no_data}")
    log(f"FAILED DOWNLOADS: {failed}")
    log(f"SKIPPED / PREVIOUSLY PROCESSED: {skipped}")
    log(f"MANIFEST: {MANIFEST_FILE}")
    log(f"LOG FILE: {LOG_DIR / 'automation.log'}")
    log(f"OUTPUT DIRECTORY: {OUTPUT_DIR}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("AUTOMATION INTERRUPTED BY USER. Downloaded files and manifest are preserved.")
    except Exception as exc:
        log(f"FATAL ERROR: {repr(exc)}")
        raise