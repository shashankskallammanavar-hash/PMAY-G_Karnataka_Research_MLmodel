"""
PMAY-G A.2 automation: district-level and block-level Excel exports for the
PMAYG Cumulative progress table. Uses the 'Download Excel' button, which
produced real files for Bagalkote and Ballari.
Run with the project venv:  python pmayg_a2_automation.py
"""

import asyncio
import csv
from io import BytesIO, StringIO
import logging
import re
from datetime import datetime
from pathlib import Path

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

# Address of the A.2 table page. Open it in your browser, copy the URL from
# the address bar, and paste it here. Leave empty to navigate via the menu.
A2_PAGE_URL = ""

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
SNAPSHOT_TAG = datetime.now().strftime("%Y-%m-%d")  # reuse an old value to resume that snapshot
OUTPUT_DIR = BASE_DIR / "A2_PMAYG_Cumulative" / SNAPSHOT_TAG
LOG_DIR = OUTPUT_DIR / "logs"
SCREENSHOT_DIR = OUTPUT_DIR / "screenshots"
MANIFEST_FILE = LOG_DIR / "a2_manifest.csv"

STATE_NAME = "KARNATAKA"
MODE_NAME = "PMAYG Cumulative progress till date"

# "district": one file per district, with all its block rows.
# "block":    one file per block, with all its panchayat rows (not yet tested).
LEVELS = ["district"]

# e.g. ["BAGALKOTE"] to test on one district first. None = all districts.
DISTRICT_FILTER = ["BALLARI", "BELAGAVI", "BENGALURU", "BENGALURU RURAL", "BIDAR", "CHAMARAJA NAGARA", "CHIKKABALLAPURA", "CHIKKAMAGALURU", "CHITRADURGA", "DAKSHINA KANNADA", "DAVANAGERE", "DHARWAR", "GADAG", "HASSAN", "HAVERI", "KALABURAGI", "KODAGU", "KOLAR", "KOPPAL", "MANDYA", "MYSURU", "RAICHUR", "RAMANAGARA", "SHIVAMOGGA", "TUMAKURU", "UDUPI", "UTTARA KANNADA", "VIJAYANAGARA", "VIJAYPURA", "YADGIR"]

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
DOWNLOAD_TIMEOUT = 120000
HEADLESS = False

EXCEL_SELECTOR = (
    "a:visible:has-text('Download Excel'), "
    "button:visible:has-text('Download Excel'), "
    "input:visible[value*='Download Excel' i]"
)
OLE_MAGIC = b"\xD0\xCF\x11\xE0"   # legacy .xls
ZIP_MAGIC = b"PK\x03\x04"         # .xlsx
PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)


# ============================================================
# 2. DIRECTORIES AND LOGGING
# ============================================================

for directory in (OUTPUT_DIR, LOG_DIR, SCREENSHOT_DIR):
    directory.mkdir(parents=True, exist_ok=True)

logger = logging.getLogger("PMAYG-A2")
logger.setLevel(logging.INFO)
logger.handlers.clear()
formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
file_handler = logging.FileHandler(LOG_DIR / "a2_automation.log", encoding="utf-8")
file_handler.setFormatter(formatter)
stream_handler = logging.StreamHandler()
stream_handler.setFormatter(formatter)
logger.addHandler(file_handler)
logger.addHandler(stream_handler)


def log(message):
    logger.info(message)


def normalize(value):
    return re.sub(r"\s+", " ", str(value).strip().lower())


def safe_name(text):
    return re.sub(r'[<>:"/\\|?*]', "_", str(text)).strip().rstrip(".")


async def settle(page, seconds=2):
    """Wait for navigation and any ASP.NET UpdatePanel postback."""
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


async def save_screenshot(page, name):
    path = SCREENSHOT_DIR / f"{safe_name(name)}_{int(datetime.now().timestamp())}.png"
    try:
        await page.screenshot(path=str(path), full_page=True)
        log(f"SCREENSHOT SAVED: {path}")
    except Exception as exc:
        log(f"SCREENSHOT FAILED: {exc}")


async def on_dialog(dialog):
    log(f"PORTAL DIALOG ({dialog.type}): {dialog.message}")
    await dialog.accept()


# ============================================================
# 3. MANIFEST (RESUME)
# ============================================================

MANIFEST_FIELDS = ["level", "district", "block", "status", "file_path", "rows", "message", "updated_at"]


def load_manifest():
    if not MANIFEST_FILE.exists():
        return {}
    with open(MANIFEST_FILE, newline="", encoding="utf-8-sig") as f:
        return {(r["level"], r["district"], r["block"]): r for r in csv.DictReader(f)}


def record(records, level, district, block, status, file_path="", rows=0, message=""):
    records[(level, district, block)] = {
        "level": level,
        "district": district,
        "block": block,
        "status": status,
        "file_path": str(file_path),
        "rows": str(rows),
        "message": str(message)[:300],
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    with open(MANIFEST_FILE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=MANIFEST_FIELDS)
        writer.writeheader()
        writer.writerows(records.values())


def already_done(records, level, district, block):
    row = records.get((level, district, block))
    if not row:
        return False
    if row["status"] == "NO_DATA":
        return True
    return row["status"] in ("DOWNLOADED", "MISMATCH") and Path(row["file_path"]).exists()


# ============================================================
# 4. PAGE NAVIGATION AND DROPDOWNS
# ============================================================

async def open_a2_page(page):
    if A2_PAGE_URL:
        await page.goto(A2_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    else:
        await page.goto(REPORTS_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
        await settle(page, 2)
        await page.locator(
            "a:visible:has-text('House progress against the target financial year')"
        ).first.click(timeout=20000)
    await settle(page, 3)

    header = page.get_by_text("A.2 House progress against the target financial year").first
    try:
        await header.wait_for(state="visible", timeout=20000)
    except PlaywrightTimeoutError:
        raise RuntimeError(
            "A.2 table page did not open. Set A2_PAGE_URL to the table page's address."
        )


async def options_of(select):
    return await select.locator("option").evaluate_all(
        "opts => opts.map(o => ({value: o.value, text: o.textContent.trim()}))"
    )


def real_options(options):
    return [
        o for o in options
        if o["value"] and normalize(o["text"]) not in ("--select--", "<--select-->", "select")
    ]


async def find_select_with(page, text):
    """Index (among visible selects) of the dropdown that contains this option text."""
    selects = page.locator("select:visible")
    for i in range(await selects.count()):
        options = await options_of(selects.nth(i))
        if any(normalize(o["text"]) == normalize(text) for o in options):
            return i
    raise RuntimeError(f"No dropdown contains the option '{text}'")


async def pick(select, text):
    options = await options_of(select)
    match = next(
        (o for o in options if normalize(o["text"]) == normalize(text) and o["value"]),
        None,
    )
    if match is None:
        available = [o["text"] for o in real_options(options)][:15]
        raise RuntimeError(f"Option '{text}' not found. Available: {available}")
    await select.select_option(value=match["value"])
    await settle(select.page, 2)
    log(f"SELECTED: {match['text']}")


async def prepare_state(page):
    """Open the A.2 page and set mode and state. Returns the state dropdown index."""
    await open_a2_page(page)

    mode_idx = await find_select_with(page, MODE_NAME)
    await pick(page.locator("select:visible").nth(mode_idx), MODE_NAME)

    state_idx = await find_select_with(page, STATE_NAME)
    await pick(page.locator("select:visible").nth(state_idx), STATE_NAME)

    return await find_select_with(page, STATE_NAME)


async def read_districts(page):
    state_idx = await prepare_state(page)
    options = await options_of(page.locator("select:visible").nth(state_idx + 1))
    return [o["text"] for o in real_options(options)]


async def select_district(page, district):
    """Set mode, state and district. Returns the block names for that district."""
    state_idx = await prepare_state(page)
    await pick(page.locator("select:visible").nth(state_idx + 1), district)

    state_idx = await find_select_with(page, STATE_NAME)
    block_options = await options_of(page.locator("select:visible").nth(state_idx + 2))
    return [o["text"] for o in real_options(block_options)]


async def pick_block(page, block):
    state_idx = await find_select_with(page, STATE_NAME)
    await pick(page.locator("select:visible").nth(state_idx + 2), block)


async def submit(page):
    await page.get_by_role("button", name=re.compile(r"^\s*submit\s*$", re.I)).first.click(timeout=20000)
    await settle(page, 3)


# ============================================================
# 5. EXPORT AND VALIDATION
# ============================================================

def check_totals(data):
    """Return (ok, message, rows). Sums the GEO-tagged column against the Total row."""
    engine = "openpyxl" if data.startswith(ZIP_MAGIC) else "xlrd"
    try:
       df = pd.read_excel(BytesIO(data), header=None, engine=engine)
    except Exception as exc:
        raise RuntimeError(f"Excel unreadable: {exc}")

    header_col = None
    for r in range(min(len(df), 12)):
        for c in range(df.shape[1]):
            v = df.iat[r, c]
            if pd.notna(v) and "geo tagged" in str(v).lower():
                header_col = c
                break
        if header_col is not None:
            break
    if header_col is None:
        return False, "GEO Tagged column not found", 0

    total_rows = [
        r for r in range(len(df))
        if any(pd.notna(v) and str(v).strip().lower() == "total" for v in df.iloc[r])
    ]
    if not total_rows:
        return False, "no Total row found", 0

    top = total_rows[0]
    end = total_rows[1] if len(total_rows) > 1 else len(df)
    total = pd.to_numeric(df.iat[top, header_col], errors="coerce")
    body = pd.to_numeric(df.iloc[top + 1:end, header_col], errors="coerce").dropna()
    rows = len(body)

    if pd.isna(total):
        return False, "Total cell is empty", rows
    diff = float(body.sum() - total)
    if abs(diff) < 0.5:
        return True, f"totals match ({rows} rows, total {int(total)})", rows
    return False, f"rows sum {int(body.sum())} vs Total {int(total)}", rows

class NotExcelError(RuntimeError):
    """The Download Excel click returned something other than a spreadsheet."""


def visible_text(data, limit=400):
    html = data.decode("utf-8", errors="ignore")
    html = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    text = re.sub(r"<[^>]+>", " ", html)
    return re.sub(r"\s+", " ", text).strip()[:limit]


def is_html_table(data):
    head = data[:300].lower()
    return b"<table" in data.lower() or b"<html" in head


def clean_header(value):
    text = " ".join(map(str, value)) if isinstance(value, tuple) else str(value)
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip().lower()


def has_geo_header(table):
    """True if any cell in the table mentions GEO tagging, wherever it sits."""
    return any(
        "geo" in clean_header(v) and "tag" in clean_header(v)
        for v in table.values.ravel()
    )


def html_table_to_xlsx(data):
    """Convert the portal's HTML 'Excel' table to a real .xlsx.

    Keeps every row, including the header text, because the portal's table
    has no proper header cells. check_totals finds the header and Total rows
    in the saved file.
    """
    html = data.decode("utf-8", errors="ignore")
    try:
        tables = pd.read_html(StringIO(html), flavor="lxml", header=None)
    except ValueError:
        raise NotExcelError("received an HTML page with no tables")

    candidates = [t for t in tables if has_geo_header(t)]
    if not candidates:
        log(f"TABLES SEEN: {len(tables)}")
        raise NotExcelError("received an HTML page, but no A.2 table was found in it")

    table = max(candidates, key=len).copy()
    for column in table.columns:
        table[column] = table[column].map(
            lambda v: v.replace("\xa0", " ").strip() if isinstance(v, str) else v
        )

    buf = BytesIO()
    table.to_excel(buf, index=False, header=False, engine="openpyxl")
    return buf.getvalue()

async def export_current(page, dest):
    """Click the visible Download Excel button. Returns (status, path, rows, message)."""
    dest.parent.mkdir(parents=True, exist_ok=True)

    # Wait for the table to render after Submit before clicking.
    try:
        await page.get_by_text("Total", exact=True).first.wait_for(state="visible", timeout=20000)
    except PlaywrightTimeoutError:
        body = (await page.locator("body").inner_text()).lower()
        if "data not found" in body:
            return "NO_DATA", "", 0, "portal shows Data Not Found"
        raise RuntimeError("table did not render and no 'Data Not Found' message appeared")

    button = (
        page.locator("a:visible, button:visible")
        .filter(has_text=re.compile(r"^\s*Download Excel\s*$", re.I))
    )
    if await button.count() == 0:
        return "NO_DATA", "", 0, "no Download Excel button (Data Not Found)"

    async with page.expect_download(timeout=DOWNLOAD_TIMEOUT) as info:
        await button.first.click()
    download = await info.value

    failure = await download.failure()
    if failure:
        raise RuntimeError(f"download failed: {failure}")

    data = Path(await download.path()).read_bytes()
    if is_html_table(data):
        data = html_table_to_xlsx(data)
    elif not (data.startswith(ZIP_MAGIC) or data.startswith(OLE_MAGIC)):
        debug = LOG_DIR / f"{dest.stem}_unexpected.bin"
        debug.write_bytes(data)
        log(f"PORTAL SAID: {visible_text(data)}")
        raise NotExcelError(f"download is not an Excel file. Saved: {debug}")

    ok, message, rows = check_totals(data)
    status = "DOWNLOADED" if ok else "MISMATCH"

    tmp = dest.with_name(dest.name + ".part")
    tmp.write_bytes(data)
    tmp.replace(dest)
    return status, str(dest), rows, message


async def export_district(page, district):
    await select_district(page, district)
    await submit(page)
    dest = OUTPUT_DIR / safe_name(district) / f"{safe_name(district)}_blocks.xlsx"
    return await export_current(page, dest)


async def export_block(page, district, block):
    await select_district(page, district)
    await pick_block(page, block)
    await submit(page)
    dest = OUTPUT_DIR / safe_name(district) / f"{safe_name(block)}_panchayats.xlsx"
    return await export_current(page, dest)


# ============================================================
# 6. RETRIES AND MAIN LOOP
# ============================================================

async def with_retries(page, label, action):
    """Each action opens the page fresh, so a retry never inherits a broken state."""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return await action(attempt)
        except PROGRAMMING_ERRORS:
            raise
        except NotExcelError as exc:
            log(f"STOPPED: {label} | {exc}")
            await save_screenshot(page, f"{label}_not_excel")
            return None
        except Exception as exc:
            log(f"FAILED: {label} | attempt {attempt}/{MAX_RETRIES} | {exc!r}")
            await save_screenshot(page, f"{label}_attempt_{attempt}")
            if attempt < MAX_RETRIES:
                await asyncio.sleep(5 * attempt)
    return None


def finish(records, totals, level, district, block, result):
    if result is None:
        record(records, level, district, block, "FAILED", message="see log for details")
        totals["FAILED"] += 1
        log(f"FINAL FAILURE: {level} | {district} | {block}")
        return
    status, path, rows, message = result
    record(records, level, district, block, status, path, rows, message)
    totals[status] += 1
    log(f"{status}: {level} | {district} | {block or '-'} | {rows} rows | {message}")


async def main():
    records = load_manifest()
    totals = {"DOWNLOADED": 0, "MISMATCH": 0, "NO_DATA": 0, "FAILED": 0, "SKIPPED": 0}

    log("=" * 70)
    log(f"A.2 AUTOMATION STARTED | snapshot {SNAPSHOT_TAG} | levels {LEVELS}")
    log("=" * 70)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=HEADLESS, slow_mo=150)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)
        page.on("dialog", on_dialog)

        districts = await with_retries(page, "district_list", lambda a: read_districts(page))
        if not districts:
            raise RuntimeError("Could not read the district list")
        if DISTRICT_FILTER:
            wanted = {normalize(d) for d in DISTRICT_FILTER}
            districts = [d for d in districts if normalize(d) in wanted]
        log(f"DISTRICTS TO PROCESS: {len(districts)}")

        for district in districts:
            blocks = await with_retries(
                page,
                f"{safe_name(district)}_blocks",
                lambda a, d=district: select_district(page, d),
            )
            if not blocks:
                record(records, "district", district, "", "FAILED", message="could not read blocks")
                totals["FAILED"] += 1
                log(f"FINAL FAILURE: could not read blocks for {district}")
                continue
            log(f"DISTRICT {district}: {len(blocks)} blocks")

            if "district" in LEVELS:
                if already_done(records, "district", district, ""):
                    totals["SKIPPED"] += 1
                else:
                    result = await with_retries(
                        page,
                        f"{safe_name(district)}_district",
                        lambda a, d=district: export_district(page, d),
                    )
                    finish(records, totals, "district", district, "", result)

            if "block" in LEVELS:
                for block in blocks:
                    if already_done(records, "block", district, block):
                        totals["SKIPPED"] += 1
                        continue
                    result = await with_retries(
                        page,
                        f"{safe_name(district)}_{safe_name(block)}",
                        lambda a, d=district, b=block: export_block(page, d, b),
                    )
                    finish(records, totals, "block", district, block, result)

        await context.close()
        await browser.close()

    log("=" * 70)
    log("A.2 AUTOMATION FINISHED")
    for key, value in totals.items():
        log(f"{key}: {value}")
    log(f"MANIFEST: {MANIFEST_FILE}")
    log(f"OUTPUT: {OUTPUT_DIR}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Completed files and the manifest are preserved.")