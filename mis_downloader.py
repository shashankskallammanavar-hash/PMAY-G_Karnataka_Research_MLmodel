"""
PMAY-G MIS downloader for the E-FMS and AwaasPlus reports:

  F.4   FTO transaction summary                          sanctioned FY, district -> block rows
  F.9   FTO transaction summary [Installment Wise]       generated FY, district -> block rows
  F.10  Category wise FTO generated                      generated FY, state level
  I.1   Category-wise AwaasPlus data summary             district -> block rows, no year filter
  I.2   AwaasPlus Status of Priority List Verification   district -> block rows, no year filter

PARALLEL SESSIONS
  --report   which report this session runs, or 'all' (default)
  --shard    K/N: this session takes every Nth district, starting at district K
             e.g. 1/3, 2/3, 3/3 run three sessions that split one report's districts
  Reports with no district level (F.10) run only in shard 1/N.

  Each session writes its own manifest and log, so sessions never overwrite each other.
  Rerunning any session skips units already on disk.

Examples:
  python mis_downloader.py                                  # everything, one session
  python mis_downloader.py --report F4_fto_pipeline --shard 1/2
  python mis_downloader.py --report F4_fto_pipeline --shard 2/2
  python mis_downloader.py --summary                        # merge all session manifests

Output:    PMAY_MIS/<report>/<year>/<district>.<ext>
Manifests: PMAY_MIS/logs/mis_manifest_<session>.csv
Logs:      PMAY_MIS/logs/mis_automation_<session>.log
Summary:   PMAY_MIS/logs/mis_status_<session>.csv  and  mis_status_all_sessions.csv

Status values:
  DOWNLOADED  file saved; block rows sum to the Total row in every numeric column
  MISMATCH    file saved; block rows do not sum to the Total row (see message)
  ALL_ZERO    file saved; every value is zero
  NO_DATA     portal shows Data Not Found; no file
  FAILED      all retries failed; see log and screenshots

Setup:
    pip install playwright pandas openpyxl lxml xlrd
    playwright install chromium
"""

import argparse
import asyncio
import csv
import logging
import re
import time
from datetime import datetime
from io import StringIO
from pathlib import Path

import pandas as pd
from playwright.async_api import (
    async_playwright,
    TimeoutError as PWTimeout,
    Error as PWError,
)


# ============================================================
# 1. CONFIGURATION AND SESSION ARGUMENTS
# ============================================================

def parse_args():
    ap = argparse.ArgumentParser(description="PMAY-G MIS downloader")
    ap.add_argument("--report", default="all",
                    help="report key from REPORTS, or 'all' (default)")
    ap.add_argument("--shard", default="1/1",
                    help="K/N: this session takes every Nth district, starting at K")
    ap.add_argument("--headless", action="store_true",
                    help="run the browser without a window")
    ap.add_argument("--summary", action="store_true",
                    help="merge all session manifests into one summary and exit")
    return ap.parse_args()


def parse_shard(text: str):
    try:
        k, n = (int(x) for x in text.split("/"))
    except ValueError:
        raise SystemExit("--shard must look like K/N, for example 2/3")
    if not (1 <= k <= n):
        raise SystemExit("--shard needs 1 <= K <= N")
    return k - 1, n          # zero-based index, total


ARGS = parse_args()
SHARD_INDEX, SHARD_TOTAL = parse_shard(ARGS.shard)
SESSION = f"{ARGS.report}_s{SHARD_INDEX + 1}of{SHARD_TOTAL}"
HEADLESS = ARGS.headless

NEWREPORT_URL = "https://report.pmayg.dord.gov.in/netiay/newreport.aspx"

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
OUT_DIR = BASE_DIR / "PMAY_MIS"
LOG_DIR = OUT_DIR / "logs"
SHOT_DIR = OUT_DIR / "screenshots"
MANIFEST_FILE = LOG_DIR / f"mis_manifest_{SESSION}.csv"

STATE_NAME = "KARNATAKA"
SCHEME_PREFIX = "PRADHAN MANTRI AWAAS YOJANA G"

# 2026-27 is partial: figures change until the year ends.
YEARS = ["2023-2024", "2024-2025", "2025-2026", "2026-2027"]

# Test filters. None means no filter.
ONLY_YEARS = None       # set to None after every report has been tested once
ONLY_DISTRICTS = None   # set to None after every report has been tested once

REPORTS = {
    "F4_fto_pipeline": {
        "url": "https://report.pmayg.dord.gov.in/netiay/EFMSReport/FtoTransactionSummaryReport.aspx",
        "menu": "FTO transaction summary",
        "category": "F. E-FMS Reports",
        "fy_type": "As per Sanctioned Financial Year",
        "years": True, "scheme": True, "district": True,
    },
    "F9_fto_installment": {
        "url": None,
        "menu": "FTO transaction summary [Installment Wise]",
        "category": "F. E-FMS Reports",
        "fy_type": "As per Generated Financial Year",
        "years": True, "scheme": True, "district": True,
    },
    "F10_category_fto": {
        "url": "https://report.pmayg.dord.gov.in/netiay/EFMSReport/CategoryWiseFtoGeneratedDetailsReport_New.aspx",
        "menu": "Category wise FTO generated",
        "category": "F. E-FMS Reports",
        "fy_type": "As per Generated Financial Year",
        "years": True, "scheme": True, "district": False,
    },
    "I1_awaasplus_summary": {
        "url": "https://report.pmayg.dord.gov.in/netiay/AwaasPlus2018Reports/CategoryWiseAwaasPlusDataReport.aspx",
        "menu": "Category-wise AwaasPlus data summary",
        "category": "I. AwaasPlus 2018 Reports",
        "fy_type": None, "years": False, "scheme": False, "district": True,
    },
    "I2_priority_verification": {
        "url": "https://report.pmayg.dord.gov.in/netiay/AwaasPlus2018Reports/AwaasPlusPriorityListVerReport.aspx",
        "menu": "AwaasPlus Status of Priority List Verification",
        "category": "I. AwaasPlus 2018 Reports",
        "fy_type": None, "years": False, "scheme": False, "district": True,
    },
}

if ARGS.report != "all" and ARGS.report not in REPORTS:
    raise SystemExit(f"unknown --report '{ARGS.report}'. Choose one of: {', '.join(REPORTS)} or all")
SELECTED_REPORTS = list(REPORTS) if ARGS.report == "all" else [ARGS.report]

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
DOWNLOAD_TIMEOUT = 90000
RESULT_TIMEOUT_S = 150
SLOW_MO = 150
TOTAL_TOLERANCE = 0.5

PORTAL_DOWN_START_HOUR = 0      # portal offline 12 AM to 4 AM
PORTAL_DOWN_END_HOUR = 4

SUBMIT_SEL = "input:visible[value*='Submit' i], button:visible:has-text('Submit')"
DOWNLOAD_SEL = (
    "input:visible[value*='Download Excel' i], "
    "button:visible:has-text('Download Excel'), "
    "a:visible:has-text('Download Excel')"
)
# The captcha box's value is not actually checked (confirmed manually: a wrong answer
# still submits), but the box must not be empty or the page may silently ignore Submit.
CAPTCHA_SEL = (
    "input[placeholder*='captcha' i]:visible, "
    "input[id*='captcha' i]:visible, "
    "input[name*='captcha' i]:visible"
)
CAPTCHA_FILL_VALUE = "0"

PLACEHOLDERS = ("", "--select--", "<--select-->", "select")
NO_DATA_PHRASES = ["data not found", "no records found", "no record found", "no data found"]
SERVER_ERROR_PHRASES = [
    "server error in '/netiay'",
    "object reference not set to an instance",
    "runtime error",
    "system.nullreferenceexception",
]
PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)

SELECTS_JS = """() => Array.from(document.querySelectorAll('select')).map((s, i) => ({
    index: i,
    options: Array.from(s.options).map(o => (o.textContent || '').trim()),
}))"""

# A <tr>'s textContent runs every cell's text together with no inserted spaces
# ("Total" next to "489" reads as "Total489"), so match the bare word with no
# word-boundary requirement on either side.
RESULT_JS = r"""() => Array.from(document.querySelectorAll('tr')).some(tr =>
    tr.offsetParent !== null
    && tr.querySelectorAll('td').length >= 4
    && /total/i.test(tr.textContent))"""


# ============================================================
# 2. DIRECTORIES AND LOGGING (one log file per session)
# ============================================================

for folder in (OUT_DIR, LOG_DIR, SHOT_DIR):
    folder.mkdir(parents=True, exist_ok=True)

logger = logging.getLogger(f"PMAY-MIS-{SESSION}")
logger.setLevel(logging.INFO)
logger.handlers.clear()
_fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
_fh = logging.FileHandler(LOG_DIR / f"mis_automation_{SESSION}.log", encoding="utf-8")
_fh.setFormatter(_fmt)
_sh = logging.StreamHandler()
_sh.setFormatter(_fmt)
logger.addHandler(_fh)
logger.addHandler(_sh)

MANIFEST_FIELDS = ["report", "financial_year", "district", "status", "file_path",
                   "rows", "attempts", "message", "updated_at"]
MANIFEST: dict = {}


def log(message: str) -> None:
    logger.info(message)


def norm(value) -> str:
    return re.sub(r"\s+", " ", str(value).strip().lower())


def safe(text) -> str:
    return re.sub(r'[<>:"/\\|?*]', "_", str(text)).strip().rstrip(".")


async def on_dialog(dialog) -> None:
    log(f"PORTAL DIALOG ({dialog.type}): {dialog.message}")
    await dialog.accept()


async def settle(page, seconds: float = 2) -> None:
    """Wait for navigation and any ASP.NET UpdatePanel postback."""
    try:
        await page.wait_for_load_state("domcontentloaded", timeout=15000)
    except PWTimeout:
        pass
    try:
        await page.wait_for_function(
            """() => !window.Sys || !Sys.WebForms || !Sys.WebForms.PageRequestManager
                    || !Sys.WebForms.PageRequestManager.getInstance().get_isInAsyncPostBack()""",
            timeout=20000,
        )
    except PWTimeout:
        log("WARNING: postback wait timed out")
    try:
        await page.wait_for_load_state("networkidle", timeout=10000)
    except PWTimeout:
        pass
    await page.wait_for_timeout(int(seconds * 1000))


async def wait_for_portal_window() -> None:
    while PORTAL_DOWN_START_HOUR <= datetime.now().hour < PORTAL_DOWN_END_HOUR:
        now = datetime.now()
        back_at = now.replace(hour=PORTAL_DOWN_END_HOUR, minute=0, second=0, microsecond=0)
        wait_s = (back_at - now).total_seconds()
        log(f"PORTAL OFFLINE 12-4 AM; PAUSING {int(wait_s // 60)} MIN")
        await asyncio.sleep(min(wait_s + 5, 600))


async def page_body(page) -> str:
    try:
        return (await page.locator("body").inner_text()).lower()
    except PWError:
        return ""


async def detect_page_error(page):
    body = await page_body(page)
    for phrase in SERVER_ERROR_PHRASES:
        if phrase in body:
            return f"SERVER ERROR: {phrase}"
    return None


async def save_screenshot(page, name: str) -> None:
    path = SHOT_DIR / f"{safe(name)}_{SESSION}_{int(time.time())}.png"
    try:
        await page.screenshot(path=str(path), full_page=True)
        log(f"SCREENSHOT: {path}")
    except Exception as exc:
        log(f"SCREENSHOT FAILED: {exc}")


# ============================================================
# 3. MANIFEST (PER SESSION) AND FILES ON DISK
# ============================================================

def unit_key(report: str, year, district):
    return (report, year or "all", norm(district or "state"))


def load_manifest() -> None:
    """Load this session's manifest only. Other sessions write their own files."""
    if not MANIFEST_FILE.exists():
        return
    with open(MANIFEST_FILE, newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            MANIFEST[(r["report"], r["financial_year"], norm(r["district"]))] = r


def record(report, year, district, status, file_path="", rows=0, attempts=0, message="") -> None:
    MANIFEST[unit_key(report, year, district)] = {
        "report": report,
        "financial_year": year or "all",
        "district": district or "state",
        "status": status,
        "file_path": str(file_path),
        "rows": str(rows),
        "attempts": str(attempts),
        "message": str(message)[:400],
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    with open(MANIFEST_FILE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=MANIFEST_FIELDS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(MANIFEST.values())


def already_done(report, year, district) -> bool:
    row = MANIFEST.get(unit_key(report, year, district))
    if not row:
        return False
    if row["status"] == "NO_DATA":
        return True
    file_path = row.get("file_path", "")
    return (row["status"] in ("DOWNLOADED", "MISMATCH", "ALL_ZERO")
            and bool(file_path) and Path(file_path).exists())


def write_summary(merge_all: bool = False) -> None:
    """Crosstab of report x year x status. merge_all reads every session's manifest."""
    if merge_all:
        files = sorted(LOG_DIR.glob("mis_manifest_*.csv"))
        out_name = "mis_status_all_sessions.csv"
    else:
        files = [MANIFEST_FILE]
        out_name = f"mis_status_{SESSION}.csv"

    frames = [pd.read_csv(f, dtype=str, encoding="utf-8-sig") for f in files if f.exists()]
    frames = [f for f in frames if not f.empty]
    if not frames:
        log("NO MANIFEST ROWS FOUND")
        return

    m = pd.concat(frames, ignore_index=True)
    m = m.drop_duplicates(subset=["report", "financial_year", "district"], keep="last")
    table = pd.crosstab([m["report"], m["financial_year"]], m["status"])
    table.to_csv(LOG_DIR / out_name)
    log("STATUS BY REPORT AND YEAR:\n" + table.to_string())


def existing_output(report: str, year, district):
    """Return the saved file if one exists and opens cleanly, so the unit can be skipped."""
    folder = OUT_DIR / safe(report) / safe(year or "all")
    if not folder.exists():
        return None
    for path in folder.glob(f"{safe(district or 'state')}.*"):
        if path.stat().st_size < 500:
            continue
        try:
            read_export(path)
            return path
        except Exception:
            log(f"UNREADABLE FILE, WILL DOWNLOAD AGAIN: {path}")
    return None


# ============================================================
# 4. FILTERS AND NAVIGATION
# ============================================================

def find_index(selects, key: str):
    """Find a dropdown by its option text. Returns its page index, or None."""
    scheme_key = norm(SCHEME_PREFIX)
    state_key = norm(STATE_NAME)
    for s in selects:
        opts = [norm(o) for o in s["options"]]
        if key == "fy" and any(o.startswith("as per") and "financial year" in o for o in opts):
            return s["index"]
        if key == "year" and any(re.fullmatch(r"\d{4}-\d{4}", o) for o in s["options"]):
            return s["index"]
        if key == "scheme" and any(o.startswith(scheme_key) for o in opts):
            return s["index"]
        if key == "state" and state_key in opts:
            return s["index"]
    return None


async def get_select(page, key: str, timeout_s: int = 40):
    """Return the dropdown for `key`. The district dropdown is the one right after State."""
    for _ in range(timeout_s):
        selects = await page.evaluate(SELECTS_JS)
        index = None
        if key == "district":
            state_index = find_index(selects, "state")
            if state_index is not None and state_index + 1 < len(selects):
                index = state_index + 1
        else:
            index = find_index(selects, key)
        if index is not None:
            return page.locator("select").nth(index)
        await asyncio.sleep(1)
    await save_screenshot(page, f"missing_{key}")
    raise RuntimeError(f"{key} dropdown not found at {page.url}")


async def wait_options(locator, tries: int = 30):
    """Options can fill in after a postback. Returns the real ones, or [] if none appear."""
    for _ in range(tries):
        opts = await locator.locator("option").evaluate_all(
            "os => os.map(o => ({value: o.value, text: o.textContent.trim()}))"
        )
        real = [o for o in opts if o["value"].strip() and norm(o["text"]) not in PLACEHOLDERS]
        if real:
            return real
        await asyncio.sleep(1)
    return []


async def pick(page, key: str, requested: str, exact: bool = True) -> None:
    """Select an option, wait for the postback, and confirm the value stuck."""
    loc = await get_select(page, key)
    options = await wait_options(loc)
    wanted = norm(requested)

    match = None
    for o in options:
        text = norm(o["text"])
        if (text == wanted) if exact else text.startswith(wanted):
            match = o
            break
    if match is None:
        available = [o["text"] for o in options][:12]
        raise RuntimeError(f"'{requested}' not in {key}: {available}")

    await loc.select_option(value=match["value"])
    await settle(page, 2)

    loc = await get_select(page, key)
    current = await loc.evaluate(
        "s => s.options[s.selectedIndex] ? s.options[s.selectedIndex].textContent.trim() : ''"
    )
    if norm(current) != norm(match["text"]):
        raise RuntimeError(f"{key} did not stick: wanted '{match['text']}', page shows '{current}'")
    log(f"SELECTED {key}: {match['text']}")


async def expand_category(page, category_text: str) -> None:
    """Click a collapsed accordion bar (e.g. 'F. E-FMS Reports') so its links become visible."""
    header = page.get_by_text(category_text, exact=True)
    if await header.count() == 0:
        raise RuntimeError(f"category header not found: '{category_text}'")
    await header.first.click(timeout=20000)
    await settle(page, 2)
    log(f"EXPANDED CATEGORY: {category_text}")


async def open_report(page, cfg: dict) -> None:
    """Open the report directly if a URL is known, otherwise through the newreport menu."""
    await wait_for_portal_window()

    if cfg.get("url"):
        try:
            await page.goto(cfg["url"], wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
            await settle(page, 2)
            error = await detect_page_error(page)
            if error:
                raise RuntimeError(error)
            if await page.locator("select").count() > 0:
                log(f"OPENED DIRECT: {cfg['url']}")
                return
            log("DIRECT URL LOADED WITHOUT FILTERS; USING MENU INSTEAD")
        except PROGRAMMING_ERRORS:
            raise
        except Exception as exc:
            log(f"DIRECT URL FAILED ({exc!r}); USING MENU INSTEAD")

    await page.goto(NEWREPORT_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await settle(page, 2)
    error = await detect_page_error(page)
    if error:
        raise RuntimeError(error)

    menu_pattern = re.compile(rf"^\s*{re.escape(cfg['menu'])}\s*$")
    link = page.locator("a:visible").filter(has_text=menu_pattern)

    if await link.count() == 0 and cfg.get("category"):
        log(f"MENU LINK NOT VISIBLE YET; EXPANDING '{cfg['category']}'")
        await expand_category(page, cfg["category"])
        link = page.locator("a:visible").filter(has_text=menu_pattern)

    if await link.count() == 0:
        await save_screenshot(page, "menu_link_missing")
        raise RuntimeError(f"menu link not visible: '{cfg['menu']}'")

    await link.first.click(timeout=20000)
    await settle(page, 3)
    error = await detect_page_error(page)
    if error:
        raise RuntimeError(error)
    log(f"OPENED VIA MENU: {cfg['menu']}")


async def set_filters(page, cfg: dict, year, district) -> None:
    """Set filters in the order the portal expects. Each change triggers a postback."""
    if cfg["fy_type"]:
        await pick(page, "fy", cfg["fy_type"])
    if year:
        await pick(page, "year", year)
    if cfg["scheme"]:
        await pick(page, "scheme", SCHEME_PREFIX, exact=False)
    await pick(page, "state", STATE_NAME)
    if district:
        await pick(page, "district", district)


async def list_districts(page, cfg: dict, year):
    await open_report(page, cfg)
    await set_filters(page, cfg, year, None)
    loc = await get_select(page, "district")
    names = [o["text"] for o in await wait_options(loc)]
    if not names:
        raise RuntimeError(f"no districts listed for {year or 'report'}")
    log(f"DISTRICTS for {year or 'report'}: {len(names)}")
    return names


# ============================================================
# 5. SUBMIT, DOWNLOAD, CHECK
# ============================================================

async def fill_captcha_if_present(page) -> None:
    """
    Some reports show a captcha box before Submit. The value is not actually checked
    (confirmed manually: a wrong answer still returns results), but an empty box may
    cause Submit to do nothing. Fill it with a throwaway value if the box is there.
    """
    box = page.locator(CAPTCHA_SEL)
    try:
        count = await box.count()
    except PWError:
        count = 0
    if count == 0:
        return
    try:
        await box.first.fill(CAPTCHA_FILL_VALUE)
        log("CAPTCHA BOX FILLED (value is not checked for correctness)")
    except PWError as exc:
        log(f"COULD NOT FILL CAPTCHA BOX: {exc!r}")


async def submit_and_wait(page) -> bool:
    """True when a results table is on screen; False when the portal says Data Not Found."""
    await fill_captcha_if_present(page)
    await page.locator(SUBMIT_SEL).first.click(timeout=20000)
    await settle(page, 2)
    for _ in range(RESULT_TIMEOUT_S):
        body = await page_body(page)
        if any(phrase in body for phrase in NO_DATA_PHRASES):
            return False
        if await page.evaluate(RESULT_JS):
            await settle(page, 2)
            return True
        error = await detect_page_error(page)
        if error:
            raise RuntimeError(error)
        await asyncio.sleep(1)
    await save_screenshot(page, "result_timeout")
    raise RuntimeError("results did not appear after Submit")


async def download_file(page, report: str, year, district) -> Path:
    dest_dir = OUT_DIR / safe(report) / safe(year or "all")
    dest_dir.mkdir(parents=True, exist_ok=True)
    async with page.expect_download(timeout=DOWNLOAD_TIMEOUT) as info:
        await page.locator(DOWNLOAD_SEL).first.click(timeout=20000)
    download = await info.value
    suffix = Path(download.suggested_filename).suffix or ".xlsx"
    dest = dest_dir / f"{safe(district or 'state')}{suffix}"
    await download.save_as(str(dest))
    return dest


def read_export(path: Path) -> pd.DataFrame:
    """Portal 'Excel' downloads are often HTML tables under an .xls name, so both are handled."""
    head = path.read_bytes()[:8]
    if head.startswith(b"PK") or head.startswith(b"\xd0\xcf\x11\xe0"):
        return pd.read_excel(path, header=None, dtype=object)
    text = path.read_text(encoding="utf-8", errors="ignore")
    tables = pd.read_html(StringIO(text), header=None, flavor="lxml")
    if not tables:
        raise RuntimeError("download is neither a workbook nor an HTML table")
    return max(tables, key=len)


def to_text_frame(df: pd.DataFrame) -> pd.DataFrame:
    """
    Convert every cell to a plain Python string, one cell at a time, regardless of the
    column's dtype. Blank/NaN cells become "". This avoids DataFrame-level .astype(str)
    combined with .str accessors, which can leave some cells unconverted on mixed-dtype
    exports and crash later code that assumes every cell is already a string.
    """
    def convert_cell(value):
        if pd.isna(value):
            return ""
        return str(value).strip()

    return df.apply(lambda col: col.map(convert_cell))


def to_number_frame(df: pd.DataFrame) -> pd.DataFrame:
    def convert(col: pd.Series) -> pd.Series:
        cleaned = col.astype(str).str.replace(",", "", regex=False).str.strip()
        return pd.to_numeric(cleaned, errors="coerce")
    return df.apply(convert)


def check_totals(df: pd.DataFrame):
    """
    Block rows are rows whose first cell is a serial number. Every numeric column must
    sum to the Total row. Returns (ok, message, block_rows, all_zero).
    """
    df = df.dropna(how="all").reset_index(drop=True)
    text = to_text_frame(df)
    is_total = text.apply(lambda row: any(v.lower() == "total" for v in row), axis=1)
    is_block = text.iloc[:, 0].str.fullmatch(r"\d+") & ~is_total

    if not is_block.any() or not is_total.any():
        return False, f"no numbered block rows or no Total row ({len(df)} rows read)", 0, False

    numeric = to_number_frame(df)
    total_row = numeric[is_total].iloc[0]
    blocks = numeric[is_block].fillna(0)

    problems = []
    for col in numeric.columns:
        total_value = total_row[col]
        if pd.isna(total_value):
            continue
        block_sum = float(blocks[col].sum())
        if abs(block_sum - float(total_value)) > TOTAL_TOLERANCE:
            problems.append(f"col {col}: blocks {block_sum:,.2f} vs Total {float(total_value):,.2f}")

    value_cols = list(numeric.columns)[1:]      # column 0 is the serial number
    all_zero = bool(blocks[value_cols].to_numpy().sum() == 0)
    rows = int(is_block.sum())

    if problems:
        return False, "; ".join(problems[:4]), rows, all_zero
    return True, f"{rows} block rows; all numeric columns sum to Total", rows, all_zero


# ============================================================
# 6. ONE UNIT (REPORT x YEAR x DISTRICT)
# ============================================================

async def run_unit_once(page, report: str, cfg: dict, year, district):
    await open_report(page, cfg)
    await set_filters(page, cfg, year, district)
    if not await submit_and_wait(page):
        return "NO_DATA", "", 0, "portal shows Data Not Found"

    dest = await download_file(page, report, year, district)
    raw = read_export(dest)
    ok, message, rows, all_zero = check_totals(raw)

    if all_zero:
        status = "ALL_ZERO"
    elif ok:
        status = "DOWNLOADED"
    else:
        status = "MISMATCH"
    return status, str(dest), rows, message


async def run_unit(page, report: str, cfg: dict, year, district, counts: dict) -> None:
    label = f"{report} | {year or 'no year'} | {district or 'state'}"

    if already_done(report, year, district):
        counts["SKIPPED"] += 1
        return

    found = existing_output(report, year, district)
    if found is not None:
        record(report, year, district, "DOWNLOADED", found, message="file already on disk")
        counts["SKIPPED"] += 1
        log(f"ON DISK, SKIPPED: {label}")
        return

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            status, path, rows, message = await run_unit_once(page, report, cfg, year, district)
            record(report, year, district, status, path, rows, attempt, message)
            counts[status] += 1
            log(f"{status}: {label} | {rows} rows | {message}")
            return
        except PROGRAMMING_ERRORS:
            raise
        except Exception as exc:
            log(f"FAILED {label} (attempt {attempt}/{MAX_RETRIES}): {exc!r}")
            await save_screenshot(
                page, f"{report}_{year or 'all'}_{district or 'state'}_attempt{attempt}"
            )
            if attempt < MAX_RETRIES:
                await asyncio.sleep(5 * attempt)

    record(report, year, district, "FAILED", attempts=MAX_RETRIES, message="all retries failed")
    counts["FAILED"] += 1
    log(f"FINAL FAILURE: {label}")
    await asyncio.sleep(1)


async def retry(page, label: str, fn):
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return await fn()
        except PROGRAMMING_ERRORS:
            raise
        except Exception as exc:
            log(f"FAILED {label} (attempt {attempt}/{MAX_RETRIES}): {exc!r}")
            await save_screenshot(page, f"{label}_attempt{attempt}")
            if attempt < MAX_RETRIES:
                await asyncio.sleep(5 * attempt)
    return None


# ============================================================
# 7. ONE REPORT FOR THIS SESSION (applies the shard)
# ============================================================

async def run_report(page, report: str, cfg: dict, counts: dict) -> None:
    years = list(YEARS) if cfg["years"] else [None]
    if ONLY_YEARS and cfg["years"]:
        years = [y for y in years if y in ONLY_YEARS]

    if not cfg["district"] and SHARD_INDEX != 0:
        log(f"{report} has no district level; it runs in shard 1 only")
        return

    for year in years:
        log(f"\n=== {report} | {year or 'no year filter'} | session {SESSION} ===")

        if cfg["district"]:
            districts = await retry(
                page, f"{report}_{year or 'all'}_districts",
                lambda c=cfg, y=year: list_districts(page, c, y),
            )
            if not districts:
                log(f"SKIPPING {report} {year or ''}: district list unavailable")
                continue

            districts = sorted(districts)
            if ONLY_DISTRICTS:
                wanted = {norm(d) for d in ONLY_DISTRICTS}
                districts = [d for d in districts if norm(d) in wanted]
            districts = districts[SHARD_INDEX::SHARD_TOTAL]
            log(f"DISTRICTS THIS SESSION ({len(districts)}): {districts}")
        else:
            districts = [None]

        for district in districts:
            await run_unit(page, report, cfg, year, district, counts)


# ============================================================
# 8. MAIN
# ============================================================

async def main() -> None:
    if ARGS.summary:
        write_summary(merge_all=True)
        return

    load_manifest()
    counts = {"DOWNLOADED": 0, "MISMATCH": 0, "ALL_ZERO": 0,
              "NO_DATA": 0, "FAILED": 0, "SKIPPED": 0}

    log("=" * 70)
    log(f"PMAY-G MIS SESSION STARTED | {SESSION}")
    log(f"REPORTS: {SELECTED_REPORTS} | YEARS: {ONLY_YEARS or YEARS}")
    log(f"DISTRICTS: {ONLY_DISTRICTS or 'ALL'} | SHARD {SHARD_INDEX + 1} of {SHARD_TOTAL}")
    log("=" * 70)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=HEADLESS, slow_mo=SLOW_MO)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)
        page.on("dialog", on_dialog)

        for report in SELECTED_REPORTS:
            await run_report(page, report, REPORTS[report], counts)

        await context.close()
        await browser.close()

    write_summary()
    log("=" * 70)
    log(f"PMAY-G MIS SESSION FINISHED | {SESSION}")
    for key, value in counts.items():
        log(f"{key}: {value}")
    log(f"MANIFEST: {MANIFEST_FILE}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Files and this session's manifest are saved; rerun to resume.")