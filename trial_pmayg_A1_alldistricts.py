"""
PMAY-G A.1 automation: houses completed by panchayat, every district and year.

Reads the A.1 table rendered on the report page (the portal's Excel download
does not produce a file for this report). Saves one .xlsx per taluk under
A1_Houses_Completed\\<district>\\<year>\\<taluk>.xlsx and records every unit in
download_manifest.csv. Rerunning skips units already marked DOWNLOADED,
MISMATCH or NO_DATA.
"""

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
MANIFEST_FILE = LOG_DIR / "download_manifest.csv"

STATE_NAME = "KARNATAKA"

YEARS = ["2020-2021", "2021-2022",
    "2022-2023", "2023-2024", "2024-2025", "2025-2026",
    "2026-2027",   # partial year: figures change until the year ends
]

# Test filter. Set to None to run every district.
ONLY_DISTRICTS = None           # e.g. ["BALLARI"]

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
SLOW_MO = 150
HEADLESS = False

NO_DATA_PHRASES = [
    "data not found",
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

PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)
NAV_ERROR_HINTS = ("context was destroyed", "navigation")


# ============================================================
# 2. DIRECTORIES, LOGGING, MANIFEST STATE
# ============================================================

for directory in (OUTPUT_DIR, LOG_DIR, SCREENSHOT_DIR):
    directory.mkdir(parents=True, exist_ok=True)

logger = logging.getLogger("PMAYG-A1")
logger.setLevel(logging.INFO)
logger.handlers.clear()
formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
file_handler = logging.FileHandler(LOG_DIR / "automation.log", encoding="utf-8")
file_handler.setFormatter(formatter)
stream_handler = logging.StreamHandler()
stream_handler.setFormatter(formatter)
logger.addHandler(file_handler)
logger.addHandler(stream_handler)

MANIFEST_FIELDS = [
    "financial_year", "district", "taluk", "status", "file_path",
    "rows", "attempts", "message", "updated_at",
]
MANIFEST = {}


def log(message):
    logger.info(message)


def normalize(value):
    return re.sub(r"\s+", " ", str(value).strip().lower())


def safe_name(text):
    return re.sub(r'[<>:"/\\|?*]', "_", str(text)).strip().rstrip(".")


def safe_filename(text):
    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(text)).strip("_")


async def on_dialog(dialog):
    log(f"PORTAL DIALOG ({dialog.type}): {dialog.message}")
    await dialog.accept()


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
        log("WARNING: ASP.NET postback wait timed out")
    try:
        await page.wait_for_load_state("networkidle", timeout=10000)
    except PlaywrightTimeoutError:
        pass
    await page.wait_for_timeout(int(seconds * 1000))


PORTAL_DOWN_START_HOUR = 0    # 12 AM
PORTAL_DOWN_END_HOUR = 4      # 4 AM


async def wait_for_portal_window():
    """The portal is offline 12 AM to 4 AM. Pause until it is back, without using a retry."""
    while PORTAL_DOWN_START_HOUR <= datetime.now().hour < PORTAL_DOWN_END_HOUR:
        now = datetime.now()
        back_at = now.replace(hour=PORTAL_DOWN_END_HOUR, minute=0, second=0, microsecond=0)
        wait_s = (back_at - now).total_seconds()
        log(f"PORTAL OFFLINE 12-4 AM; PAUSING {int(wait_s // 60)} MIN")
        await asyncio.sleep(min(wait_s + 5, 600))


async def page_body(page):
    try:
        return (await page.locator("body").inner_text()).lower()
    except PlaywrightError:
        return ""


async def detect_page_error(page):
    body = await page_body(page)
    for phrase in SERVER_ERROR_PHRASES:
        if phrase in body:
            return f"SERVER ERROR: {phrase}"
    return None


async def save_screenshot(page, name):
    path = SCREENSHOT_DIR / f"{safe_filename(name)}_{int(time.time())}.png"
    try:
        await page.screenshot(path=str(path), full_page=True)
        log(f"SCREENSHOT SAVED: {path}")
    except Exception as exc:
        log(f"SCREENSHOT FAILED: {exc}")


# ============================================================
# 3. MANIFEST (RESUME)
# ============================================================

def load_manifest():
    if not MANIFEST_FILE.exists():
        return {}
    with open(MANIFEST_FILE, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    return {
        (r.get("financial_year", ""), normalize(r.get("district", "")), normalize(r.get("taluk", ""))): r
        for r in rows
    }


def record(year, district, taluk, status, file_path="", rows=0, attempts=0, message=""):
    MANIFEST[(year, normalize(district), normalize(taluk))] = {
        "financial_year": year,
        "district": district,
        "taluk": taluk,
        "status": status,
        "file_path": str(file_path),
        "rows": str(rows),
        "attempts": str(attempts),
        "message": str(message)[:500],
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    with open(MANIFEST_FILE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=MANIFEST_FIELDS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(MANIFEST.values())


def already_done(year, district, taluk):
    row = MANIFEST.get((year, normalize(district), normalize(taluk)))
    if not row:
        return False
    if row.get("status") == "NO_DATA":
        return True
    file_path = row.get("file_path", "")
    return (
        row.get("status") in ("DOWNLOADED", "MISMATCH")
        and bool(file_path)
        and Path(file_path).exists()
    )


# ============================================================
# 4. FILTERS AND NAVIGATION
# ============================================================

async def stable(page, action, attempts=4):
    """Retry only when a navigation destroyed the execution context."""
    for attempt in range(1, attempts + 1):
        try:
            return await action()
        except PlaywrightError as exc:
            message = str(exc).lower()
            if attempt == attempts or not any(h in message for h in NAV_ERROR_HINTS):
                raise
            log(f"PAGE WAS NAVIGATING; RETRYING ({attempt}/{attempts})")
            await settle(page, 3)


async def find_filter(page, filter_name):
    metadata = await page.locator("select").evaluate_all(
        """selects => selects.map((select, index) => ({
            index,
            id: select.id || "",
            name: select.name || "",
            aria: select.getAttribute("aria-label") || "",
            labels: Array.from(select.labels || []).map(l => l.innerText).join(" ")
        }))"""
    )
    keywords = {
        "year": ["financial year", "select year", "finyear", "year"],
        "scheme": ["select scheme", "scheme"],
        "state": ["select state", "state"],
        "district": ["select district", "district"],
        "taluk": ["select taluk", "taluk", "ddlblock", "block"],
    }
    fallback = {"year": 0, "scheme": 1, "state": 2, "district": 3, "taluk": 4}

    for item in metadata:
        description = " ".join([item["id"], item["name"], item["aria"], item["labels"]]).lower()
        if any(k in description for k in keywords[filter_name]):
            return page.locator("select").nth(item["index"])

    if len(metadata) > fallback[filter_name]:
        log(f"FALLBACK FILTER USED: {filter_name}")
        return page.locator("select").nth(fallback[filter_name])
    raise RuntimeError(f"Could not find {filter_name} dropdown")


async def choose_option(locator, requested, exact=True):
    """Select an option, wait for the postback, and confirm the value stuck."""
    page = locator.page
    select_id = await locator.get_attribute("id")
    options = await locator.locator("option").evaluate_all(
        "opts => opts.map(o => ({value: o.value, text: o.textContent.trim()}))"
    )
    wanted = normalize(requested)
    selected = None
    for option in options:
        text = normalize(option["text"])
        if not option["value"] or text in ("--select--", "<--select-->", "select"):
            continue
        if (text == wanted) if exact else (wanted in text):
            selected = option
            break

    if selected is None:
        available = [o["text"] for o in options][:40]
        raise RuntimeError(f"Option '{requested}' not found. Available: {available}")

    await locator.select_option(value=selected["value"])
    await settle(page, 2)

    if select_id:
        refreshed = page.locator(f"select[id='{select_id}']")
        await refreshed.wait_for(state="attached", timeout=15000)
        if await refreshed.input_value() != selected["value"]:
            raise RuntimeError(f"Selection did not persist for '{requested}'")
    log(f"SELECTED: {selected['text']}")


async def select_filter(page, name, requested, exact=True):
    locator = await find_filter(page, name)
    await choose_option(locator, requested, exact=exact)


async def get_option_names(page, filter_name):
    locator = await find_filter(page, filter_name)
    options = await locator.locator("option").evaluate_all(
        "opts => opts.map(o => ({value: o.value, text: o.textContent.trim()}))"
    )
    names = [
        o["text"] for o in options
        if o["value"].strip()
        and normalize(o["text"]) not in ("--select--", "<--select-->", "select")
    ]
    if not names:
        raise RuntimeError(f"No options found for {filter_name}")
    return names


async def get_taluk_list(page):
    locator = await find_filter(page, "taluk")
    options = await locator.locator("option").evaluate_all(
        "opts => opts.map(o => ({value: o.value, text: o.textContent.trim()}))"
    )
    taluks = [
        {"value": o["value"].strip(), "name": o["text"].strip()}
        for o in options
        if o["value"].strip()
        and normalize(o["text"]) not in ("--select--", "<--select-->", "select")
    ]
    if not taluks:
        raise RuntimeError("No taluk options found after the district was selected")
    return taluks


async def open_a1_report(page):
    await wait_for_portal_window()

    log("OPENING PMAY-G REPORTS PAGE")
    await page.goto(REPORTS_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await settle(page, 3)
    if await detect_page_error(page):
        raise RuntimeError(await detect_page_error(page))

    link = page.locator("a:visible:has-text('Houses completed in a financial year')").first
    await link.wait_for(state="visible", timeout=20000)
    await link.click(timeout=20000)
    await settle(page, 4)
    if await detect_page_error(page):
        raise RuntimeError(await detect_page_error(page))
    log(f"A.1 REPORT PAGE OPENED: {page.url}")


async def open_year_state(page, year):
    await open_a1_report(page)
    await stable(page, lambda: select_filter(page, "year", year))
    await stable(page, lambda: select_filter(page, "scheme", "PRADHAN MANTRI AWAAS", exact=False))
    await stable(page, lambda: select_filter(page, "state", STATE_NAME))


async def list_districts(page, year):
    await open_year_state(page, year)
    return await stable(page, lambda: get_option_names(page, "district"))


async def prepare_year(page, year, district):
    await open_year_state(page, year)
    await stable(page, lambda: select_filter(page, "district", district))
    return await stable(page, lambda: get_taluk_list(page))


async def submit_report(page):
    candidates = page.locator(
        "button:visible, input[type='submit']:visible, input[type='button']:visible"
    )
    for index in range(await candidates.count()):
        element = candidates.nth(index)
        if await element.evaluate("el => el.tagName") == "INPUT":
            text = await element.get_attribute("value") or ""
        else:
            text = await element.inner_text()
        if "submit" in normalize(text):
            await element.click(timeout=20000)
            await settle(page, 4)
            error = await detect_page_error(page)
            if error:
                raise RuntimeError(error)
            return
    raise RuntimeError("Submit button not found")


# ============================================================
# 5. READ AND CHECK THE A.1 TABLE
# ============================================================

def flatten_columns(table):
    """Turn multi-row headers into single names and make duplicates unique."""
    names, seen = [], {}
    for col in table.columns:
        parts = col if isinstance(col, tuple) else (col,)
        text = re.sub(r"\s+", " ", " ".join(
            str(p) for p in parts if "unnamed" not in str(p).lower()
        )).strip()
        if text in seen:
            seen[text] += 1
            text = f"{text} ({seen[text]})"
        else:
            seen[text] = 0
        names.append(text)
    table = table.copy()
    table.columns = names
    return table


async def read_a1_table(page, taluk):
    """Return (dataframe, number_of_candidate_tables), or (None, 0) if no table is shown."""
    selected = await page.locator(
        "select[id='ctl00_ContentPlaceHolder1_ddlBlock'] option:checked"
    ).inner_text()
    if normalize(selected) != normalize(taluk):
        raise RuntimeError(f"Page shows taluk '{selected}', expected '{taluk}'")

    try:
        tables = pd.read_html(StringIO(await page.content()), flavor="lxml")
    except ValueError:
        return None, 0

    candidates = []
    for table in tables:
        table = flatten_columns(table)
        if any("panchayat" in c.lower() for c in table.columns):
            candidates.append(table)

    if not candidates:
        return None, 0
    return max(candidates, key=len), len(candidates)


def check_totals(df):
    """Sum the panchayat rows of the total-houses column and compare with the Total row."""
    name_col = next((c for c in df.columns if "panchayat" in c.lower()), None)
    total_col = next((c for c in df.columns if "total houses" in c.lower()), None)
    if name_col is None or total_col is None:
        return False, "panchayat or total column not found"

    names = df[name_col].astype(str).str.strip().str.lower()
    total_rows = df[names == "total"]
    body_rows = df[~names.isin(["total", "nan", ""])]

    if total_rows.empty:
        return False, f"{len(body_rows)} panchayats, no Total row"

    total = pd.to_numeric(total_rows[total_col], errors="coerce").iloc[0]
    if pd.isna(total):
        return False, "Total cell is empty"

    body = pd.to_numeric(body_rows[total_col], errors="coerce").fillna(0)
    if abs(body.sum() - total) < 0.5:
        return True, f"totals match ({len(body_rows)} panchayats, total {int(total)})"
    return False, f"panchayats sum {int(body.sum())} vs Total {int(total)}"


# ============================================================
# 6. PROCESS ONE TALUK
# ============================================================

async def process_taluk(page, year, district, taluk, taluk_value, attempt):
    log("=" * 65)
    log(f"PROCESSING: {year} | {district} | {taluk}")

    taluk_filter = await find_filter(page, "taluk")
    await taluk_filter.select_option(value=taluk_value)
    await settle(page, 2)
    await submit_report(page)

    df, n_tables = await read_a1_table(page, taluk)

    if df is None:
        body = await page_body(page)
        if any(phrase in body for phrase in NO_DATA_PHRASES):
            record(year, district, taluk, "NO_DATA", attempts=attempt,
                   message="portal shows Data Not Found")
            log(f"NO_DATA: {year} | {district} | {taluk}")
            return "NO_DATA"
        raise RuntimeError("A.1 table not found and no 'Data Not Found' message appeared")

    target_dir = OUTPUT_DIR / safe_name(district) / safe_name(year)
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / f"{safe_name(taluk)}.xlsx"
    temporary = target_dir / f"{safe_name(taluk)}.tmp.xlsx"
    df.to_excel(temporary, index=False)
    temporary.replace(target)

    ok, message = check_totals(df)
    if n_tables > 1:
        message += f" | {n_tables} tables on page, largest used"
    status = "DOWNLOADED" if ok else "MISMATCH"

    record(year, district, taluk, status, file_path=target, rows=len(df),
           attempts=attempt, message=message)
    log(f"{status}: {year} | {district} | {taluk} | {message}")
    return status


# ============================================================
# 7. MAIN
# ============================================================

async def retry(page, label, action):
    """Run action(attempt) up to MAX_RETRIES times. Returns None if every attempt fails."""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return await action(attempt)
        except PROGRAMMING_ERRORS:
            raise
        except Exception as exc:
            log(f"FAILED: {label} | attempt {attempt}/{MAX_RETRIES} | {exc!r}")
            await save_screenshot(page, f"{label}_attempt_{attempt}")
            if attempt < MAX_RETRIES:
                await asyncio.sleep(5 * attempt)
    return None


def output_exists(path):
    """True if the file exists and opens as a workbook, so the unit can be skipped."""
    path = Path(path)
    if not path.exists() or path.stat().st_size < 500:
        return False
    try:
        pd.read_excel(path, header=None, nrows=1)
        return True
    except Exception:
        return False


async def main():
    MANIFEST.update(load_manifest())
    counts = {"DOWNLOADED": 0, "MISMATCH": 0, "NO_DATA": 0, "FAILED": 0, "SKIPPED": 0}

    log("=" * 70)
    log(f"PMAY-G A1 RUN STARTED | YEARS: {YEARS}")
    log(f"DISTRICT FILTER: {ONLY_DISTRICTS or 'ALL'}")
    log("=" * 70)

    wanted = {normalize(d) for d in ONLY_DISTRICTS} if ONLY_DISTRICTS else None

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=HEADLESS, slow_mo=SLOW_MO)
        context = await browser.new_context()
        page = await context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)
        page.on("dialog", on_dialog)

        for year in YEARS:
            log(f"\n{'=' * 70}\nFINANCIAL YEAR: {year}\n{'=' * 70}")

            districts = await retry(page, f"{year}_district_list",
                                    lambda a, y=year: list_districts(page, y))
            if not districts:
                log(f"SKIPPING YEAR {year}: district list unavailable")
                continue
            if wanted:
                districts = [d for d in districts if normalize(d) in wanted]
            log(f"DISTRICTS: {len(districts)}")

            for district in districts:
                log(f"\n--- {year} | DISTRICT: {district} ---")

                taluks = await retry(
                    page, f"{year}_{safe_name(district)}_init",
                    lambda a, y=year, d=district: prepare_year(page, y, d),
                )
                if not taluks:
                    counts["FAILED"] += 1
                    log(f"SKIPPING DISTRICT {district} for {year}")
                    continue
                log(f"TALUKS ({len(taluks)}): {[t['name'] for t in taluks]}")

                for item in taluks:
                    taluk = item["name"]

                    new_path = OUTPUT_DIR / safe_name(district) / safe_name(year) / f"{safe_name(taluk)}.xlsx"
                    old_path = OUTPUT_DIR / safe_name(year) / f"{safe_name(taluk)}.xlsx"
                    found = next((p for p in (new_path, old_path) if output_exists(p)), None)
                    if found is not None:
                        record(year, district, taluk, "DOWNLOADED", file_path=found,
                               message="found on disk")
                        counts["SKIPPED"] += 1
                        log(f"FILE ALREADY ON DISK, SKIPPED: {year} | {district} | {taluk}")
                        continue

                    if already_done(year, district, taluk):
                        counts["SKIPPED"] += 1
                        continue

                    value = item["value"]
                    for attempt in range(1, MAX_RETRIES + 1):
                        try:
                            if attempt > 1:
                                fresh = await prepare_year(page, year, district)
                                value = next(
                                    t["value"] for t in fresh
                                    if normalize(t["name"]) == normalize(taluk)
                                )
                            status = await process_taluk(
                                page, year, district, taluk, value, attempt
                            )
                            counts[status] += 1
                            break
                        except PROGRAMMING_ERRORS:
                            raise
                        except Exception as exc:
                            log(f"FAILED: {year} | {district} | {taluk} | "
                                f"attempt {attempt}/{MAX_RETRIES} | {exc!r}")
                            await save_screenshot(
                                page, f"{year}_{safe_name(district)}_{taluk}_attempt_{attempt}"
                            )
                            record(year, district, taluk, "FAILED",
                                   attempts=attempt, message=repr(exc))
                            if attempt < MAX_RETRIES:
                                await asyncio.sleep(5 * attempt)
                    else:
                        counts["FAILED"] += 1
                        log(f"FINAL FAILURE: {year} | {district} | {taluk}")

                    await asyncio.sleep(1)

        await context.close()
        await browser.close()

    log("=" * 70)
    log("PMAY-G A1 RUN FINISHED")
    for key, value in counts.items():
        log(f"{key}: {value}")
    log(f"MANIFEST: {MANIFEST_FILE}")
    log(f"OUTPUT: {OUTPUT_DIR}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Saved files and the manifest are preserved; rerun to resume.")