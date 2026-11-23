"""
PMAY-G A.3 automation: 'Gap in entry of Targets', one file per district per year.

The district view lists every block with its panchayat count and target-entry
gap, so one download per district is enough.
Output: A3_Targets/<year>/<district>.xlsx
"""

import asyncio
import csv
import re
import time
from datetime import datetime
from io import BytesIO, StringIO
from pathlib import Path

import pandas as pd
from playwright.async_api import async_playwright, TimeoutError as PWTimeout


# ================= CONFIG =================
REPORTS_PAGE_URL = "https://report.pmayg.dord.gov.in/netiay/newreport.aspx"
A3_PAGE_URL = ""                                # optional direct address of the A.3 page
CATEGORY_TEXT = "A. Physical Progress Reports"  # opened if the A.3 link is hidden
A3_LINK_TEXT = "Gap in entry of Targets"
A3_HEADER_TEXT = "A.3 Gap in entry of Targets"

YEARS = [
    "2017-2018", "2018-2019", "2019-2020", "2020-2021", "2021-2022",
    "2022-2023", "2023-2024", "2024-2025", "2025-2026",
    "2026-2027",                                # in progress
]
SCHEME_PREFIX = "PRADHAN MANTRI AWAAS"
STATE_NAME = "KARNATAKA"
DISTRICT_FILTER = None                          # None = all; e.g. ["BAGALKOTE"] to test

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
OUTPUT_DIR = BASE_DIR / "A3_Targets"
LOG_DIR = OUTPUT_DIR / "logs"
SCREENSHOT_DIR = OUTPUT_DIR / "screenshots"
MANIFEST_FILE = LOG_DIR / "a3_manifest.csv"

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
DOWNLOAD_TIMEOUT = 120000
HEADLESS = False

SUBMIT_SEL = "input:visible[value*='Submit' i], button:visible:has-text('Submit')"
DOWNLOAD_SEL = (
    "a:visible:has-text('Download Excel'), button:visible:has-text('Download Excel'), "
    "input:visible[value*='Download Excel' i]"
)
ZIP_MAGIC = b"PK\x03\x04"
OLE_MAGIC = b"\xD0\xCF\x11\xE0"
PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)
MANIFEST_FIELDS = ["year", "district", "status", "file_path", "rows",
                   "attempts", "message", "updated_at"]

for folder in (OUTPUT_DIR, LOG_DIR, SCREENSHOT_DIR):
    folder.mkdir(parents=True, exist_ok=True)


# ================= HELPERS =================

def log(msg):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S} | {msg}"
    print(line)
    with open(LOG_DIR / "a3_automation.log", "a", encoding="utf-8") as f:
        f.write(line + "\n")


def norm(s):
    return re.sub(r"\s+", " ", str(s).strip().lower())


def safe(s):
    return re.sub(r'[<>:"/\\|?*]', "_", str(s)).strip().rstrip(".")


async def on_dialog(dialog):
    log(f"PORTAL DIALOG: {dialog.message}")
    await dialog.accept()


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


async def settle(page, seconds=2):
    """Wait for navigation and ASP.NET postbacks."""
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


async def shot(page, name):
    try:
        path = SCREENSHOT_DIR / f"{safe(name)}_{int(time.time())}.png"
        await page.screenshot(path=str(path), full_page=True)
        log(f"SCREENSHOT: {path}")
    except Exception as exc:
        log(f"SCREENSHOT FAILED: {exc}")


# ================= MANIFEST (RESUME) =================

def load_manifest():
    if not MANIFEST_FILE.exists():
        return {}
    with open(MANIFEST_FILE, newline="", encoding="utf-8-sig") as f:
        return {(r["year"], norm(r["district"])): r for r in csv.DictReader(f)}


def record(manifest, year, district, status, path="", rows=0, attempts=0, message=""):
    manifest[(year, norm(district))] = {
        "year": year, "district": district, "status": status,
        "file_path": str(path), "rows": str(rows), "attempts": str(attempts),
        "message": str(message)[:300],
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    with open(MANIFEST_FILE, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=MANIFEST_FIELDS)
        w.writeheader()
        w.writerows(manifest.values())


def already_done(manifest, year, district):
    row = manifest.get((year, norm(district)))
    if not row:
        return False
    if row["status"] == "NO_DATA":
        return True
    return row["status"] in ("DOWNLOADED", "MISMATCH") and Path(row["file_path"]).exists()


# ================= FINDING THE DROPDOWNS =================

INSPECT_JS = """() => Array.from(document.querySelectorAll('select')).map((s, i) => ({
    index: i,
    id: s.id || '',
    name: s.name || '',
    disabled: s.disabled,
    options: Array.from(s.options).map(o => o.textContent.trim())
        .filter(t => t && !/select/i.test(t)).slice(0, 40),
}))"""

ID_HINTS = {
    "year": ["finyear", "year"],
    "scheme": ["scheme"],
    "state": ["state"],
    "district": ["district"],
    "block": ["block", "taluk"],
}


async def inspect_selects(page):
    return await page.evaluate(INSPECT_JS)


def match_by_content(meta, key):
    """Fallback: recognise the dropdown from its option text."""
    for m in meta:
        opts = m["options"]
        if key == "year" and any(re.fullmatch(r"\d{4}-\d{4}", o) for o in opts):
            return m
        if key == "scheme" and any(norm(o).startswith(norm(SCHEME_PREFIX)) for o in opts):
            return m
        if key == "state" and any(norm(o) == norm(STATE_NAME) for o in opts):
            return m
    return None


def locate_filters(meta):
    """Return {key: metadata} for year, scheme, state, district and block."""
    found = {}
    for key, hints in ID_HINTS.items():
        for m in meta:
            ident = f"{m['id']} {m['name']}".lower()
            if any(h in ident for h in hints) and m["index"] not in [v["index"] for v in found.values()]:
                found[key] = m
                break

    for key in ("year", "scheme", "state"):
        if key not in found:
            m = match_by_content(meta, key)
            if m is not None and m["index"] not in [v["index"] for v in found.values()]:
                found[key] = m

    # District and block usually follow the state dropdown in page order.
    if "state" in found:
        after = [m for m in meta if m["index"] > found["state"]["index"]]
        if "district" not in found and after:
            found["district"] = after[0]
        if "block" not in found and len(after) > 1:
            found["block"] = after[1]
    return found


def locator_for(page, m):
    if m["id"]:
        return page.locator(f"select[id='{m['id']}']")
    if m["name"]:
        return page.locator(f"select[name='{m['name']}']")
    return page.locator("select").nth(m["index"])


async def wait_for_filters(page):
    """Wait until year, scheme and state dropdowns exist. Logs everything it sees if not."""
    meta = []
    for _ in range(30):
        meta = await inspect_selects(page)
        found = locate_filters(meta)
        if {"year", "scheme", "state"} <= found.keys():
            log("FILTERS FOUND: " + ", ".join(
                f"{k}=index {v['index']} ({v['id'] or v['name'] or 'no id'})" for k, v in found.items()))
            return
        await asyncio.sleep(1)

    for m in meta:
        log(f"SELECT SEEN: index {m['index']} | id '{m['id']}' | name '{m['name']}' | "
            f"options {m['options'][:3]}")
    await shot(page, "a3_filters_missing")
    raise RuntimeError(f"A.3 year/scheme/state dropdowns not found. Address: {page.url}")


# ================= NAVIGATION AND FILTERS =================

async def open_a3(page):
    await wait_for_portal_window()

    if A3_PAGE_URL:
        await page.goto(A3_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    else:
        await page.goto(REPORTS_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
        await settle(page)
        link = page.locator(f"a:visible:has-text('{A3_LINK_TEXT}')")
        if await link.count() == 0:
            log("A.3 LINK HIDDEN; OPENING CATEGORY A")
            await page.get_by_text(CATEGORY_TEXT).first.click(timeout=20000)
            await settle(page, 1)
            link = page.locator(f"a:visible:has-text('{A3_LINK_TEXT}')")
        await link.first.click(timeout=20000)
    await settle(page, 2)

    try:
        await page.get_by_text(A3_HEADER_TEXT).first.wait_for(state="visible", timeout=30000)
    except PWTimeout:
        await shot(page, "a3_header_missing")
        raise RuntimeError(f"A.3 page did not open. Current address: {page.url}")
    log(f"A.3 PAGE OPEN: {page.url}")


async def real_options(loc):
    opts = await loc.locator("option").evaluate_all(
        "os => os.map(o => ({value: o.value, text: o.textContent.trim()}))"
    )
    return [o for o in opts
            if o["value"].strip() and norm(o["text"]) not in ("<--select-->", "--select--", "select")]


async def pick(page, key, wanted, prefix=False):
    meta = await inspect_selects(page)
    found = locate_filters(meta)
    if key not in found:
        raise RuntimeError(f"{key} dropdown not found on the page")
    loc = locator_for(page, found[key])
    w = norm(wanted)

    if found[key]["disabled"]:
        current = await loc.evaluate(
            "s => s.options[s.selectedIndex] ? s.options[s.selectedIndex].textContent.trim() : ''"
        )
        if not norm(current).startswith(w):
            raise RuntimeError(f"{key} dropdown is locked at '{current}', expected '{wanted}'")
        log(f"{key.upper()} LOCKED AT: {current}")
        return

    opts = await real_options(loc)
    match = next(
        (o for o in opts if (norm(o["text"]).startswith(w) if prefix else norm(o["text"]) == w)),
        None,
    )
    if match is None:
        raise RuntimeError(
            f"'{wanted}' not in {key} dropdown. Options: {[o['text'] for o in opts][:12]}"
        )
    await loc.select_option(value=match["value"])
    await settle(page, 2)
    log(f"SELECTED {key}: {match['text']}")


async def set_filters(page, year, district=None):
    await open_a3(page)
    await wait_for_filters(page)
    await pick(page, "year", year)
    await pick(page, "scheme", SCHEME_PREFIX, prefix=True)
    await pick(page, "state", STATE_NAME)
    if district:
        await pick(page, "district", district)


async def list_districts(page, year):
    await set_filters(page, year)
    meta = await inspect_selects(page)
    found = locate_filters(meta)
    if "district" not in found:
        raise RuntimeError("district dropdown not found after selecting the state")
    opts = await real_options(locator_for(page, found["district"]))
    names = [o["text"] for o in opts]
    if not names:
        raise RuntimeError("no districts listed")
    return names


# ================= RESULT, DOWNLOAD, VALIDATION =================

async def wait_result(page):
    """True when the table has loaded, False when the portal says Data Not Found."""
    for _ in range(40):
        body = (await page.locator("body").inner_text()).lower()
        if "data not found" in body:
            return False
        if "target yet to be entered" in body and await page.locator(DOWNLOAD_SEL).count() > 0:
            return True
        await asyncio.sleep(1)
    await shot(page, "a3_result_timeout")
    raise RuntimeError("result table did not appear after Submit")


async def download_bytes(page):
    async with page.expect_download(timeout=DOWNLOAD_TIMEOUT) as info:
        await page.locator(DOWNLOAD_SEL).first.click()
    dl = await info.value
    failure = await dl.failure()
    if failure:
        raise RuntimeError(f"download failed: {failure}")
    return Path(await dl.path()).read_bytes()


def clean_cell(value):
    """Collapse line breaks and non-breaking spaces so header text matches reliably."""
    if isinstance(value, str):
        return re.sub(r"\s+", " ", value.replace("\xa0", " ")).strip()
    return value


def preview_tables(tables):
    """Log the first cells of each table, so an unexpected layout is visible in the log."""
    for i, table in enumerate(tables[:3]):
        cells = [str(v) for v in table.values.ravel() if str(v) not in ("nan", "")][:12]
        log(f"TABLE {i} CELLS: {cells}")


DISTRICT_TABLE_COLUMNS = [
    "#SNo", "Block Name", "Total no. of Panchayats",
    "Target has been entered", "Target yet to be entered",
]


def to_xlsx(raw):
    """Return (xlsx_bytes, pandas_engine). Converts the portal's HTML 'Excel' table if needed."""
    if raw.startswith(ZIP_MAGIC):
        return raw, "openpyxl"
    if raw.startswith(OLE_MAGIC):
        return raw, "xlrd"

    html = raw.decode("utf-8", errors="ignore")
    try:
        tables = pd.read_html(StringIO(html), header=None, flavor="lxml")
    except ValueError:
        raise RuntimeError("download is neither an Excel file nor an HTML table")

    cleaned = [t.apply(lambda col: col.map(clean_cell)) for t in tables]
    log(f"TABLE SHAPES (after dropping empty columns): "
        f"{[t.dropna(axis=1, how='all').shape for t in cleaned]}")

    candidates = []
    for t in cleaned:
        t = t.dropna(axis=1, how="all")
        has_total = any(str(v).strip().lower() == "total" for v in t.values.ravel())
        if has_total and t.shape[1] == len(DISTRICT_TABLE_COLUMNS):
            candidates.append(t)

    if not candidates:
        preview_tables(cleaned)
        raise RuntimeError("no 5-column table with a Total row found in the download")

    table = max(candidates, key=len).copy()
    table.columns = DISTRICT_TABLE_COLUMNS

    buf = BytesIO()
    table.to_excel(buf, index=False, engine="openpyxl")
    return buf.getvalue(), "openpyxl"


def check_a3(xlsx, engine):
    """Compare block rows with the Total row for panchayat count and target gap."""
    df = pd.read_excel(BytesIO(xlsx), header=None, engine=engine)

    hdr = next(
        (r for r in range(min(len(df), 15))
         if any("block name" in str(v).lower() for v in df.iloc[r])),
        None,
    )
    if hdr is None:
        return False, "Block Name header not found", 0

    cols = {}
    for c in range(df.shape[1]):
        h = str(df.iat[hdr, c]).lower()
        if "block name" in h:
            cols["name"] = c
        elif "yet to be entered" in h:
            cols["yet"] = c
        elif "total" in h and "panchayat" in h:
            cols["panch"] = c
    missing = [k for k in ("name", "yet", "panch") if k not in cols]
    if missing:
        return False, f"columns not found: {missing}", 0

    body, totals = [], {}
    for r in range(hdr + 1, len(df)):
        name = str(df.iat[r, cols["name"]]).strip().lower()
        if name in ("", "nan"):
            continue
        if name == "total":
            totals = {k: pd.to_numeric(df.iat[r, cols[k]], errors="coerce") for k in ("panch", "yet")}
        else:
            body.append(r)

    if not totals or any(pd.isna(v) for v in totals.values()):
        return False, "Total row missing or empty", len(body)

    ok, parts = True, []
    for key, label in (("panch", "panchayats"), ("yet", "yet to enter")):
        s = pd.to_numeric(df.iloc[body, cols[key]], errors="coerce").fillna(0).sum()
        if abs(s - totals[key]) < 0.5:
            parts.append(f"{label} match ({int(totals[key])})")
        else:
            ok = False
            parts.append(f"{label} sum {int(s)} vs Total {int(totals[key])}")
    return ok, "; ".join(parts), len(body)


# ================= ONE DISTRICT =================

async def run_district(page, year, district):
    await set_filters(page, year, district)
    await page.locator(SUBMIT_SEL).first.click(timeout=20000)
    await settle(page, 2)

    if not await wait_result(page):
        return "NO_DATA", "", 0, "portal shows Data Not Found"

    xlsx, engine = to_xlsx(await download_bytes(page))
    ok, message, rows = check_a3(xlsx, engine)

    dest = OUTPUT_DIR / safe(year) / f"{safe(district)}.xlsx"
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(dest.stem + ".part.xlsx")
    tmp.write_bytes(xlsx)
    tmp.replace(dest)
    return ("DOWNLOADED" if ok else "MISMATCH"), str(dest), rows, message


async def retry_call(label, fn, *args):
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return await fn(*args)
        except PROGRAMMING_ERRORS:
            raise
        except Exception as exc:
            log(f"FAILED {label} (attempt {attempt}/{MAX_RETRIES}): {exc!r}")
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


# ================= MAIN =================

async def main():
    manifest = load_manifest()
    counts = {"DOWNLOADED": 0, "MISMATCH": 0, "NO_DATA": 0, "FAILED": 0, "SKIPPED": 0}
    log("=" * 70)
    log(f"A.3 RUN STARTED | years {YEARS[0]} to {YEARS[-1]} | district level")
    log("=" * 70)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=HEADLESS, slow_mo=150)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)
        page.on("dialog", on_dialog)

        for year in YEARS:
            log(f"\n=== FINANCIAL YEAR {year} ===")
            districts = await retry_call(f"{year} districts", list_districts, page, year)
            if not districts:
                log(f"SKIPPING {year}: district list unavailable")
                continue
            if DISTRICT_FILTER:
                wanted = {norm(d) for d in DISTRICT_FILTER}
                districts = [d for d in districts if norm(d) in wanted]
            log(f"DISTRICTS: {len(districts)}")

            for district in districts:

                out = OUTPUT_DIR / safe(year) / f"{safe(district)}.xlsx"
                if output_exists(out):
                    counts["SKIPPED"] += 1
                    log(f"FILE ALREADY ON DISK, SKIPPED: {year} | {district}")
                    continue

                if already_done(manifest, year, district):
                    counts["SKIPPED"] += 1
                    continue

                result = None
                attempt = 0
                for attempt in range(1, MAX_RETRIES + 1):
                    try:
                        result = await run_district(page, year, district)
                        break
                    except PROGRAMMING_ERRORS:
                        raise
                    except Exception as exc:
                        log(f"FAILED {year} | {district} (attempt {attempt}/{MAX_RETRIES}): {exc!r}")
                        await shot(page, f"{year}_{district}_attempt{attempt}")
                        if attempt < MAX_RETRIES:
                            await asyncio.sleep(5 * attempt)

                if result is None:
                    status, path, rows, message = "FAILED", "", 0, "see log"
                    attempt = MAX_RETRIES
                else:
                    status, path, rows, message = result

                record(manifest, year, district, status, path, rows, attempt, message)
                counts[status] += 1
                log(f"{status}: {year} | {district} | {rows} rows | {message}")

        await context.close()
        await browser.close()

    log("=" * 70)
    log("A.3 RUN FINISHED")
    for key, value in counts.items():
        log(f"{key}: {value}")
    log(f"MANIFEST: {MANIFEST_FILE}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Files and manifest are saved; rerun to resume.")