"""
PMAY-G B.3 automation: 'High level financial progress report'.
Block-wise utilisation of funds (SC, ST, Minority, Others, Total; Rs lakhs),
one workbook per district per year.
Output: B3_Funds/<year>/<district>.xlsx
"""
import json
import asyncio
import csv
import re
import time
from datetime import datetime
from io import StringIO
from pathlib import Path

import pandas as pd
from playwright.async_api import async_playwright, TimeoutError as PWTimeout


# ================= CONFIG =================
B3_PAGE_URL = "https://report.pmayg.dord.gov.in/netiay/FinancialProgressReport/Report_HighLevel_FinancialProgress.aspx"
REPORTS_PAGE_URL = "https://report.pmayg.dord.gov.in/netiay/newreport.aspx"
CATEGORY_TEXT = "B. Financial Progress Reports"
B3_LINK_TEXT = "High level financial progress report"

YEARS = [
    "2017-2018", "2018-2019", "2019-2020", "2020-2021", "2021-2022",
    "2022-2023", "2023-2024", "2024-2025", "2025-2026",
    "2026-2027",   # in progress: figures change until the year ends
]
SCHEME_PREFIX = "PRADHAN MANTRI AWAAS"
STATE_NAME = "KARNATAKA"
DISTRICT_FILTER = None          # e.g. ["BAGALKOTE"] for a test run

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
OUTPUT_DIR = BASE_DIR / "B3_Funds"
LOG_DIR = OUTPUT_DIR / "logs"
SCREENSHOT_DIR = OUTPUT_DIR / "screenshots"
MANIFEST_FILE = LOG_DIR / "b3_manifest.csv"

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
HEADLESS = False

SUBMIT_SEL = "input:visible[value*='Submit' i], button:visible:has-text('Submit')"
AMOUNT_COLS = ["SC", "ST", "Minority", "Others", "Total"]
AMOUNT_KEYS = [c.lower() for c in AMOUNT_COLS]
TABLE_KEYS = ["#sno", "block name"] + AMOUNT_KEYS
TABLE_COLUMNS = ["SNo", "Block Name"] + AMOUNT_COLS
MANIFEST_FIELDS = ["year", "district", "status", "file_path", "rows",
                   "attempts", "message", "updated_at"]
PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)
PORTAL_DOWN_START_HOUR = 0      # portal offline 12 AM to 4 AM
PORTAL_DOWN_END_HOUR = 4

for folder in (OUTPUT_DIR, LOG_DIR, SCREENSHOT_DIR):
    folder.mkdir(parents=True, exist_ok=True)

MANIFEST = {}


# ================= HELPERS =================

def log(msg):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S} | {msg}"
    print(line)
    with open(LOG_DIR / "b3_automation.log", "a", encoding="utf-8") as f:
        f.write(line + "\n")


def norm(s):
    return re.sub(r"\s+", " ", str(s).strip().lower())


def safe(s):
    return re.sub(r'[<>:"/\\|?*]', "_", str(s)).strip().rstrip(".")


def clean_cell(value):
    if isinstance(value, str):
        return re.sub(r"\s+", " ", value.replace("\xa0", " ")).strip()
    return value


async def on_dialog(dialog):
    log(f"PORTAL DIALOG: {dialog.message}")
    await dialog.accept()


async def wait_for_portal_window():
    while PORTAL_DOWN_START_HOUR <= datetime.now().hour < PORTAL_DOWN_END_HOUR:
        now = datetime.now()
        back_at = now.replace(hour=PORTAL_DOWN_END_HOUR, minute=0, second=0, microsecond=0)
        wait_s = (back_at - now).total_seconds()
        log(f"PORTAL OFFLINE 12-4 AM; PAUSING {int(wait_s // 60)} MIN")
        await asyncio.sleep(min(wait_s + 5, 600))


async def settle(page, seconds=2):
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
        return
    with open(MANIFEST_FILE, newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            MANIFEST[(r["year"], norm(r["district"]))] = r


def record(year, district, status, path="", rows=0, attempts=0, message=""):
    MANIFEST[(year, norm(district))] = {
        "year": year, "district": district, "status": status,
        "file_path": str(path), "rows": str(rows), "attempts": str(attempts),
        "message": str(message)[:300],
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    with open(MANIFEST_FILE, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=MANIFEST_FIELDS)
        w.writeheader()
        w.writerows(MANIFEST.values())


def already_done(year, district):
    row = MANIFEST.get((year, norm(district)))
    if not row:
        return False
    if row["status"] == "NO_DATA":
        return True
    return row["status"] in ("DOWNLOADED", "MISMATCH") and Path(row["file_path"]).exists()


def output_exists(path):
    path = Path(path)
    if not path.exists() or path.stat().st_size < 500:
        return False
    try:
        pd.read_excel(path, header=None, nrows=1)
        return True
    except Exception:
        return False


def write_summary():
    """Year-by-status counts: shows which years the portal actually returned data for."""
    if not MANIFEST_FILE.exists():
        return
    m = pd.read_csv(MANIFEST_FILE, dtype=str, encoding="utf-8-sig")
    table = pd.crosstab(m["year"], m["status"])
    table.to_csv(LOG_DIR / "b3_availability_by_year.csv")
    log("AVAILABILITY BY YEAR:\n" + table.to_string())


# ================= DROPDOWNS =================

INSPECT_JS = """() => Array.from(document.querySelectorAll('select')).map((s, i) => ({
    index: i,
    id: s.id || '',
    name: s.name || '',
    options: Array.from(s.options).map(o => o.textContent.trim())
        .filter(t => t && !/select/i.test(t)).slice(0, 40),
}))"""







async def real_options(loc):
    opts = await loc.locator("option").evaluate_all(
        "os => os.map(o => ({value: o.value, text: o.textContent.trim()}))")
    return [o for o in opts if o["value"].strip()
            and norm(o["text"]) not in ("<--select-->", "--select--", "select")]


def find_filters(meta):
    """Recognise each dropdown by its option text. Returns whichever ones exist."""
    found = {"year": None, "scheme": None, "state": None, "district": None}
    for m in meta:
        opts = m["options"]
        if found["year"] is None and any(re.fullmatch(r"\d{4}-\d{4}", o) for o in opts):
            found["year"] = m
        elif found["scheme"] is None and any(norm(o).startswith(norm(SCHEME_PREFIX)) for o in opts):
            found["scheme"] = m
        elif found["state"] is None and any(norm(o) == norm(STATE_NAME) for o in opts):
            found["state"] = m
    if found["state"]:
        after = [m for m in meta if m["index"] > found["state"]["index"]]
        found["district"] = after[0] if after else None
    return found


async def wait_for_select(page, key, timeout_s=40):
    """Wait for one dropdown to appear. Logs what is on the page if it never does."""
    for _ in range(timeout_s):
        meta = await page.evaluate(INSPECT_JS)
        m = find_filters(meta).get(key)
        if m is not None:
            return m
        await asyncio.sleep(1)
    for m in await page.evaluate(INSPECT_JS):
        log(f"SELECT SEEN: index {m['index']} | id '{m['id']}' | options {m['options'][:3]}")
    await shot(page, f"b3_missing_{key}")
    raise RuntimeError(f"{key} dropdown not found at {page.url}")


async def pick(page, key, wanted, prefix=False):
    m = await wait_for_select(page, key)
    loc = page.locator("select").nth(m["index"])
    w = norm(wanted)

    opts = []
    for _ in range(20):                      # options can fill in after a postback
        opts = await real_options(loc)
        if opts:
            break
        await asyncio.sleep(1)

    match = next(
        (o for o in opts
         if (norm(o["text"]).startswith(w) if prefix else norm(o["text"]) == w)),
        None,
    )
    if match is None:
        raise RuntimeError(f"'{wanted}' not in {key}: {[o['text'] for o in opts][:12]}")
    await loc.select_option(value=match["value"])
    await settle(page, 2)
    log(f"SELECTED {key}: {match['text']}")


async def open_b3(page):
    await wait_for_portal_window()
    await page.goto(B3_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await settle(page, 2)
    log(f"B.3 PAGE OPEN: {page.url}")


async def prepare_year(page, year):
    """Open B.3, set year, scheme and state, and return the district names."""
    await open_b3(page)
    await pick(page, "year", year)
    await pick(page, "scheme", SCHEME_PREFIX, prefix=True)
    await pick(page, "state", STATE_NAME)

    m = await wait_for_select(page, "district")
    loc = page.locator("select").nth(m["index"])
    names = []
    for _ in range(30):                      # district list loads after the state postback
        names = [o["text"] for o in await real_options(loc)]
        if names:
            break
        await asyncio.sleep(1)
    if not names:
        raise RuntimeError(f"no districts listed for {year}")
    log(f"DISTRICTS for {year}: {len(names)}")
    return names


# ================= NAVIGATION =================







# ================= RESULT AND TABLE =================

ROW_COUNT_JS = """() => Array.from(document.querySelectorAll('tr')).filter(tr => {
    const cells = tr.querySelectorAll('td');
    return cells.length >= 6 && /^\\d+$/.test(cells[0].textContent.trim());
}).length"""


async def wait_result(page):
    """True when block rows appear; False when the portal says Data Not Found."""
    for _ in range(60):
        body = (await page.locator("body").inner_text()).lower()
        if "data not found" in body:
            return False
        if await page.evaluate(ROW_COUNT_JS) >= 1:
            return True
        await asyncio.sleep(1)
    await shot(page, "b3_result_timeout")
    raise RuntimeError("block rows did not appear after Submit")


ALL_TABLES_JS = """() => Array.from(document.querySelectorAll('table')).map(t =>
    Array.from(t.querySelectorAll('tr')).map(tr =>
        Array.from(tr.querySelectorAll('th, td')).map(c =>
            (c.innerText || c.textContent || '').replace(/\\s+/g, ' ').trim())))"""


def to_num(text):
    """Return the cell as a float, or None if it is not a number."""
    try:
        return float(str(text).replace(",", "").strip())
    except ValueError:
        return None


def read_grid(tables):
    """tables: every <table> on the live page, as rows of cell text."""
    rows = [row for table in tables for row in table]

    hdr = next((r for r, cells in enumerate(rows)
                if any(norm(v) == "block name" for v in cells)), None)
    if hdr is None:
        raise RuntimeError(f"no 'Block Name' header in {len(rows)} rows on the page")

    body, totals = [], None
    for cells in rows[hdr + 1:]:
        label = " ".join(norm(c) for c in cells[:2])
        is_total = "total" in label.split() and not cells[0].strip().isdigit()
        nums = [n for n in (to_num(c) for c in cells) if n is not None]

        if is_total:
            if totals is None:
                if len(nums) < 5:
                    raise RuntimeError(f"Total row has {len(nums)} numbers: {cells}")
                totals = nums[-5:]
            continue

        sno = cells[0].strip() if cells else ""
        if not sno.isdigit():
            continue
        if len(nums) < 6:
            raise RuntimeError(f"block row has {len(nums)} numbers: {cells}")
        body.append([sno, cells[1].strip(), *nums[-5:]])

    if totals is None:
        raise RuntimeError(f"Total row not found after header (page has {len(rows)} rows)")
    if not body:
        raise RuntimeError("header found but no numbered block rows")
    return pd.DataFrame(body, columns=TABLE_COLUMNS), totals


def check_b3(df, totals):
    """Block sums must equal the Total row, and SC+ST+Minority+Others must equal Total per block."""
    d = df.copy()
    d[AMOUNT_COLS] = d[AMOUNT_COLS].apply(pd.to_numeric, errors="coerce")
    if d[AMOUNT_COLS].fillna(0).abs().to_numpy().sum() == 0:
        return None, "all values zero", 0

    t = {c: pd.to_numeric(v, errors="coerce") for c, v in zip(AMOUNT_COLS, totals)}
    problems = []
    for c in AMOUNT_COLS:
        s = d[c].fillna(0).sum()
        if pd.isna(t[c]):
            problems.append(f"{c} Total missing")
        elif abs(s - t[c]) > 0.05:
            problems.append(f"{c}: blocks sum {s:.4f} vs Total {t[c]:.4f}")

    row_diff = (d[["SC", "ST", "Minority", "Others"]].fillna(0).sum(axis=1)
                - d["Total"].fillna(0)).abs()
    bad = int((row_diff > 0.05).sum())
    if bad:
        problems.append(f"{bad} blocks where components do not add to Total")

    if problems:
        return False, "; ".join(problems), len(d)
    return True, "block sums match Total row; components add to Total", len(d)


# ================= ONE DISTRICT =================

async def run_district(page, year, district):
    await pick(page, "district", district)
    await page.locator(SUBMIT_SEL).first.click(timeout=20000)
    await settle(page, 2)

    if not await wait_result(page):
        return "NO_DATA", "", 0, "portal shows Data Not Found"
    await settle(page, 2)

    tables = await page.evaluate(ALL_TABLES_JS)
    raw_path = LOG_DIR / "raw" / f"{safe(year)}_{safe(district)}.json"
    raw_path.parent.mkdir(parents=True, exist_ok=True)
    raw_path.write_text(json.dumps(tables, ensure_ascii=False, indent=1), encoding="utf-8")

    df, totals = read_grid(tables)
    ok, message, rows = check_b3(df, totals)
    if ok is None:
        return "NO_DATA", "", 0, message

    out = pd.concat(
        [df, pd.DataFrame([[None, "Total", *totals]], columns=TABLE_COLUMNS)],
        ignore_index=True,
    )
    dest = OUTPUT_DIR / safe(year) / f"{safe(district)}.xlsx"
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(dest.stem + ".part.xlsx")
    out.to_excel(tmp, index=False)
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


# ================= MAIN =================

async def main():
    load_manifest()
    counts = {"DOWNLOADED": 0, "MISMATCH": 0, "NO_DATA": 0, "FAILED": 0, "SKIPPED": 0}
    wanted = {norm(d) for d in DISTRICT_FILTER} if DISTRICT_FILTER else None
    log("=" * 70)
    log(f"B.3 RUN STARTED | {YEARS[0]} to {YEARS[-1]} | district level")
    log("=" * 70)

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=HEADLESS, slow_mo=150)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)
        page.on("dialog", on_dialog)

        for year in YEARS:
            log(f"\n=== FINANCIAL YEAR {year} ===")
            districts = await retry_call(f"{year} setup", prepare_year, page, year)
            if not districts:
                log(f"SKIPPING {year}: district list unavailable")
                continue

            for district in districts:
                if wanted and norm(district) not in wanted:
                    continue
                out = OUTPUT_DIR / safe(year) / f"{safe(district)}.xlsx"
                if output_exists(out) or already_done(year, district):
                    counts["SKIPPED"] += 1
                    continue

                result, attempt = None, 0
                for attempt in range(1, MAX_RETRIES + 1):
                    try:
                        if attempt > 1:
                            await prepare_year(page, year)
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
                else:
                    status, path, rows, message = result

                record(year, district, status, path, rows, attempt, message)
                counts[status] += 1
                log(f"{status}: {year} | {district} | {rows} rows | {message}")

        await context.close()
        await browser.close()

    write_summary()
    log("=" * 70)
    log("B.3 RUN FINISHED")
    for key, value in counts.items():
        log(f"{key}: {value}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Files and manifest are saved; rerun to resume.")