"""
PMAY-G C.2 automation: 'Category-wise houses sanctioned and completed'.
Block-wise registration, sanction and completion by social category, one workbook
per district per year.
Output: C2_Category_Progress/<year>/<district>.xlsx
"""

import asyncio
import csv
import json
import re
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from playwright.async_api import async_playwright, TimeoutError as PWTimeout


# ================= CONFIG =================
REPORTS_PAGE_URL = "https://report.pmayg.dord.gov.in/netiay/newreport.aspx"
CATEGORY_TEXT = "C. Social Progress Reports"
C2_LINK_TEXT = "Category-wise houses sanctioned and completed"

YEARS = [
    "2017-2018", "2018-2019", "2019-2020", "2020-2021", "2021-2022",
    "2022-2023", "2023-2024", "2024-2025", "2025-2026",
    "2026-2027",   # in progress
]
SCHEME_PREFIX = "PRADHAN MANTRI AWAAS"
STATE_NAME = "KARNATAKA"
DISTRICT_FILTER = None          # e.g. ["BAGALKOTE"] for a test run

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
OUTPUT_DIR = BASE_DIR / "C2_Category_Progress"
LOG_DIR = OUTPUT_DIR / "logs"
RAW_DIR = LOG_DIR / "raw"
SCREENSHOT_DIR = OUTPUT_DIR / "screenshots"
MANIFEST_FILE = LOG_DIR / "c2_manifest.csv"

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
HEADLESS = False
PORTAL_DOWN_START_HOUR = 0      # portal offline 12 AM to 4 AM
PORTAL_DOWN_END_HOUR = 4

SUBMIT_SEL = "input:visible[value*='Submit' i], button:visible:has-text('Submit')"
PROGRAMMING_ERRORS = (NameError, TypeError, AttributeError, ImportError, SyntaxError)
MANIFEST_FIELDS = ["year", "district", "status", "file_path", "rows",
                   "attempts", "message", "updated_at"]

# Value columns after #SNo and Block Name, in the order shown on the portal.
COLUMNS = [
    "Target fixed by Blocks",
    "Registered",
    "Registered ST", "Registered SC", "Registered Minorities", "Registered PH", "Registered Others",
    "Sanctions Made",
    "Sanction ST", "Sanction SC", "Sanction Minorities", "Sanction PH", "Sanction Others",
    "Completed",
    "Completed ST", "Completed SC", "Completed Minorities", "Completed PH", "Completed Others",
]
N_VALUES = len(COLUMNS)  # 19

# (parent index, additive child indices). Minorities (index 4, 10, 16) is excluded
# because it overlaps the other categories.
GROUPS = [
    ("Registered", 1, (2, 3, 5, 6)),
    ("Sanction", 7, (8, 9, 11, 12)),
    ("Completed", 13, (14, 15, 17, 18)),
]

for folder in (OUTPUT_DIR, LOG_DIR, RAW_DIR, SCREENSHOT_DIR):
    folder.mkdir(parents=True, exist_ok=True)

MANIFEST = {}


# ================= HELPERS =================

def log(msg):
    line = f"{datetime.now():%Y-%m-%d %H:%M:%S} | {msg}"
    print(line)
    with open(LOG_DIR / "c2_automation.log", "a", encoding="utf-8") as f:
        f.write(line + "\n")


def norm(s):
    return re.sub(r"\s+", " ", str(s).strip().lower())


def safe(s):
    return re.sub(r'[<>:"/\\|?*]', "_", str(s)).strip().rstrip(".")


def to_num(text):
    try:
        return float(str(text).replace(",", "").strip())
    except ValueError:
        return None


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
    for _ in range(timeout_s):
        meta = await page.evaluate(INSPECT_JS)
        m = find_filters(meta).get(key)
        if m is not None:
            return m
        await asyncio.sleep(1)
    for m in await page.evaluate(INSPECT_JS):
        log(f"SELECT SEEN: index {m['index']} | id '{m['id']}' | options {m['options'][:3]}")
    await shot(page, f"c2_missing_{key}")
    raise RuntimeError(f"{key} dropdown not found at {page.url}")


async def pick(page, key, wanted, prefix=False):
    m = await wait_for_select(page, key)
    loc = page.locator("select").nth(m["index"])
    w = norm(wanted)
    opts = []
    for _ in range(20):
        opts = await real_options(loc)
        if opts:
            break
        await asyncio.sleep(1)
    match = next((o for o in opts
                  if (norm(o["text"]).startswith(w) if prefix else norm(o["text"]) == w)), None)
    if match is None:
        raise RuntimeError(f"'{wanted}' not in {key}: {[o['text'] for o in opts][:12]}")
    await loc.select_option(value=match["value"])
    await settle(page, 2)
    log(f"SELECTED {key}: {match['text']}")


# ================= NAVIGATION =================

async def open_c2(page):
    await wait_for_portal_window()
    await page.goto(REPORTS_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await settle(page)
    link = page.locator(f"a:visible:has-text('{C2_LINK_TEXT}')")
    if await link.count() == 0:
        log("C.2 LINK HIDDEN; OPENING CATEGORY C")
        await page.get_by_text(CATEGORY_TEXT).first.click(timeout=20000)
        await settle(page, 1)
        link = page.locator(f"a:visible:has-text('{C2_LINK_TEXT}')")
    await link.first.click(timeout=20000)
    await settle(page, 2)
    log(f"C.2 PAGE OPEN: {page.url}")


async def prepare_year(page, year):
    """Open C.2, set year, scheme and state, and return the district names."""
    await open_c2(page)
    await pick(page, "year", year)
    await pick(page, "scheme", SCHEME_PREFIX, prefix=True)
    await pick(page, "state", STATE_NAME)
    m = await wait_for_select(page, "district")
    loc = page.locator("select").nth(m["index"])
    names = []
    for _ in range(30):
        names = [o["text"] for o in await real_options(loc)]
        if names:
            break
        await asyncio.sleep(1)
    if not names:
        raise RuntimeError(f"no districts listed for {year}")
    log(f"DISTRICTS for {year}: {len(names)}")
    return names


# ================= RESULT AND DOWNLOAD =================

DOWNLOAD_XLS_SEL = ("button:visible:has-text('Download Excel'), "
                    "input:visible[value*='Download Excel' i], "
                    "a:visible:has-text('Download Excel')")


async def wait_result(page):
    for _ in range(60):
        body = (await page.locator("body").inner_text()).lower()
        if "data not found" in body:
            return False
        if "block name" in body and await page.locator(DOWNLOAD_XLS_SEL).count() > 0:
            return True
        await asyncio.sleep(1)
    await shot(page, "c2_result_timeout")
    raise RuntimeError("results did not appear after Submit")


async def download_excel(page, folder, stem):
    async with page.expect_download(timeout=60000) as info:
        await page.locator(DOWNLOAD_XLS_SEL).first.click(timeout=20000)
    dl = await info.value
    suffix = Path(dl.suggested_filename).suffix or ".xlsx"
    path = folder / f"{stem}{suffix}"
    await dl.save_as(str(path))
    log(f"DOWNLOADED FILE: {dl.suggested_filename} -> {path.name}")
    return path


from io import StringIO


def load_raw(path):
    """Load the downloaded report as a raw grid with no header, whatever format the
    portal sent. Portals often save an HTML table with a .xls name, which pandas
    cannot open as Excel."""
    head = path.read_bytes()[:512].lstrip().lower()
    if head.startswith(b"pk"):                    # real .xlsx (zip container)
        return pd.read_excel(path, header=None, dtype=object)
    if head.startswith(b"\xd0\xcf\x11\xe0"):      # real legacy .xls (needs xlrd)
        return pd.read_excel(path, header=None, dtype=object, engine="xlrd")

    # HTML table saved as .xls
    text = path.read_text(encoding="utf-8", errors="replace")
    tables = pd.read_html(StringIO(text), header=None)
    for t in tables:
        if any(norm(v) == "block name" for v in t.astype(str).to_numpy().ravel()):
            return t.astype(object)
    raise RuntimeError(
        f"no table with 'Block Name' in {path.name}; found {len(tables)} tables")


def read_grid_excel(path):
    """Read the portal's download: #SNo, Block Name, then 19 value columns."""
    raw = load_raw(path)
    body, totals = [], None

    for row in raw.itertuples(index=False):
        cells = ["" if pd.isna(x) else str(x).strip() for x in row]
        sno = re.sub(r"\.0$", "", cells[0]) if cells else ""
        name = cells[1] if len(cells) > 1 else ""
        values = [x for x in (to_num(c) for c in cells[2:]) if x is not None]

        if norm(name) == "total" or norm(sno) == "total":
            if totals is None and len(values) == N_VALUES:
                totals = values
            continue
        if not sno.isdigit():
            continue
        if len(values) != N_VALUES:
            raise RuntimeError(
                f"block row has {len(values)} numbers, expected {N_VALUES}: {cells}")
        body.append([sno, name, *values])

    if totals is None or not body:
        preview = raw.head(15).to_string()
        raise RuntimeError(
            f"could not parse {path.name}: blocks={len(body)}, total_found={totals is not None}\n"
            f"{preview}")
    return pd.DataFrame(body, columns=["SNo", "Block Name", *COLUMNS]), totals


def check_c2(df, totals):
    """Two checks:
    1. Each column's block sum equals its Total.
    2. Per row, ST + SC + PH + Others equals the group total (Minorities excluded).
    Both checks include the Total row."""
    vals = df.iloc[:, 2:].astype(float)
    if vals.abs().to_numpy().sum() == 0:
        return None, "all values zero", 0

    problems = []

    for i, name in enumerate(COLUMNS):
        s = vals.iloc[:, i].sum()
        if abs(s - totals[i]) > 0.05:
            problems.append(f"{name}: blocks {s:g} vs Total {totals[i]:g}")

    labelled = list(zip(df["Block Name"], vals.to_numpy().tolist()))
    labelled.append(("Total", totals))
    bad_rows = []
    for label, row in labelled:
        for group, parent, parts in GROUPS:
            diff = sum(row[p] for p in parts) - row[parent]
            if abs(diff) > 0.5:
                bad_rows.append(f"{label} {group} ({diff:+g})")
    if bad_rows:
        problems.append(f"{len(bad_rows)} rows where ST+SC+PH+Others != group total: "
                        + "; ".join(bad_rows[:4]))

    if problems:
        return False, " | ".join(problems), len(df)
    return True, "column totals match; ST+SC+PH+Others = group totals on every row", len(df)


# ================= ONE DISTRICT =================

async def run_district(page, year, district):
    await pick(page, "district", district)
    await page.locator(SUBMIT_SEL).first.click(timeout=20000)
    await settle(page, 2)

    if not await wait_result(page):
        return "NO_DATA", "", 0, "portal shows Data Not Found"
    await settle(page, 2)

    xls_path = await download_excel(page, RAW_DIR, f"{safe(year)}_{safe(district)}")
    df, totals = read_grid_excel(xls_path)
    ok, message, rows = check_c2(df, totals)
    if ok is None:
        return "NO_DATA", "", 0, message

    out = pd.concat(
        [df, pd.DataFrame([["", "Total", *totals]], columns=df.columns)],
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
    log(f"C.2 RUN STARTED | {YEARS[0]} to {YEARS[-1]} | district level")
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

    log("=" * 70)
    log("C.2 RUN FINISHED")
    for key, value in counts.items():
        log(f"{key}: {value}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Files and manifest are saved; rerun to resume.")