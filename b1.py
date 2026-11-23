"""
PMAY-G B.1: 'Annual target and allocation report', one file per district per year.

The portal publishes this report from 2024-25 onward. Earlier years return
no data for every district, so they are excluded.
Output: B1_Allocation/<year>/<district>.xlsx
Values: Target Set By District is a count; District Allocation is in Rs lakhs.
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
B1_PAGE_URL = "https://report.pmayg.dord.gov.in/netiay/FinancialProgressReport/Allocation_PhaseWiseReport.aspx"
CATEGORY_TEXT = "B. Financial Progress Reports"   # used if the direct address fails
B1_LINK_TEXT = "Annual target and allocation"

YEARS = ["2024-2025", "2025-2026", "2026-2027"]  # report has no data before 2024-25
SCHEME_PREFIX = "PRADHAN MANTRI AWAAS"
STATE_NAME = "KARNATAKA"
DISTRICT_FILTER = None                   # set to None for all districts

BASE_DIR = Path(r"C:\Users\Shashank\Desktop\pmayg_downloads")
OUTPUT_DIR = BASE_DIR / "B1_Allocation"
LOG_DIR = OUTPUT_DIR / "logs"
SCREENSHOT_DIR = OUTPUT_DIR / "screenshots"
MANIFEST_FILE = LOG_DIR / "b1_manifest.csv"

MAX_RETRIES = 3
PAGE_TIMEOUT = 45000
DOWNLOAD_TIMEOUT = 120000
HEADLESS = False

SUBMIT_SEL = "input:visible[value*='Submit' i], button:visible:has-text('Submit')"
EXCEL_ICON_SEL = (
    "a:has(i.fa-file-excel), a:has(img[src*='excel' i]), "
    "a[title*='excel' i], a[aria-label*='excel' i], "
    "input[src*='excel' i], img[src*='excel' i]"
)
DOWNLOAD_SEL = (
    f"{EXCEL_ICON_SEL}, "
    "a:visible:has-text('Download Excel'), button:visible:has-text('Download Excel'), "
    "input:visible[value*='Download Excel' i]"
)
TABLE_COLUMNS = ["#SNo", "Block Name", "Target Set By District", "District Allocation"]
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
    with open(LOG_DIR / "b1_automation.log", "a", encoding="utf-8") as f:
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
}


async def inspect_selects(page):
    return await page.evaluate(INSPECT_JS)


def match_by_content(meta, key):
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
    found = {}
    used = set()
    for key, hints in ID_HINTS.items():
        for m in meta:
            ident = f"{m['id']} {m['name']}".lower()
            if m["index"] not in used and any(h in ident for h in hints):
                found[key] = m
                used.add(m["index"])
                break

    for key in ("year", "scheme", "state"):
        if key not in found:
            m = match_by_content(meta, key)
            if m is not None and m["index"] not in used:
                found[key] = m
                used.add(m["index"])

    if "state" in found and "district" not in found:
        after = [m for m in meta if m["index"] > found["state"]["index"] and m["index"] not in used]
        if after:
            found["district"] = after[0]
    return found


def locator_for(page, m):
    if m["id"]:
        return page.locator(f"select[id='{m['id']}']")
    if m["name"]:
        return page.locator(f"select[name='{m['name']}']")
    return page.locator("select").nth(m["index"])


async def wait_for_filters(page):
    meta = []
    for _ in range(30):
        meta = await inspect_selects(page)
        found = locate_filters(meta)
        if {"year", "scheme", "state"} <= found.keys():
            log("FILTERS FOUND: " + ", ".join(
                f"{k}=index {v['index']} ({v['id'] or v['name'] or 'no id'})"
                for k, v in found.items()))
            return
        await asyncio.sleep(1)

    for m in meta:
        log(f"SELECT SEEN: index {m['index']} | id '{m['id']}' | "
            f"options {m['options'][:3]}")
    await shot(page, "b1_filters_missing")
    raise RuntimeError(f"B.1 dropdowns not found. Address: {page.url}")


# ================= NAVIGATION AND FILTERS =================

async def open_b1(page):
    """Open B.1 at the direct address. If that does not show the filters, use the menu."""
    await wait_for_portal_window()

    if B1_PAGE_URL:
        await page.goto(B1_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
        await settle(page, 2)
        if await page.locator("select:visible").count() >= 3:
            log(f"B.1 PAGE OPEN (direct): {page.url}")
            return
        log("DIRECT ADDRESS DID NOT SHOW THE FILTERS; USING THE MENU")

    await page.goto(REPORTS_PAGE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await settle(page)
    link = page.locator(f"a:visible:has-text('{B1_LINK_TEXT}')")
    if await link.count() == 0:
        log("B.1 LINK HIDDEN; OPENING CATEGORY B")
        await page.get_by_text(CATEGORY_TEXT).first.click(timeout=20000)
        await settle(page, 1)
        link = page.locator(f"a:visible:has-text('{B1_LINK_TEXT}')")
    await link.first.click(timeout=20000)
    await settle(page, 2)
    log(f"B.1 PAGE OPEN (menu): {page.url}")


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
            raise RuntimeError(f"{key} is locked at '{current}', expected '{wanted}'")
        log(f"{key.upper()} LOCKED AT: {current}")
        return

    opts = await real_options(loc)
    match = next(
        (o for o in opts if (norm(o["text"]).startswith(w) if prefix else norm(o["text"]) == w)),
        None,
    )
    if match is None:
        raise RuntimeError(f"'{wanted}' not in {key}. Options: {[o['text'] for o in opts][:12]}")
    await loc.select_option(value=match["value"])
    await settle(page, 2)
    log(f"SELECTED {key}: {match['text']}")


async def set_filters(page, year, district=None):
    await open_b1(page)
    await wait_for_filters(page)
    await pick(page, "year", year)
    await pick(page, "scheme", SCHEME_PREFIX, prefix=True)
    await pick(page, "state", STATE_NAME)
    if district:
        await pick(page, "district", district)


async def list_districts(page, year):
    await set_filters(page, year)
    found = locate_filters(await inspect_selects(page))
    if "district" not in found:
        raise RuntimeError("district dropdown not found after selecting the state")
    names = [o["text"] for o in await real_options(locator_for(page, found["district"]))]
    if not names:
        raise RuntimeError("no districts listed")
    return names


# ================= RESULT, DOWNLOAD, VALIDATION =================

async def log_download_candidates(page):
    """Log the page's download-looking elements, so the right selector can be found."""
    found = await page.evaluate("""() => Array.from(document.querySelectorAll('a, button, input, img'))
        .filter(el => /excel|xls|download/i.test(el.outerHTML))
        .slice(0, 6).map(el => el.outerHTML.slice(0, 200))""")
    for html in found:
        log(f"DOWNLOAD CANDIDATE: {html}")


async def wait_result(page):
    """True when the B.1 table has loaded with numbers, False when the portal says Data Not Found."""
    total_row = (
        page.locator("tr")
        .filter(has=page.locator("td", has_text=re.compile(r"^\s*Total\s*$")))
        .filter(has_text=re.compile(r"\d"))
    )
    for _ in range(40):
        body = (await page.locator("body").inner_text()).lower()
        if "data not found" in body:
            return False
        if await total_row.count() > 0 and await page.locator(DOWNLOAD_SEL).count() > 0:
            return True
        await asyncio.sleep(1)
    await shot(page, "b1_result_timeout")
    await log_download_candidates(page)
    raise RuntimeError("result table or download button did not appear after Submit")


ROW_COUNT_JS = """() => Array.from(document.querySelectorAll('tr')).filter(tr => {
    const cells = tr.querySelectorAll('td');
    return cells.length >= 4 && /^\\d+$/.test(cells[0].textContent.trim());
}).length"""


async def wait_for_block_rows(page, timeout_s=90):
    """Wait until the grid shows numbered block rows, not just the title."""
    for _ in range(timeout_s):
        if await page.evaluate(ROW_COUNT_JS) >= 1:
            return
        await asyncio.sleep(1)
    await shot(page, "b1_grid_empty")
    raise RuntimeError("block rows did not appear in the grid before export")

async def export_via_click(page):
    """Trigger the Excel export by clicking the link element directly.
    A mouse click at its position can land on a panel that covers it."""
    button = page.locator(DOWNLOAD_SEL).first
    await button.scroll_into_view_if_needed()

    postbacks = []

    def on_response(resp):
        if resp.request.method == "POST" and "Allocation" in resp.url:
            postbacks.append(resp)

    page.on("response", on_response)
    download_task = asyncio.ensure_future(
        page.wait_for_event("download", timeout=DOWNLOAD_TIMEOUT)
    )
    try:
        await button.evaluate("el => el.click()")
        log("EXPORT TRIGGERED (direct element click)")

        seen = 0
        for _ in range(DOWNLOAD_TIMEOUT // 1000):
            if download_task.done() and download_task.exception() is None:
                dl = download_task.result()
                failure = await dl.failure()
                if failure:
                    raise RuntimeError(f"download failed: {failure}")
                return Path(await dl.path()).read_bytes(), "download"

            while seen < len(postbacks):
                resp = postbacks[seen]
                seen += 1
                try:
                    body = await resp.body()
                except Exception:
                    continue
                log(f"POSTBACK: status {resp.status} | {len(body):,} bytes | "
                    f"has Total: {b'Total' in body}")
                if b"Total" in body:
                    return body, "postback"
            await asyncio.sleep(1)
    finally:
        page.remove_listener("response", on_response)
        download_task.cancel()

    raise RuntimeError("export was triggered but no file or data table came back")

    def on_response(resp):
        if resp.request.method == "POST" and "Allocation" in resp.url:
            postbacks.append(resp)

    page.on("response", on_response)
    download_task = asyncio.ensure_future(
        page.wait_for_event("download", timeout=DOWNLOAD_TIMEOUT)
    )
    try:
        await page.mouse.click(cx, cy)
        for _ in range(DOWNLOAD_TIMEOUT // 1000):
            if download_task.done() and download_task.exception() is None:
                dl = download_task.result()
                failure = await dl.failure()
                if failure:
                    raise RuntimeError(f"download failed: {failure}")
                return Path(await dl.path()).read_bytes(), "download"

            for resp in list(postbacks):
                try:
                    body = await resp.body()
                except Exception:
                    continue
                has_rows = re.search(rb"<td[^>]*>\s*1\s*</td>", body) is not None
                if b"Total" in body and has_rows:
                    log(f"POSTBACK RESPONSE: {resp.status} | "
                        f"{resp.headers.get('content-type', '-')} | {len(body):,} bytes")
                    return body, "postback"
            await asyncio.sleep(1)
    finally:
        page.remove_listener("response", on_response)
        download_task.cancel()

    raise RuntimeError("neither a download nor a postback with block rows arrived after the click")


async def download_bytes(page):
    """Wait for the grid to fill, click the Excel icon, and return the export's bytes."""
    await wait_for_block_rows(page)
    await settle(page, 2)
    body, source = await export_via_click(page)
    log(f"EXPORT SOURCE: {source} | {len(body):,} bytes")
    return body


def describe_tables(tables):
    """Log each table's size and first rows, so the file's structure is visible."""
    for i, t in enumerate(tables[:5]):
        log(f"TABLE {i}: shape {t.shape}")
        for row in t.head(6).itertuples(index=False):
            log(f"TABLE {i} ROW: {[v for v in row if str(v) not in ('nan', '')]}")


def to_table(raw):
    """Turn the portal's download (real Excel or HTML table) into a DataFrame with named columns."""
    if raw.startswith(ZIP_MAGIC):
        tables = [pd.read_excel(BytesIO(raw), header=None, engine="openpyxl")]
    elif raw.startswith(OLE_MAGIC):
        tables = [pd.read_excel(BytesIO(raw), header=None, engine="xlrd")]
    else:
        html = raw.decode("utf-8", errors="ignore")
        try:
            tables = pd.read_html(StringIO(html), header=None, flavor="lxml")
        except ValueError:
            raise RuntimeError("download is neither an Excel file nor an HTML table")

    cleaned = [
        t.apply(lambda col: col.map(clean_cell)).dropna(axis=1, how="all")
        for t in tables
    ]
    describe_tables(cleaned)

    candidates = [
        t for t in cleaned
        if any(str(v).strip().lower() == "total" for v in t.values.ravel())
    ]
    if not candidates:
        raise RuntimeError("no table with a Total row found; see the TABLE lines in the log")

    df = max(candidates, key=len).copy()
    if df.shape[1] != len(TABLE_COLUMNS):
        raise RuntimeError(
            f"Total table has {df.shape[1]} columns, expected {len(TABLE_COLUMNS)}; "
            "see the TABLE lines in the log"
        )
    df.columns = TABLE_COLUMNS
    return df


def check_b1(df):
    """Sum block rows and compare with the Total row for targets and allocation."""
    numeric = pd.to_numeric(df[["Target Set By District", "District Allocation"]].stack(),
                            errors="coerce")
    if numeric.fillna(0).abs().sum() == 0:
        return None, "all targets and allocations are zero", 0
    names = df["Block Name"].astype(str).str.strip().str.lower()
    totals = df[names == "total"]
    body = df[~names.isin(["total", "nan", ""])]
    if totals.empty:
        return False, "no Total row", len(body)

    ok, parts = True, []
    for col, label in (("Target Set By District", "targets"),
                       ("District Allocation", "allocation")):
        total = pd.to_numeric(totals[col], errors="coerce").dropna()
        if total.empty:
            return False, f"{label} total missing", len(body)
        t = float(total.iloc[0])
        s = float(pd.to_numeric(body[col], errors="coerce").fillna(0).sum())
        if abs(s - t) < 0.5:
            parts.append(f"{label} match ({t:g})")
        else:
            ok = False
            parts.append(f"{label} sum {s:g} vs Total {t:g}")
    return ok, "; ".join(parts), len(body)


# ================= ONE DISTRICT =================

async def grid_bytes(page):
    """Read the table drawn on screen. The Excel export copies a print panel that is
    often empty, while the on-screen table holds the same rows."""
    await wait_for_block_rows(page)
    await settle(page, 2)
    html = await page.content()
    log(f"ON-SCREEN TABLE CAPTURED: {len(html):,} characters")
    return html.encode("utf-8")


async def run_district(page, year, district):
    await set_filters(page, year, district)
    await page.locator(SUBMIT_SEL).first.click(timeout=20000)
    await settle(page, 2)

    if not await wait_result(page):
        return "NO_DATA", "", 0, "portal shows Data Not Found"

    raw = await grid_bytes(page)
    raw_path = LOG_DIR / "raw_downloads" / f"{safe(year)}_{safe(district)}.html"
    raw_path.parent.mkdir(parents=True, exist_ok=True)
    raw_path.write_bytes(raw)
    log(f"RAW PAGE SAVED: {raw_path}")

    df = to_table(raw)
    ok, message, rows = check_b1(df)
    if ok is None:
        return "NO_DATA", "", 0, message

    dest = OUTPUT_DIR / safe(year) / f"{safe(district)}.xlsx"
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_name(dest.stem + ".part.xlsx")
    df.to_excel(tmp, index=False)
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
    log(f"B.1 RUN STARTED | years {YEARS} | district level")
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
    log("B.1 RUN FINISHED")
    for key, value in counts.items():
        log(f"{key}: {value}")
    log(f"MANIFEST: {MANIFEST_FILE}")
    log("=" * 70)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        log("INTERRUPTED. Files and manifest are saved; rerun to resume.")