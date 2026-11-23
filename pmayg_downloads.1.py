
import time
import re
import csv
from pathlib import Path
from playwright.sync_api import sync_playwright

# =====================================================
# CONFIGURATION
# =====================================================

URL = (
    "https://report.pmayg.dord.gov.in/netiay/"
    "PhysicalProgressReport/"
    "YearWsHsCompSchemePhaseWise_InterimRpt.aspx"
)

BASE = Path(
    r"C:\Users\Shashank\Desktop\pmayg_downloads"
)

YEARS = [
    "2018-2019"
]

# True  = Test one district and stop
# False = Download all districts
TEST = True

STATE_VALUE = "15"  # Karnataka

DOWNLOAD_TIMEOUT = 60000

# All report buttons identified from your website
REPORTS = [
    ("Download Phase 1 Report as Excel", "Phase_1"),
    ("Download Phase 2 Report as Excel", "Phase_2"),
    ("Download Cumulative Report as Excel", "Cumulative"),
    ("Download Phase 4 Report as Excel", "Phase_4"),
]

# =====================================================
# LOGGING
# =====================================================

def log(*args):
    print(
        time.strftime("%H:%M:%S"),
        *args,
        flush=True
    )


def safe_name(name):
    name = re.sub(r'[<>:"/\\|?*]', "_", name)
    return name.strip()


# =====================================================
# PAGE WAITING
# =====================================================

def settle(page, seconds=2.5):

    try:
        page.wait_for_load_state(
            "load",
            timeout=15000
        )
    except Exception:
        pass

    page.wait_for_timeout(
        int(seconds * 1000)
    )


# =====================================================
# SELECT FILTERS
# =====================================================

def pick(page, year):

    log("Selecting financial year:", year)

    page.get_by_label(
        "Select Financial Year"
    ).select_option(year)

    settle(page)

    log("Selecting scheme: PMAY-G")

    page.get_by_label(
        "Select Scheme"
    ).select_option("PMAYG")

    settle(page)

    log("Selecting state: Karnataka")

    page.get_by_label(
        "Select State"
    ).select_option(STATE_VALUE)

    settle(page, 3)

    log("Filters selected successfully")


# =====================================================
# GET DISTRICT LIST
# =====================================================

def get_districts(page):

    dropdown = page.get_by_label(
        "Select District"
    )

    districts = []

    options = dropdown.locator(
        "option"
    ).all()

    for option in options:

        code = option.get_attribute("value")

        name = option.inner_text().strip()

        if not code:
            continue

        if not code.isdigit():
            continue

        if len(code) < 4:
            continue

        districts.append(
            (code, safe_name(name.lower()))
        )

    return districts


# =====================================================
# SUBMIT DISTRICT
# =====================================================

def submit_district(page, code):

    page.get_by_label(
        "Select District"
    ).select_option(code)

    settle(page, 2)

    submit_button = page.get_by_role(
        "button",
        name=re.compile("Submit search criteria")
    )

    submit_button.click(timeout=30000)

    settle(page, 4)


# =====================================================
# DOWNLOAD ONE REPORT
# =====================================================

def download_report(
    page,
    folder,
    district,
    report_label,
    report_name
):

    # Create a separate folder for each report
    report_folder = folder / report_name

    report_folder.mkdir(
        parents=True,
        exist_ok=True
    )

    filename = (
        f"{district}_{report_name}.xls"
    )

    target = report_folder / filename

    # Avoid overwriting existing downloads
    if target.exists() and target.stat().st_size > 0:

        log("ALREADY DOWNLOADED:", target)

        return "EXISTS"

    log("Preparing:", report_name)

    # Locate exact Excel download link
    btn = page.locator(
        "a.btn-info-excel"
    ).filter(
        has=page.locator(
            f'[aria-label="{report_label}"]'
        )
    )

    # More direct fallback locator
    btn = page.locator(
        f'a.btn-info-excel[aria-label="{report_label}"]'
    )

    try:

        # Check if the button exists
        if btn.count() == 0:

            log("REPORT NOT AVAILABLE:", report_name)

            return "NOT_AVAILABLE"

        if not btn.is_visible():

            log("REPORT NOT VISIBLE:", report_name)

            return "NOT_VISIBLE"

        # Wait until the link is ready
        btn.wait_for(
            state="visible",
            timeout=15000
        )

        # Scroll into view
        btn.scroll_into_view_if_needed()

        page.wait_for_timeout(1000)

        # Print button HTML for debugging
        html = btn.evaluate(
            "(el) => el.outerHTML"
        )

        log("BUTTON HTML:", html)

        # Trigger download
        with page.expect_download(
            timeout=DOWNLOAD_TIMEOUT
        ) as download_info:

            # Force click to bypass overlay/actionability checks
            btn.click(
                force=True,
                timeout=20000
            )

        download = download_info.value

        # Use actual extension from website
        extension = (
            Path(
                download.suggested_filename
            ).suffix or ".xls"
        )

        target = report_folder / (
            f"{district}_{report_name}{extension}"
        )

        download.save_as(target)

        # Verify file
        if target.exists() and target.stat().st_size > 0:

            log("SUCCESSFULLY SAVED:", target)

            return "SUCCESS"

        else:

            log("DOWNLOAD FILE EMPTY:", target)

            return "EMPTY"

    except Exception as error:

        log(
            "DOWNLOAD FAILED:",
            district,
            report_name
        )

        log(
            "FULL ERROR:",
            repr(error)
        )

        # Capture error screenshot
        try:

            screenshot_path = (
                folder /
                f"{district}_{report_name}_ERROR.png"
            )

            page.screenshot(
                path=str(screenshot_path),
                full_page=True
            )

            log(
                "ERROR SCREENSHOT:",
                screenshot_path
            )

        except Exception as screenshot_error:

            log(
                "SCREENSHOT ERROR:",
                repr(screenshot_error)
            )

        return "FAILED"


# =====================================================
# MAIN DOWNLOADER
# =====================================================
async def on_dialog(dialog):
    log(f"PORTAL DIALOG ({dialog.type}): {dialog.message}")
    await dialog.accept()

def main():

    BASE.mkdir(
        parents=True,
        exist_ok=True
    )

    results = []

    with sync_playwright() as p:

        browser = p.chromium.launch(
            headless=False,
            slow_mo=200
        )

        context = browser.new_context(
            accept_downloads=True
        )

        page = context.new_page()

        page.set_default_timeout(30000)

        log("Opening PMAY-G website")

        page.goto(
            URL,
            timeout=120000
        )

        settle(page, 4)

        # =============================================
        # YEAR LOOP
        # =============================================

        for year in YEARS:

            log("=" * 60)

            log("PROCESSING YEAR:", year)

            year_folder = BASE / year

            year_folder.mkdir(
                parents=True,
                exist_ok=True
            )

            pick(page, year)

            districts = get_districts(page)

            log(
                "TOTAL DISTRICTS FOUND:",
                len(districts)
            )

            if not districts:

                log("ERROR: No districts found")

                continue

            # =========================================
            # DISTRICT LOOP
            # =========================================

            for index, (code, district) in enumerate(
                districts
            ):

                log("-" * 60)

                log(
                    f"DISTRICT {index + 1}/{len(districts)}:",
                    district
                )

                district_folder = (
                    year_folder / district
                )

                district_folder.mkdir(
                    parents=True,
                    exist_ok=True
                )

                try:

                    submit_district(
                        page,
                        code
                    )

                    # =================================
                    # REPORT LOOP
                    # =================================

                    for report_label, report_name in REPORTS:

                        status = download_report(
                            page,
                            district_folder,
                            district,
                            report_label,
                            report_name
                        )

                        results.append([
                            year,
                            district,
                            report_name,
                            status
                        ])

                        time.sleep(1)

                    log(
                        "DISTRICT COMPLETED:",
                        district
                    )

                except Exception as error:

                    log(
                        "DISTRICT ERROR:",
                        district,
                        repr(error)
                    )

                    results.append([
                        year,
                        district,
                        "ALL_REPORTS",
                        "DISTRICT_FAILED"
                    ])

                    # Reload page and restore filters
                    page.goto(
                        URL,
                        timeout=120000
                    )

                    settle(page, 3)

                    pick(page, year)

                # =====================================
                # TEST MODE
                # =====================================

                if TEST:

                    log("=" * 60)

                    log(
                        "TEST MODE FINISHED AFTER ONE DISTRICT"
                    )

                    break

                time.sleep(1)

            if TEST:
                break

        # =============================================
        # SAVE DOWNLOAD LOG
        # =============================================

        log("Saving download log")

        log_file = BASE / "download_log.csv"

        with open(
            log_file,
            "w",
            newline="",
            encoding="utf-8-sig"
        ) as file:

            writer = csv.writer(file)

            writer.writerow([
                "Financial_Year",
                "District",
                "Report",
                "Status"
            ])

            writer.writerows(results)

        log(
            "DOWNLOAD LOG SAVED:",
            log_file
        )

        context.close()

        browser.close()

    log("=" * 60)

    log("PROCESS FINISHED")

    log(
        "SUCCESSFUL DOWNLOADS:",
        sum(1 for r in results if r[3] == "SUCCESS")
    )

    log(
        "FAILED DOWNLOADS:",
        sum(1 for r in results if r[3] == "FAILED")
    )


# =====================================================
# RUN
# =====================================================

if __name__ == "__main__":

    main()
