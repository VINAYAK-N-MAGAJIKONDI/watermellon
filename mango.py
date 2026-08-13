import os
import re
import json
import time
import shutil
import csv
import tempfile
from pathlib import Path
from datetime import datetime

import requests
import xlwings as xw
from openpyxl import load_workbook
from pypdf import PdfReader

from playwright.sync_api import (
    Playwright,
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError,
)


# ============================================================
# CONFIGURATION
# ============================================================

BASE_URL = "https://watermelon-life-insurance.vercel.app"

APPLICATION_URL = f"{BASE_URL}/"
UNDERWRITING_URL = f"{BASE_URL}/underwriting"

OTP_API = f"{BASE_URL}/api/underwriting/{{quote_id}}/otp"
QUOTE_API = f"{BASE_URL}/api/quotes/{{quote_id}}"
POLICY_API = f"{BASE_URL}/api/policies/{{policy_number}}"

TEST_DATA_FILE = Path("test_data.xlsx")

TEST_DATA_CSV = Path("test_data.csv")

EXCEL_CALCULATOR = Path("Watermelon_Premium_Calculator.xlsx")

OUTPUT_DIR = Path("automation_output")
OUTPUT_DIR.mkdir(exist_ok=True)

HEADLESS = False

TIMEOUT = 20_000

TEST_DATA = {
    "Full Name": "Vinayak Magajikondi",
    "Date of Birth": "22-04-2004",
    "Mobile Number": "9620611246",
    "Email Address": "vinayakmagajikondi61@gmail.com",
    "Smoking Status": "No Smoking",
    "Annual Income": 1300000,
    "Occupation": "Self-Employed",
    "Pincode": "560056",
    "Employee of Watermelon Life": "true",
    "Life Cover": 50000000,
    "Policy Term": 30,
    "Premium Frequency": "Yearly",
}
# ============================================================
# HELPERS
# ============================================================

def normalize_money(value):
    """
    Converts values such as:

        ₹18,630
        ₹18,630 / Yearly
        18,630
        18630

    into integer 18630.
    """

    if value is None:
        return None

    if isinstance(value, (int, float)):
        return int(round(value))

    value = str(value)

    numbers = re.sub(r"[^\d.]", "", value)

    if not numbers:
        return None

    return int(round(float(numbers)))


def print_step(message):
    print()
    print("=" * 70)
    print(message)
    print("=" * 70)


def pass_test(message):
    print(f"[PASS] {message}")


def fail_test(message):
    print(f"[FAIL] {message}")


def info(message):
    print(f"[INFO] {message}")


# ============================================================
# TEST DATA
# ============================================================

def load_test_data():
    """
    Reads the first data row from test_data.xlsx.
    """

    if not TEST_DATA_FILE.exists():
        raise FileNotFoundError(
            f"Test data file not found: {TEST_DATA_FILE}"
        )

    wb = load_workbook(TEST_DATA_FILE, data_only=True)

    ws = wb.active

    headers = [
        cell.value
        for cell in ws[1]
    ]

    values = [
        cell.value
        for cell in ws[2]
    ]

    data = dict(zip(headers, values))

    wb.close()

    return data


def load_test_data_csv():
    """
    Reads the first data row from test_data.csv.
    """

    if not TEST_DATA_CSV.exists():
        raise FileNotFoundError(
            f"Test data CSV file not found: {TEST_DATA_CSV}"
        )

    with open(TEST_DATA_CSV, 'r', encoding='utf-8') as f:

        reader = csv.DictReader(f)

        first_row = next(reader, None)

        if first_row is None:
            raise RuntimeError(
                f"CSV file {TEST_DATA_CSV} is empty or has no data rows."
            )

        # Convert numeric strings to appropriate types
        data = {}

        for key, value in first_row.items():

            if value is None or value == "":
                data[key] = None

            # Try to convert to int
            elif key in [
                "Annual Income",
                "Life Cover",
                "Policy Term",
                "Mobile Number",
            ]:

                try:
                    data[key] = int(value)
                except ValueError:
                    data[key] = value

            # Boolean conversion
            elif key == "Employee of Watermelon Life":

                data[key] = str(value).lower() in ["true", "yes", "1"]

            else:
                data[key] = str(value)

        return data


# ============================================================
# EXCEL CALCULATOR
# ============================================================

def calculate_excel_premium(data, quote_id):
    """
    Uses Microsoft Excel through xlwings.

    Writes inputs into the Premium Calculator sheet,
    lets Excel calculate formulas, and reads column T.
    """

    print_step("EXCEL PREMIUM CALCULATION")

    if not EXCEL_CALCULATOR.exists():
        raise FileNotFoundError(
            f"Excel calculator not found: {EXCEL_CALCULATOR}"
        )

    # We make a temporary copy so the original calculator
    # is never modified.
    temp_file = OUTPUT_DIR / "calculator_runtime.xlsx"

    shutil.copy2(
        EXCEL_CALCULATOR,
        temp_file
    )

    app = None
    wb = None

    try:

        app = xw.App(
            visible=False,
            add_book=False
        )

        app.display_alerts = False

        wb = app.books.open(
            str(temp_file)
        )

        ws = wb.sheets["Premium Calculator"]

        # ----------------------------------------------------
        # Find an empty row
        # ----------------------------------------------------

        row = None

        for r in range(2, 202):

            quote_cell = ws.range(f"A{r}").value

            if quote_cell is None:
                row = r
                break

        if row is None:
            raise RuntimeError(
                "No empty row available in calculator."
            )

        info(f"Using calculator row: {row}")

        # ----------------------------------------------------
        # Write inputs
        # ----------------------------------------------------

        ws.range(f"A{row}").value = quote_id

        ws.range(f"B{row}").value = data["Full Name"]

        ws.range(f"C{row}").value = data["Date of Birth"]

        ws.range(f"E{row}").value = data["Smoking Status"]

        ws.range(f"F{row}").value = data["Life Cover"]

        ws.range(f"G{row}").value = data["Policy Term"]

        ws.range(f"H{row}").value = data["Premium Frequency"]

        ws.range(f"I{row}").value = data["Annual Income"]

        ws.range(f"J{row}").value = data["Occupation"]

        # ----------------------------------------------------
        # Ensure formulas exist in this row.
        #
        # The workbook already has formulas in the rows.
        # For robustness, copy formulas from row 2 if
        # this row doesn't have them.
        # ----------------------------------------------------

        formula_columns = [
            "D",
            "K",
            "L",
            "M",
            "N",
            "O",
            "P",
            "Q",
            "R",
            "S",
            "T",
        ]

        for column in formula_columns:

            cell = ws.range(f"{column}{row}")

            if cell.formula in (None, ""):

                source = ws.range(f"{column}2")

                source.api.Copy(
                    Destination=cell.api
                )

        # ----------------------------------------------------
        # Force Excel recalculation
        # ----------------------------------------------------

        info("Recalculating Excel workbook...")

        app.calculate()

        # Sometimes Excel needs a moment for formulas
        # involving TODAY()/DATEDIF().
        time.sleep(1)

        app.calculate()

        # ----------------------------------------------------
        # Read calculated values
        # ----------------------------------------------------

        calculated_age = ws.range(
            f"D{row}"
        ).value

        base_premium = ws.range(
            f"Q{row}"
        ).value

        discount_percent = ws.range(
            f"R{row}"
        ).value

        discount_amount = ws.range(
            f"S{row}"
        ).value

        premium = ws.range(
            f"T{row}"
        ).value

        info(f"Excel Age: {calculated_age}")
        info(f"Excel Base Premium: {base_premium}")
        info(f"Excel Discount: {discount_amount}")
        info(f"Excel Premium Per Payment: {premium}")

        if premium is None:
            raise RuntimeError(
                "Excel returned an empty Premium Per Payment."
            )

        premium = normalize_money(premium)

        # Save runtime workbook for debugging
        wb.save()

        return {
            "row": row,
            "age": calculated_age,
            "base_premium": normalize_money(base_premium),
            "discount_percent": discount_percent,
            "discount_amount": normalize_money(discount_amount),
            "premium": premium,
        }

    finally:

        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass

        if app is not None:
            try:
                app.quit()
            except Exception:
                pass


# ============================================================
# WATERMELON APPLICATION
# ============================================================

def fill_application(page, data):
    """
    Fills the Watermelon insurance application.
    """

    print_step("APPLYING FOR INSURANCE")

    page.goto(
        APPLICATION_URL,
        wait_until="domcontentloaded"
    )

    page.wait_for_load_state("networkidle")

    # --------------------------------------------------------
    # Basic details
    # --------------------------------------------------------

    page.get_by_role(
        "textbox",
        name="Full Name"
    ).fill(
        str(data["Full Name"])
    )

    page.get_by_role(
        "textbox",
        name="Date of Birth"
    ).fill(
        str(data["Date of Birth"])
    )

    page.get_by_role(
        "textbox",
        name="Mobile Number"
    ).fill(
        str(data["Mobile Number"])
    )

    page.get_by_role(
        "textbox",
        name="Email Address"
    ).fill(
        str(data["Email Address"])
    )

    # --------------------------------------------------------
    # Smoking
    # --------------------------------------------------------

    smoking = str(
        data["Smoking Status"]
    ).strip()

    if smoking.lower() in [
        "smoking",
        "yes",
        "smoker",
    ]:

        page.get_by_role(
            "button",
            name="Smoking"
        ).click()

    else:

        page.get_by_role(
            "button",
            name="No Smoking"
        ).click()

    # --------------------------------------------------------
    # Income
    # --------------------------------------------------------

    page.get_by_role(
        "textbox",
        name="Annual Income INR"
    ).fill(
        str(data["Annual Income"])
    )

    # --------------------------------------------------------
    # Occupation
    # --------------------------------------------------------

    occupation = str(
        data["Occupation"]
    )

    # Try select first
    try:

        page.get_by_label(
            "Occupation"
        ).select_option(
            label=occupation
        )

    except Exception:

        # Fallback for custom dropdown
        page.get_by_text(
            re.compile(
                rf"^{re.escape(occupation)}$"
            )
        ).click()

    # --------------------------------------------------------
    # Pincode
    # --------------------------------------------------------

    page.get_by_role(
        "textbox",
        name="Pincode"
    ).fill(
        str(data["Pincode"])
    )

    # --------------------------------------------------------
    # Employee of Watermelon
    # --------------------------------------------------------

    employee_value = str(
        data["Employee of Watermelon Life"]
    ).lower()

    try:

        page.get_by_label(
            "Employee of Watermelon Life"
        ).select_option(
            employee_value
        )

    except Exception:

        try:

            page.get_by_label(
                "Employee of Watermelon Life Insurance?"
            ).select_option(
                employee_value
            )

        except Exception:

            info(
                "Could not set employee dropdown. "
                "Keeping website default."
            )

    # --------------------------------------------------------
    # Check Premium
    # --------------------------------------------------------

    page.get_by_role(
        "button",
        name="Check Premium"
    ).click()

    page.wait_for_load_state(
        "networkidle"
    )


def select_plan(page, data):
    """
    Selects life cover / policy term / frequency.

    The exact controls can vary slightly depending on the
    application state, so we use several fallbacks.
    """

    print_step("SELECTING PLAN")

    # Life cover

    life_cover = str(
        int(data["Life Cover"])
    )

    try:

        page.get_by_label(
            re.compile(
                "Choose your Life Cover",
                re.I
            )
        ).select_option(
            life_cover
        )

    except Exception:

        try:

            page.locator(
                "select"
            ).nth(0).select_option(
                life_cover
            )

        except Exception as exc:

            raise RuntimeError(
                "Could not select Life Cover."
            ) from exc

    # Policy term

    policy_term = str(
        int(data["Policy Term"])
    )

    selects = page.locator("select")

    for i in range(selects.count()):

        try:

            select = selects.nth(i)

            options = select.locator(
                "option"
            ).all()

            option_values = [
                o.get_attribute("value")
                for o in options
            ]

            option_texts = [
                o.inner_text()
                for o in options
            ]

            if (
                policy_term in option_values
                or policy_term in option_texts
                or f"{policy_term} Years" in option_texts
            ):

                try:
                    select.select_option(
                        policy_term
                    )
                except Exception:
                    select.select_option(
                        label=f"{policy_term} Years"
                    )

                break

        except Exception:
            continue

    # Continue

    page.get_by_role(
        "button",
        name="Continue"
    ).click()

    page.wait_for_load_state(
        "networkidle"
    )


# ============================================================
# CAPTURE QUOTE
# ============================================================

def capture_quote(page, data):
    """
    Captures Quote ID and premium from the review page.
    """

    print_step("CAPTURING QUOTE")

    # Wait for quote summary
    page.wait_for_selector(
        ".quote-pill",
        timeout=TIMEOUT
    )

    quote_text = page.locator(
        ".quote-pill"
    ).inner_text()

    match = re.search(
        r"Quote ID:\s*([A-Z0-9_-]+)",
        quote_text
    )

    if not match:
        raise RuntimeError(
            f"Could not extract Quote ID from: {quote_text}"
        )

    quote_id = match.group(1)

    # Premium
    premium_text = page.locator(
        ".premium-summary strong"
    ).nth(1).inner_text()

    ui_premium = normalize_money(
        premium_text
    )

    info(f"Quote ID: {quote_id}")
    info(f"UI Premium: ₹{ui_premium:,}")

    # --------------------------------------------------------
    # PDF
    # --------------------------------------------------------

    pdf_path = OUTPUT_DIR / (
        f"{quote_id}_quote.pdf"
    )

    pdf_url = (
        f"{BASE_URL}/api/quotes/"
        f"{quote_id}/pdf"
    )

    response = requests.get(
        pdf_url,
        timeout=30
    )

    response.raise_for_status()

    pdf_path.write_bytes(
        response.content
    )

    info(f"Quote PDF saved: {pdf_path}")

    return {
        "quote_id": quote_id,
        "ui_premium": ui_premium,
        "pdf_path": pdf_path,
    }


# ============================================================
# PDF PREMIUM VALIDATION
# ============================================================

def extract_pdf_text(pdf_path):
    reader = PdfReader(
        str(pdf_path)
    )

    text = ""

    for page in reader.pages:

        page_text = page.extract_text()

        if page_text:
            text += page_text + "\n"

    return text


def extract_pdf_premium(pdf_path):
    text = extract_pdf_text(pdf_path)

    # Normalize all whitespace
    text = re.sub(r"\s+", " ", text).strip()

    # Specifically extract Installment Premium
    pattern = (
        r"Installment\s+Premium\s*"
        r"\(in\s+Rs\.\)\s*"
        r"Rs\.\s*([\d,]+)"
    )

    match = re.search(
        pattern,
        text,
        re.IGNORECASE
    )

    if match:
        premium = int(match.group(1).replace(",", ""))

        print(
            f"[INFO] Installment Premium extracted from PDF: ₹{premium:,}"
        )

        return premium

    print("[INFO] Could not find Installment Premium in PDF")

    return None
# ============================================================
# API
# ============================================================

def get_quote_details(quote_id):
    url = QUOTE_API.format(
        quote_id=quote_id
    )

    response = requests.get(
        url,
        timeout=30
    )

    response.raise_for_status()

    return response.json()


def get_underwriting_otp(quote_id):
    url = OTP_API.format(
        quote_id=quote_id
    )

    response = requests.get(
        url,
        timeout=30
    )

    response.raise_for_status()

    data = response.json()

    if "otp" not in data:
        raise RuntimeError(
            f"OTP missing from API response: {data}"
        )

    return data


def get_policy_details(policy_number):
    url = POLICY_API.format(
        policy_number=policy_number
    )

    response = requests.get(
        url,
        timeout=30
    )

    response.raise_for_status()

    return response.json()


# ============================================================
# UNDERWRITING
# ============================================================

def underwriting(page, quote_id, email):
    """
    Opens underwriting application,
    loads quote,
    generates OTP,
    gets OTP from API,
    verifies it,
    and approves the quote.
    """

    print_step("UNDERWRITING")

    page.goto(
        UNDERWRITING_URL,
        wait_until="domcontentloaded"
    )

    page.wait_for_load_state(
        "networkidle"
    )

    # --------------------------------------------------------
    # Search quote
    # --------------------------------------------------------

    page.get_by_role(
        "textbox",
        name="Search Quote ID"
    ).fill(
        quote_id
    )

    # Handle possible alert/dialog
    def dismiss_dialog(dialog):
        print(
            f"[INFO] Browser dialog: {dialog.message}"
        )
        dialog.dismiss()

    page.once(
        "dialog",
        dismiss_dialog
    )

    page.get_by_role(
        "button",
        name="Load application"
    ).click()

    page.wait_for_timeout(1000)

    # --------------------------------------------------------
    # Email
    # --------------------------------------------------------

    email_box = page.get_by_role(
        "textbox",
        name="Fallback email IDs"
    )

    email_box.fill(
        email
    )

    # --------------------------------------------------------
    # Send OTP
    # --------------------------------------------------------

    page.get_by_role(
        "button",
        name="Send OTP"
    ).click()

    page.wait_for_timeout(1000)

    # --------------------------------------------------------
    # Get OTP directly from API
    # --------------------------------------------------------

    otp_data = get_underwriting_otp(
        quote_id
    )

    otp = str(
        otp_data["otp"]
    )

    info(
        f"OTP received from API: {otp}"
    )

    # --------------------------------------------------------
    # Enter OTP
    # --------------------------------------------------------

    page.get_by_role(
        "textbox",
        name="Enter 6 digit OTP"
    ).fill(
        otp
    )

    page.get_by_role(
        "button",
        name="Verify OTP"
    ).click()

    page.wait_for_timeout(1500)

    # --------------------------------------------------------
    # Approve
    # --------------------------------------------------------

    approve_button = page.get_by_role(
        "button",
        name=re.compile(
            "Approve",
            re.I
        )
    )

    if approve_button.count() == 0:

        # fallback
        approve_button = page.get_by_text(
            re.compile(
                "Approve",
                re.I
            )
        )

    if approve_button.count() == 0:

        raise RuntimeError(
            "Could not find Approve button after OTP verification."
        )

    approve_button.first.click()

    page.wait_for_timeout(1500)

    info(
        "Approval action completed."
    )


# ============================================================
# POLICY VALIDATION
# ============================================================

def find_policy_number(data):
    """
    Attempts to find policy number in API response.
    """

    possible_keys = [
        "policyNumber",
        "policy_number",
        "policyNo",
        "policy",
    ]

    for key in possible_keys:

        if key in data:

            value = data[key]

            if isinstance(value, str):
                return value

            if isinstance(value, dict):

                for nested_key in [
                    "policyNumber",
                    "policy_number",
                ]:

                    if nested_key in value:
                        return value[nested_key]

    # Search recursively
    def recursive_find(obj):

        if isinstance(obj, dict):

            for key, value in obj.items():

                if key in [
                    "policyNumber",
                    "policy_number",
                ]:

                    return value

                result = recursive_find(
                    value
                )

                if result:
                    return result

        elif isinstance(obj, list):

            for item in obj:

                result = recursive_find(
                    item
                )

                if result:
                    return result

        return None

    return recursive_find(data)


def validate_policy(quote_id):
    """
    Gets quote details after approval and validates
    the resulting policy.
    """

    print_step("VALIDATING POLICY")

    # --------------------------------------------------------
    # Get quote
    # --------------------------------------------------------

    quote_data = get_quote_details(
        quote_id
    )

    print(
        json.dumps(
            quote_data,
            indent=2
        )
    )

    underwriting_status = (
        quote_data.get(
            "underwritingStatus"
        )
    )

    info(
        f"Underwriting status: {underwriting_status}"
    )

    if underwriting_status != "APPROVED":

        raise AssertionError(
            f"Quote was not approved. "
            f"Status = {underwriting_status}"
        )

    pass_test(
        "Quote underwriting status is APPROVED"
    )

    # --------------------------------------------------------
    # Policy number
    # --------------------------------------------------------

    policy_number = find_policy_number(
        quote_data
    )

    if not policy_number:

        # Some implementations don't put the policy number
        # directly in quote response. In that case the test
        # should fail rather than invent one.
        raise RuntimeError(
            "Policy number was not found in quote API response."
        )

    info(
        f"Policy number: {policy_number}"
    )

    # --------------------------------------------------------
    # Policy API
    # --------------------------------------------------------

    policy_data = get_policy_details(
        policy_number
    )

    print(
        json.dumps(
            policy_data,
            indent=2
        )
    )

    policy_quote_id = policy_data.get(
        "quoteId"
    )

    policy_status = policy_data.get(
        "underwritingStatus"
    )

    # --------------------------------------------------------
    # Assertions
    # --------------------------------------------------------

    if policy_quote_id != quote_id:

        raise AssertionError(
            f"Policy Quote ID mismatch.\n"
            f"Original Quote ID: {quote_id}\n"
            f"Policy Quote ID: {policy_quote_id}"
        )

    pass_test(
        "Policy quoteId matches original Quote ID"
    )

    if policy_status != "APPROVED":

        raise AssertionError(
            f"Policy is not approved. "
            f"Status = {policy_status}"
        )

    pass_test(
        "Policy underwriting status is APPROVED"
    )

    return {
        "policy_number": policy_number,
        "policy_data": policy_data,
    }


# ============================================================
# MAIN TEST
# ============================================================

def run(playwright: Playwright):

    print()
    print("#" * 80)
    print("# WATERMELON LIFE INSURANCE - END TO END TEST")
    print("#" * 80)

    # --------------------------------------------------------
    # Load test data
    # --------------------------------------------------------

    # Try to load from CSV first, then fall back to hardcoded TEST_DATA
    try:
        data = load_test_data_csv()
        info("Test data loaded from CSV file")
    except FileNotFoundError:
        info("CSV file not found, using hardcoded test data")
        data = TEST_DATA.copy()

    print_step("TEST DATA")

    print(
        json.dumps(
            data,
            indent=2,
            default=str
        )
    )

    # --------------------------------------------------------
    # Browser
    # --------------------------------------------------------

    browser = playwright.chromium.launch(
        headless=HEADLESS
    )

    context = browser.new_context(
        accept_downloads=True
    )

    page = context.new_page()

    page.set_default_timeout(
        TIMEOUT
    )

    results = {
        "test_data": data,                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         
        "status": "FAIL",
    }

    try:

        # ====================================================
        # STEP 1
        # ====================================================

        fill_application(
            page,
            data
        )

        # ====================================================
        # STEP 2
        # Select plan
        # ====================================================

        select_plan(
            page,
            data
        )

        # ====================================================
        # STEP 3
        # Capture quote
        # ====================================================

        quote_result = capture_quote(
            page,
            data
        )

        quote_id = quote_result[
            "quote_id"
        ]

        ui_premium = quote_result[
            "ui_premium"
        ]

        pdf_path = quote_result[
            "pdf_path"
        ]

        results[
            "quote_id"
        ] = quote_id

        results[
            "ui_premium"
        ] = ui_premium

        # ====================================================
        # STEP 4
        # Excel calculator
        # ====================================================

        excel_result = calculate_excel_premium(
            data,
            quote_id
        )

        excel_premium = excel_result[
            "premium"
        ]

        results[
            "excel"
        ] = excel_result

        # ====================================================
        # STEP 5
        # Compare Excel vs UI
        # ====================================================

        print_step(
            "COMPARING EXCEL PREMIUM WITH UI PREMIUM"
        )

        print(
            f"Excel premium : ₹{excel_premium:,}"
        )

        print(
            f"UI premium    : ₹{ui_premium:,}"
        )

        if excel_premium == ui_premium:

            pass_test(
                "Excel premium matches UI premium"
            )

            results[
                "excel_vs_ui"
            ] = "PASS"

        else:

            fail_test(
                "Excel premium DOES NOT match UI premium"
            )

            results[
                "excel_vs_ui"
            ] = "FAIL"

        # ====================================================
        # STEP 6
        # PDF validation
        # ====================================================

        print_step(
            "VALIDATING QUOTE PDF"
        )

        pdf_premium = extract_pdf_premium(
            pdf_path
        )

        results[
            "pdf_premium"
        ] = pdf_premium

        print(
            f"PDF premium: ₹{pdf_premium:,}"
            if pdf_premium is not None
            else "PDF premium: NOT FOUND"
        )

        if pdf_premium == ui_premium:

            pass_test(
                "PDF premium matches UI premium"
            )

            results[
                "pdf_vs_ui"
            ] = "PASS"

        else:

            fail_test(
                "PDF premium DOES NOT match UI premium"
            )

            results[
                "pdf_vs_ui"
            ] = "FAIL"

        # ====================================================
        # STEP 7
        # Quote API
        # ====================================================

        print_step(
            "GETTING QUOTE DETAILS"
        )

        quote_data = get_quote_details(
            quote_id
        )

        results[
            "quote_api"
        ] = quote_data

        print(
            json.dumps(
                quote_data,
                indent=2
            )
        )

        # ====================================================
        # STEP 8
        # Underwriting
        # ====================================================

        underwriting(
            page,
            quote_id,
            data["Email Address"]
        )

        # ====================================================
        # STEP 9
        # Policy validation
        # ====================================================

        policy_result = validate_policy(
            quote_id
        )

        results[
            "policy"
        ] = policy_result

        # ====================================================
        # FINAL
        # ====================================================

        results[
            "status"
        ] = "PASS"

    except Exception as exc:

        results[
            "status"
        ] = "FAIL"

        results[
            "error"
        ] = str(exc)

        print()
        print(
            "!" * 80
        )

        fail_test(
            f"TEST FAILED: {exc}"
        )

        # Save screenshot
        try:

            screenshot_path = (
                OUTPUT_DIR /
                "failure_screenshot.png"
            )

            page.screenshot(
                path=str(
                    screenshot_path
                ),
                full_page=True
            )

            info(
                f"Screenshot saved: {screenshot_path}"
            )

        except Exception:
            pass

        raise

    finally:

        # Save result JSON
        result_path = (
            OUTPUT_DIR /
            "test_result.json"
        )

        with open(
            result_path,
            "w",
            encoding="utf-8"
        ) as f:

            json.dump(
                results,
                f,
                indent=2,
                default=str
            )

        info(
            f"Test result saved: {result_path}"
        )

        context.close()
        browser.close()


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":

    with sync_playwright() as playwright:

        run(playwright)