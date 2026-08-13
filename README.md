# 🍈 Watermelon Life Insurance - Test Automation Suite

A comprehensive Python-based automation framework for testing the Watermelon Life Insurance application. This tool automates the complete insurance application workflow, generates quotes, validates premiums, processes underwriting, and produces professional PDF reports.

---

## 📋 Table of Contents

1. [Features](#features)
2. [Project Overview](#project-overview)
3. [Installation & Setup](#installation--setup)
4. [Configuration](#configuration)
5. [Project Structure](#project-structure)
6. [Input Data Format](#input-data-format)
7. [Functions Reference](#functions-reference)
8. [Output Structure](#output-structure)
9. [How to Run](#how-to-run)
10. [Troubleshooting](#troubleshooting)

---

## ✨ Features

- ✅ **Multi-Row CSV Processing** - Process multiple applicant records in batch
- ✅ **Automated Form Filling** - Intelligently fill insurance application forms
- ✅ **Smart Premium Calculation** - Integrate with Excel premium calculator
- ✅ **PDF Report Generation** - Create professional PDF reports for each applicant
- ✅ **Quote & Policy Tracking** - Generate and validate insurance quotes
- ✅ **Underwriting Automation** - Automated OTP verification and policy approval
- ✅ **Comprehensive Logging** - Detailed logs for debugging and auditing
- ✅ **Error Handling** - Robust error detection and field verification
- ✅ **Cross-Platform** - Works on Windows, macOS, and Linux

---

## 📝 Project Overview

This automation suite performs the following workflow for each applicant:

```
CSV Data Import
    ↓
Application Form Filling (with field verification)
    ↓
Plan Selection (Life Cover, Policy Term, Premium Frequency)
    ↓
Quote Generation
    ↓
Premium Calculation (Excel Integration)
    ↓
Quote PDF Extraction & Validation
    ↓
Underwriting Process (OTP verification)
    ↓
Policy Approval
    ↓
Professional PDF Report Generation
    ↓
JSON Results Aggregation
```

---

## 🚀 Installation & Setup

### Prerequisites

- **Python 3.10+** (Tested with Python 3.12)
- **Windows/Mac/Linux** with access to command line
- **Excel** (for premium calculations)
- **Google Chrome/Chromium** browser

### Step 1: Install Python Dependencies

Run this command in PowerShell (Windows) or Terminal (Mac/Linux):

```bash
pip install playwright xlwings openpyxl pypdf reportlab requests
```

Or if you prefer, install from a requirements.txt file:

```bash
pip install -r requirements.txt
```

### Step 2: Install Playwright Browsers

After installing playwright, you need to install the browser binaries:

```bash
playwright install chromium
```

Or for all browsers:

```bash
playwright install
```

### Step 3: Verify Excel Integration (Windows Only)

The automation uses **xlwings** to interact with Excel. To enable this on Windows:

```bash
python -m pip install --upgrade xlwings
xlwings config create --force
```

### Step 4: Prepare Your Project Directory

Create the following structure:

```
watermellon/
├── mango.py                                    # Main automation script
├── test_data.csv                               # Test data file (see section below)
├── Watermelon_Premium_Calculator.xlsx          # Excel calculator (provided)
├── README.md                                   # This file
└── automation_output/                          # Auto-created for outputs
    ├── test_result.json                        # Master results
    ├── test_result_row_1.json                  # Per-row results
    ├── *.pdf                                   # Generated PDF reports
    └── *.png                                   # Screenshots (on failure)
```

---

## ⚙️ Configuration

### URL Configuration (in mango.py)

These URLs are pre-configured but can be modified:

```python
BASE_URL = "https://watermelon-life-insurance.vercel.app"
APPLICATION_URL = f"{BASE_URL}/"
UNDERWRITING_URL = f"{BASE_URL}/underwriting"
```

### Browser Configuration

- **HEADLESS**: Set to `False` to see browser automation (debugging)
- **TIMEOUT**: 20,000ms default timeout for all operations

### Excel Calculator

The script uses **Watermelon_Premium_Calculator.xlsx** which must have:
- Sheet named: "Premium Calculator"
- Rows 2-202 available for data entry
- Columns A-T with formulas for premium calculation

### Environment Settings

No environment variables required. All configuration is in mango.py.

---

## 📂 Project Structure

```
mango.py
├── Configuration (Lines 1-60)
│   ├── URLs & API endpoints
│   ├── File paths
│   └── Timeout settings
│
├── Helper Functions (Lines 70-120)
│   ├── normalize_money()          # Convert currency strings to integers
│   ├── print_step()               # Print section headers
│   ├── pass_test()                # Print passing test messages
│   ├── fail_test()                # Print failing test messages
│   └── info()                     # Print info messages
│
├── Data Loading (Lines 155-365)
│   ├── load_test_data()           # Load from Excel
│   └── load_test_data_csv()       # Load all rows from CSV
│
├── Premium Calculation (Lines 366-565)
│   └── calculate_excel_premium()  # Excel integration for premium calculation
│
├── Application Form (Lines 566-919)
│   └── fill_application()         # Fill insurance application form
│
├── Plan Selection (Lines 920-1070)
│   └── select_plan()              # Select coverage, term, frequency
│
├── Quote Management (Lines 1071-1200)
│   ├── capture_quote()            # Extract quote ID and premium
│   ├── extract_pdf_text()         # Get text from PDF files
│   └── extract_pdf_premium()      # Extract premium from quote PDF
│
├── API Integration (Lines 1201-1440)
│   ├── get_quote_details()        # Fetch quote data from API
│   ├── get_underwriting_otp()     # Request OTP for underwriting
│   ├── underwriting()             # Complete underwriting process
│   ├── get_policy_details()       # Fetch policy data
│   └── find_policy_number()       # Extract policy number from page
│
├── Report Generation (Lines 1600-1875)
│   └── generate_pdf_report()      # Create professional PDF report
│
└── Main Execution (Lines 1876+)
    └── run()                      # Main orchestration function
```

---

## 📥 Input Data Format

### CSV File: test_data.csv

Your **test_data.csv** must have these exact column headers:

| Column | Type | Example | Valid Values |
|--------|------|---------|--------------|
| Full Name | String | Vinayak Magajikondi | Any name |
| Date of Birth | String (DD-MM-YYYY) | 22-04-2004 | Must be valid date |
| Mobile Number | String | 9620611246 | 10 digits, no spaces |
| Email Address | String | test@example.com | Valid email |
| Smoking Status | String | No Smoking | "Smoking" or "No Smoking" |
| Annual Income | Integer | 1300000 | ₹ amount (no commas) |
| Occupation | String | Self-Employed | See valid occupations below |
| Pincode | String | 560056 | 6-digit postal code |
| Employee of Watermelon Life | String/Boolean | true | "true", "false", "yes", "no", "1", "0" |
| Life Cover | Integer | 50000000 | See valid amounts below |
| Policy Term | Integer | 30 | 10-40 years |
| Premium Frequency | String | Yearly | "Yearly", "Half-Yearly", or "Monthly" |

### Valid Occupations

```
- Salaried
- Self-Employed
- Business Owner
- Consultant
- Government Employee
- Homemaker
- Student
```

### Valid Life Cover Amounts (in ₹)

```
- 5,000,000 (50 Lakhs)
- 10,000,000 (1 Crore)
- 15,000,000 (1.5 Crore)
- 25,000,000 (2.5 Crore)
- 50,000,000 (5 Crore)
```

### Example CSV Content

```csv
Full Name,Date of Birth,Mobile Number,Email Address,Smoking Status,Annual Income,Occupation,Pincode,Employee of Watermelon Life,Life Cover,Policy Term,Premium Frequency
Vinayak Magajikondi,22-04-2004,9620611246,vinayakmagajikondi61@gmail.com,No Smoking,1300000,Self-Employed,560056,true,50000000,30,Yearly
Rajesh Kumar,15-06-1985,9876543210,rajesh.kumar@example.com,No Smoking,2500000,Salaried,560001,false,25000000,25,Monthly
```

---

## 🔧 Functions Reference

### Helper Functions

#### `normalize_money(value)`
Converts currency strings to integers.

**Parameters:**
- `value` (str|int|float): Currency value in any format

**Returns:** `int` - Normalized integer amount

**Examples:**
```python
normalize_money("₹18,630")          # Returns: 18630
normalize_money("18,630 / Yearly")  # Returns: 18630
normalize_money(18630)              # Returns: 18630
```

#### `print_step(message)`
Prints a formatted section header.

**Parameters:**
- `message` (str): Section title

**Output:** Formatted header with separators

#### `info(message)`, `pass_test(message)`, `fail_test(message)`
Print colored/formatted messages to console.

**Parameters:**
- `message` (str): Message to display

**Output:**
- `info()` → `[INFO] message`
- `pass_test()` → `[PASS] message`
- `fail_test()` → `[FAIL] message`

---

### Data Loading Functions

#### `load_test_data_csv()`
Reads all rows from test_data.csv with type conversion and validation.

**Returns:** `list[dict]` - List of applicant dictionaries

**Type Conversions:**
- String fields: Stripped whitespace
- Boolean fields: "true"/"false"/"yes"/"no"/"1"/"0" → Python bool
- Integer fields: Annual Income, Life Cover, Policy Term, Mobile Number → int

**Exceptions:**
- `FileNotFoundError` - CSV file not found
- `RuntimeError` - Missing required columns or empty file

**Example:**
```python
data_rows = load_test_data_csv()
for row in data_rows:
    print(f"{row['Full Name']}: {row['Annual Income']}")
```

---

### Premium Calculation

#### `calculate_excel_premium(data, quote_id)`
Integrates with Excel Premium Calculator to compute premium amounts.

**Parameters:**
- `data` (dict): Applicant data with Full Name, DOB, Life Cover, etc.
- `quote_id` (str): Watermelon quote ID

**Returns:** `dict` with keys:
- `row` (int) - Excel row used
- `age` (int) - Calculated age
- `base_premium` (int) - Base premium (Rs.)
- `discount_percent` (float) - Discount percentage
- `discount_amount` (int) - Discount amount (Rs.)
- `premium` (int) - Final premium per payment (Rs.)

**Process:**
1. Creates temporary copy of Watermelon_Premium_Calculator.xlsx
2. Finds empty row in range 2-202
3. Writes applicant data to Excel columns
4. Copies formulas if missing
5. Forces recalculation
6. Reads results from output columns

**Example:**
```python
result = calculate_excel_premium(data, "WLI12345")
print(f"Final Premium: ₹{result['premium']:,.0f}")
print(f"Age: {result['age']}")
print(f"Discount: ₹{result['discount_amount']:,.0f}")
```

---

### Application Form Filling

#### `fill_application(page, data)`
Fills the Watermelon insurance application form with applicant data.

**Parameters:**
- `page` (playwright.sync_api.Page): Browser page object
- `data` (dict): Applicant data from CSV

**Workflow:**
1. Navigates to APPLICATION_URL
2. Fills all text fields (Full Name, DOB, Mobile, Email, Income, Pincode)
3. Selects Smoking Status buttons
4. Selects Occupation from dropdown
5. Sets Employee status
6. **Verifies each field** with diagnostic logging
7. Clicks "Check Premium" button

**Verification:**
Each field is verified with the `verify_field()` nested function:
- Logs: `[INFO] FieldName: Expected='value' | Actual='value'`
- Normalizes numeric fields (removes commas)
- Raises AssertionError if mismatch

**Example Output:**
```
[INFO] Full Name: Expected='Vinayak Magajikondi' | Actual='Vinayak Magajikondi'
[PASS] Full Name populated correctly
[INFO] Annual Income: Expected='1300000' | Actual='1,300,000'
[PASS] Annual Income populated correctly
```

---

### Plan Selection

#### `select_plan(page, data)`
Selects Life Cover, Policy Term, and Premium Frequency from form dropdowns.

**Parameters:**
- `page` (playwright.sync_api.Page): Browser page object
- `data` (dict): Applicant data with Life Cover, Policy Term, Premium Frequency

**Selections:**
1. **Life Cover** - Selects from "Choose your Life Cover" dropdown (e.g., "50000000")
2. **Policy Term** - Selects from policy term dropdown (handles both "30" and "30 Years" formats)
3. **Premium Frequency** - Detects frequency dropdown by finding "Yearly"/"Half-Yearly"/"Monthly" options, then selects match
4. **Clicks "Continue"** button

**Example:**
```python
select_plan(page, {
    "Life Cover": 50000000,
    "Policy Term": 30,
    "Premium Frequency": "Yearly"
})
```

---

### Quote Management

#### `capture_quote(page, data)`
Extracts Quote ID and Premium from the quote page and downloads quote PDF.

**Parameters:**
- `page` (playwright.sync_api.Page): Browser page object
- `data` (dict): Applicant data (for report naming)

**Returns:** `dict` with:
- `quote_id` (str) - Watermelon quote ID (e.g., "WLI107228193086")
- `ui_premium` (int) - Premium shown in UI (Rs.)
- `pdf_path` (str) - Path to downloaded quote PDF

**Process:**
1. Extracts Quote ID from `.quote-pill` element using regex
2. Extracts UI premium from `.premium-summary strong` element
3. Downloads quote PDF from API: `/api/quotes/{quote_id}/pdf`
4. Saves to `automation_output/WLI{quote_id}.pdf`

**Example:**
```python
quote = capture_quote(page, data)
print(f"Quote ID: {quote['quote_id']}")
print(f"Premium (UI): ₹{quote['ui_premium']:,.0f}")
print(f"PDF: {quote['pdf_path']}")
```

---

#### `extract_pdf_premium(pdf_path)`
Extracts the "Installment Premium" value from a quote PDF file.

**Parameters:**
- `pdf_path` (str|Path): Path to quote PDF file

**Returns:** `int` - Premium amount extracted from PDF (Rs.)

**Regex Pattern:**
```
r"Installment\s+Premium\s*\(in\s+Rs\.\)\s*Rs\.\s*([\d,]+)"
```

**Example:**
```python
premium = extract_pdf_premium("automation_output/WLI12345.pdf")
print(f"PDF Premium: ₹{premium:,.0f}")
```

---

### API Integration

#### `get_quote_details(quote_id)`
Fetches quote data from Watermelon API.

**Parameters:**
- `quote_id` (str): Quote ID from capture_quote()

**Returns:** `dict` - Quote details from API

**API Endpoint:** `{BASE_URL}/api/quotes/{quote_id}`

**Example:**
```python
details = get_quote_details("WLI12345")
print(details)
```

---

#### `get_underwriting_otp(quote_id)`
Requests OTP from Watermelon API for underwriting process.

**Parameters:**
- `quote_id` (str): Quote ID

**Returns:** `str` - One-Time Password

**API Endpoint:** `{BASE_URL}/api/underwriting/{quote_id}/otp`

**Retry Logic:** Attempts up to 5 times with 2-second delays

**Example:**
```python
otp = get_underwriting_otp("WLI12345")
print(f"OTP received: {otp}")
```

---

#### `underwriting(page, quote_id, email)`
Completes the full underwriting process: OTP verification and policy approval.

**Parameters:**
- `page` (playwright.sync_api.Page): Browser page object
- `quote_id` (str): Quote ID
- `email` (str): Email for underwriting

**Process:**
1. Navigates to UNDERWRITING_URL
2. Enters quote ID in search field
3. Enters email address
4. Clicks "Send OTP" button
5. Requests OTP via API
6. Enters OTP in form
7. Clicks "Verify" button
8. Clicks "Approve" button
9. Validates policy approval

**Returns:** `dict` with:
- `policy_number` (str) - Issued policy number
- `status` (str) - "APPROVED"

**Example:**
```python
result = underwriting(page, "WLI12345", "test@example.com")
print(f"Policy: {result['policy_number']}")
```

---

### Report Generation

#### `generate_pdf_report(data, results)`
Creates a professional PDF report with applicant details, plan info, and test results.

**Parameters:**
- `data` (dict): Applicant data from CSV
- `results` (dict): Test results from automation execution with keys:
  - `quote_id`
  - `ui_premium`
  - `excel_premium`
  - `pdf_premium`
  - `policy_number`
  - `status`
  - `checks` (list of dicts with 'name', 'expected', 'actual', 'status' keys)

**Report Sections:**
1. **Title** - Full Name and Status (PASS/FAIL)
2. **Applicant Details** - 11 key fields from CSV
3. **Plan Details** - Life Cover, Policy Term, Premium Frequency
4. **Test Results** - Premium validations, API responses
5. **Summary** - Overall status

**File Output:** `automation_output/{Full_Name}_{Quote_ID}_report.pdf`

**Styling:**
- Headers: Dark blue (#2C3E50)
- Alternating row backgrounds (white / light gray #F5F5F5)
- Color-coded status (Green for PASS, Red for FAIL)
- Currency formatted as "Rs. X,XXX"

**Example:**
```python
results = {
    'quote_id': 'WLI12345',
    'ui_premium': 5000,
    'excel_premium': 5000,
    'pdf_premium': 5000,
    'policy_number': 'POL98765',
    'status': 'PASS',
    'checks': [
        {'name': 'UI Premium', 'expected': 5000, 'actual': 5000, 'status': 'PASS'},
        {'name': 'PDF Premium', 'expected': 5000, 'actual': 5000, 'status': 'PASS'}
    ]
}
generate_pdf_report(data, results)
```

---

### Main Execution

#### `run(playwright: Playwright)`
Main orchestration function that coordinates all automation steps for all CSV rows.

**Parameters:**
- `playwright` (Playwright): Playwright instance from sync_playwright()

**Process (per row):**
1. Load row from CSV
2. Create browser context
3. Fill application form
4. Select plan
5. Capture quote
6. Calculate premium (Excel)
7. Extract PDF premium
8. Run underwriting
9. Get policy details
10. Generate PDF report
11. Log results to JSON
12. Take screenshots on failure

**Error Handling:**
- Captures full exception details
- Takes failure screenshots
- Continues to next row
- Aggregates results in master JSON

**Output Files:**
- `automation_output/test_result.json` - Master summary
- `automation_output/test_result_row_N.json` - Per-row results
- `automation_output/{Name}_{QuoteID}_report.pdf` - PDF report
- `automation_output/failure_screenshot_row_N.png` - Failure screenshots

---

## 📤 Output Structure

### Master Results: test_result.json

```json
{
  "execution_timestamp": "2026-08-13T14:30:45.123456",
  "total_rows": 2,
  "passed_rows": 1,
  "failed_rows": 1,
  "rows": [
    {
      "row_number": 1,
      "applicant_name": "Vinayak Magajikondi",
      "status": "PASS",
      "quote_id": "WLI107228193086",
      "policy_number": "POL107460385932",
      "ui_premium": 92664,
      "excel_premium": 92664,
      "pdf_premium": 92664,
      "checks": [...],
      "error": null
    },
    {
      "row_number": 2,
      "applicant_name": "Rajesh Kumar",
      "status": "PASS",
      "quote_id": "WLI107228193087",
      "policy_number": "POL107460385933",
      "ui_premium": 4634,
      "excel_premium": 4634,
      "pdf_premium": 4634,
      "checks": [...],
      "error": null
    }
  ]
}
```

### Per-Row Results: test_result_row_1.json

```json
{
  "row_number": 1,
  "applicant_name": "Vinayak Magajikondi",
  "full_data": {...},
  "status": "PASS",
  "quote_id": "WLI107228193086",
  "pdf_path": "automation_output/WLI107228193086.pdf",
  "excel_result": {
    "row": 2,
    "age": 22,
    "base_premium": 92664,
    "discount_percent": 0,
    "discount_amount": 0,
    "premium": 92664
  },
  "ui_premium": 92664,
  "pdf_premium": 92664,
  "policy_number": "POL107460385932",
  "checks": [
    {
      "name": "UI Premium Match",
      "expected": 92664,
      "actual": 92664,
      "status": "PASS"
    },
    {
      "name": "Excel Premium Match",
      "expected": 92664,
      "actual": 92664,
      "status": "PASS"
    },
    {
      "name": "PDF Premium Match",
      "expected": 92664,
      "actual": 92664,
      "status": "PASS"
    }
  ],
  "error": null
}
```

### Generated PDF Report

Each PDF includes:
- **Header Section**: Applicant name, status (PASS/FAIL)
- **Applicant Details Table**: 11 fields
- **Plan Details Table**: Coverage amount, term, frequency
- **Test Results Table**: Premium validations
- **Summary Section**: Overall outcome
- **Professional Styling**: Color-coded, readable tables

---

## ▶️ How to Run

### Prerequisites Check

Before running, verify:
1. ✅ Python 3.10+ installed
2. ✅ All packages installed: `pip install playwright xlwings openpyxl pypdf reportlab requests`
3. ✅ Playwright browsers installed: `playwright install`
4. ✅ test_data.csv exists with valid data
5. ✅ Watermelon_Premium_Calculator.xlsx exists in project root
6. ✅ automation_output/ directory exists (auto-created)

### Run the Script

**Windows (PowerShell):**
```powershell
cd c:\Users\vinay\watermellon
python mango.py
```

**Mac/Linux (Terminal):**
```bash
cd ~/watermellon
python3 mango.py
```

### Monitor Execution

The script will display:
```
======================================================================
LOADING TEST DATA FROM CSV
======================================================================
[INFO] Loaded 2 rows from test_data.csv
[INFO] Row 1: Vinayak Magajikondi
[INFO] Row 2: Rajesh Kumar

======================================================================
PROCESSING ROW 1 OF 2: Vinayak Magajikondi
======================================================================

======================================================================
APPLYING FOR INSURANCE
======================================================================
[INFO] Application data loaded from CSV:
[INFO] Full Name: Vinayak Magajikondi
[INFO] Date of Birth: 22-04-2004
[INFO] Mobile Number: 9620611246
...
[PASS] Full Name populated correctly
[PASS] Annual Income populated correctly
...
[PASS] All application text fields populated from CSV

======================================================================
SELECTING PLAN
======================================================================

======================================================================
CAPTURING QUOTE
======================================================================
[INFO] Quote ID: WLI107228193086
[INFO] UI Premium: 92,664
[INFO] Quote PDF saved to: automation_output/WLI107228193086.pdf

======================================================================
PREMIUM CALCULATION (EXCEL)
======================================================================
[INFO] Excel Age: 22
[INFO] Excel Premium Per Payment: 92,664

======================================================================
UNDERWRITING
======================================================================
[INFO] OTP: 123456
[PASS] Policy approved with number: POL107460385932

======================================================================
RESULT: ROW 1 - PASS
======================================================================

[Final Summary]
Total Rows Processed: 2
Passed: 2
Failed: 0
Results saved to: automation_output/test_result.json
```

### Interpret Results

**Exit Code 0** = All tests passed
**Exit Code 1** = Some tests failed (check test_result.json and screenshots)

---

## 🔍 Troubleshooting

### Common Issues & Solutions

#### 1. "ModuleNotFoundError: No module named 'playwright'"

**Solution:**
```bash
pip install playwright
playwright install
```

#### 2. "FileNotFoundError: test_data.csv not found"

**Solution:**
- Verify test_data.csv exists in project root
- Check file is named exactly: `test_data.csv` (case-sensitive)
- Verify file has proper headers (see Input Data Format section)

#### 3. "No empty row available in calculator"

**Solution:**
- Excel calculator (Watermelon_Premium_Calculator.xlsx) rows 2-202 are all filled
- Clear some rows in Excel or backup and create new calculator file
- Ensure calculator sheet is named "Premium Calculator"

#### 4. "OTP API 400 Bad Request"

**Possible Causes:**
- Form field data mismatch (Date format, field normalization)
- Quote not found or expired
- API backend validation failure

**Debugging:**
- Check diagnostic output: `[INFO] FieldName: Expected='...' | Actual='...'`
- Look for field mismatches in output
- Verify CSV data matches valid occupations/life cover amounts
- Check test_result_row_N.json for detailed error

#### 5. "Occupation '...' from CSV was not found on the page"

**Solution:**
- Verify occupation is in valid list (see Input Data Format)
- Update test_data.csv to use one of:
  - Salaried
  - Self-Employed
  - Business Owner
  - Consultant
  - Government Employee
  - Homemaker
  - Student

#### 6. "Timeout waiting for page load"

**Solutions:**
- Increase TIMEOUT value in mango.py from 20,000 to 30,000 ms
- Check internet connection
- Verify Watermelon website is accessible
- Check if browser automation is blocked

#### 7. "Excel: Could not find xlwings" (Windows Only)

**Solution:**
```bash
pip install --upgrade xlwings
xlwings config create --force
```

#### 8. "PDF Premium extraction failed"

**Solution:**
- Verify quote PDF was downloaded to automation_output/
- Check PDF contains "Installment Premium" text
- Manually verify PDF content matches expected premium

#### 9. "Browser hangs on form filling"

**Solutions:**
- Set HEADLESS = True in mango.py to see what's happening
- Check if browser is blocked by firewall
- Verify web page loads in manual browser
- Increase timeouts

#### 10. "Date of Birth mismatch error"

**Cause:** HTML date input normalizes `22-04-2004` → `2004-04-22`

**Solution:**
- Script has automatic normalization for Date field
- verify_field() logs both formats for debugging
- No action needed (this is expected and handled)

---

## 📊 Performance Metrics

Typical execution times per applicant:

| Step | Time |
|------|------|
| Application Form Filling | 3-5 sec |
| Plan Selection | 2-3 sec |
| Quote Generation | 5-8 sec |
| PDF Download | 2-3 sec |
| Excel Premium Calculation | 3-5 sec |
| Underwriting/OTP | 5-10 sec |
| PDF Report Generation | 2-3 sec |
| **Total per Applicant** | **25-40 sec** |

---

## 📞 Support & Debugging

### Enable Debug Mode

Set in mango.py:
```python
HEADLESS = False  # See browser automation
```

### Check Logs

1. **Console Output** - Real-time execution logs
2. **test_result_row_N.json** - Detailed per-row results
3. **failure_screenshot_row_N.png** - Failure screenshots
4. **automation_output/** - All generated files

### Common Debug Checks

```python
# Check if CSV loads correctly
data = load_test_data_csv()
print(len(data), "rows loaded")
for row in data:
    print(row['Full Name'], row['Annual Income'])

# Check if Excel calculation works
result = calculate_excel_premium(data[0], "TEST_QUOTE")
print(result)

# Check API connectivity
quote = get_quote_details("WLI12345")
print(quote)
```

---

## 📝 License & Credits

- **Framework**: Playwright (Web automation)
- **Report Generation**: ReportLab (PDF generation)
- **Excel Integration**: xlwings (Windows automation)
- **Application**: Watermelon Life Insurance Testing Suite

---

## ✅ Version History

- **v1.0** (2026-08-13)
  - Multi-row CSV processing
  - PDF report generation
  - Field verification with diagnostic logging
  - Excel premium calculation
  - Full underwriting automation

---

## 🤝 Contributing

To improve this automation suite:

1. Test with edge cases (unusual names, large incomes, etc.)
2. Report bugs with example CSV data
3. Suggest improvements to report format
4. Add features for additional workflow steps

---

**Last Updated:** August 13, 2026
**Status:** Production Ready ✅
