# ⚙️ Configuration Reference

Advanced configuration options for the Watermelon Life Insurance automation suite.

---

## Table of Contents

1. [URL Configuration](#url-configuration)
2. [Timeouts & Performance](#timeouts--performance)
3. [Browser Settings](#browser-settings)
4. [Excel Integration](#excel-integration)
5. [CSV Validation Rules](#csv-validation-rules)
6. [PDF Report Customization](#pdf-report-customization)
7. [Logging & Debugging](#logging--debugging)

---

## URL Configuration

All URLs are defined in the **Configuration** section of `mango.py` (Lines 1-60).

### Base URL

```python
BASE_URL = "https://watermelon-life-insurance.vercel.app"
```

Change this to point to a different environment:

```python
# Development environment
BASE_URL = "https://dev-watermelon-life-insurance.vercel.app"

# Staging environment
BASE_URL = "https://staging-watermelon-life-insurance.vercel.app"

# Local testing
BASE_URL = "http://localhost:3000"
```

### Derived URLs

These are automatically constructed from BASE_URL:

```python
APPLICATION_URL = f"{BASE_URL}/"              # Application form
UNDERWRITING_URL = f"{BASE_URL}/underwriting" # Underwriting portal
OTP_API = f"{BASE_URL}/api/underwriting/{{quote_id}}/otp"  # OTP endpoint
QUOTE_API = f"{BASE_URL}/api/quotes/{{quote_id}}"          # Quote data
POLICY_API = f"{BASE_URL}/api/policies/{{policy_number}}"  # Policy data
```

---

## Timeouts & Performance

### Global Timeout Setting

```python
TIMEOUT = 20_000  # milliseconds
```

Adjust based on your network speed:

```python
# Slow network
TIMEOUT = 30_000

# Fast network
TIMEOUT = 10_000

# Very slow or unstable network
TIMEOUT = 60_000
```

### Per-Operation Timeouts

In `fill_application()`:
```python
page.wait_for_load_state("networkidle")  # Wait for network idle
page.goto(APPLICATION_URL, wait_until="domcontentloaded")
```

Modify wait strategy:
```python
# Faster (waits only for page content loaded)
page.goto(APPLICATION_URL, wait_until="domcontentloaded")

# Slower (waits for all network activity to stop)
page.goto(APPLICATION_URL, wait_until="networkidle")
```

### Excel Calculation Delay

```python
time.sleep(1)  # Wait 1 second for Excel to calculate
```

If Excel premiums are incorrect, increase this:

```python
time.sleep(2)  # Wait 2 seconds
time.sleep(3)  # Wait 3 seconds for very complex formulas
```

---

## Browser Settings

### Headless Mode

```python
HEADLESS = False  # See browser automation
```

Toggle debugging:

```python
# See what's happening
HEADLESS = False

# Run in background (faster)
HEADLESS = True
```

### Browser Launch Options

In `run()` function, modify browser launch:

```python
browser = playwright.chromium.launch(
    headless=HEADLESS,
    args=[
        "--disable-blink-features=AutomationControlled",  # Hide automation
        "--start-maximized",                               # Full screen
        "--disable-gpu",                                   # GPU off (stability)
        "--no-sandbox",                                    # Sandbox off (Linux)
    ]
)
```

### Screen Size

Set custom viewport:

```python
context = browser.new_context(
    viewport={"width": 1280, "height": 720},
    ignore_https_errors=True
)
```

---

## Excel Integration

### Premium Calculator Path

```python
EXCEL_CALCULATOR = Path("Watermelon_Premium_Calculator.xlsx")
```

Change to different file:

```python
EXCEL_CALCULATOR = Path("Calculators/Premium_Calculator_v2.xlsx")
EXCEL_CALCULATOR = Path("C:/Excel/calculator.xlsx")  # Absolute path
```

### Excel Sheet Name

In `calculate_excel_premium()` (Line ~600):

```python
ws = wb.sheets["Premium Calculator"]
```

Change sheet name:

```python
ws = wb.sheets["Calculator"]
ws = wb.sheets["Sheet1"]
ws = wb.sheets.active  # Use first sheet
```

### Excel Data Columns

Input columns written to Excel:

```python
ws.range(f"A{row}").value = quote_id             # Column A
ws.range(f"B{row}").value = data["Full Name"]    # Column B
ws.range(f"C{row}").value = data["Date of Birth"] # Column C
ws.range(f"E{row}").value = data["Smoking Status"] # Column E
ws.range(f"F{row}").value = data["Life Cover"]   # Column F
ws.range(f"G{row}").value = data["Policy Term"]  # Column G
ws.range(f"H{row}").value = data["Premium Frequency"] # Column H
ws.range(f"I{row}").value = data["Annual Income"] # Column I
ws.range(f"J{row}").value = data["Occupation"]   # Column J
```

Output columns read from Excel:

```python
calculated_age = ws.range(f"D{row}").value        # Column D
base_premium = ws.range(f"Q{row}").value          # Column Q
discount_percent = ws.range(f"R{row}").value      # Column R
discount_amount = ws.range(f"S{row}").value       # Column S
premium = ws.range(f"T{row}").value               # Column T (FINAL)
```

Customize to match your calculator layout:

```python
# If your calculator uses different columns:
ws.range(f"A{row}").value = quote_id
ws.range(f"B{row}").value = data["Full Name"]
ws.range(f"C{row}").value = data["Date of Birth"]
# ... customize as needed
final_premium = ws.range(f"Z{row}").value  # Custom column
```

### Excel Row Range

```python
for r in range(2, 202):  # Rows 2-202 available
```

Change range:

```python
for r in range(2, 1000):  # Use rows 2-1000
for r in range(2, 502):   # Use rows 2-502
```

---

## CSV Validation Rules

### Required CSV Columns

In `load_test_data_csv()` (Line ~155):

```python
required_columns = [
    "Full Name",
    "Date of Birth",
    "Mobile Number",
    "Email Address",
    "Smoking Status",
    "Annual Income",
    "Occupation",
    "Pincode",
    "Employee of Watermelon Life",
    "Life Cover",
    "Policy Term",
    "Premium Frequency",
]
```

Add/remove columns as needed. Then update type conversion logic below.

### Type Conversion Rules

Modify how CSV values are converted:

```python
# Integers (currently: Annual Income, Life Cover, Policy Term)
data["Annual Income"] = int(
    str(row["Annual Income"]).replace(",", "").strip()
)

# Strings (currently: Full Name, Email, etc.)
data["Full Name"] = str(row["Full Name"]).strip().title()  # Title case

# Booleans (currently: Employee of Watermelon Life)
employee_str = str(row["Employee of Watermelon Life"]).lower()
data["Employee of Watermelon Life"] = employee_str in [
    "true", "yes", "1", "t", "y"
]

# Custom parsing (example for date formats)
data["Date of Birth"] = parse_date(row["Date of Birth"])
```

### Valid Value Lists

Customize valid values:

```python
# In fill_application(), smoking status validation:
if smoking_status in ["smoking", "smoker", "yes", "true"]:
    # Add more variations as needed
    pass

# In select_plan(), occupation validation:
# Occupations are NOT validated in CSV loading, only used in form
# Validation occurs when selecting from form dropdown
```

---

## PDF Report Customization

### Report File Naming

In `generate_pdf_report()` (Line ~1750):

```python
report_filename = (
    f"{data['Full Name'].replace(' ', '_')}_"
    f"{results.get('quote_id', 'NO_QUOTE')}_report.pdf"
)
```

Customize naming:

```python
# Include date
report_filename = f"{data['Full Name']}_" \
                  f"{datetime.now().strftime('%Y%m%d')}_report.pdf"

# Include applicant age
report_filename = f"{data['Full Name']}_" \
                  f"Age{results.get('age', 'N/A')}_report.pdf"

# Simple naming
report_filename = f"Report_{len(OUTPUT_DIR.glob('*.pdf')) + 1}.pdf"
```

### Report Styling

Customize colors and fonts:

```python
# Header style
header_color = colors.HexColor("#2C3E50")  # Dark blue
header_color = colors.HexColor("#1E5631")  # Dark green
header_color = colors.HexColor("#8B0000")  # Dark red

# Alternating row colors
white = colors.white
light_gray = colors.HexColor("#F5F5F5")
light_gray = colors.HexColor("#E8E8E8")  # Darker gray
light_gray = colors.HexColor("#FFF9E6")  # Light yellow

# Status colors
pass_color = colors.green
pass_color = colors.HexColor("#27AE60")  # Darker green

fail_color = colors.red
fail_color = colors.HexColor("#E74C3C")  # Brighter red
```

### Report Sections

Modify what's included in PDF:

```python
# In generate_pdf_report(), around line 1750+

# Add new table section:
sections = [
    # ... existing sections ...
    Spacer(1, 0.2 * inch),
    Paragraph("Custom Section", section_style),
    # ... custom content ...
]

# Remove sections by commenting out:
# sections.append(applicant_details_table)  # Skip applicant table
```

### Page Setup

Customize page size and margins:

```python
# Change from A4 to Letter
doc = SimpleDocTemplate(
    filename,
    pagesize=letter,          # Use letter instead of A4
    rightMargin=0.5 * inch,   # Decrease margins
    leftMargin=0.5 * inch,
    topMargin=0.5 * inch,
    bottomMargin=0.5 * inch,
)

# Use A4 with different margins
doc = SimpleDocTemplate(
    filename,
    pagesize=A4,
    rightMargin=1.0 * inch,   # 1 inch margins
    leftMargin=1.0 * inch,
    topMargin=1.0 * inch,
    bottomMargin=1.0 * inch,
)
```

---

## Logging & Debugging

### Console Output Customization

The `info()`, `pass_test()`, `fail_test()` functions:

```python
def info(message):
    print(f"[INFO] {message}")

def pass_test(message):
    print(f"[PASS] {message}")

def fail_test(message):
    print(f"[FAIL] {message}")
```

Customize with colors (using ANSI codes):

```python
def info(message):
    print(f"\033[94m[INFO]\033[0m {message}")  # Blue

def pass_test(message):
    print(f"\033[92m[PASS]\033[0m {message}")  # Green

def fail_test(message):
    print(f"\033[91m[FAIL]\033[0m {message}")  # Red
```

### JSON Results Structure

Customize what's saved to JSON:

```python
# In run(), around line 1900+
result_record = {
    "row_number": row_number,
    "applicant_name": data["Full Name"],
    "status": status,
    "quote_id": quote_id,
    # Add more fields:
    "timestamp": datetime.now().isoformat(),
    "execution_time": elapsed_time,
    "browser_version": "Chromium 120",
}
```

### Logging to File

Add file logging (in addition to console):

```python
import logging

logging.basicConfig(
    filename=f"{OUTPUT_DIR}/automation.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

# Then use:
logging.info("Message here")
logging.warning("Warning here")
logging.error("Error here")
```

### Debug Screenshots

Customize when screenshots are taken:

```python
# Only take screenshots on failure (current):
if status == "FAIL":
    page.screenshot(path=f"{OUTPUT_DIR}/failure_screenshot_row_{row_number}.png")

# Take on every step (lots of screenshots):
page.screenshot(path=f"{OUTPUT_DIR}/step_{row_number}_application.png")
# ... more screenshots ...

# Take only on critical steps:
# ... no screenshots unless needed ...
```

---

## Performance Optimization Tips

### Speed Up Execution

```python
# 1. Use headless mode (faster)
HEADLESS = True

# 2. Reduce timeouts (risky!)
TIMEOUT = 10_000

# 3. Reduce Excel wait time
time.sleep(0.5)  # Shorter wait

# 4. Skip PDF screenshots
# Comment out page.screenshot() calls
```

### Improve Reliability

```python
# 1. Increase timeout
TIMEOUT = 30_000

# 2. Increase Excel wait
time.sleep(2)

# 3. Add retry logic
for attempt in range(3):
    try:
        # ... operation ...
        break
    except Exception as e:
        if attempt == 2:
            raise
        time.sleep(2)
```

---

## Environment-Specific Configuration

### Development

```python
BASE_URL = "http://localhost:3000"
HEADLESS = False  # See browser
TIMEOUT = 30_000  # Slow machine
# Debug functions
```

### Testing/Staging

```python
BASE_URL = "https://staging-watermelon-life-insurance.vercel.app"
HEADLESS = False  # Monitoring
TIMEOUT = 20_000
# Save all screenshots
```

### Production

```python
BASE_URL = "https://watermelon-life-insurance.vercel.app"
HEADLESS = True   # Fast, no display
TIMEOUT = 15_000  # Fast network
# No screenshots (unless failure)
```

---

## Save Configuration as Profile

Create environment-specific files:

```python
# config_dev.py
BASE_URL = "http://localhost:3000"
HEADLESS = False
TIMEOUT = 30_000

# config_prod.py
BASE_URL = "https://watermelon-life-insurance.vercel.app"
HEADLESS = True
TIMEOUT = 15_000

# In mango.py:
import config_prod as config
BASE_URL = config.BASE_URL
HEADLESS = config.HEADLESS
```

---

## Common Configuration Scenarios

### Scenario 1: Running on CI/CD Pipeline

```python
HEADLESS = True
TIMEOUT = 30_000  # Allow more time
# Save all results
# No screenshots needed (space-efficient)
```

### Scenario 2: Local Development

```python
HEADLESS = False
TIMEOUT = 20_000
# Save screenshots for debugging
# Print verbose output
```

### Scenario 3: High-Volume Batch Processing

```python
HEADLESS = True
TIMEOUT = 10_000  # Faster
# Optimize PDF generation (skip fancy styling)
# Minimal logging
```

### Scenario 4: Testing on Slow Network

```python
HEADLESS = False  # Monitor progress
TIMEOUT = 60_000  # Very patient
time.sleep(3)     # Longer Excel wait
# Enable all logging
```

---

## Questions?

- 📖 See [README.md](README.md) for full documentation
- 🚀 See [SETUP.md](SETUP.md) for quick setup
- 🔧 See [Functions Reference](README.md#-functions-reference) for API details

---

**Last Updated:** August 13, 2026
