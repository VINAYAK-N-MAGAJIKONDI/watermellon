# 👨‍💻 Developer Guide - Extending the Automation

This guide is for developers who want to extend, modify, or integrate the Watermelon Life Insurance automation suite.

---

## Table of Contents

1. [Architecture Overview](#architecture-overview)
2. [Code Structure](#code-structure)
3. [Adding New Features](#adding-new-features)
4. [Custom Validations](#custom-validations)
5. [PDF Customization](#pdf-customization)
6. [API Integration](#api-integration)
7. [Testing & Debugging](#testing--debugging)
8. [Performance Optimization](#performance-optimization)
9. [CI/CD Integration](#cicd-integration)

---

## 🏗️ Architecture Overview

### Data Flow

```
CSV Input
    ↓
Data Loading & Validation
    ↓
Browser Session
    ├→ Application Form Filling
    ├→ Plan Selection
    ├→ Quote Generation
    └→ Underwriting
    ↓
Excel Premium Calculation
    ↓
Quote PDF Processing
    ↓
Results Aggregation
    ↓
PDF Report Generation
    ↓
JSON Output
```

### Component Interactions

```
mango.py (Main)
├── Helpers
│   ├── normalize_money()
│   ├── info(), pass_test(), fail_test()
│   └── print_step()
├── Data Loading
│   └── load_test_data_csv()
├── Browser Automation (Playwright)
│   ├── fill_application()
│   ├── select_plan()
│   └── capture_quote()
├── Excel Integration (xlwings)
│   └── calculate_excel_premium()
├── PDF Processing (pypdf)
│   └── extract_pdf_premium()
├── API Integration (requests)
│   ├── get_quote_details()
│   ├── get_underwriting_otp()
│   └── underwriting()
└── Report Generation (ReportLab)
    └── generate_pdf_report()
```

---

## 🗂️ Code Structure

### Section 1: Configuration (Lines 1-70)

```python
# URLs, file paths, timeouts
BASE_URL = "https://..."
APPLICATION_URL = f"{BASE_URL}/"
TIMEOUT = 20_000
HEADLESS = False
```

**Modify this section to:**
- Change API endpoints
- Adjust timeouts
- Switch environments

### Section 2: Helper Functions (Lines 70-120)

```python
def normalize_money(value):
    """Convert currency strings to integers"""
def print_step(message):
    """Print formatted headers"""
def info(message), pass_test(message), fail_test(message):
    """Print colored messages"""
```

**Use these helpers when adding new output:**

```python
info(f"Custom message: {value}")
pass_test("Custom check passed")
fail_test("Custom check failed")
```

### Section 3: Data Loading (Lines 155-365)

```python
def load_test_data_csv():
    """Read CSV with type conversion"""
```

**Extend this function to:**
- Add new column validation
- Support different CSV formats
- Add data transformation logic

### Section 4: Excel Integration (Lines 366-565)

```python
def calculate_excel_premium(data, quote_id):
    """Interact with Excel calculator"""
```

**Extend this function to:**
- Read additional columns
- Calculate new metrics
- Return extra data

### Section 5: Form Automation (Lines 566-919)

```python
def fill_application(page, data):
    """Fill insurance form"""
```

**Extend this function to:**
- Fill additional form fields
- Add custom validation
- Handle new dropdown types

### Section 6: Plan Selection (Lines 920-1070)

```python
def select_plan(page, data):
    """Select coverage/term/frequency"""
```

**Extend this function to:**
- Add new selection options
- Handle edge cases
- Support multiple plans

### Section 7: Quote Processing (Lines 1071-1200)

```python
def capture_quote(page, data):
    """Extract quote ID and premium"""
def extract_pdf_premium(pdf_path):
    """Read premium from PDF"""
```

**Extend these functions to:**
- Extract additional quote data
- Process different PDF formats
- Validate quote details

### Section 8: API Integration (Lines 1201-1440)

```python
def get_quote_details(quote_id):
    """Fetch quote from API"""
def get_underwriting_otp(quote_id):
    """Request OTP"""
def underwriting(page, quote_id, email):
    """Complete underwriting"""
```

**Extend these functions to:**
- Add authentication
- Handle API errors
- Retry failed requests
- Support multiple API versions

### Section 9: Report Generation (Lines 1600-1875)

```python
def generate_pdf_report(data, results):
    """Create professional PDF"""
```

**Extend this function to:**
- Add custom sections
- Change styling
- Include new data fields
- Generate multiple formats

### Section 10: Main Execution (Lines 1876+)

```python
def run(playwright: Playwright):
    """Main orchestration"""
```

**Extend this function to:**
- Add pre/post processing
- Support batch operations
- Add custom reporting
- Integrate with external systems

---

## ➕ Adding New Features

### Feature 1: Add Custom Validation Check

**Where:** In `fill_application()` or `underwriting()`

```python
# Add new verification function
def custom_validation(page, data):
    """Custom business logic validation"""
    field_value = page.get_by_role("textbox", name="Field Name").input_value()
    expected = data["Field Name"]
    
    if field_value != expected:
        fail_test(f"Custom validation failed")
        return False
    
    pass_test(f"Custom validation passed")
    return True

# Call in run()
if not custom_validation(page, data):
    result_record["error"] = "Custom validation failed"
```

### Feature 2: Add New Data Field

**Step 1:** Update CSV to include new column

```csv
Full Name,Date of Birth,...,New_Field
Vinayak,22-04-2004,...,value
```

**Step 2:** Modify `load_test_data_csv()` to parse it

```python
def load_test_data_csv():
    # ... existing code ...
    data["New_Field"] = str(row["New_Field"]).strip()
    return rows
```

**Step 3:** Use in form filling

```python
def fill_application(page, data):
    # ... existing code ...
    page.get_by_role("textbox", name="New Field").fill(
        str(data["New_Field"])
    )
```

**Step 4:** Add to verification

```python
verify_field("New Field", page.get_by_role(...), data["New_Field"])
```

**Step 5:** Include in PDF report

```python
def generate_pdf_report(data, results):
    # ... existing code ...
    data_rows.append(["New Field", data.get("New_Field", "N/A")])
```

### Feature 3: Add Custom Premium Calculation

**Where:** After `calculate_excel_premium()`

```python
def calculate_custom_premium(data, excel_result):
    """Add custom calculations on top of Excel"""
    base = excel_result["premium"]
    
    # Custom calculation
    if data["Annual Income"] > 5000000:
        discount = base * 0.1  # 10% discount for high income
        adjusted_premium = base - discount
    else:
        adjusted_premium = base
    
    return {
        "base_premium": base,
        "discount": discount,
        "final_premium": adjusted_premium
    }

# Use in run()
custom_calc = calculate_custom_premium(data, excel_result)
result_record["custom_premium"] = custom_calc["final_premium"]
```

### Feature 4: Add API Call

**Pattern:**

```python
def custom_api_call(quote_id, data):
    """Call custom API endpoint"""
    endpoint = f"{BASE_URL}/api/custom/{{quote_id}}"
    
    payload = {
        "quote_id": quote_id,
        "applicant_name": data["Full Name"]
    }
    
    try:
        response = requests.post(
            endpoint,
            json=payload,
            timeout=10
        )
        response.raise_for_status()
        return response.json()
    except requests.exceptions.RequestException as e:
        fail_test(f"API call failed: {e}")
        return None

# Use in run()
api_result = custom_api_call(quote_id, data)
if api_result:
    result_record["api_data"] = api_result
else:
    result_record["error"] = "API call failed"
```

---

## 🔍 Custom Validations

### Add Validation Check to Results

**In `run()` function:**

```python
# After all operations complete, add to checks list
checks = [
    {
        "name": "UI Premium Match",
        "expected": quote_data["ui_premium"],
        "actual": quote_data["ui_premium"],
        "status": "PASS" if quote_data["ui_premium"] == quote_data["ui_premium"] else "FAIL"
    }
]

# Add custom check
custom_check_pass = validate_custom_logic(data, results)
checks.append({
    "name": "Custom Business Logic",
    "expected": "Expected Value",
    "actual": "Actual Value",
    "status": "PASS" if custom_check_pass else "FAIL"
})

result_record["checks"] = checks
```

### Validation Helper Function

```python
def validate_applicant_eligibility(data):
    """Custom eligibility validation"""
    checks = []
    
    # Check 1: Age requirement
    age = calculate_age(data["Date of Birth"])
    if age >= 18 and age <= 65:
        checks.append(("Age Check", True))
    else:
        checks.append(("Age Check", False))
    
    # Check 2: Income requirement
    if data["Annual Income"] >= 500000:
        checks.append(("Income Check", True))
    else:
        checks.append(("Income Check", False))
    
    # Check 3: Location requirement
    if is_valid_pincode(data["Pincode"]):
        checks.append(("Location Check", True))
    else:
        checks.append(("Location Check", False))
    
    return checks

def calculate_age(dob_string):
    """Helper to calculate age from DOB"""
    # Parse DD-MM-YYYY format
    dob = datetime.strptime(dob_string, "%d-%m-%Y")
    today = datetime.now()
    return today.year - dob.year - (
        (today.month, today.day) < (dob.month, dob.day)
    )
```

---

## 🎨 PDF Customization

### Add New Report Section

```python
def generate_pdf_report(data, results):
    # ... existing code ...
    
    # Add new section
    sections.append(Spacer(1, 0.2 * inch))
    sections.append(Paragraph("Premium Breakdown", section_style))
    
    # Create table with new data
    breakdown_data = [
        ["Base Premium", f"Rs. {results['base_premium']:,}"],
        ["Discount", f"-Rs. {results['discount']:,}"],
        ["Final Premium", f"Rs. {results['final_premium']:,}"]
    ]
    
    breakdown_table = Table(breakdown_data)
    breakdown_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.black),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 12),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 12),
        ("GRID", (0, 0), (-1, -1), 1, colors.black)
    ]))
    
    sections.append(breakdown_table)
    
    # Continue with rest of report...
```

### Custom Styling

```python
# Define custom colors
BRAND_COLOR = colors.HexColor("#1E5631")      # Dark green
SUCCESS_COLOR = colors.HexColor("#27AE60")    # Bright green
ERROR_COLOR = colors.HexColor("#E74C3C")      # Bright red
WARNING_COLOR = colors.HexColor("#F39C12")    # Orange

# Use in tables
style = TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), BRAND_COLOR),
    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
])
```

### Multiple Report Formats

```python
def generate_report_json(data, results):
    """Generate JSON report"""
    report = {
        "applicant": data,
        "results": results,
        "timestamp": datetime.now().isoformat()
    }
    
    with open(f"{OUTPUT_DIR}/report.json", "w") as f:
        json.dump(report, f, indent=2)

def generate_report_html(data, results):
    """Generate HTML report"""
    html = f"""
    <html>
        <head><title>Report for {data['Full Name']}</title></head>
        <body>
            <h1>{data['Full Name']}</h1>
            <p>Status: {results['status']}</p>
            ...
        </body>
    </html>
    """
    
    with open(f"{OUTPUT_DIR}/report.html", "w") as f:
        f.write(html)
```

---

## 🔌 API Integration

### Add OAuth Authentication

```python
class APIClient:
    def __init__(self, client_id, client_secret):
        self.client_id = client_id
        self.client_secret = client_secret
        self.token = None
        self.authenticate()
    
    def authenticate(self):
        """Get OAuth token"""
        payload = {
            "client_id": self.client_id,
            "client_secret": self.client_secret,
            "grant_type": "client_credentials"
        }
        response = requests.post(
            f"{BASE_URL}/oauth/token",
            json=payload
        )
        self.token = response.json()["access_token"]
    
    def get_quote(self, quote_id):
        """Call API with authentication"""
        headers = {"Authorization": f"Bearer {self.token}"}
        response = requests.get(
            f"{BASE_URL}/api/quotes/{quote_id}",
            headers=headers
        )
        return response.json()

# Use in run()
api = APIClient(os.getenv("API_CLIENT_ID"), os.getenv("API_SECRET"))
quote_data = api.get_quote(quote_id)
```

### Error Handling & Retries

```python
def api_call_with_retry(url, max_retries=3, delay=2):
    """API call with retry logic"""
    for attempt in range(max_retries):
        try:
            response = requests.get(url, timeout=10)
            response.raise_for_status()
            return response.json()
        except requests.exceptions.RequestException as e:
            if attempt == max_retries - 1:
                fail_test(f"API failed after {max_retries} attempts: {e}")
                raise
            info(f"Attempt {attempt + 1} failed. Retrying in {delay}s...")
            time.sleep(delay)
```

---

## 🧪 Testing & Debugging

### Unit Testing a Function

```python
import pytest

def test_normalize_money():
    assert normalize_money("₹18,630") == 18630
    assert normalize_money("18,630 / Yearly") == 18630
    assert normalize_money(18630) == 18630
    assert normalize_money(None) is None

def test_load_test_data_csv():
    data = load_test_data_csv()
    assert len(data) > 0
    assert "Full Name" in data[0]
    assert isinstance(data[0]["Annual Income"], int)

# Run tests
# pytest test_*.py -v
```

### Debug a Specific Row

```python
# In run() function, add:
if row_number == 1:  # Only process first row
    debug_mode = True
    HEADLESS = False
    
# Add detailed logging
if debug_mode:
    info(f"Form data: {data}")
    info(f"Quote ID: {quote_id}")
    info(f"Excel result: {excel_result}")
```

### Capture Debug Screenshots

```python
def capture_debug_screenshot(page, name):
    """Capture screenshot for debugging"""
    screenshot_path = OUTPUT_DIR / f"debug_{name}_{datetime.now().isoformat()}.png"
    page.screenshot(path=str(screenshot_path))
    info(f"Screenshot saved: {screenshot_path}")

# Use anywhere in automation
capture_debug_screenshot(page, "form_filled")
```

---

## ⚡ Performance Optimization

### Parallel Processing (Advanced)

```python
from concurrent.futures import ThreadPoolExecutor
import threading

def process_applicant(row_data):
    """Process single applicant"""
    # Run full workflow for one applicant
    return result

# Process multiple applicants in parallel
with ThreadPoolExecutor(max_workers=3) as executor:
    futures = [executor.submit(process_applicant, row) for row in data_rows]
    results = [f.result() for f in futures]
```

### Caching & Memoization

```python
from functools import lru_cache

@lru_cache(maxsize=128)
def get_occupations_list():
    """Cache list of valid occupations"""
    return ["Salaried", "Self-Employed", "Business Owner", ...]

# First call - fetches data
occupations = get_occupations_list()

# Subsequent calls - uses cache
occupations = get_occupations_list()
```

### Database Integration

```python
import sqlite3

class ResultsDB:
    def __init__(self, db_path):
        self.conn = sqlite3.connect(db_path)
        self.create_tables()
    
    def create_tables(self):
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS results (
                id INTEGER PRIMARY KEY,
                quote_id TEXT,
                applicant_name TEXT,
                status TEXT,
                created_at TIMESTAMP
            )
        """)
        self.conn.commit()
    
    def save_result(self, result):
        self.conn.execute("""
            INSERT INTO results VALUES (NULL, ?, ?, ?, datetime('now'))
        """, (result['quote_id'], result['applicant_name'], result['status']))
        self.conn.commit()
    
    def get_results(self):
        cursor = self.conn.execute("SELECT * FROM results")
        return cursor.fetchall()

# Use in run()
db = ResultsDB("results.db")
db.save_result(result_record)
```

---

## 🔄 CI/CD Integration

### GitHub Actions Example

```yaml
# .github/workflows/test.yml
name: Insurance Automation Tests

on:
  schedule:
    - cron: '0 2 * * *'  # Run daily at 2 AM UTC
  push:
    branches: [main]

jobs:
  test:
    runs-on: windows-latest
    steps:
      - uses: actions/checkout@v2
      - uses: actions/setup-python@v2
        with:
          python-version: '3.12'
      - run: pip install -r requirements.txt
      - run: playwright install
      - run: python mango.py
      - name: Upload results
        uses: actions/upload-artifact@v2
        with:
          name: test-results
          path: automation_output/
```

### Docker Support

```dockerfile
FROM python:3.12-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install -r requirements.txt
RUN playwright install

COPY . .
RUN apt-get update && apt-get install -y libxss1

CMD ["python", "mango.py"]
```

```bash
# Build
docker build -t watermelon-insurance .

# Run
docker run -v $(pwd)/automation_output:/app/automation_output watermelon-insurance
```

---

## 📚 Best Practices

### Code Quality

```python
# ✅ Good: Clear variable names
applicant_full_name = data["Full Name"]
annual_income_rupees = data["Annual Income"]

# ❌ Bad: Unclear abbreviations
fn = data["Full Name"]
ai = data["Annual Income"]
```

### Error Handling

```python
# ✅ Good: Specific error handling
try:
    result = calculate_excel_premium(data, quote_id)
except Exception as e:
    fail_test(f"Excel calculation failed: {e}")
    result = None

# ❌ Bad: Generic exception catching
try:
    result = calculate_excel_premium(data, quote_id)
except:
    pass
```

### Documentation

```python
def fill_application(page, data):
    """
    Fill the insurance application form with applicant data.
    
    Args:
        page (playwright.sync_api.Page): Browser page object
        data (dict): Applicant data with required fields:
            - Full Name, Date of Birth, Mobile Number, etc.
    
    Raises:
        RuntimeError: If form field cannot be found or filled
        AssertionError: If field verification fails
    
    Example:
        >>> fill_application(page, {"Full Name": "John Doe", ...})
    """
```

---

## 🎯 Common Extensions

### Extension 1: Multiple Insurance Products

```python
def select_product(page, data):
    """Select insurance product type"""
    product = data.get("Product", "Life Insurance")
    page.get_by_label("Product Type").select_option(product)

# Add to run()
select_product(page, data)
```

### Extension 2: Bulk Email Sending

```python
import smtplib

def send_results_email(recipient, pdf_path):
    """Send PDF report via email"""
    # Setup SMTP
    # Attach PDF
    # Send
    pass

# Call in run()
if result_record["status"] == "PASS":
    send_results_email(data["Email Address"], pdf_path)
```

### Extension 3: Webhook Integration

```python
def send_webhook(event, data):
    """Send webhook to external system"""
    payload = {"event": event, "data": data}
    requests.post("https://webhook-url.com/", json=payload)

# Use in run()
send_webhook("application_submitted", result_record)
```

---

## 📞 Questions?

Refer to:
- [README.md](README.md) - Complete API reference
- [CONFIGURATION.md](CONFIGURATION.md) - All configurable options
- Code comments in mango.py - Inline documentation

---

**Last Updated:** August 13, 2026  
**Status:** Developer Ready ✅
