# 🚀 Quick Setup Guide

Get started with Watermelon Life Insurance automation in 5 minutes!

---

## Step 1: Verify Python Installation

Open PowerShell (Windows) or Terminal (Mac/Linux) and check:

```bash
python --version
```

You should see Python 3.10 or higher. If not, [download Python](https://www.python.org/downloads/).

---

## Step 2: Install All Dependencies

Run this ONE command:

```bash
pip install -r requirements.txt
```

This installs:
- 🎬 Playwright (browser automation)
- 📊 xlwings (Excel integration)
- 📄 pypdf (PDF reading)
- 📋 reportlab (PDF generation)
- 🌐 requests (API calls)

---

## Step 3: Install Playwright Browsers

After pip install completes, run:

```bash
playwright install chromium
```

This downloads the browser needed for automation (~150MB).

---

## Step 4: Prepare Your Files

You need these files in your project directory:

### ✅ Required Files

1. **test_data.csv** - Your applicant data
   - [See CSV format in README.md](README.md#csv-file-test_datacsv)
   - Example:
     ```csv
     Full Name,Date of Birth,Mobile Number,Email Address,Smoking Status,Annual Income,Occupation,Pincode,Employee of Watermelon Life,Life Cover,Policy Term,Premium Frequency
     Vinayak Magajikondi,22-04-2004,9620611246,vinayakmagajikondi61@gmail.com,No Smoking,1300000,Self-Employed,560056,true,50000000,30,Yearly
     ```

2. **Watermelon_Premium_Calculator.xlsx** - Excel calculator
   - Must have "Premium Calculator" sheet
   - Should be provided with this project
   - Contains formulas for premium calculation

3. **mango.py** - Main automation script
   - Already in your project

4. **README.md** - Full documentation (this project)

### ✅ Auto-Created on First Run

- **automation_output/** - Directory for all outputs
  - PDF reports
  - JSON results
  - Screenshots

---

## Step 5: Run the Script!

```bash
python mango.py
```

The script will:
1. Read all rows from test_data.csv
2. Process each applicant through the full workflow
3. Generate PDF reports
4. Create JSON results
5. Display progress in console

---

## What You'll See

```
======================================================================
LOADING TEST DATA FROM CSV
======================================================================
[INFO] Loaded 2 rows from test_data.csv

======================================================================
PROCESSING ROW 1 OF 2: Vinayak Magajikondi
======================================================================
[INFO] Application data loaded from CSV...
[PASS] All application text fields populated...
...
[Final Summary]
Total Rows Processed: 2
Passed: 2
Failed: 0
Results saved to: automation_output/test_result.json
```

---

## Outputs Generated

After running, check `automation_output/` for:

### 📊 JSON Results
- `test_result.json` - Master summary
- `test_result_row_1.json` - Detailed row results
- `test_result_row_2.json` - Detailed row results

### 📄 PDF Reports
- `Vinayak_Magajikondi_WLI*.pdf` - Applicant 1 report
- `Rajesh_Kumar_WLI*.pdf` - Applicant 2 report

### 🖼️ Quote PDFs
- `WLI*.pdf` - Downloaded quote documents

---

## Troubleshooting Quick Fixes

### ❌ "ModuleNotFoundError"
```bash
pip install -r requirements.txt
playwright install
```

### ❌ "test_data.csv not found"
- Create `test_data.csv` with applicant data
- [See CSV format in README](README.md#csv-file-test_datacsv)

### ❌ "No empty row available in calculator"
- The Excel calculator rows 2-202 are full
- Clear some rows or create a backup

### ❌ Occupation error
Valid occupations are:
- Salaried
- Self-Employed
- Business Owner
- Consultant
- Government Employee
- Homemaker
- Student

Use exact spelling from list above.

### ❌ Life Cover error
Valid amounts (in ₹):
- 5000000
- 10000000
- 15000000
- 25000000
- 50000000

---

## Next Steps

1. ✅ [Read the full README.md](README.md) for detailed documentation
2. ✅ Review generated PDF reports in `automation_output/`
3. ✅ Check `test_result.json` for detailed test results
4. ✅ Modify `test_data.csv` to test different applicants
5. ✅ Customize PDF report styling in `generate_pdf_report()` function

---

## Tips & Tricks

### 👀 See Browser Automation
Set in mango.py:
```python
HEADLESS = False
```
This shows the browser instead of running in background.

### ⏱️ Increase Timeout (if slow)
Set in mango.py:
```python
TIMEOUT = 30_000  # 30 seconds instead of 20
```

### 📝 Debug a Single Row
Modify load_test_data_csv() to return only one row during development.

### 🔄 Reprocess Without CSV Changes
Modify the `run()` function to skip re-reading CSV on each execution.

---

## Support

For detailed information:
- 📖 See [README.md](README.md) - Full documentation
- 🔧 See [Functions Reference](README.md#-functions-reference)
- ❓ See [Troubleshooting](README.md#-troubleshooting)

---

**You're all set! Run `python mango.py` to start automating!** 🎉
