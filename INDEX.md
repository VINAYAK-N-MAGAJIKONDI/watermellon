# 📚 Watermelon Life Insurance - Master Documentation Guide

Welcome to the Watermelon Life Insurance Test Automation Suite! This guide helps you navigate all documentation and get started quickly.

---

## 📖 Documentation Files

### 🚀 For Quick Start (Read First!)

**[SETUP.md](SETUP.md)** - 5-minute quick setup guide
- ✅ Step-by-step installation
- ✅ Dependency installation
- ✅ First run checklist
- ✅ Quick troubleshooting
- **Start here if you're in a hurry!**

### 📘 For Complete Reference

**[README.md](README.md)** - Comprehensive documentation
- ✅ All features explained
- ✅ Complete function reference
- ✅ Input/output formats
- ✅ Detailed troubleshooting
- ✅ Performance metrics
- **Read this for deep understanding**

### ⚙️ For Advanced Customization

**[CONFIGURATION.md](CONFIGURATION.md)** - Configuration reference
- ✅ All tunable parameters
- ✅ URL/environment setup
- ✅ PDF styling customization
- ✅ Performance optimization
- ✅ Environment-specific configs
- **Read this when you want to customize**

### 📝 For Data Input

**[test_data_template.csv](test_data_template.csv)** - CSV template
- ✅ Example data (2 applicants)
- ✅ Correct column headers
- ✅ Correct data formats
- ✅ Copy and customize for your data
- **Use this as starting point for your test data**

---

## 🎯 Quick Navigation by Goal

### Goal: "I want to run this right now"
1. Open [SETUP.md](SETUP.md)
2. Follow Steps 1-5
3. Run `python mango.py`
⏱️ **5 minutes**

### Goal: "I want to understand what this does"
1. Read [README.md](README.md#project-overview)
2. Review [Functions Reference](README.md#-functions-reference)
3. Look at generated PDF reports in `automation_output/`
⏱️ **30 minutes**

### Goal: "I want to customize the automation"
1. Read [CONFIGURATION.md](CONFIGURATION.md)
2. Modify settings in `mango.py`
3. Customize `generate_pdf_report()` function
4. Test with [test_data_template.csv](test_data_template.csv)
⏱️ **1-2 hours**

### Goal: "I need to fix an error"
1. Check [README.md - Troubleshooting](README.md#-troubleshooting)
2. Check [SETUP.md - Quick Fixes](SETUP.md#troubleshooting-quick-fixes)
3. Enable debug mode: `HEADLESS = False` in mango.py
4. Run again with browser visible
⏱️ **15-30 minutes**

### Goal: "I want to add more applicants"
1. Copy [test_data_template.csv](test_data_template.csv) content
2. Add your applicants as new rows
3. Save as `test_data.csv`
4. Run `python mango.py`
⏱️ **5-10 minutes**

---

## 📂 File Structure

```
watermellon/
│
├── 📚 Documentation
│   ├── README.md                    ← Complete reference
│   ├── SETUP.md                     ← Quick setup (START HERE!)
│   ├── CONFIGURATION.md             ← Advanced customization
│   └── INDEX.md                     ← This file
│
├── 📊 Data Files
│   ├── test_data.csv               ← Your test data (create/customize)
│   ├── test_data_template.csv      ← Template to copy from
│   └── Watermelon_Premium_Calculator.xlsx  ← Excel calculator
│
├── 🐍 Python Scripts
│   └── mango.py                    ← Main automation script
│
├── 📋 Requirements
│   └── requirements.txt             ← Python dependencies
│
└── 📤 Outputs (auto-created)
    └── automation_output/
        ├── test_result.json         ← Master results
        ├── test_result_row_N.json   ← Per-applicant results
        ├── *_report.pdf             ← PDF reports (one per applicant)
        ├── WLI*.pdf                 ← Downloaded quote PDFs
        └── failure_screenshot_*.png ← Screenshots on error
```

---

## 🔄 Typical Workflow

### First Time Users

```
1. Read SETUP.md (5 min)
   ↓
2. Install dependencies (pip install -r requirements.txt)
   ↓
3. Verify installation (python -m playwright install)
   ↓
4. Create test_data.csv from template
   ↓
5. Run script (python mango.py)
   ↓
6. Check outputs in automation_output/
   ↓
7. Review README.md for more details
```

### Experienced Users

```
1. Customize test_data.csv
   ↓
2. Modify config in mango.py (if needed)
   ↓
3. Run python mango.py
   ↓
4. Review test_result.json for results
   ↓
5. Check generated PDF reports
```

### Advanced Users

```
1. Read CONFIGURATION.md
   ↓
2. Customize mango.py (colors, fields, logic)
   ↓
3. Modify generate_pdf_report() for custom styling
   ↓
4. Add custom validation checks
   ↓
5. Integrate with external systems (CI/CD, dashboards)
```

---

## 📊 What You'll Get

After running the automation, you'll have:

### 1. JSON Results Files
**Location:** `automation_output/test_result.json`

```json
{
  "total_rows": 2,
  "passed_rows": 2,
  "failed_rows": 0,
  "rows": [
    {
      "row_number": 1,
      "applicant_name": "Vinayak Magajikondi",
      "status": "PASS",
      "quote_id": "WLI107228193086",
      "policy_number": "POL107460385932",
      "checks": [...]
    }
  ]
}
```

### 2. Professional PDF Reports
**Location:** `automation_output/{Name}_{QuoteID}_report.pdf`

Includes:
- ✅ Applicant details
- ✅ Plan information
- ✅ Test results
- ✅ Premium validations
- ✅ Policy approval status

### 3. Diagnostic Logs
**In Console Output:**

```
[INFO] Full Name: Expected='Vinayak' | Actual='Vinayak'
[PASS] Full Name populated correctly
[INFO] Annual Income: Expected='1300000' | Actual='1,300,000'
[PASS] Annual Income populated correctly
```

---

## 🎓 Learning Path

### Beginner (1-2 hours)
- [ ] Read SETUP.md
- [ ] Run the script once
- [ ] Review generated PDF reports
- [ ] Check test_result.json

### Intermediate (2-4 hours)
- [ ] Read README.md completely
- [ ] Modify test_data.csv
- [ ] Run with multiple applicants
- [ ] Review all output files
- [ ] Enable debug mode

### Advanced (4+ hours)
- [ ] Read CONFIGURATION.md
- [ ] Customize PDF styling
- [ ] Modify function logic
- [ ] Add new validation checks
- [ ] Integrate with CI/CD

---

## ❓ Frequently Asked Questions

### Q: Where do I put my test data?
**A:** Create `test_data.csv` in the project root. Use [test_data_template.csv](test_data_template.csv) as reference.

### Q: How do I run the script?
**A:** Open PowerShell and run: `python mango.py`

### Q: Where are the results?
**A:** Check `automation_output/` directory for PDF reports and JSON results.

### Q: How do I customize the PDF report?
**A:** See [CONFIGURATION.md - PDF Report Customization](CONFIGURATION.md#pdf-report-customization)

### Q: Why is my applicant failing?
**A:** See [README.md - Troubleshooting](README.md#-troubleshooting) or check JSON results for error details.

### Q: Can I change the colors/styling?
**A:** Yes! See [CONFIGURATION.md - PDF Report Customization](CONFIGURATION.md#pdf-report-customization)

### Q: How do I debug an issue?
**A:** Set `HEADLESS = False` in mango.py to see browser automation in action.

### Q: Can I use this on Mac/Linux?
**A:** Yes! Works on Windows, Mac, and Linux. See [SETUP.md](SETUP.md)

### Q: What versions of Python are supported?
**A:** Python 3.10+ (tested with 3.12)

---

## 🔧 Technology Stack

| Component | Technology | Purpose |
|-----------|-----------|---------|
| Web Automation | Playwright | Form filling, navigation |
| Excel Integration | xlwings | Premium calculations |
| PDF Processing | pypdf | Quote PDF reading |
| PDF Generation | ReportLab | Report generation |
| Data Format | CSV | Test data input |
| API Communication | requests | Quote/Policy APIs |
| Runtime | Python 3.10+ | Execution engine |

---

## 📞 Support Resources

### Documentation
- ✅ [README.md](README.md) - Complete reference
- ✅ [SETUP.md](SETUP.md) - Quick start
- ✅ [CONFIGURATION.md](CONFIGURATION.md) - Advanced config

### Example Files
- ✅ [test_data_template.csv](test_data_template.csv) - Sample data
- ✅ [requirements.txt](requirements.txt) - Dependencies

### Debugging
- Check `automation_output/test_result_row_N.json` for error details
- Enable `HEADLESS = False` to see browser
- Look for `[FAIL]` messages in console output

---

## 🚀 Getting Started Right Now

### Option 1: Fast Track (5 minutes)

```bash
# Step 1: Install dependencies
pip install -r requirements.txt
playwright install

# Step 2: Copy template data
copy test_data_template.csv test_data.csv

# Step 3: Run!
python mango.py
```

### Option 2: Detailed Setup (15 minutes)

1. Open [SETUP.md](SETUP.md)
2. Follow steps 1-5
3. Customize test_data.csv
4. Run the script

### Option 3: Learn First (30 minutes)

1. Read [README.md - Project Overview](README.md#project-overview)
2. Read [SETUP.md](SETUP.md)
3. Review function explanations in [README.md](README.md#-functions-reference)
4. Run the script
5. Explore outputs

---

## 📈 Expected Results

Running the automation with the default test data should produce:

| Metric | Value |
|--------|-------|
| Total Applicants | 2 |
| Expected Pass Rate | 100% |
| Execution Time | ~60-90 seconds |
| PDF Reports Generated | 2 |
| JSON Result Files | 3 |
| Output Files | 7-10 |

If you get different results, see [Troubleshooting](README.md#-troubleshooting).

---

## ✅ Verification Checklist

After setup, verify:

- [ ] Python 3.10+ installed (`python --version`)
- [ ] All dependencies installed (`pip list | grep playwright`)
- [ ] test_data.csv exists and has data
- [ ] Excel calculator file exists
- [ ] No error messages when running `python mango.py`
- [ ] PDF reports generated in automation_output/
- [ ] test_result.json created with results
- [ ] All statuses show "PASS"

---

## 🎉 Success Criteria

You've successfully set up the automation when:

1. ✅ Script runs without errors
2. ✅ PDF reports are generated
3. ✅ test_result.json shows "PASS" status
4. ✅ All premiums match between UI, Excel, and PDF
5. ✅ Policy numbers are issued
6. ✅ You understand the output structure

---

## 🔗 Quick Links

| Document | Purpose | When to Read |
|----------|---------|--------------|
| [SETUP.md](SETUP.md) | Installation & first run | First time setup |
| [README.md](README.md) | Complete reference | Deep learning |
| [CONFIGURATION.md](CONFIGURATION.md) | Advanced customization | Customizing settings |
| [test_data_template.csv](test_data_template.csv) | Example data | Creating test data |
| [requirements.txt](requirements.txt) | Dependencies | Installing packages |

---

## 📝 Notes

- All URLs are configurable in [CONFIGURATION.md](CONFIGURATION.md)
- All timeouts can be adjusted in [CONFIGURATION.md](CONFIGURATION.md)
- PDF styling customizable in [CONFIGURATION.md](CONFIGURATION.md)
- Full function API in [README.md](README.md#-functions-reference)

---

## 🎓 Next Steps

1. **Right Now**: Run [SETUP.md](SETUP.md) steps 1-5
2. **Next**: Customize [test_data_template.csv](test_data_template.csv)
3. **Then**: Execute `python mango.py`
4. **Finally**: Review outputs and [README.md](README.md)

---

**Last Updated:** August 13, 2026  
**Status:** Production Ready ✅  
**Version:** 1.0

---

**Questions?** Check the relevant documentation file above or the [Troubleshooting section](README.md#-troubleshooting) in README.md
