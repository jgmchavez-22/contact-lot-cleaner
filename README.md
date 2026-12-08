# Contact Lot Cleaner // Telephony & CRM Lead Normalizer

> Automated dual-interface utility (Python CLI + Zero-Dependency Client-Side Web Application) that standardizes B2B contact lists, normalizes phone numbers for auto-dialers, infers geographic regions, decomposes full names, screens job titles against custom Do-Not-Call (DNC) lists, and provides an interactive remediation dashboard for removed phone records.

[![CI](https://github.com/jgmchavez-22/contact-lot-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/jgmchavez-22/contact-lot-cleaner/actions)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](https://opensource.org/licenses/MIT)
[![Python: 3.10+](https://img.shields.io/badge/Python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-blue)](https://www.python.org/)
[![JavaScript: ES6+](https://img.shields.io/badge/JavaScript-ES6+-F7DF1E?logo=javascript&logoColor=black)](https://developer.mozilla.org/en-US/docs/Web/JavaScript)
[![SheetJS](https://img.shields.io/badge/SheetJS-0.18.5-green)](https://sheetjs.com/)

---

## 📋 Overview

### The Problem
Outbound sales operations and telephony campaigns require clean, standardized lead lots structured strictly for CRM auto-dialer engines. Raw lead exports typically suffer from:
1. **Unformatted Phone Numbers:** Inconsistent punctuation, missing country calling codes, or local trunk prefixes that cause auto-dialers to fail or trigger costly misdials.
2. **Unsplit Names:** Combined "Full Name" strings that break CRM personalization tokens and email outreach templates.
3. **Non-Target Job Titles:** Leads containing disqualified roles (e.g., interns, students, assistants) that waste outbound agent hours.
4. **Mismatched Column Schemas:** Manual column realignment, dialer prefix assignment, and region tagging that require hours of repetitive spreadsheet work.
5. **Over-Aggressive Sanitization:** Discarding valid secondary contact numbers without an audit trail or recovery path.

### The Solution
**Contact Lot Cleaner** automates this end-to-end normalization pipeline in an 8-stage sequence. It is available both as an automated Python CLI pipeline and as a zero-dependency in-browser web application featuring an interactive **Deleted Phone Numbers Remediation Dashboard**.

---

## ⚡ 8-Stage Normalization Pipeline

1. **Dialer Status Ingestion:** Automatically injects `Upload` (`Yes`) and `Result Code` (`New`) columns for all non-empty contact rows.
2. **Name Decomposition:** Parses `Full Name` into dedicated `First Name` and `Last Name` fields.
3. **Country-Specific Phone Validation:** Validates contact numbers against target country codes using `libphonenumber`. Discards out-of-region numbers unless it is the contact's sole phone record (flagged as `Number outside specified country`).
4. **Auto-Dialer Normalization:** Strips formatting symbols (`+`, `(`, `)`, `-`, spaces) to yield clean digit sequences with prefixed country codes across up to 3 priority lines (`Phone`, `Phone 2`, `Phone3`).
5. **Geographic Region Mapping:** Automatically maps country names to operational regional territories (`SEA`, `ANZ`, `Europe`, `North America`, `MEA`, `DACH`, `UKI`, `BAN`, `FSE`, etc.).
6. **Job Title Screening:** Matches contact titles against custom exclusion lists (`excluded_titles.txt`), automatically tagging disqualified leads as `DNC - Not Target Job Title`.
7. **Multi-Key Sorting:** Sorts records deterministically across `Phone`, `Phone 2`, `Phone3`, `Company Name`, and `Country`.
8. **Dialer Schema Standardization:** Re-orders columns into a production-ready CRM sequence.

---

## 🔍 Interactive Deleted Numbers Dashboard (Web App)

The web application includes a real-time phone number audit and remediation dashboard:
- **Audit Logging:** Every phone number removed or disqualified during cleaning is logged with the contact's name, company, stripped number string, and specific removal reason (e.g., non-target country, invalid format, duplicate number).
- **Search & Filter:** Search instantly across contact name, company, or phone digits, and filter by disqualification reason.
- **Granular Restoration:** One-click **Restore** button re-inserts a false-positive number back into the contact's open phone slots (`Phone`, `Phone 2`, `Phone3`). When all three are full it takes `Phone3`, and the number it replaces is listed as *Swapped out by restore* so it can be swapped back.
- **Bulk Restoration:** One-click **Restore All Visible** button restores all filtered records simultaneously.
- **Dynamic Re-export:** The preview table and downloadable Excel workbook update immediately upon restoration.

---

## 🗂️ Repository Structure

```
contact-lot-cleaner/
├── .github/
│   └── workflows/
│       └── ci.yml             # GitHub Actions CI workflow (Python 3.10-3.13 matrix)
├── tests/
│   ├── __init__.py
│   └── test_cleaner.py        # Automated unit tests for cleaner pipeline
├── contact_lot_cleaner.py     # Standalone Python CLI pipeline (Pandas & Phonenumbers)
├── contact_lot_cleaner.html   # Zero-install client-side web application (SheetJS)
├── excluded_titles.txt        # Custom DNC / disqualified job title filter list
├── libphonenumber-max.js      # Full international telephony library for web runtime
├── xlsx.full.min.js           # Client-side workbook parser & generator
├── requirements.txt           # Python CLI runtime dependencies
├── LICENSE                    # MIT License
└── README.md                  # Project documentation
```

---

## 🚀 Getting Started

### Option 1: Zero-Install Browser Application

1. Double-click or open `contact_lot_cleaner.html` in any modern web browser (Chrome, Edge, Firefox, Safari).
2. Drag and drop your `.xlsx` or `.csv` contact spreadsheet.
3. Specify your target campaign country or countries (comma-separated).
4. Review the real-time preview and inspect any removed numbers in the **Deleted Phone Numbers** panel.
5. Click **Download Cleaned Lot** to receive your dialer-ready `.xlsx` workbook.

### Option 2: Python Terminal CLI

1. **Clone the repository:**
   ```bash
   git clone https://github.com/jgmchavez-22/contact-lot-cleaner.git
   cd contact-lot-cleaner
   ```

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the script:**
   ```bash
   python contact_lot_cleaner.py
   ```
   The interactive CLI will prompt for the input spreadsheet path and target country.

---

## 🧪 Running Tests

The test suite covers name decomposition, dialer digit extraction, canonical country resolution, regional territory mapping, job title screening, and end-to-end pipeline execution:

```bash
python -m unittest discover tests -v
```

---

## 🛠️ Tech Stack

- **CLI Engine:** Python 3.9–3.14, [Pandas](https://pandas.pydata.org/), [OpenPyXL](https://openpyxl.readthedocs.io/), [python-calamine](https://github.com/dimastbk/python-calamine) (legacy `.xls`), [Phonenumbers](https://github.com/daviddrysdale/python-phonenumbers)
- **Web Interface:** HTML5, CSS3, JavaScript (ES6+)
- **Telephony Parsing:** Google's `libphonenumber`
- **Spreadsheet Processing:** SheetJS (`xlsx.full.min.js`)
- **CI / Testing:** GitHub Actions Matrix CI, Python `unittest`

---

## 🔒 Security & Privacy

All file parsing, lead processing, and phone number normalization in the web application occur **100% locally in your client browser session** via JavaScript. No customer datasets, lead records, company names, or phone numbers are ever transmitted across a network or stored on external servers.

---

## 📄 License

This project is licensed under the [MIT License](LICENSE) &copy; 2026 Jan Gabriel Chavez.
