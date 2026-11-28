# 📍 Business Leads Extractor

> Generate clean, deduplicated B2B lead lists from public business listings and export them to a polished, client-ready Excel workbook, in one command.

![Python](https://img.shields.io/badge/python-3.9%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)
![Status](https://img.shields.io/badge/status-production--ready-brightgreen)

**Author:** [@strawhat-spec](https://github.com/strawhat-spec) · **Repo:** [business-leads-extractor](https://github.com/strawxhat_07/business-leads-extractor)

---

## 📖 Overview

**Business Leads Extractor** is a Python CLI tool that searches public business directory data by **category + location**, enriches each listing with a contact email pulled from the company's own website, cleans and deduplicates the results, and exports a professionally formatted `.xlsx` file.

It ships with two modes:

| Mode | Purpose |
|------|---------|
| **Live Search** | Pulls real public listings from [OpenStreetMap](https://www.openstreetmap.org) (Nominatim + Overpass APIs), with polite rate limiting and user-agent rotation. No API keys, no CAPTCHAs. |
| **Demo Mode** | Fully offline simulation with a live progress bar and 30 realistic synthetic "Dental Clinics in Austin, TX" records. Perfect for screencasts and portfolio demos. |

## ✨ Key Features

- 🔍 **Interactive CLI menu** or scriptable flags (`--demo`, `--query`)
- 🧹 **Auto data cleaning**: standardized phone numbers `(512) 555-0142`, normalized URLs
- 🔁 **Smart deduplication** by phone number *or* name + address
- 📧 **Email enrichment**: scans homepage and "Contact" pages for public emails (junk filtered)
- 🕒 **Polite scraping**: randomized delays, rotating user agents, timeouts, graceful failures
- 📊 **Two-sheet Excel export**
  - `All_Leads`: bold headers, auto-fit columns, frozen header row, filters, clickable website/listing/email links
  - `Summary_Stats`: total leads, with vs. without website, email coverage, average rating, top-rated businesses
- 🛡️ Clean error handling (network errors, locked files, Ctrl+C)

## 🗂️ Extracted Fields

`Business Name` · `Category` · `Phone Number` · `Website URL` · `Email` · `Full Street Address` · `City` · `State/Country` · `Rating` · `Review Count` · `Listing URL`

## 📋 Sample Output

*(Demo Mode data is entirely synthetic. Phone numbers use the reserved fictional 555-01XX range.)*

![Business Leads Excel Output](sample_output.jpg)

> Exact values vary by run; the full demo exports 30 unique leads after removing 2 intentional duplicates.

## 🚀 Installation & Setup

```bash
git clone https://github.com/strawxhat_07/business-leads-extractor.git
cd business-leads-extractor
pip install -r requirements.txt
```

Requires **Python 3.9+**. A virtual environment is recommended:

```bash
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
```

## 💻 Usage

### Interactive Mode

```bash
python leads_extractor.py
```

```
[1] Live Search      - extract real public listings (OpenStreetMap)
[2] Demo / Sample    - instant offline run (30 sample leads)  <- default

Select mode [1/2, Enter = Demo]: 1
Business category / keyword (e.g. "Dental Clinics"): Dentist
Location / city (e.g. "Austin, TX"): Austin, TX
Max results [25]: 25
```

### Demo Mode (offline, ideal for screencasts)

```bash
python leads_extractor.py --demo
```

```
[12/32] Extracting... Hyde Park Dental Care       [#########---------------]  37%
```

### Command-Line Flags

```bash
python leads_extractor.py --query "Real Estate Agencies" --location "Austin, TX" --max 25
python leads_extractor.py -q "Dentist" -l "Denver, CO" -m 50 -o denver_dentists.xlsx
python leads_extractor.py -q "Restaurant" -l "Chicago, IL" --no-email   # faster, skips email scan
```

| Flag | Description |
|------|-------------|
| `--demo` | Run the offline demo |
| `--query`, `-q` | Business category / keyword |
| `--location`, `-l` | City or region |
| `--max`, `-m` | Max results (default `25`) |
| `--output`, `-o` | Output file (default `business_leads.xlsx`) |
| `--no-email` | Skip website email enrichment |

### ℹ️ About Data Sources

Live Mode uses **OpenStreetMap**, an open, crowd-sourced database. Coverage of phone, website, and email fields varies by region, and **OSM does not provide ratings or review counts** (those columns show `N/A` in live mode). Common categories (dentist, restaurant, lawyer, real estate, gym, salon, etc.) are mapped automatically; other keywords fall back to a name search.

Need ratings and reviews? The data-source layer is modular, so a licensed provider such as the official Google Places API can be added in `run_live()`.

## ⚠️ Disclaimer

This tool is intended for **educational and legitimate business-development use with publicly available data**. You are responsible for complying with:

- The terms of service of any data source you query
- Applicable privacy and anti-spam laws (e.g., GDPR, CAN-SPAM, CASL, TCPA)
- Responsible request rates. Do not remove the built-in rate limiting.

Do not use extracted data for harassment, spam, or any unlawful purpose. Demo Mode data is fictional; any resemblance to real businesses is coincidental. The author assumes no liability for misuse.

## 📄 License

Released under the **MIT License**.

```
MIT License

Copyright (c) 2026 strawxhat_07

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

---

⭐ If this project helped you, consider starring the repo. Custom lead-generation work? Reach out via [@strawxhat_07](https://github.com/strawxhat_07).
