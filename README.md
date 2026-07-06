# DMARC Lead Generator & Checker

A comprehensive suite of tools designed to extract company websites and phone numbers, run DMARC email spoofing vulnerability checks on their domains, and generate structured, color-coded Excel sheets organized by city.

This repository contains two scripts tailored to different workflows:
1. **Manual Paste Version (`dmarc_manual.py`)**: For when you already have copy-pasted text/leads and want to process them in batches.
2. **Automated Scraper Version (`dmarc_auto.py`)**: A high-speed, parallelized Google Maps scraper that queries lists of cities, extracts domains and phone numbers in the background, checks DMARC, and saves progress automatically.

---

## Features

- **DNS & DMARC Checker**: Queries public TXT records to find `v=dmarc1` configurations.
- **Grade & Color Coding**:
  - `EXPOSED` (Red): No DMARC record. Highly vulnerable to spoofing.
  - `WEAK` (Yellow): Policy is `p=none` (not enforcing).
  - `PARTIAL` (Plain Text): Policy is `p=quarantine`.
  - `PROTECTED` (Plain Text): Policy is `p=reject`.
  - `MANAGED` (Plain Text): Domain is managed by a known provider (e.g. Valimail, Dmarcian).
- **Persistent Storage**: Both scripts load existing files first. Running them again adds/updates entries in place without erasing previous data.
- **City Grouping**: The Excel sheet automatically formats companies into city-wise headers, keeping the list extremely readable.
- **Summary Tab**: Dynamically aggregates counts for each DMARC grade and lists counts by city.

---

## Installation

Ensure you have Python 3.8+ installed.

### 1. Install Dependencies
Run the following command to install the required libraries:
```bash
pip install dnspython openpyxl playwright
```

### 2. Install Playwright Browsers (Required for `dmarc_auto.py`)
To run the automated scraper, you must download the Chromium browser binaries used for background page scraping:
```bash
playwright install chromium
```

---

## 1. Manual Paste Version (`dmarc_manual.py`)

Best for processing unstructured lists of copy-pasted business profiles. 

### How to use:
1. Open `dmarc_manual.py`.
2. Paste your raw text inside the `DOMAINS` variable:
   ```python
   DOMAINS = """
   Company Name
   (123) 456-7890
   exampledomain.com
   """
   ```
3. Set the `CITY` and `BUSINESS_TYPE` for this batch:
   ```python
   CITY = "Columbus"
   BUSINESS_TYPE = "Real Estate"
   ```
4. Run the script:
   ```bash
   python dmarc_manual.py
   ```
5. An Excel sheet named after the business type (e.g., `Real_Estate_Results.xlsx`) will be generated.

---

## 2. Automated Scraper Version (`dmarc_auto.py`)

Best for large-scale operations. It uses Playwright to scroll through Google Maps results, visits places in parallel, extracts websites and phone numbers, and evaluates DMARC on the fly.

### How to configure:
At the top of `dmarc_auto.py`, define your run settings:
```python
BUSINESS_TYPE = "Law Firms"     # Google Maps search query term
FILE_NAME     = "Law Firms 2"   # (Optional) Save to a specific filename instead of the default query name

# List all the cities you want to scrape, one per line
CITIES = """
Columbus
Cleveland
Phoenix
Tucson
"""
```

### Scraping Settings (Speed Tuning):
You can adjust the speed of the scraper depending on your computer's RAM and internet connection:
```python
HEADLESS      = True    # True = browser runs silently in the background
SCROLL_PAUSE  = 1.2     # Pause between sidebar scrolls (seconds)
MAX_NO_CHANGE = 5       # Scroll limit before assuming all businesses are loaded

WORKERS       = 12      # Number of concurrent tabs visiting place detail pages per city
CITY_WORKERS  = 6       # Number of cities processed concurrently
```
*Increasing `WORKERS` and `CITY_WORKERS` will make the execution significantly faster but requires higher bandwidth and memory.*

### How to run:
```bash
python dmarc_auto.py
```
- The script automatically saves progress **after completing each city**. If you cancel the script mid-run, your partial data is preserved.
- The browser runs entirely in the background (`HEADLESS = True`) without interrupting your screen.
