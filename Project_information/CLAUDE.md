# SGXWFFD Runbook — Claude Code Context

This file gives a new Claude session full context to work on the SGXWFFD runbook without re-reading every file.

## Project Identity

- **Job Name**: SGXWFFD
- **Full Name**: SGX Fund Flow Weekly Data (Institutional & Retail)
- **Source**: Singapore Exchange (SGX) — https://www.sgx.com/stock-exchange/data-reports
- **Frequency**: Weekly (published Mondays, check hourly from 08:00 UTC)
- **Data Unit**: S$M (Singapore Dollars, Millions)
- **Country**: SGP (Singapore)
- **Currency**: SGD

## Architecture

Follows the standard SIMBA pipeline structure:

```
SGXWFFD_Runbook/
├── config.py           <- All constants, 26 series defs, column mappings, week calc
├── scraper.py          <- Selenium stealth -> SGX Data Reports -> download xlsx
├── extractor.py        <- Dynamic tab ID, latest date row, full-precision extraction
├── file_generator.py   <- DATA/META/ZIP output + master CSV update
├── orchestrator.py     <- Wires download -> extract -> generate (returns 0/1)
├── main.py             <- Entry point: python main.py
├── download_tracker.json <- Tracks last downloaded report to skip duplicates
├── downloads/
│   └── <timestamp>/    <- Downloaded xlsx per run
├── output/
│   ├── <timestamp>/    <- DATA, META, ZIP per run
│   └── latest/         <- Always holds the most recent output
├── Master data/
│   └── Master_SGXWFFD_DATA.csv  <- Cumulative data (all weeks)
├── debug/              <- Auto-created on scraper failure; page_<ts>.html + screenshot_<ts>.png
└── Project_information/         <- Reference files, screenshots, samples
```

## Pipeline Flow (orchestrator.py)

```
Step 1: scraper.download()
  -> Navigate to https://www.sgx.com/stock-exchange/data-reports
  -> Scroll down/up to trigger intersection-observer lazy loading (required in headless mode)
  -> Wait for JS-rendered report list to load (primary: a.article-list-result-item-link, 90s)
  -> Dismiss cookie banner if present
  -> Find first link matching "SGX Fund Flow Weekly Tracker" (CSS selector, XPath text fallback)
  -> Check tracker JSON — skip if same report already downloaded (unless SKIP_TRACKER_CHECK=True)
  -> Download xlsx via requests (fast) with Selenium fallback
  -> Update tracker JSON
  -> On failure: saves debug/page_<ts>.html + debug/screenshot_<ts>.png automatically
  -> Returns (xlsx_path, link_text) or (None, link_text) if no new data

Step 2: extractor.extract(xlsx_path)
  -> Open xlsx with openpyxl (data_only=True to read formula results)
  -> Dynamically identify "Institutional" and "Retail" tabs (name match + content fallback)
  -> For each tab: find date column, find latest date row, build column map from headers
  -> Extract 13 values per tab (Overall + 12 sectors) with full decimal precision
  -> Calculate week ID: YEAR-WEEKNUM using math.ceil(day_of_year / 7)
  -> Returns {'week_id': '2026-17', 'data_date': date, 'data': {idx: float, ...}}

Step 3: file_generator.FileGenerator.generate_files(week_id, data, output_dir)
  -> Creates DATA .xls (2 header rows + 1 data row per run)
  -> Creates META .xls (26 rows with metadata)
  -> Creates ZIP (DATA + META)
  -> Copies all to output/latest/
  -> Appends to Master_SGXWFFD_DATA.csv (skips if week_id already present)
```

## config.py — Key Details

### 26 Series Definitions (absolute column order in DATA output)

```
Index  Code                              Description
-----  --------------------------------  ----------------------------------------
 0     SGXWFFD.INST.OVER.W               Institutional, Overall
 1     SGXWFFD.INST.CONSCYCL.W           Institutional, Consumer Cyclicals
 2     SGXWFFD.INST.NONCONSCYCL.W        Institutional, Consumer Non-Cyclicals
 3     SGXWFFD.INST.ENERGY.W             Institutional, Energy/\n  Oil & Gas
 4     SGXWFFD.INST.FINSERV.W            Institutional, Financial Services
 5     SGXWFFD.INST.HEALTH.W             Institutional, Health\n  care
 6     SGXWFFD.INST.INDUST.W             Institutional, Industrials
 7     SGXWFFD.INST.MATRES.W             Institutional, Materials & Resources
 8     SGXWFFD.INST.REALEST.W            Institutional, Real Estate (excl. REITs)
 9     SGXWFFD.INST.REIT.W               Institutional, REITs
10     SGXWFFD.INST.TECH.W               Institutional, Technology (Hardware/\n  Software)
11     SGXWFFD.INST.TELCOS.W             Institutional, Telcos
12     SGXWFFD.INST.UTIL.W               Institutional, Utilities
13     SGXWFFD.RETAIL.OVER.W             Retail, Overall
14     SGXWFFD.RETAIL.CONSCYCL.W         Retail, Consumer Cyclicals
15     SGXWFFD.RETAIL.NONCONSCYCL.W      Retail, Consumer Non-Cyclicals
16     SGXWFFD.RETAIL.ENERGY.W           Retail, Energy/\n  Oil & Gas
17     SGXWFFD.RETAIL.FINSERV.W          Retail, Financial Services
18     SGXWFFD.RETAIL.HEALTH.W           Retail, Health\n  care
19     SGXWFFD.RETAIL.INDUST.W           Retail, Industrials
20     SGXWFFD.RETAIL.MATRES.W           Retail, Materials & Resources
21     SGXWFFD.RETAIL.REALEST.W          Retail, Real Estate (excl. REITs)
22     SGXWFFD.RETAIL.REIT.W             Retail, REITs
23     SGXWFFD.RETAIL.TECH.W             Retail, Technology (Hardware/\n  Software)
24     SGXWFFD.RETAIL.TELCOS.W           Retail, Telcos
25     SGXWFFD.RETAIL.UTIL.W             Retail, Utilities
```

Descriptions with `\n` are multiline (e.g. "Energy/\n  Oil & Gas") — these are absolute and must not be changed.

### META Series Order (different from DATA)

META file rows: 12 INST sectors, 12 RETAIL sectors, then INST.OVER and RETAIL.OVER at the end. Defined in `META_SERIES_ORDER`.

### Series Code Format

- Full code: `SGXWFFD.<SUFFIX>.W` (e.g. `SGXWFFD.INST.OVER.W`)
- Mnemonic: `SGXWFFD.<SUFFIX>` (e.g. `SGXWFFD.INST.OVER`)

### Week Number Calculation

Formula (matches the Excel formula from the runbook):
```python
day_of_year = (date - Jan1).days + 1
week_num = math.ceil(day_of_year / 7)
result = f"{year}-{week_num:02d}"
```
Example: 2026-04-27 -> day 117 -> 117/7 = 16.71 -> ceil = 17 -> "2026-17"

### Derived Lookup Structures (auto-built from SERIES_DEFINITIONS)

- `SERIES_CODES` — list of 26 full codes
- `SERIES_CODE_MNEMONICS` — list of 26 mnemonics
- `SERIES_DESCRIPTIONS` — list of 26 descriptions
- `SUFFIX_TO_INDEX` — dict mapping suffix -> index (e.g. 'INST.OVER' -> 0)
- `SUFFIX_TO_INFO` — dict mapping suffix -> {code, mnemonic, desc, inv_type, sector_key, index}
- `SECTOR_KEYWORD_TO_SUFFIX` — maps source header keywords to suffix fragments

### Config Flags

- `HEADLESS_MODE = True` — always True in Docker (no display)
- `WAIT_TIMEOUT = 90` — seconds Selenium waits for the report list (90s to handle headless SPA render lag)
- `SKIP_TRACKER_CHECK = False` — set True to force re-download even if report already fetched

## scraper.py — Key Details

### Website Navigation Flow

1. **URL**: `https://www.sgx.com/stock-exchange/data-reports` (changed Dec 2026 — old `research-education/data-reports` now redirects)
2. Page is JS/Angular-rendered — scroll down/up first to trigger intersection-observer lazy loading in headless mode
3. Wait for `a.article-list-result-item-link` elements (90s timeout)
4. Cookie banner dismissed if present
5. Scans all links for text matching `"SGX Fund Flow Weekly Tracker"` (config.FUND_FLOW_KEYWORD)
6. First match = latest report (page lists newest first)
7. Link text format: `SGX Fund Flow Weekly Tracker (Week of 7 Dec 2026)`
8. Download URL pattern: `https://api2.sgx.com/sites/default/files/YYYY-MM/<encoded_filename>.xlsx`

### Selector Fallback Chain (`_REPORT_LINK_FALLBACKS`)

If the primary CSS selector times out, `_wait_for_reports_to_load` immediately checks the following on the already-loaded DOM (no additional wait):

1. `a.article-list-result-item-link` — primary (full 90s wait)
2. `//a[contains(@class,"article-list-result-item")]` — class renamed but substring matches
3. `//a[contains(@href,".xlsx")]` — any xlsx download link
4. `//a[contains(text(),"SGX Fund Flow")]` — text-based, most robust

`_find_fund_flow_link` has the same two-stage approach: CSS selector first, then `//a[contains(text(),"SGX Fund Flow Weekly Tracker")]` XPath fallback.

### Debug Snapshots (`_save_debug_snapshot`)

Called automatically on any scraper exception. Writes to `debug/`:
- `page_<timestamp>.html` — full rendered page source; open in browser to find new selectors
- `screenshot_<timestamp>.png` — visual state of the page at time of failure

### Download Strategy (dual fallback)

1. **requests** (direct HTTP GET) — fastest, works reliably
2. **Selenium** — navigates browser to URL, polls download dir for .xlsx

### Tracker (download_tracker.json)

Stores `last_downloaded_text` to detect new reports. If the link text on the page matches what's stored, the scraper returns `(None, link_text)` and the orchestrator exits cleanly. Bypassed when `SKIP_TRACKER_CHECK = True`.

### Browser Setup

- Selenium stealth with `selenium_stealth` library
- `--headless=new`, `--no-sandbox`, `--disable-dev-shm-usage`
- Suppresses `navigator.webdriver` flag via CDP
- Chrome version detection via `winreg` (Windows) or CLI (Linux)
- Human-like delays: `_human_delay(lo, hi)` with random sleep
- CDP `Page.setDownloadBehavior` for headless downloads

## extractor.py — Key Details

### Source Excel Structure (3 tabs)

- **Weekly Top 10** — not used
- **Institutional** — 4 data rows (last 4 weeks), 14 columns (A=Overall, B=Date, C-N=12 sectors)
- **Retail** — same structure as Institutional

### Dynamic Tab Identification

1. Primary: sheet name contains "Institutional" or "Retail" (case-insensitive)
2. Fallback: scan first 5 rows of each sheet for keyword in cell content

### Dynamic Column Mapping

- Date column: found by scanning for `datetime` objects in data rows
- Sector columns: header row 2 scanned, matched against `SOURCE_SECTOR_KEYWORDS`
- Overall column: identified as the numeric column before the date column (col A)

### Data Extraction

- Latest date row found by comparing all dates in the date column
- Values read from that row for all mapped columns
- `data_only=True` in openpyxl ensures the Overall SUM formula is read as its computed value
- All values stored as raw `float` — full decimal precision preserved

### Source Column Layout (both tabs identical)

```
Col A: Overall (SUM formula of C:N)
Col B: Date (datetime)
Col C: Consumer Cyclicals
Col D: Consumer Non-Cyclicals
Col E: Energy/Oil & Gas
Col F: Financial Services
Col G: Healthcare
Col H: Industrials
Col I: Materials & Resources
Col J: Real Estate (excl. REITs)
Col K: REITs
Col L: Technology (Hardware/Software)
Col M: Telcos
Col N: Utilities
```

## file_generator.py — Key Details

### DATA File Layout (.xls via xlwt)

```
Row 0: [' '] | SGXWFFD.INST.OVER.W | SGXWFFD.INST.CONSCYCL.W | ...  (26 codes)
Row 1: ['']  | Institutional, Overall | Institutional, Consumer Cyclicals | ...  (26 descriptions)
Row 2: 2026-17 | -379.373... | -7.858... | ...  (26 float values)
```

- Always 1 data row per run (current week only — not cumulative)
- Values are raw floats (full decimal precision in .xls)

### META File Layout (.xls via xlwt)

- Header row: CODE, CODE_MNEMONIC, DESCRIPTION, FREQUENCY, WEEKLY_FRQ_ENDDATE, MULTIPLIER, AGGREGATION_TYPE, UNIT_TYPE, DATA_TYPE, DATA_UNIT, SEASONALLY_ADJUSTED, ANNUALIZED, PROVIDER_MEASURE_URL, PROVIDER, SOURCE, SOURCE_DESCRIPTION, COUNTRY, DATASET
- 26 data rows in META_SERIES_ORDER (sectors first, overalls last)
- Static metadata: FREQUENCY=W, WEEKLY_FRQ_ENDDATE=W1, MULTIPLIER=6, AGGREGATION_TYPE=SUM, UNIT_TYPE=FLOW, DATA_TYPE=CURRENCY, DATA_UNIT=SGD, COUNTRY=SGP, SOURCE=SGX, PROVIDER=AfricaAI

### Master CSV Layout

- Row 0: series codes (header)
- Row 1: series descriptions (header)
- Row 2+: data rows, one per week, with `repr(float)` for full precision
- Duplicate week check prevents re-appending the same week_id

### Output File Naming

- Timestamped: `SGXWFFD_WEEKLY_DATA_20260504_114627.xls`
- Latest: `SGXWFFD_WEEKLY_DATA_latest.xls`
- ZIP bundles DATA + META

## Environment

- **Dev**: Windows 11, Python 3.11
- **Production**: Docker (Linux Ubuntu), Python 3.11
- All packages pre-installed in Docker image (no requirements.txt needed)
- Entry point: `python main.py`
- Uses `os.path.join()` everywhere — no hardcoded paths
- `winreg` import guarded with `sys.platform == 'win32'` check

## Known Quirks

1. **Overall column uses SUM formula**: `openpyxl(data_only=True)` reads the cached value. If a file was never opened in Excel (no cached values), Overall would be `None`. All SGX-published files have cached values.
2. **Multiline descriptions**: Three descriptions contain `\n` (Energy, Health, Technology). These are absolute and stored exactly as-is in config.
3. **Stale .crdownload in downloads/**: Selenium's initial page load may create a stale HTML partial file. Harmless — the actual xlsx downloads via requests.
4. **Master CSV stores floats as strings**: Because of the 2 text header rows, pandas reads all values as strings. Full precision is preserved via `repr()`.
5. **DATA file has 1 row per run**: Unlike annual runbooks that include previous year, this weekly runbook outputs only the current week. The master CSV accumulates all weeks.
6. **Headless lazy-load**: The SGX data-reports page uses intersection observers that don't fire in headless Chrome unless the browser scrolls. `_wait_for_reports_to_load` scrolls down then back up before waiting for elements.
7. **SGX URL changed Dec 2026**: Page moved from `research-education/data-reports` to `stock-exchange/data-reports`. If the scraper breaks with a timeout in `_wait_for_reports_to_load`, check `driver.current_url` in the logs and update `BASE_URL` in config.py.

## Reference Architecture

This runbook follows the same SIMBA pipeline pattern as:
- `D:\Projects\SIMBA-RUNBOOKS\TLIAD_Runbook\` (annual, PDF source)
- `D:\Projects\SIMBA-RUNBOOKS\Runbook_RELPRCLVLINDX\` (reference skeleton in PIPELINE_PROMPT.md)

Same structure: config.py, scraper.py, extractor.py, file_generator.py, orchestrator.py, main.py
Same output: DATA .xls, META .xls, ZIP, master CSV update, timestamped + latest folders
Same environment: Windows dev, Docker Linux production, all packages pre-installed
