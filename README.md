# SGXWFFD — SGX Fund Flow Weekly Data

Automated pipeline that scrapes the SGX Fund Flow Weekly Tracker from the Singapore Exchange website, extracts Institutional and Retail fund flow data across 12 sectors, and produces SIMBA-standard output files.

## Quick Start

```bash
python main.py
```

The pipeline will:
1. Open the SGX Data Reports page via headless Chrome
2. Find and download the latest "SGX Fund Flow Weekly Tracker" xlsx
3. Extract 26 data series (13 Institutional + 13 Retail) from the latest week
4. Generate DATA, META, and ZIP output files
5. Update the cumulative master CSV

## Source

- **URL**: https://www.sgx.com/research-education/data-reports
- **Report**: "SGX Fund Flow Weekly Tracker (Week of DD Month YYYY)"
- **Format**: xlsx with 3 tabs — Weekly Top 10, Institutional, Retail
- **Frequency**: Weekly (published Mondays)
- **Schedule**: Check hourly from 08:00 UTC every Monday. If missing, check Tuesday, etc.

## Output

Each run produces a timestamped folder + updates the `latest/` folder:

```
output/
├── 20260504_114627/
│   ├── SGXWFFD_WEEKLY_DATA_20260504_114627.xls
│   ├── SGXWFFD_WEEKLY_META_20260504_114627.xls
│   └── SGXWFFD_WEEKLY_20260504_114627.zip
└── latest/
    ├── SGXWFFD_WEEKLY_DATA_latest.xls
    ├── SGXWFFD_WEEKLY_META_latest.xls
    └── SGXWFFD_WEEKLY_latest.zip
```

### DATA file

| Row | Content |
|-----|---------|
| 0 | Series codes (e.g. `SGXWFFD.INST.OVER.W`) |
| 1 | Descriptions (e.g. `Institutional, Overall`) |
| 2 | Week ID + 26 float values (e.g. `2026-17`, `-379.373...`) |

One data row per run. The master CSV (`Master data/Master_SGXWFFD_DATA.csv`) accumulates all weeks.

### META file

26 rows of series metadata (CODE, CODE_MNEMONIC, DESCRIPTION, FREQUENCY=W, MULTIPLIER=6, DATA_UNIT=SGD, COUNTRY=SGP, etc.)

## 26 Data Series

| # | Code | Description |
|---|------|-------------|
| 1 | SGXWFFD.INST.OVER.W | Institutional, Overall |
| 2-13 | SGXWFFD.INST.*.W | Institutional by sector (12 sectors) |
| 14 | SGXWFFD.RETAIL.OVER.W | Retail, Overall |
| 15-26 | SGXWFFD.RETAIL.*.W | Retail by sector (12 sectors) |

Sectors: Consumer Cyclicals, Consumer Non-Cyclicals, Energy/Oil & Gas, Financial Services, Healthcare, Industrials, Materials & Resources, Real Estate (excl. REITs), REITs, Technology (Hardware/Software), Telcos, Utilities.

## Week ID Calculation

The date from the source (e.g. `2026-04-27`) is converted to a week identifier using:

```
day_of_year = (date - Jan 1).days + 1
week_number = ceil(day_of_year / 7)
result = "YYYY-WW"  (e.g. "2026-17")
```

## Configuration (config.py)

| Setting | Default | Description |
|---------|---------|-------------|
| `HEADLESS_MODE` | `True` | Run Chrome headless (always True in Docker) |
| `SKIP_TRACKER_CHECK` | `False` | Set `True` to force re-download even if same report |
| `WAIT_TIMEOUT` | `60` | Selenium wait timeout in seconds |
| `DOWNLOAD_WAIT_TIME` | `120` | Max wait for file download in seconds |

## Duplicate Detection

Two independent safeguards:

1. **Download tracker** (`download_tracker.json`): Compares the latest report link text on the SGX page against the last downloaded report. Skips download if identical. Bypass with `SKIP_TRACKER_CHECK = True`.

2. **Master CSV dedup**: Before appending, checks if the week ID already exists in the master. Skips if duplicate. Always active regardless of tracker setting.

## File Structure

```
SGXWFFD_Runbook/
├── config.py            # All constants, series definitions, column mappings
├── scraper.py           # Selenium stealth browser automation
├── extractor.py         # Excel parsing, tab identification, data extraction
├── file_generator.py    # DATA/META/ZIP generation + master CSV
├── orchestrator.py      # Pipeline wiring
├── main.py              # Entry point
├── download_tracker.json
├── CLAUDE.md            # Full technical context for AI sessions
├── downloads/           # Timestamped download folders
├── output/              # Timestamped output + latest/
├── Master data/         # Cumulative master CSV
└── Project_information/ # Reference files, screenshots, samples
```

## Environment

- **Dev**: Windows 11, Python 3.11
- **Production**: Docker (Linux Ubuntu), Python 3.11
- All packages pre-installed in Docker (selenium, selenium-stealth, openpyxl, xlwt, pandas, requests, etc.)
- Entry point: `python main.py`
- No `requirements.txt` needed
