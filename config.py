# config.py
# SGXWFFD — SGX Fund Flow Weekly Data (Institutional & Retail)
# All constants, paths, column mappings, and settings

import os
import json
import math
import pandas as pd
from datetime import datetime

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR  = os.path.join(BASE_DIR, 'downloads')
OUTPUT_DIR    = os.path.join(BASE_DIR, 'output')
MASTER_DIR    = os.path.join(BASE_DIR, 'Master data')
MASTER_FILE   = os.path.join(MASTER_DIR, 'Master_SGXWFFD_DATA.csv')

# ── Timestamped folders ──────────────────────────────────────────────────────
RUN_TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')

DOWNLOAD_RUN_DIR  = os.path.join(DOWNLOAD_DIR, RUN_TIMESTAMP)
OUTPUT_RUN_DIR    = os.path.join(OUTPUT_DIR, RUN_TIMESTAMP)
LATEST_OUTPUT_DIR = os.path.join(OUTPUT_DIR, 'latest')

# ── Source ────────────────────────────────────────────────────────────────────
BASE_URL     = 'https://www.sgx.com/research-education/data-reports'
DATASET_NAME = 'SGXWFFD'

# ── Browser ───────────────────────────────────────────────────────────────────
HEADLESS_MODE      = True
WAIT_TIMEOUT       = 60
PAGE_LOAD_DELAY    = 5
DOWNLOAD_WAIT_TIME = 120

# ── Output filenames ─────────────────────────────────────────────────────────
DATA_FILE_PATTERN = 'SGXWFFD_WEEKLY_DATA_{timestamp}.xls'
META_FILE_PATTERN = 'SGXWFFD_WEEKLY_META_{timestamp}.xls'
ZIP_FILE_PATTERN  = 'SGXWFFD_WEEKLY_{timestamp}.zip'

# ── Download tracking ────────────────────────────────────────────────────────
TRACKER_FILE       = os.path.join(BASE_DIR, 'download_tracker.json')
SKIP_TRACKER_CHECK = False   # Set True to bypass the duplicate-download check

# ── Link identification ──────────────────────────────────────────────────────
REPORT_LINK_SELECTOR = 'a.article-list-result-item-link'
FUND_FLOW_KEYWORD    = 'SGX Fund Flow Weekly Tracker'

# =============================================================================
# SERIES DEFINITIONS (absolute order — exact as in DATA output)
# =============================================================================
#
# Each entry: (code_suffix, investor_type, sector_key, description)
# investor_type: 'INST' or 'RETAIL'
# sector_key: column header keyword in source Excel
# description: exact description as it appears in DATA/META output
#
# DATA column order: INST.OVER, 12 INST sectors, RETAIL.OVER, 12 RETAIL sectors

SERIES_DEFINITIONS = [
    # ── Institutional ─────────────────────────────────────────────────────
    ('INST.OVER',         'INST',   'Overall',                      'Institutional, Overall'),
    ('INST.CONSCYCL',     'INST',   'Consumer Cyclicals',           'Institutional, Consumer Cyclicals'),
    ('INST.NONCONSCYCL',  'INST',   'Consumer Non-Cyclicals',       'Institutional, Consumer Non-Cyclicals'),
    ('INST.ENERGY',       'INST',   'Energy',                       'Institutional, Energy/\n  Oil & Gas'),
    ('INST.FINSERV',      'INST',   'Financial Services',           'Institutional, Financial Services'),
    ('INST.HEALTH',       'INST',   'Health',                       'Institutional, Health\n  care'),
    ('INST.INDUST',       'INST',   'Industrials',                  'Institutional, Industrials'),
    ('INST.MATRES',       'INST',   'Materials',                    'Institutional, Materials & Resources'),
    ('INST.REALEST',      'INST',   'Real Estate',                  'Institutional, Real Estate (excl. REITs)'),
    ('INST.REIT',         'INST',   'REITs',                        'Institutional, REITs'),
    ('INST.TECH',         'INST',   'Technology',                   'Institutional, Technology (Hardware/\n  Software)'),
    ('INST.TELCOS',       'INST',   'Telcos',                       'Institutional, Telcos'),
    ('INST.UTIL',         'INST',   'Utilities',                    'Institutional, Utilities'),
    # ── Retail ────────────────────────────────────────────────────────────
    ('RETAIL.OVER',       'RETAIL', 'Overall',                      'Retail, Overall'),
    ('RETAIL.CONSCYCL',   'RETAIL', 'Consumer Cyclicals',           'Retail, Consumer Cyclicals'),
    ('RETAIL.NONCONSCYCL','RETAIL', 'Consumer Non-Cyclicals',       'Retail, Consumer Non-Cyclicals'),
    ('RETAIL.ENERGY',     'RETAIL', 'Energy',                       'Retail, Energy/\n  Oil & Gas'),
    ('RETAIL.FINSERV',    'RETAIL', 'Financial Services',           'Retail, Financial Services'),
    ('RETAIL.HEALTH',     'RETAIL', 'Health',                       'Retail, Health\n  care'),
    ('RETAIL.INDUST',     'RETAIL', 'Industrials',                  'Retail, Industrials'),
    ('RETAIL.MATRES',     'RETAIL', 'Materials',                    'Retail, Materials & Resources'),
    ('RETAIL.REALEST',    'RETAIL', 'Real Estate',                  'Retail, Real Estate (excl. REITs)'),
    ('RETAIL.REIT',       'RETAIL', 'REITs',                        'Retail, REITs'),
    ('RETAIL.TECH',       'RETAIL', 'Technology',                   'Retail, Technology (Hardware/\n  Software)'),
    ('RETAIL.TELCOS',     'RETAIL', 'Telcos',                       'Retail, Telcos'),
    ('RETAIL.UTIL',       'RETAIL', 'Utilities',                    'Retail, Utilities'),
]

# ── META series order (sectors first, then overalls at end) ──────────────────
META_SERIES_ORDER = [
    # 12 Institutional sectors
    'INST.CONSCYCL', 'INST.NONCONSCYCL', 'INST.ENERGY', 'INST.FINSERV',
    'INST.HEALTH', 'INST.INDUST', 'INST.MATRES', 'INST.REALEST',
    'INST.REIT', 'INST.TECH', 'INST.TELCOS', 'INST.UTIL',
    # 12 Retail sectors
    'RETAIL.CONSCYCL', 'RETAIL.NONCONSCYCL', 'RETAIL.ENERGY', 'RETAIL.FINSERV',
    'RETAIL.HEALTH', 'RETAIL.INDUST', 'RETAIL.MATRES', 'RETAIL.REALEST',
    'RETAIL.REIT', 'RETAIL.TECH', 'RETAIL.TELCOS', 'RETAIL.UTIL',
    # Overalls at end
    'INST.OVER', 'RETAIL.OVER',
]

# ── Derived lookup structures ────────────────────────────────────────────────
SERIES_CODES = [
    f'{DATASET_NAME}.{suffix}.W' for suffix, _, _, _ in SERIES_DEFINITIONS
]

SERIES_CODE_MNEMONICS = [
    f'{DATASET_NAME}.{suffix}' for suffix, _, _, _ in SERIES_DEFINITIONS
]

SERIES_DESCRIPTIONS = [
    desc for _, _, _, desc in SERIES_DEFINITIONS
]

# Suffix → index in SERIES_DEFINITIONS (for quick lookup)
SUFFIX_TO_INDEX = {
    suffix: idx for idx, (suffix, _, _, _) in enumerate(SERIES_DEFINITIONS)
}

# Build lookup: suffix → (code, mnemonic, description)
SUFFIX_TO_INFO = {}
for idx, (suffix, inv_type, sector_key, desc) in enumerate(SERIES_DEFINITIONS):
    SUFFIX_TO_INFO[suffix] = {
        'code':      SERIES_CODES[idx],
        'mnemonic':  SERIES_CODE_MNEMONICS[idx],
        'desc':      desc,
        'inv_type':  inv_type,
        'sector_key': sector_key,
        'index':     idx,
    }

# =============================================================================
# SOURCE EXCEL MAPPING
# =============================================================================
# The source Excel has columns: A=Overall, B=Date, C-N=Sectors
# Sector headers in source (normalized keywords for dynamic matching):

SOURCE_SECTOR_KEYWORDS = [
    'Consumer Cyclicals',
    'Consumer Non-Cyclicals',
    'Energy',
    'Financial Services',
    'Health',
    'Industrials',
    'Materials',
    'Real Estate',
    'REITs',
    'Technology',
    'Telcos',
    'Utilities',
]

# Maps a source sector keyword to the corresponding suffix fragment
SECTOR_KEYWORD_TO_SUFFIX = {
    'Consumer Cyclicals':   'CONSCYCL',
    'Consumer Non-Cyclicals': 'NONCONSCYCL',
    'Energy':               'ENERGY',
    'Financial Services':   'FINSERV',
    'Health':               'HEALTH',
    'Industrials':          'INDUST',
    'Materials':            'MATRES',
    'Real Estate':          'REALEST',
    'REITs':                'REIT',
    'Technology':           'TECH',
    'Telcos':               'TELCOS',
    'Utilities':            'UTIL',
}

# =============================================================================
# WEEK NUMBER CALCULATION
# =============================================================================

def calculate_week_id(dt):
    """
    Calculate the SIMBA week identifier from a date.
    Formula: YEAR(date) & "-" & TEXT(ROUNDUP((date - DATE(YEAR,1,1) + 1) / 7, 0), "00")
    Example: 2026-04-27 → "2026-17"
    """
    from datetime import date as date_type
    if isinstance(dt, datetime):
        d = dt.date()
    elif isinstance(dt, date_type):
        d = dt
    else:
        raise ValueError(f'Expected date or datetime, got {type(dt)}')

    day_of_year = (d - date_type(d.year, 1, 1)).days + 1
    week_num = math.ceil(day_of_year / 7)
    return f'{d.year}-{week_num:02d}'

# =============================================================================
# META FILE CONFIGURATION
# =============================================================================

METADATA_COLUMNS = [
    'CODE',
    'CODE_MNEMONIC',
    'DESCRIPTION',
    'FREQUENCY',
    'WEEKLY_FRQ_ENDDATE',
    'MULTIPLIER',
    'AGGREGATION_TYPE',
    'UNIT_TYPE',
    'DATA_TYPE',
    'DATA_UNIT',
    'SEASONALLY_ADJUSTED',
    'ANNUALIZED',
    'PROVIDER_MEASURE_URL',
    'PROVIDER',
    'SOURCE',
    'SOURCE_DESCRIPTION',
    'COUNTRY',
    'DATASET',
]

METADATA_DEFAULTS = {
    'FREQUENCY':            'W',
    'WEEKLY_FRQ_ENDDATE':   'W1',
    'MULTIPLIER':           6,
    'AGGREGATION_TYPE':     'SUM',
    'UNIT_TYPE':            'FLOW',
    'DATA_TYPE':            'CURRENCY',
    'DATA_UNIT':            'SGD',
    'SEASONALLY_ADJUSTED':  'NSA',
    'ANNUALIZED':           False,
    'PROVIDER_MEASURE_URL': BASE_URL,
    'PROVIDER':             'AfricaAI',
    'SOURCE':               'SGX',
    'SOURCE_DESCRIPTION':   'Singapore Exchange',
    'COUNTRY':              'SGP',
    'DATASET':              DATASET_NAME,
}

# =============================================================================
# MASTER DATA
# =============================================================================

def get_last_master_week():
    """Read the master CSV and return the last week ID present (e.g. '2026-17')."""
    if not os.path.exists(MASTER_FILE):
        return None
    try:
        df = pd.read_csv(MASTER_FILE, header=[0, 1])
        if df.empty:
            return None
        week_col = df.columns[0]
        weeks = df[week_col].dropna().tolist()
        return str(weeks[-1]) if weeks else None
    except Exception:
        return None

# =============================================================================
# DOWNLOAD TRACKER
# =============================================================================

def load_tracker():
    """Load the download tracker JSON."""
    if os.path.exists(TRACKER_FILE):
        with open(TRACKER_FILE, 'r') as f:
            return json.load(f)
    return {}

def save_tracker(data):
    """Save the download tracker JSON."""
    with open(TRACKER_FILE, 'w') as f:
        json.dump(data, f, indent=2)
