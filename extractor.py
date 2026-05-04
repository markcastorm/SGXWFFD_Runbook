# extractor.py
# Parse the downloaded SGX Fund Flow Weekly Tracker Excel file.
# Dynamically identifies Institutional and Retail tabs, finds the latest
# date row, and extracts values with full decimal precision.

import os
import logging
from datetime import datetime, date

import openpyxl

import config

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# Tab identification
# ─────────────────────────────────────────────────────────────────────────────

def _identify_tabs(workbook):
    """
    Dynamically identify the Institutional and Retail tabs.

    Strategy:
    1. Primary: match tab name containing 'Institutional' or 'Retail'
    2. Fallback: scan cell content for 'Institutional Investors' or
       'Retail Investors' keywords

    Returns:
        dict: {'institutional': sheet_name, 'retail': sheet_name}
    """
    sheet_names = workbook.sheetnames
    result = {'institutional': None, 'retail': None}

    # Primary: match by tab name
    for name in sheet_names:
        lower = name.lower().strip()
        if 'institutional' in lower and result['institutional'] is None:
            result['institutional'] = name
        elif 'retail' in lower and result['retail'] is None:
            result['retail'] = name

    # Fallback: scan content if names don't match
    for tab_type, keyword in [('institutional', 'institutional'),
                               ('retail', 'retail')]:
        if result[tab_type] is not None:
            continue

        logger.info(f'Tab name match failed for {tab_type} — scanning content...')

        for name in sheet_names:
            ws = workbook[name]
            # Scan first 5 rows for identifying keyword
            for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
                for cell_val in row:
                    if cell_val and isinstance(cell_val, str):
                        if keyword in cell_val.lower():
                            result[tab_type] = name
                            logger.info(f'Found {tab_type} tab by content: {name}')
                            break
                if result[tab_type]:
                    break
            if result[tab_type]:
                break

    if not result['institutional']:
        raise RuntimeError('Could not identify Institutional tab')
    if not result['retail']:
        raise RuntimeError('Could not identify Retail tab')

    logger.info(f'Identified tabs — Institutional: "{result["institutional"]}", '
                f'Retail: "{result["retail"]}"')
    return result


# ─────────────────────────────────────────────────────────────────────────────
# Locate date column and latest date row
# ─────────────────────────────────────────────────────────────────────────────

def _find_date_column(ws):
    """
    Dynamically find which column contains date values.
    Scans the first few data rows for datetime objects.

    Returns:
        int: 0-based column index of the date column
    """
    for row in ws.iter_rows(min_row=2, max_row=min(10, ws.max_row), values_only=False):
        for cell in row:
            if isinstance(cell.value, (datetime, date)):
                col_idx = cell.column - 1  # 0-based
                logger.debug(f'Date column found at index {col_idx} (col {cell.column})')
                return col_idx

    raise RuntimeError('Could not find date column in worksheet')


def _find_latest_date_row(ws, date_col_idx):
    """
    Find the row with the latest (most recent) date in the date column.

    Returns:
        tuple: (row_index_1based, latest_date)
    """
    latest_date = None
    latest_row = None

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=False):
        cell = row[date_col_idx]
        val = cell.value
        if isinstance(val, datetime):
            d = val.date() if hasattr(val, 'date') else val
        elif isinstance(val, date):
            d = val
        else:
            continue

        if latest_date is None or d > latest_date:
            latest_date = d
            latest_row = cell.row

    if latest_row is None:
        raise RuntimeError('No date values found in worksheet')

    logger.info(f'Latest date: {latest_date} (row {latest_row})')
    return latest_row, latest_date


# ─────────────────────────────────────────────────────────────────────────────
# Map header columns to sector keys
# ─────────────────────────────────────────────────────────────────────────────

def _build_column_map(ws, date_col_idx):
    """
    Build a mapping from sector keyword to column index by scanning the header row.
    Also identifies the 'Overall' column (typically column A, before the date column).

    Returns:
        dict: {sector_keyword_or_'Overall': col_index_0based}
    """
    col_map = {}

    # Scan header row (row 2 typically has the column labels)
    header_row = 2
    for row in ws.iter_rows(min_row=header_row, max_row=header_row, values_only=False):
        for cell in row:
            val = cell.value
            if not val or not isinstance(val, str):
                continue

            # Normalize: collapse whitespace/newlines
            normalized = ' '.join(val.replace('\n', ' ').split()).strip()
            col_idx = cell.column - 1  # 0-based

            # Skip the date column itself
            if col_idx == date_col_idx:
                continue

            # Try to match against known sector keywords
            for keyword in config.SOURCE_SECTOR_KEYWORDS:
                if keyword.lower() in normalized.lower():
                    if keyword not in col_map:
                        col_map[keyword] = col_idx
                    break

    # Identify the Overall column: column A (index 0) if it has numeric data
    # Overall is the column before the date column, or specifically column A
    # which contains the sum formula
    for row in ws.iter_rows(min_row=3, max_row=min(10, ws.max_row), values_only=False):
        for cell in row:
            col_idx = cell.column - 1
            if col_idx == date_col_idx:
                continue
            if col_idx in col_map.values():
                continue
            if isinstance(cell.value, (int, float)) and col_idx < date_col_idx:
                col_map['Overall'] = col_idx
                break
        if 'Overall' in col_map:
            break

    logger.info(f'Column map: {col_map}')
    return col_map


# ─────────────────────────────────────────────────────────────────────────────
# Extract data from a single tab
# ─────────────────────────────────────────────────────────────────────────────

def _extract_tab_data(ws, investor_prefix):
    """
    Extract the latest week's data from a single worksheet.

    Args:
        ws: openpyxl worksheet
        investor_prefix: 'INST' or 'RETAIL'

    Returns:
        dict: {series_index: float_value, ...}
    """
    # Find date column
    date_col_idx = _find_date_column(ws)

    # Find latest date row
    latest_row, latest_date = _find_latest_date_row(ws, date_col_idx)

    # Build column-to-sector map
    col_map = _build_column_map(ws, date_col_idx)

    # Extract values from the latest row
    data = {}
    row_cells = list(ws.iter_rows(min_row=latest_row, max_row=latest_row,
                                   values_only=False))[0]

    for sector_keyword, col_idx in col_map.items():
        cell = row_cells[col_idx]
        value = cell.value

        if value is None:
            continue

        if not isinstance(value, (int, float)):
            continue

        # Map to the correct series index
        if sector_keyword == 'Overall':
            suffix = f'{investor_prefix}.OVER'
        else:
            suffix_fragment = config.SECTOR_KEYWORD_TO_SUFFIX.get(sector_keyword)
            if not suffix_fragment:
                logger.warning(f'Unknown sector keyword: {sector_keyword}')
                continue
            suffix = f'{investor_prefix}.{suffix_fragment}'

        series_idx = config.SUFFIX_TO_INDEX.get(suffix)
        if series_idx is None:
            logger.warning(f'No series index for suffix: {suffix}')
            continue

        # Store the raw float value — preserve full precision
        data[series_idx] = float(value)
        logger.debug(f'{suffix} = {value}')

    return data, latest_date


# ─────────────────────────────────────────────────────────────────────────────
# Public API
# ─────────────────────────────────────────────────────────────────────────────

def extract(file_path):
    """
    Parse the SGX Fund Flow Weekly Tracker Excel file.
    Extracts data from both Institutional and Retail tabs.

    Args:
        file_path: path to the downloaded .xlsx file

    Returns:
        dict: {
            'week_id': str (e.g. '2026-17'),
            'data_date': date object,
            'data': {series_index: float_value, ...}  (26 entries)
        }
    """
    logger.info(f'Extracting data from: {file_path}')

    # Open with data_only=True to read formula results (e.g. Overall SUM)
    wb = openpyxl.load_workbook(file_path, data_only=True)

    # Identify tabs dynamically
    tabs = _identify_tabs(wb)

    # Extract from Institutional tab
    logger.info(f'Processing Institutional tab: "{tabs["institutional"]}"')
    ws_inst = wb[tabs['institutional']]
    inst_data, inst_date = _extract_tab_data(ws_inst, 'INST')
    logger.info(f'Institutional: {len(inst_data)} values extracted')

    # Extract from Retail tab
    logger.info(f'Processing Retail tab: "{tabs["retail"]}"')
    ws_retail = wb[tabs['retail']]
    retail_data, retail_date = _extract_tab_data(ws_retail, 'RETAIL')
    logger.info(f'Retail: {len(retail_data)} values extracted')

    # Use the latest date from either tab (should be the same)
    data_date = max(inst_date, retail_date)

    # Calculate week ID
    week_id = config.calculate_week_id(data_date)
    logger.info(f'Data date: {data_date} -> Week ID: {week_id}')

    # Merge both tabs' data
    all_data = {}
    all_data.update(inst_data)
    all_data.update(retail_data)

    logger.info(f'Total series extracted: {len(all_data)}/{len(config.SERIES_DEFINITIONS)}')

    wb.close()

    return {
        'week_id':   week_id,
        'data_date': data_date,
        'data':      all_data,
    }
