# file_generator.py
# Generate DATA (.xls), META (.xls), and ZIP output files for SGXWFFD.
# Also updates the master CSV with new data.

import os
import shutil
import zipfile
import logging

import xlwt
import pandas as pd

import config

logger = logging.getLogger(__name__)


class FileGenerator:
    """
    Generates SIMBA-standard output files:
      - DATA file: 2 header rows (codes + descriptions) + data rows
      - META file: one row per series with standard metadata columns
      - ZIP file: contains both DATA and META
    Output goes to timestamped folder + 'latest' folder.
    Master CSV is updated with new week's data.
    """

    def __init__(self):
        self.logger = logger

    # ─────────────────────────────────────────────────────────────────────
    # DATA file
    # ─────────────────────────────────────────────────────────────────────

    def create_data_file(self, week_data, output_path):
        """
        Create the DATA Excel file.

        Layout:
            Row 0: [' '] | SGXWFFD.INST.OVER.W | SGXWFFD.INST.CONSCYCL.W | ...
            Row 1: [' '] | Institutional, Overall | Institutional, Consumer Cyclicals | ...
            Row 2: 2026-17 | -379.373... | -7.858... | ...

        Args:
            week_data: dict {week_id: {series_index: float_value, ...}, ...}
            output_path: full path for the output .xls file
        """
        self.logger.info('Creating DATA file...')

        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet('DATA')

        num_series = len(config.SERIES_DEFINITIONS)

        # Row 0: series codes
        sheet.write(0, 0, ' ')
        for col_idx in range(num_series):
            sheet.write(0, col_idx + 1, config.SERIES_CODES[col_idx])

        # Row 1: series descriptions
        sheet.write(1, 0, '')
        for col_idx in range(num_series):
            sheet.write(1, col_idx + 1, config.SERIES_DESCRIPTIONS[col_idx])

        # Data rows (one per week, sorted)
        weeks = sorted(week_data.keys())
        for row_offset, week_id in enumerate(weeks):
            row_idx = row_offset + 2
            sheet.write(row_idx, 0, week_id)

            data = week_data[week_id]
            for col_idx in range(num_series):
                value = data.get(col_idx)
                if value is not None:
                    # Write raw float to preserve full decimal precision
                    sheet.write(row_idx, col_idx + 1, value)

        workbook.save(output_path)

        self.logger.info(
            f'DATA file saved: {output_path}  |  '
            f'{len(weeks)} weeks x {num_series} series'
        )
        return output_path

    # ─────────────────────────────────────────────────────────────────────
    # META file
    # ─────────────────────────────────────────────────────────────────────

    def create_meta_file(self, output_path):
        """
        Create the META Excel file. One row per series.
        Uses META_SERIES_ORDER for row ordering (sectors first, overalls at end).
        """
        self.logger.info('Creating META file...')

        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet('META')

        # Header row
        for col_idx, col_name in enumerate(config.METADATA_COLUMNS):
            sheet.write(0, col_idx, col_name)

        # Data rows in META order
        for row_offset, suffix in enumerate(config.META_SERIES_ORDER):
            row_idx = row_offset + 1

            info = config.SUFFIX_TO_INFO[suffix]

            row_data = {
                'CODE':                 info['code'],
                'CODE_MNEMONIC':        info['mnemonic'],
                'DESCRIPTION':          info['desc'],
            }
            # Add all defaults
            for key, val in config.METADATA_DEFAULTS.items():
                row_data[key] = val

            for col_idx, col_name in enumerate(config.METADATA_COLUMNS):
                value = row_data.get(col_name, '')
                sheet.write(row_idx, col_idx, value)

        workbook.save(output_path)

        self.logger.info(
            f'META file saved: {output_path}  |  '
            f'{len(config.META_SERIES_ORDER)} series'
        )
        return output_path

    # ─────────────────────────────────────────────────────────────────────
    # ZIP file
    # ─────────────────────────────────────────────────────────────────────

    def create_zip_file(self, data_file, meta_file, zip_path):
        """Bundle DATA and META files into a single ZIP."""
        self.logger.info(f'Creating ZIP: {zip_path}')

        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.write(data_file, os.path.basename(data_file))
            zf.write(meta_file, os.path.basename(meta_file))

        self.logger.info('ZIP created')
        return zip_path

    # ─────────────────────────────────────────────────────────────────────
    # Master data update
    # ─────────────────────────────────────────────────────────────────────

    def update_master(self, week_id, new_data):
        """
        Append new week's data to the master CSV.

        Args:
            week_id: str (e.g. '2026-17')
            new_data: dict {series_index: float_value, ...}
        """
        master_path = config.MASTER_FILE
        os.makedirs(os.path.dirname(master_path), exist_ok=True)
        self.logger.info(f'Updating master: {master_path}')

        codes = config.SERIES_CODES
        descriptions = config.SERIES_DESCRIPTIONS
        num_series = len(config.SERIES_DEFINITIONS)

        if os.path.exists(master_path):
            # Read existing master (2 header rows + data rows)
            df = pd.read_csv(master_path, header=None)

            # Check if week already exists (skip header rows)
            for i in range(2, len(df)):
                if str(df.iloc[i, 0]).strip() == str(week_id).strip():
                    self.logger.info(f'Week {week_id} already in master — skipping')
                    return
        else:
            # Create new master with 2 header rows
            header_row_0 = [' '] + codes
            header_row_1 = [''] + descriptions
            df = pd.DataFrame([header_row_0, header_row_1])

        # Build new data row with full precision
        new_row = [week_id]
        for idx in range(num_series):
            value = new_data.get(idx)
            if value is not None:
                # Store with full decimal precision
                new_row.append(repr(value))
            else:
                new_row.append('')

        df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        df.to_csv(master_path, index=False, header=False)

        self.logger.info(f'Master updated with week {week_id}')

    # ─────────────────────────────────────────────────────────────────────
    # Generate all outputs
    # ─────────────────────────────────────────────────────────────────────

    def generate_files(self, week_id, new_data, output_dir):
        """
        Generate DATA, META, and ZIP files.

        Args:
            week_id: str (e.g. '2026-17')
            new_data: dict {series_index: float_value, ...}
            output_dir: timestamped output directory

        Returns:
            dict with paths to all created files
        """
        os.makedirs(output_dir, exist_ok=True)

        # Build week_data dict for the DATA file
        # Include only the current week (weekly data, not cumulative like annual)
        week_data = {week_id: new_data}

        timestamp = config.RUN_TIMESTAMP

        data_filename = config.DATA_FILE_PATTERN.format(timestamp=timestamp)
        meta_filename = config.META_FILE_PATTERN.format(timestamp=timestamp)
        zip_filename  = config.ZIP_FILE_PATTERN.format(timestamp=timestamp)

        data_path = os.path.join(output_dir, data_filename)
        meta_path = os.path.join(output_dir, meta_filename)
        zip_path  = os.path.join(output_dir, zip_filename)

        # Create files
        self.create_data_file(week_data, data_path)
        self.create_meta_file(meta_path)
        self.create_zip_file(data_path, meta_path, zip_path)

        # Copy to 'latest' folder
        latest_dir = config.LATEST_OUTPUT_DIR
        os.makedirs(latest_dir, exist_ok=True)

        latest_data = os.path.join(latest_dir, 'SGXWFFD_WEEKLY_DATA_latest.xls')
        latest_meta = os.path.join(latest_dir, 'SGXWFFD_WEEKLY_META_latest.xls')
        latest_zip  = os.path.join(latest_dir, 'SGXWFFD_WEEKLY_latest.zip')

        shutil.copy2(data_path, latest_data)
        shutil.copy2(meta_path, latest_meta)
        shutil.copy2(zip_path, latest_zip)

        self.logger.info(f'Files copied to latest: {latest_dir}')

        # Update master
        self.update_master(week_id, new_data)

        return {
            'data_file':   data_path,
            'meta_file':   meta_path,
            'zip_file':    zip_path,
            'latest_data': latest_data,
            'latest_meta': latest_meta,
            'latest_zip':  latest_zip,
        }
