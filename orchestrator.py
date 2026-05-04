# orchestrator.py
# Wires the full SGXWFFD pipeline: download → extract → generate.

import sys
import logging

import config
from scraper import download
from extractor import extract
from file_generator import FileGenerator

logger = logging.getLogger(__name__)


def main():
    """Run the full pipeline. Returns 0 on success, 1 on failure."""
    logging.basicConfig(
        stream=sys.stdout,
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )

    # Silence noisy third-party loggers
    for noisy in ('selenium', 'selenium.webdriver', 'urllib3',
                   'urllib3.connectionpool'):
        logging.getLogger(noisy).setLevel(logging.WARNING)

    try:
        logger.info('=== SGXWFFD pipeline started ===')
        logger.info(f'Timestamp: {config.RUN_TIMESTAMP}')
        logger.info(f'Source:    {config.BASE_URL}')
        logger.info(f'Master:   {config.MASTER_FILE}')

        # ── Step 1: Download ─────────────────────────────────────────────
        logger.info('Step 1: Downloading latest Fund Flow report from SGX...')
        xlsx_path, link_text = download()

        if xlsx_path is None:
            logger.info('No new data to process — pipeline complete (no update)')
            return 0

        logger.info(f'Downloaded: {xlsx_path}')
        logger.info(f'Report: {link_text}')

        # ── Step 2: Extract ──────────────────────────────────────────────
        logger.info('Step 2: Extracting data from Excel...')
        parsed = extract(xlsx_path)

        if not parsed or not parsed.get('data'):
            logger.error('No data extracted — aborting')
            return 1

        week_id   = parsed['week_id']
        data_date = parsed['data_date']
        data      = parsed['data']

        logger.info(
            f'Extracted: {len(data)}/{len(config.SERIES_DEFINITIONS)} '
            f'series for week {week_id} (date: {data_date})'
        )

        # ── Step 3: Generate output files ────────────────────────────────
        logger.info('Step 3: Generating output files...')
        generator = FileGenerator()
        output_files = generator.generate_files(
            week_id, data, config.OUTPUT_RUN_DIR
        )

        # ── Summary ──────────────────────────────────────────────────────
        logger.info('=== SGXWFFD pipeline completed successfully ===')
        logger.info(f'Week:       {week_id}')
        logger.info(f'Output dir: {config.OUTPUT_RUN_DIR}')
        logger.info(f'Latest dir: {config.LATEST_OUTPUT_DIR}')
        logger.info(f'DATA: {output_files["data_file"]}')
        logger.info(f'META: {output_files["meta_file"]}')
        logger.info(f'ZIP:  {output_files["zip_file"]}')

        return 0

    except Exception as e:
        logger.exception(f'Pipeline failed: {e}')
        return 1
