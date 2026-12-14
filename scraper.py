# scraper.py
# Downloads the latest "SGX Fund Flow Weekly Tracker" Excel file
# from the SGX Data Reports page using Selenium stealth.

import os
import sys
import time
import glob
import logging
import subprocess
import random
import re
from urllib.parse import unquote

import config

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# Chrome version detection (Windows dev + Linux Docker)
# ─────────────────────────────────────────────────────────────────────────────

def get_chrome_version():
    """Detect Chrome major version — works on Windows (dev) and Linux (Docker)."""
    if sys.platform == 'win32':
        try:
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r'Software\Google\Chrome\BLBeacon',
            )
            return winreg.QueryValueEx(key, 'version')[0].split('.')[0]
        except Exception:
            pass
    for cmd in ['google-chrome', 'google-chrome-stable',
                'chromium', 'chromium-browser']:
        try:
            out = subprocess.check_output(
                [cmd, '--version'], stderr=subprocess.DEVNULL
            ).decode()
            return out.strip().split()[-1].split('.')[0]
        except Exception:
            continue
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Helper: wait utilities
# ─────────────────────────────────────────────────────────────────────────────

def _human_delay(lo=0.4, hi=1.2):
    """Small random pause to mimic human speed."""
    time.sleep(random.uniform(lo, hi))


def _wait_and_click(driver, by, value, timeout=None, description='element'):
    """Wait for an element to be clickable, scroll into view, then click."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    el = wait.until(EC.element_to_be_clickable((by, value)))
    driver.execute_script('arguments[0].scrollIntoView({block:"center"});', el)
    _human_delay()
    el.click()
    logger.debug(f'Clicked: {description}')
    return el


def _wait_for(driver, by, value, timeout=None, description='element'):
    """Wait for element presence and return it."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    el = wait.until(EC.presence_of_element_located((by, value)))
    logger.debug(f'Found: {description}')
    return el


# ─────────────────────────────────────────────────────────────────────────────
# Build driver
# ─────────────────────────────────────────────────────────────────────────────

def _build_driver(download_dir):
    """Create a Selenium stealth Chrome driver configured for file download."""
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    try:
        from selenium_stealth import stealth
    except ImportError:
        stealth = None

    abs_dl = os.path.abspath(download_dir)
    os.makedirs(abs_dl, exist_ok=True)

    opts = Options()
    if config.HEADLESS_MODE:
        opts.add_argument('--headless=new')
        opts.add_argument('--disable-gpu')

    opts.add_argument('--no-sandbox')
    opts.add_argument('--disable-dev-shm-usage')
    opts.add_argument('--window-size=1920,1080')
    opts.add_argument('--disable-blink-features=AutomationControlled')
    opts.add_argument(
        'user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/131.0.0.0 Safari/537.36'
    )

    prefs = {
        'download.default_directory': abs_dl,
        'download.prompt_for_download': False,
        'download.directory_upgrade': True,
        'safebrowsing.enabled': False,
    }
    opts.add_experimental_option('prefs', prefs)
    opts.add_experimental_option('excludeSwitches', ['enable-automation'])
    opts.add_experimental_option('useAutomationExtension', False)

    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(config.WAIT_TIMEOUT * 2)

    # Enable downloads in headless mode
    driver.execute_cdp_cmd('Page.setDownloadBehavior', {
        'behavior': 'allow',
        'downloadPath': abs_dl,
    })

    # Apply selenium-stealth if available
    if stealth is not None:
        stealth(
            driver,
            languages=['en-US', 'en'],
            vendor='Google Inc.',
            platform='Win32',
            webgl_vendor='Intel Inc.',
            renderer='Intel Iris OpenGL Engine',
            fix_hairline=True,
        )
        logger.info('Selenium stealth applied')

    # Suppress navigator.webdriver flag
    driver.execute_cdp_cmd(
        'Page.addScriptToEvaluateOnNewDocument',
        {'source': 'Object.defineProperty(navigator,"webdriver",'
                    '{get:()=>undefined})'},
    )

    logger.info(f'Chrome driver ready — download dir: {abs_dl}')
    return driver


# ─────────────────────────────────────────────────────────────────────────────
# Find the latest Fund Flow Weekly Tracker link
# ─────────────────────────────────────────────────────────────────────────────

def _find_fund_flow_link(driver):
    """
    Scan the Data Reports page for the latest 'SGX Fund Flow Weekly Tracker'
    link. Returns (link_text, href_url) or raises RuntimeError.
    """
    from selenium.webdriver.common.by import By

    logger.info('Searching for latest Fund Flow Weekly Tracker link...')

    # Collect candidate links — try CSS selector first, XPath text-search second
    candidate_elements = driver.find_elements(By.CSS_SELECTOR, config.REPORT_LINK_SELECTOR)
    if not candidate_elements:
        logger.warning(
            f'CSS selector returned no elements ({config.REPORT_LINK_SELECTOR}), '
            f'falling back to XPath text search'
        )
        candidate_elements = driver.find_elements(
            By.XPATH,
            f'//a[contains(text(),"{config.FUND_FLOW_KEYWORD}")]'
        )

    fund_flow_links = []
    for link in candidate_elements:
        text = (link.text or '').strip()
        href = link.get_attribute('href') or ''

        if config.FUND_FLOW_KEYWORD.lower() in text.lower():
            fund_flow_links.append((text, href))
            logger.debug(f'Found Fund Flow link: {text}')

    if not fund_flow_links:
        raise RuntimeError(
            f'No "{config.FUND_FLOW_KEYWORD}" links found on the page'
        )

    # The first match is the latest (page lists newest first)
    latest_text, latest_href = fund_flow_links[0]
    logger.info(f'Latest report: {latest_text}')
    logger.info(f'Download URL: {latest_href}')

    return latest_text, latest_href


def _parse_report_date_from_text(link_text):
    """
    Extract the date portion from a link like:
    'SGX Fund Flow Weekly Tracker (Week of 27 April 2026)'
    Returns the date string 'Week of 27 April 2026' or None.
    """
    match = re.search(r'\(Week of (.+?)\)', link_text)
    if match:
        return match.group(1)
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Download file
# ─────────────────────────────────────────────────────────────────────────────

def _download_via_requests(href, download_dir):
    """
    Download the xlsx file directly using requests (fastest).
    Returns local file path on success, None on failure.
    """
    import requests

    os.makedirs(download_dir, exist_ok=True)

    # Decode filename from URL
    filename = unquote(href.split('/')[-1])
    save_path = os.path.join(download_dir, filename)

    headers = {
        'User-Agent': (
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
            'AppleWebKit/537.36 (KHTML, like Gecko) '
            'Chrome/131.0.0.0 Safari/537.36'
        ),
        'Referer': config.BASE_URL,
    }

    try:
        logger.info(f'Direct download: {href}')
        response = requests.get(href, headers=headers, timeout=90, stream=True)
        response.raise_for_status()

        with open(save_path, 'wb') as f:
            for chunk in response.iter_content(chunk_size=8192):
                f.write(chunk)

        file_size = os.path.getsize(save_path)
        logger.info(f'Downloaded: {filename} ({file_size:,} bytes)')
        return save_path

    except Exception as e:
        logger.warning(f'Direct download failed: {e}')
        return None


def _download_via_selenium(driver, href, download_dir):
    """
    Fallback: click the download link or navigate to URL via Selenium.
    Returns local file path on success.
    """
    os.makedirs(download_dir, exist_ok=True)

    logger.info(f'Downloading via Selenium: {href}')
    driver.get(href)
    _human_delay(3.0, 5.0)

    return _wait_for_downloaded_file(download_dir)


def _wait_for_downloaded_file(download_dir, timeout=None):
    """
    Poll the download directory until an .xlsx file appears
    (and no .crdownload / .tmp partial files remain).
    """
    timeout = timeout or config.DOWNLOAD_WAIT_TIME
    abs_dir = os.path.abspath(download_dir)
    logger.info(f'Waiting for download in: {abs_dir} (timeout={timeout}s)')

    start = time.time()
    while time.time() - start < timeout:
        partials = (
            glob.glob(os.path.join(abs_dir, '*.crdownload'))
            + glob.glob(os.path.join(abs_dir, '*.tmp'))
        )
        xlsx_files = glob.glob(os.path.join(abs_dir, '*.xlsx'))

        if xlsx_files and not partials:
            xlsx_files.sort(key=os.path.getmtime, reverse=True)
            result = xlsx_files[0]
            file_size = os.path.getsize(result)
            logger.info(f'Download complete: {os.path.basename(result)} ({file_size:,} bytes)')
            return result

        time.sleep(2)

    raise RuntimeError(f'Download timed out after {timeout}s — no .xlsx in {abs_dir}')


# ─────────────────────────────────────────────────────────────────────────────
# Debug snapshot (saved when scraping fails so the next fix is easy)
# ─────────────────────────────────────────────────────────────────────────────

def _save_debug_snapshot(driver):
    """Save page HTML and a screenshot to debug/ for post-mortem inspection."""
    from datetime import datetime as _dt
    try:
        debug_dir = os.path.join(config.BASE_DIR, 'debug')
        os.makedirs(debug_dir, exist_ok=True)
        ts = _dt.now().strftime('%Y%m%d_%H%M%S')

        src_path = os.path.join(debug_dir, f'page_{ts}.html')
        with open(src_path, 'w', encoding='utf-8') as f:
            f.write(driver.page_source)
        logger.info(f'Debug HTML saved: {src_path}')

        ss_path = os.path.join(debug_dir, f'screenshot_{ts}.png')
        driver.save_screenshot(ss_path)
        logger.info(f'Debug screenshot saved: {ss_path}')
    except Exception as exc:
        logger.warning(f'Debug snapshot failed: {exc}')


# ─────────────────────────────────────────────────────────────────────────────
# Scroll / load more if needed
# ─────────────────────────────────────────────────────────────────────────────

# Ordered from most-specific to broadest; tried in sequence if primary fails.
_REPORT_LINK_FALLBACKS = [
    ('css', 'a.article-list-result-item-link'),
    ('xpath', '//a[contains(@class,"article-list-result-item")]'),
    ('xpath', '//a[contains(@href,".xlsx")]'),
    ('xpath', '//a[contains(text(),"SGX Fund Flow")]'),
]


def _wait_for_reports_to_load(driver):
    """Wait for the report list to be populated on the page."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    logger.info('Waiting for report list to load...')
    logger.debug(f'Actual URL after navigation: {driver.current_url}')

    # Scroll down then back up to trigger intersection-observer lazy loading
    # (required in headless mode where the viewport doesn't fire by itself)
    driver.execute_script('window.scrollTo(0, 600);')
    time.sleep(1)
    driver.execute_script('window.scrollTo(0, 0);')

    # Try the primary selector for the full timeout
    primary_by = By.CSS_SELECTOR
    primary_sel = config.REPORT_LINK_SELECTOR
    try:
        wait = WebDriverWait(driver, config.WAIT_TIMEOUT)
        wait.until(EC.presence_of_element_located((primary_by, primary_sel)))
        _human_delay(2.0, 3.0)
        logger.info('Report list loaded')
        return
    except Exception:
        logger.warning(
            f'Primary selector timed out ({config.WAIT_TIMEOUT}s): '
            f'{primary_sel} — trying fallbacks on current DOM'
        )

    # Primary timed out — check fallbacks immediately on whatever DOM is loaded
    by_map = {'css': By.CSS_SELECTOR, 'xpath': By.XPATH}
    for kind, sel in _REPORT_LINK_FALLBACKS[1:]:   # skip [0] = already tried
        elements = driver.find_elements(by_map[kind], sel)
        if elements:
            logger.info(f'Report list loaded via fallback selector: {sel}')
            _human_delay(2.0, 3.0)
            return

    # Nothing matched — save a debug snapshot so the next fix is fast
    _save_debug_snapshot(driver)
    raise RuntimeError(
        f'Report links not found after {config.WAIT_TIMEOUT}s. '
        f'Tried: {[s for _, s in _REPORT_LINK_FALLBACKS]}. '
        f'Debug snapshot saved to debug/.'
    )


# ─────────────────────────────────────────────────────────────────────────────
# Accept cookies if prompted
# ─────────────────────────────────────────────────────────────────────────────

def _dismiss_cookie_banner(driver):
    """Click 'Accept Cookies' if the banner appears."""
    from selenium.webdriver.common.by import By

    try:
        buttons = driver.find_elements(By.XPATH,
            '//button[contains(text(),"Accept")]'
            '|//a[contains(text(),"Accept")]'
            '|//button[contains(@class,"cookie")]'
        )
        for btn in buttons:
            if btn.is_displayed():
                btn.click()
                logger.info('Cookie banner dismissed')
                _human_delay(0.5, 1.0)
                return
    except Exception:
        pass


# ─────────────────────────────────────────────────────────────────────────────
# Public API
# ─────────────────────────────────────────────────────────────────────────────

def download():
    """
    Full SGX scraping workflow:
    1. Navigate to the SGX Data Reports page
    2. Wait for report links to load
    3. Find the latest 'SGX Fund Flow Weekly Tracker' link
    4. Check if it's new data (via tracker JSON)
    5. Download the xlsx file
    6. Update tracker and return file path + report text

    Returns:
        tuple: (xlsx_file_path, link_text)
    """
    download_dir = config.DOWNLOAD_RUN_DIR
    os.makedirs(download_dir, exist_ok=True)

    # Load tracker to check for new data
    tracker = config.load_tracker()

    driver = None
    try:
        driver = _build_driver(download_dir)

        # Navigate to the SGX Data Reports page
        logger.info(f'Navigating to: {config.BASE_URL}')
        driver.get(config.BASE_URL)
        _human_delay(config.PAGE_LOAD_DELAY, config.PAGE_LOAD_DELAY + 2)

        # Dismiss cookie banner if present
        _dismiss_cookie_banner(driver)

        # Wait for report list to load
        _wait_for_reports_to_load(driver)

        # Find the latest Fund Flow Weekly Tracker link
        link_text, href = _find_fund_flow_link(driver)

        # Check if this report has already been downloaded
        if not config.SKIP_TRACKER_CHECK:
            last_downloaded = tracker.get('last_downloaded_text')
            if last_downloaded == link_text:
                logger.info(f'Report already downloaded: {link_text}')
                logger.info('No new data available')
                return None, link_text
        else:
            logger.info('Tracker check bypassed (SKIP_TRACKER_CHECK=True)')

        # Download the file — try requests first, fall back to Selenium
        xlsx_path = _download_via_requests(href, download_dir)
        if not xlsx_path:
            logger.info('Falling back to Selenium download...')
            xlsx_path = _download_via_selenium(driver, href, download_dir)

        # Update tracker
        date_str = _parse_report_date_from_text(link_text)
        tracker['last_downloaded_text'] = link_text
        tracker['last_downloaded_url'] = href
        tracker['last_downloaded_date'] = date_str
        tracker['last_download_timestamp'] = config.RUN_TIMESTAMP
        config.save_tracker(tracker)
        logger.info('Download tracker updated')

        return xlsx_path, link_text

    except Exception:
        if driver:
            _save_debug_snapshot(driver)
        raise
    finally:
        if driver:
            driver.quit()
            logger.info('Browser closed')
