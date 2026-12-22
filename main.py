"""
Scorecard PDF Downloader - Production-Ready FastAPI Application.

Automates downloading scorecard PDFs from https://iiiexams.org/Candidates/Scorecard
using Playwright browser automation. Processes CSV files containing candidate data
and downloads PDFs sequentially with comprehensive error handling and logging.

Author: Scorecard Automation Tool
Version: 1.0.0
"""

import asyncio
import base64
import csv
import hashlib
import io
import logging
import mimetypes
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from contextlib import asynccontextmanager
from datetime import datetime, timedelta
from enum import Enum
from pathlib import Path
from typing import Any, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import pandas as pd
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field, field_validator
from playwright.async_api import async_playwright, Browser, Page, Download

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
APP_NAME = "Scorecard PDF Downloader"
APP_VERSION = "1.0.0"
SCORECARD_URL = "https://iiiexams.org/Candidates/Scorecard"
MAX_CSV_SIZE_MB = 10
MAX_CSV_ROWS = 5000
ALLOWED_EXTENSIONS = {".csv"}
DOWNLOAD_TIMEOUT_MS = 60_000  # 60 seconds per download
PAGE_LOAD_TIMEOUT_MS = 30_000
NAVIGATION_TIMEOUT_MS = 30_000
MAX_ATTEMPTS = 2                 # tries per record, each retry in a fresh browser
BROWSER_RESTART_EVERY = 200      # records, to keep long runs from bloating
REPORT_SAVE_EVERY = 10           # records between interim Excel reports
RECENT_RUN_FOLDERS = 200         # newest run folders looked at for an unfinished run
RECORD_PAUSE_SECONDS = 1.0       # be respectful to the server
CONNECTION_RETRY_WAIT_SECONDS = 15  # wait before retrying a connection problem
CONNECTION_FAILURES_TO_STOP = 3     # records in a row before the run stops

RUN_INTERRUPTED = (
    "Run was interrupted (the app or PC stopped). "
    "Upload the same CSV again and press Resume to continue."
)

# Reasons shown in the Excel report for problems that are not about the record
NO_INTERNET = "No internet connection"
SITE_DOWN = "Website not working"
NO_INTERNET_ERRORS = (
    "ERR_INTERNET_DISCONNECTED", "ERR_NAME_NOT_RESOLVED", "ERR_NETWORK_CHANGED",
    "ERR_ADDRESS_UNREACHABLE", "ERR_NETWORK_ACCESS_DENIED", "ERR_PROXY_CONNECTION_FAILED",
)

# Month abbreviation map for date formatting
MONTH_ABBR = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr",
    5: "May", 6: "Jun", 7: "Jul", 8: "Aug",
    9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}

HOST = "127.0.0.1"
PORT = 8000


# ---------------------------------------------------------------------------
# Folders (these differ when running as a packaged executable)
# ---------------------------------------------------------------------------
def base_dir() -> Path:
    """The folder holding Scorecard.exe, or this file when run from source."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).parent


def resource_dir() -> Path:
    """Where files packed into the executable, such as templates, are found."""
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS)
    return Path(__file__).parent


# The only browser this app uses. There is deliberately no fallback.
CHROME_PATH = base_dir() / "chrome-win64" / "chrome.exe"
CHROME_MISSING = (
    f"Chrome was not found at {CHROME_PATH}. Keep the chrome-win64 folder "
    "next to the application."
)

# ---------------------------------------------------------------------------
# Logging Configuration
# ---------------------------------------------------------------------------
LOG_FORMAT = "[%(asctime)s] %(levelname)-8s %(message)s"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"

logger = logging.getLogger("scorecard_downloader")
logger.setLevel(logging.DEBUG)

# The Windows console cannot always print the check and cross marks in the log
for stream in (sys.stdout, sys.stderr):
    if hasattr(stream, "reconfigure"):
        stream.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)

# Console handler
console_handler = logging.StreamHandler(sys.stdout)
console_handler.setLevel(logging.INFO)
console_handler.setFormatter(logging.Formatter(LOG_FORMAT, datefmt=DATE_FORMAT))
logger.addHandler(console_handler)

# Scorecards are saved under Downloads/Scorecards (no log file is written there)
_downloads = Path.home() / "Downloads"
(_downloads / "Scorecards").mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------------------
# Pydantic Models
# ---------------------------------------------------------------------------
class ProcessingStatus(str, Enum):
    """Enumeration of processing states."""

    IDLE = "idle"
    UPLOADING = "uploading"
    VALIDATING = "validating"
    PROCESSING = "processing"
    COMPLETED = "completed"
    FAILED = "failed"
    CANCELLED = "cancelled"


class CandidateRecord(BaseModel):
    """Validated candidate record from CSV."""

    roll_number: str = Field(..., min_length=1, max_length=100)
    date_of_birth: str = Field(..., min_length=1, max_length=20)
    exam_date: str = Field(..., min_length=1, max_length=20)

    @field_validator("roll_number")
    @classmethod
    def validate_roll_number(cls, v: str) -> str:
        """Sanitize URN — alphanumeric only."""
        sanitized = re.sub(r"[^\w\-]", "", v.strip())
        if not sanitized:
            raise ValueError("URN is empty after sanitization.")
        return sanitized

    @field_validator("date_of_birth", "exam_date")
    @classmethod
    def validate_date_field(cls, v: str) -> str:
        """Ensure the date string is non-empty after stripping."""
        cleaned = v.strip()
        if not cleaned:
            raise ValueError("Date field cannot be empty.")
        return cleaned


class ProgressResponse(BaseModel):
    """Live progress data returned to the frontend."""

    status: ProcessingStatus
    total_records: int = 0
    current_record: int = 0
    current_roll_number: str = ""
    success_count: int = 0
    failed_count: int = 0
    percentage: float = 0.0
    message: str = ""
    start_time: Optional[str] = None
    elapsed_seconds: float = 0.0
    download_folder: str = ""
    processing: bool = False
    resumable: bool = False
    processed_count: int = 0
    stop_reason: str = ""


class UploadResponse(BaseModel):
    """Response after CSV upload and validation."""

    success: bool
    message: str
    total_records: int = 0
    columns_found: list[str] = []
    session_id: str = ""
    already_done: int = 0


class LogEntry(BaseModel):
    """Single log entry for the UI."""

    timestamp: str
    level: str
    message: str


# ---------------------------------------------------------------------------
# In-Memory Log Handler (for /logs endpoint)
# ---------------------------------------------------------------------------
class InMemoryLogHandler(logging.Handler):
    """Stores log records in memory for the /logs API endpoint."""

    def __init__(self, max_entries: int = 2000) -> None:
        super().__init__()
        self.entries: list[dict[str, str]] = []
        self.max_entries = max_entries

    def emit(self, record: logging.LogRecord) -> None:
        entry = {
            "timestamp": datetime.fromtimestamp(record.created).strftime(DATE_FORMAT),
            "level": record.levelname,
            "message": self.format(record),
        }
        self.entries.append(entry)
        if len(self.entries) > self.max_entries:
            self.entries = self.entries[-self.max_entries:]

    def get_entries(self) -> list[dict[str, str]]:
        return list(self.entries)

    def clear(self) -> None:
        self.entries.clear()


memory_handler = InMemoryLogHandler()
memory_handler.setLevel(logging.DEBUG)
memory_handler.setFormatter(logging.Formatter("%(message)s"))
logger.addHandler(memory_handler)


# ---------------------------------------------------------------------------
# Application State
# ---------------------------------------------------------------------------
class AppState:
    """Centralised mutable state for the running application."""

    def __init__(self) -> None:
        self.reset()

    def reset(self) -> None:
        """Reset all state to defaults."""
        self.status: ProcessingStatus = ProcessingStatus.IDLE
        self.records: list[dict[str, str]] = []
        self.session_id: str = ""
        self.total_records: int = 0
        self.current_record: int = 0
        self.current_roll_number: str = ""
        self.success_count: int = 0
        self.failed_count: int = 0
        self.percentage: float = 0.0
        self.elapsed_seconds: float = 0.0
        self.message: str = "Ready"
        self.start_time: Optional[datetime] = None
        self.end_time: Optional[datetime] = None
        self.processing: bool = False
        self.cancel_requested: bool = False
        self.stop_reason: str = ""  # Why a run stopped early
        self.run_dir: Optional[Path] = None  # Folder of the current or resumable run
        self.failed_records: list[dict[str, str]] = []
        self.results: dict[int, dict[str, str]] = {}  # Row number -> latest result
        self.report_path: str = ""  # Path to generated Excel report
        self.download_folder: str = str(_downloads / "Scorecards")


state = AppState()

# Holds running tasks so Python cannot discard one part-way
_background_tasks: set[asyncio.Task] = set()


# ---------------------------------------------------------------------------
# Saved Progress (so a stopped run can resume)
# ---------------------------------------------------------------------------
def refresh_counts() -> None:
    """Derive the counters shown in the UI from the saved results."""
    ordered = [state.results[row] for row in sorted(state.results)]
    state.failed_records = [
        {"roll_number": r["roll_number"], "reason": r["reason"]}
        for r in ordered if r["status"] == "FAILED"
    ]
    state.failed_count = len(state.failed_records)
    state.success_count = len(ordered) - state.failed_count


# ---------------------------------------------------------------------------
# Utility Functions
# ---------------------------------------------------------------------------
def sanitize_filename(name: str) -> str:
    """
    Sanitize a filename to prevent path traversal and invalid characters.

    Args:
        name: Raw filename string.

    Returns:
        A safe filename string.
    """
    # Remove path separators and dangerous characters
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", name)
    safe = safe.strip(". ")
    if not safe:
        safe = "unnamed"
    # Prevent path traversal
    safe = os.path.basename(safe)
    return safe


def parse_date_flexible(date_str: str) -> Optional[datetime]:
    """
    Parse a date string in multiple common formats.

    Supported formats:
        DD/MM/YYYY, DD-MM-YYYY, DD-Mon-YYYY, YYYY-MM-DD,
        DD/MM/YY, DD-MM-YY, MM/DD/YYYY

    Args:
        date_str: Raw date string from CSV.

    Returns:
        Parsed datetime object or None if parsing fails.
    """
    date_str = date_str.strip()
    formats = [
        "%d/%m/%Y",    # 15/08/1990
        "%d-%m-%Y",    # 15-08-1990
        "%d-%b-%Y",    # 15-Aug-1990
        "%Y-%m-%d",    # 1990-08-15
        "%d/%m/%y",    # 15/08/90
        "%d-%m-%y",    # 15-08-90
        "%m/%d/%Y",    # 08/15/1990
        "%d.%m.%Y",    # 15.08.1990
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


def format_date_for_website(dt: datetime) -> str:
    """
    Format a datetime into the website's expected format: DD-Mon-YYYY.

    Example: 15-Aug-1990

    Args:
        dt: Parsed datetime object.

    Returns:
        Formatted date string.
    """
    day = str(dt.day).zfill(2)
    month = MONTH_ABBR[dt.month]
    year = dt.year
    return f"{day}-{month}-{year}"


# Accepted CSV header names for each field
COLUMN_ALIASES: dict[str, list[str]] = {
    "roll_number": [
        "roll_number", "rollnumber", "roll_no", "rollno",
        "urn", "urnnumber", "urn_number", "registration_number",
        "reg_no", "regno", "candidate_id",
    ],
    "date_of_birth": [
        "date_of_birth", "dateofbirth", "dob", "birth_date",
        "birthdate", "date_birth",
    ],
    "exam_date": [
        "exam_date", "examdate", "exam_dt", "examination_date",
        "test_date", "testdate",
    ],
}


def _decode_csv(content: bytes) -> Optional[str]:
    """Decode the uploaded bytes, or return None if that is not possible."""
    try:
        return content.decode("utf-8-sig")  # Handle BOM
    except UnicodeDecodeError:
        try:
            return content.decode("latin-1")
        except UnicodeDecodeError:
            return None


def _match_columns(columns) -> dict[str, str]:
    """Map each field to the first of its header names present in the file."""
    resolved: dict[str, str] = {}
    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in columns:
                resolved[field] = alias
                break
    return resolved


def _build_records(df, resolved: dict[str, str]) -> list[dict[str, str]]:
    """Build clean records, skipping rows without a URN."""
    records: list[dict[str, str]] = []
    for idx, row in df.iterrows():
        roll = str(row[resolved["roll_number"]]).strip()
        dob = str(row[resolved["date_of_birth"]]).strip()
        exam = str(row[resolved["exam_date"]]).strip()

        if not roll:
            logger.warning("Row %d: Empty URN — skipping.", idx + 2)
            continue

        records.append({
            "roll_number": roll,
            "date_of_birth": dob,
            "exam_date": exam,
        })
    return records


def validate_csv_content(content: bytes) -> tuple[bool, str, list[dict[str, str]], list[str]]:
    """
    Validate uploaded CSV content.

    Checks:
        - File is valid CSV
        - Required columns exist
        - At least one data row
        - Row count within limits

    Args:
        content: Raw bytes of the CSV file.

    Returns:
        Tuple of (is_valid, message, records, columns_found).
    """
    text = _decode_csv(content)
    if text is None:
        return False, "Unable to decode file. Please use UTF-8 encoding.", [], []

    try:
        df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    except Exception as exc:
        return False, f"Failed to parse CSV: {exc}", [], []

    if df.empty:
        return False, "CSV file is empty.", [], []

    # Normalize column names
    df.columns = [col.strip().lower().replace(" ", "_") for col in df.columns]
    columns_found = list(df.columns)

    resolved = _match_columns(df.columns)

    missing = [k for k in COLUMN_ALIASES if k not in resolved]
    if missing:
        return (
            False,
            f"Missing required columns: {', '.join('urn' if m == 'roll_number' else m for m in missing)}. "
            f"Found columns: {', '.join(columns_found)}",
            [],
            columns_found,
        )

    if len(df) > MAX_CSV_ROWS:
        return (
            False,
            f"CSV exceeds maximum row limit of {MAX_CSV_ROWS}. Found {len(df)} rows.",
            [],
            columns_found,
        )

    records = _build_records(df, resolved)

    if not records:
        return False, "No valid records found in CSV.", [], columns_found

    return True, f"Validated {len(records)} records successfully.", records, columns_found


# ---------------------------------------------------------------------------
# Playwright Automation
# ---------------------------------------------------------------------------
def describe_error(exc: Exception) -> str:
    """Turn a browser error into a reason a person can act on."""
    text = str(exc)
    if any(code in text for code in NO_INTERNET_ERRORS):
        return f"{NO_INTERNET}: could not reach the website."
    if "net::ERR_" in text or "Page.goto" in text:
        code = re.search(r"net::(ERR_\w+)", text)
        return f"{SITE_DOWN}: the page did not open ({code.group(1) if code else 'timed out'})."
    if type(exc).__name__ == "TimeoutError" and "download" in text:
        return ("No scorecard was downloaded in time. Check the URN and dates; "
                "the website may also be slow.")
    return f"Unexpected error: {type(exc).__name__}: {exc}"


def is_connection_problem(reason: str) -> bool:
    return reason.startswith((NO_INTERNET, SITE_DOWN))


async def _open_scorecard_page(page: Page) -> str:
    """Load the scorecard page. Returns why it cannot be used, or an empty string."""
    response = await page.goto(
        SCORECARD_URL, wait_until="networkidle", timeout=PAGE_LOAD_TIMEOUT_MS
    )
    if response and response.status >= 400:
        return f"{SITE_DOWN}: it returned error {response.status}."
    await page.wait_for_timeout(1500)
    if await page.locator("input").count() == 0:
        return f"{SITE_DOWN}: the scorecard form did not load."
    return ""


async def _fill_urn_by_selector(page: Page, roll_number: str) -> bool:
    # Try multiple selectors to find the URN input
    urn_selectors = [
        "#txtURN",
        "input[name='txtURN']",
        "input[placeholder*='URN']",
        "input[placeholder*='Roll']",
        "#ContentPlaceHolder1_txtURN",
    ]
    for selector in urn_selectors:
        try:
            el = page.locator(selector)
            if await el.count() > 0:
                await el.first.click()
                await el.first.fill("")
                await el.first.fill(roll_number)
                logger.debug("URN filled using selector: %s", selector)
                return True
        except Exception:
            continue
    return False


async def _fill_urn_by_label(page: Page, roll_number: str) -> bool:
    # Fallback: find input near "URN" label text
    try:
        await page.evaluate("""() => {
            const labels = document.querySelectorAll('label, span, td, th');
            for (const label of labels) {
                if (label.textContent.includes('URN')) {
                    const parent = label.closest('td') || label.closest('div') || label.parentElement;
                    const input = parent.querySelector('input[type="text"]') ||
                                  parent.nextElementSibling?.querySelector('input[type="text"]');
                    if (input) {
                        input.value = '';
                        input.focus();
                        return;
                    }
                }
            }
        }""")
        await page.keyboard.type(roll_number)
        logger.debug("URN filled using label-based fallback.")
        return True
    except Exception as exc:
        logger.warning("URN label fallback failed: %s", exc)
        return False


async def _fill_urn_first_input(page: Page, roll_number: str) -> bool:
    # Last resort: fill the first visible text input in the scorecard form
    try:
        inputs = page.locator(
            "input[type='text']:not([style*='display:none']):not([style*='display: none'])"
        )
        count = await inputs.count()
        if count > 0:
            await inputs.first.click()
            await inputs.first.fill(roll_number)
            logger.debug("URN filled using first-visible-input fallback.")
            return True
    except Exception as exc:
        logger.warning("First-input fallback failed: %s", exc)
    return False


async def _click_download(page: Page) -> bool:
    """Click the Download button. False only if no way of clicking it worked."""
    download_selectors = [
        "#btnDownload",
        "#ContentPlaceHolder1_btnDownload",
        "input[value='Download']",
        "button:has-text('Download')",
        "input[type='submit'][value='Download']",
        "input[type='button'][value='Download']",
        "a:has-text('Download')",
    ]
    for selector in download_selectors:
        try:
            btn = page.locator(selector)
            if await btn.count() > 0:
                await btn.first.click()
                logger.debug("Download button clicked: %s", selector)
                return True
        except Exception:
            continue

    # Fallback: find any clickable element with "Download" text
    try:
        await page.evaluate("""() => {
            const elements = document.querySelectorAll(
                'input[type="submit"], input[type="button"], button, a.btn'
            );
            for (const el of elements) {
                const text = el.value || el.textContent || '';
                if (text.trim().toLowerCase() === 'download') {
                    el.click();
                    return true;
                }
            }
            return false;
        }""")
        return True
    except Exception as exc:
        logger.warning("Download button JS fallback failed: %s", exc)
        return False


async def download_single_scorecard(
    page: Page,
    roll_number: str,
    dob_str: str,
    exam_date_str: str,
    download_dir: Path,
) -> tuple[bool, str]:
    """
    Download a single scorecard PDF using Playwright.

    Steps:
        1. Navigate to the scorecard page.
        2. Fill the URN field.
        3. Set Date of Birth via JavaScript (jQuery UI datepicker).
        4. Set Exam Date via JavaScript (jQuery UI datepicker).
        5. Click Download and wait for PDF.
        6. Rename the downloaded file.

    Args:
        page: Playwright page instance.
        roll_number: Candidate's roll/URN number.
        dob_str: Date of birth string from CSV.
        exam_date_str: Exam date string from CSV.
        download_dir: Directory to save the PDF.

    Returns:
        Tuple of (success, message).
    """
    try:
        # Parse dates
        dob_dt = parse_date_flexible(dob_str)
        if not dob_dt:
            return False, f"Invalid date of birth format: '{dob_str}'"

        exam_dt = parse_date_flexible(exam_date_str)
        if not exam_dt:
            return False, f"Invalid exam date format: '{exam_date_str}'"

        dob_formatted = format_date_for_website(dob_dt)
        exam_formatted = format_date_for_website(exam_dt)

        logger.info(
            "Processing: URN=%s, DOB=%s, ExamDate=%s",
            roll_number, dob_formatted, exam_formatted,
        )

        # Navigate to the scorecard page
        problem = await _open_scorecard_page(page)
        if problem:
            return False, problem

        # --- Fill URN ---
        urn_filled = (
            await _fill_urn_by_selector(page, roll_number)
            or await _fill_urn_by_label(page, roll_number)
            or await _fill_urn_first_input(page, roll_number)
        )
        if not urn_filled:
            return False, "Could not find URN input field on the page."

        await page.wait_for_timeout(500)

        # --- Set Date of Birth via JavaScript ---
        # jQuery UI datepicker: set value and trigger change
        dob_set = await _set_datepicker_field(
            page,
            field_name="DOB",
            selectors=["#txtDOB", "#ContentPlaceHolder1_txtDOB",
                        "input[name='txtDOB']", "input[name*='DOB']"],
            label_text="Date of birth",
            formatted_date=dob_formatted,
            dt=dob_dt,
        )
        if not dob_set:
            return False, "Could not set Date of Birth field."

        await page.wait_for_timeout(500)

        # --- Set Exam Date via JavaScript ---
        exam_set = await _set_datepicker_field(
            page,
            field_name="ExamDate",
            selectors=["#txtExamDate", "#ContentPlaceHolder1_txtExamDate",
                        "input[name='txtExamDate']", "input[name*='Exam']",
                        "input[name*='exam']"],
            label_text="Exam Date",
            formatted_date=exam_formatted,
            dt=exam_dt,
        )
        if not exam_set:
            return False, "Could not set Exam Date field."

        await page.wait_for_timeout(500)

        # Close any open datepicker before clicking download
        await page.evaluate("""() => {
            try {
                if (typeof jQuery !== 'undefined' && jQuery.datepicker) {
                    jQuery('.hasDatepicker').datepicker('hide');
                }
            } catch(e) {}
        }""")
        await page.wait_for_timeout(300)

        # --- Click Download button ---
        async with page.expect_download(timeout=DOWNLOAD_TIMEOUT_MS) as download_info:
            if not await _click_download(page):
                return False, "Could not find or click the Download button."

        download: Download = await download_info.value

        # Wait for download to finish
        download_path = await download.path()
        if not download_path:
            failure = await download.failure()
            return False, f"Download failed: {failure or 'Unknown error'}"

        # Save with sanitized filename
        safe_name = sanitize_filename(roll_number)
        target_path = download_dir / f"{safe_name}.pdf"

        # A temporary name first, so a stop part-way never leaves a broken PDF
        part_path = target_path.with_name(target_path.name + ".part")
        await download.save_as(str(part_path))
        os.replace(part_path, target_path)
        logger.info("Saved PDF: %s", target_path)

        return True, f"Successfully downloaded {safe_name}.pdf"

    except Exception as exc:
        return False, describe_error(exc)


async def _set_datepicker_field(
    page: Page,
    field_name: str,
    selectors: list[str],
    label_text: str,
    formatted_date: str,
    dt: datetime,
) -> bool:
    """
    Set a jQuery UI datepicker field using multiple strategies.

    Strategy 1: Direct JavaScript — set value + trigger change event.
    Strategy 2: jQuery datepicker API — setDate method.
    Strategy 3: Clear field and type the date string.
    Strategy 4: Label-based fallback.

    Args:
        page: Playwright page instance.
        field_name: Human-readable name for logging.
        selectors: List of CSS selectors to try.
        label_text: Text near the label (for fallback).
        formatted_date: Date formatted as DD-Mon-YYYY.
        dt: Parsed datetime object.

    Returns:
        True if the field was set successfully.
    """
    # Strategy 1 & 2: Try each selector with JS
    for selector in selectors:
        try:
            count = await page.locator(selector).count()
            if count == 0:
                continue

            # Try jQuery datepicker API first
            result = await page.evaluate("""(args) => {
                const el = document.querySelector(args.selector);
                if (!el) return false;

                // Clear existing value
                el.value = '';

                // Try jQuery datepicker API
                try {
                    if (typeof jQuery !== 'undefined') {
                        const $el = jQuery(el);
                        if ($el.hasClass('hasDatepicker') || $el.data('datepicker')) {
                            $el.datepicker('setDate',
                                new Date(args.year, args.month - 1, args.day));
                            $el.trigger('change');
                            return true;
                        }
                    }
                } catch(e) {}

                // Fallback: direct value set
                el.value = args.formatted;
                el.dispatchEvent(new Event('change', { bubbles: true }));
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('blur', { bubbles: true }));
                return true;
            }""", {
                "selector": selector,
                "formatted": formatted_date,
                "year": dt.year,
                "month": dt.month,
                "day": dt.day,
            })

            if result:
                logger.debug("%s set via JS with selector: %s", field_name, selector)
                return True
        except Exception as exc:
            logger.debug("Selector %s failed for %s: %s", selector, field_name, exc)
            continue

    # Strategy 3: Type into the field
    for selector in selectors:
        try:
            el = page.locator(selector)
            if await el.count() > 0:
                await el.first.click(click_count=3)  # Select all
                await page.keyboard.press("Backspace")
                await page.keyboard.type(formatted_date, delay=50)
                await page.keyboard.press("Escape")  # Close datepicker popup
                await page.keyboard.press("Tab")
                logger.debug("%s typed with selector: %s", field_name, selector)
                return True
        except Exception:
            continue

    # Strategy 4: Label-based fallback
    try:
        result = await page.evaluate("""(args) => {
            const cells = document.querySelectorAll('td, th, label, span, div');
            for (const cell of cells) {
                const text = cell.textContent.trim();
                if (text.includes(args.label)) {
                    const parent = cell.closest('tr') || cell.closest('div') || cell.parentElement;
                    if (!parent) continue;
                    const inputs = parent.querySelectorAll('input[type="text"], input.hasDatepicker');
                    for (const input of inputs) {
                        input.value = args.formatted;
                        input.dispatchEvent(new Event('change', { bubbles: true }));
                        input.dispatchEvent(new Event('blur', { bubbles: true }));
                        return true;
                    }
                }
            }
            return false;
        }""", {
            "label": label_text,
            "formatted": formatted_date,
        })

        if result:
            logger.debug("%s set via label fallback.", field_name)
            return True
    except Exception as exc:
        logger.debug("Label fallback failed for %s: %s", field_name, exc)

    logger.error("All strategies failed for %s.", field_name)
    return False


# ---------------------------------------------------------------------------
# Excel Report Generator
# ---------------------------------------------------------------------------
# ----- Styles -----
header_font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

title_font = Font(name="Calibri", bold=True, size=16, color="2F5496")
normal_font = Font(name="Calibri", size=11)
bold_font = Font(name="Calibri", bold=True, size=11)

success_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
failed_fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
summary_label_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")

success_font = Font(name="Calibri", bold=True, size=11, color="2E7D32")
failed_font = Font(name="Calibri", bold=True, size=11, color="C62828")

thin_border = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)

center_align = Alignment(horizontal="center", vertical="center")
left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _write_detail_row(ws_details, row_idx: int, result: dict[str, str]) -> None:
    ws_details.row_dimensions[row_idx].height = 26
    is_success = result.get("status", "") == "SUCCESS"

    row_data = [
        result.get("sr_no", ""),
        result.get("roll_number", ""),
        result.get("date_of_birth", ""),
        result.get("exam_date", ""),
        result.get("status", ""),
        result.get("reason", ""),
        result.get("timestamp", ""),
    ]

    row_fill = success_fill if is_success else failed_fill

    for col_idx, value in enumerate(row_data, start=1):
        cell = ws_details.cell(row=row_idx, column=col_idx, value=value)
        cell.font = normal_font
        cell.border = thin_border
        cell.fill = row_fill
        cell.alignment = center_align if col_idx != 6 else left_align

        # Style the status column
        if col_idx == 5:
            cell.font = success_font if is_success else failed_font
            cell.alignment = center_align


def _write_detail_sheet(wb: Workbook, results: list[dict[str, str]]) -> None:
    # =====================================================================
    # Sheet 2: Detailed Results
    # =====================================================================
    ws_details = wb.create_sheet("Detailed Results")
    ws_details.sheet_properties.tabColor = "548235"

    # Headers
    detail_headers = [
        "Sr. No.",
        "URN",
        "Date of Birth",
        "Exam Date",
        "Status",
        "Reason / Details",
        "Processed At",
    ]

    ws_details.row_dimensions[1].height = 32
    for col_idx, header_text in enumerate(detail_headers, start=1):
        cell = ws_details.cell(row=1, column=col_idx, value=header_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Data rows
    for row_idx, result in enumerate(results, start=2):
        _write_detail_row(ws_details, row_idx, result)

    # Auto-fit column widths for details
    detail_col_widths = [10, 22, 16, 16, 12, 55, 22]
    for i, width in enumerate(detail_col_widths, start=1):
        ws_details.column_dimensions[get_column_letter(i)].width = width

    # Freeze the header row
    ws_details.freeze_panes = "A2"

    # Auto-filter
    ws_details.auto_filter.ref = f"A1:G{len(results) + 1}"


def generate_excel_report(
    results: list[dict[str, str]],
    download_dir: Path,
    total: int,
    success: int,
    failed: int,
    elapsed: float,
    start_time: Optional[datetime],
    end_time: Optional[datetime],
    session_id: str,
    problem: str = "",
) -> Path:
    """
    Generate a styled Excel report with processing results.

    Creates two sheets:
        1. Summary — Overall statistics and metadata.
        2. Detailed Results — Per-record status with color coding.

    Args:
        results: List of per-record result dicts.
        download_dir: Folder where PDFs were saved.
        total: Total records processed.
        success: Number of successful downloads.
        failed: Number of failed downloads.
        elapsed: Total elapsed time in seconds.
        start_time: Processing start timestamp.
        end_time: Processing end timestamp.
        session_id: Session identifier.

    Returns:
        Path to the generated Excel file.
    """
    wb = Workbook()

    # =====================================================================
    # Sheet 1: Summary
    # =====================================================================
    ws_summary = wb.active
    ws_summary.title = "Summary"
    ws_summary.sheet_properties.tabColor = "2F5496"

    # Title
    ws_summary.merge_cells("A1:C1")
    cell = ws_summary["A1"]
    cell.value = "📊 Scorecard Download Report"
    cell.font = title_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_summary.row_dimensions[1].height = 40

    # Subtitle — generated timestamp
    ws_summary.merge_cells("A2:C2")
    cell = ws_summary["A2"]
    cell.value = f"Generated on {datetime.now().strftime('%d-%b-%Y at %I:%M %p')}"
    cell.font = Font(name="Calibri", size=10, color="666666", italic=True)
    cell.alignment = Alignment(horizontal="center")
    ws_summary.row_dimensions[2].height = 22

    # Summary data rows
    summary_data = [
        ("Session ID", session_id),
        ("Total Records", str(total)),
        ("Successful Downloads", str(success)),
        ("Failed Downloads", str(failed)),
        (
            "Success Rate",
            f"{(success / total * 100):.1f}%" if total > 0 else "N/A",
        ),
        (
            "Start Time",
            start_time.strftime("%d-%b-%Y %I:%M:%S %p") if start_time else "N/A",
        ),
        (
            "End Time",
            end_time.strftime("%d-%b-%Y %I:%M:%S %p") if end_time else "N/A",
        ),
        ("Total Time", _format_elapsed(elapsed)),
        ("Download Folder", str(download_dir)),
    ]
    if problem:
        summary_data.append(("Problem", problem))

    start_row = 4
    for i, (label, value) in enumerate(summary_data):
        row = start_row + i
        ws_summary.row_dimensions[row].height = 28

        label_cell = ws_summary.cell(row=row, column=1, value=label)
        label_cell.font = bold_font
        label_cell.fill = summary_label_fill
        label_cell.border = thin_border
        label_cell.alignment = Alignment(horizontal="right", vertical="center")

        value_cell = ws_summary.cell(row=row, column=2, value=value)
        value_cell.font = normal_font
        value_cell.border = thin_border
        value_cell.alignment = left_align

        # Color code success/failed values
        if label == "Successful Downloads":
            value_cell.font = success_font
            value_cell.fill = success_fill
        elif label == "Failed Downloads" and failed > 0:
            value_cell.font = failed_font
            value_cell.fill = failed_fill

    # Column widths for Summary
    ws_summary.column_dimensions["A"].width = 28
    ws_summary.column_dimensions["B"].width = 50
    ws_summary.column_dimensions["C"].width = 5

    _write_detail_sheet(wb, results)

    # ----- Save -----
    timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"Scorecard_Report_{timestamp_str}.xlsx"
    report_path = download_dir / filename
    temp_path = report_path.with_name(f"{report_path.name}.{uuid.uuid4().hex[:6]}.tmp")
    wb.save(str(temp_path))
    wb.close()
    os.replace(temp_path, report_path)  # Never leaves a half-written report

    return report_path


def _format_elapsed(seconds: float) -> str:
    """Format elapsed seconds into a human-readable string."""
    if seconds < 60:
        return f"{seconds:.1f} seconds"
    minutes = int(seconds // 60)
    secs = int(seconds % 60)
    if minutes < 60:
        return f"{minutes}m {secs}s"
    hours = minutes // 60
    mins = minutes % 60
    return f"{hours}h {mins}m {secs}s"


class BrowserSession:
    """A browser that can be thrown away and reopened at any point."""

    def __init__(self) -> None:
        self.pw = None
        self.browser: Optional[Browser] = None
        self._page: Optional[Page] = None
        self.used = 0

    async def page(self) -> Page:
        if self._page and self.browser.is_connected() and not self._page.is_closed():
            return self._page
        await self.close()
        if not CHROME_PATH.is_file():
            raise RuntimeError(CHROME_MISSING)
        self.pw = await async_playwright().start()
        self.browser = await self.pw.chromium.launch(
            executable_path=str(CHROME_PATH),
            headless=True,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
                "--disable-dev-shm-usage",
            ],
        )
        context = await self.browser.new_context(
            accept_downloads=True,
            viewport={"width": 1280, "height": 720},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
        )
        context.set_default_timeout(NAVIGATION_TIMEOUT_MS)
        self._page = await context.new_page()
        return self._page

    async def close(self) -> None:
        for closer in (self.browser and self.browser.close, self.pw and self.pw.stop):
            if closer:
                try:
                    await asyncio.wait_for(closer(), timeout=15)
                except Exception:
                    pass  # Already dead
        self.pw = self.browser = self._page = None
        self.used = 0


async def process_record(
    session: BrowserSession, record: dict[str, str], download_dir: Path
) -> tuple[bool, str]:
    """Download one record, retrying in a fresh browser if an attempt fails."""
    try:
        validated = CandidateRecord(**record)
    except Exception as exc:
        return False, f"Validation/processing error: {exc}"

    # A badly formatted date fails the same way every time, so do not retry it
    dates_ok = all(
        parse_date_flexible(d) for d in (validated.date_of_birth, validated.exam_date)
    )

    msg = ""
    for attempt in range(1, MAX_ATTEMPTS + 1):
        page = await session.page()  # A browser that cannot start stops the run
        try:
            success, msg = await download_single_scorecard(
                page=page,
                roll_number=validated.roll_number,
                dob_str=validated.date_of_birth,
                exam_date_str=validated.exam_date,
                download_dir=download_dir,
            )
        except Exception as exc:
            success, msg = False, f"Unexpected error: {type(exc).__name__}: {exc}"

        if success or not dates_ok:
            return success, msg

        await session.close()
        if state.cancel_requested or attempt == MAX_ATTEMPTS:
            break
        logger.warning("Retrying %s after: %s", validated.roll_number, msg)
        await asyncio.sleep(
            CONNECTION_RETRY_WAIT_SECONDS if is_connection_problem(msg) else RECORD_PAUSE_SECONDS
        )

    return False, msg


_report_lock = threading.Lock()


def save_report(download_dir: Path, problem: str = "") -> None:
    """Write the Excel report, listing rows not yet processed as such."""
    with _report_lock:
        _write_report(download_dir, problem)


def _write_report(download_dir: Path, problem: str) -> None:
    rows = [
        state.results.get(idx) or {
            "sr_no": str(idx),
            **record,
            "status": "NOT RUN",
            "reason": problem or "Not processed yet.",
            "timestamp": "",
        }
        for idx, record in enumerate(state.records, start=1)
    ]
    now = datetime.now()
    try:
        report_path = generate_excel_report(
            results=rows,
            download_dir=download_dir,
            total=state.total_records,
            success=state.success_count,
            failed=state.failed_count,
            elapsed=(now - state.start_time).total_seconds(),
            start_time=state.start_time,
            end_time=now,
            session_id=state.session_id,
            problem=problem,
        )
    except Exception as exc:
        logger.error("Failed to generate Excel report: %s", exc)
        return
    # Keep one report per run folder: drop earlier ones, including from before a resume
    for old in download_dir.glob("Scorecard_Report_*.xlsx"):
        if old != report_path:
            try:
                old.unlink()
            except OSError:
                pass  # Open in Excel
    state.report_path = str(report_path)
    logger.info("Excel report saved: %s", report_path)


# ---------------------------------------------------------------------------
# Safe saving: a record is done when its PDF is in the run folder
# ---------------------------------------------------------------------------
def find_unfinished_run(
    base_dir: Path, records: list[dict[str, str]]
) -> Optional[tuple[Path, dict[int, Path]]]:
    """
    Find the newest run folder made from these records, if it is not finished.
    Returns the folder and the PDF of each row already downloaded.
    """
    if not base_dir.is_dir():
        return None
    wanted = [sanitize_filename(r["roll_number"]) for r in records]
    for run_dir in sorted(base_dir.glob("bulk_*"), reverse=True)[:RECENT_RUN_FOLDERS]:
        have = {p.stem: p for p in run_dir.glob("*.pdf")}
        if not have or not set(have) <= set(wanted):
            continue  # Empty, or made from a different CSV
        done = {idx: have[name] for idx, name in enumerate(wanted, start=1) if name in have}
        # Only the newest run of these records counts: if it is complete, start afresh
        return (run_dir, done) if len(done) < len(records) else None
    return None


def attach_unfinished_run(run_dir: Path, done: dict[int, Path]) -> int:
    """Carry on in an unfinished run folder. Returns how many rows are already done."""
    state.run_dir = run_dir
    state.download_folder = str(run_dir)
    for idx, pdf in done.items():
        state.results[idx] = {
            "sr_no": str(idx),
            **state.records[idx - 1],
            "status": "SUCCESS",
            "reason": "Downloaded earlier.",
            "timestamp": datetime.fromtimestamp(pdf.stat().st_mtime).strftime(DATE_FORMAT),
        }
    refresh_counts()
    state.current_record = len(state.results)
    state.percentage = round(len(state.results) / state.total_records * 100, 1)
    return len(done)


def _report_rows(run_dir: Path) -> list[dict[str, str]]:
    """The rows of the newest Excel report in a run folder, or none if unreadable."""
    reports = sorted(run_dir.glob("Scorecard_Report_*.xlsx"))
    if not reports:
        return []
    try:
        wb = load_workbook(reports[-1], read_only=True, data_only=True)
        sheet = wb["Detailed Results"]
        rows = [
            dict(zip(
                ("sr_no", "roll_number", "date_of_birth", "exam_date", "status", "reason", "timestamp"),
                (str(v) if v is not None else "" for v in values),
            ))
            for values in sheet.iter_rows(min_row=2, max_col=7, values_only=True)
            if values[1]
        ]
        wb.close()
        return rows
    except Exception as exc:
        logger.warning("Could not read the earlier report in %s: %s", run_dir, exc)
        return []


def _rebuild_report(run_dir: Path, pdfs: dict[str, Path]) -> None:
    rows = _report_rows(run_dir) or [
        {"sr_no": str(n), "roll_number": name, "date_of_birth": "", "exam_date": "",
         "status": "NOT RUN", "reason": "", "timestamp": ""}
        for n, name in enumerate(sorted(pdfs), start=1)
    ]
    for row in rows:
        pdf = pdfs.get(sanitize_filename(row["roll_number"]))
        if pdf and row["status"] != "SUCCESS":
            row["status"] = "SUCCESS"
            row["reason"] = "Downloaded before the run was interrupted."
            row["timestamp"] = datetime.fromtimestamp(pdf.stat().st_mtime).strftime(DATE_FORMAT)
        elif row["status"] == "NOT RUN":
            row["reason"] = RUN_INTERRUPTED
    success = sum(r["status"] == "SUCCESS" for r in rows)
    failed = sum(r["status"] == "FAILED" for r in rows)
    times = [p.stat().st_mtime for p in pdfs.values()]
    started, ended = datetime.fromtimestamp(min(times)), datetime.fromtimestamp(max(times))
    report_path = generate_excel_report(
        results=rows, download_dir=run_dir, total=len(rows), success=success, failed=failed,
        elapsed=(ended - started).total_seconds(), start_time=started, end_time=ended,
        session_id=run_dir.name.rsplit("_", 1)[-1],
        problem=RUN_INTERRUPTED if success < len(rows) else "",
    )
    for old in run_dir.glob("Scorecard_Report_*.xlsx"):
        if old != report_path:
            try:
                old.unlink()
            except OSError:
                pass  # Open in Excel
    logger.warning("Rebuilt the report of an interrupted run: %s", report_path)


def rebuild_interrupted_reports(base_dir: Path) -> None:
    """
    When the app opens: bring the Excel report up to date in any run folder where
    PDFs were saved after the last report was written (the run was cut short).
    """
    try:
        folders = sorted(base_dir.glob("bulk_*"), reverse=True)[:RECENT_RUN_FOLDERS]
    except OSError:
        return
    for run_dir in folders:
        try:
            for leftover in (*run_dir.glob("*.part"), *run_dir.glob("*.tmp")):
                leftover.unlink()  # Left by a stop in the middle of a save
            pdfs = {p.stem: p for p in run_dir.glob("*.pdf")}
            reports = sorted(run_dir.glob("Scorecard_Report_*.xlsx"))
            if pdfs and (
                not reports
                or reports[-1].stat().st_mtime < max(p.stat().st_mtime for p in pdfs.values()) - 1
            ):
                _rebuild_report(run_dir, pdfs)
        except Exception as exc:
            logger.error("Could not check %s: %s", run_dir, exc)


def save_interrupted_report(reason: str) -> None:
    """Write the Excel report as the app stops, if a run was cut short."""
    run_dir = state.run_dir
    if state.processing and state.start_time and run_dir and run_dir.is_dir():
        save_report(run_dir, reason)


def keep_pc_awake(on: bool) -> None:
    """Stop Windows going to sleep in the middle of a run."""
    if os.name != "nt":
        return
    import ctypes
    flags = 0x80000000 | (0x00000001 if on else 0)  # ES_CONTINUOUS (| ES_SYSTEM_REQUIRED)
    ctypes.windll.kernel32.SetThreadExecutionState(flags)


_console_handler = None  # Kept so Windows can keep calling it


def install_shutdown_saver() -> None:
    """On Windows, save the report when the window is closed or the PC shuts down."""
    if os.name != "nt":
        return
    import ctypes
    reasons = {
        0: "The app was stopped with Ctrl+C before the run finished.",
        1: "The app was stopped with Ctrl+Break before the run finished.",
        2: "The app window was closed before the run finished.",
        5: "Windows was logging off before the run finished.",
        6: "The PC was shutting down before the run finished.",
    }

    def on_event(event: int) -> int:
        if event in reasons:
            save_interrupted_report(f"{reasons[event]} {RUN_INTERRUPTED}")
        return 0  # Let Windows carry on as usual

    global _console_handler
    _console_handler = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_uint)(on_event)
    ctypes.windll.kernel32.SetConsoleCtrlHandler(_console_handler, True)


def _record_outcome(
    idx: int, record: dict[str, str], success: bool, msg: str, download_dir: Path
) -> None:
    """Save one row's result and update the counters."""
    result = {
        "sr_no": str(idx),
        **record,
        "status": "SUCCESS" if success else "FAILED",
        "reason": msg,
        "timestamp": datetime.now().strftime(DATE_FORMAT),
    }
    state.results[idx] = result
    refresh_counts()
    roll = record["roll_number"]
    if success:
        logger.info("✓ SUCCESS: %s — %s", roll, msg)
    else:
        logger.error("✗ FAILED: %s — %s", roll, msg)


def _connection_failure_count(previous: int, success: bool, msg: str) -> int:
    """Rows in a row that failed because the site or internet was unreachable."""
    if not success and is_connection_problem(msg):
        return previous + 1
    return 0


def _save_report_if_due(download_dir: Path, success: bool, handled: int) -> None:
    # Put any problem on disk straight away, in case the app is closed
    if not success or handled % REPORT_SAVE_EVERY == 0:
        save_report(download_dir)


async def _process_pending(
    session: BrowserSession, records: list[dict[str, str]], download_dir: Path
) -> str:
    """Download the rows still to do. Returns why the run must stop, if it must."""
    handled = 0
    connection_failures = 0
    for idx, record in enumerate(records, start=1):
        if state.results.get(idx, {}).get("status") == "SUCCESS":
            continue  # Downloaded before the run stopped
        if state.cancel_requested:
            logger.warning("Processing cancelled at record %d.", idx)
            break

        roll = record["roll_number"]
        state.current_record = idx
        state.current_roll_number = roll
        state.message = f"Processing record {idx}/{len(records)}: {roll}"
        state.percentage = round((idx - 1) / len(records) * 100, 1)

        logger.info("-" * 40)
        logger.info("Record %d/%d — URN: %s", idx, len(records), roll)

        success, msg = await process_record(session, record, download_dir)
        if not success and state.cancel_requested:
            break  # Leave it for the resume rather than marking it failed

        _record_outcome(idx, record, success, msg, download_dir)

        handled += 1
        session.used += 1
        _save_report_if_due(download_dir, success, handled)

        connection_failures = _connection_failure_count(connection_failures, success, msg)
        if connection_failures >= CONNECTION_FAILURES_TO_STOP:
            logger.critical("Run stopped: %s", msg)
            return msg
        if session.used >= BROWSER_RESTART_EVERY:
            await session.close()

        await asyncio.sleep(RECORD_PAUSE_SECONDS)
    return ""


def _set_final_status(records: list[dict[str, str]], error: str, elapsed: float) -> None:
    processed = len(state.results)
    remaining = len(records) - processed
    state.current_record = processed
    state.percentage = round(processed / len(records) * 100, 1)
    totals = f"{state.success_count} succeeded, {state.failed_count} failed"

    if error:
        state.status = ProcessingStatus.FAILED
        state.stop_reason = error
        state.message = (
            f"Stopped after {processed} of {len(records)} records "
            f"({totals}). {error} Press Resume to continue."
        )
    elif state.cancel_requested and remaining:
        state.status = ProcessingStatus.CANCELLED
        state.message = (
            f"Cancelled with {remaining} records left ({totals}). "
            "Press Resume to continue."
        )
    else:
        state.status = ProcessingStatus.COMPLETED
        state.message = (
            f"Completed! {totals} out of {len(records)} records. "
            f"Time: {elapsed:.1f}s"
        )


def _save_final_files(download_dir: Optional[Path]) -> None:
    if download_dir and download_dir.is_dir():
        problem = state.stop_reason
        if state.status == ProcessingStatus.CANCELLED:
            problem = "Cancelled by the user."
        save_report(download_dir, problem)


def _log_summary(elapsed: float, download_dir: Optional[Path]) -> None:
    logger.info("=" * 60)
    logger.info("PROCESSING %s", state.status.value.upper())
    logger.info("Total:   %d", state.total_records)
    logger.info("Success: %d", state.success_count)
    logger.info("Failed:  %d", state.failed_count)
    logger.info("Time:    %.1fs", elapsed)
    logger.info("Folder:  %s", download_dir)
    logger.info("=" * 60)


async def process_all_records(records: list[dict[str, str]]) -> None:
    """
    Process all candidate records sequentially.

    Rows already downloaded in this run are skipped, so calling this again
    after a stop continues where it left off.

    Args:
        records: List of candidate record dicts.
    """
    state.status = ProcessingStatus.PROCESSING
    state.start_time = datetime.now()
    state.end_time = None
    state.message = "Initializing browser..."
    state.processing = True

    session = BrowserSession()
    download_dir: Optional[Path] = None
    error = ""

    try:
        if state.run_dir is None:
            # Create a unique session folder for this bulk upload
            name = f"bulk_{state.start_time.strftime('%Y%m%d_%H%M%S')}_{state.session_id}"
            state.run_dir = Path(state.download_folder) / name
        download_dir = state.run_dir
        download_dir.mkdir(parents=True, exist_ok=True)
        state.download_folder = str(download_dir)
        keep_pc_awake(True)
        save_report(download_dir)  # So a report exists from the very start

        logger.info("=" * 60)
        logger.info("PROCESSING STARTED")
        logger.info("Total records: %d", len(records))
        logger.info("Download folder: %s", download_dir)
        logger.info("Start time: %s", state.start_time.strftime(DATE_FORMAT))
        logger.info("=" * 60)

        error = await _process_pending(session, records, download_dir)

    except Exception as exc:
        error = f"{type(exc).__name__}: {exc}"
        logger.critical("Run stopped by an error: %s", error)

    finally:
        keep_pc_awake(False)
        await session.close()
        state.processing = False

    # Final summary
    state.end_time = datetime.now()
    elapsed = (state.end_time - state.start_time).total_seconds()
    state.elapsed_seconds = elapsed

    _set_final_status(records, error, elapsed)

    _save_final_files(download_dir)
    _log_summary(elapsed, download_dir)


# ---------------------------------------------------------------------------
# FastAPI Application
# ---------------------------------------------------------------------------
@asynccontextmanager
async def lifespan(_: FastAPI):
    rebuild_interrupted_reports(_downloads / "Scorecards")
    yield
    save_interrupted_report("The app was closed before the run finished. " + RUN_INTERRUPTED)


app = FastAPI(
    lifespan=lifespan,
    title=APP_NAME,
    version=APP_VERSION,
    description="Automates downloading scorecard PDFs from iiiexams.org",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ---------------------------------------------------------------------------
# Browser security headers
# ---------------------------------------------------------------------------
SECURITY_HEADERS = [
    (b"x-content-type-options", b"nosniff"),
    (b"x-frame-options", b"DENY"),
    (b"referrer-policy", b"no-referrer"),
    (b"permissions-policy", b"camera=(), microphone=(), geolocation=()"),
    (b"strict-transport-security", b"max-age=31536000; includeSubDomains"),
]
# Used for every response except the main page, which gets its own stricter policy.
DEFAULT_CSP = b"frame-ancestors 'none'; base-uri 'none'; form-action 'none'"


class SecurityHeadersMiddleware:
    """Adds the standard browser security headers to every response."""

    def __init__(self, app: Any) -> None:
        self.app = app

    async def __call__(self, scope: Any, receive: Any, send: Any) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return

        async def send_with_headers(message: Any) -> None:
            if message["type"] == "http.response.start":
                headers = message.setdefault("headers", [])
                present = {name.lower() for name, _ in headers}
                headers.extend(item for item in SECURITY_HEADERS if item[0] not in present)
                if b"content-security-policy" not in present:
                    headers.append((b"content-security-policy", DEFAULT_CSP))
            await send(message)

        await self.app(scope, receive, send_with_headers)


app.add_middleware(SecurityHeadersMiddleware)


def _inline_hashes(html: str, tag: str) -> str:
    """CSP hashes for the page's own inline <script> / <style> blocks."""
    sources = []
    for match in re.finditer(rf"<{tag}(?![^>]*\bsrc=)[^>]*>(.*?)</{tag}>", html, re.S):
        digest = hashlib.sha256(match.group(1).encode("utf-8")).digest()
        sources.append("'sha256-" + base64.b64encode(digest).decode("ascii") + "'")
    return " ".join(sources)


def page_content_security_policy(html: str) -> str:
    """Only the page's own files and its own inline blocks may run or load."""
    return "; ".join([
        "default-src 'self'",
        "script-src 'self' " + _inline_hashes(html, "script"),
        "style-src 'self' " + _inline_hashes(html, "style"),
        "img-src 'self'",
        "font-src 'self'",
        "connect-src 'self'",
        "object-src 'none'",
        "base-uri 'none'",
        "form-action 'self'",
        "frame-ancestors 'none'",
    ])


_static_dir = resource_dir() / "static"
mimetypes.add_type("font/woff2", ".woff2")  # Windows may not know this type
if _static_dir.is_dir():
    app.mount("/static", StaticFiles(directory=_static_dir), name="static")


# ---------------------------------------------------------------------------
# API Endpoints
# ---------------------------------------------------------------------------
@app.get("/", response_class=HTMLResponse)
async def serve_frontend() -> HTMLResponse:
    """Serve the main frontend page."""
    html_path = resource_dir() / "templates" / "index.html"
    if not html_path.exists():
        raise HTTPException(status_code=500, detail="Frontend not found.")
    html = html_path.read_text(encoding="utf-8")
    return HTMLResponse(content=html, headers={"Content-Security-Policy": page_content_security_policy(html)})


@app.post("/upload-csv", response_model=UploadResponse)
async def upload_csv(file: UploadFile = File(...)) -> UploadResponse:
    """
    Upload and validate a CSV file.

    Validates:
        - File extension is .csv
        - File size within limits
        - Required columns present
        - Data rows are valid
    """
    content = await file.read()

    # Checked after the read, so nothing can start between this and the reset
    if state.processing:
        return UploadResponse(
            success=False,
            message="A run is in progress. Wait for it to finish, or cancel it first.",
        )

    # Reset state for new upload
    state.reset()
    memory_handler.clear()

    logger.info("CSV upload received: %s", file.filename)

    # Validate extension
    if file.filename:
        ext = Path(file.filename).suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            logger.warning("Rejected file with extension: %s", ext)
            return UploadResponse(
                success=False,
                message=f"Invalid file type '{ext}'. Only CSV files are accepted.",
            )

    # Validate size
    size_mb = len(content) / (1024 * 1024)
    if size_mb > MAX_CSV_SIZE_MB:
        logger.warning("File too large: %.2f MB", size_mb)
        return UploadResponse(
            success=False,
            message=f"File size ({size_mb:.1f} MB) exceeds limit of {MAX_CSV_SIZE_MB} MB.",
        )

    if not content.strip():
        return UploadResponse(success=False, message="Uploaded file is empty.")

    # Validate CSV content
    is_valid, message, records, columns = validate_csv_content(content)

    if not is_valid:
        logger.warning("CSV validation failed: %s", message)
        return UploadResponse(
            success=False,
            message=message,
            columns_found=columns,
        )

    # Store validated records
    session_id = str(uuid.uuid4())[:8]
    state.records = records
    state.total_records = len(records)
    state.session_id = session_id
    state.status = ProcessingStatus.IDLE
    state.message = f"{len(records)} records ready for processing."

    logger.info(
        "CSV validated — %d records, session: %s",
        len(records), session_id,
    )

    already_done = 0
    found = find_unfinished_run(Path(state.download_folder), records)
    if found:
        already_done = attach_unfinished_run(*found)
        state.message = f"{already_done} of {len(records)} records already downloaded."
        logger.warning("Unfinished run found: %s", found[0])

    return UploadResponse(
        success=True,
        message=message,
        total_records=len(records),
        columns_found=columns,
        session_id=session_id,
        already_done=already_done,
    )


@app.post("/start-download")
async def start_download() -> JSONResponse:
    """
    Start the download process for all uploaded records.

    Must have previously uploaded and validated a CSV.
    """
    if not state.records:
        raise HTTPException(
            status_code=400,
            detail="No records to process. Please upload a CSV first.",
        )

    if state.processing:
        raise HTTPException(
            status_code=409,
            detail="Processing is already in progress.",
        )

    # Claimed here, before the task runs, so a second request cannot slip in
    state.processing = True
    state.cancel_requested = False
    state.stop_reason = ""
    state.status = ProcessingStatus.PROCESSING
    state.start_time = state.end_time = None
    state.current_roll_number = ""
    state.message = "Starting download process..."

    logger.info("Download process initiated for %d records.", state.total_records)

    # Run in background
    task = asyncio.create_task(process_all_records(state.records))
    _background_tasks.add(task)
    task.add_done_callback(_background_tasks.discard)

    return JSONResponse(content={
        "success": True,
        "message": f"Download started for {state.total_records} records.",
        "total_records": state.total_records,
    })


@app.get("/progress", response_model=ProgressResponse)
async def get_progress() -> ProgressResponse:
    """Return current processing progress."""
    elapsed = 0.0
    if state.start_time:
        end = state.end_time or datetime.now()
        elapsed = (end - state.start_time).total_seconds()

    return ProgressResponse(
        status=state.status,
        total_records=state.total_records,
        current_record=state.current_record,
        current_roll_number=state.current_roll_number,
        success_count=state.success_count,
        failed_count=state.failed_count,
        percentage=state.percentage,
        message=state.message,
        start_time=state.start_time.strftime(DATE_FORMAT) if state.start_time else None,
        elapsed_seconds=round(elapsed, 1),
        download_folder=state.download_folder,
        processing=state.processing,
        resumable=(
            not state.processing
            and state.run_dir is not None
            and state.success_count < state.total_records
            and state.status != ProcessingStatus.COMPLETED
        ),
        processed_count=len(state.results),
        stop_reason=state.stop_reason,
    )


@app.get("/status")
async def get_status() -> JSONResponse:
    """Return application status and failed record details."""
    return JSONResponse(content={
        "status": state.status.value,
        "message": state.message,
        "total_records": state.total_records,
        "success_count": state.success_count,
        "failed_count": state.failed_count,
        "failed_records": state.failed_records,
        "download_folder": state.download_folder,
        "session_id": state.session_id,
    })


@app.get("/logs")
async def get_logs() -> JSONResponse:
    """Return application logs for the UI."""
    return JSONResponse(content={
        "logs": memory_handler.get_entries(),
    })


@app.post("/cancel")
async def cancel_processing() -> JSONResponse:
    """Cancel ongoing processing."""
    if state.processing:
        state.cancel_requested = True
        state.message = "Cancellation requested..."
        logger.warning("User requested cancellation.")
        return JSONResponse(content={"success": True, "message": "Cancellation requested."})
    return JSONResponse(content={"success": False, "message": "No active processing to cancel."})


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
def port_in_use() -> bool:
    try:
        with socket.create_connection((HOST, PORT), timeout=1):
            return True
    except OSError:
        pass
    try:
        with socket.socket() as probe:
            probe.bind((HOST, PORT))
        return False
    except OSError:
        return True


def allow_chrome_sandbox() -> None:
    """
    Let Chrome's sandbox read the bundled Chrome folder.

    A copied or unzipped folder lacks the permission that an installed Chrome
    has, and the window then stays blank. This grants read access, on that
    folder only, to the two Windows "application packages" groups the sandbox
    runs as: https://bit.ly/31yqMJR
    """
    if os.name != "nt":
        return
    command = ["icacls", str(CHROME_PATH.parent), "/grant",
               "*S-1-15-2-1:(OI)(CI)(RX)", "*S-1-15-2-2:(OI)(CI)(RX)"]
    try:
        subprocess.run(command, check=True, capture_output=True, timeout=120)
    except (OSError, subprocess.SubprocessError) as exc:
        logger.warning(
            "Could not set permissions on the Chrome folder (%s). If the window "
            "stays blank, move the Scorecard folder to your Documents folder.", exc,
        )


def open_window() -> None:
    """Show the UI in the bundled Chrome once the server is accepting requests."""
    for _ in range(120):
        try:
            with socket.create_connection((HOST, PORT), timeout=1):
                break
        except OSError:
            time.sleep(0.5)
    else:
        logger.error("The server did not start, so the window was not opened.")
        return
    profile = Path(os.environ["LOCALAPPDATA"]) / "Scorecard" / "ui-profile"
    try:
        subprocess.Popen([
            str(CHROME_PATH),
            f"--app=http://{HOST}:{PORT}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
        ])
    except OSError as exc:
        logger.error("Could not start Chrome: %s", exc)


def stop_with_message(message: str) -> None:
    """Report a startup problem and keep the console open long enough to read it."""
    logger.error(message)
    if getattr(sys, "frozen", False):
        try:
            input("Press Enter to close this window.")
        except EOFError:
            pass
    sys.exit(1)


if __name__ == "__main__":
    import uvicorn

    if not CHROME_PATH.is_file():
        stop_with_message(CHROME_MISSING)
    if port_in_use():
        stop_with_message(
            f"Port {PORT} is already in use. Scorecard may already be running; "
            "otherwise close the program using that port and start again."
        )

    logger.info("Starting %s v%s", APP_NAME, APP_VERSION)
    logger.info("Keep this window open. Close it to stop the application.")
    allow_chrome_sandbox()
    install_shutdown_saver()
    threading.Thread(target=open_window, daemon=True).start()
    uvicorn.run(app, host=HOST, port=PORT, log_level="info")
