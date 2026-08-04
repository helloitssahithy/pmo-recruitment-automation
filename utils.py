"""
utils.py
--------
Shared helpers: data cleaning, logging setup, ID normalization, aging
bucketing, and small utility functions used across the app (column
auto-detection for filters, etc).
"""

from __future__ import annotations

import logging
import time
from contextlib import contextmanager
from typing import Iterator, Optional

import pandas as pd

LOG_FILE = "automation.log"

# -----------------------------------------------------------------------
# Standard PMO aging bands. Defined once here so the Excel report
# ("Open Positions Aging" sheet) and the dashboard ("Aging Distribution"
# chart) can never disagree on where a bucket boundary falls.
# -----------------------------------------------------------------------
AGING_BUCKET_BINS = [-1, 15, 30, 45, 60, float("inf")]
AGING_BUCKET_LABELS = ["0-15 days", "16-30 days", "31-45 days", "46-60 days", "60+ days"]


def setup_logger(name: str = "pmo_automation") -> logging.Logger:
    """Create (or fetch) the shared logger that writes to automation.log.

    Safe to call repeatedly (e.g. once per Streamlit rerun) — it will not
    attach duplicate handlers.

    Args:
        name: Logger name.

    Returns:
        A configured logging.Logger instance.
    """
    logger = logging.getLogger(name)

    if not logger.handlers:
        logger.setLevel(logging.INFO)

        file_handler = logging.FileHandler(LOG_FILE, encoding="utf-8")
        file_handler.setLevel(logging.INFO)

        formatter = logging.Formatter(
            "%(asctime)s | %(levelname)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S"
        )
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)

    return logger


@contextmanager
def log_duration(logger: logging.Logger, label: str) -> Iterator[None]:
    """Context manager that logs how long a block of code took.

    Usage:
        with log_duration(logger, "Report generation"):
            generate_report(...)
    """
    start = time.perf_counter()
    logger.info(f"START | {label}")
    try:
        yield
    except Exception as exc:  # noqa: BLE001
        elapsed = time.perf_counter() - start
        logger.error(f"FAILED | {label} | {elapsed:.2f}s | {exc}")
        raise
    else:
        elapsed = time.perf_counter() - start
        logger.info(f"DONE  | {label} | {elapsed:.2f}s")


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """Strip whitespace, drop exact duplicate rows, and tidy column names.

    Args:
        df: Raw dataframe as read from Excel.

    Returns:
        A cleaned copy of the dataframe.
    """
    df = df.drop_duplicates().copy()
    df.columns = df.columns.str.strip()
    df = df.apply(
        lambda col: col.str.strip() if col.dtype == "object" else col
    )
    return df


def normalize_id_column(series: pd.Series) -> pd.Series:
    """Normalize an ID column so numeric IDs stored as float (common when
    an Excel column mixes numbers with blank cells) match the same ID
    stored as int or str elsewhere.

    Why this matters: pandas reads a numeric column with any blank cells
    as float64. Casting 202022.0 to str naively gives "202022.0", which
    will never equal "202022" from an int64 column of the same IDs in a
    different file. This strips that trailing ".0" so a Beeline ID
    compares equal no matter which file/column it came from.

    Args:
        series: Raw ID column (int, float, or string dtype).

    Returns:
        A string-typed series. Missing values become "" (empty string)
        rather than the literal text "nan", so callers can filter on
        `series == ""` to find unmapped/blank IDs.
    """
    def _normalize_one(value: object) -> str:
        if pd.isna(value):
            return ""
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()

    return series.apply(_normalize_one)


def bucket_aging(series: pd.Series) -> pd.Series:
    """Bucket a numeric 'days open' series into the standard PMO aging
    bands (0-15 / 16-30 / 31-45 / 46-60 / 60+ days).

    Shared by main.py (Excel report sheets) and charts.py (dashboard
    chart) so a position always lands in the same bucket everywhere it's
    reported, with no risk of the two drifting apart over time.

    Args:
        series: Raw Aging column (may be numeric already, or object/str
            that needs coercion — non-numeric values become NaN/"unknown"
            bucket via pd.cut's normal NaN handling).

    Returns:
        A pandas Categorical series of bucket labels, same index/length
        as the input. Values that couldn't be parsed as numeric become
        NaN (not an error) — callers can .dropna() if needed.
    """
    numeric = pd.to_numeric(series, errors="coerce")
    return pd.cut(numeric, bins=AGING_BUCKET_BINS, labels=AGING_BUCKET_LABELS)
def sum_column_where(df: pd.DataFrame, value_col: str, mask: pd.Series) -> int:
    """THE single counting method used for every 'sum positions' /
    'sum submissions' metric in this app — Total Open Positions,
    Yet to Submit, TA Team, Vendor, Selects, Onboarded all call this
    exact function with a different filter. There is no second copy of
    this logic anywhere, so no bucket can ever be counted differently
    from any other, no matter how many sheets you upload or how often
    the data changes.

    Args:
        df: The dataframe to sum from (typically the Updated Base Sheet).
        value_col: Name of the numeric column to sum (e.g. "Positions"
            or "Submission Count"). Missing/non-numeric cells count as 0.
        mask: A boolean Series (same index as df) selecting which rows
            to include in the sum.

    Returns:
        The integer sum. 0 if value_col isn't present in df.
    """
    if value_col not in df.columns:
        return 0
    numeric = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
    return int(numeric[mask].sum())
def compute_count_stats(count_series: pd.Series) -> dict:
    """The ONE counting method used everywhere in this app for 'how many
    rows, how many have a submission, how many don't' — Total Open Roles,
    TA Team, Vendor, or any future bucket all call this exact function.
    There is no second copy of this logic anywhere else in the codebase,
    so every bucket is guaranteed to be counted the same way, every time.

    Args:
        count_series: A numeric per-row count column (e.g. a Submission
            Count column already merged onto the Base Sheet). Any
            non-numeric or missing value is treated as 0.

    Returns:
        A dict with:
        - total_rows: total number of rows in the series (e.g. total
          open roles in this bucket)
        - total_count: sum of all values (e.g. total submissions)
        - rows_with_count: rows where value >= 1 (submitted at least once)
        - rows_with_zero_count: rows where value == 0 ("yet to submit")
    """
    numeric = pd.to_numeric(count_series, errors="coerce").fillna(0)
    return {
        "total_rows": int(len(numeric)),
        "total_count": int(numeric.sum()),
        "rows_with_count": int((numeric >= 1).sum()),
        "rows_with_zero_count": int((numeric == 0).sum()),
    }


def find_column(df: pd.DataFrame, keywords: list[str]) -> Optional[str]:
    """Best-effort auto-detect a column by matching keywords (case-insensitive).

    Used for optional filters (Year/Month/LOB/Aging) and as a fallback
    for required columns whose header text might drift slightly (see
    validation.resolve_column). Returns None instead of raising if no
    match is found, so callers can gracefully hide the filter or raise
    their own clear error.

    Args:
        df: Dataframe to search.
        keywords: List of substrings to look for in column names, in
            priority order (first match wins).

    Returns:
        The matching column name, or None if nothing matched.
    """
    lowered = {c: c.lower() for c in df.columns}
    for keyword in keywords:
        keyword_lower = keyword.lower()
        for original, low in lowered.items():
            if keyword_lower in low:
                return original
    return None


def find_header_row(excel_file, sheet: str, keywords: list[str], max_scan_rows: int = 15) -> Optional[int]:
    """Scan the first `max_scan_rows` rows of ONE specific sheet for the
    row that actually contains a column matching one of the given
    keywords — handles a title/merged banner row sitting above the real
    headers. Used both standalone (once a sheet is already chosen by
    name) and internally by locate_header (which also has to pick the
    sheet).

    Args:
        excel_file: A pandas.ExcelFile (already opened) or a path/file
            object pandas.ExcelFile can open.
        sheet: Exact sheet name to scan.
        keywords: Substrings to look for in a header cell (case-insensitive).
        max_scan_rows: How many rows deep to check.

    Returns:
        The 0-indexed row number of the first matching row, or None if
        no row in the scanned range matches.
    """
    if not isinstance(excel_file, pd.ExcelFile):
        excel_file = pd.ExcelFile(excel_file)
    try:
        raw = pd.read_excel(excel_file, sheet_name=sheet, header=None, nrows=max_scan_rows)
    except Exception:  # noqa: BLE001
        return None
    for row_idx in range(len(raw)):
        row_values = raw.iloc[row_idx].map(lambda v: "" if pd.isna(v) else str(v))
        header_df = pd.DataFrame(columns=row_values.tolist())
        if find_column(header_df, keywords) is not None:
            return row_idx
    return None


def locate_header(excel_file, keywords: list[str], max_scan_rows: int = 15) -> Optional[tuple[str, int]]:
    """Find the sheet AND header row that actually contains a column
    matching one of the given keywords — handles two real-world Beeline
    export problems at once:

    1. Sheet renamed/reordered — this checks every sheet, not just the
       first or one with an expected name.
    2. A title/merged banner row sits above the real headers — this
       scans the first `max_scan_rows` rows of each sheet (not just row
       0) looking for the one that actually has a matching column name.

    When more than one sheet has a matching header, the sheet with the
    most data rows below its header wins — a real data sheet is almost
    always much bigger than a stray pivot/summary sheet that happens to
    repeat the same column name.

    Args:
        excel_file: A pandas.ExcelFile (already opened) or a path/file
            object pandas.ExcelFile can open.
        keywords: Substrings to look for in a header cell (case-insensitive).
        max_scan_rows: How many rows deep to check for a header, per sheet.

    Returns:
        (sheet_name, header_row_index) for the best match, or None if no
        sheet/row combination matches anywhere in the workbook.
    """
    if not isinstance(excel_file, pd.ExcelFile):
        excel_file = pd.ExcelFile(excel_file)

    candidates = []  # (row_count, sheet_name, header_row)
    for sheet in excel_file.sheet_names:
        row_idx = find_header_row(excel_file, sheet, keywords, max_scan_rows)
        if row_idx is not None:
            try:
                total_rows = len(pd.read_excel(excel_file, sheet_name=sheet, header=row_idx))
            except Exception:  # noqa: BLE001
                total_rows = 0
            candidates.append((total_rows, sheet, row_idx))

    if not candidates:
        return None
    candidates.sort(key=lambda c: c[0], reverse=True)  # biggest sheet first
    _, best_sheet, best_row = candidates[0]
    return best_sheet, best_row


def find_date_column(df: pd.DataFrame) -> Optional[str]:
    """Find the most likely 'date' column for Year/Month filtering.

    Tries name-based hints first (fast, no parsing cost), and only
    falls back to sampling values if nothing obvious is found.

    Args:
        df: Dataframe to search.

    Returns:
        The matching column name, or None if nothing matched.
    """
    hint_col = find_column(df, ["open date", "posted date", "request date", "date"])
    if hint_col is not None:
        return hint_col

    # Fallback: sample a few candidate object/datetime columns and see if
    # pandas can parse a reasonable share of the values as dates.
    for col in df.columns:
        if df[col].dtype == "datetime64[ns]":
            return col
        if df[col].dtype == "object":
            sample = df[col].dropna().head(20)
            if sample.empty:
                continue
            parsed = pd.to_datetime(sample, errors="coerce")
            if parsed.notna().mean() > 0.8:
                return col
    return None


def safe_to_int(value, default: int = 0) -> int:
    """Convert a value to int, falling back to a default instead of raising.

    Args:
        value: Value to convert.
        default: Fallback if conversion fails.

    Returns:
        The integer value, or default.
    """
    try:
        if pd.isna(value):
            return default
        return int(value)
    except (TypeError, ValueError):
        return default