"""
utils.py
--------
Shared helpers: data cleaning, logging setup, and small utility
functions used across the app (column auto-detection for filters, etc).
"""

from __future__ import annotations

import logging
import time
from contextlib import contextmanager
from typing import Iterator, Optional

import pandas as pd

LOG_FILE = "automation.log"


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


def find_column(df: pd.DataFrame, keywords: list[str]) -> Optional[str]:
    """Best-effort auto-detect a column by matching keywords (case-insensitive).

    Used for optional filters (Year/Month/LOB) where exact column names
    vary between customers/files. Returns None instead of raising if no
    match is found, so callers can gracefully hide the filter.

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