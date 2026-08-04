"""
validation.py
--------------
All input-validation logic for the PMO Recruitment Automation tool.

Goals:
- Never let a raw KeyError / IndexError reach the user.
- Every failure raises a `ValidationError` with a human-readable message
  that tells the user exactly what went wrong and how to fix it.
"""

from __future__ import annotations

import pandas as pd


class ValidationError(Exception):
    """Raised for any user-facing validation failure (bad file, missing
    column, empty sheet, duplicate IDs, etc). app.py catches this and
    shows a friendly st.error() instead of a traceback.
    """
    pass


def validate_file_not_empty(df: pd.DataFrame, file_label: str) -> None:
    """Ensure the uploaded sheet actually has rows.

    Args:
        df: The dataframe read from the uploaded file.
        file_label: Human-readable name of the file, used in error text.

    Raises:
        ValidationError: If the dataframe has zero rows or zero columns.
    """
    if df is None:
        raise ValidationError(f"'{file_label}' could not be read. Please re-upload the file.")
    if df.shape[1] == 0:
        raise ValidationError(f"'{file_label}' has no columns. Is this the correct file?")
    if df.shape[0] == 0:
        raise ValidationError(
            f"'{file_label}' is empty (no data rows found). "
            f"Please upload a file that contains at least one record."
        )


def validate_columns(df: pd.DataFrame, required_cols: list[str], file_label: str) -> None:
    """Raise a clear, readable error instead of a raw KeyError.

    Args:
        df: The dataframe to check.
        required_cols: List of column names that must be present.
        file_label: Human-readable name of the file, used in error text.

    Raises:
        ValidationError: If any required column is missing.
    """
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValidationError(
            f"'{file_label}' is missing required column(s): {missing}.\n\n"
            f"Columns found in this file: {list(df.columns)}\n\n"
            f"Check that you uploaded the correct file into this slot, "
            f"and that column headers were not renamed."
        )


def resolve_column(df: pd.DataFrame, exact_name: str, keywords: list[str], file_label: str) -> str:
    """Resolve a required column name, tolerating minor header drift.

    Tries an exact match first (the fast path — matches today's file
    format exactly, zero behavior change). Only if that fails does it
    fall back to a keyword search (e.g. if next month's export uses a
    straight apostrophe or different spacing in a header like
    "BeeLine Status ( Don't touch this)"), so a cosmetic header change
    doesn't hard-crash the whole pipeline. This function does not log —
    callers should log a warning if the returned name differs from
    exact_name, since that means the fallback path was used.

    Args:
        df: Dataframe to search.
        exact_name: The exact column name expected (preferred match).
        keywords: Fallback substrings to search for if exact_name isn't
            found, in priority order.
        file_label: Human-readable file name, used in error text.

    Returns:
        The resolved column name (str).

    Raises:
        ValidationError: If neither the exact name nor any keyword
            match is found.
    """
    if exact_name in df.columns:
        return exact_name

    from utils import find_column
    fallback = find_column(df, keywords)
    if fallback is not None:
        return fallback

    raise ValidationError(
        f"'{file_label}' is missing required column '{exact_name}' "
        f"(also tried to match it by keywords {keywords}, no luck).\n\n"
        f"Columns found in this file: {list(df.columns)}\n\n"
        f"Check that you uploaded the correct file into this slot, "
        f"and that this column header wasn't accidentally renamed."
    )


def validate_no_duplicate_ids(df: pd.DataFrame, id_col: str, file_label: str,
                               raise_on_duplicate: bool = False) -> pd.DataFrame:
    """Check for duplicate IDs in a key column.

    By default this does NOT raise — it logs a warning and returns the
    list of duplicate rows so the caller can decide (drop, keep, or warn
    the user in the UI). Set raise_on_duplicate=True for strict mode.

    Args:
        df: The dataframe to check.
        id_col: Name of the ID column to check for duplicates.
        file_label: Human-readable name of the file, used in error text.
        raise_on_duplicate: If True, raises instead of just returning dupes.

    Returns:
        A dataframe containing only the duplicate rows (empty if none).

    Raises:
        ValidationError: Only if raise_on_duplicate=True and duplicates exist.
    """
    if id_col not in df.columns:
        return pd.DataFrame()

    dupe_mask = df[id_col].duplicated(keep=False) & df[id_col].notna()
    duplicates = df[dupe_mask]

    if not duplicates.empty and raise_on_duplicate:
        dupe_ids = sorted(set(duplicates[id_col].astype(str).tolist()))
        raise ValidationError(
            f"'{file_label}' contains {len(dupe_ids)} duplicate ID(s) in column "
            f"'{id_col}': {dupe_ids[:20]}{'...' if len(dupe_ids) > 20 else ''}"
        )

    return duplicates


def validate_uploaded_file(uploaded_file, file_label: str) -> None:
    """Basic sanity check that something was actually uploaded.

    Args:
        uploaded_file: The Streamlit UploadedFile object (or None).
        file_label: Human-readable name of the file, used in error text.

    Raises:
        ValidationError: If uploaded_file is None.
    """
    if uploaded_file is None:
        raise ValidationError(f"'{file_label}' was not uploaded. Please upload it before continuing.")


def safe_read_excel(uploaded_file, file_label: str, preferred_sheet_names: list[str] | None = None,
                     required_column_keywords: list[str] | None = None,
                     sheet_override: str | None = None,
                     header_row_override: int | None = None) -> pd.DataFrame:
    """Read an uploaded Excel file with friendly error handling.

    Handles: missing file, corrupt/unreadable file, empty file, and
    multi-sheet workbooks (a real problem in practice — PMO master
    workbooks often have 20-30+ sheets like "Revenue", "Summary",
    "Detail1", etc., and the actual data sheet isn't always first, isn't
    always named consistently, and doesn't always have its headers in
    row 1 — some exports have a title/banner row above the real header).

    Resolution order (first one that succeeds wins):
        1. sheet_override / header_row_override, if given — a manual
           escape hatch. Whatever the person typed is used exactly,
           no detection at all. Use this when a file is so unusual
           that automatic detection can't be expected to get it right.
        2. preferred_sheet_names — exact (case-insensitive) sheet name
           match, e.g. "Base Sheet". Fast path, matches today's export
           format with zero guessing.
        3. required_column_keywords — scans every sheet, several rows
           deep, for one that actually contains a matching column (via
           utils.locate_header). This is what survives a sheet being
           renamed, reordered, or gaining a banner row above the header,
           without needing any code change when Beeline's export format
           shifts.
        4. If none of the above are given/found and there's only one
           sheet, that sheet is used — same as always.

    Args:
        uploaded_file: The Streamlit UploadedFile object.
        file_label: Human-readable name of the file, used in error text.
        preferred_sheet_names: Candidate sheet names to look for, in
            priority order, e.g. ["Base Sheet", "BaseSheet"].
        required_column_keywords: Fallback used if no preferred_sheet_names
            candidate matches, e.g. ["mr beeline id", "beeline id"].
        sheet_override: Force this exact sheet name, skipping detection.
        header_row_override: Force this exact 0-indexed header row,
            skipping detection (e.g. 2 means the 3rd row is the header).

    Returns:
        The parsed dataframe.

    Raises:
        ValidationError: If the file is missing, unreadable, empty, an
            override points at a sheet that doesn't exist, or (when
            preferred_sheet_names is given) has multiple sheets but none
            of them match any candidate name AND no sheet's columns
            match required_column_keywords either.
    """
    validate_uploaded_file(uploaded_file, file_label)

    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)

    try:
        excel_file = pd.ExcelFile(uploaded_file)
    except Exception as exc:  # noqa: BLE001 - we deliberately want to catch everything here
        raise ValidationError(
            f"'{file_label}' could not be read as an Excel file. "
            f"Please confirm it is a valid .xlsx file and not corrupted.\n\nDetails: {exc}"
        ) from exc

    sheet_names = excel_file.sheet_names
    chosen_sheet = sheet_names[0]  # default: same behavior as before
    header_row = 0

    if sheet_override:
        lowered = {name.strip().lower(): name for name in sheet_names}
        match = lowered.get(sheet_override.strip().lower())
        if match is None:
            raise ValidationError(
                f"'{file_label}' — manual sheet override '{sheet_override}' doesn't match any "
                f"sheet in this file.\n\nSheets found: {sheet_names}"
            )
        chosen_sheet = match
        header_row = header_row_override if header_row_override is not None else 0

    elif preferred_sheet_names and len(sheet_names) > 1:
        lowered = {name.strip().lower(): name for name in sheet_names}
        match = None
        for candidate in preferred_sheet_names:
            match = lowered.get(candidate.strip().lower())
            if match:
                break

        if match is None and required_column_keywords:
            from utils import locate_header
            found = locate_header(excel_file, required_column_keywords)
            if found is not None:
                match, header_row = found

        if match is None:
            raise ValidationError(
                f"'{file_label}' is a workbook with {len(sheet_names)} sheets, and none of "
                f"them are named any of {preferred_sheet_names} (case-insensitive), and no "
                f"sheet's columns matched {required_column_keywords or '(no fallback given)'} either.\n\n"
                f"Sheets found in this file: {sheet_names}\n\n"
                f"This usually means the wrong workbook was uploaded, the data sheet's required "
                f"column has a completely different name than expected, or its header row is "
                f"more than 15 rows down. Use the manual sheet/header override to fix this without "
                f"needing a code change."
            )
        chosen_sheet = match

    # Header-row detection: even when the sheet itself was found (by name
    # match, or because it's the only sheet in the file), the real header
    # might still not be row 0 — e.g. a title/banner row above it. Scan
    # THIS sheet specifically for the matching row; if nothing matches,
    # row 0 stays the default (same behavior as before this feature existed).
    if required_column_keywords and header_row == 0:
        from utils import find_header_row
        detected_row = find_header_row(excel_file, chosen_sheet, required_column_keywords)
        if detected_row is not None:
            header_row = detected_row

    try:
        df = pd.read_excel(excel_file, sheet_name=chosen_sheet, header=header_row)
    except Exception as exc:  # noqa: BLE001
        raise ValidationError(
            f"'{file_label}' — could not read sheet '{chosen_sheet}'. "
            f"Please confirm it is a valid data sheet.\n\nDetails: {exc}"
        ) from exc

    validate_file_not_empty(df, file_label)
    return df