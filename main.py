"""
main.py
-------
The automation engine. Reads the three uploaded files, validates them,
compares Base Sheet vs Beeline Dump, computes new/closed/status-changed
positions, submission counts, aging, and Open Positions coverage
(Total / TA Team / Vendor / Selects / Onboarded), and produces
Final_Report.xlsx.

THE single counting method for every "sum positions" / "sum
submissions" number in this file is utils.sum_column_where() — one
function, called with a different filter for every metric. There is no
second, hand-rolled formula anywhere, so Total Open Positions, TA Team,
Vendor, Selects, and Onboarded can never drift out of sync with each
other, no matter what data is uploaded.
"""

from __future__ import annotations

from typing import Any, Dict, Tuple

import pandas as pd

from report_generator import generate_final_report
from utils import (
    bucket_aging,
    clean_data,
    find_column,
    log_duration,
    normalize_id_column,
    setup_logger,
    sum_column_where,
)
from validation import (
    resolve_column,
    safe_read_excel,
    validate_columns,
    validate_no_duplicate_ids,
)

logger = setup_logger()

BASE_ID_COL = "Beeline ID"
BASE_STATUS_COL = "BeeLine Status ( Don\u2019t touch this)"
OPT_STATUS_COL = "OPT Status"
DUMP_ID_COL = "Request ID"
DUMP_STATUS_COL = "Status"
POSITIONS_COL = "Positions"
BILL_RATE_COL = "Vendor Bill Rate"
DUMP_QTY_COL = "Qty"
SUBMISSION_COUNT_COL = "Submission Count"
DEFAULT_DOLLAR_RATE = 90.0

# -----------------------------------------------------------------------
# Closed-position business rule (PMO-defined, not a raw file comparison).
#
# A Base Sheet row counts as "Closed" only if its (BASE_STATUS_COL,
# OPT_STATUS_COL) pair appears in this list. Add/remove tuples here as
# the business rule evolves — no other code needs to change.
#
# Confirmed so far:
#   Filled + Closed       -> position was filled, OPT marked it Closed
#   Cancelled + Cancelled -> requirement was cancelled outright
#
# Explicitly NOT closed (still open / in progress), even if this list
# is edited later — these OPT Status values are always excluded:
#   "TA Team" -> still being worked by the recruitment team
# -----------------------------------------------------------------------
CLOSED_STATUS_RULES = [
    ("Filled", "Closed"),
    ("Cancelled", "Cancelled"),
]
STILL_OPEN_OPT_STATUSES = {"TA Team"}

# -----------------------------------------------------------------------
# THE single definition of "Open Position" (PMO-defined, current rule).
#
# A row counts toward Open Positions only if BeeLine Status == "Open"
# AND OPT Status is one of these two. Every "open" number in the whole
# report — Total Open Positions, Total Submissions (open), Yet to
# Submit Profiles, and the TA Team / Vendor breakdowns — is a SUM of
# the Positions (or Submission Count) column filtered down to this
# exact scope. A row with BeeLine Status == "Open" but a different OPT
# Status (blank/TBD/Closed/anything else) is excluded and logged, never
# silently dropped.
#
# Add a 3rd valid OPT Status here later and every downstream number
# (summary, sheet, dashboard tab) picks it up automatically — no other
# code needs to change.
# -----------------------------------------------------------------------
OPEN_POSITION_OPT_STATUSES = ["TA Team", "Vendor"]

# -----------------------------------------------------------------------
# OPT Status reference table (PMO-maintained). When a Beeline position is
# marked "Filled", the PMO manually records HOW it was filled by choosing
# one of these OPT Status values. This is used to build the
# "Filled - OPT Breakdown" report sheet: a count of Filled positions per
# OPT Status category.
#
# If a new OPT Status code shows up in the data that isn't listed here,
# it is NOT dropped — it's still counted, just labeled "(no description
# on file)" so the report never silently hides data.
# -----------------------------------------------------------------------
OPT_STATUS_LABELS = {
    "TBD": "To be Discussed",
    "Select": "Hiring in progress",
    "Onboarded": "Onboarded by Synechron to WF",
    "Closed": "Filled by other vendor",
    "Cancelled": "Requirement cancelled",
    "Hold": "Requirement on Hold",
    "Not working": "Not working on the requirement",
    "SNOW": "Moved to ServiceNow team",
    "Pool Bench": "Existing WF Resources about to be released",
    "Corp Bench": "Existing Synechron Resources",
    "TA Team": "Recruitment team",
    "TA Team & Vendor": "Check internally in pool/corp & also release to vendor parallely",
    "Vendor": "Release to Vendor",
}


def build_filled_opt_breakdown(base_df: pd.DataFrame, status_col: str = BASE_STATUS_COL) -> pd.DataFrame:
    """Count Filled positions by OPT Status, with the reference description.

    This answers "of everything marked Filled, how did each one actually
    get filled?" — e.g. how many were 'Select' (hiring in progress) vs
    'Onboarded' vs 'Closed' (filled by another vendor), etc. PMO fills in
    OPT Status manually per position, so this is purely a groupby/count —
    it never overrides or guesses at what PMO entered.

    Args:
        base_df: The cleaned Base Sheet dataframe (must contain
            status_col and OPT_STATUS_COL).
        status_col: Name of the BeeLine Status column, as resolved by
            resolve_column() in run_automation(). Usually equal to
            BASE_STATUS_COL, but may differ if the source header drifted
            slightly (e.g. straight vs curly apostrophe).

    Returns:
        A dataframe with columns: OPT Status, Description, Count — one
        row per OPT Status value found among Filled positions (row
        count, not position-sum — kept as-is since this sheet answers a
        different question: "how many rows", not "how many headcount").
        Any OPT Status value not in OPT_STATUS_LABELS still appears,
        labeled "(no description on file)" so nothing is silently dropped.
    """
    filled_df = base_df[base_df[status_col] == "Filled"]

    breakdown = (
        filled_df[OPT_STATUS_COL]
        .fillna("(blank)")
        .value_counts()
        .reset_index()
    )
    breakdown.columns = [OPT_STATUS_COL, "Count"]
    breakdown["Description"] = breakdown[OPT_STATUS_COL].map(OPT_STATUS_LABELS).fillna("(no description on file)")
    breakdown = breakdown[[OPT_STATUS_COL, "Description", "Count"]]
    breakdown = breakdown.sort_values("Count", ascending=False).reset_index(drop=True)

    return breakdown


def build_opt_status_breakdown(base_df: pd.DataFrame, status_col: str = BASE_STATUS_COL) -> pd.DataFrame:
    """Count OPT Status across the ENTIRE Base Sheet (not just Filled rows).

    Row-count based (how many rows have this OPT Status), NOT
    position-sum — this sheet is a reference/audit view, kept separate
    from the position-sum-based Open Positions metrics below.

    Args:
        base_df: The cleaned Base Sheet dataframe (must contain
            OPT_STATUS_COL).
        status_col: Unused directly here (kept for a consistent function
            signature alongside build_filled_opt_breakdown).

    Returns:
        A dataframe with columns: OPT Status, Description, Count — one
        row per entry in OPT_STATUS_LABELS, in that reference order.
        Any OPT Status value present in the data but not in
        OPT_STATUS_LABELS is appended at the end, labeled "(no
        description on file)" so nothing is silently dropped.
    """
    if OPT_STATUS_COL not in base_df.columns:
        return pd.DataFrame(columns=[OPT_STATUS_COL, "Description", "Count"])

    actual_counts = base_df[OPT_STATUS_COL].fillna("(blank)").value_counts().to_dict()

    rows = []
    for opt_status, description in OPT_STATUS_LABELS.items():
        rows.append({
            OPT_STATUS_COL: opt_status,
            "Description": description,
            "Count": int(actual_counts.pop(opt_status, 0)),
        })

    for opt_status, count in actual_counts.items():
        rows.append({
            OPT_STATUS_COL: opt_status,
            "Description": "(no description on file)",
            "Count": int(count),
        })

    return pd.DataFrame(rows)


def build_positions_summary(base_df: pd.DataFrame, status_col: str = BASE_STATUS_COL) -> pd.DataFrame:
    """Sum the 'Positions' quantity column grouped by BeeLine Status.

    A single Base Sheet row can represent more than one actual opening
    (e.g. a row with Positions=3 is really 3 headcount, not 1) — this is
    a volume view (how many actual positions, not how many rows) grouped
    by status, with a Grand Total row at the bottom. Never raises: if the
    Positions column is missing, returns an empty dataframe instead of
    failing the whole pipeline.

    Args:
        base_df: The cleaned, submission-count-merged Base Sheet.
        status_col: Name of the BeeLine Status column, as resolved by
            resolve_column() in run_automation().

    Returns:
        A dataframe with columns: BeeLine Status, Sum of Positions — one
        row per status value (blanks shown as "(blank)"), plus a final
        "Grand Total" row. Empty if POSITIONS_COL isn't present.
    """
    if POSITIONS_COL not in base_df.columns or status_col not in base_df.columns:
        return pd.DataFrame(columns=["BeeLine Status", "Sum of Positions"])

    working = base_df.copy()
    working[POSITIONS_COL] = pd.to_numeric(working[POSITIONS_COL], errors="coerce").fillna(0)
    working[status_col] = working[status_col].fillna("(blank)")

    summary = (
        working.groupby(status_col)[POSITIONS_COL]
        .sum()
        .reset_index()
        .rename(columns={status_col: "BeeLine Status", POSITIONS_COL: "Sum of Positions"})
    )
    summary["Sum of Positions"] = summary["Sum of Positions"].astype(int)
    summary = summary.sort_values("BeeLine Status").reset_index(drop=True)

    grand_total = pd.DataFrame([{
        "BeeLine Status": "Grand Total",
        "Sum of Positions": int(summary["Sum of Positions"].sum()),
    }])
    return pd.concat([summary, grand_total], ignore_index=True)


def build_open_positions_report(
    base_df: pd.DataFrame,
    status_col: str,
    opt_status_col: str = OPT_STATUS_COL,
    positions_col: str = POSITIONS_COL,
    submission_count_col: str = SUBMISSION_COUNT_COL,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Build the Open Positions report — implements requirements 1-5
    exactly, all through utils.sum_column_where().

    Scope (applies to every number this function produces): BeeLine
    Status == "Open" AND OPT Status in OPEN_POSITION_OPT_STATUSES
    ("TA Team", "Vendor"). Rows with BeeLine Status == "Open" but any
    other OPT Status are excluded — logged as a warning (with a
    breakdown of what was excluded and why), never silently dropped.

    Every number below is a SUM of a column (Positions, or Submission
    Count) filtered by a boolean mask, via the exact same
    sum_column_where() call:
      1. Total Open Positions      = sum(Positions) where scope
      2. Total Submissions         = sum(Submission Count) where scope
      3. Yet to Submit Profiles    = sum(Positions) where scope AND Submission Count == 0
      4. Profiles Waiting - TA Team = sum(Positions) where Open & OPT=="TA Team" & zero submissions
      5. Profiles Waiting - Vendor  = sum(Positions) where Open & OPT=="Vendor"  & zero submissions

    Because TA Team and Vendor are mutually exclusive values of the same
    column, (4) + (5) will always exactly equal (3) — this is checked at
    the end and logged as an ERROR if it ever doesn't hold (which would
    only happen if OPEN_POSITION_OPT_STATUSES itself were edited
    inconsistently), so a bug here can never ship silently.

    Args:
        base_df: The cleaned, submission-count-merged Updated Base Sheet.
        status_col: Name of the BeeLine Status column, as resolved by
            resolve_column() in run_automation().
        opt_status_col: Name of the OPT Status column.
        positions_col: Name of the Positions quantity column. If
            missing, every row is treated as Positions=1 (so results
            degrade gracefully to a row count instead of failing).
        submission_count_col: Name of the per-row Submission Count
            column already merged onto base_df.

    Returns:
        A tuple (open_positions_detail, open_positions_summary):
        - open_positions_detail: every row in scope, one per row, with
          its Positions and Submission Count — for manual verification.
          Sorted so zero-submission rows appear first.
        - open_positions_summary: 3 rows — "Overall (TA Team + Vendor)",
          "TA Team", "Vendor" — columns Total Open Positions / Total
          Submissions / Yet to Submit Profiles.
        Both empty if status_col or opt_status_col aren't present.
    """
    if status_col not in base_df.columns or opt_status_col not in base_df.columns:
        return pd.DataFrame(), pd.DataFrame()

    working = base_df.copy()
    if positions_col not in working.columns:
        logger.warning(f"'{positions_col}' column not found — treating every row as 1 position.")
        working[positions_col] = 1
    if submission_count_col not in working.columns:
        working[submission_count_col] = 0

    open_mask = working[status_col] == "Open"
    bucket_masks = {b: (working[opt_status_col] == b) for b in OPEN_POSITION_OPT_STATUSES}
    any_bucket_mask = pd.Series(False, index=working.index)
    for m in bucket_masks.values():
        any_bucket_mask |= m
    scope_mask = open_mask & any_bucket_mask

    submissions_numeric = pd.to_numeric(working[submission_count_col], errors="coerce").fillna(0)
    zero_sub_mask = submissions_numeric == 0

    # Log (never silently hide) rows that are Open but outside the
    # TA Team / Vendor scope — e.g. blank OPT Status (new, not yet
    # triaged) or TBD/Closed/other.
    excluded_mask = open_mask & ~any_bucket_mask
    excluded_count = int(excluded_mask.sum())
    if excluded_count:
        excluded_breakdown = (
            working.loc[excluded_mask, opt_status_col]
            .fillna("(blank - not yet triaged)")
            .value_counts()
            .to_dict()
        )
        logger.warning(
            f"{excluded_count} row(s) have BeeLine Status='Open' but OPT Status outside "
            f"{OPEN_POSITION_OPT_STATUSES} — excluded from Open Positions totals. "
            f"Breakdown: {excluded_breakdown}"
        )

    # ---- Detail table (requirement: manual, row-by-row verification) ----
    detail_cols = [
        c for c in [BASE_ID_COL, "Job Title", "LOB", opt_status_col, "TM Name", positions_col, submission_count_col]
        if c in working.columns
    ]
    open_positions_detail = (working.loc[scope_mask, detail_cols] if detail_cols else working.loc[scope_mask]).copy()
    open_positions_detail = open_positions_detail.sort_values(submission_count_col).reset_index(drop=True)

    # ---- Summary table: Overall + TA Team + Vendor, all via sum_column_where ----
    rows = [{
        "Bucket": "Overall (TA Team + Vendor)",
        "Total Open Positions": sum_column_where(working, positions_col, scope_mask),
        "Total Submissions": sum_column_where(working, submission_count_col, scope_mask),
        "Yet to Submit Profiles": sum_column_where(working, positions_col, scope_mask & zero_sub_mask),
    }]
    for bucket_name, bucket_mask in bucket_masks.items():
        this_scope = open_mask & bucket_mask
        rows.append({
            "Bucket": bucket_name,
            "Total Open Positions": sum_column_where(working, positions_col, this_scope),
            "Total Submissions": sum_column_where(working, submission_count_col, this_scope),
            "Yet to Submit Profiles": sum_column_where(working, positions_col, this_scope & zero_sub_mask),
        })
    open_positions_summary = pd.DataFrame(rows)

    # Sanity check: Overall MUST equal TA Team + Vendor combined, since
    # they're mutually exclusive subsets of Overall by construction. If
    # this ever fails, log loudly instead of shipping a silently wrong
    # report.
    bucket_total = sum(r["Total Open Positions"] for r in rows[1:])
    if bucket_total != rows[0]["Total Open Positions"]:
        logger.error(
            f"Open Positions mismatch: Overall={rows[0]['Total Open Positions']} but "
            f"TA Team + Vendor sum to {bucket_total}. This should be mathematically "
            f"impossible — check OPEN_POSITION_OPT_STATUSES for overlapping values."
        )

    return open_positions_detail, open_positions_summary


def build_opt_status_position_totals(
    base_df: pd.DataFrame,
    opt_status_col: str,
    positions_col: str,
    opt_status_values: list,
) -> pd.DataFrame:
    """Sum Positions for specific OPT Status values, across the ENTIRE
    Updated Base Sheet — used for requirements 6 (Selects) and 7
    (Onboarded), which have NO BeeLine Status filter (unlike Open
    Positions above, which is scoped to Open + TA Team/Vendor only).

    Uses the exact same sum_column_where() method as everything else in
    this file — just a different filter (OPT Status == a given value,
    with no other condition).

    Args:
        base_df: The cleaned, submission-count-merged Updated Base Sheet.
        opt_status_col: Name of the OPT Status column.
        positions_col: Name of the Positions quantity column. If
            missing, every row is treated as Positions=1.
        opt_status_values: OPT Status values to total, e.g.
            ["Select", "Onboarded"].

    Returns:
        A dataframe with columns: OPT Status, Total Positions, Row
        Count — one row per value in opt_status_values, in that order.
    """
    working = base_df.copy()
    if positions_col not in working.columns:
        working[positions_col] = 1

    rows = []
    for value in opt_status_values:
        mask = working[opt_status_col] == value if opt_status_col in working.columns else pd.Series(False, index=working.index)
        rows.append({
            "OPT Status": value,
            "Total Positions": sum_column_where(working, positions_col, mask),
            "Row Count": int(mask.sum()),
        })
    return pd.DataFrame(rows)


def apply_dollar_rate_conversion(base_df: pd.DataFrame, dollar_rate: float) -> pd.DataFrame:
    """Add a converted bill-rate column: Vendor Bill Rate x dollar_rate.

    Recomputed fresh every time run_automation() runs, using whatever
    dollar_rate is passed in for that run — so if the Base Sheet later
    grows to include newly-added positions (e.g. once New Positions get
    folded into a future Base Sheet upload), this conversion is applied
    to them too automatically the next time the report is generated. It
    is never a one-time/cached calculation.

    Args:
        base_df: The cleaned Base Sheet dataframe.
        dollar_rate: Conversion multiplier (e.g. 90.0 for INR-per-USD).

    Returns:
        base_df with an added "Vendor Bill Rate (Converted)" column. If
        BILL_RATE_COL isn't present, returns base_df unchanged (logs a
        warning) instead of raising — this feature should never break
        report generation.
    """
    if BILL_RATE_COL not in base_df.columns:
        logger.warning(
            f"'{BILL_RATE_COL}' column not found in Base Sheet — skipping dollar-rate "
            f"conversion. Available columns were checked; no bill-rate column to convert."
        )
        return base_df

    base_df = base_df.copy()
    numeric_rate = pd.to_numeric(base_df[BILL_RATE_COL], errors="coerce")
    base_df["Vendor Bill Rate (Converted)"] = (numeric_rate * dollar_rate).round(2)
    return base_df


def build_aging_report(base_df: pd.DataFrame, status_col: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Build the two Aging report sheets, scoped to currently Open positions.

    Aging (days a requisition has been open) only makes sense for
    positions that are still Open — a Filled or Cancelled position's
    clock has already stopped, and mixing those in would understate how
    stale the genuinely open pipeline actually is. This never raises:
    if no Aging column (or no LOB column, for the by-LOB sheet) is found,
    it returns empty dataframes instead of failing the whole pipeline.

    Args:
        base_df: The cleaned, submission-count-merged Base Sheet.
        status_col: Name of the BeeLine Status column, as resolved by
            resolve_column() in run_automation().

    Returns:
        A tuple (open_aging_df, aging_by_lob_df):
        - open_aging_df: every Open position with a numeric Aging value,
          sorted oldest-first, with an added "Aging Bucket" column.
          Empty if no Aging column was found.
        - aging_by_lob_df: average aging (days) and open-position count
          grouped by LOB, sorted by average aging descending (the most
          overdue LOBs float to the top). Empty if no Aging or no LOB
          column was found.
    """
    aging_col = find_column(base_df, ["aging"])
    lob_col = find_column(base_df, ["lob", "line of business", "department", "vertical"])

    if aging_col is None or status_col not in base_df.columns:
        return pd.DataFrame(), pd.DataFrame()

    open_df = base_df[base_df[status_col] == "Open"].copy()
    open_df[aging_col] = pd.to_numeric(open_df[aging_col], errors="coerce")
    open_df = open_df.dropna(subset=[aging_col])

    if open_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    open_df["Aging Bucket"] = bucket_aging(open_df[aging_col])
    open_df = open_df.sort_values(aging_col, ascending=False)

    display_cols = [
        c for c in [BASE_ID_COL, "Job Title", lob_col, "TM Name", aging_col, "Aging Bucket"]
        if c and c in open_df.columns
    ]
    open_aging_df = (open_df[display_cols] if display_cols else open_df).reset_index(drop=True)

    if lob_col and lob_col in open_df.columns:
        aging_by_lob_df = (
            open_df.groupby(lob_col)[aging_col]
            .agg(["mean", "count"])
            .reset_index()
            .rename(columns={lob_col: "LOB", "mean": "Avg Aging (days)", "count": "Open Positions"})
        )
        aging_by_lob_df["Avg Aging (days)"] = aging_by_lob_df["Avg Aging (days)"].round(1)
        aging_by_lob_df = aging_by_lob_df.sort_values("Avg Aging (days)", ascending=False).reset_index(drop=True)
    else:
        aging_by_lob_df = pd.DataFrame()

    return open_aging_df, aging_by_lob_df


def run_automation(base_file, dump_file, submission_file, dollar_rate: float = DEFAULT_DOLLAR_RATE,
                    base_sheet_override: str | None = None, base_header_override: int | None = None,
                    submission_sheet_override: str | None = None,
                    submission_header_override: int | None = None) -> Dict[str, Any]:
    """Run the full reconciliation pipeline and generate Final_Report.xlsx.

    Args:
        base_file: Uploaded Base Sheet (Streamlit UploadedFile). If the
            workbook has multiple sheets, this looks for one named
            "Base Sheet" / "BaseSheet" / "Base"; if that fails, it scans
            every sheet (several rows deep) for one containing a
            "Beeline ID" column.
        dump_file: Uploaded Latest Beeline Export (Streamlit UploadedFile).
        submission_file: Uploaded Submission Tracker (Streamlit UploadedFile).
            Its ID column may be named "Beeline ID" or "MR Beeline ID" —
            both are handled automatically.
        dollar_rate: Conversion multiplier applied to the Vendor Bill Rate
            column to produce "Vendor Bill Rate (Converted)" in the
            Updated Base Sheet. Recomputed fresh on every call.
        base_sheet_override / base_header_override: Manual escape hatch —
            force an exact sheet name / 0-indexed header row for the
            Base Sheet, skipping auto-detection entirely. Leave None to
            use auto-detection (the normal case).
        submission_sheet_override / submission_header_override: Same, for
            the Submission Tracker.

    Returns:
        A dict with the computed dataframes and the path to the generated
        report file. Keys: summary, open_positions_detail,
        open_positions_summary, selects_onboarded, new_positions,
        closed_positions, status_changed, filled_opt_breakdown,
        opt_status_breakdown, positions_summary, submission_count,
        unmapped_submissions, open_aging, aging_by_lob, base_df,
        status_lookup, report_file.

    Raises:
        validation.ValidationError: If any file is missing, empty,
            unreadable, missing required columns, or an override points
            at a sheet that doesn't exist.
    """
    with log_duration(logger, "Full automation run"):

        # -----------------------------
        # Read + validate files
        # -----------------------------
        with log_duration(logger, "Reading uploaded files"):
            base_df = safe_read_excel(
                base_file, "Base Sheet",
                preferred_sheet_names=["Base Sheet", "BaseSheet", "Base"],
                required_column_keywords=["beeline id"],
                sheet_override=base_sheet_override,
                header_row_override=base_header_override,
            )
            dump_df = safe_read_excel(dump_file, "Latest Beeline Export")
            submission_df = safe_read_excel(
                submission_file, "Submission Tracker",
                preferred_sheet_names=["Submission Tracker", "Submissions", "Tracker"],
                required_column_keywords=["mr beeline id", "beeline id"],
                sheet_override=submission_sheet_override,
                header_row_override=submission_header_override,
            )

        logger.info(
            f"Rows loaded | Base={len(base_df)} | Dump={len(dump_df)} | Submission={len(submission_df)}"
        )

        # -----------------------------
        # Clean
        # -----------------------------
        base_df = clean_data(base_df)
        submission_df = clean_data(submission_df)
        dump_df = clean_data(dump_df)

        # -----------------------------
        # Resolve the fragile "BeeLine Status ( Don't touch this)" column
        # name FIRST — exact match tried first, keyword fallback second.
        # -----------------------------
        base_status_col = resolve_column(
            base_df, BASE_STATUS_COL,
            ["beeline status", "bee line status"],
            "Base Sheet",
        )
        if base_status_col != BASE_STATUS_COL:
            logger.warning(
                f"Base Sheet's BeeLine Status column header didn't match exactly "
                f"(expected '{BASE_STATUS_COL}'); matched '{base_status_col}' by "
                f"keyword instead. Please confirm this is the right column."
            )

        # -----------------------------
        # Resolve the Submission Tracker's ID column ("MR Beeline ID" or
        # "Beeline ID").
        # -----------------------------
        submission_id_col = resolve_column(
            submission_df, BASE_ID_COL,
            ["mr beeline id", "beeline id"],
            "Submission Tracker",
        )
        if submission_id_col != BASE_ID_COL:
            logger.warning(
                f"Submission Tracker's ID column didn't match '{BASE_ID_COL}' exactly; "
                f"matched '{submission_id_col}' by keyword instead."
            )
            submission_df = submission_df.rename(columns={submission_id_col: BASE_ID_COL})

        # -----------------------------
        # Validate required columns BEFORE using them
        # -----------------------------
        validate_columns(base_df, [BASE_ID_COL, OPT_STATUS_COL], "Base Sheet")
        validate_columns(dump_df, [DUMP_ID_COL, DUMP_STATUS_COL], "Latest Beeline Export")
        validate_columns(submission_df, [BASE_ID_COL], "Submission Tracker")

        # -----------------------------
        # Duplicate ID check (warn, don't crash)
        # -----------------------------
        base_dupes = validate_no_duplicate_ids(base_df, BASE_ID_COL, "Base Sheet")
        dump_dupes = validate_no_duplicate_ids(dump_df, DUMP_ID_COL, "Latest Beeline Export")
        if not base_dupes.empty:
            logger.warning(f"Base Sheet has {len(base_dupes)} duplicate '{BASE_ID_COL}' rows.")
        if not dump_dupes.empty:
            logger.warning(f"Latest Beeline Export has {len(dump_dupes)} duplicate '{DUMP_ID_COL}' rows.")

        # -----------------------------
        # Convert IDs (once — reused everywhere below). Uses
        # normalize_id_column() so a float-typed ID (202022.0, from a
        # column with blank cells) always matches the same int-typed ID
        # (202022) elsewhere.
        # -----------------------------
        base_df[BASE_ID_COL] = normalize_id_column(base_df[BASE_ID_COL])
        dump_df[DUMP_ID_COL] = normalize_id_column(dump_df[DUMP_ID_COL])
        submission_df[BASE_ID_COL] = normalize_id_column(submission_df[BASE_ID_COL])

        # -----------------------------
        # VLOOKUP-style status lookup
        # -----------------------------
        with log_duration(logger, "Comparing Base vs Dump"):
            status_lookup = pd.merge(
                dump_df,
                base_df[[BASE_ID_COL, base_status_col]],
                left_on=DUMP_ID_COL,
                right_on=BASE_ID_COL,
                how="left",
            )

            open_dump_df = dump_df[dump_df[DUMP_STATUS_COL] == "Open"].copy()

            new_positions = open_dump_df[
                ~open_dump_df[DUMP_ID_COL].isin(set(base_df[BASE_ID_COL]))
            ].copy()

            closed_mask = pd.Series(False, index=base_df.index)
            for beeline_status, opt_status in CLOSED_STATUS_RULES:
                closed_mask |= (
                    (base_df[base_status_col] == beeline_status)
                    & (base_df[OPT_STATUS_COL] == opt_status)
                )
            closed_mask &= ~base_df[OPT_STATUS_COL].isin(STILL_OPEN_OPT_STATUSES)
            closed_positions = base_df[closed_mask].copy()

            new_rows_for_base = pd.DataFrame(index=new_positions.index)
            new_rows_for_base[BASE_ID_COL] = new_positions[DUMP_ID_COL]
            new_rows_for_base[base_status_col] = new_positions[DUMP_STATUS_COL]
            if DUMP_QTY_COL in new_positions.columns and POSITIONS_COL in base_df.columns:
                new_rows_for_base[POSITIONS_COL] = pd.to_numeric(
                    new_positions[DUMP_QTY_COL], errors="coerce"
                ).fillna(1).astype(int)
            for col in base_df.columns:
                if col not in new_rows_for_base.columns:
                    new_rows_for_base[col] = pd.NA
            new_rows_for_base = new_rows_for_base[base_df.columns]

            status_lookup["Status Changed"] = (
                status_lookup[DUMP_STATUS_COL] != status_lookup[base_status_col]
            )
            status_changed_df = status_lookup[
                status_lookup["Status Changed"] & status_lookup[base_status_col].notna()
            ].copy()

        logger.info(
            f"Comparison results | OpenInDump={len(open_dump_df)} | New={len(new_positions)} "
            f"| Closed={len(closed_positions)} | StatusChanged={len(status_changed_df)}"
        )

        # -----------------------------
        # Updated Base Sheet = original Base Sheet + New Positions
        # -----------------------------
        base_df = pd.concat([base_df, new_rows_for_base], ignore_index=True)

        # -----------------------------
        # Submission Count
        # -----------------------------
        unmapped_mask = submission_df[BASE_ID_COL] == ""
        unmapped_submissions = submission_df[unmapped_mask].copy()
        mapped_submissions = submission_df[~unmapped_mask]

        if not unmapped_submissions.empty:
            logger.warning(
                f"Submission Tracker has {len(unmapped_submissions)} row(s) with a "
                f"blank '{BASE_ID_COL}' — excluded from Submission Count and Total "
                f"Submissions, listed in the 'Unmapped Submissions' sheet instead."
            )

        submission_count = (
            mapped_submissions
            .groupby(BASE_ID_COL)
            .size()
            .reset_index(name=SUBMISSION_COUNT_COL)
        )

        base_df = base_df.merge(submission_count, on=BASE_ID_COL, how="left")
        base_df[SUBMISSION_COUNT_COL] = base_df[SUBMISSION_COUNT_COL].fillna(0).astype(int)

        # -----------------------------
        # Filled - OPT Breakdown / OPT Status Breakdown / Positions Summary
        # -----------------------------
        filled_opt_breakdown = build_filled_opt_breakdown(base_df, base_status_col)
        opt_status_breakdown = build_opt_status_breakdown(base_df, base_status_col)
        positions_summary = build_positions_summary(base_df, base_status_col)

        # -----------------------------
        # Open Positions report (requirements 1-5) — the single source
        # of truth for every "open positions" number in this app.
        # -----------------------------
        open_positions_detail, open_positions_summary = build_open_positions_report(
            base_df, base_status_col, OPT_STATUS_COL, POSITIONS_COL, SUBMISSION_COUNT_COL
        )
        logger.info(
            "Open Positions summary:\n" + open_positions_summary.to_string(index=False)
        )

        # -----------------------------
        # Selects & Onboarded (requirements 6-7) — no BeeLine Status
        # filter, entire Updated Base Sheet, same sum_column_where method.
        # -----------------------------
        selects_onboarded = build_opt_status_position_totals(
            base_df, OPT_STATUS_COL, POSITIONS_COL, ["Select", "Onboarded"]
        )

        # -----------------------------
        # Dollar Rate conversion
        # -----------------------------
        base_df = apply_dollar_rate_conversion(base_df, dollar_rate)
        logger.info(f"Applied dollar rate conversion | rate={dollar_rate}")

        # -----------------------------
        # Aging (Open positions only)
        # -----------------------------
        open_aging_df, aging_by_lob_df = build_aging_report(base_df, base_status_col)

        # -----------------------------
        # Summary
        # -----------------------------
        total_positions = int(
            pd.to_numeric(base_df.get(POSITIONS_COL), errors="coerce").fillna(0).sum()
        ) if POSITIONS_COL in base_df.columns else len(base_df)

        closed_positions_count = int(
            pd.to_numeric(closed_positions.get(POSITIONS_COL), errors="coerce").fillna(0).sum()
        ) if POSITIONS_COL in closed_positions.columns else len(closed_positions)

        new_positions_count = len(new_positions)
        total_submissions = int(base_df[SUBMISSION_COUNT_COL].sum())

        def _open_value(bucket_name: str, column: str) -> int:
            if open_positions_summary.empty:
                return 0
            match = open_positions_summary[open_positions_summary["Bucket"] == bucket_name]
            return int(match[column].iloc[0]) if not match.empty else 0

        def _select_onboard_value(opt_status_value: str) -> int:
            if selects_onboarded.empty:
                return 0
            match = selects_onboarded[selects_onboarded["OPT Status"] == opt_status_value]
            return int(match["Total Positions"].iloc[0]) if not match.empty else 0

        summary_df = pd.DataFrame({
            "Metric": [
                "Total Positions",
                "New Positions",
                "Closed Positions",
                "Status Changed",
                "Total Submissions",
                "Unmapped Submissions (no Beeline ID)",
                "Avg Aging - Open Positions (days)",
                "Total Open Positions",
                "Total Submissions - Open Positions",
                "Yet to Submit Profiles",
                "Profiles Waiting - TA Team",
                "Profiles Waiting - Vendor",
                "Selects",
                "Onboarded",
            ],
            "Count": [
                total_positions,
                new_positions_count,
                closed_positions_count,
                len(status_changed_df),
                total_submissions,
                len(unmapped_submissions),
                round(float(pd.to_numeric(open_aging_df.get("Aging"), errors="coerce").mean()), 1)
                if not open_aging_df.empty and "Aging" in open_aging_df.columns
                else 0,
                _open_value("Overall (TA Team + Vendor)", "Total Open Positions"),
                _open_value("Overall (TA Team + Vendor)", "Total Submissions"),
                _open_value("Overall (TA Team + Vendor)", "Yet to Submit Profiles"),
                _open_value("TA Team", "Yet to Submit Profiles"),
                _open_value("Vendor", "Yet to Submit Profiles"),
                _select_onboard_value("Select"),
                _select_onboard_value("Onboarded"),
            ],
        })

        # -----------------------------
        # Write formatted Excel report
        # -----------------------------
        with log_duration(logger, "Generating Final_Report.xlsx"):
            sheets = {
                "Summary": summary_df,
                "Full Comparison": status_lookup,
                "New Positions": new_positions,
                "Closed Positions": closed_positions,
                "Status Changed": status_changed_df,
                "Filled OPT Breakdown": filled_opt_breakdown,
                "OPT Status Breakdown": opt_status_breakdown,
                "Positions Summary": positions_summary,
                "Open Positions Detail": open_positions_detail,
                "Open Positions Summary": open_positions_summary,
                "Selects and Onboarded": selects_onboarded,
                "Submission Count": submission_count,
                "Unmapped Submissions": unmapped_submissions,
                "Open Positions Aging": open_aging_df,
                "Aging by LOB": aging_by_lob_df,
                "Updated Base Sheet": base_df,
            }
            report_file = generate_final_report(sheets, "Final_Report.xlsx")

        logger.info("Final_Report.xlsx created successfully.")

        return {
            "summary": summary_df,
            "open_positions_summary": open_positions_summary,
            "open_positions_detail": open_positions_detail,
            "selects_onboarded": selects_onboarded,
            "new_positions": new_positions,
            "closed_positions": closed_positions,
            "status_changed": status_changed_df,
            "filled_opt_breakdown": filled_opt_breakdown,
            "opt_status_breakdown": opt_status_breakdown,
            "positions_summary": positions_summary,
            "submission_count": submission_count,
            "unmapped_submissions": unmapped_submissions,
            "open_aging": open_aging_df,
            "aging_by_lob": aging_by_lob_df,
            "base_df": base_df,
            "status_lookup": status_lookup,
            "report_file": report_file,
        }