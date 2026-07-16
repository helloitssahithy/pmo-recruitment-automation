"""
main.py
-------
The automation engine. Reads the three uploaded files, validates them,
compares Base Sheet vs Beeline Dump, computes new/closed/status-changed
positions, submission counts, and aging, and produces Final_Report.xlsx.

This is the same core logic as the original single-file version — split
out and hardened, not rewritten. Behaviour and output columns are
unchanged; the additions are validation, logging, performance-minded
merges, ID normalization, and the upgraded report sheets ("Status
Changed", "Unmapped Submissions", "Open Positions Aging", "Aging by LOB").
"""

from __future__ import annotations

from typing import Any, Dict, Tuple

import pandas as pd

from report_generator import generate_final_report
from utils import bucket_aging, clean_data, find_column, log_duration, normalize_id_column, setup_logger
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
# "Selections" business rule (PMO-defined).
#
# A Base Sheet row counts as a Selection only if BeeLine Status is
# "Filled" AND its OPT Status is one of these — i.e. a candidate was
# actually selected/onboarded/on hold pending onboarding, as opposed to
# "Filled" rows where OPT Status is "Closed" (filled by another vendor,
# not our selection).
# -----------------------------------------------------------------------
SELECTION_OPT_STATUSES = {"Hold", "Select", "Onboarded"}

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
        row per OPT Status value found among Filled positions, sorted by
        Count descending. Any OPT Status value not in OPT_STATUS_LABELS
        still appears, labeled "(no description on file)" so nothing is
        silently dropped.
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

    Unlike build_filled_opt_breakdown() above (which only looks at Filled
    positions), this counts every row regardless of BeeLine Status — e.g.
    Cancelled rows show up under "Cancelled", still-open Vendor/TA-Team
    rows show up under their own category, etc. Every category from
    OPT_STATUS_LABELS is always included, even at 0, so the sheet always
    has the full reference list (matches the PMO reference table exactly)
    instead of only showing whichever categories happen to have data.

    Args:
        base_df: The cleaned Base Sheet dataframe (must contain
            OPT_STATUS_COL).
        status_col: Unused directly here (kept for a consistent function
            signature alongside build_filled_opt_breakdown), reserved in
            case a future rule needs to scope this by status too.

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

    # Anything left in actual_counts is a value that showed up in the data
    # but isn't in the reference table — surface it instead of hiding it.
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


def run_automation(base_file, dump_file, submission_file, dollar_rate: float = DEFAULT_DOLLAR_RATE) -> Dict[str, Any]:
    """Run the full reconciliation pipeline and generate Final_Report.xlsx.

    Args:
        base_file: Uploaded Base Sheet (Streamlit UploadedFile).
        dump_file: Uploaded Latest Beeline Export (Streamlit UploadedFile).
        submission_file: Uploaded Submission Tracker (Streamlit UploadedFile).
        dollar_rate: Conversion multiplier applied to the Vendor Bill Rate
            column to produce "Vendor Bill Rate (Converted)" in the
            Updated Base Sheet. Defaults to 90.0. Recomputed fresh on
            every call — never cached — so it always reflects whatever
            rate is passed in for this run.

    Returns:
        A dict with the computed dataframes and the path to the generated
        report file. Keys: summary, new_positions, closed_positions,
        status_changed, filled_opt_breakdown, opt_status_breakdown,
        positions_summary, submission_count, unmapped_submissions,
        open_aging, aging_by_lob, base_df, status_lookup, report_file.

    Raises:
        validation.ValidationError: If any file is missing, empty,
            unreadable, or missing required columns. Callers (app.py)
            should catch this and show a friendly message.
    """
    with log_duration(logger, "Full automation run"):

        # -----------------------------
        # Read + validate files
        # -----------------------------
        with log_duration(logger, "Reading uploaded files"):
            base_df = safe_read_excel(base_file, "Base Sheet")
            dump_df = safe_read_excel(dump_file, "Latest Beeline Export")
            submission_df = safe_read_excel(submission_file, "Submission Tracker")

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
        # name FIRST. It contains a curly apostrophe (’) that Beeline's
        # export format uses today, but headers like this are exactly
        # the kind that drift month to month. Exact match is tried
        # first (zero behavior change from before); a keyword fallback
        # only kicks in if that fails, so a cosmetic header change
        # doesn't hard-crash the whole pipeline.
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
        # Convert IDs (once — reused everywhere below).
        #
        # IMPORTANT: use normalize_id_column(), not a plain .astype(str).
        # Excel columns with any blank cells get read as float64, so a
        # real ID like 202022 becomes "202022.0" under .astype(str) —
        # which will never match "202022" coming from an int64 column in
        # a different file. normalize_id_column() strips that trailing
        # ".0" and maps blanks to "" instead of the literal text "nan".
        # -----------------------------
        base_df[BASE_ID_COL] = normalize_id_column(base_df[BASE_ID_COL])
        dump_df[DUMP_ID_COL] = normalize_id_column(dump_df[DUMP_ID_COL])
        submission_df[BASE_ID_COL] = normalize_id_column(submission_df[BASE_ID_COL])

        # -----------------------------
        # VLOOKUP-style status lookup (single merge — this also gives us
        # everything needed for New Positions and Status Changed, so we
        # avoid a second outer-join merge just for that).
        # -----------------------------
        with log_duration(logger, "Comparing Base vs Dump"):
            status_lookup = pd.merge(
                dump_df,
                base_df[[BASE_ID_COL, base_status_col]],
                left_on=DUMP_ID_COL,
                right_on=BASE_ID_COL,
                how="left",
            )

            # New Positions: present in dump, not found in Base Sheet
            new_positions = status_lookup[status_lookup[base_status_col].isna()].copy()

            # Closed Positions: PMO business rule, NOT a dump-ID match.
            # A row is closed only if its (BeeLine Status, OPT Status) pair
            # is in CLOSED_STATUS_RULES, and its OPT Status is not in the
            # "still open" exclusion set (e.g. TA Team).
            closed_mask = pd.Series(False, index=base_df.index)
            for beeline_status, opt_status in CLOSED_STATUS_RULES:
                closed_mask |= (
                    (base_df[base_status_col] == beeline_status)
                    & (base_df[OPT_STATUS_COL] == opt_status)
                )
            closed_mask &= ~base_df[OPT_STATUS_COL].isin(STILL_OPEN_OPT_STATUSES)
            closed_positions = base_df[closed_mask].copy()

            # Still-open Base Sheet positions (BeeLine Status == "Open"),
            # used for the Total Positions metric below.
            open_base_positions = base_df[base_df[base_status_col] == "Open"].copy()

            # Status Changed
            status_lookup["Status Changed"] = (
                status_lookup[DUMP_STATUS_COL] != status_lookup[base_status_col]
            )
            status_changed_df = status_lookup[
                status_lookup["Status Changed"] & status_lookup[base_status_col].notna()
            ].copy()

        logger.info(
            f"Comparison results | New={len(new_positions)} | Closed={len(closed_positions)} "
            f"| StatusChanged={len(status_changed_df)}"
        )

        # -----------------------------
        # Submission Count
        #
        # A blank Beeline ID in the Submission Tracker means PMO hasn't
        # tied that candidate submission to a requisition yet (very
        # common — screening often starts before the Beeline ID is
        # confirmed). pandas' groupby() silently drops rows with a NaN/
        # blank key, so previously these rows just vanished from the
        # count with no trace. Now they're split out and reported
        # separately instead of being silently discarded.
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
            .reset_index(name="Submission Count")
        )

        # -----------------------------
        # Add Submission Count to Base Sheet
        # -----------------------------
        base_df = base_df.merge(submission_count, on=BASE_ID_COL, how="left")
        base_df["Submission Count"] = base_df["Submission Count"].fillna(0).astype(int)

        # -----------------------------
        # Filled - OPT Breakdown
        # (how each Filled position was actually filled, per PMO's manual
        # OPT Status entry — Select / Onboarded / Closed / TBD / etc.)
        # -----------------------------
        filled_opt_breakdown = build_filled_opt_breakdown(base_df, base_status_col)

        # -----------------------------
        # OPT Status Breakdown (ALL rows, full reference list)
        # -----------------------------
        opt_status_breakdown = build_opt_status_breakdown(base_df, base_status_col)

        # -----------------------------
        # Positions Summary (Sum of Positions by BeeLine Status)
        # -----------------------------
        positions_summary = build_positions_summary(base_df, base_status_col)

        # -----------------------------
        # Dollar Rate conversion (Vendor Bill Rate x dollar_rate)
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
        # Closed Positions (metric) = SUM of the "Positions" quantity
        # column across the closed_positions rows — NOT a row count.
        # A single closed row can represent more than one actual
        # headcount (e.g. Positions=3), so the row count (13) understates
        # the real closed headcount (16).
        closed_positions_count = int(
            pd.to_numeric(closed_positions.get(POSITIONS_COL), errors="coerce").fillna(0).sum()
        ) if POSITIONS_COL in closed_positions.columns else len(closed_positions)

        # New Positions (metric) = brand-new dump rows (row count, dump
        # doesn't carry a reliable Positions/Qty quantity for this) PLUS
        # the sum of "Positions" across still-open Base Sheet rows — i.e.
        # everything currently open or newly added, by headcount.
        open_base_positions_sum = int(
            pd.to_numeric(open_base_positions.get(POSITIONS_COL), errors="coerce").fillna(0).sum()
        ) if POSITIONS_COL in open_base_positions.columns else len(open_base_positions)
        new_positions_count = len(new_positions) + open_base_positions_sum

        # Total Positions = New(metric) + Closed(metric) — the full
        # lifecycle volume touched this cycle (currently open/new, plus
        # what got closed), by actual headcount rather than row count.
        total_positions = new_positions_count + closed_positions_count

        # Total Submissions = submissions actually matched to a known
        # Beeline ID in the Base Sheet (base_df["Submission Count"].sum()),
        # NOT the raw row count of the Submission Tracker file. A tracker
        # row for an ID that isn't in the Base Sheet isn't a real,
        # attributable submission for this reporting cycle.
        total_submissions = int(base_df["Submission Count"].sum())

        # Selections = Filled positions where OPT Status shows an actual
        # PMO selection outcome (Hold / Select / Onboarded) — as opposed
        # to "Filled" rows where OPT Status is "Closed" (filled by
        # another vendor, not something PMO selected).
        selections_mask = (
            (base_df[base_status_col] == "Filled")
            & (base_df[OPT_STATUS_COL].isin(SELECTION_OPT_STATUSES))
        )
        selections_count = int(selections_mask.sum())

        summary_df = pd.DataFrame({
            "Metric": [
                "Total Positions",
                "New Positions",
                "Closed Positions",
                "Status Changed",
                "Total Submissions",
                "Selections",
                "Unmapped Submissions (no Beeline ID)",
                "Avg Aging - Open Positions (days)",
            ],
            "Count": [
                total_positions,
                new_positions_count,
                closed_positions_count,
                len(status_changed_df),
                total_submissions,
                selections_count,
                len(unmapped_submissions),
                round(float(pd.to_numeric(open_aging_df.get("Aging"), errors="coerce").mean()), 1)
                if not open_aging_df.empty and "Aging" in open_aging_df.columns
                else 0,
            ]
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