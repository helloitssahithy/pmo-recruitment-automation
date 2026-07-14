"""
main.py
-------
The automation engine. Reads the three uploaded files, validates them,
compares Base Sheet vs Beeline Dump, computes new/closed/status-changed
positions and submission counts, and produces Final_Report.xlsx.

This is the same core logic as the original single-file version — split
out and hardened, not rewritten. Behaviour and output columns are
unchanged; the additions are validation, logging, performance-minded
merges, and the upgraded report sheets (including the new
"Status Changed" sheet).
"""

from __future__ import annotations

from typing import Any, Dict

import pandas as pd

from report_generator import generate_final_report
from utils import clean_data, log_duration, setup_logger
from validation import safe_read_excel, validate_columns, validate_no_duplicate_ids

logger = setup_logger()

BASE_ID_COL = "Beeline ID"
BASE_STATUS_COL = "BeeLine Status ( Don\u2019t touch this)"
DUMP_ID_COL = "Request ID"
DUMP_STATUS_COL = "Status"


def run_automation(base_file, dump_file, submission_file) -> Dict[str, Any]:
    """Run the full reconciliation pipeline and generate Final_Report.xlsx.

    Args:
        base_file: Uploaded Base Sheet (Streamlit UploadedFile).
        dump_file: Uploaded Latest Beeline Export (Streamlit UploadedFile).
        submission_file: Uploaded Submission Tracker (Streamlit UploadedFile).

    Returns:
        A dict with the computed dataframes and the path to the generated
        report file. Keys: summary, new_positions, closed_positions,
        status_changed, submission_count, base_df, status_lookup,
        report_file.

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
        # Validate required columns BEFORE using them
        # -----------------------------
        validate_columns(base_df, [BASE_ID_COL, BASE_STATUS_COL], "Base Sheet")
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
        # Convert IDs (once — reused everywhere below)
        # -----------------------------
        base_df[BASE_ID_COL] = base_df[BASE_ID_COL].astype(str).str.strip()
        dump_df[DUMP_ID_COL] = dump_df[DUMP_ID_COL].astype(str).str.strip()
        submission_df[BASE_ID_COL] = submission_df[BASE_ID_COL].astype(str).str.strip()

        # -----------------------------
        # VLOOKUP-style status lookup (single merge — this also gives us
        # everything needed for New Positions and Status Changed, so we
        # avoid a second outer-join merge just for that).
        # -----------------------------
        with log_duration(logger, "Comparing Base vs Dump"):
            status_lookup = pd.merge(
                dump_df,
                base_df[[BASE_ID_COL, BASE_STATUS_COL]],
                left_on=DUMP_ID_COL,
                right_on=BASE_ID_COL,
                how="left",
            )

            # New Positions: present in dump, not found in Base Sheet
            new_positions = status_lookup[status_lookup[BASE_STATUS_COL].isna()].copy()

            # Closed Positions: present in Base Sheet, not found in latest dump
            dump_ids = set(dump_df[DUMP_ID_COL])
            closed_positions = base_df[~base_df[BASE_ID_COL].isin(dump_ids)].copy()

            # Status Changed
            status_lookup["Status Changed"] = (
                status_lookup[DUMP_STATUS_COL] != status_lookup[BASE_STATUS_COL]
            )
            status_changed_df = status_lookup[
                status_lookup["Status Changed"] & status_lookup[BASE_STATUS_COL].notna()
            ].copy()

        logger.info(
            f"Comparison results | New={len(new_positions)} | Closed={len(closed_positions)} "
            f"| StatusChanged={len(status_changed_df)}"
        )

        # -----------------------------
        # Submission Count
        # -----------------------------
        submission_count = (
            submission_df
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
        # Summary
        # -----------------------------
        summary_df = pd.DataFrame({
            "Metric": [
                "Total Positions",
                "New Positions",
                "Closed Positions",
                "Status Changed",
                "Total Submissions",
            ],
            "Count": [
                len(dump_df),
                len(new_positions),
                len(closed_positions),
                len(status_changed_df),
                len(submission_df),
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
                "Submission Count": submission_count,
                "Updated Base Sheet": base_df,
            }
            report_file = generate_final_report(sheets, "Final_Report.xlsx")

        logger.info("Final_Report.xlsx created successfully.")

        return {
            "summary": summary_df,
            "new_positions": new_positions,
            "closed_positions": closed_positions,
            "status_changed": status_changed_df,
            "submission_count": submission_count,
            "base_df": base_df,
            "status_lookup": status_lookup,
            "report_file": report_file,
        }