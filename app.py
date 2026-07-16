"""
app.py
------
Streamlit UI for the PMO Recruitment Automation tool.

Handles: file upload, validation errors, running the automation pipeline,
filters, KPI cards, charts, and report download. All heavy lifting lives
in main.py / report_generator.py / charts.py / utils.py / validation.py —
this file is presentation only.
"""

from __future__ import annotations

import time

import pandas as pd
import streamlit as st

from charts import (
    render_aging_by_lob,
    render_aging_chart,
    render_download_stats,
    render_filled_opt_breakdown,
    render_kpi_cards,
    render_positions_by_month,
    render_status_pie,
    render_submission_bar,
)
from main import BASE_STATUS_COL, DEFAULT_DOLLAR_RATE, DUMP_STATUS_COL, run_automation
from utils import find_column, find_date_column, setup_logger
from validation import ValidationError

APP_VERSION = "v2.3.0"
logger = setup_logger()

# ---------------- Page Configuration ----------------

st.set_page_config(
    page_title="PMO Recruitment Automation",
    page_icon="📊",
    layout="wide",
)

# ---------------- Sidebar ----------------

st.sidebar.title("📋 Navigation")

page = st.sidebar.radio(
    "Go To",
    ["🏠 Dashboard", "📊 Analytics", "📄 Reports", "⚙ Settings"],
)

st.sidebar.markdown("---")
st.sidebar.subheader("📂 Files")
st.sidebar.caption("Upload all three files on the Dashboard tab, then click Generate Report.")

st.sidebar.markdown("---")
if "summary" in st.session_state:
    st.sidebar.success("System Status: Report Ready 🟢")
else:
    st.sidebar.info("System Status: Awaiting Files 🟡")

st.sidebar.markdown("---")
st.sidebar.caption(f"PMO Recruitment Automation {APP_VERSION}")
st.sidebar.caption("Built for Synechron PMO • Python + Streamlit")


def _apply_filters(df: pd.DataFrame, date_col, lob_col, status_col,
                    year, month, lob, status) -> pd.DataFrame:
    """Apply the sidebar/dashboard filters to a dataframe, skipping any
    filter whose source column doesn't exist in this particular dataframe.

    Args:
        df: Dataframe to filter.
        date_col, lob_col, status_col: Detected column names (or None).
        year, month, lob, status: Selected filter values ("All" = no filter).

    Returns:
        The filtered dataframe (never raises — missing columns are skipped).
    """
    filtered = df.copy()

    if date_col and date_col in filtered.columns and (year != "All" or month != "All"):
        parsed = pd.to_datetime(filtered[date_col], errors="coerce")
        if year != "All":
            filtered = filtered[parsed.dt.year == int(year)]
            parsed = pd.to_datetime(filtered[date_col], errors="coerce")
        if month != "All":
            filtered = filtered[parsed.dt.month == int(month)]

    if lob_col and lob_col in filtered.columns and lob != "All":
        filtered = filtered[filtered[lob_col] == lob]

    if status_col and status_col in filtered.columns and status != "All":
        filtered = filtered[filtered[status_col] == status]

    return filtered


# ==========================================================
# DASHBOARD
# ==========================================================

if page == "🏠 Dashboard":

    st.title("📊 PMO Recruitment Automation Dashboard")
    st.markdown("---")

    st.subheader("📂 Upload Excel Files")
    st.caption(
        "⚠️ File slots below are matched to specific column structures. "
        "Base Sheet must contain a 'Beeline ID' column. "
        "Latest Beeline Export must contain a 'Request ID' column."
    )

    upload_col1, upload_col2, upload_col3 = st.columns(3)
    with upload_col1:
        base_file = st.file_uploader(
            "Base Sheet (must have 'Beeline ID')", type=["xlsx"], key="base_file"
        )
        if base_file:
            st.success("✅ Base Sheet Uploaded")
    with upload_col2:
        dump_file = st.file_uploader(
            "Latest Beeline Export (must have 'Request ID')", type=["xlsx"], key="dump_file"
        )
        if dump_file:
            st.success("✅ Latest Beeline Export Uploaded")
    with upload_col3:
        submission_file = st.file_uploader(
            "Submission Tracker", type=["xlsx"], key="submission_file"
        )
        if submission_file:
            st.success("✅ Submission Tracker Uploaded")

    if base_file:
        with st.expander("Preview — Base Sheet (first 5 rows)"):
            base_file.seek(0)
            try:
                preview = pd.read_excel(base_file)
                st.dataframe(preview.head())
            except Exception:
                st.warning("Could not preview this file — it may not be a valid Excel file.")
            base_file.seek(0)

    st.markdown("---")
    st.subheader("💱 Comparison Filters")
    rate_col, _ = st.columns([1, 3])
    with rate_col:
        dollar_rate = st.number_input(
            "Dollar Rate",
            min_value=0.0,
            value=DEFAULT_DOLLAR_RATE,
            step=1.0,
            format="%.2f",
            help="Vendor Bill Rate in the Updated Base Sheet is multiplied by this rate "
                 "to produce a 'Vendor Bill Rate (Converted)' column. Recalculated every "
                 "time you generate a report, so if new positions are added later, the "
                 "same conversion is applied to them too.",
        )

    st.markdown("---")

    if st.button("🚀 Generate Report", use_container_width=True, type="primary"):

        if base_file is None or dump_file is None or submission_file is None:
            st.error("Please upload all three files before generating the report.")
        else:
            progress = st.progress(0, text="Starting automation pipeline...")
            try:
                progress.progress(20, text="Reading and validating files...")
                time.sleep(0.15)

                progress.progress(45, text="Cleaning data...")
                time.sleep(0.15)

                progress.progress(65, text="Comparing Base vs Beeline Dump...")
                result = run_automation(base_file, dump_file, submission_file, dollar_rate=dollar_rate)

                progress.progress(90, text="Formatting Final_Report.xlsx...")
                time.sleep(0.15)

                progress.progress(100, text="Done!")

                for key in (
                    "summary", "new_positions", "closed_positions", "status_changed",
                    "filled_opt_breakdown", "opt_status_breakdown", "positions_summary",
                    "submission_count", "unmapped_submissions",
                    "open_aging", "aging_by_lob", "base_df", "status_lookup", "report_file",
                ):
                    st.session_state[key] = result[key]

                st.balloons()
                st.success("✅ Final Report Generated Successfully!")

            except ValidationError as e:
                progress.empty()
                st.error(f"❌ {e}")
                logger.error(f"Validation failed: {e}")
                st.stop()
            except Exception as e:  # noqa: BLE001 - last-resort safety net for the UI
                progress.empty()
                st.error(
                    "❌ Something unexpected went wrong while generating the report. "
                    "This has been logged — please check automation.log or try again."
                )
                logger.exception(f"Unexpected error during automation run: {e}")
                st.stop()

    # -----------------------------
    # Results area (persists across reruns via session_state)
    # -----------------------------
    if "summary" in st.session_state:

        summary = st.session_state["summary"]
        base_df = st.session_state["base_df"]
        status_lookup = st.session_state["status_lookup"]
        submission_count = st.session_state["submission_count"]
        report_file = st.session_state["report_file"]

        metrics = dict(zip(summary["Metric"], summary["Count"]))

        # -----------------------------
        # Filters
        # -----------------------------
        st.markdown("---")
        st.subheader("🔍 Filters")

        date_col = find_date_column(base_df)
        lob_col = find_column(base_df, ["lob", "line of business", "department", "vertical"])
        status_col = DUMP_STATUS_COL if DUMP_STATUS_COL in status_lookup.columns else None

        f1, f2, f3, f4 = st.columns(4)
        with f1:
            years = ["All"]
            if date_col:
                parsed_years = pd.to_datetime(base_df[date_col], errors="coerce").dt.year.dropna().unique()
                years += sorted({int(y) for y in parsed_years}, reverse=True)
            year = st.selectbox("Comparison Year", years, disabled=(date_col is None))
            filter_by_year = st.checkbox(
                "Filter comparison rows by Date year",
                value=True,
                disabled=(date_col is None),
                help="Uncheck to ignore the Comparison Year above and show all years.",
            )
            if not filter_by_year:
                year = "All"
        with f2:
            months = ["All"] + list(range(1, 13))
            month = st.selectbox("Month", months, disabled=(date_col is None),
                                  format_func=lambda m: m if m == "All" else pd.Timestamp(2000, int(m), 1).strftime("%b"))
        with f3:
            lobs = ["All"]
            if lob_col:
                lobs += sorted(base_df[lob_col].dropna().astype(str).unique().tolist())
            lob = st.selectbox("LOB", lobs, disabled=(lob_col is None))
        with f4:
            statuses = ["All"]
            if status_col:
                statuses += sorted(status_lookup[status_col].dropna().astype(str).unique().tolist())
            status = st.selectbox("Status", statuses, disabled=(status_col is None))

        if not date_col:
            st.caption("ℹ️ No date column detected in Base Sheet — Year/Month filters are disabled.")
        if not lob_col:
            st.caption("ℹ️ No LOB/Department column detected in Base Sheet — LOB filter is disabled.")

        filtered_base = _apply_filters(base_df, date_col, lob_col, status_col, year, month, lob, status)
        filtered_status_lookup = _apply_filters(status_lookup, date_col, lob_col, status_col, year, month, lob, status)

        # -----------------------------
        # Aging setup
        #
        # Resolve the BeeLine Status column in base_df (exact match first,
        # keyword fallback second — same tolerant approach main.py uses
        # for this same fragile, apostrophe-containing header) so we can
        # scope aging to Open positions only. Aging isn't meaningful for
        # Filled/Cancelled rows, so mixing them in would understate how
        # stale the genuinely open pipeline is.
        # -----------------------------
        aging_col = find_column(base_df, ["aging"])
        base_status_col_for_aging = (
            BASE_STATUS_COL if BASE_STATUS_COL in base_df.columns
            else find_column(base_df, ["beeline status", "bee line status"])
        )

        avg_aging_days = None
        if aging_col:
            open_for_avg = base_df
            if base_status_col_for_aging and base_status_col_for_aging in base_df.columns:
                open_for_avg = base_df[base_df[base_status_col_for_aging] == "Open"]
            aging_values = pd.to_numeric(open_for_avg[aging_col], errors="coerce").dropna()
            if not aging_values.empty:
                avg_aging_days = float(aging_values.mean())

        # -----------------------------
        # KPI Cards
        #
        # All five headline numbers are read straight from summary_df —
        # the exact same dataframe written to the "Summary" sheet of
        # Final_Report.xlsx — so the Dashboard and the downloaded report
        # can never disagree. Avg Aging is computed live from currently
        # Open positions (also mirrored in summary_df as a reference row,
        # but shown here as a live-filter-independent card).
        # -----------------------------
        st.markdown("---")
        st.subheader("📊 Dashboard Summary")
        render_kpi_cards(
            total_positions=int(metrics.get("Total Positions", 0)),
            new_positions=int(metrics.get("New Positions", 0)),
            closed_positions=int(metrics.get("Closed Positions", 0)),
            status_changed=int(metrics.get("Status Changed", 0)),
            total_submissions=int(metrics.get("Total Submissions", 0)),
            selections=int(metrics.get("Selections", 0)),
            avg_aging_days=avg_aging_days,
        )
        st.caption(
            "ℹ️ Total/New/Closed/Status Changed/Total Submissions/Selections always match "
            "the 'Summary' sheet in the downloaded report exactly. Avg Aging reflects "
            "currently Open positions and isn't affected by the filters above."
        )

        # -----------------------------
        # Charts
        # -----------------------------
        st.markdown("---")
        st.subheader("📈 Visual Insights")
        c1, c2 = st.columns(2)
        with c1:
            if status_col:
                render_status_pie(filtered_status_lookup, status_col)
            else:
                st.info("Status column not found — pie chart unavailable.")
        with c2:
            render_submission_bar(submission_count)

        unmapped_count = int(metrics.get("Unmapped Submissions (no Beeline ID)", 0))
        if unmapped_count > 0:
            st.warning(
                f"⚠️ {unmapped_count} submission(s) in the Submission Tracker have no "
                f"Beeline ID and are excluded from Submission Count / Total Submissions. "
                f"See the 'Unmapped Submissions' sheet in the report or the Reports tab."
            )

        render_positions_by_month(filtered_base, date_col)

        # -----------------------------
        # Aging — Open Positions
        # -----------------------------
        st.markdown("---")
        st.subheader("⏳ Aging — Open Positions")
        if aging_col:
            open_filtered_for_aging = filtered_base
            if base_status_col_for_aging and base_status_col_for_aging in filtered_base.columns:
                open_filtered_for_aging = filtered_base[filtered_base[base_status_col_for_aging] == "Open"]

            a1, a2 = st.columns(2)
            with a1:
                render_aging_chart(open_filtered_for_aging, aging_col)
            with a2:
                render_aging_by_lob(st.session_state["aging_by_lob"])
        else:
            st.info("No 'Aging' column detected in Base Sheet — aging charts unavailable.")

        # -----------------------------
        # Filled Positions — OPT Status breakdown
        # (e.g. how many were "Select", "Onboarded", "TA Team", etc.,
        # only counted among positions where BeeLine Status == Filled)
        # -----------------------------
        st.markdown("---")
        st.subheader("✅ Filled Positions — How They Were Filled")
        render_filled_opt_breakdown(st.session_state["filled_opt_breakdown"])

        # -----------------------------
        # OPT Status Breakdown (full reference table, all rows)
        # -----------------------------
        st.markdown("---")
        st.subheader("📋 OPT Status Breakdown (All Positions)")
        st.dataframe(st.session_state["opt_status_breakdown"], use_container_width=True, hide_index=True)

        # -----------------------------
        # Positions Summary (Sum of Positions by BeeLine Status)
        # -----------------------------
        st.markdown("---")
        st.subheader("🧮 Positions Summary (Sum of Positions by Status)")
        st.dataframe(st.session_state["positions_summary"], use_container_width=True, hide_index=True)

        # -----------------------------
        # Download
        # -----------------------------
        st.markdown("---")
        st.subheader("⬇️ Download")
        render_download_stats(report_file)
        with open(report_file, "rb") as f:
            st.download_button(
                "⬇️ Download Final_Report.xlsx",
                data=f,
                file_name="Final_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        st.caption(
            "Note: filters above affect what you see on this dashboard only. "
            "The downloaded report always contains the full, unfiltered dataset."
        )

# ==========================================================
# ANALYTICS
# ==========================================================

elif page == "📊 Analytics":
    st.title("📈 Analytics")
    if "status_lookup" in st.session_state:
        st.dataframe(st.session_state["status_lookup"], use_container_width=True)
    else:
        st.info("Generate a report on the Dashboard tab first.")

# ==========================================================
# REPORTS
# ==========================================================

elif page == "📄 Reports":
    st.title("📄 Reports")
    if "report_file" in st.session_state:
        st.write("Preview of report sheets:")
        for label, key in [
            ("Summary", "summary"),
            ("New Positions", "new_positions"),
            ("Closed Positions", "closed_positions"),
            ("Status Changed", "status_changed"),
            ("Filled OPT Breakdown", "filled_opt_breakdown"),
            ("OPT Status Breakdown", "opt_status_breakdown"),
            ("Positions Summary", "positions_summary"),
            ("Submission Count", "submission_count"),
            ("Unmapped Submissions", "unmapped_submissions"),
            ("Open Positions Aging", "open_aging"),
            ("Aging by LOB", "aging_by_lob"),
            ("Updated Base Sheet", "base_df"),
        ]:
            with st.expander(label):
                st.dataframe(st.session_state[key], use_container_width=True)
    else:
        st.info("Generate a report on the Dashboard tab first.")

# ==========================================================
# SETTINGS
# ==========================================================

elif page == "⚙ Settings":
    st.title("⚙ Settings")
    st.write("**App version:**", APP_VERSION)
    st.write("**Log file:** automation.log")
    try:
        with open("automation.log", "r", encoding="utf-8") as f:
            log_lines = f.readlines()[-50:]
        st.text_area("Recent log entries (last 50 lines)", "".join(log_lines), height=300)
    except FileNotFoundError:
        st.info("No log entries yet — run the automation at least once.")

# ---------------- Footer ----------------

st.markdown("---")
st.caption(f"PMO Recruitment Automation • {APP_VERSION} • Synechron Internal Tool")