"""
app.py
------
Streamlit UI for the PMO Recruitment Automation tool.

Handles: file upload, validation errors, running the automation pipeline,
filters, KPI cards, charts, the Open Positions tab, the PMO Agent tab,
and report download. All heavy lifting lives in main.py /
report_generator.py / charts.py / utils.py / validation.py /
agent_core.py — this file is presentation only.
"""

from __future__ import annotations

import time

import pandas as pd
import streamlit as st

import agent_core
import llm_chatbot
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

APP_VERSION = "v2.4.0"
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
    ["🏠 Dashboard", "📌 Open Positions", "🤖 PMO Agent", "💬 Ask My Report",
     "📊 Analytics", "📄 Reports", "⚙ Settings"],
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

    with st.expander("⚙️ Advanced — manually pick sheet / header row (only if auto-detect fails)"):
        st.caption(
            "Leave these blank to let the app auto-detect. Only fill these in if you got an "
            "error saying the required column couldn't be found — type the exact sheet name and "
            "which row (0 = first row) actually has the column headers."
        )
        ov_col1, ov_col2 = st.columns(2)
        with ov_col1:
            st.markdown("**Base Sheet**")
            base_sheet_override = st.text_input("Exact sheet name", key="base_sheet_ov", value="")
            base_header_override = st.number_input(
                "Header row (0 = first row)", min_value=0, max_value=50, value=0, key="base_header_ov"
            )
        with ov_col2:
            st.markdown("**Submission Tracker**")
            sub_sheet_override = st.text_input("Exact sheet name", key="sub_sheet_ov", value="")
            sub_header_override = st.number_input(
                "Header row (0 = first row)", min_value=0, max_value=50, value=0, key="sub_header_ov"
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
                result = run_automation(
                    base_file, dump_file, submission_file, DEFAULT_DOLLAR_RATE,
                    base_sheet_override=base_sheet_override or None,
                    base_header_override=int(base_header_override) if base_sheet_override else None,
                    submission_sheet_override=sub_sheet_override or None,
                    submission_header_override=int(sub_header_override) if sub_sheet_override else None,
                )

                progress.progress(90, text="Formatting Final_Report.xlsx...")
                time.sleep(0.15)

                progress.progress(100, text="Done!")

                for key in (
                    "summary", "open_positions_summary", "open_positions_detail", "selects_onboarded",
                    "new_positions", "closed_positions", "status_changed",
                    "filled_opt_breakdown", "opt_status_breakdown", "positions_summary",
                    "submission_count", "unmapped_submissions",
                    "open_aging", "aging_by_lob", "base_df", "status_lookup", "report_file",
                ):
                    st.session_state[key] = result[key]
                st.session_state.pop("agent_findings", None)
                st.session_state.pop("agent_briefing", None)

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
            year = st.selectbox("Year", years, disabled=(date_col is None))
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
        # KPI Cards — all pulled straight from summary_df, guaranteed to
        # match the report's Summary sheet and the Open Positions tab.
        # -----------------------------
        st.markdown("---")
        st.subheader("📊 Dashboard Summary")
        render_kpi_cards(
            total_positions=int(metrics.get("Total Positions", 0)),
            new_positions=int(metrics.get("New Positions", 0)),
            closed_positions=int(metrics.get("Closed Positions", 0)),
            status_changed=int(metrics.get("Status Changed", 0)),
            total_submissions=int(metrics.get("Total Submissions", 0)),
            selections=int(metrics.get("Selects", 0)) + int(metrics.get("Onboarded", 0)),
            avg_aging_days=avg_aging_days,
        )
        st.caption(
            "ℹ️ These numbers always match the 'Summary' sheet in the downloaded report "
            "and the 📌 Open Positions tab exactly — one method used everywhere."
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

        st.markdown("---")
        st.subheader("✅ Filled Positions — How They Were Filled")
        render_filled_opt_breakdown(st.session_state["filled_opt_breakdown"])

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
# OPEN POSITIONS (dedicated tab)
# ==========================================================

elif page == "📌 Open Positions":
    st.title("📌 Open Positions")
    st.caption(
        "Scope: BeeLine Status = Open AND OPT Status in (TA Team, Vendor). "
        "Every number below is a SUM of the Positions/Submission Count column — "
        "the same method, every time, no matter what data is uploaded."
    )

    if "summary" not in st.session_state:
        st.info("Generate a report on the Dashboard tab first.")
    else:
        summary = st.session_state["summary"]
        metrics = dict(zip(summary["Metric"], summary["Count"]))
        open_positions_summary = st.session_state["open_positions_summary"]
        open_positions_detail = st.session_state["open_positions_detail"]
        selects_onboarded = st.session_state["selects_onboarded"]

        st.markdown("### 🔢 Headline Numbers")
        m1, m2, m3 = st.columns(3)
        with m1:
            st.metric("Total Open Positions", int(metrics.get("Total Open Positions", 0)))
        with m2:
            st.metric("Total Submissions", int(metrics.get("Total Submissions - Open Positions", 0)))
        with m3:
            st.metric("Yet to Submit Profiles", int(metrics.get("Yet to Submit Profiles", 0)))

        m4, m5 = st.columns(2)
        with m4:
            st.metric("Profiles Waiting — TA Team", int(metrics.get("Profiles Waiting - TA Team", 0)))
        with m5:
            st.metric("Profiles Waiting — Vendor", int(metrics.get("Profiles Waiting - Vendor", 0)))

        m6, m7 = st.columns(2)
        with m6:
            st.metric("Selects", int(metrics.get("Selects", 0)))
        with m7:
            st.metric("Onboarded", int(metrics.get("Onboarded", 0)))

        st.markdown("---")
        st.markdown("### 📋 Breakdown by Bucket (Overall / TA Team / Vendor)")
        st.dataframe(open_positions_summary, use_container_width=True, hide_index=True)

        st.markdown("---")
        st.markdown("### 🔍 Row-Level Detail — for manual verification")
        st.caption(
            "Every row here is BeeLine Status = Open AND OPT Status in (TA Team, Vendor). "
            "Add up the Positions column yourself and it will match the numbers above exactly."
        )
        st.dataframe(open_positions_detail, use_container_width=True, hide_index=True)

        st.markdown("---")
        st.markdown("### 🎯 Selects & Onboarded (entire Base Sheet, no status filter)")
        st.dataframe(selects_onboarded, use_container_width=True, hide_index=True)

# ==========================================================
# PMO AGENT
# ==========================================================

elif page == "🤖 PMO Agent":
    st.title("🤖 PMO Monitoring Agent")
    st.caption(
        "Scans your last generated report, decides what needs attention, and drafts "
        "a plain-English briefing — fully automatic, no extra input needed."
    )

    if "summary" not in st.session_state:
        st.info("Generate a report on the Dashboard tab first — the agent analyzes that report's results.")
    else:
        if st.button("🔍 Run Agent Analysis", use_container_width=True, type="primary"):
            agent_input = {
                "summary": st.session_state["summary"],
                "open_roles_detail": st.session_state["open_positions_detail"],
                "open_aging": st.session_state["open_aging"],
                "role_submission_summary": st.session_state["open_positions_summary"],
                "aging_by_lob": st.session_state["aging_by_lob"],
            }
            findings = agent_core.analyze(agent_input)
            trace = agent_core.reasoning_trace(agent_input, findings)

            with st.status("🤖 Agent is analyzing your pipeline...", expanded=True) as status:
                for step in trace:
                    st.write(step)
                    time.sleep(0.4)
                status.update(label="✅ Analysis complete", state="complete")

            st.session_state["agent_findings"] = findings
            st.session_state["agent_briefing"] = agent_core.generate_briefing(agent_input, findings)

        if "agent_findings" in st.session_state:
            findings = st.session_state["agent_findings"]
            briefing = st.session_state["agent_briefing"]

            st.markdown("---")
            st.subheader("📋 Executive Briefing")
            st.markdown(briefing)
            st.download_button(
                "⬇️ Download Briefing (.txt)",
                data=briefing.replace("**", ""),
                file_name="PMO_Agent_Briefing.txt",
                mime="text/plain",
            )

            st.markdown("---")
            st.subheader(f"🔎 Findings ({len(findings)})")
            if not findings:
                st.success("No issues found — pipeline looks healthy.")
            for f in findings:
                icon = agent_core.SEVERITY_ICON[f.severity]
                box = {"CRITICAL": st.error, "WARNING": st.warning, "INFO": st.info}[f.severity]
                with box(f"{icon} **{f.title}**"):
                    st.write(f.detail)
                    st.caption(f"💡 Recommendation: {f.recommendation}")
                    if not f.data.empty:
                        st.dataframe(f.data, use_container_width=True, hide_index=True)

# ==========================================================
# ASK MY REPORT (LLM chatbot)
# ==========================================================

elif page == "💬 Ask My Report":
    st.title("💬 Ask My Report")
    st.caption(
        "Ask questions in plain English about your last generated report. "
        "Answers are grounded only in numbers already computed on the Dashboard tab — "
        "the AI never sees raw files and never invents a figure."
    )

    if "summary" not in st.session_state:
        st.info("Generate a report on the Dashboard tab first, then come back and ask away.")
    else:
        report_data = {
            "summary": st.session_state["summary"],
            "open_positions_summary": st.session_state["open_positions_summary"],
            "selects_onboarded": st.session_state["selects_onboarded"],
            "aging_by_lob": st.session_state["aging_by_lob"],
            "open_aging": st.session_state["open_aging"],
        }

        if "chat_history" not in st.session_state:
            st.session_state["chat_history"] = []

        for role, msg in st.session_state["chat_history"]:
            st.chat_message(role).write(msg)

        if question := st.chat_input("e.g. Which LOB has the highest aging?"):
            st.chat_message("user").write(question)
            with st.spinner("Thinking..."):
                answer = llm_chatbot.answer_question(question, report_data)
            st.chat_message("assistant").write(answer)
            st.session_state["chat_history"].append(("user", question))
            st.session_state["chat_history"].append(("assistant", answer))

        if st.session_state["chat_history"] and st.button("🗑️ Clear chat"):
            st.session_state["chat_history"] = []
            st.rerun()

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
            ("Open Positions Summary", "open_positions_summary"),
            ("Open Positions Detail", "open_positions_detail"),
            ("Selects & Onboarded", "selects_onboarded"),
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