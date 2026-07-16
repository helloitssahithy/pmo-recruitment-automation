"""
charts.py
---------
All Streamlit visual components: KPI cards, pie/bar/line charts, the
Filled-OPT-Status breakdown, aging charts, and the download-statistics
panel. Kept separate from app.py so the dashboard layout logic doesn't
get tangled up with chart-building logic.
"""

from __future__ import annotations

from typing import Optional

import pandas as pd
import plotly.express as px
import streamlit as st

from utils import bucket_aging

BRAND_COLORS = ["#1F4E78", "#2E86AB", "#5DA9E9", "#8FC1E3", "#C4E1F5", "#F2A65A"]


def render_kpi_cards(
    total_positions: int,
    new_positions: int,
    closed_positions: int,
    status_changed: int,
    total_submissions: int,
    selections: int = 0,
    avg_aging_days: Optional[float] = None,
) -> None:
    """Render the top-row KPI metric cards with icons.

    Args:
        total_positions: Total positions in the latest dump.
        new_positions: Count of newly detected positions.
        closed_positions: Count of closed positions.
        status_changed: Count of positions whose status changed.
        total_submissions: Total submission records.
        selections: Count of Filled positions whose OPT Status is Hold,
            Select, or Onboarded (an actual PMO selection, as opposed to
            a Filled position closed by another vendor). Defaults to 0
            so existing callers that don't pass it keep working.
        avg_aging_days: Average "days open" across currently Open Base
            Sheet positions. Pass None (default) if no Aging column was
            detected — the card is simply omitted, so this stays
            backward compatible with any existing callers.
    """
    num_cols = 7 if avg_aging_days is not None else 6
    cols = st.columns(num_cols)

    with cols[0]:
        st.metric("📋 Total Positions", total_positions)
    with cols[1]:
        st.metric("🆕 New Positions", new_positions)
    with cols[2]:
        st.metric("❌ Closed Positions", closed_positions)
    with cols[3]:
        st.metric("🔄 Status Changed", status_changed)
    with cols[4]:
        st.metric("👥 Total Submissions", total_submissions)
    with cols[5]:
        st.metric("✅ Selections", selections)
    if avg_aging_days is not None:
        with cols[6]:
            st.metric("📅 Avg Aging (Open)", f"{avg_aging_days:.0f} days")


def render_status_pie(df: pd.DataFrame, status_col: str) -> None:
    """Render a pie chart of status distribution.

    Args:
        df: Dataframe containing a status column.
        status_col: Name of the column holding status values.
    """
    if df.empty or status_col not in df.columns:
        st.info("No status data available for the current filters.")
        return

    counts = df[status_col].fillna("Unknown").value_counts().reset_index()
    counts.columns = ["Status", "Count"]

    fig = px.pie(
        counts,
        names="Status",
        values="Count",
        title="Status Distribution",
        color_discrete_sequence=BRAND_COLORS,
        hole=0.35,
    )
    fig.update_traces(textposition="inside", textinfo="percent+label")
    st.plotly_chart(fig, use_container_width=True, key="chart_status_pie")


def render_submission_bar(submission_df: pd.DataFrame, id_col: str = "Beeline ID",
                           count_col: str = "Submission Count", top_n: int = 15) -> None:
    """Render a bar chart of submission counts per requisition (top N).

    Args:
        submission_df: Dataframe with an ID column and a count column.
        id_col: Name of the ID column.
        count_col: Name of the numeric count column.
        top_n: Number of top rows to display, to keep the chart readable.
    """
    if submission_df.empty or id_col not in submission_df.columns or count_col not in submission_df.columns:
        st.info("No submission data available for the current filters.")
        return

    top_df = submission_df.sort_values(count_col, ascending=False).head(top_n)

    fig = px.bar(
        top_df,
        x=id_col,
        y=count_col,
        title=f"Submission Count (Top {top_n} Requisitions)",
        color_discrete_sequence=[BRAND_COLORS[1]],
    )
    fig.update_layout(xaxis_title="Requisition (Beeline ID)", yaxis_title="Submissions", xaxis_type="category")
    st.plotly_chart(fig, use_container_width=True, key="chart_submission_bar")


def render_positions_by_month(df: pd.DataFrame, date_col: Optional[str]) -> None:
    """Render a line chart of position counts by month.

    Args:
        df: Dataframe containing a date-like column.
        date_col: Name of the date column, or None if no date column
            could be detected (renders an info message instead).
    """
    if date_col is None or df.empty or date_col not in df.columns:
        st.info("No date column detected — Positions by Month chart is unavailable for this file.")
        return

    dated = df.copy()
    dated[date_col] = pd.to_datetime(dated[date_col], errors="coerce")
    dated = dated.dropna(subset=[date_col])

    if dated.empty:
        st.info("Date column found, but no valid dates could be parsed.")
        return

    dated["Month"] = dated[date_col].dt.to_period("M").astype(str)
    monthly = dated.groupby("Month").size().reset_index(name="Positions")
    monthly = monthly.sort_values("Month")

    fig = px.line(
        monthly,
        x="Month",
        y="Positions",
        title="Positions by Month",
        markers=True,
        color_discrete_sequence=[BRAND_COLORS[0]],
    )
    st.plotly_chart(fig, use_container_width=True, key="chart_positions_by_month")


def render_filled_opt_breakdown(breakdown_df: pd.DataFrame) -> None:
    """Render the 'how Filled positions were actually filled' breakdown —
    a bar chart of OPT Status counts (Select, Onboarded, Closed, TA Team,
    etc.) restricted to positions where BeeLine Status == Filled.

    Args:
        breakdown_df: Output of main.build_filled_opt_breakdown(). Must
            have columns: OPT Status, Description, Count.
    """
    if breakdown_df.empty:
        st.info("No 'Filled' positions found — nothing to break down yet.")
        return

    fig = px.bar(
        breakdown_df,
        x="OPT Status",
        y="Count",
        title="Filled Positions — Breakdown by OPT Status",
        color_discrete_sequence=[BRAND_COLORS[0]],
        text="Count",
        hover_data={"Description": True, "Count": True, "OPT Status": False},
    )
    fig.update_traces(textposition="outside")
    fig.update_layout(xaxis_title="OPT Status", yaxis_title="Count of Filled Positions")
    st.plotly_chart(fig, use_container_width=True, key="chart_filled_opt_breakdown")

    with st.expander("📋 View as table (with descriptions)"):
        st.dataframe(breakdown_df, use_container_width=True, hide_index=True)


def render_aging_chart(df: pd.DataFrame, aging_col: str) -> None:
    """Render a bucketed bar chart of how long positions have been open.

    Intended to be called with df already filtered down to currently
    Open positions — aging isn't a meaningful metric for Filled or
    Cancelled positions, so mixing them in would understate how stale
    the genuinely open pipeline is. Uses utils.bucket_aging() so the
    bucket boundaries always match the "Open Positions Aging" sheet in
    the downloaded report.

    Args:
        df: Dataframe containing a numeric "days open" column, ideally
            pre-filtered to Open positions only.
        aging_col: Name of the Aging (days) column.
    """
    if df.empty or aging_col not in df.columns:
        st.info("No aging data available for the current filters.")
        return

    aging = pd.to_numeric(df[aging_col], errors="coerce").dropna()
    if aging.empty:
        st.info("Aging column found, but no valid numeric values could be parsed.")
        return

    from utils import AGING_BUCKET_LABELS
    bucketed = bucket_aging(aging)
    counts = bucketed.value_counts().reindex(AGING_BUCKET_LABELS).reset_index()
    counts.columns = ["Aging Bucket", "Count"]

    fig = px.bar(
        counts,
        x="Aging Bucket",
        y="Count",
        title="Open Positions — Aging Distribution",
        color_discrete_sequence=[BRAND_COLORS[5]],
        text="Count",
    )
    fig.update_traces(textposition="outside")
    fig.update_layout(xaxis_title="Days Open", yaxis_title="Number of Positions")
    st.plotly_chart(fig, use_container_width=True, key="chart_aging_distribution")

    st.caption(f"📅 Average aging: **{aging.mean():.1f} days** across {len(aging)} open position(s).")


def render_aging_by_lob(aging_by_lob_df: pd.DataFrame) -> None:
    """Render average aging (days) per LOB, for currently Open positions.

    Args:
        aging_by_lob_df: Output of main.build_aging_report()'s second
            return value. Must have columns: LOB, Avg Aging (days),
            Open Positions.
    """
    if aging_by_lob_df.empty:
        st.info("No LOB/Aging data available to break down by LOB.")
        return

    fig = px.bar(
        aging_by_lob_df,
        x="LOB",
        y="Avg Aging (days)",
        title="Average Aging by LOB (Open Positions)",
        color_discrete_sequence=[BRAND_COLORS[2]],
        text="Avg Aging (days)",
        hover_data={"Open Positions": True},
    )
    fig.update_traces(textposition="outside")
    fig.update_layout(xaxis_title="LOB", yaxis_title="Avg Aging (days)")
    st.plotly_chart(fig, use_container_width=True, key="chart_aging_by_lob")

    with st.expander("📋 View as table"):
        st.dataframe(aging_by_lob_df, use_container_width=True, hide_index=True)


def render_download_stats(report_file: str) -> None:
    """Show a small stats panel about the generated report file.

    Args:
        report_file: Path to the generated Excel report.
    """
    import os

    if not os.path.exists(report_file):
        return

    size_kb = os.path.getsize(report_file) / 1024
    st.caption(f"📦 Report size: {size_kb:.1f} KB &nbsp;|&nbsp; 📄 File: {report_file}")