"""
charts.py
---------
All Streamlit visual components: KPI cards, pie/bar/line charts, and the
download-statistics panel. Kept separate from app.py so the dashboard
layout logic doesn't get tangled up with chart-building logic.
"""

from __future__ import annotations

from typing import Optional

import pandas as pd
import plotly.express as px
import streamlit as st

BRAND_COLORS = ["#1F4E78", "#2E86AB", "#5DA9E9", "#8FC1E3", "#C4E1F5", "#F2A65A"]


def render_kpi_cards(
    total_positions: int,
    new_positions: int,
    closed_positions: int,
    status_changed: int,
    total_submissions: int,
) -> None:
    """Render the top-row KPI metric cards with icons.

    Args:
        total_positions: Total positions in the latest dump.
        new_positions: Count of newly detected positions.
        closed_positions: Count of closed positions.
        status_changed: Count of positions whose status changed.
        total_submissions: Total submission records.
    """
    col1, col2, col3, col4, col5 = st.columns(5)
    with col1:
        st.metric("📋 Total Positions", total_positions)
    with col2:
        st.metric("🆕 New Positions", new_positions)
    with col3:
        st.metric("❌ Closed Positions", closed_positions)
    with col4:
        st.metric("🔄 Status Changed", status_changed)
    with col5:
        st.metric("👥 Total Submissions", total_submissions)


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
    st.plotly_chart(fig, use_container_width=True)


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
    st.plotly_chart(fig, use_container_width=True)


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
    st.plotly_chart(fig, use_container_width=True)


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