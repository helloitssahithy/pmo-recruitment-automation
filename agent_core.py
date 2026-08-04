"""
agent_core.py
-------------
The "PMO Monitoring Agent" — a decision layer on top of main.py's
pipeline results. It does three things:
  1. Scans the results using a fixed set of threshold rules and decides
     what's actually worth flagging (no LLM involved — so it can never
     hallucinate a false alarm, and never needs an API key or internet
     connection to work).
  2. Ranks findings by severity: CRITICAL / WARNING / INFO.
  3. Writes a plain-English executive briefing paragraph from those
     findings.

This is what makes it an "agent" rather than just another report sheet:
a report shows numbers, this decides which numbers matter right now and
explains why in plain language — the same judgment call a human PMO
analyst makes scanning a spreadsheet, just automated and instant.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List

import pandas as pd

# -----------------------------------------------------------------------
# Tunable thresholds — these ARE the agent's judgment calls. Change a
# number here and the agent's behavior changes everywhere, instantly.
# -----------------------------------------------------------------------
CRITICAL_AGING_DAYS = 45
WARNING_AGING_DAYS = 30
BUCKET_IMBALANCE_RATIO = 1.5
UNMAPPED_SUBMISSIONS_WARN_PCT = 0.10

SEVERITY_ORDER = {"CRITICAL": 0, "WARNING": 1, "INFO": 2}
SEVERITY_ICON = {"CRITICAL": "🔴", "WARNING": "🟡", "INFO": "🔵"}


@dataclass
class Finding:
    """One thing the agent noticed. severity drives sort order and the
    color/icon shown in the UI."""
    severity: str  # "CRITICAL" | "WARNING" | "INFO"
    title: str
    detail: str
    recommendation: str
    data: pd.DataFrame = field(default_factory=pd.DataFrame)


def _finding_stale_open_roles(open_roles_detail: pd.DataFrame, open_aging_df: pd.DataFrame) -> List[Finding]:
    """Roles that are Open, have 0 submissions, AND have been open a
    long time — the single highest-value thing an agent can surface,
    since these are the roles most likely to miss a deadline.
    """
    findings: List[Finding] = []
    if open_roles_detail.empty or open_aging_df.empty:
        return findings
    if "Submission Count" not in open_roles_detail.columns or "Beeline ID" not in open_roles_detail.columns:
        return findings
    if "Aging" not in open_aging_df.columns or "Beeline ID" not in open_aging_df.columns:
        return findings

    zero_sub_ids = set(
        open_roles_detail.loc[open_roles_detail["Submission Count"] == 0, "Beeline ID"].astype(str)
    )
    if not zero_sub_ids:
        return findings

    stale = open_aging_df[
        open_aging_df["Beeline ID"].astype(str).isin(zero_sub_ids)
        & (pd.to_numeric(open_aging_df["Aging"], errors="coerce") >= WARNING_AGING_DAYS)
    ].copy()
    if stale.empty:
        return findings

    aging_numeric = pd.to_numeric(stale["Aging"], errors="coerce")
    critical = stale[aging_numeric >= CRITICAL_AGING_DAYS]
    warning = stale[aging_numeric < CRITICAL_AGING_DAYS]

    if not critical.empty:
        findings.append(Finding(
            severity="CRITICAL",
            title=f"{len(critical)} role(s) open {CRITICAL_AGING_DAYS}+ days with ZERO submissions",
            detail=(
                f"These roles have had no candidate submitted at all and have already been "
                f"open for {CRITICAL_AGING_DAYS}+ days. Every day past this point increases "
                f"risk of missing the client deadline."
            ),
            recommendation="Escalate to the assigned TM/recruiter today; consider re-sourcing or vendor reassignment.",
            data=critical,
        ))
    if not warning.empty:
        findings.append(Finding(
            severity="WARNING",
            title=f"{len(warning)} role(s) open {WARNING_AGING_DAYS}-{CRITICAL_AGING_DAYS} days with zero submissions",
            detail="These are trending toward critical — no submissions yet, and aging is climbing.",
            recommendation="Check in with the assigned recruiter this week, before these become critical.",
            data=warning,
        ))
    return findings


def _finding_bucket_imbalance(role_submission_summary: pd.DataFrame) -> List[Finding]:
    """Compares TA Team vs Vendor (vs any future bucket) on 'yet to
    submit %'. A big gap usually means one side is overloaded relative
    to the other — worth a PMO check-in.
    """
    findings: List[Finding] = []
    if role_submission_summary.empty:
        return findings

    # NEW
    buckets = role_submission_summary[role_submission_summary["Bucket"] != "Overall (TA Team + Vendor)"].copy()
    if len(buckets) < 2:
        return findings

    # NEW
    buckets["Yet to Submit %"] = buckets.apply(
        lambda r: (r["Yet to Submit Profiles"] / r["Total Open Positions"] * 100) if r["Total Open Positions"] else 0,
        axis=1,
    )
    buckets = buckets.sort_values("Yet to Submit %", ascending=False)
    worst, best = buckets.iloc[0], buckets.iloc[-1]

    if worst["Yet to Submit %"] == 0 and best["Yet to Submit %"] == 0:
        return findings

    ratio = (worst["Yet to Submit %"] + 1) / (best["Yet to Submit %"] + 1)
    if ratio >= BUCKET_IMBALANCE_RATIO and worst["Total Open Positions"] > 0:
        findings.append(Finding(
            severity="WARNING",
            title=f"{worst['Bucket']} is lagging behind {best['Bucket']} on submission coverage",
            detail=(
                f"{worst['Bucket']}: {int(worst['Yet to Submit Profiles'])} of "
                f"{int(worst['Total Open Positions'])} open positions ({worst['Yet to Submit %']:.0f}%) "
                f"still have zero submissions, vs {best['Bucket']} at {best['Yet to Submit %']:.0f}%."
            ),
            recommendation=f"Consider rebalancing load or checking in with {worst['Bucket']}'s team lead.",
            data=buckets[["Bucket", "Total Open Positions", "Yet to Submit Profiles", "Yet to Submit %"]],
        ))
    return findings


def _finding_worst_lob_aging(aging_by_lob_df: pd.DataFrame) -> List[Finding]:
    """Which LOB has the worst average aging right now — a good one-liner for an exec briefing."""
    findings: List[Finding] = []
    if aging_by_lob_df.empty or "Avg Aging (days)" not in aging_by_lob_df.columns:
        return findings

    worst = aging_by_lob_df.sort_values("Avg Aging (days)", ascending=False).iloc[0]
    if worst["Avg Aging (days)"] >= WARNING_AGING_DAYS:
        findings.append(Finding(
            severity="CRITICAL" if worst["Avg Aging (days)"] >= CRITICAL_AGING_DAYS else "WARNING",
            title=f"{worst['LOB']} has the highest average aging: {worst['Avg Aging (days)']:.0f} days",
            detail=f"{int(worst['Open Positions'])} open position(s) in {worst['LOB']} are averaging {worst['Avg Aging (days)']:.0f} days open.",
            recommendation=f"Review {worst['LOB']}'s open pipeline in this week's PMO sync.",
            data=aging_by_lob_df.head(3),
        ))
    return findings


def _finding_unmapped_submissions(summary_metrics: Dict[str, float]) -> List[Finding]:
    """Data-quality flag: submissions with no Beeline ID attached."""
    findings: List[Finding] = []
    unmapped = summary_metrics.get("Unmapped Submissions (no Beeline ID)", 0)
    total_seen = unmapped + summary_metrics.get("Total Submissions", 0)
    if total_seen == 0:
        return findings
    pct = unmapped / total_seen
    if pct >= UNMAPPED_SUBMISSIONS_WARN_PCT and unmapped > 0:
        findings.append(Finding(
            severity="INFO",
            title=f"{int(unmapped)} submissions ({pct:.0%}) aren't linked to any Beeline ID",
            detail="These submissions can't be counted toward any role's coverage until a Beeline ID is added.",
            recommendation="Ask the recruiting team to backfill Beeline ID on these records.",
        ))
    return findings


def analyze(result: Dict[str, Any]) -> List[Finding]:
    """Run every rule against a run_automation()-shaped result dict and
    return all findings, sorted CRITICAL -> WARNING -> INFO.

    Args:
        result: dict with keys "summary", "open_roles_detail",
            "open_aging", "role_submission_summary", "aging_by_lob" —
            i.e. exactly the dataframes main.run_automation() returns.

    Returns:
        List of Finding, most severe first.
    """
    summary_metrics = dict(zip(result["summary"]["Metric"], result["summary"]["Count"]))

    findings: List[Finding] = []
    findings += _finding_stale_open_roles(result.get("open_roles_detail", pd.DataFrame()), result.get("open_aging", pd.DataFrame()))
    findings += _finding_bucket_imbalance(result.get("role_submission_summary", pd.DataFrame()))
    findings += _finding_worst_lob_aging(result.get("aging_by_lob", pd.DataFrame()))
    findings += _finding_unmapped_submissions(summary_metrics)

    findings.sort(key=lambda f: SEVERITY_ORDER[f.severity])
    return findings


def reasoning_trace(result: Dict[str, Any], findings: List[Finding]) -> List[str]:
    """A short list of plain-English 'thinking steps' for display in the
    UI — this is what makes it feel like an agent reasoning through the
    data live, rather than a static report loading. Purely a display
    layer over numbers already computed — nothing here is invented.
    """
    summary_metrics = dict(zip(result["summary"]["Metric"], result["summary"]["Count"]))
    total_positions = int(summary_metrics.get("Total Positions", 0))
    open_roles = int(summary_metrics.get("Total Open Positions", 0))
    critical_count = sum(1 for f in findings if f.severity == "CRITICAL")
    warning_count = sum(1 for f in findings if f.severity == "WARNING")

    steps = [
        f"Scanning {total_positions} positions across the Base Sheet...",
        f"Found {open_roles} genuinely open roles (TA Team / Vendor / TBD)...",
        "Checking aging vs. submission coverage for every open role...",
        "Comparing TA Team vs Vendor submission performance...",
        "Checking data quality (unmapped submissions)...",
    ]
    if critical_count:
        steps.append(f"⚠ {critical_count} critical issue(s) found — prioritizing these first.")
    elif warning_count:
        steps.append(f"{warning_count} item(s) worth a closer look — no critical issues.")
    else:
        steps.append("No critical or warning issues found — pipeline looks healthy.")
    steps.append("Drafting executive briefing...")
    return steps


def generate_briefing(result: Dict[str, Any], findings: List[Finding]) -> str:
    """Build the plain-English executive briefing paragraph from
    findings — fully offline and template-based, so it can never fail
    or say something incorrect live in a demo.

    Args:
        result: The dict returned by main.run_automation().
        findings: Output of analyze(result).

    Returns:
        A multi-paragraph briefing string (markdown-lite: **bold** only).
    """
    summary_metrics = dict(zip(result["summary"]["Metric"], result["summary"]["Count"]))
    total_positions = int(summary_metrics.get("Total Positions", 0))
    open_roles = int(summary_metrics.get("Total Open Positions", 0))
    yet_to_submit = int(summary_metrics.get("Yet to Submit Profiles", 0))
    closed = int(summary_metrics.get("Closed Positions", 0))
    total_submissions = int(summary_metrics.get("Total Submissions", 0))

    critical = [f for f in findings if f.severity == "CRITICAL"]
    warning = [f for f in findings if f.severity == "WARNING"]

    lines = [
        f"**PMO Pipeline Briefing** — {total_positions} total positions tracked, "
        f"{open_roles} currently open, {closed} closed this period, "
        f"{total_submissions} total submissions received."
    ]

    if not critical and not warning:
        lines.append(
            "No critical or warning-level issues were found this run — the open pipeline "
            "is being actively worked and submission coverage looks healthy."
        )
    else:
        if critical:
            lines.append(
                f"**{len(critical)} item(s) need attention today:** " +
                " ".join(f"{f.title}." for f in critical)
            )
        if warning:
            lines.append(
                f"**{len(warning)} item(s) worth watching this week:** " +
                " ".join(f"{f.title}." for f in warning)
            )

    if open_roles and yet_to_submit:
        lines.append(
            f"Overall, {yet_to_submit} of {open_roles} open roles "
            f"({yet_to_submit / open_roles * 100:.0f}%) still have zero submissions."
        )

    return "\n\n".join(lines)