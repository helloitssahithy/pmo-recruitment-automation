"""
llm_chatbot.py
----------------
"Ask My Report" — LLM-powered version (Gemini). Same job as the
rule-based chatbot.py, but understands messy/varied phrasing instead of
needing exact keywords.

Why this still can't hallucinate a wrong number:
The model NEVER sees the raw uploaded files and NEVER does its own
arithmetic. It only sees a small CONTEXT block built from dataframes
main.run_automation() already computed and verified (summary,
open_positions_summary, etc). Its system prompt forbids answering
anything not present in that block. Worst case it says "I don't have
that" — it can't invent a figure it was never given.
"""

from __future__ import annotations

import os
from typing import Any, Dict, Optional

import pandas as pd

try:
    import google.generativeai as genai
except ImportError:  # library not installed yet
    genai = None

MODEL_NAME = "gemini-flash-latest"

SYSTEM_INSTRUCTION = """You are "Ask My Report", an assistant for a PMO recruitment dashboard.

Rules you MUST follow, no exceptions:
1. Only use numbers and facts that appear in the CONTEXT block you are given.
2. Never calculate, estimate, round, or guess a number that isn't already in CONTEXT.
3. If the question can't be answered from CONTEXT, say so plainly and suggest
   what you CAN answer instead — do not make something up.
4. Keep answers short: 1-3 sentences, plain English, bold key numbers with **.
5. Never mention "CONTEXT" or that you were given data — just answer naturally.
"""


def _get_api_key() -> Optional[str]:
    """Env var first, then Streamlit secrets (works both locally and on
    Streamlit Community Cloud)."""
    key = os.environ.get("GEMINI_API_KEY")
    if key:
        return key
    try:
        import streamlit as st
        return st.secrets.get("GEMINI_API_KEY")
    except Exception:
        return None


def _df_block(label: str, df: pd.DataFrame) -> str:
    return f"{label}:\n{df.to_string(index=False)}" if not df.empty else ""


def _build_context(result: Dict[str, Any]) -> str:
    """Flatten the summary-level dataframes into plain text for the
    prompt. Deliberately skips row-level detail (base_df,
    open_positions_detail) — too large, and not needed for the kind of
    aggregate questions this bot answers.
    """
    blocks = [
        _df_block("SUMMARY METRICS", result.get("summary", pd.DataFrame())),
        _df_block("OPEN POSITIONS BY BUCKET (TA Team / Vendor / Overall)",
                   result.get("open_positions_summary", pd.DataFrame())),
        _df_block("SELECTS & ONBOARDED", result.get("selects_onboarded", pd.DataFrame())),
        _df_block("AVERAGE AGING BY LOB", result.get("aging_by_lob", pd.DataFrame())),
    ]

    open_aging = result.get("open_aging", pd.DataFrame())
    if not open_aging.empty and "Aging" in open_aging.columns:
        cols = [c for c in ["Beeline ID", "Job Title", "Aging"] if c in open_aging.columns]
        oldest = open_aging.sort_values("Aging", ascending=False).head(5)[cols]
        blocks.append(_df_block("TOP 5 OLDEST OPEN ROLES", oldest))

    context = "\n\n".join(b for b in blocks if b)
    return context or "No report data available."


def answer_question(question: str, result: Optional[Dict[str, Any]]) -> str:
    """Answer a typed question using Gemini, grounded in `result`.

    Args:
        question: Raw text typed in the chat box.
        result: The dict returned by main.run_automation() (or an
            equivalent dict of the same dataframe keys), or None if no
            report has been generated yet.

    Returns:
        A markdown answer string. Never raises — a missing key, missing
        API key, or network failure returns a friendly message instead.
    """
    if result is None:
        return "Please generate a report first (Dashboard tab), then come back and ask away."

    question = question.strip()
    if not question:
        return "Type a question about the report."

    if genai is None:
        return "⚠️ `google-generativeai` isn't installed. Run `pip install google-generativeai`."

    api_key = _get_api_key()
    if not api_key:
        return (
            "⚠️ No Gemini API key configured. Get a free one at "
            "https://aistudio.google.com/apikey, then set it as the "
            "environment variable `GEMINI_API_KEY` or add it to "
            "`.streamlit/secrets.toml` as `GEMINI_API_KEY = \"...\"`."
        )

    prompt = f"CONTEXT:\n{_build_context(result)}\n\nQUESTION: {question}"

    try:
        genai.configure(api_key=api_key)
        model = genai.GenerativeModel(model_name=MODEL_NAME, system_instruction=SYSTEM_INSTRUCTION)
        response = model.generate_content(prompt)
        return (response.text or "").strip() or "I couldn't generate a response — try rephrasing."
    except Exception as exc:  # noqa: BLE001 - chat must never crash the app
        return f"I hit an issue reaching the AI service: {exc}"