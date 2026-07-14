# PMO Recruitment Automation — v2.0.0

Automates reconciliation of the Beeline requisition Base Sheet against the
latest Beeline export and the Submission Tracker, and produces a formatted
`Final_Report.xlsx` plus an interactive Streamlit dashboard.

## Features

- Upload Base Sheet, Latest Beeline Dump, and Submission Tracker (.xlsx)
- Auto data cleaning (whitespace trim, duplicate row removal)
- Base vs Dump comparison: New Positions, Closed Positions, Status Changed
- VLOOKUP-style status lookup
- Submission Count per requisition
- Formatted, multi-sheet `Final_Report.xlsx` (bold headers, colored header
  row, borders, alternating row colors, auto column widths, frozen header row)
- Dashboard: KPI cards, pie chart (status distribution), bar chart
  (submission count), line chart (positions by month)
- Filters: Year, Month, LOB, Status (dashboard view only — downloaded
  report is always the full dataset)
- Friendly validation errors — never a raw `KeyError`/traceback in the UI
- Duplicate-ID detection
- `automation.log` — logs upload time, row counts, errors, and generation
  time for every run
- Progress bar + success animation on report generation

## Project Structure

```
excel_automation/
│
├── app.py                # Streamlit UI (pages, filters, KPI cards, charts)
├── main.py                # Automation pipeline orchestration
├── utils.py                # Cleaning, logging, column auto-detection helpers
├── validation.py           # File/column/duplicate validation, ValidationError
├── report_generator.py     # Excel writing + professional styling
├── charts.py                # Plotly chart builders + KPI card renderer
├── requirements.txt
└── README.md
```

## Setup

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Required Columns

| File                     | Required column(s)                              |
|---------------------------|--------------------------------------------------|
| Base Sheet                 | `Beeline ID`, `BeeLine Status ( Don’t touch this)` |
| Latest Beeline Export      | `Request ID`, `Status`                            |
| Submission Tracker         | `Beeline ID`                                      |

Optional (auto-detected, filters disable gracefully if absent):
- A date-like column in the Base Sheet (e.g. `Open Date`) — powers the
  Year/Month filters and the "Positions by Month" chart.
- An `LOB` / `Department` / `Line of Business` column in the Base Sheet —
  powers the LOB filter.

## Report Sheets

1. **Summary** — headline counts
2. **Full Comparison** — dump joined against base status (VLOOKUP-style)
3. **New Positions** — in dump, not in base
4. **Closed Positions** — in base, not in latest dump
5. **Status Changed** — status differs between base and dump
6. **Submission Count** — submissions grouped by requisition
7. **Updated Base Sheet** — base sheet with submission counts appended

## Logs

Every run appends to `automation.log` in the working directory:
upload/read timing, row counts per file, comparison results, report
generation timing, and any errors (with full tracebacks for unexpected
failures).

## Notes for Developers

- Column name constants live at the top of `main.py`
  (`BASE_ID_COL`, `BASE_STATUS_COL`, `DUMP_ID_COL`, `DUMP_STATUS_COL`) —
  update these in one place if source file headers ever change.
- `validation.ValidationError` is the only exception type app.py needs to
  catch for user-facing errors; anything else is logged and shown as a
  generic "please try again" message so the app never crashes to a blank
  Streamlit error screen.