"""
report_generator.py
--------------------
Builds the polished Final_Report.xlsx: writes every sheet, then applies
consistent professional formatting (bold header, header fill, borders,
alternating row colors, auto-sized columns, frozen header row, wrapped
text).
"""

from __future__ import annotations

from typing import Dict

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# ---- Styling constants -----------------------------------------------
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
ALT_ROW_FILL = PatternFill(start_color="F2F6FB", end_color="F2F6FB", fill_type="solid")
THIN_SIDE = Side(style="thin", color="B7C3D0")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
MAX_COL_WIDTH = 45
MIN_COL_WIDTH = 10


def _style_sheet(ws: Worksheet) -> None:
    """Apply header styling, borders, alternating rows, freeze pane, and
    auto-sized columns to a single worksheet.

    Args:
        ws: An openpyxl worksheet that already has data written to it.
    """
    if ws.max_row == 0 or ws.max_column == 0:
        return

    # --- Header row ---
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    # --- Body rows: borders + alternating fill + wrap ---
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        fill = ALT_ROW_FILL if row_idx % 2 == 0 else None
        for cell in row:
            cell.border = CELL_BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if fill:
                cell.fill = fill

    # --- Freeze header row ---
    ws.freeze_panes = "A2"

    # --- Auto-fit column widths (approximate, based on max content length) ---
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        longest = 0
        for cell in ws[letter]:
            if cell.value is not None:
                longest = max(longest, len(str(cell.value)))
        width = min(max(longest + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
        ws.column_dimensions[letter].width = width


def generate_final_report(sheets: Dict[str, pd.DataFrame], report_file: str = "Final_Report.xlsx") -> str:
    """Write each dataframe to its own sheet and apply professional styling.

    Args:
        sheets: Mapping of sheet name -> dataframe. Sheet name order in
            this dict determines the tab order in the workbook. Expected
            keys (in the recommended order): Summary, Full Comparison,
            New Positions, Closed Positions, Status Changed,
            Submission Count, Updated Base Sheet.
        report_file: Output file path.

    Returns:
        The path to the generated report file.
    """
    with pd.ExcelWriter(report_file, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            # Excel sheet names are capped at 31 chars
            safe_name = sheet_name[:31]
            (df if df is not None else pd.DataFrame()).to_excel(writer, sheet_name=safe_name, index=False)

    wb = load_workbook(report_file)
    for sheet_name in wb.sheetnames:
        _style_sheet(wb[sheet_name])
    wb.save(report_file)

    return report_file