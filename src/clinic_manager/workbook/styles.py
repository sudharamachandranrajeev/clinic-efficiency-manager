"""Shared colours, fonts and small helpers for every sheet.

Change the look of the whole workbook here. Chart series colours follow a
colour-vision-deficiency-validated categorical order. Keep the order.
"""
from __future__ import annotations

import re

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

FONT = "Arial"

# ---- brand / chrome ----
NAVY = "1F3A5F"
TEAL = "1C6E7D"
PAGE = "F3F5F8"
WHITE = "FFFFFF"
BORDER = "D5DBE3"
INK = "1F2933"
INK_2 = "52606D"
MUTED = "8A94A6"
INPUT_FILL = "FFFBEA"     # cells the user types into
CALC_FILL = "F1F3F6"      # formula cells - do not edit
HEADER_INPUT = TEAL
HEADER_CALC = "5B6B7F"

# ---- chart series (validated categorical order) ----
SERIES = ["2A78D6", "EB6834", "1BAF7A", "EDA100", "E87BA4", "008300", "4A3AA7", "E34948"]
GRID = "E1E0D9"
AXIS = "C3C2B7"

# ---- status (reserved - never used for series) ----
STATUS = {
    "good": ("E4F4E4", "0B6B0B"),
    "watch": ("FFF3D1", "8A5A00"),
    "bad": ("FBE2E2", "A62626"),
    "info": ("EEF1F5", "52606D"),
}

NUM_FORMATS = {
    "count": "#,##0",
    "weeks": "0.0",
    "pct": "0.0%",
    "ratio": "0.00",
    "date": "dd/mm/yyyy",
    "hours": "#,##0.0",
}
TEXT_FORMATS = {"count": "#,##0", "weeks": "0.0", "pct": "0.0%", "ratio": "0.00"}

thin = Side(style="thin", color=BORDER)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def font(size=10, bold=False, color=INK, italic=False, underline=None) -> Font:
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic, underline=underline)


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color, end_color=hex_color)


def align(h="left", v="center", wrap=False, indent=0) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)


def col(n: int) -> str:
    return get_column_letter(n)


def add_name(wb, name: str, ref: str) -> None:
    """Create/replace a workbook-scoped defined name."""
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def qs(sheet_title: str) -> str:
    """Quote a sheet name for use in a reference."""
    return f"'{sheet_title}'" if re.search(r"[^A-Za-z0-9_]", sheet_title) else sheet_title


_XLFN = re.compile(r"(?<![\w.])(MINIFS|MAXIFS|IFS|SWITCH|TEXTJOIN|CONCAT|AGGREGATE)\(")


def put_value(cell, value):
    """Write a value that came from a user's file. Text that starts with '=' stays text and never becomes a live formula."""
    cell.value = value
    if cell.data_type == "f":
        cell.data_type = "s"
        cell.quotePrefix = True
    return cell


def xl(formula: str) -> str:
    """Add the _xlfn. prefix Excel stores for post-2007 functions (openpyxl writes formulas verbatim)."""
    formula = _XLFN.sub(r"_xlfn.\1(", formula)
    return formula if formula.startswith("=") else "=" + formula


def title_band(ws, text: str, subtitle: str | None, last_col: int, row: int = 1) -> None:
    """Navy title band across columns A..last_col."""
    for r in (row, row + 1):
        for c in range(1, last_col + 1):
            ws.cell(r, c).fill = fill(NAVY)
    ws.row_dimensions[row].height = 30
    ws.row_dimensions[row + 1].height = 18
    t = ws.cell(row, 1, text)
    t.font = font(16, True, WHITE)
    t.alignment = align(indent=1)
    if subtitle is not None:
        s = ws.cell(row + 1, 1, subtitle)
        s.font = font(9, color="D6E0EA")
        s.alignment = align(indent=1, v="top")


def page_fill(ws, rows: int, cols: int, color: str = PAGE) -> None:
    f = fill(color)
    for r in range(1, rows + 1):
        for c in range(1, cols + 1):
            ws.cell(r, c).fill = f
