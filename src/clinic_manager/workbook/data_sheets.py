"""Tracker sheets generated from schema/clinic_schema.json.

Every table gets:
  * a styled Excel Table (filter/sort) pre-sized to the schema 'capacity'
  * input columns with drop-downs / validation
  * calculated columns pre-filled for every row (grey - do not type in them)
  * a defined name per column: <prefix>_<key>, e.g. ref_date, appt_outcome
"""
from __future__ import annotations

import re
from datetime import date, datetime

from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from . import styles as S

HEADER_ROW = 4
FIRST_ROW = HEADER_ROW + 1

STATUS_COLOURS = {
    "Referrals": ("status", {"Waiting": S.STATUS["watch"], "Booked": ("E3EEFB", "1C5CAB"),
                             "Under Treatment": S.STATUS["good"], "Discharged": S.STATUS["info"]}),
    "Appointments": ("outcome", {"Attended": S.STATUS["good"], "DNA": S.STATUS["bad"],
                                 "Cancelled by Patient": S.STATUS["watch"], "Cancelled by Service": S.STATUS["watch"],
                                 "Booked": ("E3EEFB", "1C5CAB")}),
}


class TooManyRows(ValueError):
    """More records than the table has room for: rows past the end would have no formulas and count nowhere."""


def check_room(tdef: dict, rows: list[dict]) -> None:
    if len(rows) > tdef["capacity"]:
        raise TooManyRows(f"{tdef['name']} has {len(rows):,} records but room for only {tdef['capacity']:,}. Nothing was written. "
                          f"Raise 'capacity' for {tdef['name']} in schema/clinic_schema.json, then try again.")


def last_row(tdef: dict) -> int:
    return HEADER_ROW + tdef["capacity"]


def column_map(tdef: dict) -> dict[str, int]:
    return {c["key"]: i for i, c in enumerate(tdef["columns"], start=1)}


def render_formula(template: str, cmap: dict[str, int], row: int) -> str:
    def sub(m):
        key = m.group(1)
        return f"{S.col(cmap[key])}{row}"
    return S.xl(re.sub(r"\{(\w+)\}", sub, template))


def register_names(wb, tdef: dict) -> None:
    """Defined names for each column (<prefix>_<key>) - usable before the sheet is filled."""
    ref_sheet = S.qs(tdef["name"])
    for i, c in enumerate(tdef["columns"], start=1):
        L = S.col(i)
        S.add_name(wb, f"{tdef['prefix']}_{c['key']}", f"{ref_sheet}!${L}${FIRST_ROW}:${L}${last_row(tdef)}")


def _fmt(c: dict) -> str | None:
    if "format" in c:
        return c["format"]
    return {"date": "dd/mm/yyyy", "int": "0", "number": "0.0", "pct": "0%"}.get(c["type"])


def build_data_sheet(wb, tdef: dict, rows: list[dict]) -> None:
    ws = wb.create_sheet(tdef["name"])
    cols = tdef["columns"]
    cmap = column_map(tdef)
    n_cols = len(cols)
    end = last_row(tdef)

    S.title_band(ws, f"{tdef['name']} Tracker", tdef["description"], n_cols)
    ws.cell(3, 1, "Type in the white (teal-headed) columns. Grey columns are calculated automatically, so don't type in them. "
                  "Start a new record in the next empty row. Use drop-downs where offered.").font = S.font(9, italic=True, color=S.INK_2)
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[HEADER_ROW].height = 32

    for i, c in enumerate(cols, start=1):
        L = S.col(i)
        h = ws.cell(HEADER_ROW, i, c["header"])
        h.font = S.font(9, True, S.WHITE)
        h.fill = S.fill(S.HEADER_CALC if c.get("calc") else S.HEADER_INPUT)
        h.alignment = S.align("center", wrap=True)
        ws.column_dimensions[L].width = c.get("width", 12)
        if c.get("hidden"):
            ws.column_dimensions[L].hidden = True
        if not c.get("calc"):
            # column-level style so empty rows are pre-formatted
            cd = ws.column_dimensions[L]
            cd.font = S.font(10)
            if _fmt(c):
                cd.number_format = _fmt(c)

    # ---- input data ----
    for r_i, rec in enumerate(rows):
        r = FIRST_ROW + r_i
        for i, c in enumerate(cols, start=1):
            if c.get("calc"):
                continue
            v = rec.get(c["key"], "")
            if v in ("", None):
                continue
            cell = S.put_value(ws.cell(r, i), v)
            cell.font = S.font(10)
            if isinstance(v, (date, datetime)) or _fmt(c):
                cell.number_format = _fmt(c) or "dd/mm/yyyy"

    # ---- calculated columns for every row up to capacity ----
    calc_fill = S.fill(S.CALC_FILL)
    calc_font = S.font(10, color=S.INK_2)
    for i, c in enumerate(cols, start=1):
        if not c.get("calc"):
            continue
        fmt = _fmt(c)
        for r in range(FIRST_ROW, end + 1):
            cell = ws.cell(r, i, render_formula(c["formula"], cmap, r))
            cell.fill = calc_fill
            cell.font = calc_font
            if fmt:
                cell.number_format = fmt

    # ---- validation ----
    first = FIRST_ROW
    for i, c in enumerate(cols, start=1):
        if c.get("calc"):
            continue
        L = S.col(i)
        rng = f"{L}{first}:{L}{end}"
        dv = None
        if c["type"] == "list":
            dv = DataValidation(type="list", formula1=f"list_{c['list']}", allow_blank=True)
            dv.error = "Please pick a value from the list (edit lists on the Settings sheet)."
        elif c["type"] == "date":
            dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73415", allow_blank=True)
            dv.error = "Enter a valid date, e.g. 14/03/2026."
        elif c["type"] in ("int", "number"):
            dv = DataValidation(type="whole" if c["type"] == "int" else "decimal", operator="between",
                                formula1="0", formula2="100000", allow_blank=True)
            dv.error = "Enter a number of zero or more."
        elif c.get("validate_ref"):
            dv = DataValidation(type="custom", formula1=f"COUNTIF({c['validate_ref']},{L}{first})>0", allow_blank=True)
            dv.error = "This Referral ID is not on the Referrals sheet. Add the referral first."
        elif tdef["name"] == "Referrals" and c["key"] == "id":
            dv = DataValidation(type="custom", formula1=f"COUNTIF(ref_id,{L}{first})=1", allow_blank=True)
            dv.error = "This Referral ID already exists. IDs must be unique."
        if dv is None:
            continue
        dv.errorTitle = c["header"]
        dv.showErrorMessage = True
        if c.get("help"):
            dv.prompt, dv.promptTitle, dv.showInputMessage = c["help"][:250], c["header"][:32], True
        dv.add(rng)
        ws.add_data_validation(dv)
    # help text as input prompts for calc columns is not possible - use header comments instead
    from openpyxl.comments import Comment
    for i, c in enumerate(cols, start=1):
        if c.get("help"):
            cm = Comment(c["help"], "Clinic Manager")
            cm.width, cm.height = 260, 90
            ws.cell(HEADER_ROW, i).comment = cm

    # ---- table ----
    tab = Table(displayName=tdef["table_name"], ref=f"A{HEADER_ROW}:{S.col(n_cols)}{end}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(tab)
    ws.freeze_panes = ws.cell(FIRST_ROW, 2)
    ws.sheet_view.zoomScale = 90

    # ---- conditional formats ----
    if tdef["name"] in STATUS_COLOURS:
        key, colours = STATUS_COLOURS[tdef["name"]]
        L = S.col(cmap[key])
        for val, (bg, fg) in colours.items():
            ws.conditional_formatting.add(f"{L}{first}:{L}{end}", CellIsRule(
                operator="equal", formula=[f'"{val}"'], fill=S.fill(bg), font=S.font(10, True, fg)))
    if tdef["name"] == "Referrals":
        L = S.col(cmap["breach"])
        ws.conditional_formatting.add(f"{L}{first}:{L}{end}", CellIsRule(
            operator="equal", formula=['"Yes"'], font=S.font(10, True, S.STATUS["bad"][1])))
        L = S.col(cmap["wait_end"])
        ws.conditional_formatting.add(f"{L}{first}:{L}{end}", FormulaRule(
            formula=[f'AND(ISNUMBER({L}{first}),{L}{first}>=400000)'], font=S.font(10, True, S.STATUS["watch"][1])))
    ws.sheet_properties.tabColor = S.TEAL
