"""Cancellation tracker extra: pick an open slot, see which reserve patients could take it."""
from __future__ import annotations

from openpyxl.worksheet.datavalidation import DataValidation

from ..workbook import styles as S
from . import theme as T
from .engine import INPUT_HEAD, CALC_HEAD, light_band


def build_match(wb, spec: dict) -> None:
    ws = wb.create_sheet("Match Finder")
    light_band(ws, "Match Finder: who can take this slot?", "Pick a slot ID. The reserve patients who fit are listed below, in the order they were added.", 8)
    for c, w in zip("ABCDEFGH", (3, 22, 26, 16, 16, 16, 14, 30)):
        ws.column_dimensions[c].width = w
    ws["B4"], ws["B5"], ws["B6"], ws["B7"], ws["B8"] = "Slot ID", "Appt date", "Clinic", "Slot type", "Clinician / time"
    for r in range(4, 9):
        ws[f"B{r}"].font = T.font(10, True)
    c = ws["C4"]
    c.fill, c.border, c.font = S.fill(S.INPUT_FILL), S.BOX, T.font(11, True)
    dv = DataValidation(type="list", formula1="cx_id", allow_blank=True)
    dv.prompt, dv.showInputMessage = "Pick a slot ID from the Cancellations sheet.", True
    dv.add("C4")
    ws.add_data_validation(dv)
    look = lambda col: f'=IF($C$4="","",IFERROR(INDEX(cx_{col},MATCH($C$4,cx_id,0)),"Slot ID not found"))'
    ws["C5"], ws["C6"], ws["C7"] = look("date"), look("location"), look("type")
    ws["C5"].number_format = "dd/mm/yyyy"
    ws["C8"] = '=IF($C$4="","",IFERROR(INDEX(cx_clinician,MATCH($C$4,cx_id,0))&" "&INDEX(cx_time,MATCH($C$4,cx_id,0)),""))'
    S.add_name(wb, "sel_location", "'Match Finder'!$C$6")
    S.add_name(wb, "sel_type", "'Match Finder'!$C$7")
    heads = ["#", "Reserve Ref", "Availability", "Short notice OK?", "Times offered", "Days on reserve", "Notes"]
    for j, h in enumerate(heads):
        cell = ws.cell(10, 1 + j if j else 1, h)
    for j, h in enumerate(heads):
        cell = ws.cell(10, 1 + j, h)
        cell.font, cell.fill, cell.alignment = T.font(9, True, S.WHITE), S.fill(CALC_HEAD), S.align("center", wrap=True)
    ws["A10"].value = "#"
    pick = lambda col, k: f'=IFERROR(INDEX(rs_{col},MATCH({k},rs_match_no,0)),"")'
    for k in range(1, 11):
        r = 10 + k
        ws.cell(r, 1, k).font = T.font(9, color=S.MUTED)
        for j, col in enumerate(["id", "avail", "short_notice", "offers", "days_on", "notes"], start=2):
            cell = ws.cell(r, j, pick(col, k))
            cell.font = T.font(10, j == 2)
    ws["B22"] = "After you phone someone: set their Status to Offered or Booked on the Reserve List, and the slot's Fill Status to Filled."
    ws["B22"].font = T.font(9, italic=True, color=S.INK_2)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = INPUT_HEAD
