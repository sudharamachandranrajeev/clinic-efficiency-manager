"""Action List sheet: one line per patient who needs something done, most serious first.

The problems are worked out on the Referrals sheet (column act_codes: one letter per problem, A = most serious).
This sheet only filters, counts and lists them. PROBLEMS is in the same order as those letters.
"""
from __future__ import annotations

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation

from ..schema import load_schema
from . import styles as S
from .settings_sheet import HOL_ROWS

ACTION_ROWS = 100
SHEET = "Action List"
COUNT_ROW = 7                      # first line of the counts block (five on the left, the rest on the right)
HDR = 14
# what is wrong, what to do
PROBLEMS = [
    ("Red flag not triaged", "Triage now"),
    ("Review overdue", "Overdue review"),
    ("Seen, no next step", "Decide the next step"),
    ("Visit date passed, still 'Booked'", "Record the outcome"),
    ("Not accepted or not needed, still open", "Close the referral"),
    ("Triage, registration or letter late", "Triage now"),
    ("Review due soon, not booked", "Book the review"),
    ("Removed after list check, letters missing", "Send the letters"),
    ("Long wait, no recent update", "Send an update"),
    ("List check due", "Check the record"),
    ("Wrong or missing date, or an error", "Correct the record"),
]
LAST_P = COUNT_ROW + len(PROBLEMS) - 1       # last problem name in the hidden column P
LIMITS = ("reg_days", "triage_days", "redflag_days", "told_days", "soon_weeks", "update_months", "check_weeks")
DATES = 'COUNTIFS({0},">=36526",{0},"<=73050")'     # real dates, 2000 to 2099: the same range as the entry rule in Settings
HOL_OK_ROWS = HOL_ROWS + 60          # room for lines inserted in the bank holiday table
LIM_ROW = 22                       # hidden column P: the limits that are really used
LAST_COL = 14


def build_action_list(wb) -> None:
    ws = wb.create_sheet(SHEET)
    ws.sheet_properties.tabColor = S.TEAL
    ws.sheet_view.showGridLines = False
    for i, w in enumerate([2, 5, 21, 13, 11, 10, 22, 15, 12, 10, 9, 12, 14, 30], start=1):
        ws.column_dimensions[S.col(i)].width = w
    S.page_fill(ws, HDR + ACTION_ROWS + 4, LAST_COL, S.WHITE)
    S.title_band(ws, "Action List: Patients Who Need Something Done",
                 '=IF(rule_act=0,"SWITCHED OFF. To turn it on: Settings > Action List checks > On.",'
                 'IF(act_bad>0,"CHECK SETTINGS: a limit, start date or bank holiday cannot be used. Until it is fixed, the standard limit is used, or that date is left out.",'
                 '"One line per patient, showing their most serious problem as of today. Work from the top."))', LAST_COL)

    # ---- filters ----
    for label, first, box, end in (("Clinic / locality", "B4", "D4", "F4"), ("Problem", "H4", "I4", "L4")):
        ws[first] = label
        ws[first].font = S.font(10, True)
        ws.merge_cells(f"{box}:{end}")
        c = ws[box]
        c.value = "All"
        c.font, c.fill, c.border, c.alignment = S.font(10, True, S.NAVY), S.fill(S.INPUT_FILL), S.BOX, S.align("center")
        c.protection = Protection(locked=False)
    ws.merge_cells("B4:C4")
    ws["H4"].alignment = S.align("right")
    # hidden helpers: P = filter values and problem names, Q = key, R = row on the Referrals sheet
    ws["P4"], ws["Q4"] = '=IF(OR(act_loc="All",act_loc=""),"*",act_loc)', f'=IF(OR(I4="All",I4=""),"*",IFERROR(CHAR(64+MATCH(I4,P{COUNT_ROW}:P{LAST_P},0)),"*"))'
    ws[f"P{COUNT_ROW - 1}"] = "All"
    for i, (name, _) in enumerate(PROBLEMS):
        ws[f"P{COUNT_ROW + i}"] = name
    # A blank limit switches that check off. Anything else that is not a number would break the list, so the standard limit is used
    settings = {s["key"]: s for s in load_schema()["settings"]}
    for i, key in enumerate(LIMITS):
        ws[f"P{LIM_ROW + i}"] = f'=IF(COUNTIFS(set_{key},">=0",set_{key},"<=366")=1,set_{key},IF(COUNTA(set_{key})=0,"",{settings[key]["value"]}))'
        S.add_name(wb, f"lim_{key}", f"'{SHEET}'!$P${LIM_ROW + i}")
    ws[f"P{LIM_ROW + len(LIMITS)}"] = f'=IF({DATES.format("set_timers_from")}=1,set_timers_from,0)'
    S.add_name(wb, "lim_timers_from", f"'{SHEET}'!$P${LIM_ROW + len(LIMITS)}")
    wrong = "+".join(f'COUNTA(set_{k})-COUNTIFS(set_{k},">=0",set_{k},"<=366")' for k in LIMITS)
    ws[f"P{LIM_ROW + len(LIMITS) + 1}"] = "=" + wrong + "".join(f"+COUNTA({n})-{DATES.format(n)}" for n in ("set_timers_from", "bank_holidays")) + f"+IF(ROWS(bank_holidays)>{HOL_OK_ROWS},1,0)"
    S.add_name(wb, "act_bad", f"'{SHEET}'!$P${LIM_ROW + len(LIMITS) + 1}")
    # Excel's WORKDAY ignores every holiday if one of them is not a date, so a wrong or empty line becomes Saturday 1 January 2000.
    # Read by position, not by cell, so lines can be inserted or deleted in the Settings table
    first = LIM_ROW + len(LIMITS) + 2
    for i in range(HOL_OK_ROWS):
        c = f"INDEX(bank_holidays,{i + 1})"
        ws[f"P{first + i}"] = f"=IFERROR(IF({DATES.format(c)}=1,{c},36526),36526)"
    S.add_name(wb, "hol_ok", f"'{SHEET}'!$P${first}:$P${first + HOL_OK_ROWS - 1}")
    S.add_name(wb, "act_loc", f"'{SHEET}'!$D$4")
    S.add_name(wb, "act_crit", f"'{SHEET}'!$P$4")
    S.add_name(wb, "act_sel", f"'{SHEET}'!$Q$4")
    for formula, cell in (("list_loc_filter", "D4"), (f"$P${COUNT_ROW - 1}:$P${LAST_P}", "I4")):
        dv = DataValidation(type="list", formula1=formula, allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(cell)

    # ---- counts ----
    ws.cell(COUNT_ROW - 1, 2, "PATIENTS WITH EACH PROBLEM (a patient can have more than one)").font = S.font(9, True, S.TEAL)
    for i, (name, _) in enumerate(PROBLEMS):
        r, c0 = (COUNT_ROW + i, 2) if i < 5 else (COUNT_ROW + i - 5, 8)
        ws.cell(r, c0, i + 1).alignment = S.align("center" if c0 == 2 else "right")
        ws.cell(r, c0 + 1, name)
        v = ws.cell(r, c0 + 5, f'=IF(rule_act=0,"",IF(act_crit="*",COUNTIF(ref_act_codes,"*{chr(65 + i)}*"),COUNTIFS(ref_act_codes,"*{chr(65 + i)}*",ref_location,act_crit)))')
        v.number_format, v.alignment = "#,##0", S.align("center")
        for cc in range(c0, c0 + 6):
            ws.cell(r, cc).font = S.font(10, cc == c0 + 5)
            ws.cell(r, cc).border = S.Border(bottom=S.thin)
            ws.cell(r, cc).fill = S.fill(S.PAGE)
    n = "COUNT(ref_act_key)"
    wrong_n = f"$M${COUNT_ROW + len(PROBLEMS) - 6}"          # the count beside the last problem
    no_clinic = ('IF(act_crit="*","",IF(COUNTIFS(ref_act_codes,"?*",ref_location,"")=0,""," No clinic typed: "'
                 '&COUNTIFS(ref_act_codes,"?*",ref_location,"")&" (pick All to see them)."))')
    ws.cell(HDR - 1, 2, f'=IF(rule_act=0,"",IF({n}=0,"Nothing to do with these filters."&{no_clinic},"Showing "&MIN({ACTION_ROWS},{n})&" of "&{n}&" patients."'
                        f'&IF({n}>{ACTION_ROWS}," "&({n}-{ACTION_ROWS})&" more: deal with these first, or use the filters above.","")'
                        f'&{no_clinic}'
                        f'&IF({wrong_n}>0," Records to correct (problem {len(PROBLEMS)}): "&{wrong_n}&".","")))').font = S.font(10, True, S.NAVY)

    # ---- list ----
    heads = ["#", "What to do", "Referral ID", "Patient Ref", "Priority", "Clinic / Locality", "Status", "Due / since", "Days late or since",
             "Review risk", "Next booking", "Other problems", "Problem"]
    for j, h in enumerate(heads):
        c = ws.cell(HDR, 2 + j, h)
        c.font, c.fill, c.alignment = S.font(9, True, S.WHITE), S.fill(S.NAVY), S.align("center", wrap=True)
    ws.row_dimensions[HDR].height = 30
    todo = ",".join(f'"{t}"' for _, t in PROBLEMS)
    for k in range(1, ACTION_ROWS + 1):
        r = HDR + k
        ix = lambda name: f"INDEX({name},$R{r})"
        code = f"(CODE({ix('ref_act_show')})-64)"
        ws[f"Q{r}"] = f'=IFERROR(SMALL(ref_act_key,{k}),"")'
        ws[f"R{r}"] = f'=IF(Q{r}="","",MATCH(Q{r},ref_act_key,0))'
        late = (f'IF({ix("ref_tri_used")}<>"","Tell the patient",IF({ix("ref_act_since")}={ix("ref_tri_by")},"Triage now","Register the referral"))')
        cells = [f"{k}", f'IF({code}=6,{late},CHOOSE({code},{todo}))', ix("ref_id"), ix("ref_patient"), ix("ref_priority"), ix("ref_location"),
                 ix("ref_status"), f'IF({ix("ref_act_since")}>0,{ix("ref_act_since")},"")',
                 f'IF(OR(I{r}="",I{r}>TODAY()),"",TODAY()-I{r})', ix("ref_risk_now"),
                 f'IF(IF({ix("ref_status")}="Discharged",COUNTIFS(appt_ref,$D{r},appt_outcome,"Booked",appt_date,">="&TODAY())=0,N({ix("ref_last_book")})<TODAY()),"",MINIFS(appt_date,appt_ref,$D{r},appt_outcome,"Booked",appt_date,">="&TODAY()))', f'LEN({ix("ref_act_codes")})-1', f"INDEX($P${COUNT_ROW}:$P${LAST_P},{code})"]
        for j, f in enumerate(cells):
            if j in (3, 4, 5):                                     # blank stays blank, not 0
                f += '&""'
            c = ws.cell(r, 2 + j, S.xl(f'=IF($R{r}="","",IFERROR({f},"Error"))'))
            c.font = S.font(10, j == 1)
            c.border = S.Border(bottom=S.thin)
            if j not in (1, 5, 12):
                c.alignment = S.align("center")
            if j in (7, 10):
                c.number_format = "dd/mm/yyyy"
            elif j in (8, 11):
                c.number_format = "0"
    for cc in "PQR":
        ws.column_dimensions[cc].hidden = True
        for r in range(4, HDR + ACTION_ROWS + 1):
            ws[f"{cc}{r}"].font = S.font(8, color=S.MUTED)
    rng = f"B{HDR + 1}:{S.col(LAST_COL)}{HDR + ACTION_ROWS}"
    q = f"N($Q{HDR + 1})"
    for test, key in ((f"{q}<3000000", "bad"), (f"OR({q}<7000000,{q}>=11000000)", "watch")):     # problems 1 to 2 red, 3 to 6 and 11 amber
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND($R{HDR + 1}<>"",{test})'], fill=S.fill(S.STATUS[key][0]), stopIfTrue=True))
    note = ws.cell(HDR + ACTION_ROWS + 2, 2, "A patient leaves this list when the missing date or outcome is typed on Referrals, Appointments or Discharges. "
                                             "Limits are in Settings. The workbook never sets a risk, closes a referral or sends a letter.")
    note.font = S.font(9, italic=True, color=S.INK_2)
    ws.freeze_panes = ws.cell(HDR + 1, 1)
    ws.protection.sheet = True
