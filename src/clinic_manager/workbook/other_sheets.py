"""Home (start page), Book Next (prioritised booking queue) and KPI Guide sheets."""
from __future__ import annotations

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation

from .. import __version__
from ..docgen import target_basis
from ..schema import load_kpis, load_schema
from . import styles as S

BOOK_ROWS = 60


def build_home(wb, demo: bool) -> None:
    ws = wb.create_sheet("Home", 0)
    ws.sheet_properties.tabColor = S.NAVY
    ws.sheet_view.showGridLines = False
    widths = {"A": 3, "B": 26, "C": 70, "D": 3, "E": 36}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    S.page_fill(ws, 60, 6, S.WHITE)
    S.title_band(ws, "Clinic Efficiency Manager",
                 f"Waiting list, appointments, discharges and staffing tracker for outpatient clinics  ·  v{__version__}", 6)
    ws["A1"].alignment = S.align(indent=1)

    r = 4
    if not demo:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(r, 2, "The trackers contain one EXAMPLE row each to show the format. Delete those rows before entering real records.")
        c.font, c.fill = S.font(10, True, S.NAVY), S.fill("E3EEFB")
        c.alignment = S.align(indent=1)
        ws.row_dimensions[r].height = 22
        r += 2
    if demo:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(r, 2, "DEMO WORKBOOK: all data is fictional and machine-generated. Use Clinic_Efficiency_Manager.xlsx (the blank template) for real records.")
        c.font, c.fill = S.font(10, True, S.STATUS["watch"][1]), S.fill(S.STATUS["watch"][0])
        c.alignment = S.align(indent=1)
        ws.row_dimensions[r].height = 22
        r += 2

    def heading(text):
        nonlocal r
        c = ws.cell(r, 2, text.upper())
        c.font = S.font(10, True, S.TEAL)
        for cc in (2, 3):
            ws.cell(r, cc).border = S.Border(bottom=S.Side(style="medium", color=S.TEAL))
        r += 1

    heading("Quick start")
    steps = [
        ("1  Settings", "Enter your service name and organisation, pick the waiting rules and service type, check the targets, add your team, and set the first month of data."),
        ("2  Lists", "Edit the clinics / localities, categories and reasons to match your service."),
        ("3  Referrals", "Log every referral as it arrives (pseudonymised Patient Ref only)."),
        ("4  Appointments", "Log each appointment when booked (Outcome = Booked). Update the outcome afterwards: Attended, DNA or Cancelled."),
        ("5  Discharges", "Log discharges and removals from the waiting list."),
        ("6  Staffing", "Once a week, enter each team member's contracted hours and any leave, sickness, training and admin time."),
        ("7  Dashboard", "Pick the Report month and Clinic at the top. Every KPI and chart updates automatically."),
        ("8  Control Chart", "Pick a measure to see if it has really changed, or is only moving up and down as usual."),
        ("9  Book Next", "Use the prioritised list to fill clinic slots. Start at the top."),
        ("10  Action List", "Work down the patients who need something done: overdue reviews, no next step, late triage or letters, list checks."),
    ]
    for a, b in steps:
        a_ = ws.cell(r, 2, a)
        a_.font, a_.alignment = S.font(10, True), S.align(v="top")
        c = ws.cell(r, 3, b)
        c.font, c.alignment = S.font(10), S.align(wrap=True, v="top")
        ws.row_dimensions[r].height = 28
        r += 1
    r += 1

    heading("Sheets")
    sheets = [
        ("Dashboard", "KPI tiles with red / amber / green status, and 12-month trend charts."),
        ("Control Chart", "Has one measure really changed? Average, usual range and target over 24 months, with the answer in words."),
        ("Book Next", "Unbooked patients in booking order, with overdue and due-soon flags."),
        ("Action List", "Patients who need something done, most serious first. Reviews, next steps, triage, letters, updates and list checks."),
        ("Referrals", "Referral tracker. The waiting list and wait times are calculated here."),
        ("Appointments", "Appointment tracker: attendance, DNAs, cancellations, slot use."),
        ("Discharges", "Discharge tracker: reasons, outcomes, episode length."),
        ("Staffing", "Weekly staff availability tracker."),
        ("Settings", "Service details, KPI targets, priorities, wait bands and team."),
        ("Lists", "Drop-down options."),
        ("KPI Guide", "What each KPI means, how it is calculated and why it matters."),
        ("Calc", "Calculation engine (read-only). Useful for checking figures."),
        ("Chart Data", "Feeds the line charts. #N/A there means no data, so Excel draws no point."),
    ]
    for name, desc in sheets:
        c = ws.cell(r, 2, name)
        c.hyperlink = f"#{S.qs(name)}!A1"
        c.font = S.font(10, True, "1C5CAB", underline="single")
        ws.cell(r, 3, desc).font = S.font(10)
        r += 1
    r += 1

    heading("Colour key")
    for fillc, text in [(S.HEADER_INPUT, "Teal header: input column. Type here."),
                        (S.HEADER_CALC, "Slate header / grey cells: calculated. Don't type here."),
                        (S.INPUT_FILL, "Pale yellow: editable setting or control."),
                        (S.STATUS["good"][0], "✔ On target"), (S.STATUS["watch"][0], "● Watch: within the watch margin of target"),
                        (S.STATUS["bad"][0], "✖ Off target")]:
        ws.cell(r, 2).fill = S.fill(fillc)
        ws.cell(r, 2).border = S.BOX
        ws.cell(r, 3, text).font = S.font(10)
        r += 1
    r += 1

    heading("Information governance")
    ig = ("This is an analysis aid, not your booking system or official waiting-list record. Compare it with your main system regularly. "
          "Record a pseudonymised Patient Ref only. Never enter names, addresses, dates of birth or national health ID numbers. "
          "Keep the file on an organisation-approved secure network location with access limited to the team, following your organisation's "
          "information governance and records management policies (GDPR / data protection). "
          "Link Patient Refs to identifiable records only inside your clinical system.")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    c = ws.cell(r, 2, ig)
    c.font, c.alignment = S.font(10), S.align(wrap=True, v="top")
    ws.row_dimensions[r].height = 72
    r += 2

    heading("About")
    about = [("Version", __version__), ("Requires", "Microsoft Excel 2019, 2021, 2024 or Microsoft 365. No macros."),
             ("Licence", "MIT (open source). Improvements are welcome via the project repository."),
             ("Built by", "Generated from schema/clinic_schema.json by the clinic_manager Python builder.")]
    for a, b in about:
        ws.cell(r, 2, a).font = S.font(10, True)
        ws.cell(r, 3, b).font = S.font(10)
        r += 1

    # side panel: live headline numbers
    ws.cell(6, 5, "AT A GLANCE").font = S.font(10, True, S.TEAL)
    glance = [("Patients waiting (unbooked + booked)", '=COUNTIFS(ref_status,"Waiting")+COUNTIFS(ref_status,"Booked")'),
              ("Unbooked, past target date", '=COUNTIFS(ref_status,"Waiting",ref_target_date,"<"&TODAY())'),
              ("Referrals logged", '=COUNTIF(ref_id,"?*")'),
              ("Appointments logged", '=COUNTIF(appt_id,"?*")'),
              ("Past appointments still 'Booked'", '=COUNTIFS(appt_outcome,"Booked",appt_date,"<"&TODAY())')]
    gr = 7
    for label, f in glance:
        ws.cell(gr, 5, label).font = S.font(9, color=S.INK_2)
        v = ws.cell(gr + 1, 5, f)
        v.font, v.number_format = S.font(18, True), "#,##0"
        ws.cell(gr + 2, 5).border = S.Border(bottom=S.thin)
        gr += 3
    ws.protection.sheet = True


def build_book_next(wb) -> None:
    ws = wb.create_sheet("Book Next", 2)
    ws.sheet_properties.tabColor = S.TEAL
    ws.sheet_view.showGridLines = False
    widths = [2, 5, 13, 11, 10, 20, 24, 12, 12, 10, 12, 10, 26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[S.col(i)].width = w
    S.page_fill(ws, BOOK_ROWS + 20, 13, S.WHITE)
    S.title_band(ws, "Book Next: Prioritised Booking Queue",
                 '=IF(rule_ni=1,"Unbooked patients, ordered by priority, then the oldest clock date. A missing priority goes to the top.",'
                 '"Unbooked patients waiting for a first appointment, ordered by target date (urgent patients reach their target first).")', 13)

    ws["B4"] = "Clinic / locality"
    ws["B4"].font = S.font(10, True)
    ws.merge_cells("B4:C4")
    ws.merge_cells("D4:F4")
    c = ws["D4"]
    c.value = "All"
    c.font, c.fill, c.border, c.alignment = S.font(10, True, S.NAVY), S.fill(S.INPUT_FILL), S.BOX, S.align("center")
    c.protection = Protection(locked=False)
    dv = DataValidation(type="list", formula1="list_loc_filter", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("D4")
    S.add_name(wb, "book_loc", "'Book Next'!$D$4")
    ws["N4"] = '=IF(OR(book_loc="All",book_loc=""),"*",book_loc)'
    S.add_name(wb, "book_crit", "'Book Next'!$N$4")
    ws["N4"].font = S.font(8, color=S.MUTED)

    stats = [("Unbooked", '=COUNTIFS(ref_status,"Waiting",ref_location,book_crit)'),
             ("Past target", '=COUNTIFS(ref_status,"Waiting",ref_location,book_crit,ref_target_date,"<"&TODAY())'),
             ("Due ≤ 14 days", '=COUNTIFS(ref_status,"Waiting",ref_location,book_crit,ref_target_date,">="&TODAY(),ref_target_date,"<="&TODAY()+14)'),
             # a service with no red flag patients sees its next priority here
             ("Highest-priority unbooked", '=COUNTIFS(ref_status,"Waiting",ref_location,book_crit,ref_priority,'
              'INDEX(prio_name,IF(AND(INDEX(prio_name,1)="Red flag",COUNTIF(ref_priority,"Red flag")=0),2,1)))'),
             ("Booked, awaiting 1st appt", '=COUNTIFS(ref_status,"Booked",ref_location,book_crit)')]
    for i, (label, f) in enumerate(stats):
        c0 = 3 + i * 2
        ws.merge_cells(start_row=6, start_column=c0, end_row=6, end_column=c0 + 1)
        ws.merge_cells(start_row=7, start_column=c0, end_row=7, end_column=c0 + 1)
        lc = ws.cell(6, c0, label)
        lc.font, lc.alignment = S.font(8, True, S.INK_2), S.align("center")
        vc = ws.cell(7, c0, f)
        vc.font, vc.alignment, vc.number_format = S.font(18, True, S.STATUS["bad"][1] if i == 1 else S.INK), S.align("center"), "#,##0"
        for rr in (6, 7):
            for cc in (c0, c0 + 1):
                ws.cell(rr, cc).fill = S.fill(S.PAGE)
    ws.row_dimensions[7].height = 30

    hr = 9
    heads = ["#", "Referral ID", "Patient Ref", "Priority", "Category", "Clinic / Locality", "Referred", "Clock date", "Days waited", "Target date", "Days to target", "Action"]
    for j, h in enumerate(heads):
        c = ws.cell(hr, 2 + j, h)
        c.font, c.fill, c.alignment = S.font(9, True, S.WHITE), S.fill(S.NAVY), S.align("center", wrap=True)
    ws.row_dimensions[hr].height = 30
    ws.cell(hr, 14, "key").font = S.font(8, color=S.MUTED)
    ws.cell(hr, 15, "row").font = S.font(8, color=S.MUTED)
    for n in range(1, BOOK_ROWS + 1):
        r = hr + n
        ws.cell(r, 14, f'=IFERROR(SMALL(ref_book_key,{n}),"")')
        ws.cell(r, 15, f'=IF(N{r}="","",MATCH(N{r},ref_book_key,0))')
        ws.cell(r, 2, f'=IF($O{r}="","",{n})')
        for j, (name, fmt) in enumerate([("ref_id", None), ("ref_patient", None), ("ref_priority", None), ("ref_category", None),
                                         ("ref_location", None), ("ref_date", "dd/mm/yyyy"), ("ref_clock_date", "dd/mm/yyyy"),
                                         ("ref_days_waiting", "0"),
                                         ("ref_target_date", "dd/mm/yyyy")]):
            c = ws.cell(r, 3 + j, f'=IF($O{r}="","",INDEX({name},$O{r}))')
            if fmt:
                c.number_format = fmt
        ws.cell(r, 12, f'=IF($O{r}="","",K{r}-TODAY())').number_format = "0"
        ws.cell(r, 13, f'=IF($O{r}="","",IF(AND(rule_ni=1,INDEX(ref_prio_rank,$O{r})=0),"Set priority",'
                       f'IF(ISNUMBER(SEARCH("Decision needed",INDEX(ref_clock_check,$O{r}))),"Decision needed"&IF(L{r}<0," (overdue)",""),'
                       f'IF(L{r}<0,"Overdue: book now",IF(L{r}<=14,"Due within 2 weeks","")))))')
        for cc in range(2, 14):
            cell = ws.cell(r, cc)
            cell.font = S.font(10)
            cell.border = S.Border(bottom=S.thin)
            if cc not in (6, 7, 13):
                cell.alignment = S.align("center")
    for cc in (14, 15):
        ws.column_dimensions[S.col(cc)].hidden = True
    rng = f"B{hr + 1}:M{hr + BOOK_ROWS}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND($O{hr + 1}<>"",$L{hr + 1}<0)'], fill=S.fill(S.STATUS["bad"][0])))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND($O{hr + 1}<>"",$L{hr + 1}>=0,$L{hr + 1}<=14)'], fill=S.fill(S.STATUS["watch"][0])))
    note = ws.cell(hr + BOOK_ROWS + 2, 2, f"Shows the first {BOOK_ROWS} unbooked patients. When you book one, add the appointment "
                                          "(Outcome = Booked) on the Appointments sheet and they drop off this list. "
                                          "Days waited always counts from the original referral.")
    note.font = S.font(9, italic=True, color=S.INK_2)
    ws.freeze_panes = ws.cell(hr + 1, 1)
    ws.protection.sheet = True
    ws.protection.autoFilter = False


def build_kpi_guide(wb) -> None:
    ws = wb.create_sheet("KPI Guide")
    ws.sheet_properties.tabColor = S.NAVY
    ws.sheet_view.showGridLines = False
    widths = {"A": 2, "B": 28, "C": 20, "D": 60, "E": 12, "F": 11, "G": 26, "H": 50}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    S.title_band(ws, "KPI Guide", "Definitions for every dashboard measure. Targets are linked live to the Settings sheet.", 8)
    heads = ["KPI", "Group", "Definition", "Better when", "Target", "Default target basis", "Why it matters"]
    for j, h in enumerate(heads):
        c = ws.cell(4, 2 + j, h)
        c.font, c.fill, c.alignment = S.font(9, True, S.WHITE), S.fill(S.NAVY), S.align("center", wrap=True)
    for i, k in enumerate(load_kpis()):
        r = 5 + i
        vals = [k["name"], k["group"], k["definition"], f"=dir_{k['id']}", f'=IF(tgt_{k["id"]}="","n/a",tgt_{k["id"]})', target_basis(k), k["why"]]
        for j, v in enumerate(vals):
            c = ws.cell(r, 2 + j, v)
            c.font = S.font(10, j == 0)
            c.alignment = S.align("center" if j in (3, 4) else "left", v="top", wrap=True)
            c.border = S.Border(bottom=S.thin)
        ws.cell(r, 6).number_format = S.NUM_FORMATS[k["unit"]]
    r = 6 + len(load_kpis())
    ws.cell(r, 2, "Notes").font = S.font(10, True, S.TEAL)
    notes = [
        "Waiting list definition: referred on or before the as-at date and wait clock not yet stopped. The clock stops at the first attended appointment (Therapy: when treatment starts), or at discharge / removal if that never happened.",
        "Waiting rules (Settings). Northern Ireland: the clock moves to the day a patient tells you they cancel a first visit, or the day of a missed first visit. A service cancellation never moves it. Referral date only: the clock never moves.",
        "Tiles marked 'clock' count from the current waiting clock. The 12-month waiting charts always count from the original referral date.",
        "Northern Ireland rules: a patient cancellation told on the day counts as a missed appointment, as in the official statistics.",
        "Booked patients who have not yet attended are still counted on the waiting list.",
        "As-at date = the last day of the report month, or today if the month is not over yet.",
        "The Clinic filter applies to referral, appointment and discharge measures. Workforce measures are always team-wide.",
        "No data = nothing to measure that month (for example, nobody was seen). It is not zero and it is not scored.",
        "Tiles marked Today always show today's figure, whatever the report month. Their dates are overwritten as you work, so past months cannot be rebuilt.",
        "Working days leave out weekends and the bank holidays listed in Settings. Triage and patient-told tiles cover referrals received in the report month and on or after 'Check referral timers from'.",
        "Late cancellations need a Date Cancelled. Without one the row shows Unknown and is not counted as late.",
        "Default targets are configurable starting points unless the target basis names a source. Confirm the targets that apply to your service with your organisation.",
    ]
    for i, n in enumerate(notes):
        ws.merge_cells(start_row=r + 1 + i, start_column=2, end_row=r + 1 + i, end_column=8)
        c = ws.cell(r + 1 + i, 2, "•  " + n)
        c.font, c.alignment = S.font(10), S.align(wrap=True, v="top")
        ws.row_dimensions[r + 1 + i].height = 28
    ws.freeze_panes = "A5"
    ws.protection.sheet = True
