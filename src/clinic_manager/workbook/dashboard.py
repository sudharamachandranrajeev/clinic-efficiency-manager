"""Dashboard sheet: controls, KPI tiles with RAG status, and native Excel charts."""
from __future__ import annotations

import re
from datetime import date

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DFont, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break

from ..schema import load_kpis
from . import metrics as M
from . import styles as S
from .settings_sheet import PRIO_FIRST, PRIO_ROWS

TILE_W, GAP_W = 9.5, 2
TILES_PER_ROW = 6
LAST_COL = 2 + TILES_PER_ROW * 4 - 2  # X
CHART_W, CHART_H = 17.9, 7.9
CHART_ROWS = 17


def tile_col(k: int) -> int:
    return 2 + 4 * k


def _box(ws, r1, c1, r2, c2, top_color=S.BORDER):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            cell.fill = S.fill(S.WHITE)
            cell.border = S.Border(
                left=S.thin if c == c1 else None, right=S.thin if c == c2 else None,
                top=S.Side(style="medium", color=top_color) if r == r1 else None,
                bottom=S.thin if r == r2 else None)


# ---------------------------------------------------------------- charts
def _cp(size=800, bold=False, color=S.INK_2):
    return CharacterProperties(sz=size, b=bold, solidFill=color, latin=DFont(typeface=S.FONT))


def _rich(size=800, color=S.INK_2):
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=_cp(size, color=color)), endParaRPr=_cp(size, color=color))])


def _title(text: str) -> Title:
    cp = _cp(1050, True, S.INK)
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=text)])
    return Title(tx=Text(rich=RichText(p=[para])), overlay=False)


def _style_chart(ch, title: str, y_fmt: str | None = None, legend=True):
    ch.title = _title(title)
    ch.width, ch.height = CHART_W, CHART_H
    ch.style = 2
    for ax in (ch.x_axis, ch.y_axis):
        ax.delete = False
        ax.txPr = _rich()
        ax.spPr = GraphicalProperties(ln=LineProperties(solidFill=S.AXIS))
    ch.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=S.GRID)))
    ch.x_axis.majorGridlines = None
    ch.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
    if y_fmt:
        ch.y_axis.number_format = y_fmt
    ch.y_axis.majorTickMark = "none"
    ch.x_axis.majorTickMark = "none"
    if legend:
        ch.legend.position = "b"
        ch.legend.txPr = _rich(800, S.INK_2)
    else:
        ch.legend = None
    try:
        ch.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill=S.BORDER))
    except AttributeError:  # older openpyxl
        pass


def _line(data, title, keys_colors, y_fmt=None, dashed=()):
    ch = LineChart()
    for key, color in keys_colors:
        ch.add_data(Reference(data, min_col=M.metric_col(key), min_row=M.HDR, max_row=M.LAST), titles_from_data=True)
        s = ch.series[-1]
        s.smooth = False
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 25400
        if key in dashed:
            s.graphicalProperties.line.dashStyle = "dash"
            s.graphicalProperties.line.width = 15875
            s.marker.symbol = "none"
        else:
            s.marker.symbol = "circle"
            s.marker.size = 5
            s.marker.graphicalProperties = GraphicalProperties(solidFill=color, ln=LineProperties(solidFill=S.WHITE))
    ch.set_categories(Reference(data, min_col=4, min_row=M.FIRST, max_row=M.LAST))
    _style_chart(ch, title, y_fmt, legend=len(keys_colors) > 1)
    return ch


def _bars(calc, title, keys_colors, stacked=False, y_fmt=None):
    ch = BarChart()
    ch.type = "col"
    for key, color in keys_colors:
        ch.add_data(Reference(calc, min_col=M.metric_col(key), min_row=M.HDR, max_row=M.LAST), titles_from_data=True)
        s = ch.series[-1]
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.solidFill = S.WHITE
    ch.set_categories(Reference(calc, min_col=4, min_row=M.FIRST, max_row=M.LAST))
    if stacked:
        ch.grouping, ch.overlap = "stacked", 100
    ch.gapWidth = 55
    _style_chart(ch, title, y_fmt, legend=len(keys_colors) > 1)
    return ch


def _snapshot_bar(calc, title, block, color, horizontal=True):
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    c = block["col"]
    ch.add_data(Reference(calc, min_col=c + 1, min_row=block["first"], max_row=block["last"]), titles_from_data=False)
    ch.set_categories(Reference(calc, min_col=c, min_row=block["first"], max_row=block["last"]))
    s = ch.series[0]
    s.graphicalProperties.solidFill = color
    s.graphicalProperties.line.solidFill = S.WHITE
    ch.gapWidth = 45
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    ch.dataLabels.showSerName = ch.dataLabels.showCatName = ch.dataLabels.showLegendKey = ch.dataLabels.showPercent = False
    ch.dataLabels.position = "outEnd"
    ch.dataLabels.txPr = _rich(800, S.INK_2)
    _style_chart(ch, title, legend=False)
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"  # first list item at the top
    return ch


# ---------------------------------------------------------------- sheet
def build_dashboard(wb, calc, pos: dict, report_month: date | None) -> None:
    ws = wb.create_sheet("Dashboard", 1)
    ws.sheet_properties.tabColor = S.NAVY
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.column_dimensions["A"].width = GAP_W
    for k in range(TILES_PER_ROW):
        c = tile_col(k)
        for j in range(3):
            ws.column_dimensions[S.col(c + j)].width = TILE_W
        ws.column_dimensions[S.col(c + 3)].width = GAP_W
    S.page_fill(ws, 200, LAST_COL + 1)

    # ---- header band ----
    for r in (2, 3):
        for c in range(2, LAST_COL + 1):
            ws.cell(r, c).fill = S.fill(S.NAVY)
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 22
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=15)
    t = ws.cell(2, 2, "Clinic Efficiency Dashboard")
    t.font, t.alignment = S.font(17, True, S.WHITE), S.align(indent=1)
    ws.merge_cells(start_row=3, start_column=2, end_row=3, end_column=15)
    st = ws.cell(3, 2, '=set_service_name&"  ·  "&set_organisation')
    st.font, st.alignment = S.font(10, color="D6E0EA"), S.align(indent=1, v="top")

    for r, label in ((2, "Report month"), (3, "Clinic / locality")):
        ws.merge_cells(start_row=r, start_column=18, end_row=r, end_column=20)
        lc = ws.cell(r, 18, label)
        lc.font, lc.alignment = S.font(9, True, "D6E0EA"), S.align("right", indent=1)
        ws.merge_cells(start_row=r, start_column=21, end_row=r, end_column=LAST_COL)
    mc = ws.cell(2, 21, report_month if report_month else "=DATE(YEAR(TODAY()),MONTH(TODAY())-1,1)")
    mc.number_format = "mmmm yyyy"
    lcell = ws.cell(3, 21, "All")
    thick_white = S.Side(style="thin", color=S.WHITE)
    for c in (mc, lcell):
        c.font = S.font(11, True, S.NAVY)
        c.alignment = S.align("center")
        c.protection = Protection(locked=False)
    for r in (2, 3):
        for cc in range(21, LAST_COL + 1):
            ws.cell(r, cc).fill = S.fill("FFFBEA")
            ws.cell(r, cc).border = S.Border(top=thick_white, bottom=thick_white)
    S.add_name(wb, "sel_month", f"Dashboard!$U$2")
    S.add_name(wb, "sel_loc", f"Dashboard!$U$3")
    dv = DataValidation(type="list", formula1="list_months", allow_blank=False)
    dv.prompt, dv.promptTitle, dv.showInputMessage = "Pick the month to report on.", "Report month", True
    ws.add_data_validation(dv)
    dv.add("U2")
    dv2 = DataValidation(type="list", formula1="list_loc_filter", allow_blank=False)
    dv2.prompt, dv2.promptTitle, dv2.showInputMessage = "Filter waiting-list, appointment and discharge figures to one clinic, or All.", "Clinic filter", True
    ws.add_data_validation(dv2)
    dv2.add("U3")

    # ---- context & insight lines ----
    ws.merge_cells(start_row=4, start_column=2, end_row=4, end_column=LAST_COL)
    ctx = ws.cell(4, 2, '="Figures for "&TEXT(sel_month,"mmmm yyyy")&"   ·   "&IF(sel_crit="*","All clinics",sel_loc)'
                        '&"   ·   Waiting list as at "&TEXT(calc_asat,"dd mmm yyyy")&"   ·   Workforce figures are team-wide   ·   Waiting rules: "&set_wait_rules')
    ctx.font, ctx.alignment = S.font(9, color=S.INK_2), S.align(indent=1)
    ws.row_dimensions[4].height = 20
    ws.merge_cells(start_row=5, start_column=2, end_row=5, end_column=LAST_COL)
    r = M.LAST
    wl, net, pw, dr, dna = (M.metric_ref(k) for k in ("wl_total", "net_change", "pct_within_clock", "demand_ratio", "dna_rate"))
    lost, cl = M.metric_ref("slots_lost"), M.metric_ref("clearance_wks")
    ins = ws.cell(5, 2, f'="Key points:  waiting list "&IF({net}>0,"rose by "&{net},IF({net}<0,"fell by "&ABS({net}),"was unchanged"))'
                        f'&" to "&TEXT({wl},"#,##0")&"  ·  "&IF(ISNUMBER({pw}),TEXT({pw},"0%")&" within target","% within target: no data")'
                        f'&"  ·  demand : activity"&IF(ISNUMBER({dr})," "&TEXT({dr},"0.00")&IF({dr}>1," (list growing)",IF({dr}<1," (list shrinking)"," (list steady)")),": no data")&"  ·  "&{lost}&" slots lost to DNA / late cancellation"'
                        f'&"  ·  "&IF(ISNUMBER({cl}),TEXT({cl},"0")&" weeks to clear the list at current pace","clearance time: no data")')
    ins.font = S.font(10, True, S.TEAL)
    ins.alignment = S.align(indent=1)
    ins.fill = S.fill("E6F1F3")
    ws.row_dimensions[5].height = 24

    # ---- KPI tiles ----
    kpis = load_kpis()
    groups: list[str] = []
    for k in kpis:
        if k["group"] not in groups:
            groups.append(k["group"])
    row = 7
    for g in groups:
        ws.cell(row, 2, g.upper()).font = S.font(9, True, S.TEAL)
        ws.row_dimensions[row].height = 20
        items = [k for k in kpis if k["group"] == g]
        for i, k in enumerate(items[:TILES_PER_ROW]):
            _tile(ws, row + 1, tile_col(i), k)
        ws.row_dimensions[row + 5].height = 10
        row += 6

    # ---- charts ----
    ws.cell(row, 2, '="TRENDS: 12 MONTHS TO "&UPPER(TEXT(sel_month,"mmmm yyyy"))').font = S.font(9, True, S.TEAL)
    row += 1
    SER = S.SERIES
    line_data = wb[M.CHART_SHEET]
    charts = [
        _line(line_data, "Waiting list at month end", [("wl_total", SER[0])]),
        _bars(calc, "Demand vs activity: referrals in, new patients seen", [("referrals", SER[0]), ("first_seen", SER[1])]),
        _line(line_data, "Waiting times from original referral (weeks)", [("avg_wait_wks", SER[0]), ("longest_wks", SER[1]), ("wait_seen_wks", SER[2])], "0"),
        _line(line_data, "% within target, from original referral", [("pct_within", SER[0]), ("target_pct_within", S.MUTED)], "0%", dashed=("target_pct_within",)),
        _bars(calc, "Appointment outcomes", [("attended", SER[0]), ("dna", SER[1]), ("pt_cancel", SER[2]), ("svc_cancel", SER[3])], stacked=True),
        _line(line_data, "DNA & cancellation rates", [("dna_rate", SER[0]), ("pt_cancel_rate", SER[1]), ("svc_cancel_rate", SER[2])], "0%"),
        _bars(calc, "Where contracted staff hours went", [("clinical", SER[0]), ("non_clinical", SER[1]), ("al_hrs", SER[2]),
                                                          ("sick_hrs", SER[3]), ("train_hrs", SER[4])], stacked=True, y_fmt="#,##0"),
        _line(line_data, "Utilisation & availability", [("slot_util", SER[0]), ("clin_util", SER[1]), ("staff_avail", SER[2])], "0%"),
        _snapshot_bar(calc, "Waiting list by weeks on the clock (now)", pos["bands"], SER[0], horizontal=False),
        _snapshot_bar(calc, "Waiting list by clinic / locality (now, all clinics)", pos["wl_location"], SER[0]),
        _snapshot_bar(calc, "Waiting list by category (now)", pos["wl_category"], SER[0]),
        _snapshot_bar(calc, "Cancellation & DNA reasons (12 months)", pos["cancel_reasons"], SER[1]),
        _bars(calc, "Discharges per month", [("discharges", SER[0])]),
        _snapshot_bar(calc, "Discharge reasons (12 months)", pos["discharge_reasons"], SER[0]),
    ]
    for i, ch in enumerate(charts):
        anchor_row = row + (i // 2) * CHART_ROWS
        anchor_col = "B" if i % 2 == 0 else "N"
        ws.add_chart(ch, f"{anchor_col}{anchor_row}")
        if i in (2, 8):                                        # printing: keep every chart on one page
            ws.row_breaks.append(Break(id=anchor_row - 1))
    row += ((len(charts) + 1) // 2) * CHART_ROWS + 1
    ws.row_breaks.append(Break(id=row - 1))

    # ---- clinician table ----
    ws.cell(row, 2, "CLINICIAN ACTIVITY: REPORT MONTH (ALL CLINICS)").font = S.font(9, True, S.TEAL)
    blk = pos["clinicians"]
    hr = row + 1
    # value columns avoid the narrow spacer columns (E, I)
    vcols = [(6, "Clinical hrs", "C", "#,##0.0"), (7, "New seen", "D", "0"), (8, "Reviews", "E", "0"),
             (10, "DNAs", "F", "0"), (11, "Contact time %", "G", "0%")]
    ws.merge_cells(start_row=hr, start_column=2, end_row=hr, end_column=4)
    for cc in range(2, 12):
        ws.cell(hr, cc).fill = S.fill(S.HEADER_CALC)
    h = ws.cell(hr, 2, "Clinician")
    h.font, h.alignment = S.font(8, True, S.WHITE), S.align(indent=1)
    for cc, label, _, _ in vcols:
        h = ws.cell(hr, cc, label)
        h.font, h.alignment = S.font(8, True, S.WHITE), S.align("center", wrap=True)
    ws.row_dimensions[hr].height = 24
    for i in range(blk["last"] - blk["first"] + 1):
        rr = hr + 1 + i
        src = blk["first"] + i
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
        for cc in range(2, 12):
            ws.cell(rr, cc).fill = S.fill(S.WHITE)
            ws.cell(rr, cc).border = S.Border(bottom=S.thin)
            ws.cell(rr, cc).font = S.font(9)
        ws.cell(rr, 2, f"=Calc!B{src}").alignment = S.align(indent=1)
        for cc, _, sc, fmt in vcols:
            c = ws.cell(rr, cc, f'=IF(Calc!$B{src}="","",Calc!{sc}{src})')
            c.number_format, c.alignment = fmt, S.align("center")

    # ---- data quality panel ----
    ws.cell(row, 14, "DATA QUALITY CHECKS").font = S.font(9, True, S.TEAL)
    checks = [
        ("Appointments in the past still marked 'Booked'", 'COUNTIFS(appt_outcome,"Booked",appt_date,"<"&TODAY())'),
        ("Appointments with an unknown Referral ID", 'COUNTIF(appt_category,"Unknown ref")'),
        ("Discharges with an unknown Referral ID", 'COUNTIF(dis_category,"Unknown ref")'),
        ("Cancellations / DNAs with no reason", 'COUNTIFS(appt_outcome,"Cancelled*",appt_reason,"")+COUNTIFS(appt_outcome,"DNA",appt_reason,"")'),
        ("Cancellations with no Date Cancelled", 'COUNTIFS(appt_late,"Unknown")'),
        ("Date Cancelled after the visit, in the future, or over a year before",
         'COUNTIFS(appt_notice,"<0")+COUNTIFS(appt_notice,">365")+COUNTIFS(appt_notice,">=0",appt_notice,"<=365",appt_cancel_date,">"&TODAY())'),
        ("Appointments with no Appt ID", 'COUNTIFS(appt_ref,"?*",appt_id,"")'),
        ("Referrals with a priority not in Settings (13 weeks used)",
         'SUMPRODUCT((ref_id<>"")*(ref_priority<>"")*(COUNTIF(prio_name,ref_priority)=0))'),
        ("Referrals missing a priority or clinic", 'COUNTIFS(ref_id,"?*",ref_priority,"")+COUNTIFS(ref_id,"?*",ref_location,"")'),
        ("Staffing rows missing contracted hours", 'COUNTIFS(stf_week,">0",stf_contracted,"")'),
        ("Hand-set clock: date or reason missing or not valid", 'COUNTIFS(ref_clock_check,"*clock not moved*")'),
        ("Patient cancelled first visit, no valid date (clock not moved)",
         'rule_ni*(COUNTIFS(appt_type,"New",appt_outcome,"Cancelled by Patient")-COUNTIFS(appt_type,"New",appt_outcome,"Cancelled by Patient",appt_cancel_date,">0"))'),
        ("Red flag clock date, but no longer red flag", 'COUNTIFS(ref_clock_check,"*No longer red flag*")'),
        ("Accepted back: no discharge found, or over 4 weeks", 'COUNTIFS(ref_clock_check,"*Accepted back: check*")'),
        ("First visit missed or cancelled twice: decision needed", 'COUNTIFS(ref_clock_check,"*Decision needed*")'),
        ("Therapy: red flag priority used", 'rule_therapy*COUNTIFS(ref_id,"?*",ref_priority,"Red flag")'),
        ("Therapy: seen, but no valid Treatment Started date",
         'rule_therapy*(COUNTIFS(ref_first_seen,">0",ref_status,"<>Discharged")-COUNTIFS(ref_first_seen,">0",ref_status,"<>Discharged",ref_treat_start,">0"))'),
        ("Therapy: Treatment Started before referral, or in future",
         'rule_therapy*SUMPRODUCT(ISNUMBER(ref_treat_start)*(((ref_treat_start<ref_date)+(ref_treat_start>TODAY()))>0))'),
        ("Settings: priorities not in order of target weeks (shortest first)",
         f'rule_ni*SUMPRODUCT((Settings!F{PRIO_FIRST + 1}:F{PRIO_FIRST + PRIO_ROWS - 1}<>"")'
         f'*(Settings!F{PRIO_FIRST + 1}:F{PRIO_FIRST + PRIO_ROWS - 1}<Settings!F{PRIO_FIRST}:F{PRIO_FIRST + PRIO_ROWS - 2}))'),
        ("Registered or triaged before the referral date",
         'SUMPRODUCT(ISNUMBER(ref_date)*((ISNUMBER(ref_registered)*(ref_registered<ref_date)+ISNUMBER(ref_triaged)*(ref_triaged<ref_date))>0))'),
        ("Patient told before the referral or its triage",
         'SUMPRODUCT(ISNUMBER(ref_told)*((ISNUMBER(ref_date)*(ref_told<ref_date)+ISNUMBER(ref_triaged)*(ref_told<ref_triaged))>0))'),
        ("Review Due By earlier than the day it was set", 'SUMPRODUCT(ISNUMBER(appt_review_due)*ISNUMBER(appt_set_on)*(appt_review_due<appt_set_on)*(appt_set_on<=TODAY()))'),
        ("Triage, letter, update or list-check date in the future",
         "+".join(f'COUNTIF({n},">"&TODAY())' for n in ("ref_registered", "ref_triaged", "ref_told", "ref_updated", "ref_checked", "dis_pt_letter", "dis_gp_letter"))),
        ("List check result with no Last Checked date", 'COUNTIFS(ref_id,"?*",ref_check_result,"?*",ref_checked,"")'),
        ("Referrals with no Referral ID (left out everywhere)", 'COUNTIFS(ref_id,"",ref_date,"<>")+COUNTIFS(ref_id,"",ref_date,"",ref_patient,"<>")'),
        ("Review Due By typed on a visit still marked 'Booked' (not used)", 'COUNTIFS(appt_outcome,"Booked",appt_review_due,">0")'),
        ("Action List: wrong or missing date, or an error, in a record", 'COUNTIF(ref_act_codes,"*K*")'),
        ("Settings: a limit, start date or bank holiday that cannot be used", "act_bad"),
        ("Settings: no bank holidays listed for this year",
         'rule_act*(COUNTIFS(bank_holidays,">="&DATE(YEAR(TODAY()),1,1),bank_holidays,"<="&DATE(YEAR(TODAY()),12,31))=0)'),
    ]
    for i, (label, f) in enumerate(checks):
        rr = hr + i
        ws.merge_cells(start_row=rr, start_column=14, end_row=rr, end_column=21)
        lc = ws.cell(rr, 14, label)
        lc.alignment = S.align(indent=1)
        v = ws.cell(rr, 22, S.xl(f))
        v.number_format, v.alignment = "#,##0", S.align("center")
        st = ws.cell(rr, 23, f'=IF(V{rr}=0,"✔ OK","✖ Check")')
        ws.merge_cells(start_row=rr, start_column=23, end_row=rr, end_column=24)
        for cc in range(14, 25):
            ws.cell(rr, cc).fill = S.fill(S.WHITE)
            ws.cell(rr, cc).border = S.Border(bottom=S.thin)
            ws.cell(rr, cc).font = S.font(9)
        ws.conditional_formatting.add(f"W{rr}", FormulaRule(formula=[f"V{rr}=0"], font=S.font(9, True, S.STATUS["good"][1])))
        ws.conditional_formatting.add(f"W{rr}", FormulaRule(formula=[f"V{rr}>0"], font=S.font(9, True, S.STATUS["bad"][1])))

    ws.protection.sheet = True
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.selectLockedCells = False
    ws.print_options.horizontalCentered = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _tile(ws, r, c, k: dict) -> None:
    kid, unit = k["id"], k["unit"]
    fmt = S.TEXT_FORMATS[unit]
    metric = k.get("metric", kid)
    v, p = M.metric_ref(metric, M.LAST), M.metric_ref(metric, M.PREV)
    dir_, tgt, amb = f"dir_{kid}", f"tgt_{kid}", f"amb_{kid}"
    _box(ws, r, c, r + 3, c + 2, top_color=S.TEAL)
    for rr in range(r, r + 4):
        ws.merge_cells(start_row=rr, start_column=c, end_row=rr, end_column=c + 2)
    ws.row_dimensions[r].height = 18
    ws.row_dimensions[r + 1].height = 34
    ws.row_dimensions[r + 2].height = 15
    ws.row_dimensions[r + 3].height = 18

    # a name such as "Triaged in {triage_days|working day}" follows the limit in Settings: "Triaged in 3 working days"
    live = re.sub(r"\{(\w+)\|([^}]+)\}", r'"&lim_\1&" \2"&IF(lim_\1=1,"","s")&"', k["live_name"]) if k.get("live_name") else None
    lab = ws.cell(r, c, f'=IF(rule_ni=1,"{k["clock_name"]}","{k["name"]}")' if k.get("clock_name") else f'=IF(ISNUMBER({v}),"{live}","{k["name"]}")' if live else k["name"])
    lab.font, lab.alignment = S.font(9, True, S.INK_2), S.align(indent=1, v="bottom")
    few = lambda ref, text, other: f'IF({ref}="{M.TOO_FEW}","{text}",{other})' if metric in M.CAN_BE_TOO_FEW else other
    val = ws.cell(r + 1, c, f'=IF(ISNUMBER({v}),{v},{few(v, M.TOO_FEW, chr(34) + "–" + chr(34))})')
    val.font, val.alignment = S.font(22, True, S.INK), S.align(indent=1)
    val.number_format = S.NUM_FORMATS[unit]
    today = metric in M.TODAY_ONLY                            # no month before to compare with
    none = "► Shows today" if today else "► No data last month"
    when = "Today  ·  " if today else "Last month "
    last = '"no target"' if today else f'IF(ISNUMBER({p}),TEXT({p},"{fmt}"),{few(p, "too few", chr(34) + "no data" + chr(34))})'
    sub = ws.cell(r + 2, c,
                  f'=IF({dir_}="info","{when}"&{last},"{when if today else ""}Target "&IF({dir_}="lower","≤ ","≥ ")'
                  f'&TEXT({tgt},"{fmt}")' + ("" if today else f'&"  ·  Last month "&{last}') + ")")
    sub.font, sub.alignment = S.font(8, color=S.MUTED), S.align(indent=1)
    status = ws.cell(r + 3, c,
                     f'=IF(NOT(ISNUMBER({v})),{few(v, f"– Under {M.FEW} patients", chr(34) + "– No data" + chr(34))},IF({dir_}="info",IF(NOT(ISNUMBER({p})),{few(p, "► Too few last month", chr(34) + none + chr(34))},IF({v}={p},"► No change on last month",IF({v}>{p},"▲ ","▼ ")&TEXT(ABS({v}-{p}),"{fmt}")&" on last month")),'
                     f'IF(IF({dir_}="lower",{v}<={tgt},{v}>={tgt}),"✔ On target",'
                     f'IF(IF({dir_}="lower",{v}<={tgt}+{amb},{v}>={tgt}-{amb}),"● Watch","✖ Off target"))))')
    status.font, status.alignment = S.font(9, True, S.INK_2), S.align(indent=1)
    rng = f"{status.coordinate}:{S.col(c + 2)}{r + 3}"
    a = status.coordinate
    for sym, key in (("✔", "good"), ("●", "watch"), ("✖", "bad")):
        bg, fg = S.STATUS[key]
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT(${a[0]}${a[1:]},1)="{sym}"'], fill=S.fill(bg), font=S.font(9, True, fg)))
    tip = k["definition"]
    from openpyxl.comments import Comment
    cm = Comment(f"{k['name']}: {tip}\n\nWhy it matters: {k['why']}", "Clinic Manager")
    cm.width, cm.height = 300, 140
    lab.comment = cm
