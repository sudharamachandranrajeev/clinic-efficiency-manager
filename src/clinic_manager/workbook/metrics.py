"""Calc sheet: every KPI for the 12 months ending at the selected report month,
plus snapshot breakdowns used by the dashboard charts.

Formula placeholders (resolved per row):
  {S} month start   {E} month end   {A} as-at date (month end, or today if sooner)
  {C} clinic/locality criterion ("*" = all)   {m:key} another metric in the same row
Averages, rates and ratios return "" when there is nothing to measure: the dashboard shows "No data"
instead of scoring a made-up 0% or 100%.
All formulas use Excel-2007-era functions (plus MINIFS) so they calculate in
Excel 2019/2021/2024/365 and in LibreOffice.
"""
from __future__ import annotations

import re

from ..schema import load_schema
from . import styles as S
from .settings_sheet import list_cell, staff_cell

SHEET = "Calc"
CHART_SHEET = "Chart Data"          # same layout as Calc, with #N/A for "no data" so Excel line charts draw no point
HDR = 6
FIRST = 7
MONTHS = 12
LAST = FIRST + MONTHS - 1          # row of the selected report month
PREV = LAST - 1
SNAP_ROW = LAST + 4                # first snapshot block

WL = 'ref_date,"<="&{A},ref_wait_end,">"&{A},ref_location,{C}'
IN_M_APPT = "appt_month,{S},appt_location,{C}"

# key, header, unit, formula
METRICS: list[tuple[str, str, str, str]] = [
    # --- access ---
    ("wl_total", "Waiting list", "count", f"COUNTIFS({WL})"),
    ("wl_over", "Waiting past target", "count", f'COUNTIFS({WL},ref_target_date,"<"&{{A}})'),
    ("pct_within", "% within target", "pct", "IF({m:wl_total}=0,\"\",1-{m:wl_over}/{m:wl_total})"),
    ("wl_52", "Waiting 52+ wks", "count", 'IF(COUNTIFS(ref_date,"<="&{A},ref_location,{C})=0,"",COUNTIFS(ref_date,"<"&{A}-364,ref_wait_end,">"&{A},ref_location,{C}))'),
    ("avg_wait_wks", "Average wait (wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-AVERAGEIFS(ref_date,{WL}))/7)'),
    ("longest_wks", "Longest wait (wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-MINIFS(ref_date,{WL}))/7)'),
    ("wl_prev", "Waiting list at start", "count", 'COUNTIFS(ref_date,"<="&({S}-1),ref_wait_end,">"&({S}-1),ref_location,{C})'),
    ("net_change", "Net change in list", "count", "{m:wl_total}-{m:wl_prev}"),
    # --- flow ---
    ("referrals", "Referrals received", "count", 'COUNTIFS(ref_date,">="&{S},ref_date,"<="&{E},ref_location,{C})'),
    ("first_seen", "New patients seen", "count", 'COUNTIFS(ref_first_seen,">="&{S},ref_first_seen,"<="&{E},ref_location,{C})'),
    ("removed", "Removed before seen", "count", 'COUNTIFS(dis_date,">="&{S},dis_date,"<="&{E},dis_seen,"No",dis_location,{C})'),
    ("demand_ratio", "Demand : activity", "ratio", 'IF(({m:first_seen}+{m:removed})=0,"",{m:referrals}/({m:first_seen}+{m:removed}))'),
    ("wait_seen_wks", "Wait of patients seen (wks)", "weeks",
     'IFERROR(AVERAGEIFS(ref_days_to_seen,ref_first_seen,">="&{S},ref_first_seen,"<="&{E},ref_location,{C})/7,"")'),
    ("pct_seen_in_target", "% seen within target", "pct",
     'IF({m:first_seen}=0,"",COUNTIFS(ref_first_seen,">="&{S},ref_first_seen,"<="&{E},ref_location,{C},ref_seen_in_target,"Yes")/{m:first_seen})'),
    ("seen_window", "New seen (rolling window)", "count",
     'COUNTIFS(ref_first_seen,">"&({A}-set_review_weeks*7),ref_first_seen,"<="&{A},ref_location,{C})'),
    ("clearance_wks", "Clearance time (wks)", "weeks", 'IF({m:seen_window}=0,"",{m:wl_total}/({m:seen_window}/set_review_weeks))'),
    # --- appointments ---
    ("appts", "Appointments (all)", "count", f"COUNTIFS({IN_M_APPT})"),
    ("attended", "Attended", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Attended")'),
    ("dna", "DNA", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"DNA")'),
    ("pt_cancel", "Cancelled by patient", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Cancelled by Patient")'),
    ("svc_cancel", "Cancelled by service", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Cancelled by Service")'),
    ("booked", "Still booked", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Booked")'),
    ("att_new", "Attended - new", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Attended",appt_type,"New")'),
    ("att_review", "Attended - review", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Attended",appt_type,"Review")'),
    ("dna_rate", "DNA rate", "pct", 'IF(({m:attended}+{m:dna})=0,"",{m:dna}/({m:attended}+{m:dna}))'),
    ("pt_cancel_rate", "Patient cancellation rate", "pct", 'IF({m:appts}=0,"",{m:pt_cancel}/{m:appts})'),
    ("svc_cancel_rate", "Service cancellation rate", "pct", 'IF({m:appts}=0,"",{m:svc_cancel}/{m:appts})'),
    ("late_cancels", "Late cancellations", "count", f'COUNTIFS({IN_M_APPT},appt_late,"Yes")'),
    ("slots_lost", "Slots lost", "count", f'COUNTIFS({IN_M_APPT},appt_lost,"Yes")'),
    ("refilled", "Cancelled slots refilled", "count", f'COUNTIFS({IN_M_APPT},appt_refilled,"Yes")'),
    ("slot_util", "Booked slot utilisation", "pct", 'IF(({m:attended}+{m:slots_lost})=0,"",{m:attended}/({m:attended}+{m:slots_lost}))'),
    ("new_review", "Review : New ratio", "ratio", 'IF({m:att_new}=0,"",{m:att_review}/{m:att_new})'),
    ("att_mins", "Attended minutes", "count", f'SUMIFS(appt_mins,{IN_M_APPT},appt_outcome,"Attended")'),
    # --- workforce (team-wide) ---
    ("contracted", "Contracted hrs", "hours", "SUMIFS(stf_contracted,stf_month,{S})"),
    ("available", "Available hrs", "hours", "SUMIFS(stf_available,stf_month,{S})"),
    ("clinical", "Clinical hrs", "hours", "SUMIFS(stf_clinical,stf_month,{S})"),
    ("non_clinical", "Admin / travel hrs", "hours", "SUMIFS(stf_non_clinical,stf_month,{S})"),
    ("al_hrs", "Annual leave hrs", "hours", "SUMIFS(stf_annual_leave,stf_month,{S})"),
    ("sick_hrs", "Sickness hrs", "hours", "SUMIFS(stf_sickness,stf_month,{S})"),
    ("train_hrs", "Training & other hrs", "hours", "SUMIFS(stf_training,stf_month,{S})+SUMIFS(stf_other_absence,stf_month,{S})"),
    ("clinics_cancelled", "Clinics cancelled", "count", 'IF(COUNTIFS(stf_month,{S})=0,"",SUMIFS(stf_clinics_cancelled,stf_month,{S}))'),
    ("staff_avail", "Staff availability", "pct", 'IF({m:contracted}=0,"",{m:available}/{m:contracted})'),
    ("sickness_pct", "Sickness absence", "pct", 'IF({m:contracted}=0,"",{m:sick_hrs}/{m:contracted})'),
    ("clin_util", "Clinical time utilisation", "pct", 'IF({m:clinical}=0,"",{m:att_mins}/60/{m:clinical})'),
    # --- outcomes ---
    ("discharges", "Discharges", "count", "COUNTIFS(dis_month,{S},dis_location,{C})"),
    ("episode_wks", "Avg episode (wks)", "weeks", 'IFERROR(AVERAGEIFS(dis_episode_days,dis_month,{S},dis_location,{C})/7,"")'),
    ("avg_contacts", "Avg contacts per episode", "ratio", 'IFERROR(AVERAGEIFS(dis_contacts,dis_month,{S},dis_location,{C},dis_seen,"Yes"),"")'),
    ("target_pct_within", "Target: % within", "pct", "tgt_pct_within"),
]

FIRST_METRIC_COL = 5  # E


def metric_col(key: str) -> int:
    for i, m in enumerate(METRICS):
        if m[0] == key:
            return FIRST_METRIC_COL + i
    raise KeyError(key)


def metric_ref(key: str, row: int = LAST, absolute=True) -> str:
    d = "$" if absolute else ""
    return f"{SHEET}!{d}{S.col(metric_col(key))}{d}{row}"


def _resolve(tpl: str, row: int) -> str:
    rep = {"S": f"$A{row}", "E": f"$B{row}", "A": f"$C{row}", "C": "sel_crit"}
    tpl = re.sub(r"\{m:(\w+)\}", lambda m: f"{S.col(metric_col(m.group(1)))}{row}", tpl)
    tpl = re.sub(r"\{([SEAC])\}", lambda m: rep[m.group(1)], tpl)
    return S.xl(tpl)


def build_calc(wb, staff_count: int) -> dict:
    """Build the Calc sheet. Returns positions of snapshot blocks for the dashboard charts."""
    schema = load_schema()
    ws = wb.create_sheet(SHEET)
    ws.sheet_properties.tabColor = "8A94A6"
    ws.sheet_view.showGridLines = False
    last_col = FIRST_METRIC_COL + len(METRICS) - 1
    S.title_band(ws, "Calculations", "Engine room for the dashboard. Every figure is a live formula over the tracker sheets. Nothing here needs editing.", 16)

    # ---- controls ----
    ws["A4"], ws["C4"], ws["E4"], ws["H4"] = "Report month", "=sel_month", "As at", "=MIN(EOMONTH(sel_month,0),TODAY())"
    ws["J4"], ws["L4"] = "Clinic criterion", '=IF(OR(sel_loc="All",sel_loc=""),"*",sel_loc)'
    ws["C4"].number_format = "mmm yyyy"
    ws["H4"].number_format = "dd/mm/yyyy"
    for a in ("A4", "E4", "J4"):
        ws[a].font = S.font(9, True, S.INK_2)
    S.add_name(wb, "sel_crit", f"{SHEET}!$L$4")
    S.add_name(wb, "calc_asat", f"{SHEET}!$H$4")

    # ---- monthly metric table ----
    heads = ["Month start", "Month end", "As at", "Label"] + [m[1] for m in METRICS]
    for i, h in enumerate(heads, start=1):
        c = ws.cell(HDR, i, h)
        c.font = S.font(8, True, S.WHITE)
        c.fill = S.fill(S.HEADER_CALC)
        c.alignment = S.align("center", wrap=True)
        ws.column_dimensions[S.col(i)].width = 11
    ws.row_dimensions[HDR].height = 42
    for k in range(MONTHS):
        r = FIRST + k
        ws.cell(r, 1, f"=EDATE(sel_month,{k - MONTHS + 1})").number_format = "dd/mm/yyyy"
        ws.cell(r, 2, f"=EOMONTH(A{r},0)").number_format = "dd/mm/yyyy"
        ws.cell(r, 3, f"=MIN(B{r},TODAY())").number_format = "dd/mm/yyyy"
        ws.cell(r, 4, f'=TEXT(A{r},"mmm yy")')
        for i, (key, _, unit, tpl) in enumerate(METRICS):
            c = ws.cell(r, FIRST_METRIC_COL + i, _resolve(tpl, r))
            c.number_format = S.NUM_FORMATS[unit]
            c.font = S.font(9)
        for cc in range(1, last_col + 1):
            ws.cell(r, cc).font = S.font(9, r == LAST)
            if r == LAST:
                ws.cell(r, cc).fill = S.fill("E8EEF6")
    ws.freeze_panes = ws.cell(FIRST, FIRST_METRIC_COL)

    # ---- snapshot blocks ----
    pos: dict[str, dict] = {}
    col0 = 2  # column B
    row = SNAP_ROW
    asat, crit = "calc_asat", "sel_crit"
    win_start = f"$A${FIRST}"
    win_end = f"$B${LAST}"

    def block(key: str, title: str, headers: list[str], rows: list[list[str]], fmts: list[str]):
        nonlocal row
        ws.cell(row, col0, title).font = S.font(10, True, S.TEAL)
        for j, h in enumerate(headers):
            c = ws.cell(row + 1, col0 + j, h)
            c.font = S.font(8, True, S.WHITE)
            c.fill = S.fill(S.HEADER_CALC)
            c.alignment = S.align("center", wrap=True)
        for i, vals in enumerate(rows):
            for j, v in enumerate(vals):
                c = ws.cell(row + 2 + i, col0 + j, S.xl(v) if isinstance(v, str) and v.startswith("=") else v)
                c.font = S.font(9)
                if fmts[j]:
                    c.number_format = fmts[j]
        pos[key] = {"header_row": row + 1, "first": row + 2, "last": row + 1 + len(rows), "col": col0}
        row += len(rows) + 4

    # wait-time distribution at as-at date
    nb = len(schema["wait_bands"])
    band_rows = []
    for i in range(nb):
        lo = f"INDEX(band_min,{i + 1})"
        hi = f"INDEX(band_min,{i + 2})" if i < nb - 1 else "100000"
        band_rows.append([f"=INDEX(band_label,{i + 1})",
                          f'=COUNTIFS(ref_date,"<="&({asat}-{lo}*7),ref_date,">"&({asat}-{hi}*7),ref_wait_end,">"&{asat},ref_location,{crit})'])
    block("bands", "Waiting list by time waited (as at report date)", ["Band", "Patients"], band_rows, [None, "#,##0"])

    def list_block(key, title, list_key, n, count_tpl):
        rows_ = []
        for i in range(n):
            lc = list_cell(list_key, i)
            rows_.append([f'=IF({lc}="","",{lc})', f'=IF({lc}="",0,{count_tpl.format(v=lc)})'])
        block(key, title, ["Item", "Count"], rows_, [None, "#,##0"])

    lists = schema["lists"]
    list_block("wl_category", "Waiting list by category (as at report date)", "categories", len(lists["categories"]["values"]),
               f'COUNTIFS(ref_category,{{v}},ref_date,"<="&{asat},ref_wait_end,">"&{asat},ref_location,{crit})')
    list_block("wl_location", "Waiting list by clinic / locality (as at report date, all clinics)", "locations", len(lists["locations"]["values"]),
               f'COUNTIFS(ref_location,{{v}},ref_date,"<="&{asat},ref_wait_end,">"&{asat})')
    list_block("cancel_reasons", "Cancellation & DNA reasons (12 months)", "cancel_reasons", len(lists["cancel_reasons"]["values"]),
               f'COUNTIFS(appt_reason,{{v}},appt_date,">="&{win_start},appt_date,"<="&{win_end},appt_location,{crit})')
    list_block("discharge_reasons", "Discharge reasons (12 months)", "discharge_reasons", len(lists["discharge_reasons"]["values"]),
               f'COUNTIFS(dis_reason,{{v}},dis_date,">="&{win_start},dis_date,"<="&{win_end},dis_location,{crit})')
    list_block("sources", "Referral sources (12 months)", "sources", len(lists["sources"]["values"]),
               f'COUNTIFS(ref_source,{{v}},ref_date,">="&{win_start},ref_date,"<="&{win_end},ref_location,{crit})')

    # clinician activity for the selected month
    n_staff = min(30, max(staff_count, 1) + 2)
    rows_ = []
    for i in range(n_staff):
        sc = staff_cell(i)
        nm = f'IF({sc}="","",{sc})'
        rows_.append([
            f"={nm}",
            f'=IF({sc}="","",SUMIFS(stf_clinical,stf_staff,{sc},stf_month,sel_month))',
            f'=IF({sc}="","",COUNTIFS(appt_clinician,{sc},appt_month,sel_month,appt_outcome,"Attended",appt_type,"New"))',
            f'=IF({sc}="","",COUNTIFS(appt_clinician,{sc},appt_month,sel_month,appt_outcome,"Attended",appt_type,"Review"))',
            f'=IF({sc}="","",COUNTIFS(appt_clinician,{sc},appt_month,sel_month,appt_outcome,"DNA"))',
            f'=IF({sc}="","",IF(N(C{{r}})=0,"",SUMIFS(appt_mins,appt_clinician,{sc},appt_month,sel_month,appt_outcome,"Attended")/60/C{{r}}))',
        ])
    first_r = row + 2
    rows_ = [[v.replace("{r}", str(first_r + i)) for v in rr] for i, rr in enumerate(rows_)]
    block("clinicians", "Clinician activity (report month, all clinics)",
          ["Clinician", "Clinical hrs", "New seen", "Reviews seen", "DNAs", "Contact time %"], rows_,
          [None, "#,##0.0", "#,##0", "#,##0", "#,##0", "0%"])

    # ---- drop-down sources for dashboard controls (hidden area) ----
    lc = last_col + 3
    ws.cell(HDR, lc, "Month list").font = S.font(8, True)
    for i in range(60):
        ws.cell(HDR + 1 + i, lc, f"=EDATE(set_start_month,{i})").number_format = "mmm yyyy"
    L = S.col(lc)
    S.add_name(wb, "list_months", f"{SHEET}!${L}${HDR + 1}:${L}${HDR + 60}")
    lc2 = lc + 1
    ws.cell(HDR, lc2, "Clinic filter list").font = S.font(8, True)
    ws.cell(HDR + 1, lc2, "All")
    for i in range(30):
        lcell = list_cell("locations", i)
        ws.cell(HDR + 2 + i, lc2, f'=IF({lcell}="","",{lcell})')
    L2 = S.col(lc2)
    S.add_name(wb, "list_loc_filter",
               f'OFFSET({SHEET}!${L2}${HDR + 1},0,0,1+COUNTA(lst_locations),1)')
    ws.column_dimensions[L].width = 12
    ws.column_dimensions[L2].width = 24
    _build_chart_data(wb, last_col)
    return pos


def _build_chart_data(wb, last_col: int) -> None:
    """Copy of the monthly table for the line charts. Excel draws a blank text cell as zero but skips #N/A."""
    ws = wb.create_sheet(CHART_SHEET)
    ws.sheet_properties.tabColor = "8A94A6"
    ws.sheet_view.showGridLines = False
    S.title_band(ws, "Chart Data", "Feeds the dashboard line charts. #N/A here is deliberate: it means no data, so Excel draws no point.", 16)
    for c in range(1, last_col + 1):
        h = ws.cell(HDR, c, wb[SHEET].cell(HDR, c).value)
        h.font, h.fill, h.alignment = S.font(8, True, S.WHITE), S.fill(S.HEADER_CALC), S.align("center", wrap=True)
        ws.column_dimensions[S.col(c)].width = 11
        for r in range(FIRST, LAST + 1):
            src = f"{SHEET}!{S.col(c)}{r}"
            cell = ws.cell(r, c, f"={src}" if c < FIRST_METRIC_COL else f"=IF(ISNUMBER({src}),{src},NA())")
            cell.number_format, cell.font = wb[SHEET].cell(r, c).number_format, S.font(9, color=S.MUTED)
    ws.row_dimensions[HDR].height = 42
