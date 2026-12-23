"""Calc sheet: every KPI for the 12 months ending at the selected report month,
plus snapshot breakdowns used by the dashboard charts.

Formula placeholders (resolved per row):
  {S} month start   {E} month end   {A} as-at date (month end, or today if sooner)
  {C} clinic/locality criterion ("*" = all)   {m:key} another metric in the same row
  {K} / {T} waiting clock / target date as they stood on the as-at date (report month and the month before only)
Two families of waiting figures:
  * from the ORIGINAL REFERRAL DATE, for all 12 months: the trend charts use these
  * from the CURRENT CLOCK (keys ending _clock), for the last two months: the dashboard tiles use these.
    Working out every patient's clock for all 12 months would make the file slow.
With Settings > Waiting rules = "Referral date only" both families give the same figures.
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
# patients accepted back after a discharge: off the list between the discharge and the day they made contact
OFF = 'ref_off_from,">0",ref_off_from,"<="&{A},ref_off_to,">"&{A},ref_location,{C}'
ON = '{K},">0",ref_location,{C}'   # on the list at the as-at date
IN_M_APPT = "appt_month,{S},appt_location,{C}"
IN_M_REF = 'ref_date,">="&{S},ref_date,"<="&{E},ref_location,{C}'
LOC = "ref_location,{C}"
# one clinic, or every patient with a clinic typed: the same patients as LOC, for formulas that work on whole columns
HERE = '(ref_location<>"")*(((sel_crit="*")+(ref_location=sel_crit))>0)'
SEEN = '((ref_seen_stop>={S})*(ref_seen_stop<={E})*' + HERE + ')'
FEW = 20                           # below this many patients a 95th percentile only repeats the longest wait
TOO_FEW = "Too few"
CAN_BE_TOO_FEW = {"p95_clock", "p95_ref", "p95_seen"}
ANY = 'ref_location,IF({C}="*","<>|",{C})'      # as LOC, but "All" also counts patients with no clinic typed

# key, header, unit, formula
METRICS: list[tuple[str, str, str, str]] = [
    # --- access ---
    ("wl_total", "Waiting list", "count", f"COUNTIFS({WL})-COUNTIFS({OFF})"),
    ("wl_over", "Waiting past target", "count", f'COUNTIFS({WL},ref_target_ref,"<"&{{A}})-COUNTIFS({OFF},ref_target_ref,"<"&{{A}})'),
    ("pct_within", "% within target", "pct", "IF({m:wl_total}=0,\"\",1-{m:wl_over}/{m:wl_total})"),
    ("wl_52", "Waiting 52+ wks", "count", 'IF(COUNTIFS(ref_date,"<="&{A},ref_location,{C})=0,"",COUNTIFS(ref_date,"<"&{A}-364,ref_wait_end,">"&{A},ref_location,{C})-COUNTIFS(ref_date,"<"&{A}-364,ref_off_from,">0",ref_off_from,"<="&{A},ref_off_to,">"&{A},ref_location,{C}))'),
    ("avg_wait_wks", "Average wait (wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-(SUMIFS(ref_date,{WL})-SUMIFS(ref_date,{OFF}))/{{m:wl_total}})/7)'),
    ("longest_wks", "Longest wait (wks)", "weeks",  # two groups, so a patient who was off the list that day is left out
     f'IF({{m:wl_total}}=0,"",({{A}}-MIN(IF(COUNTIFS({WL},ref_off_to,"<="&{{A}})=0,1000000,MINIFS(ref_date,{WL},ref_off_to,"<="&{{A}})),'
     f'IF(COUNTIFS({WL},ref_off_from,">"&{{A}})=0,1000000,MINIFS(ref_date,{WL},ref_off_from,">"&{{A}}))))/7)'),
    ("wl_prev", "Waiting list at start", "count", 'COUNTIFS(ref_date,"<="&({S}-1),ref_wait_end,">"&({S}-1),ref_location,{C})'
     '-COUNTIFS(ref_off_from,">0",ref_off_from,"<="&({S}-1),ref_off_to,">"&({S}-1),ref_location,{C})'),
    ("net_change", "Net change in list", "count", "{m:wl_total}-{m:wl_prev}"),
    # --- access, from the waiting clock (report month and the month before) ---
    ("wl_over_clock", "Past target (clock)", "count", f'COUNTIFS({ON},{{T}},"<"&{{A}})'),
    ("pct_within_clock", "% within target (clock)", "pct", 'IF({m:wl_total}=0,"",1-{m:wl_over_clock}/{m:wl_total})'),
    ("wl_52_clock", "Waiting 52+ wks (clock)", "count", f'IF({{m:wl_52}}="","",COUNTIFS({ON},{{K}},"<"&{{A}}-364))'),
    ("avg_wait_clock", "Average wait (clock, wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-AVERAGEIFS({{K}},{ON}))/7)'),
    ("longest_clock", "Longest wait (clock, wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-MINIFS({{K}},{ON}))/7)'),
    ("wl_9", "Waiting 9 wks or less (clock)", "count", f'COUNTIFS({ON},{{K}},">="&{{A}}-63)'),
    ("pct_9wk", "% waiting 9 wks or less (clock)", "pct", 'IF({m:wl_total}=0,"",{m:wl_9}/{m:wl_total})'),
    ("clock_moved", "Waiting, clock has moved", "count",
     'IF({m:wl_52}="","",SUMPRODUCT(ISNUMBER({K})*({K}<>ref_date)*(ref_location<>"")*(((sel_crit="*")+(ref_location=sel_crit))>0)))'),
    # --- typical and longest waits: the middle patient, and the wait that 95 in 100 fall within ---
    # AGGREGATE(16,6,...) is PERCENTILE.INC that skips errors: dividing by 0 leaves a patient out. A long wait is an early date.
    ("median_clock", "Median wait (clock, wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-AGGREGATE(16,6,{{K}}/({HERE}),0.5))/7)'),
    ("p95_clock", "95th percentile wait (clock, wks)", "weeks",
     f'IF({{m:wl_total}}=0,"",IF({{m:wl_total}}<{FEW},"{TOO_FEW}",({{A}}-AGGREGATE(16,6,{{K}}/({HERE}),0.05))/7))'),
    ("median_ref", "Median wait (from referral, wks)", "weeks", f'IF({{m:wl_total}}=0,"",({{A}}-AGGREGATE(16,6,ref_date/(ISNUMBER({{K}})*{HERE}),0.5))/7)'),
    ("p95_ref", "95th percentile wait (from referral, wks)", "weeks",
     f'IF({{m:wl_total}}=0,"",IF({{m:wl_total}}<{FEW},"{TOO_FEW}",({{A}}-AGGREGATE(16,6,ref_date/(ISNUMBER({{K}})*{HERE}),0.05))/7))'),
    ("median_seen", "Median wait of patients seen (clock, wks)", "weeks", f'IF({{m:first_seen}}=0,"",AGGREGATE(16,6,ref_clock_to_seen/{SEEN},0.5)/7)'),
    ("p95_seen", "95th percentile wait of patients seen (clock, wks)", "weeks",
     f'IF({{m:first_seen}}=0,"",IF({{m:first_seen}}<{FEW},"{TOO_FEW}",AGGREGATE(16,6,ref_clock_to_seen/{SEEN},0.95)/7))'),
    # --- flow ---
    ("referrals", "Referrals received", "count", 'COUNTIFS(ref_date,">="&{S},ref_date,"<="&{E},ref_location,{C})'),
    ("first_seen", "New patients seen", "count", 'COUNTIFS(ref_seen_stop,">="&{S},ref_seen_stop,"<="&{E},ref_location,{C})'),
    ("removed", "Removed before seen", "count", 'COUNTIFS(dis_date,">="&{S},dis_date,"<="&{E},dis_seen,"No",dis_location,{C})'),
    ("demand_ratio", "Demand : activity", "ratio", 'IF(({m:first_seen}+{m:removed})=0,"",{m:referrals}/({m:first_seen}+{m:removed}))'),
    ("wait_seen_wks", "Wait of patients seen (wks)", "weeks",
     'IFERROR(AVERAGEIFS(ref_days_to_seen,ref_seen_stop,">="&{S},ref_seen_stop,"<="&{E},ref_location,{C})/7,"")'),
    ("wait_seen_clock", "Wait of patients seen (clock, wks)", "weeks",
     'IFERROR(AVERAGEIFS(ref_clock_to_seen,ref_seen_stop,">="&{S},ref_seen_stop,"<="&{E},ref_location,{C})/7,"")'),
    ("pct_seen_in_target", "% seen within target", "pct",
     'IF({m:first_seen}=0,"",COUNTIFS(ref_seen_stop,">="&{S},ref_seen_stop,"<="&{E},ref_location,{C},ref_seen_in_target,"Yes")/{m:first_seen})'),
    ("seen_window", "New seen (rolling window)", "count",
     'COUNTIFS(ref_seen_stop,">"&({A}-set_review_weeks*7),ref_seen_stop,"<="&{A},ref_location,{C})'),
    ("clearance_wks", "Clearance time (wks)", "weeks", 'IF({m:seen_window}=0,"",{m:wl_total}/({m:seen_window}/set_review_weeks))'),
    # --- appointments ---
    ("appts", "Appointments (all)", "count", f"COUNTIFS({IN_M_APPT})"),
    ("attended", "Attended", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Attended")'),
    ("dna", "DNA", "count", f'COUNTIFS({IN_M_APPT},appt_missed,"Yes")'),
    ("pt_cancel", "Cancelled by patient", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Cancelled by Patient",appt_missed,"No")'),
    ("svc_cancel", "Cancelled by service", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Cancelled by Service")'),
    ("booked", "Still booked", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Booked")'),
    ("att_new", "Attended - new", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Attended",appt_type,"New")'),
    ("att_review", "Attended - review", "count", f'COUNTIFS({IN_M_APPT},appt_outcome,"Attended",appt_type,"Review")'),
    ("dna_rate", "DNA rate", "pct", 'IF(({m:attended}+{m:dna})=0,"",{m:dna}/({m:attended}+{m:dna}))'),
    ("dna_new", "Missed - new", "count", f'COUNTIFS({IN_M_APPT},appt_missed,"Yes",appt_type,"New")'),
    ("dna_review", "Missed - review", "count", f'COUNTIFS({IN_M_APPT},appt_missed,"Yes",appt_type,"Review")'),
    ("dna_new_rate", "Missed rate - new", "pct", 'IF(({m:att_new}+{m:dna_new})=0,"",{m:dna_new}/({m:att_new}+{m:dna_new}))'),
    ("dna_review_rate", "Missed rate - review", "pct", 'IF(({m:att_review}+{m:dna_review})=0,"",{m:dna_review}/({m:att_review}+{m:dna_review}))'),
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
    # --- Action List: today only, because review and update dates are overwritten and past months cannot be rebuilt ---
    ("reviews_overdue", "Reviews overdue (today)", "count",
     f'IF(COUNTIFS(ref_review_due,">0",{ANY})=0,"",COUNTIFS(ref_act_codes,"*B*",{ANY}))'),
    ("review_longest", "Longest overdue review (days, today)", "count",
     f'IF({{m:reviews_overdue}}="","",IF({{m:reviews_overdue}}=0,0,TODAY()-MINIFS(ref_review_due,ref_act_codes,"*B*",{ANY})))'),
    ("no_next_step", "Seen, no next step (today)", "count",
     f'IF(OR(rule_act=0,COUNTIFS(ref_status,"Under Treatment",{ANY})+COUNTIFS(ref_last_seen,">0",{ANY})=0),"",COUNTIFS(ref_act_codes,"*C*",{ANY}))'),
    ("no_update", "Waiting 6 months+, no update (today)", "count",
     f'IF(OR(rule_act=0,lim_update_months="",COUNTIFS(ref_status,"Waiting",{ANY})+COUNTIFS(ref_status,"Booked",{ANY})=0),"",COUNTIFS(ref_act_codes,"*I*",{ANY}))'),
    # --- referral timers, by the month the referral was received ---
    ("triage_n", "Referrals due triage", "count", f'COUNTIFS({IN_M_REF},ref_triage_ok,"Yes")+COUNTIFS({IN_M_REF},ref_triage_ok,"No")'),
    ("triage_on_time", "Triaged on time", "pct", f'IF({{m:triage_n}}=0,"",COUNTIFS({IN_M_REF},ref_triage_ok,"Yes")/{{m:triage_n}})'),
    ("told_n", "Patients due to be told", "count", f'COUNTIFS({IN_M_REF},ref_told_ok,"Yes")+COUNTIFS({IN_M_REF},ref_told_ok,"No")'),
    ("told_on_time", "Patient told on time", "pct", f'IF({{m:told_n}}=0,"",COUNTIFS({IN_M_REF},ref_told_ok,"Yes")/{{m:told_n}})'),
]

FIRST_METRIC_COL = 5  # E
CLOCK_COLS = {LAST: ("ref_clock_asat", "ref_target_asat"), PREV: ("ref_clock_prev", "ref_target_prev")}
CLOCK_ONLY = {m[0] for m in METRICS if "{K}" in m[3]} | {"pct_within_clock", "pct_9wk", "median_seen", "p95_seen"}  # blank before the last two months

TODAY_ONLY = {"reviews_overdue", "review_longest", "no_next_step", "no_update"}                 # report-month row only: always today


def metric_col(key: str) -> int:
    for i, m in enumerate(METRICS):
        if m[0] == key:
            return FIRST_METRIC_COL + i
    raise KeyError(key)


def metric_ref(key: str, row: int = LAST, absolute=True) -> str:
    d = "$" if absolute else ""
    return f"{SHEET}!{d}{S.col(metric_col(key))}{d}{row}"


def _resolve(tpl: str, row: int) -> str:
    clock, target = CLOCK_COLS.get(row, ("", ""))
    rep = {"S": f"$A{row}", "E": f"$B{row}", "A": f"$C{row}", "C": "sel_crit", "K": clock, "T": target}
    tpl = re.sub(r"\{m:(\w+)\}", lambda m: f"{S.col(metric_col(m.group(1)))}{row}", tpl)
    tpl = re.sub(r"\{([SEACKT])\}", lambda m: rep[m.group(1)], tpl)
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
    for a in ("A4", "E4", "J4", "N4", "Q4", "T4"):
        ws[a].font = S.font(9, True, S.INK_2)
    S.add_name(wb, "sel_crit", f"{SHEET}!$L$4")
    S.add_name(wb, "calc_asat", f"{SHEET}!$H$4")
    S.add_name(wb, "calc_prev", f"{SHEET}!$C${PREV}")
    # waiting-rule switches (1 = on), read by the tracker formulas
    ws["N4"], ws["P4"] = "NI rules on", '=IF(set_wait_rules="Northern Ireland",1,0)'
    ws["Q4"], ws["S4"] = "Therapy rules on", '=IF(AND(P4=1,set_service_type="Therapy (AHP)"),1,0)'
    S.add_name(wb, "rule_ni", f"{SHEET}!$P$4")
    S.add_name(wb, "rule_therapy", f"{SHEET}!$S$4")
    ws["T4"], ws["V4"] = "Action List on", '=IF(set_action_on="Off",0,1)'
    S.add_name(wb, "rule_act", f"{SHEET}!$V$4")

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
            c = ws.cell(r, FIRST_METRIC_COL + i, None if key in CLOCK_ONLY and r not in CLOCK_COLS or key in TODAY_ONLY and r != LAST else _resolve(tpl, r))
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
                          f'=COUNTIFS(ref_clock_asat,"<="&({asat}-{lo}*7),ref_clock_asat,">"&({asat}-{hi}*7),ref_location,{crit})'])
    block("bands", "Waiting list by weeks on the waiting clock (as at report date)", ["Band", "Patients"], band_rows, [None, "#,##0"])

    def list_block(key, title, list_key, n, count_tpl):
        rows_ = []
        for i in range(n):
            lc = list_cell(list_key, i)
            rows_.append([f'=IF({lc}="","",{lc})', f'=IF({lc}="",0,{count_tpl.format(v=lc)})'])
        block(key, title, ["Item", "Count"], rows_, [None, "#,##0"])

    lists = schema["lists"]
    list_block("wl_category", "Waiting list by category (as at report date)", "categories", len(lists["categories"]["values"]),
               f'COUNTIFS(ref_category,{{v}},ref_clock_asat,">0",ref_location,{crit})')
    list_block("wl_location", "Waiting list by clinic / locality (as at report date, all clinics)", "locations", len(lists["locations"]["values"]),
               f'COUNTIFS(ref_location,{{v}},ref_clock_asat,">0")')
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
            f'=IF({sc}="","",COUNTIFS(appt_clinician,{sc},appt_month,sel_month,appt_missed,"Yes"))',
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
