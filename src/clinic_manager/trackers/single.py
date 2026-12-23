"""Single workbook: every tracker in one file, with live monthly figures, comparisons, forecasts and areas to improve.

Sheets: Overview | Trends | one log per tracker | Match Finder | Service Figures | Monthly | Control Rules | Analysis | Settings | Guide | Calc

Nothing is pasted between files. Monthly reads the logs directly (the same monthly formulas each tracker's Feed
sheet uses), Control Rules asks of every measure whether it has really changed (the control chart rules in
workbook/control.py), Analysis turns that into a verdict, a status and a forecast range, Overview ranks the results.
Settings > Judge change by = "Period comparison" brings back the older method: two periods compared and a straight line.
Functions are limited to ones Excel 2019+ and LibreOffice both calculate (no dynamic arrays).
"""
from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.updown_bars import UpDownBars
from openpyxl.drawing.colors import ColorChoice, SchemeColor
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from ..workbook import control as CC
from ..workbook import styles as S
from . import theme as T
from .engine import (CALC_HEAD, FIRST_ROW, HEADER_ROW, INPUT_HEAD, LIST_COL0, build_log, jump, light_band, read_rows,
                     resolve, sheet_of, write_lists, write_settings)
from .impact import SERVICE
from .specs import SPECS

TITLE = "Clinic Service Tracker"
FILE = "Clinic_Service_Tracker"
MONTHS_N = 48          # rows on Monthly and Service Figures
CHART_BACK = 24        # months of history on each chart (ending at the chosen month)
MAX_H = 6              # longest forecast the charts make room for
SERIES_N = CHART_BACK + MAX_H
METHODS = ("Control chart", "Period comparison")
STATUSES = ("Act now", "Watch", "On track", "Improving", "No data")                                              # Period comparison
CONTROL_STATUSES = ("Act now", "Watch", "Improving", "Steady", "Changed", "Too early to say", "No data")         # Control chart
STOCK = {("service", "Waiting list size")}   # carries over from month to month, so it is judged on its change each month
CARRY = {("service", "Avg wait (weeks)")}    # carries over in part: charted as it is, with a note
FC_KINDS = {"plain": 0, "stock": 1, "carry": 2}
# plain: average of recent months; stock: last size + average monthly change; carry: stays at the last figure.
# Range = t value for 8 in 10 x spread: the spread of the figures (of the changes, for a list), or for "carry" the usual step between months.
STEP = 0.798                                 # average size of a normal step = 0.798 x its standard deviation
FC_NEED = 6                                  # months of figures needed before a forecast range is shown

AREAS = [SERVICE] + list(SPECS.values())
HEADLINE = {"service": "Avg wait (weeks)", "discharge": "Resolved or improved %", "workqueue": "Avg days to action",
            "requests": "Actioned on time %", "messages": "Resolved %", "cancellations": "Refill rate %"}
LIST_NOTE = "A waiting list drifts by nature, so it is judged on its change each month. Its size is drawn without limits."
CARRY_NOTE = "This figure carries over from month to month, so read its signs with care."
TRACKED_ONLY = "Volume measure: no better or worse direction. Watch for sudden jumps."
ACTIONS = {
    ("service", "Waiting list size"): "Match capacity to demand: refill cancelled slots, validate the list for duplicates, add sessions if the gap persists.",
    ("service", "Avg wait (weeks)"): "Book the longest waiters first, refill every cancellation from the reserve list, review clinic templates.",
    ("service", "Seen within target %"): "Prioritise patients close to their target date and protect new-patient slots in every clinic.",
    ("service", "DNA rate %"): "Send two reminders, about 3 days and 1 day before, confirm contact details at booking, offer phone or video review.",
    ("service", "Clinic utilisation %"): "Fill gaps from the reserve list and check slot lengths match the work done.",
    ("service", "Appointments attended"): "Look for clinics lost to sickness or leave and for cancellations left unfilled.",
    ("discharge", "Avg days in service"): "Set goals and a planned discharge date at the first contact; review long episodes monthly.",
    ("discharge", "Resolved or improved %"): "Review care plans with 'No change' outcomes and consider onward referral earlier.",
    ("discharge", "GP letter sent %"): "Send the GP letter on the day of discharge; give one admin owner the outstanding list.",
    ("discharge", "Letters outstanding"): "Clear outstanding GP letters weekly, oldest first.",
    ("workqueue", "Avg days to action"): "Check the workqueue daily and merge or close duplicates within the stale-days limit.",
    ("requests", "Actioned on time %"): "Check open requests at every team huddle and action within the target days.",
    ("requests", "Advice documented %"): "Record the advice given and whether the patient understood, at the time of the call.",
    ("requests", "Witnessed %"): "Ask a second member of staff to confirm any request that changes care.",
    ("requests", "Avg days to action"): "Clear open requests daily and escalate anything past the overdue limit.",
    ("messages", "Messages resolved"): "Call back the same day and try other contact routes held in the record.",
    ("messages", "Resolved %"): "Make at least 2 call-back attempts at different times of day.",
    ("messages", "Unable to trace"): "Change the voicemail greeting to ask for a name and a phone number; check the record for other numbers.",
    ("messages", "Avg days to close"): "Work the open messages list daily, oldest first.",
    ("cancellations", "Slots refilled"): "Phone the reserve list as soon as a slot frees up and keep the list current.",
    ("cancellations", "Refill rate %"): "Use the Match Finder for every cancellation and grow the list of short-notice patients.",
    ("cancellations", "Minutes recovered"): "Refill the longest slots first: they recover the most clinic time.",
    ("cancellations", "Avg notice (days)"): "Ask patients to cancel early at booking and in both reminders (about 3 days and 1 day before).",
}


# ============================================================ metric catalogue
def metrics() -> list[dict]:
    """Every monthly metric in Monthly-column order. ord is the 1-based position (Analysis row = 4 + ord)."""
    out = []
    for a in AREAS:
        for f in a["feed"]:
            fmt = {"n": "#,##0"}.get(f["fmt"], f["fmt"])
            out.append({"ord": len(out) + 1, "area": a, "f": f, "fmt": fmt, "pct": "%" in fmt,
                        "dir": {"up": 1, "down": -1}.get(f["better"], 0),
                        "stock": (a["key"], f["header"]) in STOCK, "carry": (a["key"], f["header"]) in CARRY,
                        "action": ACTIONS.get((a["key"], f["header"]), TRACKED_ONLY if not f["better"] else "")})
    return out


def key_of(m: dict) -> str:
    return f"{m['area']['short']} · {m['f']['header']}"


# ============================================================ the status rule
def status_formula(verdict: str, outlook: str) -> str:
    """Excel formula giving one of STATUSES for a metric.

    verdict: cell holding "Improved" / "Worse" / "Flat" / "Tracked" / "No data"  (recent period vs previous period)
    outlook: cell holding "Improving" / "Worsening" / "Steady" / "Tracked" / "Not enough data"  (where the trend line points)
    """
    # What has happened counts for more than the forecast: a forecast alone can raise a Watch, never an Act now or Improving.
    return (f'=IF(AND({verdict}="No data",{outlook}="Not enough data"),"No data",'
            f'IF(AND({verdict}="Worse",{outlook}="Worsening"),"Act now",'
            f'IF(OR({verdict}="Worse",{outlook}="Worsening"),"Watch",'
            f'IF({verdict}="Improved","Improving","On track"))))')


def worse_better(dir_: int) -> tuple[str, str]:
    """Which way is worse and which is better: ("down", "up") when higher is better."""
    return ("down", "up") if dir_ == 1 else ("up", "down")


def sign_text(s: dict[str, str], way: str, stock: bool) -> str:
    """Excel expression: the first of the four signs that shows in the latest month in one direction ("up" or "down"), in words."""
    k, side, moving = (1, "Above", "rising") if way == "up" else (-1, "Below", "falling")
    what, line = ("monthly changes", "no change") if stock else ("months", "average")
    return (f'IF({k}*({s["value"]}-{s["centre"]})>{s["width"]}+{CC.TINY},"{side} the usual range",'
            f'IF({k}*{s["climb"]}>={CC.STEPS},(1+ABS({s["climb"]}))&" {what} {moving}",'
            f'IF(AND({s["side"]}={k},{s["run"]}>=ct_shift),{s["run"]}&" months {side.lower()} {line}",'
            f'"2 of 3 near the {"top" if k == 1 else "bottom"} edge")))')


def control_status_formula(dir_: int, s: dict[str, str]) -> str:
    """Excel formula giving one of CONTROL_STATUSES. s: addresses of the write_block() results (control.STATS)."""
    bad, good = worse_better(dir_)
    if dir_:                       # a sign for the worse always wins: it is the one that needs a look
        rule = f'IF({s[bad]}=1,"Act now",IF({s[bad + "_3"]}>0,"Watch",IF({s[good + "_3"]}>0,"Improving","Steady")))'
    else:
        rule = f'IF({s["up"]}+{s["down"]}>0,"Changed","Steady")'
    return f'=IF({s["last_row"]}<{CC.SPAN - 2},"No data",IF({s["n"]}<{CC.NEED},"Too early to say",{rule}))'


# ============================================================ sheets
def build_service_sheet(wb, rows: list[list], first: date) -> None:
    ws = wb.create_sheet("Service Figures")
    feed = SERVICE["feed"]
    light_band(ws, "Service Figures: type these once a month", "Core numbers that come from your main system. One row per month.", len(feed) + 1)
    ws.cell(3, 1, "Months are filled in for you. Type each month's figures in the columns beside it. Leave a month blank if you don't have it.").font = T.font(9, italic=True, color=S.INK_2)
    for j, h in enumerate(["Month"] + [f["header"] for f in feed], start=1):
        c = ws.cell(HEADER_ROW, j, h)
        c.font, c.fill, c.alignment = T.font(9, True, S.WHITE), S.fill(INPUT_HEAD), S.align("center", wrap=True)
        ws.column_dimensions[L(j)].width = 14 if j > 1 else 11
    ws.row_dimensions[HEADER_ROW].height = 32
    given = {r[0]: r[1:] for r in rows if r and isinstance(r[0], date)}
    months = [_add_months(first, i) for i in range(MONTHS_N)]
    lost = sorted(set(given) - set(months))
    if lost:
        raise ValueError(f"Service figures for {lost[0]:%b %Y} fall outside the {MONTHS_N} months starting {first:%b %Y}")
    last = FIRST_ROW + MONTHS_N - 1
    for i, m in enumerate(months):
        r = FIRST_ROW + i
        ws.cell(r, 1, m).number_format = "mmm yyyy"
        vals = given.get(m, [])
        for j, f in enumerate(feed):
            v = vals[j] if j < len(vals) else None
            ws.cell(r, j + 2, None if v == "" else v).number_format = {"n": "#,##0"}.get(f["fmt"], f["fmt"])
    S.add_name(wb, "sf_month", f"'Service Figures'!$A${FIRST_ROW}:$A${last}")
    for j, f in enumerate(feed, start=2):
        S.add_name(wb, f"sf_{j - 1}", f"'Service Figures'!${L(j)}${FIRST_ROW}:${L(j)}${last}")
        dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1000000", allow_blank=True)
        dv.error, dv.showErrorMessage = "Enter a number. Percentages: type 45% or 0.45.", True
        dv.add(f"{L(j)}{FIRST_ROW}:{L(j)}{last}")
        ws.add_data_validation(dv)
    ws.freeze_panes = "B5"
    ws.sheet_properties.tabColor = INPUT_HEAD


def build_monthly(wb, ms: list[dict]) -> None:
    ws = wb.create_sheet("Monthly")
    light_band(ws, "Monthly figures for every area", "Calculated from the logs and Service Figures. Nothing to type here.", len(ms) + 2)
    last = FIRST_ROW + MONTHS_N - 1
    for j, h in enumerate(["Month", "No."], start=1):
        ws.cell(HEADER_ROW, j, h)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 11, 5
    for m in ms:
        c = 2 + m["ord"]
        ws.cell(3, c, m["area"]["short"]).font = T.font(8, True, S.INK_2)
        ws.cell(HEADER_ROW, c, m["f"]["header"])
        ws.column_dimensions[L(c)].width = 13
    for c in range(1, 3 + len(ms)):
        h = ws.cell(HEADER_ROW, c)
        h.font, h.fill, h.alignment = T.font(9, True, S.WHITE), S.fill(CALC_HEAD), S.align("center", wrap=True)
    ws.row_dimensions[HEADER_ROW].height = 42
    for i in range(MONTHS_N):
        r = FIRST_ROW + i
        ws.cell(r, 1, f"=EDATE(set_first_month,{i})").number_format = "mmm yyyy"
        ws.cell(r, 2, i + 1)
        for m in ms:
            a, f = m["area"], m["f"]
            if a.get("manual"):
                n = 1 + [x["header"] for x in a["feed"]].index(f["header"])
                body = f'IF(COUNTIFS(sf_month,$A{r},sf_{n},">-1E+99")=0,"",SUMIFS(sf_{n},sf_month,$A{r}))'
            else:
                p = a["prefix"]
                body = f'IF(COUNTIFS({p}_mstart,$A{r})=0,"",{resolve(f["expr"], p, m=f"$A{r}")})'
            ws.cell(r, 2 + m["ord"], "=" + body).number_format = m["fmt"]
    S.add_name(wb, "mon_month", f"Monthly!$A${FIRST_ROW}:$A${last}")
    S.add_name(wb, "mon_idx", f"Monthly!$B${FIRST_ROW}:$B${last}")
    S.add_name(wb, "mon_data", f"Monthly!$C${FIRST_ROW}:${L(2 + len(ms))}${last}")
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = T.GREY


CONTROL_SHEET = "Control Rules"
BLOCK_ROWS = CC.SPAN + 4      # title, headings, the months, two empty rows


def build_control(wb, ms: list[dict]) -> list[dict[str, str]]:
    """One block of control chart rules per metric. Returns the full addresses of each block's results."""
    ws = wb.create_sheet(CONTROL_SHEET)
    light_band(ws, "Control chart rules for every measure", "Works out whether a figure has really changed. Nothing to type here.", 24)
    ws["A3"], ws["C3"] = "Last month used", "=ct_idx"
    grey, bold = T.font(9, color=T.MUTED), T.font(9, True)
    q, out = f"'{CONTROL_SHEET}'!", []

    def put(r, c, v):
        ws.cell(r, c, v).font = grey

    for m in ms:
        first = 6 + (m["ord"] - 1) * BLOCK_ROWS + 1
        ws.cell(first - 2, 1, key_of(m) + (" (change from the month before)" if m["stock"] else "")).font = bold
        for j, h in enumerate(("Row", "Month", "Figure")):
            put(first - 1, 1 + j, h)
        o, from_ = m["ord"], f"INDEX(an_restart,{m['ord']})"
        for i in range(CC.SPAN):
            r = first + i
            v, before = f"INDEX(mon_data,$A{r},{o})", f"INDEX(mon_data,$A{r}-1,{o})"
            put(r, 1, f"=ct_idx-{CC.SPAN - 1 - i}")
            put(r, 2, f'=IF($A{r}<1,"",INDEX(mon_month,$A{r}))')
            ws.cell(r, 2).number_format = "mmm yyyy"
            if m["stock"]:       # the first month after a restart still holds the jump from the old way of working
                put(r, 3, f'=IF($A{r}<2,"",IF(EOMONTH($B{r},-1)<N({from_}),"",IF(AND(ISNUMBER({v}),ISNUMBER({before})),{v}-{before},"")))')
            else:
                put(r, 3, f'=IF($A{r}<1,"",IF(EOMONTH($B{r},0)<N({from_}),"",IF(ISNUMBER({v}),{v},"")))')
        b = CC.write_block(ws, first, 4, "C", "ct_shift", zero_centre=m["stock"], put=put)
        full = {k: q + b[k] for k in CC.STATS}
        at = lambda k: f"INDEX({q}${b['col:' + k]}${first}:${b['col:' + k]}${first + CC.SPAN - 1},{full['n']})"
        full.update({k: at(k) for k in ("value", "side", "run", "climb")},
                    values=f"{q}${b['col:value']}${first}:${b['col:value']}${first + CC.SPAN - 1}",
                    moves=f"{q}${b['col:move']}${first}:${b['col:move']}${first + CC.SPAN - 1}")
        out.append(full)
    for c, w in {"A": 14, "B": 11, "C": 11}.items():
        ws.column_dimensions[c].width = w
    ws.column_dimensions[L(4 + len(CC.COLS))].width = 24
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = T.GREY
    return out


# Analysis column letters (one row per metric)
AN = dict(area="A", metric="B", key="C", better="D", prev="E", recent="F", change="G", change_pct="H", verdict="I",
          slope="J", forecast="K", fc_pct="L", outlook="M", status="N", action="O", dir="P", score="Q", k_better="R",
          k_worse="S", k_improve="T", intercept="U", fmt="V", change_txt="W", now="X", pct="Y",
          # used by the control chart method
          restart="Z", middle="AA", low="AB", high="AC", why="AD", fc_low="AE", fc_high="AF", months="AG",
          fc_base="AH", fc_step="AI", fc_wide="AJ", fc_n="AK", fc_from="AL", usual="AM", note="AN", stock="AO", ct_status="AP")


def an(col: str, ms: list[dict]) -> str:
    """Absolute range of one Analysis column over all metric rows."""
    c = AN[col]
    return f"Analysis!${c}${FIRST_ROW}:${c}${FIRST_ROW + len(ms) - 1}"


def fc_point(pick, ahead: str) -> str:
    """Control chart forecast for the month `ahead` months after the last figure. pick(col) -> that metric's Analysis cell."""
    return f'{pick("fc_base")}+{pick("fc_step")}*({ahead})'


def fc_half(pick, ahead: str) -> str:
    """Half the width of the forecast range (about 8 in 10). See FC_KINDS. A figure that carries over drifts, so its range widens further ahead."""
    n = pick("fc_n")
    return f'{pick("fc_wide")}*CHOOSE({pick("stock")}+1,SQRT(1+1/{n}),SQRT(({ahead})+({ahead})^2/{n}),SQRT({ahead}))'


def build_analysis(wb, ms: list[dict], rules: list[dict[str, str]], restart: dict[str, date] | None = None,
                   actions: dict[str, str] | None = None) -> None:
    ws = wb.create_sheet("Analysis")
    light_band(ws, "Analysis: what changed, where it is heading, what to do",
               "Has each measure really changed, and where is it heading? You can rewrite the Suggested action text and set the Limits restart from date.", 15)
    heads = {"area": "Area", "metric": "Metric", "key": "Key", "better": "Better when", "prev": "Previous avg", "recent": "Recent avg",
             "change": "Change", "change_pct": "Change %", "verdict": "Verdict", "slope": "Trend per month", "forecast": "Forecast",
             "fc_pct": "Forecast vs recent", "outlook": "Outlook", "status": "Status", "action": "Suggested action", "dir": "Dir",
             "score": "Score", "k_better": "Key better", "k_worse": "Key worse", "k_improve": "Key improve", "intercept": "Intercept",
             "fmt": "Format", "change_txt": "Change text", "now": "Latest month", "pct": "Is %",
             "restart": "Limits restart from", "middle": "Middle line", "low": "Lower limit", "high": "Upper limit", "why": "Sign of change",
             "fc_low": "Forecast from", "fc_high": "Forecast to", "months": "Months used", "fc_base": "Forecast base", "fc_step": "Step",
             "fc_wide": "Spread", "fc_n": "Months averaged", "fc_from": "Last figure", "usual": "Usual text", "note": "Note", "stock": "Kind", "ct_status": "Control status"}
    widths = {"area": 13, "metric": 26, "key": 30, "better": 8, "action": 70, "verdict": 10, "outlook": 18, "status": 15,
              "restart": 13, "why": 34}
    hidden = {"key", "dir", "score", "k_better", "k_worse", "k_improve", "intercept", "fmt", "change_txt", "pct",
              "fc_base", "fc_step", "fc_wide", "fc_n", "fc_from", "usual", "note", "stock", "ct_status"}
    for k, c in AN.items():
        h = ws[f"{c}{HEADER_ROW}"]
        h.value = heads[k]
        h.font, h.fill, h.alignment = T.font(9, True, S.WHITE), S.fill(INPUT_HEAD if k in ("action", "restart") else CALC_HEAD), S.align("center", wrap=True)
        ws.column_dimensions[c].width = widths.get(k, 11)
        ws.column_dimensions[c].hidden = k in hidden
    ws.row_dimensions[HEADER_ROW].height = 32
    last_mon = FIRST_ROW + MONTHS_N - 1
    for m in ms:
        r = FIRST_ROW + m["ord"] - 1
        mc = L(2 + m["ord"])
        rng = f"Monthly!${mc}${FIRST_ROW}:${mc}${last_mon}"
        a_ = "MAX(1,ov_idx-set_trend_months+1)"
        y, x = f"INDEX({rng},{a_}):INDEX({rng},ov_idx)", f"INDEX(mon_idx,{a_}):INDEX(mon_idx,ov_idx)"
        c = {k: f"{v}{r}" for k, v in AN.items()}
        s, both = rules[m["ord"] - 1], lambda new, old: f"=IF(ct_on=1,{new.lstrip('=')},{old.lstrip('=')})"
        cell_of = lambda k: c[k]
        bad, good = worse_better(m["dir"])
        ahead = f'ov_idx+ov_horizon-{c["fc_from"]}'
        clamp = (lambda v: f"MAX(0,MIN(1,{v}))") if m["pct"] else (lambda v: f"MAX(0,{v})")
        vals = {
            "area": m["area"]["short"], "metric": m["f"]["header"], "key": key_of(m),
            "better": {1: "Up", -1: "Down"}.get(m["dir"], "–"),
            "prev": f'=IFERROR(AVERAGEIFS({rng},mon_month,">"&EDATE(ov_rep,-2*ov_win),mon_month,"<="&EDATE(ov_rep,-ov_win)),"")',
            "recent": f'=IFERROR(AVERAGEIFS({rng},mon_month,">"&EDATE(ov_rep,-ov_win),mon_month,"<="&ov_rep),"")',
            "change": f'=IF(AND(ISNUMBER({c["prev"]}),ISNUMBER({c["recent"]})),{c["recent"]}-{c["prev"]},"")',
            "change_pct": f'=IF(NOT(ISNUMBER({c["change"]})),"",IF({c["prev"]}=0,IF({c["recent"]}=0,0,SIGN({c["recent"]})),{c["change"]}/ABS({c["prev"]})))',
            "verdict": both(f'IF({c["ct_status"]}="Improving","Improved",IF(OR({c["ct_status"]}="Act now",{c["ct_status"]}="Watch"),"Worse",IF({c["ct_status"]}="Steady","No real change",{c["ct_status"]})))',
                f'=IF(NOT(ISNUMBER({c["change_pct"]})),"No data",IF({c["dir"]}=0,"Tracked",IF({c["score"]}>set_flat,"Improved",IF({c["score"]}<-set_flat,"Worse","Flat"))))'),
            "slope": both('""',
                f'=IF(ov_idx=0,"",IF(COUNT({y})<3,"",SLOPE({y},{x})))'),
            "intercept": f'=IF(ISNUMBER({c["slope"]}),INTERCEPT({y},{x}),"")',
            "forecast": both(f'IF(ISNUMBER({c["fc_base"]}),{clamp(fc_point(cell_of, ahead))},"")',
                f'=IF(ISNUMBER({c["slope"]}),{clamp(c["intercept"] + "+" + c["slope"] + "*(ov_idx+ov_horizon)")},"")'),
            "fc_pct": f'=IF(AND(ISNUMBER({c["forecast"]}),ISNUMBER({c["recent"]})),IF({c["recent"]}=0,IF({c["forecast"]}=0,0,1),({c["forecast"]}-{c["recent"]})/ABS({c["recent"]})),"")',
            "outlook": both(f'IF(ISNUMBER({c["fc_low"]}),TEXT({c["fc_low"]},{c["fmt"]})&" to "&TEXT({c["fc_high"]},{c["fmt"]}),"Not enough data")',
                f'=IF(NOT(ISNUMBER({c["fc_pct"]})),"Not enough data",IF({c["dir"]}=0,"Tracked",IF({c["fc_pct"]}*{c["dir"]}>set_flat,"Improving",IF({c["fc_pct"]}*{c["dir"]}<-set_flat,"Worsening","Steady"))))'),
            "status": both(c["ct_status"],
                status_formula(c["verdict"], c["outlook"])),
            "action": m["action"],
            "dir": m["dir"],
            "score": both(f'IF({s["n"]}=0,"",{m["dir"]}*IF({s["width"]}=0,SIGN({s["value"]}-{s["centre"]}),({s["value"]}-{s["centre"]})/{s["width"]}))',
                f'=IF(ISNUMBER({c["change_pct"]}),{c["change_pct"]}*{c["dir"]},"")'),
            "k_better": both(f'IF({c["verdict"]}="Improved",10+MAX(-9,MIN(9,{c["score"]}))+ROW()/1E9,-9)',
                f'=IF({c["verdict"]}="Improved",{c["score"]}+ROW()/1E9,-9)'),
            "k_worse": both(f'IF({c["verdict"]}="Worse",10-MAX(-9,MIN(9,{c["score"]}))+ROW()/1E9,-9)',
                f'=IF({c["verdict"]}="Worse",-{c["score"]}+ROW()/1E9,-9)'),
            "k_improve": both(f'IF({c["status"]}="Act now",30,IF({c["status"]}="Watch",10,-9))'
                              f'+IF({c["verdict"]}="Worse",MAX(-9,MIN(9,-{c["score"]}))+ROW()/1E9,0)',
                f'=IF({c["status"]}="Act now",20,IF({c["status"]}="Watch",10,-9))'
                          f'+IF(OR({c["status"]}="Act now",{c["status"]}="Watch"),MIN(9,MAX(0,-N({c["score"]}))+MAX(0,-{c["dir"]}*N({c["fc_pct"]})))+ROW()/1E9,0)'),
            "fmt": m["fmt"],
            "change_txt": both(f'{c["why"]}',
                f'=IF(NOT(ISNUMBER({c["change"]})),"",IF({c["pct"]}=1,TEXT({c["change"]}*100,"+0.0;-0.0;0.0")&" pts",TEXT({c["change_pct"]},"+0%;-0%;0%")))'),
            "now": both(f'IF(ct_idx=0,"",IF(ISNUMBER(INDEX({rng},ct_idx)),INDEX({rng},ct_idx),""))',
                f'=IF(ov_idx=0,"",IF(ISNUMBER(INDEX({rng},ov_idx)),INDEX({rng},ov_idx),""))'),
            "pct": int(m["pct"]),
            # ---- control chart method
            "restart": (restart or {}).get(key_of(m)),
            "months": f'={s["n"]}',
            "middle": f'=IF({s["n"]}=0,"",IF({s["n"]}<{CC.NEED},{s["median"]},{s["centre"]}))',
            "low": f'=IF({s["n"]}<{CC.NEED},"",' + (f'{s["centre"]}-{s["width"]})' if m["stock"] else f'MAX(0,{s["centre"]}-{s["width"]}))'),
            "high": f'=IF({s["n"]}<{CC.NEED},"",' + (f'MIN(1,{s["centre"]}+{s["width"]}))' if m["pct"] else f'{s["centre"]}+{s["width"]})'),
            # the reason always points the same way as the verdict, and in the same order as control_status_formula
            "why": f'=IF(OR({c["ct_status"]}="No data",{c["ct_status"]}="Too early to say",{s["n"]}=0),"",' + (
                f'IF({s[bad]}=1,{sign_text(s, bad, m["stock"])},IF({s[bad + "_3"]}>0,"Sign in an earlier month",'
                f'IF({s[good]}=1,{sign_text(s, good, m["stock"])},IF({s[good + "_3"]}>0,"Sign in an earlier month",""))))' if m["dir"] else
                f'IF({s["up"]}=1,{sign_text(s, "up", m["stock"])},IF({s["down"]}=1,{sign_text(s, "down", m["stock"])},""))') + ")",
            # forecast: see FC_KINDS
            "fc_n": f'=MIN({s["n"]},MAX(3,MIN(12,set_trend_months)))',
            "fc_from": f'=IF({s["n"]}=0,"",ct_idx-{CC.SPAN}+{s["last_row"]})',
            "fc_step": (f'=IF({s["n"]}<{FC_NEED},"",AVERAGE(INDEX({s["values"]},{s["n"]}-{c["fc_n"]}+1):INDEX({s["values"]},{s["n"]})))' if m["stock"] else 0),
            "fc_base": f'=IF({s["n"]}<{FC_NEED},"",' + (f'INDEX({rng},{c["fc_from"]}))' if m["stock"] or m["carry"]
                       else f'AVERAGE(INDEX({s["values"]},{s["n"]}-{c["fc_n"]}+1):INDEX({s["values"]},{s["n"]})))'),
            "fc_wide": f'=IF({s["n"]}<{FC_NEED},"",' + (f'TINV(0.2,ROUND(0.62*({s["n"]}-1),0))*AVERAGE({s["moves"]})/{STEP})' if m["carry"] else f'TINV(0.2,{s["n"]}-1)*STDEV({s["values"]}))'),
            "fc_low": f'=IF(ISNUMBER({c["fc_base"]}),{clamp(fc_point(cell_of, ahead) + "-" + fc_half(cell_of, ahead))},"")',
            "fc_high": f'=IF(ISNUMBER({c["fc_base"]}),{clamp(fc_point(cell_of, ahead) + "+" + fc_half(cell_of, ahead))},"")',
            "usual": (f'=IF({s["n"]}=0,"–",TEXT(AVERAGE({s["values"]}),"+0;-0;0")&" a month")' if m["stock"]
                      else f'=IF(ISNUMBER({c["middle"]}),TEXT({c["middle"]},{c["fmt"]}),"–")'),
            "note": LIST_NOTE if m["stock"] else CARRY_NOTE if m["carry"] else "",
            "stock": FC_KINDS["stock" if m["stock"] else "carry" if m["carry"] else "plain"],
            "ct_status": control_status_formula(m["dir"], s),     # its own column, so Verdict and Status never point at each other
        }
        if (actions or {}).get(key_of(m)) is not None:
            vals["action"] = actions[key_of(m)]
        for k, v in vals.items():
            cell = ws[c[k]]
            S.put_value(cell, v) if k == "action" else setattr(cell, "value", v)      # an action is the user's own text
            cell.font = T.font(10, k == "metric")
            if k == "restart":
                cell.number_format, cell.fill, cell.border = "dd/mm/yyyy", S.fill(S.INPUT_FILL), S.BOX
            elif k in ("middle", "low", "high") and m["stock"]:
                cell.number_format = "+0;-0;0"
            elif k in ("prev", "recent", "change", "forecast", "now", "slope", "middle", "low", "high", "fc_low", "fc_high"):
                cell.number_format = m["fmt"] if k != "slope" else ("+0.0%;-0.0%;0.0%" if m["pct"] else "+0.00;-0.00;0.00")
            elif k in ("change_pct", "fc_pct"):
                cell.number_format = "+0%;-0%;0%"
            if k == "action":
                cell.alignment = S.align(wrap=False)
    last = FIRST_ROW + len(ms) - 1
    for col, tones in (("verdict", {"Improved": "good", "Worse": "bad", "Flat": "info"}),
                       ("outlook", {"Improving": "good", "Worsening": "bad", "Steady": "info"}),
                       ("status", {"Improving": "good", "Act now": "bad", "Watch": "watch", "On track": "info", "Steady": "info", "Changed": "info"})):
        rng_ = f"{AN[col]}{FIRST_ROW}:{AN[col]}{last}"
        for val, tone in tones.items():
            bg, fg = S.STATUS[tone]
            ws.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=[f'"{val}"'], fill=S.fill(bg), font=Font(name=T.FONT, bold=True, color=fg)))
    for k in AN:
        S.add_name(wb, f"an_{k}", an(k, ms))
    z = AN["restart"]
    dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73050", allow_blank=True, showErrorMessage=True, showInputMessage=True,
                        errorTitle="Limits restart from", error="Type a date, or clear the cell to use every month.")
    dv.promptTitle, dv.prompt = "Limits restart from", "Only when you KNOW something really changed, such as a new system. Months before this date are left out of the average and limits."
    dv.add(f"{z}{FIRST_ROW}:{z}{last}")
    ws.add_data_validation(dv)
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = INPUT_HEAD


def build_settings(wb, first: date) -> None:
    ws = wb.create_sheet("Settings")
    light_band(ws, "Settings and lists", "Edit the drop-down lists and targets here. Changes flow through the whole workbook.", 12)
    for a_, t in (("A3", "Setting"), ("B3", "Value"), ("C3", "What it does")):
        ws[a_] = t
        ws[a_].font, ws[a_].fill = T.font(9, True, S.WHITE), S.fill(CALC_HEAD)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 44, 19, 3
    rows = [("first_month", "First month on the Monthly sheet", first, f"Monthly shows {MONTHS_N} months from here. Type the 1st of a month."),
            ("trend_months", "Months used for the trend and forecast", 6, "Control chart: the forecast is the average of this many recent months (3 to 12). Period comparison: a straight line through them."),
            ("flat", "Ignore changes smaller than", 0.05, "Period comparison only. Changes under this size count as Flat or Steady, not better or worse."),
            ("judge", "Judge change by", METHODS[0], "Control chart: has the figure really changed, or is it moving as usual? Period comparison: the older method, recent months against the months before."),
            ("shift", "Real change: months in a row on one side", 7, "Control chart only. NHS England says most people use 7 to 9. Lower finds change sooner but gives more false alarms (5 to 12).")]
    for spec in SPECS.values():
        rows += [(f"{spec['prefix']}_{n}", f"{spec['short']}: {label}", d, h) for n, label, d, h in spec["settings"]]
    write_settings(wb, ws, rows, 4)
    ws["B6"].number_format = "0%"
    dv = DataValidation(type="list", formula1='"' + ",".join(METHODS) + '"', allow_blank=False, showErrorMessage=True)
    dv.add("B7")
    ws.add_data_validation(dv)
    lists: dict[str, list] = {}
    for spec in SPECS.values():
        for name, values in spec["lists"].items():
            if lists.setdefault(name, values) != values:
                raise ValueError(f"list {name!r} differs between trackers; give one of them a new name")
    write_lists(wb, ws, lists, LIST_COL0)
    ws.sheet_properties.tabColor = "8A9A90"
    ws.freeze_panes = "A4"


class Calc:
    """Helper cells: period controls, rankings, area counts and one chart series block per chart."""
    BLOCK_W, BLOCK_ROW = 11, 14

    def __init__(self, wb, ms: list[dict]):
        self.ws = ws = wb.create_sheet("Calc")
        self.ms = ms
        ws["A1"] = "Helper cells for the Overview and Trends. Do not edit."
        for r, (label, name, f) in enumerate((
                ("Chosen month row", "ov_idx", "=IFERROR(MATCH(ov_rep,mon_month,0),0)"),
                ("Compare months", "ov_win", "=MAX(1,MIN(12,0+Overview!$%s$2))" % L(T.col(5))),
                ("Forecast months", "ov_horizon", f"=MAX(1,MIN({MAX_H},0+Overview!${L(T.col(6))}$2))"),
                ("Explorer metric", "ov_sel", "=IFERROR(MATCH(Overview!$%s$25,an_key,0),1)" % L(T.col(4))),
                ("Control chart on", "ct_on", f'=IF(set_judge="{METHODS[1]}",0,1)'),
                ("Last finished month row", "ct_idx", "=IF(ov_idx=0,0,MAX(0,ov_idx-MAX(0,12*YEAR(ov_rep)+MONTH(ov_rep)-12*YEAR(TODAY())-MONTH(TODAY())+1)))"),
                ("Shift length", "ct_shift", "=IF(ISNUMBER(set_shift),MAX(5,MIN(12,ROUND(set_shift,0))),7)")), start=3):
            ws.cell(r, 1, label)
            ws.cell(r, 2, f)
            S.add_name(wb, name, f"Calc!$B${r}")
        # rankings: D better, E worse, F areas to improve -> metric ord (or "")
        for j, (head, key, n) in enumerate((("Better", "k_better", 5), ("Worse", "k_worse", 5), ("Improve", "k_improve", 6))):
            c = 4 + j
            ws.cell(2, c, head)
            for k in range(1, n + 1):
                rk = an(key, ms)
                ws.cell(2 + k, c, f'=IF(LARGE({rk},{k})<0,"",MATCH(LARGE({rk},{k}),{rk},0))')
        # area counts H..L
        for j, h in enumerate(["Area", "Improved", "Worse", "Act now", "Watch"]):
            ws.cell(2, 8 + j, h)
        for i, a in enumerate(AREAS):
            r = 3 + i
            ws.cell(r, 8, a["short"])
            for j, (col, val) in enumerate((("verdict", "Improved"), ("verdict", "Worse"), ("status", "Act now"), ("status", "Watch"))):
                ws.cell(r, 9 + j, f'=COUNTIFS(an_area,$H{r},an_{col},"{val}")')
        self.blocks: list[int] = []

    def rank(self, kind: int, k: int) -> str:
        """Cell holding the ord of the k-th entry (1-based) of ranking kind 0 better / 1 worse / 2 improve."""
        return f"Calc!${L(4 + kind)}${2 + k}"

    def area_count(self, i: int, what: int) -> str:
        return f"Calc!${L(9 + what)}${3 + i}"

    def series(self, ord_expr: str) -> int:
        """Everything one chart draws: figures, forecast and its range, middle line and limits. Returns the block's first column."""
        ws, c0 = self.ws, 1 + len(self.blocks) * self.BLOCK_W
        self.blocks.append(c0)
        ws.cell(self.BLOCK_ROW - 1, c0, "Metric no.")
        ws.cell(self.BLOCK_ROW - 1, c0 + 1, ord_expr)
        for j, h in enumerate(["k", "Month", "Row", "Actual", "Forecast", "Range from", "Average", "Upper limit", "Lower limit", "Range to"]):
            ws.cell(self.BLOCK_ROW, c0 + j, h)
        o = f"${L(c0 + 1)}${self.BLOCK_ROW - 1}"
        pick = lambda col: f"INDEX({an(col, self.ms)},{o})"
        for k in range(SERIES_N):
            r = self.BLOCK_ROW + 1 + k
            kc, lc, ic, ac = (f"{L(c0 + j)}{r}" for j in range(4))
            back = CHART_BACK - 1
            ws[kc] = k
            ws[lc] = f'=TEXT(EDATE(ov_rep,{k - back}),"mmm yy")'
            ws[ic] = f"=ov_idx+{k - back}"
            ws[ac] = (f"=IF(OR(ov_idx=0,{ic}<1,{ic}>{MONTHS_N},{k}>{back},AND(ct_on=1,{ic}>ct_idx)),NA(),"
                      f"IF(ISNUMBER(INDEX(mon_data,{ic},{o})),INDEX(mon_data,{ic},{o}),NA()))")
            fc = f"MAX(0,{pick('intercept')}+{pick('slope')}*{ic})"
            fc = f"IF({pick('pct')}=1,MIN(1,{fc}),{fc})"
            if k < back:
                ws.cell(r, c0 + 4, "=NA()")
            elif k == back:
                ws.cell(r, c0 + 4, f"={ac}")
            else:
                old = f"IF(AND({k - back}<=ov_horizon,ISNUMBER({pick('slope')})),{fc},NA())"
                ahead = f"{ic}-{pick('fc_from')}"
                clamp = lambda v: f"IF({pick('pct')}=1,MAX(0,MIN(1,{v})),MAX(0,{v}))"
                new = lambda v: f"IF(AND({k - back}<=ov_horizon,ISNUMBER({pick('fc_base')})),{clamp(v)},NA())"
                mid, half = fc_point(pick, ahead), fc_half(pick, ahead)
                ws.cell(r, c0 + 4, f"=IF(ct_on=1,{new(mid)},{old})")
                ws.cell(r, c0 + 5, f"=IF(ct_on=1,{new(mid + '-' + half)},NA())")
                ws.cell(r, c0 + 9, f"=IF(ct_on=1,{new(mid + '+' + half)},NA())")
            if k <= back:
                ws.cell(r, c0 + 5, "=NA()")
                ws.cell(r, c0 + 9, "=NA()")
            # lines only where the limits were worked out: not for a list, not before a restart date, not after the last figure
            drawn = f"AND(ct_on=1,{pick('stock')}<>{FC_KINDS['stock']},{ic}>=1,{ic}<=ct_idx,{k}<={back},EOMONTH(EDATE(ov_rep,{k - back}),0)>=N({pick('restart')}))"
            for j, key in ((6, "middle"), (7, "high"), (8, "low")):
                ws.cell(r, c0 + j, f"=IF({drawn},IF(ISNUMBER({pick(key)}),{pick(key)},NA()),NA())")
        return c0

    def chart(self, c0: int, width: float, height: float, legend: bool = True) -> LineChart:
        ch = LineChart()
        # "Range from" must be the first line and "Range to" the last: the shading is drawn between the two
        ch.add_data(Reference(self.ws, min_col=c0 + 5, min_row=self.BLOCK_ROW, max_row=self.BLOCK_ROW + SERIES_N), titles_from_data=True)
        for a, b in ((3, 4), (6, 9)):
            ch.add_data(Reference(self.ws, min_col=c0 + a, max_col=c0 + b, min_row=self.BLOCK_ROW, max_row=self.BLOCK_ROW + SERIES_N), titles_from_data=True)
        ch.set_categories(Reference(self.ws, min_col=c0 + 1, min_row=self.BLOCK_ROW + 1, max_row=self.BLOCK_ROW + SERIES_N))
        thin, thick, pink = 9525, 28575, "AE2573"
        for s, (colour, width_, dash) in zip(ch.series, ((pink, thin, "sysDot"), (T.ACCENT, thick, None), (pink, thick, "dash"), (T.MUTED, 12700, None),
                                                         (T.MUTED, 12700, "dash"), (T.MUTED, 12700, "dash"), (pink, thin, "sysDot"))):
            s.graphicalProperties.line.solidFill = colour
            s.graphicalProperties.line.width = width_
            if dash:
                s.graphicalProperties.line.dashStyle = dash
            s.smooth = False
            s.marker.symbol = "none"
        # see-through, because Excel draws these bars on top of the forecast line
        shade = lambda: ChartLines(spPr=GraphicalProperties(solidFill=ColorChoice(schemeClr=SchemeColor(val="accent2", alpha=20000)), ln=LineProperties(noFill=True)))
        ch.upDownBars = UpDownBars(gapWidth=0, upBars=shade(), downBars=shade())
        T.style_chart(ch, "b" if legend else None)
        if legend:
            ch.legend.overlay = False
        ch.width, ch.height = width, height
        return ch


def _status_colours(ws, ref: str) -> None:
    for val, tone in (("Act now", "red"), ("Watch", "amber"), ("Improving", "green"), ("On track", "blue"), ("Steady", "blue"), ("Changed", "blue")):
        bg, fg = T.TILES[tone]
        ws.conditional_formatting.add(ref, FormulaRule(formula=[f'{ref.split(":")[0]}="{val}"'], fill=T.fill(bg), font=Font(name=T.FONT, size=9, bold=True, color=fg)))


def build_overview(wb, calc: Calc, ms: list[dict], report: date | None) -> None:
    ws = wb.create_sheet("Overview", 0)
    C = T.col
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = T.ACCENT
    T.grid(ws, 48)
    T.paint(ws, 1, 1, 2, T.LAST_COL, T.CARD)
    for c in range(1, T.LAST_COL + 1):
        ws.cell(2, c).border = S.Border(bottom=S.Side(style="thin", color=T.EDGE))
    for r, h in {1: 26, 2: 26, 3: 12, 4: 22, 5: 34, 6: 20, 7: 12, 8: 26, 9: 16, 15: 12, 16: 26, 17: 16, 24: 12, 25: 26, 43: 12}.items():
        ws.row_dimensions[r].height = h

    T.put(ws, 1, C(0), TITLE, c2=C(3), f=T.font(18, True, T.HEAD, name=T.DISPLAY), v="bottom")
    T.put(ws, 2, C(0), "Everything in one place: what is getting better, what is getting worse, and where it is heading.",
          c2=C(3), f=T.font(9, color=T.MUTED), v="top", shrink=True)
    pill = S.Side(style="thin", color=T.EDGE)
    rep_default = report or "=EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),-1)"
    for j, (label, val, fmt, src, prompt) in enumerate((
            ("Up to month", rep_default, "mmm yyyy", "mon_month", "Pick the last month to include. Usually last month."),
            ("Compare (months)", 3, "0", '"1,3,6,12"', "Recent months compared with the same number of months before them."),
            ("Forecast (months)", 3, "0", f'"{",".join(str(i) for i in range(1, MAX_H + 1))}"', "How far ahead to forecast."))):
        c = C(4 + j)
        T.put(ws, 1, c, label.upper(), f=T.font(7, True, T.MUTED), v="bottom", indent=1)
        cell = T.put(ws, 2, c, val, f=T.font(10, True, T.TXT), indent=1, fmt=fmt, h="left")
        cell.fill = T.fill(T.PILL)
        cell.border = S.Border(left=pill, right=pill, top=pill, bottom=pill)
        dv = DataValidation(type="list", formula1=src, allow_blank=False)
        dv.prompt, dv.showInputMessage, dv.showErrorMessage = prompt, True, True
        dv.add(cell.coordinate)
        ws.add_data_validation(dv)
    S.add_name(wb, "ov_rep", f"Overview!${L(C(4))}$2")
    for (r, k, label, sheet) in ((1, 10, "Trends  ›", "Trends"), (1, 11, "Analysis  ›", "Analysis"),
                                 (2, 10, "Guide  ›", "Guide"), (2, 11, "Settings  ›", "Settings")):
        jump(T.put(ws, r, C(k), label, f=T.font(9, True, T.ACCENT), h="right"), sheet)

    # ---- area cards
    for i, a in enumerate(AREAS):
        c1, c2 = C(2 * i), C(2 * i + 1)
        imp, wor, act, wat = (calc.area_count(i, w) for w in range(4))
        T.box(ws, 4, c1, 6, c2)
        T.put(ws, 4, c1, a["short"], c2=c2, f=T.font(9, True, T.MUTED), v="bottom", indent=1, shrink=True)
        big = T.put(ws, 5, c1, f'="▲ "&{imp}&"     ▼ "&{wor}', c2=c2, f=T.font(20, True, T.TXT, name=T.DISPLAY), indent=1)
        T.put(ws, 6, c1, f'=IF({act}+{wat}=0,"Nothing flagged","Act now "&{act}&"  ·  Watch "&{wat})', c2=c2,
              f=T.font(8, color=T.MUTED), v="top", indent=1, shrink=True)
        a_ = big.coordinate
        ws.conditional_formatting.add(a_, FormulaRule(formula=[f"{imp}>{wor}"], font=Font(name=T.DISPLAY, size=20, bold=True, color=T.GOOD)))
        ws.conditional_formatting.add(a_, FormulaRule(formula=[f"{wor}>{imp}"], font=Font(name=T.DISPLAY, size=20, bold=True, color=T.RED)))

    pick = lambda col, o: f"INDEX(an_{col},{o})"

    # ---- getting better / getting worse
    for kind, k0, title, tone in ((0, 0, "Getting better", T.GOOD), (1, 6, "Getting worse", T.RED)):
        T.box(ws, 8, C(k0), 14, C(k0 + 5), accent=tone)
        T.put(ws, 8, C(k0), title, c2=C(k0 + 5), f=T.font(11, True, tone), indent=1)
        for k, h in ((0, "METRIC"), (3, "AREA"), (4, '=IF(ct_on=1,"USUAL → LATEST","BEFORE → NOW")'), (5, '=IF(ct_on=1,"SIGN","CHANGE")')):
            T.put(ws, 9, C(k0 + k), h, f=T.font(7, True, T.MUTED), indent=1)
        for k in range(1, 6):
            r, o = 9 + k, calc.rank(kind, k)
            empty = "Nothing has improved by more than the threshold yet." if kind == 0 else "Nothing has got worse by more than the threshold."
            quiet = "No measure shows a real change for the " + ("better." if kind == 0 else "worse.")
            blank = f'IF(ct_on=1,"{quiet}","{empty}")' if k == 1 else '""'
            T.put(ws, r, C(k0), f'=IF({o}="",{blank},{pick("metric", o)})', c2=C(k0 + 2), f=T.font(10), indent=1, shrink=True)
            T.put(ws, r, C(k0 + 3), f'=IF({o}="","",{pick("area", o)})', f=T.font(9, color=T.MUTED), indent=1, shrink=True)
            T.put(ws, r, C(k0 + 4), f'=IF({o}="","",IF(ct_on=1,{pick("usual", o)}&" → "&IF(ISNUMBER({pick("now", o)}),TEXT({pick("now", o)},{pick("fmt", o)}),"–"),TEXT({pick("prev", o)},{pick("fmt", o)})&" → "&TEXT({pick("recent", o)},{pick("fmt", o)})))',
                  f=T.font(9), indent=1, shrink=True)
            T.put(ws, r, C(k0 + 5), f'=IF({o}="","",{pick("change_txt", o)})', f=T.font(10, True, tone), indent=1, shrink=True)

    # ---- areas to improve
    T.box(ws, 16, C(0), 23, C(11), accent=T.YEL)
    T.put(ws, 16, C(0), "Areas to improve", c2=C(5), f=T.font(11, True), indent=1)
    T.put(ws, 16, C(6), '="Ranked: Act now first, then Watch. Forecast = "&ov_horizon&" months ahead."', c2=C(11),
          f=T.font(8, italic=True, color=T.MUTED), h="right", indent=1)
    for k, h in ((0, "METRIC"), (2, "AREA"), (3, "STATUS"), (4, '=IF(ct_on=1,"NOW → LIKELY RANGE","NOW → FORECAST")'), (6, "SUGGESTED ACTION")):
        T.put(ws, 17, C(k), h, f=T.font(7, True, T.MUTED), indent=1)
    for k in range(1, 7):
        r, o = 17 + k, calc.rank(2, k)
        first = f'=IF({o}="","No area needs action right now.",{pick("metric", o)})' if k == 1 else f'=IF({o}="","",{pick("metric", o)})'
        T.put(ws, r, C(0), first, c2=C(1), f=T.font(10, True), indent=1, shrink=True)
        T.put(ws, r, C(2), f'=IF({o}="","",{pick("area", o)})', f=T.font(9, color=T.MUTED), indent=1, shrink=True)
        T.put(ws, r, C(3), f'=IF({o}="","",{pick("status", o)})', f=T.font(9, True), h="center")
        _status_colours(ws, f"{L(C(3))}{r}")
        T.put(ws, r, C(4), f'=IF({o}="","",IF(ISNUMBER({pick("now", o)}),TEXT({pick("now", o)},{pick("fmt", o)}),"–")&" → "&IF(ISNUMBER({pick("forecast", o)}),IF(ct_on=1,{pick("outlook", o)},TEXT({pick("forecast", o)},{pick("fmt", o)})),"–"))',
              c2=C(5), f=T.font(9), indent=1, shrink=True)
        T.put(ws, r, C(6), f'=IF({o}="","",{pick("action", o)})', c2=C(11), f=T.font(9), indent=1, shrink=True)

    # ---- trend explorer
    T.box(ws, 25, C(0), 42, C(7))
    T.put(ws, 25, C(0), "Trend and forecast: pick any metric  ›", c2=C(3), f=T.font(11, True), indent=1)
    sel = T.put(ws, 25, C(4), key_of(next(m for m in ms if m["f"]["header"] == HEADLINE["service"])), c2=C(7), f=T.font(10, True), indent=1)
    sel.fill = T.fill(T.PILL)
    dv = DataValidation(type="list", formula1="an_key", allow_blank=False)
    dv.prompt, dv.showInputMessage = "Pick a metric. Solid line = what happened. Thick dashed line = forecast. Shading = where it will probably land.", True
    dv.add(sel.coordinate)
    ws.add_data_validation(dv)
    c0 = calc.series("=ov_sel")
    ws.add_chart(calc.chart(c0, T.span_cm(0, 7) - 1.1, 8.6), f"{L(C(0))}26")
    for r in range(26, 43):              # fixed heights: the chart must end above its note in every program
        ws.row_dimensions[r].height = 15
    T.box(ws, 25, C(8), 42, C(11))
    T.put(ws, 25, C(8), "About this metric", c2=C(11), f=T.font(11, True), indent=1)
    facts = [("Better when", "=" + pick("better", "ov_sel"), None),
             ("Previous period avg", f'=IF(ISNUMBER({pick("prev", "ov_sel")}),TEXT({pick("prev", "ov_sel")},{pick("fmt", "ov_sel")}),"–")', None),
             ("Recent period avg", f'=IF(ISNUMBER({pick("recent", "ov_sel")}),TEXT({pick("recent", "ov_sel")},{pick("fmt", "ov_sel")}),"–")', None),
             ('=IF(ct_on=1,"Sign of change","Change")', f'=IF({pick("change_txt", "ov_sel")}="","–",{pick("change_txt", "ov_sel")})', None),
             ("Verdict", "=" + pick("verdict", "ov_sel"), None),
             ("Forecast", f'=IF(ISNUMBER({pick("forecast", "ov_sel")}),TEXT({pick("forecast", "ov_sel")},{pick("fmt", "ov_sel")})&" in "&ov_horizon&" mo","–")', None),
             ('=IF(ct_on=1,"Likely range","Outlook")', "=" + pick("outlook", "ov_sel"), None),
             ("Status", "=" + pick("status", "ov_sel"), "status")]
    for i, (label, f, kind) in enumerate(facts):
        r = 27 + 2 * i
        T.put(ws, r, C(8), label, c2=C(9), f=T.font(9, color=T.MUTED), indent=1)
        cell = T.put(ws, r, C(10), f, c2=C(11), f=T.font(10, True), indent=1, shrink=True)
        if kind:
            _status_colours(ws, cell.coordinate)
    T.put(ws, 43, C(0), f'=IF(ct_on=1,IF(INDEX(an_stock,ov_sel)=1,"",IF(INDEX(an_months,ov_sel)<{CC.NEED},"Under {CC.NEED} months: the grey line is the median. ","Grey lines: the average and the usual range. "))'
          '&INDEX(an_note,ov_sel)&IF(INDEX(an_note,ov_sel)="",""," ")&"Shading: where the figure should land about 8 times in 10. "&IF(INDEX(an_why,ov_sel)="","A guide, not a promise.","It is changing now, so the forecast is less sure."),"Previous = the "&ov_win&" months before the recent "&ov_win&". Forecast = straight line through the last "&set_trend_months&" months. A forecast is a guide, not a promise.")',
          c2=C(11), f=T.font(8, italic=True, color=T.MUTED), indent=1, shrink=True)
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_trends(wb, calc: Calc, ms: list[dict]) -> None:
    ws = wb.create_sheet("Trends", 1)
    C = T.col
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = T.ACCENT
    T.grid(ws, 42)
    T.paint(ws, 1, 1, 2, T.LAST_COL, T.CARD)
    T.put(ws, 1, C(0), "Trends and forecasts", c2=C(5), f=T.font(18, True, T.HEAD, name=T.DISPLAY), v="bottom")
    T.put(ws, 2, C(0), '="One headline measure per area, up to "&TEXT(ov_rep,"mmm yyyy")&". Solid line = what happened. Dashed line = forecast for the next "&ov_horizon&" months."&IF(ct_on=1," Shading = where it should land about 8 times in 10. Grey lines = the average and the usual range.","")',
          c2=C(11), f=T.font(9, color=T.MUTED), v="top", shrink=True)
    jump(T.put(ws, 1, C(11), "Overview  ›", f=T.font(9, True, T.ACCENT), h="right"), "Overview")
    ws.row_dimensions[1].height = ws.row_dimensions[2].height = 26
    W, H = T.span_cm(0, 3) - 1.1, 7.0
    for i, a in enumerate(AREAS):
        m = next(x for x in ms if x["area"] is a and x["f"]["header"] == HEADLINE[a["key"]])
        row, k = (4, 4 * i) if i < 3 else (22, 4 * (i - 3))
        T.box(ws, row, C(k), row + 17, C(k + 3))
        ws.row_dimensions[row].height = 24
        T.put(ws, row, C(k), f"{a['short']}: {m['f']['header']}", c2=C(k + 3), f=T.font(11, True), indent=1, shrink=True)
        ws.add_chart(calc.chart(calc.series(m["ord"]), W, H, legend=False), f"{L(C(k))}{row + 1}")
        o = m["ord"]
        T.put(ws, row + 16, C(k), f'=INDEX(an_verdict,{o})&IF(ct_on=1,"  ·  likely range "&INDEX(an_outlook,{o}),"  ·  outlook "&LOWER(INDEX(an_outlook,{o})))', c2=C(k + 3),
              f=T.font(9, True, T.MUTED), indent=1, shrink=True)
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_guide(wb) -> None:
    ws = wb.create_sheet("Guide")
    light_band(ws, f"How to use: {TITLE}", "Short, plain steps. Nothing here needs any Excel skills.", 3)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 4, 110
    logs = ", ".join(sheet_of(s, t, True) for s in SPECS.values() for t in s["tables"])
    lines = [
        ("h", "Everyday use"),
        ("1", f"Type one row per record on the log sheets ({logs}). Use the drop-downs. Never type in grey columns."),
        ("2", "Once a month, type the core numbers on the Service Figures sheet (waiting list, average wait and so on)."),
        ("3", "Open the Overview. Pick 'Up to month' (usually last month). Everything updates on its own."),
        ("h", "Reading the Overview"),
        ("-", "Area cards: ▲ = measures that really got better, ▼ = measures that really got worse."),
        ("-", "Getting better / Getting worse: the clearest changes first."),
        ("-", "Status: Act now = real change for the worse, still showing in the latest month. Watch = real change for the worse in the last three months, but not in the latest. "
              "Improving = real change for the better. Steady = no real change. That does NOT mean the figure is good. Changed = a volume measure, such as referrals, is higher or lower than usual. "
              "Too early to say = fewer than 15 months of figures. No data = no figure in the last three months."),
        ("-", "Areas to improve: measures flagged Act now or Watch, with a suggested action. Rewrite the actions on the Analysis sheet (column O) to suit your team."),
        ("-", "Trend and forecast: pick any measure. Solid line = what happened. Grey lines = the average and the usual range. Dashed line with shading = the forecast and its range."),
        ("h", "What counts as a real change"),
        ("-", "Figures go up and down every month by chance. The usual range (the grey dashed lines) is worked out from how much a measure normally moves between one month and the next."),
        ("-", "Four signs show a real change: a month outside the usual range; 7 or more months in a row on one side of the average; six months in a row rising or falling; "
              "two of three months close to the same edge. If signs point both ways, the one for the worse decides."),
        ("-", "Even with no real change, about 2 months in 100 show a sign. Status looks at the last three months, so about 4 measures in 100 are flagged by chance."),
        ("-", "The newest month can still move while records are being finished, for example when letters are sent later."),
        ("-", "Up to the last 24 finished months are used. A month that has not ended is left out."),
        ("-", "The waiting list is judged on how much it changes each month, not on its size, because a list drifts by nature. Average wait also carries over from month to month, so read its signs with care."),
        ("-", "Limits restart from (Analysis sheet): type a date only when you KNOW something really changed, such as a new system or a new clinic. Months before it are left out of that measure's average and limits."),
        ("-", "The method is NHS England's 'Making Data Count'. To go back to the older method, set 'Judge change by' to Period comparison in Settings. It compares recent months with the months before "
              "('Compare (months)' on the Overview), and it often calls chance a change."),
        ("h", "How the forecast works"),
        ("-", "Control chart: the forecast is the average of recent months (Settings: 'Months used for the trend'). The waiting list uses its last size plus its average monthly change. Average wait uses its last figure. It needs at least 6 months of figures."),
        ("-", "The shaded range should hold the real figure about 8 times in 10. It cannot know about changes you are planning, or a busy season, and it is less sure while a figure is changing. Treat it as a guide."),
        ("-", "Period comparison: a straight line through the last few months, carried forward. It needs at least 3 months. Changes smaller than 'Ignore changes smaller than' count as Flat or Steady."),
        ("h", "Moving from the separate tracker files"),
        ("-", "Ask whoever maintains this tool to run:  python -m clinic_manager.trackers single NEW.xlsx OLD1.xlsx OLD2.xlsx ..."),
        ("-", "Give it any of the separate tracker files, a Service Impact file (for the core figures) or an older copy of this workbook. From an older copy of this workbook, your settings, drop-down lists, suggested actions and restart dates come too. From the separate files only the records come: check Settings afterwards."),
        ("h", "Information governance and file safety"),
        ("-", "This is an analysis aid, not your booking system or official waiting-list record. Compare it with your main system regularly."),
        ("-", "This is a plain .xlsx file. It contains no macros, scripts, add-ins, external links, data connections or embedded objects."),
        ("-", "Use pseudonymised patient references only. Do not type names, addresses, phone numbers, dates of birth or national health ID numbers."),
        ("-", "Free-text boxes: record facts only. Keep clinical detail in the clinical record, not here."),
        ("-", "Save and share only on your organisation-approved, access-controlled storage. Follow your local information governance policy and records retention schedule."),
    ]
    r = 4
    for k, text in lines:
        if k == "h":
            r += 1
            ws.cell(r, 1, text).font = T.font(11, True, "003087")
            r += 1
            continue
        ws.cell(r, 1, k).font = T.font(10, True, INPUT_HEAD)
        ws.cell(r, 1).alignment = S.align("center", v="top")
        c = ws.cell(r, 2, text)
        c.font, c.alignment = T.font(10), S.align(wrap=True, v="top")
        ws.row_dimensions[r].height = 15 * (1 + len(text) // 105)
        r += 1
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = T.GREY


# ============================================================ public API
def _add_months(d: date, n: int) -> date:
    y, m = divmod(d.month - 1 + n, 12)
    return date(d.year + y, m + 1, 1)


def _first_month(data: dict, service: list[list]) -> date:
    dates = [r["date"] for tables in data.values() for rows in tables.values() for r in rows if isinstance(r.get("date"), date)]
    dates += [r[0] for r in service if r and isinstance(r[0], date)]
    if not dates:
        return date(date.today().year - 1, 1, 1)
    d = min(dates)
    return date(d.year, d.month, 1)


def build_single(out_path, data: dict[str, dict[str, list[dict]]] | None = None, service: list[list] | None = None, *,
                 first_month: date | None = None, report_month: date | None = None, demo: bool = False, kept: dict | None = None) -> Path:
    """data: {tracker key: {table name: rows}} (as trackers.demo.generate returns). service: [[month, *SERVICE figures]].
    kept: what read_kept() found in an older copy of this workbook (settings, lists, restart dates, rewritten actions)."""
    data, service = data or {}, service or []
    kept = kept or {}
    first = first_month or kept.get("first_month") or _first_month(data, service)
    if any(not 0 <= (r[0].year - first.year) * 12 + r[0].month - first.month < MONTHS_N for r in service if r and isinstance(r[0], date)):
        first = _first_month(data, service)           # the old first month would push typed figures off the sheet
    ms = metrics()
    wb = Workbook()
    T.default_font(wb)
    wb.remove(wb.active)
    build_settings(wb, first)
    _apply_kept(wb, kept)
    for spec in SPECS.values():
        for t in spec["tables"]:
            build_log(wb, spec, t, data.get(spec["key"], {}).get(t["name"], []), single=True)
    from .extras import build_match
    build_match(wb, SPECS["cancellations"])
    build_service_sheet(wb, service, first)
    build_monthly(wb, ms)
    build_analysis(wb, ms, build_control(wb, ms), kept.get("restart"), kept.get("actions"))
    calc = Calc(wb, ms)
    build_overview(wb, calc, ms, report_month)
    for cell, v in kept.get("overview", {}).items():
        wb["Overview"][cell] = v
    build_trends(wb, calc, ms)
    build_guide(wb)
    logs = [sheet_of(s, t, True) for s in SPECS.values() for t in s["tables"]]
    order = ["Overview", "Trends"] + logs + ["Match Finder", "Service Figures", "Monthly", "Analysis", CONTROL_SHEET, "Settings", "Guide", "Calc"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Overview"
    if demo:
        wb["Overview"]["B3"] = "Demo data: every figure is fictional."
        wb["Overview"]["B3"].font = T.font(8, italic=True, color=T.RED)
    wb.properties.title = TITLE
    wb.properties.creator = "clinic-efficiency-manager"
    wb.calculation.fullCalcOnLoad = True
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def _read_service(ws) -> list[list]:
    rows = []
    for r in range(FIRST_ROW, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 2 + len(SERVICE["feed"]))]
        if isinstance(vals[0], datetime):
            vals[0] = vals[0].date()
        if isinstance(vals[0], date) and any(v not in (None, "") for v in vals[1:]):
            rows.append(vals)
    return rows


def _named_cell(wb, name: str):
    """The single cell a defined name points at, or None."""
    d = wb.defined_names.get(name)
    if d is None or not re.fullmatch(r"'?[^'!]+'?!\$[A-Z]+\$\d+", d.attr_text or ""):
        return None
    sheet, ref = d.attr_text.rsplit("!", 1)
    sheet = sheet.strip("'")
    return wb[sheet][ref.replace("$", "")] if sheet in wb.sheetnames else None


def _find_row(ws, wanted: set[str], rows: int = 40) -> tuple[int, dict[str, int]]:
    """The heading row, found by its text because rows may have been inserted above it: (row, {heading: column}). Row 0 = not found."""
    best, heads = 0, {}
    for r in range(1, rows + 1):
        here = {str(v).strip(): c for c in range(1, ws.max_column + 1) if (v := ws.cell(r, c).value) not in (None, "")}
        if len(wanted & here.keys()) > len(wanted & heads.keys()):
            best, heads = r, here
    return best, heads


LIST_ROOM = 77                # rows for each drop-down list on Settings


def read_kept(path) -> dict:
    """Everything a user can change in an older copy of this workbook, apart from the records and the service figures.

    Headings are found by their text and settings by their name. "notes" lists, in plain words, what was not copied as it stood.
    A formula becomes its last saved result, because the cells it points at may have moved.
    """
    wb = load_workbook(path, data_only=False)
    if wb.properties.title != TITLE:
        return {}
    saved, notes = load_workbook(path, data_only=True), []

    def read(cell, what):
        """(True, value), or (False, None) when there is nothing that can be copied."""
        v = cell.value
        if cell.data_type == "f":
            v = saved[cell.parent.title][cell.coordinate].value
            if v is None or saved[cell.parent.title][cell.coordinate].data_type == "e":
                notes.append(f"{what} held a formula with no usable saved result, so it was NOT copied. Check it.")
                return False, None
            notes.append(f"{what} held a formula. Its saved result was copied: {v:%d/%m/%Y}." if isinstance(v, datetime)
                         else f"{what} held a formula. Its saved result was copied: {v}.")
        elif cell.data_type == "e":
            notes.append(f"{what} held an error ({v}), so it was NOT copied. Check it.")
            return False, None
        return True, v.date() if isinstance(v, datetime) else v

    out = {"settings": {}, "lists": {}, "restart": {}, "actions": {}, "overview": {}, "notes": notes}
    for n in (n for n in wb.defined_names if n.startswith("set_")):
        cell = _named_cell(wb, n)
        if cell is None:
            notes.append(f"The setting {n[4:]} could not be found, so the new file uses the standard value.")
            continue
        ok, v = read(cell, f"Settings, '{cell.parent.cell(cell.row, 1).value}'")
        if ok and n == "set_first_month":
            if isinstance(v, date):
                out["first_month"] = v.replace(day=1)
        elif ok:
            out["settings"][n] = v

    ws = wb["Settings"]
    names = {n[5:] for n in wb.defined_names if n.startswith("list_")}
    top, heads = _find_row(ws, names)
    for name in sorted(names):
        if name not in heads:
            notes.append(f"The drop-down list '{name}' was not found under its heading, so the new file uses the standard list.")
            continue
        values = []
        for r in range(top + 1, ws.max_row + 1):
            if ws.cell(r, heads[name]).value not in (None, ""):
                ok, v = read(ws.cell(r, heads[name]), f"Settings, list '{name}', row {r}")
                if ok:
                    values.append(v)
        if len(values) > LIST_ROOM:
            notes.append(f"The list '{name}' has room for {LIST_ROOM} values. NOT copied: " + ", ".join(map(str, values[LIST_ROOM:])) + ".")
        if values:
            out["lists"][name] = values[:LIST_ROOM]

    ws, standard = wb["Analysis"], {key_of(m): m["action"] for m in metrics()}
    top, heads = _find_row(ws, {"Key", "Suggested action"})
    if not {"Key", "Suggested action"} <= heads.keys():
        notes.append("The headings on the Analysis sheet were not found, so suggested actions and restart dates were NOT copied.")
    else:
        for r in range(top + 1, ws.max_row + 1):
            key = ws.cell(r, heads["Key"]).value
            if key not in standard:
                continue
            ok, action = read(ws.cell(r, heads["Suggested action"]), f"Analysis, suggested action for '{key}'")
            if ok and (action or "") != standard[key]:
                out["actions"][key] = action or ""
            if "Limits restart from" in heads:
                ok, when = read(ws.cell(r, heads["Limits restart from"]), f"Analysis, 'Limits restart from' for '{key}'")
                if ok and isinstance(when, date):
                    out["restart"][key] = when
                elif ok and when not in (None, ""):
                    notes.append(f"Analysis, 'Limits restart from' for '{key}' is not a date ({when}), so it was NOT copied.")

    ov, top = wb["Overview"], getattr(_named_cell(wb, "ov_rep"), "row", 2)
    for k, allowed in ((5, (1, 3, 6, 12)), (6, range(1, MAX_H + 1))):      # Compare (months), Forecast (months)
        v = ov.cell(top, T.col(k)).value
        if str(v).isdigit() and int(v) in allowed:
            out["overview"][f"{L(T.col(k))}2"] = int(v)
    return out


def _apply_kept(wb, kept: dict) -> None:
    for name, v in kept.get("settings", {}).items():
        cell = _named_cell(wb, name)
        if cell is not None:                          # a setting that no longer exists is left behind
            S.put_value(cell, v)
    ws = wb["Settings"]
    heads = {str(ws.cell(3, c).value): c for c in range(LIST_COL0, ws.max_column + 1) if ws.cell(3, c).value}
    for name, values in kept.get("lists", {}).items():
        if name in heads:
            for i in range(LIST_ROOM):
                cell = ws.cell(4 + i, heads[name])
                S.put_value(cell, values[i] if i < len(values) else None)
                cell.font = T.font(10)


def gather(paths: list[Path]) -> tuple[dict, list[list]]:
    """Collect records from old files: separate trackers, a Service Impact file (core figures) or an older single workbook.
    Each tracker may come from one file only, so nothing is counted twice."""
    by_title = {s["title"]: s for s in SPECS.values()}
    data: dict[str, dict] = {}
    service: list[list] = []
    seen: dict[str, Path] = {}

    def claim(what: str, p: Path) -> None:
        if what in seen:
            raise ValueError(f"{what} records found in both {seen[what].name} and {p.name}; pass only one of them")
        seen[what] = p

    for p in map(Path, paths):
        wb = load_workbook(p, data_only=False)
        title = wb.properties.title
        if title == TITLE:
            for key, spec in SPECS.items():
                claim(spec["short"], p)
                data[key] = read_rows(p, spec, single=True, wb=wb)
            claim("Service figures", p)
            service = _read_service(wb["Service Figures"])
        elif title in by_title:
            spec = by_title[title]
            claim(spec["short"], p)
            data[spec["key"]] = read_rows(p, spec, wb=wb)
        elif title == "Service Impact Tracker":
            claim("Service figures", p)
            service = _read_service(wb["Feed Service"])
        else:
            raise ValueError(f"{p.name}: not a tracker file this tool made (title {title!r})")
    return data, service
