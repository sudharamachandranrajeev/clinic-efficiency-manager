"""Single workbook: every tracker in one file, with live monthly figures, comparisons, forecasts and areas to improve.

Sheets: Overview | Trends | one log per tracker | Match Finder | Service Figures | Monthly | Analysis | Settings | Guide | Calc

Nothing is pasted between files. Monthly reads the logs directly (the same monthly formulas each tracker's Feed
sheet uses), Analysis compares two periods and fits a straight-line trend, Overview ranks the results.
Functions are limited to ones Excel 2019+ and LibreOffice both calculate (no dynamic arrays).
"""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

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
STATUSES = ("Act now", "Watch", "On track", "Improving", "No data")

AREAS = [SERVICE] + list(SPECS.values())
HEADLINE = {"service": "Avg wait (weeks)", "discharge": "Resolved or improved %", "workqueue": "Avg days to action",
            "requests": "Actioned on time %", "messages": "Resolved %", "cancellations": "Refill rate %"}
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


# Analysis column letters (one row per metric)
AN = dict(area="A", metric="B", key="C", better="D", prev="E", recent="F", change="G", change_pct="H", verdict="I",
          slope="J", forecast="K", fc_pct="L", outlook="M", status="N", action="O", dir="P", score="Q", k_better="R",
          k_worse="S", k_improve="T", intercept="U", fmt="V", change_txt="W", now="X", pct="Y")


def an(col: str, ms: list[dict]) -> str:
    """Absolute range of one Analysis column over all metric rows."""
    c = AN[col]
    return f"Analysis!${c}${FIRST_ROW}:${c}${FIRST_ROW + len(ms) - 1}"


def build_analysis(wb, ms: list[dict]) -> None:
    ws = wb.create_sheet("Analysis")
    light_band(ws, "Analysis: what changed, where it is heading, what to do",
               "Previous vs recent period (set on the Overview), a straight-line trend and a forecast. You can rewrite the Suggested action text.", 15)
    heads = {"area": "Area", "metric": "Metric", "key": "Key", "better": "Better when", "prev": "Previous avg", "recent": "Recent avg",
             "change": "Change", "change_pct": "Change %", "verdict": "Verdict", "slope": "Trend per month", "forecast": "Forecast",
             "fc_pct": "Forecast vs recent", "outlook": "Outlook", "status": "Status", "action": "Suggested action", "dir": "Dir",
             "score": "Score", "k_better": "Key better", "k_worse": "Key worse", "k_improve": "Key improve", "intercept": "Intercept",
             "fmt": "Format", "change_txt": "Change text", "now": "Latest month", "pct": "Is %"}
    widths = {"area": 13, "metric": 26, "key": 30, "better": 8, "action": 70, "verdict": 10, "outlook": 12, "status": 10}
    hidden = {"key", "dir", "score", "k_better", "k_worse", "k_improve", "intercept", "fmt", "change_txt", "pct"}
    for k, c in AN.items():
        h = ws[f"{c}{HEADER_ROW}"]
        h.value = heads[k]
        h.font, h.fill, h.alignment = T.font(9, True, S.WHITE), S.fill(INPUT_HEAD if k == "action" else CALC_HEAD), S.align("center", wrap=True)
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
        clamp = (lambda v: f"MAX(0,MIN(1,{v}))") if m["pct"] else (lambda v: f"MAX(0,{v})")
        vals = {
            "area": m["area"]["short"], "metric": m["f"]["header"], "key": key_of(m),
            "better": {1: "Up", -1: "Down"}.get(m["dir"], "–"),
            "prev": f'=IFERROR(AVERAGEIFS({rng},mon_month,">"&EDATE(ov_rep,-2*ov_win),mon_month,"<="&EDATE(ov_rep,-ov_win)),"")',
            "recent": f'=IFERROR(AVERAGEIFS({rng},mon_month,">"&EDATE(ov_rep,-ov_win),mon_month,"<="&ov_rep),"")',
            "change": f'=IF(AND(ISNUMBER({c["prev"]}),ISNUMBER({c["recent"]})),{c["recent"]}-{c["prev"]},"")',
            "change_pct": f'=IF(NOT(ISNUMBER({c["change"]})),"",IF({c["prev"]}=0,IF({c["recent"]}=0,0,SIGN({c["recent"]})),{c["change"]}/ABS({c["prev"]})))',
            "verdict": f'=IF(NOT(ISNUMBER({c["change_pct"]})),"No data",IF({c["dir"]}=0,"Tracked",IF({c["score"]}>set_flat,"Improved",IF({c["score"]}<-set_flat,"Worse","Flat"))))',
            "slope": f'=IF(ov_idx=0,"",IF(COUNT({y})<3,"",SLOPE({y},{x})))',
            "intercept": f'=IF(ISNUMBER({c["slope"]}),INTERCEPT({y},{x}),"")',
            "forecast": f'=IF(ISNUMBER({c["slope"]}),{clamp(c["intercept"] + "+" + c["slope"] + "*(ov_idx+ov_horizon)")},"")',
            "fc_pct": f'=IF(AND(ISNUMBER({c["forecast"]}),ISNUMBER({c["recent"]})),IF({c["recent"]}=0,IF({c["forecast"]}=0,0,1),({c["forecast"]}-{c["recent"]})/ABS({c["recent"]})),"")',
            "outlook": f'=IF(NOT(ISNUMBER({c["fc_pct"]})),"Not enough data",IF({c["dir"]}=0,"Tracked",IF({c["fc_pct"]}*{c["dir"]}>set_flat,"Improving",IF({c["fc_pct"]}*{c["dir"]}<-set_flat,"Worsening","Steady"))))',
            "status": status_formula(c["verdict"], c["outlook"]),
            "action": m["action"],
            "dir": m["dir"],
            "score": f'=IF(ISNUMBER({c["change_pct"]}),{c["change_pct"]}*{c["dir"]},"")',
            "k_better": f'=IF({c["verdict"]}="Improved",{c["score"]}+ROW()/1E9,-9)',
            "k_worse": f'=IF({c["verdict"]}="Worse",-{c["score"]}+ROW()/1E9,-9)',
            "k_improve": (f'=IF({c["status"]}="Act now",20,IF({c["status"]}="Watch",10,-9))'
                          f'+IF(OR({c["status"]}="Act now",{c["status"]}="Watch"),MIN(9,MAX(0,-N({c["score"]}))+MAX(0,-{c["dir"]}*N({c["fc_pct"]})))+ROW()/1E9,0)'),
            "fmt": m["fmt"],
            "change_txt": f'=IF(NOT(ISNUMBER({c["change"]})),"",IF({c["pct"]}=1,TEXT({c["change"]}*100,"+0.0;-0.0;0.0")&" pts",TEXT({c["change_pct"]},"+0%;-0%;0%")))',
            "now": f'=IF(ov_idx=0,"",IF(ISNUMBER(INDEX({rng},ov_idx)),INDEX({rng},ov_idx),""))',
            "pct": int(m["pct"]),
        }
        for k, v in vals.items():
            cell = ws[c[k]]
            cell.value = v
            cell.font = T.font(10, k == "metric")
            if k in ("prev", "recent", "change", "forecast", "now", "slope"):
                cell.number_format = m["fmt"] if k != "slope" else ("+0.0%;-0.0%;0.0%" if m["pct"] else "+0.00;-0.00;0.00")
            elif k in ("change_pct", "fc_pct"):
                cell.number_format = "+0%;-0%;0%"
            if k == "action":
                cell.alignment = S.align(wrap=False)
    last = FIRST_ROW + len(ms) - 1
    for col, tones in (("verdict", {"Improved": "good", "Worse": "bad", "Flat": "info"}),
                       ("outlook", {"Improving": "good", "Worsening": "bad", "Steady": "info"}),
                       ("status", {"Improving": "good", "Act now": "bad", "Watch": "watch", "On track": "info"})):
        rng_ = f"{AN[col]}{FIRST_ROW}:{AN[col]}{last}"
        for val, tone in tones.items():
            bg, fg = S.STATUS[tone]
            ws.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=[f'"{val}"'], fill=S.fill(bg), font=Font(name=T.FONT, bold=True, color=fg)))
    for k in AN:
        S.add_name(wb, f"an_{k}", an(k, ms))
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = INPUT_HEAD


def build_settings(wb, first: date) -> None:
    ws = wb.create_sheet("Settings")
    light_band(ws, "Settings and lists", "Edit the drop-down lists and targets here. Changes flow through the whole workbook.", 12)
    for a_, t in (("A3", "Setting"), ("B3", "Value"), ("C3", "What it does")):
        ws[a_] = t
        ws[a_].font, ws[a_].fill = T.font(9, True, S.WHITE), S.fill(CALC_HEAD)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 44, 11, 3
    rows = [("first_month", "First month on the Monthly sheet", first, f"Monthly shows {MONTHS_N} months from here. Type the 1st of a month."),
            ("trend_months", "Months used for the trend and forecast", 6, "The forecast is a straight line through this many recent months (3 to 12)."),
            ("flat", "Ignore changes smaller than", 0.05, "Changes under this size count as Flat or Steady, not better or worse.")]
    for spec in SPECS.values():
        rows += [(f"{spec['prefix']}_{n}", f"{spec['short']}: {label}", d, h) for n, label, d, h in spec["settings"]]
    write_settings(wb, ws, rows, 4)
    ws["B6"].number_format = "0%"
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
    BLOCK_W, BLOCK_ROW = 6, 12

    def __init__(self, wb, ms: list[dict]):
        self.ws = ws = wb.create_sheet("Calc")
        self.ms = ms
        ws["A1"] = "Helper cells for the Overview and Trends. Do not edit."
        for r, (label, name, f) in enumerate((
                ("Chosen month row", "ov_idx", "=IFERROR(MATCH(ov_rep,mon_month,0),0)"),
                ("Compare months", "ov_win", "=MAX(1,MIN(12,0+Overview!$%s$2))" % L(T.col(5))),
                ("Forecast months", "ov_horizon", f"=MAX(1,MIN({MAX_H},0+Overview!${L(T.col(6))}$2))"),
                ("Explorer metric", "ov_sel", "=IFERROR(MATCH(Overview!$%s$25,an_key,0),1)" % L(T.col(4)))), start=3):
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
        """Actual + forecast series for one metric. Returns the block's first column."""
        ws, c0 = self.ws, 1 + len(self.blocks) * self.BLOCK_W
        self.blocks.append(c0)
        ws.cell(self.BLOCK_ROW - 1, c0, "Metric no.")
        ws.cell(self.BLOCK_ROW - 1, c0 + 1, ord_expr)
        for j, h in enumerate(["k", "Month", "Row", "Actual", "Forecast"]):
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
            ws[ac] = (f"=IF(OR(ov_idx=0,{ic}<1,{ic}>{MONTHS_N},{k}>{back}),NA(),"
                      f"IF(ISNUMBER(INDEX(mon_data,{ic},{o})),INDEX(mon_data,{ic},{o}),NA()))")
            fc = f"MAX(0,{pick('intercept')}+{pick('slope')}*{ic})"
            fc = f"IF({pick('pct')}=1,MIN(1,{fc}),{fc})"
            if k < back:
                ws.cell(r, c0 + 4, "=NA()")
            elif k == back:
                ws.cell(r, c0 + 4, f"={ac}")
            else:
                ws.cell(r, c0 + 4, f"=IF(AND({k - back}<=ov_horizon,ISNUMBER({pick('slope')})),{fc},NA())")
        return c0

    def chart(self, c0: int, width: float, height: float) -> LineChart:
        ch = LineChart()
        ch.add_data(Reference(self.ws, min_col=c0 + 3, max_col=c0 + 4, min_row=self.BLOCK_ROW, max_row=self.BLOCK_ROW + SERIES_N), titles_from_data=True)
        ch.set_categories(Reference(self.ws, min_col=c0 + 1, min_row=self.BLOCK_ROW + 1, max_row=self.BLOCK_ROW + SERIES_N))
        for s, colour, dash in zip(ch.series, (T.ACCENT, "AE2573"), (None, "dash")):
            s.graphicalProperties.line.solidFill = colour
            s.graphicalProperties.line.width = 28575
            if dash:
                s.graphicalProperties.line.dashStyle = dash
            s.smooth = False
            s.marker.symbol = "none"
        T.style_chart(ch)
        ch.width, ch.height = width, height
        return ch


def _status_colours(ws, ref: str) -> None:
    for val, tone in (("Act now", "red"), ("Watch", "amber"), ("Improving", "green"), ("On track", "blue")):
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
            ("Forecast (months)", 3, "0", f'"{",".join(str(i) for i in range(1, MAX_H + 1))}"', "How far ahead to project the trend."))):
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
        for k, h in ((0, "METRIC"), (3, "AREA"), (4, "BEFORE → NOW"), (5, "CHANGE")):
            T.put(ws, 9, C(k0 + k), h, f=T.font(7, True, T.MUTED), indent=1)
        for k in range(1, 6):
            r, o = 9 + k, calc.rank(kind, k)
            empty = "Nothing has improved by more than the threshold yet." if kind == 0 else "Nothing has got worse by more than the threshold."
            blank = f'"{empty}"' if k == 1 else '""'
            T.put(ws, r, C(k0), f'=IF({o}="",{blank},{pick("metric", o)})', c2=C(k0 + 2), f=T.font(10), indent=1, shrink=True)
            T.put(ws, r, C(k0 + 3), f'=IF({o}="","",{pick("area", o)})', f=T.font(9, color=T.MUTED), indent=1, shrink=True)
            T.put(ws, r, C(k0 + 4), f'=IF({o}="","",TEXT({pick("prev", o)},{pick("fmt", o)})&" → "&TEXT({pick("recent", o)},{pick("fmt", o)}))',
                  f=T.font(9), indent=1, shrink=True)
            T.put(ws, r, C(k0 + 5), f'=IF({o}="","",{pick("change_txt", o)})', f=T.font(10, True, tone), indent=1, shrink=True)

    # ---- areas to improve
    T.box(ws, 16, C(0), 23, C(11), accent=T.YEL)
    T.put(ws, 16, C(0), "Areas to improve", c2=C(5), f=T.font(11, True), indent=1)
    T.put(ws, 16, C(6), '="Ranked: Act now first, then Watch. Forecast = "&ov_horizon&" months ahead."', c2=C(11),
          f=T.font(8, italic=True, color=T.MUTED), h="right", indent=1)
    for k, h in ((0, "METRIC"), (2, "AREA"), (3, "STATUS"), (4, "NOW → FORECAST"), (6, "SUGGESTED ACTION")):
        T.put(ws, 17, C(k), h, f=T.font(7, True, T.MUTED), indent=1)
    for k in range(1, 7):
        r, o = 17 + k, calc.rank(2, k)
        first = f'=IF({o}="","No area needs action right now.",{pick("metric", o)})' if k == 1 else f'=IF({o}="","",{pick("metric", o)})'
        T.put(ws, r, C(0), first, c2=C(1), f=T.font(10, True), indent=1, shrink=True)
        T.put(ws, r, C(2), f'=IF({o}="","",{pick("area", o)})', f=T.font(9, color=T.MUTED), indent=1, shrink=True)
        T.put(ws, r, C(3), f'=IF({o}="","",{pick("status", o)})', f=T.font(9, True), h="center")
        _status_colours(ws, f"{L(C(3))}{r}")
        T.put(ws, r, C(4), f'=IF({o}="","",IF(ISNUMBER({pick("now", o)}),TEXT({pick("now", o)},{pick("fmt", o)}),"–")&" → "&IF(ISNUMBER({pick("forecast", o)}),TEXT({pick("forecast", o)},{pick("fmt", o)}),"–"))',
              c2=C(5), f=T.font(9), indent=1, shrink=True)
        T.put(ws, r, C(6), f'=IF({o}="","",{pick("action", o)})', c2=C(11), f=T.font(9), indent=1, shrink=True)

    # ---- trend explorer
    T.box(ws, 25, C(0), 42, C(7))
    T.put(ws, 25, C(0), "Trend and forecast: pick any metric  ›", c2=C(3), f=T.font(11, True), indent=1)
    sel = T.put(ws, 25, C(4), key_of(next(m for m in ms if m["f"]["header"] == HEADLINE["service"])), c2=C(7), f=T.font(10, True), indent=1)
    sel.fill = T.fill(T.PILL)
    dv = DataValidation(type="list", formula1="an_key", allow_blank=False)
    dv.prompt, dv.showInputMessage = "Pick a metric. Solid line = what happened. Dashed line = forecast.", True
    dv.add(sel.coordinate)
    ws.add_data_validation(dv)
    c0 = calc.series("=ov_sel")
    ws.add_chart(calc.chart(c0, T.span_cm(0, 7) - 1.1, 8.6), f"{L(C(0))}26")
    T.box(ws, 25, C(8), 42, C(11))
    T.put(ws, 25, C(8), "About this metric", c2=C(11), f=T.font(11, True), indent=1)
    facts = [("Better when", "=" + pick("better", "ov_sel"), None),
             ("Previous period avg", f'=IF(ISNUMBER({pick("prev", "ov_sel")}),TEXT({pick("prev", "ov_sel")},{pick("fmt", "ov_sel")}),"–")', None),
             ("Recent period avg", f'=IF(ISNUMBER({pick("recent", "ov_sel")}),TEXT({pick("recent", "ov_sel")},{pick("fmt", "ov_sel")}),"–")', None),
             ("Change", f'=IF({pick("change_txt", "ov_sel")}="","–",{pick("change_txt", "ov_sel")})', None),
             ("Verdict", "=" + pick("verdict", "ov_sel"), None),
             ("Forecast", f'=IF(ISNUMBER({pick("forecast", "ov_sel")}),TEXT({pick("forecast", "ov_sel")},{pick("fmt", "ov_sel")})&" in "&ov_horizon&" mo","–")', None),
             ("Outlook", "=" + pick("outlook", "ov_sel"), None),
             ("Status", "=" + pick("status", "ov_sel"), "status")]
    for i, (label, f, kind) in enumerate(facts):
        r = 27 + 2 * i
        T.put(ws, r, C(8), label, c2=C(9), f=T.font(9, color=T.MUTED), indent=1)
        cell = T.put(ws, r, C(10), f, c2=C(11), f=T.font(10, True), indent=1, shrink=True)
        if kind:
            _status_colours(ws, cell.coordinate)
    T.put(ws, 43, C(0), '="Previous = the "&ov_win&" months before the recent "&ov_win&". Forecast = straight line through the last "&set_trend_months&" months. A forecast is a guide, not a promise."',
          c2=C(11), f=T.font(8, italic=True, color=T.MUTED), indent=1)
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
    T.put(ws, 2, C(0), '="One headline measure per area, up to "&TEXT(ov_rep,"mmm yyyy")&". Dashed line = forecast for the next "&ov_horizon&" months."',
          c2=C(9), f=T.font(9, color=T.MUTED), v="top")
    jump(T.put(ws, 1, C(11), "Overview  ›", f=T.font(9, True, T.ACCENT), h="right"), "Overview")
    ws.row_dimensions[1].height = ws.row_dimensions[2].height = 26
    W, H = T.span_cm(0, 3) - 1.1, 7.0
    for i, a in enumerate(AREAS):
        m = next(x for x in ms if x["area"] is a and x["f"]["header"] == HEADLINE[a["key"]])
        row, k = (4, 4 * i) if i < 3 else (22, 4 * (i - 3))
        T.box(ws, row, C(k), row + 17, C(k + 3))
        ws.row_dimensions[row].height = 24
        T.put(ws, row, C(k), f"{a['short']}: {m['f']['header']}", c2=C(k + 3), f=T.font(11, True), indent=1, shrink=True)
        ws.add_chart(calc.chart(calc.series(m["ord"]), W, H), f"{L(C(k))}{row + 1}")
        o = m["ord"]
        T.put(ws, row + 16, C(k), f'=INDEX(an_verdict,{o})&"  ·  outlook "&LOWER(INDEX(an_outlook,{o}))', c2=C(k + 3),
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
        ("-", "Area cards: ▲ = measures that got better, ▼ = measures that got worse, comparing the recent months with the months before."),
        ("-", "Getting better / Getting worse: the biggest changes, largest first."),
        ("-", "Status: Act now = got worse and still heading the wrong way. Watch = one of the two. Improving = got better and not forecast to slip. "
              "On track = no meaningful change. No data = not enough figures yet."),
        ("-", "Areas to improve: measures flagged Act now or Watch, with a suggested action. Rewrite the actions on the Analysis sheet (column O) to suit your team."),
        ("-", "Trend and forecast: pick any measure. Solid line = what happened. Dashed line = where a straight-line trend would take it."),
        ("-", "'Compare (months)' sets how many recent months are compared with the same number before them. 'Forecast (months)' sets how far ahead to project."),
        ("h", "How the forecast works"),
        ("-", "A straight line is fitted through the last few months (Settings: 'Months used for the trend'), then carried forward."),
        ("-", "It needs at least 3 months of figures. It cannot know about changes you are planning, so treat it as a guide."),
        ("-", "Changes smaller than the 'Ignore changes smaller than' setting count as Flat or Steady."),
        ("h", "Moving from the separate tracker files"),
        ("-", "Ask whoever maintains this tool to run:  python -m clinic_manager.trackers single NEW.xlsx OLD1.xlsx OLD2.xlsx ..."),
        ("-", "Give it any of the separate tracker files, a Service Impact file (for the core figures) or an older copy of this workbook. Drop-down lists and settings are not carried across: check Settings afterwards."),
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
                 first_month: date | None = None, report_month: date | None = None, demo: bool = False) -> Path:
    """data: {tracker key: {table name: rows}} (as trackers.demo.generate returns). service: [[month, *SERVICE figures]]."""
    data, service = data or {}, service or []
    first = first_month or _first_month(data, service)
    ms = metrics()
    wb = Workbook()
    T.default_font(wb)
    wb.remove(wb.active)
    build_settings(wb, first)
    for spec in SPECS.values():
        for t in spec["tables"]:
            build_log(wb, spec, t, data.get(spec["key"], {}).get(t["name"], []), single=True)
    from .extras import build_match
    build_match(wb, SPECS["cancellations"])
    build_service_sheet(wb, service, first)
    build_monthly(wb, ms)
    build_analysis(wb, ms)
    calc = Calc(wb, ms)
    build_overview(wb, calc, ms, report_month)
    build_trends(wb, calc, ms)
    build_guide(wb)
    logs = [sheet_of(s, t, True) for s in SPECS.values() for t in s["tables"]]
    order = ["Overview", "Trends"] + logs + ["Match Finder", "Service Figures", "Monthly", "Analysis", "Settings", "Guide", "Calc"]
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
