"""Generic builder: turns one tracker spec (specs.py) into a finished workbook.

Sheets: Dashboard (interactive) | Log (+ extra tables) | Feed | Settings | Guide | Calc
"""
from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableStyleInfo

from ..workbook import styles as S
from . import theme as T

HEADER_ROW, FIRST_ROW = 4, 5
LIST_COL0 = 5          # Settings: user lists start in column E
FILTER_COL0 = 40       # Settings: auto-built "All + values" copies (column AN onward)
FEED_MONTHS = 36
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri"]
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
YEARS = list(range(2022, 2036))
KPI_FMT = {"n": "#,##0", "pct": "0.0%", "dec": "0.0"}
LIGHT_HEAD, INPUT_HEAD, CALC_HEAD = "003087", "005EB8", "4C6272"   # Dark Blue, Primary Blue, Dark Grey


# ============================================================ helpers
def primary(spec: dict) -> dict:
    return next(t for t in spec["tables"] if t.get("primary"))


def tprefix(spec: dict, t: dict) -> str:
    return t.get("prefix", spec["prefix"])


def ns_settings(expr: str, p: str) -> str:
    """set_x -> set_{p}_x, so trackers that share a setting name (e.g. stale_days) can live in one workbook."""
    return re.sub(r"\bset_(\w+)", lambda x: f"set_{p}_{x.group(1)}", expr)


def resolve(expr: str, p: str, *, mm: str = "", m: str = "") -> str:
    """Placeholders -> named ranges for primary-table prefix p."""
    expr = expr.replace("{MM}", mm).replace("{FP}", f"{p}_infp").replace("{F}", f"{p}_inf").replace("{M}", m)
    return ns_settings(re.sub(r"@(\w+)", lambda x: f"{p}_{x.group(1)}", expr), p)


def filter_cond(spec: dict, cols: dict) -> str:
    parts = ['OR(f_year="All",[year]=f_year)', 'OR(f_month="All",[mnum]=IFERROR(MATCH(f_month,list_months,0),0))']
    for i, (key, _) in enumerate(spec["filters"], 1):
        parts.append(f'OR(f_{i}="All",[{key}]=f_{i})')
    return ",".join(parts)


def table_columns(spec: dict, t: dict, filters: bool = True) -> list[dict]:
    """Input + calculated columns. filters=False drops the dashboard-filter flags (single workbook has no per-tracker filters)."""
    cols = list(t["columns"])
    if not t.get("primary"):
        return cols
    cond = filter_cond(spec, {})
    py_cond = cond.replace('OR(f_year="All",[year]=f_year)', "[year]=f_year-1")
    auto = [
        ("year", "Year", "int", 7, 'IF([date]="","",YEAR([date]))', "0"),
        ("mnum", "Month No", "int", 8, 'IF([date]="","",MONTH([date]))', "0"),
        ("mstart", "Month", "date", 9, 'IF([date]="","",DATE(YEAR([date]),MONTH([date]),1))', "mmm yy"),
        ("wd", "Weekday No", "int", 8, 'IF([date]="","",WEEKDAY([date],2))', "0"),
        ("inf", "In Filter", "int", 8, f'IF(OR([id]="",[date]=""),"",IF(AND({cond}),1,0))', "0"),
        ("infp", "In Filter (Prior Yr)", "int", 8,
         f'IF(OR([id]="",[date]="",NOT(ISNUMBER(f_year))),"",IF(AND({py_cond}),1,0))', "0"),
    ]
    for key, header, typ, width, formula, fmt in auto:
        if not filters and key in ("inf", "infp"):
            continue
        cols.append({"key": key, "header": header, "type": typ, "width": width, "calc": True, "formula": formula,
                     "fmt": fmt, "hidden": key in ("inf", "infp")})
    return cols


def input_cols(t: dict) -> list[dict]:
    return [c for c in t["columns"] if not c.get("calc")]


def render_row_formula(template: str, cmap: dict[str, int], row: int, own_col: int, sp: str) -> str:
    """sp: the spec prefix that owns any set_ names in the template."""
    template = template.replace("MAX(%(col)s$4:%(prev)s)", f"MAX({L(own_col)}$4:{L(own_col)}{row - 1})")
    return S.xl(ns_settings(re.sub(r"\[(\w+)\]", lambda m: f"{L(cmap[m.group(1)])}{row}", template), sp))


def sheet_of(spec: dict, t: dict, single: bool = False) -> str:
    """Sheet title of a table. In the single workbook every tracker's 'Log' takes the tracker's short name."""
    return spec["short"] if single and t["name"] == "Log" else t["name"]


def table_last_row(t: dict) -> int:
    return HEADER_ROW + t["capacity"]


def paste_ranges(spec: dict) -> list[tuple[str, str, str]]:
    """(sheet, header range, paste range) for the Guide: input columns only."""
    out = []
    for t in spec["tables"]:
        n = len(input_cols(t))
        out.append((t["name"], f"{L(1)}{FIRST_ROW}:{L(n)}{table_last_row(t)}", f"A{FIRST_ROW}"))
    return out


def light_band(ws, text: str, sub: str, ncols: int) -> None:
    for r in (1, 2):
        for c in range(1, ncols + 1):
            ws.cell(r, c).fill = S.fill(LIGHT_HEAD)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 18
    ws.cell(1, 1, text).font = T.font(15, True, S.WHITE)
    ws.cell(1, 1).alignment = S.align(indent=1)
    ws.cell(2, 1, sub).font = T.font(9, color="C8D8EE")
    ws.cell(2, 1).alignment = S.align(indent=1, v="top")


def jump(cell, sheet: str, ref: str = "A1") -> None:
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet}'!{ref}")


# ============================================================ Settings + lists
def write_settings(wb, ws, rows: list[tuple], r0: int) -> int:
    """rows: (name, label, default, help). Each value cell becomes the named range set_<name>. Returns next free row."""
    for r, (name, label, default, help_) in enumerate(rows, start=r0):
        ws.cell(r, 1, label).font = T.font(10)
        v = ws.cell(r, 2, default)
        v.fill, v.font, v.border = S.fill(S.INPUT_FILL), T.font(10, True), S.BOX
        if hasattr(default, "year"):
            v.number_format = "mmm yyyy"
        ws.cell(r, 3, help_).font = T.font(8, italic=True, color=S.INK_2)
        S.add_name(wb, f"set_{name}", f"Settings!$B${r}")
    return r0 + len(rows)


def write_lists(wb, ws, lists: dict[str, list], c0: int) -> None:
    """One editable drop-down list per column from c0, each exposed as the growing named range list_<name>."""
    for i, (name, values) in enumerate(lists.items()):
        c = c0 + i
        h = ws.cell(3, c, name)
        h.font, h.fill = T.font(9, True, S.WHITE), S.fill(INPUT_HEAD)
        ws.column_dimensions[L(c)].width = 24
        for r, v in enumerate(values, start=4):
            ws.cell(r, c, v).font = T.font(10)
        rng = f"Settings!${L(c)}$4:${L(c)}$80"
        S.add_name(wb, f"list_{name}", f"OFFSET(Settings!${L(c)}$4,0,0,MAX(1,COUNTA({rng})),1)")
    ws.cell(2, c0, "Lists: add values under a heading. Remove a value by clearing the cell and moving the rest up.").font = T.font(9, color="C8D8EE")


def build_settings(wb, spec: dict) -> dict[str, str]:
    """Returns {list_name: 'fl_name'} for filter drop-downs."""
    ws = wb.create_sheet("Settings")
    light_band(ws, "Settings and lists", "Edit the drop-down lists and targets here. Changes flow through the whole workbook.", 12)
    ws["A3"], ws["B3"], ws["C3"] = "Setting", "Value", "What it does"
    for c in ("A3", "B3", "C3"):
        ws[c].font, ws[c].fill = T.font(9, True, S.WHITE), S.fill(CALC_HEAD)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 3
    write_settings(wb, ws, [(f"{spec['prefix']}_{n}", label, d, h) for n, label, d, h in spec["settings"]], 4)
    c0 = LIST_COL0
    write_lists(wb, ws, spec["lists"], c0)

    fl: dict[str, str] = {}
    fc = FILTER_COL0
    wanted = [dict(c)["list"] for t in spec["tables"] for c in input_cols(t) if c.get("list")]
    for key, _ in spec["filters"]:
        col_def = next(c for c in input_cols(primary(spec)) if c["key"] == key)
        wanted_name = col_def["list"]
        if wanted_name in fl:
            continue
        src = c0 + list(spec["lists"]).index(wanted_name)
        ws.cell(3, fc, f"{wanted_name} (filter copy - do not edit)").font = T.font(8, italic=True, color=S.MUTED)
        ws.cell(4, fc, "All")
        for r in range(5, 82):
            ws.cell(r, fc, f'=IF({L(src)}{r - 1}="","",{L(src)}{r - 1})')
        S.add_name(wb, f"fl_{wanted_name}", f"OFFSET(Settings!${L(fc)}$4,0,0,1+COUNTA(Settings!${L(src)}$4:${L(src)}$80),1)")
        fl[wanted_name] = f"fl_{wanted_name}"
        ws.column_dimensions[L(fc)].hidden = True
        fc += 1
    # static month / year lists
    for header, values, nm in (("months", MONTHS, "list_months"), ("fl months", ["All"] + MONTHS, "fl_months"),
                               ("fl years", ["All"] + YEARS, "fl_years")):
        ws.cell(3, fc, header)
        for r, v in enumerate(values, start=4):
            ws.cell(r, fc, v)
        S.add_name(wb, nm, f"Settings!${L(fc)}$4:${L(fc)}${3 + len(values)}")
        ws.column_dimensions[L(fc)].hidden = True
        fc += 1
    ws.sheet_properties.tabColor = "8A9A90"
    ws.freeze_panes = "A4"
    return fl


# ============================================================ Log sheets
def build_log(wb, spec: dict, t: dict, rows: list[dict], *, single: bool = False) -> None:
    """single=True: sheet named by sheet_of(), no dashboard-filter columns (used by the single workbook)."""
    sheet = sheet_of(spec, t, single)
    ws = wb.create_sheet(sheet)
    p = tprefix(spec, t)
    cols = table_columns(spec, t, filters=not single)
    cmap = {c["key"]: i for i, c in enumerate(cols, start=1)}
    n, end = len(cols), table_last_row(t)
    n_in = len(input_cols(t))

    light_band(ws, f"{spec['short']}: {t['name']}", spec["subtitle"], n)
    ws.cell(3, 1, f"Type in the green-headed columns (A to {L(n_in)}). Grey columns calculate themselves, so don't type in them. "
                  "Start each new record on the next empty row.").font = T.font(9, italic=True, color=S.INK_2)
    ws.row_dimensions[HEADER_ROW].height = 34

    for i, c in enumerate(cols, start=1):
        h = ws.cell(HEADER_ROW, i, c["header"])
        h.font, h.alignment = T.font(9, True, S.WHITE), S.align("center", wrap=True)
        h.fill = S.fill(CALC_HEAD if c.get("calc") else INPUT_HEAD)
        ws.column_dimensions[L(i)].width = c.get("width", 12)
        if c.get("hidden"):
            ws.column_dimensions[L(i)].hidden = True
        if c.get("help"):
            cm = Comment(c["help"], "Tracker")
            cm.width, cm.height = 260, 80
            h.comment = cm
        S.add_name(wb, f"{p}_{c['key']}", f"{S.qs(sheet)}!${L(i)}${FIRST_ROW}:${L(i)}${end}")

    def fmt_of(c):
        return c.get("fmt") or ("dd/mm/yyyy" if c["type"] == "date" else None)

    for r_i, rec in enumerate(rows):
        r = FIRST_ROW + r_i
        for i, c in enumerate(cols, start=1):
            if c.get("calc"):
                continue
            v = rec.get(c["key"])
            if v in (None, ""):
                continue
            cell = ws.cell(r, i, v)
            cell.font = T.font(10)
            if fmt_of(c):
                cell.number_format = fmt_of(c)
    for i, c in enumerate(cols, start=1):
        if c.get("calc"):
            f_, fm = T.font(10, color=S.INK_2), fmt_of(c)
            for r in range(FIRST_ROW, end + 1):
                cell = ws.cell(r, i, render_row_formula(c["formula"], cmap, r, i, spec["prefix"]))
                cell.fill, cell.font = S.fill(S.CALC_FILL), f_
                if fm:
                    cell.number_format = fm
        else:
            cd = ws.column_dimensions[L(i)]
            cd.font = T.font(10)
            if fmt_of(c):
                cd.number_format = fmt_of(c)

    for i, c in enumerate(cols, start=1):
        if c.get("calc"):
            continue
        rng = f"{L(i)}{FIRST_ROW}:{L(i)}{end}"
        if c["type"] == "list":
            dv = DataValidation(type="list", formula1=f"list_{c['list']}", allow_blank=True)
            dv.error = "Pick a value from the list (edit lists on the Settings sheet)."
        elif c["type"] == "date":
            dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73415", allow_blank=True)
            dv.error = "Enter a valid date, e.g. 14/03/2026."
        elif c["type"] == "int":
            dv = DataValidation(type="whole", operator="between", formula1="0", formula2="100000", allow_blank=True)
            dv.error = "Enter a whole number, zero or more."
        else:
            continue
        dv.errorTitle, dv.showErrorMessage = c["header"], True
        dv.add(rng)
        ws.add_data_validation(dv)

    tab = Table(displayName=t["table_name"], ref=f"A{HEADER_ROW}:{L(n)}{end}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(tab)
    for key, mapping in t.get("colour", {}).items():
        rng = f"{L(cmap[key])}{FIRST_ROW}:{L(cmap[key])}{end}"
        for val, tone in mapping.items():
            bg, fg = S.STATUS[tone]
            ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{val}"'], fill=S.fill(bg), font=T.font(10, True, fg)))
    ws.freeze_panes = ws.cell(FIRST_ROW, 2)
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = INPUT_HEAD


# ============================================================ Calc sheet
class Calc:
    """Chart/KPI helper cells. Fixed columns so the dashboard can point at them."""

    def __init__(self, wb, spec):
        self.ws = wb.create_sheet("Calc")
        self.spec, self.p = spec, tprefix(spec, primary(spec))
        self.ws.sheet_properties.tabColor = "4A554D"
        self.ws["A1"] = "Helper cells for charts and KPI cards. Do not edit."
        self.refs: dict[str, object] = {}
        self._build()

    def list_of(self, key: str) -> str:
        return next(c for c in input_cols(primary(self.spec)) if c["key"] == key)["list"]

    def _ranked(self, c0: int, key: str, n: int, label: str, sort: bool):
        ws, p, k = self.ws, self.p, key
        lst = self.list_of(k)
        heads = (["Item", "Count", "Sort key", "Sorted item", "Sorted count"] if sort else ["Item", label])
        for j, h in enumerate(heads):
            ws.cell(1, c0 + j, h)
        a, b, c = L(c0), L(c0 + 1), L(c0 + 2)
        for i in range(n):
            r = 2 + i
            ws[f"{a}{r}"] = f'=IFERROR(INDEX(list_{lst},{i + 1}),"")'
            ws[f"{b}{r}"] = f'=IF({a}{r}="",0,COUNTIFS({p}_{k},{a}{r},{p}_inf,1))'
            if sort:
                ws[f"{c}{r}"] = f"={b}{r}+({1000 - i})/1000000"
        if sort:
            d, e = L(c0 + 3), L(c0 + 4)
            for j in range(n):
                r = 2 + j
                ws[f"{d}{r}"] = f'=IFERROR(IF(INT(LARGE(${c}$2:${c}${1 + n},{j + 1}))=0,"",INDEX(${a}$2:${a}${1 + n},MATCH(LARGE(${c}$2:${c}${1 + n},{j + 1}),${c}$2:${c}${1 + n},0))),"")'
                ws[f"{e}{r}"] = f"=IFERROR(INT(LARGE(${c}$2:${c}${1 + n},{j + 1})),0)"

    def _build(self) -> None:
        ws, spec, p = self.ws, self.spec, self.p
        ws["A2"] = None
        # months + trend (A..D)
        ws["A1"], ws["B1"] = "Month no", "Month"
        for j, (label, _) in enumerate(spec["trend"]):
            ws.cell(1, 3 + j, label)
        for m in range(1, 13):
            r = 1 + m
            ws.cell(r, 1, m)
            ws.cell(r, 2, MONTHS[m - 1])
            for j, (_, expr) in enumerate(spec["trend"]):
                body = resolve(expr, p, mm=f"{p}_mnum,$A{r},")
                ws.cell(r, 3 + j, f'=IF(COUNTIFS({p}_mnum,$A{r},{p}_year,IF(ISNUMBER(f_year),f_year,">0"))=0,NA(),{body})')
        self.nd = min(8, len(spec["lists"][self.list_of(spec["donut"][1])]))
        self.nb = min(8, len(spec["lists"][self.list_of(spec["bar"][1])]))
        self._ranked(7, spec["donut"][1], self.nd, "Count", sort=False)          # G,H
        self._ranked(10, spec["bar"][1], self.nb, "Count", sort=True)            # J..N
        self._ranked(16, spec["top"][1], 5, "Count", sort=True)                  # P..T
        # KPI table V..Y
        for j, h in enumerate(["KPI", "Current", "Prior year", "Change"]):
            ws.cell(1, 22 + j, h)
        for i, k in enumerate(spec["kpis"]):
            r = 2 + i
            ws.cell(r, 22, k["label"])
            ws.cell(r, 23, "=" + resolve(k["expr"], p))
            ws.cell(r, 24, f'=IF(COUNTIFS({p}_infp,1)=0,"",{resolve(k["expr"].replace("{F}", "{FP}"), p)})')
            if k["fmt"] == "pct":
                ws.cell(r, 25, f'=IF(ISNUMBER(X{r}),(W{r}-X{r})*100,"")')
            else:
                ws.cell(r, 25, f'=IF(AND(ISNUMBER(X{r}),X{r}<>0),(W{r}-X{r})/ABS(X{r}),"")')


# ============================================================ Dashboard
def build_dashboard(wb, spec: dict, calc: Calc, fl: dict[str, str], year) -> None:
    ws = wb.create_sheet("Dashboard", 0)
    p = calc.p
    C = T.col
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = T.ACCENT
    T.grid(ws, 62)
    T.paint(ws, 1, 1, 2, T.LAST_COL, T.CARD)
    for c in range(1, T.LAST_COL + 1):
        ws.cell(2, c).border = S.Border(bottom=S.Side(style="thin", color=T.EDGE))
    for r, h in {1: 26, 2: 26, 3: 12, 4: 22, 5: 40, 6: 22, 7: 12, 8: 26, 24: 12, 25: 26, 33: 12, 34: 26, 49: 12, 50: 26}.items():
        ws.row_dimensions[r].height = h

    # ---- header: title, filter pills, links
    T.put(ws, 1, 2, spec["title"], c2=C(3), f=T.font(18, True, T.HEAD, name=T.DISPLAY), v="bottom")
    T.put(ws, 2, 2, spec["subtitle"], c2=C(3), f=T.font(9, color=T.MUTED), shrink=True, v="top")
    flt = [("Year", "f_year", "fl_years", year if year else "All"), ("Month", "f_month", "fl_months", "All")]
    for i, (key, label) in enumerate(spec["filters"], 1):
        flt.append((label, f"f_{i}", fl[next(c for c in input_cols(primary(spec)) if c["key"] == key)["list"]], "All"))
    pill = S.Side(style="thin", color=T.EDGE)
    for j, (label, name, src, default) in enumerate(flt):
        c = C(4 + j)
        T.put(ws, 1, c, label.upper(), f=T.font(7, True, T.MUTED), v="bottom", indent=1)
        cell = T.put(ws, 2, c, default, f=T.font(10, True, T.TXT), h="left", indent=1, shrink=True)
        cell.fill = T.fill(T.PILL)
        cell.border = S.Border(left=pill, right=pill, top=pill, bottom=pill)
        S.add_name(wb, name, f"Dashboard!${L(c)}$2")
        dv = DataValidation(type="list", formula1=src, allow_blank=False)
        dv.showErrorMessage = True
        dv.error = "Pick a value from the drop-down."
        dv.add(cell.coordinate)
        ws.add_data_validation(dv)
    for (r, k, label, sheet) in ((1, 10, "Open log  ›", spec["tables"][0]["name"]), (1, 11, "Feed sheet  ›", "Feed"),
                                 (2, 10, "Guide  ›", "Guide"), (2, 11, "Settings  ›", "Settings")):
        cell = T.put(ws, r, C(k), label, f=T.font(9, True, T.ACCENT), h="right")
        jump(cell, sheet, "A1")

    # ---- KPI cards
    cs = calc.ws
    for i, k in enumerate(spec["kpis"]):
        c1, c2 = C(2 * i), C(2 * i + 1)
        T.box(ws, 4, c1, 6, c2)
        T.put(ws, 4, c1, k["label"], c2=c2, f=T.font(9, True, T.MUTED), v="bottom", indent=1, shrink=True)
        T.put(ws, 5, c1, f"=Calc!$W${2 + i}", c2=c2, f=T.font(26, True, T.TXT, name=T.DISPLAY), indent=1, fmt=KPI_FMT[k["fmt"]])
        if k["fmt"] == "pct":
            dfmt = '▲ 0.0" pts  vs last year";▼ 0.0" pts  vs last year";"No change vs last year"'
        else:
            dfmt = '▲ 0.0%"  vs last year";▼ 0.0%"  vs last year";"No change vs last year"'
        dcell = T.put(ws, 6, c1, f'=IF(ISNUMBER(Calc!$Y${2 + i}),Calc!$Y${2 + i},"Pick a year to compare")', c2=c2,
                      f=T.font(8, color=T.MUTED), v="top", indent=1, fmt=dfmt)
        a = dcell.coordinate
        up, down = (T.GOOD, T.RED) if k["good"] == "up" else (T.RED, T.GOOD) if k["good"] == "down" else (T.GREY, T.GREY)
        ws.conditional_formatting.add(a, FormulaRule(formula=[f"AND(ISNUMBER({a}),{a}>0)"], font=Font(name=T.FONT, size=8, bold=True, color=up)))
        ws.conditional_formatting.add(a, FormulaRule(formula=[f"AND(ISNUMBER({a}),{a}<0)"], font=Font(name=T.FONT, size=8, bold=True, color=down)))

    # ---- chart cards
    for text, k in (("Monthly trend", 0), (spec["donut"][0], 4), (spec["bar"][0], 8)):
        T.box(ws, 8, C(k), 23, C(k + 3))
        T.put(ws, 8, C(k), text, c2=C(k + 3), f=T.font(11, True), indent=1)
    W, H = T.span_cm(0, 3) - 1.1, 7.4
    n_tr = len(spec["trend"])
    ln = LineChart()
    ln.add_data(Reference(cs, min_col=3, max_col=2 + n_tr, min_row=1, max_row=13), titles_from_data=True)
    ln.set_categories(Reference(cs, min_col=2, min_row=2, max_row=13))
    for i, s in enumerate(ln.series):
        s.graphicalProperties.line.solidFill = T.SERIES[i]
        s.graphicalProperties.line.width = 28575
        s.smooth = False
        s.marker.symbol = "none"
    T.style_chart(ln)
    ln.dispBlanksAs = "gap"
    ln.width, ln.height = W, H
    ws.add_chart(ln, f"{L(C(0))}9")

    dn = DoughnutChart(holeSize=64)
    dn.add_data(Reference(cs, min_col=8, min_row=1, max_row=1 + calc.nd), titles_from_data=True)
    dn.set_categories(Reference(cs, min_col=7, min_row=2, max_row=1 + calc.nd))
    for i in range(calc.nd):
        pt = DataPoint(idx=i)
        pt.graphicalProperties = GraphicalProperties(solidFill=T.DONUT[i % 8])
        pt.graphicalProperties.line.solidFill = T.CARD
        pt.graphicalProperties.line.width = 19050
        dn.series[0].dPt.append(pt)
    dn.dataLabels = DataLabelList()
    dn.dataLabels.showPercent = True
    for a_ in ("showVal", "showCatName", "showSerName", "showLeaderLines", "showLegendKey"):
        setattr(dn.dataLabels, a_, False)
    T.label_style(dn.dataLabels, "FFFFFF", 800)
    T.style_chart(dn, legend="r")
    dn.width, dn.height = W, H
    ws.add_chart(dn, f"{L(C(4))}9")

    br = BarChart()
    br.type = "bar"
    br.add_data(Reference(cs, min_col=14, min_row=1, max_row=1 + calc.nb), titles_from_data=True)
    br.set_categories(Reference(cs, min_col=13, min_row=2, max_row=1 + calc.nb))
    br.series[0].graphicalProperties = GraphicalProperties(solidFill=T.ACCENT)
    br.gapWidth = 70
    br.x_axis.scaling.orientation = "maxMin"
    br.y_axis.crosses = "max"
    br.dataLabels = DataLabelList()
    br.dataLabels.showVal = True
    for a_ in ("showCatName", "showSerName", "showLegendKey", "showPercent"):
        setattr(br.dataLabels, a_, False)
    T.label_style(br.dataLabels)
    T.style_chart(br, legend=None)
    br.y_axis.majorGridlines = None
    br.y_axis.delete = True
    br.width, br.height = W, H
    ws.add_chart(br, f"{L(C(8))}9")

    # ---- heatmap (k0..k5) + top 5 (k6..k11)
    T.box(ws, 25, C(0), 32, C(5))
    T.box(ws, 25, C(6), 32, C(11))
    T.put(ws, 25, C(0), spec["heat"][0], c2=C(5), f=T.font(11, True), indent=1)
    T.put(ws, 25, C(6), spec["top"][0], c2=C(11), f=T.font(11, True), indent=1)
    hl, hk = calc.list_of(spec["heat"][1]), spec["heat"][1]
    for j, d in enumerate(WEEKDAYS):
        T.put(ws, 26, C(1 + j), d.upper(), f=T.font(7, True, T.MUTED), h="center")
    lab = L(C(0))
    for i in range(6):
        r = 27 + i
        ws.row_dimensions[r].height = 18
        T.put(ws, r, C(0), f'=IFERROR(INDEX(list_{hl},{i + 1}),"")', f=T.font(9), indent=1, shrink=True)
        for j in range(5):
            T.put(ws, r, C(1 + j), f'=IF(${lab}{r}="","",COUNTIFS({p}_{hk},${lab}{r},{p}_wd,{j + 1},{p}_inf,1))', f=T.font(9, True), h="center", fmt="0;;0")
    heat = " ".join(f"{L(C(1 + j))}27:{L(C(1 + j))}32" for j in range(5))
    first, box_ = f"{L(C(1))}27", f"${L(C(1))}$27:${L(C(5))}$32"
    ws.conditional_formatting.add(heat, ColorScaleRule(start_type="num", start_value=0, start_color="F3F6F8", end_type="max", end_color=T.ACCENT))
    ws.conditional_formatting.add(heat, FormulaRule(formula=[f"AND(ISNUMBER({first}),{first}>0,{first}>=0.5*MAX({box_}))"], font=Font(name=T.FONT, size=9, bold=True, color="FFFFFF")))
    for k, h in ((6, "#   NAME"), (9, "COUNT"), (10, "SHARE")):
        T.put(ws, 26, C(k), h, f=T.font(7, True, T.MUTED), h="left" if k == 6 else "center", indent=1 if k == 6 else 0)
    for i in range(5):
        r = 27 + i
        nm, ct = f"Calc!$S${2 + i}", f"Calc!$T${2 + i}"
        T.put(ws, r, C(6), f'=IF({nm}="","",{i + 1}&"    "&{nm})', c2=C(8), f=T.font(9), indent=1, shrink=True)
        T.put(ws, r, C(9), f'=IF({nm}="","",{ct})', f=T.font(9, True), h="center", fmt="#,##0")
        T.put(ws, r, C(10), f'=IF({nm}="","",IFERROR({ct}/COUNTIFS({p}_inf,1),0))', f=T.font(9, color=T.MUTED), h="center", fmt="0.0%")
        T.put(ws, r, C(11), f'=IF({nm}="","",REPT("█",MAX(1,ROUND({ct}/MAX(Calc!$T$2:$T$6)*10,0))))', f=T.font(8, color=T.ACCENT))

    # ---- monthly summary (k0..k7) + tiles/quick (k8..k11)
    T.box(ws, 34, C(0), 48, C(7))
    T.put(ws, 34, C(0), "Monthly summary", c2=C(7), f=T.font(11, True), indent=1)
    heads = ["Month", "Total"] + [h for h, _, _ in spec["summary"]]
    for j, h in enumerate(heads):
        T.put(ws, 35, C(j), h.upper(), f=T.font(7, True, T.MUTED), h="left" if j == 0 else "center", indent=1 if j == 0 else 0, shrink=True)
    sep = S.Side(style="hair", color=T.EDGE)
    for m in range(1, 13):
        r = 35 + m
        ws.cell(r, 1, m).font = T.font(6, color=T.BG)
        T.put(ws, r, C(0), MONTHS[m - 1], f=T.font(9), indent=1)
        T.put(ws, r, C(1), "=" + resolve("COUNTIFS({MM}{F},1)", p, mm=f"{p}_mnum,$A{r},"), f=T.font(9, True), h="center", fmt="#,##0")
        for j, (_, expr, fm) in enumerate(spec["summary"]):
            T.put(ws, r, C(2 + j), "=" + resolve(expr, p, mm=f"{p}_mnum,$A{r},"), f=T.font(9), h="center", fmt=fm)
        for c in range(C(0), C(7) + 1):
            ws.cell(r, c).border = S.Border(bottom=sep)
    T.put(ws, 48, C(0), "Total", f=T.font(9, True, T.HEAD), indent=1)
    T.put(ws, 48, C(1), "=" + resolve("COUNTIFS({F},1)", p), f=T.font(9, True, T.HEAD), h="center", fmt="#,##0")
    for j, (_, expr, fm) in enumerate(spec["summary"]):
        T.put(ws, 48, C(2 + j), "=" + resolve(expr, p), f=T.font(9, True, T.HEAD), h="center", fmt=fm)
    for c in range(C(0), C(7) + 1):
        ws.cell(48, c).border = S.Border(top=S.Side(style="thin", color=T.MUTED), bottom=S.Side(style="thin", color=T.EDGE))

    for i, (label, expr, tone) in enumerate(spec["tiles"]):
        r = 34 + i * 3
        bg, fg = T.TILES[tone]
        T.box(ws, r, C(8), r + 2, C(11), color=bg, edge=bg)
        T.put(ws, r, C(8), label, c2=C(11), f=T.font(9, True, fg), v="bottom", indent=1, shrink=True)
        T.put(ws, r + 1, C(8), "=" + resolve(expr, p), r2=r + 2, c2=C(11), f=T.font(22, True, fg, name=T.DISPLAY), indent=1, fmt="#,##0")
    T.box(ws, 44, C(8), 48, C(11))
    for i, (label, expr) in enumerate(spec["quick"]):
        r = 44 + i
        T.put(ws, r, C(8), label, c2=C(10), f=T.font(8, color=T.MUTED), indent=1, shrink=True)
        T.put(ws, r, C(11), "=" + resolve(expr, p), f=T.font(9, True), h="right", indent=1, fmt="#,##0.0;;0" if "Avg" in label else "#,##0")

    # ---- key insights
    T.box(ws, 50, C(0), 56, C(11))
    T.put(ws, 50, C(0), "Key insights", c2=C(11), f=T.font(11, True), indent=1)
    noun = spec["noun"]
    tot = f"${L(C(1))}$36:${L(C(1))}$47"
    mon = f"${L(C(0))}$36:${L(C(0))}$47"
    ins = [
        f'=TEXT(Calc!$W$2,"#,##0")&" {noun} in the current selection"&IF(ISNUMBER(Calc!$Y$2),", "&IF(Calc!$Y$2>=0,"up ","down ")&TEXT(ABS(Calc!$Y$2),"0.0%")&" on last year.",". Pick a year to compare with last year.")',
        f'=IF(MAX(Calc!$H$2:$H${1 + calc.nd})=0,"No data for this selection yet.","Largest share of {spec["donut"][0].lower()}: "&INDEX(Calc!$G$2:$G${1 + calc.nd},MATCH(MAX(Calc!$H$2:$H${1 + calc.nd}),Calc!$H$2:$H${1 + calc.nd},0))&" ("&TEXT(MAX(Calc!$H$2:$H${1 + calc.nd})/SUM(Calc!$H$2:$H${1 + calc.nd}),"0%")&").")',
        f'=IF(Calc!$M$2="","","Top for {spec["bar"][0].lower()}: "&Calc!$M$2&" ("&Calc!$N$2&").")',
        f'=IF(MAX({tot})=0,"","Busiest month: "&INDEX({mon},MATCH(MAX({tot}),{tot},0))&" ("&MAX({tot})&").")',
        f'=IF(Calc!$S$2="","","{spec["top"][0]}: "&Calc!$S$2&" leads with "&Calc!$T$2&".")',
    ] + spec.get("insights", [])
    for i, f in enumerate(ins[:5]):
        T.put(ws, 51 + i, C(0), f, c2=C(11), f=T.font(10), indent=1)
        ws.cell(51 + i, C(0)).value = f'=IF(({f[1:]})="","","•   "&({f[1:]}))'
    T.put(ws, 57, C(0), "Filters are in the top bar. Every card, chart and table follows them.",
          c2=C(11), f=T.font(8, italic=True, color=T.MUTED), indent=1)

    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ============================================================ Feed + Guide
def feed_layout(spec: dict) -> list[str]:
    return ["Month"] + [f["header"] for f in spec["feed"]]


def build_feed(wb, spec: dict, start: date) -> None:
    ws = wb.create_sheet("Feed")
    p = tprefix(spec, primary(spec))
    n = 1 + len(spec["feed"])
    light_band(ws, f"Feed for the All-in-One tracker: {spec['short']}", "Monthly figures ignoring dashboard filters. Copy A5 down to the last row, paste VALUES into the same sheet in the All-in-One workbook.", n + 1)
    ws["A3"], ws["B3"] = "First month shown:", start
    ws["A3"].font = T.font(9, True)
    ws["B3"].number_format, ws["B3"].fill, ws["B3"].border = "mmm yyyy", S.fill(S.INPUT_FILL), S.BOX
    S.add_name(wb, "feed_start", "Feed!$B$3")
    for j, h in enumerate(feed_layout(spec), start=1):
        c = ws.cell(HEADER_ROW, j, h)
        c.font, c.fill, c.alignment = T.font(9, True, S.WHITE), S.fill(INPUT_HEAD), S.align("center", wrap=True)
        ws.column_dimensions[L(j)].width = 14 if j > 1 else 11
    ws.row_dimensions[HEADER_ROW].height = 32
    for i in range(FEED_MONTHS):
        r = FIRST_ROW + i
        ws.cell(r, 1, f"=EDATE(feed_start,{i})").number_format = "mmm yyyy"
        for j, f in enumerate(spec["feed"], start=2):
            body = resolve(f["expr"], p, m=f"$A{r}")
            ws.cell(r, j, f'=IF(COUNTIFS({p}_mstart,$A{r})=0,"",{body})').number_format = {"n": "#,##0"}.get(f["fmt"], f["fmt"])
    ws.freeze_panes = "B5"
    ws.sheet_properties.tabColor = T.GREY


def build_guide(wb, spec: dict) -> None:
    ws = wb.create_sheet("Guide")
    light_band(ws, f"How to use: {spec['title']}", "Short, plain steps. Nothing here needs any Excel skills.", 3)
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 110
    pr = paste_ranges(spec)
    lines = [
        ("h", "Everyday use"),
        ("1", f"Go to the {spec['tables'][0]['name']} sheet. Type one row per record in the green-headed columns. Use the drop-downs."),
        ("2", "Open the Dashboard. Change Year, Month or any filter at the top. Everything on the page updates at once."),
        ("3", "Never type in grey columns. They calculate themselves."),
        ("4", "Use only pseudonymised patient references. Never put names, dates of birth or national health ID numbers in this file."),
        ("h", "Moving to a newer version of this tracker (about 2 minutes)"),
        ("1", "Keep the OLD file and open the NEW template. Both open side by side."),
    ]
    step = 2
    for sheet, rng, dest in pr:
        lines += [(str(step), f"OLD file, {sheet} sheet: click the Name Box (top-left, above column A), type {rng} and press Enter. "
                              "Press Ctrl+C."),
                  (str(step + 1), f"NEW file, {sheet} sheet: click cell {dest}. Press Ctrl+Alt+V, choose Values, click OK.")]
        step += 2
    lines += [(str(step), "Optional: do the same for the lists on the Settings sheet (copy from column E across, paste at the same place)."),
              (str(step + 1), "The dashboard, Feed sheet and all calculations update on their own. Check a total, then archive the old file."),
              ("h", "Sending numbers to the All-in-One Service Impact tracker"),
              ("1", "Open the Feed sheet. Set 'First month shown' to your first month of data."),
              ("2", f"Select A5 down to the last month, press Ctrl+C. Open the All-in-One file, sheet 'Feed {spec['short']}', click A5, press Ctrl+Alt+V, choose Values."),
              ("3", "Repeat each month or whenever you want the All-in-One to refresh."),
              ("h", "Good to know"),
              ("-", "Rows are pre-built for the record limit shown in the template. Charts show the first 8 entries of a list."),
              ("-", "If you add a value to a drop-down list (Settings sheet), it appears in the filters straight away."),
              ("-", "Dark dashboard looks best at 90% zoom on a wide screen."),
              ("h", "Information governance and file safety"),
              ("-", "This is an analysis aid, not your booking system or official waiting-list record. Compare it with your main system regularly."),
              ("-", "This is a plain .xlsx file. It contains no macros, scripts, add-ins, external links, data connections or embedded objects."),
              ("-", "Use pseudonymised patient references only. Do not type names, addresses, phone numbers, dates of birth or national health ID numbers."),
              ("-", "Free-text boxes: record facts only. Keep clinical detail in the clinical record, not here."),
              ("-", "Save and share only on your organisation-approved, access-controlled storage. Follow your local information governance policy and records retention schedule."),
              ("-", "If your local policy requires a protective marking, add it to the file name or header. This tool is not a certified product: your IG lead approves local use.")]
    r = 4
    for k, text in lines:
        if k == "h":
            r += 1
            c = ws.cell(r, 1, text)
            c.font = T.font(11, True, "003087")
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
def default_start(rows_by_table: dict, spec: dict) -> date:
    dates = [r["date"] for r in rows_by_table.get(primary(spec)["name"], []) if isinstance(r.get("date"), (date, datetime))]
    d = min(dates) if dates else date.today().replace(month=1)
    return date(d.year, d.month, 1) if dates else date(d.year, 1, 1)


def build_tracker(spec: dict, out_path, data: dict[str, list[dict]] | None = None, *, year=None, today: date | None = None) -> Path:
    data = data or {}
    wb = Workbook()
    T.default_font(wb)
    wb.remove(wb.active)
    fl = build_settings(wb, spec)
    for t in spec["tables"]:
        build_log(wb, spec, t, data.get(t["name"], []))
    calc = Calc(wb, spec)
    build_dashboard(wb, spec, calc, fl, year)
    build_feed(wb, spec, default_start(data, spec))
    build_guide(wb, spec)
    if spec.get("extras") == "match":
        from .extras import build_match
        build_match(wb, spec)
    order = ["Dashboard"] + [t["name"] for t in spec["tables"]] + (["Match Finder"] if spec.get("extras") == "match" else []) + \
            ["Feed", "Settings", "Guide", "Calc"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Dashboard"
    wb.properties.title = spec["title"]
    wb.properties.creator = "clinic-efficiency-manager"
    wb.calculation.fullCalcOnLoad = True
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def read_rows(path, spec: dict, *, single: bool = False, wb=None) -> dict[str, list[dict]]:
    """Read the INPUT columns of every table from an existing tracker, matching by header text.
    Used by 'migrate' so a redesigned template keeps working however columns are reordered.
    single=True reads this tracker's sheets out of the single workbook (pass an open wb to avoid reloading)."""
    wb = wb or load_workbook(path, data_only=False)
    out: dict[str, list[dict]] = {}
    for t in spec["tables"]:
        sheet = sheet_of(spec, t, single)
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        heads = {str(ws.cell(HEADER_ROW, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(HEADER_ROW, c).value}
        cols = [(c, heads[c["header"]]) for c in input_cols(t) if c["header"] in heads]
        rows = []
        for r in range(FIRST_ROW, ws.max_row + 1):
            rec = {}
            for c, ci in cols:
                v = ws.cell(r, ci).value
                if isinstance(v, datetime):
                    v = v.date()
                if v not in (None, ""):
                    rec[c["key"]] = v
            if rec:
                rows.append(rec)
        out[t["name"]] = rows
    return out
