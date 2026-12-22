"""All-in-One Service Impact tracker: baseline vs current across every tracker, in numbers you can quote.

Each tracker has a Feed sheet. Paste its values into the matching 'Feed ...' sheet here. Nothing links between
files, so nothing breaks when a file is moved, renamed or replaced by a newer version.
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from ..workbook import styles as S
from . import theme as T
from .engine import (CALC_HEAD, FIRST_ROW, HEADER_ROW, INPUT_HEAD, KPI_FMT, light_band, jump, feed_layout)
from .specs import CANCELLATIONS, DISCHARGE, MESSAGES, REQUESTS, WORKQUEUE, feed

FEED_ROWS = 60
CHART_MONTHS = 24
SERVICE = {
    "key": "service", "short": "Service", "title": "Core service figures (type these in each month)",
    "feed": [feed("Referrals received", "", "n", None, "sum"), feed("Waiting list size", "", "n", "down", "avg"),
             feed("Avg wait (weeks)", "", "0.0", "down", "avg"), feed("Seen within target %", "", "0%", "up", "avg"),
             feed("DNA rate %", "", "0.0%", "down", "avg"), feed("Clinic utilisation %", "", "0%", "up", "avg"),
             feed("Appointments attended", "", "n", "up", "sum")],
    "manual": True,
}
SOURCES = [SERVICE, DISCHARGE, WORKQUEUE, REQUESTS, MESSAGES, CANCELLATIONS]
CHARTS = [
    ("Average wait (weeks)", "line", [("service", "Avg wait (weeks)")]),
    ("Slots cancelled vs refilled", "bar", [("cancellations", "Slots cancelled"), ("cancellations", "Slots refilled")]),
    ("DNA rate and slot refill rate", "line", [("service", "DNA rate %"), ("cancellations", "Refill rate %")]),
    ("Duplicates cleaned each month", "bar", [("workqueue", "Duplicates merged"), ("workqueue", "Duplicates closed"), ("workqueue", "Dup. waiting list entries")]),
    ("Incomplete messages: logged vs resolved", "line", [("messages", "Messages logged"), ("messages", "Messages resolved")]),
    ("Patient requests: on time and advice recorded", "line", [("requests", "Actioned on time %"), ("requests", "Advice documented %")]),
]
FMT = {"n": "#,##0"}


def sheet_name(src: dict) -> str:
    return f"Feed {src['short']}"


def feed_col(src: dict, header: str) -> int:
    return 2 + [f["header"] for f in src["feed"]].index(header)


def by_key(key: str) -> dict:
    return next(s for s in SOURCES if s["key"] == key)


def build_impact(out_path, feeds: dict[str, list[list]] | None = None, *, demo: bool = False,
                 baseline: tuple[date, date] | None = None, current: tuple[date, date] | None = None,
                 start: date | None = None, cost_per_slot: float = 0, mins_per_issue: float = 0) -> Path:
    feeds = feeds or {}
    wb = Workbook()
    T.default_font(wb)
    wb.remove(wb.active)
    start = start or date(date.today().year - 1, 1, 1)

    # ---------------- feed sheets
    for src in SOURCES:
        ws = wb.create_sheet(sheet_name(src))
        n = 1 + len(src["feed"])
        light_band(ws, sheet_name(src), (f"Type each month's figures below." if src.get("manual") else
                                         f"Paste VALUES here from the {src['short']} tracker's Feed sheet: copy A5 down, click A5 here, Ctrl+Alt+V, Values."), n + 1)
        for j, h in enumerate(feed_layout(src), start=1):
            c = ws.cell(HEADER_ROW, j, h)
            c.font, c.fill, c.alignment = T.font(9, True, S.WHITE), S.fill(INPUT_HEAD if src.get("manual") else CALC_HEAD), S.align("center", wrap=True)
            ws.column_dimensions[L(j)].width = 14 if j > 1 else 11
        ws.row_dimensions[HEADER_ROW].height = 32
        for r in range(FIRST_ROW, FIRST_ROW + FEED_ROWS):
            ws.cell(r, 1).number_format = "mmm yyyy"
            for j, f in enumerate(src["feed"], start=2):
                ws.cell(r, j).number_format = FMT.get(f["fmt"], f["fmt"])
        for i, row in enumerate(feeds.get(src["key"], [])[:FEED_ROWS]):
            for j, v in enumerate(row, start=1):
                if v not in (None, ""):
                    ws.cell(FIRST_ROW + i, j, v)
        ws.freeze_panes = "B5"
        ws.sheet_properties.tabColor = T.GREY

    # ---------------- settings
    st = wb.create_sheet("Settings")
    light_band(st, "Settings and assumptions", "Used only for the 'value created' figures. Leave blank to hide the £ estimate.", 3)
    st.column_dimensions["A"].width = 46
    st.column_dimensions["B"].width = 14
    rows = [("First month on the trend charts", start, "set_start", "mmm yyyy"),
            ("Cost of one appointment slot (£)", cost_per_slot or None, "set_cost_slot", "£#,##0"),
            ("Minutes saved per duplicate or message cleaned", mins_per_issue or None, "set_mins_issue", "0")]
    for i, (label, val, name, fmt) in enumerate(rows, start=4):
        st.cell(i, 1, label).font = T.font(10)
        c = st.cell(i, 2, val)
        c.fill, c.border, c.font, c.number_format = S.fill(S.INPUT_FILL), S.BOX, T.font(10, True), fmt
        S.add_name(wb, name, f"Settings!$B${i}")
    if demo:
        st.cell(8, 1, "Demo values. Replace with your own before quoting any figure.").font = T.font(9, italic=True, color="A62626")

    # ---------------- metrics table (light sheet)
    mt = wb.create_sheet("Metrics")
    light_band(mt, "Every metric: baseline vs current", "Calculated from the Feed sheets and the periods chosen on the Dashboard.", 10)
    heads = ["Source", "Metric", "Better when", "Counts as", "Baseline", "Current", "Change", "Change %", "Verdict", "Total to date"]
    for j, h in enumerate(heads, start=1):
        c = mt.cell(HEADER_ROW, j, h)
        c.font, c.fill, c.alignment = T.font(9, True, S.WHITE), S.fill(CALC_HEAD), S.align("center", wrap=True)
    for c_, w in zip("ABCDEFGHIJKLM", (14, 30, 11, 14, 11, 11, 11, 10, 11, 12, 10, 12, 10)):
        mt.column_dimensions[c_].width = w
    for c_ in "KLM":
        mt.column_dimensions[c_].hidden = True
    metrics = []
    r = FIRST_ROW
    for src in SOURCES:
        sn = f"'{sheet_name(src)}'"
        for j, f in enumerate(src["feed"], start=2):
            rng, mon = f"{sn}!${L(j)}${FIRST_ROW}:${L(j)}${FIRST_ROW + FEED_ROWS - 1}", f"{sn}!$A${FIRST_ROW}:$A${FIRST_ROW + FEED_ROWS - 1}"
            fmt = FMT.get(f["fmt"], f["fmt"])
            mt.cell(r, 1, src["short"]).font = T.font(9, color=S.INK_2)
            mt.cell(r, 2, f["header"]).font = T.font(10, True)
            mt.cell(r, 3, {"up": "Up", "down": "Down"}.get(f["better"], "-")).alignment = S.align("center")
            mt.cell(r, 4, "Monthly avg" if f["agg"] == "avg" else "Monthly total").alignment = S.align("center")
            for col, a, b in ((5, "base_from", "base_to"), (6, "cur_from", "cur_to")):
                body = f'AVERAGEIFS({rng},{mon},">="&{a},{mon},"<="&{b})'
                cell = mt.cell(r, col, f'=IFERROR({body},"")')
                cell.number_format = fmt
            mt.cell(r, 7, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),F{r}-E{r},"")').number_format = fmt
            mt.cell(r, 8, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r}),E{r}<>0),(F{r}-E{r})/ABS(E{r}),"")').number_format = "+0%;-0%;0%"
            mt.cell(r, 10, f'=IF(COUNT({rng})=0,"",SUM({rng}))').number_format = "#,##0"
            mt.cell(r, 11, f'=IF(C{r}="Up",1,IF(C{r}="Down",-1,0))')
            mt.cell(r, 12, f'=IF(AND(ISNUMBER(H{r}),K{r}<>0),H{r}*K{r},"")')
            mt.cell(r, 9, f'=IF(L{r}="",IF(K{r}=0,"Tracked","n/a"),IF(L{r}>0.02,"Improved",IF(L{r}<-0.02,"Worse","Flat")))').alignment = S.align("center")
            mt.cell(r, 13, f'=IF(L{r}="",-9,L{r}+ROW()/1000000000)')
            metrics.append({"row": r, "src": src, "f": f, "fmt": fmt})
            r += 1
    last_m = r - 1
    for verdict, tone in (("Improved", "good"), ("Worse", "bad"), ("Flat", "watch")):
        bg, fg = S.STATUS[tone]
        mt.conditional_formatting.add(f"I{FIRST_ROW}:I{last_m}", FormulaRule(formula=[f'I{FIRST_ROW}="{verdict}"'], fill=S.fill(bg), font=Font(name=T.FONT, bold=True, color=fg)))
    mt.freeze_panes = "C5"
    mt.sheet_properties.tabColor = INPUT_HEAD

    # ---------------- calc (trend series, ranking)
    cs = wb.create_sheet("Calc")
    cs["A1"] = "Helper cells for charts and rankings. Do not edit."
    series = [(k, h) for _, _, ss in CHARTS for (k, h) in ss]
    series = list(dict.fromkeys(series))
    cs["A2"], cs["B2"] = "Month", "Label"
    for j, (k, h) in enumerate(series):
        cs.cell(2, 3 + j, h)
    for i in range(CHART_MONTHS):
        r = 3 + i
        cs.cell(r, 1, f"=EDATE(set_start,{i})").number_format = "mmm yy"
        cs.cell(r, 2, f'=TEXT(A{r},"mmm yy")')
        for j, (k, h) in enumerate(series):
            src = by_key(k)
            sn = f"'{sheet_name(src)}'"
            rng = f"{sn}!${L(feed_col(src, h))}${FIRST_ROW}:${L(feed_col(src, h))}${FIRST_ROW + FEED_ROWS - 1}"
            mon = f"{sn}!$A${FIRST_ROW}:$A${FIRST_ROW + FEED_ROWS - 1}"
            cs.cell(r, 3 + j, f'=IF(COUNTIFS({mon},$A{r},{rng},">-1E+99")=0,NA(),SUMIFS({rng},{mon},$A{r}))')
    # top 6 improvements (columns after the series)
    tc = 3 + len(series) + 1
    for j, h in enumerate(["Rank", "Row in Metrics", "Metric", "Baseline", "Current", "Change %", "Format", "Has win"]):
        cs.cell(2, tc + j, h)
    for k in range(1, 7):
        r = 2 + k
        cs.cell(r, tc, k)
        cs.cell(r, tc + 1, f"=MATCH(LARGE(Metrics!$M${FIRST_ROW}:$M${last_m},{k}),Metrics!$M${FIRST_ROW}:$M${last_m},0)")
        idx = f"${L(tc + 1)}{r}"
        pick = lambda col: f"=INDEX(Metrics!${col}${FIRST_ROW}:${col}${last_m},{idx})"
        cs.cell(r, tc + 2, pick("B"))
        cs.cell(r, tc + 3, pick("E"))
        cs.cell(r, tc + 4, pick("F"))
        cs.cell(r, tc + 5, pick("H"))
        cs.cell(r, tc + 7, f"=IF(INDEX(Metrics!$M${FIRST_ROW}:$M${last_m},{idx})>0.02,1,0)")
    fmt_lookup = {m["row"]: m["fmt"] for m in metrics}
    # per-metric format text for TEXT(): build a small lookup table
    fl_col = tc + 9
    cs.cell(2, fl_col, "Metrics row")
    cs.cell(2, fl_col + 1, "Format")
    for i, m in enumerate(metrics):
        cs.cell(3 + i, fl_col, m["row"])
        cs.cell(3 + i, fl_col + 1, m["fmt"])
    for k in range(1, 7):
        r = 2 + k
        cs.cell(r, tc + 6, f"=INDEX(${L(fl_col + 1)}$3:${L(fl_col + 1)}${2 + len(metrics)},{L(tc + 1)}{r})")
    cs.sheet_properties.tabColor = "4A554D"

    # ---------------- dashboard
    ws = wb.create_sheet("Dashboard", 0)
    C = T.col
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = T.ACCENT
    T.grid(ws, 66)
    T.paint(ws, 1, 1, 2, T.LAST_COL, T.CARD)
    for c in range(1, T.LAST_COL + 1):
        ws.cell(2, c).border = S.Border(bottom=S.Side(style="thin", color=T.EDGE))
    for r, h in {1: 26, 2: 26, 3: 12, 4: 22, 5: 40, 6: 22, 7: 12, 8: 26, 24: 12, 25: 26, 41: 12, 42: 26, 51: 12, 52: 26, 53: 22, 54: 22, 55: 22}.items():
        ws.row_dimensions[r].height = h
    T.put(ws, 1, 2, "Service Impact", c2=C(3), f=T.font(18, True, T.HEAD, name=T.DISPLAY), v="bottom")
    T.put(ws, 2, 2, "What I improved: baseline vs current, in numbers. Demo data." if demo else "What I improved: baseline vs current, in numbers you can quote.",
          c2=C(3), f=T.font(9, color=T.MUTED), v="top", shrink=True)
    b = baseline or (start, date(start.year, start.month + 2 if start.month <= 10 else 12, 1))
    cu = current or (b[1], b[1])
    pill = S.Side(style="thin", color=T.EDGE)
    for j, (label, name, val) in enumerate([("Baseline from", "base_from", b[0]), ("Baseline to", "base_to", b[1]),
                                            ("Current from", "cur_from", cu[0]), ("Current to", "cur_to", cu[1])]):
        c = C(4 + j)
        T.put(ws, 1, c, label.upper(), f=T.font(7, True, T.MUTED), v="bottom", indent=1)
        cell = T.put(ws, 2, c, val, f=T.font(10, True), indent=1, fmt="mmm yyyy")
        cell.fill = T.fill(T.PILL)
        cell.border = S.Border(left=pill, right=pill, top=pill, bottom=pill)
        S.add_name(wb, name, f"Dashboard!${L(c)}$2")
        dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73415", allow_blank=False)
        dv.prompt, dv.showInputMessage = "Type the first day of a month, e.g. 01/01/2025. Any date in the month works for 'from'.", True
        dv.add(cell.coordinate)
        ws.add_data_validation(dv)
    for (r, k, label, sheet, ref) in ((1, 10, "Metrics  ›", "Metrics", "A1"), (1, 11, "Settings  ›", "Settings", "A1"),
                                      (2, 10, "Guide  ›", "Guide", "A1"), (2, 11, "Feeds  ›", "Feed Service", "A1")):
        cell = T.put(ws, r, C(k), label, f=T.font(9, True, T.ACCENT), h="right")
        jump(cell, sheet, ref)

    # six headline cards = biggest improvements
    for k in range(6):
        c1, c2, r = C(2 * k), C(2 * k + 1), 3 + k
        T.box(ws, 4, c1, 6, c2)
        T.put(ws, 4, c1, f'=IF(Calc!${L(tc + 7)}${r}=1,Calc!${L(tc + 2)}${r},"—")', c2=c2, f=T.font(9, True, T.MUTED), v="bottom", indent=1, shrink=True)
        T.put(ws, 5, c1, f'=IF(Calc!${L(tc + 7)}${r}=1,IF(Calc!${L(tc + 4)}${r}<Calc!${L(tc + 3)}${r},"▼ ","▲ ")&IF(ISNUMBER(SEARCH("%",Calc!${L(tc + 6)}${r})),TEXT(ABS(Calc!${L(tc + 4)}${r}-Calc!${L(tc + 3)}${r})*100,"0")&" pts",TEXT(ABS(Calc!${L(tc + 5)}${r}),"0%")),"–")',
              c2=c2, f=T.font(24, True, T.GOOD, name=T.DISPLAY), indent=1)
        T.put(ws, 6, c1, f'=IF(Calc!${L(tc + 7)}${r}=1,TEXT(Calc!${L(tc + 3)}${r},Calc!${L(tc + 6)}${r})&"  →  "&TEXT(Calc!${L(tc + 4)}${r},Calc!${L(tc + 6)}${r}),"Add data to see wins")',
              c2=c2, f=T.font(8, color=T.MUTED), v="top", indent=1, shrink=True)

    # charts
    W, H = T.span_cm(0, 3) - 1.1, 7.4
    pos = [(8, 0), (8, 4), (8, 8), (25, 0), (25, 4), (25, 8)]
    for (title, kind, ss), (row, k) in zip(CHARTS, pos):
        T.box(ws, row, C(k), row + 15, C(k + 3))
        T.put(ws, row, C(k), title, c2=C(k + 3), f=T.font(11, True), indent=1)
        ch = LineChart() if kind == "line" else BarChart()
        for key, h in ss:
            col = 3 + series.index((key, h))
            ch.add_data(Reference(cs, min_col=col, min_row=2, max_row=2 + CHART_MONTHS), titles_from_data=True)
        ch.set_categories(Reference(cs, min_col=2, min_row=3, max_row=2 + CHART_MONTHS))
        for i, s in enumerate(ch.series):
            if kind == "line":
                s.graphicalProperties.line.solidFill = T.SERIES[i]
                s.graphicalProperties.line.width = 28575
                s.smooth = False
                s.marker.symbol = "none"
            else:
                s.graphicalProperties.solidFill = T.SERIES[i]
                s.graphicalProperties.line.noFill = True
        if kind == "bar":
            ch.gapWidth = 60
        T.style_chart(ch)
        ch.dispBlanksAs = "gap"
        if any("%" in h for _, h in ss):
            ch.y_axis.number_format, ch.y_axis.numFmt.sourceLinked = "0%", False
        ch.width, ch.height = W, H
        ws.add_chart(ch, f"{L(C(k))}{row + 1}")

    # pitch points
    T.box(ws, 42, C(0), 50, C(11))
    T.put(ws, 42, C(0), "Pitch points: copy these into your CV, pitch or interview notes", c2=C(11), f=T.font(11, True), indent=1)
    tot = {(m["src"]["key"], m["f"]["header"]): f"Metrics!$J${m['row']}" for m in metrics}
    cur = {(m["src"]["key"], m["f"]["header"]): f"Metrics!$F${m['row']}" for m in metrics}
    for k in range(5):
        r = 3 + k
        has, nm, bs, cr, ch_, fm = (f"Calc!${L(tc + i)}${r}" for i in (7, 2, 3, 4, 5, 6))
        T.put(ws, 43 + k, C(0), f'=IF({has}=1,"•   "&{nm}&": "&TEXT({bs},{fm})&" → "&TEXT({cr},{fm})&" ("&IF(ISNUMBER(SEARCH("%",{fm})),TEXT(ABS({cr}-{bs})*100,"0")&" points",TEXT(ABS({ch_}),"0%"))&IF({cr}<{bs}," lower"," higher")&")","")', c2=C(11), f=T.font(10), indent=1)
    sl, mn = tot[("cancellations", "Slots refilled")], tot[("cancellations", "Minutes recovered")]
    T.put(ws, 48, C(0), f'=IF(N({sl})=0,"","•   Refilled "&TEXT({sl},"#,##0")&" cancelled appointment slots, recovering "&TEXT({mn}/60,"#,##0")&" clinic hours"&IF(N(set_cost_slot)>0," (about £"&TEXT({sl}*set_cost_slot,"#,##0")&" of capacity)",""))', c2=C(11), f=T.font(10), indent=1)
    dm, dc, dw = tot[("workqueue", "Duplicates merged")], tot[("workqueue", "Duplicates closed")], tot[("workqueue", "Dup. waiting list entries")]
    ms_ = tot[("messages", "Messages resolved")]
    T.put(ws, 49, C(0), f'=IF(N({dm})+N({dc})+N({dw})+N({ms_})=0,"","•   Cleaned "&TEXT(N({dm})+N({dc}),"#,##0")&" duplicate referrals and "&TEXT(N({dw}),"#,##0")&" duplicate waiting list entries, and resolved "&TEXT(N({ms_}),"#,##0")&" incomplete patient messages")', c2=C(11), f=T.font(10), indent=1)
    adv = cur[("requests", "Advice documented %")]
    T.put(ws, 50, C(0), f'=IF(NOT(ISNUMBER({adv})),"","•   Kept a dated record of patient requests, with advice documented in "&TEXT({adv},"0%")&" of cases, protecting the service if a claim is made later")', c2=C(11), f=T.font(10), indent=1)

    # value tiles
    T.put(ws, 52, C(0), "Value created to date", c2=C(11), f=T.font(11, True), indent=1)
    t_sl, t_mn = tot[("cancellations", "Slots refilled")], tot[("cancellations", "Minutes recovered")]
    tiles = [("Slots refilled", f"=N({t_sl})", "#,##0", "green"),
             ("Clinic hours recovered", f"=N({t_mn})/60", "#,##0", "green"),
             ("Duplicate referrals cleaned", f"=N({dm})+N({dc})", "#,##0", "blue"),
             ("Dup. waiting list entries", f"=N({dw})", "#,##0", "blue"),
             ("Messages resolved", f"=N({ms_})", "#,##0", "amber"),
             ("Est. value of refilled slots", f'=IF(N(set_cost_slot)>0,N({t_sl})*set_cost_slot,"Set £ in Settings")', "£#,##0", "amber")]
    for i, (label, f_, fm, tone) in enumerate(tiles):
        c1, c2 = C(2 * i), C(2 * i + 1)
        bg, fg = T.TILES[tone]
        T.box(ws, 53, c1, 55, c2, color=bg, edge=bg)
        T.put(ws, 53, c1, label, c2=c2, f=T.font(9, True, fg), v="bottom", indent=1, shrink=True)
        T.put(ws, 54, c1, f_, r2=55, c2=c2, f=T.font(22, True, fg, name=T.DISPLAY), indent=1, fmt=fm, shrink=True)
    T.put(ws, 57, C(0), "Figures come from your own trackers. Quote the periods shown at the top (baseline and current).",
          c2=C(11), f=T.font(8, italic=True, color=T.MUTED), indent=1)

    # guide
    gd = wb.create_sheet("Guide")
    light_band(gd, "How to use the Service Impact tracker", "Short, plain steps.", 3)
    gd.column_dimensions["A"].width = 4
    gd.column_dimensions["B"].width = 110
    steps = [("h", "Each month (about 3 minutes)"),
             ("1", "Open each tracker. On its Feed sheet, select A5 down to the last month and copy (Ctrl+C)."),
             ("2", "Open this file, go to the matching 'Feed ...' sheet, click A5, press Ctrl+Alt+V, choose Values, click OK."),
             ("3", "On 'Feed Service', type your core figures (referrals, waiting list, average wait, % seen in target, DNA rate, utilisation, attended)."),
             ("4", "On the Dashboard choose the Baseline period (before your changes) and the Current period (recent months)."),
             ("5", "Read the six headline cards and the pitch points. Every line is calculated from your own data."),
             ("h", "Good to know"),
             ("-", "Months are matched by date, so you can paste a longer or shorter list at any time."),
             ("-", "Blank months are ignored. Averages only use months that have data."),
             ("-", "If a newer version of this file is issued: copy each Feed sheet (A5 downwards) and the Settings values across, using Paste Values."),
             ("h", "Information governance and file safety"),
             ("-", "This is an analysis aid, not your booking system or official waiting-list record. Compare it with your main system regularly."),
             ("-", "This is a plain .xlsx file. It contains no macros, scripts, add-ins, external links, data connections or embedded objects."),
             ("-", "It holds counts and averages only. Do not add patient names or identifiers here."),
             ("-", "Save and share only on your organisation-approved storage. Follow your local information governance policy."),
             ("-", "Demo figures are fictional." if demo else "Check each figure against your source before quoting it.")]
    r = 4
    for k, text in steps:
        if k == "h":
            r += 1
            gd.cell(r, 1, text).font = T.font(11, True, "003087")
            r += 1
            continue
        gd.cell(r, 1, k).font = T.font(10, True, INPUT_HEAD)
        gd.cell(r, 2, text).font = T.font(10)
        gd.cell(r, 2).alignment = S.align(wrap=True, v="top")
        r += 1
    gd.sheet_view.showGridLines = False

    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    order = ["Dashboard", "Metrics"] + [sheet_name(s) for s in SOURCES] + ["Settings", "Guide", "Calc"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for w in wb.worksheets:
        w.sheet_view.tabSelected = w.title == "Dashboard"
    wb.properties.title = "Service Impact Tracker"
    wb.properties.creator = "clinic-efficiency-manager"
    wb.calculation.fullCalcOnLoad = True
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
