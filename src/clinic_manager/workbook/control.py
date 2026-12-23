"""Control charts: has a figure really changed, or is it moving up and down as usual?

The rules are those in NHS England's "Making Data Count" guides, for an XmR chart:
  * the middle line is the average; the limits are the average plus or minus 2.66 x the average change between one
    month and the next (3 / 1.128 = 2.66: Mohammed and others 2008, "Plotting basic control charts: tutorial notes")
  * four signs of real change: a month outside the limits; a run of months on one side of the average; six months
    rising or falling; two of three months in the outer third on the same side
  * fewer than 15 months is too early to say
write_block() lays out these rules as plain formulas. The main workbook uses one block (the measure picked on the
Control Chart sheet) and the Clinic Service Tracker one block per measure, so both follow exactly the same rules.
"""
from __future__ import annotations

import re

from openpyxl.chart import LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation

from . import metrics as M
from . import styles as S

SHEET = "Control Chart"
SPAN = 24                 # months looked at
NEED = 15                 # months needed before the limits mean anything
STEPS = 5                 # six months rising = five rises in a row
LIMIT = 2.66
TINY = "1E-9"             # computer rounding is not a change

# one row per month. "raw" columns follow the calendar; the others close up the gaps, so a month with no figure breaks no run
COLS = ("pos", "value", "move", "side", "run", "climb", "outer", "up", "down", "run_all", "climb_all", "in_up", "in_down",
        "sign_up", "sign_down", "mark_up", "mark_down")
HEADS = ("No.", "Figure", "Change", "Side", "Run", "Rising / falling", "Outer third", "Sign up", "Sign down", "Whole run", "Whole climb",
         "In a sign up", "In a sign down", "Month: sign up", "Month: sign down", "Month: marked up", "Month: marked down")
STATS = ("n", "centre", "width", "median", "last_row", "up", "down", "up_3", "down_3")
STAT_HEADS = ("Months with a figure", "Middle line", "Limit distance", "Median", "Latest row", "Latest: sign up", "Latest: sign down",
              "Last 3 months: sign up", "Last 3 months: sign down")


def write_block(ws, first: int, left: int, raw_col: str, shift: str, *, zero_centre: bool = False, put=None) -> dict[str, str]:
    """Write the rules for SPAN months. The figures are in column raw_col of the same rows ("" = no figure).

    Header row = first - 1; leave the rows above it and the two rows below the block free of numbers.
    zero_centre: for a month-to-month change, where "no change" is 0 and not the average.
    Returns absolute addresses (no sheet name): one per STATS key, and "col:<name>" -> column letter.
    """
    put = put or (lambda r, c, v: ws.cell(r, c, v))
    last = first + SPAN - 1
    L = {k: S.col(left + i) for i, k in enumerate(COLS)}
    stat_col = left + len(COLS)
    st = {k: f"${S.col(stat_col + 1)}${first + i}" for i, k in enumerate(STATS)}
    rng = lambda k: f"${L[k]}${first}:${L[k]}${last}"
    raw = f"${raw_col}${first}:${raw_col}${last}"
    n, mid, w = st["n"], st["centre"], st["width"]
    for i, h in enumerate(HEADS):
        put(first - 1, left + i, h)
    for i in range(SPAN):
        r = first + i
        c = {k: f"{v}{r}" for k, v in L.items()}
        p = {k: f"{v}{r - 1}" for k, v in L.items()}
        x = {k: f"{v}{r + 1}" for k, v in L.items()}
        v = c["value"]
        two_of_three = lambda s, a, b: f'AND({c["outer"]}={s},COUNTIF({L["outer"]}{max(first, r + a)}:{L["outer"]}{min(last, r + b)},{s})>=2)'
        sign = lambda s, out: (f'=IF({v}="","",IF({n}<{NEED},0,IF(OR({out},AND({c["side"]}={s},{c["run"]}>={shift}),'
                               f'{s}*{c["climb"]}>={STEPS},{two_of_three(s, -2, 0)}),1,0)))')
        part = lambda s, k: (f'=IF({v}="","",IF({n}<{NEED},0,IF(OR({c[k]}=1,AND({c["side"]}={s},{c["run_all"]}>={shift}),{s}*{c["climb_all"]}>={STEPS},'
                             f'AND(N({x["climb"]})={s},{s}*N({x["climb_all"]})>={STEPS}),{two_of_three(s, -2, 2)}),1,0)))')
        cells = {
            "pos": f'=IF(ISNUMBER({raw_col}{r}),COUNT(${raw_col}${first}:{raw_col}{r}),"")',
            "value": f'=IF({i + 1}>{n},"",INDEX({raw},MATCH({i + 1},{rng("pos")},0)))',
            "move": f'=IF(AND(ISNUMBER({v}),ISNUMBER({p["value"]})),ABS({v}-{p["value"]}),"")' if i else '=""',
            "side": f'=IF({v}="","",IF(ABS({v}-{mid})<{TINY},0,SIGN({v}-{mid})))',
            "run": f'=IF({v}="","",IF({c["side"]}=0,0,' + (f'IF({c["side"]}={p["side"]},{p["run"]}+1,1)))' if i else "1))"),
            "climb": (f'=IF({v}="","",IF(ABS({v}-{p["value"]})<{TINY},0,IF({v}>{p["value"]},MAX(0,{p["climb"]})+1,MIN(0,{p["climb"]})-1)))'
                      if i else f'=IF({v}="","",0)'),
            "outer": f'=IF({v}="","",IF(ABS({v}-{mid})>{w}*2/3+{TINY},{c["side"]},0))',
            "up": sign(1, f"{v}>{mid}+{w}+{TINY}"),
            "down": sign(-1, f"{v}<{mid}-{w}-{TINY}"),
            "run_all": f'=IF({v}="","",IF(AND(ISNUMBER({x["side"]}),{c["side"]}={x["side"]}),{x["run_all"]},{c["run"]}))',
            "climb_all": f'=IF({v}="","",IF(N({x["climb"]})*{c["climb"]}>0,{x["climb_all"]},{c["climb"]}))',
            "in_up": part(1, "up"),
            "in_down": part(-1, "down"),
            **{f"{a}_{b}": f'=IF({c["pos"]}="","",INDEX({rng(src + b)},{c["pos"]}))'
               for a, src in (("sign", ""), ("mark", "in_")) for b in ("up", "down")},
        }
        for j, k in enumerate(COLS):
            put(r, left + j, cells[k])
    recent = lambda k: f'=COUNTIF(${L[k]}${last - 2}:${L[k]}${last},1)'
    latest = lambda k: f'=IF({st["last_row"]}=0,0,INDEX({rng(k)},{st["last_row"]}))'
    stats = {
        "n": f"=COUNT({raw})",
        "centre": "=0" if zero_centre else f'=IF({n}=0,"",AVERAGE({raw}))',
        "width": f'=IF({n}<2,0,{LIMIT}*AVERAGE({rng("move")}))',
        "median": f'=IF({n}=0,"",MEDIAN({raw}))',
        "last_row": f'=IF({n}=0,0,MATCH({n},{rng("pos")},0))',
        "up": latest("sign_up"), "down": latest("sign_down"), "up_3": recent("sign_up"), "down_3": recent("sign_down"),
    }
    for i, k in enumerate(STATS):
        put(first + i, stat_col, STAT_HEADS[i])
        put(first + i, stat_col + 1, stats[k])
    return st | {f"col:{k}": v for k, v in L.items()} | {"next_col": stat_col + 2}


# ============================================================ the Control Chart sheet (main workbook)
TEAM = "Workforce figures are for the whole team, whichever clinic is picked."
CARRY = "Most patients waiting this month were also waiting last month, so this figure moves slowly and can stay on one side of its average without a real change. Read its signs with care."
FROM_REF = "Counted from the original referral date, so past months stay comparable."
LIST_NOTE = "This is the change in the list each month, not its size: above 0 means it grew. The middle line is 0 because a steady list does not change."
WEEKS_ON_LIST = f"({{A}}*{{m:wl_total}}-SUMIFS(ref_date,{M.WL})+SUMIFS(ref_date,{M.OFF}))/7"
SEEN_IN_MONTH = 'ref_seen_stop,">="&{S},ref_seen_stop,"<="&{E},ref_location,{C}'
PLAIN = "0"               # a plain count: nothing to divide by
# key, name, unit, top of the sum, bottom of the sum, what the bottom counts, "lower" / "higher" / KPI whose Settings row decides, KPI with the target, note
MEASURES = [
    ("net_change", "Waiting list: change each month", "count", "{m:net_change}", PLAIN, "", "lower", None, LIST_NOTE),
    ("avg_wait_wks", "Average wait, still waiting (weeks, from referral)", "weeks", WEEKS_ON_LIST, "{m:wl_total}", "patients waiting", "lower", None, CARRY),
    ("pct_within", "Within target, still waiting (from referral)", "pct", "{m:wl_total}-{m:wl_over}", "{m:wl_total}", "patients waiting", "pct_within", "pct_within", FROM_REF + " " + CARRY),
    ("wait_seen_clock", "Average wait of patients seen (weeks)", "weeks", f'SUMIFS(ref_clock_to_seen,{SEEN_IN_MONTH})/7',
     f'COUNTIFS(ref_clock_to_seen,">-99999",{SEEN_IN_MONTH})', "patients seen", "wait_seen_wks", "wait_seen_wks", ""),
    ("pct_seen_in_target", "Seen within target", "pct", f'COUNTIFS({SEEN_IN_MONTH},ref_seen_in_target,"Yes")', "{m:first_seen}", "patients seen", "pct_seen_in_target", "pct_seen_in_target", ""),
    ("referrals", "Referrals received", "count", "{m:referrals}", PLAIN, "", "referrals", "referrals", ""),
    ("first_seen", "New patients seen", "count", "{m:first_seen}", PLAIN, "", "first_seen", "first_seen", ""),
    ("dna_rate", "Missed appointments (DNA rate)", "pct", "{m:dna}", "{m:attended}+{m:dna}", "visits", "dna_rate", "dna_rate", ""),
    ("pt_cancel_rate", "Cancelled by patient", "pct", "{m:pt_cancel}", "{m:appts}", "appointments", "pt_cancel_rate", "pt_cancel_rate", ""),
    ("svc_cancel_rate", "Cancelled by service", "pct", "{m:svc_cancel}", "{m:appts}", "appointments", "svc_cancel_rate", "svc_cancel_rate", ""),
    ("slot_util", "Booked slots used", "pct", "{m:attended}", "{m:attended}+{m:slots_lost}", "slots", "slot_util", "slot_util", ""),
    ("triage_on_time", "Triaged on time", "pct", f'COUNTIFS({M.IN_M_REF},ref_triage_ok,"Yes")', "{m:triage_n}", "referrals", "triage_on_time", "triage_on_time",
     "By the month the referral was received."),
    ("sickness_pct", "Sickness absence", "pct", "{m:sick_hrs}", "{m:contracted}", "contracted hours", "sickness_pct", "sickness_pct", TEAM),
    ("staff_avail", "Staff availability", "pct", "{m:available}", "{m:contracted}", "contracted hours", "staff_avail", "staff_avail", TEAM),
]
DEFAULT = "dna_rate"
TOP = M.LAST + 10         # workings start here on Chart Data, under the monthly table
RAW1 = TOP + 5            # first month
RAW_N = RAW1 + SPAN - 1
VERDICTS = ("No real change", "Real change, for the better", "Real change, for the worse", "Too early to say")
TARGETS = ("Will usually meet it", "Will usually miss it", "Hit or miss by chance")
_TPL = {m[0]: m[3] for m in M.METRICS}


def _formula(tpl: str, row: int) -> str:
    """A monthly metric with every {m:other} written out in full, for the clinic picked on this sheet."""
    while "{m:" in tpl:
        tpl = re.sub(r"\{m:(\w+)\}", lambda m: f"({_TPL[m.group(1)]})", tpl)
    rep = {"S": f"$A{row}", "E": f"$B{row}", "A": f"$B{row}", "C": "cc_crit"}
    return re.sub(r"\{([SEAC])\}", lambda m: rep[m.group(1)], tpl)


def _workings(wb) -> dict[str, str]:
    """Everything the sheet shows, worked out under the monthly table on Chart Data. Only the picked measure is calculated."""
    ws = wb[M.CHART_SHEET]
    q = S.qs(M.CHART_SHEET) + "!"

    def put(r, c, v, fmt=None, bold=False):
        cell = ws.cell(r, c, S.xl(v) if isinstance(v, str) and v.startswith("=") else v)
        cell.font = S.font(9, bold, S.MUTED if not bold else S.INK_2)
        if fmt:
            cell.number_format = fmt
        return cell

    ws.cell(TOP - 1, 1, "Workings for the Control Chart sheet. Nothing here needs editing. #N/A means: draw no point.").font = S.font(10, True, S.TEAL)
    kpi = lambda what, k: f"{what}_{k}" if k else '""'
    count_only = "IF(cc_no=0,0,INDEX(cc_plain,cc_no))"
    blank_is_none = lambda k: f'IF(tgt_{k}="","",tgt_{k})' if k else '""'
    named = {
        "cc_no": f'=IFERROR(MATCH(cc_measure,cc_names,0),0)',
        "cc_crit": '=IF(OR(cc_clinic="All",cc_clinic=""),"*",cc_clinic)',
        # a month counts once it has ended; months before the first record are left out, not shown as nought
        "cc_end": "=MIN(DATE(YEAR(sel_month),MONTH(sel_month),1),EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),-1))",
        # a plain count has nothing to divide by, so for one clinic it starts at that clinic's own first referral. 0 = no referral at all
        "cc_from": f'=IF(COUNT(ref_date)=0,0,IF(OR({count_only}=0,cc_crit="*"),AGGREGATE(15,6,ref_date,1),IFERROR(MINIFS(ref_date,ref_location,cc_crit),0)))',
        "cc_first": f'=IF(cc_from=0,IF({count_only}=1,EDATE(cc_end,1),0),MAX(DATE(YEAR(set_start_month),MONTH(set_start_month),1),EOMONTH(cc_from,-1)+1))',
        "cc_shift": "=IF(ISNUMBER(set_shift_months),MAX(5,MIN(12,ROUND(set_shift_months,0))),7)",
        "cc_dir": "=IF(cc_no=0,\"info\",CHOOSE(cc_no," + ",".join(f'"{d}"' if d in ("lower", "higher") else kpi("dir", d) for *_, d, _, _ in MEASURES) + "))",
        "cc_target": '=IF(OR(cc_no=0,cc_dir="info"),"",CHOOSE(cc_no,' + ",".join(blank_is_none(t) for *_, t, _ in MEASURES) + "))",
    }
    for i, (name, f) in enumerate(named.items()):
        put(TOP, 1 + 2 * i, name[3:])
        put(TOP, 2 + 2 * i, f, "mmm yyyy" if name in ("cc_end", "cc_first") else None)
        S.add_name(wb, name, f"{q}${S.col(2 + 2 * i)}${TOP}")
    # the list of measures, to the right of the workings
    heads = ["Start", "End", "Label", "Top of the sum", "Out of", "Figure"]
    for j, h in enumerate(heads):
        put(RAW1 - 1, 1 + j, h, bold=True)
    choose = lambda i, r: "CHOOSE(cc_no," + ",".join(_formula(m[i], r) for m in MEASURES) + ")"
    for i in range(SPAN):
        r = RAW1 + i
        put(r, 1, f"=EDATE(cc_end,{i - SPAN + 1})", "dd/mm/yyyy")
        put(r, 2, f"=EOMONTH(A{r},0)", "dd/mm/yyyy")
        put(r, 3, f'=TEXT(A{r},"mmm yy")')
        # the first month of a list has no month before it to compare with
        used = f'OR(cc_no=0,A{r}<cc_first,AND(cc_no=1,A{r}=cc_first))'
        put(r, 4, f'=IF({used},"",{choose(3, r)})')
        put(r, 5, f'=IF({used},"",{choose(4, r)})')
        # a record that holds an error leaves its month out, and the sheet says so (cc_errors)
        put(r, 6, f'=IF({used},"",IF(ISERROR(D{r}+E{r}),"",IF(INDEX(cc_plain,cc_no)=1,D{r},IF(E{r}=0,"",D{r}/E{r}))))')
    b = write_block(ws, RAW1, 7, "F", "cc_shift", put=lambda r, c, v: put(r, c, v, bold=r < RAW1))
    # a month-to-month change is judged against 0
    mid = b["centre"].replace("$", "")
    ws[mid] = "=IF(cc_no=1,0," + str(ws[mid].value)[1:] + ")"
    c0 = b["next_col"] + 1
    out = {k: q + v for k, v in b.items() if k in STATS}

    # chart lines. Percentages are drawn as 0 to 100 because one axis cannot switch between 5% and 12 weeks
    lines = ["Figure", "Middle line", "Upper limit", "Lower limit", "Target", "Unusual: better", "Unusual: worse", "Unusual: no better or worse"]
    for j, h in enumerate(lines):
        put(RAW1 - 1, c0 + j, h, bold=True)
    pct, enough = "INDEX(cc_pct,cc_no)=1", f'{b["n"]}>={NEED}'
    scale = lambda v: f"{v}*IF({pct},100,1)"
    middle = f'IF({enough},{b["centre"]},{b["median"]})'
    up, down = b["col:mark_up"], b["col:mark_down"]
    low, high = "cc_low", "cc_high"
    for i in range(SPAN):
        r = RAW1 + i
        have, on = f"ISNUMBER(F{r})", f'AND({b["n"]}>0,A{r}>=cc_first)'
        good = f'IF(cc_dir="lower",{down}{r},{up}{r})'
        bad = f'IF(cc_dir="lower",{up}{r},{down}{r})'
        info = 'cc_dir="info"'
        fig = scale(f"F{r}")
        vals = [f"IF({have},{fig},NA())", f"IF({on},{scale(middle)},NA())",
                f"IF(AND({on},{enough}),{scale(high)},NA())", f"IF(AND({on},{enough}),{scale(low)},NA())",
                f"IF(AND({on},ISNUMBER(cc_target)),{scale('cc_target')},NA())",
                f"IF({have},IF(AND(NOT({info}),{good}=1,{bad}=0),{fig},NA()),NA())",
                f"IF({have},IF(AND(NOT({info}),{bad}=1),{fig},NA()),NA())",
                f"IF({have},IF(AND({info},{up}{r}+{down}{r}>0),{fig},NA()),NA())"]
        for j, v in enumerate(vals):
            put(r, c0 + j, "=" + v)
    s0 = c0 + len(lines) + 1
    # limits as shown: a rate cannot pass 0% or 100%, and only the change in the list can be below 0
    extra = {"cc_low": f'=IF({b["n"]}=0,"",IF(cc_no=1,{b["centre"]}-{b["width"]},MAX(0,{b["centre"]}-{b["width"]})))',
             "cc_high": f'=IF({b["n"]}=0,"",IF({pct},MIN(1,{b["centre"]}+{b["width"]}),{b["centre"]}+{b["width"]}))',
             "cc_good": f'=IF(cc_dir="info",0,IF(cc_dir="lower",{b["down"]},{b["up"]}))',
             "cc_bad": f'=IF(cc_dir="info",0,IF(cc_dir="lower",{b["up"]},{b["down"]}))',
             "cc_fmt": '=IF(cc_no=0,"0",INDEX(cc_fmts,cc_no))',
             "cc_errors": f"=SUMPRODUCT(1-(1-ISERROR(D{RAW1}:D{RAW_N}))*(1-ISERROR(E{RAW1}:E{RAW_N})))",
             "cc_at": f'=IF({b["n"]}=0,1,{b["last_row"]})'}
    for i, (name, f) in enumerate(extra.items()):
        put(RAW1 + i, s0, name[3:])
        put(RAW1 + i, s0 + 1, f)
        S.add_name(wb, name, f"{q}${S.col(s0 + 1)}${RAW1 + i}")
    m0 = s0 + 3
    for j, h in enumerate(("Measure", "Is %", "Plain count", "Format", "Counts", "Note")):
        put(RAW1 - 1, m0 + j, h, bold=True)
    for i, (_, name, unit, _, den, counts, _, _, note) in enumerate(MEASURES):
        fmt = "+#,##0;-#,##0;0" if i == 0 else S.TEXT_FORMATS[unit]
        for j, v in enumerate((name, int(unit == "pct"), int(den == PLAIN), fmt, counts, note)):
            put(RAW1 + i, m0 + j, v)
    end = RAW1 + len(MEASURES) - 1
    for j, name in enumerate(("cc_names", "cc_pct", "cc_plain", "cc_fmts", "cc_counts", "cc_notes")):
        S.add_name(wb, name, f"{q}${S.col(m0 + j)}${RAW1}:${S.col(m0 + j)}${end}")
    for cc in range(M.FIRST_METRIC_COL + len(M.METRICS), m0 + 6):
        ws.column_dimensions[S.col(cc)].width = 11
    return out | {"lines": c0, "block": b}


def _why(b: dict[str, str], up: bool) -> str:
    """Which of the four signs shows in the latest month, in words."""
    q = S.qs(M.CHART_SHEET) + "!"
    at = lambda k: f"INDEX({q}${b['col:' + k]}${RAW1}:${b['col:' + k]}${RAW_N},{q}{b['n']})"
    s, side = (1, "above") if up else (-1, "below")
    mid, w = q + b["centre"], q + b["width"]
    beyond = f"{at('value')}>{mid}+{w}+{TINY}" if up else f"{at('value')}<{mid}-{w}-{TINY}"
    return (f'IF({beyond},"; {side} the {"upper" if up else "lower"} limit","")'
            f'&IF(AND({at("side")}={s},{at("run")}>=cc_shift),"; "&{at("run")}&" months in a row {side} the middle line","")'
            f'&IF({s}*{at("climb")}>={STEPS},"; "&(1+ABS({at("climb")}))&" months in a row {"rising" if up else "falling"}","")'
            f'&IF({q}{b["up" if up else "down"]}*({at("outer")}={s})*(COUNTIF(INDEX({q}${b["col:outer"]}${RAW1}:${b["col:outer"]}${RAW_N},MAX(1,{q}{b["n"]}-2)):{at("outer")},{s})>=2)=1,'
            f'"; two of the last three months close to or past the {"upper" if up else "lower"} limit","")')


def build_control_chart(wb) -> None:
    ws = wb.create_sheet(SHEET)
    # the two pickers come first: the workings read them
    S.add_name(wb, "cc_measure", f"{S.qs(SHEET)}!$C$4")
    S.add_name(wb, "cc_clinic", f"{S.qs(SHEET)}!$C$5")
    w = _workings(wb)
    b = w["block"]
    q = S.qs(M.CHART_SHEET) + "!"
    ws.sheet_properties.tabColor = S.NAVY
    ws.sheet_view.showGridLines = False
    for c, width in zip("ABCDEFGHI", (2, 24, 26, 16, 16, 16, 22, 16, 2)):
        ws.column_dimensions[c].width = width
    S.page_fill(ws, 76, 9)
    S.title_band(ws, "Control Chart", "Has a figure really changed, or is it moving up and down as usual? Pick a measure and a clinic.", 9)

    def line(r, label, f, *, size=10, bold=False, color=S.INK, height=20, wrap=False):
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        a = ws.cell(r, 2, label)
        a.font, a.alignment = S.font(9, True, S.INK_2), S.align(indent=1, v="center")
        c = ws.cell(r, 3, S.xl(f) if f.startswith("=") else f)
        c.font, c.alignment = S.font(size, bold, color), S.align(indent=1, wrap=wrap)
        for cc in range(2, 9):
            ws.cell(r, cc).fill = S.fill(S.WHITE)
            ws.cell(r, cc).border = S.Border(bottom=S.thin)
        ws.row_dimensions[r].height = height
        return c

    default = next(m[1] for m in MEASURES if m[0] == DEFAULT)
    for r, label, v, src, tip in ((4, "Measure  ›", default, "cc_names", "Pick the figure to look at."),
                                  (5, "Clinic / locality  ›", "All", "list_loc_filter", "Pick one clinic, or All.")):
        c = line(r, label, v, size=11, bold=True, color=S.NAVY, height=24)
        for cc in range(3, 9):
            ws.cell(r, cc).fill = S.fill(S.INPUT_FILL)
        c.protection = Protection(locked=False)
        dv = DataValidation(type="list", formula1=src, allow_blank=False, showErrorMessage=True, showInputMessage=True)
        dv.prompt, dv.promptTitle = tip, label[:-3]
        ws.add_data_validation(dv)
        dv.add(c.coordinate)
    n, fmt = w["n"], "cc_fmt"
    show = lambda v: f"TEXT({v},{fmt})"
    fig = lambda i: f"INDEX({q}$F${RAW1}:$F${RAW_N},{i})"
    month = lambda i: f"INDEX({q}$C${RAW1}:$C${RAW_N},{i})"
    verdict = line(7, "What it means", f'=IF(cc_no=0,"Pick a measure from the list.",IF({n}=0,"No figures for this measure and clinic.",IF({n}<{NEED},"{VERDICTS[3]}",'
                   f'IF({w["up"]}+{w["down"]}=0,"{VERDICTS[0]}",IF(cc_dir="info",IF({w["up"]}=1,"Real change: higher than usual","Real change: lower than usual"),'
                   f'IF(cc_bad=1,"{VERDICTS[2]}","{VERDICTS[1]}"))))))', size=15, bold=True, height=30)
    line(8, "Why", f'=IF(OR(cc_no=0,{n}=0),"–",IF({n}<{NEED},"Limits need {NEED} months of figures. There "&IF({n}=1,"is 1","are "&{n})&" so far. The chart shows the median (the middle month) instead.",'
         f'IF({w["up"]}+{w["down"]}=0,"The latest month is within the usual range and shows none of the four signs of change.",'
         f'"Latest month: "&MID(IF(cc_dir="higher",{_why(b, False)}&{_why(b, True)},{_why(b, True)}&{_why(b, False)}),3,400)&"."'
         f'&IF(AND(cc_dir<>"info",{w["up"]}+{w["down"]}=2)," Signs point both ways, so the one for the worse decides.",""))))', wrap=True, height=42)
    # the target is compared with the unclipped limits
    lo, hi = f'({w["centre"]}-{w["width"]})', f'({w["centre"]}+{w["width"]})'
    line(9, "Target", f'=IF(OR(cc_no=0,{n}=0),"–",IF(NOT(ISNUMBER(cc_target)),"This measure has no target.",IF(cc_dir="lower","≤ ","≥ ")&{show("cc_target")}&":  "&IF({n}<{NEED},"{VERDICTS[3]}",'
         f'IF(cc_dir="lower",IF({hi}<=cc_target+{TINY},"{TARGETS[0]}",IF({lo}>cc_target+{TINY},"{TARGETS[1]}","{TARGETS[2]}")),'
         f'IF({lo}>=cc_target-{TINY},"{TARGETS[0]}",IF({hi}<cc_target-{TINY},"{TARGETS[1]}","{TARGETS[2]}")))'
         f'&IF({w["up"]}+{w["down"]}>0,". The figure is changing, so this may not hold.",", if nothing changes."))))', bold=True)
    line(10, "Latest month", f'=IF(OR(cc_no=0,{n}=0),"–",{month("cc_at")}&":  "&{show(fig("cc_at"))}'
         f'&IF(INDEX(cc_plain,cc_no)=1,"","  (out of "&TEXT(INDEX({q}$E${RAW1}:$E${RAW_N},cc_at),"#,##0")&" "&INDEX(cc_counts,cc_no)&")"))')
    line(11, "Usual range", f'=IF(OR(cc_no=0,{n}<{NEED}),"–",{show("cc_low")}&" to "&{show("cc_high")}&"   (middle line "&{show(w["centre"])}&", from "&{n}&" months)")')
    line(12, "Please note", '=IF(cc_no=0,"",IF(cc_errors>0,"LEFT OUT: "&cc_errors&IF(cc_errors=1," month where a record holds"," months where records hold")&" an error such as #N/A or #VALUE!. ","")'
         '&INDEX(cc_notes,cc_no)&IF(cc_end<EDATE(TODAY(),-2)," Ends at the Report month picked on the Dashboard."," Follows the Report month on the Dashboard."))', color=S.INK_2, wrap=True, height=42)
    for text, tone in ((VERDICTS[1], "good"), (VERDICTS[2], "bad"), (VERDICTS[3], "info"), (VERDICTS[0], "info")):
        bg, fg = S.STATUS[tone]
        ws.conditional_formatting.add("C7:H7", FormulaRule(formula=[f'$C$7="{text}"'], fill=S.fill(bg), font=S.font(15, True, fg)))

    ws.add_chart(_chart(wb[M.CHART_SHEET], w["lines"]), "B14")
    for r in range(14, 39):              # fixed heights: the chart must end above its key in every program
        ws.row_dimensions[r].height = 15
    key = ws.cell(37, 2, '=IF(cc_no=0,"",IF(INDEX(cc_pct,cc_no)=1,"Per cent. ","")&"Dashed lines: the usual range. ▲ unusual, better.  ◆ unusual, worse.  ■ unusual, neither. A month that has not ended is left out.")')
    key.font, key.alignment = S.font(9, italic=True, color=S.INK_2), S.align(indent=1)

    # ---- the figures behind the chart
    heads = ("Month", "Figure", "Count", "Out of", "Unusual?")
    for j, h in enumerate(heads):
        c = ws.cell(39, 2 + j, h)
        c.font, c.fill, c.alignment = S.font(9, True, S.WHITE), S.fill(S.HEADER_CALC), S.align("center")
    up, down = b["col:mark_up"], b["col:mark_down"]
    for i in range(SPAN):
        r, s = 40 + i, RAW1 + i
        ref = lambda c: f"{q}{c}{s}"
        # weeks added together mean nothing to a reader, so "Count" stays empty for them
        vals = (f"={ref('C')}", f'=IF(ISNUMBER({ref("F")}),{show(ref("F"))},"–")',
                f'=IF(AND(ISNUMBER({ref("F")}),cc_no>0),IF(INDEX(cc_fmts,cc_no)="{S.TEXT_FORMATS["weeks"]}","–",{ref("D")}),"–")',
                f'=IF(ISNUMBER({ref("F")}),IF(INDEX(cc_plain,cc_no)=1,"–",{ref("E")}),"–")',
                f'=IF(ISNUMBER({ref("F")}),IF({ref(up)}+{ref(down)}=0,"",IF(cc_dir="info","■ Unusual",IF(IF(cc_dir="lower",{ref(up)},{ref(down)})=1,"◆ Worse","▲ Better"))),"")')
        for j, v in enumerate(vals):
            c = ws.cell(r, 2 + j, S.xl(v))
            c.font, c.fill, c.border, c.alignment = S.font(9), S.fill(S.WHITE), S.Border(bottom=S.thin), S.align("center")
            c.number_format = "#,##0"
    for sym, tone in (("◆", "bad"), ("▲", "good"), ("■", "info")):
        bg, fg = S.STATUS[tone]
        ws.conditional_formatting.add(f"F40:F{39 + SPAN}", FormulaRule(formula=[f'LEFT($F40,1)="{sym}"'], fill=S.fill(bg), font=S.font(9, True, fg)))

    # ---- the four signs
    ws.cell(65, 2, "THE FOUR SIGNS OF REAL CHANGE").font = S.font(9, True, S.TEAL)
    signs = ('A month outside the usual range.', '=cc_shift&" or more months in a row on one side of the middle line (change this number in Settings)."',
             "Six months in a row rising, or six falling.", "Two of three months close to the same edge of the usual range (in the outer third).",
             "The usual range is worked out from how much the figure normally moves between one month and the next. Even with no real change, about 2 months in 100 will show a sign.",
             "One extreme month widens the range. Nothing is taken out for you. Method: NHS England, Making Data Count.")
    for i, t in enumerate(signs):
        ws.merge_cells(start_row=66 + i, start_column=2, end_row=66 + i, end_column=8)
        c = ws.cell(66 + i, 2, t)
        c.font, c.alignment = S.font(9, color=S.INK_2), S.align(indent=1, wrap=True)
        ws.row_dimensions[66 + i].height = 26 if len(t) > 130 else 16
    ws.freeze_panes = "A6"
    ws.protection.sheet = True
    ws.protection.formatColumns = ws.protection.formatRows = False


def _chart(data, c0: int) -> LineChart:
    from .dashboard import _style_chart
    ch = LineChart()
    ch.add_data(Reference(data, min_col=c0, max_col=c0 + 7, min_row=RAW1 - 1, max_row=RAW_N), titles_from_data=True)
    ch.set_categories(Reference(data, min_col=3, min_row=RAW1, max_row=RAW_N))
    looks = ((S.SERIES[0], 25400, None), (S.INK_2, 15875, None), (S.MUTED, 15875, "dash"), (S.MUTED, 15875, "dash"), (S.SERIES[2], 15875, "sysDot"))
    for s, (color, width, dash) in zip(ch.series, looks):
        s.smooth = False
        s.graphicalProperties.line.solidFill, s.graphicalProperties.line.width = color, width
        if dash:
            s.graphicalProperties.line.dashStyle = dash
        s.marker.symbol = "none"
    first = ch.series[0]
    first.marker.symbol, first.marker.size = "circle", 5
    first.marker.graphicalProperties = GraphicalProperties(solidFill=S.SERIES[0], ln=LineProperties(solidFill=S.WHITE))
    for s, symbol, color in zip(ch.series[5:], ("triangle", "diamond", "square"), (S.SERIES[0], S.SERIES[1], S.SERIES[6])):
        s.smooth = False
        s.graphicalProperties.line.noFill = True
        s.marker.symbol, s.marker.size = symbol, 11
        s.marker.graphicalProperties = GraphicalProperties(solidFill=color, ln=LineProperties(solidFill=S.WHITE))
    _style_chart(ch, "Up to 24 finished months", "General")
    ch.width, ch.height = 25.5, 11
    ch.title.overlay = ch.legend.overlay = False
    return ch
