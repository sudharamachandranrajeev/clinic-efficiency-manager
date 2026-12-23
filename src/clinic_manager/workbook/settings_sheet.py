"""Settings sheet: service details, targets, priorities, wait bands, staff and drop-down lists."""
from __future__ import annotations

from datetime import date

from openpyxl.worksheet.datavalidation import DataValidation

from ..docgen import target_basis
from ..schema import load_kpis, load_schema
from . import styles as S

LIST_HEADER_ROW = 5
LIST_FIRST = LIST_HEADER_ROW + 1
LIST_ROWS = 30
STAFF_FIRST, STAFF_ROWS = 7, 30
PRIO_FIRST, PRIO_ROWS = 7, 4
BAND_FIRST = 15
KPI_FIRST = 7
SET_FIRST = 6
HOL_FIRST, HOL_ROWS = 28, 90                 # bank holidays, under the general settings

# Which lists live in the bottom block (priorities & staff have their own tables)
LIST_ORDER = ["locations", "categories", "sources", "age_bands", "modes", "cancel_reasons",
              "discharge_reasons", "discharge_outcomes", "appt_types", "outcomes", "yes_no", "organisations",
              "clock_reasons", "wait_rules", "service_types", "on_off", "triage_results", "check_results", "risk_levels"]


def _section(ws, row, col, text, span=2):
    c = ws.cell(row, col, text.upper())
    c.font = S.font(9, True, S.TEAL)
    for i in range(span):
        ws.cell(row, col + i).border = S.Border(bottom=S.Side(style="medium", color=S.TEAL))


def _hdr(ws, row, col, text):
    c = ws.cell(row, col, text)
    c.font = S.font(9, True, S.WHITE)
    c.fill = S.fill(S.HEADER_INPUT)
    c.alignment = S.align("center", wrap=True)


def _input(cell, fmt=None, locked=False):
    cell.fill = S.fill(S.CALC_FILL if locked else S.INPUT_FILL)
    cell.border = S.BOX
    cell.font = S.font(10, color=S.INK_2 if locked else S.INK)
    if fmt:
        cell.number_format = fmt


def build_settings(wb, staff: list[dict], start_month: date) -> None:
    schema = load_schema()
    ws = wb.create_sheet("Settings")
    ws.sheet_properties.tabColor = S.NAVY
    ws.sheet_view.showGridLines = False
    S.title_band(ws, "Settings", "Local configuration: targets, lists and team. Yellow cells are editable.", 19)
    ws.cell(3, 1, "Changing a list here updates every drop-down in the workbook. Items marked SYSTEM are used by formulas, so don't rename them.").font = S.font(9, italic=True, color=S.INK_2)
    widths = {"A": 2, "B": 40, "C": 30, "D": 2, "E": 20, "F": 14, "G": 2, "H": 24, "I": 28, "J": 7, "K": 7,
              "L": 2, "M": 30, "N": 11, "O": 10, "P": 12, "Q": 9, "R": 16, "S": 34}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    # ---- general ----
    _section(ws, 5, 2, "General")
    r = SET_FIRST
    for s in schema["settings"]:
        ws.cell(r, 2, s["label"]).font = S.font(10)
        val = s["value"]
        fmt = None
        if s["key"] == "start_month":
            val, fmt = start_month, "mmm yyyy"
        elif s["key"] == "timers_from":
            val, fmt = start_month, "dd/mm/yyyy"
        elif s["type"] == "date":
            val, fmt = date.fromisoformat(val), "dd/mm/yyyy"
        c = ws.cell(r, 3, val)
        _input(c, fmt, s.get("locked", False))
        if s.get("list"):
            dv = DataValidation(type="list", formula1=f"list_{s['list']}", allow_blank=s["list"] == "organisations")
            ws.add_data_validation(dv)
            dv.add(c.coordinate)
        elif s.get("blank_ok"):                                # words here would break the Action List
            number = s["type"] == "int"
            dv = DataValidation(type="whole" if number else "date", operator="between", formula1="0" if number else "36526",
                                formula2="366" if number else "73050", allow_blank=True, showErrorMessage=True, errorTitle=s["label"],
                                error="Type a whole number from 0 to 366, or leave it blank to turn this check off." if number
                                else "Type a date, or leave it blank to check every referral.")
            ws.add_data_validation(dv)
            dv.add(c.coordinate)
        if s.get("help"):
            ws.cell(r, 2).font = S.font(10)
            from openpyxl.comments import Comment
            ws.cell(r, 2).comment = Comment(s["help"], "Clinic Manager")
        S.add_name(wb, f"set_{s['key']}", f"Settings!$C${r}")
        r += 1

    # ---- bank holidays (used to count working days) ----
    assert r < HOL_FIRST - 3, "the general settings have grown into the bank holiday table"
    _section(ws, HOL_FIRST - 3, 2, "Bank holidays (left out when counting working days)")
    ws.cell(HOL_FIRST - 2, 2, "Northern Ireland dates from gov.uk/bank-holidays. Add your own closed days in the empty rows.").font = S.font(8, italic=True, color=S.MUTED)
    _hdr(ws, HOL_FIRST - 1, 2, "Holiday")
    _hdr(ws, HOL_FIRST - 1, 3, "Date")
    for i in range(HOL_ROWS):
        h = schema["holidays"][i] if i < len(schema["holidays"]) else None
        _input(ws.cell(HOL_FIRST + i, 2, h["name"] if h else None))
        _input(ws.cell(HOL_FIRST + i, 3, date.fromisoformat(h["date"]) if h else None), "ddd dd/mm/yyyy")
    dv = DataValidation(type="date", operator="between", formula1="36526", formula2="73050", allow_blank=True, showErrorMessage=True,
                        errorTitle="Bank holidays", error="Type a date, for example 25/12/2030.")
    ws.add_data_validation(dv)
    dv.add(f"C{HOL_FIRST}:C{HOL_FIRST + HOL_ROWS - 1}")
    S.add_name(wb, "bank_holidays", f"Settings!$C${HOL_FIRST}:$C${HOL_FIRST + HOL_ROWS - 1}")

    # ---- priorities ----
    _section(ws, 5, 5, "Priorities & wait targets")
    _hdr(ws, 6, 5, "Priority")
    _hdr(ws, 6, 6, "Target (weeks)")
    for i in range(PRIO_ROWS):
        p = schema["priorities"][i] if i < len(schema["priorities"]) else None
        _input(ws.cell(PRIO_FIRST + i, 5, p["name"] if p else None))
        _input(ws.cell(PRIO_FIRST + i, 6, p["target_weeks"] if p else None), "0")
    for i, text in enumerate(("Keep the highest priority first.", "Red flag: NI protocol. Others: local choice.")):
        ws.cell(PRIO_FIRST + PRIO_ROWS + i, 5, text).font = S.font(8, italic=True, color=S.MUTED)
    pe = PRIO_FIRST + PRIO_ROWS - 1
    S.add_name(wb, "prio_name", f"Settings!$E${PRIO_FIRST}:$E${pe}")
    S.add_name(wb, "prio_weeks", f"Settings!$F${PRIO_FIRST}:$F${pe}")
    S.add_name(wb, "list_priorities", f"OFFSET(Settings!$E${PRIO_FIRST},0,0,MAX(1,COUNTA(Settings!$E${PRIO_FIRST}:$E${pe})),1)")

    # ---- wait bands ----
    _section(ws, 13, 5, "Wait-time bands (7 fixed rows)")
    _hdr(ws, 14, 5, "Label")
    _hdr(ws, 14, 6, "From (weeks)")
    bands = schema["wait_bands"]
    for i, b in enumerate(bands):
        _input(ws.cell(BAND_FIRST + i, 5, b["label"]))
        _input(ws.cell(BAND_FIRST + i, 6, b["min_weeks"]), "0")
    be = BAND_FIRST + len(bands) - 1
    S.add_name(wb, "band_label", f"Settings!$E${BAND_FIRST}:$E${be}")
    S.add_name(wb, "band_min", f"Settings!$F${BAND_FIRST}:$F${be}")
    ws.cell(be + 1, 5, "'From' values must stay in ascending order.").font = S.font(8, italic=True, color=S.MUTED)

    # ---- staff ----
    _section(ws, 5, 8, "Team (used for Clinician & Staffing drop-downs)", 4)
    for j, h in enumerate(["Name", "Role", "Band", "WTE"]):
        _hdr(ws, 6, 8 + j, h)
    for i in range(STAFF_ROWS):
        s = staff[i] if i < len(staff) else {}
        _input(S.put_value(ws.cell(STAFF_FIRST + i, 8), s.get("name")))
        _input(S.put_value(ws.cell(STAFF_FIRST + i, 9), s.get("role")))
        _input(S.put_value(ws.cell(STAFF_FIRST + i, 10), s.get("band")))
        _input(S.put_value(ws.cell(STAFF_FIRST + i, 11), s.get("wte")), "0.0")
    se = STAFF_FIRST + STAFF_ROWS - 1
    S.add_name(wb, "staff_name", f"Settings!$H${STAFF_FIRST}:$H${se}")
    S.add_name(wb, "staff_role", f"Settings!$I${STAFF_FIRST}:$I${se}")
    S.add_name(wb, "list_staff", f"OFFSET(Settings!$H${STAFF_FIRST},0,0,MAX(1,COUNTA(Settings!$H${STAFF_FIRST}:$H${se})),1)")

    # ---- KPI targets ----
    _section(ws, 5, 13, "KPI targets (RAG thresholds on the dashboard)", 7)
    for j, h in enumerate(["KPI", "Better when", "Target", "Watch margin", "Unit", "KPI id", "Default target basis"]):
        _hdr(ws, 6, 13 + j, h)
    dv_dir = DataValidation(type="list", formula1='"higher,lower,info"', allow_blank=False)
    ws.add_data_validation(dv_dir)
    for i, k in enumerate(load_kpis()):
        r = KPI_FIRST + i
        ws.cell(r, 13, k["name"]).font = S.font(10)
        fmt = S.NUM_FORMATS[k["unit"]]
        _input(ws.cell(r, 14, k["direction"]))
        dv_dir.add(f"N{r}")
        _input(ws.cell(r, 15, k["target"]), fmt)
        _input(ws.cell(r, 16, k["amber"]), fmt)
        u = ws.cell(r, 17, k["unit"])
        u.font = S.font(9, color=S.MUTED)
        i_ = ws.cell(r, 18, k["id"])
        i_.font = S.font(9, color=S.MUTED)
        ws.cell(r, 19, target_basis(k)).font = S.font(9, color=S.MUTED)
        S.add_name(wb, f"dir_{k['id']}", f"Settings!$N${r}")
        S.add_name(wb, f"tgt_{k['id']}", f"Settings!$O${r}")
        S.add_name(wb, f"amb_{k['id']}", f"Settings!$P${r}")
    note_r = KPI_FIRST + len(load_kpis()) + 1
    ws.cell(note_r, 13, "Watch margin = how far past target still shows amber 'Watch'. "
                        "Targets are local defaults: agree them with your service lead.").font = S.font(8, italic=True, color=S.MUTED)

    ws.freeze_panes = "A4"


def build_lists(wb) -> None:
    schema = load_schema()
    ws = wb.create_sheet("Lists")
    ws.sheet_properties.tabColor = S.NAVY
    ws.sheet_view.showGridLines = False
    S.title_band(ws, "Drop-down Lists", "Edit the yellow cells to change drop-down options everywhere (up to 30 items per list).", len(LIST_ORDER) + 1)
    ws.cell(3, 1, "Grey SYSTEM lists are used by formulas, so don't rename them. Remove an item only if no records use it.").font = S.font(9, italic=True, color=S.INK_2)
    ws.column_dimensions["A"].width = 2
    for j, key in enumerate(LIST_ORDER):
        spec = schema["lists"][key]
        c = 2 + j
        L = S.col(c)
        ws.column_dimensions[L].width = 24
        _hdr(ws, LIST_HEADER_ROW, c, spec["title"] + ("" if spec["editable"] else " (SYSTEM)"))
        if not spec["editable"]:
            ws.cell(LIST_HEADER_ROW, c).fill = S.fill(S.HEADER_CALC)
        for i in range(LIST_ROWS):
            v = spec["values"][i] if i < len(spec["values"]) else None
            _input(ws.cell(LIST_FIRST + i, c, v), locked=not spec["editable"])
        le = LIST_FIRST + LIST_ROWS - 1
        S.add_name(wb, f"list_{key}", f"OFFSET(Lists!${L}${LIST_FIRST},0,0,MAX(1,COUNTA(Lists!${L}${LIST_FIRST}:${L}${le})),1)")
        S.add_name(wb, f"lst_{key}", f"Lists!${L}${LIST_FIRST}:${L}${le}")
    ws.row_dimensions[LIST_HEADER_ROW].height = 30
    ws.freeze_panes = ws.cell(LIST_FIRST, 1)


def apply_config(wb, config: dict) -> None:
    """Write a team's own Settings and Lists over the defaults. Every part is optional:

    settings {key: value}, priorities [(name, weeks)], bands [(label, from weeks)],
    kpis {KPI id: (better when, target, watch margin)}, lists {key: [values]} (editable lists only),
    holidays [(name, date)]. A setting given as None is left blank.
    """
    schema = load_schema()
    ws = wb["Settings"]
    for i, s in enumerate(schema["settings"]):
        if s["key"] in config.get("settings", {}) and not s.get("locked"):
            S.put_value(ws.cell(SET_FIRST + i, 3), config["settings"][s["key"]])
    for key, first, rows in (("priorities", PRIO_FIRST, PRIO_ROWS), ("bands", BAND_FIRST, len(schema["wait_bands"]))):
        if config.get(key):
            for i in range(rows):
                pair = config[key][i] if i < len(config[key]) else (None, None)
                for j, v in enumerate(pair):
                    S.put_value(ws.cell(first + i, 5 + j), v)
    if config.get("holidays") is not None:
        for i in range(HOL_ROWS):
            for j, v in enumerate(config["holidays"][i] if i < len(config["holidays"]) else (None, None)):
                S.put_value(ws.cell(HOL_FIRST + i, 2 + j), v)
    for i, k in enumerate(load_kpis()):
        if k["id"] in config.get("kpis", {}):
            for j, v in enumerate(config["kpis"][k["id"]]):
                S.put_value(ws.cell(KPI_FIRST + i, 14 + j), v)
    for key, values in config.get("lists", {}).items():
        if schema["lists"][key]["editable"]:
            for i in range(LIST_ROWS):
                S.put_value(wb["Lists"].cell(LIST_FIRST + i, 2 + LIST_ORDER.index(key)), values[i] if i < len(values) else None)


def list_cell(key: str, i: int) -> str:
    """Absolute reference to the i-th (0-based) item of a Settings list."""
    c = 2 + LIST_ORDER.index(key)
    return f"Lists!${S.col(c)}${LIST_FIRST + i}"


def staff_cell(i: int) -> str:
    return f"Settings!$H${STAFF_FIRST + i}"
