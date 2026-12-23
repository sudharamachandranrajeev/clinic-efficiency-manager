"""Move tracker data between the workbook and CSV files.

CSV files use the schema column *keys* as headers (e.g. id, date, priority) and ISO dates
(YYYY-MM-DD). This is the interchange format for the planned web app, for sharing
anonymised data and for upgrading to a new workbook release without retyping data.
"""
from __future__ import annotations

import csv
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

from .schema import input_columns, load_kpis, load_schema
from .workbook.data_sheets import FIRST_ROW, HEADER_ROW
from .workbook.settings_sheet import (HOL_ROWS, KPI_FIRST, LIST_HEADER_ROW, LIST_ORDER, LIST_ROWS, PRIO_ROWS, SET_FIRST,
                                      STAFF_FIRST, STAFF_ROWS)


def _risky(text: str) -> bool:
    """Excel runs CSV text that starts like this as a formula. (Apostrophes in front are ours, see below.)"""
    return text.lstrip("'")[:1] in ("=", "+", "-", "@", "\t", "\r")


def _to_csv_value(v):
    if isinstance(v, str) and v and _risky(v):
        return "'" + v                              # taken off again by _from_csv_value, so nothing is lost
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return "" if v is None else v


def _from_csv_value(v: str, typ: str):
    if v.startswith("'") and _risky(v):
        v = v[1:]
    if v == "":
        return ""
    if typ == "date":
        return date.fromisoformat(v[:10])
    if typ == "int":
        return int(float(v))
    if typ == "number":
        return float(v)
    return v


def write_csv(tables: dict[str, list[dict]], out_dir: str | Path) -> list[Path]:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    written = []
    for t in load_schema()["tables"]:
        keys = [c["key"] for c in input_columns(t)]
        p = out_dir / f"{t['name'].lower()}.csv"
        with p.open("w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=keys)
            w.writeheader()
            for row in tables.get(t["name"], []):
                w.writerow({k: _to_csv_value(row.get(k)) for k in keys})
        written.append(p)
    return written


def read_csv(in_dir: str | Path) -> dict[str, list[dict]]:
    in_dir = Path(in_dir)
    tables = {}
    for t in load_schema()["tables"]:
        p = in_dir / f"{t['name'].lower()}.csv"
        if not p.exists():
            continue
        types = {c["key"]: c["type"] for c in input_columns(t)}
        with p.open(newline="", encoding="utf-8-sig") as f:
            tables[t["name"]] = [{k: _from_csv_value(v or "", types[k]) for k, v in row.items() if k in types}
                                 for row in csv.DictReader(f)]
    return tables


def _is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def _some(items, n=10) -> str:
    items = [str(i) for i in items]
    return ", ".join(items[:n]) + (f" and {len(items) - n} more" if len(items) > n else "")


def read_workbook(path: str | Path, notes: list[str] | None = None) -> tuple[dict[str, list[dict]], list[dict]]:
    """Read input columns (matched by header text) and the team list from a workbook.

    Every row with something typed in it is kept, even without an ID. A formula becomes its last saved result, because rows
    can move. Anything the user should look at is added to `notes`.
    """
    notes = [] if notes is None else notes
    books = [load_workbook(path, data_only=d, read_only=True) for d in (False, True)]
    wb, saved_wb = books
    tables = {}
    for t in load_schema()["tables"]:
        name, cols = t["name"], input_columns(t)
        rows = wb[name].iter_rows(min_row=HEADER_ROW, values_only=True)
        header = list(next(rows))
        idx = {c["key"]: header.index(c["header"]) for c in cols if c["header"] in header}
        known = {c["header"] for c in t["columns"]}
        other = {i: h for i, h in enumerate(header) if h not in (None, "") and h not in known}
        first = cols[0]
        out, no_id, formulas, not_copied = [], [], [], set()
        for r, values in enumerate(rows, start=HEADER_ROW + 1):
            values = list(values) + [None] * (len(header) - len(values))
            not_copied |= {i for i in other if values[i] not in (None, "") and not _is_formula(values[i])}
            rec = {k: ("" if values[i] is None else values[i]) for k, i in idx.items()}
            if all(v == "" for v in rec.values()):
                continue
            if any(_is_formula(v) for v in rec.values()):
                formulas.append((r, len(out)))
            if rec.get(first["key"], "") == "":
                no_id.append(r)
            out.append(rec)
        if formulas:
            want, changed, lost = dict(formulas), [], []
            for r, values in enumerate(saved_wb[name].iter_rows(min_row=HEADER_ROW + 1, max_row=formulas[-1][0], values_only=True), start=HEADER_ROW + 1):
                if r not in want:
                    continue
                rec = out[want[r]]
                for k, i in idx.items():
                    if _is_formula(rec[k]):
                        v = values[i] if i < len(values) else None
                        if v == rec[k]:                     # plain text that starts with "=", not a formula
                            continue
                        rec[k] = "" if v is None else v
                        (lost if v is None else changed).append(r)
            if changed:
                notes.append(f"{name}: formulas typed in these rows were replaced by their saved values: {_some(dict.fromkeys(changed))}.")
            if lost:
                notes.append(f"{name}: these rows had a formula with no saved value, so that cell is now blank: {_some(dict.fromkeys(lost))}. Check them.")
        if no_id:
            notes.append(f"{name}: rows with no {first['header']} were copied, but need one: old rows {_some(no_id)}.")
        if not_copied:
            notes.append(f"{name}: NOT copied, because this version has no such column: {_some(other[i] for i in sorted(not_copied))}.")
        tables[name] = out
    staff = []                                      # saved values: read_config reports any formula on this sheet
    team = list(saved_wb["Settings"].iter_rows(min_row=1, max_row=200, min_col=8, max_col=11, values_only=True))
    head = next((i for i, r in enumerate(team) if r[:2] == ("Name", "Role")), STAFF_FIRST - 2)     # rows may have been inserted above it
    for i, (name, role, band, wte) in enumerate(team[head + 1:]):
        if name and i >= STAFF_ROWS and not (role or band or wte):       # words under the table, not a person
            if notes is not None:
                notes.append(f"Settings: text under the team table was NOT copied: {name}")
        elif name:
            staff.append({"name": name, "role": role or "", "band": str(band or ""), "wte": 1.0 if wte in (None, "") else wte})
    if len(staff) > STAFF_ROWS and notes is not None:
        notes.append(f"There is room for {STAFF_ROWS} people in the team. NOT copied: {_some(s['name'] for s in staff[STAFF_ROWS:])}.")
    for b in books:
        b.close()
    return tables, staff


def read_config(path: str | Path) -> tuple[dict, list[str]]:
    """Read a team's own Settings and Lists for `upgrade`. Returns (config for build_workbook, notes to show the user).

    Everything is found by its label, header or KPI id, never by position alone, so older workbooks work.
    Whatever is not found keeps the new default and is reported.
    """
    schema, notes = load_schema(), []

    def grid(sheet, max_row, max_col):
        """Cell values. A formula becomes its last saved result, because its cell references may not fit the new layout."""
        books = [load_workbook(path, data_only=d, read_only=True) for d in (False, True)]
        raw, saved = ([list(r) for r in b[sheet].iter_rows(min_row=1, max_row=max_row, max_col=max_col, values_only=True)] for b in books)
        for b in books:
            b.close()
        for i, r in enumerate(raw):
            for j, v in enumerate(r):
                if _is_formula(v) and saved[i][j] != v:       # the same in both means plain text that starts with "="
                    r[j] = saved[i][j]
                    notes.append(f"{sheet}, row {i + 1}, column {j + 1} held a formula. "
                                 + ("Its saved value was copied: " + str(r[j]) if r[j] is not None else "It had no saved value, so check it") + ".")
        return raw

    rows = [r + [None] * 20 for r in grid("Settings", 200, 20)]
    rows += [[None] * 40] * (200 - len(rows))

    def cell(r, c):
        return rows[r - 1][c - 1]

    config: dict = {"settings": {}, "kpis": {}, "lists": {}}
    today, defaults = date.today(), []
    by_label = {cell(r, 2): cell(r, 3) for r in range(SET_FIRST, 40) if cell(r, 2)}
    for s in schema["settings"]:
        if s.get("locked"):
            continue
        if by_label.get(s["label"]) not in (None, ""):
            config["settings"][s["key"]] = by_label[s["label"]]
        elif s.get("blank_ok") and s["label"] in by_label:            # blank is a choice here: the check is off
            config["settings"][s["key"]] = None
        elif s["key"] == "timers_from":                               # older records have no triage dates, so every one would look late
            config["settings"]["timers_from"] = datetime(today.year, today.month, today.day)
            notes.append(f"Registration, triage and patient-told limits are checked for referrals received from today ({today:%d/%m/%Y}). "
                         f"To check older ones, change Settings > {s['label']}.")
        elif s["key"] == "wait_rules" and s["label"] in by_label:    # blank cell: that file was counting from the referral date only
            config["settings"]["wait_rules"] = "Referral date only"
            notes.append("Waiting rules was blank, which counts as 'Referral date only'. The new file says so.")
        else:
            defaults.append(f"{s['label']} = {s['value']}")
    if defaults:
        notes.append("These settings were not in the old file (or were blank), so the new file uses: " + "; ".join(defaults) + ".")

    def heading(text):
        return next((r for r in range(1, 60) if cell(r, 5) == text), None)

    def pairs(first, last):
        """Label and number, skipping blank rows and footnotes (text with no number)."""
        return [(cell(r, 5), cell(r, 6)) for r in range(first, last + 1)
                if cell(r, 5) not in (None, "") and (cell(r, 6) is not None or r < first + PRIO_ROWS and len(str(cell(r, 5))) < 30)]

    p_head, b_head = heading("Priority"), heading("Label")
    prios = pairs(p_head + 1, b_head - 1) if p_head and b_head else []
    if prios and "wait_rules" not in config["settings"]:      # file from before the Northern Ireland rules: add the new priority
        top = schema["priorities"][0]
        if top["name"].lower() not in (str(n).strip().lower() for n, _ in prios):
            if len(prios) < PRIO_ROWS:
                prios.insert(0, (top["name"], top["target_weeks"]))
                notes.append(f"Priority '{top['name']}' ({top['target_weeks']} weeks) was added to your own priorities.")
            else:
                notes.append(f"Priority '{top['name']}' was not added: all {PRIO_ROWS} priority rows are in use.")
        ranked = sorted(prios, key=lambda p: p[1] if isinstance(p[1], (int, float)) else 999)
        if ranked != prios:                                   # the order did not matter before; now it decides the booking order
            prios = ranked
            notes.append("Priorities are now in order of target weeks, because Book Next follows this order: " + ", ".join(str(n) for n, _ in prios) + ".")
    if len(prios) > PRIO_ROWS:
        notes.append(f"There is room for {PRIO_ROWS} priorities. NOT copied: " + ", ".join(str(n) for n, _ in prios[PRIO_ROWS:]) + ". Patients with these will show 'Set priority'.")
        prios = prios[:PRIO_ROWS]
    bands = pairs(b_head + 1, b_head + len(schema["wait_bands"])) if b_head else []
    for key, name, got, need in (("priorities", "priorities", prios, 1), ("bands", "wait-time bands", bands, len(schema["wait_bands"]))):
        if len(got) >= need:
            config[key] = got
        else:
            notes.append(f"Your {name} could not be read. The new file uses the defaults.")

    hol = next((r for r in range(SET_FIRST, 60) if (cell(r, 2), cell(r, 3)) == ("Holiday", "Date")), None)
    if hol:
        found = [(cell(r, 2), cell(r, 3)) for r in range(hol + 1, len(rows) + 1) if (cell(r, 2), cell(r, 3)) != (None, None)]
        config["holidays"] = found[:HOL_ROWS]
        if len(found) > HOL_ROWS:
            left = [f"{n or ''} {v:%d/%m/%Y}" if isinstance(v, datetime) else f"{n or ''} {v or ''}" for n, v in found[HOL_ROWS:]]
            notes.append(f"There is room for {HOL_ROWS} bank holidays. NOT copied: {_some(x.strip() for x in left)}.")
    else:
        notes.append("Bank holidays were added for Northern Ireland, to count working days. Check them in Settings.")

    head = rows[KPI_FIRST - 2]
    if all(h in head for h in ("KPI id", "Better when", "Target", "Watch margin")):
        id_c, *val_c = (head.index(h) for h in ("KPI id", "Better when", "Target", "Watch margin"))
        known = {k["id"] for k in load_kpis()}
        config["kpis"] = {r[id_c]: tuple(r[c] for c in val_c) for r in rows[KPI_FIRST - 1:] if r[id_c] in known}
    else:
        notes.append("Your KPI targets could not be read. The new file uses the defaults.")

    table = grid("Lists", 300, 40)[LIST_HEADER_ROW - 1:]
    for key in LIST_ORDER:
        spec = schema["lists"][key]
        if not spec["editable"]:
            continue
        if spec["title"] in table[0]:
            c = table[0].index(spec["title"])
            values = [r[c] for r in table[1:] if r[c] not in (None, "")]
            if len(values) > LIST_ROWS:
                notes.append(f"List '{spec['title']}' has room for {LIST_ROWS} items. NOT copied: " + ", ".join(map(str, values[LIST_ROWS:])) + ".")
                values = values[:LIST_ROWS]
            if values:
                config["lists"][key] = values
                continue
        notes.append(f"List '{spec['title']}' could not be read. The new file uses the defaults.")
    return config, notes
