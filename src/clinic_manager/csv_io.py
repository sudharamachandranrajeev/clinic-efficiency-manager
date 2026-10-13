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

from .schema import input_columns, load_schema
from .workbook.data_sheets import FIRST_ROW, HEADER_ROW


def _to_csv_value(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return "" if v is None else v


def _from_csv_value(v: str, typ: str):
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


def read_workbook(path: str | Path) -> tuple[dict[str, list[dict]], list[dict]]:
    """Read input columns (matched by header text) and the team list from a workbook."""
    wb = load_workbook(path, data_only=False, read_only=True)
    tables = {}
    for t in load_schema()["tables"]:
        ws = wb[t["name"]]
        rows = ws.iter_rows(min_row=HEADER_ROW, values_only=True)
        header = list(next(rows))
        idx = {c["key"]: header.index(c["header"]) for c in input_columns(t) if c["header"] in header}
        first_key = input_columns(t)[0]["key"]
        out = []
        for values in rows:
            if values[idx[first_key]] in (None, ""):
                continue
            out.append({k: (values[i] if values[i] is not None else "") for k, i in idx.items()})
        tables[t["name"]] = out
    staff = []
    ws = wb["Settings"]
    for name, role, band, wte in ws.iter_rows(min_row=7, max_row=36, min_col=8, max_col=11, values_only=True):
        if name:
            staff.append({"name": name, "role": role or "", "band": str(band or ""), "wte": wte or 1.0})
    wb.close()
    return tables, staff
