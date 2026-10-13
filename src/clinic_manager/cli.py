"""Command line: python -m clinic_manager <command>

  build            build the blank template and the demo workbook into dist/
  build --from-csv DIR --out FILE   build a workbook pre-loaded with CSV data
  export WORKBOOK DIR               export tracker data from a workbook to CSV
  upgrade OLD.xlsx NEW.xlsx         rebuild a workbook with the latest template, keeping its data
  sample-data DIR                   write the fictional demo dataset as CSV
  docs                              regenerate the data-model and KPI docs from schema/
"""
from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

from .csv_io import read_csv, read_workbook, write_csv
from .sample_data import generate
from .schema import ROOT
from .workbook import build_workbook
from .workbook.builder import TEMPLATE_STAFF, _financial_year_start, template_examples


def _fy_start() -> date:
    return _financial_year_start(date.today())

DIST = ROOT / "dist"
DEMO_START = date(2024, 10, 1)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="clinic_manager", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("build", help="build workbooks")
    b.add_argument("--from-csv", type=Path, help="folder of CSVs to load")
    b.add_argument("--out", type=Path, help="output .xlsx (with --from-csv)")
    b.add_argument("--report-month", help="YYYY-MM the dashboard opens on")
    e = sub.add_parser("export", help="export workbook data to CSV")
    e.add_argument("workbook", type=Path)
    e.add_argument("out_dir", type=Path)
    u = sub.add_parser("upgrade", help="copy data from an existing workbook into a freshly built one")
    u.add_argument("old", type=Path)
    u.add_argument("new", type=Path)
    sub.add_parser("docs", help="regenerate docs/DATA_MODEL.md and docs/KPI_DEFINITIONS.md")
    s = sub.add_parser("sample-data", help="write demo data as CSV")
    s.add_argument("out_dir", type=Path)
    a = ap.parse_args(argv)

    if a.cmd == "build":
        rm = date.fromisoformat(a.report_month + "-01") if a.report_month else None
        if a.from_csv:
            out = a.out or DIST / "Continence_Clinic_Manager_data.xlsx"
            print("built", build_workbook(out, read_csv(a.from_csv), report_month=rm))
            return 0
        print("built", build_workbook(DIST / "Continence_Clinic_Manager.xlsx", template_examples(), staff=TEMPLATE_STAFF,
                                      start_month=_fy_start()))
        ds = generate()
        print("built", build_workbook(DIST / "Continence_Clinic_Manager_DEMO.xlsx", ds.tables(), staff=ds.staff,
                                      report_month=rm or ds.report_month, start_month=DEMO_START, demo=True))
    elif a.cmd == "export":
        tables, _ = read_workbook(a.workbook)
        for p in write_csv(tables, a.out_dir):
            print("wrote", p)
    elif a.cmd == "upgrade":
        tables, staff = read_workbook(a.old)
        print("built", build_workbook(a.new, tables, staff=staff))
        print("Note: Settings targets and edited lists are not carried over. Re-check the Settings and Lists sheets.")
    elif a.cmd == "docs":
        from .docgen import write_docs
        for p in write_docs():
            print("wrote", p)
    elif a.cmd == "sample-data":
        for p in write_csv(generate().tables(), a.out_dir):
            print("wrote", p)
    return 0
