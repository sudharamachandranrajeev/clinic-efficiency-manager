"""Command line: python -m clinic_manager <command>

  build            build the blank template and the demo workbook into dist/
  build --from-csv DIR --out FILE   build a workbook pre-loaded with CSV data
  export WORKBOOK DIR               export tracker data from a workbook to CSV
  upgrade OLD.xlsx NEW.xlsx         rebuild a workbook with the latest template, keeping its data, Settings and Lists
  sample-data DIR                   write the fictional demo dataset as CSV
  docs                              regenerate the data-model and KPI docs from schema/
"""
from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

from .csv_io import read_config, read_csv, read_workbook, write_csv
from .sample_data import generate
from .schema import ROOT
from .workbook import build_workbook
from .workbook.builder import TEMPLATE_STAFF, _financial_year_start, template_examples
from .workbook.data_sheets import TooManyRows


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
            out = a.out or DIST / "Clinic_Efficiency_Manager_data.xlsx"
            tables, config = read_csv(a.from_csv), None
            if not any(r.get(k) for r in tables.get("Referrals", []) for k in ("registered", "triaged", "told")):
                config = {"settings": {"timers_from": date.today()}}
                print("Note: these records have no registration, triage or patient-told dates, so those limits are checked for referrals "
                      "received from today. To change this: Settings > Check referral timers from.")
            print("built", build_workbook(out, tables, report_month=rm, config=config))
            return 0
        print("built", build_workbook(DIST / "Clinic_Efficiency_Manager.xlsx", template_examples(), staff=TEMPLATE_STAFF,
                                      start_month=_fy_start()))
        ds = generate()
        print("built", build_workbook(DIST / "Clinic_Efficiency_Manager_DEMO.xlsx", ds.tables(), staff=ds.staff,
                                      report_month=rm or ds.report_month, start_month=DEMO_START, demo=True))
    elif a.cmd == "export":
        notes: list[str] = []
        tables, _ = read_workbook(a.workbook, notes)
        for p in write_csv(tables, a.out_dir):
            print("wrote", p)
        for n in notes:
            print("Note:", n)
    elif a.cmd == "upgrade":
        if a.new.resolve() == a.old.resolve():
            ap.error("the new file must have a different name, so your old file stays as it is")
        if a.new.exists():
            ap.error(f"{a.new} already exists, and it may hold records. Nothing was changed. Choose a new file name")
        notes = []
        tables, staff = read_workbook(a.old, notes)
        config, config_notes = read_config(a.old)
        notes += config_notes
        try:
            print("built", build_workbook(a.new, tables, staff=staff, config=config))
        except TooManyRows as e:
            ap.error(str(e))
        print("Copied: records, team, Settings and Lists. Your old file was not changed.")
        for n in notes:
            print("Note:", n)
        if "wait_rules" not in config["settings"]:
            print("Note: Northern Ireland waiting rules are now on, so some waiting figures will differ from the old file. "
                  "To go back: Settings > Waiting rules > Referral date only.")
    elif a.cmd == "docs":
        from .docgen import write_docs
        for p in write_docs():
            print("wrote", p)
    elif a.cmd == "sample-data":
        for p in write_csv(generate().tables(), a.out_dir):
            print("wrote", p)
    return 0
