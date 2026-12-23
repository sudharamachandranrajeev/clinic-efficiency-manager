"""Empty months say "No data", both workbooks agree on late cancellations, and the tracker status rule is complete.

Everything is recalculated in one LibreOffice run.
"""
import shutil
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from clinic_manager.schema import ROOT, load_kpis, load_schema
from clinic_manager.trackers.engine import build_tracker
from clinic_manager.trackers.single import STATUSES, status_formula
from clinic_manager.trackers.specs import SPECS
from clinic_manager.verify import recalculate_many, scan_errors
from clinic_manager.workbook import build_workbook
from clinic_manager.workbook import metrics as M

LO = (ROOT / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")
needs_lo = pytest.mark.skipif(not LO, reason="LibreOffice not installed")

EXPECTED = {  # (verdict, outlook): status
    ("Worse", "Worsening"): "Act now",
    ("Worse", "Steady"): "Watch", ("Worse", "Improving"): "Watch", ("Worse", "Not enough data"): "Watch",
    ("Improved", "Worsening"): "Watch", ("Flat", "Worsening"): "Watch", ("No data", "Worsening"): "Watch",
    ("Improved", "Improving"): "Improving", ("Improved", "Steady"): "Improving", ("Improved", "Not enough data"): "Improving",
    ("Flat", "Improving"): "On track", ("Flat", "Steady"): "On track", ("Flat", "Not enough data"): "On track",
    ("Tracked", "Tracked"): "On track", ("Tracked", "Not enough data"): "On track",
    ("No data", "Not enough data"): "No data",
}
# notice in days (None = no cancel date) -> expected flag, with the default threshold of 2 days
LATE = {0: "Yes", 1: "Yes", 2: "No", 7: "No", None: "Unknown"}


@pytest.fixture(scope="module")
def books(tmp_path_factory) -> dict[str, Path]:
    tmp = tmp_path_factory.mktemp("nd")
    wb = Workbook()
    for i, (v, o) in enumerate(EXPECTED, start=1):
        wb.active.cell(i, 1, v)
        wb.active.cell(i, 2, o)
        wb.active.cell(i, 3, status_formula(f"A{i}", f"B{i}"))
    wb.save(tmp / "status.xlsx")

    loc = load_schema()["lists"]["locations"]["values"][0]
    appts, log = [], []
    for i, n in enumerate(LATE):
        d, cd = date(2026, 3, 20), None if n is None else date(2026, 3, 20 - n)
        appts.append({"id": f"A{i}", "ref": "R1", "date": d, "location": loc, "type": "New", "mins": 60,
                      "outcome": "Cancelled by Patient", "cancel_date": cd})
        log.append({"id": f"C{i}", "date": d, "cancel_date": cd, "mins": 60, "status": "Open"})
    tables = {"Referrals": [{"id": "R1", "patient": "P1", "date": date(2026, 3, 10), "location": loc, "priority": "Routine"},
                            {"id": "R2", "patient": "P2", "date": date(2026, 3, 11), "location": loc, "priority": "Not a priority"}],
              "Appointments": appts, "Discharges": [], "Staffing": []}
    full = {t["name"]: t["capacity"] for t in load_schema()["tables"]}
    for t in load_schema()["tables"]:      # short tables: same formulas, quick to build. test_workbook.py uses the full size
        t["capacity"] = 100
    files = [tmp / "status.xlsx",
             build_workbook(tmp / "before.xlsx", tables, report_month=date(2026, 1, 1), start_month=date(2026, 1, 1)),
             build_workbook(tmp / "unseen.xlsx", tables, report_month=date(2026, 3, 1), start_month=date(2026, 1, 1)),
             build_tracker(SPECS["cancellations"], tmp / "cx.xlsx", {SPECS["cancellations"]["tables"][0]["name"]: log})]
    for t in load_schema()["tables"]:
        t["capacity"] = full[t["name"]]
    return {p.stem: p for p in recalculate_many(files, tmp / "out")}


def _tiles(path):
    """KPI id -> (value, sub-line, status) read from the dashboard."""
    ws = load_workbook(path, data_only=True)["Dashboard"]
    names = {k.get("clock_name", k["name"]): k["id"] for k in load_kpis()}   # Northern Ireland rules are on by default
    return {names[c.value]: tuple(ws.cell(c.row + i, c.column).value for i in (1, 2, 3))
            for row in ws.iter_rows() for c in row if c.value in names}


@needs_lo
def test_status_rule(books):
    got = {(v, o): s for v, o, s in load_workbook(books["status"], data_only=True).active.iter_rows(values_only=True)}
    assert got == EXPECTED
    assert set(got.values()) == set(STATUSES)


@needs_lo
def test_empty_month_shows_no_data_and_never_a_score(books):
    tiles = _tiles(books["before"])
    assert len(tiles) == len(load_kpis())
    scored = [k["id"] for k in load_kpis() if k["direction"] != "info" and k["id"] not in M.TODAY_ONLY]     # those show today, not the month
    assert {k: tiles[k][2] for k in scored} == {k: "– No data" for k in scored}
    assert {tiles[k][0] for k in scored} == {"–"}


@needs_lo
def test_referrals_but_nobody_seen(books):
    tiles = _tiles(books["unseen"])
    for k in ("demand_ratio", "pct_seen_in_target", "clearance_wks"):
        assert tiles[k][2] == "– No data", k
    assert tiles["dna_rate"][0] == 1                     # nobody attended; one patient cancelled on the day, which counts as missed
    assert tiles["pct_within"][0] == 1 and tiles["pct_within"][2] == "✔ On target"
    assert "no data" in tiles["pct_within"][1]           # last month was empty
    # two patients: the middle wait means something, the wait that 95 in 100 fall within does not
    assert isinstance(tiles["median_wait"][0], (int, float)) and tiles["median_wait"][1] == "Last month no data"
    for k in ("p95_wait", "p95_ref"):
        assert tiles[k] == ("Too few", "Last month no data", "– Under 20 patients"), k
    assert tiles["p95_seen"][2] == "– No data"           # nobody seen at all
    ws = load_workbook(books["unseen"], data_only=True)["Dashboard"]
    checks = {ws.cell(r, 14).value: ws.cell(r, 22).value for r in range(1, ws.max_row + 1) if ws.cell(r, 14).value}
    assert checks["Cancellations with no Date Cancelled"] == 1
    assert checks["Referrals with a priority not in Settings (13 weeks used)"] == 1


@needs_lo
def test_no_formula_errors_and_charts_have_gaps(books):
    for name in ("before", "unseen"):
        assert scan_errors(books[name]) == {}
    ws = load_workbook(books["unseen"], data_only=True)[M.CHART_SHEET]
    assert ws.cell(M.LAST, M.metric_col("demand_ratio")).value == "#N/A"
    assert ws.cell(M.LAST, M.metric_col("referrals")).value == 2


@needs_lo
def test_both_workbooks_use_the_same_late_rule(books):
    def flags(path, sheet):
        ws = load_workbook(path, data_only=True)[sheet]
        head = next(c for row in ws.iter_rows(max_row=12) for c in row if c.value == "Late Cancel?")
        return [ws.cell(head.row + 1 + i, head.column).value for i in range(len(LATE))]
    want = list(LATE.values())
    assert flags(books["unseen"], "Appointments") == want
    assert flags(books["cx"], SPECS["cancellations"]["tables"][0]["name"]) == want


def test_old_wording_is_gone():
    files = [p for d in ("src", "schema", "docs") for p in (ROOT / d).rglob("*") if p.suffix in (".py", ".json", ".md")] + [ROOT / "README.md"]
    text = {str(p): p.read_text(encoding="utf-8").lower() for p in files}
    for phrase in ("demand : capacity", "demand vs capacity", "48–72", "todo(human)"):
        assert [n for n, t in text.items() if phrase in t] == [], phrase
