"""End-to-end: build the demo workbook, recalculate it in LibreOffice, and check
the Calc sheet against an independent Python implementation of each KPI."""
import calendar
import shutil
from datetime import date

import pytest
from clock_reference import is_missed, journeys, waiting_figures
from openpyxl import load_workbook

from clinic_manager.sample_data import generate
from clinic_manager.schema import ROOT, table
from clinic_manager.verify import recalculate, scan_errors
from clinic_manager.workbook import build_workbook
from clinic_manager.workbook import metrics as M
from clinic_manager.workbook.data_sheets import column_map

LO = (ROOT / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")
pytestmark = pytest.mark.skipif(not LO, reason="LibreOffice not installed")

DEMO_START = date(2024, 10, 1)


def reference(ds, month: date, loc: str | None):
    """Plain-Python KPIs for one month (loc=None -> all clinics)."""
    eom = date(month.year, month.month, calendar.monthrange(month.year, month.month)[1])
    asat = min(eom, date.today())
    refs = [r for r in ds.referrals if loc is None or r["location"] == loc]
    js = journeys(ds.tables())
    first = {rid: j.first_attended for rid, j in js.items() if j.first_attended}
    wl = [r for r in refs if js[r["id"]].on_list(asat)]
    appts = [a for a in ds.appointments if (a["date"].year, a["date"].month) == (month.year, month.month)
             and (loc is None or a["location"] == loc)]
    att = sum(a["outcome"] == "Attended" for a in appts)
    dna = sum(is_missed(a) for a in appts)
    return {
        "wl_total": len(wl),
        "avg_wait_wks": (sum((asat - r["date"]).days for r in wl) / len(wl) / 7) if wl else None,
        "longest_wks": max(((asat - r["date"]).days / 7 for r in wl), default=None),
        "wl_52": sum((asat - r["date"]).days > 364 for r in wl),
        "referrals": sum(month <= r["date"] <= eom for r in refs),
        "first_seen": sum(r["id"] in first and month <= first[r["id"]] <= eom for r in refs),
        "appts": len(appts),
        "dna_rate": dna / (att + dna) if att + dna else None,
        "discharges": sum(month <= d["date"] <= eom for d in ds.discharges
                          if loc is None or next(r["location"] for r in ds.referrals if r["id"] == d["ref"]) == loc),
    }


@pytest.fixture(scope="module")
def demo():
    return generate()


@pytest.mark.parametrize("loc", ["All", "Home Visit"])
def test_demo_workbook_matches_reference(tmp_path_factory, demo, loc):
    tmp = tmp_path_factory.mktemp("wb")
    src = build_workbook(tmp / "demo.xlsx", demo.tables(), staff=demo.staff, report_month=demo.report_month,
                         start_month=DEMO_START, demo=True, clinic_filter=loc)
    out = recalculate(src, tmp / "out")
    assert scan_errors(out) == {}

    wb = load_workbook(out, data_only=True, read_only=True)
    calc = wb["Calc"]
    rows = list(calc.iter_rows(min_row=M.FIRST, max_row=M.LAST, values_only=True))
    for row in (rows[0], rows[5], rows[-2], rows[-1]):
        month = row[0].date()
        ref = reference(demo, month, None if loc == "All" else loc)
        if row in rows[-2:]:                  # clock-based figures exist for the last two months only
            eom = date(month.year, month.month, calendar.monthrange(month.year, month.month)[1])
            ref |= waiting_figures(demo.tables(), month, eom, None if loc == "All" else loc)
        for key, expected in ref.items():
            got = row[M.metric_col(key) - 1]
            if expected is None:          # nothing to measure: blank, never a made-up zero
                assert got in (None, ""), (loc, month, key)
            else:
                assert got == (expected if isinstance(expected, str) else pytest.approx(expected, abs=1e-6)), (loc, month, key)
    wb.close()


def test_blank_template_calculates_cleanly(tmp_path):
    from clinic_manager.workbook.builder import TEMPLATE_STAFF, template_examples
    src = build_workbook(tmp_path / "t.xlsx", template_examples(), staff=TEMPLATE_STAFF)
    out = recalculate(src, tmp_path / "out")
    assert scan_errors(out) == {}
    wb = load_workbook(out, data_only=True, read_only=True)
    status = column_map(table("Referrals"))["status"]
    assert wb["Referrals"].cell(5, status).value == "Booked"  # the EXAMPLE referral
    wb.close()
