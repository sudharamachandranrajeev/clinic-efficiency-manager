"""The Control Chart sheet itself: every worked example gives the right sentence, and its figures equal the monthly table.

test_control_chart.py checks the rules. This file checks what the sheet does with them: the 14 measures, better or worse, the
target sentence, the reason, the unfinished month, the clinic picker, a new clinic and a record that holds an error.
"""
import shutil
from datetime import date

import pytest
from openpyxl import load_workbook

from clinic_manager.csv_io import read_workbook
from clinic_manager.schema import ROOT, load_schema
from clinic_manager.verify import recalculate_many
from clinic_manager.workbook import build_workbook
from clinic_manager.workbook import control as C
from clinic_manager.workbook import metrics as M

LO = (ROOT / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")
pytestmark = pytest.mark.skipif(not LO, reason="LibreOffice not installed")

NAMES = {m[0]: m[1] for m in C.MEASURES}
CLINICS = load_schema()["lists"]["locations"]["values"]
LAST = date(2026, 6, 1)
PER = 20                                                      # visits in each month of the worked examples
ZIG, WORSE, BETTER = [2, 3] * 12, "Real change, for the worse", "Real change, for the better"
FALLING = [1, 2] * 8 + [12, 11, 10, 9, 8, 7, 6, 5]

# name: (missed visits out of 20 each month, Settings row for the DNA rate, answer, reason holds, target line holds)
EXAMPLES = {
    # average 12.5%, average change 5 points, limits 12.5 +/- 13.3: nothing stands out
    "steady": (ZIG, None, "No real change", "none of the four signs", "≤ 8.0%:  Hit or miss by chance, if nothing changes."),
    # 45% in the last month; upper limit 30.5%
    "jump": (ZIG[:-1] + [9], None, WORSE, "above the upper limit", "The figure is changing"),
    "drop": ([9, 10] * 11 + [9, 1], None, BETTER, "below the lower limit", "The figure is changing"),
    # average 20.8%; the last eight months are 5% or 10%
    "run": ([5, 6] * 8 + [1, 2] * 4, None, BETTER, "8 months in a row below the middle line", "The figure is changing"),
    "few": (ZIG[:14], None, "Too early to say", "Limits need 15 months of figures. There are 14 so far.", "Too early to say"),
    # still above the average of 19.2% for eight months, but falling for eight: the sign for the worse decides
    "both": (FALLING, None, WORSE, "Signs point both ways", "The figure is changing"),
    "meets": (ZIG, ("lower", 0.3, 0.03), "No real change", "none", "≤ 30.0%:  Will usually meet it, if nothing changes."),
    # limits 29% to 56%, target 8%
    "misses": ([8, 9] * 12, None, "No real change", "none", "≤ 8.0%:  Will usually miss it, if nothing changes."),
    # the same jump when a higher figure is better
    "higher": (ZIG[:-1] + [9], ("higher", 0.3, 0.03), BETTER, "above the upper limit", "≥ 30.0%"),
    "higher_misses": (ZIG, ("higher", 0.5, 0.03), "No real change", "none", "≥ 50.0%:  Will usually miss it"),
    "higher_meets": ([8, 9] * 12, ("higher", 0.1, 0.03), "No real change", "none", "≥ 10.0%:  Will usually meet it"),
    "no_direction": (ZIG[:-1] + [9], ("info", None, None), "Real change: higher than usual", "above the upper limit", "This measure has no target."),
    "blank_target": (ZIG, ("higher", None, None), "No real change", "none", "This measure has no target."),
}


def month(n, last=LAST):
    """The month n months before `last`."""
    y, m = divmod(last.year * 12 + last.month - 1 - n, 12)
    return date(y, m + 1, 1)


def visits(missed, last=LAST, clinic=CLINICS[0]):
    return [{"id": f"A{i}-{j}", "ref": "R1", "date": month(len(missed) - 1 - i, last).replace(day=2 + j), "location": clinic, "type": "Review",
             "mins": 30, "outcome": "DNA" if j < k else "Attended"} for i, k in enumerate(missed) for j in range(PER)]


def referral(n, d, clinic):
    return {"id": f"R{n}", "patient": f"P{n}", "date": d, "location": clinic, "priority": "Routine"}


@pytest.fixture(scope="module")
def short_tables():
    tables = load_schema()["tables"]
    full = [t["capacity"] for t in tables]
    for t in tables:
        t["capacity"] = PER * 26 if t["name"] == "Appointments" else 160
    yield
    for t, c in zip(tables, full):
        t["capacity"] = c


def build(path, tables, last=LAST, pick="dna_rate", clinic="All", config=None):
    empty = {"Referrals": [referral(1, month(30, last), CLINICS[0])], "Appointments": [], "Discharges": [], "Staffing": []}
    return build_workbook(path, empty | tables, report_month=last, start_month=month(40, last), clinic_filter=clinic, config=config), pick, clinic


def pick_and_recalculate(tmp, books):
    """books: [(file, measure, clinic)]. Pick on the sheet as a user would, then recalculate all of them in one run."""
    for f, pick, clinic in books:
        wb = load_workbook(f)
        wb[C.SHEET]["C4"], wb[C.SHEET]["C5"] = NAMES[pick], clinic
        wb.save(f)
    return {f.stem: load_workbook(f, data_only=True) for f in recalculate_many([b[0] for b in books], tmp / "out")}


def line(wb, r):
    return wb[C.SHEET].cell(r, 3).value


def plotted(wb):
    """{month: figure} behind the chart."""
    ws = wb[M.CHART_SHEET]
    return {ws.cell(r, 1).value.date(): ws.cell(r, 6).value for r in range(C.RAW1, C.RAW_N + 1) if isinstance(ws.cell(r, 6).value, (int, float))}


@pytest.fixture(scope="module")
def examples(tmp_path_factory, short_tables):
    tmp = tmp_path_factory.mktemp("sentences")
    return pick_and_recalculate(tmp, [build(tmp / f"{k}.xlsx", {"Appointments": visits(missed)}, config={"kpis": {"dna_rate": row}} if row else None)
                                      for k, (missed, row, *_) in EXAMPLES.items()])


@pytest.mark.parametrize("name", EXAMPLES)
def test_every_worked_example_gives_the_right_sentence(examples, name):
    missed, _, answer, why, target = EXAMPLES[name]
    wb = examples[name]
    assert line(wb, 7) == answer
    assert why in line(wb, 8)
    assert target in line(wb, 9)
    assert list(plotted(wb).values()) == pytest.approx([k / PER for k in missed])
    assert line(wb, 10) == f"{month(0):%b %y}:  {missed[-1] / PER:.1%}  (out of {PER} visits)"
    if name == "both":
        assert line(wb, 8).index("above the middle line") < line(wb, 8).index("falling")          # the deciding sign comes first


def test_months_are_marked_better_or_worse(examples):
    mark = lambda name: [examples[name][C.SHEET].cell(r, 6).value or "" for r in range(40, 40 + C.SPAN)]
    assert mark("jump") == [""] * 23 + ["◆ Worse"]
    assert mark("higher") == [""] * 23 + ["▲ Better"]
    assert mark("no_direction") == [""] * 23 + ["■ Unusual"]
    assert mark("steady") == [""] * 24
    assert mark("run")[-8:] == ["▲ Better"] * 8


@pytest.fixture(scope="module")
def special(tmp_path_factory, short_tables):
    tmp, now = tmp_path_factory.mktemp("special"), date.today().replace(day=1)
    old, new = CLINICS[:2]
    refs = [referral(f"{i}-{j}", month(i).replace(day=3 + j), old) for i in range(24) for j in range(4 + i % 2)]
    refs += [referral(f"n{i}-{j}", month(i).replace(day=3 + j), new) for i in range(5) for j in range(8)]
    hours = [{"week": month(23 - i).replace(day=6), "staff": "Alex Morgan", "contracted": 40, "annual_leave": "n/a" if i == 10 else 4 + i % 2} for i in range(24)]
    return pick_and_recalculate(tmp, [
        # this month has only just begun and every visit so far was missed
        build(tmp / "running.xlsx", {"Appointments": visits(ZIG + [PER], now)}, last=now),
        build(tmp / "new_clinic.xlsx", {"Referrals": refs}, pick="referrals", clinic=new),
        build(tmp / "all_clinics.xlsx", {"Referrals": refs}, pick="referrals"),
        build(tmp / "no_clinic.xlsx", {"Referrals": refs}, pick="referrals", clinic=CLINICS[2]),
        build(tmp / "error.xlsx", {"Staffing": hours}, pick="staff_avail"),
        build(tmp / "error_new_clinic.xlsx", {"Staffing": hours, "Referrals": refs}, pick="staff_avail", clinic=new)])


def test_the_month_that_has_not_ended_is_left_out(special):
    wb = special["running"]
    assert line(wb, 7) == "No real change" and max(plotted(wb)) == month(1, date.today().replace(day=1)) and max(plotted(wb).values()) == 3 / PER


def test_a_new_clinic_starts_at_its_own_first_referral(special):
    assert plotted(special["new_clinic"]) == {month(i): 8 for i in range(5)}
    assert line(special["new_clinic"], 7) == "Too early to say"
    assert len(plotted(special["all_clinics"])) == 24
    assert line(special["no_clinic"], 7) == "No figures for this measure and clinic."


@pytest.mark.parametrize("name", ["error", "error_new_clinic"])
def test_a_record_with_an_error_leaves_out_its_month_and_says_so(special, name):
    wb = special[name]                                         # workforce figures cover the whole team, so a new clinic changes nothing
    assert len(plotted(wb)) == 23 and month(13) not in plotted(wb)
    assert line(wb, 7) == "No real change"
    assert line(wb, 12).startswith("LEFT OUT: 1 month where a record holds an error")
    assert "LEFT OUT" not in line(special["running"], 12)


@pytest.fixture(scope="module")
def measured(tmp_path_factory, short_tables):
    """The fictional records of the upgrade test: every measure for one clinic, and three for all clinics."""
    tmp = tmp_path_factory.mktemp("measured")
    tables, staff = read_workbook(ROOT / "tests" / "data" / "workbook_before_control_chart.xlsx")
    one = {c: build_workbook(tmp / f"{c}.xlsx", tables, staff=staff, report_month=date(2026, 9, 1), start_month=date(2025, 1, 1), clinic_filter=c)
           for c in ("All", "South Clinic")}
    books = [(shutil.copy(one[c], tmp / f"{k}_{c[:3]}.xlsx"), k, c) for c, keys in (("South Clinic", NAMES), ("All", ("avg_wait_wks", "wait_seen_clock", "net_change"))) for k in keys]
    return pick_and_recalculate(tmp, books)


@pytest.mark.parametrize("key,clinic", [(k, "Sou") for k in NAMES] + [(k, "All") for k in ("avg_wait_wks", "wait_seen_clock", "net_change")])
def test_figures_equal_the_monthly_table(measured, key, clinic):
    """Calc is checked against a separate Python calculation in test_workbook.py and test_waiting_rules.py."""
    wb = measured[f"{key}_{clinic}"]
    assert no_errors(wb)
    got, calc = plotted(wb), wb["Calc"]
    want = {calc.cell(r, 1).value.date(): calc.cell(r, M.metric_col(key)).value for r in range(M.FIRST, M.LAST + 1)}
    first = min(d for d in want if d >= date(2025, 9, 1))
    compared = 0
    for d, v in want.items():
        if d in got:
            assert got[d] == pytest.approx(v, abs=1e-9), (key, d)
            compared += 1
        else:                                                   # no figure, or before this clinic's first referral
            assert v in (None, "", 0) or d == first or not got or d <= min(got), (key, d, v)
    assert compared >= (2 if key in ("sickness_pct", "staff_avail") else 7), (key, compared)


def no_errors(wb):
    return not [c.coordinate for row in wb[C.SHEET].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("#")]
