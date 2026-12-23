"""Northern Ireland waiting rules: made-up patients with answers worked out by hand from the protocol.

Source: Integrated Elective Access Protocol, October 2026 (section numbers beside each case).
Report month is June 2026, so 'June' means as at 30 June and 'May' as at 31 May 2026.
Everything is recalculated in one LibreOffice run.
"""
import shutil
from datetime import date

import pytest
from clock_reference import waiting_figures
from openpyxl import load_workbook

from clinic_manager.schema import ROOT, load_kpis, load_schema, table
from clinic_manager.verify import recalculate_many, scan_errors
from clinic_manager.workbook import build_workbook
from clinic_manager.workbook import metrics as M
from clinic_manager.workbook.data_sheets import FIRST_ROW, column_map

LO = (ROOT / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")
pytestmark = pytest.mark.skipif(not LO, reason="LibreOffice not installed")

LOC = "North Clinic"
OFF, REFUSED, UPGRADED = "off", "Refused reasonable offer", "Upgraded to red flag"
BACK, KEPT = "Accepted back", "Clock kept by agreement"


def d(day, month, year=2026):
    return date(year, month, day)


def visit(when, outcome, told=None, kind="New"):
    return {"date": when, "outcome": outcome, "cancel_date": told, "type": kind}


DNA, SEEN, PATIENT, SERVICE, BOOKED = "DNA", "Attended", "Cancelled by Patient", "Cancelled by Service", "Booked"

# id: (protocol section, priority, referred, visits, discharged, (date by hand, reason; BACK goes in its own column),
#      expected clock now, expected clock in June, expected clock in May, why it moved)     OFF = not on the list that day
CASES = {
    "01-plain": ("2.4.1 starts on receipt", "Routine", d(2, 3), [], None, None, d(2, 3), d(2, 3), d(2, 3), ""),
    "02-cancel": ("2.7.3(b) patient cancels", "Routine", d(2, 3), [visit(d(20, 5), PATIENT, d(11, 5))], None, None,
                  d(11, 5), d(11, 5), d(11, 5), "Patient cancelled"),
    "03-dna": ("2.7.1(c) missed, offered another", "Routine", d(2, 3), [visit(d(10, 6), DNA)], None, None,
               d(10, 6), d(10, 6), d(2, 3), "Missed first visit"),
    "04-service": ("2.8.1 service cancels", "Routine", d(2, 3), [visit(d(10, 6), SERVICE, d(1, 6))], None, None,
                   d(2, 3), d(2, 3), d(2, 3), ""),
    "05-refused": ("2.5.2 refuses a reasonable offer", "Routine", d(2, 3), [], None, (d(15, 6), REFUSED),
                   d(15, 6), d(15, 6), d(2, 3), REFUSED),
    "06-short-notice": ("2.5.3 refuses short notice: nothing entered", "Urgent", d(4, 5), [], None, None, d(4, 5), d(4, 5), d(4, 5), ""),
    "07-red-flag": ("1.5.1 upgraded to red flag", "Red flag", d(2, 3), [], None, (d(22, 6), UPGRADED), d(22, 6), d(22, 6), d(2, 3), UPGRADED),
    "08-to-urgent": ("1.5.1 other priority change", "Urgent", d(2, 3), [], None, None, d(2, 3), d(2, 3), d(2, 3), ""),
    "09-back": ("2.7.1(d) discharged, accepted back", "Routine", d(2, 3), [visit(d(12, 5), DNA)], d(19, 5), (d(5, 6), BACK),
                d(5, 6), d(5, 6), OFF, BACK),
    "10-on-the-day": ("2.7.1(c) told on the day = missed", "Routine", d(2, 3), [visit(d(9, 6), PATIENT, d(9, 6))], None, None,
                      d(9, 6), d(9, 6), d(2, 3), "Missed first visit"),
    "11-no-date": ("2.7.3(b) no cancel date: cannot move", "Routine", d(2, 3), [visit(d(9, 6), PATIENT)], None, None, d(2, 3), d(2, 3), d(2, 3), ""),
    "12-later-move": ("trap 1: a July move must not change June", "Routine", d(2, 3), [visit(d(14, 7), PATIENT, d(6, 7))], None, None,
                      d(6, 7), d(2, 3), d(2, 3), "Patient cancelled"),
    "13-two-moves": ("2.7.3(b) then 2.7.1(c): latest wins", "Routine", d(2, 3),
                     [visit(d(20, 5), PATIENT, d(11, 5)), visit(d(17, 6), DNA)], None, None, d(17, 6), d(17, 6), d(11, 5), "Missed first visit"),
    "14-dna-twice": ("2.7.1(e) second miss: decision", "Routine", d(2, 3), [visit(d(6, 5), DNA), visit(d(17, 6), DNA)], None, None,
                     d(17, 6), d(17, 6), d(6, 5), "Missed first visit"),
    "15-cancel-twice": ("2.7.3(c) second cancel: decision", "Routine", d(2, 3),
                        [visit(d(20, 5), PATIENT, d(6, 5)), visit(d(24, 6), PATIENT, d(16, 6))], None, None, d(16, 6), d(16, 6), d(6, 5), "Patient cancelled"),
    "16-seen": ("clock stops at first attended", "Routine", d(2, 3), [visit(d(6, 5), DNA), visit(d(10, 6), SEEN), visit(d(17, 6), DNA, kind="Review")],
                None, None, d(6, 5), OFF, d(6, 5), "Missed first visit"),
    "17-kept": ("clock kept by agreement", "Routine", d(2, 3), [visit(d(6, 5), DNA)], None, (d(2, 3), KEPT), d(2, 3), d(2, 3), d(2, 3), KEPT),
    "18-year-wait": ("52 weeks from referral, clock moved", "Routine", d(3, 3, 2025), [visit(d(20, 5), PATIENT, d(11, 5))], None, None,
                     d(11, 5), d(11, 5), d(11, 5), "Patient cancelled"),
    "19-unknown": ("priority not in Settings", "Soon", d(1, 6), [], None, None, d(1, 6), d(1, 6), OFF, ""),
    "20-left": ("discharged, not accepted back", "Routine", d(2, 3), [visit(d(12, 5), DNA)], d(19, 5), None, d(12, 5), OFF, OFF, "Missed first visit"),
    "21-hand-no-reason": ("hand date without a reason is ignored", "Routine", d(2, 3), [], None, (d(15, 6), ""), d(2, 3), d(2, 3), d(2, 3), ""),
    "22-hand-too-early": ("hand date before the referral is ignored", "Routine", d(2, 3), [], None, (d(2, 2), REFUSED), d(2, 3), d(2, 3), d(2, 3), ""),
    "23-booked": ("booked patients are not in Book Next", "Red flag", d(1, 6), [visit(d(1, 7, 2098), BOOKED)], None, None, d(1, 6), d(1, 6), OFF, ""),
    "24-back-late": ("2.7.1(d) more than four weeks", "Routine", d(2, 3), [visit(d(5, 5), DNA)], d(12, 5), (d(9, 6), BACK),
                     d(9, 6), d(9, 6), OFF, BACK),
    "25-no-priority": ("missing priority", None, d(8, 6), [], None, None, d(8, 6), d(8, 6), OFF, ""),
    "26-back-then-refused": ("2.7.1(d) then 2.5.2: both dates kept", "Routine", d(2, 3), [visit(d(12, 5), DNA)], d(19, 5),
                             [(d(5, 6), BACK), (d(15, 6), REFUSED)], d(15, 6), d(15, 6), OFF, REFUSED),
    "27-back-and-seen": ("2.7.1(d) contact and visit on one day", "Routine", d(2, 3), [visit(d(12, 5), DNA), visit(d(5, 6), SEEN)], d(19, 5),
                         (d(5, 6), BACK), d(5, 6), OFF, OFF, BACK),
    "28-seen-same-day": ("another slot cancelled on the day seen", "Routine", d(2, 3), [visit(d(10, 6), SEEN), visit(d(20, 6), PATIENT, d(10, 6))],
                         None, None, d(2, 3), OFF, d(2, 3), ""),
    "29-downgraded": ("1.5.1 downgrade: hand date must be cleared", "Urgent", d(2, 3), [], None, (d(22, 6), UPGRADED),
                      d(22, 6), d(22, 6), d(2, 3), UPGRADED),
    "30-back-twice": ("2.7.1(d) off the list from the latest discharge", "Routine", d(2, 3), [visit(d(10, 3), DNA), visit(d(12, 5), DNA)],
                      [d(17, 3), d(19, 5)], (d(5, 6), BACK), d(5, 6), d(5, 6), OFF, BACK),
    "31-back-but-kept": ("clock kept by agreement after acceptance back", "Routine", d(2, 3), [visit(d(12, 5), DNA)], d(19, 5),
                         [(d(2, 3), KEPT), (d(5, 6), BACK)], d(2, 3), d(2, 3), OFF, KEPT),
    "32-back-then-left": ("accepted back, then discharged again", "Routine", d(2, 3), [visit(d(12, 5), DNA)], [d(19, 5), d(20, 6)],
                          (d(5, 6), BACK), d(5, 6), OFF, OFF, BACK),
    "33-back-same-day": ("second discharge row dated the day of contact", "Routine", d(2, 3), [visit(d(12, 5), DNA)], [d(19, 5), d(5, 6)],
                         (d(5, 6), BACK), d(5, 6), d(5, 6), OFF, BACK),
    "34-back-too-soon": ("accepted back before any discharge", "Routine", d(2, 3), [visit(d(12, 5), DNA)], d(19, 6),
                         (d(5, 6), BACK), d(5, 6), OFF, d(12, 5), BACK),
    "35-wrong-year": ("told date typed as 2025: cannot move", "Routine", d(2, 3), [visit(d(20, 5), PATIENT, d(11, 5, 2025))], None, None,
                      d(2, 3), d(2, 3), d(2, 3), ""),
    "36-told-after": ("told date after the visit = missed", "Routine", d(2, 3), [visit(d(10, 6), PATIENT, d(1, 7))], None, None,
                      d(10, 6), d(10, 6), d(2, 3), "Missed first visit"),
}
# Worked out by hand: missing or unknown priority first, then Red flag, Urgent, Routine; oldest clock first; ties in row order
QUEUE = ["19-unknown", "25-no-priority", "07-red-flag", "08-to-urgent", "06-short-notice", "29-downgraded",
         "01-plain", "04-service", "11-no-date", "17-kept", "21-hand-no-reason", "22-hand-too-early", "31-back-but-kept", "35-wrong-year",
         "02-cancel", "18-year-wait", "09-back", "30-back-twice", "33-back-same-day", "10-on-the-day", "24-back-late", "03-dna", "36-told-after", "05-refused", "26-back-then-refused", "15-cancel-twice",
         "13-two-moves", "14-dna-twice", "12-later-move"]
CHECKS = {
    "09-back": "", "14-dna-twice": "Decision needed: first visit missed or cancelled twice.",
    "15-cancel-twice": "Decision needed: first visit missed or cancelled twice.", "13-two-moves": "",
    "21-hand-no-reason": "Reason missing: clock not moved.", "22-hand-too-early": "Date or reason not valid: clock not moved.",
    "24-back-late": "Accepted back: check the discharge and the 4-week limit.", "01-plain": "", "26-back-then-refused": "",
    "29-downgraded": "No longer red flag: clear the hand-set date and reason.",
    "31-back-but-kept": "Clock kept: the accepted-back date does not move it.", "32-back-then-left": "", "33-back-same-day": "",
    "34-back-too-soon": "Accepted back: check the discharge and the 4-week limit.",
}
PANEL = {
    "Hand-set clock: date or reason missing or not valid": 2,
    "Patient cancelled first visit, no valid date (clock not moved)": 1,
    "Red flag clock date, but no longer red flag": 1,
    "Settings: priorities not in order of target weeks (shortest first)": 0,
    "Accepted back: no discharge found, or over 4 weeks": 2,
    "Date Cancelled after the visit, in the future, or over a year before": 2,
    "Appointments with no Appt ID": 0,
    "First visit missed or cancelled twice: decision needed": 3,
    "Therapy: red flag priority used": 0,
    "Therapy: seen, but no valid Treatment Started date": 0,
}


def make_tables(cases, treated=()):
    t = {"Referrals": [], "Appointments": [], "Discharges": [], "Staffing": []}
    for rid, (_, prio, start, visits, gone, hand, *_rest) in cases.items():
        r = {"id": rid, "patient": "P" + rid[:2], "date": start, "priority": prio, "location": LOC}
        for when, reason in ([] if not hand else hand if isinstance(hand, list) else [hand]):
            if reason == BACK:
                r["accepted_back"] = when
            else:
                r["clock_manual"], r["clock_reason"] = when, reason
        if rid in dict(treated):
            r["treat_start"] = dict(treated)[rid]
        t["Referrals"].append(r)
        for v in visits:
            t["Appointments"].append({"id": f"A{len(t['Appointments'])}", "ref": rid, "location": LOC, "mins": 30, **v})
        for day in ([] if not gone else gone if isinstance(gone, list) else [gone]):
            t["Discharges"].append({"ref": rid, "date": day, "reason": "DNA policy"})
    return t


THERAPY = {
    "T1-treated": ("5.4.4 stops when treatment starts", "Routine", d(2, 3), [visit(d(6, 5), SEEN)], None, None),
    "T2-assessed": ("5.4.4 seen but not treated: still waiting", "Urgent", d(2, 3), [visit(d(6, 5), SEEN)], None, None),
    "T3-red-flag": ("5.2.1 no red flag in therapy", "Red flag", d(4, 5), [], None, None),
    "T4-dna": ("5.7.1(c) missed", "Routine", d(2, 3), [visit(d(10, 6), DNA)], None, None),
    "T5-back": ("5.7.1(d) discharged, accepted back", "Routine", d(2, 3), [visit(d(12, 5), DNA)], d(19, 5), (d(5, 6), BACK)),
}


@pytest.fixture(scope="module")
def books(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("rules")
    tables, therapy = make_tables(CASES), make_tables(THERAPY, treated={"T1-treated": d(17, 6)}.items())
    kw = dict(report_month=d(1, 6), start_month=d(1, 1))
    full = {t["name"]: t["capacity"] for t in load_schema()["tables"]}
    for t in load_schema()["tables"]:      # short tables: same formulas, quick to build. test_workbook.py uses the full size
        t["capacity"] = 100
    files = [build_workbook(tmp / "ni.xlsx", tables, **kw),
             build_workbook(tmp / "off.xlsx", tables, config={"settings": {"wait_rules": "Referral date only", "service_type": "Therapy (AHP)"}}, **kw),
             build_workbook(tmp / "therapy.xlsx", therapy, config={"settings": {"service_type": "Therapy (AHP)"}}, **kw)]
    for t in load_schema()["tables"]:
        t["capacity"] = full[t["name"]]
    out = {p.stem: load_workbook(p, data_only=True) for p in recalculate_many(files, tmp / "out")}
    return out, tables, therapy, tmp / "out"


def rows(wb, sheet, *keys):
    cmap, ws = column_map(table(sheet)), wb[sheet]
    r, out = FIRST_ROW, {}
    while ws.cell(r, 1).value:
        vals = [ws.cell(r, cmap[k]).value for k in keys]
        out[ws.cell(r, 1).value] = tuple(v.date() if hasattr(v, "date") else ("" if v is None else v) for v in vals)
        r += 1
    return out


def queue(wb):
    ws = wb["Book Next"]
    return [(ws.cell(r, 3).value, ws.cell(r, 13).value) for r in range(10, 70) if ws.cell(r, 3).value]


def calc(wb, row=M.LAST):
    return {m[0]: wb["Calc"].cell(row, M.metric_col(m[0])).value for m in M.METRICS}


def test_clock_dates_match_the_protocol(books):
    got = rows(books[0]["ni"], "Referrals", "clock_date", "clock_asat", "clock_prev", "clock_why")
    want = {rid: (c[6], "" if c[7] == OFF else c[7], "" if c[8] == OFF else c[8], c[9]) for rid, c in CASES.items()}
    assert got == want


def test_moves_are_counted(books):
    got = {k: v[0] for k, v in rows(books[0]["ni"], "Referrals", "clock_moves").items()}
    assert {k: v for k, v in got.items() if v} == {
        **{k: 1 for k in ("02-cancel", "03-dna", "05-refused", "07-red-flag", "10-on-the-day", "12-later-move", "29-downgraded", "16-seen", "18-year-wait", "20-left", "36-told-after")},
        **{k: 2 for k in ("09-back", "13-two-moves", "14-dna-twice", "15-cancel-twice", "24-back-late", "27-back-and-seen", "32-back-then-left", "33-back-same-day", "34-back-too-soon")},
        **{k: 3 for k in ("26-back-then-refused", "30-back-twice")}}


def test_book_next_is_priority_then_longest_wait(books):
    q = queue(books[0]["ni"])
    assert [rid for rid, _ in q] == QUEUE
    assert [a for rid, a in q if rid in ("19-unknown", "25-no-priority")] == ["Set priority"] * 2
    assert dict(q)["14-dna-twice"].startswith("Decision needed")


def test_checks_name_the_problem(books):
    got = rows(books[0]["ni"], "Referrals", "clock_check")
    assert {k: got[k][0] for k in CHECKS} == CHECKS
    ws = books[0]["ni"]["Dashboard"]
    panel = {ws.cell(r, 14).value: ws.cell(r, 22).value for r in range(1, ws.max_row + 1) if ws.cell(r, 14).value}
    assert {k: panel[k] for k in PANEL} == PANEL


@pytest.mark.parametrize("name,therapy", [("ni", False), ("off", False), ("therapy", True)])
@pytest.mark.parametrize("row,start,end", [(M.LAST, d(1, 6), d(30, 6)), (M.PREV, d(1, 5), d(31, 5))])
def test_figures_match_a_separate_calculation(books, name, therapy, row, start, end):
    got = calc(books[0][name], row)
    for key, want in waiting_figures(books[2 if therapy else 1], start, end, therapy=therapy, rules=name != "off").items():
        assert (got[key] in (None, "")) if want is None else got[key] == (want if isinstance(want, str) else pytest.approx(want, abs=1e-9)), key


def test_missed_first_visits_by_hand(books):
    """June, new visits: missed 03, 10 (told on the day), 13, 14, 36; attended 16, 27, 28. Review: missed 16's, none attended."""
    got = calc(books[0]["ni"])
    assert got["dna_new_rate"] == pytest.approx(5 / 8) and got["dna_review_rate"] == 1


def test_referral_date_only_never_moves_a_clock(books):
    wb = books[0]["off"]
    got = rows(wb, "Referrals", "clock_date", "clock_moves", "clock_check")
    assert got == {rid: (c[2], 0, "") for rid, c in CASES.items()}
    f = calc(wb)
    for clock, plain in (("avg_wait_clock", "avg_wait_wks"), ("longest_clock", "longest_wks"), ("wl_52_clock", "wl_52"),
                         ("pct_within_clock", "pct_within"), ("wait_seen_clock", "wait_seen_wks")):
        assert f[clock] == f[plain], clock
    assert f["clock_moved"] == 0
    assert "09-back" not in [rid for rid, _ in queue(wb)]      # as before this feature: a discharge ends the wait


def test_therapy_clock_stops_when_treatment_starts(books):
    wb = books[0]["therapy"]
    got = rows(wb, "Referrals", "status", "seen_stop", "clock_check")
    assert got["T1-treated"][:2] == ("Under Treatment", d(17, 6))
    assert got["T2-assessed"][0] == "Waiting"
    assert got["T5-back"][0] == "Waiting"
    assert rows(wb, "Referrals", "clock_date", "clock_asat", "clock_prev")["T5-back"] == (d(5, 6), d(5, 6), "")
    assert got["T3-red-flag"][2] == "Red flag is not used in therapy."
    ws = wb["Dashboard"]
    panel = {ws.cell(r, 14).value: ws.cell(r, 22).value for r in range(1, ws.max_row + 1) if ws.cell(r, 14).value}
    assert panel["Therapy: red flag priority used"] == 1 and panel["Therapy: seen, but no valid Treatment Started date"] == 1


def test_tiles_say_when_they_use_the_clock(books):
    def labels(wb):
        return {c.value for row in wb["Dashboard"].iter_rows() for c in row if isinstance(c.value, str)}
    ni, off = labels(books[0]["ni"]), labels(books[0]["off"])
    for k in load_kpis():
        assert k.get("clock_name", k["name"]) in ni and k["name"] in off, k["id"]


def test_no_formula_errors(books):
    for name in books[0]:
        assert scan_errors(books[3] / f"{name}.xlsx") == {}, name
