"""Action List: made-up patients with answers worked out by hand from the protocol and the batch plan.

The clock in the workbook is stopped at Wednesday 15 July 2026. Monday 13 July is a Northern Ireland bank holiday
(12 July falls on a Sunday), so a referral received on Friday 10 July has had two working days: Tuesday 14 and today.
Sections are from the Integrated Elective Access Protocol, October 2026.
"""
import shutil
from datetime import date, datetime

import pytest
from action_reference import action_order, patients
from fixed_clock import stop_clock
from openpyxl import load_workbook

from clinic_manager.sample_data import generate
from clinic_manager.schema import ROOT, load_schema, table
from clinic_manager.verify import recalculate_many, scan_errors
from clinic_manager.workbook import action_list as AL
from clinic_manager.workbook import build_workbook
from clinic_manager.workbook import metrics as M
from clinic_manager.workbook.data_sheets import FIRST_ROW, column_map

LO = (ROOT / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")
pytestmark = pytest.mark.skipif(not LO, reason="LibreOffice not installed")

TODAY = date(2026, 7, 15)
HOLIDAYS = {date.fromisoformat(h["date"]) for h in load_schema()["holidays"]}
NORTH, SOUTH = "North Clinic", "South Clinic"


def d(day, month, year=2026):
    return date(year, month, day)


NOW = d(14, 7)
SEEN, DNA, BOOKED, CANCELLED = "Attended", "DNA", "Booked", "Cancelled by Patient"


def ref(received, prio="Routine", **typed):
    """A referral with every step done on the day and a list check yesterday. Pass a value (or None) to change a step."""
    return {"date": received, "priority": prio, "registered": received, "triaged": received, "triage_result": "Accept", "told": received,
            "updated": None, "checked": NOW, "check_result": "Still needed", **typed}


def visit(when, outcome, due=None, risk=None, kind="Review", cancelled=None):
    return {"date": when, "outcome": outcome, "review_due": due, "review_risk": risk, "type": kind, "cancel_date": cancelled}


OPEN = dict(triaged=None, triage_result=None, told=None)
OLD = d(2, 3)
# id: (rule, referral, visits, discharges, problems, counted from, what to do)
CASES = {
    "01-up-to-date": ("nothing missing", ref(d(1, 7)), [], [], "", None, ""),
    "02-red-late": ("2.3.4 red flag: Friday + 1 working day = Tuesday, after the bank holiday", ref(d(10, 7), "Red flag", **OPEN), [], [], "A", d(14, 7), "Triage now"),
    "03-red-in-time": ("2.3.4 red flag received Tuesday: due today", ref(d(14, 7), "Red flag", **OPEN), [], [], "", None, ""),
    "04-triage-late": ("2.3.4 Wednesday + 3 = Tuesday (without the holiday: Monday)", ref(d(8, 7), **OPEN), [], [], "F", d(14, 7), "Triage now"),
    "05-triage-due-today": ("2.3.4 Thursday + 3 = Wednesday, today", ref(d(9, 7), **OPEN), [], [], "", None, ""),
    "06-not-registered": ("2.3.1 Friday + 1 = Tuesday", ref(d(10, 7), registered=None, **OPEN), [], [], "F", d(14, 7), "Register the referral"),
    "07-weekend": ("2.3.1 received Saturday: + 1 = Tuesday", ref(d(11, 7), registered=None, **OPEN), [], [], "F", d(14, 7), "Register the referral"),
    "08-not-told": ("2.3.5 triaged Friday, + 1 = Tuesday", ref(d(8, 7), triaged=d(10, 7), told=None), [], [], "F", d(14, 7), "Tell the patient"),
    "09-tell-today": ("2.3.5 triaged Tuesday: due today", ref(d(9, 7), triaged=d(14, 7), told=None), [], [], "", None, ""),
    "10-returned": ("2.3.7 returned but still open", ref(d(3, 7), triaged=d(6, 7), triage_result="Return", told=None), [], [], "E", d(6, 7), "Close the referral"),
    "11-returned-closed": ("2.3.7 returned and closed", ref(d(3, 7), triaged=d(6, 7), triage_result="Return", told=None), [], [(d(7, 7), {})], "", None, ""),
    "12-not-needed": ("list check: no longer needed, still open", ref(OLD, checked=d(1, 7), check_result="No longer needed"), [], [], "E", d(1, 7), "Close the referral"),
    "13-overdue": ("2.6.2 past its date", ref(OLD), [visit(d(1, 4), SEEN, d(1, 7))], [], "B", d(1, 7), "Overdue review"),
    "14-due-today": ("overdue only from the day after; 2.6.3 not booked", ref(OLD), [visit(d(1, 4), SEEN, d(15, 7))], [], "G", d(15, 7), "Book the review"),
    "15-high-risk": ("high risk first, though less overdue", ref(OLD), [visit(d(1, 4), SEEN, d(10, 7), "High")], [], "B", d(10, 7), "Overdue review"),
    "16-seen-again": ("trap 5: seen again with no new date", ref(OLD), [visit(d(1, 4), SEEN, d(1, 6)), visit(d(10, 6), SEEN)], [], "C", d(10, 6), "Decide the next step"),
    "17-missed-review": ("trap 6: a missed review keeps its date", ref(OLD), [visit(d(1, 4), SEEN, d(1, 7)), visit(d(30, 6), DNA)], [], "B", d(1, 7), "Overdue review"),
    "18-new-date": ("2.7.2(d) new date typed on the missed visit", ref(OLD), [visit(d(1, 4), SEEN, d(1, 7)), visit(d(30, 6), DNA, d(20, 8))], [], "G", d(20, 8), "Book the review"),
    "19-seven-weeks": ("2.6.3 due in 43 days: not yet", ref(OLD), [visit(d(1, 4), SEEN, d(27, 8))], [], "", None, ""),
    "20-review-booked": ("due soon and booked", ref(OLD), [visit(d(1, 4), SEEN, d(1, 8)), visit(d(29, 7), BOOKED)], [], "", None, ""),
    "21-overdue-booked": ("booked, but already past its date", ref(OLD), [visit(d(1, 4), SEEN, d(1, 7)), visit(d(29, 7), BOOKED)], [], "B", d(1, 7), "Overdue review"),
    "22-no-next-step": ("2.12.2 seen, nothing recorded", ref(OLD), [visit(d(1, 7), SEEN, kind="New")], [], "C", d(1, 7), "Decide the next step"),
    "23-next-booked": ("2.12.2 review booked", ref(OLD), [visit(d(1, 7), SEEN, kind="New"), visit(d(29, 7), BOOKED)], [], "", None, ""),
    "24-discharged": ("2.12.2 discharged", ref(OLD), [visit(d(1, 7), SEEN, kind="New")], [(d(2, 7), {})], "", None, ""),
    "25-no-outcome": ("trap 1: first visit passed, still Booked", ref(OLD), [visit(d(8, 7), BOOKED, kind="New")], [], "D", d(8, 7), "Record the outcome"),
    "26-visit-today": ("today's visit is not late", ref(OLD), [visit(d(15, 7), BOOKED, kind="New")], [], "", None, ""),
    "27-review-no-outcome": ("one problem, not two", ref(OLD), [visit(d(1, 4), SEEN), visit(d(8, 7), BOOKED)], [], "D", d(8, 7), "Record the outcome"),
    "28-letter-missing": ("1.8.3 letter to the GP missing", ref(OLD), [], [(d(1, 7), {"list_check": "Yes", "pt_letter": d(2, 7)})], "H", d(1, 7), "Send the letters"),
    "29-letters-sent": ("1.8.3 both sent", ref(OLD), [], [(d(1, 7), {"list_check": "Yes", "pt_letter": d(2, 7), "gp_letter": d(2, 7)})], "", None, ""),
    "30-other-discharge": ("not a list check", ref(OLD), [], [(d(1, 7), {"list_check": "No"})], "", None, ""),
    "31-six-months": ("Ombudsman R3.2: six months today", ref(d(15, 1)), [], [], "I", d(15, 7), "Send an update"),
    "32-day-short": ("one day short of six months", ref(d(16, 1)), [], [], "", None, ""),
    "33-updated": ("update sent in March", ref(d(1, 7, 2025), updated=d(1, 3)), [], [], "", None, ""),
    "34-update-old": ("last update six months ago", ref(d(1, 7, 2025), updated=d(10, 1)), [], [], "I", d(10, 7), "Send an update"),
    "35-booked-no-update": ("a visit is booked, so no update needed", ref(d(1, 7, 2025)), [visit(d(29, 7), BOOKED, kind="New")], [], "", None, ""),
    "36-check-due": ("1.8.1 four weeks today, never checked", ref(d(17, 6), checked=None, check_result=None), [], [], "J", d(15, 7), "Check the record"),
    "37-check-not-due": ("1.8.1 one day short", ref(d(18, 6), checked=None, check_result=None), [], [], "", None, ""),
    "38-check-again": ("1.8.1 last check five weeks ago", ref(OLD, checked=d(10, 6)), [], [], "J", d(8, 7), "Check the record"),
    "39-before-timers": ("trap 2: received before the timers start", ref(d(22, 12, 2025), registered=None, updated=NOW, **OPEN), [], [], "", None, ""),
    "40-nothing-typed": ("three problems, one line. 2 January + 3 = 7 January", ref(d(2, 1), registered=None, checked=None, check_result=None, **OPEN), [], [], "FIJ", d(7, 1), "Triage now"),
    "41-impossible-date": ("triage date before the referral is ignored. 6 July + 3 = 9 July", ref(d(6, 7), triaged=d(1, 7), told=None), [], [], "F", d(9, 7), "Triage now"),
    "42-future-date": ("triage date in the future is ignored", ref(d(6, 7), triaged=d(1, 8), told=None), [], [], "F", d(9, 7), "Triage now"),
    "43-risk-lowered": ("the latest risk counts", ref(OLD), [visit(d(1, 4), SEEN, d(1, 7), "High"), visit(d(30, 6), DNA, d(5, 7), "Normal")], [], "B", d(5, 7), "Overdue review"),
    "44-accepted-back": ("an earlier discharge does not hide a returned patient", ref(OLD, accepted_back=d(9, 6), checked=d(10, 6)),
                         [visit(d(5, 5), DNA, kind="New")], [(d(12, 5), {})], "J", d(8, 7), "Check the record"),
    "45-easter": ("2.3.4 Thursday 2 April + 3 = Thursday 9 April", ref(d(2, 4), triaged=d(9, 4), told=d(10, 4)), [], [], "", None, ""),
    "46-easter-late": ("one day later is late; told Monday is in time", ref(d(2, 4), triaged=d(10, 4), told=d(13, 4)), [], [], "", None, ""),
    "47-told-late": ("2.3.5 told two working days after triage", ref(d(2, 4), triaged=d(9, 4), told=d(13, 4)), [], [], "", None, ""),
    "48-old-risk": ("a risk set before the last visit no longer counts", ref(OLD), [visit(d(1, 4), SEEN, d(1, 6), "High"), visit(d(10, 6), SEEN, d(3, 7))], [], "B", d(3, 7), "Overdue review"),
    "49-cancelled-first": ("cancelled 1 June, then seen 10 June: the date set at the visit is the newer one", ref(OLD),
                           [visit(d(1, 4), SEEN), visit(d(1, 9), CANCELLED, d(15, 12), "Normal", cancelled=d(1, 6)), visit(d(10, 6), SEEN, d(30, 6), "High")],
                           [], "B", d(30, 6), "Overdue review"),
    "50-cancelled-no-step": ("cancelled 1 June, then seen 1 July with nothing typed", ref(OLD),
                             [visit(d(1, 4), SEEN), visit(d(1, 9), CANCELLED, d(15, 12), cancelled=d(1, 6)), visit(d(1, 7), SEEN)], [], "C", d(1, 7), "Decide the next step"),
    "51-cancelled-later": ("seen 1 April, then a later visit cancelled on 1 July with a new date", ref(OLD),
                           [visit(d(1, 4), SEEN, d(1, 7)), visit(d(1, 9), CANCELLED, d(10, 8), cancelled=d(1, 7))], [], "G", d(10, 8), "Book the review"),
}
SOUTH_IDS = ("13-overdue", "36-check-due")
# Worked out by hand: problem 1 to 10, then the oldest date, then row order. High risk goes to the top of the overdue reviews
ORDER = ["02-red-late", "49-cancelled-first", "15-high-risk", "13-overdue", "17-missed-review", "21-overdue-booked", "48-old-risk", "43-risk-lowered",
         "16-seen-again", "22-no-next-step", "50-cancelled-no-step", "25-no-outcome", "27-review-no-outcome", "12-not-needed", "10-returned",
         "40-nothing-typed", "41-impossible-date", "42-future-date", "04-triage-late", "06-not-registered", "07-weekend", "08-not-told",
         "14-due-today", "51-cancelled-later", "18-new-date", "28-letter-missing", "34-update-old", "31-six-months", "38-check-again", "44-accepted-back", "36-check-due"]
COUNTS = [1, 7, 3, 2, 2, 7, 3, 1, 3, 4, 0]
PANEL = {"Registered or triaged before the referral date": 1, "Patient told before the referral or its triage": 0, "Review Due By earlier than the day it was set": 0,
         "Triage, letter, update or list-check date in the future": 1, "List check result with no Last Checked date": 0,
         "Settings: no bank holidays listed for this year": 0, "Review Due By typed on a visit still marked 'Booked' (not used)": 0,
         "Action List: wrong or missing date, or an error, in a record": 0, "Settings: a limit, start date or bank holiday that cannot be used": 0,
         "Referrals with no Referral ID (left out everywhere)": 0}

# Records with mistakes in them. Nobody may drop off the list without a line, and one bad cell must not empty it.
# id: (referral, visits, discharges, problems)
TROUBLE = {
    "no-date": (ref(None, "Red flag", registered=None, checked=None, **OPEN), [], [], "K"),
    "text-date": (ref("01/06/2026", "Red flag", registered=None, checked=None, **OPEN), [], [], "K"),
    "future-referral": (ref(d(1, 7, 2062), "Red flag", registered=None, checked=None, **OPEN), [], [], "K"),
    "error-priority": (ref(OLD, "#N/A"), [visit(d(1, 7), SEEN)], [], "K"),
    "error-clinic": (ref(OLD, location="#N/A"), [visit(d(1, 4), SEEN, d(4, 7))], [], "B"),
    "no-clinic": (ref(OLD, location=None), [visit(d(1, 4), SEEN, d(2, 7))], [], "B"),
    "future-discharge": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 7))], [(d(1, 7, 2062), {})], "K"),
    "seen-after-discharge": (ref(OLD), [visit(d(1, 4), SEEN), visit(d(1, 6), SEEN, d(1, 7))], [(d(1, 5), {})], "K"),
    "booked-after-discharge": (ref(OLD), [visit(d(1, 4), SEEN), visit(d(29, 7), BOOKED)], [(d(1, 5), {})], "K"),
    "discharged-again": (ref(OLD), [visit(d(1, 4), SEEN), visit(d(1, 6), SEEN)], [(d(1, 5), {}), (d(5, 6), {})], ""),
    "two-bookings": (ref(OLD), [visit(d(1, 4), SEEN, d(3, 7)), visit(d(20, 10), BOOKED), visit(d(20, 7), BOOKED)], [], "B"),
    "due-on-booked-row": (ref(OLD), [visit(d(1, 4), SEEN), visit(d(29, 7), BOOKED, d(1, 7))], [], ""),
    "received-2pm": (ref(datetime(2026, 7, 1, 14), registered=d(1, 7), triaged=d(1, 7), told=d(1, 7)), [], [], ""),
    "letters-then-back": (ref(OLD, accepted_back=d(9, 6)), [], [(d(12, 5), {"list_check": "Yes"})], ""),
    "closed-before-limit": (ref(d(8, 7), **OPEN), [], [(d(9, 7), {})], ""),
    "closed-after-limit": (ref(d(8, 7), **OPEN), [], [(d(15, 7), {})], ""),
    "triage-late": (ref(d(8, 7), **OPEN), [], [], "F"),
    "review-2062": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 7, 2062))], [], "K"),
    "booked-2062": (ref(OLD), [visit(d(1, 4), SEEN), visit(d(1, 8, 2062), BOOKED)], [], "K"),
    "seen-next-year": (ref(OLD), [visit(d(1, 4), SEEN, d(2, 7)), visit(d(1, 7, 2027), SEEN, d(1, 9, 2027))], [], "CK"),
    "review-in-5-years": (ref(OLD), [visit(d(1, 7), SEEN, d(1, 7, 2031))], [], ""),
    "back-too-early": (ref(OLD, accepted_back=d(9, 5)), [], [(d(12, 5), {})], "K"),
    "back-as-text": (ref(OLD, accepted_back="9 June"), [], [(d(12, 5), {})], "K"),
    "back-2062": (ref(OLD, accepted_back=d(9, 6, 2062)), [], [(d(12, 5), {})], "K"),
    "back-error": (ref(OLD, accepted_back="#N/A"), [], [(d(12, 5), {})], "K"),
    "back-then-closed": (ref(OLD, accepted_back=d(9, 6)), [], [(d(12, 5), {}), (d(1, 7), {})], ""),
    "letter-2062": (ref(OLD), [], [(d(1, 7), {"list_check": "Yes", "pt_letter": d(2, 7), "gp_letter": d(2, 7, 2062)})], "H"),
    "letter-as-text": (ref(OLD), [], [(d(1, 7), {"list_check": "Yes", "pt_letter": d(2, 7), "gp_letter": "not sent"})], "H"),
    "letter-error": (ref(OLD), [], [(d(1, 7), {"list_check": "Yes", "pt_letter": None, "gp_letter": "#N/A"})], "H"),
    "letters-day-before": (ref(OLD), [], [(d(1, 7), {"list_check": "Yes", "pt_letter": d(30, 6), "gp_letter": d(30, 6)})], ""),
    "last-visit-2pm": (ref(OLD), [visit(datetime(2026, 7, 1, 14), SEEN)], [(d(1, 7), {})], ""),
    "high-risk-4pm": (ref(OLD), [visit(datetime(2026, 4, 1, 16), SEEN, d(10, 7), "High")], [], "B"),
    "registered-2062": (ref(d(9, 7), registered=d(9, 7, 2062), **OPEN), [], [], "F"),
    "cancelled-no-date": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 7)), visit(d(1, 9), CANCELLED, d(15, 12))], [], "BK"),
    "brought-forward": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 12)), visit(d(1, 9), CANCELLED, d(1, 7), "High")], [], "K"),
    "missed-next-year": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 12)), visit(d(1, 6, 2027), DNA, d(1, 7))], [], "K"),
    "seen-no-date": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 12)), visit(None, SEEN, d(1, 7))], [], "K"),
    "review-as-text": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 12)), visit(d(1, 6), DNA, "1 July")], [], "K"),
    "risk-no-date": (ref(OLD), [visit(d(1, 4), SEEN, d(1, 12)), visit(d(1, 9), CANCELLED, None, "High")], [], "K"),
    "holiday-still-counts": (ref(d(9, 7), **OPEN), [], [], ""),
    "check-due": (ref(OLD, checked=d(10, 6)), [], [], "J"),
}
BAD_SETTINGS = {"settings": {"triage_days": "3 days", "check_weeks": "Off", "told_days": 46000, "timers_from": -5},
                "holidays": [("Battle of the Boyne", d(13, 7)), ("Closed day", "3 Aug"), ("Slip", -1)]}
THERAPY = {
    "assessed-no-next-step": (ref(OLD), [visit(d(1, 7), SEEN, kind="New")], [], "C"),
    "treated-no-next-step": (ref(OLD, treat_start=d(1, 5)), [], [], "C"),
    "assessed-and-booked": (ref(OLD), [visit(d(1, 7), SEEN, kind="New"), visit(d(29, 7), BOOKED)], [], ""),
    "not-seen": (ref(OLD), [], [], ""),
}


def small_tables(cases):
    t = {"Referrals": [], "Appointments": [], "Discharges": [], "Staffing": []}
    for i, (rid, (r, visits, gone, _)) in enumerate(cases.items()):
        t["Referrals"].append({"id": rid, "patient": f"P{i}", "location": NORTH, **r})
        t["Appointments"] += [{"id": f"A{i}-{j}", "ref": rid, "location": NORTH, "mins": 30, **v} for j, v in enumerate(visits)]
        t["Discharges"] += [{"ref": rid, "date": day, "reason": "Treatment complete", **x} for day, x in gone]
    return t


def make_tables():
    t = {"Referrals": [], "Appointments": [], "Discharges": [], "Staffing": []}
    for rid, (_, r, visits, gone, *_rest) in CASES.items():
        where = SOUTH if rid in SOUTH_IDS else NORTH
        t["Referrals"].append({"id": rid, "patient": "P" + rid[:2], "location": where, **r})
        t["Appointments"] += [{"id": f"A{rid[:2]}{i}", "ref": rid, "location": where, "mins": 30, **v} for i, v in enumerate(visits)]
        t["Discharges"] += [{"ref": rid, "date": day, "reason": "Treatment complete", **x} for day, x in gone]
    return t


def set_cells(path, **cells):
    wb = load_workbook(path)
    for a, v in cells.items():
        wb["Action List"][a] = v
    wb.save(path)


DEMO_DAY = date(2026, 9, 24)


@pytest.fixture(scope="module")
def books(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("actions")
    tables, demo = make_tables(), generate()
    kw = dict(report_month=d(1, 4), start_month=d(1, 1))
    caps = {t["name"]: t["capacity"] for t in load_schema()["tables"]}
    try:
        for t in load_schema()["tables"]:                                # short tables: same formulas, quick to build
            t["capacity"] = 100
        limits = {"settings": {k: None for k in ("reg_days", "triage_days", "redflag_days", "told_days", "soon_weeks", "update_months", "check_weeks")}}
        files = {"on": build_workbook(tmp / "on.xlsx", tables, **kw),
                 "off": build_workbook(tmp / "off.xlsx", tables, config={"settings": {"action_on": "Off"}}, **kw),
                 "blank": build_workbook(tmp / "blank.xlsx", tables, config=limits, **kw),
                 "trouble": build_workbook(tmp / "trouble.xlsx", small_tables(TROUBLE), config=BAD_SETTINGS, **kw),
                 "therapy": build_workbook(tmp / "therapy.xlsx", small_tables(THERAPY), config={"settings": {"service_type": "Therapy (AHP)"}}, **kw),
                 "ref_only": build_workbook(tmp / "ref_only.xlsx", small_tables({k: TROUBLE[k] for k in ("letters-then-back", "check-due", "no-clinic", "booked-after-discharge")}),
                                            config={"settings": {"wait_rules": "Referral date only"}}, **kw),
                 "south": build_workbook(tmp / "south.xlsx", tables, clinic_filter=SOUTH, **kw)}
        no_id = load_workbook(files["trouble"])                           # a red flag typed with no Referral ID
        for key, v in (("patient", "P99"), ("date", d(1, 7)), ("priority", "Red flag")):
            no_id["Referrals"].cell(FIRST_ROW + len(TROUBLE), column_map(table("Referrals"))[key], v)
        no_id.save(files["trouble"])
        for t in load_schema()["tables"]:
            t["capacity"] = {"Referrals": 1700, "Appointments": 6500, "Discharges": 1300, "Staffing": 900}[t["name"]]
        files["demo"] = build_workbook(tmp / "demo.xlsx", demo.tables(), staff=demo.staff, report_month=demo.report_month, start_month=date(2024, 10, 1))
    finally:
        for t in load_schema()["tables"]:
            t["capacity"] = caps[t["name"]]
    set_cells(files["south"], D4=SOUTH, I4="List check due")
    set_cells(files["ref_only"], D4=NORTH)
    for name, f in files.items():
        stop_clock(f, DEMO_DAY if name == "demo" else TODAY)
    out = recalculate_many(list(files.values()), tmp / "out")
    return {p.stem: load_workbook(p, data_only=True) for p in out}, tables, demo, tmp / "out"


def rows(wb, *keys):
    cmap, ws, r, out = column_map(table("Referrals")), wb["Referrals"], FIRST_ROW, {}
    while ws.cell(r, 1).value:
        out[ws.cell(r, 1).value] = tuple("" if (v := ws.cell(r, cmap[k]).value) is None else v.date() if isinstance(v, datetime) else v for k in keys)
        r += 1
    return out


def shown(wb):
    """Lines of the list: referral, what to do, date, days, risk, next booking, others."""
    ws = wb["Action List"]
    pick = lambda r: [ws.cell(r, c).value for c in (4, 3, 9, 10, 11, 12, 13)]
    return [[v.date() if isinstance(v, datetime) else v for v in pick(r)] for r in range(AL.HDR + 1, AL.HDR + AL.ACTION_ROWS + 1) if ws.cell(r, 4).value]


def counts(wb):
    return [wb["Action List"].cell(AL.COUNT_ROW + (i if i < 5 else i - 5), 7 if i < 5 else 13).value for i in range(11)]


def panel(wb):
    ws = wb["Dashboard"]
    return {ws.cell(r, 14).value: ws.cell(r, 22).value for r in range(1, ws.max_row + 1) if ws.cell(r, 14).value}


def calc(wb, key, row=M.LAST):
    return wb["Calc"].cell(row, M.metric_col(key)).value


def test_every_patient_has_the_right_problems(books):
    got = rows(books[0]["on"], "act_codes")
    assert {k: v[0] for k, v in got.items()} == {rid: c[4] for rid, c in CASES.items()}


def test_list_order_dates_and_wording(books):
    lines = shown(books[0]["on"])
    assert [x[0] for x in lines] == ORDER
    assert {x[0]: (x[2], x[1]) for x in lines} == {rid: (c[5], c[6]) for rid, c in CASES.items() if c[4]}
    got = {x[0]: x[1:] for x in lines}
    assert got["13-overdue"][2:] == [14, None, None, 0]                      # 1 to 15 July
    assert got["15-high-risk"][3] == got["49-cancelled-first"][3] == "High" and got["43-risk-lowered"][3] is None and got["48-old-risk"][3] is None
    assert got["21-overdue-booked"][4] == d(29, 7)
    assert got["18-new-date"][2] is None                                     # not late yet
    assert got["40-nothing-typed"][5] == 2


def test_counts_at_the_top(books):
    assert counts(books[0]["on"]) == COUNTS
    assert books[0]["on"]["Action List"].cell(AL.HDR - 1, 2).value == f"Showing {len(ORDER)} of {len(ORDER)} patients."


def test_filters(books):
    """Clinic = South, problem = list check due."""
    assert [x[0] for x in shown(books[0]["south"])] == ["36-check-due"]
    assert counts(books[0]["south"]) == [0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0]


def test_tiles_by_hand(books):
    wb = books[0]["on"]
    got = [calc(wb, k) for k in ("reviews_overdue", "review_longest", "no_next_step", "no_update")]
    assert got == [7, 15, 3, 3]
    # received in April: 45 and 47 triaged in time, 46 late. 45 and 46 told in time, 47 late
    assert calc(wb, "triage_on_time") == pytest.approx(2 / 3) and calc(wb, "told_on_time") == pytest.approx(2 / 3)
    assert calc(wb, "reviews_overdue", M.PREV) is None                      # past months cannot be rebuilt
    south = books[0]["south"]
    assert [calc(south, k) for k in ("reviews_overdue", "review_longest", "no_next_step", "no_update", "triage_on_time")] == [1, 14, 0, 0, None]
    values = [c.value for row in wb["Dashboard"].iter_rows() for c in row if isinstance(c.value, str)]
    assert sum(v.startswith("Today  ·  Target") for v in values) == 4
    assert "Triaged in 3 working days" in values and "Told in 1 working day" in values and "6 months+ with no update" in values


def test_data_checks(books):
    got = panel(books[0]["on"])
    assert {k: got[k] for k in PANEL} == PANEL


def test_switch_off_empties_the_list_and_changes_nothing_else(books):
    on, off = books[0]["on"], books[0]["off"]
    assert shown(off) == [] and counts(off) == [None] * 11
    assert "SWITCHED OFF" in off["Action List"]["A2"].value
    new = {"reviews_overdue", "review_longest", "no_next_step", "no_update", "triage_n", "triage_on_time", "told_n", "told_on_time"}
    assert all(calc(off, k) in (None, 0) for k in new)
    for key, *_ in M.METRICS:
        if key not in new:
            assert calc(on, key) == calc(off, key), key
    assert [[c.value for c in r] for r in on["Book Next"].iter_rows()] == [[c.value for c in r] for r in off["Book Next"].iter_rows()]


def test_a_blank_limit_turns_that_check_off(books):
    left = {k: v[0] for k, v in rows(books[0]["blank"], "act_codes").items() if v[0]}
    want = {rid: "".join(x for x in c[4] if x in "BCDEH") for rid, c in CASES.items()}
    assert left == {k: v for k, v in want.items() if v}
    assert all(calc(books[0]["blank"], k) is None for k in ("no_update", "triage_on_time", "told_on_time"))


@pytest.mark.parametrize("name", ["on", "demo"])
def test_matches_a_separate_calculation(books, name):
    wb, demo = books[0][name], books[2]
    tables, today, first = (demo.tables(), DEMO_DAY, date(2024, 10, 1)) if name == "demo" else (books[1], TODAY, d(1, 1))
    people = patients(tables, today, HOLIDAYS, first)
    got = rows(wb, "act_codes", "triage_ok", "told_ok", "review_due")
    yes = {True: "Yes", False: "No", None: ""}
    assert got == {rid: (p.codes, yes[p.triage_ok], yes[p.told_ok], p.review_due if p.review_due and not p.closed else "") for rid, p in people.items()}
    order = action_order(people)
    assert [x[0] for x in shown(wb)] == order[:AL.ACTION_ROWS]
    assert counts(wb) == [sum(chr(65 + i) in p.codes for p in people.values()) for i in range(11)]
    more = len(order) - AL.ACTION_ROWS
    assert more <= 0 or f"{more} more" in wb["Action List"].cell(AL.HDR - 1, 2).value


def test_mistakes_in_a_record_never_hide_a_patient(books):
    wb = books[0]["trouble"]
    want = {rid: c[3] for rid, c in TROUBLE.items()}
    assert {k: v[0] for k, v in rows(wb, "act_codes").items()} == want
    lines = {x[0]: x for x in shown(wb)}
    assert set(lines) == {rid for rid, codes in want.items() if codes}
    assert wb["Action List"].cell(AL.HDR - 1, 2).value == f"Showing {len(lines)} of {len(lines)} patients. Records to correct (problem 11): 20."
    assert all(x[1] == "Correct the record" for rid, x in lines.items() if want[rid] == "K")
    assert lines["two-bookings"][5] == d(20, 7)                              # the next one, not the last one
    assert lines["booked-after-discharge"][5] == d(29, 7) and lines["high-risk-4pm"][4] == "High"
    assert counts(wb) == [0, 5, 1, 0, 0, 2, 0, 3, 0, 1, 20]                  # patients with no clinic are counted too, here and on the tiles
    assert [calc(wb, k) for k in ("reviews_overdue", "review_longest", "no_next_step")] == [5, 14, 1]
    assert panel(wb)["Referrals with no Referral ID (left out everywhere)"] == 1
    ok = rows(wb, "triage_ok")
    assert ok["closed-before-limit"] == ("",) and ok["closed-after-limit"] == ("No",)


def test_words_in_a_limit_use_the_standard_limit_and_warn(books):
    wb = books[0]["trouble"]
    assert wb["Action List"]["A2"].value.startswith("CHECK SETTINGS")
    got = panel(wb)
    assert got["Settings: a limit, start date or bank holiday that cannot be used"] == 6
    assert got["Action List: wrong or missing date, or an error, in a record"] == 20
    assert got["Review Due By typed on a visit still marked 'Booked' (not used)"] == 1
    assert not books[0]["on"]["Action List"]["A2"].value.startswith("CHECK SETTINGS")


def test_therapy_patients_seen_before_treatment_need_a_next_step(books):
    wb = books[0]["therapy"]
    assert {k: v[0] for k, v in rows(wb, "act_codes").items()} == {rid: c[3] for rid, c in THERAPY.items()}
    assert calc(wb, "no_next_step") == 2


def test_referral_date_only_ignores_accepted_back(books):
    """Those patients count as discharged there, so only a missing letter is shown."""
    wb = books[0]["ref_only"]
    assert {k: v[0] for k, v in rows(wb, "act_codes").items()} == {"letters-then-back": "H", "check-due": "J", "no-clinic": "B", "booked-after-discharge": "K"}


def test_one_clinic_says_how_many_have_no_clinic(books):
    wb = books[0]["ref_only"]
    assert [x[0] for x in shown(wb)] == ["letters-then-back", "check-due", "booked-after-discharge"]
    assert wb["Action List"].cell(AL.HDR - 1, 2).value == "Showing 3 of 3 patients. No clinic typed: 1 (pick All to see them). Records to correct (problem 11): 1."


def test_bank_holidays_are_read_by_position():
    """A line inserted or deleted in Settings must not cut the link: a fixed cell address would break."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.create_sheet("Settings")
    AL.build_action_list(wb)
    ws, ref_ = wb["Action List"], wb.defined_names["hol_ok"].attr_text.split("!")[1].replace("$", "")
    cells = [c.value for (c,) in ws[ref_]]
    assert len(cells) == AL.HOL_OK_ROWS and all(f"INDEX(bank_holidays,{i})" in f and "Settings" not in f for i, f in enumerate(cells, 1))


def test_limits_only_accept_numbers():
    from openpyxl import Workbook

    from clinic_manager.workbook import settings_sheet as SS
    wb = Workbook()
    SS.build_settings(wb, [], d(1, 1))
    ws = wb["Settings"]
    at = {str(v.sqref): (v.type, v.formula1, v.allow_blank) for v in ws.data_validations.dataValidation}
    for i, s in enumerate(load_schema()["settings"]):
        if s.get("blank_ok"):
            assert at[f"C{SS.SET_FIRST + i}"] == (("whole", "0", True) if s["type"] == "int" else ("date", "36526", True))
    assert at[f"C{SS.HOL_FIRST}:C{SS.HOL_FIRST + SS.HOL_ROWS - 1}"][0] == "date"


def test_no_formula_errors(books):
    for name in books[0]:
        if name == "trouble":                                                # it holds typed errors on purpose
            continue
        assert scan_errors(books[3] / f"{name}.xlsx") == {}, name
