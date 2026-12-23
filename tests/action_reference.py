"""The Action List rules in plain Python, written from the batch plan and the protocol, not from the workbook formulas.

Sources: Integrated Elective Access Protocol (NI), October 2026; NI Ombudsman follow-up report, March 2026 (six-month update).
"""
from calendar import monthrange
from datetime import date, timedelta

from clock_reference import journeys

LIMITS = {"reg": 1, "triage": 3, "redflag": 1, "told": 1, "soon": 6, "update": 6, "check": 4}


def working_day(start, n, holidays):
    day = start
    while n > 0:
        day += timedelta(days=1)
        n -= day.weekday() < 5 and day not in holidays
    return day


def months_later(day, n):
    y, m = divmod(day.year * 12 + day.month - 1 + n, 12)
    return date(y, m + 1, min(day.day, monthrange(y, m + 1)[1]))


class Patient:
    def __init__(self, ref, visits, discharges, journey, today, holidays, timers_from=None, limits=LIMITS, rules=True):
        get = lambda k: ref.get(k) or None
        possible = lambda k: get(k) if get(k) and ref["date"] <= get(k) <= today else None
        self.today, L, wd = today, limits, lambda s, n: working_day(s, n, holidays)
        start, red = ref["date"], ref.get("priority") == "Red flag"
        attended = [v for v in visits if v["outcome"] == "Attended"]
        booked = [v["date"] for v in visits if v["outcome"] == "Booked"]
        back = possible("accepted_back") if rules else None     # Referral date only ignores it
        #                      # a discharge before the patient was accepted back no longer counts
        self.closed = any(back is None or x["date"] > back for x in discharges)
        seen = max((v["date"] for v in attended), default=None)
        treated = journey.done is not None                      # Outpatient: seen. Therapy: treatment started
        waiting = not treated
        timed = timers_from is None or start >= timers_from
        triaged, told = possible("triaged"), possible("told")
        not_needed = get("check_result") == "No longer needed"
        close = (get("triage_result") or "Accept") != "Accept" or not_needed
        # the review date set last wins; it stops counting once the patient is seen again
        def set_on(v):                                          # a cancelled visit: the day it was cancelled, not the day it was for
            off = v["outcome"].startswith("Cancelled") and v.get("cancel_date")
            return min(v["date"], off) if off else v["date"]

        def latest(key):                                        # two set on the same day: both count
            typed = [v for v in visits if v.get(key) and v["outcome"] != "Booked" and seen and seen <= set_on(v) <= today]
            return [v[key] for v in typed if set_on(v) == max(map(set_on, typed))]
        self.review_due = min(latest("review_due"), default=None)
        self.high = bool(self.review_due and "High" in latest("review_risk"))
        future = [b for b in booked if b >= today]
        past = [b for b in booked if b < today]
        p = {}
        triage_by = wd(start, L["redflag"] if red else L["triage"])
        if not self.closed:
            if timed and not seen and waiting and not close:
                if not triaged and today > triage_by:
                    p["A" if red else "F"] = triage_by
                elif not triaged and not get("registered") and today > wd(start, L["reg"]):
                    p["F"] = wd(start, L["reg"])
                elif triaged and not told and today > wd(triaged, L["told"]):
                    p["F"] = wd(triaged, L["told"])
            if self.review_due and self.review_due < today:
                p["B"] = self.review_due
            if (seen or treated) and not self.review_due and not booked:       # Therapy: seen counts, even before treatment starts
                p["C"] = max(d for d in (seen, journey.done) if d)
            if past:
                p["D"] = min(past)
            if close:
                p["E"] = max([d for d in (triaged, possible("checked") if not_needed else None) if d], default=None)
            if self.review_due and today <= self.review_due <= today + timedelta(weeks=L["soon"]) and not future:
                p["G"] = self.review_due
            if waiting and not future:
                due = months_later(max(d for d in (start, told, possible("updated")) if d), L["update"])
                if due <= today:
                    p["I"] = due
            if waiting:
                due = max(d for d in (start, possible("checked")) if d) + timedelta(weeks=L["check"])
                if due <= today:
                    p["J"] = due
        letters = [x["date"] for x in discharges if (back is None or x["date"] > back) and x.get("list_check") == "Yes" and not (x.get("pt_letter") and x.get("gp_letter"))]
        if letters:
            p["H"] = max(letters)
        left = max((x["date"] for x in discharges), default=None)
        after = [v for v in visits if left and v["outcome"] in ("Attended", "Booked") and v["date"] > left]
        if self.closed and (min(x["date"] for x in discharges if back is None or x["date"] > back) > today or after):
            p["K"] = None                                       # closed in the future, or seen or booked after being closed
        if self.closed and rules and get("accepted_back") and (not back or all(x["date"] > back for x in discharges)):
            p["K"] = None                                       # the patient came back, but the date cannot be right
        far = lambda day, years: day and day > today + timedelta(days=366 * years)
        lost = any((v.get("review_due") or v.get("review_risk")) and v["outcome"] != "Booked" and set_on(v) > today for v in visits)     # which date is newer? Nobody can say
        if not self.closed and ((seen or treated) and lost or seen and seen > today or far(self.review_due, 5) or far(max(booked, default=None), 2)):
            p["K"] = None
        self.problems = dict(sorted(p.items()))
        self.codes = "".join(self.problems)
        self.next_booking = min(future, default=None)
        # was it on time? None = not due yet, or before the timers start
        self.triage_ok = self.told_ok = None
        if timed:
            gone = min((x["date"] for x in discharges if back is None or x["date"] > back), default=None)
            in_time = lambda lim: gone is not None and gone <= lim          # closed before the limit: not late
            limit = wd(start, L["triage"])
            self.triage_ok = triaged <= limit if triaged else (False if today > limit and not in_time(limit) else None)
            if triaged and (get("triage_result") or "Accept") == "Accept":
                limit = wd(triaged, L["told"])
                self.told_ok = told <= limit if told else (False if today > limit and not in_time(limit) else None)


def patients(tables, today, holidays, timers_from=None, limits=LIMITS, **rules):
    js, visits, gone = journeys(tables, **rules), {}, {}
    for a in tables["Appointments"]:
        visits.setdefault(a["ref"], []).append(a)
    for x in tables["Discharges"]:
        gone.setdefault(x["ref"], []).append(x)
    return {r["id"]: Patient(r, visits.get(r["id"], []), gone.get(r["id"], []), js[r["id"]], today, holidays, timers_from, limits, rules.get("rules", True))
            for r in tables["Referrals"]}


def action_order(people):
    """Most serious problem first, then oldest. Overdue reviews: high risk first. Ties keep the order of the rows."""
    rows = [(p.codes[0], p.codes[0] == "B" and not p.high, p.problems[p.codes[0]] or date.min, i, rid) for i, (rid, p) in enumerate(people.items()) if p.codes]
    return [rid for *_, rid in sorted(rows)]
