"""Synthetic (fictional) data generator for the demo workbook and tests.

Simulates a small outpatient clinic team week by week: referrals arrive,
new-patient slots are filled from the waiting list (urgent first, then longest
wait), patients attend / DNA / cancel, receive reviews and are discharged.
A few patients then get examples of the Northern Ireland clock rules (red flag,
refused offer, accepted back, clock kept).
A service-improvement "story" starts in January 2026 (extra bank-nurse clinics
and SMS reminders) so the dashboard shows a realistic turnaround.

No real patient data is used or produced.
"""
from __future__ import annotations

import random
from dataclasses import dataclass, field
from datetime import date, timedelta

from .schema import load_schema

IMPROVEMENT_START = date(2026, 1, 5)
NEW_RATE, NEW_RATE_IMPROVED = 0.215, 0.26
BACKLOG = 170
SLOT_LOCATION_WEIGHTS = [29, 26, 21, 15, 9]  # vs referral mix 26/24/20/14/16  # referrals already waiting when the data starts
BANK_NURSE = {"name": "Locum Clinician (Validation)", "role": "Locum Clinic Specialist", "band": "6", "wte": 0.6}


@dataclass
class Patient:
    ref_id: str
    ref_date: date
    priority: str
    location: str
    category: str
    dna_count: int = 0
    seen: bool = False
    reviews_left: int = 0
    next_review: date | None = None
    done: bool = False
    booked: bool = False


@dataclass
class Dataset:
    referrals: list[dict] = field(default_factory=list)
    appointments: list[dict] = field(default_factory=list)
    discharges: list[dict] = field(default_factory=list)
    staffing: list[dict] = field(default_factory=list)
    staff: list[dict] = field(default_factory=list)
    report_month: date | None = None

    def tables(self) -> dict[str, list[dict]]:
        return {"Referrals": self.referrals, "Appointments": self.appointments,
                "Discharges": self.discharges, "Staffing": self.staffing}


def _monday(d: date) -> date:
    return d - timedelta(days=d.weekday())


def generate(start: date = date(2024, 10, 7), today: date = date(2026, 9, 24), seed: int = 42) -> Dataset:
    rng = random.Random(seed)
    schema = load_schema()
    lists = {k: v["values"] for k, v in schema["lists"].items()}
    locations = lists["locations"]
    staff = [dict(s) for s in schema["staff"]] + [BANK_NURSE]
    ds = Dataset(staff=staff)

    patients: list[Patient] = []
    waiting: list[Patient] = []
    ref_n = appt_n = pt_n = 0
    horizon = today + timedelta(days=28)  # future bookings exist up to 4 weeks ahead

    def discharge(p: Patient, when: date, reason: str, outcome: str, by: str = ""):
        p.done = True
        if when <= today:
            ds.discharges.append({"ref": p.ref_id, "date": when, "reason": reason, "outcome": outcome, "by": by, "notes": ""})
        else:  # discharge would be in the future: patient remains open
            p.done = True

    def book(p: Patient, when: date, clin: dict, appt_type: str) -> str:
        nonlocal appt_n
        appt_n += 1
        home = p.location == "Home Visit"
        mode = "Home Visit" if home else ("Telephone" if appt_type == "Review" and rng.random() < 0.25 else "Clinic")
        if appt_type == "New":
            mins = 90
        else:
            mins = 20 if mode == "Telephone" else 60 if home else 45
        improved = when >= IMPROVEMENT_START
        # outcome probabilities
        if when > today:
            outcome = "Booked"
        else:
            dna_p = 0.055 if improved else 0.105
            pc_p = 0.06 if improved else 0.085
            sc_p = 0.02 if improved else 0.045
            if clin.get("_sick_week"):
                sc_p += 0.25
            r = rng.random()
            outcome = ("DNA" if r < dna_p else "Cancelled by Patient" if r < dna_p + pc_p
                       else "Cancelled by Service" if r < dna_p + pc_p + sc_p else "Attended")
        reason = cancel_date = refilled = ""
        if outcome == "DNA":
            reason = rng.choice(["Forgot / no reason given"] * 4 + ["Patient unwell", "Transport", "Hospital admission"])
        elif outcome == "Cancelled by Patient":
            reason = rng.choice(["Patient unwell"] * 3 + ["Clashing appointment", "Transport", "Hospital admission", "Weather", "Other"])
            cancel_date = when - timedelta(days=rng.choice([0, 1, 1, 2, 3, 5, 7, 10, 14]))
            refilled = "Yes" if rng.random() < (0.55 if improved else 0.3) and (when - cancel_date).days >= 2 else "No"
        elif outcome == "Cancelled by Service":
            reason = "Staff sickness" if clin.get("_sick_week") else rng.choice(["Staff sickness", "Staff leave / training", "Clinic room unavailable", "Weather"])
            cancel_date = when - timedelta(days=rng.choice([0, 1, 2, 5, 7]))
            refilled = "No"
        ds.appointments.append({
            "id": f"APT-{appt_n:06d}", "ref": p.ref_id, "date": when, "location": p.location,
            "clinician": clin["name"], "type": appt_type, "mode": mode, "mins": mins,
            "outcome": outcome, "reason": reason, "cancel_date": cancel_date, "refilled": refilled, "notes": "",
        })
        return outcome

    def add_referral(d: date):
        nonlocal ref_n, pt_n
        ref_n += 1
        pt_n += 1
        cat = rng.choices(lists["categories"], weights=[34, 18, 12, 10, 18, 8])[0]
        age = "0-17" if cat == "Paediatric Clinic" else rng.choices(["18-64", "65-79", "80+"], weights=[35, 35, 30])[0]
        loc = rng.choices(locations, weights=[26, 24, 20, 14, 16])[0]
        pri = "Urgent" if rng.random() < 0.12 else "Routine"
        src = "Paediatric / School Nurse" if cat == "Paediatric Clinic" and rng.random() < 0.6 else rng.choices(
            lists["sources"], weights=[45, 18, 12, 8, 2, 6, 5, 4])[0]
        p = Patient(f"REF-{ref_n:06d}", d, pri if d >= start else "Routine", loc, cat)
        patients.append(p)
        waiting.append(p)
        ds.referrals.append({"id": p.ref_id, "patient": f"P-{10000 + pt_n}", "date": d, "source": src,
                             "category": cat, "priority": p.priority, "location": loc, "age_band": age, "notes": "",
                             "clock_manual": "", "clock_reason": "", "accepted_back": "", "treat_start": ""})

    for d in sorted(start - timedelta(days=int(rng.triangular(1, 330, 40))) for _ in range(BACKLOG)):
        while d.weekday() > 4:
            d -= timedelta(days=1)
        add_referral(d)

    week = _monday(start)
    while week <= _monday(horizon):
        improved = week >= IMPROVEMENT_START
        # ---- referrals arriving this week (only up to today) ----
        season = 1.12 if week.month in (1, 2, 3, 10) else 0.9 if week.month in (7, 8, 12) else 1.0
        for day in range(5):
            d = week + timedelta(days=day)
            if d > today:
                break
            for _ in range(_poisson(rng, 2.75 * season)):
                add_referral(d)

        # ---- staffing rows for the week ----
        roster = [s for s in staff if s is not BANK_NURSE or improved]
        clinicians = []
        for s in roster:
            contracted = round(37.5 * s["wte"], 1)
            al = sick = training = other = 0.0
            if rng.random() < 0.11:
                al = contracted if rng.random() < 0.6 else round(contracted * 0.4, 1)
            if not al and rng.random() < (0.05 if improved else 0.075):
                sick = contracted if rng.random() < 0.5 else round(contracted * 0.4, 1)
            if not (al or sick) and rng.random() < 0.15:
                training = 7.5
            if rng.random() < 0.04:
                other = 3.75
            avail = max(0.0, contracted - al - sick - training - other)
            non_clin = round(avail * rng.uniform(0.40, 0.48), 1)
            cancelled = 1 if sick and rng.random() < 0.6 else 0
            if week <= today:
                ds.staffing.append({"week": week, "staff": s["name"], "contracted": contracted, "annual_leave": al,
                                    "sickness": sick, "training": training, "other_absence": other,
                                    "non_clinical": non_clin, "clinics_cancelled": cancelled, "notes": ""})
            clin = dict(s, _sick_week=bool(sick) and rng.random() < 0.35, _hours=avail - non_clin)
            if clin["_hours"] > 0:
                clinicians.append(clin)

        # ---- capacity: new & review slots ----
        new_rate = NEW_RATE_IMPROVED if improved else NEW_RATE  # new assessments per clinical hour
        slots = []
        for c in clinicians:
            hrs = c["_hours"]
            if c["role"] == "Healthcare Assistant":
                # HCA runs product reviews only (review slots)
                slots += [(c, "Review")] * int(hrs * 0.85 / 0.75)
                continue
            n_new = int(round(hrs * new_rate))
            slots += [(c, "New")] * n_new
            slots += [(c, "Review")] * int(max(0.0, hrs - n_new * 1.5) * 0.85 / 0.75)
        rng.shuffle(slots)

        # new appointments: urgent first, then longest waiting; booked from patients referred >=5 days ago
        # each new slot is run at one location; home-visit capacity is deliberately tight
        queues = {loc: sorted((p for p in waiting if p.location == loc and not p.done and not p.seen and (week - p.ref_date).days >= 5),
                              key=lambda p: (p.priority != "Urgent", p.ref_date)) for loc in locations}
        new_slots = [s for s in slots if s[1] == "New"]
        pairs = []
        for clin, _ in new_slots:
            loc = rng.choices(locations, weights=SLOT_LOCATION_WEIGHTS)[0]
            if not queues[loc]:  # nobody waiting there: give the slot to the longest-waiting queue
                loc = max(locations, key=lambda l: (week - queues[l][0].ref_date).days if queues[l] else -1)
                if not queues[loc]:
                    continue
            pairs.append((clin, queues[loc].pop(0)))
        for clin, p in pairs:
            when = week + timedelta(days=rng.randrange(5))
            out = book(p, when, clin, "New")
            if out == "Attended":
                p.seen = True
                p.reviews_left = rng.choices([0, 1, 2, 3, 4, 5], weights=[8, 16, 24, 24, 16, 12])[0]
                if p.reviews_left:
                    p.next_review = when + timedelta(weeks=rng.randint(4, 9))
                else:
                    discharge(p, when + timedelta(days=rng.randint(1, 10)), rng.choice(["Treatment complete", "Self-managing independently"]),
                              rng.choice(["Resolved", "Improved"]), clin["name"])
            elif out == "DNA":
                p.dna_count += 1
                if p.dna_count >= 2:
                    discharge(p, when + timedelta(days=14), "DNA policy", "Not assessed", clin["name"])
            # Booked (future) / cancelled: patient stays on the list (a future booking removes them from queue)
            if out == "Booked":
                p.done = True  # stays open & booked: avoid double booking in the future

        # review appointments: patients due by the end of this week
        due = sorted((p for p in patients if p.seen and not p.done and p.reviews_left and p.next_review and p.next_review <= week + timedelta(days=4)),
                     key=lambda p: p.next_review)
        review_slots = [s for s in slots if s[1] == "Review"]
        for (clin, _), p in zip(review_slots, due):
            when = max(week + timedelta(days=rng.randrange(5)), p.next_review) if p.next_review >= week else week + timedelta(days=rng.randrange(5))
            if when.weekday() > 4:
                when = week + timedelta(days=4)
            out = book(p, when, clin, "Review")
            if out == "Attended":
                p.reviews_left -= 1
                if p.reviews_left == 0:
                    discharge(p, when + timedelta(days=rng.randint(1, 14)),
                              rng.choices(["Treatment complete", "Self-managing independently", "Referred to another service", "Patient choice"],
                                          weights=[55, 30, 10, 5])[0],
                              rng.choices(["Resolved", "Improved", "No change"], weights=[35, 50, 15])[0], clin["name"])
                else:
                    p.next_review = when + timedelta(weeks=rng.randint(4, 10))
            elif out == "DNA":
                p.dna_count += 1
                if p.dna_count >= 2:
                    discharge(p, when + timedelta(days=14), "DNA policy", "Not assessed", clin["name"])
                else:
                    p.next_review = when + timedelta(weeks=2)
            elif out == "Booked":
                p.done = True
            else:
                p.next_review = when + timedelta(weeks=1)

        # ---- removals from the waiting list without being seen ----
        if week <= today:
            for p in waiting:
                if not p.seen and not p.done and rng.random() < 0.004 * max(1, (week - p.ref_date).days / 90):
                    discharge(p, week + timedelta(days=rng.randrange(5)),
                              rng.choices(["No longer requires service", "Patient choice", "Referred to another service", "Deceased"],
                                          weights=[50, 25, 15, 10])[0], "Not assessed")
        waiting = [p for p in waiting if not p.done and not p.seen]
        week += timedelta(days=7)

    # discharges dated after today or before their own referral are dropped
    ds.discharges = [d for d in ds.discharges if d["date"] <= today]
    ds.discharges.sort(key=lambda d: d["date"])
    ds.appointments.sort(key=lambda a: (a["date"], a["id"]))
    _add_clock_examples(ds, start, today, random.Random(seed + 1))
    _add_action_examples(ds, today, random.Random(seed + 2))
    ds.report_month = date(today.year, today.month, 1) - timedelta(days=1)
    ds.report_month = ds.report_month.replace(day=1)
    return ds


def _add_clock_examples(ds: Dataset, start: date, today: date, rng: random.Random) -> None:
    """Mark a few patients to show the clock dates entered by hand. Uses its own random stream, so the rest of the data is unchanged."""
    seen, left, missed, cancelled = {}, {}, {}, set()
    for a in ds.appointments:
        if a["outcome"] == "Attended":
            seen.setdefault(a["ref"], a["date"])
        elif a["type"] == "New" and a["outcome"] == "DNA":
            missed[a["ref"]] = a["date"]
        elif a["type"] == "New" and a["outcome"] == "Cancelled by Patient":
            cancelled.add(a["ref"])
    for d in ds.discharges:
        left.setdefault(d["ref"], d["date"])

    def set_clock(r, when, reason):
        r["clock_manual"], r["clock_reason"] = when, reason

    for r in ds.referrals:
        rid = r["id"]
        end = min(seen.get(rid, today), left.get(rid, today))
        if r["priority"] == "Urgent" and rng.random() < 0.3:
            r["priority"] = "Red flag"
        elif r["date"] < start or r["priority"] != "Routine":
            continue
        elif rid in missed and rid in left and rid not in seen:
            back = missed[rid] + timedelta(days=21)
            if left[rid] < back <= today and rng.random() < 0.5:
                r["accepted_back"] = back
        elif rid in cancelled and rng.random() < 0.1:
            set_clock(r, r["date"], "Clock kept by agreement")
        elif (end - r["date"]).days > 42 and rng.random() < 0.05:
            set_clock(r, r["date"] + timedelta(days=rng.randint(21, (end - r["date"]).days - 14)), "Refused reasonable offer")
        elif (end - r["date"]).days > 42 and rng.random() < 0.01:
            set_clock(r, end - timedelta(days=10), "Upgraded to red flag")
            r["priority"] = "Red flag"


def _add_action_examples(ds: Dataset, today: date, rng: random.Random) -> None:
    """Fill in triage, letters, list checks and review dates, with a few left out so the Action List has work to show.

    Uses its own random stream, so the rest of the data is unchanged.
    """
    holidays = {date.fromisoformat(h["date"]) for h in load_schema()["holidays"]}

    def later(d: date, n: int):
        """n working days later, or blank if that is still in the future."""
        while n > 0:
            d += timedelta(days=1)
            n -= d.weekday() < 5 and d not in holidays
        return d if d <= today else ""

    visits, left = {}, {}
    for a in ds.appointments:
        a["review_due"] = a["review_risk"] = ""
        visits.setdefault(a["ref"], []).append(a)
    for x in ds.discharges:
        checked = x["reason"] == "No longer requires service"
        left.setdefault(x["ref"], x)
        x["list_check"] = "Yes" if checked else "No"
        x["pt_letter"] = later(x["date"], 1) if checked else ""
        x["gp_letter"] = later(x["date"], 1) if checked and ((today - x["date"]).days > 60 or rng.random() < 0.7) else ""

    for r in ds.referrals:
        seen = [a for a in visits.get(r["id"], []) if a["outcome"] == "Attended"]
        gone = left.get(r["id"])
        waiting = not seen and not gone
        r["registered"] = later(r["date"], rng.choices([0, 1, 3], weights=[60, 36, 4])[0])
        r["triaged"] = later(r["date"], 1 if r["priority"] == "Red flag" else rng.choices([1, 2, 3, 5], weights=[30, 35, 25, 10])[0])
        if waiting and rng.random() < 0.02:
            r["triaged"] = ""
        r["triage_result"] = r["told"] = ""
        if r["triaged"]:
            redirect = gone and not seen and gone["reason"] == "Referred to another service" or waiting and rng.random() < 0.01
            r["triage_result"] = "Redirect" if redirect else "Accept"
            if not redirect and not (waiting and rng.random() < 0.02):
                r["told"] = later(r["triaged"], rng.choices([0, 1, 3], weights=[35, 53, 12])[0])
        r["updated"] = r["checked"] = r["check_result"] = ""
        if waiting:
            days = (today - r["date"]).days
            if days > 150 and rng.random() < 0.8:
                r["updated"] = today - timedelta(days=rng.randint(5, 140))
            if days > 7 and rng.random() < 0.85:
                r["checked"] = today - timedelta(days=rng.randint(0, min(days, 27)))
                r["check_result"] = rng.choices(["Still needed", "Could not reach", "No longer needed"], weights=[94, 5, 1])[0]
        # the clinician's review date: on every attended visit that is followed by another, and on most latest visits
        for a, nxt in zip(seen, seen[1:] + [None]):
            if nxt:
                a["review_due"] = max(a["date"] + timedelta(days=14), nxt["date"] + timedelta(days=rng.randint(-7, 14)))
            elif not gone and rng.random() < 0.85:
                a["review_due"] = a["date"] + timedelta(weeks=rng.randint(5, 12))
            if a["review_due"]:
                a["review_risk"] = "High" if rng.random() < 0.12 else "Normal"


def _poisson(rng: random.Random, lam: float) -> int:
    # Knuth's algorithm - fine for small lambda
    import math
    L, k, p = math.exp(-lam), 0, 1.0
    while True:
        k += 1
        p *= rng.random()
        if p <= L:
            return k - 1
