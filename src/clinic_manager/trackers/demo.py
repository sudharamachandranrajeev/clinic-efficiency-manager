"""Fictional demo data for the five trackers. No real people: patient refs are made up.

Each series drifts from 'worse' to 'better' over the window so the dashboards (and the
All-in-One impact view) have a visible story. A few slip back in the last LATE months, so the
single workbook's "Getting worse" and "Areas to improve" panels have something to show.
Deterministic: same seed -> same file.
"""
from __future__ import annotations

import random
from datetime import date, timedelta

DEMO_MONTHS = 22
LATE = 4          # final months in which some measures slip back


def month_starts(today: date | None = None, n: int = DEMO_MONTHS) -> list[date]:
    today = today or date.today()
    y, m = today.year, today.month
    m -= 1                                  # last full month
    if m == 0:
        y, m = y - 1, 12
    out = []
    for _ in range(n):
        out.append(date(y, m, 1))
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    return out[::-1]


def _weekday_in(rng: random.Random, first: date) -> date:
    nxt = date(first.year + (first.month == 12), first.month % 12 + 1, 1)
    d = first + timedelta(days=rng.randrange((nxt - first).days))
    while d.weekday() > 4:
        d += timedelta(days=1)
    return d if d < nxt else first


def _lerp(a: float, b: float, q: float) -> float:
    return a + (b - a) * q


def _pick(rng, values, weights):
    return rng.choices(values, weights=weights, k=1)[0]


def generate(today: date | None = None, seed: int = 7) -> dict[str, dict[str, list[dict]]]:
    from .specs import LOCATIONS, STAFF
    today = today or date.today()
    rng = random.Random(seed)
    months = month_starts(today)
    last = len(months) - 1
    clin = STAFF[:4]
    data: dict[str, dict[str, list[dict]]] = {}

    # ---- discharges
    rows, n = [], 0
    for i, ms in enumerate(months):
        q = i / last
        for _ in range(int(rng.gauss(_lerp(16, 24, q), 2))):
            n += 1
            d = _weekday_in(rng, ms)
            stay = int(rng.gauss(_lerp(330, 210, q), 45))
            old = d + timedelta(days=rng.randrange(20, 60))
            fu = rng.random() < 0.25
            rows.append({
                "id": f"DIS-{n:04d}", "patient": f"P-{rng.randrange(10000, 99999)}", "ref_date": d - timedelta(days=max(40, stay)),
                "date": d, "location": rng.choice(LOCATIONS[:4]), "clinician": rng.choice(clin),
                "reason": _pick(rng, ["Treatment complete", "Self-managing", "Did not attend / disengaged", "Declined treatment", "Moved away", "Other"],
                                [50, 20, _lerp(14, 6, q), 6, 4, 4]),
                "outcome": _pick(rng, ["Resolved", "Improved", "No change", "Not assessed"], [_lerp(22, 38, q), _lerp(34, 40, q), _lerp(30, 14, q), 8]),
                "gp_letter": "Yes" if rng.random() < _lerp(0.68, 0.97, q) else "No",
                "pt_informed": "Yes" if rng.random() < _lerp(0.8, 0.96, q) else "No",
                "followup": "Yes" if fu else "No", "followup_date": old if fu else None,
                "fu_done": ("Yes" if rng.random() < _lerp(0.55, 0.92, q) else "No") if fu else None})
    data["discharge"] = {"Log": rows}

    # ---- workqueue
    rows, n = [], 0
    for i, ms in enumerate(months):
        q = i / last
        for _ in range(int(rng.gauss(_lerp(26, 14, q), 3))):
            n += 1
            d = _weekday_in(rng, ms)
            issue = _pick(rng, ["Duplicate referral", "Duplicate waiting list entry", "Referral on wrong list", "Other"], [52, 36, 8, 4])
            action = _pick(rng, ["Merged", "Closed", "Removed from list", "Escalated"], [42, 33, 20, 5])
            lag = max(0, int(rng.gauss(_lerp(9, 2, q) + (4 if i > last - LATE else 0), 2)))
            ad = d + timedelta(days=lag)
            open_ = ad >= today or (i == last and rng.random() < 0.18)
            rows.append({
                "id": f"WQ-{n:04d}", "date": d, "patient": f"P-{rng.randrange(10000, 99999)}", "issue": issue,
                "orig_ref": f"REF-{rng.randrange(1000, 9999):06d}", "dup_ref": f"REF-{rng.randrange(1000, 9999):06d}",
                "source": _pick(rng, ["GP", "Hospital", "Self-referral", "District Nursing", "Care Home", "Other"], [38, 24, 12, 14, 8, 4]),
                "location": rng.choice(LOCATIONS[:4]), "action": None if open_ else action, "actioned_by": None if open_ else rng.choice(STAFF[4:]),
                "action_date": None if open_ else ad, "status": "Open" if open_ else "Done"})
    data["workqueue"] = {"Log": rows}

    # ---- patient requests
    rows, n = [], 0
    reqs = ["Remove from waiting list", "Delay / defer appointment", "Change appointment", "Cancel appointment", "No phone contact",
            "Contact via carer only", "Interpreter needed", "Home visit request", "Declined treatment", "Other"]
    for i, ms in enumerate(months):
        q = i / last
        for _ in range(int(rng.gauss(_lerp(22, 30, q), 3))):
            n += 1
            d = _weekday_in(rng, ms)
            lag = max(0, int(rng.gauss(_lerp(5, 1.4, q), 1.5)))
            ad = d + timedelta(days=lag)
            open_ = ad >= today or (i == last and rng.random() < 0.15)
            documented = rng.random() < _lerp(0.6, 0.97, q)
            rows.append({
                "id": f"PR-{n:04d}", "date": d, "time": f"{rng.randrange(9, 16)}:{rng.choice(['00', '15', '30', '45'])}", "patient": f"P-{rng.randrange(10000, 99999)}",
                "method": _pick(rng, ["Phone", "Letter", "Email", "In person", "Via carer / family", "Via GP"], [46, 16, 8, 8, 14, 8]),
                "request": _pick(rng, reqs, [10, 16, 22, 14, 6, 6, 4, 6, 8, 8]),
                "detail": "Fictional demo entry", "advice": "Advice recorded (demo)" if documented else None,
                "understood": "Yes" if documented else _pick(rng, ["Yes", "No", None], [4, 1, 3]),
                "action": None if open_ else "Request actioned (demo)", "action_date": None if open_ else ad,
                "recorded_by": rng.choice(STAFF), "witness": rng.choice(STAFF) if rng.random() < _lerp(0.3, 0.85, q) else None,
                "followup": "No", "status": "Open" if open_ else _pick(rng, ["Actioned", "Closed"], [60, 40])})
    data["requests"] = {"Log": rows}

    # ---- incomplete messages
    rows, n = [], 0
    for i, ms in enumerate(months):
        q = i / last
        for _ in range(int(rng.gauss(_lerp(30, 24, q), 3))):
            n += 1
            d = _weekday_in(rng, ms)
            r = rng.random()
            slip = 0.14 if i > last - LATE else 0
            res_p, no_trace = _lerp(0.58, 0.88, q) - slip, _lerp(0.2, 0.07, q) + slip
            lag = max(0, int(rng.gauss(_lerp(6, 2, q), 1.5)))
            rd = d + timedelta(days=lag)
            if rd >= today or (i == last and r > 0.8):
                status, rd = "Open", None
            elif r < res_p:
                status = "Resolved"
            elif r < res_p + no_trace:
                status = "Unable to trace"
            else:
                status = "Closed - no response"
            rows.append({
                "id": f"MSG-{n:04d}", "date": d, "patient": f"P-{rng.randrange(10000, 99999)}" if rng.random() < 0.6 else None,
                "via": _pick(rng, ["Voicemail", "Answerphone", "Email", "Letter", "Text", "Reception / walk-in"], [34, 24, 12, 8, 14, 8]),
                "issue": _pick(rng, ["Cut off / no content", "No name given", "No contact number", "Unclear request", "Wrong service"], [24, 24, 22, 22, 8]),
                "detail": "Fictional demo entry", "attempts": max(1, int(rng.gauss(_lerp(2.6, 1.8, q), 0.7))),
                "last_attempt": d + timedelta(days=1), "status": status, "resolved_date": rd, "handler": rng.choice(STAFF[4:] + clin[:2])})
    data["messages"] = {"Log": rows}

    # ---- cancellations + reserve
    rows, n = [], 0
    res = []
    for k in range(1, 46):
        res.append({"id": f"RES-{k:03d}", "date_added": today - timedelta(days=rng.randrange(5, 300)),
                    "referral": f"REF-{rng.randrange(1000, 9999):06d}",
                    "location": _pick(rng, LOCATIONS[:4] + ["Any"], [18, 18, 14, 10, 40]), "type": _pick(rng, ["New", "Review", "Any"], [30, 30, 40]),
                    "avail": _pick(rng, ["Mornings", "Afternoons", "Any time"], [25, 25, 50]),
                    "short_notice": "Yes" if rng.random() < 0.85 else "No",
                    "status": _pick(rng, ["Active", "Offered", "Booked", "Declined"], [60, 8, 22, 10]),
                    "offers": rng.randrange(0, 4)})
    for i, ms in enumerate(months):
        q = i / last
        for _ in range(int(rng.gauss(38, 4))):
            n += 1
            d = _weekday_in(rng, ms)
            notice = max(0, int(rng.gauss(_lerp(3, 5, q), 2.5)))
            cd = d - timedelta(days=notice)
            filled = rng.random() < _lerp(0.22, 0.66, q) and d < today
            status = "Filled" if filled else ("Open" if d >= today else _pick(rng, ["Not filled - expired", "Not offered"], [70, 30]))
            rows.append({
                "id": f"CX-{n:04d}", "cancel_date": cd, "date": d, "time": f"{rng.randrange(9, 16)}:{rng.choice(['00', '30'])}",
                "location": rng.choice(LOCATIONS[:4]), "clinician": rng.choice(clin), "type": _pick(rng, ["New", "Review"], [40, 60]),
                "mins": _pick(rng, [30, 45, 60, 90], [30, 25, 25, 20]),
                "reason": _pick(rng, ["Patient cancelled", "Patient unwell", "Clinician sick", "Clinician leave", "Clinic closed", "Transport", "Other"], [38, 16, 12, 12, 6, 10, 6]),
                "status": status, "filled_by": f"RES-{rng.randrange(1, 46):03d}" if filled else None,
                "filled_date": max(cd, d - timedelta(days=rng.randrange(0, 3))) if filled else None})
    data["cancellations"] = {"Cancellations": rows, "Reserve List": res}
    return data


def service_feed(today: date | None = None, seed: int = 11) -> list[list]:
    """Manual 'core service' monthly figures for the All-in-One demo (fictional, improving)."""
    rng = random.Random(seed)
    months = month_starts(today)
    last = len(months) - 1
    out = []
    for i, ms in enumerate(months):
        q = i / last
        dna_slip = 0.025 * max(0, i - (last - LATE))       # DNA rate creeps back up at the end
        out.append([ms, int(rng.gauss(95, 8)), int(_lerp(640, 410, q) + rng.gauss(0, 12)), round(_lerp(21.5, 12.8, q) + rng.gauss(0, 0.5), 1),
                    round(_lerp(0.46, 0.78, q) + rng.gauss(0, 0.015), 3), round(_lerp(0.13, 0.07, q) + dna_slip + rng.gauss(0, 0.004), 3),
                    round(_lerp(0.72, 0.89, q) + rng.gauss(0, 0.01), 3), int(rng.gauss(300, 12))])
    return out
