"""The waiting-clock rules in plain Python, written from the protocol and not from the workbook formulas.

Source: Integrated Elective Access Protocol (NI), October 2026. Events are replayed in date order.
"""
import math
from datetime import date, timedelta

KEPT = "Clock kept by agreement"
WEEKS = {"Red flag": 2, "Urgent": 4, "Routine": 13}
UNKNOWN_WEEKS = 13


def _set(v):
    return isinstance(v, date)


def is_missed(a, rules=True):
    """DNA, or (Northern Ireland rules) the patient told the service on the day."""
    return a["outcome"] == "DNA" or (rules and a["outcome"] == "Cancelled by Patient" and _set(a.get("cancel_date")) and a["cancel_date"] >= a["date"])


class Journey:
    """One referral. Ask on_list(day), clock(day), stop."""

    def __init__(self, ref, appts, discharges, therapy=False, rules=True):
        if not rules:                                        # Referral date only: no moves, no hand-set clock, no therapy rule
            ref, appts, therapy = {**ref, "clock_reason": "", "accepted_back": ""}, [{**a, "type": ""} for a in appts], False
        self.start = ref["date"]
        self.location = ref.get("location")
        self.weeks = WEEKS.get(ref.get("priority"), UNKNOWN_WEEKS)
        reason, by_hand = ref.get("clock_reason") or "", ref.get("clock_manual")
        by_hand = by_hand if reason and _set(by_hand) and self.start <= by_hand <= date.today() else None
        back = ref.get("accepted_back")
        back = back if _set(back) and self.start <= back <= date.today() else None
        self.kept = by_hand if reason == KEPT else None
        attended = [a["date"] for a in appts if a["outcome"] == "Attended"]
        self.first_attended = min(attended, default=None)
        self.done = (ref.get("treat_start") or None) if therapy else self.first_attended
        leaving = sorted(discharges)
        self.away = None
        if back:                                             # 2.7.1(d): off the list until contact, then back on it
            before = [d for d in leaving if self.start <= d < back]
            leaving = [d for d in leaving if d > back]
            if before and not (self.done and self.done < back):
                self.away = (before[-1], back)
        self.stop = self.done or (leaving[0] if leaving else None)
        self.moves = []
        for a in appts:
            if a["type"] != "New":
                continue
            if is_missed(a):                                  # 2.7.1(c)
                self.moves.append(a["date"])
            elif a["outcome"] == "Cancelled by Patient" and _set(a.get("cancel_date")):   # 2.7.3(b)
                self.moves.append(a["cancel_date"])
        self.moves = [m for m in self.moves if self.stop is None or m < self.stop]    # nothing moves a wait that has ended
        if by_hand and reason != KEPT:                        # 2.5.2, 1.5.1
            self.moves.append(by_hand)
        if back:
            self.moves.append(back)

    def on_list(self, day):
        if not (self.start <= day and (self.stop is None or self.stop > day)):
            return False
        return not (self.away and self.away[0] <= day < self.away[1])

    def clock(self, day=None):
        day = min(day or date.today(), self.stop or date.max)
        if self.kept:
            return self.kept if self.kept <= day else self.start
        now = self.start
        for m in sorted(self.moves):
            if self.start <= m <= day:
                now = m
        return now

    def target(self, day=None):
        return self.clock(day) + timedelta(weeks=self.weeks)


def journeys(tables, therapy=False, rules=True):
    appts, gone = {}, {}
    for a in tables["Appointments"]:
        appts.setdefault(a["ref"], []).append(a)
    for d in tables["Discharges"]:
        gone.setdefault(d["ref"], []).append(d["date"])
    return {r["id"]: Journey(r, appts.get(r["id"], []), gone.get(r["id"], []), therapy, rules) for r in tables["Referrals"]}


def percentile(days, share):
    """The wait (weeks) that this share of patients fall within, on a straight line between neighbours (Excel's PERCENTILE.INC)."""
    if not days:
        return None
    s, at = sorted(days), share * (len(days) - 1)
    low = math.floor(at)
    return (s[low] + (at - low) * (s[min(low + 1, len(s) - 1)] - s[low])) / 7


def waiting_figures(tables, month_start, month_end, loc=None, therapy=False, rules=True):
    """Dashboard figures for one month, by clock and by original referral."""
    js = [j for j in journeys(tables, therapy, rules).values() if loc is None or j.location == loc]
    day = min(month_end, date.today())
    wl = [j for j in js if j.on_list(day)]
    n = len(wl)
    on_clock = [(day - j.clock(day)).days for j in wl]
    from_ref = [(day - j.start).days for j in wl]
    seen = [j for j in js if j.done and month_start <= j.done <= month_end]
    visits = [a for a in tables["Appointments"] if month_start <= a["date"] <= month_end and (loc is None or a["location"] == loc)]

    def missed_rate(kind):
        v = [a for a in visits if a["type"] == kind]
        m, att = sum(is_missed(a, rules) for a in v), sum(a["outcome"] == "Attended" for a in v)
        return m / (m + att) if m + att else None

    def p95(days):
        return percentile(days, 0.95) if len(days) >= 20 or not days else "Too few"

    def mean_wks(days):
        return sum(days) / len(days) / 7 if days else None
    seen_clock = [(j.done - j.clock()).days for j in seen]
    return {
        "median_clock": percentile(on_clock, 0.5), "p95_clock": p95(on_clock),
        "median_ref": percentile(from_ref, 0.5), "p95_ref": p95(from_ref),
        "median_seen": percentile(seen_clock, 0.5), "p95_seen": p95(seen_clock),
        "wl_total": n,
        "avg_wait_clock": mean_wks(on_clock), "avg_wait_wks": mean_wks(from_ref),
        "longest_clock": max(on_clock) / 7 if wl else None, "longest_wks": max(from_ref) / 7 if wl else None,
        "wl_52_clock": sum(d > 364 for d in on_clock), "wl_52": sum(d > 364 for d in from_ref),
        "pct_9wk": sum(d <= 63 for d in on_clock) / n if n else None,
        "pct_within_clock": sum(j.target(day) >= day for j in wl) / n if n else None,
        "pct_within": sum(j.start + timedelta(weeks=j.weeks) >= day for j in wl) / n if n else None,
        "clock_moved": sum(j.clock(day) != j.start for j in wl),
        "first_seen": len(seen),
        "wait_seen_wks": mean_wks([(j.done - j.start).days for j in seen]),
        "wait_seen_clock": mean_wks([(j.done - j.clock()).days for j in seen]),
        "pct_seen_in_target": sum(j.done <= j.target() for j in seen) / len(seen) if seen else None,
        "dna_new_rate": missed_rate("New"), "dna_review_rate": missed_rate("Review"),
    }
