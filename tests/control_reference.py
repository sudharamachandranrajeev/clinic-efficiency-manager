"""The control chart rules in plain Python, written from the published method and not from the workbook formulas.

Sources: NHS England, "Making Data Count"; Mohammed, Worthington and Woodall 2008, "Plotting basic control charts"
(limits = average +/- 2.66 x average moving range). A figure of None means the month has no figure.
"""

import math

NEED, LIMIT, TINY = 15, 2.66, 1e-9


def summary(figures, zero_centre=False):
    """(figures that exist, middle line, distance of the limits from it)."""
    v = [x for x in figures if x is not None]
    if not v:
        return v, 0 if zero_centre else None, 0
    moves = [abs(b - a) for a, b in zip(v, v[1:])]
    return v, 0 if zero_centre else sum(v) / len(v), LIMIT * sum(moves) / len(moves) if moves else 0


def _close(a, b):
    return abs(a - b) < TINY


def patterns(figures, shift=7, zero_centre=False):
    """Every finished sign as (first, last, direction), counted over the months that have a figure."""
    v, mid, width = summary(figures, zero_centre)
    if len(v) < NEED:
        return []
    out = []
    for d in (1, -1):
        w = [d * (x - mid) for x in v]                              # flip the chart, so "up" is the only case to think about
        for i in range(len(w)):
            if w[i] > width + TINY:                                 # a month outside the limits
                out.append((i, i, d))
            back = w[max(0, i - shift + 1):i + 1]                   # a run on one side of the average
            if len(back) == shift and all(x >= TINY for x in back):
                out.append((i - shift + 1, i, d))
            six = w[i - 5:i + 1] if i >= 5 else []                  # six months in a row rising
            if six and all(b > a and not _close(a, b) for a, b in zip(six, six[1:])):
                out.append((i - 5, i, d))
            for j in (i - 1, i - 2):                                # two of three months in the outer third
                if j >= 0 and min(w[i], w[j]) > width * 2 / 3 + TINY:
                    out.append((j, i, d))
    return out


def t80(df):
    """The t value that holds 8 in 10, by adding up the area under Student's curve (Simpson's rule) and halving the gap."""
    scale = math.exp(math.lgamma((df + 1) / 2) - math.lgamma(df / 2)) / math.sqrt(df * math.pi)

    def area(t, steps=400):
        f = [scale * (1 + (t * i / steps) ** 2 / df) ** (-(df + 1) / 2) for i in range(steps + 1)]
        return t / steps / 3 * (f[0] + f[-1] + 4 * sum(f[1:-1:2]) + 2 * sum(f[2:-1:2]))
    low, high = 0.0, 4.0
    for _ in range(60):
        mid = (low + high) / 2
        low, high = (mid, high) if area(mid) < 0.4 else (low, mid)
    return low


def forecast(v, ahead, kind, t, months=6):
    """(middle, half the range) so that about 8 in 10 real figures fall inside. t: the 80% t value.

    plain: the average of recent months. list: v holds monthly changes; the answer is the change from the last size.
    carry: the last figure, with a range that grows like a random walk.
    """
    n, k = len(v), min(len(v), max(3, min(12, months)))
    if kind == "carry":
        step = sum(abs(b - a) for a, b in zip(v, v[1:])) / (n - 1) / 0.798
        return v[-1], t * step * ahead ** 0.5
    mean, recent = sum(v) / n, sum(v[-k:]) / k
    sd = (sum((x - mean) ** 2 for x in v) / (n - 1)) ** 0.5
    if kind == "list":
        return ahead * recent, t * sd * (ahead + ahead ** 2 / k) ** 0.5
    return recent, t * sd * (1 + 1 / k) ** 0.5


def signs(figures, shift=7, zero_centre=False):
    """What the workbook shows: sign in the latest month and number of the last three calendar months with a sign, each way."""
    found = patterns(figures, shift, zero_centre)
    place = [i for i, x in enumerate(figures) if x is not None]
    ends = {d: {place[last] for _, last, dd in found if dd == d} for d in (1, -1)}
    recent = range(len(figures) - 3, len(figures))
    return {"up": int(bool(place) and place[-1] in ends[1]), "down": int(bool(place) and place[-1] in ends[-1]),
            "up_3": sum(i in ends[1] for i in recent), "down_3": sum(i in ends[-1] for i in recent)}
