"""Control chart rules: hand-worked examples (one per rule) and 60 made-up series against a separate Python version."""
import random
import shutil
from pathlib import Path

import pytest
from control_reference import forecast, patterns, signs, summary, t80
from openpyxl import Workbook, load_workbook

from clinic_manager.verify import recalculate
from clinic_manager.workbook import control as CC

LO = (Path(__file__).resolve().parents[1] / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")
needs_lo = pytest.mark.skipif(not LO, reason="LibreOffice not installed")


def zigzag(a, b, n):
    return [a if i % 2 == 0 else b for i in range(n)]


NONE = dict(up=0, down=0, up_3=0, down_3=0)
RUN = zigzag(10, 12, 17) + [12, 14, 12, 14, 12, 14, 12]
RISE = zigzag(8, 14, 18) + [8, 9, 10, 12, 13, 14]
# name: (figures, months in a row needed, judged against 0?, what the rules must say). The sums are in the comments.
EXAMPLES = {
    # average 11, every move is 2, so the limits are 11 +/- 5.32 = 5.68 to 16.32
    "no change": (zigzag(10, 12, 24), 7, False, dict(NONE, n=24, centre=11, width=5.32)),
    # average 282/24 = 11.75; moves 22 x 2 + 20 = 64, 64/23 x 2.66 = 7.40; upper limit 19.15; the last month is 30
    "1 outside the limits": (zigzag(10, 12, 23) + [30], 7, False, dict(up=1, down=0, up_3=1, down_3=0, centre=11.75, width=2.66 * 64 / 23)),
    # average 276/24 = 11.5; the last seven months are 12 or 14, all above it, and all inside 11.5 +/- 5.32
    "2 seven on one side": (RUN, 7, False, dict(up=1, down=0, up_3=1, down_3=0, centre=11.5, width=5.32)),
    "2 the same, low": ([22 - x for x in RUN], 7, False, dict(up=0, down=1, up_3=0, down_3=1, centre=10.5)),
    # the same average, but only six months above it
    "2 six is not enough": (zigzag(12, 10, 18) + [12, 14] * 3, 7, False, dict(NONE, centre=11.5)),
    "2 six is enough when set to 6": (zigzag(12, 10, 18) + [12, 14] * 3, 6, False, dict(NONE, up=1, up_3=1)),
    # 8, 9, 10, 12, 13, 14: six months, five rises. Average 11 and wide limits, so no other sign
    "3 six months rising": (RISE, 7, False, dict(up=1, down=0, up_3=1, down_3=0, centre=11)),
    "3 six months falling": ([22 - x for x in RISE], 7, False, dict(up=0, down=1, up_3=0, down_3=1, centre=11)),
    "3 five is not enough": (zigzag(14, 8, 19) + [9, 10, 12, 13, 14], 7, False, NONE),
    # average 273/24 = 11.375; outer third starts at 11.375 + 2/3 x 6.48 = 15.69; upper limit 17.85. 16 is between the two
    "4 two of three near a limit": (zigzag(10, 12, 21) + [16, 11, 16], 7, False, dict(up=1, down=0, up_3=1, down_3=0, centre=11.375)),
    "4 the last month is back to normal": (zigzag(10, 12, 21) + [16, 16, 11], 7, False, dict(NONE, up_3=1)),
    # the first example with an extreme last month, but 14 months. With 15 it counts
    "too few months": ([None] * 10 + zigzag(10, 12, 13) + [30], 7, False, dict(NONE, n=14)),
    # average 184/15 = 12.27, so the 14 months before the last one are all below it: a run of their own
    "just enough months": ([None] * 9 + zigzag(10, 12, 14) + [30], 7, False, dict(up=1, down=0, up_3=1, down_3=2, n=15, centre=184 / 15)),
    # an empty month inside the run breaks nothing: 12, 14, 12, (none), 14, 12, 14, 12
    "a gap in the run": (RUN[1:20] + [None] + RUN[20:], 7, False, dict(up=1, down=0, up_3=1, down_3=0, n=23)),
    # the latest month is empty: the sign stays with the month before it
    "no figure yet for the last month": (RUN[1:] + [None], 7, False, dict(up=1, down=0, up_3=1, down_3=0, n=23)),
    "all the same": ([5] * 24, 7, False, dict(NONE, centre=5, width=0)),
    "computer rounding is not a change": ([0.3, 0.1 + 0.2] * 12, 7, False, NONE),
    "no figures at all": ([None] * 24, 7, False, dict(NONE, n=0)),
    # a list: judged against "no change", so losing 5 patients every month is a real change even though the average is -5
    "a list that falls every month": ([-4, -6] * 12, 7, True, dict(up=0, down=1, up_3=0, down_3=3, centre=0, width=5.32)),
    "a list that goes up and down": ([5, -5] * 12, 7, True, dict(NONE, centre=0)),
}


def made_up(k):
    rnd = random.Random(k)
    start, step, noise = 0, rnd.choice((0, 0, 0.3, -0.3)), rnd.choice((1, 3))
    v = [round(start + step * i + rnd.gauss(0, noise) + (6 if k % 5 == 0 and i > 15 else 0), rnd.choice((0, 2))) for i in range(24)]
    return [None if rnd.random() < 0.08 * (k % 4) else x for x in v], rnd.choice((6, 7, 9)), k % 6 == 0


SERIES = {f"made up {k}": made_up(k) for k in range(60)}


@pytest.mark.parametrize("name", EXAMPLES)
def test_the_separate_version_agrees_with_the_examples(name):
    figures, shift, zero, want = EXAMPLES[name]
    assert len(figures) == 24
    got = signs(figures, shift, zero)
    assert got == {k: want[k] for k in got}


@pytest.fixture(scope="module")
def results(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("cc")
    wb = Workbook()
    ws, where = wb.active, {}
    cases = {k: v[:3] for k, v in EXAMPLES.items()} | SERIES
    for i, (name, (figures, shift, zero)) in enumerate(cases.items()):
        first = 3 + i * (CC.SPAN + 4)
        ws.cell(first - 2, 1, name)
        ws.cell(first - 2, 3, shift)
        for j, v in enumerate(figures):
            ws.cell(first + j, 1, v if v is not None else '=""')     # the workbooks hold "" for a month with no figure
        where[name] = first, CC.write_block(ws, first, 4, "A", f"$C${first - 2}", zero_centre=zero)
    wb.save(tmp / "rules.xlsx")
    out = load_workbook(recalculate(tmp / "rules.xlsx", tmp / "out"), data_only=True).active
    return {name: ({k: out[b[k].replace("$", "")].value for k in CC.STATS},
                   [[out[f"{b['col:' + c]}{first + j}"].value for j in range(CC.SPAN)] for c in ("mark_up", "mark_down")])
            for name, (first, b) in where.items()}


@needs_lo
@pytest.mark.parametrize("name", EXAMPLES)
def test_hand_worked_examples(results, name):
    got, want = results[name][0], EXAMPLES[name][3]
    assert {k: got[k] for k in want} == {k: pytest.approx(v) for k, v in want.items()}


@needs_lo
@pytest.mark.parametrize("name", [*EXAMPLES, *SERIES])
def test_workbook_matches_the_separate_version(results, name):
    figures, shift, zero = EXAMPLES[name][:3] if name in EXAMPLES else SERIES[name]
    got, marks = results[name]
    v, mid, width = summary(figures, zero)
    assert got["n"] == len(v) and got["width"] == pytest.approx(width, abs=1e-9)
    assert (got["centre"] in ("", None)) if mid is None else got["centre"] == pytest.approx(mid, abs=1e-9)
    assert {k: got[k] for k in ("up", "down", "up_3", "down_3")} == signs(figures, shift, zero)
    # marked on the chart: each month that belongs to a sign
    place = [i for i, x in enumerate(figures) if x is not None]
    found = patterns(figures, shift, zero)
    for d, row in zip((1, -1), marks):
        assert {i for i, x in enumerate(row) if x == 1} == {place[j] for a, b, dd in found if dd == d for j in range(a, b + 1)
                                                            if b - a != 2 or j in (a, b) or (a, b, d) not in _pairs(figures, zero)}


def carried(rnd, n, keep):
    x = [rnd.gauss(0, 1)]
    while len(x) < n:
        x.append(keep * x[-1] + rnd.gauss(0, 1))
    return x


@pytest.mark.parametrize("ahead", [1, 3, 6])
@pytest.mark.parametrize("kind,keep,least", [("plain", 0, 0.77), ("list", 0, 0.77), ("carry", 0.8, 0.77), ("carry", 0.95, 0.77), ("plain", 0.5, 0.68)])
def test_the_forecast_range_holds_about_8_times_in_10(kind, keep, least, ahead):
    """24 months of made-up figures, 3,000 times. keep = how much of a figure carries over to the next month.

    The last case is a plain measure that carries over by half: the range is then a little too narrow, and the guide says so.
    """
    rnd, hits, t = random.Random(ahead), 0, t80(14 if kind == "carry" else 23)
    for _ in range(3000):
        x = carried(rnd, 24 + ahead, keep)
        middle, half = forecast(x[:24], ahead, kind, t)
        hits += abs((sum(x[24:]) if kind == "list" else x[-1]) - middle) <= half
    assert least <= hits / 3000 <= 0.95


def test_t_values_match_the_printed_table():
    assert [round(t80(df), 3) for df in (1, 5, 14, 23)] == [3.078, 1.476, 1.345, 1.319]


def _pairs(figures, zero):
    """Two-of-three signs with a normal month in the middle: that middle month is not marked."""
    v, mid, width = summary(figures, zero)
    return {(j, j + 2, d) for d in (1, -1) for j in range(len(v) - 2) if d * (v[j + 1] - mid) <= width * 2 / 3 + 1e-9}
