"""Single workbook: catalogue integrity, safety, migration from old files, and (with LibreOffice) real recalculation."""
from __future__ import annotations

import math
from datetime import date, datetime
from pathlib import Path

import pytest
from control_reference import NEED, forecast, signs, summary, t80
from openpyxl import load_workbook

from clinic_manager.trackers import demo as D, theme as T
from clinic_manager.trackers.__main__ import main as cli
from clinic_manager.trackers.engine import build_tracker, read_rows
from clinic_manager.trackers.impact import build_impact
from clinic_manager.trackers.safety import scan
from clinic_manager.trackers.single import (AN, AREAS, CONTROL_STATUSES, HEADLINE, METHODS, STATUSES, build_single, gather, key_of, metrics, read_kept)
from clinic_manager.trackers.specs import SPECS
from clinic_manager.workbook.styles import put_value

LO = Path(__file__).resolve().parents[1] / "tools" / "libreoffice" / "program" / "soffice.exe"
TODAY = date(2026, 11, 26)


@pytest.fixture(scope="module")
def demo():
    months = D.month_starts(TODAY)
    return D.generate(TODAY), D.service_feed(TODAY), months


def test_metric_catalogue():
    ms = metrics()
    keys = [key_of(m) for m in ms]
    assert len(keys) == len(set(keys)), "explorer keys must be unique"
    assert [m["ord"] for m in ms] == list(range(1, len(ms) + 1))
    for m in ms:
        if m["dir"]:
            assert m["action"], f"no suggested action for {key_of(m)}"
    for a in AREAS:
        assert any(m["area"] is a and m["f"]["header"] == HEADLINE[a["key"]] for m in ms), a["key"]


def test_shared_setting_names_are_kept_apart(tmp_path):
    """Workqueue and Messages both have 'stale_days': each must get its own named cell."""
    wb = load_workbook(build_single(tmp_path / "s.xlsx"))
    names = set(wb.defined_names)
    assert {"set_wq_stale_days", "set_ms_stale_days", "set_pr_overdue_days", "set_cx_late_days"} <= names
    stale = wb["Messages"]["O5"].value
    assert "set_ms_stale_days" in stale and "set_stale_days" not in stale


def test_blank_and_demo_are_safe(tmp_path, demo):
    data, service, months = demo
    for f in (build_single(tmp_path / "blank.xlsx"),
              build_single(tmp_path / "demo.xlsx", data, service, report_month=months[-1], demo=True)):
        assert scan(f) == [], f.name


def test_gather_from_separate_files_and_round_trip(tmp_path, demo):
    data, service, months = demo
    olds = [build_tracker(s, tmp_path / f"{k}.xlsx", data[k]) for k, s in SPECS.items()]
    olds.append(build_impact(tmp_path / "impact.xlsx", {"service": service}))
    got, got_service = gather(olds)
    assert set(got) == set(SPECS)
    assert len(got_service) == len(service)
    first = build_single(tmp_path / "one.xlsx", got, got_service)
    again, again_service = gather([first])
    for key, spec in SPECS.items():
        assert again[key] == read_rows(olds[list(SPECS).index(key)], spec), key
    assert again_service == got_service


def test_gather_refuses_double_sources(tmp_path, demo):
    data, _, _ = demo
    a = build_tracker(SPECS["messages"], tmp_path / "a.xlsx", data["messages"])
    b = build_tracker(SPECS["messages"], tmp_path / "b.xlsx", data["messages"])
    with pytest.raises(ValueError, match="both"):
        gather([a, b])


def test_cli_will_not_overwrite(tmp_path):
    out = build_single(tmp_path / "x.xlsx")
    with pytest.raises(SystemExit):
        cli(["single", str(out)])
    with pytest.raises(SystemExit):
        cli(["single", str(tmp_path / "y.xlsx"), str(tmp_path / "y.xlsx")])


def test_rebuilding_keeps_everything_the_user_changed(tmp_path, demo):
    data, service, _ = demo
    f = build_single(tmp_path / "one.xlsx", {"messages": data["messages"]}, service)
    wb = load_workbook(f)
    ws, an, ov = wb["Settings"], wb["Analysis"], wb["Overview"]
    here = lambda name: ws[wb.defined_names[name].attr_text.split("!")[1].replace("$", "")]
    typed = {"set_judge": METHODS[1], "set_shift": 9, "set_trend_months": 8, "set_flat": 0.07, "set_ms_stale_days": 11, "set_first_month": datetime(2024, 11, 1)}
    for name, v in typed.items():
        here(name).value = v
    col = next(c for c in range(5, 40) if ws.cell(3, c).value)
    title, old_list = ws.cell(3, col).value, [ws.cell(r, col).value for r in range(4, 81) if ws.cell(r, col).value]
    ws.cell(4 + len(old_list), col).value = "Added by the team"
    rows = {an.cell(r, 3).value: r for r in range(5, 5 + len(metrics()))}
    dna, wait = rows["Service · DNA rate %"], rows["Service · Avg wait (weeks)"]
    an[f"{AN['action']}{dna}"] = "Our own plan"
    an[f"{AN['action']}{wait}"] = None
    an[f"{AN['restart']}{dna}"] = datetime(2026, 1, 1)
    ov.cell(2, T.col(5)).value, ov.cell(2, T.col(6)).value = 6, 4
    wb.save(f)
    got, got_service = gather([f])
    kept = read_kept(f)
    wb2 = load_workbook(build_single(tmp_path / "two.xlsx", got, got_service, kept=kept))
    ws2, an2, ov2 = wb2["Settings"], wb2["Analysis"], wb2["Overview"]
    for name in (n for n in wb.defined_names if n.startswith("set_")):
        cell = wb2.defined_names[name].attr_text.split("!")[1].replace("$", "")
        assert ws2[cell].value == here(name).value, name
        assert name not in typed or ws2[cell].value == typed[name], name
    for c in range(5, ws.max_column + 1):
        assert [ws2.cell(r, c).value for r in range(3, 81)] == [ws.cell(r, c).value for r in range(3, 81)], ws.cell(3, c).value
    assert ws2.cell(4 + len(old_list), col).value == "Added by the team", title
    for r in range(5, 5 + len(metrics())):
        for k in ("action", "restart"):
            assert (an2[f"{AN[k]}{r}"].value or None) == (an[f"{AN[k]}{r}"].value or None), (k, r)
    assert (ov2.cell(2, T.col(5)).value, ov2.cell(2, T.col(6)).value) == (6, 4)
    assert gather([tmp_path / "two.xlsx"]) == (got, got_service)


def test_rebuilding_from_a_file_with_formulas_and_inserted_rows(tmp_path, demo, capsys):
    """Formulas become their saved results, headings are found wherever they are, and what cannot be copied is named."""
    import re

    from clinic_manager.trackers.__main__ import main
    from clinic_manager.verify import recalculate
    f = build_single(tmp_path / "one.xlsx", {}, demo[1])
    wb = load_workbook(f)
    ws, an = wb["Settings"], wb["Analysis"]
    at = lambda name: wb.defined_names[name].attr_text.split("!")[1].replace("$", "")
    ws[at("set_pr_target_days")], ws[at("set_flat")] = "=7*2", "=1/20"
    rows = {an.cell(r, 3).value: r for r in range(5, 5 + len(metrics()))}
    dna, wait, size = (rows[f"Service · {k}"] for k in ("DNA rate %", "Avg wait (weeks)", "Waiting list size"))
    an[f"{AN['restart']}{dna}"] = "=DATE(2026,4,1)"
    an[f"{AN['restart']}{wait}"] = "April"
    an[f"{AN['restart']}{size}"] = "=1/0"
    put_value(an[f"{AN['action']}{dna}"], "=ask the team")          # text that only looks like a formula
    col = next(c for c in range(5, 40) if ws.cell(3, c).value == "staff")
    ws.cell(3 + len([1 for r in range(4, 81) if ws.cell(r, col).value]) + 1, col).value = "Added by the team"
    wb.save(f)
    f = recalculate(f, tmp_path / "saved")                               # as Excel would leave it: formulas with saved results
    wb = load_workbook(f)
    assert wb.properties.title                                           # the title is how an older copy is recognised
    for sheet in ("Settings", "Analysis"):                               # a row inserted at the top, names moved with it as Excel does
        wb[sheet].insert_rows(1)
    down = lambda m: f"{m.group(1)}{int(m.group(2)) + 1}"
    for d in wb.defined_names.values():
        if "Settings" in d.attr_text or "Analysis" in d.attr_text:
            d.attr_text = re.sub(r"(\$[A-Z]+\$)(\d+)", down, d.attr_text)
    moved, saved = tmp_path / "moved.xlsx", load_workbook(f, data_only=True)
    wb.save(moved)
    kept = read_kept(f)
    assert kept["settings"]["set_pr_target_days"] == 14 and kept["settings"]["set_flat"] == pytest.approx(0.05)
    assert kept["restart"] == {"Service · DNA rate %": date(2026, 4, 1)}
    assert "Added by the team" in kept["lists"]["staff"]
    assert saved["Analysis"][f"{AN['action']}{dna}"].value == kept["actions"]["Service · DNA rate %"] == "=ask the team"
    text = " ".join(kept["notes"])
    assert "Its saved result was copied: 14." in text and "01/04/2026" in text and "is not a date (April)" in text and "Waiting list size' held a formula with no usable" in text
    # saving with openpyxl drops saved results, so in the moved file the formulas cannot be copied: they must be named, not guessed
    again = read_kept(moved)
    assert "Added by the team" in again["lists"]["staff"] and again["actions"] == kept["actions"]
    assert "set_flat" not in again["settings"] and sum("NOT copied" in n for n in again["notes"]) == 5
    assert main(["single", str(tmp_path / "new.xlsx"), str(f)]) == 0
    printed = capsys.readouterr().out
    assert "except or changed as noted here" in printed and "is not a date (April)" in printed
    new = load_workbook(tmp_path / "new.xlsx")
    assert new["Settings"][new.defined_names["set_pr_target_days"].attr_text.split("!")[1].replace("$", "")].value == 14
    cell = new["Analysis"][f"{AN['action']}{dna}"]
    assert cell.value == "=ask the team" and cell.data_type == "s"


def test_a_heading_that_is_missing_is_reported(tmp_path, demo):
    f = build_single(tmp_path / "one.xlsx", {}, demo[1])
    wb = load_workbook(f)
    wb["Analysis"][f"{AN['key']}4"] = None
    wb.save(f)
    assert any("Analysis sheet were not found" in n for n in read_kept(f)["notes"])
    assert read_kept(build_single(tmp_path / "two.xlsx", {}, demo[1]))["notes"] == []


def test_an_old_start_month_never_loses_service_figures(tmp_path, demo):
    _, service, _ = demo
    f = build_single(tmp_path / "one.xlsx", {}, service, kept={"first_month": date(2030, 1, 1)})
    assert gather([f])[1] == service


@pytest.mark.skipif(not LO.exists(), reason="portable LibreOffice not unpacked in tools/libreoffice")
def test_recalculated_demo_with_period_comparison(tmp_path, demo):
    from clinic_manager.verify import recalculate, scan_errors
    data, service, months = demo
    f = build_single(tmp_path / "demo.xlsx", data, service, report_month=months[-1], demo=True, kept={"settings": {"set_judge": METHODS[1]}})
    r = recalculate(f, tmp_path / "out")
    assert scan_errors(r, skip_sheets=("Calc",)) == {}
    wb = load_workbook(r, data_only=True)
    an = {row[2]: row for row in wb["Analysis"].iter_rows(min_row=5, max_row=4 + len(metrics()), values_only=True)}
    # demo story: waiting time falls, DNA rate creeps back up at the end
    wait, dna = an["Service · Avg wait (weeks)"], an["Service · DNA rate %"]
    assert wait[8] == "Improved" and wait[12] == "Improving"
    assert dna[8] == "Worse" and dna[12] == "Worsening"
    assert all(row[13] in STATUSES for row in an.values()), "status outside the allowed set"
    assert dna[13] in ("Act now", "Watch")
    # monthly figures equal a direct count of the log
    mon = wb["Monthly"]
    col = 3 + [key_of(m) for m in metrics()].index("Messages · Messages logged")
    last = months[-1]
    row = next(r for r in range(5, 53) if mon.cell(r, 1).value.date() == last)
    assert mon.cell(row, col).value == sum(1 for x in data["messages"]["Log"] if x["date"].replace(day=1) == last)
    # overview lists are filled and the explorer forecast continues from the last actual point
    ov = wb["Overview"]
    better, worse, improve = ov.cell(10, T.col(0)).value, ov.cell(10, T.col(6)).value, ov.cell(18, T.col(0)).value
    assert better and worse and improve and "Nothing" not in worse
    cs = wb["Calc"]
    actual = [cs.cell(r, 4).value for r in range(15, 45)]
    fc = [cs.cell(r, 5).value for r in range(15, 45)]
    assert isinstance(actual[23], (int, float)) and fc[23] == actual[23]
    assert all(isinstance(v, (int, float)) for v in fc[24:27]) and fc[27] == "#N/A"


@pytest.fixture(scope="module")
def judged(tmp_path_factory, demo):
    """The demo with the default method, and again with a restart date, an unfinished month, few months and gaps."""
    if not LO.exists():
        pytest.skip("portable LibreOffice not unpacked in tools/libreoffice")
    from clinic_manager.verify import recalculate_many, scan_errors
    tmp = tmp_path_factory.mktemp("judged")
    data, service, months = demo
    gaps = [[r[0], *(None if i in (3, 9) else v for v in r[1:])] for i, r in enumerate(service)]
    this_month = date.today().replace(day=1)
    back = lambda n: date(this_month.year + (this_month.month - 1 - n) // 12, (this_month.month - 1 - n) % 12 + 1, 1)
    # the same figures, moved so that the last one falls in the month that has not ended yet; its figures are absurd
    moving = [[back(len(service) - 1 - i), *r[1:]] for i, r in enumerate(service)]
    moving[-1] = [moving[-1][0], *(v * 50 if v > 1 else 0.99 for v in moving[-1][1:])]
    files = [build_single(tmp / "demo.xlsx", data, service, report_month=months[-1], demo=True),
             build_single(tmp / "gaps.xlsx", {}, gaps, report_month=months[-1], kept={"restart": {"Service · DNA rate %": months[5], "Service · Waiting list size": months[2]}}),
             build_single(tmp / "few.xlsx", {}, service[-14:], report_month=months[-1]),
             build_single(tmp / "running.xlsx", {}, moving, report_month=this_month)]
    out = recalculate_many(files, tmp / "out")
    for f in out:
        assert scan_errors(f, skip_sheets=("Calc",)) == {}, f.name
    return {f.stem: load_workbook(f, data_only=True) for f in out}


def analysis(wb):
    ws = wb["Analysis"]
    return {ws[f"C{r}"].value: {k: ws[f"{c}{r}"].value for k, c in AN.items()} for r in range(5, 5 + len(metrics()))}


def figures(wb, m, last, restart=None):
    """24 months ending at `last`, as the rules should see them (a list: change from the month before)."""
    mon = wb["Monthly"]
    by_month = {mon.cell(r, 1).value.date(): mon.cell(r, 2 + m["ord"]).value for r in range(5, 53)}
    out = []
    for i in range(23, -1, -1):
        d = date(last.year + (last.month - 1 - i) // 12, (last.month - 1 - i) % 12 + 1, 1)
        p = date(d.year - (d.month == 1), (d.month - 2) % 12 + 1, 1)
        x, y = by_month.get(d), by_month.get(p)
        ok = isinstance(x, (int, float)) and (restart is None or (p if m["stock"] else d) >= restart)
        out.append((x - y if isinstance(y, (int, float)) else None) if ok and m["stock"] else x if ok else None)
    return out


@pytest.mark.parametrize("book,restarts", [("demo", {}), ("gaps", {"Service · DNA rate %": 5, "Service · Waiting list size": 2}), ("few", {}), ("running", {})])
def test_every_verdict_matches_the_separate_version(judged, demo, book, restarts):
    wb, (_, _, months) = judged[book], demo
    last = months[-1]
    if book == "running":
        last = date.today().replace(day=1)
        last = date(last.year - (last.month == 1), (last.month - 2) % 12 + 1, 1)
    an = analysis(wb)
    seen = set()
    for m in metrics():
        row, key = an[key_of(m)], key_of(m)
        fig = figures(wb, m, last, months[restarts[key]] if key in restarts else None)
        v, mid, width = summary(fig, m["stock"])
        s = signs(fig, 7, m["stock"])
        bad, good = ("down", "up") if m["dir"] == 1 else ("up", "down")
        if not any(x is not None for x in fig[-3:]):
            want = "No data"
        elif len(v) < NEED:
            want = "Too early to say"
        elif not m["dir"]:
            want = "Changed" if s["up"] + s["down"] else "Steady"
        else:
            want = "Act now" if s[bad] else "Watch" if s[bad + "_3"] else "Improving" if s[good + "_3"] else "Steady"
        assert row["status"] == want and want in CONTROL_STATUSES, (book, key)
        assert row["verdict"] == {"Act now": "Worse", "Watch": "Worse", "Improving": "Improved", "Steady": "No real change"}.get(want, want), (book, key)
        assert row["months"] == len(v), (book, key)
        seen.add(want)
        if len(v) >= NEED:
            low, high = mid - width, mid + width
            if not m["stock"]:
                low, high = max(0, low), min(1, high) if m["pct"] else high
            assert (row["middle"], row["low"], row["high"]) == pytest.approx((mid, low, high), abs=1e-9), (book, key)
        if len(v) < 6:
            assert row["forecast"] in ("", None) and row["outlook"] == "Not enough data", (book, key)
            continue
        ahead = 3 + (1 if book == "running" else 0) + next(i for i, x in enumerate(reversed(fig)) if x is not None)
        kind = "list" if m["stock"] else "carry" if m["carry"] else "plain"
        middle, half = forecast(v, ahead, kind, t80(math.floor(0.62 * (len(v) - 1) + 0.5) if kind == "carry" else len(v) - 1))
        if m["stock"]:
            mon = wb["Monthly"]
            middle += next(mon.cell(r, 2 + m["ord"]).value for r in range(52, 4, -1)
                           if mon.cell(r, 1).value.date() <= last and isinstance(mon.cell(r, 2 + m["ord"]).value, (int, float)))
        clamp = lambda x: max(0, min(1, x) if m["pct"] else x)
        assert (row["forecast"], row["fc_low"], row["fc_high"]) == pytest.approx((clamp(middle), clamp(middle - half), clamp(middle + half)), abs=1e-6), (book, key)
        # the reason points the same way as the verdict
        up, down = "above rising top", "below falling bottom"
        way = {"Act now": bad, "Watch": None, "Improving": good, "Changed": "up" if s["up"] else "down"}.get(want)
        why = (row["why"] or "").lower()
        if want in ("Steady", "No data", "Too early to say"):
            assert why == "", (book, key)
        elif way and s[way]:
            assert any(w in why for w in (up if way == "up" else down).split()), (book, key, why)
        else:
            assert why == "sign in an earlier month", (book, key, why)
    assert seen >= {"demo": {"Act now", "Improving", "Steady", "Changed"}, "few": {"Too early to say", "No data"}, "gaps": {"No data"}, "running": {"No data"}}[book]


def test_the_reason_never_contradicts_the_verdict(tmp_path):
    """A wait that is falling from a peak, and a rate whose best month ever came just after its worst."""
    from clinic_manager.verify import recalculate
    wait = [8, 9, 8, 9, 8, 9, 8, 9, 8, 9, 10, 12, 14, 16, 18, 20, 21, 22, 21, 20, 19, 18, 17, 16]
    rate = [x / 100 for x in [5, 6] * 10 + [5, 9, 9, 1]]
    heads = [f["header"] for f in AREAS[0]["feed"]]
    start = date(2024, 7, 1)
    service = []
    for i in range(24):
        row = [date(start.year + (start.month - 1 + i) // 12, (start.month - 1 + i) % 12 + 1, 1)] + [None] * len(heads)
        row[1 + heads.index("Avg wait (weeks)")], row[1 + heads.index("DNA rate %")] = wait[i], rate[i]
        service.append(row)
    if not LO.exists():
        pytest.skip("portable LibreOffice not unpacked in tools/libreoffice")
    an = analysis(load_workbook(recalculate(build_single(tmp_path / "x.xlsx", {}, service, report_month=date(2026, 6, 1)), tmp_path / "out"), data_only=True))
    a, b = an["Service · Avg wait (weeks)"], an["Service · DNA rate %"]
    assert (a["status"], a["why"]) == ("Act now", "2 of 3 near the top edge") or (a["status"] == "Act now" and a["why"].endswith("above average"))
    assert (b["status"], b["why"]) == ("Watch", "Sign in an earlier month")


def test_overview_shows_the_control_chart_answers(judged, demo):
    wb, months = judged["demo"], demo[2]
    an, ov, cs = analysis(wb), wb["Overview"], wb["Calc"]
    assert an["Service · DNA rate %"]["status"] == "Act now" and an["Service · Avg wait (weeks)"]["status"] == "Improving"
    better = [ov.cell(r, T.col(0)).value for r in range(10, 15) if ov.cell(r, T.col(0)).value]
    worse = [ov.cell(r, T.col(6)).value for r in range(10, 15) if ov.cell(r, T.col(6)).value]
    names = lambda *st: {k.split(" · ")[1] for k, v in an.items() if v["status"] in st}
    assert better and set(better) <= names("Improving") and set(worse) == names("Act now", "Watch")
    assert ov.cell(18, T.col(0)).value == "DNA rate %" and ov.cell(18, T.col(3)).value == "Act now"
    # the chart: 24 months, then the forecast inside its range, and limits only under real months
    col = lambda j: [cs.cell(r, j).value for r in range(15, 45)]
    actual, fc, low, mid, high_limit, low_limit, high = (col(j) for j in range(4, 11))
    num = lambda x: isinstance(x, (int, float))
    assert [num(x) for x in actual] == [False] * 2 + [True] * 22 + [False] * 6
    assert fc[23] == actual[23] and all(low[i] <= fc[i] <= high[i] for i in (24, 25, 26)) and not num(fc[27])
    assert high[26] - low[26] > high[24] - low[24]                       # average wait carries over: less sure further ahead
    assert num(mid[23]) and low_limit[23] < mid[23] < high_limit[23] and not num(mid[24])


def test_the_month_that_has_not_ended_is_left_out(judged):
    wb = judged["running"]
    row = analysis(wb)["Service · Avg wait (weeks)"]
    assert row["now"] < 100 and row["high"] < 100


def test_a_list_is_drawn_without_limits_and_says_why(judged):
    row = analysis(judged["demo"])["Service · Waiting list size"]
    assert row["note"].startswith("A waiting list drifts") and row["usual"].endswith(" a month")
