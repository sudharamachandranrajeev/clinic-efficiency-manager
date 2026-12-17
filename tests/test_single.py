"""Single workbook: catalogue integrity, safety, migration from old files, and (with LibreOffice) real recalculation."""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from clinic_manager.trackers import demo as D, theme as T
from clinic_manager.trackers.__main__ import main as cli
from clinic_manager.trackers.engine import build_tracker, read_rows
from clinic_manager.trackers.impact import build_impact
from clinic_manager.trackers.safety import scan
from clinic_manager.trackers.single import (AREAS, HEADLINE, STATUSES, build_single, gather, key_of, metrics)
from clinic_manager.trackers.specs import SPECS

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


@pytest.mark.skipif(not LO.exists(), reason="portable LibreOffice not unpacked in tools/libreoffice")
def test_recalculated_demo(tmp_path, demo):
    from clinic_manager.verify import recalculate, scan_errors
    data, service, months = demo
    f = build_single(tmp_path / "demo.xlsx", data, service, report_month=months[-1], demo=True)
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
    actual = [cs.cell(r, 4).value for r in range(13, 43)]
    fc = [cs.cell(r, 5).value for r in range(13, 43)]
    assert isinstance(actual[23], (int, float)) and fc[23] == actual[23]
    assert all(isinstance(v, (int, float)) for v in fc[24:27]) and fc[27] == "#N/A"
