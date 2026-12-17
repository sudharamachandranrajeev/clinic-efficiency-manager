"""Stand-alone trackers: spec integrity, file safety, data migration, and (if LibreOffice is present) real recalculation."""
from __future__ import annotations

import re
from datetime import date
from pathlib import Path

import pytest

from clinic_manager.trackers import demo as D
from clinic_manager.trackers.engine import (build_tracker, input_cols, paste_ranges, primary, read_rows, table_columns)
from clinic_manager.trackers.impact import SOURCES, build_impact
from clinic_manager.trackers.safety import scan
from clinic_manager.trackers.specs import SPECS

LO = Path(__file__).resolve().parents[1] / "tools" / "libreoffice" / "program" / "soffice.exe"


@pytest.mark.parametrize("key", SPECS)
def test_spec_integrity(key):
    spec = SPECS[key]
    for t in spec["tables"]:
        cols = t["columns"]
        keys = [c["key"] for c in cols]
        assert len(keys) == len(set(keys)), "duplicate column key"
        headers = [c["header"] for c in table_columns(spec, t)]
        assert len(headers) == len(set(headers)), "duplicate header (breaks Excel tables and migrate)"
        first_calc = next((i for i, c in enumerate(cols) if c.get("calc")), len(cols))
        assert all(not c.get("calc") for c in cols[:first_calc]) and all(c.get("calc") for c in cols[first_calc:]), \
            "input columns must come first so a single block can be pasted"
        for c in cols:
            if c.get("list"):
                assert c["list"] in spec["lists"], f"unknown list {c['list']}"
    p = primary(spec)
    pkeys = {c["key"] for c in p["columns"]}
    assert {"id", "date"} <= pkeys
    for key_, _ in spec["filters"]:
        assert key_ in pkeys
    for k in ("donut", "bar", "top", "heat"):
        assert spec[k][1] in pkeys
    for e in [k["expr"] for k in spec["kpis"]] + [f["expr"] for f in spec["feed"]] + [x for _, x in spec["trend"]]:
        for ref in re.findall(r"@(\w+)", e):
            assert ref in pkeys | {"year", "mnum", "mstart", "wd", "inf", "infp"}, f"unknown @{ref}"
    assert len(spec["kpis"]) == 6 and len(spec["tiles"]) == 3 and spec["kpis"][0]["fmt"] == "n"


def test_feed_layout_matches_impact():
    """Every tracker Feed sheet must line up column for column with its All-in-One feed sheet."""
    for s in SOURCES:
        if s.get("manual"):
            continue
        assert [f["header"] for f in s["feed"]] == [f["header"] for f in SPECS[s["key"]]["feed"]]


def test_blank_and_demo_files_are_safe(tmp_path):
    data = D.generate(date(2026, 11, 26))
    made = [build_tracker(s, tmp_path / f"{k}.xlsx") for k, s in SPECS.items()]
    made += [build_tracker(s, tmp_path / f"{k}_demo.xlsx", data[k], year=2026) for k, s in SPECS.items()]
    made.append(build_impact(tmp_path / "impact.xlsx"))
    for p in made:
        assert scan(p) == [], p.name


def test_safety_scan_catches_nasties(tmp_path):
    import zipfile
    bad = tmp_path / "bad.xlsx"
    with zipfile.ZipFile(bad, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("xl/vbaProject.bin", b"x")
        z.writestr("xl/worksheets/sheet1.xml", '<c><f>HYPERLINK("http://evil.example/x")</f></c>')
        z.writestr("xl/worksheets/_rels/sheet1.xml.rels", '<Relationship TargetMode="External" Target="file:///c:/x"/>')
    probs = " ".join(scan(bad))
    assert "vbaProject" in probs and "URL" in probs and "external relationship" in probs


def test_demo_has_no_personal_looking_data():
    data = D.generate(date(2026, 11, 26))
    blob = repr(data)
    assert not re.search(r"[\w.]+@[\w.]+\.\w+", blob), "email-like text in demo data"
    assert not re.search(r"\b0\d{9,10}\b", blob), "phone-like number in demo data"


def test_migrate_round_trip(tmp_path):
    spec = SPECS["cancellations"]
    data = D.generate(date(2026, 11, 26))["cancellations"]
    old = build_tracker(spec, tmp_path / "old.xlsx", data)
    back = read_rows(old, spec)
    assert len(back["Cancellations"]) == len(data["Cancellations"])
    assert len(back["Reserve List"]) == len(data["Reserve List"])
    assert back["Cancellations"][0]["id"] == data["Cancellations"][0]["id"]
    new = build_tracker(spec, tmp_path / "new.xlsx", back)
    assert read_rows(new, spec) == back


def test_paste_ranges_cover_inputs_only():
    for spec in SPECS.values():
        for (sheet, rng, dest), t in zip(paste_ranges(spec), spec["tables"]):
            last_col = re.match(r"A5:([A-Z]+)\d+", rng).group(1)
            from openpyxl.utils import column_index_from_string as ci
            assert ci(last_col) == len(input_cols(t))
            assert dest == "A5"


@pytest.mark.skipif(not LO.exists(), reason="portable LibreOffice not unpacked in tools/libreoffice")
def test_recalculated_demo_has_no_errors_and_sane_numbers(tmp_path):
    from openpyxl import load_workbook
    from clinic_manager.verify import recalculate, scan_errors
    spec = SPECS["messages"]
    data = D.generate(date(2026, 11, 26))["messages"]
    f = build_tracker(spec, tmp_path / "m.xlsx", data, year=2026)
    r = recalculate(f, tmp_path / "out")
    assert scan_errors(r, skip_sheets=("Calc",)) == {}
    ws = load_workbook(r, data_only=True)["Dashboard"]
    n2026 = sum(1 for x in data["Log"] if x["date"].year == 2026)
    assert ws["B5"].value == n2026, "KPI 'Messages logged' must equal the 2026 row count"
