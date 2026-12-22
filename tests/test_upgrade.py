"""`upgrade` keeps records, team, Settings and Lists, and adds what an older file does not have.

data/workbook_before_ni_rules.xlsx was built by the version before the Northern Ireland rules (commit bf48bc7) from fictional
data, then given its own settings: priorities out of order, an extra list item, changed targets, and a few bad or missing dates.
"""
import shutil
from datetime import datetime

import pytest
from openpyxl import load_workbook

from clinic_manager.cli import main
from clinic_manager.csv_io import read_config, read_workbook
from clinic_manager.schema import ROOT, load_kpis, load_schema
from clinic_manager.verify import recalculate_many
from clinic_manager.workbook import build_workbook
from clinic_manager.workbook import settings_sheet as SS
from clinic_manager.workbook.data_sheets import HEADER_ROW

OLD = ROOT / "tests" / "data" / "workbook_before_ni_rules.xlsx"
LO = (ROOT / "tools" / "libreoffice" / "program" / "soffice.exe").exists() or shutil.which("soffice") or shutil.which("libreoffice")


@pytest.fixture()
def short_tables():
    """Same workbook with fewer rows per table, so it builds quickly."""
    tables = load_schema()["tables"]
    full = [t["capacity"] for t in tables]
    for t in tables:
        t["capacity"] = 600 if t["name"] == "Appointments" else 150
    yield
    for t, c in zip(tables, full):
        t["capacity"] = c


def setting(ws, label):
    return next(ws.cell(r, 3) for r in range(SS.SET_FIRST, 40) if ws.cell(r, 2).value == label)


def list_values(wb, title):
    ws = wb["Lists"]
    c = next(c for c in range(2, 40) if str(ws.cell(SS.LIST_HEADER_ROW, c).value).startswith(title))
    return [v for r in range(SS.LIST_ROWS) if (v := ws.cell(SS.LIST_FIRST + r, c).value)]


def priorities(wb):
    return [(n, w) for r in range(SS.PRIO_ROWS) if (n := wb["Settings"].cell(SS.PRIO_FIRST + r, 5).value) for w in [wb["Settings"].cell(SS.PRIO_FIRST + r, 6).value]]


def test_upgrade_keeps_settings_and_lists(tmp_path, short_tables, capsys):
    kpi = load_kpis()[0]["id"]
    config = {"settings": {"wait_rules": "Referral date only", "service_type": "Therapy (AHP)"},
              "priorities": [("P1", 1), ("P2", 6)], "bands": [("A", 0), ("B", 3), ("C", 5), ("D", 9), ("E", 12), ("F", 20), ("G", 40)],
              "kpis": {kpi: ("lower", 77, 7)}, "lists": {"locations": ["Site A", "Site B"], "outcomes": ["Hacked"]}}
    old = build_workbook(tmp_path / "old.xlsx", {"Referrals": []}, config=config)
    assert main(["upgrade", str(old), str(tmp_path / "new.xlsx")]) == 0
    wb, ws = load_workbook(tmp_path / "new.xlsx"), load_workbook(tmp_path / "new.xlsx")["Settings"]
    assert setting(ws, "Waiting rules").value == "Referral date only"
    assert setting(ws, "Service type (Northern Ireland rules)").value == "Therapy (AHP)"
    assert priorities(wb) == config["priorities"]                      # nothing added: this file already had the new rules
    assert [(ws.cell(SS.BAND_FIRST + i, 5).value, ws.cell(SS.BAND_FIRST + i, 6).value) for i in range(7)] == config["bands"]
    assert [ws.cell(SS.KPI_FIRST, c).value for c in (14, 15, 16)] == ["lower", 77, 7]
    assert list_values(wb, load_schema()["lists"]["locations"]["title"]) == ["Site A", "Site B"]
    assert list_values(wb, load_schema()["lists"]["outcomes"]["title"]) == load_schema()["lists"]["outcomes"]["values"]  # SYSTEM list
    assert "now on" not in capsys.readouterr().out


def test_upgrade_from_the_version_before(tmp_path, short_tables, capsys):
    main(["upgrade", str(OLD), str(tmp_path / "new.xlsx")])
    new, out = load_workbook(tmp_path / "new.xlsx"), capsys.readouterr().out
    s = new["Settings"]
    assert priorities(new) == [("Red flag", 2), ("Urgent", 3), ("Soon", 8), ("Routine", 18)]      # Routine was first in the old file
    assert setting(s, "Waiting rules").value == "Northern Ireland" and setting(s, "Service name").value == "Example service"
    assert setting(s, "Late cancellation threshold (days' notice)").value == 3
    assert s.cell(SS.BAND_FIRST + 6, 6).value == 40
    dna = next(r for r in range(SS.KPI_FIRST, 60) if s.cell(r, 18).value == "dna_rate")
    assert s.cell(dna, 15).value == 0.04
    assert "Snow" in list_values(new, load_schema()["lists"]["cancel_reasons"]["title"])
    assert "Red flag" in out and "order of target weeks" in out and "now on" in out and "formula" not in out
    before, after = read_workbook(OLD), read_workbook(tmp_path / "new.xlsx")
    assert before[1] == after[1]                                      # team
    for name, rows in before[0].items():
        assert len(rows) == len(after[0][name]) > 0
        for x, y in zip(rows, after[0][name]):
            assert {k: y[k] for k in x} == x


def grid(wb, sheet):
    def tidy(v):
        return "" if v is None else round(v, 7) if isinstance(v, float) else v
    return [[tidy(v) for v in r] for r in wb[sheet].iter_rows(values_only=True)]


def by_header(rows, marker, n=None):
    h = next(i for i, r in enumerate(rows) if marker in r)
    body = [r for r in rows[h + 1:][:n] if any(v != "" for v in r)]
    return {k: [r[i] for r in body] for i, k in enumerate(rows[h]) if k != ""}


@pytest.mark.skipif(not LO, reason="LibreOffice not installed")
def test_referral_date_only_matches_the_version_before(tmp_path, short_tables):
    """Same data and settings, both files recalculated: every figure the old version had must be the same."""
    (tables, staff), (config, _) = read_workbook(OLD), read_config(OLD)
    config["settings"]["wait_rules"] = "Referral date only"
    new = build_workbook(tmp_path / "new.xlsx", tables, staff=staff, config=config, report_month=datetime(2026, 6, 1))
    a, b = (load_workbook(p, data_only=True) for p in recalculate_many([OLD, new], tmp_path / "out"))
    compared = 0
    for sheet, marker in (("Referrals", "Referral ID"), ("Appointments", "Appt ID"), ("Discharges", "Referral ID"),
                          ("Staffing", "Week Commencing"), ("Book Next", "Referral ID"), ("Calc", "Waiting past target")):
        n = 60 if sheet == "Book Next" else None                      # 60 rows, then a note
        x, y = by_header(grid(a, sheet), marker, n), by_header(grid(b, sheet), marker, n)
        if sheet == "Calc":
            x, y = ({k: v[:14] for k, v in g.items()} for g in (x, y))
        for k in x:
            assert x[k] == y[k][:len(x[k])], (sheet, k)
            compared += len(x[k])
    # snapshot tables under the monthly rows (bands, categories, clinics, reasons, clinicians)
    x, y = ([[v for v in r if v != "" and "Waiting list by" not in str(v)] for r in grid(wb, "Calc")[20:]] for wb in (a, b))
    assert x == y
    da, db = grid(a, "Dashboard"), grid(b, "Dashboard")

    def tiles(g, name):                                               # value, sub-line, status
        return next([g[r + d][c] for d in (1, 2, 3)] for r, row in enumerate(g) for c, v in enumerate(row) if v == name)
    added = {"dna_new_rate", "dna_review_rate", "pct_9wk", "wl_52_ref", "avg_wait_ref", "clock_moved"}
    for k in load_kpis():
        if k["id"] not in added:
            assert tiles(da, k["name"]) == tiles(db, k["name"]), k["id"]

    def checks(g):
        return {r[13]: r[21] for r in g if len(r) > 21 and isinstance(r[13], str) and isinstance(r[21], (int, float))}
    assert checks(da).items() <= checks(db).items() and len(checks(da)) >= 8

    def stats(g):                                                     # the headline figures above the booking list
        top = next(i for i, r in enumerate(g) if "Referral ID" in r)
        return [v for r in g[:top] for v in r if isinstance(v, (int, float))]
    assert stats(grid(a, "Book Next")) == stats(grid(b, "Book Next"))
    assert compared > 5000


def test_upgrade_refuses_to_replace_the_old_file(tmp_path):
    f = tmp_path / "same.xlsx"
    f.write_bytes(b"x")
    with pytest.raises(SystemExit):
        main(["upgrade", str(f), str(f)])
    assert f.read_bytes() == b"x"


def test_upgrade_never_replaces_an_existing_file(tmp_path, capsys):
    """The target may hold a week of new records."""
    new = tmp_path / "new.xlsx"
    new.write_bytes(b"records")
    with pytest.raises(SystemExit):
        main(["upgrade", str(OLD), str(new)])
    assert new.read_bytes() == b"records" and "already exists" in capsys.readouterr().err


def put(ws, row, **values):
    cols = {c["header"]: c["key"] for t in load_schema()["tables"] if t["name"] == ws.title for c in t["columns"]}
    at = {cols.get(ws.cell(HEADER_ROW, c).value): c for c in range(1, ws.max_column + 1)}
    for k, v in values.items():
        ws.cell(row, at[k], v)


def test_upgrade_keeps_awkward_rows_and_says_so(tmp_path, short_tables, capsys):
    """No ID, a typed formula, a gap in the rows, a column of the user's own, and 0 hours in the team list."""
    old = build_workbook(tmp_path / "old.xlsx", {"Referrals": []}, staff=[{"name": "N1", "role": "", "band": "5", "wte": 0}])
    wb = load_workbook(old)
    a, r = wb["Appointments"], wb["Referrals"]
    put(r, 5, id="R2", date=datetime(2026, 3, 2))
    put(a, 5, id="A1", ref="R1", outcome="DNA")
    put(a, 7, ref="R2", date=datetime(2026, 6, 10), outcome="Attended")
    put(a, 8, id="A3", ref="R2", date=datetime(2026, 6, 12), cancel_date="=C8-5")
    own = a.max_column + 1
    a.cell(HEADER_ROW, own, "My column")
    a.cell(5, own, "typed")
    wb.save(old)
    assert main(["upgrade", str(old), str(tmp_path / "new.xlsx")]) == 0
    out = capsys.readouterr().out
    tables, staff = read_workbook(tmp_path / "new.xlsx")
    appts = tables["Appointments"]
    assert [x["id"] for x in appts] == ["A1", "", "A3"]
    assert (appts[1]["ref"], appts[1]["outcome"], appts[1]["date"]) == ("R2", "Attended", datetime(2026, 6, 10))
    assert appts[2]["cancel_date"] == ""                               # the formula had no saved value, so it is reported, not guessed
    assert staff[0]["wte"] == 0
    for text in ("rows with no Appt ID were copied, but need one: old rows 7", "no saved value, so that cell is now blank: 8", "NOT copied, because this version has no such column: My column"):
        assert text in out, text


@pytest.mark.skipif(not LO, reason="LibreOffice not installed")
def test_typed_formula_becomes_its_saved_value(tmp_path, short_tables):
    old = build_workbook(tmp_path / "old.xlsx", {"Referrals": []})
    wb = load_workbook(old)
    put(wb["Appointments"], 7, id="A3", ref="R2", date=datetime(2026, 6, 12), cancel_date="=C7-5")
    next(c for c in wb["Appointments"][7] if c.value == "=C7-5").number_format = "dd/mm/yyyy"     # as the column is in a real file
    wb.save(old)
    notes = []
    tables, _ = read_workbook(recalculate_many([old], tmp_path / "out")[0], notes)
    assert tables["Appointments"][0]["cancel_date"] == datetime(2026, 6, 7)
    assert notes == ["Appointments: formulas typed in these rows were replaced by their saved values: 7."]


def test_upgrade_stops_when_there_is_no_room(tmp_path, short_tables, capsys):
    referrals = next(t for t in load_schema()["tables"] if t["name"] == "Referrals")
    old = build_workbook(tmp_path / "old.xlsx", {"Referrals": [{"id": f"R{i}"} for i in range(60)]})
    referrals["capacity"] = 59                                         # short_tables puts it back
    with pytest.raises(SystemExit):
        main(["upgrade", str(old), str(tmp_path / "new.xlsx")])
    assert "Referrals has 60 records but room for only 59" in capsys.readouterr().err
    assert not (tmp_path / "new.xlsx").exists()


def test_text_that_starts_with_equals_never_becomes_a_formula(tmp_path, short_tables, capsys):
    """Someone else's text, such as a pasted note, must not turn into a live formula in the new file."""
    text = '=HYPERLINK("http://example.invalid","x")'
    old = build_workbook(tmp_path / "old.xlsx", {"Referrals": [{"id": "R1", "notes": text}]}, config={"lists": {"locations": ["Site A", text]}},
                         staff=[{"name": text, "role": "", "band": "5", "wte": 1}])
    assert main(["upgrade", str(old), str(tmp_path / "new.xlsx")]) == 0
    assert "formula" not in capsys.readouterr().out
    for f in ("old.xlsx", "new.xlsx"):
        found = [c for ws in load_workbook(tmp_path / f) for row in ws.iter_rows() for c in row if c.value == text]
        assert {c.parent.title for c in found} == {"Referrals", "Settings", "Lists"}, f
        assert all(c.data_type == "s" and c.quotePrefix for c in found), f
