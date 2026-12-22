import csv

from clinic_manager.csv_io import read_csv, write_csv
from clinic_manager.sample_data import generate


def test_sample_data_is_deterministic_and_consistent():
    a, b = generate(), generate()
    assert a.referrals == b.referrals and a.appointments == b.appointments
    ref_ids = {r["id"] for r in a.referrals}
    assert len(ref_ids) == len(a.referrals)
    assert all(x["ref"] in ref_ids for x in a.appointments)
    assert all(x["ref"] in ref_ids for x in a.discharges)
    ref_date = {r["id"]: r["date"] for r in a.referrals}
    assert all(d["date"] >= ref_date[d["ref"]] for d in a.discharges)


def test_csv_round_trip(tmp_path):
    ds = generate()
    write_csv(ds.tables(), tmp_path)
    back = read_csv(tmp_path)
    for name, rows in ds.tables().items():
        assert len(back[name]) == len(rows)
        for orig, new in zip(rows, back[name]):
            for k, v in orig.items():
                assert new[k] == v or (v in ("", None) and new[k] == ""), (name, k, v, new[k])


def test_exported_text_cannot_run_as_a_formula(tmp_path):
    """Excel runs CSV text that starts with = + - or @. Export guards it, and reading it back gives the same text."""
    notes = ["=1+1", "+44 seen", "- see letter", "@home", "\t=1", "'=quoted", "'plain", "ordinary = text", ""]
    write_csv({"Referrals": [{"id": f"R{i}", "notes": n} for i, n in enumerate(notes)]}, tmp_path)
    with (tmp_path / "referrals.csv").open(newline="", encoding="utf-8") as f:
        raw = [r["notes"] for r in csv.DictReader(f)]
    assert not [r for r in raw if r[:1] in ("=", "+", "-", "@", "\t")]
    assert [r["notes"] for r in read_csv(tmp_path)["Referrals"]] == notes
