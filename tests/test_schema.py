"""Static checks on the shared data model - fast, no LibreOffice needed."""
import re

from clinic_manager.schema import load_kpis, load_schema
from clinic_manager.workbook.metrics import CLOCK_COLS, METRICS

NAME_RE = re.compile(r"\b([a-z]+_[a-z_0-9]+)\b")


def all_names():
    s = load_schema()
    names = {f"{t['prefix']}_{c['key']}" for t in s["tables"] for c in t["columns"]}
    names |= {f"set_{x['key']}" for x in s["settings"]}
    names |= {f"list_{k}" for k in s["lists"]} | {f"lst_{k}" for k in s["lists"]}
    names |= {"prio_name", "prio_weeks", "band_min", "band_label", "staff_name", "staff_role", "list_staff", "list_priorities",
              "sel_month", "sel_loc", "sel_crit", "calc_asat", "calc_prev", "rule_ni", "rule_therapy", "book_loc", "book_crit", "rule_act", "act_loc", "act_crit", "act_sel", "act_bad", "hol_ok", "bank_holidays", "lim_timers_from", "list_months", "list_loc_filter"}
    names |= {f"lim_{x['key']}" for x in s["settings"] if x.get("blank_ok")}
    for k in load_kpis():
        names |= {f"tgt_{k['id']}", f"amb_{k['id']}", f"dir_{k['id']}"}
    return names


def test_keys_unique_and_placeholders_resolve():
    for t in load_schema()["tables"]:
        keys = [c["key"] for c in t["columns"]]
        assert len(keys) == len(set(keys)), t["name"]
        for c in t["columns"]:
            for ref in re.findall(r"\{(\w+)\}", c.get("formula", "")):
                assert ref in keys, f"{t['name']}.{c['key']} references unknown column {ref}"


def test_named_ranges_used_in_formulas_exist():
    names = all_names()
    formulas = [c.get("formula", "") for t in load_schema()["tables"] for c in t["columns"]] + [m[3] for m in METRICS] + [n for pair in CLOCK_COLS.values() for n in pair]
    for f in formulas:
        f = re.sub(r"\{(m:)?\w+\}", "", re.sub(r'"[^"]*"', "", f))  # drop literals and {placeholders}
        for n in NAME_RE.findall(f):
            assert n in names, f"unknown name {n} in {f}"


def test_list_references_exist():
    s = load_schema()
    for t in s["tables"]:
        for c in t["columns"]:
            if c["type"] == "list":
                assert c["list"] in s["lists"] or c["list"] in ("staff", "priorities"), c


def test_kpis_have_metrics_and_valid_directions():
    metric_keys = {m[0] for m in METRICS}
    ids = [k["id"] for k in load_kpis()]
    assert len(ids) == len(set(ids))
    for k in load_kpis():
        assert k.get("metric", k["id"]) in metric_keys, k["id"]
        assert k["direction"] in ("higher", "lower", "info")
        assert (k["target"] is None) == (k["direction"] == "info"), k["id"]
    # dashboard lays tiles out in rows of 6 per group
    groups = {}
    for k in load_kpis():
        groups[k["group"]] = groups.get(k["group"], 0) + 1
    assert all(n <= 6 for n in groups.values())


def test_generated_docs_are_up_to_date():
    from clinic_manager.docgen import data_model_md, kpi_md
    from clinic_manager.schema import ROOT
    assert (ROOT / "docs" / "DATA_MODEL.md").read_text(encoding="utf-8") == data_model_md(), "run: clinic-manager docs"
    assert (ROOT / "docs" / "KPI_DEFINITIONS.md").read_text(encoding="utf-8") == kpi_md(), "run: clinic-manager docs"
