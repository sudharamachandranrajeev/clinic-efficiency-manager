"""Load the shared data model (schema/clinic_schema.json) and KPI catalogue (schema/kpis.json)."""
from __future__ import annotations

import json
from functools import lru_cache
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SCHEMA_DIR = ROOT / "schema"


@lru_cache(maxsize=None)
def load_schema() -> dict:
    return json.loads((SCHEMA_DIR / "clinic_schema.json").read_text(encoding="utf-8"))


@lru_cache(maxsize=None)
def load_kpis() -> list[dict]:
    return json.loads((SCHEMA_DIR / "kpis.json").read_text(encoding="utf-8"))["kpis"]


def table(name: str) -> dict:
    for t in load_schema()["tables"]:
        if t["name"] == name:
            return t
    raise KeyError(name)


def input_columns(t: dict) -> list[dict]:
    return [c for c in t["columns"] if not c.get("calc")]
