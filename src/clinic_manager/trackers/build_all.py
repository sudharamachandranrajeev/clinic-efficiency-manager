"""Build every tracker: blank templates, fictional DEMO files, the All-in-One Service Impact workbook,
and the single Clinic Service Tracker (every tracker in one file).

The DEMO All-in-One is fed the same way a user would feed it: each demo tracker is recalculated, its Feed sheet
values are read back, and those values are loaded into the matching 'Feed ...' sheet.
"""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

from . import demo as D
from .engine import FIRST_ROW, build_tracker
from .impact import FEED_ROWS, build_impact
from .safety import scan
from .single import FILE as SINGLE_FILE, build_single
from .specs import SPECS


def read_feed_values(path: Path) -> list[list]:
    ws = load_workbook(path, data_only=True)["Feed"]
    rows = []
    for r in range(FIRST_ROW, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if isinstance(vals[0], datetime):
            vals[0] = vals[0].date()
        if vals[0] and any(v not in (None, "") for v in vals[1:]):
            rows.append(vals)
    return rows[:FEED_ROWS]


def build_all(out_dir: str | Path, today: date | None = None, *, with_demo_impact: bool = True) -> list[Path]:
    out = Path(out_dir)
    made: list[Path] = []
    for spec in SPECS.values():
        made.append(build_tracker(spec, out / f"{spec['file']}.xlsx"))
    made.append(build_impact(out / "Service_Impact_Tracker.xlsx"))
    made.append(build_single(out / f"{SINGLE_FILE}.xlsx"))

    data = D.generate(today)
    months = D.month_starts(today)
    made.append(build_single(out / "demo" / f"{SINGLE_FILE}_DEMO.xlsx", data, D.service_feed(today),
                             report_month=months[-1], demo=True))
    demo_files = {}
    for key, spec in SPECS.items():
        demo_files[key] = build_tracker(spec, out / "demo" / f"{spec['file']}_DEMO.xlsx", data[key], year=months[-1].year)
        made.append(demo_files[key])

    if with_demo_impact:
        from ..verify import recalculate_many
        feeds = {"service": D.service_feed(today)}
        keys = list(demo_files)
        done = recalculate_many([demo_files[k] for k in keys], out / ".recalc")   # one LibreOffice run for all five
        for key, path in zip(keys, done):
            feeds[key] = read_feed_values(path)
        made.append(build_impact(out / "demo" / "Service_Impact_Tracker_DEMO.xlsx", feeds, demo=True,
                                 start=months[0], baseline=(months[0], months[2]), current=(months[-3], months[-1]),
                                 cost_per_slot=65, mins_per_issue=10))
    bad = {p.name: scan(p) for p in made if scan(p)}
    if bad:
        raise RuntimeError(f"safety scan failed: {bad}")
    return made
