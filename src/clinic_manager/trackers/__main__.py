"""python -m clinic_manager.trackers build | migrate KEY OLD NEW | single NEW [OLD...] | check FILE..."""
from __future__ import annotations

import argparse
from pathlib import Path

from ..schema import ROOT
from . import safety, single
from .build_all import build_all
from .engine import build_tracker, read_rows
from .specs import SPECS


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="clinic_manager.trackers", description=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("build", help="blank templates, DEMO files and the All-in-One impact tracker")
    b.add_argument("--out", type=Path, default=ROOT / "dist" / "trackers")
    b.add_argument("--no-demo-impact", action="store_true", help="skip the recalculation that feeds the demo impact file")
    m = sub.add_parser("migrate", help="move data from an old tracker file into a freshly built one (matched by column header)")
    m.add_argument("key", choices=sorted(SPECS))
    m.add_argument("old", type=Path)
    m.add_argument("new", type=Path)
    s = sub.add_parser("single", help="build the single workbook (every tracker in one file), filled from any old tracker files given")
    s.add_argument("new", type=Path)
    s.add_argument("old", nargs="*", type=Path, help="separate tracker files, a Service Impact file, or an older single workbook")
    s.add_argument("--force", action="store_true", help="overwrite NEW if it already exists")
    c = sub.add_parser("check", help="safety scan: no macros, scripts, external links, embedded objects or personal metadata")
    c.add_argument("files", nargs="+", type=Path)
    a = ap.parse_args(argv)
    if a.cmd == "single":
        if any(a.new.resolve() == o.resolve() for o in a.old):
            ap.error("NEW must be a different file from every OLD file")
        if a.new.exists() and not a.force:
            ap.error(f"{a.new} already exists; choose a new name or add --force")
        data, service = single.gather(a.old)
        kept = next((k for k in map(single.read_kept, a.old) if k), {})
        print("built", single.build_single(a.new, data, service, kept=kept))
        if kept:
            print("Settings, drop-down lists, suggested actions and restart dates were carried over"
                  + (", except or changed as noted here:" if kept["notes"] else "."))
            for note in kept["notes"]:
                print("  -", note)
        elif a.old:
            print("Note: targets and edited drop-down lists are not carried over. Re-check the Settings sheet.")
        return 0
    if a.cmd == "build":
        for p in build_all(a.out, with_demo_impact=not a.no_demo_impact):
            print("built", p)
        print("safety scan: all files clean")
    elif a.cmd == "migrate":
        print("built", build_tracker(SPECS[a.key], a.new, read_rows(a.old, SPECS[a.key])))
        print("Note: targets and edited drop-down lists are not carried over. Re-check the Settings sheet.")
    else:
        return safety.main([str(f) for f in a.files])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
