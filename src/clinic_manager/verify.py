"""Recalculate a workbook with LibreOffice (headless) and scan it for formula errors.

Used by the tests and CI so every release is checked end to end:
    python -m clinic_manager.verify dist/Clinic_Efficiency_Manager_DEMO.xlsx
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
NA_ON_PURPOSE = ("Chart Data",)   # sheets where #N/A means "no data, draw no point"


def recalculate_many(paths: list, out_dir: str | Path) -> list[Path]:
    """Open every file in ONE LibreOffice run and save copies with computed values.

    One run matters: on a PC whose default printer is an offline network printer, Windows shows a
    'Waiting for printer connection' prompt each time LibreOffice starts. Click Cancel; the job carries on.
    """
    local = Path(__file__).resolve().parents[2] / "tools" / "libreoffice" / "program" / "soffice.exe"
    soffice = str(local) if local.exists() else (shutil.which("soffice") or shutil.which("libreoffice"))
    if not soffice:
        raise RuntimeError("LibreOffice is required: unpack a portable copy into tools/libreoffice")
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    prof_root = out_dir / ".lo-profile"   # keep LibreOffice scratch inside the project, never in system temp
    prof_root.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=prof_root) as profile:
        subprocess.run([soffice, f"-env:UserInstallation={Path(profile).as_uri()}", "--headless", "--calc",
                        "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out_dir),
                        *[str(Path(p).resolve()) for p in paths]],
                       check=True, capture_output=True, timeout=3600)
    return [out_dir / Path(p).name for p in paths]


def recalculate(path: str | Path, out_dir: str | Path) -> Path:
    """Single-file convenience wrapper around recalculate_many."""
    return recalculate_many([path], out_dir)[0]


def scan_errors(path: str | Path, skip_sheets: tuple[str, ...] = ()) -> dict[str, list[str]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    found: dict[str, list[str]] = {}
    for ws in wb.worksheets:
        if ws.title in skip_sheets:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERRORS and not (c.value == "#N/A" and ws.title in NA_ON_PURPOSE):
                    found.setdefault(c.value, []).append(f"{ws.title}!{c.coordinate}")
    wb.close()
    return found


def main(argv: list[str]) -> int:
    rc = 0
    for p in argv:
        with tempfile.TemporaryDirectory() as tmp:
            out = recalculate(p, tmp)
            errs = scan_errors(out)
        total = sum(len(v) for v in errs.values())
        print(f"{p}: {total} formula errors")
        for k, v in errs.items():
            print(f"  {k}: {len(v)} e.g. {', '.join(v[:5])}")
        rc |= bool(total)
    return rc


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
