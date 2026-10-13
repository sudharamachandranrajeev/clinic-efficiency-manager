"""Recalculate a workbook with LibreOffice (headless) and scan it for formula errors.

Used by the tests and CI so every release is checked end to end:
    python -m clinic_manager.verify dist/Continence_Clinic_Manager_DEMO.xlsx
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")


def recalculate(path: str | Path, out_dir: str | Path) -> Path:
    """Open in LibreOffice and save a copy with computed values. Returns the new path."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) is required for recalculation")
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run([soffice, f"-env:UserInstallation=file://{profile}", "--headless", "--calc",
                        "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out_dir), str(path)],
                       check=True, capture_output=True, timeout=900)
    return out_dir / Path(path).name


def scan_errors(path: str | Path, skip_sheets: tuple[str, ...] = ()) -> dict[str, list[str]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    found: dict[str, list[str]] = {}
    for ws in wb.worksheets:
        if ws.title in skip_sheets:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERRORS:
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
