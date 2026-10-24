"""Render README screenshots of a workbook's sheets with headless LibreOffice.

Run with a Python that has LibreOffice's `uno` module (the system python3 on most Linux distros):

    .venv/bin/clinic-manager build                       # fresh dist/ demo from the current code
    /usr/bin/python3 tools/screenshots.py dist/Continence_Clinic_Manager_DEMO.xlsx docs/screenshots

The workbook is recalculated and exported to PDF with one page per sheet; the chosen sheets are rasterised with pdftoppm to <out>/<sheet-name>.png (full sheet; crop for the README as needed). The demo data is entirely fictional.
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue

# sheet -> (file name, dpi, top-left crop as (width, height) in pixels, or None for the whole sheet)
SHEETS = {
    "Home": ("home", 110, None),
    "Dashboard": ("dashboard-full", 110, None),
    "Book Next": ("book-next", 110, (1296, 985)),
    "Referrals": ("referrals", 440, (1436, 900)),  # a very wide sheet: render large and keep the top-left corner
}
# README crops of the full dashboard: (file name, top, height) in pixels at 110 dpi
DASHBOARD_CROPS = [("dashboard", 0, 880), ("dashboard-trends", 880, 1545)]


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def connect(port: int):
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            return resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
        except Exception:
            time.sleep(0.5)
    raise RuntimeError("LibreOffice did not start")


def main(xlsx: str, out: str, port: int = 2399) -> int:
    out_dir = Path(out).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        soffice = subprocess.Popen([shutil.which("soffice") or "soffice", f"-env:UserInstallation=file://{tmp}/profile",
                                    "--headless", "--invisible", "--norestore",
                                    f"--accept=socket,host=127.0.0.1,port={port};urp;"])
        try:
            ctx = connect(port)
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(Path(xlsx).resolve())), "_blank", 0,
                                               (prop("Hidden", True),))
            doc.calculateAll()
            names = doc.Sheets.ElementNames
            # SinglePageSheets: one page per sheet, in sheet order, with no print page breaks through the charts.
            pdf = Path(tmp) / "workbook.pdf"
            data = uno.Any("[]com.sun.star.beans.PropertyValue", (prop("SinglePageSheets", True),))
            doc.storeToURL(uno.systemPathToFileUrl(str(pdf)), (prop("FilterName", "calc_pdf_Export"),
                                                               prop("FilterData", data)))
            for name, (slug, dpi, size) in SHEETS.items():
                page = str(names.index(name) + 1)
                crop = ["-x", "0", "-y", "0", "-W", str(size[0]), "-H", str(size[1])] if size else []
                subprocess.run(["pdftoppm", "-png", "-r", str(dpi), "-f", page, "-l", page, *crop, "-singlefile",
                                str(pdf), str(out_dir / slug)], check=True)
                print("wrote", out_dir / f"{slug}.png")
            for slug, top, height in DASHBOARD_CROPS:
                subprocess.run(["magick", str(out_dir / "dashboard-full.png"), "-crop", f"x{height}+0+{top}", "+repage",
                                str(out_dir / f"{slug}.png")], check=True)
                print("wrote", out_dir / f"{slug}.png")
            doc.close(True)
        finally:
            try:
                desktop.terminate()
            except Exception:
                pass
            soffice.wait(timeout=30)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(*sys.argv[1:3]))
