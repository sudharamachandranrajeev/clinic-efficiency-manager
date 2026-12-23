"""Stop the clock in a built workbook, so answers worked out by hand for one day stay right for ever."""
import zipfile
from datetime import date
from pathlib import Path


def stop_clock(path: Path, day: date) -> Path:
    """Replace TODAY() with one fixed date in every sheet. Nothing else in the formulas changes."""
    tmp = Path(path).with_suffix(".tmp")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for item in src.infolist():
            data = src.read(item)
            if item.filename.startswith("xl/worksheets/sheet"):
                data = data.replace(b"TODAY()", f"DATE({day.year},{day.month},{day.day})".encode())
            out.writestr(item, data)
    tmp.replace(path)
    return Path(path)
