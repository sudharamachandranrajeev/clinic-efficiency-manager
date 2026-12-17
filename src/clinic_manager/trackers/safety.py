"""Safety scan for generated workbooks: plain .xlsx, nothing that can execute or phone home.

Fails if a file contains macros/VBA, ActiveX, OLE/embedded objects, external links, data connections,
query tables, web URLs, external relationships, or personal document properties.
    python -m clinic_manager.trackers.safety dist/trackers/*.xlsx
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

BAD_PARTS = re.compile(r"(vbaProject|macrosheets|activeX|externalLinks|connections\.xml|queryTables|embeddings|oleObject|"
                       r"customXml|printerSettings|\.bin$|\.exe$|\.js$|\.vbs$)", re.I)
BAD_TYPES = ("macroEnabled", "vbaProject", "activeX", "oleObject", "externalLink", "connections")
URL = re.compile(rb"(?:https?|ftp|file|javascript|vbscript|mailto):[^\"'<>\s]*", re.I)
# XML namespace identifiers every Office file carries. They are labels, not links.
NAMESPACES = (b"http://schemas.openxmlformats.org/", b"http://schemas.microsoft.com/", b"http://www.w3.org/",
              b"http://purl.org/", b"http://schemas.openxmlformats.org")
ALLOWED_CREATOR = {"clinic-efficiency-manager", "openpyxl"}


def scan(path: str | Path) -> list[str]:
    path = Path(path)
    problems: list[str] = []
    if path.suffix.lower() != ".xlsx":
        problems.append("not a plain .xlsx file")
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if BAD_PARTS.search(name):
                problems.append(f"forbidden part: {name}")
            data = z.read(name)
            if name == "[Content_Types].xml" and any(t.encode() in data for t in BAD_TYPES):
                problems.append("content types declare macro/object/external parts")
            if name.endswith(".rels") and b'TargetMode="External"' in data:
                problems.append(f"external relationship in {name}")
            if name.endswith((".xml", ".rels", ".vml")):
                hits = [u for u in URL.findall(data) if not u.lower().startswith(tuple(n.lower() for n in NAMESPACES))]
                if hits:
                    problems.append(f"URL or script scheme found in {name}: {hits[0][:60].decode(errors='replace')}")
            if name == "docProps/core.xml":
                m = re.search(rb"<dc:creator>(.*?)</dc:creator>", data)
                lm = re.search(rb"<cp:lastModifiedBy>(.*?)</cp:lastModifiedBy>", data)
                if m and m.group(1).decode() not in ALLOWED_CREATOR:
                    problems.append("personal name in document properties (creator)")
                if lm and lm.group(1).decode() not in ALLOWED_CREATOR:
                    problems.append("personal name in document properties (lastModifiedBy)")
            if name == "xl/workbook.xml" and re.search(rb"<definedName[^>]*>[^<]*\[\d+\]", data):
                problems.append("defined name points at another workbook")
    return problems


def main(argv: list[str] | None = None) -> int:
    files = [Path(a) for a in (argv if argv is not None else sys.argv[1:])]
    bad = 0
    for f in files:
        probs = scan(f)
        print(("FAIL " if probs else "ok   ") + f.name)
        for p in probs:
            print("     -", p)
        bad += bool(probs)
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
