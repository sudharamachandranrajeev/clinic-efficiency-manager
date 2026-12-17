"""Dashboard theme (clinical blue palette, Aptos type, card grid with gutters) and small drawing helpers."""
from __future__ import annotations

from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DFont, Paragraph, ParagraphProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FONT = "Aptos"            # Office default since 2024 (Excel 2024 / Microsoft 365)
DISPLAY = "Aptos Display" # large numbers and titles

# High-contrast healthcare blue palette (WCAG AA compliant).
HEAD = "003087"           # Dark Blue: header band
ACCENT = "005EB8"         # Primary Blue: primary accent, bars, links
BG = "F3F6F8"             # page (soft pale grey)
CARD = "FFFFFF"           # card surface
EDGE = "E1E6EA"           # hairline card outline
GRID = "EDF1F3"
PILL = "EEF3F8"           # filter drop-down background
TXT = "212B32"            # Charcoal Black
MUTED = "4C6272"          # Dark Grey (AA contrast on white)
ON_HEAD = "C8D8EE"        # muted text on the dark blue band
GOOD = "007F3B"           # Green
RED = "D5281B"            # Red
YEL = "FFB81C"            # Warm Yellow
GREY = "768692"           # Mid Grey
BLUE = ACCENT
SERIES = [ACCENT, YEL, "00A499", "AE2573", "330072", GREY, "41B6E6", RED]
DONUT = [ACCENT, HEAD, "00A499", "AE2573", "330072", GREY, RED, GOOD]   # all pass white-label contrast
TILES = {"green": ("EAF5EE", GOOD), "amber": ("FFF6E0", "7A5300"), "red": ("FCECEA", RED), "blue": ("EAF2FB", ACCENT)}

# ---------- card grid: 12 content columns (k = 0..11) in pairs, with a narrow gutter after each pair
CONTENT_W, GUTTER_W, MARGIN_W = 12.5, 1.8, 2.5


def col(k: int) -> int:
    """Sheet column number of content column k (0..11)."""
    return 2 + k + k // 2


LAST_COL = col(11) + 1   # right margin column


def grid(ws, last_row: int) -> None:
    """Column widths for the card grid and page background."""
    from openpyxl.utils import get_column_letter
    ws.column_dimensions["A"].width = MARGIN_W
    for c in range(2, LAST_COL + 1):
        ws.column_dimensions[get_column_letter(c)].width = GUTTER_W
    for k in range(12):
        ws.column_dimensions[get_column_letter(col(k))].width = CONTENT_W
    ws.column_dimensions[get_column_letter(LAST_COL)].width = MARGIN_W
    paint(ws, 1, 1, last_row, LAST_COL, BG)


def span_cm(k1: int, k2: int) -> float:
    """Approximate on-screen width (cm) of content columns k1..k2, gutters included, for sizing charts."""
    px = lambda w: w * 7 + 5
    total = sum(px(CONTENT_W) for _ in range(k1, k2 + 1)) + sum(px(GUTTER_W) for c in range(col(k1), col(k2)) if c not in {col(k) for k in range(12)})
    return total / 37.8


def default_font(wb) -> None:
    """Make Aptos the workbook default (empty cells, new rows, Normal style)."""
    from openpyxl.utils.indexed_list import IndexedList
    wb._fonts = IndexedList([Font(name=FONT, size=10, family=2)])
    if "Normal" in wb.named_styles:
        wb._named_styles["Normal"].font = Font(name=FONT, size=10, family=2)


def font(size=10, bold=False, color=TXT, italic=False, underline=None, name=None) -> Font:
    return Font(name=name or FONT, size=size, bold=bold, color=color, italic=italic, underline=underline)


def fill(c: str) -> PatternFill:
    return PatternFill("solid", start_color=c, end_color=c)


def paint(ws, r1, c1, r2, c2, color) -> None:
    f = fill(color)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).fill = f


def box(ws, r1, c1, r2, c2, color=CARD, edge=EDGE, accent: str | None = None) -> None:
    """Filled card with a hairline outline; optional coloured top edge."""
    paint(ws, r1, c1, r2, c2, color)
    s = Side(style="thin", color=edge)
    t = Side(style="thick", color=accent) if accent else s
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).border = Border(left=s if c == c1 else None, right=s if c == c2 else None,
                                          top=t if r == r1 else None, bottom=s if r == r2 else None)


def put(ws, r, c, value, *, c2=None, r2=None, f=None, fmt=None, h="left", v="center", wrap=False, indent=0, shrink=False):
    """Write a value, optionally merged over (r..r2, c..c2), with font/alignment."""
    cell = ws.cell(r, c, value)
    if c2 or r2:
        ws.merge_cells(start_row=r, start_column=c, end_row=r2 or r, end_column=c2 or c)
    cell.font = f or font()
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent, shrink_to_fit=shrink)
    if fmt:
        cell.number_format = fmt
    return cell


# ---------- charts ----------
def _txt(color=MUTED, size=900, bold=False) -> RichText:
    cp = CharacterProperties(sz=size, b=bold, solidFill=color, latin=DFont(typeface=FONT))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def style_chart(ch, legend: str | None = "b") -> None:
    """Make an openpyxl chart sit cleanly on a white card: no chart border, muted axes, subtle grid."""
    ch.title = None
    ch.style = 2
    ch.txPr = _txt()            # chart-wide default text: Aptos, muted
    ch.roundedCorners = False
    ch.graphical_properties = GraphicalProperties(solidFill=CARD, ln=LineProperties(noFill=True))
    if ch.plot_area is not None:
        ch.plot_area.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    if legend:
        ch.legend.position = legend
        ch.legend.txPr = _txt(TXT)
    else:
        ch.legend = None
    for ax in (getattr(ch, "x_axis", None), getattr(ch, "y_axis", None)):
        if ax is None:
            continue
        ax.delete = False
        ax.txPr = _txt()
        ax.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=GRID))
        ax.title = None
    if getattr(ch, "y_axis", None) is not None and ch.y_axis.majorGridlines is not None:
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=GRID))


def label_style(dl, color=TXT, size=900) -> None:
    dl.txPr = _txt(color, size, True)
