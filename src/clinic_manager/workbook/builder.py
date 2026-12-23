"""Assemble the full workbook from the schema and (optionally) a dataset."""
from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils.indexed_list import IndexedList

from .. import __version__
from ..schema import load_schema
from . import styles as S
from .action_list import build_action_list
from .control import build_control_chart
from .dashboard import build_dashboard
from .data_sheets import build_data_sheet, check_room, register_names
from .metrics import build_calc
from .other_sheets import build_book_next, build_home, build_kpi_guide
from .settings_sheet import apply_config, build_lists, build_settings

SHEET_ORDER = ["Home", "Dashboard", "Control Chart", "Book Next", "Action List", "Referrals", "Appointments", "Discharges", "Staffing",
               "Settings", "Lists", "KPI Guide", "Calc", "Chart Data"]

TEMPLATE_STAFF = [{"name": "Example Clinician (replace me)", "role": "Senior Clinic Specialist", "band": "7", "wte": 1.0}]


def template_examples(today: date | None = None) -> dict[str, list[dict]]:
    """One EXAMPLE row per tracker for the blank template (users delete them)."""
    from datetime import timedelta
    today = today or date.today()
    schema = load_schema()
    lists = {k: v["values"] for k, v in schema["lists"].items()}
    monday = today - timedelta(days=today.weekday())
    ref = today - timedelta(days=14)
    name = TEMPLATE_STAFF[0]["name"]
    return {
        "Referrals": [{"id": "EXAMPLE-001", "patient": "P-EXAMPLE", "date": ref, "source": "GP", "category": lists["categories"][0],
                       "priority": schema["priorities"][-1]["name"], "location": lists["locations"][0], "age_band": "65-79",
                       "notes": "EXAMPLE: delete this row", "registered": ref, "triaged": ref + timedelta(days=1), "triage_result": "Accept",
                       "told": ref + timedelta(days=1)}],
        "Appointments": [{"id": "APT-EXAMPLE", "ref": "EXAMPLE-001", "date": today + timedelta(days=14), "location": lists["locations"][0],
                          "clinician": name, "type": "New", "mode": "Clinic", "mins": 90, "outcome": "Booked",
                          "notes": "EXAMPLE: delete this row"}],
        "Discharges": [],
        "Staffing": [{"week": monday, "staff": name, "contracted": 37.5, "annual_leave": 0, "sickness": 0, "training": 3.75,
                      "other_absence": 0, "non_clinical": 12, "clinics_cancelled": 0, "notes": "EXAMPLE: delete this row"}],
    }


def _financial_year_start(today: date) -> date:
    return date(today.year if today.month >= 4 else today.year - 1, 4, 1)


def build_workbook(out_path: str | Path, tables: dict[str, list[dict]] | None = None, *, staff: list[dict] | None = None,
                   report_month: date | None = None, start_month: date | None = None, demo: bool = False,
                   only_visible: list[str] | None = None, clinic_filter: str = "All", config: dict | None = None) -> Path:
    """Build the workbook.

    tables: {"Referrals": [...], "Appointments": [...], ...} rows keyed by schema column keys (input columns).
            None -> empty template.
    report_month: first day of the month the dashboard opens on (None -> previous month via formula).
    config: Settings and Lists values to use instead of the defaults (see settings_sheet.apply_config).
    only_visible: hide every other sheet (used to render previews / PDFs of single sheets).
    """
    schema = load_schema()
    tables = tables or {}
    for t in schema["tables"]:
        check_room(t, tables.get(t["name"], []))
    staff = staff or (schema["staff"] if tables else TEMPLATE_STAFF)
    if start_month is None:
        dates = [r["date"] for r in tables.get("Referrals", []) if r.get("date")]
        start_month = min(dates).replace(day=1) if dates else _financial_year_start(date.today())

    wb = Workbook()
    wb._fonts = IndexedList([Font(name=S.FONT, size=10, family=2)])  # workbook default font
    wb.remove(wb.active)

    for t in schema["tables"]:
        register_names(wb, t)
    build_settings(wb, staff, start_month)
    build_lists(wb)
    apply_config(wb, config or {})
    for t in schema["tables"]:
        build_data_sheet(wb, t, tables.get(t["name"], []))
    pos = build_calc(wb, len(staff))
    build_dashboard(wb, wb["Calc"], pos, report_month)
    wb["Dashboard"]["U3"] = clinic_filter
    build_control_chart(wb)
    build_book_next(wb)
    build_action_list(wb)
    build_home(wb, demo)
    build_kpi_guide(wb)

    wb._sheets = [wb[n] for n in SHEET_ORDER]
    for ws in wb.worksheets:  # print: landscape, fit all columns on one page width
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        if ws.title == "Control Chart":      # one page, so the chart is never cut in two
            ws.page_setup.orientation, ws.page_setup.fitToHeight = "portrait", 1
        ws.print_title_rows = "4:4" if ws.title in ("Referrals", "Appointments", "Discharges", "Staffing") else None
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Home"
    if only_visible:
        wb.active = SHEET_ORDER.index(only_visible[0])
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws.title == only_visible[0]
            if ws.title not in only_visible:
                ws.sheet_state = "hidden"
    wb.properties.title = "Clinic Efficiency Manager"
    wb.properties.subject = "Clinic waiting list and efficiency tracker"
    wb.properties.creator = "clinic-efficiency-manager"
    wb.properties.version = __version__
    wb.calculation.fullCalcOnLoad = True

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
