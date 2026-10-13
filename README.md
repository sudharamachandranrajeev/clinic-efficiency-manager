# Continence Clinic Efficiency Manager

An Excel 2024 clinic manager and statistics tracker for **community continence services in Northern Ireland**.
Use it to reduce waiting times and book more efficiently.

It tracks **referrals, the waiting list, appointments, cancellations, DNAs, discharges and staff availability**.
It turns them into a **dashboard of 24 efficiency KPIs** with red / amber / green status and 14 trend charts.
Everything runs inside Excel with ordinary formulas: **no macros, no add-ins, no internet connection**.
That means it works on locked-down HSC Trust PCs.

| | |
|---|---|
| **Blank template** | [`dist/Continence_Clinic_Manager.xlsx`](dist/Continence_Clinic_Manager.xlsx): start here for real use |
| **Demo** | [`dist/Continence_Clinic_Manager_DEMO.xlsx`](dist/Continence_Clinic_Manager_DEMO.xlsx): 2 years of fictional data to explore |
| **Requires** | Excel 2019 / 2021 / **2024** / Microsoft 365 (Windows or Mac). Also opens in LibreOffice Calc |

> **Information governance:** record a pseudonymised Patient Ref only. Never enter names, dates of birth or H&C numbers.
> Store the workbook on a Trust-approved network location. See [SECURITY.md](SECURITY.md).

---

## What's inside the workbook

| Sheet | Purpose |
|---|---|
| **Home** | Quick-start steps, navigation, colour key, headline numbers |
| **Dashboard** | Report-month and clinic selectors, 24 KPI tiles with RAG status, 14 charts, clinician activity, data-quality checks |
| **Book Next** | Prioritised booking queue: unbooked patients ordered by target date, with *Overdue* and *Due within 2 weeks* flags |
| **Referrals** | Referral tracker. Status, wait clock, target date, breach flag and wait band are calculated automatically |
| **Appointments** | Appointment tracker: outcome (Attended / DNA / Cancelled), reasons, notice given, slots refilled or lost |
| **Discharges** | Discharge tracker: reason, clinical outcome, episode length, contacts |
| **Staffing** | Weekly staff tracker: contracted hours, leave, sickness, training, admin/travel, clinics cancelled |
| **Settings** | Service name, HSC Trust, KPI targets and RAG margins, priorities and target weeks, wait bands, team |
| **Lists** | Every drop-down list (clinics, categories, reasons, and more) |
| **KPI Guide** | Definition, target and rationale for every KPI |
| **Calc** | Transparent calculation engine: every monthly figure behind the dashboard |

### KPIs on the dashboard

| Access & waiting | Flow & demand | Appointments | Workforce & outcomes |
|---|---|---|---|
| Waiting list | Referrals received | DNA rate | Staff availability |
| Average wait (weeks) | New patients seen | Patient cancellation rate | Sickness absence |
| Longest wait (weeks) | Demand : capacity | Service cancellation rate | Clinics cancelled (staffing) |
| % waiting within target | Wait of patients seen | Late cancellations | Clinical time utilisation |
| Waiting 52+ weeks | % seen within target | Slots lost | Review : New ratio |
| Clearance time (weeks) | Discharges | Booked slot utilisation | Average episode length |

Every target is editable on the **Settings** sheet. Definitions are in [docs/KPI_DEFINITIONS.md](docs/KPI_DEFINITIONS.md).

### How it improves efficiency

* **Book in the right order.** *Book Next* always shows who should get the next slot, so long waiters aren't missed.
* **See lost capacity.** DNAs, late cancellations and unfilled slots are counted, with their reasons.
* **Match capacity to demand.** Referrals vs new patients seen, the demand : capacity ratio and clearance time show early when the list will grow.
* **Plan around real staffing.** Availability, sickness and admin/travel time show how many clinical hours exist.
* **Watch the tail.** The longest wait, 52+ week waits and the wait-band chart keep the oldest referrals visible.

---

## Using the workbook (no coding needed)

1. Download `dist/Continence_Clinic_Manager.xlsx`, save it to your team's secure drive and open it in Excel.
2. Follow **Home → Quick start**: fill in Settings and Lists, then delete the three EXAMPLE rows.
3. Log referrals, appointments, discharges and weekly staffing in the tracker sheets. Type only in columns with teal headers.
4. Open **Dashboard** and pick the report month and clinic.

Full guide: [docs/USER_GUIDE.md](docs/USER_GUIDE.md).

---

## For developers

The workbook is **generated** from a single data-model file, so the Excel tracker, the CSV format and future apps stay in step.

```
schema/clinic_schema.json   ← tables, columns, formulas, drop-down lists, settings (single source of truth)
schema/kpis.json            ← KPI catalogue: definitions, units, default targets
src/clinic_manager/
    workbook/               ← Excel builder (openpyxl): one module per sheet
    sample_data.py          ← fictional data simulator for the demo and tests
    csv_io.py               ← CSV import / export (interchange format for the web app)
    verify.py               ← LibreOffice recalculation + formula-error scan
tests/                      ← schema checks + end-to-end KPI checks against a Python reference
```

```bash
python -m venv .venv && . .venv/bin/activate
pip install -e ".[dev]"
clinic-manager build                     # → dist/ template + demo
pytest                                   # needs LibreOffice for the end-to-end tests
clinic-manager export my.xlsx data/      # workbook → CSV
clinic-manager build --from-csv data/ --out new.xlsx
clinic-manager upgrade old.xlsx new.xlsx # move data into the latest template
```

Architecture and design decisions: [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). Data model: [docs/DATA_MODEL.md](docs/DATA_MODEL.md).

## Roadmap

1. **v1: Excel workbook** (this release)
2. **Personal cross-platform app:** an offline HTML app built on the same schema and CSV format. See [app/README.md](app/README.md)
3. **Open community project:** public repository, contribution workflow and versioned schema

Details: [docs/ROADMAP.md](docs/ROADMAP.md). Contributions are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md).

## Disclaimer

This is an operational management tool, not a clinical system or medical device. Default targets are local starting points, not official Department of Health NI standards. Confirm the targets that apply to your service with your Trust. The demo data is entirely fictional.

## Licence

[MIT](LICENSE)
