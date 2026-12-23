<h1 align="center">
  <br>
  <a href="https://github.com/sudharamachandranrajeev/clinic-efficiency-manager"><img src="docs/logo.svg" alt="Clinic Efficiency Manager" width="120"></a>
  <br>
  Clinic Efficiency Manager
  <br>
</h1>

<h4 align="center">An Excel 2024 clinic manager and statistics tracker for outpatient clinics: reduce waiting times and book more efficiently.</h4>

<p align="center">
  <img src="https://img.shields.io/badge/version-1.0.0-1C6E7D" alt="Version 1.0.0">
  <img src="https://img.shields.io/badge/Excel-2019%20%7C%202021%20%7C%202024%20%7C%20365-217346?logo=microsoftexcel&logoColor=white" alt="Excel">
  <img src="https://img.shields.io/badge/macros-none-1F3A5F" alt="No macros">
  <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/license-MIT-1C6E7D" alt="MIT licence">
</p>

<p align="center">
  <a href="#key-features">Key Features</a> •
  <a href="#how-to-use">How To Use</a> •
  <a href="#download">Download</a> •
  <a href="#credits">Credits</a> •
  <a href="#related">Related</a> •
  <a href="#license">License</a>
</p>

It tracks **referrals, the waiting list, appointments, cancellations, DNAs, discharges and staff availability**, and
turns them into a **dashboard of 36 efficiency KPIs** with red / amber / green status and 14 trend charts. Everything
runs inside Excel with ordinary formulas: **no macros, no add-ins, no internet connection**. That means it works on
locked-down healthcare PCs.

> **Information governance:** record a pseudonymised Patient Ref only. Never enter names, dates of birth or national health ID numbers.
> Store the workbook on an organisation-approved secure network location. See [SECURITY.md](SECURITY.md).

## Key Features

* **36 KPIs, red / amber / green** – access and waiting, Northern Ireland waits, flow and demand, appointments, workforce and outcomes, reviews and referral timers, each against an editable target.
* **14 trend charts** – 12 months of waiting list, demand vs activity, waiting times, DNAs and cancellations, staff hours and more.
* **Report-month and clinic / locality filters** – pick a month and a clinic and every tile and chart updates.
* **Northern Ireland waiting rules** – the waiting clock moves when a patient cancels or misses a first visit, as the access protocol sets out. The wait from the original referral stays visible. One setting turns it off.
* **Book Next** – a booking queue of unbooked patients: highest priority first, then longest wait, with *Overdue* and *Due within 2 weeks* flags.
* **Action List** – patients who need something done today, most serious first: overdue reviews, no next step, late triage or letters, missing updates and list checks. One setting turns it off.
* **Trackers that calculate themselves** – status, wait clock, target date, breach flag and wait band are worked out on the Referrals sheet.
* **Lost capacity made visible** – DNAs, late cancellations and unfilled slots are counted, with their reasons.
* **Real staffing** – weekly contracted hours, leave, sickness, training, admin/travel and clinics cancelled.
* **Clinician activity and data-quality checks** on the dashboard.
* **Transparent** – a KPI Guide sheet with every definition, and a Calc sheet showing every monthly figure behind the dashboard.
* **No macros, no add-ins, offline** – also opens in LibreOffice Calc.
* **Generated from one data model** – the workbook, CSV format and future apps stay in step; CSV import/export and an `upgrade` command that keeps your data, Settings and Lists.

<details>
<summary><b>What's inside the workbook</b></summary>

| Sheet | Purpose |
|---|---|
| **Home** | Quick-start steps, navigation, colour key, headline numbers |
| **Dashboard** | Report-month and clinic selectors, 42 KPI tiles with RAG status, 14 charts, clinician activity, data-quality checks |
| **Control Chart** | Has one measure really changed, or is it moving as usual? Average, usual range and target over 24 months, with the answer in words |
| **Book Next** | Booking queue of unbooked patients: highest priority first, then longest wait, with *Overdue* and *Due within 2 weeks* flags |
| **Action List** | One line per patient who needs something done, with counts for each kind of problem and filters for clinic and problem |
| **Referrals** | Referral tracker. Status, current clock date and why it moved, target date, breach flag and wait band are calculated automatically |
| **Appointments** | Appointment tracker: outcome (Attended / DNA / Cancelled), reasons, notice given, slots refilled or lost |
| **Discharges** | Discharge tracker: reason, clinical outcome, episode length, contacts |
| **Staffing** | Weekly staff tracker: contracted hours, leave, sickness, training, admin/travel, clinics cancelled |
| **Settings** | Service name, Organisation, waiting rules, service type, Action List limits, bank holidays, KPI targets and RAG margins, priorities and target weeks, wait bands, team |
| **Lists** | Every drop-down list (clinics, categories, reasons, and more) |
| **KPI Guide** | Definition, target and rationale for every KPI |
| **Calc** | Transparent calculation engine: every monthly figure behind the dashboard |
| **Chart Data** | Copy of the monthly figures that feeds the line charts. `#N/A` there means no data |

</details>

<details>
<summary><b>KPIs on the dashboard</b></summary>

| Access & waiting | Flow & demand | Appointments | Workforce & outcomes |
|---|---|---|---|
| Waiting list | Referrals received | DNA rate | Staff availability |
| Average wait (weeks) | New patients seen | Patient cancellation rate | Sickness absence |
| Longest wait (weeks) | Demand : activity | Service cancellation rate | Clinics cancelled (staffing) |
| % waiting within target | Wait of patients seen | Late cancellations | Clinical time utilisation |
| Waiting 52+ weeks | % seen within target | Slots lost | Review : New ratio |
| Clearance time (weeks) | Discharges | Booked slot utilisation | Average episode length |

**Northern Ireland waits & missed visits:** missed new patients, missed reviews, waiting 9 weeks or less, 52+ weeks from referral,
average wait from referral, patients with a moved clock.

**Reviews, next steps & referral timers:** reviews overdue, longest overdue review, seen with no next step, 6 months+ with no update,
triaged in 3 working days, patient told in 1 working day.

**Typical & longest waits:** the median wait and the wait that 95 in 100 patients fall within, for patients still waiting, patients seen,
and from the original referral.

Every target is editable on the **Settings** sheet. Definitions are in [docs/KPI_DEFINITIONS.md](docs/KPI_DEFINITIONS.md).

</details>

### How it improves efficiency

* **Book in the right order.** *Book Next* always shows who should get the next slot, so long waiters aren't missed.
* **Follow up everyone.** The *Action List* finds patients who are past their review date, have no next step recorded, or have a record that needs correcting.
* **See lost capacity.** DNAs, late cancellations and unfilled slots are counted, with their reasons.
* **Match capacity to demand.** Referrals vs new patients seen, the demand : activity ratio and clearance time show early when the list will grow.
* **Plan around real staffing.** Availability, sickness and admin/travel time show how many clinical hours exist.
* **Tell real change from chance.** The *Control Chart* says in words whether a figure has really changed, so you act on what matters.
* **Watch the tail.** The longest wait, the wait 95 in 100 patients fall within, 52+ week waits and the wait-band chart keep the oldest referrals visible.

## How To Use

### Using the workbook (no coding needed)

1. Download `dist/Clinic_Efficiency_Manager.xlsx`, save it to your team's secure drive and open it in Excel.
2. Follow **Home → Quick start**: fill in Settings and Lists, then delete the three EXAMPLE rows.
3. Log referrals, appointments, discharges and weekly staffing in the tracker sheets. Type only in columns with teal headers.
4. Open **Dashboard** and pick the report month and clinic.

Full guide: [docs/USER_GUIDE.md](docs/USER_GUIDE.md).

### One tracker for everything: Clinic Service Tracker

`dist/trackers/Clinic_Service_Tracker.xlsx` puts every day-to-day log in one file: discharges, workqueue duplicates,
patient requests, incomplete messages, cancellations and the reserve list. You type core figures (waiting list, average
wait, DNA rate and so on) once a month on **Service Figures**. There is no copying between files.

* **Overview**: one card per area (▲ really got better, ▼ really got worse). It also shows the clearest changes, and
  **Areas to improve**, with a suggested action for each.
* **Real change or chance**: every measure is checked with control chart rules (NHS England, *Making Data Count*), so normal ups
  and downs are not called better or worse. It needs 15 months. Settings can switch back to comparing two periods.
* **Forecasts**: up to 6 months ahead, with a shaded range that should hold the real figure about 8 times in 10.
* **Trends**: one headline chart per area, each with its forecast.
* **Your choices at the top**: which month to report up to, how many months to compare, and how far ahead to forecast.

> [!NOTE]
> A forecast is a guide, not a promise. It needs at least 6 months of figures and cannot know about changes you plan or a busy season.

Already using the separate tracker files? Whoever builds the tool can merge them into one new file. The new file name
comes first, then the old files:

```bash
python -m clinic_manager.trackers single Clinic_Service_Tracker.xlsx Discharge_Tracker.xlsx Workqueue_Tracker.xlsx ...
```

The command also accepts a Service Impact file (for the core figures) or an older copy of the single workbook. It
refuses to overwrite an existing file and refuses two files for the same tracker. From an older copy of the single
workbook, settings, drop-down lists, suggested actions and restart dates are kept too, and it lists anything it could not
copy. From the separate files only the records are copied, so check **Settings** afterwards.

### Building it from source

The workbook is **generated** from a single data-model file. To build it you'll need [Git](https://git-scm.com),
[Python](https://www.python.org) 3.10+ and, for the end-to-end tests, [LibreOffice](https://www.libreoffice.org):

```bash
# Clone this repository
$ git clone https://github.com/sudharamachandranrajeev/clinic-efficiency-manager

# Go into the repository
$ cd clinic-efficiency-manager

# Create a virtual environment and install
$ python -m venv .venv && . .venv/bin/activate
$ pip install -e ".[dev]"

# Build the blank template and the demo into dist/
$ clinic-manager build
```

```bash
pytest                                   # needs LibreOffice for the end-to-end tests
clinic-manager export my.xlsx data/      # workbook → CSV
clinic-manager build --from-csv data/ --out new.xlsx
clinic-manager upgrade old.xlsx new.xlsx # latest template with your data, Settings and Lists
python -m clinic_manager.verify dist/*.xlsx   # recalculate in LibreOffice and scan for formula errors

# README screenshots (system python3 with LibreOffice's uno module, plus pdftoppm and ImageMagick)
/usr/bin/python3 tools/screenshots.py dist/Clinic_Efficiency_Manager_DEMO.xlsx docs/screenshots
```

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

Architecture and design decisions: [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). Data model:
[docs/DATA_MODEL.md](docs/DATA_MODEL.md). CI builds both workbooks, runs the tests and scans them for formula errors.

## Download

| | |
|---|---|
| **Blank template** | [`dist/Clinic_Efficiency_Manager.xlsx`](dist/Clinic_Efficiency_Manager.xlsx): start here for real use |
| **Demo** | [`dist/Clinic_Efficiency_Manager_DEMO.xlsx`](dist/Clinic_Efficiency_Manager_DEMO.xlsx): 2 years of fictional data to explore |
| **Single tracker** | `dist/trackers/Clinic_Service_Tracker.xlsx` (blank) and `dist/trackers/demo/Clinic_Service_Tracker_DEMO.xlsx`. Build with `python -m clinic_manager.trackers build` |
| **Requires** | Excel 2019 / 2021 / **2024** / Microsoft 365 (Windows or Mac). Also opens in LibreOffice Calc |

Tagging a `v*` version also attaches both workbooks to a GitHub release.

## Credits

This project uses the following open source software:

- [openpyxl](https://openpyxl.readthedocs.io) – builds the workbook
- [pytest](https://pytest.org) – tests
- [LibreOffice](https://www.libreoffice.org) – headless recalculation for the end-to-end checks and screenshots

## Related

* [Arogya](https://github.com/sudharamachandranrajeev/arogya-health-records-ehr) – an open-source, FHIR-native EHR for outpatient clinics with waiting-list, DNA and referral-breach dashboards
* [docs/ROADMAP.md](docs/ROADMAP.md) – Stage 1 Excel workbook (this release), Stage 2 offline cross-platform app ([app/README.md](app/README.md)), Stage 3 open-source ecosystem
* [CONTRIBUTING.md](CONTRIBUTING.md) and [CHANGELOG.md](CHANGELOG.md)

### Disclaimer

This is an analysis aid, not a booking system, an official waiting-list record, a clinical system or a medical device. Default targets are configurable starting
points, not official national standards. Confirm the targets that apply to your service with your
organisation. The demo data is entirely fictional.

## License

[MIT](LICENSE)

---

> GitHub [@sudharamachandranrajeev](https://github.com/sudharamachandranrajeev)
