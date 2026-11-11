<h1 align="center">
  <br>
  <a href="https://github.com/sudharamachandranrajeev/clinic-efficiency-manager"><img src="docs/logo.svg" alt="Continence Clinic Efficiency Manager" width="140"></a>
  <br>
  Continence Clinic Efficiency Manager
  <br>
</h1>

<h4 align="center">One Excel workbook that shows your continence clinic who to book next and how the waiting list is doing.</h4>

<p align="center">
  <img src="https://img.shields.io/badge/version-1.0.0-1C6E7D" alt="Version 1.0.0">
  <img src="https://img.shields.io/badge/works%20in-Excel%202019%2B%20%7C%20365%20%7C%20LibreOffice-217346?logo=microsoftexcel&logoColor=white" alt="Works in Excel 2019 or newer, Microsoft 365 and LibreOffice">
  <img src="https://img.shields.io/badge/macros-none-1F3A5F" alt="No macros">
  <img src="https://img.shields.io/badge/licence-MIT-1C6E7D" alt="MIT licence">
</p>

<p align="center">
  <a href="#-what-it-does">What it does</a> •
  <a href="#-get-started">Get started</a> •
  <a href="#-how-it-works">How it works</a> •
  <a href="#-faq-and-troubleshooting">FAQ</a> •
  <a href="#%EF%B8%8F-for-developers">For developers</a>
</p>

<p align="center">
  <img src="docs/screenshots/hero.png" alt="The efficiency dashboard and the Book Next queue" width="100%">
</p>

This workbook is for team leads, admin staff and clinicians in community continence services in
Northern Ireland. You record referrals, appointments, discharges and staffing, and it shows the
waiting list, lost appointments and staff time on one dashboard. Status: **stable (1.0.0)**. It
is a management tool, not a clinical record.

> [!IMPORTANT]
> Record a pseudonymised **Patient Ref** only. Never enter names, dates of birth or H&C numbers.
> Keep the file on a Trust-approved network location. See [SECURITY.md](SECURITY.md).

## ✨ What it does

- 📋 **Who to book next** – the *Book Next* sheet lists every unbooked patient in target-date
  order and flags who is overdue or due within 2 weeks.
- 🚦 **24 measures at a glance** – waiting times, demand, missed appointments (DNAs), staffing
  and outcomes, each red, amber or green against a target you set.
- 📈 **12 months of trends** – 14 charts, such as the waiting list, demand against capacity and
  where staff hours went.
- 🔍 **Filter by month and clinic** – pick both at the top of the dashboard, and every number
  and chart updates.
- 🧮 **Fills itself in** – type the basics. Status, wait time, target date and breach flags are
  worked out for you.
- 🕳️ **Lost appointments made visible** – DNAs, late cancellations and unfilled slots, with
  their reasons.
- 👩‍⚕️ **Real staffing** – contracted hours, leave, sickness, training and admin time each week.
- 🔒 **Safe on Trust PCs** – plain formulas only: no macros, no add-ins, no internet needed.
- 📖 **Nothing hidden** – a *KPI Guide* sheet defines every measure, and a *Calc* sheet shows
  every figure behind the dashboard.

<details>
<summary><b>Every sheet in the workbook</b></summary>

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

</details>

<details>
<summary><b>The 24 measures (KPIs) on the dashboard</b></summary>

| Access & waiting | Flow & demand | Appointments | Workforce & outcomes |
|---|---|---|---|
| Waiting list | Referrals received | DNA rate | Staff availability |
| Average wait (weeks) | New patients seen | Patient cancellation rate | Sickness absence |
| Longest wait (weeks) | Demand : capacity | Service cancellation rate | Clinics cancelled (staffing) |
| % waiting within target | Wait of patients seen | Late cancellations | Clinical time utilisation |
| Waiting 52+ weeks | % seen within target | Slots lost | Review : New ratio |
| Clearance time (weeks) | Discharges | Booked slot utilisation | Average episode length |

Every target is editable on the **Settings** sheet. Definitions are in
[docs/KPI_DEFINITIONS.md](docs/KPI_DEFINITIONS.md).

</details>

## 📸 Screenshots

<table>
  <tr>
    <td align="center"><img src="docs/screenshots/dashboard.png" alt="Dashboard KPI tiles" width="260"><br><sub>Dashboard: 24 measures, red / amber / green</sub></td>
    <td align="center"><img src="docs/screenshots/dashboard-trends.png" alt="Dashboard trend charts" width="260"><br><sub>Dashboard: 12-month trends</sub></td>
    <td align="center"><img src="docs/screenshots/book-next.png" alt="Book Next queue" width="260"><br><sub>Book Next: who gets the next slot</sub></td>
  </tr>
  <tr>
    <td align="center"><img src="docs/screenshots/referrals.png" alt="Referrals tracker" width="260"><br><sub>Referrals: teal = you type, grey = worked out</sub></td>
    <td align="center"><img src="docs/screenshots/home.png" alt="Home sheet" width="260"><br><sub>Home: quick start and headline numbers</sub></td>
    <td></td>
  </tr>
</table>

<sub>All screenshots use the built-in demo: two years of made-up patients and staff.</sub>

## 🚀 Get started

### Step 1 – Download

Pick one of the two files. Open the link, then click the **download** button (or **View raw**).

| File | Use it to | Works in |
| --- | --- | --- |
| [`Continence_Clinic_Manager.xlsx`](dist/Continence_Clinic_Manager.xlsx) | Start real recording. It is empty apart from three example rows | Excel 2019, 2021, 2024 or Microsoft 365, on Windows or Mac. Also LibreOffice Calc |
| [`Continence_Clinic_Manager_DEMO.xlsx`](dist/Continence_Clinic_Manager_DEMO.xlsx) | Look around first. It holds two years of made-up data | Same |

### Step 2 – Save and open it

1. Save the blank workbook to your team's secure shared drive. Give it a clear name, such as
   `Continence_Clinic_Manager_YourTrust.xlsx`.
2. Open it in Excel.
3. Excel may show a yellow **Protected View** bar. This appears for any file from the internet.
   Click **Enable Editing**. There are no macros, so no other warning should appear.

### Step 3 – Set it up (about 20 minutes)

1. **Settings** sheet: enter your service name and HSC Trust, the first month of data and your
   team. Check the wait targets and KPI targets with your service lead.
2. **Lists** sheet: change the clinics, categories, referral sources and reasons to match your
   service. Leave the grey *SYSTEM* lists alone.
3. **Delete the EXAMPLE rows** in Referrals, Appointments and Staffing.

### Step 4 – Record as you go

| When | Sheet | What to enter |
|---|---|---|
| A referral arrives | **Referrals** | Referral ID, Patient Ref, date, source, category, priority, clinic, age band |
| You book an appointment | **Appointments** | Appointment details, with Outcome = **Booked** |
| After the appointment | **Appointments** | Change Outcome to Attended, DNA or Cancelled. For a cancellation, add the reason |
| A patient leaves the service | **Discharges** | Referral ID, date, reason, outcome |
| Every Monday | **Staffing** | One row per team member for last week |

Type only in columns with **teal headers**. Grey columns work themselves out.

### Step 5 – Use the dashboard and Book Next

1. Open **Dashboard**. Pick the **Report month** and **Clinic / locality** in the yellow boxes,
   top right.
2. Read the tiles: ✔ on target, ● watch, ✖ off target.
3. Open **Book Next** and offer free slots from the top: red rows are overdue.

The full day-to-day guide is in [docs/USER_GUIDE.md](docs/USER_GUIDE.md).

## 🧭 How it works

```mermaid
flowchart LR
    T["✍️ You type into<br/>the trackers"] --> C["🧮 Calc sheet<br/>works out each month"]
    S["⚙️ Your targets<br/>on Settings"] --> D
    C --> D["🚦 Dashboard<br/>tiles and charts"]
    T --> B["📋 Book Next<br/>who to book first"]
```

- **The trackers** (Referrals, Appointments, Discharges, Staffing) hold one row per event.
- **The Calc sheet** counts and averages those rows for each month, using ordinary Excel
  formulas you can inspect.
- **The dashboard** compares each figure with your target and colours it.
- **Book Next** sorts unbooked referrals by target date, so urgent ones rise to the top.

## 🔒 Your data

- **It stays in the file.** The workbook has no macros and no web links, so nothing is sent
  anywhere. It lives wherever you save it.
- **Pseudonymised only.** Use a Patient Ref that your team can trace back through your own
  system. Never enter names, dates of birth or H&C numbers.
- **Back it up** like any Trust file: the shared drive's own backups, or a dated copy each month.
- **To delete a record**, delete its row. To delete everything, delete the file.

## ❓ FAQ and troubleshooting

<details>
<summary><b>Why is a patient still on the waiting list after being booked?</b></summary>

The waiting list counts everyone not yet *seen*. The clock stops at the first **attended**
appointment.
</details>

<details>
<summary><b>A patient left without being seen. How do I record it?</b></summary>

Add a **Discharges** row with a fitting reason, such as *No longer requires service*. This stops
their wait clock.
</details>

<details>
<summary><b>Excel won't accept what I typed</b></summary>

That column has a drop-down. Pick a value from the list, or add the value on the **Lists** sheet
first.
</details>

<details>
<summary><b>The workbook is slow</b></summary>

Choose **Formulas → Calculation Options → Automatic except for Data Tables**, or save and reopen.
64-bit Excel is fastest.
</details>

<details>
<summary><b>Can I add more rows?</b></summary>

Referrals hold 5,000 rows, Appointments 20,000, Discharges 5,000 and Staffing 3,000. A developer
can raise these and rebuild. The `clinic-manager upgrade` command carries your data across.
</details>

<details>
<summary><b>Are the targets official?</b></summary>

No. They are local starting points, not Department of Health NI standards. Confirm the targets
that apply to your service with your Trust, then set them on **Settings**.
</details>

## 🛠️ For developers

<details>
<summary>Build from source, test and re-render the screenshots</summary>

The workbook is **generated** from one data-model file. You need [Git](https://git-scm.com),
[Python](https://www.python.org) 3.10 or newer and, for the end-to-end tests,
[LibreOffice](https://www.libreoffice.org). The repository is private, so you need access.

```bash
git clone https://github.com/sudharamachandranrajeev/clinic-efficiency-manager
cd clinic-efficiency-manager
python -m venv .venv && . .venv/bin/activate
pip install -e ".[dev]"
clinic-manager build                     # blank template and demo into dist/

pytest                                   # needs LibreOffice for the end-to-end tests
clinic-manager export my.xlsx data/      # workbook → CSV
clinic-manager build --from-csv data/ --out new.xlsx
clinic-manager upgrade old.xlsx new.xlsx # move data into the latest template
python -m clinic_manager.verify dist/*.xlsx   # recalculate in LibreOffice and scan for formula errors

# Screenshots: system python3 with LibreOffice's uno module, plus pdftoppm and ImageMagick
/usr/bin/python3 tools/screenshots.py dist/Continence_Clinic_Manager_DEMO.xlsx docs/screenshots
```

```
schema/clinic_schema.json   ← tables, columns, formulas, drop-down lists, settings (single source of truth)
schema/kpis.json            ← KPI catalogue: definitions, units, default targets
src/clinic_manager/
    workbook/               ← Excel builder (openpyxl): one module per sheet
    sample_data.py          ← fictional data simulator for the demo and tests
    csv_io.py               ← CSV import / export (interchange format for the planned app)
    verify.py               ← LibreOffice recalculation + formula-error scan
tests/                      ← schema checks + end-to-end KPI checks against a Python reference
```

- `dist/*.xlsx` are committed on purpose: the download links above point at them. Rebuild them
  with `clinic-manager build` when the schema changes.
- Design: [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). Data model:
  [docs/DATA_MODEL.md](docs/DATA_MODEL.md). Plans: [docs/ROADMAP.md](docs/ROADMAP.md) (a later
  offline app, see [app/README.md](app/README.md)).
- [CONTRIBUTING.md](CONTRIBUTING.md) (including *Adding a KPI*) and [CHANGELOG.md](CHANGELOG.md).

</details>

<details>
<summary>Credits</summary>

- [openpyxl](https://openpyxl.readthedocs.io) builds the workbook
- [pytest](https://pytest.org) runs the tests
- [LibreOffice](https://www.libreoffice.org) recalculates headlessly for the end-to-end checks and
  screenshots

</details>

## Related

| Project | What it does |
| --- | --- |
| [Arogya](https://github.com/sudharamachandranrajeev/arogya-health-records-ehr) | An open-source health record for outpatient and community care, with waiting-list, DNA and referral-breach dashboards |

**Disclaimer:** this is an operational management tool, not a clinical system or medical device.
The demo data is entirely fictional.

## License

[MIT](LICENSE)

---

> GitHub [@sudharamachandranrajeev](https://github.com/sudharamachandranrajeev)
