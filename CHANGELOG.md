# Changelog

All notable changes are recorded here. The project follows [Semantic Versioning](https://semver.org/).
The **schema version** (`schema/clinic_schema.json`) changes separately. See docs/DATA_MODEL.md.

## [1.0.0] - 2026-09-24
### Added
- Excel workbook (no macros) with Home, Dashboard, Book Next, Referrals, Appointments, Discharges, Staffing, Settings, Lists, KPI Guide and Calc sheets.
- 24 KPIs with editable targets and red / amber / green status, 14 native Excel charts, clinician activity table and data-quality checks.
- Report-month and clinic / locality filters.
- Prioritised booking queue (Book Next).
- Shared data model (`schema/`), CSV import/export, `upgrade` command.
- Fictional demo dataset generator.
- Tests: schema integrity, CSV round trip, end-to-end KPI checks against an independent Python reference (via LibreOffice).
