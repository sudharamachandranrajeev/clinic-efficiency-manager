# Changelog

All notable changes are recorded here. The project follows [Semantic Versioning](https://semver.org/).
The **schema version** (`schema/clinic_schema.json`) changes separately. See docs/DATA_MODEL.md.

## [Unreleased]
### Added
- **Clinic Service Tracker**: one workbook holding every stand-alone tracker's log, the reserve list and the Match Finder, plus monthly core service figures. Monthly figures are calculated live, so Feed sheets no longer need copying.
- Overview: per-area improved / worse counts, top 5 improvements and declines, "Areas to improve" with a status and suggested action, and a trend-and-forecast chart for any metric. Trends sheet: one headline chart per area with its forecast.
- Analysis sheet: previous vs recent period, verdict, straight-line trend (SLOPE / INTERCEPT), forecast up to 6 months ahead, outlook and status for all 32 metrics.
- `python -m clinic_manager.trackers single NEW [OLD...]` builds the single workbook from old tracker files, a Service Impact file or an older single workbook.

### Changed
- Tracker settings are now named per tracker (`set_<prefix>_<name>`) so two trackers can share a setting name in one workbook.
- Demo data: three measures slip back in the last 4 months, so declines show on the dashboards.

## [1.0.0] - 2026-09-24
### Added
- Excel workbook (no macros) with Home, Dashboard, Book Next, Referrals, Appointments, Discharges, Staffing, Settings, Lists, KPI Guide and Calc sheets.
- 24 KPIs with editable targets and red / amber / green status, 14 native Excel charts, clinician activity table and data-quality checks.
- Report-month and clinic / locality filters.
- Prioritised booking queue (Book Next).
- Shared data model (`schema/`), CSV import/export, `upgrade` command.
- Fictional demo dataset generator.
- Tests: schema integrity, CSV round trip, end-to-end KPI checks against an independent Python reference (via LibreOffice).
