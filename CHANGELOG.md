# Changelog

All notable changes are recorded here. The project follows [Semantic Versioning](https://semver.org/).
The **schema version** (`schema/clinic_schema.json`) changes separately. See docs/DATA_MODEL.md.

## [Unreleased]
### Added
- **Control Chart** sheet: pick a measure and a clinic to see if it has really changed or is moving as usual. Average, usual range and target over up to 24 finished months, 14 measures, and the answer in words. Method: NHS England, Making Data Count (XmR chart).
- Six KPI tiles: median wait and the wait 95 in 100 patients fall within, for patients still waiting, patients seen, and from the original referral. *Too few* shows under 20 patients.
- Setting: how many months in a row on one side of the average count as a real change (default 7). Existing tiles, the Book Next order and the Action List are unchanged. Schema 2.2.0.
- Clinic Service Tracker: charts show the average, the usual range and a shaded forecast range. *Limits restart from* gives a measure a fresh start after a known change.
- Rebuilding the Clinic Service Tracker from an older copy now also keeps settings, drop-down lists, suggested actions and restart dates.
- **Action List** sheet: one line per patient who needs something done, most serious first. Red flag not triaged, overdue reviews, seen with no next step, visits with no outcome, referrals to close, late registration, triage or letters, reviews to book, letters after a list check, six-month updates, list checks and records with a wrong or missing date. On by default (Settings > Action List checks).
- New columns to type in. Referrals: Registered On, Triaged On, Triage Result, Patient Told On, Last Update Sent, Last Checked, Check Result. Appointments: Review Due By, Review Risk. Discharges: Removed After List Check?, Patient Letter Sent, GP / Referrer Letter Sent.
- Six KPI tiles: reviews overdue, longest overdue review, seen with no next step, 6 months+ with no update (these four show today), triaged in 3 working days, told in 1 working day.
- Settings: limits for each check, a start date for the referral timers, and a table of Northern Ireland bank holidays (2024 to 2029) for counting working days. `upgrade` sets the start date to the day of the upgrade and keeps the table.
- Ten data-quality checks for the new dates and settings. Existing figures and the Book Next order are unchanged. Schema 2.1.0.
- **Northern Ireland waiting rules** (Settings > Waiting rules, on by default). The waiting clock moves when a patient cancels or misses a first visit, and can be set by hand for a refused offer, a red flag upgrade, a patient accepted back or a clock kept by agreement. Source: Integrated Elective Access Protocol, October 2026. *Referral date only* gives the earlier figures.
- Service type setting. In Therapy (AHP) the clock stops when treatment starts.
- Red flag priority (2 weeks).
- Six KPI tiles: missed new patients, missed reviews, waiting 9 weeks or less, 52+ weeks from referral, average wait from referral, patients with a moved clock.
- Eleven data-quality checks, for clock dates, accepted-back patients, repeat missed visits, therapy records, priority order, wrong cancellation dates and appointments with no ID.
- `upgrade` now copies Settings and Lists as well as records and team. It lists anything that needs a look, and stops rather than write over an existing file or leave out records that do not fit.
- **Clinic Service Tracker**: one workbook holding every stand-alone tracker's log, the reserve list and the Match Finder, plus monthly core service figures. Monthly figures are calculated live, so Feed sheets no longer need copying.
- Overview: per-area improved / worse counts, top 5 improvements and declines, "Areas to improve" with a status and suggested action, and a trend-and-forecast chart for any metric. Trends sheet: one headline chart per area with its forecast.
- Analysis sheet: previous vs recent period, verdict, straight-line trend (SLOPE / INTERCEPT), forecast up to 6 months ahead, outlook and status for all 32 metrics.
- `python -m clinic_manager.trackers single NEW [OLD...]` builds the single workbook from old tracker files, a Service Impact file or an older single workbook.

### Fixed
- `upgrade` lost team members when rows had been inserted above the team table in Settings. It now finds the table by its heading, and says so if there are more people or bank holidays than it has room for.
- `upgrade` and `export` left out any row with a blank first column, such as an appointment with no Appt ID. They now keep every row with something typed in it. Formulas typed in records are copied as their saved values. Text that starts with `=` stays text and never becomes a live formula, and exported CSV files mark such text with an apostrophe so Excel does not run it.
- Empty months no longer score. Rates, ratios and averages with nothing to measure show "No data" with no colour, and line charts in Excel draw no point (new Chart Data sheet). LibreOffice still draws those months as zero. Before, an empty list scored 100% within target and an empty month could show a green demand ratio.
- Late cancellations: both workbooks now use one rule. A missing date gives "Unknown" and is not counted as late. Before, the main workbook counted it as late and the tracker did not. Schema 1.1.0.
- Clinic Service Tracker status now uses both the recent change and the forecast: Act now, Watch, On track, Improving or No data.

### Changed
- Clinic Service Tracker: better and worse are now judged with control chart rules, not by comparing two periods, which often called chance a change. New statuses: Steady, Changed and Too early to say (fewer than 15 months). The waiting list is judged on its change each month. Forecasts use the average of recent months with a range, not a straight line. **Settings > Judge change by > Period comparison** gives the earlier figures.
- With Northern Ireland rules on: six waiting tiles count from the current clock, Book Next is ordered by priority and then the oldest clock date, and a patient cancellation told on the day counts as a missed visit. The 12-month waiting charts still count from the original referral. Schema 2.0.0.
- KPI "Demand : capacity" is now "Demand : activity", because it compares referrals with patients seen, not with available slots. The KPI id (`demand_ratio`) and the calculation are unchanged.
- Reminder advice is now two reminders, about 3 days and 1 day before.
- Targets with no published source are marked "Local choice" in Settings, the KPI Guide and the docs.
- Guides and README say the workbooks are an analysis aid, not the booking system or official waiting-list record.
- Two new data-quality checks: cancellations with no date, and referrals with a priority not in Settings.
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
