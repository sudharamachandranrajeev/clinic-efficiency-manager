# Architecture

## Principles

1. **One data model, many front ends.** `schema/clinic_schema.json` defines every table, column, list and formula. `schema/kpis.json` defines every KPI. The Excel workbook is generated from them. The planned web app and any integrations read the same files, so all front ends agree on what a "waiting list" is.
2. **Excel-native, macro-free.** Locked-down healthcare PCs often block macros and add-ins. The workbook uses only formulas, data validation, conditional formatting, tables and native charts.
3. **Transparent calculations.** Every dashboard number traces back to a formula on the **Calc** sheet, and from there to tracker rows. There are no hidden values or pasted numbers.
4. **Verified by construction.** Tests rebuild the demo workbook, recalculate it in LibreOffice and compare the KPIs with an independent Python calculation. A formula change that silently alters a KPI fails CI.

## Workbook design

```
Trackers (input)            Calc (engine)                     Presentation
─────────────────           ───────────────────────────       ─────────────────────
Referrals  ─┐               12 monthly rows × ~65 metrics      Dashboard (tiles, charts)
Appointments├─ named ──►    COUNTIFS / SUMIFS / AVERAGEIFS ─►  Book Next (queue)
Discharges  │  column       + snapshot breakdowns              KPI Guide
Staffing   ─┘  ranges       (bands, categories, reasons)       Home (at a glance)
        ▲
Settings / Lists (targets, priorities, bands, drop-downs)
```

* **Named column ranges** (`ref_date`, `appt_outcome`, `stf_clinical`, …) are generated for each schema column. Formulas read like the data model and survive column reordering.
* **Row formulas** (status, wait clock, target date, …) are pre-filled to each table's `capacity`. They return blank for empty rows, so users type into the next empty row.
* **Wait clock**: *Wait Clock Stop* = first attended date, otherwise the discharge date, otherwise 31/12/2999. "On the list at date D" then needs a single `COUNTIFS(ref_date,"<="&D, ref_wait_end,">"&D)`. This one design choice makes historical waiting-list snapshots possible without a snapshot table.
* **Waiting clock**: *Current Clock Date* is the latest move (patient cancellation, missed first visit or hand-set date), worked out per referral with `MAXIFS`. Two hidden columns hold the clock as it stood at the report month's as-at date and one month earlier. Tiles use those. The 12-month charts use the original referral date, because working out every clock for every month would make the file slow. Patients accepted back after a discharge are taken off the list for the gap with a second `COUNTIFS` on `ref_off_from` / `ref_off_to`.
* **Median and 95th percentile**: `AGGREGATE(16,6,…)` is `PERCENTILE.INC` that skips errors, so dividing by 0 leaves a patient out. It works on whole columns with no array entry.
* **Control charts**: `workbook/control.py` writes the rules as plain formulas (`write_block`). The main workbook has one block, for the measure picked on *Control Chart*, with its workings under the monthly table on *Chart Data*. Only the picked measure is calculated. The Clinic Service Tracker has one block for each measure on *Control Rules*. `tests/control_reference.py` is a separate Python version.
* **Rule switches**: `rule_ni` and `rule_therapy` (Calc sheet) are 1 or 0, set from Settings. With `rule_ni` = 0 the clock is always the referral date and every figure is worked out as before the rules were added.
* **Booking queue**: each unbooked referral gets a key = priority × 100,000 + clock date + row/10⁶ (or target date + row/10⁶ with *Referral date only*). *Book Next* reads keys in order with `SMALL` + `MATCH`. This works in every Excel version with no dynamic arrays.
* **Function set**: Excel-2007-era functions plus `MINIFS`, `MAXIFS` and `AGGREGATE`. `FILTER`, `SORT`, `XLOOKUP` and `LET` are avoided so the file works in Excel 2019+, LibreOffice, and the CI verifier.
* **Filters**: `sel_month` and `sel_loc` (Dashboard) drive the whole Calc sheet. The clinic criterion is `"*"` for *All*.

## Code layout

| Module | Responsibility |
|---|---|
| `schema.py` | Load the schema and KPI files |
| `workbook/styles.py` | Colours, fonts, formula helpers (`_xlfn.` prefixing), defined names |
| `workbook/data_sheets.py` | Generic tracker-sheet generator driven by the schema |
| `workbook/settings_sheet.py` | Settings and Lists sheets, target and list names |
| `workbook/metrics.py` | Calc sheet: `METRICS` table (key, header, unit, formula template) and snapshot blocks |
| `workbook/dashboard.py` | Tiles, RAG logic, charts, clinician table, data-quality panel |
| `workbook/control.py` | Control chart rules, and the Control Chart sheet |
| `workbook/other_sheets.py` | Home, Book Next, KPI Guide |
| `workbook/builder.py` | Assembles everything, template examples |
| `sample_data.py` | Week-by-week service simulator for demo data |
| `csv_io.py` | CSV interchange, and reading data, Settings and Lists back out of a workbook |
| `verify.py` | LibreOffice recalculation + error scan |
| `docgen.py` | Generates `docs/DATA_MODEL.md` and `docs/KPI_DEFINITIONS.md` |

## Chart colour system

Series colours use a fixed categorical order (blue, orange, aqua, yellow, …), validated for colour-vision deficiency. RAG colours are reserved for status and always carry a symbol (✔ ● ✖), so meaning never depends on colour alone. See `workbook/styles.py`.

## Versioning

* **App version** (`pyproject.toml`, `clinic_manager.__version__`): semver for the workbook and tools.
* **Schema version** (`schema_version`): bump the *minor* version for added columns or lists and the *major* version for anything that changes existing meaning. Never rename a column `key`.
