# Cross-platform app (planned, Stage 2)

This folder will hold the offline HTML app (PWA) described in [docs/ROADMAP.md](../docs/ROADMAP.md#stage-2-personal-cross-platform-app).

## Contract with the rest of the project

The app **must not** invent its own data model. It builds on these existing parts:

| Contract | Location | Notes |
|---|---|---|
| Tables, columns, types, drop-down lists, calculated-column formulas | `../schema/clinic_schema.json` | Use column `key`s as field names |
| KPI catalogue, units, directions, default targets | `../schema/kpis.json` | |
| Monthly KPI formulas | `../src/clinic_manager/workbook/metrics.py` (`METRICS`) | Port to TypeScript. Each is a COUNTIFS/SUMIFS-style aggregate |
| Import / export format | `../src/clinic_manager/csv_io.py` | One CSV per table (`referrals.csv`, …), keys as headers, ISO dates |
| Test data | `../sample_data/*.csv` (or `clinic-manager sample-data DIR`) | Golden dataset for KPI tests |

## Acceptance test

For the demo dataset, every KPI the app shows for a given month and clinic must equal the value on the workbook's **Calc** sheet. `tests/test_workbook.py` already has a Python reference to compare against.
