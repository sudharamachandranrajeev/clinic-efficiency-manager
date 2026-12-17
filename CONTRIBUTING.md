# Contributing

Thank you for helping improve the Clinic Efficiency Manager. Clinicians, administrators, managers and developers are all welcome.

## Ways to contribute (no coding needed)

* **Report a problem or suggest an improvement:** open an issue using a template.
* **Propose a KPI:** use the *KPI proposal* template. Say what it measures, how it is calculated and why it helps efficiency.
* **Share how your team uses it:** what worked and what didn't. Please never include real patient data or screenshots of live workbooks (see [SECURITY.md](SECURITY.md)).

## Development set-up

```bash
git clone <repo-url> && cd clinic-efficiency-manager
python -m venv .venv && . .venv/bin/activate
pip install -e ".[dev]"
# LibreOffice is needed for the end-to-end tests: apt install libreoffice-calc / brew install --cask libreoffice
pytest
clinic-manager build        # rebuild dist/*.xlsx
```

**Never edit the `.xlsx` files by hand.** They are generated. Change the schema or the builder code, then rebuild.

## Common changes

### Add a column to a tracker
1. Add it to the table in `schema/clinic_schema.json` with a new, unique `key`. For a calculated column, add `"calc": true` and a `formula` (use `{key}` for same-row cells and `prefix_key` names for whole columns).
2. Bump `schema_version` (minor).
3. Run `clinic-manager docs`, `pytest` and `clinic-manager build`.

### Add a KPI
1. Add the monthly metric to `METRICS` in `src/clinic_manager/workbook/metrics.py` (key, header, unit, formula template).
2. Add the KPI to `schema/kpis.json` (same `id`, definition, direction, default target, rationale). Each dashboard group holds up to 6 tiles.
3. Add a Python reference for it in `tests/test_workbook.py::reference`.
4. Run `clinic-manager docs && pytest && clinic-manager build`.

### Change the look
Colours and fonts are in `src/clinic_manager/workbook/styles.py`. Keep the categorical series order, and keep status colours (green/amber/red) for status only.

## Rules for formulas
* Use functions that work in Excel 2019+ **and** LibreOffice: `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `INDEX`/`MATCH`, `MINIFS`/`MAXIFS`. Don't use `FILTER`, `SORT`, `UNIQUE`, `XLOOKUP` or `LET`.
* No macros (VBA). Locked-down healthcare PCs often block them.
* Guard every division against zero.
* The CI build must report **0 formula errors**.

## Pull requests
* One focused change per PR, with a CHANGELOG entry under *Unreleased*.
* Explain the operational reason: which efficiency question does this help answer?
* All checks must pass. A maintainer will review within about two weeks.

By contributing you agree that your contributions are licensed under the MIT licence.
