# Roadmap

The project grows in three stages. Every stage uses the same data model (`schema/`) and the same CSV interchange format, so records move freely between them.

## Stage 1: Excel workbook ✅ (v1.0)

* Trackers for referrals, appointments, discharges and staffing
* Dashboard with 42 KPIs, RAG status and 14 charts; Control Chart; prioritised booking queue; Action List of patients who need something done
* Generated from the schema, tested end to end

Near-term improvements (good first contributions):
- [ ] Optional **Clinic Sessions** tracker (planned vs delivered sessions and slots) for true template utilisation
- [ ] **Patient-level waiting-list export** sheet for validation exercises
- [ ] **Quarterly / financial-year** view on the dashboard
- [ ] Printable one-page **monthly report** sheet
- [ ] Per-category target weeks (e.g. paediatric vs adult)

## Stage 2: Personal cross-platform app

**Goal:** one practitioner or small team can run the tool on any device (Windows, Mac, iPad, Android, Chromebook) with nothing to install.

**Recommended approach: an offline HTML app (Progressive Web App)**

| Decision | Choice | Why |
|---|---|---|
| Format | Single static HTML/JS app, installable as a PWA | Runs in any modern browser, works offline, can be shared as one file or a web link |
| Storage | Browser IndexedDB on the device | No server, so no patient data leaves the device |
| Data model | Loads `schema/clinic_schema.json` and `schema/kpis.json` at build time | Same tables, keys, lists and KPI definitions as the workbook |
| Import / export | CSV (keys as headers, ISO dates) and `.xlsx` (SheetJS) | Move data between the app and the workbook in both directions |
| KPIs | A JavaScript port of the `METRICS` definitions, tested against the same Python reference | Same numbers as Excel |
| Charts | Chart.js with the same colour system | Consistent look |

Milestones:
1. Scaffold `app/` (Vite + TypeScript), load the schema, render tracker forms from it
2. IndexedDB storage with CSV import/export and a round-trip test against `csv_io.py`
3. KPI engine + dashboard; golden tests against the demo dataset
4. Book Next queue; PWA offline install
5. `.xlsx` export that opens directly in the workbook template

A spreadsheet-only alternative (Google Sheets or LibreOffice) is possible, because the workbook avoids Excel-only functions. The HTML app is preferred because it gives a better experience on phones and tablets.

## Stage 3: Open-source ecosystem

**Goal:** outpatient clinic teams anywhere can adopt, adapt and improve the tool together.

- [x] MIT licence, contribution guide, code of conduct, security / IG policy
- [x] Issue and pull-request templates, CI that builds and verifies the workbook
- [ ] Publish on GitHub; tag releases with the built workbooks attached
- [ ] **Regional presets**: configurable default targets and lists for different health systems
- [ ] **Localisation** of labels (schema-driven)
- [x] **Schema migrations**: `upgrade` carries Settings and Lists across as well as tracker data
- [ ] Shared **KPI library** with evidence notes
- [ ] Documentation site (GitHub Pages) with screenshots and a short video walkthrough

## Guiding constraints

* Never require real patient data to develop, test or demo anything
* Keep the Excel version macro-free
* KPI definitions change only through `schema/kpis.json`, with a changelog entry
