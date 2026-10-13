# Security & information governance

## Patient data
This project must **never** contain real patient data.

* The workbook is designed for **pseudonymised Patient Refs only**. Do not record names, addresses, dates of birth or Health & Care (H&C) numbers.
* Keep live workbooks on a Trust-approved network location with access limited to the team. Follow your HSC Trust's information governance, records management and UK GDPR / Data Protection Act 2018 policies.
* **Never** attach a live workbook, screenshot or CSV export to a GitHub issue or pull request. Reproduce problems with the demo workbook or with made-up rows.
* The `.gitignore` excludes `data/`, `exports/` and `*.local.xlsx` so working copies are not committed by accident.

## Reporting a vulnerability
If you find a problem that could expose data (for example a formula or export that leaks information), **do not open a public issue**. Contact the maintainers privately via GitHub's *Report a vulnerability* (Security tab). We aim to respond within 10 working days.
