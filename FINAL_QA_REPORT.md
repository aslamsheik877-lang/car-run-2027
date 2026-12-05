# Car Run Management 2027 — QA report (v1.5.2)

## Fixes in this release
- Excel formats are enforced after styling: A `0`; B `dd/mm/yyyy`; C–E text (leading zeros retained); F–H `#,##0.00`; I–M General; P3:P5 `#,##0.00`; P6 `0.0%`; P7:P9 integer.
- Remaining is `MAX(0, Shortage-Paid)` in populated and spare rows; blank rows stay visually blank.
- Dashboard Total Remaining cannot become negative on overpayment.
- Overpayment is allowed in Add/Edit/Import; actual Paid is preserved, status is Paid, Remaining is zero.
- Import handles date parsing without timezone-prone Date objects and normalizes Arabic/Persian digits.
- A backup copy of records is saved after each successful load.
- Freeze-pane insertion now targets the selected month worksheet in a multi-sheet company workbook, not always worksheet 1.
- `package-lock.json` root version metadata is synchronized with `package.json` (1.5.2).

## Prior cloud QA results (reported in the supplied QA handoff)
- ZIP integrity, `node --check`, install of 502 packages, `expo install --check`, Expo Doctor (18/20; two checks needed the Expo API), and `expo export --platform android` bundle were reported as passed.
- A supplied sample workbook was reported as parsing 3 records with March totals of shortage 900, paid 400, remaining 500, recovery 44.4%, and counts Paid 1 / Partial 1 / Unpaid 1.
- An overpayment sample was reported as Paid with zero Remaining; number formats and freeze pane A4 were reported verified using a fresh workbook.
- These are retained as historical handoff results; they were not all independently reproduced in this runtime.

## Rechecks performed in this session (5 December 2026)
- Project ZIP integrity: passed.
- `node --check App.js`: passed after the latest source change.
- `package.json`, `app.json`, and `eas.json` JSON parsing: passed.
- `package-lock.json` version and root dependency metadata match `package.json`: passed.
- Selected-month freeze-pane source wiring: passed static check.

## Not verified / blockers
- A fresh dependency installation could not be completed in this runtime because requests to the npm registry failed with `EAI_AGAIN`; a new Expo bundle was therefore not produced here.
- The Android APK has not been built in this session.
- Android runtime and opening the generated workbook in Excel on a phone remain unverified.
- The connected GitHub account can read the repository and reports push permission, but the GitHub integration rejected creation of a safe repair branch with HTTP 403 (`Resource not accessible by integration`). The repository's `main` branch remains the older v1.0.0 code; it was not overwritten.
