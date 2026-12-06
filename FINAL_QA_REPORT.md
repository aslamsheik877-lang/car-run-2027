# Car Run Management 2027 — QA report (v1.5.3)

This report describes the delivered ZIP only. It makes no claim about GitHub: branch, pull-request, merge or commit status were not checked and are not stated here. The ZIP has no git history.

## Contents of this version
- Single-file Expo app (`App.js`), Expo ~58.1.1, React Native 0.88.1, Android package `com.aslam026s.carrun2027`, EAS `preview` profile builds an APK.
- Records + selected-month Excel export only. No company Excel import, picker or template code; `expo-document-picker` removed.
- SASCO station-photo banner (`assets/sasco_station_banner.jpg`) with the lines "CAR RUN MANAGEMENT", "RUN CAR • CASE RECORD SYSTEM", "SASCO STATION OPERATIONS".
- Version 1.5.3 in `package.json`, `app.json`, `package-lock.json` and `README.md`.

## Storage behaviour
- Load: unreadable, damaged (bad JSON, `null`, records not a list) or missing-main-with-backup data blocks add/update/delete/export and is never overwritten. A copy is kept under `car_run_cases_damaged`. Banner offers Retry, Restore Backup, Start Empty.
- Save: every add, update, delete and restore is written to `car_run_cases` in strict order (queued), then the same payload (with `savedAt`) is written to `car_run_cases_backup`, only after the main write succeeded, so the backup is never newer than the data.
- Backup write failure: the old backup is removed so it cannot restore outdated data; the user is warned once; the next successful save recreates it. If removal also fails, the Restore dialog shows the backup time and a warning when the damaged data is newer.
- Load heals a backup left one save behind (e.g. app killed between the two writes).
- Restore / Start Empty first copy the damaged data (`car_run_cases_damaged`) and the previous backup (`car_run_cases_backup_before_recovery`); they abort if copying fails.
- Legacy array storage and the versioned envelope both load.

## Excel export
- Monthly workbook built from app records: Remaining and Payment Status formulas (blank rows guarded), summary in O–P, centered cells, freeze pane at row 4, formats enforced, overpayment gives Remaining 0 / Paid, negative legacy values clamped to 0, invalid-date records excluded with a notice.

## Checks actually executed on this ZIP (6 December 2026)
- `npm test` (`tests/run-tests.mjs`, in-memory fake storage, no real data): 33 checks, all passed. They cover first run, legacy migration, read failure, corrupt/null/non-list data, missing main with backup, save, add, update, delete, delete-last, restart, stale-backup healing, main write failure, backup write failure, backup write+remove failure, restore, Start Empty, abort when the damaged copy cannot be saved, and the Excel workbook checks above.
- JSON parse of `package.json`, `app.json`, `eas.json`, `package-lock.json`: passed; versions all 1.5.3; lockfile root dependencies equal `package.json`.
- `npm ci --dry-run`: no errors. `expo install --check`: up to date (ran with the local version map because Expo's servers were unreachable).
- `expo export --platform android`: succeeded (612 modules, banner asset included). This is also the syntax check for `App.js`, because it contains JSX and plain `node --check` cannot parse it.

## Not verified
- Not run on a device or emulator (real AsyncStorage, queued write ordering inside React, recovery button UI, alert wording on screen).
- Generated workbook not opened in Excel or LibreOffice; formulas not recalculated by a spreadsheet engine.
- No EAS build was run, so there is no APK.
- GitHub state is not verified.
