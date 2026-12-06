# Car Run Management v1.5.5

A simple Android-first Car Run case register with local phone storage and selected-month Excel export.

## Main entry fields
Date, Station, Plate Letters, Plate Number, Shortage Amount and Paid Amount.

## Additional Details
Supervisor, EM ID and Notes are inside the expandable Additional Details section.

## Monthly Excel export
Choose the required month and export one monthly worksheet generated directly from records saved in the app. No company Excel import is required. The workbook includes case details in columns A–M and a Month Summary in O–P. Remaining and Payment Status are formula-driven; blank rows remain visually empty. Data and summary cells are center-aligned for supervisor review.

## Android navigation
- Android Back from a case edit returns to the cases list; Back from the list returns to Dashboard; Back from the Dashboard exits the app (normal Android behaviour).
- Android Back from a new case form returns to Dashboard. Cancel and the bottom navigation behave the same way as before.
- If the form has unsaved changes, Back, Cancel and the bottom navigation first ask "Discard changes?" (Keep Editing / Discard). An untouched form leaves without any prompt.
- Leaving the form always clears the edit state and the form text, so the next Add Case starts empty.
- Tapping the bottom "Add Case" tab while the form is already open no longer clears what was typed.

## Data safety
Records are saved to phone storage after every add, update, delete or restore, and a backup copy is refreshed after each successful save. If saved data cannot be read, or is damaged, the app blocks saving, deleting and exporting, never overwrites the stored data, and offers Retry, Restore Backup or Start Empty (copies of the damaged data and previous backup are kept).

## Run
Install dependencies with `npm install`, then start Expo with `npx expo start`.

Run the automated storage and Excel tests with `npm test`.

Navigation tests (runs the real `App.js` in a simulated React Native, not on a device): `cd tests/navigation && npm install && npm test`. These dev packages are separate from the app and are not part of the app build.

See `FINAL_QA_REPORT.md` for checks performed and limitations.
