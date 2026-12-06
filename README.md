# Car Run Management v1.5.3

A simple Android-first Car Run case register with local phone storage and selected-month Excel export.

## Main entry fields
Date, Station, Plate Letters, Plate Number, Shortage Amount and Paid Amount.

## Additional Details
Supervisor, EM ID and Notes are inside the expandable Additional Details section.

## Monthly Excel export
Choose the required month and export one monthly worksheet generated directly from records saved in the app. No company Excel import is required. The workbook includes case details in columns A–M and a Month Summary in O–P. Remaining and Payment Status are formula-driven; blank rows remain visually empty. Data and summary cells are center-aligned for supervisor review.

## Data safety
Records are saved to phone storage after every add, update, delete or restore, and a backup copy is refreshed after each successful save. If saved data cannot be read, or is damaged, the app blocks saving, deleting and exporting, never overwrites the stored data, and offers Retry, Restore Backup or Start Empty (copies of the damaged data and previous backup are kept).

## Run
Install dependencies with `npm install`, then start Expo with `npx expo start`.

Run the automated storage and Excel tests with `npm test`.

See `FINAL_QA_REPORT.md` for checks performed and limitations.
