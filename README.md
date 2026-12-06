# Car Run Management v1.5.2

A simple Android-first Car Run case register with local phone storage and selected-month Excel export.

## Main entry fields
Date, Station, Plate Letters, Plate Number, Shortage Amount and Paid Amount.

## Additional Details
Supervisor, EM ID and Notes are inside the expandable Additional Details section.

## Monthly Excel export
Choose the required month and export one monthly worksheet generated directly from records saved in the app. No company Excel import is required. The workbook includes case details in columns A–M and a Month Summary in O–P. Remaining and Payment Status are formula-driven; blank rows remain visually empty. Data and summary cells are center-aligned for supervisor review.

## Run
Install dependencies with `npm install`, then start Expo with `npx expo start`.

See `FINAL_QA_REPORT.md` for checks performed and limitations.
