# Car Run Management v1.5.2

A simple Android-first Car Run case register with local phone storage and selected-month Excel export.

## Main entry fields
Date, Station, Plate Letters, Plate Number, Shortage Amount and Paid Amount.

## Additional Details
Supervisor, EM ID and Notes are inside the expandable Additional Details section.

## Monthly Excel export
Choose the required month and export one monthly worksheet. The company workbook's A–K columns are preserved, Supervisor and EM ID are added in L–M, and the Month Summary is positioned in O–P. Remaining and Payment Status are calculated automatically. Blank rows remain blank and are excluded from case counts.

## Run
Install dependencies with `npm install`, then start Expo with `npx expo start`.

See `FINAL_QA_REPORT.md` for checks performed and limitations.
