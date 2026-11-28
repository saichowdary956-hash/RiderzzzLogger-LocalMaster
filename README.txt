RIDERZZZ LOGGER — LOCAL MASTER WORKBOOK EDITION
================================================

PROJECT CONTENTS
- datalog.html: Riderzzz Logger application UI and session timer logic, based on the supplied Riderzzz Logger source.
- server.js: Node/Express static server plus the master workbook template endpoint.
- Daily_tracker.xlsx: supplied DailyTracker workbook template.
- package.json: Node project dependencies and start script.
- render.yaml: optional Render Blueprint configuration.

EXPORT CSV BUTTON WORKFLOW
1. Builds the current session CSV and immediately triggers its download.
2. Attempts to save a copy of the CSV in IndexedDB in this browser profile.
3. Opens the current master workbook from IndexedDB. On first use it fetches Daily_tracker.xlsx from this app.
4. Maps metadata and category durations into the next row before TOTAL.
5. Preserves existing rows and does not suppress repeated Drive IDs; each export is a new row.
6. Saves the updated workbook to IndexedDB when browser quota permits and downloads it as:
   RideTracker_Master_YYYY-MM-DD_HH-MM-SS_AM-or-PM.xlsx
   The CSV filename uses the same timestamp.

MAPPED FIELDS
Driver, Annotator, Date, Vehicle, Route No, Drive ID, RSU Start Date, RSU Storage %, RSU Number,
Session Starttime, Session Endtime, Overall Sessiontime, Comments, plus Weather, Road Type,
Lighting, Traffic, and Speed duration categories.

INSTALL LOCALLY
1. Install Node.js 18 or newer.
2. Open a terminal in this folder.
3. Run: npm install
4. Run: npm start
5. Open: http://localhost:3000

DEPLOY TO RENDER
1. Create a NEW GitHub repository (for example: riderzzz-logger-local-master).
2. Upload all files/folders from this project root to the repository root.
3. In Render, create a Web Service connected to that repository.
4. Runtime: Node; Build command: npm install; Start command: npm start.
5. Deploy and open the generated onrender.com URL.

IMPORTANT STORAGE / BACKUP NOTES
- The master workbook and CSV backup copies are stored in IndexedDB for this browser profile/device, not on the Render server.
- IndexedDB is persistent but has a browser/device quota. It is not unlimited. If the browser denies storage or reaches quota, CSV download still starts and the updated workbook is still offered as a download, but local persistence may fail; the app displays a warning.
- Different computers or browser profiles have separate local master copies. To move a master to another device, use the downloaded workbook as the source/template in a future import-capable version; this build starts from its bundled template on a new browser profile.
- Do not clear site data if you want to retain the browser's local master and CSV backups.
- Keep external copies of downloaded master workbooks. The download is the durable backup.
- ExcelJS is loaded from jsDelivr CDN. Initial workbook processing requires internet access. If CDN access is blocked, CSV download still occurs but workbook updating will fail.
- Your browser may ask permission for multiple automatic downloads. Allow downloads for this site.

DATA HANDLING
- Duration strings are parsed into Excel time values and formatted as [h]:mm:ss, retaining seconds and allowing totals above 24 hours.
- Missing source values remain blank.
- Every export is treated as a new session row, including repeated Drive IDs.
- Existing template formulas/styles are retained as far as ExcelJS supports them; TOTAL formulas are recalculated for duration columns.

This package is prepared for you to upload. It has not been pushed to GitHub or deployed to Render.
