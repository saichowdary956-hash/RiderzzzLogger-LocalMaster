RIDERZZZ LOGGER — SERVER-SIDE MASTER DAILY TRACKER UPDATE

WHAT THIS VERSION DOES
There are now two separate buttons at the bottom of Riderzzz Logger:
1. Export CSV: downloads the session CSV only.
2. Export to Daily Tracker: sends the current session's complete CSV data to POST /api/export on this Express server.
3. The server reads the existing Daily_tracker.xlsx, maps the CSV metadata and category durations to the DailyTracker columns, inserts one new row immediately above TOTAL, refreshes the TOTAL formulas, and saves Daily_tracker.xlsx on disk.
4. The app confirms the exact row number appended. Earlier rows are retained; duplicate Drive IDs are not rejected.

IMPORTANT
- The master workbook is now updated on the computer running this Node server. It is not merely a browser IndexedDB copy.
- Use the app through http://localhost:3000 after starting this server. Do not open datalog.html directly from File Explorer.
- Keep Daily_tracker.xlsx in this project folder. Back it up periodically.
- Fields not present in the exported CSV (for example State/City, Start Point, End Point, Calendar Week, and review/status columns) are left blank in the master row. The fields present in the CSV, including Driver, Annotator, Date, Vehicle, RSU details, Drive ID, Route, session start/end, overall session duration, Comments, and all category durations, are mapped where matching columns exist.
- This local setup writes to the workbook on this computer only. A Render deployment does not automatically share this local file, and Render's ordinary filesystem may be ephemeral. For a multi-user shared master workbook, use persistent storage or a database-backed import service.

SETUP (Windows / VS CODE)
1. Extract this folder to a permanent location.
2. Open this folder in VS Code.
3. Open Terminal > New Terminal.
4. Run: npm install
5. Run: npm start
6. Open: http://localhost:3000
7. Fill out a test session.
8. Click Export CSV if you want a separate CSV download.
9. Click Export to Daily Tracker to append the current session as one row in Daily_tracker.xlsx.
10. Confirm the success alert gives the appended row number.
9. Stop the server with Ctrl+C before replacing or manually editing Daily_tracker.xlsx.

VERIFY THE MASTER FILE
- After a successful export, open the Daily_tracker.xlsx file in this same project folder.
- Look in the DailyTracker sheet at the reported row number. The new session should appear above TOTAL.
- Close Excel before exporting again if Excel has the workbook open, because Excel may lock the file on Windows.

TROUBLESHOOTING
- If the page says /api/export failed, confirm the terminal still shows the server running and that you opened http://localhost:3000.
- If npm start reports a missing module, run npm install in the project folder.
- If Excel has the workbook open, close it and retry.
- Keep the downloaded CSV as a backup even if the workbook update reports an error.
