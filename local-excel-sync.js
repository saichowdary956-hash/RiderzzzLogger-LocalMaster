
/**
 * Riderzzz Logger - Local Excel Sync
 * Run: node apply-local-excel-sync.js
 */

const fs = require('fs');
const path = require('path');

const file = path.join(process.cwd(), 'datalog.html');

if (!fs.existsSync(file)) {
    throw new Error('datalog.html not found. Run from project root.');
}

let html = fs.readFileSync(file, 'utf8');

if (html.includes('LOCAL_MASTER_SYNC_PATCH_V1')) {
    console.log('Patch already installed.');
    process.exit(0);
}

const anchor = `        <div class="action-btns-row">
            <button class="stop-all-btn" onclick="stopAll()">⏹ Stop All</button>
            <button class="export-btn" onclick="exportCSV()">📁 Export CSV</button>
            <button class="daily-tracker-btn" onclick="exportToDailyTracker()">📊 Export to Daily Tracker</button>
        </div>`;

const replacement = `        <div class="action-btns-row">
            <button class="stop-all-btn" onclick="stopAll()">⏹ Stop All</button>
            <button class="export-btn" onclick="exportCSV()">📁 Export CSV</button>
            <button class="daily-tracker-btn" id="exportToTrackerBtn" onclick="exportToDailyTracker()">📊 Append to Local Daily Tracker</button>
        </div>
        <div class="action-btns-row">
            <button class="top-btn" onclick="selectLocalMaster()">Select Local Excel</button>
            <button class="top-btn" onclick="reloadLocalMaster()">Reload Excel Edits</button>
            <button class="top-btn" onclick="downloadLocalMaster()">Download Local Master</button>
            <input id="localMasterPicker" type="file" accept=".xlsx" style="display:none">
        </div>
        <p id="localMasterStatus" style="color:#222">No local workbook selected.</p>`;

if (!html.includes(anchor)) {
    throw new Error('Action buttons section not found.');
}

html = html.replace(anchor, replacement);

const start = html.indexOf('        async function getMasterWorkbook() {');
const update = html.indexOf('        async function updateMasterWorkbook(csvText) {', start);
const exportStart = html.indexOf('        async function exportCSV() {', update);

if (start < 0 || update < 0 || exportStart < 0) {
    throw new Error('Workbook functions not found.');
}

const functions = `        // LOCAL_MASTER_SYNC_PATCH_V1

        async function getSavedLocalHandle() {
            try {
                return await dbGet('masterFileHandle');
            } catch (e) {
                return null;
            }
        }

        async function hasHandlePermission(handle, request) {
            if (!handle) return false;
            const options = {mode:'readwrite'};
            let permission = await handle.queryPermission(options);
            if (permission !== 'granted' && request) {
                permission = await handle.requestPermission(options);
            }
            return permission === 'granted';
        }

        function setLocalMasterStatus(message) {
            const el = document.getElementById('localMasterStatus');
            if (el) el.textContent = message;
        }

        async function validateMasterBlob(blob) {
            const wb = new ExcelJS.Workbook();
            await wb.xlsx.load(await blob.arrayBuffer());
            if (!wb.getWorksheet('DailyTracker')) {
                throw new Error('DailyTracker worksheet not found.');
            }
        }

        async function importLocalMasterFile(file) {
            if (!file) return;
            const blob = new Blob(
                [await file.arrayBuffer()],
                {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}
            );
            await validateMasterBlob(blob);
            await dbPut('masterWorkbook', blob);
            setLocalMasterStatus('Loaded: ' + file.name);
            alert('Local Daily Tracker loaded successfully.');
        }

        async function selectLocalMaster() {
            try {
                if (window.showOpenFilePicker) {
                    const [handle] = await window.showOpenFilePicker({
                        multiple:false,
                        types:[{
                            description:'Excel workbook',
                            accept:{
                                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']
                            }
                        }]
                    });

                    if (!handle) return;

                    if (!(await hasHandlePermission(handle, true))) {
                        throw new Error('Read/write permission not granted.');
                    }

                    await importLocalMasterFile(await handle.getFile());
                    await dbPut('masterFileHandle', handle);
                    setLocalMasterStatus('Connected to selected Excel file.');
                } else {
                    document.getElementById('localMasterPicker').click();
                }
            } catch (e) {
                if (e.name !== 'AbortError') alert(e.message || e);
            }
        }

        async function reloadLocalMaster() {
            const handle = await getSavedLocalHandle();

            if (handle && await hasHandlePermission(handle, true)) {
                await importLocalMasterFile(await handle.getFile());
                return;
            }

            document.getElementById('localMasterPicker').click();
        }

        async function downloadLocalMaster() {
            const blob = await dbGet('masterWorkbook');

            if (!blob) {
                alert('Select your Excel workbook first.');
                return;
            }

            downloadBlob(blob, 'Daily_tracker_Local_Master.xlsx');
        }

        async function getMasterWorkbook() {
            if (!window.ExcelJS) {
                throw new Error('ExcelJS library did not load.');
            }

            let blob = null;
            const handle = await getSavedLocalHandle();

            if (handle && await hasHandlePermission(handle, false)) {
                const file = await handle.getFile();
                blob = new Blob(
                    [await file.arrayBuffer()],
                    {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}
                );
                await dbPut('masterWorkbook', blob);
            }

            if (!blob) blob = await dbGet('masterWorkbook');

            if (!blob) {
                const response = await fetch('/Daily_tracker.xlsx', {cache:'no-store'});
                if (!response.ok) {
                    throw new Error('Select your local Daily Tracker workbook first.');
                }
                blob = await response.blob();
                await dbPut('masterWorkbook', blob);
            }

            const wb = new ExcelJS.Workbook();
            await wb.xlsx.load(await blob.arrayBuffer());

            if (!wb.getWorksheet('DailyTracker')) {
                throw new Error('DailyTracker worksheet not found.');
            }

            return wb;
        }

        async function saveUpdatedLocalMaster(blob) {
            await dbPut('masterWorkbook', blob);

            const handle = await getSavedLocalHandle();

            if (handle && await hasHandlePermission(handle, false)) {
                const writable = await handle.createWritable();
                await writable.write(blob);
                await writable.close();
                return 'file';
            }

            return 'browser';
        }

        async function updateMasterWorkbook(csvText) {
            const report = parseReport(csvText);
            const wb = await getMasterWorkbook();
            const ws = wb.getWorksheet('DailyTracker');
            const headerMap = {};

            ws.getRow(1).eachCell((cell, col) => {
                if (cell.value != null) {
                    headerMap[String(cell.value).trim()] = col;
                }
            });

            if (!headerMap['Driver'] ||
                !headerMap['Drive ID'] ||
                !headerMap['Drive cycle minutes']) {
                throw new Error('Expected DailyTracker headers are missing.');
            }

            const totalRow = (() => {
                for (let r=2; r<=ws.rowCount; r++) {
                    if (String(ws.getCell(r,1).value || '').trim().toUpperCase() === 'TOTAL') {
                        return r;
                    }
                }
                return null;
            })();

            const insertAt = totalRow || ws.rowCount + 1;

            if (totalRow) ws.spliceRows(totalRow, 0, []);

            const row = ws.getRow(insertAt);

            Object.entries(report).forEach(([name,value]) => {
                const col = headerMap[name];
                if (col) row.getCell(col).value = value;
            });

            Object.keys(report).forEach(name => {
                const col = headerMap[name];
                if (col && (name === 'Drive cycle minutes' ||
                    ['Sunny','Low Sun','Cloudy','Rain','Fog','Snow',
                    'City (intense traffic)','Country','Highway',
                    'Construction Site','Tunnel','Day','Dawn','Dusk',
                    'Lit Night','Dark Night','Flow','Jam','03_18 mph',
                    '18_37 mph','37_55 mph','55_80 mph','81_155 mph'].includes(name))) {
                    row.getCell(col).numFmt = '[h]:mm:ss';
                }
            });

            ['Date','RSU Start Date'].forEach(name => {
                if (headerMap[name] && report[name]) {
                    row.getCell(headerMap[name]).numFmt = 'm/d/yyyy';
                }
            });

            row.commit?.();

            const newTotal = totalRow ? totalRow + 1 : null;

            if (newTotal) {
                for (let c=17; c<=40; c++) {
                    const cell = ws.getCell(newTotal,c);
                    const letter = ws.getColumn(c).letter;
                    cell.value = {
                        formula: 'SUM(' + letter + '2:' + letter + (newTotal-1) + ')'
                    };
                    cell.numFmt = '[h]:mm:ss';
                }
            }

            const buffer = await wb.xlsx.writeBuffer();
            const blob = new Blob([buffer], {
                type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });

            const destination = await saveUpdatedLocalMaster(blob);
            return {blob, destination, row:insertAt};
        }

`;

html = html.slice(0, start) + functions + html.slice(exportStart);

const exportPattern = /        async function exportToDailyTracker\\(\\) \\{[\\s\\S]*?\\n        \\}\\n\\n        \\/\\/ ========== DISPLAY LOOP ==========/;

const newExport = `        async function exportToDailyTracker() {
            const button = document.getElementById('exportToTrackerBtn');
            if (button) button.disabled = true;

            try {
                const result = await updateMasterWorkbook(makeSessionCSV());

                if (result.destination === 'file') {
                    alert('Local Daily Tracker updated. New row: ' + result.row);
                    setLocalMasterStatus('Saved directly to your Excel file.');
                } else {
                    downloadBlob(result.blob, 'Daily_tracker_Local_Master.xlsx');
                    alert('Updated browser copy. Downloaded the new master workbook. Replace your old workbook with this file.');
                    setLocalMasterStatus('Updated browser copy; download the latest master.');
                }
            } catch (e) {
                alert('Daily Tracker update failed: ' + (e.message || e));
            } finally {
                if (button) button.disabled = false;
            }
        }

        // ========== DISPLAY LOOP ==========`; 

if (!exportPattern.test(html)) {
    throw new Error('Export function not found.');
}

html = html.replace(exportPattern, newExport);

const handler = `
        document.getElementById('localMasterPicker')?.addEventListener('change', async function(event) {
            try {
                await importLocalMasterFile(event.target.files[0]);
            } catch (e) {
                alert('Workbook import failed: ' + (e.message || e));
            }
        });
`;

html = html.replace(
    '        // ========== INITIALIZE ==========',
    handler + '\\n        // ========== INITIALIZE =========='
);

fs.copyFileSync(file, file + '.bak');
fs.writeFileSync(file, html, 'utf8');

console.log('Local Excel Sync patch applied.');
console.log('Backup created: datalog.html.bak');
`;

fs.writeFileSync(file, html, 'utf8');
