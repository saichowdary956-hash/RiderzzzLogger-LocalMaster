
const express = require('express');
const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');

const app = express();
const ROOT = __dirname;
const MASTER_PATH = path.join(ROOT, 'Daily_tracker.xlsx');

app.use(express.json({ limit: '15mb' }));

// Serve ExcelJS browser bundle
app.get('/vendor/exceljs.min.js', (req, res) => {
  const p = path.join(
    ROOT,
    'node_modules',
    'exceljs',
    'dist',
    'exceljs.min.js'
  );

  if (!fs.existsSync(p)) {
    return res.status(503).send(
      'ExcelJS is not installed. Run npm install.'
    );
  }

  res.type('application/javascript').sendFile(p);
});

// Serve master workbook
app.get('/Daily_tracker.xlsx', (req, res) => {
  res.sendFile(MASTER_PATH);
});

// Serve Riderzzz Logger
app.get('/', (req, res) => {
  res.sendFile(path.join(ROOT, 'datalog.html'));
});

// CSV parser
function parseCSV(text) {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        quoted = false;
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      quoted = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\n') {
      row.push(field.replace(/\r$/, ''));
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length || row.length) {
    row.push(field.replace(/\r$/, ''));
    rows.push(row);
  }

  return rows;
}

function dateValue(value) {
  if (!value) return null;

  const s = String(value).trim();
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);

  const d = m
    ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]))
    : new Date(s);

  return Number.isNaN(d.getTime()) ? null : d;
}

function durationDays(value) {
  const m = String(value || '')
    .trim()
    .match(/^(\d+):([0-5]?\d):([0-5]?\d)$/);

  return m
    ? (
        Number(m[1]) * 3600 +
        Number(m[2]) * 60 +
        Number(m[3])
      ) / 86400
    : null;
}

// Convert CSV data into Excel row data
function parseSession(csvText) {
  const rows = parseCSV(csvText);
  const meta = {};

  for (const r of rows) {
    if (r.length >= 2 && r[0]) {
      meta[String(r[0]).trim().toLowerCase().replace(/:$/, '')] =
        r[1] || '';
    }
  }

  const out = {};

  const aliases = {
    'driver': 'Driver',
    'annotator': 'Annotator',
    'date': 'Date',
    'vehicle': 'Vehicle',
    'rsu startdate': 'RSU Start Date',
    'rsu no': 'RSU Number',
    'rsu storage': 'RSU Storage %',
    'drive id': 'Drive ID',
    'route no': 'Route',
    'session starttime': 'Drive Cycle Start Time',
    'session endtime': 'Drive Cycle End Time',
    'overall sessiontime': 'Drive cycle minutes',
    'comments': 'Comments'
  };

  for (const [source, target] of Object.entries(aliases)) {
    const value = meta[source];

    if (value !== undefined && value !== '') {
      out[target] = value;
    }
  }

  if (out.Date) out.Date = dateValue(out.Date);

  if (out['RSU Start Date']) {
    out['RSU Start Date'] = dateValue(out['RSU Start Date']);
  }

  if (out['Drive cycle minutes']) {
    const d = durationDays(out['Drive cycle minutes']);

    if (d !== null) {
      out['Drive cycle minutes'] = d;
    } else {
      delete out['Drive cycle minutes'];
    }
  }

  const groupAliases = {
    weather: 'Weather',
    roadtype: 'Road Type',
    road: 'Road Type',
    lighting: 'Lighting',
    traffic: 'Traffic',
    speed: 'Speed'
  };

  const targets = {
    sunny: 'Sunny',
    lowsun: 'Low Sun',
    cloudy: 'Cloudy',
    rain: 'Rain',
    fog: 'Fog',
    snow: 'Snow',

    city: 'City (intense traffic)',
    country: 'Country',
    highway: 'Highway',
    construction: 'Construction Site',
    constructionsite: 'Construction Site',
    tunnel: 'Tunnel',

    day: 'Day',
    dawn: 'Dawn',
    dusk: 'Dusk',
    litnight: 'Lit Night',
    darknight: 'Dark Night',

    flow: 'Flow',
    jam: 'Jam',

    '318mph': '03_18 mph',
    '318': '03_18 mph',
    '1937mph': '18_37 mph',
    '1937': '18_37 mph',
    '3855mph': '37_55 mph',
    '3855': '37_55 mph',
    '5680mph': '55_80 mph',
    '5680': '55_80 mph',
    '81155mph': '81_155 mph',
    '81155': '81_155 mph'
  };

  const head = rows.findIndex(r =>
    r.some(c =>
      groupAliases[
        String(c || '').toLowerCase().replace(/[^a-z]/g, '')
      ]
    )
  );

  if (head < 0) {
    throw new Error('CSV category header row was not found.');
  }

  const positions = {};

  rows[head].forEach((c, i) => {
    const g =
      groupAliases[
        String(c || '').toLowerCase().replace(/[^a-z]/g, '')
      ];

    if (g) positions[g] = i;
  });

  for (let r = head + 1; r < rows.length; r++) {
    for (const [group, p] of Object.entries(positions)) {
      const condition = rows[r][p] || '';
      const duration = rows[r][p + 1] || '';

      const key = String(condition)
        .toLowerCase()
        .replace(/[^a-z0-9]/g, '');

      const col = targets[key];
      const value = durationDays(duration);

      if (col && value !== null) {
        out[col] = (out[col] || 0) + value;
      }
    }
  }

  return out;
}

// Prevent simultaneous exports from overwriting each other
let writeQueue = Promise.resolve();

async function appendCSVToMaster(csvText) {
  const report = parseSession(csvText);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(MASTER_PATH);

  const sheet = workbook.getWorksheet('DailyTracker');

  if (!sheet) {
    throw new Error(
      'DailyTracker worksheet was not found in Daily_tracker.xlsx.'
    );
  }

  const headers = new Map();

  sheet.getRow(1).eachCell((cell, col) => {
    if (
      cell.value != null &&
      !headers.has(String(cell.value).trim())
    ) {
      headers.set(String(cell.value).trim(), col);
    }
  });

  for (const required of [
    'Driver',
    'Annotator',
    'Drive ID',
    'Drive cycle minutes'
  ]) {
    if (!headers.has(required)) {
      throw new Error(
        `Required master workbook column is missing: ${required}`
      );
    }
  }

  // Find TOTAL row
  let totalRow = null;

  for (let r = 2; r <= sheet.rowCount; r++) {
    if (
      String(sheet.getCell(r, 1).value || '')
        .trim()
        .toUpperCase() === 'TOTAL'
    ) {
      totalRow = r;
      break;
    }
  }

  // Insert new session above TOTAL
  const insertAt = totalRow || sheet.rowCount + 1;

  if (totalRow) {
    sheet.spliceRows(totalRow, 0, []);
  }

  const newRow = sheet.getRow(insertAt);
  const styleSource = sheet.getRow(Math.max(2, insertAt - 1));

  // Copy existing row formatting
  for (let c = 1; c <= sheet.columnCount; c++) {
    const src = styleSource.getCell(c);
    const dst = newRow.getCell(c);

    if (src.hasStyle) {
      dst.style = { ...src.style };
    }

    if (src.numFmt) {
      dst.numFmt = src.numFmt;
    }
  }

  // Populate matching Excel columns
  for (const [name, value] of Object.entries(report)) {
    const col = headers.get(name);

    if (!col) continue;

    const cell = newRow.getCell(col);
    cell.value = value;

    if (name === 'Date' || name === 'RSU Start Date') {
      cell.numFmt = 'm/d/yyyy';
    }

    if (
      name === 'Drive cycle minutes' ||
      [
        'Sunny', 'Low Sun', 'Cloudy', 'Rain', 'Fog', 'Snow',
        'City (intense traffic)', 'Country', 'Highway',
        'Construction Site', 'Tunnel',
        'Day', 'Dawn', 'Dusk', 'Lit Night', 'Dark Night',
        'Flow', 'Jam',
        '03_18 mph', '18_37 mph', '37_55 mph',
        '55_80 mph', '81_155 mph'
      ].includes(name)
    ) {
      cell.numFmt = '[h]:mm:ss';
    }
  }

  newRow.commit?.();

  // Refresh TOTAL formulas
  if (totalRow) {
    const newTotalRow = totalRow + 1;

    for (let c = 17; c <= 40; c++) {
      const cell = sheet.getCell(newTotalRow, c);
      const letter = sheet.getColumn(c).letter;

      cell.value = {
        formula: `SUM(${letter}2:${letter}${newTotalRow - 1})`
      };

      cell.numFmt = '[h]:mm:ss';
    }
  }

  // Save safely using a temporary file
  const tempPath = MASTER_PATH + '.tmp';

  await workbook.xlsx.writeFile(tempPath);
  await fs.promises.rename(tempPath, MASTER_PATH);

  return {
    row: insertAt,
    report
  };
}

// Button endpoint: Export to Daily Tracker
app.post('/api/export', (req, res) => {
  const csvText = req.body && req.body.csvText;

  if (typeof csvText !== 'string' || !csvText.trim()) {
    return res.status(400).json({
      error: 'csvText is required.'
    });
  }

  writeQueue = writeQueue
    .catch(() => {})
    .then(() => appendCSVToMaster(csvText));

  writeQueue
    .then(result => {
      res.json({
        success: true,
        appendedRow: result.row,
        message:
          `CSV data appended to DailyTracker row ${result.row}.`
      });
    })
    .catch(err => {
      console.error('Master workbook update failed:', err);

      res.status(500).json({
        error: err.message || 'Master workbook update failed.'
      });
    });
});

// Handle unknown routes
app.use((req, res) => {
  res.status(404).type('text/plain').send('Not found');
});

const PORT = process.env.PORT || 3000;

app.listen(PORT, '0.0.0.0', () => {
  console.log(`Riderzzz Logger running on port ${PORT}`);
});
