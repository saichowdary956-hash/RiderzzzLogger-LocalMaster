const express = require('express');
const path = require('path');
const app = express();
const ROOT = __dirname;

// Serve the master workbook template once; the browser then keeps its own
// working master copy in IndexedDB on that computer/browser.
app.get('/Daily_tracker.xlsx', (req, res) => {
  res.sendFile(path.join(ROOT, 'Daily_tracker.xlsx'));
});
app.get('/', (req, res) => {
  res.sendFile(path.join(ROOT, 'datalog.html'));
});
app.use((req, res) => {
  res.type('text/plain').send("Don't act smart do hardwork");
});
const PORT = process.env.PORT || 3000;
app.listen(PORT, '0.0.0.0', () => console.log(`Server running on ${PORT}`));
