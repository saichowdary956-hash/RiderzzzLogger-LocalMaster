
const fs = require('fs');
const path = require('path');

// Locate the installed ExcelJS package
const excelJsEntry = require.resolve('exceljs');

// ExcelJS 4.4.0 stores worksheet-xform.js inside the lib directory
const target = path.join(
  path.dirname(excelJsEntry),
  'lib',
  'xlsx',
  'xform',
  'sheet',
  'worksheet-xform.js'
);

console.log('Checking ExcelJS file:', target);

// Verify that the target file exists
if (!fs.existsSync(target)) {
  throw new Error(
    'ExcelJS worksheet-xform.js not found. ' +
    'Please verify the installed ExcelJS package structure.'
  );
}

// Read the original ExcelJS source
let source = fs.readFileSync(target, 'utf8');

// Original comments handling
const oldComments = `if (rel.Type === RelType.Comments) {
        model.comments = options.comments[rel.Target].comments;
      }`;

// Safe comments handling
const newComments = `if (rel.Type === RelType.Comments && options.comments && options.comments[rel.Target]) {
        model.comments = options.comments[rel.Target].comments;
      }`;

// Original VML handling
const oldVml = `if (rel.Type === RelType.VmlDrawing && model.comments && model.comments.length) {
        const vmlComment = options.vmlDrawings[rel.Target].comments;`;

// Safe VML handling
const newVml = `if (rel.Type === RelType.VmlDrawing && model.comments && model.comments.length && options.vmlDrawings && options.vmlDrawings[rel.Target]) {
        const vmlComment = options.vmlDrawings[rel.Target].comments;`
;

// Apply comments patch if needed
if (source.includes(oldComments)) {
  source = source.replace(oldComments, newComments);
  console.log('Comments compatibility patch applied.');
} else if (source.includes(newComments)) {
  console.log('Comments patch already exists.');
} else {
  throw new Error(
    'Could not find expected ExcelJS comments code. No changes saved.'
  );
}

// Apply VML patch if needed
if (source.includes(oldVml)) {
  source = source.replace(oldVml, newVml);
  console.log('VML compatibility patch applied.');
} else if (source.includes(newVml)) {
  console.log('VML patch already exists.');
} else {
  throw new Error(
    'Could not find expected ExcelJS VML code. No changes saved.'
  );
}

// Save the patched ExcelJS file
fs.writeFileSync(target, source, 'utf8');

console.log('------------------------------------------');
console.log('ExcelJS compatibility patch completed.');
console.log('Comments and VML handling are now protected.');
console.log('------------------------------------------');
