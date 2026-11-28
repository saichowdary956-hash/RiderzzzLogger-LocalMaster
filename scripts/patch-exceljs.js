
const fs = require('fs');
const path = require('path');

const entry = require.resolve('exceljs');
const target = path.join(
  path.dirname(entry),
  'xlsx',
  'xform',
  'sheet',
  'worksheet-xform.js'
);

let source = fs.readFileSync(target, 'utf8');

const oldComments = `if (rel.Type === RelType.Comments) {
        model.comments = options.comments[rel.Target].comments;
      }`;

const newComments = `if (rel.Type === RelType.Comments && options.comments && options.comments[rel.Target]) {
        model.comments = options.comments[rel.Target].comments;
      }`;

const oldVml = `if (rel.Type === RelType.VmlDrawing && model.comments && model.comments.length) {
        const vmlComment = options.vmlDrawings[rel.Target].comments;`;

const newVml = `if (rel.Type === RelType.VmlDrawing && model.comments && model.comments.length && options.vmlDrawings && options.vmlDrawings[rel.Target]) {
        const vmlComment = options.vmlDrawings[rel.Target].comments;`;

if (source.includes(oldComments)) {
  source = source.replace(oldComments, newComments);
}

if (source.includes(oldVml)) {
  source = source.replace(oldVml, newVml);
}

if (!source.includes(newComments) || !source.includes(newVml)) {
  throw new Error('ExcelJS compatibility patch failed: expected code was not found.');
}

fs.writeFileSync(target, source, 'utf8');
console.log('Applied ExcelJS comments/VML compatibility patch.');
