
const fs = require('fs');
const path = require('path');

const entry = require.resolve('exceljs');

const target = path.join(
    path.dirname(entry),
    'lib',
    'xlsx',
    'xform',
    'sheet',
    'worksheet-xform.js'
);

if (!fs.existsSync(target)) {
    throw new Error('ExcelJS worksheet-xform.js not found: ' + target);
}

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
} else if (!source.includes(newComments)) {
    throw new Error('Could not find expected ExcelJS comments code.');
}

if (source.includes(oldVml)) {
    source = source.replace(oldVml, newVml);
} else if (!source.includes(newVml)) {
    throw new Error('Could not find expected ExcelJS VML code.');
}

fs.writeFileSync(target, source, 'utf8');

console.log('ExcelJS compatibility patch applied successfully.');
