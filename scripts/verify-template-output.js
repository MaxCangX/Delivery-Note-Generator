'use strict';

const fs = require('node:fs');
const { createHash } = require('node:crypto');
const { isDeepStrictEqual } = require('node:util');
const ExcelJS = require('exceljs');

const digest = bytes => createHash('sha256').update(bytes).digest('hex');

// The acceptance harness supplies the permitted source-to-output row mappings.
async function verifyTemplateOutput({ source, stored, hash, output, rowTargets, allowedCells }) {
  const sourceBytes = fs.readFileSync(source);
  const differences = [];
  const compare = (location, actual, expected) => {
    if (!isDeepStrictEqual(actual, expected)) differences.push({ location, actual, expected });
  };
  compare('原始文件 SHA-256', digest(sourceBytes), hash);
  compare('数据库原始文件 SHA-256', digest(stored), hash);
  const original = new ExcelJS.Workbook();
  const generated = new ExcelJS.Workbook();
  await Promise.all([original.xlsx.load(sourceBytes), generated.xlsx.readFile(output)]);
  compare('工作表名称及顺序', generated.worksheets.map(sheet => sheet.name), original.worksheets.map(sheet => sheet.name));
  for (const sheet of original.worksheets) {
    const target = generated.getWorksheet(sheet.name);
    if (!target) continue;
    const targetsFor = rowTargets[sheet.name] || (row => [row]);
    const allowed = allowedCells[sheet.name] || new Set();
    const where = location => sheet.name + '!' + location;
    for (const key of ['paperSize', 'orientation', 'margins', 'horizontalCentered', 'verticalCentered']) {
      compare(where(key), target.pageSetup[key], sheet.pageSetup[key]);
    }
    for (let col = 1; col <= sheet.columnCount; col++) {
      compare(where('列宽 ' + col), target.getColumn(col).width, sheet.getColumn(col).width);
    }
    for (let row = 1; row <= sheet.rowCount; row++) {
      for (const targetRow of targetsFor(row)) {
        compare(where('行高 ' + targetRow), target.getRow(targetRow).height, sheet.getRow(row).height);
        for (let col = 1; col <= sheet.columnCount; col++) {
          const before = sheet.getCell(row, col), after = target.getCell(targetRow, col);
          for (const key of ['font', 'border', 'alignment', 'fill', 'numFmt']) {
            compare(where(after.address + ' ' + key), after[key], before[key]);
          }
          if (before.master === before && !allowed.has(before.address)) {
            compare(where(after.address + ' 值'), after.value, before.value);
          }
        }
      }
    }
    const targetMerges = new Set(target.model.merges);
    for (const range of sheet.model.merges) {
      const [from, to] = range.split(':').map(address => sheet.getCell(address));
      for (const row of targetsFor(from.row)) {
        const expected = target.getCell(row, from.col).address + ':' + target.getCell(row + to.row - from.row, to.col).address;
        compare(where('合并 ' + expected), targetMerges.has(expected), true);
      }
    }
    const images = target.getImages().map(image => digest(generated.getImage(image.imageId).buffer));
    for (const image of sheet.getImages()) {
      const imageHash = digest(original.getImage(image.imageId).buffer);
      compare(where('原始图片 ' + imageHash), images.includes(imageHash), true);
    }
  }
  return differences;
}

module.exports = { verifyTemplateOutput };
