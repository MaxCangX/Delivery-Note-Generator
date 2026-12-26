'use strict';

const ExcelJS = require('exceljs');
const { ValidationError } = require('../../shared/contracts');
const { customerDelivery } = require('./customer-workbook');
const { mappedValue } = require('./mapped-values');
const { sumColumn } = require('../excel/column-total');

const clone = value => value ? JSON.parse(JSON.stringify(value)) : value;

function shiftedAddress(address, insertAt, count) {
  if (!address || !count) return address;
  return address.replace(/([A-Z]{1,3})(\d+)/, (_match, column, row) =>
    column + (Number(row) >= insertAt ? Number(row) + count : Number(row)));
}

async function generateMappedDeliveryWorkbook(version, model) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(version.workbook_blob);
  const mapping = version.mapping;
  const sheet = workbook.getWorksheet(mapping.sheetName);
  if (!sheet) throw new ValidationError('Mapped worksheet no longer exists', 'mapping.sheetName');
  if (mapping.profile) {
    customerDelivery(sheet, mapping, model);
    return require('./write-workbook').writeWorkbook(workbook, version.workbook_blob);
  }
  const detail = mapping.detail;
  const start = detail.startRow;
  const footer = detail.footerStartRow;
  const capacity = footer - start;
  if (capacity < 1) throw new ValidationError('Template has no safe detail expansion region', 'mapping.detail');
  const extra = Math.max(0, model.lines.length - capacity);
  const offsets = [0];
  if (detail.repeatStartRow !== undefined) {
    if (extra) throw new ValidationError('记录超出联单容量，请减少明细或扩大模板中的联单区。', 'mapping.detail');
    const offset = detail.repeatStartRow - start;
    const targets = [...Object.values(mapping.cells || {}), ...Object.values(mapping.totals || {})].filter(Boolean);
    const mappedRows = targets.map(address => sheet.getCell(address).row);
    const first = Math.min(start, ...mappedRows);
    const last = Math.max(footer - 1, ...mappedRows);
    if (first + offset <= last || last + offset > sheet.rowCount) {
      throw new ValidationError('第二联超出模板范围或与首联填充位置重叠。', 'mapping.detail.repeatStartRow');
    }
    offsets.push(offset);
  }
  for (const merge of sheet.model.merges) {
    const [left, right = left] = merge.split(':');
    if (sheet.getCell(left).row < footer && sheet.getCell(right).row >= footer) {
      throw new ValidationError(`Merged range ${merge} crosses the expansion boundary`, 'mapping.detail');
    }
  }
  if (extra) {
    const prototype = sheet.getRow(start);
    sheet.spliceRows(footer, 0, ...Array.from({ length: extra }, () => []));
    for (let row = footer; row < footer + extra; row++) {
      sheet.getRow(row).height = prototype.height;
      for (let col = 1; col <= sheet.columnCount; col++) {
        sheet.getCell(row, col).style = clone(prototype.getCell(col).style);
      }
    }
  }
  const modelFields = { date: 'deliveryDate', address: 'deliveryAddress' };
  for (const offset of offsets) {
    const set = (address, value) => {
      if (address) sheet.getCell(shiftedAddress(shiftedAddress(address, footer, extra), 1, offset)).value = value;
    };
    for (const [field, address] of Object.entries(mapping.cells || {})) set(address, field.startsWith('import:') ? mappedValue(model.lines[0], field) : model[modelFields[field] || field]);
    for (let index = 0; index < capacity + extra; index++) {
      const line = model.lines[index];
      for (const [field, column] of Object.entries(detail.columns)) {
        sheet.getCell(start + offset + index, column).value = line ? mappedValue(line, field) ?? '' : '';
      }
    }
    for (const field of ['sheets','quantity','netWeight','grossWeight','pcs']) {
      const address = mapping.totals?.[field + 'Cell'];
      const source = mapping.totalSources?.[field] || field;
      if (address) set(address, sumColumn(model.lines.map(line => mappedValue(line, source)), field));
    }
  }
  if (mapping.printArea) sheet.pageSetup.printArea = mapping.printArea;
  if (extra && sheet.pageSetup.printArea) {
    sheet.pageSetup.printArea = sheet.pageSetup.printArea.replace(/([A-Z]+)(\d+)$/, (_match, column, row) => column + (Number(row) + extra));
  }
  return require('./write-workbook').writeWorkbook(workbook, version.workbook_blob);
}

module.exports = { generateMappedDeliveryWorkbook, shiftedAddress };
