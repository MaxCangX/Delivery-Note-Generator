'use strict';

const masterFields = new Map(require('../../shared/master-fields'));
const { SSF } = require('xlsx');
const { getCustomerProfile, businessValues } = require('./customer-profiles');
const { mappedValue } = require('./mapped-values');

function labelCells(sheet, mapping) {
  const entries = mapping.profile
    ? Object.entries(getCustomerProfile(mapping.profile, 'label').cells)
    : Object.entries(mapping.label.cells).filter(([, address]) => address).map(([key, address]) => [address, key]);
  const occupied = new Set(entries.map(([address]) => sheet.getCell(address).master.address));
  return entries.map(([address, key]) => {
    const cell = sheet.getCell(address).master;
    let name = mapping.fieldLabels?.[key] || '';
    for (let col = cell.col - 1; col > 0 && !name; col--) {
      const candidate = sheet.getCell(cell.row, col).master;
      if (!occupied.has(candidate.address) && candidate.row === cell.row) name = candidate.text.trim();
    }
    if (!/[\u3400-\u9fff]/.test(name)) name = key.startsWith('import:') ? key.slice(7) : masterFields.get(key) || ({ productCode: '物料编码', companyName: '公司名称' })[key] || name;
    return { key, name: name.replace(/\s+/g, '').replace(/[:：]$/, ''), cell };
  }).sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col);
}

function visibleLabelValue(cell, value) {
  if (value == null) return '';
  if (value instanceof Date) {
    const serial = value.valueOf() / 86_400_000 + (cell.date1904 ? 24107 : 25569);
    return SSF.format(cell.numFmt || 'yyyy-mm-dd', serial, { date1904: cell.date1904 });
  }
  if (typeof value === 'object') return visibleLabelValue(cell,
    value.result ?? value.richText?.map(part => part.text).join('') ?? value.text);
  if (typeof value === 'number' && cell.numFmt) return SSF.format(cell.numFmt, value);
  return String(value);
}

function resolveLabelFields(sheet, mapping, parameters, label, cells = labelCells(sheet, mapping)) {
  const values = mapping.profile ? businessValues(mapping, parameters, label) : label;
  return cells.map(({ key, name, cell }) => {
    const value = mapping.profile ? values[key] : mappedValue(values, key);
    return { key, name, address: cell.address, value: value == null || value === '' ? cell.value : value,
      numFmt: cell.numFmt, date1904: sheet.workbook.properties.date1904 };
  });
}

function labelQrText(fields) {
  return fields.filter(({ name }) => name).map(({ name, value, numFmt, date1904 }) =>
    name + '：' + visibleLabelValue({ numFmt, date1904 }, value)).join('\n');
}

module.exports = { labelCells, visibleLabelValue, resolveLabelFields, labelQrText };
