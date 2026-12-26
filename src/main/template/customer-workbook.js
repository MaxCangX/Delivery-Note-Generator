'use strict';

const { ValidationError } = require('../../shared/contracts');
const { getCustomerProfile, businessValues } = require('./customer-profiles');
const { EMU_PER_PIXEL, columnPixels, rowPixels } = require('../excel/dimensions');
const { sumColumn } = require('../excel/column-total');

function captureRows(sheet, start, end) {
  return Array.from({ length: end - start + 1 }, (_, index) => {
    const row = sheet.getRow(start + index);
    return { height: row.height, cells: Array.from({ length: sheet.columnCount }, (_, c) => {
      const cell = row.getCell(c + 1);
      return { value: cell.isMerged && cell.master !== cell ? null : cell.value, style: structuredClone(cell.style) };
    }) };
  });
}

function writeRows(sheet, start, rows) {
  rows.forEach((source, index) => {
    const row = sheet.getRow(start + index);
    row.height = source.height;
    source.cells.forEach((entry, c) => {
      const cell = row.getCell(c + 1);
      cell.value = entry.value;
      cell.style = structuredClone(entry.style);
    });
  });
}

function mergedAt(sheet, start, end) {
  return sheet.model.merges.map(range => range.split(':').map(address => sheet.getCell(address)))
    .filter(([first, last]) => first.row >= start && last.row <= end)
    .map(([first, last]) => [first.row, first.col, last.row, last.col]);
}

function mergeRows(sheet, ranges, offset) {
  for (const [r1, c1, r2, c2] of ranges) sheet.mergeCellsWithoutStyle(r1 + offset, c1, r2 + offset, c2);
}

function writeDetail(sheet, lines, columns, start, capacity, bindings) {
  for (let index = 0; index < capacity; index++) {
    columns.forEach((field, ci) => {
      if (bindings?.[field]?.type !== 'original') sheet.getCell(start + index, ci + 1).value = lines[index]?.[field] ?? null;
    });
  }
}

function customerDelivery(sheet, mapping, model) {
  const profile = getCustomerProfile(mapping.profile, 'delivery_note');
  const [start, footer, end] = profile.rows;
  const parameters = { ...model.business, context: { ...model.business?.context, rows: model.lines } };
  const lines = model.lines.map(line => businessValues(mapping, parameters, line));
  if (profile.id === 'layoutC-delivery') {
    const copies = mapping.singleCopy ? 1 : 2;
    const blockHeight = copies === 2 ? 53 : 25;
    const rows = captureRows(sheet, 1, blockHeight), merges = mergedAt(sheet, 1, blockHeight);
    if (copies === 1) {
      for (const range of [...sheet.model.merges]) if (sheet.getCell(range.split(':')[0]).row > blockHeight) sheet.unMergeCells(range);
      sheet.spliceRows(blockHeight + 1, sheet.rowCount - blockHeight);
    }
    const capacity = footer - start;
    for (let i = 0; i * capacity < lines.length; i++) {
      const offset = i * blockHeight;
      if (i) { writeRows(sheet, offset + 1, rows); mergeRows(sheet, merges, offset); }
      const pageLines = lines.slice(i * capacity, (i + 1) * capacity);
      for (let copy = 0; copy < copies; copy++) {
        const shift = offset + 28 * copy;
        writeDetail(sheet, pageLines, profile.columns, shift + start, capacity, mapping.bindings);
        sheet.getCell(shift + 2, 3).value = '日期: ' + model.deliveryDate;
        sheet.getCell(shift + 19, 1).value = '厂商：' + model.senderName;
        sheet.getCell(shift + 22, 1).value = '送货人员：' + model.senderContact;
      }
      if ((i + 1) * capacity < lines.length) sheet.getRow(offset + blockHeight).addPageBreak();
    }
    sheet.pageSetup.printArea = 'A1:K' + blockHeight * Math.ceil(lines.length / capacity);
    return;
  }
  const count = Math.max(footer - start, lines.length);
  const extra = count - (footer - start);
  if (extra) {
    const footerRows = captureRows(sheet, footer, end), merges = mergedAt(sheet, footer, end);
    for (const range of [...sheet.model.merges]) if (sheet.getCell(range.split(':')[0]).row >= footer) sheet.unMergeCells(range);
    const prototype = captureRows(sheet, start, start)[0];
    sheet.spliceRows(footer, 0, ...Array.from({ length: extra }, () => []));
    writeRows(sheet, footer, Array.from({ length: extra }, () => prototype));
    writeRows(sheet, footer + extra, footerRows);
    mergeRows(sheet, merges, extra);
  }
  writeDetail(sheet, lines, profile.columns, start, count, mapping.bindings);
  const layoutA = profile.id === 'layoutA-delivery';
  const set = (address, value) => { sheet.getCell(address).value = value; };
  set(layoutA ? 'A2' : 'B2', (layoutA ? '收货单位：' : '') + model.recipientName);
  set(layoutA ? 'I2' : 'J2', layoutA ? '日期：' + model.deliveryDate : new Date(model.deliveryDate + 'T00:00:00Z'));
  set(layoutA ? 'L2' : 'M2', (layoutA ? '单据编号：' : '') + model.noteNumber);
  set('A' + (footer + extra + 1), '送货单位及经手人：' + model.senderName + ' ' + model.senderContact);
  set('A' + (footer + extra + 2), '收货单位及经手人：' + model.recipientName + ' ' + model.recipientContact);
  set('A' + (footer + extra + 3), '收货地址：' + model.deliveryAddress);
  for (const [address, key] of Object.entries(profile.totals)) {
    const binding = mapping.bindings?.[key]?.type;
    if (binding !== 'original') set(address.replace(/\d+$/, row => Number(row) + extra),
      binding === 'sum' ? lines[0]?.[key] : sumColumn(lines.map(line => line[key]), key));
  }
  if (sheet.pageSetup.printArea) sheet.pageSetup.printArea = sheet.pageSetup.printArea.replace(/\d+$/, row => Number(row) + extra);
}

function validateQrRange(sheet, profile, qr) {
  const first = sheet.getCell(qr.startCell), last = sheet.getCell(qr.endCell);
  if (last.row > profile.end || last.row < first.row || last.col < first.col || last.col > 30) {
    throw new ValidationError('二维码区域须位于同一张标签的有效范围内。', 'qrRange');
  }
  for (let row = first.row; row <= last.row; row++) {
    for (let col = first.col; col <= last.col; col++) {
      const cell = sheet.getCell(row, col), master = cell.isMerged ? cell.master : cell;
      if (profile.id === 'layoutB-label' && master.address === 'F2' && first.address === 'F2' && last.address === 'F4') continue;
      if (master.value != null || Object.hasOwn(profile.cells, master.address)) {
        throw new ValidationError('二维码区域与模板现有字段重叠。', 'qrRange');
      }
    }
  }
}

function qrPlacement(sheet, first, last, desired) {
  const columnWidth = col => columnPixels(sheet, col);
  const rowHeight = row => rowPixels(sheet, row);
  let width = 0, height = 0;
  for (let col = first.col; col <= last.col; col++) width += columnWidth(col);
  for (let row = first.row; row <= last.row; row++) height += rowHeight(row);
  const size = Math.floor(Math.min(width, height, desired) - 8);
  if (size < 50) throw new ValidationError('二维码区域太小。', 'qrRange');
  function anchor(index, offset, span, maximum) {
    while (index < maximum && offset >= span(index)) offset -= span(index++);
    return [index - 1, Math.round(offset * EMU_PER_PIXEL)];
  }
  const [nativeCol, nativeColOff] = anchor(first.col, (width - size) / 2, columnWidth, last.col);
  const [nativeRow, nativeRowOff] = anchor(first.row, (height - size) / 2, rowHeight, last.row);
  return { tl: { nativeCol, nativeColOff, nativeRow, nativeRowOff },
    ext: { width: size, height: size }, editAs: 'oneCell' };
}

function fitQrSize(sheet, first, last, desired) {
  return qrPlacement(sheet, first, last, desired).ext.width;
}

function customerLabels(workbook, sheet, mapping, model) {
  const profile = getCustomerProfile(mapping.profile, 'label');
  const end = profile.end, rows = captureRows(sheet, 1, end), merges = mergedAt(sheet, 1, end);
  const columns = sheet.columnCount;
  const qr = labelQrRange(mapping);
  if (qr) validateQrRange(sheet, profile, qr);
  const tailEnd = Math.max(end, sheet.rowCount);
  const offsetOfLastLabel = (end + 1) * (model.labels.length - 1);
  const originalPrintArea = sheet.pageSetup.printArea;
  if (offsetOfLastLabel && tailEnd > end) {
    const tail = captureRows(sheet, end + 1, tailEnd);
    const tailMerges = mergedAt(sheet, end + 1, tailEnd);
    for (const [r1, c1, r2, c2] of tailMerges) sheet.unMergeCells(r1, c1, r2, c2);
    sheet.spliceRows(end + 1, tailEnd - end);
    writeRows(sheet, end + 1 + offsetOfLastLabel, tail);
    mergeRows(sheet, tailMerges, offsetOfLastLabel);
    for (const { range } of sheet.getImages()) {
      if (range.tl.nativeRow >= end) {
        range.tl.nativeRow += offsetOfLastLabel;
        if (range.br) range.br.nativeRow += offsetOfLastLabel;
      }
    }
  }
  for (const [index, label] of model.labels.entries()) {
    const offset = index * (end + 1);
    if (index) { writeRows(sheet, offset + 1, rows); mergeRows(sheet, merges, offset); }
    if (label.resolvedFields) {
      for (const { address, value } of label.resolvedFields) {
        const base = sheet.getCell(address);
        sheet.getCell(base.row + offset, base.col).value = value ?? null;
      }
    } else {
      const values = businessValues(mapping, model.business, label);
      for (const [address, key] of Object.entries(profile.cells)) {
        const base = sheet.getCell(address);
        if (values[key] != null) sheet.getCell(base.row + offset, base.col).value = values[key];
      }
    }
    if (qr && label.qrBuffer) {
      const first = sheet.getCell(qr.startCell), last = sheet.getCell(qr.endCell);
      const placement = qrPlacement(sheet, first, last, model.template.qrSize);
      placement.tl.nativeRow += offset;
      if (profile.id === 'layoutB-label' && first.row <= 2 && last.row >= 2 && first.col <= 6 && last.col >= 6) {
        sheet.getCell(2 + offset, 6).value = null;
      }
      const imageId = workbook.addImage({ buffer: label.qrBuffer, extension: 'png' });
      sheet.addImage(imageId, placement);
    }
    if (index < model.labels.length - 1) sheet.getRow(end + offset + 1).addPageBreak();
  }
  if (originalPrintArea) {
    if (offsetOfLastLabel) sheet.pageSetup.printArea = originalPrintArea.replace(/\d+(?=&&|$)/g, row => Number(row) + offsetOfLastLabel);
  } else if (offsetOfLastLabel) {
    sheet.pageSetup.printArea = 'A1:' + sheet.getColumn(Math.max(columns, qr ? sheet.getCell(qr.endCell).col : 0)).letter + (tailEnd + offsetOfLastLabel);
  }
}

function labelQrRange(mapping) {
  if (mapping.profile === 'layoutC-label' || mapping.qrEnabled === false) return null;
  return mapping.qrRange === undefined && mapping.profile
    ? getCustomerProfile(mapping.profile, 'label').qrRange : mapping.qrRange;
}

module.exports = { customerDelivery, customerLabels, fitQrSize, qrPlacement, labelQrRange };
