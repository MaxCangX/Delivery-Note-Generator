'use strict';

const ExcelJS = require('exceljs');
const { DEFAULT_TEMPLATE } = require('./default-template');
const { sumColumn } = require('../excel/column-total');

const thin = { style: 'thin', color: { argb: 'FF808080' } };
const border = { top: thin, left: thin, bottom: thin, right: thin };

function resolveSpecification(item) {
  const metadata = item.metadata || {};
  return metadata.masterData?.specification || metadata.specification || metadata.spec || metadata.model || metadata['规格型号'] || '';
}

function createModel(note, items, sheets = {}, template = DEFAULT_TEMPLATE) {
  const lines = items.map((item, index) => ({
    sequence: index + 1,
    itemId: item.id,
    ...(item.metadata?.masterData || item.metadata?.sourceColumns ? { metadata: item.metadata } : {}),
    productCode: item.product_code || '',
    productName: item.product_name,
    specification: resolveSpecification(item),
    sheets: Number.isSafeInteger(sheets[item.id]) ? sheets[item.id]
      : item.metadata?.sourceProfile === 'master' ? item.metadata.masterData?.sheetCount ?? null
      : Number(item.metadata?.sheetCount || 0),
    quantity: item.quantity,
    unit: item.unit,
    lotNumber: item.lot_number || ''
  }));
  return {
    ...note, lines,
    totals: {
      sheets: lines.some(line => line.sheets != null && !Number.isFinite(Number(line.sheets)))
        ? null : sumColumn(lines.map(line => line.sheets), 'sheets'),
      quantity: sumColumn(lines.map(line => line.quantity), 'quantity')
    },
    pageCount: Math.max(1, Math.ceil(lines.length / template.rowsPerPage)), template
  };
}

function addPage(worksheet, model, pageIndex) {
  const { template } = model;
  const firstLine = pageIndex * template.rowsPerPage;
  const pageLines = model.lines.slice(firstLine, firstLine + template.rowsPerPage);
  const start = worksheet.rowCount + 1;
  worksheet.mergeCells(start, 1, start, 8);
  const title = worksheet.getCell(start, 1); title.value = '送 货 单'; title.font = { name: 'Microsoft YaHei', size: 22, bold: true, color: { argb: 'FF202020' } }; title.alignment = { horizontal: 'center', vertical: 'middle' }; worksheet.getRow(start).height = 34;
  worksheet.mergeCells(start + 1, 1, start + 1, 4); worksheet.getCell(start + 1, 1).value = `单据编号：${model.noteNumber}`;
  worksheet.mergeCells(start + 1, 5, start + 1, 8); worksheet.getCell(start + 1, 5).value = `送货日期：${model.deliveryDate}`;
  worksheet.mergeCells(start + 2, 1, start + 2, 8); worksheet.getCell(start + 2, 1).value = `送货地址：${model.deliveryAddress}`;
  worksheet.mergeCells(start + 3, 1, start + 3, 4); worksheet.getCell(start + 3, 1).value = `收货单位：${model.recipientName}`;
  worksheet.mergeCells(start + 3, 5, start + 3, 8); worksheet.getCell(start + 3, 5).value = `收货经手人：${model.recipientContact}`;
  worksheet.mergeCells(start + 4, 1, start + 4, 4); worksheet.getCell(start + 4, 1).value = `送货单位：${model.senderName}`;
  worksheet.mergeCells(start + 4, 5, start + 4, 8); worksheet.getCell(start + 4, 5).value = `送货经手人：${model.senderContact}`;
  for (let r = start + 1; r <= start + 4; r += 1) { worksheet.getRow(r).height = 23; worksheet.getRow(r).font = { name: 'Microsoft YaHei', size: 10 }; worksheet.getRow(r).alignment = { vertical: 'middle' }; }
  const headerRow = worksheet.getRow(start + 5); headerRow.values = template.columns.map((column) => column.header); headerRow.height = 26;
  headerRow.eachCell((cell) => { cell.font = { name: 'Microsoft YaHei', size: 10, bold: true, color: { argb: 'FFFFFFFF' } }; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF333333' } }; cell.alignment = { horizontal: 'center', vertical: 'middle' }; cell.border = border; });
  for (let i = 0; i < template.rowsPerPage; i += 1) {
    const line = pageLines[i]; const row = worksheet.getRow(start + 6 + i);
    row.values = line ? template.columns.map((column) => line[column.key]) : Array(8).fill(''); row.height = 25;
    row.eachCell({ includeEmpty: true }, (cell, column) => { cell.font = { name: 'Microsoft YaHei', size: 9 }; cell.alignment = { horizontal: [1, 5, 6, 7].includes(column) ? 'center' : 'left', vertical: 'middle', wrapText: true }; cell.border = border; });
  }
  const totalRow = worksheet.getRow(start + 6 + template.rowsPerPage);
  if (pageIndex === model.pageCount - 1) { totalRow.values = ['合计', '', '', '', model.totals.sheets, model.totals.quantity, '', '']; worksheet.mergeCells(totalRow.number, 1, totalRow.number, 4); }
  else { worksheet.mergeCells(totalRow.number, 1, totalRow.number, 8); totalRow.getCell(1).value = `第 ${pageIndex + 1} / ${model.pageCount} 页`; }
  totalRow.height = 25; totalRow.eachCell({ includeEmpty: true }, (cell) => { cell.font = { name: 'Microsoft YaHei', size: 10, bold: true }; cell.alignment = { horizontal: 'center', vertical: 'middle' }; cell.border = border; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } }; });
  const sign = totalRow.number + 1; worksheet.mergeCells(sign, 1, sign, 2); worksheet.getCell(sign, 1).value = '送货人签字：'; worksheet.mergeCells(sign, 3, sign, 5); worksheet.getCell(sign, 3).value = '收货人签字：'; worksheet.mergeCells(sign, 6, sign, 8); worksheet.getCell(sign, 6).value = '签收日期：'; worksheet.getRow(sign).height = 42;
  for (let c = 1; c <= 8; c += 1) worksheet.getCell(sign, c).border = border;
  if (pageIndex < model.pageCount - 1) worksheet.getRow(sign).addPageBreak();
}

async function generateDeliveryNoteWorkbook(model) {
  const workbook = new ExcelJS.Workbook(); workbook.creator = '标签与送货单生成器'; workbook.created = new Date();
  const worksheet = workbook.addWorksheet('送货单', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.25, right: 0.25, top: 0.35, bottom: 0.35, header: 0.15, footer: 0.15 } } });
  model.template.columns.forEach((column, index) => { worksheet.getColumn(index + 1).width = column.width; });
  worksheet.headerFooter.oddFooter = `&C第 &P / &N 页`;
  for (let page = 0; page < model.pageCount; page += 1) addPage(worksheet, model, page);
  worksheet.properties.defaultRowHeight = 20; worksheet.views = [{ showGridLines: false }]; worksheet.pageSetup.printArea = `A1:H${worksheet.rowCount}`;
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

module.exports = { createModel, generateDeliveryNoteWorkbook, resolveSpecification };
