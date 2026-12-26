'use strict';

const { EMU_PER_PIXEL, columnPixels, rowPixels } = require('./dimensions');

const { parentPort, workerData } = require('node:worker_threads');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { SSF } = require('xlsx');

function rgb(color) {
  return /^[a-f\d]{8}$/i.test(color?.argb ?? '') ? '#' + color.argb.slice(2) : null;
}

function cellStyle(cell) {
  return {
    font: cell.font?.name, size: cell.font?.size, bold: Boolean(cell.font?.bold),
    italic: Boolean(cell.font?.italic), color: rgb(cell.font?.color),
    fill: cell.fill?.pattern === 'solid' ? rgb(cell.fill.fgColor) : null,
    horizontal: cell.alignment?.horizontal, vertical: cell.alignment?.vertical,
    wrap: Boolean(cell.alignment?.wrapText), numberFormat: cell.numFmt,
    border: Object.fromEntries(['top', 'right', 'bottom', 'left'].map(side => {
      const edge = cell.border?.[side];
      return [side, edge?.style ? { style: edge.style, color: rgb(edge.color) } : null];
    }))
  };
}

function formatValue(cell, value) {
  try { return SSF.format(cell.numFmt || 'General', value); }
  catch { return cell.text; }
}

async function readPreview(bytes, options) {
  const buffer = Buffer.from(bytes);
  if (buffer.length > 25 * 1024 * 1024) throw Error('Workbook exceeds 25 MB');
  const zip = await JSZip.loadAsync(buffer);
  const files = Object.values(zip.files).filter(entry => !entry.dir);
  if (files.length > 1500 || files.reduce((sum, entry) => sum + entry._data.uncompressedSize, 0) > 100 * 1024 * 1024) {
    throw Error('Workbook exceeds expanded size limit');
  }
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  const sheets = workbook.worksheets.map(s => s.name);
  const sheet = workbook.worksheets[options.sheet] || workbook.worksheets[0];
  if (!sheet) throw Error('Workbook has no worksheets');
  const limit = options.mode === 'page' ? 100 : 60;
  const printArea = /^[A-Z]+\d+:[A-Z]+\d+$/i.test(sheet.pageSetup.printArea || '')
    ? sheet.pageSetup.printArea.split(':').map(address => sheet.getCell(address)) : null;
  const area = options.mode === 'page' ? printArea : null;
  const drawings = sheet.getImages();
  let drawingRow = 0, drawingColumn = 0;
  for (const { range: { tl, br } } of drawings) {
    drawingRow = Math.max(drawingRow, Math.floor(tl.row) + 1, br ? Math.ceil(br.row) : 0);
    drawingColumn = Math.max(drawingColumn, Math.floor(tl.col) + 1, br ? Math.ceil(br.col) : 0);
  }
  const start = area?.[0].row || 1;
  const end = Math.max(start, area?.[1].row ?? Math.max(sheet.rowCount, drawingRow));
  const left = area?.[0].col || 1;
  const desiredRight = area?.[1].col ?? Math.max(sheet.columnCount, printArea?.[1].col || 0, drawingColumn);
  const right = Math.min(left + 99, Math.max(left, desiredRight));
  let breaks = [];
  if (options.mode === 'page') {
    const sheetIndex = workbook.worksheets.indexOf(sheet);
    const workbookXML = await zip.file('xl/workbook.xml')?.async('text') || '';
    const relations = await zip.file('xl/_rels/workbook.xml.rels')?.async('text') || '';
    const relationshipId = [...workbookXML.matchAll(/<sheet\b[^>]*\br:id="([^"]+)"/g)][sheetIndex]?.[1];
    const relationship = [...relations.matchAll(/<Relationship\b[^>]*>/g)]
      .find(([tag]) => /\bId="([^"]+)"/.exec(tag)?.[1] === relationshipId);
    const target = relationship && /\bTarget="([^"]+)"/.exec(relationship[0])?.[1];
    const location = target?.startsWith('/') ? target.slice(1) : 'xl/' + (target || `worksheets/sheet${sheet.id}.xml`);
    const xml = await zip.file(location)?.async('text') || '';
    const rowBreaks = /<rowBreaks\b[^>]*>([\s\S]*?)<\/rowBreaks>/.exec(xml)?.[1] || '';
    breaks = [...rowBreaks.matchAll(/<brk\b[^>]*\bid="(\d+)"/g)].map(match => Number(match[1]))
      .filter(row => row >= start && row < end);
  }
  const pages = [];
  let from = start;
  for (const stop of [...new Set([...breaks, end])].sort((a, b) => a - b)) {
    while (from <= stop) {
      const to = Math.min(stop, from + limit - 1);
      pages.push([from, to]);
      from = to + 1;
    }
  }
  const page = Math.max(0, Math.min(options.page || 0, pages.length - 1));
  const [first, last] = pages[page];
  const merges = new Map();
  for (const range of sheet.model.merges) {
    const [a, b] = range.split(':').map(address => sheet.getCell(address));
    const top = Math.max(first, a.row), bottom = Math.min(last, b.row);
    const startCol = Math.max(left, a.col), endCol = Math.min(right, b.col);
    for (let r = top; r <= bottom; r++) {
      for (let c = startCol; c <= endCol; c++) {
        merges.set(r * 16385 + c, r === top && c === startCol
          ? { source: a, span: [bottom - top + 1, endCol - startCol + 1] } : false);
      }
    }
  }
  const columns = Array.from({ length: right - left + 1 }, (_, index) => {
    const column = sheet.getColumn(left + index);
    return { label: column.letter, width: Math.max(2, columnPixels(sheet, left + index)) };
  });
  const rows = [];
  for (let number = first; number <= last; number++) {
    const row = sheet.getRow(number), cells = [];
    for (let c = left; c <= right; c++) {
      const merge = merges.get(number * 16385 + c);
      if (merge === false) continue;
      const cell = merge?.source || row.getCell(c);
      const value = cell.value;
      const text = Array.isArray(value?.richText) ? value.richText.map(part => part.text).join('')
        : value instanceof Date ? formatValue(cell, (value.getTime() - Date.UTC(1899,11,30)) / 86400000)
        : typeof (value?.result ?? value) === 'number' ? formatValue(cell, value?.result ?? value) : cell.text;
      cells.push({ address: cell.address, span: merge?.span, text: String(text ?? '').slice(0, 2000), style: cellStyle(cell) });
    }
    rows.push({ number, height: Math.max(2, rowPixels(sheet, number)), cells });
  }
  const images = [];
  const columnPosition = anchor => anchor.nativeCol + anchor.nativeColOff /
    (EMU_PER_PIXEL * Math.max(2, columnPixels(sheet, anchor.nativeCol + 1)));
  const rowPosition = anchor => anchor.nativeRow + anchor.nativeRowOff /
    (EMU_PER_PIXEL * Math.max(2, rowPixels(sheet, anchor.nativeRow + 1)));
  let imageBytes = 0;
  for (const image of drawings) {
    const { tl, br, ext } = image.range;
    if (tl.nativeRow < first - 1 || tl.nativeRow >= last || tl.nativeCol < left - 1 || tl.nativeCol >= right) continue;
    const media = workbook.getImage(image.imageId);
    if (!media?.buffer || !['png', 'jpeg', 'gif'].includes(media.extension)) continue;
    imageBytes += media.buffer.length;
    if (imageBytes > 4 * 1024 * 1024) break;
    images.push({ row: rowPosition(tl) - first + 1, col: columnPosition(tl) - left + 1,
      width: ext?.width, height: ext?.height,
      bottom: br ? rowPosition(br) - first + 1 : undefined, right: br ? columnPosition(br) - left + 1 : undefined,
      url: `data:image/${media.extension};base64,${media.buffer.toString('base64')}` });
  }
  return { sheets, page, pageCount: pages.length, columns, rows, images, printArea: sheet.pageSetup.printArea,
    landscape: sheet.pageSetup.orientation === 'landscape', truncated: desiredRight > right };
}

if (parentPort) readPreview(workerData.bytes, workerData.options).then(
  result => parentPort.postMessage({ result }), error => parentPort.postMessage({ error: error.message })
);
module.exports = { readPreview };
