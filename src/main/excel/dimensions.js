'use strict';

const EMU_PER_PIXEL = 9525;

function columnPixels(sheet, index) {
  const column = sheet.getColumn(index);
  if (column.hidden) return 0;
  const width = column.width ?? sheet.properties.defaultColWidth ?? 64 / 7;
  // SpreadsheetML column width uses the Normal style's maximum digit width.
  // Use the standard 7 px metrics at 96 DPI for the supported templates.
  return Math.trunc((width + Math.trunc(128 / 7) / 256) * 7);
}

function rowPixels(sheet, index) {
  const row = sheet.getRow(index);
  return row.hidden ? 0 : (row.height ?? sheet.properties.defaultRowHeight ?? 15) * 4 / 3;
}

module.exports = { EMU_PER_PIXEL, columnPixels, rowPixels };
