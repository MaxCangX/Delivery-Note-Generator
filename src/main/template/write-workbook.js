'use strict';

const JSZip = require('jszip');

// ExcelJS drops empty headerFooter tags even when they carry print options.
async function writeWorkbook(workbook, original) {
  const bytes = Buffer.from(await workbook.xlsx.writeBuffer());
  const source = await JSZip.loadAsync(original);
  let output;
  for (const file of source.file(/^xl\/worksheets\/sheet\d+\.xml$/)) {
    const tag = (await file.async('string')).match(/<headerFooter\b[^>]*\/>/)?.[0];
    if (!tag) continue;
    output ||= await JSZip.loadAsync(bytes);
    const result = output.file(file.name);
    if (!result) continue;
    const xml = await result.async('string');
    if (/<headerFooter\b/.test(xml)) continue;
    output.file(file.name, xml.replace(/(<(?:rowBreaks|colBreaks|drawing|legacyDrawing|picture|tableParts|extLst)\b|<\/worksheet>)/, match => tag + match));
  }
  return output ? output.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }) : bytes;
}

module.exports = { writeWorkbook };
