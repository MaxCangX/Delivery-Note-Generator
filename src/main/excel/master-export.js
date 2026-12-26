'use strict';

const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const ExcelJS = require('exceljs');
const { ValidationError } = require('../../shared/contracts');

function exportedValue(column, edited, configuredType) {
  const value = edited === undefined ? column?.value : edited;
  if (value == null) return null;
  const isDate = edited === undefined ? column?.type === 'd' : ['date', 'datetime'].includes(configuredType) || column?.type === 'd';
  if (isDate) {
    const date = new Date(value);
    if (Number.isFinite(date.getTime())) return date;
  }
  return value;
}

async function exportMasterWorkbook(database, target) {
  if (path.extname(target).toLowerCase() !== '.xlsx') throw new ValidationError('An .xlsx target is required', 'file');
  const temporary = path.join(path.dirname(target), '.' + randomUUID() + '.xlsx');
  const active = database.currentMaster();
  const query = database.db.prepare(`SELECT d.*, COALESCE(b.source_name, '') AS source_file,
    COALESCE(s.sheet_name, '') AS sheet_name, s.row_number AS source_row
    FROM delivery_items d LEFT JOIN import_batches b ON b.id=d.batch_id
    LEFT JOIN import_source_rows s ON s.delivery_item_id=d.id
    WHERE d.deleted_at IS NULL AND d.batch_id = ? ORDER BY d.batch_id, COALESCE(s.sheet_name, ''), d.row_number`);
  const groups = new Map(active.worksheets.map(sheet => [JSON.stringify([active.id, sheet.name]),
    sheet.fields.map(f => [f.key, f.header])]));
  const settings = database.getSetting('internal.dynamicFields')?.value || {};
  if (!groups.size || !query.get(active.id)) throw new ValidationError('总表没有可导出的记录。', 'file');
  const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: temporary, useStyles: true });
  let heading;
  let worksheet;
  let previous;
  let records = 0;
  let recordsInSheet = 0;
  let sheets = 0;
  try {
    for (const item of query.iterate(active.id)) {
      const group = JSON.stringify([item.batch_id, item.sheet_name]);
      if (group !== previous || recordsInSheet >= 1_048_575) {
        worksheet?.commit();
        worksheet = workbook.addWorksheet('数据 ' + ++sheets);
        heading = [...groups.get(group)];
        worksheet.addRow(heading.map(([, header]) => header)).commit();
        previous = group;
        recordsInSheet = 0;
      }
      const metadata = JSON.parse(item.metadata_json);
      const columns = new Map((metadata.sourceColumns || []).map(column => [column.key, column]));
      const edits = metadata.dynamicValues || {};
      const values = heading.length ? heading.map(([key]) => exportedValue(columns.get(key),
        Object.hasOwn(edits, key) ? edits[key] : undefined,
        Object.hasOwn(settings, key) ? settings[key].type : null)) :
        [item.product_code, item.product_name, item.quantity, item.unit];
      const row = worksheet.addRow(values);
      for (const [index, [key]] of heading.entries()) {
        const format = columns.get(key)?.numberFormat;
        if (format && !Object.hasOwn(edits, key)) row.getCell(index + 1).numFmt = format;
      }
      row.commit();
      records++;
      recordsInSheet++;
    }
    worksheet.commit();
    await workbook.commit();
    await fs.rename(temporary, target);
    return { records, sheets };
  } catch (error) {
    workbook.stream.destroy();
    await fs.rm(temporary, { force: true }).catch(() => {});
    throw error;
  }
}

module.exports = { exportMasterWorkbook };
