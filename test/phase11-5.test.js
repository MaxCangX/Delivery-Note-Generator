'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const ExcelJS = require('exceljs');
const { DatabaseService } = require('../src/main/database/database-service');
const { ExcelImportService } = require('../src/main/excel/excel-import-service');
const { exportMasterWorkbook } = require('../src/main/excel/master-export');
const { qrPlacement } = require('../src/main/template/customer-workbook');
const { sumColumn } = require('../src/main/excel/column-total');

test('totals preserve blank columns, sum decimal values exactly and reject invalid values', () => {
  assert.equal(sumColumn([null, '', undefined], 'netWeight'), null);
  assert.equal(sumColumn([0, null], 'sheetCount'), 0);
  assert.equal(sumColumn([0.1, '0.2', -0.05, 0, null], 'grossWeight'), 0.25);
  assert.throws(() => sumColumn([0, 'invalid'], 'pcs'), { field: 'pcs' });
});

test('QR placement uses the explicit width and centers every square within its region', () => {
  const sheet = new ExcelJS.Workbook().addWorksheet('Label');
  sheet.getColumn('F').width = 15.1328125;
  for (const row of [2, 3, 4]) sheet.getRow(row).height = 31.5;
  const { tl, ext } = qrPlacement(sheet, sheet.getCell('F2'), sheet.getCell('F4'), 180);
  assert.equal(ext.width, ext.height);
  assert.equal(tl.nativeCol, 5);
  assert.equal(tl.nativeRow, 1);
  assert.ok(Math.abs(tl.nativeColOff / 9525 + ext.width / 2 - 53) < 0.01);
  assert.ok(Math.abs(tl.nativeRowOff / 9525 + ext.height / 2 - 63) < 0.01);
});

test('master replacement preserves formatted serials, duplicate headings, Excel order and rollback', async t => {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'phase115-'));
  const database = new DatabaseService(path.join(directory, 'test.sqlite'));
  t.after(() => { database.close(); fs.rmSync(directory, { recursive: true, force: true }); });
  database.open();
  const importer = new ExcelImportService(database);
  async function preview(name, rows, formatted = false) {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Data');
    sheet.addRows(rows);
    if (formatted) sheet.getCell('B2').numFmt = '000';
    const filename = path.join(directory, name + '.xlsx');
    await workbook.xlsx.writeFile(filename);
    return importer.analyzeFile(filename);
  }
  const first = await preview('first', [['物料编码', '序号', '物料编码'], ['A', 5, 'X'], ['B', 2, 'Y'],
    ['C', 10, 'Z'], ['D', 2, 'W'], ['E', 'A-01', 'M'], ['F', null, 'N']], true);
  importer.confirmImport(first.sessionId);
  const original = database.listDeliveryItems({}).rows;
  assert.deepEqual(original.map(row => row.metadata.productSerial?.value), [5, 2, 10, 2, 'A-01', null]);
  assert.equal(original[0].metadata.productSerial.display, '005');
  assert.deepEqual(database.getDeliveryItemsByIds({ ids: original.map(row => row.id).reverse(), sourceOrder: true })
    .map(row => row.id), original.map(row => row.id));
  const exported = path.join(directory, 'export.xlsx');
  await exportMasterWorkbook(database, exported);
  const sheet = (await new ExcelJS.Workbook().xlsx.readFile(exported)).worksheets[0];
  assert.deepEqual(sheet.getRow(1).values.slice(1), ['物料编码', '序号', '物料编码']);
  assert.equal(sheet.getCell('B2').numFmt, '000');
  assert.equal(sheet.getCell('C2').value, 'X');
  const second = await preview('second', [['物料编码', '毛重(KG)', 'N.W.'], ['G', 167.89, 123.45]]);
  assert.deepEqual(second.replacing, { rows: 6, fields: 3 });
  database.db.exec("CREATE TRIGGER forced_failure BEFORE UPDATE ON app_settings BEGIN SELECT RAISE(ABORT, 'forced failure'); END");
  assert.throws(() => importer.confirmImport(second.sessionId), /forced failure/);
  assert.deepEqual(database.listDeliveryItems({}).rows.map(row => row.id), original.map(row => row.id));
  database.db.exec('DROP TRIGGER forced_failure');
  importer.confirmImport(second.sessionId);
  database.close();
  database.open();
  const current = database.listDeliveryItems({});
  assert.equal(current.total, 1);
  assert.equal(current.rows[0].metadata.productSerial, null);
  assert.equal(current.rows[0].metadata.masterData.netWeight, 123.45);
  assert.equal(current.rows[0].metadata.masterData.grossWeight, 167.89);
  assert.equal(database.getDeliveryItemsByIds({ ids: [original[0].id] }).length, 0);
  assert.equal(database.nextDeliveryNoteNumber('2026-12-06', false), '20261206-0001');
  database.transaction(() => database.nextDeliveryNoteNumber('2026-12-06'));
  assert.equal(database.nextDeliveryNoteNumber('2026-12-06', false), '20261206-0002');
  assert.equal(database.nextDeliveryNoteNumber('2026-12-07', false), '20261207-0001');
});
