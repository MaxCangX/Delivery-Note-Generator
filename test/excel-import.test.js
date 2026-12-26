'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { afterEach, beforeEach, describe, test } = require('node:test');
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');
const { DatabaseService } = require('../src/main/database/database-service');
const { ExcelImportService, autoMapHeaders, findHeaderRow } = require('../src/main/excel/excel-import-service');

function writeWorkbook(filePath, sheets, bookType) {
  const workbook = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheets)) {
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), name);
  }
  XLSX.writeFile(workbook, filePath, { bookType });
}

function validRows(headers = ['客户名称', '产品名称', '数量', '单位', '送货日期']) {
  return [headers, ['客户甲', '产品 A', 2, '箱', '2026-11-17']];
}

describe('ExcelImportService', () => {
  let directory;
  let database;
  let importer;

  beforeEach(() => {
    directory = fs.mkdtempSync(path.join(os.tmpdir(), 'excel-import-test-'));
    database = new DatabaseService(path.join(directory, 'app.sqlite'));
    database.open();
    importer = new ExcelImportService(database);
  });

  afterEach(() => {
    database.close();
    fs.rmSync(directory, { recursive: true, force: true });
  });

  test('reads XLSX and XLS workbooks', () => {
    for (const [extension, bookType] of [['xlsx', 'xlsx'], ['xls', 'biff8']]) {
      const filePath = path.join(directory, `orders.${extension}`);
      writeWorkbook(filePath, { Orders: validRows() }, bookType);
      const result = importer.analyzeFile(filePath);
      assert.equal(result.fileName, `orders.${extension}`);
      assert.equal(result.sheets[0].validRows, 1);
    }
  });

  test('recognizes multiple worksheets and header rows after title lines', () => {
    const filePath = path.join(directory, 'multi.xlsx');
    writeWorkbook(filePath, {
      North: [['2026 北区送货'], [], ...validRows()],
      South: [
        ['Customer Name', 'Product Name', 'Qty', 'UOM', 'Delivery Date'],
        ['Customer B', 'Product B', 5, 'pcs', '2026-11-18']
      ]
    }, 'xlsx');
    const result = importer.analyzeFile(filePath, { mode: 'legacy' });
    assert.equal(result.sheets.length, 2);
    assert.equal(result.sheets[0].headerRow, 3);
    assert.equal(result.totals.valid, 2);
  });

  test('preserves the displayed Excel calendar date and time outside UTC', async t => {
    const oldTimeZone = process.env.TZ;
    process.env.TZ = 'Asia/Shanghai';
    t.after(() => {
      if (oldTimeZone === undefined) delete process.env.TZ;
      else process.env.TZ = oldTimeZone;
    });
    const filePath = path.join(directory, 'excel-dates.xlsx');
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Dates');
    const [headers, values] = validRows();
    sheet.addRow([...headers, '扩展日期时间']);
    sheet.addRow([...values.slice(0, 4), new Date('2026-11-29T00:00:00Z'), new Date('2026-11-29T04:32:15Z')]);
    await workbook.xlsx.writeFile(filePath);
    const analysis = importer.analyzeFile(filePath);
    const saved = analysis.sheets[0].preview[0].normalized;
    assert.equal(saved.deliveryDate, '2026-11-29');
    assert.equal(new Date(saved.metadata.sourceColumns[5].value).toISOString(), '2026-11-29T04:32:15.000Z');
  });

  test('detects duplicate records across worksheets', () => {
    const filePath = path.join(directory, 'cross-sheet-duplicate.xlsx');
    writeWorkbook(filePath, { First: validRows(), Second: validRows() }, 'xlsx');
    const result = importer.analyzeFile(filePath);
    assert.equal(result.totals.duplicates, 1);
    assert.equal(result.sheets[1].preview[0].errors.length, 0);
    assert.equal(importer.confirmImport(result.sessionId).importedRows, 2);
  });

  test('retains uncalculated formulas without inventing zero and preserves cached and formatted values', async () => {
    const filePath = path.join(directory, 'formula-cache.xlsx');
    const workbook = new ExcelJS.Workbook();
    workbook.properties.date1904 = true;
    const sheet = workbook.addWorksheet('Types');
    sheet.addRow([' 含空格 ', '编号', '开关', '带缓存', '未计算', '错误', '科学计数']);
    sheet.addRow([new Date('2021-01-01T08:32:15Z'), 123, false, { formula: '1+1', result: 2 },
      { formula: '1+2' }, { error: '#DIV/0!' }, 4.2e-7]);
    sheet.getCell('A2').numFmt = 'yyyy-mm-dd hh:mm:ss';
    sheet.getCell('B2').numFmt = '00000';
    sheet.getCell('G2').numFmt = '0.00E+00';
    await workbook.xlsx.writeFile(filePath);
    const analysis = importer.analyzeFile(filePath);
    importer.confirmImport(analysis.sessionId);
    const { sourceColumns } = database.listDeliveryItems({}).rows[0].metadata;
    assert.deepEqual(sourceColumns.map(column => column.value),
      ['2021-01-01T08:32:15.000Z', 123, false, 2, null, '#DIV/0!', 4.2e-7]);
    assert.equal(sourceColumns[0].header, ' 含空格 ');
    assert.equal(sourceColumns[1].display, '00123');
    assert.equal(sourceColumns[3].formula, '1+1');
    assert.equal(sourceColumns[4].formula, '1+2');
    assert.equal(sourceColumns[6].display, '4.20E-07');
  });

  test('preserves, snapshots and searches independent columns with identical headings', () => {
    const filePath = path.join(directory, 'duplicate-headings.xlsx');
    const [headers, values] = validRows();
    writeWorkbook(filePath, { Items: [
      [...headers, '扩展字段', '扩展字段', '扩展字段 [G]'],
      [...values, '00001', '00002', '独立列']
    ] }, 'xlsx');
    const analysis = importer.analyzeFile(filePath);
    const preview = analysis.sheets[0].preview[0];
    assert.deepEqual(Object.values(preview.raw).slice(-3), ['00001', '00002', '独立列']);
    assert.equal(new Set(analysis.sheets[0].fields.map(field => field.key)).size, 8);
    const result = importer.confirmImport(analysis.sessionId);
    assert.deepEqual(result.batch.metadata.worksheets[0].fields, analysis.sheets[0].fields);
    for (const keyword of ['00001', '00002', '独立列']) {
      const result = database.listDeliveryItems({ keyword });
      assert.equal(result.filtered, 1);
      assert.deepEqual(result.rows[0].metadata.sourceColumns.slice(-3).map(column => column.value),
        ['00001', '00002', '独立列']);
    }
  });

  test('maps Chinese and English synonyms independent of column order', () => {
    const chinese = autoMapHeaders(['单位', '数量', '产品名称', '客户名称']);
    assert.deepEqual(
      { customerName: chinese.mapping.customerName, productName: chinese.mapping.productName, quantity: chinese.mapping.quantity, unit: chinese.mapping.unit },
      { customerName: 3, productName: 2, quantity: 1, unit: 0 }
    );
    const english = autoMapHeaders(['Qty', 'Customer Name', 'UOM', 'Item Name']);
    assert.deepEqual(
      { customerName: english.mapping.customerName, productName: english.mapping.productName, quantity: english.mapping.quantity, unit: english.mapping.unit },
      { customerName: 1, productName: 3, quantity: 0, unit: 2 }
    );
  });

  test('leaves ambiguous and unknown headers unmapped', () => {
    const result = autoMapHeaders(['Customer', 'Customer Name', 'Mystery']);
    assert.equal(result.mapping.customerName, null);
    assert.deepEqual(result.ambiguousFields, ['customerName']);
    assert.equal(findHeaderRow([['Random', 'Mystery'], ['Nothing']]), 0);
  });

  test('supports manual mapping and saved rule reuse', () => {
    const filePath = path.join(directory, 'custom.xlsx');
    writeWorkbook(filePath, { Data: [['Buyer', 'Thing', 'Count', 'Measure'], ['客户甲', '产品 A', 3, '件']] }, 'xlsx');
    let result = importer.analyzeFile(filePath, { mode: 'legacy' });
    assert.deepEqual(result.sheets[0].missingRequired.sort(), ['customerName', 'productName', 'quantity', 'unit'].sort());
    const mapping = { ...result.sheets[0].mapping, customerName: 0, productName: 1, quantity: 2, unit: 3 };
    result = importer.updateMapping(result.sessionId, 'Data', mapping);
    assert.equal(result.sheets[0].validRows, 1);
    importer.saveMappingRule(result.sessionId, 'Data', 'Custom supplier');
    const second = importer.analyzeFile(filePath, { mode: 'legacy' });
    assert.equal(second.sheets[0].mapping.customerName, 0);
    assert.equal(database.listMappingRules().length, 1);
  });

  test('reports empty, invalid, and duplicate values with row locations', () => {
    const filePath = path.join(directory, 'invalid.xlsx');
    writeWorkbook(filePath, { Orders: [
      ['客户名称', '产品名称', '数量', '单位', '送货日期'],
      ['客户甲', '产品 A', 2, '箱', '2026-11-17'],
      [],
      ['', '产品 B', 'not-a-number', '箱', '2026-13-50'],
      ['客户甲', '产品 A', 2, '箱', '2026-11-17']
    ] }, 'xlsx');
    const result = importer.analyzeFile(filePath, { mode: 'legacy' });
    const sheet = result.sheets[0];
    assert.equal(sheet.totalRows, 3);
    assert.equal(sheet.validRows, 2);
    assert.equal(sheet.invalidRows, 1);
    assert.equal(sheet.duplicateRows, 1);
    assert.equal(sheet.preview[1].rowNumber, 4);
    assert.ok(sheet.preview[1].errors.some((error) => error.code === 'INVALID_DATE'));
    const imported = importer.confirmImport(result.sessionId);
    assert.equal(imported.importedRows, 2);
    assert.equal(database.db.prepare('SELECT COUNT(*) count FROM import_source_rows').get().count, 3);
    assert.equal(database.db.prepare('SELECT COUNT(*) count FROM import_source_rows WHERE delivery_item_id IS NULL').get().count, 1);
  });

  test('handles a large batch and commits valid rows with import history', () => {
    const headers = ['客户名称', '产品名称', '数量', '单位'];
    const rows = Array.from({ length: 5_000 }, (_, index) => [`客户 ${index}`, `产品 ${index}`, index + 1, '件']);
    const filePath = path.join(directory, 'large.xlsx');
    writeWorkbook(filePath, { Orders: [headers, ...rows] }, 'xlsx');
    const analysis = importer.analyzeFile(filePath);
    assert.equal(analysis.totals.valid, 5_000);
    assert.equal(analysis.sheets[0].preview.length, 100);
    const imported = importer.confirmImport(analysis.sessionId);
    assert.equal(imported.importedRows, 5_000);
    assert.equal(database.listImportBatches({ limit: 10 }).length, 1);
    assert.equal(database.listDeliveryItems({ limit: 200 }).rows.length, 200);
  });

  test('requires explicit confirmation for deliberate repeat imports', () => {
    const filePath = path.join(directory, 'duplicate.xlsx');
    writeWorkbook(filePath, { Orders: validRows() }, 'xlsx');
    const first = importer.analyzeFile(filePath);
    importer.confirmImport(first.sessionId);
    const second = importer.analyzeFile(filePath);
    assert.equal(second.duplicateFile, true);
    assert.throws(() => importer.confirmImport(second.sessionId), { code: 'DUPLICATE_IMPORT' });
    assert.equal(importer.confirmImport(second.sessionId, { allowRepeat: true }).importedRows, 1);
    assert.throws(() => importer.confirmImport(second.sessionId, { allowRepeat: true }), /session expired/);
  });

  test('rolls back the entire database import if a write fails', () => {
    const filePath = path.join(directory, 'rollback.xlsx');
    writeWorkbook(filePath, { Orders: [validRows()[0], ['A', 'P1', 1, '件', '2026-11-17'], ['B', 'P2', 2, '件', '2026-11-17']] }, 'xlsx');
    const analysis = importer.analyzeFile(filePath);
    const original = database.createDeliveryItem.bind(database);
    let calls = 0;
    database.createDeliveryItem = (input) => { calls += 1; if (calls === 2) throw new Error('simulated write failure'); return original(input); };
    assert.throws(() => importer.confirmImport(analysis.sessionId), /simulated write failure/);
    assert.equal(database.listImportBatches({ limit: 10 }).length, 0);
    assert.equal(database.listDeliveryItems({ limit: 10 }).rows.length, 0);
  });

  test('rejects damaged and disguised files safely', () => {
    const damaged = path.join(directory, 'damaged.xlsx');
    fs.writeFileSync(damaged, Buffer.from([0, 1, 2, 3, 4, 5]));
    assert.throws(() => importer.analyzeFile(damaged), { code: 'VALIDATION_ERROR', field: 'file' });
    const text = path.join(directory, 'orders.txt');
    fs.writeFileSync(text, 'customer,product');
    assert.throws(() => importer.analyzeFile(text), { code: 'VALIDATION_ERROR', field: 'file' });
  });
});
