'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const ExcelJS = require('exceljs');
const { analyzeWorkbook, matchField, validateSafeMapping } = require('../src/main/template/template-service');
const { buildQrPayload } = require('../src/main/label/qr-service');
const { mappedValue } = require('../src/main/template/mapped-values');

test('does not map similar business fields as equivalent', () => {
  for (const label of ['ERP物料编码', '物料代码', '生产日期', '采购数量', '重量', '炉号', '生产批次', '件数']) {
    assert.equal(matchField(label), null, label);
  }
  assert.equal(matchField(' Item code：'), 'productCode');
  assert.equal(matchField('送货日期:'), 'date');
  assert.equal(matchField('毛重'), 'grossWeight');
  assert.equal(matchField('N.W.'), 'netWeight');
  assert.equal(matchField('数量（PCS）'), 'pcs');
});

test('explicit field keys distinguish repeated headers and preserve formatted identifiers', () => {
  const label = {
    metadata: { sourceColumns: [
      { header: '编号', key: '编号', value: 7, display: '0007', numberFormat: '0000' },
      { header: '编号', key: '编号 [B]', value: 0 },
      { header: '确认', key: '确认', value: false }
    ] }
  };
  assert.equal(mappedValue(label, 'import:编号'), '0007');
  assert.deepEqual(JSON.parse(buildQrPayload(label, ['import:编号 [B]', 'import:确认'])).字段, {
    'import:编号 [B]': 0, 'import:确认': false
  });
  assert.throws(() => buildQrPayload(label, ['import:缺失']), /二维码必填字段缺失/);
});

test('limits detail columns to the selected header and flags duplicate candidates', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('出库');
  sheet.getCell('A1').value = '物料名称';
  sheet.getCell('B1').value = '固定文字';
  sheet.getCell('C2').value = '送货日期';
  sheet.getCell('F2').value = '送货日期';
  sheet.getRow(5).values = ['物料编码', '物料名称', '数量', '数量'];
  sheet.getCell('D9').value = '数量合计';
  sheet.getCell('J10').value = '物料名称';
  const result = await analyzeWorkbook(Buffer.from(await workbook.xlsx.writeBuffer()), 'delivery_note');
  assert.deepEqual(result.mapping.detail.columns, { productCode: 1, productName: 2 });
  assert.equal(result.mapping.detail.startRow, 6);
  assert.equal(result.mapping.cells.date, undefined);
  assert.equal(result.analysis.recognized.find(candidate => candidate.labelCell === 'C5').status, 'ambiguous');
  assert.equal(result.analysis.recognized.find(candidate => candidate.labelCell === 'A1').targetCell, null);
});

test('matches exact imported headers in label, delivery detail and fixed fields', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('业务');
  const sources = new Map(['外部编号 ♢', '时间 (UTC)', '备注/来源'].map(key => [key, 'import:' + key]));
  sheet.getCell('A2').value = '备注/来源';
  sheet.getRow(5).values = ['外部编号 ♢', '时间 (UTC)'];
  const buffer = Buffer.from(await workbook.xlsx.writeBuffer());
  const { mapping } = await analyzeWorkbook(buffer, 'delivery_note', sources);
  assert.deepEqual(mapping.detail.columns, { 'import:外部编号 ♢': 1, 'import:时间 (UTC)': 2 });
  assert.deepEqual(mapping.cells, { 'import:备注/来源': 'B2' });
  mapping.detail.footerStartRow = 10;
  assert.equal(validateSafeMapping(mapping, 'delivery_note'), mapping);
  const label = await analyzeWorkbook(buffer, 'label', sources);
  assert.equal(label.mapping.label.cells['import:备注/来源'], 'B2');
  assert.equal(label.mapping.label.cells['import:外部编号 ♢'], undefined);
});
