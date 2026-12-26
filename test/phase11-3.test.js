'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { createHash } = require('node:crypto');
const ExcelJS = require('exceljs');
const { requireGenerationTemplate } = require('../src/main/template/generation-template');
const { labelQrText, resolveLabelFields } = require('../src/main/template/label-fields');
const { businessValues } = require('../src/main/template/customer-profiles');

test('generation rejects absent, stale, unrelated and corrupted upload versions', () => {
  const workbook_blob = Buffer.from('uploaded workbook');
  const version = { id: 'v2', template_id: 't', is_supported: 1, workbook_blob,
    workbook_hash: createHash('sha256').update(workbook_blob).digest('hex') };
  const company = { id: 'c', is_active: 1 };
  const template = { id: 't', company_id: 'c', kind: 'label', is_active: 1, current_version_id: 'v2' };
  const database = {
    getCompany: id => id === 'c' ? company : null,
    getTemplateVersion: () => version, getTemplate: () => template, listTemplates: () => []
  };
  const input = { companyId: 'c', templateVersionId: 'v2' };
  assert.equal(requireGenerationTemplate(database, input, 'label'), version);
  assert.throws(() => requireGenerationTemplate(database, { companyId: 'c' }, 'label'), /尚未上传/);
  assert.throws(() => requireGenerationTemplate(database, input, 'delivery_note'), /不可用/);
  template.current_version_id = 'v3';
  assert.throws(() => requireGenerationTemplate(database, input, 'label'), /已变更/);
  template.current_version_id = 'v2';
  version.workbook_hash = 'bad';
  assert.throws(() => requireGenerationTemplate(database, input, 'label'), /校验失败/);
  company.is_active = 0;
  assert.throws(() => requireGenerationTemplate(database, input, 'label'), /请选择公司/);
});

test('QR fields retain displayed formats and fixed values, with no internal snapshot fields', () => {
  const sheet = new ExcelJS.Workbook().addWorksheet('标签');
  sheet.getCell('A1').value = '零件号';
  sheet.getCell('B1').numFmt = '00000';
  sheet.getCell('A2').value = '厂商名称';
  sheet.getCell('B2').value = '上海：甲\n工厂';
  sheet.getCell('A3').value = '生产日期';
  sheet.getCell('B3').value = new Date('2026-11-29T00:00:00Z');
  sheet.getCell('B3').numFmt = 'yyyy/mm/dd';
  const fields = resolveLabelFields(sheet, { label: { cells: { partNumber: 'B1', vendor: 'B2', productionDate: 'B3' } } },
    null, { partNumber: 12, metadata: { sourceId: 'private' } });
  assert.equal(labelQrText(fields), '零件号：00012\n厂商名称：上海：甲\n工厂\n生产日期：2026/11/29');
});

test('dynamic fields resolve per record and defaults only supply missing values', () => {
  const mapping = { profile: 'layoutC-label', defaults: { pcs: 99 } };
  const row = (id, value) => ({ itemId: id, metadata: { sourceColumns: [
    { key: 'pcs-column', header: 'PCS', value }
  ] } });
  assert.equal(businessValues(mapping, {}, row('first', 12)).pcs, 12);
  assert.equal(businessValues(mapping, {}, row('second', 34)).pcs, 34);
});

test('layoutB label keeps quantity semantics and converts the corresponding production date', () => {
  const mapping = { profile: 'layoutB-label', sources: { productionBatch: 'productionDate' },
    transforms: { productionBatch: 'YYYYMMDD' }, required: ['productionBatch', 'pcs'] };
  const row = (productionDate, columns, date1904) => ({ itemId: 'sample',
    metadata: { masterData: { productionDate, netWeight: 940, grossWeight: 950, sheetCount: 40 },
      date1904, sourceColumns: columns.map(([header, value], index) => ({ header, key: String(index), value })) } });
  for (const [date, expected, date1904] of [
    [new Date('2024-02-29T00:00:00Z'), '20240229'], [45351, '20240229'],
    ['2024/2/29', '20240229'], ['2024-02-29T23:59:59-08:00', '20240229'], [0, '19040101', true]
  ]) {
    const result = businessValues(mapping, {}, row(date, [['数量', 0]], date1904));
    assert.equal(result.productionBatch, expected);
    assert.equal(result.pcs, 0);
  }
  const product = row('2026-12-06', [['数量', 50], ['Quantity PCS', 9.125]]);
  assert.equal(businessValues(mapping, {}, product).pcs, 9.125);
  for (const date of ['2023-02-29', '2026-12/06', '2026-12-06T99:99', 60, '', null]) {
    assert.throws(() => businessValues(mapping, {}, row(date, [['数量', 1]])), /生产日期缺失或无效/);
  }
  const ambiguous = row('2026-12-06', [['数量', 10], ['QTY', 20]]);
  assert.throws(() => businessValues(mapping, {}, ambiguous), /请填写必填字段/);
  assert.equal(businessValues({ ...mapping, sources: { ...mapping.sources, pcs: 'import:1' } }, {}, ambiguous).pcs, 20);
});
