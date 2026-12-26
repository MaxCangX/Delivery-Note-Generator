'use strict';

const { ValidationError } = require('../../shared/contracts');
const { importedValue } = require('./mapped-values');
const { normalizeHeader } = require('../excel/field-definitions');
const { SSF } = require('xlsx');

const profiles = [
  { id: 'layoutA-delivery', kind: 'delivery_note', anchors: { A3: 'ERP物料编码', K3: '执行合同号', M3: '用途-产品件号' },
    rows: [5, 7, 11], columns: ['erpMaterialCode', 'material', 'thickness', 'width', 'length', 'materialCoil', 'netWeight', 'unit', 'sheetCount', 'steelMill', 'contractNumber', 'destination', 'usagePartNumber', 'remark'],
    totals: { G7: 'netWeight', I7: 'sheetCount' }, parameters: { materialCoil: '材料钢卷号', remark: '备注' } },
  { id: 'layoutB-delivery', kind: 'delivery_note', anchors: { B3: '物料名称', A3: '零件号', K3: '数量（PCS）' },
    rows: [5, 8, 12], columns: ['partNumber', 'productName', 'materialReference', 'thickness', 'width', 'length', 'coilNumber', 'heatNumber', 'netWeight', 'unit', 'pcs', 'steelMill', 'purchaseOrder', 'destination', 'remark'],
    totals: { I8: 'netWeight', K8: 'pcs' }, parameters: { pcs: '数量（PCS）', remark: '备注' } },
  { id: 'layoutC-delivery', kind: 'delivery_note', anchors: { A3: '物料编码', A31: '物料编码', K31: '检验员' },
    rows: [4, 14, 53], columns: ['materialCode', 'productName', 'specification', 'warehouse', 'quantity', 'unit', 'purchaseOrder', 'heatNumber', 'inspectionTime', 'inspectionResult', 'inspector'] },
  { id: 'layoutA-label', kind: 'label', anchors: { A1: '收货单位', A5: '炉号/批次号', A11: '送货单位' }, end: 11,
    cells: { B1:'companyName', B2:'usagePartNumber', B3:'productName', B4:'specification', B5:'heatOrBatch', B6:'material', B7:'weight', B8:'sheetCount', B9:'inspectionResult', B10:'labelDate', B11:'senderName' },
    parameters: { heatOrBatch: '炉号/批次号', weight: '重量', labelDate: '标签日期', senderName: '送货单位' } },
  { id: 'layoutB-label', kind: 'label', anchors: { C5: '毛重(KG)', A2: '供应商', E5: '净重(KG)', A8: '规格型号' }, end: 8,
    cells: { B2:'supplier', B3:'steelMill', B4:'purchaseOrder', B5:'pcs', D5:'grossWeight', F5:'netWeight', B6:'productionBatch', E6:'coilNumber', B7:'materialReference', D7:'productName', F7:'heatNumber', B8:'specification', E8:'partNumber' },
    qrRange: { startCell: 'F2', endCell: 'F4' }, parameters: { supplier: '供应商', productionBatch: '生产批次', pcs: '数量（PCS）' } },
  { id: 'layoutC-label', kind: 'label', anchors: { A3: '物料编码', A7: '毛重', A6: ['净重', '数量（净重）'], A10: '生产日期' }, end: 10,
    cells: { B2:'vendor', B3:'materialCode', B4:'productName', B5:'specification', B6:'netWeight', B7:'grossWeight', B8:'productionBatch', B9:'pcs', B10:'productionDate' },
    parameters: { vendor: '厂商名称', productionBatch: '批次', pcs: 'PCS', productionDate: '生产日期' } }
];

function detectCustomerProfile(sheet, kind) {
  if (kind === 'delivery_note') {
    const header = ['零件号', '物料名称', '物料代码', '规格型号', null, null, '钢卷号/捆包号',
      '炉号', '净重', '单位', '张数', '钢厂', '采购单号', '配送地点', '备注'];
    const matchesRow = (row, labels, firstColumn = 1) => labels.every((label, index) =>
      label === null || normalizeHeader(sheet.getCell(row, firstColumn + index).text) === normalizeHeader(label));
    // This layout's renderer also writes header and footer values. Verify their labels
    // and the expandable area before selecting it.
    if (matchesRow(3, header) && matchesRow(4, ['厚', '宽', '长'], 4) &&
        matchesRow(8, ['合计']) && matchesRow(9, ['送货单位及经手人']) &&
        matchesRow(10, ['收货单位及经手人']) && matchesRow(11, ['收货地址']) &&
        matchesRow(12, ['收货人签字']) && matchesRow(2, ['收货单位']) &&
        matchesRow(2, ['日期'], 9) && matchesRow(2, ['单据编号'], 12) &&
        ['D3:F3', 'A3:A4'].every(range => sheet.model.merges.includes(range)) &&
        [5, 6, 7].every(row => sheet.getRow(row).actualCellCount === 0)) {
      return getCustomerProfile('layoutB-delivery-sheet-count', kind);
    }
  }
  return profiles.find(profile => profile.kind === kind &&
    Object.entries(profile.anchors).every(([address, text]) => matchesCustomerAnchor(sheet, address, text)));
}

function matchesCustomerAnchor(sheet, address, expected) {
  const actual = sheet.getCell(address).text.trim();
  return Array.isArray(expected) ? expected.includes(actual) : actual === expected;
}

function getCustomerProfile(id, kind) {
  if (id === 'layoutB-delivery-sheet-count' && (!kind || kind === 'delivery_note')) {
    const layout = getCustomerProfile('layoutB-delivery', kind);
    return { ...layout, id, anchors: { A3: '零件号', B3: '物料名称', C3: '物料代码', D3: '规格型号', K3: '张数' },
      columns: layout.columns.map(key => key === 'pcs' ? 'sheetCount' : key),
      totals: { I8: 'netWeight', K8: 'sheetCount' }, parameters: { remark: '备注' } };
  }
  const profile = profiles.find(entry => entry.id === id && (!kind || entry.kind === kind));
  if (!profile) throw new ValidationError('客户模板布局无效。', 'mapping.profile');
  return profile;
}

function compactDate(source, date1904) {
  const numeric = typeof source === 'number' || typeof source === 'string' && /^\d{1,7}(?:\.\d+)?$/.test(source.trim());
  let text = source instanceof Date && Number.isFinite(source.valueOf()) ? source.toISOString() : String(source ?? '').trim();
  if (numeric) {
    const serial = Number(source);
    if (serial < (date1904 ? 0 : 1) || !date1904 && Math.floor(serial) === 60) return null;
    const date = SSF.parse_date_code(serial, { date1904 });
    if (!date) return null;
    text = [date.y, date.m, date.d].map((value, index) => String(value).padStart(index ? 2 : 4, '0')).join('-');
  }
  const match = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})(?:[T ](?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})?)?$/.exec(text);
  if (!match) return null;
  const iso = [match[1], match[3].padStart(2, '0'), match[4].padStart(2, '0')].join('-');
  const date = new Date(iso + 'T00:00:00Z');
  return Number.isFinite(date.valueOf()) && date.toISOString().slice(0, 10) === iso ? iso.replaceAll('-', '') : null;
}

function businessValues(mapping, parameters, row, checkRequired = true) {
  const master = row.metadata?.masterData || {};
  const values = { ...row, ...master };
  const profile = getCustomerProfile(mapping.profile);
  const businessFields = new Set([...(profile.columns || []), ...Object.values(profile.cells || {}),
    ...Object.values(profile.totals || {})]);
  for (const [key, source] of Object.entries(row.metadata?.semanticSources || {})) {
    if (Object.hasOwn(row.metadata?.dynamicValues || {}, source)) values[key] = importedValue(row, source);
  }
  const aliases = {
    supplier: ['供应商'], vendor: ['厂商名称'], senderName: ['送货单位'],
    productionBatch: ['生产批次', '生产批次号', '批次', '批次号'],
    productionDate: ['生产日期'], labelDate: ['标签日期'],
    weight: ['重量'], steelMill: ['钢厂名称'],
    heatOrBatch: ['炉号/批次号'], materialCoil: ['材料钢卷号', '钢卷号/捆包号'], remark: ['备注']
  };
  for (const [key, names] of Object.entries(aliases)) {
    if (values[key] != null && values[key] !== '') continue;
    const matches = (row.metadata?.sourceColumns || []).filter(column => names.includes(column.header.trim()));
    if (matches.length === 1) values[key] = importedValue(row, matches[0].key);
  }
  values.heatOrBatch ??= values.heatNumber;
  values.materialCoil ??= values.coilNumber;
  const sourceColumns = row.metadata?.sourceColumns || [];
  const explicitPcs = sourceColumns.filter(({ header }) => /^(?:pcs|数量pcs|quantitypcs|qtypcs)$/.test(normalizeHeader(header)));
  const plainQuantity = sourceColumns.filter(({ header }) => /^(?:数量|quantity|qty)$/.test(normalizeHeader(header)));
  if (!row.metadata?.semanticSources?.pcs) {
    if (explicitPcs.length === 1) values.pcs = importedValue(row, explicitPcs[0].key);
    else if (explicitPcs.length === 0 && mapping.profile === 'layoutB-label' && plainQuantity.length === 1) {
      values.pcs = importedValue(row, plainQuantity[0].key);
    } else if (explicitPcs.length === 0 && /^(pcs|件)$/i.test(String(values.unit || '').trim())) {
      values.pcs ??= values.quantity;
    }
  }
  for (const [key, source] of Object.entries(mapping.sources || {})) {
    if (mapping.profile === 'layoutA-delivery' && key === 'netWeight' && source === 'quantity') continue;
    if (typeof source !== 'string') throw new ValidationError('字段来源无效。', key);
    if (source.startsWith('import:')) {
      values[key] = importedValue(row, source.slice(7));
    } else {
      const matches = row.metadata?.sourceColumns?.filter(column => column.header === source) || [];
      const column = row.metadata?.semanticSources?.[source];
      values[key] = column && Object.hasOwn(row.metadata?.dynamicValues || {}, column) ? importedValue(row, column)
        : Object.hasOwn(master, source) ? master[source] : matches.length === 1 ? importedValue(row, matches[0].key) : null;
    }
  }
  const merge = entries => {
    for (const [key, value] of Object.entries(entries || {})) {
      if (['string', 'number'].includes(typeof value) && value !== '') values[key] = value;
    }
  };
  for (const [key, value] of Object.entries(mapping.defaults || {})) {
    if (values[key] == null || values[key] === '') values[key] = value;
  }
  merge(parameters?.common);
  merge(parameters?.perItem?.[row.itemId]);
  for (const key of ['pcs', 'weight', 'quantity', 'netWeight', 'grossWeight', 'sheetCount']) {
    if (!businessFields.has(key) || values[key] == null || values[key] === '') continue;
    const value = Number(values[key]);
    if (!Number.isFinite(value) || typeof values[key] === 'string' && !values[key].trim()) {
      if (!checkRequired) continue;
      const product = row.metadata?.productSerial?.display ?? row.metadata?.sourceRow ?? row.itemId;
      const label = { pcs: '数量（PCS）', weight: '重量', quantity: '数量', netWeight: '净重', grossWeight: '毛重', sheetCount: '张数' };
      throw new ValidationError('产品 ' + product + ' 的' + label[key] + '无法参与数值计算。', key);
    }
    values[key] = value;
  }
  for (const key of ['labelDate']) {
    if (values[key] == null || values[key] === '') continue;
    const date = new Date(values[key] + 'T00:00:00Z');
    if (Number.isNaN(date.valueOf()) || date.toISOString().slice(0, 10) !== values[key]) {
      throw new ValidationError('日期应使用 YYYY-MM-DD 格式。', key);
    }
  }
  for (const [key, transform] of Object.entries(mapping.transforms || {})) {
    if (Object.hasOwn(mapping.bindings || {}, key)) continue;
    if (transform !== 'YYYYMMDD') continue;
    const source = values[key];
    const result = compactDate(source, row.metadata?.date1904 === true);
    if (!result) {
      if (!checkRequired) { values[key] = null; continue; }
      throw new ValidationError('产品 ' + (row.metadata?.productSerial?.display ?? row.itemId) + ' 的生产日期缺失或无效。', key);
    }
    values[key] = result;
  }
  for (const [key, rule] of Object.entries(mapping.bindings || {})) {
    values[key] = require('./binding-rules').resolveBinding(rule, key, row, parameters, compactDate, checkRequired);
  }
  for (const key of checkRequired ? mapping.required || [] : []) {
    if (Object.hasOwn(mapping.bindings || {}, key)) continue;
    if (values[key] == null || values[key] === '') {
      throw new ValidationError('请填写必填字段 ' + (profile.parameters?.[key] || require('../../shared/zh-CN').field(key) || '模板字段') + '。', key);
    }
  }
  return values;
}

function businessParameters(mapping, params = {}) {
  const profile = getCustomerProfile(mapping.profile);
  const accepted = new Set([...Object.keys(profile.parameters || {}), ...Object.values(profile.cells || {}), ...profile.columns || [], ...mapping.required || []]);
  const clean = source => Object.fromEntries(Object.entries(source || {}).filter(([key, value]) =>
    accepted.has(key) && (typeof value === 'string' && value.length <= 1000 || Number.isFinite(value))));
  return { common: clean(params.common), perItem: Object.fromEntries(Object.entries(params.perItem || {}).slice(0, 5000)
    .map(([id, values]) => [id, clean(values)])) };
}

function resolveCustomer(database, data, items, templateVersion, explicitName) {
  const company = data.companyId ? database.getCompany(data.companyId) : null;
  if (data.companyId && !company?.is_active) throw new ValidationError('请选择启用的目标客户。', 'companyId');
  const owned = templateVersion && database.getTemplate(templateVersion.template_id);
  if (owned && (!owned.is_active || !database.getCompany(owned.company_id)?.is_active)) throw new ValidationError('所选模板已删除或所属公司不可用。', 'templateVersionId');
  if (owned && company && owned.company_id !== company.id) throw new ValidationError('模板与目标客户不符。', 'companyId');
  if (templateVersion?.mapping.profile && !company && !explicitName) throw new ValidationError('请选择目标客户。', 'companyId');
  const recipient = company?.recipient_partner_id && database.db?.prepare(
    'SELECT name FROM trading_partners WHERE id=? AND is_recipient=1 AND deleted_at IS NULL'
  ).get(company.recipient_partner_id);
  if (templateVersion?.mapping.profile && explicitName && company && explicitName !== company.name && explicitName !== recipient?.name) {
    throw new ValidationError('收货单位与目标客户不符。', 'recipientName');
  }
  const names = new Set(items.map(item => item.customer_name).filter(Boolean));
  const target = company?.name || explicitName || [...names][0];
  if (names.size > 1 || templateVersion?.mapping.profile && [...names].some(name => name !== target)
    || items.some(item => item.metadata?.sourceProfile === 'master' && item.customer_name && item.customer_name !== target)) {
    throw new ValidationError('选择的产品归属于不同客户，请按客户分别生成或先调整归属。', 'companyId');
  }
  return explicitName || recipient?.name || target;
}

module.exports = { detectCustomerProfile, getCustomerProfile, matchesCustomerAnchor, businessValues, businessParameters, resolveCustomer };
