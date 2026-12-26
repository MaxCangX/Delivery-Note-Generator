'use strict';

const masterFields = require('../../shared/master-fields');
const legacyDefinitions = Object.freeze([
  { key: 'customerCode', label: '客户代码', required: false, synonyms: ['客户代码', '客户编号', '客户编码', 'customer code', 'customer id', 'client code', 'consignee code'] },
  { key: 'customerName', label: '客户名称', required: true, synonyms: ['客户公司', '客户名称', '客户名', '收货方', '收货单位', 'customer name', 'customer', 'client name', 'consignee', 'ship to name'] },
  { key: 'deliveryAddress', label: '送货地址', required: false, synonyms: ['送货地址', '收货地址', '地址', 'delivery address', 'shipping address', 'ship to address', 'address'] },
  { key: 'productCode', label: '产品代码', required: false, synonyms: ['产品代码', '产品编号', '物料代码', '物料编号', '货号', 'sku', 'product code', 'item code', 'material code', 'part number', 'part no'] },
  { key: 'productName', label: '产品名称', required: true, synonyms: ['产品名称', '产品名', '材料名称', '物料名称', '品名', '货物名称', 'product name', 'item name', 'material name', 'description', 'product'] },
  { key: 'quantity', label: '数量', required: true, synonyms: ['数量', '送货数量', '出货数量', 'qty', 'quantity', 'delivery quantity', 'shipped qty'] },
  { key: 'unit', label: '单位', required: true, synonyms: ['单位', '计量单位', 'unit', 'uom', 'unit of measure'] },
  { key: 'lotNumber', label: '批次号', required: false, synonyms: ['批次号', '批号', '生产批次', 'lot', 'lot number', 'batch number', 'batch no'] },
  { key: 'deliveryDate', label: '送货日期', required: false, synonyms: ['送货日期', '交货日期', '出货日期', '日期', 'delivery date', 'ship date', 'shipping date', 'date'] }
]);

const FIELD_DEFINITIONS = Object.freeze([
  { key: 'productionDate', label: '生产日期', required: false, synonyms: ['Production Date'] },
  { key: 'productSerial', label: '序号', required: false, synonyms: ['产品序号'] },
  { key: 'pcs', label: '数量（PCS）', required: false, synonyms: ['PCS', 'Quantity PCS', 'QTY PCS'] },
  ...legacyDefinitions.map(field => field.key === 'productCode'
    ? { ...field, synonyms: field.synonyms.filter(header => !['物料代码', 'material code'].includes(header)) }
    : field),
  ...masterFields.filter(([key]) => !legacyDefinitions.some(field => field.key === key))
    .map(([key, label]) => ({ key, label, required: false, synonyms: ({ netWeight: ['净重（KG）', 'Net Weight', 'N.W.'], grossWeight: ['毛重（KG）', 'Gross Weight', 'G.W.'] })[key] || [] }))
]);

const FIELD_KEYS = new Set(FIELD_DEFINITIONS.map((field) => field.key));
const REQUIRED_FIELDS = FIELD_DEFINITIONS.filter((field) => field.required).map((field) => field.key);

function normalizeHeader(value) {
  return String(value ?? '').trim().toLocaleLowerCase().replace(/[\s_\-./\\:：()（）\[\]【】]+/g, '');
}

const SYNONYM_INDEX = new Map();
for (const field of FIELD_DEFINITIONS) {
  for (const synonym of [field.key, field.label, ...field.synonyms]) {
    const normalized = normalizeHeader(synonym);
    const matches = SYNONYM_INDEX.get(normalized) || [];
    if (!matches.includes(field.key)) matches.push(field.key);
    SYNONYM_INDEX.set(normalized, matches);
  }
}

module.exports = { FIELD_DEFINITIONS, FIELD_KEYS, REQUIRED_FIELDS, SYNONYM_INDEX, normalizeHeader };
