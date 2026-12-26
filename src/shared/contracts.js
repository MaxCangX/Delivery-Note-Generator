'use strict';

const BATCH_STATUSES = new Set(['pending', 'validated', 'imported', 'failed']);
const NOTE_STATUSES = new Set(['draft', 'finalized', 'void']);

class ValidationError extends Error {
  constructor(message, field) {
    super(message);
    this.name = 'ValidationError';
    this.code = 'VALIDATION_ERROR';
    this.field = field;
  }
}

function assertPlainObject(value, field = 'input') {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new ValidationError(`${field} must be an object`, field);
  }
  return value;
}

function optionalString(value, field, { max = 500, allowEmpty = true } = {}) {
  if (value === undefined || value === null) return null;
  if (typeof value !== 'string') throw new ValidationError(`${field} must be a string`, field);
  const result = value.trim();
  if (!allowEmpty && !result) throw new ValidationError(`${field} is required`, field);
  if (result.length > max) throw new ValidationError(`${field} is too long`, field);
  return result;
}

function requiredString(value, field, max = 500) {
  return optionalString(value, field, { max, allowEmpty: false });
}

function optionalId(value, field) {
  const result = optionalString(value, field, { max: 100, allowEmpty: false });
  if (result && !/^[a-zA-Z0-9][a-zA-Z0-9_-]*$/.test(result)) {
    throw new ValidationError(`${field} has an invalid format`, field);
  }
  return result;
}

function positiveNumber(value, field) {
  if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0) {
    throw new ValidationError(`${field} must be a positive number`, field);
  }
  return value;
}

function nonNegativeInteger(value, field, fallback = 0) {
  if (value === undefined) return fallback;
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new ValidationError(`${field} must be a non-negative integer`, field);
  }
  return value;
}

function jsonValue(value, field, fallback = {}) {
  const result = value === undefined ? fallback : value;
  try {
    const serialized = JSON.stringify(result);
    if (serialized === undefined || serialized.length > 1_000_000) throw new Error();
    return result;
  } catch {
    throw new ValidationError(`${field} must be JSON serializable and below 1 MB`, field);
  }
}

function enumValue(value, field, allowed, fallback) {
  const result = value === undefined ? fallback : value;
  if (!allowed.has(result)) throw new ValidationError(`${field} is invalid`, field);
  return result;
}

function validatePagination(input = {}) {
  assertPlainObject(input);
  const limit = nonNegativeInteger(input.limit, 'limit', 50);
  const offset = nonNegativeInteger(input.offset, 'offset', 0);
  if (limit < 1 || limit > 200) throw new ValidationError('limit must be between 1 and 200', 'limit');
  return { limit, offset };
}

function validateImportBatch(input) {
  assertPlainObject(input);
  return {
    id: optionalId(input.id, 'id'),
    sourceName: requiredString(input.sourceName, 'sourceName', 255),
    sourceHash: optionalString(input.sourceHash, 'sourceHash', { max: 128 }),
    status: enumValue(input.status, 'status', BATCH_STATUSES, 'pending'),
    totalRows: nonNegativeInteger(input.totalRows, 'totalRows'),
    validRows: nonNegativeInteger(input.validRows, 'validRows'),
    invalidRows: nonNegativeInteger(input.invalidRows, 'invalidRows'),
    metadata: jsonValue(input.metadata, 'metadata')
  };
}

function validateDeliveryItem(input) {
  assertPlainObject(input);
  const master = input.metadata?.sourceProfile === 'master';
  const text = (value, field, max) => master ? optionalString(value, field, { max }) : requiredString(value, field, max);
  if (master && input.quantity != null && (!Number.isFinite(input.quantity) || input.quantity < 0)) {
    throw new ValidationError('quantity must be non-negative', 'quantity');
  }
  return {
    id: optionalId(input.id, 'id'),
    batchId: optionalId(input.batchId, 'batchId'),
    rowNumber: nonNegativeInteger(input.rowNumber, 'rowNumber'),
    customerCode: optionalString(input.customerCode, 'customerCode', { max: 100 }),
    customerName: text(input.customerName, 'customerName', 255),
    deliveryAddress: optionalString(input.deliveryAddress, 'deliveryAddress', { max: 1000 }),
    productCode: optionalString(input.productCode, 'productCode', { max: 100 }),
    productName: text(input.productName, 'productName', 255),
    quantity: master ? input.quantity ?? null : positiveNumber(input.quantity, 'quantity'),
    unit: text(input.unit, 'unit', 50),
    lotNumber: optionalString(input.lotNumber, 'lotNumber', { max: 100 }),
    deliveryDate: validateDate(input.deliveryDate, 'deliveryDate'),
    metadata: jsonValue(input.metadata, 'metadata')
  };
}

function validateDate(value, field) {
  const result = optionalString(value, field, { max: 10 });
  if (result && !/^\d{4}-\d{2}-\d{2}$/.test(result)) throw new ValidationError(`${field} must use YYYY-MM-DD`, field);
  if (result) {
    const date = new Date(`${result}T00:00:00Z`);
    if (Number.isNaN(date.valueOf()) || date.toISOString().slice(0, 10) !== result) throw new ValidationError(`${field} is not a valid date`, field);
  }
  return result;
}

function validateDeliveryQuery(input = {}) {
  assertPlainObject(input);
  const { limit, offset } = validatePagination(input);
  const sortFields = new Set(['createdAt', 'customerName', 'productName', 'quantity', 'deliveryDate', 'batch', 'updatedAt', 'serial', 'sourceOrder']);
  const sortBy = input.sortBy === undefined ? 'sourceOrder' : requiredString(input.sortBy, 'sortBy', 30);
  if (!sortFields.has(sortBy)) throw new ValidationError('sortBy is invalid', 'sortBy');
  const sortDirection = input.sortDirection === undefined ? (sortBy === 'sourceOrder' ? 'asc' : 'desc') : requiredString(input.sortDirection, 'sortDirection', 4).toLowerCase();
  if (!['asc', 'desc'].includes(sortDirection)) throw new ValidationError('sortDirection is invalid', 'sortDirection');
  const number = (value, field) => {
    if (value === undefined || value === null || value === '') return null;
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0) throw new ValidationError(`${field} must be a non-negative number`, field);
    return value;
  };
  const ids = input.ids === undefined ? null : input.ids;
  if (ids !== null && (!Array.isArray(ids) || ids.length > 50000)) throw new ValidationError('ids must be an array with at most 50000 entries', 'ids');
  if (ids) ids.forEach((id) => optionalId(id, 'ids'));
  return {
    limit, offset, sortBy, sortDirection,
    keyword: optionalString(input.keyword, 'keyword', { max: 200 }),
    customer: optionalString(input.customer, 'customer', { max: 255 }),
    unassigned: input.unassigned === true,
    materialCode: optionalString(input.materialCode, 'materialCode', { max: 255 }),
    specification: optionalString(input.specification, 'specification', { max: 255 }),
    purchaseOrder: optionalString(input.purchaseOrder, 'purchaseOrder', { max: 255 }),
    product: optionalString(input.product, 'product', { max: 255 }),
    batchId: optionalId(input.batchId, 'batchId'),
    dateFrom: validateDate(input.dateFrom, 'dateFrom'), dateTo: validateDate(input.dateTo, 'dateTo'),
    quantityMin: number(input.quantityMin, 'quantityMin'), quantityMax: number(input.quantityMax, 'quantityMax'), ids
  };
}

function validateIdList(input) {
  assertPlainObject(input);
  if (!Array.isArray(input.ids) || input.ids.length < 1 || input.ids.length > 50000) throw new ValidationError('ids must contain 1 to 50000 entries', 'ids');
  return [...new Set(input.ids.map((id) => optionalId(id, 'ids')))];
}

function validateCompanyTemplate(input) {
  assertPlainObject(input);
  return {
    id: optionalId(input.id, 'id'),
    name: requiredString(input.name, 'name', 100),
    companyName: requiredString(input.companyName, 'companyName', 255),
    address: optionalString(input.address, 'address', { max: 1000 }),
    phone: optionalString(input.phone, 'phone', { max: 100 }),
    email: optionalString(input.email, 'email', { max: 255 }),
    taxId: optionalString(input.taxId, 'taxId', { max: 100 }),
    logoPath: optionalString(input.logoPath, 'logoPath', { max: 1000 }),
    isDefault: Boolean(input.isDefault),
    config: jsonValue(input.config, 'config')
  };
}

function validateDeliveryNote(input) {
  assertPlainObject(input);
  return {
    id: optionalId(input.id, 'id'),
    batchId: optionalId(input.batchId, 'batchId'),
    templateId: optionalId(input.templateId, 'templateId'),
    noteNumber: requiredString(input.noteNumber, 'noteNumber', 100),
    customerName: requiredString(input.customerName, 'customerName', 255),
    customerAddress: optionalString(input.customerAddress, 'customerAddress', { max: 1000 }),
    deliveryDate: requiredString(input.deliveryDate, 'deliveryDate', 10),
    status: enumValue(input.status, 'status', NOTE_STATUSES, 'draft'),
    totals: jsonValue(input.totals, 'totals')
  };
}

function validateDeliveryNoteGeneration(input) {
  assertPlainObject(input);
  if (!Array.isArray(input.itemIds) || input.itemIds.length < 1 || input.itemIds.length > 5000) {
    throw new ValidationError('itemIds must contain 1 to 5000 entries', 'itemIds');
  }
  const itemIds = input.itemIds.map((id) => optionalId(id, 'itemIds'));
  if (new Set(itemIds).size !== itemIds.length) throw new ValidationError('itemIds must be unique', 'itemIds');
  const sheets = input.sheets === undefined ? {} : jsonValue(input.sheets, 'sheets');
  assertPlainObject(sheets, 'sheets');
  for (const [id, value] of Object.entries(sheets)) {
    optionalId(id, 'sheets');
    if (!Number.isSafeInteger(value) || value < 0) throw new ValidationError('sheet count must be a non-negative integer', 'sheets');
  }
  return {
    itemIds,
    deliveryDate: validateDate(input.deliveryDate, 'deliveryDate') || (() => { throw new ValidationError('deliveryDate is required', 'deliveryDate'); })(),
    deliveryAddress: input.templateVersionId ? (optionalString(input.deliveryAddress, 'deliveryAddress', { max: 1000 }) || '') : requiredString(input.deliveryAddress, 'deliveryAddress', 1000),
    recipientName: requiredString(input.recipientName, 'recipientName', 255),
    recipientContact: input.templateVersionId ? (optionalString(input.recipientContact, 'recipientContact', { max: 100 }) || '') : requiredString(input.recipientContact, 'recipientContact', 100),
    senderName: input.templateVersionId ? (optionalString(input.senderName, 'senderName', { max: 255 }) || '') : requiredString(input.senderName, 'senderName', 255),
    senderContact: input.templateVersionId ? (optionalString(input.senderContact, 'senderContact', { max: 100 }) || '') : requiredString(input.senderContact, 'senderContact', 100),
    templateId: optionalId(input.templateId, 'templateId'), templateVersionId: optionalId(input.templateVersionId, 'templateVersionId'), companyId: optionalId(input.companyId, 'companyId'), sheets,
    saveParties: input.saveParties !== false
  };
}

function validateLabelGeneration(input) {
  assertPlainObject(input);
  if (!Array.isArray(input.itemIds) || input.itemIds.length < 1 || input.itemIds.length > 500) throw new ValidationError('itemIds must contain 1 to 500 entries', 'itemIds');
  const itemIds = input.itemIds.map((id) => optionalId(id, 'itemIds'));
  if (new Set(itemIds).size !== itemIds.length) throw new ValidationError('itemIds must be unique', 'itemIds');
  const bounded = (value, field, fallback, min, max) => {
    const result = value === undefined ? fallback : value;
    if (typeof result !== 'number' || !Number.isFinite(result) || result < min || result > max) throw new ValidationError(`${field} must be between ${min} and ${max}`, field);
    return result;
  };
  return { itemIds, templateId: optionalId(input.templateId, 'templateId') || 'default-warehouse-label', templateVersionId: optionalId(input.templateVersionId, 'templateVersionId'), companyId: optionalId(input.companyId, 'companyId'),
    labelWidth: bounded(input.labelWidth, 'labelWidth', 180, 120, 200), labelHeight: bounded(input.labelHeight, 'labelHeight', 90, 60, 120),
    qrSize: Math.round(bounded(input.qrSize, 'qrSize', 180, 120, 260)) };
}

function validateCompany(input) {
  assertPlainObject(input);return{id:optionalId(input.id,'id'),name:requiredString(input.name,'name',255),address:optionalString(input.address,'address',{max:1000}),contact:optionalString(input.contact,'contact',{max:100}),isActive:input.isActive!==false};
}

function validateTemplateMapping(input) {
  assertPlainObject(input);const mapping=jsonValue(input.mapping,'mapping');assertPlainObject(mapping,'mapping');return{templateId:optionalId(input.templateId,'templateId'),companyId:optionalId(input.companyId,'companyId'),kind:enumValue(input.kind,'kind',new Set(['delivery_note','label'])),name:requiredString(input.name,'name',255),mapping};
}

function validateSetting(input) {
  assertPlainObject(input);
  const allowed = new Set(['language','locale','defaultSaveDirectory','defaultCompanyId','defaultDeliveryTemplateId','defaultLabelTemplateId','dateFormat','numberFormat','deliveryNoteDefaults','labelDefaults','labelPrintDefaults']);
  const key = requiredString(input.key, 'key', 100);
  if (!allowed.has(key) && !key.startsWith('internal.')) throw new ValidationError('Unsupported setting key', 'key');
  return {
    key,
    value: jsonValue(input.value, 'value', null)
  };
}

function validateMappingRule(input) {
  assertPlainObject(input);
  const mapping = jsonValue(input.mapping, 'mapping');
  assertPlainObject(mapping, 'mapping');
  return {
    id: optionalId(input.id, 'id'),
    name: requiredString(input.name, 'name', 100),
    headersSignature: requiredString(input.headersSignature, 'headersSignature', 2000),
    mapping
  };
}

module.exports = {
  ValidationError,
  validateCompanyTemplate,
  validateDeliveryItem,
  validateDeliveryQuery,
  validateIdList,
  validateDeliveryNote,
  validateDeliveryNoteGeneration,
  validateLabelGeneration,
  validateCompany,
  validateTemplateMapping,
  validateImportBatch,
  validateMappingRule,
  validatePagination,
  validateSetting
};
