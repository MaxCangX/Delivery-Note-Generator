'use strict';
const { value } = require('../../shared/dynamic-fields');

function importedValue(record, key) {
  return value(record.metadata, key);
}

function mappedValue(record, field) {
  if (field === 'productSerial') return record.metadata?.productSerial?.display ?? record.metadata?.productSerial?.value ?? null;
  if (field.startsWith('import:')) return importedValue(record, field.slice(7));
  const source = record.metadata?.semanticSources?.[field];
  if (source && Object.hasOwn(record.metadata?.dynamicValues || {}, source)) return importedValue(record, source);
  if (field === 'quantity' && record.metadata?.sourceProfile === 'master' && Object.hasOwn(record.metadata.masterData || {}, field)) {
    return record.metadata.masterData[field];
  }
  if (Object.hasOwn(record, field)) return record[field];
  const master = record.metadata?.masterData || {};
  if (master[field] != null && Object.hasOwn(master, field)) return master[field];
  const matches = record.metadata?.sourceColumns?.filter(column => column.header === field) || [];
  return matches.length === 1 ? importedValue(record, matches[0].key) : null;
}

module.exports = { importedValue, mappedValue };
