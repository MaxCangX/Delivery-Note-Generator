'use strict';

const dynamicFields = (() => {
  const types = ['text', 'number', 'date', 'datetime', 'boolean'];
  function infer(column) {
    if (typeof column.value === 'boolean') return 'boolean';
    if (column.type === 'd') return /[hs]/i.test(column.numberFormat || '') ? 'datetime' : 'date';
    if (typeof column.value === 'number' && !/^0{2,}$/.test(column.numberFormat || '')) return 'number';
    return 'text';
  }
  function value(metadata, key) {
    if (Object.hasOwn(metadata?.dynamicValues || {}, key)) return metadata.dynamicValues[key];
    const column = metadata?.sourceColumns?.find(entry => entry.key === key);
    if (!column) return null;
    if (infer(column) === 'date' && column.value != null) {
      const iso = column.value instanceof Date ? column.value.toISOString() : String(column.value);
      return iso.slice(0, 10);
    }
    if (infer(column) === 'text' && typeof column.value === 'number') return column.display ?? column.value;
    return column.value ?? null;
  }
  function convert(input, type) {
    if (input == null || input === '') return null;
    if (type === 'number') return (typeof input === 'number' || /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?$/i.test(String(input).trim())) && Number.isFinite(Number(input)) ? Number(input) : null;
    if (type === 'boolean') {
      if ([true, 1, '1', 'true', '是'].includes(input)) return 1;
      if ([false, 0, '0', 'false', '否'].includes(input)) return 0;
      return null;
    }
    if (type === 'date' || type === 'datetime') {
      const match = /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2})(?::(\d{2})(\.\d{1,3})?)?Z?)?$/.exec(String(input));
      if (!match) return null;
      const time = match[2] ? match[2] + ':' + (match[3] || '00') + (match[4] || '') : '00:00:00';
      const parsed = new Date(match[1] + 'T' + time + 'Z');
      if (!Number.isFinite(parsed.valueOf()) || parsed.toISOString().slice(0, 10) !== match[1]) return null;
      return type === 'date' ? match[1] : parsed.toISOString();
    }
    return String(input);
  }
  return { types, infer, value, convert };
})();

if (typeof module === 'object') module.exports = dynamicFields;
else globalThis.dynamicFields = dynamicFields;
