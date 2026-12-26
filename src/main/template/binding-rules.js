'use strict';

const { ValidationError } = require('../../shared/contracts');
const { mappedValue } = require('./mapped-values');
const { sumColumn } = require('../excel/column-total');

const types = new Set(['master', 'sender', 'recipient', 'system', 'sum', 'constant', 'manual', 'original']);
const partyFields = ['name', 'address', 'contact', 'phone'];
const systemFields = ['deliveryDate', 'noteNumber', 'generatedDate'];

function validateBindings(bindings) {
  if (bindings === undefined) return;
  if (!bindings || Array.isArray(bindings) || typeof bindings !== 'object' || Object.keys(bindings).length > 100) {
    throw new ValidationError('字段关联配置无效。', 'mapping.bindings');
  }
  for (const [key, rule] of Object.entries(bindings)) {
    if (!/^[A-Za-z][A-Za-z0-9_]{0,79}$/.test(key) || !rule || !types.has(rule.type) ||
        typeof rule.field !== 'string' || rule.field.length > (rule.type === 'constant' ? 1000 : 32800) ||
        (['master', 'sum'].includes(rule.type) && !rule.field) ||
        (['sender', 'recipient'].includes(rule.type) && !partyFields.includes(rule.field)) ||
        (rule.type === 'system' && !systemFields.includes(rule.field)) ||
        (rule.required !== undefined && typeof rule.required !== 'boolean') ||
        (rule.precision !== undefined && (!Number.isInteger(rule.precision) || rule.precision < 0 || rule.precision > 10)) ||
        (rule.format !== undefined && rule.format !== 'YYYYMMDD') ||
        ['prefix','suffix'].some(name => rule[name] !== undefined && (typeof rule[name] !== 'string' || rule[name].length > 100))) {
      throw new ValidationError('字段关联设置不完整或无效。', key);
    }
  }
}

function resolveBinding(rule, key, row, parameters, compactDate, checkRequired) {
  const context = parameters?.context;
  let value;
  switch (rule.type) {
    case 'master': value = mappedValue(row, rule.field); break;
    case 'sum': value = context?.rows && sumColumn(context.rows.map(item => mappedValue(item, rule.field)), rule.field); break;
    case 'sender':
    case 'recipient':
    case 'system': value = context?.[rule.type]?.[rule.field]; break;
    case 'constant': value = rule.field; break;
    case 'manual': value = parameters?.perItem?.[row.itemId]?.[key] ?? parameters?.common?.[key]; break;
    case 'original': return null;
  }
  if (rule.format && value != null && value !== '') value = compactDate(value, row.metadata?.date1904 === true);
  if (rule.precision !== undefined && value != null && value !== '') {
    const numeric = Number(value);
    value = Number.isFinite(numeric) ? Number(numeric.toFixed(rule.precision)) : null;
  }
  if (value == null || value === '') {
    if (checkRequired && rule.required) throw new ValidationError(`必填字段 ${require('../../shared/zh-CN').field(key) || '模板字段'} 缺少有效的已配置数据来源。`, key);
    return null;
  }
  return rule.prefix || rule.suffix ? (rule.prefix || '') + value + (rule.suffix || '') : value;
}

module.exports = { validateBindings, resolveBinding };
