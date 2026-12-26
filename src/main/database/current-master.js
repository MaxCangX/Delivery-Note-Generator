'use strict';

const { ValidationError } = require('../../shared/contracts');
const { encode_col } = require('xlsx').utils;

function displayFields(fields) {
  const counts = new Map();
  for (const { header } of fields) counts.set(header, (counts.get(header) || 0) + 1);
  return fields.map(field => ({
    ...field,
    displayName: field.header && counts.get(field.header) === 1 ? field.header :
      (field.header || '未命名列') + '（' + encode_col(field.column - 1) + '列）'
  }));
}

// The batch is immutable. Only the active pointer changes on replacement.
function currentMaster(database) {
  const batch = database.getActiveMaster();
  const fields = new Map();
  const worksheets = (batch?.metadata.worksheets || []).map(sheet => ({ name: sheet.name, fields: displayFields(sheet.fields || []) }));
  for (const sheet of worksheets) {
    for (const field of sheet.fields) {
      const existing = fields.get(field.key);
      if (!existing) fields.set(field.key, field);
      else if (existing.type !== field.type) existing.type = 'mixed';
    }
  }
  return { id: batch?.id ?? null, name: batch?.source_name, createdAt: batch?.created_at, worksheets, fields: [...fields.values()] };
}

const independent = new Set(['companyName','recipientName','recipientContact','senderName','senderContact','address','date','noteNumber']);
function resolveSource(fields, key) {
  if (key.startsWith('import:')) return key;
  const semantic = { productCode: 'materialCode', sheets: 'sheetCount' }[key] || key;
  const candidates = fields.filter(f => f.semantics?.includes(semantic) || f.semantics?.includes(key));
  const matches = candidates.length ? candidates : fields.filter(f => f.header === key);
  return matches.length === 1 ? 'import:' + matches[0].key : key;
}

// Freeze legacy semantic choices to their actual header once. Never re-run synonyms on replacement.
function pinMapping(original, fields) {
  const mapping = structuredClone(original);
  const source = key => resolveSource(fields, key);
  for (const [key, value] of Object.entries(mapping.sources || {})) {
    if (mapping.bindings?.[key]) {
      delete mapping.sources[key];
      if (mapping.transforms) delete mapping.transforms[key];
    } else mapping.sources[key] = source(value);
  }
  for (const rule of Object.values(mapping.bindings || {})) {
    if (['master','sum'].includes(rule.type)) rule.field = source(rule.field);
  }
  const convert = entries => Object.fromEntries(Object.entries(entries).filter(([, target]) => target)
    .map(([key, target]) => [independent.has(key) ? key : source(key), target]));
  if (!mapping.profile) {
    for (const [slot, address] of Object.entries(mapping.totals || {})) {
      const key = slot.replace(/Cell$/, '');
      if (address && !mapping.totalSources?.[key] && source(key).startsWith('import:')) {
        (mapping.totalSources ||= {})[key] = source(key);
      }
    }
    if (mapping.detail?.columns) mapping.detail.columns = convert(mapping.detail.columns);
    if (mapping.label?.cells) mapping.label.cells = convert(mapping.label.cells);
    if (mapping.cells && !mapping.label) mapping.cells = convert(mapping.cells);
  }
  if (mapping.qrFields) mapping.qrFields = mapping.qrFields.map(key => independent.has(key) ? key : source(key));
  return mapping;
}

function missingSources(mapping, fields) {
  const valid = new Set(fields.map(f => 'import:' + f.key));
  const missing = [];
  const check = (key, target) => {
    if (!valid.has(key)) missing.push({ target, status: '数据来源已不存在' });
  };
  for (const [key, source] of Object.entries(mapping.sources || {})) if (!mapping.bindings?.[key]) check(source, key);
  for (const [key, rule] of Object.entries(mapping.bindings || {})) {
    if (['master','sum'].includes(rule.type)) check(rule.field, key);
  }
  for (const [key, source] of Object.entries(mapping.totalSources || {})) check(source, key);
  const groups = mapping.profile ? [] : mapping.label ? [mapping.label.cells] : [mapping.cells, mapping.detail?.columns];
  for (const group of groups) for (const [key, address] of Object.entries(group || {})) {
    if (address && !independent.has(key)) check(key, String(address));
  }
  if (mapping.qrEnabled !== false) for (const key of mapping.qrFields || []) if (!independent.has(key)) check(key, '二维码');
  return missing;
}

function refreshMappings(database, versionId = null) {
  const { id, fields } = currentMaster(database);
  if (!id) return 0;
  const versions = database.db.prepare(`SELECT v.id, v.mapping_json, s.pinned_json, t.is_active, c.is_active AS company_active
    FROM excel_template_versions v JOIN excel_templates t ON t.current_version_id=v.id
    JOIN companies c ON t.company_id=c.id LEFT JOIN current_template_sources s ON s.version_id=v.id WHERE (? IS NULL OR v.id=?)`).all(versionId, versionId);
  const save = database.db.prepare(`INSERT OR REPLACE INTO current_template_sources
    (version_id,batch_id,pinned_json,missing_json) VALUES (?,?,?,?)`);
  let invalid = 0;
  for (const version of versions) {
    const mapping = version.pinned_json ? JSON.parse(version.pinned_json) : pinMapping(JSON.parse(version.mapping_json), fields);
    const missing = missingSources(mapping, fields);
    save.run(version.id, id, JSON.stringify(mapping), JSON.stringify(missing));
    if (missing.length && version.is_active && version.company_active) invalid++;
  }
  return invalid;
}

function applyCurrentSources(database, version, generating = false) {
  if (!version) return version;
  const state = database.db.prepare('SELECT * FROM current_template_sources WHERE version_id=?').get(version.id);
  if (!state) return version;
  const missing = JSON.parse(state.missing_json);
  if (generating && (missing.length || state.batch_id !== database.getActiveMaster()?.id)) {
    throw new ValidationError('数据来源已不存在，请在公司与模板中重新选择当前总表字段。', 'mapping');
  }
  return { ...version, mapping: JSON.parse(state.pinned_json), missingSources: missing };
}

module.exports = { currentMaster, displayFields, refreshMappings, applyCurrentSources, pinMapping };
