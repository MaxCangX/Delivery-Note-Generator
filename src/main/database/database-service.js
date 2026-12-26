'use strict';
const master = require('./current-master');
const dynamicFields = require('../../shared/dynamic-fields');

function dynamicQuery(input) {
  if (input == null) return null;
  if (typeof input.key !== 'string' || !input.key || input.key.length > 32_800 ||
      !dynamicFields.types.includes(input.type)) throw new ValidationError('动态列或类型无效。', 'dynamic');
  return input;
}

const fs = require('node:fs');
const path = require('node:path');
const { randomUUID, createHash } = require('node:crypto');
const { DatabaseSync, backup } = require('node:sqlite');
const migrations = require('./migrations');
const {
  ValidationError,
  validateCompanyTemplate,
  validateDeliveryItem,
  validateDeliveryQuery,
  validateIdList,
  validateDeliveryNote,
  validateImportBatch,
  validateMappingRule,
  validatePagination,
  validateSetting
} = require('../../shared/contracts');

function now() {
  return new Date().toISOString();
}

function parseJson(value) {
  return JSON.parse(value);
}

// Translate legacy layout IDs in memory only. Never rewrite stored template versions.
const legacyLayouts = {
  "b1f3b83f48bdb6efdb8009a41db0fc815333fedabd82fe4d78f66dfa1186038e": "layoutA-delivery",
  "89eee000131b0c94966de3ba56fca621c0a89875e740f7ca100bcfddfc7f1916": "layoutA-label",
  "3ad35aaf6f72e7fa1ce239ef99473ff7cc86265605c4b72780333428a6bd081c": "layoutB-delivery",
  "8ea0ba442ed7afd0768a98c2c20e8877d91acc7e4397808bceca8a6e10612710": "layoutB-label",
  "ee8c7e6c79f6165f436d5d3977fb63a0fc7149b576e77839031aa8fb528ec7a1": "layoutB-delivery-sheet-count",
  "04225ef63bbb904a2838d58ab87fbe79686abc21003d4ecbef292688fdd26cc9": "layoutC-delivery",
  "646c3e84e423d1b38da4a128e70e6e31b5e4f64f8640115bab0f5f4535b578ad": "layoutC-label"
};
function mapJson(row, fields) {
  if (!row) return null;
  const result = { ...row };
  for (const [databaseField, outputField] of Object.entries(fields)) {
    result[outputField] = parseJson(result[databaseField]);
    const mapping=result[outputField];
    if(outputField==='mapping' && typeof mapping?.profile==='string') {
      const key=createHash('sha256').update(mapping.profile).digest('hex');
      mapping.profile=legacyLayouts[key] || mapping.profile;
    }
    delete result[databaseField];
  }
  return result;
}

class DatabaseService {
  constructor(databasePath) {
    if (typeof databasePath !== 'string' || !databasePath.trim()) throw new TypeError('databasePath is required');
    this.databasePath = path.resolve(databasePath);
    this.db = null;
  }

  open() {
    if (this.db) return;
    fs.mkdirSync(path.dirname(this.databasePath), { recursive: true });
    this.db = new DatabaseSync(this.databasePath);
    this.db.function('dynamic_value', { deterministic: true }, (metadata, key, type) =>
      dynamicFields.convert(dynamicFields.value(JSON.parse(metadata || '{}'), key), type));
    this.db.exec('PRAGMA foreign_keys = ON; PRAGMA journal_mode = WAL; PRAGMA synchronous = NORMAL; PRAGMA busy_timeout = 5000;');
    try { this.migrate(); } catch (error) { this.close(); throw error; }
  }

  close() {
    if (!this.db) return;
    this.db.close();
    this.db = null;
  }

  assertOpen() {
    if (!this.db) throw new Error('Database is not open');
  }

  transaction(operation) {
    this.assertOpen();
    if (typeof operation !== 'function') throw new TypeError('operation must be a function');
    this.db.exec('BEGIN IMMEDIATE');
    try {
      const result = operation(this);
      if (result && typeof result.then === 'function') throw new TypeError('Database transactions must be synchronous');
      this.db.exec('COMMIT');
      return result;
    } catch (error) {
      try { this.db.exec('ROLLBACK'); } catch { /* preserve original error */ }
      throw error;
    }
  }

  migrate() {
    this.assertOpen();
    this.db.exec(`
      CREATE TABLE IF NOT EXISTS schema_migrations (
        version INTEGER PRIMARY KEY,
        name TEXT NOT NULL,
        applied_at TEXT NOT NULL
      ) STRICT;
    `);
    const applied = new Set(this.db.prepare('SELECT version FROM schema_migrations').all().map((row) => row.version));
    if ([...applied].some(v=>v>migrations.at(-1).version)) throw new Error('数据库版本高于软件支持范围');
    for (const migration of migrations) {
      if (applied.has(migration.version)) continue;
      if ((migration.rebuild || migration.backup) && applied.size) {
        const backupPath = `${this.databasePath}.before-v${migration.version}-${randomUUID()}.sqlite`;
        this.db.prepare('VACUUM INTO ?').run(backupPath);
        this.inspectDatabaseFile(backupPath);
      }
      if (migration.rebuild) this.db.exec('PRAGMA foreign_keys = OFF');
      try {
        this.transaction(() => {
          if (this.db.prepare('SELECT 1 FROM schema_migrations WHERE version=?').get(migration.version)) return;
          this.db.exec(migration.sql);
          migration.after?.(this);
          if ((migration.rebuild || migration.backup) && this.db.prepare('PRAGMA foreign_key_check').get()) {
            throw new Error('Migration produced broken relationships');
          }
          if ((migration.rebuild || migration.backup) && this.db.prepare('PRAGMA integrity_check').get().integrity_check !== 'ok') {
            throw new Error('Migration failed database integrity check');
          }
          this.db.prepare('INSERT INTO schema_migrations (version, name, applied_at) VALUES (?, ?, ?)')
            .run(migration.version, migration.name, now());
        });
      } finally {
        if (migration.rebuild) this.db.exec('PRAGMA foreign_keys = ON');
      }
    }
  }

  getHealth() {
    this.assertOpen();
    const integrity = this.db.prepare('PRAGMA quick_check').get().quick_check;
    const version = this.db.prepare('SELECT COALESCE(MAX(version), 0) AS version FROM schema_migrations').get().version;
    const valid = integrity === 'ok' && !this.db.prepare('PRAGMA foreign_key_check').get()
      && (version < 12 || require('./delivery-memory').hasSchema(this.db, version));
    return { ok: valid, integrity: valid ? 'ok' : 'failed', schemaVersion: version };
  }

  createImportBatch(input) {
    this.assertOpen();
    const data = validateImportBatch(input);
    const id = data.id || randomUUID();
    const timestamp = now();
    this.db.prepare(`INSERT INTO import_batches
      (id, source_name, source_hash, status, total_rows, valid_rows, invalid_rows, metadata_json, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`)
      .run(id, data.sourceName, data.sourceHash, data.status, data.totalRows, data.validRows, data.invalidRows,
        JSON.stringify(data.metadata), timestamp, timestamp);
    return this.getImportBatch(id);
  }

  getImportBatch(id) {
    this.assertOpen();
    const row = this.db.prepare('SELECT * FROM import_batches WHERE id = ?').get(id);
    return mapJson(row, { metadata_json: 'metadata' });
  }

  listImportBatches(input) {
    this.assertOpen();
    const { limit, offset } = validatePagination(input);
    const active = input?.currentOnly ? this.getActiveMaster() : null;
    if (input?.currentOnly) return active && !offset ? [active] : [];
    return this.db.prepare('SELECT * FROM import_batches ORDER BY created_at DESC LIMIT ? OFFSET ?')
      .all(limit, offset).map((row) => mapJson(row, { metadata_json: 'metadata' }));
  }

  deleteImportBatch(id) {
    this.assertOpen();
    if (this.getActiveMaster()?.id === id) throw new ValidationError('不能删除当前总表。', 'id');
    return this.db.prepare('DELETE FROM import_batches WHERE id = ?').run(id).changes === 1;
  }

  findImportedBatchByHash(sourceHash) {
    this.assertOpen();
    if (typeof sourceHash !== 'string' || !sourceHash) return null;
    return this.db.prepare("SELECT * FROM import_batches WHERE source_hash = ? AND status = 'imported'").get(sourceHash) || null;
  }

  saveMappingRule(input) {
    this.assertOpen();
    const data = validateMappingRule(input);
    const id = data.id || randomUUID();
    const timestamp = now();
    this.db.prepare(`INSERT INTO import_mapping_rules
      (id, name, headers_signature, mapping_json, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?)
      ON CONFLICT(id) DO UPDATE SET name=excluded.name, headers_signature=excluded.headers_signature,
        mapping_json=excluded.mapping_json, updated_at=excluded.updated_at`)
      .run(id, data.name, data.headersSignature, JSON.stringify(data.mapping), timestamp, timestamp);
    return mapJson(this.db.prepare('SELECT * FROM import_mapping_rules WHERE id = ?').get(id), { mapping_json: 'mapping' });
  }

  listMappingRules() {
    this.assertOpen();
    return this.db.prepare('SELECT * FROM import_mapping_rules ORDER BY updated_at DESC').all()
      .map((row) => mapJson(row, { mapping_json: 'mapping' }));
  }

  findMappingRule(headersSignature) {
    this.assertOpen();
    const row = this.db.prepare('SELECT * FROM import_mapping_rules WHERE headers_signature = ? ORDER BY updated_at DESC LIMIT 1')
      .get(headersSignature);
    return mapJson(row, { mapping_json: 'mapping' });
  }

  getActiveMaster() {
    const pointer = this.getSetting('internal.activeMaster');
    if (pointer?.value === null) return null;
    const batch = pointer?.value && this.getImportBatch(pointer.value);
    if (batch?.status === 'imported' && !batch.metadata.businessSource) return batch;
    // Missing legacy pointers must never broaden a query to all imports.
    const previous = this.db.prepare(`SELECT id FROM import_batches b WHERE status='imported' AND valid_rows>0
      AND json_type(metadata_json,'$.businessSource') IS NULL
      AND EXISTS (SELECT 1 FROM json_each(b.metadata_json,'$.worksheets') s WHERE json_array_length(s.value,'$.fields')>0)
      ORDER BY created_at DESC,rowid DESC LIMIT 1`).get();
    return previous ? this.getImportBatch(previous.id) : null;
  }

  currentMaster() { return master.currentMaster(this); }

  getImportedFieldKeys() {
    return new Set(this.currentMaster().fields.map(f => f.key));
  }

  getImportedTemplateSources() {
    const sources = new Map();
    const ambiguous = new Set();
    for (const { header, key } of this.currentMaster().fields) {
      if (!header || ambiguous.has(header)) continue;
      if (sources.has(header)) { sources.delete(header); ambiguous.add(header); }
      else sources.set(header, 'import:' + key);
    }
    return sources;
  }

  generationVersion(id) {
    return master.applyCurrentSources(this, this.getTemplateVersion(id), true);
  }

  commitExcelImport({ id, sourceName, sourceHash, sheets, totalRows, validRows, invalidRows, metadata, replaceMaster = false }) {
    this.assertOpen();
    const save = () => {
      const batch = this.createImportBatch({
        id,
        sourceName,
        sourceHash,
        status: 'imported',
        totalRows,
        validRows,
        invalidRows,
        metadata
      });
      const insertSource = this.db.prepare(`INSERT INTO import_source_rows
        (id, batch_id, sheet_name, row_number, raw_json, normalized_json, delivery_item_id,
         validation_json, fingerprint, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`);
      let sequence = 0;
      for (const sheet of sheets) {
        for (const row of sheet.rows) {
          let item = null;
          if (row.errors.length === 0) {
            sequence += 1;
            item = this.createDeliveryItem({
              ...row.normalized,
              batchId: batch.id,
              rowNumber: sequence,
              metadata: {
                ...row.normalized.metadata,
                sourceSheet: sheet.name,
                sourceRow: row.rowNumber
              }
            });
          }
          insertSource.run(randomUUID(), batch.id, sheet.name, row.rowNumber, JSON.stringify(row.raw),
            JSON.stringify(row.normalized), item?.id || null, JSON.stringify(row.errors), row.fingerprint, now());
        }
      }
      if (sequence !== validRows) throw new Error('Master import row count mismatch');
      let invalidTemplates = 0;
      if (replaceMaster) {
        this.setSetting({ key: 'internal.activeMaster', value: batch.id });
        const keys = this.getImportedFieldKeys();
        const settings = this.getSetting('internal.dynamicFields')?.value;
        if (settings) this.setSetting({ key: 'internal.dynamicFields', value: Object.fromEntries(
          Object.entries(settings).filter(([key]) => keys.has(key)).map(([key, { width, type }]) => [key, { width, type }])) });
        invalidTemplates = master.refreshMappings(this);
      }
      return { batch, importedRows: sequence, invalidTemplates };
    };
    return this.db.isTransaction ? save() : this.transaction(save);
  }

  createDeliveryItem(input) {
    this.assertOpen();
    const data = validateDeliveryItem(input);
    const id = data.id || randomUUID();
    const timestamp = now();
    this.db.prepare(`INSERT INTO delivery_items
      (id, batch_id, row_number, customer_code, customer_name, delivery_address, product_code, product_name,
       quantity, unit, lot_number, delivery_date, metadata_json, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`)
      .run(id, data.batchId, data.rowNumber, data.customerCode, data.customerName, data.deliveryAddress,
        data.productCode, data.productName, data.quantity, data.unit, data.lotNumber, data.deliveryDate,
        JSON.stringify(data.metadata), timestamp, timestamp);
    return this.getDeliveryItem(id);
  }

  getDeliveryItem(id) {
    this.assertOpen();
    return mapJson(this.db.prepare('SELECT * FROM delivery_items WHERE id = ?').get(id), { metadata_json: 'metadata' });
  }

  getDeliveryItemDetail(id) {
    this.assertOpen();
    const row = this.db.prepare(`SELECT d.*, b.source_name, b.created_at AS imported_at,
      s.sheet_name AS source_sheet, s.row_number AS source_row
      FROM delivery_items d LEFT JOIN import_batches b ON b.id=d.batch_id
      LEFT JOIN import_source_rows s ON s.delivery_item_id=d.id WHERE d.id=?`).get(id);
    if (!row) return null;
    const item = mapJson(row, { metadata_json: 'metadata' });
    item.audit = this.db.prepare('SELECT * FROM delivery_item_audit WHERE delivery_item_id=? ORDER BY created_at DESC').all(id)
      .map((entry) => mapJson(entry, { before_json: 'before', after_json: 'after' }));
    return item;
  }

  listDeliveryItems(input) {
    this.assertOpen();
    const query = validateDeliveryQuery(input);
    const dynamicSort = dynamicQuery(input?.dynamicSort);
    const dynamicFilter = dynamicQuery(input?.dynamicFilter);
    const active = this.getActiveMaster();
    if (active && (dynamicSort || dynamicFilter)) {
      const keys = this.getImportedFieldKeys();
      if ([dynamicSort, dynamicFilter].some(option => option && !keys.has(option.key))) {
        throw new ValidationError('该列已不在当前总表，请重新选择。', 'dynamic');
      }
    }
    const where = ['d.deleted_at IS NULL'];
    if (active) where.push('d.batch_id = ?');
    const params = active ? [active.id] : [];
    const like = (column, value) => { if (value) { where.push(`${column} LIKE ? ESCAPE '\\'`); params.push(`%${value.replace(/[\\%_]/g, '\\$&')}%`); } };
    if (query.keyword) {
      const sourceKeyword = `%${query.keyword.replace(/[\\%_]/g, '\\$&')}%`;
      // Ordinary search terms can be screened cheaply before expanding the JSON array.
      const changesWhenRendered = /[\x00-\x1f"\\]/.test(query.keyword) || /^[\dEe+.\-]+$/.test(query.keyword);
      const prefilter = changesWhenRendered ? '' : "d.metadata_json LIKE ? ESCAPE '\\' AND ";
      const baseSearch = active ? 'd.customer_name LIKE ?' :
        'd.customer_name LIKE ? OR d.customer_code LIKE ? OR d.product_name LIKE ? OR d.product_code LIKE ? OR d.lot_number LIKE ?';
      where.push(`(CAST(d.serial AS TEXT) = ? OR ${baseSearch} OR (${prefilter}(
          EXISTS (SELECT 1 FROM json_each(d.metadata_json, '$.dynamicValues') AS edit
            WHERE CAST(edit.value AS TEXT) LIKE ? ESCAPE '\\')
          OR EXISTS (SELECT 1 FROM json_each(d.metadata_json, '$.sourceColumns') AS source
            WHERE NOT EXISTS (SELECT 1 FROM json_each(d.metadata_json, '$.dynamicValues') AS edit
              WHERE edit.key = json_extract(source.value, '$.key'))
            AND (CAST(json_extract(source.value, '$.value') AS TEXT) LIKE ? ESCAPE '\\'
              OR json_extract(source.value, '$.display') LIKE ? ESCAPE '\\')))))`);
      params.push(query.keyword);
      for (let i = 0; i < (active ? 1 : 5); i += 1) params.push(`%${query.keyword}%`);
      if (prefilter) params.push(sourceKeyword);
      params.push(sourceKeyword, sourceKeyword, sourceKeyword);
    }
    like('d.customer_name', query.customer); like('d.product_name', query.product);
    if (query.unassigned) where.push("(d.customer_name IS NULL OR d.customer_name = '')");
    like("json_extract(d.metadata_json, '$.masterData.materialCode')", query.materialCode);
    like("json_extract(d.metadata_json, '$.masterData.specification')", query.specification);
    like("json_extract(d.metadata_json, '$.masterData.purchaseOrder')", query.purchaseOrder);
    if (query.batchId) { where.push('d.batch_id=?'); params.push(query.batchId); }
    if (query.dateFrom) { where.push('d.delivery_date>=?'); params.push(query.dateFrom); }
    if (query.dateTo) { where.push('d.delivery_date<=?'); params.push(query.dateTo); }
    if (query.quantityMin !== null) { where.push('d.quantity>=?'); params.push(query.quantityMin); }
    if (query.quantityMax !== null) { where.push('d.quantity<=?'); params.push(query.quantityMax); }
    if (dynamicFilter) {
      const expression = 'dynamic_value(d.metadata_json, ?, ?)';
      params.push(dynamicFilter.key, dynamicFilter.op === 'empty' ? 'text' : dynamicFilter.type);
      if (dynamicFilter.op === 'empty') {
        where.push(`${expression} IS NULL`);
      } else if (dynamicFilter.op === 'contains' && dynamicFilter.type === 'text') {
        if (!dynamicFilter.value || typeof dynamicFilter.value !== 'string') throw new ValidationError('请输入筛选值。', 'dynamic');
        like(expression, dynamicFilter.value);
      } else {
        const operator = new Map([['equal', '='], ['min', '>='], ['max', '<=']]).get(dynamicFilter.op);
        const value = dynamicFields.convert(dynamicFilter.value, dynamicFilter.type);
        if (!operator || value === null) throw new ValidationError('动态列筛选值无效。', 'dynamic');
        where.push(`${expression} ${operator} ?`);
        params.push(value);
      }
    }
    const clause = where.join(' AND ');
    const sort = dynamicSort ? 'dynamic_value(d.metadata_json, ?, ?)' : { createdAt: 'd.created_at', customerName: 'd.customer_name', productName: 'd.product_name', quantity: 'd.quantity', deliveryDate: 'd.delivery_date', batch: 'b.source_name', updatedAt: 'd.updated_at', serial: 'd.serial', sourceOrder: 'd.row_number' }[query.sortBy];
    const sortParams = dynamicSort ? [dynamicSort.key, dynamicSort.type] : [];
    const rows = this.db.prepare(`SELECT d.*, b.source_name
      FROM delivery_items d LEFT JOIN import_batches b ON b.id=d.batch_id
      WHERE ${clause} ORDER BY ${sort} ${query.sortDirection.toUpperCase()}${dynamicSort ? ' NULLS LAST' : ''}, d.id ASC LIMIT ? OFFSET ?`)
      .all(...params, ...sortParams, query.limit, query.offset).map((row) => mapJson(row, { metadata_json: 'metadata' }));
    const source = this.db.prepare(`SELECT sheet_name AS source_sheet, row_number AS source_row
      FROM import_source_rows WHERE batch_id = ? AND delivery_item_id = ?`);
    for (const row of rows) {
      if (row.metadata?.sourceSheet && Number.isSafeInteger(row.metadata.sourceRow)) {
        row.source_sheet = row.metadata.sourceSheet;
        row.source_row = row.metadata.sourceRow;
      } else {
        Object.assign(row, (row.batch_id && source.get(row.batch_id, row.id)) || { source_sheet: null, source_row: null });
      }
    }
    const filtered = this.db.prepare(`SELECT COUNT(*) AS count FROM delivery_items d WHERE ${clause}`).get(...params).count;
    const total = this.db.prepare('SELECT COUNT(*) AS count FROM delivery_items WHERE deleted_at IS NULL AND (? IS NULL OR batch_id=?)').get(active?.id ?? null, active?.id ?? null).count;
    return { rows, total, filtered, limit: query.limit, offset: query.offset };
  }

  assignCustomers(input) {
    this.assertOpen();
    const ids = validateIdList(input);
    const company = input.companyId ? this.getCompany(input.companyId) : null;
    if (input.companyId && !company?.is_active) throw new ValidationError('请选择启用的目标客户。', 'companyId');
    return this.transaction(() => {
      const items = this.getDeliveryItemsByIds({ ids });
      if (items.length !== ids.length) throw new ValidationError('部分产品已删除，请刷新后重试。', 'itemIds');
      const update = this.db.prepare('UPDATE delivery_items SET customer_name=?, updated_at=? WHERE id=?');
      const audit = this.db.prepare(`INSERT INTO delivery_item_audit
        (id,delivery_item_id,action,before_json,after_json,actor,created_at) VALUES (?,?,'update',?,?,'local-user',?)`);
      const timestamp = now();
      for (const item of items) {
        const name = company?.name ?? null;
        if (name === item.customer_name) continue;
        update.run(name, timestamp, item.id);
        audit.run(randomUUID(), item.id, JSON.stringify(item), JSON.stringify(this.getDeliveryItem(item.id)), timestamp);
      }
      return { affected: items.length };
    });
  }

  updateDynamicField(input) {
    const ids = validateIdList(input);
    const fields = input.fields === undefined ? [input] : input.fields;
    if (!Array.isArray(fields) || fields.length < 1 || fields.length > 16384) {
      throw new ValidationError('编辑字段列表无效。', 'fields');
    }
    const changes = new Map(fields.map(entry => {
      const { key, type } = dynamicQuery(entry);
      if (entry.value != null && (!['string', 'number', 'boolean'].includes(typeof entry.value) || String(entry.value).length > 32767)) {
        throw new ValidationError('动态字段值无效或超过长度限制。', 'value');
      }
      const value = dynamicFields.convert(entry.value, type);
      if (value === null && entry.value != null && entry.value !== '') {
        throw new ValidationError('输入值与列类型不符。', 'value');
      }
      return [key, type === 'boolean' && value !== null ? Boolean(value) : value];
    }));
    return this.transaction(() => {
      const items = this.getDeliveryItemsByIds({ ids });
      if (items.length !== ids.length || items.some(item => {
        const keys = new Set(item.metadata?.sourceColumns?.map(column => column.key));
        return [...changes.keys()].some(key => !keys.has(key));
      })) {
        throw new ValidationError('部分记录已删除或缺少该列，未保存更改。', 'key');
      }
      const update = this.db.prepare('UPDATE delivery_items SET metadata_json=?, updated_at=? WHERE id=?');
      const audit = this.db.prepare(`INSERT INTO delivery_item_audit
        (id,delivery_item_id,action,before_json,after_json,actor,created_at) VALUES (?,?,'update',?,?,'local-user',?)`);
      const timestamp = now();
      for (const item of items) {
        const metadata = { ...item.metadata, dynamicValues: { ...item.metadata.dynamicValues, ...Object.fromEntries(changes) } };
        if (metadata.masterData) {
          metadata.masterData = { ...metadata.masterData };
          for (const [key, column] of Object.entries(metadata.semanticSources || {})) {
            if (changes.has(column) && Object.hasOwn(metadata.masterData, key)) metadata.masterData[key] = changes.get(column);
          }
        }
        update.run(JSON.stringify(metadata), timestamp, item.id);
        audit.run(randomUUID(), item.id, JSON.stringify(item), JSON.stringify({ ...item, metadata, updated_at: timestamp }), timestamp);
      }
      return { affected: items.length };
    });
  }

  updateDeliveryItem(id, input) {
    this.assertOpen();
    const existing = this.getDeliveryItem(id);
    if (!existing) return null;
    const metadata = input?.metadata && typeof input.metadata === 'object'
      ? { ...input.metadata, ...Object.fromEntries(['sourceColumns', 'dynamicValues']
        .filter(key => Object.hasOwn(existing.metadata || {}, key)).map(key => [key, existing.metadata[key]])) }
      : existing.metadata;
    const data = validateDeliveryItem({
      batchId: existing.batch_id,
      rowNumber: existing.row_number,
      customerCode: existing.customer_code,
      customerName: existing.customer_name,
      deliveryAddress: existing.delivery_address,
      productCode: existing.product_code,
      productName: existing.product_name,
      quantity: existing.quantity,
      unit: existing.unit,
      lotNumber: existing.lot_number,
      deliveryDate: existing.delivery_date,
      ...input,
      metadata,
      id
    });
    return this.transaction(() => {
    this.db.prepare(`UPDATE delivery_items SET batch_id = ?, row_number = ?, customer_code = ?, customer_name = ?,
      delivery_address = ?, product_code = ?, product_name = ?, quantity = ?, unit = ?, lot_number = ?,
      delivery_date = ?, metadata_json = ?, updated_at = ? WHERE id = ?`)
      .run(data.batchId, data.rowNumber, data.customerCode, data.customerName, data.deliveryAddress,
        data.productCode, data.productName, data.quantity, data.unit, data.lotNumber, data.deliveryDate,
        JSON.stringify(data.metadata), now(), id);
    const updated = this.getDeliveryItem(id);
    this.db.prepare(`INSERT INTO delivery_item_audit (id, delivery_item_id, action, before_json, after_json, actor, created_at)
      VALUES (?, ?, 'update', ?, ?, 'local-user', ?)`).run(randomUUID(), id, JSON.stringify(existing), JSON.stringify(updated), now());
    return updated;
    });
  }

  deleteDeliveryItem(id) {
    this.assertOpen();
    return this.softDeleteDeliveryItems({ ids: [id] }).affected === 1;
  }

  softDeleteDeliveryItems(input) {
    this.assertOpen();
    const ids = validateIdList(input);
    return this.transaction(() => {
      const get = this.db.prepare('SELECT * FROM delivery_items WHERE id=? AND deleted_at IS NULL');
      const update = this.db.prepare('UPDATE delivery_items SET deleted_at=?, deleted_by=?, updated_at=? WHERE id=? AND deleted_at IS NULL');
      const audit = this.db.prepare(`INSERT INTO delivery_item_audit (id, delivery_item_id, action, before_json, after_json, actor, created_at) VALUES (?, ?, 'delete', ?, NULL, 'local-user', ?)`);
      let affected = 0;
      for (const id of ids) { const before = get.get(id); if (!before) continue; const timestamp = now(); affected += update.run(timestamp, 'local-user', timestamp, id).changes; audit.run(randomUUID(), id, JSON.stringify(before), timestamp); }
      return { affected };
    });
  }

  getDeliveryItemsByIds(input) {
    this.assertOpen();
    const ids = validateIdList(input);
    const active = this.getActiveMaster();
    const statement = this.db.prepare('SELECT * FROM delivery_items WHERE id=? AND deleted_at IS NULL AND (? IS NULL OR batch_id=?)');
    const items = ids.map(id => statement.get(id, active?.id ?? null, active?.id ?? null)).filter(Boolean);
    if (active && input.sourceOrder) items.sort((a, b) => a.row_number - b.row_number);
    return items.map(row => mapJson(row, { metadata_json: 'metadata' }));
  }

  saveCompanyTemplate(input) {
    this.assertOpen();
    const data = validateCompanyTemplate(input);
    const id = data.id || randomUUID();
    const timestamp = now();
    return this.transaction(() => {
      if (data.isDefault) this.db.exec('UPDATE company_templates SET is_default = 0');
      this.db.prepare(`INSERT INTO company_templates
        (id, name, company_name, address, phone, email, tax_id, logo_path, is_default, config_json, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(id) DO UPDATE SET name=excluded.name, company_name=excluded.company_name, address=excluded.address,
          phone=excluded.phone, email=excluded.email, tax_id=excluded.tax_id, logo_path=excluded.logo_path,
          is_default=excluded.is_default, config_json=excluded.config_json, updated_at=excluded.updated_at`)
        .run(id, data.name, data.companyName, data.address, data.phone, data.email, data.taxId, data.logoPath,
          data.isDefault ? 1 : 0, JSON.stringify(data.config), timestamp, timestamp);
      return mapJson(this.db.prepare('SELECT * FROM company_templates WHERE id = ?').get(id), { config_json: 'config' });
    });
  }

  createDeliveryNote(input) {
    this.assertOpen();
    const data = validateDeliveryNote(input);
    const id = data.id || randomUUID();
    const timestamp = now();
    this.db.prepare(`INSERT INTO delivery_notes
      (id, batch_id, template_id, note_number, customer_name, customer_address, delivery_date, status, totals_json, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`)
      .run(id, data.batchId, data.templateId, data.noteNumber, data.customerName, data.customerAddress,
        data.deliveryDate, data.status, JSON.stringify(data.totals), timestamp, timestamp);
    return mapJson(this.db.prepare('SELECT * FROM delivery_notes WHERE id = ?').get(id), { totals_json: 'totals' });
  }

  nextDeliveryNoteNumber(deliveryDate, reserve = true) {
    this.assertOpen();
    const key = deliveryDate.replaceAll('-', '');
    const existing = this.db.prepare('SELECT last_value FROM delivery_note_number_sequences WHERE date_key=?').get(key);
    const compatible = this.db.prepare(`SELECT MAX(CAST(substr(note_number, -4) AS INTEGER)) AS last_value
      FROM delivery_notes WHERE note_number GLOB ? OR note_number GLOB ?`).get(
      key + '-[0-9][0-9][0-9][0-9]', 'DN-' + key + '-[0-9][0-9][0-9][0-9]');
    const value = Math.max(existing?.last_value || 0, compatible.last_value || 0) + 1;
    if (value > 9999) throw new ValidationError('此送货日期的 9999 个单据编号已用完。', 'noteNumber');
    if (reserve) this.db.prepare(`INSERT INTO delivery_note_number_sequences (date_key,last_value) VALUES (?,?)
      ON CONFLICT(date_key) DO UPDATE SET last_value=excluded.last_value`).run(key, value);
    return `${key}-${String(value).padStart(4, '0')}`;
  }

  saveGeneratedDeliveryNote({ data, items, model, templateVersion, outputPath, workbook, finalizeFile }) {
    this.assertOpen();
    return this.transaction(() => {
      const id = randomUUID(); const timestamp = now(); const noteNumber = model.noteNumber;
      if (this.nextDeliveryNoteNumber(data.deliveryDate) !== noteNumber) {
        throw new ValidationError('单据编号已变更，请返回并重新预览。', 'noteNumber');
      }
      this.db.prepare(`INSERT INTO delivery_notes
        (id,batch_id,template_id,note_number,customer_name,customer_address,delivery_date,status,totals_json,created_at,updated_at,
         recipient_contact,sender_name,sender_contact,output_path,generated_at,info_json)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`).run(id, items[0]?.batch_id || null, data.templateId, noteNumber,
        data.recipientName, data.deliveryAddress, data.deliveryDate, 'finalized', JSON.stringify(model.totals), timestamp, timestamp,
        data.recipientContact, data.senderName, data.senderContact, outputPath, timestamp,
        JSON.stringify({ templateId: templateVersion?.template_id || model.template.id, templateVersionId: data.templateVersionId, pageCount: model.pageCount, business: data.business, partners: data.partnerSnapshots }));
      require('./delivery-memory').remember(this, data, timestamp);
      if(data.templateVersionId)this.db.prepare('UPDATE delivery_notes SET template_version_id=? WHERE id=?').run(data.templateVersionId,id);
      const insert = this.db.prepare('INSERT INTO delivery_note_items (note_id,item_id,sequence,snapshot_json) VALUES (?,?,?,?)');
      items.forEach((item, index) => insert.run(id, item.id, index, JSON.stringify({ ...item, line: model.lines[index] })));
      if (data.saveParties) {
        const party = this.db.prepare(`INSERT INTO delivery_parties (id,kind,name,contact,address,created_at,updated_at) VALUES (?,?,?,?,?,?,?)
          ON CONFLICT(kind,name,contact,address) DO UPDATE SET updated_at=excluded.updated_at`);
        if (!data.partnerSnapshots?.recipient) party.run(randomUUID(), 'recipient', data.recipientName, data.recipientContact, data.deliveryAddress, timestamp, timestamp);
        if (data.senderName) party.run(randomUUID(), 'sender', data.senderName, data.senderContact, null, timestamp, timestamp);
      }
      if (workbook) this.saveGeneratedWorkbook('note', id, workbook);
      if (finalizeFile) finalizeFile();
      return this.getDeliveryNoteHistoryItem(id);
    });
  }

  getDeliveryNoteHistoryItem(id) {
    this.assertOpen();
    const row = this.db.prepare('SELECT * FROM delivery_notes WHERE id=?').get(id);
    if (!row) return null;
    const note = mapJson(row, { totals_json: 'totals', info_json: 'info' });
    note.items = this.db.prepare('SELECT sequence,snapshot_json FROM delivery_note_items WHERE note_id=? ORDER BY sequence').all(id)
      .map((item) => ({ sequence: item.sequence, snapshot: parseJson(item.snapshot_json) }));
    return note;
  }

  listDeliveryNoteHistory(input = {}) {
    this.assertOpen(); const { limit, offset } = validatePagination(input);
    return this.db.prepare(`SELECT n.*, t.name AS template_name FROM delivery_notes n LEFT JOIN excel_template_versions v ON v.id=n.template_version_id
      LEFT JOIN excel_templates t ON t.id=v.template_id WHERE n.generated_at IS NOT NULL ORDER BY n.generated_at DESC LIMIT ? OFFSET ?`).all(limit, offset)
      .map((row) => mapJson(row, { totals_json: 'totals', info_json: 'info' }));
  }

  listDeliveryParties(kind) {
    this.assertOpen();
    if (!['recipient', 'sender'].includes(kind)) throw new ValidationError('kind is invalid', 'kind');
    return this.db.prepare('SELECT * FROM delivery_parties WHERE kind=? ORDER BY updated_at DESC LIMIT 100').all(kind);
  }

  saveGeneratedLabelBatch({ data, model, outputPath, workbook, finalizeFile }) {
    this.assertOpen();
    return this.transaction(() => {
      const id=randomUUID(),timestamp=now();
      this.db.prepare(`INSERT INTO label_batches (id,template_id,label_width,label_height,qr_size,item_count,output_path,created_at,generated_at,metadata_json,template_version_id)
        VALUES (?,?,?,?,?,?,?,?,?,?,?)`).run(id,data.templateId,data.labelWidth,data.labelHeight,data.qrSize,model.labels.length,outputPath,timestamp,timestamp,JSON.stringify({pageCount:model.pageCount,templateVersionId:data.templateVersionId,business:model.business}),data.templateVersionId);
      const insert=this.db.prepare(`INSERT INTO labels (id,delivery_item_id,delivery_note_id,label_type,copies,payload_json,status,created_at,updated_at,batch_id,sequence,template_id,qr_content,snapshot_json)
        VALUES (?,?,NULL,?,1,?,'generated',?,?,?,?,?,?,?)`);
      model.labels.forEach((label,index)=>{const {qrBuffer,qrDataUrl,...snapshot}=label;insert.run(randomUUID(),label.itemId,'warehouse',JSON.stringify({schema:'smart-delivery-label/v1'}),timestamp,timestamp,id,index,data.templateId,label.qrContent,JSON.stringify(snapshot))});
      if (workbook) this.saveGeneratedWorkbook('label', id, workbook);
      if(finalizeFile)finalizeFile();return this.getLabelBatch(id);
    });
  }

  saveGeneratedWorkbook(kind, id, bytes) {
    this.db.prepare('INSERT INTO generated_workbooks (kind,history_id,workbook) VALUES (?,?,?)').run(kind, id, bytes);
  }

  getGeneratedWorkbook(kind, id) {
    const row = this.db.prepare('SELECT workbook FROM generated_workbooks WHERE kind=? AND history_id=?').get(kind, id);
    return row ? Buffer.from(row.workbook) : null;
  }

  getLabelBatch(id) {
    this.assertOpen(); const row=this.db.prepare('SELECT * FROM label_batches WHERE id=?').get(id); if(!row)return null;
    const batch=mapJson(row,{metadata_json:'metadata'});batch.labels=this.db.prepare('SELECT sequence,qr_content,snapshot_json FROM labels WHERE batch_id=? ORDER BY sequence').all(id).map(x=>({sequence:x.sequence,qr_content:x.qr_content,snapshot:parseJson(x.snapshot_json)}));return batch;
  }

  listLabelHistory(input={}) {
    this.assertOpen();const {limit,offset}=validatePagination(input);return this.db.prepare(`SELECT b.*, t.name AS template_name, c.name AS company_name FROM label_batches b LEFT JOIN excel_template_versions v ON v.id=b.template_version_id
      LEFT JOIN excel_templates t ON t.id=v.template_id LEFT JOIN companies c ON c.id=t.company_id ORDER BY b.generated_at DESC LIMIT ? OFFSET ?`).all(limit,offset).map(row=>mapJson(row,{metadata_json:'metadata'}));
  }

  saveCompany(input) {
    const data = require('../../shared/contracts').validateCompany(input);
    return this.transaction(() => {
      const id = data.id || randomUUID(), timestamp = now();
      const oldName = this.getCompany(id)?.name;
      if (data.id && !this.getCompany(id)?.is_active) throw new ValidationError('只能编辑有效公司。', 'companyId');
      if (data.isActive || data.id) this.checkCompanyName(data.name, id);
      this.db.prepare(`INSERT INTO companies (id,name,address,contact,is_active,created_at,updated_at) VALUES (?,?,?,?,?,?,?)
        ON CONFLICT(id) DO UPDATE SET name=excluded.name,address=excluded.address,contact=excluded.contact,updated_at=excluded.updated_at`)
        .run(id, data.name, data.address, data.contact, data.isActive ? 1 : 0, timestamp, timestamp);
      const linked = this.getCompany(id).recipient_partner_id;
      if (linked && data.isActive) {
        const previous = this.db.prepare('SELECT name FROM trading_partners WHERE id=? AND deleted_at IS NULL').get(linked);
        if (previous && previous.name === oldName && oldName !== data.name)
          this.db.prepare('UPDATE trading_partners SET name=?,updated_at=? WHERE id=?').run(data.name,timestamp,linked);
      } else if (data.isActive) {
        const available = this.db.prepare(`SELECT id FROM trading_partners WHERE name=? AND deleted_at IS NULL
          AND origin_company_id IS NULL`).get(data.name);
        const partnerId = available?.id || randomUUID();
        if (available) {
          this.db.prepare('UPDATE trading_partners SET is_recipient=1,origin_company_id=? WHERE id=?').run(id, partnerId);
        } else {
          this.db.prepare(`INSERT INTO trading_partners (id,name,is_sender,is_recipient,created_at,updated_at,origin_company_id)
            VALUES (?,?,0,1,?,?,?)`).run(partnerId, data.name, timestamp, timestamp, id);
        }
        this.db.prepare('UPDATE companies SET recipient_partner_id=? WHERE id=?').run(partnerId, id);
      }
      return this.getCompany(id);
    });
  }

  checkCompanyName(name, id) {
    if (this.db.prepare('SELECT 1 FROM companies WHERE name=? AND is_active=1 AND id<>?').get(name, id)) {
      throw new ValidationError('已有同名的有效公司，请使用其他公司名称。', 'name');
    }
  }

  getCompany(id){this.assertOpen();return this.db.prepare('SELECT * FROM companies WHERE id=?').get(id)||null;}
  listCompanies(input={}){this.assertOpen();const keyword=typeof input.keyword==='string'?input.keyword.trim():'';return this.db.prepare(`SELECT * FROM companies WHERE is_active=? AND (?='' OR name LIKE ?) ORDER BY name`).all(input.deleted===true?0:1,keyword,`%${keyword}%`);}
  setCompanyDeleted(id, deleted) {
    return this.transaction(() => {
      const company = this.getCompany(id);
      if (!company || Boolean(company.is_active) !== deleted) return false;
      if (!deleted) this.checkCompanyName(company.name, id);
      return this.db.prepare('UPDATE companies SET is_active=?,updated_at=? WHERE id=?')
        .run(deleted ? 0 : 1, now(), id).changes === 1;
    });
  }

  createTemplateVersion({companyId,kind,name,mapping,sourceName,workbook,analysis,templateId}) {
    this.assertOpen();if(!Buffer.isBuffer(workbook)||!workbook.length)throw new ValidationError('workbook is required','workbook');
    return this.transaction(()=>{
      if (!this.getCompany(companyId)?.is_active) throw new ValidationError('公司不可用。', 'companyId');
      const timestamp=now(),id=templateId||randomUUID();
      this.checkTemplateName(companyId, kind, name, id);
      if(!templateId)this.db.prepare(`INSERT INTO excel_templates (id,company_id,kind,name,is_active,created_at,updated_at) VALUES (?,?,?,?,1,?,?)`).run(id,companyId,kind,name,timestamp,timestamp);
      else {const existing=this.db.prepare('SELECT 1 FROM excel_templates WHERE id=? AND company_id=? AND kind=? AND is_active=1').get(id,companyId,kind);if(!existing)throw new ValidationError('请选择有效的模板。','templateId');this.db.prepare('UPDATE excel_templates SET name=?,updated_at=? WHERE id=?').run(name,timestamp,id);}
      const version=(this.db.prepare('SELECT COALESCE(MAX(version),0)+1 value FROM excel_template_versions WHERE template_id=?').get(id).value),versionId=randomUUID(),hash=createHash('sha256').update(workbook).digest('hex');
      this.db.prepare(`INSERT INTO excel_template_versions (id,template_id,version,source_name,workbook_blob,workbook_hash,mapping_json,analysis_json,is_supported,created_at) VALUES (?,?,?,?,?,?,?,?,1,?)`)
        .run(versionId,id,version,sourceName,workbook,hash,JSON.stringify(mapping),JSON.stringify(analysis),timestamp);this.db.prepare('UPDATE excel_templates SET current_version_id=?,updated_at=? WHERE id=?').run(versionId,timestamp,id);
      master.refreshMappings(this, versionId);
      return this.getTemplate(id);});
  }

  checkTemplateName(companyId, kind, name, id) {
    if (this.db.prepare('SELECT 1 FROM excel_templates WHERE company_id=? AND kind=? AND name=? AND is_active=1 AND id<>?')
      .get(companyId, kind, name, id)) {
      throw new ValidationError('该公司已有同类型的同名有效模板，请使用其他模板名称。', 'name');
    }
  }

  getTemplate(id){this.assertOpen();const template=this.db.prepare('SELECT * FROM excel_templates WHERE id=?').get(id);if(!template)return null;template.has_history=Boolean(this.db.prepare(`SELECT 1 FROM excel_template_versions v WHERE v.template_id=? AND (EXISTS (SELECT 1 FROM delivery_notes WHERE template_version_id=v.id) OR EXISTS (SELECT 1 FROM label_batches WHERE template_version_id=v.id)) LIMIT 1`).get(id));template.versions=this.db.prepare('SELECT id,template_id,version,source_name,workbook_hash,mapping_json,analysis_json,is_supported,created_at FROM excel_template_versions WHERE template_id=? ORDER BY version DESC').all(id).map(x=>mapJson(x,{mapping_json:'mapping',analysis_json:'analysis'}));return template;}
  getTemplateVersion(id){this.assertOpen();const row=this.db.prepare('SELECT * FROM excel_template_versions WHERE id=?').get(id);const result=mapJson(row,{mapping_json:'mapping',analysis_json:'analysis'});if(result?.workbook_blob&&!Buffer.isBuffer(result.workbook_blob))result.workbook_blob=Buffer.from(result.workbook_blob);return result;}
  listTemplates(companyId,kind){this.assertOpen();return this.db.prepare(`SELECT t.*,v.version current_version FROM excel_templates t LEFT JOIN excel_template_versions v ON v.id=t.current_version_id WHERE t.company_id=? AND (? IS NULL OR t.kind=?) ORDER BY t.kind,t.name`).all(companyId,kind||null,kind||null);}
  listBusinessTemplateVersions() {
    this.assertOpen();
    return this.db.prepare(`SELECT v.id,v.version,v.mapping_json,v.analysis_json,t.name AS template_name,t.kind,c.name AS company_name
      FROM excel_template_versions v JOIN excel_templates t ON t.id=v.template_id JOIN companies c ON c.id=t.company_id
      WHERE t.is_active=1 AND c.is_active=1 AND v.is_supported=1
      ORDER BY v.created_at DESC, v.version DESC LIMIT 250`)
      .all().map(row => mapJson(row, { mapping_json: 'mapping', analysis_json: 'analysis' }));
  }
  setTemplateActive(id, active) {
    return this.transaction(() => {
      const template = this.getTemplate(id);
      if (!template || Boolean(template.is_active) === active) return false;
      if (active && !this.getCompany(template.company_id)?.is_active) {
        throw new ValidationError('请先在回收站恢复所属公司。', 'companyId');
      }
      if (active) this.checkTemplateName(template.company_id, template.kind, template.name, id);
      this.db.prepare('UPDATE excel_templates SET is_active=?,updated_at=? WHERE id=?').run(active ? 1 : 0, now(), id);
      if (!active) {
        const column = template.kind === 'label' ? 'default_label_template_id' : 'default_delivery_template_id';
        this.db.prepare(`UPDATE companies SET ${column}=NULL,updated_at=? WHERE id=? AND ${column}=?`).run(now(), template.company_id, id);
      }
      return true;
    });
  }
  setDefaultTemplate(companyId,kind,templateId){this.assertOpen();const row=this.db.prepare('SELECT id FROM excel_templates WHERE id=? AND company_id=? AND kind=? AND is_active=1').get(templateId,companyId,kind);if(!row)throw new ValidationError('Active company template not found','templateId');const column=kind==='delivery_note'?'default_delivery_template_id':'default_label_template_id';this.db.prepare(`UPDATE companies SET ${column}=?,updated_at=? WHERE id=?`).run(templateId,now(),companyId);return this.getCompany(companyId);}
  restoreTemplateVersion(templateId,versionId){this.assertOpen();const template=this.db.prepare('SELECT * FROM excel_templates WHERE id=?').get(templateId),source=this.getTemplateVersion(versionId);if(!template||!source||source.template_id!==templateId)throw new ValidationError('Template version not found','versionId');return this.createTemplateVersion({companyId:template.company_id,kind:template.kind,name:template.name,mapping:source.mapping,sourceName:source.source_name,workbook:source.workbook_blob,analysis:{...source.analysis,restoredFrom:versionId},templateId});}

  setSetting(input) {
    this.assertOpen();
    const data = validateSetting(input);
    const timestamp = now();
    this.db.prepare(`INSERT INTO app_settings (key, value_json, created_at, updated_at) VALUES (?, ?, ?, ?)
      ON CONFLICT(key) DO UPDATE SET value_json=excluded.value_json, updated_at=excluded.updated_at`)
      .run(data.key, JSON.stringify(data.value), timestamp, timestamp);
    return this.getSetting(data.key);
  }

  listSettings() {
    this.assertOpen();return Object.fromEntries(this.db.prepare('SELECT key,value_json FROM app_settings ORDER BY key').all().map(row=>[row.key,parseJson(row.value_json)]));
  }

  getDatabaseStats() {
    this.assertOpen();const count=table=>this.db.prepare(`SELECT COUNT(*) count FROM ${table}`).get().count;
    const batch = this.getActiveMaster()?.id ?? null;
    const active=this.db.prepare('SELECT COUNT(*) count FROM delivery_items WHERE deleted_at IS NULL AND (? IS NULL OR batch_id=?)').get(batch,batch).count,deleted=this.db.prepare('SELECT COUNT(*) count FROM delivery_items WHERE deleted_at IS NOT NULL').get().count;
    const last=this.db.prepare('SELECT * FROM database_backups ORDER BY created_at DESC LIMIT 1').get()||null;
    let fileSize=0;for(const suffix of ['', '-wal', '-shm'])try{fileSize+=fs.statSync(`${this.databasePath}${suffix}`).size}catch{}
    return{...this.getHealth(),databasePath:this.databasePath,fileSize,deliveryItems:active,deletedItems:deleted,importBatches:count('import_batches'),deliveryNotes:count('delivery_notes'),labelBatches:count('label_batches'),companies:count('companies WHERE is_active=1'),templates:count('excel_templates WHERE is_active=1 AND company_id IN (SELECT id FROM companies WHERE is_active=1)'),templateVersions:count('excel_template_versions'),lastBackup:last};
  }

  listDeletedDeliveryItems(input={}) {
    this.assertOpen();const {limit,offset}=validatePagination(input),keyword=typeof input.keyword==='string'?input.keyword.trim().slice(0,200):'',batchId=input.batchId||null,like=`%${keyword}%`;
    const where=`deleted_at IS NOT NULL AND (?='' OR customer_name LIKE ? OR product_name LIKE ? OR product_code LIKE ?) AND (? IS NULL OR batch_id=?)`,params=[keyword,like,like,like,batchId,batchId];
    const rows=this.db.prepare(`SELECT d.*,b.source_name FROM delivery_items d LEFT JOIN import_batches b ON b.id=d.batch_id WHERE ${where} ORDER BY deleted_at DESC LIMIT ? OFFSET ?`).all(...params,limit,offset).map(row=>mapJson(row,{metadata_json:'metadata'}));
    const total=this.db.prepare(`SELECT COUNT(*) count FROM delivery_items WHERE ${where}`).get(...params).count;return{rows,total,limit,offset};
  }

  restoreDeliveryItems(input) {
    this.assertOpen();const ids=validateIdList(input);return this.transaction(()=>{const get=this.db.prepare('SELECT * FROM delivery_items WHERE id=? AND deleted_at IS NOT NULL'),update=this.db.prepare('UPDATE delivery_items SET deleted_at=NULL,deleted_by=NULL,updated_at=? WHERE id=? AND deleted_at IS NOT NULL'),audit=this.db.prepare(`INSERT INTO delivery_item_audit (id,delivery_item_id,action,before_json,after_json,actor,created_at) VALUES (?,?,'restore',?,?,'local-user',?)`);let affected=0;for(const id of ids){const before=get.get(id);if(!before)continue;const timestamp=now();affected+=update.run(timestamp,id).changes;const after=this.db.prepare('SELECT * FROM delivery_items WHERE id=?').get(id);audit.run(randomUUID(),id,JSON.stringify(before),JSON.stringify(after),timestamp)}return{affected}});
  }

  inspectDatabaseFile(filePath) {
    const resolved=path.resolve(filePath);if(!fs.existsSync(resolved))throw new Error('Backup file does not exist');let candidate;try{candidate=new DatabaseSync(resolved,{readOnly:true})}catch{throw new Error('Selected file is not a valid SQLite database')}
    try{const integrity=candidate.prepare('PRAGMA integrity_check').all();if(integrity.length!==1||integrity[0].integrity_check!=='ok')throw new Error('Backup database failed integrity check');const tables=new Set(candidate.prepare("SELECT name FROM sqlite_master WHERE type='table'").all().map(row=>row.name));for(const required of ['schema_migrations','import_batches','delivery_items','app_settings'])if(!tables.has(required))throw new Error(`Backup database is incompatible: missing ${required}`);const schemaVersion=candidate.prepare('SELECT COALESCE(MAX(version),0) version FROM schema_migrations').get().version;if(schemaVersion<1||schemaVersion>migrations.at(-1).version)throw new Error(`Backup schema version ${schemaVersion} is not compatible`);if(schemaVersion>=12&&!require('./delivery-memory').hasSchema(candidate, schemaVersion))throw new Error('Backup database is missing delivery information');const foreignKeys=candidate.prepare('PRAGMA foreign_key_check').all();if(foreignKeys.length)throw new Error('Backup database contains broken relationships');const templateCount=tables.has('excel_template_versions')?candidate.prepare('SELECT COUNT(*) count FROM excel_template_versions').get().count:0;return{path:resolved,integrity:'ok',schemaVersion,fileSize:fs.statSync(resolved).size,templateCount,sha256:createHash('sha256').update(fs.readFileSync(resolved)).digest('hex')};}finally{candidate.close()}
  }

  getSetting(key) {
    this.assertOpen();
    const row = this.db.prepare('SELECT key, value_json, created_at, updated_at FROM app_settings WHERE key = ?').get(key);
    return mapJson(row, { value_json: 'value' });
  }

  async exportDatabase(targetPath) {
    this.assertOpen();
    if (typeof targetPath !== 'string' || !targetPath.trim()) throw new TypeError('targetPath is required');
    const resolved = path.resolve(targetPath);
    fs.mkdirSync(path.dirname(resolved), { recursive: true });
    await backup(this.db, resolved);
    const inspection=this.inspectDatabaseFile(resolved),timestamp=now();this.db.prepare('INSERT INTO database_backups (id,file_name,file_size,sha256,schema_version,integrity_result,created_at) VALUES (?,?,?,?,?,?,?)').run(randomUUID(),path.basename(resolved),inspection.fileSize,inspection.sha256,inspection.schemaVersion,inspection.integrity,timestamp);
    return { path: resolved, ...inspection, createdAt:timestamp };
  }

  async importDatabase(sourcePath) {
    this.assertOpen();
    if (typeof sourcePath !== 'string' || !sourcePath.trim()) throw new TypeError('sourcePath is required');
    const resolved = path.resolve(sourcePath);
    if (!fs.existsSync(resolved)) throw new Error('Backup file does not exist');

    const inspection=this.inspectDatabaseFile(resolved);

    const rollbackPath = `${this.databasePath}.before-import-${Date.now()}.backup`;
    await this.exportDatabase(rollbackPath);
    this.close();
    try {
      for(const suffix of ['-wal','-shm'])try{fs.unlinkSync(`${this.databasePath}${suffix}`)}catch{}
      fs.copyFileSync(resolved, this.databasePath);
      this.open();
      const health = this.getHealth();
      if (!health.ok) throw new Error('Imported database failed integrity check');
      return { rollbackPath, health, inspection };
    } catch (error) {
      this.close();
      for(const suffix of ['-wal','-shm'])try{fs.unlinkSync(`${this.databasePath}${suffix}`)}catch{}
      fs.copyFileSync(rollbackPath, this.databasePath);
      this.open();
      throw error;
    }
  }
}

module.exports = { DatabaseService };
