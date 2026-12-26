'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { afterEach, beforeEach, describe, test } = require('node:test');
const { DatabaseService } = require('../src/main/database/database-service');
const { DatabaseSync } = require('node:sqlite');
const migrations = require('../src/main/database/migrations');

describe('DatabaseService', () => {
  let directory;
  let database;

  beforeEach(() => {
    directory = fs.mkdtempSync(path.join(os.tmpdir(), 'delivery-note-test-'));
    database = new DatabaseService(path.join(directory, 'app.sqlite'));
    database.open();
  });

  afterEach(() => {
    database?.close();
    fs.rmSync(directory, { recursive: true, force: true });
  });

  test('initializes all migrations and remains idempotent', () => {
    assert.deepEqual(database.getHealth(), { ok: true, integrity: 'ok', schemaVersion: 13 });
    database.close();
    database.open();
    assert.equal(database.getHealth().schemaVersion, 13);
  });

  test('upgrades a version 1 database without losing existing batches', () => {
    const legacyPath = path.join(directory, 'legacy.sqlite');
    const legacy = new DatabaseSync(legacyPath);
    legacy.exec(`CREATE TABLE schema_migrations (version INTEGER PRIMARY KEY, name TEXT NOT NULL, applied_at TEXT NOT NULL) STRICT;`);
    legacy.exec(migrations[0].sql);
    legacy.prepare('INSERT INTO schema_migrations VALUES (?, ?, ?)').run(1, migrations[0].name, new Date().toISOString());
    legacy.prepare(`INSERT INTO import_batches
      (id, source_name, status, total_rows, valid_rows, invalid_rows, metadata_json, created_at, updated_at)
      VALUES ('legacy-batch', 'legacy.xlsx', 'imported', 1, 1, 0, '{}', '2026-01-01', '2026-01-01')`).run();
    legacy.close();

    const upgraded = new DatabaseService(legacyPath);
    upgraded.open();
    assert.equal(upgraded.getHealth().schemaVersion, 13);
    assert.equal(upgraded.getImportBatch('legacy-batch').source_name, 'legacy.xlsx');
    assert.equal(upgraded.db.prepare("SELECT COUNT(*) count FROM sqlite_master WHERE type='table' AND name='import_source_rows'").get().count, 1);
    upgraded.close();
  });

  test('creates, reads, lists, updates, and deletes business records', () => {
    const batch = database.createImportBatch({ sourceName: 'orders.xlsx', totalRows: 1, metadata: { sheet: 'Orders' } });
    assert.equal(batch.source_name, 'orders.xlsx');
    assert.deepEqual(batch.metadata, { sheet: 'Orders' });

    const item = database.createDeliveryItem({
      batchId: batch.id,
      rowNumber: 1,
      customerName: 'Example Customer',
      productName: 'Part A',
      quantity: 2,
      unit: 'pcs'
    });
    assert.equal(database.listDeliveryItems({ limit: 10 }).rows.length, 1);

    const updated = database.updateDeliveryItem(item.id, { quantity: 4, metadata: { checked: true } });
    assert.equal(updated.quantity, 4);
    assert.deepEqual(updated.metadata, { checked: true });
    assert.equal(database.deleteDeliveryItem(item.id), true);
    assert.ok(database.getDeliveryItem(item.id).deleted_at);
    assert.equal(database.deleteImportBatch(batch.id), true);
  });

  test('enforces referential and unique integrity', () => {
    assert.throws(() => database.createDeliveryItem({
      batchId: 'missing-batch', customerName: 'Customer', productName: 'Part', quantity: 1, unit: 'pcs'
    }), /FOREIGN KEY constraint failed/);

    database.createImportBatch({ id: 'batch-one', sourceName: 'one.xlsx' });
    database.createDeliveryItem({
      id: 'item-one', batchId: 'batch-one', rowNumber: 1, customerName: 'Customer',
      productName: 'Part', quantity: 1, unit: 'pcs'
    });
    assert.throws(() => database.createDeliveryItem({
      id: 'item-two', batchId: 'batch-one', rowNumber: 1, customerName: 'Customer',
      productName: 'Other', quantity: 1, unit: 'pcs'
    }), /UNIQUE constraint failed/);
  });

  test('rolls back failed transactions', () => {
    assert.throws(() => database.transaction((service) => {
      service.createImportBatch({ id: 'rollback-batch', sourceName: 'rollback.xlsx' });
      throw new Error('stop');
    }), /stop/);
    assert.equal(database.getImportBatch('rollback-batch'), null);
  });

  test('validates input before writing', () => {
    assert.throws(() => database.createImportBatch({ sourceName: '' }), { code: 'VALIDATION_ERROR' });
    assert.throws(() => database.createDeliveryItem({
      customerName: 'Customer', productName: 'Part', quantity: -1, unit: 'pcs'
    }), { code: 'VALIDATION_ERROR', field: 'quantity' });
    assert.throws(() => database.listDeliveryItems({ limit: 1000 }), { code: 'VALIDATION_ERROR' });
  });

  test('stores templates, delivery notes, and settings', () => {
    const template = database.saveCompanyTemplate({ name: 'Default', companyName: 'Example Ltd', isDefault: true });
    assert.equal(template.is_default, 1);
    const note = database.createDeliveryNote({
      templateId: template.id,
      noteNumber: 'DN-0001',
      customerName: 'Example Customer',
      deliveryDate: '2026-11-17'
    });
    assert.equal(note.note_number, 'DN-0001');
    assert.deepEqual(database.setSetting({ key: 'locale', value: { language: 'zh-CN' } }).value, { language: 'zh-CN' });
  });

  test('exports and imports a validated backup with a rollback copy', async () => {
    database.createImportBatch({ id: 'original', sourceName: 'original.xlsx' });
    const backupPath = path.join(directory, 'backup.sqlite');
    await database.exportDatabase(backupPath);
    database.createImportBatch({ id: 'later', sourceName: 'later.xlsx' });

    const result = await database.importDatabase(backupPath);
    assert.equal(database.getImportBatch('original').source_name, 'original.xlsx');
    assert.equal(database.getImportBatch('later'), null);
    assert.equal(fs.existsSync(result.rollbackPath), true);
    assert.equal(result.health.ok, true);
  });

  test('rejects incompatible backup files without replacing active data', async () => {
    database.createImportBatch({ id: 'safe', sourceName: 'safe.xlsx' });
    const invalidPath = path.join(directory, 'invalid.sqlite');
    fs.writeFileSync(invalidPath, 'not a database');
    await assert.rejects(database.importDatabase(invalidPath));
    assert.equal(database.getImportBatch('safe').source_name, 'safe.xlsx');
  });
});
