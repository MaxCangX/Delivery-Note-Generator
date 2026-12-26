'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const { test } = require('node:test');
const { DatabaseService } = require('../src/main/database/database-service');
const migrations = require('../src/main/database/migrations');
const partners = require('../src/main/database/partner-store');

test('v10 migrates known parties with an intact v9 backup and retains deleted names', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'phase12-partners-'));
  const file = path.join(dir, 'test.sqlite');
  const service = new DatabaseService(file);
  try {
    const old = new DatabaseSync(file);
    try {
      old.exec('CREATE TABLE schema_migrations (version INTEGER PRIMARY KEY, name TEXT, applied_at TEXT)');
      for (const migration of migrations.filter(item => item.version < 10)) {
        old.exec(migration.sql);
        old.prepare('INSERT INTO schema_migrations VALUES (?,?,?)').run(migration.version, migration.name, '2026-01-01');
      }
      old.exec(`INSERT INTO companies(id,name,address,contact,created_at,updated_at) VALUES ('company','测试单位','旧地址','旧联系人','2026-01-01','2026-01-01');
        INSERT INTO delivery_parties VALUES ('sender','sender','测试单位','旧联系人','旧地址','2026-01-01','2026-01-01')`);
    } finally { old.close(); }
    service.open();
    const before = fs.readdirSync(dir).find(name => name.includes('.before-v10-'));
    const original = new DatabaseSync(path.join(dir, before), { readOnly: true });
    try {
      assert.equal(original.prepare('SELECT max(version) version FROM schema_migrations').get().version, 9);
      assert.equal(original.prepare('SELECT name FROM companies').get().name, '测试单位');
    } finally { original.close(); }

    const migrated = partners.list(service, { keyword: '测试单位' })[0];
    assert.equal(service.getCompany('company').recipient_partner_id, migrated.id);
    assert.deepEqual([migrated.is_sender, migrated.is_recipient], [1, 1]);
    assert.equal(migrated.addresses[0].address, '旧地址');
    assert.equal(migrated.contacts[0].name, '旧联系人');
    const data = {
      name: migrated.name, sender: true, recipient: true, defaultSender: true,
      contacts: [
        { name: '测试一', phone: '+86-021-0001 转02' },
        { name: '测试二', phone: '001000', isDefault: true }
      ],
      addresses: [{ address: '测试地址一' }, { address: '测试地址二', contactIndex: 1, isDefault: true }]
    };
    partners.save(service, { id: migrated.id, ...data });
    service.close();
    service.open();
    const persisted = partners.list(service, { role: 'sender', keyword: '测试单位' })[0];
    assert.equal(persisted.is_default_sender, 1);
    assert.equal(persisted.contacts[0].phone, '+86-021-0001 转02');
    assert.equal(persisted.contacts[1].phone, '001000');
    assert.equal(persisted.addresses[1].contact_id, persisted.contacts[1].id);
    partners.remove(service, migrated.id);
    const replacement = partners.save(service, data);
    assert.notEqual(replacement.id, migrated.id);
    assert.equal(service.getCompany('company').recipient_partner_id, migrated.id);
    assert.equal(service.getHealth().ok, true);
    const target = path.join(dir, 'backup.sqlite');
    await service.exportDatabase(target);
    partners.remove(service, replacement.id);
    await service.importDatabase(target);
    assert.equal(partners.list(service, { keyword: '测试单位' })[0].id, replacement.id);
  } finally {
    service.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
