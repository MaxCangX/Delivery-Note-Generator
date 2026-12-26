'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const { DatabaseService } = require('../src/main/database/database-service');
const migrations = require('../src/main/database/migrations');

function isolated(t) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'delivery-lifecycle-'));
  const db = new DatabaseService(path.join(root, 'data.sqlite'));
  t.after(() => {
    db.close();
    fs.rmSync(root, { recursive: true, force: true });
  });
  return db;
}

test('v8 upgrade rolls back on failure and preserves historical template and workbook bytes', t => {
  const db = isolated(t);
  const filename = db.databasePath;
  const legacy = new DatabaseSync(filename);
  legacy.exec('CREATE TABLE schema_migrations(version INTEGER PRIMARY KEY,name TEXT,applied_at TEXT)');
  for (const migration of migrations.filter(({ version }) => version <= 8)) {
    legacy.exec(migration.sql);
    legacy.prepare("INSERT INTO schema_migrations VALUES (?,?,'legacy')").run(migration.version, migration.name);
  }
  legacy.exec(`
    INSERT INTO companies VALUES ('old','AAA',NULL,NULL,0,NULL,NULL,'old','old');
    INSERT INTO excel_templates VALUES ('template','old','label','Same',0,'v1','old','old');
    INSERT INTO excel_template_versions VALUES ('v1','template',1,'label.xlsx',X'010203','hash','{}','{}',1,'old');
    INSERT INTO label_batches (id,template_id,label_width,label_height,qr_size,item_count,created_at,generated_at,template_version_id)
      VALUES ('history','template',100,50,180,1,'old','old','v1');
    INSERT INTO generated_workbooks VALUES ('label','history',X'040506');
  `);
  legacy.close();
  const migration = migrations.find(({ version }) => version === 9);
  const original = migration.sql;
  migration.sql += '\nCREATE TABLE companies (duplicate TEXT);';
  try { assert.throws(() => db.open(), /already exists/); }
  finally { migration.sql = original; }
  const rollback = new DatabaseSync(filename, { readOnly: true });
  try {
    assert.equal(rollback.prepare('SELECT MAX(version) AS version FROM schema_migrations').get().version, 8);
    assert.equal(rollback.prepare('SELECT is_active FROM companies WHERE id=?').get('old').is_active, 0);
  } finally { rollback.close(); }
  db.open();
  assert.equal(db.getHealth().schemaVersion, 13);
  assert.ok(fs.readdirSync(path.dirname(filename)).some(name => name.includes('.before-v9-')));
  const replacement = db.saveCompany({ name: 'AAA' });
  assert.notEqual(replacement.id, 'old');
  assert.deepEqual(db.listTemplates(replacement.id), []);
  assert.throws(() => db.setCompanyDeleted('old', false), /已有同名的有效公司/);
  assert.equal(db.db.prepare('SELECT template_version_id FROM label_batches WHERE id=?').get('history').template_version_id, 'v1');
  assert.deepEqual(db.getTemplateVersion('v1').workbook_blob, Buffer.from([1, 2, 3]));
  assert.deepEqual(Buffer.from(db.db.prepare('SELECT workbook FROM generated_workbooks WHERE history_id=?').get('history').workbook), Buffer.from([4, 5, 6]));
  assert.deepEqual(db.db.prepare('PRAGMA foreign_key_check').all(), []);
});

test('100 seeded database lifecycle sequences preserve uniqueness, defaults and versions', t => {
  const db = isolated(t);
  db.open();
  for (let seed = 1; seed <= 100; seed++) {
    let state = seed;
    const random = limit => {
      state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
      return (state >>> 16) % limit;
    };
    const companies = Array.from({ length: 3 }, (_, index) => db.saveCompany({ name: seed + '-' + index }));
    const versions = [];
    const actions = [];
    try {
      for (let step = 0; step < 20; step++) {
        const index = random(companies.length), action = random(5);
        let company = companies[index];
        const kind = random(2) ? 'label' : 'delivery_note';
        actions.push({ action, index, kind });
        const template = db.listTemplates(company.id, kind).find(row => row.is_active);
        if (action === 0) {
          db.setCompanyDeleted(company.id, true);
          company = companies[index] = db.saveCompany({ name: company.name });
          assert.deepEqual(db.listTemplates(company.id), []);
        } else if (action === 1) {
          const other = companies[(index + 1) % companies.length];
          assert.throws(() => db.saveCompany({ id: company.id, name: other.name }), /同名/);
        } else if (action === 2 && template) {
          db.setTemplateActive(template.id, false);
          assert.notEqual(db.getCompany(company.id)[kind === 'label' ? 'default_label_template_id' : 'default_delivery_template_id'], template.id);
        } else if (action === 3 && template) {
          db.setDefaultTemplate(company.id, kind, template.id);
        } else if (action === 4) {
          db.close();
          db.open();
        } else {
          const next = db.createTemplateVersion({ companyId: company.id, kind, name: '同名模板',
            templateId: template?.id, mapping: {}, analysis: {}, sourceName: 'test.xlsx', workbook: Buffer.from([seed]) });
          versions.push(next.current_version_id);
        }
      }
      assert.ok(db.getHealth().ok);
      assert.deepEqual(db.db.prepare('PRAGMA foreign_key_check').all(), []);
      const active = db.listCompanies();
      assert.equal(active.length, new Set(active.map(row => row.name)).size);
      assert.equal(db.db.prepare(`SELECT COUNT(*) AS count FROM
        (SELECT company_id,kind,name FROM excel_templates WHERE is_active=1 GROUP BY company_id,kind,name HAVING COUNT(*)>1)`).get().count, 0);
      for (const id of versions) assert.deepEqual(db.getTemplateVersion(id).workbook_blob, Buffer.from([seed]));
    } catch (error) {
      throw new Error(`seed=${seed}, actions=${JSON.stringify(actions)}`, { cause: error });
    }
  }
});
