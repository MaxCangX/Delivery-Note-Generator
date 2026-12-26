'use strict';

const { randomUUID, createHash } = require('node:crypto');
const { ValidationError } = require('../../shared/contracts');

function plan({ db }) {
  const items = db.prepare(`SELECT id, deleted_at, EXISTS(SELECT 1 FROM delivery_note_items WHERE item_id=d.id)
    OR EXISTS(SELECT 1 FROM labels WHERE delivery_item_id=d.id) AS keep
    FROM delivery_items d WHERE deleted_at IS NOT NULL ORDER BY id`).all();
  const templates = db.prepare(`SELECT t.id,t.name,t.kind,t.company_id,t.updated_at,t.is_active,c.name company,
    EXISTS(SELECT 1 FROM excel_template_versions v WHERE v.template_id=t.id AND (
      EXISTS(SELECT 1 FROM delivery_notes WHERE template_version_id=v.id) OR
      EXISTS(SELECT 1 FROM label_batches WHERE template_version_id=v.id))) AS keep
    FROM excel_templates t JOIN companies c ON t.company_id=c.id
    WHERE t.is_active=0 OR c.is_active=0 ORDER BY t.id`).all();
  const protectedCompanies = new Set(templates.filter(t => t.keep).map(t => t.company_id));
  const companies = db.prepare('SELECT id,name,updated_at FROM companies WHERE is_active=0 ORDER BY id').all()
    .map(c => ({ ...c, keep: protectedCompanies.has(c.id) }));
  // Partner snapshots are self-contained. Never remove a live company's recipient link.
  const linked = new Set(db.prepare('SELECT id,recipient_partner_id FROM companies WHERE recipient_partner_id IS NOT NULL')
    .all().filter(c => !companies.some(x => x.id === c.id && !x.keep)).map(c => c.recipient_partner_id));
  const partners = db.prepare('SELECT id,name,deleted_at FROM trading_partners WHERE deleted_at IS NOT NULL ORDER BY id')
    .all().map(p => ({ ...p, keep: linked.has(p.id) }));
  const memory = db.prepare(`SELECT a.id addressId,NULL handlerId,a.partner_id partnerId,p.name company,
    a.address name,a.deleted_at FROM delivery_addresses a JOIN trading_partners p ON p.id=a.partner_id
    WHERE a.deleted_at IS NOT NULL UNION ALL
    SELECT a.id,h.id,a.partner_id,p.name,a.address || ' · ' || h.name,h.deleted_at
    FROM delivery_handlers h JOIN delivery_addresses a ON a.id=h.address_id JOIN trading_partners p ON p.id=a.partner_id
    WHERE h.deleted_at IS NOT NULL ORDER BY 1,2`).all().map(row => ({ ...row, id: row.handlerId || row.addressId }));
  return { items, templates, companies, partners, memory };
}

function summarize(rows) {
  const all = Object.values(rows).flat();
  const counts = { 常用送货信息: rows.memory.length, 总表记录: rows.items.length, 公司: rows.companies.length, 往来单位: rows.partners.length,
    送货单模板: rows.templates.filter(t => t.kind === 'delivery_note').length,
    标签模板: rows.templates.filter(t => t.kind === 'label').length };
  const retained = all.filter(row => row.keep).length;
  return { total: all.length, counts, retained, removable: all.length - retained,
    fingerprint: createHash('sha256').update(JSON.stringify(rows)).digest('hex'),
    memory: rows.memory, partners: rows.partners, templates: rows.templates, companies: rows.companies };
}

function inspect(database) { return summarize(plan(database)); }

function empty(database, input) {
  const { db } = database;
  const check = summary => {
    if (!summary.removable || input?.confirmed !== true || summary.fingerprint !== input.fingerprint) {
      throw new ValidationError('回收站内容已变化或没有可清空的记录，请重新确认。', 'recycle');
    }
  };
  check(inspect(database));
  const backupPath = database.databasePath + '.before-empty-' + randomUUID() + '.sqlite';
  db.prepare('VACUUM INTO ?').run(backupPath);
  const backup = database.inspectDatabaseFile(backupPath);
  return database.transaction(() => {
    const rows = plan(database);
    const summary = summarize(rows);
    check(summary);
    const remove = (group, sql) => {
      const statements = sql.map(command => db.prepare(command));
      for (const row of group) {
        if (row.keep) continue;
        for (const statement of statements) {
          const result = statement.run(row.id);
          if (statement === statements.at(-1) && result.changes !== 1) throw new Error('清空回收站失败，已回滚。');
        }
      }
    };
    remove(rows.items, ['DELETE FROM delivery_item_audit WHERE delivery_item_id=?',
      'DELETE FROM import_source_rows WHERE delivery_item_id=?',
      'DELETE FROM delivery_items WHERE id=? AND deleted_at IS NOT NULL']);
    remove(rows.templates, [`DELETE FROM excel_templates WHERE id=? AND
      (is_active=0 OR company_id IN (SELECT id FROM companies WHERE is_active=0))`]);
    remove(rows.companies, ['DELETE FROM companies WHERE id=? AND is_active=0']);
    remove(rows.memory.filter(row => row.handlerId), ['DELETE FROM delivery_handlers WHERE id=? AND deleted_at IS NOT NULL']);
    remove(rows.memory.filter(row => !row.handlerId), ['DELETE FROM delivery_addresses WHERE id=? AND deleted_at IS NOT NULL']);
    remove(rows.partners, ['DELETE FROM partner_addresses WHERE partner_id=?', 'DELETE FROM partner_contacts WHERE partner_id=?',
      'DELETE FROM trading_partners WHERE id=? AND deleted_at IS NOT NULL']);
    db.prepare(`INSERT INTO database_backups VALUES (?,?,?,?,?,?,?)`).run(randomUUID(),
      require('node:path').basename(backupPath), backup.fileSize, backup.sha256, backup.schemaVersion, backup.integrity, new Date().toISOString());
    if (db.prepare('PRAGMA foreign_key_check').get() || db.prepare('PRAGMA integrity_check').get().integrity_check !== 'ok'
        || inspect(database).total !== summary.retained) throw new Error('清空后校验失败，已回滚。');
    return { removed: summary.removable, retained: summary.retained, backupPath };
  });
}

function restorePartner(database, id) {
  return database.transaction(() => {
    const partner = database.db.prepare('SELECT name FROM trading_partners WHERE id=? AND deleted_at IS NOT NULL').get(id);
    if (!partner) throw new ValidationError('单位已恢复或不存在。', 'id');
    if (database.db.prepare('SELECT 1 FROM trading_partners WHERE name=? AND deleted_at IS NULL').get(partner.name)) {
      throw new ValidationError('已有同名往来单位，请先修改现有单位名称。', 'name');
    }
    database.db.prepare('UPDATE trading_partners SET deleted_at=NULL,updated_at=? WHERE id=?').run(new Date().toISOString(), id);
    return true;
  });
}

module.exports = { inspect, empty, restorePartner };
