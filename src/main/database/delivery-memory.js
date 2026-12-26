'use strict';

const { randomUUID } = require('node:crypto');
const { ValidationError } = require('../../shared/contracts');

const migration = {
  version: 12, name: 'recipient_delivery_memory', backup: true,
  sql: `
    -- An inactive or purged template company must not lend its recipient to a namesake.
    ALTER TABLE trading_partners ADD COLUMN origin_company_id TEXT;
    UPDATE trading_partners SET origin_company_id=(SELECT id FROM companies
      WHERE recipient_partner_id=trading_partners.id ORDER BY is_active DESC,created_at LIMIT 1);
    DROP INDEX active_partner_name;
    CREATE UNIQUE INDEX active_partner_name ON trading_partners(name,coalesce(origin_company_id,'')) WHERE deleted_at IS NULL;
    CREATE TABLE delivery_addresses (
      id TEXT PRIMARY KEY, partner_id TEXT NOT NULL REFERENCES trading_partners(id) ON DELETE CASCADE,
      address TEXT NOT NULL CHECK(length(trim(address)) BETWEEN 1 AND 1000),
      created_at TEXT NOT NULL, last_used TEXT, uses INTEGER NOT NULL DEFAULT 0 CHECK(uses>=0), deleted_at TEXT
    ) STRICT;
    CREATE UNIQUE INDEX live_delivery_address ON delivery_addresses(partner_id,address) WHERE deleted_at IS NULL;
    CREATE INDEX recent_addresses ON delivery_addresses(partner_id,last_used DESC) WHERE deleted_at IS NULL;
    CREATE TABLE delivery_handlers (
      id TEXT PRIMARY KEY, address_id TEXT NOT NULL REFERENCES delivery_addresses(id) ON DELETE CASCADE,
      name TEXT NOT NULL CHECK(length(trim(name)) BETWEEN 1 AND 100),
      created_at TEXT NOT NULL, last_used TEXT, uses INTEGER NOT NULL DEFAULT 0 CHECK(uses>=0), deleted_at TEXT
    ) STRICT;
    CREATE UNIQUE INDEX live_delivery_handler ON delivery_handlers(address_id,name) WHERE deleted_at IS NULL;
    CREATE INDEX recent_handlers ON delivery_handlers(address_id,last_used DESC) WHERE deleted_at IS NULL;
  `
};

const defaultsMigration = {
  version: 13, name: 'recipient_delivery_defaults', backup: true,
  sql: `
    ALTER TABLE delivery_addresses ADD COLUMN is_default INTEGER NOT NULL DEFAULT 0 CHECK(is_default IN (0,1));
    ALTER TABLE delivery_handlers ADD COLUMN is_default INTEGER NOT NULL DEFAULT 0 CHECK(is_default IN (0,1));
    CREATE UNIQUE INDEX default_delivery_address ON delivery_addresses(partner_id) WHERE is_default=1 AND deleted_at IS NULL;
    CREATE UNIQUE INDEX default_delivery_handler ON delivery_handlers(address_id) WHERE is_default=1 AND deleted_at IS NULL;
  `,
  after({ db }) {
    // Never replay v12 exports: an absent value may have been renamed or permanently purged.
    const cutoff = db.prepare('SELECT applied_at FROM schema_migrations WHERE version=12').get().applied_at;
    const history = db.prepare(`SELECT p.id,n.customer_address,n.recipient_contact,n.generated_at
      FROM delivery_notes n JOIN trading_partners p ON p.id=json_extract(
        CASE WHEN json_valid(n.info_json) THEN n.info_json END,'$.partners.recipient.id')
      WHERE n.status='finalized' AND n.generated_at IS NOT NULL AND p.is_recipient=1
      ORDER BY n.generated_at,n.rowid`);
    const recorded = new Set();
    for (const row of history.iterate()) {
      if (row.generated_at < cutoff || !row.customer_address?.trim()) continue;
      const address = row.customer_address.trim();
      recorded.add(JSON.stringify([row.id, address]));
      recorded.add(JSON.stringify([row.id, address, row.recipient_contact?.trim()]));
    }
    const find = db.prepare(`SELECT id,deleted_at FROM delivery_addresses WHERE partner_id=? AND address=?
      ORDER BY deleted_at IS NULL DESC LIMIT 1`);
    const insert = db.prepare('INSERT INTO delivery_addresses(id,partner_id,address,created_at) VALUES(?,?,?,?)');
    const timestamp = new Date().toISOString();
    function ensure(id, text) {
      const address = text?.trim();
      if (!address || address.length > 1000) return;
      const row = find.get(id, address);
      if (row) return row.deleted_at ? null : row.id;
      if (recorded.has(JSON.stringify([id, address]))) return;
      const key = randomUUID();
      insert.run(key, id, address, timestamp);
      return key;
    }
    const preferred = db.prepare('UPDATE delivery_addresses SET is_default=1 WHERE id=?');
    for (const row of db.prepare(`SELECT a.* FROM partner_addresses a JOIN trading_partners p
      ON p.id=a.partner_id WHERE p.is_recipient=1`).all()) {
      const id = ensure(row.partner_id, row.address);
      if (id && row.is_default) preferred.run(id);
    }
    for (const row of db.prepare('SELECT address,recipient_partner_id FROM companies WHERE recipient_partner_id IS NOT NULL').all())
      ensure(row.recipient_partner_id, row.address);

    const used = db.prepare('UPDATE delivery_addresses SET uses=uses+1,last_used=? WHERE id=? AND created_at=?');
    const person = db.prepare(`INSERT INTO delivery_handlers(id,address_id,name,created_at,last_used,uses)
      SELECT ?,?,?,?,?,1 WHERE NOT EXISTS(SELECT 1 FROM delivery_handlers WHERE address_id=? AND name=? AND deleted_at IS NOT NULL)
      ON CONFLICT(address_id,name) WHERE deleted_at IS NULL DO UPDATE SET
      uses=uses+1,last_used=excluded.last_used WHERE delivery_handlers.created_at=excluded.created_at`);
    for (const row of history.iterate()) {
      if (row.generated_at >= cutoff) continue;
      const id = ensure(row.id, row.customer_address);
      if (!id) continue;
      used.run(row.generated_at, id, timestamp);
      const name = row.recipient_contact?.trim();
      if (recorded.has(JSON.stringify([row.id, row.customer_address.trim(), name]))) continue;
      if (name && name.length <= 100) person.run(randomUUID(), id, name, timestamp, row.generated_at, id, name);
    }
  }
};

function hasSchema(db, version) {
  if (version >= 13 && (!['delivery_addresses','delivery_handlers'].every(table =>
    db.prepare('PRAGMA table_info('+table+')').all().some(c => c.name === 'is_default')) ||
    db.prepare("SELECT count(*) n FROM sqlite_master WHERE type='index' AND name IN ('default_delivery_address','default_delivery_handler')").get().n !== 2)) return false;
  const names = db.prepare(`SELECT name FROM sqlite_master WHERE
    (type='table' AND name IN ('delivery_addresses','delivery_handlers')) OR
    (type='index' AND name IN ('live_delivery_address','live_delivery_handler'))`).all();
  return names.length === 4 && db.prepare('PRAGMA table_info(trading_partners)').all()
    .some(column => column.name === 'origin_company_id');
}

function check(value, max) {
  if (typeof value !== 'string' || !value.trim() || value.trim().length > max)
    throw new ValidationError('请检查送货信息。', 'partner');
  return value.trim();
}

function recipient(db, id) {
  if (!db.prepare('SELECT 1 FROM trading_partners WHERE id=? AND is_recipient=1 AND deleted_at IS NULL').get(id))
    throw new ValidationError('收货单位不可用，请先恢复单位或检查角色。', 'partner');
}

function remember(database, data, time) {
  const id = data.partnerSnapshots?.recipient?.id;
  const address = data.deliveryAddress.trim();
  if (!id || !address) return;
  const { db } = database;
  recipient(db, id);
  if (database.getCompany(data.companyId)?.recipient_partner_id !== id)
    throw new ValidationError('收货单位已改变，请重新预览。', 'recipient');
  const row = db.prepare(`INSERT INTO delivery_addresses(id,partner_id,address,created_at,last_used,uses,deleted_at) VALUES(?,?,?,?,?,1,NULL)
    ON CONFLICT(partner_id,address) WHERE deleted_at IS NULL DO UPDATE SET
    uses=uses+1,last_used=excluded.last_used RETURNING id`).get(randomUUID(), id, address, time, time);
  const name = data.recipientContact.trim();
  if (name) db.prepare(`INSERT INTO delivery_handlers(id,address_id,name,created_at,last_used,uses,deleted_at) VALUES(?,?,?,?,?,1,NULL)
    ON CONFLICT(address_id,name) WHERE deleted_at IS NULL DO UPDATE SET
    uses=uses+1,last_used=excluded.last_used`).run(randomUUID(), row.id, name, time, time);
}

function list({ db }, partnerId) {
  recipient(db, partnerId);
  const rows = db.prepare(`SELECT a.*, h.is_default preferred,h.id hid,h.name,h.last_used used,h.uses count
    FROM delivery_addresses a LEFT JOIN delivery_handlers h ON h.address_id=a.id AND h.deleted_at IS NULL
    WHERE a.partner_id=? AND a.deleted_at IS NULL
    ORDER BY a.is_default DESC,a.last_used DESC,a.rowid DESC,h.is_default DESC,h.last_used DESC,h.rowid DESC`).all(partnerId);
  const result = [];
  for (const { preferred, hid, name, used, count, ...address } of rows) {
    if (result.at(-1)?.id !== address.id) result.push({ ...address, handlers: [] });
    if (hid) result.at(-1).handlers.push({ id: hid, is_default: preferred, name, last_used: used, uses: count });
  }
  return result;
}

function change(database, { action, partnerId, addressId, handlerId, address, name }) {
  const { db } = database;
  const time = new Date().toISOString();
  return database.transaction(() => {
    recipient(db, partnerId);
    const invalid = () => { throw new ValidationError('送货信息已变化，请刷新后重试。', 'partner'); };
    const restore = action === 'restore';
    if (action === 'add') {
      addressId = randomUUID();
      db.prepare('INSERT INTO delivery_addresses(id,partner_id,address,created_at) VALUES(?,?,?,?)')
        .run(addressId, partnerId, check(address, 1000), time);
      if (!name?.trim()) return addressId;
      action = 'addHandler';
    }
    const owner = db.prepare('SELECT deleted_at FROM delivery_addresses WHERE id=? AND partner_id=?').get(addressId, partnerId);
    if (!owner || Boolean(owner.deleted_at) !== (restore && !handlerId)) invalid();
    if (action === 'addHandler') {
      db.prepare('INSERT INTO delivery_handlers(id,address_id,name,created_at) VALUES(?,?,?,?)')
        .run(randomUUID(), addressId, check(name, 100), time);
    } else if (action === 'edit') {
      if (address !== undefined)
        db.prepare('UPDATE delivery_addresses SET address=? WHERE id=?').run(check(address, 1000), addressId);
      if (handlerId && !db.prepare('UPDATE delivery_handlers SET name=? WHERE id=? AND address_id=? AND deleted_at IS NULL')
        .run(check(name, 100), handlerId, addressId).changes) invalid();
    } else if (action === 'setDefault' || action === 'clearDefault') {
      const table = handlerId ? 'delivery_handlers' : 'delivery_addresses';
      const ownerKey = handlerId ? 'address_id' : 'partner_id';
      const parent = handlerId ? addressId : partnerId;
      if (action === 'setDefault')
        db.prepare('UPDATE '+table+' SET is_default=0 WHERE '+ownerKey+'=? AND is_default=1').run(parent);
      if (!db.prepare('UPDATE '+table+' SET is_default=? WHERE '+ownerKey+'=? AND id=? AND deleted_at IS NULL')
        .run(Number(action === 'setDefault'), parent, handlerId || addressId).changes) invalid();
    } else if (restore || action === 'delete') {
      const stamp = restore ? null : time;
      if (handlerId) {
        if (!db.prepare(`UPDATE delivery_handlers SET deleted_at=? WHERE id=? AND address_id=?
          AND deleted_at IS ${restore ? 'NOT' : ''} NULL`).run(stamp, handlerId, addressId).changes) invalid();
      } else db.prepare('UPDATE delivery_addresses SET deleted_at=? WHERE id=?').run(stamp, addressId);
    } else invalid();
    return addressId;
  });
}

module.exports = { migration, defaultsMigration, remember, list, change, hasSchema };
