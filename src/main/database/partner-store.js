'use strict';

const { randomUUID } = require('node:crypto');
const { ValidationError } = require('../../shared/contracts');

function string(value, limit = 1000) {
  if (value == null) return '';
  if (typeof value !== 'string' || value.length > limit) {
    throw new ValidationError('单位资料的文字格式或长度无效。', 'partner');
  }
  return value.trim();
}

function entries(value) {
  if (!Array.isArray(value) || value.length > 100 || value.filter(entry => entry?.isDefault === true).length > 1) {
    throw new ValidationError('地址或联系人列表无效，每类只能设置一个默认项。', 'partner');
  }
  return value;
}

function list(database, { role, keyword } = {}) {
  const { db } = database;
  const search = string(keyword);
  return db.prepare(`SELECT *, EXISTS(SELECT 1 FROM companies c WHERE c.recipient_partner_id=trading_partners.id
      AND c.is_active=1) AS linked_active FROM trading_partners WHERE deleted_at IS NULL
    AND (?<>'sender' OR is_sender=1) AND (?<>'recipient' OR is_recipient=1)
    AND (instr(name,?)>0 OR instr(short_name,?)>0 OR ?='')
    ORDER BY is_default_sender DESC,name`).all(role || '', role || '', search, search, search)
    .map(row => ({
      ...row,
      contacts: db.prepare('SELECT * FROM partner_contacts WHERE partner_id=? ORDER BY rowid').all(row.id),
      addresses: db.prepare('SELECT * FROM partner_addresses WHERE partner_id=? ORDER BY rowid').all(row.id)
    }));
}

function snapshot(database, id, role, addressId, contactId) {
  if (!id) return undefined;
  const { db } = database;
  const partner = db.prepare('SELECT * FROM trading_partners WHERE id=? AND deleted_at IS NULL').get(string(id, 100));
  if (!partner?.[role === 'sender' ? 'is_sender' : 'is_recipient']) {
    throw new ValidationError('所选单位已变更，请重新选择。', role);
  }
  const address = addressId ? db.prepare('SELECT * FROM partner_addresses WHERE partner_id=? AND id=?')
    .get(id, string(addressId, 100)) : null;
  const contact = contactId ? db.prepare('SELECT * FROM partner_contacts WHERE partner_id=? AND id=?')
    .get(id, string(contactId, 100)) : null;
  if (addressId && !address || contactId && !contact) {
    throw new ValidationError('所选单位地址或联系人已更新，请重新选择。', role);
  }
  return { id, name: partner.name, address: address?.address ?? '', contact: contact?.name ?? '', phone: contact?.phone ?? '' };
}

function save(database, input) {
  const { db } = database;
  const id = input.id ? string(input.id, 100) : randomUUID();
  const name = string(input.name, 255);
  const sender = input.sender === true;
  const recipient = input.recipient === true;
  if (!name || (!sender && !recipient)) throw new ValidationError('请填写单位全称并选择至少一种角色。', 'partner');
  const contacts = entries(input.contacts).map(entry => ({
    id: randomUUID(), name: string(entry?.name, 255), phone: string(entry?.phone, 100),
    isDefault: entry?.isDefault === true
  }));
  const addresses = entries(input.addresses).map(entry => {
    const contact = entry?.contactIndex == null ? null : contacts[entry.contactIndex];
    if (entry?.contactIndex != null && (!Number.isInteger(entry.contactIndex) || !contact)) {
      throw new ValidationError('请为地址选择有效联系人。', 'partner');
    }
    return { address: string(entry?.address), contactId: contact?.id || null, isDefault: entry?.isDefault === true };
  });
  if (addresses.some(entry => !entry.address) || contacts.some(entry => !entry.name && !entry.phone)) {
    throw new ValidationError('请填写地址或联系人资料，或移除空白行。', 'partner');
  }
  const timestamp = new Date().toISOString();
  const defaultSender = sender && input.defaultSender === true;
  return database.transaction(() => {
    if (input.id && !db.prepare('SELECT 1 FROM trading_partners WHERE id=? AND deleted_at IS NULL').get(id)) {
      throw new ValidationError('单位已删除或不存在。', 'partner');
    }
    if (db.prepare('SELECT name FROM trading_partners WHERE id=?').get(id)?.name !== name &&
        db.prepare('SELECT 1 FROM trading_partners WHERE name=? AND deleted_at IS NULL AND id<>?').get(name, id)) {
      throw new ValidationError('已有同名单位，请在现有单位上维护角色。', 'partner');
    }
    if (defaultSender) db.prepare('UPDATE trading_partners SET is_default_sender=0,updated_at=? WHERE is_default_sender=1 AND id<>?').run(timestamp, id);
    db.prepare(`INSERT INTO trading_partners (id,name,short_name,notes,is_sender,is_recipient,is_default_sender,created_at,updated_at,deleted_at) VALUES (?,?,?,?,?,?,?,?,?,NULL)
      ON CONFLICT(id) DO UPDATE SET name=excluded.name,short_name=excluded.short_name,notes=excluded.notes,
      is_sender=excluded.is_sender,is_recipient=excluded.is_recipient,is_default_sender=excluded.is_default_sender,
      updated_at=excluded.updated_at`).run(id, name, string(input.shortName, 255), string(input.notes),
        Number(sender), Number(recipient), Number(defaultSender), timestamp, timestamp);
    db.prepare('DELETE FROM partner_addresses WHERE partner_id=?').run(id);
    db.prepare('DELETE FROM partner_contacts WHERE partner_id=?').run(id);
    const insertContact = db.prepare('INSERT INTO partner_contacts VALUES (?,?,?,?,?)');
    for (const entry of contacts) insertContact.run(entry.id, id, entry.name, entry.phone, Number(entry.isDefault));
    const insertAddress = db.prepare('INSERT INTO partner_addresses VALUES (?,?,?,?,?)');
    for (const entry of addresses) insertAddress.run(randomUUID(), id, entry.address, entry.contactId, Number(entry.isDefault));
    return { id };
  });
}

function remove(database, id) {
  const timestamp = new Date().toISOString();
  return database.db.prepare(`UPDATE trading_partners SET deleted_at=?,updated_at=?,is_default_sender=0
    WHERE id=? AND deleted_at IS NULL`).run(timestamp, timestamp, id);
}

module.exports = { list, save, remove, snapshot };
