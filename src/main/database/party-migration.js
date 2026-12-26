'use strict';

module.exports = {
  version: 10,
  name: 'trading_partners',
  backup: true,
  sql: `
    CREATE TABLE trading_partners (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL CHECK (length(trim(name)) > 0),
      short_name TEXT NOT NULL DEFAULT '',
      notes TEXT NOT NULL DEFAULT '',
      is_sender INTEGER NOT NULL CHECK (is_sender IN (0,1)),
      is_recipient INTEGER NOT NULL CHECK (is_recipient IN (0,1)),
      is_default_sender INTEGER NOT NULL DEFAULT 0 CHECK (is_default_sender IN (0,1)),
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      deleted_at TEXT,
      CHECK (is_sender OR is_recipient),
      CHECK (NOT is_default_sender OR is_sender)
    ) STRICT;
    CREATE UNIQUE INDEX active_partner_name ON trading_partners(name) WHERE deleted_at IS NULL;
    CREATE UNIQUE INDEX default_sender ON trading_partners(is_default_sender)
      WHERE is_default_sender = 1 AND deleted_at IS NULL;
    CREATE TABLE partner_contacts (
      id TEXT PRIMARY KEY,
      partner_id TEXT NOT NULL REFERENCES trading_partners(id),
      name TEXT NOT NULL,
      phone TEXT NOT NULL,
      is_default INTEGER NOT NULL CHECK (is_default IN (0,1)),
      UNIQUE(partner_id,id)
    ) STRICT;
    CREATE TABLE partner_addresses (
      id TEXT PRIMARY KEY,
      partner_id TEXT NOT NULL REFERENCES trading_partners(id),
      address TEXT NOT NULL,
      contact_id TEXT,
      is_default INTEGER NOT NULL CHECK (is_default IN (0,1)),
      FOREIGN KEY(partner_id,contact_id) REFERENCES partner_contacts(partner_id,id)
    ) STRICT;
    CREATE UNIQUE INDEX default_partner_contact ON partner_contacts(partner_id) WHERE is_default = 1;
    CREATE UNIQUE INDEX default_partner_address ON partner_addresses(partner_id) WHERE is_default = 1;
    CREATE INDEX partner_addresses_owner ON partner_addresses(partner_id);
    ALTER TABLE companies ADD COLUMN recipient_partner_id TEXT REFERENCES trading_partners(id);
    CREATE INDEX companies_recipient_partner ON companies(recipient_partner_id);

    CREATE TEMP TABLE partner_seeds(name TEXT, sender INTEGER, recipient INTEGER, address TEXT, contact TEXT);
    INSERT INTO partner_seeds SELECT trim(name),kind='sender',kind='recipient',address,contact FROM delivery_parties;
    INSERT INTO partner_seeds SELECT trim(name),0,1,address,contact FROM companies WHERE is_active=1;
    INSERT INTO partner_seeds
      SELECT trim(json_extract(value_json,'$.senderName')),1,0,NULL,json_extract(value_json,'$.senderContact')
      FROM app_settings WHERE key='deliveryNoteDefaults' AND json_type(value_json,'$.senderName')='text';
    INSERT INTO trading_partners(id,name,is_sender,is_recipient,created_at,updated_at)
      SELECT lower(hex(randomblob(16))),name,max(sender),max(recipient),datetime('now'),datetime('now')
      FROM partner_seeds WHERE name<>'' GROUP BY name;
    INSERT INTO partner_contacts
      SELECT lower(hex(randomblob(16))),p.id,trim(s.contact),'',0 FROM partner_seeds s
      JOIN trading_partners p ON p.name=s.name WHERE trim(s.contact)<>'' GROUP BY p.id,trim(s.contact);
    INSERT INTO partner_addresses
      SELECT lower(hex(randomblob(16))),p.id,trim(s.address),NULL,0 FROM partner_seeds s
      JOIN trading_partners p ON p.name=s.name WHERE trim(s.address)<>'' GROUP BY p.id,trim(s.address);
    UPDATE partner_contacts SET is_default=1 WHERE partner_id IN
      (SELECT partner_id FROM partner_contacts GROUP BY partner_id HAVING count(*)=1);
    UPDATE partner_addresses SET is_default=1 WHERE partner_id IN
      (SELECT partner_id FROM partner_addresses GROUP BY partner_id HAVING count(*)=1);
    UPDATE trading_partners SET is_default_sender=1 WHERE is_sender=1 AND name=coalesce(
      (SELECT nullif(trim(json_extract(value_json,'$.senderName')),'') FROM app_settings WHERE key='deliveryNoteDefaults'),
      (SELECT min(name) FROM trading_partners WHERE is_sender=1 HAVING count(*)=1));
    UPDATE companies SET recipient_partner_id=(SELECT id FROM trading_partners WHERE name=trim(companies.name))
      WHERE is_active=1;
    DROP TABLE partner_seeds;
  `
};
