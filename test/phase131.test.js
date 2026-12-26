'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { DatabaseSync } = require('node:sqlite');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { DatabaseService } = require('../src/main/database/database-service');
const memory = require('../src/main/database/delivery-memory');
const recycle = require('../src/main/database/recycle-bin');
const migrations = require('../src/main/database/migrations');

function isolated(t) {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'memory-'));
  const service = new DatabaseService(path.join(folder, 'qa.sqlite'));
  t.after(() => { service.close(); fs.rmSync(folder, { recursive: true, force: true }); });
  return service;
}

test('v11 migration collision rolls back schema and leaves verified backup', t => {
  const service = isolated(t);
  const old = new DatabaseSync(service.databasePath);
  old.exec('CREATE TABLE schema_migrations(version INTEGER PRIMARY KEY,name TEXT,applied_at TEXT)');
  for (const m of migrations.filter(m => m.version <= 11)) {
    old.exec(m.sql);
    old.prepare('INSERT INTO schema_migrations VALUES(?,?,?)').run(m.version,m.name,'qa');
  }
  old.exec('CREATE TABLE delivery_handlers(collision TEXT)');
  old.close();
  assert.throws(() => service.open(), /already exists/);
  const check = new DatabaseSync(service.databasePath);
  assert.equal(check.prepare('SELECT max(version) v FROM schema_migrations').get().v,11);
  assert.equal(check.prepare("SELECT count(*) n FROM sqlite_master WHERE name='delivery_addresses'").get().n,0);
  check.exec('DROP TABLE delivery_handlers');
  check.close();
  service.open();
  assert.equal(service.getHealth().schemaVersion,13);
  const parent = path.dirname(service.databasePath);
  const backups = fs.readdirSync(parent).filter(n => n.includes('before-v12'));
  assert.equal(backups.length,2);
  for (const name of backups) assert.equal(service.inspectDatabaseFile(path.join(parent,name)).schemaVersion,11);
});

test('recipient identity survives rename, distinct namesakes and blank fields', t => {
  const service = isolated(t);
  service.open();
  const company = service.saveCompany({ name:'测试公司' });
  const partnerId = company.recipient_partner_id;
  const save = (deliveryAddress,recipientContact) => service.transaction(() => memory.remember(service, {
    companyId: company.id, partnerSnapshots:{recipient:{id:partnerId}}, deliveryAddress,recipientContact
  },new Date().toISOString()));
  save('   ','甲');
  assert.equal(memory.list(service,partnerId).length,0);
  save(' 路  1 号 ','甲');
  save('路  1 号',' ');
  save('路 1 号','乙');
  const rows = memory.list(service,partnerId);
  assert.equal(rows.length,2);
  const a = rows.find(row => row.address === '路  1 号');
  assert.equal(a.uses,2);
  assert.deepEqual(a.handlers.map(row=>row.name),['甲']);
  assert.equal(service.saveCompany({id:company.id,name:'新名'}).recipient_partner_id,partnerId);
  service.setCompanyDeleted(company.id,true);
  const next = service.saveCompany({name:'新名'});
  assert.notEqual(next.recipient_partner_id,partnerId);
  assert.equal(memory.list(service,next.recipient_partner_id).length,0);
  assert.deepEqual(memory.list(service,partnerId),rows);
  assert.throws(()=>memory.change(service,{action:'delete',partnerId:next.recipient_partner_id,addressId:a.id}));
});

test('individual handlers, address deletion, restoration and purge are independent', async t => {
  const service = isolated(t);
  service.open();
  const partnerId = service.saveCompany({name:'验收'}).recipient_partner_id;
  const addressId = memory.change(service,{action:'add',partnerId,address:'甲仓',name:'甲'});
  const edit = (action,extra) => memory.change(service,{action,partnerId,addressId,...extra});
  edit('addHandler',{name:'乙'});
  const handlerId = memory.list(service,partnerId)[0].handlers[0].id;
  edit('delete',{handlerId});
  assert.equal(memory.list(service,partnerId)[0].handlers.length,1);
  edit('restore',{handlerId});
  assert.equal(memory.list(service,partnerId)[0].handlers.length,2);
  edit('delete',{handlerId});
  edit('delete');
  assert.equal(memory.list(service,partnerId).length,0);
  const plan = recycle.inspect(service);
  assert.equal(plan.memory.length,2);
  const result = recycle.empty(service,{...plan,confirmed:true});
  assert.equal(result.removed,2);
  for (const table of ['delivery_handlers','delivery_addresses'])
    assert.equal(service.db.prepare('SELECT count(*) n FROM '+table).get().n,0);
  await service.importDatabase(result.backupPath);
  edit('restore');
  assert.equal(memory.list(service,partnerId)[0].handlers.length,1);
});

test('search 10000 addresses without cross-recipient matches', t => {
  const service = isolated(t);
  service.open();
  const partnerId = service.saveCompany({name:'大批量'}).recipient_partner_id;
  service.db.prepare(`WITH RECURSIVE n(i) AS (VALUES(1) UNION ALL SELECT i+1 FROM n WHERE i<10000)
    INSERT INTO delivery_addresses(id,partner_id,address,created_at,last_used,uses,deleted_at) SELECT 'qa-'||i,?,'试验区 '||i,'qa',NULL,0,NULL FROM n`).run(partnerId);
  const start=performance.now();
  const matches=memory.list(service,partnerId).filter(item=>item.address.includes('区 9999'));
  const ms=performance.now()-start;
  t.diagnostic('10000 rows: '+ms.toFixed(1)+' ms');
  assert.equal(matches.length,1);
  assert.ok(ms<1500);
});

test('v13 imports only confirmed recipients, preserves tombstones, defaults, counters and snapshots', t => {
  const service = isolated(t);
  const db = new DatabaseSync(service.databasePath);
  db.exec('CREATE TABLE schema_migrations(version INTEGER PRIMARY KEY,name TEXT,applied_at TEXT)');
  for (const migration of migrations.filter(m => m.version <= 12)) {
    db.exec(migration.sql);
    db.prepare('INSERT INTO schema_migrations VALUES(?,?,?)').run(migration.version,migration.name,'2025');
  }
  db.exec(`INSERT INTO trading_partners(id,name,is_sender,is_recipient,created_at,updated_at) VALUES('p','单位',0,1,'x','x');
    INSERT INTO partner_contacts VALUES('c','p','普通联系人','123',1);
    INSERT INTO partner_addresses VALUES('a','p','旧仓','c',1),('b','p','已删除',NULL,0),('d','p','已清空',NULL,0);
    INSERT INTO delivery_addresses VALUES('x','p','已删除','x',NULL,0,'deleted'),('y','p','新仓','x','2025',7,NULL);
    INSERT INTO delivery_handlers VALUES('h','y','已移除','x',NULL,0,'deleted');`);
  const add = db.prepare(`INSERT INTO delivery_notes(id,note_number,customer_name,customer_address,recipient_contact,
    delivery_date,status,created_at,updated_at,generated_at,info_json) VALUES(?,?,'单位',?,?,'x','finalized','x','x',?,?)`);
  for (const [key,address,name,time] of [['1','旧仓','甲','2023'],['2','旧仓','甲','2024'],
    ['3','新仓','已移除','2024'],['4','已删除','丙','2024'],['5','不确定','丁','2024'],['6','已清空','戊','2026']])
    add.run(key,key,address,name,time,key==='5'?'{}':JSON.stringify({partners:{recipient:{id:'p'}}}));
  const before = db.prepare('SELECT * FROM delivery_notes').all();
  db.exec('CREATE INDEX default_delivery_handler ON delivery_handlers(name)');
  db.close();
  assert.throws(()=>service.open(),/already exists/);
  const check = new DatabaseSync(service.databasePath);
  assert.equal(check.prepare('PRAGMA table_info(delivery_addresses)').all().some(c=>c.name==='is_default'),false);
  assert.equal(check.prepare('SELECT max(version) v FROM schema_migrations').get().v,12);
  check.exec('DROP INDEX default_delivery_handler');
  check.close();
  service.open();
  const rows = memory.list(service,'p');
  assert.deepEqual(rows.map(r=>[r.address,r.uses,r.is_default]),[['旧仓',2,1],['新仓',7,0]]);
  assert.deepEqual(rows.flatMap(r=>r.handlers.map(h=>[h.name,h.uses,h.last_used])),[['甲',2,'2024']]);
  assert.deepEqual(service.db.prepare('SELECT * FROM delivery_notes').all(),before);
  service.close();
  service.open();
  assert.deepEqual(memory.list(service,'p'),rows);
  assert.equal(service.getHealth().ok,true);
});

test('defaults are scoped, reversible and never overridden by successful use', t => {
  const service = isolated(t);
  service.open();
  const company = service.saveCompany({name:'公司'});
  const partnerId = company.recipient_partner_id;
  const change = (action,addressId,extra={})=>memory.change(service,{partnerId,action,addressId,...extra});
  const first = change('add',null,{address:'一',name:'甲'});
  const handlerId = memory.list(service,partnerId)[0].handlers[0].id;
  const second = change('add',null,{address:'二',name:'乙'});
  change('setDefault',first);
  change('setDefault',first,{handlerId});
  assert.throws(()=>change('setDefault',second,{handlerId}));
  for (const deliveryAddress of ['一','二']) memory.remember(service,{companyId:company.id,
    partnerSnapshots:{recipient:{id:partnerId}},deliveryAddress,recipientContact:'丙'},'2026');
  const rows = memory.list(service,partnerId);
  assert.equal(rows[0].id,first);
  assert.equal(rows[0].handlers[0].id,handlerId);
  change('delete',first);
  change('setDefault',second);
  change('restore',first);
  assert.equal(memory.list(service,partnerId)[0].id,second);
  change('clearDefault',second);
  assert.ok(memory.list(service,partnerId).every(r=>!r.is_default));
});
