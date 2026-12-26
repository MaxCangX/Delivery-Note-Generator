'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const ExcelJS = require('exceljs');
const { DatabaseService } = require('../src/main/database/database-service');
const bin = require('../src/main/database/recycle-bin');
const partners = require('../src/main/database/partner-store');
const { ExcelImportService } = require('../src/main/excel/excel-import-service');

function isolated(t) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'phase121-'));
  const service = new DatabaseService(path.join(dir, 'test.sqlite'));
  t.after(() => { service.close(); fs.rmSync(dir, { recursive: true, force: true }); });
  service.open();
  const importer = new ExcelImportService(service);
  async function upload(name, headers) {
    const book = new ExcelJS.Workbook();
    book.addWorksheet('总表').addRows([headers,headers.map((_,i)=>i+1)]);
    const file = path.join(dir, name + '.xlsx');
    await book.xlsx.writeFile(file);
    return importer.confirmImport(importer.analyzeFile(file).sessionId);
  }
  return { service, upload };
}

function template(service, companyId, kind = 'label', mapping = {}) {
  return service.createTemplateVersion({ companyId, name: '可复用', kind, sourceName: 'a.xlsx',
    workbook: Buffer.from('isolated'), analysis: {}, mapping });
}

const clear = service => bin.empty(service, { confirmed:true, fingerprint:bin.inspect(service).fingerprint });

test('empty, stale and single-row recycle plans, physical removal and recovery', async t => {
  const {service,upload} = isolated(t);
  assert.equal(bin.inspect(service).total,0);
  assert.throws(() => clear(service), /没有可清空/);
  await upload('一',['批次号','材料名称']);
  const [item] = service.listDeliveryItems({}).rows;
  service.deleteDeliveryItem(item.id);
  assert.throws(() => bin.empty(service,{confirmed:true,fingerprint:'stale'}), /回收站/);
  const result = clear(service);
  assert.equal(result.removed,1);
  assert.equal(bin.inspect(service).total,0);
  service.close();
  const disk = new DatabaseSync(service.databasePath, {readOnly:true});
  try {
    for (const table of ['delivery_items','delivery_item_audit','import_source_rows']) {
      assert.equal(disk.prepare('SELECT count(*) n FROM '+table).get().n,0);
    }
    assert.deepEqual(disk.prepare('PRAGMA foreign_key_check').all(),[]);
    assert.equal(disk.prepare('PRAGMA integrity_check').get().integrity_check,'ok');
  } finally { disk.close(); }
  service.open();
  await service.importDatabase(result.backupPath);
  assert.equal(bin.inspect(service).total,1);
  assert.equal(service.restoreDeliveryItems({ids:[item.id]}).affected,1);
  assert.equal(service.listDeliveryItems({}).rows[0].id,item.id);
});

test('mixed cleanup rolls back all deletes and preserves active names and original backups', t => {
  const {service:s} = isolated(t);
  const company = s.saveCompany({name:'已删除公司'});
  const live = s.saveCompany({name:'正常公司'});
  const keep = template(s,live.id);
  const old = template(s,live.id,'delivery_note');
  s.setTemplateActive(old.id,false);
  template(s,company.id);
  s.setCompanyDeleted(company.id,true);
  const partner = partners.save(s,{name:'待清理',sender:true,contacts:[{name:'联系人'}],addresses:[{address:'地址',contactIndex:0}]});
  partners.remove(s,partner.id);
  for (let i=0;i<3;i++) {
    const item = s.createDeliveryItem({productName:'产品',quantity:1,unit:'件',customerName:'测试'});
    s.deleteDeliveryItem(item.id);
  }
  const before = bin.inspect(s);
  assert.equal(before.total,7);
  assert.equal(before.removable,7);
  s.db.exec("CREATE TRIGGER abort_clear BEFORE DELETE ON trading_partners BEGIN SELECT RAISE(ABORT,'rollback'); END");
  assert.throws(()=>clear(s),/rollback/);
  assert.deepEqual(bin.inspect(s),before);
  assert.equal(s.db.prepare('SELECT count(*) n FROM partner_addresses WHERE partner_id=?').get(partner.id).n,1);
  s.db.exec('DROP TRIGGER abort_clear');
  const result = clear(s);
  assert.ok(fs.existsSync(result.backupPath));
  s.close(); s.open();
  assert.equal(bin.inspect(s).total,0);
  assert.equal(s.getCompany(company.id),null);
  assert.equal(s.getTemplate(old.id),null);
  assert.equal(s.getTemplateVersion(old.current_version_id),null);
  assert.ok(s.getTemplate(keep.id).is_active);
  assert.notEqual(s.saveCompany({name:company.name}).id,company.id);
  assert.notEqual(template(s,live.id,'delivery_note').id,old.id);
  assert.deepEqual(s.db.prepare('PRAGMA foreign_key_check').all(),[]);
});

test('historical product, version, company and original file survive cleanup and same-name recreation', async t => {
  const {service:s,upload} = isolated(t);
  await upload('历史',['材料名称','批次号']);
  const item = s.listDeliveryItems({}).rows[0];
  const company = s.saveCompany({name:'历史客户'});
  const old = template(s,company.id);
  const bytes = Buffer.from('original bytes');
  const history = s.saveGeneratedLabelBatch({ data:{templateId:old.id,templateVersionId:old.current_version_id,
    labelWidth:100,labelHeight:100,qrSize:180},model:{pageCount:1,labels:[{itemId:item.id,metadata:item.metadata}]},
    outputPath:'test.xlsx',workbook:bytes });
  s.setTemplateActive(old.id,false);
  s.setCompanyDeleted(company.id,true);
  s.deleteDeliveryItem(item.id);
  s.setCompanyDeleted(s.saveCompany({name:'临时公司'}).id,true);
  const result = clear(s);
  assert.equal(result.removed,1);
  assert.equal(result.retained,3);
  s.close(); s.open();
  assert.equal(bin.inspect(s).retained,3);
  assert.deepEqual(s.getGeneratedWorkbook('label',history.id),bytes);
  assert.equal(s.getLabelBatch(history.id).labels[0].snapshot.itemId,item.id);
  assert.ok(s.getTemplateVersion(old.current_version_id));
  assert.notEqual(s.saveCompany({name:'历史客户'}).id,company.id);
  assert.deepEqual(s.db.prepare('PRAGMA foreign_key_check').all(),[]);
});

test('only active fields reach discovery, sorting, filtering and generation across renames and reboot', async t => {
  const {service:s,upload} = isolated(t);
  await upload('一',['批次号','物料名称','生产日期']);
  const company = s.saveCompany({name:'客户'});
  const active = template(s,company.id,'label',{profile:'layoutB-label',sources:{productionBatch:'productionDate'},
    bindings:{productName:{type:'master',field:'import:物料名称'}},qrFields:['import:批次号']});
  const id = active.current_version_id;
  const original = s.getTemplateVersion(id).mapping;
  await upload('二',['生产日期','批次号','物料名称']);
  assert.equal(s.generationVersion(id).mapping.sources.productionBatch,'import:生产日期');
  await upload('三',['Production Date','物料名称','编码','编码','数量（PCS）']);
  s.close();s.open();
  assert.deepEqual(s.currentMaster().fields.map(f=>f.displayName),['Production Date','物料名称','编码（C列）','编码（D列）','数量（PCS）']);
  assert.equal(s.getImportedTemplateSources().has('编码'),false);
  assert.equal(s.getImportedTemplateSources().has('批次号'),false);
  for (const name of ['dynamicSort','dynamicFilter']) assert.throws(() => s.listDeliveryItems({[name]:{key:'批次号',type:'text',op:'empty'}}),/当前总表/);
  assert.throws(()=>s.generationVersion(id),/数据来源已不存在/);
  assert.equal(JSON.parse(s.db.prepare('SELECT missing_json FROM current_template_sources WHERE version_id=?').get(id).missing_json).length,2);
  assert.deepEqual(s.getTemplateVersion(id).mapping,original);
  assert.equal(s.listImportBatches({currentOnly:true}).length,1);
  assert.equal(s.listImportBatches({}).length,3);
});
