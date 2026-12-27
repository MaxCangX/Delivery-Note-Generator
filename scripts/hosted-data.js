'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const crypto=require('node:crypto');
const {DatabaseSync}=require('node:sqlite');
const hash=value=>crypto.createHash('sha256').update(value).digest('hex');
function snapshot(file){
  const db=new DatabaseSync(file,{readOnly:true});
  try{
    assert.equal(db.prepare('PRAGMA integrity_check').get().integrity_check,'ok');
    assert(!db.prepare('PRAGMA foreign_key_check').get());
    const tables={};
    for(const {name} of db.prepare("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'").all()){
      assert(/^\w+$/.test(name));
      tables[name]=db.prepare('SELECT * FROM '+name).all().map(row=>
        hash(JSON.stringify(row,(_,v)=>v instanceof Uint8Array?{sha256:hash(v)}:v))).sort();
    }
    return tables;
  }finally{db.close();}
}
async function exercise(root,file,dir,seed){
  const load=name=>require(path.join(root,'src/main',name+'.js'));
  const {DatabaseService}=load('database/database-service');
  const service=new DatabaseService(file);
  service.open();
  try{
    assert.equal(service.getHealth().schemaVersion,13);
    if(!seed){
      assert(service.listDeliveryItems({}).rows.length);
      for(const row of service.db.prepare('SELECT id,workbook_hash FROM excel_template_versions').all())
        assert.equal(hash(service.getTemplateVersion(row.id).workbook_blob),row.workbook_hash);
      for(const label of [false,true]){
        const Service=label?load('label/label-service').LabelService:load('delivery-note/delivery-note-service').DeliveryNoteService;
        const table=label?'label_batches':'delivery_notes';
        const source=path.join(dir,label?'标签.xlsx':'送货单.xlsx');
        const output=source+'.again.xlsx';
        await new Service(service).reExport(service.db.prepare('SELECT id FROM '+table).get().id,output);
        assert.equal(hash(fs.readFileSync(output)),hash(fs.readFileSync(source)));
      }
      return;
    }
    const company=service.saveCompany({name:'合成客户'});
    service.saveCompany({name:'合成往来单位'});
    const partner=company.recipient_partner_id;
    const memory=load('database/delivery-memory');
    for(const address of ['仓一','仓二']) for(const handler of ['甲','乙'])
      service.transaction(()=>memory.remember(service,{companyId:company.id,partnerSnapshots:{recipient:{id:partner}},
        deliveryAddress:address,recipientContact:handler},new Date().toISOString()));
    const addresses=memory.list(service,partner);
    assert.equal(addresses.length,2);
    service.db.prepare('UPDATE delivery_addresses SET is_default=1 WHERE id=?').run(addresses[0].id);
    for(const a of addresses){
      assert.equal(a.handlers.length,2);
      service.db.prepare('UPDATE delivery_handlers SET is_default=1 WHERE id=?').run(a.handlers[0].id);
    }
    const source=path.resolve('qa-output/synthetic');
    const importer=new (load('excel/excel-import-service').ExcelImportService)(service);
    const analysis=importer.analyzeFile(path.join(source,'所有数据.xlsx'));
    assert.equal(importer.confirmImport(analysis.sessionId).importedRows,25);
    const rows=service.listDeliveryItems({}).rows;
    assert(service.deleteDeliveryItem(rows.at(-1).id));
    service.setSetting({key:'internal.acceptance',value:'合成设置'});
    const templates=new (load('template/template-service').TemplateService)(service);
    for(const label of [false,true]){
      const name=label?'标签':'送货单';
      const analysis=await templates.analyzeFile(path.join(source,'示例甲'+name+'模板.xlsx'),label?'label':'delivery_note');
      const template=templates.saveImport({sessionId:analysis.sessionId,companyId:company.id,name,mapping:analysis.mapping});
      const Service=label?load('label/label-service').LabelService:load('delivery-note/delivery-note-service').DeliveryNoteService;
      const generator=new Service(service);
      const result=await generator.prepare({itemIds:[rows[0].id],companyId:company.id,templateVersionId:template.current_version_id,
        recipientName:company.name,recipientContact:'甲',senderName:'合成发货方',senderContact:'丙',deliveryAddress:'仓一',deliveryDate:'2026-12-01'});
      await generator.export(result.sessionId,path.join(dir,name+'.xlsx'));
    }
  }finally{service.close();}
}
module.exports={snapshot,exercise,hash};
if(require.main===module){
  const {RUNNER_ENVIRONMENT,TARGET_ARCH,TEST_DIR}=process.env;
  assert.equal(RUNNER_ENVIRONMENT,'github-hosted');
  assert.equal(process.arch,TARGET_ARCH);
  const root=path.join(path.dirname(process.execPath),'resources/app.asar');
  const pkg=require(path.join(root,'package.json'));
  assert.equal(pkg.version,process.argv[2]);
  assert.deepEqual(pkg.updates.keys,require('../release-keys.json'));
  exercise(root,process.argv[3],TEST_DIR,process.argv[4]==='seed').catch(e=>{console.error(e);process.exitCode=1;});
}
