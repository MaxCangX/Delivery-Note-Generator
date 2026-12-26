'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');
const { afterEach, beforeEach, describe, test } = require('node:test');
const { DatabaseService } = require('../src/main/database/database-service');

describe('Phase 8 database management', () => {
  let directory; let database;
  beforeEach(() => { directory=fs.mkdtempSync(path.join(os.tmpdir(),'phase8-')); database=new DatabaseService(path.join(directory,'active.sqlite')); database.open(); });
  afterEach(() => { database?.close(); fs.rmSync(directory,{recursive:true,force:true}); });

  function seed() {
    database.createImportBatch({id:'batch-1',sourceName:'source.xlsx'});
    return database.createDeliveryItem({id:'item-1',batchId:'batch-1',rowNumber:2,customerName:'甲公司',productName:'物料 A',quantity:3,sheetCount:2,unit:'件',sourceSheet:'Sheet1'});
  }

  test('reports real database statistics and backup metadata', async () => {
    seed(); database.deleteDeliveryItem('item-1');
    let stats=database.getDatabaseStats();
    assert.equal(stats.deliveryItems,0); assert.equal(stats.deletedItems,1); assert.equal(stats.importBatches,1); assert.equal(stats.schemaVersion,13); assert.ok(stats.fileSize>0);
    const target=path.join(directory,'statistics-backup.sqlite'); const result=await database.exportDatabase(target);
    assert.equal(result.integrity,'ok'); assert.equal(result.schemaVersion,13); assert.equal(result.sha256,createHash('sha256').update(fs.readFileSync(target)).digest('hex'));
    stats=database.getDatabaseStats(); assert.equal(stats.lastBackup.sha256,result.sha256);
  });

  test('online backup includes committed WAL data and passes full integrity inspection', async () => {
    seed();
    const target=path.join(directory,'wal-backup.sqlite'); await database.exportDatabase(target);
    const copy=new DatabaseSync(target,{readOnly:true});
    assert.equal(copy.prepare("SELECT product_name FROM delivery_items WHERE id='item-1'").get().product_name,'物料 A');
    assert.equal(copy.prepare('PRAGMA integrity_check').get().integrity_check,'ok'); copy.close();
  });

  test('restores one or many soft-deleted records transactionally with audit history', () => {
    seed();
    database.createDeliveryItem({id:'item-2',batchId:'batch-1',rowNumber:3,customerName:'乙公司',productName:'物料 B',quantity:1,unit:'件'});
    database.deleteDeliveryItem('item-1'); database.deleteDeliveryItem('item-2');
    assert.equal(database.listDeletedDeliveryItems({limit:50,offset:0}).total,2);
    assert.equal(database.restoreDeliveryItems({ids:['item-1']}).affected,1);
    assert.equal(database.restoreDeliveryItems({ids:['item-2']}).affected,1);
    assert.equal(database.listDeletedDeliveryItems({limit:50,offset:0}).total,0);
    assert.equal(database.db.prepare("SELECT COUNT(*) count FROM delivery_item_audit WHERE action='restore'").get().count,2);
  });

  test('settings persist across restarts and unknown keys are rejected', () => {
    database.setSetting({key:'defaultSaveDirectory',value:'D:\\Exports'});
    database.setSetting({key:'labelDefaults',value:{labelWidth:180,labelHeight:90,qrSize:160}});
    database.close(); database.open();
    assert.equal(database.listSettings().defaultSaveDirectory,'D:\\Exports');
    assert.equal(database.listSettings().labelDefaults.qrSize,160);
    assert.throws(()=>database.setSetting({key:'unreviewedOption',value:true}),/unsupported/i);
  });

  test('imports a portable backup and migrates without absolute-path dependencies', async () => {
    seed(); database.setSetting({key:'defaultCompanyId',value:null});
    const backupPath=path.join(directory,'portable.sqlite'); await database.exportDatabase(backupPath);
    const computerBDir=fs.mkdtempSync(path.join(os.tmpdir(),'computer-b-')); const migrated=new DatabaseService(path.join(computerBDir,'data','app.sqlite')); migrated.open();
    try { const result=await migrated.importDatabase(backupPath); assert.equal(result.health.schemaVersion,13); assert.equal(migrated.getDeliveryItem('item-1').product_name,'物料 A'); assert.equal(migrated.getHealth().ok,true); }
    finally { migrated.close(); fs.rmSync(computerBDir,{recursive:true,force:true}); }
  });

  test('rejects damaged and future-schema databases without changing active data', async () => {
    seed(); const damaged=path.join(directory,'damaged.sqlite'); fs.writeFileSync(damaged,'broken');
    await assert.rejects(database.importDatabase(damaged)); assert.equal(database.getDeliveryItem('item-1').product_name,'物料 A');
    const future=path.join(directory,'future.sqlite'); await database.exportDatabase(future);
    const handle=new DatabaseSync(future); handle.prepare('INSERT INTO schema_migrations VALUES (999,?,?)').run('future','2026-01-01'); handle.close();
    await assert.rejects(database.importDatabase(future),/not compatible/); assert.equal(database.getDeliveryItem('item-1').product_name,'物料 A');
  });

  test('rolls back the original database when activation fails after validation', async () => {
    seed(); const backupPath=path.join(directory,'rollback-source.sqlite'); await database.exportDatabase(backupPath);
    database.createImportBatch({id:'must-survive',sourceName:'survive.xlsx'});
    const realOpen=database.open.bind(database); let calls=0;
    database.open=function(){ calls+=1; if(calls===1) throw new Error('simulated activation failure'); return realOpen(); };
    await assert.rejects(database.importDatabase(backupPath),/activation failure/);
    database.open=realOpen; assert.equal(database.getImportBatch('must-survive').source_name,'survive.xlsx'); assert.equal(database.getHealth().ok,true);
  });
});
