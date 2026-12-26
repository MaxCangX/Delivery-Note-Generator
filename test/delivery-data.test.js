'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');const os=require('node:os');const path=require('node:path');
const {beforeEach,afterEach,describe,test}=require('node:test');
const {DatabaseService}=require('../src/main/database/database-service');
describe('Phase 4 delivery data management',()=>{let dir,db,batch;
beforeEach(()=>{dir=fs.mkdtempSync(path.join(os.tmpdir(),'delivery-data-'));db=new DatabaseService(path.join(dir,'test.sqlite'));db.open();batch=db.createImportBatch({id:'batch-a',sourceName:'source.xlsx',status:'imported'});for(let i=1;i<=240;i++)db.createDeliveryItem({id:`item-${i}`,batchId:batch.id,rowNumber:i,customerName:i%2?'Alpha Ltd':'Beta Co',customerCode:`C${i}`,productName:i%3?'Bolt':'Nut',productCode:`P${i}`,quantity:i,unit:'pcs',deliveryDate:`2026-11-${String(i%28+1).padStart(2,'0')}`})});
afterEach(()=>{db.close();fs.rmSync(dir,{recursive:true,force:true})});
test('lists, paginates, searches, sorts and combines filters',()=>{const p=db.listDeliveryItems({limit:25,offset:25,sortBy:'quantity',sortDirection:'asc'});assert.equal(p.rows.length,25);assert.equal(p.rows[0].quantity,26);assert.equal(p.total,240);assert.equal(db.listDeliveryItems({keyword:'C17',limit:200}).filtered,11);const f=db.listDeliveryItems({customer:'Alpha',product:'Nut',dateFrom:'2026-11-01',quantityMin:10,quantityMax:200,limit:200});assert.ok(f.rows.length>0);assert.ok(f.rows.every(x=>x.customer_name.includes('Alpha')&&x.product_name==='Nut'&&x.quantity>=10&&x.quantity<=200))});
test('updates atomically, validates, and writes audit history',()=>{assert.throws(()=>db.updateDeliveryItem('item-1',{quantity:-2}),{code:'VALIDATION_ERROR'});assert.equal(db.getDeliveryItem('item-1').quantity,1);db.updateDeliveryItem('item-1',{quantity:9,deliveryDate:'2026-12-01'});const d=db.getDeliveryItemDetail('item-1');assert.equal(d.quantity,9);assert.equal(d.audit[0].action,'update');assert.equal(d.audit[0].before.quantity,1)});
test('soft deletes one or many and retains source rows and audits',()=>{assert.equal(db.deleteDeliveryItem('item-1'),true);const r=db.softDeleteDeliveryItems({ids:['item-2','item-3']});assert.equal(r.affected,2);assert.equal(db.listDeliveryItems({limit:200}).total,237);assert.equal(db.getDeliveryItemDetail('item-1').audit[0].action,'delete')});
test('returns selected records in stable requested order including a single record',()=>{assert.deepEqual(db.getDeliveryItemsByIds({ids:['item-9']}).map(x=>x.id),['item-9']);assert.deepEqual(db.getDeliveryItemsByIds({ids:['item-7','item-2','item-19']}).map(x=>x.id),['item-7','item-2','item-19'])});
test('handles a 50k-row query within an interactive budget',()=>{db.transaction(()=>{for(let i=241;i<=50000;i++)db.createDeliveryItem({id:`item-${i}`,batchId:batch.id,rowNumber:i,customerName:`Customer ${i%100}`,productName:`Product ${i%80}`,quantity:i,unit:'pcs'})});const start=performance.now();const r=db.listDeliveryItems({keyword:'Product 7',limit:100,sortBy:'quantity'});assert.ok(r.filtered>0);assert.ok(performance.now()-start<3000,`query took ${performance.now()-start}ms`)});
test('edits dynamic columns atomically while retaining source values and typed queries', () => {
  const { importedValue } = require('../src/main/template/mapped-values');
  for (const [id, amount] of [['item-1', 11], ['item-2', 2]]) {
    db.updateDeliveryItem(id, { metadata: { sourceColumns: [
      { key: '扩展列 [A]', value: amount }, { key: '扩展列 [B]', value: '原始唯一值' + id }
    ] } });
  }
  const field = { key: '扩展列 [A]', type: 'number' };
  let results = db.listDeliveryItems({ dynamicSort: field, sortDirection: 'asc', limit: 2 });
  assert.deepEqual(results.rows.map(row => row.id), ['item-2', 'item-1']);
  assert.equal(db.listDeliveryItems({ dynamicFilter: { ...field, op: 'min', value: '10' } }).filtered, 1);
  assert.throws(() => db.updateDynamicField({ ...field, ids: ['item-1', 'item-3'], value: '19' }), /缺少该列/);
  assert.equal(importedValue(db.getDeliveryItem('item-1'), field.key), 11);
  db.updateDynamicField({ ...field, ids: ['item-1', 'item-2'], value: '19' });
  db.updateDynamicField({ key: '扩展列 [B]', type: 'text', ids: ['item-1'], value: '新版唯一文本' });
  const item = db.getDeliveryItem('item-1');
  assert.equal(importedValue(item, field.key), 19);
  assert.equal(item.metadata.sourceColumns[0].value, 11);
  assert.equal(db.listDeliveryItems({ keyword: '新版唯一文本' }).filtered, 1);
  assert.equal(db.listDeliveryItems({ keyword: '原始唯一值item-1' }).filtered, 0);
  db.updateDynamicField({ ...field, ids: ['item-1'], value: '' });
  assert.equal(importedValue(db.getDeliveryItem('item-1'), field.key), null);
  const empty = db.listDeliveryItems({ dynamicFilter: { ...field, op: 'empty' } });
  assert.equal(empty.filtered, 239);
  db.updateDynamicField({ ...field, type: 'text', ids: ['item-1'], value: '不可转换为数字' });
  assert.equal(db.listDeliveryItems({ dynamicFilter: { ...field, op: 'empty' } }).filtered, 238);
  const date = { key: '扩展列 [B]', type: 'date' };
  db.updateDynamicField({ ...date, ids: ['item-1'], value: '2026-11-29' });
  db.updateDynamicField({ ...date, ids: ['item-2'], value: '2026-02-10' });
  assert.throws(() => db.updateDynamicField({ ...date, ids: ['item-2'], value: '2026-02-31' }), /输入值与列类型不符/);
  assert.deepEqual(db.listDeliveryItems({ dynamicSort: date, sortDirection: 'asc', limit: 2 }).rows.map(row => row.id), ['item-2', 'item-1']);
  assert.equal(db.listDeliveryItems({ dynamicFilter: { ...date, op: 'min', value: '2026-11-01' } }).filtered, 1);
  const text = { ...date, type: 'text' };
  db.updateDynamicField({ ...text, ids: ['item-1'], value: 'A10' });
  db.updateDynamicField({ ...text, ids: ['item-2'], value: 'B2' });
  assert.deepEqual(db.listDeliveryItems({ dynamicSort: text, sortDirection: 'desc', limit: 2 }).rows.map(row => row.id), ['item-2', 'item-1']);
  assert.equal(db.listDeliveryItems({ dynamicFilter: { ...text, op: 'contains', value: 'A1' } }).filtered, 1);
  db.updateDynamicField({ key: '扩展列 [B]', type: 'boolean', ids: ['item-1'], value: false });
  assert.ok(db.listDeliveryItems({ keyword: '0', limit: 200 }).rows.some(row => row.id === 'item-1'));
});
});
