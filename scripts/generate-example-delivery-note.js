'use strict';
const fs=require('node:fs');const path=require('node:path');
const {DEFAULT_TEMPLATE}=require('../src/main/delivery-note/default-template');
const {createModel,generateDeliveryNoteWorkbook}=require('../src/main/delivery-note/excel-generator');
async function main(){const items=Array.from({length:23},(_,i)=>({id:`mock-${i+1}`,product_code:`MAT-${String(i+1).padStart(3,'0')}`,product_name:`示例物料 ${i+1}`,quantity:(i+1)*10,unit:'件',lot_number:`MOCK-${i+1}`,metadata:{specification:`规格 ${i%4+1}`}}));const sheets=Object.fromEntries(items.map((x,i)=>[x.id,i%3+1]));const model=createModel({noteNumber:'DN-EXAMPLE-0001',deliveryDate:'2026-11-20',deliveryAddress:'示例市测试区创新路 88 号',recipientName:'示例收货有限公司',recipientContact:'张三',senderName:'示例供应有限公司',senderContact:'李四'},items,sheets,DEFAULT_TEMPLATE);const output=path.join(__dirname,'..','examples','sample-delivery-note.xlsx');fs.mkdirSync(path.dirname(output),{recursive:true});fs.writeFileSync(output,await generateDeliveryNoteWorkbook(model));console.log(output)}
main().catch(error=>{console.error(error);process.exitCode=1});
