'use strict';
const assert=require('node:assert/strict');const fs=require('node:fs');const os=require('node:os');const path=require('node:path');const {beforeEach,afterEach,describe,test}=require('node:test');const ExcelJS=require('exceljs');
const {DatabaseService}=require('../src/main/database/database-service');const {analyzeWorkbook,TemplateService}=require('../src/main/template/template-service');const {generateMappedDeliveryWorkbook}=require('../src/main/template/delivery-template-generator');const {generateMappedLabelWorkbook}=require('../src/main/template/label-template-generator');const {createModel}=require('../src/main/delivery-note/excel-generator');const {DEFAULT_TEMPLATE}=require('../src/main/delivery-note/default-template');const {buildQrPayload,createVerifiedQr}=require('../src/main/label/qr-service');
async function deliveryTemplate(){const w=new ExcelJS.Workbook(),s=w.addWorksheet('送货单',{pageSetup:{paperSize:9,orientation:'portrait',fitToPage:true,fitToWidth:1}});s.columns=[{width:12},{width:24},{width:18},{width:10},{width:12},{width:10}];s.mergeCells('A1:F1');s.getCell('A1').value='公司模板送货单';s.getCell('A1').font={bold:true,size:20,color:{argb:'FF123456'}};s.getCell('A2').value='单据编号';s.getCell('B2').value='';s.getCell('D2').value='送货日期';s.getCell('E2').value='';s.getCell('A3').value='送货地址';s.getCell('B3').value='';['物料编码','物料名称','规格型号','张数','数量','单位'].forEach((v,i)=>{s.getCell(5,i+1).value=v;s.getCell(5,i+1).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFFFCC00'}}});for(let r=6;r<=8;r++)s.getRow(r).height=24;s.getCell('A9').value='张数合计';s.getCell('B9').value='';s.getCell('D9').value='数量合计';s.getCell('E9').value='';s.mergeCells('A10:C10');s.getCell('A10').value='送货人签字：';s.mergeCells('D10:F10');s.getCell('D10').value='收货人签字：';s.pageSetup.printArea='A1:F10';return Buffer.from(await w.xlsx.writeBuffer())}
async function labelTemplate(){const w=new ExcelJS.Workbook(),s=w.addWorksheet('标签',{pageSetup:{paperSize:9,fitToPage:true,fitToWidth:1}});s.mergeCells('A1:F1');s.getCell('A1').value='Company Label';s.getCell('A2').value='物料名称';s.getCell('B2').value='';s.getCell('A3').value='物料编码';s.getCell('B3').value='';s.getCell('A4').value='数量';s.getCell('B4').value='';s.getCell('A5').value='规格型号';s.getCell('B5').value='';s.getCell('A1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF00AA88'}};return Buffer.from(await w.xlsx.writeBuffer())}
describe('Phase 7 company and template management',()=>{let dir,db;beforeEach(()=>{dir=fs.mkdtempSync(path.join(os.tmpdir(),'templates-'));db=new DatabaseService(path.join(dir,'db.sqlite'));db.open()});afterEach(()=>{db.close();fs.rmSync(dir,{recursive:true,force:true})});
test('creates, edits, searches, deletes and restores companies',()=>{const a=db.saveCompany({name:'Company A',address:'A Road'});assert.equal(db.listCompanies({keyword:'A'}).length,1);assert.equal(db.saveCompany({id:a.id,name:'Company A Updated',contact:'Alice'}).contact,'Alice');assert.equal(db.setCompanyDeleted(a.id,true),true);assert.equal(db.getCompany(a.id).is_active,0);assert.equal(db.listCompanies({keyword:"Updated"}).length,0);assert.equal(db.listCompanies({deleted:true})[0].id,a.id);assert.equal(db.setCompanyDeleted(a.id,false),true);assert.equal(db.listCompanies({keyword:"Updated"})[0].id,a.id)});
test('recognizes common fields, merged cells, styles, and rejects formulas',async()=>{const buffer=await deliveryTemplate(),result=await analyzeWorkbook(buffer,'delivery_note');assert.equal(result.mapping.cells.noteNumber,'B2');assert.equal(result.mapping.detail.startRow,6);assert.equal(result.mapping.detail.footerStartRow,9);assert.ok(result.analysis.merges.includes('A1:F1'));const bad=new ExcelJS.Workbook(),s=bad.addWorksheet('x');s.getCell('A1').value={formula:'WEBSERVICE("https://bad")'};await assert.rejects(analyzeWorkbook(Buffer.from(await bad.xlsx.writeBuffer()),'delivery_note'),/formulas are not supported/)});
test('stores versions, switches defaults, restores as a new version, and survives backup',async()=>{const company=db.saveCompany({name:'Company A'}),buffer=await deliveryTemplate(),analysis=await analyzeWorkbook(buffer,'delivery_note');const saved=db.createTemplateVersion({companyId:company.id,kind:'delivery_note',name:'Standard',mapping:analysis.mapping,sourceName:'a.xlsx',workbook:buffer,analysis:analysis.analysis});db.setDefaultTemplate(company.id,'delivery_note',saved.id);const v2=db.createTemplateVersion({companyId:company.id,templateId:saved.id,kind:'delivery_note',name:'Standard',mapping:{...analysis.mapping,cells:{...analysis.mapping.cells,address:'B4'}},sourceName:'a.xlsx',workbook:buffer,analysis:analysis.analysis});assert.equal(v2.versions.length,2);const restored=db.restoreTemplateVersion(saved.id,v2.versions[1].id);assert.equal(restored.versions.length,3);const backup=path.join(dir,'backup.sqlite');await db.exportDatabase(backup);assert.ok(fs.statSync(backup).size>0)});
test('preserves delivery template fidelity while expanding details and moving totals/signatures',async()=>{const buffer=await deliveryTemplate(),analysis=await analyzeWorkbook(buffer,'delivery_note'),version={workbook_blob:buffer,mapping:analysis.mapping};const items=Array.from({length:7},(_,i)=>({id:`i${i}`,product_code:`P${i}`,product_name:`Part ${i}`,quantity:i+1,unit:'pcs',metadata:{specification:`S${i}`,sheetCount:1}})),model=createModel({noteNumber:'DN-X',deliveryDate:'2026-11-20',deliveryAddress:'Addr',recipientName:'R',recipientContact:'C',senderName:'S',senderContact:'D'},items,Object.fromEntries(items.map(x=>[x.id,1])),DEFAULT_TEMPLATE),output=await generateMappedDeliveryWorkbook(version,model),w=new ExcelJS.Workbook();await w.xlsx.load(output);const s=w.getWorksheet('送货单');assert.equal(s.getCell('A1').value,'公司模板送货单');assert.equal(s.getCell('A1').font.color.argb,'FF123456');assert.equal(s.getCell('A5').fill.fgColor.argb,'FFFFCC00');assert.equal(s.getCell('B2').value,'DN-X');assert.equal(s.getCell('B13').value,7);assert.equal(s.getCell('E13').value,28);assert.equal(s.getCell('A14').value,'送货人签字：')});
test('fills an explicitly mapped second copy but imports only the first copy without collapsing equal rows', async () => {
  const { BusinessImportService } = require('../src/main/excel/business-import');
  const source = await deliveryTemplate();
  const { mapping, analysis } = await analyzeWorkbook(source, 'delivery_note');
  const grid = new ExcelJS.Workbook();
  await grid.xlsx.load(source);
  const sheet = grid.worksheets[0];
  sheet.getCell('A24').value = '第二联固定内容';
  mapping.detail.repeatStartRow = 20;
  const company = db.saveCompany({ name: '额外测试公司' });
  const saved = db.createTemplateVersion({ companyId: company.id, kind: 'delivery_note', name: '通用联单', mapping,
    sourceName: 'template.xlsx', workbook: Buffer.from(await grid.xlsx.writeBuffer()), analysis });
  const version = db.getTemplateVersion(saved.current_version_id);
  const line = { productName: '相同物料', productCode: '001', quantity: 4, unit: '件', sheets: 1 };
  const model = { noteNumber: 'QA-1', deliveryDate: '2026-11-29', deliveryAddress: 'QA',
    lines: [line, { ...line }], totals: { sheets: 2, quantity: 8 } };
  const file = path.join(dir, 'repeated.xlsx');
  fs.writeFileSync(file, await generateMappedDeliveryWorkbook(version, model));
  const output = new ExcelJS.Workbook();
  await output.xlsx.readFile(file);
  const generated = output.worksheets[0];
  assert.equal(generated.getCell('B6').value, line.productName);
  assert.equal(generated.getCell('B20').value, line.productName);
  assert.equal(generated.getCell('E23').value, 8);
  assert.equal(generated.getCell('A24').value, '第二联固定内容');
  const importer = new BusinessImportService(db);
  db.createTemplateVersion({ companyId: company.id, templateId: saved.id, kind: 'delivery_note', name: '通用联单', mapping,
    sourceName: 'template.xlsx', workbook: version.workbook_blob, analysis });
  const identified = await importer.identify(file);
  assert.equal(identified.choices.length, 2);
  await assert.rejects(importer.match(identified.id, 'unmatched-version'), /候选模板版本/);
  const preview = await importer.match(identified.id, version.id);
  assert.equal(preview.count, 2);
  assert.equal(importer.confirm(preview.id, true).importedRows, 2);
  assert.equal(db.listDeliveryItems({}).total, 2);
  await assert.rejects(generateMappedDeliveryWorkbook(version, { ...model, lines: Array(4).fill(line) }), /超出联单容量/);
});
test('uses mapped label cells and QR region with blank rows',async()=>{const buffer=await labelTemplate(),analysis=await analyzeWorkbook(buffer,'label');analysis.mapping.qrRange={startCell:'D2',endCell:'F5'};analysis.mapping.label={startRow:1,endRow:5,cells:{productName:'B2',productCode:'B3',quantity:'B4',specification:'B5'}};const labels=[];for(let i=0;i<2;i++){const label={productName:`物料${i}`,productCode:`P${i}`,quantity:i+1,specification:'S',unit:'件',metadata:{}};const qrContent=buildQrPayload(label),qr=await createVerifiedQr(qrContent,160);labels.push({...label,qrContent,qrBuffer:qr.buffer})}const output=await generateMappedLabelWorkbook({workbook_blob:buffer,mapping:analysis.mapping},{template:{qrSize:160},labels}),w=new ExcelJS.Workbook();await w.xlsx.load(output);const s=w.getWorksheet('标签');assert.equal(s.getCell('B2').value,'物料0');assert.equal(s.getCell('B8').value,'物料1');assert.equal(s.getCell('A6').value,null);assert.equal(s.getImages().length,2);assert.equal(s.getCell('A1').fill.fgColor.argb,'FF00AA88')});
});
