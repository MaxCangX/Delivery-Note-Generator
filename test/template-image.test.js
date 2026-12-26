'use strict';
const { previewWorkbook } = require('../src/main/excel/preview-service');
const assert=require('node:assert/strict');const {test}=require('node:test');const ExcelJS=require('exceljs');const {analyzeWorkbook}=require('../src/main/template/template-service');const {generateMappedDeliveryWorkbook}=require('../src/main/template/delivery-template-generator');
test('Phase 7 preserves static template images through generation',async()=>{const w=new ExcelJS.Workbook(),s=w.addWorksheet('Sheet');s.getCell('A1').value='物料名称';s.getCell('B1').value='数量';s.getCell('A2').value='';s.getCell('A3').value='数量合计';const png=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAFgwJ/l9nXWQAAAABJRU5ErkJggg==','base64'),id=w.addImage({buffer:png,extension:'png'});s.addImage(id,{tl:{col:3,row:0},ext:{width:30,height:30}});const buffer=Buffer.from(await w.xlsx.writeBuffer()),analysis=await analyzeWorkbook(buffer,'delivery_note');analysis.mapping.detail={headerRow:1,startRow:2,footerStartRow:3,columns:{productName:1,quantity:2}};analysis.mapping.totals={quantityCell:'B3'};const output=await generateMappedDeliveryWorkbook({workbook_blob:buffer,mapping:analysis.mapping},{lines:[{productName:'Part',quantity:1}],totals:{sheets:0,quantity:1}}),result=new ExcelJS.Workbook();await result.xlsx.load(output);assert.equal(result.getWorksheet('Sheet').getImages().length,1)});

test('includes drawings anchored beyond populated cells in worksheet previews', async () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('标签');
  sheet.getCell('A1').value = '已填写字段';
  const image = workbook.addImage({ base64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAFgwJ/l9nXWQAAAABJRU5ErkJggg==', extension: 'png' });
  sheet.addImage(image, { tl: { col: 2, row: 1 }, ext: { width: 60, height: 60 } });
  const preview = await previewWorkbook(Buffer.from(await workbook.xlsx.writeBuffer()), { mode: 'sheet' });
  assert.equal(preview.columns.at(-1).label, 'C');
  assert.equal(preview.rows.at(-1).number, 2);
  assert.equal(preview.images.length, 1);
  assert.equal(preview.images[0].col, 2);
});
