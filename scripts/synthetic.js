'use strict';
const fs=require('node:fs');
const path=require('node:path');
const ExcelJS=require('exceljs');
const fields=require('../src/shared/master-fields');
const {getCustomerProfile}=require('../src/main/template/customer-profiles');
async function generate(){
  const dir=path.resolve('qa-output/synthetic');
  fs.mkdirSync(dir,{recursive:true});
  const master=new ExcelJS.Workbook();
  const sheet=master.addWorksheet('合成总表');
  sheet.addRow([...fields.map(([,label])=>label),'生产日期']);
  for(let n=1;n<=25;n++){
    const data={serial:n,productName:'合成材料'+n,sheetCount:n,quantity:n,netWeight:n,grossWeight:n+1,unit:'件',erpMaterialCode:n,partNumber:n,materialCode:'M'+n};
    sheet.addRow([...fields.map(([key])=>data[key]??null),'2026-12-01']);
  }
  await master.xlsx.writeFile(path.join(dir,'所有数据.xlsx'));
  for(const [prefix,code] of [['示例甲','layoutA'],['示例乙','layoutB'],['示例丙','layoutC']]){
    for(const label of [false,true]){
      const profile=getCustomerProfile(code+(label?'-label':'-delivery'));
      const book=new ExcelJS.Workbook(), page=book.addWorksheet('示例');
      page.getCell('A1').value=prefix;
      for(const [cell,value] of Object.entries(profile.anchors)) page.getCell(cell).value=Array.isArray(value)?value[0]:value;
      if(!label && code==='layoutA') page.mergeCells('A11:N11');
      if(!label && code==='layoutB') page.getCell('J2').numFmt='yyyy-mm-dd';
      if(label && code==='layoutB') {
        page.mergeCells('F2:F4');
        for(const [cell,value] of Object.entries({A3:'钢厂名称',A4:'采购单号',A5:'数量',A6:'生产批次',
          D6:'钢卷号/捆包号',A7:'物料代码',C7:'物料名称',E7:'炉号',D8:'零件号'})) page.getCell(cell).value=value;
      }
      if(!label && profile.totals) page.getCell('A'+profile.rows[1]).value='合计';
      for(let i=1;i<=(label?profile.end:profile.rows[2]);i++)page.getRow(i).height=24;
      for(let i=1;i<=(label?6:15);i++)page.getColumn(i).width=16;
      await book.xlsx.writeFile(path.join(dir,prefix+(label?'标签':'送货单')+'模板.xlsx'));
    }
  }
}
generate().catch(e=>{console.error(e);process.exitCode=1;});
