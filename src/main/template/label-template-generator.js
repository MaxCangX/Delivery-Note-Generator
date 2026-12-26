'use strict';
const ExcelJS=require('exceljs');const {ValidationError}=require('../../shared/contracts');const clone=v=>v?JSON.parse(JSON.stringify(v)):v;
const { customerLabels, qrPlacement, labelQrRange } = require('./customer-workbook');
const { mappedValue } = require('./mapped-values');
function offsetAddress(address,offset){return address.replace(/([A-Z]+)(\d+)/,(_m,col,row)=>`${col}${Number(row)+offset}`)}
async function generateMappedLabelWorkbook(version,model){const workbook=new ExcelJS.Workbook();await workbook.xlsx.load(version.workbook_blob);const mapping=version.mapping,sheet=workbook.getWorksheet(mapping.sheetName);if(!sheet)throw new ValidationError('Mapped worksheet no longer exists','mapping.sheetName');if (mapping.profile) { customerLabels(workbook, sheet, mapping, model); return require('./write-workbook').writeWorkbook(workbook, version.workbook_blob); }const {startRow,endRow,cells}=mapping.label,blockRows=endRow-startRow+1,blank=1;const source=[];for(let r=startRow;r<=endRow;r+=1){source.push({height:sheet.getRow(r).height,cells:Array.from({length:sheet.columnCount},(_,i)=>{const c=sheet.getCell(r,i+1);return{value:c.value,style:clone(c.style)}})})}const baseMerges=sheet.model.merges.filter(range=>{const [a,b]=range.split(':').map(x=>sheet.getCell(x).row);return a>=startRow&&b<=endRow});
  const qrRange = labelQrRange(mapping);
  let placement;
  if (qrRange) {
  const qrFirst = sheet.getCell(qrRange.startCell);
  const qrLast = sheet.getCell(qrRange.endCell);
  if (qrFirst.row < startRow || qrLast.row > endRow || qrLast.row < qrFirst.row ||
      qrLast.col < qrFirst.col || qrLast.col - qrFirst.col > 30) {
    throw new ValidationError('二维码范围须位于单张标签区块内。', 'qrRange');
  }
  const occupied = new Set(Object.values(cells || {}).filter(Boolean).map(address => sheet.getCell(address).master.address));
  for (let row = qrFirst.row; row <= qrLast.row; row++) {
    for (let col = qrFirst.col; col <= qrLast.col; col++) {
      const master = sheet.getCell(row, col).master;
      if (occupied.has(master.address) || (master.value != null && master.value !== '')) {
        throw new ValidationError('二维码区域与标签业务字段或固定文字重叠。', 'qrRange');
      }
    }
  }
  placement = qrPlacement(sheet, qrFirst, qrLast, model.template.qrSize);
  }
  for(let index=1;index<model.labels.length;index+=1){const insert=endRow+1+(index-1)*(blockRows+blank);sheet.spliceRows(insert,0,[],...Array.from({length:blockRows},()=>[]));for(let i=0;i<blockRows;i+=1){const target=sheet.getRow(insert+1+i),row=source[i];target.height=row.height;row.cells.forEach((cell,c)=>{target.getCell(c+1).value=cell.value;target.getCell(c+1).style=clone(cell.style)})}for(const range of baseMerges){const [a,b]=range.split(':');sheet.mergeCells(`${offsetAddress(a,index*(blockRows+blank))}:${offsetAddress(b,index*(blockRows+blank))}`)}}
  for(let index=0;index<model.labels.length;index+=1){const label=model.labels[index],offset=index*(blockRows+blank);for(const {address,value} of label.resolvedFields || Object.entries(cells || {}).filter(([, address]) => address).map(([field,address]) => ({address,value:mappedValue(label,field)})))sheet.getCell(offsetAddress(address,offset)).value=value??null;if(placement && label.qrBuffer){const imageId=workbook.addImage({buffer:label.qrBuffer,extension:'png'});sheet.addImage(imageId,{...placement,tl:{...placement.tl,nativeRow:placement.tl.nativeRow+offset}});}if((index+1)%3===0&&index<model.labels.length-1)sheet.getRow(endRow+offset+1).addPageBreak()}
  if (mapping.printArea) {
    const [first, last] = mapping.printArea.split(':');
    sheet.pageSetup.printArea = first + ':' + offsetAddress(last, (model.labels.length - 1) * (blockRows + blank));
    return require('./write-workbook').writeWorkbook(workbook, version.workbook_blob);
  }
  sheet.pageSetup.printArea=`A1:${sheet.getColumn(sheet.columnCount).letter}${sheet.rowCount}`;return require('./write-workbook').writeWorkbook(workbook, version.workbook_blob)}
module.exports={generateMappedLabelWorkbook,offsetAddress};
