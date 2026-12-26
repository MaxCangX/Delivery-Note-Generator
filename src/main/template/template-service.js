'use strict';
const fs=require('node:fs');const path=require('node:path');const {randomUUID}=require('node:crypto');const ExcelJS=require('exceljs');const JSZip=require('jszip');const {ValidationError,validateTemplateMapping}=require('../../shared/contracts');
const { detectCustomerProfile, getCustomerProfile } = require('./customer-profiles');
const FIELD_ALIASES={noteNumber:['单据编号','送货单号','delivery note no','note number'],date:['送货日期','日期','delivery date'],address:['送货地址','地址','delivery address'],recipientName:['收货单位','客户名称','recipient'],recipientContact:['收货经手人','收货人','recipient contact'],senderName:['送货单位','供应商','sender'],senderContact:['送货经手人','送货人','sender contact'],productCode:['物料编码','产品编码','item code','product code'],productName:['物料名称','产品名称','item name','product name'],specification:['规格型号','规格','型号','specification','model'],sheets:['张数','sheets'],quantity:['数量','qty','quantity'],unit:['单位','unit'],lotNumber:['批次号','批号','lot'],totalSheets:['张数合计','合计张数'],totalQuantity:['数量合计','合计数量']};
const normalize=v=>String(v??'').trim().toLowerCase().replace(/[：:\s]/g,'');
const weightTotals = { netWeightCell: 'totalNetWeight', grossWeightCell: 'totalGrossWeight', pcsCell: 'totalPcs' };
Object.assign(FIELD_ALIASES, {
  netWeight: ['净重', '净重(KG)', '净重（KG）', 'Net Weight', 'N.W.'],
  grossWeight: ['毛重', '毛重(KG)', '毛重（KG）', 'Gross Weight', 'G.W.'],
  pcs: ['PCS', '数量（PCS）', '数量(PCS)'],
  totalNetWeight: ['净重合计', '合计净重'],
  totalGrossWeight: ['毛重合计', '合计毛重'],
  totalPcs: ['PCS合计', '合计PCS', '数量（PCS）合计']
});
function matchField(value) {
  const text = normalize(value);
  const matches = Object.entries(FIELD_ALIASES).filter(([, aliases]) =>
    aliases.some(alias => text === normalize(alias)));
  return matches.length === 1 ? matches[0][0] : null;
}

function cellTarget(sheet, cell) {
  const range = sheet._merges?.[cell.address]?.model;
  const target = sheet.getCell(cell.row, (range?.right || cell.col) + 1);
  return (target.value == null || target.value === '') && (!target.isMerged || target.master === target)
    ? target.address : null;
}

const detailFields = new Set(['productCode', 'productName', 'specification', 'sheets', 'quantity', 'unit', 'lotNumber', 'netWeight', 'grossWeight', 'pcs']);
const totalFields = new Set(['totalSheets', 'totalQuantity', ...Object.values(weightTotals)]);

function discoverFields(sheet, kind, imported) {
  const cells = [];
  const recognized = [];
  const headers = [];
  sheet.eachRow(row => {
    const fields = new Set();
    row.eachCell(cell => {
      if (cell.isMerged && cell.master !== cell) return;
      const value = String(cell.text || cell.value || '');
      if (cells.length < 500) cells.push({ address: cell.address, value, master: cell.address });
      const field = matchField(value) || imported.get(value);
      if (!field) return;
      if (detailFields.has(field) || field.startsWith('import:')) fields.add(field);
      recognized.push({ field, labelCell: cell.address, targetCell: cellTarget(sheet, cell), value,
        row: row.number, column: cell.col, status: 'exact' });
    });
    if (fields.size >= 2) headers.push({ row: row.number, score: fields.size });
  });
  headers.sort((a, b) => b.score - a.score);
  const headerRow = kind === 'delivery_note' && headers[0]?.score !== headers[1]?.score ? headers[0].row : null;
  const groups = new Map();
  for (const candidate of recognized) {
    const { field, row, targetCell } = candidate;
    const isDetail = kind === 'delivery_note' && (detailFields.has(field) || field.startsWith('import:') && row === headerRow);
    const inRegion = isDetail ? row === headerRow :
      kind === 'label' || headerRow === null || (totalFields.has(field) ? row > headerRow : row < headerRow);
    if (!inRegion || (!isDetail && !targetCell)) {
      candidate.status = 'needs_confirmation';
      continue;
    }
    if (!groups.has(field)) groups.set(field, []);
    groups.get(field).push(candidate);
  }
  const columns = {};
  const fieldMap = {};
  let footerStartRow = null;
  for (const [field, candidates] of groups) {
    if (candidates.length !== 1) {
      for (const candidate of candidates) candidate.status = 'ambiguous';
      continue;
    }
    const [candidate] = candidates;
    if (kind === 'delivery_note' && candidate.row === headerRow && (detailFields.has(field) || field.startsWith('import:'))) {
      columns[field] = candidate.column;
    } else {
      fieldMap[field] = candidate.targetCell;
      if (totalFields.has(field)) footerStartRow = Math.min(footerStartRow ?? Infinity, candidate.row);
    }
  }
  return { cells, recognized, headerRow, columns, footerStartRow, fieldMap };
}
async function analyzeWorkbook(buffer,kind,imported=new Map()){let zip;try{zip=await JSZip.loadAsync(buffer)}catch{throw new ValidationError('The selected file is not a readable .xlsx workbook','file')}const entries=Object.keys(zip.files),unsupported=[['xl/vbaProject.bin','Excel macros'],['xl/externalLinks/','external workbook links'],['xl/charts/','charts'],['xl/pivotTables/','pivot tables'],['xl/pivotCache/','pivot caches'],['xl/slicers/','slicers'],['xl/connections.xml','data connections']];for(const [prefix,label] of unsupported)if(entries.some(name=>name===prefix||name.startsWith(prefix)))throw new ValidationError(`${label} are not supported in templates`,'file');const workbook=new ExcelJS.Workbook();try{await workbook.xlsx.load(buffer)}catch{throw new ValidationError('The selected file is not a readable .xlsx workbook','file')}
  if(workbook.model.externalLinks?.length)throw new ValidationError('External workbook links are not supported','file');
  let formulaCount=0;for(const sheet of workbook.worksheets)sheet.eachRow(row=>row.eachCell(cell=>{if(cell.formula||cell.type===ExcelJS.ValueType.Formula)formulaCount++}));if(formulaCount)throw new ValidationError('Templates containing formulas are not supported because formulas are untrusted','file');
  const sheet=workbook.worksheets[0];if(!sheet)throw new ValidationError('Workbook has no worksheet','file');
  const { cells, recognized, headerRow, columns, footerStartRow, fieldMap } = discoverFields(sheet, kind, imported);
  const mapping={sheetName:sheet.name,cells:Object.fromEntries(Object.entries(fieldMap).filter(([key])=>!detailFields.has(key)&&!totalFields.has(key))),detail:{headerRow,startRow:headerRow?headerRow+1:null,columns,footerStartRow},totals:{sheetsCell:fieldMap.totalSheets||null,quantityCell:fieldMap.totalQuantity||null},qrRange:kind==='label'?null:undefined};
  const warnings=[];if(workbook.worksheets.length>1)warnings.push('Only the selected first worksheet is used; other worksheets are preserved but not populated.');if(kind==='delivery_note'&&(!mapping.detail.startRow||!mapping.detail.footerStartRow))warnings.push('Detail or footer region was not confidently recognized; manual mapping is required.');
  if (recognized.some(candidate => candidate.status === 'ambiguous')) warnings.push('Multiple matching fields require confirmation.');
  if (kind === 'delivery_note') {
    for (const [slot, field] of Object.entries(weightTotals)) {
      if (fieldMap[field]) mapping.totals[slot] = fieldMap[field];
    }
  }
  if(kind==='label')mapping.label={startRow:1,endRow:sheet.rowCount,cells:{productName:fieldMap.productName||null,productCode:fieldMap.productCode||null,specification:fieldMap.specification||null,sheets:fieldMap.sheets||null,quantity:fieldMap.quantity||null,unit:fieldMap.unit||null,lotNumber:fieldMap.lotNumber||null,companyName:fieldMap.recipientName||null,...Object.fromEntries(Object.entries(fieldMap).filter(([key])=>key.startsWith('import:')))}};
  const profile = detectCustomerProfile(sheet, kind);
  const selectedMapping = profile ? { sheetName: sheet.name, profile: profile.id, sources: {}, defaults: {},
    ...(profile.id === 'layoutB-label' ? { sources: { productionBatch: 'productionDate' },
      transforms: { productionBatch: 'YYYYMMDD' }, required: ['productionBatch', 'pcs'] } : {}),
    ...(kind === 'label' ? { qrRange: profile.qrRange || null, qrEnabled: Boolean(profile.qrRange) } : {}) } : mapping;
  const labelEnd = profile?.end || mapping.label?.endRow;
  const lastColumn = sheet.columnCount;
  const qrCandidate = kind === 'label' && profile?.id !== 'layoutC-label' && !selectedMapping.qrRange && labelEnd >= 6 && lastColumn < 28
    ? { startCell: sheet.getColumn(lastColumn + 1).letter + '2', endCell: sheet.getColumn(lastColumn + 2).letter + '6' }
    : null;
  if (profile) warnings.length = 0;
  return{workbook,mapping:selectedMapping,analysis:{sheetName:sheet.name,sheets:workbook.worksheets.map(x=>x.name),rowCount:sheet.rowCount,columnCount:sheet.columnCount,merges:[...sheet.model.merges],imageCount:sheet.getImages().length,recognized,warnings,cells,
    qrCandidate, ...(profile ? { profileFields: [...new Set(profile.columns || Object.values(profile.cells || {}))] } : {})}};}
function validateCell(address,field){if(typeof address!=='string'||!/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/.test(address))throw new ValidationError(`${field} must be an Excel cell address`,field);return address.replaceAll('$','')}
function validateSafeMapping(mapping,kind){if(!mapping||typeof mapping!=='object')throw new ValidationError('mapping is required','mapping');if(typeof mapping.sheetName!=='string'||!mapping.sheetName)throw new ValidationError('sheetName is required','sheetName');if (mapping.qrFields !== undefined && (kind !== 'label' || !Array.isArray(mapping.qrFields) ||
  mapping.qrFields.length < 1 || mapping.qrFields.length > 50 || new Set(mapping.qrFields).size !== mapping.qrFields.length ||
  mapping.qrFields.some(key => typeof key !== 'string' || !key.trim() || key.length > 32800))) {
  throw new ValidationError('二维码字段配置无效。', 'qrFields');
}
require('./binding-rules').validateBindings(mapping.bindings);
if (mapping.totalSources && Object.entries(mapping.totalSources).some(([key, value]) =>
  !['sheets','quantity','netWeight','grossWeight','pcs'].includes(key) || typeof value !== 'string' || !value.startsWith('import:'))) {
  throw new ValidationError('合计来源无效。', 'mapping');
}
if (mapping.printArea !== undefined && (typeof mapping.printArea !== 'string' || !/^[A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}$/.test(mapping.printArea))) {
  throw new ValidationError('打印区域须有有效的左上角和右下角。', 'printArea');
}
if (kind === 'delivery_note' && mapping.detail?.repeatStartRow !== undefined &&
    (!Number.isSafeInteger(mapping.detail.repeatStartRow) || mapping.detail.repeatStartRow < mapping.detail.footerStartRow ||
     mapping.detail.repeatStartRow > 1048576)) {
  throw new ValidationError('第二联明细起始行须位于首联明细区之后。', 'detail.repeatStartRow');
}
if (mapping.transforms !== undefined && (!mapping.profile || !mapping.transforms || Array.isArray(mapping.transforms) ||
  typeof mapping.transforms !== 'object' || Object.entries(mapping.transforms).some(([key, format]) =>
    !/^\w{1,40}$/.test(key) || format !== 'YYYYMMDD' || !mapping.sources?.[key]))) {
  throw new ValidationError('日期转换配置无效。', 'mapping.transforms');
}
if (kind === 'label' && mapping.qrEnabled === true) {
  validateCell(mapping.qrRange?.startCell, 'qrRange.startCell');
  validateCell(mapping.qrRange?.endCell, 'qrRange.endCell');
}
if (kind === 'delivery_note') {
  for (const [slot, address] of Object.entries(mapping.totals || {})) {
    if (address) validateCell(address, 'totals.' + slot);
  }
}
if(mapping.profile){getCustomerProfile(mapping.profile,kind);if(mapping.required!==undefined&&(!Array.isArray(mapping.required)||mapping.required.length>40||mapping.required.some(key=>typeof key!=='string'||!/^\w{1,40}$/.test(key))))throw new ValidationError('必填字段配置无效。','mapping.required');if(mapping.qrRange){validateCell(mapping.qrRange.startCell,'qrRange.startCell');validateCell(mapping.qrRange.endCell,'qrRange.endCell')}return mapping}for(const [key,value] of Object.entries(mapping.cells||{}))if(value)validateCell(value,`cells.${key}`);if(kind==='delivery_note'){const detail=mapping.detail;if(!detail||!Number.isSafeInteger(detail.startRow)||!Number.isSafeInteger(detail.footerStartRow)||detail.footerStartRow<=detail.startRow)throw new ValidationError('Detail start and footer rows must define a safe expandable region','detail');if(!Object.values(detail.columns||{}).length)throw new ValidationError('请至少映射一列送货单明细。','detail.columns');for(const value of Object.values(detail.columns))if(!Number.isSafeInteger(value)||value<1||value>1000)throw new ValidationError('Detail column is invalid','detail.columns')}else{if(mapping.qrEnabled || mapping.qrRange){validateCell(mapping.qrRange?.startCell,'qrRange.startCell');validateCell(mapping.qrRange?.endCell,'qrRange.endCell');}if(!Number.isSafeInteger(mapping.label?.startRow)||!Number.isSafeInteger(mapping.label?.endRow)||mapping.label.endRow<mapping.label.startRow)throw new ValidationError('Label block rows are invalid','label');for(const value of Object.values(mapping.label.cells||{}))if(value)validateCell(value,'label.cells')}return mapping}
class TemplateService{constructor(database){this.database=database;this.sessions=new Map()}
async analyzeFile(filePath,kind){if(path.extname(filePath).toLowerCase()!=='.xlsx')throw new ValidationError('Only .xlsx templates are supported','file');const stat=fs.statSync(filePath);if(stat.size>20*1024*1024)throw new ValidationError('Template exceeds 20 MB','file');const buffer=fs.readFileSync(filePath),result=await analyzeWorkbook(buffer,kind,this.database.getImportedTemplateSources?.()),sessionId=randomUUID();
const fields = this.database.currentMaster?.().fields;
if (fields?.length) result.mapping = require('../database/current-master').pinMapping(result.mapping, fields);
this.sessions.set(sessionId,{buffer,sourceName:path.basename(filePath),kind,analysis:result.analysis,autoMapping:result.mapping,createdAt:Date.now()});return{sessionId,sourceName:path.basename(filePath),kind,analysis:result.analysis,mapping:result.mapping}}
saveImport(input){const session=this.sessions.get(input?.sessionId);if(!session)throw new ValidationError('Template import session expired','sessionId');const data=validateTemplateMapping({companyId:input.companyId,templateId:input.templateId,kind:session.kind,name:input.name,mapping:input.mapping});validateSafeMapping(data.mapping,data.kind);const saved=this.database.createTemplateVersion({...data,sourceName:session.sourceName,workbook:session.buffer,analysis:session.analysis});this.sessions.delete(input.sessionId);return saved}
saveMapping(input){const template=this.database.getTemplate(input.templateId);if(!template)throw new ValidationError('Template not found','templateId');const current=this.database.getTemplateVersion(template.current_version_id);const mapping=validateSafeMapping(input.mapping,template.kind);return this.database.createTemplateVersion({companyId:template.company_id,templateId:template.id,kind:template.kind,name:template.name,mapping,sourceName:current.source_name,workbook:current.workbook_blob,analysis:{...current.analysis,mappingEdited:true}})}
}
module.exports={TemplateService,analyzeWorkbook,validateSafeMapping,matchField};
