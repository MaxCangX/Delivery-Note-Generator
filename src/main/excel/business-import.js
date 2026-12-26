'use strict';

const path = require('node:path');
const { randomUUID, createHash } = require('node:crypto');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { PNG } = require('pngjs');
const decodeQr = require('jsqr');
const { SSF } = require('xlsx');
const { ValidationError } = require('../../shared/contracts');
const { normalizeDate } = require('./excel-import-service');
const { readPreviewFile } = require('./preview-service');
const { getCustomerProfile, matchesCustomerAnchor } = require('../template/customer-profiles');

const hash = value => createHash('sha256').update(value).digest('hex');
const masterLabels = new Map(require('../../shared/master-fields'));
const qrLabels = { productName: '物料名称', productCode: '物料编码', materialCode: '物料编码',
  specification: '规格型号', quantity: '数量', unit: '单位', sheets: '张数', sheetCount: '张数',
  companyName: '公司名称', lotNumber: '批次号', deliveryDate: '送货日期' };

function cellValue(cell) {
  const value = cell.result ?? cell.value;
  if (value instanceof Date) return value.toISOString();
  if (typeof value === 'number' && /^0{2,}$/.test(cell.numFmt || '')) return SSF.format(cell.numFmt, value);
  if (typeof value === 'object' && value !== null) return value.richText?.map(part => part.text).join('') ?? value.text ?? null;
  return value === '' ? null : value;
}

function readQr(workbook, image) {
  try {
    const buffer = workbook.getImage(image.imageId)?.buffer;
    if (!buffer || buffer.length < 24 || buffer.length > 2 * 1024 * 1024 ||
        buffer.readUInt32BE(0) !== 0x89504e47 || buffer.readUInt32BE(16) > 1024 || buffer.readUInt32BE(20) > 1024) return null;
    const png = PNG.sync.read(buffer);
    return decodeQr(new Uint8ClampedArray(png.data), png.width, png.height, { inversionAttempts: 'dontInvert' })?.data ?? null;
  } catch { return null; }
}

async function openBusinessWorkbook(filePath) {
  const bytes = await readPreviewFile(filePath);
  const zip = await JSZip.loadAsync(bytes);
  const files = Object.values(zip.files).filter(entry => !entry.dir);
  if (files.length > 1800 || files.reduce((sum, entry) => sum + entry._data.uncompressedSize, 0) > 100 * 1024 * 1024) {
    throw new ValidationError('工作簿解压后超过处理限制。', 'file');
  }
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return { filePath, bytes, workbook };
}

function profileAnchors(profile, mapping) {
  return Object.entries(profile.anchors).filter(([address]) =>
    address !== 'B2' && !(profile.id === 'layoutC-delivery' && mapping.singleCopy && /31$/.test(address)));
}

function templateMatches(workbook, version) {
  const { mapping, analysis, kind } = version;
  const sheet = workbook.getWorksheet(mapping.sheetName);
  if (!sheet) return false;
  if (mapping.profile) return profileAnchors(getCustomerProfile(mapping.profile, kind), mapping)
    .every(([address, value]) => matchesCustomerAnchor(sheet, address, value));
  if (analysis?.sheetName !== mapping.sheetName) return false;
  const written = new Set(Object.values(kind === 'label' ? mapping.label?.cells || {} : mapping.cells || {}));
  const anchors = (analysis?.recognized || []).filter(anchor => !written.has(anchor.labelCell) &&
    (kind === 'label' || anchor.row === mapping.detail?.headerRow));
  return anchors.length >= 2 && anchors.every(anchor => sheet.getCell(anchor.labelCell).text.trim() === anchor.value.trim());
}

const { labelCells, labelQrText } = require('../template/label-fields');

function extractLabels(workbook, sheet, mapping, profile) {
  const start = profile ? 1 : mapping.label.startRow;
  const end = profile ? profile.end : mapping.label.endRow;
  const stride = end - start + 2;
  const cells = profile ? Object.fromEntries(Object.entries(profile.cells).map(([address, key]) => [key, address])) : mapping.label.cells;
  const qrFields = labelCells(sheet, mapping);
  const images = sheet.getImages();
  const qrRange = require('../template/customer-workbook').labelQrRange(mapping);
  const qrColumn = qrRange ? sheet.getCell(qrRange.startCell).col - 1 : null;
  const blocks = [];
  for (let offset = 0; start + offset <= sheet.rowCount; offset += stride) {
    const values = Object.fromEntries(Object.entries(cells).filter(([, address]) => address).map(([key, address]) => {
      const cell = sheet.getCell(address);
      return [key, cellValue(sheet.getCell(cell.row + offset, cell.col))];
    }));
    const blockImages = images.filter(image => image.range.tl.nativeRow >= start + offset - 1 &&
      image.range.tl.nativeRow < end + offset && (qrColumn === null || image.range.tl.nativeCol >= qrColumn && image.range.tl.nativeCol < sheet.getCell(qrRange.endCell).col));
    const qr = blockImages.map(image => readQr(workbook, image)).find(Boolean) || null;
    if (!qr && !Object.values(values).some(value => value != null)) continue;
    const warnings = [];
    if (blockImages.length && !qr) warnings.push('二维码无法解码，保留可见字段。');
    if (qr && !qr.trimStart().startsWith('{')) {
      const expected = labelQrText(qrFields.map(({ name, cell }) => {
        const visible = sheet.getCell(cell.row + offset, cell.col);
        return { name, value: visible.result ?? visible.value, numFmt: visible.numFmt, date1904: workbook.properties.date1904 };
      }));
      if (qr !== expected) warnings.push('二维码与可见字段不一致，请核对标签。');
    } else if (qr) {
      try {
        const fields = JSON.parse(qr).字段 || {};
        for (const [key, value] of Object.entries(values)) {
          const decoded = fields[key] ?? fields[qrLabels[key]] ?? fields.扩展字段?.masterData?.[key];
          if (decoded != null && value != null && String(decoded) !== String(value)) warnings.push(`二维码与可见字段不一致：${masterLabels.get(key) || require('../../shared/zh-CN').field(key) || '模板字段'}`);
        }
      } catch { warnings.push('二维码未使用可比较的字段格式。'); }
    }
    blocks.push({ row: start + offset, values, qr, warnings });
  }
  return blocks;
}

function extractDelivery(sheet, original, mapping, profile) {
  const start = profile ? profile.rows[0] : mapping.detail.startRow;
  const footer = profile ? profile.rows[1] : mapping.detail.footerStartRow;
  const columns = profile ? Object.fromEntries(profile.columns.map((key, index) => [key, index + 1])) : mapping.detail.columns;
  const repeated = profile?.id === 'layoutC-delivery';
  const blockHeight = mapping.singleCopy ? 25 : 53;
  let last = footer;
  if (!repeated) {
    let footerAnchor;
    if (profile) {
      footerAnchor = { row: footer + 1, col: 1, match: cell => /^送货单位及经手人[：:]/.test(cell.text) };
    } else {
      const cell = original.getRow(footer).values.findIndex(value => typeof value === 'string' && value.trim());
      if (cell > 0) footerAnchor = { row: footer, col: cell, match: target => target.text === original.getCell(footer, cell).text };
    }
    if (footerAnchor) {
      for (let row = footerAnchor.row; row <= sheet.rowCount; row++) {
        if (footerAnchor.match(sheet.getCell(row, footerAnchor.col))) {
          last = footer + row - footerAnchor.row;
          break;
        }
      }
    }
  }
  const headers = profile?.id === 'layoutA-delivery' ? { recipientName: 'A2', date: 'I2', noteNumber: 'L2' } :
    profile?.id.startsWith('layoutB-delivery') ? { recipientName: 'B2', date: 'J2', noteNumber: 'M2' } :
      repeated ? { date: 'C2' } : mapping.cells;
  const blocks = [];
  for (let offset = 0; start + offset <= sheet.rowCount; offset += repeated ? blockHeight : sheet.rowCount) {
    for (let row = start + offset; row < last + offset; row++) {
      const values = Object.fromEntries(Object.entries(columns).map(([key, col]) => [key, cellValue(sheet.getCell(row, col))]));
      if (!Object.values(values).some(value => value != null)) continue;
      for (const [key, address] of Object.entries(headers || {})) {
        if (!address) continue;
        const cell = sheet.getCell(address);
        const raw = cellValue(sheet.getCell(cell.row + offset, cell.col));
        values[key] = typeof raw === 'string' ? raw.replace(/^(?:收货单位|日期|单据编号)[：:]\s*/, '') : raw;
      }
      blocks.push({ row, values, warnings: [] });
    }
  }
  return blocks;
}

function normalizeBlock(block, templateVersionId, kind) {
  const { qr, warnings } = block;
  // A generic template now stores literal source columns. Recover unique semantics
  // for document import without changing the current master or doubling columns.
  const entries = Object.entries(block.values);
  const headers = entries.map(([key]) => key.startsWith('import:') ? key.slice(7) : '');
  const { mapping } = require('./excel-import-service').autoMapHeaders(headers);
  const typed = new Map(Object.entries(mapping).filter(([key, index]) =>
    index != null && !Object.hasOwn(block.values, key) && !Object.hasOwn(block.values, 'import:' + key))
    .map(([key, index]) => [index, key]));
  const values = Object.fromEntries(entries.map(([key, value], i) => [typed.get(i) || key, value]));
  const text = (value, max) => value == null ? null : String(value).trim().slice(0, max) || null;
  const date = values.deliveryDate ?? values.date;
  const deliveryDate = date == null ? null : normalizeDate(typeof date === 'string' && date.includes('T') ? date.split('T')[0] : date);
  const productName = text(values.productName, 255);
  const quantity = values.quantity != null && String(values.quantity).trim() && Number.isFinite(Number(values.quantity)) && Number(values.quantity) >= 0 ?
    Number(values.quantity) : null;
  if (!productName) warnings.push('缺少物料名称。');
  if (quantity === null) warnings.push('缺少有效的通用数量，重量或专用数量保留在来源列。');
  if (date && !deliveryDate) warnings.push('文件中的送货日期无法规范化，原值保留在来源列。');
  const reserved = new Set(Object.keys(values).filter(key => key.startsWith('import:')).map(key => key.slice(7)));
  const columns = Object.entries(values).map(([key, value], index) => ({
    key: key.startsWith('import:') ? key.slice(7) : reserved.has(key) ? `document:${index}:${key}` : key,
    header: headers[index] || masterLabels.get(key) || require('../../shared/zh-CN').field(key) || '模板字段', value, column: index + 1
  }));
  return {
    rowNumber: block.row, raw: values, errors: [], warnings, fingerprint: hash(JSON.stringify(values)),
    normalized: {
      productName, productCode: text(values.productCode ?? values.materialCode, 100),
      customerName: text(values.companyName ?? values.recipientName, 255), deliveryDate,
      deliveryAddress: text(values.address, 1000), quantity, unit: text(values.unit, 50),
      lotNumber: text(values.lotNumber, 100),
      metadata: { sourceProfile: 'master', sourceColumns: columns, masterData: Object.fromEntries([...masterLabels.keys()]
        .filter(key => Object.hasOwn(values, key)).map(key => [key, values[key]])), businessSource: { kind, templateVersionId, qr } }
    }
  };
}

class BusinessImportService {
  constructor(database) {
    this.database = database;
    this.sessions = new Map();
    this.identified = new Map();
  }

  async identify(filePath) {
    const input = await openBusinessWorkbook(filePath);
    const choices = this.database.listBusinessTemplateVersions()
      .filter(version => templateMatches(input.workbook, version))
      .map(({ id, version, template_name, company_name, kind }) => ({ id, version, templateName: template_name, companyName: company_name, kind }));
    if (!choices.length) throw new ValidationError('未找到可确认的模板版本。请在「公司与模板」中配置或选择模板后导入。', 'template');
    const id = randomUUID();
    while (this.identified.size >= 2) this.identified.delete(this.identified.keys().next().value);
    this.identified.set(id, { input, versions: new Set(choices.map(choice => choice.id)), created: Date.now() });
    return { id, choices };
  }

  async match(id, versionId) {
    const result = this.identified.get(id);
    if (!result || Date.now() - result.created > 10 * 60 * 1000 || !result.versions.has(versionId)) {
      throw new ValidationError('请选择仍有效的候选模板版本。', 'template');
    }
    const preview = await this.analyze(result.input.filePath, versionId, result.input);
    this.identified.delete(id);
    return preview;
  }

  async analyze(filePath, versionId, input) {
    const version = this.database.getTemplateVersion(versionId);
    const template = version && this.database.getTemplate(version.template_id);
    if (!template) throw new ValidationError('请选择已保存的模板版本。', 'template');
    const { workbook, bytes } = input || await openBusinessWorkbook(filePath);
    const mapping = version.mapping;
    const sheet = workbook.getWorksheet(mapping.sheetName);
    if (!sheet || sheet.rowCount > 30000) throw new ValidationError('找不到匹配工作表，或工作表超过导入限制。', 'file');
    const profile = mapping.profile ? getCustomerProfile(mapping.profile, template.kind) : null;
    const original = new ExcelJS.Workbook();
    await original.xlsx.load(version.workbook_blob);
    const originalSheet = original.getWorksheet(mapping.sheetName);
    const anchors = profile ? profileAnchors(profile, mapping) : [];
    if (anchors.some(([address, value]) => !matchesCustomerAnchor(sheet, address, value))) {
      throw new ValidationError('工作簿与指定模板的固定表头不匹配。', 'template');
    }
    const extracted = template.kind === 'label' ? extractLabels(workbook, sheet, mapping, profile) :
      extractDelivery(sheet, originalSheet, mapping, profile);
    if (extracted.length === 0 || extracted.length > 5000) throw new ValidationError('未找到有效的业务记录，或超出 5000 条导入限制。', 'rows');
    const rows = extracted.map(block => normalizeBlock(block, versionId, template.kind));
    const id = randomUUID();
    const sourceHash = hash(bytes);
    const warnings = rows.flatMap(row => row.warnings.map(message => ({ row: row.rowNumber, message })));
    while (this.sessions.size >= 5) this.sessions.delete(this.sessions.keys().next().value);
    this.sessions.set(id, { id, sourceName: path.basename(filePath), sourceHash, sheetName: sheet.name, rows, warnings, versionId,
      kind: template.kind, created: Date.now() });
    return { id, count: rows.length, duplicate: Boolean(this.database.findImportedBatchByHash(sourceHash)),
      warnings: warnings.slice(0, 50), warningCount: warnings.length,
      preview: rows.slice(0, 25).map(row => ({ row: row.rowNumber, values: row.raw, qr: Boolean(row.normalized.metadata.businessSource.qr) })) };
  }

  confirm(id, acknowledge) {
    const session = this.sessions.get(id);
    if (!session || Date.now() - session.created > 30 * 60 * 1000) throw new ValidationError('业务导入预览已过期。', 'id');
    if ((session.warnings.length || this.database.findImportedBatchByHash(session.sourceHash)) && acknowledge !== true) {
      throw new ValidationError('请确认导入提示。', 'confirm');
    }
    const { rows, sourceName, sourceHash, sheetName, versionId, kind } = session;
    const fields = rows[0].normalized.metadata.sourceColumns.map(({ key, header, column }) => ({ key, header, column }));
    const result = this.database.commitExcelImport({ id, sourceName, sourceHash,
      sheets: [{ name: sheetName, rows }], totalRows: rows.length, validRows: rows.length, invalidRows: 0,
      metadata: { businessSource: { kind, versionId }, worksheets: [{ name: sheetName, fields }] } });
    this.sessions.delete(id);
    return result;
  }
}

module.exports = { BusinessImportService };
