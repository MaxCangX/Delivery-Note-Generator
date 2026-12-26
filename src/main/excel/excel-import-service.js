'use strict';
const { infer: inferDynamicType } = require('../../shared/dynamic-fields');

const fs = require('node:fs');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const XLSX = require('xlsx');
const { FIELD_DEFINITIONS, FIELD_KEYS, REQUIRED_FIELDS, SYNONYM_INDEX, normalizeHeader } = require('./field-definitions');
const { ValidationError } = require('../../shared/contracts');

const masterFields = require('../../shared/master-fields');
const numericMasterFields = new Set(['thickness', 'width', 'length', 'quantity', 'netWeight', 'grossWeight', 'sheetCount']);
const requiredFields = sheet => sheet.master ? [] : REQUIRED_FIELDS;

const MAX_FILE_BYTES = 25 * 1024 * 1024;
const MAX_ROWS = 50_000;
const MAX_COLUMNS = 512;
const MAX_CELLS = 2_000_000;
const MAX_PREVIEW_ROWS = 100;
const MAX_PREVIEW_CELLS = 10_000;
const SESSION_TTL_MS = 30 * 60 * 1000;

function cleanText(value, max = 1000) {
  if (value === null || value === undefined) return null;
  const text = String(value).trim();
  return text ? text.slice(0, max) : null;
}

function normalizeQuantity(value) {
  if (typeof value === 'number' && Number.isFinite(value) && value > 0) return value;
  if (typeof value === 'string') {
    const text = value.trim().replace(/,/g, '');
    if (text && /^\d+(?:\.\d+)?$/.test(text)) {
      const number = Number(text);
      if (number > 0 && Number.isFinite(number)) return number;
    }
  }
  return null;
}

function normalizeDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value.toISOString().slice(0, 10);
  if (typeof value !== 'string') return null;
  const text = value.trim();
  let match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(text);
  if (!match) {
    const alternate = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(text);
    if (alternate) match = [alternate[0], alternate[3], alternate[1], alternate[2]];
  }
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
  return `${year.toString().padStart(4, '0')}-${month.toString().padStart(2, '0')}-${day.toString().padStart(2, '0')}`;
}

function findHeaderRow(matrix) {
  let best = { index: -1, score: 0 };
  let fallback = { index: -1, populated: 0 };
  for (let index = 0; index < Math.min(matrix.length, 20); index += 1) {
    const row = matrix[index] || [];
    let recognized = 0;
    let populated = 0;
    for (const cell of row.slice(0, MAX_COLUMNS)) {
      if (cleanText(cell)) populated += 1;
      if (SYNONYM_INDEX.has(normalizeHeader(cell))) recognized += 1;
    }
    const score = recognized * 10 + Math.min(populated, 10);
    if (recognized >= 2 && score > best.score) best = { index, score };
    if (populated >= 2 && populated > fallback.populated) fallback = { index, populated };
  }
  return best.index >= 0 ? best.index : fallback.index;
}

function hasExpectedSignature(buffer, extension) {
  if (extension === '.xlsx') return buffer.length >= 4 && buffer[0] === 0x50 && buffer[1] === 0x4b && buffer[2] === 0x03 && buffer[3] === 0x04;
  const ole = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  return buffer.length >= ole.length && ole.every((value, index) => buffer[index] === value);
}

function autoMapHeaders(headers) {
  const candidates = new Map();
  headers.forEach((header, columnIndex) => {
    const normalized = normalizeHeader(header);
    const fields = SYNONYM_INDEX.get(normalized) ||
      (/^(数量|qty|quantity)pcs$/.test(normalized) ? ['quantity'] : []);
    for (const field of fields) {
      const columns = candidates.get(field) || [];
      columns.push(columnIndex);
      candidates.set(field, columns);
    }
  });
  const mapping = {};
  const ambiguousFields = [];
  for (const definition of FIELD_DEFINITIONS) {
    const columns = candidates.get(definition.key) || [];
    mapping[definition.key] = columns.length === 1 ? columns[0] : null;
    if (columns.length > 1) ambiguousFields.push(definition.key);
  }
  return { mapping, ambiguousFields };
}

function validateMapping(mapping, columnCount) {
  if (!mapping || typeof mapping !== 'object' || Array.isArray(mapping)) throw new ValidationError('mapping must be an object', 'mapping');
  const result = {};
  const used = new Set();
  for (const definition of FIELD_DEFINITIONS) {
    const value = mapping[definition.key];
    if (value === null || value === undefined || value === '') {
      result[definition.key] = null;
      continue;
    }
    if (!Number.isSafeInteger(value) || value < 0 || value >= columnCount) {
      throw new ValidationError(`Invalid column for ${definition.key}`, definition.key);
    }
    if (used.has(value)) throw new ValidationError('A source column cannot map to multiple fields', definition.key);
    used.add(value);
    result[definition.key] = value;
  }
  for (const key of Object.keys(mapping)) {
    if (!FIELD_KEYS.has(key)) throw new ValidationError(`Unknown system field: ${key}`, key);
  }
  return result;
}

function headersSignature(headers, mode, startColumn) {
  return createHash('sha256').update(JSON.stringify([mode, startColumn, headers])).digest('hex');
}

function findMasterHeader(matrix, worksheet, range) {
  for (let index = 0; index < matrix.length; index++) {
    if (!matrix[index].some(value => value != null && value !== '')) continue;
    const row = index + range.s.r;
    const mergedTitle = (worksheet['!merges'] || []).some(merge =>
      merge.s.r === row && merge.e.c > merge.s.c &&
      matrix[index].filter(value => value != null && value !== '').length === 1);
    if (!mergedTitle) return index;
  }
  return -1;
}

function registerFields(headers, columns, keys, name, sourceRows, mapping) {
  const occurrences = new Map();
  return headers.map((header, index) => {
    const column = columns[index] + 1;
    const identity = header === '' ? ['blank', column] : ['header', header];
    const occurrenceKey = JSON.stringify(identity);
    const occurrence = (occurrences.get(occurrenceKey) || 0) + 1;
    occurrences.set(occurrenceKey, occurrence);
    const fieldId = createHash('sha256').update(JSON.stringify([...identity, occurrence])).digest('hex');
    const types = new Set();
    const formats = new Set();
    for (const row of sourceRows) {
      const cell = row.columns[index];
      if (cell.value != null) types.add(inferDynamicType(cell));
      if (cell.numberFormat != null) formats.add(cell.numberFormat);
    }
    for (const row of sourceRows) row.columns[index].fieldId = fieldId;
    return { fieldId, header, key: keys[index], displayName: keys[index], normalizedName: normalizeHeader(header),
      column, sheetName: name, type: types.size === 1 ? [...types][0] : types.size ? 'mixed' : 'text',
      numberFormats: [...formats], semantics: Object.keys(mapping).filter(key => mapping[key] === index) };
  });
}

function analyzeRows(sheet, mapping, fingerprints = new Map()) {
  const rows = [];
  for (const source of sheet.sourceRows) {
    const normalized = {
      customerCode: cleanText(source.values[mapping.customerCode], 100),
      customerName: cleanText(source.values[mapping.customerName], 255),
      deliveryAddress: cleanText(source.values[mapping.deliveryAddress], 1000),
      productCode: cleanText(source.values[mapping.productCode], 100),
      productName: cleanText(source.values[mapping.productName], 255),
      quantity: normalizeQuantity(source.values[mapping.quantity]),
      unit: cleanText(source.values[mapping.unit], 50),
      lotNumber: cleanText(source.values[mapping.lotNumber], 100),
      deliveryDate: normalizeDate(source.values[mapping.deliveryDate]),
      metadata: {}
    };
    const errors = [];
    const masterData = Object.fromEntries([...masterFields, ['pcs'], ['productionDate']].map(([key]) => {
      const index = mapping[key];
      const raw = source.values[index];
      const formatted = source.formatted[index];
      let value = raw ?? null;
      if (raw instanceof Date) value = raw.toISOString();
      else if (raw != null && !numericMasterFields.has(key)) {
        value = typeof raw === 'number'
          ? (/^0\d+$/.test(formatted ?? '') ? formatted : raw.toLocaleString('en-US', { useGrouping: false, maximumSignificantDigits: 21 }))
          : String(raw);
      }
      return [key, value];
    }));
    normalized.metadata = { masterData, sourceColumns: source.columns, ...(source.date1904 ? { date1904: true } : {}),
      semanticSources: Object.fromEntries(Object.entries(mapping).filter(([, index]) => source.columns[index])
        .map(([key, index]) => [key, source.columns[index].key])),
      productSerial: source.columns[mapping.productSerial] ?? null };
    if (sheet.master) {
      normalized.metadata.sourceProfile = 'master';
      normalized.quantity = masterData.quantity === 0 || masterData.quantity === '0' ? 0 : normalized.quantity;
      for (const key of numericMasterFields) {
        const value = masterData[key];
        if (typeof value === 'string' && value.trim() && Number.isFinite(Number(value))) masterData[key] = Number(value);
      }
      for (const key of ['customerCode', 'productCode', 'productName', 'unit', 'lotNumber', 'deliveryAddress']) {
        if (masterData[key] != null) normalized[key] = cleanText(masterData[key],
          { customerCode: 100, productCode: 100, productName: 255, unit: 50, lotNumber: 100, deliveryAddress: 1000 }[key]);
      }
    }
    for (const field of requiredFields(sheet)) {
      if (mapping[field] === null) errors.push({ field, code: 'MAPPING_REQUIRED', message: 'Required field is not mapped.' });
      else if (normalized[field] === null) errors.push({ field, code: 'REQUIRED', message: 'Required value is empty or invalid.' });
    }
    if (!sheet.master && mapping.quantity !== null && cleanText(source.values[mapping.quantity]) && normalized.quantity === null) {
      if (!errors.some((error) => error.field === 'quantity')) errors.push({ field: 'quantity', code: 'INVALID_NUMBER', message: 'Quantity must be a positive number.' });
    }
    if (!sheet.master && mapping.deliveryDate !== null && source.values[mapping.deliveryDate] != null && cleanText(source.values[mapping.deliveryDate]) && !normalized.deliveryDate) {
      errors.push({ field: 'deliveryDate', code: 'INVALID_DATE', message: 'Date format is not recognized.' });
    }
    const fingerprintSource = sheet.master ? JSON.stringify(source.values) : [normalized.customerCode, normalized.customerName, normalized.productCode,
      normalized.productName, normalized.quantity, normalized.unit, normalized.lotNumber, normalized.deliveryDate]
      .map((value) => String(value ?? '').toLocaleLowerCase()).join('|');
    const fingerprint = createHash('sha256').update(fingerprintSource).digest('hex');
    const previous = fingerprints.get(fingerprint);
    if (!previous) fingerprints.set(fingerprint, `${sheet.name} row ${source.rowNumber}`);
    rows.push({ rowNumber: source.rowNumber, raw: source.raw, normalized, errors, fingerprint, duplicate: Boolean(previous) });
  }
  return rows;
}

function summarizeSheet(sheet, fingerprints) {
  const rows = analyzeRows(sheet, sheet.mapping, fingerprints);
  const usedColumns = new Set(Object.values(sheet.mapping).filter(Number.isInteger));
  const missingRequired = requiredFields(sheet).filter((field) => sheet.mapping[field] === null);
  return {
    name: sheet.name,
    headerRow: sheet.headerRow,
    headers: sheet.headers,
    fields: sheet.fields || [],
    headersSignature: sheet.headersSignature,
    mapping: sheet.mapping,
    ambiguousFields: sheet.ambiguousFields,
    missingRequired,
    master: Boolean(sheet.master),
    recognizedFields: FIELD_DEFINITIONS.filter((field) => sheet.mapping[field.key] !== null).map((field) => field.key),
    unrecognizedColumns: sheet.headers.map((header, index) => ({ header, index })).filter((column) => !usedColumns.has(column.index)),
    totalRows: rows.length,
    validRows: rows.filter((row) => row.errors.length === 0).length,
    invalidRows: rows.filter((row) => row.errors.length > 0).length,
    duplicateRows: rows.filter((row) => row.duplicate).length,
    errorCount: rows.reduce((sum, row) => sum + row.errors.length, 0),
    errorReport: rows.flatMap((row) => row.errors.map((error) => ({ ...error, sheetName: sheet.name, rowNumber: row.rowNumber }))).slice(0, 1000),
    preview: rows.slice(0, Math.min(MAX_PREVIEW_ROWS, Math.floor(MAX_PREVIEW_CELLS / Math.max(1, sheet.headers.length)))),
    rows
  };
}

class ExcelImportService {
  constructor(database) {
    this.database = database;
    this.sessions = new Map();
  }

  cleanupSessions() {
    const threshold = Date.now() - SESSION_TTL_MS;
    for (const [id, session] of this.sessions) if (session.createdAt < threshold) this.sessions.delete(id);
  }

  analyzeFile(filePath, { mode = 'master' } = {}) {
    if (!['master', 'legacy'].includes(mode)) throw new ValidationError('Invalid import mode.', 'mode');
    this.cleanupSessions();
    const resolved = path.resolve(filePath);
    const extension = path.extname(resolved).toLowerCase();
    if (!['.xlsx', '.xls'].includes(extension)) throw new ValidationError('Only .xlsx and .xls files are supported.', 'file');
    const stat = fs.statSync(resolved);
    if (!stat.isFile() || stat.size === 0) throw new ValidationError('The selected file is empty.', 'file');
    if (stat.size > MAX_FILE_BYTES) throw new ValidationError('The selected file exceeds the 25 MB limit.', 'file');
    const buffer = fs.readFileSync(resolved);
    if (!hasExpectedSignature(buffer, extension)) {
      throw new ValidationError('The file content does not match its Excel extension.', 'file');
    }
    const session = this.parseWorkbook(buffer, resolved, mode);
    this.sessions.set(session.id, session);
    return this.publicSession(session);
  }

  parseWorkbook(buffer, resolved, mode) {
    const master = mode === 'master';
    const extension = path.extname(resolved).toLowerCase();
    const sourceHash = createHash('sha256').update(buffer).digest('hex');
    const existing = this.database.findImportedBatchByHash(sourceHash);
    let workbook;
    try {
      workbook = XLSX.read(buffer, {
        type: 'buffer',
        UTC: true,
        cellDates: true,
        cellNF: true,
        cellFormula: true,
        sheetStubs: true,
        cellHTML: false,
        dense: true,
        sheetRows: MAX_ROWS + 21,
        WTF: true
      });
    } catch {
      throw new ValidationError('The workbook is damaged, encrypted, or not a supported Excel file.', 'file');
    }
    if (!workbook.SheetNames.length) throw new ValidationError('The workbook does not contain worksheets.', 'file');
    let totalRows = 0;
    let totalCells = 0;
    const sheets = [];
    const knownFields = this.database.getImportedFieldKeys?.() || new Set();
    for (const name of workbook.SheetNames) {
      const worksheet = workbook.Sheets[name];
      const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');
      const fullRange = worksheet['!fullref'] && XLSX.utils.decode_range(worksheet['!fullref']);
      if (fullRange && fullRange.e.r > range.e.r) {
        throw new ValidationError(`Workbook exceeds the ${MAX_ROWS.toLocaleString()} row limit; split the workbook before importing.`, 'file');
      }
      const width = range.e.c - range.s.c + 1;
      totalCells += width * (range.e.r - range.s.r + 1);
      if (width > MAX_COLUMNS || totalCells > MAX_CELLS) {
        throw new ValidationError('工作簿超过 512 列或 200 万个单元格的导入上限，请拆分后导入。', 'file');
      }
      const cellAt = (row, column) => worksheet['!data']?.[row]?.[column] ??
        worksheet[XLSX.utils.encode_cell({ r: row, c: column })];
      const matrix = Array.from({ length: range.e.r - range.s.r + 1 }, (_, row) =>
        Array.from({ length: width }, (_, column) => {
          const cell = cellAt(row + range.s.r, column + range.s.c);
          if (!cell || cell.t === 'z') return null;
          return cell.t === 'e' ? cell.w ?? cell.v : cell.v ?? null;
        }));
      const headerIndex = master ? findMasterHeader(matrix, worksheet, range) : findHeaderRow(matrix);
      if (headerIndex < 0) {
        sheets.push({ name, master, headerRow: null, headers: [], headersSignature: '',
          mapping: autoMapHeaders([]).mapping, ambiguousFields: [], sourceRows: [] });
        continue;
      }
      const populated = new Set();
      for (let row = headerIndex; row < matrix.length; row++) {
        matrix[row].forEach((value, index) => {
          if (value != null && value !== '' || cellAt(row + range.s.r, index + range.s.c)?.f) populated.add(index);
        });
      }
      const positions = [...populated].sort((a, b) => a - b);
      const columns = positions.map(index => index + range.s.c);
      const headers = positions.map(index => String(matrix[headerIndex][index] ?? ''));
      const reserved = new Set(headers.filter(Boolean));
      const used = new Set();
      const keys = headers.map((header, index) => {
        const address = XLSX.utils.encode_col(columns[index]);
        if (header && headers.indexOf(header) === headers.lastIndexOf(header) && !used.has(header)) {
          used.add(header);
          return header;
        }
        let key = header ? header + ' [' + address + ']' : '未命名列 [' + address + ']';
        while (reserved.has(key) || used.has(key)) key += '_';
        used.add(key);
        return key;
      });
      const sourceRows = [];
      for (let index = headerIndex + 1; index < matrix.length; index += 1) {
        const values = positions.map(position => matrix[index][position]);
        const rowIndex = index + range.s.r;
        if (!values.some((value, column) => value != null && value !== '' || cellAt(rowIndex, columns[column])?.f)) continue;
        const raw = Object.fromEntries(keys.map((key, column) => [key, values[column] ?? null]));
        const formatted = columns.map(column => cellAt(rowIndex, column)?.w);
        const sourceColumns = headers.map((header, column) => {
          const cell = cellAt(rowIndex, columns[column]);
          return { header, key: keys[column], value: values[column] ?? null, column: columns[column] + 1,
            display: cell?.w ?? null, type: cell?.t ?? null, numberFormat: cell?.z ?? null,
            ...(cell?.f ? { formula: cell.f } : {}) };
        });
        sourceRows.push({ rowNumber: rowIndex + 1, values, raw, formatted, columns: sourceColumns,
          date1904: workbook.Workbook?.WBProps?.date1904 });
      }
      totalRows += sourceRows.length;
      if (totalRows > MAX_ROWS) throw new ValidationError(`Workbook exceeds the ${MAX_ROWS.toLocaleString()} row limit.`, 'file');
      const automatic = autoMapHeaders(headers);
      const signature = headersSignature(headers.map((header, index) => [columns[index], header]), mode, range.s.c);
      const saved = this.database.findMappingRule(signature);
      let mapping = automatic.mapping;
      if (saved) {
        try {
          const previouslyMapped = Object.fromEntries(Object.entries(saved.mapping).filter(([key]) => FIELD_KEYS.has(key)));
          mapping = validateMapping({ ...mapping, ...previouslyMapped }, headers.length);
        }
        catch (error) { if (!(error instanceof ValidationError)) throw error; }
      }
      const fields = require('../database/current-master').displayFields(registerFields(headers, columns, keys, name, sourceRows, mapping));
      for (const field of fields) {
        field.isNew = !knownFields.has(field.key);
        knownFields.add(field.key);
      }
      sheets.push({ name, headerRow: headerIndex + range.s.r + 1, master, headers, fields, headersSignature: signature,
        mapping, ambiguousFields: automatic.ambiguousFields, sourceRows });
    }
    const sessionId = randomUUID();
    return { id: sessionId, buffer, mode, createdAt: Date.now(), sourceName: path.basename(resolved), sourceHash, existingBatch: existing, previewBytes: extension === '.xlsx' ? buffer : null, sheets };

  }

  updateMapping(sessionId, sheetName, mapping) {
    const session = this.getSession(sessionId);
    const sheet = session.sheets.find((item) => item.name === sheetName);
    if (!sheet) throw new ValidationError('Worksheet was not found.', 'sheetName');
    sheet.mapping = validateMapping(mapping, sheet.headers.length);
    sheet.ambiguousFields = [];
    for (const [index, field] of sheet.fields.entries()) {
      field.semantics = Object.keys(sheet.mapping).filter(key => sheet.mapping[key] === index);
    }
    return this.publicSession(session);
  }

  saveMappingRule(sessionId, sheetName, name) {
    const session = this.getSession(sessionId);
    const sheet = session.sheets.find((item) => item.name === sheetName);
    if (!sheet || !sheet.headersSignature) throw new ValidationError('Worksheet mapping cannot be saved.', 'sheetName');
    if (requiredFields(sheet).some((field) => sheet.mapping[field] === null)) throw new ValidationError('Map all required fields before saving.', 'mapping');
    return this.database.saveMappingRule({ name, headersSignature: sheet.headersSignature, mapping: sheet.mapping });
  }

  confirmImport(sessionId, { allowRepeat = false, companyId = null } = {}) {
    const preview = this.getSession(sessionId);
    const result = this.database.transaction(() => {
      // Reparse the exact bytes previewed, including .xls, under the write lock.
      const session = this.parseWorkbook(preview.buffer, preview.sourceName, preview.mode);
      session.id = sessionId;
      for (const [index, sheet] of session.sheets.entries()) {
        const previous = preview.sheets[index];
        if (previous.headersSignature !== sheet.headersSignature) throw new ValidationError('表头已更改，请重新预览。', 'file');
        sheet.mapping = previous.mapping;
        sheet.fields = previous.fields;
      }
      return this.commitSession(session, allowRepeat, companyId);
    });
    this.sessions.delete(sessionId);
    return result;
  }

  commitSession(session, allowRepeat, companyId) {
    if (!allowRepeat && (session.existingBatch || this.database.findImportedBatchByHash(session.sourceHash))) {
      const error = new Error('This workbook has already been imported.');
      error.code = 'DUPLICATE_IMPORT';
      throw error;
    }
    const company = companyId ? this.database.getCompany(companyId) : null;
    if (companyId && !company?.is_active) throw new ValidationError('请选择启用的目标客户。', 'companyId');
    const fingerprints = new Map();
    const sheets = session.sheets.map((sheet) => summarizeSheet(sheet, fingerprints));
    if (company) for (const sheet of sheets) for (const row of sheet.rows) {
      if (!row.normalized.customerName) row.normalized.customerName = company.name;
    }
    if (sheets.every((sheet) => sheet.totalRows === 0)) throw new ValidationError('No data rows were found.', 'file');
    const incomplete = sheets.filter((sheet) => sheet.totalRows > 0 && sheet.missingRequired.length > 0);
    if (incomplete.length) throw new ValidationError('Required field mappings are incomplete.', 'mapping');
    const totalRows = sheets.reduce((sum, sheet) => sum + sheet.totalRows, 0);
    const validRows = sheets.reduce((sum, sheet) => sum + sheet.validRows, 0);
    const invalidRows = totalRows - validRows;
    if (validRows === 0) throw new ValidationError('There are no valid rows to import.', 'rows');
    return this.database.commitExcelImport({
      id: session.id,
      sourceName: session.sourceName,
      sourceHash: session.sourceHash,
      sheets,
      replaceMaster: session.sheets.some(sheet => sheet.master),
      totalRows,
      validRows,
      invalidRows,
      metadata: { worksheets: sheets.map(({ name, totalRows, validRows, invalidRows, headerRow, fields, mapping }) =>
        ({ name, totalRows, validRows, invalidRows, headerRow, fields, mapping })) }
    });
  }

  getSession(sessionId) {
    if (typeof sessionId !== 'string') throw new ValidationError('Invalid import session.', 'sessionId');
    const session = this.sessions.get(sessionId);
    if (!session) throw new ValidationError('Import session expired or was not found.', 'sessionId');
    return session;
  }

  getPreviewBytes(id) {
    return this.getSession(id).previewBytes;
  }

  publicSession(session) {
    const fingerprints = new Map();
    const sheets = session.sheets.map((sheet) => summarizeSheet(sheet, fingerprints)).map(({ rows, ...summary }) => summary);
    const active = this.database.getActiveMaster();
    return {
      replacing: active ? { rows: active.valid_rows, fields: active.metadata.worksheets.reduce((sum, sheet) => sum + sheet.fields.length, 0) } : null,
      sessionId: session.id,
      fileName: session.sourceName,
      duplicateFile: Boolean(session.existingBatch),
      fields: FIELD_DEFINITIONS.map(({ synonyms, ...field }) => field),
      sheets,
      totals: {
        rows: sheets.reduce((sum, sheet) => sum + sheet.totalRows, 0),
        valid: sheets.reduce((sum, sheet) => sum + sheet.validRows, 0),
        invalid: sheets.reduce((sum, sheet) => sum + sheet.invalidRows, 0),
        duplicates: sheets.reduce((sum, sheet) => sum + sheet.duplicateRows, 0)
      }
    };
  }
}

module.exports = {
  ExcelImportService,
  MAX_FILE_BYTES,
  MAX_ROWS,
  autoMapHeaders,
  findHeaderRow,
  normalizeDate,
  normalizeQuantity,
  validateMapping
};
