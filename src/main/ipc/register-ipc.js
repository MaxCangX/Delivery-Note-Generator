'use strict';

const { getCustomerProfile } = require('../template/customer-profiles');
const { previewWorkbook, readPreviewFile } = require('../excel/preview-service');
const { BusinessImportService } = require('../excel/business-import');
const { randomUUID } = require('node:crypto');

const path = require('node:path');
const { t } = require('../../shared/zh-CN');
const { localizeError } = require('./localize-error');
const channels = require('./channels');
const { ValidationError } = require('../../shared/contracts');

function safeId(value, field = 'id') {
  if (typeof value !== 'string' || !/^[a-zA-Z0-9][a-zA-Z0-9_-]{0,99}$/.test(value)) {
    throw new ValidationError(`${field} has an invalid format`, field);
  }
  return value;
}

function serializeError(error) {
  if (error instanceof ValidationError || error?.code === 'VALIDATION_ERROR') {
    return { code: error.code, message: localizeError(error), field: error.field };
  }
  if (error && typeof error.message === 'string' && error.message.includes('UNIQUE constraint failed')) {
    return { code: 'CONFLICT', message: t('conflict') };
  }
  if (error?.code === 'DUPLICATE_IMPORT') {
    return { code: 'DUPLICATE_IMPORT', message: t('duplicateImport') };
  }
  console.error('IPC operation failed:', error);
  const code = /^QR_(CONTENT_TOO_LONG|ENCODING_FAILED|VERIFICATION_FAILED)$/.test(error?.code) ? error.code : 'INTERNAL_ERROR';
  return { code, message: localizeError(error) };
}

function registerIpcHandlers({ ipcMain, gate={active:0}, dialog, database, excelImporter, deliveryNoteService, labelService, templateService, appInfo={}, getMainWindow }) {
  if (!ipcMain || !dialog || !database || typeof getMainWindow !== 'function') {
    throw new TypeError('IPC dependencies are required');
  }

  const registered = [];
  const defaultDirectory=()=>database.getSetting('defaultSaveDirectory')?.value||path.dirname(database.databasePath);
  const handle = (channel, operation) => {
    ipcMain.handle(channel, async (event, input) => {
      const senderUrl = event.senderFrame?.url || event.sender?.getURL?.() || '';
      if (!senderUrl.startsWith('file://')) return { ok: false, error: { code: 'FORBIDDEN', message: t('forbidden') } };
      try {
        if (gate.locked) return {ok:false,error:{code:"BUSY",message:"正在准备安装"}};
        gate.active++;
        try { return { ok: true, data: await operation(input) }; }
        finally { gate.active--; }
      } catch (error) {
        return { ok: false, error: serializeError(error) };
      }
    });
    registered.push(channel);
  };

  const recycle = require('../database/recycle-bin');
  const { applyCurrentSources } = require('../database/current-master');
  const clearSessions = () => {
    for (const service of [templateService, deliveryNoteService, labelService]) service?.sessions?.clear();
    businessImport.sessions.clear();
  };
  handle(channels.MASTER_FIELDS, () => database.currentMaster());
  handle(channels.RECYCLE_PLAN, () => recycle.inspect(database));
  handle(channels.EMPTY_RECYCLE, input => recycle.empty(database, input));
  handle(channels.RESTORE_PARTNER, input => recycle.restorePartner(database, safeId(input?.id)));
  handle(channels.HEALTH, () => database.getHealth());
  handle(channels.LIST_BATCHES, (input) => database.listImportBatches(input));
  handle(channels.CREATE_BATCH, (input) => database.createImportBatch(input));
  handle(channels.DELETE_BATCH, (input) => database.deleteImportBatch(safeId(input?.id)));
  handle(channels.LIST_ITEMS, (input) => excelImporter?.listItems ? excelImporter.listItems(input) : database.listDeliveryItems(input));
  handle(channels.EXCEL_EXPORT_MASTER, async () => {
    const selected = await dialog.showSaveDialog(getMainWindow(), {
      title: '导出总表数据', defaultPath: path.join(defaultDirectory(), '总表数据.xlsx'),
      filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
    });
    if (selected.canceled || !selected.filePath) return { canceled: true };
    return { canceled: false, ...(await excelImporter.exportWorkbook(selected.filePath)) };
  });
  handle(channels.CREATE_ITEM, (input) => database.createDeliveryItem(input));
  handle(channels.UPDATE_ITEM, (input) => database.updateDeliveryItem(safeId(input?.id), input?.changes));
  handle(channels.UPDATE_DYNAMIC_FIELD, input => database.updateDynamicField(input));
  handle(channels.DELETE_ITEM, (input) => database.deleteDeliveryItem(safeId(input?.id)));
  handle(channels.ITEM_DETAIL, (input) => database.getDeliveryItemDetail(safeId(input?.id)));
  handle(channels.DELETE_ITEMS, (input) => database.softDeleteDeliveryItems(input));
  handle(channels.ASSIGN_CUSTOMERS, input => database.assignCustomers({ ids: input?.ids, companyId: input?.companyId ? safeId(input.companyId, 'companyId') : null }));
  handle(channels.GET_SELECTED_ITEMS, (input) => database.getDeliveryItemsByIds(input));
  const prepareWithTemplate = (kind, service, input) => {
    const version = require('../template/generation-template').requireGenerationTemplate(database, input, kind);
    const selections = input.partners;
    const partnerSnapshots = selections && Object.fromEntries(['sender', 'recipient'].map(role => {
      const selected = selections[role];
      return [role, selected && partners.snapshot(database, selected.id, role, selected.addressId, selected.contactId)];
    }));
    if (partnerSnapshots?.recipient && partnerSnapshots.recipient.id !== database.getCompany(input.companyId)?.recipient_partner_id) {
      throw new ValidationError('收货单位与模板归属不符。', 'recipient');
    }
    return service.prepare({ ...input, templateId: null, templateVersionId: version.id, partnerSnapshots });
  };
  handle(channels.PREPARE_NOTE, input => prepareWithTemplate('delivery_note', deliveryNoteService, input));
  handle(channels.EXPORT_NOTE, async (input) => {
    const sessionId = safeId(input?.sessionId, 'sessionId');
    const selected = await dialog.showSaveDialog(getMainWindow(), { title: '保存送货单', defaultPath: path.join(defaultDirectory(),`${input?.suggestedName || '送货单'}.xlsx`), filters: [{ name: t('excelWorkbook'), extensions: ['xlsx'] }] });
    if (selected.canceled || !selected.filePath) return { canceled: true };
    return { canceled: false, ...(await deliveryNoteService.export(sessionId, selected.filePath)) };
  });
  handle(channels.NOTE_HISTORY, (input) => database.listDeliveryNoteHistory(input));
  handle(channels.NOTE_PARTIES, (input) => database.listDeliveryParties(input?.kind));
  handle(channels.REEXPORT_NOTE, async (input) => {
    const noteId = safeId(input?.id);
    const selected = await dialog.showSaveDialog(getMainWindow(), { title: '重新导出送货单', defaultPath: path.join(defaultDirectory(),`${input?.suggestedName || '送货单'}.xlsx`), filters: [{ name: t('excelWorkbook'), extensions: ['xlsx'] }] });
    if (selected.canceled || !selected.filePath) return { canceled: true };
    return { canceled: false, ...(await deliveryNoteService.reExport(noteId, selected.filePath)) };
  });
  handle(channels.PREPARE_LABELS, input => prepareWithTemplate('label', labelService, input));
  handle(channels.EXPORT_LABELS, async (input) => {
    const sessionId=safeId(input?.sessionId,'sessionId');const selected=await dialog.showSaveDialog(getMainWindow(),{title:'保存标签',defaultPath:path.join(defaultDirectory(),`${input?.suggestedName||'标签'}.xlsx`),filters:[{name:t('excelWorkbook'),extensions:['xlsx']}]});
    if(selected.canceled||!selected.filePath)return{canceled:true};return{canceled:false,...(await labelService.export(sessionId,selected.filePath))};
  });
  handle(channels.LABEL_HISTORY, (input) => database.listLabelHistory(input));
  handle(channels.REEXPORT_LABELS, async (input) => {
    const id=safeId(input?.id);const selected=await dialog.showSaveDialog(getMainWindow(),{title:'重新导出标签',defaultPath:path.join(defaultDirectory(),`${input?.suggestedName||'标签'}.xlsx`),filters:[{name:t('excelWorkbook'),extensions:['xlsx']}]});
    if(selected.canceled||!selected.filePath)return{canceled:true};return{canceled:false,...(await labelService.reExport(id,selected.filePath))};
  });
  handle(channels.LIST_COMPANIES,(input)=>database.listCompanies(input));
  const partners = require('../database/partner-store');
  const memory = require('../database/delivery-memory');
  handle(channels.LIST_MEMORY, input => memory.list(database, safeId(input?.partnerId)));
  handle(channels.CHANGE_MEMORY, input => memory.change(database, { ...input, partnerId: safeId(input?.partnerId) }));
  handle(channels.LIST_PARTNERS, input => partners.list(database, input));
  handle(channels.SAVE_PARTNER, input => partners.save(database, input));
  handle(channels.DELETE_PARTNER, input => partners.remove(database, safeId(input?.id)));
  handle(channels.SAVE_COMPANY,(input)=>database.saveCompany(input));
  handle(channels.DEACTIVATE_COMPANY,(input)=>database.setCompanyDeleted(safeId(input?.id), input?.restore !== true));
  handle(channels.LIST_TEMPLATES,(input)=>database.listTemplates(safeId(input?.companyId,'companyId'),input?.kind));
  handle(channels.GET_TEMPLATE, input => {
    const template = database.getTemplate(safeId(input?.id));
    for (const version of template?.versions || []) {
      if (version.id === template.current_version_id) Object.assign(version, applyCurrentSources(database, version));
      if (!version.mapping.profile || version.analysis?.profileFields) continue;
      const profile = getCustomerProfile(version.mapping.profile, template.kind);
      version.analysis = { ...version.analysis, profileFields: [...new Set(profile.columns || Object.values(profile.cells || {}))] };
    }
    return template;
  });
  handle(channels.IMPORT_TEMPLATE,async(input)=>{const kind=input?.kind;if(!['delivery_note','label'].includes(kind))throw new ValidationError('kind is invalid','kind');const selected=await dialog.showOpenDialog(getMainWindow(),{title:'导入 Excel 模板',properties:['openFile'],filters:[{name:'Excel 模板',extensions:['xlsx']}]});if(selected.canceled||selected.filePaths.length!==1)return{canceled:true};return{canceled:false,analysis:await templateService.analyzeFile(selected.filePaths[0],kind)}});
  handle(channels.SAVE_TEMPLATE_IMPORT,(input)=>templateService.saveImport(input));
  handle(channels.SAVE_TEMPLATE_MAPPING,(input)=>templateService.saveMapping(input));
  handle(channels.SET_TEMPLATE_ACTIVE,(input)=>database.setTemplateActive(safeId(input?.id),Boolean(input?.active)));
  handle(channels.SET_DEFAULT_TEMPLATE,(input)=>database.setDefaultTemplate(safeId(input?.companyId,'companyId'),input?.kind,safeId(input?.templateId,'templateId')));
  handle(channels.RESTORE_TEMPLATE_VERSION,(input)=>database.restoreTemplateVersion(safeId(input?.templateId,'templateId'),safeId(input?.versionId,'versionId')));
  handle(channels.GET_SETTING, (input) => database.getSetting(safeId(input?.key, 'key')));
  handle(channels.SET_SETTING, input => {
    if (input?.key === 'internal.activeMaster') throw new ValidationError('请通过导入更换总表。', 'key');
    return database.setSetting(input);
  });
  handle(channels.LIST_SETTINGS,()=>database.listSettings());
  handle(channels.DATABASE_STATS,()=>database.getDatabaseStats());
  handle(channels.DATABASE_INTEGRITY,()=>database.getHealth());
  handle(channels.LIST_DELETED_ITEMS,(input)=>database.listDeletedDeliveryItems(input));
  handle(channels.RESTORE_ITEMS,(input)=>database.restoreDeliveryItems(input));
  handle(channels.SELECT_DIRECTORY,async()=>{const selected=await dialog.showOpenDialog(getMainWindow(),{title:'选择默认保存目录',properties:['openDirectory','createDirectory']});return selected.canceled||selected.filePaths.length!==1?{canceled:true}:{canceled:false,path:selected.filePaths[0]}});
  handle(channels.ABOUT,()=>({...appInfo,schemaVersion:database.getHealth().schemaVersion}));

  handle(channels.EXCEL_SELECT, async () => {
    const selected = await dialog.showOpenDialog(getMainWindow(), {
      title: t('selectWorkbook'),
      properties: ['openFile'],
      buttonLabel: t('continue'),
      filters: [{ name: t('excelWorkbook'), extensions: ['xlsx', 'xls'] }]
    });
    if (selected.canceled || selected.filePaths.length !== 1) return { canceled: true };
    return { canceled: false, analysis: await excelImporter.analyzeFile(selected.filePaths[0]) };
  });
  handle(channels.EXCEL_UPDATE_MAPPING, (input) => excelImporter.updateMapping(
    safeId(input?.sessionId, 'sessionId'),
    typeof input?.sheetName === 'string' ? input.sheetName : '',
    input?.mapping
  ));
  handle(channels.EXCEL_SAVE_MAPPING, (input) => excelImporter.saveMappingRule(
    safeId(input?.sessionId, 'sessionId'),
    typeof input?.sheetName === 'string' ? input.sheetName : '',
    input?.name
  ));
  handle(channels.BUSINESS_PARAMETERS, async input => {
    const version = database.generationVersion(safeId(input?.id));
    if (!version) throw new ValidationError('模板版本不可用。', 'templateVersionId');
    const mapping = version.mapping;
    const records = database.getDeliveryItemsByIds({ ids: input?.itemIds });
    if (!mapping.profile) return { matched: 0, missing: [] };
    const { businessValues } = require('../template/customer-profiles');
    const profile = getCustomerProfile(mapping.profile);
    const ExcelJS = require('exceljs');
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(version.workbook_blob);
    const sheet = workbook.getWorksheet(mapping.sheetName);
    const labelFields = profile.cells ? require('../template/label-fields').labelCells(sheet, mapping) : [];
    const resolved = records.map(record => businessValues(mapping, null, { ...record, itemId: record.id }, false));
    const names = Object.fromEntries(labelFields.map(({ key, name }) => [key, name]));
    const keys = new Set([...Object.keys(profile.parameters || {}), ...Object.keys(names), ...profile.columns || [], ...mapping.required || []]);
    const missing = [];
    let matched = 0;
    for (const key of keys) {
      const cell = labelFields.find(field => field.key === key)?.cell;
      const binding = mapping.bindings?.[key];
      if (binding && ['sender', 'recipient', 'system', 'sum', 'original'].includes(binding.type)) continue;
      const required = binding?.required ?? (mapping.required || []).includes(key);
      const products = records.filter((_, index) => {
        const value = binding ? resolved[index][key] : resolved[index][key] ?? cell?.value;
        return value == null || value === '';
      }).map(({ id, metadata }) => ({ id, serial: metadata?.productSerial?.display ?? metadata?.productSerial?.value ?? '' }));
      if (products.length < records.length || ['companyName','senderName'].includes(key) && !required) matched++;
      if (products.length && !['companyName'].includes(key)) missing.push({
        key, name: names[key] || profile.parameters?.[key] || require('../../shared/zh-CN').field(key) || '模板字段',
        required, products, source: database.currentMaster().fields.find(f => 'import:' + f.key === (binding?.field || mapping.sources?.[key]))?.displayName ||
          ({ constant: '固定值', manual: '手动补充', master: '总表字段' })[binding?.type] || '总表及模板',
        allowManual: !binding || binding.type === 'manual'
      });
    }
    return { matched, missing };
  });
  let openedWorkbook;
  const businessImport = new BusinessImportService(database);
  handle(channels.BUSINESS_IMPORT_ANALYZE, async input => {
    const versionId = input?.versionId == null ? null : safeId(input.versionId, 'versionId');
    const selected = await dialog.showOpenDialog(getMainWindow(), {
      title: '选择已填写的送货单或标签', properties: ['openFile'],
      filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
    });
    if (selected.canceled || selected.filePaths.length !== 1) return { canceled: true };
    const result = versionId ? await businessImport.analyze(selected.filePaths[0], versionId) : await businessImport.identify(selected.filePaths[0]);
    return { canceled: false, ...result };
  });
  handle(channels.BUSINESS_IMPORT_MATCH, input => businessImport.match(safeId(input?.id), safeId(input?.versionId, 'versionId')));
  handle(channels.BUSINESS_IMPORT_CONFIRM, input => businessImport.confirm(safeId(input?.id), input?.acknowledge));
  handle(channels.EXCEL_OPEN_PREVIEW, async () => {
    const selected = await dialog.showOpenDialog(getMainWindow(), {
      title: '打开 Excel 工作簿（只读）', properties: ['openFile'],
      filters: [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]
    });
    if (selected.canceled || selected.filePaths.length !== 1) return { canceled: true };
    const bytes = await readPreviewFile(selected.filePaths[0]);
    openedWorkbook = { id: randomUUID(), bytes };
    return { canceled: false, id: openedWorkbook.id };
  });
  handle(channels.EXCEL_PREVIEW, async input => {
    const id = safeId(input?.id);
    let source, mapping;
    switch (input.kind) {
      case 'local-file': source = openedWorkbook?.id === id ? openedWorkbook.bytes : null; break;
      case 'import': source = await excelImporter.getPreviewBytes(id); break;
      case 'template-import': source = templateService.sessions.get(id)?.buffer; break;
      case 'template': {
        const version = database.getTemplateVersion(id);
        source = version?.workbook_blob;
        mapping = version?.mapping;
        break;
      }
      case 'note': source = await deliveryNoteService.getWorkbook(id); break;
      case 'label': source = await labelService.getWorkbook(id); break;
      case 'note-history': source = database.getGeneratedWorkbook('note', id) || database.getDeliveryNoteHistoryItem(id)?.output_path; break;
      case 'label-history': source = database.getGeneratedWorkbook('label', id) || database.getLabelBatch(id)?.output_path; break;
      case 'note-rebuilt': source = await deliveryNoteService.rebuildWorkbook(id); break;
      case 'label-rebuilt': source = await labelService.rebuildWorkbook(id); break;
      default: throw new ValidationError('无效的工作簿来源。', 'kind');
    }
    const result = await previewWorkbook(source, input);
    if (mapping && result.sheets[input.sheet || 0] === mapping.sheetName) {
      const profile = mapping.profile ? getCustomerProfile(mapping.profile) : null;
      result.mapped = Array.isArray(profile?.columns)
        ? profile.columns.flatMap((_, column) => (profile.id === 'layoutC-delivery' ? [3,31] : [3,4]).map(row => String.fromCharCode(65+column)+row))
        : profile ? Object.keys(profile.cells) : [...Object.values(mapping.label?.cells || {}), ...Object.values(mapping.cells || {})];
    }
    return result;
  });
  handle(channels.EXCEL_CONFIRM_IMPORT, async input => {
    const result = await excelImporter.confirmImport(safeId(input?.sessionId, 'sessionId'), { allowRepeat: input?.allowRepeat === true, companyId: input?.companyId ? safeId(input.companyId, 'companyId') : null });
    clearSessions();
    return result;
  });
  handle(channels.EXCEL_HISTORY, (input) => database.listImportBatches(input));
  handle(channels.EXCEL_MAPPING_RULES, () => database.listMappingRules());

  handle(channels.EXPORT_DATABASE, async () => {
    const defaultPath = path.join(defaultDirectory(), `delivery-note-backup-${new Date().toISOString().slice(0, 10)}.sqlite`);
    const result = await dialog.showSaveDialog(getMainWindow(), {
      title: t('backup'),
      defaultPath,
      filters: [{ name: t('databaseFile'), extensions: ['sqlite'] }]
    });
    if (result.canceled || !result.filePath) return { canceled: true };
    return { canceled: false, ...(await database.exportDatabase(result.filePath)) };
  });

  handle(channels.IMPORT_DATABASE, async () => {
    const selected = await dialog.showOpenDialog(getMainWindow(), {
      title: t('restore'),
      properties: ['openFile'],
      filters: [{ name: t('databaseFile'), extensions: ['sqlite', 'db', 'sqlite3'] }]
    });
    if (selected.canceled || selected.filePaths.length !== 1) return { canceled: true };
    const confirmation = await dialog.showMessageBox(getMainWindow(), {
      type: 'warning',
      buttons: [t('cancel'), t('restore')],
      defaultId: 0,
      cancelId: 0,
      title: t('replaceDatabase'),
      message: t('replaceWarning'),
      detail: t('replaceDetail')
    });
    if (confirmation.response !== 1) return { canceled: true };
    const restore = () => database.importDatabase(selected.filePaths[0]);
    const result = await (excelImporter?.whileDatabaseRestores ? excelImporter.whileDatabaseRestores(restore) : restore());
    clearSessions();
    return { canceled: false, ...result };
  });

  return () => {
    for (const channel of registered) ipcMain.removeHandler(channel);
  };
}

module.exports = { registerIpcHandlers, serializeError };
