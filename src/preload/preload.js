const { contextBridge, ipcRenderer } = require('electron');

const channels = Object.freeze({
  health: 'database:health',
  listBatches: 'batches:list',
  createBatch: 'batches:create',
  deleteBatch: 'batches:delete',
  listItems: 'items:list',
  createItem: 'items:create',
  updateItem: 'items:update',
  updateDynamicField: 'items:update-dynamic-field',
  deleteItem: 'items:delete',
  itemDetail: 'items:detail',
  deleteItems: 'items:delete-many',
  assignCustomers: 'items:assign-customers',
  getSelectedItems: 'items:selected',
  prepareNote: 'notes:prepare', exportNote: 'notes:export', noteHistory: 'notes:history', reexportNote: 'notes:re-export', noteParties: 'notes:parties',
  prepareLabels: 'labels:prepare', exportLabels: 'labels:export', labelHistory: 'labels:history', reexportLabels: 'labels:re-export',
  listCompanies:'companies:list',saveCompany:'companies:save',deactivateCompany:'companies:deactivate',listTemplates:'templates:list',getTemplate:'templates:get',importTemplate:'templates:import-select',saveTemplateImport:'templates:import-save',saveTemplateMapping:'templates:mapping-save',setTemplateActive:'templates:set-active',setDefaultTemplate:'templates:set-default',restoreTemplateVersion:'templates:restore-version',
  getSetting: 'settings:get',
  setSetting: 'settings:set',
  exportDatabase: 'database:export',
  importDatabase: 'database:import',
  masterFields: 'master:current', recyclePlan: 'recycle:plan', emptyRecycle: 'recycle:empty', restorePartner: 'recycle:restore-partner',
  databaseStats:'database:stats',databaseIntegrity:'database:integrity',listDeletedItems:'items:deleted-list',restoreItems:'items:restore',listSettings:'settings:list',selectDirectory:'settings:select-directory',about:'app:about',
  businessParameters: 'templates:business-parameters',
  excelPreview: 'excel:preview',
  excelOpenPreview: 'excel:open-preview',
  businessImportAnalyze: 'excel:business-import-analyze',
  businessImportMatch: 'excel:business-import-match',
  businessImportConfirm: 'excel:business-import-confirm',
  excelSelect: 'excel:select',
  excelExportMaster: 'excel:export-master',
  excelUpdateMapping: 'excel:update-mapping',
  excelSaveMapping: 'excel:save-mapping',
  excelConfirmImport: 'excel:confirm-import',
  excelHistory: 'excel:history',
  excelMappingRules: 'excel:mapping-rules'
});

async function invoke(channel, input) {
  const response = await ipcRenderer.invoke(channel, input);
  if (!response?.ok) {
    const error = new Error(response?.error?.message || '操作未能完成，请重试。');
    error.code = response?.error?.code || 'UNKNOWN_ERROR';
    error.field = response?.error?.field;
    throw error;
  }
  return response.data;
}

// Only named, reviewed operations are exposed. The renderer never receives
// ipcRenderer, filesystem access, arbitrary channel names, or database paths.
contextBridge.exposeInMainWorld('desktopApp', Object.freeze({
  updates: Object.freeze({
    action: (name,key,value)=>ipcRenderer.invoke('updates:action',name,key,value),
    subscribe: fn=>{ipcRenderer.on('updates:status',(_,state)=>fn(state));}
  }),
  platform: process.platform,
  database: Object.freeze({
    currentMaster: () => invoke(channels.masterFields),
    recyclePlan: () => invoke(channels.recyclePlan),
    emptyRecycle: fingerprint => invoke(channels.emptyRecycle, { fingerprint, confirmed: true }),
    restorePartner: id => invoke(channels.restorePartner, { id }),
    health: () => invoke(channels.health),
    stats:()=>invoke(channels.databaseStats), integrity:()=>invoke(channels.databaseIntegrity),
    exportBackup: () => invoke(channels.exportDatabase),
    importBackup: () => invoke(channels.importDatabase)
  }),
  batches: Object.freeze({
    list: (input) => invoke(channels.listBatches, input),
    create: (input) => invoke(channels.createBatch, input),
    delete: (id) => invoke(channels.deleteBatch, { id })
  }),
  items: Object.freeze({
    exportWorkbook: () => invoke(channels.excelExportMaster),
    updateDynamicField: input => invoke(channels.updateDynamicField, input),
    list: (input) => invoke(channels.listItems, input),
    create: (input) => invoke(channels.createItem, input),
    update: (id, changes) => invoke(channels.updateItem, { id, changes }),
    delete: (id) => invoke(channels.deleteItem, { id }),
    detail: (id) => invoke(channels.itemDetail, { id }),
    deleteMany: (ids) => invoke(channels.deleteItems, { ids }),
    assignCustomers: (ids, companyId) => invoke(channels.assignCustomers, { ids, companyId }),
    selected: (ids) => invoke(channels.getSelectedItems, { ids }),
    deleted:(input)=>invoke(channels.listDeletedItems,input), restore:(ids)=>invoke(channels.restoreItems,{ids})
  }),
  notes: Object.freeze({
    prepare: (input) => invoke(channels.prepareNote, input),
    export: (sessionId, suggestedName) => invoke(channels.exportNote, { sessionId, suggestedName }),
    history: (input) => invoke(channels.noteHistory, input),
    reExport: (id, suggestedName) => invoke(channels.reexportNote, { id, suggestedName }),
    parties: (kind) => invoke(channels.noteParties, { kind })
  }),
  labels: Object.freeze({
    prepare: (input) => invoke(channels.prepareLabels,input),
    export: (sessionId,suggestedName) => invoke(channels.exportLabels,{sessionId,suggestedName}),
    history: (input) => invoke(channels.labelHistory,input),
    reExport: (id,suggestedName) => invoke(channels.reexportLabels,{id,suggestedName})
  }),
  companies:Object.freeze({list:(input)=>invoke(channels.listCompanies,input),save:(input)=>invoke(channels.saveCompany,input),delete:(id)=>invoke(channels.deactivateCompany,{id}),restore:(id)=>invoke(channels.deactivateCompany,{id,restore:true})}),
  partners: Object.freeze({
    memory: partnerId => invoke('partners:memory', { partnerId }),
    changeMemory: input => invoke('partners:change-memory', input),
    list: input => invoke('partners:list', input),
    save: input => invoke('partners:save', input),
    delete: id => invoke('partners:delete', { id })
  }),
  templateManager:Object.freeze({list:(companyId,kind)=>invoke(channels.listTemplates,{companyId,kind}),get:(id)=>invoke(channels.getTemplate,{id}),importSelect:(kind)=>invoke(channels.importTemplate,{kind}),saveImport:(input)=>invoke(channels.saveTemplateImport,input),saveMapping:(input)=>invoke(channels.saveTemplateMapping,input),setActive:(id,active)=>invoke(channels.setTemplateActive,{id,active}),setDefault:(companyId,kind,templateId)=>invoke(channels.setDefaultTemplate,{companyId,kind,templateId}),restore:(templateId,versionId)=>invoke(channels.restoreTemplateVersion,{templateId,versionId})}),
  settings: Object.freeze({
    get: (key) => invoke(channels.getSetting, { key }),
    set: (key, value) => invoke(channels.setSetting, { key, value }),
    list:()=>invoke(channels.listSettings),selectDirectory:()=>invoke(channels.selectDirectory)
  }),
  app:Object.freeze({about:()=>invoke(channels.about)}),
  excel: Object.freeze({
    select: () => invoke(channels.excelSelect),
    businessParameters: (id, itemIds) => invoke(channels.businessParameters, { id, itemIds }),
    preview: (input) => invoke(channels.excelPreview, input),
    openPreview: () => invoke(channels.excelOpenPreview),
    analyzeBusiness: versionId => invoke(channels.businessImportAnalyze, { versionId }),
    chooseBusinessVersion: (id, versionId) => invoke(channels.businessImportMatch, { id, versionId }),
    confirmBusiness: (id, acknowledge) => invoke(channels.businessImportConfirm, { id, acknowledge }),
    updateMapping: (sessionId, sheetName, mapping) => invoke(channels.excelUpdateMapping, { sessionId, sheetName, mapping }),
    saveMapping: (sessionId, sheetName, name) => invoke(channels.excelSaveMapping, { sessionId, sheetName, name }),
    confirmImport: (sessionId, allowRepeat = false, companyId = null) => invoke(channels.excelConfirmImport, { sessionId, allowRepeat, companyId }),
    history: (input) => invoke(channels.excelHistory, input),
    mappingRules: () => invoke(channels.excelMappingRules)
  })
}));

