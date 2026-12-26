'use strict';

const assert = require('node:assert/strict');
const { describe, test } = require('node:test');
const channels = require('../src/main/ipc/channels');
const { registerIpcHandlers } = require('../src/main/ipc/register-ipc');

function createHarness(database = {}, overrides = {}) {
  const handlers = new Map();
  const ipcMain = {
    handle(channel, handler) { handlers.set(channel, handler); },
    removeHandler(channel) { handlers.delete(channel); }
  };
  const dialog = overrides.dialog || {
    showSaveDialog: async () => ({ canceled: true }),
    showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
    showMessageBox: async () => ({ response: 0 })
  };
  const unregister = registerIpcHandlers({
    ipcMain,
    dialog,
    database,
    excelImporter: overrides.excelImporter,
    getMainWindow: () => null
  });
  const invoke = (channel, input, url = 'file:///app/index.html') => handlers.get(channel)({ senderFrame: { url } }, input);
  return { handlers, invoke, unregister };
}

describe('IPC boundary', () => {
  test('registers only the reviewed channel allowlist and unregisters cleanly', () => {
    const database = new Proxy({ databasePath: 'test.sqlite' }, { get: (target, key) => target[key] || (() => null) });
    const harness = createHarness(database);
    assert.deepEqual([...harness.handlers.keys()].sort(), Object.values(channels).sort());
    harness.unregister();
    assert.equal(harness.handlers.size, 0);
  });

  test('rejects calls from a remote renderer', async () => {
    let called = false;
    const harness = createHarness({
      databasePath: 'test.sqlite',
      getHealth() { called = true; return { ok: true }; }
    });
    const response = await harness.invoke(channels.HEALTH, undefined, 'https://attacker.example/');
    assert.deepEqual(response, { ok: false, error: { code: 'FORBIDDEN', message: '此窗口无权执行该操作。' } });
    assert.equal(called, false);
  });

  test('validates identifiers before a destructive operation', async () => {
    let called = false;
    const harness = createHarness({
      databasePath: 'test.sqlite',
      deleteDeliveryItem() { called = true; }
    });
    const response = await harness.invoke(channels.DELETE_ITEM, { id: '../unsafe' });
    assert.equal(response.ok, false);
    assert.equal(response.error.code, 'VALIDATION_ERROR');
    assert.equal(called, false);
  });

  test('returns structured success and hides unexpected error details', async () => {
    const success = createHarness({ databasePath: 'test.sqlite', getHealth: () => ({ ok: true, schemaVersion: 1 }) });
    assert.deepEqual(await success.invoke(channels.HEALTH), { ok: true, data: { ok: true, schemaVersion: 1 } });

    const failure = createHarness({ databasePath: 'test.sqlite', getHealth: () => { throw new Error('secret path'); } });
    assert.deepEqual(await failure.invoke(channels.HEALTH), {
      ok: false,
      error: { code: 'INTERNAL_ERROR', message: '操作未能完成。请重试，或查看诊断日志。' }
    });
  });

  test('Excel file access uses only the path returned by the native dialog', async () => {
    let analyzedPath = null;
    const dialog = {
      showOpenDialog: async (_window, options) => {
      assert.equal(options.title, '选择 Excel 工作簿');
      assert.equal(options.filters[0].name, 'Excel 工作簿');
      assert.equal(options.buttonLabel, '继续');
      return { canceled: false, filePaths: ['C:\\approved\\orders.xlsx'] };
    },
      showSaveDialog: async () => ({ canceled: true }),
      showMessageBox: async () => ({ response: 0 })
    };
    const excelImporter = { analyzeFile(filePath) { analyzedPath = filePath; return { fileName: 'orders.xlsx' }; } };
    const harness = createHarness({ databasePath: 'test.sqlite' }, { dialog, excelImporter });
    const response = await harness.invoke(channels.EXCEL_SELECT, { filePath: 'C:\\untrusted\\secret.xlsx' });
    assert.equal(response.ok, true);
    assert.equal(analyzedPath, 'C:\\approved\\orders.xlsx');
  });

  test('delivery note export uses only the native save-dialog path', async () => {
    let exportedPath = null;
    const dialog = {
      showOpenDialog: async () => ({ canceled: true, filePaths: [] }),
      showSaveDialog: async () => ({ canceled: false, filePath: 'C:\\approved\\note.xlsx' }),
      showMessageBox: async () => ({ response: 0 })
    };
    const deliveryNoteService = { export: async (_session, target) => { exportedPath = target; return { path: target }; } };
    const handlers = new Map(); const ipcMain = { handle: (c,h) => handlers.set(c,h), removeHandler: () => {} };
    registerIpcHandlers({ ipcMain, dialog, database: new Proxy({ databasePath: 'x' }, { get:(t,k)=>t[k]||(()=>null) }),
      excelImporter: {}, deliveryNoteService, getMainWindow:()=>null });
    const response = await handlers.get(channels.EXPORT_NOTE)({ senderFrame:{ url:'file:///app/index.html' } }, { sessionId:'safe-session', targetPath:'C:\\attacker\\bad.xlsx' });
    assert.equal(response.ok,true); assert.equal(exportedPath,'C:\\approved\\note.xlsx');
  });

  test('label export uses only the native save-dialog path', async () => {
    let exportedPath=null;const dialog={showOpenDialog:async()=>({canceled:true,filePaths:[]}),showSaveDialog:async()=>({canceled:false,filePath:'C:\\approved\\labels.xlsx'}),showMessageBox:async()=>({response:0})};
    const labelService={export:async(_session,target)=>{exportedPath=target;return{path:target}}};const handlers=new Map();const ipcMain={handle:(c,h)=>handlers.set(c,h),removeHandler:()=>{}};
    registerIpcHandlers({ipcMain,dialog,database:new Proxy({databasePath:'x'},{get:(t,k)=>t[k]||(()=>null)}),excelImporter:{},deliveryNoteService:{},labelService,getMainWindow:()=>null});
    const response=await handlers.get(channels.EXPORT_LABELS)({senderFrame:{url:'file:///app/index.html'}},{sessionId:'safe-session',targetPath:'C:\\attacker\\bad.xlsx'});assert.equal(response.ok,true);assert.equal(exportedPath,'C:\\approved\\labels.xlsx');
  });

  test('template import analyzes only the native open-dialog path', async () => {
    let analyzed=null;const dialog={showOpenDialog:async()=>({canceled:false,filePaths:['C:\\approved\\template.xlsx']}),showSaveDialog:async()=>({canceled:true}),showMessageBox:async()=>({response:0})};const templateService={analyzeFile:async(file,kind)=>{analyzed={file,kind};return{sessionId:'session'}}},handlers=new Map(),ipcMain={handle:(c,h)=>handlers.set(c,h),removeHandler:()=>{}};
    registerIpcHandlers({ipcMain,dialog,database:new Proxy({databasePath:'x'},{get:(t,k)=>t[k]||(()=>null)}),excelImporter:{},deliveryNoteService:{},labelService:{},templateService,getMainWindow:()=>null});const response=await handlers.get(channels.IMPORT_TEMPLATE)({senderFrame:{url:'file:///app/index.html'}},{kind:'delivery_note',filePath:'C:\\attacker\\bad.xlsx'});assert.equal(response.ok,true);assert.deepEqual(analyzed,{file:'C:\\approved\\template.xlsx',kind:'delivery_note'});
  });

  test('database restore requires explicit native confirmation', async () => {
    let imported=false;
    const dialog={showOpenDialog:async()=>({canceled:false,filePaths:['C:\\approved\\backup.sqlite']}),showSaveDialog:async()=>({canceled:true}),showMessageBox:async()=>({response:0})};
    const database=new Proxy({databasePath:'C:\\data\\active.sqlite',inspectDatabaseFile:()=>({schemaVersion:7,integrity:'ok'}),importDatabase:async()=>{imported=true;}},{get:(t,k)=>t[k]||(()=>null)});
    const harness=createHarness(database,{dialog}); const response=await harness.invoke(channels.IMPORT_DATABASE);
    assert.equal(response.ok,true); assert.equal(response.data.canceled,true); assert.equal(imported,false);
  });

  test('configured default directory is applied to controlled save dialogs', async () => {
    let options;
    const dialog={showOpenDialog:async()=>({canceled:true,filePaths:[]}),showSaveDialog:async(_window,o)=>{options=o;return{canceled:true}},showMessageBox:async()=>({response:0})};
    const database=new Proxy({databasePath:'C:\\data\\active.sqlite',getSetting:(key)=>key==='defaultSaveDirectory'?{value:'D:\\Exports'}:null},{get:(t,k)=>t[k]||(()=>null)});
    const harness=createHarness(database,{dialog}); await harness.invoke(channels.EXPORT_DATABASE);
    assert.match(options.defaultPath,/^D:\\Exports\\delivery-note-backup-\d{4}-\d{2}-\d{2}\.sqlite$/);
  });
});
