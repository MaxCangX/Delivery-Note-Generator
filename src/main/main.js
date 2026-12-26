const { app, BrowserWindow, dialog, ipcMain, nativeTheme } = require('electron');
const path = require('node:path');
const { DatabaseService } = require('./database/database-service');
const { registerIpcHandlers } = require('./ipc/register-ipc');
const { ImportClient } = require('./excel/import-client');
const { DeliveryNoteService } = require('./delivery-note/delivery-note-service');
const { LabelService } = require('./label/label-service');
const { TemplateService } = require('./template/template-service');

const { locale, t } = require('../shared/zh-CN');
const { buildCommit } = require('../../package.json');

const APP_NAME = '标签与送货单生成器';
const gate={active:0,locked:false};
let mainWindow = null;
let database = null;
let unregisterIpc = null;
let excelImporter = null;
let deliveryNoteService = null;
let labelService = null;
let templateService = null;

function createMainWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    minWidth: 760,
    minHeight: 440,
    title: APP_NAME,
    icon: path.join(__dirname, '..', '..', 'assets', 'app-icon.ico'),
    backgroundColor: '#F5F7FB',
    show: false,
    webPreferences: {
      ...(process.env.DELIVERY_UI_OFFSCREEN === '1' && !app.isPackaged ? { offscreen: true } : {}),
      preload: path.join(__dirname, '..', 'preload', 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });

  mainWindow.on('close',event=>{if(gate.locked) event.preventDefault();});
  mainWindow.removeMenu();
  mainWindow.loadFile(path.join(__dirname, '..', 'renderer', 'index.html'));
  mainWindow.once('ready-to-show', () => mainWindow.show());
  mainWindow.once('closed', () => { mainWindow = null; });

  // Prevent untrusted content from opening new Electron windows.
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (event) => event.preventDefault());
}

app.setName(APP_NAME);
app.commandLine.appendSwitch('lang', locale);
nativeTheme.themeSource = 'light';
app.setAppUserModelId('com.smartdelivery.notelabelgenerator');

// Development and installed builds must never share a business database.
const legacyProfile = 'Smart Delivery Note & Label Generator';
app.setPath('userData', path.join(app.getPath('appData'),
  app.isPackaged ? legacyProfile : `${legacyProfile} Development`));

app.whenReady().then(() => {
  if (app.isPackaged && !app.requestSingleInstanceLock()) return app.quit();
  database = new DatabaseService(path.join(app.getPath('userData'), 'data', 'delivery-notes.sqlite'));
  database.open();
  excelImporter = new ImportClient(database.databasePath);
  deliveryNoteService = new DeliveryNoteService(database);
  labelService = new LabelService(database);
  templateService = new TemplateService(database);
  unregisterIpc = registerIpcHandlers({
    ipcMain, gate,
    dialog,
    database,
    excelImporter,
    deliveryNoteService,
    labelService,
    templateService,
    appInfo:{name:APP_NAME,version:app.getVersion(),buildCommit,electron:process.versions.electron,node:process.versions.node,license:'MIT'},
    getMainWindow: () => mainWindow
  });
  require('./update/controller').registerUpdates({app,ipcMain,dialog,database,excelImporter,gate,window:()=>mainWindow});
  createMainWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createMainWindow();
    }
  });
}).catch((error) => {
  console.error('Application initialization failed:', error);
  dialog.showErrorBox(APP_NAME, t('startupFailure'));
  app.quit();
});

app.on('before-quit', () => {
  if (gate.locked) return;
  unregisterIpc?.();
  unregisterIpc = null;
  database?.close();
  database = null;
  excelImporter?.close();
  excelImporter = null;
  deliveryNoteService = null;
  labelService = null;
  templateService = null;
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});

