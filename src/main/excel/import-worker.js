'use strict';

const { parentPort, workerData } = require('node:worker_threads');
const { DatabaseService } = require('../database/database-service');
const { ExcelImportService } = require('./excel-import-service');

const database = new DatabaseService(workerData.databasePath);
const importer = new ExcelImportService(database);
const methods = new Set(['analyzeFile', 'updateMapping', 'saveMappingRule', 'confirmImport', 'getPreviewBytes']);

let queue = Promise.resolve();
parentPort.on('message', request => { queue = queue.then(() => execute(request)); });

async function execute({ id, method, args }) {
  if (method === 'resetSessions') {
    importer.sessions.clear();
    parentPort.postMessage({ id, result: null });
    return;
  }
  try {
    database.open();
    let result;
    if (method === 'exportWorkbook') result = await require('./master-export').exportMasterWorkbook(database, ...args);
    else if (method === 'listItems') result = database.listDeliveryItems(...args);
    else {
      if (!methods.has(method)) throw new Error('Invalid import operation');
      result = importer[method](...args);
    }
    parentPort.postMessage({ id, result });
  } catch (error) {
    parentPort.postMessage({ id, error: { message: error.message, code: error.code, field: error.field } });
  } finally {
    database.close();
  }
}
