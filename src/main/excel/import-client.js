'use strict';

const path = require('node:path');
const { Worker } = require('node:worker_threads');

class ImportClient {
  constructor(databasePath) {
    this.databasePath = databasePath;
    this.pending = new Map();
    this.sequence = 0;
  }

  start() {
    const worker = new Worker(path.join(__dirname, 'import-worker.js'), {
      workerData: { databasePath: this.databasePath },
      resourceLimits: { maxOldGenerationSizeMb: 768 }
    });
    worker.on('message', ({ id, result, error }) => {
      const request = this.pending.get(id);
      if (!request) return;
      this.pending.delete(id);
      if (error) request.reject(Object.assign(new Error(error.message), error));
      else request.resolve(result);
    });
    worker.on('error', error => this.stop(worker, error));
    worker.on('exit', () => this.stop(worker, new Error('Excel 导入进程已结束，请重新选择工作簿。')));
    this.worker = worker;
    return worker;
  }

  stop(worker, error) {
    if (this.worker !== worker) return;
    this.worker = null;
    for (const request of this.pending.values()) request.reject(error);
    this.pending.clear();
  }

  call(method, ...args) {
    if (this.suspended) return Promise.reject(new Error('正在恢复数据库，请稍后重试。'));
    const worker = this.worker || this.start();
    const id = ++this.sequence;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      try { worker.postMessage({ id, method, args }); }
      catch (error) {
        this.pending.delete(id);
        reject(error);
      }
    });
  }

  analyzeFile(file) { return this.call('analyzeFile', file); }
  updateMapping(...args) { return this.call('updateMapping', ...args); }
  saveMappingRule(...args) { return this.call('saveMappingRule', ...args); }
  confirmImport(...args) { return this.call('confirmImport', ...args); }
  exportWorkbook(target) { return this.call('exportWorkbook', target); }
  listItems(input) { return this.call('listItems', input); }
  async getPreviewBytes(id) {
    const bytes = await this.call('getPreviewBytes', id);
    return bytes ? Buffer.from(bytes) : null;
  }

  async whileDatabaseRestores(restore) {
    if (this.suspended) throw new Error('正在恢复数据库，请稍后重试。');
    const drained = this.worker ? this.call('resetSessions') : null;
    this.suspended = true;
    try {
      await drained;
      return await restore();
    } finally {
      this.suspended = false;
    }
  }

  close() {
    if (this.worker) void this.worker.terminate();
  }
}

module.exports = { ImportClient };
