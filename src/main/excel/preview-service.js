'use strict';

const path = require('node:path');
const fs = require('node:fs/promises');
const { Worker } = require('node:worker_threads');
const { ValidationError } = require('../../shared/contracts');

let active = 0;
async function previewWorkbook(source, input) {
  if (!source) throw new ValidationError('找不到工作簿或预览已过期。', 'file');
  if (active >= 3) throw new ValidationError('正在处理其他工作簿，请稍后刷新。', 'file');
  const options = { sheet: Number.isSafeInteger(input.sheet) ? input.sheet : 0,
    page: Number.isSafeInteger(input.page) ? input.page : 0, mode: input.mode === 'page' ? 'page' : 'sheet' };
  active++;
  try {
    const bytes = typeof source === 'string' ? await readFile(source) : source;
    return await new Promise((resolve, reject) => {
      const worker = new Worker(path.join(__dirname, 'preview-worker.js'), {
        workerData: { bytes, options }, resourceLimits: { maxOldGenerationSizeMb: 256 }
      });
      const timeout = setTimeout(() => {
        reject(new ValidationError('工作簿预览超时。', 'file'));
        void worker.terminate();
      }, 15000);
      worker.once('message', ({ result, error }) => error
        ? reject(new ValidationError('无法读取工作簿预览。', 'file')) : resolve(result));
      worker.once('error', () => reject(new ValidationError('工作簿超出预览资源限制。', 'file')));
      worker.once('exit', () => {
        clearTimeout(timeout);
        reject(new ValidationError('工作簿预览已结束。', 'file'));
      });
    });
  } finally {
    active--;
  }
}

async function readFile(source) {
  if (path.extname(source).toLowerCase() !== '.xlsx') throw new ValidationError('格式预览仅支持 .xlsx。', 'file');
  const file = await fs.open(source, 'r').catch(() => null);
  if (!file) throw new ValidationError('原始 Excel 文件不存在或无法访问。', 'file');
  try {
    const stat = await file.stat();
    if (!stat.isFile() || stat.size > 25 * 1024 * 1024) throw new ValidationError('工作簿超过预览限制。', 'file');
    const bytes = Buffer.alloc(stat.size);
    const { bytesRead } = await file.read(bytes, 0, bytes.length, 0);
    if (bytesRead !== bytes.length) throw new ValidationError('读取期间工作簿已更改，请重新选择。', 'file');
    return bytes;
  } finally {
    await file.close();
  }
}

module.exports = { previewWorkbook, readPreviewFile: readFile };
