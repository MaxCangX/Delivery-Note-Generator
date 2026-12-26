'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { app, dialog } = require('electron');
const { DatabaseSync } = require('node:sqlite');

if (app.isPackaged) throw new Error('Development QA only');
const report = JSON.parse(fs.readFileSync(process.argv.at(-1), 'utf8'));
const directory = fs.mkdtempSync(path.resolve('qa-output/phase11-4-ui-'));
app.setPath('appData', directory);
const cases = [...report.generated];
if (process.env.QA_MASTER_WORKBOOK && report.real) {
  cases.push({ file: process.env.QA_MASTER_WORKBOOK, rows: report.real.rows, columns: report.real.cells / report.real.rows });
}
const results = [];
let dateChecks;
let selected;
dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [selected.file] });
const exportPath = path.join(directory, 'master-export.xlsx');
dialog.showSaveDialog = async () => ({ canceled: false, filePath: exportPath });

app.on('web-contents-created', (_, contents) => {
  contents.once('did-finish-load', async () => {
    const run = code => contents.executeJavaScript(code, true);
    const wait = async condition => {
      for (let attempt = 0; attempt < 150; attempt++) {
        if (await run(condition)) return;
        await new Promise(resolve => setTimeout(resolve, 100));
      }
      throw new Error('Timeout waiting for ' + condition);
    };
    let error;
    try {
      await run('document.querySelector(\'.nav-item[data-page="import"]\').click()');
      let previous;
      for (selected of cases) {
        await run("document.querySelector('#select-file').click()");
        await wait("!document.querySelector('#import-result').classList.contains('hidden') && document.querySelector('#confirm-import')?.disabled === false");
        assert.equal(await run("document.querySelectorAll('#import-result thead th').length - 2"), selected.columns);
        const footer = await run("document.querySelector('.import-footer p').textContent");
        assert.match(footer, new RegExp('将写入 ' + selected.rows + ' 条'));
        if (results.length === 0) fs.writeFileSync(path.join(directory, 'preview.png'), (await contents.capturePage()).toPNG());
        await run("document.querySelector('#confirm-import').click()");
        if (previous) {
          await wait("document.querySelector('#message-dialog').open");
          assert.match(await run("document.querySelector('#message-title').textContent"), new RegExp(previous.rows + ' 条记录及 ' + previous.columns + ' 个字段'));
          await run("document.querySelector('#message-confirm').click()");
        }
        await wait("document.querySelector('#import-result').classList.contains('hidden')");
        const db = new DatabaseSync(path.join(app.getPath('userData'), 'data', 'delivery-notes.sqlite'), { readOnly: true });
        try {
          const active = JSON.parse(db.prepare("SELECT value_json FROM app_settings WHERE key='internal.activeMaster'").get().value_json);
          assert.equal(db.prepare('SELECT COUNT(*) AS rows FROM delivery_items WHERE batch_id=?').get(active).rows, selected.rows);
        } finally {
          db.close();
        }
        results.push({ rows: selected.rows, columns: selected.columns });
        previous = selected;
      }
      if (process.env.QA_MASTER_WORKBOOK && report.real) {
        await run('document.querySelector(\'.nav-item[data-page="delivery"]\').click()');
        await wait("Boolean(document.querySelector('[data-imported-column][data-master=\"import:生产日期\"]'))");
        const dateKey = { key: '生产日期', type: 'date' };
        const invoke = (method, input) => run(`desktopApp.items[${JSON.stringify(method)}](${JSON.stringify(input)})`);
        const realRow = (await invoke('list', { limit: 1 })).rows[0];
        const dateField = realRow.metadata.sourceColumns.find(column => column.header === '生产日期');
        assert.ok(dateField);
        const date = '2020-12-31';
        await invoke('updateDynamicField', { ...dateKey, ids: [realRow.id], value: date });
        const filtered = await invoke('list', { dynamicFilter: { ...dateKey, op: 'equal', value: date } });
        assert.equal(filtered.filtered, 1);
        const ascending = await invoke('list', { dynamicSort: dateKey, sortDirection: 'asc', limit: 1 });
        assert.equal(ascending.rows[0].id, filtered.rows[0].id);
        assert.equal((await invoke('list', { keyword: '2020-12-31' })).filtered, 1);
        const headingIndex = () => run("[...document.querySelectorAll('[data-imported-column]')].findIndex(node => node.dataset.master === 'import:生产日期')");
        const before = await headingIndex();
        await run("document.querySelector('#dynamic-fields').click()");
        await run(`(() => {
          const dialog = document.querySelector('dialog[open]');
          const column = dialog.querySelector('[data-column]');
          column.value = '生产日期';
          column.dispatchEvent(new Event('change'));
          dialog.querySelector('[data-action="${before === 0 ? 'right' : 'left'}"]').click();
          dialog.querySelector('[data-action="close"]').click();
        })()`);
        assert.equal(await headingIndex(), before === 0 ? 1 : before - 1);
        const result = await run('desktopApp.items.exportWorkbook()');
        assert.equal(result.records, selected.rows);
        assert.ok(fs.statSync(exportPath).size > 0);
        dateChecks = { display: true, search: true, edit: true, sort: true, filter: true, reorder: true, export: true };
      }
    } catch (failure) {
      error = failure.stack;
      fs.writeFileSync(path.join(directory, 'failure.png'), (await contents.capturePage()).toPNG());
    }
    fs.writeFileSync(path.join(directory, 'report.json'), JSON.stringify({ results, dateChecks, error }, null, 2));
    console.log(directory);
    if (error) app.exit(1);
    else app.quit();
  });
});

require('../src/main/main');
