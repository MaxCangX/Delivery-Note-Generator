'use strict';

const { app, dialog } = require('electron');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const ExcelJS = require('exceljs');
const { PNG } = require('pngjs');
const decodeQr = require('jsqr');
const { verifyTemplateOutput } = require('./verify-template-output');

const source = process.env.QA_MASTER_WORKBOOK;
if (!source || !path.isAbsolute(source) || app.isPackaged) throw new Error('QA_MASTER_WORKBOOK must be an absolute path in development QA');
const output = path.resolve(__dirname, '../qa-output');
fs.mkdirSync(output, { recursive: true });
const profile = fs.mkdtempSync(path.join(output, 'profile-'));
app.setPath('appData', profile);

// Only replace the OS picker result in this unpackaged test entry point.
const selections = [{ canceled: true, filePaths: [] }, { canceled: false, filePaths: [source] }];
const fixtureDirectory = process.env.PHASE10_TEMPLATE_DIRECTORY;
const exportsTo = [];
dialog.showOpenDialog = async () => {
  assert.ok(selections.length, 'Unexpected open dialog');
  return selections.shift();
};
dialog.showSaveDialog = async () => {
  assert.ok(exportsTo.length, 'Unexpected save dialog');
  return exportsTo.shift();
};
dialog.showMessageBox = async (_window, options) => {
  assert.equal(options.type, 'warning');
  assert.equal(options.cancelId, 0);
  return { response: 1 };
};

const failures = [];
const launchedAt = performance.now();
let stage = 'waiting-for-app-ready';
app.once('ready', () => { stage = 'waiting-for-renderer'; });
const recordFailure = (kind, detail) => {
  // Messages, stack traces, and workbook screenshots may contain business data.
  failures.push(kind);
  fs.appendFileSync(path.join(profile, 'electron.log'), `${kind}: ${detail}\n`);
};
const finish = (status, summary = {}) => {
  clearTimeout(timeout);
  fs.writeFileSync(path.join(profile, 'report.json'), JSON.stringify({ status, ...summary, failures }, null, 2));
  if (status === 'passed') app.quit();
  else app.exit(1);
};
const timeout = setTimeout(() => {
  recordFailure('timeout', `Application did not complete within 150 seconds; stage=${stage}`);
  finish('failed');
}, 150_000);
process.on('uncaughtException', error => { recordFailure('uncaughtException', error.stack); finish('failed'); });
process.on('unhandledRejection', error => { recordFailure('unhandledRejection', error?.stack || error); finish('failed'); });
app.on('child-process-gone', (_, details) => {
  if (details.reason !== 'clean-exit') recordFailure('child-process-gone', JSON.stringify(details));
});
app.on('web-contents-created', (_, contents) => {
  contents.on('render-process-gone', (_, details) => {
    recordFailure('render-process-gone', JSON.stringify(details));
    finish('failed');
  });
  contents.on('preload-error', (_, __, error) => recordFailure('preload-error', error.stack));
  contents.on('console-message', event => {
    if (event.level === 'error') recordFailure('console-error', event.message);
  });
  contents.once('did-finish-load', async () => {
    try {
      const startupMs = performance.now() - launchedAt;
      stage = 'exercising-workflows';
      const summary = await verifyImport(contents);
      assert.deepEqual(failures, []);
      finish('passed', { ...summary, startupMs });
    } catch (error) {
      recordFailure('import', error.stack || error);
      if (!contents.isDestroyed()) {
        try {
          fs.writeFileSync(path.join(profile, 'failure.png'), (await contents.capturePage()).toPNG());
        } catch (captureError) {
          recordFailure('capture', captureError.message);
        }
      }
      finish('failed');
    }
  });
});

async function verifyImport(contents) {
  const run = code => contents.executeJavaScript(code, true);
  const click = async selector => {
    const clicked = await run(`(() => {
    const target = document.querySelector(${JSON.stringify(selector)});
    if (!target || target.disabled || !target.getClientRects().length) return false;
    target.click();
    return true;
  })()`);
    assert.ok(clicked, `Control unavailable: ${selector}`);
  };
  const waitFor = async expression => {
    for (let attempt = 0; attempt < 150; attempt++) {
      if (await run(expression)) return;
      await new Promise(resolve => setTimeout(resolve, 100));
    }
    throw new Error(`Timed out waiting for ${expression}`);
  };

  await click('.nav-item[data-page="import"]');
  await click('#select-file');
  await waitFor("!document.querySelector('#confirm-import')");
  await click('#select-file');
  await waitFor("Boolean(document.querySelector('#confirm-import'))");
  assert.equal(selections.length, 0);
  const previews = await run(`[...document.querySelectorAll('#import-result thead th')].length - 2`);
  await click('#import-excel-preview');
  await waitFor("Boolean(document.querySelector('.workbook-dialog[open] canvas, .workbook-dialog[open] table, .workbook-dialog[open] img'))");
  fs.writeFileSync(path.join(profile, 'master-preview.png'), (await contents.capturePage()).toPNG());
  await run("document.querySelector('.workbook-dialog').close()");
  await click('#confirm-import');
  await waitFor("document.querySelector('#import-result').classList.contains('hidden')");
  await click('.nav-item[data-page="partners"]');
  await click('#partners-page [data-new]');
  await run(`(() => {
    const form = document.querySelector('dialog[open] form');
    form.elements.name.value = 'QA 往来单位';
    form.elements.sender.checked = true;
    form.elements.recipient.checked = true;
    form.querySelector('[data-add-contact]').click();
    form.querySelector('[data-name]').value = 'QA 联系人';
    form.querySelector('[data-phone]').value = '+86-021-0012';
    form.querySelector('[data-default]').checked = true;
    form.querySelector('[data-add-address]').click();
    form.querySelector('[data-address]').value = 'QA 地址';
    form.querySelector('[data-addresses] select').selectedIndex = 1;
    form.querySelector('[data-addresses] [data-default]').checked = true;
    form.requestSubmit();
  })()`);
  await waitFor("document.querySelector('#partners-page [data-results]').textContent.includes('QA 往来单位')");
  fs.writeFileSync(path.join(profile, 'partners.png'), (await contents.capturePage()).toPNG());
  await click('.nav-item[data-page="delivery"]');
  await waitFor("Boolean(document.querySelector('#delivery-body tr[data-id]'))");
  assert.ok(await run("document.querySelectorAll('[data-imported-column]').length > 0"), 'Imported extension columns are visible');
  const selectedIds = [];
  for (let index = 1; index <= 3; index++) {
    const row = `#delivery-body tr[data-id]:nth-child(${index})`;
    selectedIds.push(await run(`document.querySelector('${row}').dataset.id`));
    await click(`${row} .row-check`);
  }
  await click('#generate-labels');
  await waitFor("document.querySelector('#label-dialog').open");
  assert.equal(await run("document.querySelector('#label-form .dialog-actions .primary-button').disabled"), true);
  assert.equal(await run("document.querySelectorAll('#label-form .template-generator-selects select').length"), 2);
  await click('#cancel-label');
  await click('#generate-note');
  await waitFor("document.querySelector('#note-dialog').open");
  assert.equal(await run("document.querySelector('#note-form .dialog-actions .primary-button').disabled"), true);
  assert.equal(await run("document.querySelectorAll('#note-form .template-generator-selects select').length"), 2);
  assert.equal(await run("document.querySelectorAll('#note-form [data-generation-partners] select').length"), 3);
  assert.equal(await run("document.querySelectorAll('#note-form #note-address[role=combobox], #note-form #recipient-contact[role=combobox]').length"), 2);
  assert.equal(await run("document.querySelectorAll('#note-form .memory-options[role=listbox]').length"), 2);
  await click('#cancel-note');
  await run("document.querySelector('#clear-selection').click()");
  let importedTemplates = 0;
  const customerOutputs = [];
  const originalDynamicColumn = await run("document.querySelector('[data-imported-column]').textContent");
  if (fixtureDirectory) {
    const unknown = {};
    for (const kind of ['delivery_note', 'label']) {
      const fixture = new ExcelJS.Workbook();
      const sheet = fixture.addWorksheet('新业务版式');
      sheet.mergeCells('A1:F1');
      sheet.getCell('A1').value = 'QA 新业务版式';
      if (kind === 'delivery_note') {
        sheet.getRow(7).values = ['Quantity', 'Item name', 'Item code', '扩展数据'];
        sheet.getCell('A13').value = '数量合计';
        sheet.getCell('A23').value = '第二联';
        sheet.getCell('A29').value = '第二联合计';
      } else {
        sheet.getCell('A3').value = 'Item name';
        sheet.getCell('A5').value = 'Item code';
        sheet.getCell('A7').value = '扩展数据';
        sheet.getColumn('F').width = 18;
        for (let row = 2; row <= 7; row++) sheet.getRow(row).height = 22;
      }
      unknown[kind] = path.join(profile, `unknown-${kind}.xlsx`);
      await fixture.xlsx.writeFile(unknown[kind]);
    }
    await click('.nav-item[data-page="templates"]');
    for (const [prefix, company] of [['示例甲', 'QA 示例甲'], ['示例乙', 'QA 示例乙'], ['示例丙', 'QA 示例丙'], ['未知版式', 'QA 第四家公司']]) {
      await click('#create-company');
      await waitFor("Boolean(document.querySelector('#message-dialog[open] input'))");
      await run(`document.querySelector('#message-dialog[open] input').value = ${JSON.stringify(company)}`);
      await click('#message-confirm');
      await waitFor(`[...document.querySelectorAll('#company-list .row-select')].some(button => button.textContent === ${JSON.stringify(company)})`);
      await run(`[...document.querySelectorAll('#company-list .row-select')].find(button => button.textContent === ${JSON.stringify(company)}).click()`);
      await waitFor(`document.querySelector('#company-list .company-row.active button')?.textContent === ${JSON.stringify(company)}`);
      for (const [kind, name] of [['delivery_note', '送货单'], ['label', '标签']]) {
        const unfamiliar = prefix === '未知版式';
        selections.push({ canceled: false, filePaths: [unfamiliar ? unknown[kind] : path.resolve(fixtureDirectory, prefix + name + '模板.xlsx')] });
        await run(`document.querySelector('#import-kind').value = ${JSON.stringify(kind)}`);
        await click('#import-template');
        await waitFor("Boolean(document.querySelector('#confirm-template-import'))");
        if (unfamiliar) {
          const group = kind === 'label' ? '标签字段' : '明细字段';
          await run(`(() => {
            const fieldset = [...document.querySelectorAll('.template-editor fieldset')].find(set => set.querySelector('legend').textContent === ${JSON.stringify(group)});
            fieldset.lastElementChild.click();
            const row = fieldset.querySelector('div').lastElementChild;
            row.querySelector('select').value = ${JSON.stringify('import:' + originalDynamicColumn)};
            row.querySelector('input').value = ${JSON.stringify(kind === 'label' ? 'B7' : '4')};
            if (${JSON.stringify(kind)} === 'delivery_note') {
              const detail = [...document.querySelectorAll('.template-editor fieldset')].find(set => set.querySelector('legend').textContent === '送货单明细区域');
              detail.querySelectorAll('input')[3].value = '24';
            }
          })()`);
        }
        if (kind === 'label' && unfamiliar) {
          if (!unfamiliar) await click('.template-editor [data-qr-candidate]');
          else await run(`(() => {
            const fields = [...document.querySelectorAll('.template-editor fieldset')].at(-1).querySelectorAll('input');
            fields[0].closest('fieldset').querySelector('[aria-label=二维码状态]').value = 'on';
            fields[0].value = 'D2';
            fields[1].value = 'F6';
          })()`);
        }
        await click('#confirm-template-import');
        await waitFor("Boolean(document.querySelector('#message-dialog[open] input'))");
        await click('#message-confirm');
        await waitFor("Boolean(document.querySelector('.preview-version')) && !document.querySelector('#confirm-template-import')");
        await click('.preview-version');
        await waitFor("Boolean(document.querySelector('.workbook-dialog[open] table, .workbook-dialog[open] img'))");
        importedTemplates++;
        fs.writeFileSync(path.join(profile, `template-${importedTemplates}.png`), (await contents.capturePage()).toPNG());
        await run("document.querySelector('.workbook-dialog').close()");
        const order = customerOutputs.length + 1;
        const outputFile = path.join(profile, `customer-${order}.xlsx`);
        const historyFile = path.join(profile, `customer-${order}-history.xlsx`);
        const isLabel = kind === 'label';
        const prefixId = isLabel ? 'label' : 'note';
        const historySelector = '#history-list';
        const historyPage = 'records';
        await click('.nav-item[data-page="delivery"]');
        await waitFor("document.querySelectorAll('#delivery-body tr[data-id]').length >= 3");
        for (const id of selectedIds) await click(`#delivery-body tr[data-id="${id}"] .row-check`);
        await click(isLabel ? '#generate-labels' : '#generate-note');
        await waitFor(`document.querySelector('#${prefixId}-dialog').open`);
        await run(`(() => {
          const select = document.querySelector('#${prefixId}-company-select');
          select.value = [...select.options].find(option => option.text === ${JSON.stringify(company)}).value;
          select.dispatchEvent(new Event('change'));
        })()`);
        await waitFor(`document.querySelector('#${prefixId}-version-select').options.length > 1`);
        await run(`(() => {
          const select = document.querySelector('#${prefixId}-version-select');
          select.selectedIndex = 1;
          select.dispatchEvent(new Event('change'));
        })()`);
        await waitFor(`!document.querySelector('#${prefixId}-form .dialog-actions .primary-button').disabled`);
        await run(`(() => {
          if (!${isLabel}) {
            for (const id of ['recipient-contact', 'sender-name', 'sender-contact', 'note-address']) {
              document.getElementById(id).value = 'QA 测试参数';
            }
          }
          document.querySelector('#${prefixId}-form').requestSubmit();
        })()`);
        await waitFor(`document.querySelector('.workbook-dialog[open] [data-act=export]:enabled') || document.querySelector('#${prefixId}-error').textContent`);
        assert.equal(await run(`document.querySelector('#${prefixId}-error').textContent`), '', `Customer generation ${order}`);
        exportsTo.push({ canceled: false, filePath: outputFile }, { canceled: false, filePath: historyFile });
        await click('.workbook-dialog [data-act=export]');
        await waitFor("document.querySelector('.workbook-dialog[open] [data-act=export]').hidden");
        await waitFor(`Boolean(document.querySelector('.workbook-dialog[open] .workbook-canvas table'))`);
        await run(`Promise.all([...document.querySelectorAll('.workbook-dialog .workbook-canvas img')].map(image => image.decode()))
          .then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))`);
        fs.writeFileSync(path.join(profile, `customer-${order}-preview.png`), (await contents.capturePage()).toPNG());
        await run("document.querySelector('.workbook-dialog').close()");
        await click(`.nav-item[data-page="${historyPage}"]`);
        await waitFor(`Boolean(document.querySelector('${historySelector} [data-action=preview]'))`);
        await click(`${historySelector} [data-action=preview]`);
        await waitFor("Boolean(document.querySelector('.workbook-dialog[open] table'))");
        await run("document.querySelector('.workbook-dialog').close()");
        await click(`${historySelector} [data-action=export]`);
        for (let attempt = 0; !fs.existsSync(historyFile) && attempt < 150; attempt++) {
          await new Promise(resolve => setTimeout(resolve, 100));
        }
        assert.deepEqual(fs.readFileSync(historyFile), fs.readFileSync(outputFile));
        selections.push({ canceled: false, filePaths: [outputFile] });
        await click('.nav-item[data-page="import"]');
        await click('#open-local-workbook');
        await waitFor("Boolean(document.querySelector('.workbook-dialog[open] table'))");
        assert.ok(await run("document.querySelector('.workbook-dialog [data-act=export]').hidden"));
        await click('.workbook-dialog [data-act=close]');
        customerOutputs.push({ prefix, kind, outputFile });
        selections.push({ canceled: false, filePaths: [outputFile] });
        await click('#identify-business-file');
        await waitFor("Boolean(document.querySelector('dialog[open] [data-select-version]'))");
        const found = await run(`(() => {
          const select = document.querySelector('dialog[open] select');
          const option = [...select.options].find(row => row.text.startsWith(${JSON.stringify(company + ' · ' + name + ' · ')}));
          if (!option) return false;
          select.value = option.value;
          select.dispatchEvent(new Event('change'));
          return true;
        })()`);
        assert.ok(found, 'Stored template version was not recognized from workbook structure');
        await click('dialog[open] [data-select-version]');
        await waitFor("Boolean(document.querySelector('dialog[open] [data-confirm]'))");
        assert.equal(await run("document.querySelector('dialog[open] tbody').rows.length"), selectedIds.length);
        const acknowledge = await run("Boolean(document.querySelector('dialog[open] input[type=checkbox]'))");
        if (acknowledge) await click('dialog[open] input[type=checkbox]');
        await click('dialog[open] [data-confirm]');
        await waitFor("!document.querySelector('dialog[open] [data-confirm]')");
        await click('.nav-item[data-page="templates"]');
      }
    }
  }

  // ExcelJS reads the source independently of the application's SheetJS reader.
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(source);
  const database = new DatabaseSync(path.join(app.getPath('userData'), 'data', 'delivery-notes.sqlite'), { readOnly: true });
  let summary;
  try {
    const rows = database.prepare(`SELECT s.sheet_name, s.row_number, d.id, d.serial, d.metadata_json
      FROM import_source_rows s LEFT JOIN delivery_items d ON d.id=s.delivery_item_id
      JOIN import_batches b ON s.batch_id=b.id WHERE json_extract(b.metadata_json, '$.businessSource') IS NULL`).all();
    const bySheetAndRow = new Map(rows.map(row => [JSON.stringify([row.sheet_name, row.row_number]), row]));
    let expectedRows = 0;
    for (const sheet of workbook.worksheets) {
      // This fixture has its header on row 1. Keep the verification independent of header heuristics.
      assert.equal(previews, sheet.columnCount, 'Import preview column count');
      sheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1 || !row.values.some(value => value != null && String(value).trim())) return;
        expectedRows++;
        const saved = bySheetAndRow.get(JSON.stringify([sheet.name, rowNumber]));
        assert.ok(saved?.id && saved.serial, `Missing record at row ${rowNumber}`);
        const columns = JSON.parse(saved.metadata_json).sourceColumns;
        assert.equal(columns.length, sheet.columnCount, 'Saved column count');
        columns.forEach(({ column, value, display }, index) => {
          assert.equal(column, index + 1);
          const cell = row.getCell(column);
          const raw = cell.result ?? cell.value;
          const expected = raw instanceof Date ? raw.toISOString() : raw?.richText?.map(part => part.text).join('') ?? raw;
          assert.ok(Object.is(value, expected), `Source value mismatch at ${cell.address}`);
          if (typeof raw === 'number' && /^0+$/.test(cell.numFmt || '')) {
            assert.ok(display === String(raw).padStart(cell.numFmt.length, '0'), `Display mismatch at ${cell.address}`);
          }
        });
      });
    }
    assert.equal(rows.length, expectedRows);
    assert.equal(new Set(rows.map(row => row.id)).size, expectedRows);
    assert.equal(new Set(rows.map(row => row.serial)).size, expectedRows);
    assert.equal(database.prepare('SELECT COUNT(*) AS total FROM excel_template_versions').get().total, importedTemplates);
    assert.equal(database.prepare('SELECT COUNT(*) AS total FROM label_batches').get().total, customerOutputs.filter(row => row.kind === 'label').length);
    assert.equal(database.prepare('SELECT COUNT(*) AS total FROM delivery_notes').get().total, customerOutputs.filter(row => row.kind === 'delivery_note').length);
    assert.equal(exportsTo.length, 0);
    const verifiedCustomers = [];
    const structureReport = [];
    for (const [index, { prefix, kind, outputFile }] of customerOutputs.entries()) {
      const exported = new ExcelJS.Workbook();
      await exported.xlsx.readFile(outputFile);
      const sheet = exported.worksheets[0];
      const get = id => {
        const saved = database.prepare('SELECT metadata_json FROM delivery_items WHERE id=?').get(id);
        return JSON.parse(saved.metadata_json).masterData;
      };
      const coordinates = {
        示例甲: { delivery_note: [5, 1, 1, 'erpMaterialCode'], label: [3, 2, 12, 'productName'] },
        示例乙: { delivery_note: [5, 2, 1, 'productName'], label: [7, 4, 9, 'productName'] },
        示例丙: { delivery_note: [4, 2, 1, 'productName'], label: [4, 2, 11, 'productName'] },
        未知版式: { delivery_note: [8, 2, 1, 'productName'], label: [3, 2, 8, 'productName'] }
      };
      const [start, column, stride, key] = coordinates[prefix][kind];
      selectedIds.forEach((id, index) => {
        const row = start + index * stride;
        assert.equal(sheet.getCell(row, column).value ?? null, get(id)[key] ?? null);
        if (prefix === '示例丙' && kind === 'delivery_note') {
          assert.equal(sheet.getCell(row + 28, column).value ?? null, get(id)[key] ?? null);
        }
        if (prefix === '未知版式') {
          const saved = JSON.parse(database.prepare('SELECT metadata_json FROM delivery_items WHERE id=?').get(id).metadata_json);
          const sourceColumn = saved.sourceColumns.find(column => column.key === originalDynamicColumn);
          const expected = /^0{2,}$/.test(sourceColumn.numberFormat || '') ? sourceColumn.display : sourceColumn.value;
          assert.equal(sheet.getCell(kind === 'label' ? 7 + index * stride : row, kind === 'label' ? 2 : 4).value || null, expected || null);
          if (kind === 'delivery_note') assert.equal(sheet.getCell(row + 16, 2).value ?? null, get(id).productName ?? null);
        }
      });
      if (prefix !== '未知版式') {
        const isLabel = kind === 'label';
        const source = path.resolve(fixtureDirectory, prefix + (isLabel ? '标签' : '送货单') + '模板.xlsx');
        const table = isLabel ? 'label_batches' : 'delivery_notes';
        const version = database.prepare(`SELECT v.* FROM ${table} h JOIN excel_template_versions v ON v.id = h.template_version_id
          WHERE h.output_path = ?`).get(outputFile);
        assert.equal(version.source_name, path.basename(source));
        const deliveryAllowed = {
          示例甲: ['A2', 'I2', 'L2', 'G7', 'I7', 'A8', 'A9', 'A10'],
          示例乙: ['B2', 'J2', 'M2', 'I8', 'K8', 'A9', 'A10', 'A11'],
          示例丙: ['C2', 'A19', 'A22', 'C30', 'A47', 'A50']
        };
        const labelAllowed = {
          示例甲: ['B1','B2','B3','B4','B5','B6','B7','B8','B9','B10','B11'],
          示例乙: ['B2','B3','B4','B5','D5','F5','B6','E6','B7','D7','F7','B8','E8','F2'],
          示例丙: ['B2','B3','B4','B5','B6','B7','B8','B9','B10']
        };
        const restrict = new Set((isLabel ? labelAllowed : deliveryAllowed)[prefix]);
        let rowTargets = {};
        if (isLabel) {
          const end = stride - 1;
          rowTargets[sheet.name] = row => row <= end ? selectedIds.map((_, offset) => row + offset * stride) : [row + (selectedIds.length - 1) * stride];
        } else {
          const [detailStart, detailEnd, columns, extra] = ({
            示例甲: [5, 6, 14, 1], 示例乙: [5, 7, 15, 0], 示例丙: [4, 13, 11, 0]
          })[prefix];
          rowTargets[sheet.name] = row => [row > detailEnd ? row + extra : row];
          for (let row = detailStart; row <= detailEnd; row++) {
            for (let column = 1; column <= columns; column++) {
              restrict.add(sheet.getCell(row, column).address);
              if (prefix === '示例丙') restrict.add(sheet.getCell(row + 28, column).address);
            }
          }
        }
        const differences = await verifyTemplateOutput({ source, stored: version.workbook_blob, hash: version.workbook_hash,
          output: outputFile, rowTargets, allowedCells: { [sheet.name]: restrict } });
        structureReport.push({ prefix, kind, templateId: version.template_id, version: version.version, source, outputFile,
          screenshot: path.join(profile, 'customer-' + (index + 1) + '-preview.png'), differences });
      }
      let qrCount = 0;
      if (kind === 'label') {
        const qrImages = sheet.getImages();
        assert.equal(qrImages.length, ['示例乙', '未知版式'].includes(prefix) ? selectedIds.length : 0);
        qrImages.forEach((image, index) => {
          const png = PNG.sync.read(exported.getImage(image.imageId).buffer);
          const qr = decodeQr(new Uint8ClampedArray(png.data), png.width, png.height);
          assert.ok(qr);
          assert.ok(qr.data.split('\n').some(line => ['物料名称', '材料名称'].some(name => line === name + '：' + get(selectedIds[index]).productName)), qr.data);
          assert.doesNotMatch(qr.data, /schema|masterData/);
          const layouts = {
            示例甲: ['B1 收货单位','B2 产品件号','B3 材料名称','B4 规格型号','B5 炉号/批次号','B6 材质',
              'B7 重量','B8 张数','B9 检验','B10 日期','B11 送货单位'],
            示例乙: ['B2 供应商','B3 钢厂名称','B4 采购单号','B5 数量','D5 毛重(KG)','F5 净重(KG)',
              'B6 生产批次','E6 钢卷号/捆包号','B7 物料代码','D7 物料名称','F7 炉号','B8 规格型号','E8 零件号'],
            示例丙: ['B2 厂商名称','B3 物料编码','B4 物料名称','B5 规格型号','B6 数量（净重）',
              'B7 毛重','B8 批次','B9 PCS','B10 生产日期']
          };
          if (layouts[prefix]) {
            assert.equal(image.range.tl.nativeRow, 1 + stride * index);
            assert.equal(image.range.tl.nativeCol, prefix === '示例乙' ? 5 : 2);
            assert.equal(qr.data, layouts[prefix].map(field => {
              const [address, name] = field.split(' ');
              const base = sheet.getCell(address);
              return name + '：' + sheet.getCell(base.row + stride * index, base.col).text;
            }).join('\n'));
          }
          qrCount++;
        });
      }
      const reversed = database.prepare(`SELECT d.metadata_json FROM delivery_items d JOIN import_batches b ON b.id=d.batch_id
        WHERE b.source_name=? AND json_extract(b.metadata_json, '$.businessSource.kind')=? ORDER BY d.serial`)
        .all(path.basename(outputFile), kind);
      assert.equal(reversed.length, selectedIds.length);
      reversed.forEach((row, index) => {
        const metadata = JSON.parse(row.metadata_json);
        assert.equal(metadata.sourceColumns.find(column => column.key === key)?.value ?? null, get(selectedIds[index])[key] ?? null);
        if (kind === 'label') assert.equal(Boolean(metadata.businessSource.qr), ['示例乙', '未知版式'].includes(prefix));
      });
      verifiedCustomers.push({ customer: prefix, kind, items: selectedIds.length, qrCount, diskReopen: true, historyReexport: true, reversed: reversed.length });
    }
    fs.writeFileSync(path.join(profile, 'template-structure-report.json'), JSON.stringify(structureReport, null, 2));
    assert.ok(structureReport.every(item => !item.differences.length), 'Unexpected Excel template differences');
    summary = { structureDifferences: structureReport.reduce((total, item) => total + item.differences.length, 0), records: expectedRows, columns: previews, importedTemplates, decodedLabels: verifiedCustomers.reduce((count, item) => count + item.qrCount, 0), noteLines: selectedIds.length, verifiedCustomers,
      schemaVersion: database.prepare('SELECT MAX(version) AS version FROM schema_migrations').get().version };
  } finally {
    database.close();
  }
  if (fixtureDirectory) {
    const companyName = 'QA 示例乙';
    await click('.nav-item[data-page="templates"]');
    await waitFor(`[...document.querySelectorAll('#company-list .company-row')].some(row => row.querySelector('.row-select').textContent === '${companyName}')`);
    const companyId = await run(`[...document.querySelectorAll('#company-list .company-row')].find(row => row.querySelector('.row-select').textContent === '${companyName}').dataset.company`);
    await click(`#company-list [data-company="${companyId}"] .delete-company`);
    await click('#message-confirm');
    await waitFor(`!document.querySelector('#company-list [data-company="${companyId}"]')`);
    await click('.nav-item[data-page="delivery"]');
    await click('#delivery-body tr[data-id] .row-check');
    await click('#generate-labels');
    await waitFor("document.querySelector('#label-dialog').open");
    assert.ok(await run(`![...document.querySelector('#label-company-select').options].some(option => option.value === '${companyId}')`));
    await click('#cancel-label');
    await click('.nav-item[data-page="records"]');
    await waitFor("document.querySelector('#history-list .history-row')?.textContent.includes('QA') && [...document.querySelectorAll('#history-list .history-row')].some(row => row.textContent.includes('QA 示例乙'))");
    const historicalId = await run("[...document.querySelectorAll('#history-list .history-row')].find(row => row.textContent.includes('QA 示例乙')).querySelector('[data-action=preview]').dataset.id");
    await click(`[data-action=preview][data-id="${historicalId}"]`);
    await waitFor("Boolean(document.querySelector('.workbook-dialog[open] table'))");
    await click('.workbook-dialog [data-act=close]');
    const deletedCompanyHistory = path.join(profile, 'deleted-company-history.xlsx');
    const kind = await run(`document.querySelector('[data-action=preview][data-id="${historicalId}"]').dataset.kind`);
    const expected = customerOutputs.find(row => row.prefix === '示例乙' && row.kind === (kind === 'note' ? 'delivery_note' : 'label')).outputFile;
    exportsTo.push({ canceled: false, filePath: deletedCompanyHistory });
    await click(`[data-action=export][data-id="${historicalId}"]`);
    await waitFor("document.querySelector('#toast').textContent.includes('deleted-company-history.xlsx')");
    assert.deepEqual(fs.readFileSync(deletedCompanyHistory), fs.readFileSync(expected));
    await click('.nav-item[data-page="database"]');
    await waitFor(`Boolean(document.querySelector('[data-restore-company="${companyId}"]'))`);
    await click(`[data-restore-company="${companyId}"]`);
    await click('#message-confirm');
    await waitFor(`!document.querySelector('[data-restore-company="${companyId}"]')`);
    await click('.nav-item[data-page="templates"]');
    await waitFor(`Boolean(document.querySelector('#company-list [data-company="${companyId}"]'))`);
    summary.companyRecycle = { deleted: true, excludedFromGeneration: true, historicalPreview: true, historicalReexport: true, restored: true };
  }
  if (fixtureDirectory) {
    await run("document.querySelector('#clear-selection').click()");
    await click('.nav-item[data-page="delivery"]');
    const masterFile = path.basename(source);
    await run(`(() => {
      const select = document.querySelector('#batch-filter');
      select.value = [...select.options].find(option => option.text.startsWith(${JSON.stringify(masterFile)})).value;
      select.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await waitFor("document.querySelector('#filtered-count').textContent === '25'");
    const outputs = [];
    for (const count of [1, 25]) for (const company of ['示例甲', '示例乙', '示例丙']) {
      for (const kind of ['note', 'label']) {
        if (count === 1) await click('#delivery-body .row-check');
        else await click('#select-filtered');
        await waitFor(`document.querySelector('#selected-count').textContent.includes('${count}')`);
        await click(kind === 'note' ? '#generate-note' : '#generate-labels');
        await waitFor(`document.querySelector('#${kind}-dialog').open`);
        await run(`(() => {
          const select = document.querySelector('#${kind}-company-select');
          select.value = [...select.options].find(option => option.text === ${JSON.stringify('QA ' + company)}).value;
          select.dispatchEvent(new Event('change'));
        })()`);
        await waitFor(`!document.querySelector('#${kind}-form .dialog-actions .primary-button').disabled`);
        await click(`#${kind}-form .dialog-actions .primary-button`);
        await waitFor(`document.querySelector('.workbook-dialog[open] [data-act=export]:enabled') || document.querySelector('#${kind}-error').textContent`);
        assert.equal(await run(`document.querySelector('#${kind}-error').textContent`), '');
        const file = path.join(profile, count + '-' + company + '-' + kind + '.xlsx');
        exportsTo.push({ canceled: false, filePath: file });
        await click('.workbook-dialog [data-act=export]');
        await waitFor("document.querySelector('.workbook-dialog[open] [data-act=export]').hidden");
        await click('.workbook-dialog [data-act=close]');
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(file);
        const sheet = workbook.worksheets[0];
        if (kind === 'label') assert.equal(sheet.getImages().length, company === '示例乙' ? count : 0);
        else if (company === '示例丙') assert.ok(sheet.getCell(count === 25 ? 'A114' : 'A4').value != null);
        else assert.ok(sheet.getCell(count === 25 ? 'A29' : 'A5').value != null);
        outputs.push({ company, kind, file, records: count });
      }
    }
    summary.uiFullSelection = outputs;
    await click('.nav-item[data-page="templates"]');
    const company = "[...document.querySelectorAll('#company-list .company-row')].find(row => row.querySelector('.row-select').textContent === 'QA 示例乙')";
    await waitFor(`Boolean(${company})`);
    await run(`${company}.querySelector('.row-select').click()`);
    const label = "[...document.querySelectorAll('#template-list .template-row')].find(row => row.querySelector('.row-select').textContent === '示例乙标签模板')";
    await waitFor(`Boolean(${label})`);
    const oldId = await run(`${label}.dataset.template`);
    await run(`${label}.querySelector('.row-select').click()`);
    await waitFor("Boolean(document.querySelector('#set-template-default'))");
    await click('#set-template-default');
    await waitFor("document.querySelector('#toast').textContent.includes('默认模板已更新')");
    await click('#toggle-template');
    await waitFor("document.querySelector('#message-dialog').open");
    assert.match(await run("document.querySelector('#message-dialog').textContent"), /默认模板 是/);
    await click('#message-confirm');
    await waitFor(`!(${label})`);
    selections.push({ canceled: false, filePaths: [path.resolve(fixtureDirectory, '示例乙标签模板.xlsx')] });
    await run("document.querySelector('#import-kind').value = 'label'");
    await click('#import-template');
    await waitFor("Boolean(document.querySelector('#confirm-template-import'))");
    await click('#confirm-template-import');
    await waitFor("Boolean(document.querySelector('#message-dialog[open] input'))");
    await click('#message-confirm');
    await waitFor(`Boolean(${label}) && Boolean(document.querySelector('#set-template-default'))`);
    const newId = await run(`${label}.dataset.template`);
    assert.notEqual(newId, oldId);
    await click('#set-template-default');
    await waitFor(`desktopApp.companies.list({}).then(rows => rows.some(row => row.default_label_template_id === '${newId}'))`);
    summary.templateNameReuse = { oldId, newId, defaultReassigned: true };
  }
  await click('.nav-item[data-page="templates"]');
  const aaa = "[...document.querySelectorAll('#company-list .company-row')].find(row => row.querySelector('.row-select').textContent === 'AAA')";
  const lifecycle = [];
  for (let round = 0; round <= 20; round++) {
    await click('#create-company');
    await waitFor("Boolean(document.querySelector('#message-dialog[open] input'))");
    await run("document.querySelector('#message-dialog[open] input').value = 'AAA'");
    await click('#message-confirm');
    await waitFor(`Boolean(${aaa})`);
    lifecycle.push(await run(`${aaa}.dataset.company`));
    if (round === 20) break;
    await run(`${aaa}.querySelector('.delete-company').click()`);
    await waitFor("document.querySelector('#message-dialog').open");
    await click('#message-confirm');
    await waitFor(`!(${aaa})`);
  }
  assert.equal(new Set(lifecycle).size, 21);
  await click('#create-company');
  await waitFor("Boolean(document.querySelector('#message-dialog[open] input'))");
  await run("document.querySelector('#message-dialog[open] input').value = 'AAA'");
  await click('#message-confirm');
  await waitFor("document.querySelector('#toast').textContent.includes('已有同名的有效公司')");
  summary.companyNameReuse = { rounds: 20, independentIds: 21, activeDuplicateRejected: true };
  if (fixtureDirectory) summary.phase12 = await verifyPartnerGeneration({ run, click, waitFor });
  summary.dynamic = await verifyDynamicCopies({ run, click, waitFor, capture: () => contents.capturePage() });
  return summary;
}

async function verifyPartnerGeneration({ run, click, waitFor }) {
  const senders = ['QA 送货 A', 'QA 送货 B', 'QA 送货 C'];
  await click('.nav-item[data-page="partners"]');
  for (const [index, name] of senders.entries()) {
    await click('#partners-page [data-new]');
    await run(`(() => {
      const form = document.querySelector('dialog[open] form');
      form.elements.name.value = ${JSON.stringify(name)};
      form.elements.sender.checked = true;
      form.querySelector('[data-add-contact]').click();
      form.querySelector('[data-name]').value = 'QA 联系 ' + ${index};
      form.querySelector('[data-phone]').value = '+86-021-000' + ${index};
      form.querySelector('[data-default]').checked = true;
      form.querySelector('[data-add-address]').click();
      form.querySelector('[data-address]').value = 'QA 库房 ' + ${index};
      form.querySelector('[data-addresses] [data-default]').checked = true;
      form.requestSubmit();
    })()`);
    await waitFor(`document.querySelector('#partners-page [data-results]').textContent.includes(${JSON.stringify(name)})`);
  }
  await click('.nav-item[data-page="templates"]');
  await waitFor("[...document.querySelectorAll('#company-list .row-select')].some(button => button.textContent === 'QA 示例甲')");
  await run("[...document.querySelectorAll('#company-list .row-select')].find(button => button.textContent === 'QA 示例甲').click()");
  await waitFor("[...document.querySelectorAll('#template-list .template-row')].some(row => row.textContent.includes('标签 · v'))");
  await run("[...document.querySelectorAll('#template-list .template-row')].find(row => row.textContent.includes('标签 · v')).querySelector('button').click()");
  await waitFor("Boolean(document.querySelector('#template-config .template-editor details'))");
  await run(`(() => {
    const rule = [...document.querySelectorAll('#template-config .template-editor details')]
      .find(details => details.querySelector('summary').textContent === '送货单位');
    rule.open = true;
    const source = rule.querySelector('select');
    source.value = 'sender';
    source.dispatchEvent(new Event('change'));
    rule.querySelectorAll('select')[1].value = 'name';
    rule.querySelector('input[type=checkbox]').checked = true;
  })()`);
  await click('#save-template-mapping');
  await waitFor("document.querySelector('#toast').textContent.includes('映射已保存为新版本')");
  const matrix = [];
  for (const [index, sender] of senders.entries()) {
    for (const kind of ['note', 'label']) {
      await click('.nav-item[data-page="delivery"]');
      await waitFor("Boolean(document.querySelector('#delivery-body tr[data-id]'))");
      await run("document.querySelector('#clear-selection').click()");
      await click('#delivery-body tr[data-id] .row-check');
      await click(kind === 'note' ? '#generate-note' : '#generate-labels');
      await waitFor(`document.querySelector('#${kind}-dialog').open`);
      await run(`(() => {
        const form = document.querySelector('#${kind}-form');
        const company = form.querySelector('#${kind}-company-select');
        company.value = [...company.options].find(option => option.text === 'QA 示例甲').value;
        company.dispatchEvent(new Event('change'));
        const sender = form.querySelector('[data-generation-partners] select');
        sender.value = [...sender.options].find(option => option.text === ${JSON.stringify(sender)}).value;
        sender.dispatchEvent(new Event('change'));
      })()`);
      await waitFor(`!document.querySelector('#${kind}-form .primary-button').disabled`);
      await run(`document.querySelector('#${kind}-form').requestSubmit()`);
      await waitFor(`document.querySelector('.workbook-dialog[open] [data-act=export]:enabled') || document.querySelector('#${kind}-error').textContent`);
      assert.equal(await run(`document.querySelector('#${kind}-error').textContent`), '');
      const file = path.join(profile, `phase12-sender-${index}-${kind}.xlsx`);
      exportsTo.push({ canceled: false, filePath: file });
      await click('.workbook-dialog [data-act=export]');
      await waitFor("document.querySelector('.workbook-dialog[open] [data-act=export]').hidden");
      await click('.workbook-dialog [data-act=close]');
      const sheet = (await new ExcelJS.Workbook().xlsx.readFile(file)).worksheets[0];
      const address = kind === 'label' ? 'B11' : 'A8';
      const actual = sheet.getCell(address).text;
      const expected = kind === 'label' ? sender : `送货单位及经手人：${sender} QA 联系 ${index}`;
      assert.equal(actual, expected);
      matrix.push({ kind, address, expected, actual });
    }
  }
  const revised = new ExcelJS.Workbook();
  await revised.xlsx.readFile(path.join(fixtureDirectory, '示例甲标签模板.xlsx'));
  revised.worksheets[0].name = 'QA 新版标签';
  const revisedFile = path.join(profile, 'phase12-revised-label.xlsx');
  await revised.xlsx.writeFile(revisedFile);
  await click('.nav-item[data-page="templates"]');
  await waitFor("Boolean(document.querySelector('#replace-template'))");
  selections.push({ canceled: false, filePaths: [revisedFile] });
  await click('#replace-template');
  await waitFor("Boolean(document.querySelector('#template-config [data-save]'))");
  assert.equal(await run(`[...document.querySelectorAll('#template-config .template-editor details')]
    .find(details => details.querySelector('summary').textContent === '送货单位').querySelector('select').value`), 'sender');
  await click('#template-config [data-save]');
  await waitFor("document.querySelector('#toast').textContent.includes('新版模板已保存')");
  const db = new DatabaseSync(path.join(app.getPath('userData'), 'data', 'delivery-notes.sqlite'), { readOnly: true });
  try {
    for (const [table, column, jsonPath] of [
      ['delivery_notes', 'info_json', '$.partners.sender'],
      ['label_batches', 'metadata_json', '$.business.context.sender']
    ]) {
      const sql = `SELECT json_extract(${column}, ?) value FROM ${table} WHERE output_path LIKE ?`;
      const kind = table === 'delivery_notes' ? 'note' : 'label';
      for (const [index, sender] of senders.entries()) {
        const record = JSON.parse(db.prepare(sql).get(jsonPath, `%phase12-sender-${index}-${kind}.xlsx`).value);
        assert.deepEqual([record.name, record.address, record.contact, record.phone],
          [sender, `QA 库房 ${index}`, `QA 联系 ${index}`, `+86-021-000${index}`]);
      }
    }
    assert.equal(db.prepare("SELECT count(DISTINCT template_version_id) count FROM label_batches WHERE output_path LIKE '%phase12-sender-%'").get().count, 1);
    assert.equal(db.prepare("SELECT count(DISTINCT template_version_id) count FROM delivery_notes WHERE output_path LIKE '%phase12-sender-%'").get().count, 1);
  } finally { db.close(); }
  return { senderCount: senders.length, workbookValues: matrix, snapshotsVerified: true, revisedWorksheet: 'QA 新版标签' };
}

async function verifyDynamicCopies({ run, click, waitFor, capture }) {
  await run("document.querySelector('#clear-selection').click()");
  const reports = [];
  for (const added of [1, 5, 20]) {
    const fixture = new ExcelJS.Workbook();
    await fixture.xlsx.readFile(source);
    const sheet = fixture.worksheets[0];
    const start = sheet.columnCount + 1;
    const key = `QA 数字 ${added}`;
    for (let index = 0; index < added; index++) {
      sheet.getCell(1, start + index).value = index === 0 ? key : `QA 扩展 ${added}-${index}`;
      sheet.eachRow((row, number) => {
        if (number > 1) row.getCell(start + index).value = index === 0 ? number : `QA-${number}`;
      });
    }
    const filename = `dynamic-${added}.xlsx`;
    const fixtureFile = path.join(profile, filename);
    await fixture.xlsx.writeFile(fixtureFile);
    selections.push({ canceled: false, filePaths: [fixtureFile] });
    await click('.nav-item[data-page="import"]');
    await click('#select-file');
    await waitFor("!document.querySelector('#import-result').classList.contains('hidden') && Boolean(document.querySelector('#confirm-import:enabled'))");
    await click('#confirm-import');
    await waitFor("document.querySelector('#message-dialog').open");
    await click('#message-confirm');
    await waitFor(`[...document.querySelector('#batch-filter').options].some(option => option.text.startsWith(${JSON.stringify(filename)}))`);
    await click('.nav-item[data-page="delivery"]');
    await run(`(() => {
      const select = document.querySelector('#batch-filter');
      select.value = [...select.options].find(option => option.text.startsWith(${JSON.stringify(filename)})).value;
      select.dispatchEvent(new Event('input'));
    })()`);
    await waitFor(`document.querySelector('#delivery-body tr[data-id]')?.textContent.includes(${JSON.stringify(filename)})`);
    const edit = async action => {
      await run(`(() => {
        const select = document.querySelector('dialog[open] [data-column]');
        select.value = ${JSON.stringify(key)};
        select.dispatchEvent(new Event('change'));
        document.querySelector('dialog[open] [data-value]').value = ${JSON.stringify(action)};
      })()`);
      assert.equal(await run("document.querySelector('dialog[open] [data-type]').value"), 'number');
      await click('dialog[open] [data-action=edit]');
      await waitFor("!document.querySelector('dialog[open] [data-action=edit]')");
    };
    await click('#delivery-body tr[data-id] .edit');
    await run(`(() => {
      const fields = [...document.querySelectorAll('dialog[open] [data-field-key]')];
      const input = fields.find(entry => entry.dataset.fieldKey === ${JSON.stringify(key)});
      if (input?.type !== 'number') throw new Error('Numeric row editor field missing');
      input.value = '93';
    })()`);
    await click('dialog[open] button[type=submit]');
    await waitFor(`[...document.querySelector('#delivery-body tr[data-id]').cells].some(cell => cell.dataset.master === ${JSON.stringify('import:' + key)} && cell.textContent === '93')`);
    await click('#delivery-body tr[data-id]:nth-child(1) .row-check');
    await click('#delivery-body tr[data-id]:nth-child(2) .row-check');
    await click('#dynamic-fields');
    await edit('99');
    await click('#dynamic-fields');
    await run(`(() => {
      const select = document.querySelector('dialog[open] [data-column]');
      select.value = ${JSON.stringify(key)};
      select.dispatchEvent(new Event('change'));
    })()`);
    await click('dialog[open] [data-action=desc]');
    await waitFor(`[...document.querySelector('#delivery-body tr[data-id]').cells].some(cell => cell.dataset.master === ${JSON.stringify('import:' + key)} && cell.textContent === '99')`);
    await click('#dynamic-fields');
    await run(`(() => {
      const select = document.querySelector('dialog[open] [data-column]');
      select.value = ${JSON.stringify(key)};
      select.dispatchEvent(new Event('change'));
      document.querySelector('dialog[open] [data-operator]').value = 'equal';
      document.querySelector('dialog[open] [data-filter]').value = '99';
    })()`);
    await click('dialog[open] [data-action=filter]');
    await waitFor("document.querySelector('#filtered-count').textContent === '2'");
    fs.writeFileSync(path.join(profile, `dynamic-${added}-filtered.png`), (await capture()).toPNG());
    await click('#clear-selection');
    await click('#reset-filters');
    reports.push({ added, singleEdit: true, batchEdit: true, numericSort: true, numericFilter: true });
  }
  const backup = path.join(profile, 'dynamic-restore.sqlite');
  exportsTo.push({ canceled: false, filePath: backup });
  await click('.nav-item[data-page="database"]');
  await click('#backup-database');
  await waitFor("document.querySelector('#toast').textContent.includes('备份完成') && !document.querySelector('.workspace').inert");
  const saved = new DatabaseSync(backup, { readOnly: true });
  try {
    const edits = saved.prepare("SELECT count(*) AS total FROM delivery_items WHERE json_extract(metadata_json, '$.dynamicValues') IS NOT NULL").get();
    assert.equal(edits.total, 6);
  } finally { saved.close(); }
  selections.push({ canceled: false, filePaths: [backup] });
  await click('#restore-database');
  await waitFor("document.querySelector('#toast').textContent.includes('恢复成功') && !document.querySelector('.workspace').inert");
  return { reports, backupRestore: true };
}

require('../src/main/main');
