'use strict';

const { app, dialog } = require('electron');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const ExcelJS = require('exceljs');
const XLSX = require('xlsx');
const JSZip = require('jszip');
const { PNG } = require('pngjs');
const decode = require('jsqr');
const base = path.resolve(__dirname, '../qa-output');
const dir = fs.mkdtempSync(path.join(base, 'phase121-'));
if (app.isPackaged) throw new Error('Development QA only');
app.setPath('appData', dir);
const source = process.env.QA_LATEST;
const templates = process.env.PHASE10_TEMPLATE_DIRECTORY;
const open = [], save = [];
dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [open.shift()] });
dialog.showSaveDialog = async () => ({ canceled: false, filePath: save.shift() });
dialog.showMessageBox = async () => ({ response: 1 });
const report = { rounds: [], scans: [], outputs: [], failures: [] };
const log = () => fs.writeFileSync(path.join(dir, 'report.json'), JSON.stringify(report, null, 2));
const dbFile = () => path.join(app.getPath('userData'), 'data', 'delivery-notes.sqlite');
function query(sql, ...params) {
  const db = new DatabaseSync(dbFile(), { readOnly: true });
  try { return db.prepare(sql).all(...params); } finally { db.close(); }
}
function inject(sql) {
  assert.ok(dbFile().startsWith(dir + path.sep));
  const db = new DatabaseSync(dbFile());
  try { db.exec(sql); } finally { db.close(); }
}
const active = () => query(`SELECT * FROM import_batches WHERE id=(SELECT json_extract(value_json,'$')
  FROM app_settings WHERE key='internal.activeMaster')`)[0];
let stage;
app.on('web-contents-created', (_, contents) => {
  contents.on('console-message', event => { if (event.level === 'error') report.failures.push(event.message); });
  contents.once('did-finish-load', async () => {
    try {
      await exercise(contents);
      assert.deepEqual(report.failures, []);
      report.status = 'passed';
      log();
      console.log(dir);
      app.quit();
    } catch (e) {
      report.status = 'failed';
      report.failures.push({ stage, error: e.stack });
      log();
      console.error(dir, stage, e);
      fs.writeFileSync(path.join(dir, 'failure.png'), (await contents.capturePage()).toPNG());
      app.exit(1);
    }
  });
});

async function exercise(contents) {
  const run = js => contents.executeJavaScript(js, true);
  await run('window.q = s => document.querySelector(s); window.qa = s => [...document.querySelectorAll(s)]; true');
  const click = selector => run(`(() => {
    const el = q(${JSON.stringify(selector)});
    if (!el || el.disabled || !el.getClientRects().length) throw Error('Unavailable: ' + ${JSON.stringify(selector)});
    el.click();
  })()`);
  const page = name => click('[data-page="' + name + '"]');
  const wait = async js => {
    for (let i=0; i<400; i++) {
      if (await run('Boolean(' + js + ')')) return;
      await new Promise(resolve => setTimeout(resolve, 30));
    }
    throw new Error(js + ' ' + await run("q('#toast').textContent"));
  };
  async function scan(name, screenshot = false) {
    const text = await run(`[document.body.innerText, ...qa('option, summary, legend, [aria-label], [placeholder], [title]').map(n =>
      [n.matches('option,summary,legend') ? n.textContent : '', n.getAttribute('title'), n.getAttribute('aria-label'), n.placeholder].join(' '))].join('\\n')`);
    const internal = /\b(?:import:|[a-z]+(?:[A-Z][a-z]+)+|(?:deleted|created|updated)_at|[a-z]+_(?:id|json|name)|SQLITE_\w+|TypeError|ReferenceError|undefined|NaN|UNIQUE constraint|Error invoking)\b/g;
    const allowed = new Set(['JavaScript','SheetJS','ExcelJS', ...report.rounds.at(-1)?.headers || []]);
    assert.deepEqual((text.replaceAll(dir, '').match(internal) || []).filter(s => !allowed.has(s)), [], name);
    report.scans.push(name);
    if (screenshot) {
      await run('new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))');
      fs.writeFileSync(path.join(dir, name + '.png'), (await contents.capturePage()).toPNG());
    }
  }

  const sourceSheet = (await new ExcelJS.Workbook().xlsx.readFile(source)).worksheets[0];
  const headers = sourceSheet.getRow(1).values.slice(1).filter(Boolean);
  assert.equal(headers.length, 23);
  async function fixture(name, keys) {
    const book = new ExcelJS.Workbook(), ws = book.addWorksheet('业务数据');
    ws.addRow(keys);
    const values = keys.map((key,i) => ({
      序号: '0007', 材料名称: name, 生产日期: new Date('2026-12-10T00:00Z'), 启用: true, 数量: 12, '数量（PCS）': 13,
      张数: 4, 净重: 8.5, 毛重: 11, 物料名称: name, 批次号: '旧批次', 替换列: '新批次'
    })[key] ?? '列' + i);
    ws.addRow(values); ws.addRow(values);
    const file = path.join(dir, name + '.xlsx');
    await book.xlsx.writeFile(file);
    return file;
  }
  async function verify(file, template, snapshot = false) {
    const ws = (await new ExcelJS.Workbook().xlsx.readFile(file)).worksheets[0];
    const actual = [];
    ws.getRow(1).eachCell(cell => { if (cell.text) actual.push({ header: cell.text, column: cell.col }); });
    const labels = actual.map(({ header, column }) => actual.filter(f => f.header === header).length > 1
      ? header + '（' + ws.getColumn(column).letter + '列）' : header);
    const batch = active();
    assert.equal(batch.source_name, path.basename(file));
    const fields = JSON.parse(batch.metadata_json).worksheets[0].fields;
    assert.deepEqual(fields.map(({header,column}) => ({header,column})), actual);
    assert.equal(new Set(fields.map(f => f.key)).size, fields.length);
    await wait("q('#delivery-body tr[data-id]')?.textContent.includes(" + JSON.stringify(path.basename(file)) + ")");
    if (template) await wait("q('.template-editor [aria-label=二维码字段]')");
    const lists = await run(`(() => {
      const options = s => qa(s).filter(n => n.value).map(n => n.text);
      const lists = {
        headings: qa('[data-imported-column]').map(n=>n.textContent),
        search: options('#search-field option')
      };
      q('#configure-columns').click();
      lists.layout = qa('dialog[open] .form-grid label').map(n=>n.textContent);
      q('dialog[open]').close();
      q('#dynamic-fields').click();
      lists.bulkSortFilter = options('dialog[open] [data-column] option');
      q('dialog[open]').close();
      q('#delivery-body .edit').click();
      lists.edit = qa('dialog[open] [data-field-key]').map(n=>n.parentElement.firstChild.textContent);
      q('dialog[open]').close();
      if (${Boolean(template)}) {
        lists.mapping = [...q('.template-editor [aria-label=来源字段]').querySelectorAll('optgroup[label=当前总表] option')].map(n=>n.text);
        lists.qr = options('.template-editor [aria-label=二维码字段] optgroup[label=当前总表] option');
        const type = q('.template-editor details select');
        const old = type.value;
        for (const kind of ['master','sum']) {
          type.value = kind; type.dispatchEvent(new Event('change'));
          lists[kind] = [...type.closest('details').querySelectorAll('select')[1].options].filter(n=>n.value).map(n=>n.text);
        }
        type.value = old; type.dispatchEvent(new Event('change'));
      }
      return lists;
    })()`);
    for (const [which, list] of Object.entries(lists)) assert.deepEqual(list, labels, which);
    report.rounds.push({ name: batch.source_name, headers: actual.map(f=>f.header), checks: Object.keys(lists) });
    log();
    if (snapshot) await scan('master-' + report.rounds.length, true);
  }
  async function upload(file, mode = 'ok') {
    stage = path.basename(file) + ' ' + mode;
    const previous = active();
    open.push(file);
    await page('import');
    await run("q('#toast').textContent=''");
    await click('#select-file');
    if (mode === 'corrupt') {
      await wait("q('#toast').textContent.includes('文件')");
      await scan('error', true);
    } else {
      await wait("!q('#import-result').classList.contains('hidden') && q('#confirm-import:enabled') && q('#import-result h2').textContent===" + JSON.stringify(path.basename(file)));
      await click('#confirm-import');
      if (previous) {
        await wait("q('#message-dialog').open");
        if (mode === 'rollback') inject("CREATE TRIGGER reject_mapping BEFORE INSERT ON current_template_sources BEGIN SELECT RAISE(ABORT,'qa'); END");
        await click(mode === 'cancel' ? '#message-dialog [value=cancel]' : '#message-confirm');
        if (mode === 'rollback') {
          await wait("q('#toast').textContent.length>0");
          inject('DROP TRIGGER reject_mapping');
        }
      }
    }
    if (mode !== 'ok') {
      assert.equal(active().id, previous.id);
      assert.equal(query('SELECT count(*) n FROM import_batches WHERE source_name=?',path.basename(file))[0].n,0);
      report[mode] = true;
      return;
    }
    await wait("q('#batch-filter').options[1]?.text.startsWith(" + JSON.stringify(path.basename(file)) + ")");
    await page('delivery');
  }
  const cases = [
    ['示例甲','delivery_note','material','B5','remark','N5'],
    ['示例甲','label','productName','B3','material','B6'],
    ['示例丙','delivery_note','productName','B4','warehouse','D4'],
    ['示例丙','label','productName','B4','specification','B5'],
    ['示例乙','delivery_note','productName','B5','remark','O5'],
    ['示例乙','label','productName','D7','productionBatch','B6']
  ];
  const title = ([company,kind]) => company + (kind === 'label' ? '标签' : '送货单') + '模板';
  async function bind(key, header, date) {
    const rule = '.template-editor details[data-target=' + key + ']';
    await run(`(() => {
      const row=q('${rule}'); row.open=true;
      const [type, field, format]=row.querySelectorAll('select');
      type.value='master'; type.dispatchEvent(new Event('change'));
      field.value=${JSON.stringify('import:'+header)}; field.dispatchEvent(new Event('change'));
      if (!field.value) throw Error('missing field');
      format.value='${date ? 'YYYYMMDD' : ''}';
    })()`);
  }
  async function selectTemplate(item) {
    await page('templates');
    await run(`qa('#template-list button').find(n=>n.textContent==='${title(item)}').click()`);
    await wait(`q('#template-config h3')?.textContent.startsWith('${title(item)} ·')`);
  }
  async function createTemplate(item) {
    stage = title(item);
    open.push(path.join(templates, title(item)+'.xlsx'));
    await run("q('#import-kind').value='" + item[1] + "'");
    await click('#import-template');
    await wait("q('#confirm-template-import') && q('#template-config h3').textContent.startsWith('"+title(item)+".xlsx')");
    await bind(item[2], '材料名称');
    await bind(item[4], '批次号');
    if (title(item)==='示例乙标签模板') await run("q('[aria-label=二维码字段]').value='import:材料名称'");
    await scan(title(item), true);
    await click('#confirm-template-import');
    await wait("q('#message-dialog[open] input')");
    await click('#message-confirm');
    await wait("q('.preview-version') && !q('#confirm-template-import')");
  }
  async function generate(item, expected, previous = false) {
    stage = 'generate ' + title(item);
    await page('delivery');
    await run("q('#clear-selection').click()");
    await click('#delivery-body .row-check');
    const kind = item[1] === 'label' ? 'label' : 'note';
    await click(kind === 'label' ? '#generate-labels' : '#generate-note');
    await wait(`q('#${kind}-dialog').open`);
    await run(`(() => { const s=q('#${kind}-company-select');s.selectedIndex=1;s.dispatchEvent(new Event('change')); })()`);
    await wait(`qa('#${kind}-version-select option').some(n=>n.text.includes('${title(item)}'))`);
    await run(`(() => {
      const s=q('#${kind}-version-select');
      s.value=[...s.options].find(n=>n.text.includes('${title(item)}')).value;
      s.dispatchEvent(new Event('change'));
      for (const id of ['recipient-contact','sender-contact','sender-name','note-address']) q('#'+id).value='验收';
    })()`);
    await wait(`!q('#${kind}-form .dialog-actions .primary-button').disabled`);
    await scan('generate-' + kind + '-' + title(item), true);
    await click('#'+kind+'-form .dialog-actions .primary-button');
    await wait(`q('.workbook-dialog[open] [data-act=export]:enabled') || q('#${kind}-error').textContent`);
    assert.equal(await run(`q('#${kind}-error').textContent`), '');
    const file = path.join(dir, (previous ? 'before-' : 'after-') + title(item)+'.xlsx');
    save.push(file);
    await click('.workbook-dialog [data-act=export]');
    await wait("q('.workbook-dialog[open] [data-act=export]').hidden && q('.workbook-dialog table')");
    await scan('preview-' + title(item), true);
    await click('.workbook-dialog [data-act=close]');
    const book = XLSX.readFile(file);
    const sheet = book.Sheets[book.SheetNames[0]];
    assert.equal(sheet[item[3]]?.v, expected);
    const fu = title(item) === '示例乙标签模板';
    assert.equal(sheet[item[5]]?.v, previous ? '旧批次' : fu ? '20261211' : '新批次');
    if (fu) {
      const zip = await JSZip.loadAsync(fs.readFileSync(file));
      assert.match(await zip.file('xl/worksheets/sheet1.xml').async('string'), /<headerFooter scaleWithDoc="0" alignWithMargins="0"\/>/);
      const png = PNG.sync.read(await zip.file(/^xl\/media\/.*png$/)[0].async('nodebuffer'));
      const qr = decode(new Uint8ClampedArray(png.data), png.width, png.height);
      assert.equal(qr.data, '材料名称：' + expected);
    }
    report.outputs.push(file);
    log();
    return file;
  }

  await page('database');
  await wait("q('#recycle-status').textContent.includes('为空')");
  assert.equal(await run("q('#empty-recycle').disabled"), true);
  async function previewSources(file) {
    await page('templates');
    if (!await run("Boolean(q('.company-row.active'))")) {
      await click('#create-company');
      await run("q('#message-fields input').value='验收公司'");
      await click('#message-confirm');
      await wait("q('.company-row.active')");
    }
    open.push(path.join(templates,'示例乙标签模板.xlsx'));
    await run("q('#import-kind').value='label'");
    await click('#import-template');
    await wait("q('#confirm-template-import')");
    await page('delivery');
    await verify(file, true, true);
  }
  await upload(source);
  await previewSources(source);
  const baseKeys = [...headers.filter(k=>!['客户名称','送货单位'].includes(k)), '启用','数量','批次号'];
  const first = await fixture('初始', baseKeys);
  await upload(first);
  await previewSources(first);
  await page('templates');
  await run(`(() => {
    const row=q('.template-editor details');
    const [type,field] = row.querySelectorAll('select');
    row.open = true;
    for (const source of ['master','sum','sender','recipient','constant','manual','original','system']) {
      type.value = source; type.dispatchEvent(new Event('change'));
      if (type.value !== source) throw Error('missing source');
      if (['master','sum'].includes(source) && field.options.length!==importedColumns.length+1) throw Error('field count');
      if (['sender','recipient'].includes(source) && field.options.length!==5) throw Error('partner options');
      if (source==='system' && field.options.length!==4) throw Error('system options');
    }
  })()`);
  await scan('source-types',true);
  await page('templates');
  for (const item of cases) await createTemplate(item);
  const fu = cases.at(-1);
  const old = await generate(fu, '初始', true);
  await upload(await fixture('取消', ['测试取消']), 'cancel');
  const bad = path.join(dir, '损坏.xlsx');
  fs.writeFileSync(bad, 'not a workbook');
  await upload(bad, 'corrupt');
  await upload(await fixture('回滚', ['事务回滚']), 'rollback');
  for (const count of [1,5,20]) {
    const keys = [...baseKeys].reverse().concat(Array.from({length:count},(_,i)=>'新增'+i));
    const file = await fixture('增加'+count, keys);
    await upload(file);
    await verify(file, true, true);
    assert.equal(query("SELECT count(*) n FROM current_template_sources WHERE missing_json='[]' AND batch_id=?", active().id)[0].n,6);
  }
  const changed = await fixture('新总表', ['外部编号','物料编码','数量（PCS）','材料钢卷号','用途-产品件号','物料编码',
    'ExternalID','特殊<>&#','材料名称','生产日期','替换列','净重','毛重','数量','启用','张数','单位']);
  await upload(changed);
  await verify(changed, true, true);
  const states = query('SELECT * FROM current_template_sources WHERE batch_id=?',active().id);
  assert.equal(states.length,6);
  for (const row of states) assert.equal(JSON.parse(row.missing_json).length,1);
  for (const item of cases) {
    stage = 'remap ' + title(item);
    await selectTemplate(item);
    await wait("q('.template-editor').textContent.includes('数据来源已不存在')");
    assert.equal(await run(`q('details[data-target=${item[2]}] select:nth-of-type(1)').value`), 'master');
    assert.equal(await run(`qa('details[data-target=${item[2]}] select')[1].value`), 'import:材料名称');
    assert.equal(await run("qa('.template-editor option').some(n=>n.text==='批次号' || n.value==='import:批次号')"),false);
    if (item === fu) await scan('missing', true);
    await bind(item[4], item === fu ? '生产日期' : '替换列', item === fu);
    await run("q('#toast').textContent=''");
    await click('#save-template-mapping');
    await wait("q('#toast').textContent.includes('映射已保存为新版本')");
  }
  stage = 'typed edit';
  await page('delivery');
  await click('#delivery-body .edit');
  await scan('edit', true);
  await run(`(() => {
    for (const [key,value] of [['材料名称','编辑后'],['生产日期','2026-12-11'],['启用','false'],['净重','9.75']]) {
      const control = q('dialog[open] [data-field-key="'+key+'"]');
      control.value=value;
    }
    q('dialog[open] form').requestSubmit();
  })()`);
  await wait("q('#delivery-body tr').textContent.includes('编辑后')");
  const rows = query('SELECT metadata_json FROM delivery_items WHERE batch_id=? ORDER BY row_number',active().id);
  assert.equal(rows.length,2);
  assert.equal(JSON.parse(rows[0].metadata_json).dynamicValues.生产日期,'2026-12-11');
  assert.equal(JSON.parse(rows[0].metadata_json).dynamicValues.启用,false);
  assert.equal(JSON.parse(rows[0].metadata_json).dynamicValues.净重,9.75);
  assert.equal(JSON.parse(rows[1].metadata_json).dynamicValues, undefined);
  for (const item of cases) await generate(item, '编辑后');
  await page('delivery');
  await click('#delivery-body tr:nth-child(2) .one-delete');
  await click('#message-confirm');
  await wait("qa('#delivery-body tr[data-id]').length===1");
  await page('partners');
  await click('#partners-page [data-new]');
  async function partner(name) {
    await run(`(() => {
      const form=q('dialog[open] form'); form.elements.name.value='${name}'; form.elements.sender.checked=true;
      form.requestSubmit();
    })()`);
    await wait(`q('#partners-page [data-results]').textContent.includes('${name}')`);
  }
  await partner('往来测试');
  await run("qa('#partners-page details').find(n=>n.textContent.includes('往来测试')).querySelector('button').click()");
  await scan('partner-edit', true);
  await partner('单位更新');
  await run("qa('#partners-page details').find(n=>n.textContent.includes('单位更新')).querySelector('.danger').click()");
  await click('#message-confirm');
  await wait("!q('#partners-page [data-results]').textContent.includes('单位更新')");
  await click('#partners-page [data-new]');
  await partner('单位更新');
  await selectTemplate(fu);
  await click('#toggle-template');
  await click('#message-confirm');
  await wait("!q('#toggle-template')");
  await page('database');
  await wait("!q('#empty-recycle').disabled");
  await click('#empty-recycle');
  await wait("q('#message-dialog').open");
  assert.equal(await run("document.activeElement.value"),'cancel');
  await scan('recycle-confirm',true);
  await click('#message-dialog [value=cancel]');
  await wait("!q('#empty-recycle').disabled");
  assert.equal(query('SELECT count(*) n FROM delivery_items WHERE deleted_at IS NOT NULL')[0].n,1);
  await click('#empty-recycle');
  await wait("q('#message-dialog').open");
  await click('#message-confirm');
  await wait("q('#recycle-backup').textContent.includes('已永久删除 2 条')");
  assert.equal(query('SELECT count(*) n FROM delivery_items WHERE deleted_at IS NOT NULL')[0].n,0);
  assert.equal(query('SELECT count(*) n FROM trading_partners WHERE deleted_at IS NOT NULL')[0].n,0);
  assert.equal(query('SELECT count(*) n FROM excel_templates WHERE is_active=0')[0].n,1);
  assert.deepEqual(query('PRAGMA foreign_key_check'),[]);
  assert.equal(query('PRAGMA integrity_check')[0].integrity_check,'ok');
  const backup = path.join(path.dirname(dbFile()),query('SELECT file_name FROM database_backups ORDER BY created_at DESC LIMIT 1')[0].file_name);
  assert.ok(fs.existsSync(backup));
  report.recycle = { removed: 2, protected: 1, backup };
  await scan('recycle-done',true);
  await page('records');
  await wait("qa('#history-list [data-action=preview]').length>=7");
  await run("qa('#history-list [data-action=preview]').at(-1).click()");
  await wait("q('.workbook-dialog[open] table')");
  await scan('history-preview',true);
  await click('.workbook-dialog [data-act=close]');
  const again = path.join(dir,'history.xlsx');
  save.push(again);
  await run("qa('#history-list [data-action=export]').at(-1).click()");
  await wait("q('#toast').textContent.includes('history.xlsx')");
  assert.deepEqual(fs.readFileSync(old),fs.readFileSync(again));
  await page('database');
  open.push(backup);
  await click('#restore-database');
  await wait("q('#toast').textContent.includes('恢复成功') && !q('.workspace').inert");
  assert.equal(query('SELECT count(*) n FROM delivery_items WHERE deleted_at IS NOT NULL')[0].n,1);
  await page('templates');
  await wait("q('.company-row')");
  await click('.company-row .row-select');
  await wait("qa('#template-list button').length===5");
  await selectTemplate(cases[1]);
  await verify(changed, true);
  let seed = 121;
  const random = max => ((seed = (Math.imul(seed,1664525)+1013904223)>>>0) % max);
  for (let i=0;i<100;i++) {
    const keys = ['材料名称','替换列','生产日期','ExternalID','物料编码', '编号'+i, '净重','用途-产品件号'];
    for (let n=random(22);n>0;n--) keys.push(['特殊（PCS）','批次号','备注','A & B','物料编码','值'+n][random(6)]);
    for (let n=keys.length-1;n>0;n--) { const j=random(n+1); [keys[n],keys[j]]=[keys[j],keys[n]]; }
    const file = await fixture('random-'+i,keys);
    await upload(file);
    await verify(file, true);
  }
  report.randomRounds=100;
  await page('database');
  await wait("!q('#empty-recycle').disabled");
  await click('#empty-recycle');
  await wait("q('#message-dialog').open");
  await click('#message-confirm');
  await wait("q('#recycle-backup').textContent.includes('已永久删除 2 条')");
  assert.equal(query('SELECT count(*) n FROM delivery_items WHERE deleted_at IS NOT NULL')[0].n,0);
  for (const name of ['delivery','settings','records','templates','database','partners','import']) {
    await page(name);
    await new Promise(resolve => setTimeout(resolve, 200));
    await scan(name,true);
  }
  assert.deepEqual(open,[]);
  assert.deepEqual(save,[]);
}
require('../src/main/main');
