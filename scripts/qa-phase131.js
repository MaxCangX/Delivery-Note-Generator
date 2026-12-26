'use strict';

const { app, dialog } = require('electron');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { DatabaseSync } = require('node:sqlite');
const ExcelJS = require('exceljs');
const XLSX = require('xlsx');
const base = path.resolve(__dirname, '../qa-output');
fs.mkdirSync(base, {recursive:true});
const restart = process.env.QA_MEMORY_RESTART;
const dir = restart ? fs.realpathSync(restart) : fs.mkdtempSync(path.join(base, 'phase131-'));
assert.equal(path.dirname(dir),fs.realpathSync(base));
assert.match(path.basename(dir),/^phase131-[a-zA-Z0-9]+$/);
if (app.isPackaged) throw new Error('Development QA only');
app.setPath('appData', dir);
const source = process.env.QA_MASTER_WORKBOOK;
const templates = process.env.PHASE10_TEMPLATE_DIRECTORY;
const open = [], save = [];
dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [open.shift()] });
dialog.showSaveDialog = async () => ({ canceled: false, filePath: save.shift() });
dialog.showMessageBox = async () => ({ response: 1 });
const report = { rounds: [], scans: [], outputs: [], failures: [] };
const log = () => fs.writeFileSync(path.join(dir, restart ? 'restart.json' : 'report.json'), JSON.stringify(report, null, 2));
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
  const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));
  const capture = async name => {
    await sleep(300);
    fs.writeFileSync(path.join(dir, name + '.png'), (await contents.capturePage()).toPNG());
  };
  const memory = () => query(`SELECT a.*,h.is_default preferred,h.id handler,h.name,h.uses count,h.last_used recent,h.deleted_at removed
    FROM delivery_addresses a LEFT JOIN delivery_handlers h ON h.address_id=a.id ORDER BY a.id,h.id`);
  const address = '演示园区（东门） A & B-08 号楼 ' + '测试仓储中心'.repeat(8) + ' 2 层';
  const other = '演示园区（西门） 3 号楼';
  const companies = ['示例甲','示例乙','示例丙','自定义'];
  const names = companies.map(label => '验收' + label);
  async function master(file, replace) {
    await page('import');
    open.push(file);
    await click('#select-file');
    await wait("q('#confirm-import:enabled')");
    await click('#confirm-import');
    if (replace) {
      await wait("q('#message-dialog[open]')");
      await click('#message-confirm');
    }
    await wait("q('#import-result').classList.contains('hidden')");
  }
  async function select(i) {
    await run(`(()=>{const s=q('#note-company-select');s.value=[...s.options].find(o=>o.text==='${names[i]}').value;
      s.dispatchEvent(new Event('change'))})()`);
    await wait("q('#note-form .dialog-actions .primary-button:enabled')");
  }
  async function start(i=0) {
    await page('delivery');
    await wait("q('#delivery-body tr[data-id]')");
    await run("q('#clear-selection').click()");
    await click('#delivery-body tr[data-id] .row-check');
    await click('#generate-note');
    await wait("q('#note-dialog[open]')");
    await select(i);
  }
  async function choose(text, expected, screenshot=false) {
    await click('#note-address');
    await run(`q('#note-address').value='${text.slice(0,9)}'; q('#note-address').dispatchEvent(new Event('input'))`);
    await wait("q('#note-address-options [role=option]')");
    if (screenshot) await capture('generation');
    await run("for (const key of ['ArrowDown','Enter']) q('#note-address').dispatchEvent(new KeyboardEvent('keydown',{key}))");
    assert.equal(await run("q('#note-address').value"), text);
    assert.equal(await run("q('#recipient-contact').value"), expected);
  }
  if (restart) {
    assert.deepEqual(JSON.parse(JSON.stringify(memory())), JSON.parse(fs.readFileSync(path.join(dir,'expected.json'))));
    await start();
    await choose(address,'经办乙');
    await choose('演示园区（南门） 3 号楼','经办丁');
    await select(1);
    assert.deepEqual(await run("[q('#note-address').value,q('#recipient-contact').value]"),[address,'经办戊']);
    await select(0);
    assert.deepEqual(await run("[q('#note-address').value,q('#recipient-contact').value]"),['一号仓','张三']);
    report.restart = true;
    return;
  }
  stage = 'setup';
  await master(source);
  const custom = new ExcelJS.Workbook(), sheet = custom.addWorksheet('送货单');
  sheet.getRow(1).values = ['送货地址',''];
  sheet.getRow(2).values = ['收货经手人',''];
  sheet.getRow(4).values = ['Quantity','Item name','Item code'];
  sheet.getCell('A9').value = '数量合计';
  const customFile = path.join(dir,'custom.xlsx');
  await custom.xlsx.writeFile(customFile);
  await page('partners');
  for (const [index,name] of [names[0],'测试供货甲','测试供货乙'].entries()) {
    await click('#partners-page [data-new]');
    await run(`(()=>{const f=q('dialog[open] form');f.elements.name.value='${name}';
      f.elements.${index ? 'sender' : 'recipient'}.checked=true;f.requestSubmit()})()`);
    await wait("q('#partners-page [data-results]').textContent.includes('"+name+"')");
  }
  await page('templates');
  for (const [i,name] of names.entries()) {
    stage = name;
    await click('#create-company');
    await wait("q('#message-dialog[open] input')");
    await run("q('#message-dialog input').value='"+name+"'");
    await click('#message-confirm');
    await wait("q('.company-row.active .row-select')?.textContent==='"+name+"'");
    open.push(i===3 ? customFile : path.join(templates, companies[i]+'送货单模板.xlsx'));
    await click('#import-template');
    await wait("q('#confirm-template-import')");
    await click('#confirm-template-import');
    await wait("q('#message-dialog[open] input')");
    await click('#message-confirm');
    await wait("q('.preview-version') && !q('#confirm-template-import')");
  }
  const fill = (a,h) => run(`q('#note-address').value=${JSON.stringify(a)};q('#recipient-contact').value=${JSON.stringify(h)};true`);
  const sender = name => run(`(()=>{const s=q('#note-form [data-generation-partners] select');
    s.value=[...s.options].find(o=>o.text==='测试供货${name}').value;s.dispatchEvent(new Event('change'))})()`);
  async function preview() {
    await run("q('#note-form').requestSubmit()");
    await wait("q('.workbook-dialog[open] [data-act=export]:enabled') || q('#note-error').textContent");
    assert.equal(await run("q('#note-error').textContent"), '');
    await wait("q('.workbook-dialog[open] table')");
    return run("q('.workbook-canvas').textContent");
  }
  async function generate(i,a,h) {
    const file = path.join(dir,'note-'+report.outputs.length+'.xlsx');
    const text = await preview();
    save.push(file);
    await run("q('.workbook-dialog [data-act=export]').click();q('.workbook-dialog [data-act=export]').click()");
    await wait("q('.workbook-dialog[open] [data-act=export]').hidden");
    await click('.workbook-dialog [data-act=close]');
    const book = XLSX.readFile(file);
    const values = XLSX.utils.sheet_to_csv(book.Sheets[book.SheetNames[0]]);
    for (const field of [a,h].filter(Boolean)) {
      assert.equal(text.includes(field),i!==2,'preview '+i+' '+field);
      assert.equal(values.includes(field),i!==2,'xlsx '+i+' '+field);
    }
    const notes = query('SELECT * FROM delivery_notes ORDER BY rowid');
    assert.equal(notes.length, report.outputs.length+1);
    const last = notes.at(-1);
    assert.deepEqual([last.customer_address,last.recipient_contact],[a,h]);
    const snapshot = JSON.parse(last.info_json).partners.recipient;
    assert.deepEqual([snapshot.address,snapshot.contact],[a,h]);
    report.outputs.push({ template: companies[i], file, id:last.id });
    log();
  }
  stage='first';
  await start();
  await sender('甲');
  await fill(' '+address+' ','经办甲');
  await generate(0,address,'经办甲');
  stage='repeat';
  await start();
  await sender('乙');
  await wait("q('#toast.hidden')");
  await choose(address,'经办甲',true);
  await sender('乙');
  await capture('autofill');
  await generate(0,address,'经办甲');
  assert.equal(memory().length,1);
  assert.equal(memory()[0].count,2);
  await start();
  await fill(other,'经办丙');
  await generate(0,other,'经办丙');
  await start();
  await choose(other,'经办丙');
  await choose(address,'经办甲');
  await fill(address,'经办乙');
  await generate(0,address,'经办乙');
  await start();
  await fill(address,'');
  await generate(0,address,'');
  await start();
  await fill('','经办甲');
  await generate(0,'','经办甲');
  assert.equal(memory().length,3);
  stage='isolation';
  await start();
  await choose(address,'经办乙');
  await click('#recipient-contact');
  assert.deepEqual(await run("qa('#recipient-contact-options [role=option]').map(n=>n.textContent)"),['经办乙','经办甲']);
  await click('#recipient-contact-options [role=option]:last-child');
  assert.equal(await run("q('#recipient-contact').value"),'经办甲');
  for (const i of [1,2,3]) {
    if (i!==1) await start(i);
    else await select(i);
    assert.deepEqual(await run("[q('#note-address').value,q('#recipient-contact').value]"),['','']);
    await click('#note-address');
    assert.equal(await run("q('#note-address-options').childElementCount"),0);
    await fill(address,'经办戊');
    await generate(i,address,'经办戊');
  }
  stage='cancel and rollback';
  const before = memory();
  await start();
  await fill('取消地址','未保存');
  await click('#cancel-note');
  await start();
  await fill('失败地址','未保存');
  await preview();
  assert.deepEqual(memory(),before);
  inject("CREATE TRIGGER reject_handler BEFORE INSERT ON delivery_handlers BEGIN SELECT RAISE(ABORT,'QA failure'); END");
  const failed = path.join(dir,'failed.xlsx');
  save.push(failed);
  await click('.workbook-dialog [data-act=export]');
  await sleep(600);
  assert.equal(save.length,0);
  assert.ok(!fs.existsSync(failed));
  assert.deepEqual(memory(),before);
  assert.equal(query('SELECT * FROM delivery_notes').length,report.outputs.length);
  inject('DROP TRIGGER reject_handler');
  await click('.workbook-dialog [data-act=close]');
  await wait("q('#note-dialog[open]')");
  await click('#cancel-note');
  stage='management';
  await page('partners');
  await wait("qa('#partners-page summary').some(n=>n.textContent.includes('验收示例甲'))");
  await run("qa('#partners-page summary').find(n=>n.textContent.includes('验收示例甲')).click()");
  const panel = '#partners-page details[open] .memory-panel ';
  await wait("qa('"+panel+".place').length===2");
  await wait("q('#toast.hidden')");
  await run("q('#partners-page details[open]').scrollIntoView({block:'center'})");
  await capture('management');
  const search = text => run(`q('${panel}input').value='${text}';q('${panel}input').dispatchEvent(new Event('input'))`);
  await search('经办丙');
  assert.equal(await run("qa('"+panel+".place').length"),1);
  await click(panel+'.place button:nth-last-child(2)');
  await run("q('dialog[open] textarea').value='演示园区（南门） 3 号楼';q('dialog[open] form').requestSubmit()");
  await wait("q('"+panel+".place strong')?.textContent.includes('南门')");
  await search('南门');
  await click(panel+'.memory-line:not(.place) button:nth-last-child(2)');
  await run("q('dialog[open] [name=handler]').value='经办丁';q('dialog[open] form').requestSubmit()");
  await wait("q('"+panel+"[data-places]').textContent.includes('经办丁')");
  const expected = memory();
  await click(panel+'.place button:last-child');
  await click('#message-confirm');
  await wait("!q('"+panel+".place')");
  await page('database');
  await wait("q('#recycle-templates button')");
  await click('#recycle-templates button');
  await wait("!q('#recycle-templates button')");
  assert.deepEqual(memory(),expected);
  await page('partners');
  await wait("qa('#partners-page summary').some(n=>n.textContent.includes('验收示例甲'))");
  await run("qa('#partners-page summary').find(n=>n.textContent.includes('验收示例甲')).click()");
  await wait("qa('"+panel+".place').length===2");
  await search('南门');
  await click(panel+'.memory-line:not(.place) button:last-child');
  await click('#message-confirm');
  await wait("!q('"+panel+".memory-line:not(.place)')");
  assert.equal(memory().filter(row=>row.removed).length,1);
  await page('database');
  await wait("q('#recycle-templates button')");
  await click('#recycle-templates button');
  await wait("!q('#recycle-templates button')");
  assert.deepEqual(memory(),expected);
  stage='master replacement';
  const replacement = new ExcelJS.Workbook();
  await replacement.xlsx.readFile(source);
  replacement.worksheets[0].getCell('AE1').value = '验收新增列';
  const file = path.join(dir,'replacement.xlsx');
  await replacement.xlsx.writeFile(file);
  await master(file,true);
  assert.deepEqual(memory(),expected);
  stage='backup';
  await page('database');
  const backup = path.join(dir,'backup.sqlite');
  save.push(backup);
  await click('#backup-database');
  await wait("q('#toast').textContent.includes('备份完成') && !q('.workspace').inert");
  inject("DELETE FROM delivery_handlers; DELETE FROM delivery_addresses;");
  assert.equal(memory().length,0);
  open.push(backup);
  await click('#restore-database');
  await wait("q('#toast').textContent.includes('恢复成功') && !q('.workspace').inert");
  assert.deepEqual(memory(),expected);
  assert.deepEqual(query('PRAGMA foreign_key_check'),[]);
  stage='history';
  const prior = report.outputs[2];
  const historical = query('SELECT workbook FROM generated_workbooks WHERE history_id=?',prior.id)[0];
  assert.deepEqual(Buffer.from(historical.workbook),fs.readFileSync(prior.file));
  assert.equal(query('SELECT customer_address FROM delivery_notes WHERE id=?',prior.id)[0].customer_address,other);
  await page('records');
  await wait("q('#history-list [data-action=export]')");
  const copy = path.join(dir,'copy.xlsx');
  save.push(copy);
  await run("qa('#history-list [data-action=export]').at(-3).click()");
  await wait("q('#toast').textContent.includes('copy.xlsx')");
  assert.deepEqual(fs.readFileSync(copy),fs.readFileSync(prior.file));
  fs.writeFileSync(path.join(dir,'expected.json'),JSON.stringify(expected));
  report.recovered = expected.length;
  stage='search';
  inject(`WITH RECURSIVE n(i) AS (VALUES(1) UNION ALL SELECT i+1 FROM n WHERE i<10000)
    INSERT INTO delivery_addresses(id,partner_id,address,created_at,last_used,uses,deleted_at) SELECT 'qa-'||i,(SELECT recipient_partner_id FROM companies WHERE name='验收示例甲'),
      '批量地址 '||i,'qa',NULL,0,NULL FROM n`);
  await start();
  report.searchMs = await run(`(() => {
    const input=q('#note-address'), start=performance.now();
    input.click();
    input.value='批量地址 9999';
    input.dispatchEvent(new Event('input'));
    if (qa('#note-address-options [role=option]').length!==1) throw Error('搜索结果错误');
    return performance.now()-start;
  })()`);
  assert.ok(report.searchMs < 500);
  await click('#cancel-note');
  inject("DELETE FROM delivery_addresses WHERE id LIKE 'qa-%'");
  assert.deepEqual(memory(),expected);
  stage='preconfigured defaults';
  const expand = async () => {
    await page('partners');
    await wait("qa('#partners-page summary').some(n=>n.textContent.includes('验收示例甲'))");
    await run("qa('#partners-page summary').find(n=>n.textContent.includes('验收示例甲')).click()");
    await wait("q('"+panel+".place')");
  };
  await expand();
  const submit = async (place,person) => {
    await run(`(()=>{const f=q('dialog[open] form');if(!f.elements.address.readOnly)f.elements.address.value='${place}';
      f.elements.handler.value='${person}';f.requestSubmit()})()`);
    await wait("q('"+panel+"[data-places]').textContent.includes('"+person+"')");
  };
  for (const [place,person] of [['一号仓','张三'],['二号仓','李四']]) {
    await click(panel+'[data-add-place]');
    await submit(place,person);
  }
  await search('一号仓');
  await click(panel+'.place button:nth-last-child(3)');
  await submit('','王五');
  await click(panel+'.place [data-preferred]');
  await wait("q('"+panel+".place [aria-pressed=true]')");
  await run(`qa('${panel}.memory-line').find(n=>n.textContent.includes('张三')).querySelector('[data-preferred]').click()`);
  await wait("q('"+panel+".memory-line:not(.place) [aria-pressed=true]')");
  await expand();
  await wait("qa('"+panel+".place').length===4");
  await search('号仓');
  await run("q('"+panel+"h3').scrollIntoView({block:'center'})");
  await wait("q('#toast.hidden')");
  await capture('defaults');
  const values = () => run("[q('#note-address').value,q('#recipient-contact').value]");
  await start();
  assert.deepEqual(await values(),['一号仓','张三']);
  await click('#note-address');
  assert.deepEqual((await run("qa('#note-address-options [role=option]').map(n=>n.textContent)")).sort(),
    [address,'演示园区（南门） 3 号楼','一号仓','二号仓'].sort());
  await choose('二号仓','李四');
  await choose('一号仓','张三');
  await click('#recipient-contact');
  assert.deepEqual(await run("qa('#recipient-contact-options [role=option]').map(n=>n.textContent)"),['张三','王五']);
  await capture('linked');
  await run("q('#recipient-contact').value='手动';q('#recipient-contact').dispatchEvent(new Event('input'))");
  await sender('乙');
  assert.deepEqual(await values(),['一号仓','手动']);
  await run("q('#note-address').value='二号仓';q('#note-address').dispatchEvent(new Event('input'))");
  assert.deepEqual(await values(),['二号仓','李四']);
  await choose('一号仓','张三');
  await click('#recipient-contact');
  await click('#recipient-contact-options [role=option]:last-child');
  await generate(0,'一号仓','王五');
  await start();
  assert.deepEqual(await values(),['一号仓','张三']);
  await click('#cancel-note');
  assert.equal(query('SELECT name FROM delivery_handlers WHERE is_default=1')[0].name,'张三');
  assert.equal(query('SELECT address FROM delivery_addresses WHERE is_default=1')[0].address,'一号仓');
  assert.equal(memory().length,9);
  fs.writeFileSync(path.join(dir,'expected.json'),JSON.stringify(memory()));
  report.defaults = true;
}
require('../src/main/main');
