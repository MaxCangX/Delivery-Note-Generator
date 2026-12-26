'use strict';

const { app } = require('electron');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '../qa-output');
const profile = fs.realpathSync(process.env.QA_RESTART_PROFILE || '');
const report = JSON.parse(fs.readFileSync(path.join(profile, 'report.json'), 'utf8'));
if (app.isPackaged || path.dirname(profile).toLowerCase() !== fs.realpathSync(root).toLowerCase() ||
    !/^(profile-|phase121-)/.test(path.basename(profile)) ||
    report.status !== 'passed') {
  throw new Error('Restart QA requires a successful isolated profile.');
}
app.setPath('appData', profile);
const started = performance.now();
let stage = 'app-ready';
let completed = false;
app.once('ready', () => { stage = 'renderer'; });
const timer = setTimeout(() => finish(new Error('Restart timeout: ' + stage)), 30000);
function finish(error, elapsed) {
  if (completed) return;
  completed = true;
  clearTimeout(timer);
  console.log(JSON.stringify(error ? { status: 'failed', stage, error: error.message } : { status: 'passed', startupMs: elapsed }));
  if (error) app.exit(1);
  else app.quit();
}
app.on('web-contents-created', (_, contents) => {
  contents.on('render-process-gone', (_, details) => finish(new Error(details.reason)));
  contents.once('did-finish-load', async () => {
    const elapsed = performance.now() - started;
    stage = 'verify-reopened-profile';
    try {
      if (report.randomRounds) {
        const actual = await contents.executeJavaScript(`(async () => {
          const master = await desktopApp.database.currentMaster();
          for (let n=0; n<200 && !document.querySelector('#delivery-body tr[data-id]'); n++)
            await new Promise(r=>setTimeout(r,50));
          if (!document.querySelector('#delivery-body tr[data-id]') ||
              document.querySelectorAll('[data-imported-column]').length !== master.fields.length) throw Error('首屏总表不完整');
          const bin = await desktopApp.database.recyclePlan();
          const [company] = await desktopApp.companies.list({});
          const templates = await desktopApp.templateManager.list(company.id);
          const versions = await Promise.all(templates.map(t => desktopApp.templateManager.get(t.id)));
          return { headers: master.fields.map(f=>f.header), total: bin.total, retained: bin.retained,
            valid: versions.filter(t=>t.versions[0].missingSources.length===0 &&
              Object.values(t.versions[0].mapping.bindings).some(rule=>rule.field==='import:材料名称')).length };
        })()`, true);
        assert.deepEqual(actual, { headers: report.rounds.at(-1).headers,total:1,retained:1,valid:6 });
        finish(null,elapsed);
        return;
      }
      const actual = await contents.executeJavaScript(`(async () => {
        const companies = await desktopApp.companies.list({});
        const company = companies.find(entry => entry.name === 'QA 第四家公司');
        const templates = await desktopApp.templateManager.list(company.id);
        const loaded = await Promise.all(templates.map(template => desktopApp.templateManager.get(template.id)));
        return {
          mappings: loaded.map(template => {
            const mapping = template.versions.find(version => version.id === template.current_version_id).mapping;
            const fields = template.kind === 'label' ? mapping.label.cells : mapping.detail.columns;
            return { sheet: mapping.sheetName, field: Object.keys(fields).some(key => key.startsWith('import:')) };
          }),
          count: (await desktopApp.items.list({ dynamicFilter: { key: 'QA 数字 20', type: 'number', op: 'equal', value: 99 } })).filtered
        };
      })()`, true);
      assert.deepEqual(actual.mappings, [{ sheet: '新业务版式', field: true }, { sheet: '新业务版式', field: true }]);
      assert.equal(actual.count, 2);
      if (report.phase12) {
        const state = await contents.executeJavaScript(`(async () => {
          const company = (await desktopApp.companies.list({})).find(item => item.name === 'QA 示例甲');
          const [entry] = await desktopApp.templateManager.list(company.id, 'label');
          const saved = await desktopApp.templateManager.get(entry.id);
          const mapping = saved.versions.find(version => version.id === saved.current_version_id).mapping;
          const senders = await desktopApp.partners.list({ role: 'sender', keyword: 'QA 送货' });
          return { binding: mapping.bindings.senderName, sheet: mapping.sheetName, count: senders.length };
        })()`, true);
        assert.equal(state.binding.type, 'sender');
        assert.equal(state.binding.field, 'name');
        assert.equal(state.sheet, report.phase12.revisedWorksheet);
        assert.equal(state.count, 3);
      }
      finish(null, elapsed);
    } catch (error) { finish(error); }
  });
});
require('../src/main/main');
