'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { test } = require('node:test');
const { DatabaseSync } = require('node:sqlite');
const migrations = require('../src/main/database/migrations');
const ExcelJS = require('exceljs');
const { PNG } = require('pngjs');
const decodeQR = require('jsqr');
const { DatabaseService } = require('../src/main/database/database-service');
const { ExcelImportService } = require('../src/main/excel/excel-import-service');
const { BusinessImportService } = require('../src/main/excel/business-import');
const { previewWorkbook } = require('../src/main/excel/preview-service');
const { TemplateService } = require('../src/main/template/template-service');
const { DeliveryNoteService } = require('../src/main/delivery-note/delivery-note-service');
const { LabelService } = require('../src/main/label/label-service');
const fields = require('../src/shared/master-fields');

function isolated(t) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'phase10-synthetic-'));
  const database = new DatabaseService(path.join(directory, 'test.sqlite'));
  database.open();
  t.after(() => { database.close(); fs.rmSync(directory, { recursive: true, force: true }); });
  return { directory, database };
}

async function read(file) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(file);
  return workbook;
}

test('master fields, identical rows, units, leading zeros and customer assignment', async t => {
  const { directory, database } = isolated(t);
  const workbook = new ExcelJS.Workbook(), sheet = workbook.addWorksheet('合成总表');
  sheet.getRow(4).values = [null, ...fields.map(([, label]) => label), '合成扩展'];
  const values = { erpMaterialCode:'00001', materialCode:2, materialReference:'0003', usagePartNumber:'P-01',
    partNumber:'P-02', productName:'合成零件 〈甲〉', quantity:3.5, netWeight:2.125, grossWeight:2.5, unit:'KG',
    heatNumber:'000H', coilNumber:'000C', purchaseOrder:'000PO' };
  for (let index = 5; index < 8; index++) {
    sheet.getRow(index).values = [null, ...fields.map(([key]) => values[key] ?? null), '原始扩展'];
    sheet.getCell('D'+index).numFmt = '00000';
  }
  const source = path.join(directory, 'synthetic.xlsx');
  await workbook.xlsx.writeFile(source);
  const importer = new ExcelImportService(database), analysis = importer.analyzeFile(source);
  assert.equal(analysis.sheets[0].headerRow, 4);
  assert.equal(analysis.totals.valid, 3);
  assert.equal(analysis.totals.duplicates, 2);
  assert.equal(analysis.sheets[0].preview[0].rowNumber, 5);
  const result = importer.confirmImport(analysis.sessionId);
  assert.equal(result.importedRows, 3);
  const rows = database.listDeliveryItems({sortBy:'serial',sortDirection:'asc'}).rows;
  assert.deepEqual(rows.map(row => row.serial), [1,2,3]);
  assert.equal(new Set(rows.map(row => row.id)).size, 3);
  assert.equal(rows[0].customer_name, null);
  assert.equal(rows[0].metadata.masterData.materialCode, '00002');
  assert.equal(rows[0].metadata.masterData.erpMaterialCode, '00001');
  assert.equal(rows[0].metadata.masterData.netWeight, 2.125);
  assert.equal(rows[0].metadata.sourceColumns.at(-1).value, '原始扩展');
  const target = database.saveCompany({name:'合成客户'});
  database.assignCustomers({ids: rows.slice(0,2).map(row=>row.id), companyId:target.id});
  assert.equal(database.listDeliveryItems({unassigned:true}).filtered, 1);
  assert.equal(database.listDeliveryItems({customer:target.name}).filtered, 2);
  assert.equal(database.listDeliveryItems({materialCode:'00002'}).filtered, 3);
  const preview = await previewWorkbook(source, {mode:'sheet'});
  assert.equal(preview.sheets[0], '合成总表');
  assert.equal(preview.rows[3].number, 4);
});

test('v7 upgrade preserves records and creates a restorable rollback copy', t => {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'phase10-v7-'));
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }));
  const filename = path.join(directory, 'legacy.sqlite');
  const original = new DatabaseSync(filename);
  original.exec('CREATE TABLE schema_migrations(version INTEGER PRIMARY KEY,name TEXT,applied_at TEXT)');
  for (const migration of migrations.filter(entry => entry.version <= 7)) {
    original.exec(migration.sql);
    original.prepare("INSERT INTO schema_migrations VALUES (?,?,'legacy')").run(migration.version,migration.name);
  }
  original.exec(`INSERT INTO delivery_items
    (id,customer_name,product_name,quantity,unit,created_at,updated_at,deleted_at)
    VALUES ('legacy-id','合成客户','合成存量物料',1,'件','before','before','deleted')`);
  original.close();
  const db = new DatabaseService(filename);
  try {
    const migration = migrations.find(entry => entry.version === 8), sql = migration.sql;
    migration.sql += '\nCREATE TABLE delivery_items (bad_column TEXT);';
    try { assert.throws(() => db.open(), /already exists/); }
    finally { migration.sql = sql; }
    const restored = new DatabaseSync(filename);
    try {
      assert.equal(restored.prepare('SELECT max(version) version FROM schema_migrations').get().version, 7);
      assert.equal(restored.prepare('SELECT deleted_at FROM delivery_items').get().deleted_at, 'deleted');
    } finally { restored.close(); }
    db.open();
    assert.equal(db.getHealth().schemaVersion, 13);
    assert.equal(db.getDeliveryItem('legacy-id').serial, 1);
    assert.equal(db.getDeliveryItem('legacy-id').deleted_at, 'deleted');
    assert.ok(fs.readdirSync(directory).some(name => name.includes('.before-v8-')));
  } finally { db.close(); }
});

const synthetic=process.env.SYNTHETIC_QA==='1';
const actual = synthetic ? path.resolve('qa-output/synthetic') : process.env.PHASE10_TEMPLATE_DIRECTORY;
test('local seven-workbook acceptance with synthetic records', { skip: !actual, timeout: 120000 }, async t => {
  const { directory, database } = isolated(t);
  const importer = new ExcelImportService(database);
  const masterPath = ['所有数据.xlsx', '总表_所有数据.xlsx'].map(name => path.join(actual, name)).find(file => fs.existsSync(file));
  const master = importer.analyzeFile(masterPath);
  const original = await new ExcelJS.Workbook().xlsx.readFile(masterPath);
  assert.equal(master.sheets[0].headers.length, original.worksheets[0].getRow(1).actualCellCount);
  assert.equal(master.sheets[0].master, true);
  assert.equal(master.totals.rows, 25);
  assert.equal(importer.confirmImport(master.sessionId).importedRows, 25);
  // Exercise the six source layouts with isolated numeric fixtures.
  database.setSetting({ key: 'internal.activeMaster', value: null });
  const templates = new TemplateService(database), notes = new DeliveryNoteService(database), labels = new LabelService(database);
  const businessImport = new BusinessImportService(database);
  const sample = { erpMaterialCode:'0001', materialCode:'0002', materialReference:'0003', partNumber:'P-1',
    usagePartNumber:'USE-1', productName:'合成钢板 & 〈甲〉', material:'合成材质', specification:'0.8 × 28', thickness:0.8,
    width:28, length:30, coilNumber:'000C', heatNumber:'000H', quantity:5, unit:'件', netWeight:2.5,
    pcs:5, grossWeight:2.75, sheetCount:3, purchaseOrder:'000PO', inspectionResult:'合成检验', inspector:'合成检验员',
    productionDate:'2026-11-01' };
  const ids = Array.from({length:50}, () => database.createDeliveryItem({productName:sample.productName, quantity:5,
    unit:'件',metadata:{sourceProfile:'master', masterData:sample}}).id);
  for (const [prefix, companyName, profile] of [
    ...(synthetic ? [['示例甲','示例甲','layoutA'],['示例乙','示例乙','layoutB'],['示例丙','示例丙','layoutC']] : [
    ['示例甲','示例甲','layoutA'], ['示例乙','示例乙','layoutB'], ['示例丙','示例丙','layoutC']])
  ]) {
    const company = database.saveCompany({name:companyName});
    for (const [kind, name] of [['delivery_note','送货单'],['label','标签']]) {
      const analysis = await templates.analyzeFile(path.join(actual, prefix+name+'模板.xlsx'), kind);
      const sheetCountLayout = profile === 'layoutB' && kind === 'delivery_note' &&
        analysis.analysis.cells.some(cell => cell.address === 'K3' && cell.value === '张数');
      assert.equal(analysis.mapping.profile, profile+'-'+(kind==='label'?'label':sheetCountLayout?'delivery-sheet-count':'delivery'));
      const template = templates.saveImport({ sessionId:analysis.sessionId, companyId:company.id, name, mapping:analysis.mapping });
      const version = database.getTemplateVersion(template.current_version_id);
      const originalPreview = await previewWorkbook(version.workbook_blob, { mode: 'page' });
      assert.ok(originalPreview.rows.length);
      const service = kind === 'label' ? labels : notes;
      for (const count of kind === 'label' ? [1,3,10,23,50] : [1,3,23]) {
        const business = {common:{supplier:'合成供应商', ...(profile === 'layoutB' ? {} : { productionBatch:'合成批次' }), productionDate:'2026-11-01',
          labelDate:'2026-11-20', heatOrBatch:'合成批次', weight:2.5, senderName:'合成送货单位', materialCoil:'000C'}};
        const input = {itemIds:ids.slice(0,count),companyId:company.id,templateVersionId:version.id,business,
          recipientName:companyName,recipientContact:'合成联系人', senderContact:'合成经手人', senderName:'合成送货单位',
          deliveryAddress:'合成地址',deliveryDate:'2026-11-20'};
        const prepared = await service.prepare(input);
        const buffer = await service.getWorkbook(prepared.sessionId);
        const workbook = await read(buffer), sheet = workbook.worksheets[0];
        if (kind === 'delivery_note') {
          if (profile === 'layoutA') {
            assert.equal(sheet.getCell('A5').value, '0001');
            assert.equal(sheet.getCell(Math.max(7,count+5),7).value, 2.5*count);
            assert.ok(sheet.model.merges.includes('A'+(Math.max(7,count+5)+4)+':N'+(Math.max(7,count+5)+4)));
          }
          if (profile === 'layoutB') {
            const footer = Math.max(8,count+5);
            assert.equal(sheet.getCell(footer,9).value, count*2.5);
            assert.equal(sheet.getCell(footer,11).value, count*(sheetCountLayout ? 3 : 5));
            assert.notEqual(sheet.getCell('M2').value, '20260101-001');
          }
          if (profile === 'layoutC') {
            assert.equal(sheet.getCell('A4').value, '0002');
            assert.equal(sheet.getCell('A32').value, '0002');
            assert.equal(sheet.getCell('J4').value, '合成检验');
            if (count > 20) assert.equal(sheet.getCell('A110').value, '0002');
          }
        } else {
          assert.equal(sheet.getImages().length, profile==='layoutB' ? count : 0);
          if (profile==='layoutB') {
            assert.equal(sheet.getCell('B6').value, '20261101');
            sheet.getImages().forEach((image, index) => {
              const png = PNG.sync.read(workbook.getImage(image.imageId).buffer);
              assert.equal(decodeQR(new Uint8ClampedArray(png.data),png.width,png.height)?.data,
                prepared.preview.labels[index].qrContent);
            });
            assert.equal(sheet.getCell('F2').value, null);
            assert.ok(sheet.model.merges.includes('F2:F4'));
          }
        }
        if (count === 3) {
          const preview = await previewWorkbook(buffer,{mode:'page'});
          assert.ok(preview.rows.length);
          if (kind === 'label' && profile === 'layoutB') assert.equal(preview.images.length, 1);
          const exported = path.join(directory,prefix+name+'.xlsx');
          const history = await service.export(prepared.sessionId,exported);
          assert.deepEqual(fs.readFileSync(exported), buffer);
          const archived = kind === 'label' ? database.getGeneratedWorkbook('label',history.batch.id)
            : database.getGeneratedWorkbook('note',history.note.id);
          assert.deepEqual(archived, buffer);
          const detected = await businessImport.identify(exported);
          assert.ok(detected.choices.some(choice => choice.id === version.id));
          const reversed = await businessImport.match(detected.id, version.id);
          assert.equal(reversed.count, count);
          assert.equal(reversed.preview.some(row => row.qr), kind === 'label' && profile === 'layoutB');
        }
      }
    }
  }
});
