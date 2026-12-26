'use strict';
// Exercises the real IPC gate without permission to start an installer.
const assert=require('node:assert/strict');
const {EventEmitter}=require('node:events');
const fs=require('node:fs');
const path=require('node:path');
const {test}=require('node:test');
fs.mkdirSync('qa-output',{recursive:true});
const github=require('../src/main/update/github');
const {digest}=require('../src/main/update/trust');
const {DatabaseService}=require('../src/main/database/database-service');
const {registerUpdates}=require('../src/main/update/controller');
const {launch}=require('../src/main/update/prepare');

test('IPC rejects wrong frame, unsaved edits, in-flight operations, pending imports, active transactions and failed backups',async t=>{
  const dir=fs.mkdtempSync(path.resolve('qa-output/gate-'));
  const file=path.join(dir,'synthetic.data');
  fs.writeFileSync(file,'never executable');
  const app=new EventEmitter();
  Object.assign(app,{isPackaged:true,getVersion:()=> '1.1.0',getPath:()=>dir,quit:()=>assert.fail('unexpected exit')});
  const pkg=require('../package.json');
  pkg.updates={repository:'synthetic/project',keys:['isolated']};
  const manifest={version:'1.2.0',notes:'合成测试',...await digest(file)};
  t.mock.method(github,'lookup',async()=>({manifest}));
  t.mock.method(github,'downloader',async()=>({downloadUpdate:async()=>[file]}));
  const gate={active:0,locked:false},excelImporter={pending:new Map(),whileDatabaseRestores:fn=>fn()};
  let action,editing=false,enabled=true,response=1;
  const win={webContents:{send(){},mainFrame:{},executeJavaScript:async()=>editing},setEnabled:value=>{enabled=value;}};
  const ipcMain={handle:(_,fn)=>{action=fn;}};
  const database=new DatabaseService(path.join(dir,'db.sqlite'));
  database.open();
  t.after(()=>{app.emit('before-quit',{});database.close();delete pkg.updates;});
  registerUpdates({app,ipcMain,dialog:{showMessageBox:async()=>({response})},database,excelImporter,gate,window:()=>win});
  const call=name=>action({sender:win.webContents,senderFrame:win.webContents.mainFrame},name);
  assert.equal(action({sender:win.webContents,senderFrame:{}},'check'),undefined);
  await call('check');
  assert((await call('state')).ready);
  const blocked=async pattern=>{
    await call('install');
    assert.match((await call('state')).status,pattern);
    assert(!gate.locked && enabled);
    assert(database.getHealth().ok);
  };
  editing=true;await blocked(/保存编辑/);editing=false;
  gate.active=1;await blocked(/业务任务/);gate.active=0;
  excelImporter.pending.set(1,true);await blocked(/业务任务/);excelImporter.pending.clear();
  database.db.exec('BEGIN');await blocked(/业务任务/);database.db.exec('ROLLBACK');
  response=0;await blocked(/等待重启/);response=1;
  const hook=t.mock.method(database,'inspectDatabaseFile',()=>{throw Error('invalid backup');});
  await blocked(/准备失败/);
  assert.equal(hook.mock.callCount(),1);
  hook.mock.restore();
  database.db.exec('BEGIN IMMEDIATE; ROLLBACK');
  assert(database.getHealth().ok);
});

test('Windows locked launch rejects a substituted file before process creation',async()=>{
  const dir=fs.mkdtempSync(path.resolve('qa-output/lock-'));
  const file=path.join(dir,'never-executable.txt');
  fs.writeFileSync(file,'original');
  const manifest=await digest(file);
  fs.writeFileSync(file,'substituted');
  await assert.rejects(launch(file,manifest),e=>e.stderr?.includes('invalid installer') && e.code===1);
});
