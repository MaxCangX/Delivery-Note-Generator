'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const os=require('node:os');
const path=require('node:path');
const crypto=require('node:crypto');
const {DatabaseService}=require('../src/main/database/database-service');
const {controller}=require('../src/main/update/controller');
const {snapshot}=require('../src/main/update/prepare');
const {lookup}=require('../src/main/update/github');
const {select,verifyManifest,verifyFile,filename,digest,info}=require('../src/main/update/trust');
const pair=crypto.generateKeyPairSync('ed25519');
const config={repository:'synthetic/project',keys:[pair.publicKey.export({format:'pem',type:'spki'})]};
const version='1.2.0-rc.10';
function release(v,fields={}) {
  return {published_at:'2026-01-01',draft:false,prerelease:v.includes('-'),tag_name:'v'+v,...fields};
}
for(const [label,items,current,channel,expected] of [
  ['empty',[]],['current',[release('1.1.0')]],['older',[release('1.0.0')]],
  ['stable',[release('1.2.0'),release(version)],'1.1.0','stable','1.2.0'],
  ['draft',[release('1.2.0',{draft:true})]],['unpublished',[release('1.2.0',{published_at:null})]],
  ['alpha',[release('1.3.0-alpha.1')],'1.1.0','test'],
  ['prerelease flag',[release('1.2.0',{prerelease:true})]],
  ['stable excludes beta and rc',[release('1.2.0-beta.3'),release(version)]],
  ['rc numeric order',[release('1.2.0-rc.2'),release(version)],'1.1.0','test',version],
  ['return to stable',[release('1.1.9')],version,'stable'],
  ['rc to stable',[release('1.2.0')],version,'test','1.2.0']
]) test('channel '+label,()=>assert.equal(select(items,current||'1.1.0',channel||'stable'),expected));
function directory(t) {
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'delivery-updates-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  return dir;
}
async function fixture(t,arch='x64'){
  const dir=directory(t);
  const file=path.join(dir,filename(version,arch));
  fs.writeFileSync(file,'synthetic binary');
  const manifest={...await digest(file),version,arch,name:path.basename(file),repository:config.repository,notes:'<script>仅文本</script>'};
  const payload=JSON.stringify(manifest);
  const envelope={payload,signature:crypto.sign(null,Buffer.from(payload),pair.privateKey).toString('base64')};
  return {dir,file,manifest,envelope};
}
for(const arch of ['arm64','x64']) test('signed metadata for process '+arch+' independent of ARM64 host',async t=>{
  const {envelope,manifest,file}=await fixture(t,arch);
  const read=async url=>{
    assert.ok(url.startsWith('https://'));
    if(url.startsWith('https://api.')) return [release(version)];
    if(url.endsWith('manifest-'+arch+'.json')) return envelope;
    assert.ok(url.endsWith('test-'+arch+'.yml'));
    return info(manifest);
  };
  const state={version:'1.1.0',channel:'test',arch};
  assert.deepEqual((await lookup(config,state,read)).manifest,manifest);
  await assert.rejects(lookup(config,state,url=>url.endsWith('.yml')?{}:read(url)));
  await assert.rejects(lookup(config,state,url=>url.endsWith('.json')?null:read(url)));
  assert.throws(()=>verifyManifest(envelope,config,version,arch==='arm64'?'x64':'arm64'));
  assert.throws(()=>verifyManifest(envelope,config,'1.2.0',arch));
  assert.throws(()=>verifyManifest(envelope,{...config,repository:'wrong/repo'},version,arch));
  assert.throws(()=>verifyManifest({...envelope,signature:'bad'},config,version,arch));
  assert.throws(()=>verifyManifest({...envelope,payload:envelope.payload+' '},config,version,arch));
  for(const field of ['size','sha256','sha512']) await assert.rejects(verifyFile(file,{...manifest,[field]:0}));
});
async function session(t,options={}){
  const {dir,file,manifest}=await fixture(t);
  let calls=0,installed=0;
  const events=[];
  const source={lookup:async()=>{calls++;return {manifest};},
    downloader:async(_,progress)=>({downloadUpdate:async()=>{
      progress({percent:50,transferred:8,total:16,bytesPerSecond:8});
      return [file];
    }}),...options};
  const c=controller({version:'1.1.0',arch:'x64',config,source,preferences:path.join(dir,'prefs.json'),
    install:async()=>{installed++;throw Error();},notify:s=>events.push(s)});
  t.after(()=>c.stop());
  return {run:c.run,events,file,calls:()=>calls,installed:()=>installed,state:()=>c.run('state')};
}
test('startup and manual check deduplicate, auto download, later, replaced cache aborts',async t=>{
  const s=await session(t);
  await Promise.all([s.run('auto'),s.run('check'),s.run('check')]);
  assert.equal(s.calls(),1);
  assert(s.events.some(e=>e.progress?.bytesPerSecond===8));
  assert((await s.state()).ready);
  await s.run('later');
  assert.equal((await s.state()).status,'等待重启安装');
  await s.run('auto');
  assert.equal(s.calls(),1);
  await s.run('install');
  assert.match((await s.state()).status,/准备失败/);
  fs.appendFileSync(s.file,'tamper');
  await s.run('install');
  assert.equal(s.installed(),1);
  assert.equal((await s.state()).status,'更新验证失败');
});
test('disabled checks, manual download and channel reset',async t=>{
  const s=await session(t);
  await s.run('set','autoCheck',false);
  await s.run('set','autoDownload',false);
  await s.run('auto');
  assert.equal(s.calls(),0);
  await s.run('check');
  assert.equal((await s.state()).status,'发现新版本');
  await s.run('download');
  assert((await s.state()).ready);
  await s.run('set','channel','test');
  assert.equal((await s.state()).ready,false);
  await s.run('install');
  assert.equal(s.installed(),0);
});
test('cancel in-flight download',async t=>{
  const s=await session(t,{downloader:async()=>({downloadUpdate:token=>new Promise((_,reject)=>token.onCancel(()=>reject(Error())))})});
  const running=s.run('check');
  await new Promise(resolve=>setImmediate(resolve));
  await s.run('cancel');await running;
  assert.equal((await s.state()).status,'已取消下载');
});
for(const error of ['ENOTFOUND','ETIMEDOUT','限流','offline']) test('backoff '+error,async t=>{
  let calls=0;
  const s=await session(t,{lookup:async()=>{calls++;throw Error(error);}});
  await s.run('auto');await s.run('auto');
  assert.equal(calls,1);
  assert.match((await s.state()).status,/网络|频繁/);
  await s.run('check');
  assert.equal(calls,2);
});
test('preflight rejects active transactions, out of space and damaged copies, permits recovery',async t=>{
  let db; t.after(()=>db?.close());
  db=new DatabaseService(path.join(directory(t),'test.sqlite'));
  db.open();
  db.db.exec('BEGIN');
  await assert.rejects(snapshot(db,version),/正在使用/);
  db.db.exec('ROLLBACK');
  await assert.rejects(snapshot(db,version,()=>({bavail:0,bsize:4096})),/空间不足/);
  const file=await snapshot(db,version);
  const restored=new DatabaseService(file);
  restored.open();
  assert.deepEqual(restored.getHealth(),db.getHealth());
  restored.close();
  fs.writeFileSync(file,'bad');
  assert.throws(()=>db.inspectDatabaseFile(file));
  assert(db.getHealth().ok);
});
