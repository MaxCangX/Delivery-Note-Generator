'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const {execFileSync}=require('node:child_process');
const {supported,verifyManifest,verifyFile}=require('../src/main/update/trust');
const repo='MaxCangX/Delivery-Note-Generator';
const {RUNNER_TEMP, GITHUB_REPOSITORY, RUNNER_ENVIRONMENT, GITHUB_ACTIONS, RELEASE_VERSION:version, TARGET_ARCH:arch}=process.env;
async function main(){
  assert.equal(GITHUB_ACTIONS,'true');
  assert.equal(GITHUB_REPOSITORY,repo);
  assert.equal(RUNNER_ENVIRONMENT,'github-hosted');
  assert(supported(version));
  assert(['x64','arm64'].includes(arch));
  const {lookup}=require('../src/main/update/github');
  const keys=require('../release-keys.json');
  for(const channel of ['stable','test']){
    const found=await lookup({repository:repo,keys},{channel,arch,version:'1.1.1-rc.27'});
    assert(found?.manifest.version!==version,'Draft visible to anonymous updater');
    console.log('Anonymous GitHub check, draft excluded',channel,arch);
  }
  const out=fs.mkdtempSync(path.join(RUNNER_TEMP,'nsis-'));
  const drafts=JSON.parse(execFileSync('gh',['api','repos/'+repo+'/releases?per_page=100'],{encoding:'utf8'}));
  const draft=drafts.find(d=>d.tag_name==='v'+version && d.draft && d.prerelease);
  assert(draft && draft.assets.length===11,'Complete draft required');
  const get=file=>{
    const item=draft.assets.find(a=>a.name===file && a.state==='uploaded');
    assert(item && Number.isSafeInteger(item.id));
    const fd=fs.openSync(path.join(out,file),'wx');
    try{
      execFileSync('gh',['api','repos/'+repo+'/releases/assets/'+item.id,'-H','Accept: application/octet-stream'],
        {stdio:['ignore',fd,'inherit'],timeout:180000});
    }finally{fs.closeSync(fd);}
    assert.equal(fs.statSync(path.join(out,file)).size,item.size);
  };
  const signature='manifest-'+arch+'.json';
  get(signature);
  const manifest=verifyManifest(JSON.parse(fs.readFileSync(path.join(out,signature))),{repository:repo,keys:require('../release-keys.json')},version,arch);
  get(manifest.name);
  const file=path.join(out,manifest.name);
  await verifyFile(file,manifest);
  console.log('Authenticated draft download verified',arch,manifest.size,manifest.sha256);
  delete process.env.GH_TOKEN;
  const profile=path.join(process.env.APPDATA,'Smart Delivery Note & Label Generator');
  assert(!fs.existsSync(profile),'Expected a disposable, clean Windows runner');
  const dest=path.join(out,'app');
  const program=path.join(dest,'SmartDelivery.exe');
  execFileSync(file,['/S','/D='+dest],{windowsHide:true,windowsVerbatimArguments:true,timeout:180000,stdio:'inherit'});
  assert(fs.existsSync(program));
  const body=fs.readFileSync(program);
  assert.equal(body.readUInt16LE(body.readUInt32LE(60)+4),arch==='arm64'?0xaa64:0x8664);
  const env={...process.env,ELECTRON_RUN_AS_NODE:'1',TEST_DIR:out};
  execFileSync(program,[__filename,'inspect'],{env,windowsHide:true,stdio:'inherit',timeout:90000});
}
function inspect(){
  const asar=path.join(path.dirname(process.execPath),'resources/app.asar');
  const pkg=require(path.join(asar,'package.json'));
  assert.equal(pkg.version,version);
  assert.equal(process.arch,arch);
  assert.equal(pkg.updates.isolated,false);
  assert.equal(pkg.updates.repository,repo);
  assert.deepEqual(pkg.updates.keys,require('../release-keys.json'));
  const {DatabaseService}=require(path.join(asar,'src/main/database/database-service.js'));
  const db=new DatabaseService(path.join(process.env.TEST_DIR,'smoke.sqlite'));
  db.open();
  try {assert(db.getHealth().ok);assert.equal(db.getHealth().schemaVersion,13);}
  finally {db.close();}
  console.log('NSIS installation, architecture, trust configuration and SQLite verified',arch,version);
}
if(process.argv[2]==='inspect')inspect();
else main().catch(e=>{console.error(e.message);process.exitCode=1;});
