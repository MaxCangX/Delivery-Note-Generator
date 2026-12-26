'use strict';
const fs=require('node:fs');
const path=require('node:path');
const crypto=require('node:crypto');
const assert=require('node:assert/strict');
const {execFileSync}=require('node:child_process');
const {build,Platform,Arch}=require('electron-builder');
const {supported,filename,digest,info,verifyManifest,verifyFile}=require('../src/main/update/trust');
const semver=require('semver');
const git=(...args)=>execFileSync('git',args,{encoding:'utf8'}).trim();
const version=process.argv[2];
const offline=process.argv[3]==='--isolated';
const repo='MaxCangX/Delivery-Note-Generator';
const pem=key=>key.export({format:'pem',type:'spki'});
async function main(){
  assert(supported(version) && semver.gt(version,require('../package.json').version));
  assert(!git('status','--porcelain'),'请先提交源码');
  const buildCommit=git('rev-parse','HEAD');
  const output=path.resolve('release',version);
  assert(!fs.existsSync(output),'发布目录已存在');
  const notes=fs.readFileSync('CHANGELOG.md','utf8').split(/^## /m).find(s=>s.startsWith(version+' '))?.trim();
  assert(notes && /[\u4e00-\u9fff]/.test(notes),'缺少对应中文更新日志');
  const keys=offline?[]:require('../release-keys.json');
  // Only isolated builds may use a disposable key. No private material enters the package.
  let signing;
  if(offline){
    const pair=crypto.generateKeyPairSync('ed25519');
    signing=pair.privateKey;
    keys[0]=pem(pair.publicKey);
  } else {
    if(process.argv[3]==='--local-prepare') {
      assert(!process.env.CI && !process.env.GITHUB_ACTIONS);
      assert.equal(git('remote','get-url','origin'),'https://github.com/'+repo+'.git');
      execFileSync(process.execPath,['scripts/privacy.js'],{stdio:'inherit'});
    } else {
      assert.equal(process.argv[3],'--prepare');
      assert.equal(process.env.GITHUB_REPOSITORY,repo);
      assert.equal(process.env.GITHUB_REF,'refs/tags/v'+version);
    }
    assert.equal(git('rev-list','-1','v'+version),buildCommit);
    assert(keys.length>0);
  }
  const updates={repository:repo,keys,isolated:offline};
  fs.mkdirSync(output,{recursive:true});
  const asset=name=>path.join(output,name);
  const write=(name,obj)=>fs.writeFileSync(asset(name),JSON.stringify(obj,null,2)+'\n');
  for(const arch of ['arm64','x64']){
    await build({targets:Platform.WINDOWS.createTarget(['nsis'],Arch[arch]),publish:'never',
      config:{directories:{output},extraMetadata:{version,buildCommit,updates},
        buildNumber:String(semver.prerelease(version)?.[1]||0),
        publish:null,nsis:{differentialPackage:true}}});
    const resources=asset((arch==='arm64'?'win-arm64-unpacked':'win-unpacked')+'/resources');
    const metadata=JSON.parse(require('@electron/asar').extractFile(path.join(resources,'app.asar'),'package.json'));
    assert.deepEqual(metadata.updates,updates);
  }
  execFileSync(process.execPath,['scripts/verify-release.js',version,output,buildCommit],{stdio:'inherit'});
  if(!offline) {
    write('prepared.json',{version,buildCommit,updates,notes});
    return;
  }
  await finish({version,buildCommit,updates,notes},signing);
}
async function finish({version,buildCommit,updates,notes},signing){
  const repo=updates.repository;
  const channel=semver.prerelease(version)?'test':'latest';
  const asset=name=>path.resolve('release',version,name);
  const write=(name,obj)=>fs.writeFileSync(asset(name),JSON.stringify(obj,null,2)+'\n');
  const artifacts=[];
  const files=['manifest.json','CHANGELOG.md'];
  fs.writeFileSync(asset('CHANGELOG.md'),notes+'\n');
  for(const arch of ['arm64','x64']){
    const name=filename(version,arch);
    const m={version,arch,name,repository:repo,...await digest(asset(name)),notes};
    const payload=JSON.stringify(m);
    const envelope={payload,signature:crypto.sign(null,Buffer.from(payload),signing).toString('base64')};
    const signature='manifest-'+arch+'.json', metadata=channel+'-'+arch+'.yml';
    write(signature,envelope);
    write(metadata,info(m));
    await verifyFile(asset(name),verifyManifest(envelope,updates,version,arch));
    const map=JSON.parse(require('node:zlib').gunzipSync(fs.readFileSync(asset(name+'.blockmap'))));
    assert(map.files.length);
    artifacts.push({architecture:arch,file:name,bytes:m.size,sha256:m.sha256});
    files.push(name,name+'.blockmap',signature,metadata);
  }
  write('manifest.json',{version,buildCommit,artifacts,updates,builtAt:new Date().toISOString()});
  const lines=[];
  for(const name of files) lines.push((await digest(asset(name))).sha256+'  '+name);
  fs.writeFileSync(asset('SHA256SUMS.txt'),lines.join('\n')+'\n');
  console.log(lines.join('\n'));
}
module.exports={finish};
if(require.main===module) main().catch(e=>{console.error(e.message);process.exitCode=1;});
