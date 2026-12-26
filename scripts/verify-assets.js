'use strict';
const fs=require('node:fs');
const assert=require('node:assert/strict');
const path=require('node:path');
const {digest,verifyManifest,verifyFile,info,supported}=require('../src/main/update/trust');
const {lookup}=require('../src/main/update/github');
async function verify(folder){
  const file=name=>path.join(folder,name);
  const json=name=>JSON.parse(fs.readFileSync(file(name)));
  const {version,updates,artifacts}=json('manifest.json');
  assert(supported(version));
  const prerelease=version.includes('-');
  const sums=fs.readFileSync(file('SHA256SUMS.txt'),'utf8').trim().split(/\r?\n/);
  const names=['manifest.json','CHANGELOG.md'];
  for(const arch of ['arm64','x64']){
    const envelope='manifest-'+arch+'.json';
    const m=verifyManifest(json(envelope),updates,version,arch);
    const metadata=(prerelease?'test':'latest')+'-'+arch+'.yml';
    assert.deepEqual(json(metadata),info(m));
    assert.equal(fs.readFileSync(file('CHANGELOG.md'),'utf8').trim(),m.notes);
    const read=async url=>{
      if(url.startsWith('https://api.github.com/'))return [{tag_name:'v'+version,prerelease,draft:false,published_at:new Date().toISOString()}];
      const name=new URL(url).pathname.split('/').pop();
      assert([envelope,metadata].includes(name));
      return json(name);
    };
    for(const channel of ['stable','test']){
      const found=await lookup(updates,{arch,channel,version:'1.1.1-rc.29'},read);
      if(channel==='stable' && prerelease)assert.equal(found,null);
      else assert.deepEqual(found.manifest,m);
    }
    const artifact=artifacts.find(a=>a.architecture===arch);
    assert.equal(artifact.sha256,m.sha256);
    assert.equal(artifact.file,m.name);
    await verifyFile(file(m.name),m);
    names.push(m.name,m.name+'.blockmap',envelope,metadata);
    const asar=require('@electron/asar');
    const resources=file((arch==='x64'?'win-unpacked':'win-arm64-unpacked')+'/resources');
    const archive=path.join(resources,'app.asar');
    assert.deepEqual(JSON.parse(asar.extractFile(archive,'package.json')).updates,updates);
    assert(fs.existsSync(path.join(resources,'app-update.yml')));
    assert(!asar.listPackage(archive).some(n=>/\.(sqlite.*|xlsx?|pfx|pem|key|log|env|bak|db|bundle)$/i.test(n)));
    console.log(arch,version,'verified');
  }
  assert.equal(names.length,sums.length);
  for(const name of names)assert(sums.includes((await digest(file(name))).sha256+'  '+name));
}
verify(path.resolve(process.argv[2])).catch(e=>{console.error(e);process.exitCode=1;});
