'use strict';
const {execFileSync}=require('node:child_process');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const {supported,filename,digest,verifyManifest,verifyFile,info}=require('../src/main/update/trust');
async function main(){
  const tag=process.env.GITHUB_REF_NAME,v=tag.slice(1);
  assert(supported(v) && tag==='v'+v);
  const repo=process.env.GITHUB_REPOSITORY;
  assert.equal(repo,'MaxCangX/Delivery-Note-Generator');
  process.chdir('release/'+v);
  const json=file=>JSON.parse(fs.readFileSync(file));
  const manifest=json('manifest.json');
  assert.equal(manifest.buildCommit,process.env.GITHUB_SHA);
  assert.equal(manifest.updates.isolated,false);
  assert.equal(manifest.updates.repository,repo);
  assert.deepEqual(manifest.updates.keys,require('../release-keys.json'));
  const names=['manifest.json','CHANGELOG.md'];
  const channel=v.includes('-')?'test':'latest';
  for(const arch of ['arm64','x64']){
    const signature='manifest-'+arch+'.json', yml=channel+'-'+arch+'.yml';
    const m=verifyManifest(json(signature),manifest.updates,v,arch);
    await verifyFile(filename(v,arch),m);
    assert.deepEqual(json(yml),info(m));
    assert.equal(m.notes,fs.readFileSync('CHANGELOG.md','utf8').trim());
    names.push(m.name,m.name+'.blockmap',signature,yml);
  }
  const sums=[];
  for(const file of names)sums.push((await digest(file)).sha256+'  '+file);
  assert.equal(fs.readFileSync('SHA256SUMS.txt','utf8'),sums.join('\n')+'\n');
  names.push('SHA256SUMS.txt');
  const gh=(...args)=>execFileSync('gh',args,{encoding:'utf8'}).trim();
  const releases=()=>JSON.parse(gh('api','--paginate','--slurp','repos/'+repo+'/releases?per_page=100')).flat().filter(r=>r.tag_name===tag);
  assert.equal(releases().length,0,'同名版本已存在，请核对草稿或递增版本号');
  gh('release','create',tag,'--repo',repo,'--draft','--verify-tag','--title',tag,'--notes-file','CHANGELOG.md',
    ...(channel==='test'?['--prerelease']:[]),...names);
  const [draft]=releases();
  assert(draft.draft && draft.assets.length===names.length);
  for(const name of names){
    const a=draft.assets.find(x=>x.name===name);
    assert(a && a.state==='uploaded' && a.size===fs.statSync(name).size);
    assert.equal(a.digest,'sha256:'+(await digest(name)).sha256);
  }
  console.log('草稿附件校验通过，等待验收。');
}
main().catch(e=>{console.error(e.message);process.exitCode=1;});
