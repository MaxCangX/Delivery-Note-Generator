'use strict';
const {execFileSync}=require('node:child_process');
const fs=require('node:fs');
const assert=require('node:assert/strict');
const root='38d61ab7a0fc513434a0fc478cfa6a560bc7b50f';
const remote='https://github.com/MaxCangX/Delivery-Note-Generator.git';
const git=(...args)=>execFileSync('git',args,{encoding:'utf8',maxBuffer:64*1024*1024}).trim();
const media=new Map([
  ['assets/app-icon.ico','7010b0babee0c252f49bdbd8af892a6cd36ba7a8'],
  ['assets/app-icon.png','66aa9f980de454b19965078827b2a593f7f0c6c3'],
  ['docs/updates.png','6847df9cd39c31bf6c5be92d1d85be92549fbab8']
]);
const paths=/^(?:\.gitignore|\.githooks\/pre-push|\.github\/workflows\/[\w-]+\.yml|(?:README|CHANGELOG|CONTRIBUTING|SECURITY|THIRD_PARTY_NOTICES)\.md|LICENSE|(?:release-keys|package|package-lock)\.json|docs\/[\w-]+\.md|assets\/app-update\.yml|(?:test|scripts|src)\/[\w./-]+\.(?:js|css|html|json))$/;
const privateText=/[a-z]:[\\/]+Users[\\/]|\/(?:home|Users)\/[^/]+\/|github_pat_[\w]{30,}|gh[pousr]_\w{32,}|-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----|AKIA[A-Z0-9]{16}|(?<!\d)1[3-9]\d{9}(?!\d)|(?:password|api_key|token)\s*[:=]\s*['"][\w-]{16,}|https?:\/\/[^/\s]+:[^/\s]+@|^version https:\/\/git-lfs\.github\.com/mig;
function inspect(text) {
  privateText.lastIndex=0;
  if(text.includes('\0')||privateText.test(text.replaceAll(media.get('assets/app-icon.png'),'')))throw Error('疑似凭据、私人路径或二进制内容，已阻止推送');
}
const tips=[];
if(process.argv[2]==='--push'){
  assert.equal(process.argv[3],'origin');
  assert.equal(process.argv[4],remote);
  for(const row of fs.readFileSync(0,'utf8').trim().split(/\r?\n/).filter(Boolean)){
    const [local,sha,dest]=row.split(' ');
    assert.equal(local,dest);
    assert(/^refs\/(?:heads\/main|tags\/v\d+\.\d+\.\d+(?:-(?:rc|beta)\.\d+)?)$/.test(dest));
    if(dest.startsWith('refs/tags/')){
      assert.equal(git('cat-file','-t',sha),'tag');
      inspect(git('cat-file','-p',sha));
      assert.equal(git('rev-parse',sha+'^{}'),git('rev-parse','main'));
    }
    tips.push(sha);
  }
}
if(!tips.length)tips.push('HEAD');
const seen=new Set();
const pending=[];
for(const tip of tips) {
  assert.equal(git('rev-list','--max-parents=0',tip),root,'非公开历史');
  inspect(git('log','--format=%B',tip));
  for(const commit of git('rev-list',tip).split('\n')){
    for(const line of git('ls-tree','-rz',commit).split('\0').filter(Boolean)){
      const [meta,name]=line.split('\t');
      const [mode,type,id]=meta.split(' ');
      assert.equal(type,'blob');
      assert.equal(mode,name==='.githooks/pre-push'?'100755':'100644');
      if(media.has(name)){assert.equal(id,media.get(name));continue;}
      assert(paths.test(name),'文件不在允许范围');
      if(seen.has(id))continue;
      pending.push(id);
      seen.add(id);
    }
  }
}
const batch=execFileSync('git',['cat-file','--batch'],{input:pending.join('\n')+'\n',maxBuffer:128*1024*1024});
let offset=0;
for(const id of pending){
  const end=batch.indexOf(10,offset);
  const [actual,type,size]=batch.toString('utf8',offset,end).split(' ');
  assert(actual===id && type==='blob' && Number(size)<4000000);
  inspect(batch.toString('utf8',end+1,end+1+Number(size)));
  offset=end+Number(size)+2;
}
console.log('Privacy checks passed:',seen.size,'text objects');
