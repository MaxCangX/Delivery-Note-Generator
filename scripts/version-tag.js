'use strict';
// Operates on a reviewed clean checkout only. Creating a local tag never pushes it.
const {execFileSync}=require('node:child_process');
const fs=require('node:fs');
const assert=require('node:assert/strict');
const semver=require('semver');
const {supported}=require('../src/main/update/trust');
const git=(...args)=>execFileSync('git',args,{encoding:'utf8'}).trim();
const tags=git('tag','--list','v*').split('\n').map(t=>t.slice(1)).filter(supported);
const current=semver.rsort(tags)[0]||require('../package.json').version;
const input=process.argv[2];
const next=supported(input)?input:['major','minor','patch','prerelease'].includes(input)?semver.inc(current,input,'rc'):null;
assert(supported(next) && semver.gt(next,current),'版本号无效或没有递增');
console.log('v'+next);
if(process.argv[3]==='--create'){
  assert.equal(git('branch','--show-current'),'main');
  assert.equal(git('status','--porcelain'),'');
  assert(fs.readFileSync('CHANGELOG.md','utf8').includes('## '+next+' '));
  assert(require('../release-keys.json').length,'尚未配置可信公钥');
  git('tag','-a','v'+next,'-m','Windows '+next);
}
