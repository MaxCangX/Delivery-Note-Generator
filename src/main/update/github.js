'use strict';
const {select,verifyManifest,info,requireValid} = require('./trust');
async function json(url) {
  const res=await fetch(url,{signal:AbortSignal.timeout(25000),redirect:'follow'});
  if (!res.ok) throw new Error([403,429].includes(res.status)?'限流':'网络');
  const target=new URL(res.url);
  requireValid(target.protocol==='https:' && ['api.github.com','github.com','release-assets.githubusercontent.com','objects.githubusercontent.com'].includes(target.hostname));
  const parts=[];
  let bytes=0;
  for await (const part of res.body) {
    bytes+=part.length;
    requireValid(bytes<=8*1024*1024);
    parts.push(part);
  }
  try { return JSON.parse(Buffer.concat(parts)); } catch { throw new Error('更新验证失败'); }
}
async function lookup(config,state,read=json) {
  const repo=config.repository;
  requireValid(/^[\w-]+\/[\w.-]+$/.test(repo) && !repo.endsWith('/..') && !repo.endsWith('/.'));
  const api='https://api.github.com/repos/'+repo+'/releases';
  const releases=await read(api+'?per_page=100');
  if (releases.length===100 && !releases.some(r=>!r.draft&&!r.prerelease)) releases.push(await read(api+'/latest'));
  const version=select(releases,state.version,state.channel);
  if (!version) return null;
  const base='https://github.com/'+repo+'/releases/download/v'+version+'/';
  const envelope=await read(base+'manifest-'+state.arch+'.json');
  try {
    const manifest=verifyManifest(envelope,config,version,state.arch);
    const metadata=await read(base+(version.includes('-')?'test':'latest')+'-'+state.arch+'.yml');
    requireValid(JSON.stringify(metadata)===JSON.stringify(info(manifest)));
    return {manifest,base};
  } catch { throw new Error('更新验证失败'); }
}
async function downloader({manifest,base},progress) {
  const {NsisUpdater}=require('electron-updater');
  const {GenericProvider}=require('electron-updater/out/providers/GenericProvider');
  // Never let a second network read replace the authenticated URL or digest.
  class VerifiedProvider extends GenericProvider {
    setRequestHeaders() { super.setRequestHeaders({}); }
    get isUseMultipleRangeRequest() { return false; }
    async getLatestVersion() { return info(manifest); }
  }
  const updater=new NsisUpdater();
  updater.autoDownload=false;
  updater.autoInstallOnAppQuit=false;
  updater.allowDowngrade=false;
  updater.allowPrerelease=manifest.version.includes('-');
  updater.disableWebInstaller=true;
  updater.logger=null;
  updater.setFeedURL({provider:'custom',url:base,updateProvider:VerifiedProvider});
  updater.on('error',()=>{});
  updater.on('download-progress',progress);
  const result=await updater.checkForUpdates();
  requireValid(result?.isUpdateAvailable && result.updateInfo.version===manifest.version);
  return updater;
}
module.exports={lookup,downloader};
