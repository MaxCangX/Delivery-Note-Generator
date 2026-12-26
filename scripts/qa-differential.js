'use strict';
// Test-only loopback transport. Never install or execute a downloaded file.
const {app}=require('electron');
const fs=require('node:fs');
const http=require('node:http');
const path=require('node:path');
const assert=require('node:assert/strict');
const {filename,verifyFile,verifyManifest,digest}=require('../src/main/update/trust');
const {downloader}=require('../src/main/update/github');
const {NsisUpdater}=require('electron-updater');
const {ElectronAppAdapter}=require('electron-updater/out/ElectronAppAdapter');
assert(!app.isPackaged);
const [previous,version]=process.argv.slice(2);
fs.mkdirSync('qa-output',{recursive:true});
const dir=fs.mkdtempSync(path.resolve('qa-output/range-'));
console.log(path.basename(dir));
app.setPath('userData',dir);
app.setVersion(previous);
let cache;
Object.defineProperty(ElectronAppAdapter.prototype,'baseCachePath',{get:()=>cache});
Object.defineProperty(ElectronAppAdapter.prototype,'appUpdateConfigPath',{get:()=>path.resolve('assets/app-update.yml')});
NsisUpdater.prototype.isUpdaterActive=()=>true;
const json=name=>JSON.parse(fs.readFileSync(path.join('release',version,name)));
const config=json('manifest.json').updates;
async function check(arch,missing) {
  const m=verifyManifest(json('manifest-'+arch+'.json'),config,version,arch);
  const old=filename(previous,arch);
  const bytes={maps:0,range:0,full:0};
  cache=path.join(dir,arch+(missing?'-full':'-diff'));
  const baseCache=path.join(cache,'smart-delivery-note-label-generator-updater');
  fs.mkdirSync(baseCache,{recursive:true});
  fs.copyFileSync(path.join('release',previous,old),path.join(baseCache,'installer.exe'));
  const server=http.createServer((req,res)=>{
    const name=path.basename(req.url.split('?')[0]);
    if(![m.name,m.name+'.blockmap',old+'.blockmap'].includes(name) || missing && name.endsWith('.blockmap')) {
      res.writeHead(404);res.end();return;
    }
    const file=path.join('release',name.startsWith(old)?previous:version,name);
    const size=fs.statSync(file).size;
    const range=/^bytes=(\d+)-(\d+)$/.exec(req.headers.range||'');
    const start=range?Number(range[1]):0,end=range?Number(range[2]):size-1;
    bytes[range?'range':name.endsWith('.blockmap')?'maps':'full']+=end-start+1;
    res.setHeader('Content-Length',end-start+1);
    res.setHeader('Accept-Ranges','bytes');
    if(range) res.setHeader('Content-Range','bytes '+start+'-'+end+'/'+size);
    res.writeHead(range?206:200);
    fs.createReadStream(file,{start,end}).pipe(res);
  });
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  try {
    const target={manifest:m,base:'http://127.0.0.1:'+server.address().port+'/v'+version+'/'};
    let progress=0;
    const updater=await downloader(target,()=>progress++);
    updater.logger={info(){},warn(){},error(msg){console.log(msg.slice(0,220));}};
    const [file]=await updater.downloadUpdate();
    await verifyFile(file,m);
    const received=bytes.maps+bytes.range+bytes.full;
    const stats={arch,missing,size:m.size,...bytes,received,saved:m.size-received,progress};
    console.log(stats);
    fs.writeFileSync(path.join(cache,'stats.json'),JSON.stringify(stats));
    assert.equal(bytes.full,missing?m.size:0);
    assert(missing||bytes.range>0);
    const cached=await downloader(target,()=>{});
    const [again]=await cached.downloadUpdate();
    assert.equal((await digest(again)).sha256,m.sha256);
    assert.equal(received,bytes.maps+bytes.range+bytes.full);
  } finally { server.close(); }
}
app.whenReady().then(async()=>{
  for(const arch of ['arm64','x64']) for(const missing of [false,true]) await check(arch,missing);
  app.quit();
}).catch(e=>{console.error(e);app.exit(1);});
