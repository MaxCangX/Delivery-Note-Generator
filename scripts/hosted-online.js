'use strict';
// Disposable Windows VMs only. Only the initial installer is launched by this driver.
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path');
const {execFileSync,spawn}=require('node:child_process');
const {pipeline}=require('node:stream/promises');
const {setTimeout:sleep}=require('node:timers/promises');
const {snapshot,hash}=require('./hosted-data');
const {lookup}=require('../src/main/update/github');
const {verifyManifest,verifyFile,info,filename,digest}=require('../src/main/update/trust');
const {TARGET_ARCH:arch,MODE:mode,APPDATA,LOCALAPPDATA,RUNNER_TEMP}=process.env;
const config={repository:'MaxCangX/Delivery-Note-Generator',keys:require('../release-keys.json')};
const profile=path.join(APPDATA,'Smart Delivery Note & Label Generator');
const cache=path.join(LOCALAPPDATA,'smart-delivery-note-label-generator-updater');
const data=path.join(profile,'data'),db=path.join(data,'delivery-notes.sqlite');
const read=f=>JSON.parse(fs.readFileSync(f));
const ps=script=>execFileSync('powershell.exe',['-NoProfile','-NonInteractive','-Command',script],{encoding:'utf8',timeout:60000}).trim();
async function wait(fn,seconds=60){
  const end=Date.now()+seconds*1000;
  do{const value=await fn();if(value)return value;await sleep(1000);}while(Date.now()<end);
  throw Error('Timeout '+String(fn).slice(0,120));
}
async function connect(){
  const url=await wait(async()=>{
    try{return (await (await fetch('http://127.0.0.1:9345/json/list')).json()).find(p=>p.type==='page'&&p.url.startsWith('file:'))?.webSocketDebuggerUrl;}
    catch{return null;}
  });
  const socket=new WebSocket(url);
  await new Promise((resolve,reject)=>{socket.onopen=resolve;socket.onerror=reject;});
  let id=0;
  const run=expression=>new Promise((resolve,reject)=>{
    socket.onmessage=event=>{
      const msg=JSON.parse(event.data);
      if(msg.id!==id)return;
      if(msg.error||msg.result.exceptionDetails)return reject(Error('Renderer evaluation failed'));
      resolve(msg.result.result.value);
    };
    socket.send(JSON.stringify({id:++id,method:'Runtime.evaluate',params:{expression,awaitPromise:true,returnByValue:true}}));
  });
  await wait(()=>run('!!window.desktopApp?.updates'));
  const action=(...args)=>run('window.desktopApp.updates.action(...'+JSON.stringify(args)+')');
  return {run,action,state:()=>action('state')};
}
async function get(url){
  const res=await fetch(url,{signal:AbortSignal.timeout(180000)});
  assert.equal(res.status,200);
  return res;
}
async function audit(dir){
  const prior={version:'1.1.1-rc.27',arch};
  assert.equal(await lookup(config,{...prior,channel:'stable'}),null);
  const latest=await lookup(config,{...prior,channel:'test'});
  assert.equal(latest.manifest.version,'1.2.0-rc.4');
  assert.equal(await lookup(config,{version:latest.manifest.version,arch,channel:'test'}),null);
  const releases=await (await get('https://api.github.com/repos/'+config.repository+'/releases?per_page=100')).json();
  for(const n of [2,3,4]){
    const version='1.2.0-rc.'+n;
    const release=releases.find(r=>r.tag_name==='v'+version);
    assert(release.prerelease&&!release.draft&&release.published_at);
    assert.equal(release.assets.length,11);
    const base='https://github.com/'+config.repository+'/releases/download/v'+version+'/';
    const name=filename(version,arch);
    const folder=path.join(dir,version);
    fs.mkdirSync(folder);
    const file=asset=>path.join(folder,asset);
    const signature='manifest-'+arch+'.json',metadata='test-'+arch+'.yml';
    for(const asset of [name,name+'.blockmap',signature,metadata,'SHA256SUMS.txt','CHANGELOG.md','manifest.json']){
      const item=release.assets.find(a=>a.name===asset);
      assert.equal(item.browser_download_url,base+asset);
      await pipeline((await get(base+asset)).body,fs.createWriteStream(file(asset),{flags:'wx'}));
      const result=await digest(file(asset));
      assert.equal(result.size,item.size);
      assert.equal('sha256:'+result.sha256,item.digest);
    }
    const manifest=verifyManifest(read(file(signature)),config,version,arch);
    await verifyFile(file(name),manifest);
    assert.deepEqual(read(file(metadata)),info(manifest));
    assert(JSON.parse(require('node:zlib').gunzipSync(fs.readFileSync(file(name+'.blockmap')))).files.length);
    assert.equal(manifest.notes,fs.readFileSync(file('CHANGELOG.md'),'utf8').trim());
    assert.equal(read(file('manifest.json')).version,version);
    console.log('PASS anonymous audit',arch,version,manifest.sha256);
  }
}
async function main(){
  assert.equal(process.env.RUNNER_ENVIRONMENT,'github-hosted');
  assert.equal(process.env.GITHUB_REPOSITORY,config.repository);
  assert(['probe','first','chain','fallback','resume','audit'].includes(mode));
  assert(['arm64','x64'].includes(arch));
  const resume=mode==='resume';
  if(!resume)assert(!fs.existsSync(profile)&&!fs.existsSync(cache));
  const dir=resume?process.env.CHAIN_DIR:fs.mkdtempSync(path.join(RUNNER_TEMP,'online-'));
  assert.equal(path.dirname(dir),path.resolve(RUNNER_TEMP));
  if(mode==='audit')return audit(dir);
  const record=path.join(dir,'baseline.json');
  const dest=path.join(dir,'app'),exe=path.join(dest,'SmartDelivery.exe');
  const initial='1.2.0-rc.2';
  const base='https://github.com/'+config.repository+'/releases/download/v'+initial+'/';
  if(!resume){
    const m=verifyManifest(await (await get(base+'manifest-'+arch+'.json')).json(),config,initial,arch);
    assert.deepEqual(await (await get(base+'test-'+arch+'.yml')).json(),info(m));
    const map=Buffer.from(await (await get(base+m.name+'.blockmap')).arrayBuffer());
    assert(JSON.parse(require('zlib').gunzipSync(map)).files.length);
    const installer=path.join(dir,m.name);
    await pipeline((await get(base+m.name)).body,fs.createWriteStream(installer,{flags:'wx'}));
    await verifyFile(installer,m);
    console.log('Anonymous initial download',arch,m.size,m.sha256,map.length);
    const prior={version:'1.1.1-rc.27',arch};
    assert.equal(await lookup(config,{...prior,channel:'stable'}),null);
    const latest=(await lookup(config,{...prior,channel:'test'})).manifest.version;
    console.log('Test only',latest);
    assert.equal(latest,mode==='probe'?initial:'1.2.0-rc.3');
    execFileSync(installer,['/S','/D='+dest],{windowsVerbatimArguments:true,timeout:180000});
    fs.mkdirSync(data,{recursive:true});
  }
  const inspect=(version,seed=false)=>{
    const body=fs.readFileSync(exe);
    assert.equal(body.readUInt16LE(body.readUInt32LE(60)+4),arch==='arm64'?0xaa64:0x8664);
    execFileSync(exe,[require.resolve('./hosted-data'),version,db,seed?'seed':'verify'],{
      env:{...process.env,TEST_DIR:dir,ELECTRON_RUN_AS_NODE:'1'},stdio:'inherit',timeout:90000});
  };
  if(!resume)inspect(initial,true);
  const files=['标签.xlsx','送货单.xlsx'].map(f=>path.join(dir,f));
  if(!resume){
    const hashes=files.map(f=>hash(fs.readFileSync(f)));
    for(const f of files)fs.copyFileSync(f,f+'.backup',fs.constants.COPYFILE_EXCL);
    fs.writeFileSync(record,JSON.stringify({before:snapshot(db),hashes}),{flag:'wx'});
  }
  const {before,hashes}=read(record);
  const compare=file=>{
    const after=snapshot(file);
    for(const table of Object.keys(before))assert.deepEqual(after[table],before[table],table);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    for(const suffix of ['','.backup'])assert.deepEqual(files.map(f=>hash(fs.readFileSync(f+suffix))),hashes);
    console.log('All values, keys, relations and file hashes verified',Object.keys(before).length);
  };
  const running=()=>ps('(Get-Process SmartDelivery -ErrorAction SilentlyContinue | Where-Object MainWindowHandle -ne 0).Id | Out-String');
  for(const n of resume?[4]:mode==='first'?[3,4]:[3]){
    const version='1.2.0-rc.'+(n-1),target='1.2.0-rc.'+n;
    const child=spawn(exe,['--remote-debugging-port=9345','--remote-debugging-address=127.0.0.1'],{stdio:'ignore'});
    child.unref();
    const {run,action,state}=await connect();
    assert.equal((await state()).version,version);
    assert.equal((await state()).arch,arch);
    await action('set','autoCheck',false);
    await action('set','autoDownload',false);
    await action('set','channel','stable');
    await action('check');
    assert.equal((await state()).status,'当前已是最新版本');
    await action('set','channel','test');
    compare(db);
    const cached=path.join(cache,'installer.exe');
    console.log('Initial checks passed',version,arch,'installer cached',fs.existsSync(cached));
    if(mode==='probe'||(mode==='first'&&n===4))return;
    if(n===4)console.log('WAITING FOR PUBLIC RC4');
    await wait(async()=>{
      await action('check');
      const s=await state();
      if(s.latest){assert.equal(s.latest,target);return true;}
      if(n===3)throw Error(s.status);
      await sleep(59000);
    },1800);
    const manifest=verifyManifest(await (await get(base.replace(initial,target)+'manifest-'+arch+'.json')).json(),config,target,arch);
    if(mode==='fallback'){
      assert(fs.existsSync(cached));
      fs.renameSync(cached,cached+'.withheld');
    }
    const start=Date.now();
    await action('download');
    const s=await state();
    assert(s.ready,s.status);
    const bytes=s.progress?.transferred;
    console.log('CDN',JSON.stringify({version,target,arch,full:manifest.size,bytes,saving:1-bytes/manifest.size,ms:Date.now()-start,progress:s.progress}));
    assert(bytes>0&&bytes===s.progress.total);
    const pending=path.join(cache,'pending',manifest.name);
    await verifyFile(pending,manifest);
    if(mode==='fallback'){assert.equal(bytes,manifest.size);console.log('Verified full fallback');return;}
    assert(bytes<manifest.size,'No differential transfer');
    await run("void window.desktopApp.updates.action('install')");
    const confirm=ps(`
      $ErrorActionPreference='Stop'
      Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
      Add-Type -Namespace Acceptance -Name Native -MemberDefinition '
        [System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool PostMessage(IntPtr window, uint message, IntPtr w, IntPtr l);
        [System.Runtime.InteropServices.DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr window, uint flags);
        [System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr window, out Rect bounds);
        public struct Rect {public int left,top,right,bottom;}
        public static bool Click(IntPtr link){
          Rect r;
          if(!GetClientRect(link,out r)||r.right<2||r.bottom<2)return false;
          var point=new IntPtr((r.bottom/2<<16)|(r.right/2));
          return PostMessage(link,513,new IntPtr(1),point) && PostMessage(link,514,IntPtr.Zero,point);
        }'
      $root=[Windows.Automation.AutomationElement]::RootElement
      $pidFilter=New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty,${child.pid})
      $name=-join ([char[]](22791,20221,24182,37325,21551))
      $button=New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::NameProperty,$name)
      for($i=0;$i -lt 80;$i++){
        foreach($w in $root.FindAll([Windows.Automation.TreeScope]::Children,$pidFilter)){
          foreach($b in $w.FindAll([Windows.Automation.TreeScope]::Descendants,$button)){
            if($i -eq 2){[Console]::Error.WriteLine(($b.Current.ClassName+' '+$b.Current.ControlType.ProgrammaticName+' '+$b.Current.NativeWindowHandle))}
            if(!$b.Current.IsEnabled){continue}
            $handle=$b.Current.NativeWindowHandle
            if($handle -and $b.Current.ClassName -eq 'CCCommandLink'){
              $dialog=[Acceptance.Native]::GetAncestor([IntPtr]$handle,2)
              $owner=[Windows.Automation.AutomationElement]::FromHandle($dialog)
              if($owner.Current.ProcessId -ne ${child.pid} -or $owner.Current.ClassName -ne '#32770'){throw 'Unexpected dialog'}
              if(![Acceptance.Native]::Click([IntPtr]$handle)){throw 'Command link failed'}
            }elseif($handle -and $b.Current.ClassName -eq 'Button'){
              if(![Acceptance.Native]::PostMessage([IntPtr]$handle,245,[IntPtr]::Zero,[IntPtr]::Zero)){throw 'Click failed'}
            }elseif($b.Current.ControlType -eq [Windows.Automation.ControlType]::Button -and $b.Current.IsKeyboardFocusable){
              $b.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
            }else{continue}
            'confirmed';exit
          }
        }
        Start-Sleep -Milliseconds 300
      }`);
    if(confirm!=='confirmed')throw Error('Confirmation failed '+(await state()).status);
    await wait(async()=>{
      if(child.exitCode!==null)return true;
      const current=await Promise.race([state(),sleep(3000)]);
      if(current && !current.busy)throw Error(current.status);
      return false;
    },120);
    const pid=await wait(running,180);
    assert(Number(pid)>0&&Number(pid)!==child.pid);
    await sleep(3000);
    assert.equal(running(),pid);
    const backups=fs.readdirSync(data).filter(name=>name.startsWith('before-update-'));
    assert.equal(backups.length,n-2);
    const folder=backups.map(name=>path.join(data,name)).find(p=>read(path.join(p,'backup.json')).version===version);
    const saved=path.join(folder,'delivery-notes.sqlite');
    assert.equal(hash(fs.readFileSync(saved)),read(path.join(folder,'backup.json')).sha256);
    compare(saved);
    compare(db);
    console.log('Restarted NSIS',target,pid);
    assert.equal(ps('(Get-Process -Id '+pid+').CloseMainWindow()'),'True');
    await wait(()=>!running());
    await sleep(3000);
    inspect(target);
    compare(db);
    console.log('PASS',arch,version,target);
    if(mode==='chain')fs.appendFileSync(process.env.GITHUB_ENV,'CHAIN_DIR='+dir+'\n');
  }
}
main().then(()=>process.exit(0)).catch(e=>{console.error(e.message,e.stack?.split('\n').slice(1,4));process.exit(1);});
