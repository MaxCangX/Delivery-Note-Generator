'use strict';
const fs=require('node:fs');
const path=require('node:path');
const {verifyFile}=require('./trust');
const {snapshot,launch}=require('./prepare');
const github=require('./github');
const defaults={autoCheck:true,autoDownload:true,channel:'stable'};
const valid=(k,v)=>Object.hasOwn(defaults,k) && (k==='channel'?['stable','test'].includes(v):typeof v==='boolean');

function controller({version,arch,config,preferences,notify,install,source=github}) {
  const state={...defaults,version,arch,status:'尚未检查更新',busy:false};
  try {
    const saved=JSON.parse(fs.readFileSync(preferences,'utf8'));
    for(const [k,v] of Object.entries(saved)) if(valid(k,v)) state[k]=v;
    if(Number.isFinite(saved.checked)) state.checked=saved.checked;
  } catch { /* First run or invalid local preferences. */ }
  const save=()=>fs.writeFileSync(preferences,JSON.stringify(state,['autoCheck','autoDownload','channel','checked']));
  const emit=(status,values={})=>notify({...Object.assign(state,values,{status})});
  let target,file,token,failures=0,retry=0;
  async function download() {
    const {manifest:m}=target;
    token=new (require('electron-updater').CancellationToken)();
    emit('正在下载更新',{progress:null});
    try {
      const updater=await source.downloader(target,({percent,transferred,total,bytesPerSecond})=>{
        if(state.status==='正在下载更新') emit(state.status,{progress:{percent,transferred,total,bytesPerSecond}});
      });
      if(!token.cancelled) [file]=await updater.downloadUpdate(token);
      if(token.cancelled) return emit('已取消下载');
      emit('正在验证更新');
      await verifyFile(file,m);
      emit('更新下载完成',{ready:true});
    } catch(e) {
      if(token.cancelled) return emit('已取消下载');
      if(state.status==='正在验证更新' || /checksum|sha512|signature|验证/i.test(e.message)) {
        target=null;
        return emit('更新验证失败',{available:false,ready:false});
      }
      throw e;
    } finally { token=null; }
  }
  async function run(action,key,value) {
    if(action==='state') return {...state};
    if(action==='cancel' && state.status==='正在下载更新') token?.cancel();
    if(state.busy) return;
    if(action==='set' && valid(key,value)) {
      const old=state[key];
      state[key]=value;
      try { save(); } catch { state[key]=old; return emit('更新偏好保存失败'); }
      if(key==='channel') {
        target=file=null;
        return emit('尚未检查更新',{ready:false,available:false,latest:null,notes:'',progress:null});
      }
      return emit(state.status);
    }
    if(action==='later' && state.ready) return emit('等待重启安装');
    if(action==='auto' && (!state.autoCheck || state.ready || Date.now()<retry || config?.isolated || !config?.repository)) return;
    state.busy=true;
    try {
      if(action==='check'||action==='auto') {
        if(config?.isolated || !config?.repository || !config.keys?.length) return emit('此构建尚未启用在线更新');
        file=target=null;
        emit('正在检查更新',{checked:Date.now(),ready:false,available:false,latest:null,notes:'',progress:null});
        save();
        target=await source.lookup(config,state);
        failures=retry=0;
        if(!target) return emit('当前已是最新版本');
        const m=target.manifest;
        emit('发现新版本',{latest:m.version,notes:m.notes,available:true});
        if(state.autoDownload) await download();
      } else if(action==='download' && target && !state.ready) await download();
      else if(action==='install' && state.ready && file && target) {
        emit('正在验证更新');
        try { await verifyFile(file,target.manifest); }
        catch { target=null; return emit('更新验证失败',{ready:false,available:false}); }
        try { await install(file,target.manifest,emit); }
        catch(e) { emit('更新安装准备失败 · '+(e.hint || '请检查备份及磁盘空间，稍后重试')); }
      }
    } catch(e) {
      retry=Date.now()+(e.message==='限流'?3600000:Math.min(14400000,60000*2**failures++));
      emit(e.message==='更新验证失败'?e.message:e.message==='限流'?'检查过于频繁，请稍后重试':'网络连接失败，请稍后重试');
    } finally { emit(state.status,{busy:false}); }
  }
  const timer=setTimeout(()=>run('auto'),30000);
  const interval=setInterval(()=>run('auto'),14400000);
  return {run,stop(){clearTimeout(timer);clearInterval(interval);token?.cancel();}};
}

function registerUpdates({app,ipcMain,dialog,database,excelImporter,gate,window}) {
  const config=app.isPackaged && require('../../../package.json').updates;
  const c=controller({config,version:app.getVersion(),arch:process.arch,
    preferences:path.join(app.getPath('userData'),'updates.json'),
    notify:s=>window()?.webContents.send('updates:status',s),
    async install(file,m,emit) {
      const win=window();
      const blocked=()=>gate.active || database.db.isTransaction || excelImporter.pending.size;
      const fail=hint=>{throw Object.assign(new Error(),{hint});};
      if(blocked()) fail('请等待业务任务完成');
      if(await win.webContents.executeJavaScript('window.hasPendingEdits()')) fail('请先保存编辑并关闭业务对话框');
      const {response}=await dialog.showMessageBox(win,{type:'question',buttons:['取消','备份并重启'],cancelId:0,
        defaultId:0,message:'请确认所有工作均已保存。将备份本地数据库并安装 '+m.version+'。'});
      if(response!==1) return emit('等待重启安装');
      if(blocked()) fail('请等待业务任务完成');
      gate.locked=true;
      win.setEnabled(false);
      try {
        if(await win.webContents.executeJavaScript('window.hasPendingEdits()')) fail('请先保存编辑');
        emit('正在备份数据库');
        await excelImporter.whileDatabaseRestores(async()=>{
          await snapshot(database,app.getVersion());
          emit('正在准备安装');
          await verifyFile(file,m);
          const worker=excelImporter.worker;
          if(worker) { await worker.terminate(); excelImporter.worker=null; }
          database.close();
          await launch(file,m);
        });
      } catch(e) {
        try { database.open(); }
        catch { app.exit(1); return; }
        gate.locked=false;
        win.setEnabled(true);
        throw e;
      }
      gate.locked=false;
      app.quit();
    }});
  ipcMain.handle('updates:action',(event,...args)=>{
    const win=window();
    if(win && event.sender===win.webContents && event.senderFrame===win.webContents.mainFrame)
      return c.run(...args);
  });
  app.on('before-quit',event=>{if(gate.locked) event.preventDefault(); else c.stop();});
}
module.exports={controller,registerUpdates};
