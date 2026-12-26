'use strict';
const {app}=require('electron');
const fs=require('node:fs');
const path=require('node:path');
const assert=require('node:assert/strict');
const wait=ms=>new Promise(resolve=>setTimeout(resolve,ms));
if(app.isPackaged) throw Error('Development only');
fs.mkdirSync('qa-output',{recursive:true});
const dir=fs.mkdtempSync(path.resolve('qa-output/ota-'));
app.setPath('appData',dir);
app.setVersion('1.2.0-rc.2');
const deadline=setTimeout(()=>app.exit(2),45000);
app.on('web-contents-created',(_,wc)=>wc.once('did-finish-load',async()=>{
  try {
    const run=s=>wc.executeJavaScript(s);
    await run("document.querySelector('[data-page=settings]').click()");
    await wait(750);
    assert.equal(await run("document.querySelector('#updates strong').innerText"),'尚未检查更新');
    fs.writeFileSync(path.join(dir,'updates.png'),(await wc.capturePage()).toPNG());
    for(const key of ['autoCheck','autoDownload']){
      await run("document.querySelector('[data-pref="+key+"]').click()");
      await wait(120);
      assert.equal(await run("desktopApp.updates.action('state').then(s=>s."+key+")"),false);
    }
    await run("let channel=document.querySelector('[data-pref=channel]');channel.value='test';channel.dispatchEvent(new Event('change'));");
    assert.equal(await run("desktopApp.updates.action('state').then(s=>s.channel)"),'test');
    await run("document.querySelector('[data-action=check]').click()");
    await wait(150);
    assert.match(await run("document.querySelector('#updates strong').innerText"),/尚未启用/);
    assert.equal(await run('window.hasPendingEdits()'),false);
    await run("document.querySelector('#setting-sender-name').dispatchEvent(new Event('input',{bubbles:true}))");
    assert.equal(await run('window.hasPendingEdits()'),true);
    console.log('PASS',path.basename(dir));
    clearTimeout(deadline);
    app.quit();
  } catch(e){console.error(e);app.exit(1);}
}));
require('../src/main/main');
