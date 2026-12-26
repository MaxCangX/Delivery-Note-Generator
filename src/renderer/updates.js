'use strict';
(()=>{
  const api=window.desktopApp.updates;
  const card=document.createElement('section');
  card.className='settings-card wide';
  card.id='updates';
  card.innerHTML=`<div class="update-row"><h2>软件更新</h2><span id="update-version"></span></div>
    <div class="update-row"><strong role="status"></strong><span class="muted"></span></div>
    <progress hidden max="100"></progress><output></output><pre hidden></pre>
    <div class="update-row choices">
      <label>更新渠道 <select aria-label="更新渠道" data-pref="channel"><option value="stable">正式版</option><option value="test">测试版</option></select></label>
      <label><input type="checkbox" data-pref="autoCheck">自动检查更新</label>
      <label><input type="checkbox" data-pref="autoDownload">自动下载更新</label>
    </div>
    <div class="settings-actions">
      <button class="primary-button" data-action="check">检查更新</button>
      <button class="primary-button" data-action="download" hidden>下载更新</button>
      <button class="ghost-button" data-action="cancel" hidden>取消下载</button>
      <button class="primary-button" data-action="install" hidden>重启并安装</button>
      <button class="ghost-button" data-action="later" hidden>稍后安装</button>
    </div>`;
  document.querySelector('#settings-page .settings-grid').prepend(card);
  const find=s=>card.querySelector(s);
  const mb=n=>(n/1048576).toFixed(2)+' MB';
  let lastReady=false;
  function paint(s) {
    find('#update-version').textContent='当前版本 '+s.version+' · '+s.arch;
    find('strong').textContent=s.status+(s.latest?' · '+s.latest:'');
    find('.muted').textContent='上次检查  '+(s.checked?new Date(s.checked).toLocaleString('zh-CN'):'暂无');
    find('pre').textContent=s.notes||'';
    find('pre').hidden=!s.notes;
    const p=s.progress;
    find('progress').hidden=!p;
    find('progress').value=p?.percent||0;
    find('output').textContent=p?Math.round(p.percent)+'% · '+mb(p.transferred)+' / '+mb(p.total)+' · '+mb(p.bytesPerSecond)+'/秒':'';
    const visible={check:!s.ready,download:s.available&&!s.ready&&!s.busy,cancel:s.status==='正在下载更新',
      install:s.ready,later:s.ready&&s.status!=='等待重启安装'};
    for(const b of card.querySelectorAll('button')) {
      b.hidden=!visible[b.dataset.action];
      b.disabled=s.busy&&b.dataset.action!=='cancel';
      b.onclick=()=>api.action(b.dataset.action);
    }
    for(const input of card.querySelectorAll('[data-pref]')) {
      const k=input.dataset.pref,prop=k==='channel'?'value':'checked';
      input[prop]=s[k];
      input.disabled=s.busy;
      input.onchange=()=>api.action('set',k,input[prop]);
    }
    if(s.ready&&!lastReady) toast('更新已验证，请在设置中选择重启安装','success');
    lastReady=s.ready;
  }
  api.subscribe(paint);
  api.action('state').then(paint);
  window.hasPendingEdits=()=>!!document.querySelector('dialog[open],#loading:not(.hidden)') ||
    [...document.querySelectorAll('#settings-page [id^="setting-"]')].some(e=>e.dataset.edited);
  document.addEventListener('input',e=>{
    if(e.target.id.startsWith('setting-')) e.target.dataset.edited='1';
  });
})();
