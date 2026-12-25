/* cloud.js——Google 登入、讀取、暫存、儲存 */
(function(){
'use strict';
/* ================================================================
   v19：資料改存 Google 試算表（2026-12-09 grill 共識，第 1 批）
   - 首頁大按鈕斜切成【編輯模式｜檢視模式】，用 Google 帳號登入
   - 讀寫都經過 Apps Script；每個動作先寫進〈暫存區〉，按【儲存】才寫進〈任務主表〉
   - 打開時有上次沒儲存的 → 問：全部儲存／逐筆看／全部捨棄／先不處理
   - 按返回、登出時有沒儲存的 → 「尚有 n 筆未儲存」【放棄】【停留】【儲存】
   ================================================================ */
var CID='246482775527-4jfjrv3f2iqmb72qqussl5aj1fgg0dps.apps.googleusercontent.com';
var GAS='https://script.google.com/macros/s/AKfycbyTjDnKg_JSgs4MfAbKGnIC_sQO-IOuP2sfG0vtIE_gDYQKAuEA3miRC4d4BwMl1HHs/exec';
var LSK='v19.sess';
var S={sess:null,me:null,res:null,base:{},log:[],timer:null,saving:false,loading:false,lastLoad:0,inSys:false,guard:false,busy:false,mode:'edit',notes:[]};
try{var sv=JSON.parse(localStorage.getItem(LSK)||'null'); if(sv&&sv.sess){S.sess=sv.sess;S.me=sv.me||null;}}catch(e){}
function persist(){try{ if(S.sess)localStorage.setItem(LSK,JSON.stringify({sess:S.sess,me:S.me})); else localStorage.removeItem(LSK);}catch(e){}}
function $(s,r){return (r||document).querySelector(s);}
function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});}
function device(){return /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent)?'手機':'電腦';}
function D(){return window.V19D;}
var toastTm=null;
function toast(msg,ms){var t=$('.v19-toast'); if(!t){t=document.createElement('div');t.className='v19-toast';t.setAttribute('role','status');document.body.appendChild(t);} t.textContent=msg; t.style.display=''; clearTimeout(toastTm); toastTm=setTimeout(function(){t.style.display='none';},ms||3200);}

/* ---------------- 連線 ---------------- */
function api(op,data){
  var body=Object.assign({op:op,sess:S.sess},data||{});
  return fetch(GAS,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(body),redirect:'follow'})
    .then(function(r){ if(!r.ok)throw new Error('連線失敗（'+r.status+'）'); return r.json(); })
    .then(function(j){ if(j&&j.err==='auth'){S.sess=null;persist();} return j; });
}
function errText(r){
  if(!r)return '連不到 Google 試算表';
  var m={auth:'登入已過期，請重新登入',denied:'這個 Google 帳號沒有使用權限，請聯絡系統管理者',token:'Google 登入沒有成功，請再試一次',
    view_only:'這個帳號只有檢視權限',view_soon:'檢視模式的後端還在更新，請稍後再試',preview:'預覽模式不會送出意見',empty:'內容是空的',bad_to:'找不到這位主管',conflict:'試算表剛剛被改過',bad_op:'系統版本不一致，請重新整理頁面',bad_json:'送出的資料格式不對'};
  if(r.err==='server')return 'Google 那邊發生錯誤'+(r.msg?'：'+r.msg:'');
  return m[r.err]||r.msg||String(r.err||'未知錯誤');
}

/* ---------------- Google 登入 ---------------- */
var tokenClient=null, tokenCb=null;
function getToken(){
  return new Promise(function(res,rej){
    if(!(window.google&&google.accounts&&google.accounts.oauth2))return rej(new Error('Google 登入元件還在載入，請過一兩秒再按一次'));
    if(!tokenClient)tokenClient=google.accounts.oauth2.initTokenClient({client_id:CID,scope:'openid email profile',
      callback:function(r){var cb=tokenCb;tokenCb=null;if(cb)cb(r);},
      error_callback:function(e){var cb=tokenCb;tokenCb=null;if(cb)cb({error:(e&&e.type)||'error'});}});
    tokenCb=function(r){ if(r&&r.access_token)res(r.access_token); else rej(new Error(r&&r.error==='popup_closed'?'已關閉 Google 登入視窗':(r&&r.error==='popup_failed_to_open'?'瀏覽器擋住了登入視窗，請允許彈出視窗後再按一次':'Google 登入沒有完成'))); };
    var o={prompt:(S.me&&S.me.email)?'':'select_account'}; if(S.me&&S.me.email)o.hint=S.me.email;
    tokenClient.requestAccessToken(o);
  });
}
function LS(kind,txt,opt){ return window.V19L?window.V19L.start(kind,txt,opt):{set:function(){},creep:function(){},text:function(){},done:function(t,cb){if(cb)cb();},fail:function(){},hide:function(){}}; }
function login(Lh,first){
  return getToken().then(function(t){ if(Lh){Lh.set(25,'驗證 Google 帳號…');Lh.creep(40,3000);} return api('login',{token:t,load:first});}).then(function(r){
    if(Lh&&r&&r.ok)Lh.set(42,'檢查權限…');
    if(!r||!r.ok){var e=new Error(errText(r));e.code=r&&r.err;throw e;}
    S.sess=r.sess; S.me=r.me; S.pre=r.data||null; persist(); paintSplit(); applyTheme(); return r;
  });
}

/* ---------------- 首頁：斜切按鈕 ---------------- */
function homeMsg(html,isErr){var o=$('#desk output'); if(!o)return; o.innerHTML=html||''; o.classList.toggle('v15-err',!!isErr);}
function busy(on){S.busy=on; var w=$('.v19-split'); if(w)w.classList.toggle('busy',!!on);}
function homeSetup(){
  var enter=$('#enter'); if(!enter||$('.v19-split'))return !!enter;
  enter.style.display='none';
  var w=document.createElement('div'); w.className='v19-split';
  w.innerHTML='<button type="button" class="ed"><b>✦ 編輯模式</b><small class="v19-edsub">本人・可以修改</small></button>'
    +'<button type="button" class="vw"><b>檢視模式</b><small>主管・只看＋留意見</small></button>';
  enter.insertAdjacentElement('afterend',w);
  var who=document.createElement('p'); who.className='v19-whoami'; w.insertAdjacentElement('afterend',who);
  var dz=$('#desk .dz'); if(dz)dz.textContent='兩邊都用 Google 帳號登入，第二次起會記住';
  w.querySelector('.ed').addEventListener('click',enterEdit);
  w.querySelector('.vw').addEventListener('click',enterView);
  who.addEventListener('click',function(e){var b=e.target.closest('[data-act]'); if(b&&b.dataset.act==='switch'){S.sess=null;S.me=null;persist();paintSplit();homeMsg('已登出，請重新選擇帳號登入。');}});
  var o=$('#desk output'); if(o)o.addEventListener('click',function(e){var b=e.target.closest('[data-act]'); if(b&&b.dataset.act==='view')enterView();});
  new MutationObserver(paintSplit).observe(enter,{childList:true,characterData:true,subtree:true});
  paintSplit();
  return true;
}
function paintSplit(){
  var sub=$('.v19-edsub'); if(sub)sub.textContent=window.V16PEND?'登入後直接開始教學':'本人・可以修改';
  var who=$('.v19-whoami'); if(who)who.innerHTML=(S.sess&&S.me)?('已登入：'+esc(S.me.name||S.me.email)+'　<button type="button" class="v19-link" data-act="switch">換帳號</button>'):'';
}
function enterEdit(){
  if(S.busy)return;
  homeMsg('');
  var Lh=LS('login',S.sess?'檢查權限…':'等待 Google 登入…',{p0:S.sess?30:5});
  S.pre=null; var first=S.sess?Promise.resolve():login(Lh,{mode:'edit',part:'core'});   /* 第一次：在按鈕的點擊裡直接叫出 Google 視窗 */
  busy(true);
  first.then(function(){ homeMsg('讀取試算表中…'); Lh.set(48,'讀取任務…'); Lh.creep(86,7000); return S.pre||api('load',{mode:'edit',part:'core'}); })
    .then(function(r){
      if(!r||!r.ok){
        Lh.hide();
        if(r&&r.err==='view_only'){homeMsg('這個帳號只有檢視權限。　<button type="button" class="v19-link" data-act="view">改用檢視模式進入</button>',true);return;}
        if(r&&r.err==='auth'){paintSplit();homeMsg('登入已過期，請再按一次「編輯模式」。',true);return;}
        throw new Error(errText(r));
      }
      homeMsg(''); S.mode='edit';
      Lh.set(92,'整理畫面…');
      return new Promise(function(ok){ setTimeout(function(){ try{loadRes(r,{first:true});}finally{Lh.done('完成');ok();} },40); });
    })
    .catch(function(e){Lh.hide();homeMsg(esc(e&&e.message||e),true);})
    .then(function(){busy(false);});
}
function enterView(force){
  if(S.busy)return;
  homeMsg('');
  if(force!=='preview'&&S.sess&&S.me&&S.me.role==='編輯'){
    var d=dlg('<h2>你現在登入的是編輯帳號</h2><p style="margin:8px 0 0;line-height:1.7">目前登入：<b>'+esc(S.me.name||'')+'</b>（'+esc(S.me.email||'')+'）。<br>主管要用<b>自己的 Google 帳號</b>登入，才能留意見；用編輯帳號進檢視模式只是預覽，寫的意見不會送出。</p>'
      +'<div class="v19-btns"><button type="button" class="v19-b pri" data-a="sw" data-focus>換成主管帳號登入</button><button type="button" class="v19-b mute" data-a="pv">只預覽主管看到的畫面</button><button type="button" class="v19-b mute" data-a="x">取消</button></div>',{sm:true});
    d.el.addEventListener('click',function(e){var b=e.target.closest('[data-a]'); if(!b)return; d.close();
      if(b.dataset.a==='sw'){ S.sess=null; S.me=null; persist(); paintSplit(); enterView(); }
      else if(b.dataset.a==='pv')enterView('preview'); });
    return;
  }
  var Lh=LS('login',S.sess?'檢查權限…':'等待 Google 登入…',{p0:S.sess?30:5});
  S.pre=null; var first=S.sess?Promise.resolve():login(Lh,{mode:'view'});
  busy(true);
  first.then(function(){ homeMsg('讀取中…'); Lh.set(48,'讀取任務…'); Lh.creep(86,6000); return S.pre||api('load',{mode:'view'}); })
    .then(function(r){
      if(!r||!r.ok){
        Lh.hide();
        if(r&&r.err==='auth'){paintSplit();homeMsg('登入已過期，請再按一次「檢視模式」。',true);return;}
        throw new Error(errText(r));
      }
      homeMsg(''); S.mode=r.preview?'preview':'view';
      Lh.set(92,'整理畫面…');
      return new Promise(function(ok){ setTimeout(function(){ try{loadRes(r,{first:true});}finally{Lh.done('完成');ok();} },40); });
    })
    .catch(function(e){Lh.hide();homeMsg(esc(e&&e.message||e),true);})
    .then(function(){busy(false);});
}
/* ---------- 第 3 批：AI 由 Apps Script 代打 ---------- */
var AIST={cfg:{},keys:{}}, aiPushT=null;
window.V19AI={
  on:function(){return !!(S.inSys&&S.mode==='edit'&&S.sess);},
  state:function(){return AIST;},
  call:function(p,signal){
    return fetch(GAS,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(Object.assign({op:'ai',sess:S.sess},p)),redirect:'follow',signal:signal})
      .then(function(r){ if(!r.ok)throw new Error('連線失敗（'+r.status+'）'); return r.json(); });
  },
  test:function(p){ return api('aiTest',p).then(function(r){ return (r&&r.ok)?(r.lines||[]):['✕ '+errText(r)]; },function(e){return ['✕ 連不到雲端：'+(e.message||e)];}); },
  setKey:function(pv,key){ return api('aiKey',{pv:pv,key:key}).then(function(r){ if(!r||!r.ok)throw new Error(errText(r)); AIST=r.ai||AIST; return AIST; }); },
  push:function(cfg){ clearTimeout(aiPushT); aiPushT=setTimeout(function(){ api('aiSet',{cfg:cfg}).then(function(r){ if(r&&r.ok&&r.ai)AIST=r.ai; }).catch(function(){}); },800); },
  dropLocal:function(pv){ try{var c=JSON.parse(localStorage.getItem('v9AI')||'{}'); if(c&&c.keys){delete c.keys[pv]; localStorage.setItem('v9AI',JSON.stringify(c));}}catch(e){} }
};
/* ---------- 第 3 批：配色記憶（存在〈帳號〉頁，手機和電腦同步） ---------- */
function applyTheme(){ var k=S.me&&S.me.theme; if(k&&window.V13setTheme&&document.documentElement.dataset.theme!==k)window.V13setTheme(k); }
var themeT=null;
window.addEventListener('v19theme',function(e){
  var k=e.detail; if(!S.sess||!S.me||!k)return;
  S.me.theme=k; persist(); clearTimeout(themeT);
  themeT=setTimeout(function(){ api('theme',{theme:k}).catch(function(){}); },600);
});
function loadArgs(x){return Object.assign({mode:S.mode==='edit'?'edit':'view',part:'core'},x||{});}
/* 登入先拿任務、流程、設定（core）；範本、Skill、Agent Memory、商品更新、AI 狀態（rest）畫面出來後在背景補 */
function mergeRest(r){
  if(r.part!=='core'||!S.rest)return r;
  return Object.assign({},r,{sheets:r.sheets.filter(function(s){return !S.rest.sheets.some(function(x){return x.name===s.name;});}).concat(S.rest.sheets),lib9:S.rest.lib9});
}
function useRest(){ S.res=mergeRest(S.res); D().setTpl(S.res.sheets); if(window.WM9)window.WM9.ingest(S.res); }
var restT=0;
function fetchRest(){
  if(S.mode!=='edit')return Promise.resolve();
  var me=++restT;
  return api('load',{mode:'edit',part:'rest'}).then(function(r){
    if(!r||!r.ok)throw new Error(errText(r)); if(me!==restT||r.part!=='rest')return;
    S.rest=r; AIST=r.ai||AIST; useRest(); return fillBodies(me,0);
  }).catch(function(e){ if(me===restT){console.error(e);toast('範本和 Skill 還沒讀到，請按右上角選單的「重新讀取試算表」',6000);} });
}
/* 長範本的內文放在雲端硬碟，接在後面補 */
function fillBodies(me,k){
  var cloud=S.rest.sheets.some(function(s){return s.name==='範本庫'&&s.values.some(function(v){return v.some(function(x){return String(x).indexOf('☁ 內文在雲端：')===0||String(x).length>3000;});});});
  if(!cloud)return;
  return api('tplBodies',{}).then(function(r){
    if(!r||!r.ok||me!==restT)return; var t=S.rest.sheets.filter(function(s){return s.name==='範本庫';})[0], h=-1;
    t.values.some(function(v,i){if(v.indexOf('範本ID')>=0){h=i;return true;}});
    var a=t.values[h].indexOf('範本ID'), b=t.values[h].indexOf('內容');
    t.values.slice(h+1).forEach(function(v){var x=r.bodies[v[a]]; if(x!=null)v[b]=x; else if(x===null)v[b]='<p>（這個範本的內文在雲端硬碟讀不到，請確認檔案沒有被刪除）</p>';});
    useRest(); if(r.more&&k<8)return fillBodies(me,k+1);
  });
}

/* ---------------- 載入資料 ---------------- */
function curView(){var b=$('#dashTabs button.on');return b?b.dataset.v:'dash';}
function setView(v){var b=$('#dashTabs [data-v="'+v+'"]'); if(b&&!b.classList.contains('on'))b.click();}
function loadRes(r,opt){
  opt=opt||{};
  var keep=opt.first?null:curView(), y=window.scrollY;
  S.loading=true;
  try{
    r=mergeRest(r); S.res=r; S.lastLoad=Date.now(); if(r.notes)S.notes=r.notes; if(r.ai)AIST=r.ai;
    if(r.me){ var th0=S.me&&S.me.theme; S.me=Object.assign({},S.me||{},r.me); if(S.me.theme&&S.me.theme!==th0)persist(); applyTheme(); }
    D().loadWb(D().wbFromSheets(r.sheets),{name:'Google 試算表',cloud:true});
    var out=null; if(opt.payload)out=D().apply(opt.payload);
    S.base=D().snapshot();
    if(keep){setView(keep);try{window.scrollTo(0,y);}catch(e){}}
    if(out&&out.skipped.length)showSkipped(out.skipped);
  }finally{S.loading=false;}
  paintBar();
  if(opt.first){
    S.inSys=true; armGuard(); if(r.part==='core')fetchRest(); setTimeout(function(){window.needXLSX().catch(function(){});},6000); if(S.mode==='edit')barSetup(); paintBar();
    if(S.mode==='edit'&&r.stage&&r.stage.payload)setTimeout(function(){showUnsaved(r.stage);},450);
    if(S.go)setTimeout(openGo,350);
  }
  if(window.V19M)window.V19M.loaded(r);
}
function reload(){
  if(S.saving)return;
  var p=D().pending().total?D().payload():null;
  var Lh=LS('load','重新讀取試算表…',{p0:10}); Lh.creep(85,5000);
  flushStage().then(function(){return api('load',loadArgs({noStage:true}));}).then(function(r){
    if(!r||!r.ok)throw new Error(errText(r));
    Lh.set(92,'整理畫面…');
    setTimeout(function(){ try{loadRes(r,{payload:p});}finally{Lh.done('完成');} toast(p?'已重新讀取，你還沒儲存的變更已套回':'已重新讀取'); fetchRest(); },40);
  }).catch(function(e){Lh.hide();toast('讀取失敗：'+(e.message||e),5000);});
}
function quietReload(){
  if(!S.inSys||S.saving||S.loading||document.hidden||(window.FlowEdit&&window.FlowEdit.isOpen()))return;
  if(Date.now()-S.lastLoad<5*60*1000)return;
  if(D().pending().total||anyOverlay()||(window.V19M&&window.V19M.draftNote()))return;
  api('load',loadArgs({noStage:true})).then(function(r){ if(r&&r.ok&&!D().pending().total&&!anyOverlay()){loadRes(r,{});fetchRest();} }).catch(function(){});
}

/* ---------------- 頂端：未儲存／儲存／帳號 ---------------- */
function barSetup(){
  var sum=$('#post>summary'); if(!sum||$('.v19-bar'))return;
  var b=document.createElement('span'); b.className='v19-bar';
  b.innerHTML='<button type="button" class="v19-st" data-act="review"></button>'
    +'<button type="button" class="v19-nt" data-act="notes" hidden>主管意見<span class="c"></span></button>'
    +'<button type="button" class="v19-save" data-act="save">儲存<span class="v19-n"></span></button>'
    +'<button type="button" class="v19-acc" data-act="menu" aria-haspopup="menu"></button>';
  sum.insertBefore(b,sum.querySelector('.thdots')||null);
  b.addEventListener('click',function(e){var t=e.target.closest('[data-act]'); if(!t)return; e.preventDefault(); e.stopPropagation(); act(t.dataset.act,t);});
}
function paintBar(msg){
  var n=(S.inSys&&D())?D().pending().total:0;
  var st=$('.v19-st'), sv=$('.v19-save'), acc=$('.v19-acc');
  if(st){st.textContent=msg||(n?('● '+n+' 筆未儲存'):'✓ 已存到試算表'); st.classList.toggle('dirty',!!n&&!msg);}
  if(sv){sv.disabled=!n||S.saving; var k=sv.querySelector('.v19-n'); if(k)k.textContent=n;}
  if(acc&&S.me)acc.textContent=(S.me.name||S.me.email)+' ▾';
  var nt=$('.v19-nt'); if(nt){var all=(S.notes||[]).filter(function(x){return !x.fromOwner;}), u=all.filter(function(x){return !x.read;}).length;
    nt.hidden=!all.length; var c=nt.querySelector('.c'); if(c){c.textContent=u||''; c.style.display=u?'':'none';} nt.title=u?('主管意見 '+u+' 則未讀'):'主管意見';}
  if(window.V19M)window.V19M.paint();
}
function act(a,el){
  if(a==='save')save();
  else if(a==='menu')menu(el);
  else if(a==='review')openReview();
  else if(a==='notes'&&window.V19M)window.V19M.openNotes();
}
function closeMenu(){var m=$('.v19-menu'); if(m)m.remove(); document.removeEventListener('click',closeMenu,true);}
function menu(el){
  if($('.v19-menu')){closeMenu();return;}
  var m=document.createElement('div'); m.className='v19-menu'; m.setAttribute('role','menu');
  m.innerHTML='<div class="hd">'+esc(S.me?S.me.email:'')+'<br>'+esc(S.me?S.me.role:'')+'</div>'
    +'<button type="button" data-m="reload" role="menuitem">重新讀取試算表</button>'
    +'<button type="button" data-m="review" role="menuitem">看未儲存清單</button>'
    +(S.res&&S.res.backupUrl?'<a href="'+esc(S.res.backupUrl)+'" target="_blank" rel="noopener" role="menuitem">下載備份（.xlsx）</a>':'')
    +(S.res&&S.res.sheetUrl?'<a href="'+esc(S.res.sheetUrl)+'" target="_blank" rel="noopener" role="menuitem">打開 Google 試算表</a>':'')
    +'<button type="button" data-m="mobile" role="menuitem">切到手機版</button>'
    +'<button type="button" data-m="logout" role="menuitem">登出</button>';
  document.body.appendChild(m);
  var r=el.getBoundingClientRect(); m.style.top=(r.bottom+6)+'px'; m.style.left=Math.max(8,Math.min(window.innerWidth-m.offsetWidth-8,r.right-m.offsetWidth))+'px';
  m.addEventListener('click',function(e){var b=e.target.closest('[data-m]'); closeMenu(); if(!b)return;
    if(b.dataset.m==='reload')reload(); else if(b.dataset.m==='review')openReview(); else if(b.dataset.m==='logout')logout(); else if(b.dataset.m==='mobile'&&window.V19M)window.V19M.toMobile();});
  setTimeout(function(){document.addEventListener('click',function h(e){ if(!m.contains(e.target)){closeMenu();document.removeEventListener('click',h,true);} },true);},0);
}

/* ---------------- 暫存：每個動作寫進〈暫存區〉 ---------------- */
function onChange(){
  if(!S.inSys||S.loading||!D()||S.mode!=='edit')return;
  var snap=D().snapshot(), d=D().diff(S.base,snap);
  S.base=snap;
  if(d.length){S.log=S.log.concat(d); clearTimeout(S.timer); S.timer=setTimeout(flushStage,1200);}
  paintBar();
}
function flushStage(){
  clearTimeout(S.timer);
  if(!S.log.length||!S.inSys||S.mode!=='edit')return Promise.resolve();
  var log=S.log; S.log=[];
  var p=D().payload();
  return api('stage',{device:device(),log:log,payload:p.n?JSON.stringify(p):'',n:p.n}).then(function(r){
    if(!r||!r.ok){S.log=log.concat(S.log); toast('暫存沒有送出：'+errText(r),4000);}
  }).catch(function(){S.log=log.concat(S.log);});
}

/* ---------------- 儲存 ---------------- */
function save(){
  if(S.saving||!S.inSys)return Promise.resolve(false);
  if(!D().pending().total){toast('目前沒有要儲存的變更');return Promise.resolve(true);}
  S.saving=true; paintBar('儲存中…');
  var nTot=D().pending().total, Lh=LS('save','寫入 '+nTot+' 筆…',{p0:8}); Lh.creep(80,Math.min(9000,2500+nTot*300));
  return flushStage().then(function(){return D().cloudSave();}).then(function(out){
    if(!out||!out.ok){S.saving=false; paintBar(); Lh.hide(); if(out&&out.lines)infoDlg('沒有儲存',out.lines.join('\n')); return false;}
    if(out.none){S.saving=false; paintBar(); Lh.hide(); return true;}
    S.saving=false;
    Lh.set(90,'讀回確認…');
    loadRes(out.res,{});
    Lh.done('已儲存');
    if(out.problems&&out.problems.length)infoDlg('已儲存，但有地方請確認',out.lines.join('\n'));
    else toast('✓ 已儲存到試算表（新增 '+out.n.news+'、修改 '+out.n.mods+'、刪除 '+out.n.dels+(out.n.tpl?'、範本 '+out.n.tpl:'')+'）');
    return true;
  }).catch(function(e){S.saving=false; paintBar(); Lh.fail('沒有儲存'); toast('儲存沒有完成：'+(e&&e.message||e),6000); return false;});
}
function discardAll(){
  S.log=[]; clearTimeout(S.timer);
  return api('discard').then(function(r){
    if(!r||!r.ok)throw new Error(errText(r));
    if(S.res)loadRes(S.res,{});
    return true;
  }).catch(function(e){toast('捨棄沒有完成：'+(e.message||e),5000);return false;});
}

/* ---------------- 對話框 ---------------- */
function dlg(html,opt){
  opt=opt||{};
  var b=document.createElement('div'); b.className='v19-back';
  b.innerHTML='<section class="v19-dlg'+(opt.sm?' sm':'')+'" role="dialog" aria-modal="true">'+html+'</section>';
  document.body.appendChild(b);
  var close=function(){b.remove();document.removeEventListener('keydown',onKey);};
  var onKey=function(e){if(e.key==='Escape'&&opt.esc!==false){e.preventDefault();close();if(opt.onEsc)opt.onEsc();}};
  document.addEventListener('keydown',onKey);
  var f=b.querySelector('[data-focus]')||b.querySelector('button'); if(f)setTimeout(function(){try{f.focus();}catch(e){}},30);
  return {el:b,close:close};
}
function infoDlg(title,text){
  var d=dlg('<h2>'+esc(title)+'</h2><pre class="v19-pre">'+esc(text)+'</pre><div class="v19-btns"><button type="button" class="v19-b soft" data-x>知道了</button></div>');
  d.el.querySelector('[data-x]').onclick=d.close;
}
function opsHtml(items,withX){
  return '<ul class="v19-ops">'+items.map(function(it){
    return '<li><span class="k">'+esc(it.kind)+'</span><span class="b">'+esc((it.p?it.p+'・':'')+it.nf)+(it.detail?'<small>'+esc(it.detail)+'</small>':'')+'</span>'
      +(withX?'<span class="x"><button type="button" class="v19-b mute sm" data-drop="'+esc(it.key)+'">還原這筆</button></span>':'')+'</li>';
  }).join('')+'</ul>';
}
var ICO_CLOCK='<span class="ico"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/></svg></span>';
var ICO_SAVE='<span class="ico"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 4h11l3 3v13H5z"/><path d="M8 4v5h7V4M8 20v-6h8v6"/></svg></span>';

function leftTxt(at){var t=Date.parse(String(at||'').replace(' ','T')+':00+08:00'); if(isNaN(t))return ''; var n=Math.ceil((t+7*864e5-Date.now())/864e5); return '<br><b>'+(n>0?'再 '+n+' 天沒處理會自動捨棄':'今天會自動捨棄')+'</b>';}
/* 打開時：上次有沒儲存的 */
function showUnsaved(st){
  var p; try{p=JSON.parse(st.payload);}catch(e){return;}
  var items=D().describe(p); if(!items.length)return;
  var at=String(st.at||'').replace(/^(\d{4})-(\d{2})-(\d{2})/,function(m,y,mo,d){return (+mo)+'/'+(+d);});
  var d=dlg(ICO_CLOCK+'<h2>上次有 '+items.length+' 筆還沒儲存</h2><div class="sub">'+esc(at)+' 最後一次操作・在'+esc(st.device||'')+'上'+leftTxt(st.at)+'</div>'
    +opsHtml(items,false)
    +'<div class="v19-btns"><button type="button" class="v19-b pri" data-a="save" data-focus>全部儲存</button>'
    +'<div class="v19-btns row" style="margin-top:0"><button type="button" class="v19-b soft" data-a="review">逐筆看</button><button type="button" class="v19-b bad" data-a="discard">全部捨棄</button></div>'
    +'<button type="button" class="v19-b link" data-a="later">先不處理（橘點保留，之後再決定）</button></div>'
    +'<div class="sub" style="text-align:center">儲存前會先檢查這幾格有沒有在別處被改過</div>',{esc:false});
  d.el.addEventListener('click',function(e){
    var b=e.target.closest('[data-a]'); if(!b)return; var a=b.dataset.a; d.close();
    if(a==='discard'){discardAll().then(function(ok){if(ok)toast('已捨棄上次沒儲存的 '+items.length+' 筆');});return;}
    applyStaged(p);
    if(a==='save')save(); else if(a==='review')openReview();
  });
}
function applyStaged(p){
  S.loading=true; var out; try{out=D().apply(p); S.base=D().snapshot();}finally{S.loading=false;}
  paintBar();
  if(out.skipped.length){
    showSkipped(out.skipped);
    S.log.push(['略過（別處已改）','','','','',out.skipped.length+' 筆']); flushStage();
  }
}
function showSkipped(list){
  infoDlg('有 '+list.length+' 筆沒有套回','這幾筆在別的裝置或試算表已經被改過，以試算表為準：\n\n'+list.map(function(x){return '・'+(x.p||'')+'／'+String(x.nf||'').split('\n')[0].slice(0,40)+'：'+x.why;}).join('\n'));
}
/* 未儲存清單：逐筆看、逐筆還原 */
function openReview(){
  if(!S.inSys)return;
  var p=D().payload(), items=D().describe(p);
  if(!items.length){toast('目前沒有未儲存的變更');return;}
  var d=dlg(ICO_SAVE+'<h2>未儲存 '+items.length+' 筆</h2><div class="sub">按「還原這筆」會把那一筆改回試算表裡的內容</div>'+opsHtml(items,true)
    +'<div class="v19-btns row"><button type="button" class="v19-b bad" data-a="discard">全部捨棄</button><button type="button" class="v19-b pri" data-a="save" data-focus>儲存</button></div>'
    +'<div class="v19-btns" style="margin-top:6px"><button type="button" class="v19-b link" data-a="close">關閉</button></div>');
  d.el.addEventListener('click',function(e){
    var x=e.target.closest('[data-drop]');
    if(x){ var q=D().drop(D().payload(),x.dataset.drop); d.close(); loadRes(S.res,{payload:q}); onChangeForce(); if(q.n)openReview(); return; }
    var b=e.target.closest('[data-a]'); if(!b)return; var a=b.dataset.a; d.close();
    if(a==='save')save(); else if(a==='discard')discardAll().then(function(ok){if(ok)toast('已捨棄');});
  });
}
function onChangeForce(){ S.log.push(['還原一筆','','','','','']); var p=D().payload(); clearTimeout(S.timer); S.timer=setTimeout(flushStage,600); }

/* 按返回、登出：尚有 n 筆未儲存 */
function leaveDlg(n,cb,o){
  o=o||{};
  var d=dlg(ICO_SAVE+'<h2>'+esc(o.title||('尚有 '+n+' 筆未儲存'))+'</h2><div class="v19-btns row" style="margin-top:20px">'
    +'<button type="button" class="v19-b bad" data-a="discard">放棄</button><button type="button" class="v19-b mute" data-a="stay" data-focus>停留</button><button type="button" class="v19-b pri" data-a="save">'+esc(o.ok||'儲存')+'</button></div>',{sm:true,onEsc:function(){cb('stay');}});
  d.el.addEventListener('click',function(e){var b=e.target.closest('[data-a]'); if(!b)return; d.close(); cb(b.dataset.a);});
}
function anyOverlay(){return !!document.querySelector('.m-back,.m-pop-back,.v19-pjpop,.v19-back,#dgMask,#gdDlg,#pastDlg,#endPop,.v9-back,.pdlg-back,.fback,.v16-back,.v16-back3,#v18Ask');}
function armGuard(){
  if(S.guard)return; S.guard=true;
  try{history.pushState({v19:1},'');}catch(e){}
  window.addEventListener('popstate',onPop);
}
function onPop(){
  if(!S.inSys)return;
  var ov=document.querySelector('.v19-back,#dgMask,#gdDlg,#pastDlg,#endPop,.v9-back,.pdlg-back,.fback,.v16-back,.v16-back3,#v18Ask')||document.querySelector('.v19-pjpop');
  if(ov){ try{history.pushState({v19:1},'');}catch(e){}
    if(ov.classList.contains('m-back')){if(window.V19M)window.V19M.closeSheet(); else ov.remove(); return;}
    if(ov.classList.contains('v19-back')){ov.remove();return;}
    document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true})); return; }
  if(window.V19M&&window.V19M.back()){ try{history.pushState({v19:1},'');}catch(e){} return; }
  if(S.mode!=='edit'){
    var dk=window.V19M&&window.V19M.draftNote();
    if(!dk){ release(); history.back(); return; }
    try{history.pushState({v19:1},'');}catch(e){}
    leaveDlg(1,function(c){ if(c==='stay')return; if(c==='save'){window.V19M.sendDraft();return;} window.V19M.dropDraft(); release(); history.go(-2); },{title:'尚有 1 則意見未送出',ok:'送出'});
    return;
  }
  var n=D().pending().total;
  if(!n){ release(); history.back(); return; }
  try{history.pushState({v19:1},'');}catch(e){}
  leaveDlg(n,function(c){
    if(c==='stay')return;
    var go=function(){release(); window.__DIRTY=0; history.go(-2);};
    if(c==='discard')discardAll().then(function(ok){if(ok)go();});
    else save().then(function(ok){if(ok)go();});
  });
}
function release(){S.guard=false; window.removeEventListener('popstate',onPop);}
function logout(){
  if(S.mode!=='edit'){
    var dk=window.V19M&&window.V19M.draftNote(), bye=function(){ api('logout').catch(function(){}).then(function(){ S.sess=null;S.me=null;persist(); S.inSys=false; release(); location.reload(); }); };
    if(S.mode==='preview'){location.reload();return;}
    if(!dk){bye();return;}
    leaveDlg(1,function(c){ if(c==='stay')return; if(c==='save'){window.V19M.sendDraft();return;} window.V19M.dropDraft(); bye(); },{title:'尚有 1 則意見未送出',ok:'送出'});
    return;
  }
  var n=D()?D().pending().total:0;
  var out=function(){ api('logout').catch(function(){}).then(function(){ S.sess=null;S.me=null;persist(); S.inSys=false; window.__DIRTY=0; release(); location.reload(); }); };
  if(!n){out();return;}
  leaveDlg(n,function(c){ if(c==='stay')return; if(c==='discard')discardAll().then(function(ok){if(ok)out();}); else save().then(function(ok){if(ok)out();}); });
}

/* ---------------- 週報信的箭頭連結：#pj=代碼.步驟號 → 登入後打開那個專案、停在那一步 ---------------- */
function pjId(cat,p){ var s=String(cat||'')+'\u0001'+String(p||''), h=0x811c9dc5; for(var i=0;i<s.length;i++){ h^=s.charCodeAt(i); h=Math.imul(h,0x01000193)>>>0; } return h.toString(36); }
function readGo(){
  if(/^#sub\b/.test(location.hash||'')){ S.go={sub:true}; try{history.replaceState(history.state,'',location.pathname+location.search);}catch(e){} return true; }
  var m=/^#pj=([0-9a-z]+)(?:\.([0-9.]+))?/.exec(location.hash||''); if(!m)return false;
  S.go={id:m[1],no:m[2]!=null?m[2]:null};
  try{history.replaceState(history.state,'',location.pathname+location.search);}catch(e){}
  return true;
}
function openGo(){
  var g=S.go; if(!g||!S.inSys)return; S.go=null;
  if(g.sub){ if(window.V19SUB)window.V19SUB.open(); return; }
  var ins=[]; try{ins=window.V17F.instances();}catch(e){}
  var hit=null; ins.forEach(function(i){ if(!hit&&pjId(i.cat,i.name)===g.id)hit=i; });
  if(!hit){ toast('找不到信裡的這個專案（可能已改名、結案或刪除）',5000); return; }
  if(window.V19M&&window.V19M.isOn()){ window.V19M.openProj(hit.key,g.no); return; }
  if(window.V19PJ&&window.V19PJ.close)window.V19PJ.close();
  setView('dash');
  setTimeout(function(){ if(window.V19PJ&&window.V19PJ.open)window.V19PJ.open(hit.key,g.no); },60);
}
function goOnHome(){
  if(!S.go)return;
  if(S.sess&&S.me&&S.me.role==='編輯'&&!S.go.sub){ setTimeout(function(){ if(!S.inSys&&!S.busy)enterEdit(); },250); return; }
  if(S.sess&&S.me&&S.me.role==='檢視'){ setTimeout(function(){ if(!S.inSys&&!S.busy)enterView(); },250); return; }
  homeMsg(S.go.sub?'登入後會打開「📬 訂閱」設定。':'登入後會直接打開信裡點的那個專案。');
}

/* ---------------- 啟動 ---------------- */
function init(){
  try{applyTheme();}catch(e){}
  readGo();
  var tries=0, t=setInterval(function(){ var ok=homeSetup(); if(ok||++tries>40){ clearInterval(t); if(ok)goOnHome(); } },150);
  window.addEventListener('hashchange',function(){ if(readGo()){ if(S.inSys)openGo(); else goOnHome(); } });
  var prev=window.V17onExp;
  window.V17onExp=function(c){ var r; if(prev)r=prev.apply(this,arguments); try{onChange();}catch(e){console.error(e);} return r; };
  setInterval(function(){try{onChange();}catch(e){}},4000);
  setInterval(quietReload,60*1000);
  window.addEventListener('focus',quietReload);
  document.addEventListener('visibilitychange',function(){ if(document.hidden)flushStage(); else quietReload(); });
  window.addEventListener('pagehide',function(){ try{ if(S.log.length&&S.sess){ var p=D().payload(); navigator.sendBeacon&&navigator.sendBeacon(GAS,new Blob([JSON.stringify({op:'stage',sess:S.sess,device:device(),log:S.log,payload:p.n?JSON.stringify(p):'',n:p.n})],{type:'text/plain'})); S.log=[]; } }catch(e){} });
}
window.V19={refreshRest:fetchRest, api:api, errText:errText, save:save, reload:reload, toast:toast, openReview:openReview, logout:logout, dlg:dlg, setNotes:function(n){S.notes=n||[];paintBar();}, switchAcc:function(){ api('logout').catch(function(){}).then(function(){ S.sess=null;S.me=null;persist(); S.inSys=false; release(); location.reload(); }); }, refreshUI:function(){ try{window.refreshAll();}catch(e){} paintBar(); }, state:function(){return {inSys:S.inSys,me:S.me,mode:S.mode,res:S.res,lastLoad:S.lastLoad,saving:S.saving,notes:S.notes,pending:D()?D().pending():null,logQueued:S.log.length};}};
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init); else init();
})();
