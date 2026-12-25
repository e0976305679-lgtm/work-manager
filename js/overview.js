/* overview.js——專案總覽與三大頁的版面、教學、工作回報 */
(()=>{
'use strict';
/* ================================================================
   v16（2026-12-06 grill 共識）：外框、頁籤、甘特圖問題卡、負責人收合、
   箭頭節點連動、教學（8 個問題）
   ================================================================ */
const $=s=>document.querySelector(s), $$=(s,r)=>Array.prototype.slice.call((r||document).querySelectorAll(s));
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const RM=()=>{try{return matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){return false;}};
const hasData=()=>typeof FULL!=='undefined'&&FULL&&FULL.t&&FULL.t.length>0;
const curView=()=>{const b=$('#dashTabs button.on');return b?b.dataset.v:(document.body.getAttribute('data-view')||'dash');};
const setView=v=>{if(curView()!==v&&window.setView)window.setView(v);};

/* ---------- 【教學】按鈕 ---------- */
window.V16TEACH=n=>'<button type="button" class="v16-teach" data-v16teach="'+n+'" title="一步一步帶你做一次">教學</button>';

/* ---------- 頁籤：01 → 02 → 03 ---------- */
const TABS={dash:['01','專案總覽','全局進度掌握'],flow:['02','日曆排程','每日工作安排與執行'],gantt:['03','甘特圖','時程管理與任務調度'],agent:['04','Agent 協作','任務打包與成果驗收']};
function dressTabs(){
  $$('#dashTabs button[data-v]').forEach(b=>{
    if(b.querySelector('.v16-tno'))return;
    const t=TABS[b.dataset.v]; if(!t)return;
    const bd=b.querySelector('.v15-badge');
    b.innerHTML='<span class="v16-tno">'+t[0]+'</span><span class="v16-tt"><b>'+t[1]+'</b><small>'+t[2]+'</small></span>';
    if(bd)b.appendChild(bd);
    b.setAttribute('aria-label',t[1]+'：'+t[2]);
  });
  const cnt=$('#dashCnt'), sm=$('#post>summary'), dots=sm&&sm.querySelector('.thdots');
  if(cnt&&sm&&cnt.parentNode!==sm){cnt.classList.add('v16-cnt');sm.insertBefore(cnt,dots||null);}
}

/* ---------- 甘特圖：問題卡 ⑥⑦⑧＋面板 ---------- */
let PREVST=null, PREVRG=null;
function onlyOver(){return !!(FILTERS.statuses&&FILTERS.statuses.size===1&&FILTERS.statuses.has('逾期'));}
function toggleOnlyOver(){
  if(typeof FILTERS==='undefined')return;
  const rg=k=>{const b=document.querySelector('#rangeBar [data-gr="'+k+'"]');if(b)b.click();};
  if(onlyOver()){FILTERS.statuses=PREVST?new Set(PREVST):null;PREVST=null;if(PREVRG)rg(PREVRG);PREVRG=null;}
  else{PREVST=FILTERS.statuses?Array.from(FILTERS.statuses):null;FILTERS.statuses=new Set(['逾期']);
    const on=document.querySelector('#rangeBar button.rg-on');PREVRG=on?on.dataset.gr:null;if(PREVRG!=='all')rg('all');}
  try{buildStatusChips();applyFilters();}catch(e){console.error(e);}
  renderQG();
}
function soonTpls(){
  const F=window.V16F, TL=window.TPLLIB; if(!F||!TL||!window.APP||!APP.src)return [];
  let ins=[]; try{ins=F.instances().filter(i=>!i.ch.roundDone&&!i.ch.mixed&&i.ch.cur!=null);}catch(e){return [];}
  const R=new Map(ins.map(i=>[i,F.rankOf(i)]));
  ins.sort((a,b)=>{const A=R.get(a),B=R.get(b);return (A.tier-B.tier)||(A.k<B.k?-1:(A.k>B.k?1:0));});
  const out=[],seen={};
  for(const i of ins){ if(out.length>=2)break; const n=i.ch.nodes[i.ch.cur];
    TL.forStep(i.cat,n.tp.no).forEach(t=>{if(out.length<2&&!seen[t.key]){seen[t.key]=1;out.push({t:t,lb:i.cat+' #'+n.tp.no});}}); }
  return out;
}
function renderQG(){
  const box=$('#v16QG'); if(!box)return;
  const ok=hasData()&&window.APP&&APP.src;
  const ov=ok?FULL.t.filter(t=>t.st==='逾期').length:0;
  const T=window.V16TEACH, n=(window.APP&&APP.tpl||[]).length, soon=ok?soonTpls():[];
  box.innerHTML=
    '<div class="v16-qc q6"><div class="v16-qh"><span class="v16-qn">⑥ 哪些任務逾期？</span>'+T(6)+'</div>'
     +'<div class="v16-num">'+ov+'</div><div class="v16-sub">筆子任務逾期</div>'
     +'<button type="button" class="v16-btn v16-end'+(onlyOver()?' on':'')+'" id="v16OnlyOver"'+(ok?'':' disabled')+'>'+(onlyOver()?'✓ 只看逾期（再按一下恢復）':'只看逾期')+'</button></div>'
    +'<div class="v16-qc q7"><div class="v16-qh"><span class="v16-qn">⑦ 協助快速完成，時程如何調整？</span>'+T(7)+'</div>'
     +(soon.length?'<div class="v16-soon"><span class="lb">這幾天會用到：</span>'+soon.map(x=>'<div class="it"><span title="'+esc(x.t.name+'（'+x.lb+'）')+'">'+esc(x.t.name)+'（'+esc(x.lb)+'）</span><button type="button" data-ta="quick" data-tk="'+esc(x.t.key)+'">複製</button></div>').join('')+'</div>':'')
     +'<div class="v16-sub">時程：直接拖曳長條改日期，放開後可按「復原」</div>'
     +'<button type="button" class="v16-btn dark v16-end" id="v16OpenLib"'+(ok?'':' disabled')+'>開啟範本庫　'+n+'</button></div>'
    +'<div class="v16-qc v16-big q8"><div class="v16-qh"><span class="v16-qn">⑧ 新專案如何拆解？</span>'+T(8)+'</div>'
     +'<div class="v16-bigt"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="9" y="3" width="6" height="11" rx="3"></rect><path d="M5 11a7 7 0 0 0 14 0M12 18v3"></path></svg>交辦轉任務（AI）</div>'
     +'<div class="v16-sub" style="color:inherit;opacity:.92">貼上會議筆記或口頭交辦，AI 比對〈循環步驟表〉和近 12 個月的專案，推薦流程並寫好專案與子任務名稱。</div>'
     +'<div class="v16-chips"><span>① 貼上交辦</span><span>② 確認送出內容</span><span>③ 挑流程・排入</span></div>'
     +'<button type="button" class="v16-btn v16-end" id="v16OpenAI"'+(ok?'':' disabled')+'>開始交辦</button></div>';
}
function buildGantt(){
  const wrap=$('.wrap'), eb=$('#expBar'); if(!wrap||!eb)return;
  if(!$('#v16QG')){const q=document.createElement('div');q.id='v16QG';q.className='v16-qrow';wrap.insertBefore(q,eb);}
  let g=$('#v16G');
  if(!g){g=document.createElement('div');g.id='v16G';const lg=$('#expLog');(lg||eb).insertAdjacentElement('afterend',g);}
  const flt=$('.wrap .filters');
  [flt,$('#ocWrap'),$('#gInfo'),$('#scroll'),$('#ocLanes'),$('.wrap .note')].forEach(el=>{if(el&&el.parentNode!==g)g.appendChild(el);});
  /* 負責人 ▾ 與 操作提示 */
  if(flt&&!$('#v16OwnBtn')){
    const ob=document.createElement('button');ob.type='button';ob.id='v16OwnBtn';ob.textContent='負責人 ▾';
    ob.onclick=()=>{document.body.classList.toggle('v16-own');ownLbl();};
    const fc=$('#filterCount'); flt.insertBefore(ob,fc||null);
    const tp=document.createElement('details');tp.id='v16Tips';
    tp.innerHTML='<summary><button type="button" id="v16TipBtn" tabindex="-1">操作提示</button></summary><div class="pop"><ul>'
      +'<li>排序可切換「逾期優先／開始日 新→舊」，打開時自動捲到今天</li><li>點專案列展開子任務；雙擊專案名稱可整案改名</li>'
      +'<li>拖曳長條改日期，放開後右下角可按「復原」或 Ctrl+Z</li><li>雙擊子任務長條，打開編輯視窗</li>'
      +'<li>網頁上的新增、修改、排入，要按最下面的「儲存到試算表」才會寫進檔案</li></ul></div>';
    tp.querySelector('#v16TipBtn').addEventListener('click',e=>{e.preventDefault();tp.open=!tp.open;});
    flt.appendChild(tp);
    document.addEventListener('click',e=>{if(tp.open&&!tp.contains(e.target))tp.open=false;});
  }
}
function ownLbl(){
  const b=$('#v16OwnBtn'); if(!b)return;
  const parts=[];
  if($('#ocColorBtn.oc-on'))parts.push('上色');
  if($('#ocNameBtn.oc-on'))parts.push('顯示名字');
  if($('#ocLaneBtn.oc-on'))parts.push('檔期表');
  const chips=$$('#ocChips .oc-chip'), off=chips.filter(c=>c.classList.contains('off'));
  if(off.length){const on=chips.filter(c=>!c.classList.contains('off'));parts.push(on.length===1?'只看'+on[0].dataset.o:'隱藏 '+off.length+' 人');}
  b.textContent='負責人'+(parts.length?'：'+parts.join('・'):'')+(document.body.classList.contains('v16-own')?' ▴':' ▾');
  b.classList.toggle('on',parts.length>0||document.body.classList.contains('v16-own'));
}

/* ---------- 箭頭節點 ↔ 待辦連動 ---------- */
function hlCard(card,i){
  if(!card)return;
  $$('.v16-arw .v16-a',card).forEach(b=>b.classList.toggle('hl',+b.dataset.v16i===i));
  const ul=card.querySelector(':scope > ul.nodes'); if(!ul)return;
  Array.prototype.forEach.call(ul.children,(li,j)=>li.classList.toggle('v16-hl',j===i));
}
window.V16hlApply=root=>{
  const F=window.V16F&&window.V16F.FLOW;
  $$('.fcard',root||document).forEach(card=>{
    const arw=card.querySelector('.v16-arw[data-v16k]'); if(!arw)return;
    let i=-1;
    if(F&&F.v16hl&&F.v16hl.key===arw.dataset.v16k)i=F.v16hl.i;
    else{const c=arw.querySelector('.v16-a.cur');if(c)i=+c.dataset.v16i;}
    hlCard(card,i);
  });
};
function onHover(e){
  const a=e.target.closest&&e.target.closest('.fcard .v16-arw .v16-a'); if(!a)return;
  const card=a.closest('.fcard'), arw=a.closest('.v16-arw'), i=+a.dataset.v16i;
  hlCard(card,i);
  const F=window.V16F&&window.V16F.FLOW; if(F)F.v16hl={key:arw.dataset.v16k,i:i};
}
document.addEventListener('mouseover',onHover);
document.addEventListener('focusin',onHover);
document.addEventListener('click',e=>{
  const a=e.target.closest&&e.target.closest('.pjrow .v16-arw .v16-a'); if(!a||a.closest('.v17-head'))return;
  try{const it=a.closest('.pjitem'); if(it&&window.V17SEL)window.V17SEL(it.dataset.pk,+a.dataset.v16i); if(window.V17DASH)window.V17DASH.hideHC();}catch(_){}
  const item=a.closest('.pjitem'), F=window.V16F&&window.V16F.FLOW; if(!item)return;
  if(F)F.v16hl={key:item.dataset.pk,i:+a.dataset.v16i};
  const x=item.querySelector('[data-pexp]'); if(x)x.click();
});
/* 日曆排程重畫時也套用 */
(()=>{const fp=$('#flowPanel'); if(!fp||!window.MutationObserver)return;
  let tm=null; new MutationObserver(()=>{clearTimeout(tm);tm=setTimeout(()=>window.V16hlApply(fp),0);}).observe(fp,{childList:true});})();

/* ---------- 切換頁面後 ---------- */
window.V16afterView=v=>{
  dressTabs();
  if(v==='gantt'){buildGantt();renderQG();ownLbl();}
};

/* ================================================================
   教學：畫面微暗＋光暈＋發亮圓點＋提示框；一步一步帶到做完
   ================================================================ */
const IC={
  tap:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 11V5a1.5 1.5 0 0 1 3 0v5M12 10V4a1.5 1.5 0 0 1 3 0v6M15 10V6a1.5 1.5 0 0 1 3 0v8a6 6 0 0 1-6 6h-1a6 6 0 0 1-5-2.7L4 15a1.5 1.5 0 0 1 2.5-1.7L9 16"/></svg>',
  eye:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>',
  cal:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/></svg>',
  play:'<svg viewBox="0 0 24 24" fill="currentColor"><path d="M7 4l13 8-13 8z"/></svg>',
  hover:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"><path d="M5 3l14 8-6 2-3 6z"/></svg>',
  edit:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"><path d="M4 20h4L19 9l-4-4L4 16z"/></svg>',
  drag:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 12h18M7 8l-4 4 4 4M17 8l4 4-4 4"/></svg>',
  copy:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V5a1 1 0 0 0-1-1H5a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h3"/></svg>',
  mic:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5 11a7 7 0 0 0 14 0M12 18v3"/></svg>',
  list:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/></svg>',
  clock:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>',
  key:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="8" cy="15" r="4"/><path d="M11 12l9-9M17 6l3 3"/></svg>',
  x:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>'
};
const firstVis=sel=>{for(const el of $$(sel)){const r=el.getBoundingClientRect();if(r.width>0&&r.height>0)return el;}return null;};
const nameOk=()=>{const i=$('#v9NameIn');return i?i.closest('.v9-dlg').querySelector('[data-a=ok]'):null;};
const libDlg=()=>{const d=$('.v9-dlg.v16-wide');return d&&d.isConnected?d:null;};
const aiDlg=()=>$('.v9-dlg.v16-ai');
const SCRIPTS={
  1:{view:'dash',steps:[
    {sel:'#dashPanel .pjlist',ic:'list',tx:'每一行是一個還在跑的專案',sub:'上面五張數字卡是全部子任務的狀況',on:'next'},
    {sel:'#projTgl',ic:'tap',tx:'點這裡，看全部專案（含已完成）',on:'click'}]},
  2:{view:'dash',steps:[
    {sel:()=>firstVis('#dashPanel .pjrow .v16-a.wide')||firstVis('#dashPanel .pjrow .v16-arw'),ic:'eye',tx:'紅＝逾期、藍綠＝目前做到這一步',sub:'其他箭頭只寫步驟號',on:'next'},
    {sel:()=>firstVis('#dashPanel .pjrow:not(.v17-head) [data-pexp]'),ic:'tap',tx:'點專案名稱，攤開細項',on:'click'},
    {sel:()=>firstVis('#dashPanel .v17-cta:not([disabled])'),ic:'tap',tx:'按【工作回報】，看這一步卡在哪',sub:'也可以在這裡補寫一則',on:'click',skipIf:()=>!firstVis('#dashPanel .v17-cta:not([disabled])')},
    {sel:()=>firstVis('#dashPanel .v17-head .v16-arw'),ic:'tap',tx:'點其他箭頭，切換看那一步',sub:'雙擊箭頭或按右邊「收起」可以收回',on:'click',within:'.v16-a'}]},
  3:{view:'flow',steps:[
    {sel:'#v16QF .q3 .load',ic:'clock',tx:'今天該做的工時／每天可用的工時',sub:'長條滑過去可以看細項',on:'next'},
    {sel:'#fCap',ic:'edit',tx:'改成你今天實際能工作的時數',sub:'改完按「下一步」',on:'next'},
    {sel:()=>firstVis('#flowPanel .mcal .dc.td'),ic:'tap',tx:'點今天，看今天要做的事',on:'click'}]},
  4:{view:'flow',changes:true,steps:[
    {sel:'#flowPanel .mcal',ic:'cal',tx:'先點你要的那一天',on:'click',within:'.dc,.dn,.more'},
    {sel:'#v16QF .q4 .v16-lq',ic:'play',tx:'選一個類別按下去',sub:'找不到就點「全部 16 種 ▾」',on:'click',within:'[data-launch]'},
    {sel:nameOk,ic:'tap',tx:'確認專案名稱，按「確定」',on:'click',wait:15000}]},
  5:{view:'flow',steps:[
    {sel:'#tglDone',ic:'tap',tx:'按這裡，讓已完成的也顯示在日曆上',on:'click'},
    {sel:'#flowPanel .calnav [data-mv="-1"]',ic:'cal',tx:'往回翻，看上個月完成了什麼',on:'click'}]},
  6:{view:'gantt',changes:true,steps:[
    {sel:'#v16OnlyOver',ic:'tap',tx:'按這裡，只看逾期的任務',on:'click'},
    {sel:()=>firstVis('#content .row.proj'),ic:'tap',tx:'點專案列，展開子任務',on:'click'},
    {sel:()=>firstVis('#content .subwrap .bar:not(.predbar)'),ic:'edit',tx:'雙擊子任務長條，可以改日期',on:'dblclick'}]},
  7:{view:'gantt',changes:true,steps:[
    {sel:'#v16OpenLib',ic:'tap',tx:'打開範本庫',on:'click'},
    {sel:()=>{const d=libDlg();return d&&firstVis('.v9-dlg.v16-wide .v16-tc .ac button.pri');},ic:'copy',tx:'一鍵複製，貼到信件或 AI 就能用',on:'click'},
    {sel:()=>{const d=libDlg();return d&&d.querySelector('[data-x]');},ic:'x',tx:'關閉範本庫',on:'click'},
    {sel:()=>firstVis('#content .row.proj'),ic:'tap',tx:'點開一個專案',on:'click'},
    {sel:()=>firstVis('#content .subwrap .bar:not(.predbar)'),ic:'drag',tx:'拖曳長條改日期',sub:'放開後右下角可按「復原」',on:'drag'}]},
  8:{view:'gantt',changes:true,steps:[
    {sel:'#v16OpenAI',ic:'mic',tx:'開始交辦',on:'click'},
    {sel:'#v9Key',ic:'key',tx:'先貼上 API key',sub:'按「存到雲端」，手機和電腦共用',on:'next',skipIf:()=>{const k=$('#v9Key');return !k||!!k.value.trim()||!!(window.V19AI&&window.V19AI.on()&&window.V9&&V9.aiCfg&&(V9.aiCfg().keys[V9.aiCfg().provider]||''));}},
    {sel:'#v9Note',ic:'edit',tx:'貼上會議筆記或交辦內容',sub:'貼好按「下一步」',on:'next'},
    {sel:'#v9Mask',ic:'tap',tx:'遮罩並預覽要送出的內容',on:'click'},
    {sel:'#v9Send',ic:'mic',tx:'送出給 AI',sub:'等它整理，大約 20～90 秒',on:'click'},
    {sel:()=>{const d=aiDlg();return d&&d.getAttribute('data-step')==='3'?d.querySelector('#v9Land'):null;},ic:'tap',tx:'看過推薦卡和步驟，按這裡排入',on:'click',wait:200000,waitTx:'AI 整理中，好了會自動繼續…'}]}
};
let TR=null;
function tEl(id,tag){let e=document.getElementById(id);if(!e){e=document.createElement(tag||'div');e.id=id;document.body.appendChild(e);}return e;}
function endTour(){
  if(!TR)return; clearInterval(TR.poll); cancelAnimationFrame(TR.raf); clearTimeout(TR.adv);
  ['v16Hole','v16Dot','v16Tip'].forEach(id=>{const e=document.getElementById(id);if(e)e.remove();});
  TR=null;
}
window.V16TOUR=q=>{
  endTour();
  const S=SCRIPTS[q]; if(!S)return;
  if(!hasData()){alert('請先載入工作進度表（Excel），才能開始教學。');return;}
  TR={q:q,S:S,i:-1,el:null,armed:false};
  setView(S.view);
  setTimeout(nextStep,60);
};
function nextStep(){
  if(!TR)return; clearInterval(TR.poll); clearTimeout(TR.adv);
  TR.i++; TR.el=null; TR.armed=false; TR.down=false;
  if(TR.i>=TR.S.steps.length){doneTour();return;}
  const st=TR.S.steps[TR.i];
  if(st.skipIf){try{if(st.skipIf()){nextStep();return;}}catch(e){}}
  TR.t0=Date.now(); hideHole();
  if(st.waitTx)showTip(null,st,true);
  TR.poll=setInterval(findTarget,150); findTarget();
}
function resolve(st){try{return typeof st.sel==='function'?st.sel():firstVis(st.sel);}catch(e){return null;}}
function findTarget(){
  if(!TR)return; const st=TR.S.steps[TR.i], el=resolve(st);
  if(el&&el.isConnected){
    const r=el.getBoundingClientRect();
    if(r.width>0&&r.height>0){
      clearInterval(TR.poll); TR.el=el; TR.armed=true;
      if(r.top<70||r.bottom>innerHeight-20){try{el.scrollIntoView({block:'center',behavior:RM()?'auto':'smooth'});}catch(e){}}
      showTip(el,st,false); loop(); return;
    }
  }
  if(Date.now()-TR.t0>(st.wait||5000)){clearInterval(TR.poll);showLost(st);}
}
function hideHole(){['v16Hole','v16Dot'].forEach(id=>{const e=document.getElementById(id);if(e)e.style.display='none';});}
function loop(){
  if(!TR)return;
  cancelAnimationFrame(TR.raf);
  const tick=()=>{
    if(!TR)return;
    const st=TR.S.steps[TR.i]; if(!st)return;
    if(TR.el&&!TR.el.isConnected){const n=resolve(st);if(n)TR.el=n;}
    if(TR.el&&TR.el.isConnected)place(TR.el);
    TR.raf=requestAnimationFrame(tick);
  };
  TR.raf=requestAnimationFrame(tick);
}
function place(el){
  const r=el.getBoundingClientRect(), pad=6;
  const h=tEl('v16Hole'), d=tEl('v16Dot'), tip=document.getElementById('v16Tip');
  h.style.display='';d.style.display='';
  h.style.left=(r.left-pad)+'px';h.style.top=(r.top-pad)+'px';h.style.width=(r.width+pad*2)+'px';h.style.height=(r.height+pad*2)+'px';
  d.style.left=(r.right-6)+'px';d.style.top=(r.top-12)+'px';
  if(tip&&!tip.classList.contains('done')){
    const tw=tip.offsetWidth, th=tip.offsetHeight, m=14;
    let x, y;
    if(r.bottom+m+th<innerHeight){y=r.bottom+m;x=r.left;}
    else if(r.top-m-th>0){y=r.top-m-th;x=r.left;}
    else if(r.right+m+tw<innerWidth){x=r.right+m;y=Math.max(12,r.top);}
    else{x=r.left-m-tw;y=Math.max(12,r.top);}
    x=Math.max(12,Math.min(x,innerWidth-tw-12)); y=Math.max(12,Math.min(y,innerHeight-th-12));
    tip.style.left=x+'px';tip.style.top=y+'px';
  }
}
function showTip(el,st,waiting){
  const tip=tEl('v16Tip'), n=TR.S.steps.length;
  tip.className=''; tip.setAttribute('role','dialog'); tip.setAttribute('aria-live','polite');
  tip.innerHTML='<div class="r1"><span class="ic">'+(IC[waiting?'clock':st.ic]||IC.tap)+'</span><span class="tx">'+esc(waiting?st.waitTx:st.tx)+(st.sub&&!waiting?'<small>'+esc(st.sub)+'</small>':'')+'</span></div>'
    +'<div class="r2"><span class="dots">'+TR.S.steps.map((x,j)=>'<i class="'+(j===TR.i?'on':'')+'"></i>').join('')+'</span><span class="cnt">'+(TR.i+1)+' / '+n+'</span><span class="sp"></span>'
    +(st.on==='next'&&!waiting?'<button type="button" class="nx" data-v16t="next">下一步</button>':'')+'<button type="button" class="sk" data-v16t="skip">略過</button></div>';
  if(waiting){tip.style.left=(innerWidth/2-155)+'px';tip.style.top='90px';}
  if(el)place(el);
}
function showLost(st){
  const tip=tEl('v16Tip'); hideHole();
  tip.className='';
  tip.innerHTML='<div class="r1"><span class="ic">'+IC.eye+'</span><span class="tx">找不到這一步要點的地方<small>畫面可能換了，或這份資料剛好沒有這個項目</small></span></div>'
    +'<div class="r2"><span class="sp"></span><button type="button" class="nx" data-v16t="next">跳過這一步</button><button type="button" class="sk" data-v16t="skip">結束教學</button></div>';
  tip.style.left=(innerWidth/2-155)+'px';tip.style.top='90px';
}
function doneTour(){
  const S=TR.S; clearInterval(TR.poll); cancelAnimationFrame(TR.raf); hideHole();
  const tip=tEl('v16Tip'); tip.className='done';
  tip.innerHTML='<div class="big">✓ 完成</div>'+(S.changes?'<div class="nt">剛剛有新增或改到資料的話，要按甘特圖最下面的「儲存到試算表」才會寫回檔案。</div>':'');
  tip.style.left=(innerWidth/2-155)+'px';tip.style.top='90px';
  const q=TR.q; setTimeout(()=>{if(TR&&TR.q===q)endTour();},S.changes?3200:1300);
}
function advance(delay){ if(!TR||!TR.armed)return; TR.armed=false; clearTimeout(TR.adv); TR.adv=setTimeout(nextStep,delay==null?280:delay); }
function inStep(e){
  if(!TR||!TR.el)return false; const st=TR.S.steps[TR.i];
  const t=e.target; if(!(t instanceof Element))return false;
  if(st.within){const m=t.closest(st.within);return !!m&&(TR.el.contains(m)||m===TR.el);}
  return TR.el===t||TR.el.contains(t);
}
document.addEventListener('click',e=>{
  const b=e.target.closest&&e.target.closest('[data-v16t]');
  if(b){e.preventDefault();e.stopPropagation(); if(b.dataset.v16t==='skip'){endTour();return;} if(TR){TR.armed=true;advance(0);} return;}
  const t=e.target.closest&&e.target.closest('[data-v16teach]');
  if(t){e.preventDefault();e.stopPropagation();window.V16TOUR(+t.dataset.v16teach);return;}
  if(TR&&TR.armed&&TR.S.steps[TR.i].on==='click'&&inStep(e))advance();
},true);
document.addEventListener('dblclick',e=>{if(TR&&TR.armed&&TR.S.steps[TR.i].on==='dblclick'&&inStep(e))advance(350);},true);
document.addEventListener('mouseover',e=>{if(TR&&TR.armed&&TR.S.steps[TR.i].on==='hover'&&inStep(e))advance(1100);},true);
document.addEventListener('pointerdown',e=>{if(TR&&TR.armed&&TR.S.steps[TR.i].on==='drag'&&inStep(e))TR.down=true;},true);
document.addEventListener('pointerup',()=>{if(TR&&TR.armed&&TR.down&&TR.S.steps[TR.i].on==='drag'){TR.down=false;advance(500);}},true);
document.addEventListener('keydown',e=>{if(TR&&e.key==='Escape'){endTour();}},true);
addEventListener('resize',()=>{if(TR&&TR.el)place(TR.el);});

/* ---------- 啟動 ---------- */
function init(){
  if(!document.body.getAttribute('data-view'))document.body.setAttribute('data-view','dash');
  dressTabs(); buildGantt(); renderQG(); ownLbl();
  document.addEventListener('click',e=>{
    if(e.target.closest('#v16OnlyOver')){toggleOnlyOver();return;}
    if(e.target.closest('#v16OpenAI')){const a=$('#v9AiBtn');if(a&&!a.disabled)a.click();return;}
  });
  const ow=$('#ocWrap'); if(ow&&window.MutationObserver)new MutationObserver(ownLbl).observe(ow,{subtree:true,attributes:true,attributeFilter:['class'],childList:true});
  const st=$('#expSt'); if(st&&window.MutationObserver){let tm=null;new MutationObserver(()=>{clearTimeout(tm);tm=setTimeout(()=>{if(curView()==='gantt')renderQG();},60);}).observe(st,{childList:true,characterData:true,subtree:true});}
  const sc=$('#statusChips'); if(sc&&window.MutationObserver)new MutationObserver(()=>{const b=$('#v16OnlyOver');if(b&&b.classList.contains('on')!==onlyOver())renderQG();}).observe(sc,{childList:true,subtree:true,attributes:true});
  const _sd=window.setData;
  if(typeof _sd==='function'){window.setData=function(){const r=_sd.apply(this,arguments);try{PREVST=null;renderQG();ownLbl();}catch(e){}return r;};try{setData=window.setData;}catch(e){}}
}
init();
let n=0; const tm=setInterval(()=>{dressTabs();if(++n>24)clearInterval(tm);},250);
})();

(()=>{
'use strict';
/* ================================================================
   v17（2026-12-07 grill 共識）專案總覽：
   步驟頁籤＋【工作回報】、滑過箭頭小卡（今日暫緩／本案暫停／提前結案／恢復本案）
   ================================================================ */
const $=s=>document.querySelector(s), $$=(s,r)=>Array.prototype.slice.call((r||document).querySelectorAll(s));
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const F=()=>window.V17F, CA=()=>window.CAL;
const TDY=()=>CA().today();
const p2=n=>(n<10?'0':'')+n;
const mmdd=s=>s.slice(5,7)+s.slice(8,10);
const mdSl=s=>s.slice(5,7)+'/'+s.slice(8,10);
const mdS=s=>(+s.slice(5,7))+'/'+(+s.slice(8,10));
const RM=()=>{try{return matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){return false;}};
const CLOSE=()=>CA().CLOSE_STEP;
const isSkip=t=>!!(window.isSkipRow&&window.isSkipRow(t));
const idxOf=t=>(FULL.t||[]).indexOf(t);

/* ---------- 工作回報解析（開頭日期 1123／11/23；續行併入上一則；沒日期先用預計完成日） ---------- */
const RX1=/^[\(\[【（]?\s*(\d{1,2})[\/／](\d{1,2})\s*/, RX2=/^[\(\[【（]?\s*(\d{2})(\d{2})(?![\d萬元人筆年%])\s*/;
function pdate(s){const m=RX1.exec(s)||RX2.exec(s); if(m){const a=+m[1],b=+m[2]; if(a>=1&&a<=12&&b>=1&&b<=31)return {md:[a,b],rest:s.slice(m[0].length)};} return null;}
function yearFor(md,base){
  const by=+String(base).slice(0,4); let best=null,bd=Infinity;
  [by-1,by,by+1].forEach(y=>{const d=new Date(y,md[0]-1,md[1]); if(d.getMonth()!==md[0]-1)return;
    const s=y+'-'+p2(md[0])+'-'+p2(md[1]), df=Math.abs(CA().dnum(s)-CA().dnum(base)); if(df<bd){bd=df;best=s;}});
  return best;
}
function parseWR(t){
  const text=String(t&&t.wr||''); if(!text.trim())return [];
  const base=t.s||t.e||TDY(), out=[]; let cur=null, lead=null;
  text.replace(/\r/g,'').split('\n').forEach((l,i)=>{
    const s=l.trim(); if(!s)return; const p=pdate(s);
    if(p){cur={date:yearFor(p.md,base),est:false,text:p.rest,more:[],line:i,task:t};out.push(cur);}
    else if(cur)cur.more.push(s);
    else if(lead)lead.more.push(s);
    else{const d=t.e||t.s||null; lead={date:d,est:true,undated:!d,text:s,more:[],line:i,task:t};out.push(lead);}
  });
  return out;
}
/* 一步的所有子任務合在一起，依日期排（同一句寫在兩筆只列一次） */
function stepEntries(tasks){
  const seen=new Map(), out=[];
  (tasks||[]).forEach(t=>{ if(isSkip(t))return;
    parseWR(t).forEach(e=>{const k=(e.date||'')+'\u0001'+e.text+'\u0001'+e.more.join('\n');
      if(seen.has(k)){seen.get(k).tasks.push(t);return;} e.tasks=[t]; seen.set(k,e); out.push(e);}); });
  out.sort((a,b)=>{const A=a.date||'0000',B=b.date||'0000'; return A<B?-1:(A>B?1:0);});
  return out;
}
const isOv=e=>e.tasks.some(t=>t.st==='逾期');
function dateLbl(e){return e.undated?'未標日期':((e.est?'≈':'')+mdSl(e.date));}
function entryText(e){return e.text+(e.more.length?'\n'+e.more.join('\n'):'');}
window.V17WR={parseWR:parseWR, stepEntries:stepEntries};

/* ---------- 回報寫入 ---------- */
function addLine(t,txt,day){
  const d=mmdd(day||TDY()), cur=String(t.wr||'').replace(/\s+$/,'');
  t.wr=(cur?cur+'\n':'')+d+' '+String(txt).trim();
}
function lastMarker(t){
  const L=String(t.wr||'').split('\n');
  for(let i=L.length-1;i>=0;i--){const s=L[i].trim();
    if(/^\d{4}\s*本案暫停$/.test(s))return 'pause'; if(/^\d{4}\s*提前結案$/.test(s))return 'close'; if(/^\d{4}\s*恢復本案$/.test(s))return 'resume';}
  return null;
}
function markerDate(inst,word){
  let best=null;
  inst.tasks.forEach(t=>parseWR(t).forEach(e=>{if(!e.est&&e.text.trim()===word&&(!best||e.date>best))best=e.date;}));
  return best;
}
function closeRow(inst){return inst.tasks.filter(t=>t.stp===CLOSE())[0]||null;}
function pauseLabel(inst){const d=markerDate(inst,'本案暫停');return d?mmdd(d)+'暫停':'暫停';}
function closeLabel(inst){const r=closeRow(inst), d=r&&(r.fin||r.s||r.e);return d?mmdd(d)+'提前結案':'提前結案';}
window.V17SUB=(inst,n,k,cur)=>{
  const c=inst.ch;
  if(c.closed&&n.firm&&n.st==='暫停')return closeLabel(inst);
  if(c.pausedAll&&((n.firm&&n.st==='暫停')||n.hold))return pauseLabel(inst);
  return null;
};
window.V17CHIP=inst=>{
  const c=inst.ch;
  if(c.closed)return '　<span class="v17-chip cl">'+esc(closeLabel(inst))+'</span>';
  if(c.pausedAll)return '　<span class="v17-chip pz">'+esc(pauseLabel(inst))+'</span>';
  return '';
};

/* ---------- 狀態 ---------- */
const S={sel:{},drw:{},anim:null};
function visIdx(inst){const r=[];inst.ch.nodes.forEach((n,i)=>{if(n.skip!=='opt'&&n.skip!=='closed')r.push(i);});return r;}
function extrasOf(inst){return (inst.ch.extras||[]).filter(t=>t.stp!==CLOSE()&&!isSkip(t));}
function selOf(inst){
  const v=visIdx(inst), s=S.sel[inst.key];
  if(s===-1&&extrasOf(inst).length)return -1;
  if(s!=null&&v.indexOf(s)>=0)return s;
  const c=inst.ch; if(c.cur!=null&&v.indexOf(c.cur)>=0)return c.cur;
  for(let j=v.length-1;j>=0;j--){if(c.nodes[v[j]].firm)return v[j];}
  return v.length?v[0]:(extrasOf(inst).length?-1:null);
}
window.V17SEL=(key,i)=>{S.sel[key]=i;S.anim=key;};

/* ---------- 第二層：步驟頁籤＋內容 ---------- */
function headHTML(inst,I,sel){
  let h=F().dashRowHTML(inst,I);
  h=h.replace('class="pjrow v16-row','class="pjrow v16-row v17-head').replace('aria-expanded="false"','aria-expanded="true"')
     .replace(' title="點專案名稱或雙擊這一列，攤開細項"',' title="雙擊箭頭或這一列可以收起"')
     .replace('aria-label="攤開「','aria-label="收起「');
  if(sel!=null&&sel>=0)h=h.replace('data-v16i="'+sel+'"','data-v16i="'+sel+'" data-v17on="1" aria-pressed="true"');
  const xs=extrasOf(inst);
  const tail=(xs.length?'<button type="button" class="v17-xtab'+(sel===-1?' on':'')+'" data-v17xt="1" aria-pressed="'+(sel===-1)+'">其他 '+xs.length+'</button>':'')
    +'<button type="button" class="v17-col" data-dcol="1" title="收起（也可以雙擊箭頭）">收起 ▴</button>';
  return h.slice(0,h.lastIndexOf('</div>'))+tail+'</div>';
}
function tagHTML(st){return '<span class="tag s-'+esc(st)+'">'+esc(st)+'</span>';}
function taskRow(t){
  const H=(t.s&&t.e)?(mdS(t.s)+'→'+mdS(t.e)):'未排程', g=Math.round(+t.g||0), ti=idxOf(t);
  return '<li data-v19ti="'+ti+'">'+tagHTML(t.st)+'<span class="nm" title="'+esc(t.nf||t.n)+'">'+esc(t.n)+(t.blk?'<span class="mu">（等 '+esc(t.blk)+'）</span>':'')+(!t._row?' <span class="badge nx">未儲存</span>':'')+'</span>'
    +'<span class="dt">'+H+'｜'+g+'%</span>'+((t._flow&&!t._row)?'<button type="button" data-uq="'+ti+'">取消排入</button>':'')+'</li>';
}
function ctaHTML(n,dis,open){
  if(dis)return '<button type="button" class="v17-cta off" disabled title="排入後就能寫回報"><span class="ic" aria-hidden="true"></span><b>工作回報</b><small>0 則</small></button>';
  return '<button type="button" class="v17-cta'+(n?'':' zero')+(open?' open':'')+'" data-v17wr="1" aria-expanded="'+(!!open)+'" title="看這一步的工作回報、補一則"><span class="ic" aria-hidden="true"></span><b>工作回報</b><small>'+n+' 則</small></button>';
}
function drawerHTML(inst,tasks,ents){
  const multi=tasks.length>1, today=TDY();
  const def=tasks.filter(t=>t.st==='逾期')[0]||tasks.filter(t=>t.st!=='已完成')[0]||tasks[tasks.length-1];
  let h='<div class="v17-drw" role="region" aria-label="工作回報"><div class="v17-el">';
  if(!ents.length)h+='<div class="v17-e none">這一步還沒有回報，可以在下面寫第一則。</div>';
  ents.forEach(e=>{
    const ov=isOv(e), tag=multi?e.tasks.map(t=>t.n).filter((x,i,a)=>a.indexOf(x)===i).join('、'):'';
    const tg=(ov||tag)?'<span class="tg">'+(ov?(tag?'逾期・'+esc(tag):'逾期'):esc(tag))+'</span>':'';
    const fix=e.est?'<button type="button" class="fx" data-v17fix="'+idxOf(e.tasks[0])+'|'+e.line+'" data-v17fd="'+esc(e.date||'')+'">補日期</button>':'';
    h+='<div class="v17-e'+(ov?' ov':'')+(e.est?' est':'')+'"><span class="d"'+(e.est?' title="Excel 裡沒寫日期，先用預計完成日'+(e.date?mdS(e.date):'')+'"':'')+'>'+esc(dateLbl(e))+'</span>'
      +'<span class="tx">'+esc(entryText(e))+'</span>'+tg+fix+'</div>';
  });
  h+='</div><div class="v17-in"><span class="dd">'+mdSl(today)+'</span>';
  if(multi){h+='<select class="v17-to" aria-label="寫進哪一筆子任務">'+[def].concat(tasks.filter(t=>t!==def)).map(t=>'<option value="'+idxOf(t)+'">寫進：'+esc(t.n.slice(0,16))+'（'+esc(t.st)+'）</option>').join('')+'</select>';}
  else h+='<input type="hidden" class="v17-to" value="'+idxOf(def)+'">';
  h+='<input type="text" class="v17-tx" placeholder="新增一則回報（存進 Excel 會寫成「'+mmdd(today)+' …」）" aria-label="新增一則回報">'
    +'<button type="button" class="v17-add" data-v17add="1">新增</button><button type="button" class="v17-full" data-v17full="1">編輯全文</button></div></div>';
  return h;
}
function panelHTML(inst,sel){
  const c=inst.ch, key=inst.key; let n=null, tasks=[], title='', chip='', body='', acts='', dis=false;
  if(sel===-1){tasks=extrasOf(inst);title='其他任務';chip='<span class="mu">沒有對到流程步驟的子任務</span>';}
  else if(sel==null){tasks=inst.tasks.filter(t=>t.stp!==CLOSE()&&!isSkip(t));title='全部子任務';chip='<span class="mu">這個類別在〈循環步驟表〉沒有步驟</span>';}
  else{
    n=c.nodes[sel]; title=n.tp.no+'. '+n.tp.name;
    if(n.skip==='user'){const sk=n.tasks[0];chip='<span class="badge">已略過</span>';dis=true;
      body='<p class="v17-nt">'+(sk&&sk.fin?mdS(sk.fin)+' 標略過':'標略過')+(sk&&sk._row?'（已記在 Excel 第 '+sk._row+' 列）':'　<span class="badge nx">未儲存</span>')+'</p>';
      acts='<button type="button" data-gu="'+idxOf(sk)+'">取消略過</button>';}
    else if(n.skip){chip='<span class="badge">'+(n.skip==='closed'?'已提前結案':'選配')+'</span>';dis=true;
      body='<p class="v17-nt">'+(n.skip==='closed'?'已提前結案，這一步略過。':'選配步驟，預設跳過。')+'</p>';
      if(n.skip==='opt')acts='<button type="button" data-opt="'+esc(n.key)+'">納入</button>';}
    else if(n.gap){chip='<span class="badge gap">待補排</span>';dis=true;
      body='<p class="v17-nt">後面的步驟已經排了，這一步還沒排。可以排入，或標略過。</p>';
      acts='<button type="button" class="jmp" data-jg="'+esc(n.key)+'">到日曆排入 ↗</button><button type="button" data-gs="'+esc(n.key)+'">略過這一步</button>';}
    else if(n.hold){chip='<span class="badge">暫停中</span>';dis=true;body='<p class="v17-nt">專案暫停中，恢復後才推測這一步。</p>';}
    else if(n.plan){chip='<span class="badge v17-pr">這個月還沒排</span>';dis=true;body='<p class="v17-nt">這一步由週期任務排入：到期時在日曆的「週期預排」按排入，就會掛進這個月的專案。</p>';}
    else if(n.pred){dis=true;
      const hh=F().tplHrs(n.tp.cat,n.tp.no);
      chip='<span class="badge v17-pr">還沒排入</span><span class="mu">推測 '+mdS(n.s)+'→'+mdS(n.e)+(hh!=null?'｜約 '+hh+' 小時':'')+'</span>';
      body='<p class="v17-nt">這一步還沒有子任務。排入後會出現在日曆，也才能寫工作回報。</p>';
      acts='<button type="button" class="jmp" data-jq="'+esc(n.key)+'">到日曆排入 ↗</button><button type="button" data-v17skip="'+esc(n.key)+'">略過這一步</button>';}
    else{tasks=n.tasks.filter(t=>!isSkip(t));
      chip=tagHTML(n.st)+(n.e?'<span class="mu">'+(n.st==='逾期'?'到期 ':'預計 ')+mdS(n.e)+'</span>':'')+(tasks.length>1?'<span class="mu">'+tasks.length+' 筆子任務，全部完成才算完成</span>':'');}
  }
  const ents=stepEntries(tasks), last=ents.length?ents[ents.length-1]:null;
  if(tasks.length){
    body+='<ul class="v17-tl">'+tasks.map(taskRow).join('')+'</ul>'
      +'<div class="v17-last'+(last&&isOv(last)?' ov':'')+'"><b>最新回報</b><span>'+(last?esc(dateLbl(last)+'　'+last.text)+(last.more.length?'…':''):'這一步還沒有回報')+'</span></div>';
  }
  const open=!!S.drw[key]&&!dis&&tasks.length>0;
  let h='<div class="v17-pn'+(S.anim===key?' v17-anim':'')+'"><div class="v17-main"><div class="v17-tt"><b>'+esc(title)+'</b>'+chip+'</div>'+body
    +(acts?'<div class="v17-acts">'+acts+'</div>':'')+'</div>'
    +'<div class="v17-side">'+ctaHTML(ents.length,dis||!tasks.length,open)+'</div></div>';
  if(open)h+=drawerHTML(inst,tasks,ents);
  /* 卡片層級：照舊保留排入相關 */
  const predN=c.nodes.filter(x=>x.pred).length, ft=[];
  if(c.pausedAll&&!c.closed)ft.push('<span class="mu">未完成的任務都暫停中，恢復後才推測後面的步驟。</span>');
  if(predN)ft.push('<button type="button" class="jmp" data-jall="'+esc(key)+'">到日曆全部排入（'+predN+' 步）↗</button>');
  if(F().canNewRound(inst)){const tp=F().stepsForInst(inst)[0]; ft.push('<span class="mu">這一輪已完成，可以開新一輪（第一步「'+esc(tp.no+'. '+tp.name)+'」）</span><button type="button" class="jmp" data-jnr="'+esc(key)+'">到日曆開新一輪 ↗</button>');}
  if(ft.length)h+='<div class="v17-ft">'+ft.join('')+'</div>';
  return h;
}
window.V17CARD=(inst,I)=>{
  const sel=selOf(inst);
  const h='<div class="v17-card'+(I.rk&&I.rk.tier===0?' v16-ovc':'')+'">'+headHTML(inst,I,sel)+'<div class="v17-panel" data-v17p="1">'+panelHTML(inst,sel)+'</div></div>';
  if(S.anim===inst.key)S.anim=null;
  return h;
};
function instOf(el){const it=el.closest('.pjitem');return it?F().instByKey(it.dataset.pk):null;}
function repaint(item,anim){
  const inst=F().instByKey(item.dataset.pk); if(!inst)return;
  const sel=selOf(inst), p=item.querySelector('[data-v17p]'); if(!p)return;
  $$('.v17-head .v16-a',item).forEach(b=>{const on=+b.dataset.v16i===sel; if(on){b.setAttribute('data-v17on','1');b.setAttribute('aria-pressed','true');}else{b.removeAttribute('data-v17on');b.removeAttribute('aria-pressed');}});
  const xt=item.querySelector('.v17-xtab'); if(xt){xt.classList.toggle('on',sel===-1);xt.setAttribute('aria-pressed',String(sel===-1));}
  p.innerHTML=panelHTML(inst,sel);
  if(anim&&!RM()){const pn=p.querySelector('.v17-pn');if(pn){pn.classList.add('v17-sw');}}
  try{F().dashWire(p);}catch(e){console.error(e);}
}
function refresh(){F().refresh();}
function focusAdd(key){setTimeout(()=>{const it=document.querySelector('.pjitem[data-pk="'+(window.CSS&&CSS.escape?CSS.escape(key):key)+'"]');const i=it&&it.querySelector('.v17-tx');if(i)try{i.focus();}catch(e){}},30);}

/* 專案總覽的點擊 */
document.addEventListener('click',e=>{
  const dp=$('#dashPanel'); if(!dp||!dp.contains(e.target))return;
  const a=e.target.closest('.v17-head .v16-arw .v16-a');
  if(a){e.preventDefault();const item=a.closest('.pjitem');S.sel[item.dataset.pk]=+a.dataset.v16i;repaint(item,true);return;}
  const xt=e.target.closest('[data-v17xt]');
  if(xt){const item=xt.closest('.pjitem');S.sel[item.dataset.pk]=-1;repaint(item,true);return;}
  const w=e.target.closest('[data-v17wr]');
  if(w){const item=w.closest('.pjitem'), k=item.dataset.pk; S.drw[k]=!S.drw[k]; repaint(item,false); if(S.drw[k])focusAdd(k); return;}
  const ad=e.target.closest('[data-v17add]');
  if(ad){addFromRow(ad.closest('.v17-in'));return;}
  const fu=e.target.closest('[data-v17full]');
  if(fu){const inst=instOf(fu); if(inst)openFull(inst,fu.closest('.pjitem'));return;}
  const fx=e.target.closest('[data-v17fix]');
  if(fx){fixDate(fx);return;}
  const sk=e.target.closest('[data-v17skip]');
  if(sk){const x=F().nodeByKeyG(sk.dataset.v17skip); if(x&&x.node.pred&&F().skipStep(x.inst,x.node.tp))refresh();return;}
  /* 收合列點專案名稱、雙擊：攤開時的動畫 */
  const px=e.target.closest('.pjrow:not(.v17-head) [data-pexp]'); if(px){const it=px.closest('.pjitem');if(it)S.anim=it.dataset.pk;}
},true);
document.addEventListener('dblclick',e=>{const r=e.target.closest&&e.target.closest('#dashPanel .pjrow:not(.v17-head)');if(r){const it=r.closest('.pjitem');if(it)S.anim=it.dataset.pk;}},true);
document.addEventListener('keydown',e=>{
  const i=e.target.closest&&e.target.closest('#dashPanel .v17-tx'); if(i&&e.key==='Enter'&&!e.isComposing){e.preventDefault();addFromRow(i.closest('.v17-in'));}
},true);
function addFromRow(row){
  if(!row)return; const inp=row.querySelector('.v17-tx'), to=row.querySelector('.v17-to'), txt=(inp.value||'').trim();
  if(!txt){inp.focus();return;}
  const t=(FULL.t||[])[+to.value]; if(!t)return;
  addLine(t,txt); const item=row.closest('.pjitem'); if(item)S.drw[item.dataset.pk]=true; refresh(); if(item)focusAdd(item.dataset.pk);
}
function fixDate(btn){
  const [ti,line]=btn.dataset.v17fix.split('|').map(Number), t=(FULL.t||[])[ti]; if(!t)return;
  const wrap=document.createElement('span'); wrap.className='fxbox';
  wrap.innerHTML='<input type="date" value="'+esc(btn.dataset.v17fd||t.e||TDY())+'" aria-label="這則回報的日期"><button type="button" class="ok">確定</button><button type="button" class="no">取消</button>';
  btn.replaceWith(wrap); const inp=wrap.querySelector('input'); try{inp.focus();}catch(e){}
  wrap.querySelector('.no').onclick=ev=>{ev.stopPropagation();refresh();};
  wrap.querySelector('.ok').onclick=ev=>{ev.stopPropagation(); const v=inp.value; if(!/^\d{4}-\d{2}-\d{2}$/.test(v))return;
    const L=String(t.wr||'').replace(/\r/g,'').split('\n'); if(L[line]==null)return;
    L[line]=mmdd(v)+' '+L[line].replace(/^\s+/,''); t.wr=L.join('\n'); refresh();};
}
/* 編輯全文 */
function openFull(inst,item){
  const sel=selOf(inst), c=inst.ch;
  const tasks=sel===-1?extrasOf(inst):(sel==null?inst.tasks.filter(t=>t.stp!==CLOSE()&&!isSkip(t)):(c.nodes[sel].tasks||[]).filter(t=>!isSkip(t)));
  if(!tasks.length)return;
  const back=document.createElement('div'); back.className='v17-mb';
  back.innerHTML='<div class="v17-md" role="dialog" aria-modal="true" aria-label="編輯工作回報全文"><div class="hd"><b>編輯工作回報全文</b><span class="mu">'+esc(inst.name)+'</span></div>'
    +tasks.map(t=>'<label class="fl"><span>'+tagHTML(t.st)+' '+esc(t.n)+'</span><textarea data-ti="'+idxOf(t)+'" rows="6">'+esc(t.wr||'')+'</textarea></label>').join('')
    +'<p class="mu">一行一則，開頭寫日期（例如「'+mmdd(TDY())+' 已寄信」）；接在下面沒寫日期的行，會當成上一則的第二行。</p>'
    +'<div class="ft"><button type="button" data-x="1">取消</button><button type="button" class="pri" data-ok="1">儲存</button></div></div>';
  document.body.appendChild(back);
  const close=()=>{back.remove();document.removeEventListener('keydown',kd,true);};
  const kd=e=>{if(e.key==='Escape'){e.preventDefault();close();}};
  document.addEventListener('keydown',kd,true);
  back.addEventListener('click',e=>{
    if(e.target===back||e.target.closest('[data-x]')){close();return;}
    if(e.target.closest('[data-ok]')){
      $$('textarea[data-ti]',back).forEach(ta=>{const t=(FULL.t||[])[+ta.dataset.ti]; if(t&&String(t.wr||'')!==ta.value)t.wr=ta.value;});
      close(); if(item)S.drw[item.dataset.pk]=true; refresh();}
  });
  const f=back.querySelector('textarea'); if(f)try{f.focus();}catch(e){}
}

/* ---------- 第一層：滑過箭頭小卡 ---------- */
const HC={el:null,tShow:null,tHide:null,a:null};
const ICP='<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><rect x="3.5" y="3" width="3" height="10" rx="1" fill="currentColor"/><rect x="9.5" y="3" width="3" height="10" rx="1" fill="currentColor"/></svg>';
const ICS='<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M3 8.5l3 3 7-7" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const ICM='<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M10.5 2.2A6 6 0 1 0 13.8 9.6 4.6 4.6 0 0 1 10.5 2.2z" fill="currentColor"/></svg>';
const ICR='<svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M3 8a5 5 0 1 0 1.6-3.7M3 2.5v3h3" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>';
function hcKind(inst,n,i){
  const c=inst.ch;
  if(c.closed)return (n.firm&&n.st==='暫停')||i===c.cur?'closed':null;
  if(n.firm&&n.st==='逾期')return 'over';
  if((n.firm&&n.st==='暫停')||n.hold)return c.pausedAll?'paused':null;
  if(i===c.cur)return 'cur';
  return null;
}
function openTasks(inst){return inst.tasks.filter(t=>t.stp!==CLOSE()&&!isSkip(t)&&t.st!=='已完成'&&t.st!=='暫停');}
function hcHTML(inst,n,i,kind){
  const ts=(n.tasks||[]).filter(t=>!isSkip(t)), ents=stepEntries(ts).slice().reverse(), top=ents.slice(0,3);
  let chip='';
  if(kind==='over'){const d=Math.round((CA().dnum(TDY())-CA().dnum(n.e))/86400000);chip='<span class="st ov">逾期 '+d+' 天</span>';}
  else if(kind==='cur')chip='<span class="st cu">'+(n.pred?'還沒排入':esc(n.st||'進行中'))+(n.e?'・到期 '+mdS(n.e):'')+'</span>';
  else if(kind==='paused')chip='<span class="st pz">'+esc(pauseLabel(inst))+'</span>';
  else chip='<span class="st cl">'+esc(closeLabel(inst))+'</span>';
  const meta=ts.length?ts.map(t=>esc(t.n.slice(0,14))+'｜'+Math.round(+t.g||0)+'%').slice(0,2).join('、')+(ts.length>2?'…':''):'';
  let h='<div class="hd"><b>'+esc(n.tp.no+'. '+n.tp.name)+'</b>'+chip+'</div>'+(meta?'<div class="mt">'+meta+'</div>':'')
    +'<div class="cap">'+(ents.length?'最近 '+top.length+' 則回報（新的在上，共 '+ents.length+' 則）':'這一步還沒有回報')+'</div>';
  top.forEach(e=>{h+='<div class="v17-e'+(isOv(e)?' ov':'')+(e.est?' est':'')+'"><span class="d">'+esc(dateLbl(e))+'</span><span class="tx">'+esc(e.text)+(e.more.length?'…':'')+'</span></div>';});
  const op=openTasks(inst).length;
  h+='<div class="ac">';
  if(kind==='over'||kind==='cur'){
    h+='<button type="button" data-hc="pause"'+(op?'':' disabled')+' title="這個專案沒做完的子任務全部標暫停">'+ICP+'本案暫停</button>'
      +'<button type="button" data-hc="close" title="寫一列【提前結案】，沒做完的改暫停、沒排入的略過">'+ICS+'提前結案</button>';
    if(kind==='over')h+='<button type="button" class="pri" data-hc="snooze" title="回報加「'+mmdd(TDY())+' 已閱隔日處理」，預計完成日改成今天">'+ICM+'今日暫緩</button>';
  }else h+='<button type="button" class="pri" data-hc="resume" title="照原樣退回">'+ICR+'恢復本案</button>';
  return h+'</div>';
}
function hideHC(){clearTimeout(HC.tShow);clearTimeout(HC.tHide);if(HC.el){HC.el.remove();HC.el=null;}HC.a=null;}
function showHC(a){
  const item=a.closest('.pjitem'); if(!item)return; const inst=F().instByKey(item.dataset.pk); if(!inst)return;
  const i=+a.dataset.v16i, n=inst.ch.nodes[i]; if(!n)return; const kind=hcKind(inst,n,i); if(!kind){hideHC();return;}
  if(HC.el)HC.el.remove();
  const el=document.createElement('div'); el.className='v17-hc'; el.setAttribute('role','dialog'); el.setAttribute('aria-label',n.tp.no+'. '+n.tp.name);
  el.innerHTML='<span class="ar" aria-hidden="true"></span>'+hcHTML(inst,n,i,kind); el.dataset.pk=inst.key; el.dataset.i=i;
  document.body.appendChild(el); HC.el=el; HC.a=a;
  const r=a.getBoundingClientRect(), w=el.offsetWidth, hh=el.offsetHeight;
  let x=r.left+Math.min(40,r.width/2)-30, y=r.bottom+10, up=false;
  if(y+hh>innerHeight-8&&r.top-hh-10>8){y=r.top-hh-10;up=true;}
  x=Math.max(10,Math.min(x,innerWidth-w-10));
  el.style.left=(x+scrollX)+'px'; el.style.top=(y+scrollY)+'px'; el.classList.toggle('up',up);
  el.querySelector('.ar').style.left=Math.max(14,Math.min(w-26,r.left+Math.min(40,r.width/2)-x-6))+'px';
  el.addEventListener('mouseenter',()=>clearTimeout(HC.tHide));
  el.addEventListener('mouseleave',()=>{HC.tHide=setTimeout(hideHC,220);});
  el.addEventListener('click',onHC);
}
function eligible(a){
  if(!a||!a.closest('#dashPanel .pjrow:not(.v17-head) .v16-arw'))return false;
  return a.classList.contains('k-over')||a.classList.contains('cur')||a.classList.contains('k-pz');
}
document.addEventListener('mouseover',e=>{
  const a=e.target.closest&&e.target.closest('.v16-a');
  if(a&&eligible(a)){ if(HC.a===a){clearTimeout(HC.tHide);return;} clearTimeout(HC.tShow); HC.tShow=setTimeout(()=>showHC(a),300); return; }
  if(HC.el&&!HC.el.contains(e.target)){clearTimeout(HC.tShow);clearTimeout(HC.tHide);HC.tHide=setTimeout(hideHC,220);}
  else if(!HC.el)clearTimeout(HC.tShow);
});
document.addEventListener('focusin',e=>{const a=e.target.closest&&e.target.closest('.v16-a'); if(a&&eligible(a)){clearTimeout(HC.tShow);HC.tShow=setTimeout(()=>showHC(a),300);}});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&HC.el)hideHC();});
document.addEventListener('click',e=>{if(HC.el&&!HC.el.contains(e.target))hideHC();},true);
addEventListener('scroll',()=>{if(HC.el)hideHC();},{passive:true});
function onHC(e){
  const b=e.target.closest('[data-hc]'); if(!b||b.disabled)return;
  const inst=F().instByKey(HC.el.dataset.pk), n=inst&&inst.ch.nodes[+HC.el.dataset.i]; if(!inst)return;
  const act=b.dataset.hc; hideHC();
  if(act==='snooze')snooze(inst,n); else if(act==='pause')pauseProj(inst); else if(act==='close')closeProj(inst); else if(act==='resume')resumeProj(inst);
}
function snap(ts){return ts.map(t=>[t,{e:t.e,s:t.s,eFill:t.eFill,sFill:t.sFill,eBad:t.eBad,nd:t.nd,wr:t.wr,pa:t.pa}]);}
function undoSnap(bak){bak.forEach(x=>Object.assign(x[0],x[1]));}
function snooze(inst,n){
  const ts=(n&&n.tasks||[]).filter(t=>t.st==='逾期'); if(!ts.length)return;
  const bak=snap(ts), done=[];
  ts.forEach(t=>{if(F().setEnd(t,TDY())){addLine(t,'已閱隔日處理');done.push(t);}});
  if(!done.length){undoSnap(bak);alert('這一步的預計完成日沒辦法改（可能沒有開始日或預計完成日）。');return;}
  refresh(); toast('已暫緩「'+n.tp.no+'. '+n.tp.name+'」：預計完成改成今天',()=>{undoSnap(bak);refresh();});
}
function pauseProj(inst){
  const ts=openTasks(inst); if(!ts.length)return;
  const bak=snap(ts);
  ts.forEach(t=>{t.pa='是';addLine(t,'本案暫停');});
  refresh(); toast('「'+inst.name+'」已暫停（'+ts.length+' 筆子任務）',()=>{undoSnap(bak);refresh();});
}
function closeProj(inst){
  if(inst.ch.closed)return;
  const ts=openTasks(inst);
  if(!confirm('把「'+inst.name+'」提前結案在今天（'+TDY()+'）？\n\n・寫一列【提前結案】\n・沒排入的步驟改成略過\n・沒做完的 '+ts.length+' 筆子任務改成暫停，回報各記一行「'+mmdd(TDY())+' 提前結案」\n\n之後可以在小卡按【恢復本案】照原樣退回。'))return;
  if(!F().closeInst(inst,TDY())){alert('沒辦法結案這個案子。');return;}
  {const ct=(FULL.t||[]).slice().reverse().find(t=>t._flow&&!t._row&&t.stp===99&&t.p===inst.name);if(ct&&ct.rm)ct.rm=ct.rm.replace('由日曆排程結案於','由專案總覽提前結案於');}
  ts.forEach(t=>{t.pa='是';addLine(t,'提前結案');});
  refresh(); toast('「'+inst.name+'」已提前結案',null);
}
function resumeProj(inst){
  const cr=closeRow(inst);
  if(cr&&cr._row&&!confirm('恢復本案：儲存時會清空試算表第 '+cr._row+' 列（'+cr.n+'）。確定嗎？'))return;
  if(cr){const i=(FULL.t||[]).indexOf(cr); if(i>=0)FULL.t.splice(i,1); if(cr._row)(APP.deleted=APP.deleted||[]).push(cr);}
  let ts=inst.tasks.filter(t=>t.stp!==CLOSE()&&!isSkip(t)&&t.pa==='是'&&(lastMarker(t)==='pause'||lastMarker(t)==='close'));
  if(!ts.length)ts=inst.tasks.filter(t=>t.stp!==CLOSE()&&!isSkip(t)&&t.pa==='是');
  ts.forEach(t=>{t.pa='';addLine(t,'恢復本案');});
  refresh(); toast('「'+inst.name+'」已恢復（'+ts.length+' 筆子任務）',null);
}
/* 小提示（可復原） */
let TT=null;
function toast(msg,undo){
  const old=$('#v17Toast'); if(old)old.remove(); clearTimeout(TT);
  const el=document.createElement('div'); el.id='v17Toast'; el.setAttribute('role','status');
  el.innerHTML='<span>'+esc(msg)+'</span>'+(undo?'<button type="button">復原</button>':'')+'<span class="mu">記得按右上角「儲存」</span>';
  document.body.appendChild(el);
  if(undo)el.querySelector('button').onclick=()=>{el.remove();undo();};
  TT=setTimeout(()=>{if(el.isConnected)el.remove();},9000);
}
window.V17DASH={S:S, hideHC:hideHC, snooze:snooze};
})();
