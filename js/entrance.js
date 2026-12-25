/* entrance.js——登入按鈕、過場、日曆跳到甘特圖 */
(function(){
'use strict';
/* ================================================================
   v19 第 4 批（2026-12-10 grill 共識）
   - 封面：電腦版填滿視窗、面板內容放不下時整塊等比縮小
   - V19L：燈籠過場（登入、儲存、重新讀取、AI 演算）
   ================================================================ */
var RM=function(){try{return matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){return false;}};

/* ---------- 封面：面板整塊放進一個畫面 ---------- */
function fitDesk(){
  var d=document.getElementById('desk'); if(!d)return;
  var w=d.querySelector(':scope>.v19-fit');
  if(!w){ w=document.createElement('div'); w.className='v19-fit'; while(d.firstChild)w.appendChild(d.firstChild); d.appendChild(w); }
  if(!document.body.classList.contains('v15-home')||window.innerWidth<=1000){w.style.transform='';return;}
  w.style.transform='';
  var cs=getComputedStyle(d), avail=d.clientHeight-parseFloat(cs.paddingTop)-parseFloat(cs.paddingBottom), h=w.scrollHeight;
  var availW=d.clientWidth-parseFloat(cs.paddingLeft)-parseFloat(cs.paddingRight);
  var s=Math.min(1,avail/h,availW/Math.max(1,w.scrollWidth));
  w.style.transform=s<0.999?'scale('+s.toFixed(3)+')':'';
}
var fitT=null;
function fitSoon(){clearTimeout(fitT);fitT=setTimeout(fitDesk,60);}
window.addEventListener('resize',fitSoon);
var fitTries=0, fitIv=setInterval(function(){ if(document.getElementById('desk')&&document.querySelector('.v19-split')){fitDesk();clearInterval(fitIv);} else if(++fitTries>60)clearInterval(fitIv); },150);
document.addEventListener('click',function(e){ if(e.target.closest&&e.target.closest('#desk'))fitSoon(); },true);

/* ---------- 封面插圖：使用者的三支動畫（狐／虎／兔），5:4，放在 iframe 裡（只有電腦版） ----------
   版面：面板固定在右邊（寬 max(34%,430px)），插圖高度＝視窗高，放在左邊；
   - 視窗比較寬：插圖放大一點（最多 1.12 倍，上下各裁不到 5%），不讓中間留太多空白
   - 視窗比較窄：先把插圖左邊裁掉最多 5%，還不夠就整張縮小、上下留米色並淡出
   插圖右側本來就是米色波浪邊，面板左側 7% 是透明漸層，所以接得起來 */
var ANIM={fox:{src:'anim/fox.html',crop:[11,4,1104,884],full:[1672,941]},
          tiger:{src:'anim/tiger.html',crop:[6,2,1115,892],full:[1672,941]},
          rabbit:{src:'anim/rabbit.html',crop:[7,1,1114,892],full:[1671,941]}};
var AR=1.25, PAINT=0.87, CUT=0.05, GROW=1.12;
function rectFor(W,H){
  var panel=Math.max(0.34*W,430), avail=W-panel*0.93, ih=H, iw=AR*ih, need=iw*PAINT;
  if(need<avail){ var f=Math.min(avail/need,GROW); ih=H*f; iw=AR*ih; need=iw*PAINT; }
  var x=0, y=(H-ih)/2;
  if(need>avail){ var sh=Math.min(need-avail,iw*CUT); x=-sh;
    if(need-sh>avail){ iw=avail/(PAINT-CUT); ih=iw/AR; x=-iw*CUT; y=(H-ih)/2; } }
  return {x:x,y:y,w:iw,h:ih,lb:ih<H-1};
}
var FR=null, FRK=null, FROK={};
function rmo(){try{return matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){return false;}}
function hallOn(){ return document.body.classList.contains('v15-home')&&window.innerWidth>1000; }
function layoutHall(){
  var hall=document.getElementById('hall'); if(!hall)return;
  var scns=hall.querySelectorAll('.scn');
  if(!hallOn()){ scns.forEach(function(s){s.style.backgroundSize='';s.style.backgroundPosition='';}); dropFrame(); hall.classList.remove('v19-lb'); return; }
  var W=hall.clientWidth, H=hall.clientHeight, r=rectFor(W,H);
  hall.classList.toggle('v19-lb',r.lb);
  scns.forEach(function(s){ var a=ANIM[s.dataset.k]; if(!a)return; var k=r.w/a.crop[2];
    s.style.backgroundSize=(a.full[0]*k).toFixed(1)+'px '+(a.full[1]*k).toFixed(1)+'px';
    s.style.backgroundPosition=(r.x-a.crop[0]*k).toFixed(1)+'px '+(r.y-a.crop[1]*k).toFixed(1)+'px'; });
  var k=document.documentElement.dataset.theme||'fox';
  if(rmo()||location.protocol==='file:'||!ANIM[k]){ dropFrame(); return; }
  if(!FR){ FR=document.createElement('iframe'); FR.className='v19-anim'; FR.title='封面插圖（點一下有互動）';
    FR.setAttribute('scrolling','no'); FR.addEventListener('load',function(){ var me=FR; setTimeout(function(){ if(me&&me.getAttribute('src'))me.classList.add('on'); },150); });
    hall.insertBefore(FR,document.getElementById('desk')); }
  FR.style.left=r.x.toFixed(1)+'px'; FR.style.top=r.y.toFixed(1)+'px'; FR.style.width=r.w.toFixed(1)+'px'; FR.style.height=r.h.toFixed(1)+'px';
  if(FRK!==k){ FRK=k; FR.classList.remove('on'); var src=ANIM[k].src, me=FR;
    var go=function(){ if(FR===me&&FRK===k)setTimeout(function(){ if(FR===me&&FRK===k)me.setAttribute('src',src); },FR.getAttribute('src')?300:0); };
    if(FROK[src])go(); else fetch(src,{method:'HEAD',cache:'no-store'}).then(function(x){ if(x.ok){FROK[src]=1;go();} }).catch(function(){}); }
}
function dropFrame(){ if(FR){FR.remove();FR=null;FRK=null;} }
var lhT=null; function layoutSoon(){clearTimeout(lhT);lhT=setTimeout(layoutHall,60);}
window.addEventListener('resize',layoutSoon);
new MutationObserver(layoutSoon).observe(document.documentElement,{attributes:true,attributeFilter:['data-theme']});
(function(){ var bo=function(){ new MutationObserver(layoutSoon).observe(document.body,{attributes:true,attributeFilter:['class']}); layoutSoon(); };
  if(document.body)bo(); else document.addEventListener('DOMContentLoaded',bo); })();
var lhTries=0, lhIv=setInterval(function(){ if(document.getElementById('hall')){layoutHall();clearInterval(lhIv);} else if(++lhTries>60)clearInterval(lhIv); },150);

/* ---------- 燈籠 SVG（照參考圖重描；線條淡金，火焰依進度填滿） ---------- */
var LID=0;
function lantern(id){
  var C='#F3E2C2';
  return '<svg viewBox="0 0 200 200" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
   +'<defs>'
   +'<radialGradient id="g'+id+'" cx="50%" cy="55%" r="50%"><stop offset="0" stop-color="#FFD58A" stop-opacity=".95"/><stop offset=".45" stop-color="#FFB45A" stop-opacity=".35"/><stop offset="1" stop-color="#FF9F40" stop-opacity="0"/></radialGradient>'
   +'<linearGradient id="f'+id+'" x1="0" y1="1" x2="0" y2="0"><stop offset="0" stop-color="#E0501F"/><stop offset=".5" stop-color="#FF9B33"/><stop offset="1" stop-color="#FFE9A8"/></linearGradient>'
   +'<clipPath id="c'+id+'"><rect class="clip" x="0" y="140" width="200" height="200"/></clipPath>'
   +'<path id="p'+id+'" d="M100 78c5 10 16 17 16 33a16 16 0 0 1-32 0c0-8 4-13 7-18 1 6 3 9 6 10-2-9 0-18 3-25z"/>'
   +'<path id="q'+id+'" d="M100 104c3 5 7 8 7 14a7 7 0 0 1-14 0c0-4 2-7 3-9 1 3 2 4 3 4 0-4 0-7 1-9z"/>'
   +'</defs>'
   +'<circle class="glow" cx="100" cy="108" r="78" fill="url(#g'+id+')" opacity="0"/>'
   /* 吊環、蓋子 */
   +'<g fill="none" stroke="'+C+'" stroke-width="5" stroke-linecap="round" stroke-linejoin="round">'
   +'<circle cx="100" cy="17" r="8"/><path d="M100 25v6"/>'
   +'<path d="M70 58c3-14 15-24 30-24s27 10 30 24"/>'
   +'<path d="M60 58h80"/><path d="M64 66h72"/>'
   /* 燈身：外框、中柱、斜格窗 */
   +'<path d="M68 66l-4 72h72l-4-72"/>'
   +'<path d="M86 66v72M114 66v72" stroke-width="3.2"/>'
   +'<path d="M68 72l18 22M86 72l-18 22M68 112l18 22M86 112l-18 22M114 72l18 22M132 72l-18 22M114 112l18 22M132 112l-18 22" stroke-width="2.2" opacity=".75"/>'
   /* 底座 */
   +'<path d="M56 138h88l-7 10H63z"/><path d="M70 148l5 9h50l5-9"/>'
   +'</g>'
   +'<path d="M93 34h14l-2-5h-10z" fill="'+C+'"/>'
   /* 窗內暖光（跟進度變亮） */
   +'<rect class="pane" x="87" y="68" width="26" height="68" rx="3" fill="#FFC772" opacity="0"/>'
   /* 火焰：外框＋依進度由下往上填滿 */
   +'<g class="fl"><use href="#p'+id+'" fill="none" stroke="'+C+'" stroke-width="3.4" stroke-linejoin="round"/>'
   +'<g clip-path="url(#c'+id+')"><use href="#p'+id+'" fill="url(#f'+id+')"/><use href="#q'+id+'" fill="#FFF4D2" opacity=".85"/></g></g>'
   /* 星點、光芒 */
   +'<g fill="'+C+'"><path d="M40 40l3 8 8 3-8 3-3 8-3-8-8-3 8-3z"/><path d="M160 40l3 8 8 3-8 3-3 8-3-8-8-3 8-3z"/><path d="M28 74l2 4 4 2-4 2-2 4-2-4-4-2 4-2z"/><path d="M172 74l2 4 4 2-4 2-2 4-2-4-4-2 4-2z"/></g>'
   +'<g stroke="'+C+'" stroke-width="3.6" stroke-linecap="round" opacity=".9"><path d="M46 100h-12M154 100h12M50 82l-9-6M150 82l9-6M50 118l-9 6M150 118l9 6"/></g>'
   /* 兩側小花和葉子 */
   +'<g fill="none" stroke="'+C+'" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round">'
   +'<path d="M40 146c-6-7-2-14 4-12 0-7 9-8 10-2 6-3 11 4 6 9 6 2 4 11-3 10 0 7-9 8-11 2-6 3-11-3-6-7z"/><circle cx="46" cy="148" r="3"/>'
   +'<path d="M30 166c6-6 14-6 20-1M28 154c-6 2-8 8-6 13"/>'
   +'<path d="M160 146c6-7 2-14-4-12 0-7-9-8-10-2-6-3-11 4-6 9-6 2-4 11 3 10 0 7 9 8 11 2 6 3 11-3 6-7z"/><circle cx="154" cy="148" r="3"/>'
   +'<path d="M170 166c-6-6-14-6-20-1M172 154c6 2 8 8 6 13"/>'
   +'</g></svg>';
}
function paintLantern(svg,p){
  if(!svg)return; p=Math.max(0,Math.min(100,p))/100;
  var clip=svg.querySelector('.clip'); if(clip)clip.setAttribute('y',(127-50*p).toFixed(1));     /* 火焰 y 78～127 */
  var g=svg.querySelector('.glow'); if(g){g.setAttribute('opacity',(0.15+0.85*p).toFixed(2)); g.setAttribute('r',(40+44*p).toFixed(0));}
  var pn=svg.querySelector('.pane'); if(pn)pn.setAttribute('opacity',(0.05+0.4*p).toFixed(2));
}

/* ---------- 過場控制 ---------- */
var L={el:null,chip:null,p:0,target:0,raf:0,creep:null,kind:'',t0:0,hideT:null,opt:{},min:false,tok:0};
function frame(){
  L.raf=0;
  if(L.creep){ var c=L.creep, t=(Date.now()-c.t0)/c.ms; L.target=Math.max(L.target,c.from+(c.to-c.from)*(1-Math.exp(-2.2*t))); }
  var d=L.target-L.p; L.p+=Math.abs(d)<0.3?d:d*0.12;
  var svgs=[]; if(L.el)svgs.push(L.el.querySelector('svg')); if(L.chip)svgs.push(L.chip.querySelector('svg'));
  svgs.forEach(function(s){paintLantern(s,L.p);});
  if(L.el){ var b=L.el.querySelector('.lz-bar i'); if(b)b.style.width=L.p.toFixed(1)+'%'; var pc=L.el.querySelector('.lz-pc'); if(pc)pc.textContent=Math.round(L.p)+'%'; }
  if(L.chip){ var ct=L.chip.querySelector('.lz-ct'); if(ct&&!L.chip.classList.contains('ok'))ct.textContent=(L.opt.chip||'處理中')+' '+Math.round(L.p)+'%'; }
  if(L.creep||Math.abs(L.target-L.p)>0.2)L.raf=requestAnimationFrame(frame);
}
function kick(){ if(!L.raf)L.raf=requestAnimationFrame(frame); }
function build(){
  var el=document.createElement('div'); el.className='v19L'; el.setAttribute('role','status'); el.setAttribute('aria-live','polite');
  el.innerHTML='<div class="lz-box">'+lantern('L'+(++LID))+'<div class="lz-tx"></div><div class="lz-bar"><i></i></div><div class="lz-pc">0%</div><div class="lz-bt" hidden></div></div>';
  document.body.appendChild(el);
  el.querySelector('.lz-bt').addEventListener('click',function(e){var b=e.target.closest('button'); if(!b)return;
    if(b.dataset.a==='bg')minimize(); else if(b.dataset.a==='x'&&L.opt.cancel){ text('取消中…'); L.opt.cancel(); }});
  requestAnimationFrame(function(){el.classList.add('on');});
  return el;
}
function start(kind,txt,opt){
  opt=opt||{};
  clearTimeout(L.hideT); L.hideT=null;
  var tok=++L.tok;
  if(L.el&&L.kind===kind){ L.opt=opt; text(txt); buttons(); return handle(tok); }      /* 同一種（例如 AI 換型號重試）就接著燒 */
  removeAll(true);
  L.kind=kind; L.opt=opt; L.p=0; L.target=0; L.creep=null; L.t0=Date.now(); L.min=false;
  L.el=build(); text(txt); buttons();
  set(opt.p0!=null?opt.p0:6); kick();
  return handle(tok);
}
function buttons(){
  if(!L.el)return; var bt=L.el.querySelector('.lz-bt');
  var h=(L.opt.bg?'<button type="button" class="go" data-a="bg">先做別的</button>':'')+(L.opt.cancel?'<button type="button" data-a="x">取消</button>':'');
  bt.innerHTML=h; bt.hidden=!h;
}
function text(t){ if(t==null)return; if(L.el){var x=L.el.querySelector('.lz-tx'); if(x)x.textContent=t;} L.lastText=t; }
function set(p,t){ L.creep=null; L.target=Math.max(L.target,p); text(t); kick(); }
function creep(to,ms,t){ L.creep={from:L.target,to:to,ms:ms||8000,t0:Date.now()}; text(t); kick(); }
function done(t,cb){
  L.creep=null; L.target=100; text(t||'完成'); kick();
  var wait=Math.max(380,650-(Date.now()-L.t0));
  clearTimeout(L.hideT);
  L.hideT=setTimeout(function(){
    if(L.min&&L.chip){ L.chip.classList.add('ok'); var ct=L.chip.querySelector('.lz-ct'); if(ct)ct.textContent='✓ '+(L.opt.doneChip||'完成了'); removeEl(); L.kind='';
      var c=L.chip; setTimeout(function(){ if(L.chip===c){c.remove();L.chip=null;} },4500); }
    else removeAll(false);
    if(cb)cb();
  },wait);
}
function fail(t){
  L.creep=null; text(t||'沒有成功');
  clearTimeout(L.hideT); L.hideT=setTimeout(function(){removeAll(false);},L.min?0:700);
}
function removeEl(){ if(L.el){ var e=L.el; e.classList.remove('on'); setTimeout(function(){e.remove();},RM()?0:220); L.el=null; } }
function removeAll(now){ removeEl(); if(L.chip){L.chip.remove();L.chip=null;} if(!now)L.kind=''; L.creep=null; }
function minimize(){
  if(!L.el)return; L.min=true;
  var c=document.createElement('button'); c.type='button'; c.className='v19Lchip'; c.title='點一下回到過場畫面';
  c.innerHTML=lantern('C'+(++LID))+'<span class="lz-ct"></span>';
  c.addEventListener('click',function(){ if(c.classList.contains('ok')){c.remove();if(L.chip===c)L.chip=null;return;} restore(); });
  document.body.appendChild(c); L.chip=c; removeEl(); kick();
}
function restore(){ if(!L.chip)return; L.min=false; L.chip.remove(); L.chip=null; L.el=build(); text(L.lastText); buttons(); kick(); }
function handle(tok){
  var live=function(){return tok===L.tok;};
  return {set:function(p,t){if(live())set(p,t);},creep:function(a,b,c){if(live())creep(a,b,c);},text:function(t){if(live())text(t);},
    done:function(t,cb){if(live())done(t,cb); else if(cb)cb();},fail:function(t){if(live())fail(t);},hide:function(){if(live())removeAll(false);}};
}
/* AI：交辦、週報 B4 都經過 callAI（含換型號、重試），整段只開一次燈籠 */
function wrapAI(fn,cfg,P,hooks){
  hooks=hooks||{};
  if(!(cfg&&cfg.keys&&String(cfg.keys[cfg.provider]||'').trim()))return fn(cfg,P,hooks);     /* 沒有 key 會馬上回錯誤，不開燈籠 */
  var ctl=new AbortController(), outer=hooks.signal;
  if(outer){ if(outer.aborted)ctl.abort(); else outer.addEventListener('abort',function(){ctl.abort();},{once:true}); }
  var h=start('ai',hooks.lantern||'AI 演算中…',{bg:true,cancel:function(){ctl.abort();},chip:'AI 演算中',doneChip:'AI 完成了'});
  h.creep(90,Math.max(12000,Math.min(40000,(hooks.timeout||60000)/3)));
  var h2=Object.assign({},hooks,{signal:ctl.signal,
    status:function(m,t,i){ if(hooks.status)hooks.status(m,t,i); if(i>0||t>1)h.text((i>0?'改用 '+m:'再試一次')+'…'); },
    wait:function(ms){ if(hooks.wait)hooks.wait(ms); h.text(Math.ceil(ms/1000)+' 秒後重試…'); }});
  return fn(cfg,P,h2).then(function(r){ h.done('完成'); if(L.min&&window.V19)window.V19.toast('✓ AI 完成了'); return r; },
    function(e){ h.fail(e&&e.kind==='cancel'?'已取消':'AI 沒有成功'); throw e; });
}

/* ---------- 專案視窗：關閉、Esc、鎖住背景捲動、第一次提示 ---------- */
var OTHER='#dgMask,.v9-back,.v19-back,.pdlg-back,.v16-back,.v16-back3,#v18Ask,#weMask,#gdDlg,#pastDlg,.m-back,.v19L';
function popOpen(){ return !!document.querySelector('.v19-pjpop'); }
function otherOpen(){ return [].some.call(document.querySelectorAll(OTHER),function(el){ var cs=getComputedStyle(el); return cs.display!=='none'&&cs.visibility!=='hidden'; }); }
function triHint(){
  var seen=false; try{seen=localStorage.getItem('v19.tri')==='1';}catch(e){}
  document.querySelectorAll('.v19-pjpop .v19-tri,.m-pop .v19-tri').forEach(function(x){x.hidden=seen;});
}
function popSync(){ document.documentElement.classList.toggle('v19-pjopen',popOpen()); triHint(); }
new MutationObserver(function(){ clearTimeout(popSync.t); popSync.t=setTimeout(popSync,0); }).observe(document.documentElement,{childList:true,subtree:true});
document.addEventListener('click',function(e){
  var t=e.target;
  if(t.closest&&t.closest('[data-trix]')){ try{localStorage.setItem('v19.tri','1');}catch(x){} triHint(); return; }
  if(t.classList&&t.classList.contains('v19-pjpop')){ if(window.V19PJ)window.V19PJ.close(); return; }
  if(t.closest&&t.closest('[data-pjclose]')){ if(window.V19PJ)window.V19PJ.close(); return; }
},true);
document.addEventListener('keydown',function(e){
  if(e.key!=='Escape'||!popOpen())return;
  if(otherOpen())return;             /* 上面還有別的視窗：先關那個 */
  e.preventDefault(); e.stopPropagation(); if(window.V19PJ)window.V19PJ.close();
},true);

/* ---------- 對子任務連點三下：到甘特圖、捲到那一條並閃一下、打開編輯 ---------- */
var TAP={el:null,n:0,t:0};
document.addEventListener('click',function(e){
  var row=e.target.closest&&e.target.closest('.v19-pjpop .v17-tl li[data-v19ti],.m-pop .m-sub[data-v19ti]');
  if(!row||e.target.closest('button,a,input,select,textarea')){TAP.el=null;TAP.n=0;return;}
  var now=Date.now();
  if(TAP.el===row.dataset.v19ti&&now-TAP.t<650)TAP.n++; else TAP.n=1;
  TAP.el=row.dataset.v19ti; TAP.t=now;
  if(TAP.n>=3){ TAP.n=0; TAP.el=null; try{ var s=window.getSelection&&window.getSelection(); if(s)s.removeAllRanges(); }catch(x){} jumpGantt(+row.dataset.v19ti); }
},true);
function jumpGantt(ti){
  var all=(typeof FULL!=='undefined'&&FULL&&FULL.t)||[], t=all[ti]; if(!t)return;
  try{localStorage.setItem('v19.tri','1');}catch(x){}
  if(document.body.classList.contains('v19-m')&&window.V19M&&window.V19M.openTask){ window.V19M.openTask(ti); return; }
  if(window.V19PJ)window.V19PJ.close();
  var tab=document.querySelector('#dashTabs [data-v="gantt"]'); if(tab&&!tab.classList.contains('on'))tab.click();
  setTimeout(function(){
    var bar=findBar(t);
    if(!bar){ openProj(t.p); bar=findBar(t); }
    if(bar){ try{bar.scrollIntoView({block:'center',inline:'center',behavior:RM()?'auto':'smooth'});}catch(x){}
      bar.classList.add('v19-flash'); setTimeout(function(){bar.classList.remove('v19-flash');},1700);
      var r=bar.closest('.row'); if(r){r.classList.add('v19-row-flash'); setTimeout(function(){r.classList.remove('v19-row-flash');},1600);} }
    setTimeout(function(){ if(window.openEdit)window.openEdit(t);  }, bar?700:80);
  },160);
}
function findBar(t){
  var c=document.getElementById('content'); if(!c)return null;
  var bs=c.querySelectorAll('.bar'); for(var i=0;i<bs.length;i++){ if(bs[i].__task===t&&bs[i].offsetParent)return bs[i]; }
  return null;
}
function openProj(p){
  var c=document.getElementById('content'); if(!c)return;
  c.querySelectorAll('.row.proj').forEach(function(row){
    var nm=row.querySelector('.pname'); if(!nm||(nm.getAttribute('title')||nm.textContent)!==p)return;
    var w=c.querySelector('.subwrap[data-for="'+row.dataset.pi+'"]');
    if(w&&w.style.display==='none'){ var ch=row.querySelector('.chev'); if(ch)ch.click(); else w.style.display='block'; }
  });
}

window.V19L={start:start, wrapAI:wrapAI, svg:lantern, paint:paintLantern};
})();
