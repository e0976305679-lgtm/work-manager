/* mobile.js——手機版與檢視模式 */
(function(){
'use strict';
/* ================================================================
   v19 第 2 批：手機版三頁（專案總覽／行事曆／甘特圖）＋檢視模式＋主管意見
   - 寬度 ≤760px 自動進手機版；右上「⋯」可切換電腦版，選擇會記住
   - 檢視模式（主管）一律用這套畫面：唯讀，只能在專案總覽留意見
   - 所有改動照舊走電腦版的資料核心（FULL.t），儲存／暫存由 v19Cloud 處理
   ================================================================ */
var M={on:false,page:'ov',open:{},pop:null,sel:{},tile:null,doneOpen:false,auto:false,
  cal:{mon:null,mode:'due',done:false,pick:null},
  g:{span:'2w',over:false,st:null,q:'',qOpen:false,sl:null},
  notes:[],owner:'',draft:{},reply:null,conv:{},readQ:{},sheet:null,rt:null,drag:null,undo:null,noclick:0};
try{var sv=JSON.parse(localStorage.getItem('v19.m')||'{}'); if(sv.page)M.page=sv.page; if(sv.cmode)M.cal.mode=sv.cmode; if(sv.span)M.g.span=sv.span;}catch(e){}
function keep(){try{localStorage.setItem('v19.m',JSON.stringify({page:M.page==='agent'?'ov':M.page,cmode:M.cal.mode,span:M.g.span}));}catch(e){}}
function pref(){try{return localStorage.getItem('v19.ui')||'';}catch(e){return '';}}
function setPref(v){try{localStorage.setItem('v19.ui',v);}catch(e){}}

/* ---------------- 小工具 ---------------- */
function $(s,r){return (r||document).querySelector(s);}
function $$(s,r){return Array.prototype.slice.call((r||document).querySelectorAll(s));}
function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});}
function V(){return window.V19;} function C(){return window.CAL;} function F(){return window.V17F;}
function st(){return V()?V().state():{};}
function mode(){return st().mode||'edit';}
function isView(){var m=mode();return m==='view'||m==='preview';}
function isOwner(){return mode()==='edit';}
function TD(){return C().today();}
function dv(s){return C().dnum(s);}
function ad(s,n){return C().addD(s,n);}
var WD='日一二三四五六';
function wdOf(s){return new Date(dv(s)).getDay();}
function md(s){return s?(+s.slice(5,7))+'/'+(+s.slice(8,10)):'';}
function mdw(s){return s?md(s)+'（'+WD[wdOf(s)]+'）':'';}
function mmdd(s){return s.slice(5,7)+s.slice(8,10);}
function hhmm(ts){if(!ts)return '';var d=new Date(ts);return (d.getHours()<10?'0':'')+d.getHours()+':'+(d.getMinutes()<10?'0':'')+d.getMinutes();}
function days(a,b){return Math.round((dv(b)-dv(a))/864e5);}
function pend(){var d=window.V19D;return (d&&st().inSys&&isOwner())?d.pending().total:0;}
function toast(m,ms){if(V())V().toast(m,ms);}
var ST={'逾期':{c:'#B43E32',bg:'#F7E1DE',r:0},'進行中':{c:'#487F80',bg:'#DFEDEC',r:1},'等待中':{c:'#776395',bg:'#EAE6F2',r:2},
  '未開始':{c:'#898985',bg:'#EEEBE5',r:3},'暫停':{c:'#A56B17',bg:'#F3E8D6',r:4},'已完成':{c:'#507459',bg:'#E3EDE5',r:5}};
function stc(s){return ST[s]||ST['未開始'];}
function worst(list){var b=null;list.forEach(function(s){if(!b||stc(s).r<stc(b).r)b=s;});return b||'未開始';}
function isSkip(t){return !!(window.isSkipRow&&window.isSkipRow(t));}
function real(t){return !!t&&!!t.nf&&!isSkip(t)&&t.stp!==C().CLOSE_STEP;}
function tasks(){return (FULL.t||[]).filter(real);}
function tag(s,txt){var c=stc(s);return '<span class="m-tg" style="color:'+c.c+';background:'+c.bg+'">'+esc(txt||s)+'</span>';}
var CIRC='①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳';
function circ(n){n=+n;return (n>=1&&n<=20)?CIRC[n-1]:(n?n+'.':'');}
var IC={
  dots:'<svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><circle cx="5" cy="12" r="1.7"/><circle cx="12" cy="12" r="1.7"/><circle cx="19" cy="12" r="1.7"/></svg>',
  list:'<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 6h16M4 12h16M4 18h10"/></svg>',
  cal:'<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><rect x="3.5" y="5" width="17" height="15" rx="3"/><path d="M3.5 10h17M8 3v4M16 3v4"/></svg>',
  gantt:'<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 6h9M8 12h12M6 18h8"/></svg>',
  prev:'<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M15 5l-7 7 7 7"/></svg>',
  next:'<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M9 5l7 7-7 7"/></svg>',
  send:'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12h14M13 6l6 6-6 6"/></svg>',
  chat:'<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linejoin="round" aria-hidden="true"><path d="M4 5h16v11H9l-5 4z"/></svg>',
  spark:'<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" aria-hidden="true"><path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/></svg>',
  search:'<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="11" cy="11" r="6.5"/><path d="M16 16l4 4"/></svg>',
  eye:'<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" aria-hidden="true"><path d="M2 12s3.6-6.5 10-6.5S22 12 22 12s-3.6 6.5-10 6.5S2 12 2 12z"/><circle cx="12" cy="12" r="2.8"/></svg>'
};

/* ---------------- 專案短名：自動縮＋〈短名〉頁覆蓋 ---------------- */
var SHORT={}, CATS=null, CATN=-1;
function loadShort(){
  SHORT={}; var res=st().res, sh=res&&res.sheets?res.sheets.filter(function(x){return x.name==='短名';})[0]:null;
  if(sh&&sh.values)sh.values.slice(1).forEach(function(r){var a=String(r[0]||'').trim(),b=String(r[1]||'').trim(); if(a&&b)SHORT[a]=b;});
}
function cats(){var n=(FULL.t||[]).length; if(CATS&&CATN===n)return CATS; var o={}; (FULL.t||[]).forEach(function(t){if(t.cat)o[t.cat]=1;}); CATS=Object.keys(o).sort(function(a,b){return b.length-a.length;}); CATN=n; return CATS;}
function wl(s){var n=0;for(var i=0;i<s.length;i++)n+=s.charCodeAt(i)>0x2E7F?1:.5;return n;}
function cut(s,cap){var o='',n=0;for(var i=0;i<s.length;i++){var w=s.charCodeAt(i)>0x2E7F?1:.5;if(n+w>cap)return o+'…';o+=s[i];n+=w;}return o;}
function reEsc(s){return s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');}
function dispName(p){return String(p||'').replace(/（[^（）]*\d{4}-\d{2}-\d{2}[^（）]*）\s*$/,'').trim()||String(p||'');}
function shortName(p){
  if(!p)return ''; if(SHORT[p])return SHORT[p];
  var s=dispName(p).replace(/^\d{6,8}[_\s]*/,'');
  cats().forEach(function(c){ if(s.length>c.length+1)s=s.replace(new RegExp('(?:_+|-{1,3}|－)\\s*'+reEsc(c)+'.*$'),''); });
  var m=s.match(/^【([^】]+)】/); if(m)s=m[1];
  var head=s.split(/[-－_]/)[0].trim(); if(wl(head)>=2)s=head;
  return cut(s.trim()||dispName(p),6);
}

/* ---------------- 進出手機版 ---------------- */
function root(){var r=$('#v19m'); if(!r){r=document.createElement('div');r.id='v19m';document.body.appendChild(r);
  r.addEventListener('click',onClick); r.addEventListener('input',onInput); r.addEventListener('change',onChangeEv); r.addEventListener('keydown',onKey);
  r.addEventListener('touchstart',swS,{passive:true}); r.addEventListener('touchend',swE,{passive:true});}
  return r;}
function want(){ if(isView())return true; var p=pref(); if(p==='m')return true; if(p==='d')return false; return matchMedia('(max-width:760px)').matches; }
function sync(){
  var s=st(); if(!s.inSys){ if(M.on)leave(); return; }
  if(want()){ if(!M.on)enter(); } else if(M.on)leave();
}
function enter(){ M.on=true; document.body.classList.add('v19-m'); loadShort(); render(); }
function leave(){ M.on=false; closeSheet(); document.body.classList.remove('v19-m'); var r=$('#v19m'); if(r)r.innerHTML=''; if(window.WMAgent)window.WMAgent.desktop(document.body.dataset.view); try{window.dispatchEvent(new Event('resize'));}catch(e){} }
function soon(){ if(!M.on)return; clearTimeout(M.rt); M.rt=setTimeout(function(){ if(!M.drag)render(); },60); }

/* ---------------- 整頁重畫（保留捲動位置與輸入中的文字） ---------------- */
function render(){
  if(!M.on)return;
  var r=root(), y=window.scrollY, a=document.activeElement, kid=(a&&r.contains(a)&&a.dataset)?a.dataset.keep:null, s0=null,s1=null;
  var pp=r.querySelector('.m-pop'), py=pp?pp.scrollTop:0, pk0=pp?M.pop:null;
  if(kid){try{s0=a.selectionStart;s1=a.selectionEnd;}catch(e){}}
  if(M.page==='agent'&&!isOwner())M.page='ov';
  var main=M.page==='agent'?hd('Agent 協作','04')+'<div id="agMobile"></div>':M.page==='cal'?calHTML():(M.page==='gantt'?ganttHTML():ovHTML());
  r.innerHTML=(isView()?vbar():'')+'<main class="m-main">'+main+'</main>'+nav()+(M.page==='cal'&&!isView()?fab():'');
  if(window.WMAgent)window.WMAgent.mobile(M.page==='agent'?r.querySelector('#agMobile'):null);
  r.classList.toggle('has-fab',M.page==='cal'&&!isView());
  if(kid){var el=r.querySelector('[data-keep="'+kid+'"]'); if(el){try{el.focus({preventScroll:true});el.setSelectionRange(s0,s1);}catch(e){}}}
  window.scrollTo(0,y);
  var pp2=r.querySelector('.m-pop'); if(pp2&&pk0===M.pop)pp2.scrollTop=py;
  document.body.classList.toggle('m-poplock',!!(M.pop&&M.page==='ov'));
  if(M.page==='gantt')ganttAfter();
  if(M.sheet)sheetRender(true);
  readSoon();
}
function paint(){ if(!M.on)return;
  var n=pend(), b=$('#v19m .m-save'); if(b){b.disabled=!n||st().saving; b.classList.toggle('zero',!n); var k=b.querySelector('.n'); if(k)k.textContent=n;}
  var y=$('#v19m .m-sync'); if(y)y.innerHTML=syncInner();
}
function vbar(){
  var pv=mode()==='preview';
  return '<div class="m-vbar">'+IC.eye+'<b>檢視模式</b><span>'+(pv?'預覽中・意見不會送出':'只能看・可以留意見')+'</span>'
    +'<button type="button" data-act="sub" class="m-subb" title="訂閱每日回報／週報">📬 訂閱</button>'
    +(pv?'<button type="button" data-act="swacc">換主管帳號</button><button type="button" data-act="endprev" style="margin-left:6px">結束預覽</button>':'<button type="button" data-act="logout">登出</button>')+'</div>';
}
function nav(){
  return '<nav class="m-nav" aria-label="頁面">'+[['ov','總覽',IC.list],['cal','行事曆',IC.cal],['gantt','甘特圖',IC.gantt]].concat(isOwner()?[["agent","協作",'<svg width="19" height="19" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M3 4h18v13H9l-5 4v-4H3Z M7 9h10M7 13h6"/></svg>']]:[]).map(function(x){
    var on=M.page===x[0]; return '<button type="button" data-pg="'+x[0]+'" class="'+(on?'on':'')+'"'+(on?' aria-current="page"':'')+'>'+x[2]+x[1]+'</button>';}).join('')+'</nav>';
}
function saveBtn(){ if(isView())return ''; var n=pend(); return '<button type="button" class="m-save'+(n?'':' zero')+'" data-act="save"'+(n?'':' disabled')+'>儲存<span class="n">'+n+'</span></button>'; }
function menuBtn(){ return '<button type="button" class="m-rb" data-act="menu" aria-label="選單" aria-haspopup="menu">'+IC.dots+'</button>'; }
function hd(title,dt){ return '<header class="m-hd"><div>'+(dt?'<div class="dt">'+dt+'</div>':'')+'<h1>'+title+'</h1></div><div class="rt">'+saveBtn()+menuBtn()+'</div></header>'; }
function syncInner(){ var n=pend(), s=st(); return '<i></i>試算表已同步 '+hhmm(s.lastLoad)+(n?'　<span class="dirty">● '+n+' 筆還沒儲存</span>':''); }
function syncLine(){ return isView()?'':'<div class="m-sync">'+syncInner()+'</div>'; }

/* ================================================================
   專案總覽
   ================================================================ */
function pstat(inst){
  var ts=inst.tasks.filter(real), open=ts.filter(function(t){return t.st!=='已完成';});
  if(inst.ch.roundDone||!open.length){var f=ts.map(function(t){return t.fin||t.e;}).filter(Boolean).sort().slice(-1)[0];return {st:'已完成',txt:'已完成'+(f?' '+md(f):''),r:9,d:f||''};}
  var by=function(s){return open.filter(function(t){return t.st===s;});};
  var ov=by('逾期'); if(ov.length){var e=ov.map(function(t){return t.e;}).filter(Boolean).sort()[0];return {st:'逾期',txt:'逾期 '+md(e),r:0,d:e||''};}
  if(open.every(function(t){return t.st==='暫停';}))return {st:'暫停',txt:'暫停',r:4,d:'9'};
  var pr=by('進行中'); if(pr.length){var e2=pr.map(function(t){return t.e;}).filter(Boolean).sort()[0];return {st:'進行中',txt:'進行中'+(e2?' '+md(e2):''),r:1,d:e2||''};}
  var w=by('等待中'); if(w.length){var e3=w.map(function(t){return t.e;}).filter(Boolean).sort()[0];return {st:'等待中',txt:'等待中'+(e3?' '+md(e3):''),r:2,d:e3||''};}
  var s=open.map(function(t){return t.s||t.e;}).filter(Boolean).sort()[0];
  return {st:'未開始',txt:'未開始'+(s?' '+md(s):''),r:3,d:s||''};
}
function insts(){ try{return F().instances().filter(function(i){return i.tasks.some(real);});}catch(e){return [];} }
function tileOk(inst,k){
  var ts=inst.tasks.filter(real);
  if(k==='over')return ts.some(function(t){return t.st==='逾期';});
  if(k==='open')return !inst.ch.roundDone&&ts.some(function(t){return t.st!=='已完成'&&t.st!=='暫停';});
  if(k==='wait')return ts.some(function(t){return t.st==='等待中';});
  if(k==='pause')return ts.some(function(t){return t.st==='暫停';});
  if(k==='done')return inst.ch.roundDone;
  return true;
}
function ovHTML(){
  var T=TD(), d=new Date(dv(T)), all=tasks();
  var dt=(d.getMonth()+1)+'月'+d.getDate()+'日　週'+WD[d.getDay()]+(isView()&&M.owner?'・'+esc(M.owner)+'的工作':'');
  var c=function(f){return all.filter(f).length;};
  var cnt={over:c(function(t){return t.st==='逾期';}),open:c(function(t){return t.st!=='已完成'&&t.st!=='暫停';}),
    wait:c(function(t){return t.st==='等待中';}),pause:c(function(t){return t.st==='暫停';}),done:c(function(t){return t.st==='已完成';})};
  var TL=[['over','逾期','#B43E32'],['open','未完成','var(--ink)'],['wait','等待中','#5E4D7E'],['pause','暫停','#8A5810'],['done','已完成','#507459']];
  var h=hd('專案總覽',dt)+syncLine()+noteBanner()
    +'<div class="m-tiles" role="group" aria-label="篩選">'+TL.map(function(x){
      return '<button type="button" class="m-tile'+(x[0]==='over'?' ov':'')+(M.tile===x[0]?' on':'')+'" data-tile="'+x[0]+'" aria-pressed="'+(M.tile===x[0])+'"><b style="color:'+x[2]+'">'+cnt[x[0]]+'</b><span>'+x[1]+'</span></button>';}).join('')+'</div>';
  var list=insts().map(function(i){return {i:i,s:pstat(i)};});
  if(M.tile){ list=list.filter(function(x){return tileOk(x.i,M.tile);});
    h+='<div class="m-filter">只看「'+{over:'逾期',open:'未完成',wait:'等待中',pause:'暫停',done:'已完成'}[M.tile]+'」的專案（'+list.length+'）<button type="button" data-tile="'+M.tile+'">看全部</button></div>'; }
  var open=list.filter(function(x){return x.s.st!=='已完成';}).sort(function(a,b){return a.s.r-b.s.r||String(a.s.d||'9').localeCompare(String(b.s.d||'9'));});
  var done=list.filter(function(x){return x.s.st==='已完成';}).sort(function(a,b){return String(b.s.d).localeCompare(String(a.s.d));});
  h+='<div class="m-list">';
  if(!open.length&&!done.length)h+='<div class="m-empty">沒有符合的專案</div>';
  var smalls=window.V19small?open.filter(function(x){return window.V19small(x.i);}):[];
  open.forEach(function(x){ if(smalls.indexOf(x)<0)h+=card(x.i,x.s); });
  if(smalls.length)h+='<div class="m-small">另外 '+smalls.length+' 個小專案（流程只有 1～2 步）：'+smalls.map(function(x){
    var ov=x.s.st==='逾期', tx=String(x.s.txt||'').replace(/^(進行中|等待中|未開始) /,'');
    return '<button type="button" class="m-smb'+(ov?' od':'')+'" data-act="card" data-pk="'+esc(x.i.key)+'">'+esc(dispName(x.i.name))+(tx?' <small>'+esc(tx)+'</small>':'')+'</button>';}).join('')+'</div>';
  if(done.length){
    if(M.tile==='done'||M.doneOpen){done.slice(0,M.tile==='done'?200:40).forEach(function(x){h+=card(x.i,x.s);});
      if(M.tile!=='done')h+='<button type="button" class="m-more" data-act="donefold">收起已完成的專案</button>';}
    else h+='<button type="button" class="m-more" data-act="donefold">看已完成的專案（'+done.length+'）</button>';
  }
  h+='</div>';
  if(M.pop){ var pi=instByKey(M.pop); if(pi)h+=popHTML(pi,pstat(pi)); else M.pop=null; }
  return h;
}
function noteBanner(){
  var n=M.notes||[];
  if(isOwner()){ var u=n.filter(function(x){return !x.fromOwner&&!x.read;}).length;
    if(!n.length)return '';
    return '<button type="button" class="m-note-bn" data-act="notes">'+IC.chat+(u?'主管意見 '+u+' 則未讀':'主管意見 '+n.filter(function(x){return !x.fromOwner;}).length+' 則')+'<span class="go">看 ›</span></button>'; }
  if(mode()==='view'){ var r=n.filter(function(x){return x.fromOwner&&!x.read;}).length;
    if(!r)return '';
    return '<button type="button" class="m-note-bn" data-act="jumpreply">'+IC.chat+esc(M.owner||'擁有者')+'回覆了你 '+r+' 則<span class="go">看 ›</span></button>'; }
  return '';
}
function nodesOf(inst){
  var ns=inst.ch.mixed?[]:inst.ch.nodes.filter(function(n){return n.skip!=='opt'&&n.skip!=='closed';});
  var ex=(inst.ch.mixed?inst.tasks:(inst.ch.extras||[])).filter(real);
  if(ex.length){var sts=ex.map(function(t){return t.st;}); ns=ns.concat([{tp:{no:'',name:inst.ch.mixed?'全部任務':'其他'},tasks:ex,firm:true,done:ex.every(function(t){return t.st==='已完成';}),st:worst(sts),x:1,key:inst.key+'\u0001x'}]);}
  return ns;
}
function selIdx(inst,ns){
  var k=inst.key; if(M.sel[k]!=null&&M.sel[k]<ns.length)return M.sel[k];
  for(var i=0;i<ns.length;i++){var n=ns[i]; if(n.firm&&!n.done&&n.st!=='暫停')return i;}
  for(var j=0;j<ns.length;j++){if(!(ns[j].firm&&ns[j].done)&&!ns[j].skip)return j;}
  return Math.max(0,ns.length-1);
}
function segColor(n,on){
  if(n.skip)return '#E7DFD3';
  if(n.firm&&n.done)return '#A9C9B1';
  if(n.firm&&n.st==='逾期')return '#B43E32';
  if(on)return 'var(--p)';
  if(n.firm)return stc(n.st).c;
  return '#E7DFD3';
}
/* 第 4 批：專案卡直接顯示步驟箭頭（目前／逾期節點放大寫步驟名；做完的收成一格；後面最多 2 格，其餘 +n） */
function arrowsHTML(inst){
  var all=nodesOf(inst), ns=all.filter(function(n){return !n.x;}); if(!ns.length)return '';
  var cur=(inst.ch&&inst.ch.cur!=null)?inst.ch.nodes[inst.ch.cur]:null;
  var K=ns.map(function(n){ if(n.skip)return 'skip'; if(n.firm&&n.done)return 'done'; if(n.firm&&n.st==='逾期')return 'od'; if(n===cur)return 'cur'; return 'fut'; });
  var A=function(i,cls,txt,sub){ return '<span class="m-a '+cls+(i===0?' first':'')+'" data-si="'+i+'">'+txt+(sub?'<small>'+sub+'</small>':'')+'</span>'; };
  var out=[], j=0; while(j<ns.length&&(K[j]==='done'||K[j]==='skip'))j++;
  if(j>=2)out.push('<span class="m-a done first" data-si="'+(j-1)+'">'+esc(ns[0].tp.no+'–'+ns[j-1].tp.no)+' ✓</span>');
  else if(j===1)out.push(A(0,'done',esc(ns[0].tp.no)));
  var last=-1; for(var x=j;x<ns.length;x++)if(K[x]==='od'||K[x]==='cur')last=x;
  if(last<0)last=j-1;
  for(x=j;x<ns.length;x++){
    if(x>last+2){ out.push('<span class="m-a more" data-si="'+x+'">+'+(ns.length-x)+'</span>'); break; }
    var n=ns[x];
    if(K[x]==='od'||K[x]==='cur')out.push(A(x,K[x]+' wide',esc(n.tp.no+' '+n.tp.name),n.e?(K[x]==='od'?'逾期 ':'')+md(n.e):''));
    else out.push(A(x,K[x],esc(n.tp.no)));
  }
  return '<div class="m-arw" data-act="card" aria-label="步驟">'+out.join('')+'</div>';
}
function card(inst,s){
  var k=inst.key, c=stc(s.st);
  var bd=s.st==='逾期'?'color:#fff;background:#B43E32':'color:'+c.c+';background:'+c.bg;
  return '<section class="m-card" data-pk="'+esc(k)+'"><button type="button" class="m-ch" data-act="card" aria-haspopup="dialog">'
    +'<span class="nm">'+esc(dispName(inst.name))+'<span class="cat">'+esc(inst.cat||'')+'</span></span><span class="m-bdg" style="'+bd+'">'+esc(s.txt)+'</span></button>'
    +arrowsHTML(inst)+'</section>';
}
function popHTML(inst,s){
  var k=inst.key, c=stc(s.st);
  var bd=s.st==='逾期'?'color:#fff;background:#B43E32':'color:'+c.c+';background:'+c.bg;
  var h='<div class="m-pop-back"><div class="m-pop" role="dialog" aria-modal="true" aria-label="'+esc(dispName(inst.name))+'">'
    +'<button type="button" class="m-popx" data-act="popclose" aria-label="關閉">✕</button>'
    +'<section class="m-card m-full" data-pk="'+esc(k)+'"><div class="m-ch"><span class="nm">'+esc(dispName(inst.name))+'<span class="cat">'+esc(inst.cat||'')+'</span></span><span class="m-bdg" style="'+bd+'">'+esc(s.txt)+'</span></div>';
  var ns=nodesOf(inst), si=selIdx(inst,ns), n=ns[si];
  if(ns.length>1)h+='<div class="m-segs" aria-hidden="true">'+ns.map(function(x,i){return '<i style="background:'+segColor(x,i===si)+'"></i>';}).join('')+'</div>';
  if(ns.length)h+='<div class="m-steps" role="tablist">'+ns.map(function(x,i){
    var cls=(i===si?' on':'')+(x.firm&&x.done?' done':'')+(x.firm&&x.st==='逾期'?' over':'');
    return '<button type="button" role="tab" class="m-step'+cls+'" data-step="'+i+'" aria-selected="'+(i===si)+'">'+(x.x?'':circ(x.tp.no)+' ')+esc(x.tp.name)+(x.firm&&x.done?' ✓':'')+'</button>';}).join('')+'</div>';
  h+='<div class="m-sel" data-swipe="step">'+(n?stepBody(inst,n):'<div class="m-wr"><span class="emp">這個專案還沒有步驟</span></div>')+'</div>';
  return h+'</section><div class="v19-tri" hidden><span>小技巧：對子任務<b>連點三下</b>，直接到甘特圖打開。</span><button type="button" data-trix="1" aria-label="知道了">知道了</button></div></div></div>';
}
function openPop(key,si){ M.pop=key; if(si!=null&&!isNaN(si))M.sel[key]=si; M.reply=null; render(); }
function closePop(){ if(!M.pop)return false; M.pop=null; M.reply=null; render(); return true; }
function stepLabel(n){return n?(n.x?n.tp.name:(n.tp.no+'. '+n.tp.name)):'';}
function stepBody(inst,n){
  var h='', ts=(n.tasks||[]).filter(real);
  if(ts.length)ts.forEach(function(t){var c=stc(t.st);
    h+='<div class="m-sub" data-v19ti="'+(FULL.t||[]).indexOf(t)+'"><span class="t"><i class="m-dot" style="background:'+c.c+'"></i><span>'+esc(t.n||t.nf)+'</span></span><span class="d">'+(t.s||t.e?md(t.s||t.e)+(t.e&&t.e!==t.s?' – '+md(t.e):''):'未排日期')+'</span></div>';});
  else if(n.pred)h+='<div class="m-sub pred"><span class="t"><i class="m-dot" style="background:#C9BFB2"></i><span>推測 '+md(n.s)+' – '+md(n.e)+'・還沒排入</span></span></div>';
  else if(n.gap)h+='<div class="m-sub pred"><span class="t"><span>待補排（後面的步驟已經排了）</span></span></div>';
  else if(n.skip)h+='<div class="m-sub pred"><span class="t"><span>已略過</span></span></div>';
  else if(n.hold)h+='<div class="m-sub pred"><span class="t"><span>本案暫停中</span></span></div>';
  else if(n.plan)h+='<div class="m-sub pred"><span class="t"><i class="m-dot" style="background:#C9BFB2"></i><span>這個月還沒排・週期任務到期時排入</span></span></div>';
  var ents=[]; try{ents=window.V17WR.stepEntries(ts);}catch(e){}
  var items=ents.map(function(e){return {d:(e.date||'0000-00-00')+' 00:00',e:e};});
  var nts=(M.notes||[]).filter(function(x){return x.p===inst.name;});
  if(isOwner())nts.forEach(function(x){items.push({d:x.at,n:x});});
  items.sort(function(a,b){return a.d<b.d?-1:(a.d>b.d?1:0);});
  if(isView())h+='<div class="m-wrh">工作回報（唯讀）</div>';
  h+='<div class="m-wr">'+(items.length?items.map(function(it){return it.e?wrLine(it.e):noteOwner(it.n);}).join(''):'<span class="emp">這一步還沒有工作回報</span>')+'</div>';
  if(isView())return h+thread(inst,n);
  if(mode()!=='edit')return h;
  var openTs=ts.filter(function(t){return t.st!=='已完成';}), tgt=openTs.length?openTs:ts, key='wr-'+inst.key;
  if(!tgt.length)return h;
  var over=ts.some(function(t){return t.st==='逾期';});
  h+='<div class="m-add"><label class="m-in"><span class="md">'+mmdd(TD())+'</span><input data-keep="'+esc(key)+'" data-wr="'+esc(inst.key)+'" placeholder="寫一則回報…" aria-label="新增工作回報" value="'+esc(M.draft[key]||'')+'" enterkeyhint="send">'
    +'<button type="button" class="m-go" data-act="addwr" aria-label="加入回報">'+IC.send+'</button></label>'
    +(over&&!n.x?'<button type="button" class="m-snz" data-act="snooze">今日暫緩</button>':'')+'</div>';
  if(tgt.length>1){var sel=M.draft['to-'+inst.key];
    h+='<div class="m-to">寫到：<select data-keep="to-'+esc(inst.key)+'" data-to="'+esc(inst.key)+'">'+tgt.map(function(t){var i=(FULL.t||[]).indexOf(t);return '<option value="'+i+'"'+(String(i)===String(sel)?' selected':'')+'>'+esc(t.n||t.nf)+'</option>';}).join('')+'</select></div>';}
  return h;
}
function wrLine(e){
  var nw=e.tasks&&e.tasks.some(function(t){return C().isModified(t)&&String(t._load&&t._load.wr||'').indexOf(e.text)<0;});
  return '<div class="e"><b>'+(e.undated?'—':(e.est?'≈':'')+(e.date?mmdd(e.date):''))+'</b>'+esc(e.text)+(nw?'<span class="od" title="還沒儲存"></span>':'')+(e.more&&e.more.length?'<span class="more">'+esc(e.more.join('\n'))+'</span>':'')+'</div>';
}
function noteParts(text){var L=String(text||'').split('\n'); if(/^\d{4}檢視模式備註$/.test((L[0]||'').trim()))return {k:L[0].trim(),body:L.slice(1).join('\n')}; return {k:'',body:String(text||'')};}
function vname(email){var n=(M.notes||[]).filter(function(x){return !x.fromOwner&&x.viewer===email;})[0];return n?n.name:String(email||'').split('@')[0];}
function noteOwner(x){
  var at=x.at.slice(5,7)+'/'+x.at.slice(8,10)+' '+x.at.slice(11,16);
  if(x.fromOwner)return '<div class="m-nt" style="background:#EFEAF3"><div class="h"><b>你回覆 '+esc(vname(x.viewer))+'</b><span>'+esc(at)+'</span></div><div class="x">'+esc(x.text)+'</div></div>';
  var p=noteParts(x.text), rp=M.reply===x.id;
  return '<div class="m-nt'+(x.read?'':' unread')+'"><div class="h"><b>主管｜'+esc(x.name)+'</b><span>'+esc(at)+(x.read?'':'・未讀')+'</span></div>'
    +(p.k?'<div class="k">'+esc(p.k)+'</div>':'')+'<div class="x">'+esc(p.body)+'</div>'
    +(rp?'<div class="m-add"><label class="m-in"><input data-keep="rp-'+esc(x.id)+'" data-rp="'+esc(x.id)+'" placeholder="回覆 '+esc(x.name)+'（只有他看得到）" value="'+esc(M.draft['rp-'+x.id]||'')+'" enterkeyhint="send"><button type="button" class="m-go txt" data-act="sendrp" data-id="'+esc(x.id)+'">送出</button></label></div>'
      +'<div class="ac"><button type="button" class="cv" data-act="rpx">取消</button></div>'
      :'<div class="ac"><button type="button" class="rp" data-act="rp" data-id="'+esc(x.id)+'">回覆</button><button type="button" class="cv" data-act="conv" data-id="'+esc(x.id)+'">轉成回報</button></div>')+'</div>';
}
function thread(inst,n){
  var own=esc(M.owner||'擁有者'), list=(M.notes||[]).filter(function(x){return x.p===inst.name;}).sort(function(a,b){return a.at<b.at?-1:1;});
  var h='<div class="m-th"><div class="cap">你和'+own+'的對話・只有你們兩人看得到</div>';
  list.forEach(function(x){var at=x.at.slice(5,7)+'/'+x.at.slice(8,10)+' '+x.at.slice(11,16), p=noteParts(x.text);
    h+='<div class="m-bub '+(x.fromOwner?'ot':'me')+'"><small>'+(x.fromOwner?own:'你')+'・'+esc(at)+(x.fromOwner&&!x.read?'<span class="new">新</span>':'')+'</small>'+(p.k?'<small>'+esc(p.k)+'</small>':'')+esc(p.body)+'</div>';});
  var key='nt-'+inst.key;
  h+='<div class="m-add"><label class="m-in"><input data-keep="'+esc(key)+'" data-nt="'+esc(inst.key)+'" placeholder="寫意見給'+own+'…" aria-label="寫意見給'+own+'" value="'+esc(M.draft[key]||'')+'" enterkeyhint="send">'
    +'<button type="button" class="m-go txt" data-act="sendnt">送出</button></label></div>';
  return h+'</div>';
}

/* ================================================================
   行事曆
   ================================================================ */
function monOf(){return M.cal.mon||TD().slice(0,7);}
function monAdd(mon,d){var y=+mon.slice(0,4),m=+mon.slice(5,7)+d; while(m<1){m+=12;y--;} while(m>12){m-=12;y++;} return y+'-'+(m<10?'0':'')+m;}
function gridDays(mon){
  var first=mon+'-01', start=ad(first,-wdOf(first)), last=ad(monAdd(mon,1)+'-01',-1), end=ad(last,6-wdOf(last)), out=[], d=start;
  while(dv(d)<=dv(end)){out.push(d);d=ad(d,1);} return out;
}
function dueMap(){
  var map={}, show=M.cal.done;
  tasks().forEach(function(t){
    var day=null;
    if(t.st==='已完成'){ if(show)day=t.fin||t.e; }
    else if(t.st!=='暫停')day=t.e;
    if(!day)return;
    var g=(map[day]=map[day]||{}), k=t.p;
    (g[k]=g[k]||{p:t.p,sts:[]}).sts.push(t.st);
  });
  return map;
}
function chipsOf(map,day){
  var g=map[day]; if(!g)return [];
  return Object.keys(g).map(function(k){var x=g[k];return {p:x.p,st:worst(x.sts),n:x.sts.length};}).sort(function(a,b){return stc(a.st).r-stc(b.st).r;});
}
function calHTML(){
  var mon=monOf(), y=+mon.slice(0,4), m=+mon.slice(5,7), T=TD(), all=tasks();
  var h='<header class="m-hd"><div><h1>'+m+'月<small>'+y+'</small></h1></div><div class="rt">'
    +'<button type="button" class="m-rb" data-act="mon" data-d="-1" aria-label="上個月">'+IC.prev+'</button>'
    +'<button type="button" class="m-rb" data-act="mon" data-d="1" aria-label="下個月">'+IC.next+'</button>'+(mon!==T.slice(0,7)?'<button type="button" class="m-rb" data-act="mon" data-d="0" aria-label="回到這個月" style="width:auto;padding:0 12px;font-size:12.5px">今天</button>':'')+menuBtn()+'</div></header>';
  h+='<div class="m-ctl"><div class="m-seg" role="group" aria-label="顯示方式"><button type="button" data-cmode="due" class="'+(M.cal.mode==='due'?'on':'')+'" aria-pressed="'+(M.cal.mode==='due')+'">到期</button>'
    +'<button type="button" data-cmode="span" class="'+(M.cal.mode==='span'?'on':'')+'" aria-pressed="'+(M.cal.mode==='span')+'">期間</button></div>'
    +'<button type="button" class="m-sw" role="switch" aria-checked="'+M.cal.done+'" data-act="cdone">顯示已完成<span class="k"></span></button></div>';
  if(!isView()&&mode()==='edit')h+='<button type="button" class="m-flowedit" data-flowedit>＋ 新增專案循環</button>';
  var dueT=all.filter(function(t){return t.e===T&&t.st!=='已完成'&&t.st!=='暫停';}).length, ovT=all.filter(function(t){return t.st==='逾期';}).length;
  h+='<div class="m-today"><span class="a">今天 '+md(T)+'</span><span>到期 <b>'+dueT+'</b></span><span style="color:#B43E32">逾期 <b>'+ovT+'</b></span>'+(isView()?'':'<span style="margin-left:auto;color:var(--mmute)">點日期看當天</span>')+'</div>';
  h+='<div class="m-wk" aria-hidden="true">'+WD.split('').map(function(w,i){return '<span'+(i===0?' style="color:#B43E32"':(i===6?' style="color:#3F63A8"':''))+'>'+w+'</span>';}).join('')+'</div>';
  var ds=gridDays(mon), map=M.cal.mode==='due'?dueMap():null, wk=[];
  for(var i=0;i<ds.length;i+=7)wk.push(ds.slice(i,i+7));
  h+='<div class="m-grid" data-swipe="mon">'+wk.map(function(w){return M.cal.mode==='due'?weekDue(w,mon,map):weekSpan(w,mon);}).join('')+'</div>';
  return h;
}
function cellOpen(d,mon,tint,inner,lab){
  var T=TD(), out=d.slice(0,7)!==mon, wd=wdOf(d), hol=C().holName(d);
  var col=out?'#A89F94':((wd===0||hol)?'#B43E32':(wd===6?'#3F63A8':'#393130'));
  return '<button type="button" class="m-cell'+(out?' mout':'')+(d===T?' mtd':'')+(M.cal.pick===d?' mpk':'')+'" data-day="'+d+'" style="background:'+(out?'#EFE8DD':(tint||'var(--mcard)'))+'" aria-label="'+esc(lab)+'">'
    +'<span class="n" style="color:'+col+'">'+(+d.slice(8,10))+'</span>'+(hol&&!out?'<span class="hol">'+esc(hol)+'</span>':'')+inner+'</button>';
}
function weekDue(w,mon,map){
  return '<div class="m-week">'+w.map(function(d){
    var cs=chipsOf(map,d), out=d.slice(0,7)!==mon, hol=C().holName(d), max=hol?1:2;
    var inner=cs.slice(0,max).map(function(x){var c=stc(x.st);return '<span class="m-chip" style="border-color:'+c.c+';color:'+(out?'#9A928A':'#393130')+'">'+esc(shortName(x.p))+'</span>';}).join('')
      +(cs.length>max?'<span class="m-cmore">+'+(cs.length-max)+'</span>':'');
    var lab=md(d)+(hol?'，'+hol:'')+(cs.length?'，'+cs.length+' 個專案到期':'');
    return cellOpen(d,mon,cs.length?stc(cs[0].st).bg:null,inner,lab);
  }).join('')+'</div>';
}
function spans(){
  var by={}, show=M.cal.done;
  tasks().forEach(function(t){
    if(t.st==='暫停'||(t.st==='已完成'&&!show))return;
    var s=t.s||t.e, e=(t.st==='已完成'?(t.fin||t.e):t.e)||t.s; if(!s||!e)return; if(dv(e)<dv(s))e=s;
    var x=(by[t.p]=by[t.p]||{p:t.p,s:s,e:e,sts:[]}); if(dv(s)<dv(x.s))x.s=s; if(dv(e)>dv(x.e))x.e=e; x.sts.push(t.st);
  });
  return Object.keys(by).map(function(k){var x=by[k];x.st=worst(x.sts);return x;}).sort(function(a,b){return stc(a.st).r-stc(b.st).r||dv(a.s)-dv(b.s);});
}
function weekSpan(w,mon){
  var a=w[0], b=w[6], SP=M._sp||(M._sp=spans()), lanes=[], more={}, bars='';
  SP.forEach(function(x){
    if(dv(x.e)<dv(a)||dv(x.s)>dv(b))return;
    var c0=Math.max(0,days(a,x.s)), c1=Math.min(6,days(a,x.e)), L=-1;
    for(var i=0;i<3;i++){var ok=true;for(var c=c0;c<=c1;c++)if(lanes[i]&&lanes[i][c]){ok=false;break;} if(ok){L=i;break;}}
    if(L<0){for(var c2=c0;c2<=c1;c2++)more[c2]=(more[c2]||0)+1;return;}
    lanes[L]=lanes[L]||[]; for(var c3=c0;c3<=c1;c3++)lanes[L][c3]=1;
    var col=stc(x.st), n=c1-c0+1;
    bars+='<span class="m-bar" style="top:'+(24+L*19)+'px;left:calc('+c0+' * ((100% - 18px) / 7 + 3px) + 2px);width:calc('+n+' * (100% - 18px) / 7 + '+(n-1)*3+'px - 4px);background:'+col.bg+';border-left:3px solid '+col.c+'">'+esc(shortName(x.p))+'</span>';
  });
  return '<div class="m-week">'+w.map(function(d,i){
    var hol=C().holName(d); return cellOpen(d,mon,null,(more[i]?'<span class="m-cmore" style="position:absolute;bottom:3px;left:3px">+'+more[i]+'</span>':''),md(d)+(hol?'，'+hol:''));
  }).join('')+bars+'</div>';
}
function fab(){var d=M.cal.pick||TD();return '<button type="button" class="m-fab" data-act="land" data-day="'+d+'">於 '+(+d.slice(5,7))+'月'+(+d.slice(8,10))+'日 排入／啟動<span class="pl">＋</span></button>';}

/* 當天卡片 */
function dayHTML(day){
  var T=TD(), all=tasks(), hol=C().holName(day), off=C().offReason(day);
  var open=function(t){return t.st!=='已完成'&&t.st!=='暫停';};
  var over=day===T?all.filter(function(t){return t.st==='逾期';}):[];
  var due=all.filter(function(t){return open(t)&&t.e===day&&over.indexOf(t)<0;});
  var thru=all.filter(function(t){return open(t)&&t.s&&t.e&&dv(t.s)<=dv(day)&&dv(day)<dv(t.e)&&over.indexOf(t)<0;});
  var dn=M.cal.done?all.filter(function(t){return t.st==='已完成'&&(t.fin||t.e)===day;}):[];
  function it(t){var c=stc(t.st);return '<div class="m-it"><i class="m-dot" style="background:'+c.c+';margin-top:7px"></i><div class="b"><b>'+esc(t.n||t.nf)+'</b><small>'+esc(shortName(t.p))+'・'+(t.s&&t.s!==t.e?md(t.s)+' – ':'')+md(t.e)+'</small></div>'+tag(t.st)+'</div>';}
  function sec(t,l){return l.length?'<div class="m-sec"><h4>'+t+'（'+l.length+'）</h4>'+l.map(it).join('')+'</div>':'';}
  var body=sec('逾期',over)+sec('跨過這天',thru)+sec(day===T?'今天到期':'這天到期',due)+sec('這天完成',dn);
  return '<div class="nav"><button type="button" data-sh="day" data-d="-1" aria-label="前一天">'+IC.prev+'</button><h3>'+(+day.slice(5,7))+'月'+(+day.slice(8,10))+'日（'+WD[wdOf(day)]+'）'
    +'<small>'+(day===T?'今天':'')+(hol?' '+esc(hol):(off?' '+esc(off):''))+'</small></h3><button type="button" data-sh="day" data-d="1" aria-label="後一天">'+IC.next+'</button></div>'
    +(body||'<div class="m-empty">這天沒有安排</div>')
    +'<div class="cta">'+(mode()==='edit'?'<button type="button" class="pb" data-act="land" data-day="'+day+'">於 '+(+day.slice(5,7))+'/'+(+day.slice(8,10))+' 排入／啟動 ＋</button>':'')+'<button type="button" class="sb" data-sh="close">關閉</button></div>';
}
function landHTML(day,tab){
  var dp=''; try{dp=window.FLOWAPI.dayPanel(day,tab==='launch'?'launch':'land');}catch(e){dp='<div class="m-empty">這個功能暫時打不開：'+esc(e.message||e)+'</div>';}
  return '<div class="nav"><h3>'+(+day.slice(5,7))+'月'+(+day.slice(8,10))+'日（'+WD[wdOf(day)]+'）<small>排入／啟動</small></h3><button type="button" data-sh="close" aria-label="關閉">✕</button></div>'
    +'<div class="m-tabs" role="tablist"><button type="button" role="tab" data-ltab="land" class="'+(tab!=='launch'?'on':'')+'" aria-selected="'+(tab!=='launch')+'">排入</button><button type="button" role="tab" data-ltab="launch" class="'+(tab==='launch'?'on':'')+'" aria-selected="'+(tab==='launch')+'">啟動</button></div>'
    +'<div class="m-dp">'+dp+'</div>'
    +'<div style="font-size:11.5px;color:#726963;margin-top:10px;text-align:center">排入後先進暫存，按「儲存」才正式寫入</div>';
}

/* ================================================================
   甘特圖
   ================================================================ */
function gFilter(){
  var q=M.g.q.trim().toLowerCase(), sts=M.g.st;
  return tasks().filter(function(t){
    if(!(t.s||t.e))return false;
    if(M.g.over){ if(t.st!=='逾期')return false; }
    else if(sts){ if(!sts[t.st])return false; }
    else if(t.st==='已完成')return false;
    if(q&&String((t.p||'')+' '+(t.nf||'')+' '+(t.n||'')+' '+(t.o||'')).toLowerCase().indexOf(q)<0)return false;
    return true;
  });
}
function dayW(){var W=Math.min(window.innerWidth||390,560);return M.g.span==='2w'?Math.max(24,Math.floor((W-26)/14)):Math.max(10,Math.floor((W-26)/31));}
function ganttHTML(){
  var all=tasks(), ovN=all.filter(function(t){return t.st==='逾期';}).length;
  var h=hd('甘特圖','');
  if(mode()==='edit')h+='<button type="button" class="m-ai" data-act="ai"><span class="ic">'+IC.spark+'</span><span class="tx"><b>交辦轉任務（AI）</b><small>貼上 LINE／Email，拆成步驟並排入</small></span>'+IC.next+'</button>';
  var stl=M.g.st?Object.keys(M.g.st).length:0;
  h+='<div class="m-gf"><button type="button" class="m-cb'+(M.g.qOpen||M.g.q?' on':'')+'" data-act="gq" aria-label="搜尋">'+IC.search+'</button>'
    +'<button type="button" class="m-cb red'+(M.g.over?' on':'')+'" data-act="gover" aria-pressed="'+M.g.over+'">只看逾期 <b>'+ovN+'</b></button>'
    +'<button type="button" class="m-cb'+(stl?' on':'')+'" data-act="gst" aria-haspopup="menu">狀態'+(stl?'（'+stl+'）':'')+' ▾</button>'
    +'<div class="m-seg" role="group" aria-label="時間範圍"><button type="button" data-span="2w" class="'+(M.g.span==='2w'?'on':'')+'">2週</button><button type="button" data-span="mon" class="'+(M.g.span==='mon'?'on':'')+'">月</button></div></div>';
  if(M.g.qOpen||M.g.q)h+='<div class="m-q"><input type="search" data-keep="gq" data-gq="1" placeholder="搜尋專案、子任務、負責人" value="'+esc(M.g.q)+'" aria-label="搜尋"></div>';
  var list=gFilter();
  if(!list.length)return h+'<div class="m-empty">'+(M.g.q||M.g.over||stl?'沒有符合條件的任務':'目前沒有未完成的任務')+'</div>';
  var by={}, order=[];
  list.forEach(function(t){ if(!by[t.p]){by[t.p]=[];order.push(t.p);} by[t.p].push(t); });
  order.sort(function(a,b){var oa=by[a].some(function(t){return t.st==='逾期';})?0:1, ob=by[b].some(function(t){return t.st==='逾期';})?0:1;
    var sa=by[a].map(function(t){return t.s||t.e;}).sort()[0], sb=by[b].map(function(t){return t.s||t.e;}).sort()[0]; return oa-ob||String(sa).localeCompare(String(sb));});
  var T=TD(), mn=list.map(function(t){return t.s||t.e;}).sort()[0], mx=list.map(function(t){return t.e||t.s;}).sort().slice(-1)[0];
  var from=ad(T,-7); if(dv(mn)<dv(from))from=dv(mn)<dv(ad(T,-45))?ad(T,-45):mn;
  var to=ad(T,30); if(dv(mx)>dv(to))to=dv(mx)>dv(ad(T,120))?ad(T,120):mx;
  from=ad(from,-1); to=ad(to,2);
  var W=dayW(), n=days(from,to)+1, X=function(d){return days(from,d)*W;};
  M.g.from=from; M.g.W=W;
  var hd2='', bg='';
  for(var i=0;i<n;i++){var d=ad(from,i), wd=wdOf(d), off=C().isOff(d), m1=d.slice(8,10)==='01';
    hd2+='<div style="width:'+W+'px" class="'+(off?'we':'')+(d===T?' td':'')+(m1?' m1':'')+'"'+(m1?' data-m="'+(+d.slice(5,7))+'月"':'')+'>'+(W>=20||wd===1||d===T?'<span>'+WD[wd]+'</span><b>'+(+d.slice(8,10))+'</b>':'')+'</div>';
    if(off)bg+='<div class="m-gstripe" style="left:'+(i*W)+'px;width:'+W+'px"></div>';}
  var rows='';
  order.forEach(function(p){
    var ts=by[p].sort(function(a,b){return String(a.s||a.e).localeCompare(String(b.s||b.e));}), ov=ts.filter(function(t){return t.st==='逾期';}).length;
    rows+='<div class="m-gp"><span class="lbl"><i class="m-dot" style="background:'+(ov?'#B43E32':stc(worst(ts.map(function(t){return t.st;}))).c)+'"></i>'+esc(shortName(p))+(ov?'<span class="fl">逾期 '+ov+'</span>':'')+'</span></div>';
    ts.forEach(function(t){
      var s=t.s||t.e, e=t.e||t.s; if(dv(e)<dv(s))e=s;
      var cs=s, ce=e; if(dv(cs)<dv(from))cs=from; if(dv(ce)>dv(to))ce=to;
      var L=X(cs), Wd=(days(cs,ce)+1)*W-2, c=stc(t.st), g=Math.max(0,Math.min(100,+t.g||0)), ti=(FULL.t||[]).indexOf(t);
      var dash=!!(t.sFill||t.eFill||!t.s||!t.e);
      rows+='<div class="m-gt"><div class="tlw" style="left:'+Math.max(0,L)+'px"><span class="tl">'+esc(t.n||t.nf)+'</span></div>'
        +'<div class="gb'+(dash?' dash':'')+'" data-ti="'+ti+'" style="left:'+L+'px;width:'+Math.max(8,Wd)+'px;background:'+c.c+';color:'+c.c+'" role="button" tabindex="0" aria-label="'+esc((t.n||t.nf)+'，'+mdw(s)+' 到 '+mdw(e)+'，'+t.st)+'"><span class="f" style="width:'+g+'%"></span></div></div>';
    });
  });
  h+='<div class="m-gw" id="mgw"><div class="m-gin" style="width:'+(n*W)+'px"><div class="m-gh">'+hd2+'</div>'+bg
    +'<div class="m-gtoday" style="left:'+(X(T)+W/2-1)+'px"></div><div class="m-grows">'+rows+'</div></div></div>';
  if(mode()==='edit')h+='<div class="m-ghint">長按長條 0.4 秒可以拖曳改期；兩端可以拉長縮短。點一下看詳細</div>';
  return h;
}
function ganttAfter(){
  var w=$('#mgw'); if(!w)return;
  if(M.g.sl!=null)w.scrollLeft=M.g.sl; else{ w.scrollLeft=Math.max(0,days(M.g.from,TD())*M.g.W-M.g.W*(M.g.span==='2w'?3:5)); M.g.sl=w.scrollLeft; }
  w.addEventListener('scroll',function(){M.g.sl=w.scrollLeft;},{passive:true});
  w.addEventListener('touchstart',gTS,{passive:true}); w.addEventListener('touchmove',gTM,{passive:false});
  w.addEventListener('touchend',gTE); w.addEventListener('touchcancel',gCancel);
  w.addEventListener('mousedown',gMD); w.addEventListener('contextmenu',function(e){if(e.target.closest('.gb'))e.preventDefault();});
}
/* 長按拖曳 */
function canDrag(t){return mode()==='edit'&&t&&t.st!=='已完成'&&t.stp!==C().CLOSE_STEP&&(t.s||t.e);}
function gStart(bar,x,y){
  var t=(FULL.t||[])[+bar.dataset.ti]; if(!canDrag(t))return;
  M.drag={bar:bar,t:t,x0:x,y0:y,active:false,orig:{s:t.s||t.e,e:t.e||t.s},left:parseFloat(bar.style.left),width:parseFloat(bar.style.width),delta:0,res:null,
    timer:setTimeout(gActivate,400)};
}
function gActivate(){
  var d=M.drag; if(!d)return; d.active=true;
  try{navigator.vibrate&&navigator.vibrate(15);}catch(e){}
  var r=d.bar.getBoundingClientRect(), off=d.x0-r.left;
  d.zone=r.width<44?'m':(off<=18?'l':(off>=r.width-18?'r':'m'));
  d.bar.classList.add('lift'); document.body.classList.add('m-dragging');
  var tip=document.createElement('div'); tip.className='m-dtip'; tip.setAttribute('role','status'); document.body.appendChild(tip); d.tip=tip; gMove(d.x0);
}
function moveKeep(s,e,ns){var n=C().wdCount(s,e), ne=n>=1?C().wdAdd(ns,n-1):ad(ns,Math.max(0,days(s,e))); if(n>=1&&C().isOff(ns))ne=C().wdAdd(ns,n); return ne;}
function gMove(x){
  var d=M.drag; if(!d||!d.active)return;
  var W=M.g.W, delta=Math.round((x-d.x0)/W), o=d.orig, t=d.t, fill=!!(t.sFill||t.eFill), s=o.s, e=o.e;
  if(d.zone==='m'){s=ad(o.s,delta); e=fill?s:moveKeep(o.s,o.e,s);}
  else if(d.zone==='l'){s=ad(o.s,delta); if(dv(s)>dv(o.e))s=o.e;}
  else {e=ad(o.e,delta); if(dv(e)<dv(o.s))e=o.s;}
  d.delta=delta; d.res={s:s,e:e};
  d.bar.style.left=(days(M.g.from,s)*W)+'px'; d.bar.style.width=Math.max(8,(days(s,e)+1)*W-2)+'px';
  var txt=d.zone==='m'?(mdw(s)+' → '+mdw(e)):(d.zone==='l'?'開始 '+mdw(o.s)+' → '+mdw(s):'完成 '+mdw(o.e)+' → '+mdw(e));
  if(d.tip)d.tip.innerHTML=esc(txt)+'<small>'+(d.zone==='m'?'整段平移':'只改'+(d.zone==='l'?'開始日':'預計完成日'))+'・放開後先進暫存</small>';
}
function gEnd(){
  var d=M.drag; M.drag=null; if(!d)return; clearTimeout(d.timer);
  if(!d.active)return;
  M.noclick=Date.now();
  document.body.classList.remove('m-dragging'); if(d.tip)d.tip.remove(); d.bar.classList.remove('lift');
  var t=d.t, r=d.res;
  if(!r||(r.s===d.orig.s&&r.e===d.orig.e)){render();return;}
  var before={s:t.s,e:t.e,sFill:t.sFill,eFill:t.eFill,sBad:t.sBad,eBad:t.eBad,nd:t.nd};
  if(d.zone==='m'&&(t.sFill||t.eFill)){t.s=r.s;t.e=r.s;} else {t.s=r.s;t.e=r.e;t.sFill=false;t.eFill=false;}
  t.sBad=null; t.eBad=null; t.nd=false;
  M.undo={t:t,before:before};
  refreshData(); undoToast('已改期 '+md(before.s||before.e)+(before.e&&before.e!==before.s?'–'+md(before.e):'')+' → '+md(t.s)+(t.e!==t.s?'–'+md(t.e):''));
}
function gCancel(){var d=M.drag; M.drag=null; if(!d)return; clearTimeout(d.timer); if(d.active){document.body.classList.remove('m-dragging'); if(d.tip)d.tip.remove(); render();}}
function gTS(e){var b=e.target.closest('.gb'); if(!b||e.touches.length!==1)return; gStart(b,e.touches[0].clientX,e.touches[0].clientY);}
function gTM(e){var d=M.drag; if(!d)return; var p=e.touches[0];
  if(!d.active){ if(Math.abs(p.clientX-d.x0)>8||Math.abs(p.clientY-d.y0)>8){clearTimeout(d.timer);M.drag=null;} return; }
  e.preventDefault(); gMove(p.clientX);}
function gTE(){gEnd();}
function gMD(e){ if(e.button!==0)return; var b=e.target.closest('.gb'); if(!b)return; gStart(b,e.clientX,e.clientY); if(!M.drag)return;
  var mv=function(ev){var d=M.drag; if(!d)return; if(!d.active){if(Math.abs(ev.clientX-d.x0)>6){clearTimeout(d.timer);M.drag=null;off();}return;} ev.preventDefault(); gMove(ev.clientX);};
  var up=function(){off(); gEnd();};
  var off=function(){document.removeEventListener('mousemove',mv);document.removeEventListener('mouseup',up);};
  document.addEventListener('mousemove',mv); document.addEventListener('mouseup',up);
}
function undoToast(msg){
  var t=$('.m-undo'); if(t)t.remove();
  t=document.createElement('div'); t.className='v19-toast m-undo'; t.setAttribute('role','status');
  t.innerHTML=esc(msg)+'　<button type="button" style="background:none;border:0;color:#F6D58E;font-weight:700;padding:0 4px;font:inherit;cursor:pointer;text-decoration:underline">復原</button>';
  document.body.appendChild(t);
  t.querySelector('button').onclick=function(){var u=M.undo; if(u){Object.assign(u.t,u.before); M.undo=null; refreshData(); toast('已復原');} t.remove();};
  setTimeout(function(){if(t.parentNode)t.remove();},5200);
}
function refreshData(){ try{F().refresh();}catch(e){ try{window.refreshAll();}catch(x){} } soon(); }

/* 小卡 */
function taskHTML(t){
  var s=t.s||t.e, e=t.e||t.s, ents=[]; try{ents=window.V17WR.parseWR(t);}catch(x){}
  var last=ents[ents.length-1], g=Math.max(0,Math.min(100,Math.round((+t.g||0)/10)*10)), ed=mode()==='edit';
  var wdN=(s&&e)?C().wdCount(s,e):0;
  return '<div class="nav"><h3>'+esc(t.n||t.nf)+'</h3><button type="button" data-sh="close" aria-label="關閉">✕</button></div>'
    +'<div style="font-size:12.5px;color:#726963;margin-top:2px">'+esc(dispName(t.p))+(t.o?'・'+esc(t.o):'')+'</div>'
    +'<div class="m-card2"><div class="per">'+(s?mdw(s)+(e&&e!==s?' – '+mdw(e):''):'未排日期')+(wdN?' <small style="font-weight:400;color:#726963;font-size:12px">'+wdN+' 個工作天</small>':'')+'</div>'
    +'<div style="margin-top:6px">'+tag(t.st)+'</div>'
    +(last?'<div class="lr"><small>最新回報'+(last.date?'・'+md(last.date):'')+'</small>'+esc(last.text)+'</div>':'<div class="lr"><small>最新回報</small>還沒有回報</div>')
    +'<div class="m-prog"><div class="lb"><span>進度</span><b data-pv>'+(+t.g||0)+'%</b></div>'
    +(ed?'<input type="range" min="0" max="100" step="10" value="'+g+'" data-prog="'+(FULL.t||[]).indexOf(t)+'" aria-label="進度">'
      +'<div class="ticks"><span>0</span><span>50</span><span>100</span></div>'
      +(t.st!=='已完成'?'<button type="button" class="ok" data-act="done100" data-ti="'+(FULL.t||[]).indexOf(t)+'">✓ 完成 100%</button>':''):'')
    +'</div></div>';
}
function setProg(t,v){
  if(!t)return; v=Math.max(0,Math.min(100,+v||0));
  t.g=v; t.gBlank=false; t.gTxt=null;
  if(v>=100&&!t.fin){t.fin=TD();t.finBad=null;}
  if(v<100&&t.fin&&!(t._load&&t._load.fin))t.fin=null;
  refreshData();
}

/* ================================================================
   底部卡片
   ================================================================ */
function openSheet(s){M.sheet=s; sheetRender(false);}
function closeSheet(){M.sheet=null; var b=$('.m-back'); if(b)b.remove();}
function sheetRender(refresh){
  var s=M.sheet; if(!s)return;
  var b=$('.m-back');
  if(!b){ if(refresh)return;
    b=document.createElement('div'); b.className='m-back v19-back'; b.innerHTML='<section class="m-sheet" role="dialog" aria-modal="true"></section>';
    document.body.appendChild(b);
    b.addEventListener('click',function(e){ if(e.target===b){closeSheet();return;} sheetClick(e); });
    b.addEventListener('input',onInput); b.addEventListener('change',sheetChange); b.addEventListener('keydown',onKey);
    b.addEventListener('touchstart',swS,{passive:true}); b.addEventListener('touchend',swE,{passive:true});
    b.observer=new MutationObserver(function(){ if(!document.body.contains(b))M.sheet=null; });
  }
  var sh=b.querySelector('.m-sheet'), y=sh.scrollTop, html='<div class="grab" aria-hidden="true"></div>';
  if(s.k==='day')html+=dayHTML(s.day);
  else if(s.k==='land')html+=landHTML(s.day,s.tab);
  else if(s.k==='task'){var t=(FULL.t||[])[s.ti]; if(!t){closeSheet();return;} html+=taskHTML(t);}
  else if(s.k==='notes')html+=notesHTML();
  else if(s.k==='gst')html+=gstHTML();
  sh.innerHTML=html; sh.setAttribute('data-k',s.k); sh.scrollTop=y;
  sh.setAttribute('aria-label',{day:'當天',land:'排入／啟動',task:'任務',notes:'主管意見',gst:'狀態'}[s.k]||'');
  if(s.k==='land'){ var dp=sh.querySelector('.m-dp'); try{window.FLOWAPI.wire(dp);}catch(e){} }
  if(!refresh){var f=sh.querySelector('button,[tabindex]'); if(f)try{f.focus({preventScroll:true});}catch(e){}}
}
function sheetChange(e){
  var r=e.target.closest('[data-prog]'); if(r){setProg((FULL.t||[])[+r.dataset.prog],r.value);return;}
  var g=e.target.closest('[data-gstk]'); if(g){var o=M.g.st||{}; if(g.checked)o[g.dataset.gstk]=1; else delete o[g.dataset.gstk]; M.g.st=Object.keys(o).length?o:null; M.g.over=false; render(); return;}
  if(e.target.closest('.m-dp'))setTimeout(function(){if(M.sheet&&M.sheet.k==='land')sheetRender(true);},40);
}
function sheetClick(e){
  var x=e.target.closest('[data-sh]');
  if(x){ var k=x.dataset.sh; if(k==='close'){closeSheet();return;}
    if(k==='day'){M.sheet.day=ad(M.sheet.day,+x.dataset.d); M.cal.pick=M.sheet.day; sheetRender(true); soon(); return;} }
  var lt=e.target.closest('[data-ltab]'); if(lt){M.sheet.tab=lt.dataset.ltab; sheetRender(true); return;}
  if(e.target.closest('.m-dp')){ setTimeout(function(){if(M.sheet&&M.sheet.k==='land')sheetRender(true);},40); return; }
  onClick(e);
}
function gstHTML(){
  var cur=M.g.st||{};
  return '<div class="nav"><h3>只看這些狀態</h3><button type="button" data-sh="close" aria-label="關閉">✕</button></div>'
    +['逾期','進行中','等待中','未開始','暫停','已完成'].map(function(s){var c=stc(s);return '<label class="m-it" style="align-items:center"><input type="checkbox" data-gstk="'+s+'"'+(cur[s]?' checked':'')+' style="width:20px;height:20px;accent-color:'+c.c+'"><span class="b"><b style="color:'+c.c+'">'+s+'</b></span></label>';}).join('')
    +'<div class="cta"><button type="button" class="sb" data-act="gstclr">全部清除（看未完成）</button><button type="button" class="pb" data-sh="close">好</button></div>';
}

/* ---------------- 主管意見（擁有者的清單；電腦版也用這個） ---------------- */
function notesHTML(){
  var list=(M.notes||[]).filter(function(x){return !x.fromOwner;}).sort(function(a,b){return a.at<b.at?1:-1;});
  var h='<div class="nav"><h3>主管意見<small>'+list.length+' 則・'+list.filter(function(x){return !x.read;}).length+' 則未讀</small></h3><button type="button" data-sh="close" aria-label="關閉">✕</button></div><div class="m-nlist">';
  if(!list.length)h+='<div class="m-empty">還沒有主管意見</div>';
  list.forEach(function(x){
    var reps=(M.notes||[]).filter(function(r){return r.fromOwner&&r.viewer===x.viewer&&r.p===x.p&&r.at>=x.at;}).sort(function(a,b){return a.at<b.at?-1:1;});
    h+='<div class="grp">'+esc(dispName(x.p)||'（沒有指定專案）')+(x.step?'・'+esc(x.step):'')+'</div>'+noteOwner(x).replace('class="ac">','class="ac"><button type="button" class="cv" data-act="gopj" data-p="'+esc(x.p)+'">看專案</button>');
    reps.forEach(function(r){h+=noteOwner(r);});
  });
  return h+'</div>';
}
function openNotes(){ readMark((M.notes||[]).filter(function(x){return !x.fromOwner&&!x.read;}).map(function(x){return x.id;})); openSheet({k:'notes'}); }
function readMark(ids){ ids.forEach(function(i){M.readQ[i]=1;}); readSoon(); }
function readSoon(){
  clearTimeout(M.rq);
  if(M.on){ // 打開中的卡片：有未讀就標已讀
    $$('#v19m .m-card[data-pk]').forEach(function(c){
      if(M.pop!==c.dataset.pk||!c.classList.contains('m-full'))return; var inst=null; insts().forEach(function(i){if(i.key===c.dataset.pk)inst=i;}); if(!inst)return;
      (M.notes||[]).forEach(function(x){ if(x.p===inst.name&&!x.read&&(isOwner()?!x.fromOwner:x.fromOwner))M.readQ[x.id]=1; });
    });
  }
  if(!Object.keys(M.readQ).length||mode()==='preview')return;
  M.rq=setTimeout(function(){
    var ids=Object.keys(M.readQ); M.readQ={};
    V().api('read',{ids:ids}).then(function(r){ if(r&&r.ok&&r.notes){setNotes(r.notes,true);} }).catch(function(){});
  },1800);
}
function setNotes(n,quiet){ M.notes=n||[]; if(V())V().setNotes(M.notes); if(M.on){ if(quiet){var b=$('#v19m .m-note-bn'); if(b){var t=document.createElement('div');t.innerHTML=noteBanner();var nb=t.firstChild; if(nb)b.replaceWith(nb); else b.remove();}} else soon(); } if(M.sheet&&M.sheet.k==='notes')sheetRender(true); }

/* ================================================================
   事件
   ================================================================ */
function instByKey(k){var r=null; insts().forEach(function(i){if(i.key===k)r=i;}); return r;}
function onInput(e){var el=e.target; if(el.dataset&&el.dataset.keep){M.draft[el.dataset.keep]=el.value;} if(el.dataset&&el.dataset.gq){M.g.q=el.value; clearTimeout(M.qt); M.qt=setTimeout(render,250);}
  if(el.matches&&el.matches('[data-prog]')){var o=el.closest('.m-prog').querySelector('[data-pv]'); if(o)o.textContent=el.value+'%';}}
function onChangeEv(e){var s=e.target.closest('[data-to]'); if(s){M.draft['to-'+s.dataset.to]=s.value;}}
function onKey(e){
  if(e.key!=='Enter'||e.isComposing)return;
  var el=e.target; if(!el.dataset)return;
  if(el.dataset.wr){e.preventDefault();addWr(el.dataset.wr);}
  else if(el.dataset.nt){e.preventDefault();sendNote(el.dataset.nt);}
  else if(el.dataset.rp){e.preventDefault();sendReply(el.dataset.rp);}
}
function onClick(e){
  if(Date.now()-M.noclick<350){e.preventDefault();return;}
  var t=e.target;
  if(t.classList&&t.classList.contains('m-pop-back')){closePop();return;}
  var pg=t.closest('[data-pg]'); if(pg){ if(M.page!==pg.dataset.pg){M.page=pg.dataset.pg; M.pop=null; keep(); M.g.sl=null; closeSheet(); render(); window.scrollTo(0,0);} return; }
  var tl=t.closest('[data-tile]'); if(tl){M.tile=M.tile===tl.dataset.tile?null:tl.dataset.tile; render(); return;}
  var stp=t.closest('[data-step]'); if(stp){var c=stp.closest('[data-pk]'); M.sel[c.dataset.pk]=+stp.dataset.step; render(); return;}
  var cm=t.closest('[data-cmode]'); if(cm){M.cal.mode=cm.dataset.cmode; keep(); M._sp=null; render(); return;}
  var dy=t.closest('[data-day]'); if(dy&&!t.closest('[data-act]')){M.cal.pick=dy.dataset.day; openSheet({k:'day',day:dy.dataset.day}); render(); return;}
  var sp=t.closest('[data-span]'); if(sp){M.g.span=sp.dataset.span; keep(); M.g.sl=null; render(); return;}
  var gb=t.closest('.gb'); if(gb){openSheet({k:'task',ti:+gb.dataset.ti}); return;}
  var a=t.closest('[data-act]'); if(!a)return;
  var act=a.dataset.act, pk=a.closest('[data-pk]'), key=pk?pk.dataset.pk:null;
  switch(act){
    case 'save': V().save(); break;
    case 'menu': menu(a); break;
    case 'logout': V().logout(); break;
    case 'sub': if(window.V19SUB)window.V19SUB.open(); break;
    case 'endprev': location.reload(); break;
    case 'swacc': V().switchAcc(); break;
    case 'card': var sa=t.closest('[data-si]'); openPop(key,sa?+sa.dataset.si:null); break;
    case 'popclose': closePop(); break;
    case 'donefold': M.doneOpen=!M.doneOpen; render(); break;
    case 'addwr': addWr(key); break;
    case 'sendnt': sendNote(key); break;
    case 'snooze': snooze(key); break;
    case 'rp': M.reply=a.dataset.id; if(M.sheet)sheetRender(true); else render(); setTimeout(function(){var i=document.querySelector('[data-rp="'+a.dataset.id+'"]'); if(i)i.focus();},30); break;
    case 'rpx': M.reply=null; if(M.sheet)sheetRender(true); else render(); break;
    case 'sendrp': sendReply(a.dataset.id); break;
    case 'conv': conv(a.dataset.id); break;
    case 'gopj': goProj(a.dataset.p); break;
    case 'notes': openNotes(); break;
    case 'jumpreply': jumpReply(); break;
    case 'mon': M.cal.mon=+a.dataset.d?monAdd(monOf(),+a.dataset.d):null; M._sp=null; render(); break;
    case 'cdone': M.cal.done=!M.cal.done; M._sp=null; render(); break;
    case 'land': openSheet({k:'land',day:a.dataset.day||M.cal.pick||TD(),tab:'land'}); break;
    case 'ai': var b=document.getElementById('v9AiBtn'); if(b)b.click(); else toast('AI 功能還在載入，請稍後再按'); break;
    case 'gq': M.g.qOpen=!M.g.qOpen; if(!M.g.qOpen)M.g.q=''; render(); setTimeout(function(){var i=$('[data-gq]'); if(i)i.focus();},30); break;
    case 'gover': M.g.over=!M.g.over; if(M.g.over)M.g.st=null; render(); break;
    case 'gst': openSheet({k:'gst'}); break;
    case 'gstclr': M.g.st=null; M.g.over=false; render(); sheetRender(true); break;
    case 'done100': setProg((FULL.t||[])[+a.dataset.ti],100); toast('已標完成 100%，記得按「儲存」'); closeSheet(); break;
  }
}
function curNode(key){var inst=instByKey(key); if(!inst)return null; var ns=nodesOf(inst); return {inst:inst,ns:ns,n:ns[selIdx(inst,ns)]};}
function addWr(key){
  var x=curNode(key); if(!x||!x.n)return; var dk='wr-'+key, txt=String(M.draft[dk]||'').trim();
  var inp=$('[data-wr="'+(window.CSS&&CSS.escape?CSS.escape(key):key)+'"]'); if(!txt&&inp)txt=inp.value.trim();
  if(!txt){if(inp)inp.focus();return;}
  var ts=(x.n.tasks||[]).filter(real), open=ts.filter(function(t){return t.st!=='已完成';}), tgt=open.length?open:ts;
  var t=tgt[0], to=M.draft['to-'+key]; if(to!=null&&(FULL.t||[])[+to]&&tgt.indexOf((FULL.t||[])[+to])>=0)t=(FULL.t||[])[+to];
  if(!t)return;
  var go=function(){
    var cur=String(t.wr||'').replace(/\s+$/,''); t.wr=(cur?cur+'\n':'')+mmdd(TD())+' '+txt;
    M.draft[dk]=''; delete M.conv[key]; refreshData(); toast('已加入回報，記得按「儲存」');
  };
  if(M.conv[key]){ var d=V().dlg('<h2>轉成工作回報</h2><p style="margin:8px 0 0;line-height:1.7">這則回報<b>所有主管都看得到</b>。內容：</p><pre class="v19-pre">'+esc(mmdd(TD())+' '+txt)+'</pre><div class="v19-btns row"><button type="button" class="v19-b mute" data-x>再改一下</button><button type="button" class="v19-b pri" data-ok data-focus>加入回報</button></div>',{sm:true});
    d.el.querySelector('[data-x]').onclick=d.close; d.el.querySelector('[data-ok]').onclick=function(){d.close();go();}; return; }
  go();
}
function snooze(key){var x=curNode(key); if(!x||!x.n||x.n.x)return; try{window.V17DASH.snooze(x.inst,x.n);}catch(e){toast('今日暫緩沒有完成：'+(e.message||e));} soon();}
function sendNote(key){
  var inst=instByKey(key); if(!inst)return; var dk='nt-'+key, txt=String(M.draft[dk]||'').trim();
  if(!txt){var i=$('[data-nt]'); if(i)i.focus(); return;}
  if(mode()==='preview'){toast('預覽模式：意見不會送出');return;}
  var x=curNode(key), n=x&&x.n, t=n&&(n.tasks||[]).filter(real)[0];
  var btn=$('[data-pk="'+(window.CSS&&CSS.escape?CSS.escape(key):key)+'"] [data-act="sendnt"]'); if(btn)btn.disabled=true;
  V().api('note',{p:inst.name,step:stepLabel(n),sub:t?(t.n||t.nf):'',text:txt}).then(function(r){
    if(!r||!r.ok)throw new Error(V().errText(r));
    M.draft[dk]=''; setNotes(r.notes); toast('已送出，只有'+(M.owner||'擁有者')+'看得到');
  }).catch(function(e){toast('沒有送出：'+(e.message||e),5000); if(btn)btn.disabled=false;});
}
function sendReply(id){
  var x=(M.notes||[]).filter(function(n){return n.id===id;})[0]; if(!x)return;
  var dk='rp-'+id, txt=String(M.draft[dk]||'').trim(); if(!txt){var i=$('[data-rp="'+id+'"]'); if(i)i.focus(); return;}
  V().api('reply',{to:x.viewer,p:x.p,step:x.step,sub:x.sub,text:txt}).then(function(r){
    if(!r||!r.ok)throw new Error(V().errText(r));
    M.draft[dk]=''; M.reply=null; setNotes(r.notes); toast('已回覆 '+x.name+'（只有他看得到）');
  }).catch(function(e){toast('沒有送出：'+(e.message||e),5000);});
}
function goProj(p,prefill){
  var inst=null; insts().forEach(function(i){if(i.name===p)inst=i;});
  if(!inst){toast('找不到這個專案（可能已改名）');return null;}
  closeSheet(); if(!M.on){setPref('m');V().refreshUI();}
  M.page='ov'; keep(); M.tile=null; M.pop=inst.key; if(prefill!=null){M.draft['wr-'+inst.key]=prefill;M.conv[inst.key]=1;}
  render();
  setTimeout(function(){var c=$('.m-pop .m-full[data-pk="'+(window.CSS&&CSS.escape?CSS.escape(inst.key):inst.key)+'"]'); if(c){var i=c.querySelector('[data-wr]'); if(prefill!=null&&i)i.focus({preventScroll:true});}},60);
  return inst;
}
function conv(id){
  var x=(M.notes||[]).filter(function(n){return n.id===id;})[0]; if(!x)return;
  var body=noteParts(x.text).body.trim();
  if(!M.on){ convDesktop(x,body); return; }
  goProj(x.p,body);
}
function convDesktop(x,body){
  var inst=null; insts().forEach(function(i){if(i.name===x.p)inst=i;}); if(!inst){toast('找不到這個專案（可能已改名）');return;}
  var ts=inst.tasks.filter(real), open=ts.filter(function(t){return t.st!=='已完成';}), t=(open.length?open:ts)[0]; if(!t)return;
  var d=V().dlg('<h2>轉成工作回報</h2><p style="margin:6px 0 0">寫到「'+esc(t.n||t.nf)+'」。這則回報<b>所有主管都看得到</b>，請先改寫：</p><textarea class="v19-ta" style="width:100%;min-height:90px;margin-top:8px;font:inherit;padding:8px;border-radius:10px;border:1px solid #DED5C8">'+esc(body)+'</textarea>'
    +'<div class="v19-btns row"><button type="button" class="v19-b mute" data-x>取消</button><button type="button" class="v19-b pri" data-ok>加入回報</button></div>');
  d.el.querySelector('[data-x]').onclick=d.close;
  d.el.querySelector('[data-ok]').onclick=function(){var v=d.el.querySelector('textarea').value.trim(); if(!v)return; d.close(); closeSheet();
    var cur=String(t.wr||'').replace(/\s+$/,''); t.wr=(cur?cur+'\n':'')+mmdd(TD())+' '+v; refreshData(); toast('已加入回報，記得按「儲存」');};
}
function jumpReply(){var x=(M.notes||[]).filter(function(n){return n.fromOwner&&!n.read;})[0]; if(x)goProj(x.p);}

/* 左右滑：月份、當天、步驟 */
var SW=null;
function swS(e){ if(e.touches.length!==1||M.drag)return; var z=e.target.closest('[data-swipe],.m-sheet[data-k="day"]'); if(!z)return; SW={x:e.touches[0].clientX,y:e.touches[0].clientY,z:z,t:Date.now()}; }
function swE(e){
  var s=SW; SW=null; if(!s||M.drag)return; var p=e.changedTouches[0], dx=p.clientX-s.x, dy=p.clientY-s.y;
  if(Math.abs(dx)<60||Math.abs(dx)<Math.abs(dy)*1.6||Date.now()-s.t>800)return;
  var dir=dx<0?1:-1, z=s.z;
  if(z.classList.contains('m-sheet')){ if(M.sheet&&M.sheet.k==='day'){M.sheet.day=ad(M.sheet.day,dir);M.cal.pick=M.sheet.day;sheetRender(true);soon();} return; }
  var k=z.dataset.swipe;
  if(k==='mon'){M.cal.mon=monAdd(monOf(),dir);M._sp=null;render();}
  else if(k==='step'){var c=z.closest('[data-pk]'); if(!c)return; var x=curNode(c.dataset.pk); if(!x)return; var i=selIdx(x.inst,x.ns)+dir; if(i<0||i>=x.ns.length)return; M.sel[c.dataset.pk]=i; render();}
}

/* ---------------- 選單 ---------------- */
function closeMenu(){var m=$('.m-menu'); if(m)m.remove();}
function menu(el){
  if($('.m-menu')){closeMenu();return;}
  var s=st(), me=s.me||{}, ed=mode()==='edit', th=document.documentElement.dataset.theme||'fox';
  var m=document.createElement('div'); m.className='m-menu'; m.setAttribute('role','menu');
  var link=function(u,t){return u?'<a href="'+esc(u)+'" target="_blank" rel="noopener" role="menuitem">'+t+'</a>':'';};
  m.innerHTML='<div class="hd">'+esc(me.name||'')+'　'+esc(me.email||'')+'<br>'+(mode()==='preview'?'預覽檢視模式':(ed?'編輯模式':'檢視模式'))+'</div>'
    +'<div class="th">配色'+[['fox','#9C443A','狐'],['tiger','#E5AB48','虎'],['rabbit','#49638F','兔']].map(function(x){return '<button type="button" data-th="'+x[0]+'" class="'+(th===x[0]?'on':'')+'" style="background:'+x[1]+'" aria-label="'+x[2]+'"></button>';}).join('')+'</div>'
    +'<button type="button" data-m="reload" role="menuitem">重新讀取試算表</button>'
    +(ed?'<button type="button" data-m="review" role="menuitem">看未儲存清單</button>':'')
    +(ed&&(M.notes||[]).length?'<button type="button" data-m="notes" role="menuitem">主管意見清單</button>':'')
    +(ed?link(s.res&&s.res.backupUrl,'下載備份（.xlsx）')+link(s.res&&s.res.sheetUrl,'打開 Google 試算表'):'')
    +(ed?'<button type="button" data-m="desk" role="menuitem">切到電腦版</button>':'')
    +(mode()==='preview'?'<button type="button" data-m="swacc" role="menuitem">換主管帳號登入</button><button type="button" data-m="endprev" role="menuitem">結束預覽</button>':'<button type="button" data-m="logout" role="menuitem">登出</button>');
  document.body.appendChild(m);
  var r=el.getBoundingClientRect(); m.style.top=Math.min(r.bottom+6,window.innerHeight-m.offsetHeight-10)+'px'; m.style.left=Math.max(8,Math.min(window.innerWidth-m.offsetWidth-8,r.right-m.offsetWidth))+'px';
  m.addEventListener('click',function(e){
    var tb=e.target.closest('[data-th]'); if(tb){var d=document.querySelector('.thdot[data-th="'+tb.dataset.th+'"]'); if(d)d.click(); else document.documentElement.dataset.theme=tb.dataset.th; closeMenu(); return;}
    var b=e.target.closest('[data-m]'); if(!b){if(e.target.closest('a'))closeMenu();return;} closeMenu();
    var k=b.dataset.m;
    if(k==='swacc'){V().switchAcc();return;}
    if(k==='reload')V().reload(); else if(k==='review')V().openReview(); else if(k==='notes')openNotes();
    else if(k==='desk'){setPref('d');sync();V().refreshUI();} else if(k==='logout')V().logout(); else if(k==='endprev')location.reload();
  });
  setTimeout(function(){document.addEventListener('click',function h(e){ if(!m.contains(e.target)){closeMenu();document.removeEventListener('click',h,true);} },true);},0);
}

/* ---------------- 對外 ---------------- */
window.V19M={openProj:function(key,no){
    var inst=instByKey(key); if(!inst)return false;
    var ns=nodesOf(inst), si=null; ns.forEach(function(n,i){ if(si==null&&!n.x&&no!=null&&String(n.tp.no)===String(no))si=i; });
    closeSheet(); M.page='ov'; M.tile=null; keep(); window.scrollTo(0,0); openPop(key,si);
    return true;
  }, openTask:function(ti){
    var t=(FULL.t||[])[ti]; if(!t)return;
    M.pop=null; M.page='gantt'; keep(); closeSheet(); render(); window.scrollTo(0,0);
    setTimeout(function(){
      var b=$('#v19m .gb[data-ti="'+ti+'"]');
      if(b){ try{b.scrollIntoView({block:'center',inline:'center'});}catch(e){} b.classList.add('v19-flash'); setTimeout(function(){b.classList.remove('v19-flash');},1600); }
      setTimeout(function(){ openSheet({k:'task',ti:ti}); },b?520:60);
    },120);
  }, loaded:function(res){ M.notes=(res&&res.notes)||M.notes||[]; if(res&&res.owner)M.owner=res.owner; loadShort(); M._sp=null; sync(); if(M.on)render(); }, sync:sync, render:function(){M._sp=null;soon();}, paint:paint, soon:function(){M._sp=null;soon();}, isOn:function(){return M.on;}, setNotes:function(n){M.notes=n||[]; if(M.on)soon(); if(M.sheet&&M.sheet.k==='notes')sheetRender(true);}, notes:function(){return M.notes||[];}, openNotes:openNotes, toMobile:function(){setPref('m');sync();}, closeSheet:function(){var had=!!M.sheet; closeSheet(); return had;}, back:function(){ if(!M.on)return false; if(M.pop){closePop();return true;} if(M.page!=='ov'){M.page='ov';keep();render();window.scrollTo(0,0);return true;} return false; }, draftNote:function(){ var k=Object.keys(M.draft).filter(function(x){return x.indexOf('nt-')===0&&String(M.draft[x]).trim();})[0]; return k?k.slice(3):null; }, dropDraft:function(){ Object.keys(M.draft).forEach(function(x){if(x.indexOf('nt-')===0)M.draft[x]='';}); }, sendDraft:function(){ var k=window.V19M.draftNote(); if(k){M.page='ov';M.pop=k;sendNote(k);} }};
try{matchMedia('(max-width:760px)').addEventListener('change',function(){ if(!pref())sync(); });}catch(e){}
window.addEventListener('resize',function(){ if(M.on&&M.page==='gantt'&&!M.drag){clearTimeout(M.rz);M.rz=setTimeout(render,200);} });
var prevExp=window.V17onExp;
window.V17onExp=function(){ var r; if(prevExp)r=prevExp.apply(this,arguments); try{ if(M.on){M._sp=null;soon();} }catch(e){} return r; };
})();
