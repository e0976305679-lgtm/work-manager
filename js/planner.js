/* planner.js——本月週期任務、交辦轉任務（AI） */
/* ================================================================
   v9（依 2026-11-23 grill 共識）
   1. 流程鍵（任務主表 T 欄）＝「規則名|本期基準日」：專案名稱可以自由改，判斷「本期已排入」看流程鍵
   2. 每月週期任務：每月第一次載入跳預覽清單（本月＋上月沒排入的），勾選後一鍵生成；範圍內所有步驟都排（選配不排），
      依預估工時＋等待天數串接日期；單日到期遇假日往前、日期起跑循環遇假日往後；取消勾選的不再詢問（記在這台電腦）
   3. 新專案排入前跳命名視窗（預設 YYYYMM＋規則名＋（開始日））；甘特圖雙擊專案名稱一次改整個專案；撞名擋下
   4. 甘特圖排序：開始日新→舊（沒日期的在最上面）／名稱，一鍵切換並記住
   5. AI 交辦轉任務：Gemini（預設）／Claude／OpenAI 相容（OpenRouter、GitHub Models…）；送出前自動遮罩並預覽；
      只送類別與步驟名稱（不送 SOP、工作回報、備註）；對到類別時建議帶入整套流程；對不到放「其他·臨時交辦」第 2 步
   ================================================================ */
(function(){
'use strict';
if(window.__V9_INIT__)return; window.__V9_INIT__=true;
var C=window.CAL, APP=window.APP, F=window.FLOWAPI;
var TD=C.today, dv=C.dnum, ad=C.addD, esc=C.esc, p2=C.p2;
var V9={}; window.V9=V9;

function lsGet(k,def){try{var v=localStorage.getItem(k);return v==null?def:JSON.parse(v);}catch(e){return def;}}
function lsSet(k,v){try{localStorage.setItem(k,JSON.stringify(v));}catch(e){}}
function md(s){var d=new Date(dv(s));return (d.getMonth()+1)+'/'+d.getDate();}
function wdn(s){return '日一二三四五六'.charAt(new Date(dv(s)).getDay());}
function dayTxt(s){return s?md(s)+'（'+wdn(s)+'）':'—';}
function ym(s){return s.slice(0,4)+s.slice(5,7);}
function allTasks(){return (typeof FULL!=='undefined'&&FULL&&FULL.t)||[];}
function projTaken(nm,except){return allTasks().some(function(t){return t.p===nm&&t.p!==except;});}
function onOrBeforeWork(s){var g=0;while(C.isOff(s)&&g++<400)s=ad(s,-1);return s;}
function nextWork(s){return C.wdAdd(s,1);}
function own0(){return (APP.opts&&APP.opts.own&&APP.opts.own[0])||'';}
function refreshAll(){if(window.refreshAll)window.refreshAll();}

/* ---------------- 樣式 ---------------- */

function modal(html,wide){
  var back=document.createElement('div'); back.className='v9-back';
  back.innerHTML='<div class="v9-dlg'+(wide?' wide':'')+'" role="dialog" aria-modal="true">'+html+'</div>';
  document.body.appendChild(back);
  var prev=document.activeElement;
  back.close=function(){ if(back.parentNode)back.parentNode.removeChild(back); try{if(prev&&prev.focus)prev.focus();}catch(e){} };
  return back;
}

/* ================================================================
   命名視窗
   ================================================================ */
/* 預設名稱：YYYYMM＋規則名＋（開始日）；撞名就在日期後加「·2」 */
function defName(ruleName,day){
  var nm=ym(day)+ruleName+'（'+day+'）', seq=1;
  while(projTaken(nm)){seq++;nm=ym(day)+ruleName+'（'+day+'·'+seq+'）';}
  return nm;
}
V9.defName=defName;
V9.roundName=function(inst,day){
  var b=F.baseName(inst.name).replace(/^\d{6}/,'');
  return defName(b,day);
};
function askName(o,cb){
  var back=modal('<div class="v9-h">'+esc(o.title||'專案名稱')+'</div>'
    +'<div class="v9-s">'+esc(o.hint||'可在前綴後面加上這次的說明，例如「202612年終活動_定期舊客活動-每月13號（2026-12-14）」。')+'</div>'
    +'<div class="v9-b"><input type="text" class="v9-name" id="v9NameIn" value="'+esc(o.def||'')+'"><div class="v9-err" id="v9NameErr"></div></div>'
    +'<div class="v9-f"><button type="button" data-a="x">取消</button><span class="sp"></span><button type="button" class="primary" data-a="ok">'+esc(o.okText||'確定')+'</button></div>');
  var inp=back.querySelector('#v9NameIn'), err=back.querySelector('#v9NameErr');
  function ok(){
    var nm=inp.value.trim();
    if(!nm){err.textContent='⚠ 請輸入專案名稱。';return;}
    if(o.except!=null&&nm===o.except){back.close();return;}
    if(projTaken(nm,o.except)){err.textContent='⚠ 這個名稱已經有專案在用，請換一個（避免兩輪混在同一個專案）。';return;}
    back.close(); cb(nm);
  }
  back.querySelector('[data-a=ok]').onclick=ok;
  back.querySelector('[data-a=x]').onclick=function(){back.close();};
  back.onmousedown=function(e){if(e.target===back)back.close();};
  inp.onkeydown=function(e){if(e.key==='Enter'){e.preventDefault();ok();} if(e.key==='Escape'){e.preventDefault();back.close();}};
  inp.oninput=function(){err.textContent='';};
  setTimeout(function(){inp.focus(); var m=inp.value.match(/^\d{6}/); var at=o.caret!=null?o.caret:(m?6:inp.value.length); try{inp.setSelectionRange(at,at);}catch(e){}},0);
}
V9.askName=askName;

/* ================================================================
   甘特圖：雙擊專案名稱改名＋排序切換
   ================================================================ */
function renameProject(oldName){
  var ts=allTasks().filter(function(t){return t.p===oldName;});
  if(!ts.length)return;
  askName({title:'專案改名（'+ts.length+' 筆子任務一起改）',def:oldName,except:oldName,caret:oldName.length,
    hint:'這個專案底下所有子任務的「專案」欄都會改成新名稱；按「儲存」才會寫回檔案。'},function(nm){
    ts.forEach(function(t){t.p=nm;});
    refreshAll();
  });
}
V9.renameProject=renameProject;
function hookGantt(){
  var content=document.getElementById('content'); if(!content)return;
  content.querySelectorAll('.row.proj .pname').forEach(function(el){
    if(el.__v9)return; el.__v9=1;
    el.title=(el.getAttribute('title')||el.textContent);
    el.setAttribute('data-v9name',el.title);
    el.addEventListener('dblclick',function(ev){ev.preventDefault();ev.stopPropagation();
      var sel=window.getSelection&&window.getSelection(); try{if(sel)sel.removeAllRanges();}catch(e){}
      renameProject(el.getAttribute('data-v9name'));});
  });
}
/* 依開始日排序時，第一次看到甘特圖就自動捲到今天附近（最新的專案在上面、長條也在畫面裡） */
var wantScroll=true;
function scrollToToday(){
  if(!wantScroll)return;
  var sc=document.getElementById('scroll'); if(!sc||!sc.offsetParent||!sc.clientWidth)return;
  if(typeof LAYOUT==='undefined'||!LAYOUT||LAYOUT.tdX==null)return;
  sc.scrollLeft=Math.max(0,LAYOUT.tdX-sc.clientWidth*0.45); wantScroll=false;
}
V9.scrollToToday=function(){wantScroll=true;scrollToToday();};
var _draw=window.draw;
window.draw=function(){var r=_draw.apply(null,arguments);try{hookGantt();scrollToToday();}catch(e){console.error(e);}return r;};
try{draw=window.draw;}catch(e){}

function sortLabel(){return GSORT==='start'?'排序：開始日 新→舊':'排序：逾期優先';}
(function(){
  var bar=document.querySelector('.filters'); if(!bar||document.getElementById('v9Sort'))return;
  var b=document.createElement('button'); b.id='v9Sort'; b.type='button'; b.textContent=sortLabel();
  b.title='切換甘特圖專案排序：逾期優先（有逾期的在最上面，其餘依目前步驟的到期日）／開始日（新的在上）';
  bar.insertBefore(b,bar.firstChild);
  b.onclick=function(){ GSORT=(GSORT==='start'?'over':'start'); try{localStorage.setItem('v16GanttSort',GSORT);}catch(e){}
    b.textContent=sortLabel(); wantScroll=true; try{if(LAYOUT)applyFilters();}catch(e){} };
  var sub=document.querySelector('.wrap > .sub');
  if(sub)sub.textContent='專案可依「開始日新→舊／名稱」排序 · 點專案列展開子任務 · 雙擊專案名稱可整案改名 · 拖曳長條改日期（放開後可按「復原」或 Ctrl+Z）· 雙擊子任務長條編輯';
})();

/* ================================================================
   步驟串接（與流程推測同一套：預估工時÷每日可用工時、等待天數）
   ================================================================ */
function chainSteps(tps,start){
  var out=[], cursorEnd=null, prev=null;
  tps.forEach(function(tp,i){
    var s;
    if(i===0)s=start;
    else{var gap=(prev&&!F.isWaitKind(F.kindOf(prev)))?F.waitOf(prev):0; s=C.wdAdd(cursorEnd,1+gap);}
    var sp=F.spanOf(tp,s);
    out.push({tp:tp,s:sp.s,e:sp.e,wait:sp.wait});
    cursorEnd=sp.e; prev=tp;
  });
  return out;
}

/* ================================================================
   每月週期任務
   ================================================================ */
var SKIPK='v9GenSkip', AUTOK='v9GenAuto';
function skipSet(){return lsGet(SKIPK,[]);}
function monthRange(y,m){var a=y+'-'+p2(m)+'-01';var b=ad(C.ymdOf(new Date(y,m,1)),-1);return [a,b];}
function genPlan(r,base){
  if(r.month){var mp=C.monthPlan(r,base), mv=mp.filter(function(x){return x.moved;}); if(!mp.length)return null;
    return {start:mp[0].s,end:mp[mp.length-1].e,S:mp[0].s,steps:mp,note:mv.length?mv.map(function(x){return dayTxt(x.moved)+' 遇假日，提前到 '+dayTxt(x.s);}).join('；'):''};}
  var inR=(F.stepMap()[r.cat]||[]).filter(function(s){return s.no>=r.a&&s.no<=r.b;});
  var sm=inR.filter(function(s){return F.kindOf(s)!=='選配';});
  if(!sm.length)sm=inR;                     /* 範圍內只有選配步驟（例如座位異動通知）：照排 */
  if(!sm.length)return null;
  var single=(r.trig==='單日到期'), S, note='';
  if(single){S=onOrBeforeWork(base);}else{S=C.firstWorkOnOrAfter(base);}
  if(S!==base)note='原 '+dayTxt(base)+' 是'+(C.holName(base)?C.holName(base):'週末')+' → '+(single?'提前到 ':'延到 ')+dayTxt(S);
  var steps;
  if(single&&sm.length===1){var sp=F.spanOf(sm[0],S),d=C.wdCount(sp.s,sp.e);steps=[{tp:sm[0],s:d>1?C.wdAdd(S,-(d-1)):S,e:S}];}
  else steps=chainSteps(sm,S);
  return {start:steps[0].s,end:steps[steps.length-1].e,S:S,steps:steps,note:note};
}
function genCandidates(){
  if(!APP.src)return [];
  var T0=TD(), y=+T0.slice(0,4), m=+T0.slice(5,7), ly=m===1?y-1:y, lm=m===1?12:m-1;
  var thisR=monthRange(y,m), lastR=monthRange(ly,lm), skip=skipSet(), out=[];
  (APP.rules||[]).forEach(function(r){
    if(!r.ok||r.manual)return;
    C.rulePeriods(r,lastR[0],thisR[1]).forEach(function(base){
      if(C.ruleLanded(r,base))return;
      var fk=C.fkOf(r,base); if(skip.indexOf(fk)>=0)return;
      var pl=genPlan(r,base); if(!pl)return;
      out.push({r:r,base:base,fk:fk,last:dv(base)<dv(thisR[0]),past:dv(pl.start)<dv(T0),plan:pl});
    });
  });
  out.sort(function(a,b){return (a.last===b.last?0:(a.last?-1:1))||dv(a.plan.start)-dv(b.plan.start)||String(a.r.name).localeCompare(b.r.name,'zh-Hant');});
  return out;
}
V9.genCandidates=genCandidates;
function prevTasksOf(r){
  var best=null,bt=[];
  allTasks().forEach(function(t){var f=C.parseFk(t.fk); if(f&&f.name===r.name&&(!best||f.date>best))best=f.date;});
  if(best)bt=allTasks().filter(function(t){var f=C.parseFk(t.fk);return f&&f.name===r.name&&f.date===best;});
  return bt;
}
function openGen(){
  var list=genCandidates();
  var T0=TD(), mon=+T0.slice(5,7);
  if(!list.length){alert('本月（'+mon+' 月）與上個月的週期任務都已經排入了，沒有需要生成的項目。'+(skipSet().length?'\n（有 '+skipSet().length+' 期之前取消勾選、不再詢問；要恢復請到「本月週期任務」視窗底部按「恢復已略過」。）':''));return;}
  var taken={};
  list.forEach(function(c){if(c.r.month){c.name=C.bundleName(c.r,c.base);return;} var nm=ym(c.plan.start)+c.r.name+'（'+c.plan.start+'）',seq=1;while(projTaken(nm)||taken[nm]){seq++;nm=ym(c.plan.start)+c.r.name+'（'+c.plan.start+'·'+seq+'）';}taken[nm]=1;c.name=nm;});
  var rows='', lastHdr=null;
  list.forEach(function(c,i){
    var hdr=c.last?'上個月還沒排入的（'+(mon===1?12:mon-1)+' 月）':'本月（'+mon+' 月）';
    if(hdr!==lastHdr){rows+='<tr><td colspan="5" class="v9-grp">'+hdr+'</td></tr>';lastHdr=hdr;}
    var st=c.plan.steps;
    rows+='<tr data-i="'+i+'"><td><input type="checkbox" data-ck="'+i+'" checked></td>'
      +'<td><b>'+esc(c.r.name)+'</b><div class="v9-muted">'+esc(c.r.trig)+'・'+esc(c.r.type)+'・基準日 '+dayTxt(c.base)+'</div>'
      +(c.plan.note?'<div class="v9-note">⚠ '+esc(c.plan.note)+'</div>':'')+'</td>'
      +'<td style="white-space:nowrap">'+dayTxt(c.plan.start)+(c.plan.end!==c.plan.start?' → '+dayTxt(c.plan.end):'')+'<div class="v9-muted">'+st.length+(c.r.month?' 筆，整個月':' 個步驟')+'</div></td>'
      +'<td><input type="text" class="nm" data-nm="'+i+'" value="'+esc(c.name)+'"><div class="v9-muted" title="'+esc(st.map(function(x){return x.tp.no+'. '+x.tp.name+'（'+md(x.s)+(x.e!==x.s?'–'+md(x.e):'')+'）';}).join('\n'))+'">'
      +esc(st.map(function(x){return x.tp.no+'.'+x.tp.name;}).join(' → ')).slice(0,160)+'</div></td>'
      +'<td style="white-space:nowrap">'+(c.past?'<select data-pm="'+i+'"><option value="plain">已過：只排入</option><option value="done">已過：排入並標完成</option></select><div class="v9-muted">只有開始日已過的步驟會標完成</div>':'')+'</td></tr>';
  });
  var nSkip=skipSet().length;
  var back=modal('<div class="v9-h">本月週期任務：勾選要生成的項目（'+list.length+' 期）</div>'
    +'<div class="v9-s">每一期會把「展開步驟範圍」內的步驟全部排入（選配步驟不排），日期依預估工時與等待天數往後串。生成後跟一般任務一樣可以拖曳、改日期、改名；按「儲存」才會寫進檔案。<br>'
    +'<b>取消勾選的那一期之後不會再詢問</b>（記在這台電腦的瀏覽器）。</div>'
    +'<div class="v9-b"><div class="v9-row"><button type="button" data-a="all">全部勾選</button><button type="button" data-a="none">全部取消</button><button type="button" data-a="lastoff">取消上個月的</button></div>'
    +'<div style="max-height:56vh;overflow:auto"><table class="v9-tbl"><thead><tr><th></th><th>週期任務</th><th>日期</th><th>專案名稱（可改）／步驟</th><th>已過的期</th></tr></thead><tbody>'+rows+'</tbody></table></div>'
    +'<div class="v9-err" id="v9GenErr"></div></div>'
    +'<div class="v9-f"><button type="button" data-a="x">稍後再說</button>'+(nSkip?'<button type="button" data-a="unskip" title="把之前取消勾選、不再詢問的期數恢復">恢復已略過（'+nSkip+'）</button>':'')
    +'<span class="sp"></span><span class="v9-muted" id="v9GenCnt"></span><button type="button" class="primary" data-a="ok">生成勾選的項目</button></div>',true);
  var err=back.querySelector('#v9GenErr');
  function cnt(){var n=back.querySelectorAll('input[data-ck]:checked').length;back.querySelector('#v9GenCnt').textContent='勾選 '+n+' 期、不勾 '+(list.length-n)+' 期';
    back.querySelectorAll('tr[data-i]').forEach(function(tr){var ck=tr.querySelector('input[data-ck]');tr.classList.toggle('off',!ck.checked);});}
  back.querySelectorAll('input[data-ck]').forEach(function(x){x.onchange=cnt;}); cnt();
  back.querySelector('[data-a=all]').onclick=function(){back.querySelectorAll('input[data-ck]').forEach(function(x){x.checked=true;});cnt();};
  back.querySelector('[data-a=none]').onclick=function(){back.querySelectorAll('input[data-ck]').forEach(function(x){x.checked=false;});cnt();};
  back.querySelector('[data-a=lastoff]').onclick=function(){list.forEach(function(c,i){if(c.last)back.querySelector('input[data-ck="'+i+'"]').checked=false;});cnt();};
  back.querySelector('[data-a=x]').onclick=function(){back.close();};
  var us=back.querySelector('[data-a=unskip]'); if(us)us.onclick=function(){if(!confirm('恢復之前取消勾選的 '+nSkip+' 期？恢復後會重新出現在清單裡。'))return;lsSet(SKIPK,[]);back.close();openGen();};
  back.querySelector('[data-a=ok]').onclick=function(){
    var pick=[], seen={}, bad='';
    list.forEach(function(c,i){
      var ck=back.querySelector('input[data-ck="'+i+'"]').checked; if(!ck)return;
      var nm=back.querySelector('input[data-nm="'+i+'"]').value.trim();
      if(!nm)bad=bad||('「'+c.r.name+'」'+c.base+' 沒有專案名稱。');
      else if(!c.r.month&&(projTaken(nm)||seen[nm]))bad=bad||('專案名稱「'+nm+'」重複了，請換一個。');
      seen[nm]=1;
      var pm=back.querySelector('[data-pm="'+i+'"]');
      pick.push({c:c,name:nm,mode:pm?pm.value:'plain'});
    });
    if(bad){err.textContent='⚠ '+bad;return;}
    var unpick=list.filter(function(c,i){return !back.querySelector('input[data-ck="'+i+'"]').checked;});
    if(unpick.length&&!confirm('沒勾的 '+unpick.length+' 期之後不會再詢問（之後可在這個視窗按「恢復已略過」）。確定嗎？'))return;
    var n=0;
    pick.forEach(function(x){
      var c=x.c, prev=prevTasksOf(c.r);
      c.plan.steps.forEach(function(st){
        var t=F.landNode(c.r.cat,x.name,st.tp,st.s,st.e,prev,'由每月週期任務生成（'+c.base+'）'+(st.moved?'；原 '+st.moved+' 遇假日提前':''),c.r.month?C.monthFk(c.r,c.base,st.tp.no):c.fk);
        if(x.mode==='done')F.applyPast(t,st.s,'done'); else if(dv(st.s)<dv(TD()))F.applyPast(t,st.s,'plain');
        n++;
      });
    });
    if(unpick.length){var sk=skipSet();unpick.forEach(function(c){if(sk.indexOf(c.fk)<0)sk.push(c.fk);});lsSet(SKIPK,sk);}
    back.close(); refreshAll(); updBtns();
    setTimeout(function(){alert('已生成 '+pick.length+' 期、共 '+n+' 筆子任務（尚未寫入試算表）。\n確認沒問題後請按「儲存」。');},30);
  };
}
V9.openGen=openGen;

/* ================================================================
   AI 交辦轉任務
   ================================================================ */
var AIK='v9AI';
var PROVIDERS={
  gemini:{label:'Google Gemini（預設）',model:'gemini-flash-latest',keyHelp:'到 Google AI Studio（aistudio.google.com）建立 API key'},
  claude:{label:'Claude（Anthropic）',model:'claude-haiku-5-5',keyHelp:'到 console.anthropic.com 建立 API key'},
  openai:{label:'OpenAI 相容（OpenRouter／GitHub Models／OpenAI…）',model:'openai/gpt-oss-120b:free',base:'https://openrouter.ai/api/v1',keyHelp:'OpenRouter：openrouter.ai 建立 key；GitHub Models：GitHub 的 Personal access token（需 models 權限）'}
};
var PRESETS=[
  {id:'or',label:'OpenRouter 免費 GPT（gpt-oss-120b:free）',base:'https://openrouter.ai/api/v1',model:'openai/gpt-oss-120b:free'},
  {id:'gh',label:'GitHub Models（gpt-4.1-mini）',base:'https://models.github.ai/inference',model:'openai/gpt-4.1-mini'},
  {id:'oa',label:'OpenAI 官方（付費）',base:'https://api.openai.com/v1',model:'gpt-4.1-mini'}
];
function aiCfg(){
  var c=lsGet(AIK,null)||{};
  c.provider=c.provider||'gemini'; c.keys=c.keys||{}; c.models=c.models||{}; c.base=c.base||PROVIDERS.openai.base;
  Object.keys(PROVIDERS).forEach(function(k){if(!c.models[k])c.models[k]=PROVIDERS[k].model;});
  if(window.V19AI&&window.V19AI.on()){   /* v19：雲端模式，key 只在 Apps Script */
    var A=window.V19AI.state()||{}, sc=A.cfg||{};
    c.cloud=true; c.localKeys=c.keys; c.keys={};
    Object.keys(A.keys||{}).forEach(function(k){c.keys[k]=A.keys[k];});
    if(sc.provider&&PROVIDERS[sc.provider])c.provider=sc.provider;
    if(sc.models)Object.keys(sc.models).forEach(function(k){if(PROVIDERS[k]&&sc.models[k])c.models[k]=sc.models[k];});
    if(sc.base)c.base=sc.base;
  }
  return c;
}
function saveCfg(c){
  if(c.cloud){ var x={provider:c.provider,models:c.models,base:c.base,keys:(lsGet(AIK,null)||{}).keys||{}}; lsSet(AIK,x);
    if(window.V19AI)window.V19AI.push({provider:c.provider,models:c.models,base:c.base}); return; }
  lsSet(AIK,c);
}

/* 遮罩：信箱、身分證、手機／市話、卡號、保單號碼之類的長編號；8 位數的日期（20261130）保留 */
function isYmd8(s){if(!/^\d{8}$/.test(s))return false;var y=+s.slice(0,4),m=+s.slice(4,6),d=+s.slice(6,8);return y>=2000&&y<=2100&&m>=1&&m<=12&&d>=1&&d<=31;}
function isDashYmd(s){var m=/^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);return !!m&&isYmd8(m[1]+('0'+m[2]).slice(-2)+('0'+m[3]).slice(-2));}   /* v11：2026-12-05 這種日期不當成編號 */
function maskText(txt){
  var n={};
  function hit(k){n[k]=(n[k]||0)+1;return '['+k+']';}
  var s=String(txt||'');
  s=s.replace(/[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(\.[A-Za-z0-9\-]+)+/g,function(){return hit('信箱');});
  s=s.replace(/\b[A-Z][12ABCD89]\d{8}\b/g,function(){return hit('身分證');});
  s=s.replace(/\b(?:\d{4}[\-\s]){3}\d{4}\b/g,function(){return hit('卡號');});
  s=s.replace(/(?:\+?886[\-\s]?|\b0)9\d{2}[\-\s]?\d{3}[\-\s]?\d{3}\b/g,function(){return hit('電話');});
  s=s.replace(/(?:\(0\d{1,2}\)|\b0\d{1,2})[\-\s]?\d{3,4}[\-\s]?\d{4}\b(?:\s*(?:#|分機|ext\.?)\s*\d{1,5})?/gi,function(m){return isYmd8(m.replace(/\D/g,''))?m:hit('電話');});
  s=s.replace(/\b(?=[A-Za-z0-9\-]*\d[A-Za-z0-9\-]*\d[A-Za-z0-9\-]*\d[A-Za-z0-9\-]*\d[A-Za-z0-9\-]*\d[A-Za-z0-9\-]*\d)[A-Za-z0-9][A-Za-z0-9\-]{8,}[A-Za-z0-9]\b/g,function(m){return (isYmd8(m)||isDashYmd(m))?m:hit('編號');});
  return {text:s,count:n};
}
V9.maskText=maskText;
V9.callAI=function(c,P,h){return callAI(c,P,h);};V9.aiCfg=function(){return aiCfg();};V9.plainErr=function(e,pv){return plainErr(e,pv);};

/* ================================================================
   v11 AI 交辦轉任務（2026-12-03 grill 共識）
   - 類別、過去專案一律用編號（C1、P1…）對應，不再比對名稱字串（「·」「・」不同也不會對不到）
   - 一起送出：類別與步驟（含節點類型、等待天數）、近 12 個月的專案名稱與子任務名稱（每筆 30 字內、先遮罩）
   - 待辦：明確交辦＋🔍推測待辦（預設都勾）；沒有動作的背景句放「未轉成待辦」
   - 每組（＝一個專案）最多 3 張相似卡（類別或過去專案，高／中）＋一張「臨時交辦（AI 重組）」；只有「高」才預選
   - 一次呼叫就寫好每張卡每一列的子任務名稱；搬動待辦後按「🔄 重新推薦這組」只重送那一組
   ================================================================ */
var TEMP_CAT='其他·臨時交辦', HIST_DAYS=365, HIST_SUB_MAX=30, HIST_MAX=150, AI_TIMEOUT_BIG=90000;
var TEMP_NAMES={1:'接收與釐清',2:'執行',3:'回報結案'};
function catalog(){
  var by={},order=[];
  (APP.steps||[]).forEach(function(s){if(!by[s.cat]){by[s.cat]=[];order.push(s.cat);}by[s.cat].push(s);});
  return order.map(function(cat){return {cat:cat,steps:by[cat].sort(function(a,b){return a.no-b.no;})};});
}
function ownShort(o){return String(o||'').split(/\s+/)[0];}
function catSteps(cat){return (F.stepMap()[cat]||[]).slice();}
function validDate(s){return /^\d{4}-\d{2}-\d{2}$/.test(String(s||''))&&!isNaN(dv(s));}
function tempTp(no){return F.tplOf(TEMP_CAT,no)||{cat:TEMP_CAT,no:no,name:TEMP_NAMES[no]||'執行',hrs:null,wait:0,kind:'執行',sop:''};}
function tempSteps(){var s=catSteps(TEMP_CAT);return s.length?s:[tempTp(1),tempTp(2),tempTp(3)];}
function stepsOfCat(cat){return cat===TEMP_CAT?tempSteps():catSteps(cat);}
function matchOwner(name){
  var list=APP.opts.own||[]; name=String(name||'').trim(); if(!name)return own0();
  for(var i=0;i<list.length;i++){if(list[i]===name||ownShort(list[i])===name||list[i].indexOf(name)===0)return list[i];}
  return own0();
}
function kindTag(s){var k=F.kindOf(s), w=F.waitOf(s), a=[]; if(k!=='執行')a.push(k); if(w>0)a.push('等'+w+'天'); return a.length?'（'+a.join('，')+'）':'';}
function oneLine(s,n){s=String(s||'').split('\n')[0].replace(/\s+/g,' ').trim();return n&&s.length>n?s.slice(0,n):s;}
function isSkip(t){return typeof window.isSkipRow==='function'&&window.isSkipRow(t);}

/* 近 12 個月的專案：類別取最多的那個；「實際做過的步驟」＝沒標略過的列；完全一樣的拆法只留最新一個 */
function histProjects(){
  var cut=ad(TD(),-HIST_DAYS), by={}, order=[], CLOSE=C.CLOSE_STEP;
  allTasks().forEach(function(t){if(!t.p)return;if(!by[t.p]){by[t.p]=[];order.push(t.p);}by[t.p].push(t);});
  var out=[], sig={};
  order.forEach(function(p){
    var ts=by[p], last=null;
    ts.forEach(function(t){[t.s,t.e,t.fin].forEach(function(d){if(validDate(d)&&(!last||d>last))last=d;});});
    if(!last||last<cut)return;
    var cc={}; ts.forEach(function(t){if(t.cat)cc[t.cat]=(cc[t.cat]||0)+1;});
    var cat=Object.keys(cc).sort(function(a,b){return cc[b]-cc[a];})[0]||'';
    var steps=stepsOfCat(cat); if(!cat||!steps.length)return;
    var has={}; steps.forEach(function(s){has[s.no]=1;});
    var used={}, subs=[];
    ts.filter(function(t){return t.cat===cat&&t.stp!=null&&t.stp!==CLOSE&&has[t.stp]&&!isSkip(t);})
      .sort(function(a,b){return (a.stp-b.stp)||String(a.s||'9').localeCompare(String(b.s||'9'));})
      .forEach(function(t){used[t.stp]=1;subs.push({no:t.stp,name:oneLine(t.nf||t.n,HIST_SUB_MAX)});});
    if(!subs.length)return;
    var k=cat+'|'+subs.map(function(x){return x.no+'.'+x.name;}).join('/');
    if(sig[k]&&sig[k].last>=last)return;
    var h={name:p,cat:cat,used:used,subs:subs,last:last};
    if(sig[k])out.splice(out.indexOf(sig[k]),1);
    sig[k]=h; out.push(h);
  });
  out.sort(function(a,b){return a.last<b.last?1:(a.last>b.last?-1:0);});
  return out.slice(0,HIST_MAX);
}
/* 送給 AI 的專案名稱拿掉開頭的年月和結尾的（開始日），只留主題 */
function histName(p){return String(p||'').replace(/（[^（）]*\d{4}-\d{2}-\d{2}[^（）]*）\s*$/,'').replace(/^\d{6}(?=\D)/,'').trim()||String(p||'');}
/* 這次要送出的「背景資料」（類別＋歷史）；同一個視窗裡重新推薦也用同一份，編號才對得上 */
function buildCtx(){
  var cats=catalog(), byId={}, idOf={};
  cats.forEach(function(c,i){var id='C'+(i+1);c.id=id;byId[id]=c;idOf[c.cat]=id;});
  var H=histProjects(), hById={};
  H.forEach(function(h,i){h.id='P'+(i+1);hById[h.id]=h;});
  var catTxt=cats.map(function(c){return c.id+' '+c.cat+(c.cat===TEMP_CAT?'（只給 temp 卡用）':'')+'：'+c.steps.map(function(s){return s.no+'.'+s.name+kindTag(s);}).join('／');}).join('\n');
  var histRaw=H.map(function(h){return h.id+' '+histName(h.name)+'｜'+(idOf[h.cat]||h.cat)+'｜'+h.subs.map(function(x){return x.no+'.'+x.name;}).join('／');}).join('\n');
  var hm=maskText(histRaw);
  var owners=(APP.opts.own||[]).map(ownShort).filter(function(x){return x&&x!=='多人';});
  var nSub=0; H.forEach(function(h){nSub+=h.subs.length;});
  return {cats:cats,byId:byId,idOf:idOf,H:H,hById:hById,catTxt:catTxt,histTxt:hm.text,histMask:hm.count,owners:owners,nSub:nSub};
}
function sysPrompt(){
  var T0=TD();
  return '你是保險公司電子商務部的工作排程助理。使用者會貼上會議筆記、口頭交辦或錄音轉文字的重點（常常是零散的討論紀錄），你要整理成待辦，並推薦適合的工作流程。\n'
  +'規則：\n'
  +'1. 待辦（items）：有人被要求做某事＝kind「明確」；沒有明說、但從討論推得出的下一步（例如「仍需確認…」「提出的做法是…」「需要修改哪些…」）＝kind「推測」。只是背景、沒有可執行動作的句子放 notes，不要放進 items。每個待辦給一個 id（a1、a2…，整份不重複）。\n'
  +'2. 分組（groups）：依主題分組（筆記的標題或討論主題），一組＝一個專案，同一件事的多個動作放同一組。topic＝這組的簡短主題，10 字內，不含日期、不含類別名稱。\n'
  +'3. 推薦卡（cards）：每組最多 3 張 type="cat"（ref 填類別的 C 編號）或 type="past"（ref 填過去專案的 P 編號）的相似卡，依相似度排序。sim 只能填「高」或「中」；相似度低的不要列；type="cat" 不可以用「其他·臨時交辦」。reason 用一句話（30 字內）說明哪裡像、哪裡不像。每組最後一定要附一張 type="temp"。\n'
  +'4. cat／past 卡的 rows：那個類別的每一個步驟都要至少一列（no＝步驟號）。name 寫這次具體要做的事：繁體中文、動詞開頭、20 字內，不要照抄步驟名稱（真的沒有可具體化的內容才沿用）。這組的每個待辦 id 都要放進某一列的 items：適合某一步就放那一步；同一步要做好幾件事就用同一個 no 寫好幾列；跟所有步驟都不像的待辦，放在最接近的步驟號、另起一列並標 fit=false。fit=false 的待辦超過這組待辦的一半，代表這張卡不夠像，就不要列這張卡。past 卡請參考那個過去專案的子任務寫法與用詞。\n'
  +'5. temp 卡（臨時交辦重組）：只能用 no=1（接收與釐清）、no=2（執行）、no=3（回報結案）。依這次的待辦＋【類別與標準步驟】重新組一套具體流程：no=1 一列、no=2 可以很多列（照執行先後排列）、no=3 一列。需要的話可以借用某個類別的步驟（borrow 填「C編號#步驟號」，例如要送主管審核就借用有審核的那一步，會沿用它的工時與等待天數），沒有借用填 ""。每個待辦 id 都要放進某一列的 items。\n'
  +'6. 日期一律換算成 YYYY-MM-DD（今天是 '+T0+'，星期'+wdn(T0)+'）。沒提到期限就填 ""。\n'
  +'7. owner 只能填負責人清單裡的名字；沒有明確說由誰做就填 ""。\n'
  +'8. hours 是你估計的工時（小時，數字），不確定填 null。\n'
  +'9. title：具體、可執行的待辦，20 字內。quote：摘錄原文依據，15 字內。\n'
  +'只輸出 JSON，不要任何說明文字，格式：\n'
  +'{"groups":[{"topic":"","deadline":"","items":[{"id":"a1","title":"","kind":"明確","owner":"","deadline":"","hours":null,"quote":""}],'
  +'"cards":[{"type":"cat","ref":"C1","sim":"高","reason":"","rows":[{"no":1,"name":"","items":["a1"],"fit":true}]},'
  +'{"type":"temp","reason":"","rows":[{"no":1,"name":"","items":[]},{"no":2,"name":"","items":["a1"],"borrow":"","hours":null},{"no":3,"name":"","items":[]}]}]}],'
  +'"notes":[{"text":"","quote":""}]}';
}
function buildPrompt(ctx,note,regroup){
  var user='【類別與標準步驟】（C編號 類別：步驟號.步驟名稱（節點類型，等待天數））\n'+ctx.catTxt
    +'\n\n【過去 12 個月的專案】（P編號 專案名稱｜類別｜步驟號.當時的子任務名稱）\n'+(ctx.histTxt||'（沒有）')
    +'\n\n【負責人清單】\n'+ctx.owners.join('、');
  if(regroup){
    user+='\n\n【這一組已整理好的待辦】這次只要幫這一組推薦流程：只輸出 1 個 group；items 照抄下面的 id、title、kind，不要拆分、合併、新增或刪除；notes 給空陣列 []。\n'
      +regroup.items.map(function(it){return it.id+'｜'+it.kind+'｜'+it.title+(it.quote?'｜原文：'+it.quote:'');}).join('\n')
      +(regroup.topic?'\n（目前的主題：'+regroup.topic+'）':'');
  }else user+='\n\n【交辦內容】\n'+note;
  return {sys:sysPrompt(),user:user};
}
function parseJSON(txt){
  var s=String(txt||'').replace(/```(?:json)?/gi,'').trim();
  var a=s.indexOf('{'), b=s.lastIndexOf('}');
  if(a<0||b<a)throw new Error('AI 回傳的內容不是 JSON：'+s.slice(0,200));
  return JSON.parse(s.slice(a,b+1));
}
/* v10：AI 呼叫——逾時、取消、重試、Gemini 自動換型號 */
var AI_TIMEOUT=60000, AI_RETRY_WAIT=3000;
var GEM_FALLBACK=['gemini-flash-lite-latest','gemini-2.5-flash'];
function aiErr(kind,status,msg){var e=new Error(msg||kind);e.kind=kind;e.status=status||0;return e;}
function sleep(ms,signal){return new Promise(function(res,rej){
  if(signal&&signal.aborted)return rej(aiErr('cancel'));
  var t=setTimeout(res,ms); if(signal)signal.addEventListener('abort',function(){clearTimeout(t);rej(aiErr('cancel'));},{once:true});});}
function gemThinking(model){ if(/2\.5/.test(model))return {thinkingBudget:0}; if(/pro/i.test(model))return null; return {thinkingLevel:'low'}; }
/* 送一次：回傳 AI 的文字；錯誤一律轉成 aiErr（kind：http／network／timeout／cancel／empty） */
function aiOnce(cfg,pv,model,P,signal,opt){
  opt=opt||{};
  var key=(cfg.keys[pv]||'').trim();
  var ctl=new AbortController(), timedOut=false;
  var tm=setTimeout(function(){timedOut=true;ctl.abort();},(opt.timeout||AI_TIMEOUT)+(cfg.cloud?15000:0));
  var onAbort=function(){ctl.abort();}; if(signal){ if(signal.aborted)ctl.abort(); else signal.addEventListener('abort',onAbort,{once:true}); }
  var req;
  if(cfg.cloud){
    req=window.V19AI.call({pv:pv,model:model,sys:P.sys,user:P.user,json:opt.json!==false,think:opt.noThink?null:gemThinking(model),base:cfg.base},ctl.signal)
      .then(function(r){
        if(r&&r.ok)return r.text;
        if(r&&r.err==='ai_http')throw aiErr('http',r.status,r.msg);
        if(r&&r.err==='ai_nokey')throw aiErr('nokey',0,'雲端還沒有設定 '+PROVIDERS[pv].label+' 的 API key。');
        if(r&&r.err==='ai_empty')throw aiErr('empty',0,r.msg||'AI 沒有回傳內容');
        if(r&&r.err==='ai_net')throw aiErr('network',0,r.msg||'雲端連不到 AI 服務');
        throw aiErr('network',0,(window.V19&&r)?window.V19.errText(r):'雲端沒有回應');
      });
  }else if(pv==='gemini'){
    var gc={temperature:0.2}; if(opt.json!==false)gc.responseMimeType='application/json';
    var th=opt.noThink?null:gemThinking(model); if(th)gc.thinkingConfig=th;
    req=fetch('https://generativelanguage.googleapis.com/v1beta/models/'+encodeURIComponent(model)+':generateContent',{method:'POST',signal:ctl.signal,
      headers:{'Content-Type':'application/json','x-goog-api-key':key},
      body:JSON.stringify({systemInstruction:{parts:[{text:P.sys}]},contents:[{role:'user',parts:[{text:P.user}]}],generationConfig:gc})})
      .then(rd).then(function(j){var c=j.candidates&&j.candidates[0];var t=c&&c.content&&c.content.parts?c.content.parts.filter(function(p){return !p.thought;}).map(function(p){return p.text||'';}).join(''):'';
        if(!t){var why=(c&&c.finishReason)||(j.promptFeedback&&j.promptFeedback.blockReason)||'';throw aiErr('empty',0,'Gemini 沒有回傳內容'+(why?'（'+why+'）':''));}return t;});
  }else if(pv==='claude'){
    req=fetch('https://api.anthropic.com/v1/messages',{method:'POST',signal:ctl.signal,
      headers:{'Content-Type':'application/json','x-api-key':key,'anthropic-version':'2023-06-01','anthropic-dangerous-direct-browser-access':'true'},
      body:JSON.stringify({model:model,max_tokens:(opt.json===false?400:8000),temperature:0.2,system:P.sys,messages:[{role:'user',content:P.user}]})})
      .then(rd).then(function(j){var t=(j.content||[]).map(function(c){return c.text||'';}).join('');if(!t)throw aiErr('empty',0,'Claude 沒有回傳內容');return t;});
  }else{
    var base=(cfg.base||PROVIDERS.openai.base).replace(/\/+$/,'');
    req=fetch(base+'/chat/completions',{method:'POST',signal:ctl.signal,
      headers:{'Content-Type':'application/json','Authorization':'Bearer '+key},
      body:JSON.stringify({model:model,temperature:0.2,messages:[{role:'system',content:P.sys},{role:'user',content:P.user}]})})
      .then(rd).then(function(j){var m=j.choices&&j.choices[0]&&j.choices[0].message;var t=(m&&m.content)||'';if(!t)throw aiErr('empty',0,'AI 沒有回傳內容');return t;});
  }
  return req.then(function(t){clearTimeout(tm);return t;},function(e){
    clearTimeout(tm);
    if(e&&e.kind)throw e;
    if(e&&e.name==='AbortError'){ if(timedOut){var te=aiErr('timeout',0,'超過 '+Math.round((opt.timeout||AI_TIMEOUT)/1000)+' 秒沒有回應');te.secs=Math.round((opt.timeout||AI_TIMEOUT)/1000);throw te;} throw aiErr('cancel',0,'已取消'); }
    throw aiErr('network',0,String(e&&e.message||e));
  });
  function rd(res){return res.text().then(function(t){var j=null;try{j=JSON.parse(t);}catch(e){}
    if(!res.ok){var msg=(j&&(j.error&&(j.error.message||j.error)||j.message))||t.slice(0,300);throw aiErr('http',res.status,typeof msg==='string'?msg:JSON.stringify(msg));}
    if(!j)throw aiErr('empty',0,'回傳格式看不懂：'+t.slice(0,200)); return j;});}
}
function retryable(e){return e.kind==='timeout'||e.kind==='empty'||e.kind==='parse'||(e.kind==='http'&&(e.status===429||e.status>=500));}
function shortWhy(e){
  if(e.kind==='timeout')return '逾時';
  if(e.kind==='network')return '連不上';
  if(e.kind==='empty')return '沒有內容';
  if(e.kind==='parse')return '回傳不是 JSON';
  if(e.kind==='http'){return ({503:'503 滿載',429:'429 額度用完',404:'404 找不到型號',401:'401 key 不對',403:'403 沒有權限',400:'400 請求被拒',500:'500 對方出錯'})[e.status]||('HTTP '+e.status);}
  return e.kind||'錯誤';
}
/* 白話說明 */
function plainErr(e,pv){
  var raw=String(e&&e.message||e), s=e.status;
  if(e.kind==='network')return '連不到 AI 服務（瀏覽器連線失敗）。多半是公司網路或防火牆擋住，或這個服務不允許從瀏覽器直接呼叫。可以換網路（例如手機熱點）或改用其他服務試試。';
  if(e.kind==='timeout')return '等了 '+(e.secs||Math.round(AI_TIMEOUT/1000))+' 秒都沒有回應。可能是 AI 那邊塞車或網路很慢，請稍後再試；交辦內容很長的話，可以先分成兩次送。';
  if(e.kind==='http'&&(s===401||s===403||/API key not valid|ACCESS_TOKEN_TYPE_UNSUPPORTED|invalid authentication|permission/i.test(raw)))
    return 'API key 不對或沒有權限（'+s+'）。請到 '+(pv==='gemini'?'Google AI Studio':(pv==='claude'?'console.anthropic.com':'服務網站'))+' 重新建立一把 key，貼到上方「API key」後按「🔌 測試連線」。';
  if(e.kind==='http'&&s===429)return '免費額度暫時用完（每分鐘或每天有上限）。等 1～2 分鐘再試；如果是每天的上限，就明天再用，或改用其他服務。';
  if(e.kind==='http'&&s>=500)return 'AI 服務那邊目前滿載或暫時故障（'+s+'），這不是你的設定問題。請過幾分鐘再試。';
  if(e.kind==='http'&&s===404)return '找不到這個模型名稱（404）。請把「模型」改回預設，或按「🔌 測試連線」看有哪些型號可用。';
  if(e.kind==='parse')return 'AI 有回覆，但格式不是系統要的 JSON。請再按一次送出。';
  if(e.kind==='empty')return 'AI 有回應但沒有內容（'+raw+'）。請再按一次送出。';
  return raw;
}
/* 完整流程：同一型號失敗重試 1 次 → Gemini 再依序換型號 */
function callAI(cfg,P,hooks){ return (window.V19L&&window.V19L.wrapAI)?window.V19L.wrapAI(callAI0,cfg,P,hooks):callAI0(cfg,P,hooks); }
function callAI0(cfg,P,hooks){
  hooks=hooks||{}; var signal=hooks.signal, pv=cfg.provider;
  var key=(cfg.keys[pv]||'').trim(), first=(cfg.models[pv]||PROVIDERS[pv].model).trim();
  if(!key)return Promise.reject(aiErr('nokey',0,'還沒有填 '+PROVIDERS[pv].label+' 的 API key。'));
  var chain=[first]; if(pv==='gemini')GEM_FALLBACK.forEach(function(m){if(chain.indexOf(m)<0)chain.push(m);});
  var log=[], lastErr=null;
  function tryModel(i){
    if(i>=chain.length){var e=lastErr||aiErr('fail');e.log=log;return Promise.reject(e);}
    var model=chain[i], tries=0, noThink=false;
    function go(){
      tries++;
      if(hooks.status)hooks.status(model,tries,i);
      return aiOnce(cfg,pv,model,P,signal,{noThink:noThink,timeout:hooks.timeout}).then(function(txt){
        var res; try{res=parseJSON(txt);}catch(pe){throw aiErr('parse',0,pe.message);}
        log.push(model+' ✓'); return {res:res,model:model,log:log,switched:i>0};
      }).catch(function(e){
        if(e.kind==='cancel'){e.log=log;throw e;}
        if(e.kind==='http'&&e.status===400&&!noThink&&/thinking/i.test(e.message)){noThink=true;tries--;return go();}
        log.push(model+' ✕ '+shortWhy(e)); lastErr=e;
        if(retryable(e)&&tries<2&&i===0){ if(hooks.wait)hooks.wait(AI_RETRY_WAIT); return sleep(AI_RETRY_WAIT,signal).then(go); }
        if(pv==='gemini'&&(retryable(e)||(e.kind==='http'&&e.status===404)))return tryModel(i+1);
        e.log=log; throw e;
      });
    }
    return go();
  }
  return tryModel(0);
}
/* 🔌 測試連線：查 key、列出可用型號、送一句話測速度 */
function testAI(cfg,signal){
  var pv=cfg.provider, key=(cfg.keys[pv]||'').trim(), model=(cfg.models[pv]||PROVIDERS[pv].model).trim(), out=[];
  if(cfg.cloud){ if(!key)return Promise.resolve(['✕ 雲端還沒有 API key。請貼上 key，按「存到雲端」。']);
    return window.V19AI.test({pv:pv,model:model,base:cfg.base,think:gemThinking(model)}); }
  if(!key)return Promise.resolve(['✕ 還沒有填 API key。']);
  var pre=Promise.resolve();
  if(pv==='gemini'){
    pre=fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200',{headers:{'x-goog-api-key':key},signal:signal})
      .then(function(r){return r.text().then(function(t){var j=null;try{j=JSON.parse(t);}catch(e){}
        if(!r.ok){out.push('✕ key 檢查失敗（HTTP '+r.status+'）：'+plainErr(aiErr('http',r.status,(j&&j.error&&j.error.message)||t.slice(0,200)),pv));return;}
        var names=((j&&j.models)||[]).filter(function(m){return (m.supportedGenerationMethods||[]).indexOf('generateContent')>=0;}).map(function(m){return String(m.name).replace(/^models\//,'');});
        var flash=names.filter(function(n){return /flash/.test(n)&&!/image|tts|audio|live|embed/.test(n);});
        out.push('✓ key 正常，可以連到 Google。');
        out.push('　可用的 Flash 型號：'+(flash.slice(0,12).join('、')||'（沒有列出）'));
      });},function(e){out.push('✕ 連不到 Google（'+(e&&e.message||e)+'）：多半是網路或防火牆擋住。');});
  }
  return pre.then(function(){
    var t0=Date.now();
    return aiOnce(cfg,pv,model,{sys:'你是連線測試。只回覆 OK 兩個字。',user:'測試'},signal,{json:false,timeout:30000}).then(function(txt){
      out.push('✓ 模型「'+model+'」有回應（'+((Date.now()-t0)/1000).toFixed(1)+' 秒）：'+String(txt).trim().slice(0,30));
    },function(e){ if(e.kind==='cancel')throw e; out.push('✕ 模型「'+model+'」：'+shortWhy(e)+'。'+plainErr(e,pv)); });
  }).then(function(){return out;});
}

/* ---------------- v11：把 AI 回傳整理成「組 → 推薦卡 → 列」 ---------------- */
var ITEM_SEQ=0, GROUP_SEQ=0;
function normSim(s){s=String(s||'');if(/高/.test(s))return '高';if(/中/.test(s))return '中';return '';}
function numOrNull(v){return v==null||v===''||isNaN(+v)?null:+v;}
function mkItem(it){
  return {id:'i'+(++ITEM_SEQ),title:oneLine(it.title,60)||'(未命名待辦)',kind:/推測/.test(String(it.kind||''))?'推測':'明確',
    owner:matchOwner(it.owner),deadline:validDate(it.deadline)?it.deadline:'',hours:numOrNull(it.hours),quote:oneLine(it.quote,40)};
}
function itemOf(g,id){for(var i=0;i<g.items.length;i++)if(g.items[i].id===id)return g.items[i];return null;}
function lastStepNo(card){var st=stepsOfCat(card.cat);return st.length?st[st.length-1].no:2;}
function sortRows(card){card.rows.forEach(function(r,i){r._i=i;});card.rows.sort(function(a,b){return (a.no-b.no)||(a._i-b._i);});}
/* 這張卡還沒放到的待辦：臨時交辦放第 2 步最後；類別／過去專案放最後一步、另起一列 */
function addItemRow(card,it){
  if(card.type==='temp')card.rows.push({no:2,tp:tempTp(2),btp:null,name:it.title,items:[it.id],fit:true,hours:it.hours,std:false,on:true,owner:null});
  else{var no=lastStepNo(card);card.rows.push({no:no,tp:F.tplOf(card.cat,no),btp:null,name:it.title,items:[it.id],fit:false,hours:it.hours,std:false,on:true,owner:null});}
  sortRows(card);
}
function removeItemFromCard(card,id){
  card.rows=card.rows.filter(function(r){
    var had=r.items.length; r.items=r.items.filter(function(x){return x!==id;});
    return r.std||!had||r.items.length>0;
  });
}
/* 預設勾選：類別卡＝選配不勾；過去專案卡＝那次實際做過的步驟；有對到待辦的列一律勾；加出來的列、臨時交辦的列都勾 */
function defaultOn(card,r){
  if(!r.std||card.type==='temp'||r.items.length)return true;
  if(card.type==='past')return !!card.past.used[r.no];
  return F.kindOf(r.tp)!=='選配';
}
function finishCard(card,g){
  var steps=stepsOfCat(card.cat), seen={};
  card.rows.forEach(function(r){if(!seen[r.no]){seen[r.no]=1;r.std=(card.type!=='temp'||r.no!==2);}});
  if(card.type==='temp'){
    [1,3].forEach(function(no){if(!seen[no])card.rows.push({no:no,tp:tempTp(no),btp:null,name:tempTp(no).name,items:[],fit:true,hours:null,std:true,owner:null});});
    if(!card.rows.some(function(r){return r.no===2;})&&!g.items.length)card.rows.push({no:2,tp:tempTp(2),btp:null,name:tempTp(2).name,items:[],fit:true,hours:null,std:true,owner:null});
  }else steps.forEach(function(s){if(!seen[s.no])card.rows.push({no:s.no,tp:s,btp:null,name:s.name,items:[],fit:true,hours:null,std:true,owner:null});});
  sortRows(card);
  card.rows.forEach(function(r){r.on=defaultOn(card,r);});
  g.items.forEach(function(it){if(!card.rows.some(function(r){return r.items.indexOf(it.id)>=0;}))addItemRow(card,it);});
  return card;
}
/* ref 先當 C 編號找；AI 萬一回了類別名稱，就把「·・‧」、全半形括號、空白統一後再比一次 */
function normCat(x){return String(x||'').replace(/[·・‧•]/g,'·').replace(/（/g,'(').replace(/）/g,')').replace(/\s+/g,'').toLowerCase();}
function catByRef(ctx,ref){var k=String(ref||'').trim(); if(ctx.byId[k.toUpperCase()])return ctx.byId[k.toUpperCase()];
  var n=normCat(k); for(var i=0;i<ctx.cats.length;i++)if(normCat(ctx.cats[i].cat)===n)return ctx.cats[i]; return null;}
function buildCard(raw,g,ctx,idMap){
  var type=String(raw&&raw.type||''), card=null;
  if(type==='cat'){var c=catByRef(ctx,raw.ref); if(!c||c.cat===TEMP_CAT)return null;
    card={type:'cat',cat:c.cat,ref:c.id,label:c.cat,sim:normSim(raw.sim)};}
  else if(type==='past'){var h=ctx.hById[String(raw.ref||'').trim()]; if(!h)return null;
    card={type:'past',cat:h.cat,ref:h.id,past:h,label:h.name,sim:normSim(raw.sim)};}
  else if(type==='temp')card={type:'temp',cat:TEMP_CAT,ref:'T',label:'臨時交辦（AI 重組）',sim:''};
  else return null;
  if(card.type!=='temp'&&!card.sim)return null;
  card.reason=oneLine(raw.reason,80);
  var has={}; stepsOfCat(card.cat).forEach(function(s){has[s.no]=s;});
  card.rows=[];
  (raw.rows||[]).forEach(function(r){
    var no=+r.no; if(!has[no])return;
    var tp=card.type==='temp'?tempTp(no):has[no], btp=null;
    if(card.type==='temp'&&r.borrow){var m=/^(C\d+)\s*#\s*(\d+(?:\.\d+)?)$/i.exec(String(r.borrow).trim());
      if(m){var bc=ctx.byId[m[1].toUpperCase()]; if(bc&&bc.cat!==TEMP_CAT)btp=F.tplOf(bc.cat,+m[2]);}}
    if(card.type==='temp'&&r.borrow&&!btp){var m2=/^(.+?)\s*#\s*(\d+)$/.exec(String(r.borrow).trim()); if(m2){var bc2=catByRef(ctx,m2[1]); if(bc2&&bc2.cat!==TEMP_CAT)btp=F.tplOf(bc2.cat,+m2[2]);}}
    var its=(r.items||[]).map(function(x){return idMap[String(x)];}).filter(function(x){return x&&itemOf(g,x);});
    var nm=oneLine(r.name,60);
    card.rows.push({no:no,tp:tp,btp:btp,name:nm||(its.length?itemOf(g,its[0]).title:tp.name),items:its,fit:r.fit!==false,hours:numOrNull(r.hours),std:false,on:true,owner:null});
  });
  /* 放不進任何步驟（fit=false）的待辦超過一半 → 這張卡不夠像，不列 */
  if(card.type!=='temp'&&g.items.length){
    var bad=g.items.filter(function(it){var rs=card.rows.filter(function(r){return r.items.indexOf(it.id)>=0;});return rs.length&&rs.every(function(r){return !r.fit;});}).length;
    if(bad*2>g.items.length)return null;
  }
  return finishCard(card,g);
}
/* 臨時交辦的備用卡（AI 沒給，或是自己開的新專案）：1 釐清 → 每個待辦一列第 2 步 → 3 回報 */
function localTempCard(g){
  var card={type:'temp',cat:TEMP_CAT,ref:'T',label:'臨時交辦（AI 重組）',sim:'',reason:'依待辦自動排成「釐清 → 逐項執行 → 回報」',local:true,rows:[]};
  return finishCard(card,g);
}
/* 手動改用其他類別：標準步驟名稱，待辦放最後一步 */
function localCatCard(g,cat){
  var card={type:'cat',cat:cat,ref:'',label:cat,sim:'',reason:'你手動選的類別（子任務名稱先用標準步驟名，可直接改）',local:true,rows:[]};
  return finishCard(card,g);
}
function pickDefault(g){g.sel=null;for(var i=0;i<g.cards.length;i++){if(g.cards[i].sim==='高'){g.sel=i;return;}}}
function buildCards(rawCards,g,ctx,idMap){
  var cards=[], seen={}, temp=null;
  (rawCards||[]).forEach(function(rc){
    var c=buildCard(rc,g,ctx,idMap); if(!c)return;
    if(c.type==='temp'){if(!temp)temp=c;return;}
    var k=c.type+'|'+c.ref; if(seen[k])return; seen[k]=1; cards.push(c);
  });
  cards.sort(function(a,b){return (a.sim==='高'?0:1)-(b.sim==='高'?0:1);});
  cards=cards.slice(0,3);
  cards.push(temp||localTempCard(g));
  return cards;
}
function toGroups(res,ctx){
  var out=[];
  (res.groups||[]).forEach(function(rg){
    var g={gid:++GROUP_SEQ,topic:oneLine(rg.topic,20),deadline:validDate(rg.deadline)?rg.deadline:'',items:[],cards:[],sel:null,name:null,nameEdited:false,on:true,stale:false};
    var idMap={};
    (rg.items||[]).forEach(function(it){var x=mkItem(it);if(it.id!=null)idMap[String(it.id)]=x.id;g.items.push(x);});
    if(!g.items.length)return;
    if(!g.topic)g.topic=oneLine(g.items[0].title,10);
    g.items.forEach(function(it){if(it.deadline&&(!g.deadline||it.deadline>g.deadline))g.deadline=it.deadline;});
    g.cards=buildCards(rg.cards,g,ctx,idMap); pickDefault(g);
    out.push(g);
  });
  return out;
}
function toNotes(res){return (res.notes||[]).map(function(n){return {text:oneLine(n.text,80),quote:oneLine(n.quote,40)};}).filter(function(n){return n.text||n.quote;});}

/* ---------------- v11：日期（照預估工時÷每日工時、等待天數串起來；從今天的下一個工作天開始） ---------------- */
function rowTp(r){return r.btp||r.tp;}
function rowHrs(r){var b=rowTp(r);var h=(b&&b.hrs!=null)?+b.hrs:null;if(h==null&&r.hours!=null)h=+r.hours;return h;}
function planCard(card){
  var cap=(F.FLOW&&F.FLOW.cap)||7.5, start=nextWork(TD()), prev=null, cursor=null;
  card.rows.forEach(function(r){
    r.s=r.e=null; if(!r.on)return;
    var s=prev?C.wdAdd(cursor,1+(F.isWaitKind(F.kindOf(rowTp(prev)))?0:F.waitOf(rowTp(prev)))):start;
    var days; if(F.isWaitKind(F.kindOf(rowTp(r))))days=Math.max(1,F.waitOf(rowTp(r)));
    else{var h=rowHrs(r);days=h==null?1:Math.max(1,Math.ceil(h/cap));}
    r.s=s; r.e=C.wdAdd(s,days-1); prev=r; cursor=r.e;
  });
  var on=card.rows.filter(function(r){return r.on;});
  return {first:on.length?on[0].s:start,last:on.length?on[on.length-1].e:null,n:on.length};
}
function rowOwner(g,r){if(r.owner)return r.owner;for(var i=0;i<r.items.length;i++){var it=itemOf(g,r.items[i]);if(it&&it.owner)return it.owner;}return own0();}
function autoName(g){
  var card=g.sel!=null?g.cards[g.sel]:null, pl=card?planCard(card):{first:nextWork(TD())};
  return defName(g.topic+(card?'_'+card.cat:''),pl.first);
}

/* ---------------- v11：搬動待辦／轉成待辦 ---------------- */
function addItemTo(g,it){g.items.push(it);g.cards.forEach(function(c){addItemRow(c,it);});g.stale=true;}
function newGroupWith(it){
  var g={gid:++GROUP_SEQ,topic:oneLine(it.title,16),deadline:it.deadline||'',items:[it],cards:[],sel:0,name:null,nameEdited:false,on:true,stale:true};
  g.cards=[localTempCard(g)];
  return g;
}
function openAI(){
  var cfg=aiCfg(), groups=[], notes=[], masked=null, ctx=null;
  var ownOpts=function(cur){return (APP.opts.own||[]).map(function(o){return '<option'+(o===cur?' selected':'')+'>'+esc(o)+'</option>';}).join('');};
  var back=modal('<div class="v9-h v16-aih"><span class="v16-ait">交辦轉任務（AI）</span><button type="button" class="v16-aiset" id="v16AiSetBtn">AI 設定</button></div>'
    +'<nav class="v16-astep" aria-label="交辦步驟"><button type="button" class="v16-sb" data-v16s="1">① 貼上交辦<small>會議筆記、口頭交辦</small></button><button type="button" class="v16-sb" data-v16s="2">② 確認送出內容<small>遮罩後再看一次</small></button><button type="button" class="v16-sb" data-v16s="3">③ 挑流程・排入<small>每組選一張推薦卡</small></button></nav>'
    +'<div class="v9-b">'
    +'<details class="v9-sec" id="v9AiSet" open><summary>'+(cfg.cloud?'AI 設定（API key 存在雲端的 Apps Script，手機和電腦共用；不會傳回瀏覽器，也不寫進試算表）':'AI 設定（API key 只存在這台電腦的瀏覽器，不會寫進 HTML 或 Excel）')+'</summary>'
    +'<div class="v9-row"><label>服務</label><select id="v9Pv">'+Object.keys(PROVIDERS).map(function(k){return '<option value="'+k+'"'+(k===cfg.provider?' selected':'')+'>'+esc(PROVIDERS[k].label)+'</option>';}).join('')+'</select></div>'
    +'<div class="v9-row" id="v9PresetRow"><label>快速套用</label>'+PRESETS.map(function(p){return '<button type="button" data-preset="'+p.id+'">'+esc(p.label)+'</button>';}).join('')+'</div>'
    +'<div class="v9-row" id="v9BaseRow"><label>Base URL</label><input type="text" id="v9Base" style="flex:1;min-width:260px"></div>'
    +'<div class="v9-row"><label>模型</label><input type="text" id="v9Model" style="flex:1;min-width:220px"></div>'
    +'<div class="v9-row"><label>API key</label><input type="password" id="v9Key" style="flex:1;min-width:260px" autocomplete="off"><button type="button" id="v9KeyShow">顯示</button><button type="button" id="v9KeyDel">'+(cfg.cloud?'從雲端移除':'清除這台電腦的 key')+'</button>'+(cfg.cloud?'<button type="button" id="v9KeyCloud">存到雲端</button>':'')+'</div>'+(cfg.cloud?'<div class="v9-muted" id="v9KeyMig" style="display:none"></div>':'')
    +'<div class="v9-muted" id="v9KeyHelp"></div>'
    +'<div class="v9-row"><button type="button" id="v9Test">🔌 測試連線</button><span class="v9-muted">檢查 key、網路和模型，不會送出交辦內容</span></div>'
    +'<pre id="v9TestOut" class="v9-test" style="display:none"></pre>'
    +'<div class="v9-muted">⚠ 免費方案（Gemini 免費層、OpenRouter 免費模型）可能會用你送出的內容改善產品，所以下面一律先遮罩、讓你看過再送。</div>'
    +'</details>'
    +'<div class="v16-st" data-st="1"><div class="v9-row" style="margin-top:0"><label for="v9Note">貼上會議筆記、口頭交辦或錄音轉文字，零散沒關係</label></div>'
    +'<textarea id="v9Note" placeholder="例：&#10;Excel 與 Google Sheet 整合&#10;有人詢問如何將 Excel 資料改成自己的資料來源，以及需要修改哪些程式內容。&#10;提出的較簡單做法是將 Excel 資料放入 Google Sheet，再透過 GS API 讀取或寫入…"></textarea>'
    +'<div class="v9-row v16-p1f"><span class="v9-muted">不會送出：SOP、工作回報、備註、Excel 其他內容</span><span class="sp"></span><button type="button" class="primary" id="v9Mask">下一步：遮罩並預覽 →</button></div></div>'
    +'<div class="v16-st" data-st="2"><div id="v9Prev" style="display:none"><div class="v16-p2"><div class="v16-p2l"><div class="v9-row" style="margin-top:0"><b>實際會送給 AI 的交辦內容（可以再改）</b></div>'
    +'<textarea id="v9Masked" style="min-height:220px"></textarea><div class="v9-muted" id="v9MaskCnt"></div></div>'
    +'<div class="v16-p2r"><b>會一起送出的資料</b><div class="v9-muted" id="v9Also"></div>'
    +'<details class="v11-hist" id="v11Hist"><summary>看會一起送出的「近 12 個月專案」內容</summary><pre class="v9-test" id="v11HistTxt"></pre></details></div></div>'
    +'<div class="v9-row v16-p2f"><button type="button" class="v16-back" data-v16s="1">← 回上一步</button><span class="sp"></span><span class="v9-muted" id="v9Busy"></span><button type="button" id="v9Stop" style="display:none">取消</button><button type="button" class="primary" id="v9Send">送出給 AI →</button></div></div></div>'
    +'<div class="v9-err" id="v9AiErr"></div>'
    +'<div class="v16-st" data-st="3"><div class="v9-ok" id="v9AiOk"></div><div id="v9Res"></div></div>'
    +'</div>'
    +'<div class="v9-f"><button type="button" data-a="x">關閉</button><button type="button" class="v16-back3" data-v16s="2">← 回上一步</button><span class="sp"></span><span class="v9-muted" id="v9LandCnt"></span><button type="button" class="primary" id="v9Land" disabled>排入勾選的項目</button></div>',true);
  var $=function(id){return back.querySelector('#'+id);};
  var err=$('v9AiErr');
  /* v16：三步驟（① 貼上交辦 → ② 確認送出內容 → ③ 挑流程・排入）；AI 設定收到右上角 */
  var v16Dlg=back.querySelector('.v9-dlg'); v16Dlg.classList.add('v16-ai');
  var v16SetB=$('v16AiSetBtn'), V16SEL=0;
  function v16SetLbl(){
    var pv=(PROVIDERS[cfg.provider]||{}).label||cfg.provider, k=(cfg.keys[cfg.provider]||'');
    v16SetB.textContent='AI 設定：'+String(pv).replace(/（.*?）/g,'').trim()+(k?'・key 已設定 ✓':'・還沒填 key');
    v16SetB.classList.toggle('nokey',!k);
  }
  v16SetB.onclick=function(){v16Dlg.classList.toggle('v16-setopen');};
  if(!(cfg.keys[cfg.provider]||''))v16Dlg.classList.add('v16-setopen');
  try{v16SetLbl();}catch(e){}
  back.addEventListener('change',function(){try{v16SetLbl();}catch(e){}});
  back.addEventListener('input',function(e){if(e.target&&e.target.id==='v9Key'){try{readCfg();v16SetLbl();}catch(x){}}});
  function setStep(n){
    n=+n; var hasPrev=$('v9Prev').style.display!=='none';
    if(n===2&&!hasPrev)return; if(n===3&&!groups.length)return;
    v16Dlg.setAttribute('data-step',n);
    [].slice.call(v16Dlg.querySelectorAll('.v16-sb')).forEach(function(b){var s=+b.dataset.v16s;
      b.classList.toggle('on',s===n); b.classList.toggle('done',s<n); b.setAttribute('aria-current',s===n?'step':'false');
      b.disabled=(s===2&&!hasPrev)||(s===3&&!groups.length);});
    try{back.scrollTop=0;}catch(e){}
    if(n===1)setTimeout(function(){try{$('v9Note').focus();}catch(e){}},0);
  }
  back.addEventListener('click',function(e){
    var b=e.target.closest&&e.target.closest('[data-v16s]'); if(b&&back.contains(b)){e.preventDefault();setStep(b.dataset.v16s);return;}
    var g=e.target.closest&&e.target.closest('[data-v16g]'); if(g&&back.contains(g)){V16SEL=g.dataset.v16g==='notes'?'notes':+g.dataset.v16g;v16Sel();}
  });
  function v16Wrap(h){
    if(!groups.length)return h;
    if(V16SEL!=='notes'&&!(V16SEL<groups.length))V16SEL=0;
    if(V16SEL==='notes'&&!notes.length)V16SEL=0;
    var nav='<div class="v16-gnh">AI 分成 '+groups.length+' 組，一組＝一個專案</div>'+groups.map(function(g,gi){
      var c=g.sel!=null?g.cards[g.sel]:null, st, cls='';
      if(!g.on){st='這組不排入';cls=' off';}
      else if(g.stale){st='⚠ 待辦有變動，推薦卡可能不準';cls=' warn';}
      else if(!c){st='最像的只有「中」，請先點一張卡';cls=' warn';}
      else st='已選：'+(c.type==='past'?'沿用 '+c.label:c.label)+(c.sim?'（'+c.sim+'）':'');
      return '<button type="button" class="v16-gi'+cls+(gi===V16SEL?' on':'')+'" data-v16g="'+gi+'"><span class="v16-gk" aria-hidden="true">'+(g.on?'✓':'')+'</span>'
        +'<span class="v16-gt"><small>第 '+(gi+1)+' 組・待辦 '+g.items.length+' 項</small><b>'+esc(g.topic||g.name||'')+'</b><small class="v16-gs">'+esc(st)+'</small></span></button>';
    }).join('')+(notes.length?'<button type="button" class="v16-gi'+(V16SEL==='notes'?' on':'')+'" data-v16g="notes"><span class="v16-gt"><b>沒轉成待辦的背景資訊（'+notes.length+'）</b><small>可以轉成待辦到某一組</small></span></button>':'');
    return '<div class="v16-res"><nav class="v16-gnav" aria-label="分組">'+nav+'</nav><div class="v16-gmain">'+h+'</div></div>';
  }
  function v16Sel(){
    var box=$('v9Res'); if(!box)return;
    [].slice.call(box.querySelectorAll('.v11-g[data-g]')).forEach(function(el){el.style.display=(String(V16SEL)===el.dataset.g)?'':'none';});
    var nt=box.querySelector('.v11-notes'); if(nt)nt.style.display=(V16SEL==='notes')?'':'none';
    [].slice.call(box.querySelectorAll('.v16-gi')).forEach(function(b){b.classList.toggle('on',b.dataset.v16g===String(V16SEL));});
  }
  setStep(1);

  function fillCfg(){
    var pv=$('v9Pv').value; $('v9Model').value=cfg.models[pv]||PROVIDERS[pv].model; $('v9Key').value=cfg.cloud?'':(cfg.keys[pv]||'');
    if(cfg.cloud){ $('v9Key').placeholder=cfg.keys[pv]?('已存在雲端（'+cfg.keys[pv]+'）・要換 key 才貼新的'):'貼上 API key，再按「存到雲端」';
      var mg=$('v9KeyMig'), lk=String((cfg.localKeys||{})[pv]||'').trim();
      if(mg){ if(lk&&!cfg.keys[pv]){ mg.style.display=''; mg.innerHTML='這台電腦原本存有一組 key（…'+esc(lk.slice(-4))+'）。 <button type="button" id="v9KeyMove">移到雲端</button>';
          $('v9KeyMove').onclick=function(){ this.disabled=true; window.V19AI.setKey(pv,lk).then(function(st){ cfg.keys[pv]=(st.keys||{})[pv]||''; window.V19AI.dropLocal(pv); cfg.localKeys[pv]=''; fillCfg(); try{v16SetLbl();}catch(e){} }).catch(function(e){alert('沒有存到雲端：'+(e.message||e));}); }; }
        else mg.style.display='none'; } }
    $('v9Base').value=cfg.base||PROVIDERS.openai.base; $('v9BaseRow').style.display=pv==='openai'?'':'none'; $('v9PresetRow').style.display=pv==='openai'?'':'none';
    $('v9KeyHelp').textContent='取得 key：'+PROVIDERS[pv].keyHelp+(pv==='gemini'?'。模型可填 gemini-flash-latest（自動用最新的 Flash），或 AI Studio 列出的其他型號。':'');
  }
  function readCfg(){var pv=$('v9Pv').value;cfg.provider=pv;cfg.models[pv]=$('v9Model').value.trim()||PROVIDERS[pv].model;if(!cfg.cloud)cfg.keys[pv]=$('v9Key').value.trim();if(pv==='openai')cfg.base=$('v9Base').value.trim()||PROVIDERS.openai.base;saveCfg(cfg);}
  fillCfg();
  $('v9Pv').onchange=function(){cfg.provider=$('v9Pv').value;saveCfg(cfg);fillCfg();};
  ['v9Model','v9Key','v9Base'].forEach(function(id){$(id).onchange=readCfg;});
  back.querySelectorAll('[data-preset]').forEach(function(b){b.onclick=function(){var p=PRESETS.filter(function(x){return x.id===b.dataset.preset;})[0];$('v9Base').value=p.base;$('v9Model').value=p.model;readCfg();};});
  $('v9KeyShow').onclick=function(){var k=$('v9Key');k.type=k.type==='password'?'text':'password';this.textContent=k.type==='password'?'顯示':'隱藏';};
  $('v9KeyDel').onclick=function(){var pv=$('v9Pv').value;
    if(cfg.cloud){ if(!cfg.keys[pv])return; if(!confirm('從雲端移除 '+PROVIDERS[pv].label+' 的 API key？移除後手機和電腦都要重新設定。'))return;
      window.V19AI.setKey(pv,'').then(function(){cfg.keys[pv]='';fillCfg();try{v16SetLbl();}catch(e){}}).catch(function(e){alert('沒有移除：'+(e.message||e));}); return; }
    cfg.keys[pv]='';saveCfg(cfg);$('v9Key').value='';};
  if($('v9KeyCloud'))$('v9KeyCloud').onclick=function(){var pv=$('v9Pv').value,k=$('v9Key').value.trim(),b=this; if(!k){$('v9Key').focus();return;}
    b.disabled=true; b.textContent='存到雲端中…';
    window.V19AI.setKey(pv,k).then(function(st){ cfg.keys[pv]=(st.keys||{})[pv]||''; $('v9Key').value=''; fillCfg(); try{v16SetLbl();}catch(e){} b.textContent='已存到雲端 ✓'; setTimeout(function(){b.textContent='存到雲端';},2500); })
      .catch(function(e){ alert('沒有存到雲端：'+(e.message||e)); b.textContent='存到雲端'; }).then(function(){b.disabled=false;}); };
  back.querySelector('[data-a=x]').onclick=function(){if(groups.length&&!confirm('AI 整理的結果還沒排入，確定關閉？'))return;if(running)running.ctl.abort();back.close();};

  $('v9Mask').onclick=function(){
    err.textContent='';
    var note=$('v9Note').value.trim(); if(!note){err.textContent='⚠ 請先貼上交辦內容。';return;}
    masked=maskText(note);
    $('v9Masked').value=masked.text;
    var cnt=Object.keys(masked.count).map(function(k){return k+' '+masked.count[k]+' 處';});
    $('v9MaskCnt').textContent=cnt.length?('已遮罩：'+cnt.join('、')+'。人名、客戶名不會自動遮，請在下面直接刪改。'):'沒有找到需要遮罩的電話／信箱／編號。人名、客戶名不會自動遮，請在下面直接刪改。';
    ctx=buildCtx();
    var hm=Object.keys(ctx.histMask).map(function(k){return k+' '+ctx.histMask[k]+' 處';});
    $('v9Also').textContent='會一起送出：〈循環步驟表〉的類別與步驟（'+ctx.cats.length+' 個類別）、近 12 個月 '+ctx.H.length+' 個專案的名稱與 '+ctx.nSub+' 筆子任務名稱（每筆 '+HIST_SUB_MAX+' 字內，約 '+ctx.histTxt.length+' 字'+(hm.length?'，已遮罩 '+hm.join('、'):'')+'；子任務裡的同事名字不會自動遮罩）、負責人清單的簡稱（'+ctx.owners.length+' 位）、今天日期。';
    $('v11HistTxt').textContent=ctx.histTxt||'（近 12 個月沒有專案）';
    $('v9Prev').style.display=''; setStep(2);
  };
  var running=null;
  function busyStart(label){
    var st={t0:Date.now(),label:label||'',ctl:new AbortController(),tick:null,waitUntil:0};
    st.tick=setInterval(function(){var sec=Math.floor((Date.now()-st.t0)/1000), w=st.waitUntil>Date.now()?'（'+Math.ceil((st.waitUntil-Date.now())/1000)+' 秒後重試）':'';
      $('v9Busy').textContent='⏳ '+st.label+'　已等 '+sec+' 秒'+w; var rb=back.querySelector('.v11-rbusy'); if(rb)rb.textContent='⏳ '+st.label+'　已等 '+sec+' 秒'+w;},250);
    running=st; $('v9Send').disabled=true; $('v9Test').disabled=true; $('v9Stop').style.display=''; setRecDisabled(true); return st;
  }
  function busyEnd(){ if(running){clearInterval(running.tick);running=null;} $('v9Busy').textContent=''; $('v9Stop').style.display='none'; $('v9Send').disabled=false; $('v9Test').disabled=false; setRecDisabled(false);
    back.querySelectorAll('.v11-rbusy').forEach(function(x){x.textContent='';}); }
  function setRecDisabled(on){back.querySelectorAll('[data-rerec]').forEach(function(b){b.disabled=on;});}
  function hooksFor(st){return {signal:st.ctl.signal,timeout:AI_TIMEOUT_BIG,lantern:st.label,
    status:function(model,tries,i){st.label=(i>0?'已改用 ':'用 ')+model+' 整理中'+(tries>1?'（第 '+tries+' 次）':'')+'…';st.waitUntil=0;},
    wait:function(ms){st.waitUntil=Date.now()+ms;}};}
  function showErr(e){
    if(e.kind==='cancel'){err.textContent='已取消。';return;}
    var m=e.kind==='nokey'||e.kind==='emptyres'?e.message:plainErr(e,cfg.provider);
    err.textContent='✕ '+m+(e.log&&e.log.length>1?'\n嘗試紀錄：'+e.log.join(' → '):'')+(e.kind==='http'?'\n（原始訊息：'+String(e.message).slice(0,160)+'）':'');
  }
  $('v9Stop').onclick=function(){ if(running)running.ctl.abort(); };
  $('v9Test').onclick=function(){
    readCfg(); var out=$('v9TestOut'); out.style.display=''; out.textContent='測試中…';
    var st=busyStart('測試連線中');
    testAI(cfg,st.ctl.signal).then(function(lines){out.textContent=lines.join('\n');},function(e){out.textContent=e.kind==='cancel'?'已取消測試。':('✕ '+(e.message||e));}).then(busyEnd);
  };
  $('v9Send').onclick=function(){
    readCfg(); err.textContent=''; $('v9AiOk').textContent='';
    var txt=$('v9Masked').value.trim(); if(!txt){err.textContent='⚠ 要送出的內容是空的。';return;}
    if(groups.length&&!confirm('重新送出會取代下面還沒排入的整理結果，確定嗎？'))return;
    if(!ctx)ctx=buildCtx();
    var P=buildPrompt(ctx,txt,null);
    var st=busyStart('AI 整理中…');
    callAI(cfg,P,hooksFor(st)).then(function(r){
      var gs=toGroups(r.res,ctx);
      if(!gs.length)throw aiErr('emptyres',0,'AI 沒有整理出任何待辦，請把交辦內容寫具體一點再試。');
      groups=gs; notes=toNotes(r.res);
      $('v9AiOk').textContent='✓ 由「'+r.model+'」整理完成'+(r.switched?'（前面的型號忙線，已自動改用這個）':'')+'：'+groups.length+' 組、'+groups.reduce(function(a,g){return a+g.items.length;},0)+' 個待辦。';
      v16Dlg.classList.remove('v16-setopen'); render(); setStep(3);
    }).catch(showErr).then(busyEnd);
  };
  /* 🔄 重新推薦這組：只送這一組的待辦（標題、原文）＋同一份類別與歷史 */
  function reRecommend(gi){
    var g=groups[gi]; if(!g||running)return;
    readCfg(); err.textContent='';
    if(!ctx)ctx=buildCtx();
    var P=buildPrompt(ctx,'',{items:g.items,topic:g.topic});
    var st=busyStart('重新推薦「'+g.topic+'」…');
    callAI(cfg,P,hooksFor(st)).then(function(r){
      var rg=(r.res.groups||[])[0]; if(!rg)throw aiErr('emptyres',0,'AI 沒有回傳推薦結果，請再按一次。');
      var idMap={}; g.items.forEach(function(it){idMap[it.id]=it.id;});
      g.cards=buildCards(rg.cards,g,ctx,idMap); pickDefault(g); g.stale=false;
      var tp=oneLine(rg.topic,20); if(tp&&!g.nameEdited){g.topic=tp;}
      if(!g.nameEdited)g.name=null;
      $('v9AiOk').textContent='✓ 已重新推薦「'+g.topic+'」（'+r.model+'）。';
      render();
    }).catch(showErr).then(busyEnd);
  }

  function itemTag(it){return it.kind==='推測'?'<span class="v11-tag guess" title="AI 從討論內容推測的待辦">🔍推測</span>':'<span class="v11-tag sure" title="筆記裡明確交辦">💬明確</span>';}
  function moveOpts(gi){
    return '<option value="">歸到…</option>'+groups.map(function(g,j){return '<option value="'+j+'"'+(j===gi?' disabled':'')+'>第 '+(j+1)+' 組：'+esc(g.topic)+(j===gi?'（目前）':'')+'</option>';}).join('')+'<option value="new">＋ 新專案</option>';
  }
  function cardHTML(g,gi,c,ci){
    var pl=planCard(c), nOn=pl.n, nStep=stepsOfCat(c.cat).length;
    var icon=c.type==='cat'?'📋':(c.type==='past'?'🕘':'🧩');
    var title=c.type==='past'?('沿用 '+c.label):c.label;
    var meta=c.type==='temp'?('其他·臨時交辦・'+nOn+' 列'):(c.type==='past'?(c.cat+'・上次做了 '+Object.keys(c.past.used).length+' 步・勾 '+nOn+' 列'):(nStep+' 步・勾 '+nOn+' 列'));
    return '<button type="button" class="v11-cd'+(g.sel===ci?' sel':'')+'" data-cd="'+gi+'|'+ci+'" aria-pressed="'+(g.sel===ci)+'">'
      +'<div class="t">'+icon+' '+esc(title)+(c.sim?' <span class="v11-sim '+(c.sim==='高'?'hi':'md')+'">相似度 '+c.sim+'</span>':'')+'</div>'
      +(c.reason?'<div class="r">'+esc(c.reason)+'</div>':'')+'<div class="m">'+esc(meta)+'</div></button>';
  }
  function stepCell(c,r){
    var tp=r.tp||{name:''}, k=F.kindOf(rowTp(r)), h='';
    if(c.type==='temp')h=esc(r.no+'. '+(TEMP_NAMES[r.no]||tp.name));
    else h=esc(r.no+'. '+tp.name);
    var sub=[]; if(k!=='執行')sub.push(k); if(!r.std&&c.type!=='temp')sub.push('加列');
    if(c.type==='past'&&r.std&&c.past.used[r.no])sub.push('上次有做');
    if(r.btp)sub.push('借用：'+r.btp.cat+' #'+r.btp.no+' '+r.btp.name);
    if(c.type!=='temp'&&tp.sop)sub.push('📖有 SOP');
    return h+(sub.length?'<div class="v9-muted">'+esc(sub.join('・'))+'</div>':'');
  }
  function rowTag(g,r){
    if(!r.items.length)return '';
    var guess=r.items.every(function(id){var it=itemOf(g,id);return it&&it.kind==='推測';});
    return guess?'<span class="v11-tag guess">🔍</span>':'<span class="v11-tag sure">💬</span>';
  }
  function render(){
    var box=$('v9Res'), h='';
    if(groups.length)h+='<div class="v9-muted" style="margin:6px 0 2px">每組＝一個專案。點一張推薦卡看步驟；💬＝筆記裡明確交辦、🔍＝AI 推測的待辦、沒有標記的是照流程補上的步驟。</div>';
    groups.forEach(function(g,gi){
      var card=g.sel!=null?g.cards[g.sel]:null, pl=card?planCard(card):null;
      if(!g.nameEdited||g.name==null)g.name=autoName(g);
      var nm=g.items.filter(function(it){return it.kind==='明確';}).length;
      h+='<div class="v9-card v11-g'+(g.on?'':' off')+'" data-g="'+gi+'"><div class="hd"><input type="checkbox" data-gon="'+gi+'"'+(g.on?' checked':'')+' title="這組要不要排入">'
        +'<b class="v11-gno">第 '+(gi+1)+' 組</b>'
        +'<input type="text" data-gname="'+gi+'" value="'+esc(g.name)+'" style="flex:1;min-width:300px" title="專案名稱（換卡片時會自動更新；你改過就不再自動改）">'
        +'<label class="v9-muted">期限 <input type="date" data-gdl="'+gi+'" value="'+esc(g.deadline)+'"></label></div>';
      /* 待辦清單 */
      h+='<details class="v11-items"'+(g.items.length<=6?' open':'')+'><summary>待辦 '+g.items.length+' 項（💬明確 '+nm+'・🔍推測 '+(g.items.length-nm)+'）</summary><table class="v9-tbl"><tbody>';
      g.items.forEach(function(it){
        h+='<tr><td style="white-space:nowrap;width:1%">'+itemTag(it)+'</td><td style="width:100%">'+esc(it.title)+(it.quote?'<div class="v9-muted">原文：'+esc(it.quote)+'</div>':'')+'</td>'
          +'<td style="white-space:nowrap">'+(it.deadline?'<span class="v9-muted">期限 '+esc(dayTxt(it.deadline))+'</span>':'')+'</td>'
          +'<td style="white-space:nowrap"><select style="max-width:220px" data-mv="'+gi+'|'+it.id+'" title="AI 分錯組的話，搬到別組或另開新專案">'+moveOpts(gi)+'</select></td></tr>';
      });
      h+='</tbody></table></details>';
      /* 推薦卡 */
      h+='<div class="v11-cardsHd"><span>推薦的流程</span>'
        +(g.stale?'<span class="v11-stale">⚠ 待辦有變動，推薦卡可能不準</span>':'')
        +'<button type="button" class="'+(g.stale?'primary ':'')+'v11-rerec" data-rerec="'+gi+'">🔄 重新推薦這組</button><span class="v9-muted v11-rbusy"></span>'
        +'<span class="sp"></span><select data-gaddcat="'+gi+'" title="推薦卡都不對時，手動改用某個類別"><option value="">＋ 改用其他類別…</option>'
        +catalog().filter(function(c){return c.cat!==TEMP_CAT;}).map(function(c){return '<option value="'+esc(c.cat)+'">'+esc(c.cat)+'（'+c.steps.length+' 步）</option>';}).join('')+'</select></div>';
      h+='<div class="v11-cards">'+g.cards.map(function(c,ci){return cardHTML(g,gi,c,ci);}).join('')+'</div>';
      if(!card){
        h+='<div class="v11-pick">👆 這組最像的只有「中」，請先點一張推薦卡（或改用其他類別），才會排入。</div></div>';
        return;
      }
      /* 步驟表 */
      h+='<table class="v9-tbl v11-steps"><thead><tr><th></th><th>步驟</th><th>子任務名稱（可改）</th><th>負責人</th><th>日期</th></tr></thead><tbody>';
      card.rows.forEach(function(r,ri){
        var late=g.deadline&&r.on&&r.e&&dv(r.e)>dv(g.deadline);
        var quotes=r.items.map(function(id){var it=itemOf(g,id);return it&&it.quote?it.quote:'';}).filter(Boolean);
        h+='<tr class="'+(r.on?'':'off')+(r.std?'':' v11-extra')+'"><td><input type="checkbox" data-rs="'+gi+'|'+ri+'"'+(r.on?' checked':'')+'></td>'
          +'<td class="v11-stp">'+stepCell(card,r)+'</td>'
          +'<td><div class="v11-nmw">'+rowTag(g,r)+'<input type="text" class="nm" data-rn="'+gi+'|'+ri+'" value="'+esc(r.name)+'"'+(r.on?'':' disabled')+'></div>'
          +(quotes.length?'<div class="v9-muted">原文：'+esc(quotes.join('／'))+'</div>':'')+'</td>'
          +'<td><select data-ro="'+gi+'|'+ri+'"'+(r.on?'':' disabled')+'>'+ownOpts(rowOwner(g,r))+'</select></td>'
          +'<td style="white-space:nowrap" class="'+(late?'v9-over':'')+'">'+(r.on?dayTxt(r.s)+(r.e!==r.s?' → '+dayTxt(r.e):''):'—')+(late?'<div>⚠ 超過期限</div>':'')+'</td></tr>';
      });
      h+='</tbody></table>';
      var over=g.deadline&&pl.last&&dv(pl.last)>dv(g.deadline)?C.wdCount(ad(g.deadline,1),pl.last):0;
      if(over)h+='<div class="v9-over" style="margin-top:6px">⚠ 照標準工時排，最後一步 '+dayTxt(pl.last)+' 才完成，超過期限 '+dayTxt(g.deadline)+' 共 '+over+' 個工作天。可勾掉步驟，或排入後在甘特圖壓縮日期。</div>';
      h+='</div>';
    });
    if(notes.length){
      h+='<details class="v9-sec v11-notes" open><summary>AI 判斷為背景資訊、沒有轉成待辦（'+notes.length+'）</summary><table class="v9-tbl"><tbody>';
      notes.forEach(function(n,ni){
        h+='<tr><td>'+esc(n.text||n.quote)+(n.quote&&n.text?'<div class="v9-muted">原文：'+esc(n.quote)+'</div>':'')+'</td>'
          +'<td style="white-space:nowrap"><select data-nt="'+ni+'"><option value="">轉成待辦到…</option>'+groups.map(function(g,j){return '<option value="'+j+'">第 '+(j+1)+' 組：'+esc(g.topic)+'</option>';}).join('')+'<option value="new">＋ 新專案</option></select></td></tr>';
      });
      h+='</tbody></table></details>';
    }
    box.innerHTML=v16Wrap(h); wireRes(); cntLand(); v16Sel();
  }
  function moveItem(gi,id,to){
    var g=groups[gi], it=itemOf(g,id); if(!it)return;
    g.items=g.items.filter(function(x){return x.id!==id;});
    g.cards.forEach(function(c){removeItemFromCard(c,id);});
    g.stale=true;
    var target;
    if(to==='new'){target=newGroupWith(it);groups.push(target);}
    else{target=groups[+to];addItemTo(target,it);}
    if(!g.items.length)groups.splice(gi,1);
  }
  function wireRes(){
    var box=$('v9Res');
    function ab(x){var a=x.split('|');return {g:groups[+a[0]],gi:+a[0],k:a[1]};}
    box.querySelectorAll('[data-gon]').forEach(function(x){x.onchange=function(){groups[+x.dataset.gon].on=x.checked;render();};});
    box.querySelectorAll('[data-gname]').forEach(function(x){x.oninput=function(){var g=groups[+x.dataset.gname];g.name=x.value;g.nameEdited=true;};});
    box.querySelectorAll('[data-gdl]').forEach(function(x){x.onchange=function(){groups[+x.dataset.gdl].deadline=x.value;render();};});
    box.querySelectorAll('[data-cd]').forEach(function(x){x.onclick=function(){var a=ab(x.dataset.cd);a.g.sel=+a.k;render();};});
    box.querySelectorAll('[data-rerec]').forEach(function(x){x.onclick=function(){reRecommend(+x.dataset.rerec);};});
    box.querySelectorAll('[data-gaddcat]').forEach(function(x){x.onchange=function(){var g=groups[+x.dataset.gaddcat],cat=x.value;if(!cat)return;
      var ex=-1; g.cards.forEach(function(c,i){if(c.type==='cat'&&c.cat===cat)ex=i;});
      if(ex<0){g.cards.splice(g.cards.length-1,0,localCatCard(g,cat));ex=g.cards.length-2;}
      g.sel=ex; render();};});
    box.querySelectorAll('[data-rs]').forEach(function(x){x.onchange=function(){var a=ab(x.dataset.rs),c=a.g.cards[a.g.sel];c.rows[+a.k].on=x.checked;render();};});
    box.querySelectorAll('[data-rn]').forEach(function(x){x.oninput=function(){var a=ab(x.dataset.rn),c=a.g.cards[a.g.sel];c.rows[+a.k].name=x.value;};});
    box.querySelectorAll('[data-ro]').forEach(function(x){x.onchange=function(){var a=ab(x.dataset.ro),c=a.g.cards[a.g.sel];c.rows[+a.k].owner=x.value;};});
    box.querySelectorAll('[data-mv]').forEach(function(x){x.onchange=function(){if(!x.value)return;var a=ab(x.dataset.mv);moveItem(a.gi,a.k,x.value);render();};});
    box.querySelectorAll('[data-nt]').forEach(function(x){x.onchange=function(){if(!x.value)return;var ni=+x.dataset.nt,n=notes[ni];
      var it={id:'i'+(++ITEM_SEQ),title:oneLine(n.text||n.quote,60),kind:'推測',owner:own0(),deadline:'',hours:null,quote:n.quote||''};
      if(x.value==='new')groups.push(newGroupWith(it)); else addItemTo(groups[+x.value],it);
      notes.splice(ni,1); render();};});
  }
  function landable(g){if(!g.on||g.sel==null)return 0;return g.cards[g.sel].rows.filter(function(r){return r.on;}).length;}
  function cntLand(){
    var ng=0,nt=0,nPick=0; groups.forEach(function(g){var n=landable(g);if(n){ng++;nt+=n;} if(g.on&&g.sel==null)nPick++;});
    $('v9LandCnt').textContent=groups.length?('排入 '+ng+' 個專案、'+nt+' 筆子任務'+(nPick?'（另有 '+nPick+' 組還沒選推薦卡，不會排入）':'')):'';
    $('v9Land').disabled=!nt;
  }
  $('v9Land').onclick=function(){
    err.textContent=''; var seen={}, bad='';
    groups.forEach(function(g){if(!landable(g))return;var nm=String(g.name||'').trim();
      if(!nm)bad=bad||'有專案沒有名稱。'; else if(projTaken(nm)||seen[nm])bad=bad||('專案名稱「'+nm+'」已經有人用了，請換一個。'); seen[nm]=1;});
    if(bad){err.textContent='⚠ '+bad;return;}
    var np=0,nt=0;
    groups.forEach(function(g){
      if(!landable(g))return; var nm=g.name.trim(), card=g.cards[g.sel]; planCard(card); np++;
      card.rows.forEach(function(r){
        if(!r.on)return;
        var note='由 AI 交辦排入'+(card.type==='temp'?'（臨時交辦重組'+(r.btp?'｜參考：'+r.btp.cat+'#'+r.btp.no:'')+'）':'')+(card.type==='past'?'｜沿用：'+card.past.name:'');
        var qs=r.items.map(function(id){var it=itemOf(g,id);return it&&it.quote?it.quote:'';}).filter(Boolean);
        if(qs.length)note+='｜原文：'+qs.join('／');
        var tp=card.type==='temp'?tempTp(r.no):(r.tp||F.tplOf(card.cat,r.no));
        var t=F.landNode(card.cat,nm,tp,r.s,r.e,[],note,'');
        t.nf=String(r.name||tp.name).trim()||tp.name; t.n=t.nf.split('\n')[0].slice(0,60); t.o=rowOwner(g,r)||own0();
        if(card.type==='temp')t.hrs=rowHrs(r);
        nt++;
      });
    });
    groups=[]; back.close(); refreshAll();
    setTimeout(function(){alert('已排入 '+np+' 個專案、'+nt+' 筆子任務（尚未寫入試算表）。\n可到甘特圖或日曆排程調整，確認後按「儲存」。');},30);
  };
}
V9.openAI=openAI;

/* ================================================================
   按鈕與每月自動跳出
   ================================================================ */
function updBtns(){
  var bar=document.getElementById('expBar'); if(!bar)return;
  var g=document.getElementById('v9GenBtn'), a=document.getElementById('v9AiBtn');
  if(!g){
    g=document.createElement('button'); g.id='v9GenBtn'; g.type='button'; g.onclick=openGen;
    a=document.createElement('button'); a.id='v9AiBtn'; a.type='button'; a.textContent='🎙 交辦轉任務（AI）'; a.onclick=openAI;
    bar.insertBefore(a,bar.firstChild); bar.insertBefore(g,a);
  }
  var n=0; try{n=genCandidates().length;}catch(e){}
  g.innerHTML='📅 本月週期任務'+(n?'<span class="v9-badge">'+n+'</span>':'');
  g.disabled=!APP.src; a.disabled=!APP.src;
}
V9.updBtns=updBtns;
/* 匯出列每次更新（新增／修改／排入後）就順便更新按鈕上的數字 */
var _ubT=null;
(function(){var st=document.getElementById('expSt'); if(!st||!window.MutationObserver)return;
  new MutationObserver(function(){clearTimeout(_ubT);_ubT=setTimeout(function(){try{updBtns();}catch(e){}},50);}).observe(st,{childList:true,characterData:true,subtree:true});})();
var _setData=window.setData;
window.setData=function(data){
  wantScroll=true;
  var r=_setData.apply(null,arguments);
  try{
    updBtns();
    if(APP.src&&(data&&data.t&&data.t.length)){
      var mk=TD().slice(0,7), list=genCandidates();
      if(list.length&&lsGet(AUTOK,'')!==mk){lsSet(AUTOK,mk);setTimeout(openGen,60);}
    }
  }catch(e){console.error(e);}
  return r;
};
try{setData=window.setData;}catch(e){}
updBtns();
})();
