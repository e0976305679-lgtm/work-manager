/* flow.js——日曆排程與流程卡：排入、結案、改日期 */
/* ================================================================
   v7（依 2026-09-17 grill 共識）
   - 「顯示已完成」：全部案子，只看試算表原值（進度 100、沒暫停；【結案】列照畫）；當天明細「已確定」同一套
   - 日期不合理的已完成不畫：✓ 日在今天之後／疑似掛錯期（日期比上一期基準日還早）→ 頂端警告＋一鍵修正，
     按下後保留「已處理，儲存後生效」＋復原
   - 一般節點照網頁現值：網頁已標完成、Excel 還沒完成的照畫（綠點）；Excel 已完成而網頁有改動的 ✓ 加橘點
   - 儀表板「各專案進度」改為流程卡清單（FLOWDASH）：子任務 ≥3 筆顯示卡片、≤2 筆折疊（雙擊／▸ 攤開）；
     排入類按鈕跳到日曆（當天「排入」分頁或月曆下方流程卡），修正類按鈕當場做
   - 匯出補日期改名：只改開始日／預計完成日／完成日不再算「動過這個案子」
   ================================================================ */
/* ================================================================
   工作流程顯示器（v6：依 2026-09-16 第三次 grill 共識修改，共三層）
   第三層：跳過的步驟
   - 後面步驟已經有任務、前面步驟還沒排 →「待補排」：不畫推測節點；流程卡可選日期排入或「略過這一步」；
     日曆每天的「排入」分頁多一組「待補排的步驟」（不分日期）；排入時預告後面哪幾步會變等待中
   - 略過＝任務主表寫一列：子任務名稱「【略過】步驟名」、進度 100、完成日＝當天、開始日／預計完成日留空；
     儀表板與甘特圖不列這種列；可「取消略過」（未儲存直接撤回，已匯出則匯出時刪除該列）
   - 進度只算完成或略過的步驟；還有待補排就不算這一輪完成
   - 頂端警告：已完成但 ✓ 日（完成日，沒填用預計完成日）在今天之後 → 一鍵「還沒做，進度改回 0」或「做完了，完成日填今天」
   ----------------------------------------------------------------
   第二層：每一輪分開
   - 疑似多輪混在一起（只看：已結案後又有更晚開始的任務；或最後一步完成後，又出現「同一步已經完成過」的更晚任務）
     → 頂端警告、流程卡只列實際任務，推測／步驟完成判斷／排入／結案全部停用，改名重新載入後恢復
   - 匯出時：這次有動過、沒帶日期、沒被警告的案子，專案名稱補上「（最早開始日）」，沒有開始日用儲存當天；撞名加「·2」
   - 已完成／已結案的案子，流程卡加「開新一輪」：新名稱＝原名去掉舊日期＋（開始日），排入第一步（週期規則的案子請從週期預排排入）
   ----------------------------------------------------------------
   v6 第一層：資料正確性
   - 補排（排到過去的日子）改成三個按鈕：排入並標完成／只排入，不標完成／取消；標完成時完成日最晚記到今天
   - 提前結案只能選今天或以前的日期
   - 已完成任務的 ✓ 一律畫在實際完成日（沒填完成日才用預計完成日）；完成日早於開始日時只畫一個 ✓
   ----------------------------------------------------------------
   以下為 v5 原註記：
   - 日曆：每一列子任務只標節點（▶開始／■預計完成／◆單日），不再畫專案線
   - 點 ▶（含推測 ▷、已完成）→ 流程卡；點 ■／◆ → 小框改「預計完成日」（只改 H 欄這一格）
   - 小框：早於開始日擋下；週末假日只提醒；顯示 Excel 原值，可單筆還原
   - 同一個小框也用在「當天明細」與「流程卡」的「改結束日」
   - 每格最多 4 個節點：逾期結束 → 結束／單日 → 開始 → 週期預排 → 已完成 → 推測，其餘收「＋N」
   - 藍點＝本次排入未儲存；橘點＝預計完成日已改未儲存；打開流程卡時該專案節點加框、其他變淡
   - 推測一律從「真實的今天」起算；週期預排、排入、啟動、提前結案、負載計算維持原規則
   ================================================================ */
(function(){
'use strict';
if(window.__FLOW_INIT__)return; window.__FLOW_INIT__=true;
var C=window.CAL, APP=window.APP;
var p2=C.p2, TD=C.today, dv=C.dnum, ad=C.addD, esc2=C.esc, CLOSE=C.CLOSE_STEP;

var FLOW={cap:7.5, pred:true, showDone:false, mon:null, day:null, pick:null, dtab:'firm', open:null, openIn:'cal', allOpen:false, resch:null, showPaused:false,
  back:null, tgt:null, flashUntil:0, flashSel:null, notice:'', noticeUntil:0};
var V16ANTS='<svg class="v16-ants" aria-hidden="true" focusable="false"><rect pathLength="100"></rect></svg>';   /* v16：今天那格的虛線 */
var CARDMODE='cal', CARDBADGE='';                         /* v7：流程卡在儀表板（dash）或日曆（cal）上畫 */
function flashLive(){return !!(FLOW.flashUntil&&Date.now()<FLOW.flashUntil);}
function reduceMotion(){try{return window.matchMedia&&window.matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){return false;}}
window.__flowClearBack=function(){FLOW.back=null;};
var OPTIN={};
try{var _c=parseFloat(localStorage.getItem('flowCap'));if(_c>0&&_c<=24)FLOW.cap=_c;}catch(e){}
try{FLOW.pred=localStorage.getItem('flowPred')!=='0';}catch(e){}
function save(){try{localStorage.setItem('flowCap',FLOW.cap);localStorage.setItem('flowPred',FLOW.pred?'1':'0');}catch(e){}}
function VD(){return FLOW.day||TD();}
function md(s){var d=new Date(dv(s));return (d.getMonth()+1)+'/'+d.getDate();}
function hm(h){if(h==null)return '—';var m=Math.round(h*60);return (m>=60?Math.floor(m/60)+'h':'')+(m%60?(m%60)+'m':(m>=60?'':'0m'));}
function offMark(d){var o=C.offReason(d);return o?' <span class="offwarn" title="'+esc2(o)+'">⚠'+(C.holName(d)?'假日':'週末')+'</span>':'';}

/* ---------------- 模板 ---------------- */
function stepMap(){var m={};(APP.steps||[]).forEach(function(s){(m[s.cat]=m[s.cat]||[]).push(s);});Object.keys(m).forEach(function(k){m[k].sort(function(a,b){return a.no-b.no;});});return m;}
function tplOf(cat,no){var a=stepMap()[cat]||[];for(var i=0;i<a.length;i++)if(a[i].no===no)return a[i];return (APP.stepsOff||[]).filter(function(s){return s.cat===cat&&s.no===no;})[0]||null;}
function tplHrs(cat,no){var s=tplOf(cat,no);return (s&&s.hrs!=null)?+s.hrs:null;}
function kindOf(s){return (s&&s.kind)||'執行';}
function waitOf(s){return (s&&s.wait!=null)?+s.wait:0;}
function isWaitKind(k){return k==='等待'||k==='他人';}
function hrsOf(t){if(t.hrs!=null&&t.hrs!=='')return {h:+t.hrs,src:'self'};var h=tplHrs(t.cat,t.stp);return h!=null?{h:h,src:'tpl'}:{h:null,src:'none'};}
function spanOf(tp,start){
  var g=kindOf(tp);
  if(isWaitKind(g)){var d=Math.max(1,waitOf(tp));return {s:start,e:C.wdAdd(start,d-1),wait:true,days:d};}
  var h=tplHrs(tp.cat,tp.no), days=(h==null)?1:Math.max(1,Math.ceil(h/FLOW.cap));
  return {s:start,e:C.wdAdd(start,days-1),wait:false,days:days};
}

/* ---------------- 案子（類別＋專案）與流程 ---------------- */
function instances(){
  var g={},out=[];
  (FULL.t||[]).forEach(function(t){if(!t.p)return;var k=(t.cat||'')+'\u0001'+t.p;(g[k]=g[k]||[]).push(t);});
  Object.keys(g).forEach(function(k){var ts=g[k].slice().sort(function(a,b){return ((a.stp||0)-(b.stp||0))||String(a.s||'9999-99-99').localeCompare(String(b.s||'9999-99-99'));});   /* v11：同一步再依開始日 */
    out.push({key:k,cat:ts[0].cat,name:ts[0].p,tasks:ts});});
  out.forEach(function(i){i.ch=chain(i);});
  out.sort(function(a,b){return (a.ch.roundDone?1:0)-(b.ch.roundDone?1:0)||String(a.name).localeCompare(String(b.name),'zh-Hant');});
  return out;
}
function instByKey(key){var r=null;instances().forEach(function(i){if(i.key===key)r=i;});return r;}
/* 流程改過以後：新加的步驟不套用到記在「不套用的專案」的舊專案；停用的步驟只有做過的專案還看得到 */
function stepsForInst(inst){
  var has={}; inst.tasks.forEach(function(t){if(t.stp!=null)has[t.stp]=1;});
  return rangeSteps(inst).filter(function(s){return has[s.no]||(s.not||[]).indexOf(inst.name)<0;})
    .concat((APP.stepsOff||[]).filter(function(s){return s.cat===inst.cat&&has[s.no];})).sort(function(a,b){return a.no-b.no;});
}
function rangeSteps(inst){
  var sm=stepMap()[inst.cat]||[];
  if(C.isBundleProj(inst.cat,inst.name)){var br=C.bundleRulesOf(inst.cat); return sm.filter(function(s){return br.some(function(r){return s.no>=r.a&&s.no<=r.b;});});}
  var m=C.ruleOfProject(inst.cat,inst.name);
  if(!m||!m.r.rng)return sm;
  return sm.filter(function(s){return s.no>=m.r.a&&s.no<=m.r.b;});
}
function aggStatus(ts){
  if(ts.every(function(t){return t.st==='已完成';}))return '已完成';
  var open=ts.filter(function(t){return t.st!=='已完成';});
  if(open.some(function(t){return t.st==='逾期';}))return '逾期';
  if(open.every(function(t){return t.st==='暫停';}))return '暫停';
  if(open.some(function(t){return t.st==='進行中';}))return '進行中';
  if(open.some(function(t){return t.st==='等待中';}))return '等待中';
  return '未開始';
}
/* ---------------- 每一輪分開（v6 第二層） ---------------- */
var DATED_RE=/（\d{4}-\d{2}-\d{2}(·\d+)?）$/;
function isDatedName(p){return DATED_RE.test(String(p||''));}
function baseName(p){return String(p||'').replace(DATED_RE,'');}
function uniqueName(base,day,taken){
  var seq=1,nm;
  do{nm=base+'（'+day+(seq>1?('·'+seq):'')+'）';seq++;}
  while((FULL.t||[]).some(function(t){return t.p===nm;})||(taken&&taken[nm]));
  return nm;
}
/* 疑似多輪混在一起：
   ① 已結案（有結案列），之後還有開始日更晚的任務
   ② 最後一步的任務全部完成，之後又出現「同一步驟在那之前已經完成過」的更晚任務（重做一次＝新的一輪；沒照順序補做前面步驟不算） */
function mixedOf(inst,sm,by){
  var closes=inst.tasks.filter(function(t){return t.stp===CLOSE&&(t.s||t.fin);});
  var why=null,endDay=null,lastTp=null,later=[];
  if(closes.length){
    why='close'; endDay=closes.map(function(t){return t.s||t.fin;}).sort()[0];
    later=inst.tasks.filter(function(t){return t.stp!==CLOSE&&t.s&&dv(t.s)>dv(endDay);});
  }else if(sm.length){
    lastTp=sm[sm.length-1]; var lt=by[lastTp.no];
    if(lt&&lt.length&&lt.every(function(t){return t.st==='已完成';})){
      why='last'; endDay=lt.map(doneOn).filter(Boolean).sort().slice(-1)[0]||null;
      if(endDay)later=inst.tasks.filter(function(t){
        if(t.stp===CLOSE||t.stp==null||!t.s||dv(t.s)<=dv(endDay))return false;
        return inst.tasks.some(function(x){return x!==t&&x.stp===t.stp&&x.st==='已完成'&&x.s&&dv(x.s)<=dv(endDay);});
      });
    }
  }
  if(!endDay||!later.length)return null;
  later.sort(function(a,b){return dv(a.s)-dv(b.s);});
  return {why:why,endDay:endDay,lastTp:lastTp,later:later,firstLater:later[0].s,lastLater:later[later.length-1].s};
}
function mixedReason(inst){
  var m=inst.ch.mixed; if(!m)return '';
  var head=m.why==='close'?('已在 '+m.endDay+' 結案'):('最後一步「'+m.lastTp.no+'. '+m.lastTp.name+'」已在 '+m.endDay+' 完成');
  return head+'，之後還有 '+m.later.length+' 筆任務開始（'+m.firstLater+(m.later.length>1?' 到 '+m.lastLater:'')+'）';
}
function mixedList(){return instances().filter(function(i){return !!i.ch.mixed;});}
function mixedBoxHTML(){
  var ms=mixedList(); if(!ms.length)return '';
  return '<details class="warnbox mixbox" open><summary>⚠ 有 '+ms.length+' 個案子疑似把好幾輪混在一起，推測和排入先停用</summary><ul>'
    +ms.map(function(i){return '<li><a href="#" data-mixopen="'+esc2(i.key)+'">'+esc2(i.name)+'</a>：'+esc2(mixedReason(i))+'</li>';}).join('')
    +'</ul><div class="mixhelp">處理方式：到 Excel 把較晚那一輪的「專案」改成「名稱（那一輪的開始日）」，存檔後重新載入，就會恢復。</div></details>';
}
/* 匯出時要補日期的案子：這次有新增／修改／刪除、名稱沒帶日期、沒被警告、名稱不是日期型週期規則本身 */
function cyclePlan(){
  var isMod=C.isModified||function(){return false;}, mk=C.modifiedKeys, touched={}, DATEONLY={s:1,e:1,fin:1};
  (FULL.t||[]).forEach(function(t){
    if(!t.p)return;
    var hit=!t._row;
    if(!hit&&isMod(t))hit=mk?mk(t).some(function(k){return !DATEONLY[k];}):true;   /* v7：只改日期不算動過 */
    if(hit)touched[(t.cat||'')+'\u0001'+t.p]=1;
  });
  (APP.deleted||[]).forEach(function(t){ var L=t._load||t; if(L&&L.p)touched[(L.cat||'')+'\u0001'+L.p]=1; });
  var out=[], taken={};
  instances().forEach(function(inst){
    if(!touched[inst.key]||isDatedName(inst.name)||inst.ch.mixed)return;
    if(inst.tasks.some(function(t){return !!t.fk;}))return;                       /* v9：有流程鍵＝名稱是你自己取的，不補日期 */
    if((APP.rules||[]).some(function(r){return r.ok&&!r.manual&&r.cat===inst.cat&&r.name===inst.name;}))return;
    var ss=inst.tasks.map(function(t){return (t.s&&!t.sFill)?t.s:null;}).filter(Boolean).sort();
    var day=ss.length?ss[0]:TD(), nm=uniqueName(inst.name,day,taken); taken[nm]=1;
    out.push({key:inst.key,cat:inst.cat,from:inst.name,to:nm,day:day,noStart:!ss.length,tasks:inst.tasks.slice()});
  });
  return out;
}
window.flowCyclePlan=cyclePlan;
function planFor(inst){var r=null;cyclePlan().forEach(function(x){if(x.key===inst.key)r=x;});return r;}
/* 開新一輪 */
function canNewRound(inst){
  if(!inst||!inst.ch.roundDone||inst.ch.mixed||inst.ch.bundle)return false;
  var m=C.ruleOfProject(inst.cat,inst.name); if(m&&!m.r.manual)return false;
  return stepsForInst(inst).length>0;
}
function isDateRuleInst(inst){if(C.isBundleProj(inst.cat,inst.name))return true;var m=C.ruleOfProject(inst.cat,inst.name);return !!(m&&!m.r.manual);}
function newRoundName(inst,day){return uniqueName(baseName(inst.name),day);}
function startNewRound(inst,day,mode,name){
  if(!canNewRound(inst)||!day)return null;
  var tp=stepsForInst(inst)[0]; if(!tp)return null;
  var nm=name||newRoundName(inst,day), sp=spanOf(tp,day);
  var ofk='';inst.tasks.forEach(function(x){if(!ofk&&x.fk)ofk=x.fk;});
  var ef=C.parseFk(ofk), nfk=ef?(function(){var r0=(APP.rules||[]).filter(function(r){return r.name===ef.name;})[0];return r0?eventFk(r0,day):'';})():'';
  var t=landNode(inst.cat,nm,tp,sp.s,sp.e,inst.tasks,'由日曆排程排入（開新一輪 '+day+'）',nfk);
  applyPast(t,day,mode);
  return inst.cat+'\u0001'+nm;
}

/* ---------------- 跳過的步驟（v6 第三層） ---------------- */
var SKIP_TAG='【略過】';
function isSkipRow(t){return !!t&&String(t.nf||t.n||'').indexOf(SKIP_TAG)===0;}
window.isSkipRow=isSkipRow;
function skipStep(inst,tp){
  if(!inst||!tp)return null;
  var t=landNode(inst.cat,inst.name,tp,null,null,inst.tasks,'由日曆排程標略過');
  t.nf=SKIP_TAG+tp.name; t.n=t.nf.slice(0,60); t.g=100; t.gBlank=false; t.fin=TD(); t.hrs=null; t.nd=true;
  return t;
}
function unskip(t){
  if(!isSkipRow(t))return false;
  var i=(FULL.t||[]).indexOf(t); if(i<0)return false;
  FULL.t.splice(i,1);
  if(t._row)(APP.deleted=APP.deleted||[]).push(t);                             /* 已匯出：匯出時清空那一列 */
  return true;
}
/* 排入第 no 步（不標完成）後，同案後面會因為「前面步驟未完成」變成等待中的任務 */
function waitAfter(inst,no){
  return inst.tasks.filter(function(t){return t.stp!=null&&t.stp!==CLOSE&&t.stp>no&&!isSkipRow(t)&&(+t.g||0)===0&&t.st!=='暫停'&&t.st!=='已完成'&&t.st!=='等待中';})
    .sort(function(a,b){return a.stp-b.stp;});
}
function waitText(list){
  if(!list.length)return '';
  var nos=[]; list.forEach(function(t){if(nos.indexOf(t.stp)<0)nos.push(t.stp);});
  return '排入後（不標完成）：步驟 '+nos.join('、')+(list.length>nos.length?'（'+list.length+' 筆任務）':'')+' 會暫時顯示「等待中」，直到這一步完成，或'+(list.length>1?'它們':'它')+'開始有進度。';
}
function gapItemsAll(){
  var out=[]; instances().forEach(function(inst){ if(inst.ch.mixed||inst.ch.closed)return;
    inst.ch.nodes.forEach(function(n){ if(n.gap)out.push({inst:inst,n:n}); }); });
  return out;
}
/* ---------------- v7：已完成層只看試算表原值 ---------------- */
function ldate(v){return (v&&/^\d{4}-\d{2}-\d{2}$/.test(v))?v:null;}
function lnum(v){if(v==null||v===''||String(v).indexOf('TXT:')===0)return null;var n=parseFloat(v);return isNaN(n)?null:n;}
function snapOf(t){
  if(!t||!t._row||!t._load)return null;
  var L=t._load, g=lnum(L.g), s=ldate(L.s), e=ldate(L.e), fin=ldate(L.fin);
  if(!s&&e)s=e; if(!e&&s)e=s;
  return {p:L.p,cat:L.cat,stp:lnum(L.stp),nf:L.nf,n:String(L.nf||'').split('\n')[0].slice(0,60),g:g,s:s,e:e,fin:fin,
    done:(g!=null&&g>=100&&L.pa!=='是'&&!!L.nf)};
}
function excelDone(t){var x=snapOf(t);return !!(x&&x.done);}
function prevBaseOf(cat,p,fk){
  var m=null, f=fk?C.parseFk(fk):null;
  if(f){var hr=(APP.rules||[]).filter(function(r){return r.ok&&r.cat===cat&&r.name===f.name;})[0]; if(hr)m={r:hr,date:f.date};}
  if(!m)m=C.ruleOfProject(cat,p); if(!m||!m.r.ok||m.r.manual)return null;
  var list=C.rulePeriods(m.r,ad(m.date,-420),ad(m.date,-1));
  return list.length?{base:list[list.length-1],r:m.r}:null;
}
/* Excel 原值是已完成，但日期不合理：future＝✓ 日在今天之後；round＝日期比上一期基準日還早（疑似掛錯期） */
function snapAnomaly(t){
  var x=snapOf(t); if(!x||!x.done||isSkipRow({nf:x.nf}))return null;
  var dd=x.fin||x.e; if(!dd)return null;
  if(dv(dd)>dv(TD()))return {kind:'future',day:dd,x:x};
  var pb=prevBaseOf(x.cat,x.p,t._load&&t._load.fk);
  if(pb){ var mx=[x.s,x.e,x.fin].filter(Boolean).sort().slice(-1)[0];
    if(mx&&dv(mx)<dv(pb.base))return {kind:'round',x:x,prev:pb.base,to:C.projOf(pb.r,pb.base),day:mx}; }
  return null;
}
function anomalyList(){
  var out=[], td=TD();
  (FULL.t||[]).forEach(function(t,ti){
    var a=snapAnomaly(t); if(!a)return;
    a.t=t; a.ti=ti;
    a.fixed=(a.kind==='future')?!(t.st==='已完成'&&doneOn(t)&&dv(doneOn(t))>dv(td)):(t.p!==a.x.p);
    out.push(a);
  });
  return out;
}
function restoreFromLoad(t,keys){
  var L=t._load; if(!L)return;
  keys.forEach(function(k){
    if(k==='g'){var v=L.g||''; if(v===''){t.g=0;t.gBlank=true;t.gTxt=null;} else if(v.indexOf('TXT:')===0){t.g=0;t.gBlank=false;t.gTxt=v.slice(4);} else {t.g=+v;t.gBlank=false;t.gTxt=null;}}
    if(k==='fin'){var f=L.fin||''; if(!f){t.fin=null;t.finBad=null;} else if(f.indexOf('BAD:')===0){t.fin=null;t.finBad=f.slice(4);} else {t.fin=f;t.finBad=null;}}
    if(k==='p'){t.p=L.p;}
  });
}
function futureDoneBoxHTML(){
  /* v7：依 Excel 原值列出，按過一鍵修正的保留「已處理，儲存後生效」＋復原 */
  var A=anomalyList(); if(!A.length)return '';
  var F=A.filter(function(a){return a.kind==='future';}), R=A.filter(function(a){return a.kind==='round';}), h='';
  function tail(a,btns){
    return a.fixed?'<span class="fdb"><span class="fixed">已處理，儲存後生效</span><button type="button" data-fdu="'+a.ti+'" data-fdk="'+a.kind+'">復原</button></span>'
      :'<span class="fdb">'+btns+'</span>';
  }
  function cnt(list){var n=list.filter(function(a){return a.fixed;}).length;return n?'（已處理 '+n+' 筆）':'';}
  if(F.length){
    h+='<details class="warnbox fdbox" open><summary>⚠ 有 '+F.length+' 筆任務在 Excel 標了已完成，但日期還沒到，日曆先不畫 ✓'+cnt(F)+'</summary><ul>'
      +F.map(function(a){ var x=a.x;
        return '<li><span class="fdt"><b>'+esc2(x.n)+'</b>｜'+esc2(x.p)+'｜'+(x.fin?('完成日 '+esc2(x.fin)+' 在今天之後'):('沒填完成日，預計完成日 '+esc2(x.e)+' 還沒到'))
          +'（Excel 第 '+a.t._row+' 列）</span>'
          +tail(a,'<button type="button" data-fdz="'+a.ti+'">還沒做，進度改回 0</button><button type="button" data-fdt="'+a.ti+'">做完了，完成日填今天</button>')+'</li>'; }).join('')
      +'</ul><div class="mixhelp">按下去只改網頁上的資料，儲存後才會寫進試算表；日曆上的 ✓ 要儲存後才會更新。</div></details>';
  }
  if(R.length){
    h+='<details class="warnbox fdbox" open><summary>⚠ 有 '+R.length+' 筆已完成的任務疑似掛錯期，日曆先不畫 ✓'+cnt(R)+'</summary><ul>'
      +R.map(function(a){ var x=a.x;
        return '<li><span class="fdt"><b>'+esc2(x.n)+'</b>｜掛在「'+esc2(x.p)+'」，但日期 '+esc2(a.day)+' 比上一期基準日 '+esc2(a.prev)+' 還早（Excel 第 '+a.t._row+' 列）</span>'
          +tail(a,'<button type="button" data-fdr="'+a.ti+'">改掛到「'+esc2(a.to)+'」</button>')+'</li>'; }).join('')
      +'</ul><div class="mixhelp">週期任務的一期可以提早做，但不會早於上一期的基準日；比上一期還早，通常是專案名稱的日期打錯。改掛後匯出只改這一列的「專案」格。</div></details>';
  }
  return h;
}

function chain(inst){
  var T0=TD(), sm=stepsForInst(inst), inRange={}, BUN=C.isBundleProj(inst.cat,inst.name); sm.forEach(function(s){inRange[s.no]=1;});
  var by={}, extras=[], closed=false;
  inst.tasks.forEach(function(t){
    if(t.stp===CLOSE){closed=true;extras.push(t);return;}
    if(t.stp!=null&&inRange[t.stp])(by[t.stp]=by[t.stp]||[]).push(t); else extras.push(t);
  });
  var mixed=BUN?null:mixedOf(inst,sm,by);
  if(mixed)return {nodes:[],extras:[],closed:closed,pausedAll:false,roundDone:false,cur:null,mixed:mixed};   /* 只列任務，不推測、不判斷步驟完成 */
  var maxLanded=0; Object.keys(by).forEach(function(k){if(+k>maxLanded)maxLanded=+k;});
  var openTasks=inst.tasks.filter(function(t){return t.st!=='已完成'&&t.stp!==CLOSE;});
  var pausedAll=openTasks.length>0&&openTasks.every(function(t){return t.st==='暫停';});
  var cursor=ad(T0,-1);
  inst.tasks.forEach(function(t){
    if(!t.e||t.st==='暫停')return;
    var end=t.st==='已完成'?(t.fin||t.e):(dv(t.e)<dv(T0)?T0:t.e);
    if(dv(end)>dv(cursor))cursor=end;
  });
  var nodes=[], firstWork=C.firstWorkOnOrAfter(T0);
  sm.forEach(function(tp){
    var key=inst.key+'\u0001'+tp.no, ts=by[tp.no];
    if(ts&&ts.every(isSkipRow)){nodes.push({tp:tp,tasks:ts,skip:'user',key:key});return;}   /* 標了略過 */
    if(ts){
      var dated=ts.filter(function(t){return t.s&&t.e;}), agg=aggStatus(ts);
      nodes.push({tp:tp,tasks:ts,firm:true,done:agg==='已完成',st:agg,key:key,
        s:dated.length?dated.map(function(t){return t.s;}).sort()[0]:null,
        e:dated.length?dated.map(function(t){return t.e;}).sort().slice(-1)[0]:null,
        pending:ts.some(function(t){return !t._row;})});
      return;
    }
    if(closed){nodes.push({tp:tp,tasks:[],skip:'closed',key:key});return;}
    if(kindOf(tp)==='選配'&&!OPTIN[key]){nodes.push({tp:tp,tasks:[],skip:'opt',key:key});return;}
    if(BUN){nodes.push({tp:tp,tasks:[],plan:true,key:key});return;}        /* 每月專案：這一步這個月還沒排，等週期任務到期再排入 */
    if(tp.no<maxLanded){nodes.push({tp:tp,tasks:[],gap:true,key:key});return;}              /* 待補排：後面的步驟已經有任務 */
    if(pausedAll){nodes.push({tp:tp,tasks:[],hold:true,key:key});return;}
    var prev=null; for(var i=nodes.length-1;i>=0;i--){if(!nodes[i].skip&&!nodes[i].gap){prev=nodes[i];break;}}
    var gap=(prev&&!isWaitKind(kindOf(prev.tp)))?waitOf(prev.tp):0;
    var start=C.wdAdd(cursor,1+gap); if(dv(start)<dv(firstWork))start=firstWork;
    var sp=spanOf(tp,start);
    nodes.push({tp:tp,tasks:[],pred:true,s:sp.s,e:sp.e,wait:sp.wait,key:key});
    cursor=sp.e;
  });
  var remaining=nodes.filter(function(n){return !n.skip&&!(n.firm&&n.done);});
  var extrasOpen=extras.filter(function(t){return t.st!=='已完成'&&t.stp!==CLOSE;});
  var roundDone=closed||(remaining.length===0&&extrasOpen.length===0);
  var cur=null; for(var j=0;j<nodes.length;j++){var n=nodes[j];if(n.skip||n.gap||(n.firm&&n.done))continue;cur=j;break;}
  if(BUN){
    cur=null; for(j=0;j<nodes.length;j++)if(nodes[j].firm&&!nodes[j].done){cur=j;break;}
    if(cur==null)for(j=0;j<nodes.length;j++)if(nodes[j].plan){cur=j;break;}
    var ym=/^(\d{4})(\d{2})/.exec(inst.name), mo=ym?ym[1]+'-'+ym[2]:'';
    if(!mo)inst.tasks.forEach(function(t){var f=t.fk&&C.parseFk(t.fk); if(f&&f.date.slice(0,7)>mo)mo=f.date.slice(0,7);});
    var monthOver=!!mo&&dv(T0)>dv(ad(mo+'-01',40).slice(0,7)+'-01')-86400000;
    var landedOpen=inst.tasks.some(function(t){return t.st!=='已完成'&&t.stp!==CLOSE&&!isSkipRow(t);});
    roundDone=closed||(!landedOpen&&(monthOver||!nodes.some(function(x){return x.plan;})));
  }
  return {nodes:nodes,extras:extras,closed:closed,pausedAll:pausedAll,roundDone:roundDone,cur:cur,mixed:null,bundle:BUN};
}
function predSpans(){
  var out=[];
  instances().forEach(function(inst){
    if(inst.ch.roundDone)return;
    inst.ch.nodes.forEach(function(n){ if(n.pred)out.push({proj:inst.name,cat:inst.cat,key:inst.key,name:n.tp.name,no:n.tp.no,s:n.s,e:n.e,nkey:n.key,wait:n.wait}); });
  });
  return out;
}

/* ---------------- 週期預排 ---------------- */
function preSchedules(from,to){
  var out=[], T0=TD();
  (APP.rules||[]).forEach(function(r){
    if(!r.ok||r.manual)return;
    var cur=C.ruleBase(r,T0);
    C.rulePeriods(r,C.addD(from,-40),to).forEach(function(b){
      if(dv(b)<dv(cur))return;                      /* 比本期更早的不畫 */
      if(C.ruleLanded(r,b))return;                  /* 已排入 → 變成專案線 */
      if(dv(b)<dv(from)||dv(b)>dv(to))return;
      out.push({r:r,base:b,over:dv(b)<dv(T0),key:'rec\u0001'+r.name+'\u0001'+b});
    });
  });
  return out;
}
function firstStep(r){var sm=stepMap()[r.cat]||[];for(var i=0;i<sm.length;i++)if(sm[i].no>=r.a&&sm[i].no<=r.b)return sm[i];return null;}
function currentOverdueRecs(){
  var T0=TD(), out=[];
  (APP.rules||[]).forEach(function(r){ if(!r.ok||r.manual)return; var b=C.ruleBase(r,T0); if(dv(b)<dv(T0)&&!C.ruleLanded(r,b))out.push({r:r,base:b,over:true,key:'rec\u0001'+r.name+'\u0001'+b}); });
  return out;
}

/* ---------------- 排入 ---------------- */
function V9ask(o,cb){ if(window.V9&&window.V9.askName)window.V9.askName(o,cb); else cb(o.def); }
function ownerOf(tasks){var c={},best='',n=0;(tasks||[]).forEach(function(t){if(!t.o)return;c[t.o]=(c[t.o]||0)+1;if(c[t.o]>n){n=c[t.o];best=t.o;}});
  if(!best&&APP.opts&&APP.opts.own&&APP.opts.own.length)best=APP.opts.own[0];return best;}
function landNode(cat,proj,tp,s,e,tasks,note,fk){
  if(fk==null){fk='';(tasks||[]).forEach(function(x){if(!fk&&x.fk)fk=x.fk;});}      /* v9：同案沿用流程鍵 */
  var t={_new:true,_row:null,_flow:true,cat:cat,p:proj,stp:tp.no,nf:tp.name,n:tp.name.slice(0,60),o:ownerOf(tasks),
    s:s,e:e,g:0,gBlank:false,hrs:tplHrs(cat,tp.no),pa:'',blk:'',wr:'',rm:note||'由日曆排程排入',fin:null,nd:!(s&&e),fk:fk,st:''};
  (FULL.t=FULL.t||[]).push(t);
  return t;
}
function unland(t){if(!t||!t._flow||t._row)return false;var i=(FULL.t||[]).indexOf(t);if(i>=0)FULL.t.splice(i,1);return true;}
function pendingFlow(){return (FULL.t||[]).filter(function(t){return t._flow&&!t._row;});}
function refresh(){if(window.refreshAll)window.refreshAll();else renderFlow();}
function VIEW_IS_FLOW(){var p=document.getElementById('flowPanel');return p&&p.style.display!=='none';}
/* 補排：排到過去的日子。mode＝'done'（排入並標完成）或 'plain'（只排入）；完成日最晚記到今天 */
function pastFin(e,day){var td=TD(), x=e||day; return dv(x)>dv(td)?td:x;}
function applyPast(t,landDay,mode){
  if(!t||!landDay||dv(landDay)>=dv(TD()))return;
  t.rm='【補排】'+(t.rm||'');
  if(mode==='done'){t.g=100;t.gBlank=false;t.fin=pastFin(t.e,landDay);}
}
var PD={el:null,prevFocus:null};
function closePastDlg(){
  if(PD.el&&PD.el.parentNode)PD.el.parentNode.removeChild(PD.el); PD.el=null;
  if(PD.prevFocus&&PD.prevFocus.focus){try{PD.prevFocus.focus();}catch(e){}} PD.prevFocus=null;
}
/* 排入前先判斷：今天或以後 → 直接排；過去的日子 → 跳出三按鈕視窗，選「取消」就什麼都不排 */
function withPastChoice(info,go){
  if(!info||!info.day||dv(info.day)>=dv(TD())){go('plain');return;}
  closeEndPop(); closePastDlg();
  var e=info.e||info.day, fin=pastFin(e,info.day), capped=(fin!==e);
  PD.prevFocus=document.activeElement;
  var el=document.createElement('div'); el.className='pdlg-back'; el.id='pastDlg';
  el.innerHTML='<div class="pdlg" role="dialog" aria-modal="true" aria-labelledby="pdlgT" aria-describedby="pdlgB">'
    +'<div class="pd-h"><div class="pd-t" id="pdlgT">排到 '+esc2(info.day)+'（'+wdName(info.day)+'），這天已經過去</div>'
    +'<div class="pd-s">'+esc2(info.name||'')+(info.proj?'<br>'+esc2(info.proj):'')+'</div></div>'
    +'<div class="pd-b" id="pdlgB"><p>要同時把這一步標成「已完成」嗎？</p>'
    +'<p class="pd-n">標完成：進度 100，完成日記為 <b>'+esc2(fin)+'</b>'
    +(capped?'（這一步排到 '+esc2(e)+' 才結束，還沒到，完成日最晚只記到今天）':'')+'。<br>只排入：進度維持 0，之後再自己更新。<br>取消：這次不排入。</p></div>'
    +'<div class="pd-f"><button type="button" data-pd="cancel">取消</button><span class="sp"></span>'
    +'<button type="button" data-pd="plain">只排入，不標完成</button>'
    +'<button type="button" class="primary" data-pd="done">排入並標完成</button></div></div>';
  document.body.appendChild(el); PD.el=el;
  var btns=[].slice.call(el.querySelectorAll('button[data-pd]'));
  function pick(mode){ closePastDlg(); if(mode!=='cancel')go(mode); }
  btns.forEach(function(b){ b.onclick=function(ev){ev.stopPropagation();pick(b.dataset.pd);}; });
  el.onmousedown=function(ev){ if(ev.target===el)pick('cancel'); };
  el.onkeydown=function(ev){
    if(ev.key==='Escape'){ev.preventDefault();pick('cancel');return;}
    if(ev.key==='Tab'){ var i=btns.indexOf(document.activeElement), n=btns.length;
      ev.preventDefault(); btns[((i<0?0:i)+(ev.shiftKey?-1:1)+n)%n].focus(); }
  };
  setTimeout(function(){ try{ el.querySelector('button[data-pd="plain"]').focus(); }catch(e){} },0);   /* 預設停在比較安全的「只排入」 */
}
function landRule(r,base,day,mode,name){
  if(C.ruleLanded(r,base)){alert('「'+r.name+'」'+base+' 這一期已經排入過了。');return null;}
  var tp=firstStep(r); if(!tp)return null;
  var sp=spanOf(tp,day), proj=name||C.projOf(r,base);
  var t=landNode(r.cat,proj,tp,sp.s,sp.e,[],'由日曆排程排入（週期任務 '+base+'）',C.fkOf(r,base));
  applyPast(t,day,mode);
  return r.cat+'\u0001'+proj;
}
/* 整月循環：按一次就把整個月排好。mode＝'done' 時，已經過去的那幾筆標完成 */
function landMonth(r,base,mode,prev){
  var nm=C.bundleName(r,base), plan=C.monthPlan(r,base);
  prev=prev||(FULL.t||[]).filter(function(t){return t.cat===r.cat;});
  plan.forEach(function(x){var t=landNode(r.cat,nm,x.tp,x.s,x.e,prev,'由整月循環排入（'+base+'）'+(x.moved?'；原 '+x.moved+' 遇假日提前':''),C.monthFk(r,base,x.tp.no)); applyPast(t,x.s,mode==='done'?'done':'plain');});
  return {key:r.cat+'\u0001'+nm,n:plan.length};
}
function eventRules(){return (APP.rules||[]).filter(function(r){return r.ok&&r.manual;});}
function eventFk(r,day){var k=r.name+'|'+day,seq=1,kk=k;while((FULL.t||[]).some(function(t){return t.fk===kk;})){seq++;kk=k+'·'+seq;}return kk;}
function launchEvent(r,day,mode,name){
  var tp=firstStep(r); if(!tp)return null;
  var base=r.name+'（'+day, seq=1, nm;
  do{nm=base+(seq>1?('·'+seq):'')+'）';seq++;}while((FULL.t||[]).some(function(t){return t.p===nm;}));
  if(name)nm=name;
  var sp=spanOf(tp,day);
  var t=landNode(r.cat,nm,tp,sp.s,sp.e,[],'由日曆排程排入（事件起跑 '+day+'）',eventFk(r,day));
  applyPast(t,day,mode);
  return r.cat+'\u0001'+nm;
}
function landRemaining(inst){
  var n=0; inst.ch.nodes.forEach(function(nd){ if(nd.pred){landNode(inst.cat,inst.name,nd.tp,nd.s,nd.e,inst.tasks);n++;} });
  return n;
}
function canCloseOn(day){return !!day&&dv(day)<=dv(TD());}
function closeInst(inst,day){
  if(inst.ch.closed)return false;
  if(!canCloseOn(day))return false;                                         /* 結案日不能在今天之後 */
  var have={}; inst.tasks.forEach(function(t){if(t.stp!=null)have[t.stp]=1;});
  var skipped=stepsForInst(inst).filter(function(s){return !have[s.no];}).map(function(s){return s.no;});
  var note='由日曆排程結案於 '+day+(skipped.length?('，略過步驟 '+skipped.join('、')):'（全部步驟已完成）');
  var t=landNode(inst.cat,inst.name,{cat:inst.cat,no:CLOSE,name:'【結案】'+inst.name},day,day,inst.tasks,note);
  t.g=100; t.fin=day; t.hrs=null;
  return true;
}
function reschedule(t,newS){
  if(!t||!t.s||!t.e||!newS)return false;
  var n=C.wdCount(t.s,t.e), newE=n>=1?C.wdAdd(newS,n-1):ad(newS,Math.max(0,Math.round((dv(t.e)-dv(t.s))/86400000)));
  if(n>=1&&C.isOff(newS))newE=C.wdAdd(newS,n);
  if(newS===t.s&&newE===t.e)return false;
  t.s=newS; t.e=newE; t.nd=false; t.sFill=false; t.eFill=false; t.sBad=null; t.eBad=null; return true;
}

/* ---------------- 改預計完成日（日曆節點／當天明細／流程卡共用） ---------------- */
var EP={t:null,el:null};
function realStart(t){return (t&&t.s&&!t.sFill)?t.s:null;}                 /* Excel 真的有填的開始日 */
function curE(t){return t.eBad?('BAD:'+t.eBad):(t.eFill?'':(t.e||''));}      /* 與匯出比對用的 H 欄現值 */
function endModified(t){return !!(t&&t._row&&t._load&&curE(t)!==t._load.e);}
function wdName(s){return '星期'+['日','一','二','三','四','五','六'][new Date(dv(s)).getDay()];}
function loadEText(t){var v=t._load?t._load.e:'';if(!v)return '（空白）';if(v.indexOf('BAD:')===0)return '看不懂的日期「'+v.slice(4)+'」';return v+'（'+wdName(v)+'）';}
function loadEShort(t){var v=t._load?t._load.e:'';if(!v)return '空白';if(v.indexOf('BAD:')===0)return v.slice(4);return md(v);}
function canEditEnd(t){return !!(t&&t.s&&t.e&&t.stp!==CLOSE&&t.st!=='已完成');}
function setEnd(t,newE){
  if(!canEditEnd(t)||!/^\d{4}-\d{2}-\d{2}$/.test(newE||''))return false;
  var rs=realStart(t); if(rs&&dv(newE)<dv(rs))return false;               /* 早於開始日：擋下 */
  if(newE===t.e&&!t.eBad)return false;                                      /* 沒改日期（含只填開始日的列）：不算修改 */
  t.e=newE; t.eFill=false; t.eBad=null; t.nd=false;
  if(t.sFill)t.s=newE;                                                      /* 只填預計完成日的列：內部開始日跟著走，不寫進 G 欄 */
  return true;
}
function restoreEnd(t){
  if(!t||!t._row||!t._load)return false;
  var v=t._load.e;
  if(v&&v.indexOf('BAD:')!==0){ t.e=v; t.eFill=false; t.eBad=null; if(t.sFill)t.s=v; }
  else{ var rs=realStart(t); t.eBad=v?v.slice(4):null; if(rs){t.e=rs;t.eFill=true;}else{t.e=null;t.eFill=false;} }
  t.nd=!(t.s&&t.e);
  return true;
}
function closeEndPop(){ if(EP.el&&EP.el.parentNode)EP.el.parentNode.removeChild(EP.el); EP.el=null; EP.t=null; }
function openEndPop(t,anchor){
  closeEndPop(); if(!canEditEnd(t))return;
  var rs=realStart(t), mod=endModified(t);
  var el=document.createElement('div'); el.id='endPop'; el.className='endpop';
  el.setAttribute('role','dialog'); el.setAttribute('aria-label','修改預計完成日');
  el.innerHTML='<div class="ep-h"><div class="ep-t">'+esc2(t.n)+'</div><div class="ep-s">'+esc2(t.p)+(t.cat&&t.cat!==t.p?'（'+esc2(t.cat)+'）':'')+'</div></div>'
    +'<div class="ep-b">'
    +'<div class="ep-r"><span class="ep-l">開始日</span><span>'+(rs?esc2(rs)+'（'+wdName(rs)+'）':'（Excel 沒填）')+'</span></div>'
    +'<label class="ep-r"><span class="ep-l">預計完成日</span><input type="date" id="epDate" value="'+esc2(t.e||'')+'"'+(rs?' min="'+esc2(rs)+'"':'')+'></label>'
    +'<div class="ep-msg" id="epMsg" aria-live="polite"></div>'
    +'<div class="ep-r ep-o"><span class="ep-l">Excel 原值</span><span>'+(t._row?esc2(loadEText(t)):'本次排入，尚未儲存')+'</span></div>'
    +'</div><div class="ep-f">'+(mod?'<button type="button" id="epRestore">還原成 Excel 原值</button>':'')
    +'<span class="sp"></span><button type="button" id="epCancel">取消</button><button type="button" class="primary" id="epOk">確定</button></div>';
  document.body.appendChild(el); EP.el=el; EP.t=t;
  /* 定位：節點下方，放不下就放上方；左右不超出視窗 */
  var r=anchor&&anchor.getBoundingClientRect?anchor.getBoundingClientRect():{left:window.innerWidth/2-146,right:window.innerWidth/2,top:120,bottom:120};
  var w=el.offsetWidth, h=el.offsetHeight, vw=document.documentElement.clientWidth, vh=window.innerHeight;
  var left=Math.max(8,Math.min(r.left,vw-w-8)), top=r.bottom+6;
  if(top+h>vh-8&&r.top-h-6>8)top=r.top-h-6;
  el.style.left=(left+window.scrollX)+'px'; el.style.top=(top+window.scrollY)+'px';
  var inp=el.querySelector('#epDate'), msg=el.querySelector('#epMsg'), ok=el.querySelector('#epOk');
  function check(){
    var v=inp.value, bad=false, m='';
    if(!v){bad=true;m='請選一個日期。';}
    else if(rs&&dv(v)<dv(rs)){bad=true;m='不能早於開始日 '+md(rs)+'。';}
    else{var o=C.offReason(v); if(o)m='⚠ '+(o==='週末'?'這天是週末':o)+'，仍可儲存，不會自動移到工作日。';}
    msg.textContent=m; msg.className='ep-msg'+(bad?' bad':(m?' warn':'')); ok.disabled=bad; return !bad;
  }
  inp.oninput=check; inp.onchange=check; check();
  ok.onclick=function(){ if(!check())return; var v=inp.value; closeEndPop(); if(setEnd(t,v))refresh(); };
  el.querySelector('#epCancel').onclick=closeEndPop;
  var rb=el.querySelector('#epRestore'); if(rb)rb.onclick=function(){ closeEndPop(); if(restoreEnd(t))refresh(); };
  el.onkeydown=function(e){ if(e.key==='Escape'){e.preventDefault();closeEndPop();} else if(e.key==='Enter'&&e.target===inp){e.preventDefault();ok.click();} };
  setTimeout(function(){try{inp.focus();}catch(e){}},0);
}
document.addEventListener('mousedown',function(e){ if(EP.el&&!EP.el.contains(e.target))closeEndPop(); },true);
document.addEventListener('keydown',function(e){ if(e.key==='Escape'&&EP.el)closeEndPop(); });
window.addEventListener('resize',function(){ if(EP.el)closeEndPop(); });

/* ---------------- 負載 ---------------- */
function loadOf(day){
  var realtd=TD(), fixed=0, run=0, over=0, overN=0, unest=0;
  (FULL.t||[]).forEach(function(t){
    if(t.st==='已完成'||t.st==='暫停'||!t.e)return;
    var late=dv(t.e)<dv(realtd), begun=t.s?dv(t.s)<=dv(day):true;
    if(!late&&(!begun||dv(t.e)<dv(day)))return;
    var H=hrsOf(t); if(H.h==null){unest++;return;}
    var rem=H.h*(1-Math.min(100,+t.g||0)/100); if(rem<=0)return;
    var days=late?1:Math.max(1,C.wdCount(dv(t.s||day)>dv(day)?t.s:day,t.e)), per=rem/days;
    if(late){over+=per;overN++;}else run+=per;
  });
  preSchedules(day,day).concat(day===realtd?currentOverdueRecs():[]).forEach(function(x){
    var tp=firstStep(x.r); if(!tp)return; var h=tplHrs(tp.cat,tp.no);
    if(h==null){unest++;return;} if(isWaitKind(kindOf(tp)))return;
    if(x.over){over+=h;overN++;}else fixed+=h;
  });
  return {fixed:fixed,run:run,over:over,overN:overN,unest:unest,today:fixed+run,free:Math.max(0,FLOW.cap-fixed-run),
    pct:Math.round((fixed+run+over)/FLOW.cap*100),tpct:Math.round((fixed+run)/FLOW.cap*100)};
}

/* ---------------- 樣式 ---------------- */

/* ---------------- 頂端 ---------------- */
function bar(){
  return '';   /* v15：每日可用時數移到今日總覽右下角；拿掉「撤回全部未儲存的排入」 */
}
function topLoad(){
  /* v16：日曆排程最上面一排問題卡 ③④⑤（今日總覽併進 ③） */
  var T=window.V16TEACH||function(){return '';};
  var L=loadOf(TD());
  var f=Math.min(100,L.fixed/FLOW.cap*100), r=Math.min(100-f,L.run/FLOW.cap*100), o=Math.min(100-f-r,L.over/FLOW.cap*100);
  var tip='週期工作（今天到期）'+hm(L.fixed)+' · 進行中案件 '+hm(L.run)+' · 可自由安排 '+hm(L.free)
    +(L.over>0?'；加進逾期積壓是 '+L.pct+'%':'')+(L.unest?'；還有 '+L.unest+' 筆沒有預估工時，沒有計入':'');
  var h='<div class="v16-qrow" id="v16QF">';
  h+='<div class="v16-qc q3"><div class="v16-qh"><span class="v16-qn">③ 今天還能安排多少工作？</span>'+T(3)+'</div>'
   +'<div class="load"><div class="top"><span class="big'+(L.tpct>100?' hot':'')+'">'+L.tpct+'%</span><span class="sub">今天該做 '+hm(L.today)+' ／ 可用 '+hm(FLOW.cap)+'</span></div>'
   +'<div class="track'+(L.pct>100?' ovf':'')+'" title="'+esc2(tip)+'"><i class="f" style="width:'+f+'%"></i><i class="r" style="width:'+r+'%"></i><i class="o" style="width:'+o+'%"></i></div>'
   +(L.over>0?'<div class="warn">逾期積壓 <b>'+hm(L.over)+'</b>（'+L.overN+' 件）</div>':'')
   +'<label class="capin">每日可用時數<input type="number" id="fCap" min="1" max="24" step="0.5" value="'+FLOW.cap+'">小時</label></div></div>';
  /* ④ 啟動新專案：日期＝日曆上選的那天；快速按鈕＝最近啟動過的 3 種 */
  var rules=eventRules(), day=VD(), wd=['日','一','二','三','四','五','六'][new Date(dv(day)).getDay()], off=C.offReason(day), past=dv(day)<dv(TD());
  var last={};
  (FULL.t||[]).forEach(function(t){
    var fk=String(t.fk||''), p=fk.indexOf('|'); if(p<0)return;
    var nm=fk.slice(0,p), d=fk.slice(p+1).replace(/·.*$/,'');
    if(/^\d{4}-\d{2}-\d{2}$/.test(d)&&(!last[nm]||d>last[nm]))last[nm]=d;
  });
  var rec=rules.filter(function(r){return last[r.name];}).sort(function(a,b){return last[a.name]<last[b.name]?1:(last[a.name]>last[b.name]?-1:0);});
  rules.forEach(function(r){ if(rec.length<3&&rec.indexOf(r)<0)rec.push(r); });
  rec=rec.slice(0,3);
  function lb(r){return '<button type="button" data-launch="'+esc2(r.name)+'" data-launchd="'+esc2(day)+'" title="'+esc2('在 '+day+' 啟動一輪「'+r.name+'」'+(last[r.name]?'（上次 '+last[r.name]+'）':''))+'">'+esc2(r.name)+'</button>';}
  h+='<div class="v16-qc v16-big q4"><div class="v16-qh"><span class="v16-qn">④ 新開專案要放哪天？</span>'+T(4)+'</div>'
   +'<div class="v16-bigt"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 4l13 8-13 8z" fill="currentColor"></path></svg>啟動新專案</div>'
   +'<div class="v16-ld">'+(past?'補排到':'啟動到')+'：<b>'+md(day)+'（'+wd+'）</b>'+(off?'・'+esc2(off):'')+'<span class="h">（點日曆上的日期就會換）</span></div>'
   +(rules.length?'<div class="v16-lq"><span class="lb">最近啟動：</span>'+rec.map(lb).join('')
     +'<details class="v16-lall"><summary>全部 '+rules.length+' 種 ▾</summary><div class="v16-lpop">'+rules.map(lb).join('')+'</div></details></div>'
     :'<div class="v16-ld">〈週期任務〉裡沒有「事件起跑循環」規則。</div>')
   +'</div>';
  h+='<div class="v16-qc q5"><div class="v16-qh"><span class="v16-qn">⑤ 工作流程要調整嗎？</span>'+T(5)+'</div>'
   +'<div class="v16-sub">新增一種專案，或修改現有的步驟和順序</div>'
   +'<button type="button" class="v16-btn dark v16-end" data-flowedit>＋ 新增專案循環</button></div>';
  return h+'</div>';
}

function doneTotal(){return (FULL.t||[]).filter(function(t){return t.st==='已完成'&&!isSkipRow(t);}).length;}

/* ---------------- 月曆（節點） ---------------- */
function monKey(){if(!FLOW.mon){var d=new Date();FLOW.mon=d.getFullYear()+'-'+p2(d.getMonth()+1);}return FLOW.mon;}
var NR={over:90,end:80,start:60,recover:42,rec:40,done:30,pred:20};
function doneOn(t){return t.fin||t.e;}                                       /* 已完成任務的 ✓ 日：完成日，沒填才用預計完成日 */
function nodesFor(from,to){
  var out=[], F=dv(from), T=dv(to);
  function push(n){ if(n.day&&dv(n.day)>=F&&dv(n.day)<=T)out.push(n); }
  (FULL.t||[]).forEach(function(t,ti){
    var key=(t.cat||'')+'\u0001'+t.p, tip=t.p+'｜'+t.n+'｜';
    var base=function(o){o.t=t;o.ti=ti;o.key=key;o.label=t.n;o.proj=t.p;o.stp=t.stp;return o;};
    /* v7 已完成層：只看試算表原值；日期不合理的（未來 ✓／疑似掛錯期）不畫 */
    var x=snapOf(t), xDone=!!(x&&x.done);
    if(xDone&&FLOW.showDone&&t.p&&x.s&&x.e&&!snapAnomaly(t)){
      var fe=x.fin||x.e, how=x.fin?' 完成':' 完成（沒填完成日，以預計完成日計）', mod=C.isModified(t);
      var tipx=x.p+'｜'+x.n+'｜', ex='（Excel 已完成）'+(mod?'｜網頁上有未儲存的變更，儲存後這個節點才會更新':'')+'｜點擊看流程卡';
      var bx=function(o){o.t=t;o.ti=ti;o.key=key;o.label=x.n;o.proj=x.p;o.stp=x.stp;o.dot=mod?'mod':null;return o;};
      if(x.s===fe||dv(fe)<dv(x.s)){
        push(bx({kind:'done',day:fe,sym:'✓',tone:'done',rank:NR.done,title:tipx+md(fe)+how+(dv(fe)<dv(x.s)?'，早於開始日 '+md(x.s):'')+ex}));
      }else{
        push(bx({kind:'done',day:x.s,sym:'▶',tone:'done',rank:NR.done,title:tipx+'開始 '+md(x.s)+'，'+md(fe)+how+ex}));
        push(bx({kind:'done',day:fe,sym:'✓',tone:'done',rank:NR.done,title:tipx+md(fe)+how+ex}));
      }
    }
    /* 一般節點：照網頁現值 */
    if(!t.p||!t.s||!t.e)return;                       /* 沒有專案或沒有日期：不上日曆（與舊版相同） */
    if(t.st==='暫停')return;
    if(t.st==='已完成'){
      if(xDone)return;                                 /* Excel 也是已完成：只屬於已完成層 */
      var wt='｜網頁已標完成，尚未儲存'+(!t._row?'（本次排入）':'')+'｜點擊看流程卡';
      if(t.s===t.e){
        push(base({kind:'single',day:t.e,sym:'◆',tone:'webdone',dot:'wdone',rank:NR.end,title:tip+md(t.e)+' 單日'+wt}));
      }else{
        push(base({kind:'start',day:t.s,sym:'▶',tone:'webdone',dot:'wdone',rank:NR.start,title:tip+'開始 '+md(t.s)+' → 預計完成 '+md(t.e)+wt}));
        push(base({kind:'end',day:t.e,sym:'■',tone:'webdone',dot:'wdone',rank:NR.end,title:tip+'預計完成 '+md(t.e)+'（'+md(t.s)+' 開始）'+wt}));
      }
      return;
    }
    var tp=tplOf(t.cat,t.stp), over=t.st==='逾期', wait=!over&&(!!t.blk||isWaitKind(kindOf(tp)));
    var tone=over?'over':(wait?'wait':'do');
    var modE=endModified(t), newDot=!t._row?'new':null, endDot=newDot||(modE?'mod':null);
    var extra=(!t._row?'｜本次排入，未儲存':'')+(modE?'｜預計完成日已改（Excel 原值 '+loadEShort(t)+'），未儲存':'');
    if(t.s===t.e){
      push(base({kind:'single',day:t.e,sym:'◆',tone:tone,editable:true,dot:endDot,rank:over?NR.over:NR.end,
        title:tip+md(t.e)+' 單日'+(over?'（逾期）':'')+extra+'｜點擊修改預計完成日'}));
    }else{
      push(base({kind:'start',day:t.s,sym:'▶',tone:tone,dot:newDot,rank:NR.start,
        title:tip+'開始 '+md(t.s)+' → 預計完成 '+md(t.e)+(!t._row?'｜本次排入，未儲存':'')+'｜點擊看流程卡'}));
      push(base({kind:'end',day:t.e,sym:'■',tone:tone,editable:true,dot:endDot,rank:over?NR.over:NR.end,
        title:tip+'預計完成 '+md(t.e)+'（'+md(t.s)+' 開始）'+(over?'（逾期）':'')+extra+'｜點擊修改預計完成日'}));
    }
  });
  if(FLOW.pred)instances().forEach(function(inst){
    if(inst.ch.roundDone)return;
    inst.ch.nodes.forEach(function(n){ if(!n.pred)return;
      push({kind:'pred',day:n.s,sym:'▷',tone:n.wait?'predwait':'pred',key:inst.key,nkey:n.key,label:n.tp.name,proj:inst.name,stp:n.tp.no,rank:NR.pred,
        title:inst.name+'｜推測：'+n.tp.no+'. '+n.tp.name+'｜約 '+md(n.s)+'→'+md(n.e)+'｜點擊看流程卡'}); });
  });
  preSchedules(from,to).forEach(function(x){
    push({kind:'rec',day:x.base,sym:'',tone:x.over?'recover':'rec',key:x.key,label:'週期｜'+x.r.name,proj:x.r.name,stp:0,rank:x.over?NR.recover:NR.rec,
      title:x.r.name+'　'+x.base+(x.over?'（本期已過期、還沒排入）':'（週期預排，點開排入）')});
  });
  return out;
}
function nodeCmp(a,b){
  return b.rank-a.rank||String(a.proj).localeCompare(String(b.proj),'zh-Hant')||((a.stp||0)-(b.stp||0))||String(a.label).localeCompare(String(b.label),'zh-Hant');
}
function calHTML(){
  var mk=monKey(), y=+mk.split('-')[0], m=+mk.split('-')[1];
  var first=y+'-'+p2(m)+'-01', lead=C.isoWd(first)-1, start=ad(first,-lead);
  var last=C.ymdOf(new Date(y,m,0)), endW=ad(last,7-C.isoWd(last));
  var nodes=nodesFor(start,endW), byDay={};
  nodes.forEach(function(n){(byDay[n.day]=byDay[n.day]||[]).push(n);});
  Object.keys(byDay).forEach(function(d){byDay[d].sort(nodeCmp);});
  var hl=!!(FLOW.open&&nodes.some(function(n){return n.key===FLOW.open;}));
  function chip(k,tone,sym){return '<span class="fn k-'+k+' t-'+tone+'" aria-hidden="true">'+(sym?'<span class="sy">'+sym+'</span>':'&nbsp;')+'</span>';}
  var h='<div class="calnav"><button data-mv="-1">◀</button><span class="m">'+y+' 年 '+m+' 月</span><button data-mv="1">▶</button><button data-mv="0">回本月</button>'
    +'<span class="sp"></span><button type="button" class="tgl'+(FLOW.pred?' on':'')+'" id="tglPred" aria-pressed="'+!!FLOW.pred+'">'+(FLOW.pred?'✓ ':'')+'流程推測</button>'
    +'<button type="button" class="tgl'+(FLOW.showDone?' on':'')+'" id="tglDone" aria-pressed="'+!!FLOW.showDone+'" title="在日曆上顯示已完成的子任務（以試算表已儲存的進度 100 為準）">'+(FLOW.showDone?'✓ ':'')+'顯示已完成 '+doneTotal()+'</button>'
    +'</div>'
    +(FLOW.notice&&Date.now()<FLOW.noticeUntil?'<div class="fnote" role="status">'+esc2(FLOW.notice)+'</div>':'')
    +'<div class="legend">'
    +'<span>'+chip('start','do','▶')+'開始（點擊看流程卡）</span>'
    +'<span>'+chip('end','do','■')+'預計完成（點擊修改）</span>'
    +'<span>'+chip('single','do','◆')+'單日</span>'
    +'<span>'+chip('end','over','■')+'逾期</span>'
    +'<span>'+chip('end','wait','■')+'等待／他人</span>'
    +'<span>'+chip('pred','pred','▷')+'流程推測</span>'
    +'<span>'+chip('rec','rec','')+'週期預排</span><span>'+chip('rec','recover','')+'本期過期未排</span>'
    +(FLOW.showDone?'<span>'+chip('done','done','✓')+'已完成（Excel 原值）</span>':'')
    +'<span><b class="lgdot new"></b>本次排入・未儲存</span><span><b class="lgdot mod"></b>預計完成日已改／已完成列有改動・未儲存</span>'
    +'<span><b class="lgdot wdone"></b>網頁已標完成・未儲存</span>'
    +'</div>'
    +'<div class="mcal'+(hl?' hl':'')+'"><div class="hd">'+['一','二','三','四','五','六','日'].map(function(w){return '<div>'+w+'</div>';}).join('')+'</div>';
  var TG=(FLOW.tgt&&FLOW.open===FLOW.tgt.key)?FLOW.tgt:null;
  function capOf(ds){return (TG&&TG.day===ds)?99:4;}                 /* v7：跳轉目標那天臨時展開「＋N」 */
  for(var w=start;dv(w)<=dv(endW);w=ad(w,7)){
    var nL=0, more={};
    for(var i=0;i<7;i++){var ds0=ad(w,i), cp=capOf(ds0), n0=(byDay[ds0]||[]).length; nL=Math.max(nL,Math.min(cp,n0)); if(n0>cp)more[i+1]=n0-cp;}
    h+='<div class="cw" style="grid-template-rows:20px repeat('+Math.max(1,nL)+',22px) '+(Object.keys(more).length?'minmax(16px,1fr)':'minmax(4px,1fr)')+'">';
    for(var d=0;d<7;d++){
      var ds=ad(w,d), out=(+ds.slice(5,7))!==m, hn=C.holName(ds);
      h+='<div class="dc'+(out?' out':'')+(C.isOff(ds)?' we':'')+(ds===TD()?' td':'')+(ds===VD()?' on':'')+'" data-d="'+ds+'" style="grid-column:'+(d+1)+'"'+(hn?' title="'+esc2(hn)+'"':'')+'>'+(ds===TD()?V16ANTS:'')+'</div>';
      h+='<div class="dn'+(hn?' hol':'')+'" data-d="'+ds+'" style="grid-column:'+(d+1)+'">'+(+ds.slice(8))+(hn?' '+esc2(hn.slice(0,4)):'')+'</div>';
      (byDay[ds]||[]).slice(0,capOf(ds)).forEach(function(n,li){
        var cls='fn k-'+n.kind+' t-'+n.tone+(n.dot?' hasdot':'')+(hl?(n.key===FLOW.open?' sel':' dim'):'')+(TG&&n.nkey&&TG.nodes.indexOf(n.nkey)>=0?' tgt':'');
        var act=n.editable?(' data-ee="'+n.ti+'"'):(' data-fo="'+esc2(n.key)+'"');
        h+='<div class="'+cls+'" role="button" tabindex="0"'+act+' title="'+esc2(n.title)+'" style="grid-column:'+(d+1)+';grid-row:'+(li+2)+'">'
          +(n.sym?'<span class="sy" aria-hidden="true">'+n.sym+'</span>':'')+'<span class="tx">'+esc2(n.label)+'</span>'
          +(n.dot?'<i class="dt '+n.dot+'"></i>':'')+'</div>';
      });
    }
    Object.keys(more).forEach(function(c){h+='<div class="more" data-d="'+ad(w,+c-1)+'" style="grid-column:'+c+';grid-row:'+(Math.max(1,nL)+2)+'">＋'+more[c]+'</div>';});
    h+='</div>';
  }
  h+='</div>';
  return h;
}

/* ---------------- 當天明細 ---------------- */
function dayPanel(day){
  var T0=TD(), pick=FLOW.pick||day, pastPick=dv(pick)<dv(T0), tab=FLOW.dtab||'firm', btn=pastPick?'補排':'排入';
  var wd=['日','一','二','三','四','五','六'][new Date(dv(day)).getDay()], off=C.offReason(day), offP=C.offReason(pick);
  var cover=function(t){return t.s&&t.e&&dv(t.s)<=dv(day)&&dv(day)<=dv(t.e);};
  var firm=(FULL.t||[]).filter(function(t){return cover(t)&&t.st!=='暫停'&&(t.st!=='已完成'||!excelDone(t));});   /* v7：網頁已標完成、Excel 還沒完成的照列 */
  var paused=(FULL.t||[]).filter(function(t){return cover(t)&&t.st==='暫停';});
  var doneDay=FLOW.showDone?(FULL.t||[]).filter(function(t){ var x=snapOf(t); if(!t.p||!x||!x.done||!x.s||!x.e||snapAnomaly(t))return false;   /* v7：只看試算表原值 */
    var b2=x.fin||x.e, a2=dv(b2)<dv(x.s)?b2:x.s; return dv(a2)<=dv(day)&&dv(day)<=dv(b2);}):[];
  var FS=flashLive()?FLOW.flashSel:null;
  function flashAttr(nk){return (FLOW.tgt&&FLOW.tgt.row===nk)?' id="jumpRow"':'';}
  function flashCls(nk){return (FS&&FS.row===nk)?' flash':'';}
  var predItems=[]; instances().forEach(function(inst){ if(inst.ch.roundDone)return; inst.ch.nodes.forEach(function(n){ if(n.pred&&n.s===day)predItems.push({inst:inst,n:n}); }); });
  var recItems=preSchedules(day,day); if(day===T0)currentOverdueRecs().forEach(function(x){ if(!recItems.some(function(y){return y.key===x.key;}))recItems.push(x); });
  var gapItems=gapItemsAll();
  var evRules=eventRules(), openIns=instances().filter(function(i){return !i.ch.roundDone&&!i.ch.closed&&!i.ch.mixed;});
  var TABS=[['firm','已確定',firm.length],['land','排入',predItems.length+recItems.length+gapItems.length],['launch','▶ 啟動',evRules.length],['close','提前結案',openIns.length]];
  var h='<div class="daybox"><h4><span>'+day+'（星期'+wd+'／'+(off?esc2(off):'工作日')+'）'+(day===T0?'<span style="color:var(--prog);font-weight:400">　· 今天</span>':'')+'</span>'
    +'<span class="dtabs">'+TABS.map(function(x){return '<button type="button" class="dtab'+(x[0]===tab?' on':'')+'" data-dtab="'+x[0]+'">'+x[1]+'<span class="n">'+x[2]+'</span></button>';}).join('')+'</span></h4>';
  var L=loadOf(day), used=L.fixed+L.run, pct=Math.round(used/FLOW.cap*100);
  h+='<div style="padding:9px 12px;border-bottom:1px solid var(--border);font-size:12px;color:var(--text2)">這天已排 <b>'+hm(used)+'</b> ／ 可用 <b>'+hm(FLOW.cap)+'</b>　'
    +'<span style="display:inline-block;width:120px;height:9px;border-radius:5px;background:var(--border);vertical-align:middle;overflow:hidden"><i style="display:block;height:100%;width:'+Math.min(100,pct)+'%;background:'+(pct>100?'var(--over)':'var(--prog)')+'"></i></span>　'+pct+'%</div>';
  if(tab!=='firm'){
    h+='<div class="pickbar"><span>排入到</span><input type="date" id="fPick" value="'+esc2(pick)+'">'+(pick!==day?'<button id="fPickReset">＝所選日</button>':'')
      +(pastPick?'<span class="badge qd">補排</span><span style="color:var(--muted)">會問你要不要順便標已完成</span>':'')
      +(offP?'<span class="offwarn">⚠ '+esc2(offP)+'，不會自動移到工作日</span>':'')+'</div>';
  }
  function rowCard(key){ if(FLOW.openIn==='day'&&FLOW.open===key){ var ins=instByKey(key); if(ins)return '<tr><td colspan="3" style="padding:8px;background:var(--surface1)">'+flowCardHTML(ins)+'</td></tr>'; } return ''; }
  function empty(msg){return '<tr><td colspan="3" style="color:var(--muted)">'+msg+'</td></tr>';}
  h+='<table class="ftable"><tbody>';
  if(tab==='firm'){
    var edge=firm.filter(function(t){return t.s===day||t.e===day;}), thru=firm.filter(function(t){return !(t.s===day||t.e===day);});
    var firmRow=function(t,grp){
      var key=(t.cat||'')+'\u0001'+t.p, ti=(FULL.t||[]).indexOf(t), mod=endModified(t);
      var kind=grp==='thru'?'<span class="badge">進行中</span>'
        :(t.s===t.e?'<span class="badge'+(t.st==='逾期'?' due':'')+'">◆ 單日</span>'
        :(t.e===day?'<span class="badge'+(t.st==='逾期'?' due':'')+'">■ 到期</span>':'<span class="badge">▶ 開始</span>'));
      return '<tr class="pick'+(grp==='thru'?' thru':'')+'" data-open="'+esc2(key)+'"><td style="width:74px">'+kind+'</td>'
        +'<td>'+esc2(t.n)+(t.st==='已完成'?' <span class="badge wd">網頁已標完成・未儲存</span>':(!t._row?' <span class="badge nx">未儲存</span>':''))
        +'<div style="font-size:11px;color:var(--muted)">'+esc2(t.p)+'　'+md(t.s)+'→'+md(t.e)+(mod?'　<span class="modtxt">預計完成日已改（Excel 原值 '+esc2(loadEShort(t))+'）</span>':'')+'</div></td>'
        +'<td style="width:140px;text-align:right;white-space:nowrap"><span class="tag s-'+esc2(t.st)+'">'+esc2(t.st)+'</span>'
        +(canEditEnd(t)?' <button type="button" data-ee="'+ti+'">改結束日</button>':'')+'</td></tr>'+rowCard(key);
    };
    if(edge.length){h+='<tr class="grp"><td colspan="3">這天開始／到期（'+edge.length+'）</td></tr>'; edge.forEach(function(t){h+=firmRow(t,'edge');});}
    if(thru.length){h+='<tr class="grp"><td colspan="3">跨過這天、進行中（'+thru.length+'）</td></tr>'; thru.forEach(function(t){h+=firmRow(t,'thru');});}
    doneDay.forEach(function(t){var x=snapOf(t);h+='<tr style="opacity:.6"><td><span class="badge ok">已完成</span></td><td>'+esc2(x.n)+(C.isModified(t)?' <span class="modtxt">（網頁上有未儲存的變更）</span>':'')+'<div style="font-size:11px;color:var(--muted)">'+esc2(x.p)+'</div></td><td></td></tr>';});
    if(!firm.length&&!doneDay.length)h+=empty('這天沒有進行中的任務。要排新工作，切到「排入」。');
    h+='</tbody></table>';
    if(paused.length){
      h+='<div class="dsub"><a href="#" id="pauseFold" style="color:var(--navy)">'+(FLOW.showPaused?'▾':'▸')+' 另有 '+paused.length+' 筆暫停中</a></div>';
      if(FLOW.showPaused)h+='<table class="ftable"><tbody>'+paused.map(function(t){return '<tr style="opacity:.7"><td style="width:74px"><span class="tag s-暫停">暫停</span></td><td>'+esc2(t.n)+'<div style="font-size:11px;color:var(--muted)">'+esc2(t.p)+'</div></td><td></td></tr>';}).join('')+'</tbody></table>';
    }
  }else if(tab==='land'){
    predItems.forEach(function(it){
      h+='<tr class="pick'+flashCls(it.n.key)+'"'+flashAttr(it.n.key)+' data-open="'+esc2(it.inst.key)+'"><td style="width:74px"><span class="badge">推測</span></td><td>'+esc2(it.n.tp.name)+'<div style="font-size:11px;color:var(--muted)">'+esc2(it.inst.name)+'</div></td>'
        +'<td style="width:64px;text-align:right"><button data-dq="'+esc2(it.n.key)+'" data-dqs="'+esc2(pick)+'">'+btn+'</button></td></tr>'+rowCard(it.inst.key);});
    recItems.forEach(function(x){var tp=firstStep(x.r);
      h+='<tr><td style="width:74px"><span class="badge '+(x.over?'due':'soon')+'">'+(x.over?'過期未排':'週期')+'</span></td><td>'+esc2(x.r.name)
        +'<div style="font-size:11px;color:var(--muted)">第 '+(tp?tp.no:'?')+' 步 '+esc2(tp?tp.name:'')+'　基準日 '+esc2(x.base)+'</div></td>'
        +'<td style="width:64px;text-align:right"><button data-land="'+esc2(x.key)+'" data-lands="'+esc2(pick)+'">'+btn+'</button></td></tr>';});
    if(gapItems.length){
      h+='<tr class="grp"><td colspan="3">待補排的步驟（不分日期，按下去排到 '+esc2(pick)+'）</td></tr>';
      gapItems.forEach(function(it){ var wl=waitAfter(it.inst,it.n.tp.no);
        h+='<tr class="pick'+flashCls(it.n.key)+'"'+flashAttr(it.n.key)+' data-open="'+esc2(it.inst.key)+'"><td style="width:74px"><span class="badge gap">待補排</span></td><td>'+esc2(it.n.tp.no+'. '+it.n.tp.name)
          +'<div style="font-size:11px;color:var(--muted)">'+esc2(it.inst.name)+'</div>'+(wl.length?'<div class="waithint">'+esc2(waitText(wl))+'</div>':'')+'</td>'
          +'<td style="width:64px;text-align:right"><button type="button" data-gq="'+esc2(it.n.key)+'" data-gqs="'+esc2(pick)+'">'+btn+'</button></td></tr>'+rowCard(it.inst.key); });
    }
    if(!predItems.length&&!recItems.length&&!gapItems.length)h+=empty('這天沒有推測節點、週期預排或待補排的步驟。');
    h+='</tbody></table>';
    var pend=(FULL.t||[]).filter(function(t){return !t._row&&(t.s||t.e)===day;});
    if(pend.length){h+='<div class="dsub">已排入・未儲存（'+pend.length+'）</div><table class="ftable"><tbody>'
      +pend.map(function(t){return '<tr><td style="width:74px"><span class="badge nx">未儲存</span></td><td>'+esc2(t.n)+'<div style="font-size:11px;color:var(--muted)">'+esc2(t.p)+'</div></td><td></td></tr>';}).join('')+'</tbody></table>';}
  }else if(tab==='launch'){
    evRules.forEach(function(r){h+='<tr><td style="width:74px"><span class="badge qd">事件</span></td><td>'+esc2(r.name)+'<div style="font-size:11px;color:var(--muted)">在 '+esc2(pick)+' 啟動一輪（'+esc2(r.cat)+'）</div></td>'
      +'<td style="width:72px;text-align:right"><button data-launch="'+esc2(r.name)+'" data-launchd="'+esc2(pick)+'">'+(pastPick?'補排啟動':'啟動')+'</button></td></tr>';});
    if(!evRules.length)h+=empty('〈週期任務〉裡沒有「事件起跑循環」規則。');
    h+='</tbody></table>';
  }else{
    var futClose=!canCloseOn(pick);
    if(futClose&&openIns.length)h+='<tr><td colspan="3" class="closewarn">結案日不能選在今天之後（目前選的是 '+esc2(pick)+'）。請把上面「排入到」的日期改成今天或更早。</td></tr>';
    openIns.forEach(function(inst){h+='<tr><td colspan="2">'+esc2(inst.name)+'<div style="font-size:11px;color:var(--muted)">'+esc2(inst.cat)+'</div></td>'
      +'<td style="width:72px;text-align:right"><button data-close="'+esc2(inst.key)+'" data-closed="'+esc2(pick)+'"'+(futClose?' disabled title="結案日不能在今天之後"':'')+'>排結案</button></td></tr>';});
    if(!openIns.length)h+=empty('目前沒有進行中的案件。');
    h+='</tbody></table>';
  }
  return h+'</div>';
}

/* ---------------- 流程卡 ---------------- */
function taskLine(t,withStep){
  var H=hrsOf(t), ti=(FULL.t||[]).indexOf(t), when=(t.s&&t.e)?(md(t.s)+'→'+md(t.e)+offMark(t.s)):'未排程', rs='';
  if(t.s&&t.e&&t.stp!==CLOSE){
    rs=FLOW.resch===ti?('<span class="rsbox">改到 <input type="date" data-rsd="'+ti+'" value="'+esc2(t.s)+'"><button data-rsok="'+ti+'">確定</button><button data-rsx="1">取消</button></span>')
      :('<button data-rs="'+ti+'" title="改開始日，結束日依原本的工作天數重算">改期</button>');
  }
  var ee=(canEditEnd(t)&&FLOW.resch!==ti)?'<button type="button" data-ee="'+ti+'" title="只改預計完成日，開始日不動">改結束日</button>':'';
  var mod=endModified(t)?' <span class="modtxt" title="Excel 原值 '+esc2(loadEShort(t))+'">（結束日已改）</span>':'';
  return '<li><span class="tag s-'+esc2(t.st)+'">'+esc2(t.st)+'</span><span class="nm">'+(withStep?'<span class="stpno">'+(t.stp===CLOSE?'結案':(t.stp!=null?'步驟 '+t.stp:'無步驟'))+'</span>':'')+esc2(t.n)+(t.blk?'<span style="color:var(--muted)">（等 '+esc2(t.blk)+'）</span>':'')
    +(!t._row?' <span class="badge nx">未儲存</span>':'')+'</span><span class="dt">'+when+mod+'｜'+(H.h!=null?(H.src==='tpl'?'約 ':'')+hm(H.h):'未估')+'</span>'+rs+ee
    +((t._flow&&!t._row)?'<button data-uq="'+ti+'">取消排入</button>':'')+'</li>';
}
function mixedCardHTML(inst,closable){
  var m=inst.ch.mixed, list=inst.tasks.slice().sort(function(a,b){return (a.s?dv(a.s):9e15)-(b.s?dv(b.s):9e15)||((a.stp||0)-(b.stp||0));});
  return '<div class="fcard mixed"><div class="ch"><div><div class="t">'+esc2(inst.name)+'</div><div class="s">'+esc2(inst.cat||'（沒有類別）')+'　<span class="badge due">疑似多輪混在一起</span></div></div>'
    +(closable?closeBtn(inst):'')+'</div>'
    +'<div class="note2 mixnote">⚠ '+esc2(mixedReason(inst))+'。<br>這個案子的推測、步驟完成判斷、排入和結案都先停用。'
    +'請到 Excel 把開始日在 '+esc2(m.endDay)+' 之後的那一輪，「專案」改成「'+esc2(baseName(inst.name))+'（'+esc2(m.firstLater)+'）」，存檔後重新載入。</div>'
    +'<ul class="nodes"><li><div class="ico">≡</div><div class="mid"><div class="t1">全部任務（'+list.length+' 筆，依開始日排序）</div><ul class="sub">'
    +list.map(function(t){return taskLine(t,true);}).join('')+'</ul></div></li></ul></div>';
}
function liveNodes(inst){return inst.ch.nodes.filter(function(n){return n.skip!=='opt'&&n.skip!=='closed';});}
function doneCount(inst){var live=liveNodes(inst);return live.filter(function(n){return n.firm&&n.done;}).length+live.filter(function(n){return n.skip==='user';}).length;}
function closeBtn(inst){return CARDMODE==='dash'?'<button class="x" data-dcol="'+esc2(inst.key)+'">收起</button>':'<button class="x" data-closecard="1">收起</button>';}
function flashBtn(btn,key){var F=flashLive()?FLOW.flashSel:null;return (F&&F.btn===btn&&F.key===key)?' flash':'';}
function tplChip(tp){try{return (window.TPLLIB&&tp)?window.TPLLIB.chip(tp.cat,tp.no):'';}catch(e){return '';}}
function flowCardHTML(inst,closable){
  if(inst.ch.mixed)return mixedCardHTML(inst,closable);
  var DM=(CARDMODE==='dash');
  var plan=planFor(inst);
  var c=inst.ch, live=liveNodes(inst);
  var doneN=doneCount(inst);
  var state=c.closed?'已提前結案':(c.roundDone?'這一輪已完成':(c.pausedAll?'暫停中':'進行中'));
  var h='<div class="fcard"><div class="ch"'+(DM?' title="雙擊收起"':'')+'><div><div class="t">'+esc2(inst.name)+'</div><div class="s">'+esc2(inst.cat||'（沒有類別）')+'　目前進度 '+doneN+' / '+live.length+'　<span class="badge">'+state+'</span>'+(DM?CARDBADGE:'')+'</div></div>'
    +(closable?closeBtn(inst):'')+'</div>';
  if(plan)h+='<div class="note2 rnnote">儲存時會補上循環日期：專案名稱改成「'+esc2(plan.to)+'」'+(plan.noStart?'（沒有開始日，用儲存當天）':'')+'。</div>';
  if(c.pausedAll)h+='<div class="note2">未完成的任務都暫停中，恢復後才推測後面的步驟。</div>';
  if(live.length)h+=arrowHTML(inst,true);   /* v16：箭頭節點 */
  h+='<ul class="nodes" data-v16k="'+esc2(inst.key)+'">';
  c.nodes.forEach(function(n,idx){
    var g=kindOf(n.tp), isCur=(idx===c.cur);
    if(n.skip==='user'){
      var sk=n.tasks[0], ski=(FULL.t||[]).indexOf(sk);
      h+='<li class="dim skp"><div class="ico">⤼</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+'　<span class="badge">已略過</span></div>'
        +'<div class="t2">'+(sk.fin?md(sk.fin)+' 標略過':'標略過')+(sk._row?'（已記在 Excel 第 '+sk._row+' 列）':'　<span class="badge nx">未儲存</span>')+'</div></div>'
        +'<div class="rt"><button type="button" data-gu="'+ski+'">取消略過</button></div></li>';
      return;
    }
    if(n.skip){
      var why={closed:'已提前結案，略過',opt:'選配步驟，預設跳過'}[n.skip];
      h+='<li class="dim"><div class="ico">·</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+'</div><div class="t2">'+why+'</div></div>'
        +(n.skip==='opt'?'<div class="rt"><button data-opt="'+esc2(n.key)+'">納入</button></div>':'')+'</li>';
      return;
    }
    if(n.gap){
      var wl=waitAfter(inst,n.tp.no), gd=VD();
      h+='<li class="gp"><div class="ico">◌</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+tplChip(n.tp)+'　<span class="badge gap">待補排</span></div>'
        +'<div class="t2">後面的步驟已經排了，這一步還沒排。可以排入，或標略過。</div>'
        +(wl.length?'<div class="t2 waithint">'+esc2(waitText(wl))+'</div>':'')+'</div>'
        +'<div class="rt">'+(DM?'<button type="button" class="jmp" data-jg="'+esc2(n.key)+'">到日曆排入 ↗</button>'
          :'<span class="gpick"><input type="date" data-gd="1" value="'+esc2(gd)+'" aria-label="排入日期"><button type="button" data-gq="'+esc2(n.key)+'">排入</button></span>')
        +'<button type="button" data-gs="'+esc2(n.key)+'">略過這一步</button></div></li>';
      return;
    }
    if(n.plan){h+='<li class="dim"><div class="ico">○</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+tplChip(n.tp)+'</div><div class="t2">這個月還沒排：週期任務到期時，在日曆的「週期預排」排入</div></div></li>';return;}
    if(n.hold){h+='<li class="dim"><div class="ico">⏸</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+'</div><div class="t2">暫停中，恢復後才推測</div></div></li>';return;}
    if(n.firm){
      var ic=n.done?'✓':(n.st==='暫停'?'⏸':(n.st==='等待中'?'⏳':(isCur?'●':'○')));
      h+='<li class="'+(n.done?'dim':'')+'"><div class="ico">'+ic+'</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+tplChip(n.tp)+'　<span class="tag s-'+esc2(n.st)+'">'+esc2(n.st)+'</span>'
        +(n.tasks.length>1?'<span style="font-size:11px;color:var(--muted)">　'+n.tasks.length+' 筆，全部完成才算完成</span>':'')+'</div>'
        +'<ul class="sub">'+n.tasks.map(function(t){return taskLine(t);}).join('')+'</ul></div></li>';
      return;
    }
    var hh=tplHrs(n.tp.cat,n.tp.no);
    var st2=g==='等待'?('等待 '+waitOf(n.tp)+' 天'):(g==='他人'?('等他人 '+waitOf(n.tp)+' 天'):(hh!=null?'推測｜約 '+hm(hh):'推測｜未估'));
    h+='<li class="pd"><div class="ico">'+(g==='等待'?'⏳':(g==='他人'?'⏱':'○'))+'</div><div class="mid"><div class="t1">'+n.tp.no+'. '+esc2(n.tp.name)+tplChip(n.tp)+'</div><div class="t2">'+esc2(st2)+'</div></div>'
      +'<div class="rt"><span class="dt">'+md(n.s)+'→'+md(n.e)+offMark(n.s)+'</span>'+(DM?'<button type="button" class="jmp" data-jq="'+esc2(n.key)+'">到日曆排入 ↗</button>':'<button data-q="'+esc2(n.key)+'">排入</button>')+'</div></li>';
  });
  var extras=c.extras.filter(function(t){return true;});
  if(extras.length){
    h+='<li><div class="ico">＋</div><div class="mid"><div class="t1">其他任務（沒有對到展開範圍內的步驟）</div><ul class="sub">'+extras.map(function(t){return taskLine(t);}).join('')+'</ul></div></li>';
  }
  if(!c.nodes.length&&!extras.length)h+='<li class="dim"><div class="mid">這個類別在〈循環步驟表〉沒有步驟。</div></li>';
  h+='</ul>';
  var predN=c.nodes.filter(function(n){return n.pred;}).length;
  if(predN)h+='<div class="ft">'+(DM?'<button type="button" class="jmp" data-jall="'+esc2(inst.key)+'">到日曆全部排入（'+predN+' 步）↗</button>'
    :'<button class="'+flashBtn('landall',inst.key)+'" data-landall="'+esc2(inst.key)+'">剩下的全部排入（'+predN+' 步，照推測日期）</button>')+'</div>';
  if(canNewRound(inst)&&DM){
    var tpd=stepsForInst(inst)[0];
    h+='<div class="ft nrbar"><span class="nrl">這一輪已完成，可以開新一輪（第一步「'+esc2(tpd.no+'. '+tpd.name)+'」）</span><button type="button" class="jmp" data-jnr="'+esc2(inst.key)+'">到日曆開新一輪 ↗</button></div>';
  }else if(canNewRound(inst)){
    var nd=VD(), tp0=stepsForInst(inst)[0];
    h+='<div class="ft nrbar"><span class="nrl">開新一輪，第一步「'+esc2(tp0.no+'. '+tp0.name)+'」排到</span><input type="date" data-nrd="1" value="'+esc2(nd)+'">'
      +'<button type="button" class="primary'+flashBtn('nr',inst.key)+'" data-nr="'+esc2(inst.key)+'">開新一輪</button>'
      +'<span class="nrh">新專案名稱：<b data-nrh="1">'+esc2(newRoundName(inst,nd))+'</b></span></div>';
  }else if(c.roundDone&&isDateRuleInst(inst)){
    h+='<div class="ft"><span class="nrh">這是週期任務排出來的案子，下一期請從日曆上的週期預排排入。</span></div>';
  }
  return h+'</div>';
}
function recCardHTML(key){
  var parts=key.split('\u0001'), r=(APP.rules||[]).filter(function(x){return x.name===parts[1];})[0], base=parts[2];
  if(!r)return '';
  var T0=TD(), def=dv(base)<dv(T0)?T0:base, sm=(stepMap()[r.cat]||[]).filter(function(s){return s.no>=r.a&&s.no<=r.b;});
  return '<div class="fcard"><div class="ch"><div><div class="t">'+esc2(r.name)+'</div><div class="s">'+esc2(r.trig)+'　'+esc2(r.type)+'　本期基準日 '+esc2(base)+(dv(base)<dv(T0)?'　<span class="badge due">已過期、還沒排入</span>':'')+'</div></div>'
    +'<button class="x" data-closecard="1">收起</button></div>'
    +'<ul class="nodes">'+sm.map(function(s,i){return '<li class="'+(i?'pd':'')+'"><div class="ico">'+(i?'○':'●')+'</div><div class="mid"><div class="t1">'+s.no+'. '+esc2(s.name)+'</div><div class="t2">'+esc2(s.kind)+(s.hrs!=null?'｜約 '+hm(s.hrs):'')+(i?'｜排入第一步後會接成推測尾巴':'｜排入時寫進任務主表')+'</div></div></li>';}).join('')+'</ul>'
    +'<div class="ft"><span style="font-size:12px;color:var(--text2)">第一步排到</span><input type="date" id="recDay" value="'+def+'" style="font:inherit;font-size:12px;padding:2px 6px;border:1px solid var(--border2);border-radius:6px">'
    +'<button data-recland="'+esc2(key)+'">'+(r.month?'排入整個月':'排入第一步')+'</button><span style="font-size:11.5px;color:var(--muted)">專案名稱：'+esc2(r.bundle?C.bundleName(r,base):C.projOf(r,base))+(r.bundle?'（每月合併）':'')+'</span></div></div>';
}

/* ---------------- 全部案件 ---------------- */
function allCases(){
  var ins=instances(); if(!ins.length)return '';
  var open=ins.filter(function(i){return !i.ch.roundDone;}), closed=ins.filter(function(i){return i.ch.roundDone;});
  var body='';
  if(FLOW.allOpen){
    body='<table class="ftable" style="border-top:1px solid var(--border)"><tbody>';
    open.concat(closed).forEach(function(i){
      body+='<tr class="pick" data-open="'+esc2(i.key)+'" data-openin="all"><td>'+esc2(i.name)+(i.cat&&i.cat!==i.name?'<div style="font-size:11px;color:var(--muted)">'+esc2(i.cat)+'</div>':'')+'</td>'
        +'<td style="width:110px;text-align:right;color:var(--muted);font-size:11px">'+(i.ch.mixed?'<span style="color:var(--over)">⚠ 疑似多輪</span>':(i.ch.closed?'已提前結案':(i.ch.roundDone?'已完成':(i.ch.pausedAll?'暫停中':'進行中'))))+'</td></tr>';
      if(FLOW.openIn==='all'&&FLOW.open===i.key)body+='<tr><td colspan="2" style="padding:8px;background:var(--surface1)">'+flowCardHTML(i)+'</td></tr>';
    });
    body+='</tbody></table>';
  }
  return '<div class="fsec"><div style="border:1px solid var(--border);border-radius:11px;background:var(--surface);overflow:hidden">'
    +'<button id="allToggle" style="width:100%;text-align:left;border:none;background:none;padding:11px 14px;font:inherit;font-size:13.5px;font-weight:600;color:var(--text);cursor:pointer;display:flex;gap:8px">'
    +'<span style="color:var(--muted)">'+(FLOW.allOpen?'▾':'▸')+'</span>全部案件<span style="color:var(--muted);font-weight:400;font-size:11.5px">'+open.length+' 進行中 · '+closed.length+' 已完成</span></button>'+body+'</div></div>';
}

function renderFlow(){
  var p=document.getElementById('flowPanel'); if(!p)return;
  if(!(FULL.t||[]).length){p.innerHTML='<div class="empty">先到甘特圖載入 Excel 檔，日曆排程才有資料。</div>';return;}
  var card='';
  if(FLOW.open&&FLOW.openIn==='cal'){
    if(FLOW.open.indexOf('rec\u0001')===0)card=recCardHTML(FLOW.open);
    else{var ins=instByKey(FLOW.open); if(ins)card=flowCardHTML(ins,true); else FLOW.open=null;}
  }
  p.innerHTML=(FLOW.back?'<div class="fback"><button type="button" id="fBack">← 回專案總覽</button></div>':'')
    +topLoad()+bar()+(window.warnBoxHTML?window.warnBoxHTML():'')+mixedBoxHTML()+futureDoneBoxHTML()
    +'<div class="fsec"><h2>工作會出現在哪一天<span class="n">點 ▶ 看流程卡 · 點 ■ ◆ 改預計完成日 · 點日期空白處看當天明細</span></h2>'+calHTML()
    +(card?'<div id="calCard">'+card+'</div>':'')+dayPanel(VD())+'</div>'+allCases();
  wire(p);
}
window.renderFlow=renderFlow;

function nodeByKeyG(k){var parts=String(k).split('\u0001'),inst=instByKey(parts[0]+'\u0001'+parts[1]);if(!inst)return null;
  var node=null;inst.ch.nodes.forEach(function(n){if(n.key===k)node=n;});return node?{inst:inst,node:node}:null;}
function wire(p){
  function all(sel,fn){p.querySelectorAll(sel).forEach(fn);}
  var cap=p.querySelector('#fCap'); if(cap)cap.onchange=function(){var v=parseFloat(cap.value);if(v>0&&v<=24){FLOW.cap=v;save();renderFlow();}};
  var rs=p.querySelector('#fReset'); if(rs)rs.onclick=function(){var n=pendingFlow().length;if(!n){OPTIN={};renderFlow();return;}
    if(!confirm('撤回 '+n+' 筆尚未儲存的排入？'))return; pendingFlow().slice().forEach(unland); OPTIN={}; refresh();};
  var tp=p.querySelector('#tglPred'); if(tp)tp.onclick=function(){setPred(!FLOW.pred);};
  var tdn=p.querySelector('#tglDone'); if(tdn)tdn.onclick=function(){FLOW.showDone=!FLOW.showDone;renderFlow();};
  all('[data-mv]',function(b){b.onclick=function(){var d=+b.dataset.mv;if(!d)FLOW.mon=null;else{var a=monKey().split('-'),y=+a[0],m=+a[1]+d;if(m<1){m=12;y--;}if(m>12){m=1;y++;}FLOW.mon=y+'-'+p2(m);}renderFlow();};});
  all('.dc,.dn,.more',function(d){d.onclick=function(){if(FLOW.day!==d.dataset.d){FLOW.day=d.dataset.d;FLOW.pick=null;FLOW.resch=null;FLOW.dtab='firm';if(FLOW.openIn==='day'||FLOW.openIn==='jump')FLOW.open=null;FLOW.tgt=null;}renderFlow();};});
  var fb=p.querySelector('#fBack'); if(fb)fb.onclick=function(){var y=FLOW.back?FLOW.back.y:0;FLOW.back=null;FLOW.tgt=null;if(FLOW.openIn==='jump')FLOW.open=null;
    if(window.setView)window.setView('dash'); setTimeout(function(){window.scrollTo(0,y);},0);};
  all('.fn[data-fo]',function(b){
    function go(e){e.stopPropagation();var k=b.dataset.fo;if(FLOW.open===k&&FLOW.openIn==='cal')FLOW.open=null;else{FLOW.open=k;FLOW.openIn='cal';}if(!FLOW.tgt||FLOW.tgt.key!==FLOW.open)FLOW.tgt=null;FLOW.resch=null;closeEndPop();renderFlow();
      var cc=document.getElementById('calCard'); if(cc&&cc.scrollIntoView)cc.scrollIntoView({block:'nearest'});}
    b.onclick=go; b.onkeydown=function(e){if(e.key==='Enter'||e.key===' '){e.preventDefault();go(e);}};
  });
  all('[data-ee]',function(b){
    function go(e){e.stopPropagation();var t=(FULL.t||[])[+b.dataset.ee]; if(t)openEndPop(t,b);}
    b.onclick=go; if(b.classList.contains('fn'))b.onkeydown=function(e){if(e.key==='Enter'||e.key===' '){e.preventDefault();go(e);}};
  });
  all('[data-closecard]',function(b){b.onclick=function(){FLOW.open=null;FLOW.tgt=null;renderFlow();};});
  all('[data-dtab]',function(b){b.onclick=function(){if(FLOW.dtab!==b.dataset.dtab){FLOW.dtab=b.dataset.dtab;FLOW.resch=null;renderFlow();}};});
  var pf=p.querySelector('#pauseFold'); if(pf)pf.onclick=function(e){e.preventDefault();FLOW.showPaused=!FLOW.showPaused;renderFlow();};
  var pk=p.querySelector('#fPick'); if(pk)pk.onchange=function(){var v=pk.value;FLOW.pick=(v&&v!==VD())?v:null;renderFlow();};
  var pkr=p.querySelector('#fPickReset'); if(pkr)pkr.onclick=function(){FLOW.pick=null;renderFlow();};
  all('[data-open]',function(tr){tr.onclick=function(e){if(e.target.tagName==='BUTTON'||e.target.tagName==='INPUT')return;
    var k=tr.dataset.open,src=tr.dataset.openin||'day'; if(FLOW.open===k&&FLOW.openIn===src)FLOW.open=null; else{FLOW.open=k;FLOW.openIn=src;} FLOW.resch=null; renderFlow();};});
  var at=p.querySelector('#allToggle'); if(at)at.onclick=function(){FLOW.allOpen=!FLOW.allOpen;if(!FLOW.allOpen&&FLOW.openIn==='all')FLOW.open=null;renderFlow();};
  function openAfter(key){FLOW.open=key;FLOW.openIn='cal';FLOW.resch=null;}
  var nodeByKey=nodeByKeyG;
  all('[data-dq]',function(b){b.onclick=function(){var x=nodeByKey(b.dataset.dq); if(!x||!x.node.pred)return;
    var day=b.dataset.dqs||x.node.s, s=x.node.s, e=x.node.e; if(day!==x.node.s){var sp=spanOf(x.node.tp,day);s=sp.s;e=sp.e;}
    var inst=x.inst, tp=x.node.tp;
    withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:inst.name,e:e},function(mode){
      var t=landNode(inst.cat,inst.name,tp,s,e,inst.tasks); applyPast(t,day,mode); openAfter(inst.key); refresh();});};});
  all('[data-q]',function(b){b.onclick=function(){var x=nodeByKey(b.dataset.q); if(!x||!x.node.pred)return;
    landNode(x.inst.cat,x.inst.name,x.node.tp,x.node.s,x.node.e,x.inst.tasks); refresh();};});
  all('[data-landall]',function(b){b.onclick=function(){var inst=instByKey(b.dataset.landall); if(!inst)return;
    var n=inst.ch.nodes.filter(function(x){return x.pred;}).length; if(!confirm('把「'+inst.name+'」剩下的 '+n+' 步照推測日期全部排入？（儲存前都可以撤回）'))return;
    landRemaining(inst); refresh();};});
  all('[data-uq]',function(b){b.onclick=function(){var t=(FULL.t||[])[+b.dataset.uq]; if(t&&unland(t))refresh();};});
  all('[data-opt]',function(b){b.onclick=function(){OPTIN[b.dataset.opt]=1;renderFlow();};});
  function landFromKey(key,day){var parts=key.split('\u0001'),r=(APP.rules||[]).filter(function(x){return x.name===parts[1];})[0]; if(!r||!day)return;
    var base=parts[2], tp=firstStep(r); if(!tp)return;
    if(C.ruleLanded(r,base)){alert('「'+r.name+'」'+base+' 這一期已經排入過了。');return;}
    if(r.month){var mp=C.monthPlan(r,base), past=mp.filter(function(x){return dv(x.s)<dv(TD());}).length;
      if(!confirm('把「'+C.bundleName(r,base)+'」整個月的 '+mp.length+' 筆一次排入？'+(past?'\n其中 '+past+' 筆的日期已經過了，會先排入、不標完成。':'')+'\n\n'+mp.map(function(x){return x.s.slice(5).replace('-','/')+'　'+x.tp.name;}).join('\n')))return;
      openAfter(landMonth(r,base,'plain').key); refresh(); return;}
    if(r.bundle){var bn=C.bundleName(r,base);
      withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:bn,e:spanOf(tp,day).e},function(mode){var k=landRule(r,base,day,mode,bn); if(k){openAfter(k);refresh();}}); return;}
    var dn=(window.V9&&window.V9.defName)?window.V9.defName(r.name,day):C.projOf(r,base);
    V9ask({title:'排入「'+r.name+'」'+base+' 這一期',def:dn},function(nm){
    withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:nm,e:spanOf(tp,day).e},function(mode){
      var k=landRule(r,base,day,mode,nm); if(k){openAfter(k);refresh();}});});}
  all('[data-land]',function(b){b.onclick=function(){landFromKey(b.dataset.land,b.dataset.lands);};});
  all('[data-recland]',function(b){b.onclick=function(){var d=(p.querySelector('#recDay')||{}).value; if(!d)return; landFromKey(b.dataset.recland,d);};});
  all('[data-launch]',function(b){b.onclick=function(){var r=eventRules().filter(function(y){return y.name===b.dataset.launch;})[0]; if(!r)return;
    var day=b.dataset.launchd||VD(), tp=firstStep(r); if(!tp)return;
    var dn=(window.V9&&window.V9.defName)?window.V9.defName(r.name,day):r.name+'（'+day+'）';
    V9ask({title:'啟動「'+r.name+'」',def:dn},function(nm){
    withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:nm,e:spanOf(tp,day).e},function(mode){
      var k=launchEvent(r,day,mode,nm); if(k){openAfter(k);refresh();}});});};});
  all('[data-close]',function(b){b.onclick=function(){var inst=instByKey(b.dataset.close); if(!inst)return; var day=b.dataset.closed||VD();
    if(!canCloseOn(day)){alert('結案日不能在今天之後（'+day+'）。請改成今天或更早的日期。');return;}
    if(!confirm('把「'+inst.name+'」結案在 '+day+'？沒做的步驟會標為略過、不再推測。'))return; if(closeInst(inst,day))refresh();};});
  all('[data-gq]',function(b){b.onclick=function(ev){if(ev)ev.stopPropagation();
    var x=nodeByKey(b.dataset.gq); if(!x||!x.node.gap)return;
    var day=b.dataset.gqs; if(!day){var inp=b.parentNode.querySelector('input[data-gd]'); day=inp&&inp.value;} if(!day)return;
    var inst=x.inst, tp=x.node.tp, sp=spanOf(tp,day);
    withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:inst.name,e:sp.e},function(mode){
      var t=landNode(inst.cat,inst.name,tp,sp.s,sp.e,inst.tasks,'由日曆排程排入（補排跳過的步驟）'); applyPast(t,day,mode); openAfter(inst.key); refresh();});};});
  all('input[data-gd]',function(inp){inp.onclick=function(ev){ev.stopPropagation();}; inp.onchange=inp.oninput=function(){var b=inp.parentNode.querySelector('button[data-gq]'); if(b)b.disabled=!inp.value;};});
  all('[data-gs]',function(b){b.onclick=function(ev){if(ev)ev.stopPropagation();
    var x=nodeByKey(b.dataset.gs); if(!x||!x.node.gap)return; if(skipStep(x.inst,x.node.tp)){openAfter(x.inst.key);refresh();}};});
  all('[data-gu]',function(b){b.onclick=function(ev){if(ev)ev.stopPropagation();
    var t=(FULL.t||[])[+b.dataset.gu]; if(!isSkipRow(t))return;
    if(t._row&&!confirm('取消略過：儲存時會清空試算表第 '+t._row+' 列（'+t.n+'）。\n這一步會回到「待補排」。確定嗎？'))return;
    var key=(t.cat||'')+'\u0001'+t.p; if(unskip(t)){openAfter(key);refresh();}};});
  all('[data-fdz]',function(b){b.onclick=function(ev){ev.preventDefault();ev.stopPropagation();var t=(FULL.t||[])[+b.dataset.fdz]; if(!t)return;
    t.g=0; t.gBlank=false; t.gTxt=null; refresh();};});
  all('[data-fdt]',function(b){b.onclick=function(ev){ev.preventDefault();ev.stopPropagation();var t=(FULL.t||[])[+b.dataset.fdt]; if(!t)return;
    t.fin=TD(); t.finBad=null; refresh();};});
  all('[data-fdr]',function(b){b.onclick=function(ev){ev.preventDefault();ev.stopPropagation();var t=(FULL.t||[])[+b.dataset.fdr]; if(!t)return;
    var a=snapAnomaly(t); if(!a||a.kind!=='round')return; t.p=a.to; refresh();};});
  all('[data-fdu]',function(b){b.onclick=function(ev){ev.preventDefault();ev.stopPropagation();var t=(FULL.t||[])[+b.dataset.fdu]; if(!t)return;
    if(b.dataset.fdk==='round')restoreFromLoad(t,['p']); else restoreFromLoad(t,['g','fin']); refresh();};});
  all('[data-mixopen]',function(a){a.onclick=function(e){e.preventDefault();openAfter(a.dataset.mixopen);renderFlow();
    var cc=document.getElementById('calCard'); if(cc&&cc.scrollIntoView)cc.scrollIntoView({block:'nearest'});};});
  all('input[data-nrd]',function(inp){inp.oninput=inp.onchange=function(){
    var bar=inp.parentNode, b=bar.querySelector('button[data-nr]'), out=bar.querySelector('[data-nrh]'), inst=b&&instByKey(b.dataset.nr);
    if(out&&inst)out.textContent=inp.value?newRoundName(inst,inp.value):'（請選日期）'; if(b)b.disabled=!inp.value;};});
  all('button[data-nr]',function(b){b.onclick=function(){
    var inst=instByKey(b.dataset.nr); if(!canNewRound(inst))return;
    var inp=b.parentNode.querySelector('input[data-nrd]'), day=inp&&inp.value; if(!day)return;
    var tp=stepsForInst(inst)[0]; if(!tp)return;
    var dn=(window.V9&&window.V9.roundName)?window.V9.roundName(inst,day):newRoundName(inst,day);
    V9ask({title:'「'+baseName(inst.name)+'」開新一輪',def:dn},function(nm){
    withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:nm,e:spanOf(tp,day).e},function(mode){
      var k=startNewRound(inst,day,mode,nm); if(k){openAfter(k);refresh();}});});};});
  all('[data-rs]',function(b){b.onclick=function(e){e.stopPropagation();FLOW.resch=+b.dataset.rs;renderFlow();};});
  all('[data-rsx]',function(b){b.onclick=function(e){e.stopPropagation();FLOW.resch=null;renderFlow();};});
  all('[data-rsd]',function(i){i.onclick=function(e){e.stopPropagation();};});
  all('[data-rsok]',function(b){b.onclick=function(e){e.stopPropagation();var idx=+b.dataset.rsok,inp=p.querySelector('[data-rsd="'+idx+'"]');
    var t=(FULL.t||[])[idx]; FLOW.resch=null; if(inp&&inp.value&&reschedule(t,inp.value))refresh(); else renderFlow();};});
}

/* ================================================================
   v7：儀表板「各專案進度」流程卡清單（FLOWDASH）
   ================================================================ */
var DASHF={order:null, mode:{}, exp:{}};          /* order／mode：離開儀表板前凍結；exp：這次開網頁期間記住的展開狀態 */
function dashReset(){DASHF.order=null;DASHF.mode={};FLOW.resch=null;}
function caseCounts(inst){
  var c={n:0,open:0,ov:0,w:0,pz:0};
  inst.tasks.forEach(function(t){ if(isSkipRow(t))return; c.n++;
    if(t.st!=='已完成'&&t.st!=='暫停')c.open++; if(t.st==='逾期')c.ov++; if(t.st==='等待中')c.w++; if(t.st==='暫停')c.pz++; });
  return c;
}
function nextPredDay(inst){
  var d=null; inst.ch.nodes.forEach(function(n){ if(n.pred&&(!d||dv(n.s)<dv(d)))d=n.s; });
  if(!d&&inst.ch.nodes.some(function(n){return n.gap;}))d=TD();
  return d||'9999-12-31';
}
function isOpenItem(key){var m=DASHF.mode[key];return m==='card'?DASHF.exp[key]!==false:DASHF.exp[key]===true;}
/* v16：排序用的等級——有逾期節點最前（逾期最久的排第一）→ 目前節點的到期日近→遠 → 只剩推測 → 這一輪已完成 */
function rankOf(inst){
  var c=inst.ch, cnt=caseCounts(inst);
  if(c.roundDone&&!c.mixed)return {tier:3,k:''};
  var ov=[]; inst.tasks.forEach(function(t){ if(t.st==='逾期'&&t.e)ov.push(t.e); });
  if(ov.length){ov.sort();return {tier:0,k:ov[0]};}
  if(cnt.open===0&&cnt.pz>0)return {tier:1.5,k:'9999-12-31'};   /* v17：暫停中的專案排到進行中的後面 */
  if(cnt.open+cnt.pz>0){
    var n=(c.cur!=null&&c.nodes)?c.nodes[c.cur]:null, e=(n&&n.e)?n.e:null;
    if(!e){var es=inst.tasks.filter(function(t){return t.st!=='已完成'&&t.st!=='暫停'&&t.e;}).map(function(t){return t.e;}).sort(); e=es[0]||null;}
    return {tier:1,k:e||'9999-12-31'};
  }
  return {tier:2,k:nextPredDay(inst)};
}
window.V16RANK=function(){
  var m={};
  try{instances().forEach(function(i){var r=rankOf(i),o=m[i.name]; if(!o||r.tier<o.tier||(r.tier===o.tier&&r.k<o.k))m[i.name]=r;});}catch(e){}
  return m;
};
/* v16：箭頭節點（逾期＝紅色加寬、目前這一步＝藍綠加寬，其他只寫步驟號） */
function arrowHTML(inst,full){
  var c=inst.ch, idx=[];
  c.nodes.forEach(function(n,i){ if(n.skip==='opt'||n.skip==='closed')return; idx.push(i); });
  var h='<div class="v16-arw'+(full?' full':'')+'" data-v16k="'+esc2(inst.key)+'">';
  idx.forEach(function(i,j){
    var n=c.nodes[i], k='todo';
    if(n.firm&&n.done)k='done';
    else if(n.skip)k='skip';
    else if(n.gap)k='gap';
    else if(n.pred)k='pred';
    else if(n.hold)k='hold';
    else if(n.firm&&n.st==='逾期')k='over';
    else if(n.firm&&(n.st==='等待中'||n.st==='暫停'))k='wait';
    var cur=(c.cur===i), over=(k==='over'), wide=cur||over, due=n.e?md(n.e):'';
    var sub=over?('逾期・到期 '+due):(cur&&due?('到期 '+due):'');
    if(window.V17SUB){var v17s=window.V17SUB(inst,n,k,cur);if(v17s!=null)sub=v17s;}
    if(n.plan&&cur)sub='這個月還沒排';
    var lab=wide?(n.tp.no+'　'+n.tp.name):(String(n.tp.no)+(over?' !':''));
    var tip=n.tp.no+'. '+n.tp.name+'｜'+({done:'已完成',skip:'略過',gap:'待補排',pred:'推測',hold:'暫停中',over:'逾期',wait:(n.st||'等待中'),todo:(n.st||'未開始')}[k]).replace(/^/,n.plan?'這個月還沒排｜':'').replace(/｜未開始$/,'')+(n.e?'｜到期 '+due:'');
    h+='<button type="button" class="v16-a k-'+k+(((n.firm&&n.st==='暫停')||n.hold)?' k-pz':'')+(cur?' cur':'')+(wide?' wide':'')+(j===0?' first':'')+'" data-v16i="'+i+'" title="'+esc2(tip)+'" aria-label="'+esc2(tip)+'">'
      +'<span class="v16-al">'+esc2(lab)+'</span>'+(wide&&sub?'<span class="v16-as">'+esc2(sub)+'</span>':'')+'</button>';
  });
  return h+'</div>';
}
function dashRowHTML(inst,I){
  var c=I.c, live=liveNodes(inst);
  var sub=esc2(inst.cat||'（沒有類別）')+(live.length&&!inst.ch.mixed?'　'+doneCount(inst)+' / '+live.length:'')+(I.seg===2?'　只剩推測':'')+(window.V17CHIP?window.V17CHIP(inst):(c.pz&&!c.open?'　暫停中':''));
  return '<div class="pjrow v16-row'+(I.rk.tier===0?' v16-ov':'')+'" tabindex="0" aria-expanded="false" title="點專案名稱或雙擊這一列，攤開細項">'
    +'<button type="button" class="v16-pjx" data-pexp="1" aria-label="攤開「'+esc2(inst.name)+'」的細項"><span class="v16-chev" aria-hidden="true"></span>'
    +'<span class="pjn"><span class="pjt" title="'+esc2(inst.name)+'">'+esc2(inst.name)+'</span><span class="pjs">'+sub+'</span></span></button>'
    +(inst.ch.mixed?'<span class="badge due">疑似多輪混在一起，點專案名稱看細項</span>'
      :(live.length?arrowHTML(inst,false):'<span class="v16-nochain">'+c.n+' 筆子任務（沒有對應〈循環步驟表〉的流程）</span>'))
    +'</div>';
}
function dashHTML(all,showAll){
  var vis={}; (all||[]).forEach(function(t){vis[(t.cat||'')+'\u0001'+t.p]=1;});
  var ins=instances().filter(function(i){return vis[i.key];}), info={};
  ins.forEach(function(i){var c=caseCounts(i); info[i.key]={c:c,seg:i.ch.roundDone?3:((c.open+c.pz>0)?1:2),rk:rankOf(i)};});
  function nm(a,b){return String(a.name).localeCompare(String(b.name),'zh-Hant');}
  function cmp(a,b){var A=info[a.key].rk,B=info[b.key].rk; return (A.tier-B.tier)||(A.k<B.k?-1:(A.k>B.k?1:0))||nm(a,b);}
  var pos=null; if(DASHF.order){pos={};DASHF.order.forEach(function(k,i){pos[k]=i;});}
  var list=ins.filter(function(i){return showAll||info[i.key].seg<3||(pos&&pos[i.key]!=null);});
  list.sort(function(a,b){ if(pos){var pa=pos[a.key],pb=pos[b.key]; if(pa!=null&&pb!=null)return pa-pb; if(pa!=null)return -1; if(pb!=null)return 1;} return cmp(a,b); });
  DASHF.order=list.map(function(i){return i.key;});
  var runN=ins.filter(function(i){return info[i.key].seg<3;}).length;
  var T=window.V16TEACH||function(){return '';};
  var h='<div class="dsec v16-q2"><h2><span class="v16-qn">② 各自進行到哪個階段？</span>'+T(2)
    +'<span class="h2n">'+(showAll?list.length+' 個案子（含這一輪已完成）':runN+' 個進行中（共 '+ins.length+'）')+'</span>'
    +'<span class="v16-lg" aria-hidden="true"><span><i class="lo"></i>逾期節點</span><span><i class="ln"></i>目前節點</span><span><i class="ld"></i>已完成</span><span><i class="lt"></i>還沒到</span></span>'
    +'<button id="projTgl">'+(showAll?'只看還在跑的':'看全部 '+ins.length+' 個')+'</button></h2>'
    +'<p class="hint">排序：有逾期節點的在前（逾期最久的排第一），其餘依目前節點的到期日由近到遠。點專案名稱攤開細項；攤開後滑鼠移到箭頭上，下方對應的待辦會亮起。</p>';
  if(!list.length)return h+'<div class="card" style="padding:14px;color:var(--muted)">沒有符合的案子。</div></div>';
  h+='<div class="pjlist">';
  var popK=null, popH='';
  try{
    CARDMODE='dash';
    var smalls=[];
    list.forEach(function(i){
      var I=info[i.key];
      if(!DASHF.mode[i.key])DASHF.mode[i.key]='row';
      CARDBADGE=I.seg===2?' <span class="badge nx">只剩推測</span>':'';
      var op=isOpenItem(i.key);
      if(op&&!popK){ popK=i.key; popH='<div class="pjitem" data-pk="'+esc2(i.key)+'">'+((!i.ch.mixed&&window.V17CARD)?window.V17CARD(i,I):flowCardHTML(i,true))+'</div>'; }
      else if(op){ DASHF.exp[i.key]=false; if(DASHF.mode[i.key]==='card')DASHF.mode[i.key]='row'; }
      if(window.V19small&&window.V19small(i)){ smalls.push(i); return; }      /* 第 7 批：流程只有 1～2 步的收成最下面一行 */
      h+='<div class="pjitem'+(popK===i.key?' v19-popsrc':'')+'" data-pk="'+esc2(i.key)+'">'+dashRowHTML(i,I)+'</div>';
    });
    if(smalls.length)h+='<div class="v19-small">另外 '+smalls.length+' 個小專案（流程只有 1～2 步）：'+smalls.map(function(i){
      var ov=i.tasks.some(function(t){return t.st==='逾期';}), d=i.tasks.filter(function(t){return t.st!=='已完成'&&t.e;}).map(function(t){return t.e;}).sort()[0];
      return '<button type="button" class="v19-smb'+(ov?' od':'')+'" data-v19sm="'+esc2(i.key)+'">'+esc2(baseName(i.name))+(d?' <small>'+(ov?'逾期 ':'')+md(d)+'</small>':'')+'</button>';
    }).join('')+'</div>';
  }finally{ CARDMODE='cal'; CARDBADGE=''; }
  h+='</div></div>';
  if(popK)h='<div class="v19-pjpop" data-pjpop="1"><div class="v19-pjdlg" role="dialog" aria-modal="true" aria-label="專案細項"><button type="button" class="v19-pjx" data-pjclose="1" aria-label="關閉" title="關閉（Esc）">✕</button>'+popH
    +'<div class="v19-tri" hidden><span>小技巧：對子任務<b>連點三下</b>，直接到甘特圖打開編輯。</span><button type="button" data-trix="1" aria-label="知道了">知道了</button></div></div></div>'+h;
  return h;
}
function rerenderDash(){ if(window.renderDash)window.renderDash(); }
window.V19PJ={close:function(){ var ch=false;
    Object.keys(DASHF.exp).forEach(function(k){ if(isOpenItem(k)){DASHF.exp[k]=false;ch=true;} });
    Object.keys(DASHF.mode).forEach(function(k){ if(DASHF.mode[k]==='card'){DASHF.mode[k]='row';ch=true;} });
    if(ch)rerenderDash(); return ch; },
  /* 週報信的箭頭連結：打開這個專案的置中視窗，停在第 no 步 */
  open:function(key,no){ var inst=instByKey(key); if(!inst)return false;
    Object.keys(DASHF.exp).forEach(function(k){DASHF.exp[k]=false;});
    Object.keys(DASHF.mode).forEach(function(k){if(DASHF.mode[k]==='card')DASHF.mode[k]='row';});
    DASHF.exp[key]=true;
    if(no!=null&&inst.ch&&inst.ch.nodes)for(var i=0;i<inst.ch.nodes.length;i++)if(String(inst.ch.nodes[i].tp.no)===String(no)){ if(window.V17SEL)window.V17SEL(key,i); break; }
    rerenderDash(); return true; }};
function dashWire(root){
  if(!root)return;
  try{if(window.V16hlApply)setTimeout(function(){window.V16hlApply(root);},0);}catch(e){}
  function all(sel,fn){root.querySelectorAll(sel).forEach(fn);}
  function keyOf(el){var it=el.closest('.pjitem');return it?it.dataset.pk:null;}
  function toggle(key,focusAfter){ if(!key)return; DASHF.exp[key]=!isOpenItem(key);
    if(DASHF.exp[key]){ Object.keys(DASHF.exp).forEach(function(k){if(k!==key)DASHF.exp[k]=false;}); Object.keys(DASHF.mode).forEach(function(k){if(k!==key&&DASHF.mode[k]==='card')DASHF.mode[k]='row';}); }
    rerenderDash();
    if(focusAfter){var it=document.querySelector('.pjitem[data-pk="'+(window.CSS&&CSS.escape?CSS.escape(key):key)+'"]');var f=it&&it.querySelector('.pjrow,[data-dcol]');if(f)try{f.focus();}catch(e){}} }
  all('.pjrow',function(r){ r.ondblclick=function(e){e.preventDefault();toggle(keyOf(r));};
    r.onkeydown=function(e){if(e.target===r&&(e.key==='Enter'||e.key===' ')){e.preventDefault();toggle(keyOf(r),true);}}; });
  all('[data-pexp]',function(b){b.onclick=function(e){e.stopPropagation();toggle(keyOf(b),true);};});
  all('[data-dcol]',function(b){b.onclick=function(e){e.stopPropagation();toggle(keyOf(b),true);};});
  all('.pjitem .fcard>.ch',function(ch){ch.ondblclick=function(e){if(e.target.closest('button,input,a'))return;e.preventDefault();toggle(keyOf(ch));};});
  /* 排入類：跳到日曆 */
  all('[data-jq],[data-jg]',function(b){b.onclick=function(e){e.stopPropagation();jumpLand(b.dataset.jq||b.dataset.jg);};});
  all('[data-jall]',function(b){b.onclick=function(e){e.stopPropagation();jumpCard(b.dataset.jall,'landall');};});
  all('[data-jnr]',function(b){b.onclick=function(e){e.stopPropagation();jumpCard(b.dataset.jnr,'nr');};});
  /* 修正類：當場做 */
  all('[data-ee]',function(b){b.onclick=function(e){e.stopPropagation();var t=(FULL.t||[])[+b.dataset.ee]; if(t)openEndPop(t,b);};});
  all('[data-rs]',function(b){b.onclick=function(e){e.stopPropagation();FLOW.resch=+b.dataset.rs;rerenderDash();};});
  all('[data-rsx]',function(b){b.onclick=function(e){e.stopPropagation();FLOW.resch=null;rerenderDash();};});
  all('[data-rsd]',function(i){i.onclick=function(e){e.stopPropagation();};});
  all('[data-rsok]',function(b){b.onclick=function(e){e.stopPropagation();var idx=+b.dataset.rsok,inp=root.querySelector('[data-rsd="'+idx+'"]');
    var t=(FULL.t||[])[idx]; FLOW.resch=null; if(inp&&inp.value&&reschedule(t,inp.value))refresh(); else rerenderDash();};});
  all('[data-uq]',function(b){b.onclick=function(e){e.stopPropagation();var t=(FULL.t||[])[+b.dataset.uq]; if(t&&unland(t))refresh();};});
  all('[data-opt]',function(b){b.onclick=function(e){e.stopPropagation();OPTIN[b.dataset.opt]=1;rerenderDash();};});
  all('[data-gs]',function(b){b.onclick=function(e){e.stopPropagation();var x=nodeByKeyG(b.dataset.gs); if(!x||!x.node.gap)return; if(skipStep(x.inst,x.node.tp))refresh();};});
  all('[data-gu]',function(b){b.onclick=function(e){e.stopPropagation();var t=(FULL.t||[])[+b.dataset.gu]; if(!isSkipRow(t))return;
    if(t._row&&!confirm('取消略過：儲存時會清空試算表第 '+t._row+' 列（'+t.n+'）。\n這一步會回到「待補排」。確定嗎？'))return; if(unskip(t))refresh();};});
}
function goFlow(){ closeEndPop(); if(window.setView)window.setView('flow'); else renderFlow(); }
function openPredIfOff(){
  if(FLOW.pred)return; FLOW.pred=true; save();
  var g=document.getElementById('gPred'); if(g)g.checked=true;
  FLOW.notice='已為你打開流程推測，才看得到推測節點。'; FLOW.noticeUntil=Date.now()+8000;
}
/* 單步排入（推測／待補排）：跳到那一天的「排入」分頁，那一列閃黃底，月曆上的目標節點加框 */
function jumpLand(nk){
  var x=nodeByKeyG(nk); if(!x)return;
  var n=x.node, day=n.pred?n.s:TD();
  FLOW.back={y:window.scrollY||0};
  FLOW.mon=day.slice(0,7); FLOW.day=day; FLOW.pick=null; FLOW.dtab='land'; FLOW.resch=null;
  FLOW.open=x.inst.key; FLOW.openIn='jump';
  FLOW.tgt={key:x.inst.key,day:n.pred?day:null,nodes:n.pred?[nk]:[],row:nk};
  FLOW.flashUntil=Date.now()+2600; FLOW.flashSel={row:nk};
  if(n.pred)openPredIfOff();
  goFlow();
  setTimeout(function(){var r=document.getElementById('jumpRow'); if(r&&r.scrollIntoView)r.scrollIntoView({block:'center',behavior:reduceMotion()?'auto':'smooth'});},40);
}
/* 剩下的全部排入／開新一輪：跳到日曆，月曆下方打開流程卡，按鈕閃黃底 */
function jumpCard(key,btn){
  var inst=instByKey(key); if(!inst)return;
  var preds=inst.ch.nodes.filter(function(n){return n.pred;}), day=(btn==='landall'&&preds.length)?preds[0].s:TD();
  FLOW.back={y:window.scrollY||0};
  FLOW.mon=day.slice(0,7); FLOW.day=day; FLOW.pick=null; FLOW.dtab='firm'; FLOW.resch=null;
  FLOW.open=key; FLOW.openIn='cal';
  FLOW.tgt={key:key,day:null,nodes:btn==='landall'?preds.map(function(n){return n.key;}):[],row:null};
  FLOW.flashUntil=Date.now()+2600; FLOW.flashSel={btn:btn,key:key};
  if(btn==='landall'&&preds.length)openPredIfOff();
  goFlow();
  setTimeout(function(){var cc=document.getElementById('calCard'); var b=cc&&cc.querySelector(btn==='landall'?'[data-landall]':'[data-nr]');
    var el=b||cc; if(el&&el.scrollIntoView)el.scrollIntoView({block:'center',behavior:reduceMotion()?'auto':'smooth'});},40);
}
window.FLOWDASH={html:dashHTML,wire:dashWire,reset:dashReset};

/* ---------------- 推測開關（日曆與甘特圖共用） ---------------- */
function setPred(v){
  FLOW.pred=!!v; save();
  var g=document.getElementById('gPred'); if(g)g.checked=FLOW.pred;
  if(VIEW_IS_FLOW())renderFlow();
  try{if(typeof LAYOUT!=='undefined'&&LAYOUT)applyFilters();}catch(e){}
}
(function(){
  var rb=document.getElementById('rangeBar'); if(!rb||document.getElementById('gPred'))return;
  var lab=document.createElement('label'); lab.style.cssText='margin-left:auto;display:inline-flex;align-items:center;gap:5px;font-size:12.5px;color:var(--text2);cursor:pointer';
  lab.innerHTML='<input type="checkbox" id="gPred"'+(FLOW.pred?' checked':'')+'>流程推測（虛線）';
  rb.appendChild(lab);
  document.getElementById('gPred').onchange=function(){setPred(this.checked);};
})();

/* ---------------- 甘特圖：疊推測節點 ---------------- */
function ganttPred(){
  var content=document.getElementById('content'); if(!content)return;
  content.querySelectorAll('.predbar').forEach(function(e){e.remove();});
  if(!FLOW.pred||typeof LAYOUT==='undefined'||!LAYOUT)return;
  var byProj={}; predSpans().forEach(function(s){(byProj[s.proj]=byProj[s.proj]||[]).push(s);});
  content.querySelectorAll('.row.proj').forEach(function(row){
    var nm=row.querySelector('.pname'); if(!nm)return;
    var list=byProj[nm.getAttribute('title')||nm.textContent]; if(!list||!list.length)return;
    var cell=row.querySelector('.cell'); if(!cell)return;
    list.forEach(function(s){ if(dv(s.s)<LAYOUT.minD||dv(s.s)>LAYOUT.maxD)return;
      var d=document.createElement('div'); d.className='bar predbar';
      d.style.cssText='left:'+LAYOUT.X(s.s)+'px;width:'+LAYOUT.W(s.s,s.e)+'px;background:transparent;border:1px dashed '+(s.wait?'#776395':'#487f80')+';opacity:.85;pointer-events:none;';
      cell.appendChild(d); });
    var n=document.createElement('div'); n.className='cnt predbar';
    n.style.cssText='position:absolute;right:4px;top:50%;transform:translateY(-50%);font-size:10.5px;color:var(--muted);pointer-events:none;';
    n.textContent='推測 +'+list.length; cell.appendChild(n);
  });
}
if(typeof window.draw==='function'){var _d=window.draw;window.draw=function(){var r=_d.apply(null,arguments);try{ganttPred();}catch(e){}return r;};try{draw=window.draw;}catch(e){}}

window.V17F={dashRowHTML:dashRowHTML, instByKey:instByKey, refresh:refresh, dashWire:dashWire, nodeByKeyG:nodeByKeyG, skipStep:skipStep, tplHrs:tplHrs, canNewRound:canNewRound, stepsForInst:stepsForInst, setEnd:setEnd, closeInst:closeInst, instances:instances, rankOf:rankOf};
window.V16F={FLOW:FLOW, rankOf:rankOf, instances:instances};
/* 另存新專案後「要現在開始嗎」：排入第一步 */
function startRule(name,day){
  var r=eventRules().filter(function(y){return y.name===name;})[0], tp=r&&firstStep(r); if(!tp)return;
  var nm=(window.V9&&window.V9.defName)?window.V9.defName(r.name,day):r.name+'（'+day+'）';
  withPastChoice({day:day,name:tp.no+'. '+tp.name,proj:nm,e:spanOf(tp,day).e},function(mode){
    var k=launchEvent(r,day,mode,nm); if(!k)return;
    FLOW.open=k;FLOW.openIn='cal';FLOW.resch=null;FLOW.mon=day.slice(0,7);refresh();
    if(window.V19)window.V19.toast('已排入「'+nm+'」第一步，記得按【儲存】',5000);});
}
window.FLOWAPI={startRule:startRule,dayPanel:function(day,tab){FLOW.day=day;FLOW.dtab=tab||'land';FLOW.pick=null;FLOW.resch=null;return dayPanel(day);}, wire:wire, FLOW:FLOW, spanOf:spanOf, landNode:landNode, stepMap:stepMap, tplOf:tplOf, tplHrs:tplHrs, kindOf:kindOf, waitOf:waitOf, isWaitKind:isWaitKind, applyPast:applyPast, refresh:refresh, instances:instances, baseName:baseName, renderFlow:renderFlow};
})();
