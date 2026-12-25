/* gantt-drag.js——甘特圖拖曳改日期與復原 */
/* ================================================================
   v7：甘特圖拖曳改日期（依 2026-09-17 grill 共識）
   - 子任務長條：拖中間＝平移（結束日依原本工作天數重算，與流程卡「改期」同一套）；拖左端＝改開始日；拖右端＝改預計完成日
   - 專案列長條：拖中間＝整案平移，未完成的子任務各自挪相同工作天數，已完成不動；左右端不能拖
   - 移動 4 像素以上才算拖曳（點專案列展開、雙擊編輯照常）；拖曳中顯示日期提示＋週末假日底紋；落在週末假日只標 ⚠
   - 全部可拖（推測虛線除外）；【結案】列不能拖到今天之後；Excel 只填一個日期的列，平移只改原本那一格
   - 已完成的列放開時跳確認（預設停在「取消」）：有完成日＝三個按鈕，沒完成日＝兩個按鈕；列出 G／H／Q 欄前後值
   - 放開後右下角「復原」8 秒、Ctrl+Z 撤回最近一次拖曳；未儲存的變更在長條上標點
   ================================================================ */
(function(){
'use strict';
if(window.__V7G_INIT__)return; window.__V7G_INIT__=true;
var C=window.CAL; if(!C)return;
var CLOSE=C.CLOSE_STEP, DRAG=null, UNDO=null, SUPPRESS=false, TOAST_TM=null;

/* ---------------- 小工具 ---------------- */
function TD(){return C.today();}
function dv(s){return C.dnum(s);}
function ad(s,n){return C.addD(s,n);}
function esc(s){return C.esc(s);}
function md(s){var d=new Date(dv(s));return (d.getMonth()+1)+'/'+d.getDate();}
function wdn(s){return ['日','一','二','三','四','五','六'][new Date(dv(s)).getDay()];}
function dayTxt(s){return s?md(s)+'（'+wdn(s)+'）':'（空白）';}
function offTxt(s){if(!s)return '';var h=C.holName(s);if(h)return ' ⚠'+h;return C.isOff(s)?' ⚠週末':'';}
function wdShift(from,to){ if(dv(to)===dv(from))return 0; return dv(to)>dv(from)?C.wdCount(ad(from,1),to):-C.wdCount(to,ad(from,-1)); }
function moveKeep(s,e,newS){   /* 與流程卡「改期」相同 */
  var n=C.wdCount(s,e), newE=n>=1?C.wdAdd(newS,n-1):ad(newS,Math.max(0,Math.round((dv(e)-dv(s))/86400000)));
  if(n>=1&&C.isOff(newS))newE=C.wdAdd(newS,n);
  return newE;
}
function snap(t){return {s:t.s,e:t.e,sFill:!!t.sFill,eFill:!!t.eFill,sBad:t.sBad||null,eBad:t.eBad||null,nd:!!t.nd,fin:t.fin||null,finBad:t.finBad||null};}
function put(t,o){t.s=o.s;t.e=o.e;t.sFill=o.sFill;t.eFill=o.eFill;t.sBad=o.sBad;t.eBad=o.eBad;t.nd=o.nd;t.fin=o.fin;t.finBad=o.finBad;}
function same(a,b){return JSON.stringify(a)===JSON.stringify(b);}
function ganttVisible(){var sc=document.getElementById('scroll');return !!(sc&&sc.style.display!=='none'&&sc.offsetParent!==null);}
function modalOpen(){return !!(document.getElementById('dgMask')||document.getElementById('gdDlg')||document.getElementById('pastDlg')||document.getElementById('endPop')||document.querySelector('.v9-back'));}
function cellVal(t,k){ if(k==='s')return t.sFill?'':(t.s||''); if(k==='e')return t.eFill?'':(t.e||''); return t.fin||''; }
function colOf(k){ try{var M=APP.parsed.main;var i=M.colIdx[k];return i>=0?C.colLetter(M.c0+i):null;}catch(e){return null;} }
function refreshNow(){ if(window.refreshAll)window.refreshAll(); }

/* ---------------- 樣式 ---------------- */
(function(){
  var hint=document.createElement('div'); hint.id='gdHint'; document.body.appendChild(hint);
  var sub=document.querySelector('.wrap > .sub');
  if(sub)sub.textContent='依專案名稱排序分組 · 點專案列展開子任務 · 拖曳長條改日期（放開後可按「復原」或 Ctrl+Z）· 雙擊子任務長條編輯 · 可搜尋與依狀態篩選';
})();

/* ---------------- 繪圖後掛上拖曳（並保留展開狀態） ---------------- */
function openNames(){
  var c=document.getElementById('content'), out=[]; if(!c)return out;
  c.querySelectorAll('.subwrap').forEach(function(w){ if(w.style.display==='none')return;
    var row=c.querySelector('.row.proj[data-pi="'+w.dataset.for+'"] .pname'); if(row)out.push(row.getAttribute('title')||row.textContent); });
  return out;
}
function reopen(names){
  if(!names.length)return; var c=document.getElementById('content'); if(!c)return;
  c.querySelectorAll('.row.proj').forEach(function(row){
    var nm=row.querySelector('.pname'); if(!nm||names.indexOf(nm.getAttribute('title')||nm.textContent)<0)return;
    var w=c.querySelector('.subwrap[data-for="'+row.dataset.pi+'"]'); if(w)w.style.display='block';
    var ch=row.querySelector('.chev'); if(ch)ch.classList.add('open');
  });
}
function groupsOf(all){
  var g={},order=[];
  (all||[]).forEach(function(t){if(!g[t.p]){g[t.p]=[];order.push(t.p);}g[t.p].push(t);});
  ganttSortOrder(order,g);
  return {g:g,order:order};
}
function addDot(bar,cls){
  var cell=bar.parentNode; if(!cell)return;
  var d=document.createElement('i'); d.className='gd-dot '+cls;
  d.style.left=(parseFloat(bar.style.left)+parseFloat(bar.style.width)-4)+'px';
  d.title=cls==='new'?'本次新增，尚未儲存':'有未儲存的變更';
  cell.appendChild(d);
}
function enhance(all){
  if(typeof LAYOUT==='undefined'||!LAYOUT)return;
  var content=document.getElementById('content'); if(!content)return;
  var G=groupsOf(all);
  content.querySelectorAll('.row.proj').forEach(function(row){
    var ts=G.g[G.order[+row.dataset.pi]]||[], bar=row.querySelector('.bar:not(.nd):not(.predbar)'); if(!bar)return;
    var movable=ts.filter(function(t){return t.s&&t.e&&t.st!=='已完成';});
    if(!movable.length){bar.title='這個案子沒有未完成、有日期的子任務可以平移';return;}
    bar.classList.add('gd-able');
    bar.title='拖曳＝整案平移（未完成的 '+movable.length+' 筆一起挪相同工作天數，已完成不動）';
    bar.addEventListener('pointerdown',function(ev){down(ev,bar,'proj',{tasks:ts,movable:movable,row:row});});
  });
  content.querySelectorAll('.subwrap').forEach(function(wrap){
    var ts=G.g[G.order[+wrap.dataset.for]]||[];
    wrap.querySelectorAll('.sub-row').forEach(function(r,j){
      var t=ts[j], bar=r.querySelector('.bar'); if(!t||!bar||bar.classList.contains('nd'))return;
      bar.__task=t; bar.classList.add('gd-able');
      bar.title='拖中間＝平移（依工作天重算結束日）；拖左右端＝改開始日／預計完成日；雙擊編輯'+(t.st==='已完成'?'（已完成：放開後會先詢問）':'');
      bar.addEventListener('pointermove',function(ev){ if(DRAG)return; bar.classList.toggle('gd-edge',zoneOf(bar,ev.clientX)!=='m'); });
      bar.addEventListener('pointerdown',function(ev){down(ev,bar,'sub',{t:t});});
      if(!t._row)addDot(bar,'new'); else if(C.isModified(t))addDot(bar,'mod');
    });
  });
}
var _draw=window.draw;
window.draw=function(all){
  var names=openNames();
  var r=_draw.apply(null,arguments);
  try{ reopen(names); enhance(all); }catch(e){ console.error(e); }
  return r;
};
try{draw=window.draw;}catch(e){}

/* ---------------- 拖曳 ---------------- */
function zoneOf(bar,x){ var r=bar.getBoundingClientRect(), w=r.width, edge=Math.min(7,Math.max(3,w/3)), p=x-r.left; return p<=edge?'l':(p>=w-edge?'r':'m'); }
function down(ev,bar,kind,pl){
  if(ev.button!==0||DRAG)return;
  var sc=document.getElementById('scroll');
  DRAG={kind:kind,bar:bar,pl:pl,zone:kind==='sub'?zoneOf(bar,ev.clientX):'m',x0:ev.clientX,sl0:sc?sc.scrollLeft:0,started:false,delta:null,res:null};
  if(kind==='sub')DRAG.orig={s:pl.t.s,e:pl.t.e};
  else{
    DRAG.anchor=pl.movable.map(function(t){return t.s;}).sort()[0];
    DRAG.bars=[]; var content=document.getElementById('content');
    content.querySelectorAll('.sub-row .bar').forEach(function(b){ if(b.__task&&pl.movable.indexOf(b.__task)>=0)DRAG.bars.push(b); });
  }
  window.addEventListener('pointermove',move,true);
  window.addEventListener('pointerup',up,true);
  window.addEventListener('pointercancel',cancel,true);
}
function unlisten(){window.removeEventListener('pointermove',move,true);window.removeEventListener('pointerup',up,true);window.removeEventListener('pointercancel',cancel,true);}
function start(){
  var d=DRAG; d.started=true;
  document.body.classList.add(d.zone==='m'?'gd-dragging':'gd-resizing');
  var tt=document.getElementById('tt'); if(tt)tt.style.display='none';
  d.bar.classList.add('gd-live');
  if(d.kind==='sub')d.saved={left:d.bar.style.left,width:d.bar.style.width};
  else{ d.saved={left:d.bar.style.left,width:d.bar.style.width}; d.subSaved=d.bars.map(function(b){return {left:b.style.left,width:b.style.width};}); }
  offLayer(true);
}
function offLayer(on){
  var content=document.getElementById('content'); if(!content)return;
  content.querySelectorAll('.gd-off').forEach(function(e){e.remove();});
  if(!on||!LAYOUT)return;
  var m=content._meta||{}, lw=m.LABW||210, frag=document.createDocumentFragment();
  for(var i=0;i<LAYOUT.nDays;i++){
    var ds=C.ymdOf(new Date(LAYOUT.minD+i*86400000)); if(!C.isOff(ds))continue;
    var el=document.createElement('div'); el.className='gd-off'+(C.holName(ds)?' h':''); el.style.left=(lw+i*PPD)+'px'; el.style.width=PPD+'px'; frag.appendChild(el);
  }
  content.insertBefore(frag,content.firstChild);
}
function hint(ev,html){
  var h=document.getElementById('gdHint'); if(!h)return;
  if(html!=null)h.innerHTML=html;
  h.style.display='block';
  var w=h.offsetWidth||200, x=Math.min(ev.clientX+14,window.innerWidth-w-8), y=ev.clientY+18;
  if(y+34>window.innerHeight)y=ev.clientY-40;
  h.style.left=Math.max(8,x)+'px'; h.style.top=y+'px';
}
function hideHint(){var h=document.getElementById('gdHint');if(h)h.style.display='none';}
function warnSpan(s){return s?'<span class="w">'+esc(s)+'</span>':'';}
function move(ev){
  var d=DRAG; if(!d)return;
  var sc=document.getElementById('scroll'), dx=ev.clientX-d.x0+((sc?sc.scrollLeft:0)-d.sl0);
  if(!d.started){ if(Math.abs(ev.clientX-d.x0)<4)return; start(); }
  ev.preventDefault();
  /* 靠近左右邊緣時自動捲動 */
  if(sc){var r=sc.getBoundingClientRect(); if(ev.clientX>r.right-28)sc.scrollLeft+=PPD; else if(ev.clientX<r.left+(document.getElementById('content')._meta||{}).LABW+28)sc.scrollLeft-=PPD;}
  var delta=Math.round(dx/PPD);
  if(delta!==d.delta){ d.delta=delta; d.html=(d.kind==='sub'?previewSub(delta):previewProj(delta)); }
  hint(ev,d.html);
}
function previewSub(delta){
  var d=DRAG, t=d.pl.t, o=d.orig, s=o.s, e=o.e, fill=!!(t.sFill||t.eFill), note='';
  if(d.zone==='m'){ s=ad(o.s,delta); e=fill?s:moveKeep(o.s,o.e,s); }
  else if(d.zone==='l'){ s=ad(o.s,delta); if(dv(s)>dv(o.e))s=o.e; }
  else { e=ad(o.e,delta); if(dv(e)<dv(o.s))e=o.s; }
  if(t.stp===CLOSE){ var td=TD(); if(dv(e)>dv(td)){ if(d.zone==='m'){ e=td; s=dv(s)>dv(td)?td:s; } else { e=td; } if(dv(s)>dv(e))s=e; note='結案日不能在今天之後'; } }
  d.res={s:s,e:e};
  d.bar.style.left=LAYOUT.X(s)+'px'; d.bar.style.width=LAYOUT.W(s,e)+'px';
  var h;
  if(d.zone==='m')h='開始 '+dayTxt(s)+warnSpan(offTxt(s))+'　→　預計完成 '+dayTxt(e)+warnSpan(offTxt(e))+(fill?'':'（'+C.wdCount(s,e)+' 個工作天）');
  else if(d.zone==='l')h='開始日 '+dayTxt(o.s)+' → '+dayTxt(s)+warnSpan(offTxt(s));
  else h='預計完成日 '+dayTxt(o.e)+' → '+dayTxt(e)+warnSpan(offTxt(e));
  if(note)h+='　'+warnSpan(note);
  if(t.st==='已完成')h+='　<span class="w">已完成，放開後會先詢問</span>';
  return h;
}
function previewProj(delta){
  var d=DRAG, pl=d.pl, target=ad(d.anchor,delta), k=wdShift(d.anchor,target), plan=[];
  pl.movable.forEach(function(t){ var ns=k?C.wdAdd(t.s,k):t.s, ne=k?((t.sFill||t.eFill)?ns:moveKeep(t.s,t.e,ns)):t.e; plan.push({t:t,s:ns,e:ne}); });
  d.k=k; d.plan=plan;
  var ss=[],ee=[];
  pl.tasks.forEach(function(t){ if(!t.s||!t.e)return; var p=null; plan.forEach(function(x){if(x.t===t)p=x;}); ss.push(p?p.s:t.s); ee.push(p?p.e:t.e); });
  if(ss.length){ var s0=ss.sort()[0], e0=ee.sort().slice(-1)[0]; d.bar.style.left=LAYOUT.X(s0)+'px'; d.bar.style.width=LAYOUT.W(s0,e0)+'px'; }
  d.bars.forEach(function(b){ plan.forEach(function(x){ if(x.t===b.__task){ b.style.left=LAYOUT.X(x.s)+'px'; b.style.width=LAYOUT.W(x.s,x.e)+'px'; } }); });
  if(!k)return '整案不動（這一段沒有跨過工作天）';
  var offs=plan.filter(function(x){return C.isOff(x.s)||C.isOff(x.e);}).length;
  return '整案'+(k>0?'往後 ':'往前 ')+Math.abs(k)+' 個工作天　未完成 '+plan.length+' 筆一起挪，已完成不動'+(offs?'　'+warnSpan('⚠ 有 '+offs+' 筆落在週末／假日'):'');
}
function restoreVisual(d){
  if(!d||!d.saved)return;
  d.bar.style.left=d.saved.left; d.bar.style.width=d.saved.width;
  if(d.subSaved)d.bars.forEach(function(b,i){b.style.left=d.subSaved[i].left;b.style.width=d.subSaved[i].width;});
}
function endVisual(d){
  document.body.classList.remove('gd-dragging','gd-resizing');
  if(d&&d.bar)d.bar.classList.remove('gd-live');
  hideHint(); offLayer(false);
}
function cancel(){ var d=DRAG; unlisten(); DRAG=null; if(d&&d.started){restoreVisual(d);endVisual(d);} }
function up(ev){
  var d=DRAG; unlisten(); DRAG=null; if(!d||!d.started)return;
  SUPPRESS=true; setTimeout(function(){SUPPRESS=false;},0);
  endVisual(d);
  if(d.kind==='sub')commitSub(d); else commitProj(d);
}
document.addEventListener('click',function(e){ if(SUPPRESS){e.stopPropagation();e.preventDefault();SUPPRESS=false;} },true);

/* ---------------- 套用 ---------------- */
function commitSub(d){
  var t=d.pl.t, r=d.res;
  if(!r||(r.s===d.orig.s&&r.e===d.orig.e)){restoreVisual(d);return;}
  if(t.st==='已完成'){ askDone(t,d,function(choice){ if(choice==='cancel'){restoreVisual(d);return;} applySub(t,d,choice==='fin'); }); return; }
  applySub(t,d,false);
}
function newFinOf(t,d){
  if(!t.fin)return null;
  if(d.zone==='r')return d.res.e;
  if(d.zone==='m'){ if(t.fin===d.orig.e)return d.res.e; var k=wdShift(d.orig.s,d.res.s); return k?C.wdAdd(t.fin,k):t.fin; }
  return t.fin;
}
function writeDates(t,d,withFin){
  var r=d.res, fill=!!(t.sFill||t.eFill), nf=withFin?newFinOf(t,d):null;
  if(d.zone==='m'&&fill){ t.s=r.s; t.e=r.s; }                  /* 只填一個日期的列：平移只改原本那一格 */
  else { t.s=r.s; t.e=r.e; t.sFill=false; t.eFill=false; }
  t.sBad=null; t.eBad=null; t.nd=false;
  if(withFin&&nf){ t.fin=nf; t.finBad=null; }
}
function applySub(t,d,withFin){
  var before=snap(t); writeDates(t,d,withFin); var after=snap(t);
  if(same(before,after)){restoreVisual(d);return;}
  var label=t.n+' '+(d.zone==='r'?md(before.e)+'→'+md(after.e):md(before.s)+'→'+md(after.s));
  UNDO={items:[{t:t,before:before,after:after}],label:label};
  refreshNow(); toast(label);
}
function commitProj(d){
  if(!d.k||!d.plan||!d.plan.length){restoreVisual(d);return;}
  var items=[];
  d.plan.forEach(function(x){ var t=x.t, before=snap(t); t.s=x.s; t.e=x.e; t.sBad=null; t.eBad=null; t.nd=false; items.push({t:t,before:before,after:snap(t)}); });
  var p=d.pl.tasks[0]?d.pl.tasks[0].p:'';
  var label='「'+p+'」整案'+(d.k>0?'往後 ':'往前 ')+Math.abs(d.k)+' 個工作天（'+items.length+' 筆）';
  UNDO={items:items,label:label};
  refreshNow(); toast(label);
}

/* ---------------- 已完成的列：確認視窗 ---------------- */
function askDone(t,d,cb){
  
  var old=document.getElementById('gdDlg'); if(old)old.remove();
  var three=!!t.fin&&d.zone!=='l';
  var sim=function(withFin){ var tmp={s:t.s,e:t.e,sFill:t.sFill,eFill:t.eFill,fin:t.fin}; writeDates(tmp,d,withFin); return tmp; };
  var A=sim(false), B=three?sim(true):null;
  function line(k,label,after,alt){
    var c=colOf(k), b=cellVal(t,k), a=cellVal(after,k), x=alt?cellVal(alt,k):null;
    var txt;
    if(alt&&a!==x)txt='選「只改計畫日期」：'+(a===b?'不動':dayTxt(b)+' → '+dayTxt(a))+'<br>選「完成日也一起挪」：'+(x===b?'不動':dayTxt(b)+' → '+dayTxt(x));
    else txt=(a===b?'<span class="same">不動（'+esc(dayTxt(b))+'）</span>':esc(dayTxt(b))+' → '+esc(dayTxt(a))+esc(offTxt(a)));
    return '<li><span class="c">'+(c?c+' 欄':'')+'（'+label+'）</span><span>'+txt+'</span></li>';
  }
  function bads(tmp,tag){
    var out=[], s=tmp.s, dd=tmp.fin||tmp.e;
    if(tmp.fin&&s&&dv(tmp.fin)<dv(s))out.push('完成日 '+dayTxt(tmp.fin)+' 早於開始日 '+dayTxt(s));
    if(dd&&dv(dd)>dv(TD()))out.push('✓ 日 '+dayTxt(dd)+' 在今天之後，儲存後會列入「已完成但日期還沒到」警告');
    return out.map(function(m){return '<p class="gd-bad">⚠ '+(tag?tag+'：':'')+esc(m)+'</p>';}).join('');
  }
  var el=document.createElement('div'); el.className='pdlg-back'; el.id='gdDlg';
  el.innerHTML='<div class="pdlg" role="dialog" aria-modal="true" aria-labelledby="gdT" aria-describedby="gdB">'
    +'<div class="pd-h"><div class="pd-t" id="gdT">這筆已完成，確定改日期嗎？</div><div class="pd-s">'+esc(t.n)+'<br>'+esc(t.p)+(t._row?'（Excel 第 '+t._row+' 列）':'（本次新增）')+'</div></div>'
    +'<div class="pd-b" id="gdB"><ul class="gd-cells">'
    +line('s','開始日',A,B)+line('e','預計完成日',A,B)
    +(t.fin||d.zone!=='l'?line('fin','完成日',A,B):'')
    +'</ul>'
    +(three?bads(A,'只改計畫日期')+bads(B,'完成日也一起挪'):bads(A,''))
    +(!t.fin?'<p class="gd-opt">這筆沒填完成日，✓ 會跟著預計完成日走。</p>':(d.zone==='l'?'<p class="gd-opt">拉左端只改開始日，完成日不動。</p>':''))
    +'<p class="gd-opt">日曆上的 ✓ 只看試算表原值，儲存後才會移動。</p></div>'
    +'<div class="pd-f"><button type="button" data-gd="cancel">取消</button><span class="sp"></span>'
    +(three?'<button type="button" data-gd="plan">只改計畫日期，完成日不動</button><button type="button" data-gd="fin">完成日也一起挪</button>'
      :'<button type="button" data-gd="plan">確定</button>')
    +'</div></div>';
  var prev=document.activeElement;
  document.body.appendChild(el);
  var btns=[].slice.call(el.querySelectorAll('button[data-gd]'));
  function pick(c){ el.remove(); try{if(prev&&prev.focus)prev.focus();}catch(e){} cb(c); }
  btns.forEach(function(b){b.onclick=function(ev){ev.stopPropagation();pick(b.dataset.gd);};});
  el.onmousedown=function(ev){if(ev.target===el)pick('cancel');};
  el.onkeydown=function(ev){
    if(ev.key==='Escape'){ev.preventDefault();pick('cancel');return;}
    if(ev.key==='Tab'){var i=btns.indexOf(document.activeElement),n=btns.length;ev.preventDefault();btns[((i<0?0:i)+(ev.shiftKey?-1:1)+n)%n].focus();}
  };
  setTimeout(function(){try{btns[0].focus();}catch(e){}},0);   /* 預設停在「取消」 */
}

/* ---------------- 復原 ---------------- */
function toast(label){
  var old=document.getElementById('gdToast'); if(old)old.remove(); clearTimeout(TOAST_TM);
  var el=document.createElement('div'); el.id='gdToast'; el.setAttribute('role','status');
  el.innerHTML='<span>'+esc(label)+'</span>'+(UNDO?'<button type="button" id="gdUndo">復原</button>':'');
  document.body.appendChild(el);
  var b=el.querySelector('#gdUndo'); if(b)b.onclick=function(){doUndo();};
  TOAST_TM=setTimeout(function(){var e=document.getElementById('gdToast');if(e)e.remove();},8000);
}
function info(msg){
  var old=document.getElementById('gdToast'); if(old)old.remove(); clearTimeout(TOAST_TM);
  var el=document.createElement('div'); el.id='gdToast'; el.setAttribute('role','status'); el.innerHTML='<span>'+esc(msg)+'</span>';
  document.body.appendChild(el); TOAST_TM=setTimeout(function(){var e=document.getElementById('gdToast');if(e)e.remove();},6000);
}
function doUndo(){
  if(!UNDO)return false;
  var items=UNDO.items, lb=UNDO.label;
  var ok=items.every(function(it){return (FULL.t||[]).indexOf(it.t)>=0&&same(snap(it.t),it.after);});
  UNDO=null;
  var t=document.getElementById('gdToast'); if(t)t.remove();
  if(!ok){info('這幾筆之後又改過，無法自動復原；請雙擊長條，用「還原成 Excel 原值」。');return true;}
  items.forEach(function(it){put(it.t,it.before);});
  refreshNow(); info('已復原：'+lb);
  return true;
}
document.addEventListener('keydown',function(e){
  if(!(e.ctrlKey||e.metaKey)||e.shiftKey||e.altKey||String(e.key).toLowerCase()!=='z')return;
  var tg=e.target, tn=tg&&tg.tagName;
  if(tn==='INPUT'||tn==='TEXTAREA'||tn==='SELECT'||(tg&&tg.isContentEditable))return;
  if(!UNDO||modalOpen()||!ganttVisible())return;
  e.preventDefault(); doUndo();
});

})();
