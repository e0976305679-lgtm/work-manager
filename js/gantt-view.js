/* gantt-view.js——甘特圖：今天任務發亮、凍結位置、行加深 */
(function(){
'use strict';
if(window.__V20T__)return; window.__V20T__=true;
function p2(n){return (n<10?'0':'')+n;}
function today(){ try{ if(window.CAL&&typeof CAL.today==='function')return CAL.today(); }catch(e){} var d=new Date(); return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate()); }
function ymd(v){ return v?String(v).slice(0,10).replace(/\//g,'-'):''; }
/* 今天開始、今天到期、還沒完成 */
function isTodayOnly(t,T){ return !!t&&!t.nd&&t.st!=='已完成'&&ymd(t.s)===T&&ymd(t.e)===T; }
function taskOfBar(b){
  if(b.__task)return b.__task;
  var raw=b.getAttribute('data-tip'); if(!raw)return null;
  try{ var d=JSON.parse(raw); return d.nd?null:d; }catch(e){ return null; }
}
/* ---------- 電腦版甘特圖 ---------- */
function paintDesk(){
  var c=document.getElementById('content'); if(!c)return;
  var T=today();
  Array.prototype.forEach.call(c.querySelectorAll('.v20-tag,.v20-pdot'),function(x){x.parentNode.removeChild(x);});
  Array.prototype.forEach.call(c.querySelectorAll('.bar.v20-today'),function(b){b.classList.remove('v20-today');});
  var tdX=(typeof LAYOUT!=='undefined'&&LAYOUT)?LAYOUT.tdX:null, ppd=(typeof PPD!=='undefined')?PPD:16;
  Array.prototype.forEach.call(c.querySelectorAll('.subwrap'),function(w){
    var n=0;
    Array.prototype.forEach.call(w.querySelectorAll('.sub-row .bar'),function(b){
      if(b.classList.contains('nd')||!isTodayOnly(taskOfBar(b),T))return;
      b.classList.add('v20-today'); n++;
      var cell=b.parentNode, tag=document.createElement('span');
      tag.className='v20-tag'; tag.textContent='今天到期';
      tag.style.left=((parseFloat(b.style.left)||0)+(parseFloat(b.style.width)||ppd)+8)+'px';
      cell.appendChild(tag);
    });
    if(!n||tdX==null)return;
    var row=c.querySelector('.row.proj[data-pi="'+w.getAttribute('data-for')+'"] .cell'); if(!row)return;
    var dot=document.createElement('span'); dot.className='v20-pdot';
    dot.style.left=(tdX+ppd/2-6)+'px';
    dot.title='今天有 '+n+' 件單日任務要完成（點專案展開）';
    row.appendChild(dot);
  });
}
var _draw=window.draw;
if(typeof _draw==='function'){
  window.draw=function(){ var r=_draw.apply(this,arguments); try{paintDesk();}catch(e){console.error(e);} return r; };
  try{ draw=window.draw; }catch(e){}
}
/* ---------- 手機版甘特圖 ---------- */
function paintMobile(){
  var bars=document.querySelectorAll('#v19m .m-gt .gb[data-ti]'); if(!bars.length)return;
  var all=(typeof FULL!=='undefined'&&FULL&&FULL.t)||[], T=today();
  Array.prototype.forEach.call(bars,function(b){
    var on=isTodayOnly(all[+b.getAttribute('data-ti')],T);
    if(b.classList.contains('v20-today')!==on)b.classList.toggle('v20-today',on);
  });
}
var raf=0;
function later(){ if(!raf)raf=requestAnimationFrame(function(){ raf=0; try{paintMobile();}catch(e){} }); }
new MutationObserver(later).observe(document.documentElement,{childList:true,subtree:true});
/* 網頁開著過了午夜：換日後重新標一次 */
var lastT=today();
setInterval(function(){ var T=today(); if(T===lastT)return; lastT=T; try{paintDesk();paintMobile();}catch(e){} },60000);
})();

/* v21（第 9 批）：甘特圖——在甘特圖頁操作時位置先凍結（切到別頁再回來才重排）；滑鼠停在哪一行就加深那一行 */
(function(){
'use strict';
if(window.__V21GANTT__)return; window.__V21GANTT__=true;
var FZ={order:null,sub:{},gsort:null};
function view(){var b=document.querySelector('#dashTabs button.on[data-v]');return b?b.dataset.v:'';}
function gsort(){try{return GSORT;}catch(e){return '';}}
function reset(){FZ.order=null;FZ.sub={};}
function live(){ if(view()!=='gantt'){reset();return false;} var g=gsort(); if(FZ.gsort!==g){FZ.gsort=g;reset();} return true; }
var IDS=new WeakMap(),NID=0;
function key(t){if(!t)return null;if(t._row)return 'r'+t._row;if(!IDS.has(t))IDS.set(t,'o'+(++NID));return IDS.get(t);}
/* 專案順序 */
var origOrder=window.ganttSortOrder;
if(typeof origOrder==='function'){
  window.ganttSortOrder=function(order,groups){
    var r=origOrder.apply(this,arguments);
    if(!live())return r;
    if(!FZ.order){FZ.order=order.slice();return r;}
    var pos={}; FZ.order.forEach(function(p,i){pos[p]=i;});
    var known=order.filter(function(p){return p in pos;}).sort(function(a,b){return pos[a]-pos[b];});
    var fresh=order.filter(function(p){return !(p in pos);});
    order.length=0; known.concat(fresh).forEach(function(p){order.push(p);});
    if(fresh.length)FZ.order=FZ.order.concat(fresh);
    return order;
  };
  try{ganttSortOrder=window.ganttSortOrder;}catch(e){}
}
/* 同一專案裡子任務的順序 */
var origSub=window.sortSubTasks;
if(typeof origSub==='function'){
  window.sortSubTasks=function(list){
    var out=origSub.apply(this,arguments);
    if(!live())return out;
    var groups={},order=[];
    out.forEach(function(t){if(!groups[t.p]){groups[t.p]=[];order.push(t.p);}groups[t.p].push(t);});
    var res=[];
    order.forEach(function(p){
      var g=groups[p], fz=FZ.sub[p];
      if(!fz){FZ.sub[p]=g.map(key);g.forEach(function(t){res.push(t);});return;}
      var pos={}; fz.forEach(function(k,i){if(k)pos[k]=i;});
      var known=g.filter(function(t){var k=key(t);return k&&(k in pos);}).sort(function(a,b){return pos[key(a)]-pos[key(b)];});
      var fresh=g.filter(function(t){var k=key(t);return !k||!(k in pos);});
      known.concat(fresh).forEach(function(t){res.push(t);});
      fresh.forEach(function(t){var k=key(t);if(k)fz.push(k);});
    });
    return res;
  };
  try{sortSubTasks=window.sortSubTasks;}catch(e){}
}
/* 切到別的頁面就忘掉凍結的順序，下次回到甘特圖重新排 */
var lastV=view();
setInterval(function(){var v=view();if(v!==lastV){if(v!=='gantt'||lastV==='gantt')reset();lastV=v;}},400);

/* 滑鼠停在哪一行就加深那一行（左邊名稱格＋右邊時間軸一起） */

/* 鍵盤：長條拿到焦點時那一行也加深 */
document.addEventListener('focusin',function(e){var r=e.target.closest&&e.target.closest('#content .row.sub-row,#content .row.proj');document.querySelectorAll('#content .row.v21-hl').forEach(function(x){if(x!==r)x.classList.remove('v21-hl');});if(r)r.classList.add('v21-hl');});
})();
