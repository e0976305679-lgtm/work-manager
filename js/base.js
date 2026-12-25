/* base.js——甘特圖底層：畫圖、篩選、顯示區間、負責人上色與檔期表 */
const SNAPSHOT = {"t":[]};
const ST={'已完成':'#507459','進行中':'#487f80','逾期':'#b43e32','暫停':'#a56b17','等待中':'#776395','未開始':'#898985'};
const STORDER=['已完成','進行中','逾期','暫停','等待中','未開始'];
const DAY=86400000, PPD=16, LABW=210;
const WD=['日','一','二','三','四','五','六'];
const dn=s=>Date.parse(s+'T00:00:00');
const pad=n=>(n<10?'0':'')+n;
const fmtMD=t=>{const d=new Date(t);return (d.getMonth()+1)+'/'+d.getDate();};
function hexA(h,a){const r=parseInt(h.slice(1,3),16),g=parseInt(h.slice(3,5),16),b=parseInt(h.slice(5,7),16);return `rgba(${r},${g},${b},${a})`;}
function colorOf(st){return ST[st]||'#8a897f';}
function esc(s){return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/'/g,'&#39;').replace(/"/g,'&quot;');}
function hl(s){const q=FILTERS.q;if(!q)return esc(s);const i=String(s).toLowerCase().indexOf(q);if(i<0)return esc(s);const a=String(s);return esc(a.slice(0,i))+'<mark>'+esc(a.slice(i,i+q.length))+'</mark>'+esc(a.slice(i+q.length));}

let FULL=SNAPSHOT, LAYOUT=null;
/* v9：甘特圖排序（三個地方共用同一套，順序才會對得上）。start＝專案開始日新→舊（沒日期的放最上面）；name＝依名稱 */
let GSORT=(function(){try{return localStorage.getItem('v16GanttSort')==='start'?'start':'over';}catch(e){return 'over';}})();   /* v16：逾期優先（預設）／開始日 */
function v16TaskRank(ts){ts=ts||[];
  const ov=ts.filter(t=>t.st==='逾期'&&t.e).map(t=>t.e).sort(); if(ov.length)return {tier:0,k:ov[0]};
  const op=ts.filter(t=>t.st!=='已完成'&&t.st!=='暫停'); if(op.length){const e=op.filter(t=>t.e).map(t=>t.e).sort();return {tier:1,k:e[0]||'9999-12-31'};}
  if(ts.some(t=>t.st==='暫停'))return {tier:2,k:'9999-12-31'};
  return {tier:3,k:''};}
function projStart(ts){let m=null;(ts||[]).forEach(t=>{if(t.s&&!t.nd&&(!m||t.s<m))m=t.s;});return m;}
function ganttSortOrder(order,groups){
  const byName=(a,b)=>String(a).localeCompare(String(b),'zh-Hant',{numeric:true});
  if(GSORT!=='start'){const R=(window.V16RANK&&window.V16RANK())||{};const rk=p=>{const r=R[p],t=v16TaskRank(groups[p]);return (r&&t.tier<3)?r:t;};const K={};order.forEach(p=>{K[p]=rk(p);});order.sort((a,b)=>{const A=K[a],B=K[b];return (A.tier-B.tier)||(A.k<B.k?-1:(A.k>B.k?1:0))||byName(a,b);});return order;}
  const st={};order.forEach(p=>{st[p]=projStart(groups[p]);});
  order.sort((a,b)=>{const A=st[a],B=st[b];if(!A&&!B)return byName(a,b);if(!A)return -1;if(!B)return 1;if(A!==B)return A<B?1:-1;return byName(a,b);});
  return order;
}
window.ganttSortOrder=ganttSortOrder;
let FILTERS={statuses:null, q:''};
/* v15：顯示區間預設「前後 30 天」（今天 −30 ～ +30）；不持久化，載入新檔時回到預設 */
function pm30Range(){const n=new Date(),b=new Date(n.getFullYear(),n.getMonth(),n.getDate()),f=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());const a=new Date(b);a.setDate(a.getDate()-30);const z=new Date(b);z.setDate(z.getDate()+30);return {from:f(a),to:f(z)};}
let GRANGE=pm30Range();

function buildLayout(){
  const dated=(FULL.t||[]).filter(t=>t.s&&t.e&&t.p);
  const any=(FULL.t||[]).filter(t=>t.p&&(t.nd||(t.s&&t.e)));
  if(!any.length){LAYOUT=null;return;}
  let minD,maxD;
  if(dated.length){minD=Math.min(...dated.map(t=>dn(t.s)))-2*DAY;maxD=Math.max(...dated.map(t=>dn(t.e)))+2*DAY;}
  else{const _n=new Date();const _b=dn(_n.getFullYear()+'-'+pad(_n.getMonth()+1)+'-'+pad(_n.getDate()));minD=_b-5*DAY;maxD=_b+25*DAY;}
  /* Q10：套用顯示區間視窗（留空＝維持自動全幅） */
  if(GRANGE.from)minD=dn(GRANGE.from);
  if(GRANGE.to)maxD=dn(GRANGE.to);
  if(maxD<minD){const t=minD;minD=maxD;maxD=t;}
  const nDays=Math.round((maxD-minD)/DAY)+1;
  const chartW=nDays*PPD;
  document.documentElement.style.setProperty('--labw',LABW+'px');
  document.documentElement.style.setProperty('--chartw',chartW+'px');
  const today=new Date();const todayStr=today.getFullYear()+'-'+pad(today.getMonth()+1)+'-'+pad(today.getDate());
  let tdX=null;if(dn(todayStr)>=minD&&dn(todayStr)<=maxD)tdX=(dn(todayStr)-minD)/DAY*PPD;
  LAYOUT={minD,maxD,nDays,chartW,tdX,X:s=>(dn(s)-minD)/DAY*PPD,W:(s,e)=>Math.max(6,((dn(e)-dn(s))/DAY+1)*PPD)};
}

function buildStatusChips(){
  const present=[...new Set((FULL.t||[]).map(t=>t.st))];
  const order=STORDER.filter(s=>present.includes(s)).concat(present.filter(s=>!STORDER.includes(s)));
  if(!FILTERS.statuses)FILTERS.statuses=new Set(order);
  const box=document.getElementById('statusChips');
  box.innerHTML=order.map(s=>`<button class="chip${FILTERS.statuses.has(s)?'':' off'}" data-st="${esc(s)}"><span class="dot" style="background:${colorOf(s)}"></span>${esc(s)}</button>`).join('');
  box.querySelectorAll('.chip').forEach(c=>c.onclick=()=>{const s=c.dataset.st;if(FILTERS.statuses.has(s))FILTERS.statuses.delete(s);else FILTERS.statuses.add(s);c.classList.toggle('off');applyFilters();});
}

function matchQ(t){if(!FILTERS.q)return true;const q=FILTERS.q;return (t.n||'').toLowerCase().includes(q)||(t.p||'').toLowerCase().includes(q)||(t.o||'').toLowerCase().includes(q);}

function inRange(t){
  if(!GRANGE.from&&!GRANGE.to)return true;
  if(t.nd||!t.s||!t.e)return true;              /* 未排程一律顯示 */
  const lo=GRANGE.from?dn(GRANGE.from):-Infinity, hi=GRANGE.to?dn(GRANGE.to):Infinity;
  return dn(t.e)>=lo && dn(t.s)<=hi;            /* 只要與視窗重疊就顯示 */
}

/* v11：同一個專案的子任務一律依「步驟號 → 開始日」排（複製出來、AI 加出來的同一步會排在一起）；專案的先後順序不受影響 */
function sortSubTasks(list){
  const groups={},order=[];
  (list||[]).forEach((t,i)=>{if(!groups[t.p]){groups[t.p]=[];order.push(t.p);}groups[t.p].push({t:t,i:i});});
  const stpKey=t=>(t.stp==null||t.stp===''||isNaN(+t.stp))?9998:+t.stp;
  const out=[];
  order.forEach(p=>{groups[p].sort((a,b)=>(stpKey(a.t)-stpKey(b.t))||String(a.t.s||'9999-99-99').localeCompare(String(b.t.s||'9999-99-99'))||(a.i-b.i)).forEach(x=>out.push(x.t));});
  return out;
}
window.sortSubTasks=sortSubTasks;
/* v11：甘特圖預設不顯示「完全結案」的專案（全部子任務都已完成）；按「顯示已結案專案」才出現，重新開啟網頁會回到隱藏 */
let GSHOWCLOSED=false;
function closedProjects(all){
  const st={};
  (all||[]).forEach(t=>{if(!t.p)return;if(st[t.p]==null)st[t.p]=true;if(t.st!=='已完成')st[t.p]=false;});
  return new Set(Object.keys(st).filter(p=>st[p]));
}
function closedBtn(n){
  let b=document.getElementById('gClosed');
  if(!b){const bar=document.querySelector('.filters');const cnt=document.getElementById('filterCount');if(!bar)return;
    b=document.createElement('button');b.id='gClosed';b.type='button';
    b.onclick=()=>{GSHOWCLOSED=!GSHOWCLOSED;applyFilters();};
    if(cnt)bar.insertBefore(b,cnt);else bar.appendChild(b);}
  b.textContent=GSHOWCLOSED?('✓ 顯示已結案專案（'+n+'）'):('顯示已結案專案（'+n+'）');
  b.classList.toggle('on',GSHOWCLOSED);
  b.title=GSHOWCLOSED?'再按一次隱藏全部子任務都已完成的專案':'目前隱藏了全部子任務都已完成的專案，按一下顯示';
}
function applyFilters(){
  if(!LAYOUT){return;}
  const all=(FULL.t||[]).filter(t=>t.p&&(t.nd||(t.s&&t.e))&&!(typeof window.isSkipRow==='function'&&window.isSkipRow(t)));
  const closed=closedProjects(all);
  let vis=all.filter(t=>FILTERS.statuses.has(t.st)&&matchQ(t)&&inRange(t));
  const hidN=GSHOWCLOSED?0:new Set(vis.filter(t=>closed.has(t.p)).map(t=>t.p)).size;
  if(!GSHOWCLOSED)vis=vis.filter(t=>!closed.has(t.p));
  vis=sortSubTasks(vis);
  closedBtn(closed.size);
  document.getElementById('filterCount').textContent=`顯示 ${vis.length} / ${all.length} 筆`+(hidN?`（已隱藏 ${hidN} 個已結案專案）`:'');
  draw(vis);
}

function draw(all){
  const L=LAYOUT;const X=L.X,W=L.W,minD=L.minD,nDays=L.nDays,tdX=L.tdX;
  const content=document.getElementById('content');
  // cards (visible set)
  const done=all.filter(t=>t.st==='已完成').length, over=all.filter(t=>t.st==='逾期').length;
  const projSet=new Set(all.map(t=>t.p));
  const cards=[['專案數',projSet.size],['已完成',all.length?done+'（'+Math.round(done/all.length*100)+'%）':'0'],['逾期',over]];
  document.getElementById('cards').innerHTML=cards.map(c=>`<div class="mc"><div class="l">${c[0]}</div><div class="v">${c[1]}</div></div>`).join('');

  if(!all.length){content.innerHTML='<div class="empty">沒有符合篩選條件的任務。試著放寬狀態或清除搜尋關鍵字。</div>';return;}

  // group by project, order by earliest start
  const groups={},order=[];
  all.forEach(t=>{if(!groups[t.p]){groups[t.p]=[];order.push(t.p);}groups[t.p].push(t);});
  ganttSortOrder(order,groups);
  const pStat=ts=>{if(ts.some(t=>t.st==='逾期'))return '逾期';if(ts.every(t=>t.st==='已完成'))return '已完成';if(ts.some(t=>t.st==='進行中'))return '進行中';if(ts.some(t=>t.st==='暫停'))return '暫停';if(ts.every(t=>t.st==='已完成'||t.st==='未開始'))return '未開始';return '等待中';};

  // per-day counts (visible)
  const taskCnt=[],projCnt=[];let peak=0;
  for(let i=0;i<nDays;i++){const day=minD+i*DAY;let tc=0;const ps=new Set();all.forEach(t=>{if(dn(t.s)<=day&&day<=dn(t.e)){tc++;ps.add(t.p);}});taskCnt.push(tc);projCnt.push(ps.size);if(ps.size>peak)peak=ps.size;}

  function gridCells(){let g='';for(let i=0;i<nDays;i++){const d=new Date(minD+i*DAY);if(d.getDate()===1)g+=`<div class="gl m" style="left:${i*PPD}px"></div>`;else if(d.getDay()===1)g+=`<div class="gl" style="left:${i*PPD}px"></div>`;}if(tdX!==null)g+=`<div class="today" style="left:${tdX}px"></div>`;return g;}

  const expand=!!FILTERS.q;
  let html='';
  // axis
  let ax='';
  for(let i=0;i<nDays;i++){const d=new Date(minD+i*DAY);
    if(d.getDate()===1)ax+=`<div class="gl m" style="left:${i*PPD}px;top:0"></div><div style="position:absolute;top:3px;left:${i*PPD+4}px;font-size:12px;font-weight:600;color:var(--navy)">${d.getMonth()+1}月</div>`;
    if(d.getDay()===1)ax+=`<div class="gl" style="left:${i*PPD}px;top:20px"></div><div style="position:absolute;top:21px;left:${i*PPD+2}px;font-size:10.5px;color:var(--muted)">${fmtMD(minD+i*DAY)}</div>`;
  }
  if(tdX!==null)ax+=`<div class="today" style="left:${tdX}px"></div>`;
  html+=`<div class="row axis-row"><div class="lab" style="font-weight:600;font-size:12px;color:var(--text2)">專案 / 子任務</div><div class="cell">${ax}</div></div>`;
  // concurrency strip
  const cmax=Math.max(...projCnt,1);
  let cc='';for(let i=0;i<nDays;i++){if(projCnt[i]===0)continue;const h=5+projCnt[i]/cmax*30;cc+=`<div style="position:absolute;bottom:2px;left:${i*PPD}px;width:${PPD-1}px;height:${h}px;background:${hexA('#487f80',0.3+projCnt[i]/cmax*0.55)};border-radius:2px 2px 0 0"></div>`;}
  const pk=projCnt.indexOf(peak);if(peak>0)cc+=`<div style="position:absolute;top:0;left:${pk*PPD-4}px;font-size:10.5px;color:var(--ink);font-weight:600">峰值${peak}</div>`;
  if(tdX!==null)cc+=`<div class="today" style="left:${tdX}px;opacity:.5"></div>`;
  html+=`<div class="row" style="height:44px"><div class="lab" style="font-size:11.5px;color:var(--text2)">同時進行專案數</div><div class="cell">${cc}</div></div>`;
  // rows
  order.forEach((p,pi)=>{
    const ts=groups[p];
    const dts=ts.filter(t=>t.s&&t.e);
    const s=dts.length?dts.map(t=>t.s).sort()[0]:null;
    const e=dts.length?dts.map(t=>t.e).sort().slice(-1)[0]:null;
    const ps=pStat(ts);const c=colorOf(ps);const avg=Math.round(ts.reduce((a,t)=>a+(+t.g||0),0)/ts.length);const dnc=ts.filter(t=>t.st==='已完成').length;
    let pbar,cntLeft;
    if(s&&e){const x=X(s),w=W(s,e);pbar=`<div class="bar" style="left:${x}px;width:${w}px;background:${hexA(c,0.16)};border:1px solid ${c}"><div class="fill" style="width:${avg}%;background:${c}"></div></div>`;cntLeft=x+w+5;}
    else{pbar=`<div class="bar nd" style="left:0px">未排程</div>`;cntLeft=76;}
    html+=`<div class="row proj" data-pi="${pi}"><div class="lab"><span class="chev${expand?' open':''}" data-pi="${pi}">▶</span><span class="pname" title="${esc(p)}">${hl(p)}</span></div>`+
      `<div class="cell">${gridCells()}${pbar}<div class="cnt" style="position:absolute;left:${cntLeft}px;top:50%;transform:translateY(-50%)">${dnc}/${ts.length}</div></div></div>`;
    let sub='';
    ts.forEach(t=>{const tc=colorOf(t.st);const dated=!!(t.s&&t.e);
      const tip=esc(JSON.stringify({p:t.p,n:t.n,o:t.o||'',s:t.s||'',e:t.e||'',g:t.g,st:t.st,nd:dated?0:1}));
      const sbar=dated
        ?`<div class="bar" data-tip='${tip}' style="left:${X(t.s)}px;width:${W(t.s,t.e)}px;background:${hexA(tc,0.22)};border:1px solid ${tc}"><div class="fill" style="width:${(+t.g||0)}%;background:${tc}"></div></div>`
        :`<div class="bar nd" data-tip='${tip}' style="left:0px">未排程（待補日期）</div>`;
      sub+=`<div class="row sub-row"><div class="lab" style="padding-left:24px"><span class="pname" title="${esc(t.n)}">${hl(t.n)}</span></div><div class="cell">${gridCells()}${sbar}</div></div>`;});
    html+=`<div class="subwrap" data-for="${pi}" style="display:${expand?'block':'none'}">${sub}</div>`;
  });
  html+=`<div id="cross"></div><div id="crossbadge"></div>`;
  content.innerHTML=html;
  content._meta={minD,nDays,LABW,taskCnt,projCnt};
  wireEvents();
}

function wireEvents(){
  const content=document.getElementById('content');
  content.querySelectorAll('.row.proj').forEach(row=>{
    row.onclick=()=>{const pi=row.dataset.pi;const sub=content.querySelector(`.subwrap[data-for="${pi}"]`);const chev=row.querySelector('.chev');const open=sub.style.display!=='none';sub.style.display=open?'none':'block';chev.classList.toggle('open',!open);};
  });
  const tt=document.getElementById('tt');
  content.querySelectorAll('.bar[data-tip]').forEach(b=>{
    b.onmouseenter=()=>{const d=JSON.parse(b.dataset.tip.replace(/&#39;/g,"'").replace(/&quot;/g,'"').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&amp;/g,'&'));tt.innerHTML=`<div style="font-weight:600;margin-bottom:3px">${esc(d.n)}</div><div style="color:var(--text2)">${esc(d.p)}</div><div style="margin-top:4px"><span style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${colorOf(d.st)};margin-right:5px"></span>${d.st} · ${d.g}% · ${esc(d.o)}</div><div style="color:var(--muted);margin-top:2px">${d.s&&d.e?esc(d.s)+' → '+esc(d.e):'未排程（待補日期，雙擊可設定）'}</div>`;tt.style.display='block';};
    b.onmousemove=e=>{tt.style.left=Math.min(e.clientX+14,window.innerWidth-290)+'px';tt.style.top=(e.clientY+14)+'px';};
    b.onmouseleave=()=>{tt.style.display='none';};
  });
  const cross=document.getElementById('cross'),badge=document.getElementById('crossbadge'),m=content._meta;
  content.onmousemove=e=>{
    const rect=content.getBoundingClientRect();
    const x=e.clientX-rect.left+content.parentElement.scrollLeft;
    if(x<m.LABW){cross.style.display='none';badge.style.display='none';return;}
    let idx=Math.floor((x-m.LABW)/PPD);if(idx<0)idx=0;if(idx>=m.nDays)idx=m.nDays-1;
    const lineX=m.LABW+idx*PPD+PPD/2;
    const d=new Date(m.minD+idx*DAY);
    cross.style.left=lineX+'px';cross.style.display='block';
    const tc=m.taskCnt[idx],pc=m.projCnt[idx];
    const info=tc===0?'無進行中任務':`${tc} 件任務 · ${pc} 個專案`;
    badge.innerHTML=`${d.getFullYear()}/${d.getMonth()+1}/${d.getDate()}（${WD[d.getDay()]}）· ${info}`;
    badge.style.top='4px';badge.style.display='block';
    const maxR=m.LABW+m.nDays*PPD, half=(badge.offsetWidth||120)/2;
    let bl=lineX;if(bl-half<2)bl=half+2;if(bl+half>maxR)bl=maxR-half;
    badge.style.left=bl+'px';
  };
  content.onmouseleave=()=>{cross.style.display='none';badge.style.display='none';};
}

function renderDropPrompt(){document.getElementById('err').style.display='none';document.getElementById('cards').innerHTML='';const fc=document.getElementById('filterCount');if(fc)fc.textContent='';const sc=document.getElementById('statusChips');if(sc)sc.innerHTML='';document.getElementById('content').innerHTML='<div class="empty drop-empty" id="dropZone"><div class="dz-ico">⬇</div><div class="dz-t">把 Excel 檔（.xlsx / .xlsm）拖曳到這裡</div><div class="dz-s">或點上方「連結 Excel 檔」選擇檔案。<br>檔案需包含名為「任務主表」的工作表。</div></div>';}
function setData(data){FULL=data;FILTERS={statuses:null,q:''};const si=document.getElementById('search');if(si)si.value='';buildLayout();buildStatusChips();if(!LAYOUT){renderDropPrompt();return;}document.getElementById('err').style.display='none';applyFilters();}

document.getElementById('search').oninput=e=>{FILTERS.q=e.target.value.trim().toLowerCase();applyFilters();};
/* Q10：顯示區間視窗 */
function applyRange(){buildLayout();if(LAYOUT)applyFilters();}
(function(){
  const fEl=document.getElementById('gFrom'), tEl=document.getElementById('gTo');
  function syncInputs(){if(fEl)fEl.value=GRANGE.from||'';if(tEl)tEl.value=GRANGE.to||'';}
  if(fEl)fEl.onchange=()=>{GRANGE.from=fEl.value||null;applyRange();};
  if(tEl)tEl.onchange=()=>{GRANGE.to=tEl.value||null;applyRange();};
  document.querySelectorAll('#rangeBar [data-gr]').forEach(b=>{
    b.onclick=()=>{
      const now=new Date(), y=now.getFullYear(), m=now.getMonth();
      const k=b.dataset.gr;
      if(k==='all'){GRANGE.from=null;GRANGE.to=null;}
      else if(k==='pm30'){const r=pm30Range();GRANGE.from=r.from;GRANGE.to=r.to;}
      syncInputs();applyRange();
    };
  });
  syncInputs(); window.__v15SyncRange=syncInputs;
})();

setData(SNAPSHOT);

/* ================================================================
   負責人色彩檢視模組（0723 新增）
   —— 以「包裝」方式掛在原有功能之外，原始程式碼一字未改 ——
   功能：每位負責人一個專屬顏色、負責人篩選、負責人檔期表（泳道圖）、
        同一人時間重疊（撞期）偵測——v8 起只在負責人檔期表內標示（甘特圖的「同人撞期」按鈕／清單／標記／統計卡已移除）
   ================================================================ */
(function(){
'use strict';
if(window.__OC_INIT__)return; window.__OC_INIT__=true;

var LSK='ganttOwnerView_v2';
var UNA='未指派';
/* 手挑的高辨識度色盤（淺色／深色模式都看得清楚） */
var PAL=['#487f80','#507459','#b43e32','#8b5cf6','#a56b17','#0d9488',
         '#db2777','#65a30d','#f97316','#0284c7','#a855f7','#059669',
         '#c026d3','#b45309','#dc2626','#0891b2'];

var OWN=[], OCOL={}, CNT={}, CLASH=new Set(), PAIRS=[];
var OC={color:false, names:false, lanes:false, only:false, sel:null};
try{var _s=JSON.parse(localStorage.getItem(LSK)||'null');
    if(_s){OC.color=!!_s.color;OC.names=!!_s.names;OC.lanes=!!_s.lanes;}}catch(e){}
function ocSave(){try{localStorage.setItem(LSK,JSON.stringify({color:OC.color,names:OC.names,lanes:OC.lanes}));}catch(e){}}

/* ---------------- 小工具 ---------------- */
function hsl2hex(h,s,l){
  s/=100;l/=100;
  var k=function(n){return (n+h/30)%12;},a=s*Math.min(l,1-l);
  var f=function(n){var v=l-a*Math.max(-1,Math.min(k(n)-3,Math.min(9-k(n),1)));return Math.round(255*v);};
  var g=function(v){return (v<16?'0':'')+v.toString(16);};
  return '#'+g(f(0))+g(f(8))+g(f(4));
}
/* 一格填多人（王小明、李四 / 王小明,李四）也能拆開 */
function ocSplit(o){
  var s=String(o==null?'':o).trim();
  if(!s)return [UNA];
  var a=s.split(/[、,，\/／;；&＆|｜]+/).map(function(x){return x.trim();}).filter(Boolean);
  return a.length?a:[UNA];
}
function colorFor(n){return OCOL[n]||'#8a897f';}

/* ---------------- 建立負責人清單與配色 ---------------- */
function buildOwners(){
  var set={},cnt={};
  (FULL.t||[]).forEach(function(t){
    if(!t.p)return;
    ocSplit(t.o).forEach(function(n){set[n]=1;cnt[n]=(cnt[n]||0)+1;});
  });
  OWN=Object.keys(set).sort(function(a,b){
    if(a===UNA)return 1; if(b===UNA)return -1;
    return String(a).localeCompare(String(b),'zh-Hant',{numeric:true});
  });
  CNT=cnt;OCOL={};
  var i=0;
  OWN.forEach(function(n){
    if(n===UNA){OCOL[n]='#a3a29a';return;}
    OCOL[n]=i<PAL.length?PAL[i]:hsl2hex(Math.round((i*137.508)%360),58,48);
    i++;
  });
  if(!OC.sel)OC.sel=new Set(OWN);
  else OWN.forEach(function(n){if(!OC.sel.has(n))return;});
  computeClash();
}

/* ---------------- 同一人時間重疊（撞期）偵測 ---------------- */
function computeClash(){
  CLASH=new Set();PAIRS=[];
  var by={};
  (FULL.t||[]).forEach(function(t){
    if(!t.p||!t.s||!t.e)return;
    if(t.st==='已完成')return;              // 已完成不算佔用人力
    ocSplit(t.o).forEach(function(n){if(n!==UNA)(by[n]=by[n]||[]).push(t);});
  });
  Object.keys(by).forEach(function(n){
    var a=by[n].slice().sort(function(x,y){return dn(x.s)-dn(y.s);});
    for(var i=0;i<a.length;i++)for(var j=i+1;j<a.length;j++){
      if(dn(a[j].s)>dn(a[i].e))break;
      if(dn(a[i].s)<=dn(a[j].e)&&dn(a[j].s)<=dn(a[i].e)){
        CLASH.add(a[i]);CLASH.add(a[j]);PAIRS.push({o:n,a:a[i],b:a[j]});
      }
    }
  });
}

/* ---------------- 樣式 ---------------- */

/* ---------------- 介面 ---------------- */
function ocBuildUi(){
  ['ocWrap','ocLanes','ocClash'].forEach(function(id){var e=document.getElementById(id);if(e)e.remove();});
  var filters=document.querySelector('.filters');
  var wrap=document.createElement('div');wrap.id='ocWrap';
  wrap.innerHTML=
    '<div id="ocBar">'+
      '<button id="ocColorBtn">🎨 依負責人上色</button>'+
      '<button id="ocNameBtn">🏷 顯示負責人</button>'+
      '<button id="ocLaneBtn">👥 負責人檔期表</button>'+
      '<span class="oc-hint">同色＝同一人；顏色不同代表不同人執行，檔期重疊也不會卡住。</span>'+
    '</div>'+
    '<div id="ocChipRow"><span class="oc-lbl">負責人</span><div id="ocChips"></div>'+
      '<button class="oc-mini" id="ocAll">全選</button>'+
      '<span class="oc-hint">（按住 Alt 點色票＝只看這個人）</span></div>';
  filters.insertAdjacentElement('afterend',wrap);

  var lanes=document.createElement('div');lanes.id='ocLanes';lanes.style.display='none';
  var scroll=document.getElementById('scroll');
  scroll.insertAdjacentElement('afterend',lanes);

  document.getElementById('ocColorBtn').onclick=function(){OC.color=!OC.color;ocSave();syncBtns();redraw();};
  document.getElementById('ocNameBtn').onclick=function(){OC.names=!OC.names;ocSave();syncBtns();redraw();};
  document.getElementById('ocLaneBtn').onclick=function(){OC.lanes=!OC.lanes;ocSave();syncBtns();redraw();};
  document.getElementById('ocAll').onclick=function(){OC.sel=new Set(OWN);buildChips();applyFilters();};
  syncBtns();
}
function syncBtns(){
  var m=[['ocColorBtn',OC.color],['ocNameBtn',OC.names],['ocLaneBtn',OC.lanes]];
  m.forEach(function(x){var b=document.getElementById(x[0]);if(b)b.classList.toggle('oc-on',!!x[1]);});
}
function redraw(){if(typeof LAYOUT!=='undefined'&&LAYOUT)applyFilters();}

function buildChips(){
  var box=document.getElementById('ocChips');if(!box)return;
  if(!OWN.length){box.innerHTML='<span class="oc-hint">尚未載入資料</span>';return;}
  box.innerHTML=OWN.map(function(n){
    var on=!OC.sel||OC.sel.has(n);
    return '<button class="chip oc-chip'+(on?'':' off')+'" data-o="'+esc(n)+'" title="點一下顯示／隱藏；按住 Alt 點擊＝只看這個人">'+
           '<span class="dot" style="background:'+colorFor(n)+'"></span>'+esc(n)+
           '<span class="oc-n">'+(CNT[n]||0)+'</span></button>';
  }).join('');
  box.querySelectorAll('.oc-chip').forEach(function(c){
    c.onclick=function(ev){
      var n=c.dataset.o;
      if(ev.altKey||ev.metaKey){OC.sel=new Set([n]);buildChips();applyFilters();return;}
      if(OC.sel.has(n))OC.sel.delete(n);else OC.sel.add(n);
      c.classList.toggle('off');applyFilters();
    };
  });
}

/* ---------------- 包裝 matchQ：加上負責人／撞期篩選 ---------------- */
var _matchQ=matchQ;
matchQ=function(t){
  if(!_matchQ(t))return false;
  if(OC.sel&&OC.sel.size!==OWN.length){
    var os=ocSplit(t.o),hit=false;
    for(var i=0;i<os.length;i++){if(OC.sel.has(os[i])){hit=true;break;}}
    if(!hit)return false;
  }
  return true;
};

/* ---------------- 包裝 setData：新資料＝重建配色 ---------------- */
var _setData=setData;
setData=function(d){
  _setData(d);
  OC.sel=null;OC.only=false;
  buildOwners();buildChips();syncBtns();
  if(typeof LAYOUT!=='undefined'&&LAYOUT)applyFilters();
};

/* ---------------- 包裝 draw：繪圖後上色 ---------------- */
var _draw=draw;
draw=function(all){
  _draw(all);
  try{ocEnhance(all);}catch(e){}
};

/* ---------------- 主要上色邏輯 ---------------- */
function ocEnhance(all){
  var content=document.getElementById('content');if(!content)return;
  var lw=OC.names?278:210;
  document.documentElement.style.setProperty('--labw',lw+'px');
  if(content._meta)content._meta.LABW=lw;

  if(!all||!all.length){renderLanes([]);return;}

  var groups={},order=[];
  all.forEach(function(t){if(!groups[t.p]){groups[t.p]=[];order.push(t.p);}groups[t.p].push(t);});
  ganttSortOrder(order,groups);

  /* 專案列 */
  content.querySelectorAll('.row.proj').forEach(function(row){
    var ts=groups[order[+row.dataset.pi]]||[];
    var names=[];
    ts.forEach(function(t){ocSplit(t.o).forEach(function(n){if(names.indexOf(n)<0)names.push(n);});});
    decorate(row.querySelector('.lab'),names,false,true);
    var bar=row.querySelector('.bar');
    if(bar&&!bar.classList.contains('nd')&&OC.color)paintBar(bar,names,0.18);
  });

  /* 子任務列 */
  content.querySelectorAll('.subwrap').forEach(function(wrap){
    var ts=groups[order[+wrap.dataset.for]]||[];
    var rows=wrap.querySelectorAll('.sub-row');
    Array.prototype.forEach.call(rows,function(r,j){
      var t=ts[j];if(!t)return;
      var names=ocSplit(t.o);
      decorate(r.querySelector('.lab'),names,false,false);
      var bar=r.querySelector('.bar');
      if(!bar)return;
      if(OC.color&&!bar.classList.contains('nd'))paintBar(bar,names,0.22);
    });
  });

  renderLanes(all);
  addCards(all);
}

function decorate(lab,names,clash,isProj){
  if(!lab||lab.querySelector('.oc-dot'))return;
  var dot=document.createElement('span');dot.className='oc-dot';
  if(names.length===1)dot.style.background=colorFor(names[0]);
  else{
    var n=Math.min(names.length,4),seg=100/n,p=[];
    for(var i=0;i<n;i++)p.push(colorFor(names[i])+' '+(i*seg)+'% '+((i+1)*seg)+'%');
    dot.style.background='conic-gradient(from 0deg,'+p.join(',')+')';
  }
  dot.title=names.join('、');
  lab.insertBefore(dot,lab.querySelector('.pname'));
  if(!OC.names)return;
  var pill=document.createElement('span');pill.className='oc-pill';
  var txt=names.length<=2?names.join('、'):names[0]+' +'+(names.length-1)+'人';
  pill.textContent=(clash?'⚠ ':'')+txt;
  if(names.length===1){
    var c=colorFor(names[0]);
    pill.style.color=c;pill.style.borderColor=hexA(c,.55);pill.style.background=hexA(c,.10);
  }
  if(clash)pill.classList.add('oc-cp');
  pill.title=(isProj?'此專案負責人：':'負責人：')+names.join('、')+(clash?'（該負責人有時間重疊的任務）':'');
  lab.appendChild(pill);
}

function paintBar(bar,names,alpha){
  var n=Math.min(names.length,4),segs=[],solid=[];
  for(var i=0;i<n;i++){
    var c=colorFor(names[i]),a=(i*100/n),b=((i+1)*100/n);
    segs.push(hexA(c,alpha)+' '+a+'% '+b+'%');
    solid.push(c+' '+a+'% '+b+'%');
  }
  bar.style.background=n===1?hexA(colorFor(names[0]),alpha):'linear-gradient(90deg,'+segs.join(',')+')';
  bar.style.border='1px solid '+(n===1?colorFor(names[0]):hexA(colorFor(names[0]),.55));
  var f=bar.querySelector('.fill');
  if(f)f.style.background=n===1?colorFor(names[0]):'linear-gradient(90deg,'+solid.join(',')+')';
}

/* ---------------- 統計卡片 ---------------- */
function addCards(all){
  var cards=document.getElementById('cards');if(!cards)return;
  var set={};all.forEach(function(t){ocSplit(t.o).forEach(function(n){set[n]=1;});});
  cards.insertAdjacentHTML('beforeend',
    '<div class="mc"><div class="l">負責人數</div><div class="v">'+Object.keys(set).length+'</div></div>');
}

/* ---------------- 負責人檔期表（泳道圖） ---------------- */
function axisHtml(){
  var L=LAYOUT,ax='';
  for(var i=0;i<L.nDays;i++){
    var d=new Date(L.minD+i*DAY);
    if(d.getDate()===1)ax+='<div class="gl m" style="left:'+(i*PPD)+'px;top:0"></div><div style="position:absolute;top:3px;left:'+(i*PPD+4)+'px;font-size:12px;font-weight:600;color:var(--navy)">'+(d.getMonth()+1)+'月</div>';
    if(d.getDay()===1)ax+='<div class="gl" style="left:'+(i*PPD)+'px;top:20px"></div><div style="position:absolute;top:21px;left:'+(i*PPD+2)+'px;font-size:10.5px;color:var(--muted)">'+fmtMD(L.minD+i*DAY)+'</div>';
  }
  if(L.tdX!==null)ax+='<div class="today" style="left:'+L.tdX+'px"></div>';
  return ax;
}
function gridHtml(){
  var L=LAYOUT,g='';
  for(var i=0;i<L.nDays;i++){
    var d=new Date(L.minD+i*DAY);
    if(d.getDate()===1)g+='<div class="gl m" style="left:'+(i*PPD)+'px"></div>';
    else if(d.getDay()===1)g+='<div class="gl" style="left:'+(i*PPD)+'px"></div>';
  }
  if(L.tdX!==null)g+='<div class="today" style="left:'+L.tdX+'px"></div>';
  return g;
}
function pack(ts){
  var lanes=[];
  ts.slice().sort(function(a,b){return dn(a.s)-dn(b.s);}).forEach(function(t){
    for(var i=0;i<lanes.length;i++){
      var last=lanes[i][lanes[i].length-1];
      if(dn(last.e)<dn(t.s)){lanes[i].push(t);return;}
    }
    lanes.push([t]);
  });
  return lanes;
}
function renderLanes(all){
  var box=document.getElementById('ocLanes');if(!box)return;
  if(!OC.lanes||typeof LAYOUT==='undefined'||!LAYOUT||!all||!all.length){
    box.style.display='none';box.innerHTML='';return;}
  box.style.display='block';
  var by={};
  all.forEach(function(t){ocSplit(t.o).forEach(function(n){(by[n]=by[n]||[]).push(t);});});
  var names=OWN.filter(function(n){return by[n];});
  var L=LAYOUT;
  var html='<div class="oc-head">👥 負責人檔期表 — 每一列是一個人；同一列出現上下兩排，代表<b style="color:var(--pause)">同一人同時段有兩件事</b>（真正會卡住的地方）。不同列的重疊代表不同人執行，可並行。</div>';
  html+='<div class="oc-scroll" id="ocScrollBox"><div class="oc-content">';
  html+='<div class="row axis-row"><div class="lab" style="font-weight:600;font-size:12px;color:var(--text2)">負責人 / 檔期</div><div class="cell">'+axisHtml()+'</div></div>';
  names.forEach(function(n){
    var ts=by[n],col=colorFor(n);
    var dated=ts.filter(function(t){return t.s&&t.e;});
    var und=ts.length-dated.length;
    var cl=ts.filter(function(t){return CLASH.has(t);}).length;
    var lanes=pack(dated);
    if(!lanes.length)lanes=[[]];
    lanes.forEach(function(lane,li){
      var bars='';
      lane.forEach(function(t,k){
        var x=L.X(t.s),w=L.W(t.s,t.e);
        var nx=lane[k+1]?L.X(lane[k+1].s):L.chartW;
        var avail=nx-(x+w)-8;
        var tip=t.p+' · '+t.n+'\n'+t.s+' → '+t.e+'　'+t.st+' '+(+t.g||0)+'%'+(CLASH.has(t)?'\n⚠ 此人同時段還有其他任務':'');
        bars+='<div class="bar'+(CLASH.has(t)?' oc-clash':'')+'" title="'+esc(tip)+'" style="left:'+x+'px;width:'+w+'px;background:'+hexA(col,.22)+';border:1px solid '+col+'">'+
              '<div class="fill" style="width:'+(+t.g||0)+'%;background:'+col+'"></div></div>';
        if(avail>=42)bars+='<div class="oc-lt" style="left:'+(x+w+6)+'px;max-width:'+Math.min(avail,210)+'px">'+esc(t.p+'／'+t.n)+'</div>';
      });
      if(li===0&&und)bars+='<div class="oc-lt" style="left:4px;color:var(--muted)">（另有 '+und+' 件未排程）</div>';
      var lab=li===0
        ? '<span class="oc-dot" style="background:'+col+'"></span><span class="pname" title="'+esc(n)+'">'+esc(n)+'</span><span class="cnt">'+ts.length+' 件'+(cl?' · ⚠'+cl:'')+'</span>'
        : '<span class="oc-sub">↳ 同時段</span>';
      html+='<div class="row oc-lane"><div class="lab">'+lab+'</div><div class="cell">'+gridHtml()+bars+'</div></div>';
    });
  });
  html+='</div></div>';
  box.innerHTML=html;
  syncScroll();
}
/* 兩張圖左右捲動同步 */
function syncScroll(){
  var a=document.getElementById('scroll'),b=document.getElementById('ocScrollBox');
  if(!a||!b)return;var lock=false;
  a.onscroll=function(){if(lock)return;lock=true;b.scrollLeft=a.scrollLeft;lock=false;};
  b.onscroll=function(){if(lock)return;lock=true;a.scrollLeft=b.scrollLeft;lock=false;};
  b.scrollLeft=a.scrollLeft;
}

/* ---------------- 啟動 ---------------- */
ocBuildUi();
buildOwners();
buildChips();
syncBtns();
if(typeof LAYOUT!=='undefined'&&LAYOUT)applyFilters();

})();
