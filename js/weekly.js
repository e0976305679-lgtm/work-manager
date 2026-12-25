/* weekly.js——週報：讀工作紀錄表、整理、匯出 Excel */
(()=>{
'use strict';
/* ================================================================
   v17 甘特圖最下面：週報票券（產出週報＋回報日／重設週報）＋正方形郵票（儲存到試算表）
   上方「未儲存的變更」變成「↓ 到下方儲存」連結
   ================================================================ */
const $=s=>document.querySelector(s);
const RM=()=>{try{return matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){return false;}};
function tpath(w,h,r,nx,nr,o){o=o||0;const R=r+o,N=nr+o,x0=o,y0=o,x1=w-o,y1=h-o;
  return 'M'+R+','+y0+' L'+(nx-N)+','+y0+' A'+N+','+N+' 0 0 0 '+(nx+N)+','+y0+' L'+(w-R)+','+y0+' A'+R+','+R+' 0 0 0 '+x1+','+R+' L'+x1+','+(h-R)+' A'+R+','+R+' 0 0 0 '+(w-R)+','+y1
   +' L'+(nx+N)+','+y1+' A'+N+','+N+' 0 0 0 '+(nx-N)+','+y1+' L'+R+','+y1+' A'+R+','+R+' 0 0 0 '+x0+','+(h-R)+' L'+x0+','+R+' A'+R+','+R+' 0 0 0 '+R+','+y0+' Z';}
function stampPath(w,h,r,step,o){o=o||0;const x0=o,y0=o,x1=w-o,y1=h-o;let p='M'+x0+','+y0;
  const edge=(len)=>{const n=Math.max(1,Math.floor((len-step)/step));const st=len/(n+1);const a=[];for(let k=1;k<=n;k++)a.push(k*st);return a;};
  edge(x1-x0).forEach(c=>{p+=' L'+(x0+c-r)+','+y0+' A'+r+','+r+' 0 0 0 '+(x0+c+r)+','+y0;}); p+=' L'+x1+','+y0;
  edge(y1-y0).forEach(c=>{p+=' L'+x1+','+(y0+c-r)+' A'+r+','+r+' 0 0 0 '+x1+','+(y0+c+r);}); p+=' L'+x1+','+y1;
  edge(x1-x0).forEach(c=>{p+=' L'+(x1-c+r)+','+y1+' A'+r+','+r+' 0 0 0 '+(x1-c-r)+','+y1;}); p+=' L'+x0+','+y1;
  edge(y1-y0).forEach(c=>{p+=' L'+x0+','+(y1-c+r)+' A'+r+','+r+' 0 0 0 '+x0+','+(y1-c-r);});
  return p+' Z';}
const W1=480,H1=158,NX=356;
const PETAL='<svg viewBox="0 0 14 14" width="15" height="15" aria-hidden="true"><path d="M7 1.2C10 3.4 11.2 7 7 12.8 2.8 7 4 3.4 7 1.2z" style="fill:#FFF8EC;stroke:var(--v17ink)" stroke-width="1.3"/><path d="M7 4.2v4.6" style="stroke:var(--v17ink)" stroke-width=".9"/></svg>';
const BARS=[[0,2],[3,1],[5,3],[9,1],[11,2],[14,1],[16,3],[20,1],[22,2],[25,1],[27,2],[30,3],[34,1],[36,2],[39,1],[41,2],[44,3],[48,1],[50,2],[53,1]];
function build(){
  if($('#v17Bot'))return;
  const g=$('#v16G'), wrap=$('.wrap'); if(!wrap)return;
  const bot=document.createElement('div'); bot.id='v17Bot';
  const holes=[]; for(let y=23;y<H1-19;y+=11)holes.push('<circle cx="'+NX+'" cy="'+y+'" r="2.6" class="hole"/>');
  const SQ=168;
  bot.innerHTML='<div class="v17-tks">'
   +'<div class="v17-tk" id="v17Wk" style="width:'+W1+'px;height:'+H1+'px">'
     +'<svg class="bg" width="'+W1+'" height="'+H1+'" viewBox="0 0 '+W1+' '+H1+'" aria-hidden="true"><path d="'+tpath(W1,H1,12,NX,11)+'" class="o"/><path d="'+tpath(W1,H1,12,NX,11,5)+'" class="i"/>'+holes.join('')+'</svg>'
     +'<button type="button" class="v17-wkm" id="v17WkBtn" style="width:'+(NX-18)+'px" disabled><span class="ill" aria-hidden="true"><span class="ly base"></span><span class="ly quill"></span>'
       +[1,2,3].map(i=>'<span class="pt p'+i+'">'+PETAL+'</span>').join('')+'</span>'
       +'<span class="tx"><b class="ttl">產出週報</b><span class="v17sub" id="v17WkPer">先載入工作進度表</span><span class="v17sub v17fn" id="v17WkFile">週報檔：還沒有設定</span></span></button>'
     +'<div class="v17-wks" style="left:'+(NX+8)+'px;width:'+(W1-NX-18)+'px"><span class="cap">回報日</span><b class="big" id="v17WkDay">--/--</b>'
       +'<svg width="56" height="20" viewBox="0 0 56 22" aria-hidden="true" class="bc">'+BARS.map(b=>'<rect x="'+b[0]+'" y="0" width="'+b[1]+'" height="22"/>').join('')+'</svg>'
       +'<button type="button" class="rs" id="v17WkReset" title="換一份工作紀錄表（第一次用也從這裡放上你的週報檔）">⟳ 重設週報</button></div>'
   +'</div>'
   +'<div class="v17-st" id="v17Exp" style="width:'+SQ+'px;height:'+SQ+'px">'
     +'<svg class="bg" width="'+SQ+'" height="'+SQ+'" viewBox="0 0 '+SQ+' '+SQ+'" aria-hidden="true"><path d="'+stampPath(SQ,SQ,4.6,13)+'" class="o"/><rect x="11" y="11" width="'+(SQ-22)+'" height="'+(SQ-22)+'" rx="3" class="i"/></svg>'
     +'<div class="in"><svg class="ldg" width="30" height="30" viewBox="0 0 46 46" aria-hidden="true"><g fill="none" stroke-width="2.2" stroke-linejoin="round" style="stroke:var(--v17ink)"><path d="M9 5h20l8 8v28H9z" style="fill:#FFF8EC"/><path d="M29 5v8h8"/><path d="M14 20h18M14 26h18M14 32h18M21 16v20" stroke-width="1.5"/></g><circle cx="35" cy="36" r="8" style="fill:var(--v17ink)"/><path d="M35 31.5v8M31.6 36.4l3.4 3.4 3.4-3.4" stroke="#FFF8EC" stroke-width="2" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>'
       +'<span class="es" id="v17ExSt"><b class="big ok">✓</b><span class="cap">沒有變更</span></span>'
       +'<span class="slot" id="v17ExSlot"></span><span class="dt" id="v17ExDt"></span></div>'
   +'</div></div>';
  (g||$('#expBar')).insertAdjacentElement('afterend',bot);
  const btn=$('#expBtn'); if(btn)$('#v17ExSlot').appendChild(btn);
  const lg=$('#expLog'); if(lg)bot.insertBefore(lg,bot.firstChild);
  $('#v17WkBtn').addEventListener('click',()=>{if(window.V17WEEK)window.V17WEEK.start();});
  $('#v17WkReset').addEventListener('click',()=>{if(window.V17WEEK)window.V17WEEK.reset();});
  paintWeek();
}
function md(s){return s?s.slice(5,7)+'/'+s.slice(8,10):'--/--';}
function paintWeek(){
  if(!$('#v17Bot'))return;
  const ok=!!(window.APP&&APP.src&&FULL&&FULL.t&&FULL.t.length);
  const W=window.V17WEEK&&window.V17WEEK.info?window.V17WEEK.info():{};
  const t=window.CAL?CAL.today():'';
  $('#v17WkDay').textContent=md(t);
  $('#v17WkBtn').disabled=!ok;
  $('#v17WkPer').textContent=!ok?'先載入工作進度表':(W.per?'本期 '+W.per:'第一次按會請你選《工作紀錄表》');
  const f=$('#v17WkFile'); f.textContent='週報檔：'+(W.file||'還沒有設定'); f.title=W.file||'';
}
window.V17paintWeek=paintWeek;
window.V17onExp=c=>{
  build();
  const st=$('#v17ExSt'), dt=$('#v17ExDt'), top=$('#expSt');
  if(st){
    if(c.total){st.innerHTML='<span class="cap">未儲存</span><b class="big bad">'+c.total+'</b><span class="cap">筆</span>';
      dt.textContent=[c.news?'新增 '+c.news:'',c.mods?'修改 '+c.mods:'',c.dels?'刪除 '+c.dels:''].filter(Boolean).join('・');}
    else{st.innerHTML='<b class="big ok">✓</b><span class="cap">沒有變更</span>'; dt.textContent='';}
  }
  if(top&&c.total){const a=document.createElement('button');a.type='button';a.className='v17-go';a.textContent='↓ 到下方儲存';a.onclick=goExport;top.appendChild(a);top.classList.add('v17-link');}
  else if(top)top.classList.remove('v17-link');
  paintWeek();
};
function goExport(){
  const ex=$('#v17Exp'); if(!ex)return;
  try{ex.scrollIntoView({block:'center',behavior:RM()?'auto':'smooth'});}catch(e){}
  ex.classList.remove('v17-flash'); void ex.offsetWidth; ex.classList.add('v17-flash');
  setTimeout(()=>{const b=$('#expBtn'); if(b&&!b.disabled)try{b.focus({preventScroll:true});}catch(e){}},500);
}
function init(){
  build();
  try{if(window.updateExportBar)window.updateExportBar();}catch(e){}
  const _a=window.V16afterView; window.V16afterView=function(v){const r=_a?_a.apply(this,arguments):undefined; try{build();paintWeek();}catch(e){console.error(e);} return r;};
}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init); else init();
})();

(()=>{
'use strict';
/* ================================================================
   v17 產出週報：讀《工作紀錄表》最前面那頁 → 在最前面插一頁新週報
   B4＝AI（本期回報＋上一頁 B4，先遮罩）；C／D／E／F／G～I＝系統照資料產生
   ================================================================ */
const $=s=>document.querySelector(s), $$=(s,r)=>Array.prototype.slice.call((r||document).querySelectorAll(s));
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const X=()=>window.V17X, CA=()=>window.CAL, F=()=>window.V17F, WR=()=>window.V17WR;
const TE=new TextEncoder();
const TDY=()=>CA().today();
const p2=n=>(n<10?'0':'')+n;
const mmdd=s=>s.slice(5,7)+s.slice(8,10);
const mdS=s=>s?(+s.slice(5,7))+'/'+(+s.slice(8,10)):'';
const addD=(s,n)=>CA().addD(s,n);
const CLOSE=()=>CA().CLOSE_STEP;
const isSkip=t=>!!(window.isSkipRow&&window.isSkipRow(t));
const LS='v17wl', LSD='v17wkDraft';
const lsGet=k=>{try{return JSON.parse(localStorage.getItem(k)||'null');}catch(e){return null;}};
const lsSet=(k,v)=>{try{localStorage.setItem(k,JSON.stringify(v));}catch(e){}};
const norm=s=>String(s==null?'':s).replace(/[\s　·・\-－—_()（）\[\]【】,，.。、:：;；!！?？>＞|｜'"「」]/g,'').toLowerCase();
function bigrams(s){const a=[];for(let i=0;i<s.length-1;i++)a.push(s.slice(i,i+2));return a;}
function dice(a,b){a=norm(a);b=norm(b);if(!a||!b)return 0;if(a===b)return 1;if(a.length<2||b.length<2)return (a.indexOf(b)>=0||b.indexOf(a)>=0)?.6:0;
  const A=bigrams(a),B=bigrams(b),m={};A.forEach(x=>{m[x]=(m[x]||0)+1;});let n=0;B.forEach(x=>{if(m[x]>0){m[x]--;n++;}});return 2*n/(A.length+B.length);}
const unesc=s=>String(s).replace(/&#x([0-9a-fA-F]+);/g,(m,h)=>String.fromCodePoint(parseInt(h,16))).replace(/&#(\d+);/g,(m,d)=>String.fromCodePoint(+d))
  .replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
const attr=(tag,n)=>{const m=new RegExp('\\s'+n+'="([^"]*)"').exec(tag);return m?m[1]:null;};

/* ---------- 記住週報檔（瀏覽器 IndexedDB 存檔案把手） ---------- */
let HANDLE=null, MEM=null;
function idb(){return new Promise((res,rej)=>{if(!window.indexedDB)return rej(new Error('no idb'));const r=indexedDB.open('v17wl',1);r.onupgradeneeded=()=>r.result.createObjectStore('h');r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error);});}
async function hGet(){try{const db=await idb();return await new Promise(res=>{const q=db.transaction('h','readonly').objectStore('h').get('wl');q.onsuccess=()=>res(q.result||null);q.onerror=()=>res(null);});}catch(e){return null;}}
async function hSet(h){try{const db=await idb();await new Promise(res=>{const tx=db.transaction('h','readwrite');if(h)tx.objectStore('h').put(h,'wl');else tx.objectStore('h').delete('wl');tx.oncomplete=res;tx.onerror=res;});}catch(e){}}
const FSA=()=>!!window.showOpenFilePicker&&!window.__V17_NOFSA;
async function readHandle(h){
  try{let p=h.queryPermission?await h.queryPermission({mode:'read'}):'granted'; if(p!=='granted'&&h.requestPermission)p=await h.requestPermission({mode:'read'});
    if(p!=='granted')return null; const f=await h.getFile(); return {name:f.name,bytes:new Uint8Array(await f.arrayBuffer()),handle:h};}catch(e){return null;}
}
async function pickFile(){
  if(FSA()){
    try{const [h]=await window.showOpenFilePicker({types:[{description:'Excel',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}]});
      HANDLE=h; await hSet(h); return await readHandle(h);}catch(e){if(e&&e.name==='AbortError')return null;}
  }
  return new Promise(res=>{const inp=document.createElement('input');inp.type='file';inp.accept='.xlsx';inp.id='v17WlInput';inp.style.display='none';
    inp.onchange=async()=>{const f=inp.files&&inp.files[0];inp.remove();if(!f)return res(null);MEM={name:f.name,bytes:new Uint8Array(await f.arrayBuffer())};res(MEM);};
    document.body.appendChild(inp);inp.click();});
}
async function getFile(force){
  if(!force){
    if(FSA()){if(!HANDLE)HANDLE=await hGet(); if(HANDLE){const r=await readHandle(HANDLE); if(r)return r;}}
    if(MEM)return MEM;
  }
  return pickFile();
}

/* ---------- 讀 xlsx（zip＋XML） ---------- */
function normPath(t){t=String(t||'').replace(/^\//,'');return t.indexOf('xl/')===0?t:'xl/'+t;}
function runsOf(inner){
  inner=String(inner||'').replace(/<rPh\b[\s\S]*?<\/rPh>/g,'').replace(/<phoneticPr\b[^>]*\/>/g,'');
  const out=[], re=/<r>([\s\S]*?)<\/r>/g; let m, any=false;
  while((m=re.exec(inner))){any=true;const rpr=(m[1].match(/<rPr>([\s\S]*?)<\/rPr>/)||[])[1]||'';const t=(m[1].match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/)||[])[1]||'';
    const f=fmt(rpr); out.push({t:unesc(t),c:f.c,b:f.b});}
  if(!any){const t=(inner.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/)||[])[1]; if(t!=null)out.push({t:unesc(t),c:null,b:false});}
  return out;
}
function fmt(rpr){
  const b=/<b(\s+val="(1|true)")?\s*\/>/.test(rpr);
  let c=null; const cm=/<color\b([^>]*)\/?>/.exec(rpr);
  if(cm){const a=cm[1], rgb=attr(' '+a,'rgb'), th=attr(' '+a,'theme'), tint=+(attr(' '+a,'tint')||0);
    if(rgb){const h=rgb.slice(-6), R=parseInt(h.slice(0,2),16),G=parseInt(h.slice(2,4),16),B=parseInt(h.slice(4,6),16);
      if(R>170&&G<100&&B<100)c='red'; else if(Math.abs(R-G)<14&&Math.abs(G-B)<14&&R>100)c='grey'; else if(B>R+30)c='blue';}
    else if(th!=null){ if(th==='0'&&tint<0)c='grey'; else if(th==='1'||th==='0')c=null; else c='blue'; }}
  return {b:b,c:c};
}
function parseSST(x){const out=[];(x.match(/<si>[\s\S]*?<\/si>/g)||[]).forEach(si=>out.push(runsOf(si.slice(4,-5))));return out;}
function cellMap(xml,sst){
  const map={}, re=/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let m;
  while((m=re.exec(xml))){const col=m[1],row=+m[2],at=m[3]||'',inner=m[4]||'',t=attr(at,'t')||'';let runs=[];
    if(t==='inlineStr')runs=runsOf((inner.match(/<is>([\s\S]*?)<\/is>/)||[])[1]||'');
    else if(t==='s'){const v=+((inner.match(/<v>(\d+)<\/v>/)||[])[1]);runs=(sst[v]||[]).map(r=>Object.assign({},r));}
    else{const v=(inner.match(/<v>([\s\S]*?)<\/v>/)||[])[1];if(v!=null)runs=[{t:unesc(v),c:null,b:false}];}
    map[col+row]={col:col,row:row,s:attr(at,'s'),runs:runs};}
  return map;
}
const txt=runs=>(runs||[]).map(r=>r.t).join('');
async function openBook(bytes){
  const items=X().readZip(bytes), texts={};
  for(const e of items){ if(/\.(xml|rels)$/i.test(e.name))texts[e.name]=await X().entryText(e); }
  const wb=texts['xl/workbook.xml'], rels=texts['xl/_rels/workbook.xml.rels'];
  if(!wb||!rels)throw new Error('這不是 Excel 活頁簿（.xlsx）。');
  const rm={}; (rels.match(/<Relationship\b[^>]*>/g)||[]).forEach(r=>{rm[attr(r,'Id')]={target:normPath(attr(r,'Target')),raw:attr(r,'Target'),type:attr(r,'Type')};});
  const sheets=[]; (wb.match(/<sheet\b[^>]*\/?>/g)||[]).forEach(tag=>{const rid=(/\s[\w]+:id="([^"]+)"/.exec(tag)||[])[1];
    sheets.push({name:unesc(attr(tag,'name')||''),sid:+attr(tag,'sheetId'),rid:rid,path:rm[rid]&&rm[rid].target,tag:tag});});
  const sst=texts['xl/sharedStrings.xml']?parseSST(texts['xl/sharedStrings.xml']):[];
  return {items:items,texts:texts,sheets:sheets,sst:sst,rels:rm};
}
const WEEKRE=/^(\d{2})(\d{2})-(\d{2})(\d{2})/;
function layoutOf(B,sh){
  const xml=B.texts[sh.path]; if(!xml)return null;
  const cm=cellMap(xml,B.sst); let hdr=null;
  for(let r=1;r<=15;r++){const c=cm['B'+r]; if(c&&txt(c.runs).trim()==='專案'){hdr=r;break;}}
  if(!hdr)return null;
  let rep=null, rows=[], max=0; Object.keys(cm).forEach(k=>{if(cm[k].row>max)max=cm[k].row;});
  for(let r=hdr+1;r<=max;r++){const b=cm['B'+r], v=b?txt(b.runs).trim():'';
    if(/^回報日期/.test(v)){rep=r;break;} if(v)rows.push({row:r,label:v});}
  return {xml:xml,cm:cm,hdr:hdr,b4:hdr-1,rep:rep,rows:rows};
}
function repDateOf(L){const c=L.rep&&L.cm['B'+L.rep], m=c&&/(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/.exec(txt(c.runs)); return m?m[1]+'-'+p2(+m[2])+'-'+p2(+m[3]):null;}
function endOf(name,L){
  const m=WEEKRE.exec(name); if(!m)return null; const rd=repDateOf(L)||TDY(), y=+rd.slice(0,4);
  let e=y+'-'+m[3]+'-'+m[4]; if(e>rd)e=(y-1)+'-'+m[3]+'-'+m[4]; return e;
}

/* ---------- 對照：類別 → 週報列、專案 → 週報短名 ---------- */
function readMapSheet(B){
  const sh=B.sheets.filter(s=>s.name==='週報對照')[0]; const out={cat:{},name:{},sheet:sh||null};
  if(!sh||!B.texts[sh.path])return out;
  const cm=cellMap(B.texts[sh.path],B.sst);
  Object.keys(cm).forEach(k=>{const c=cm[k]; if(c.row<2)return;
    if(c.col==='A'){const v=txt(c.runs).trim(), w=cm['B'+c.row]; if(v&&w&&txt(w.runs).trim())out.cat[v]={row:txt(w.runs).trim(),src:cm['C'+c.row]?txt(cm['C'+c.row].runs).trim():''};}
    if(c.col==='E'){const v=txt(c.runs).trim(), w=cm['F'+c.row]; if(v&&w&&txt(w.runs).trim())out.name[v]=txt(w.runs).trim();}});
  return out;
}
function historyShorts(B,L0){
  const list=[]; let n=0;
  for(const sh of B.sheets){ if(!WEEKRE.test(sh.name))continue; if(++n>8)break;
    const L=layoutOf(B,sh); if(!L)continue;
    L.rows.forEach(r=>{['D','E','F','G','H','I'].forEach(col=>{const c=L.cm[col+r.row]; if(!c)return;
      txt(c.runs).split('\n').forEach(line=>{const s=line.trim(); let nm=null;
        if(s.indexOf('▶')===0)nm=s.slice(1).trim(); else if(col==='D'){const m=/^(.+?)[：:]\s*\d{1,2}\/\d{1,2}/.exec(s); if(m)nm=m[1].trim();}
        if(nm&&nm.length<=40)list.push({short:nm,row:r.label});});});});
  }
  return list;
}
function baseName(p){return String(p||'').replace(/^\s*\d{6,8}\s*/,'').replace(/[（(]\d{4}-\d{2}-\d{2}[^）)]*[）)]\s*$/,'').trim();}
function cleanName(p,cat){
  let s=baseName(p); const nc=norm(cat||'');
  const parts=s.split(/_|---|——/);
  if(parts.length>1&&nc){const last=parts[parts.length-1]; if(dice(last,cat)>0.5||norm(last).indexOf(nc.slice(0,3))>=0)parts.pop();}
  s=parts.join(' ').replace(/\s+/g,' ').trim();
  const mo=monthOf(p); if(s&&nc&&norm(s)===nc&&mo)s=mo+'月'+s;
  return s||String(p);
}
function monthOf(p){const m=/^\s*\d{4}(\d{2})/.exec(String(p||''));return m?+m[1]:null;}

/* ---------- 期間 ---------- */
function yesterday(){return addD(TDY(),-1);}
function nameOfPeriod(s,e){return mmdd(s)+'-'+mmdd(e);}

/* ---------- 產生內容 ---------- */
const RUN=(t,c,b)=>({t:t,c:c||null,b:!!b});
function finOf(t){return t.fin||t.e||null;}
function inP(d,P){return !!d&&d>=P.s&&d<=P.e;}
function taskLine(t,ents){
  const nm=String(t.nf||t.n||'').split('\n')[0], st=t.st, g=Math.round(+t.g||0);
  let s=nm+'-'+st;
  if(st!=='已完成')s+=t.e?'（預計'+mdS(t.e)+'，進度'+g+'%）':'（未排日期）';
  if(ents.length)s+='｜'+ents.map(e=>mmdd(e.date)+e.text).join('；');
  return s;
}
function compute(ctx){
  const P=ctx.P, rep=P.rep, win=addD(rep,6), all=F().instances();
  const rowsBy={}; ctx.L.rows.forEach(r=>{rowsBy[r.label]={label:r.label,row:r.row,F:[],D:[],E:[],act:[]};});
  const projInfo=[];
  all.forEach(inst=>{
    const tasks=inst.tasks.filter(t=>t.stp!==CLOSE()&&!isSkip(t)); if(!tasks.length)return;
    const rl=ctx.rowOf(inst); if(!rl||!rowsBy[rl])return; const R=rowsBy[rl], short=ctx.shortOf(inst);
    const lines=[], act=[], seen={};
    tasks.forEach(t=>{
      const ents=WR().parseWR(t).filter(e=>!e.est&&inP(e.date,P));
      const doneIn=t.st==='已完成'&&inP(finOf(t),P);
      const open=(t.st==='進行中'||t.st==='逾期')&&t.s&&t.s<=P.e;
      const sched=t.st==='未開始'&&inP(t.s,P);
      if(!(ents.length||doneIn||open||sched))return;
      act.push(t);
      const ln=taskLine(t,ents), red=t.st==='逾期';
      if(t.st==='已完成'&&!ents.length){const k=ln; if(seen[k]){seen[k].n++;return;} const o={t:ln,red:false,n:1}; seen[k]=o; lines.push(o); return;}
      lines.push({t:ln,red:red,n:1});
    });
    const c=inst.ch, rk=F().rankOf(inst);
    if(lines.length){R.F.push({short:short,rk:rk,lines:lines,inst:inst});}
    R.act=R.act.concat(act);
    if(!c.roundDone&&!c.pausedAll&&!c.mixed){
      let d=null; const cur=c.cur!=null?c.nodes[c.cur]:null; if(cur&&cur.e)d=cur.e;
      if(!d){const es=tasks.filter(t=>t.st!=='已完成'&&t.st!=='暫停'&&t.e).map(t=>t.e).sort(); d=es[0]||null;}
      if(d)R.D.push({short:short,d:d,rk:rk});
      const ev=[];
      tasks.forEach(t=>{if(t.st!=='已完成'&&t.st!=='暫停'&&t.e&&t.e>=rep&&t.e<=win)ev.push({n:String(t.nf||t.n).split('\n')[0],d:t.e});});
      (c.nodes||[]).forEach(n=>{if(n.pred&&n.e&&n.e>=rep&&n.e<=win)ev.push({n:n.tp.name,d:n.e});});
      if(ev.length){ev.sort((a,b)=>a.d<b.d?-1:(a.d>b.d?1:0));R.E.push({short:short,ev:ev,rk:rk});}
    }
    const open=tasks.filter(t=>t.st!=='已完成'&&t.st!=='暫停');
    if(lines.length||open.length)projInfo.push({inst:inst,short:short,row:rl,rk:rk,open:open,tasks:tasks,act:act});
  });
  const cmp=(a,b)=>(a.rk.tier-b.rk.tier)||(a.rk.k<b.rk.k?-1:(a.rk.k>b.rk.k?1:0))||String(a.short).localeCompare(String(b.short),'zh-Hant');
  const cells={};
  Object.keys(rowsBy).forEach(k=>{const R=rowsBy[k], r=R.row;
    R.F=mergeBy(R.F,(a,b)=>{a.lines=a.lines.concat(b.lines);}); R.D=mergeBy(R.D,(a,b)=>{if(b.d<a.d)a.d=b.d;}); R.E=mergeBy(R.E,(a,b)=>{a.ev=a.ev.concat(b.ev).sort((x,y)=>x.d<y.d?-1:(x.d>y.d?1:0));});
    R.F.forEach(p=>{const m={},out=[];p.lines.forEach(l=>{if(!l.red&&/-已完成$/.test(l.t)){if(m[l.t]){m[l.t].n+=l.n;return;}m[l.t]=l;}out.push(l);});p.lines=out;});
    R.F.sort(cmp); R.D.sort(cmp); R.E.sort(cmp);
    const f=[]; R.F.forEach((p,i)=>{f.push(RUN((i?'\n':'')+'▶'+p.short+'\n',null,true)); p.lines.forEach((l,j)=>f.push(RUN(l.t+(l.n>1?' ×'+l.n:'')+(j<p.lines.length-1?'\n':''),l.red?'red':null,false)));});
    cells['F'+r]=f;
    cells['D'+r]=R.D.length?[RUN(R.D.map(x=>x.short+'：'+mdS(x.d)).join('\n'))]:[];
    cells['E'+r]=R.E.length?[RUN(R.E.map(x=>'▶'+x.short+'\n'+x.ev.map(e=>e.n+'（'+mdS(e.d)+'）').join('\n')).join('\n'))]:[];
    cells['C'+r]=recolorC(ctx.L.cm['C'+r],R.act);
  });
  return {cells:cells,proj:projInfo,rowsBy:rowsBy};
}
function mergeBy(list,fn){const m={},out=[];list.forEach(x=>{const k=x.short;if(m[k]){const a=m[k];if((x.rk.tier-a.rk.tier)<0||(x.rk.tier===a.rk.tier&&x.rk.k<a.rk.k))a.rk=x.rk;fn(a,x);return;}const c=Object.assign({},x);if(c.lines)c.lines=c.lines.slice();if(c.ev)c.ev=c.ev.slice();m[k]=c;out.push(c);});return out;}
function recolorC(cell,act){
  const t0=cell?txt(cell.runs):''; if(!t0.trim())return cell?cell.runs:[];
  const names=[]; act.forEach(t=>{names.push(String(t.nf||t.n||'').split('\n')[0]); if(t.stpN)names.push(t.stpN);});
  const L=t0.split('\n'), out=[];
  L.forEach((ln,i)=>{const core=ln.replace(/^\s*[▶]?\s*\d*\s*[.、．]?\s*/,'').split(/>>>|＞＞|-->/)[0];
    const hit=core.trim().length>=2&&names.some(n=>{const a=norm(core),b=norm(n);return (a.length>=3&&b.indexOf(a)>=0)||(b.length>=3&&a.indexOf(b)>=0)||dice(core,n)>=0.5;});
    out.push(RUN(ln+(i<L.length-1?'\n':''),hit?'blue':'grey',false));});
  return out;
}
function annotate(runs,ctx){
  /* 之後才完成的，補「→ M/D 完成」 */
  let cur=null; return (runs||[]).map(r=>{
    const segs=String(r.t).split('\n').map(s=>{const z=s.trim();
      if(z.indexOf('▶')===0){cur=ctx.instByShort(z.slice(1).trim());return s;}
      const m=/^(.+?)-(進行中|逾期|等待中|未開始)（預計\d{1,2}\/\d{1,2}/.exec(z);
      if(!m||z.indexOf('→')>=0||!cur)return s;
      const t=cur.tasks.filter(x=>String(x.nf||x.n||'').split('\n')[0]===m[1])[0];
      if(t&&t.st==='已完成'&&finOf(t))return s.replace(/\s*$/,'')+' → '+mdS(finOf(t))+' 完成';
      return s;});
    return Object.assign({},r,{t:segs.join('\n')});});
}
function fixedB4(ctx,res){
  const P=ctx.P, list=res.proj.filter(p=>p.open.length).slice().sort((a,b)=>(a.rk.tier-b.rk.tier)||(a.rk.k<b.rk.k?-1:1));
  const L=[mdS(P.rep)+' 手上案子：'];
  list.slice(0,8).forEach((p,i)=>{
    const ents=[]; p.tasks.forEach(t=>WR().parseWR(t).forEach(e=>{if(!e.est&&inP(e.date,P))ents.push(e);}));
    ents.sort((a,b)=>a.date<b.date?-1:1); const last=ents[ents.length-1];
    const ov=p.open.filter(t=>t.st==='逾期'&&t.e).map(t=>t.e).sort()[0];
    const nx=p.open.filter(t=>t.e).map(t=>t.e).sort()[0];
    const what=last?last.text:(p.open[0]?String(p.open[0].nf||p.open[0].n).split('\n')[0]+' '+p.open[0].st:'');
    L.push((i+1)+'. '+p.short+'：'+what+(ov?'（已過 '+mdS(ov)+'）':(nx?'（'+mdS(nx)+'）':'')));
  });
  const done=res.proj.filter(p=>p.act.some(t=>t.st==='已完成'&&inP(finOf(t),P))).map(p=>p.short);
  const over=res.proj.filter(p=>p.open.some(t=>t.st==='逾期')).map(p=>p.short);
  L.push(''); L.push('總結回報：'+(done.length?'本週完成 '+done.slice(0,10).join('、')+'。':'本週沒有完成的項目。')+(over.length?'要注意 '+over.slice(0,8).join('、')+' 已逾期':''));
  return L.join('\n');
}

/* ---------- AI ---------- */
function mask(s){try{return window.V9&&V9.maskText?V9.maskText(s).text:s;}catch(e){return s;}}
function aiPayload(ctx,res){
  const P=ctx.P, prev=ctx.prevB4||'';
  const proj=res.proj.slice().sort((a,b)=>(a.rk.tier-b.rk.tier)||(a.rk.k<b.rk.k?-1:1)).slice(0,30).map((p,i)=>({
    id:'P'+(i+1), 短名:p.short, 週報列:p.row,
    子任務:p.tasks.filter(t=>p.act.indexOf(t)>=0||p.open.indexOf(t)>=0).slice(0,8).map(t=>({名稱:mask(String(t.nf||t.n).split('\n')[0].slice(0,40)),狀態:t.st,預計:mdS(t.e),進度:Math.round(+t.g||0)+'%',
      本期回報:WR().parseWR(t).filter(e=>!e.est&&inP(e.date,P)).map(e=>mdS(e.date)+' '+mask(e.text+(e.more.length?' '+e.more.join(' '):'')).slice(0,120))}))}));
  const need={}; res.proj.forEach(p=>{if(p.needName)need[p.inst.key]=1;});
  const names={}; let k=0; const ids={};
  res.proj.forEach(p=>{if(need[p.inst.key]){k++;names['N'+k]=mask(baseName(p.inst.name));ids['N'+k]=p.inst.key;}});
  const user={回報日期:P.rep,本期:P.s+' ~ '+P.e,上一頁B4:mask(prev),專案:proj,names:names};
  const sys='你是行銷部專員的週報助理。用繁體中文，照「上一頁B4」的寫法、語氣和長度，寫這一期的 B4。\n'
   +'格式：第一行「'+mdS(P.rep)+' 手上案子：」；接著 6～8 行編號清單，每行「專案短名：目前狀況」，逾期的在句尾加（已過 M/D），有到期日的加（M/D）；小事可以合併成一行。空一行後寫「總結回報：本週完成…。要注意…」。\n'
   +'規則：只根據提供的資料，不要編造人名、日期或結果；沿用上一頁清單裡還在進行的項目並更新狀況，已完成或結案的拿掉，新的補上；[信箱]、[電話] 這類遮罩照抄。\n'
   +'另外替 names 裡每個專案取一個 12 字以內的週報短名（去掉年月、類別、日期），沒有就回空物件。\n'
   +'只回傳 JSON：{"b4":"…","names":{"N1":"…"}}';
  return {P:{sys:sys,user:JSON.stringify(user,null,1)},ids:ids};
}

/* ---------- 寫回 xlsx ---------- */
const COLOR={red:'<color rgb="FFFF0000"/>',blue:'<color theme="3" tint="0.249977111117893"/>',grey:'<color theme="0" tint="-0.1499984740745262"/>'};
function runsXml(runs,font){
  const rs=(runs||[]).filter(r=>r.t!=='');
  if(!rs.length)return '';
  return rs.map(r=>'<r><rPr>'+(r.b?'<b/>':'')+'<sz val="12"/>'+(COLOR[r.c]||'<color theme="1"/>')+'<rFont val="'+X().xmlEsc(font)+'"/><family val="2"/><charset val="136"/></rPr><t xml:space="preserve">'+X().xmlEsc(r.t)+'</t></r>').join('');
}
function cellXmlR(addr,s,runs,font){
  const body=runsXml(runs,font), sa=s?' s="'+s+'"':'';
  return body?'<c r="'+addr+'"'+sa+' t="inlineStr"><is>'+body+'</is></c>':'<c r="'+addr+'"'+sa+'/>';
}
function setCell(xml,addr,cxml){
  const col=addr.match(/^[A-Z]+/)[0], row=+addr.match(/\d+$/)[0];
  const R=X().findRow(xml,row);
  if(!R){ /* 插一列 */
    const rows=[];const re=/<row r="(\d+)"/g;let m;while((m=re.exec(xml)))rows.push({r:+m[1],i:m.index});
    const nx=rows.filter(x=>x.r>row)[0]; const rx='<row r="'+row+'">'+cxml+'</row>';
    if(nx)return xml.slice(0,nx.i)+rx+xml.slice(nx.i);
    return xml.replace('</sheetData>',rx+'</sheetData>').replace(/<sheetData\s*\/>/,'<sheetData>'+rx+'</sheetData>');
  }
  let t=R.text; const cells=X().cellsIn(t), ex=cells.filter(c=>c.col===col)[0];
  if(ex)t=t.replace(ex.text,cxml);
  else{ const after=cells.filter(c=>X().colNum(c.col)>X().colNum(col))[0];
    if(after)t=t.replace(after.text,cxml+after.text); else if(/\/>$/.test(t)&&!/<\/row>$/.test(t))t=t.replace(/\/>$/,'>'+cxml+'</row>'); else t=t.replace(/<\/row>$/,cxml+'</row>'); }
  return xml.slice(0,R.start)+t+xml.slice(R.end);
}
function setRowHt(xml,row,ht){
  const R=X().findRow(xml,row); if(!R)return xml;
  let open=R.text.match(/^<row\b[^>]*>/)[0], nw=open.replace(/\sht="[^"]*"/,'').replace(/\scustomHeight="[^"]*"/,'');
  nw=nw.replace(/^<row\b/,'<row').replace(/(\/?)>$/,' ht="'+ht+'" customHeight="1"$1>');
  return xml.slice(0,R.start)+R.text.replace(open,nw)+xml.slice(R.end);
}
function visLines(s,w){let n=0;String(s).split('\n').forEach(l=>{let u=0;for(const ch of l)u+=(ch.charCodeAt(0)>255?2.1:1.05);n+=Math.max(1,Math.ceil(u/Math.max(10,w-2)));});return n;}
function colW(xml,col){const n=X().colNum(col);let w=null;(xml.match(/<col\b[^>]*>/g)||[]).forEach(c=>{const a=+attr(c,'min'),b=+attr(c,'max');if(n>=a&&n<=b&&w==null)w=+attr(c,'width');});return w||12;}
function sheetXmlFor(ctx,cells){
  let x=ctx.L.xml;
  x=x.replace(/<drawing\b[^>]*\/>/g,'').replace(/<legacyDrawing\b[^>]*\/>/g,'').replace(/<picture\b[^>]*\/>/g,'')
     .replace(/<tableParts\b[\s\S]*?<\/tableParts>/g,'').replace(/<tableParts\b[^>]*\/>/g,'').replace(/<hyperlinks>[\s\S]*?<\/hyperlinks>/g,'')
     .replace(/<oleObjects>[\s\S]*?<\/oleObjects>/g,'').replace(/<controls>[\s\S]*?<\/controls>/g,'').replace(/<legacyDrawingHF\b[^>]*\/>/g,'');
  x=x.replace(/<sheetView\b([^>]*?)\s*tabSelected="[^"]*"/,'<sheetView$1').replace(/<sheetView\b/,'<sheetView tabSelected="1"');
  const font=ctx.font;
  Object.keys(cells).forEach(a=>{const o=ctx.L.cm[a]; x=setCell(x,a,cellXmlR(a,o?o.s:(ctx.colStyle[a.match(/^[A-Z]+/)[0]]||null),cells[a],font));});
  /* 列高 */
  const W={}; ['C','D','E','F','G','H','I'].forEach(c=>W[c]=colW(x,c));
  ctx.L.rows.forEach(r=>{let mx=1;['C','D','E','F','G','H','I'].forEach(c=>{const v=cells[c+r.row]?txt(cells[c+r.row]):(ctx.L.cm[c+r.row]?txt(ctx.L.cm[c+r.row].runs):''); if(v)mx=Math.max(mx,visLines(v,W[c]));});
    x=setRowHt(x,r.row,Math.min(409,Math.max(32,Math.round(mx*16.5+10))));});
  if(cells['B'+ctx.L.b4]){const wsum=['B','C','D','E','F'].reduce((s,c)=>s+colW(x,c),0); x=setRowHt(x,ctx.L.b4,Math.min(409,Math.max(60,Math.round(visLines(txt(cells['B'+ctx.L.b4]),wsum)*16.5+16))));}
  return x;
}
function mapSheetXml(ctx){
  const rows=[['類別','放在週報哪一列','怎麼對上的','','專案（工作進度表）','週報上的名稱']];
  Object.keys(ctx.catMap).sort().forEach(k=>{const v=ctx.catMap[k];rows.push([k,v.row,v.src||'']);});
  const nm=Object.keys(ctx.nameMap).sort(); nm.forEach((k,i)=>{const r=rows[i+1]||(rows[i+1]=['','','']); r[3]='';r[4]=k;r[5]=ctx.nameMap[k];});
  const x=X().xmlEsc, cl=X().colLetter;
  const sd=rows.map((r,i)=>'<row r="'+(i+1)+'">'+r.map((v,j)=>v?'<c r="'+cl(j)+(i+1)+'" t="inlineStr"><is><t xml:space="preserve">'+x(v)+'</t></is></c>':'').join('')+'</row>').join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    +'<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/><cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="30" customWidth="1"/><col min="3" max="3" width="16" customWidth="1"/><col min="4" max="4" width="3" customWidth="1"/><col min="5" max="5" width="48" customWidth="1"/><col min="6" max="6" width="26" customWidth="1"/></cols>'
    +'<sheetData>'+sd+'</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';
}
async function buildBook(ctx,cells){
  const B=ctx.B, T=Object.assign({},B.texts), drop={};
  const sheetX=sheetXmlFor(ctx,cells);
  const newName=ctx.sheetName;
  let wb=T['xl/workbook.xml'], rels=T['xl/_rels/workbook.xml.rels'], ct=T['[Content_Types].xml'];
  const absT=Object.keys(B.rels).some(k=>/^\//.test(B.rels[k].raw||''));
  const nums=B.items.map(e=>{const m=e.name.match(/^xl\/worksheets\/sheet(\d+)\.xml$/);return m?+m[1]:0;});
  let nextN=Math.max.apply(null,nums.concat([0]))+1, rmax=0; Object.keys(B.rels).forEach(k=>{const m=/(\d+)$/.exec(k);if(m)rmax=Math.max(rmax,+m[1]);});
  let smax=0; B.sheets.forEach(s=>{smax=Math.max(smax,s.sid||0);});
  const pre=(/<sheet\b[^>]*?\s(\w+):id="/.exec(wb)||[])[1]||'r';
  const nsDecl=new RegExp('xmlns:'+pre+'=').test(wb.slice(0,wb.indexOf('<sheets')))?'':' xmlns:'+pre+'="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  function addSheet(name,xml,first){
    const path='xl/worksheets/sheet'+(nextN++)+'.xml', rid='rId'+(++rmax), sid=++smax;
    T[path]=xml; drop['+'+path]=1;
    rels=rels.replace('</Relationships>','<Relationship Id="'+rid+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="'+(absT?'/'+path:path.replace(/^xl\//,''))+'"/></Relationships>');
    ct=ct.replace('</Types>','<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
    const tag='<sheet'+nsDecl+' name="'+X().xmlEsc(name).replace(/"/g,'&quot;')+'" sheetId="'+sid+'" '+pre+':id="'+rid+'"/>';
    if(first)wb=wb.replace(/<sheets>/,'<sheets>'+tag); else wb=wb.replace('</sheets>',tag+'</sheets>');
    return path;
  }
  if(ctx.redo){
    const s0=B.sheets[0]; T[s0.path]=sheetX;
    wb=wb.replace(s0.tag,s0.tag.replace(/\sname="[^"]*"/,' name="'+X().xmlEsc(newName).replace(/"/g,'&quot;')+'"'));
  }else{
    const old=B.sheets[0]; if(T[old.path])T[old.path]=T[old.path].replace(/(<sheetView\b[^>]*?)\s*tabSelected="[^"]*"/,'$1');
    addSheet(newName,sheetX,true);
    wb=wb.replace(/localSheetId="(\d+)"/g,(m,d)=>'localSheetId="'+(+d+1)+'"');
    wb=wb.replace(/<workbookView\b[^>]*>/,m=>m.replace(/\sactiveTab="\d+"/,'').replace(/\sfirstSheet="\d+"/,'').replace(/<workbookView\b/,'<workbookView activeTab="0" firstSheet="0"'));
    let app=T['docProps/app.xml'];
    if(app){const m=/(<TitlesOfParts>\s*<vt:vector size=")(\d+)(" baseType="lpstr">)/.exec(app);
      if(m){app=app.replace(m[0],m[1]+(+m[2]+1)+m[3]+'<vt:lpstr>'+X().xmlEsc(newName)+'</vt:lpstr>');
        app=app.replace(/(<vt:lpstr>(?:工作表|Worksheets)<\/vt:lpstr>\s*<\/vt:variant>\s*<vt:variant>\s*<vt:i4>)(\d+)(<\/vt:i4>)/,(z,a,b,c)=>a+(+b+1)+c); T['docProps/app.xml']=app;}}
  }
  /* 〈週報對照〉 */
  const ms=mapSheetXml(ctx), msh=B.sheets.filter(s=>s.name==='週報對照')[0];
  if(msh)T[msh.path]=ms; else addSheet('週報對照',ms,false);
  /* calcChain 交給 Excel 重算 */
  if(T['xl/calcChain.xml']){drop['-xl/calcChain.xml']=1; rels=rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g,''); ct=ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/g,'');}
  T['xl/workbook.xml']=wb; T['xl/_rels/workbook.xml.rels']=rels; T['[Content_Types].xml']=ct;
  const out=[], orig={}; B.items.forEach(e=>orig[e.name]=e);
  const names=B.items.map(e=>e.name).filter(n=>!drop['-'+n]).concat(Object.keys(drop).filter(k=>k[0]==='+').map(k=>k.slice(1)));
  for(const n of names){
    const e=orig[n], changed=T[n]!=null&&(!e||T[n]!==B.texts[n]);
    if(e&&!changed){out.push(e);continue;}
    const u8=TE.encode(T[n]), z=await X().deflate(u8);
    out.push({name:n,method:z?8:0,crc:X().crc32(u8),data:z||u8,usize:u8.length,mtime:e?e.mtime:0,mdate:e?e.mdate:0x21});
  }
  return X().writeZip(out);
}

/* ---------- 主流程 ---------- */
let CTX=null;
async function start(opts){
  opts=opts||{};
  if(!(window.APP&&APP.src&&FULL&&FULL.t&&FULL.t.length)){alert('請先載入工作進度表。');return;}
  const f=await getFile(!!opts.force); if(!f)return;
  let B; try{B=await openBook(f.bytes);}catch(e){alert('讀不到這份週報檔：'+e.message);return;}
  const weeks=B.sheets.filter(s=>WEEKRE.test(s.name));
  const L0=weeks[0]&&layoutOf(B,weeks[0]);
  if(!L0||B.sheets[0]!==weeks[0]){alert('這個檔案裡沒有看得懂的週報頁。\n需要：最前面一頁的名稱是「MMDD-MMDD」，而且有一列 B 欄寫「專案」的標題。\n\n可以按【重設週報】換一份檔案。');return;}
  const y=yesterday(); let base=weeks[0], redo=false;
  const e0=endOf(base.name,L0);
  if(!opts.P&&e0&&e0>=y){
    if(!weeks[1]){alert('最前面那頁「'+base.name+'」已經包含昨天，沒有更早的週報可以當基礎。');return;}
    if(!confirm('最前面那頁「'+base.name+'」已經包含昨天。\n要重做最前面那一頁嗎？（會用再前一頁「'+weeks[1].name+'」當基礎）'))return;
    redo=true;
  }
  const prevSh=redo?weeks[1]:weeks[0], prevL=redo?layoutOf(B,weeks[1]):L0;
  const pe=endOf(prevSh.name,prevL)||addD(y,-7);
  const P=opts.P||{s:addD(pe,1),e:y,rep:TDY()};
  if(P.s>P.e){alert('期間不對：'+P.s+' ～ '+P.e);return;}
  const ctx=CTX={B:B,file:f,L:L0,prevL:prevL,redo:redo,P:P,sheetName:nameOfPeriod(P.s,P.e)};
  if(!redo&&B.sheets.some(s=>s.name===ctx.sheetName)){alert('檔案裡已經有「'+ctx.sheetName+'」這一頁了。');return;}
  /* 字型與欄樣式 */
  ctx.font=((L0.xml.match(/<rFont val="([^"]+)"/)||[])[1])||(((B.texts['xl/styles.xml']||'').match(/<font>[\s\S]*?<name val="([^"]+)"/)||[])[1])||'微軟正黑體';
  ctx.font=unesc(ctx.font); ctx.colStyle={};
  /* 對照 */
  const MS=readMapSheet(B); const labels=L0.rows.map(r=>r.label);
  const hist=historyShorts(B,L0);
  const instAll=F().instances();
  const catMap={}, guessed=[], cats={}; instAll.forEach(i=>{if(i.cat)cats[i.cat]=1;}); ((APP.opts&&APP.opts.cat)||[]).forEach(c=>{cats[c]=1;});
  Object.keys(cats).forEach(c=>{
    if(MS.cat[c]&&labels.indexOf(MS.cat[c].row)>=0){catMap[c]={row:MS.cat[c].row,src:MS.cat[c].src||'你確認過'};return;}
    let r=labels.filter(l=>norm(l)===norm(c))[0]; if(r){catMap[c]={row:r,src:'同名'};return;}
    r=labels.filter(l=>{const a=norm(l),b=norm(c);return a&&b&&(a.indexOf(b)===0||b.indexOf(a)===0);})[0]; if(r){catMap[c]={row:r,src:'開頭相同'};return;}
  });
  /* 專案短名（〈週報對照〉→ 以前的週報 → AI／自動） */
  const nameMap=Object.assign({},MS.name), shortOf={}, rowOfInst={};
  instAll.forEach(i=>{
    if(nameMap[i.name]){shortOf[i.key]=nameMap[i.name];return;}
    let best=null,bs=0; const bn=baseName(i.name), mo=monthOf(i.name);
    hist.forEach(h=>{let d=dice(h.short,bn); const hm=/(\d{1,2})月/.exec(h.short); if(hm&&mo)d+=(+hm[1]===mo?0.15:-0.25); if(d>bs){bs=d;best=h;}});
    const hasMo=best&&mo&&new RegExp('(^|\\D)'+mo+'月').test(best.short);
    if(best&&(bs>=0.42||(hasMo&&bs>=0.3))){shortOf[i.key]=best.short; rowOfInst[i.key]=best.row;}
  });
  /* 以前週報的列學類別 */
  const vote={}; instAll.forEach(i=>{const r=rowOfInst[i.key]; if(r&&i.cat){(vote[i.cat]=vote[i.cat]||{})[r]=(vote[i.cat][r]||0)+1;}});
  Object.keys(cats).forEach(c=>{ if(catMap[c]||!vote[c])return; const r=Object.keys(vote[c]).sort((a,b)=>vote[c][b]-vote[c][a])[0]; catMap[c]={row:r,src:'你以前的週報'}; });
  /* 季活動：看名稱裡的 Q 幾 */
  const qRow=i=>{const m=/Q([1-4])/i.exec(i.name);return m?labels.filter(l=>norm(l)==='q'+m[1])[0]:null;};
  ctx.rowOf=inst=>{
    if(rowOfInst[inst.key]&&labels.indexOf(rowOfInst[inst.key])>=0)return rowOfInst[inst.key];
    if(/季活動/.test(inst.cat||'')){const q=qRow(inst); if(q)return q;}
    const m=catMap[inst.cat]; if(m)return m.row;
    let best=null,bs=-1; labels.forEach(l=>{const d=dice(l,inst.cat||'');if(d>bs){bs=d;best=l;}});
    if(best&&inst.cat&&!guessed.some(g=>g.cat===inst.cat)){guessed.push({cat:inst.cat,row:best}); catMap[inst.cat]={row:best,src:'系統猜的'};}
    return best;
  };
  const needName={};
  ctx.shortOf=inst=>{ if(shortOf[inst.key])return shortOf[inst.key]; const s=cleanName(inst.name,inst.cat); if(s.length>14)needName[inst.key]=1; return s; };
  ctx.instByShort=s=>{let best=null,bs=0; instAll.forEach(i=>{const d=dice(ctx.shortOf(i),s);if(d>bs){bs=d;best=i;}}); return bs>=0.6?best:null;};
  ctx.catMap=catMap; ctx.nameMap=nameMap; ctx.guessed=guessed; ctx.shortMap=shortOf;
  ctx.prevB4=txt((prevL.cm['B'+prevL.b4]||{}).runs);
  /* 產生 */
  const res=compute(ctx); res.proj.forEach(p=>{p.needName=!!needName[p.inst.key];});
  ctx.res=res;
  const cells=Object.assign({},res.cells);
  const hdr=L0.hdr, ccol=c=>c+hdr;
  cells[ccol('E')]=[RUN('下週進度說明('+mdS(P.rep)+'報告)')];
  const pn=[ctx.sheetName]; for(let k=0;k<3;k++){const c=prevL.cm[['F','G','H'][k]+prevL.hdr]; pn.push(c?txt(c.runs):'');}
  ['F','G','H','I'].forEach((c,k)=>{cells[c+hdr]=[RUN(pn[k]||'')];});
  L0.rows.forEach(r=>{const pr=prevL.rows.filter(x=>x.label===r.label)[0];
    ['G','H','I'].forEach((c,k)=>{const src=pr?prevL.cm[['F','G','H'][k]+pr.row]:null; cells[c+r.row]=annotate(src?src.runs:[],ctx);});});
  if(L0.rep)cells['B'+L0.rep]=[RUN('回報日期：'+P.rep.replace(/-/g,'/'))];
  cells['B'+L0.b4]=[RUN(fixedB4(ctx,res))];
  ctx.cells=cells; ctx.saved=null; ctx.edited={};
  /* 草稿 */
  const dk=f.name+'|'+ctx.sheetName, dr=lsGet(LSD);
  if(dr&&dr.key===dk&&dr.cells){Object.keys(dr.cells).forEach(a=>{cells[a]=dr.cells[a];ctx.edited[a]=1;}); ctx.draftAt=dr.at;}
  ctx.dkey=dk;
  openEditor(ctx);
  runAI(ctx,false);
}
async function runAI(ctx,force){
  const st=()=>$('#v17AiSt');
  if(ctx.edited['B'+ctx.L.b4]&&!force){if(st())st().textContent='B4 用的是你上次儲存的草稿';return;}
  const pl=aiPayload(ctx,ctx.res); ctx.sent=pl.P.user;
  const cfg=window.V9&&V9.aiCfg?V9.aiCfg():null, key=cfg&&(cfg.keys[cfg.provider]||'').trim();
  if(!cfg||!key||!V9.callAI){ctx.aiNote='沒有設定 AI key，B4 先用固定格式。到甘特圖「交辦轉任務（AI）」設定 key 後，可以按「🔄 B4 重新產生」。'; if(st())st().textContent=ctx.aiNote; paintB4(ctx); return;}
  if(st())st().textContent='AI 撰寫 B4 中…（約 10～60 秒，可以先改其他格）';
  const my=ctx.aiSeq=(ctx.aiSeq||0)+1;
  try{
    const r=await V9.callAI(cfg,pl.P,{timeout:90000,lantern:'AI 撰寫週報 B4…'});
    if(CTX!==ctx||ctx.aiSeq!==my)return;
    const j=r.res||{}; let b4=String(j.b4||'').trim();
    if(b4){ctx.cells['B'+ctx.L.b4]=[RUN(b4)]; delete ctx.edited['B'+ctx.L.b4];}
    const nm=j.names||{}; let changed=false;
    Object.keys(nm).forEach(k=>{const key2=pl.ids[k], v=String(nm[k]||'').trim(); if(key2&&v&&v.length<=20){ctx.shortMap[key2]=v; const ins=F().instByKey(key2); if(ins)ctx.nameMap[ins.name]=v; changed=true;}});
    if(changed){const res=compute(ctx); ctx.res=res; Object.keys(res.cells).forEach(a=>{if(!ctx.edited[a])ctx.cells[a]=res.cells[a];}); paintAll(ctx);}
    if(st())st().textContent='B4 由 '+(r.model||'AI')+' 撰寫'+(r.switched?'（原型號忙碌，已自動改用）':'')+'，可以直接改';
    paintB4(ctx);
  }catch(e){
    if(CTX!==ctx)return;
    const why=(window.V9&&V9.plainErr)?V9.plainErr(e,cfg.provider):String(e&&e.message||e);
    if(st())st().textContent='AI 沒有成功，B4 先用固定格式：'+why;
    paintB4(ctx);
  }
}

/* ---------- 編輯畫面（像 Excel） ---------- */
const CSSC={red:'#FF0000',blue:'#2F5597',grey:'#A6A6A6'};
function runsHTML(runs){return (runs||[]).map(r=>{const st=(r.c&&CSSC[r.c]?'color:'+CSSC[r.c]+';':'')+(r.b?'font-weight:700;':''); const h=esc(r.t).replace(/\n/g,'<br>');
  return st?'<span data-c="'+(r.c||'')+'" style="'+st+'">'+h+'</span>':h;}).join('');}
function colorKey(css){
  const m=/rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(css||''); let R,G,B;
  if(m){R=+m[1];G=+m[2];B=+m[3];}else{const h=/#([0-9a-f]{6})/i.exec(css||''); if(!h)return null; R=parseInt(h[1].slice(0,2),16);G=parseInt(h[1].slice(2,4),16);B=parseInt(h[1].slice(4,6),16);}
  const P={red:[255,0,0],blue:[47,85,151],grey:[166,166,166],k:[40,40,40]}; let best='k',bd=1e9;
  Object.keys(P).forEach(k=>{const p=P[k],d=(p[0]-R)**2+(p[1]-G)**2+(p[2]-B)**2;if(d<bd){bd=d;best=k;}});
  return best==='k'?null:best;
}
function domRuns(el){
  const out=[]; const push=(t,c,b)=>{if(!t)return;const L=out[out.length-1];if(L&&L.c===c&&L.b===b)L.t+=t;else out.push({t:t,c:c,b:b});};
  const walk=(n,c,b)=>{
    if(n.nodeType===3){push(n.nodeValue.replace(/ /g,' '),c,b);return;} if(n.nodeType!==1)return;
    const tg=n.tagName; if(tg==='BR'){push('\n',c,b);return;}
    let cc=c,bb=b; const s=n.style;
    if(n.hasAttribute&&n.hasAttribute('data-c'))cc=n.getAttribute('data-c')||null;
    if(s&&s.color)cc=colorKey(s.color); if(tg==='FONT'&&n.getAttribute('color'))cc=colorKey(n.getAttribute('color'));
    if(tg==='B'||tg==='STRONG')bb=true; if(s&&s.fontWeight){bb=(s.fontWeight==='bold'||+s.fontWeight>=600);}
    if((tg==='DIV'||tg==='P')&&out.length&&!/\n$/.test(out[out.length-1].t))push('\n',c,b);
    Array.prototype.forEach.call(n.childNodes,k=>walk(k,cc,bb));
  };
  Array.prototype.forEach.call(el.childNodes,k=>walk(k,null,false));
  if(out.length){const L=out[out.length-1]; L.t=L.t.replace(/\n$/,''); if(!L.t)out.pop();}
  return out;
}
const COLS=['B','C','D','E','F','G','H','I'], CW={B:150,C:250,D:170,E:250,F:330,G:280,H:280,I:280};
function openEditor(ctx){
  closeEditor();
  const L=ctx.L, P=ctx.P;
  const back=document.createElement('div'); back.className='v17-wkb'; back.id='v17WkEd';
  const rowsShown=[L.b4,L.hdr].concat(L.rows.map(r=>r.row)).concat(L.rep?[L.rep]:[]);
  const TW=44+COLS.reduce((a,c)=>a+CW[c],0);
  let g='<table class="v17-g" style="width:'+TW+'px"><colgroup><col style="width:44px">'+COLS.map(c=>'<col style="width:'+CW[c]+'px">').join('')+'</colgroup><thead><tr><th></th>'+COLS.map(c=>'<th>'+c+'</th>').join('')+'</tr></thead><tbody>';
  rowsShown.forEach(r=>{
    g+='<tr class="'+(r===L.b4?'b4':(r===L.hdr?'rh':''))+'"><th>'+r+'</th>';
    if(r===L.b4){g+=cellTd(ctx,'B'+r,5)+'<td class="na" colspan="3"></td>';}
    else if(r===L.rep){g+=cellTd(ctx,'B'+r,1)+'<td class="na" colspan="7"></td>';}
    else COLS.forEach(c=>{g+=cellTd(ctx,c+r,1);});
    g+='</tr>';
  });
  g+='</tbody></table>';
  const gs=ctx.guessed.length?'<div class="v17-ban">⚠ 有 '+ctx.guessed.length+' 個類別是系統猜的，請確認：'+ctx.guessed.map((x,i)=>'<span class="gq">「'+esc(x.cat)+'」→ <select data-gq="'+i+'">'+L.rows.map(r=>'<option'+(r.label===x.row?' selected':'')+'>'+esc(r.label)+'</option>').join('')+'</select><button type="button" data-gok="'+i+'">對</button></span>').join('')+'<span class="mu">（答案記在〈週報對照〉，下次不再問）</span></div>':'';
  back.innerHTML='<div class="v17-wk" role="dialog" aria-modal="true" aria-label="產出週報">'
    +'<div class="hd"><b>✉ 產出週報</b><span class="per">'+esc(ctx.sheetName)+(ctx.redo?'（重做最前面那頁）':'')+'</span><span class="mu">'+esc(P.s)+' ～ '+esc(P.e)+'｜回報日期 '+esc(P.rep.replace(/-/g,'/'))+'｜檔案：'+esc(ctx.file.name)+'</span><span class="sp"></span><button type="button" data-x="1">關閉</button></div>'
    +'<div class="inf"><span id="v17AiSt">準備中…</span><span class="sp"></span><button type="button" class="ln" data-sent="1">看送給 AI 的內容</button><button type="button" class="ln" data-per="1">改期間</button></div>'
    +'<div class="v17-perbox" hidden><label>起 <input type="date" id="v17PS" value="'+P.s+'"></label><label>迄 <input type="date" id="v17PE" value="'+P.e+'"></label><label>回報日期 <input type="date" id="v17PR" value="'+P.rep+'"></label><button type="button" data-perok="1">重新產生</button></div>'
    +'<details class="v17-sent" hidden><summary>送給 AI 的內容（已遮罩）</summary><pre id="v17Sent"></pre></details>'
    +(ctx.draftAt?'<div class="v17-ban dr">已接上次還沒下載的草稿（'+new Date(ctx.draftAt).toLocaleString('zh-TW',{hour12:false})+'）<button type="button" data-ddrop="1">丟掉草稿，重新產生</button></div>':'')+gs
    +'<div class="tb"><span class="addr" id="v17Addr">B'+L.b4+'</span><button type="button" data-fc="red" style="color:#FF0000">A 紅字</button><button type="button" data-fc="blue" style="color:#2F5597">A 藍字</button><button type="button" data-fc="grey" style="color:#A6A6A6">A 灰字</button><button type="button" data-fc="">A 黑字</button><button type="button" data-fb="1"><b>B</b> 粗體</button><span class="mu">選取文字再按；產生時已照原本的規則上好格式</span></div>'
    +'<div class="gw">'+g+'</div>'
    +'<div class="ft"><span class="mu" id="v17SaveSt">還沒儲存</span><span class="sp"></span><button type="button" data-regen="1">🔄 B4 重新產生</button><button type="button" class="sv" data-save="1">💾 儲存</button><button type="button" class="pri" data-dl="1" disabled>下載新的工作紀錄表</button></div></div>';
  document.body.appendChild(back); document.body.classList.add('v17-noscroll');
  back.addEventListener('click',e=>onEd(e,ctx)); back.addEventListener('change',e=>onEdChange(e,ctx));
  back.addEventListener('mousedown',e=>{if(e.target.closest('.tb button'))e.preventDefault();});
  back.addEventListener('input',e=>{const ce=e.target.closest&&e.target.closest('.ce'); if(ce){ctx.edited[ce.dataset.a]=1; ctx.dirty=true; markSave(ctx); draftSoon(ctx);}});
  back.addEventListener('keydown',e=>{const ce=e.target.closest&&e.target.closest('.ce'); if(ce&&e.key==='Enter'&&!e.isComposing){e.preventDefault();document.execCommand('insertLineBreak');} if(e.key==='Escape'){e.preventDefault();askClose(ctx);}});
  back.addEventListener('focusin',e=>{const ce=e.target.closest&&e.target.closest('.ce'); if(ce){const a=$('#v17Addr'); if(a)a.textContent=ce.dataset.a;}});
  try{back.querySelector('[data-save]').focus({preventScroll:true});}catch(e){}
  markSave(ctx);
}
function cellTd(ctx,a,span){return '<td'+(span>1?' colspan="'+span+'"':'')+'><div class="ce" contenteditable="true" spellcheck="false" data-a="'+a+'">'+runsHTML(ctx.cells[a]||(ctx.L.cm[a]||{}).runs||[])+'</div></td>';}
function paintCell(ctx,a){const el=document.querySelector('#v17WkEd .ce[data-a="'+a+'"]'); if(el&&!ctx.edited[a])el.innerHTML=runsHTML(ctx.cells[a]||[]);}
function paintB4(ctx){paintCell(ctx,'B'+ctx.L.b4);}
function paintAll(ctx){Object.keys(ctx.cells).forEach(a=>{if(!ctx.edited[a])paintCell(ctx,a);});}
function collect(ctx){$$('#v17WkEd .ce').forEach(el=>{const a=el.dataset.a; if(ctx.edited[a])ctx.cells[a]=domRuns(el);});}
let DT=null;
function draftSoon(ctx){clearTimeout(DT);DT=setTimeout(()=>{collect(ctx);const o={};Object.keys(ctx.edited).forEach(a=>o[a]=ctx.cells[a]);lsSet(LSD,{key:ctx.dkey,at:Date.now(),cells:o});},800);}
function markSave(ctx){const s=$('#v17SaveSt'), d=document.querySelector('#v17WkEd [data-dl]'); if(!s)return;
  if(ctx.saved&&!ctx.dirty){s.textContent='✓ 已儲存 '+new Date(ctx.saved).toLocaleTimeString('zh-TW',{hour12:false,hour:'2-digit',minute:'2-digit'})+'，可以下載'; if(d)d.disabled=false;}
  else{s.textContent=ctx.saved?'有修改還沒儲存':'還沒儲存（按「儲存」後才能下載）'; if(d)d.disabled=!ctx.saved;}}
function closeEditor(){const b=$('#v17WkEd'); if(b)b.remove(); document.body.classList.remove('v17-noscroll');}
function askClose(ctx){ if(ctx.dirty&&!confirm('有修改還沒儲存，確定要關閉嗎？（草稿會留著，下次產同一期會接上）'))return; closeEditor(); CTX=null; }
function applyGuess(ctx){ /* 類別對照確認後重算 */
  const res=compute(ctx); ctx.res=res; Object.keys(res.cells).forEach(a=>{if(!ctx.edited[a])ctx.cells[a]=res.cells[a];}); paintAll(ctx);
}
function onEdChange(e,ctx){
  const s=e.target.closest('[data-gq]'); if(s){const x=ctx.guessed[+s.dataset.gq]; x.row=s.value; ctx.catMap[x.cat]={row:s.value,src:'你確認過'}; applyGuess(ctx);}
}
async function onEd(e,ctx){
  const t=e.target;
  if(t===e.currentTarget)return;
  if(t.closest('[data-x]')){askClose(ctx);return;}
  const fc=t.closest('[data-fc]'); if(fc){e.preventDefault(); const c=fc.dataset.fc; document.execCommand('styleWithCSS',false,true); document.execCommand('foreColor',false,c?CSSC[c]:'#393130'); const ce=document.activeElement&&document.activeElement.closest&&document.activeElement.closest('.ce'); if(ce){ctx.edited[ce.dataset.a]=1;ctx.dirty=true;markSave(ctx);draftSoon(ctx);} return;}
  if(t.closest('[data-fb]')){e.preventDefault(); document.execCommand('bold'); const ce=document.activeElement&&document.activeElement.closest&&document.activeElement.closest('.ce'); if(ce){ctx.edited[ce.dataset.a]=1;ctx.dirty=true;markSave(ctx);draftSoon(ctx);} return;}
  if(t.closest('[data-sent]')){const d=document.querySelector('#v17WkEd .v17-sent'); d.hidden=!d.hidden; d.open=true; $('#v17Sent').textContent=ctx.sent||'（還沒有送出）'; return;}
  if(t.closest('[data-per]')){const d=document.querySelector('#v17WkEd .v17-perbox'); d.hidden=!d.hidden; return;}
  if(t.closest('[data-perok]')){const s=$('#v17PS').value,en=$('#v17PE').value,r=$('#v17PR').value; if(!s||!en||!r||s>en){alert('起訖日不對。');return;}
    if(ctx.dirty&&!confirm('重新產生會蓋掉還沒儲存的修改，確定嗎？'))return; lsSet(LSD,null); closeEditor(); start({P:{s:s,e:en,rep:r}}); return;}
  if(t.closest('[data-ddrop]')){lsSet(LSD,null); closeEditor(); start({}); return;}
  const gk=t.closest('[data-gok]'); if(gk){const x=ctx.guessed[+gk.dataset.gok]; ctx.catMap[x.cat]={row:x.row,src:'你確認過'}; gk.closest('.gq').classList.add('ok'); gk.textContent='✓'; applyGuess(ctx); return;}
  if(t.closest('[data-regen]')){collect(ctx); if(ctx.edited['B'+ctx.L.b4]&&!confirm('B4 你改過了，重新產生會蓋掉，確定嗎？'))return; delete ctx.edited['B'+ctx.L.b4]; ctx.cells['B'+ctx.L.b4]=[RUN(fixedB4(ctx,ctx.res))]; paintB4(ctx); runAI(ctx,true); return;}
  if(t.closest('[data-save]')){collect(ctx); ctx.saved=Date.now(); ctx.dirty=false; const o={}; Object.keys(ctx.edited).forEach(a=>o[a]=ctx.cells[a]); lsSet(LSD,{key:ctx.dkey,at:Date.now(),cells:o}); markSave(ctx); return;}
  if(t.closest('[data-dl]')){
    if(ctx.dirty){if(!confirm('有修改還沒儲存，要先儲存再下載嗎？'))return; collect(ctx); ctx.saved=Date.now(); ctx.dirty=false; markSave(ctx);}
    await download(ctx); return;}
}
function outName(ctx){
  const n=ctx.file.name.replace(/\.xlsx$/i,''), d=mmdd(ctx.P.rep);
  return (/_\d{4}更新$/.test(n)?n.replace(/_\d{4}更新$/,'_'+d+'更新'):n+'_'+d+'更新')+'.xlsx';
}
async function download(ctx){
  const btn=document.querySelector('#v17WkEd [data-dl]'); if(btn){btn.disabled=true;btn.textContent='產生中…';}
  try{
    ctx.guessed.forEach(x=>{ctx.catMap[x.cat]={row:x.row,src:ctx.catMap[x.cat]&&ctx.catMap[x.cat].src==='你確認過'?'你確認過':'系統猜的'};});
    ctx.res.proj.forEach(p=>{const i=p.inst; if(!ctx.nameMap[i.name])ctx.nameMap[i.name]=ctx.shortOf(i);});
    const cells={}; Object.keys(ctx.cells).forEach(a=>cells[a]=ctx.cells[a]);
    const blob=await buildBook(ctx,cells);
    const u8=new Uint8Array(await blob.arrayBuffer());
    /* 驗證：讀得回來、最前面是新的一頁 */
    const B2=await openBook(u8);
    if(B2.sheets[0].name!==ctx.sheetName)throw new Error('新頁沒有在最前面');
    const L2=layoutOf(B2,B2.sheets[0]); if(!L2)throw new Error('新頁讀不回來');
    const b4a=txt((cells['B'+ctx.L.b4]||[])), b4b=txt((L2.cm['B'+L2.b4]||{}).runs);
    if(b4a.trim()!==b4b.trim())throw new Error('B4 寫入後讀回來不一樣');
    await window.needXLSX(); try{XLSX.read(u8,{type:'array'});}catch(e){throw new Error('檔案格式驗證沒通過（'+e.message+'）');}
    const name=outName(ctx); let saved=false;
    if(window.showSaveFilePicker&&!window.__V17_NOFSA){
      try{const h=await window.showSaveFilePicker({suggestedName:name,startIn:HANDLE||'downloads',types:[{description:'Excel',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}]});
        const w=await h.createWritable(); await w.write(u8); await w.close(); HANDLE=h; await hSet(h); saved=true;}
      catch(e){if(e&&e.name==='AbortError'){if(btn){btn.disabled=false;btn.textContent='下載新的工作紀錄表';}return;}}
    }
    if(!saved){const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([u8],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})); a.download=name; document.body.appendChild(a); a.click(); setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove();},3000); MEM={name:name,bytes:u8};}
    lsSet(LS,{file:name,lastSheet:ctx.sheetName,lastEnd:ctx.P.e,at:Date.now()}); lsSet(LSD,null);
    closeEditor(); CTX=null; if(window.V17paintWeek)window.V17paintWeek();
    alert('✓ 已'+(saved?'存成':'下載')+'「'+name+'」\n'+(ctx.redo?'最前面那頁「'+ctx.sheetName+'」已重做。':'新的一頁「'+ctx.sheetName+'」在最前面。')+(saved?'\n下次產週報會直接用這份。':'\n下次產週報時，請選這份新下載的檔（或按【重設週報】）。'));
  }catch(e){
    console.error(e); alert('產生檔案失敗，沒有下載：'+e.message); if(btn){btn.disabled=false;btn.textContent='下載新的工作紀錄表';}
  }
}
async function reset(){
  HANDLE=null; MEM=null; await hSet(null); lsSet(LS,null);
  if(window.V17paintWeek)window.V17paintWeek();
  const f=await getFile(true); if(!f)return;
  let B; try{B=await openBook(f.bytes);}catch(e){alert('讀不到這份檔案：'+e.message);return;}
  const w=B.sheets.filter(s=>WEEKRE.test(s.name)); const L=w[0]&&layoutOf(B,w[0]);
  if(!L){alert('這個檔案裡沒有看得懂的週報頁（最前面一頁要叫「MMDD-MMDD」，B 欄要有「專案」標題列）。');return;}
  lsSet(LS,{file:f.name,lastSheet:w[0].name,lastEnd:endOf(w[0].name,L),at:Date.now()});
  if(window.V17paintWeek)window.V17paintWeek();
  alert('✓ 週報檔設定為「'+f.name+'」\n最前面一頁是「'+w[0].name+'」。按【產出週報】就會接著產生下一期。');
}
function info(){
  const o=lsGet(LS)||{}; let per='';
  if(o.lastEnd){const s=addD(o.lastEnd,1), e=yesterday(); per=s<=e?mmdd(s)+'–'+mmdd(e):(o.lastSheet+'（已是最新）');}
  return {file:o.file||'',per:per};
}
window.V17WEEK={start:start, reset:reset, info:info};
})();
