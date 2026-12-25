/* home.js——首頁：選色、說明書、進入 */
(()=>{
/* ================================================================
   v13 介面完稿：首頁（選色、說明書、進入）、頂端橫條、說明書副標、
   分頁膠囊、日期分段鈕。只動外觀與「從首頁進入」的流程，不改任何資料功能。
   ================================================================ */
const IMG={"fox": {"sc": "assets/fox-sc.webp", "em": "assets/fox-em.webp"}, "tiger": {"sc": "assets/tiger-sc.webp", "em": "assets/tiger-em.webp"}, "rabbit": {"sc": "assets/rabbit-sc.webp", "em": "assets/rabbit-em.webp"}};
const THEMES=['fox','tiger','rabbit'];
const TNAME={fox:'狐狸配色（復古赤紅）',tiger:'老虎配色（琥珀金）',rabbit:'兔子配色（沉靜暮藍）'};
const DOT={fox:'#AC4338',tiger:'#D99A32',rabbit:'#506A98'};
const MAN={
  dash:{l:'專案總覽',t:'全局進度掌握',q:['目前有哪些專案？','各自進行到哪個階段？']},
  flow:{l:'日曆排程',t:'每日工作安排與執行',q:['今天還能安排多少工作？','新開專案要放哪天？','工作流程要調整嗎？']},
  gantt:{l:'甘特圖',t:'時程管理與任務調度',q:['哪些任務逾期？','協助快速完成，時程如何調整？','新專案如何拆解？']}
};
const root=document.documentElement;
const RM=window.matchMedia?matchMedia('(prefers-reduced-motion: reduce)'):{matches:false};
let man='dash', entering=false;

/* ---------- 建立首頁 ---------- */
const dots=cls=>'<span class="thdots '+cls+'" role="radiogroup" aria-label="選擇配色">'+THEMES.map(k=>
  '<button type="button" class="thdot" data-th="'+k+'" role="radio" aria-label="'+TNAME[k]+'" style="--dc:'+DOT[k]+'">'+({"fox": "<svg aria-hidden=\"true\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"><path d=\"M2 5H22V19H2Z M2 6L12 14L22 6\"/></svg>", "tiger": "<svg aria-hidden=\"true\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"><path d=\"M12 2L21 5V11Q21 18 12 22Q3 18 3 11V5Z M12 7L13 10L16 11L13 12L12 15L11 12L8 11L11 10Z\"/></svg>", "rabbit": "<svg aria-hidden=\"true\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"><path d=\"M16 3A10 10 0 1 0 21 16A10 10 0 0 1 16 3Z\"/></svg>"})[k]+'</button>').join('')+'</span>';
const p=document.createElement('details'); p.id='post'; p.open=true;
p.innerHTML='<summary><span class="pb-l">✉　工作管理系統</span>'+dots('inbar')+'</summary>'
 +'<div id="hall">'+THEMES.map(k=>'<div class="scn" data-k="'+k+'" style="background-image:url('+IMG[k].sc+')"></div>').join('')
 +'<section id="desk"><div class="emb">'+THEMES.map(k=>'<img data-k="'+k+'" src="'+IMG[k].em+'" alt="">').join('')+'</div>'
 +'<h2>工作管理系統</h2><small>✦ WORK MANAGEMENT SYSTEM ✦</small>'+dots('land')
 +'<div class="man"><div class="mtabs" role="tablist" aria-label="系統說明書">'
 +Object.keys(MAN).map(k=>'<button type="button" role="tab" data-man="'+k+'" aria-controls="v13Card">'+MAN[k].l+'</button>').join('')+'</div>'
 +'<div class="mcard" id="v13Card" role="tabpanel"><b class="mt"></b><span class="mq">主要解決的問題・點一下，進入後直接教你做</span><ul></ul></div></div>'
 +'<output></output><button id="enter" type="button"></button><p class="dz">點按鈕選擇工作進度表，或直接把 Excel 拖曳到畫面上</p></section></div>';
document.body.prepend(p); document.body.classList.add('v15-home');
const q=s=>p.querySelector(s), hall=q('#hall'), btn=q('#enter');
const srcInfo=document.getElementById('srcInfo');
const ready=()=>typeof FULL!=='undefined'&&FULL&&FULL.t&&FULL.t.length>0;

/* ---------- 換色（預設狐狸；v19：登入後套用帳號記住的配色，換色會記到〈帳號〉頁） ---------- */
function setTheme(k,quiet){
  if(THEMES.indexOf(k)<0)k='fox';
  root.dataset.theme=k;
  document.querySelectorAll('.thdot').forEach(b=>{const on=b.dataset.th===k;b.setAttribute('aria-checked',on?'true':'false');b.tabIndex=on?0:-1;});
  if(!quiet){try{window.dispatchEvent(new CustomEvent('v19theme',{detail:k}));}catch(e){}}
}
window.V13setTheme=function(k){setTheme(k,true);};
document.addEventListener('keydown',e=>{
  const d=e.target.closest&&e.target.closest('.thdot'); if(!d)return;
  const i=THEMES.indexOf(d.dataset.th), n=e.key==='ArrowRight'||e.key==='ArrowDown'?1:e.key==='ArrowLeft'||e.key==='ArrowUp'?-1:0;
  if(!n)return; e.preventDefault();
  const k=THEMES[(i+n+3)%3]; setTheme(k);
  const nb=d.parentElement.querySelector('[data-th="'+k+'"]'); if(nb)nb.focus();
});
q('.thdots.land').addEventListener('click',e=>{const d=e.target.closest('.thdot');if(d)setTheme(d.dataset.th);});

/* ---------- 場景展開／收合（0.3 秒） ---------- */
function collapse(cb){
  if(!p.open){cb&&cb();return;}
  if(RM.matches||!hall.animate){p.open=false;cb&&cb();return;}
  const h=hall.offsetHeight;
  const a=hall.animate([{height:h+'px',opacity:1},{height:'0px',opacity:0}],{duration:300,easing:'ease-in'});
  a.onfinish=()=>{p.open=false;cb&&cb();};
}
q('summary').addEventListener('click',e=>{
  e.preventDefault();
  const d=e.target.closest('.thdot'); if(d){setTheme(d.dataset.th);return;}
  /* v15：進入系統後不能再回首頁（只換色） */
});

/* ---------- 說明書 ---------- */
function paint(){
  p.querySelectorAll('[data-man]').forEach(b=>{const on=b.dataset.man===man;b.setAttribute('aria-selected',on?'true':'false');b.tabIndex=on?0:-1;});
  const m=MAN[man]; q('.mt').textContent=m.t;
  const QN={dash:[1,2],flow:[3,4,5],gantt:[6,7,8]}[man]||[], PD=window.V16PEND;   /* v16：問題可以點 */
  q('.mcard ul').innerHTML=m.q.map((x,i)=>'<li role="button" tabindex="0" data-v16q="'+QN[i]+'" aria-pressed="'+(!!PD&&PD.q===QN[i])+'"'+(PD&&PD.q===QN[i]?' class="v16-sel"':'')+'>'+('①②③④⑤⑥⑦⑧'.charAt(QN[i]-1))+' '+x+'</li>').join('');
  btn.textContent=PD?('✦　進入'+MAN[PD.view].l+'・開始教學　✦'):'✦　進入專案總覽　✦';
}
q('.mtabs').addEventListener('click',e=>{const b=e.target.closest('[data-man]');if(!b)return;man=b.dataset.man;paint();});
(()=>{const ul=q('.mcard ul'); const pick=li=>{const n=+li.dataset.v16q; window.V16PEND=(window.V16PEND&&window.V16PEND.q===n)?null:{q:n,view:man}; paint();};
  ul.addEventListener('click',e=>{const li=e.target.closest('li[data-v16q]'); if(li)pick(li);});
  ul.addEventListener('keydown',e=>{const li=e.target.closest('li[data-v16q]'); if(li&&(e.key==='Enter'||e.key===' ')){e.preventDefault();pick(li);const n=q('li[data-v16q="'+li.dataset.v16q+'"]');if(n)n.focus();}});})();
q('.mtabs').addEventListener('keydown',e=>{
  const ks=Object.keys(MAN), n=e.key==='ArrowRight'?1:e.key==='ArrowLeft'?-1:0; if(!n)return;
  e.preventDefault(); man=ks[(ks.indexOf(man)+n+ks.length)%ks.length]; paint(); q('[data-man="'+man+'"]').focus();
});

/* ---------- 進入系統：一律先到儀表板 ---------- */
function go(){
  if(entering)return; entering=true;
  document.body.classList.remove('v15-home'); const o=q('output'); if(o){o.textContent='';o.classList.remove('v15-err');}
  const PV=window.V16PEND||null; const t=document.querySelector('#dashTabs [data-v="'+(PV?PV.view:'dash')+'"]'); if(t)t.click();
  collapse(()=>{entering=false;window.scrollTo(0,0);if(t)t.focus({preventScroll:true});
    if(PV){window.V16PEND=null;paint();setTimeout(()=>{try{if(window.V16TOUR)window.V16TOUR(PV.q);}catch(e){console.error(e);}},350);}});
}
btn.addEventListener('click',()=>{if(ready())go();});
/* 載入新檔（大按鈕選檔或拖曳）時，若首頁開著就直接進入 */
let lastSrc=srcInfo?srcInfo.textContent:'';
if(srcInfo)new MutationObserver(()=>{
  const s=srcInfo.textContent, changed=s!==lastSrc; lastSrc=s; paint();
  if(changed&&ready()&&p.open)go();
  later();
}).observe(srcInfo,{childList:true,subtree:true,characterData:true});
/* v15：首頁時載入失敗的訊息顯示在大按鈕上方（系統畫面還沒出現） */
(()=>{const er=document.getElementById('err'); if(!er||!window.MutationObserver)return;
  const show=()=>{const o=q('output'); if(!o)return;
    const on=document.body.classList.contains('v15-home')&&er.style.display!=='none'&&er.textContent.trim();
    o.textContent=on?er.textContent.trim():''; o.classList.toggle('v15-err',!!on);};
  new MutationObserver(show).observe(er,{attributes:true,childList:true,subtree:true,characterData:true});})();

/* ---------- 系統內：分頁膠囊、說明書副標、日期分段鈕 ---------- */
const sub=document.querySelector('.wrap > .sub');
const GTIP_DEF='專案可依「開始日新→舊／名稱」排序 · 點專案列展開子任務 · 雙擊專案名稱可整案改名 · 拖曳長條改日期（放開後可按「復原」或 Ctrl+Z）· 雙擊子任務長條編輯';
let GTIP=(sub&&/拖曳/.test(sub.textContent))?sub.textContent:GTIP_DEF;
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
function curView(){const b=document.querySelector('#dashTabs button.on');return b?b.dataset.v:'dash';}
let lastSub='';
function setSub(){
  if(!sub)return;
  const v=curView(), m=MAN[v]||MAN.dash;
  const html='<b>'+m.t+'</b>｜'+m.q.join('')+(v==='gantt'?'<span class="subtip">'+esc(GTIP)+'</span>':'');
  if(html!==lastSub){lastSub=html;sub.innerHTML=html;}
}
function wrapTabs(){
  const tb=document.getElementById('dashTabs'); if(!tb||tb.querySelector('.tabtrack'))return !!tb;
  const tr=document.createElement('span'); tr.className='tabtrack';
  Array.prototype.slice.call(tb.children).filter(b=>b.matches('button[data-v]')).forEach(b=>tr.appendChild(b));
  tb.insertBefore(tr,tb.firstChild);
  new MutationObserver(()=>{setSub();hlRange();}).observe(tb,{subtree:true,attributes:true,attributeFilter:['class']});
  return true;
}
function presets(){
  const r=(typeof pm30Range==='function')?pm30Range():{from:'',to:''};
  return {all:['',''],pm30:[r.from,r.to]};
}
function wrapRange(){
  const rb=document.getElementById('rangeBar'); if(!rb||rb.querySelector('.rgseg'))return;
  const bs=rb.querySelectorAll('button[data-gr]'); if(!bs.length)return;
  const seg=document.createElement('span'); seg.className='rgseg'; bs[0].parentNode.insertBefore(seg,bs[0]);
  Array.prototype.forEach.call(bs,b=>seg.appendChild(b));
  rb.addEventListener('click',()=>setTimeout(hlRange,0));
  ['gFrom','gTo'].forEach(id=>{const el=document.getElementById(id);if(el){el.addEventListener('change',()=>setTimeout(hlRange,0));el.addEventListener('input',()=>setTimeout(hlRange,0));}});
}
function hlRange(){
  const f=document.getElementById('gFrom'), t=document.getElementById('gTo'); if(!f||!t)return;
  const P=presets();
  document.querySelectorAll('#rangeBar button[data-gr]').forEach(b=>{const r=P[b.dataset.gr];b.classList.toggle('rg-on',!!r&&r[0]===(f.value||'')&&r[1]===(t.value||''));});
}
function later(){wrapTabs();wrapRange();setSub();hlRange();}

/* 文件標題 */
document.title=document.title.replace('工作甘特圖','工作管理系統');

setTheme('fox',true); paint(); later();
window.addEventListener('load',later);
let tries=0; const tm=setInterval(()=>{later();if(++tries>20)clearInterval(tm);},250);
})();

(()=>{
/* 拿掉：重新讀取這份檔（回到初始頁、新增任務已不再建立） */

/* 功能列＋資料來源併成一排：.bar-top 搬進 #expBar 右側 */
const eb=document.getElementById('expBar'), bt=document.querySelector('.bar-top');
if(eb&&bt&&bt.parentNode!==eb)eb.appendChild(bt);
/* 資訊列：統計（左）＋顯示區間（右） */
const cards=document.getElementById('cards'), rb=document.getElementById('rangeBar');
if(cards&&rb&&!document.getElementById('gInfo')){
  const g=document.createElement('div'); g.id='gInfo'; g.className='filters';
  rb.parentNode.insertBefore(g,rb); g.appendChild(cards); g.appendChild(rb);
}
/* ⚠ 小框：點外面就收起 */
document.addEventListener('click',e=>{const w=document.getElementById('srcWarn'); if(w&&w.open&&!w.contains(e.target))w.open=false;});
try{if(window.syncView)window.syncView();}catch(e){}
try{if(window.updateExportBar)window.updateExportBar();}catch(e){}
})();
