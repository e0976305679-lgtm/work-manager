/* subscribe.js——主管訂閱每日回報／週報 */
(function(){
var V=function(){return window.V19;}, P=null, WD='一二三四五六日', KN={daily:'每日回報',weekly:'週報'};
function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});}
function md(s){return (+s.slice(5,7))+'/'+(+s.slice(8,10));}
function wdOf(s){return '日一二三四五六'.charAt(new Date(s.slice(0,10)+'T12:00:00Z').getUTCDay());}
function nextTxt(n){return n?md(n)+'（'+wdOf(n)+'）'+n.slice(11)+' 左右':'';}
function desc(k,c){return k==='daily'?'每個工作天 '+c.time:'每週'+WD.charAt(c.wd-1)+' '+c.time;}
function norm(k,c){return k==='daily'?{time:c.time}:{wd:+c.wd,time:c.time,below:c.below==='fwd'?'fwd':'back'};}
function saved(k){var s=P.st[k];return norm(k,Object.assign({},P.st.def[k],s?s.cfg:{}));}
function dirty(k){return JSON.stringify(norm(k,P.cfg[k]))!==JSON.stringify(saved(k));}
function what(k,c){
  if(k==='daily')return P.owner+'整理好的今日待辦：已逾期／今日到期／進行中';
  return '專案進度箭頭＋'+(c.below==='fwd'?'下週預計待辦':'前 7 天已完成');
}
function toast(t){try{V().toast(t);}catch(e){}}

function open(){
  close();
  var w=document.createElement('div'); w.className='v19-back v19-subw';
  w.innerHTML='<div class="v19-sub" role="dialog" aria-modal="true" aria-label="訂閱工作進度信"><button type="button" class="v19-subx" data-sa="x" aria-label="關閉" title="關閉（Esc）">✕</button><div class="v19-subld">讀取訂閱設定中…</div></div>';
  document.body.appendChild(w);
  P={w:w,kind:'weekly',cus:{daily:false,weekly:false},cfg:null,st:null,pv:{},seq:0};
  w.addEventListener('click',onClick); w.addEventListener('change',onChange);
  w.addEventListener('mousedown',function(e){if(e.target===w)close();});
  document.addEventListener('keydown',onKey,true);
  V().api('subGet').then(function(r){ if(!P||P.w!==w)return; if(!r||!r.ok){fail(r);return;} first(r.sub); })
    .catch(function(e){ if(P&&P.w===w)fail(null,e); });
}
function fail(r,e){ var b=P&&P.w.querySelector('.v19-subld'); if(b)b.innerHTML='讀不到訂閱設定：'+esc(r?V().errText(r):(e&&e.message||'連線失敗'))+'<br><button type="button" class="sb-mute" data-sa="retry" style="margin-top:12px">再試一次</button>'; }
function first(st){
  P.st=st; P.owner=st.owner||'擁有者'; fabState(st);
  P.cfg={daily:Object.assign({},st.def.daily,st.daily?st.daily.cfg:{}),weekly:Object.assign({},st.def.weekly,st.weekly?st.weekly.cfg:{})};
  if(st.daily&&st.daily.on&&!(st.weekly&&st.weekly.on))P.kind='daily';
  shell(); paint(); preview();
}
function shell(){
  var can=P.st.canSub;
  P.w.querySelector('.v19-sub').innerHTML='<button type="button" class="v19-subx" data-sa="x" aria-label="關閉" title="關閉（Esc）">✕</button>'
    +'<div class="sb-hd"><h2>📬 訂閱工作進度信</h2><p>'+(can?'信只會寄到 <b>'+esc(P.st.email)+'</b>，其他主管看不到你有沒有訂閱。按一下就訂好；想換時間或內容，點「自訂」。'
      :'你正在預覽主管看到的畫面：可以看信件預覽、試寄給自己；要訂閱請用主管帳號登入。')+'</p></div>'
    +'<div class="sb-cols"><div class="sb-opts"></div>'
    +'<div class="sb-pv"><div class="sb-pvh"><div><div class="sb-pvt"></div><div class="sb-meta"></div></div></div>'
    +'<div class="sb-pvbox sb-ld"><iframe title="信件預覽" sandbox="allow-popups allow-popups-to-escape-sandbox"></iframe><div class="sb-pvld">產生預覽中…</div></div>'
    +'<div class="sb-pvft"><button type="button" class="sb-mute" data-sa="test">寄一封試寄給我</button><span class="sb-msg" role="status"></span></div></div></div>';
}
function card(k){
  var s=P.st[k], on=!!(s&&s.on), c=P.cfg[k], d=dirty(k), can=P.st.canSub, sel=P.kind===k;
  var h='<section class="sb-sc'+(sel?' sb-sel':'')+'" data-k="'+k+'">'
    +'<div class="sb-top"><b>'+KN[k]+'</b>'+(on?'<span class="sb-ok">✓ 已訂閱</span>':'<span class="sb-no">未訂閱</span>')+'</div>'
    +'<p class="sb-when">'+esc(desc(k,c))+' 左右'+(k==='daily'?'<span style="font-weight:400;color:#8C8078;font-size:12.5px">・週末、國定假日不寄</span>':'')+'</p>'
    +'<p class="sb-what">'+esc(what(k,c))+'</p>'
    +(on&&s.next&&!d?'<p class="sb-nx">下一封：'+esc(nextTxt(s.next))+'</p>':'')
    +'<div class="sb-row">';
  if(can){
    if(on)h+=(d?'<button type="button" class="sb-pri" data-sa="save">儲存設定</button>':'')+'<button type="button" class="sb-mute" data-sa="off">取消訂閱</button>';
    else h+='<button type="button" class="sb-pri" data-sa="on">'+(d?'用這個設定訂閱':'一鍵訂閱')+'</button>';
  }
  h+='<button type="button" class="sb-lnk" data-sa="cus" aria-expanded="'+P.cus[k]+'">自訂時間與內容 '+(P.cus[k]?'▴':'▾')+'</button>'
    +(sel?'<button type="button" class="sb-lnk sb-cur sb-jump" data-sa="jump">看預覽 ↓</button>':'<button type="button" class="sb-lnk" data-sa="pv">預覽 ›</button>')+'</div>';
  if(P.cus[k]){
    h+='<div class="sb-cus">';
    if(k==='weekly')h+='<div class="sb-f"><span class="sb-l">星期</span><div class="sb-wds" role="radiogroup" aria-label="星期">'+[1,2,3,4,5,6,7].map(function(i){
      return '<button type="button" role="radio" aria-checked="'+(c.wd===i)+'" class="sb-wd'+(c.wd===i?' sb-on':'')+'" data-wd="'+i+'">'+WD.charAt(i-1)+'</button>';}).join('')+'</div></div>';
    h+='<div class="sb-f"><span class="sb-l">時間</span><select data-f="time" data-k="'+k+'" aria-label="時間">'+P.st.times.map(function(t){return '<option'+(t===c.time?' selected':'')+'>'+t+'</option>';}).join('')+'</select>'
      +'<span class="sb-h">最早 10:30：'+esc(P.owner)+'早上會先整理好進度</span></div>';
    if(k==='weekly')h+='<div class="sb-f sb-col" role="radiogroup" aria-label="箭頭下面放哪一段"><span class="sb-l">內容</span>'
      +'<span class="sb-h">專案進度箭頭固定在最上面（跟'+esc(P.owner)+'自己的週報一樣），下面放：</span>'
      +rd('back','前 7 天已完成','完成的子任務＋寫的工作回報（預設）',c.below!=='fwd')
      +rd('fwd','下週預計待辦','接下來 7 天要交的子任務',c.below==='fwd')+'</div>';
    else h+='<p class="sb-h" style="margin:0">內容跟'+esc(P.owner)+'每天早上收到的今日待辦一樣：已逾期／今日到期／進行中三張字卡，點最上面的格子能跳到那一張。</p>';
    h+='</div>';
  }
  return h+'</section>';
}
function rd(v,t,s,on){return '<label class="sb-ck"><input type="radio" name="sb-below" data-f="below" data-k="weekly" value="'+v+'"'+(on?' checked':'')+'><span><b>'+t+'</b><small>'+s+'</small></span></label>';}
function paint(){
  if(!P||!P.st)return;
  P.w.querySelector('.sb-opts').innerHTML=card('weekly')+card('daily');
  P.w.querySelector('.sb-pvt').textContent='預覽：'+KN[P.kind]+'（用'+P.owner+'現在的資料）';
}
function preview(){
  if(!P||!P.st)return;
  clearTimeout(P.pt);
  var box=P.w.querySelector('.sb-pvbox'); box.classList.add('sb-ld');
  P.pt=setTimeout(function(){
    if(!P)return;
    var k=P.kind, c=norm(k,P.cfg[k]), key=k+JSON.stringify(c), seq=++P.seq;
    var show=function(r){
      if(!P||seq!==P.seq)return;
      var html=String(r.html).replace(/<head>/i,'<head><base target="_blank">');
      /* 每次換一個新的 iframe：直接改 srcdoc 會在瀏覽器上一頁的紀錄多一筆，手機按返回會先退預覽、關不掉面板 */
      var old=P.w.querySelector('.sb-pvbox iframe'), fr=document.createElement('iframe');
      fr.title='信件預覽'; fr.setAttribute('sandbox','allow-popups allow-popups-to-escape-sandbox'); fr.srcdoc=html;
      old.parentNode.replaceChild(fr,old);
      var s=P.st[k], on=!!(s&&s.on)&&!dirty(k);
      P.w.querySelector('.sb-meta').innerHTML='主旨：'+esc(r.subject)+'<br>'+(on?'下一封：':(P.st.canSub?'這樣設定的話，第一封：':'這樣設定的話：'))+esc(nextTxt(on?s.next:r.next)||r.desc);
      box.classList.remove('sb-ld');
    };
    if(P.pv[key]){show(P.pv[key]);return;}
    V().api('subPreview',{kind:k,cfg:c}).then(function(r){
      if(!P||seq!==P.seq)return;
      if(!r||!r.ok){ P.w.querySelector('.sb-meta').textContent='預覽沒有成功：'+V().errText(r); box.classList.remove('sb-ld'); return; }
      P.pv[key]=r; show(r);
    }).catch(function(e){ if(P&&seq===P.seq){P.w.querySelector('.sb-meta').textContent='預覽沒有成功：'+(e.message||e); box.classList.remove('sb-ld');} });
  },300);
}
function setKind(k){ if(P.kind!==k){P.kind=k; paint(); preview();} }
function sub(k,on,btn){
  if(btn)btn.disabled=true;
  V().api('subSet',{kind:k,on:on,cfg:norm(k,P.cfg[k])}).then(function(r){
    if(!P)return;
    if(!r||!r.ok){ if(btn)btn.disabled=false; toast(r&&r.err==='sub_owner'?'擁有者不用訂閱：你本來就會收到每日信和週報信':'沒有成功：'+V().errText(r)); return; }
    P.st=r.sub; fabState(r.sub); var s=r.sub[k];
    P.cfg[k]=Object.assign({},r.sub.def[k],s?s.cfg:{});
    P.kind=k; P.cus[k]=false; paint(); preview();
    toast(on?('已訂閱'+KN[k]+'：'+(s?s.desc:'')+'。下一封 '+nextTxt(s&&s.next)):('已取消'+KN[k]+'，之後不會再寄'));
  }).catch(function(e){ if(btn)btn.disabled=false; toast('連線失敗：'+(e.message||e)); });
}
function test(btn){
  var m=P.w.querySelector('.sb-pvft .sb-msg'); btn.disabled=true; m.className='sb-msg'; m.textContent='寄送中…';
  V().api('subTest',{kind:P.kind,cfg:norm(P.kind,P.cfg[P.kind])}).then(function(r){
    btn.disabled=false; if(!P)return;
    if(r&&r.ok){m.textContent='已寄到 '+r.to+'，大約 1 分鐘內會收到（主旨開頭是「試寄」）';return;}
    m.className='sb-msg sb-err'; m.textContent=r&&r.err==='sub_limit'?'一小時最多試寄 5 封，晚一點再試':'沒有成功：'+V().errText(r);
  }).catch(function(e){ btn.disabled=false; m.className='sb-msg sb-err'; m.textContent='連線失敗：'+(e.message||e); });
}
function onClick(e){
  var b=e.target.closest('[data-sa],[data-wd]'); if(!b||!P)return;
  if(b.dataset.wd){ P.cfg.weekly.wd=+b.dataset.wd; setKind('weekly'); paint(); preview(); return; }
  var a=b.dataset.sa, sc=b.closest('[data-k]'), k=sc?sc.dataset.k:P.kind;
  if(a==='x'){close();return;}
  if(a==='retry'){close();open();return;}
  if(a==='cus'){P.cus[k]=!P.cus[k]; if(P.cus[k])P.kind=k; paint(); preview(); return;}
  if(a==='pv'){setKind(k);return;}
  if(a==='jump'){var pv=P.w.querySelector('.sb-pv'); if(pv&&pv.scrollIntoView)pv.scrollIntoView({behavior:'smooth',block:'start'}); return;}
  if(a==='on'||a==='save'){sub(k,true,b);return;}
  if(a==='off'){sub(k,false,b);return;}
  if(a==='test'){test(b);return;}
}
function onChange(e){
  var x=e.target; if(!P||!x.dataset||!x.dataset.f)return;
  var k=x.dataset.k||P.kind;
  if(x.dataset.f==='time')P.cfg[k].time=x.value;
  else if(x.dataset.f==='below'&&x.checked)P.cfg.weekly.below=x.value==='fwd'?'fwd':'back';
  P.kind=k; paint(); preview();
  var again=P.w.querySelector('[data-k="'+k+'"] [data-f="'+x.dataset.f+'"]'+(x.dataset.f==='below'?'[value="'+x.value+'"]':'')); if(again)try{again.focus();}catch(err){}
}
function onKey(e){ if(e.key==='Escape'&&P){ e.stopPropagation(); e.preventDefault(); close(); } }
function close(){
  if(!P)return false;
  clearTimeout(P.pt); if(P.w.parentNode)P.w.parentNode.removeChild(P.w);
  document.removeEventListener('keydown',onKey,true); P=null; fabSync(); return true;
}
/* ---- 右下角訂閱懸浮按鈕：只在主管畫面（檢視／預覽），總覽、行事曆、甘特圖都在；打開視窗或面板時先藏起來 ---- */
var FAB=null, FON=false, FASKED=false, FRAF=0;
var FIC='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="5.5" width="18" height="13" rx="2.6"/><path d="M3.9 7.2l8.1 5.9 8.1-5.9"/></svg>';
function viewing(){ try{var s=window.V19&&V19.state(); return !!(s&&s.inSys&&(s.mode==='view'||s.mode==='preview'));}catch(e){return false;} }
function fabState(st){ FON=!!(st&&((st.daily&&st.daily.on)||(st.weekly&&st.weekly.on))); fabPaint(); }
function fabPaint(){
  if(!FAB)return;
  FAB.classList.toggle('on',FON);
  FAB.innerHTML=FIC+'<span class="tx">'+(FON?'已訂閱':'訂閱')+'</span><span class="bd" aria-hidden="true">✓</span>';
  FAB.setAttribute('aria-label',FON?'已訂閱工作進度信，點一下調整':'訂閱工作進度信');
  FAB.title=FON?'已訂閱：點一下調整時間或內容':'訂閱每日回報／週報';
}
function fabSync(){
  FRAF=0;
  var show=viewing();
  if(show&&!FAB){ FAB=document.createElement('button'); FAB.type='button'; FAB.className='v19-fab'; FAB.addEventListener('click',open); document.body.appendChild(FAB); fabPaint(); }
  if(!FAB)return;
  if(show&&!FASKED){ FASKED=true; V().api('subGet').then(function(r){ if(r&&r.ok)fabState(r.sub); }).catch(function(){}); }
  var cover=!!document.querySelector('.v19-subw,.v19-back,.m-pop-back,.m-back,.m-menu,.v19Lchip,.v19L');
  FAB.hidden=!show||cover;
}
function fabLater(){ if(!FRAF)FRAF=requestAnimationFrame(fabSync); }
new MutationObserver(fabLater).observe(document.documentElement,{childList:true,subtree:true,attributes:true,attributeFilter:['class','hidden']});
/* 流程只有 1～2 步的專案：不畫成一列／一張卡，收成最下面一行 */
window.V19small=function(inst){
  var c=inst&&inst.ch; if(!c||c.mixed||!c.nodes)return false;
  var n=c.nodes.filter(function(x){return x.skip!=='opt'&&x.skip!=='closed';}).length;
  return n>=1&&n<=2;
};
document.addEventListener('click',function(e){
  var b=e.target.closest&&e.target.closest('[data-v19sm]'); if(!b)return;
  e.preventDefault(); if(window.V19PJ&&window.V19PJ.open)window.V19PJ.open(b.dataset.v19sm);
});
window.V19SUB={open:open, close:close};
})();
