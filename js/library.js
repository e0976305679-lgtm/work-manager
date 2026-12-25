/* library.js——資料庫：SOP、範本、Skill、Agent Memory、商品更新、待確認 */
/* v21（第 9 批）共用：資料、連線、視窗、PIN、左右對照、雲端檔案、信件（.eml／.msg／貼上） */
(function(){
'use strict';
if(window.WM9)return;
var W=window.WM9={};
var esc=W.esc=function(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});};
W.$=function(s,r){return (r||document).querySelector(s);};
W.$$=function(s,r){return [].slice.call((r||document).querySelectorAll(s));};
function p2(n){return (n<10?'0':'')+n;}
W.today=function(){var d=new Date();return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate());};
W.now=function(){var d=new Date();return W.today()+' '+p2(d.getHours())+':'+p2(d.getMinutes());};
W.md=function(s){s=String(s||'');var m=s.match(/^(\d{4})-(\d{2})-(\d{2})/);return m?(+m[2])+'/'+(+m[3]):s;};
W.toast=function(m,ms){try{window.V19.toast(m,ms);}catch(e){}};
W.agents=['Agent 00 主控','Agent 01 文案與研究','Agent 02 視覺設計','Agent 03 數據分析','Agent 04 SOP 執行','Agent 05 主動情報'];
W.TYPES=['Outlook信件','Word','Excel','PPT','圖片','規格說明','PDF・其他'];
W.TICON={'Outlook信件':'✉','Word':'📄','Excel':'📊','PPT':'📽','圖片':'🖼','規格說明':'📐','PDF・其他':'📎','提示詞':'💬'};
W.FILETYPE={'Word':1,'Excel':1,'PPT':1,'圖片':1,'PDF・其他':1};

/* ---------------- 狀態 ---------------- */
var S=W.S={owner:'',cred:{pin:false,n:{}},pend:[],skills:[],pus:[],ams:[],v9:false,ready:false};
function v19(){return window.V19&&window.V19.state?window.V19.state():{};}
W.editing=function(){var s=v19();return !!(s.inSys&&s.mode==='edit');};
function serialToYmd(v){var n=+v;if(!isFinite(n)||n<20000||n>80000)return String(v==null?'':v);var d=new Date(Date.UTC(1899,11,30)+n*864e5);return d.getUTCFullYear()+'-'+p2(d.getUTCMonth()+1)+'-'+p2(d.getUTCDate());}
function table(sheets,name,need){
  var s=(sheets||[]).filter(function(x){return x.name===name;})[0]; if(!s||!s.values)return [];
  var v=s.values,hr=-1;
  for(var r=0;r<Math.min(12,v.length)&&hr<0;r++){var nm=v[r].map(function(x){return String(x==null?'':x).replace(/\s/g,'');}); if(need?need.every(function(n){return nm.indexOf(n)>=0;}):nm[0])hr=r;}
  if(hr<0)return [];
  var H=v[hr].map(function(x){return String(x==null?'':x).trim();}), out=[];
  for(var i=hr+1;i<v.length;i++){var o={},any=false;H.forEach(function(h,j){if(!h||o[h]!=null)return;var x=v[i][j];o[h]=x==null?'':String(x);if(o[h])any=true;});if(any){o._r=i+1;out.push(o);}}
  return out;
}
function js(s,d){try{return s?JSON.parse(s):d;}catch(e){return d;}}
W.js=js;
function ingest(res){
  if(!res)return;
  var L=res.lib9||{};
  S.owner=L.owner||(res.me&&res.me.name)||S.owner||'';
  S.cred=L.cred||S.cred; S.pend=L.pend||[]; S.late=L.late||[]; S.loading=!!L.loading; S.v9=!!L.v9;
  S.skills=table(res.sheets,'Skill庫').filter(function(o){return o['Skill ID'];});
  /* Agent Memory：只讀索引＋預覽連結（MD 全文放雲端「工作管理系統/Agent Memory」） */
  S.ams=table(res.sheets,'Agent Memory',['紀錄ID','子任務名稱']).filter(function(o){return o['紀錄ID'];}).map(function(o){o['執行日期']=serialToYmd(o['執行日期']);var n=+o['最後更新'];if(o['最後更新']!==''&&isFinite(n)&&n>20000&&n<80000){var d=new Date(Date.UTC(1899,11,30)+Math.round(n*864e5));o['最後更新']=d.getUTCFullYear()+'-'+p2(d.getUTCMonth()+1)+'-'+p2(d.getUTCDate())+' '+p2(d.getUTCHours())+':'+p2(d.getUTCMinutes());}return o;});
  S.pus=table(res.sheets,'商品更新').filter(function(o){return o['更新ID'];}).map(function(o){o['生效日']=serialToYmd(o['生效日']);o['收到日']=serialToYmd(o['收到日']);return o;});
  /* 範本庫：第 9 批新欄位接到 APP.tpl 上 */
  var extra={}; table(res.sheets,'範本庫',['範本ID','範本名稱']).forEach(function(o){extra[o['範本ID']]=o;});
  (window.APP&&APP.tpl||[]).forEach(function(t){var o=extra[t.id]||{};t.use=o['用途說明']||'';t.drive=o['雲端檔案']||'';t.finfo=js(o['檔案資訊'],null);t.imgs=js(o['圖片'],[])||[];t.by=o['修改者']||'';});
  /* 後台還沒換成第 9 批、或資料還沒搬家 → 新介面不啟動，維持原本的樣子 */
  S.ready=!!(res.lib9&&L.v9);
  W.emit('data');
}
W.ingest=ingest;
var subs=[]; W.on=function(f){subs.push(f);}; W.emit=function(k){subs.forEach(function(f){try{f(k);}catch(e){console.error(e);}});};
/* 每次讀進試算表後接著整理（loadWb 被 loadRes 叫） */
(function hook(){
  var D=window.V19D; if(!D||!D.loadWb){setTimeout(hook,200);return;}
  if(D.__wm9)return; D.__wm9=true;
  var orig=D.loadWb;
  D.loadWb=function(){var r=orig.apply(this,arguments);try{ingest(v19().res);}catch(e){console.error(e);}return r;};
})();

/* ---------------- 連線 ---------------- */
W.api=function(op,data){ if(!window.V19||!V19.api)return Promise.reject(new Error('還沒登入')); return V19.api(op,data); };
W.errText=function(r){
  if(!r)return '連不到 Google 試算表';
  if(r.msg&&/^pin_/.test(r.err||''))return r.msg;
  if(r.err==='gone')return r.msg||'這一筆已經不在了';
  try{return V19.errText(r);}catch(e){return r.msg||r.err||'發生錯誤';}
};
W.call=function(op,data){return W.api(op,data).then(function(r){if(!r||!r.ok)throw Object.assign(new Error(W.errText(r)),{res:r});return r;});};
W.refreshState=function(){return W.call('libState',{}).then(function(r){var L=r.lib9||{};S.pend=L.pend||[];S.late=L.late||[];S.cred=L.cred||S.cred;S.owner=L.owner||S.owner;W.emit('pend');return r;}).catch(function(){});};

/* ---------------- 視窗 ---------------- */
var STACK=[];
W.modal=function(o){
  var back=document.createElement('div'); back.className='v21-back'+(STACK.length?' top':'');
  back.innerHTML='<div class="v21-dlg '+(o.cls||'')+'" role="dialog" aria-modal="true">'
    +'<div class="v21-dh"><h2>'+o.title+'</h2>'+(o.sub?'<span class="sub">'+o.sub+'</span>':'')+'<button type="button" class="x" data-x aria-label="關閉">✕</button></div>'
    +'<div class="v21-db">'+(o.body||'')+'</div>'+(o.foot!=null?'<div class="v21-df">'+o.foot+'</div>':'')+'</div>';
  document.body.appendChild(back);
  var M={el:back,dlg:back.firstChild,$:function(s){return back.querySelector(s);},$$:function(s){return [].slice.call(back.querySelectorAll(s));},
    close:function(v){ if(M.closed)return; if(o.beforeClose&&o.beforeClose(v)===false)return; M.closed=true; back.remove(); var i=STACK.indexOf(M); if(i>=0)STACK.splice(i,1); document.removeEventListener('keydown',key,true); if(o.onClose)o.onClose(v); }};
  function key(e){ if(e.key==='Escape'&&STACK[STACK.length-1]===M){e.preventDefault();e.stopPropagation();M.close('esc');} }
  document.addEventListener('keydown',key,true);
  back.addEventListener('mousedown',function(e){ if(e.target===back&&!o.sticky)M.close('outside'); });
  back.querySelector('[data-x]').onclick=function(){M.close('x');};
  STACK.push(M);
  return M;
};
W.open=function(){return STACK.length>0;};
W.confirm=function(title,html,yes,no){return new Promise(function(ok){var M=W.modal({cls:'sm',title:title,body:'<p style="line-height:1.7;margin:4px 0 0">'+html+'</p>',foot:'<span class="sp"></span><button type="button" class="v21-btn" data-n>'+(no||'取消')+'</button><button type="button" class="v21-btn pri" data-y>'+(yes||'確定')+'</button>',onClose:function(v){ok(v==='y');}});M.$('[data-y]').onclick=function(){M.close('y');};M.$('[data-n]').onclick=function(){M.close('n');};});};
W.busy=function(txt){ var L=window.V19L&&V19L.start?V19L.start('save',txt||'處理中…',{p0:12}):null; if(L&&L.creep)L.creep(88,9000); return {done:function(t){if(L)L.done(t||'完成');},fail:function(){if(L)(L.hide||L.fail||function(){})();},set:function(p,t){if(L&&L.set)L.set(p,t);}}; };

/* ---------------- 複製 ---------------- */
W.copyText=function(txt){
  function fb(){var ta=document.createElement('textarea');ta.value=txt;ta.style.cssText='position:fixed;opacity:0;left:-9999px';document.body.appendChild(ta);ta.select();var ok=false;try{ok=document.execCommand('copy');}catch(e){}ta.remove();return ok;}
  try{if(navigator.clipboard&&navigator.clipboard.writeText)return navigator.clipboard.writeText(txt).then(function(){return true;},function(){return fb();});}catch(e){}
  return Promise.resolve(fb());
};
W.copyHtml=function(html,text){
  function fb(){var d=document.createElement('div');d.contentEditable='true';d.style.cssText='position:fixed;left:-9999px;top:0;';d.innerHTML=html;document.body.appendChild(d);var r=document.createRange();r.selectNodeContents(d);var s=getSelection();s.removeAllRanges();s.addRange(r);var ok=false;try{ok=document.execCommand('copy');}catch(e){}s.removeAllRanges();d.remove();return ok;}
  try{ if(window.ClipboardItem&&navigator.clipboard&&navigator.clipboard.write){
    return navigator.clipboard.write([new ClipboardItem({'text/html':new Blob([html],{type:'text/html'}),'text/plain':new Blob([text||''],{type:'text/plain'})})]).then(function(){return true;},function(){return fb();});
  }}catch(e){}
  return Promise.resolve(fb());
};
W.flash=function(el,msg){ if(!el)return; var o=el.querySelector('.v21-ok')||el.nextElementSibling; if(!o||!o.classList.contains('v21-ok')){o=document.createElement('span');o.className='v21-ok';el.insertAdjacentElement('afterend',o);} o.textContent=msg; clearTimeout(o._t); o._t=setTimeout(function(){o.textContent='';},2600); };

/* ---------------- 文字顯示：網址、路徑、📍 ---------------- */
W.richLine=function(line){
  var out='',rest=String(line),m=rest.match(/(\\\\[^\\\s]|[A-Za-z]:\\)/),path='';
  if(m){path=rest.slice(m.index).replace(/\s+$/,'');rest=rest.slice(0,m.index);}
  var re=/https?:\/\/[^\s<>"'，。、；）」』]+/g,k=0,mm;
  while((mm=re.exec(rest))){out+=mark(esc(rest.slice(k,mm.index)))+'<a href="'+esc(mm[0])+'" target="_blank" rel="noopener">'+esc(mm[0])+'</a>';k=mm.index+mm[0].length;}
  out+=mark(esc(rest.slice(k)));
  if(path)out+='<button type="button" class="v21-path" data-wm9copy="'+esc(path)+'" title="點一下複製路徑，貼到檔案總管">📁 '+esc(path)+'</button>';
  return out;
};
function mark(h){return h.replace(/\{\{([^{}]+)\}\}/g,'<span class="v21-mk">$1</span>');}
W.mark=mark;
W.richText=function(s){return String(s||'').split('\n').map(W.richLine).join('\n');};
W.plainMk=function(s){return String(s||'').replace(/\{\{([^{}]+)\}\}/g,'$1');};
document.addEventListener('click',function(e){
  var b=e.target.closest&&e.target.closest('[data-wm9copy]'); if(!b)return;
  e.preventDefault();e.stopPropagation();
  W.copyText(b.getAttribute('data-wm9copy')).then(function(ok){W.flash(b,ok===false?'✕ 複製失敗':'✓ 已複製');});
},true);

/* ---------------- 左右對照（差異用螢光筆） ---------------- */
function toks(s){return String(s||'').match(/[A-Za-z0-9_]+|\s+|[\s\S]/g)||[];}
function lcs(a,b){
  var n=a.length,m=b.length; if(n*m>250000)return null;
  var dp=new Array(n+1); for(var i=0;i<=n;i++){dp[i]=new Uint16Array(m+1);}
  for(i=n-1;i>=0;i--)for(var j=m-1;j>=0;j--)dp[i][j]=a[i]===b[j]?dp[i+1][j+1]+1:Math.max(dp[i+1][j],dp[i][j+1]);
  var out=[];i=0;var j2=0;
  while(i<n&&j2<m){if(a[i]===b[j2]){out.push([0,a[i]]);i++;j2++;}else if(dp[i+1][j2]>=dp[i][j2+1]){out.push([-1,a[i]]);i++;}else{out.push([1,b[j2]]);j2++;}}
  while(i<n)out.push([-1,a[i++]]); while(j2<m)out.push([1,b[j2++]]);
  return out;
}
function render(ops){var l='',r='',bl='',br='';function fl(){if(bl){l+='<mark class="v21-del">'+bl+'</mark>';bl='';}}function fr(){if(br){r+='<mark class="v21-ins">'+br+'</mark>';br='';}}
  ops.forEach(function(o){var t=esc(o[1]);if(o[0]===0){fl();fr();l+=t;r+=t;}else if(o[0]<0)bl+=t;else br+=t;});fl();fr();return {l:l,r:r};}
W.diff=function(a,b){
  a=String(a||'');b=String(b||'');
  if(a===b)return {l:esc(a),r:esc(b),same:true};
  var la=a.split('\n'),lb=b.split('\n'),ops=lcs(la,lb),L='',R='';
  if(!ops){var t=lcs(toks(a),toks(b));if(t){var x=render(t);return {l:x.l,r:x.r};}return {l:'<mark class="v21-del">'+esc(a)+'</mark>',r:'<mark class="v21-ins">'+esc(b)+'</mark>'};}
  /* 一行一行比；同一個位置換掉的行再逐字比 */
  for(var i=0;i<ops.length;i++){
    var o=ops[i];
    if(o[0]===0){L+=esc(o[1])+'\n';R+=esc(o[1])+'\n';continue;}
    var dels=[],ins=[];
    while(i<ops.length&&ops[i][0]!==0){(ops[i][0]<0?dels:ins).push(ops[i][1]);i++;} i--;
    var k=Math.max(dels.length,ins.length);
    for(var j=0;j<k;j++){
      var d=dels[j],n=ins[j];
      if(d!=null&&n!=null){var tt=lcs(toks(d),toks(n));if(tt){var y=render(tt);L+=y.l+'\n';R+=y.r+'\n';continue;}}
      if(d!=null)L+='<mark class="v21-del">'+esc(d)+'</mark>\n';
      if(n!=null)R+='<mark class="v21-ins">'+esc(n)+'</mark>\n';
    }
  }
  return {l:L.replace(/\n$/,''),r:R.replace(/\n$/,'')};
};
/* fields: [{name, l, r}]（文字）；回傳按下的按鈕 key */
W.compare=function(o){
  return new Promise(function(ok){
    var L='',R='';
    o.fields.forEach(function(f){
      var d=W.diff(f.l,f.r),cls=d.same?' same':'';
      L+='<div class="v21-cf'+cls+'"><div class="fl">'+esc(f.name)+(d.same?'　<small style="font-weight:400;color:var(--muted)">一樣</small>':'')+'</div><div class="fv">'+(d.l||'<span class="v21-empty">（空白）</span>')+'</div></div>';
      R+='<div class="v21-cf'+cls+'"><div class="fl">'+esc(f.rname||f.name)+'</div><div class="fv">'+(d.r||'<span class="v21-empty">（空白）</span>')+'</div></div>';
    });
    var M=W.modal({cls:'lg fit',title:o.title,sub:o.sub||'',sticky:true,
      body:(o.lead?'<div class="v21-warnbar">'+o.lead+'</div>':'')+'<div class="v21-legend"><span><mark class="v21-del">粉紅螢光</mark>＝左邊有、右邊沒有</span><span><mark class="v21-ins">黃色螢光</mark>＝右邊新的</span></div>'
        +'<div class="v21-cmp"><div class="side l"><div class="sh">'+o.lt+(o.ls?'<small>'+o.ls+'</small>':'')+'</div><div class="sb">'+L+'</div></div><div class="side r"><div class="sh">'+o.rt+(o.rs?'<small>'+o.rs+'</small>':'')+'</div><div class="sb">'+R+'</div></div></div>',
      foot:'<span class="sp"></span>'+o.buttons.map(function(b){return '<button type="button" class="v21-btn'+(b.pri?' pri':'')+(b.warn?' warn':'')+'" data-k="'+b.k+'">'+b.label+'</button>';}).join(''),
      onClose:function(v){ok(v&&v.indexOf('k:')===0?v.slice(2):null);}});
    M.$$('[data-k]').forEach(function(b){b.onclick=function(){M.close('k:'+b.dataset.k);};});
    /* 左右一起捲 */
    var sb=M.$$('.v21-cmp .sb'),lock=false;
    sb.forEach(function(x,i){x.addEventListener('scroll',function(){if(lock)return;lock=true;var y=sb[1-i];y.scrollTop=x.scrollTop*(y.scrollHeight-y.clientHeight)/Math.max(1,x.scrollHeight-x.clientHeight);requestAnimationFrame(function(){lock=false;});});});
  });
};

/* ---------------- 儲存一筆（衝突時左右對照） ---------------- */
W.KIND={sop:'SOP',tpl:'範本',skill:'Skill',pu:'商品更新',am:'Agent Memory'};
W.htmlText=function(h){ if(!/</.test(String(h||'')))return String(h||''); var d=document.createElement('div');d.style.cssText='position:fixed;left:-9999px;top:0;white-space:normal';d.innerHTML=String(h).replace(/<img[^>]*>/gi,'［圖片］');document.body.appendChild(d);var s=d.innerText;d.remove();return s.replace(/\n{3,}/g,'\n\n').trim(); };
function showVal(f,v){ if(f==='內容')return W.htmlText(v); if(f==='檔案資訊'||f==='資料夾資訊'){var o=js(v,null);return o?o.name||'':'';} if(f==='圖片'){var a=js(v,[]);return a&&a.length?a.length+' 張圖片':'';} return String(v||''); }
W.save=function(kind,key,before,after,opt){
  opt=opt||{};
  var req={kind:kind,key:key,before:before||{},after:after||{},by:opt.by||S.owner,isNew:!!opt.isNew,del:!!opt.del};
  return W.api('lib',req).then(function(r){
    if(r&&r.ok){ if(r.deleted&&!r.key)r.key=key; W.afterSave(kind,r,opt); return r; }
    if(r&&r.err==='conflict'){
      var fs=Object.keys(after||{}).filter(function(f){return f!=='檔案資訊'&&f!=='圖片';});
      if(!fs.length)fs=r.fields||[];
      return W.compare({title:'有人在你打開之後改過這一筆',sub:W.KIND[kind]+'・'+(opt.label||key),
        lead:(function(){var by=r.cur['修改者']||(r.last&&r.last.by)||'',at=r.cur['最後更新']||(r.last&&r.last.at)||'';return '雲端現在的版本（左）跟你要存的（右）不一樣'+(by||at?'。最後修改：<b>'+esc(by)+'</b> '+esc(at):'')+'。看完選一個：用你的存、改用雲端的，或回去再改。';})(),
        lt:'雲端現在的版本',ls:'別人或 agent 改過的',rt:'你這次要存的版本',
        fields:fs.map(function(f){return {name:f,l:showVal(f,r.cur[f]),r:showVal(f,after[f])};}),
        buttons:[{k:'edit',label:'回去編輯'},{k:'cloud',label:'改用雲端的'},{k:'mine',label:'用我的存',pri:true}]
      }).then(function(k){
        if(k==='mine'){var b2={};Object.keys(req.before).forEach(function(f){b2[f]=r.cur[f]!=null?r.cur[f]:req.before[f];});Object.keys(after).forEach(function(f){if(r.cur[f]!=null)b2[f]=r.cur[f];});return W.save(kind,key,b2,after,opt);}
        if(k==='cloud'){W.afterSave(kind,{ok:true,row:r.cur,key:key},opt);return {ok:true,cloud:true,row:r.cur};}
        return {ok:false,edit:true};
      });
    }
    throw new Error(W.errText(r));
  });
};
/* 存好之後更新網頁裡的資料，不必整份重讀 */
W.afterSave=function(kind,r,opt){
  var row=r.row||{};
  if(kind==='sop'){
    var st=(window.APP&&APP.steps||[]).filter(function(s){return s.cat+'#'+s.no===r.key||s.cat+'#'+String(s.no)===r.key;})[0];
    if(st){st.url=row['網址・路徑']||'';st.step=row['步驟']||'';st.prm=row['提示詞／指令']||'';st.hand=row['交棒']||'';st.ref=row['參考']||'';st.sop=st.url;}
  }else if(kind==='tpl'){
    var A=window.APP&&APP.tpl||[], t=A.filter(function(x){return x.id===r.key;})[0];
    if(r.deleted){ if(t)A.splice(A.indexOf(t),1); }
    else{
      if(!t){t={key:r.key,id:r.key,links:[]};A.push(t);}
      W.tplFromRow(t,row);
    }
  }else if(kind==='skill'){
    var i=S.skills.map(function(x){return x['Skill ID'];}).indexOf(r.key);
    if(r.deleted){if(i>=0)S.skills.splice(i,1);} else if(i>=0)S.skills[i]=row; else S.skills.push(row);
  }else if(kind==='pu'){
    var j=S.pus.map(function(x){return x['更新ID'];}).indexOf(r.key);
    if(r.deleted){if(j>=0)S.pus.splice(j,1);} else if(j>=0)S.pus[j]=row; else S.pus.push(row);
  }else if(kind==='am'){
    var q=S.ams.map(function(x){return x['紀錄ID'];}).indexOf(r.key);
    if(r.deleted){if(q>=0)S.ams.splice(q,1);} else if(q>=0)S.ams[q]=row; else S.ams.push(row);
  }
  if(window.V19&&V19.refreshRest)V19.refreshRest(); else if(r.pend||(r.log&&r.log.length))W.refreshState();
  W.emit('saved');
  try{if(window.updateExportBar)window.updateExportBar();}catch(e){}
};
W.links=function(s){return String(s==null?'':s).split(/[；;\n\r]+/).map(function(x){return x.trim();}).filter(Boolean).map(function(x){var i=x.lastIndexOf('#');if(i<0)return {cat:x,no:null};var n=parseFloat(x.slice(i+1));return {cat:x.slice(0,i).trim(),no:isNaN(n)?null:n};});};
W.linksText=function(a){return (a||[]).map(function(l){return l.cat+(l.no!=null?'#'+l.no:'');}).join('；');};
W.tplFromRow=function(t,o){
  t.id=o['範本ID']||t.id; t.key=t.id; t.name=o['範本名稱']||''; t.type=o['類型']||'規格說明'; t.links=W.links(o['掛載步驟']);
  t.subj=o['主旨']||''; t.to=o['收件人']||''; t.cc=o['副本']||''; t.html=o['內容']||''; t.path=o['原檔路徑／連結']||'';
  t.pin=/^(y|yes|是|v|✓|✔|1|true|釘選)$/i.test(String(o['釘選']||'').trim()); t.note=o['備註']||''; t.upd=o['最後更新']||'';
  t.use=o['用途說明']||''; t.drive=o['雲端檔案']||''; t.finfo=js(o['檔案資訊'],null); t.imgs=js(o['圖片'],[])||[]; t.by=o['修改者']||'';
  return t;
};
W.tplRowOf=function(t){return {'範本名稱':t.name||'','類型':t.type||'','掛載步驟':W.linksText(t.links),'主旨':t.subj||'','收件人':t.to||'','副本':t.cc||'','內容':t.html||'','原檔路徑／連結':t.path||'','釘選':t.pin?'Y':'','備註':t.note||'','用途說明':t.use||'','雲端檔案':t.drive||'','檔案資訊':t.finfo?JSON.stringify(t.finfo):'','圖片':t.imgs&&t.imgs.length?JSON.stringify(t.imgs):''};};

/* ---------------- 待確認（agent 改過的） ---------------- */
W.pendFor=function(kind,key){return S.pend.filter(function(p){return p['類型']===W.KIND[kind]&&p['對象']===key;});};
W.review=function(rows,label){
  rows=rows.slice().sort(function(a,b){return a['時間']<b['時間']?-1:1;});
  var by={};rows.forEach(function(p){by[p['修改者']+'・'+W.md(p['時間'].slice(0,10))+' '+p['時間'].slice(11)]=1;});
  return W.compare({title:'待你確認：'+esc(label||rows[0]['名稱']||rows[0]['對象']),sub:Object.keys(by).join('、')+' 修改',
    lead:'左邊是改之前、右邊是 agent 改之後。按【確認】就收下這次修改；按【改回去】會把這幾格還原。',
    lt:'改之前',rt:'改之後',rs:esc(rows.map(function(p){return p['修改者'];}).filter(function(x,i,a){return a.indexOf(x)===i;}).join('、')),
    fields:rows.map(function(p){return {name:p['欄位'],rname:p['欄位']+'　（'+p['修改者']+'・'+W.md(p['時間'])+' '+String(p['時間']).slice(11,16)+'）',l:showVal(p['欄位'],p['改前']),r:showVal(p['欄位'],p['改後'])};}),
    buttons:[{k:'later',label:'稍後再看'},{k:'revert',label:'改回去',warn:true},{k:'confirm',label:'確認',pri:true}]
  }).then(function(k){
    if(k!=='confirm'&&k!=='revert')return null;
    var B=W.busy(k==='confirm'?'確認中…':'改回去…');
    return W.call('libAct',{ids:rows.map(function(p){return p['紀錄ID'];}),act:k}).then(function(r){B.done();W.toast(k==='confirm'?'✓ 已確認':'✓ 已改回去');return W.reloadQuiet().then(function(){return k;});},
      function(e){B.fail();var bad=e.res&&e.res.bad;alert((k==='revert'?'有幾格沒辦法改回去：\n':'')+(bad?bad.map(function(b){return '・'+b.why;}).join('\n'):e.message));return W.reloadQuiet();});
  });
};
W.reloadQuiet=function(){return new Promise(function(ok){try{var s=v19();V19.reload();var t=setInterval(function(){if(v19().lastLoad!==s.lastLoad){clearInterval(t);ok();}},250);setTimeout(function(){clearInterval(t);ok();},20000);}catch(e){ok();}});};
W.pendBanner=function(kind,key,label){
  var P=W.pendFor(kind,key); if(!P.length)return '';
  var who=P.map(function(p){return p['修改者'];}).filter(function(x,i,a){return a.indexOf(x)===i;}).join('、');
  var last=P[P.length-1]['時間']||'';
  return '<div class="v21-pend"><b>⚠ '+esc(who)+'・'+esc(W.md(last))+' 修改・待你確認</b><span>'+P.length+' 處</span><button type="button" class="v21-btn" data-wm9review="'+esc(kind)+'\u0001'+esc(key)+'\u0001'+esc(label||'')+'">看差異</button></div>';
};
document.addEventListener('click',function(e){
  var b=e.target.closest&&e.target.closest('[data-wm9review]'); if(!b)return;
  e.preventDefault();e.stopPropagation();
  var p=b.getAttribute('data-wm9review').split('\u0001'); var rows=W.pendFor(p[0],p[1]); if(rows.length)W.review(rows,p[2]);
},true);

/* ---------------- PIN ---------------- */
var PIN={v:'',until:0,timer:null};
W.pinForget=function(){PIN.v='';PIN.until=0;clearTimeout(PIN.timer);W.emit('pinOff');};
W.pinActive=function(){return !!PIN.v&&Date.now()<PIN.until;};
W.getPin=function(why){
  if(W.pinActive())return Promise.resolve(PIN.v);
  return new Promise(function(ok,no){
    var setup=!S.cred.pin;
    var M=W.modal({cls:'sm',title:setup?'設定 PIN':'輸入 PIN',sub:setup?'第一次使用帳密，先設一組 4～6 位數字':'',
      body:(setup?'<p style="line-height:1.7;margin:0">PIN 只存加密後的雜湊值，系統和 Claude 都看不到原本的號碼。請不要用生日這類別人猜得到的號碼。</p>':'<p style="margin:0;line-height:1.7">'+(why||'輸入 PIN 才看得到帳密')+'。10 分鐘後會自動藏起來。</p>')
        +'<div class="v21-pinbox"><input type="password" inputmode="numeric" autocomplete="off" maxlength="6" data-p1 placeholder="'+(setup?'設一組 PIN':'輸入 PIN')+'" aria-label="PIN"></div>'
        +(setup?'<div class="v21-pinbox"><input type="password" inputmode="numeric" autocomplete="off" maxlength="6" data-p2 placeholder="再輸入一次" aria-label="再輸入一次 PIN"></div>':'')
        +'<div data-msg></div>',
      foot:'<span class="sp"></span><button type="button" class="v21-btn" data-n>取消</button><button type="button" class="v21-btn pri" data-y>'+(setup?'設定':'確定')+'</button>',
      onClose:function(v){if(v!=='ok')no(new Error('cancel'));}});
    var i1=M.$('[data-p1]'),i2=M.$('[data-p2]'),msg=M.$('[data-msg]');
    setTimeout(function(){i1.focus();},50);
    function say(t){msg.innerHTML='<div class="v21-msg err">'+esc(t)+'</div>';}
    function go(){
      var p=i1.value.trim();
      if(!/^\d{4,6}$/.test(p))return say('PIN 要 4～6 位數字');
      if(setup&&i2.value.trim()!==p)return say('兩次輸入的不一樣');
      var B=M.$('[data-y]');B.disabled=true;
      (setup?W.api('cred',{do:'pin',pin:p}):W.api('cred',{do:'get',key:'__check__',pin:p})).then(function(r){
        B.disabled=false;
        if(!r||!r.ok)return say(W.errText(r));
        if(r.cred)S.cred=r.cred;
        PIN.v=p;PIN.until=Date.now()+10*60000;clearTimeout(PIN.timer);PIN.timer=setTimeout(W.pinForget,10*60000);
        M.close('ok');ok(p);
      },function(e){B.disabled=false;say(e.message||'連線失敗');});
    }
    M.$('[data-y]').onclick=go; M.$('[data-n]').onclick=function(){M.close('n');};
    [i1,i2].forEach(function(x){if(x)x.addEventListener('keydown',function(e){if(e.key==='Enter')go();});});
  });
};
W.credGet=function(key){return W.getPin().then(function(pin){return W.call('cred',{do:'get',key:key,pin:pin});});};
W.credSet=function(key,text){return W.getPin('輸入 PIN 才能改帳密').then(function(pin){return W.call('cred',{do:'set',key:key,pin:pin,text:text});}).then(function(r){if(r.cred)S.cred=r.cred;W.emit('cred');return r;});};

/* ---------------- 雲端檔案 ---------------- */
var FC={};
W.fget=function(id,as){var k=id+'|'+(as||'');if(!FC[k])FC[k]=W.call('fget',{id:id,as:as||''}).catch(function(e){delete FC[k];throw e;});return FC[k];};
W.b64ToBlob=function(b64,mime){var bin=atob(b64),u=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);return new Blob([u],{type:mime||'application/octet-stream'});};
var URLS={};
W.blobUrl=function(id){ if(URLS[id])return Promise.resolve(URLS[id]); return W.fget(id).then(function(r){URLS[id]=URL.createObjectURL(W.b64ToBlob(r.b64,r.mime));return URLS[id];}); };
W.fileToB64=function(file){return new Promise(function(ok,no){var fr=new FileReader();fr.onload=function(){var s=String(fr.result);ok(s.slice(s.indexOf(',')+1));};fr.onerror=function(){no(fr.error);};fr.readAsDataURL(file);});};
W.bufToB64=function(buf){var u=new Uint8Array(buf),s='',CH=0x8000;for(var i=0;i<u.length;i+=CH)s+=String.fromCharCode.apply(null,u.subarray(i,i+CH));return btoa(s);};
W.extOf=function(name){var m=String(name||'').match(/\.([A-Za-z0-9]{1,8})$/);return m?m[1].toLowerCase():'';};
W.baseOf=function(name){return String(name||'').replace(/\.[A-Za-z0-9]{1,8}$/,'');};
W.typeOfFile=function(name,mime){var e=W.extOf(name);mime=mime||'';
  if(/^(msg|eml)$/.test(e)||mime==='message/rfc822')return 'Outlook信件';
  if(/^(doc|docx|odt|rtf)$/.test(e))return 'Word'; if(/^(xls|xlsx|xlsm|csv|ods)$/.test(e))return 'Excel'; if(/^(ppt|pptx|odp)$/.test(e))return 'PPT';
  if(/^(png|jpe?g|gif|webp|bmp|heic)$/.test(e)||/^image\//.test(mime))return '圖片'; return 'PDF・其他';};
W.upload=function(o){ /* o: kind, cat, step, base, file|b64, ext, mime, old, plat, pu */
  var p=o.file?W.fileToB64(o.file):Promise.resolve(o.b64);
  return p.then(function(b64){
    if(b64.length*0.75>25*1024*1024)throw new Error('檔案太大（上限 25 MB）');
    return W.call('up',{kind:o.kind,cat:o.cat||'',step:o.step||'',base:o.base||'檔案',ext:o.ext||(o.file?W.extOf(o.file.name):''),mime:o.mime||(o.file&&o.file.type)||'application/octet-stream',b64:b64,old:o.old||'',plat:o.plat||'',pu:o.pu||'',n:o.n||''});
  }).then(function(r){return r.file;});
};
W.drivePreview=function(fi,opt){ /* 嵌入 Google 雲端預覽；載不出來時可以改看縮圖 */
  if(!fi||!fi.id)return '<div class="v21-none">還沒有雲端原檔。按「✎ 更新」把檔案丟進來。</div>';
  var url='https://drive.google.com/file/d/'+encodeURIComponent(fi.id)+'/preview';
  return '<div class="v21-fwrap"><iframe class="v21-frame" src="'+url+'" title="'+esc(fi.name||'雲端預覽')+'" loading="lazy" allow="autoplay"></iframe>'
    +'<div class="v21-fnote"><span>Google 雲端預覽：'+esc(fi.name||'')+'</span><span style="flex:1"></span><span>看不到內容？</span><button type="button" class="v21-btn" data-wm9thumb="'+esc(fi.id)+'">改看縮圖</button><a class="v21-btn" href="'+esc(fi.url||('https://drive.google.com/file/d/'+fi.id+'/view'))+'" target="_blank" rel="noopener">在雲端開啟</a></div></div>';
};
document.addEventListener('click',function(e){
  var b=e.target.closest&&e.target.closest('[data-wm9thumb]'); if(!b)return;
  e.preventDefault();e.stopPropagation();
  var id=b.getAttribute('data-wm9thumb'),wrap=b.closest('.v21-fwrap'),fr=wrap&&wrap.querySelector('iframe');
  b.disabled=true;b.textContent='讀取縮圖…';
  W.fget(id,'thumb').then(function(r){
    if(r.none||!r.b64){b.textContent='這個檔案沒有縮圖';return;}
    var img=document.createElement('img');img.className='v21-img';img.alt='第一頁縮圖';img.src='data:'+r.mime+';base64,'+r.b64;
    if(fr)fr.replaceWith(img);b.remove();
  },function(err){b.disabled=false;b.textContent='改看縮圖';alert(err.message);});
},true);
W.imgPreview=function(fi){
  if(!fi||!fi.id)return '<div class="v21-none">還沒有圖片。按「✎ 更新」把圖片丟進來。</div>';
  return '<img class="v21-img v21-loading" alt="'+esc(fi.name||'')+'" data-wm9img="'+esc(fi.id)+'">';
};
W.hydrate=function(root){ /* 把 data-wm9img／信件內 data-fid 的圖片載進來 */
  W.$$('img[data-wm9img],img[data-fid]',root).forEach(function(im){
    if(im._wm9)return; im._wm9=1;
    var id=im.getAttribute('data-wm9img')||im.getAttribute('data-fid'); im.classList.add('v21-loading');
    W.blobUrl(id).then(function(u){im.src=u;im.classList.remove('v21-loading');},function(){im.alt='（圖片讀不到）';im.classList.remove('v21-loading');});
  });
};

/* ---------------- Markdown（Skill 的 MD 全文） ---------------- */
W.mdHtml=function(md){
  md=String(md||'').replace(/\r\n?/g,'\n'); var out='',fm='';
  var m=md.match(/^---\n([\s\S]*?)\n---\n?/); if(m){fm=m[1];md=md.slice(m[0].length);}
  if(fm)out+='<div class="fm">'+esc(fm)+'</div>';
  var lines=md.split('\n'),i=0,list=null;
  function inl(s){return esc(s).replace(/`([^`]+)`/g,'<code>$1</code>').replace(/\*\*([^*]+)\*\*/g,'<b>$1</b>').replace(/\[([^\]]+)\]\((https?:[^)\s]+)\)/g,'<a href="$2" target="_blank" rel="noopener">$1</a>');}
  function close(){if(list){out+='</'+list+'>';list=null;}}
  while(i<lines.length){
    var l=lines[i];
    if(/^```/.test(l)){close();var buf=[];i++;while(i<lines.length&&!/^```/.test(lines[i]))buf.push(lines[i++]);i++;out+='<pre>'+esc(buf.join('\n'))+'</pre>';continue;}
    var h=l.match(/^(#{1,4})\s+(.*)$/); if(h){close();var n=Math.min(3,h[1].length);out+='<h'+n+'>'+inl(h[2])+'</h'+n+'>';i++;continue;}
    if(/^\s*\|.*\|\s*$/.test(l)&&i+1<lines.length&&/^\s*\|?\s*:?-{2,}/.test(lines[i+1])){close();var rows=[];while(i<lines.length&&/^\s*\|.*\|\s*$/.test(lines[i])){rows.push(lines[i]);i++;}
      out+='<table>'+rows.filter(function(r,k){return k!==1;}).map(function(r,k){var c=r.trim().replace(/^\||\|$/g,'').split('|');return '<tr>'+c.map(function(x){return (k?'<td>':'<th>')+inl(x.trim())+(k?'</td>':'</th>');}).join('')+'</tr>';}).join('')+'</table>';continue;}
    var ul=l.match(/^\s*[-*]\s+(.*)$/),ol=l.match(/^\s*\d+[.)]\s+(.*)$/);
    if(ul||ol){var t=ul?'ul':'ol';if(list!==t){close();out+='<'+t+'>';list=t;}out+='<li>'+inl((ul||ol)[1])+'</li>';i++;continue;}
    close();
    if(!l.trim()){i++;continue;}
    out+='<p>'+inl(l)+'</p>';i++;
  }
  close();
  return '<div class="v21-md">'+out+'</div>';
};
W.utf8=function(b64){try{return new TextDecoder('utf-8').decode(Uint8Array.from(atob(b64),function(c){return c.charCodeAt(0);}));}catch(e){return '';}};

/* ---------------- 信件：.eml 產生 ---------------- */
function b64utf8(s){return W.bufToB64(new TextEncoder().encode(String(s)).buffer);}
function wrap76(s){return String(s).replace(/(.{76})/g,'$1\r\n');}
function hdr(s){s=String(s||'');return /^[\x20-\x7e]*$/.test(s)?s:'=?UTF-8?B?'+b64utf8(s)+'?=';}
W.emlBuild=function(o){ /* o: subj,to,cc,html（圖片用 cid:xxx），imgs:[{cid,mime,name,b64}] */
  var bd='wm9rel'+Math.random().toString(36).slice(2)+Date.now().toString(36);
  var html='<html><head><meta charset="utf-8"></head><body>'+(o.html||'')+'</body></html>';
  var L=['X-Unsent: 1','MIME-Version: 1.0','Subject: '+hdr(o.subj||'')];
  if(o.to)L.push('To: '+hdr(o.to)); if(o.cc)L.push('Cc: '+hdr(o.cc));
  L.push('Content-Type: multipart/related; boundary="'+bd+'"','','--'+bd,'Content-Type: text/html; charset=UTF-8','Content-Transfer-Encoding: base64','',wrap76(b64utf8(html)));
  (o.imgs||[]).forEach(function(im){L.push('--'+bd,'Content-Type: '+(im.mime||'image/png'),'Content-Transfer-Encoding: base64','Content-ID: <'+im.cid+'>','Content-Disposition: inline; filename="'+hdr(im.name||im.cid)+'"','',wrap76(im.b64));});
  L.push('--'+bd+'--','');
  return L.join('\r\n');
};
/* 範本內文：網頁看的版本（data-fid 圖片）→ 寄信／複製用 */
W.mailParts=function(t,how){ /* how: 'cid' → .eml；'data' → 複製 */
  var tmp=document.createElement('div'); tmp.innerHTML=stripRm(String(t.html||''));
  var ims=W.$$('img[data-fid]',tmp), jobs=ims.map(function(im,i){ return W.fget(im.getAttribute('data-fid')).then(function(r){return {im:im,r:r,i:i};},function(){return {im:im,r:null,i:i};}); });
  return Promise.all(jobs).then(function(rs){
    var imgs=[];
    rs.forEach(function(x){
      if(!x.r){x.im.remove();return;}
      if(how==='cid'){var cid='img'+(x.i+1)+'@wm9';x.im.setAttribute('src','cid:'+cid);imgs.push({cid:cid,mime:x.r.mime,name:(x.r.meta&&x.r.meta.name)||cid,b64:x.r.b64});}
      else x.im.setAttribute('src','data:'+x.r.mime+';base64,'+x.r.b64);
      x.im.removeAttribute('data-fid'); x.im.classList.remove('v21-loading');
    });
    return {html:tmp.innerHTML,imgs:imgs,text:W.htmlText(tmp.innerHTML)};
  });
};
function stripRm(h){h=String(h||'');if(h.indexOf('data-rm')<0)return h;var d=document.createElement('div');d.innerHTML=h;W.$$('mark[data-rm]',d).forEach(function(m){var p=m.parentNode;while(m.firstChild)p.insertBefore(m.firstChild,m);p.removeChild(m);});return d.innerHTML;}
W.download=function(name,blob){var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove();},3000);};
W.safeName=function(s){return String(s||'範本').replace(/[\\\/:*?"<>|\r\n]+/g,'_').slice(0,80);};

/* ---------------- 信件：讀 .eml ---------------- */
function qpDecode(s){return s.replace(/=\r?\n/g,'').replace(/=([0-9A-F]{2})/gi,function(_,h){return String.fromCharCode(parseInt(h,16));});}
function bytesOf(s){var u=new Uint8Array(s.length);for(var i=0;i<s.length;i++)u[i]=s.charCodeAt(i)&255;return u;}
function decodeBytes(u,cs){cs=String(cs||'utf-8').toLowerCase().replace(/^cp/,'windows-');if(cs==='big5-hkscs')cs='big5';try{return new TextDecoder(cs).decode(u);}catch(e){return new TextDecoder('utf-8').decode(u);}}
function decodeWords(s){return String(s||'').replace(/=\?([^?]+)\?([BbQq])\?([^?]*)\?=/g,function(_,cs,enc,txt){var raw=enc.toUpperCase()==='B'?atob(txt.replace(/\s/g,'')):qpDecode(txt.replace(/_/g,' '));return decodeBytes(bytesOf(raw),cs);}).replace(/\?=\s+=\?/g,'');}
function parseHeaders(t){var h={},cur=null;t.split(/\r?\n/).forEach(function(l){if(/^\s/.test(l)&&cur){h[cur]+=' '+l.trim();return;}var m=l.match(/^([^:]+):\s*(.*)$/);if(m){cur=m[1].toLowerCase();h[cur]=(h[cur]?h[cur]+', ':'')+m[2];}});return h;}
function param(v,k){var m=String(v||'').match(new RegExp(k+'\\s*=\\s*"?([^";]+)"?','i'));return m?m[1]:'';}
function parsePart(raw,acc){
  var i=raw.search(/\r?\n\r?\n/); if(i<0)return;
  var H=parseHeaders(raw.slice(0,i)), body=raw.slice(i).replace(/^\r?\n\r?\n/,'');
  var ct=H['content-type']||'text/plain', te=(H['content-transfer-encoding']||'').toLowerCase();
  if(/^multipart\//i.test(ct)){var bd=param(ct,'boundary');if(!bd)return;body.split('--'+bd).slice(1).forEach(function(p){if(/^--/.test(p))return;parsePart(p.replace(/^\r?\n/,''),acc);});return;}
  var bin=te==='base64'?atob(body.replace(/\s+/g,'')):te==='quoted-printable'?qpDecode(body):body;
  if(/^text\/html/i.test(ct)&&!acc.html)acc.html=decodeBytes(bytesOf(bin),param(ct,'charset')||'utf-8');
  else if(/^text\/plain/i.test(ct)&&!acc.text&&!/attachment/i.test(H['content-disposition']||''))acc.text=decodeBytes(bytesOf(bin),param(ct,'charset')||'utf-8');
  else if(/^image\//i.test(ct)){acc.imgs.push({cid:(H['content-id']||'').replace(/[<>\s]/g,''),mime:ct.split(';')[0].trim(),name:decodeWords(param(H['content-disposition'],'filename')||param(ct,'name')),b64:btoa(bin)});}
}
W.parseEml=function(text){
  var acc={html:'',text:'',imgs:[]}, i=text.search(/\r?\n\r?\n/), H=parseHeaders(text.slice(0,i));
  parsePart(text,acc);
  return {subj:decodeWords(H['subject']||''),to:decodeWords(H['to']||''),cc:decodeWords(H['cc']||''),html:acc.html||(acc.text?esc(acc.text).replace(/\n/g,'<br>'):''),imgs:acc.imgs};
};

/* ---------------- 信件：讀 Outlook .msg ---------------- */
/* RTF 包住的 HTML（\fromhtml1）拆回 HTML；中文用 \ansicpg 指定的碼頁解 */
W.rtfToHtml=function(rtf){
  if(!/\\fromhtml1/.test(rtf))return '';
  var cp=(rtf.match(/\\ansicpg(\d+)/)||[])[1]||'1252', dec;
  try{dec=new TextDecoder(cp==='950'?'big5':cp==='936'?'gbk':cp==='932'?'shift_jis':cp==='65001'?'utf-8':'windows-'+cp);}catch(e){dec=new TextDecoder('windows-1252');}
  var out='',bytes=[],i=0,n=rtf.length,stack=[{html:false,skip:false,sup:false,uc:1}],st=stack[0],pendSkip=0;
  function flush(){if(bytes.length){out+=dec.decode(new Uint8Array(bytes));bytes=[];}}
  function emit(s){if(st.skip)return;if(st.sup&&!st.html)return;flush();out+=s;}
  function emitByte(b){if(st.skip)return;if(st.sup&&!st.html)return;bytes.push(b);}
  var SKIPDEST={fonttbl:1,colortbl:1,stylesheet:1,info:1,pict:1,object:1,header:1,footer:1,listtable:1,listoverridetable:1,rsidtbl:1,generator:1,xmlnstbl:1,themedata:1,colorschememapping:1,latentstyles:1,datastore:1,mmathPr:1,pgdsctbl:1};
  while(i<n){
    var c=rtf[i];
    if(c==='{'){stack.push(Object.assign({},st,{dest:false}));st=stack[stack.length-1];i++;
      if(rtf.substr(i,2)==='\\*'){ var m0=rtf.slice(i).match(/^\\\*\\([a-z]+)(-?\d+)?\s?/); if(m0&&m0[1]==='htmltag'){st.html=true;st.sup=false;i+=m0[0].length;continue;} if(m0&&m0[1]==='mhtmltag'){st.skip=true;i+=m0[0].length;continue;} st.skip=true; }
      continue;}
    if(c==='}'){flush();stack.pop();st=stack[stack.length-1]||stack[0];if(!stack.length){stack=[st];}i++;continue;}
    if(c==='\\'){
      var nx=rtf[i+1];
      if(nx==="'"){var hx=parseInt(rtf.substr(i+2,2),16);if(pendSkip>0){pendSkip--;}else emitByte(hx);i+=4;continue;}
      if(nx==='\\'||nx==='{'||nx==='}'){emit(nx);i+=2;continue;}
      if(nx==='~'){emit('\u00a0');i+=2;continue;}
      if(nx==='\r'||nx==='\n'){emit('\n');i+=2;continue;}
      var m=rtf.slice(i,i+40).match(/^\\([a-zA-Z]+)(-?\d+)?\s?/);
      if(!m){i+=2;continue;}
      var w=m[1],arg=m[2]!=null?+m[2]:null; i+=m[0].length;
      if(SKIPDEST[w]){st.skip=true;continue;}
      if(w==='htmlrtf'){st.sup=arg!==0;continue;}
      if(w==='par'||w==='line'){emit('\r\n');continue;}
      if(w==='tab'){emit('\t');continue;}
      if(w==='uc'){st.uc=arg==null?1:arg;continue;}
      if(w==='u'){var cc=arg<0?arg+65536:arg;emit(String.fromCharCode(cc));pendSkip=st.uc;continue;}
      continue;
    }
    if(c==='\r'||c==='\n'){i++;continue;}
    if(pendSkip>0){pendSkip--;i++;continue;}
    emitByte(c.charCodeAt(0)&255);
    i++;
  }
  flush();
  return out;
};
W.parseMsg=function(buf){
  var L=window.WM9MSG; if(!L)throw new Error('讀 .msg 的元件沒有載入');
  var R=new L.MsgReader(buf), d=R.getFileData();
  if(d.error)throw new Error('.msg 檔讀不了：'+d.error);
  /* 舊版（非 Unicode）.msg：照檔案裡記的碼頁重讀一次 */
  if(/[\u0080-\u00ff]/.test(String(d.subject||'')+String(d.body||'').slice(0,400))){
    var cp=+(d.messageCodepage||0), ic=+(d.internetCodepage||0), cands=[];
    if(cp&&cp!==65001&&cp!==1200)cands.push(cp);
    if(ic>=50220&&ic<=50222)cands.push(932); else if(ic===950||ic===936||ic===932||ic===949)cands.push(ic);
    [950,936,932,949].forEach(function(x){if(cands.indexOf(x)<0)cands.push(x);});
    for(var ci=0;ci<cands.length;ci++){
      try{var R2=new L.MsgReader(buf);R2.parserConfig={ansiEncoding:'cp'+cands[ci]};var d2=R2.getFileData();
        var sj=String(d2.subject||'')+String(d2.body||'').slice(0,400);
        if(!d2.error&&sj.indexOf('\ufffd')<0&&/[\u3040-\u9fff]/.test(sj)){R=R2;d=d2;break;}}catch(e){}
    }
  }
  var html='';
  if(d.bodyHtml)html=d.bodyHtml;
  else if(d.html){try{html=new TextDecoder('utf-8').decode(d.html);}catch(e){}}
  if(!html&&d.compressedRtf){try{var rtfBytes=L.decompressRTF(Array.from(d.compressedRtf));var rtf='';for(var i=0;i<rtfBytes.length;i++)rtf+=String.fromCharCode(rtfBytes[i]);html=W.rtfToHtml(rtf);}catch(e){console.warn(e);}}
  if(!html&&d.body)html=esc(d.body).replace(/\r?\n/g,'<br>');
  var imgs=[];
  (d.attachments||[]).forEach(function(a,i){
    var mime=a.attachMimeTag||'', nm=a.fileName||a.name||('附件'+(i+1));
    if(!/^image\//.test(mime)&&!/\.(png|jpe?g|gif|bmp|webp)$/i.test(nm))return;
    try{var at=R.getAttachment(i); imgs.push({cid:(a.pidContentId||'').replace(/[<>\s]/g,''),mime:mime||('image/'+(W.extOf(nm)==='jpg'?'jpeg':W.extOf(nm)||'png')),name:nm,b64:W.bufToB64(at.content.buffer?at.content.buffer.slice(at.content.byteOffset||0,(at.content.byteOffset||0)+at.content.byteLength):at.content)});}catch(e){console.warn(e);}
  });
  var rec=d.recipients||[], to=rec.filter(function(r){return !r.recipType||r.recipType==='to';}).map(function(r){return r.name||r.email;}).join('; '), cc=rec.filter(function(r){return r.recipType==='cc';}).map(function(r){return r.name||r.email;}).join('; ');
  return {subj:d.subject||'',to:to,cc:cc,html:html,imgs:imgs};
};
/* HTML 裡的 <body> 內容、cid 圖片換成待上傳的圖 */
W.mailBody=function(html){ var m=String(html||'').match(/<body[^>]*>([\s\S]*)<\/body>/i); return m?m[1]:String(html||''); };

/* ---------------- 貼上：Outlook 的 RTF 裡撈圖片 ---------------- */
W.rtfImages=function(rtf){
  var out=[],pos=0;
  while((pos=rtf.indexOf('\\pict',pos))>=0){
    var i=pos+5,depth=0,ctl='',hex=[];
    if(/[a-z]/.test(rtf[i]||'')){pos=i;continue;}
    while(i<rtf.length){
      var c=rtf[i];
      if(c==='{'){depth++;i++;continue;}
      if(c==='}'){if(depth===0)break;depth--;i++;continue;}
      if(depth>0){i++;continue;}
      if(c==='\\'){var m=rtf.slice(i,i+40).match(/^\\([a-z]+)(-?\d+)?\s?/);if(m){ctl+=' '+m[1];i+=m[0].length;continue;}i+=2;continue;}
      if(/[0-9a-fA-F]/.test(c))hex.push(c);
      i++;
    }
    pos=i;
    var mime=/\bpngblip\b/.test(ctl)?'image/png':/\bjpegblip\b/.test(ctl)?'image/jpeg':null;
    if(!mime||hex.length<200)continue;
    var h=hex.join(''),u=new Uint8Array(h.length>>1);for(var k=0;k<u.length;k++)u[k]=parseInt(h.substr(k*2,2),16);
    out.push({mime:mime,b64:W.bufToB64(u.buffer)});
  }
  return out;
};
})();

/* v21（第 9 批）：子任務視窗的【SOP】【範本】【Skill】【Agent Memory】頁籤＋「✎ 更新」 */
(function(){
'use strict';
var W=window.WM9; if(!W||W.__work)return; W.__work=true;
var esc=W.esc, S=W.S;
var CUR=W.CUR={tab:'sop',tpl:null,skill:null,md:{},credShow:{}};

/* ---------------- 循環步驟：讀五欄 ---------------- */
/* 新的 SOP 五欄由 dashScript 的 parseSteps 直接讀（url／step／prm／hand／ref） */
W.step=function(cat,no){return (window.APP&&APP.steps||[]).filter(function(s){return s.cat===cat&&String(s.no)===String(no);})[0]||null;};
W.stepKey=function(cat,no){var n=parseFloat(no);return cat+'#'+(isNaN(n)?no:n);};
W.nextStep=function(cat,no){var a=(APP.steps||[]).filter(function(s){return s.cat===cat&&s.no>+no;}).sort(function(a,b){return a.no-b.no;});return a[0]||null;};
W.skillsFor=function(cat,no){
  no=parseFloat(no);
  return S.skills.filter(function(o){
    if(/已被取代|不掛/.test(o['狀態']||''))return false;
    return W.links(o['掛載步驟']).some(function(l){return l.cat===cat&&(l.no==null||l.no===no);});
  });
};
W.tplsFor=function(cat,no){try{return window.TPLLIB.forStep(cat,no)||[];}catch(e){return [];}};
W.syncState=function(o){
  var c=String(o['雲端備份日期']||'').slice(0,10), a=String(o['AI 帳號更新日期']||'').slice(0,10);
  if(!c&&!a)return {k:'none',t:'雲端還沒有備份'};
  if(c&&!a)return {k:'warn',t:'⚠ 還不知道 AI 帳號裡是不是同一版'};
  if(!c&&a)return {k:'none',t:'雲端還沒有備份'};
  if(c>a)return {k:'warn',t:'⚠ 雲端比 AI 帳號新，還沒同步'};
  if(a>c)return {k:'warn',t:'⚠ AI 帳號比雲端新，雲端備份要更新'};
  return {k:'ok',t:'已同步（'+W.md(c)+'）'};
};

/* Agent Memory 掛在子任務：用「專案＋子任務名稱」對；紀錄沒填專案時只比子任務名稱 */
W.amNorm=function(s){return String(s==null?'':s).replace(/\s+/g,' ').trim();};
W.amFor=function(proj,name){
  proj=W.amNorm(proj); name=W.amNorm(name); if(!name)return [];
  return (S.ams||[]).filter(function(o){
    if(o['審核狀態']==='範本'||W.amNorm(o['子任務名稱'])!==name)return false;
    var p=W.amNorm(o['專案']); return !p||!proj||p===proj;
  }).sort(function(x,y){return String(y['執行日期']||'').localeCompare(String(x['執行日期']||''))||String(y['紀錄ID']).localeCompare(String(x['紀錄ID']));});
};
W.amUrl=function(u){u=String(u||'').trim();return /^https:\/\/(drive|docs)\.google\.com\//.test(u)?u:'';};
W.amCard=function(o){
  var id=o['紀錄ID'], url=W.amUrl(o['雲端檔案（預覽連結）']), st=o['審核狀態']||'';
  return '<div class="v21-skc" data-amc="'+esc(id)+'">'+W.pendBanner('am',id,o['子任務名稱'])
    +'<div class="hd"><span class="nm">'+esc(id)+'　'+esc(o['執行日期']?W.mdFull(o['執行日期']):'日期待補')+'</span>'+(o['執行 Agent']?'<span class="v21-st">'+esc(o['執行 Agent'])+'</span>':'')+(st?'<span class="'+(st==='待審核'?'v21-sync':'v21-st')+'">'+esc(st)+'</span>':'')+'</div>'
    +(o['SOP / Skill 版本']?'<div class="use" style="font-size:12px">SOP / Skill 版本：'+esc(o['SOP / Skill 版本'])+'</div>':'')
    +(o['備註']?'<div class="use" style="font-size:12px">'+W.richText(o['備註'])+'</div>':'')
    +'<div class="v21-row" style="gap:6px">'+(url?'<a class="v21-btn" href="'+esc(url)+'" target="_blank" rel="noopener">☁ 預覽 '+esc(o['MD 檔名']||'MD 檔')+'</a>':'<span class="v21-empty" style="font-size:12px">'+(o['MD 檔名']?esc(o['MD 檔名'])+'（還沒有預覽連結）':'還沒有 MD 檔')+'</span>')
    +'<button type="button" class="v21-btn" data-wamedit="'+esc(id)+'">✎ 更新這個</button></div></div>';
};
function amHtml(proj,name,A){
  var h='<div class="v21-note">每次執行這個子任務的 Agent 工作記憶。MD 全文放雲端「工作管理系統/Agent Memory」，這裡只放索引和預覽連結；用「專案＋子任務名稱」掛到子任務。</div>';
  if(!W.amNorm(name))return h+'<div class="v21-none">先在左邊填好子任務名稱，才能掛 Agent Memory。</div>';
  if(!A.length)return h+'<div class="v21-none">🧠 這個子任務還沒有 Agent Memory<button type="button" class="v21-btn" data-wnewam>＋ 新增 Agent Memory 到這個子任務</button><button type="button" class="v21-btn" data-wlib="am">📚 資料庫</button></div>';
  return h+'<div class="v21-skl">'+A.map(W.amCard).join('')+'</div><div class="v21-row" style="gap:6px;margin-top:8px"><button type="button" class="v21-btn" data-wnewam>＋ 再新增一筆</button></div>';
}
function subOf(){var n=document.getElementById('dgN'),p=document.getElementById('dgP');return {name:n?n.value:'',proj:p?p.value:''};}

/* ---------------- 子任務視窗的做事區 ---------------- */
function catNo(){var c=document.getElementById('dgCat'),s=document.getElementById('dgStp');return {cat:c?c.value:'',no:s?s.value:''};}
window.__v21ShowSop=function(){
  var box=document.getElementById('dgTpl'), sop=document.getElementById('dgSop');
  if(!box||!W.editing())return;
  if(sop){sop.classList.add('v21-hide');sop.innerHTML='';sop.style.display='none';}
  if(!S.ready){box.className='v21-work';box.innerHTML='<div class="v21-body"><div class="v21-empty">SOP、範本和 Skill 載入中…</div></div>';return;}
  W.renderWork(box);
};
window.V18TPLREFRESH=function(){var b=document.getElementById('dgTpl');if(b&&W.editing()&&S.ready)W.renderWork(b);};
W.refreshWork=function(){var b=document.getElementById('dgTpl');if(b&&S.ready&&b.classList.contains('v21-work'))W.renderWork(b);};
W.on(function(k){ if(k==='saved'||k==='pend'||k==='cred'||k==='pinOff'||k==='data')W.refreshWork(); });
document.addEventListener('change',function(e){var id=e.target&&e.target.id;if((id==='dgN'||id==='dgP')&&CUR.tab==='am')W.refreshWork();},true);

W.renderWork=function(box){
  var cn=catNo(), cat=cn.cat, no=cn.no, has=!!(cat&&no!=='');
  var T=has?W.tplsFor(cat,no):[], K=has?W.skillsFor(cat,no):[], key=has?W.stepKey(cat,no):'';
  var pS=has&&W.pendFor('sop',key).length, pT=T.some(function(t){return W.pendFor('tpl',t.id).length;}), pK=K.some(function(o){return W.pendFor('skill',o['Skill ID']).length;});
  var su=subOf(), A=W.amFor(su.proj,su.name), pA=A.some(function(o){return W.pendFor('am',o['紀錄ID']).length;});
  box.className='v21-work';
  var tab=function(k,lb,n,pd){return '<button type="button" role="tab" class="v21-tab'+(CUR.tab===k?' on':'')+'" data-wtab="'+k+'" aria-selected="'+(CUR.tab===k)+'">'+lb+(n!=null?'<span class="n">'+n+'</span>':'')+(pd?'<span class="pd" title="有 agent 改過、待你確認"></span>':'')+'</button>';};
  var body='';
  if(CUR.tab==='am')body='<div class="v21-body" role="tabpanel">'+amHtml(su.proj,su.name,A)+'</div>';
  else if(!has)body='<div class="v21-body"><div class="v21-empty">選好類別和循環步驟，這裡會出現這一步的 SOP、範本和 Skill。</div></div>';
  else if(CUR.tab==='sop')body='<div class="v21-body" role="tabpanel">'+sopHtml(cat,no,key)+'</div>';
  else if(CUR.tab==='tpl')body=tplHtml(cat,no,T);
  else body='<div class="v21-body" role="tabpanel">'+skillHtml(cat,no,K)+'</div>';
  box.innerHTML='<div class="v21-tabs" role="tablist">'+tab('sop','SOP',null,pS)+tab('tpl','範本',T.length,pT)+tab('skill','Skill',K.length,pK)+tab('am','Agent Memory',A.length,pA)
    +(has||CUR.tab==='am'?'<button type="button" class="v21-upd" data-wupd title="在哪個頁籤按，就更新那一類">✎ 更新</button>':'')+'</div>'+body;
  W.$$('[data-wtab]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();CUR.tab=b.dataset.wtab;W.renderWork(box);};});
  var u=box.querySelector('[data-wupd]'); if(u)u.onclick=function(e){e.preventDefault();e.stopPropagation();
    if(CUR.tab==='am'){var a0=A.filter(function(x){return x['紀錄ID']===CUR.am;})[0]||A[0]||null;W.openAmDlg(a0,{proj:su.proj,name:su.name});}
    else if(CUR.tab==='sop')W.openSopDlg(cat,no);
    else if(CUR.tab==='tpl'){var t=T.filter(function(x){return x.key===CUR.tpl;})[0]||T[0]||null;W.openTplDlg(cat,no,t);}
    else {var o=K.filter(function(x){return x['Skill ID']===CUR.skill;})[0]||K[0]||null;W.openSkillDlg(cat,no,o);}
  };
  bindBody(box,cat,no,key,T,K);
  W.hydrate(box);
};

/* ---------------- Agent Memory：新增／更新 ---------------- */
W.AMST=['待審核','已修正','已核准','不保留','範本'];
W.openAmDlg=function(o,opt){
  opt=opt||{};
  var isNew=!o, cur=o||{'專案':opt.proj||'','子任務名稱':opt.name||'','執行日期':W.today(),'審核狀態':'待審核'};
  var all=(typeof FULL!=='undefined'&&FULL&&FULL.t)||[], projs=[]; all.forEach(function(x){if(x.p&&projs.indexOf(x.p)<0)projs.push(x.p);});
  var f=function(k,lb,hint,rows,attr){var v=esc(cur[k]||'');return '<label class="v21-fld">'+lb+(hint?' <span class="h">'+hint+'</span>':'')+(rows?'<textarea data-k="'+esc(k)+'" rows="'+rows+'">'+v+'</textarea>':'<input data-k="'+esc(k)+'" value="'+v+'"'+(attr||'')+'>')+'</label>';};
  var agents=W.agents.slice(); if(cur['執行 Agent']&&agents.indexOf(cur['執行 Agent'])<0)agents.unshift(cur['執行 Agent']);
  var sts=W.AMST.slice(); if(cur['審核狀態']&&sts.indexOf(cur['審核狀態'])<0)sts.unshift(cur['審核狀態']);
  var sel=function(k,lb,opts){return '<label class="v21-fld">'+lb+'<select data-k="'+esc(k)+'"><option value=""></option>'+opts.map(function(x){return '<option'+(x===(cur[k]||'')?' selected':'')+'>'+esc(x)+'</option>';}).join('')+'</select></label>';};
  var M=W.modal({cls:'lg',title:isNew?'新增 Agent Memory':'更新 Agent Memory',sub:(cur['紀錄ID']?esc(cur['紀錄ID'])+'・':'')+esc(cur['子任務名稱']||''),sticky:true,
    body:W.pendBanner('am',cur['紀錄ID'],cur['子任務名稱'])
      +'<div class="v21-note">MD 全文放雲端「工作管理系統/Agent Memory」資料夾（檔名＝子任務名稱_YYYYMMDD.md），這裡只存索引和預覽連結。用「專案＋子任務名稱」掛到子任務，子任務改名後要回來這裡改。</div>'
      +'<div class="v21-grid2">'
      +'<label class="v21-fld">專案 <span class="h">掛到哪個專案</span><input data-k="專案" list="v21aml1" value="'+esc(cur['專案']||'')+'"><datalist id="v21aml1">'+projs.map(function(p){return '<option value="'+esc(p)+'">';}).join('')+'</datalist></label>'
      +'<label class="v21-fld">子任務名稱 <span class="h">要跟子任務名稱一字不差</span><input data-k="子任務名稱" list="v21aml2" value="'+esc(cur['子任務名稱']||'')+'"><datalist id="v21aml2"></datalist></label>'
      +f('Task ID','Task ID','（選填）')+'<div class="v21-row" style="gap:12px;align-items:flex-end">'+f('執行日期','執行日期','',0,' type="date"')+sel('審核狀態','審核狀態',sts)+'</div>'
      +sel('執行 Agent','執行 Agent',agents)+f('SOP / Skill 版本','SOP / Skill 版本','例：S012 v2、範本 T025')
      +f('MD 檔名','MD 檔名','子任務名稱_YYYYMMDD.md')+f('雲端檔案（預覽連結）','雲端預覽連結','貼雲端硬碟的檔案連結')
      +'<label class="v21-fld span2" style="grid-column:1/-1">備註<textarea data-k="備註" rows="3">'+esc(cur['備註']||'')+'</textarea></label>'
      +'</div><div data-msg></div>',
    foot:(!isNew?'<button type="button" class="v21-btn warn" data-del>刪除這筆</button>':'')+W.byField('am')+'<span class="sp"></span><span class="hint">按儲存就立刻生效</span><button type="button" class="v21-btn" data-n>取消</button><button type="button" class="v21-btn pri" data-y>儲存</button>',
    beforeClose:function(v){return M.guard?M.guard(v):true;}});
  var FIELDS=['專案','子任務名稱','Task ID','執行日期','執行 Agent','SOP / Skill 版本','審核狀態','MD 檔名','雲端檔案（預覽連結）','備註'];
  function vals(){var r={};FIELDS.forEach(function(k){var x=M.$('[data-k="'+k+'"]');r[k]=x?x.value.replace(/\r\n?/g,'\n').replace(/\s+$/,''):'';});return r;}
  function fillSubs(){var p=W.amNorm(M.$('[data-k="專案"]').value),seen={};
    M.$('#v21aml2').innerHTML=all.filter(function(x){return !p||W.amNorm(x.p)===p;}).map(function(x){var n=x.nf||x.n||'';if(!n||seen[n])return '';seen[n]=1;return '<option value="'+esc(n)+'">';}).join('');}
  fillSubs(); M.$('[data-k="專案"]').addEventListener('input',fillSubs);
  var snap=JSON.stringify(vals());
  function say(h,c){M.$('[data-msg]').innerHTML=h?'<div class="v21-msg '+(c||'info')+'">'+h+'</div>':'';}
  W.guardDirty(M,function(){return JSON.stringify(vals())!==snap;},save);
  function save(){
    var v=vals(); if(!W.amNorm(v['子任務名稱'])){say('請填子任務名稱','err');return;}
    if(v['雲端檔案（預覽連結）']&&!W.amUrl(v['雲端檔案（預覽連結）'])){say('預覽連結要是雲端硬碟的連結（https://drive.google.com/… 或 https://docs.google.com/…）','err');return;}
    if(!v['MD 檔名']&&v['執行日期'])v['MD 檔名']=W.amNorm(v['子任務名稱'])+'_'+v['執行日期'].replace(/-/g,'')+'.md';
    var by=M.$('[data-by]').value, B=M.$('[data-y]'); B.disabled=true; var L=W.busy('儲存 Agent Memory…');
    var before={}; if(!isNew)FIELDS.forEach(function(k){before[k]=o[k]||'';});
    var aft={}; Object.keys(v).forEach(function(k){if(isNew?v[k]:String(before[k]||'')!==String(v[k]||''))aft[k]=v[k];});
    W.save('am',isNew?'':o['紀錄ID'],before,aft,{by:by,isNew:isNew,label:v['子任務名稱']}).then(function(r){
      if(!r||!r.ok){L.fail();B.disabled=false;return;}
      L.done('完成'); M.close('saved'); CUR.am=r.key; CUR.tab='am'; W.refreshWork(); if(opt.after)opt.after(r);
      W.toast(r.pend?'✓ 已存，標成「待確認」':'✓ Agent Memory 已存');
    }).catch(function(e){L.fail();B.disabled=false;say('沒有存成功：'+esc(e.message),'err');});
  }
  M.$('[data-y]').onclick=save; M.$('[data-n]').onclick=function(){M.close('n');};
  var del=M.$('[data-del]'); if(del)del.onclick=function(){
    W.confirm('刪除 Agent Memory','確定刪除「'+esc(o['紀錄ID'])+' '+esc(o['子任務名稱'])+'」這筆索引？雲端的 MD 檔不會刪。','刪除').then(function(y){
      if(!y)return; var bf={};FIELDS.forEach(function(k){bf[k]=o[k]||'';});
      W.save('am',o['紀錄ID'],bf,{},{del:true,by:M.$('[data-by]').value,label:o['子任務名稱']}).then(function(r){if(r&&r.ok){W.toast('✓ 已刪除');M.forceClose=true;M.close('saved');W.refreshWork();if(opt.after)opt.after(r);}}).catch(function(e){alert(e.message);});
    });
  };
};

/* ---- SOP 頁籤 ---- */
function sec(lb,ct){return '<div class="v21-sec"><div class="lb">'+lb+'</div><div class="ct">'+ct+'</div></div>';}
function stepsView(s){
  s=String(s||'').trim(); if(!s)return '<span class="v21-empty">（還沒寫）</span>';
  var lines=s.split('\n');
  if(lines.length>1&&lines.every(function(l){return !l.trim()||/^\s*(\d+[\.、)]|•|-)\s*/.test(l);})){
    var num=lines.filter(function(l){return /^\s*\d+[\.、)]/.test(l);}).length===lines.filter(function(l){return l.trim();}).length;
    return '<'+(num?'ol':'ul')+'>'+lines.filter(function(l){return l.trim();}).map(function(l){return '<li>'+W.richLine(l.replace(/^\s*(\d+[\.、)]|•|-)\s*/,''))+'</li>';}).join('')+'</'+(num?'ol':'ul')+'>';
  }
  return W.richText(s);
}
function prmView(s){
  s=String(s||'').trim(); if(!s)return '<span class="v21-empty">（還沒寫）</span>';
  var blocks=s.split(/\n(?=【)/).map(function(b){return b.replace(/^\n+|\n+$/g,'');}).filter(Boolean);
  return blocks.map(function(b,i){var mono=/\b(select|declare|from|where)\b/i.test(b)?' v21-mono':'';
    return '<div class="v21-box'+mono+'"><button type="button" class="v21-btn cp" data-wm9copy="'+esc(W.plainMk(b))+'">📋 複製</button>'+W.richText(b)+'</div>';}).join('');
}
function sopHtml(cat,no,key){
  var st=W.step(cat,no)||{}, h=W.pendBanner('sop',key,cat+' 第 '+no+' 步'), nx=W.nextStep(cat,no), n=S.cred.n[key]||0;
  if(W.workLabel)h+=W.workLabel(cat,no,st.name);
  h+=sec('步驟',stepsView(st.step));
  h+=sec('網址・路徑',st.url?W.richText(st.url):'<span class="v21-empty">（還沒寫）</span>');
  if(n)h+=sec('🔒 帳密',credView(key,n));
  h+=sec('提示詞／指令',prmView(st.prm));
  h+=sec('交棒',(st.hand?W.richText(st.hand):'<span class="v21-empty">（還沒寫）</span>')+'<span class="v21-nx">'+(nx?'下一步：#'+esc(nx.no)+' '+esc(nx.name)+'（系統自動帶出）':'這是這個類別的最後一步')+'</span>');
  h+=sec('參考',st.ref?W.richText(st.ref):'<span class="v21-empty">這一步沒有參考資料</span>');
  return h;
}
function credView(key,n){
  var show=CUR.credShow[key];
  if(show&&W.pinActive())return '<div class="v21-cred">'+show.split('\n').filter(function(l){return l.trim();}).map(function(l){return '<div class="ln"><code>'+esc(l)+'</code><button type="button" class="v21-btn" data-wcred="'+esc(l)+'">📋</button></div>';}).join('')
    +'<button type="button" class="v21-btn" data-wcredhide>藏起來</button></div>';
  return '<div class="v21-cred"><span>'+n+' 行</span><span class="dots">••••••••</span><button type="button" class="v21-btn" data-wcredshow="'+esc(key)+'">顯示</button><span class="v21-empty" style="font-size:11.5px">要輸入 PIN</span></div>';
}
/* ---- 範本頁籤 ---- */
function tplHtml(cat,no,T){
  if(!T.length)return '<div class="v21-body"><div class="v21-none">📎 這一步還沒有範本<button type="button" class="v21-btn" data-wnewtpl>＋ 新增範本到這一步</button><button type="button" class="v21-btn" data-wlib>📚 資料庫</button></div></div>';
  var t=T.filter(function(x){return x.key===CUR.tpl;})[0]||T[0]; CUR.tpl=t.key;
  var chips=T.length>1?'<div class="v21-tchips">'+T.map(function(x){return '<button type="button" class="v21-tchip'+(x.key===t.key?' on':'')+'" data-wtpl="'+esc(x.key)+'" title="'+esc(x.type+'：'+x.name)+'">'+(W.TICON[x.type]||'•')+' '+esc(x.name)+(W.pendFor('tpl',x.id).length?' ⚠':'')+'</button>';}).join('')+'</div>':'';
  return '<div class="v21-body flush" role="tabpanel">'+chips+'<div class="v21-tbody">'+(T.length===1?'<div style="font-weight:700;margin-bottom:4px">'+(W.TICON[t.type]||'•')+' '+esc(t.name)+'</div>':'')+W.pendBanner('tpl',t.id,t.name)+W.tplBody(t)+'</div><div class="v21-act">'+W.tplActs(t)+'</div></div>';
}
W.tplBody=function(t){
  var h=t.use?'<p class="v21-use">'+esc(t.use)+'</p>':'';
  var ty=t.type;
  if(ty==='Outlook信件'){
    h+='<div class="tplMeta"><b>主旨</b>　'+esc(t.subj||'（空白）')+'<br><b>收件人</b>　'+esc(t.to||'（空白）')+(t.cc?'<br><b>副本</b>　'+esc(t.cc):'')+(t.note?'<br><b>備註</b>　'+esc(t.note):'')+'</div>';
    h+='<div class="tplPrev v21-mail">'+W.mailView(t)+'</div>';
    return h;
  }
  if(ty==='圖片'){ if(t.finfo)return h+W.imgPreview(t.finfo); }
  else if(W.FILETYPE[ty]){
    if(t.finfo)return h+W.drivePreview(t.finfo);
    if(t.html)return h+'<div class="v21-msg info">雲端還沒有原檔，先顯示系統裡的舊內文。按「✎ 更新」把原檔丟進來。</div>'+(window.TPLLIB?TPLLIB.bodyHTML(t):'');
    return h+W.drivePreview(null);
  }
  if(t.note)h+='<div class="tplMeta"><b>備註</b>　'+esc(t.note)+'</div>';
  if(!t.html)return h+'<div class="v21-empty">沒有內容。</div>';
  return h+'<div class="tplPrev plain" style="white-space:pre-wrap">'+W.mark(esc(t.html))+'</div>';
};
W.mailView=function(t){
  var h=String(t.html||''); if(!h)return '<span class="v21-empty">沒有內文。</span>';
  if(!/^\s*</.test(h))return W.mark(esc(h)).replace(/\n/g,'<br>');
  var T=window.__TPL_TEST__; var clean=T&&T.sanitize?T.sanitize(h.replace(/<img\b[^>]*data-fid="([^"]+)"[^>]*>/gi,'⟦FID:$1⟧')).html:h;
  return clean.replace(/⟦FID:([\w-]+)⟧/g,function(_,id){var im=(t.imgs||[]).filter(function(x){return x.id===id;})[0]||{};return '<img data-fid="'+esc(id)+'" alt="'+esc(im.name||'圖片')+'"'+(im.w?' style="width:'+(+im.w)+'px;max-width:100%"':'')+'>';});
};
W.tplActs=function(t){
  var k=esc(t.key), b=function(a,lb,pri,ti){return '<button type="button" class="v21-btn'+(pri?' pri':'')+'" data-wact="'+a+'" data-tk="'+k+'"'+(ti?' title="'+esc(ti)+'"':'')+'>'+lb+'</button>';}, a=[];
  var ty=t.type;
  if(ty==='Outlook信件'){
    a.push(b('mailbody','📋 複製內文（含格式）',1,'貼到 Outlook 新信，字型、顏色、螢光筆、表格都保留'));
    if(String(t.subj||'').trim())a.push(b('subj','複製主旨')); if(t.to)a.push(b('to','複製收件人')); if(t.cc)a.push(b('cc','複製副本'));
    a.push(b('eml','⬇ 下載 .eml（含圖片）',0,'雙擊用 Outlook 開啟就是一封填好的新信'));
  }else if(W.FILETYPE[ty]){
    if(t.finfo){a.push('<a class="v21-btn pri" href="'+esc(t.finfo.url||t.drive)+'" target="_blank" rel="noopener">☁ 在雲端開啟</a>');a.push(b('dl','⬇ 下載原檔'));}
    if(ty==='圖片'&&t.finfo)a.push(b('imgcopy','📋 複製圖片'));
    if(!t.finfo&&t.html)a.push(b('oldbody','📋 複製系統內文'));
  }else a.push(b('text','📋 複製',1));
  if(t.path)a.push(b('path','📁 複製路徑',0,'貼到檔案總管的網址列'));
  a.push('<span class="v21-ok"></span><span class="sp"></span>');
  return a.join('');
};
/* ---- Skill 頁籤 ---- */
function skillHtml(cat,no,K){
  var h='<div class="v21-note">以 Claude／ChatGPT 帳號裡已安裝的技能為準，雲端只是備份和同步。雲端比 AI 帳號新時，agent 要先問'+esc(S.owner||'擁有者')+'再用。</div>';
  if(!K.length)return h+'<div class="v21-none">🤖 這一步還沒有掛 Skill<button type="button" class="v21-btn" data-wnewskill>＋ 新增 Skill 到這一步</button><button type="button" class="v21-btn" data-wlib="skill">📚 資料庫</button></div>';
  return h+'<div class="v21-skl">'+K.map(function(o){return W.skillCard(o);}).join('')+'</div>';
}
W.skillCard=function(o,opt){
  opt=opt||{};
  var id=o['Skill ID'], sy=W.syncState(o), fi=W.js(o['檔案資訊'],null), open=CUR.md[id];
  var h='<div class="v21-skc" data-skc="'+esc(id)+'">'+W.pendBanner('skill',id,o['名稱'])
    +'<div class="hd"><span class="nm">'+esc(o['名稱'])+'</span><span class="v21-plat '+esc(o['平台']||'其他')+'">'+esc(o['平台']||'其他')+'</span>'
    +(sy.k==='warn'?'<span class="v21-sync">'+esc(sy.t)+'</span>':'<span class="v21-st">'+esc(sy.t)+'</span>')+(o['狀態']&&o['狀態']!=='使用中'?'<span class="v21-st">'+esc(o['狀態'])+'</span>':'')+'</div>'
    +(o['用途說明']?'<div class="use">'+esc(o['用途說明'])+'</div>':'')
    +(o['叫用提示詞']?'<div class="call"><div class="v21-box">'+W.richText(o['叫用提示詞'])+'</div><button type="button" class="v21-btn pri" data-wskcopy="'+esc(id)+'">📋 複製</button></div>':'')
    +(o['哪裡找']?'<div class="use" style="font-size:12px">哪裡找：'+W.richText(o['哪裡找'])+'</div>':'')
    +(o['輸入']||o['產出']?'<div class="use" style="font-size:12px">'+(o['輸入']?'輸入：'+esc(o['輸入'])+'　':'')+(o['產出']?'產出：'+esc(o['產出']):'')+'</div>':'')
    +'<div class="v21-row" style="gap:6px">'+(fi?'<button type="button" class="v21-btn" data-wmd="'+esc(id)+'">'+(open?'▴ 收起 MD 全文':'▾ 看 MD 全文')+'</button><a class="v21-btn" href="'+esc(fi.url)+'" target="_blank" rel="noopener">☁ 雲端</a>':'<span class="v21-empty" style="font-size:12px">雲端還沒有 MD 備份</span>')+(opt.noEdit?'':'<button type="button" class="v21-btn" data-wskedit="'+esc(id)+'">✎ 更新這個</button>')+'</div>'
    +(open&&fi?'<div class="v21-mdwrap" data-mdfor="'+esc(id)+'">'+(open==='loading'?'<span class="v21-empty">讀取中…</span>':open)+'</div>':'')
    +'</div>';
  return h;
};
W.loadMd=function(id,rerender){
  var o=S.skills.filter(function(x){return x['Skill ID']===id;})[0], fi=o&&W.js(o['檔案資訊'],null); if(!fi)return;
  if(CUR.md[id]&&CUR.md[id]!=='loading'){delete CUR.md[id];rerender();return;}
  CUR.md[id]='loading'; rerender();
  W.fget(fi.id).then(function(r){
    var txt=/zip/.test(r.mime||'')||/\.zip$/i.test(fi.name)?'':W.utf8(r.b64);
    CUR.md[id]=txt?W.mdHtml(txt):'<div class="v21-msg info">這是 zip 壓縮檔，系統裡看不了內容，請按「☁ 雲端」下載。</div>';
    rerender();
  },function(e){CUR.md[id]='<div class="v21-msg err">讀不到：'+esc(e.message)+'</div>';rerender();});
};

/* ---- 做事區的按鈕 ---- */
function tplByKey(k){return (APP.tpl||[]).filter(function(t){return t.key===k;})[0];}
function bindBody(box,cat,no,key,T,K){
  var st=W.step(cat,no)||{};
  W.$$('[data-wtpl]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();CUR.tpl=b.dataset.wtpl;W.renderWork(box);};});
  W.$$('[data-wcredshow]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();
    W.credGet(b.dataset.wcredshow).then(function(r){CUR.credShow[b.dataset.wcredshow]=r.text||'';W.renderWork(box);},function(err){if(err.message!=='cancel')alert(err.message);});};});
  W.$$('[data-wcred]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();var l=b.dataset.wcred,v=l.replace(/^.*?[：:]\s*/,'');W.copyText(v===l?l:v).then(function(){W.flash(b,'✓');});};});
  W.$$('[data-wcredhide]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();CUR.credShow={};W.renderWork(box);};});
  W.$$('[data-wnewtpl]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();W.openTplDlg(cat,no,null);};});
  W.$$('[data-wnewskill]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();W.openSkillDlg(cat,no,null);};});
  W.$$('[data-wlib]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();W.openDb&&W.openDb(b.dataset.wlib||'tpl',{cat:cat});};});
  W.$$('[data-wact]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();W.tplAct(b.dataset.wact,tplByKey(b.dataset.tk),b);};});
  W.$$('[data-wskcopy]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();var o=S.skills.filter(function(x){return x['Skill ID']===b.dataset.wskcopy;})[0];W.copyText(W.plainMk(o['叫用提示詞'])).then(function(ok){W.flash(b,ok===false?'✕':'✓ 已複製');});};});
  W.$$('[data-wmd]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();W.loadMd(b.dataset.wmd,function(){W.renderWork(box);});};});
  W.$$('[data-wskedit]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();var o=S.skills.filter(function(x){return x['Skill ID']===b.dataset.wskedit;})[0];CUR.skill=b.dataset.wskedit;W.openSkillDlg(cat,no,o);};});
  W.$$('[data-wnewam]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();var su=subOf();W.openAmDlg(null,{proj:su.proj,name:su.name});};});
  W.$$('[data-wamedit]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();var o=(S.ams||[]).filter(function(x){return x['紀錄ID']===b.dataset.wamedit;})[0];CUR.am=b.dataset.wamedit;if(o)W.openAmDlg(o);};});
}
W.on(function(k){ if(k==='pinOff'){CUR.credShow={};} });
W._sopHtml=sopHtml;
W.credBind=function(box,rerender){
  W.$$('[data-wcredshow]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();W.credGet(b.dataset.wcredshow).then(function(r){CUR.credShow[b.dataset.wcredshow]=r.text||'';rerender();},function(err){if(err.message!=='cancel')alert(err.message);});};});
  W.$$('[data-wcred]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();var l=b.dataset.wcred,v=l.replace(/^.*?[：:]\s*/,'');W.copyText(v===l?l:v).then(function(){W.flash(b,'✓');});};});
  W.$$('[data-wcredhide]',box).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();CUR.credShow={};rerender();};});
};

/* 範本的動作（複製、下載） */
W.tplAct=function(a,t,el){
  if(!t)return;
  var ok=function(m){return function(r){W.flash(el,r===false?'✕ 複製失敗':m);};};
  if(a==='subj')return W.copyText(String(t.subj||'').trim()).then(ok('✓ 已複製主旨'));
  if(a==='to')return W.copyText(t.to).then(ok('✓ 已複製收件人'));
  if(a==='cc')return W.copyText(t.cc).then(ok('✓ 已複製副本'));
  if(a==='path')return W.copyText(t.path).then(ok('✓ 已複製路徑'));
  if(a==='text')return W.copyText(W.plainMk(t.html)).then(ok('✓ 已複製'));
  if(a==='oldbody'){var T=window.__TPL_TEST__;return W.copyHtml(T.htmlOf(t),T.textOf(t)).then(ok('✓ 已複製（含格式）'));}
  if(a==='mailbody'){
    if(!/^\s*</.test(String(t.html||'')))return W.copyText(W.plainMk(t.html)).then(ok('✓ 已複製'));
    W.flash(el,'準備中…');
    return W.mailParts({html:W.mailView(t)},'data').then(function(p){return W.copyHtml(p.html,p.text);}).then(ok('✓ 已複製（含格式），直接貼到 Outlook'));
  }
  if(a==='eml'){
    W.flash(el,'準備中…');
    return W.mailParts({html:/^\s*</.test(String(t.html||''))?W.mailView(t):esc(t.html).replace(/\n/g,'<br>')},'cid').then(function(p){
      W.download(W.safeName(t.name)+'.eml',new Blob([W.emlBuild({subj:t.subj,to:t.to,cc:t.cc,html:p.html,imgs:p.imgs})],{type:'message/rfc822'}));
      W.flash(el,'✓ 已下載，雙擊用 Outlook 開啟');
    });
  }
  if(a==='dl'&&t.finfo){W.flash(el,'下載中…');return W.fget(t.finfo.id).then(function(r){W.download(t.finfo.name||W.safeName(t.name),W.b64ToBlob(r.b64,r.mime));W.flash(el,'✓ 已下載');},function(e){W.flash(el,'✕ '+e.message);});}
  if(a==='imgcopy'&&t.finfo){
    return W.fget(t.finfo.id).then(function(r){
      var blob=W.b64ToBlob(r.b64,r.mime);
      if(window.ClipboardItem&&navigator.clipboard&&navigator.clipboard.write){
        var conv=r.mime==='image/png'?Promise.resolve(blob):toPng(blob);
        return conv.then(function(png){return navigator.clipboard.write([new ClipboardItem({'image/png':png})]);}).then(function(){W.flash(el,'✓ 已複製圖片');});
      }
      W.flash(el,'這個瀏覽器不能複製圖片，請改用下載');
    }).catch(function(e){W.flash(el,'✕ '+e.message);});
  }
};
function toPng(blob){return new Promise(function(ok,no){var im=new Image();im.onload=function(){var c=document.createElement('canvas');c.width=im.naturalWidth;c.height=im.naturalHeight;c.getContext('2d').drawImage(im,0,0);c.toBlob(function(b){b?ok(b):no(new Error('轉不了圖'));},'image/png');};im.onerror=function(){no(new Error('讀不了圖'));};im.src=URL.createObjectURL(blob);});}

/* ================= 更新視窗：SOP ================= */
function byField(id){
  return '<label class="v21-by" title="agent 改的要選自己，存了會標「待你確認」">修改者<select data-by="'+id+'"><option>'+esc(S.owner||'擁有者')+'</option>'+W.agents.map(function(a){return '<option>'+esc(a)+'</option>';}).join('')+'</select></label>';
}
W.byField=byField;
W.guardDirty=dirtyGuard;
function dirtyGuard(M,isDirty,doSave){
  var asking=false;
  M.guard=function(v){
    if(v==='saved'||M.forceClose||!isDirty())return true;
    if(asking)return false; asking=true;
    var A=W.modal({cls:'sm',title:'這筆有改過，要儲存嗎？',body:'',foot:'<span class="sp"></span><button type="button" class="v21-btn" data-k="keep">繼續編輯</button><button type="button" class="v21-btn warn" data-k="drop">不儲存</button><button type="button" class="v21-btn pri" data-k="save">儲存</button>',
      onClose:function(r){asking=false; if(r==='drop'){M.forceClose=true;M.close('drop');} else if(r==='save')doSave();}});
    A.$$('[data-k]').forEach(function(b){b.onclick=function(){A.close(b.dataset.k);};});
    return false;
  };
}
W.openSopDlg=function(cat,no){
  var st=W.step(cat,no)||{}, key=W.stepKey(cat,no), n=S.cred.n[key]||0;
  var before={'網址・路徑':st.url||'','步驟':st.step||'','提示詞／指令':st.prm||'','交棒':st.hand||'','參考':st.ref||''};
  var ta=function(f,lb,hint,rows){return '<label class="v21-fld'+(f==='step'?'" style="grid-row:span 2':'')+'">'+lb+' <span class="h">'+hint+'</span><textarea data-f="'+f+'" rows="'+rows+'">'+esc(st[f]||'')+'</textarea></label>';};
  var M=W.modal({cls:'lg',title:'更新 SOP',sub:esc(cat)+'・第 '+esc(no)+' 步 '+esc(st.name||''),sticky:true,
    body:'<div class="v21-warnbar">改的是「'+esc(cat)+' 第 '+esc(no)+' 步」本身：每一個 '+esc(cat)+' 專案的這一步都會看到新內容。</div>'
      +W.pendBanner('sop',key,cat+' 第 '+no+' 步')
      +'<div class="v21-grid2">'+ta('step','步驟','一行一步，開頭寫 1. 2. 3. 會自動編號',14)+ta('url','網址・路徑','網址可以點；\\\\ 開頭的路徑會變成「複製路徑」鈕',5)+ta('prm','提示詞／指令','整段一鍵複製；用 {{ }} 標出每次要改的地方；多段用【標題】分開',6)+ta('hand','交棒','做完交給誰、怎麼交（下一步系統會自動帶出）',3)+ta('ref','參考','背景知識、規定、文件連結',3)
      +'<div class="v21-fld span2">🔒 帳密 <span class="h">存在保密區，不在試算表裡；要輸入 PIN 才看得到</span><div class="v21-row" data-credrow><span>'+(n?n+' 行':'沒有存帳密')+'</span><button type="button" class="v21-btn" data-credopen>'+(n?'顯示並修改':'新增帳密')+'</button></div></div>'
      +'</div>',
    foot:byField('sop')+'<span class="sp"></span><span class="hint">按儲存就立刻生效；有人剛改過同一筆會先跳出左右對照</span><button type="button" class="v21-btn" data-n>取消</button><button type="button" class="v21-btn pri" data-y>儲存</button>',
    beforeClose:function(v){return M.guard?M.guard(v):true;}});
  var credTxt=null, credOrig=null;
  function cur(){var o={};[['url','網址・路徑'],['step','步驟'],['prm','提示詞／指令'],['hand','交棒'],['ref','參考']].forEach(function(p){o[p[1]]=M.$('[data-f="'+p[0]+'"]').value.replace(/\r\n?/g,'\n').replace(/\s+$/,'');});return o;}
  function dirty(){var c=cur();return Object.keys(c).some(function(k){return c[k]!==String(before[k]||'').replace(/\s+$/,'');})||(credTxt!=null&&credTxt.value!==credOrig);}
  M.$('[data-credopen]').onclick=function(){
    var go=function(txt){credOrig=txt||'';M.$('[data-credrow]').outerHTML='<textarea data-cred rows="4" style="width:100%;font:inherit;font-size:12.5px;border:1px solid var(--border2);border-radius:8px;padding:6px 10px" placeholder="一行一組，例如：部落格後台｜使用者名稱：xxx　密碼：xxx">'+esc(credOrig)+'</textarea>';credTxt=M.$('[data-cred]');credTxt.focus();};
    if(n)W.credGet(key).then(function(r){go(r.text);},function(e){if(e.message!=='cancel')alert(e.message);});
    else W.getPin('設好 PIN 才能存帳密').then(function(){go('');},function(){});
  };
  function save(){
    var after=cur(), by=M.$('[data-by]').value, chg={};
    Object.keys(after).forEach(function(k){if(after[k]!==String(before[k]||'').replace(/\s+$/,''))chg[k]=after[k];});
    var B=M.$('[data-y]'); B.disabled=true;
    var p=Object.keys(chg).length?W.save('sop',key,before,chg,{by:by,label:cat+' 第 '+no+' 步'}):Promise.resolve({ok:true});
    p.then(function(r){
      if(!r||!r.ok){B.disabled=false;return;}
      return (credTxt&&credTxt.value!==credOrig?W.credSet(key,credTxt.value):Promise.resolve()).then(function(){
        W.toast(r.pend?'✓ 已存，標成「待確認」':'✓ SOP 已更新'); M.close('saved'); W.refreshWork();
      });
    }).catch(function(e){B.disabled=false;alert('沒有存成功：'+e.message);});
  }
  dirtyGuard(M,dirty,save);
  M.$('[data-y]').onclick=save; M.$('[data-n]').onclick=function(){M.close('n');};
  setTimeout(function(){var x=M.$('[data-f="step"]');if(x)x.focus();},60);
};

/* ================= 更新視窗：範本 ================= */
W.openTplDlg=function(cat,no,t,opt){
  opt=opt||{};
  var st=W.step(cat,no)||{}, mode=t?'replace':'new', isMail, curType;
  var M=W.modal({cls:'lg',title:t?'更新範本':'新增範本',sub:esc(cat)+(no!==''&&no!=null?'・第 '+esc(no)+' 步 '+esc(st.name||''):''),sticky:true,
    body:(t?'<div class="v21-row" style="margin-bottom:10px"><div class="v21-seg" data-mode><button type="button" data-m="replace" class="on">換掉「'+esc(t.name)+'」</button><button type="button" data-m="new">新增一個範本到這一步</button></div><span class="v21-empty" data-modehint></span></div>':'')
      +'<div data-form></div><div data-msg></div>',
    foot:(t?'<button type="button" class="v21-btn warn" data-del>刪除這個範本</button>':'')+byField('tpl')+'<span class="sp"></span><span class="hint">按儲存就立刻生效</span><button type="button" class="v21-btn" data-n>取消</button><button type="button" class="v21-btn pri" data-y>儲存</button>',
    beforeClose:function(v){return M.guard?M.guard(v):true;}});
  var ED=null, newFile=null, snap='';
  function base(){return mode==='replace'&&t?t:{name:'',type:'Outlook信件',links:[{cat:cat,no:no===''?null:+no}],subj:'',to:'',cc:'',html:'',use:'',path:'',note:'',imgs:[]};}
  function paint(){
    var b=base(); curType=curType||b.type; isMail=curType==='Outlook信件';
    var tops='<div class="v21-grid2" style="margin-bottom:10px">'
      +'<label class="v21-fld">範本名稱<input data-k="name" value="'+esc(b.name)+'" placeholder="例：廣告送審信"></label>'
      +'<label class="v21-fld">類型<select data-k="type">'+W.TYPES.map(function(x){return '<option'+(x===curType?' selected':'')+'>'+x+'</option>';}).join('')+(W.TYPES.indexOf(curType)<0?'<option selected>'+esc(curType)+'</option>':'')+'</select></label>'
      +'<label class="v21-fld">用途說明 <span class="h">一句話：這個範本做什麼用</span><input data-k="use" value="'+esc(b.use||'')+'"></label>'
      +'<label class="v21-fld">掛在哪幾步 <span class="h">類別#步驟號，多個用「；」</span><input data-k="links" value="'+esc(W.linksText(b.links))+'"></label></div>';
    var mid='';
    if(isMail){
      mid='<div class="v21-drop" data-drop tabindex="0"><b>把 Outlook 信件檔（.msg／.eml）丟進來</b>，或點這裡選檔案<br><small>也可以在下面的內文框直接貼上 Outlook 內文（圖片會一起抓）</small></div>'
        +'<div class="v21-grid2" style="margin-top:10px"><label class="v21-fld">主旨<input data-k="subj" value="'+esc(b.subj||'')+'"></label><label class="v21-fld">收件人<input data-k="to" value="'+esc(b.to||'')+'"></label><label class="v21-fld">副本<input data-k="cc" value="'+esc(b.cc||'')+'"></label><label class="v21-fld">備註<input data-k="note" value="'+esc(b.note||'')+'"></label></div>'
        +'<div class="v21-fld" style="margin-top:10px">內文 <span class="h">字型、字色、螢光筆、表格都會保留；圖片一起存到雲端</span>'
        +'<div class="v21-row" style="gap:4px;margin:2px 0 4px" data-tools><button type="button" class="v21-btn" data-cmd="mark">📍 提醒標記</button><button type="button" class="v21-btn" data-cmd="unmark">✕ 取消提醒</button><span style="width:8px"></span>字色<button type="button" class="v21-btn" data-cmd="fc" data-v="#FF0000" style="color:#FF0000">紅</button><button type="button" class="v21-btn" data-cmd="fc" data-v="#0070C0" style="color:#0070C0">藍</button><button type="button" class="v21-btn" data-cmd="fc" data-v="#00B050" style="color:#00B050">綠</button><span style="width:8px"></span>螢光筆<button type="button" class="v21-btn" data-cmd="bg" data-v="#FFFF00" style="background:#FFFF00">黃</button><button type="button" class="v21-btn" data-cmd="bg" data-v="#C6EFCE" style="background:#C6EFCE">淺綠</button><button type="button" class="v21-btn" data-cmd="bgx">清除底色</button></div>'
        +'<div class="v21-ed" contenteditable="true" data-ed></div></div><div data-imgnote></div>';
    }else if(curType==='規格說明'||curType==='提示詞'){
      mid='<label class="v21-fld">內容 <span class="h">純文字；用 {{ }} 標出每次要改的地方</span><textarea data-k="html" rows="16">'+esc(b.html||'')+'</textarea></label><label class="v21-fld" style="margin-top:8px">備註<input data-k="note" value="'+esc(b.note||'')+'"></label>';
    }else{
      var fi=mode==='replace'&&t?t.finfo:null;
      mid='<div class="v21-drop" data-drop tabindex="0"><b>把檔案丟進來</b>，或點這裡選檔案<br><small>'+(curType==='圖片'?'jpg、png 等圖片':'Word、Excel、PPT、PDF 等')+'；上傳到雲端「工作管理系統/範本庫/'+esc(cat)+'」，檔名：原檔名_步驟名稱_日期</small></div>'
        +'<div data-fileinfo style="margin-top:8px">'+(fi?'<div class="v21-msg info">目前的雲端原檔：'+esc(fi.name)+'。丟新檔進來會取代它，舊檔移到「舊版」資料夾。</div>':(mode==='replace'&&t&&t.html?'<div class="v21-msg info">這個範本還沒有雲端原檔。上傳後，系統裡的舊內文會清掉，只留雲端捷徑和用途說明。</div>':''))+'</div>'
        +'<label class="v21-fld" style="margin-top:8px">備註<input data-k="note" value="'+esc(b.note||'')+'"></label>';
    }
    mid+='<label class="v21-fld" style="margin-top:8px">原檔路徑／連結 <span class="h">公司 NAS 的位置（選填）</span><input data-k="path" value="'+esc(b.path||'')+'"></label>';
    M.$('[data-form]').innerHTML=tops+mid;
    ED=M.$('[data-ed]');
    if(ED){ ED.innerHTML=b.html?(/^\s*</.test(b.html)?W.mailView(b):esc(b.html).replace(/\n/g,'<br>')):''; W.hydrate(ED); W.bindPaste(ED,M); bindTools(); }
    var dz=M.$('[data-drop]'); if(dz)bindDrop(dz);
    M.$('[data-k="type"]').onchange=function(){keep();curType=this.value;newFile=null;paint();};
    newFile=null; snap=snapNow();
  }
  var kept={};
  function keep(){['name','use','links','subj','to','cc','note','path','html'].forEach(function(k){var x=M.$('[data-k="'+k+'"]');if(x)kept[k]=x.value;});}
  function val(k){var x=M.$('[data-k="'+k+'"]');return x?x.value.trim():(kept[k]||'');}
  function snapNow(){keep();return JSON.stringify(kept)+(ED?ED.innerHTML:'')+(newFile?newFile.name:'');}
  function bindTools(){
    W.$$('[data-cmd]',M.el).forEach(function(b){b.onmousedown=function(e){e.preventDefault();};b.onclick=function(e){e.preventDefault();ED.focus();
      var c=b.dataset.cmd;
      if(c==='fc')document.execCommand('foreColor',false,b.dataset.v);
      else if(c==='bg'){document.execCommand('styleWithCSS',false,true);document.execCommand('hiliteColor',false,b.dataset.v);}
      else if(c==='bgx'){document.execCommand('styleWithCSS',false,true);document.execCommand('hiliteColor',false,'transparent');}
      else if(c==='mark'){var s=getSelection();if(!s.rangeCount||s.isCollapsed)return;var r=s.getRangeAt(0),m=document.createElement('mark');m.setAttribute('data-rm','1');try{r.surroundContents(m);}catch(x){m.appendChild(r.extractContents());r.insertNode(m);}}
      else if(c==='unmark'){var s2=getSelection();if(!s2.rangeCount)return;var n=s2.anchorNode;var mk=n&&(n.nodeType===1?n:n.parentNode).closest('mark[data-rm]');if(mk){while(mk.firstChild)mk.parentNode.insertBefore(mk.firstChild,mk);mk.remove();}}
    };});
  }
  function bindDrop(dz){
    var inp=document.createElement('input');inp.type='file';inp.style.display='none';
    if(isMail)inp.accept='.msg,.eml,message/rfc822';
    else if(curType==='圖片')inp.accept='image/*';
    dz.appendChild(inp);
    dz.onclick=function(e){if(e.target!==inp)inp.click();};
    dz.onkeydown=function(e){if(e.key==='Enter'||e.key===' '){e.preventDefault();inp.click();}};
    inp.onchange=function(){if(inp.files[0])take(inp.files[0]);};
    dz.ondragover=function(e){e.preventDefault();dz.classList.add('over');};
    dz.ondragleave=function(){dz.classList.remove('over');};
    dz.ondrop=function(e){e.preventDefault();dz.classList.remove('over');var f=e.dataTransfer.files&&e.dataTransfer.files[0];if(f)take(f);};
  }
  function say(html,cls){M.$('[data-msg]').innerHTML=html?'<div class="v21-msg '+(cls||'info')+'">'+html+'</div>':'';}
  function take(file){
    var ty=W.typeOfFile(file.name,file.type);
    if(isMail){
      if(ty!=='Outlook信件'){say('這裡要丟 .msg 或 .eml 信件檔。其他檔案請把類型改成 Word／Excel／PPT／圖片／PDF。','err');return;}
      var ext=W.extOf(file.name);
      (ext==='msg'?window.needMSG():Promise.resolve()).then(function(){return file.arrayBuffer();}).then(function(buf){
        var m=ext==='msg'?W.parseMsg(buf):W.parseEml(new TextDecoder('latin1').decode(new Uint8Array(buf)));
        if(!val('name'))M.$('[data-k="name"]').value=W.baseOf(file.name);
        if(m.subj)M.$('[data-k="subj"]').value=m.subj; if(m.to)M.$('[data-k="to"]').value=m.to; if(m.cc)M.$('[data-k="cc"]').value=m.cc;
        var r=W.importMail(W.mailBody(m.html),m.imgs,M);
        ED.innerHTML=r.html; W.imgNote(M,r.miss);
        say('✓ 讀進「'+esc(file.name)+'」：主旨、收件人、內文'+(m.imgs.length?'、'+m.imgs.length+' 張圖片':'')+'。','ok');
      }).catch(function(e){say('讀不了這個檔案：'+esc(e.message),'err');});
      return;
    }
    if(curType==='圖片'&&ty!=='圖片'){say('類型是「圖片」，請丟 jpg、png 圖片。','err');return;}
    newFile=file;
    if(!val('name'))M.$('[data-k="name"]').value=W.baseOf(file.name);
    var nt=W.typeOfFile(file.name,file.type);
    M.$('[data-fileinfo]').innerHTML='<div class="v21-msg ok">✓ 要上傳：'+esc(file.name)+'（'+Math.round(file.size/1024)+' KB）'+(nt!==curType?'　<b>提醒：</b>看起來是「'+nt+'」檔':'')+'</div>';
  }
  if(t){W.$$('[data-m]',M.el).forEach(function(b){b.onclick=function(){if(b.dataset.m===mode)return;mode=b.dataset.m;W.$$('[data-m]',M.el).forEach(function(x){x.classList.toggle('on',x.dataset.m===mode);});curType=null;kept={};paint();
    M.$('[data-modehint]').textContent=mode==='new'?'會新增一筆範本，原本的不動':'';};});}
  paint();
  dirtyGuard(M,function(){return snapNow()!==snap;},save);
  function save(){
    var name=val('name'); if(!name){say('請填範本名稱','err');return;}
    var by=M.$('[data-by]').value, links=W.links(val('links')), l0=links[0]||{cat:cat,no:no}, cat0=l0.cat, sn=(W.step(l0.cat,l0.no)||{}).name||'';
    var cur=mode==='replace'&&t?t:null, after={'範本名稱':name,'類型':curType,'用途說明':val('use'),'掛載步驟':W.linksText(links),'備註':val('note'),'原檔路徑／連結':val('path')};
    var B=M.$('[data-y]'); B.disabled=true; var L=W.busy('儲存範本…');
    var job=Promise.resolve();
    if(isMail){
      after['主旨']=val('subj');after['收件人']=val('to');after['副本']=val('cc');
      job=W.saveMailBody(ED,{cat:cat0,step:sn,base:name}).then(function(r){
        after['內文']=undefined; after['內容']=r.html; after['圖片']=r.imgs.length?JSON.stringify(r.imgs):'';
        /* 信的內容、主旨、收件人、副本、名稱都沒變 → 雲端那份 .eml 不用重做（免得「舊版」越堆越多） */
        if(cur&&cur.finfo&&cur.name===name&&String(cur.html||'')===r.html&&String(cur.subj||'')===after['主旨']&&String(cur.to||'')===after['收件人']&&String(cur.cc||'')===after['副本'])return;
        L.set(70,'產生 .eml 存到雲端…');
        return W.mailParts({html:r.html},'cid').then(function(p){
          var eml=W.emlBuild({subj:after['主旨'],to:after['收件人'],cc:after['副本'],html:p.html,imgs:p.imgs});
          return W.upload({kind:'tpl',cat:cat0,step:sn,base:name,b64:W.bufToB64(new TextEncoder().encode(eml).buffer),ext:'eml',mime:'message/rfc822',old:cur&&cur.finfo?cur.finfo.id:''});
        }).then(function(fi){after['雲端檔案']=fi.url;after['檔案資訊']=JSON.stringify(fi);});
      });
    }else if(curType==='規格說明'||curType==='提示詞'){
      after['內容']=val('html');
    }else if(newFile){
      job=W.upload({kind:'tpl',cat:cat0,step:sn,base:W.baseOf(newFile.name),file:newFile,old:cur&&cur.finfo?cur.finfo.id:''}).then(function(fi){after['雲端檔案']=fi.url;after['檔案資訊']=JSON.stringify(fi);after['內容']='';});
    }else if(!cur||!cur.finfo){
      if(!(cur&&cur.html)){L.fail();B.disabled=false;say('請把檔案丟進來','err');return;}
    }
    delete after['內文'];
    job.then(function(){
      L.set(88,'寫入試算表…');
      var before=cur?W.tplRowOf(cur):{};
      var aft={}; Object.keys(after).forEach(function(k){if(!cur||String(before[k]||'')!==String(after[k]||''))aft[k]=after[k];});
      return W.save('tpl',cur?cur.id:'',before,aft,{by:by,isNew:!cur,label:name});
    }).then(function(r){
      if(!r||!r.ok){L.fail();B.disabled=false;return;}
      L.done('完成'); W.toast(r.pend?'✓ 已存，標成「待確認」':'✓ 範本已存'+(newFile?'，原檔已上傳雲端':''));
      CUR.tab='tpl'; CUR.tpl=r.key||(cur&&cur.key); M.close('saved'); W.refreshWork(); if(opt.after)opt.after(r);
    }).catch(function(e){L.fail();B.disabled=false;say('沒有存成功：'+esc(e.message),'err');});
  }
  M.$('[data-y]').onclick=save; M.$('[data-n]').onclick=function(){M.close('n');};
  var del=M.$('[data-del]'); if(del)del.onclick=function(){
    W.confirm('刪除範本','確定刪除「'+esc(t.name)+'」？雲端原檔不會刪，會留在雲端資料夾。','刪除').then(function(y){
      if(!y)return;
      W.save('tpl',t.id,W.tplRowOf(t),{},{del:true,by:M.$('[data-by]').value,label:t.name}).then(function(r){if(r&&r.ok){W.toast('✓ 已刪除');M.forceClose=true;M.close('saved');W.refreshWork();}}).catch(function(e){alert(e.message);});
    });
  };
};

/* ---- 信件內文：貼上時把圖片一起抓下來 ---- */
var TMP={}, TSEQ=0;
W.tmpImg=function(blob,name){var k='t'+(++TSEQ);TMP[k]={blob:blob,name:name||('圖'+TSEQ),mime:blob.type||'image/png'};return k;};
W.imgTag=function(k){var x=TMP[k];return '<img data-wm9tmp="'+k+'" src="'+URL.createObjectURL(x.blob)+'" alt="'+esc(x.name)+'">';};
W.imgNote=function(M,miss){var n=M.$('[data-imgnote]');if(!n)return;n.innerHTML=miss?'<div class="v21-msg err">有 '+miss+' 張圖沒抓到（內文裡標了［圖片沒抓到］）。可以把圖片檔直接拖進內文框補上，或改丟 .msg 檔。</div>':'';};
/* html＋圖片清單（cid／data／file）→ 內文框可以用的 HTML（圖片換成暫存的 blob） */
W.importMail=function(html,imgs,M,rtfImgs){
  var doc=new DOMParser().parseFromString('<div>'+String(html||'')+'</div>','text/html'), root=doc.body.firstChild, miss=0, used=0;
  var byCid={}; (imgs||[]).forEach(function(im){if(im.cid)byCid[im.cid.toLowerCase()]=im;});
  var rtfQ=(rtfImgs||[]).slice(), order=(imgs||[]).filter(function(im){return !im.cid;});
  W.$$('img',root).forEach(function(img){
    var src=img.getAttribute('src')||'', w=parseInt(img.getAttribute('width'),10)||parseInt((img.getAttribute('style')||'').replace(/.*width:\s*([\d.]+)px.*/i,'$1'),10)||0, im=null;
    if(/^cid:/i.test(src))im=byCid[src.slice(4).toLowerCase()]||byCid[src.slice(4).replace(/@.*$/,'').toLowerCase()];
    else if(/^data:image\//i.test(src)){var m=src.match(/^data:([^;]+);base64,(.*)$/);if(m)im={mime:m[1],b64:m[2]};}
    else if(/^(file:|blob:)/i.test(src)||!src)im=rtfQ.shift()||order.shift()||null;
    else if(/^https?:/i.test(src)){var keep=doc.createTextNode('⟦URL:'+src+'⟧');img.replaceWith(keep);return;}
    if(img.getAttribute('data-fid')){img.replaceWith(doc.createTextNode('⟦FID:'+img.getAttribute('data-fid')+'⟧'));return;}
    if(!im){miss++;img.replaceWith(doc.createTextNode('⟦MISS⟧'));return;}
    var k=W.tmpImg(W.b64ToBlob(im.b64,im.mime),im.name||('圖'+(++used)));
    if(w)TMP[k].w=w;
    img.replaceWith(doc.createTextNode('⟦TMP:'+k+'⟧'));
  });
  var T=window.__TPL_TEST__, clean=T&&T.sanitize?T.sanitize(root.innerHTML).html:root.innerHTML;
  clean=clean.replace(/⟦TMP:(t\d+)⟧/g,function(_,k){return W.imgTag(k).replace('>',TMP[k].w?' style="width:'+TMP[k].w+'px;max-width:100%">':'>');})
    .replace(/⟦FID:([\w-]+)⟧/g,'<img data-fid="$1">')
    .replace(/⟦URL:([^⟧]+)⟧/g,function(_,u){return '<img src="'+esc(u)+'">';})
    .replace(/⟦MISS⟧/g,'<span style="background:#FBEEEC;color:#9A2F24">［圖片沒抓到］</span>');
  return {html:clean,miss:miss};
};
W.bindPaste=function(ed,M){
  ed.addEventListener('paste',function(e){
    var cd=e.clipboardData; if(!cd)return;
    var html=cd.getData('text/html'), files=[].slice.call(cd.files||[]).filter(function(f){return /^image\//.test(f.type);});
    if(!html&&!files.length)return;
    e.preventDefault();
    var rtf=''; try{rtf=cd.getData('text/rtf')||'';}catch(x){}
    var rtfImgs=rtf?W.rtfImages(rtf):[];
    var out;
    if(html){
      var imgs=[]; files.forEach(function(f,i){imgs.push({blob:f,name:f.name});});
      Promise.all(imgs.map(function(x){return W.fileToB64(x.blob).then(function(b){return {mime:x.blob.type,b64:b,name:x.name};});})).then(function(list){
        out=W.importMail(html.replace(/^[\s\S]*?<!--StartFragment-->|<!--EndFragment-->[\s\S]*$/g,''),list,M,rtfImgs);
        document.execCommand('insertHTML',false,out.html); W.imgNote(M,out.miss);
      });
    }else{
      document.execCommand('insertHTML',false,files.map(function(f){return W.imgTag(W.tmpImg(f,f.name));}).join(''));
    }
  });
  ed.addEventListener('drop',function(e){
    var files=[].slice.call(e.dataTransfer&&e.dataTransfer.files||[]).filter(function(f){return /^image\//.test(f.type);});
    if(!files.length)return; e.preventDefault();
    var r=document.caretRangeFromPoint&&document.caretRangeFromPoint(e.clientX,e.clientY); if(r){var s=getSelection();s.removeAllRanges();s.addRange(r);}
    document.execCommand('insertHTML',false,files.map(function(f){return W.imgTag(W.tmpImg(f,f.name));}).join(''));
  });
};
/* 存檔：暫存圖片上傳雲端，內文換成 data-fid；回傳 {html, imgs} */
W.saveMailBody=function(ed,o){
  var html=ed.innerHTML, ims=W.$$('img',ed), jobs=[], n=0;
  var map={};
  ims.forEach(function(im){
    var k=im.getAttribute('data-wm9tmp'); if(!k||!TMP[k]||map[k])return;
    n++; var x=TMP[k], idx=n;
    jobs.push(W.upload({kind:'img',cat:o.cat,step:o.step,base:o.base,file:new File([x.blob],x.name,{type:x.mime}),ext:(x.mime.split('/')[1]||'png').replace('jpeg','jpg'),mime:x.mime,n:idx}).then(function(fi){map[k]=fi;}));
  });
  return Promise.all(jobs).then(function(){
    var d=document.createElement('div'); d.innerHTML=html;
    var list=[];
    W.$$('img',d).forEach(function(im){
      var k=im.getAttribute('data-wm9tmp'), fid=im.getAttribute('data-fid'), w=im.style.width;
      if(k&&map[k])fid=map[k].id;
      if(fid){var fi=k&&map[k]; var meta=fi?{id:fi.id,name:fi.name,mime:fi.mime}:{id:fid}; if(!list.some(function(x){return x.id===fid;}))list.push(meta);
        var n2=document.createElement('img');n2.setAttribute('data-fid',fid);n2.setAttribute('alt',im.getAttribute('alt')||'');if(w)n2.style.width=w;im.replaceWith(n2);return;}
      if(/^https?:/i.test(im.getAttribute('src')||''))return;
      im.remove();
    });
    var T=window.__TPL_TEST__, h=d.innerHTML.replace(/<img\b[^>]*data-fid="([^"]+)"[^>]*>/gi,'⟦FID:$1⟧');
    var clean=T&&T.sanitize?T.sanitize(h).html:h;
    clean=clean.replace(/⟦FID:([\w-]+)⟧/g,function(_,id){var m=(d.querySelector('img[data-fid="'+id+'"]')||{}).style;return '<img data-fid="'+id+'"'+(m&&m.width?' style="width:'+esc(m.width)+'"':'')+'>';});
    var old=(o.prev||[]); old.forEach(function(x){if(!list.some(function(y){return y.id===x.id;})&&clean.indexOf(x.id)>=0)list.push(x);});
    return {html:clean,imgs:list};
  });
};

/* ================= 更新視窗：Skill ================= */
W.openSkillDlg=function(cat,no,o,opt){
  opt=opt||{};
  var st=W.step(cat,no)||{}, isNew=!o, cur=o||{'名稱':'','平台':'Claude','狀態':'使用中','掛載步驟':cat&&no!==''&&no!=null?W.stepKey(cat,no):''};
  var f=function(k,lb,hint,rows){var v=esc(cur[k]||'');return '<label class="v21-fld">'+lb+(hint?' <span class="h">'+hint+'</span>':'')+(rows?'<textarea data-k="'+esc(k)+'" rows="'+rows+'">'+v+'</textarea>':'<input data-k="'+esc(k)+'" value="'+v+'">')+'</label>';};
  var sel=function(k,lb,opts){return '<label class="v21-fld">'+lb+'<select data-k="'+k+'">'+opts.map(function(x){return '<option'+(x===(cur[k]||'')?' selected':'')+'>'+x+'</option>';}).join('')+'</select></label>';};
  var fi=W.js(cur['檔案資訊'],null), sy=W.syncState(cur);
  var M=W.modal({cls:'lg',title:isNew?'新增 Skill':'更新 Skill',sub:esc(cur['名稱']||'')+(cat?'・'+esc(cat)+(no!==''&&no!=null?' 第 '+esc(no)+' 步':''):''),sticky:true,
    body:W.pendBanner('skill',cur['Skill ID'],cur['名稱'])
      +'<div class="v21-note">以 Claude／ChatGPT 帳號裡已安裝的技能為準，雲端只是備份和同步。這裡更新 MD 只會更新雲端備份，記得也到 AI 帳號裡更新。</div>'
      +'<div class="v21-grid2">'+f('名稱','名稱','技能的名字（Claude 的 /指令名）')+'<div class="v21-row" style="gap:12px;align-items:flex-end">'+sel('平台','平台',['Claude','ChatGPT','Gemini','其他'])+sel('狀態','狀態',['使用中','待確認','已被取代','不掛'])+'</div>'
      +f('用途說明','用途說明','外層看得到',2)+f('掛載步驟','掛在哪幾步','類別#步驟號，多個用「；」')
      +f('叫用提示詞','叫用提示詞','外層看得到、一鍵複製；用 {{ }} 標出每次要改的地方',5)+f('哪裡找','哪裡找','例：Claude 帳號的技能、ChatGPT → 外掛程式 → 技能',3)
      +f('輸入','輸入','要先上傳什麼')+f('產出','產出','會產出什麼')+f('備註','備註','',2)
      +'<div class="v21-fld">同步狀態<div class="v21-row" data-syncrow><span class="'+(sy.k==='warn'?'v21-sync':'v21-st')+'">'+esc(sy.t)+'</span><span class="v21-empty" style="font-size:12px">雲端 '+esc(cur['雲端備份日期']||'—')+'　AI 帳號 '+esc(cur['AI 帳號更新日期']||'—')+'</span><button type="button" class="v21-btn" data-synced>AI 帳號已更新到這一版（記今天）</button></div></div></div>'
      +'<div class="v21-fld" style="margin-top:10px">MD 全文 <span class="h">丟 .md 或 .zip 檔，或直接貼上 MD 全文；存到雲端「工作管理系統/Skill庫/平台」</span>'
      +'<div class="v21-drop" data-drop tabindex="0"><b>把 .md／.zip 丟進來</b>，或點這裡選檔案</div>'
      +'<div data-fileinfo style="margin:6px 0">'+(fi?'<div class="v21-msg info">目前的雲端備份：'+esc(fi.name)+'（'+esc(cur['雲端備份日期']||'')+'）<button type="button" class="v21-btn" data-loadmd style="margin-left:8px">載入全文來改</button></div>':'<div class="v21-msg info">雲端還沒有 MD 備份。</div>')+'</div>'
      +'<textarea data-md rows="8" style="width:100%;font-family:ui-monospace,Consolas,monospace;font-size:12px;border:1px solid var(--border2);border-radius:8px;padding:6px 10px" placeholder="（選填）在這裡貼上或修改 MD 全文，儲存時會存成新版 .md"></textarea></div>'
      +'<div data-msg></div>',
    foot:(!isNew?'<button type="button" class="v21-btn warn" data-del>刪除這個 Skill</button>':'')+byField('skill')+'<span class="sp"></span><span class="hint">按儲存就立刻生效</span><button type="button" class="v21-btn" data-n>取消</button><button type="button" class="v21-btn pri" data-y>儲存</button>',
    beforeClose:function(v){return M.guard?M.guard(v):true;}});
  var newFile=null, mdLoaded='', synced=false;
  var FIELDS=['名稱','平台','狀態','用途說明','掛載步驟','叫用提示詞','哪裡找','輸入','產出','備註'];
  function vals(){var o2={};FIELDS.forEach(function(k){var x=M.$('[data-k="'+k+'"]');o2[k]=x?x.value.replace(/\r\n?/g,'\n').replace(/\s+$/,''):'';});return o2;}
  var snap=JSON.stringify(vals());
  function say(h,c){M.$('[data-msg]').innerHTML=h?'<div class="v21-msg '+(c||'info')+'">'+h+'</div>':'';}
  var dz=M.$('[data-drop]'), inp=document.createElement('input'); inp.type='file'; inp.accept='.md,.markdown,.txt,.zip'; inp.style.display='none'; dz.appendChild(inp);
  dz.onclick=function(e){if(e.target!==inp)inp.click();}; inp.onchange=function(){if(inp.files[0])takeMd(inp.files[0]);};
  dz.ondragover=function(e){e.preventDefault();dz.classList.add('over');}; dz.ondragleave=function(){dz.classList.remove('over');};
  dz.ondrop=function(e){e.preventDefault();dz.classList.remove('over');var x=e.dataTransfer.files[0];if(x)takeMd(x);};
  function takeMd(file){
    newFile=file;
    if(/\.zip$/i.test(file.name)){M.$('[data-fileinfo]').innerHTML='<div class="v21-msg ok">✓ 要上傳：'+esc(file.name)+'（zip 整包存到雲端）</div>';return;}
    file.text().then(function(t2){M.$('[data-md]').value=t2;newFile=null;M.$('[data-fileinfo]').innerHTML='<div class="v21-msg ok">✓ 讀進 '+esc(file.name)+'，可以在下面再改</div>';
      var nm=(t2.match(/^---[\s\S]*?\nname:\s*(.+)\n/)||[])[1]; if(nm&&!M.$('[data-k="名稱"]').value)M.$('[data-k="名稱"]').value=nm.trim();});
  }
  var lm=M.$('[data-loadmd]'); if(lm)lm.onclick=function(){lm.disabled=true;W.fget(fi.id).then(function(r){mdLoaded=W.utf8(r.b64);M.$('[data-md]').value=mdLoaded;lm.textContent='已載入';},function(e){lm.disabled=false;say(esc(e.message),'err');});};
  M.$('[data-synced]').onclick=function(){synced=true;this.disabled=true;this.textContent='✓ 儲存時記今天';};
  dirtyGuard(M,function(){return JSON.stringify(vals())!==snap||!!newFile||M.$('[data-md]').value!==mdLoaded||synced;},save);
  function save(){
    var v=vals(); if(!v['名稱']){say('請填名稱','err');return;}
    var by=M.$('[data-by]').value, md=M.$('[data-md]').value, links=W.links(v['掛載步驟']), l0=links[0]||{cat:cat,no:no}, sn=(W.step(l0.cat,l0.no)||{}).name||'';
    var B=M.$('[data-y]');B.disabled=true; var L=W.busy('儲存 Skill…'), after=Object.assign({},v), up=null;
    if(newFile)up=W.upload({kind:'skill',plat:v['平台'],base:v['名稱'],step:sn,file:newFile,old:fi?fi.id:''});
    else if(md.trim()&&md!==mdLoaded)up=W.upload({kind:'skill',plat:v['平台'],base:v['名稱'],step:sn,b64:W.bufToB64(new TextEncoder().encode(md).buffer),ext:'md',mime:'text/markdown',old:fi?fi.id:''});
    var newMd=!!up;
    (up||Promise.resolve(null)).then(function(nf){
      if(nf){after['雲端檔案']=nf.url;after['檔案資訊']=JSON.stringify(nf);after['雲端備份日期']=W.today();}
      if(synced)after['AI 帳號更新日期']=W.today();
      var before={}; if(!isNew){FIELDS.concat(['雲端檔案','檔案資訊','雲端備份日期','AI 帳號更新日期']).forEach(function(k){before[k]=o[k]||'';});}
      var aft={}; Object.keys(after).forEach(function(k){if(isNew||String(before[k]||'')!==String(after[k]||''))aft[k]=after[k];});
      return W.save('skill',isNew?'':o['Skill ID'],before,aft,{by:by,isNew:isNew,label:v['名稱']});
    }).then(function(r){
      if(!r||!r.ok){L.fail();B.disabled=false;return;}
      L.done('完成'); M.close('saved'); CUR.skill=r.key; CUR.tab='skill'; W.refreshWork(); if(opt.after)opt.after(r);
      if(newMd&&!synced)W.syncNag(r.row||{},r.key);
      else W.toast(r.pend?'✓ 已存，標成「待確認」':'✓ Skill 已存');
    }).catch(function(e){L.fail();B.disabled=false;say('沒有存成功：'+esc(e.message),'err');});
  }
  M.$('[data-y]').onclick=save; M.$('[data-n]').onclick=function(){M.close('n');};
  var del=M.$('[data-del]'); if(del)del.onclick=function(){
    W.confirm('刪除 Skill','確定從 Skill 庫刪除「'+esc(o['名稱'])+'」？（AI 帳號裡的技能不會受影響；雲端 MD 留著）','刪除').then(function(y){
      if(!y)return; var bf={};FIELDS.forEach(function(k){bf[k]=o[k]||'';});
      W.save('skill',o['Skill ID'],bf,{},{del:true,by:M.$('[data-by]').value,label:o['名稱']}).then(function(r){if(r&&r.ok){W.toast('✓ 已刪除');M.forceClose=true;M.close('saved');W.refreshWork();if(opt.after)opt.after(r);}}).catch(function(e){alert(e.message);});
    });
  };
};
W.syncNag=function(row,id){
  var M=W.modal({cls:'sm',title:'記得也到 '+esc(row['平台']||'AI')+' 更新',body:'<p style="line-height:1.7;margin:0">雲端備份已經是新版了，但 '+esc(row['平台']||'AI')+' 帳號裡的「'+esc(row['名稱']||'')+'」還是舊的。'+(row['平台']==='Claude'?'Claude 的技能可以請 Claude 在聊天裡改好、產生卡片給你存。':'請到 ChatGPT 的技能頁重新上傳。')+'<br>更新完再按「已同步」，卡片上的 ⚠ 才會消失。</p>',
    foot:'<span class="sp"></span><button type="button" class="v21-btn" data-n>稍後</button><button type="button" class="v21-btn pri" data-y>已同步（記今天）</button>'});
  M.$('[data-n]').onclick=function(){M.close();};
  M.$('[data-y]').onclick=function(){W.save('skill',id,{'AI 帳號更新日期':row['AI 帳號更新日期']||''},{'AI 帳號更新日期':W.today()},{label:row['名稱']}).then(function(){M.close();W.toast('✓ 已同步');W.refreshWork();},function(e){alert(e.message);});};
};
})();

/* v21（第 9 批）：📚 資料庫（SOP／範本／Skill／Agent Memory／商品更新＋待確認） */
(function(){
'use strict';
var W=window.WM9; if(!W||W.__db)return; W.__db=true;
var esc=W.esc, S=W.S;
var DB={tab:'tpl',cat:'',q:'',sel:null,M:null};

function cats(){
  var c={}; (APP.steps||[]).forEach(function(s){c[s.cat]=1;}); (APP.opts&&APP.opts.cat||[]).forEach(function(x){c[x]=1;});
  var cnt={}; (window.FULL&&FULL.t||[]).forEach(function(t){if(t.cat)cnt[t.cat]=(cnt[t.cat]||0)+1;});
  return Object.keys(c).sort(function(a,b){return (cnt[b]||0)-(cnt[a]||0)||a.localeCompare(b,'zh-Hant');});
}
function firstCat(t){return (t.links&&t.links[0]&&t.links[0].cat)||'未掛步驟';}
function stepName(cat,no){var s=W.step(cat,no);return s?s.name:'';}
function linkLabel(l){return l.cat+(l.no!=null?' #'+l.no+' '+stepName(l.cat,l.no):'（整個類別）');}
function match(s){var q=DB.q.trim().toLowerCase();return !q||String(s||'').toLowerCase().indexOf(q)>=0;}

W.openDb=function(tab,opt){
  opt=opt||{};
  if(!W.editing()){alert('資料庫要在編輯模式才能用');return;}
  DB.tab=tab||DB.tab||'tpl'; DB.cat=opt.cat||''; DB.q=''; DB.sel=null;
  if(DB.M&&!DB.M.closed)DB.M.close();
  var M=DB.M=W.modal({cls:'lg',title:'📚 資料庫',sub:'SOP、範本、Skill、商品更新都在這裡；改了按儲存就立刻生效',body:'',foot:null});
  M.dlg.querySelector('.v21-db').outerHTML='<div class="v21-dbtop" data-top></div><div class="v21-dbmain" data-main></div>';
  paint();
};
function pendCount(){var o={};S.pend.forEach(function(p){if(p['欄位']!=='（搬家）')o[p['類型']+'\u0001'+p['對象']]=1;});return Object.keys(o).length;}
/* 頁首：agent 改過、還沒確認的筆數（有才出現） */
function pendChip(){
  var nt=document.querySelector('.v19-nt[data-act="notes"]'); if(!nt||!nt.parentNode)return;
  var c=document.getElementById('v21PendChip'), n=S.ready&&W.editing()?pendCount():0;
  if(!c){c=document.createElement('button');c.type='button';c.id='v21PendChip';c.className='v19-nt v21-pendchip';c.onclick=function(){W.openDb('pend');};nt.parentNode.insertBefore(c,nt);}
  var h='🖍 待確認<span class="c">'+n+'</span>'; if(c.innerHTML!==h)c.innerHTML=h;
  var t='agent 改過、等你確認的有 '+n+' 筆，點開看左右對照'; if(c.title!==t)c.title=t;
  if(c.hidden!==!n)c.hidden=!n;
}
function paint(){
  var M=DB.M; if(!M||M.closed)return;
  var tabs=[['pend','待確認（'+pendCount()+'）'],['sop','SOP'],['tpl','範本'],['skill','Skill'],['am','Agent Memory'],['pu','商品更新']];
  M.$('[data-top]').innerHTML=tabs.map(function(t){if(t[0]==='pend'&&!pendCount()&&!(S.late||[]).length)return '';return '<button type="button" class="v21-dbtab'+(t[0]==='pend'?' pend':'')+(DB.tab===t[0]?' on':'')+'" data-dt="'+t[0]+'">'+t[1]+'</button>';}).join('')
    +(DB.tab==='tpl'?'<button type="button" class="v21-btn" data-dnew style="margin-left:8px">＋ 新增範本</button>':DB.tab==='skill'?'<button type="button" class="v21-btn" data-dnew style="margin-left:8px">＋ 新增 Skill</button>':DB.tab==='pu'?'<button type="button" class="v21-btn" data-dnew style="margin-left:8px">＋ 新增一筆商品更新</button>':DB.tab==='am'?'<button type="button" class="v21-btn" data-dnew style="margin-left:8px">＋ 新增 Agent Memory</button>':'')
    +'<input type="search" placeholder="搜尋" data-q value="'+esc(DB.q)+'" aria-label="搜尋">';
  W.$$('[data-dt]',M.el).forEach(function(b){b.onclick=function(){DB.tab=b.dataset.dt;DB.sel=null;paint();};});
  var q=M.$('[data-q]'); q.oninput=function(){DB.q=q.value;paintMain();}; 
  var nb=M.$('[data-dnew]'); if(nb)nb.onclick=function(){
    if(DB.tab==='tpl'){var c=DB.cat||cats()[0]||'';W.openTplDlg(c,'',null,{after:function(r){DB.sel=r.key;paint();}});}
    else if(DB.tab==='skill')W.openSkillDlg(DB.cat||'','',null,{after:function(r){DB.sel=r.key;paint();}});
    else if(DB.tab==='pu')W.openPuDlg(null,{after:function(r){DB.sel=r.key;paint();}});
    else if(DB.tab==='am')W.openAmDlg(null,{after:function(r){DB.sel=r.key;paint();}});
  };
  paintMain();
}
function paintMain(){
  var M=DB.M, main=M.$('[data-main]');
  if(S.loading&&DB.tab!=='sop'){main.style.gridTemplateColumns='1fr';main.innerHTML='<div class="v21-blank" role="status">載入中…</div>';return;}
  if(DB.tab==='pend'){main.style.gridTemplateColumns='1fr';main.innerHTML='<div class="v21-dblist" style="border:0">'+pendList()+'</div>';bindMain(main);return;}
  if(DB.tab==='pu'){main.style.gridTemplateColumns='minmax(0,1fr) minmax(0,1.1fr)';main.innerHTML='<div class="v21-dblist">'+puList()+'</div><div class="v21-dbprev" data-prev>'+puPrev()+'</div>';bindMain(main);W.hydrate(main);return;}
  if(DB.tab==='am'){main.style.gridTemplateColumns='minmax(0,1fr) minmax(0,1.1fr)';main.innerHTML='<div class="v21-dblist">'+amList()+'</div><div class="v21-dbprev" data-prev>'+amPrev()+'</div>';bindMain(main);return;}
  main.style.gridTemplateColumns='';
  var cl=cats(), counts={};
  cl.forEach(function(c){counts[c]=countFor(c);});
  cl.sort(function(a,b){return (counts[b]>0)-(counts[a]>0);});
  main.innerHTML='<div class="v21-dbcats"><button type="button" class="v21-dbcat'+(!DB.cat?' on':'')+'" data-dc="">全部<span class="c">'+countFor('')+'</span></button>'
    +cl.map(function(c){return '<button type="button" class="v21-dbcat'+(DB.cat===c?' on':'')+(counts[c]?'':' zero')+'" data-dc="'+esc(c)+'">'+esc(c)+'<span class="c">'+counts[c]+'</span></button>';}).join('')+'</div>'
    +'<div class="v21-dblist" data-list>'+(DB.tab==='sop'?sopList():DB.tab==='tpl'?tplList():skillList())+'</div>'
    +'<div class="v21-dbprev" data-prev>'+prev()+'</div>';
  bindMain(main); W.hydrate(main);
}
function countFor(c){
  if(DB.tab==='sop')return (APP.steps||[]).filter(function(s){return !c||s.cat===c;}).length;
  if(DB.tab==='tpl')return (APP.tpl||[]).filter(function(t){return !c||(t.links||[]).some(function(l){return l.cat===c;});}).length;
  return S.skills.filter(function(o){return !c||W.links(o['掛載步驟']).some(function(l){return l.cat===c;});}).length;
}
/* ---- SOP：一個類別的所有步驟；看得出哪幾步還沒寫 ---- */
function sopFill(s){return ['step','url','prm','hand','ref'].filter(function(k){return s[k];}).length;}
function sopList(){
  var a=(APP.steps||[]).filter(function(s){return (!DB.cat||s.cat===DB.cat)&&match(s.cat+s.name+s.step+s.url+s.prm+s.ref);}).sort(function(x,y){return x.cat===y.cat?x.no-y.no:x.cat.localeCompare(y.cat,'zh-Hant');});
  if(!a.length)return '<div class="v21-blank">沒有符合的步驟</div>';
  var out='',last='';
  a.forEach(function(s){
    if(s.cat!==last){out+='<div class="v21-dbgrp">'+esc(s.cat)+'</div>';last=s.cat;}
    var k=W.stepKey(s.cat,s.no), n=sopFill(s), pd=W.pendFor('sop',k).length;
    out+='<button type="button" class="v21-it'+(DB.sel===k?' on':'')+'" data-ds="'+esc(k)+'"><span class="t">#'+esc(s.no)+' '+esc(s.name)+(W.workLabel?W.workLabel(s.cat,s.no,s.name):'')+(pd?'<span class="v21-tag pend">待確認</span>':'')+(S.cred.n[k]?'<span class="v21-tag">🔒</span>':'')+'</span><span class="s'+(n?'':' miss')+'">'+(n?'已寫 '+n+'／5 段：'+['步驟','網址','提示詞','交棒','參考'].filter(function(lb,i){return s[['step','url','prm','hand','ref'][i]];}).join('、'):'還沒寫 SOP')+'</span></button>';
  });
  return out;
}
/* ---- 範本：每份只出現一次 ---- */
function tplList(){
  var a=(APP.tpl||[]).filter(function(t){
    if(DB.cat&&!(t.links||[]).some(function(l){return l.cat===DB.cat;}))return false;
    return match(t.name+t.type+t.use+t.subj+W.htmlText(t.html).slice(0,2000));
  });
  if(!a.length)return '<div class="v21-blank">沒有符合的範本</div>';
  var groups={}; a.forEach(function(t){var g=DB.cat||firstCat(t);(groups[g]=groups[g]||[]).push(t);});
  return Object.keys(groups).sort(function(x,y){return x.localeCompare(y,'zh-Hant');}).map(function(g){
    return '<div class="v21-dbgrp">'+esc(g)+'</div>'+groups[g].sort(function(x,y){return x.name.localeCompare(y.name,'zh-Hant');}).map(function(t){
      var other=(t.links||[]).filter(function(l){return DB.cat?l.cat!==DB.cat:l.cat!==firstCat(t);});
      var share=DB.cat&&firstCat(t)!==DB.cat, pd=W.pendFor('tpl',t.id).length;
      var here=(t.links||[]).filter(function(l){return l.cat===(DB.cat||firstCat(t));}).map(function(l){return l.no!=null?'#'+l.no:'整類';}).join('、');
      return '<button type="button" class="v21-it'+(DB.sel===t.key?' on':'')+'" data-dtk="'+esc(t.key)+'"><span class="t">'+(W.TICON[t.type]||'•')+' '+esc(t.name)+(share?'<span class="v21-tag share">共用</span>':'')+(pd?'<span class="v21-tag pend">待確認</span>':'')+'</span>'
        +'<span class="s">'+esc(t.type)+(here?'・'+esc(here):'')+(t.finfo?'・☁ 雲端原檔':'')+'</span>'
        +(other.length?'<span class="also">也用在：'+other.map(function(l){return esc(l.cat+(l.no!=null?'#'+l.no:''));}).join('、')+'</span>':'')+'</button>';
    }).join('');
  }).join('');
}
/* ---- Skill：依平台分，還沒同步的在最上面 ---- */
function skillList(){
  var a=S.skills.filter(function(o){
    if(DB.cat&&!W.links(o['掛載步驟']).some(function(l){return l.cat===DB.cat;}))return false;
    return match(o['名稱']+o['用途說明']+o['叫用提示詞']+o['平台']);
  });
  if(!a.length)return '<div class="v21-blank">沒有符合的 Skill</div>';
  var rank=function(o){var s=W.syncState(o);return (s.k==='warn'?0:1)*10+(/已被取代|不掛/.test(o['狀態']||'')?5:0);};
  var plats={}; a.forEach(function(o){var p=o['平台']||'其他';(plats[p]=plats[p]||[]).push(o);});
  return ['Claude','ChatGPT','Gemini','其他'].filter(function(p){return plats[p];}).map(function(p){
    return '<div class="v21-dbgrp">'+esc(p)+'</div>'+plats[p].sort(function(x,y){return rank(x)-rank(y)||x['名稱'].localeCompare(y['名稱']);}).map(function(o){
      var sy=W.syncState(o), pd=W.pendFor('skill',o['Skill ID']).length;
      return '<button type="button" class="v21-it'+(DB.sel===o['Skill ID']?' on':'')+'" data-dsk="'+esc(o['Skill ID'])+'"><span class="t">'+esc(o['名稱'])+(sy.k==='warn'?'<span class="v21-sync">⚠ 還沒同步</span>':'')+(pd?'<span class="v21-tag pend">待確認</span>':'')+(o['狀態']&&o['狀態']!=='使用中'?'<span class="v21-tag">'+esc(o['狀態'])+'</span>':'')+'</span>'
        +'<span class="s">'+esc(o['用途說明']||'')+'</span><span class="also">'+(o['掛載步驟']?'掛在：'+esc(o['掛載步驟']):'還沒掛到步驟')+'</span></button>';
    }).join('');
  }).join('');
}
function prev(){
  if(DB.tab==='sop'){
    var s=(APP.steps||[]).filter(function(x){return W.stepKey(x.cat,x.no)===DB.sel;})[0];
    if(!s)return '<div class="v21-blank">點左邊的步驟看 SOP</div>';
    return '<div class="hd"><b>'+esc(s.cat)+' #'+esc(s.no)+' '+esc(s.name)+'</b><span class="sp"></span><button type="button" class="v21-btn pri" data-pedit>✎ 更新</button></div><div class="v21-body" style="padding:0">'+W.sopHtmlFor(s.cat,s.no)+'</div>';
  }
  if(DB.tab==='tpl'){
    var t=(APP.tpl||[]).filter(function(x){return x.key===DB.sel;})[0];
    if(!t)return '<div class="v21-blank">點左邊的範本看內容</div>';
    return '<div class="hd"><b>'+(W.TICON[t.type]||'•')+' '+esc(t.name)+'</b><span class="v21-st">'+esc(t.type)+'</span><span class="sp"></span><button type="button" class="v21-btn pri" data-pedit>✎ 更新</button></div>'
      +'<div class="v21-use">掛在：'+((t.links||[]).map(linkLabel).map(esc).join('、')||'還沒掛到步驟')+(t.by?'　最後修改：'+esc(t.by)+' '+esc(t.upd||''):'')+'</div>'
      +W.pendBanner('tpl',t.id,t.name)+'<div style="flex:1;min-height:200px">'+W.tplBody(t)+'</div><div class="v21-act" style="border-radius:8px">'+W.tplActs(t)+'</div>';
  }
  var o=S.skills.filter(function(x){return x['Skill ID']===DB.sel;})[0];
  if(!o)return '<div class="v21-blank">點左邊的 Skill 看內容</div>';
  return '<div class="v21-note">以 Claude／ChatGPT 帳號裡已安裝的技能為準，雲端只是備份和同步。</div>'+W.skillCard(o)+'<div class="v21-use">掛在：'+(W.links(o['掛載步驟']).map(linkLabel).map(esc).join('、')||'還沒掛到步驟')+(o['備註']?'<br>備註：'+esc(o['備註']):'')+'</div>';
}
/* ---- 待確認：agent 改過、還沒確認的 ---- */
/* 超過 7 天沒確認的：內容照常生效，半年內還可以改回去 */
function lateList(){
  var a=(S.late||[]).slice().reverse(); if(!a.length)return '';
  return '<div class="v21-note" style="margin-top:14px">逾期未確認（'+a.length+'）：超過 7 天沒確認，內容照常生效。半年內都可以改回去。</div>'+a.map(function(p){
    return '<div class="v21-it" style="cursor:default"><span class="t"><span class="v21-tag">'+esc(p['類型'])+'</span>'+esc(p['名稱']||p['對象'])+'・'+esc(p['欄位'])+'</span><span class="s">'+esc(p['修改者'])+'・'+esc(W.md(p['時間']))+'<br>改前：'+esc(String(p['改前']).slice(0,80)||'（空白）')+'<br>改後：'+esc(String(p['改後']).slice(0,80)||'（空白）')+'</span><button type="button" class="v21-btn" data-late="'+esc(p['紀錄ID'])+'">改回去</button></div>';}).join('');
}
document.addEventListener('click',function(e){
  var b=e.target.closest&&e.target.closest('[data-late]'); if(!b)return; b.disabled=true;
  W.api('libAct',{ids:[b.dataset.late],act:'revert'}).then(function(r){
    if(!r||(!r.ok&&!r.bad))throw new Error(W.errText(r));
    if(r.bad&&r.bad.length){b.disabled=false;W.toast('沒有改回去：'+r.bad[0].why,6000);return;}
    W.toast('已改回去'); window.V19.reload();
  }).catch(function(x){b.disabled=false;W.toast('沒有改回去：'+x.message,6000);});
});
function pendList(){
  var P=S.pend.filter(function(p){return p['欄位']!=='（搬家）';}); if(!P.length)return '<div class="v21-blank">沒有待確認的修改 🎉</div>'+lateList();
  var g={}; P.forEach(function(p){var k=p['類型']+'\u0001'+p['對象'];(g[k]=g[k]||[]).push(p);});
  return '<div class="v21-note">agent 改過的地方都在這裡。點開會看到改之前／改之後的左右對照，差異用螢光筆標出；確認後標記就會消失。</div>'
    +Object.keys(g).map(function(k){var a=g[k],p=a[a.length-1],kind=Object.keys(W.KIND).filter(function(x){return W.KIND[x]===p['類型'];})[0];
      return '<button type="button" class="v21-it" data-dpend="'+esc(kind)+'\u0001'+esc(p['對象'])+'\u0001'+esc(p['名稱'])+'"><span class="t"><span class="v21-tag pend">'+esc(p['類型'])+'</span>'+esc(p['名稱']||p['對象'])+'</span><span class="s">'+esc(a.map(function(x){return x['修改者'];}).filter(function(x,i,arr){return arr.indexOf(x)===i;}).join('、'))+'・'+esc(W.md(p['時間']))+' '+esc(String(p['時間']).slice(11))+'・改了 '+a.length+' 處：'+esc(a.map(function(x){return x['欄位'];}).join('、'))+'</span></button>';
    }).join('')+lateList();
}
/* ---- 商品更新：最新（生效日）在最上面，一條線：條文 → 網頁 → 社群貼文 → 廣告 ---- */
var STAGES=['條文','網頁','社群貼文','廣告'];
function puDate(o){return o['生效日']||o['收到日']||'';}
function puArrows(o){return '<span class="v21-pu">'+STAGES.map(function(s){var v=o[s]||'還沒做';return '<span class="'+(v==='完成'?'done':v==='進行中'?'doing':'')+'" title="'+esc(s+'：'+v)+'">'+(v==='完成'?'✓ ':'')+esc(s)+'</span>';}).join('')+'</span>';}
function puList(){
  var a=S.pus.filter(function(o){return match(o['主題']+o['重點']+o['相關專案']);}).sort(function(x,y){return puDate(y).localeCompare(puDate(x));});
  if(!a.length)return '<div class="v21-blank">還沒有商品更新。按上面的「＋ 新增一筆商品更新」。</div>';
  return '<div class="v21-note">一次更新一條線：條文 → 網頁 → 社群貼文 → 廣告。照生效日排，最新的在最上面。</div>'+a.map(function(o){
    var pd=W.pendFor('pu',o['更新ID']).length;
    return '<button type="button" class="v21-it'+(DB.sel===o['更新ID']?' on':'')+'" data-dpu="'+esc(o['更新ID'])+'"><span class="t">'+esc(o['生效日']?W.mdFull(o['生效日'])+' 生效':'生效日待補')+'　'+esc(o['主題'])+(pd?'<span class="v21-tag pend">待確認</span>':'')+'</span>'
      +'<span class="s">收到 '+esc(o['收到日']?W.mdFull(o['收到日']):'—')+(o['相關專案']?'・'+esc(o['相關專案']):'')+'</span>'+puArrows(o)+'</button>';
  }).join('');
}
W.mdFull=function(s){var m=String(s||'').match(/^(\d{4})-(\d{2})-(\d{2})/);return m?m[1]+'/'+(+m[2])+'/'+(+m[3]):String(s||'');};
var PUFILES={};
function puPrev(){
  var o=S.pus.filter(function(x){return x['更新ID']===DB.sel;})[0];
  if(!o)return '<div class="v21-blank">點左邊的更新看內容</div>';
  var fo=W.js(o['資料夾資訊'],null), files=PUFILES[o['更新ID']];
  return '<div class="hd"><b>'+esc(o['主題'])+'</b><span class="sp"></span><button type="button" class="v21-btn pri" data-pedit>✎ 更新</button></div>'
    +W.pendBanner('pu',o['更新ID'],o['主題'])
    +'<div class="v21-use">生效日：<b>'+esc(o['生效日']?W.mdFull(o['生效日']):'待補')+'</b>　收到日：'+esc(o['收到日']?W.mdFull(o['收到日']):'—')+(o['相關專案']?'<br>相關專案：'+esc(o['相關專案']):'')+'</div>'
    +puArrows(o)
    +'<div class="v21-sec" style="border-top:0"><div class="lb">重點</div><div class="ct">'+(o['重點']?W.richText(o['重點']):'<span class="v21-empty">（還沒寫）</span>')+'</div></div>'
    +(o['備註']?'<div class="v21-sec"><div class="lb">備註</div><div class="ct">'+W.richText(o['備註'])+'</div></div>':'')
    +'<div class="v21-sec"><div class="lb">雲端資料夾</div><div class="ct">'+(fo?'<a href="'+esc(o['雲端資料夾']||fo.url)+'" target="_blank" rel="noopener">☁ '+esc(fo.name)+'</a>'
      +'<div class="v21-files" data-files style="margin-top:6px">'+(files?(files.length?files.map(function(f){return '<a href="'+esc(f.url)+'" target="_blank" rel="noopener">'+(W.TICON[W.typeOfFile(f.name,f.mime)]||'📎')+' '+esc(f.name)+'</a>';}).join(''):'<span class="v21-empty">資料夾裡還沒有從系統放進去的檔案</span>'):'<button type="button" class="v21-btn" data-puls>列出檔案</button>')+'</div>'
      +'<div class="v21-empty" style="font-size:11.5px;margin-top:4px">只列得出從系統上傳的檔案；你自己在雲端硬碟拖進去的，要在雲端打開資料夾看。</div>':'<span class="v21-empty">還沒有資料夾，按「✎ 更新」丟第一個檔案就會建立</span>')+'</div></div>';
}
/* ---- Agent Memory：只讀索引，最新的在最上面；全文點預覽連結到雲端看 ---- */
function amSafeUrl(u){return W.amUrl(u);}
function amList(){
  var a=(S.ams||[]).filter(function(o){return match(o['紀錄ID']+o['子任務名稱']+(o['專案']||'')+o['Task ID']+o['執行 Agent']+o['SOP / Skill 版本']+o['審核狀態']+o['MD 檔名']+o['備註']);})
    .sort(function(x,y){var t=x['審核狀態']==='範本'?1:0,u=y['審核狀態']==='範本'?1:0;return t-u||String(y['執行日期']||'').localeCompare(String(x['執行日期']||''))||String(y['紀錄ID']).localeCompare(String(x['紀錄ID']));});
  if(!a.length)return '<div class="v21-blank">'+(DB.q?'沒有符合的紀錄':'〈Agent Memory〉分頁還沒有紀錄')+'</div>';
  return '<div class="v21-note">每次任務的 Agent 工作記憶。這裡只放索引，全文點「預覽」到雲端「工作管理系統/Agent Memory」看。用「專案＋子任務名稱」掛到子任務，編輯子任務的 Agent Memory 頁籤看得到。</div>'+a.map(function(o){
    var st=o['審核狀態']||'', pd=W.pendFor('am',o['紀錄ID']).length;
    return '<button type="button" class="v21-it'+(DB.sel===o['紀錄ID']?' on':'')+'" data-dam="'+esc(o['紀錄ID'])+'"><span class="t">'+esc(o['紀錄ID'])+'　'+esc(o['子任務名稱']||'')+(st?'<span class="v21-tag'+(st==='待審核'?' pend':'')+'">'+esc(st)+'</span>':'')+(pd?'<span class="v21-tag pend">待確認</span>':'')+'</span>'
      +'<span class="s">'+esc(o['執行日期']?W.mdFull(o['執行日期']):'日期待補')+(o['執行 Agent']?'・'+esc(o['執行 Agent']):'')+(o['SOP / Skill 版本']?'・'+esc(o['SOP / Skill 版本']):'')+'</span>'
      +(o['專案']?'<span class="also">'+esc(o['專案'])+'</span>':'')+'</button>';
  }).join('');
}
function amPrev(){
  var o=(S.ams||[]).filter(function(x){return x['紀錄ID']===DB.sel;})[0];
  if(!o)return '<div class="v21-blank">點左邊的紀錄看索引</div>';
  var url=amSafeUrl(o['雲端檔案（預覽連結）']);
  var row=function(k,v,first){return '<div class="v21-sec"'+(first?' style="border-top:0"':'')+'><div class="lb">'+esc(k)+'</div><div class="ct">'+(v?esc(v):'<span class="v21-empty">—</span>')+'</div></div>';};
  return '<div class="hd"><b>'+esc(o['紀錄ID'])+'　'+esc(o['子任務名稱']||'')+'</b><span class="sp"></span>'+(url?'<a class="v21-btn" href="'+esc(url)+'" target="_blank" rel="noopener">☁ 預覽 MD 檔</a>':'')+'<button type="button" class="v21-btn pri" data-pedit>✎ 更新</button></div>'
    +W.pendBanner('am',o['紀錄ID'],o['子任務名稱'])
    +row('專案',o['專案'],1)+row('Task ID',o['Task ID'])+row('執行日期',o['執行日期']?W.mdFull(o['執行日期']):'')+row('執行 Agent',o['執行 Agent'])
    +row('SOP / Skill 版本',o['SOP / Skill 版本'])+row('審核狀態',o['審核狀態'])
    +'<div class="v21-sec"><div class="lb">MD 檔</div><div class="ct">'+(url?'<a href="'+esc(url)+'" target="_blank" rel="noopener">☁ '+esc(o['MD 檔名']||'開啟雲端檔案')+'</a>':(o['MD 檔名']?esc(o['MD 檔名'])+'　<span class="v21-empty">（還沒有預覽連結）</span>':'<span class="v21-empty">—</span>'))+'</div></div>'
    +(o['備註']?'<div class="v21-sec"><div class="lb">備註</div><div class="ct">'+W.richText(o['備註'])+'</div></div>':'')
    +'<div class="v21-use">最後修改：'+esc(o['修改者']||'—')+(o['最後更新']?' '+esc(o['最後更新']):'')+'</div>';
}
function bindMain(main){
  W.$$('[data-dam]',main).forEach(function(b){b.onclick=function(){DB.sel=b.dataset.dam;paintMain();};});
  W.$$('[data-dc]',main).forEach(function(b){b.onclick=function(){DB.cat=b.dataset.dc;DB.sel=null;paintMain();};});
  W.$$('[data-ds]',main).forEach(function(b){b.onclick=function(){DB.sel=b.dataset.ds;paintMain();};});
  W.$$('[data-dtk]',main).forEach(function(b){b.onclick=function(){DB.sel=b.dataset.dtk;paintMain();};});
  W.$$('[data-dsk]',main).forEach(function(b){b.onclick=function(){DB.sel=b.dataset.dsk;paintMain();};});
  W.$$('[data-dpu]',main).forEach(function(b){b.onclick=function(){DB.sel=b.dataset.dpu;paintMain();};});
  W.$$('[data-dpend]',main).forEach(function(b){b.onclick=function(){var p=b.dataset.dpend.split('\u0001');W.review(W.pendFor(p[0],p[1]),p[2]).then(function(){paint();});};});
  var pe=main.querySelector('[data-pedit]'); if(pe)pe.onclick=function(){
    var after=function(){paint();};
    if(DB.tab==='sop'){var p=DB.sel.split('#');W.openSopDlg(p.slice(0,-1).join('#'),p[p.length-1]);}
    else if(DB.tab==='tpl'){var t=(APP.tpl||[]).filter(function(x){return x.key===DB.sel;})[0];var l=(t.links||[])[0]||{cat:DB.cat||firstCat(t),no:''};W.openTplDlg(l.cat,l.no==null?'':l.no,t,{after:after});}
    else if(DB.tab==='skill'){var o=S.skills.filter(function(x){return x['Skill ID']===DB.sel;})[0];var l2=W.links(o['掛載步驟'])[0]||{cat:'',no:''};W.openSkillDlg(l2.cat,l2.no==null?'':l2.no,o,{after:after});}
    else if(DB.tab==='pu'){W.openPuDlg(S.pus.filter(function(x){return x['更新ID']===DB.sel;})[0],{after:after});}
    else if(DB.tab==='am'){var a=(S.ams||[]).filter(function(x){return x['紀錄ID']===DB.sel;})[0];if(a)W.openAmDlg(a,{after:after});}
  };
  W.$$('[data-wact]',main).forEach(function(b){b.onclick=function(e){e.preventDefault();W.tplAct(b.dataset.wact,(APP.tpl||[]).filter(function(t){return t.key===b.dataset.tk;})[0],b);};});
  W.$$('[data-wskcopy]',main).forEach(function(b){b.onclick=function(){var o=S.skills.filter(function(x){return x['Skill ID']===b.dataset.wskcopy;})[0];W.copyText(W.plainMk(o['叫用提示詞'])).then(function(){W.flash(b,'✓ 已複製');});};});
  W.$$('[data-wmd]',main).forEach(function(b){b.onclick=function(){W.loadMd(b.dataset.wmd,paintMain);};});
  W.$$('[data-wskedit]',main).forEach(function(b){b.onclick=function(){var o=S.skills.filter(function(x){return x['Skill ID']===b.dataset.wskedit;})[0];var l=W.links(o['掛載步驟'])[0]||{cat:'',no:''};W.openSkillDlg(l.cat,l.no==null?'':l.no,o,{after:function(){paint();}});};});
  var ls=main.querySelector('[data-puls]'); if(ls)ls.onclick=function(){var o=S.pus.filter(function(x){return x['更新ID']===DB.sel;})[0],fo=W.js(o['資料夾資訊'],null);ls.disabled=true;ls.textContent='讀取中…';
    W.call('ls',{id:fo.id}).then(function(r){PUFILES[o['更新ID']]=r.files;paintMain();},function(e){ls.disabled=false;ls.textContent='列出檔案';alert(e.message);});};
  if(W.credBind)W.credBind(main,paintMain);
}
W.on(function(k){ if(DB.M&&!DB.M.closed&&(k==='saved'||k==='pend'||k==='data'))paint(); try{pendChip();}catch(e){} });
/* 讓資料庫的 SOP 預覽跟子任務頁籤長得一樣 */
W.sopHtmlFor=function(cat,no){return W._sopHtml?W._sopHtml(cat,no,W.stepKey(cat,no)):'';};

/* ================= 商品更新：新增／更新 ================= */
W.openPuDlg=function(o,opt){
  opt=opt||{};
  var isNew=!o, cur=o||{'生效日':'','收到日':W.today(),'主題':'','重點':'','條文':'還沒做','網頁':'還沒做','社群貼文':'還沒做','廣告':'還沒做','相關專案':'','備註':''};
  var fo=W.js(cur['資料夾資訊'],null);
  var projs=[]; (window.FULL&&FULL.t||[]).forEach(function(t){if(t.p&&projs.indexOf(t.p)<0)projs.push(t.p);});
  var st=function(k){return '<label class="v21-fld">'+k+'<select data-k="'+k+'">'+['還沒做','進行中','完成','不需要'].map(function(x){return '<option'+(x===(cur[k]||'還沒做')?' selected':'')+'>'+x+'</option>';}).join('')+'</select></label>';};
  var M=W.modal({cls:'lg',title:isNew?'新增商品更新':'更新：'+esc(cur['主題']),sub:'條文 → 網頁 → 社群貼文 → 廣告',sticky:true,
    body:W.pendBanner('pu',cur['更新ID'],cur['主題'])
      +'<div class="v21-grid2"><label class="v21-fld">主題<input data-k="主題" value="'+esc(cur['主題'])+'" placeholder="例：道路救援保費調整"></label>'
      +'<div class="v21-row" style="gap:12px;align-items:flex-end"><label class="v21-fld">生效日 <span class="h">排序用</span><input type="date" data-k="生效日" value="'+esc(cur['生效日'])+'"></label><label class="v21-fld">收到日<input type="date" data-k="收到日" value="'+esc(cur['收到日'])+'"></label></div>'
      +'<label class="v21-fld span2">重點 <span class="h">條文改了什麼、哪些頁面要改、貼文要講什麼</span><textarea data-k="重點" rows="6">'+esc(cur['重點'])+'</textarea></label>'
      +'<div class="v21-row span2" style="gap:12px;grid-column:1/-1">'+STAGES.map(st).join('')+'</div>'
      +'<label class="v21-fld">相關專案<input data-k="相關專案" list="v21pjl" value="'+esc(cur['相關專案'])+'"><datalist id="v21pjl">'+projs.map(function(p){return '<option value="'+esc(p)+'">';}).join('')+'</datalist></label>'
      +'<label class="v21-fld">備註<input data-k="備註" value="'+esc(cur['備註'])+'"></label></div>'
      +'<div class="v21-fld" style="margin-top:10px">這次更新的檔案 <span class="h">條文、公文、網頁截圖、貼文圖、廣告素材都可以；信件檔（.msg／.eml）會轉成 .eml 存</span>'
      +'<div class="v21-drop" data-drop tabindex="0"><b>把檔案丟進來</b>（可以一次丟很多個），或點這裡選檔案<br><small>存到雲端「工作管理系統/商品更新/'+esc(fo?fo.name:'生效日_主題')+'」</small></div><div data-files style="margin-top:6px"></div></div>'
      +'<div data-msg></div>',
    foot:(!isNew?'<button type="button" class="v21-btn warn" data-del>刪除這筆</button>':'')+W.byField('pu')+'<span class="sp"></span><span class="hint">按儲存就立刻生效</span><button type="button" class="v21-btn" data-n>取消</button><button type="button" class="v21-btn pri" data-y>儲存</button>',
    beforeClose:function(v){return M.guard?M.guard(v):true;}});
  var FIELDS=['主題','生效日','收到日','重點','條文','網頁','社群貼文','廣告','相關專案','備註'], files=[];
  function vals(){var r={};FIELDS.forEach(function(k){var x=M.$('[data-k="'+k+'"]');r[k]=x?x.value.replace(/\r\n?/g,'\n').replace(/\s+$/,''):'';});return r;}
  var snap=JSON.stringify(vals());
  function say(h,c){M.$('[data-msg]').innerHTML=h?'<div class="v21-msg '+(c||'info')+'">'+h+'</div>':'';}
  var dz=M.$('[data-drop]'), inp=document.createElement('input'); inp.type='file'; inp.multiple=true; inp.style.display='none'; dz.appendChild(inp);
  function add(list){[].slice.call(list||[]).forEach(function(f){files.push(f);});M.$('[data-files]').innerHTML=files.map(function(f){return '<div class="v21-msg ok" style="margin:2px 0">✓ '+esc(f.name)+'（'+Math.max(1,Math.round(f.size/1024))+' KB）</div>';}).join('');
    var first=files[0]; if(first&&!M.$('[data-k="主題"]').value)M.$('[data-k="主題"]').value=W.baseOf(first.name);}
  dz.onclick=function(e){if(e.target!==inp)inp.click();}; inp.onchange=function(){add(inp.files);};
  dz.ondragover=function(e){e.preventDefault();dz.classList.add('over');}; dz.ondragleave=function(){dz.classList.remove('over');};
  dz.ondrop=function(e){e.preventDefault();dz.classList.remove('over');add(e.dataTransfer.files);};
  W.guardDirty(M,function(){return JSON.stringify(vals())!==snap||files.length>0;},save);
  function save(){
    var v=vals(); if(!v['主題']){say('請填主題','err');return;}
    var by=M.$('[data-by]').value, B=M.$('[data-y]'); B.disabled=true; var L=W.busy('儲存商品更新…');
    var name=(v['生效日']||v['收到日']||W.today()).replace(/-/g,'')+'_'+v['主題'];
    var job=Promise.resolve(fo);
    if(files.length||!fo){
      job=W.call('pufolder',{name:name,id:fo&&fo.name!==name?fo.id:''}).then(function(r){return r.folder;});
    }else if(fo&&fo.name!==name){job=W.call('pufolder',{name:name,id:fo.id}).then(function(r){return r.folder;});}
    job.then(function(f2){
      var ups=files.map(function(f){
        var ext=W.extOf(f.name);
        if(ext==='msg')return window.needMSG().then(function(){return f.arrayBuffer();}).then(function(buf){var m=W.parseMsg(buf);var eml=W.emlBuild({subj:m.subj,to:m.to,cc:m.cc,html:W.mailBody(m.html),imgs:m.imgs.map(function(x,i){return {cid:x.cid||('img'+i),mime:x.mime,name:x.name,b64:x.b64};})});
          return W.upload({kind:'pu',pu:f2.name,base:W.baseOf(f.name),b64:W.bufToB64(new TextEncoder().encode(eml).buffer),ext:'eml',mime:'message/rfc822'});});
        return W.upload({kind:'pu',pu:f2.name,base:W.baseOf(f.name),file:f});
      });
      return Promise.all(ups).then(function(){return f2;});
    }).then(function(f2){
      var after=Object.assign({},v); if(f2){after['雲端資料夾']=f2.url;after['資料夾資訊']=JSON.stringify(f2);}
      var before={}; if(!isNew)FIELDS.concat(['雲端資料夾','資料夾資訊']).forEach(function(k){before[k]=o[k]||'';});
      var aft={}; Object.keys(after).forEach(function(k){if(isNew||String(before[k]||'')!==String(after[k]||''))aft[k]=after[k];});
      return W.save('pu',isNew?'':o['更新ID'],before,aft,{by:by,isNew:isNew,label:v['主題']});
    }).then(function(r){
      if(!r||!r.ok){L.fail();B.disabled=false;return;}
      L.done('完成'); if(r.key)delete PUFILES[r.key]; W.toast(r.pend?'✓ 已存，標成「待確認」':'✓ 商品更新已存'+(files.length?'，'+files.length+' 個檔案已上傳':''));
      M.close('saved'); if(opt.after)opt.after(r);
    }).catch(function(e){L.fail();B.disabled=false;say('沒有存成功：'+esc(e.message),'err');});
  }
  M.$('[data-y]').onclick=save; M.$('[data-n]').onclick=function(){M.close('n');};
  var del=M.$('[data-del]'); if(del)del.onclick=function(){W.confirm('刪除這筆商品更新','確定刪除「'+esc(o['主題'])+'」？雲端資料夾和檔案不會刪。','刪除').then(function(y){
    if(!y)return; var bf={};FIELDS.forEach(function(k){bf[k]=o[k]||'';});
    W.save('pu',o['更新ID'],bf,{},{del:true,by:M.$('[data-by]').value,label:o['主題']}).then(function(r){if(r&&r.ok){M.forceClose=true;M.close('saved');if(opt.after)opt.after(r);}}).catch(function(e){alert(e.message);});
  });};
};

/* ================= 接管舊的入口 ================= */
/* 舊的「📚 範本庫」「＋ 新增範本」「✎ 編輯」改開新的資料庫／更新視窗 */
window.addEventListener('click',function(e){
  if(!W.editing()||!S.ready)return;
  var b=e.target.closest&&e.target.closest('[data-ta],#tplLibBtn,#v16OpenLib');
  if(!b)return;
  var a=b.dataset.ta;
  if(b.id==='tplLibBtn'||b.id==='v16OpenLib'||a==='lib'){e.preventDefault();e.stopPropagation();W.openDb('tpl');return;}
  if(a==='new'){e.preventDefault();e.stopPropagation();W.openTplDlg(b.dataset.cat||'',b.dataset.no||'',null);return;}
  if(a==='edit'){e.preventDefault();e.stopPropagation();var t=(APP.tpl||[]).filter(function(x){return x.key===b.dataset.tk;})[0];if(t){var l=(t.links||[])[0]||{cat:'',no:''};W.openTplDlg(l.cat,l.no==null?'':l.no,t);}return;}
},true);
/* 按鈕文字：範本庫 → 資料庫 */
function relabel(){
  if(!S.ready)return;
  W.$$('#tplLibBtn,#v16OpenLib,[data-ta="lib"]').forEach(function(b){
    if(!/範本庫/.test(b.textContent))return;
    var walk=document.createTreeWalker(b,NodeFilter.SHOW_TEXT),n; while((n=walk.nextNode()))n.nodeValue=n.nodeValue.replace(/範本庫/g,'資料庫');
  });
}
new MutationObserver(function(){relabel();pendChip();}).observe(document.documentElement,{childList:true,subtree:true});
relabel();
})();
