/* templates.js——範本：顯示、複製、下載 */
/* ================================================================
   v10 範本庫（2026-11-24 grill 共識）
   - Excel 新工作表〈範本庫〉存文字與路徑；Word／Excel 原檔放共用資料夾，這裡只存路徑＋一份含格式內容
   - 類型：Outlook信件／Word／Excel／提示詞／圖片（圖片只存路徑或網址，點了開啟，不放進 Excel）
   - 一個範本可掛多個步驟（類別#步驟號），一步也可有多個範本
   - 出現在：任務編輯視窗 SOP 旁「📎 範本」、工作流程顯示器卡片的 📎、匯出列「📚 範本庫」（可搜尋，釘選的排最上面一鍵複製）
   - 信件：主旨／收件人／副本／內文（含格式）各自複製，或下載 .eml 草稿（Outlook 開啟就是新信）
   - Word／Excel：攤開看、含格式複製、下載 Word(.doc)／Excel(.xls) 版本、複製原檔路徑
   v12（2026-12-05 grill 共識）：編輯視窗加顏色工具列
   - 📍 提醒標記：標出「每次要改」的地方，只在網頁裡看得到；複製、一鍵複製、下載 .eml／.doc／.xls 時自動拿掉
     信件／Word／Excel 存成 <mark data-rm="1">…</mark>；提示詞在 Excel 裡用 {{ }} 存（可直接在 Excel 打）
   - 字色（紅／藍／綠＋還原）、底色（黃／淺綠＋清除）：只給信件／Word／Excel，複製時保留
   - 提示詞只有 📍 兩個按鈕；圖片說明維持純文字
   ================================================================ */
(function(){
'use strict';
if(window.__V10TPL__)return; window.__V10TPL__=true;
var APP=window.APP, C=window.CAL, CORE=window.TPLCORE;
if(!APP||!C||!CORE)return;
var esc=C.esc||function(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');};
var TICON={'Outlook信件':'✉','Word':'📄','Excel':'📊','提示詞':'💬','圖片':'🖼'};
var RICH={'Outlook信件':1,'Word':1,'Excel':1};
var BOXOPEN=false;

/* ---------------- 樣式 ---------------- */

/* ---------------- 小工具 ---------------- */
function list(){return APP.tpl||[];}
function byKey(k){var a=list();for(var i=0;i<a.length;i++)if(a[i].key===k)return a[i];return null;}
function numOf(v){if(v===''||v==null)return null;var n=parseFloat(v);return isNaN(n)?null:n;}
function forStep(cat,no){
  no=numOf(no); if(!cat)return [];
  return sortT(list().filter(function(t){return (t.links||[]).some(function(l){return l.cat===cat&&(l.no==null||l.no===no);});}));
}
function sortT(a){return a.slice().sort(function(x,y){return String(x.name).localeCompare(String(y.name),'zh-Hant');});}   /* v16：釘選不再影響排序（Excel 釘選欄照舊保留） */
function isRich(t){return !!RICH[t.type];}
/* v12：📍 提醒標記。信件／Word／Excel 存 <mark data-rm="1">，提示詞存 {{ }}；複製、下載時一律拿掉 */
var RM_RE=/\{\{([^{}]+)\}\}/g;
function unwrapEl(el){var p=el.parentNode;if(!p)return;while(el.firstChild)p.insertBefore(el.firstChild,el);p.removeChild(el);}
function stripRm(h){
  h=String(h||''); if(h.indexOf('data-rm')<0)return h;
  var d=document.createElement('div'); d.innerHTML=h;
  [].slice.call(d.querySelectorAll('mark[data-rm]')).forEach(unwrapEl);
  return d.innerHTML;
}
function promptPlain(s){return String(s==null?'':s).replace(RM_RE,'$1');}
function promptView(s){return esc(s).replace(RM_RE,'<mark data-rm="1">$1</mark>');}
function htmlView(t){ /* 網頁裡看的版本：留著 📍 標記 */
  var h=String(t.html||''); if(!h)return '';
  if(isRich(t)&&/^\s*</.test(h))return sanitize(h).html;
  if(t.type==='提示詞')return promptView(h).replace(/\n/g,'<br>');
  return esc(h).replace(/\n/g,'<br>');
}
function htmlOf(t){ /* 複製／下載用：含格式，但拿掉 📍 標記（舊資料是純文字就轉成 HTML） */
  return stripRm(htmlView(t));
}
function textOf(t){
  if(isRich(t)&&/^\s*</.test(String(t.html||'')))return htmlToText(htmlOf(t));
  if(t.type==='提示詞')return promptPlain(t.html);
  return String(t.html||'');
}
function htmlToText(html){
  var d=document.createElement('div'); d.style.cssText='position:fixed;left:-9999px;top:0;white-space:normal;'; d.innerHTML=html;
  document.body.appendChild(d); var s=d.innerText; d.remove(); return s.replace(/\n{3,}/g,'\n\n').trim();
}
function fileHref(p){
  p=String(p||'').trim(); if(!p)return '';
  if(/^(https?|file):/i.test(p))return p;
  if(/^\\\\/.test(p))return 'file:'+encodeURI(p.replace(/\\/g,'/'));
  if(/^[A-Za-z]:[\\\/]/.test(p))return 'file:///'+encodeURI(p.replace(/\\/g,'/'));
  return '';
}
function safeName(s){return String(s||'範本').replace(/[\\\/:*?"<>|\r\n]+/g,'_').slice(0,80);}
function download(name,blob){var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove();},3000);}

/* ---------------- 清理貼上的 HTML（保留格式、去掉圖片與雜訊） ---------------- */
var OK_TAG={P:1,DIV:1,SPAN:1,BR:1,B:1,STRONG:1,I:1,EM:1,U:1,S:1,STRIKE:1,A:1,UL:1,OL:1,LI:1,TABLE:1,THEAD:1,TBODY:1,TFOOT:1,TR:1,TD:1,TH:1,CAPTION:1,
  COLGROUP:1,COL:1,H1:1,H2:1,H3:1,H4:1,H5:1,H6:1,FONT:1,HR:1,SUP:1,SUB:1,BLOCKQUOTE:1,PRE:1,CODE:1,CENTER:1};
var DROP_TAG={SCRIPT:1,STYLE:1,HEAD:1,TITLE:1,META:1,LINK:1,XML:1,OBJECT:1,EMBED:1,IFRAME:1,SVG:1,MATH:1,TEMPLATE:1,NOSCRIPT:1,BUTTON:1,INPUT:1,SELECT:1,TEXTAREA:1,FORM:1};
var OK_ATTR={colspan:1,rowspan:1,width:1,height:1,align:1,valign:1,bgcolor:1,color:1,face:1,size:1,border:1,cellpadding:1,cellspacing:1,span:1};
var OK_CSS=/^(color|background|background-color|font|font-weight|font-style|font-size|font-family|text-decoration|text-decoration-line|text-align|vertical-align|white-space|line-height|text-indent|width|min-width|height|border|border-(top|right|bottom|left)(-(width|style|color))?|border-(width|style|color|collapse)|padding(-(top|right|bottom|left))?|margin(-(top|right|bottom|left))?|list-style-type)$/i;
function parseCssRules(css){
  var rules=[]; css=String(css||'').replace(/<!--|-->/g,'').replace(/\/\*[\s\S]*?\*\//g,'');
  var re=/([^{}@]+)\{([^{}]*)\}/g, m;
  while((m=re.exec(css))){m[1].split(',').forEach(function(sel){sel=sel.trim();
    var mm=sel.match(/^([a-zA-Z0-9]*)(?:\.([\w\-]+))?$/); if(!mm||(!mm[1]&&!mm[2]))return;
    rules.push({tag:mm[1].toUpperCase(),cls:mm[2]||'',decl:m[2].trim(),spec:(mm[2]?10:0)+(mm[1]?1:0)});});}
  return rules.sort(function(a,b){return a.spec-b.spec;});
}
function cleanStyle(st){
  return String(st||'').split(';').map(function(d){var i=d.indexOf(':');if(i<0)return null;var k=d.slice(0,i).trim().toLowerCase(),v=d.slice(i+1).trim();
    if(!OK_CSS.test(k)||!v||/url\s*\(|expression|javascript:/i.test(v))return null;return k+':'+v;}).filter(Boolean).join(';');
}
function sanitize(html){
  var info={img:0,html:''};
  var doc=new DOMParser().parseFromString(String(html||''),'text/html');
  var rules=[]; [].slice.call(doc.querySelectorAll('style')).forEach(function(s){rules=rules.concat(parseCssRules(s.textContent));});
  rules.sort(function(a,b){return a.spec-b.spec;});
  function inl(el){ /* 把 <style> 的類別樣式（Excel、Outlook 常用）寫進行內 */
    if(!rules.length)return el.getAttribute('style')||'';
    var cls=(el.getAttribute('class')||'').split(/\s+/), tag=el.tagName, acc='';
    rules.forEach(function(r){ if((r.tag&&r.tag!==tag)||(r.cls&&cls.indexOf(r.cls)<0))return; acc+=r.decl+';'; });
    return acc+(el.getAttribute('style')||'');
  }
  function walk(src,dst){
    [].slice.call(src.childNodes).forEach(function(n){
      if(n.nodeType===3){dst.appendChild(document.createTextNode(n.nodeValue.replace(/\u200b/g,'')));return;}
      if(n.nodeType!==1)return;
      var tag=n.tagName.toUpperCase();
      if(tag==='IMG'){info.img++;return;}
      if(tag==='MARK'){ /* v12：只留我們自己的 📍 標記，其他 <mark> 拆掉；不重複包 */
        if(n.getAttribute('data-rm')!=null&&!(dst.closest&&dst.closest('mark'))){var mk=document.createElement('mark');mk.setAttribute('data-rm','1');walk(n,mk);dst.appendChild(mk);}
        else walk(n,dst);
        return;
      }
      if(DROP_TAG[tag])return;
      if(!OK_TAG[tag]||tag.indexOf(':')>=0){walk(n,dst);return;}
      var el=document.createElement(tag);
      [].slice.call(n.attributes).forEach(function(a){var k=a.name.toLowerCase();if(OK_ATTR[k])el.setAttribute(k,a.value);});
      if(tag==='A'){var h=n.getAttribute('href')||'';if(/^(https?:|mailto:|file:)/i.test(h))el.setAttribute('href',h);}
      var css=cleanStyle(inl(n)); if(css)el.setAttribute('style',css);
      walk(n,el); dst.appendChild(el);
    });
  }
  var box=document.createElement('div'); walk(doc.body||doc.documentElement,box);
  [].slice.call(box.querySelectorAll('span,font')).forEach(function(s){if(!s.attributes.length&&s.parentNode){while(s.firstChild)s.parentNode.insertBefore(s.firstChild,s);s.remove();}});
  [].slice.call(box.querySelectorAll('mark[data-rm]')).forEach(function(m){if(!m.textContent.replace(/[\s\u00a0]/g,''))unwrapEl(m);});
  info.html=box.innerHTML.replace(/\u00a0/g,'&nbsp;').trim();
  return info;
}

/* ---------------- 剪貼簿 ---------------- */
function copyPlain(txt){
  function fb(){var ta=document.createElement('textarea');ta.value=txt;ta.style.cssText='position:fixed;opacity:0;left:-9999px';document.body.appendChild(ta);ta.select();var ok=false;try{ok=document.execCommand('copy');}catch(e){}ta.remove();return ok;}
  try{if(navigator.clipboard&&navigator.clipboard.writeText)return navigator.clipboard.writeText(txt).then(function(){return true;},function(){return fb();});}catch(e){}
  return Promise.resolve(fb());
}
function copyRich(html,txt){
  function fb(){
    var d=document.createElement('div');d.contentEditable='true';d.style.cssText='position:fixed;left:-9999px;top:0;background:#fff;color:#000';d.innerHTML=html;document.body.appendChild(d);
    var r=document.createRange();r.selectNodeContents(d);var s=window.getSelection();s.removeAllRanges();s.addRange(r);var ok=false;try{ok=document.execCommand('copy');}catch(e){}s.removeAllRanges();d.remove();return ok;
  }
  try{
    if(navigator.clipboard&&navigator.clipboard.write&&window.ClipboardItem){
      return navigator.clipboard.write([new ClipboardItem({'text/html':new Blob([html],{type:'text/html'}),'text/plain':new Blob([txt],{type:'text/plain'})})]).then(function(){return true;},function(){return fb();});
    }
  }catch(e){}
  return Promise.resolve(fb());
}

/* ---------------- 下載 ---------------- */
function b64utf8(s){var b=new TextEncoder().encode(s),bin='';for(var i=0;i<b.length;i+=0x8000)bin+=String.fromCharCode.apply(null,b.subarray(i,i+0x8000));return btoa(bin);}
function encWord(s){return /^[\x20-\x7e]*$/.test(s)?s:'=?UTF-8?B?'+b64utf8(s)+'?=';}
function encAddr(list){
  return String(list||'').split(/[;,；，\n]+/).map(function(x){return x.trim();}).filter(Boolean).map(function(a){
    var m=a.match(/^(.*?)<([^>]+)>$/); if(m){var nm=m[1].trim().replace(/^"|"$/g,'');return (nm?encWord(nm)+' ':'')+'<'+m[2].trim()+'>';}
    return encWord(a);
  }).join(', ');
}
function emlOf(t){
  var body='<html><head><meta charset="utf-8"></head><body>'+htmlOf(t)+'</body></html>';
  var h=['X-Unsent: 1'];
  if(t.to)h.push('To: '+encAddr(t.to));
  if(t.cc)h.push('Cc: '+encAddr(t.cc));
  h.push('Subject: '+encWord(String(t.subj||'').trim()),'MIME-Version: 1.0','Content-Type: text/html; charset="utf-8"','Content-Transfer-Encoding: base64');
  return h.join('\r\n')+'\r\n\r\n'+b64utf8(body).replace(/.{76}/g,'$&\r\n')+'\r\n';
}
function officeHtml(t,kind){
  var ns=kind==='word'?'xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word"'
    :'xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"';
  var extra=kind==='word'?'<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View></w:WordDocument></xml><![endif]-->'
    :'<!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets><x:ExcelWorksheet><x:Name>'+esc(safeName(t.name).slice(0,31))+'</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook></xml><![endif]-->';
  return '\ufeff<html '+ns+' xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"><title>'+esc(t.name)+'</title>'+extra+'</head><body>'+htmlOf(t)+'</body></html>';
}

/* ---------------- 範本卡片 ---------------- */
var OPENED={};
function linkTxt(t){var a=t.links||[];return a.length?('掛在：'+a.map(function(l){return l.cat+(l.no!=null?' #'+l.no:'（整個類別）');}).join('、')):'沒有掛步驟';}
function btn(a,k,label,title){return '<button type="button" data-ta="'+a+'" data-tk="'+esc(k)+'"'+(title?' title="'+esc(title)+'"':'')+'>'+label+'</button>';}
function cardHTML(t){
  var k=t.key, ty=t.type, acts=[], open=!!OPENED[k];
  if(ty==='圖片'){
    acts.push(btn('img',k,'🖼 開啟圖片','用瀏覽器開啟這張圖片'));
    acts.push(btn('open',k,open?'收起預覽':'預覽'));
  }else acts.push(btn('open',k,open?'▴ 收起':'▾ 攤開內容'));
  if(ty==='Outlook信件'){
    if(String(t.subj||'').trim())acts.push(btn('subj',k,'複製主旨'));
    if(t.to)acts.push(btn('to',k,'複製收件人'));
    if(t.cc)acts.push(btn('cc',k,'複製副本'));
    acts.push(btn('body',k,'📋 複製內文（含格式）','貼到 Outlook 新信，粗體／顏色／表格都保留'));
    acts.push(btn('eml',k,'⬇ 下載草稿 .eml','雙擊開啟就是一封填好的新信'));
  }else if(ty==='Word'||ty==='Excel'){
    acts.push(btn('body',k,'📋 複製內容（含格式）'));
    acts.push(btn(ty==='Word'?'doc':'xls',k,'⬇ 下載 '+ty+' 版','格式大致保留，不是原檔'));
  }else if(ty!=='圖片'){
    acts.push(btn('text',k,'📋 複製'));
  }
  if(t.path&&ty!=='圖片'&&fileHref(t.path))acts.push(btn('img',k,'📂 開原檔','瀏覽器允許的話會直接開啟或下載原檔'));
  if(t.path)acts.push(btn('path',k,'📁 複製路徑','貼到檔案總管的網址列'));
  acts.push('<span class="ok" data-tok="'+esc(k)+'"></span><span class="sp"></span>');
  acts.push(btn('edit',k,'✎ 編輯'));
  var h='<div class="tplCard" data-card="'+esc(k)+'"><div class="hd"><span class="ty">'+(TICON[ty]||'•')+' '+esc(ty)+'</span><span class="nm">'+esc(t.name)+'</span>'
    +'<span class="ln">'+esc(linkTxt(t))+'</span></div><div class="act">'+acts.join('')+'</div>';
  if(open)h+='<div class="tplBody">'+bodyHTML(t)+'</div>';
  return h+'</div>';
}
function bodyHTML(t){
  var h='';
  if(t.type==='Outlook信件'){
    h+='<div class="tplMeta"><b>主旨</b>　'+esc(t.subj||'（空白）')+'<br><b>收件人</b>　'+esc(t.to||'（空白）')+(t.cc?'<br><b>副本</b>　'+esc(t.cc):'')+(t.path?'<br><b>附件</b>　'+esc(t.path):'')+'</div>';
  }else if(t.path){h+='<div class="tplMeta"><b>'+(t.type==='圖片'?'圖片位置':'原檔')+'</b>　'+esc(t.path)+'</div>';}
  if(t.note)h+='<div class="tplMeta"><b>備註</b>　'+esc(t.note)+'</div>';
  if(t.type==='圖片'){
    var u=fileHref(t.path);
    h+=u?'<div class="tplPrev"><img src="'+esc(u)+'" alt="" loading="lazy" onerror="this.outerHTML=\'<div class=tplImgErr>這裡預覽不了（瀏覽器不讓網頁讀這個位置）。請按「🖼 開啟圖片」或「📁 複製路徑」。</div>\'"></div>'
      :'<div class="tplImgErr">路徑看不懂，請按「✎ 編輯」改成 \\\\伺服器\\資料夾\\圖.png、Z:\\資料夾\\圖.png 或 https:// 網址。</div>';
    if(t.html)h+='<div class="tplPrev plain" style="margin-top:6px">'+esc(t.html)+'</div>';
    return h;
  }
  if(!t.html)return h+'<div class="tplImgErr">沒有內容。</div>';
  if(isRich(t))h+='<div class="tplPrev">'+htmlView(t)+'</div>';
  else if(t.type==='提示詞')h+='<div class="tplPrev plain">'+promptView(t.html)+'</div>';
  else h+='<div class="tplPrev plain">'+esc(t.html)+'</div>';
  return h;
}
function flash(k,msg,root){
  [].slice.call((root||document).querySelectorAll('[data-tok="'+(window.CSS&&CSS.escape?CSS.escape(k):k)+'"]')).forEach(function(el){el.textContent=msg;clearTimeout(el._t);el._t=setTimeout(function(){el.textContent='';},2600);});
}
function act(a,k,el){
  var t=byKey(k); if(!t)return;
  var root=el.closest('.v9-dlg')||el.closest('#dgTpl')||document;
  function ok(m){return function(r){flash(k,r===false?'✕ 複製失敗，請改用攤開後手動選取':m,root);};}
  if(a==='open'){OPENED[k]=!OPENED[k];rerenderOpen();return;}
  if(a==='subj')return copyPlain(String(t.subj||'').trim()).then(ok('✓ 已複製主旨'));
  if(a==='to')return copyPlain(t.to).then(ok('✓ 已複製收件人'));
  if(a==='cc')return copyPlain(t.cc).then(ok('✓ 已複製副本'));
  if(a==='path')return copyPlain(t.path).then(ok('✓ 已複製路徑，請貼到檔案總管'));
  if(a==='text')return copyPlain(textOf(t)).then(ok('✓ 已複製'));
  if(a==='body'){var h=htmlOf(t);return copyRich(h,textOf(t)).then(ok('✓ 已複製（含格式），直接貼上即可'));}
  if(a==='eml'){download(safeName(t.name)+'.eml',new Blob([emlOf(t)],{type:'message/rfc822'}));flash(k,'✓ 已下載，雙擊用 Outlook 開啟',root);return;}
  if(a==='doc'){download(safeName(t.name)+'.doc',new Blob([officeHtml(t,'word')],{type:'application/msword'}));flash(k,'✓ 已下載 Word 版',root);return;}
  if(a==='xls'){download(safeName(t.name)+'.xls',new Blob([officeHtml(t,'excel')],{type:'application/vnd.ms-excel'}));flash(k,'✓ 已下載；Excel 若提示格式不符，按「是」開啟',root);return;}
  if(a==='img'){var u=fileHref(t.path);if(!u){flash(k,'✕ 路徑看不懂，已改為複製路徑',root);return copyPlain(t.path);}
    var w=window.open(u,'_blank','noopener'); if(!w){copyPlain(t.path);flash(k,'瀏覽器擋住了，已複製路徑，請貼到檔案總管',root);} return;}
}

/* ---------------- 事件（全頁委派；工作流程卡片上的 📎 也在這裡接） ---------------- */
document.addEventListener('click',function(e){
  var chip=e.target.closest&&e.target.closest('[data-tplc]');
  if(chip){e.preventDefault();e.stopPropagation();var p=chip.dataset.tplc.split('\u0001');openStep(p[0],p[1]);return;}
  var b=e.target.closest&&e.target.closest('[data-ta]');
  if(b){e.preventDefault();e.stopPropagation();
    var a=b.dataset.ta;
    if(a==='boxToggle'){BOXOPEN=!BOXOPEN;rerenderOpen();return;}
    if(a==='new'||a==='lib'||a==='edit'){window.V19.toast('範本還在載入，請稍等一下再按');return;}
    if(a==='quick'){quick(b.dataset.tk,b);return;}
    act(a,b.dataset.tk,b);
  }
},true);
function quick(k,el){ /* 釘選列：一鍵做最常用的動作 */
  var t=byKey(k); if(!t)return;
  var a=t.type==='圖片'?'img':(!String(t.html||'').trim()&&t.path?'path':(isRich(t)?'body':'text'));
  act(a,k,el);
  var old=el.textContent; el.textContent='✓ '+(a==='img'?'已開啟':'已複製'); setTimeout(function(){el.textContent=old;},1500);
}

/* ---------------- 任務編輯視窗：SOP 旁的 📎 範本 ---------------- */
var BOX=null;
function renderInto(box,cat,no){
  BOX=box&&{box:box,cat:cat,no:no}; if(!box)return;
  if(!APP.src||!cat||no===''||no==null){box.style.display='none';box.innerHTML='';return;}
  var a=forStep(cat,no); box.style.display='';
  var h='<div class="tplHd">';
  if(a.length){
    h+='<button type="button" class="main" data-ta="boxToggle">📎 範本（'+a.length+'）'+(BOXOPEN?' ▴':' ▾')+'</button>';
    if(!BOXOPEN)h+='<span class="nm">'+a.map(function(t){return (TICON[t.type]||'')+' '+esc(t.name);}).join('　')+'</span>';
  }else h+='<span class="nm">📎 這一步還沒有範本</span>';
  h+='<span style="flex:1"></span><button type="button" data-ta="new" data-cat="'+esc(cat)+'" data-no="'+esc(no)+'">＋ 新增範本到這一步</button><button type="button" data-ta="lib">📚 範本庫</button></div>';
  if(a.length&&BOXOPEN)h+=a.map(cardHTML).join('');
  box.innerHTML=h;
}
function chip(cat,no){var n=forStep(cat,no).length;return n?' <button type="button" class="tplChip" data-tplc="'+esc(cat)+'\u0001'+esc(no)+'" title="這一步有 '+n+' 個範本，點開使用">📎'+n+'</button>':'';}

/* ---------------- 對話框 ---------------- */
var OPEN=[];   /* 目前開著的範本視窗：{back, render} */
function modal(html,wide){
  var back=document.createElement('div'); back.className='v9-back'; back.style.zIndex=80+OPEN.length;
  back.innerHTML='<div class="v9-dlg'+(wide?' wide':'')+'" role="dialog" aria-modal="true">'+html+'</div>';
  document.body.appendChild(back);
  var prev=document.activeElement, rec={back:back,render:null};
  back.close=function(){ if(back.parentNode)back.parentNode.removeChild(back); OPEN=OPEN.filter(function(x){return x!==rec;}); try{if(prev&&prev.focus)prev.focus();}catch(e){} };
  back.addEventListener('keydown',function(e){if(e.key==='Escape'&&!back._noEsc){e.stopPropagation();back.close();}});
  back.addEventListener('mousedown',function(e){if(e.target===back&&!back._noEsc)back.close();});
  OPEN.push(rec); back._rec=rec;
  return back;
}
function rerenderOpen(){
  OPEN.forEach(function(r){try{if(r.render)r.render();}catch(e){console.error(e);}});
  if(BOX&&BOX.box&&document.body.contains(BOX.box))renderInto(BOX.box,BOX.cat,BOX.no);
  try{if(window.V18TPLREFRESH)window.V18TPLREFRESH();}catch(e){console.error(e);}
}

/* 某一步的範本（從流程卡 📎 點開） */
function openStep(cat,no){
  var back=modal('<div class="v9-h">📎 '+esc(cat)+(no!==''&&no!=null?' 第 '+esc(no)+' 步':'')+' 的範本</div><div class="v9-b" id="tplStepBox"></div>'
    +'<div class="v9-f"><button type="button" data-ta="new" data-cat="'+esc(cat)+'" data-no="'+esc(no)+'">＋ 新增範本到這一步</button><button type="button" data-ta="lib">📚 範本庫</button><span class="sp"></span><button type="button" data-x="1">關閉</button></div>',true);
  back.querySelector('[data-x]').onclick=function(){back.close();};
  back._rec.render=function(){var a=forStep(cat,no);back.querySelector('#tplStepBox').innerHTML=a.length?a.map(cardHTML).join(''):'<div class="tplEmpty">這一步目前沒有範本。</div>';};
  back._rec.render();
}

function tidy(b){
  [].slice.call(b.querySelectorAll('mark[data-rm] mark[data-rm]')).forEach(unwrapEl);   /* 標記裡不再包標記 */
  [].slice.call(b.querySelectorAll('mark[data-rm]')).forEach(function(m){ /* 相鄰的標記合成一個 */
    var nx=m.nextSibling; while(nx&&nx.nodeType===1&&nx.tagName==='MARK'&&nx.hasAttribute('data-rm')){while(nx.firstChild)m.appendChild(nx.firstChild);var z=nx.nextSibling;nx.parentNode.removeChild(nx);nx=z;}
  });
  [].slice.call(b.querySelectorAll('span,font')).forEach(function(el){if(!el.attributes.length)unwrapEl(el);});
}

/* ---------------- 匯出列按鈕 ---------------- */
function updBtn(){
  var bar=document.getElementById('expBar'); if(!bar)return;
  var b=document.getElementById('tplLibBtn');
  if(!b){b=document.createElement('button');b.id='tplLibBtn';b.type='button';
    var after=document.getElementById('v9AiBtn'); bar.insertBefore(b,after?after.nextSibling:bar.firstChild);}
  b.innerHTML='📚 範本庫<span class="n">'+(APP.src?list().length:'')+'</span>';
  b.disabled=!APP.src;
}
var _sd=window.setData;
window.setData=function(){var r=_sd.apply(null,arguments);try{OPENED={};updBtn();}catch(e){console.error(e);}return r;};
try{setData=window.setData;}catch(e){}
updBtn();

window.TPLLIB={chip:chip, forStep:forStep, bodyHTML:bodyHTML, TICON:TICON};
window.__TPL_TEST__={sanitize:sanitize, htmlOf:htmlOf, textOf:textOf, act:act, quick:quick};
})();
