/* data.js——資料核心：讀試算表、狀態計算、專案總覽、編輯視窗、儲存到試算表 */
/* ================================================================
   資料核心＋儀表板＋匯出（修復版，依 2026-09-16 grill 共識重寫）
   - 單一來源：載入新檔＝整個取代
   - 欄位一律用表頭名稱找，列數讀到最後一筆；不讀 Excel 存檔裡的舊計算值，全部自己算（規則對齊 Excel 公式）
   - 假日只讀〈假日表〉，週六日固定放假
   - 匯出：重讀最新 Excel → 用載入時的內容找列 → 只寫有動的格子 → 新增放第一個空白列 → 有衝突就停
   - 匯出成功：下載新檔、寫入〈設定〉最後匯出時間、HTML 清空
   ================================================================ */
(function(){
'use strict';
if(window.__DASH_INIT__)return; window.__DASH_INIT__=true;

/* ---------------- 日期與工作天 ---------------- */
function p2(n){return (n<10?'0':'')+n;}
function ymdOf(d){return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate());}
function today(){return ymdOf(new Date());}
function dnum(s){return Date.parse(s+'T00:00:00');}
function addD(s,n){var m=s.split('-');return ymdOf(new Date(+m[0],+m[1]-1,+m[2]+n));}
function dateYMD(y,m,d){return ymdOf(new Date(y,m-1,d));}            /* 與 Excel DATE() 一樣會自動進位 */
function isoWd(s){var w=new Date(dnum(s)).getDay();return w===0?7:w;} /* 1＝週一 … 7＝週日（WEEKDAY(,2)） */
function fromSerial(n){var d=new Date(Date.UTC(1899,11,30)+Math.round(n)*86400000);return d.getUTCFullYear()+'-'+p2(d.getUTCMonth()+1)+'-'+p2(d.getUTCDate());}
var HOL={};
function holName(s){return HOL[s]||null;}
function isOff(s){return isoWd(s)>=6||!!HOL[s];}
function wdAdd(s,n){var r=s,k=0,g=0,step=n<0?-1:1;n=Math.abs(n);while(k<n&&g++<5000){r=addD(r,step);if(!isOff(r))k++;}return r;}
function firstWorkOnOrAfter(s){var g=0;while(isOff(s)&&g++<400)s=addD(s,1);return s;}
function wdCount(a,b){if(dnum(b)<dnum(a))return 0;var n=0,c=a,g=0;while(dnum(c)<=dnum(b)&&g++<5000){if(!isOff(c))n++;c=addD(c,1);}return n;}
function nthWorkday(y,m,n){return wdAdd(dateYMD(y,m,0),n);}          /* WORKDAY(DATE(y,m,1)-1,n,假日表) */
function offReason(s){if(!s)return null;if(HOL[s])return '國定假日：'+HOL[s];if(isoWd(s)>=6)return '週末';return null;}

/* ---------------- 小工具 ---------------- */
function esc2(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
function nz(v){return v==null?'':String(v);}
function normH(x){return String(x==null?'':x).replace(/[\s\u3000]/g,'');}
function numOf(v){if(v===''||v==null)return null;if(typeof v==='number')return isFinite(v)?v:null;var x=parseFloat(String(v).replace(/[%,\s]/g,''));return isNaN(x)?null:x;}
function colLetter(i){var s='';i++;while(i){var r=(i-1)%26;s=String.fromCharCode(65+r)+s;i=Math.floor((i-1)/26);}return s;}
function uniq(a){var o=[];a.forEach(function(v){if(v&&o.indexOf(v)<0)o.push(v);});return o.sort(function(x,y){return String(x).localeCompare(String(y),'zh-Hant');});}

/* 嚴格日期解析：數字＝Excel 日期序號；文字只收 yyyy/m/d、yyyy-m-d，且要是真的存在的日期 */
function parseDateCell(v){
  if(v===''||v==null)return {v:null,bad:null};
  if(typeof v==='number'){ if(v>20000&&v<80000)return {v:fromSerial(v),bad:null}; return {v:null,bad:String(v)}; }
  if(v instanceof Date){ if(isNaN(v.getTime()))return {v:null,bad:String(v)}; return {v:ymdOf(v),bad:null}; }
  var s=String(v).trim(); if(!s)return {v:null,bad:null};
  var m=s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  if(m){var y=+m[1],mo=+m[2],d=+m[3];var dt=new Date(y,mo-1,d);if(dt.getFullYear()===y&&dt.getMonth()===mo-1&&dt.getDate()===d)return {v:ymdOf(dt),bad:null};}
  return {v:null,bad:s};
}

/* ---------------- 讀活頁簿 ---------------- */
function sheetByName(wb,want){
  for(var i=0;i<wb.SheetNames.length;i++) if(normH(wb.SheetNames[i])===normH(want)) return wb.SheetNames[i];
  for(var j=0;j<wb.SheetNames.length;j++) if(wb.SheetNames[j].indexOf(want)>=0) return wb.SheetNames[j];
  return null;
}
function sheetGrid(wb,want){
  var sn=sheetByName(wb,want); if(!sn)return null;
  var ws=wb.Sheets[sn]; if(ws.rows)return {name:sn,rows:ws.rows,r0:0,c0:0}; if(!ws['!ref'])return {name:sn,rows:[],r0:0,c0:0};
  var rg=XLSX.utils.decode_range(ws['!ref']);
  var rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:'',blankrows:true});
  return {name:sn,rows:rows,r0:rg.s.r,c0:rg.s.c};
}
function findHeader(G,mustHave){
  for(var i=0;i<Math.min(G.rows.length,15);i++){
    var r=(G.rows[i]||[]).map(normH);
    if(mustHave.every(function(k){return r.indexOf(normH(k))>=0;}))return i;
  }
  return -1;
}
function mapCols(H,spec){
  var out={}, hn=H.map(normH);
  Object.keys(spec).forEach(function(k){
    out[k]=-1;
    for(var a=0;a<spec[k].length;a++){var idx=hn.indexOf(normH(spec[k][a]));if(idx>=0){out[k]=idx;break;}}
  });
  return out;
}

var MAIN_SPEC={cat:['類別'],p:['專案'],stp:['循環步驟'],stpN:['循環步驟名稱'],nf:['子任務名稱'],o:['負責人'],
  s:['開始日'],e:['預計完成日'],g:['進度%','進度'],hrs:['預估工時'],pa:['暫停'],blk:['卡關對象'],
  wr:['工作回報／時間標註','工作回報/時間標註','工作回報'],rm:['備註'],fin:['完成日'],fk:['流程鍵']};
var INPUT_KEYS=['cat','p','stp','nf','o','s','e','g','hrs','pa','blk','wr','rm','fin','fk'];   /* v9：fk＝流程鍵（規則名|本期基準日），專案名稱可自由改 */
var DATE_KEYS={s:1,e:1,fin:1}, NUM_KEYS={stp:1,g:1,hrs:1};
var KNOWN_TRIG=['單日到期','日期起跑循環','事件起跑循環','整月循環'];
var KNOWN_TYPE=['每週','每月','每月第N工作天','每季','遇到才開始'];
var KNOWN_KIND=['執行','選配','他人','等待'];
var CLOSE_STEP=99;

/* 單一儲存格 → 比對用的標準字串（載入快照、衝突檢查、驗證都用這一套） */
function normVal(k,raw){
  if(raw===''||raw==null)return '';
  if(DATE_KEYS[k]){var d=parseDateCell(raw);return d.v?d.v:('BAD:'+d.bad);}
  if(NUM_KEYS[k]){var n=numOf(raw);return n==null?('TXT:'+String(raw).trim()):String(n);}
  return String(raw).replace(/\r\n/g,'\n').trim();
}
function normTaskVal(t,k){
  var v=t[k];
  if(DATE_KEYS[k]){ if(t[k+'Bad'])return 'BAD:'+t[k+'Bad']; if(t[k+'Fill'])return ''; return v||''; }
  if(NUM_KEYS[k]&&t[k+'Txt'])return 'TXT:'+t[k+'Txt'];
  if(k==='g'){ if(t.gBlank)return ''; return String(+v||0); }
  if(NUM_KEYS[k]){ return v==null||v===''?'':String(v); }
  return String(v==null?'':v).replace(/\r\n/g,'\n').trim();
}

function parseMainGrid(G,warn){
  var hi=findHeader(G,['專案','子任務名稱']);
  if(hi<0)throw new Error('〈任務主表〉找不到表頭（需要「專案」「子任務名稱」兩欄）。');
  var C=mapCols(G.rows[hi],MAIN_SPEC);
  ['cat','stp','o','s','e','g','pa'].forEach(function(k){ if(C[k]<0)warn.push('〈任務主表〉沒有「'+MAIN_SPEC[k][0]+'」欄，相關功能會停用。'); });
  var tasks=[], allRows=[];
  for(var i=hi+1;i<G.rows.length;i++){
    var r=G.rows[i]||[], excelRow=G.r0+i+1, raw={};
    INPUT_KEYS.forEach(function(k){raw[k]=C[k]>=0?r[C[k]]:'';});
    var load={}; INPUT_KEYS.forEach(function(k){load[k]=normVal(k,raw[k]);});
    var empty=INPUT_KEYS.every(function(k){return load[k]==='';});
    allRows.push({row:excelRow,load:load,empty:empty,cells:r});
    var name=nz(raw.nf).trim(); if(!name)continue;
    var sd=parseDateCell(raw.s), ed=parseDateCell(raw.e), fd=parseDateCell(raw.fin);
    if(sd.bad)warn.push('〈任務主表〉第 '+excelRow+' 列「開始日」不是有效日期：'+sd.bad);
    if(ed.bad)warn.push('〈任務主表〉第 '+excelRow+' 列「預計完成日」不是有效日期：'+ed.bad);
    if(fd.bad)warn.push('〈任務主表〉第 '+excelRow+' 列「完成日」不是有效日期：'+fd.bad);
    var s=sd.v, e=ed.v, sFill=false, eFill=false, nd=(!s&&!e); if(!nd){if(!s){s=e;sFill=true;} if(!e){e=s;eFill=true;}}
    var gRaw=numOf(raw.g), gBlank=(raw.g===''||raw.g==null), g=gRaw==null?0:gRaw;
    var stp=numOf(raw.stp), txt={};
    ['stp','g','hrs'].forEach(function(k){ if(raw[k]!==''&&raw[k]!=null&&numOf(raw[k])==null){ txt[k]=String(raw[k]).trim();
      warn.push('〈任務主表〉第 '+excelRow+' 列「'+MAIN_SPEC[k][0]+'」應該是數字，現在是「'+txt[k]+'」。'); } });
    tasks.push({_row:excelRow,_load:load,cat:nz(raw.cat).trim(),p:nz(raw.p).trim(),stp:stp,nf:name,n:name.split('\n')[0].slice(0,60),
      o:nz(raw.o).trim(),s:nd?null:s,e:nd?null:e,sBad:sd.bad,eBad:ed.bad,sFill:sFill,eFill:eFill,nd:nd,g:g,gBlank:gBlank,stpTxt:txt.stp||null,gTxt:txt.g||null,hrsTxt:txt.hrs||null,
      hrs:numOf(raw.hrs),pa:nz(raw.pa).trim(),blk:nz(raw.blk).trim(),wr:nz(raw.wr),rm:nz(raw.rm),fin:fd.v,finBad:fd.bad,fk:nz(raw.fk).trim(),st:''});
  }
  return {name:G.name,hdrIdx:hi,hdrRow:G.r0+hi+1,colIdx:C,c0:G.c0,tasks:tasks,rows:allRows};
}

function parseSteps(G,warn){
  if(!G){warn.push('找不到〈循環步驟表〉，流程卡與推測會停用。');return [];}
  var hi=findHeader(G,['類別','步驟號']); if(hi<0){warn.push('〈循環步驟表〉找不到表頭（類別／步驟號）。');return [];}
  var C=mapCols(G.rows[hi],{cat:['類別'],no:['步驟號'],nm:['步驟名稱'],hrs:['預估工時'],wait:['等待天數'],kind:['節點類型'],sop:['SOP'],url:['網址・路徑'],step:['步驟'],prm:['提示詞／指令'],hand:['交棒'],ref:['參考'],wt:['週期類型'],wd:['週幾/每月幾號'],exec:['執行者'],scope:['協作範圍'],not:['不套用的專案']});/*v21*/
  var out=[];
  for(var i=hi+1;i<G.rows.length;i++){
    var r=G.rows[i]||[]; var cat=C.cat>=0?nz(r[C.cat]).trim():''; var no=C.no>=0?numOf(r[C.no]):null;
    if(!cat||no==null)continue;
    var kind=C.kind>=0?nz(r[C.kind]).trim():''; 
    if(kind&&KNOWN_KIND.indexOf(kind)<0){warn.push('〈循環步驟表〉「'+cat+'」第 '+no+' 步的節點類型「'+kind+'」系統不認得，先當成「執行」。');kind='執行';}
    out.push({cat:cat,no:no,name:C.nm>=0?nz(r[C.nm]).trim():'',hrs:C.hrs>=0?numOf(r[C.hrs]):null,wait:C.wait>=0?numOf(r[C.wait]):null,kind:kind||'執行',sop:C.sop>=0?nz(r[C.sop]).replace(/\r\n?/g,'\n').replace(/^\s+|\s+$/g,''):''});
    (function(o){var tx=function(k){return C[k]>=0?nz(r[C[k]]).replace(/\r\n?/g,'\n').replace(/^\s+|\s+$/g,''):'';};o.url=C.url>=0?tx('url'):o.sop;o.step=tx('step');o.prm=tx('prm');o.hand=tx('hand');o.ref=tx('ref');if(C.sop<0)o.sop=o.url||o.step||o.prm||o.ref||'';o.wt=tx('wt');o.wd=tx('wd').split(/[^\d]+/).filter(Boolean).map(Number);o.wdTxt=tx('wd');o.exec=tx('exec');o.scope=tx('scope');o.not=tx('not').split('；').filter(Boolean);})(out[out.length-1]);/*v21*/
  }
  return out;
}

function parseSettings(G){
  var o={own:[],cat:[],g:[],trig:[],exportedAt:'',exportCell:null};
  if(!G)return o;
  for(var i=0;i<Math.min(G.rows.length,15);i++){
    var r=G.rows[i]||[];
    for(var c=0;c<r.length;c++){
      var h=normH(r[c]);
      var key={'負責人':'own','類別':'cat','進度%選項':'g','觸發型態':'trig'}[h];
      if(key){ for(var j=i+1;j<G.rows.length;j++){var v=nz((G.rows[j]||[])[c]).trim(); if(v!=='')o[key].push(v);} }
      if(h==='最後匯出時間'){ o.exportedAt=nz((G.rows[i+1]||[])[c]).trim(); o.exportCell={row:G.r0+i+2,col:colLetter(G.c0+c)}; }
    }
  }
  return o;
}

function parseHolidays(G,warn){
  var map={};
  if(!G){warn.push('活頁簿裡沒有〈假日表〉：工作天只排除週六日。');return map;}
  var hi=findHeader(G,['日期']); if(hi<0){warn.push('〈假日表〉找不到「日期」表頭：工作天只排除週六日。');return map;}
  var C=mapCols(G.rows[hi],{d:['日期'],n:['名稱','假日名稱','說明']});
  for(var i=hi+1;i<G.rows.length;i++){
    var r=G.rows[i]||[]; var raw=r[C.d]; if(raw===''||raw==null)continue;
    var d=parseDateCell(raw); if(!d.v){warn.push('〈假日表〉第 '+(G.r0+i+1)+' 列日期看不懂：'+d.bad);continue;}
    map[d.v]=(C.n>=0?nz(r[C.n]).trim():'')||'假日';
  }
  return map;
}

function parseRules(G,steps,opts,warn){
  if(!G)return [];
  var hi=findHeader(G,['任務名稱']); if(hi<0){warn.push('〈週期任務〉找不到「任務名稱」表頭。');return [];}
  var C=mapCols(G.rows[hi],{n:['任務名稱'],trig:['觸發型態'],type:['週期類型'],d:['週幾/每月幾號','週幾／每月幾號','週幾'],
    rm:['備註'],cat:['對應類別'],rng:['展開步驟範圍'],bundle:['每月合併'],from:['起用日']});
  var trigList=opts.trig.length?opts.trig:KNOWN_TRIG;
  var out=[];
  for(var i=hi+1;i<G.rows.length;i++){
    var r=G.rows[i]||[], row=G.r0+i+1; var nm=C.n>=0?nz(r[C.n]).trim():''; if(!nm)continue;
    var x={_row:row,name:nm,trig:C.trig>=0?nz(r[C.trig]).trim():'',type:C.type>=0?nz(r[C.type]).trim():'',
      day:C.d>=0?numOf(r[C.d]):null,rm:C.rm>=0?nz(r[C.rm]):'',cat:C.cat>=0?nz(r[C.cat]).trim():'',rng:C.rng>=0?nz(r[C.rng]).trim():'',bundle:C.bundle>=0&&/^(是|y|yes|true|1|✓|v)$/i.test(nz(r[C.bundle]).trim()),ok:true};
    var where='〈週期任務〉第 '+row+' 列「'+nm+'」';
    if(KNOWN_TRIG.indexOf(x.trig)<0||trigList.indexOf(x.trig)<0){warn.push(where+'的觸發型態「'+(x.trig||'空白')+'」系統不認得，這條先不顯示。');x.ok=false;}
    if(KNOWN_TYPE.indexOf(x.type)<0){warn.push(where+'的週期類型「'+(x.type||'空白')+'」系統不認得，這條先不顯示。');x.ok=false;}
    x.month=x.trig==='整月循環'; if(x.month)x.bundle=true;                  /* 整月循環：一次把整個月排進「YYYYMM類別」 */
    x.from=C.from>=0&&r[C.from]!==''&&r[C.from]!=null?(parseDateCell(r[C.from]).v||''):'';     /* 起用日以前的期數不提醒 */
    x.manual=(x.trig==='事件起跑循環'||x.type==='遇到才開始');
    if(x.ok&&!x.manual){
      var lim={'每週':[1,7],'每月':[1,31],'每月第N工作天':[1,23],'每季':[1,31]}[x.type];
      if(x.day==null||x.day!==Math.floor(x.day)||x.day<lim[0]||x.day>lim[1]){
        warn.push(where+'的「週幾/每月幾號」＝'+(x.day==null?'空白':x.day)+'，'+x.type+'只能填 '+lim[0]+'～'+lim[1]+'，這條先不顯示。');x.ok=false;}
    }
    var sm=steps.filter(function(s){return s.cat===x.cat;}).sort(function(a,b){return a.no-b.no;});
    if(x.ok&&!sm.length){warn.push(where+'的對應類別「'+(x.cat||'空白')+'」在〈循環步驟表〉沒有步驟，這條先不顯示。');x.ok=false;}
    if(x.ok){
      var m=x.rng.match(/^(\d+)\s*-\s*(\d+)$/);
      if(x.rng&&!m){warn.push(where+'的展開步驟範圍「'+x.rng+'」看不懂（格式：起-迄，例如 1-4）。');x.ok=false;}
      else if(m){x.a=+m[1];x.b=+m[2]; if(!sm.some(function(s){return s.no>=x.a&&s.no<=x.b;})){warn.push(where+'的展開步驟範圍「'+x.rng+'」對不到〈循環步驟表〉的步驟。');x.ok=false;}}
      else {x.a=sm[0].no;x.b=sm[sm.length-1].no;}
    }
    out.push(x);
  }
  return out;
}

/* v10：〈範本庫〉——信件／Word／Excel／提示詞／圖片範本 */
var TPL_KEYS=['id','name','type','links','subj','to','cc','html','path','pin','note','upd'];
var TPL_HDR=['範本ID','範本名稱','類型','掛載步驟','主旨','收件人','副本','內容','原檔路徑／連結','釘選','備註','最後更新'];
var TPL_SPEC={id:['範本ID'],name:['範本名稱'],type:['類型'],links:['掛載步驟'],subj:['主旨'],to:['收件人'],cc:['副本'],
  html:['內容','內容（含格式）'],path:['原檔路徑／連結','原檔路徑/連結','原檔路徑','連結'],pin:['釘選'],note:['備註'],upd:['最後更新']};
function tplParseLinks(v){
  return String(v==null?'':v).split(/[；;\n\r]+/).map(function(x){return x.trim();}).filter(Boolean).map(function(x){
    var i=x.lastIndexOf('#'); if(i<0)return {cat:x,no:null};
    var no=numOf(x.slice(i+1)); return {cat:x.slice(0,i).trim(),no:no};
  }).filter(function(l){return l.cat;});
}
function tplLinksText(a){return (a||[]).map(function(l){return l.cat+(l.no!=null?'#'+l.no:'');}).join('；');}
function tplCell(t,k){
  if(k==='links')return tplLinksText(t.links);
  if(k==='pin')return t.pin?'Y':'';
  var v=t[k]; return v==null?'':String(v);
}
function tplRow(t){return TPL_KEYS.map(function(k){return tplCell(t,k);});}
function tplSig(t){return JSON.stringify(tplRow(t));}
function parseTpls(G,warn){
  var out={exists:!!G,bad:false,name:G?G.name:null,hdrRow:null,colIdx:null,c0:0,items:[]};
  if(!G)return out;
  var hi=findHeader(G,['範本ID','範本名稱']);
  if(hi<0){warn.push('〈範本庫〉找不到表頭（需要「範本ID」「範本名稱」），範本功能先停用。');out.bad=true;return out;}
  var Cc=mapCols(G.rows[hi],TPL_SPEC); out.hdrRow=G.r0+hi+1; out.colIdx=Cc; out.c0=G.c0;
  for(var i=hi+1;i<G.rows.length;i++){
    var r=G.rows[i]||[], row=G.r0+i+1, o={};
    TPL_KEYS.forEach(function(k){var v=Cc[k]>=0?r[Cc[k]]:'';o[k]=(v==null?'':String(v));});
    if(!o.id.trim()&&!o.name.trim())continue;
    var t={_row:row,id:o.id.trim(),name:o.name.trim(),type:o.type.trim()||'提示詞',links:tplParseLinks(o.links),subj:o.subj,to:o.to.trim(),cc:o.cc.trim(),
      html:o.html.replace(/\r\n?/g,'\n'),path:o.path.trim(),pin:/^(y|yes|是|v|✓|✔|1|true|釘選)$/i.test(o.pin.trim()),note:o.note,upd:o.upd.trim()};
    t.key=t.id||('row'+row);
    out.items.push(t);
  }
  return out;
}

function parseAll(wb){
  var warn=[];
  var G=sheetGrid(wb,'任務主表'); if(!G)throw new Error('找不到〈任務主表〉工作表。');
  var main=parseMainGrid(G,warn);
  var opts=parseSettings(sheetGrid(wb,'設定'));
  var steps=parseSteps(sheetGrid(wb,'循環步驟表'),warn), gOff=sheetGrid(wb,'停用步驟'), stepsOff=gOff?parseSteps(gOff,[]):[];
  var hol=parseHolidays(sheetGrid(wb,'假日表'),warn);
  var rules=parseRules(sheetGrid(wb,'週期任務'),steps,opts,warn);
  var tpl=parseTpls(sheetGrid(wb,'範本庫'),warn);
  return {main:main,opts:opts,steps:steps,stepsOff:stepsOff,hol:hol,rules:rules,tpl:tpl,warn:warn};
}

/* ---------------- 全域狀態 ---------------- */
var APP={src:null,parsed:null,rules:[],steps:[],opts:{own:[],cat:[],g:[],trig:[]},warn:[],deleted:[],tpl:[]};
function tplCopy(t){var o={};Object.keys(t).forEach(function(k){o[k]=k==='links'?(t.links||[]).map(function(l){return {cat:l.cat,no:l.no};}):t[k];});return o;}
/* 範本的變更數：新增／修改／刪除（和載入時的 Excel 比） */
window.TPLCORE={keys:TPL_KEYS, hdr:TPL_HDR, sig:tplSig, row:tplRow, linksText:tplLinksText, copy:tplCopy};
window.APP=APP;

/* ---------------- 計算（對齊 Excel 公式） ---------------- */
function stepName(t){
  if(!t.cat||t.stp==null)return '';
  for(var i=0;i<APP.steps.length;i++){var s=APP.steps[i];if(s.cat===t.cat&&s.no===t.stp)return s.name;}
  var off=(APP.stepsOff||[]).filter(function(s){return s.cat===t.cat&&s.no===t.stp;})[0]; if(off)return off.name;
  return t.stp===CLOSE_STEP?'（提前結案）':'⚠步驟號不存在';
}
/* 任務主表 M 欄：暫停 → 已完成 → 卡關對象 → 進度0且同類別同專案前面步驟未完成 → 逾期 → 進行中 → 未開始 */
function statusOf(t,all){
  if(!t.nf)return '';
  if(t.pa==='是')return '暫停';
  var g=+t.g||0;
  if(g>=100)return '已完成';
  if(t.blk)return '等待中';
  if(g===0&&t.stp!=null){
    for(var i=0;i<all.length;i++){var x=all[i];
      if(x!==t&&x.cat===t.cat&&x.p===t.p&&(x.fk||'')===(t.fk||'')&&x.stp!=null&&x.stp<t.stp&&!x.gBlank&&(+x.g||0)<100)return '等待中';}
  }
  if(g<100&&t.e&&dnum(today())>dnum(t.e))return '逾期';
  if(g>0)return '進行中';
  return '未開始';
}
function recompute(){
  var all=FULL.t||[];
  all.forEach(function(t){
    t.stpN=stepName(t);
    t.st=statusOf(t,all);
    t.finCalc=(+t.g||0)>=100?(t.fin||t.e||null):null;          /* 完成日(計) */
    t.rem=(t.e&&(+t.g||0)<100)?Math.round((dnum(t.e)-dnum(today()))/86400000):null;
  });
}

/* 週期規則：本期基準日（Excel F 欄；固定日期不因假日挪動，每月第N工作天跳過假日表） */
function ruleBase(r,ref){
  if(!r||!r.ok||r.manual)return null;
  var y=+ref.slice(0,4), m=+ref.slice(5,7);
  if(r.type==='每週')return addD(ref,-(isoWd(ref)-r.day));
  if(r.type==='每月')return dateYMD(y,m,r.day);
  if(r.type==='每月第N工作天')return nthWorkday(y,m,r.day);
  if(r.type==='每季')return dateYMD(y,(Math.ceil(m/3)-1)*3+1,r.day);
  return null;
}
/* 期間內每一期的基準日 */
function rulePeriods(r,from,to){
  var out=[]; if(!r||!r.ok||r.manual)return out;
  var seen={};
  function add(b){if(b&&!seen[b]&&dnum(b)>=dnum(from)&&dnum(b)<=dnum(to)){seen[b]=1;out.push(b);}}
  if(r.type==='每週'){ var c=addD(from,-7); while(dnum(c)<=dnum(to)+7*86400000){add(ruleBase(r,c));c=addD(c,7);} }
  else{
    var y=+from.slice(0,4), m=+from.slice(5,7)-1; if(m<1){m=12;y--;}
    for(var k=0;k<40;k++){ var ref=y+'-'+p2(m)+'-01'; if(dnum(ref)>dnum(to)+40*86400000)break; add(ruleBase(r,ref)); m++; if(m>12){m=1;y++;} }
  }
  return out.sort();
}
function projOf(r,base){return r.name+'（'+base+'）';}
/* v9：流程鍵＝「規則名|本期基準日」；有流程鍵就以流程鍵為準，沒有才用舊的「規則名（日期）」名稱比對 */
function fkOf(r,base){return r.name+'|'+base;}
function parseFk(fk){var m=String(fk||'').match(/^(.*)\|(\d{4}-\d{2}-\d{2})(·\d+)?$/);return m?{name:m[1],date:m[2]}:null;}
function ruleLanded(r,base){
  if(r.from&&base<r.from)return true;
  if(r.month)return (FULL.t||[]).some(function(t){var f=t.cat===r.cat&&parseFk(t.fk);return !!f&&f.name===r.name&&f.date===base;});
  var p=projOf(r,base),k=fkOf(r,base);return (FULL.t||[]).some(function(t){return t.cat===r.cat&&(t.fk?t.fk===k:t.p===p);});}
/* 專案名稱是不是某條週期／事件規則的一期：取名稱最長的那條 */
function ruleOfProject(cat,p){
  var best=null, all=FULL.t||[];
  for(var i=0;i<all.length;i++){var t=all[i]; if(t.cat!==cat||t.p!==p||!t.fk)continue;
    var f=parseFk(t.fk); if(!f)continue;
    var hit=APP.rules.filter(function(r){return r.ok&&r.cat===cat&&r.name===f.name;})[0];
    if(hit)return {r:hit,date:f.date};
  }
  if(all.some(function(t){return t.cat===cat&&t.p===p&&t.fk;}))return null;   /* 有流程鍵但對不到規則：不再用名稱猜 */
  APP.rules.forEach(function(r){
    if(!r.ok||r.cat!==cat||p.indexOf(r.name+'（')!==0)return;
    var rest=p.slice(r.name.length+1); if(!/^\d{4}-\d{2}-\d{2}/.test(rest))return;
    if(!best||r.name.length>best.r.name.length)best={r:r,date:rest.slice(0,10)};
  });
  return best;
}

/* 整月循環：照每一步的「週期類型／週幾、幾號」排出那個月的全部工作；遇假日提前到前一個工作天，提前後落到上個月的不排 */
function monthPlan(r,base){
  var y=+base.slice(0,4), m=+base.slice(5,7), mo=base.slice(0,7), end=dnum(dateYMD(m===12?y+1:y,m===12?1:m+1,1)), out=[];
  APP.steps.filter(function(s){return s.cat===r.cat&&s.no>=r.a&&s.no<=r.b;}).forEach(function(tp){
    var days=[];
    tp.wd.forEach(function(n){
      if(tp.wt==='每月第N工作天')days.push(nthWorkday(y,m,n));
      else if(tp.wt==='每月')days.push(dateYMD(y,m,n));
      else if(tp.wt==='每週')for(var d=mo+'-01';dnum(d)<end;d=addD(d,1))if(isoWd(d)===n)days.push(d);
    });
    var seen={};
    days.sort().forEach(function(d){var k=d,g=0;while(isOff(k)&&g++<60)k=addD(k,-1);if(k.slice(0,7)===mo&&!seen[k]){seen[k]=1;out.push({tp:tp,s:k,e:k,moved:k!==d?d:''});}});
  });
  return out.sort(function(a,b){return dnum(a.s)-dnum(b.s)||a.tp.no-b.tp.no;});
}
/* 各步的流程鍵尾巴加「·步驟號」：同一期算同一輪，但步驟之間互不等待 */
function monthFk(r,base,no){return fkOf(r,base)+'·'+no;}

/* v19 第 7 批：每月合併——同一類別標了「每月合併」的週期任務，同一個月排進同一個專案「YYYYMM類別」（例：202612業績報表）；
   步驟之間互不等待，各期的流程鍵照舊（判斷「本期已排入」用） */
function bundleRulesOf(cat){return (APP.rules||[]).filter(function(r){return r.ok&&!r.manual&&r.bundle&&r.cat===cat;});}
function bundleName(r,base){return String(base).slice(0,4)+String(base).slice(5,7)+r.cat;}
function isBundleProj(cat,p){
  var rs=bundleRulesOf(cat); if(!rs.length)return false;
  if(/^\d{6}$/.test(String(p).slice(0,6))&&String(p).slice(6)===cat)return true;
  return (FULL.t||[]).some(function(t){ if(t.cat!==cat||t.p!==p||!t.fk)return false; var f=parseFk(t.fk); return !!f&&rs.some(function(r){return r.name===f.name;}); });
}
window.CAL={monthPlan:monthPlan, monthFk:monthFk, bundleRulesOf:bundleRulesOf, bundleName:bundleName, isBundleProj:isBundleProj, p2:p2, ymdOf:ymdOf, today:today, dnum:dnum, addD:addD, isoWd:isoWd, isOff:isOff, holName:holName, offReason:offReason, wdAdd:wdAdd, wdCount:wdCount, firstWorkOnOrAfter:firstWorkOnOrAfter, ruleBase:ruleBase, rulePeriods:rulePeriods, ruleLanded:ruleLanded, ruleOfProject:ruleOfProject, projOf:projOf, fkOf:fkOf, parseFk:parseFk, CLOSE_STEP:CLOSE_STEP, esc:esc2, isModified:isModified, modifiedKeys:modifiedKeys, colLetter:colLetter};

/* ---------------- 載入（單一來源，載入＝整個取代） ---------------- */
function pendingCount(){
  var news=0,mods=0;
  (FULL.t||[]).forEach(function(t){ if(!t._row)news++; else if(isModified(t))mods++; });
  return {news:news,mods:mods,dels:APP.deleted.length,total:news+mods+APP.deleted.length};
}
function isModified(t){
  if(!t._load)return false;
  for(var i=0;i<INPUT_KEYS.length;i++){var k=INPUT_KEYS[i];if(normTaskVal(t,k)!==t._load[k])return true;}
  return false;
}
/* v7：列出這筆和 Excel 原值不同的欄位（供「只改日期不觸發補日期改名」判斷） */
function modifiedKeys(t){
  if(!t._load)return INPUT_KEYS.slice();
  return INPUT_KEYS.filter(function(k){return normTaskVal(t,k)!==t._load[k];});
}
function updateSrcWarn(){
  var si=document.getElementById('srcInfo'); if(!si)return;
  var w=document.getElementById('srcWarn'), list=APP.src?(APP.warn||[]):[];
  if(!list.length){if(w)w.remove();return;}
  if(!w){w=document.createElement('details');w.id='srcWarn';si.insertAdjacentElement('afterend',w);}
  w.innerHTML='<summary title="Excel 裡有 '+list.length+' 個地方網頁讀不懂，點開看">⚠ '+list.length+'</summary>'
    +'<div class="sw-pop"><b>Excel 裡有 '+list.length+' 個地方需要確認</b><ul>'+list.map(function(x){return '<li>'+esc2(x)+'</li>';}).join('')+'</ul></div>';
}
function updateSrcInfo(){
  try{updateSrcWarn();}catch(e){}
  var si=document.getElementById('srcInfo'); if(!si)return;
  if(!APP.src){si.innerHTML='資料來源：<b>尚未載入</b>';return;}
  si.innerHTML='資料來源：<b>Google 試算表</b>（'+(FULL.t||[]).filter(function(t){return t._row;}).length+' 筆子任務）'+(APP.opts.exportedAt?'　<span style="color:var(--text2)">最後儲存 '+esc2(APP.opts.exportedAt)+'</span>':'');
}

/* 資料存在 Google 試算表，拖檔案進來只提醒（Agent 頁的附件區除外） */
function wireDrop(){
  window.addEventListener('dragover',function(e){if(e.dataTransfer&&[].indexOf.call(e.dataTransfer.types,'Files')>=0)e.preventDefault();});
  window.addEventListener('drop',function(e){
    if(!(e.dataTransfer&&e.dataTransfer.files&&e.dataTransfer.files.length))return;
    if(window.WMAgent&&window.WMAgent.ownsDrop(e))return;
    e.preventDefault(); e.stopPropagation();
    if(window.V19)window.V19.toast('現在資料存在 Google 試算表，不用再拖 Excel 進來');
  },true);
}

/* ---------------- 可見任務（尊重甘特圖的負責人篩選） ---------------- */
function visible(){
  var all=(FULL.t||[]).filter(function(t){return t.p&&!(typeof window.isSkipRow==='function'&&window.isSkipRow(t));});
  try{ if(typeof matchQ==='function'&&FILTERS){var save=FILTERS.q;FILTERS.q='';all=all.filter(function(t){return matchQ(t);});FILTERS.q=save;} }catch(e){}
  return all;
}

/* ---------------- 樣式 ---------------- */

/* ---------------- 分頁骨架 ---------------- */
var VIEW='dash', SHOWALLPROJ=false;
function buildShell(){
  if(document.getElementById('dashTabs'))return;
  var wrap=document.querySelector('.wrap'), anchor=document.querySelector('.bar-top');
  var tabs=document.createElement('div'); tabs.id='dashTabs';
  tabs.innerHTML='<button data-v="dash" class="on">專案總覽</button><button data-v="flow">日曆排程</button><button data-v="gantt">甘特圖</button><button data-v="agent">Agent 協作</button><span class="cnt2" id="dashCnt"></span>';
  wrap.insertBefore(tabs,anchor);
  var panel=document.createElement('div'); panel.id='dashPanel'; wrap.insertBefore(panel,anchor);
  var fpanel=document.createElement('div'); fpanel.id='flowPanel'; fpanel.style.display='none'; wrap.insertBefore(fpanel,anchor);
  var exp=document.createElement('div'); exp.id='expBar';
  exp.innerHTML='<button class="primary" id="expBtn" disabled>儲存到試算表</button><span class="st" id="expSt"></span>';
  wrap.insertBefore(exp,anchor);
  var log=document.createElement('div'); log.id='expLog'; wrap.insertBefore(log,anchor);
  tabs.onclick=function(e){var b=e.target.closest('button[data-v]');if(!b)return;if(window.__flowClearBack)window.__flowClearBack();VIEW=b.dataset.v;syncView();};
  document.getElementById('expBtn').onclick=function(){startExport();};
}
function syncView(){
  if(!(FULL.t||[]).length&&VIEW!=='flow'&&VIEW!=='agent')VIEW='gantt';
  var isDash=(VIEW==='dash'), isFlow=(VIEW==='flow'), isGantt=(VIEW==='gantt');
  document.body.setAttribute('data-view',VIEW);
  document.querySelectorAll('#dashTabs button[data-v]').forEach(function(b){b.classList.toggle('on',b.dataset.v===VIEW);});
  document.getElementById('dashPanel').style.display=isDash?'':'none';
  var fp=document.getElementById('flowPanel'); if(fp)fp.style.display=isFlow?'':'none';
  ['.filters','#rangeBar','#scroll','.note','#ocWrap','#cards','#gInfo'].forEach(function(sel){
    document.querySelectorAll(sel).forEach(function(el){el.style.display=isGantt?'':'none';});
  });
  if(!isGantt)['#ocLanes','#ocClash'].forEach(function(sel){var el=document.querySelector(sel);if(el)el.style.display='none';});
  var bt=document.querySelector('.bar-top'); if(bt)bt.style.display='';
  if(isDash){ if(window.FLOWDASH)window.FLOWDASH.reset(); renderDash(); }
  else if(isFlow){ if(typeof window.renderFlow==='function')window.renderFlow(); }
  else if(isGantt){ try{applyFilters();}catch(e){} }
  if(window.WMAgent)window.WMAgent.desktop(VIEW);
  updateExportBar();
  try{if(window.V16afterView)window.V16afterView(VIEW);}catch(e){console.error(e);}
}
window.syncView=syncView;
window.renderDash=function(){ if(VIEW==='dash')renderDash(); };
window.setView=function(v){ VIEW=v; syncView(); };

/* ---------------- 儀表板內容 ---------------- */
function isDone(t){return t.st==='已完成';} function isPaused(t){return t.st==='暫停';} function isOpen(t){return !isDone(t)&&!isPaused(t);}
function renderDash(){
  var el=document.getElementById('dashPanel'); if(!el)return;
  var all=visible();
  if(!all.length){el.innerHTML='<div class="empty" style="padding:40px 16px;text-align:center;color:var(--muted)">還沒有資料。</div>';return;}
  el.innerHTML=secKpi(all)+secProj(all);   /* v11：拿掉「本週預計完成」「查詢」 */
  wireDash();
  var c=document.getElementById('dashCnt'); if(c)c.textContent='共 '+all.length+' 筆子任務';
}
function kpi(cls,l,v,x){return '<div class="kpi '+cls+'"><div class="l">'+l+'</div><div class="v">'+v+'</div><div class="x">'+esc2(x||'')+'</div></div>';}
function secKpi(all){
  var open=all.filter(isOpen), over=all.filter(function(t){return t.st==='逾期';}), wait=all.filter(function(t){return t.st==='等待中';});
  var pause=all.filter(isPaused), done=all.filter(isDone), blocked=wait.filter(function(t){return t.blk;});
  var who=blocked.map(function(t){return t.blk;}).filter(function(v,i,a){return a.indexOf(v)===i;});
  var oldest=over.filter(function(t){return t.e;}).sort(function(a,b){return dnum(a.e)-dnum(b.e);})[0];
  return '<div class="dsec v16-q1"><h2><span class="v16-qn">① 目前有哪些專案？</span>'+(window.V16TEACH?window.V16TEACH(1):'')+'</h2><div class="kpis">'
   +kpi('todo','未完成',open.length,'不含暫停')
   +kpi('over','逾期',over.length,oldest?'最久：'+oldest.e+'（'+oldest.p+'）':'')
   +kpi('wait','等待中',wait.length,blocked.length?blocked.length+' 筆球在他人手上（'+who.join('、')+'）':(wait.length?'皆因前置步驟未完成':''))
   +kpi('pause','暫停',pause.length,'刻意擱置')
   +kpi('done','累積已完成',done.length,'占 '+(all.length?Math.round(done.length/all.length*100):0)+'%')
   +'</div></div>';
}
function secProj(all){
  /* v7：改成流程卡清單（實作在工作流程顯示器模組）；模組還沒載入時退回舊表格 */
  return window.FLOWDASH.html(all,SHOWALLPROJ);
}
/* v11：「本週預計完成」「查詢」兩區已刪除（taskRow／secWeek／runQuery／secQuery） */
function wireDash(){
  function on(id,fn){var el=document.getElementById(id);if(el)el.onclick=fn;}
  on('projTgl',function(){SHOWALLPROJ=!SHOWALLPROJ;if(window.FLOWDASH)window.FLOWDASH.reset();renderDash();});
  if(window.FLOWDASH&&window.FLOWDASH.wire)window.FLOWDASH.wire(document.getElementById('dashPanel'));
}

/* ---------------- 編輯視窗（v18：左右兩塊重疊的作業框） ----------------
   左＝任務資料（子任務名稱大框、類別、負責人、專案、循環步驟、預估工時）
   右＝工作與回報（SOP 一行、範本頁籤、工作回報大框、備註、進度拉桿）
   開始日／預計完成日／暫停／卡關對象／完成日：不顯示、原值照留（匯出不動） */
var EDIT=null, SRC=null, DG={front:'R',big:false,gTouched:false,snap:'',isNew:false,tpl:null,sopOpen:false,onKey:null};
function stepsFor(cat){return APP.steps.filter(function(s){return s.cat===cat;}).sort(function(a,b){return a.no-b.no;});}
function openEdit(t,pre){
  closeEdit();
  EDIT=t||null; var isNew=!t, o=APP.opts, all=FULL.t||[];
  if(!t&&pre)t=pre;   /* v8：複製子任務＝新增視窗預先帶值 */
  SRC=t||null;
  DG={front:'R',big:false,gTouched:false,snap:'',isNew:isNew,tpl:null,sopOpen:false,onKey:null};
  var cats=o.cat.length?o.cat.slice():uniq(all.map(function(x){return x.cat;})); if(t&&t.cat&&cats.indexOf(t.cat)<0)cats.push(t.cat);
  var owns=o.own.length?o.own.slice():uniq(all.map(function(x){return x.o;})); if(t&&t.o&&owns.indexOf(t.o)<0)owns.push(t.o);
  var projs=uniq(all.map(function(x){return x.p;}));
  function f(l,inner,cls){return '<label class="'+(cls||'')+'">'+l+inner+'</label>';}
  var gv=(t&&!t.gBlank)?(+t.g||0):(t?null:0);
  var mask=document.createElement('div'); mask.id='dgMask'; mask.className='v18m';
  mask.innerHTML='<div id="dgModal" class="v18" role="dialog" aria-modal="true" aria-labelledby="dgTtl"><h3 id="dgTtl">'+(isNew?'新增子任務':'編輯子任務')+'</h3>'
   +'<p class="sub2">'+(isNew?'儲存時會寫進任務主表第一個空白列。':(t._row?('Excel 第 '+t._row+' 列'):'本次新增，尚未儲存'))+'</p>'
   +'<div class="v18-stage" id="dgStage" data-front="R" data-big="0">'
   /* 左：任務資料 */
   +'<section class="v18-pn v18-L" data-side="L"><div class="v18-ph"><button type="button" class="v18-go" data-v18go="L" title="把任務資料換到前面">點這塊切過來 ▸</button><b>任務資料</b><button type="button" class="v18-big" data-v18big>⤢ 放大</button></div>'
   +'<div class="v18-bd dg">'
   +f('子任務名稱','<textarea id="dgN" rows="2">'+esc2(t?t.nf:'')+'</textarea>','w2 v18-name')
   +f('類別','<select id="dgCat"><option value=""></option>'+cats.map(function(c){return '<option'+(t&&t.cat===c?' selected':'')+'>'+esc2(c)+'</option>';}).join('')+'</select>')
   +f('負責人','<select id="dgO"><option value=""></option>'+owns.map(function(v){return '<option'+(t&&t.o===v?' selected':'')+'>'+esc2(v)+'</option>';}).join('')+'</select>')
   +f('專案','<input id="dgP" list="dgPL" value="'+esc2(t?t.p:'')+'"><datalist id="dgPL">'+projs.map(function(p){return '<option value="'+esc2(p)+'">';}).join('')+'</datalist>','w2')
   +f('循環步驟','<select id="dgStp"></select>')
   +f('預估工時（小時）','<input type="number" id="dgH" min="0" step="0.5" value="'+(t&&t.hrs!=null?t.hrs:'')+'">')
   +'<p class="w2 v18-hint">換類別或循環步驟，右邊的 SOP、範本會跟著換。</p>'
   +'</div></section>'
   /* 右：工作與回報 */
   +'<section class="v18-pn v18-R" data-side="R"><div class="v18-ph"><button type="button" class="v18-go" data-v18go="R" title="把工作與回報換到前面">◂ 點這塊切過來</button><b>工作與回報</b><button type="button" class="v18-big" data-v18big>⤢ 放大</button></div>'
   +'<div class="v18-bd">'
   +'<div id="dgSop" class="v18-sop" style="display:none"></div>'
   +'<div id="dgTpl" class="v18-tpl"></div>'
   +'<label class="v18-wr">工作回報／時間標註<textarea id="dgWr">'+esc2(t?t.wr:'')+'</textarea></label>'
   +'<div class="v18-row"><label class="v18-rm">備註<textarea id="dgRm" rows="1">'+esc2(t?t.rm:'')+'</textarea></label>'
   +'<div class="v18-g"><span class="v18-gl">進度%</span><div class="v18-gc"><b id="dgGv">'+(gv==null?'—':gv+'%')+'</b>'
   +'<input type="range" id="dgG" min="0" max="100" step="10" value="'+(gv==null?0:Math.round(gv/10)*10)+'" aria-label="進度%">'
   +'<button type="button" id="dgDone" class="v18-done">✓ 完成 100%</button></div></div></div>'
   +'</div></section>'
   +'</div>'
   +'<div id="dgErr"></div>'
   +'<div class="dgAct">'+(isNew?'':'<button id="dgCopy" title="先儲存這筆的修改，再複製成一筆新的子任務">📄 複製成新子任務</button><button id="dgDel">刪除這筆</button>')+'<span class="sp"></span><button id="dgCancel">取消</button><button class="primary" id="dgOK">'+(isNew?'新增':'儲存')+'</button></div>'
   +'</div>';
  document.body.appendChild(mask);
  function fillSteps(cur){var s=stepsFor(document.getElementById('dgCat').value), el=document.getElementById('dgStp');
    el.innerHTML='<option value=""></option>'+s.map(function(x){return '<option value="'+x.no+'"'+(String(cur)===String(x.no)?' selected':'')+'>'+x.no+'　'+esc2(x.name)+'</option>';}).join('')
      +(cur!=null&&!s.some(function(x){return x.no===cur;})?'<option value="'+cur+'" selected>'+cur+'</option>':'');}
  fillSteps(t?t.stp:null);
  showSop();
  document.getElementById('dgCat').onchange=function(){fillSteps(null);DG.tpl=null;showSop();};
  document.getElementById('dgStp').addEventListener('change',function(){DG.tpl=null;showSop();});
  /* 進度：沒動拉桿就保留原值（含 35% 之類非 10 倍數與空白） */
  var gR=document.getElementById('dgG'), gV=document.getElementById('dgGv');
  function gSet(v){DG.gTouched=true;gR.value=v;gV.textContent=v+'%';}
  gR.addEventListener('input',function(){gSet(+gR.value);});
  document.getElementById('dgDone').onclick=function(e){e.preventDefault();gSet(100);};
  /* 兩塊切換／放大 */
  var stage=document.getElementById('dgStage');
  [].slice.call(stage.querySelectorAll('.v18-pn')).forEach(function(pn){
    pn.addEventListener('click',function(e){var s=pn.dataset.side; if(s!==DG.front){e.preventDefault();e.stopPropagation();dgFront(s);}},true);
  });
  [].slice.call(stage.querySelectorAll('[data-v18big]')).forEach(function(b){b.onclick=function(e){e.preventDefault();e.stopPropagation();DG.big=!DG.big;dgPaint();};});
  dgPaint();
  document.getElementById('dgCancel').onclick=function(e){e.preventDefault();tryClose();};
  mask.addEventListener('mousedown',function(e){mask._down=(e.target===mask);});
  mask.addEventListener('click',function(e){if(e.target===mask&&mask._down)tryClose();});
  DG.onKey=function(e){
    if(e.key!=='Escape')return;
    if(!document.getElementById('dgMask')||document.querySelector('.v9-back')||document.getElementById('v18Ask'))return;
    e.preventDefault(); tryClose();
  };
  document.addEventListener('keydown',DG.onKey);
  document.getElementById('dgOK').onclick=saveEdit;
  var del=document.getElementById('dgDel'); if(del)del.onclick=deleteEdit;
  var cp=document.getElementById('dgCopy'); if(cp)cp.onclick=copyEdit;
  var wr=document.getElementById('dgWr'); wr.scrollTop=wr.scrollHeight;
  var nm=document.getElementById('dgN'); nm.addEventListener('input',dgFitName); dgFitName();
  DG.snap=dgSnap();
}
function dgFitName(){var nm=document.getElementById('dgN');if(!nm)return;nm.style.height='auto';nm.style.height=Math.min(nm.scrollHeight+4,176)+'px';}
function dgFront(side){DG.front=side;dgPaint();}
function dgPaint(){
  var st=document.getElementById('dgStage'); if(!st)return;
  st.dataset.front=DG.front; st.dataset.big=DG.big?'1':'0';
  [].slice.call(st.querySelectorAll('.v18-pn')).forEach(function(pn){
    var back=pn.dataset.side!==DG.front, bd=pn.querySelector('.v18-bd');
    pn.classList.toggle('back',back); pn.classList.toggle('front',!back);
    if(bd){ if(back)bd.setAttribute('inert',''); else bd.removeAttribute('inert'); }
    var bb=pn.querySelector('[data-v18big]'); if(bb)bb.textContent=DG.big?'⤡ 還原':'⤢ 放大';
  });
  clearTimeout(DG.fitT); DG.fitT=setTimeout(dgFitName,320);
}
function dgSnap(){
  function v(id){var e=document.getElementById(id);return e?e.value:'';}
  return JSON.stringify([v('dgN'),v('dgCat'),v('dgP'),v('dgStp'),v('dgO'),v('dgH'),v('dgWr'),v('dgRm'),DG.gTouched?v('dgG'):'']);
}
function dgDirty(){return DG.isNew||dgSnap()!==DG.snap;}
function tryClose(){
  if(!document.getElementById('dgMask'))return;
  if(!dgDirty()){closeEdit();return;}
  if(document.getElementById('v18Ask'))return;
  var md=document.getElementById('dgModal'), a=document.createElement('div'); a.id='v18Ask';
  a.innerHTML='<div class="v18-ask" role="alertdialog" aria-labelledby="v18AskT"><b id="v18AskT">'+(DG.isNew?'這筆新的子任務還沒新增，要新增嗎？':'這筆有改過，要儲存嗎？')+'</b>'
    +'<div class="v18-askb"><button type="button" class="primary" data-ask="save">'+(DG.isNew?'新增':'儲存')+'</button><button type="button" data-ask="drop">不'+(DG.isNew?'新增':'儲存')+'</button><span class="sp"></span><button type="button" data-ask="back">繼續編輯</button></div></div>';
  md.appendChild(a);
  function done(){a.remove();document.removeEventListener('keydown',k,true);}
  function k(e){if(e.key==='Escape'){e.preventDefault();e.stopPropagation();done();}}
  document.addEventListener('keydown',k,true);
  a.onclick=function(e){var b=e.target.closest('[data-ask]'); if(e.target===a){done();return;} if(!b)return;
    var w=b.dataset.ask; done();
    if(w==='save')saveEdit(); else if(w==='drop')closeEdit();
  };
  var f=a.querySelector('[data-ask="back"]'); if(f)f.focus();
}
function readForm(t){
  function v(id){var e=document.getElementById(id);return e?e.value:'';}
  var src=SRC||{};
  t.cat=v('dgCat'); t.p=v('dgP').trim(); t.stp=v('dgStp')===''?null:+v('dgStp');
  t.nf=v('dgN').trim(); t.n=t.nf.split('\n')[0].slice(0,60); t.o=v('dgO');
  /* 視窗裡沒有的欄位：照原值帶回（匯出不會動到） */
  if(SRC){
    t.s=src.s||null; t.e=src.e||null; t.sFill=!!src.sFill; t.eFill=!!src.eFill; t.sBad=src.sBad||null; t.eBad=src.eBad||null;
    t.nd=(src.nd!=null)?src.nd:!(t.s||t.e);
    t.pa=src.pa||''; t.blk=src.blk||''; t.fin=src.fin||null; t.finBad=src.finBad||null;
  }else{
    t.s=today(); t.e=today(); t.sFill=false; t.eFill=false; t.sBad=null; t.eBad=null; t.nd=false;
    t.pa=''; t.blk=''; t.fin=null; t.finBad=null;
  }
  if(DG.gTouched){t.gBlank=false; t.g=Math.max(0,Math.min(100,+v('dgG')||0)); t.gTxt=null;}
  else{t.gBlank=SRC?!!src.gBlank:false; t.g=SRC?(+src.g||0):0; t.gTxt=SRC?(src.gTxt||null):null;}
  t.hrs=v('dgH')===''?null:+v('dgH');
  t.wr=v('dgWr'); t.rm=v('dgRm'); t.stpTxt=null; t.hrsTxt=null;
  return t;
}

function commitEdit(){
  var err=document.getElementById('dgErr'), d=readForm({});
  if(!d.p){err.textContent='⚠ 請填「專案」。';dgFront('L');return null;}
  if(!d.nf){err.textContent='⚠ 請填「子任務名稱」。';dgFront('L');try{document.getElementById('dgN').focus();}catch(_){}return null;}
  if(d.s&&d.e&&dnum(d.s)>dnum(d.e)){err.textContent='⚠ 開始日不可晚於預計完成日。';return null;}
  var t=EDIT; if(!t){t={_new:true,_row:null};(FULL.t=FULL.t||[]).push(t);}
  var oldKey=(t.cat||'')+'\u0001'+(t.p||'');
  Object.keys(d).forEach(function(k){t[k]=d[k];});
  /* v9：流程鍵跟著「類別＋專案」走：同案已有流程鍵就沿用；換到沒有流程鍵的案子就清掉 */
  /* 沒換專案就保留自己的流程鍵：業績報表一個專案裡有很多期，套用第一筆會蓋錯期別 */
  var moved=oldKey!==(t.cat||'')+'\u0001'+t.p;
  if(moved||!t.fk){
    var peer=(FULL.t||[]).filter(function(x){return x!==t&&x.cat===t.cat&&x.p===t.p&&x.fk;})[0];
    if(peer)t.fk=peer.fk; else if(moved)t.fk='';
  }
  return t;
}
function saveEdit(){ if(commitEdit()){closeEdit(); refreshAll();} }
/* v8：複製成新子任務（先存目前這筆，再開預先帶值的新增視窗） */
function copyPreset(t){
  var steps=stepsFor(t.cat), stp=t.stp;
  if(stp!=null){var nx=steps.filter(function(x){return x.no>stp;})[0]; if(nx)stp=nx.no;}
  var s0=t.e||t.s||today();
  var nf=String(t.nf||''); if(nf.indexOf('(複製)')!==0)nf='(複製)'+nf;
  return {cat:t.cat,p:t.p,stp:stp,o:t.o,hrs:t.hrs,blk:'',nf:nf,s:s0,e:s0,sFill:false,eFill:false,
          g:0,gBlank:false,pa:'',fin:null,wr:'',rm:''};
}
function copyEdit(){
  var t=commitEdit(); if(!t)return;
  closeEdit(); refreshAll();
  openEdit(null,copyPreset(t));
}
function showSop(){ if(window.__v21ShowSop)window.__v21ShowSop(); }

function deleteEdit(){
  if(!EDIT)return;
  if(!confirm('確定刪除「'+EDIT.nf+'」？\n儲存時會清空這一列的輸入欄（公式保留，不會移動其他列）。'))return;
  var i=(FULL.t||[]).indexOf(EDIT); if(i>=0)FULL.t.splice(i,1);
  if(EDIT._row)APP.deleted.push(EDIT);
  closeEdit(); refreshAll();
}
function closeEdit(){var m=document.getElementById('dgMask');if(m)m.remove();if(DG&&DG.onKey){document.removeEventListener('keydown',DG.onKey);DG.onKey=null;}EDIT=null;SRC=null;}
window.openEdit=openEdit;

function refreshAll(){
  recompute();
  try{buildStatusChips();}catch(e){}
  try{buildLayout();}catch(e){}
  if(VIEW==='dash')renderDash();
  else if(VIEW==='flow'){if(typeof window.renderFlow==='function')window.renderFlow();}
  else {try{if(LAYOUT)applyFilters();}catch(e){}}
  updateExportBar();
}
window.refreshAll=refreshAll;
function bindEditHooks(){
  var content=document.getElementById('content'); if(!content)return;
  content.querySelectorAll('.sub-row .bar').forEach(function(b){
    b.ondblclick=function(ev){ev.stopPropagation();ev.preventDefault();
      var t=b.__task; if(t){openEdit(t);return;}
      var lab=b.closest('.sub-row').querySelector('.pname'); var nm=lab&&(lab.getAttribute('title')||lab.textContent);
      var hit=(FULL.t||[]).filter(function(x){return x.nf===nm||x.n===nm;})[0]; if(hit)openEdit(hit);};
    b.title='雙擊編輯';
  });
}

/* ================================================================
   匯出：重讀最新 Excel → 找列 → 只寫有動的格子
   ================================================================ */
var TE=new TextEncoder(), TD=new TextDecoder('utf-8');
var CRCT=(function(){var t=new Uint32Array(256);for(var n=0;n<256;n++){var c=n;for(var k=0;k<8;k++)c=(c&1)?(0xEDB88320^(c>>>1)):(c>>>1);t[n]=c>>>0;}return t;})();
function crc32(buf){var c=0xFFFFFFFF;for(var i=0;i<buf.length;i++)c=CRCT[(c^buf[i])&0xFF]^(c>>>8);return (c^0xFFFFFFFF)>>>0;}
function readZip(bytes){
  var dv=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength), eocd=-1;
  for(var i=bytes.length-22;i>=0&&i>bytes.length-66000;i--){if(dv.getUint32(i,true)===0x06054b50){eocd=i;break;}}
  if(eocd<0)throw new Error('這不是有效的 xlsx（找不到 zip 目錄）。');
  var n=dv.getUint16(eocd+10,true), p=dv.getUint32(eocd+16,true), out=[];
  for(var k=0;k<n;k++){
    if(dv.getUint32(p,true)!==0x02014b50)throw new Error('xlsx 內部目錄格式錯誤。');
    var method=dv.getUint16(p+10,true), mtime=dv.getUint16(p+12,true), mdate=dv.getUint16(p+14,true);
    var crc=dv.getUint32(p+16,true), csize=dv.getUint32(p+20,true), usize=dv.getUint32(p+24,true);
    var nlen=dv.getUint16(p+28,true), elen=dv.getUint16(p+30,true), clen=dv.getUint16(p+32,true), lho=dv.getUint32(p+42,true);
    var name=TD.decode(bytes.subarray(p+46,p+46+nlen));
    var dstart=lho+30+dv.getUint16(lho+26,true)+dv.getUint16(lho+28,true);
    out.push({name:name,method:method,crc:crc,csize:csize,usize:usize,mtime:mtime,mdate:mdate,data:bytes.subarray(dstart,dstart+csize)});
    p+=46+nlen+elen+clen;
  }
  return out;
}
function streamBytes(u8,Ctor,fmt){var s=new Ctor(fmt);var w=s.writable.getWriter();w.write(u8);w.close();return new Response(s.readable).arrayBuffer().then(function(b){return new Uint8Array(b);});}
function entryText(e){
  if(e.method===0)return Promise.resolve(TD.decode(e.data));
  if(typeof DecompressionStream==='undefined')return Promise.reject(new Error('這個瀏覽器不支援解壓縮，請改用新版 Chrome／Edge。'));
  return streamBytes(e.data,DecompressionStream,'deflate-raw').then(function(u){return TD.decode(u);});
}
function deflate(u8){ if(typeof CompressionStream==='undefined')return Promise.resolve(null); return streamBytes(u8,CompressionStream,'deflate-raw').catch(function(){return null;}); }
function writeZip(items){
  var parts=[],central=[],offset=0;
  items.forEach(function(it){
    var nb=TE.encode(it.name), lh=new Uint8Array(30+nb.length), dv=new DataView(lh.buffer);
    dv.setUint32(0,0x04034b50,true);dv.setUint16(4,20,true);dv.setUint16(6,0x0800,true);dv.setUint16(8,it.method,true);
    dv.setUint16(10,it.mtime||0,true);dv.setUint16(12,it.mdate||0x21,true);dv.setUint32(14,it.crc,true);
    dv.setUint32(18,it.data.length,true);dv.setUint32(22,it.usize,true);dv.setUint16(26,nb.length,true);dv.setUint16(28,0,true);lh.set(nb,30);
    parts.push(lh,it.data);
    var ch=new Uint8Array(46+nb.length), cv=new DataView(ch.buffer);
    cv.setUint32(0,0x02014b50,true);cv.setUint16(4,20,true);cv.setUint16(6,20,true);cv.setUint16(8,0x0800,true);cv.setUint16(10,it.method,true);
    cv.setUint16(12,it.mtime||0,true);cv.setUint16(14,it.mdate||0x21,true);cv.setUint32(16,it.crc,true);cv.setUint32(20,it.data.length,true);
    cv.setUint32(24,it.usize,true);cv.setUint16(28,nb.length,true);cv.setUint32(42,offset,true);ch.set(nb,46);central.push(ch);
    offset+=lh.length+it.data.length;
  });
  var cd=central.reduce(function(s,c){return s+c.length;},0), eo=new Uint8Array(22), ev=new DataView(eo.buffer);
  ev.setUint32(0,0x06054b50,true);ev.setUint16(8,items.length,true);ev.setUint16(10,items.length,true);ev.setUint32(12,cd,true);ev.setUint32(16,offset,true);
  return new Blob(parts.concat(central,[eo]),{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
function xmlEsc(s){return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'');}

/* ---- 工作表 XML 的列／格操作 ---- */
function colNum(c){var n=0;for(var i=0;i<c.length;i++)n=n*26+c.charCodeAt(i)-64;return n;}
function findRow(xml,r){
  var re=new RegExp('<row r="'+r+'"(?=[\\s>/])[^>]*?(?:/>|>[\\s\\S]*?</row>)'); var m=re.exec(xml);
  return m?{start:m.index,end:m.index+m[0].length,text:m[0]}:null;
}
function cellsIn(rowText){
  var out=[], re=/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
  while((m=re.exec(rowText)))out.push({col:m[1],attr:m[3]||'',inner:m[4]==null?null:m[4],text:m[0]});
  return out;
}

function keyOf(load){return [load.p,load.nf,load.stp,load.s].join('\u0001');}
function locateRow(fresh,load,preferRow){
  var k=keyOf(load), hits=fresh.main.rows.filter(function(r){return !r.empty&&keyOf(r.load)===k;});
  if(!hits.length)return {err:'notfound'};
  var same=hits.filter(function(r){return r.row===preferRow;})[0];
  if(same)return {row:same};
  if(hits.length>1)return {err:'ambiguous',rows:hits.map(function(h){return h.row;})};
  return {row:hits[0]};
}
function writeFor(k,t,colIdx,c0){
  var col=colLetter(c0+colIdx[k]), v;
  if(DATE_KEYS[k])return {col:col,val:t[k+'Fill']?'':(t[k]||''),kind:'date'};
  if(k==='g')return {col:col,val:t.gBlank?'':(+t.g||0),kind:'num'};
  if(NUM_KEYS[k]){v=t[k];return {col:col,val:(v==null||v==='')?'':v,kind:'num'};}
  return {col:col,val:t[k]==null?'':String(t[k]),kind:'text'};
}
function label(t){return '「'+(t.p||'')+'／'+String(t.nf||'').split('\n')[0].slice(0,30)+'」';}

function exportLog(lines,bad){var el=document.getElementById('expLog');if(!el)return;el.style.display='block';el.classList.toggle('bad',!!bad);el.textContent=lines.join('\n');}

function startExport(){ if(APP.src&&window.V19&&window.V19.save)window.V19.save(); }

/* ================================================================
   v19：雲端（Google 試算表＋Apps Script）——讀取、暫存、儲存
   ================================================================ */
/* Excel 套件（900 KB）只有讀寫 .xlsx 時才用：進系統後閒著時先載好，選檔時沒好就等它 */
/* 大套件用到才載：Excel（週報匯出）、Outlook .msg（資料庫匯入信件） */
var LIBS={};
function needLib(file,name){
  return LIBS[file]=LIBS[file]||new Promise(function(ok,no){
    var e=document.createElement('script'); e.src='assets/'+file; e.onload=function(){ok();};
    e.onerror=function(){LIBS[file]=null;e.remove();no(new Error(name+'沒有載入，請確認網路後再試一次'));};
    document.head.appendChild(e);
  });
}
window.needXLSX=function(){return needLib('xlsx.js','Excel 套件');};
window.needMSG=function(){return needLib('msgreader.js','讀取 Outlook 信件的元件');};
function wbFromSheets(sheets){
  var wb={SheetNames:[],Sheets:{}};
  (sheets||[]).forEach(function(s){
    wb.SheetNames.push(s.name);
    wb.Sheets[s.name]={rows:s.values||[]};
  });
  return wb;
}
function loadWb(wb,src){
  var P=parseAll(wb);
  if(!P.main.tasks.length)throw new Error('〈任務主表〉沒有任何子任務。');
  HOL=P.hol; APP.parsed=P; APP.rules=P.rules; APP.steps=P.steps; APP.stepsOff=P.stepsOff||[]; APP.opts=P.opts; APP.warn=P.warn; APP.deleted=[];
  APP.tpl=P.tpl.items.map(tplCopy);
  APP.src=src;
  window.DASH={recur:P.rules,steps:P.steps,opts:P.opts,holidays:Object.keys(HOL).map(function(d){return {d:d,n:HOL[d]};})};
  FULL.t=P.main.tasks; recompute();
  try{GRANGE=pm30Range();}catch(e){}
  setData({t:P.main.tasks,sheet:P.main.name});
  try{window.__v15SyncRange&&window.__v15SyncRange();}catch(e){}
  updateSrcInfo();
  return P;
}

/* ---- 未儲存內容：打包／比對／套回 ---- */
var V19_NID=0;
var V19_FLAGS=['n','nd','sBad','eBad','sFill','eFill','gBlank','stpTxt','gTxt','hrsTxt','finBad','st'];
function v19Pack(t){
  var o={};
  INPUT_KEYS.concat(V19_FLAGS).forEach(function(k){ if(t[k]!==undefined)o[k]=t[k]; });
  Object.keys(t).forEach(function(k){
    if(o.hasOwnProperty(k)||k==='_row'||k==='_load')return;
    if(k.charAt(0)==='_'&&k!=='_nid')return;
    var v=t[k]; if(v==null||typeof v==='string'||typeof v==='number'||typeof v==='boolean')o[k]=v;
  });
  return o;
}
function v19Changed(src,load){ return INPUT_KEYS.filter(function(k){return normTaskVal(src,k)!==load[k];}); }
function v19Payload(){
  var mods=[],news=[],dels=[];
  (FULL.t||[]).forEach(function(t){
    if(!t._row){ if(!t._nid)t._nid=++V19_NID; news.push(v19Pack(t)); }
    else if(isModified(t)) mods.push({row:t._row,load:t._load,t:v19Pack(t)});
  });
  (APP.deleted||[]).forEach(function(t){ dels.push({row:t._row,load:t._load,p:t.p,nf:t.nf}); });
  return {v:1,mods:mods,news:news,dels:dels,n:mods.length+news.length+dels.length};
}
function v19Snapshot(){
  var m={};
  (FULL.t||[]).forEach(function(t){
    if(!t._row){ if(!t._nid)t._nid=++V19_NID; var f={}; INPUT_KEYS.forEach(function(k){f[k]=normTaskVal(t,k);}); m['n'+t._nid]={type:'new',p:t.p,nf:t.nf,f:f}; }
    else if(isModified(t)){ var f2={}; modifiedKeys(t).forEach(function(k){f2[k]=normTaskVal(t,k);}); m['r'+t._row]={type:'mod',p:t.p,nf:t.nf,f:f2,load:t._load}; }
  });
  (APP.deleted||[]).forEach(function(t){ m['d'+t._row]={type:'del',p:t.p,nf:t.nf}; });
  return m;
}
function v19Shown(s){return String(s==null?'':s).replace(/^BAD:|^TXT:/,'');}
function v19Nm(x){return String(x&&x.nf||'').split('\n')[0].slice(0,60);}
function v19Fld(k){return (MAIN_SPEC[k]||[k])[0];}
/* 兩次快照的差異 → 每一筆操作紀錄：[動作, 專案, 子任務, 欄位, 原值, 新值] */
function v19Diff(a,b){
  var out=[];
  Object.keys(b).forEach(function(k){
    var x=b[k], y=a[k];
    if(x.type==='mod'){
      Object.keys(x.f).forEach(function(f){ var prev=(y&&y.f&&y.f[f]!=null)?y.f[f]:x.load[f]; if(prev!==x.f[f])out.push(['修改',x.p,v19Nm(x),v19Fld(f),v19Shown(prev),v19Shown(x.f[f])]); });
      if(y&&y.f)Object.keys(y.f).forEach(function(f){ if(x.f[f]==null)out.push(['改回原值',x.p,v19Nm(x),v19Fld(f),v19Shown(y.f[f]),v19Shown(x.load[f])]); });
    }else if(x.type==='new'){
      if(!y)out.push(['新增',x.p,v19Nm(x),'','',v19Shown(x.f.s)+'～'+v19Shown(x.f.e)]);
      else Object.keys(x.f).forEach(function(f){ if(y.f[f]!==x.f[f])out.push(['修改（新增的）',x.p,v19Nm(x),v19Fld(f),v19Shown(y.f[f]),v19Shown(x.f[f])]); });
    }else if(x.type==='del'){ if(!y)out.push(['刪除',x.p,v19Nm(x),'','','']); }
    else if(x.type==='tpl'){ if(!y||y.sig!==x.sig)out.push(['範本庫','','','','',x.n+' 筆變更']); }
  });
  Object.keys(a).forEach(function(k){
    if(b[k])return; var y=a[k];
    out.push([y.type==='del'?'取消刪除':y.type==='new'?'取消新增':y.type==='tpl'?'範本改回原樣':'改回原值',y.p||'',v19Nm(y),'','','']);
  });
  return out;
}
/* 把暫存的內容套回目前讀到的資料；那幾格在別台裝置已經被改過的，不套（以試算表為準） */
function v19Apply(p){
  var skipped=[];
  (p.mods||[]).forEach(function(m){
    var t=(FULL.t||[]).filter(function(x){return x._row===m.row;})[0];
    var ks=v19Changed(m.t,m.load);
    if(!t){skipped.push({p:m.t.p,nf:m.t.nf,why:'試算表第 '+m.row+' 列已經不在'});return;}
    var bad=ks.filter(function(k){return t._load[k]!==m.load[k];});
    if(bad.length){skipped.push({p:m.t.p,nf:m.t.nf,why:bad.map(v19Fld).join('、')+' 已在別處被改過'});return;}
    Object.keys(m.t).forEach(function(k){t[k]=m.t[k];});
  });
  (p.news||[]).forEach(function(n){
    var o=JSON.parse(JSON.stringify(n)); delete o._row; delete o._load;
    FULL.t.push(o); if(o._nid)V19_NID=Math.max(V19_NID,o._nid);
  });
  (p.dels||[]).forEach(function(d){
    var i=-1; (FULL.t||[]).forEach(function(x,j){if(x._row===d.row)i=j;});
    if(i<0){skipped.push({p:d.p,nf:d.nf,why:'要刪除的那一列已經不在'});return;}
    var t=FULL.t[i]; var ch=INPUT_KEYS.filter(function(k){return t._load[k]!==d.load[k];});
    if(ch.length){skipped.push({p:d.p,nf:d.nf,why:'要刪除的那一列在別處被改過，不刪'});return;}
    APP.deleted.push(FULL.t.splice(i,1)[0]);
  });
  recompute();
  setData({t:FULL.t,sheet:(APP.parsed&&APP.parsed.main.name)||'任務主表'});
  updateExportBar();
  return {skipped:skipped};
}
/* 給「未儲存清單」用的說明 */
function v19Describe(p){
  var out=[];
  (p.mods||[]).forEach(function(m,i){
    var ks=v19Changed(m.t,m.load);
    out.push({key:'m'+i,kind:'修改',p:m.t.p,nf:v19Nm(m.t),detail:ks.map(function(k){return v19Fld(k)+'：'+(v19Shown(m.load[k])||'（空白）')+' → '+(v19Shown(normTaskVal(m.t,k))||'（空白）');}).join('；')});
  });
  (p.news||[]).forEach(function(n,i){ out.push({key:'n'+i,kind:'新增',p:n.p,nf:v19Nm(n),detail:(n.s||'')+(n.e&&n.e!==n.s?' ～ '+n.e:'')}); });
  (p.dels||[]).forEach(function(d,i){ out.push({key:'d'+i,kind:'刪除',p:d.p,nf:v19Nm(d),detail:'試算表第 '+d.row+' 列'}); });
  return out;
}
function v19Drop(p,key){
  var q=JSON.parse(JSON.stringify(p)), t=key.charAt(0), i=+key.slice(1);
  if(key==='tpl')q.tpl=null;
  else if(t==='m')q.mods.splice(i,1);
  else if(t==='n')q.news.splice(i,1);
  else if(t==='d')q.dels.splice(i,1);
  q.n=(q.mods||[]).length+(q.news||[]).length+(q.dels||[]).length+(q.tpl?1:0);
  return q;
}

/* ---- 儲存：重讀試算表 → 找列、比對衝突 → 交給 Apps Script 寫 → 讀回驗證 ---- */
function cloudSave(){
  var api=window.V19&&window.V19.api;
  if(!APP.src||!APP.src.cloud||!api)return Promise.resolve({ok:false,lines:['目前不是從試算表載入的資料。']});
  var c=pendingCount(); if(!c.total)return Promise.resolve({ok:true,none:true});
  var L=['讀取試算表最新內容…']; exportLog(L);
  var btn=document.getElementById('expBtn'); if(btn){btn.disabled=true;btn.textContent='儲存中…';}
  var REN=[], RENBAK=[];
  try{REN=window.flowCyclePlan?window.flowCyclePlan():[];}catch(e){REN=[];}
  REN.forEach(function(x){
    x.tasks.forEach(function(t){RENBAK.push([t,t.p]);t.p=x.to;});
    L.push('補上循環日期：「'+x.from+'」→「'+x.to+'」（'+x.tasks.length+' 列'+(x.noStart?'；沒有開始日，用儲存當天':'')+'）');
  });
  var fresh, raw={}, ops=[], cnt;
  return api('load',{noStage:true,part:'core'}).then(function(res){
    if(!res||!res.ok)throw new Error((window.V19&&window.V19.errText(res))||'讀不到試算表');
    fresh=parseAll(wbFromSheets(res.sheets));
    res.sheets.forEach(function(s){raw[s.name]=s.values;});
    var M=fresh.main, C=M.colIdx, conflicts=[], used={};
    INPUT_KEYS.forEach(function(k){ if(C[k]<0&&(FULL.t||[]).some(function(t){return normTaskVal(t,k)!==''&&(!t._load||normTaskVal(t,k)!==t._load[k]);}))
      conflicts.push('試算表沒有「'+MAIN_SPEC[k][0]+'」欄，無法寫入這一欄的變更。'); });
    (FULL.t||[]).forEach(function(t){
      if(!t._row||!isModified(t))return;
      var loc=locateRow(fresh,t._load,t._row);
      if(loc.err==='notfound'){conflicts.push(label(t)+'：在試算表裡找不到這一列（專案、名稱、步驟或開始日在試算表被改過或刪掉了）。');return;}
      if(loc.err==='ambiguous'){conflicts.push(label(t)+'：試算表有 '+loc.rows.length+' 列內容一模一樣（第 '+loc.rows.join('、')+' 列），無法判斷要改哪一列。');return;}
      var fr=loc.row, writes=[];
      INPUT_KEYS.forEach(function(k){
        if(C[k]<0)return; var now=normTaskVal(t,k); if(now===t._load[k])return;
        var ex=fr.load[k];
        if(ex!==t._load[k]&&ex!==now){conflicts.push(label(t)+' 第 '+fr.row+' 列「'+MAIN_SPEC[k][0]+'」：試算表已改成「'+ex.replace(/^BAD:|^TXT:/,'')+'」，網頁改成「'+now.replace(/^BAD:|^TXT:/,'')+'」，兩邊都改過。');return;}
        writes.push(writeFor(k,t,C,M.c0));
      });
      if(used[fr.row]){conflicts.push(label(t)+'：跟另一筆變更對到同一列（第 '+fr.row+' 列）。');return;}
      used[fr.row]=1; if(writes.length)ops.push({type:'mod',row:fr.row,writes:writes,t:t});
    });
    APP.deleted.forEach(function(t){
      var loc=locateRow(fresh,t._load,t._row);
      if(loc.err){conflicts.push(label(t)+'（要刪除）：在試算表裡'+(loc.err==='notfound'?'找不到這一列':'有多列一模一樣')+'。');return;}
      var fr=loc.row, changed=INPUT_KEYS.filter(function(k){return fr.load[k]!==t._load[k];});
      if(changed.length){conflicts.push(label(t)+'（要刪除）：這一列在試算表被改過（'+changed.map(function(k){return MAIN_SPEC[k][0];}).join('、')+'），不自動刪。');return;}
      if(used[fr.row]){conflicts.push(label(t)+'：跟另一筆變更對到同一列。');return;}
      used[fr.row]=1;
      ops.push({type:'del',row:fr.row,writes:INPUT_KEYS.filter(function(k){return C[k]>=0;}).map(function(k){return {col:colLetter(M.c0+C[k]),val:'',kind:'text'};}),t:t});
    });
    var empties=M.rows.filter(function(r){return r.empty;}).map(function(r){return r.row;});
    var nextRow=(M.rows.length?M.rows[M.rows.length-1].row:M.hdrRow)+1;
    (FULL.t||[]).forEach(function(t){
      if(t._row)return;
      var row=null; while(empties.length){var e2=empties.shift(); if(!used[e2]){row=e2;break;}}
      if(row==null)row=nextRow++;
      used[row]=1;
      ops.push({type:'new',row:row,writes:INPUT_KEYS.filter(function(k){return C[k]>=0;}).map(function(k){return writeFor(k,t,C,M.c0);}),t:t});
    });
    if(conflicts.length){
      var e=new Error('CONFLICT'); e.lines=['✕ 儲存已停止：有 '+conflicts.length+' 個衝突，試算表沒有被改。',''].concat(conflicts.map(function(x){return '・'+x;}))
        .concat(['','處理方式：打開試算表確認這幾列要的內容，或在網頁上把對應的變更改回去後再儲存。']);
      throw e;
    }
    var RM=raw[M.name]||[];
    function cur(row,col){var r=RM[row-1]||[];var v=r[colNum(col)-1];return v==null?'':v;}
    var sendOps=ops.map(function(op){var ex={};op.writes.forEach(function(w){ex[w.col]=cur(op.row,w.col);});return {type:op.type,row:op.row,writes:op.writes,expect:ex};});
    var now=new Date(), stampTxt=now.getFullYear()+'-'+p2(now.getMonth()+1)+'-'+p2(now.getDate())+' '+p2(now.getHours())+':'+p2(now.getMinutes());
    var st=fresh.opts.exportCell?{row:fresh.opts.exportCell.row,col:fresh.opts.exportCell.col,val:stampTxt}:null;
    cnt={news:ops.filter(function(o){return o.type==='new';}).length,mods:ops.filter(function(o){return o.type==='mod';}).length,dels:ops.filter(function(o){return o.type==='del';}).length};
    L.push('寫入試算表：新增 '+cnt.news+'、修改 '+cnt.mods+'、刪除 '+cnt.dels+'…'); exportLog(L);
    return api('save',{sheet:M.name,ops:sendOps,stamp:st});
  }).then(function(r){
    if(!r||!r.ok){
      if(r&&r.err==='conflict'){
        var e=new Error('CONFLICT'); e.lines=['✕ 儲存已停止：剛剛有人改了試算表（'+r.conflicts.length+' 格），這次一格都沒有寫入。',''].concat(r.conflicts.slice(0,12).map(function(x){return '・第 '+x.row+' 列 '+x.col+' 欄';})).concat(['','請按「重新讀取」看最新內容後再儲存（你的變更會保留）。']);
        throw e;
      }
      throw new Error((window.V19&&window.V19.errText(r))||'儲存失敗');
    }
    return api('load',{noStage:true,part:'core'});
  }).then(function(res2){
    if(!res2||!res2.ok)throw Object.assign(new Error('READBACK'),{lines:['✓ 已寫入試算表，但讀回驗證失敗（'+((window.V19&&window.V19.errText(res2))||'')+'）。','請按「重新讀取」確認內容。'],written:true});
    var back=parseAll(wbFromSheets(res2.sheets));
    var M0=fresh.main, M1=back.main, byRow0={}, byRow1={}, touched={}, problems=[];
    M0.rows.forEach(function(r){byRow0[r.row]=r;}); M1.rows.forEach(function(r){byRow1[r.row]=r;});
    ops.forEach(function(op){touched[op.row]=op;});
    M0.rows.forEach(function(r){
      if(touched[r.row])return; var b=byRow1[r.row]; if(!b){if(!r.empty)problems.push('第 '+r.row+' 列讀回時不見了');return;}
      INPUT_KEYS.forEach(function(k){ if(M0.colIdx[k]<0)return; if(b.load[k]!==r.load[k])problems.push('第 '+r.row+' 列「'+MAIN_SPEC[k][0]+'」沒有要改卻變了'); });
    });
    ops.forEach(function(op){
      var b=byRow1[op.row]; if(!b){problems.push('第 '+op.row+' 列寫入後讀不到');return;}
      INPUT_KEYS.forEach(function(k){
        if(M0.colIdx[k]<0)return;
        var want=op.type==='del'?'':(op.type==='new'?normTaskVal(op.t,k):(normTaskVal(op.t,k)!==op.t._load[k]?normTaskVal(op.t,k):byRow0[op.row].load[k]));
        if(b.load[k]!==want)problems.push('第 '+op.row+' 列「'+MAIN_SPEC[k][0]+'」寫入結果不對（'+b.load[k]+' ≠ '+want+'）');
      });
    });
    var lines=L.concat(['✓ 已儲存到試算表：新增 '+cnt.news+'、修改 '+cnt.mods+'、刪除 '+cnt.dels+(problems.length?'':'（讀回驗證通過）')]).concat(problems.slice(0,20).map(function(x){return '⚠ '+x;}));
    exportLog(lines,problems.length>0);
    return {ok:true,res:res2,problems:problems,n:cnt,lines:lines};
  }).catch(function(err){
    if(!(err&&err.written))RENBAK.forEach(function(b){b[0].p=b[1];});
    var lines=err&&err.lines?err.lines:['✕ 儲存中止：'+(err&&err.message||err),'試算表沒有被更動。'];
    exportLog(lines,true);
    return {ok:false,lines:lines};
  }).then(function(out){ if(btn){btn.textContent='儲存到試算表';} updateExportBar(); return out; });
}

function updateExportBar(){
  var bar=document.getElementById('expSt'), btn=document.getElementById('expBtn'); if(!bar||!btn)return;
  var c=pendingCount();
  var eb=document.getElementById('expBar'); if(eb){eb.style.display=(VIEW==='gantt')?'':'none';eb.classList.toggle('nosrc',!APP.src);}
  /* v15：有未儲存的變更時，甘特圖分頁旁顯示徽章 */
  var gt=document.querySelector('#dashTabs [data-v="gantt"]');
  if(gt){var bd=gt.querySelector('.v15-badge');
    if(c.total){if(!bd){bd=document.createElement('span');bd.className='v15-badge';gt.appendChild(bd);}bd.textContent=c.total+' 筆未儲存';}
    else if(bd)bd.remove();}
  bar.innerHTML=c.total?('<b>未儲存的變更：'+[c.news?'新增 '+c.news:'',c.mods?'修改 '+c.mods:'',c.dels?'刪除 '+c.dels:''].filter(Boolean).join('　')+'</b>'):'目前沒有變更。';
  btn.disabled=!APP.src||!c.total;
  window.__DIRTY=c.total;
  try{if(window.V17onExp)window.V17onExp(c);}catch(e){console.error(e);}
  document.title=(c.total?('● '+c.total+' 筆未儲存｜'):'')+'工作管理系統';
}
window.updateExportBar=updateExportBar;
window.V17X={readZip:readZip, writeZip:writeZip, entryText:entryText, deflate:deflate, crc32:crc32, xmlEsc:xmlEsc, findRow:findRow, cellsIn:cellsIn, colNum:colNum, colLetter:colLetter};

/* ---------------- 包裝 draw / setData ---------------- */
var _draw2=window.draw;
window.draw=function(all){_draw2(all);try{bindEditHooks();}catch(e){}};
try{draw=window.draw;}catch(e){}
var _setData2=window.setData;
window.setData=function(data){
  _setData2(data);
  if((FULL.t||[]).length)VIEW='dash';
  try{buildShell();syncView();}catch(e){console.error(e);}
};
try{setData=window.setData;}catch(e){}

window.addEventListener('beforeunload',function(e){if(window.__DIRTY>0){e.preventDefault();e.returnValue='還有 '+window.__DIRTY+' 筆變更沒有儲存。';return e.returnValue;}});

/* ---------------- 啟動 ---------------- */
buildShell(); wireDrop(); syncView(); updateExportBar(); updateSrcInfo();
/* 範本在背景補進來：只換範本，不動任務和還沒儲存的變更 */
function setTpl(sheets){
  var T=parseTpls(sheetGrid(wbFromSheets(sheets),'範本庫'),[]); APP.parsed.tpl=T; APP.tpl=T.items.map(tplCopy);
}
window.V19D={setTpl:setTpl,wbFromSheets:wbFromSheets,loadWb:loadWb,cloudSave:cloudSave,payload:v19Payload,snapshot:v19Snapshot,diff:v19Diff,apply:v19Apply,describe:v19Describe,drop:v19Drop,pending:pendingCount};
})();
