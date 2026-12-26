/* flow-edit.js——【新增專案循環】：帶出最接近的步驟 → 直接改、長按拖曳 → 儲存（覆蓋原範本）／另存新專案
   資料只在按【儲存】或【另存新專案】並確認後才寫進〈流程表〉；步驟號、任務主表、範本與 Skill 的掛載由後台 flow 一次一起換 */
(()=>{
'use strict';
const host=document.createElement('div'),root=host.attachShadow({mode:'open'}),$=i=>root.getElementById(i),esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const KIND=['執行','選配','他人','等待'],TR=['單日到期','日期起跑循環','事件起跑循環'],TY=['遇到才開始','每週','每月','每月第N工作天','每季'],MT=['','每週','每月','每月第N工作天'];
const APPX=()=>window.APP,TASKS=()=>FULL.t||[],V=()=>window.V19;
const svg=(d,w=2)=>'<svg width="19" height="19" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="'+w+'" stroke-linecap="round" aria-hidden="true"><path d="'+d+'"/></svg>';
const I={plus:svg('M12 5v14M5 12h14',2.2),del:svg('M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5'),grip:'<svg width="16" height="20" viewBox="0 0 16 20" fill="currentColor" aria-hidden="true"><circle cx="5" cy="4" r="1.7"/><circle cx="11" cy="4" r="1.7"/><circle cx="5" cy="10" r="1.7"/><circle cx="11" cy="10" r="1.7"/><circle cx="5" cy="16" r="1.7"/><circle cx="11" cy="16" r="1.7"/></svg>'};
let uid=1,S=null,busy=false,ready=false;

/* ---------- 資料 ---------- */
const txt=x=>x==null?'':String(x);
const stepsOf=c=>APPX().steps.filter(s=>s.cat===c).sort((a,b)=>a.no-b.no);
const fieldsOf=s=>[s.name,txt(s.hrs),txt(s.wait),s.kind,s.wt||'',s.wdTxt||''];
const cats=()=>[...new Set(APPX().steps.map(s=>s.cat))];
const rulesOf=c=>APPX().rules.filter(r=>r.cat===c);
const isMonth=c=>rulesOf(c).some(r=>r.month);
/* 最近一次專案：有流程步驟的任務最多、開始日最新的那個 */
function lastProj(c){
 const g={};TASKS().forEach(t=>{if(t.cat===c&&t.p&&t.stp&&t.stp!==99&&!window.isSkipRow?.(t))(g[t.p]=g[t.p]||[]).push(t)});
 const a=Object.entries(g).filter(x=>x[1].length>1).map(([p,ts])=>({p,ts,s:ts.map(t=>t.s||'').sort().at(-1)})).sort((x,y)=>x.s<y.s?1:-1)[0];
 if(!a||isMonth(c))return null;
 const used={},def=Object.fromEntries(stepsOf(c).map(s=>[s.no,s]));
 return {p:a.p,rows:a.ts.sort((x,y)=>x.stp-y.stp||String(x.s).localeCompare(String(y.s))).map(t=>{const d=def[t.stp],f=d?fieldsOf(d):['','','0','執行','',''];f[0]=t.n.split('\n')[0].trim();const no=d&&!used[t.stp]?t.stp:null;used[t.stp]=1;return{no,f}})};
}
const norm=s=>s.toLowerCase().replace(/[\s\d·._\-—（）()【】\[\]\/／＞>]+/g,'');
const lcs=(a,b)=>{let m='';for(let i=0;i<a.length;i++)for(let j=i+m.length+1;j<=a.length;j++)if(b.includes(a.slice(i,j)))m=a.slice(i,j);else break;return m};
let LP={};
function rank(name){
 const n=norm(name);
 return cats().map(c=>{if(c===name.trim())return{c,s:99,why:'現有類別'};
  const l=LP[c]===undefined?(LP[c]=lastProj(c)):LP[c],nc=norm(c),a=lcs(n,nc),b=stepsOf(c).map(s=>lcs(n,norm(s.name))).sort((x,y)=>y.length-x.length)[0]||'',p=l?lcs(n,norm(l.p.split(/[（(]/)[0])):'';
  return{c,s:(a.length>1?a.length*2+a.length/nc.length:0)+(b.length>1?b.length*.8:0)+(p.length>1?p.length*.7:0),why:a.length>1?'名稱都有「'+a+'」':p.length>1?'上次專案有「'+p+'」':'步驟裡有「'+b+'」'};
 }).filter(x=>x.s>0).sort((x,y)=>y.s-x.s);
}
const cat=()=>S.src.slice(2);
function load(src){
 S.src=src;const c=cat(),blank=src==='n:';S.base=blank?[]:stepsOf(c).map(s=>({no:s.no,f:fieldsOf(s)}));
 const list=blank?[{no:null,f:['','','0','執行','','']}]:src[0]==='l'?LP[c].rows:S.base;
 S.rows=list.map(r=>({id:uid++,no:r.no,f:[...r.f],off:false}));
 const rs=blank?[]:rulesOf(c);S.month=!blank&&isMonth(c);S.nrule=rs.length;
 S.trig=rs.length===1&&!S.month?[rs[0].trig,rs[0].type,txt(rs[0].day)]:blank||!rs.length?['事件起跑循環','遇到才開始','']:null;
 S.trig0=JSON.stringify(S.trig);S.shape=JSON.stringify(S.rows.map(r=>[r.no,r.f]));S.touched=false;S.open=0;S.ren=null;
}
/* 改名：在專案名稱上點兩下，按【儲存】才一起換；S.ren＝新名稱，null＝沒有在改 */
const nameOf=x=>x.replace(/\s+/g,' ').trim(),newName=()=>S.ren==null||nameOf(S.ren)===cat()?'':nameOf(S.ren)||' ';
const badName=n=>!n.trim()?'請輸入專案名稱。':/[#|；;]/.test(n)?'名稱不能有 # | ；':cats().includes(n)||APPX().rules.some(r=>r.name===n)?'已經有「'+n+'」，請換一個名稱。':'';
function diff(){
 const b=new Map(S.base.map(r=>[r.no,r])),k=S.rows.map(r=>r.no),off=APPX().stepsOff||[];
 const add=S.rows.filter(r=>r.no==null||!b.has(r.no)),del=S.base.filter(r=>!k.includes(r.no)),chg=S.rows.filter(r=>b.has(r.no)&&b.get(r.no).f.join('\u0001')!==r.f.join('\u0001'));
 const o1=S.base.filter(r=>k.includes(r.no)).map(r=>r.no).join(),o2=k.filter(n=>b.has(n)).join();
 const ren=newName();return{ren,add,del,chg,mv:o1!==o2,tr:JSON.stringify(S.trig)!==S.trig0,any:!!(ren||add.length||del.length||chg.length||o1!==o2||JSON.stringify(S.trig)!==S.trig0)};
}
/* 舊號碼 → 新號碼（留下來的步驟） */
const remap=()=>Object.fromEntries(S.rows.map((r,i)=>[r.no,i+1]).filter(x=>x[0]!=='null'&&x[0]!=null));
/* 說明文字裡提到的「第 n 步」「類別#n」：只找這個流程自己的 SOP，和掛在這個流程的範本、Skill 說明 */
function mentions(map,only){
 const c=cat(),out=[],re=/第\s*(\d+)\s*步|#\s?(\d+)(?!\d)/g;
 const scan=(src,key,name,field,t)=>{
  t=txt(t);let m,k=-1;re.lastIndex=0;
  while(m=re.exec(t)){k++;const n=m[1]||m[2],to=map[n];if(to==null||String(to)===n)continue;
   if(m[2]&&!t.slice(0,m.index).trimEnd().endsWith(c))continue;
   out.push({src,key,name,field,k,from:m[0],to:m[0].replace(n,to),ctx:[t.slice(Math.max(0,m.index-14),m.index),t.slice(m.index+m[0].length,m.index+m[0].length+14)].map(x=>x.replace(/\s+/g,' '))})}
 };
 stepsOf(c).forEach(s=>{if(only&&map[s.no]==null)return;[['url','網址・路徑'],['step','步驟'],['prm','提示詞／指令'],['hand','交棒'],['ref','參考']].forEach(([p,f])=>scan('sop',c+'#'+s.no,s.name,f,s[p]))});
 if(only)return out;
 const on=l=>txt(l).split(/[；;\n]/).some(x=>x.trim().startsWith(c+'#'));
 (APPX().tpl||[]).forEach(t=>{if((t.links||[]).some(l=>l.cat===c)&&t.id){scan('tpl',t.id,t.name,'備註',t.note)}});
 (window.WM9?.S?.skills||[]).forEach(o=>{if(on(o['掛載步驟']))['用途說明','叫用提示詞','備註'].forEach(f=>scan('skill',o['Skill ID'],o['名稱'],f,o[f]))});
 return out;
}
/* 還沒寫進〈流程表〉的分工標籤（舊的分工表）跟著一起存，換號碼後才不會錯位 */
const execs=()=>{const o={new:['人類自行執行','']};if(S.src!=='n:')stepsOf(cat()).forEach(s=>{if(!s.exec&&window.WMAgent?.divide){const d=window.WMAgent.divide(s.cat,s.no);o[s.no]=[d.ai?'AI Agent 協作':'人類自行執行',d.scope]}});return o};
const pack=()=>S.rows.map(r=>({no:r.no,n:r.f[0].trim(),h:r.f[1].trim(),w:r.f[2].trim(),k:r.f[3],wt:r.f[4],wd:r.f[5].trim()}));
const basePack=()=>S.base.map(r=>({no:r.no,n:r.f[0],h:r.f[1],w:r.f[2],k:r.f[3],wt:r.f[4],wd:r.f[5]}));

/* ---------- 畫面 ---------- */
const CSS=`:host{all:initial}*{box-sizing:border-box;min-width:0}[hidden]{display:none!important}
#ov{--a:var(--ink,#85372f);--card:var(--surface,#fffcf7);--edge:var(--border,#e4d9ce);--dim:var(--text2,#6b5d55);--soft:color-mix(in srgb,var(--tab,#f5e4d9) 38%,var(--card));--ok:#2e5145;position:fixed;inset:0;z-index:8900;background:#2f2522a8;display:grid;place-items:center;padding:20px;font:16px/1.55 "PingFang TC","Microsoft JhengHei","Noto Sans CJK TC",sans-serif;color:var(--text,#393130)}
h2,h3,p{margin:0}button,input,select,textarea{font:inherit;color:inherit}button{cursor:pointer;touch-action:manipulation}button:focus-visible,input:focus-visible,select:focus-visible,textarea:focus-visible,summary:focus-visible{outline:2px solid var(--a);outline-offset:1px}
.b{min-height:44px;padding:8px 18px;border-radius:10px;border:1.5px solid var(--a);background:transparent;color:var(--a);font-weight:700}.b.p{background:var(--a);color:#fff}.b:hover{filter:brightness(.95)}.b:disabled{opacity:.45;cursor:default}.lk{border:0;background:none;color:var(--a);font-weight:700;font-size:14px;padding:4px 2px;min-height:32px}
small{font-size:13px;color:var(--dim)}
.app{container-type:inline-size;position:relative;width:min(1120px,100%);height:min(860px,100%);background:var(--card);border-radius:18px;display:flex;flex-direction:column;overflow:hidden;box-shadow:0 18px 60px #0005}
.top{display:flex;align-items:center;justify-content:space-between;padding:8px 10px 8px 20px;background:var(--a);color:#fff}.top h2{font-size:18px}.x{width:44px;height:44px;border:0;background:none;color:inherit;font-size:20px}
#side{padding:14px 20px 10px;display:grid;gap:8px 14px;grid-template-columns:1fr 1fr}label{font-size:14px;font-weight:700;display:block}.combo{position:relative}.trig,#better{grid-column:1/-1}
input,select,textarea{width:100%;min-height:44px;border:1.5px solid var(--edge);border-radius:9px;background:var(--card);padding:8px 11px;font-size:16px}
#pname.ren{border-color:var(--a);background:#FBE8BE;color:#4a3510}#renTip{font-weight:400}#renTip .lk{min-height:24px;padding:0 6px;font-size:13px}
#sug{position:absolute;z-index:6;top:100%;left:0;right:0;background:var(--card);border:1.5px solid var(--a);border-radius:10px;max-height:260px;overflow:auto;box-shadow:0 10px 24px #0003}#sug p{padding:8px 12px}#sug button{display:flex;justify-content:space-between;gap:10px;width:100%;min-height:44px;padding:8px 12px;border:0;background:none;text-align:left}#sug button:hover,#sug button:focus{background:var(--soft)}
#better{background:#FBE8BE;color:#4a3510;border-radius:9px;padding:6px 6px 6px 12px;display:flex;flex-wrap:wrap;gap:4px 10px;align-items:center;justify-content:space-between;font-size:14px}#better .b{padding:4px 12px;min-height:36px}
.trig summary{font-size:14px;cursor:pointer;min-height:26px;color:var(--a);font-weight:700}.f3{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;padding-top:4px}
#list{flex:1;min-height:0;overflow:auto;padding:0 20px 14px;position:relative;overscroll-behavior:contain}
.g{display:grid;grid-template-columns:36px 52px minmax(0,1fr) 88px 88px 100px 48px;align-items:center;gap:4px;padding-inline:4px}.m .g{grid-template-columns:36px 52px minmax(0,1fr) 78px 78px 88px 150px 110px 48px}
.hdr{font-size:13px;font-weight:700;color:var(--dim);padding:8px 24px;border-block:1px solid var(--edge);background:var(--soft)}.hdr span{padding-left:8px}.hdr span:nth-child(2){padding:0;text-align:center}
.row{background:var(--card);border-bottom:1px solid var(--edge);position:relative;-webkit-user-select:none;user-select:none;-webkit-touch-callout:none;touch-action:pan-y}
.row.drag{z-index:5;box-shadow:0 12px 26px #0004;border:1.5px solid var(--a);border-radius:10px;background:var(--soft);cursor:grabbing}
.row input,.row textarea{user-select:text;-webkit-user-select:text}.row textarea{resize:none;display:block;line-height:1.45;field-sizing:content}
.t{border:0;background:none;text-align:left;min-height:44px;padding:6px 8px;border-radius:7px;width:100%;overflow-wrap:anywhere}.t:hover{background:var(--soft)}.t.e{color:#8b6f62}
.no{font-weight:800;color:var(--a);text-align:center;font-variant-numeric:tabular-nums}.new .no::after{content:"新";display:block;font-size:12px;color:var(--ok)}.grip{border:0;background:none;color:#8d786c;cursor:grab;width:36px;min-height:44px;display:grid;place-items:center;touch-action:none;padding:0}
.act{align-self:stretch;display:grid;grid-template-rows:1fr 1fr;border-left:1px solid var(--edge)}.act button{width:100%;min-height:33px;border:0;background:none;display:grid;place-items:center;padding:0}.del{color:#9a3328}.del:hover{background:#f8e1dc}.plus{color:var(--ok);border-top:1px solid var(--edge)!important}.plus:hover{background:#dce6df}
.lab{display:none}.more{grid-column:3/-2;padding:0 0 6px 8px}
#off{margin:12px 0;font-size:14px}#off summary{cursor:pointer;color:var(--dim);font-weight:700}#off div{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:4px 8px;border-bottom:1px solid var(--edge)}
.foot{display:flex;gap:10px;align-items:center;justify-content:flex-end;padding:12px 20px;border-top:1px solid var(--edge);background:var(--soft)}.foot small{margin-right:auto}
@container(max-width:700px){#side{grid-template-columns:1fr;padding:10px 12px 6px;gap:6px}#list{padding-inline:10px}.hdr{display:none}.f3{grid-template-columns:1fr 1fr}
.g.row,.m .g.row{grid-template-columns:32px 26px 1.15fr 1.1fr .8fr 44px;padding-block:2px;gap:0 2px}.g .grip{width:32px}.g .nm{grid-column:3/6}.g .nm .t{font-weight:700}.g .act{grid-row:1/4;grid-column:6}.act button{min-height:40px}.g .c{grid-row:2}.g .c1{grid-column:3}.g .c2{grid-column:4}.g .c3{grid-column:5}.g .c4{grid-row:3;grid-column:3/5}.g .c5{grid-row:3;grid-column:5}.c .t{font-size:13px;min-height:32px;padding:0 0 0 8px;white-space:nowrap}.lab{display:inline;color:var(--dim)}
.g.open{grid-template-columns:32px 26px 1fr 1fr 1.05fr 44px;padding-block:6px}.open .lab{display:block;font-size:13px;padding-left:2px}.open .c input,.open .c select{padding:6px 4px}.more{grid-column:3/6}
.foot{padding:10px 12px;flex-wrap:wrap}.foot small{width:100%;margin:0}.foot .b{flex:1;padding-inline:8px}}
@media(max-width:760px){#ov{padding:0}.app{height:100%;border-radius:0}.top{padding-top:max(8px,env(safe-area-inset-top))}.foot{padding-bottom:max(10px,env(safe-area-inset-bottom))!important}}
#veil{position:absolute;inset:0;background:#2f2522a0;z-index:20;display:grid;place-items:center;padding:16px}.dlg{background:var(--card);border-radius:16px;padding:20px;width:min(560px,100%);max-height:100%;overflow:auto;display:grid;gap:12px}.dlg h3{font-size:19px;color:var(--a)}.dlg ul{margin:0;padding-left:1.2em}.dlg li{overflow-wrap:anywhere}.ac{display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;position:sticky;bottom:-20px;background:var(--card);padding:8px 0}.ck{display:flex;gap:10px;align-items:center;font-weight:400;min-height:42px;border-top:1px solid var(--edge);overflow-wrap:anywhere;line-height:1.4;font-size:15px}.ck input{width:20px;min-height:20px;height:20px;flex:none;accent-color:var(--a)}.ck mark{background:#FBE8BE;color:#4a3510;border-radius:3px;padding:0 2px}.err{color:#9a2a1e;font-weight:700;font-size:14px}.box{border:1px solid var(--edge);border-radius:10px;padding:8px 12px}.box summary{cursor:pointer;font-weight:700}
#toast{position:absolute;z-index:30;left:50%;bottom:96px;transform:translateX(-50%);background:#393130;color:#fff;border-radius:10px;padding:10px 16px;width:max-content;max-width:90%;font-size:15px}#toast:empty{display:none}.wait{opacity:.6;pointer-events:none}`;
function build(){
 root.innerHTML='<style>'+CSS+'</style><div id="ov"><div class="app" id="app" role="dialog" aria-modal="true" aria-labelledby="ttl"><div class="top"><h2 id="ttl">新增專案循環</h2><button class="x" id="close" aria-label="關閉">✕</button></div>'
 +'<div id="side"><div class="combo"><label for="pname">專案<small id="renTip"></small></label><input id="pname" autocomplete="off" placeholder="輸入名稱，或選一個現有類別"><div id="sug" hidden></div></div><div id="match"></div><div id="better" hidden></div><details class="trig"><summary id="trigS"></summary><div class="f3" id="trigF"></div></details></div>'
 +'<div class="hdr g" id="hdr"></div><div id="list"></div><div class="foot"><small id="sum"></small><button class="b" id="saveAs">另存新專案</button><button class="b p" id="save">儲存</button></div><div id="veil" hidden></div><div id="toast" role="status"></div></div></div>';
 wire();ready=true;
}
const label=s=>s[0]==='l'?'最近一次專案　'+LP[s.slice(2)].p:s==='n:'?'空白步驟':s.slice(2),opt=s=>'<option value="'+esc(s)+'"'+(s===S.src?' selected':'')+'>'+esc(label(s))+'</option>';
function drawRen(){const on=S.ren!=null,c=S.src==='n:'?'':cat();$('renTip').innerHTML=on?'　正在改名，原名「'+esc(c)+'」 <button type="button" class="lk" data-unren>取消</button>':c&&S.name.trim()===c?'　點兩下可以改名':'';$('pname').classList.toggle('ren',on)}
function drawTop(){
 drawRen();
 const r=rank(S.name).slice(0,3),why=r.find(x=>x.c===cat())?.why;for(const x of r)if(LP[x.c]===undefined)LP[x.c]=lastProj(x.c);
 $('match').innerHTML='<label for="tplSel">帶入範本'+(why&&S.src[0]==='t'?'　<small>'+esc(why)+'</small>':'')+'</label><select id="tplSel">'+(r.length?'<optgroup label="最接近">'+r.map(x=>opt('t:'+x.c)+(LP[x.c]?opt('l:'+x.c):'')).join('')+'</optgroup>':'')+'<optgroup label="全部類別">'+cats().filter(c=>!r.some(x=>x.c===c)).map(c=>opt('t:'+c)).join('')+opt('n:')+'</optgroup></select>';
 const b=r[0],sh=b&&b.c!==cat()&&S.touched&&b.s>2;$('better').hidden=!sh;if(sh)$('better').innerHTML='<span>「'+esc(b.c)+'」更接近，已改的內容會被換掉</span><button class="b" data-src="'+esc('t:'+b.c)+'">換成這份</button>';
 $('trigS').textContent='什麼時候開始：'+(S.trig?S.trig[1]+(S.trig[2]?' '+S.trig[2]:''):S.month?'整月循環，照每一步的日期':'沿用現有 '+S.nrule+' 條規則');
 $('trigF').innerHTML=S.trig?[['觸發型態',TR],['週期類型',TY]].map(([l,o],i)=>'<label>'+l+'<select id="tr'+i+'" data-tr="'+i+'">'+o.map(x=>'<option'+(x===S.trig[i]?' selected':'')+'>'+x+'</option>').join('')+'</select></label>').join('')+'<label>週幾/每月幾號<input id="tr2" data-tr="2" inputmode="numeric" value="'+esc(S.trig[2])+'"'+(S.trig[1]==='遇到才開始'?' disabled':'')+'></label>':'<small style="grid-column:1/-1">'+(S.month?'要改日期，直接改下面每一步的「週幾/每月幾號」。':'這個類別有多條規則，維持不變。')+'</small>';
 $('app').classList.toggle('m',S.month);$('hdr').innerHTML='<span></span><span>步驟號</span><span>步驟名稱</span><span>預估工時</span><span>等待天數</span><span>節點類型</span>'+(S.month?'<span>週期類型</span><span>週幾/每月幾號</span>':'')+'<span></span>';
}
const LAB=['步驟名稱','預估工時','等待天數','節點類型','週期類型','週幾/每月幾號'];
const inp=(r,i)=>'<input id="f'+r.id+'_'+i+'" data-f="'+i+'" inputmode="'+(i===5?'text':'decimal')+'" aria-label="'+LAB[i]+'" value="'+esc(r.f[i])+'">';
const sel=(r,i,o)=>'<select id="f'+r.id+'_'+i+'" data-f="'+i+'" aria-label="'+LAB[i]+'">'+o.map(k=>'<option value="'+k+'"'+(k===r.f[i]?' selected':'')+'>'+(k||'—')+'</option>').join('')+'</select>';
function rowHTML(r,i){
 const o=r.id===S.open,c=(k,h)=>'<span class="c c'+k+'">'+(o?'<span class="lab">'+LAB[k]+'</span>'+h:'<button class="t" data-e="'+k+'">'+(k===1||k===2||k===5?'<span class="lab">'+LAB[k]+' </span>':'')+esc(r.f[k]||'–')+'</button>')+'</span>';
 const nm=o?'<textarea id="f'+r.id+'_0" data-f="0" rows="1" aria-label="步驟名稱" placeholder="輸入步驟名稱">'+esc(r.f[0])+'</textarea>':'<button class="t'+(r.f[0]?'':' e')+'" data-e="0">'+esc(r.f[0]||'點這裡輸入步驟名稱')+'</button>';
 return'<div class="g row'+(o?' open':'')+(r.no==null?' new':'')+'" data-id="'+r.id+'"><button class="grip" aria-label="拖曳排序，也可按上下鍵">'+I.grip+'</button><span class="no">'+(i+1)+'</span><span class="nm">'+nm+'</span>'+c(1,inp(r,1))+c(2,inp(r,2))+c(3,sel(r,3,KIND))+(S.month?c(4,sel(r,4,MT))+c(5,inp(r,5)):'')
  +'<span class="act"><button class="del" aria-label="刪除 '+esc(r.f[0]||'空白子任務')+'">'+I.del+'</button><button class="plus" aria-label="在第 '+(i+1)+' 步下方新增子任務">'+I.plus+'</button></span>'+(o&&r.no!=null&&S.base.some(b=>b.no===r.no)?'<span class="more"><button class="lk" data-sop="'+r.no+'">看這一步的 SOP、範本、Skill ↗</button></span>':'')+'</div>';
}
const offs=()=>S.src==='n:'?[]:(APPX().stepsOff||[]).filter(s=>s.cat===cat()&&!S.rows.some(r=>r.no===s.no));
function drawList(focus){
 const L=$('list'),y=L.scrollTop,of=offs();
 L.innerHTML=S.rows.map(rowHTML).join('')+(S.rows.length?'':'<button class="b" id="add" style="width:100%;margin-top:12px">＋ 新增子任務</button>')+(of.length?'<details id="off"><summary>已停用 '+of.length+' 個步驟</summary>'+of.map(s=>'<div><span>'+esc(s.name)+'</span><button class="lk" data-back="'+s.no+'">恢復</button></div>').join('')+'</details>':'');
 L.scrollTop=y;
 if(focus!=null){const e=$('f'+S.open+'_'+focus);if(e){e.focus({preventScroll:true});if(e.setSelectionRange)try{e.setSelectionRange(e.value.length,e.value.length)}catch{}e.closest('.row').scrollIntoView({block:'nearest'})}}
 sum();
}
function sum(){const d=diff(),p=[d.ren&&'名稱已改',d.add.length&&'新增 '+d.add.length,d.del.length&&'刪除 '+d.del.length,d.chg.length&&'修改 '+d.chg.length,d.mv&&'順序已調整',d.tr&&'開始時間已改'].filter(Boolean);
 $('sum').textContent=S.src==='n:'?'共 '+S.rows.length+' 步，用【另存新專案】存成新的一份':'共 '+S.rows.length+' 步'+(p.length?'，'+(S.src[0]==='l'?'和原範本比：':'')+p.join('、'):'，還沒有修改');$('save').disabled=S.src==='n:'||!d.any}
const draw=()=>{$('pname').value=S.name;drawTop();drawList()};
let tt;const toast=(m,ms=4500)=>{$('toast').textContent=m;clearTimeout(tt);tt=setTimeout(()=>$('toast').textContent='',ms)};
const touch=()=>{S.touched=true;sum()};

/* ---------- 確認視窗 ---------- */
let back;
function ask(h,ok){$('toast').textContent='';back=root.activeElement;$('veil').innerHTML='<div class="dlg" role="dialog" aria-modal="true" aria-labelledby="dt">'+h+'</div>';$('veil').hidden=false;const n=$('veil').querySelector('[data-no]');n.onclick=()=>{if(!busy)shut()};$('veil').querySelector('[data-ok]').onclick=ok;($('veil').querySelector('input[data-first]')||n).focus()}
function shut(){$('veil').hidden=true;$('veil').innerHTML='';if(back?.isConnected)back.focus()}
const ac=(t,no='取消')=>'<div class="ac"><button class="b" data-no>'+no+'</button><button class="b p" data-ok>'+t+'</button></div>';
function bad(){
 const bn=diff().ren&&badName(newName());if(bn){toast(bn);$('pname').focus();return true}
 if(!S.rows.length){toast('至少要有一個子任務');return true}
 for(const [i,r] of S.rows.entries()){
  const at=!r.f[0].trim()?[0,'還沒有步驟名稱']:[1,2].filter(k=>r.f[k].trim()&&!(+r.f[k]>=0)).map(k=>[k,'的'+LAB[k]+'要填數字'])[0]||(S.month&&!r.f[5].trim()?[5,'還沒填週幾/每月幾號']:S.month&&!r.f[4]?[4,'還沒選週期類型']:null);
  if(at){S.open=r.id;drawList(at[0]);toast('第 '+(i+1)+' 步'+at[1]);return true}
 }
 return false;
}
function del(id){
 const r=S.rows.find(x=>x.id===id);
 ask('<h3 id="dt">刪除這個子任務？</h3><p>第 '+(S.rows.indexOf(r)+1)+' 步「'+esc(r.f[0]||'未命名')+'」</p><small>按下【儲存】之前，原範本都不會變。</small>'+ac('刪除'),()=>{S.rows=S.rows.filter(x=>x!==r);if(S.open===id)S.open=0;shut();drawList();touch()});
}
const fixBox=m=>m.length?'<details class="box" open><summary>說明文字裡的步驟號也一起換（'+m.length+' 處）</summary>'+m.map((x,i)=>'<label class="ck"><input type="checkbox" checked data-fix="'+i+'"><span>'+esc(x.ctx[0])+'<mark>'+esc(x.from)+' → '+esc(x.to)+'</mark>'+esc(x.ctx[1])+'<br><small>'+esc(x.name+'・'+x.field)+'</small></span></label>').join('')+'</details>':'';
const ticked=m=>[...$('veil').querySelectorAll('[data-fix]:checked')].map(e=>m[+e.dataset.fix]).map(({src,key,field,k,from,to})=>({src,key,field,k,from,to}));
async function send(data,done){
 if(busy)return;busy=true;$('veil').firstChild.classList.add('wait');const b=$('veil').querySelector('[data-ok]'),t=b.textContent;b.textContent='寫入並核對中…';
 let r;try{r=await V().api('flow',data)}catch(e){r={ok:false,err:'server',msg:e.message}}
 busy=false;
 if(!r?.ok){$('veil').firstChild?.classList.remove('wait');b.textContent=t;let e=$('veil').querySelector('.err');if(!e){e=document.createElement('p');e.className='err';b.parentNode.before(e)}e.hidden=false;e.textContent=r?.err==='bad_op'?'後台還沒更新到新版，請先部署 Apps Script。':(r?.msg||V().errText(r));return}
 done(r);
}
/* 存好後重新讀取，等新資料進來再做下一步 */
function reload(then){const o=APPX().steps;V().reload();let n=0;const t=setInterval(()=>{if(APPX().steps!==o){clearInterval(t);LP={};then&&setTimeout(then,150)}else if(++n>200)clearInterval(t)},150)}
const KEEP=['季活動','定期舊客','獎品寄送','DM製作'];
/* 這台裝置記的「不再詢問」也換成新名稱，改名後才不會又跳出來 */
function skips(a,b){try{const k='v9GenSkip',v=JSON.parse(localStorage.getItem(k)||'[]'),R=rulesOf(a).map(r=>r.name).filter(n=>n.startsWith(a));localStorage.setItem(k,JSON.stringify(v.map(x=>{const n=R.find(n=>String(x).startsWith(n+'|'));return n?b+n.slice(a.length)+x.slice(n.length):x})))}catch{}}
function save(){
 if(bad())return;
 const d=diff(),c=cat(),map=remap(),m=mentions(map),L=[d.ren&&'專案名稱：「'+c+'」改成「'+d.ren+'」',d.add.length&&'新增：'+d.add.map(r=>r.f[0]).join('、'),d.del.length&&'刪除：'+d.del.map(r=>r.f[0]).join('、'),d.chg.length&&'修改：'+d.chg.map(r=>r.f[0]).join('、'),d.mv&&'步驟順序已調整',d.tr&&'開始時間已改'].filter(Boolean);
 const P=window.V17F.instances().filter(i=>i.cat===c&&!i.ch.closed&&i.tasks.some(t=>t.st!=='已完成'&&t.st!=='暫停')).map(i=>i.name),need=d.add.length||d.del.length,shift=S.base.some(r=>map[r.no]!=null&&map[r.no]!==r.no),nt=TASKS().filter(t=>t.cat===c&&map[t.stp]!=null&&map[t.stp]!==t.stp).length;
 ask('<h3 id="dt">覆蓋「'+esc(c)+'」原範本？</h3><ul>'+L.map(x=>'<li>'+esc(x)+'</li>').join('')+(d.ren?'<li>'+TASKS().filter(t=>t.cat===c).length+' 筆子任務的類別、範本和 Skill 的掛載一起換；已經排好的專案，名稱不變</li>'+KEEP.filter(k=>c.includes(k)&&!d.ren.includes(k)).map(k=>'<li><b>建議保留「'+k+'」這幾個字</b>，系統靠它提醒你附上活動文件</li>').join(''):'')+(shift?'<li>步驟號會跟著新順序改，'+nt+' 筆子任務、範本和 Skill 的掛載一起換</li>':'')+'</ul>'
  +(need&&P.length?'<div><b>新增、刪除的步驟，也套用到進行中的專案嗎？</b><br><small>不勾就照原本的步驟做完。勾了：刪除的步驟還沒動過會標成略過，已經開始的保留；新增的步驟等你排日期。</small>'+P.map((p,i)=>'<label class="ck"><input type="checkbox" data-pj="'+i+'"><span>'+esc(p)+'</span></label>').join('')+'</div>':'')+fixBox(m)+ac('確認覆蓋'),()=>{
  const ap=[...$('veil').querySelectorAll('[data-pj]:checked')].map(e=>P[+e.dataset.pj]);
  send({do:d.ren?'rename':'save',...(d.ren?{name:d.ren}:{}),cat:c,base:basePack(),steps:pack(),rule:d.tr?S.trig:null,apply:ap,fixes:ticked(m),exec:execs()},()=>{if(d.ren)skips(c,d.ren);leave();reload(()=>V().toast((d.ren?'已改名為「'+d.ren+'」':'已更新「'+c+'」')+(ap.length?'，並套用到 '+ap.length+' 個進行中專案':''),5000))});
 });
}
function saveAs(){
 if(bad())return;
 /* 固定週期的規則不跟著複製，不然每個月會提醒兩次；自己改過開始時間才照改的 */
 const rule=S.trig&&JSON.stringify(S.trig)!==S.trig0?[...S.trig]:['事件起跑循環','遇到才開始',''];
 const src=S.src==='n:'?'':cat(),map=remap(),m=src?mentions(map,true):[],nm=nameOf(S.ren??S.name);
 ask('<h3 id="dt">另存新專案</h3><div><label for="nn">專案</label><input id="nn" data-first maxlength="60" value="'+esc(cats().includes(nm)?'':nm)+'"></div><p class="err" hidden></p><small>存成一份新的步驟表，共 '+S.rows.length+' 步。'+(src?'「'+esc(src)+'」原範本不動，SOP、範本和 Skill 會一起帶過去。':'')+'什麼時候開始：'+esc(rule[1]+(rule[2]?' '+rule[2]:''))+'。</small>'+fixBox(m)+ac('另存新專案'),()=>{
  const n=$('nn').value.replace(/\s+/g,' ').trim(),e=$('veil').querySelector('.err'),no=t=>{e.hidden=false;e.textContent=t;$('nn').focus()};
  const bn=badName(n);if(bn)return no(bn);
  send({do:'new',name:n,src,steps:pack(),rule,fixes:ticked(m),exec:execs()},()=>{leave();reload(()=>{V().toast('已另存「'+n+'」，原範本沒有變動',5000);if(rule[1]==='遇到才開始')startAsk(n)})});
 });
}
/* 另存之後：要現在開始嗎？ */
function startAsk(n){
 const d=new Date(),t=[d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-');
 show();$('app').style.cssText='background:none;box-shadow:none;height:100%';for(const e of $('app').children)if(e.id!=='veil')e.hidden=true;$('veil').style.background='none';
 ask('<h3 id="dt">「'+esc(n)+'」要現在開始嗎？</h3><p>選日期就會排入第一步，後面的步驟照工時和等待天數推測。</p><div><label for="sd">開始日</label><input id="sd" type="date" value="'+t+'"></div><small>排入後記得按右上角【儲存】，才會寫進試算表。</small>'+ac('排入第一步','先不用'),()=>{const v=$('sd').value;if(!v)return;leave();window.FLOWAPI.startRule(n,v)});
 $('veil').querySelector('[data-no]').onclick=leave;
}

/* ---------- 開關 ---------- */
function show(){build();document.body.appendChild(host);document.documentElement.style.overflow='hidden'}
function leave(){host.remove();document.documentElement.style.overflow='';S=null}
function open(name=''){
 if(!window.WM9?.editing?.()&&V()?.state().mode!=='edit')return;
 if(V().state().pending?.total)return V().toast('還有未儲存的任務變更，請先按【儲存】，再改流程',5000);
 LP={};S={name,open:0};load(name&&cats().includes(name)?'t:'+name:'n:');show();draw();$('pname').focus();
}
function closeAsk(){if(busy)return;if(S?.touched)ask('<h3 id="dt">離開並放棄修改？</h3><p>還沒儲存的修改會消失。</p>'+ac('放棄修改','繼續編輯'),leave);else leave()}
function swap(s){const go=()=>{shut();load(s);drawTop();drawList();$('list').scrollTop=0};if(s===S.src)return drawTop();if(S.touched)ask('<h3 id="dt">換一份範本？</h3><p>目前改過的內容會被換掉。</p>'+ac('換範本'),go);else go()}
function rename(){if(S.ren!=null||S.src==='n:'||S.name.trim()!==cat())return;if(cat()==='其他·臨時交辦')return toast('這個名稱是 AI 交辦固定要用的，不能改');S.ren=cat();$('sug').hidden=true;drawRen();const i=$('pname');i.focus();setTimeout(()=>{if(S?.ren===i.value)i.setSelectionRange(i.value.length,i.value.length)},0)}
function unren(){S.ren=null;S.touched=diff().any;$('pname').value=S.name;drawRen();sum()}
function sug(){const r=rank(S.name).map(x=>x.c),q=S.name.trim(),all=[...r,...cats().filter(c=>!r.includes(c))];$('sug').innerHTML=(q&&!r.length?'<p><small>沒有相近的範本，可以從下面選一個，或用空白步驟開始。</small></p>':'')+all.slice(0,q&&r.length?5:40).map(c=>'<button data-c="'+esc(c)+'">'+esc(c)+'<small>'+stepsOf(c).length+' 步</small></button>').join('');$('sug').hidden=false}
const add=i=>{const r={id:uid++,no:null,f:['','','0','執行',S.month?'每月':'','']};S.rows.splice(i,0,r);S.open=r.id;drawList(0);touch()};
let D=null,ate=0;
function wire(){
 const L=$('list');
 $('close').onclick=closeAsk;$('save').onclick=save;$('saveAs').onclick=saveAs;
 $('pname').onfocus=()=>{if(S.ren==null)sug()};$('pname').oninput=e=>{if(S.ren!=null){S.ren=e.target.value;return touch()}S.name=e.target.value;sug();if(!S.touched){const b=rank(S.name)[0],t=b?'t:'+b.c:'n:';if(t!==S.src){load(t);drawList()}}drawTop()};
 let tap=0;$('pname').addEventListener('pointerup',e=>{const n=Date.now();if(n-tap<450){tap=0;rename()}else tap=n});
 $('pname').onkeydown=e=>{if(S.ren!=null){if(e.key==='Enter'&&!e.isComposing)e.target.blur();if(e.key==='Escape'&&!e.isComposing){e.stopPropagation();unren()}return}if((e.key==='Enter'&&!e.isComposing)||e.key==='Escape'){if(e.key==='Escape'&&$('sug').hidden)return;e.stopPropagation();$('sug').hidden=true}if(e.key==='ArrowDown'){e.preventDefault();$('sug').querySelector('button')?.focus()}};
 $('sug').onclick=e=>{const b=e.target.closest('[data-c]');if(!b)return;S.name=b.dataset.c;$('pname').value=S.name;$('sug').hidden=true;swap('t:'+S.name)};
 $('sug').onkeydown=e=>{const b=root.activeElement;if(e.key==='ArrowDown'){e.preventDefault();b.nextElementSibling?.focus()}if(e.key==='ArrowUp'){e.preventDefault();(b.previousElementSibling?.matches('button')?b.previousElementSibling:$('pname')).focus()}};
 $('side').addEventListener('click',e=>{if(e.target.closest('[data-unren]')){e.preventDefault();return unren()}const b=e.target.closest('[data-src]');if(b)swap(b.dataset.src)});
 $('side').addEventListener('change',e=>{if(e.target.id==='tplSel'){const v=e.target.value;e.target.value=S.src;swap(v)}});
 $('trigF').addEventListener('input',e=>{const i=e.target.dataset.tr;if(i==null)return;S.trig[i]=e.target.value;if(S.trig[1]==='遇到才開始'&&i==='1'||S.trig[0]==='事件起跑循環'&&i==='0')S.trig=['事件起跑循環','遇到才開始',''];else if(i==='1'&&S.trig[0]==='事件起跑循環')S.trig[0]='日期起跑循環';else if(i==='0'&&S.trig[1]==='遇到才開始')S.trig[1]='每月';touch();if(e.target.tagName==='SELECT')drawTop()});
 $('ov').addEventListener('pointerdown',e=>{if(!e.target.closest('.combo'))$('sug').hidden=true});
 $('ov').addEventListener('keydown',e=>{e.stopPropagation();if(e.key==='Escape'&&!e.isComposing){if(!$('veil').hidden){if(!busy)$('veil').querySelector('[data-no]').click()}else if(S?.open){S.open=0;drawList()}else closeAsk()}
  if(e.key==='Tab'){const box=$('veil').hidden?$('app'):$('veil'),f=[...box.querySelectorAll('button,input,select,textarea,summary')].filter(x=>!x.disabled&&x.offsetParent),i=f.indexOf(root.activeElement);if(e.shiftKey?i<=0:i===f.length-1){e.preventDefault();f[e.shiftKey?f.length-1:0]?.focus()}}});
 L.addEventListener('click',e=>{
  if(Date.now()-ate<80)return;const r=e.target.closest('.row'),id=r&&+r.dataset.id;
  if(e.target.closest('.plus'))return add(S.rows.findIndex(q=>q.id===id)+1);if(e.target.closest('#add'))return add(0);if(e.target.closest('.del'))return del(id);
  const bk=e.target.closest('[data-back]');if(bk){const s=APPX().stepsOff.find(x=>x.cat===cat()&&x.no===+bk.dataset.back);let i=S.rows.findIndex(x=>x.no!=null&&x.no>s.no);if(i<0)i=S.rows.length;S.rows.splice(i,0,{id:uid++,no:s.no,f:fieldsOf(s)});drawList();touch();return toast('已放回第 '+(i+1)+' 步，按【儲存】才會生效')}
  const sp=e.target.closest('[data-sop]');if(sp)return window.WM9.openDb('sop',{cat:cat()});
  const t=e.target.closest('.t');if(t){S.open=id;return drawList(+t.dataset.e)}
  if(r&&id!==S.open&&!e.target.closest('.grip')){S.open=id;return drawList(0)}if(!r&&S.open&&!e.target.closest('#off')){S.open=0;drawList()}
 });
 L.addEventListener('input',e=>{const i=e.target.dataset.f;if(i==null)return;S.rows.find(r=>r.id===S.open).f[i]=e.target.value.replace(/\n/g,'');touch()});
 L.addEventListener('keydown',e=>{
  if(e.target.dataset.f&&e.key==='Enter'&&!e.isComposing){e.preventDefault();const id=S.open;S.open=0;drawList();L.querySelector('[data-id="'+id+'"] .t').focus();return}
  if(e.target.closest('.grip')&&/^Arrow(Up|Down)$/.test(e.key)){e.preventDefault();const id=+e.target.closest('.row').dataset.id,i=S.rows.findIndex(r=>r.id===id),j=i+(e.key==='ArrowUp'?-1:1);if(j<0||j>=S.rows.length)return;S.rows.splice(j,0,...S.rows.splice(i,1));drawList();touch();const g=L.querySelector('[data-id="'+id+'"] .grip');g.focus();g.scrollIntoView({block:'nearest'})}
 });
 /* 長按拖曳：按住 0.35 秒開始；滑鼠按住六點把手可以直接拖 */
 L.addEventListener('pointerdown',e=>{const r=e.target.closest('.row');if(!r||e.button||D||e.target.closest('input,textarea,select,.act,.lk'))return;D={r,x:e.clientX,y:e.clientY,cy:e.clientY,pid:e.pointerId,on:false};D.t=setTimeout(lift,e.target.closest('.grip')&&e.pointerType==='mouse'?0:350)});
 L.addEventListener('touchmove',e=>{if(D?.on)e.preventDefault()},{passive:false});L.addEventListener('contextmenu',e=>{if(D)e.preventDefault()});
}
function lift(){if(!D)return;D.on=true;D.off=D.cy-D.r.getBoundingClientRect().top;D.r.classList.add('drag');try{$('list').setPointerCapture(D.pid)}catch{}navigator.vibrate?.(12);D.raf=requestAnimationFrame(tick)}
function place(){
 const L=$('list'),r=D.r,h=r.offsetHeight,mid=D.cy-D.off+h/2,rows=[...L.querySelectorAll('.row')],i=rows.indexOf(r),B=k=>rows[k].getBoundingClientRect();let j=i;
 while(j>0&&mid<B(j-1).top+B(j-1).height/2)j--;while(j<rows.length-1&&mid>B(j+1).top+B(j+1).height/2)j++;
 if(j!==i){if(j<i)rows[j].before(r);else rows[j].after(r);[...L.querySelectorAll('.row')].forEach((x,k)=>x.querySelector('.no').textContent=k+1)}
 r.style.transform='';const b=L.getBoundingClientRect(),top=r.getBoundingClientRect().top;r.style.transform='translateY('+(Math.min(b.bottom-h/2,Math.max(b.top-h/2,D.cy-D.off))-top)+'px)';
}
function tick(){if(!D?.on)return;const L=$('list'),b=L.getBoundingClientRect(),z=56;if(D.cy<b.top+z)L.scrollTop-=Math.min(14,(b.top+z-D.cy)/4);else if(D.cy>b.bottom-z)L.scrollTop+=Math.min(14,(D.cy-b.bottom+z)/4);place();D.raf=requestAnimationFrame(tick)}
function drop(){if(!D)return;clearTimeout(D.t);cancelAnimationFrame(D.raf);const d=D;D=null;if(!d.on||!S)return;ate=Date.now();const ids=[...$('list').querySelectorAll('.row')].map(x=>+x.dataset.id),was=S.rows.map(r=>r.id).join();S.rows.sort((a,b)=>ids.indexOf(a.id)-ids.indexOf(b.id));drawList();if(was!==ids.join())touch()}
addEventListener('pointermove',e=>{if(!D||e.pointerId!==D.pid)return;D.cy=e.clientY;if(!D.on&&Math.hypot(e.clientX-D.x,e.clientY-D.y)>8){clearTimeout(D.t);D=null}});
addEventListener('pointerup',e=>{if(D&&e.pointerId===D.pid)drop()});addEventListener('pointercancel',e=>{if(D&&e.pointerId===D.pid)drop()});addEventListener('blur',drop);
document.addEventListener('click',e=>{if(e.target.closest?.('[data-flowedit]'))open()});
window.FlowEdit={open,isOpen:()=>host.isConnected};
})();
