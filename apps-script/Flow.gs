/* Flow.gs（v21）——新增專案循環（含專案改名）、分工標籤、跨專案任務包。要排在 Code.gs 後面；Code.gs 不用改。
   存檔時〈流程表〉的列順序和步驟號一起變成 1、2、3，並同時更新任務主表、範本庫、Skill庫、Agent 協作、操作紀錄、帳密的步驟號；
   每一個寫入都記下原值，出錯或核對不符就全部還原。停用的步驟留在原位，步驟號＝前一步＋0.1。 */
CFG.CORE.splice(3, 0, '停用步驟');
L9.KIND.flow = '流程';
OLD_['循環步驟表'] = function () {
  var H = ['類別', '步驟號', '名稱', '對照鍵（勿動）', '預估工時', '等待天數', '節點類型', '網址・路徑', '步驟', '提示詞／指令', '交棒', '參考', '週期類型', '週幾/每月幾號', '執行者', '協作範圍', '不套用的專案'];
  return flGrid_(H, false);
};
OLD_['停用步驟'] = function () { return flGrid_(['類別', '步驟號', '名稱', '預估工時', '等待天數', '節點類型', '週期類型', '週幾/每月幾號'], true); };
function flGrid_(H, off) {
  return [H.map(function (h) { return h === '名稱' ? '步驟名稱' : h; })].concat(objs_(raw_('流程表'), ['列別', '步驟號'])
    .filter(function (o) { return o['列別'] === '步驟' && !!String(o['停用']).trim() === off; }).map(function (o) { return H.map(function (h) { return o[h] == null ? '' : o[h]; }); }));
}
API.flow = function (req, who) { needEdit_(who); var lock = LockService.getScriptLock(); lock.waitLock(30000); try { return flow_(req, who); } finally { lock.releaseLock(); } };
var wkFlow0_ = wkFlow_, wkChain0_ = wkChain_, ag4View0_ = ag4View_, ag4Main0_ = ag4Main_;
wkFlow_ = function (today) {
  var F = wkFlow0_(today), not = {}; F.off = {}; if (!newTabs_()) return F;
  OLD_['循環步驟表']().slice(1).forEach(function (r) { not[r[0] + '#' + parseFloat(r[1])] = String(r[16]).split('；'); });
  Object.keys(F.steps).forEach(function (c) { F.steps[c].forEach(function (s) { s.not = not[c + '#' + s.no] || []; }); });
  OLD_['停用步驟']().slice(1).forEach(function (r) { (F.off[r[0]] = F.off[r[0]] || []).push({ no: parseFloat(r[1]), name: String(r[2]), kind: String(r[5]) || '執行' }); });
  return F;
};
wkChain_ = function (inst, F) {
  var s = {}; s[inst.cat] = flSteps_(F.steps[inst.cat] || [], (F.off || {})[inst.cat] || [], inst.p, inst.tasks);
  return wkChain0_(inst, { steps: s, rules: F.rules, today: F.today });
};
ag4View_ = function () { var v = ag4View0_(); v.multi = true; v.ex = flEx_(); return v; };
ag4Main_ = function (p) {
  var g = {}; p.tasks.forEach(function (t) { var k = (t.project || p.name) + '\u0001' + (t.cat || p.cat); (g[k] = g[k] || []).push(t); });
  Object.keys(g).forEach(function (k) { var a = k.split('\u0001'); ag4Main0_({ name: a[0], cat: a[1], tasks: g[k] }); });
};
var FL_ADD = ['協作範圍', '不套用的專案'];
var FL_F = { n: '名稱', h: '預估工時', w: '等待天數', k: '節點類型', wt: '週期類型', wd: '週幾/每月幾號' };
var FL_HUMAN = '人類自行執行', FL_AI = 'AI Agent 協作';
function flSteps_(sm, off, p, tasks) {
  var has = {}; tasks.forEach(function (t) { if (t.stp) has[t.stp] = 1; });
  return sm.filter(function (s) { return has[s.no] || (s.not || []).indexOf(p) < 0; })
    .concat(off.filter(function (s) { return has[s.no]; })).sort(function (a, b) { return a.no - b.no; });
}
function flLit_(v) { return typeof v === 'string' && v && (/^[=+'@]/.test(v) || /^[\d\s\/\-.:,%]+$/.test(v)) ? "'" + v : v; }
function flTx_() {
  var u = [], first = [];
  return {
    first: function (f) { first.push(f); }, // 還原時要最先做的事
    set: function (sh, r, c, v) {
      var g = sh.getRange(r, c), f = g.getFormula(), o = f || g.getValue();
      if (!f && !(o instanceof Date) && !(v instanceof Date) && typeof o === typeof v && o === v) return;
      u.push(function () { sh.getRange(r, c).setValue(f ? f : flLit_(o)); });
      g.setValue(flLit_(v));
    },
    formula: function (sh, r, c, f) { sh.getRange(r, c).setFormulaR1C1(f); },
    move: function (sh, from, to) {
      if (from === to) return;
      sh.moveRows(sh.getRange(from, 1), to); u.push(function () { sh.moveRows(sh.getRange(to, 1), from + 1); });
    },
    insert: function (sh, after, n) { if (!n) return; sh.insertRowsAfter(after, n); u.push(function () { sh.deleteRows(after + 1, n); }); },
    prop: function (k, v) {
      var p = PropertiesService.getScriptProperties(), o = p.getProperty(k);
      u.push(function () { if (o == null) p.deleteProperty(k); else p.setProperty(k, o); });
      if (v == null) p.deleteProperty(k); else p.setProperty(k, v);
    },
    undo: function () { first.forEach(function (f) { f(); }); if (first.length) SpreadsheetApp.flush(); while (u.length) u.pop()(); SpreadsheetApp.flush(); }
  };
}
function flTable_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('流程表'); if (!sh) throw new Error('找不到〈流程表〉');
  var T = tbl9_(L9.STEPS), add = FL_ADD.filter(function (n) { return T.col[n] == null; });
  if (add.length) {
    var w = 0; T.v[T.hr].forEach(function (h, i) { if (String(h).trim()) w = i + 1; });
    var lack = w + add.length - sh.getMaxColumns(); if (lack > 0) sh.insertColumnsAfter(sh.getMaxColumns(), lack);
    sh.getRange(T.hr + 1, w).copyTo(sh.getRange(T.hr + 1, w + 1, 1, add.length));
    sh.getRange(T.hr + 1, w + 1, 1, add.length).setValues([add]);
    SpreadsheetApp.flush(); T = tbl9_(L9.STEPS);
  }
  return T;
}
function flRows_(T, cat, kind) {
  var out = [], c = T.col;
  for (var r = T.hr + 1; r < T.v.length; r++) {
    var v = T.v[r]; if (String(v[c['類別']]).trim() !== cat || String(v[c['列別']]) !== kind) continue;
    out.push({ r: r + 1, no: parseFloat(v[c['步驟號']]), off: !!String(v[c['停用']] || '').trim(), v: v });
  }
  return out;
}
function flNorm_(x) { if (x == null) return ''; if (x instanceof Date) return txt9_(x); var s = String(x).replace(/\r\n?/g, '\n').trim(); return s !== '' && !isNaN(+s) ? String(+s) : s; }
function flBase_(T, row) { var o = { no: row.no }; Object.keys(FL_F).forEach(function (k) { o[k] = flNorm_(row.v[T.col[FL_F[k]]]); }); if (!o.k) o.k = '執行'; return o; }
function flCheck_(steps) {
  if (!Array.isArray(steps) || !steps.length || steps.length > 60) throw new Error('步驟數量不對');
  var used = {};
  steps.forEach(function (s, i) {
    if (!String(s.n || '').trim()) throw new Error('第 ' + (i + 1) + ' 步沒有步驟名稱');
    if (['執行', '選配', '他人', '等待'].indexOf(s.k) < 0) throw new Error('第 ' + (i + 1) + ' 步的節點類型不對');
    ['h', 'w'].forEach(function (f) { var x = String(s[f] == null ? '' : s[f]).trim(); if (x !== '' && !(+x >= 0)) throw new Error('第 ' + (i + 1) + ' 步的' + FL_F[f] + '要填數字'); });
    if (s.no != null) { if (used[s.no]) throw new Error('步驟重複'); used[s.no] = 1; }
  });
}
function flVal_(k, v) { v = String(v == null ? '' : v).trim(); return (k === 'h' || k === 'w' || k === 'wd') && v !== '' && !isNaN(+v) ? +v : v; }
function flMount_(txt, cat, map) {
  return String(txt).split(/([；;\n]+)/).map(function (x) {
    var t = x.trim(), i = t.lastIndexOf('#'); if (i < 0 || t.slice(0, i).trim() !== cat) return x;
    var n = numTxt9_(t.slice(i + 1)); return map[n] != null ? cat + '#' + map[n] : x;
  }).join('');
}
function flToday_() { return Utilities.parseDate(Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd') + ' 00:00:00', 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'); }
function flFix_(tx, T, r, col, fixes) {
  var t = txt9_(T.v[r - 1][col]);
  var by = {}, k = -1; fixes.forEach(function (f) { by[f.k] = f; });
  t = t.replace(/第\s*(\d+)\s*步|#\s?(\d+)(?!\d)/g, function (m) {
    var f = by[++k]; if (!f) return m;
    if (f.from !== m) throw new Error('說明文字剛剛被改過，請重新整理再試');
    f.done = 1; return String(f.to);
  });
  if (fixes.some(function (f) { return !f.done; })) throw new Error('說明文字剛剛被改過，請重新整理再試');
  return t;
}
function flow_(req, who) {
  if (!newTabs_()) return { ok: false, err: 'bad_op' };
  if (req.do === 'label') return flLabel_(req, who);
  if (['save', 'rename', 'new'].indexOf(req.do) < 0) return { ok: false, err: 'bad_op' };
  if (stageInfo_()) return { ok: false, err: 'server', msg: '還有未儲存的任務變更，請先按【儲存】或捨棄，再改流程' };
  var tx = flTx_();
  try { return req.do === 'new' ? flNew_(req, who, tx) : flSave_(req, who, tx); }
  catch (e) {
    try { tx.undo(); } catch (e2) { console.error(e2); return { ok: false, err: 'server', msg: '沒有存成功，還原時也出錯，請先不要操作並檢查〈流程表〉：' + errMsg_(e) }; }
    return { ok: false, err: 'server', msg: '沒有存成功，資料已全部還原：' + errMsg_(e) };
  }
}
function flSave_(req, who, tx) {
  flCheck_(req.steps);
  var T = flTable_(), C = T.col, sh = T.sh, cat = String(req.cat || ''), rows = flRows_(T, cat, '步驟').sort(function (a, b) { return a.r - b.r; });
  if (!rows.length) return { ok: false, err: 'server', msg: '〈流程表〉找不到「' + cat + '」' };
  rows.forEach(function (x, i) { if (i && x.r !== rows[i - 1].r + 1) throw new Error('〈流程表〉「' + cat + '」的步驟沒有排在一起'); if (isNaN(x.no)) throw new Error('〈流程表〉有步驟沒有步驟號'); });
  var old = rows.slice().sort(function (a, b) { return a.no - b.no; }), byNo = {}; old.forEach(function (x) { byNo[numTxt9_(x.no)] = x; });
  var now = old.filter(function (x) { return !x.off; }).map(function (x) { return flBase_(T, x); });
  var key = function (a) { return JSON.stringify(a.map(function (o) { return [+o.no].concat(Object.keys(FL_F).map(function (k) { return flNorm_(o[k]); })); })); };
  if (key(now) !== key(req.base || [])) return { ok: false, err: 'server', msg: '這個流程剛剛被改過，請重新整理後再改' };
    var keep = {}, map = {}, items = [];
  req.steps.forEach(function (s, i) {
    var x = s.no != null ? byNo[numTxt9_(s.no)] : null; if (s.no != null && !x) throw new Error('找不到原本的第 ' + s.no + ' 步');
    var it = { x: x, s: s, no: i + 1 }; items.push(it); if (x) { x.it = it; keep[numTxt9_(x.no)] = 1; map[numTxt9_(x.no)] = i + 1; }
  });
  var at = 0, cnt = {};
  old.forEach(function (x) {
    if (x.it) { if (!x.off) at = x.it.no; return; }
    var n = cnt[at] = (cnt[at] || 0) + 1; if (n > 9) throw new Error('同一個位置停用的步驟太多');
    x.it = { x: x, no: at + n / 10, off: true }; items.push(x.it); map[numTxt9_(x.no)] = numTxt9_(Math.round(x.it.no * 10) / 10); x.it.no = +map[numTxt9_(x.no)];
  });
  items.sort(function (a, b) { return a.no - b.no; });
  var gone = old.filter(function (x) { return x.it.off && !x.off; });
    var M = tbl9_('任務主表', ['專案', '子任務名稱', '循環步驟']); if (!M) throw new Error('找不到〈任務主表〉');
  var mc = M.col, main = [];
  for (var r = M.hr + 1; r < M.v.length; r++) {
    var v = M.v[r]; if (String(v[mc['類別']]).trim() !== cat || v[mc['循環步驟']] === '') continue;
    main.push({ r: r + 1, no: numTxt9_(v[mc['循環步驟']]), v: v });
  }
  var others = []; main.forEach(function (x) { var p = String(x.v[mc['專案']]).trim(); if (others.indexOf(p) < 0 && (req.apply || []).indexOf(p) < 0) others.push(p); });
  var fixes = {}; (req.fixes || []).forEach(function (f) { var k = f.src + '\u0001' + f.key + '\u0001' + f.field; (fixes[k] = fixes[k] || []).push(f); });
  var stat = { tasks: 0, mounts: 0, texts: 0, skipped: 0, creds: 0 }, changes = [];
    Object.keys(fixes).forEach(function (k) {
    var a = k.split('\u0001'), D = L9_DEF[a[0]]; if (!D || ['sop', 'tpl', 'skill'].indexOf(a[0]) < 0) throw new Error('說明文字來源不對');
    var X = a[0] === 'sop' ? T : tbl9_(D.sheet), r = findRow9_(a[0], X, a[1]), c = X.col[k9_(a[2])]; if (r < 0 || c == null) throw new Error('找不到要改的說明文字');
    tx.set(X.sh, r + 1, c + 1, flFix_(tx, X, r + 1, c, fixes[k])); stat.texts += fixes[k].length;
  });
    var first = rows[0].r, fresh = items.filter(function (it) { return !it.x; }), cur = rows.map(function (x) { return x.it; });
  var fm = sh.getRange(first, 1, 1, T.lc).getFormulasR1C1()[0];
  if (fresh.length) {
    tx.insert(sh, first, fresh.length);
    fresh.forEach(function (it, i) { fm.forEach(function (f, c) { if (f) tx.formula(sh, first + 1 + i, c + 1, f); }); });
    cur = cur.slice(0, 1).concat(fresh, cur.slice(1));
  }
  items.forEach(function (it, i) { var j = cur.indexOf(it); if (j !== i) { tx.move(sh, first + j, first + i); cur.splice(i, 0, cur.splice(j, 1)[0]); } });
  var put = function (r, name, v) { tx.set(sh, r, C[k9_(name)] + 1, v); };
  items.forEach(function (it, i) {
    var r = first + i, x = it.x;
    if (!x) { put(r, '類別', cat); put(r, '列別', '步驟'); put(r, '不套用的專案', others.join('；')); }
    if (!x || numTxt9_(x.no) !== numTxt9_(it.no)) put(r, '步驟號', it.no);
    if (it.off) { if (!x.off) put(r, '停用', '是'); return; }
    if (x && x.off) put(r, '停用', '');
    var b = x ? flBase_(T, x) : {};
    Object.keys(FL_F).forEach(function (k) { if (!x || flNorm_(b[k]) !== flNorm_(it.s[k])) put(r, FL_F[k], flVal_(k, it.s[k])); });
    var ex = (req.exec || {})[x ? numTxt9_(x.no) : 'new'];
    if (ex && !(x && String(x.v[C['執行者']] || '').trim())) { put(r, '執行者', ex[0] === FL_AI ? FL_AI : FL_HUMAN); put(r, '協作範圍', String(ex[1] || '').slice(0, 300)); }
  });
    var rules = flRows_(T, cat, '規則'), month = [];
  rules.forEach(function (x) {
    if (x.r > first) throw new Error('〈流程表〉「' + cat + '」的規則要排在步驟上面');
    if (String(x.v[C['觸發型態']]) === '整月循環') month.push(String(x.v[C['名稱']]));
    var g = String(x.v[C['步驟號']]).trim(), m = /^(\d+)(?:\s*[～~-]\s*(\d+))?$/.exec(g); if (!m) return;
    var a = +m[1], b = +(m[2] || m[1]), ns = old.filter(function (o) { return !o.it.off && !o.off && o.no >= a && o.no <= b; }).map(function (o) { return o.it.no; });
    if (!ns.length) throw new Error('規則「' + x.v[C['名稱']] + '」的步驟都被刪掉了，請先改規則');
    var lo = Math.min.apply(null, ns), hi = Math.max.apply(null, ns), t = lo === hi ? lo : lo + '～' + hi;
    if (String(t) !== g) { put(x.r, '步驟號', t); changes.push({ f: '規則範圍 ' + x.v[C['名稱']], before: g, after: String(t) }); }
  });
  if (req.rule && rules.length === 1) flRule_(put, rules[0].r, req.rule, function (n) { return flNorm_(rules[0].v[C[k9_(n)]]); }, changes);
    var apply = {}; (req.apply || []).forEach(function (p) { apply[p] = 1; });
  var mset = function (x, name, v) { tx.set(M.sh, x.r, mc[name] + 1, v); }, wrk = Object.keys(mc).filter(function (k) { return /^工作回報/.test(k); })[0];
  main.forEach(function (x) {
    var n = map[x.no]; if (n == null) return;
    if (String(n) !== x.no) { mset(x, '循環步驟', +n); stat.tasks++; }
    var m = /^(.*)\|(\d{4}-\d{2}-\d{2})·([\d.]+)$/.exec(String(x.v[mc['流程鍵']] || ''));
    if (m && month.indexOf(m[1]) >= 0 && map[m[3]] != null && String(map[m[3]]) !== m[3]) mset(x, '流程鍵', m[1] + '|' + m[2] + '·' + map[m[3]]);
    var g = byNo[x.no]; if (gone.indexOf(g) < 0 || !apply[String(x.v[mc['專案']]).trim()]) return;
    if (+x.v[mc['進度%']] || (wrk && String(x.v[mc[wrk]] || '').trim())) return;
    mset(x, '子任務名稱', '【略過】' + g.v[C['名稱']]); mset(x, '進度%', 100); mset(x, '完成日', flToday_()); mset(x, '開始日', ''); mset(x, '預計完成日', ''); stat.skipped++;
  });
    [L9.TPL, L9.SKILL].forEach(function (name) {
    var X = tbl9_(name); if (!X) return; var c = X.col['掛載步驟'];
    for (var r = X.hr + 1; r < X.v.length; r++) { var o = String(X.v[r][c]), n = flMount_(o, cat, map); if (n !== o) { tx.set(X.sh, r + 1, c + 1, n); stat.mounts++; } }
  });
  var L = tbl9_(L9.LOG), lt = L && L.col['類型'], lo = L && L.col['對象'];
  if (L) for (var r2 = L.hr + 1; r2 < L.v.length; r2++) if (String(L.v[r2][lt]) === 'SOP') { var o2 = String(L.v[r2][lo]), n2 = flMount_(o2, cat, map); if (n2 !== o2) tx.set(L.sh, r2 + 1, lo + 1, n2); }
    var A = tbl9_('Agent 協作', ['列別', 'ID']), catOf = {}; main.forEach(function (x) { catOf[x.r] = 1; });
  if (A) for (var r3 = A.hr + 1; r3 < A.v.length; r3++) {
    var a = A.v[r3], kind = String(a[A.col['列別']]);
    if (kind === '標籤') { var o3 = String(a[A.col['任務包ID']]), n3 = flMount_(o3, cat, map); if (n3 !== o3) tx.set(A.sh, r3 + 1, A.col['任務包ID'] + 1, n3); }
    if (kind !== '派工' || ['已驗收', '測試完成'].indexOf(String(a[A.col['狀態']])) >= 0) continue;
    var snap; try { snap = JSON.parse(a[A.col['子任務快照']]); } catch (e) { continue; }
    var hit = false; snap.forEach(function (t) { var n = map[numTxt9_(t.step)]; if (catOf[t.row] && n != null && String(n) !== numTxt9_(t.step)) { t.step = +n; hit = true; } });
    if (hit) tx.set(A.sh, r3 + 1, A.col['子任務快照'] + 1, JSON.stringify(snap));
  }
    var P = PropertiesService.getScriptProperties(), cr = [];
  Object.keys(map).forEach(function (n) { if (String(map[n]) === n) return; var k = credKey9_(cat + '#' + n), raw = P.getProperty(k); if (raw) cr.push([k, raw, cat + '#' + map[n]]); });
  cr.forEach(function (x) { tx.prop(x[0], null); });
  cr.forEach(function (x) { var o = JSON.parse(x[1]); o.k = x[2]; tx.prop(credKey9_(x[2]), JSON.stringify(o)); stat.creds++; });
    SpreadsheetApp.flush();
  var M2 = tbl9_('任務主表', ['專案', '子任務名稱', '循環步驟']), names = {};
  old.forEach(function (x) { names[numTxt9_(x.no)] = x.it.off ? String(x.v[C['名稱']]).trim() : String(x.it.s.n).trim(); });
  main.forEach(function (x) {
    if (names[x.no] == null) return;
    var v = M2.v[x.r - 1], got = String(v[mc['循環步驟名稱']]).trim();
    if (got !== names[x.no]) throw new Error('核對不符：任務主表第 ' + x.r + ' 列應該是「' + names[x.no] + '」，卻變成「' + got + '」');
  });
  var after = flRows_(tbl9_(L9.STEPS), cat, '步驟').map(function (x) { return numTxt9_(x.no); });
  if (after.join() !== items.map(function (it) { return numTxt9_(it.no); }).join()) throw new Error('核對不符：〈流程表〉的步驟順序');
  changes.unshift({ f: '步驟', before: JSON.stringify(now), after: JSON.stringify(items.filter(function (it) { return !it.off; }).map(function (it) { return { no: it.no, old: it.x ? it.x.no : null, n: it.s.n, h: it.s.h, w: it.s.w, k: it.s.k, wt: it.s.wt, wd: it.s.wd }; })) });
  var name = cat;
  if (req.do === 'rename') { name = flRename_(tx, cat, req.name, stat); changes.unshift({ f: '專案名稱', before: cat, after: name }); }
  logRows9_(who.name || ownerName_(), 'flow', name, name, changes, false);
  return { ok: true, cat: name, stat: stat };
}
/* 專案改名：類別、規則名稱、流程鍵、掛載、標籤、派工快照、帳密一起換；已經排好的專案名稱不動 */
function flName_(x) {
  var n = String(x || '').replace(/\s+/g, ' ').trim();
  if (!n || n.length > 60 || /[#|；;\n]/.test(n)) throw new Error('專案名稱不能空白，也不能有 # | ；');
  return n;
}
function flRename_(tx, cat, to, stat) {
  var name = flName_(to), T = tbl9_(L9.STEPS), C = T.col, rn = {}, used = {}, n = 0;
  if (name === cat) throw new Error('名稱沒有改變');
  if (cat === '其他·臨時交辦') throw new Error('「其他·臨時交辦」是 AI 交辦固定要用的名稱，不能改');
  T.v.forEach(function (v, i) {
    if (i <= T.hr) return; var c = String(v[C['類別']]).trim(), r = String(v[C['名稱']]).trim();
    if (c === name) throw new Error('已經有「' + name + '」');
    if (v[C['列別']] !== '規則') return;
    if (c === cat && r.indexOf(cat) === 0) rn[r] = name + r.slice(cat.length); else used[r] = 1;
  });
  Object.keys(rn).forEach(function (r) { if (used[rn[r]]) throw new Error('已經有「' + rn[r] + '」'); });
  /* 〈設定〉的類別清單要先換，任務主表的下拉選單才認得新名稱 */
  var S = SpreadsheetApp.getActive().getSheetByName('設定'), sv = S.getDataRange().getValues();
  for (var i = 0; i < Math.min(15, sv.length); i++) {
    var c = sv[i].map(k9_).indexOf('類別'); if (c < 0) continue;
    for (var q = i + 1; q < sv.length; q++) if (String(sv[q][c]).trim() === cat) { tx.set(S, q + 1, c + 1, name); tx.first(S.getRange(q + 1, c + 1).setValue.bind(S.getRange(q + 1, c + 1), cat)); }
    break;
  }
  SpreadsheetApp.flush();
  for (var r = T.hr + 1; r < T.v.length; r++) {
    var v = T.v[r], nm = String(v[C['名稱']]).trim(); if (String(v[C['類別']]).trim() !== cat) continue;
    tx.set(T.sh, r + 1, C['類別'] + 1, name); if (v[C['列別']] === '規則' && rn[nm]) tx.set(T.sh, r + 1, C['名稱'] + 1, rn[nm]);
  }
  var M = tbl9_('任務主表', ['專案', '子任務名稱', '循環步驟']), mc = M.col, rows = [], keyed = {};
  for (var r1 = M.hr + 1; r1 < M.v.length; r1++) {
    var m = M.v[r1]; if (String(m[mc['類別']]).trim() !== cat) continue;
    var pj = String(m[mc['專案']]).trim(), fk = String(m[mc['流程鍵']] || '').trim(); rows.push({ r: r1 + 1, p: pj, fk: fk, st: String(m[mc['循環步驟名稱']]) }); if (fk) keyed[pj] = 1;
  }
  rows.forEach(function (x) {
    tx.set(M.sh, x.r, mc['類別'] + 1, name); n++;
    var k = x.fk.lastIndexOf('|'), o = x.fk.slice(0, k);
    if (k > 0 && rn[o]) tx.set(M.sh, x.r, mc['流程鍵'] + 1, rn[o] + x.fk.slice(k));
    /* 舊專案沒有流程鍵、只靠名稱認：補上流程鍵，不然改名後會被當成還沒排 */
    if (!keyed[x.p]) Object.keys(rn).forEach(function (y) { var d = x.p.indexOf(y + '（') === 0 && /^\d{4}-\d{2}-\d{2}(·\d+)?/.exec(x.p.slice(y.length + 1)); if (d) tx.set(M.sh, x.r, mc['流程鍵'] + 1, rn[y] + '|' + d[0]); });
  });
  var ren = function (t) { return String(t).split(/([；;\n]+)/).map(function (x) { var y = x.trim(), i = y.lastIndexOf('#'); return (i < 0 ? y : y.slice(0, i).trim()) === cat ? name + (i < 0 ? '' : y.slice(i)) : x; }).join(''); };
  var col = function (X, key, only) { if (X) for (var r = X.hr + 1; r < X.v.length; r++) { if (only && !only(X.v[r])) continue; var o = String(X.v[r][X.col[key]]), w = ren(o); if (w !== o) tx.set(X.sh, r + 1, X.col[key] + 1, w); } };
  col(tbl9_(L9.TPL), '掛載步驟'); col(tbl9_(L9.SKILL), '掛載步驟');
  var L = tbl9_(L9.LOG); col(L, '對象', function (v) { return String(v[L.col['類型']]) === 'SOP'; });
  var A = tbl9_('Agent 協作', ['列別', 'ID']); col(A, '任務包ID', function (v) { return String(v[A.col['列別']]) === '標籤'; });
  if (A) for (var r2 = A.hr + 1; r2 < A.v.length; r2++) {
    if (String(A.v[r2][A.col['列別']]) !== '派工') continue;
    var sn; try { sn = JSON.parse(A.v[r2][A.col['子任務快照']]); } catch (e) { continue; }
    var hit = false; sn.forEach(function (t) { if (t.cat === cat) { t.cat = name; hit = true; } }); if (hit) tx.set(A.sh, r2 + 1, A.col['子任務快照'] + 1, JSON.stringify(sn));
  }
  var P = PropertiesService.getScriptProperties();
  flRows_(T, cat, '步驟').forEach(function (x) { var s = '#' + numTxt9_(x.no), raw = P.getProperty(credKey9_(cat + s)); if (!raw) return; var o = JSON.parse(raw); o.k = name + s; tx.prop(credKey9_(cat + s), null); tx.prop(credKey9_(name + s), JSON.stringify(o)); });
  SpreadsheetApp.flush();
  var M2 = tbl9_('任務主表', ['專案', '子任務名稱', '循環步驟']);
  rows.forEach(function (x) { var v = M2.v[x.r - 1]; if (String(v[mc['類別']]).trim() !== name || String(v[mc['循環步驟名稱']]) !== x.st) throw new Error('核對不符：任務主表第 ' + x.r + ' 列'); });
  stat.renamed = n; return name;
}
function flRule_(put, r, u, cur, changes) {
  var trig = String(u[0]), type = String(u[1]), day = String(u[2] == null ? '' : u[2]).trim(), L = { '每週': 7, '每月': 31, '每月第N工作天': 23, '每季': 31 };
  if (['單日到期', '日期起跑循環', '事件起跑循環', '整月循環'].indexOf(trig) < 0) throw new Error('觸發型態不對');
  if (type === '遇到才開始') { trig = '事件起跑循環'; day = ''; }
  else if (!L[type] || trig === '事件起跑循環') throw new Error('週期類型和觸發型態對不起來');
  else if (!/^\d+$/.test(day) || +day < 1 || +day > L[type]) throw new Error('「週幾/每月幾號」要填 1～' + L[type]);
  [['觸發型態', trig], ['週期類型', type], ['週幾/每月幾號', day]].forEach(function (x) {
    var o = cur(x[0]); if (o === flNorm_(x[1])) return;
    put(r, x[0], x[1] !== '' && !isNaN(+x[1]) ? +x[1] : x[1]); changes.push({ f: x[0], before: o, after: x[1] });
  });
}
function flNew_(req, who, tx) {
  flCheck_(req.steps);
  var T = flTable_(), C = T.col, sh = T.sh, name = flName_(req.name);
  var last = T.hr, has = false, src = String(req.src || ''), any = null;
  for (var r = T.hr + 1; r < T.v.length; r++) {
    var v = T.v[r], c0 = String(v[C['類別']]).trim(); if (!c0) continue; last = r;
    if (c0 === name || (v[C['列別']] === '規則' && String(v[C['名稱']]).trim() === name)) has = true;
    if (v[C['列別']] === '規則' && !any && String(v[C['觸發型態']]) === '事件起跑循環') any = c0;
  }
  if (has) throw new Error('已經有「' + name + '」');
  var head = flRows_(T, src, '類別')[0] || flRows_(T, any, '類別')[0], rs = flRows_(T, src, '規則'), rule = rs.length === 1 ? rs[0] : flRows_(T, any, '規則')[0];
  var old = {}, sample = flRows_(T, src || any, '步驟')[0]; flRows_(T, src, '步驟').forEach(function (x) { old[numTxt9_(x.no)] = x; });
  var n = req.steps.length, at = last + 1, w = T.lc;
  tx.insert(sh, at, n + 2);
  var copy = function (from, to) { sh.getRange(from, 1, 1, w).copyTo(sh.getRange(to, 1, 1, w)); }, put = function (r, name, v) { sh.getRange(r, C[k9_(name)] + 1).setValue(flLit_(v)); };
  copy(head.r, at + 1); copy(rule.r, at + 2); put(at + 1, '類別', name); put(at + 2, '類別', name); put(at + 2, '名稱', name); put(at + 2, '步驟號', '全部');
  ['備註', '每月合併', '起用日'].forEach(function (k) { put(at + 2, k, ''); });
  flRule_(put, at + 2, req.rule || ['事件起跑循環', '遇到才開始', ''], function () { return '\u0001'; }, []);
  var map = {}, fx = {}; (req.fixes || []).forEach(function (f) { if (f.src === 'sop') { var k = f.key + '\u0001' + f.field; (fx[k] = fx[k] || []).push(f); } });
  req.steps.forEach(function (s, i) {
    var x = s.no != null ? old[numTxt9_(s.no)] : null, r = at + 3 + i; copy((x || sample).r, r);
    put(r, '類別', name); put(r, '步驟號', i + 1); ['停用', '起用日', '不套用的專案', '排序'].forEach(function (k) { if (C[k] != null) put(r, k, ''); });
    if (x) map[numTxt9_(s.no)] = i + 1; else L9.SOP.concat(['備註', '執行者', '協作範圍']).forEach(function (k) { put(r, k, ''); });
    Object.keys(FL_F).forEach(function (k) { put(r, FL_F[k], flVal_(k, s[k])); });
    var ex = (req.exec || {})[x ? numTxt9_(x.no) : 'new'];
    if (ex && !(x && String(x.v[C['執行者']] || '').trim())) { put(r, '執行者', ex[0] === FL_AI ? FL_AI : FL_HUMAN); put(r, '協作範圍', String(ex[1] || '').slice(0, 300)); }
    if (x) Object.keys(fx).forEach(function (k) { var a = k.split('\u0001'); if (a[0] === src + '#' + numTxt9_(x.no)) put(r, a[1], flFix_(tx, T, x.r, C[k9_(a[1])], fx[k])); });
  });
    var S = SpreadsheetApp.getActive().getSheetByName('設定'), sv = S.getDataRange().getValues(), ok = false;
  for (var i = 0; i < Math.min(15, sv.length) && !ok; i++) { var c = sv[i].map(k9_).indexOf('類別'); if (c < 0) continue; var q = i + 1; while (q < sv.length && String(sv[q][c]).trim()) q++; tx.set(S, q + 1, c + 1, name); ok = true; }
  if (!ok) throw new Error('〈設定〉找不到「類別」欄');
    [L9.TPL, L9.SKILL].forEach(function (t) {
    var X = tbl9_(t); if (!X || !src) return; var c = X.col['掛載步驟'];
    for (var r = X.hr + 1; r < X.v.length; r++) {
      var o = String(X.v[r][c]), add = o.split(/[；;\n]+/).map(function (z) { z = z.trim(); var k = z.lastIndexOf('#'); if (k < 0) return z === src ? name : ''; var m = z.slice(0, k).trim() === src && map[numTxt9_(z.slice(k + 1))]; return m ? name + '#' + m : ''; }).filter(String);
      if (add.length) tx.set(X.sh, r + 1, c + 1, o + '；' + add.join('；'));
    }
  });
  SpreadsheetApp.flush();
  var chk = flRows_(tbl9_(L9.STEPS), name, '步驟'); if (chk.length !== n || chk.some(function (x, i) { return x.no !== i + 1; })) throw new Error('核對不符：新的步驟表');
  try { sh.getRange(at + 2, 1, n + 1).shiftRowGroupDepth(1); } catch (e) {}
  logRows9_(who.name || ownerName_(), 'flow', name, name, [{ f: '（新增）', before: src ? '複製自「' + src + '」' : '', after: JSON.stringify(req.steps) }], false);
  return { ok: true, cat: name };
}
function flEx_() {
  var A = newTabs_() ? tbl9_('Agent 協作', ['列別', 'ID']) : null, out = []; if (!A) return out;
  for (var r = A.hr + 1; r < A.v.length; r++) { var v = A.v[r]; if (String(v[A.col['列別']]) === '標籤') out.push({ r: r + 1, p: String(v[A.col['專案']]), at: String(v[A.col['任務包ID']]), ai: String(v[A.col['類型']]) === FL_AI, scope: String(v[A.col['內容']]) }); }
  return out;
}
function flLabel_(req, who) {
  var T = flTable_(), key = String(req.cat) + '#' + numTxt9_(req.no), r = findRow9_('sop', T, key), who2 = req.ai ? FL_AI : FL_HUMAN, scope = String(req.scope == null ? '' : req.scope).trim().slice(0, 300);
  if (r < 0) return { ok: false, err: 'server', msg: '〈流程表〉找不到這一步，請重新整理' };
  var c = T.col, o = [String(T.v[r][c['執行者']] || ''), String(T.v[r][c['協作範圍']] || '')], by = who.name || ownerName_();
  if (req.proj) {
    var p = String(req.proj), A = SpreadsheetApp.getActive().getSheetByName('Agent 協作'), hit = flEx_().filter(function (x) { return x.p === p && x.at === key; })[0];
    if (!A) throw new Error('請先建立〈Agent 協作〉');
    if (req.clear) { if (hit) A.deleteRow(hit.r); }
    else if (hit) A.getRange(hit.r, 5, 1, 2).setValues([[who2, flLit_(scope)]]);
    else { var a = new Array(AG4H_.length).fill(''); a[0] = '標籤'; a[1] = 'X' + Utilities.getUuid(); a[2] = now9_(); a[3] = flLit_(p); a[4] = who2; a[5] = flLit_(scope); a[6] = key; addRows_(A, [a]); }
    logRows9_(by, 'flow', key, p, [{ f: '執行者（只改這個專案）', before: hit ? (hit.ai ? FL_AI : FL_HUMAN) : '', after: req.clear ? '' : who2 }], false);
  } else {
    T.sh.getRange(r + 1, c['執行者'] + 1).setValue(who2); T.sh.getRange(r + 1, c['協作範圍'] + 1).setValue(flLit_(scope));
    logRows9_(by, 'flow', key, String(T.v[r][c['名稱']]), [{ f: '執行者', before: o.join('｜'), after: who2 + '｜' + scope }], false);
  }
  SpreadsheetApp.flush();
  return { ok: true, ex: flEx_() };
}
function testFlow() {
  var ss = SpreadsheetApp.getActive(); if (!/副本|測試|copy/i.test(ss.getName())) throw new Error('這個檢查只能在副本上跑，正式檔沒有動');
  if (stageInfo_()) writePayload_('', '', '', 0);
  var who = { name: '測試', email: '' }, log = [], dump = function () {
    SpreadsheetApp.flush();
    return ['流程表', '任務主表', L9.TPL, L9.SKILL].map(function (n) { var g = ss.getSheetByName(n).getDataRange(), f = g.getFormulasR1C1(); return g.getDisplayValues().map(function (r, i) { return r.join('\u0001') + '\u0002' + f[i].join('\u0001'); }).join('\n').replace(/[\s\u0001\u0002]+$/, ''); });
  };
  var get = function (cat) { return flRows_(flTable_(), cat, '步驟').filter(function (x) { return !x.off; }).sort(function (a, b) { return a.no - b.no; }).map(function (x) { return flBase_(tbl9_(L9.STEPS), x); }); };
  var run = function (o, t) { var r = flow_(o, who); if (!r.ok) throw new Error(t + '：' + r.msg); log.push('✓ ' + t + (r.stat ? '（任務 ' + (r.stat.renamed || r.stat.tasks) + ' 筆、掛載 ' + r.stat.mounts + ' 處）' : '')); };
  flTable_(); var s0 = dump(), same = function (t) { var s1 = dump(); s0.forEach(function (x, i) { if (x !== s1[i]) throw new Error(t + '：第 ' + (i + 1) + ' 張表和原本不一樣'); }); log.push('✓ ' + t); };
  ['貼文發布', '季活動(Q2·Q3·Q4)'].forEach(function (cat) {
    var a = get(cat), b = a.slice(); b.splice(1, 0, b.pop());
    run({ do: 'save', cat: cat, base: a, steps: b, apply: [] }, cat + '：最後一步搬到第 2 步');
    a = get(cat); b = a.slice(); b.push(b.splice(1, 1)[0]);
    run({ do: 'save', cat: cat, base: a, steps: b, apply: [] }, cat + '：搬回最後');
  });
  same('搬來搬去之後，流程表、任務主表、範本庫、Skill庫和原本逐格相同');
  var c = get('貼文發布'), gone = c[5];
  run({ do: 'save', cat: '貼文發布', base: c, steps: c.filter(function (x) { return x !== gone; }), apply: [] }, '停用第 6 步');
  var d = get('貼文發布'), e = d.slice(); gone.no = 5.1; e.splice(5, 0, gone);
  run({ do: 'save', cat: '貼文發布', base: d, steps: e, apply: [] }, '恢復第 6 步');
  same('停用再恢復之後，和原本逐格相同');
  ['貼文發布', '季活動(Q2·Q3·Q4)'].forEach(function (cat) {
    var a = get(cat); run({ do: 'rename', cat: cat, name: '改名檢查用', base: a, steps: a, apply: [] }, cat + '：改名');
    if (get('改名檢查用').length !== a.length || get(cat).length) throw new Error('改名後步驟數不對');
    a = get('改名檢查用'); run({ do: 'rename', cat: '改名檢查用', name: cat, base: a, steps: a, apply: [] }, cat + '：改回原名');
  });
  same('改名再改回來之後，和原本逐格相同');
  var tn = '自我檢查用' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMddHHmmss');
  run({ do: 'new', name: tn, src: '貼文發布', steps: get('貼文發布') }, '另存新專案');
  if (get(tn).length !== c.length) throw new Error('另存的步驟數不對');
  log.push('全部通過，可以上線'); console.log(log.join('\n')); return log.join('\n');
}
/* 核對碼：確認貼進 Apps Script 的內容和 GitHub 上的一字不差（只讀，不改資料） */
function flowSum() {
  var g = globalThis, f = Object.keys(g).filter(function (k) { return /^(fl\w+_|testFlow)$/.test(k); }).sort().map(function (k) { return g[k]; });
  var s = f.concat([API.flow, OLD_['循環步驟表'], OLD_['停用步驟'], wkFlow_, wkChain_, ag4View_, ag4Main_]).map(String).concat([JSON.stringify([CFG.CORE, L9.KIND.flow, FL_ADD, FL_F, FL_HUMAN, FL_AI])]).join('').replace(/\s/g, '');
  s = f.length + '-' + s.length + '-' + hash_(s).slice(0, 16); console.log(s); return s;
}
