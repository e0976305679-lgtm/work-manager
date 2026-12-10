/**
 * @OnlyCurrentDoc
 * 工作管理系統 v19 — Apps Script 中間人（綁在《工作進度表（雲端版）》試算表上）
 *
 * 部署：擴充功能 → Apps Script → 貼上本檔 → 執行一次 setup() → 部署 → 新增部署作業
 *       類型「網頁應用程式」，執行身分「我」，存取權「所有人」。
 * 這份檔放在公開的 GitHub，所以不寫任何帳號名單；名單只存在試算表〈帳號〉頁。
 */

var CFG = {
  CLIENT_ID: '246482775527-4jfjrv3f2iqmb72qqussl5aj1fgg0dps.apps.googleusercontent.com',
  SESSION_DAYS: 30,
  READ_SHEETS: ['任務主表', '設定', '循環步驟表', '假日表', '週期任務', '範本庫', '短名'],
  ACC: '帳號', STAGE: '暫存區', STAGE_DATA: '暫存資料', NOTES: '主管意見',
  CHUNK: 40000,
  SITE: 'https://e0976305679-lgtm.github.io/work-manager/'
};

/* setup() 第一次執行時寫進〈帳號〉頁的名單。存放庫裡永遠留空，只在貼進 Apps Script 時填。
   格式：['Google 信箱', '編輯' 或 '檢視', '顯示名稱'] */
var SEED_ACCOUNTS = [];

/* ======================= 一次性設定 ======================= */
function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Asia/Taipei');
  var acc = sheet_(CFG.ACC, ['Google 信箱', '角色', '顯示名稱', '配色', '備註']);
  if (acc.getLastRow() < 2 && SEED_ACCOUNTS.length) {
    acc.getRange(2, 1, SEED_ACCOUNTS.length, 3).setValues(SEED_ACCOUNTS);
  }
  acc.getRange('B2:B200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['編輯', '檢視'], true).build());
  sheet_(CFG.STAGE, ['時間', '裝置', '帳號', '動作', '專案', '子任務', '欄位', '原值', '新值', '狀態'])
    .getRange('A2:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  var sd = sheet_(CFG.STAGE_DATA, ['未儲存變更的完整內容（系統用，請勿手改）']);
  sd.hideSheet();
  sheet_(CFG.NOTES, ['意見ID', '時間', '信箱', 'Google 名稱', '專案', '步驟', '子任務', '內容', '回覆對象', '擁有者已讀', '主管已讀'])
    .getRange('B2:B').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  // 專案短名（月曆標籤、甘特圖標題用）：自動縮得不好時，在這頁填一行就會覆蓋
  var sn = sheet_('短名', ['專案全名（照任務主表的專案欄完整貼上）', '短名（建議 6 個字以內）']);
  sn.setColumnWidth(1, 420); sn.setColumnWidth(2, 200);
  // 負責人清單：轉成試算表時動態範圍會不見，改成固定範圍
  var set = ss.getSheetByName('設定');
  if (set) {
    var head = set.getRange(1, 1, 15, set.getLastColumn()).getValues();
    for (var r = 0; r < head.length; r++) for (var c = 0; c < head[r].length; c++) {
      if (String(head[r][c]).replace(/\s/g, '') === '負責人') {
        ss.setNamedRange('負責人清單', set.getRange(r + 2, c + 1, 200, 1));
        r = head.length; break;
      }
    }
  }
  ScriptApp.getProjectTriggers();   // 讓「排程」權限在授權時一起給（通知信 10 分鐘合併用）
  return '設定完成';
}
function sheet_(name, header) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
/* 讓 MailApp 的權限在第一次授權時就一起給（第 2 批寄通知信用） */
function mailScopeProbe_() { return MailApp.getRemainingDailyQuota(); }

/* ======================= 入口 ======================= */
function doGet() { return out_({ ok: true, app: '工作管理系統', v: 19 }); }
function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'bad_json' }); }
  try {
    if (req.op === 'login') return out_(login_(req));
    var who = auth_(req.sess);
    if (!who) return out_({ ok: false, err: 'auth' });
    var fn = API[req.op];
    if (!fn) return out_({ ok: false, err: 'bad_op' });
    return out_(fn(req, who));
  } catch (err) {
    return out_({ ok: false, err: 'server', msg: String(err && err.message || err) });
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ======================= 登入 ======================= */
function login_(req) {
  if (!req.token) return { ok: false, err: 'token' };
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=' + encodeURIComponent(req.token), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return { ok: false, err: 'token' };
  var ti = JSON.parse(r.getContentText());
  if (ti.azp !== CFG.CLIENT_ID && ti.aud !== CFG.CLIENT_ID) return { ok: false, err: 'token' };
  if (String(ti.email_verified) !== 'true' || !ti.email) return { ok: false, err: 'token' };
  var email = String(ti.email).toLowerCase();
  var acc = account_(email);
  if (!acc) return { ok: false, err: 'denied' };
  var gname = '';
  try {
    var u = UrlFetchApp.fetch('https://openidconnect.googleapis.com/v1/userinfo', { headers: { Authorization: 'Bearer ' + req.token }, muteHttpExceptions: true });
    if (u.getResponseCode() === 200) gname = JSON.parse(u.getContentText()).name || '';
  } catch (e) {}
  var props = PropertiesService.getScriptProperties();
  cleanSessions_(props);
  var sess = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  props.setProperty('s_' + hash_(sess), JSON.stringify({ e: email, x: Date.now() + CFG.SESSION_DAYS * 864e5, n: gname }));
  return { ok: true, sess: sess, me: me_(acc, gname) };
}
function auth_(sess) {
  if (!sess) return null;
  var props = PropertiesService.getScriptProperties(), key = 's_' + hash_(sess), raw = props.getProperty(key);
  if (!raw) return null;
  var s = JSON.parse(raw);
  if (Date.now() > s.x) { props.deleteProperty(key); return null; }
  var acc = account_(s.e);
  if (!acc) return null;               // 從〈帳號〉拿掉就立刻失效
  acc.gname = s.n || '';
  acc.key = key;
  return acc;
}
function cleanSessions_(props) {
  var all = props.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('s_') !== 0) return;
    try { if (JSON.parse(all[k]).x < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}
function hash_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}
function account_(email) {
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.ACC);
  if (!sh || sh.getLastRow() < 2) return null;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === email) {
      var role = String(rows[i][1]).trim();
      if (role !== '編輯' && role !== '檢視') return null;
      return { email: email, role: role, name: String(rows[i][2]).trim(), theme: String(rows[i][3]).trim(), row: i + 2 };
    }
  }
  return null;
}
function me_(acc, gname) {
  return { email: acc.email, role: acc.role, name: acc.name || gname || acc.email.split('@')[0], theme: acc.theme || '' };
}
function needEdit_(who) { if (who.role !== '編輯') throw new Error('這個帳號沒有編輯權限'); }

/* ======================= 讀取 ======================= */
function ser_(v, tz) {
  if (v instanceof Date) {
    var s = Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm:ss').split(' '), d = s[0].split('-'), t = s[1].split(':');
    var days = (Date.UTC(+d[0], +d[1] - 1, +d[2]) - Date.UTC(1899, 11, 30)) / 864e5;
    var frac = (+t[0] * 3600 + +t[1] * 60 + +t[2]) / 86400;
    return frac ? days + frac : days;
  }
  return v;
}
function readSheets_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), out = [];
  CFG.READ_SHEETS.forEach(function (n) {
    var sh = ss.getSheetByName(n); if (!sh) return;
    var vals = sh.getDataRange().getValues();
    for (var r = 0; r < vals.length; r++) for (var c = 0; c < vals[r].length; c++) vals[r][c] = ser_(vals[r][c], tz);
    out.push({ name: n, values: vals });
  });
  return out;
}
function stageInfo_() {
  var sd = SpreadsheetApp.getActive().getSheetByName(CFG.STAGE_DATA);
  if (!sd || sd.getLastRow() < 2) return null;
  var meta = sd.getRange(1, 2).getValue();
  var parts = sd.getRange(2, 1, sd.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; }).join('');
  if (!parts) return null;
  var m = {}; try { m = JSON.parse(meta || '{}'); } catch (e) {}
  return { payload: parts, at: m.at || '', device: m.device || '', n: m.n || 0, email: m.email || '' };
}
var API = {
  me: function (req, who) { return { ok: true, me: me_(who, who.gname) }; },
  load: function (req, who) {
    var ss = SpreadsheetApp.getActive();
    if (req.mode === 'view' || who.role !== '編輯') {
      if (req.mode === 'edit') return { ok: false, err: 'view_only', me: me_(who, who.gname) };
      var preview = who.role === '編輯';
      return { ok: true, view: true, preview: preview, me: me_(who, who.gname), owner: ownerName_(),
        sheets: readView_(), notes: preview ? [] : notesFor_(who) };
    }
    return {
      ok: true, me: me_(who, who.gname), sheets: readSheets_(),
      stage: req.noStage ? null : stageInfo_(),
      tz: ss.getSpreadsheetTimeZone(),
      notes: notesFor_(who),
      backupUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
      sheetUrl: ss.getUrl()
    };
  },
  /* 每次操作：寫一列以上的紀錄到〈暫存區〉，並更新完整的未儲存內容 */
  stage: function (req, who) {
    needEdit_(who);
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var ss = SpreadsheetApp.getActive(), st = ss.getSheetByName(CFG.STAGE), now = new Date();
      var log = (req.log || []).filter(function (r) { return r && r.length; });
      if (log.length) {
        var rows = log.map(function (r) { return [now, req.device || '', who.email, r[0] || '', r[1] || '', r[2] || '', r[3] || '', clip_(r[4]), clip_(r[5]), '未儲存']; });
        st.getRange(st.getLastRow() + 1, 1, rows.length, 10).setValues(rows);
      }
      writePayload_(req.payload || '', req.device || '', who.email, req.n || 0);
      if (!req.payload) markStage_('已復原');
      return { ok: true };
    } finally { lock.releaseLock(); }
  },
  discard: function (req, who) {
    needEdit_(who);
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { writePayload_('', '', who.email, 0); markStage_('已捨棄'); return { ok: true }; }
    finally { lock.releaseLock(); }
  },
  /* 正式寫入〈任務主表〉：先確認每一格還是讀取當下的值，有人改過就整批不寫 */
  save: function (req, who) {
    needEdit_(who);
    var lock = LockService.getScriptLock(); lock.waitLock(30000);
    try {
      var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
      var sh = ss.getSheetByName(req.sheet || '任務主表');
      if (!sh) return { ok: false, err: 'server', msg: '找不到〈任務主表〉' };
      var ops = req.ops || [], conflicts = [];
      ops.forEach(function (op) {
        Object.keys(op.expect || {}).forEach(function (col) {
          var cur = ser_(sh.getRange(col + op.row).getValue(), tz), want = op.expect[col];
          if (!same_(cur, want)) conflicts.push({ row: op.row, col: col, now: cur, was: want });
        });
      });
      if (conflicts.length) return { ok: false, err: 'conflict', conflicts: conflicts };
      ops.forEach(function (op) {
        if (op.type === 'new') ensureFormulas_(sh, op.row);
        op.writes.forEach(function (w) { writeCell_(sh.getRange(w.col + op.row), w, tz); });
      });
      if (req.tpl) writeTemplates_(ss, req.tpl);
      if (req.stamp) {
        var set = ss.getSheetByName('設定');
        if (set) set.getRange(req.stamp.col + req.stamp.row).setNumberFormat('@').setValue(req.stamp.val);
      }
      SpreadsheetApp.flush();
      writePayload_('', '', who.email, 0);
      markStage_('已儲存');
      return { ok: true, n: ops.length };
    } finally { lock.releaseLock(); }
  },
  logout: function (req, who) { PropertiesService.getScriptProperties().deleteProperty(who.key); return { ok: true }; },
  /* 主管意見：檢視帳號送出（第一行自動加「MMDD檢視模式備註」），直接寫入，不經暫存區 */
  note: function (req, who) {
    if (who.role === '編輯') return { ok: false, err: 'preview' };
    var text = String(req.text || '').trim();
    if (!text) return { ok: false, err: 'empty' };
    if (text.length > 2000) text = text.slice(0, 2000);
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var now = new Date(), tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
      var body = Utilities.formatDate(now, tz, 'MMdd') + '檢視模式備註\n' + text;
      var name = who.name || who.gname || who.email.split('@')[0];
      appendNote_([newId_(), now, who.email, name, clip_(req.p), clip_(req.step), clip_(req.sub), body, '', '', 'Y']);
      queueMail_({ email: who.email, name: name, p: String(req.p || ''), sub: String(req.sub || ''), text: text, at: Utilities.formatDate(now, tz, 'MM/dd HH:mm') });
    } finally { lock.releaseLock(); }
    return { ok: true, notes: notesFor_(who) };
  },
  /* 擁有者回覆：一對一，只有那位主管看得到 */
  reply: function (req, who) {
    needEdit_(who);
    var to = String(req.to || '').toLowerCase(), text = String(req.text || '').trim();
    var acc = account_(to);
    if (!acc || acc.role !== '檢視') return { ok: false, err: 'bad_to' };
    if (!text) return { ok: false, err: 'empty' };
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      appendNote_([newId_(), new Date(), who.email, who.name || who.gname || '', clip_(req.p), clip_(req.step), clip_(req.sub), text.slice(0, 2000), to, 'Y', '']);
    } finally { lock.releaseLock(); }
    return { ok: true, notes: notesFor_(who) };
  },
  /* 標成已讀：擁有者讀主管的意見、主管讀擁有者的回覆 */
  read: function (req, who) {
    var ids = req.ids || []; if (!ids.length) return { ok: true, notes: notesFor_(who) };
    var sh = SpreadsheetApp.getActive().getSheetByName(CFG.NOTES); if (!sh || sh.getLastRow() < 2) return { ok: true, notes: [] };
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues(), col = who.role === '編輯' ? 10 : 11;
      rows.forEach(function (r, i) {
        if (ids.indexOf(String(r[0])) < 0) return;
        var mine = who.role === '編輯' ? String(r[8]) === '' : String(r[8]).toLowerCase() === who.email;
        if (mine && !r[col - 1]) sh.getRange(i + 2, col).setValue('Y');
      });
    } finally { lock.releaseLock(); }
    return { ok: true, notes: notesFor_(who) };
  },
  notes: function (req, who) { return { ok: true, notes: (who.role === '編輯' && req.preview) ? [] : notesFor_(who) }; }
};

/* ======================= 檢視模式與主管意見 ======================= */
var VIEW_SHEETS = ['任務主表', '設定', '循環步驟表', '假日表', '週期任務', '短名'];
function readView_() {
  var out = readSheets_().filter(function (s) { return VIEW_SHEETS.indexOf(s.name) >= 0; });
  out.forEach(function (s) {
    if (s.name !== '任務主表') return;
    var v = s.values, hr = -1, col = -1;
    for (var r = 0; r < Math.min(12, v.length) && col < 0; r++)
      for (var c = 0; c < v[r].length; c++) if (String(v[r][c]).replace(/\s/g, '') === '備註') { hr = r; col = c; break; }
    if (col >= 0) for (var r2 = hr + 1; r2 < v.length; r2++) v[r2][col] = '';
  });
  return out;
}
function ownerName_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.ACC); if (!sh || sh.getLastRow() < 2) return '';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < rows.length; i++) if (String(rows[i][1]).trim() === '編輯') return String(rows[i][2]).trim() || String(rows[i][0]).split('@')[0];
  return '';
}
function ownerEmail_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.ACC); if (!sh || sh.getLastRow() < 2) return '';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) if (String(rows[i][1]).trim() === '編輯') return String(rows[i][0]).trim();
  return '';
}
function newId_() { return 'N' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100); }
function appendNote_(row) {
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.NOTES);
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}
/* 擁有者：全部；檢視帳號：只有自己寫的、和擁有者回給自己的（看不到其他主管） */
function notesFor_(who) {
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.NOTES);
  if (!sh || sh.getLastRow() < 2) return [];
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone(), owner = who.role === '編輯';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues(), out = [];
  rows.forEach(function (r) {
    if (!r[0]) return;
    var email = String(r[2]).toLowerCase(), to = String(r[8]).toLowerCase(), fromOwner = to !== '';
    if (!owner && email !== who.email && to !== who.email) return;
    var at = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd HH:mm') : String(r[1]);
    var n = { id: String(r[0]), at: at, name: String(r[3]), p: String(r[4]), step: String(r[5]), sub: String(r[6]), text: String(r[7]), fromOwner: fromOwner,
      read: owner ? (fromOwner || !!r[9]) : (!fromOwner || !!r[10]) };
    if (owner) n.viewer = fromOwner ? to : email;     // 這則屬於和哪一位主管的對話
    out.push(n);
  });
  return out;
}
/* 通知信：只寄給擁有者；10 分鐘內的意見合併成一封（每位主管一封） */
function queueMail_(item) {
  var props = PropertiesService.getScriptProperties(), q = [];
  try { q = JSON.parse(props.getProperty('mailQ') || '[]'); } catch (e) {}
  q.push(item); props.setProperty('mailQ', JSON.stringify(q));
  var t = +(props.getProperty('mailT') || 0);
  if (!t || Date.now() - t > 30 * 60 * 1000) {
    try {
      ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'flushMail') ScriptApp.deleteTrigger(tr); });
      ScriptApp.newTrigger('flushMail').timeBased().after(10 * 60 * 1000).create();
      props.setProperty('mailT', String(Date.now()));
    } catch (e) { flushMail(); }     // 建不了排程就直接寄
  }
}
function flushMail() {
  var props = PropertiesService.getScriptProperties(), lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var q = [];
  try { try { q = JSON.parse(props.getProperty('mailQ') || '[]'); } catch (e) {} props.deleteProperty('mailQ'); props.deleteProperty('mailT'); }
  finally { lock.releaseLock(); }
  try { ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'flushMail') ScriptApp.deleteTrigger(tr); }); } catch (e) {}
  if (!q.length) return;
  var to = ownerEmail_(); if (!to) return;
  var by = {};
  q.forEach(function (x) { (by[x.email] = by[x.email] || []).push(x); });
  Object.keys(by).forEach(function (k) {
    var list = by[k], name = list[0].name;
    var lines = list.map(function (x) { return '・' + x.at + '　' + x.p + (x.sub ? '／' + x.sub : '') + '\n　' + x.text.replace(/\n/g, '\n　'); });
    MailApp.sendEmail({ to: to, subject: '【工作管理系統】' + name + ' 留了 ' + list.length + ' 則意見',
      body: name + ' 在檢視模式留了 ' + list.length + ' 則意見：\n\n' + lines.join('\n\n') + '\n\n打開工作管理系統回覆：' + CFG.SITE + '\n\n（這封信只寄給你，主管們不會收到。）' });
  });
}

/* ======================= 寫入小工具 ======================= */
function same_(a, b) {
  if (a === '' || a == null) return b === '' || b == null;
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) < 1e-6;
  return String(a) === String(b);
}
function writeCell_(rg, w, tz) {
  var v = w.val;
  if (v === '' || v == null) { rg.setValue(''); return; }
  if (w.kind === 'date') {
    var m = String(v).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) { rg.setValue(Utilities.parseDate(m[1] + '-' + m[2] + '-' + m[3] + ' 00:00:00', tz, 'yyyy-M-d HH:mm:ss')); return; }
  }
  if (w.kind === 'num' && v !== '' && !isNaN(+v)) { rg.setValue(+v); return; }
  var s = String(v);
  /* 文字看起來像數字、日期或公式時，先設成純文字，避免被試算表自動轉換 */
  if (/^[=+\-@]/.test(s) || /^[\d\s\/\-.:,%]+$/.test(s)) rg.setNumberFormat('@');
  rg.setValue(s);
}
function ensureFormulas_(sh, row) {
  if (row <= 4) return;
  var lastCol = sh.getLastColumn(), cur = sh.getRange(row, 1, 1, lastCol).getFormulas()[0];
  if (cur.some(function (f) { return f; })) return;          // 已經有公式（預先拉好的列）
  for (var r = row - 1; r > Math.max(4, row - 400); r--) {
    var f = sh.getRange(r, 1, 1, lastCol).getFormulasR1C1()[0];
    if (f.some(function (x) { return x; })) {
      f.forEach(function (x, c) { if (x) sh.getRange(row, c + 1).setFormulaR1C1(x); });
      return;
    }
  }
}
function writeTemplates_(ss, tpl) {
  var sh = ss.getSheetByName('範本庫');
  if (!sh) { sh = ss.insertSheet('範本庫'); }
  var hdr = tpl.hdrRow, last = sh.getLastRow(), width = tpl.width;
  if (tpl.header && sh.getLastRow() < hdr) sh.getRange(1, 1, tpl.header.length, tpl.header[0].length).setValues(tpl.header);
  if (last > hdr) sh.getRange(hdr + 1, tpl.c0 + 1, last - hdr, width).clearContent();
  if (tpl.rows.length) {
    var rg = sh.getRange(hdr + 1, tpl.c0 + 1, tpl.rows.length, width);
    rg.setNumberFormat('@');
    rg.setValues(tpl.rows);
  }
}
function clip_(s) { s = s == null ? '' : String(s); return s.length > 2000 ? s.slice(0, 2000) + '…' : s; }
function writePayload_(payload, device, email, n) {
  var sd = SpreadsheetApp.getActive().getSheetByName(CFG.STAGE_DATA);
  if (sd.getLastRow() > 1) sd.getRange(2, 1, sd.getLastRow() - 1, 1).clearContent();
  if (!payload) { sd.getRange(1, 2).setValue(''); return; }
  var parts = [];
  for (var i = 0; i < payload.length; i += CFG.CHUNK) parts.push([payload.slice(i, i + CFG.CHUNK)]);
  sd.getRange(2, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
  sd.getRange(1, 2).setValue(JSON.stringify({ at: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm'), device: device, email: email, n: n }));
}
function markStage_(status) {
  var st = SpreadsheetApp.getActive().getSheetByName(CFG.STAGE);
  if (!st || st.getLastRow() < 2) return;
  var rg = st.getRange(2, 10, st.getLastRow() - 1, 1), v = rg.getValues(), hit = false;
  for (var i = 0; i < v.length; i++) if (v[i][0] === '未儲存') { v[i][0] = status; hit = true; }
  if (hit) rg.setValues(v);
}
