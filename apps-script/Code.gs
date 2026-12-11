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
  SITE: 'https://e0976305679-lgtm.github.io/work-manager/',
  LOGO: 'https://e0976305679-lgtm.github.io/work-manager/mail-logo.png'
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
  installDigest_();   // 每天早上 8 點寄「今日待辦＋已逾期」給擁有者（也讓「排程」權限在授權時一起給）
  installWeekly_();   // 每週二 13:20 寄週報信給擁有者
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
      ai: aiState_(),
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
      queueMail_({ email: who.email, name: name, p: String(req.p || ''), step: String(req.step || ''), sub: String(req.sub || ''), text: text, at: Utilities.formatDate(now, tz, 'MM/dd HH:mm') });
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
      var id = newId_(), now = new Date();
      appendNote_([id, now, who.email, who.name || who.gname || '', clip_(req.p), clip_(req.step), clip_(req.sub), text.slice(0, 2000), to, 'Y', '']);
      // 第 4 批：寄信給這位主管（只寄給他；同一位主管 10 分鐘內合併成一封）
      queueMail_({ kind: 'reply', to: to, id: id, p: String(req.p || ''), at: Utilities.formatDate(now, 'Asia/Taipei', 'MM/dd HH:mm') });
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
  /* ---- 第 3 批：配色記憶 ---- */
  theme: function (req, who) {
    var k = String(req.theme || '');
    if (['fox', 'tiger', 'rabbit'].indexOf(k) < 0) return { ok: false, err: 'bad_theme' };
    var acc = account_(who.email); if (!acc) return { ok: false, err: 'denied' };
    SpreadsheetApp.getActive().getSheetByName(CFG.ACC).getRange(acc.row, 4).setValue(k);
    return { ok: true, theme: k };
  },
  /* ---- 第 3 批：AI 由後端代打（key 只存在 Apps Script 的指令碼屬性，不回傳給瀏覽器） ---- */
  aiState: function (req, who) { needEdit_(who); return { ok: true, ai: aiState_() }; },
  aiSet: function (req, who) {
    needEdit_(who);
    var c = req.cfg || {}, out = {};
    if (AI_PV.indexOf(c.provider) >= 0) out.provider = c.provider;
    out.models = {}; AI_PV.forEach(function (pv) { var m = c.models && c.models[pv]; if (m) out.models[pv] = String(m).trim().slice(0, 120); });
    if (c.base && /^https:\/\/[^\s]{4,200}$/.test(String(c.base))) out.base = String(c.base).trim();
    PropertiesService.getScriptProperties().setProperty('ai_cfg', JSON.stringify(out));
    return { ok: true, ai: aiState_() };
  },
  aiKey: function (req, who) {
    needEdit_(who);
    var pv = String(req.pv || ''); if (AI_PV.indexOf(pv) < 0) return { ok: false, err: 'ai_bad' };
    var k = String(req.key || '').trim(), p = PropertiesService.getScriptProperties();
    if (k) { if (k.length > 400) return { ok: false, err: 'ai_bad' }; p.setProperty('ai_key_' + pv, k); } else p.deleteProperty('ai_key_' + pv);
    return { ok: true, ai: aiState_() };
  },
  ai: function (req, who) { needEdit_(who); return aiCall_(req); },
  aiTest: function (req, who) { needEdit_(who); return { ok: true, lines: aiTest_(req) }; },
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
/* 通知信：主管意見只寄給擁有者；擁有者的回覆只寄給那位主管。10 分鐘內合併成一封（每位主管一封） */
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
  var to = ownerEmail_(), by = {}, rp = {};
  q.forEach(function (x) {
    if (x.kind === 'reply') (rp[x.to] = rp[x.to] || []).push(x);
    else (by[x.email] = by[x.email] || []).push(x);
  });
  if (to) Object.keys(by).forEach(function (k) { try { sendNoteMail_(to, by[k], false); } catch (e) { console.error(e); } });
  Object.keys(rp).forEach(function (v) { try { sendReplyMail_(v, rp[v], null); } catch (e) { console.error(e); } });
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

/* ======================= 每天早上 8 點：今日待辦＋已逾期（只寄給擁有者） ======================= */
function installDigest_() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'dailyDigest') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(8).nearMinute(0).inTimezone('Asia/Taipei').create();
}
/* 讀〈任務主表〉並用今天的日期重算狀態（照狀態欄公式），每日信與週報信共用 */
function readTasks_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), sh = ss.getSheetByName('任務主表'); if (!sh) return null;
  var v = sh.getDataRange().getValues(), hr = -1, col = {};
  for (var r = 0; r < Math.min(12, v.length) && hr < 0; r++) {
    var names = v[r].map(function (x) { return String(x).replace(/\s/g, ''); });
    if (names.indexOf('專案') >= 0 && names.indexOf('子任務名稱') >= 0) { hr = r; names.forEach(function (n, i) { if (n && col[n] == null) col[n] = i; }); }
  }
  if (hr < 0) return null;
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var d = function (x) { return x instanceof Date ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : (String(x || '').match(/^\d{4}-\d{2}-\d{2}/) ? String(x).slice(0, 10) : ''); };
  var num = function (x) { var n = parseFloat(x); return isNaN(n) ? 0 : n; };
  var get = function (R, k) { return col[k] == null ? '' : R[col[k]]; };
  var wrKey = Object.keys(col).filter(function (k) { return /^工作回報/.test(k); })[0];
  var rows = [];
  for (var i = hr + 1; i < v.length; i++) {
    var R = v[i], nm = String(get(R, '子任務名稱') || '').trim(); if (!nm) continue;
    var stp = +get(R, '循環步驟') || 0;
    rows.push({ cat: String(get(R, '類別') || '').trim(), p: String(get(R, '專案') || '').trim(), stp: stp, stpN: String(get(R, '循環步驟名稱') || ''), n: nm, o: String(get(R, '負責人') || ''),
      s: d(get(R, '開始日')), e: d(get(R, '預計完成日')), g: num(get(R, '進度%')), pause: String(get(R, '暫停') || '') === '是', wait: String(get(R, '卡關對象') || '').trim(),
      wr: wrKey ? String(R[col[wrKey]] || '') : '', fin: d(get(R, '完成日(計)')) || d(get(R, '完成日')), close: stp === 99,
      skip: nm.indexOf('【略過】') === 0, fk: String(get(R, '流程鍵') || '').trim() });
  }
  rows.forEach(function (t) {
    if (t.pause) t.st = '暫停';
    else if (t.g >= 100) t.st = '已完成';
    else if (t.wait) t.st = '等待中';
    else if (t.g === 0 && rows.some(function (x) { return x.cat === t.cat && x.p === t.p && x.stp < t.stp && x.g < 100 && !x.close; })) t.st = '等待中';
    else if (t.e && today > t.e) t.st = '逾期';
    else t.st = t.g > 0 ? '進行中' : '未開始';
  });
  // 略過列的進度是 100，不會影響別人的狀態；rows 給每日信用（不含略過、結案列），all 給週報信算步驟箭頭
  return { tz: tz, today: today, rows: rows.filter(function (t) { return !t.close && !t.skip; }), all: rows };
}
function md_(s) { return s ? (+s.slice(5, 7)) + '/' + (+s.slice(8, 10)) : ''; }
function nmP_(p) { return String(p).replace(/（[^（）]*\d{4}-\d{2}-\d{2}[^（）]*）\s*$/, ''); }
function wdOf_(dateStr) { return '日一二三四五六'.charAt(new Date(dateStr + 'T12:00:00Z').getUTCDay()); }
function addD_(s, n) { var t = new Date(s + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }

/* 每日信：上面三格【已逾期】【今日到期】【進行中】，點一下跳到下面那一張字卡（Gmail 網頁版、Android 都能跳）。
   不再左右滑：Gmail 手機版往左右滑會換到上一封／下一封信。test＝寄一封標「測試」的 */
function dailyDigest(test) {
  test = test === true;
  var to = ownerEmail_(); if (!to) return;
  var T = readTasks_(); if (!T) return;
  var rows = T.rows, today = T.today;
  var over = rows.filter(function (t) { return t.st === '逾期'; }).sort(function (a, b) { return a.e < b.e ? -1 : 1; });
  var due = rows.filter(function (t) { return t.e === today && t.st !== '已完成' && t.st !== '暫停' && t.st !== '逾期'; });
  var on = rows.filter(function (t) { return t.s && t.e && t.s <= today && today < t.e && (t.st === '進行中' || t.st === '未開始' || t.st === '等待中'); })
    .sort(function (a, b) { return a.e < b.e ? -1 : 1; });
  var wd = wdOf_(today), md = md_;
  var dd = function (a, b) { return Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 864e5); };
  var esc = mailEsc_, me = ownerName_();
  var COL = { '逾期': '#B43E32', '進行中': '#487F80', '等待中': '#776395', '未開始': '#898985' };
  var BG = { '逾期': '#F7E1DE', '進行中': '#DFEDEC', '等待中': '#EAE6F2', '未開始': '#EEEBE5' };
  var pill = function (t) { return '<span style="display:inline-block;font-size:11px;font-weight:700;padding:1px 8px;border-radius:9px;background:' + (BG[t.st] || '#EEEBE5') + ';color:' + (COL[t.st] || '#393130') + ';">' + t.st + (t.g ? ' ' + Math.round(t.g) + '%' : '') + '</span>'; };
  var item = function (t, right, last) {
    var bd = last ? '' : 'border-bottom:1px solid rgba(57,49,48,.08);';
    return '<tr><td valign="top" style="padding:9px 6px 9px 0;' + bd + '"><div style="font-size:14px;font-weight:700;color:#393130;line-height:1.4;">' + esc(t.n) + '</div>'
      + '<div style="font-size:11.5px;color:#8C8078;margin-top:2px;line-height:1.45;">' + esc(nmP_(t.p)) + (t.o && t.o !== me ? '・' + esc(t.o) : '') + (t.wait ? '・等 ' + esc(t.wait) : '') + '</div></td>'
      + '<td valign="top" align="right" style="padding:10px 0 9px;' + bd + 'white-space:nowrap;font-size:12px;line-height:1.5;color:' + (COL[t.st] || '#393130') + ';">' + right + '</td></tr>';
  };
  var MAX = 8;
  var card = function (id, title, color, bg, list, fx, empty) {
    var shown = list.slice(0, MAX), more = list.length - shown.length;
    return '<a name="' + id + '" id="' + id + '"></a>'
      + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px;"><tr>'
      + '<td style="background:' + bg + ';border-radius:18px;padding:14px 15px 12px;">'
      + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>'
      + '<td style="font-size:15px;font-weight:700;color:' + color + ';letter-spacing:1px;">' + title + '<span style="font-weight:400;color:#8C8078;font-size:12.5px;letter-spacing:0;">&nbsp;&nbsp;' + list.length + ' 項</span></td>'
      + '<td align="right" style="white-space:nowrap;"><a href="#v19-top" style="font-size:12px;color:#A89F94;text-decoration:none;">&#8679;&nbsp;回到上面</a></td></tr></table>'
      + (shown.length ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:4px;">'
        + shown.map(function (t, i) { return item(t, fx(t), i === shown.length - 1 && !more); }).join('') + '</table>'
        : '<div style="font-size:14px;color:#726963;line-height:1.7;padding:12px 0 4px;">' + empty + '</div>')
      + (more ? '<div style="font-size:12px;color:#8C8078;padding-top:8px;">還有 ' + more + ' 筆，打開系統看全部</div>' : '')
      + '</td></tr></table>';
  };
  var stat = function (id, n, label, color, bg) {
    return '<td width="33%" style="padding:0 4px;"><a href="#' + id + '" style="display:block;text-decoration:none;background:' + bg + ';border-radius:16px;padding:12px 0 10px;text-align:center;">'
      + '<span style="display:block;font-size:26px;font-weight:700;color:' + color + ';line-height:1.1;">' + n + '</span>'
      + '<span style="display:block;font-size:12px;color:#726963;margin-top:3px;">' + label + '&nbsp;&rsaquo;</span></a></td>';
  };
  var body = '<a name="v19-top" id="v19-top"></a>'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px;"><tr>'
      + stat('v19-over', over.length, '已逾期', '#B43E32', '#FBECEA') + stat('v19-due', due.length, '今日到期', '#85372F', '#F4EEE4') + stat('v19-on', on.length, '進行中', '#487F80', '#E7F1F0') + '</tr></table>'
    + '<div style="text-align:center;font-size:12px;color:#A89F94;margin-top:9px;letter-spacing:1px;">點上面的格子，跳到那一張</div>'
    + card('v19-over', '已逾期', '#B43E32', '#FBEEEC', over, function (t) { return '<b>逾期 ' + dd(t.e, today) + ' 天</b><br><span style="color:#8C8078;">預計 ' + md(t.e) + '</span>'; }, '沒有逾期的任務 🎉')
    + card('v19-due', '今日到期', '#85372F', '#F6F0E6', due, function (t) { return pill(t); }, '今天沒有到期的任務')
    + card('v19-on', '進行中', '#487F80', '#EAF3F2', on, function (t) { return pill(t) + '<br><span style="color:#8C8078;">' + md(t.s) + ' – ' + md(t.e) + '</span>'; }, '今天沒有在期間內的任務');
  var html = mailFrame_({
    pre: '已逾期 ' + over.length + '・今日到期 ' + due.length + '・進行中 ' + on.length,
    head: mailHead_((test ? '測試・' : '') + md(today) + '（' + wd + '）早安', '今日待辦 ' + (due.length + on.length) + '<span style="color:#C9BBAE;font-weight:400;">　|　</span>已逾期 ' + over.length, '依〈任務主表〉最後儲存的內容整理', ''),
    body: body,
    cta: { url: CFG.SITE, text: '打開工作管理系統' },
    foot: '這封信每天早上 8 點左右自動寄出，只寄給你。<br>沒按「儲存」的改動不會出現在信裡。'
  });
  MailApp.sendEmail({ to: to, subject: (test ? '（測試・點選字卡）' : '') + '【工作管理系統】' + md(today) + '（' + wd + '）今日待辦 ' + (due.length + on.length) + '・已逾期 ' + over.length,
    htmlBody: html, body: '今日待辦 ' + (due.length + on.length) + '，已逾期 ' + over.length + '。打開：' + CFG.SITE, name: '工作管理系統' });
}
/* 手動執行：寄一封測試版每日信（看點上面三格能不能跳到字卡） */
function testDigest() { dailyDigest(true); }

/* ======================= 信件外框（所有信共用：上方置中狐狸送信 logo 信頭） ======================= */
function mailEsc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function mailFrame_(o) {
  var F = "font-family:-apple-system,BlinkMacSystemFont,'Noto Sans TC','PingFang TC','Microsoft JhengHei',Helvetica,Arial,sans-serif;";
  return '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' + (o.css ? '<style>' + o.css + '</style>' : '') + '</head>'
    + '<body style="margin:0;padding:0;background:#F6F0E6;">'
    + '<div style="display:none;max-height:0;overflow:hidden;opacity:0;color:transparent;font-size:1px;line-height:1px;">' + mailEsc_(o.pre || '') + '</div>'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#F6F0E6;"><tr><td align="center" style="padding:26px 12px 32px;">'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="max-width:560px;table-layout:fixed;' + F + 'color:#393130;">'
    + '<tr><td align="center" style="padding:0 0 16px;">'
    + '<img src="' + CFG.LOGO + '" width="210" alt="工作管理系統" style="display:block;width:210px;max-width:70%;height:auto;border:0;outline:none;margin:0 auto;">'
    + '<div style="font-size:11.5px;letter-spacing:5px;color:#86372F;margin-top:7px;">&#10022;&nbsp;工作管理系統&nbsp;&#10022;</div></td></tr>'
    + '<tr><td style="background:#FFFDF8;border:1px solid #EADFCF;border-radius:22px;padding:26px 22px 28px;">'
    + o.head
    + '<div style="height:1px;line-height:1px;background:#EFE7DB;margin:20px 0 4px;">&nbsp;</div>'
    + o.body
    + (o.cta ? '<table role="presentation" align="center" cellpadding="0" cellspacing="0" border="0" style="margin:26px auto 0;"><tr><td style="background:#9C443A;border-radius:24px;">'
      + '<a href="' + o.cta.url + '" style="display:inline-block;padding:13px 28px;color:#FFFFFF;text-decoration:none;font-size:15px;font-weight:700;letter-spacing:1px;' + F + '">' + o.cta.text + '&nbsp;&rsaquo;</a></td></tr></table>' : '')
    + '</td></tr>'
    + '<tr><td style="padding:16px 10px 0;font-size:11.5px;line-height:1.8;color:#A89F94;text-align:center;">' + o.foot + '</td></tr>'
    + '</table></td></tr></table></body></html>';
}
function mailHead_(kicker, title, sub, badge) {
  return '<div style="text-align:center;">'
    + (badge ? '<div style="width:46px;height:46px;border-radius:23px;background:#F7E8E2;color:#9C443A;font-size:20px;font-weight:700;line-height:46px;text-align:center;margin:0 auto 10px;">' + mailEsc_(badge) + '</div>' : '')
    + '<div style="font-size:12.5px;letter-spacing:2px;color:#8C8078;">' + kicker + '</div>'
    + '<div style="font-size:22px;font-weight:700;color:#85372F;line-height:1.35;margin-top:4px;">' + title + '</div>'
    + (sub ? '<div style="font-size:13px;color:#726963;margin-top:6px;line-height:1.6;">' + sub + '</div>' : '')
    + '</div>';
}
function sendNoteMail_(to, list, sample) {
  var name = list[0].name, n = list.length;
  var cards = list.map(function (x) {
    var where = [x.step, x.sub].filter(function (s) { return s; }).join('／');
    return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px;"><tr>'
      + '<td style="background:#F8EFE2;border-left:4px solid #D9822B;border-radius:14px;padding:13px 16px 14px;">'
      + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>'
      + '<td style="font-size:14.5px;font-weight:700;color:#393130;line-height:1.45;">' + mailEsc_(String(x.p || '（沒有指定專案）').replace(/（[^（）]*\d{4}-\d{2}-\d{2}[^（）]*）\s*$/, '')) + '</td>'
      + '<td align="right" valign="top" style="font-size:12px;color:#8A6A3A;white-space:nowrap;padding-left:10px;">' + mailEsc_(x.at) + '</td></tr></table>'
      + (where ? '<div style="font-size:12px;color:#8A6A3A;margin-top:2px;">' + mailEsc_(where) + '</div>' : '')
      + '<div style="font-size:15px;line-height:1.75;color:#393130;margin-top:9px;">' + mailEsc_(x.text).replace(/\n/g, '<br>') + '</div>'
      + '</td></tr></table>';
  }).join('');
  var t0 = list[0].at, t1 = list[list.length - 1].at;
  var html = mailFrame_({
    pre: name + '：' + String(list[0].text).replace(/\s+/g, ' ').slice(0, 80),
    head: mailHead_((sample ? '範例・' : '') + '主管意見', mailEsc_(name) + ' 留了 ' + n + ' 則意見',
      mailEsc_(t0 === t1 ? t0 : t0 + ' – ' + t1.slice(-5)) + '・只有你收到這封信', String(name).charAt(0)),
    body: cards,
    cta: { url: CFG.SITE, text: '打開工作管理系統回覆' },
    foot: '在系統裡按【回覆】，只有這位主管看得到；也可以按【轉成回報】放進工作回報。<br>主管們看不到這封信，也看不到彼此的意見。同一位主管 10 分鐘內的意見會合併成一封。'
  });
  var plain = name + ' 留了 ' + n + ' 則意見：\n\n' + list.map(function (x) { return '・' + x.at + '　' + x.p + (x.sub ? '／' + x.sub : '') + '\n　' + String(x.text).replace(/\n/g, '\n　'); }).join('\n\n') + '\n\n打開工作管理系統回覆：' + CFG.SITE;
  MailApp.sendEmail({ to: to, subject: (sample ? '（範例）' : '') + '【工作管理系統】' + name + ' 留了 ' + n + ' 則意見', htmlBody: html, body: plain, name: '工作管理系統' });
}
/* 手動執行：用〈主管意見〉最近的意見寄一封範例給擁有者，看信件長相 */
function previewNoteMail() {
  var to = ownerEmail_(); if (!to) return;
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.NOTES); if (!sh || sh.getLastRow() < 2) return;
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues().filter(function (r) { return r[0] && String(r[8]) === ''; });
  if (!rows.length) return;
  var who = String(rows[rows.length - 1][2]).toLowerCase();
  var mine = rows.filter(function (r) { return String(r[2]).toLowerCase() === who; }).slice(-3);
  sendNoteMail_(to, mine.map(function (r) {
    var L = String(r[7]).split('\n'), text = /^\d{4}檢視模式備註$/.test((L[0] || '').trim()) ? L.slice(1).join('\n') : String(r[7]);
    return { name: String(r[3]), p: String(r[4]), step: String(r[5]), sub: String(r[6]), text: text,
      at: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'MM/dd HH:mm') : String(r[1]) };
  }), true);
}

/* ======================= 第 3 批：AI 代打 ======================= */
var AI_PV = ['gemini', 'claude', 'openai'];
function aiState_() {
  var p = PropertiesService.getScriptProperties(), keys = {}, cfg = {};
  AI_PV.forEach(function (pv) { var k = p.getProperty('ai_key_' + pv); if (k) keys[pv] = '…' + k.slice(-4); });
  try { cfg = JSON.parse(p.getProperty('ai_cfg') || '{}'); } catch (e) {}
  return { cfg: cfg, keys: keys };
}
function aiCall_(req) {
  var pv = String(req.pv || ''); if (AI_PV.indexOf(pv) < 0) return { ok: false, err: 'ai_bad' };
  var key = PropertiesService.getScriptProperties().getProperty('ai_key_' + pv);
  if (!key) return { ok: false, err: 'ai_nokey' };
  var model = String(req.model || '').trim(), sys = String(req.sys || ''), user = String(req.user || ''), json = req.json !== false;
  if (!model) return { ok: false, err: 'ai_bad' };
  var url, opt = { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: {} };
  if (pv === 'gemini') {
    var gc = { temperature: 0.2 }; if (json) gc.responseMimeType = 'application/json';
    if (req.think && typeof req.think === 'object') gc.thinkingConfig = req.think;
    url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
    opt.headers['x-goog-api-key'] = key;
    opt.payload = JSON.stringify({ systemInstruction: { parts: [{ text: sys }] }, contents: [{ role: 'user', parts: [{ text: user }] }], generationConfig: gc });
  } else if (pv === 'claude') {
    url = 'https://api.anthropic.com/v1/messages';
    opt.headers['x-api-key'] = key; opt.headers['anthropic-version'] = '2023-06-01';
    opt.payload = JSON.stringify({ model: model, max_tokens: json ? 8000 : 400, temperature: 0.2, system: sys, messages: [{ role: 'user', content: user }] });
  } else {
    var base = String(req.base || 'https://openrouter.ai/api/v1').trim().replace(/\/+$/, '');
    if (!/^https:\/\/[^\s]+$/.test(base)) return { ok: false, err: 'ai_bad' };
    url = base + '/chat/completions'; opt.headers['Authorization'] = 'Bearer ' + key;
    opt.payload = JSON.stringify({ model: model, temperature: 0.2, messages: [{ role: 'system', content: sys }, { role: 'user', content: user }] });
  }
  var res;
  try { res = UrlFetchApp.fetch(url, opt); } catch (e) { return { ok: false, err: 'ai_net', msg: String(e && e.message || e) }; }
  var code = res.getResponseCode(), t = res.getContentText(), j = null;
  try { j = JSON.parse(t); } catch (e) {}
  if (code < 200 || code >= 300) {
    var m = (j && (j.error && (j.error.message || j.error) || j.message)) || t.slice(0, 300);
    return { ok: false, err: 'ai_http', status: code, msg: typeof m === 'string' ? m : JSON.stringify(m) };
  }
  if (!j) return { ok: false, err: 'ai_empty', msg: '回傳格式看不懂：' + t.slice(0, 200) };
  var text = '';
  if (pv === 'gemini') {
    var c = j.candidates && j.candidates[0];
    text = c && c.content && c.content.parts ? c.content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('') : '';
    if (!text) { var why = (c && c.finishReason) || (j.promptFeedback && j.promptFeedback.blockReason) || ''; return { ok: false, err: 'ai_empty', msg: 'Gemini 沒有回傳內容' + (why ? '（' + why + '）' : '') }; }
  } else if (pv === 'claude') {
    text = (j.content || []).map(function (c2) { return c2.text || ''; }).join('');
  } else {
    var mm = j.choices && j.choices[0] && j.choices[0].message; text = (mm && mm.content) || '';
  }
  if (!text) return { ok: false, err: 'ai_empty', msg: 'AI 沒有回傳內容' };
  return { ok: true, text: text };
}
function aiTest_(req) {
  var pv = String(req.pv || ''), model = String(req.model || ''), out = [];
  var key = PropertiesService.getScriptProperties().getProperty('ai_key_' + pv);
  if (!key) return ['✕ 雲端還沒有這個服務的 API key。請貼上 key，按「存到雲端」。'];
  if (pv === 'gemini') {
    try {
      var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
      var j = null; try { j = JSON.parse(r.getContentText()); } catch (e) {}
      if (r.getResponseCode() !== 200) out.push('✕ key 檢查失敗（HTTP ' + r.getResponseCode() + '）：' + ((j && j.error && j.error.message) || r.getContentText().slice(0, 200)));
      else {
        var names = ((j && j.models) || []).filter(function (m) { return (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0; }).map(function (m) { return String(m.name).replace(/^models\//, ''); });
        var flash = names.filter(function (n) { return /flash/.test(n) && !/image|tts|audio|live|embed/.test(n); });
        out.push('✓ key 正常，雲端可以連到 Google。');
        if (flash.length) out.push('可用的 Flash 型號：' + flash.slice(0, 8).join('、'));
      }
    } catch (e) { out.push('✕ 雲端連不到 Google：' + (e && e.message || e)); }
  }
  var t0 = Date.now(), r2 = aiCall_({ pv: pv, model: model, base: req.base, think: req.think, sys: '你是連線測試。只回覆 OK 兩個字。', user: '測試', json: false });
  if (r2.ok) out.push('✓ 模型「' + model + '」回覆正常（' + ((Date.now() - t0) / 1000).toFixed(1) + ' 秒）：' + String(r2.text).trim().slice(0, 20));
  else out.push('✕ 模型「' + model + '」：' + (r2.status ? 'HTTP ' + r2.status + '・' : '') + (r2.msg || r2.err));
  return out;
}

/* ======================= 第 4 批：擁有者回覆 → 寄給那位主管（帶上下文） ======================= */
function noteText_(r) {   // 主管意見第一行「MMDD檢視模式備註」不顯示
  var L = String(r[7]).split('\n');
  return /^\d{4}檢視模式備註$/.test((L[0] || '').trim()) ? L.slice(1).join('\n') : String(r[7]);
}
function sendReplyMail_(viewer, items, sampleTo) {
  viewer = String(viewer || '').toLowerCase();
  var acc = account_(viewer); if (!acc || acc.role !== '檢視') return;      // 只寄給名單上的檢視帳號
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CFG.NOTES); if (!sh || sh.getLastRow() < 2) return;
  var tz = ss.getSpreadsheetTimeZone(), owner = ownerName_() || '擁有者';
  var tm = function (r) { return r[1] instanceof Date ? r[1].getTime() : 0; };
  var at = function (r) { return r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'MM/dd HH:mm') : String(r[1]); };
  // 這位主管和擁有者之間的對話（不含任何其他主管）
  var mine = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues().filter(function (r) {
    if (!r[0]) return false;
    var e = String(r[2]).toLowerCase(), t = String(r[8]).toLowerCase();
    return t ? t === viewer : e === viewer;
  }).sort(function (a, b) { return tm(a) - tm(b); });
  var ids = items.map(function (x) { return String(x.id); });
  var news = mine.filter(function (r) { return ids.indexOf(String(r[0])) >= 0; });
  if (!news.length) return;
  var keys = [];
  news.forEach(function (r) { var k = String(r[4]); if (keys.indexOf(k) < 0) keys.push(k); });
  var cards = keys.map(function (k) {
    var th = mine.filter(function (r) { return String(r[4]) === k; }), first = -1, last = -1;
    th.forEach(function (r, i) { if (ids.indexOf(String(r[0])) >= 0) { if (first < 0) first = i; last = i; } });
    var show = th.slice(Math.max(0, first - 3), last + 1), ref = show.filter(function (r) { return !String(r[8]); }).pop() || show[0];
    var where = [String(ref[5] || ''), String(ref[6] || '')].filter(function (x) { return x; }).join('／');
    var msgs = show.map(function (r) {
      var fromOwner = !!String(r[8]), isNew = ids.indexOf(String(r[0])) >= 0;
      var txt = mailEsc_(fromOwner ? String(r[7]) : noteText_(r)).replace(/\n/g, '<br>');
      if (fromOwner) return '<div style="background:#FFFDF8;border-radius:12px;padding:10px 13px 11px;margin-top:9px;' + (isNew ? 'border:1px solid #E7C9B8;' : 'opacity:.82;') + '">'
        + '<div style="font-size:12.5px;font-weight:700;color:#9C443A;">' + mailEsc_(owner) + ' 回覆<span style="font-weight:400;color:#A89F94;">　' + at(r) + (isNew ? '' : '・之前') + '</span></div>'
        + '<div style="font-size:15px;line-height:1.75;color:#393130;margin-top:3px;">' + txt + '</div></div>';
      return '<div style="margin-top:9px;padding:0 2px;"><div style="font-size:12.5px;color:#8A6A3A;">你說<span style="color:#A89F94;">　' + at(r) + '</span></div>'
        + '<div style="font-size:14px;line-height:1.7;color:#726963;margin-top:2px;">' + txt + '</div></div>';
    }).join('');
    return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px;"><tr>'
      + '<td style="background:#F8EFE2;border-left:4px solid #D9822B;border-radius:14px;padding:13px 15px 14px;">'
      + '<div style="font-size:14.5px;font-weight:700;color:#393130;line-height:1.45;">' + mailEsc_(nmP_(k) || '（沒有指定專案）') + '</div>'
      + (where ? '<div style="font-size:12px;color:#8A6A3A;margin-top:2px;">' + mailEsc_(where) + '</div>' : '')
      + msgs + '</td></tr></table>';
  }).join('');
  var n = news.length, t0 = at(news[0]), t1 = at(news[n - 1]);
  var html = mailFrame_({
    pre: owner + '：' + String(news[0][7]).replace(/\s+/g, ' ').slice(0, 80),
    head: mailHead_((sampleTo ? '範例・' : '') + '回覆通知', mailEsc_(owner) + ' 回覆了你 ' + n + ' 則意見',
      mailEsc_(t0 === t1 ? t0 : t0 + ' – ' + t1.slice(-5)) + '・只有你收到這封信', ''),
    body: cards,
    cta: { url: CFG.SITE, text: '打開工作管理系統看回覆' },
    foot: '這封信只寄給你，回覆的內容也只有你看得到。<br>同一段時間內的多則回覆會合併成一封。'
  });
  var plain = owner + ' 回覆了你 ' + n + ' 則意見：\n\n' + news.map(function (r) { return '・' + at(r) + '　' + nmP_(r[4]) + '\n　' + String(r[7]).replace(/\n/g, '\n　'); }).join('\n\n') + '\n\n打開工作管理系統：' + CFG.SITE;
  MailApp.sendEmail({ to: sampleTo || viewer, subject: (sampleTo ? '（範例）' : '') + '【工作管理系統】' + owner + ' 回覆了你 ' + n + ' 則意見', htmlBody: html, body: plain, name: '工作管理系統' });
}
/* 手動執行：用最近一則回覆寄一封「範例」給擁有者自己（不會寄給主管），看信件長相 */
function previewReplyMail() {
  var to = ownerEmail_(); if (!to) return '找不到擁有者';
  var sh = SpreadsheetApp.getActive().getSheetByName(CFG.NOTES); if (!sh || sh.getLastRow() < 2) return '還沒有意見';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues().filter(function (r) { return r[0] && String(r[8]); });
  if (!rows.length) return '還沒有回覆過';
  var r = rows[rows.length - 1];
  sendReplyMail_(String(r[8]), [{ id: String(r[0]) }], to);
  return '已寄範例給擁有者';
}

/* ======================= 第 4 批：每週二 13:20 週報信（只寄給擁有者） ======================= */
function installWeekly_() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { var h = tr.getHandlerFunction(); if (h === 'weeklyArm' || h === 'weeklyReport') ScriptApp.deleteTrigger(tr); });
  // Google 的每週排程會差前後 15 分鐘，所以週二中午先排一個「13:20 準時」的單次排程
  ScriptApp.newTrigger('weeklyArm').timeBased().onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(12).nearMinute(0).inTimezone('Asia/Taipei').create();
}
function weeklyArm() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'weeklyReport') ScriptApp.deleteTrigger(tr); });
  var day = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  var at = Utilities.parseDate(day + ' 13:20:00', 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  if (at.getTime() - Date.now() < 60 * 1000) { weeklyReport(); return; }
  ScriptApp.newTrigger('weeklyReport').timeBased().at(at).create();
}
/* 手動執行：立刻寄一封標「測試」的週報信給擁有者 */
function testWeekly() { return weeklyReport({ test: true }); }

/* ---- 步驟箭頭：照網頁版（流程卡 chain、手機版專案卡箭頭）在雲端算一次 ---- */
function wkGrid_(name, need) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name); if (!sh) return null;
  var v = sh.getDataRange().getValues();
  for (var r = 0; r < Math.min(15, v.length); r++) {
    var h = v[r].map(function (x) { return String(x).replace(/\s/g, ''); });
    if (need.every(function (k) { return h.indexOf(k) >= 0; })) return { col: function (names) { for (var i = 0; i < names.length; i++) { var j = h.indexOf(names[i]); if (j >= 0) return j; } return -1; }, rows: v.slice(r + 1) };
  }
  return null;
}
function wkFlow_() {
  var steps = {}, rules = [], G = wkGrid_('循環步驟表', ['類別', '步驟號']);
  if (G) {
    var ci = G.col(['類別']), ni = G.col(['步驟號']), mi = G.col(['步驟名稱']), ki = G.col(['節點類型']);
    G.rows.forEach(function (r) {
      var cat = String(r[ci] || '').trim(), no = parseFloat(r[ni]); if (!cat || isNaN(no)) return;
      (steps[cat] = steps[cat] || []).push({ no: no, name: mi >= 0 ? String(r[mi] || '').trim() : '', kind: (ki >= 0 && String(r[ki] || '').trim()) || '執行' });
    });
    Object.keys(steps).forEach(function (k) { steps[k].sort(function (a, b) { return a.no - b.no; }); });
  }
  var R = wkGrid_('週期任務', ['任務名稱']);
  if (R) {
    var n = R.col(['任務名稱']), tg = R.col(['觸發型態']), ty = R.col(['週期類型']), dc = R.col(['週幾/每月幾號', '週幾／每月幾號', '週幾']), ca = R.col(['對應類別']), rg = R.col(['展開步驟範圍']);
    var LIM = { '每週': [1, 7], '每月': [1, 31], '每月第N工作天': [1, 23], '每季': [1, 31] };
    R.rows.forEach(function (r) {
      var g = function (i) { return i >= 0 ? String(r[i] == null ? '' : r[i]).trim() : ''; };
      var x = { name: g(n), trig: g(tg), type: g(ty), day: parseFloat(g(dc)), cat: g(ca), rng: g(rg) }; if (!x.name) return;
      var ok = ['單日到期', '日期起跑循環', '事件起跑循環'].indexOf(x.trig) >= 0 && ['每週', '每月', '每月第N工作天', '每季', '遇到才開始'].indexOf(x.type) >= 0;
      if (ok && !(x.trig === '事件起跑循環' || x.type === '遇到才開始')) { var L = LIM[x.type]; if (isNaN(x.day) || x.day !== Math.floor(x.day) || x.day < L[0] || x.day > L[1]) ok = false; }
      var sm = steps[x.cat] || []; if (ok && !sm.length) ok = false;
      if (ok && x.rng) {
        var m = /^(\d+)\s*-\s*(\d+)$/.exec(x.rng);
        if (!m) ok = false; else { x.a = +m[1]; x.b = +m[2]; if (!sm.some(function (s) { return s.no >= x.a && s.no <= x.b; })) ok = false; }
      }
      if (ok) rules.push(x);
    });
  }
  return { steps: steps, rules: rules };
}
function wkAgg_(ts) {
  if (ts.every(function (t) { return t.st === '已完成'; })) return '已完成';
  var open = ts.filter(function (t) { return t.st !== '已完成'; }), has = function (s) { return open.some(function (t) { return t.st === s; }); };
  if (has('逾期')) return '逾期';
  if (open.every(function (t) { return t.st === '暫停'; })) return '暫停';
  return has('進行中') ? '進行中' : (has('等待中') ? '等待中' : '未開始');
}
/* 一個案子（類別＋專案）的步驟節點；同網頁版 chain（不含推測日期） */
function wkChain_(inst, FL) {
  var sm = FL.steps[inst.cat] || [], rule = null, hasFk = false;
  inst.tasks.forEach(function (t) {
    if (!t.fk || rule) return; hasFk = true;
    var m = /^(.*)\|(\d{4}-\d{2}-\d{2})(·\d+)?$/.exec(t.fk);
    if (m) rule = FL.rules.filter(function (r) { return r.cat === inst.cat && r.name === m[1]; })[0] || null;
  });
  if (!rule && !hasFk) FL.rules.forEach(function (r) {
    if (r.cat !== inst.cat || inst.p.indexOf(r.name + '（') !== 0 || !/^\d{4}-\d{2}-\d{2}/.test(inst.p.slice(r.name.length + 1))) return;
    if (!rule || r.name.length > rule.name.length) rule = r;
  });
  if (rule && rule.rng) sm = sm.filter(function (s) { return s.no >= rule.a && s.no <= rule.b; });
  var inR = {}, by = {}, extras = [], closed = false;
  sm.forEach(function (s) { inR[s.no] = 1; });
  inst.tasks.forEach(function (t) {
    if (t.close) { closed = true; extras.push(t); return; }
    if (t.stp && inR[t.stp]) (by[t.stp] = by[t.stp] || []).push(t); else extras.push(t);
  });
  // 疑似多輪混在一起：只列任務，不畫箭頭
  var endDay = null, later = [], ts = inst.tasks;
  var closes = ts.filter(function (t) { return t.close && (t.s || t.fin); });
  if (closes.length) {
    endDay = closes.map(function (t) { return t.s || t.fin; }).sort()[0];
    later = ts.filter(function (t) { return !t.close && t.s && t.s > endDay; });
  } else if (sm.length) {
    var lt = by[sm[sm.length - 1].no];
    if (lt && lt.length && lt.every(function (t) { return t.st === '已完成'; })) {
      endDay = lt.map(function (t) { return t.fin || t.e; }).filter(function (x) { return x; }).sort().slice(-1)[0] || null;
      if (endDay) later = ts.filter(function (t) {
        if (t.close || !t.stp || !t.s || t.s <= endDay) return false;
        return ts.some(function (x) { return x !== t && x.stp === t.stp && x.st === '已完成' && x.s && x.s <= endDay; });
      });
    }
  }
  if (endDay && later.length) return { nodes: [], extras: [], closed: closed, roundDone: false, cur: null, mixed: true, n: sm.length };
  var maxL = 0; Object.keys(by).forEach(function (k) { if (+k > maxL) maxL = +k; });
  var openT = ts.filter(function (t) { return t.st !== '已完成' && !t.close; });
  var pausedAll = openT.length > 0 && openT.every(function (t) { return t.st === '暫停'; });
  var nodes = [];
  sm.forEach(function (tp) {
    var list = by[tp.no];
    if (list && list.every(function (t) { return t.skip; })) { nodes.push({ tp: tp, skip: 'user' }); return; }
    if (list) {
      var agg = wkAgg_(list), ends = list.filter(function (t) { return t.s && t.e; }).map(function (t) { return t.e; }).sort();
      nodes.push({ tp: tp, firm: true, done: agg === '已完成', st: agg, e: ends.length ? ends[ends.length - 1] : null }); return;
    }
    if (closed) { nodes.push({ tp: tp, skip: 'closed' }); return; }
    if (tp.kind === '選配') { nodes.push({ tp: tp, skip: 'opt' }); return; }
    if (tp.no < maxL) { nodes.push({ tp: tp, gap: true }); return; }
    nodes.push(pausedAll ? { tp: tp, hold: true } : { tp: tp, pred: true });
  });
  var remaining = nodes.filter(function (n) { return !n.skip && !(n.firm && n.done); });
  var extrasOpen = extras.filter(function (t) { return t.st !== '已完成' && !t.close; });
  var cur = null;
  for (var j = 0; j < nodes.length; j++) { var x = nodes[j]; if (x.skip || x.gap || (x.firm && x.done)) continue; cur = j; break; }
  return { nodes: nodes, extras: extras, closed: closed, roundDone: closed || (!remaining.length && !extrasOpen.length), cur: cur, mixed: false, n: sm.length };
}
/* 案子清單＋狀態徽章（同手機版專案總覽：已完成的不列；逾期在前，其餘依日期） */
function wkProjects_(T, FL) {
  var g = {}, out = [];
  T.all.forEach(function (t) { if (!t.p) return; var k = t.cat + '\u0001' + t.p; (g[k] = g[k] || { cat: t.cat, p: t.p, tasks: [] }).tasks.push(t); });
  Object.keys(g).forEach(function (k) {
    var inst = g[k], real = inst.tasks.filter(function (t) { return !t.skip && !t.close; }); if (!real.length) return;
    inst.tasks.sort(function (a, b) { return ((a.stp || 0) - (b.stp || 0)) || String(a.s || '9999').localeCompare(String(b.s || '9999')); });
    inst.ch = wkChain_(inst, FL);
    var open = real.filter(function (t) { return t.st !== '已完成'; }); if (inst.ch.roundDone || !open.length) return;
    var by = function (s) { return open.filter(function (t) { return t.st === s; }); };
    var first = function (list, f) { return list.map(f).filter(function (x) { return x; }).sort()[0] || ''; };
    var e = function (t) { return t.e; }, sx;
    if (by('逾期').length) { sx = first(by('逾期'), e); inst.stat = { st: '逾期', txt: '逾期 ' + md_(sx), r: 0, d: sx }; }
    else if (open.every(function (t) { return t.st === '暫停'; })) inst.stat = { st: '暫停', txt: '暫停', r: 4, d: '9' };
    else if (by('進行中').length) { sx = first(by('進行中'), e); inst.stat = { st: '進行中', txt: '進行中' + (sx ? ' ' + md_(sx) : ''), r: 1, d: sx }; }
    else if (by('等待中').length) { sx = first(by('等待中'), e); inst.stat = { st: '等待中', txt: '等待中' + (sx ? ' ' + md_(sx) : ''), r: 2, d: sx }; }
    else { sx = first(open, function (t) { return t.s || t.e; }); inst.stat = { st: '未開始', txt: '未開始' + (sx ? ' ' + md_(sx) : ''), r: 3, d: sx }; }
    inst.open = open; out.push(inst);
  });
  out.sort(function (a, b) { return (a.stat.r - b.stat.r) || String(a.stat.d || '9').localeCompare(String(b.stat.d || '9')) || nmP_(a.p).localeCompare(nmP_(b.p), 'zh-Hant'); });
  return out;
}
/* 打開系統並跳到這個專案的這一步：#pj=代碼.步驟號（代碼＝類別＋專案的雜湊，網頁用同一個算法對回去；信裡不放專案全名） */
function pjId_(cat, p) {
  var s = String(cat) + '\u0001' + String(p), h = 0x811c9dc5;
  for (var i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
  return h.toString(36);
}
function wkLink_(inst, no) { return CFG.SITE + '#pj=' + pjId_(inst.cat, inst.p) + (no != null && no !== '' ? '.' + no : ''); }
/* 箭頭的樣式放在 <style>（同樣的三角形重複很多次，全寫在每一格信會太大、Gmail 會截斷）；
   顏色寫在每一格上，萬一 <style> 被拿掉，箭頭會變成一格一格的色塊，內容還是看得到 */
var WK_CLR = { done: ['#D3E2D6', '#4F6B58'], skip: ['#EEE9E1', '#A89F94'], more: ['#F2ECE3', '#8C8078'], od: ['#B43E32', '#FFFFFF'], cur: ['#487F80', '#FFFFFF'], fut: ['#E6E1EF', '#6D6480'] };
var WK_CARD = '#F8F3EA';
function wkCss_() {
  var c = '.wa{table-layout:fixed;margin-top:9px;font-size:12.5px;line-height:28px}'
    + '.wa td{padding:0;height:28px}.wa a{display:block;text-align:center;white-space:nowrap;overflow:hidden;text-decoration:none;font-weight:600}'
    + '.wa a.w{text-align:left;padding:0 0 0 9px;text-overflow:ellipsis;font-weight:700}.wa a.m{font-weight:500}.wa small{font-size:11.5px;font-weight:400}'
    + '.wa i{display:block;width:0;height:0;font-size:0;line-height:0;border-style:solid;border-width:14px 0 14px 8px}.wa b{display:block;width:0;height:0;font-size:0;line-height:0;border-style:solid;border-width:14px 0 14px 5px}';
  Object.keys(WK_CLR).forEach(function (k) {
    var v = WK_CLR[k][0];
    c += '.wa i.' + k + '{border-color:' + WK_CARD + ' ' + WK_CARD + ' ' + WK_CARD + ' ' + v + '}.wa b.' + k + '{border-color:' + v + ' ' + v + ' ' + v + ' ' + WK_CARD + '}';
  });
  return c + '.wc{background:' + WK_CARD + ';border-radius:14px;padding:11px 12px 12px}.wn{font-size:14.5px;font-weight:700;color:#393130;text-decoration:none}.ws{font-size:11.5px;color:#A89F94}'
    + '.wb{display:inline-block;font-size:11.5px;font-weight:700;padding:2px 9px;border-radius:10px}';
}
/* 一列步驟箭頭：做完的收成一格、目前／逾期節點放大寫步驟名和日期、後面最多 2 格，其餘 +n（同手機版） */
function wkArrows_(inst) {
  var ch = inst.ch, all = ch.nodes.filter(function (n) { return n.skip !== 'opt' && n.skip !== 'closed'; });
  if (!all.length) return '';
  var cur = ch.cur != null ? ch.nodes[ch.cur] : null;
  var K = all.map(function (n) { return n.skip ? 'skip' : (n.firm && n.done ? 'done' : (n.firm && n.st === '逾期' ? 'od' : (n === cur ? 'cur' : 'fut'))); });
  var items = [], j = 0;
  while (j < all.length && (K[j] === 'done' || K[j] === 'skip')) j++;
  if (j >= 2) items.push({ k: 'done', t: all[0].tp.no + '–' + all[j - 1].tp.no + ' ✓', no: all[j - 1].tp.no });
  else if (j === 1) items.push({ k: 'done', t: String(all[0].tp.no), no: all[0].tp.no });
  var last = -1; for (var x = j; x < all.length; x++) if (K[x] === 'od' || K[x] === 'cur') last = x;
  if (last < 0) last = j - 1;
  for (x = j; x < all.length; x++) {
    if (x > last + 2) { items.push({ k: 'more', t: '+' + (all.length - x), no: all[x].tp.no }); break; }
    var n = all[x];
    if (K[x] === 'od' || K[x] === 'cur') items.push({ k: K[x], wide: true, t: n.tp.no + ' ' + n.tp.name, sub: n.e ? (K[x] === 'od' ? '逾期 ' : '') + md_(n.e) : (n.pred ? '還沒排' : ''), no: n.tp.no });
    else items.push({ k: K[x], t: String(n.tp.no), no: n.tp.no });
  }
  var cells = '', hasWide = false;
  items.forEach(function (it, i) {
    var c = WK_CLR[it.k], nx = items[i + 1];
    if (it.wide) hasWide = true;
    cells += '<td' + (it.wide ? '' : ' width="' + Math.round(10 + 7.4 * String(it.t).length) + '"') + ' height="28" bgcolor="' + c[0] + '"' + (i === 0 ? ' style="border-radius:6px 0 0 6px"' : '') + '>'
      + '<a href="' + wkLink_(inst, it.no) + '"' + (it.wide ? ' class="w"' : (it.k === 'more' ? ' class="m"' : '')) + ' style="color:' + c[1] + ';text-decoration:none;white-space:nowrap;overflow:hidden">'
      + mailEsc_(it.t) + (it.sub ? '&nbsp; <small>' + mailEsc_(it.sub) + '</small>' : '') + '</a></td>'
      + '<td width="8" bgcolor="' + WK_CARD + '"><i class="' + it.k + '"></i></td>'
      + (nx ? '<td width="5" bgcolor="' + WK_CLR[nx.k][0] + '"><b class="' + nx.k + '"></b></td>' : '');
  });
  if (!hasWide) cells += '<td></td>';
  return '<table role="presentation" class="wa" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' + cells + '</tr></table>';
}
function weeklyReport(opt) {
  opt = opt && typeof opt === 'object' && !opt.triggerUid ? opt : {};
  var to = ownerEmail_(); if (!to) return '找不到擁有者';
  var T = readTasks_(); if (!T) return '讀不到任務主表';
  var today = T.today, end = addD_(today, 6), list = wkProjects_(T, wkFlow_());
  var html = wkMail_(T, list, !!opt.test);
  var nOv = list.filter(function (i) { return i.stat.st === '逾期'; }).length;
  var plain = list.map(function (i) {
    var c = i.ch.cur != null ? i.ch.nodes[i.ch.cur] : null;
    return '・' + nmP_(i.p) + '（' + i.stat.txt + '）' + (c ? '　第 ' + c.tp.no + ' 步 ' + c.tp.name + (i.ch.n ? '／共 ' + i.ch.n + ' 步' : '') : '');
  }).join('\n');
  MailApp.sendEmail({ to: to, subject: (opt.test ? '（測試）' : '') + '【工作管理系統】週報 ' + md_(today) + '（' + wdOf_(today) + '）手上案子 ' + list.length + ' 件' + (nOv ? '・逾期 ' + nOv : ''),
    htmlBody: html, body: md_(today) + ' 手上案子：\n' + plain + '\n\n打開工作管理系統：' + CFG.SITE, name: '工作管理系統' });
  return '已寄出（' + list.length + ' 個專案，信件 ' + Math.round(html.length / 1024) + ' KB）';
}
function wkMail_(T, list, test) {
  var esc = mailEsc_, today = T.today, end = addD_(today, 6);
  var STC = { '逾期': ['#FFFFFF', '#B43E32'], '進行中': ['#487F80', '#DFEDEC'], '等待中': ['#776395', '#EAE6F2'], '未開始': ['#898985', '#EEEBE5'], '暫停': ['#A56B17', '#F3E8D6'] };
  var cards = list.map(function (i) {
    var c = STC[i.stat.st] || STC['未開始'], cur = i.ch.cur != null ? i.ch.nodes[i.ch.cur] : null;
    var arw = wkArrows_(i), nS = i.ch.nodes.filter(function (n) { return n.skip !== 'opt' && n.skip !== 'closed'; }).length;
    var sub = [i.cat, nS ? '共 ' + nS + ' 步' : ''].filter(function (x) { return x; }).join('・');
    if (!arw) arw = '<a href="' + wkLink_(i, null) + '" style="display:block;margin-top:7px;font-size:12.5px;color:#8C8078;text-decoration:none;">'
      + (i.ch.mixed ? '疑似多輪混在一起，打開系統整理 &rsaquo;' : '沒有流程步驟・' + i.open.length + ' 筆子任務還沒完成 &rsaquo;') + '</a>';
    return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:10px"><tr><td class="wc" bgcolor="' + WK_CARD + '" style="padding:11px 12px 12px">'
      + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>'
      + '<td valign="top" style="line-height:1.4"><a href="' + wkLink_(i, cur ? cur.tp.no : null) + '" class="wn" style="color:#393130;text-decoration:none">' + esc(nmP_(i.p)) + '</a>'
      + (sub ? '<span class="ws">&nbsp;&nbsp;' + esc(sub) + '</span>' : '') + '</td>'
      + '<td valign="top" align="right" style="white-space:nowrap;padding-left:8px"><span class="wb" style="background:' + c[1] + ';color:' + c[0] + '">' + esc(i.stat.txt) + '</span></td>'
      + '</tr></table>' + arw + '</td></tr></table>';
  }).join('');
  // 下週預計進度：下週（今天～6 天後）預計完成、還沒做完的子任務
  var nxt = list.map(function (i) {
    var ev = i.open.filter(function (t) { return t.st !== '暫停' && t.e && t.e >= today && t.e <= end; }).sort(function (a, b) { return a.e < b.e ? -1 : 1; });
    return { i: i, ev: ev };
  }).filter(function (x) { return x.ev.length; }).sort(function (a, b) { return a.ev[0].e < b.ev[0].e ? -1 : 1; });
  var nxtH = nxt.map(function (x) {
    return '<div style="margin-top:10px;"><a href="' + wkLink_(x.i, x.ev[0].stp || null) + '" style="font-size:14px;font-weight:700;color:#393130;text-decoration:none;">&#9654;&nbsp;' + esc(nmP_(x.i.p)) + '</a>'
      + x.ev.map(function (t) { return '<div style="font-size:13.5px;color:#4A403C;padding-left:14px;line-height:1.65;">' + esc(t.n) + '<span style="color:#2F6363;white-space:nowrap;">（' + md_(t.e) + ' 週' + wdOf_(t.e) + '）</span></div>'; }).join('') + '</div>';
  }).join('');
  var nOv = list.filter(function (i) { return i.stat.st === '逾期'; }).length, nEv = nxt.reduce(function (a, x) { return a + x.ev.length; }, 0);
  var sec = function (t, note, h) { return '<div style="font-size:13px;font-weight:700;letter-spacing:2px;color:#85372F;margin-top:18px;">' + t + '</div>' + (note ? '<div style="font-size:12px;color:#A89F94;margin-top:3px;">' + note + '</div>' : '') + h; };
  var body = sec('手上案子', '點專案名稱或箭頭，會打開系統跳到那一步', cards || '<div style="font-size:14px;color:#726963;margin-top:8px;">目前沒有進行中的專案</div>')
    + '<div style="height:1px;line-height:1px;background:#EFE7DB;margin:24px 0 2px;">&nbsp;</div>'
    + sec('下週預計進度（' + md_(today) + '～' + md_(end) + '）', '', nxtH || '<div style="font-size:14px;color:#726963;margin-top:8px;">下週沒有預計完成的子任務</div>');
  return mailFrame_({
    css: wkCss_(),
    pre: '手上案子 ' + list.length + ' 件' + (nOv ? '・逾期 ' + nOv : '') + '・下週預計完成 ' + nEv + ' 筆',
    head: mailHead_((test ? '測試・' : '') + '週報・' + md_(today) + '（' + wdOf_(today) + '）', '手上案子 ' + list.length + ' 件',
      (nOv ? '其中 ' + nOv + ' 件有逾期・' : '') + '下週預計完成 ' + nEv + ' 筆子任務', ''),
    body: body,
    cta: { url: CFG.SITE, text: '打開工作管理系統' },
    foot: '每週二 13:20 自動寄出，只寄給你。<br>依〈任務主表〉最後儲存的內容整理；沒按「儲存」的改動不會出現在信裡。'
  });
}
