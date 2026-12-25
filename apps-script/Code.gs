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
  CORE: ['任務主表', '設定', '循環步驟表', '停用步驟', '假日表', '週期任務', '短名'],     // 登入先給這幾張
  REST: ['範本庫', 'Skill庫', '商品更新', 'Agent Memory'],                     // 畫面出來後在背景補
  LOG: '操作紀錄', LOG_DAYS: 7, LIB_DAYS: 183, TPL_MAX: 3000,
  ACC: '帳號', STAGE: '暫存區', STAGE_DATA: '暫存資料', NOTES: '主管意見',
  CHUNK: 40000,
  SITE: 'https://e0976305679-lgtm.github.io/work-manager/',
  LOGO: 'https://e0976305679-lgtm.github.io/work-manager/mail-logo.png',
  SUB: '訂閱'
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
  if (!newTabs_()) sheet_(CFG.STAGE, ['時間', '裝置', '帳號', '動作', '專案', '子任務', '欄位', '原值', '新值', '狀態'])
    .getRange('A2:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  var sd = sheet_(CFG.STAGE_DATA, ['未儲存變更的完整內容（系統用，請勿手改）']);
  sd.hideSheet();
  sheet_(CFG.NOTES, ['意見ID', '時間', '信箱', 'Google 名稱', '專案', '步驟', '子任務', '內容', '回覆對象', '擁有者已讀', '主管已讀'])
    .getRange('B2:B').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  // 專案短名（月曆標籤、甘特圖標題用）：自動縮得不好時，在這頁填一行就會覆蓋
  if (!newTabs_()) {
    var sn = sheet_('短名', ['專案全名（照任務主表的專案欄完整貼上）', '短名（建議 6 個字以內）']);
    sn.setColumnWidth(1, 420); sn.setColumnWidth(2, 200);
  }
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
  installDigest_();   // 每個工作天早上 8 點寄「今日待辦＋已逾期」給擁有者（也讓「排程」權限在授權時一起給）
  installWeekly_();   // 每週二 13:20 寄週報信給擁有者
  subSheet_();        // 主管訂閱（每日回報／週報）
  installSub_();      // 每 10 分鐘看一次有沒有該寄的訂閱信（也順便檢查每日信、週報有沒有如期寄出）
  alertTo_();         // 記住出錯通知要寄給誰（〈帳號〉頁讀不到時也寄得出去）
  libSheets9_();      // 第 9 批：〈Skill庫〉〈商品更新〉〈修改紀錄〉，〈循環步驟表〉〈範本庫〉補新欄
  try { folderPath9_([L9.ROOT]); } catch (e) {}   // 也讓「雲端硬碟」權限在授權時一起給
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
function doGet(e) {
  var code = e && e.parameter && e.parameter.unsub;
  if (code) return unsubPage_(String(code));
  return out_({ ok: true, app: '工作管理系統', v: 19 });
}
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
  var out = { ok: true, sess: sess, me: me_(acc, gname) };
  if (req.load) { acc.gname = gname; out.data = API.load(req.load, acc); }      // 登入和第一次讀取併成一趟
  return out;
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
/* ---- v20：分頁整併。程式一律用舊的表名讀，這裡把 12 頁的新版面換回舊欄位；沒有〈流程表〉時就照舊讀 ---- */
var TC_ = {};                                                   // 同一次執行裡，每張表只讀一次
function newTabs_() { return !!SpreadsheetApp.getActive().getSheetByName('流程表'); }
function raw_(name) {
  if (TC_[name] !== undefined) return TC_[name];
  var sh = SpreadsheetApp.getActive().getSheetByName(name); if (!sh) return TC_[name] = null;
  var v = sh.getDataRange().getValues(), n = v.length;
  while (n > 1 && v[n - 1].every(function (x) { return x === '' || x == null; })) n--;     // 尾巴的空白列不傳
  return TC_[name] = v.slice(0, n);
}
/* 找表頭列，回傳 [{欄名: 值}] */
function objs_(v, need) {
  for (var r = 0; v && r < Math.min(12, v.length); r++) {
    var h = v[r].map(k9_);
    if (need.every(function (n) { return h.indexOf(n) >= 0; })) return v.slice(r + 1).map(function (x) { var o = {}; h.forEach(function (k, i) { if (k && o[k] == null) o[k] = x[i]; }); return o; });
  }
  return [];
}
var OLD_ = {
  '循環步驟表': function () {
    var H = ['類別', '步驟號', '名稱', '對照鍵（勿動）', '預估工時', '等待天數', '節點類型', '網址・路徑', '步驟', '提示詞／指令', '交棒', '參考', '週期類型', '週幾/每月幾號', '執行者', '協作範圍', '不套用的專案'];
    return [H.map(function (h) { return h === '名稱' ? '步驟名稱' : h; })].concat(objs_(raw_('流程表'), ['列別', '步驟號'])
      .filter(function (o) { return o['列別'] === '步驟' && !String(o['停用']).trim(); }).map(function (o) { return H.map(function (h) { return o[h] == null ? '' : o[h]; }); }));
  },
  /* 停用的步驟：只給名稱等基本欄（不含 SOP），舊專案做過的那一步才叫得出名字 */
  '停用步驟': function () {
    var H = ['類別', '步驟號', '名稱', '預估工時', '等待天數', '節點類型', '週期類型', '週幾/每月幾號'];
    return [H.map(function (h) { return h === '名稱' ? '步驟名稱' : h; })].concat(objs_(raw_('流程表'), ['列別', '步驟號'])
      .filter(function (o) { return o['列別'] === '步驟' && String(o['停用']).trim(); }).map(function (o) { return H.map(function (h) { return o[h]; }); }));
  },
  '週期任務': function () {
    var H = ['名稱', '觸發型態', '週期類型', '週幾/每月幾號', '備註', '類別', '步驟號', '每月合併', '起用日'];
    return [['任務名稱', '觸發型態', '週期類型', '週幾/每月幾號', '備註', '對應類別', '展開步驟範圍', '每月合併', '起用日']].concat(objs_(raw_('流程表'), ['列別', '步驟號'])
      .filter(function (o) { return o['列別'] === '規則' && !String(o['停用']).trim(); }).map(function (o) {
        var g = String(o['步驟號']).trim(), m = /^(\d+)(?:\s*[～~-]\s*(\d+))?$/.exec(g);
        o['步驟號'] = m ? m[1] + '-' + (m[2] || m[1]) : (g === '全部' ? '' : g);
        return H.map(function (h) { return o[h]; });
      }));
  },
  '假日表': function () { return [['日期', '名稱']].concat(pair_('假日日期', '假日名稱')); },
  '短名': function () { return [['專案全名', '短名']].concat(pair_('專案全名（照任務主表的專案欄完整貼上）', '短名（建議6個字以內）')); }
};
function pair_(a, b) { return objs_(raw_('設定'), [a, b]).filter(function (o) { return o[a] !== ''; }).map(function (o) { return [o[a], o[b]]; }); }
function tab_(name) { return OLD_[name] && newTabs_() ? OLD_[name]() : raw_(name); }
function readSheets_(names) {
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone(), out = [];
  names.forEach(function (n) {
    var v = tab_(n); if (v) out.push({ name: n, values: v.map(function (row) { return row.map(function (x) { return ser_(x, tz); }); }) });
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
    if (req.part === 'rest') return { ok: true, part: 'rest', sheets: readSheets_(CFG.REST), ai: aiState_(), lib9: lib9State_() };
    var core = req.part === 'core', out = {
      ok: true, part: core ? 'core' : 'all', me: me_(who, who.gname), sheets: readSheets_(core ? CFG.CORE : CFG.CORE.concat(CFG.REST)),
      stage: req.noStage ? null : stageInfo_(), tz: ss.getSpreadsheetTimeZone(), notes: notesFor_(who),
      backupUrl: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx', sheetUrl: ss.getUrl(),
      lib9: core ? { owner: ownerName_(), v9: tplIsV9_(), loading: true } : lib9State_()
    };
    if (!core) { out.ai = aiState_(); fillBodies_(out.sheets); }           // 舊網頁一次全拿：長範本先補回內文
    return out;
  },
  /* 每次操作：寫一列以上的紀錄到〈暫存區〉，並更新完整的未儲存內容 */
  stage: function (req, who) {
    needEdit_(who);
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var now = new Date();
      var log = (req.log || []).filter(function (r) { return r && r.length; });
      if (log.length) {
        stageRows_(log.map(function (r) { return [now, req.device || '', who.email, r[0] || '', r[1] || '', r[2] || '', r[3] || '', clip_(r[4]), clip_(r[5]), '未儲存']; }));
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
        if (op.row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
        if (op.type === 'new') ensureFormulas_(sh, op.row);
        op.writes.forEach(function (w) { writeCell_(sh.getRange(w.col + op.row), w, tz); });
      });
      if (req.tpl && !tplIsV9_(ss)) writeTemplates_(ss, req.tpl);   // 第 9 批起範本改成一筆一筆存（lib），舊網頁送來的整張範本不寫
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
  notes: function (req, who) { return { ok: true, notes: (who.role === '編輯' && req.preview) ? [] : notesFor_(who) }; },
  /* 主管訂閱：只讀寫自己那一列；擁有者（預覽主管畫面時）只能看預覽、試寄給自己 */
  /* 第 9 批：資料庫 */
  lib: function (req, who) { needEdit_(who); var lock = LockService.getScriptLock(); lock.waitLock(20000); try { return libSave_(req, who); } finally { lock.releaseLock(); } },
  libAct: function (req, who) { needEdit_(who); var lock = LockService.getScriptLock(); lock.waitLock(20000); try { return libAct_(req, who); } finally { lock.releaseLock(); } },
  flow: function (req, who) { needEdit_(who); var lock = LockService.getScriptLock(); lock.waitLock(30000); try { return flow_(req, who); } finally { lock.releaseLock(); } },
  tplBodies: function (req, who) { needEdit_(who); return tplBodies_(); },
  libState: function (req, who) { needEdit_(who); return { ok: true, lib9: lib9State_() }; },
  up: function (req, who) { needEdit_(who); return up9_(req); },
  fget: function (req, who) { needEdit_(who); return fget9_(req); },
  pufolder: function (req, who) { needEdit_(who); return puFolder9_(req); },
  ls: function (req, who) { needEdit_(who); return ls9_(req); },
  cred: function (req, who) { needEdit_(who); var lock = LockService.getScriptLock(); lock.waitLock(20000); try { return cred9_(req, who); } finally { lock.releaseLock(); } },
  subGet: function (req, who) { return { ok: true, sub: subState_(who) }; },
  subSet: function (req, who) {
    if (who.role !== '檢視') return { ok: false, err: 'sub_owner' };
    var kind = req.kind === 'daily' ? 'daily' : (req.kind === 'weekly' ? 'weekly' : '');
    if (!kind) return { ok: false, err: 'bad_kind' };
    subSave_(who, kind, !!req.on, subCfg_(kind, req.cfg || {}));
    return { ok: true, sub: subState_(who) };
  },
  subPreview: function (req, who) {
    var kind = req.kind === 'daily' ? 'daily' : 'weekly', cfg = subCfg_(kind, req.cfg || {});
    var m = subMail_(kind, cfg, who, { preview: true });
    return { ok: true, subject: m.subject, html: m.html, next: subNext_({ kind: kind, wd: cfg.wd, time: cfg.time }, new Date()), desc: subDesc_(kind, cfg) };
  },
  subTest: function (req, who) {
    var c = CacheService.getScriptCache(), k = 'subT_' + who.email, n = +(c.get(k) || 0);
    if (n >= 5) return { ok: false, err: 'sub_limit' };
    c.put(k, String(n + 1), 3600);
    var kind = req.kind === 'daily' ? 'daily' : 'weekly', cfg = subCfg_(kind, req.cfg || {});
    var m = subMail_(kind, cfg, who, { test: true });
    MailApp.sendEmail({ to: who.email, subject: m.subject, htmlBody: m.html, body: m.plain, name: '工作管理系統' });
    return { ok: true, to: who.email };
  }
};

/* ======================= 檢視模式與主管意見 ======================= */
function readView_() {
  var out = readSheets_(CFG.CORE);
  out.forEach(function (s) {
    if (s.name === '循環步驟表') { stripSop9_(s); return; }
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
  var L = logTab_(), sh = L.sh, n = sh ? sh.getLastRow() - L.hr : 0; if (n < 1) return;
  var rg = sh.getRange(L.hr + 1, L.col['狀態'] + 1, n, 1), v = rg.getValues(), hit = false;
  for (var i = 0; i < v.length; i++) if (v[i][0] === '未儲存') { v[i][0] = status; hit = true; }
  if (hit) rg.setValues(v);
}
/* 操作紀錄：新版面全部記在〈操作紀錄〉；還沒整併時，任務改動照舊記在〈暫存區〉 */
function logTab_(lib) {
  var ss = SpreadsheetApp.getActive(), name = newTabs_() ? CFG.LOG : (lib ? '修改紀錄' : CFG.STAGE), sh = ss.getSheetByName(name), col = {};
  if (sh) sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].forEach(function (h, i) { col[k9_(h)] = i; });
  return { sh: sh, hr: 1, col: col, w: sh ? sh.getLastColumn() : 0 };
}
function addRows_(sh, rows, text) {
  if (!rows.length) return;
  var at = sh.getLastRow() + 1, need = at + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 200);
  var rg = sh.getRange(at, 1, rows.length, rows[0].length);
  if (text) rg.setNumberFormat('@');
  rg.setValues(rows);
}
var STAGE_COL_ = ['時間', '裝置', '修改者', '動作', '對象', '名稱', '欄位', '改前', '改後', '狀態'];
function stageRows_(rows) {
  var L = logTab_(); if (!L.sh) return;
  if (newTabs_()) rows = rows.map(function (r) {
    var o = new Array(L.w).fill(''); STAGE_COL_.forEach(function (k, i) { o[L.col[k]] = r[i]; }); o[L.col['類型']] = '任務改動'; return o;
  });
  addRows_(L.sh, rows);
}
/* 每天清一次〈操作紀錄〉：任務改動（含未儲存）留 7 天；待確認滿 7 天改標「逾期未確認」；SOP／範本／Skill 等修改留半年 */
function purgeLog_(now) {
  if (!newTabs_()) return 0;
  var L = logTab_(), sh = L.sh, n = sh ? sh.getLastRow() - 1 : 0; if (n < 1) return 0;
  now = now || new Date();
  var day = function (d) { return Utilities.formatDate(new Date(now.getTime() - d * 864e5), 'Asia/Taipei', 'yyyy-MM-dd HH:mm'); };
  var short = day(CFG.LOG_DAYS), long = day(CFG.LIB_DAYS), v = sh.getRange(2, 1, n, L.w).getValues(), del = [];
  v.forEach(function (r, i) {
    var t = r[L.col['時間']], at = t instanceof Date ? Utilities.formatDate(t, 'Asia/Taipei', 'yyyy-MM-dd HH:mm') : String(t).replace(/\//g, '-').slice(0, 16);
    if (!at) return;
    if (r[L.col['類型']] === '任務改動' ? at < short : at < long) del.push(i + 2);
    else if (r[L.col['狀態']] === '待確認' && at < short) sh.getRange(i + 2, L.col['狀態'] + 1).setValue('逾期未確認');
  });
  for (var e = del.length - 1; e >= 0;) { var b = e; while (b > 0 && del[b - 1] === del[b] - 1) b--; sh.deleteRows(del[b], e - b + 1); e = b - 1; }
  var st = stageInfo_(); if (st && st.at && st.at < short) writePayload_('', '', '', 0);      // 未儲存滿 7 天：自動捨棄
  return del.length;
}

/* ======================= 每天早上 8 點：今日待辦＋已逾期（只寄給擁有者） ======================= */
function installDigest_() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'dailyDigest') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(8).nearMinute(0).inTimezone('Asia/Taipei').create();
}
/* 讀〈任務主表〉並用今天的日期重算狀態（照狀態欄公式），每日信與週報信共用。
   「前面步驟沒做完 → 等待中」只看同一個流程鍵：每月合併的專案（業績報表）裡各條週期任務互不等待 */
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
    else if (t.g === 0 && rows.some(function (x) { return x.cat === t.cat && x.p === t.p && x.fk === t.fk && x.stp < t.stp && x.g < 100 && !x.close; })) t.st = '等待中';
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
   只在工作天寄：週六日和〈假日表〉的日子不寄。test＝不管哪一天，立刻寄一封標「測試」的 */
function dailyDigest(test) {
  test = test === true;
  if (!test) { var lk = LockService.getScriptLock(); if (lk.tryLock(20000)) try { purgeLog_(); } catch (e) { console.error(e); } finally { lk.releaseLock(); } }
  if (test) return dailyDigest_(true);                       // 手動測試：出錯就直接顯示在編輯器
  try { if (dailyDigest_(false) === '已寄出') okMark_('daily'); }
  catch (e) { failAlert_('daily', e); }                     // 排程：出錯寄通知給擁有者（第 8 批）
}
function dailyDigest_(test) {
  var today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  if (!test && !isWorkday_(today)) return '今天不是工作天';
  var to = ownerEmail_(); if (!to) throw new Error('〈帳號〉頁找不到角色是「編輯」的信箱，不知道要寄給誰');
  var T = readTasks_(); if (!T) throw new Error(READ_FAIL_);
  var m = digestMail_(T, { test: test });
  if (!m || !m.subject || !m.html) throw new Error('產生出來的信件內容是空的');
  MailApp.sendEmail({ to: to, subject: m.subject, htmlBody: m.html, body: m.plain, name: '工作管理系統' });
  return '已寄出';
}
/* 今日待辦信。o.sub＝主管訂閱的每日回報（{kind,desc,code}）：同一份內容，標題寫「毓萱的今日待辦」，信尾是訂閱說明 */
function digestMail_(T, o) {
  o = o || {};
  var rows = T.rows, today = T.today;
  var over = rows.filter(function (t) { return t.st === '逾期'; }).sort(function (a, b) { return a.e < b.e ? -1 : 1; });
  var due = rows.filter(function (t) { return t.e === today && t.st !== '已完成' && t.st !== '暫停' && t.st !== '逾期'; });
  var on = rows.filter(function (t) { return t.s && t.e && t.s <= today && today < t.e && (t.st === '進行中' || t.st === '未開始' || t.st === '等待中'); })
    .sort(function (a, b) { return a.e < b.e ? -1 : 1; });
  var wd = wdOf_(today), md = md_;
  var dd = function (a, b) { return Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 864e5); };
  var esc = mailEsc_, me = ownerName_(), sub = o.sub;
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
  var n = due.length + on.length, who = sub ? esc(me) + '的' : '';
  var html = mailFrame_({
    pre: '已逾期 ' + over.length + '・今日到期 ' + due.length + '・進行中 ' + on.length,
    head: mailHead_((o.test ? (sub ? '試寄・' : '測試・') : '') + md(today) + '（' + wd + '）' + (sub ? '每日回報' : '早安'),
      who + '今日待辦 ' + n + '<span style="color:#C9BBAE;font-weight:400;">　|　</span>已逾期 ' + over.length,
      sub ? '依' + esc(me) + '最後儲存的進度整理' : '依〈任務主表〉最後儲存的內容整理', ''),
    body: body,
    cta: { url: CFG.SITE, text: '打開工作管理系統' },
    foot: sub ? subFoot_(sub) : '這封信每個工作天早上 8 點左右自動寄出（週末、國定假日不寄），只寄給你。<br>沒按「儲存」的改動不會出現在信裡。'
  });
  return {
    subject: (o.test ? (sub ? '（試寄）' : '（測試）') : '') + '【工作管理系統】' + md(today) + '（' + wd + '）' + (sub ? me + '的' : '') + '今日待辦 ' + n + '・已逾期 ' + over.length,
    html: html, plain: (sub ? me + '的' : '') + '今日待辦 ' + n + '，已逾期 ' + over.length + '。打開：' + CFG.SITE
  };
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
  try { weeklyArm_(); } catch (e) { failAlert_('weekly', e); }
}
function weeklyArm_() {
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
  var v = tab_(name); if (!v) return null;
  for (var r = 0; r < Math.min(15, v.length); r++) {
    var h = v[r].map(function (x) { return String(x).replace(/\s/g, ''); });
    if (need.every(function (k) { return h.indexOf(k) >= 0; })) return { col: function (names) { for (var i = 0; i < names.length; i++) { var j = h.indexOf(names[i]); if (j >= 0) return j; } return -1; }, rows: v.slice(r + 1) };
  }
  return null;
}
function wkFlow_(today) {
  var steps = {}, rules = [], G = wkGrid_('循環步驟表', ['類別', '步驟號']);
  if (G) {
    var ci = G.col(['類別']), ni = G.col(['步驟號']), mi = G.col(['步驟名稱']), ki = G.col(['節點類型']), ai = G.col(['不套用的專案']);
    G.rows.forEach(function (r) {
      var cat = String(r[ci] || '').trim(), no = parseFloat(r[ni]); if (!cat || isNaN(no)) return;
      (steps[cat] = steps[cat] || []).push({ no: no, name: mi >= 0 ? String(r[mi] || '').trim() : '', kind: (ki >= 0 && String(r[ki] || '').trim()) || '執行',
        not: ai >= 0 ? String(r[ai] || '').split('；') : [] });
    });
    Object.keys(steps).forEach(function (k) { steps[k].sort(function (a, b) { return a.no - b.no; }); });
  }
  var R = wkGrid_('週期任務', ['任務名稱']);
  if (R) {
    var n = R.col(['任務名稱']), tg = R.col(['觸發型態']), ty = R.col(['週期類型']), dc = R.col(['週幾/每月幾號', '週幾／每月幾號', '週幾']), ca = R.col(['對應類別']), rg = R.col(['展開步驟範圍']), bu = R.col(['每月合併']);
    var LIM = { '每週': [1, 7], '每月': [1, 31], '每月第N工作天': [1, 23], '每季': [1, 31] };
    R.rows.forEach(function (r) {
      var g = function (i) { return i >= 0 ? String(r[i] == null ? '' : r[i]).trim() : ''; };
      var x = { name: g(n), trig: g(tg), type: g(ty), day: parseFloat(g(dc)), cat: g(ca), rng: g(rg), bundle: /^(是|y|yes|true|1|✓|v)$/i.test(g(bu)) }; if (!x.name) return;
      var ok = ['單日到期', '日期起跑循環', '事件起跑循環', '整月循環'].indexOf(x.trig) >= 0 && ['每週', '每月', '每月第N工作天', '每季', '遇到才開始'].indexOf(x.type) >= 0;
      if (ok && !(x.trig === '事件起跑循環' || x.type === '遇到才開始')) { var L = LIM[x.type]; if (isNaN(x.day) || x.day !== Math.floor(x.day) || x.day < L[0] || x.day > L[1]) ok = false; }
      var sm = steps[x.cat] || []; if (ok && !sm.length) ok = false;
      if (ok && x.rng) {
        var m = /^(\d+)\s*-\s*(\d+)$/.exec(x.rng);
        if (!m) ok = false; else { x.a = +m[1]; x.b = +m[2]; if (!sm.some(function (s) { return s.no >= x.a && s.no <= x.b; })) ok = false; }
      }
      if (ok) rules.push(x);
    });
  }
  var off = {}, O = newTabs_() ? wkGrid_('停用步驟', ['類別', '步驟號']) : null;
  if (O) O.rows.forEach(function (r) { var no = parseFloat(r[1]); if (!isNaN(no)) (off[r[0]] = off[r[0]] || []).push({ no: no, name: String(r[2] || ''), kind: String(r[5] || '') || '執行' }); });
  return { steps: steps, off: off, rules: rules, today: today || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd') };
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
  // 每月合併的專案（例：202612業績報表）：類別裡所有「每月合併」規則的步驟都列出來，步驟之間互不等待
  var bundle = (/^\d{6}/.test(inst.p) && inst.p.slice(6) === inst.cat && FL.rules.some(function (r) { return r.bundle && r.cat === inst.cat; }))
    || inst.tasks.some(function (t) { var m = /^(.*)\|(\d{4}-\d{2}-\d{2})(·\d+)?$/.exec(t.fk || ''); return !!m && FL.rules.some(function (r) { return r.bundle && r.cat === inst.cat && r.name === m[1]; }); });
  if (bundle) {
    var br = FL.rules.filter(function (r) { return r.bundle && r.cat === inst.cat; });
    sm = sm.filter(function (s) { return br.some(function (r) { return !r.rng || (s.no >= r.a && s.no <= r.b); }); });
  } else if (rule && rule.rng) sm = sm.filter(function (s) { return s.no >= rule.a && s.no <= rule.b; });
  sm = flSteps_(sm, (FL.off || {})[inst.cat] || [], inst.p, inst.tasks);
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
  if (!bundle && endDay && later.length) return { nodes: [], extras: [], closed: closed, roundDone: false, cur: null, mixed: true, n: sm.length };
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
    if (bundle) { nodes.push({ tp: tp, plan: true }); return; }          // 這個月還沒排：等那條週期任務到期再排入
    if (tp.no < maxL) { nodes.push({ tp: tp, gap: true }); return; }
    nodes.push(pausedAll ? { tp: tp, hold: true } : { tp: tp, pred: true });
  });
  var remaining = nodes.filter(function (n) { return !n.skip && !(n.firm && n.done); });
  var extrasOpen = extras.filter(function (t) { return t.st !== '已完成' && !t.close; });
  var cur = null;
  for (var j = 0; j < nodes.length; j++) { var x = nodes[j]; if (x.skip || x.gap || (x.firm && x.done)) continue; cur = j; break; }
  var done = closed || (!remaining.length && !extrasOpen.length);
  if (bundle) {
    // 目前節點＝第一個還沒做完的已排步驟；都做完了才指向還沒排的步驟。月份過了、排進來的都做完就算完成
    cur = null;
    for (j = 0; j < nodes.length; j++) if (nodes[j].firm && !nodes[j].done) { cur = j; break; }
    if (cur == null) for (j = 0; j < nodes.length; j++) if (nodes[j].plan) { cur = j; break; }
    var landedOpen = ts.some(function (t) { return !t.skip && !t.close && t.st !== '已完成'; });
    done = !landedOpen && (wkMonthOver_(inst, FL.today) || !nodes.some(function (n) { return n.plan; }));
  }
  return { nodes: nodes, extras: extras, closed: closed, roundDone: done, cur: cur, mixed: false, n: sm.length, bundle: bundle };
}
/* 每月合併的專案：月份（名稱開頭 YYYYMM，沒有就看流程鍵的日期）已經過完了嗎 */
function wkMonthOver_(inst, today) {
  var m = /^(\d{4})(\d{2})/.exec(inst.p), ym = m ? m[1] + '-' + m[2] : '';
  if (!ym) inst.tasks.forEach(function (t) { var f = /\|(\d{4}-\d{2})-\d{2}/.exec(t.fk || ''); if (f && f[1] > ym) ym = f[1]; });
  if (!ym) return false;
  var last = new Date(Date.UTC(+ym.slice(0, 4), +ym.slice(5, 7), 0)).toISOString().slice(0, 10);
  return today > last;
}
/* 案子清單＋狀態徽章（同手機版專案總覽：已完成的不列；逾期在前，其餘依日期）。
   流程只有 1～2 步的標 small：不畫成一張卡，收成最下面一行小字 */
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
    inst.open = open;
    inst.nS = inst.ch.nodes.filter(function (n) { return n.skip !== 'opt' && n.skip !== 'closed'; }).length;
    inst.small = !inst.ch.mixed && inst.nS >= 1 && inst.nS <= 2;
    out.push(inst);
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
    if (K[x] === 'od' || K[x] === 'cur') items.push({ k: K[x], wide: true, t: n.tp.no + ' ' + n.tp.name, sub: n.e ? (K[x] === 'od' ? '逾期 ' : '') + md_(n.e) : (n.pred || n.plan ? '還沒排' : ''), no: n.tp.no });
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
  if (opt.test) return weeklyReport_(opt);                   // 手動測試：出錯就直接顯示在編輯器
  try { var r = weeklyReport_(opt); okMark_('weekly'); return r; }
  catch (e) { failAlert_('weekly', e); return '沒有寄出：' + errMsg_(e); }   // 排程：出錯寄通知給擁有者（第 8 批）
}
function weeklyReport_(opt) {
  var to = ownerEmail_(); if (!to) throw new Error('〈帳號〉頁找不到角色是「編輯」的信箱，不知道要寄給誰');
  var T = readTasks_(); if (!T) throw new Error(READ_FAIL_);
  var list = wkProjects_(T, wkFlow_(T.today));
  var m = wkMail_(T, list, { test: !!opt.test, arrows: true, fwd: true });
  if (!m || !m.subject || !m.html) throw new Error('產生出來的信件內容是空的');
  MailApp.sendEmail({ to: to, subject: m.subject, htmlBody: m.html, body: m.plain, name: '工作管理系統' });
  return '已寄出（' + list.length + ' 個專案，信件 ' + Math.round(m.html.length / 1024) + ' KB）';
}
/* 週報信：最上面「手上案子」（步驟箭頭），下面 o.fwd＝下週預計（擁有者固定這個）或 o.back＝前 7 天已完成。
   o.sub＝主管訂閱的週報：開頭寫「毓萱的工作進度」＋前 7 天完成幾筆、回報幾則・手上案子幾件（不管下面放哪一段都一樣），信尾是訂閱說明 */
function wkMail_(T, list, o) {
  o = o || {};
  var esc = mailEsc_, today = T.today, end = addD_(today, 6), from = addD_(today, -7), to = addD_(today, -1), me = ownerName_(), sub = o.sub;
  var STC = { '逾期': ['#FFFFFF', '#B43E32'], '進行中': ['#487F80', '#DFEDEC'], '等待中': ['#776395', '#EAE6F2'], '未開始': ['#898985', '#EEEBE5'], '暫停': ['#A56B17', '#F3E8D6'] };
  var big = list.filter(function (i) { return !i.small; }), small = list.filter(function (i) { return i.small; });
  var cards = big.map(function (i) {
    var c = STC[i.stat.st] || STC['未開始'], cur = i.ch.cur != null ? i.ch.nodes[i.ch.cur] : null;
    var arw = wkArrows_(i), sb = [i.cat, i.nS ? '共 ' + i.nS + ' 步' : ''].filter(function (x) { return x; }).join('・');
    if (!arw) arw = '<a href="' + wkLink_(i, null) + '" style="display:block;margin-top:7px;font-size:12.5px;color:#8C8078;text-decoration:none;">'
      + (i.ch.mixed ? '疑似多輪混在一起，打開系統整理 &rsaquo;' : '沒有流程步驟・' + i.open.length + ' 筆子任務還沒完成 &rsaquo;') + '</a>';
    return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:10px"><tr><td class="wc" bgcolor="' + WK_CARD + '" style="padding:11px 12px 12px">'
      + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>'
      + '<td valign="top" style="line-height:1.4"><a href="' + wkLink_(i, cur ? cur.tp.no : null) + '" class="wn" style="color:#393130;text-decoration:none">' + esc(nmP_(i.p)) + '</a>'
      + (sb ? '<span class="ws">&nbsp;&nbsp;' + esc(sb) + '</span>' : '') + '</td>'
      + '<td valign="top" align="right" style="white-space:nowrap;padding-left:8px"><span class="wb" style="background:' + c[1] + ';color:' + c[0] + '">' + esc(i.stat.txt) + '</span></td>'
      + '</tr></table>' + arw + '</td></tr></table>';
  }).join('') + wkSmall_(small);
  // 後 7 天（今天～6 天後）預計完成、還沒做完的子任務
  var nxt = list.map(function (i) {
    var ev = i.open.filter(function (t) { return t.st !== '暫停' && t.e && t.e >= today && t.e <= end; }).sort(function (a, b) { return a.e < b.e ? -1 : 1; });
    return { i: i, ev: ev };
  }).filter(function (x) { return x.ev.length; }).sort(function (a, b) { return a.ev[0].e < b.ev[0].e ? -1 : 1; });
  var nxtH = nxt.map(function (x) {
    return '<div style="margin-top:10px;"><a href="' + wkLink_(x.i, x.ev[0].stp || null) + '" style="font-size:14px;font-weight:700;color:#393130;text-decoration:none;">&#9654;&nbsp;' + esc(nmP_(x.i.p)) + '</a>'
      + x.ev.map(function (t) { return '<div style="font-size:13.5px;color:#4A403C;padding-left:14px;line-height:1.65;">' + esc(t.n) + '<span style="color:#2F6363;white-space:nowrap;">（' + md_(t.e) + ' 週' + wdOf_(t.e) + '）</span></div>'; }).join('') + '</div>';
  }).join('');
  // 前 7 天做完了什麼：完成的子任務＋寫的工作回報
  var back = (o.back || sub) ? wkDone_(T, from, to) : [], nDone = 0, nWr = 0;
  var backH = back.map(function (x) {
    return '<div style="margin-top:11px;"><a href="' + wkLink_(x, null) + '" style="font-size:14px;font-weight:700;color:#393130;text-decoration:none;">&#9654;&nbsp;' + esc(nmP_(x.p)) + '</a>'
      + x.items.map(function (it) {
        if (it.done) { nDone++; return '<div style="font-size:13.5px;color:#3F5E48;padding-left:14px;line-height:1.65;">&#10003;&nbsp;' + esc(it.txt) + '<span style="color:#8C8078;white-space:nowrap;">（' + md_(it.d) + ' 完成）</span></div>'; }
        nWr++;
        return '<div style="font-size:13.5px;color:#4A403C;padding-left:14px;line-height:1.65;"><span style="color:#2F6363;white-space:nowrap;">' + md_(it.d) + '</span>&nbsp; ' + esc(it.txt)
          + (it.sub ? '<span style="color:#A89F94;">　— ' + esc(it.sub) + '</span>' : '') + '</div>';
      }).join('') + '</div>';
  }).join('');
  var nOv = list.filter(function (i) { return i.stat.st === '逾期'; }).length, nEv = nxt.reduce(function (a, x) { return a + x.ev.length; }, 0);
  var sec = function (t, note, h) { return '<div style="font-size:13px;font-weight:700;letter-spacing:2px;color:#85372F;margin-top:18px;">' + t + '</div>' + (note ? '<div style="font-size:12px;color:#A89F94;margin-top:3px;">' + note + '</div>' : '') + h; };
  var empty = function (t) { return '<div style="font-size:14px;color:#726963;margin-top:8px;">' + t + '</div>'; };
  var parts = [];
  if (o.arrows) parts.push(sec('手上案子', '點專案名稱或箭頭，會打開系統跳到那一步', cards || empty('目前沒有進行中的專案')));
  if (o.back) parts.push(sec('前 7 天已完成（' + md_(from) + '～' + md_(to) + '）', '完成的子任務，和寫的工作回報', backH || empty('這段期間沒有完成的子任務，也沒有新的工作回報')));
  if (o.fwd) parts.push(sec((sub ? '下週預計待辦' : '下週預計進度') + '（' + md_(today) + '～' + md_(end) + '）', '', nxtH || empty('這段期間沒有預計完成的子任務')));
  var body = parts.join('<div style="height:1px;line-height:1px;background:#EFE7DB;margin:24px 0 2px;">&nbsp;</div>');
  var kick = (o.test ? (sub ? '試寄・' : '測試・') : '') + '週報・' + md_(today) + '（' + wdOf_(today) + '）';
  var subLine = sub ? '前 7 天完成 ' + nDone + ' 筆、回報 ' + nWr + ' 則・手上案子 ' + list.length + ' 件' + (nOv ? '（' + nOv + ' 件逾期）' : '')
    : '手上案子 ' + list.length + ' 件' + (nOv ? '（' + nOv + ' 件逾期）' : '') + '・下週預計完成 ' + nEv + ' 筆';
  var html = mailFrame_({
    css: wkCss_(),
    pre: subLine,
    head: sub ? mailHead_(kick, esc(me) + '的工作進度', subLine, '') : mailHead_(kick, '手上案子 ' + list.length + ' 件', (nOv ? '其中 ' + nOv + ' 件有逾期・' : '') + '下週預計完成 ' + nEv + ' 筆子任務', ''),
    body: body,
    cta: { url: CFG.SITE, text: '打開工作管理系統' },
    foot: sub ? subFoot_(sub) : '每週二 13:20 自動寄出，只寄給你。<br>依〈任務主表〉最後儲存的內容整理；沒按「儲存」的改動不會出現在信裡。'
  });
  var plain = (o.arrows ? list : []).map(function (i) {
    var c = i.ch.cur != null ? i.ch.nodes[i.ch.cur] : null;
    return '・' + nmP_(i.p) + '（' + i.stat.txt + '）' + (c ? '　目前：' + c.tp.no + '. ' + c.tp.name : '');
  }).join('\n');
  return {
    subject: (o.test ? (sub ? '（試寄）' : '（測試）') : '') + '【工作管理系統】週報 ' + md_(today) + '（' + wdOf_(today) + '）'
      + (sub ? me + '的工作進度・前 7 天完成 ' + nDone + ' 筆' : '手上案子 ' + list.length + ' 件' + (nOv ? '・逾期 ' + nOv : '')),
    html: html, plain: (sub ? me + '的' : '') + '週報 ' + md_(today) + '\n' + plain + '\n\n打開工作管理系統：' + CFG.SITE
  };
}
/* 流程只有 1～2 步的小專案：不畫卡片，收成一行（逾期標紅，點了一樣打開那個專案） */
function wkSmall_(small) {
  if (!small.length) return '';
  return '<div style="margin-top:12px;font-size:12.5px;color:#8C8078;line-height:1.9;">另外 ' + small.length + ' 個小專案（流程只有 1～2 步）：'
    + small.map(function (i) {
      var od = i.stat.st === '逾期', cur = i.ch.cur != null ? i.ch.nodes[i.ch.cur] : null, tx = i.stat.txt.replace(/^(進行中|等待中|未開始) /, '');
      return '<a href="' + wkLink_(i, cur ? cur.tp.no : null) + '" style="color:' + (od ? '#B43E32;font-weight:700' : '#6D6480') + ';text-decoration:none;">' + mailEsc_(nmP_(i.p)) + '&nbsp;' + mailEsc_(tx) + '</a>';
    }).join('、') + '</div>';
}
/* 工作回報一行一則，開頭是日期（1211、12/11、【12/11】都可以）；沒寫日期的接在上一則後面 */
function wrLines_(t) {
  var text = String(t.wr || ''); if (!text.trim()) return [];
  var base = t.s || t.e || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'), out = [], cur = null;
  var p2 = function (n) { return (n < 10 ? '0' : '') + n; };
  text.replace(/\r/g, '').split('\n').forEach(function (l) {
    var s = l.trim(); if (!s) return;
    var m = /^[\(\[【（]?\s*(\d{1,2})[\/／](\d{1,2})\s*[\)\]】）]?\s*/.exec(s) || /^[\(\[【（]?\s*(\d{2})(\d{2})(?![\d萬元人筆年%])\s*[\)\]】）]?\s*/.exec(s);
    if (m && +m[1] >= 1 && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31) {
      var by = +base.slice(0, 4), best = null, bd = Infinity;
      [by - 1, by, by + 1].forEach(function (y) {
        var ds = y + '-' + p2(+m[1]) + '-' + p2(+m[2]), df = Math.abs(new Date(ds + 'T00:00:00Z') - new Date(base + 'T00:00:00Z'));
        if (new Date(ds + 'T00:00:00Z').getUTCMonth() === +m[1] - 1 && df < bd) { bd = df; best = ds; }
      });
      cur = { date: best, text: s.slice(m[0].length) }; out.push(cur);
    } else if (cur) cur.text += '　' + s;
  });
  return out;
}
/* 期間內做完了什麼：完成日落在期間內的子任務＋日期落在期間內的工作回報，依專案分組（最近有動靜的在前） */
function wkDone_(T, from, to) {
  var g = {}, order = [], clip = function (x) { x = String(x || '').trim(); return x.length > 140 ? x.slice(0, 140) + '…' : x; };
  T.rows.forEach(function (t) {
    if (!t.p) return;
    var items = [];
    if (t.st === '已完成' && t.fin && t.fin >= from && t.fin <= to) items.push({ d: t.fin, done: true, txt: t.n });
    wrLines_(t).forEach(function (w) { if (w.date && w.date >= from && w.date <= to && w.text) items.push({ d: w.date, txt: clip(w.text), sub: t.n }); });
    if (!items.length) return;
    var k = t.cat + '\u0001' + t.p;
    if (!g[k]) { g[k] = { cat: t.cat, p: t.p, items: [] }; order.push(k); }
    Array.prototype.push.apply(g[k].items, items);
  });
  var out = order.map(function (k) { return g[k]; });
  out.forEach(function (x) { x.items.sort(function (a, b) { return a.d < b.d ? -1 : (a.d > b.d ? 1 : (a.done ? 1 : -1)); }); x.last = x.items[x.items.length - 1].d; });
  return out.sort(function (a, b) { return a.last < b.last ? 1 : (a.last > b.last ? -1 : 0); });
}

/* ======================= 工作天（週六日固定放假＋〈假日表〉） ======================= */
var HOL_ = null;
function holidays_() {
  if (HOL_) return HOL_;
  HOL_ = {};
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  (tab_('假日表') || []).forEach(function (r) {
    var x = r[0], k = x instanceof Date ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : (/^\d{4}-\d{2}-\d{2}/.test(String(x)) ? String(x).slice(0, 10) : '');
    if (k) HOL_[k] = String(r[1] || '假日');
  });
  return HOL_;
}
function isWorkday_(day) { var w = new Date(day + 'T12:00:00Z').getUTCDay(); return w !== 0 && w !== 6 && !holidays_()[day]; }

/* ======================= 主管訂閱：每日回報／週報 =======================
   〈訂閱〉每位主管每種最多一列。信只寄給那位主管本人；其他主管看不到誰有訂閱。
   時間最早 10:30（擁有者早上先更新進度），每 10 分鐘檢查一次，所以會在設定的時間之後 10 分鐘內寄到 */
var SUB_HDR = ['信箱', '名稱', '類型', '啟用', '星期（1＝週一）', '時間', '前 7 天已完成', '下週預計待辦', '專案箭頭', '最後寄出', '退訂碼（勿改）', '建立時間', '更新時間'];
var SUB_TIMES = (function () { var a = []; for (var h = 10; h <= 18; h++) ['00', '30'].forEach(function (m) { var x = (h < 10 ? '0' : '') + h + ':' + m; if (x >= '10:30' && x <= '18:00') a.push(x); }); return a; })();
var SUB_DEF = { daily: { time: '11:00' }, weekly: { wd: 2, time: '16:00', below: 'back' } };   // 週報：箭頭在最上面，下面放 back＝前 7 天已完成／fwd＝下週預計待辦
var SUB_KIND = { daily: '每日回報', weekly: '週報' };
/* 訂閱：新版面在〈帳號〉右半邊（第 7 欄起），還沒整併時是單獨一頁 */
function subLoc_() { return newTabs_() ? { sh: SpreadsheetApp.getActive().getSheetByName(CFG.ACC), c: 6 } : { sh: SpreadsheetApp.getActive().getSheetByName(CFG.SUB), c: 0 }; }
function subSheet_() {
  if (newTabs_()) return subLoc_().sh;
  var sh = sheet_(CFG.SUB, SUB_HDR);
  sh.getRange(1, 1, 1, SUB_HDR.length).setValues([SUB_HDR]).setFontWeight('bold');
  sh.getRange('F:F').setNumberFormat('@'); sh.getRange('J:K').setNumberFormat('@');
  return sh;
}
function installSub_() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'subTick') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('subTick').timeBased().everyMinutes(10).create();
}
function subRows_() {
  var L = subLoc_(), sh = L.sh; if (!sh || sh.getLastRow() < 2) return [];
  var yes = function (v) { return v === true || /^(是|y|yes|true|1|✓)$/i.test(String(v).trim()); };
  var hm = function (v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Taipei', 'HH:mm') : String(v || '').trim(); };
  return sh.getRange(2, L.c + 1, sh.getLastRow() - 1, SUB_HDR.length).getValues().map(function (r, i) {
    var kind = String(r[2]).trim() === '每日回報' ? 'daily' : (String(r[2]).trim() === '週報' ? 'weekly' : '');
    return { row: i + 2, email: String(r[0]).trim().toLowerCase(), name: String(r[1]), kind: kind, on: yes(r[3]), wd: +r[4] || 2, time: hm(r[5]),
      back: yes(r[6]), fwd: yes(r[7]), arrows: yes(r[8]), last: String(r[9] || ''), code: String(r[10] || '') };
  }).filter(function (x) { return x.email && x.kind; });
}
function subCfg_(kind, c) {
  var d = SUB_DEF[kind], time = SUB_TIMES.indexOf(String(c.time)) >= 0 ? String(c.time) : d.time;
  if (kind === 'daily') return { time: time };
  var wd = Math.round(+c.wd); if (!(wd >= 1 && wd <= 7)) wd = d.wd;
  var below = c.below === 'fwd' || c.below === 'back' ? c.below : (c.fwd && !c.back ? 'fwd' : d.below);   // 舊格式（back／fwd 勾選）也認得
  return { wd: wd, time: time, below: below };
}
function subDesc_(kind, c) { return kind === 'daily' ? '每個工作天 ' + c.time : '每週' + '一二三四五六日'.charAt(c.wd - 1) + ' ' + c.time; }
function isoWd_(day) { var w = new Date(day + 'T12:00:00Z').getUTCDay(); return w === 0 ? 7 : w; }
function subDueOn_(x, day) { return x.kind === 'daily' ? isWorkday_(day) : isoWd_(day) === x.wd; }
/* 下一封什麼時候寄（yyyy-MM-dd HH:mm） */
function subNext_(x, now) {
  var day = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd'), hm = Utilities.formatDate(now, 'Asia/Taipei', 'HH:mm');
  for (var i = 0; i < 40; i++) {
    var d = addD_(day, i);
    if (subDueOn_(x, d) && (i > 0 || x.time > hm)) return d + ' ' + x.time;
  }
  return '';
}
function subState_(who) {
  var mine = subRows_().filter(function (x) { return x.email === who.email; }), now = new Date();
  var pub = function (kind) {
    var x = mine.filter(function (r) { return r.kind === kind; })[0]; if (!x) return null;
    var c = subCfg_(kind, x);
    return { on: x.on, cfg: c, desc: subDesc_(kind, c), next: x.on ? subNext_({ kind: kind, wd: c.wd, time: c.time }, now) : '', last: x.last };
  };
  return { email: who.email, owner: ownerName_(), canSub: who.role === '檢視', times: SUB_TIMES, def: SUB_DEF, daily: pub('daily'), weekly: pub('weekly') };
}
function subSave_(who, kind, on, c) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = subSheet_(), c0 = subLoc_().c, all = subRows_(), x = all.filter(function (r) { return r.email === who.email && r.kind === kind; })[0], now = new Date();
    var vals = [who.email, who.name || '', SUB_KIND[kind], on ? '是' : '否', kind === 'weekly' ? c.wd : '', c.time,
      kind === 'weekly' ? (c.below === 'back' ? '是' : '否') : '', kind === 'weekly' ? (c.below === 'fwd' ? '是' : '否') : '', kind === 'weekly' ? '是' : ''];
    if (x) { sh.getRange(x.row, c0 + 1, 1, 9).setValues([vals]); sh.getRange(x.row, c0 + 13).setValue(now); }
    else if (on) {
      var code = Utilities.getUuid().replace(/-/g, '').slice(0, 24), row = all.reduce(function (m, r) { return Math.max(m, r.row); }, 1) + 1;
      sh.getRange(row, c0 + 1, 1, SUB_HDR.length).setValues([vals.concat(['', code, now, now])]);
    }
  } finally { lock.releaseLock(); }
}
/* 產生一封訂閱信（預覽、試寄、排程共用） */
function subMail_(kind, cfg, who, o, T, list) {
  o = o || {};
  T = T || readTasks_();
  var row = subRows_().filter(function (r) { return r.email === who.email && r.kind === kind; })[0];
  var sub = { kind: kind, desc: subDesc_(kind, cfg), code: row && row.on && !o.preview && !o.test ? row.code : '', preview: !!o.preview };
  if (kind === 'daily') return digestMail_(T, { sub: sub, test: o.test });
  list = list || wkProjects_(T, wkFlow_(T.today));
  return wkMail_(T, list, { sub: sub, test: o.test, arrows: true, back: cfg.below !== 'fwd', fwd: cfg.below === 'fwd' });
}
function subUnsubUrl_(code) {
  if (!code) return '';
  try { var u = ScriptApp.getService().getUrl(); return u ? u + '?unsub=' + encodeURIComponent(code) : ''; } catch (e) { return ''; }
}
function subFoot_(sub) {
  var u = subUnsubUrl_(sub.code);
  return '你訂閱了「' + SUB_KIND[sub.kind] + '」：' + mailEsc_(sub.desc) + (sub.kind === 'daily' ? '（週末、國定假日不寄）' : '') + '。這封信只寄給你。<br>'
    + '<a href="' + CFG.SITE + '#sub" style="color:#85372F;text-decoration:underline;">調整訂閱時間與內容</a>'
    + (u ? '　｜　<a href="' + mailEsc_(u) + '" style="color:#A89F94;text-decoration:underline;">取消訂閱</a>' : '');
}
/* 每 10 分鐘：時間到了、今天還沒寄過的就寄（同一天內補寄；帳號被移出〈帳號〉或不是檢視帳號就不寄） */
function subTick() {
  watchdog_();      // 第 8 批：順便看今天的每日信、週報有沒有如期寄出
  var rows = subRows_().filter(function (x) { return x.on; }); if (!rows.length) return;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try {
    var now = new Date(), today = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd'), hm = Utilities.formatDate(now, 'Asia/Taipei', 'HH:mm');
    var SL = subLoc_(), sh = SL.sh, T = null, list = null;
    rows.forEach(function (x) {
      if (!subDueOn_(x, today) || x.time > hm) return;
      if (x.last && x.last >= today + ' ' + x.time) return;
      var acc = account_(x.email); if (!acc || acc.role !== '檢視') return;
      try {
        if (!T) T = readTasks_();
        if (!T) throw new Error(READ_FAIL_);
        if (x.kind === 'weekly' && !list) list = wkProjects_(T, wkFlow_(T.today));
        var m = subMail_(x.kind, subCfg_(x.kind, x), acc, {}, T, list);
        if (!m || !m.subject || !m.html) throw new Error('產生出來的信件內容是空的');
        MailApp.sendEmail({ to: x.email, subject: m.subject, htmlBody: m.html, body: m.plain, name: '工作管理系統' });
        sh.getRange(x.row, SL.c + 10).setValue(Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd HH:mm'));
      } catch (e) {
        console.error('訂閱信寄送失敗', x.email, x.kind, e);
        failAlert_('sub_' + x.kind + '_' + x.email, e, { who: x.name ? x.name + '（' + x.email + '）' : x.email, kind: x.kind });
      }
    });
  } finally { lock.releaseLock(); }
}
/* 手動執行：把主管會收到的「每日回報」「週報」（預設內容）各寄一封範例給擁有者看，不會寄給任何主管 */
function previewSubMail() {
  var to = ownerEmail_(); if (!to) return;
  var who = { email: to, role: '檢視', name: '範例主管' }, T = readTasks_();
  ['daily', 'weekly'].forEach(function (k) {
    var m = subMail_(k, subCfg_(k, {}), who, { test: true }, T);
    MailApp.sendEmail({ to: to, subject: '（範例・主管訂閱）' + m.subject.replace(/^（試寄）/, ''), htmlBody: m.html, body: m.plain, name: '工作管理系統' });
  });
}
/* 信尾「取消訂閱」：先開一頁確認，按下按鈕才取消（避免信箱的連結掃描誤觸） */
function unsubPage_(code) {
  var x = subRows_().filter(function (r) { return r.code === code; })[0];
  var F = "font-family:-apple-system,BlinkMacSystemFont,'Noto Sans TC','PingFang TC','Microsoft JhengHei',sans-serif;";
  var body = !x ? '<p>這個取消訂閱的連結已經失效。可以打開工作管理系統，在「📬 訂閱」裡調整。</p>'
    : (!x.on ? '<p>「' + SUB_KIND[x.kind] + '」已經是取消的狀態。</p>'
      : '<p>要取消「' + SUB_KIND[x.kind] + '」（' + mailEsc_(subDesc_(x.kind, subCfg_(x.kind, x))) + '）嗎？</p>'
        + '<button id="b" style="font:inherit;font-size:16px;padding:11px 26px;border-radius:22px;border:0;background:#9C443A;color:#fff;cursor:pointer;">取消訂閱</button><p id="m" style="color:#726963"></p>'
        + '<script>document.getElementById("b").onclick=function(){var b=this;b.disabled=true;b.textContent="處理中…";google.script.run.withSuccessHandler(function(r){b.style.display="none";document.getElementById("m").textContent=r;}).withFailureHandler(function(){b.disabled=false;b.textContent="取消訂閱";document.getElementById("m").textContent="沒有成功，請再按一次。";}).unsubscribeByCode(' + JSON.stringify(code) + ');};</script>');
  return HtmlService.createHtmlOutput('<div style="' + F + 'max-width:420px;margin:12vh auto;padding:28px 24px;text-align:center;color:#393130;background:#FFFDF8;border:1px solid #EADFCF;border-radius:20px;">'
    + '<div style="font-size:12px;letter-spacing:4px;color:#86372F;">✦ 工作管理系統 ✦</div><h2 style="color:#85372F;font-size:20px;">取消訂閱</h2>' + body
    + '<p style="font-size:12.5px;color:#A89F94;margin-top:22px;">之後想再收，打開系統按「📬 訂閱」就可以。</p></div>')
    .setTitle('取消訂閱・工作管理系統').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function unsubscribeByCode(code) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var x = subRows_().filter(function (r) { return r.code === String(code); })[0]; if (!x) return '這個連結已經失效。';
    var SL = subLoc_(), sh = SL.sh;
    sh.getRange(x.row, SL.c + 4).setValue('否'); sh.getRange(x.row, SL.c + 13).setValue(new Date());
    return '已取消「' + SUB_KIND[x.kind] + '」。之後不會再收到這種信。';
  } finally { lock.releaseLock(); }
}

/* ======================= 第 8 批：每日信、週報、主管訂閱信沒寄出時，寄錯誤通知給擁有者 =======================
   ・排程跑的時候出錯（讀不到〈任務主表〉、〈帳號〉找不到擁有者、信件內容是空的、寄信失敗、其他例外）→ 馬上寄一封通知
   ・排程根本沒跑（觸發條件不見、Google 那邊出狀況）→ 每 10 分鐘的 subTick 會檢查：
     工作天 9:30 還沒有每日信的寄出紀錄、週二 14:30 還沒有週報的寄出紀錄，就寄通知
   ・同一件事一天最多通知一次（訂閱信每 10 分鐘會重試，不會灌爆信箱）
   ・通知只寄給擁有者自己：〈帳號〉頁第一個「編輯」的信箱；〈帳號〉頁讀不到時，用上次記住的那個 */
var READ_FAIL_ = '讀不到〈任務主表〉（找不到這一頁，或前 12 列裡找不到「專案」和「子任務名稱」這兩欄）';
var ALERT_NAME_ = { daily: '每天早上 8 點的今日待辦信', weekly: '週二 13:20 的週報信', sub_daily: '主管訂閱的每日回報', sub_weekly: '主管訂閱的週報', test: '測試用的通知' };
function errMsg_(e) { return String(e && e.message ? e.message : e || '沒有錯誤訊息'); }
function alertTo_() {
  var p = PropertiesService.getScriptProperties(), to = '';
  try { to = ownerEmail_(); } catch (e) {}
  if (to) { if (p.getProperty('alertTo') !== to) p.setProperty('alertTo', to); return to; }
  return p.getProperty('alertTo') || '';
}
/* 寄出成功：記下日期，給 watchdog_ 對照 */
function okMark_(job) {
  var p = PropertiesService.getScriptProperties();
  p.setProperty('ok_' + job, Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'));
  try { alertTo_(); } catch (e) {}
}
/* 每 10 分鐘（subTick）：該寄的日子、過了時間還沒有寄出紀錄 → 通知 */
function watchdog_() {
  try {
    var p = PropertiesService.getScriptProperties(), now = new Date();
    var day = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd'), hm = Utilities.formatDate(now, 'Asia/Taipei', 'HH:mm');
    var chk = function (job, due, late, what) {
      var last = p.getProperty('ok_' + job);
      if (!last) { p.setProperty('ok_' + job, day); return; }   // 剛裝好這段程式：從今天開始算，不補報以前的
      if (!due || hm < late || last >= day) return;
      failAlert_(job, new Error('到 ' + late + ' 還沒有' + what + '的寄出紀錄。可能是排程沒有跑（觸發條件被刪掉，或 Google 那邊暫時出問題），也可能是寄的時候出錯了。'), { late: true });
    };
    chk('daily', isWorkday_(day), '09:30', '今天每日待辦信');
    chk('weekly', isoWd_(day) === 2, '14:30', '這週週報信');
  } catch (e) { console.error('watchdog_', e); }
}
/* 寄錯誤通知。key：daily／weekly／sub_daily_信箱／sub_weekly_信箱／test。o.who＝沒收到信的主管，o.force＝不管今天寄過沒 */
function failAlert_(key, err, o) {
  o = o || {};
  var msg = errMsg_(err);
  console.error('寄送失敗', key, msg);
  try {
    var p = PropertiesService.getScriptProperties(), now = new Date();
    var day = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd'), at = Utilities.formatDate(now, 'Asia/Taipei', 'M/d HH:mm');
    var job = /^sub_/.test(key) ? 'sub_' + (o.kind || key.split('_')[1]) : key;
    var pk = 'alert_' + (job === key ? key : job + '_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, key)).slice(0, 12));
    if (!o.force && p.getProperty(pk) === day) return false;      // 同一件事今天已經通知過
    var to = alertTo_(); if (!to) { console.error('寄送失敗通知：找不到要通知的信箱'); return false; }
    if (MailApp.getRemainingDailyQuota() < 1) { console.error('寄送失敗通知：今天的寄信額度用完了'); return false; }
    var name = ALERT_NAME_[job] || key, esc = mailEsc_;
    var hint = [];
    if (/任務主表/.test(msg)) hint.push('看看試算表裡〈任務主表〉這一頁還在、名字沒被改，表頭的「專案」「子任務名稱」欄也還在。');
    if (/帳號/.test(msg)) hint.push('看看〈帳號〉頁還在，第一個角色是「編輯」的那一列有填信箱。');
    if (/too many times|quota|額度|Service invoked/i.test(msg)) hint.push('今天的寄信額度可能用完了，明天會自動恢復。');
    if (/authoriz|授權|permission|權限/i.test(msg)) hint.push('可能需要重新授權：打開 Apps Script，手動執行一次 setup，照畫面按允許。');
    if (o.late) hint.push('打開 Apps Script 左邊的「觸發條件」，確認 dailyDigest、weeklyArm、subTick 都還在。');
    if (/^sub_/.test(key)) hint.push('問題排除後不用做什麼：訂閱信今天會每 10 分鐘自動再試一次，寄出後就停。');
    else if (job === 'daily') hint.push('想補寄今天的信，可以在 Apps Script 執行 testDigest（標題會多「測試」兩字）。');
    else if (job === 'weekly') hint.push('想補寄這週的週報，可以在 Apps Script 執行 testWeekly（標題會多「測試」兩字）。');
    var log = 'https://script.google.com/home/projects/' + ScriptApp.getScriptId() + '/executions';
    var row = function (k, v) { return '<tr><td valign="top" style="padding:6px 10px 6px 0;font-size:13px;color:#8C8078;white-space:nowrap;">' + k + '</td><td style="padding:6px 0;font-size:14px;color:#393130;line-height:1.6;word-break:break-all;">' + v + '</td></tr>'; };
    var body = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:12px;">'
      + row('哪一封', esc(name)) + (o.who ? row('沒收到的人', esc(o.who)) : '') + row('發生時間', esc(at)) + row('錯誤訊息', '<span style="color:#B43E32;">' + esc(msg) + '</span>')
      + '</table>'
      + (hint.length ? '<div style="margin-top:14px;font-size:13.5px;color:#4A403C;line-height:1.75;">' + hint.map(function (h) { return '・' + esc(h); }).join('<br>') + '</div>' : '');
    var html = mailFrame_({
      pre: name + '沒有寄出：' + msg,
      head: mailHead_('寄送失敗通知', esc(name) + '沒有寄出', o.who ? '收件人：' + esc(o.who) : '', '!'),
      body: body,
      cta: { url: log, text: '看 Apps Script 執行紀錄' },
      foot: '這封信只寄給你。同一件事一天只通知一次。'
    });
    var plain = name + '沒有寄出' + (o.who ? '（收件人：' + o.who + '）' : '') + '\n時間：' + at + '\n錯誤訊息：' + msg + (hint.length ? '\n\n' + hint.join('\n') : '') + '\n\n執行紀錄：' + log;
    MailApp.sendEmail({ to: to, subject: '【工作管理系統】⚠ ' + name + '沒有寄出（' + at + '）', htmlBody: html, body: plain, name: '工作管理系統' });
    p.setProperty(pk, day);
    return true;
  } catch (e2) { console.error('寄送失敗通知也寄不出去', e2); return false; }
}
/* 手動執行：故意出錯一次，寄一封測試用的錯誤通知給自己，看通知信長怎樣 */
function testFailAlert() {
  var ok = failAlert_('test', new Error('這是測試：故意讓它出錯，看看通知信長怎樣。系統其他地方都沒有問題。'), { force: true });
  return ok ? '已寄出測試通知到 ' + alertTo_() : '沒寄出，請看下方執行記錄的錯誤訊息';
}
/* 手動執行：把每日信的流程走一遍，但假裝〈任務主表〉讀不到，確認排程出錯時真的會寄通知（不會寄每日信） */
function testDailyFail() {
  var keep = readTasks_;
  readTasks_ = function () { return null; };
  try { dailyDigestForce_(); } finally { readTasks_ = keep; }
  return '已模擬一次失敗，去 Gmail 看有沒有收到「每日待辦信沒有寄出」的通知';
}
function dailyDigestForce_() {
  try { dailyDigest_(true); } catch (e) { failAlert_('daily', e, { force: true }); }
}

/* ======================= 第 9 批：資料庫（SOP／範本／Skill／商品更新／Agent Memory） =======================
   - SOP 存在〈循環步驟表〉五欄：網址・路徑（原 SOP 欄）、步驟、提示詞／指令、交棒、參考
   - 範本〈範本庫〉、技能〈Skill庫〉、商品更新〈商品更新〉，每次修改記在〈修改紀錄〉
   - 按儲存就立刻寫入那一筆（lib）；寫之前比對打開時的內容，有人改過就整筆不寫，回傳雲端現在的版本
   - 修改者不是擁有者（例如 Agent 04）→ 紀錄標「待確認」，擁有者確認或改回（libAct）
   - 檔案存在擁有者的雲端硬碟「工作管理系統」資料夾（只用 drive.file 權限：程式只看得到自己建立的檔案）
   - 帳密存在指令碼屬性（保密區），不進試算表；要輸入 PIN 才讀得到（cred）
   ============================================================================== */
var L9 = {
  STEPS: '循環步驟表', TPL: '範本庫', SKILL: 'Skill庫', LOG: '修改紀錄', PU: '商品更新', AM: 'Agent Memory',
  SOP: ['網址・路徑', '步驟', '提示詞／指令', '交棒', '參考'],
  TPL_ADD: ['用途說明', '雲端檔案', '檔案資訊', '圖片', '修改者'],
  SKILL_HDR: ['Skill ID', '名稱', '平台', '用途說明', '叫用提示詞', '哪裡找', '掛載步驟', '輸入', '產出', '雲端檔案', '檔案資訊', '雲端備份日期', 'AI 帳號更新日期', '狀態', '備註', '修改者', '最後更新'],
  LOG_HDR: ['紀錄ID', '時間', '修改者', '類型', '裝置', '動作', '對象', '名稱', '欄位', '改前', '改後', '狀態', '處理時間', '處理者'],
  PU_HDR: ['更新ID', '生效日', '收到日', '主題', '重點', '雲端資料夾', '資料夾資訊', '條文', '網頁', '社群貼文', '廣告', '相關專案', '備註', '修改者', '最後更新'],
  AM_HDR: ['紀錄ID', '子任務名稱', 'Task ID', '執行日期', '執行 Agent', 'SOP / Skill 版本', '審核狀態', 'MD 檔名', '雲端檔案（預覽連結）', '備註', '修改者', '最後更新', '專案'],
  KIND: { sop: 'SOP', tpl: '範本', skill: 'Skill', pu: '商品更新', am: 'Agent Memory', flow: '流程' },
  ROOT: '工作管理系統', MAXFILE: 25 * 1024 * 1024
};
function k9_(s) { return String(s == null ? '' : s).replace(/\s/g, ''); }
function txt9_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd');
  return String(v == null ? '' : v).replace(/\r\n?/g, '\n');
}
function now9_() { return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm'); }
/* 讀一張表：找表頭列、欄位對照（欄名去掉空白） */
function phys9_(name) { return !newTabs_() ? name : name === L9.STEPS ? '流程表' : name === L9.LOG ? CFG.LOG : name; }
function tbl9_(name, need) {
  var sh = SpreadsheetApp.getActive().getSheetByName(phys9_(name)); if (!sh) return null;
  var lr = Math.max(1, sh.getLastRow()), lc = Math.max(1, sh.getLastColumn());
  var v = sh.getRange(1, 1, lr, lc).getValues(), hr = -1;
  need = need || (name.indexOf(L9.STEPS) === 0 ? ['類別', '步驟號'] : name.indexOf(L9.TPL) === 0 ? ['範本ID', '範本名稱'] : null);
  for (var r = 0; r < Math.min(12, v.length) && hr < 0; r++) {
    var nm = v[r].map(k9_);
    if (need ? need.every(function (n) { return nm.indexOf(n) >= 0; }) : nm[0]) hr = r;
  }
  if (hr < 0) return null;
  var col = {}; v[hr].forEach(function (h, i) { var k = k9_(h); if (k && col[k] == null) col[k] = i; });
  return { sh: sh, v: v, hr: hr, col: col, lc: lc, name: name, need: need };
}
function ensureCols9_(T, names) {
  var add = names.filter(function (n) { return T.col[k9_(n)] == null; });
  if (!add.length) return T;
  var c0 = T.lc;
  /* 表頭最後一欄後面接著加 */
  var hrow = T.v[T.hr]; for (var i = hrow.length - 1; i >= 0; i--) if (String(hrow[i]).trim()) { c0 = i + 1; break; }
  T.sh.getRange(T.hr + 1, c0 + 1, 1, add.length).setValues([add]).setFontWeight('bold');
  return tbl9_(T.name, T.need);
}
function sheet9_(name, hdr) {
  sheet_(phys9_(name), hdr);
  var T = tbl9_(name);
  return T ? ensureCols9_(T, hdr) : tbl9_(name);
}
function libSheets9_() {
  sheet9_(L9.SKILL, L9.SKILL_HDR);
  sheet9_(L9.LOG, L9.LOG_HDR);
  sheet9_(L9.PU, L9.PU_HDR);
  sheet9_(L9.AM, L9.AM_HDR);   /* Agent Memory：網頁可新增／修改，用「專案＋子任務名稱」掛到子任務 */
  var st = tbl9_(L9.STEPS); if (st) ensureCols9_(st, L9.SOP.slice(1));
  var tp = tbl9_(L9.TPL); if (tp) ensureCols9_(tp, L9.TPL_ADD);
}
/* 一筆資料在哪一列 */
var L9_DEF = {
  sop: { sheet: L9.STEPS, name: function (o) { return o['類別'] + ' #' + o['步驟號'] + ' ' + o['步驟名稱']; },
    fields: L9.SOP, keyOf: function (o) { return o['類別'] + '#' + numTxt9_(o['步驟號']); } },
  tpl: { sheet: L9.TPL, id: '範本ID', prefix: 'T', name: function (o) { return o['範本名稱']; },
    fields: ['範本名稱', '類型', '掛載步驟', '主旨', '收件人', '副本', '內容', '原檔路徑／連結', '釘選', '備註', '用途說明', '雲端檔案', '檔案資訊', '圖片'] },
  skill: { sheet: L9.SKILL, id: 'Skill ID', prefix: 'S', name: function (o) { return o['名稱']; },
    fields: ['名稱', '平台', '用途說明', '叫用提示詞', '哪裡找', '掛載步驟', '輸入', '產出', '雲端檔案', '檔案資訊', '雲端備份日期', 'AI 帳號更新日期', '狀態', '備註'] },
  pu: { sheet: L9.PU, id: '更新ID', prefix: 'U', name: function (o) { return o['主題']; },
    fields: ['生效日', '收到日', '主題', '重點', '雲端資料夾', '資料夾資訊', '條文', '網頁', '社群貼文', '廣告', '相關專案', '備註'] },
  am: { sheet: L9.AM, id: '紀錄ID', prefix: 'M', name: function (o) { return o['子任務名稱']; },
    fields: ['專案', '子任務名稱', 'Task ID', '執行日期', '執行 Agent', 'SOP / Skill 版本', '審核狀態', 'MD 檔名', '雲端檔案（預覽連結）', '備註'] }
};
function numTxt9_(x) { var n = parseFloat(x); return isNaN(n) ? String(x || '').trim() : String(n); }
function rowObj9_(T, r) {
  /* 用原本的欄名回傳（含空白） */
  var out = {}; T.v[T.hr].forEach(function (h, i) { var name = String(h).trim(); if (name && out[name] == null) out[name] = txt9_(T.v[r][i]); });
  if (T.name === L9.STEPS && out['步驟名稱'] == null) out['步驟名稱'] = out['名稱'];
  return out;
}
function findRow9_(kind, T, key) {
  for (var r = T.hr + 1; r < T.v.length; r++) {
    if (kind === 'sop') {
      if (T.col['列別'] != null && T.v[r][T.col['列別']] !== '步驟') continue;        // 規則列也有步驟號，不能當成步驟
      if (String(T.v[r][T.col['類別']]).trim() + '#' + numTxt9_(T.v[r][T.col['步驟號']]) === key) return r;
    } else if (String(T.v[r][T.col[k9_(L9_DEF[kind].id)]]).trim() === key) return r;
  }
  return -1;
}
function nextId9_(kind, T) {
  var c = T.col[k9_(L9_DEF[kind].id)], mx = 0, pre = L9_DEF[kind].prefix;
  for (var r = T.hr + 1; r < T.v.length; r++) { var m = String(T.v[r][c]).match(/^[A-Z](\d+)$/); if (m) mx = Math.max(mx, +m[1]); }
  return pre + ('000' + (mx + 1)).slice(-3);
}
function setText9_(sh, row, col, val) {
  var rg = sh.getRange(row, col);
  rg.setNumberFormat('@');
  rg.setValue(val == null ? '' : String(val));
}
function lastDataRow9_(T, keyCol) {
  for (var r = T.v.length - 1; r > T.hr; r--) if (String(T.v[r][keyCol]).trim()) return r;
  return T.hr;
}
function clip9_(s) { s = s == null ? '' : String(s); return s.length > 49000 ? s.slice(0, 49000) + '…（太長，後面略）' : s; }
/* 這一筆最後一次是誰、什麼時候改的（衝突時給對照畫面用） */
function lastLog9_(kind, key) {
  var T = tbl9_(L9.LOG); if (!T) return null;
  var ty = L9.KIND[kind], cT = T.col[k9_('類型')], cO = T.col[k9_('對象')], cB = T.col[k9_('修改者')], cA = T.col[k9_('時間')];
  if (cT == null || cO == null) return null;
  for (var i = T.v.length - 1; i > T.hr; i--) {
    var r = T.v[i];
    if (String(r[cT]) === ty && String(r[cO]) === String(key)) return { by: String(r[cB] || ''), at: txt9_(r[cA]) };
  }
  return null;
}
function logRows9_(by, kind, key, name, changes, pend) {
  var L = logTab_(true), at = now9_(), ids = [];
  addRows_(L.sh, changes.map(function (c) {
    var id = 'L' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyMMddHHmmss') + Math.floor(Math.random() * 9000 + 1000), row = new Array(L.w).fill('');
    var o = { '紀錄ID': id, '時間': at, '修改者': by, '類型': L9.KIND[kind], '對象': key, '名稱': name, '欄位': c.f, '改前': clip9_(c.before), '改後': clip9_(c.after), '狀態': pend ? '待確認' : '已生效' };
    Object.keys(o).forEach(function (k) { if (L.col[k] != null) row[L.col[k]] = o[k]; });
    ids.push(id); return row;
  }), true);
  return ids;
}
/* ---- 長範本：內文超過 3,000 字就放雲端「工作管理系統／範本庫／內文」，試算表只留連結；以雲端那份為準 ---- */
var BODY_ = '☁ 內文在雲端：https://drive.google.com/file/d/';
function bodyId_(v) { v = String(v == null ? '' : v); return v.indexOf(BODY_) === 0 ? v.slice(BODY_.length).split('/')[0] : ''; }
function getBody_(v) { var id = bodyId_(v); return id ? drv9_('get', 'drive/v3/files/' + id + '?alt=media', { raw: true }).getContentText('UTF-8') : txt9_(v); }
function cell9_(kind, f, v) { return kind === 'tpl' && f === '內容' ? getBody_(v) : txt9_(v); }
function set9_(kind, T, r, f, val, id) {
  var c = T.col[k9_(f)];
  if (kind === 'tpl' && f === '內容') {
    var old = bodyId_(T.v[r] && T.v[r][c]); val = String(val == null ? '' : val);
    if (val.length > CFG.TPL_MAX) val = BODY_ + upload9_(folderPath9_([L9.ROOT, '範本庫', '內文']), safeName9_(id) + '_內文_' + ymd9_() + '.html', 'text/html', Utilities.newBlob(val, 'text/html').getBytes()).id + '/view';
    if (old) try { drv9_('patch', 'drive/v3/files/' + old + '?fields=id', { json: { trashed: true } }); } catch (e) { console.error(e); }
  }
  setText9_(T.sh, r + 1, c + 1, val);
}
function fillBodies_(sheets) {
  sheets.forEach(function (s) { if (s.name === L9.TPL) s.values.forEach(function (row) { row.forEach(function (x, i) { if (bodyId_(x)) row[i] = getBody_(x); }); }); });
}
/* 背景補長範本的內文；還沒搬的長範本順手搬上去（一次最多 4 個，避免逾時） */
function tplBodies_() {
  var T = tbl9_(L9.TPL), out = {}, n = 0, more = false; if (!T) return { ok: true, bodies: out };
  var c = T.col['內容'], k = T.col[k9_('範本ID')], lock = LockService.getScriptLock();
  for (var r = T.hr + 1; r < T.v.length; r++) {
    var id = String(T.v[r][k]).trim(), v = txt9_(T.v[r][c]); if (!id) continue;
    if (bodyId_(v)) { try { out[id] = getBody_(v); } catch (e) { out[id] = null; } continue; }
    if (!newTabs_() || v.length <= CFG.TPL_MAX) continue;
    if (++n > 4) { more = true; continue; }
    lock.waitLock(20000);
    try { if (txt9_(T.sh.getRange(r + 1, c + 1).getValue()) === v) set9_('tpl', T, r, '內容', v, id); } finally { lock.releaseLock(); }
  }
  return { ok: true, bodies: out, more: skillIn_() || more };
}
/* 〈Skill匯入〉有資料時：把全文存成 MD 放「工作管理系統／Skill庫」，連結寫回〈Skill庫〉，存好一列刪一列，全部存完刪掉這一頁（一次最多 4 個） */
function skillIn_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Skill匯入'), T = sh && newTabs_() && tbl9_(L9.SKILL); if (!T) return false;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    for (var n = 0; n < 4 && sh.getLastRow() > 1; n++) {
      var a = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0], r = findRow9_('skill', T, String(a[0]).trim());
      if (r > 0) {
        var fid = folderPath9_([L9.ROOT, 'Skill庫', safeName9_(a[1] || '其他')]);
        var f = fileInfo9_(upload9_(fid, safeName9_(a[2]) + '_' + ymd9_() + '.md', 'text/markdown', Utilities.newBlob(a.slice(3).join(''), 'text/markdown').getBytes()), fid);
        var o = { '雲端檔案': f.url, '檔案資訊': JSON.stringify(f), '雲端備份日期': now9_().slice(0, 10), 'AI 帳號更新日期': now9_().slice(0, 10) };
        Object.keys(o).forEach(function (k) { setText9_(T.sh, r + 1, T.col[k9_(k)] + 1, o[k]); });
      }
      sh.deleteRow(2);
    }
    if (sh.getLastRow() > 1) return true;
    ss.deleteSheet(sh); return false;
  } finally { lock.releaseLock(); }
}
function byOf9_(req, who) {
  var owner = ownerName_() || who.name || '';
  var by = String(req.by || '').trim() || owner;
  return { by: by, pend: by !== owner, owner: owner };
}
/* lib：寫一筆 SOP／範本／Skill／商品更新
   req = {kind, key（新增時省略）, isNew, del, before:{欄:打開時的值}, after:{欄:新值}, by} */
function libSave_(req, who) {
  var kind = req.kind, D = L9_DEF[kind]; if (!D) return { ok: false, err: 'bad_kind' };
  libSheets9_();
  var T = tbl9_(D.sheet); if (!T) return { ok: false, err: 'server', msg: '找不到〈' + D.sheet + '〉' };
  var B = byOf9_(req, who), key = String(req.key || '').trim(), r = -1, isNew = !!req.isNew;
  var after = req.after || {}, before = req.before || {};
  Object.keys(after).forEach(function (f) { if (D.fields.indexOf(f) < 0) delete after[f]; });
  if (!isNew) {
    r = findRow9_(kind, T, key);
    if (r < 0) return { ok: false, err: 'gone', msg: '這一筆已經不在了（可能被刪除或改了編號）' };
    var cur = rowObj9_(T, r), diff = []; if (kind === 'tpl') cur['內容'] = getBody_(cur['內容']);
    Object.keys(before).forEach(function (f) {
      if (cur[f] == null) return;
      if (txt9_(cur[f]).replace(/\s+$/, '') !== txt9_(before[f]).replace(/\s+$/, '')) diff.push(f);
    });
    if (diff.length && !req.force) return { ok: false, err: 'conflict', fields: diff, cur: cur, kind: kind, key: key, last: lastLog9_(kind, key) };
    if (req.del) {
      if (kind === 'sop') return { ok: false, err: 'bad_op' };
      var ids0 = logRows9_(B.by, kind, key, D.name(cur), [{ f: '（刪除）', before: JSON.stringify(cur), after: '' }], B.pend);
      T.sh.deleteRow(r + 1);
      return { ok: true, deleted: true, log: ids0, pend: B.pend };
    }
  } else {
    if (kind === 'sop') return { ok: false, err: 'bad_op' };
    var kc = T.col[k9_(D.id)];
    r = lastDataRow9_(T, kc) + 1;
    key = nextId9_(kind, T);
    setText9_(T.sh, r + 1, kc + 1, key);
    T = tbl9_(D.sheet);
  }
  var changes = [], cur2 = isNew ? {} : cur;
  Object.keys(after).forEach(function (f) {
    var c = T.col[k9_(f)]; if (c == null) return;
    var old = isNew ? '' : txt9_(cur2[f]), nv = txt9_(after[f]);
    if (old === nv) return;
    set9_(kind, T, r, f, nv, key);
    changes.push({ f: f, before: old, after: nv });
  });
  if (isNew) changes.unshift({ f: '（新增）', before: '', after: key });
  if (!changes.length) return { ok: true, row: cur2, log: [], same: true, key: key };
  if (T.col['修改者'] != null) setText9_(T.sh, r + 1, T.col['修改者'] + 1, B.by);
  if (T.col['最後更新'] != null) setText9_(T.sh, r + 1, T.col['最後更新'] + 1, now9_());
  SpreadsheetApp.flush();
  T = tbl9_(D.sheet); r = isNew ? findRow9_(kind, T, key) : findRow9_(kind, T, kind === 'sop' ? key : key);
  var row = rowObj9_(T, r); if (kind === 'tpl') row['內容'] = after['內容'] != null ? txt9_(after['內容']) : (cur2['內容'] || '');
  var ids = logRows9_(B.by, kind, kind === 'sop' ? key : key, D.name(row), changes, B.pend);
  return { ok: true, row: row, key: key, log: ids, pend: B.pend };
}
/* libAct：確認或改回〈修改紀錄〉裡的修改。req = {ids:[紀錄ID], act:'confirm'|'revert'} */
function libAct_(req, who) {
  var L = tbl9_(L9.LOG); if (!L) return { ok: false, err: 'server', msg: '找不到〈修改紀錄〉' };
  var ids = (req.ids || []).map(String), at = now9_(), done = [], bad = [];
  var rows = [];
  for (var r = L.hr + 1; r < L.v.length; r++) if (ids.indexOf(String(L.v[r][L.col['紀錄ID']])) >= 0) rows.push(r);
  if (req.act === 'revert') rows.reverse();
  rows.forEach(function (r) {
    var o = rowObj9_(L, r);
    if (req.act === 'revert') {
      var kind = Object.keys(L9.KIND).filter(function (k) { return L9.KIND[k] === o['類型']; })[0], D = L9_DEF[kind];
      var T = tbl9_(D.sheet), tr = findRow9_(kind, T, o['對象']);
      if (o['欄位'] === '（新增）') {
        if (tr >= 0) T.sh.deleteRow(tr + 1);
      } else if (o['欄位'] === '（刪除）') {
        if (tr < 0) {
          var obj = {}; try { obj = JSON.parse(o['改前']); } catch (e) {}
          var kc = T.col[k9_(D.id)], nr = lastDataRow9_(T, kc) + 2;
          Object.keys(obj).forEach(function (f) { var c = T.col[k9_(f)]; if (c != null) set9_(kind, T, nr - 1, f, obj[f], o['對象']); });
        }
      } else {
        if (tr < 0) { bad.push({ id: o['紀錄ID'], why: '這一筆已經不在了' }); return; }
        var c = T.col[k9_(o['欄位'])];
        var curV = cell9_(kind, o['欄位'], T.v[tr][c]);
        if (curV !== txt9_(o['改後'])) { bad.push({ id: o['紀錄ID'], why: '之後又被改過，不能直接改回', cur: curV }); return; }
        set9_(kind, T, tr, o['欄位'], o['改前'], o['對象']);
        if (T.col['最後更新'] != null) setText9_(T.sh, tr + 1, T.col['最後更新'] + 1, at);
      }
    }
    setText9_(L.sh, r + 1, L.col['狀態'] + 1, req.act === 'revert' ? '已改回' : '已確認');
    setText9_(L.sh, r + 1, L.col['處理時間'] + 1, at);
    setText9_(L.sh, r + 1, L.col['處理者'] + 1, who.name || '');
    done.push(o['紀錄ID']);
  });
  return { ok: !bad.length, done: done, bad: bad, err: bad.length ? 'partial' : undefined };
}

/* ---------- 雲端硬碟（Drive API v3，drive.file 權限） ---------- */
function drv9_(method, path, opt) {
  opt = opt || {};
  var p = { method: method, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  if (opt.json) { p.contentType = 'application/json'; p.payload = JSON.stringify(opt.json); }
  if (opt.payload) { p.payload = opt.payload; p.contentType = opt.contentType; }
  var r = UrlFetchApp.fetch(/^https:/.test(path) ? path : 'https://www.googleapis.com/' + path, p), code = r.getResponseCode();
  if (code >= 300) throw new Error('雲端硬碟回應 ' + code + '：' + r.getContentText().slice(0, 300));
  return opt.raw ? r : JSON.parse(r.getContentText() || '{}');
}
var F9 = 'id,name,mimeType,size,webViewLink,thumbnailLink,parents,trashed,modifiedTime';
function q9_(s) { return String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); }
function folder9_(name, parent) {
  var props = PropertiesService.getScriptProperties(), pk = 'df_' + hash_((parent || 'root') + '|' + name), id = props.getProperty(pk);
  if (id) { try { var m = drv9_('get', 'drive/v3/files/' + id + '?fields=id,trashed'); if (!m.trashed) return id; } catch (e) {} }
  var q = "name='" + q9_(name) + "' and mimeType='application/vnd.google-apps.folder' and trashed=false and '" + (parent || 'root') + "' in parents";
  var l = drv9_('get', 'drive/v3/files?q=' + encodeURIComponent(q) + '&fields=files(id)');
  id = (l.files && l.files[0]) ? l.files[0].id : drv9_('post', 'drive/v3/files?fields=id', { json: { name: name, mimeType: 'application/vnd.google-apps.folder', parents: [parent || 'root'] } }).id;
  props.setProperty(pk, id);
  return id;
}
function folderPath9_(parts) { var id = 'root'; parts.forEach(function (p) { id = folder9_(p, id); }); return id; }
function safeName9_(s) { return String(s || '').replace(/[\\\/:*?"<>|\r\n\t]+/g, '_').replace(/\s+/g, ' ').replace(/_+/g, '_').trim().slice(0, 100) || '未命名'; }
function ymd9_() { return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd'); }
function upload9_(folderId, name, mime, bytes) {
  var bd = 'wm9' + Utilities.getUuid().replace(/-/g, '');
  var head = '--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify({ name: name, parents: [folderId], mimeType: mime }) +
    '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\nContent-Transfer-Encoding: base64\r\n\r\n';
  var body = head + Utilities.base64Encode(bytes) + '\r\n--' + bd + '--';
  return drv9_('post', 'upload/drive/v3/files?uploadType=multipart&fields=' + F9, { payload: body, contentType: 'multipart/related; boundary=' + bd });
}
function fileInfo9_(m, folder) { return { id: m.id, name: m.name, mime: m.mimeType, size: +m.size || 0, url: m.webViewLink || ('https://drive.google.com/file/d/' + m.id + '/view'), folder: folder || (m.parents || [])[0] || '' }; }
/* up：上傳一個檔案。req = {kind:'tpl'|'img'|'skill'|'pu', cat, step, base, ext, mime, b64, old, plat, pu(資料夾名稱)} */
function up9_(req) {
  var bytes = Utilities.base64Decode(String(req.b64 || ''));
  if (!bytes.length) return { ok: false, err: 'empty' };
  if (bytes.length > L9.MAXFILE) return { ok: false, err: 'server', msg: '檔案太大（上限 25 MB）' };
  var ext = String(req.ext || '').replace(/^\./, '').replace(/[^\w]/g, '').slice(0, 8), dot = ext ? '.' + ext : '';
  var base = safeName9_(req.base), step = safeName9_(req.step || ''), parts, name;
  if (req.kind === 'tpl' || req.kind === 'img') {
    parts = [L9.ROOT, '範本庫', safeName9_(req.cat || '未分類')];
    if (req.kind === 'img') parts.push('信件圖片');
    name = base + (req.step ? '_' + step : '') + '_' + ymd9_() + (req.kind === 'img' && req.n ? '_圖' + req.n : '') + dot;
  } else if (req.kind === 'skill') {
    parts = [L9.ROOT, 'Skill庫', safeName9_(req.plat || '其他')];
    name = base + (req.step ? '_' + step : '') + '_' + ymd9_() + dot;
  } else if (req.kind === 'pu') {
    parts = [L9.ROOT, '商品更新', safeName9_(req.pu || '未命名')];
    name = base + '_' + ymd9_() + dot;
  } else return { ok: false, err: 'bad_kind' };
  var fid = folderPath9_(parts);
  var m = upload9_(fid, name, req.mime || 'application/octet-stream', bytes), moved = null;
  if (req.old && req.kind !== 'img' && req.kind !== 'pu') {
    try {
      var om = drv9_('get', 'drive/v3/files/' + req.old + '?fields=id,parents');
      var oldDir = folder9_('舊版', (om.parents || [fid])[0]);
      drv9_('patch', 'drive/v3/files/' + req.old + '?addParents=' + oldDir + '&removeParents=' + (om.parents || []).join(',') + '&fields=id');
      moved = req.old;
    } catch (e) { moved = 'fail:' + errMsg_(e); }
  }
  return { ok: true, file: fileInfo9_(m, fid), moved: moved };
}
/* fget：讀檔案內容（圖片、MD、eml），或縮圖 */
function fget9_(req) {
  var id = String(req.id || ''); if (!/^[\w-]+$/.test(id)) return { ok: false, err: 'bad_id' };
  var m = drv9_('get', 'drive/v3/files/' + id + '?fields=' + F9);
  if (req.as === 'thumb') {
    if (!m.thumbnailLink) return { ok: true, none: true, meta: fileInfo9_(m) };
    var t = drv9_('get', String(m.thumbnailLink).replace(/=s\d+$/, '=s1200'), { raw: true });
    return { ok: true, b64: Utilities.base64Encode(t.getContent()), mime: 'image/png', meta: fileInfo9_(m) };
  }
  if ((+m.size || 0) > 10 * 1024 * 1024) return { ok: false, err: 'server', msg: '檔案太大，不在系統裡讀' };
  var r = drv9_('get', 'drive/v3/files/' + id + '?alt=media', { raw: true });
  return { ok: true, b64: Utilities.base64Encode(r.getContent()), mime: m.mimeType, meta: fileInfo9_(m) };
}
/* 商品更新：建立或改名那一次更新的資料夾 */
function puFolder9_(req) {
  var name = safeName9_(req.name), base = folderPath9_([L9.ROOT, '商品更新']);
  if (req.id) {
    var m0 = drv9_('patch', 'drive/v3/files/' + req.id + '?fields=' + F9, { json: { name: name } });
    return { ok: true, folder: fileInfo9_(m0) };
  }
  var id = folder9_(name, base), m = drv9_('get', 'drive/v3/files/' + id + '?fields=' + F9);
  return { ok: true, folder: fileInfo9_(m) };
}
/* 列出程式放進某資料夾的檔案（drive.file：使用者自己在雲端硬碟拖進去的檔案看不到） */
function ls9_(req) {
  var id = String(req.id || ''); if (!/^[\w-]+$/.test(id)) return { ok: false, err: 'bad_id' };
  var q = "'" + id + "' in parents and trashed=false and mimeType!='application/vnd.google-apps.folder'";
  var l = drv9_('get', 'drive/v3/files?q=' + encodeURIComponent(q) + '&orderBy=name&fields=files(' + F9 + ')');
  return { ok: true, files: (l.files || []).map(function (m) { return fileInfo9_(m, id); }) };
}

/* ---------- 保密區：帳密與 PIN ---------- */
function credKey9_(k) { return 'cr_' + hash_('step|' + String(k || '')); }
function credState9_() {
  var p = PropertiesService.getScriptProperties(), all = p.getProperties(), n = {};
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('cr_') !== 0 || k === 'cr_pin' || k === 'cr_salt' || k === 'cr_fail') return;
    try { var o = JSON.parse(all[k]); if (o && o.k) n[o.k] = (String(o.t || '').split('\n').filter(function (x) { return x.trim(); })).length; } catch (e) {}
  });
  return { pin: !!p.getProperty('cr_pin'), n: n };
}
function pinOk9_(pin) {
  var p = PropertiesService.getScriptProperties(), f = {};
  try { f = JSON.parse(p.getProperty('cr_fail') || '{}'); } catch (e) {}
  if (f.until && Date.now() < f.until) return { ok: false, err: 'pin_lock', msg: 'PIN 錯太多次，' + Math.ceil((f.until - Date.now()) / 60000) + ' 分鐘後再試' };
  var h = p.getProperty('cr_pin'); if (!h) return { ok: false, err: 'pin_none' };
  if (hash_(p.getProperty('cr_salt') + '|' + String(pin || '')) !== h) {
    f.n = (f.n || 0) + 1; if (f.n >= 5) { f.until = Date.now() + 15 * 60000; f.n = 0; }
    p.setProperty('cr_fail', JSON.stringify(f));
    return { ok: false, err: 'pin_bad', msg: f.until ? 'PIN 錯 5 次，鎖 15 分鐘' : 'PIN 不對（還可以再試 ' + (5 - f.n) + ' 次）' };
  }
  p.deleteProperty('cr_fail');
  return { ok: true };
}
function cred9_(req, who) {
  var p = PropertiesService.getScriptProperties();
  if (req.do === 'state') return { ok: true, cred: credState9_() };
  if (req.do === 'pin') {
    var pin = String(req.pin || '');
    if (!/^\d{4,6}$/.test(pin)) return { ok: false, err: 'pin_fmt', msg: 'PIN 要 4～6 位數字' };
    if (p.getProperty('cr_pin')) { var c0 = pinOk9_(req.old); if (!c0.ok) return c0; }
    var salt = Utilities.getUuid(); p.setProperty('cr_salt', salt); p.setProperty('cr_pin', hash_(salt + '|' + pin));
    return { ok: true, cred: credState9_() };
  }
  var chk = pinOk9_(req.pin); if (!chk.ok) return chk;
  if (req.do === 'get') {
    var raw = p.getProperty(credKey9_(req.key)); var o = raw ? JSON.parse(raw) : null;
    return { ok: true, text: o ? o.t : '', at: o ? o.at : '', by: o ? o.by : '' };
  }
  if (req.do === 'set') {
    var t = String(req.text || '').replace(/\r\n?/g, '\n').trim();
    if (!t) p.deleteProperty(credKey9_(req.key));
    else p.setProperty(credKey9_(req.key), JSON.stringify({ k: String(req.key), t: t, at: now9_(), by: who.name || '' }));
    logRows9_(byOf9_(req, who).by, 'sop', String(req.key), String(req.key), [{ f: '帳密', before: '（保密區，不記內容）', after: t ? '（帳密已更新，' + t.split('\n').length + ' 行）' : '（帳密已清空）' }], false);
    return { ok: true, cred: credState9_() };
  }
  return { ok: false, err: 'bad_op' };
}
function credPut9_(key, text, by) {
  var p = PropertiesService.getScriptProperties(), k = credKey9_(key), old = p.getProperty(k), t0 = '';
  try { t0 = old ? JSON.parse(old).t : ''; } catch (e) {}
  var lines = t0 ? t0.split('\n') : [];
  String(text || '').split('\n').forEach(function (l) { if (l.trim() && lines.indexOf(l) < 0) lines.push(l); });
  p.setProperty(k, JSON.stringify({ k: key, t: lines.join('\n'), at: now9_(), by: by || '' }));
}
/* 主管檢視：〈循環步驟表〉的 SOP 五欄清空 */
function stripSop9_(s) {
  var v = s.values, hr = -1;
  for (var r = 0; r < Math.min(12, v.length) && hr < 0; r++) {
    var nm = v[r].map(k9_); if (nm.indexOf('類別') >= 0 && nm.indexOf('步驟號') >= 0) hr = r;
  }
  if (hr < 0) return;
  var drop = ['SOP'].concat(L9.SOP).map(k9_), cols = [];
  v[hr].forEach(function (h, i) { if (drop.indexOf(k9_(h)) >= 0) cols.push(i); });
  for (var r2 = hr + 1; r2 < v.length; r2++) cols.forEach(function (c) { v[r2][c] = ''; });
}
/* .eml（Outlook 打開就是一封新信草稿）：HTML 內文＋內嵌圖片（cid） */
function b64wrap9_(s) { return String(s).replace(/(.{76})/g, '$1\r\n'); }
function mimeHdr9_(s) { s = String(s || ''); return /^[\x20-\x7e]*$/.test(s) ? s : '=?UTF-8?B?' + Utilities.base64Encode(s, Utilities.Charset.UTF_8) + '?='; }
function eml9_(o) {
  var bd = 'wm9rel' + Utilities.getUuid().replace(/-/g, '');
  var html = '<html><head><meta charset="utf-8"></head><body>' + (o.html || '') + '</body></html>';
  var L = ['X-Unsent: 1', 'MIME-Version: 1.0', 'Subject: ' + mimeHdr9_(o.subj || '')];
  if (o.to) L.push('To: ' + mimeHdr9_(o.to));
  if (o.cc) L.push('Cc: ' + mimeHdr9_(o.cc));
  L.push('Content-Type: multipart/related; boundary="' + bd + '"', '', '--' + bd, 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64wrap9_(Utilities.base64Encode(html, Utilities.Charset.UTF_8)));
  (o.imgs || []).forEach(function (im) {
    L.push('--' + bd, 'Content-Type: ' + im.mime, 'Content-Transfer-Encoding: base64', 'Content-ID: <' + im.cid + '>', 'Content-Disposition: inline; filename="' + mimeHdr9_(im.name || im.cid) + '"', '', b64wrap9_(im.b64));
  });
  L.push('--' + bd + '--', '');
  return Utilities.newBlob(L.join('\r\n'), 'message/rfc822').getBytes();
}

function tplIsV9_() {
  if (newTabs_()) return true;
  var T = tbl9_(L9.TPL); return !!(T && T.col['檔案資訊'] != null);
}
/* 網頁載入時要的：擁有者名稱、帳密筆數、還沒確認的修改（只讀狀態欄，再抓符合的那幾列） */
function lib9State_() {
  var pend = [], late = [], L = logTab_(true), n = L.sh ? L.sh.getLastRow() - 1 : 0;
  if (n > 0) {
    var hdr = L.sh.getRange(1, 1, 1, L.w).getValues()[0];
    L.sh.getRange(2, L.col['狀態'] + 1, n, 1).getValues().forEach(function (x, i) {
      if (x[0] !== '待確認' && x[0] !== '逾期未確認') return;
      var o = {}; L.sh.getRange(i + 2, 1, 1, L.w).getValues()[0].forEach(function (v, j) { o[String(hdr[j]).trim()] = v instanceof Date ? Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd HH:mm') : txt9_(v); });
      (x[0] === '待確認' ? pend : late).push(o);
    });
  }
  return { owner: ownerName_(), cred: credState9_(), pend: pend, late: late, v9: tplIsV9_() };
}

/* 第四頁 v1.0 — 僅限編輯者。由原 doPost 驗證身分，既有 API 不變。 */
var AG4Q_=['任務包ID','建立時間','專案','子任務摘要','任務包網址','狀態','領取者','成果網址','子任務快照','驗收記錄','派工人','請求指紋'];
var AG4M_=['訊息ID','時間','角色','類型','內容','任務包ID','連結','處理狀態','回覆','回覆時間'];
/* 新版面〈Agent 協作〉：派工、訊息放同一頁，用「列別」分；這裡是舊欄位對到新欄位的順序 */
var AG4H_=['列別','ID','時間','專案','類型','內容','任務包ID','連結','狀態','領取者／角色','成果／回覆','回覆時間','派工人','子任務快照','驗收記錄','請求指紋'];
var AG4X_={q:[1,2,3,5,7,8,9,10,13,14,12,15],m:[1,2,9,4,5,6,7,8,10,11]};
function ag4Table_(kind,create){
  var q=kind==='q', nw=newTabs_(), h=nw?AG4H_:(q?AG4Q_:AG4M_), name=nw?'Agent 協作':(q?'Agent 派工清單':'Agent 訊息中心');
  var X=nw?AG4X_[kind]:h.map(function(_,i){return i;}), tag=q?'派工':'訊息';
  var sh=SpreadsheetApp.getActive().getSheetByName(name);
  if(!sh&&!create)return {rows:[]};
  if(!sh)sh=sheet_(name,h);
  var values=sh.getDataRange().getDisplayValues();
  if(JSON.stringify(values.shift())!==JSON.stringify(h))throw Error(name+' 欄位不符，已停止，未覆蓋原表');
  var seen=Object.create(null), rows=[];
  values.forEach(function(a,i){
    if(!a.join('').trim()||(nw&&a[0]!==tag))return;
    var v=X.map(function(c){return a[c];});
    if(!v[0])throw Error(name+' 第 '+(i+2)+' 列缺少 ID');
    if(seen[v[0]])throw Error(name+' 有重複 ID，請核對 '+v[0]);
    seen[v[0]]=true; rows.push({n:i+2,v:v});
  });
  return {sh:sh,rows:rows,
    set:function(n,at,vals){vals.forEach(function(x,i){sh.getRange(n,X[at-1+i]+1).setValue(x);});},
    add:function(v){var a=new Array(h.length).fill('');if(nw)a[0]=tag;v.forEach(function(x,i){a[X[i]]=x;});addRows_(sh,[a]);}};
}
function ag4Str_(v,n){
  var s=String(v==null?'':v);
  if(s.length>(n||30000))throw Error('欄位過長，請改用附件');
  return /^\s*[=+@-]/.test(s)?"'"+s:s;
}
function ag4View_(){
  var q=ag4Table_('q',false),m=ag4Table_('m',false);
  var links=(PropertiesService.getScriptProperties().getProperty('AG4_CHANNELS')||'').split(',');
  return {ok:true,nt:newTabs_(),channels:[''].concat(links.slice(0,5)),ready:!!(q.sh&&m.sh),q:q.rows.map(function(r){return r.v.slice(0,10)}),m:m.rows.map(function(r){return r.v}),multi:true,ex:flEx_()};
}
function ag4Find_(t,id){
  var r=t.rows.filter(function(r){return r.v[0]===id;})[0];
  if(!r)throw Error('找不到此筆紀錄，請重新整理');
  return r;
}
function ag4Main_(p){
  var sh=SpreadsheetApp.getActive().getSheetByName('任務主表'), v=sh.getDataRange().getValues();
  var h=v.slice(0,12).map(function(r){return r.map(function(c){return String(c).replace(/\s/g,"")})}).filter(function(r){return r.indexOf('專案')>=0&&r.indexOf('子任務名稱')>=0;})[0];
  if(!h||h.indexOf('循環步驟')<0||h.indexOf('類別')<0)throw Error('找不到任務主表欄名');
  var used={};
  p.tasks.forEach(function(t){
    var r=v[t.row-1];
    function cell(n){return r?String(r[h.indexOf(n)]==null?'':r[h.indexOf(n)]).trim():''}
    if(!r||used[t.row]||cell('專案')!==(t.project||p.name)||cell('類別')!==(t.cat||p.cat)||cell('子任務名稱')!==t.name||String(t.step||'')!==String(+cell('循環步驟')||''))throw Error('子任務已異動或未儲存，請重讀試算表後重新選擇');
    used[t.row]=true;
  });
}
function ag4Publish_(p,q,who){
  if(!p||!/^P[0-9a-f]{24}$/.test(p.id)||!p.name||!Array.isArray(p.tasks)||!p.tasks.length||!Array.isArray(p.files)||!p.text||p.text.length>400000)throw Error('請確認任務包內容完整');
  var fingerprint='h'+hash_(JSON.stringify(p)), existing=q.rows.filter(function(x){return x.v[0]===p.id;})[0];
  if(existing){
    if(existing.v[11]!==fingerprint||existing.v[10]!==who.email)throw Error('任務包版本不同，請確認派工紀錄');
    return;
  }
  ag4Main_(p);
  var tally=0, used={};
  p.files.forEach(function(f){
    tally+=f.data.length;
    if(!f.name||!/^[-+.\w]+\/[-+.\w]+$/.test(f.type)||!f.data||tally>14*1024*1024)throw Error('附件無效或合計超過 10 MB');
  });
  var snap=ag4Str_(JSON.stringify(p.tasks)), summary=ag4Str_(p.tasks.map(function(t){return '#'+(t.step||'–')+' '+t.name}).join(' ｜ '));
  // 未完成上傳前不發布列。重試復用相同 ID 的資料夾與已上傳的檔案。
  var folder=folderPath9_([L9.ROOT,'Agent 工作區',p.id+'_'+fingerprint.slice(0,12)]);
  var prior=drv9_('get','drive/v3/files?q='+encodeURIComponent("'"+folder+"' in parents and trashed=false")+'&pageSize=1000&fields=files(name,size)');
  function put(name,type,bytes){
    if((prior.files||[]).some(function(f){return f.name===name&&+f.size===bytes.length;}))return;
    upload9_(folder,name,type,bytes);
  }
  p.files.forEach(function(f,i){put((i+1)+'_'+safeName9_(f.name),f.type,Utilities.base64Decode(f.data));});
  put('00_派工說明.md','text/markdown',Utilities.newBlob(p.text,'text/plain').getBytes());
  ag4Main_(p);
  q.add([p.id,now9_(),ag4Str_(p.name),summary,'https://drive.google.com/drive/folders/'+folder,'待領取','','',snap,'{}',ag4Str_(who.email),fingerprint]);
}
API.agent4=function(req,who){
  needEdit_(who);
  if(req.action==='list')return ag4View_();
  var lock=LockService.getScriptLock();lock.waitLock(25000);
  try{
    var q=ag4Table_('q',true),m=ag4Table_('m',true);
    var a=req.action,r,v,answer;
    if(a==='init'){} // 建立專用索引，原有工作表一律不寫
    else if(a==='send')ag4Publish_(req.pack,q,who);
    else if(a==='role'){
      if(!/^0[0-5]$/.test(req.role)||!String(req.value||'').trim())throw Error('角色或指示空白');
      var prev=m.rows.filter(function(x){return x.v[2]===req.role&&x.v[3]==='角色設定';}).pop();
      if((prev?prev.v[0]:'')!==req.base)throw Error('已有新版角色指示，請同步後重試');
      m.add(['R'+Utilities.getUuid(),now9_(),"'"+req.role,'角色設定',ag4Str_(req.value,8000),'','','平台版','','']);
    }else if(a==='decision'){
      if(!Array.isArray(req.ids)||!req.ids.length||!['已同意','略過'].includes(req.result))throw Error('缺少建議');
      var rows=req.ids.map(function(id){var x=ag4Find_(m,id);if(x.v[3]!=='建議'||!['待確認',''].includes(x.v[7]))throw Error('建議已處理，請同步');return x;});
      rows.forEach(function(x){m.set(x.n,8,[req.result,req.result,now9_()]);});
    }else if(a==='reply'){
      r=ag4Find_(m,req.id);
      if(r.v[3]==='角色設定'||r.v[3]==='建議'||r.v[8]||!String(req.value||'').trim())throw Error('此訊息已處理或內容空白');
      m.set(r.n,8,['已回覆',ag4Str_(req.value,8000),now9_()]);
    }else if(a==='review'){
      r=ag4Find_(q,req.id);v=r.v;
      if(!['待驗收','已交付','退修'].includes(v[5])||v[9]!==req.base)throw Error('狀態或驗收紀錄已變更，請同步');
      var items=JSON.parse(v[8]),key=String(req.index),checks=JSON.parse(v[9]||'{}');
      if(!/^\d+$/.test(key)||!items[key]||!['核可','退修'].includes(req.result)|| (req.result==='退修'&&!String(req.value||'').trim()))throw Error('請確認驗收項目及退修說明');
      checks[key]={state:req.result,note:String(req.value||'').slice(0,1200),at:now9_()};
      var status=items.every(function(t,i){return checks[i]&&checks[i].state==='核可'})?'已驗收':items.some(function(t,i){return checks[i]&&checks[i].state==='退修'})?'退修':'待驗收';
      var payload=ag4Str_(JSON.stringify(checks));
      q.set(r.n,10,[payload]);q.set(r.n,6,[status]);
    }else throw Error('未支援此操作');
    SpreadsheetApp.flush();
    return ag4View_();
  }finally{lock.releaseLock();}
};

/* ============================== v21：流程設計（新增專案循環）與分工標籤 ==============================
   - 〈流程表〉是唯一的順序來源：存檔時列順序和步驟號一起變成新的 1、2、3，並同時更新所有用到步驟號的地方
   - 停用的步驟留在原本的位置，步驟號改成前一步＋0.1（例：5.1），所以做到一半的專案先後順序不會亂
   - 新加的步驟把當時已經有的專案記在「不套用的專案」，勾選要套用的除外；之後新開的專案一律套用
   - 每一個寫入都記下原值；中途出錯或最後核對不符，全部照相反順序還原                                    */
var FL_ADD = ['協作範圍', '不套用的專案'];
var FL_F = { n: '名稱', h: '預估工時', w: '等待天數', k: '節點類型', wt: '週期類型', wd: '週幾/每月幾號' };
var FL_HUMAN = '人類自行執行', FL_AI = 'AI Agent 協作';
function flSteps_(sm, off, p, tasks) {
  var has = {}; tasks.forEach(function (t) { if (t.stp) has[t.stp] = 1; });
  return sm.filter(function (s) { return has[s.no] || (s.not || []).indexOf(p) < 0; })
    .concat(off.filter(function (s) { return has[s.no]; })).sort(function (a, b) { return a.no - b.no; });
}
/* 文字看起來像公式、數字或日期時加上 '，避免試算表自動轉換 */
function flLit_(v) { return typeof v === 'string' && v && (/^[=+'@]/.test(v) || /^[\d\s\/\-.:,%]+$/.test(v)) ? "'" + v : v; }
function flTx_() {
  var u = [];
  return {
    set: function (sh, r, c, v) {
      var g = sh.getRange(r, c), f = g.getFormula(), o = f || g.getValue();
      if (!f && !(o instanceof Date) && !(v instanceof Date) && typeof o === typeof v && o === v) return;
      u.push(function () { sh.getRange(r, c).setValue(f ? f : flLit_(o)); });
      g.setValue(flLit_(v));
    },
    formula: function (sh, r, c, f) { sh.getRange(r, c).setFormulaR1C1(f); },            // 只用在剛插入的列，還原時整列刪掉
    move: function (sh, from, to) {                                                        // 只往上搬
      if (from === to) return;
      sh.moveRows(sh.getRange(from, 1), to); u.push(function () { sh.moveRows(sh.getRange(to, 1), from + 1); });
    },
    insert: function (sh, after, n) { if (!n) return; sh.insertRowsAfter(after, n); u.push(function () { sh.deleteRows(after + 1, n); }); },
    prop: function (k, v) {
      var p = PropertiesService.getScriptProperties(), o = p.getProperty(k);
      u.push(function () { if (o == null) p.deleteProperty(k); else p.setProperty(k, o); });
      if (v == null) p.deleteProperty(k); else p.setProperty(k, v);
    },
    undo: function () { while (u.length) u.pop()(); SpreadsheetApp.flush(); }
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
/* 「類別#步驟號」換號碼，多個用；分隔 */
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
  t = t.replace(/第\s*(\d+)\s*步|#\s?(\d+)(?!\d)/g, function (m) {                  // 第 k 個提到步驟號的地方（跟網頁同一個算法）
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
  if (req.do !== 'save' && req.do !== 'new') return { ok: false, err: 'bad_op' };
  if (stageInfo_()) return { ok: false, err: 'server', msg: '還有未儲存的任務變更，請先按【儲存】或捨棄，再改流程' };
  var tx = flTx_();
  try { return req.do === 'save' ? flSave_(req, who, tx) : flNew_(req, who, tx); }
  catch (e) {
    try { tx.undo(); } catch (e2) { console.error(e2); return { ok: false, err: 'server', msg: '沒有存成功，還原時也出錯，請先不要操作並檢查〈流程表〉：' + errMsg_(e) }; }
    return { ok: false, err: 'server', msg: '沒有存成功，資料已全部還原：' + errMsg_(e) };
  }
}
/* 覆蓋原範本。req = {cat, base:[目前的步驟], steps:[新的步驟，no＝原步驟號，新增的沒有 no], rule, apply:[專案], fixes:[說明文字], exec:{步驟號:[執行者,協作範圍]}} */
function flSave_(req, who, tx) {
  flCheck_(req.steps);
  var T = flTable_(), C = T.col, sh = T.sh, cat = String(req.cat || ''), rows = flRows_(T, cat, '步驟').sort(function (a, b) { return a.r - b.r; });
  if (!rows.length) return { ok: false, err: 'server', msg: '〈流程表〉找不到「' + cat + '」' };
  rows.forEach(function (x, i) { if (i && x.r !== rows[i - 1].r + 1) throw new Error('〈流程表〉「' + cat + '」的步驟沒有排在一起'); if (isNaN(x.no)) throw new Error('〈流程表〉有步驟沒有步驟號'); });
  var old = rows.slice().sort(function (a, b) { return a.no - b.no; }), byNo = {}; old.forEach(function (x) { byNo[numTxt9_(x.no)] = x; });
  var now = old.filter(function (x) { return !x.off; }).map(function (x) { return flBase_(T, x); });
  var key = function (a) { return JSON.stringify(a.map(function (o) { return [+o.no].concat(Object.keys(FL_F).map(function (k) { return flNorm_(o[k]); })); })); };
  if (key(now) !== key(req.base || [])) return { ok: false, err: 'server', msg: '這個流程剛剛被改過，請重新整理後再改' };

  /* 新的步驟號 */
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

  /* 讀好其他頁（寫入前先確認都讀得到） */
  var M = tbl9_('任務主表', ['專案', '子任務名稱', '循環步驟']); if (!M) throw new Error('找不到〈任務主表〉');
  var mc = M.col, main = [];
  for (var r = M.hr + 1; r < M.v.length; r++) {
    var v = M.v[r]; if (String(v[mc['類別']]).trim() !== cat || v[mc['循環步驟']] === '') continue;
    main.push({ r: r + 1, no: numTxt9_(v[mc['循環步驟']]), v: v });
  }
  var others = []; main.forEach(function (x) { var p = String(x.v[mc['專案']]).trim(); if (others.indexOf(p) < 0 && (req.apply || []).indexOf(p) < 0) others.push(p); });
  var fixes = {}; (req.fixes || []).forEach(function (f) { var k = f.src + '\u0001' + f.key + '\u0001' + f.field; (fixes[k] = fixes[k] || []).push(f); });
  var stat = { tasks: 0, mounts: 0, texts: 0, skipped: 0, creds: 0 }, changes = [];

  /* 說明文字（用舊號碼找列，要在搬動之前做） */
  Object.keys(fixes).forEach(function (k) {
    var a = k.split('\u0001'), D = L9_DEF[a[0]]; if (!D || ['sop', 'tpl', 'skill'].indexOf(a[0]) < 0) throw new Error('說明文字來源不對');
    var X = a[0] === 'sop' ? T : tbl9_(D.sheet), r = findRow9_(a[0], X, a[1]), c = X.col[k9_(a[2])]; if (r < 0 || c == null) throw new Error('找不到要改的說明文字');
    tx.set(X.sh, r + 1, c + 1, flFix_(tx, X, r + 1, c, fixes[k])); stat.texts += fixes[k].length;
  });

  /* 流程表：插入新列、搬到新位置、寫入內容 */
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

  /* 規則：步驟範圍跟著換；只有一條規則時可以改什麼時候開始 */
  var rules = flRows_(T, cat, '規則'), month = [];                                          // 規則列都在步驟列上面，列號沒有變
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

  /* 任務主表 */
  var apply = {}; (req.apply || []).forEach(function (p) { apply[p] = 1; });
  var mset = function (x, name, v) { tx.set(M.sh, x.r, mc[name] + 1, v); }, wrk = Object.keys(mc).filter(function (k) { return /^工作回報/.test(k); })[0];
  main.forEach(function (x) {
    var n = map[x.no]; if (n == null) return;
    if (String(n) !== x.no) { mset(x, '循環步驟', +n); stat.tasks++; }
    var m = /^(.*)\|(\d{4}-\d{2}-\d{2})·([\d.]+)$/.exec(String(x.v[mc['流程鍵']] || ''));
    if (m && month.indexOf(m[1]) >= 0 && map[m[3]] != null && String(map[m[3]]) !== m[3]) mset(x, '流程鍵', m[1] + '|' + m[2] + '·' + map[m[3]]);
    var g = byNo[x.no]; if (gone.indexOf(g) < 0 || !apply[String(x.v[mc['專案']]).trim()]) return;
    if (+x.v[mc['進度%']] || (wrk && String(x.v[mc[wrk]] || '').trim())) return;             // 動過的保留
    mset(x, '子任務名稱', '【略過】' + g.v[C['名稱']]); mset(x, '進度%', 100); mset(x, '完成日', flToday_()); mset(x, '開始日', ''); mset(x, '預計完成日', ''); stat.skipped++;
  });

  /* 範本庫、Skill庫的掛載步驟；操作紀錄的對象 */
  [L9.TPL, L9.SKILL].forEach(function (name) {
    var X = tbl9_(name); if (!X) return; var c = X.col['掛載步驟'];
    for (var r = X.hr + 1; r < X.v.length; r++) { var o = String(X.v[r][c]), n = flMount_(o, cat, map); if (n !== o) { tx.set(X.sh, r + 1, c + 1, n); stat.mounts++; } }
  });
  var L = tbl9_(L9.LOG), lt = L && L.col['類型'], lo = L && L.col['對象'];
  if (L) for (var r2 = L.hr + 1; r2 < L.v.length; r2++) if (String(L.v[r2][lt]) === 'SOP') { var o2 = String(L.v[r2][lo]), n2 = flMount_(o2, cat, map); if (n2 !== o2) tx.set(L.sh, r2 + 1, lo + 1, n2); }

  /* Agent 協作：還沒驗收完的任務包、標籤例外 */
  var A = tbl9_('Agent 協作', ['列別', 'ID']), catOf = {}; main.forEach(function (x) { catOf[x.r] = 1; });
  if (A) for (var r3 = A.hr + 1; r3 < A.v.length; r3++) {
    var a = A.v[r3], kind = String(a[A.col['列別']]);
    if (kind === '標籤') { var o3 = String(a[A.col['任務包ID']]), n3 = flMount_(o3, cat, map); if (n3 !== o3) tx.set(A.sh, r3 + 1, A.col['任務包ID'] + 1, n3); }
    if (kind !== '派工' || ['已驗收', '測試完成'].indexOf(String(a[A.col['狀態']])) >= 0) continue;
    var snap; try { snap = JSON.parse(a[A.col['子任務快照']]); } catch (e) { continue; }
    var hit = false; snap.forEach(function (t) { var n = map[numTxt9_(t.step)]; if (catOf[t.row] && n != null && String(n) !== numTxt9_(t.step)) { t.step = +n; hit = true; } });
    if (hit) tx.set(A.sh, r3 + 1, A.col['子任務快照'] + 1, JSON.stringify(snap));
  }

  /* 🔒 帳密的鍵 */
  var P = PropertiesService.getScriptProperties(), cr = [];
  Object.keys(map).forEach(function (n) { if (String(map[n]) === n) return; var k = credKey9_(cat + '#' + n), raw = P.getProperty(k); if (raw) cr.push([k, raw, cat + '#' + map[n]]); });
  cr.forEach(function (x) { tx.prop(x[0], null); });
  cr.forEach(function (x) { var o = JSON.parse(x[1]); o.k = x[2]; tx.prop(credKey9_(x[2]), JSON.stringify(o)); stat.creds++; });

  /* 核對：每筆子任務都還對到原本那一步 */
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
  logRows9_(who.name || ownerName_(), 'flow', cat, cat, changes, false);
  return { ok: true, cat: cat, stat: stat };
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
/* 另存新專案：複製成一份新的步驟表，原範本不動。req = {name, src, steps, rule, fixes, exec} */
function flNew_(req, who, tx) {
  flCheck_(req.steps);
  var T = flTable_(), C = T.col, sh = T.sh, name = String(req.name || '').replace(/\s+/g, ' ').trim();
  if (!name || name.length > 60 || /[#|；;\n]/.test(name)) throw new Error('專案名稱不能空白，也不能有 # | ；');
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
  /* 設定的類別清單 */
  var S = SpreadsheetApp.getActive().getSheetByName('設定'), sv = S.getDataRange().getValues(), ok = false;
  for (var i = 0; i < Math.min(15, sv.length) && !ok; i++) { var c = sv[i].map(k9_).indexOf('類別'); if (c < 0) continue; var q = i + 1; while (q < sv.length && String(sv[q][c]).trim()) q++; tx.set(S, q + 1, c + 1, name); ok = true; }
  if (!ok) throw new Error('〈設定〉找不到「類別」欄');
  /* 範本、Skill 也掛到新的這一份 */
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
/* 分工標籤。整個流程的這一步寫在〈流程表〉；只改這個專案的寫在〈Agent 協作〉（列別＝標籤）。
   req = {cat, no, ai, scope, proj（只改這個專案）, clear（拿掉這個專案的例外）} */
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
/* 上線前自我檢查：只能在試算表的副本上跑（檔名要有「副本」或「測試」）。真的搬一次步驟、停用、恢復，再換回來，最後逐格比對 */
function testFlow() {
  var ss = SpreadsheetApp.getActive(); if (!/副本|測試|copy/i.test(ss.getName())) throw new Error('這個檢查只能在副本上跑，正式檔沒有動');
  if (stageInfo_()) writePayload_('', '', '', 0);
  var who = { name: '測試', email: '' }, log = [], dump = function () {
    SpreadsheetApp.flush();
    return ['流程表', '任務主表', L9.TPL, L9.SKILL].map(function (n) { var g = ss.getSheetByName(n).getDataRange(), f = g.getFormulasR1C1(); return g.getDisplayValues().map(function (r, i) { return r.join('\u0001') + '\u0002' + f[i].join('\u0001'); }).join('\n').replace(/[\s\u0001\u0002]+$/, ''); });
  };
  var get = function (cat) { return flRows_(flTable_(), cat, '步驟').filter(function (x) { return !x.off; }).sort(function (a, b) { return a.no - b.no; }).map(function (x) { return flBase_(tbl9_(L9.STEPS), x); }); };
  var run = function (o, t) { var r = flow_(o, who); if (!r.ok) throw new Error(t + '：' + r.msg); log.push('✓ ' + t + (r.stat ? '（任務 ' + r.stat.tasks + ' 筆、掛載 ' + r.stat.mounts + ' 處）' : '')); };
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
  run({ do: 'new', name: '自我檢查用', src: '貼文發布', steps: get('貼文發布') }, '另存新專案');
  if (get('自我檢查用').length !== c.length) throw new Error('另存的步驟數不對');
  log.push('全部通過，可以上線'); console.log(log.join('\n')); return log.join('\n');
}
