/**
 * 法師報到系統 — Google Apps Script 後端
 *
 * 用法：
 *   1. 把這個檔案整個貼進 Apps Script 專案。兩種專案都可以：
 *        - 從 Google Sheet 的「擴充功能 → Apps Script」開的（綁在那份試算表上）
 *        - 直接在 script.google.com 開的獨立專案（setup 會自動建一份新的試算表）
 *   2. 執行一次 setup()（會建立工作表與密碼；執行記錄裡會印出試算表網址）。
 *   3. 「部署 → 新增部署作業 → 網頁應用程式」：執行身分＝我，存取權＝所有人。
 *   4. 把部署網址貼到前端（GitHub Pages）的設定裡。
 *
 * 工作表：
 *   法師名單：ID | 法名 | 固定課程（整張表都是選填。沒有名單也能報到：掃到什麼代碼就記什麼代碼＋時間）
 *   課程    ：課程名稱 | 建立時間
 *   報到記錄：時間 | 日期 | 課程 | ID | 法名 | 類別 | 週（週一日期）| 裝置
 *   每週統計：每位法師每週報到次數（公式自動更新）
 *   場次統計：每個日期×課程的報到人數（公式自動更新）
 *   設定    ：密碼
 */

/** 程式版本。前端和外部測試用它確認部署的是不是最新版（不需要密碼就能查）。 */
var VERSION = '2026-12-10c';

var TAB = {
  roster: '法師名單',
  courses: '課程',
  log: '報到記錄',
  weekly: '每週統計',
  sessions: '場次統計',
  conf: '設定'
};

var LOG_HEADERS = ['時間', '日期', '課程', 'ID', '法名', '類別', '週（週一日期）', '裝置'];

/* ---------- 選單與初始化 ---------- */

/** 取得資料用的試算表：綁定的那一份；獨立專案則用 setup 時記下來的那一份。 */
function getSS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : null;
}

function setup() {
  var ss = getSS_();
  if (!ss) {
    ss = SpreadsheetApp.create('法師報到系統');
    PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  }

  var roster = ensureSheet_(ss, TAB.roster, ['ID', '法名', '固定課程（選填，多門課用 ; 分隔）']);
  roster.getRange('A:A').setNumberFormat('@'); // ID 當文字，保留開頭的 0

  ensureSheet_(ss, TAB.courses, ['課程名稱', '建立時間']);

  var log = ensureSheet_(ss, TAB.log, LOG_HEADERS);
  log.getRange('B:B').setNumberFormat('@');
  log.getRange('D:D').setNumberFormat('@');
  log.getRange('G:G').setNumberFormat('@');
  log.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  var conf = ensureSheet_(ss, TAB.conf, null);
  conf.getRange('B:B').setNumberFormat('@');
  if (!String(conf.getRange(1, 1).getValue())) conf.getRange(1, 1).setValue('密碼');
  if (!String(conf.getRange(1, 2).getValue())) {
    conf.getRange(1, 2).setValue(String(Math.floor(100000 + Math.random() * 900000)));
  }
  conf.getRange(1, 3).setValue('← 報到畫面第一次開啟時要輸入；可以自己改');

  var weekly = ensureSheet_(ss, TAB.weekly, null);
  weekly.getRange(1, 1).setFormula(
    "=IFERROR(QUERY('" + TAB.log + "'!A2:G, \"select D, E, count(B) where D is not null " +
    "group by D, E pivot G label D 'ID', E '法名'\", 0), \"尚無報到記錄\")");

  var sessions = ensureSheet_(ss, TAB.sessions, null);
  sessions.getRange(1, 1).setFormula(
    "=IFERROR(QUERY('" + TAB.log + "'!A2:G, \"select B, C, count(D) where D is not null " +
    "group by B, C order by B desc label B '日期', C '課程', count(D) '報到人數'\", 0), \"尚無報到記錄\")");

  console.log('試算表：' + ss.getUrl());
  console.log('密碼在「設定」分頁的 B1：' + conf.getRange(1, 2).getValue());
}

/** 試算表選單（只有綁在試算表上的專案才有；獨立專案沒有選單，直接忽略）。 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('報到系統')
      .addItem('初始化 / 修復工作表', 'setup')
      .addToUi();
  } catch (e) {}
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (headers && sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------- 網頁入口 ---------- */

function doGet(e) {
  return respond_(handle_((e && e.parameter) || {}));
}

function doPost(e) {
  var p = {};
  try {
    p = JSON.parse(e.postData.contents);
  } catch (err) {
    return respond_({ ok: false, error: 'bad_request' });
  }
  return respond_(handle_(p));
}

function respond_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function handle_(p) {
  try {
    if (String(p.action || '') === 'version') return { ok: true, version: VERSION };
    var ss = getSS_();
    if (!ss) return { ok: false, error: 'not_setup', message: '請先在 Apps Script 執行一次 setup()' };
    if (!checkKey_(ss, p.key)) return { ok: false, error: 'unauthorized' };
    switch (String(p.action || '')) {
      case 'init': return init_(ss);
      case 'status': return status_(ss, p);
      case 'checkin': return withLock_(function () { return checkin_(ss, p); });
      case 'undo': return withLock_(function () { return undo_(ss, p); });
      case 'addCourse': return withLock_(function () { return addCourse_(ss, p); });
      default: return { ok: false, error: 'unknown_action' };
    }
  } catch (err) {
    return { ok: false, error: 'server_error', message: String(err && err.message || err) };
  }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function checkKey_(ss, key) {
  var sh = ss.getSheetByName(TAB.conf);
  if (!sh) return false;
  var pin = String(sh.getRange(1, 2).getValue()).trim();
  return pin !== '' && String(key == null ? '' : key).trim() === pin;
}

/* ---------- 讀資料 ---------- */

function idKey_(v) {
  var s = String(v == null ? '' : v).trim();
  if (/^\d+$/.test(s)) return s.replace(/^0+(?=\d)/, '');
  return s.toUpperCase();
}

function splitCourses_(v) {
  return String(v == null ? '' : v).split(/[;；\n]/)
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s; });
}

function readRows_(sh, width) {
  var last = sh ? sh.getLastRow() : 0;
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, width).getValues();
}

function getRoster_(ss) {
  var out = [];
  var seen = {};
  readRows_(ss.getSheetByName(TAB.roster), 3).forEach(function (r) {
    var id = String(r[0] == null ? '' : r[0]).trim();
    if (!id || seen[idKey_(id)]) return;
    seen[idKey_(id)] = true;
    out.push({ id: id, name: String(r[1] == null ? '' : r[1]).trim(), courses: splitCourses_(r[2]) });
  });
  return out;
}

function getCourses_(ss, roster) {
  var out = [];
  var seen = {};
  function add(n) {
    n = String(n == null ? '' : n).trim();
    if (n && !seen[n]) { seen[n] = true; out.push(n); }
  }
  readRows_(ss.getSheetByName(TAB.courses), 1).forEach(function (r) { add(r[0]); });
  (roster || getRoster_(ss)).forEach(function (m) { m.courses.forEach(add); });
  return out;
}

function tz_(ss) {
  return ss.getSpreadsheetTimeZone();
}

function dateStr_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function timeStr_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'HH:mm');
  return String(v == null ? '' : v);
}

/** 該日期所在那一週的週一（yyyy-MM-dd）。週一到週日算同一週，所以週六、週日的課會算在同一週。 */
function weekStart_(dateStr) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
  var d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  var back = (d.getUTCDay() + 6) % 7;
  d.setUTCDate(d.getUTCDate() - back);
  return d.toISOString().slice(0, 10);
}

function validSession_(p) {
  var course = String(p.course == null ? '' : p.course).trim();
  var date = String(p.date == null ? '' : p.date).trim();
  if (!course || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return null;
  return { course: course, date: date };
}

/* ---------- 動作 ---------- */

function init_(ss) {
  var roster = getRoster_(ss);
  return { ok: true, version: VERSION, roster: roster, courses: getCourses_(ss, roster) };
}

function sessionRows_(ss, s) {
  var tz = tz_(ss);
  var out = [];
  readRows_(ss.getSheetByName(TAB.log), 8).forEach(function (r, i) {
    if (dateStr_(r[1], tz) !== s.date || String(r[2]).trim() !== s.course) return;
    out.push({
      row: i + 2,
      id: String(r[3]).trim(),
      name: String(r[4]),
      time: timeStr_(r[0], tz),
      type: String(r[5])
    });
  });
  return out;
}

function status_(ss, p) {
  var s = validSession_(p);
  if (!s) return { ok: false, error: 'bad_session' };
  var checked = sessionRows_(ss, s).map(function (c) {
    return { id: c.id, name: c.name, time: c.time, type: c.type };
  });
  return { ok: true, course: s.course, date: s.date, checked: checked };
}

function checkin_(ss, p) {
  var s = validSession_(p);
  if (!s) return { ok: false, error: 'bad_session' };

  var key = idKey_(p.id);
  var roster = getRoster_(ss);
  var member = null;
  for (var i = 0; i < roster.length; i++) {
    if (idKey_(roster[i].id) === key) { member = roster[i]; break; }
  }
  if (!member) {
    // 不在名單（或根本沒有名單）也照樣報到：直接記下掃到的代碼。只擋掉明顯不是代碼的內容（例如網址）。
    var raw = String(p.id == null ? '' : p.id).trim();
    if (!/^[A-Za-z0-9._-]{1,40}$/.test(raw)) return { ok: true, status: 'invalid', id: raw.slice(0, 60) };
    member = { id: raw, name: '', courses: [], outside: roster.length > 0 };
  }

  var rows = sessionRows_(ss, s);
  for (var j = 0; j < rows.length; j++) {
    if (idKey_(rows[j].id) === key) {
      return { ok: true, status: 'duplicate', id: member.id, name: member.name, time: rows[j].time };
    }
  }

  // 類別：這門課有固定名單時，固定名單內＝固定、其他＝臨時；有名單但代碼不在名單裡＝名單外；其餘留空
  var hasFixed = roster.some(function (m) { return m.courses.indexOf(s.course) >= 0; });
  var type = member.outside ? '名單外' : (!hasFixed ? '' : (member.courses.indexOf(s.course) >= 0 ? '固定' : '臨時'));

  ensureCourse_(ss, s.course, roster);

  var now = new Date();
  ss.getSheetByName(TAB.log).appendRow([
    now, s.date, s.course, member.id, member.name, type, weekStart_(s.date),
    String(p.device == null ? '' : p.device).slice(0, 40)
  ]);
  return { ok: true, status: 'ok', id: member.id, name: member.name, time: timeStr_(now, tz_(ss)), type: type };
}

function undo_(ss, p) {
  var s = validSession_(p);
  if (!s) return { ok: false, error: 'bad_session' };
  var key = idKey_(p.id);
  var rows = sessionRows_(ss, s);
  for (var i = rows.length - 1; i >= 0; i--) {
    if (idKey_(rows[i].id) === key) {
      ss.getSheetByName(TAB.log).deleteRow(rows[i].row);
      return { ok: true, status: 'removed' };
    }
  }
  return { ok: true, status: 'not_found' };
}

function ensureCourse_(ss, name, roster) {
  if (getCourses_(ss, roster).indexOf(name) >= 0) return false;
  ss.getSheetByName(TAB.courses).appendRow([name, new Date()]);
  return true;
}

function addCourse_(ss, p) {
  var name = String(p.name == null ? '' : p.name).trim();
  if (!name) return { ok: false, error: 'bad_name' };
  if (name.length > 60) return { ok: false, error: 'name_too_long' };
  ensureCourse_(ss, name);
  return { ok: true, courses: getCourses_(ss) };
}
