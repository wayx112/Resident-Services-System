/**
 * 住民服務計畫：Google Apps Script 網站後端
 * 資料存在這個專案綁定的 Google 試算表：
 *   「roster」工作表：住民名冊（管理員上傳 Excel 後寫入）
 *   「docs」工作表：表單資料，一列一份（<類別>/<住民代碼>）
 *
 * 權限設計：
 *  - 填表的人不用登入，先在名冊中選住民；若該住民有設定密碼，要輸入正確密碼。
 *    只能讀寫該住民的資料。
 *  - 管理員 = 試算表的擁有者，以及你把試算表「共用」為編輯者的 Google 帳號。
 *    管理網址的部署設定為「以存取網頁應用程式的使用者身分執行」，
 *    所以程式用開啟者自己的權限讀寫試算表：沒被共用的人打不開資料。
 */
var KINDS = ['plans', 'weekly', 'behavior'];   // 允許的資料類別
var CHUNK = 45000;                             // 儲存格上限 50,000 字，JSON 分段存
var DOCS = 'docs';
var ROSTER = 'roster';
var RCOLS = ['rid', 'name', 'bedNo', 'residentNo', 'gender', 'birth', 'religion', 'language', 'pin'];
var RHEAD = ['住民代碼', '姓名', '床號', '住民編號', '性別', '出生日期', '宗教', '主要語言', '密碼'];

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('住民服務計畫')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

// 執行身分＝開啟者本人時（管理網址），active 與 effective 相同；
// 在填表網址（以擁有者身分執行），只有擁有者本人才會相同。
function isAdmin_() {
  var active = Session.getActiveUser().getEmail();
  var effective = Session.getEffectiveUser().getEmail();
  return !!active && active === effective;
}

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
  }
  return sh;
}
function docs_() { return sheet_(DOCS, ['path', 'kind', 'id', 'updatedAt', 'json']); }
function rosterSheet_() { return sheet_(ROSTER, RHEAD); }

// ---------- 名冊 ----------
function readRoster_() {
  var sh = rosterSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, RCOLS.length).getValues().map(function (r) {
    var o = {};
    RCOLS.forEach(function (k, i) { o[k] = String(r[i] == null ? '' : r[i]).trim(); });
    return o;
  }).filter(function (o) { return o.rid && o.name; });
}

function findResident_(rid) {
  var list = readRoster_();
  for (var i = 0; i < list.length; i++) if (list[i].rid === rid) return list[i];
  return null;
}

/** 公開：給填表頁選名字用，只回傳代碼、姓名、床號、是否需要密碼。 */
function getRosterPublic() {
  return readRoster_().map(function (r) {
    return { rid: r.rid, name: r.name, bedNo: r.bedNo, needPin: !!r.pin };
  });
}

/** 管理員：完整名冊（含密碼）。 */
function getRoster() {
  if (!isAdmin_()) throw new Error('forbidden');
  return readRoster_();
}

/** 管理員：整份取代名冊。沿用既有住民的代碼（以住民編號，或姓名＋床號比對），資料才接得上。 */
function setRoster(rows) {
  if (!isAdmin_()) throw new Error('forbidden');
  if (!Array.isArray(rows) || rows.length > 2000) throw new Error('bad_body');
  var old = readRoster_();
  var used = {};
  var out = rows.map(function (r) {
    var o = {};
    RCOLS.forEach(function (k) { o[k] = String(r[k] == null ? '' : r[k]).trim().slice(0, 100); });
    if (!o.name) return null;
    var match = old.filter(function (x) {
      return !used[x.rid] && ((o.residentNo && x.residentNo === o.residentNo) || (x.name === o.name && x.bedNo === o.bedNo));
    })[0];
    o.rid = match ? match.rid : 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 15);
    used[o.rid] = true;
    return o;
  }).filter(function (o) { return o; });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = rosterSheet_();
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, RCOLS.length).clearContent();
    if (out.length) {
      sh.getRange(2, 1, out.length, RCOLS.length).setNumberFormat('@')
        .setValues(out.map(function (o) { return RCOLS.map(function (k) { return o[k]; }); }));
    }
  } finally {
    lock.releaseLock();
  }
  return out;
}

// ---------- 身分檢查 ----------
// token 格式：「住民代碼~密碼」（沒設密碼的住民，密碼留空）
function checkPin_(rid, pin) {
  var cache = CacheService.getScriptCache();
  var key = 'fail_' + rid;
  var fails = Number(cache.get(key) || 0);
  if (fails >= 10) throw new Error('locked');      // 10 分鐘內錯 10 次就暫停
  var r = findResident_(rid);
  if (!r) throw new Error('forbidden');
  if (r.pin && String(pin) !== r.pin) {
    cache.put(key, String(fails + 1), 600);
    throw new Error('wrong_pin');
  }
  return r;
}

function checkOwn_(parts, token) {
  if (isAdmin_()) return;
  var t = String(token || '').split('~');
  if (t[0] !== parts[1]) throw new Error('forbidden');
  checkPin_(t[0], t[1] || '');
}

/** 填表頁選好住民後呼叫：確認密碼並回傳該住民基本資料（帶入表單）。 */
function openResident(token) {
  var t = String(token || '').split('~');
  var r = isAdmin_() ? findResident_(t[0]) : checkPin_(t[0], t[1] || '');
  if (!r) throw new Error('forbidden');
  return { rid: r.rid, name: r.name, bedNo: r.bedNo, residentNo: r.residentNo, gender: r.gender,
           birth: r.birth, religion: r.religion, language: r.language };
}

// ---------- 表單資料 ----------
function checkPath_(path) {
  var parts = String(path || '').split('/');
  if (parts.length !== 2 || KINDS.indexOf(parts[0]) < 0 || !/^[A-Za-z0-9_-]{4,80}$/.test(parts[1])) {
    throw new Error('bad_path');
  }
  return parts;
}

function findRow_(sh, path) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var paths = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < paths.length; i++) if (paths[i][0] === path) return i + 2;
  return -1;
}

/** 讀取一份資料。回傳 JSON 字串或 null。 */
function getDoc(path, token) {
  var parts = checkPath_(path);
  checkOwn_(parts, token);
  var sh = docs_();
  var row = findRow_(sh, path);
  if (row < 0) return null;
  return sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0].slice(4).join('') || null;
}

/** 寫入（整份取代）一份資料。 */
function setDoc(path, token, json) {
  var parts = checkPath_(path);
  checkOwn_(parts, token);
  if (typeof json !== 'string' || json.length > 2000000) throw new Error('bad_body');
  JSON.parse(json); // 確認是合法 JSON
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = docs_();
    var chunks = [];
    for (var i = 0; i < json.length; i += CHUNK) chunks.push(json.slice(i, i + CHUNK));
    var row = findRow_(sh, path);
    if (row < 0) row = sh.getLastRow() + 1;
    var old = sh.getLastColumn();
    var values = [path, parts[0], parts[1], new Date().toISOString()].concat(chunks);
    while (values.length < old) values.push('');
    sh.getRange(row, 1, 1, values.length).setNumberFormat('@').setValues([values]);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/** 管理員：讀取某類別的全部資料。回傳 [{id, json}]。 */
function listKind(kind) {
  if (!isAdmin_()) throw new Error('forbidden');
  if (KINDS.indexOf(kind) < 0) throw new Error('bad_kind');
  var sh = docs_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  return vals.filter(function (r) { return r[1] === kind; })
    .map(function (r) { return { id: String(r[2]), json: r.slice(4).join('') }; });
}

/** 目前開啟的人是不是管理員。 */
function whoami() {
  if (!isAdmin_()) return { admin: false };
  try {
    docs_();                       // 確認這個帳號真的打得開試算表
    return { admin: true };
  } catch (e) {
    return { admin: false, noAccess: true, email: Session.getActiveUser().getEmail() };
  }
}
