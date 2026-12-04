/**
 * 住民服務計畫：Google Apps Script 網站後端
 * 資料存在這個專案綁定的 Google 試算表「docs」工作表。
 *
 * 權限設計：
 *  - 填表的人不用登入。每個瀏覽器第一次開啟時產生一組隨機金鑰（token），
 *    只能讀寫自己那份 <類別>/<token> 資料。
 *  - 管理員 = 這個指令碼的擁有者，用「只有我自己」的部署網址登入 Google 後開啟。
 *    只有管理員能讀取全部資料。
 */
var KINDS = ['plans', 'weekly', 'behavior'];   // 允許的資料類別
var CHUNK = 45000;                             // 試算表儲存格上限 50,000 字，JSON 分段存
var SHEET = 'docs';

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('住民服務計畫')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function isAdmin_() {
  var active = Session.getActiveUser().getEmail();
  var owner = Session.getEffectiveUser().getEmail();
  return !!active && active === owner;
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['path', 'kind', 'id', 'updatedAt', 'json']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function checkPath_(path) {
  var parts = String(path || '').split('/');
  if (parts.length !== 2 || KINDS.indexOf(parts[0]) < 0 || !/^[A-Za-z0-9_-]{8,80}$/.test(parts[1])) {
    throw new Error('bad_path');
  }
  return parts;
}

// 非管理員只能動自己的 token
function checkOwn_(parts, token) {
  if (isAdmin_()) return;
  if (!token || parts[1] !== token || parts[1].length < 20) throw new Error('forbidden');
}

function findRow_(sh, path) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var paths = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < paths.length; i++) if (paths[i][0] === path) return i + 2;
  return -1;
}

function readRow_(sh, row) {
  var width = sh.getLastColumn();
  var vals = sh.getRange(row, 1, 1, width).getValues()[0];
  return { path: vals[0], id: vals[2], json: vals.slice(4).join('') };
}

/** 讀取一份資料。回傳 JSON 字串或 null。 */
function getDoc(path, token) {
  var parts = checkPath_(path);
  checkOwn_(parts, token);
  var sh = sheet_();
  var row = findRow_(sh, path);
  return row < 0 ? null : readRow_(sh, row).json || null;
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
    var sh = sheet_();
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
  var sh = sheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  return vals.filter(function (r) { return r[1] === kind; })
    .map(function (r) { return { id: String(r[2]), json: r.slice(4).join('') }; });
}

/** 目前開啟的人是不是管理員。 */
function whoami() {
  return { admin: isAdmin_() };
}
