/**
 * 住民服務計畫：Google Apps Script 網站後端
 * 資料存在這個專案綁定的 Google 試算表：
 *   「roster」工作表：住民名冊（管理員上傳 Excel 後寫入）
 *   「docs」工作表：表單資料，一列一份（<類別>/<住民代碼>）
 *
 * 權限設計：
 *  - 填表的人不用登入，先在名冊中選住民；若該住民有設定密碼，要輸入正確密碼。
 *    只能讀寫該住民的資料。名冊上沒有的新住民，填表端也可以自行新增（名冊標示「填表端新增」）。
 *  - 管理員 = 試算表的擁有者，以及你把試算表「共用」為編輯者的 Google 帳號。
 *    管理網址的部署設定為「以存取網頁應用程式的使用者身分執行」，
 *    所以程式用開啟者自己的權限讀寫試算表：沒被共用的人打不開資料。
 */
var KINDS = ['plans', 'weekly', 'behavior'];   // 允許的資料類別
var CHUNK = 45000;                             // 儲存格上限 50,000 字，JSON 分段存
var DOCS = 'docs';
var ROSTER = 'roster';
var RCOLS = ['rid', 'name', 'bedNo', 'residentNo', 'gender', 'birth', 'religion', 'language', 'pin', 'source'];
var RHEAD = ['住民代碼', '姓名', '床號', '住民編號', '性別', '出生日期', '宗教', '主要語言', '密碼', '來源'];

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
function setRoster(rows, keepAdded) {
  if (!isAdmin_()) throw new Error('forbidden');
  if (!Array.isArray(rows) || rows.length > 2000) throw new Error('bad_body');
  var old = readRoster_();
  var used = {};
  var out = rows.map(function (r) {
    var o = {};
    RCOLS.forEach(function (k) { o[k] = String(r[k] == null ? '' : r[k]).trim().slice(0, 100); });
    o.source = '';
    if (!o.name) return null;
    var match = old.filter(function (x) {
      return !used[x.rid] && ((o.residentNo && x.residentNo === o.residentNo) || (x.name === o.name && x.bedNo === o.bedNo));
    })[0];
    o.rid = match ? match.rid : 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 15);
    used[o.rid] = true;
    return o;
  }).filter(function (o) { return o; });
  // 填表端新增、但這份 Excel 裡沒有的住民：預設保留，資料才不會斷掉
  if (keepAdded !== false) old.forEach(function (x) { if (x.source && !used[x.rid]) out.push(x); });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = rosterSheet_();
    sh.getRange(1, 1, 1, RHEAD.length).setValues([RHEAD]);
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

/** 公開：填表端新增一位名冊上沒有的住民。重複（同住民編號，或同姓名＋床號）會被擋下。 */
function addResident(r) {
  r = r || {};
  var o = {};
  RCOLS.forEach(function (k) { o[k] = String(r[k] == null ? '' : r[k]).trim().slice(0, 100); });
  if (!o.name) throw new Error('bad_body');
  if (o.pin && !/^[0-9A-Za-z]{4,12}$/.test(o.pin)) throw new Error('bad_pin');
  var cache = CacheService.getScriptCache();
  var n = Number(cache.get('add_count') || 0);
  if (!isAdmin_() && n >= 30) throw new Error('too_many');   // 一小時最多新增 30 位，防止亂填
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var dup = readRoster_().filter(function (x) {
      return (o.residentNo && x.residentNo === o.residentNo) || (x.name === o.name && x.bedNo === o.bedNo);
    })[0];
    if (dup) throw new Error('exists');
    o.rid = 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 15);
    o.source = '填表端新增 ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    var sh = rosterSheet_();
    sh.getRange(1, 1, 1, RHEAD.length).setValues([RHEAD]);
    var row = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(row, 1, 1, RCOLS.length).setNumberFormat('@')
      .setValues([RCOLS.map(function (k) { return o[k]; })]);
  } finally {
    lock.releaseLock();
  }
  cache.put('add_count', String(n + 1), 3600);
  return { rid: o.rid, name: o.name, bedNo: o.bedNo, needPin: !!o.pin };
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
  try { rebuildStats_(); } catch (e) { console.warn('統計更新失敗：' + e); }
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

// ---------- 試算表裡的「統計」工作表 ----------
// 每次有人存檔後自動重算；也可以從試算表上方選單「住民服務 → 更新統計」手動更新。
var STATS = '統計';
var STAT_PICK = [
  ['s4.dementia', '四、失智程度（SPMSQ）'], ['s4.conscious', '四、意識狀態'], ['s5.mobAid', '五、使用輔具'],
  ['s5.transfer', '五、移位輔助'], ['s6.form', '六、飲食型態'], ['s6.intake', '六、進食量'], ['s7.diaper', '七、尿布使用'],
  ['s8.risk', '八、壓瘡風險'], ['s10.rail', '十、床欄／保護'], ['s12.abnormal', '十二、異常行為'],
  ['s13.special', '十三、特殊事項'], ['s14.cats', '十四、啟用之特殊護理計畫類別']];
var STAT_NUM = [['s1.barthel', '巴氏量表（分）'], ['s4.spmsq', 'SPMSQ 錯題數（題）'], ['s8.braden', 'Braden Scale（分）'],
  ['s12.bsrs', 'BSRS-5（分）'], ['s12.gds', 'GDS-15（分）'], ['s6.water', '一日平均飲水量（C.C.）']];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('住民服務').addItem('更新統計', 'refreshStats').addToUi();
}
function refreshStats() { rebuildStats_(); }

function allForms_() {
  var sh = docs_();
  var last = sh.getLastRow();
  if (last < 2) return { plans: [], weekly: 0, behavior: 0 };
  var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  var plans = [], weekly = 0, behavior = 0;
  vals.forEach(function (r) {
    var obj; try { obj = JSON.parse(r.slice(4).join('') || '{}'); } catch (e) { return; }
    if (r[1] === 'plans') { var f = obj.forms || {}; Object.keys(f).forEach(function (k) { plans.push(f[k]); }); }
    if (r[1] === 'weekly') weekly += Object.keys(obj.entries || {}).length;
    if (r[1] === 'behavior') behavior += Object.keys(obj.entries || {}).length;
  });
  return { plans: plans, weekly: weekly, behavior: behavior };
}

function daysTo_(s) {
  if (!s) return null;
  var p = String(s).split('-'); if (p.length !== 3) return null;
  var t = new Date(); t.setHours(0, 0, 0, 0);
  return Math.round((new Date(+p[0], +p[1] - 1, +p[2]) - t) / 864e5);
}
function age_(b) {
  if (!b) return '';
  var p = String(b).split('-'); if (p.length !== 3) return '';
  var t = new Date(), a = t.getFullYear() - p[0];
  if (t.getMonth() + 1 < +p[1] || (t.getMonth() + 1 === +p[1] && t.getDate() < +p[2])) a--;
  return a >= 0 ? a : '';
}
function avg_(a) { return a.length ? Math.round(a.reduce(function (x, y) { return x + y; }, 0) / a.length * 10) / 10 : ''; }

function rebuildStats_() {
  var d = allForms_(), rows = d.plans;
  var out = [];
  var push = function (a, b, c) { out.push([a == null ? '' : a, b == null ? '' : b, c == null ? '' : c]); };
  var tz = Session.getScriptTimeZone ? Session.getScriptTimeZone() : 'Asia/Taipei';
  push('住民服務計畫統計', '', '');
  push('更新時間', Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'), '');
  push('', '', '');
  push('項目', '數量', '');
  var res = {}; rows.forEach(function (x) { var r = x.resident || {}; res[(r.name || '') + '|' + (r.bedNo || '')] = 1; });
  var due = 0, over = 0, sub = 0;
  rows.forEach(function (x) { var n = daysTo_((x.header || {}).nextReview); if (n != null && n < 0) over++; else if (n != null && n <= 30) due++; if (x.status === 'submitted') sub++; });
  push('住民人數（名冊）', readRoster_().length); push('已有服務計畫的住民', Object.keys(res).length); push('服務計畫份數', rows.length); push('已送出', sub); push('草稿', rows.length - sub);
  push('30 天內需評值', due); push('評值已逾期', over);
  push('平均年齡（歲）', avg_(rows.map(function (x) { return age_((x.resident || {}).birth); }).filter(function (a) { return a !== ''; })));
  push('表A 每週檢核筆數', d.weekly); push('表B 情緒行為紀錄筆數', d.behavior);
  var dist = function (title, get) {
    var c = {}; rows.forEach(function (x) { var v = get(x); (Array.isArray(v) ? (v.length ? v : ['未填']) : [v || '未填']).forEach(function (o) { c[o] = (c[o] || 0) + 1; }); });
    push('', '', ''); push(title, '份數', '');
    Object.keys(c).sort(function (a, b) { return a === '未填' ? 1 : b === '未填' ? -1 : c[b] - c[a]; }).forEach(function (k) { push('　' + k, c[k]); });
  };
  dist('計畫類別', function (x) { return (x.header || {}).planType; });
  STAT_PICK.forEach(function (p) { dist(p[1], function (x) { return (x.data || {})[p[0]]; }); });
  push('', '', ''); push('數值項目平均（有填者）', '平均', '有填份數');
  STAT_NUM.forEach(function (p) {
    var v = rows.map(function (x) { return (x.data || {})[p[0]]; }).filter(function (v) { return v !== '' && v != null && !isNaN(+v); }).map(Number);
    push(p[1], avg_(v), v.length);
  });
  // 評值到期清單
  push('', '', ''); 
  var list = rows.map(function (x) { var r = x.resident || {}, h = x.header || {}; return [r.bedNo || '', r.name || '', h.nextReview || '', daysTo_(h.nextReview), x.status === 'submitted' ? '已送出' : '草稿']; })
    .sort(function (a, b) { return (a[3] == null ? 1e9 : a[3]) - (b[3] == null ? 1e9 : b[3]); });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(STATS) || ss.insertSheet(STATS, 0);
  sh.clear();
  sh.getRange(1, 1, out.length, 1).setNumberFormat('@');   // 避免「3/4」被當成日期
  sh.getRange(1, 1, out.length, 3).setValues(out);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  var start = out.length + 1;
  sh.getRange(start, 1, 1, 6).setValues([['評值到期清單（依剩餘天數排序）', '', '', '', '', '']]).setFontWeight('bold');
  sh.getRange(start + 1, 1, 1, 6).setValues([['床號', '姓名', '下次評值日期', '剩餘天數', '狀態', '']]).setFontWeight('bold');
  if (list.length) {
    sh.getRange(start + 2, 1, list.length, 3).setNumberFormat('@');
    sh.getRange(start + 2, 1, list.length, 6).setValues(list.map(function (r) { return [r[0], r[1], r[2], r[3] == null ? '' : r[3], r[4], r[3] != null && r[3] < 0 ? '已逾期' : r[3] != null && r[3] <= 30 ? '即將到期' : '']; }));
  }
  out.forEach(function (r, i) { if (r[1] === '份數' || r[1] === '數量' || r[1] === '平均') sh.getRange(i + 1, 1, 1, 3).setFontWeight('bold'); });
  sh.setColumnWidth(1, 260);
}
