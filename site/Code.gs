/**
 * 住民服務計畫：Google Apps Script 網站後端
 * 資料存在這個專案綁定的 Google 試算表：
 *   「roster」工作表：住民名冊（管理員上傳 Excel 後寫入）
 *   「docs」工作表：表單資料，一列一份（<類別>/<住民代碼>）
 *   「住民基本資料」工作表：第一列是欄位名稱（沿用凱琳系統的欄位名，例如 個案姓名、入家編號、身高、過敏資料），
 *     一列一位住民。上傳凱琳匯出檔或其他程式寫入都可以；填表時依住民編號（或姓名）找到那一列，預填表單。
 *
 * 權限設計：
 *  - 每個人都要用「帳號」工作表裡的帳號密碼登入（密碼只存雜湊）。職位決定看得到哪些區段：
 *    護理師＝護理區段＋第二部＋季評值＋表A；社工＝基本資訊、家屬、心靈、情緒、備註＋表B（看得到家屬資料）；
 *    管理員（主任／總監）＝全部，含管理首頁與匯出。伺服器端過濾，網頁看不到的資料根本不會傳出去。
 *  - 管理員 = 試算表的擁有者，以及你把試算表「共用」為編輯者的 Google 帳號。
 *    管理網址的部署設定為「以存取網頁應用程式的使用者身分執行」，
 *    所以程式用開啟者自己的權限讀寫試算表：沒被共用的人打不開資料。
 */
var KINDS = ['plans', 'weekly', 'behavior'];   // 允許的資料類別
var CHUNK = 45000;                             // 儲存格上限 50,000 字，JSON 分段存
var DOCS = 'docs';
var ROSTER = 'roster';
var BASIC = '住民基本資料';
// 不需要、也不該出現在表單的欄位：就算試算表裡有，也不會傳到填表頁
var BASIC_DENY = /身分證|地址|月費|保證金|補助金額|補助公文|照片|家系圖|生態圖|貴重物品|簽約人生日/;
var RCOLS = ['rid', 'name', 'bedNo', 'residentNo', 'gender', 'birth', 'religion', 'language', 'source'];
var RHEAD = ['住民代碼', '姓名', '床號', '住民編號', '性別', '出生日期', '宗教', '主要語言', '來源'];

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('住民服務計畫')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

// 執行身分＝開啟者本人時（管理網址），active 與 effective 相同；
// 在填表網址（以擁有者身分執行），只有擁有者本人才會相同。
var ADMIN_MEMO_ = null;
function isAdmin_() { return googleAdmin_() || !!(SESSION_ && SESSION_.role === 'admin'); }
function googleAdmin_() {
  if (ADMIN_MEMO_ != null) return ADMIN_MEMO_;
  var active = Session.getActiveUser().getEmail();
  var effective = Session.getEffectiveUser().getEmail();
  return (ADMIN_MEMO_ = !!active && active === effective);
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
function rosterSheet_() {
  var sh = sheet_(ROSTER, RHEAD);
  // 舊版名冊有「密碼」欄，已不使用：整欄刪掉，其他欄位才對得上
  var w = sh.getLastColumn();
  if (w > 0) {
    var head = sh.getRange(1, 1, 1, w).getValues()[0].map(String);
    var i = head.indexOf('密碼');
    if (i >= 0) sh.deleteColumn(i + 1);
  }
  return sh;
}

// ---------- 讀取快取：試算表內容放進 CacheService，有人存檔或手動改試算表時換版本號，舊快取自然失效 ----------
var MEMO_ = {};            // 同一次呼叫內：同一份資料只讀一次
var PROPS_MEMO_ = null;
function prop_(k) {
  if (!PROPS_MEMO_) { try { PROPS_MEMO_ = props_().getProperties(); } catch (e) { PROPS_MEMO_ = {}; } }
  return PROPS_MEMO_[k] || '';
}
function cached_(key, fn) {
  if (key in MEMO_) return MEMO_[key];
  var c = null, k = 'v' + (prop_('lastChange') || '0') + '_' + key;
  try { c = CacheService.getScriptCache(); } catch (e) {}
  if (c) {
    try {
      var n = Number(c.get(k) || 0);
      if (n) {
        var ks = [];
        for (var i = 0; i < n; i++) ks.push(k + '_' + i);
        var m = c.getAll(ks), str = '';
        for (var j = 0; j < n && str != null; j++) str = m[ks[j]] == null ? null : str + m[ks[j]];
        if (str != null) return (MEMO_[key] = JSON.parse(str));
      }
    } catch (e) {}
  }
  var v = fn();
  MEMO_[key] = v;
  if (c) {
    try {
      var s = JSON.stringify(v), o = {}, cnt = 0;
      if (s.length < 3000000) {                         // 每塊 3 萬字（中文 3 bytes，不超過 100KB 上限）
        for (var p = 0; p < s.length; p += 30000) o[k + '_' + (cnt++)] = s.slice(p, p + 30000);
        c.putAll(o, 3600);
        c.put(k, String(cnt), 3600);
      }
    } catch (e) {}
  }
  return v;
}
/** 試算表被人手動修改（員工、名冊、基本資料…）時也換版本號，網站下次讀到的是新資料。 */
function onEdit(e) {
  try { if (e && e.range && e.range.getSheet().getName() === STAFF) hashPlain_(); } catch (err) {}
  touch_();
}

// ---------- 名冊 ----------
function readRoster_() {
  return cached_('roster', function () {
    var sh = rosterSheet_();
    var last = sh.getLastRow();
    if (last < 2) return [];
    return sh.getRange(2, 1, last - 1, RCOLS.length).getValues().map(function (r) {
      var o = {};
      RCOLS.forEach(function (k, i) { o[k] = String(r[i] == null ? '' : r[i]).trim(); });
      return o;
    }).filter(function (o) { return o.rid && o.name; });
  });
}

function findResident_(rid) {
  var list = readRoster_();
  for (var i = 0; i < list.length; i++) if (list[i].rid === rid) return list[i];
  return null;
}

/** 公開：給填表頁選名字用，只回傳代碼、姓名、床號。 */
function getRosterPublic(pass) {
  if (!passOk_()) throw new Error('need_login');
  return rosterPublic_();
}
function rosterPublic_() {
  return readRoster_().map(function (r) {
    return { rid: r.rid, name: r.name, bedNo: r.bedNo };
  });
}

/** 管理員：完整名冊。 */
function getRoster() {
  if (!isAdmin_()) throw new Error('forbidden');
  return readRoster_();
}

/** 管理員：整份取代名冊。沿用既有住民的代碼（以住民編號，或姓名＋床號比對），資料才接得上。 */
function setRoster(rows, keepAdded, basic) {
  if (!isAdmin_()) throw new Error('forbidden');
  if (!Array.isArray(rows) || rows.length > 2000) throw new Error('bad_body');
  var old = readRoster_();
  var used = {};
  var out = rows.map(function (r) {
    var o = {};
    RCOLS.forEach(function (k) { o[k] = String(r[k] == null ? '' : r[k]).trim().slice(0, 100); });
    o.source = o.source === '凱琳匯入' ? o.source : '';
    if (!o.name) return null;
    var match = old.filter(function (x) {
      return !used[x.rid] && ((o.residentNo && x.residentNo === o.residentNo) || (x.name === o.name && x.bedNo === o.bedNo));
    })[0];
    o.rid = match ? match.rid : 'r' + Utilities.getUuid().replace(/-/g, '').slice(0, 15);
    used[o.rid] = true;
    return o;
  }).filter(function (o) { return o; });
  // 填表端新增、但這份 Excel 裡沒有的住民：預設保留，資料才不會斷掉
  if (keepAdded !== false) old.forEach(function (x) { if (isAdded_(x) && !used[x.rid]) out.push(x); });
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
    if (basic) writeBasic_(basic, out);
  } finally {
    lock.releaseLock();
  }
  try { props_().setProperty('rosterAt', String(Date.now())); } catch (e) {}
  touch_();
  return out;
}

function isAdded_(x) { return /^填表端新增/.test(x.source || ''); }

// ---------- 住民基本資料（預填表單用） ----------
function readBasic_() { return cached_('basic', readBasicRaw_); }
function readBasicRaw_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BASIC);
  if (!sh || sh.getLastRow() < 2) return null;
  var w = sh.getLastColumn();
  var all = sh.getRange(1, 1, sh.getLastRow(), w).getValues();
  return { head: all[0].map(function (h) { return String(h).trim(); }), rows: all.slice(1) };
}

/** 找某位住民在「住民基本資料」的那一列：先比住民編號，再比姓名（同名時再比床號）。 */
function basicFor_(r) {
  var b = readBasic_();
  if (!b) return null;
  var H = b.head;
  var col = function (names) { for (var i = 0; i < names.length; i++) { var j = H.indexOf(names[i]); if (j >= 0) return j; } return -1; };
  var cRid = col(['住民代碼']), cNo = col(['入家編號', '住民編號']), cName = col(['個案姓名', '姓名', '住民姓名']), cBed = col(['床號']);
  var val = function (row, c) { return c < 0 ? '' : String(row[c] == null ? '' : row[c]).trim(); };
  var hit = null;
  if (cRid >= 0) hit = b.rows.filter(function (x) { return val(x, cRid) === r.rid; })[0];
  if (!hit && r.residentNo && cNo >= 0) hit = b.rows.filter(function (x) { return val(x, cNo) === r.residentNo; })[0];
  if (!hit && cName >= 0) {
    var same = b.rows.filter(function (x) { return val(x, cName) === r.name; });
    hit = same.length > 1 && cBed >= 0 ? (same.filter(function (x) { return val(x, cBed) === r.bedNo; })[0] || null) : same[0];
  }
  if (!hit) return null;
  var o = {};
  H.forEach(function (h, i) {
    if (!h || BASIC_DENY.test(h)) return;
    var v = hit[i];
    if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    v = String(v == null ? '' : v).trim();
    if (v) o[h] = v.slice(0, 2000);
  });
  return o;
}

/** 管理員：整份取代「住民基本資料」。basic = { head: [...], rows: [[...], ...] } */
function writeBasic_(basic, roster) {
  if (!basic || !Array.isArray(basic.head) || !Array.isArray(basic.rows)) return;
  var head = basic.head.map(function (h) { return String(h).trim().slice(0, 60); }).slice(0, 150);
  var keep = [];
  head.forEach(function (h, i) { if (h && !BASIC_DENY.test(h)) keep.push(i); });
  // 第一欄補上「住民代碼」，對應 roster 工作表
  var cNo = head.indexOf('入家編號') >= 0 ? head.indexOf('入家編號') : head.indexOf('住民編號');
  var cName = head.indexOf('個案姓名') >= 0 ? head.indexOf('個案姓名') : head.indexOf('姓名');
  var ridOf = function (r) {
    var no = cNo >= 0 ? String(r[cNo] || '').trim() : '', nm = cName >= 0 ? String(r[cName] || '').trim() : '';
    var m = (roster || []).filter(function (x) { return (no && x.residentNo === no) || (!no && x.name === nm); })[0];
    return m ? m.rid : '';
  };
  var hasRid = head.indexOf('住民代碼') >= 0;
  var rows = basic.rows.slice(0, 2000).map(function (r) {
    var v = keep.map(function (i) { return String(r[i] == null ? '' : r[i]).slice(0, 2000); });
    return hasRid ? v : [ridOf(r)].concat(v);
  });
  var outHead = keep.map(function (i) { return head[i]; });
  if (!hasRid) outHead = ['住民代碼'].concat(outHead);
  // 填表端補上的資料不能因為重新上傳就不見：新檔案空白的欄位，沿用舊的值（舊表才有的欄位也保留）
  var old = readBasic_();
  if (old) {
    var oRid = old.head.indexOf('住民代碼'), byRid = {};
    if (oRid >= 0) old.rows.forEach(function (r) { var id = String(r[oRid] || '').trim(); if (id) byRid[id] = r; });
    var nRid = outHead.indexOf('住民代碼');
    rows.forEach(function (row) {
      var o = byRid[row[nRid]];
      if (!o) return;
      old.head.forEach(function (h, i) {
        var v = String(o[i] == null ? '' : o[i]).trim();
        if (!h || !v || BASIC_DENY.test(h)) return;
        var j = outHead.indexOf(h);
        if (j < 0) { outHead.push(h); j = outHead.length - 1; }
        if (!String(row[j] == null ? '' : row[j]).trim()) row[j] = v;
      });
    });
    rows.forEach(function (row) { while (row.length < outHead.length) row.push(''); });
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(BASIC) || ss.insertSheet(BASIC);
  sh.clear();
  sh.getRange(1, 1, 1, outHead.length).setValues([outHead]);
  if (rows.length) sh.getRange(2, 1, rows.length, outHead.length).setNumberFormat('@').setValues(rows);
  sh.setFrozenRows(1);
}

/**
 * 填表端補齊住民基本資料：寫回「住民基本資料」那一列（沒有就新增一列、沒有的欄位就新增一欄），
 * 性別、出生日期、宗教、主要語言另外寫回名冊。只接受表單用得到的欄位。
 */
var BASIC_EDIT = /^(身高|體重|失智程度|CMS|個人疾病史|過敏資料|飲食習慣|溝通方式|家庭狀況|主要照顧服務決定者(姓名)?|決定者關係|主要照顧服務決定者關係|主要照顧者(姓名)?|主要照顧者電話|聯絡電話|行動電話|簽約人(姓名)?|簽約人關係|簽約人電話)$/;
function saveBasic(token, obj) {
  var r = residentOf_(token);
  obj = obj || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // 名冊欄位
    // 直接在名冊第一欄找這位住民的實際列號（名冊中間有空白列時，過濾後的索引會對不上）
    var ros = rosterSheet_(), rl = ros.getLastRow(), rrow = -1;
    var rids = rl < 2 ? [] : ros.getRange(2, 1, rl - 1, 1).getValues();
    for (var i = 0; i < rids.length; i++) if (String(rids[i][0]).trim() === r.rid) { rrow = i + 2; break; }
    ['gender', 'birth', 'religion', 'language'].forEach(function (k) {
      if (obj[k] == null || rrow < 0) return;
      var v = String(obj[k]).trim().slice(0, 100);
      if (v) ros.getRange(rrow, RCOLS.indexOf(k) + 1, 1, 1).setNumberFormat('@').setValues([[v]]);
    });
    // 住民基本資料
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(BASIC);
    if (!sh) { sh = ss.insertSheet(BASIC); sh.getRange(1, 1, 1, 4).setValues([['住民代碼', '姓名', '床號', '住民編號']]); sh.setFrozenRows(1); }
    var w = Math.max(sh.getLastColumn(), 1);
    var head = sh.getRange(1, 1, 1, w).getValues()[0].map(function (h) { return String(h).trim(); });
    var col = function (name) {
      var j = head.indexOf(name);
      if (j < 0) { head.push(name); j = head.length - 1; sh.getRange(1, j + 1, 1, 1).setValues([[name]]); }
      return j;
    };
    var cRid = col('住民代碼');
    var n = sh.getLastRow(), rows = n > 1 ? sh.getRange(2, 1, n - 1, head.length).getValues() : [];
    var cNo = head.indexOf('入家編號') >= 0 ? head.indexOf('入家編號') : head.indexOf('住民編號');
    var cName = head.indexOf('個案姓名') >= 0 ? head.indexOf('個案姓名') : head.indexOf('姓名');
    var at = -1;
    rows.forEach(function (x, i) {
      if (at >= 0) return;
      if (String(x[cRid]).trim() === r.rid || (r.residentNo && cNo >= 0 && String(x[cNo]).trim() === r.residentNo) ||
          (!r.residentNo && cName >= 0 && String(x[cName]).trim() === r.name)) at = i;
    });
    var row = at >= 0 ? at + 2 : Math.max(n, 1) + 1;
    var put = function (j, v) { sh.getRange(row, j + 1, 1, 1).setNumberFormat('@').setValues([[v]]); };
    put(cRid, r.rid);
    if (at < 0) {
      if (cName >= 0) put(cName, r.name); else put(col('姓名'), r.name);
      if (r.bedNo) put(col('床號'), r.bedNo);
      if (r.residentNo) put(cNo >= 0 ? cNo : col('住民編號'), r.residentNo);
    }
    var fam = (perm_() || {}).family;
    Object.keys(obj).forEach(function (k) {
      if (!BASIC_EDIT.test(k) || (!fam && FAMILY_RE.test(k))) return;
      var v = String(obj[k] == null ? '' : obj[k]).trim().slice(0, 500);
      if (v) put(col(k), v);
    });
  } finally {
    lock.releaseLock();
  }
  touch_();
  return openResident(token);
}

/**
 * 公開：員工名單（十五、團隊確認的人員下拉選單用）。來自「員工」工作表：姓名、職稱／角色、在職。
 * 「在職」欄空白或寫 是／Y／在職／TRUE 都算在職。
 */
function getStaff(pass) {
  if (!passOk_()) throw new Error('need_login');
  return staff_();
}
function staff_() { return cached_('staff', staffRaw_); }
function staffRaw_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('員工');
  if (!sh || sh.getLastRow() < 2) return [];
  var all = sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), 1)).getValues();
  var H = all[0].map(function (h) { return String(h).replace(/\s+/g, ''); });
  var find = function (names) { for (var i = 0; i < H.length; i++) for (var j = 0; j < names.length; j++) if (H[i].indexOf(names[j]) >= 0) return i; return -1; };
  var cName = find(['姓名', '名字']), cRole = find(['職稱', '角色', '職務', '職類']), cOn = find(['在職', '狀態']);
  if (cName < 0) return [];
  var out = [], seen = {};
  all.slice(1).forEach(function (r) {
    var name = String(r[cName] || '').trim();
    var on = cOn < 0 ? '' : String(r[cOn]).trim();
    if (!name || seen[name] || (on && !/^(是|Y|YES|在職|TRUE|1)$/i.test(on))) return;
    seen[name] = 1;
    out.push({ name: name.slice(0, 40), role: cRole < 0 ? '' : String(r[cRole] || '').trim().slice(0, 40) });
  });
  return out;
}

/** 公開：填表端新增一位名冊上沒有的住民。重複（同住民編號，或同姓名＋床號）會被擋下。 */
function addResident(r, pass) {
  if (!passOk_()) throw new Error('need_login');
  r = r || {};
  var o = {};
  RCOLS.forEach(function (k) { o[k] = String(r[k] == null ? '' : r[k]).trim().slice(0, 100); });
  if (!o.name) throw new Error('bad_body');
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
  touch_();
  return { rid: o.rid, name: o.name, bedNo: o.bedNo };
}

// ---------- 身分檢查 ----------
// 填表的人不用密碼：token 就是住民代碼（舊版「代碼~密碼」格式也接受）
function residentOf_(token) {
  var t = String(token || '').split('~');
  if (!passOk_()) throw new Error('need_login');
  var r = findResident_(t[0]);
  if (!r) throw new Error('forbidden');
  return r;
}

function checkOwn_(parts, token) {
  if (isAdmin_()) return;
  var t = String(token || '').split('~');
  if (t[0] !== parts[1]) throw new Error('forbidden');
  residentOf_(token);
}

/** 填表頁選好住民後呼叫：回傳該住民基本資料，以及「住民基本資料」工作表裡的那一列（預填表單）。 */
function openResident(token) {
  var r = residentOf_(token);
  var basic = basicFor_(r), p = perm_();
  if (basic && !(p && p.family)) Object.keys(basic).forEach(function (k) { if (FAMILY_RE.test(k)) delete basic[k]; });
  return { rid: r.rid, name: r.name, bedNo: r.bedNo, residentNo: r.residentNo, gender: r.gender,
           birth: r.birth, religion: r.religion, language: r.language, basic: basic };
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
  var row = docRows_().filter(function (r) { return r[0] === path; })[0];
  return withV_(readable_(parts[0], row ? row.slice(4).join('') || null : null), row);
}
/** 資料的版本＝最後存檔時間；網頁存檔時帶回來，若別人在這之後存過，就回 conflict 讓網頁合併後再存。 */
function ver_(row) { var x = row ? row[3] : ''; return x instanceof Date ? x.toISOString() : String(x || ''); }
function withV_(json, row) {
  if (!json) return json;
  var o = JSON.parse(json);
  if (o && typeof o === 'object') o._v = ver_(row);
  return JSON.stringify(o);
}

/** 寫入（整份取代）一份資料。base＝網頁上次讀到的版本（沒帶就不檢查）。回傳新版本。 */
function setDoc(path, token, json, who, base) {
  var parts = checkPath_(path);
  checkOwn_(parts, token);
  var perm = perm_();
  if (!perm || perm.kinds.indexOf(parts[0]) < 0) throw new Error('forbidden');
  if (typeof json !== 'string' || json.length > 2000000) throw new Error('bad_body');
  var parsed = JSON.parse(json); // 確認是合法 JSON
  if (parsed && typeof parsed === 'object' && '_v' in parsed) { delete parsed._v; json = JSON.stringify(parsed); }
  var now = new Date().toISOString();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = docs_();
    var row = findRow_(sh, path);
    var oldRow = row < 0 ? null : sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
    if (base != null && String(base) !== ver_(oldRow)) throw new Error('conflict');
    var oldJson = oldRow ? oldRow.slice(4).join('') : null;
    if (parts[0] === 'plans') json = mergePlans_(oldJson, json, perm);
    var chunks = [];
    for (var c = 0; c < json.length; c += CHUNK) chunks.push(json.slice(c, c + CHUNK));
    if (row < 0) row = sh.getLastRow() + 1;
    var old = sh.getLastColumn();
    var values = [path, parts[0], parts[1], now].concat(chunks);
    while (values.length < old) values.push('');
    sh.getRange(row, 1, 1, values.length).setNumberFormat('@').setValues([values]);
  } finally {
    lock.releaseLock();
  }
  logChange_(parts[0], parts[1], oldJson, json, String(who || '').trim().slice(0, 40));
  touch_();
  try { rebuildStats_(); } catch (e) { console.warn('統計更新失敗：' + e); }
  return now;
}

// ---------- 變更時間：管理頁每 15 秒問一次，有變才重新載入 ----------
function touch_() {
  MEMO_ = {};
  var v = String(Date.now());
  if (PROPS_MEMO_) PROPS_MEMO_.lastChange = v;
  try { PropertiesService.getScriptProperties().setProperty('lastChange', v); } catch (e) {}
}
/** 公開：最後一次有人存檔／新增住民／改名冊的時間（毫秒字串）。 */
function getVersion() {
  return prop_('lastChange') || '0';
}

/** 管理員：讀取某類別的全部資料。回傳 [{id, json}]。 */
function listKind(kind) {
  if (!isAdmin_()) throw new Error('forbidden');
  if (KINDS.indexOf(kind) < 0) throw new Error('bad_kind');
  return docRows_().filter(function (r) { return r[1] === kind; })
    .map(function (r) { return { id: String(r[2]), json: r.slice(4).join('') }; });
}

/** 公開：每位住民服務計畫的填寫狀態（給選住民畫面標示）：submitted／draft。沒有資料的住民不列。 */
function getStatus(pass) {
  if (!passOk_()) throw new Error('need_login');
  var v = docRows_();
  return { plans: statusFrom_(v), weekly: weekFrom_(v) };
}
/** 本週（週一起算）已有表A 的住民。 */
function weekFrom_(vals) {
  var d = new Date(), day = (d.getDay() + 6) % 7;
  d.setDate(d.getDate() - day);
  var mon = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'), out = {};
  vals.forEach(function (r) {
    if (r[1] !== 'weekly') return;
    var j = null;
    try { j = JSON.parse(r.slice(4).join('')); } catch (e) { return; }
    var es = (j && j.entries) || {};
    if (Object.keys(es).some(function (k) { return es[k] && es[k].weekStart === mon; })) out[String(r[2])] = true;
  });
  return out;
}
function docRows_() { return cached_('docs', docRowsRaw_); }
function docRowsRaw_() {
  var sh = docs_();
  var last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}
function statusFrom_(vals) {
  var out = {};
  vals.forEach(function (r) {
    if (r[1] !== 'plans') return;
    var j = null;
    try { j = JSON.parse(r.slice(4).join('')); } catch (e) { return; }
    var forms = (j && j.forms) || {};
    var ks = Object.keys(forms);
    if (!ks.length) return;
    out[String(r[2])] = ks.some(function (k) { return forms[k] && forms[k].status === 'submitted'; }) ? 'submitted' : 'draft';
  });
  return out;
}

// ---------- 一次拿齊：減少來回次數，進網頁比較快 ----------
/** 進網頁時呼叫一次：身分、名冊、員工、填寫狀態；記住的住民就連同他的表單一起帶回；管理員再帶回全部資料。 */
function boot(rid) {
  var who = whoami();
  if (!who.admin && !SESSION_) return { who: who, needLogin: true };
  var vals = docRows_();
  var out = { who: who, roster: rosterPublic_(), staff: staff_(), status: statusFrom_(vals), week: {}, open: null, lists: null };
  try { out.week = weekFrom_(vals); } catch (e) {}
  if (rid && findResident_(String(rid))) out.open = openFrom_(String(rid), vals);
  if (who.admin) {
    out.lists = listsFrom_(vals);
    if (canManage_()) {
      try { out.accounts = listAccounts(); } catch (e) { out.accounts = []; }
      try { out.rolePerm = getRolePerm(); } catch (e) {}
    }
    try { out.log = getLog(60); } catch (e) { out.log = []; }
  }
  return out;
}
/** 選好住民時呼叫：住民資料＋三種表單一次帶回。 */
function openAll(token) { return openFrom_(String(token || ''), docRows_()); }
/** 管理員：三種資料一次帶回。 */
function listAll() {
  if (!isAdmin_()) throw new Error('forbidden');
  var o = listsFrom_(docRows_());
  o.log = getLog(60);
  return o;
}

function props_() { return PropertiesService.getScriptProperties(); }
/** 已登入（或是 Google 管理員）才可以讀寫。舊版的通行碼參數一律忽略。 */
function passOk_() { return isAdmin_() || !!SESSION_; }

// ---------- 修改紀錄 ----------
var LOG = '修改紀錄';
var KIND_NAME = { plans: '服務計畫', weekly: '表A 每週檢核', behavior: '表B 情緒行為' };
function logChange_(kind, rid, oldJson, newJson, who) {
  try {
    var key = kind === 'plans' ? 'forms' : 'entries';
    var a = {}, b = {};
    try { a = (JSON.parse(oldJson || 'null') || {})[key] || {}; } catch (e) {}
    try { b = (JSON.parse(newJson || 'null') || {})[key] || {}; } catch (e) {}
    var acts = [], cache = CacheService.getScriptCache();
    Object.keys(b).forEach(function (id) {
      var label = itemLabel_(kind, b[id]);
      if (!a[id]) acts.push(['新增', label]);
      else if (JSON.stringify(a[id]) !== JSON.stringify(b[id])) {
        if (b[id].status === 'submitted' && a[id].status !== 'submitted') acts.push(['送出', label]);
        else {
          var ck = 'lg_' + kind + rid + id + (who || '');
          if (!cache.get(ck)) { acts.push(['修改', label]); cache.put(ck, '1', 600); }   // 自動儲存很頻繁：同一人同一份 10 分鐘內只記一次
        }
      }
    });
    Object.keys(a).forEach(function (id) { if (!b[id]) acts.push(['刪除', itemLabel_(kind, a[id])]); });
    if (!acts.length) return;
    var r = findResident_(rid) || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(LOG);
    if (!sh) { sh = ss.insertSheet(LOG); sh.appendRow(['時間', '修改人', '住民', '床號', '表單', '動作', '內容']); sh.setFrozenRows(1); }
    var t = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    var by = SESSION_ ? SESSION_.name + '（' + SESSION_.title + '）' : isAdmin_() ? ((who ? who + '／' : '') + Session.getActiveUser().getEmail()) : (who || '（未填姓名）');
    acts.forEach(function (x) { sh.appendRow([t, String(by).slice(0, 80), r.name || rid, r.bedNo || '', KIND_NAME[kind], x[0], x[1]]); });
  } catch (e) { console.warn('修改紀錄失敗：' + e); }
}
function itemLabel_(kind, x) {
  x = x || {};
  if (kind === 'plans') return (x.header && (x.header.planType || '') + ' ' + (x.header.planDate || '')) || '';
  if (kind === 'weekly') return '週 ' + (x.weekStart || '');
  return (x.date || '') + ' ' + (x.time || '');
}
/** 管理員：最近的修改紀錄（新到舊）。 */
function getLog(n) {
  if (!isAdmin_()) throw new Error('forbidden');
  n = Math.min(Number(n) || 60, 500);
  return cached_('log' + n, function () { return logRaw_(n); });
}
function logRaw_(n) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  var last = sh.getLastRow(), from = Math.max(2, last - n + 1);
  return sh.getRange(from, 1, last - from + 1, 7).getValues().reverse().map(function (r) { return r.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(v); }); });
}
function openFrom_(token, vals) {
  var res = openResident(token), rid = res.rid, docs = {};
  KINDS.forEach(function (k) {
    var row = vals.filter(function (r) { return r[0] === k + '/' + rid; })[0];
    docs[k + '/' + rid] = withV_(readable_(k, row ? (row.slice(4).join('') || null) : null), row);
  });
  return { resident: res, docs: docs };
}
function listsFrom_(vals) {
  var o = {};
  KINDS.forEach(function (k) {
    o[k] = vals.filter(function (r) { return r[1] === k; }).map(function (r) { return { id: String(r[2]), json: r.slice(4).join('') }; });
  });
  return o;
}

/** 目前開啟的人是不是管理員。 */
function whoami() {
  if (!isAdmin_() && !SESSION_) return { admin: false };
  if (googleAdmin_()) {
    try { docs_(); }               // 確認這個帳號真的打得開試算表
    catch (e) { return { admin: false, noAccess: true, email: Session.getActiveUser().getEmail() }; }
  }
  var p = perm_();
  return { admin: isAdmin_(), manage: canManage_(), name: SESSION_ ? SESSION_.name : '', title: SESSION_ ? SESSION_.title : '管理員',
           role: SESSION_ ? SESSION_.role : 'admin', perm: { secs: p.secs, kinds: p.kinds, family: p.family } };
}

// ---------- 試算表裡的「統計」工作表 ----------
// 每次有人存檔後自動重算；也可以從試算表上方選單「住民服務 → 更新統計」手動更新。
var STATS = '統計';
var STAT_PICK = [
  ['s4.dementia', '四、失智程度（SPMSQ）'], ['s4.conscious', '四、意識狀態'], ['s5.mobAid', '五、使用輔具'],
  ['s5.transfer', '五、移位輔助'], ['s6.form', '六、飲食型態'], ['s6.intake', '六、進食量'], ['s7.diaper', '七、尿布使用'],
  ['s8.risk', '八、壓瘡風險'], ['s10.rail', '十、床欄／保護'], ['s12.abnormal', '十二、異常行為'],
  ['s13.special', '十三、特殊事項'], ['s14.cats', '十四、啟用之特殊護理計畫類別'],
  ['p2.risk', '第二部、高風險紅線'], ['p2.diet', '第二部、餐食型態'], ['p2.move', '第二部、移位方式'], ['p3.next', 'PDCA、下季方向']];
var STAT_NUM = [['s1.barthel', '巴氏量表（分）'], ['s4.spmsq', 'SPMSQ 錯題數（題）'], ['s8.braden', 'Braden Scale（分）'],
  ['s12.bsrs', 'BSRS-5（分）'], ['s12.gds', 'GDS-15（分）'], ['s6.water', '一日平均飲水量（C.C.）'],
  ['p3.eat', 'PDCA 進食達標率（%）'], ['p3.water', 'PDCA 飲水達標率（%）'], ['p3.events', 'PDCA 跌倒／壓傷事件（件）']];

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

// ---------- 帳號登入與職位權限 ----------
// 帳號對應表＝「員工」工作表：在員工那一列填「帳號」和「密碼」就能登入。
// 密碼一填完就自動加密（存到「密碼雜湊」「鹽」欄），密碼格改成「已設定」，試算表不留原本的密碼。
// 權限看「系統職位」欄；空白就看「職稱」：含「護理」→護理師；含「社工」→社工；含「執行長／總監／主任／管理／院長」→管理員。
// 「在職」填 否 就不能登入。舊的「帳號」工作表裡的帳號仍可登入。
var ACCT = '帳號';
var ACCT_HEAD = ['帳號', '姓名', '職位', '啟用', '密碼雜湊', '鹽', '建立時間', '最後登入'];
var SESS_HOURS = 12;                     // 登入後 12 小時內不用再輸入
var SESSION_ = null;                     // 這次呼叫的登入者 {id, name, title, role}
var P1_NURSE = ['s3', 's4', 's5', 's6', 's7', 's8', 's9', 's10', 's14', 's15', 'p2', 'p2t', 'p3'];
var P1_SOCIAL = ['s1', 's2', 's11', 's12', 's13', 's15'];
var ROLE_PERM = {
  nurse: { secs: P1_NURSE, kinds: ['plans', 'weekly'], family: false },
  social: { secs: P1_SOCIAL, kinds: ['plans', 'behavior'], family: true },
  admin: { secs: '*', kinds: KINDS, family: true }
};
// 家屬相關的住民基本資料欄位：只有社工與管理員看得到
var FAMILY_RE = /家屬|家庭|照顧者|決定者|簽約人|聯絡|電話|兒子數|女兒數/;

// 管理員只認這幾個完整職稱（「個案管理師」「護理副主任」不會被當成管理員）；其他人可在「系統職位」指定
function roleOf_(title) {
  var t = String(title || '').replace(/\s+/g, '');
  return /^(系統管理員|管理員|執行長|院長|總監|主任|機構主任)$/.test(t) ? 'admin' : /社工/.test(t) ? 'social' : /護理/.test(t) ? 'nurse' : '';
}
function perm_() {
  if (isAdmin_()) return ROLE_PERM.admin;
  return SESSION_ ? rolePerm_()[SESSION_.role] : null;
}
// ---------- 職位權限：系統管理員可以在「職位權限」頁修改護理師、社工看得到的內容（存在指令碼屬性 rolePerm） ----------
var PERM_SECS = ['s1', 's2', 's3', 's4', 's5', 's6', 's7', 's8', 's9', 's10', 's11', 's12', 's13', 's14', 's15', 'p2', 'p3'];
var PERM_KINDS = ['weekly', 'behavior'];
function cleanPerm_(o, def) {
  o = o || {};
  var secs = (o.secs instanceof Array ? o.secs : def.secs).filter(function (x) { return PERM_SECS.indexOf(x) >= 0; });
  if (secs.indexOf('p2') >= 0) secs.push('p2t');                      // 第二部的紅線與時間表一起
  var kinds = (o.kinds instanceof Array ? o.kinds : def.kinds).filter(function (x) { return PERM_KINDS.indexOf(x) >= 0; });
  return { secs: secs, kinds: ['plans'].concat(kinds), family: o.family == null ? def.family : !!o.family };
}
function rolePerm_() {
  var saved = {};
  try { saved = JSON.parse(prop_('rolePerm') || '{}') || {}; } catch (e) {}
  return { nurse: cleanPerm_(saved.nurse, ROLE_PERM.nurse), social: cleanPerm_(saved.social, ROLE_PERM.social), admin: ROLE_PERM.admin };
}
/** 職位權限：目前設定與預設值。 */
function getRolePerm() {
  if (!canManage_()) throw new Error('forbidden');
  return { cur: rolePerm_(), def: { nurse: cleanPerm_(null, ROLE_PERM.nurse), social: cleanPerm_(null, ROLE_PERM.social) } };
}
/** 職位權限：儲存（null＝恢復預設）。管理員一律全部，不能改。 */
function setRolePerm(o) {
  if (!canManage_()) throw new Error('forbidden');
  if (o == null) props_().deleteProperty('rolePerm');
  else props_().setProperty('rolePerm', JSON.stringify({ nurse: cleanPerm_(o.nurse, ROLE_PERM.nurse), social: cleanPerm_(o.social, ROLE_PERM.social) }));
  PROPS_MEMO_ = null;
  touch_();
  return getRolePerm();
}
function secOk_(perm, key) { return perm.secs === '*' || perm.secs.indexOf(String(key).split('.')[0]) >= 0; }
var blank_ = function (v) { return v == null || v === '' || (v instanceof Array && !v.length); };

/** 依職位過濾要傳給網頁的資料：沒權限的類別回 null，服務計畫只留自己職位的區段。 */
function readable_(kind, json) {
  var perm = perm_();
  if (!perm) throw new Error('need_login');
  if (perm.kinds.indexOf(kind) < 0) return null;
  if (!json || kind !== 'plans' || perm.secs === '*') return json;
  var o;
  try { o = JSON.parse(json); } catch (e) { return null; }
  var fs = (o && o.forms) || {};
  Object.keys(fs).forEach(function (id) {
    var d = fs[id] && fs[id].data;
    if (d) Object.keys(d).forEach(function (k) { if (!secOk_(perm, k)) delete d[k]; });
  });
  return JSON.stringify(o);
}
/** 存檔時：別的職位的區段一律沿用舊資料；含別職位資料的計畫不能被刪掉。 */
function mergePlans_(oldJson, newJson, perm) {
  if (perm.secs === '*') return newJson;
  var a = {};
  try { a = JSON.parse(oldJson || 'null') || {}; } catch (e) {}
  var b = JSON.parse(newJson) || {};
  var af = a.forms || {}, bf = b.forms = b.forms || {};
  Object.keys(bf).forEach(function (id) {
    if (!bf[id]) return;
    var nd = bf[id].data || {}, od = (af[id] && af[id].data) || {}, d = {};
    Object.keys(od).forEach(function (k) { if (!secOk_(perm, k)) d[k] = od[k]; });
    Object.keys(nd).forEach(function (k) { if (secOk_(perm, k)) d[k] = nd[k]; });
    bf[id].data = d;
  });
  Object.keys(af).forEach(function (id) {
    if (bf[id]) return;
    var od = (af[id] && af[id].data) || {};
    if (Object.keys(od).some(function (k) { return !secOk_(perm, k) && !blank_(od[k]); })) bf[id] = af[id];
  });
  return JSON.stringify(b);
}

var STAFF = '員工';
var ACOLS = ['帳號', '密碼', '系統職位', '密碼雜湊', '鹽', '最後登入'];
var SET_ = '已設定';
var PEND_ = '待改密碼';                    // 管理員設的或在試算表打的密碼：第一次登入要自己改
/** 員工工作表＋欄位位置（1 起算）；缺的帳號欄位自動加在最右邊。 */
function staffSheet_() {
  var sh = sheet_(STAFF, ['姓名', '職稱', '部門', '在職']);
  var w = Math.max(sh.getLastColumn(), 1);
  var H = sh.getRange(1, 1, 1, w).getValues()[0].map(function (h) { return String(h).replace(/\s+/g, ''); });
  var miss = ACOLS.filter(function (c) { return H.indexOf(c) < 0; });
  if (miss.length) {
    var max = sh.getMaxColumns();
    if (H.length + miss.length > max) sh.insertColumnsAfter(max, H.length + miss.length - max);
    miss.forEach(function (c) { H.push(c); sh.getRange(1, H.length, 1, 1).setValues([[c]]); });
  }
  var col = {};
  H.forEach(function (h, i) { if (h && !(h in col)) col[h] = i + 1; });
  col.name = col['姓名'] || col['名字'] || 0;
  col.title = col['職稱'] || col['職務'] || col['職類'] || col['角色'] || 0;
  col.on = col['在職'] || col['狀態'] || 0;
  return { sh: sh, col: col, w: H.length };
}
var ON_RE = /^(是|Y|YES|在職|TRUE|1|啟用)?$/i;
function accounts_() {
  return cached_('acct', function () {
    var out = [], seen = {};
    var st = staffSheet_(), sh = st.sh, C = st.col, n = sh.getLastRow();
    var rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, st.w).getValues();
    var v = function (r, c) { return c ? String(r[c - 1] == null ? '' : r[c - 1]).trim() : ''; };
    rows.forEach(function (r, i) {
      var id = nid_(v(r, C['帳號']));
      if (!id || seen[id]) return;
      seen[id] = 1;
      var pw = v(r, C['密碼']);
      out.push({ sheet: STAFF, row: i + 2, lastCol: C['最後登入'], id: id, name: v(r, C.name), title: v(r, C['系統職位']) || v(r, C.title),
                 on: ON_RE.test(v(r, C.on)), hash: v(r, C['密碼雜湊']), salt: v(r, C['鹽']), plain: pw && pw !== SET_ && pw !== PEND_ ? pw : '', must: pw === PEND_ });
    });
    var old = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACCT);
    if (old && old.getLastRow() >= 2) {
      old.getRange(2, 1, old.getLastRow() - 1, ACCT_HEAD.length).getValues().forEach(function (r, i) {
        var id = nid_(r[0]);
        if (!id || seen[id]) return;
        seen[id] = 1;
        out.push({ sheet: ACCT, row: i + 2, lastCol: 8, id: id, name: String(r[1]).trim(), title: String(r[2]).trim(),
                   on: !/^(否|N|NO|停用|FALSE|0)$/i.test(String(r[3]).trim()), hash: String(r[4]), salt: String(r[5]), plain: '' });
      });
    }
    return out;
  });
}
/** 員工表裡新填的密碼：加密存起來，密碼格改成「已設定」。 */
function hashPlain_() {
  var st = staffSheet_(), sh = st.sh, C = st.col, n = sh.getLastRow(), done = 0;
  if (n < 2) return 0;
  var pws = sh.getRange(2, C['密碼'], n - 1, 1).getValues();
  pws.forEach(function (x, i) {
    var pw = String(x[0] == null ? '' : x[0]).trim();
    if (!pw || pw === SET_ || pw === PEND_) return;
    var salt = Utilities.getUuid().replace(/-/g, '');
    sh.getRange(i + 2, C['密碼雜湊'], 1, 1).setNumberFormat('@').setValues([[hash_(pw, salt)]]);
    sh.getRange(i + 2, C['鹽'], 1, 1).setNumberFormat('@').setValues([[salt]]);
    sh.getRange(i + 2, C['密碼'], 1, 1).setNumberFormat('@').setValues([[PEND_]]);
    done++;
  });
  if (done) { MEMO_ = {}; touch_(); }
  return done;
}
function acctOf_(id) { return accounts_().filter(function (a) { return a.id === id; })[0] || null; }
function hash_(pw, salt) {
  var h = salt + '|' + pw;
  for (var i = 0; i < 1000; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}
function secret_() {
  var s = prop_('sessSecret');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props_().setProperty('sessSecret', s);
    if (PROPS_MEMO_) PROPS_MEMO_.sessSecret = s;
  }
  return s;
}
function sign_(body) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, secret_())); }

/** 公開：帳號密碼登入。成功回傳登入憑證（12 小時有效）；同一帳號錯 10 次鎖 10 分鐘。 */
function login(id, pw) {
  id = nid_(id);
  pw = String(pw || '');
  var c = CacheService.getScriptCache(), fk = 'lf_' + id, fails = Number(c.get(fk) || 0);
  if (fails >= 10) throw new Error('locked');
  var a = acctOf_(id);
  if (a && a.plain) { hashPlain_(); a = acctOf_(id); }
  if (!a || !a.on || !a.salt || !pw || hash_(pw, a.salt) !== a.hash) {
    c.put(fk, String(fails + 1), 600);
    throw new Error('bad_login');
  }
  var role = roleOf_(a.title);
  if (!role) throw new Error('no_role');
  c.remove(fk);
  try { SpreadsheetApp.getActiveSpreadsheet().getSheetByName(a.sheet).getRange(a.row, a.lastCol).setValue(new Date()); } catch (e) {}
  var exp = Date.now() + SESS_HOURS * 3600e3, body = [id, exp, a.salt.slice(0, 8)].join('|');
  return { token: body + '|' + sign_(body), name: a.name || id, title: a.title, role: role, exp: exp, must: !!a.must };
}
/** 公開：登入後自己改密碼（第一次登入一定要改）。新密碼至少 8 個字、不能和舊的一樣。回傳新的登入憑證。 */
function changePw(tok, oldPw, newPw) {
  var s = session_(tok);
  if (!s) throw new Error('need_login');
  oldPw = String(oldPw || ''); newPw = String(newPw || '');
  if (newPw.length < 8 || newPw === oldPw) throw new Error('bad_pw');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var a = acctOf_(s.id);
    if (!a || a.sheet !== STAFF || hash_(oldPw, a.salt) !== a.hash) throw new Error('bad_login');
    var st = staffSheet_(), sh = st.sh, C = st.col, salt = Utilities.getUuid().replace(/-/g, '');
    var put = function (c, v) { sh.getRange(a.row, c, 1, 1).setNumberFormat('@').setValues([[v]]); };
    put(C['密碼雜湊'], hash_(newPw, salt)); put(C['鹽'], salt); put(C['密碼'], SET_);
  } finally {
    lock.releaseLock();
  }
  MEMO_ = {};
  touch_();
  return login(s.id, newPw);
}
/** 驗證登入憑證：簽章正確、沒過期、帳號仍啟用、密碼沒被重設過。 */
function session_(tok) {
  var p = String(tok || '').split('|');
  if (p.length !== 4 || Number(p[1]) < Date.now() || sign_(p.slice(0, 3).join('|')) !== p[3]) return null;
  var a = acctOf_(p[0]);
  if (!a || !a.on || a.salt.slice(0, 8) !== p[2]) return null;
  var role = roleOf_(a.title);
  return role ? { id: a.id, name: a.name || a.id, title: a.title, role: role } : null;
}

/** 網頁所有呼叫都經過這裡：先確認登入身分，再執行。 */
var API_ = {
  boot: boot, getRosterPublic: getRosterPublic, getRoster: getRoster, setRoster: setRoster, saveBasic: saveBasic,
  getStaff: getStaff, addResident: addResident, openResident: openResident, getDoc: getDoc, setDoc: setDoc,
  getVersion: getVersion, listKind: listKind, getStatus: getStatus, openAll: openAll, listAll: listAll, getLog: getLog,
  listAccounts: listAccounts, saveAccount: saveAccount, getRolePerm: getRolePerm, setRolePerm: setRolePerm
};
function api(tok, fn, args) {
  if (!Object.prototype.hasOwnProperty.call(API_, fn)) throw new Error('bad_fn');
  SESSION_ = session_(tok);
  if (!SESSION_ && !googleAdmin_()) {
    if (fn === 'boot') return { who: { admin: false }, needLogin: true };
    throw new Error('need_login');
  }
  return API_[fn].apply(null, args || []);
}

// 帳號管理頁：只有試算表擁有者／共用編輯者（本來就能直接改試算表），和「系統職位」填「系統管理員」的帳號能用
function canManage_() { return googleAdmin_() || !!(SESSION_ && /系統管理員/.test(SESSION_.title)); }
/** 帳號不分大小寫，打不打 @ 後面都一樣：sanbarbing＝sanbarbing@gmail.com */
function nid_(x) { return String(x == null ? '' : x).trim().toLowerCase().split('@')[0]; }
/** 帳號管理：員工與帳號列表（不含密碼雜湊）。 */
function listAccounts() {
  if (!canManage_()) throw new Error('forbidden');
  // 員工表每一列都列出來（還沒開帳號的也列），再加上舊「帳號」表裡的帳號
  var st = staffSheet_(), sh = st.sh, C = st.col, n = sh.getLastRow(), out = [], seen = {};
  var rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, st.w).getValues();
  var v = function (r, c) { return c ? String(r[c - 1] == null ? '' : r[c - 1]).trim() : ''; };
  rows.forEach(function (r, i) {
    var id = nid_(v(r, C['帳號'])), name = v(r, C.name), title = v(r, C.title), sys = v(r, C['系統職位']), pw = v(r, C['密碼']);
    if (!id && !name) return;
    if (id) seen[id] = 1;
    out.push({ row: i + 2, id: id, name: name, title: title, sys: sys, dept: v(r, C['部門']), on: ON_RE.test(v(r, C.on)),
               role: roleOf_(sys || title), mgr: /系統管理員/.test(sys), hasPw: !!(v(r, C['密碼雜湊']) || (pw && pw !== SET_ && pw !== PEND_)), last: v(r, C['最後登入']).slice(0, 16) });
  });
  accounts_().forEach(function (a) {
    if (a.sheet !== ACCT || seen[a.id]) return;
    out.push({ id: a.id, name: a.name, title: a.title, sys: a.title, dept: '', on: a.on, role: roleOf_(a.title), hasPw: !!a.hash, last: '' });
  });
  return out;
}
/** 管理員：新增或修改帳號；有填密碼才重設（舊的登入會失效）。 */
function saveAccount(o) {
  if (!canManage_()) throw new Error('forbidden');
  o = o || {};
  var id = nid_(o.id), name = String(o.name || '').trim().slice(0, 40),
      title = String(o.title || '').trim().slice(0, 20), pw = String(o.pw || ''), jobTitle = '';
  if (!/^[a-z0-9_.@-]{2,40}$/.test(id)) throw new Error('bad_id');
  if (pw && pw.length < 6) throw new Error('bad_pw');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var st = staffSheet_(), sh = st.sh, C = st.col, a = acctOf_(id), row = 0;
    if (!a && !pw) throw new Error('bad_pw');
    var r0 = Number(o.row) || 0;
    if (r0 >= 2 && r0 <= sh.getLastRow() && C.name && String(sh.getRange(r0, C.name).getValues()[0][0]).trim() === name) row = r0;
    if (!row && a && a.sheet === STAFF) row = a.row;
    if (!row && name && C.name) {            // 員工表裡同名、還沒有帳號的那一列
      var n = sh.getLastRow(), rows = n < 2 ? [] : sh.getRange(2, 1, n - 1, st.w).getValues();
      rows.forEach(function (r, i) { if (!row && String(r[C.name - 1]).trim() === name && !String(r[C['帳號'] - 1]).trim()) row = i + 2; });
    }
    var isNew = !row;
    if (!row) row = Math.max(sh.getLastRow(), 1) + 1;
    else jobTitle = String(sh.getRange(row, C.title || 1).getValues()[0][0] || '').trim();
    if (!roleOf_(title || jobTitle)) throw new Error('bad_title');
    if (C['帳號']) {                         // 帳號不能和別人重複
      var ids = sh.getLastRow() < 2 ? [] : sh.getRange(2, C['帳號'], sh.getLastRow() - 1, 1).getValues();
      ids.forEach(function (x, i) { if (nid_(x[0]) === id && i + 2 !== row) throw new Error('dup_id'); });
    }
    var put = function (c, v) { if (c) sh.getRange(row, c, 1, 1).setNumberFormat('@').setValues([[v]]); };
    put(C['帳號'], id);
    if (name) put(C.name, name);
    if (isNew) put(C.title, title);
    put(C['系統職位'], title === jobTitle ? '' : title);
    put(C.on, o.on === false ? '否' : '是');
    if (pw) {
      var salt = Utilities.getUuid().replace(/-/g, '');
      put(C['密碼雜湊'], hash_(pw, salt)); put(C['鹽'], salt); put(C['密碼'], PEND_);
    } else if (a && a.sheet === ACCT) {        // 從舊「帳號」表搬過來：沿用原本的密碼
      put(C['密碼雜湊'], a.hash); put(C['鹽'], a.salt); put(C['密碼'], SET_);
    }
    if (a && a.sheet === ACCT) SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACCT).getRange(a.row, 1).setValue('');
  } finally {
    lock.releaseLock();
  }
  MEMO_ = {};
  touch_();
  return listAccounts();
}
