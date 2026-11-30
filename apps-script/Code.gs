/**
 * 教練隨身管理台：Google 試算表同步後端
 *
 * 安裝方式：
 *   1. 用自己的 Google 帳號開一份新的 Google 試算表
 *   2. 試算表選單「擴充功能」→「Apps Script」，把這整份貼上（取代原本的內容）並存檔
 *   3. 右上「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *      執行身分：我　／　誰可以存取：所有人
 *   4. 複製部署後的「網頁應用程式網址」（/exec 結尾），貼到網頁的「☁️ 雲端同步」
 *
 * 之後改了這份程式，要用「部署」→「管理部署作業」→ 編輯 → 版本選「新版本」，網址才會維持不變。
 *
 * 試算表格式（工作表 students）：
 *   A id ／ B 姓名 ／ C 最後修改 ／ D updatedAt（毫秒）／ E 已刪除 ／ F 之後：學員完整資料（JSON）
 *   一格最多 5 萬字，資料多的學員會往右切成好幾格。請不要手動改 D 欄之後的內容。
 */

var SHEET_NAME = 'students';
var CHUNK = 40000;
var DATA_COL = 6; // F 欄開始放資料
var HEADER = ['id', '姓名', '最後修改', 'updatedAt', '已刪除', '資料（JSON，請勿手動修改）'];

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action !== 'getAll') return json_({ ok: true, message: 'coach sync ready' });
  // 跟上傳用同一把鎖，避免讀到上傳寫到一半的試算表
  return withLock_(function () {
    return { ok: true, students: readAll_().records.map(function (r) { return r.data; }) };
  });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '資料不是 JSON' }); }
  if (!body || body.action !== 'syncAll' || !Array.isArray(body.students)) {
    return json_({ ok: false, error: '不認得的動作' });
  }

  // 兩台裝置同時上傳時排隊處理，避免互相蓋掉
  return withLock_(function () {
    var map = {}, order = [], current = readAll_();
    current.records.forEach(function (r) { map[r.id] = r; order.push(r.id); });

    var written = 0, keptNewer = 0, replacedBroken = [];
    body.students.forEach(function (s) {
      if (!s || !s.id) return;
      var id = String(s.id), ts = Number(s.updatedAt) || 0, cur = map[id];
      if (cur && cur.updatedAt > ts) { keptNewer++; return; } // 試算表裡的比較新，不蓋
      if (!cur) order.push(id);
      map[id] = { id: id, updatedAt: ts, deleted: s.deleted === true, data: s };
      written++;
    });

    // 讀不懂的列如果有 id、而且這次上傳了同一位學員：換成新資料，壞掉的那列搬到備份工作表，避免同一個 id 出現兩列
    var unreadable = current.unreadable.filter(function (row) {
      var id = String(row[0] || '');
      if (id && map[id]) { replacedBroken.push(row); return false; }
      return true;
    });
    if (replacedBroken.length) backupRows_(replacedBroken);

    writeAll_(order.map(function (id) { return map[id]; }), unreadable);
    return { ok: true, written: written, keptNewer: keptNewer, total: order.length, unreadableKept: unreadable.length, brokenMovedToBackup: replacedBroken.length };
  });
}

// 拿鎖執行；拿不到鎖或執行出錯時，一律回 JSON 的 ok:false，網頁才分得出是「暫時出錯」
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return json_({ ok: false, error: '雲端忙碌中，稍後自動重試' });
  }
  try {
    var result = fn();
    SpreadsheetApp.flush(); // 放開鎖之前先把寫入真正存進試算表，下一個排隊的請求才會讀到最新內容
    return json_(result);
  } catch (err) {
    return json_({ ok: false, error: '雲端處理失敗：' + (err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

function backupRows_(rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('unreadable_backup') || ss.insertSheet('unreadable_backup');
  rows.forEach(function (row) { sheet.appendRow(row); });
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

// 回傳 records（讀得懂的學員）與 unreadable（讀不懂的列，原封不動保留，寫回時放在最下面，不會被刪掉）
function readAll_() {
  var values = getSheet_().getDataRange().getValues();
  var out = [], unreadable = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i], id = String(row[0] || '');
    if (!id) {
      if (row.some(function (c) { return c !== '' && c !== null; })) unreadable.push(row);
      continue;
    }
    var json = '';
    for (var c = DATA_COL - 1; c < row.length; c++) {
      var cell = String(row[c] || '');
      if (cell.charAt(0) === '~') json += cell.substring(1); // 每格開頭的 ~ 是防止被當成數字、日期或公式
    }
    var data;
    try { data = JSON.parse(json); } catch (err) { unreadable.push(row); continue; } // 這列讀不懂：保留原樣，不影響其他學員
    if (!data || typeof data !== 'object') { unreadable.push(row); continue; }
    out.push({ id: id, updatedAt: Number(row[3]) || 0, deleted: row[4] === true || row[4] === 'TRUE', data: data });
  }
  return { records: out, unreadable: unreadable };
}

function writeAll_(records, unreadable) {
  var tz = Session.getScriptTimeZone();
  var rows = records.map(function (r) {
    var json = JSON.stringify(r.data), chunks = [];
    for (var i = 0; i < json.length; i += CHUNK) chunks.push('~' + json.substring(i, i + CHUNK));
    var name = r.deleted ? '（已刪除）' : String((r.data && r.data.name) || '');
    if (/^[=+\-@]/.test(name)) name = "'" + name;
    var when = r.updatedAt ? Utilities.formatDate(new Date(r.updatedAt), tz, 'yyyy-MM-dd HH:mm:ss') : '';
    return [r.id, name, when, r.updatedAt, r.deleted].concat(chunks);
  });
  rows = rows.concat((unreadable || []).map(function (row) { return row.slice(); }));
  var width = HEADER.length;
  rows.forEach(function (row) { if (row.length > width) width = row.length; });
  var all = [HEADER].concat(rows).map(function (row) {
    var copy = row.slice();
    while (copy.length < width) copy.push('');
    return copy;
  });
  var sheet = getSheet_();
  sheet.clearContents();
  sheet.getRange(1, 1, all.length, width).setValues(all);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
