/**
 * 宿題トラッカー Apps Script（1つのスプレッドシートで複数の子どもに対応）
 *
 * シート構成
 *   - 子どもごとのシート：タブ名 = 子どもの名前。1行目は見出し、2行目以降に宿題
 *     G列（ID）は宿題と記録を結び付ける番号。自動で入るので編集しない
 *   - data シート      ：記録の保存先（A列：名前、B列：記録データ）。手で編集しない
 *   - 名前が「_」で始まるシートと、非表示のシートは子どもとして扱わない
 */
var DATA_SHEET = 'data';
var ID_COL = 7; // G列

function memberSheets_(ss) {
  return ss.getSheets().filter(function (s) {
    var n = s.getName();
    return n !== DATA_SHEET && n.charAt(0) !== '_' && !s.isSheetHidden() && s.getLastRow() >= 2;
  });
}

function readRecords_(ss) {
  var sheet = ss.getSheetByName(DATA_SHEET);
  var map = {};
  if (!sheet || sheet.getLastRow() === 0) return map;
  var rows = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
  rows.forEach(function (r, i) {
    var name = String(r[0]);
    if (name !== '' && name.charAt(0) !== '{') map[name] = { row: i + 1, json: r[1] };
  });
  return map;
}

function newId_() {
  return 't' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
}

// IDが空の宿題にIDを振る。初めて振るときは、以前のアプリと同じ「row+行番号」にして記録を引き継ぐ
function ensureIds_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return;
  var rows = sheet.getRange(2, 1, last - 1, ID_COL).getValues();
  var used = {};
  var hasAny = false;
  rows.forEach(function (r) {
    var id = String(r[ID_COL - 1]);
    if (id) { used[id] = true; hasAny = true; }
  });
  var changed = false;
  var ids = rows.map(function (r, i) {
    var id = String(r[ID_COL - 1]);
    if (id || String(r[1]).trim() === '') return [id];
    var cand = hasAny ? '' : 'row' + (i + 2);
    if (!cand || used[cand]) cand = newId_();
    used[cand] = true;
    changed = true;
    return [cand];
  });
  if (changed) sheet.getRange(2, ID_COL, ids.length, 1).setNumberFormat('@').setValues(ids);
  if (String(sheet.getRange(1, ID_COL).getValue()) === '') sheet.getRange(1, ID_COL).setValue('ID');
}

function memberSheet_(ss, member) {
  if (!member || member === DATA_SHEET) return null;
  return ss.getSheetByName(member);
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000); // 同時に書き込んでも壊れないようにする
  try { return fn(); } finally { lock.releaseLock(); }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var member = e && e.parameter ? e.parameter.member : '';
  if (!member) {
    return json_({ version: 2, members: memberSheets_(ss).map(function (s) { return s.getName(); }) });
  }
  var sheet = memberSheet_(ss, member);
  if (!sheet) return json_({ version: 2, error: 'member_not_found' });
  withLock_(function () { ensureIds_(sheet); });
  var rec = readRecords_(ss)[member];
  return json_({
    version: 2,
    canEditTasks: true,
    member: member,
    config: sheet.getDataRange().getValues(),
    state: JSON.parse((rec && rec.json) || '{}')
  });
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  if (!body || !body.member) return json_({ status: 'error', message: 'member is required' });
  if (body.action === 'saveTasks') return saveTasks_(body);
  if (!body.state || typeof body.state !== 'object') return json_({ status: 'error', message: 'state is required' });
  withLock_(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(DATA_SHEET) || ss.insertSheet(DATA_SHEET);
    var rec = readRecords_(ss)[String(body.member)];
    var text = JSON.stringify(body.state);
    if (rec) {
      sheet.getRange(rec.row, 2).setValue(text);
    } else {
      var row = sheet.getLastRow() + 1;
      sheet.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[String(body.member), text]]);
    }
  });
  return json_({ status: 'ok' });
}

// アプリで編集した宿題の一覧で、子どものシートの2行目以降（A〜G列）を書き換える
function saveTasks_(body) {
  if (!Array.isArray(body.tasks)) return json_({ status: 'error', message: 'tasks is required' });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = memberSheet_(ss, String(body.member));
  if (!sheet) return json_({ status: 'error', message: 'member_not_found' });
  var str = function (v) { return v === null || v === undefined ? '' : String(v); };
  var values = body.tasks
    .filter(function (t) { return t && str(t.title).trim() !== ''; })
    .map(function (t) {
      return [str(t.subject), str(t.title), str(t.num), str(t.unit), str(t.due), str(t.note), str(t.id) || newId_()];
    });
  withLock_(function () {
    var last = sheet.getLastRow();
    if (last >= 2) sheet.getRange(2, 1, last - 1, ID_COL).clearContent();
    if (values.length) sheet.getRange(2, 1, values.length, ID_COL).setNumberFormat('@').setValues(values);
    sheet.getRange(1, ID_COL).setValue('ID');
  });
  return json_({ status: 'ok' });
}
