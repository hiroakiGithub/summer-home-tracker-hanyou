/**
 * 宿題トラッカー Apps Script（1つのスプレッドシートで複数の子どもに対応）
 *
 * シート構成
 *   - 子どもごとのシート：タブ名 = 子どもの名前。1行目は見出し、2行目以降に宿題
 *   - data シート      ：記録の保存先（A列：名前、B列：記録データ）。手で編集しない
 *   - 名前が「_」で始まるシートと、非表示のシートは子どもとして扱わない
 */
var DATA_SHEET = 'data';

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
  var sheet = ss.getSheetByName(member);
  if (!sheet || member === DATA_SHEET) return json_({ version: 2, error: 'member_not_found' });
  var rec = readRecords_(ss)[member];
  return json_({
    version: 2,
    member: member,
    config: sheet.getDataRange().getValues(),
    state: JSON.parse((rec && rec.json) || '{}')
  });
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  if (!body || !body.member) return json_({ status: 'error', message: 'member is required' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000); // きょうだいが同時に保存しても行が重複しないようにする
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(DATA_SHEET) || ss.insertSheet(DATA_SHEET);
    var rec = readRecords_(ss)[String(body.member)];
    var text = JSON.stringify(body.state || {});
    if (rec) {
      sheet.getRange(rec.row, 2).setValue(text);
    } else {
      var row = sheet.getLastRow() + 1;
      sheet.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[String(body.member), text]]);
    }
  } finally {
    lock.releaseLock();
  }
  return json_({ status: 'ok' });
}
