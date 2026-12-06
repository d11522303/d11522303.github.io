/**
 * 捷運數理邏輯闖關 — Google Apps Script 後端
 * 手機遊戲設計者：陳瑞峰｜題庫來源：台北捷運公司考古題
 * 成績寫入這份試算表的「排行榜」工作表；學生不需要任何帳號。
 */
var SHEET = '排行榜';
var COLS = ['id','sid','name','level','coins','correct','answered','hired','noteDone','note','updatedAt'];

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'board') {
    return ContentService.createTextOutput(JSON.stringify(getBoard())).setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('捷運數理邏輯闖關')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 網站版（GitHub Pages）送成績用 */
function doPost(e) {
  var ok = false;
  try { var body = JSON.parse(e.postData.contents); if (body.action === 'save') ok = saveProgress(body.rec); } catch (err) {}
  return ContentService.createTextOutput(JSON.stringify({ ok: ok })).setMimeType(ContentService.MimeType.JSON);
}

function getAppUrl() { return ScriptApp.getService().getUrl(); }

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(COLS); sh.setFrozenRows(1); }
  return sh;
}

function clean_(v) {
  if (typeof v === 'string') { v = v.slice(0, 600); if (/^[=+\-@]/.test(v)) v = "'" + v; }
  return v;
}

function saveProgress(rec) {
  if (!rec || !rec.id) return false;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_();
    var row = COLS.map(function (k) { return clean_(rec[k] === undefined ? '' : rec[k]); });
    var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(rec.id)) { sh.getRange(i + 2, 1, 1, COLS.length).setValues([row]); return true; }
    }
    sh.appendRow(row);
    return true;
  } finally { lock.releaseLock(); }
}

function getBoard() {
  var sh = sheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues().map(function (r) {
    var o = {}; COLS.forEach(function (k, i) { o[k] = r[i]; });
    o.level = Number(o.level) || 0; o.coins = Number(o.coins) || 0;
    o.hired = o.hired === true || o.hired === 'TRUE'; o.noteDone = o.noteDone === true || o.noteDone === 'TRUE';
    o.note = String(o.note || '').replace(/^'/, ''); o.name = String(o.name).replace(/^'/, ''); o.sid = String(o.sid).replace(/^'/, '');
    return o;
  });
}

/** 新學期要清空排行榜時，在編輯器選這個函式按「執行」。 */
function resetBoard() { var sh = sheet_(); if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1); }
