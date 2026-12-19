/**
 * 數理邏輯闖關 EP3 — Google Apps Script 後端
 * 手機遊戲設計者：陳瑞峰｜題庫來源：台北捷運公司考古題
 *
 * 這份試算表會自動建立三個工作表：
 *   排行榜    每位學生一列，記錄目前關卡、金幣、心得，以及完整進度（換手機也能接著玩）
 *   作答紀錄  每答一題就新增一列，含得分與作答秒數（自主練習和課堂同步都會記錄）
 * 課堂同步的「目前題目」存在指令碼屬性，不另外佔工作表。
 * 學生不需要任何帳號。
 */
var SHEET = '排行榜';
var COLS = ['id','sid','name','level','coins','correct','answered','hired','noteDone','note','updatedAt','state'];
var LOG = '作答紀錄';
var LOGCOLS = ['時間','學號','姓名','模式','關卡','題目出處','選擇','正確答案','答對','秒數','補考','課堂場次','得分','累計金幣'];
var SEC = 40;

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'board') return json_(getBoard());
  if (p.action === 'live') return json_(getLive(p.sid || '', p.teacher === '1'));
  if (p.action === 'stats') return json_(getStats());
  if (p.action === 'load') return json_(loadState(p.id || ''));
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('數理邏輯闖關')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 網站版（GitHub Pages）送資料用 */
function doPost(e) {
  var out = { ok: false };
  try {
    var b = JSON.parse(e.postData.contents);
    if (b.action === 'save') out.ok = saveProgress(b.rec);
    else if (b.action === 'log') out.ok = logAnswer(b.rec);
    else if (b.action === 'answer') out = classAnswer(b);
    else if (b.action === 'control') out = control(b);
  } catch (err) { out.error = String(err); }
  return json_(out);
}

function getAppUrl() { return ScriptApp.getService().getUrl(); }

function sheet_(name, cols) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); sh.setFrozenRows(1); }
  return sh;
}

function clean_(v, max) {
  if (typeof v === 'string') { v = v.slice(0, max || 600); if (/^[=+\-@]/.test(v)) v = "'" + v; }
  return v;
}
function str_(v) { return String(v == null ? '' : v).replace(/^'/, ''); }

/* ---------- 排行榜 ---------- */
function saveProgress(rec) {
  if (!rec || !rec.id) return false;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_(SHEET, COLS);
    var row = COLS.map(function (k) { return clean_(rec[k] === undefined ? '' : rec[k], k === 'state' ? 8000 : 600); });
    var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(rec.id)) { sh.getRange(i + 2, 1, 1, COLS.length).setValues([row]); return true; }
    }
    sh.appendRow(row);
    return true;
  } finally { lock.releaseLock(); }
}

function getBoard() {
  var sh = sheet_(SHEET, COLS);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues().map(function (r) {
    var o = {}; COLS.forEach(function (k, i) { o[k] = r[i]; });
    o.level = Number(o.level) || 0; o.coins = Number(o.coins) || 0;
    o.hired = o.hired === true || o.hired === 'TRUE'; o.noteDone = o.noteDone === true || o.noteDone === 'TRUE';
    o.note = str_(o.note); o.name = str_(o.name); o.sid = str_(o.sid);
    delete o.state;
    return o;
  });
}

/** 學生換手機或清除瀏覽器後，用學號取回進度 */
function loadState(id) {
  if (!id) return {};
  var sh = sheet_(SHEET, COLS);
  if (sh.getLastRow() < 2) return {};
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) return { state: str_(rows[i][COLS.length - 1]), updatedAt: rows[i][10] };
  }
  return {};
}

/* ---------- 作答紀錄 ---------- */
function logAnswer(r) {
  if (!r || !r.sid) return false;
  var row = [new Date(), r.sid, r.name, r.mode === 'class' ? '課堂' : '練習', r.level, r.src, r.chosen || '未作答', r.answer,
             r.correct ? '是' : '否', r.secs, r.retake ? '是' : '', r.session || '', Number(r.points) || 0, r.coins == null ? '' : r.coins].map(function (v) { return clean_(v); });
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { sheet_(LOG, LOGCOLS).appendRow(row); } finally { lock.releaseLock(); }
  return true;
}

function getStats() {
  var c = CacheService.getScriptCache(), hit = c.get('STATS');
  if (hit) return JSON.parse(hit);
  var sh = sheet_(LOG, LOGCOLS), q = {}, s = {}, total = 0;
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, LOGCOLS.length).getValues().forEach(function (r) {
      var sid = str_(r[1]), src = str_(r[5]), ok = r[8] === '是', t = r[0] instanceof Date ? r[0].getTime() : 0;
      if (!sid || !src) return;
      total++;
      q[src] = q[src] || { src: src, n: 0, ok: 0 }; q[src].n++; if (ok) q[src].ok++;
      s[sid] = s[sid] || { sid: sid, name: str_(r[2]), n: 0, ok: 0, cls: 0, last: 0, secs: 0, pts: 0 };
      s[sid].secs += Number(r[9]) || 0; s[sid].pts += Number(r[12]) || 0;
      s[sid].n++; if (ok) s[sid].ok++; if (r[3] === '課堂') s[sid].cls++; if (t > s[sid].last) { s[sid].last = t; s[sid].name = str_(r[2]); }
    });
  }
  var out = { total: total, questions: Object.keys(q).map(function (k) { return q[k]; }), students: Object.keys(s).map(function (k) { return s[k]; }) };
  c.put('STATS', JSON.stringify(out), 20);
  return out;
}

/* ---------- 課堂同步 ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
function live_() {
  var c = CacheService.getScriptCache(), v = c.get('LIVE');
  if (!v) { v = props_().getProperty('LIVE') || '{"status":"idle"}'; c.put('LIVE', v, 600); }
  return JSON.parse(v);
}
function setLive_(o) { var v = JSON.stringify(o); props_().setProperty('LIVE', v); CacheService.getScriptCache().put('LIVE', v, 600); }
function getMap_(key) { var v = CacheService.getScriptCache().get(key); return v ? JSON.parse(v) : {}; }
function putMap_(key, o) { CacheService.getScriptCache().put(key, JSON.stringify(o), 21600); }

/** 每週進度：老師開放到第幾關（0 = 全部開放） */
function open_() {
  var c = CacheService.getScriptCache(), v = c.get('OPEN');
  if (v === null) { v = props_().getProperty('OPEN') || '0'; c.put('OPEN', v, 600); }
  return Number(v) || 0;
}

function getLive(sid, teacher) {
  var L = live_(), out = { now: Date.now(), live: L, open: open_() };
  if (!L.sess || L.status === 'idle') return out;
  var ans = getMap_('ANS_' + L.sess + '_' + L.n), keys = Object.keys(ans);
  out.count = keys.length;
  var revealed = L.status === 'reveal' || L.status === 'end';
  if (revealed || teacher) {
    var dist = [0, 0, 0, 0]; keys.forEach(function (k) { var ch = ans[k].c; if (ch >= 1 && ch <= 4) dist[ch - 1]++; });
    out.dist = dist;
  }
  if (revealed) {
    var sc = getMap_('SCORE_' + L.sess), list = Object.keys(sc).map(function (k) { return { sid: k, name: sc[k].name, pts: sc[k].pts, ok: sc[k].ok }; });
    list.sort(function (a, b) { return b.pts - a.pts; });
    out.top = list.slice(0, 10).map(function (x) { return { name: x.name, pts: x.pts, ok: x.ok }; });
    out.players = list.length;
    if (sid) for (var i = 0; i < list.length; i++) if (list[i].sid === sid) { out.me = { pts: list[i].pts, ok: list[i].ok, rank: i + 1 }; break; }
  }
  if (sid && ans[sid]) out.mine = { c: ans[sid].c, ok: revealed ? ans[sid].c === L.a : undefined, gain: revealed ? (ans[sid].g || 0) : undefined };
  return out;
}

function classAnswer(b) {
  var L = live_(), now = Date.now();
  if (L.status !== 'question' || b.n !== L.n || b.sess !== L.sess) return { ok: false, reason: 'closed' };
  if (now > L.endsAt + 2000) return { ok: false, reason: 'late' };
  if (!b.sid) return { ok: false };
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var key = 'ANS_' + L.sess + '_' + L.n, ans = getMap_(key);
    if (ans[b.sid]) return { ok: false, reason: 'dup' };
    ans[b.sid] = { c: Number(b.c) || 0, ms: Math.max(0, Math.min(SEC * 1000, now - L.startedAt)), name: String(b.name || '').slice(0, 20) };
    putMap_(key, ans);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function control(b) {
  var p = props_(), pin = p.getProperty('PIN');
  if (b.cmd === 'setpin') {
    if (pin) return { ok: pin === String(b.pin), reason: pin === String(b.pin) ? '' : 'pin' };
    if (!/^\d{4,8}$/.test(String(b.pin))) return { ok: false, reason: 'format' };
    p.setProperty('PIN', String(b.pin)); return { ok: true, created: true };
  }
  if (!pin || String(b.pin) !== pin) return { ok: false, reason: 'pin' };
  if (b.cmd === 'open') {
    var n = Math.max(0, Math.min(99, Number(b.n) || 0));
    p.setProperty('OPEN', String(n)); CacheService.getScriptCache().put('OPEN', String(n), 600);
    return { ok: true, open: n, live: live_(), now: Date.now() };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var L = live_(), now = Date.now();
    if (b.cmd === 'start') {
      setLive_({ sess: Utilities.getUuid().slice(0, 8), status: 'lobby', n: 0, startedAt: now });
    } else if (b.cmd === 'question') {
      if (!L.sess) return { ok: false, reason: 'nosess' };
      setLive_({ sess: L.sess, status: 'question', n: (L.n || 0) + 1, li: Number(b.li), qi: Number(b.qi), a: Number(b.a), src: String(b.src || ''), startedAt: now + 1500, endsAt: now + 1500 + SEC * 1000 });
    } else if (b.cmd === 'reveal') {
      if (L.status !== 'question') return { ok: true };
      var key = 'ANS_' + L.sess + '_' + L.n, ans = getMap_(key), sc = getMap_('SCORE_' + L.sess), rows = [];
      Object.keys(ans).forEach(function (sid) {
        var a = ans[sid], ok = a.c === L.a, g = ok ? 500 + Math.round(500 * (1 - a.ms / (SEC * 1000))) : 0;
        a.g = g;
        sc[sid] = sc[sid] || { name: a.name, pts: 0, ok: 0 }; sc[sid].pts += g; if (ok) sc[sid].ok++; sc[sid].name = a.name;
        rows.push([new Date(), sid, a.name, '課堂', L.li + 1, L.src, a.c || '未作答', L.a, ok ? '是' : '否', Math.round(a.ms / 1000), '', L.sess, g, ''].map(function (v) { return clean_(v); }));
      });
      putMap_(key, ans); putMap_('SCORE_' + L.sess, sc);
      if (rows.length) { var sh = sheet_(LOG, LOGCOLS); sh.getRange(sh.getLastRow() + 1, 1, rows.length, LOGCOLS.length).setValues(rows); }
      L.status = 'reveal'; setLive_(L);
    } else if (b.cmd === 'end') {
      L.status = 'end'; setLive_(L);
    } else if (b.cmd === 'idle') {
      setLive_({ status: 'idle' });
    }
  } finally { lock.releaseLock(); }
  return { ok: true, live: live_(), now: Date.now() };
}

/** 新學期要清空排行榜與作答紀錄時，在編輯器選這個函式按「執行」。 */
function resetBoard() {
  [SHEET, LOG].forEach(function (n) { var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1); });
  setLive_({ status: 'idle' }); CacheService.getScriptCache().remove('STATS');
}

/** 忘記課堂同步的老師密碼時，執行這個函式，再到教師版重新設定。 */
function resetPin() { props_().deleteProperty('PIN'); }
