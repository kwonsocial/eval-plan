/**
 * 교수학습 및 평가운영계획 — 구글 스프레드시트 저장소
 *
 * [처음 한 번]
 * 1) 새 구글 스프레드시트 → 확장 프로그램 → Apps Script → 이 코드를 모두 붙여넣고 저장
 * 2) 위쪽 함수 목록에서 setup 을 고르고 실행 → 권한 허용
 * 3) 배포 → 새 배포 → 유형: 웹 앱 → 실행: 나 / 액세스: 모든 사용자 → 배포 → 웹 앱 URL 복사
 * 4) 깃허브 config.js 의 따옴표 안에 그 주소를 붙여넣기
 * 관리자 비밀번호는 스프레드시트 '설정' 시트에 있습니다. 이 스프레드시트는 다른 사람과 공유하지 마세요.
 */
var SHEETS = { conf: '설정', subj: '교과', data: '내용' };
var PARTS = ['common', '1-1', '1-2', '2-1', '2-2', '3-1', '3-2'];
var CHUNK = 45000, MAX_LEN = 900000, MAX_FAIL = 15;

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  make_(ss, SHEETS.conf, [['항목', '값', '설명'], ['관리자 비밀번호', newPw_(12), '바꾸려면 이 칸을 고치세요(8자 이상)']]);
  make_(ss, SHEETS.subj, [['id', '교과명', '비밀번호', '제출 시각(시스템용)', '마지막 저장']]);
  make_(ss, SHEETS.data, [['이 시트는 직접 고치지 마세요', '버전', '시각', '내용']]);
}
function make_(ss, name, rows) {
  if (ss.getSheetByName(name)) return; // 이미 있으면 그대로 둠(다시 실행해도 내용이 지워지지 않음)
  var sh = ss.insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat('@');
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
}
function doGet() { return out_({ ok: true, msg: '저장소가 켜져 있습니다.' }); }
function doPost(e) {
  try { return out_(handle_(JSON.parse(e.postData.contents))); }
  catch (err) { return out_({ ok: false, code: err.code || 'error', msg: err.code ? err.message : '저장소 오류: ' + err.message }); }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fail_(code, msg) { var e = new Error(msg); e.code = code; throw e; }

function handle_(q) {
  var id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) fail_('setup', '저장소 설정이 끝나지 않았습니다. Apps Script에서 setup을 실행해 주세요.');
  var ss = SpreadsheetApp.openById(id);
  if (q.op === 'list') return { ok: true, subjects: subjects_(ss).map(function (s) { return { id: s.id, name: s.name }; }) };
  var who = auth_(ss, q), admin = who === 'admin';
  if (q.op === 'load') return load_(ss, who, q.known || {});
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) fail_('busy', '다른 선생님이 저장하는 중입니다. 잠시 뒤 다시 시도합니다.');
  try {
    if (q.op === 'save') return save_(ss, who, q.items || []);
    if (q.op === 'submit') return submit_(ss, admin ? q.sid : who, !!q.on);
    if (!admin) fail_('denied', '관리자만 할 수 있습니다.');
    if (q.op === 'add') return add_(ss, q.names || []);
    if (q.op === 'rename') { var n = clean_(q.name); if (!n) fail_('bad', '교과명을 입력해 주세요.'); if (subjects_(ss).some(function (s) { return s.name === n && s.id !== q.sid; })) fail_('bad', '같은 이름의 교과가 있습니다.'); cell_(ss, q.sid, 2, n); return { ok: true }; }
    if (q.op === 'newpw') { var p = newPw_(8); cell_(ss, q.sid, 3, p); return { ok: true, pw: p }; }
    if (q.op === 'del') return del_(ss, q.sid);
    fail_('bad', '알 수 없는 요청입니다.');
  } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}
function auth_(ss, q) {
  var id = String(q.id || ''), pw = String(q.pw || ''), cache = CacheService.getScriptCache(), k = 'fail_' + id.slice(0, 40), n = +(cache.get(k) || 0);
  if (n >= MAX_FAIL) fail_('locked', '비밀번호를 여러 번 틀려 10분 동안 잠겼습니다.');
  var want = '';
  if (id === 'admin') { want = String(ss.getSheetByName(SHEETS.conf).getRange(2, 2).getValue()); if (want.length < 8) fail_('setup', '관리자 비밀번호를 8자 이상으로 정해 주세요(설정 시트).'); }
  else { var s = subjects_(ss).filter(function (x) { return x.id === id; })[0]; want = s ? s.pw : ''; }
  if (!want || want !== pw) { cache.put(k, String(n + 1), 600); fail_('auth', '비밀번호가 맞지 않습니다.'); }
  return id;
}
function subjects_(ss) {
  return ss.getSheetByName(SHEETS.subj).getDataRange().getValues().slice(1).map(function (r, i) {
    return { row: i + 2, id: String(r[0]), name: String(r[1]), pw: String(r[2]), submitted: +r[3] || 0 };
  }).filter(function (s) { return s.id; });
}
function cell_(ss, sid, col, v) {
  var s = subjects_(ss).filter(function (x) { return x.id === sid; })[0];
  if (!s) fail_('gone', '교과를 찾을 수 없습니다.');
  ss.getSheetByName(SHEETS.subj).getRange(s.row, col).setNumberFormat('@').setValue(v);
}
function rows_(ss) {
  var m = {};
  ss.getSheetByName(SHEETS.data).getDataRange().getValues().forEach(function (r, i) {
    if (i && r[0]) m[String(r[0])] = { row: i + 1, ver: +r[1] || 0, at: +r[2] || 0, r: r };
  });
  return m;
}
// 셀 하나에 5만 자까지만 들어가므로 나눠 저장. '>'는 수식으로 바뀌는 것을 막는 표시
function text_(x) { return x.r.slice(3).filter(function (c) { return c !== ''; }).map(function (c) { return String(c).slice(1); }).join(''); }

function load_(ss, who, known) {
  var admin = who === 'admin', R = rows_(ss), parts = {};
  var L = subjects_(ss).filter(function (s) { return admin || s.id === who; });
  var keys = ['shared|shared'];
  L.forEach(function (s) { PARTS.forEach(function (p) { keys.push(s.id + '|' + p); }); });
  keys.forEach(function (k) { var x = R[k]; if (x && known[k] !== x.ver) parts[k] = { ver: x.ver, at: x.at, json: text_(x) }; });
  return { ok: true, role: admin ? 'admin' : 'teacher', now: Date.now(), parts: parts,
    subjects: L.map(function (s) {
      var last = 0; PARTS.forEach(function (p) { var x = R[s.id + '|' + p]; if (x && x.at > last) last = x.at; });
      var o = { id: s.id, name: s.name, submitted: s.submitted, last: last }; if (admin) o.pw = s.pw; return o;
    }) };
}
function save_(ss, who, items) {
  var sh = ss.getSheetByName(SHEETS.data), R = rows_(ss), next = sh.getLastRow() + 1, res = {}, now = Date.now(), touched = {};
  var ids = {}; subjects_(ss).forEach(function (s) { ids[s.id] = s; });
  items.forEach(function (it) {
    var k = String(it.key), a = k.split('|'), sid = a[0], json = String(it.json);
    if (k === 'shared|shared') { if (who !== 'admin') fail_('denied', '학교 공통은 관리자만 고칠 수 있습니다.'); }
    else if (!ids[sid] || PARTS.indexOf(a[1]) < 0 || a.length !== 2) fail_('gone', '교과를 찾을 수 없습니다.');
    else if (who !== 'admin' && who !== sid) fail_('denied', '다른 교과는 고칠 수 없습니다.');
    if (json.length > MAX_LEN) fail_('big', '내용이 너무 깁니다.');
    JSON.parse(json);
    var x = R[k], ver = x ? x.ver : 0;
    if (ver !== (+it.ver || 0)) { res[k] = { conflict: true, ver: ver, at: x ? x.at : 0, json: x ? text_(x) : 'null' }; return; }
    var row = [k, String(ver + 1), String(now)];
    for (var i = 0; i < json.length; i += CHUNK) row.push('>' + json.slice(i, i + CHUNK));
    var width = Math.max(row.length, x ? x.r.length : 0); while (row.length < width) row.push('');
    if (width > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
    var at = x ? x.row : next++;
    if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    sh.getRange(at, 1, 1, width).setNumberFormat('@').setValues([row]);
    R[k] = { row: at, ver: ver + 1, at: now, r: row };
    res[k] = { ver: ver + 1, at: now }; if (ids[sid]) touched[sid] = 1;
  });
  Object.keys(touched).forEach(function (sid) { cell_(ss, sid, 5, Utilities.formatDate(new Date(now), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')); });
  return { ok: true, saved: res, now: now };
}
function submit_(ss, sid, on) { var t = on ? Date.now() : 0; cell_(ss, sid, 4, on ? String(t) : ''); return { ok: true, submitted: t }; }
function add_(ss, names) {
  var sh = ss.getSheetByName(SHEETS.subj), L = subjects_(ss), have = L.map(function (s) { return s.name; }), made = [];
  names.map(clean_).forEach(function (n) {
    if (!n || have.indexOf(n) >= 0) return; have.push(n);
    var r = sh.getLastRow() + 1; if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    sh.getRange(r, 1, 1, 5).setNumberFormat('@').setValues([['s' + Utilities.getUuid().slice(0, 8), n, newPw_(8), '', '']]);
    made.push(n);
  });
  return { ok: true, made: made };
}
function del_(ss, sid) {
  var s = subjects_(ss).filter(function (x) { return x.id === sid; })[0]; if (!s) fail_('gone', '교과를 찾을 수 없습니다.');
  var R = rows_(ss), sh = ss.getSheetByName(SHEETS.data);
  Object.keys(R).filter(function (k) { return k.split('|')[0] === sid; }).map(function (k) { return R[k].row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  ss.getSheetByName(SHEETS.subj).deleteRow(s.row);
  return { ok: true };
}
function clean_(n) { return String(n || '').replace(/[|<>"]/g, '').replace(/^[\s=+\-@]+/, '').trim().slice(0, 30); }
function newPw_(len) {
  var A = 'abcdefghjkmnpqrstuvwxyz23456789', s = '';
  while (s.length < len) { var h = Utilities.getUuid().replace(/-/g, ''); for (var i = 0; i + 1 < h.length && s.length < len; i += 2) { if (i === 12 || i === 16) continue; var v = parseInt(h.substr(i, 2), 16); if (v < 248) s += A.charAt(v % 31); } }
  return s;
}
