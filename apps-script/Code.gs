/**
 * STATUS BOARD · 구글 시트판 서버 (Google Apps Script)
 * 이 스크립트는 구글 시트에 붙여 쓰는 것입니다 (시트 메뉴 확장 프로그램 > Apps Script).
 * - '명단' 탭에 있는 사람만 로그인할 수 있습니다.
 * - 공지사항 · 출석사항 · 보강일정 · 차량변동 · 생월자 · 화면설정이 각 탭에 저장됩니다.
 */

var TABS = {
  notices: '공지사항',
  attendance: '출석사항',
  makeups: '보강일정',
  pubMakeups: '보강일정_송출용',
  vehicles: '차량변동',
  birthdays: '생월자',
  settings: '화면설정',
  requests: '교재요청',
  books: '교재목록'
};
var ROSTER = '명단';
var ROSTER_HEAD = ['이름', '아이디', '비밀번호', '권한', '메모'];
/* 시트 첫 줄에 보이는 이름 (괄호 안은 프로그램이 쓰는 이름이라 지우지 마세요) */
var LABELS = {
  id: '번호', date: '날짜', time: '시간', name: '이름', en: '영어 이름', grade: '학년', type: '구분', room: '강의실',
  teacher: '담당', memo: '메모', dur: '소요 시간(분)', reason: '사유', title: '제목', body: '내용', start: '시작일', end: '종료일',
  important: '중요', hidden: '숨김', scope: '범위', bus: '차량', kind: '변동 구분', text: '내용', month: '월', day: '일',
  birth: '생년월일', status: '상태', makeupId: '연결된 보강', createdAt: '만든 때', updatedAt: '고친 때', by: '입력한 사람'
};
var SESSION_DAYS = 30;

/* ---------- 웹앱 ---------- */
function doGet(e) {
  ensureSheets_();
  var html = HtmlService.createHtmlOutputFromFile('index').getContent();
  var screen = e && e.parameter && (e.parameter.view === 'screen' || e.parameter.screen !== undefined);
  html = html.replace('/*START_SCREEN*/false', screen ? 'true' : 'false');
  return HtmlService.createHtmlOutput(html)
    .setTitle('STATUS BOARD')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* 깃허브 페이지판이 부르는 입구: {fn, args} → {ok, result} */
var API = { login: login, me: me, logout: logout, loadAll: loadAll, version: version, writeOps: writeOps };
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents), f = API[q.fn];
    if (!f) throw new Error('없는 기능');
    out = { ok: true, result: f.apply(null, q.args || []) };
  } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* 시트를 처음 열 때 메뉴 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('STATUS BOARD')
    .addItem('필요한 탭 만들기', 'setup')
    .addItem('모든 PC 로그아웃시키기', 'logoutAll')
    .addToUi();
}
function setup() {
  ensureSheets_();
  var r = SpreadsheetApp.getActive().getSheetByName(ROSTER), v = r.getRange('D2:D200').getValues();
  r.getRange('D2:D200').setValues(v.map(function (x) { return [x[0] === '관리자' ? '원장님' : x[0]]; }));
  SpreadsheetApp.getActive().toast('명단 탭 권한 목록을 원장님·선생님·지원팀·송출로 바꿨습니다.');
}
function logoutAll() { var e = String(Date.now()); PropertiesService.getScriptProperties().setProperty('epoch', e); CacheService.getScriptCache().put('epoch', e, 21600); SpreadsheetApp.getActive().toast('모든 PC가 다음에 다시 로그인해야 합니다.'); }

function ensureSheets_() {
  var ss = SpreadsheetApp.getActive();
  var r = ss.getSheetByName(ROSTER);
  if (!r) {
    r = ss.insertSheet(ROSTER, 0);
    r.getRange(1, 1, 1, ROSTER_HEAD.length).setValues([ROSTER_HEAD]).setFontWeight('bold').setBackground('#12705F').setFontColor('#FFFFFF');
    r.getRange(2, 1, 1, 5).setValues([['원장님', 'admin', '1234', '원장님', '처음 비밀번호는 꼭 바꿔 주세요']]);
    r.getRange(3, 1, 1, 5).setValues([['로비 TV', 'lobby', '0000', '송출', '로비 PC는 이 아이디로 한 번만 로그인']]);
    r.getRange('A:E').setNumberFormat('@');
    r.setFrozenRows(1); r.setColumnWidths(1, 5, 140);
  }
  /* 권한 칸 선택 목록은 매번 최신으로 (예전 시트도 지원팀이 보이게) */
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['원장님', '선생님', '지원팀', '송출'], true).setAllowInvalid(true).build();
  r.getRange('D2:D200').setDataValidation(rule);
  Object.keys(TABS).forEach(function (c) {
    if (!ss.getSheetByName(TABS[c])) {
      var s = ss.insertSheet(TABS[c]);
      s.getRange(1, 1).setValue(head_('id')); styleHead_(s, 1); s.setFrozenRows(1);
    }
  });
}
function head_(k) { return LABELS[k] ? LABELS[k] + ' (' + k + ')' : k; }
function keyOf_(h) { var m = String(h).match(/\(([A-Za-z0-9_]+)\)\s*$/); return m ? m[1] : String(h).trim(); }
function styleHead_(s, n) { s.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#E3F1EC'); }

/* ---------- 로그인 ---------- */
function roster_() {
  var s = SpreadsheetApp.getActive().getSheetByName(ROSTER);
  var v = s.getDataRange().getDisplayValues(); var out = [];
  for (var i = 1; i < v.length; i++) {
    var id = String(v[i][1] || '').trim(); if (!id) continue;
    var role = String(v[i][3] || '').trim();
    out.push({ name: String(v[i][0] || '').trim() || id, id: id, pw: String(v[i][2] || ''), role: (role === '관리자' || role === '원장님') ? 'admin' : role === '송출' ? 'screen' : role === '지원팀' ? 'support' : 'staff' });
  }
  return out;
}
function login(id, pw) {
  ensureSheets_();
  id = String(id || '').trim().toLowerCase();
  var fails = CacheService.getScriptCache().get('fail:' + id);
  if (fails && +fails >= 8) return { ok: false, msg: '잘못 입력한 횟수가 많아 10분 동안 막혔습니다' };
  var u = roster_().filter(function (x) { return x.id.toLowerCase() === id; })[0];
  if (!u || u.pw !== String(pw || '')) {
    CacheService.getScriptCache().put('fail:' + id, String((+fails || 0) + 1), 600);
    return { ok: false, msg: '명단에 없는 아이디이거나 비밀번호가 맞지 않습니다' };
  }
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  var sess = { id: u.id, exp: Date.now() + SESSION_DAYS * 864e5, at: Date.now() };
  PropertiesService.getScriptProperties().setProperty('s:' + token, JSON.stringify(sess));
  return { ok: true, token: token, user: { name: u.name, id: u.id, role: u.role } };
}
/* 토큰이 살아 있고, 그 사람이 지금도 명단에 있어야 통과 (명단에서 지우면 바로 못 씀) */
function epoch_() {
  var C = CacheService.getScriptCache(), e = C.get('epoch');
  if (e === null) { e = PropertiesService.getScriptProperties().getProperty('epoch') || '0'; C.put('epoch', e, 21600); }
  return e;
}
/* 확인한 로그인은 5분 동안 기억 (구글 하루 사용량을 아끼려고) */
function who_(token) {
  if (!token) throw new Error('LOGIN');
  var C = CacheService.getScriptCache(), ck = 'ok:' + epoch_() + ':' + token, hit = C.get(ck);
  if (hit) return JSON.parse(hit);
  var u = whoSlow_(token); C.put(ck, JSON.stringify(u), 300); return u;
}
function whoSlow_(token) {
  var P = PropertiesService.getScriptProperties();
  var raw = P.getProperty('s:' + token); if (!raw) throw new Error('LOGIN');
  var s = JSON.parse(raw), epoch = +(P.getProperty('epoch') || 0);
  if (s.exp < Date.now() || s.at < epoch) { P.deleteProperty('s:' + token); throw new Error('LOGIN'); }
  var u = roster_().filter(function (x) { return x.id.toLowerCase() === String(s.id).toLowerCase(); })[0];
  if (!u) { P.deleteProperty('s:' + token); throw new Error('LOGIN'); }
  return u;
}
function logout(token) { if (token) { PropertiesService.getScriptProperties().deleteProperty('s:' + token); CacheService.getScriptCache().remove('ok:' + epoch_() + ':' + token); } return { ok: true }; }
function me(token) { var u = who_(token); return { name: u.name, id: u.id, role: u.role }; }

/* ---------- 데이터 ---------- */
function ver_() {
  var C = CacheService.getScriptCache(), v = C.get('ver');
  if (v === null) { v = PropertiesService.getScriptProperties().getProperty('ver') || '0'; C.put('ver', v, 21600); }
  return v;
}
function bump_() { var v = String(Date.now()); PropertiesService.getScriptProperties().setProperty('ver', v); CacheService.getScriptCache().put('ver', v, 21600); return v; }
/* 시트를 손으로 고치면 화면에도 바로 반영 (자동) */
function onEdit() { bump_(); }

function readCol_(c) {
  var s = SpreadsheetApp.getActive().getSheetByName(TABS[c]); if (!s) return [];
  var v = s.getDataRange().getValues(); if (v.length < 2) return [];
  var keys = v[0].map(keyOf_), tz = Session.getScriptTimeZone(), out = [];
  for (var i = 1; i < v.length; i++) {
    var o = {}, any = false;
    for (var j = 0; j < keys.length; j++) {
      var x = v[i][j]; if (x === '' || x === null || !keys[j]) continue;
      if (typeof x === 'number' && keys[j] === 'id') x = String(x);
      else if (x instanceof Date) x = (x.getFullYear() < 1900) ? Utilities.formatDate(x, tz, 'HH:mm') : Utilities.formatDate(x, tz, 'yyyy-MM-dd');
      else if (typeof x === 'string') {
        if (x === 'TRUE' || x === 'FALSE') x = x === 'TRUE';
        else if (/^[\[{]/.test(x)) { try { x = JSON.parse(x); } catch (e) {} }
        else if (keys[j] !== 'id' && /^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(x)) x = Number(x);
      }
      o[keys[j]] = x; any = true;
    }
    if (any && o.id !== undefined && o.id !== '') { o.id = String(o.id); out.push(o); }
  }
  return out;
}
function writeCol_(c, rows) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(TABS[c]) || ss.insertSheet(TABS[c]);
  var old = s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0].map(keyOf_).filter(String);
  var keys = old.length ? old.slice() : ['id'];
  if (keys.indexOf('id') < 0) keys.unshift('id');
  rows.forEach(function (o) { Object.keys(o).forEach(function (k) { if (keys.indexOf(k) < 0) keys.push(k); }); });
  var data = rows.map(function (o) {
    return keys.map(function (k) {
      var x = o[k];
      if (x === undefined || x === null) return '';
      if (typeof x === 'object') return JSON.stringify(x);
      if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE';
      return String(x);
    });
  });
  s.clearContents();
  s.getRange(1, 1, Math.max(1, rows.length + 1), keys.length).setNumberFormat('@');
  s.getRange(1, 1, 1, keys.length).setValues([keys.map(head_)]); styleHead_(s, keys.length);
  if (data.length) s.getRange(2, 1, data.length, keys.length).setValues(data);
  s.setFrozenRows(1);
}

function loadAll(token) {
  var u = who_(token), out = { ver: ver_(), user: { name: u.name, id: u.id, role: u.role } };
  Object.keys(TABS).forEach(function (c) {
    var hide = u.role === 'screen' ? ['makeups', 'attendance', 'requests', 'books'] : u.role === 'support' ? ['makeups', 'attendance'] : [];
    if (hide.indexOf(c) >= 0) { out[c] = []; return; }
    out[c] = readCol_(c);
  });
  return JSON.stringify(out);
}
function version(token) { who_(token); return ver_(); }

/* ops: [{col,id,obj}] 저장 · [{col,id,del:true}] 삭제 */
function writeOps(token, opsJson) {
  var u = who_(token);
  if (u.role === 'screen') throw new Error('송출 전용 아이디는 입력할 수 없습니다');
  var ops = JSON.parse(opsJson);
  /* 권한별로 고칠 수 있는 탭: 원장님 전부 · 선생님 공지·출석·보강 · 지원팀 공지·차량 */
  var CAN = { staff: ['notices', 'birthdays', 'attendance', 'makeups', 'pubMakeups'], support: ['notices', 'birthdays', 'vehicles'] };
  if (u.role !== 'admin') {
    var bad = ops.filter(function (o) { return CAN[u.role].indexOf(o.col) < 0; })[0];
    if (bad) throw new Error((u.role === 'support' ? '지원팀' : '선생님') + ' 권한으로는 ' + (TABS[bad.col] || bad.col) + '을(를) 바꿀 수 없습니다');
  }
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var by = {}; ops.forEach(function (o) { if (!TABS[o.col]) throw new Error('알 수 없는 항목: ' + o.col); (by[o.col] = by[o.col] || []).push(o); });
    Object.keys(by).forEach(function (c) {
      var rows = readCol_(c);
      by[c].forEach(function (o) {
        var i = -1; for (var k = 0; k < rows.length; k++) if (rows[k].id === String(o.id)) { i = k; break; }
        if (o.del) { if (i >= 0) rows.splice(i, 1); return; }
        var v = o.obj || {}; v.id = String(o.id);
        if (i >= 0) rows[i] = v; else rows.push(v);
      });
      writeCol_(c, rows);
    });
    SpreadsheetApp.flush();
    return bump_();
  } finally { lock.releaseLock(); }
}

/* 오래된 로그인 기록 정리 (선택: 트리거로 하루 한 번) */
function cleanSessions() {
  var P = PropertiesService.getScriptProperties(), all = P.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) { if (k.indexOf('s:') === 0) { try { if (JSON.parse(all[k]).exp < now) P.deleteProperty(k); } catch (e) { P.deleteProperty(k); } } });
}
