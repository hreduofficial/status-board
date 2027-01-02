/**
 * STATUS BOARD · 구글 시트판 서버 (Google Apps Script)
 * 이 스크립트는 구글 시트에 붙여 쓰는 것입니다 (시트 메뉴 확장 프로그램 > Apps Script).
 * - '어드민명단' 탭에 있는 사람만 로그인할 수 있습니다.
 * - 공지 · 출석 · 보강 · 차량 · 교재 · 상담 · 포인트 · 설정이 각 탭에 저장됩니다.
 */

var TABS = {
  notices: '공지',
  attendance: '출석',
  makeups: '보강',
  pubMakeups: '보강_송출용',
  vehicles: '차량',
  rides: '승하차',
  trips: '차량_운행기록',
  boards: '차량_탑승기록',
  settings: '설정',
  requests: '교재',
  books: '교재_목록',
  consults: '상담',
  rkd: '포인트',
  smemo: '상담_학생메모'
};
var ROSTER = '어드민명단';
var OLD_ROSTER = '명단';   /* 예전 이름: 처음 실행 때 어드민명단으로 바꿉니다 */
var MEMBERS = '회원명단';
var MEMBERS_HEAD = ['이름', '영어 이름', '연령', '연락처', '생월', '담당 아이디', '요일', '수업 시간'];
var OPEN_BEFORE = 5, CLOSE_AFTER = 5;   /* 선생님 출석부: 수업 시작 5분 전에 열리고 5분 후에 닫힘 */
var ROSTER_HEAD = ['이름', '아이디', '비밀번호', '권한', '메모'];
/* 시트 첫 줄에 보이는 이름 (괄호 안은 프로그램이 쓰는 이름이라 지우지 마세요) */
var LABELS = {
  id: '번호', date: '날짜', time: '시간', name: '이름', en: '영어 이름', grade: '학년', type: '구분', room: '강의실',
  teacher: '담당', memo: '메모', absDate: '결석일', dur: '소요 시간(분)', reason: '사유', title: '제목', body: '내용', start: '시작일', end: '종료일',
  important: '중요', hidden: '숨김', scope: '범위', bus: '차량', kind: '변동 구분', text: '내용', month: '월', day: '일',
  src: '등록 구분', birth: '생년월일', status: '상태', makeupId: '연결된 보강', createdAt: '만든 때', updatedAt: '고친 때', by: '입력한 사람',
  cls: '반', target: '학생', need: '배부 예정일', apBy: '결재한 사람', apAt: '결재한 때', hide: '미노출'
};
var SESSION_DAYS = 30;
var SCREEN_SESSION_DAYS = 3650;   /* 송출 계정(로비 TV)은 사실상 로그아웃되지 않게 10년 */

/* ---------- 웹앱 ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.act === 'cs') return csPage_(e);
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
var API = { login: login, me: me, logout: logout, loadAll: loadAll, version: version, writeOps: writeOps, saveAcl: saveAcl };
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents), f = Object.prototype.hasOwnProperty.call(API, q.fn) ? API[q.fn] : null;
    if (!f) throw new Error('없는 기능');
    out = { ok: true, result: f.apply(null, q.args || []) };
  } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* 시트를 처음 열 때 메뉴 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('STATUS BOARD')
    .addItem('필요한 탭 만들기', 'setup')
    .addItem('명단 이름 가리기 (지금 있는 이름 전체)', 'maskAllNames')
    .addItem('모든 PC 로그아웃시키기', 'logoutAll')
    .addItem('보안 점검 (약한 비밀번호 확인)', 'securityCheck')
    .addItem('비밀번호 한꺼번에 암호화', 'hashAllPasswords')
    .addItem('로그인 잠금 풀기', 'clearLocks')
    .addItem('상담 알림 켜기 (메일·캘린더)', 'csInstall')
    .addItem('상담 알림 끄기', 'csUninstall')
    .addItem('상담 알림 받는 메일 설정', 'csSetMails')
    .addItem('상담 알림 시험 메일 보내기', 'csTestMail')
    .addToUi();
}
/* 웹앱 방문자가 google.script.run 으로 시트 관리 기능을 부르지 못하게: 시트 주인(메뉴·편집기)만 통과 */
function ownerOnly_() {
  try { SpreadsheetApp.getUi(); return; } catch (e) {}
  var a = '', b = '';
  try { a = Session.getActiveUser().getEmail(); b = Session.getEffectiveUser().getEmail(); } catch (e) {}
  if (a && a === b) return;
  throw new Error('시트 주인만 쓸 수 있는 기능입니다');
}
function setup() {
  ownerOnly_();
  ensureSheets_(true);
  installAgeTrigger_();
  var r = SpreadsheetApp.getActive().getSheetByName(ROSTER), v = r.getRange('D2:D200').getValues();
  var hasMaster = v.some(function (x) { return x[0] === '마스터'; }), ids = r.getRange('B2:B200').getValues();
  r.getRange('D2:D200').setValues(v.map(function (x, i) {
    var t = x[0] === '관리자' ? '원장님' : x[0] === '선생님' ? '교육팀' : x[0] === '송출' ? '송출용' : x[0];
    /* 마스터가 한 명도 없으면 아이디 admin(없으면 첫 원장님) 계정을 마스터로 올립니다 */
    if (!hasMaster && String(ids[i][0]).trim() === 'admin') { t = '마스터'; hasMaster = true; }
    return [t];
  }));
  if (!hasMaster) { var q = r.getRange('D2:D200').getValues(); for (var k = 0; k < q.length; k++) if (q[k][0] === '원장님') { r.getRange(k + 2, 4).setValue('마스터'); break; } }
  SpreadsheetApp.getActive().toast('권한 이름을 마스터·원장님·팀장님·교육팀·지원팀·송출용으로 바꿨습니다.');
}
/* 회원명단 연령: 해가 바뀌면(1월 1일) 숫자로 적힌 연령에 1씩 더합니다. 같은 해에 두 번 올라가지 않게 막아 둡니다 */
function addMemberAge() {
  var P = PropertiesService.getScriptProperties(), y = String(new Date().getFullYear());
  if (P.getProperty('ageYear') === y) return;
  if (P.getProperty('ageYear') === null) { P.setProperty('ageYear', y); return; }   /* 처음 설정한 해는 올리지 않음 */
  var s = SpreadsheetApp.getActive().getSheetByName(MEMBERS); if (!s || s.getLastRow() < 2) { P.setProperty('ageYear', y); return; }
  var r = s.getRange(2, 3, s.getLastRow() - 1, 1), v = r.getValues();
  r.setValues(v.map(function (x) { var t = String(x[0]).trim(); return [/^\d{1,3}$/.test(t) ? String(+t + 1) : x[0]]; }));
  P.setProperty('ageYear', y);
}
function installAgeTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'addMemberAge') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('addMemberAge').timeBased().onMonthDay(1).atHour(1).create();   /* 매달 1일 새벽 1시에 확인, 해가 바뀐 첫 달에만 올림 */
  addMemberAge();
}
function logoutAll() { ownerOnly_(); var e = String(Date.now()); PropertiesService.getScriptProperties().setProperty('epoch', e); CacheService.getScriptCache().put('epoch', e, 21600); SpreadsheetApp.getActive().toast('모든 PC가 다음에 다시 로그인해야 합니다.'); }

function ensureSheets_(force) {
  var P = PropertiesService.getScriptProperties();
  if (!force && P.getProperty('init7') === '1') return;
  var ss = SpreadsheetApp.getActive();
  /* 탭 이름을 메뉴 이름(공지·출석·보강·차량·교재·상담·포인트·설정)으로 바꿉니다. 예전 이름 탭이 있고 새 이름 탭이 없을 때만 이름을 바꾸므로 내용은 그대로입니다 */
  [['공지사항', 'notices'], ['출석사항', 'attendance'], ['보강일정', 'makeups'], ['보강일정_송출용', 'pubMakeups'], ['차량변동', 'vehicles'], ['화면설정', 'settings'], ['교재요청', 'requests'], ['교재목록', 'books'], ['상담사항', 'consults'], ['RKD지급', 'rkd'], ['학생메모', 'smemo']].forEach(function (x) {
    var o = ss.getSheetByName(x[0]);
    if (o && !ss.getSheetByName(TABS[x[1]])) o.setName(TABS[x[1]]);
  });
  var r = ss.getSheetByName(ROSTER), old = ss.getSheetByName(OLD_ROSTER);
  if (!r && old) { old.setName(ROSTER); r = old; }
  var mo = ss.getSheetByName(MEMBERS);
  if (mo) {
    var hd = mo.getRange(1, 1, 1, Math.max(1, mo.getLastColumn())).getValues()[0].map(function (x) { return String(x).trim(); });
    if (hd.indexOf('생월') < 0) { var mc = hd.length + 1; mo.getRange(1, mc).setValue('생월').setFontWeight('bold').setBackground('#E3F1EC'); mo.getRange(1, mc, mo.getMaxRows(), 1).setNumberFormat('@'); mo.getRange(1, mc).setNote('생일 월(또는 월/일). 예) 12 · 12/11 · 12월 11일 — 해당 월 학생이 송출 화면 생월자 박스에 나옵니다. 비워 두면 생년월일 칸으로 판단합니다'); }
    /* 생년월일 칸은 없앴습니다: 아직 값이 남아 있으면 생월 칸(예: 12/25)으로 옮긴 뒤, 모두 옮겨졌을 때만 그 칸을 지웁니다 */
    hd = mo.getRange(1, 1, 1, Math.max(1, mo.getLastColumn())).getValues()[0].map(function (x) { return String(x).trim(); });
    var iB = hd.indexOf('생년월일'), iM = hd.indexOf('생월');
    if (iB >= 0 && iM >= 0) {
      var nR = Math.max(0, mo.getLastRow() - 1), allOk = true, changed = false;
      if (nR > 0) {
        var bv = mo.getRange(2, iB + 1, nR, 1).getDisplayValues(), mv = mo.getRange(2, iM + 1, nR, 1).getDisplayValues(), outM = [];
        for (var q = 0; q < nR; q++) {
          var bb = String(bv[q][0]).trim(), mm = String(mv[q][0]).trim();
          if (!bb || mm) { outM.push([mm]); continue; }
          var pb = parseBirth_(bb);
          if (pb) { outM.push([pb.month + '/' + pb.day]); changed = true; } else { outM.push([mm]); allOk = false; }
        }
        if (changed) mo.getRange(2, iM + 1, nR, 1).setNumberFormat('@').setValues(outM);
      }
      if (allOk) mo.deleteColumn(iB + 1);
    }
  }
  if (mo) {
    var h2 = mo.getRange(1, 1, 1, Math.max(1, mo.getLastColumn())).getValues()[0].map(function (x) { return String(x).trim(); });
    var notes = { '담당 아이디': '이 학생의 출석을 체크할 선생님 계정의 아이디(어드민명단의 아이디). 여러 명이면 쉼표로 구분', '요일': '수업 요일. 예) 월수금 · 화목 · 비워 두면 매일', '수업 시간': '수업 시작 시각. 예) 16:00 — 선생님 출석부가 5분 전에 열리고 5분 후에 닫힙니다' };
    Object.keys(notes).forEach(function (k) {
      if (h2.indexOf(k) >= 0) return;
      var c = h2.length + 1; h2.push(k);
      mo.getRange(1, c).setValue(k).setFontWeight('bold').setBackground('#E3F1EC').setNote(notes[k]); mo.getRange(1, c, mo.getMaxRows(), 1).setNumberFormat('@');
    });
  }
  if (mo && String(mo.getRange('C1').getValue()) === '학년') mo.getRange('C1').setValue('연령');
  if (!ss.getSheetByName(MEMBERS)) {
    var m = ss.insertSheet(MEMBERS, 1);
    m.getRange(1, 1, 1, MEMBERS_HEAD.length).setValues([MEMBERS_HEAD]).setFontWeight('bold').setBackground('#E3F1EC');
    m.getRange('A:H').setNumberFormat('@'); m.setFrozenRows(1); m.setColumnWidths(1, 8, 120);
  }
  if (!r) {
    r = ss.insertSheet(ROSTER, 0);
    r.getRange(1, 1, 1, ROSTER_HEAD.length).setValues([ROSTER_HEAD]).setFontWeight('bold').setBackground('#12705F').setFontColor('#FFFFFF');
    r.getRange(2, 1, 1, 5).setValues([['마스터', 'admin', randomPw_(), '마스터', '처음 로그인하면 이 칸이 자동으로 암호화됩니다. 그 뒤 비밀번호를 바꾸려면 새로 적으세요']]);
    r.getRange(3, 1, 1, 5).setValues([['로비 TV', 'lobby', randomPw_(), '송출용', '로비 PC는 이 아이디로 한 번만 로그인']]);
    r.getRange('A:E').setNumberFormat('@');
    r.setFrozenRows(1); r.setColumnWidths(1, 5, 140);
  }
  /* 권한 칸 선택 목록은 매번 최신으로 (예전 시트도 지원팀이 보이게) */
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['마스터', '원장님', '팀장님', '교육팀', '지원팀', '송출용'], true).setAllowInvalid(true).build();
  r.getRange('D2:D200').setDataValidation(rule);
  Object.keys(TABS).forEach(function (c) {
    if (!ss.getSheetByName(TABS[c])) {
      var s = ss.insertSheet(TABS[c]);
      s.getRange(1, 1).setValue(head_('id')); styleHead_(s, 1); s.setFrozenRows(1);
    }
  });
  P.setProperty('init7', '1');
}
/* 처음 만들 때만 쓰는 임시 비밀번호 (헷갈리는 글자 O 0 I l 제외) */
function randomPw_() {
  var A = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789', out = '', u = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  for (var i = 0; i < 10; i++) out += A.charAt(parseInt(u.substr(i * 2, 2), 16) % A.length);
  return out;
}
function head_(k) { return LABELS[k] ? LABELS[k] + ' (' + k + ')' : k; }
function keyOf_(h) { var m = String(h).match(/\(([A-Za-z0-9_]+)\)\s*$/); return m ? m[1] : String(h).trim(); }
function styleHead_(s, n) { s.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#E3F1EC'); }

/* ---------- 로그인 ---------- */
var HASH_PREFIX = 'sha256$';
function sha_(t) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function hashPw_(pw) { var salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16); return HASH_PREFIX + salt + '$' + sha_(salt + '|' + pw); }
function same_(a, b) { a = String(a); b = String(b); if (a.length !== b.length) return false; var r = 0; for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i); return r === 0; }
/* 시트에 적힌 값이 암호화(sha256$…)면 해시로, 아니면 글자 그대로 비교. 빈 비밀번호는 절대 통과 못 함 */
function checkPw_(stored, pw) {
  stored = String(stored || ''); pw = String(pw || '');
  if (!stored || !pw) return false;
  if (stored.indexOf(HASH_PREFIX) === 0) { var p = stored.split('$'); return p.length === 3 && same_(sha_(p[1] + '|' + pw), p[2]); }
  return same_(stored, pw);
}
function pwStamp_(stored) { return sha_('stamp|' + String(stored || '')).slice(0, 16); }
function roleKey_(role) { return role === '마스터' ? 'master' : (role === '관리자' || role === '원장님') ? 'admin' : (role === '송출' || role === '송출용') ? 'screen' : role === '팀장님' ? 'manager' : role === '지원팀' ? 'support' : 'staff'; }
/* ---------- 권한별 항목 접근 (설정 페이지에서 마스터가 바꿈) ---------- */
/* 항목(메뉴) → 그 항목이 쓰는 탭(컬렉션). 설정은 마스터 전용이라 여기 없음 */
var MENUS = { nt: ['notices'], att: ['attendance'], mk: ['makeups', 'pubMakeups'], vh: ['vehicles', 'rides', 'trips', 'boards'], bk: ['requests', 'books'], cs: ['consults', 'smemo'], rk: ['rkd'] };
var ROLE_NAMES = { master: '마스터', admin: '원장님', manager: '팀장님', staff: '교육팀', support: '지원팀', screen: '송출용' };
/* 0=안 보임 · 1=보기 · 2=보기+입력·수정 */
var ACL_DEF = {
  admin: { nt: 2, att: 2, mk: 2, vh: 2, bk: 2, cs: 2, rk: 2 },
  manager: { nt: 2, att: 2, mk: 2, vh: 2, bk: 2, cs: 0, rk: 2 },
  staff: { nt: 1, att: 2, mk: 1, vh: 0, bk: 2, cs: 2, rk: 0 },
  support: { nt: 1, att: 0, mk: 1, vh: 1, bk: 0, cs: 0, rk: 0 }
};
function acl_() {
  var out = {}, st = {};
  try { st = JSON.parse(PropertiesService.getScriptProperties().getProperty('acl') || '{}') || {}; } catch (e) { st = {}; }
  Object.keys(ACL_DEF).forEach(function (r) { out[r] = {}; Object.keys(MENUS).forEach(function (m) { var v = st[r] && st[r][m]; out[r][m] = (v === 0 || v === 1 || v === 2) ? v : ACL_DEF[r][m]; }); });
  return out;
}
function lv_(u, menu) {
  if (u.role === 'master') return 2;
  if (u.role === 'screen') return (menu === 'nt' || menu === 'mk') ? 1 : 0;
  var a = acl_()[u.role]; return a ? (a[menu] | 0) : 0;
}
function menuOf_(col) { var k = Object.keys(MENUS); for (var i = 0; i < k.length; i++) if (MENUS[k[i]].indexOf(col) >= 0) return k[i]; return ''; }
function saveAcl(token, json) {
  var u = who_(token); if (u.role !== 'master') throw new Error('권한 설정은 마스터만 바꿀 수 있습니다');
  var a = JSON.parse(json), out = {};
  Object.keys(ACL_DEF).forEach(function (r) { out[r] = {}; Object.keys(MENUS).forEach(function (m) { var v = a && a[r] && a[r][m]; if (v !== 0 && v !== 1 && v !== 2) throw new Error('권한 값이 올바르지 않습니다'); out[r][m] = v; }); });
  PropertiesService.getScriptProperties().setProperty('acl', JSON.stringify(out));
  return bump_();
}
/* 설정(화면설정) 탭: 마스터만. 단 강의실·차량·상담 구분 목록(rooms·buses·ctypes)은 입력 화면에서 각 담당이 고칠 수 있음 */
function settingsOk_(ops) {
  var old = {}; readCol_('settings').forEach(function (r) { if (r.id === 'display') old = r; });
  return ops.every(function (o) {
    if (o.col !== 'settings') return true;
    if (o.del || !o.obj || String(o.id) !== 'display') return false;
    var keys = {}; Object.keys(old).concat(Object.keys(o.obj)).forEach(function (k) { keys[k] = 1; });
    return Object.keys(keys).every(function (k) { return k === 'id' || k === 'rooms' || k === 'buses' || k === 'ctypes' || JSON.stringify(old[k] === undefined ? '' : old[k]) === JSON.stringify(o.obj[k] === undefined ? '' : o.obj[k]); });
  });
}
function roster_() {
  var s = SpreadsheetApp.getActive().getSheetByName(ROSTER); if (!s) return [];
  var v = s.getDataRange().getDisplayValues(); var out = [];
  for (var i = 1; i < v.length; i++) {
    var id = String(v[i][1] || '').trim(); if (!id) continue;
    out.push({ name: String(v[i][0] || '').trim() || id, id: id, pw: String(v[i][2] || ''), role: roleKey_(String(v[i][3] || '').trim()), row: i + 1 });
  }
  return out;
}
/* 상담 알림 메일 주소: 어드민명단의 '메일' 칸(메모 칸 앞)에 적은 마스터·원장님 주소만 (칸이 비어 있으면 메일은 보내지 않음) */
function rosterMails_() {
  var s = SpreadsheetApp.getActive().getSheetByName(ROSTER); if (!s) return [];
  var v = s.getDataRange().getDisplayValues(), col = v[0] ? v[0].indexOf('메일') : -1, out = [];
  if (col < 0) return out;
  for (var i = 1; i < v.length; i++) {
    var rk = roleKey_(String(v[i][3] || '').trim()); if (rk !== 'master' && rk !== 'admin') continue;
    String(v[i][col] || '').split(/[,\s;]+/).forEach(function (x) { x = x.trim().toLowerCase(); if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x) && out.indexOf(x) < 0) out.push(x); });
  }
  return out;
}
/* 로그인 잠금: 아이디별로 5번 틀리면 15분, 20번 틀리면 6시간 (없는 아이디도 똑같이 세어서 아이디 유무를 알 수 없게) */
function lockGen_() { return PropertiesService.getScriptProperties().getProperty('lockgen') || '0'; }
function failKey_(id) { return 'fail:' + lockGen_() + ':' + id.slice(0, 64); }
function clearLocks() { ownerOnly_(); PropertiesService.getScriptProperties().setProperty('lockgen', String(Date.now())); SpreadsheetApp.getActive().toast('로그인 잠금을 모두 풀었습니다.'); }
/* 접속 기록: '접속기록' 탭에 시각·아이디·결과를 남김 (최근 1000줄만 유지, 비밀번호는 절대 기록하지 않음) */
function authLog_(id, ok, why) {
  try {
    var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('접속기록');
    if (!s) { s = ss.insertSheet('접속기록'); s.getRange(1, 1, 1, 3).setValues([['시각', '아이디', '결과']]).setFontWeight('bold').setBackground('#E3F1EC'); s.setFrozenRows(1); }
    s.appendRow([Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'), String(id).slice(0, 40).replace(/^[=+\-@]/, '_$&'), ok ? '성공' : (why || '실패')]);
    var n = s.getLastRow(); if (n > 1100) s.deleteRows(2, n - 1000);
  } catch (e) {}
}
/* ---------- 30일 미접속 차단 (마스터·원장님 제외) ----------
   마지막 접속(로그인 또는 로그인 유지 중 사용) 후 30일이 지나면 계정을 차단합니다.
   차단 뒤에는 어드민명단에서 비밀번호를 새로 바꾸면 다시 로그인할 수 있습니다.
   처음 이 기능이 켜질 때는 모든 계정의 마지막 접속을 '지금'으로 보고 30일을 다시 셉니다. */
var DORMANT_DAYS = 30;
var DORMANT_MSG = '30일 이상 접속하지 않아 잠겼습니다. 원장님께 비밀번호 변경을 요청해 주세요. 비밀번호가 바뀌면 다시 로그인할 수 있습니다.';
function dormantExempt_(role) { return role === 'master' || role === 'admin'; }
function gate_(u, forceTouch) {
  if (dormantExempt_(u.role)) return true;
  var P = PropertiesService.getScriptProperties(), k = 'ls:' + String(u.id).toLowerCase(), now = Date.now(), stamp = pwStamp_(u.pw), st = null;
  try { st = JSON.parse(P.getProperty(k) || 'null'); } catch (e) { st = null; }
  if (!st || !st.t) { P.setProperty(k, JSON.stringify({ t: now, b: '' })); return true; }
  if (st.b) {
    if (st.b !== stamp) { P.setProperty(k, JSON.stringify({ t: now, b: '' })); return true; }   /* 비밀번호가 바뀜 → 해제 */
    return false;
  }
  if (now - st.t > DORMANT_DAYS * 864e5) { P.setProperty(k, JSON.stringify({ t: st.t, b: stamp })); authLog_(u.id, false, '차단(30일 미접속)'); return false; }
  if (forceTouch || now - st.t > 20 * 36e5) P.setProperty(k, JSON.stringify({ t: now, b: '' }));
  return true;
}
function login(id, pw) {
  ensureSheets_();
  id = String(id || '').trim().toLowerCase();
  var C = CacheService.getScriptCache(), fk = failKey_(id), st = { n: 0, until: 0 };
  try { st = JSON.parse(C.get(fk) || '') || st; } catch (e) {}
  if (st.until > Date.now()) { authLog_(id, false, '잠금 중'); return { ok: false, msg: '잘못 입력한 횟수가 많아 잠시 막혔습니다. 잠시 뒤에 다시 해 주세요 (급하면 원장님께 잠금 풀기를 요청)' }; }
  var u = roster_().filter(function (x) { return x.id.toLowerCase() === id; })[0];
  if (!u || !checkPw_(u.pw, pw)) {
    st.n = (st.n || 0) + 1; st.until = st.n >= 20 ? Date.now() + 6 * 3600e3 : st.n >= 5 ? Date.now() + 15 * 60e3 : 0;
    C.put(fk, JSON.stringify(st), 21600); authLog_(id, false, '실패');
    return { ok: false, msg: '명단에 없는 아이디이거나 비밀번호가 맞지 않습니다' };
  }
  C.remove(fk);
  if (!gate_(u, true)) { authLog_(id, false, '차단(30일 미접속)'); return { ok: false, msg: DORMANT_MSG }; }
  authLog_(id, true);
  /* 글자 그대로 적힌 비밀번호는 첫 로그인 때 자동으로 암호화해 시트에서 지움 */
  if (u.pw.indexOf(HASH_PREFIX) !== 0) {
    try { var h = hashPw_(String(pw)); SpreadsheetApp.getActive().getSheetByName(ROSTER).getRange(u.row, 3).setValue(h); u.pw = h; } catch (e) {}
  }
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  var sess = { id: u.id, exp: Date.now() + (u.role === 'screen' ? SCREEN_SESSION_DAYS : SESSION_DAYS) * 864e5, at: Date.now(), pv: pwStamp_(u.pw) };
  PropertiesService.getScriptProperties().setProperty('s:' + token, JSON.stringify(sess));
  return { ok: true, token: token, user: { name: u.name, id: u.id, role: u.role } };
}
/* 보안 점검: 약한 비밀번호·암호화 안 된 비밀번호·시트 공유 사람 확인 (시트 주인 전용) */
var WEAK = ['1234', '0000', '1111', '12345', '123456', '1234567', '12345678', 'password', 'admin', 'qwerty', '0000000', '00000000', '1q2w3e4r'];
function securityCheck() {
  ownerOnly_();
  var list = roster_(), plain = [], weak = [], blank = [];
  list.forEach(function (u) {
    if (!u.pw) { blank.push(u.id); return; }
    if (u.pw.indexOf(HASH_PREFIX) !== 0) { plain.push(u.id); if (u.pw.length < 8 || WEAK.indexOf(u.pw.toLowerCase()) >= 0 || u.pw.toLowerCase() === u.id.toLowerCase()) weak.push(u.id); }
  });
  var ss = SpreadsheetApp.getActive(), eds = ss.getEditors().length, vws = ss.getViewers().length;
  var msg = '아이디 ' + list.length + '개\n' +
    (blank.length ? '· 비밀번호가 비어 있음(로그인 불가): ' + blank.join(', ') + '\n' : '') +
    (plain.length ? '· 아직 암호화되지 않음: ' + plain.join(', ') + ' (처음 로그인하면 자동 암호화, 또는 메뉴에서 한꺼번에 암호화)\n' : '· 모든 비밀번호가 암호화되어 있습니다\n') +
    (weak.length ? '· 약한 비밀번호(8자 미만이거나 흔한 값): ' + weak.join(', ') + ' → 8자 이상으로 바꾸세요\n' : '') +
    '· 이 시트를 편집할 수 있는 사람 ' + eds + '명(본인 제외 ' + Math.max(0, eds - 1) + '명), 보기만 하는 사람 ' + vws + '명\n' +
    '  → 편집·보기 권한이 있는 사람은 시트의 모든 학생 정보를 볼 수 있습니다. 필요한 사람만 두세요.';
  SpreadsheetApp.getUi().alert('STATUS BOARD 보안 점검', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}
function hashAllPasswords() {
  ownerOnly_();
  var s = SpreadsheetApp.getActive().getSheetByName(ROSTER), v = s.getRange(2, 3, Math.max(1, s.getLastRow() - 1), 1).getDisplayValues(), n = 0;
  var out = v.map(function (r) { var x = String(r[0] || ''); if (x && x.indexOf(HASH_PREFIX) !== 0) { n++; return [hashPw_(x)]; } return [x]; });
  s.getRange(2, 3, out.length, 1).setNumberFormat('@').setValues(out);
  SpreadsheetApp.getActive().toast(n + '개 비밀번호를 암호화했습니다. 이제 시트에서 원래 비밀번호는 볼 수 없습니다. 바꿀 때는 새 비밀번호를 그 칸에 적으세요.');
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
  if (s.at < epoch) { P.deleteProperty('s:' + token); throw new Error('LOGIN'); }
  var u = roster_().filter(function (x) { return x.id.toLowerCase() === String(s.id).toLowerCase(); })[0];
  /* 기간 만료는 송출 계정에는 적용하지 않음 (이전에 만든 30일 로그인도 계속 유지) */
  if (!u || (s.exp < Date.now() && u.role !== 'screen') || (s.pv && s.pv !== pwStamp_(u.pw))) { P.deleteProperty('s:' + token); throw new Error('LOGIN'); }
  if (!gate_(u, false)) { P.deleteProperty('s:' + token); throw new Error('LOGIN'); }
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
/* ---------- 명단 이름 자동 가리기: 회원명단·어드민명단의 이름 칸(A열)에 한글 이름을 넣으면 가운데 글자를 X로 바꿉니다 (홍길동 → 홍X동, 홍길 → 홍X) ---------- */
function maskSheetName_(n, roster) {
  n = String(n == null ? '' : n).trim();
  var m = n.match(/^([가-힣]{2,10})(\d*)$/); if (!m) return n;          /* 이미 가렸거나(X 포함), 영문·공백이 있으면 그대로 */
  var b = m[1], sx = m[2];
  if (roster && /님$/.test(b)) return n;                                   /* 어드민명단의 '원장님' 같은 직함은 그대로 */
  var out = b.length === 2 ? b.charAt(0) + 'X' : b.charAt(0) + new Array(b.length - 1).join('X') + b.charAt(b.length - 1);
  return out + sx;
}
/* 같은 이름이 이미 있으면 뒤에 2, 3…을 붙여 구분합니다 (김X준, 김X준2) */
function uniqueName_(base, taken, key) {
  var b = base.replace(/\d+$/, ''), cand = base, k = 2;
  while (taken[cand] !== undefined && taken[cand] !== key) { cand = b + k; k++; }
  taken[cand] = key; return cand;
}
/* 회원명단: 같은 학생(가린 이름·영어 이름·연령이 같음)의 여러 수업 줄은 같은 이름으로 두고, 다른 학생끼리 이름이 겹칠 때만 2, 3을 붙입니다 */
function maskRows_(sh, r0, r1, roster) {
  if (r1 < r0) return 0;
  var n = Math.max(1, sh.getLastRow() - 1), all = sh.getRange(2, 1, n, 3).getValues(), taken = {}, i;
  function keyOf(r) { return roster ? '' : String(r[1] == null ? '' : r[1]).trim().toLowerCase() + '|' + String(r[2] == null ? '' : r[2]).trim(); }
  for (i = 0; i < all.length; i++) { var t = String(all[i][0]).trim(); if (t && (i + 2 < r0 || i + 2 > r1)) taken[t] = keyOf(all[i]); }
  var rng = sh.getRange(r0, 1, r1 - r0 + 1, 3), v = rng.getValues(), ch = 0;
  var out = v.map(function (x) {
    var a = String(x[0] == null ? '' : x[0]).trim(), b = maskSheetName_(a, roster), key = keyOf(x);
    if (b !== a) { ch++; if (!roster) b = uniqueName_(b, taken, key); else taken[b] = key; } else if (a) taken[a] = key;
    return [b === a ? x[0] : b];
  });
  if (ch) { var c1 = sh.getRange(r0, 1, r1 - r0 + 1, 1); c1.setNumberFormat('@'); c1.setValues(out); }
  return ch;
}
function onEdit(e) {
  try {
    var sh = e && e.range && e.range.getSheet(), nm = sh && sh.getName();
    if ((nm === MEMBERS || nm === ROSTER) && e.range.getColumn() <= 1 && e.range.getLastColumn() >= 1) {
      var r0 = Math.max(2, e.range.getRow()), r1 = e.range.getLastRow();
      maskRows_(sh, r0, r1, nm === ROSTER);
    }
  } catch (x) {}
  /* 어드민명단 비밀번호 칸(C열)에 새 비밀번호를 적으면 바로 암호화합니다. 비밀번호를 잃어버렸을 때도 그 칸에 새 비밀번호를 적으면 같은 방식으로 바뀌고, 그 사람의 로그인은 모두 풀려 새 비밀번호로 다시 로그인해야 합니다 */
  try {
    var s2 = e && e.range && e.range.getSheet();
    if (s2 && s2.getName() === ROSTER && e.range.getColumn() <= 3 && e.range.getLastColumn() >= 3) hashPwRows_(s2, Math.max(2, e.range.getRow()), e.range.getLastRow());
  } catch (x2) {}
  bump_();
}
function hashPwRows_(sh, r0, r1) {
  if (r1 < r0) return 0;
  var rng = sh.getRange(r0, 3, r1 - r0 + 1, 1), v = rng.getValues(), n = 0, weak = 0;
  var out = v.map(function (r) {
    var x = String(r[0] == null ? '' : r[0]);
    if (!x || x.indexOf(HASH_PREFIX) === 0) return [r[0]];
    n++; if (x.length < 8 || WEAK.indexOf(x.toLowerCase()) >= 0) weak++;
    return [hashPw_(x)];
  });
  if (n) {
    rng.setNumberFormat('@'); rng.setValues(out);
    try { SpreadsheetApp.getActive().toast(n + '개 비밀번호를 암호화했습니다.' + (weak ? ' (8자 이상 영문·숫자 조합을 권장합니다)' : '') + ' 이제 이 칸에서는 원래 비밀번호가 보이지 않습니다.'); } catch (t) {}
  }
  return n;
}
/* 지금 시트에 적혀 있는 이름을 한꺼번에 가립니다 (되돌릴 수 없음: 가린 뒤에는 원래 이름이 시트에 남지 않습니다) */
function maskAllNames() {
  ownerOnly_();
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('명단 이름 가리기', '회원명단·어드민명단에 적힌 모든 한글 이름의 가운데 글자를 X로 바꿉니다.\n바꾼 뒤에는 원래 이름을 되돌릴 수 없습니다. 계속할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var ss = SpreadsheetApp.getActive(), n = 0;
  [[MEMBERS, false], [ROSTER, true]].forEach(function (x) { var sh = ss.getSheetByName(x[0]); if (sh && sh.getLastRow() >= 2) n += maskRows_(sh, 2, sh.getLastRow(), x[1]); });
  bump_(); ss.toast(n + '개 이름을 가렸습니다.');
}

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

/* 송출(로비 TV) 계정에는 화면에 쓰는 값만, 학생 이름은 가려서 보냄 (TV PC를 열어 봐도 전체 이름·생년월일·사유가 없음) */
function maskName_(n) { n = String(n || '').trim(); var sx = (n.match(/\d+$/) || [''])[0]; if (sx) n = n.slice(0, n.length - sx.length); return maskBase_(n) + sx; }
function maskBase_(n) { if (n.length < 2) return n; if (n.length === 2) return n.charAt(0) + '*'; return n.charAt(0) + new Array(n.length - 1).join('*') + n.charAt(n.length - 1); }
function pick_(o, keys) { var r = { id: o.id }; keys.forEach(function (k) { if (o[k] !== undefined) r[k] = o[k]; }); return r; }
function screenView_(c, rows) {
  if (c === 'pubMakeups') return rows.filter(function (o) { return !(o.canceled === true || o.canceled === 'true'); }).map(function (o) { var r = pick_(o, ['date', 'time', 'dur', 'en', 'room', 'teacher', 'done']); r.name = maskName_(o.name); return r; });
  if (c === 'birthdays') return rows.map(function (o) { var r = pick_(o, ['en', 'month', 'day', 'rkd']); r.name = maskName_(o.name); return r; });
  if (c === 'notices') return rows.filter(function (o) { return o.scope === 'public'; });
  return rows;
}
/* 회원명단 → 입력 화면의 학생명 자동 영어 이름 (이름·영어 이름·연령만 보냄, 송출·지원팀 제외) */
/* 생월 칸: '12' · '12/11' · '12-11' · '12.11' · '12월 11일' · '12월' */
function parseMonthDay_(t) {
  t = String(t || '').trim(); if (!t) return null;
  var m = t.match(/^(\d{1,2})\s*(?:월|[\/\-.])\s*(\d{1,2})\s*일?$/) || t.match(/^(\d{1,2})\s*월?$/);
  if (!m) return null; var mo = +m[1], d = m[2] ? +m[2] : 0;
  if (mo < 1 || mo > 12 || d < 0 || d > 31) return null;
  return { month: mo, day: d };
}
function parseBirth_(t) {
  t = String(t || '').trim();
  var m = t.match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/) || t.match(/^(\d{2})\D+(\d{1,2})\D+(\d{1,2})/) || t.match(/^(\d{4})(\d{2})(\d{2})$/) || t.match(/^(\d{2})(\d{2})(\d{2})$/);
  if (!m) return null;
  var mo = +m[2], d = +m[3]; if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  return { month: mo, day: d };
}
/* 회원명단 한 줄씩: 제목 줄의 이름(이름·영어 이름·연령·생월)으로 열을 찾으므로 열 순서를 바꿔도 됩니다 */
function memberRows_() {
  var s = SpreadsheetApp.getActive().getSheetByName(MEMBERS); if (!s || s.getLastRow() < 2) return [];
  var v = s.getDataRange().getDisplayValues(), h = v[0].map(function (x) { return String(x).trim(); });
  var iN = h.indexOf('이름'), iE = h.indexOf('영어 이름'), iA = h.indexOf('연령'), iM = h.indexOf('생월'), iT = h.indexOf('담당 아이디'), iD = h.indexOf('요일'), iH = h.indexOf('수업 시간'), iPc = h.indexOf('학부모 연락처'), iSc = h.indexOf('학생 연락처'), iPh = h.indexOf('연락처'), iCl = h.indexOf('클래스'); if (iCl < 0) iCl = h.indexOf('반');
  if (iN < 0) iN = 0; if (iE < 0) iE = 1; if (iA < 0) iA = 2;
  var out = [];
  for (var i = 1; i < v.length; i++) {
    var name = String(v[i][iN] || '').trim(); if (!name) continue;
    out.push({ row: i + 1, tid: iT >= 0 ? String(v[i][iT] || '').trim() : '', days: iD >= 0 ? String(v[i][iD] || '').trim() : '', time: iH >= 0 ? String(v[i][iH] || '').trim() : '', name: name, en: String(v[i][iE] || '').trim(), age: String(v[i][iA] || '').trim(), birth: iM >= 0 ? parseMonthDay_(v[i][iM]) : null, pc: String(iPc >= 0 ? v[i][iPc] : (iPh >= 0 ? v[i][iPh] : '') || '').trim(), sc: iSc >= 0 ? String(v[i][iSc] || '').trim() : '', cls: iCl >= 0 ? String(v[i][iCl] || '').trim() : '' });
  }
  return out;
}
function readMembers_() { return memberRows_().map(function (m) { return { name: m.name, en: m.en, age: m.age }; }); }
/* ---- 선생님 출석부: 회원명단의 '담당 아이디'가 내 아이디인 학생만, 수업 시작 5분 전~5분 후에만 ---- */
function myStudents_(u) {
  var me = String(u.id).toLowerCase();
  return memberRows_().filter(function (m) { return m.tid && m.tid.split(/[,\/\s]+/).some(function (t) { return t.toLowerCase() === me; }); });
}
function nowInfo_() {
  var tz = Session.getScriptTimeZone(), d = new Date();
  return { date: Utilities.formatDate(d, tz, 'yyyy-MM-dd'), dow: +Utilities.formatDate(d, tz, 'u'), min: +Utilities.formatDate(d, tz, 'H') * 60 + +Utilities.formatDate(d, tz, 'm') };
}
function parseClassMin_(t) {
  var m = String(t || '').match(/(\d{1,2})\s*(?:[:시]\s*(\d{1,2}))?/); if (!m) return -1;
  var h = +m[1], i = +(m[2] || 0); return (h > 23 || i > 59) ? -1 : h * 60 + i;
}
function classToday_(m, n) {
  var ds = String(m.days || '').replace(/\s/g, ''), w = '월화수목금토일'.charAt(n.dow - 1);
  return (!ds || ds.indexOf('매일') >= 0 || ds.indexOf(w) >= 0) && parseClassMin_(m.time) >= 0;
}
function classOpen_(m, n) { var t = parseClassMin_(m.time); return n.min >= t - OPEN_BEFORE && n.min <= t + CLOSE_AFTER; }
function attId_(date, m) { return 'c_' + date + '_' + m.name + '_' + parseClassMin_(m.time); }
/* 회원명단 생월 칸이 적힌 회원이 생월자로 자동 송출됩니다 (송출 화면이 이번 달만 골라 보여 줌) */
function birthdaysFromMembers_() {
  /* 한 학생이 수업마다 여러 줄이어도 생월자는 1명: 같은 이름+영어 이름은 생월이 적힌 첫 줄만 씁니다 */
  var seen = {};
  return memberRows_().filter(function (m) { if (!m.birth) return false; var k = m.name + '|' + String(m.en).toLowerCase(); if (seen[k]) return false; seen[k] = 1; return true; })
    .map(function (m) { return { id: 'm' + m.row, name: m.name, en: m.en, month: m.birth.month, day: m.birth.day, auto: true }; });
}
function loadAll(token) {
  var u = who_(token), out = { ver: ver_(), user: { name: u.name, id: u.id, role: u.role }, acl: acl_() };
  Object.keys(TABS).forEach(function (c) {
    var mu = menuOf_(c), hid = u.role === 'screen' ? ['makeups', 'attendance', 'requests', 'books', 'consults', 'vehicles', 'rides', 'trips', 'boards', 'rkd', 'smemo'].indexOf(c) >= 0 : (mu && lv_(u, mu) < 1) || (u.role === 'staff' && c === 'consults');
    if (hid) { out[c] = []; return; }
    out[c] = u.role === 'screen' ? screenView_(c, readCol_(c)) : readCol_(c);
    /* 승하차: 보기 권한(2 미만) 계정에는 학부모·학생 연락처를 보내지 않음 */
    if (c === 'rides' && u.role !== 'screen' && lv_(u, 'vh') < 2) out[c] = out[c].map(function (r) { var o = {}; for (var k in r) if (k !== 'pc' && k !== 'sc') o[k] = r[k]; return o; });
  });
  /* RKD(링키달러) 지급 완료 표시: 이번 달 완료된 학생 이름 → 생월자 항목에 rkd:1 (송출 화면은 이름을 가려서 보내므로 여기서 미리 표시) */
  var rkNow = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM'), rkDone = {};
  readCol_('rkd').forEach(function (r) { if (r.month === rkNow && (r.done === true || r.done === 'true')) rkDone[r.name] = 1; });
  var flagRk = function (b) { if (rkDone[b.name]) b.rkd = 1; return b; };
  var autoBd = birthdaysFromMembers_().map(flagRk), isScr = u.role === 'screen';
  if (isScr) autoBd = screenView_('birthdays', autoBd);
  out.birthdays = autoBd;
  /* 미노출 교재는 원장님·팀장님·마스터에게만 보냄 */
  if (u.role !== 'master' && u.role !== 'admin' && u.role !== 'manager') out.books = (out.books || []).filter(function (b) { return !+b.hide; });
  if (u.role === 'staff') {
    /* 선생님: 내 학생(오늘 수업)과 그 출석 기록만 */
    var mine = myStudents_(u), n0 = nowInfo_(), ids = {};
    out.members = mine.map(function (m) { return { name: m.name, en: m.en, age: m.age, days: m.days, time: m.time, cls: m.cls }; });
    mine.forEach(function (m) { ids[attId_(n0.date, m)] = 1; });
    out.attendance = (out.attendance || []).filter(function (a) { return ids[a.id]; });
    /* 교재 요청·학생 메모도 내 담당 학생 것만 */
    var mn = {}; mine.forEach(function (m) { mn[m.name] = 1; });
    out.requests = (out.requests || []).filter(function (r) { return r.uid === u.id || mn[r.target]; });
    /* 교육팀 화면에는 교재 금액을 보내지 않음 */
    out.books = (out.books || []).map(function (b) { var x = {}; Object.keys(b).forEach(function (k) { if (k !== 'price') x[k] = b[k]; }); return x; });
    out.requests = out.requests.map(function (r) { var x = {}; Object.keys(r).forEach(function (k) { x[k] = r[k]; }); if (x.items && x.items.map) x.items = x.items.map(function (i) { var y = {}; Object.keys(i).forEach(function (k) { if (k !== 'price') y[k] = i[k]; }); return y; }); return x; });
    out.smemo = (out.smemo || []).filter(function (r) { return mn[r.name]; });
  } else out.members = (u.role === 'master' || u.role === 'admin' || u.role === 'manager') ? memberRows_().map(function (m) { return { name: m.name, en: m.en, age: m.age, days: m.days, time: m.time, tid: m.tid, pc: m.pc, sc: m.sc, cls: m.cls }; }) : (lv_(u, 'vh') >= 1 && u.role !== 'screen' ? memberRows_().map(function (m) { return { name: m.name, en: m.en, pc: m.pc, sc: m.sc }; }) : []);
  return JSON.stringify(out);
}
function version(token) { who_(token); return ver_(); }

/* ops: [{col,id,obj}] 저장 · [{col,id,del:true}] 삭제 */
function writeOps(token, opsJson) {
  var u = who_(token);
  if (u.role === 'screen') throw new Error('송출 전용 아이디는 입력할 수 없습니다');
  if (String(opsJson).length > 400000) throw new Error('한 번에 저장하기엔 너무 큽니다');
  var ops = JSON.parse(opsJson);
  if (!Array.isArray(ops) || ops.length > 500) throw new Error('저장 요청이 올바르지 않습니다');
  var hasTab = function (c) { return typeof c === 'string' && Object.prototype.hasOwnProperty.call(TABS, c); };
  ops.forEach(function (o) {
    if (!o || !hasTab(o.col)) throw new Error('알 수 없는 항목');
    if (o.obj) Object.keys(o.obj).forEach(function (k) { if (!/^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(k)) throw new Error('올바르지 않은 항목 이름'); });
  });
  /* 권한별로 고칠 수 있는 탭: 원장님 전부 · 팀장님 공지·출석·보강·차량(상담·화면설정 제외) · 선생님 출석·보강 · 지원팀 없음(공지·차량 보기만) */
  /* 권한별 수정 가능 범위: 설정 페이지의 '권한별 항목'을 따릅니다 (입력·수정=2). 보강은 '보기(1)'여도 보강 완료·취소 확정·일정 변경만 가능 */
  if (u.role !== 'master') {
    var bad = ops.filter(function (o) {
      if (o.col === 'settings') return false;
      var mu = menuOf_(o.col); if (!mu) return true;
      /* 교재 목록 추가·수정·삭제는 원장님·팀장님만 (화면과 같은 규칙) */
      if (o.col === 'books' && u.role !== 'admin' && u.role !== 'manager') return true;
      var l = lv_(u, mu); if (l >= 2) return false;
      /* 차량 '보기' 권한(지원팀): 운행 시작·대기·종료와 탑승·미탑승 기록만 남길 수 있음 (삭제 불가) */
      if (l === 1 && mu === 'vh' && (o.col === 'trips' || o.col === 'boards') && !o.del) return false;
      return !(l === 1 && mu === 'mk');
    })[0];
    if (bad) throw new Error((ROLE_NAMES[u.role] || '이 계정') + ' 권한으로는 ' + (TABS[bad.col] || bad.col) + '을(를) 바꿀 수 없습니다');
    if (!settingsOk_(ops)) throw new Error('화면 설정은 마스터만 바꿀 수 있습니다');
  }
  /* 운행·탑승 기록: 누른 사람 이름은 서버가 적고, 상태 값은 정해진 것만 */
  ops.forEach(function (o) {
    if ((o.col !== 'trips' && o.col !== 'boards') || !o.obj) return;
    var okSt = o.col === 'trips' ? ['대기', '운행중', '종료'] : ['탑승', '미탑승'];
    if (okSt.indexOf(String(o.obj.state)) < 0) throw new Error('올바르지 않은 상태입니다');
    o.obj.who = u.name;
  });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    /* 선생님 출석 체크: 내 학생 + 오늘 수업 + 출석부가 열린 시간(수업 5분 전~5분 후)에만, 상태 5가지만 */
    if (u.role === 'staff') {
      var mineS = null, nowS = nowInfo_(), exA = null, STATES = ['출석', '지각', '병결', '여행', '확인필요', '결석', '미확인'];
      ops.forEach(function (o) {
        if (o.col !== 'attendance') return;
        if (o.del || !o.obj) throw new Error('선생님은 출석 기록을 삭제할 수 없습니다');
        if (STATES.indexOf(o.obj.type) < 0) throw new Error('출석·지각·병결·여행·확인필요·결석만 누를 수 있습니다');
        mineS = mineS || myStudents_(u); exA = exA || readCol_('attendance');
        var m = null; mineS.forEach(function (x) { if (attId_(nowS.date, x) === String(o.id)) m = x; });
        if (!m) throw new Error('내 학생의 오늘 수업이 아닙니다');
        if (!classToday_(m, nowS) || !classOpen_(m, nowS)) throw new Error('출석부는 수업 시작 ' + OPEN_BEFORE + '분 전부터 ' + CLOSE_AFTER + '분 후까지만 열려 있습니다');
        var old = {}; exA.forEach(function (a) { if (a.id === String(o.id)) old = a; });
        o.obj = Object.assign({}, old, { name: m.name, en: m.en, grade: m.age, date: nowS.date, type: o.obj.type, memo: String(o.obj.memo == null ? '' : o.obj.memo).slice(0, 100), teacher: u.name, tid: u.id, time: m.time, makeupId: old.makeupId || '', src: 'teacher', at: Date.now() });
      });
    }
    /* 선생님·지원팀: 보강 일정은 보기와 '보강 완료' 표시만 가능 (등록·수정·삭제 불가) */
    if (lv_(u, 'mk') < 2) {
      var cache = {};
      ops.forEach(function (o) {
        if (o.col !== 'makeups' && o.col !== 'pubMakeups') return;
        var rows = cache[o.col] = cache[o.col] || readCol_(o.col), old = null;
        for (var k = 0; k < rows.length; k++) if (rows[k].id === String(o.id)) { old = rows[k]; break; }
        if (!old || o.del) throw new Error('보강 일정은 원장님·팀장님만 등록·수정·삭제할 수 있습니다 (보강 완료·취소 확정·일정 변경만 가능)');
        var nv = o.obj || {};
        o.obj = Object.assign({}, old, {
          done: !!nv.done, canceled: !!nv.canceled,
          date: /^\d{4}-\d{2}-\d{2}$/.test(String(nv.date || '')) ? String(nv.date) : old.date,
          time: (nv.time === '' || /^\d{1,2}:\d{2}$/.test(String(nv.time || ''))) ? String(nv.time) : old.time
        });
      });
    }
    /* 선생님 상담일지: 내 담당 학생 것만 저장·삭제 */
    if (u.role === 'staff' && ops.some(function (o) { return o.col === 'smemo'; })) {
      var mineM = {}; myStudents_(u).forEach(function (m) { mineM[m.name] = 1; });
      var exM = null;
      ops.forEach(function (o) {
        if (o.col !== 'smemo') return;
        var nm = o.obj && o.obj.name;
        if (o.del) { exM = exM || readCol_('smemo'); exM.forEach(function (r) { if (r.id === String(o.id)) nm = r.name; }); }
        if (!nm || !mineM[nm]) throw new Error('내 담당 학생의 상담일지만 저장할 수 있습니다');
      });
    }
    /* 교재 요청(선생님): 내 담당 학생 앞으로 새 요청 · 내가 올린 '요청' 상태 건 수정·취소만 가능 (상태 변경·남의 요청 불가). 팀장님은 원장님과 같음 */
    if (u.role === 'staff' && ops.some(function (o) { return o.col === 'requests'; })) {
      var rq = readCol_('requests'), mineR = null;
      ops.forEach(function (o) {
        if (o.col !== 'requests') return;
        var old = null; rq.forEach(function (r) { if (r.id === String(o.id)) old = r; });
        if (o.del) { if (!old || old.uid !== u.id || (old.status || 'req') !== 'req') throw new Error('내가 낸 요청 중 아직 \'요청\' 상태인 것만 취소할 수 있습니다'); return; }
        if (old && (old.uid !== u.id || (old.status || 'req') !== 'req')) throw new Error('내가 낸 \'요청\' 상태의 건만 수정할 수 있습니다');
        mineR = mineR || myStudents_(u);
        var tg = String((o.obj && o.obj.target) || ''), okS = mineR.some(function (m) { return m.name === tg; });
        if (!okS) throw new Error('내 담당 학생 앞으로만 교재를 요청할 수 있습니다');
        o.obj = o.obj || {}; o.obj.status = 'req'; o.obj.uid = u.id; o.obj.doneAt = '';
      });
    }
    /* 학생 메모(주간·월간, 선생님): 내 담당 학생만 */
    if (u.role === 'staff') {
      var mineM = null, smOld = null;
      ops.forEach(function (o) {
        if (o.col !== 'smemo') return;
        mineM = mineM || myStudents_(u); smOld = smOld || readCol_('smemo');
        var old = null; smOld.forEach(function (r) { if (r.id === String(o.id)) old = r; });
        if (o.del) { if (!old || old.tid !== u.id) throw new Error('내가 쓴 메모만 지울 수 있습니다'); return; }
        var v = o.obj || {}, nm = String(v.name || ''), per = v.period === 'month' ? 'month' : v.period === 'week' ? 'week' : '', key = String(v.key || '');
        if (!mineM.some(function (m) { return m.name === nm; })) throw new Error('내 담당 학생의 메모만 쓸 수 있습니다');
        if (!per || !/^\d{4}-(W\d{2}|\d{2})$/.test(key) || String(o.id) !== 'sm_' + per + '_' + key + '_' + nm) throw new Error('메모 기간이 올바르지 않습니다');
        o.obj = { name: nm, period: per, key: key, text: String(v.text || '').slice(0, 1000), tid: u.id, who: u.name, at: Date.now() };
      });
    }
    /* 교재 결재: 상태는 정해진 값만, 확인·취소·재고부족은 누른 사람과 시간을 서버가 기록 */
    ops.forEach(function (o) {
      if (o.col !== 'requests' || o.del || !o.obj) return;
      var st = String(o.obj.status || 'req');
      if (['req', 'ok', 'cancel', 'short', 'ordered', 'done'].indexOf(st) < 0) throw new Error('결재 상태 값이 올바르지 않습니다');
      o.obj.status = st;
      if (st === 'req') { o.obj.apBy = ''; o.obj.apAt = ''; }
      else if (st === 'ok' || st === 'cancel' || st === 'short') { o.obj.apBy = u.name; o.obj.apAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }
    });
    var by = {}; ops.forEach(function (o) { (by[o.col] = by[o.col] || []).push(o); });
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
  ownerOnly_();
  var P = PropertiesService.getScriptProperties(), all = P.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) { if (k.indexOf('s:') === 0) { try { if (JSON.parse(all[k]).exp < now) P.deleteProperty(k); } catch (e) { P.deleteProperty(k); } } });
}
