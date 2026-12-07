/**
 * STATUS BOARD · 상담 예약 알림 (메일 + 구글 캘린더)  — Code.gs 와 같은 프로젝트에 파일로 추가하세요.
 *
 * 규칙 (원장님 계정으로만 보냅니다)
 *  - 모바일(메일·캘린더)로 상담마다 딱 3번: 상담 하루 전(24시간 전) · 3시간 전 · 1시간 전.
 *  - '완료'이거나 '상담 알림 종료'를 누른 상담은 보내지 않습니다.
 *  - 메일 안 '1시간 이내 재알림' 버튼: 3시간 전 알림을 건너뛰고 1시간 전에만 알려 줍니다.
 *  - 메일 안 '상담 알림 종료' 버튼: 그 상담은 메일·캘린더·화면 팝업 알림이 모두 멈춥니다.
 *  - 구글 캘린더에 상담 일정을 만들고 1일 전·3시간 전·1시간 전 팝업 알림을 겁니다 (폰 캘린더 앱이 푸시).
 *  - 화면(웹) 팝업과 브라우저 푸시는 index.html 이 따로 처리하고, 같은 상담 행의 ntEnd·ntSnooze 칸을 함께 씁니다.
 */
var CS_STAGES = [{ k: 'd1', min: 1440, label: '하루 전' }, { k: 'h3', min: 180, label: '3시간 전' }, { k: 'h1', min: 60, label: '1시간 전' }];

function csEsc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function csSig_(msg) {
  var P = PropertiesService.getScriptProperties(), k = P.getProperty('csSecret');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('csSecret', k); }
  return Utilities.computeHmacSha256Signature(msg, k).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('').slice(0, 32);
}
function csUrl_(id, a) {
  var base = ''; try { base = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  return base ? base + '?act=cs&a=' + a + '&id=' + encodeURIComponent(id) + '&sig=' + csSig_(id + '|' + a) : '';
}
function csActive_(c) { return (c.status || '예정') !== '완료' && c.ntEnd !== true; }
function csStart_(c) {
  if (!c || !/^\d{4}-\d{2}-\d{2}$/.test(String(c.date || ''))) return null;
  var t = /^\d{1,2}:\d{2}/.test(String(c.time || '')) ? String(c.time).slice(0, 5) : '10:00';
  if (t.length === 4) t = '0' + t;
  try { return Utilities.parseDate(c.date + ' ' + t, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); } catch (e) { return null; }
}
function csState_(P, id) { try { return JSON.parse(P.getProperty('csn:' + id) || '') || {}; } catch (e) { return {}; } }

/* 10분마다 도는 알림 검사 (메뉴 '상담 알림 켜기'가 시간 트리거를 만듭니다) */
function consultNotify() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(15000)) return;
  try {
    var nowMs = Date.now(), P = PropertiesService.getScriptProperties(), rows = readCol_('consults');
    try { csCalSync_(rows, P); } catch (e) {}
    var to = csRecipients_().join(','); if (!to) return;
    var send = [];
    rows.forEach(function (c) {
      if (!csActive_(c)) return;
      var st = csStart_(c); if (!st) return; st = st.getTime();
      if (nowMs > st) return;
      var s = csState_(P, c.id), due = null;
      if (String(s.re || '') !== String(c.ntRe || '')) s = { re: c.ntRe };  /* '알림 다시 켜기'를 누르면 보낸 기록을 지우고 처음부터 */
      CS_STAGES.forEach(function (g) { if (nowMs >= st - g.min * 60e3 && !s[g.k]) { due = g; s[g.k] = 1; } });  /* 밀린 단계는 가장 늦은 것 하나만 보내고 앞 단계는 건너뜀 */
      if (!due) return;
      if (c.ntSnooze === true && due.k === 'h3') { P.setProperty('csn:' + c.id, JSON.stringify(s)); return; }
      P.setProperty('csn:' + c.id, JSON.stringify(s));
      send.push({ c: c, g: due });
    });
    if (!send.length) return;
    function item(x) {
      var c = x.c, snz = csUrl_(c.id, 'snooze'), end = csUrl_(c.id, 'end');
      return '<div style="border:1px solid #cfe3dc;border-radius:10px;padding:12px;margin:10px 0">' +
        '<div style="color:#12705F;font-weight:bold">' + x.g.label + ' 알림</div>' +
        '<div style="font-size:16px"><b>' + csEsc_(c.date) + ' ' + csEsc_(c.time || '시간 미정') + '</b> · ' + csEsc_(c.name) + (c.grade ? ' (' + csEsc_(c.grade) + ')' : '') + (c.type ? ' · ' + csEsc_(c.type) : '') + '</div>' +
        (c.memo ? '<div style="color:#555;margin-top:4px;white-space:pre-wrap">' + csEsc_(c.memo) + '</div>' : '') +
        (end ? '<div style="margin-top:10px">' + (x.g.k !== 'h1' && c.ntSnooze !== true && snz ? '<a href="' + snz + '" style="display:inline-block;background:#12705F;color:#fff;text-decoration:none;padding:9px 14px;border-radius:8px;margin-right:8px">1시간 이내 재알림</a>' : '') +
          '<a href="' + end + '" style="display:inline-block;background:#fff;color:#a33;border:1px solid #a33;text-decoration:none;padding:8px 14px;border-radius:8px">상담 알림 종료</a></div>' : '') + '</div>';
    }
    MailApp.sendEmail({ to: to, name: 'STATUS BOARD',
      subject: '[상담 ' + send[0].g.label + '] ' + send.map(function (x) { return (x.c.time || '') + ' ' + x.c.name; }).join(', '),
      htmlBody: '<div style="font-family:sans-serif">' + send.map(item).join('') + '<p style="color:#777;font-size:13px">상담마다 하루 전, 3시간 전, 1시간 전 세 번만 알려 드립니다.</p></div>' });
  } finally { lock.releaseLock(); }
}

/* 구글 캘린더: 앞으로 2일 안의 살아 있는 상담만 일정으로 만들고, 종료·완료·삭제되면 지움 */
function csCalSync_(rows, P) {
  var cal = CalendarApp.getDefaultCalendar(), nowMs = Date.now(), want = {};
  rows.forEach(function (c) {
    if (!csActive_(c)) return;
    var st = csStart_(c); if (!st) return; st = st.getTime();
    if (st < nowMs - 3600e3 || st > nowMs + 2 * 864e5) return;
    want[c.id] = 1;
    var k = 'cse:' + c.id, cur = null; try { cur = JSON.parse(P.getProperty(k) || ''); } catch (e) {}
    var title = '[상담] ' + c.name + (c.type ? ' · ' + c.type : '') + (c.time ? '' : ' (시간 미정)'), desc = (c.grade ? c.grade + '\n' : '') + (c.memo || '');
    if (cur && cur.eid) {
      var ev = null; try { ev = cal.getEventById(cur.eid); } catch (e) {}
      if (ev) { if (cur.st !== st) { ev.setTime(new Date(st), new Date(st + 30 * 60e3)); P.setProperty(k, JSON.stringify({ eid: cur.eid, st: st })); } ev.setTitle(title); ev.setDescription(desc); return; }
    }
    var e = cal.createEvent(title, new Date(st), new Date(st + 30 * 60e3), { description: desc });
    e.removeAllReminders(); e.addPopupReminder(1440); e.addPopupReminder(180); e.addPopupReminder(60);
    P.setProperty(k, JSON.stringify({ eid: e.getId(), st: st }));
  });
  var all = P.getProperties();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('cse:') !== 0 || want[k.slice(4)]) return;
    try { var cur = JSON.parse(all[k]); var ev = cal.getEventById(cur.eid); if (ev) ev.deleteEvent(); } catch (e) {}
    P.deleteProperty(k);
  });
}

/* 메일 버튼이 여는 확인 페이지 (눌러야 실행되므로 메일 보안 검사기가 링크를 열어도 안전) */
function csPage_(e) {
  var p = e.parameter || {}, id = String(p.id || ''), a = String(p.a || ''), sig = String(p.sig || '');
  var ok = (a === 'snooze' || a === 'end') && same_(csSig_(id + '|' + a), sig);
  var html = '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><body style="font-family:sans-serif;text-align:center;padding:40px 16px">' +
    (ok ? '<h2>' + (a === 'end' ? '이 상담의 알림을 종료할까요?' : '1시간 전에만 알려 드릴까요?') + '</h2><p id="m" style="color:#12705F;min-height:1.5em"></p>' +
      '<button id="b" style="font-size:18px;padding:12px 28px;border:0;border-radius:10px;background:#12705F;color:#fff">' + (a === 'end' ? '알림 종료' : '1시간 이내 재알림') + '</button>' +
      '<script>var d=' + JSON.stringify({ id: id, a: a, sig: sig }).replace(/</g, '\\u003c') + ';document.getElementById("b").onclick=function(){this.disabled=true;google.script.run.withSuccessHandler(function(m){document.getElementById("m").textContent=m;document.getElementById("b").style.display="none"}).withFailureHandler(function(x){document.getElementById("m").textContent=x.message||"실패했습니다";document.getElementById("b").disabled=false}).csAct(d.id,d.a,d.sig)}</script>'
      : '<h2>링크가 올바르지 않습니다</h2>');
  return HtmlService.createHtmlOutput(html).setTitle('상담 알림').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
/* 서명이 맞는 요청만 처리 (웹에서 직접 불러도 서명 없이는 거절) */
function csAct(id, a, sig) {
  id = String(id || ''); a = String(a || '');
  if (!((a === 'snooze' || a === 'end') && same_(csSig_(id + '|' + a), String(sig || '')))) throw new Error('링크가 올바르지 않습니다');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var rows = readCol_('consults'), c = null;
    rows.forEach(function (r) { if (r.id === id) c = r; });
    if (!c) return '이미 지워졌거나 없는 상담입니다';
    if (a === 'end') c.ntEnd = true; else c.ntSnooze = true;
    writeCol_('consults', rows); SpreadsheetApp.flush(); bump_();
    if (a === 'end') { try { csCalSync_(rows, PropertiesService.getScriptProperties()); } catch (e) {} return '이 상담의 알림을 종료했습니다. 이 창은 닫아도 됩니다.'; }
    return '상담 1시간 전에만 알려 드립니다. 이 창은 닫아도 됩니다.';
  } finally { lock.releaseLock(); }
}

/* 시트 메뉴 */
function csInstall() {
  ownerOnly_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'consultNotify') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('consultNotify').timeBased().everyMinutes(10).create();
  CalendarApp.getDefaultCalendar(); MailApp.getRemainingDailyQuota();
  consultNotify();
  SpreadsheetApp.getActive().toast('상담 알림을 켰습니다. 10분마다 확인해 하루 전·3시간 전·1시간 전에 메일·캘린더로 알려 드립니다.');
}
function csUninstall() {
  ownerOnly_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'consultNotify') ScriptApp.deleteTrigger(t); });
  SpreadsheetApp.getActive().toast('상담 알림(메일·캘린더)을 껐습니다.');
}

/* 받는 메일: 원장님 계정 + 메뉴 '상담 알림 받는 메일 설정'에 적은 주소 (주소는 스크립트 속성에만 저장, 코드·깃허브에 남지 않음) */
function csRecipients_() {
  var me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(), out = me ? [me] : [];
  String(PropertiesService.getScriptProperties().getProperty('csMails') || '').split(/[,\s;]+/).forEach(function (x) {
    x = x.trim().toLowerCase();
    if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x) && out.indexOf(x) < 0) out.push(x);
  });
  return out;
}
function csSetMails() {
  ownerOnly_();
  var ui = SpreadsheetApp.getUi(), P = PropertiesService.getScriptProperties();
  var r = ui.prompt('상담 알림 받는 메일', '원장님 메일 외에 알림을 같이 받을 메일 주소를 쉼표로 구분해 적어 주세요. (비워 두면 원장님만 받습니다)\n\n현재 추가된 주소: ' + (P.getProperty('csMails') || '없음') + '\n\n알림 메일에는 학생 이름과 상담 메모가 들어갑니다. 꼭 필요한 분만 넣으세요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var list = String(r.getResponseText() || '').split(/[,\s;]+/).map(function (x) { return x.trim(); }).filter(String);
  var bad = list.filter(function (x) { return !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x); });
  if (bad.length) { ui.alert('메일 주소 형식이 올바르지 않습니다: ' + bad.join(', ')); return; }
  P.setProperty('csMails', list.join(','));
  SpreadsheetApp.getActive().toast('받는 메일을 저장했습니다: ' + csRecipients_().join(', '));
}
function csTestMail() {
  ownerOnly_();
  var to = csRecipients_().join(',');
  MailApp.sendEmail({ to: to, name: 'STATUS BOARD', subject: '[상담 알림 시험] 알림 메일이 이렇게 옵니다',
    htmlBody: '<div style="font-family:sans-serif"><p>상담 알림 시험 메일입니다. 실제 알림은 상담마다 하루 전, 3시간 전, 1시간 전에 옵니다.</p><div style="border:1px solid #cfe3dc;border-radius:10px;padding:12px"><b>예) 2026-12-08 15:00</b> · 홍길동 (초3) · 학습상담</div></div>' });
  SpreadsheetApp.getActive().toast('시험 메일을 보냈습니다: ' + to + ' (스팸함도 확인해 주세요)');
}
