
/* ══════════ 2026-12-22 추가 (4): 실패 메일 알림 (notifyError_) + handle_ 재정의 ══════════
   · 편집기 코드 맨 끝(현재 v5 = Code.gs + 추가 (1)~(3))에 이 파일을 그대로 이어 붙여 저장하면
     아래 handle_ 이 기존 정의를 덮어쓴다(같은 이름 뒤 선언 우선).
   · 정상 동작·검증 실패(ok:false 반환)에는 절대 메일을 보내지 않는다.
     주요 read/write 핸들러에서 실제 예외가 났을 때만 handle_ 의 catch 가 notifyError_(action, err) 를 부른다.
   · 받는 사람: goeuna86@gmail.com (기록용 이중 안전망 / 실제 주 알림은 피클 채팅).
   · 같은 오류(위치+메시지 앞부분)는 6시간 동안 다시 모으지 않는다(CacheService + PropertiesService).
   · 밤 00:00~07:59 KST 에 생긴 오류는 바로 보내지 않고 Script Properties 에 모아 두었다가
     08:00 이후 첫 요청(flushQueuedErrors_)이나 다음 daytime 오류 때 한 통으로 보낸다.
   · ⚠ MailApp 은 Apps Script OAuth 스코프 https://www.googleapis.com/auth/script.send_mail 을 추가로 요구한다.
     편집기에서 한 번 권한 승인한 뒤 새 버전으로 배포해야 한다 — 배포 전에는 라이브 v5 /exec 가 그대로 동작한다.
     자세한 절차는 work/urbanstay-web/DEPLOY.md. */

var ERR_ALERT_TO = 'goeuna86@gmail.com';
var ERR_ALERT_TZ = 'Asia/Seoul';
var ERR_ALERT_COOLDOWN_SEC = 6 * 60 * 60;
var ERR_ALERT_QUIET_END_HOUR = 8;             // KST 00:00~07:59 는 모아 두기
var ERR_ALERT_PROP = 'ERR_ALERT_STATE_V1';    // {sig: timestampMs} 6시간 쿨다운 기록
var ERR_ALERT_QUEUE_PROP = 'ERR_ALERT_QUEUE_V1'; // [{at, where, message}] 보내기 대기
var ERR_ALERT_ACTIONS = [
  'load', 'refresh', 'extra', 'saveSettings',
  'addReservation', 'setClean', 'setDeposit', 'setRent',
  'addExpense', 'updateExpense', 'deleteExpense'
];

/** 같은 오류인지 가르는 짧은 서명(위치 + 메시지 앞부분). */
function errAlertSig_(where, message) {
  var s = String(where || 'unknown') + '|' + String(message || '').slice(0, 160);
  var h = 5381;
  for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  return 'e' + (h >>> 0).toString(36);
}

function errAlertQuietNow_() {
  var hour = Number(Utilities.formatDate(new Date(), ERR_ALERT_TZ, 'HH'));
  return isFinite(hour) && hour < ERR_ALERT_QUIET_END_HOUR;
}

function readErrorQueue_() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(ERR_ALERT_QUEUE_PROP);
    var arr = raw ? JSON.parse(raw) : [];
    return (arr && arr.length) ? arr : [];
  } catch (e) { return []; }
}

function writeErrorQueue_(items) {
  try {
    PropertiesService.getScriptProperties().setProperty(ERR_ALERT_QUEUE_PROP, JSON.stringify(items || []));
  } catch (e) { /* ignore */ }
}

function sendErrorAlertMail_(items) {
  var subject = (items.length === 1)
    ? '[어반스테이 운영보드] 오류 알림 · ' + items[0].where
    : '[어반스테이 운영보드] 오류 알림 ' + items.length + '건';
  var lines = ['어반스테이 운영보드 웹 서버에서 오류가 발생했어요.', ''];
  for (var i = 0; i < items.length; i++) {
    lines.push('· 시각: ' + items[i].at + ' (KST)');
    lines.push('· 위치: ' + items[i].where);
    lines.push('· 오류: ' + String(items[i].message || '').slice(0, 500));
    lines.push('');
  }
  lines.push('같은 오류는 6시간 동안 다시 모으지 않아요. 정상 동작 때는 이 메일이 오지 않아요.');
  lines.push('밤 00:00~07:59 KST 에 생긴 오류는 08:00 이후에 모아서 보내요.');
  MailApp.sendEmail(ERR_ALERT_TO, subject, lines.join('\n'));
}

/** 모아 둔 오류를 08:00 이후에 한 통으로 보낸다. 보낸 뒤에만 대기열을 비운다. */
function flushQueuedErrors_() {
  try {
    var items = readErrorQueue_();
    if (!items.length) return { sent: false };
    if (errAlertQuietNow_()) return { sent: false, queued: items.length };
    sendErrorAlertMail_(items);
    writeErrorQueue_([]);
    return { sent: true, count: items.length };
  } catch (e) {
    return { sent: false, error: String((e && e.message) || e) };
  }
}

/**
 * 예외가 실제로 났을 때만 알림을 만든다.
 * - 같은 서명의 오류는 6시간 쿨다운(CacheService 우선, PropertiesService 로 캐시 만료 뒤에도 유지).
 * - 밤에는 대기열에 넣기만 하고, 낮에는 대기열+이번 오류를 한 통으로 보낸다.
 * - 메일 발송이 실패해도 원래 응답을 깨뜨리지 않도록 모든 예외를 삼킨다.
 */
function notifyError_(where, err) {
  try {
    var message = String((err && err.message) || err || 'unknown error');
    var sig = errAlertSig_(where, message);
    var now = Date.now();
    var cache = null;
    try { cache = CacheService.getScriptCache(); } catch (eCache) { cache = null; }
    var props = null;
    try { props = PropertiesService.getScriptProperties(); } catch (eProps) { props = null; }

    var last = 0;
    if (cache) {
      var hit = cache.get('err_alert_' + sig);
      if (hit) last = Number(hit) || 0;
    }
    var map = {};
    if (props) {
      try { map = JSON.parse(props.getProperty(ERR_ALERT_PROP) || '{}') || {}; } catch (eMap) { map = {}; }
      if (!last && map[sig]) last = Number(map[sig]) || 0;
    }
    if (last && (now - last) < ERR_ALERT_COOLDOWN_SEC * 1000) return { sent: false, throttled: true, sig: sig };

    // 쿨다운을 먼저 기록해 동시 요청 중복 발송도 막는다.
    if (cache) { try { cache.put('err_alert_' + sig, String(now), ERR_ALERT_COOLDOWN_SEC); } catch (eC2) { /* ignore */ } }
    if (props) {
      map[sig] = now;
      var keep = {};
      var keys = Object.keys(map);
      for (var i = 0; i < keys.length; i++) {
        if (now - Number(map[keys[i]] || 0) < 48 * 3600 * 1000) keep[keys[i]] = map[keys[i]];
      }
      try { props.setProperty(ERR_ALERT_PROP, JSON.stringify(keep)); } catch (eP2) { /* ignore */ }
    }

    var item = {
      at: Utilities.formatDate(new Date(), ERR_ALERT_TZ, 'yyyy-MM-dd HH:mm'),
      where: String(where || 'unknown').slice(0, 60),
      message: message.slice(0, 500)
    };
    var queue = readErrorQueue_();
    queue.push(item);
    if (queue.length > 20) queue = queue.slice(queue.length - 20);
    writeErrorQueue_(queue);

    if (errAlertQuietNow_()) return { sent: false, queued: true, sig: sig };
    return flushQueuedErrors_();
  } catch (e) {
    return { sent: false, error: String((e && e.message) || e) };
  }
}

/* 이어 붙인 handle_: 주요 read/write 핸들러의 실제 예외만 notifyError_ 로 알리고, 응답 형식은 그대로 */
function handle_(p) {
  var action = String((p && p.action) || '');
  try {
    if (action === 'ping') {
      flushQueuedErrors_();   // 08:00 이후 ping 이면 밤사이 모아 둔 오류 메일을 보낸다(대기열이 없으면 즉시 끝)
      return out_({ ok: true, pong: true, time: new Date().toISOString() });
    }
    if (action === 'login') return out_(login_(p));

    if (!authorized_(p.token)) return out_({ ok: false, error: 'unauthorized' });
    flushQueuedErrors_();   // 08:00 이후 첫 요청에서 밤사이 모아 둔 오류 메일을 보낸다(대기열이 없으면 즉시 끝)

    if (action === 'load' || action === 'refresh') {
      var data = fetchBoard_(action === 'refresh');
      return out_(respondData_(data));
    }
    if (action === 'extra') {
      var all = fetchBoard_(false);
      return out_(respondExtra_(all));
    }
    if (action === 'settings') return out_({ ok: true, settings: getSettings_() });
    if (action === 'saveSettings') return out_(saveSettings_(p));
    if (action === 'addReservation') return out_(addReservation_(p));
    if (action === 'setClean') return out_(setClean_(p));
    if (action === 'setDeposit') return out_(setDeposit_(p));
    if (action === 'setRent') return out_(setRent_(p));
    if (action === 'addExpense') return out_(addExpense_(p));
    if (action === 'updateExpense') return out_(updateExpense_(p));
    if (action === 'deleteExpense') return out_(deleteExpense_(p));
    return out_({ ok: false, error: 'bad_action' });
  } catch (err) {
    if (ERR_ALERT_ACTIONS.indexOf(action) >= 0) notifyError_(action, err);
    return out_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  }
}
