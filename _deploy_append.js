
/* 2026-12-28 추가 (5): 예약 상세 「연장 · 금액 수정」 — 예약원장 D·H·J·K 저장 (updateBooking)
   Code.gs 의 같은 섹션·handle_ 라우팅과 동일한 내용이다. 편집기 코드 맨 끝에 이어 붙인다. */
/* ══════════ 예약 상세: 연장 · 금액 수정 (예약원장 D 퇴실일 · H 금액 · J 입금일 · K 메모) ══════════ */
/* 예약원장 열 구조: A 방 · B 이름 · C 입실일 · D 퇴실일 · E 상태 · F 유형 · G 채널 · H 금액 · I 보증금 · J 입금일 · K 메모
   M(정산월)·P(청소 예정일)는 수식이므로 건드리지 않고, 지정한 한 행의 D·H·J·K 네 칸만 바꾼다. */
var BOOKING_LAST_ROW = 1000;

function readBookingInput_(p) {
  var co = String((p && p.co) || '').trim();
  var paidDate = String((p && p.paidDate) || '').trim();
  var amount = Math.round(_num(p && p.amount));
  var memo = cleanText_(p && p.memo, 2000);
  if (co && !isIsoDate_(co)) return { error: 'bad_co' };
  if (paidDate && !isIsoDate_(paidDate)) return { error: 'bad_paid_date' };
  if (!(amount > 0) || amount > 1000000000) return { error: 'bad_amount' };
  return { co: co, paidDate: paidDate, amount: amount, memo: memo };
}

/** 수정 전에 그 행이 화면에서 보던 그 예약이 맞는지 확인한다(행이 밀렸거나 값이 바뀌었으면 거절). */
function bookingRowCheck_(sh, row, p) {
  if (!(row >= 2 && row <= BOOKING_LAST_ROW)) return { error: 'not_found' };
  var cur = sh.getRange(row, 1, 1, 16).getDisplayValues()[0] || [];
  var curRoom = _s(cur[0]);
  var curGuest = _s(cur[1]);
  if (!curRoom && !curGuest) return { error: 'empty_row' };
  var curCi = _fmt_date(cur[2]);
  var curCo = _fmt_date(cur[3]);
  var curAmt = Math.round(_num(cur[7]));
  var curPaid = _fmt_date(cur[9]);
  var room = _s(p && p.room);
  var guest = _s(p && p.guest);
  var ci = _fmt_date(p && p.ci);
  if (room && String(curRoom) !== String(room)) return { error: 'row_mismatch' };
  if (guest && curGuest !== guest) return { error: 'row_mismatch' };
  if (ci && curCi && ci !== curCi) return { error: 'row_mismatch' };
  if (p && p.prevCo !== undefined && _fmt_date(p.prevCo) !== curCo) return { error: 'row_mismatch' };
  if (p && p.prevAmount !== undefined && Math.round(_num(p.prevAmount)) !== curAmt) return { error: 'row_mismatch' };
  if (p && p.prevPaidDate !== undefined && _fmt_date(p.prevPaidDate) !== curPaid) return { error: 'row_mismatch' };
  return { ok: true, room: curRoom, guest: curGuest, ci: curCi, co: curCo, amount: curAmt, paidDate: curPaid };
}

function updateBooking_(p) {
  var v = readBookingInput_(p);
  if (v.error) return { ok: false, error: v.error };
  var row = Math.round(_num(p && p.row));
  if (!(row >= 2 && row <= BOOKING_LAST_ROW)) return { ok: false, error: 'not_found' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy' };
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var tz = ss.getSpreadsheetTimeZone() || TZ_FALLBACK;
    _TZ = tz;
    var sh = ss.getSheetByName('예약원장');
    if (!sh) return { ok: false, error: 'sheet_not_found' };
    var chk = bookingRowCheck_(sh, row, p);
    if (chk.error) return { ok: false, error: chk.error };
    if (!v.co && chk.co) return { ok: false, error: 'bad_co' };   // 퇴실일이 있던 예약은 빈 값으로 지울 수 없다
    sh.getRange(row, 4).setValue(v.co ? parseIsoDate_(v.co, tz) : '');       // D 퇴실일
    sh.getRange(row, 8).setValue(v.amount);                                   // H 금액
    sh.getRange(row, 10, 1, 2).setValues([[v.paidDate ? parseIsoDate_(v.paidDate, tz) : '', v.memo]]);  // J 입금일 · K 메모
    SpreadsheetApp.flush();
    cacheClear_();
    return {
      ok: true, sheet: '예약원장', row: row,
      prev: { co: chk.co, amount: chk.amount, paidDate: chk.paidDate },
      booking: { row: row, room: chk.room, guest: chk.guest, ci: chk.ci, co: v.co, amount: v.amount, paidDate: v.paidDate, memo: v.memo }
    };
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}

if (typeof ERR_ALERT_ACTIONS !== 'undefined' && ERR_ALERT_ACTIONS.indexOf('updateBooking') < 0) ERR_ALERT_ACTIONS.push('updateBooking');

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
    if (action === 'updateBooking') return out_(updateBooking_(p));
    return out_({ ok: false, error: 'bad_action' });
  } catch (err) {
    if (ERR_ALERT_ACTIONS.indexOf(action) >= 0) notifyError_(action, err);
    return out_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  }
}
