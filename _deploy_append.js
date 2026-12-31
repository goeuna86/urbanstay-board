
/* 2026-12-31 추가 (6): 예약 상세 「호실 변경」 — 예약원장 A 방 · K 메모 · 달력 라벨 수식 이동 (moveBooking)
   Code.gs 의 같은 섹션·handle_ 라우팅과 동일한 내용이다. 편집기 코드 맨 끝에 이어 붙인다. */

/* ══════════ 예약 상세: 호실 이동 (예약원장 A 방 · K 메모 · 달력 라벨 수식) ══════════ */
/* 예약원장 한 행의 A(방)를 새 호실로 바꾸고, 달력 탭의 라벨 수식을 새 호실 행의 같은 날짜 칸으로 옮긴다.
   - 단기: 입실일 칸 1칸(표준 라벨 수식)만 옮긴다. 장기·월세이체·28박 이상: 입실일~퇴실일 칸 전체(이름만).
   - 원래 호실 행에 있던 그 라벨 수식은 지운다. 청소·운영 대시보드·W열(중복 예약 경고)은 시트 수식이 자동 반영.
   - 새 호실에 같은 기간으로 겹치는 투숙·정산완료 예약이 있으면 room_conflict 로 거절한다(force:true 면 그래도 이동). */
var MOVE_LAST_ROW = 1000;
var MOVE_CAL_ROOM_OFFSET = 24;   // 달력 도우미 행 = 호실 행(4~23) + 24 (28~47)
var MOVE_CAL_TEMPLATE = "=IF(__COL____HELP__=0,\"\",IF(OR(INDEX('예약원장'!$F$1:$F$300,__COL____HELP__)=\"장기\",INDEX('예약원장'!$G$1:$G$300,__COL____HELP__)=\"월세이체\",AND(INDEX('예약원장'!$E$1:$E$300,__COL____HELP__)=\"투숙\",ISNUMBER(INDEX('예약원장'!$C$1:$C$300,__COL____HELP__)),ISNUMBER(INDEX('예약원장'!$D$1:$D$300,__COL____HELP__)),INDEX('예약원장'!$D$1:$D$300,__COL____HELP__)-INDEX('예약원장'!$C$1:$C$300,__COL____HELP__)>=27)),INDEX('예약원장'!$B$1:$B$300,__COL____HELP__),IF(OR(COLUMN()=3,INDEX('예약원장'!$C$1:$C$300,__COL____HELP__)=__COL__$3),IF(OR(INDEX('예약원장'!$F$1:$F$300,__COL____HELP__)=\"단기\",INDEX('예약원장'!$G$1:$G$300,__COL____HELP__)=\"에어비앤비\",INDEX('예약원장'!$G$1:$G$300,__COL____HELP__)=\"삼삼엠투\"),INDEX('예약원장'!$B$1:$B$300,__COL____HELP__)&IF(ISNUMBER(INDEX('예약원장'!$D$1:$D$300,__COL____HELP__)),\" ~\"&MONTH(INDEX('예약원장'!$D$1:$D$300,__COL____HELP__))&\"/\"&DAY(INDEX('예약원장'!$D$1:$D$300,__COL____HELP__)),\"\")&IF(AND(ISNUMBER(INDEX('예약원장'!$H$1:$H$300,__COL____HELP__)),INDEX('예약원장'!$H$1:$H$300,__COL____HELP__)>0),\" \"&TEXT(INDEX('예약원장'!$H$1:$H$300,__COL____HELP__),\"#,##0\"),\"\"),INDEX('예약원장'!$B$1:$B$300,__COL____HELP__)),\"\")))";

function moveColLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function moveDayNum_(iso) {
  var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return NaN;
  return Math.round(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000);
}

/** 달력 탭 A열에서 호실 번호가 있는 행(4~23)을 찾는다. */
function moveRoomRow_(cal, room) {
  var n = ROOMS.length;
  var vals = cal.getRange(4, 1, n, 1).getDisplayValues();
  var want = String(room);
  for (var i = 0; i < n; i++) {
    if (_s(vals[i][0]) === want) return 4 + i;
  }
  return -1;
}

/** 이 예약이 달력에 차지하는 칸(첫 칸~끝 칸)을 옮기는 표준 라벨 수식으로 만든다. */
function moveLabelFormula_(colLetters, dstHelper, srcFormula, srcHelper) {
  if (srcFormula) {
    var from = colLetters + String(srcHelper);
    if (srcFormula.indexOf(from) >= 0) return srcFormula.split(from).join(colLetters + String(dstHelper));
  }
  return MOVE_CAL_TEMPLATE.split('__COL____HELP__').join(colLetters + String(dstHelper)).split('__COL__$3').join(colLetters + '$3');
}

function moveBooking_(p) {
  var row = Math.round(_num(p && p.row));
  if (!(row >= 2 && row <= MOVE_LAST_ROW)) return { ok: false, error: 'not_found' };
  var newRoom = _s(p && p.newRoom);
  if (!newRoom || ROOMS.indexOf(newRoom) < 0) return { ok: false, error: 'bad_room' };
  var force = !!(p && (p.force === true || p.force === '1' || p.force === 'true'));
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
    var curRoom = _s(chk.room);
    if (curRoom === newRoom) return { ok: false, error: 'same_room' };
    var curRowVals = sh.getRange(row, 1, 1, 16).getDisplayValues()[0] || [];
    var status = _s(curRowVals[4]);
    var kind = _s(curRowVals[5]);
    var channel = _s(curRowVals[6]);
    var ci = chk.ci, co = chk.co;

    // 1) 새 호실 겹침 확인 — 원장 W열 '중복 예약 경고' 와 같은 규칙(투숙·정산완료, 월세이체는 퇴실일 +1일)
    var conflicts = [];
    if (isIsoDate_(ci)) {
      var myStart = moveDayNum_(ci);
      var myEnd = isIsoDate_(co) ? moveDayNum_(co) + (channel === '월세이체' ? 1 : 0) : Infinity;
      var all = sh.getRange(2, 1, 299, 16).getDisplayValues();
      for (var i = 0; i < all.length; i++) {
        var rr = all[i] || [];
        var rrow = i + 2;
        if (rrow === row) continue;
        if (_s(rr[0]) !== newRoom) continue;
        var st = _s(rr[4]);
        if (st !== '투숙' && st !== '정산완료') continue;
        var oci = _fmt_date(rr[2]);
        if (!isIsoDate_(oci)) continue;
        var oco = _fmt_date(rr[3]);
        var oStart = moveDayNum_(oci);
        var oEnd = isIsoDate_(oco) ? moveDayNum_(oco) + (_s(rr[6]) === '월세이체' ? 1 : 0) : Infinity;
        if (oStart < myEnd && oEnd > myStart) {
          conflicts.push({ row: rrow, guest: _s(rr[1]), ci: oci, co: oco, status: st });
        }
      }
    }
    if (conflicts.length && !force) return { ok: false, error: 'room_conflict', conflicts: conflicts };

    // 2) 예약원장 A열(방) — 호실 번호는 숫자로 저장(달력·청소·W열 수식이 숫자 비교)
    var roomNum = Number(newRoom);
    sh.getRange(row, 1).setValue(isFinite(roomNum) && String(roomNum) === newRoom ? roomNum : newRoom);

    // 3) 메모 K열에 이동 이력 한 줄 덧붙임
    var memo = _s(curRowVals[10]);
    var todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var stamp = todayIso.slice(5, 7) + '/' + todayIso.slice(8, 10) + ' ' + newRoom + '호 이동';
    var newMemo = memo ? (memo + ' / ' + stamp) : stamp;
    if (newMemo.length > 2000) newMemo = newMemo.slice(newMemo.length - 2000);
    sh.getRange(row, 11).setValue(newMemo);

    // 4) 달력 라벨 수식 옮기기
    var calInfo = { moved: 0, cleared: 0, skipped: '' };
    var cal = ss.getSheetByName('달력');
    if (!cal) calInfo.skipped = 'no_calendar';
    else if (status === '취소') calInfo.skipped = 'canceled';
    else if (!isIsoDate_(ci)) calInfo.skipped = 'no_checkin';
    else {
      var lastCol = cal.getLastColumn();
      var hdr = cal.getRange(3, 3, 1, lastCol - 2).getValues()[0];
      var colByIso = {};
      var firstIso = '';
      for (var h = 0; h < hdr.length; h++) {
        var hv = hdr[h];
        var iso = (hv instanceof Date && !isNaN(hv.getTime())) ? Utilities.formatDate(hv, tz, 'yyyy-MM-dd') : _fmt_date(hv);
        if (iso) { colByIso[iso] = 3 + h; if (!firstIso) firstIso = iso; }
      }
      var srcRow = moveRoomRow_(cal, curRoom);
      var dstRow = moveRoomRow_(cal, newRoom);
      if (srcRow < 0 || dstRow < 0) calInfo.skipped = 'room_row_missing';
      else {
        var ciCol = colByIso[ci] || 0;
        var coCol = isIsoDate_(co) ? (colByIso[co] || 0) : 0;
        var startCol = ciCol || (ci < firstIso ? 3 : 0);   // 달력 시작(12/1) 전 입실이면 첫 칸(C)에 라벨
        var endCol = coCol || lastCol;
        if (!startCol || endCol < startCol) calInfo.skipped = 'date_out_of_range';
        else {
          var isLong = (kind === '장기' || channel === '월세이체' ||
            (status === '투숙' && isIsoDate_(ci) && isIsoDate_(co) && (moveDayNum_(co) - moveDayNum_(ci)) >= 27));
          var srcHelper = srcRow + MOVE_CAL_ROOM_OFFSET;
          var dstHelper = dstRow + MOVE_CAL_ROOM_OFFSET;
          var spanW = endCol - startCol + 1;
          var srcFormulas = cal.getRange(srcRow, startCol, 1, spanW).getFormulas()[0];
          if (isLong) {
            var rowFormulas = [];
            for (var c = 0; c < spanW; c++) {
              rowFormulas.push(moveLabelFormula_(moveColLetter_(startCol + c), dstHelper, srcFormulas[c] || '', srcHelper));
            }
            cal.getRange(dstRow, startCol, 1, spanW).setFormulas([rowFormulas]);
            calInfo.moved = spanW;
            var anySrc = false;
            for (var c2 = 0; c2 < spanW; c2++) if (srcFormulas[c2]) { anySrc = true; break; }
            if (anySrc) { cal.getRange(srcRow, startCol, 1, spanW).clearContent(); calInfo.cleared = spanW; }
          } else {
            var c0 = ciCol || startCol;
            var sf0 = srcFormulas[c0 - startCol] || '';
            cal.getRange(dstRow, c0).setFormula(moveLabelFormula_(moveColLetter_(c0), dstHelper, sf0, srcHelper));
            calInfo.moved = 1;
            if (sf0) { cal.getRange(srcRow, c0).clearContent(); calInfo.cleared = 1; }
          }
        }
      }
    }

    SpreadsheetApp.flush();
    cacheClear_();
    var out = {
      ok: true, sheet: '예약원장', row: row,
      prevRoom: curRoom, room: newRoom,
      guest: chk.guest, ci: ci, co: co,
      calendar: calInfo
    };
    if (conflicts.length) out.conflicts = conflicts;
    return out;
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}

if (typeof ERR_ALERT_ACTIONS !== 'undefined' && ERR_ALERT_ACTIONS.indexOf('moveBooking') < 0) ERR_ALERT_ACTIONS.push('moveBooking');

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
    if (action === 'moveBooking') return out_(moveBooking_(p));
    return out_({ ok: false, error: 'bad_action' });
  } catch (err) {
    if (ERR_ALERT_ACTIONS.indexOf(action) >= 0) notifyError_(action, err);
    return out_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  }
}
