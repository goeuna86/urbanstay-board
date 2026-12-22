

/* ══════════ 2026-12-22 추가: 보증금·월세 원탭 처리 (handle_·_parse_deposits 재정의 + 새 함수) ══════════ */
function handle_(p) {
  try {
    var action = String(p.action || '');
    if (action === 'ping') return out_({ ok: true, pong: true, time: new Date().toISOString() });
    if (action === 'login') return out_(login_(p));

    if (!authorized_(p.token)) return out_({ ok: false, error: 'unauthorized' });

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
    return out_({ ok: false, error: 'bad_action' });
  } catch (err) {
    return out_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  }
}

function _parse_deposits(rows) {
  var out = [];
  for (var i = 1; i < (rows || []).length; i++) {
    var r = (rows[i] || []).slice();
    while (r.length < 12) r.push('');
    if (!_s(r[0]) && !_s(r[1])) continue;
    out.push({
      row: i + 1,
      room: _s(r[0]), name: _s(r[1]),
      init: Math.round(_num(r[2])), new: Math.round(_num(r[3])),
      retDate: _fmt_date(r[4]), retAmt: Math.round(_num(r[5])),
      deduct: Math.round(_num(r[6])), bal: Math.round(_num(r[7])),
      state: _s(r[8]), cleanFee: Math.round(_num(r[9])),
      expect: Math.round(_num(r[10])), reason: _s(r[11])
    });
  }
  return out;
}

/* ══════════ 시트 쓰기: 보증금 수령·반납 되돌리기 · 월세 입금·되돌리기 ══════════ */

/** `어반 실제 입금`에서 A·B·C·D·G가 모두 빈 첫 행(2~maxRow)을 찾는다. 수식(존재하면 결과 "")은 빈 값으로 본다. */
function findLedgerEmptyRow_(sh, maxRow) {
  var scanTo = Math.min(Math.max(maxRow, 99), 400);
  var last = sh.getLastRow();
  if (last + 10 > scanTo) scanTo = Math.min(last + 10, 400);
  if (scanTo > maxRow) scanTo = maxRow;
  var vals = sh.getRange(2, 1, scanTo - 1, 9).getDisplayValues();
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i] || [];
    var a = String(row[0] == null ? '' : row[0]).trim();
    var b = String(row[1] == null ? '' : row[1]).trim();
    var c = String(row[2] == null ? '' : row[2]).trim();
    var d = String(row[3] == null ? '' : row[3]).trim();
    var g = String(row[6] == null ? '' : row[6]).trim();
    if (!a && !b && !c && !d && !g) return i + 2;
  }
  return -1;
}

/** 입금원장(`어반 실제 입금`)에서 같은 호실·이름의 보증금(G>0) 또는 월세(D>0, I=대상월) 행을 찾는다. */
function _ledgerHits_(dispRows, room, name, month, kind) {
  var hits = [];
  for (var i = 0; i < dispRows.length; i++) {
    var r = dispRows[i] || [];
    var idx = i + 2;
    var b = _s(r[1]);
    var c = _s(r[2]);
    if (!b && !c) continue;
    var roomOk = (b === room) || (_num(room) > 0 && _num(b) === _num(room));
    if (!roomOk || c !== name) continue;
    if (kind === 'deposit') {
      if (_num(r[6]) > 0) {
        hits.push({ row: idx, amount: Math.round(_num(r[6])), date: _fmt_date(r[0]), memo: _s(r[5]) });
      }
    } else {
      if (_num(r[3]) > 0 && _fmt_month(r[8]) === month) {
        hits.push({ row: idx, amount: Math.round(_num(r[3])), date: _fmt_date(r[0]), memo: _s(r[5]) });
      }
    }
  }
  return hits;
}

/** 입금원장 한 행을 비운다 (H열 총수령액 수식은 남긴다). */
function clearLedgerRow_(sh, r) {
  sh.getRange(r, 1, 1, 7).setValues([['', '', '', '', '', '', '']]);
  sh.getRange(r, 9).setValue('');
}

function setDeposit_(p) {
  var op = String(p.op || '');
  if (['received', 'unreceive', 'returned', 'unreturn'].indexOf(op) < 0) return { ok: false, error: 'bad_op' };
  var row = Number(p.row || 0);
  if (!(row >= 2 && row <= 60)) return { ok: false, error: 'not_found' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy' };
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var tz = ss.getSpreadsheetTimeZone() || TZ_FALLBACK;
    _TZ = tz;
    var sh = ss.getSheetByName('보증금 관리');
    var led = ss.getSheetByName('어반 실제 입금');
    if (!sh || !led) return { ok: false, error: 'sheet_not_found' };

    var roomRaw = sh.getRange(row, 1).getValue();
    var room = _s(roomRaw);
    var name = _s(sh.getRange(row, 2).getDisplayValue());
    if (!room || !name) return { ok: false, error: 'empty_row' };

    var disp = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
    var init = Math.round(_num(disp[2]));
    var newAmt = Math.round(_num(disp[3]));
    var retDate = _fmt_date(disp[4]);
    var retAmt = Math.round(_num(disp[5]));
    var deduct = Math.round(_num(disp[6]));
    var bal = Math.round(_num(disp[7]));
    var state = _s(disp[8]);
    var expect = Math.round(_num(disp[10]));
    var reasonOld = _s(disp[11]);

    if (op === 'received') {
      if (retDate) return { ok: false, error: 'already_returned' };
      if (state.indexOf('보관') >= 0 || bal > 0) return { ok: false, error: 'already_held' };
      var amount = clampInt_(p.amount, 0, 100000000);
      if (amount <= 0) return { ok: false, error: 'amount_required' };
      var date = isIsoDate_(p.date) ? String(p.date) : todayIso_(tz);
      var memo = cleanText_(p.memo, 200) || '보증금';
      var r = findLedgerEmptyRow_(led, 99);
      if (r < 0) return { ok: false, error: 'no_empty_row' };
      copyFormatFromAbove_(led, r, 9);
      led.getRange(r, 1, 1, 7).setValues([[parseIsoDate_(date, tz), roomRaw, name, '', '계좌이체', memo, amount]]);
      led.getRange(r, 9).setValue('');
      SpreadsheetApp.flush();
      cacheClear_();
      return { ok: true, op: 'received', row: row, ledgerRow: r, room: room, name: name, amount: amount, date: date };
    }

    if (op === 'unreceive') {
      if (retDate) return { ok: false, error: 'already_returned' };
      if (newAmt <= 0) return { ok: false, error: 'nothing_to_cancel' };
      var hits = _ledgerHits_(led.getRange(2, 1, 98, 9).getDisplayValues(), room, name, '', 'deposit');
      if (!hits.length) return { ok: false, error: 'nothing_to_cancel' };
      var removed = 0;
      for (var i = 0; i < hits.length; i++) { removed += hits[i].amount; clearLedgerRow_(led, hits[i].row); }
      SpreadsheetApp.flush();
      cacheClear_();
      var afterU = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
      return { ok: true, op: 'unreceive', row: row, removed: hits.length, removedAmount: removed, keptInit: init, bal: Math.round(_num(afterU[7])), state: _s(afterU[8]) };
    }

    if (op === 'returned') {
      if (retDate) return { ok: false, error: 'already_returned' };
      if (bal <= 0) return { ok: false, error: 'nothing_to_return' };
      var date2 = isIsoDate_(p.date) ? String(p.date) : todayIso_(tz);
      var hasAmt = p.amount !== undefined && p.amount !== null && p.amount !== '';
      var hasDed = p.deduct !== undefined && p.deduct !== null && p.deduct !== '';
      var retAmt2, ded2;
      if (hasAmt) {
        retAmt2 = clampInt_(p.amount, 0, 100000000);
        ded2 = hasDed ? clampInt_(p.deduct, 0, 100000000) : Math.max(0, bal - retAmt2);
      } else {
        ded2 = hasDed ? clampInt_(p.deduct, 0, 100000000) : Math.max(0, bal - expect);
        retAmt2 = Math.max(0, bal - ded2);
      }
      if (retAmt2 + ded2 > bal) return { ok: false, error: 'over_balance' };
      var reason = (p.reason !== undefined && p.reason !== null) ? cleanText_(p.reason, 500) : reasonOld;
      sh.getRange(row, 5).setValue(parseIsoDate_(date2, tz));
      sh.getRange(row, 6).setValue(retAmt2);
      sh.getRange(row, 7).setValue(ded2);
      sh.getRange(row, 12).setValue(reason);
      SpreadsheetApp.flush();
      cacheClear_();
      var afterR = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
      return { ok: true, op: 'returned', row: row, retDate: date2, retAmt: retAmt2, deduct: ded2, bal: Math.round(_num(afterR[7])), state: _s(afterR[8]), reason: reason };
    }

    if (op === 'unreturn') {
      if (!retDate) return { ok: false, error: 'not_returned' };
      sh.getRange(row, 5, 1, 3).setValues([['', '', '']]);
      sh.getRange(row, 12).setValue('');
      SpreadsheetApp.flush();
      cacheClear_();
      var afterN = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
      return { ok: true, op: 'unreturn', row: row, prevDate: retDate, prevRetAmt: retAmt, prevDeduct: deduct, prevReason: reasonOld, bal: Math.round(_num(afterN[7])), state: _s(afterN[8]) };
    }
    return { ok: false, error: 'bad_op' };
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}

function setRent_(p) {
  var op = String(p.op || '');
  if (op !== 'paid' && op !== 'unpaid') return { ok: false, error: 'bad_op' };
  var row = Number(p.row || 0);
  if (!(row >= 2 && row <= 1000)) return { ok: false, error: 'not_found' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy' };
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var tz = ss.getSpreadsheetTimeZone() || TZ_FALLBACK;
    _TZ = tz;
    var sh = ss.getSheetByName('월세 관리');
    var led = ss.getSheetByName('어반 실제 입금');
    if (!sh || !led) return { ok: false, error: 'sheet_not_found' };

    var disp = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
    var room = _s(disp[0]);
    var name = _s(disp[1]);
    if (!room || !name) return { ok: false, error: 'empty_row' };
    var monthVal = sh.getRange(row, 3).getValue();
    var month = (monthVal instanceof Date) ? Utilities.formatDate(monthVal, tz, 'yyyy-MM') : _fmt_month(monthVal || disp[2]);
    if (!/^\d{4}-\d{2}$/.test(month)) return { ok: false, error: 'bad_month' };
    var dueAmt = Math.round(_num(disp[4]));
    var paidK = Math.round(_num(disp[10]));
    var state = _s(disp[11]) || _s(disp[8]);
    var isPaid = state.indexOf('완료') >= 0 && state.indexOf('미완료') < 0;

    if (op === 'paid') {
      if (isPaid) return { ok: false, error: 'already_paid' };
      var remain = Math.max(0, dueAmt - paidK);
      var useAmt = (p.amount !== undefined && p.amount !== null && p.amount !== '') ? p.amount : remain;
      var amount = clampInt_(useAmt, 0, 100000000);
      if (amount <= 0) return { ok: false, error: 'amount_required' };
      var date = isIsoDate_(p.date) ? String(p.date) : todayIso_(tz);
      var memo = cleanText_(p.memo, 200) || (Number(month.slice(5)) + '월 월세');
      var r = findLedgerEmptyRow_(led, 99);
      if (r < 0) return { ok: false, error: 'no_empty_row' };
      copyFormatFromAbove_(led, r, 9);
      led.getRange(r, 1, 1, 7).setValues([[parseIsoDate_(date, tz), room, name, amount, '계좌이체', memo, '']]);
      led.getRange(r, 9).setValue(month);
      SpreadsheetApp.flush();
      cacheClear_();
      var afterP = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
      return { ok: true, op: 'paid', row: row, ledgerRow: r, room: room, name: name, month: month, amount: amount, date: date, state: _s(afterP[11]) || _s(afterP[8]), paidAmt: Math.round(_num(afterP[6])) };
    }

    if (op === 'unpaid') {
      if (!isPaid) return { ok: false, error: 'not_paid' };
      var hits = _ledgerHits_(led.getRange(2, 1, 98, 9).getDisplayValues(), room, name, month, 'rent');
      if (!hits.length) return { ok: false, error: 'nothing_to_remove' };
      var removed = 0;
      for (var i = 0; i < hits.length; i++) { removed += hits[i].amount; clearLedgerRow_(led, hits[i].row); }
      SpreadsheetApp.flush();
      cacheClear_();
      var afterU = sh.getRange(row, 1, 1, 12).getDisplayValues()[0];
      return { ok: true, op: 'unpaid', row: row, removed: hits.length, removedAmount: removed, state: _s(afterU[11]) || _s(afterU[8]), paidAmt: Math.round(_num(afterU[6])) };
    }
    return { ok: false, error: 'bad_op' };
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}

