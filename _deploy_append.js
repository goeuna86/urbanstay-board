
/* ══════════ 2026-12-22 추가 (3): 지출 탭 직접 추가·수정·삭제 (addExpense / updateExpense / deleteExpense) ══════════
   편집기 코드 끝에 이어 붙여 저장하면 아래 handle_·fetchCore_ 가 기존 정의를 덮어쓴다(같은 이름 뒤 선언 우선). */

/* ══════════ 시트 쓰기: 지출 추가 · 수정 · 삭제 (시트 「지출」 A:H) ══════════ */
/* 열 구조: A 지출일(yyyy-mm-dd) · B 항목 · C 금액 · D 메모 · E 비용 구분 · F 사업장 · G 결제수단 · H 거래처
   선택지는 시트 「지출」 탭의 실제 데이터 유효성(드롭다운) 목록과 같다. */
var EXPENSE_CATS = ['월세', '관리비', '청소비', '물품 구매비', '수도세', '전기세', '가스비', '인터넷·통신비', '광고비', '수리·시설비', '보험료', '세금·공과금', '대출이자', '세무비', '기타'];
var EXPENSE_BIZ = ['동묘', '야탑', '어반', '공통'];
var EXPENSE_COSTS = ['고정비', '변동비'];
var EXPENSE_METHODS = ['계좌이체', '카드', '현금', '기타'];
var EXPENSE_LAST_ROW = 1000;

function readExpenseInput_(p) {
  var date = String((p && p.date) || '').trim();
  var category = cleanText_(p && p.category, 30);
  var amount = clampInt_(p && p.amount, 0, 100000000);
  var memo = cleanText_(p && p.memo, 500);
  var costType = cleanText_(p && p.costType, 10);
  var biz = cleanText_(p && p.biz, 10);
  var method = cleanText_(p && p.method, 20);
  var vendor = cleanText_(p && p.vendor, 80);
  if (!isIsoDate_(date)) return { error: 'bad_date' };
  if (EXPENSE_CATS.indexOf(category) < 0) return { error: 'bad_category' };
  if (!(amount > 0)) return { error: 'bad_amount' };
  if (EXPENSE_COSTS.indexOf(costType) < 0) return { error: 'bad_cost_type' };
  if (EXPENSE_BIZ.indexOf(biz) < 0) return { error: 'bad_biz' };
  if (method && EXPENSE_METHODS.indexOf(method) < 0) return { error: 'bad_method' };
  return { date: date, category: category, amount: amount, memo: memo, costType: costType, biz: biz, method: method, vendor: vendor };
}

/** 시트 「지출」의 마지막 데이터 행 다음(2~1000행)을 새 지출을 넣을 행으로 돌려준다. */
function findExpenseAppendRow_(sh) {
  var last = Math.max(sh.getLastRow(), 1);
  var scanTo = Math.min(Math.max(last + 5, 2), EXPENSE_LAST_ROW);
  var vals = sh.getRange(1, 1, scanTo, 8).getDisplayValues();
  var lastData = 1;
  for (var i = 1; i < vals.length; i++) {
    var row = vals[i] || [];
    for (var j = 0; j < 8; j++) {
      if (_s(row[j]) !== '') { lastData = i + 1; break; }
    }
  }
  var r = lastData + 1;
  return r <= EXPENSE_LAST_ROW ? r : -1;
}

function writeExpenseRow_(sh, row, v, tz) {
  sh.getRange(row, 1, 1, 8).setValues([[
    parseIsoDate_(v.date, tz), v.category, v.amount, v.memo, v.costType, v.biz, v.method, v.vendor
  ]]);
}

/** 수정·삭제 전에 그 행이 실제로 같은 지출인지 확인한다(화면이 낡은 사이 시트가 바뀌었으면 거절). */
function expenseRowCheck_(sh, row, p) {
  if (!(row >= 2 && row <= EXPENSE_LAST_ROW)) return { error: 'not_found' };
  var cur = sh.getRange(row, 1, 1, 8).getDisplayValues()[0] || [];
  var curDate = _fmt_date(cur[0]);
  var curCat = _s(cur[1]);
  var curAmt = Math.round(_num(cur[2]));
  if (!curDate && !curCat) return { error: 'empty_row' };
  var hasPrev = p && p.prevDate !== undefined && p.prevDate !== null && String(p.prevDate) !== '';
  if (hasPrev) {
    if (_fmt_date(p.prevDate) !== curDate || _s(p.prevCategory) !== curCat || Math.round(_num(p.prevAmount)) !== curAmt) {
      return { error: 'row_mismatch' };
    }
  }
  return { ok: true, date: curDate, category: curCat, amount: curAmt };
}

function addExpense_(p) {
  var v = readExpenseInput_(p);
  if (v.error) return { ok: false, error: v.error };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy' };
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var tz = ss.getSpreadsheetTimeZone() || TZ_FALLBACK;
    _TZ = tz;
    var sh = ss.getSheetByName('지출');
    if (!sh) return { ok: false, error: 'sheet_not_found' };
    var row = findExpenseAppendRow_(sh);
    if (row < 0) return { ok: false, error: 'no_empty_row' };
    writeExpenseRow_(sh, row, v, tz);
    SpreadsheetApp.flush();
    cacheClear_();
    return {
      ok: true, sheet: '지출', row: row,
      expense: { row: row, date: v.date, category: v.category, amount: v.amount, memo: v.memo, costType: v.costType, biz: v.biz, method: v.method, vendor: v.vendor }
    };
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}

function updateExpense_(p) {
  var row = Number((p && p.row) || 0);
  var v = readExpenseInput_(p);
  if (v.error) return { ok: false, error: v.error };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy' };
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var tz = ss.getSpreadsheetTimeZone() || TZ_FALLBACK;
    _TZ = tz;
    var sh = ss.getSheetByName('지출');
    if (!sh) return { ok: false, error: 'sheet_not_found' };
    var chk = expenseRowCheck_(sh, row, p);
    if (chk.error) return { ok: false, error: chk.error };
    writeExpenseRow_(sh, row, v, tz);
    SpreadsheetApp.flush();
    cacheClear_();
    return {
      ok: true, sheet: '지출', row: row,
      prev: { date: chk.date, category: chk.category, amount: chk.amount },
      expense: { row: row, date: v.date, category: v.category, amount: v.amount, memo: v.memo, costType: v.costType, biz: v.biz, method: v.method, vendor: v.vendor }
    };
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}

function deleteExpense_(p) {
  var row = Number((p && p.row) || 0);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'busy' };
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var tz = ss.getSpreadsheetTimeZone() || TZ_FALLBACK;
    _TZ = tz;
    var sh = ss.getSheetByName('지출');
    if (!sh) return { ok: false, error: 'sheet_not_found' };
    var chk = expenseRowCheck_(sh, row, p);
    if (chk.error) return { ok: false, error: chk.error };
    sh.getRange(row, 1, 1, 8).setValues([['', '', '', '', '', '', '', '']]);
    SpreadsheetApp.flush();
    cacheClear_();
    return { ok: true, sheet: '지출', row: row, deleted: { date: chk.date, category: chk.category, amount: chk.amount } };
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* ignore */ }
  }
}


/* 이어 붙인 handle_: addExpense · updateExpense · deleteExpense 라우팅 추가 */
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
    if (action === 'addExpense') return out_(addExpense_(p));
    if (action === 'updateExpense') return out_(updateExpense_(p));
    if (action === 'deleteExpense') return out_(deleteExpense_(p));
    return out_({ ok: false, error: 'bad_action' });
  } catch (err) {
    return out_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  }
}

/* 이어 붙인 fetchCore_: 지출 A1:H300 읽기 + 40건 제한 제거 */
function fetchCore_(ss) {
  var dRows = readDisp_(ss, '운영 대시보드', 'A1:F55');
  var rRows = readDisp_(ss, '예약원장', 'A1:Z120');
  var rentRows = readDisp_(ss, '월세 관리', 'A1:L120');
  var expRows = readDisp_(ss, '지출', 'A1:H300');
  var calNameRows = readVals_(ss, '달력', 'A3:OH23');
  var calStatRows = readDisp_(ss, '달력', 'A50:OH90');
  var pnlRows = readDisp_(ss, '월별 손익표', 'A1:G25');
  var integRows = readDisp_(ss, '통합 수입', 'A1:R20');

  var month = _fmt_month(_cell(dRows, 2, 4));
  var today = _fmt_date(_cell(dRows, 2, 2));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(today)) today = Utilities.formatDate(new Date(), _TZ, 'yyyy-MM-dd');

  var kpis = {
    totalRooms: Math.round(_num(_cell(dRows, 3, 2)) || 20),
    fullPrice: Math.round(_num(_cell(dRows, 3, 4))),
    usedRooms: Math.round(_num(_cell(dRows, 4, 2))),
    vacantRooms: Math.round(_num(_cell(dRows, 4, 4))),
    todayIn: Math.round(_num(_cell(dRows, 5, 2))),
    todayOut: Math.round(_num(_cell(dRows, 5, 4))),
    rentUnpaidCount: Math.round(_num(_cell(dRows, 7, 2))),
    cleanPending: Math.round(_num(_cell(dRows, 7, 4))),
    estSales: Math.round(_num(_cell(dRows, 8, 2))),
    estExpense: Math.round(_num(_cell(dRows, 8, 4))),
    estProfit: Math.round(_num(_cell(dRows, 9, 2))),
    estMargin: round1_(_num(_cell(dRows, 9, 4))),
    depositHeld: Math.round(_num(_cell(dRows, 49, 2))),
    month: month,
    stayu: {
      dongmyo: Math.round(_num(_cell(dRows, 52, 2))),
      yatap: Math.round(_num(_cell(dRows, 52, 3))),
      urban: Math.round(_num(_cell(dRows, 52, 4))),
      total: Math.round(_num(_cell(dRows, 52, 6))),
      profitTotal: Math.round(_num(_cell(dRows, 54, 6)))
    }
  };

  var roomStatus = [];
  for (var r = 13; r <= 32; r++) {
    var rm = _s(_cell(dRows, r, 1));
    if (rm) {
      roomStatus.push({
        room: rm,
        status: _s(_cell(dRows, r, 2)),
        price: Math.round(_num(_cell(dRows, r, 3))),
        vacantDays: _s(_cell(dRows, r, 4)),
        nextIn: _fmt_date(_cell(dRows, r, 5))
      });
    }
  }

  var reservations = [];
  for (var i = 1; i < rRows.length; i++) {
    var row = rRows[i] || [];
    var idx = i + 1;
    var rf = row.length > 0 ? row[0] : '';
    var guest = row.length > 1 ? row[1] : '';
    if (!_s(rf) || !_s(guest)) continue;
    reservations.push({
      row: idx,
      room: _s(rf),
      guest: _s(guest),
      ci: _fmt_date(row.length > 2 ? row[2] : ''),
      co: _fmt_date(row.length > 3 ? row[3] : ''),
      status: _s(row.length > 4 ? row[4] : ''),
      kind: _s(row.length > 5 ? row[5] : ''),
      channel: _s(row.length > 6 ? row[6] : ''),
      amount: Math.round(_num(row.length > 7 ? row[7] : 0)),
      deposit: Math.round(_num(row.length > 8 ? row[8] : 0)),
      paidDate: _fmt_date(row.length > 9 ? row[9] : ''),
      memo: _s(row.length > 10 ? row[10] : ''),
      cleanStatus: _s(row.length > 11 ? row[11] : ''),
      code: _s(row.length > 13 ? row[13] : ''),
      cleanDue: _fmt_date(row.length > 15 ? row[15] : ''),
      revStart: _fmt_date(row.length > 24 ? row[24] : ''),
      checkedIn: _s(row.length > 25 ? row[25] : '')
    });
  }

  var rents = [];
  for (var i2 = 1; i2 < rentRows.length; i2++) {
    var rw = rentRows[i2] || [];
    var room2 = rw.length > 0 ? rw[0] : '';
    var name2 = rw.length > 1 ? rw[1] : '';
    if (!_s(room2) || !_s(name2)) continue;
    rents.push({
      row: i2 + 1,
      room: _s(room2),
      name: _s(name2),
      month: _fmt_month(rw.length > 2 ? rw[2] : ''),
      dueDate: _fmt_date(rw.length > 3 ? rw[3] : ''),
      dueAmt: Math.round(_num(rw.length > 4 ? rw[4] : 0)),
      paidDate: _fmt_date(rw.length > 5 ? rw[5] : ''),
      paidAmt: Math.round(_num(rw.length > 6 ? rw[6] : 0)),
      method: _s(rw.length > 7 ? rw[7] : ''),
      state: _s(rw.length > 11 ? rw[11] : (rw.length > 8 ? rw[8] : '')),
      memo: _s(rw.length > 9 ? rw[9] : '')
    });
  }

  var expenses = [];
  for (var i3 = 1; i3 < expRows.length; i3++) {
    var er = expRows[i3] || [];
    var dt = er.length > 0 ? er[0] : '';
    var cat = er.length > 1 ? er[1] : '';
    if (!_s(dt) && !_s(cat)) continue;
    expenses.push({
      row: i3 + 1,
      date: _fmt_date(dt),
      category: _s(cat),
      amount: Math.round(_num(er.length > 2 ? er[2] : 0)),
      memo: _s(er.length > 3 ? er[3] : ''),
      costType: _s(er.length > 4 ? er[4] : ''),
      biz: _s(er.length > 5 ? er[5] : ''),
      method: _s(er.length > 6 ? er[6] : ''),
      vendor: _s(er.length > 7 ? er[7] : '')
    });
  }
  expenses.sort(function (a, b) { return a.date < b.date ? 1 : (a.date > b.date ? -1 : 0); });

  return {
    today: today,
    kpis: kpis,
    roomStatus: roomStatus,
    reservations: reservations,
    rents: rents,
    expenses: expenses,
    calendar: _parse_calendar(calNameRows, calStatRows),
    pnl: _parse_pnl(pnlRows),
    integrated: _parse_integrated(integRows)
  };
}
