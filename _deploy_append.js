

/* ══════════ 2026-12-22 추가 (2): 월별 사업장별 손익 — 「통합 수입」 파싱 + fetchCore_에 integrated 추가 ══════════ */
function _parse_integrated(rows) {
  var out = [];
  if (!rows || rows.length < 2) return out;
  var pctOrNull_ = function (x) {
    var s = _s(x);
    if (!s) return null;
    var n = _num(s);
    return round1_(s.indexOf('%') >= 0 ? n : n * 100);
  };
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i] || [];
    var mm = _fmt_month(r.length > 0 ? r[0] : '');
    if (!/^\d{4}-\d{2}$/.test(mm)) continue;
    out.push({
      month: mm,
      dmSales: Math.round(_num(r.length > 1 ? r[1] : 0)),
      ytSales: Math.round(_num(r.length > 2 ? r[2] : 0)),
      urbanSales: Math.round(_num(r.length > 3 ? r[3] : 0)),
      totalSales: Math.round(_num(r.length > 4 ? r[4] : 0)),
      urbanExpense: Math.round(_num(r.length > 8 ? r[8] : 0)),
      dmExpense: Math.round(_num(r.length > 9 ? r[9] : 0)),
      ytExpense: Math.round(_num(r.length > 10 ? r[10] : 0)),
      totalProfit: Math.round(_num(r.length > 11 ? r[11] : 0)),
      dmMargin: r.length > 14 ? pctOrNull_(r[14]) : null,
      ytMargin: r.length > 15 ? pctOrNull_(r[15]) : null,
      totalMargin: r.length > 16 ? pctOrNull_(r[16]) : null,
      urbanUnpaidRent: Math.round(_num(r.length > 17 ? r[17] : 0)),
      note: _s(r.length > 7 ? r[7] : '')
    });
  }
  return out;
}

function fetchCore_(ss) {
  var dRows = readDisp_(ss, '운영 대시보드', 'A1:F55');
  var rRows = readDisp_(ss, '예약원장', 'A1:Z120');
  var rentRows = readDisp_(ss, '월세 관리', 'A1:L120');
  var expRows = readDisp_(ss, '지출', 'A1:H70');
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
    expenses: expenses.slice(0, 40),
    calendar: _parse_calendar(calNameRows, calStatRows),
    pnl: _parse_pnl(pnlRows),
    integrated: _parse_integrated(integRows)
  };
}
