

/* 2027-01-02 추가 (7): 달력 A열 호실 칸의 표시가 '304 경순'처럼 호실 번호 뒤에 이름이 붙어도(moveRoomRow_)
 * 호실 행을 찾도록 보정한다. 달력!A17 은 숫자 값 304 를 그대로 두고 셀 서식(0" 경순")만 바꾼 것이라
 * getDisplayValues() 는 '304 경순' 을 돌려준다 → 표시 문자열에서 호실 번호(앞 숫자 + 공백/끝)만 비교한다. */
function moveRoomRow_(cal, room) {
  var n = ROOMS.length;
  var vals = cal.getRange(4, 1, n, 1).getDisplayValues();
  var want = String(room);
  for (var i = 0; i < n; i++) {
    var s = _s(vals[i][0]);
    if (s === want || s.indexOf(want + ' ') === 0) return 4 + i;
  }
  return -1;
}
