// 계산 규칙 테스트 (가상 데이터만 사용)
const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../src/core.js');

const hm = (t) => Core.parseHM(t);
const day = (s) => Core.parseDate(s);
let ref = 1;
function ev(name, when, state) {
  const dt = Core.parseDateTime(when);
  return { name, org: '테스트과', day: dt.day, minute: dt.minute, state, ref: ref++ };
}
function row(name, date, I, J, extra = {}) {
  return Object.assign({ ref: ref++, nameRaw: name, dateRaw: date, I: hm(I), J: hm(J), holidayRaw: 'X', G: null, H: null }, extra);
}
function run(rows, events) {
  const out = Core.processAll(rows, events);
  const r = out.results.map((x) => x.calc ? {
    N: x.calc.N == null ? null : Core.fmtClock(x.calc.N).text,
    O: x.calc.O == null ? null : Core.fmtClock(x.calc.O).text,
    S: x.calc.S == null ? null : Core.fmtDur(x.calc.S),
    check: x.check
  } : null);
  return { out, r };
}

test('주말: 쪼개진 근무를 합산 (12~15, 16~20 → 7시간)', () => {
  const { r } = run([row('홍길동(101010)', '2026-11-29', '10:00', '22:00')], [
    ev('홍길동', '2026-11-29 12:00:10', '출근(지문)'), ev('홍길동', '2026-11-29 15:00:00', '퇴근(지문)'),
    ev('홍길동', '2026-11-29 16:00:00', '출근(카드)'), ev('홍길동', '2026-11-29 20:00:59', '퇴근(지문)')
  ]);
  assert.deepEqual(r[0], { N: '12:00', O: '20:00', S: '07:00', check: false });
});

test('주말: 신청 11:00~16:30, 캡스 10~12·13~18 → 4:30', () => {
  const { r } = run([row('홍길동', '2026-11-29', '11:00', '16:30')], [
    ev('홍길동', '2026-11-29 10:00:00', '출근'), ev('홍길동', '2026-11-29 12:00:00', '퇴근'),
    ev('홍길동', '2026-11-29 13:00:00', '출근'), ev('홍길동', '2026-11-29 18:00:00', '퇴근')
  ]);
  assert.equal(r[0].S, '04:30');
  assert.equal(r[0].N, '10:00');
  assert.equal(r[0].O, '18:00');
});

test('주말: N 07:00 O 15:00, 신청 09:00~18:00 → 6:00', () => {
  const { r } = run([row('홍길동', '2026-11-28', '09:00', '18:00')], [
    ev('홍길동', '2026-11-28 07:00:00', '출근'), ev('홍길동', '2026-11-28 15:00:00', '퇴근')
  ]);
  assert.deepEqual(r[0], { N: '07:00', O: '15:00', S: '06:00', check: false });
});

test('주말: 외출~복귀 시간은 뺀다', () => {
  const { r } = run([row('홍길동', '2026-11-28', '09:00', '18:00')], [
    ev('홍길동', '2026-11-28 07:00:00', '출근'), ev('홍길동', '2026-11-28 12:00:00', '외출(지문)'),
    ev('홍길동', '2026-11-28 13:30:00', '복귀(지문)'), ev('홍길동', '2026-11-28 15:00:00', '퇴근')
  ]);
  assert.equal(r[0].S, '04:30');
});

test('평일(월): 09:00~18:00 제외 + 1시간 공제', () => {
  // 2026-11-30 월. 07:00~21:00, 신청 06:00~22:00 → 2h + 3h - 1h = 4h
  const { r } = run([row('홍길동', '2026-11-30', '06:00', '22:00')], [
    ev('홍길동', '2026-11-30 07:00:00', '출근'), ev('홍길동', '2026-11-30 21:00:00', '퇴근')
  ]);
  assert.equal(r[0].S, '04:00');
});

test('평일(수): 08:30~17:30 제외, 퇴근만 있으면 종료시간만 적음', () => {
  // 2026-11-25 수. 퇴근 21:00만, 신청 17:00~22:00 → 17:30~21:00 = 3:30 - 1h
  const { r } = run([row('홍길동', '2026-11-25', '17:00', '22:00')], [
    ev('홍길동', '2026-11-25 21:00:00', '퇴근')
  ]);
  assert.deepEqual(r[0], { N: null, O: '21:00', S: '02:30', check: false });
});

test('평일: 출근만 있으면 종료시간은 비우고 근무종료까지 계산', () => {
  const { r } = run([row('홍길동', '2026-11-30', '05:00', '23:00')], [
    ev('홍길동', '2026-11-30 07:37:41', '출근')
  ]);
  // 07:37~09:00 = 1:23, 공제 후 0:23
  assert.deepEqual(r[0], { N: '07:37', O: null, S: '00:23', check: false });
});

test('평일: 인정시간이 1시간 미만이면 0으로', () => {
  const { r } = run([row('홍길동', '2026-11-30', '18:00', '22:00')], [
    ev('홍길동', '2026-11-30 18:40:00', '퇴근')
  ]);
  assert.equal(r[0].S, '00:00');
});

test('평일이어도 휴일 신청(O)이면 제외·공제 없음', () => {
  const { r } = run([row('홍길동', '2026-11-30', '08:00', '20:00', { holidayRaw: 'O' })], [
    ev('홍길동', '2026-11-30 08:00:00', '출근'), ev('홍길동', '2026-11-30 20:00:00', '퇴근')
  ]);
  assert.equal(r[0].S, '12:00');
});

test('자정 넘긴 새벽 퇴근은 전날 근무로', () => {
  // 11/30(월) 신청 18:00~24:00, 12/1 00:20 퇴근 → 18:00~24:00 = 6h - 1h
  const { r, out } = run([row('홍길동', '2026-11-30', '18:00', '24:00')], [
    ev('홍길동', '2026-12-01 00:20:00', '퇴근')
  ]);
  assert.equal(r[0].O, '00:20');
  assert.equal(r[0].S, '05:00');
  assert.equal(out.unmatched.length, 0);
});

test('주말 출근 후 자정 넘어 퇴근', () => {
  const { r } = run([row('홍길동', '2026-11-29', '18:00', '23:00')], [
    ev('홍길동', '2026-11-29 18:19:00', '출근'), ev('홍길동', '2026-11-30 01:31:00', '퇴근')
  ]);
  assert.deepEqual(r[0], { N: '18:19', O: '01:31', S: '04:41', check: false });
});

test('중복 태그는 하나로 본다', () => {
  const { r, out } = run([row('홍길동', '2026-11-28', '09:00', '18:00')], [
    ev('홍길동', '2026-11-28 11:33:00', '출근'), ev('홍길동', '2026-11-28 11:33:30', '출근'),
    ev('홍길동', '2026-11-28 15:54:00', '퇴근'), ev('홍길동', '2026-11-28 15:54:40', '퇴근')
  ]);
  assert.equal(r[0].S, '04:21');
  assert.equal(out.stats.complete, true);
});

test('주말에 퇴근 기록이 없으면 시간합을 비우고 확인 표시', () => {
  const { r } = run([row('홍길동', '2026-11-28', '08:00', '12:00')], [
    ev('홍길동', '2026-11-28 07:56:00', '출근')
  ]);
  assert.deepEqual(r[0], { N: '07:56', O: null, S: null, check: true });
});

test('캡스에만 있는 기록은 unmatched, 신청만 있는 행은 그대로', () => {
  const { out } = run([row('홍길동', '2026-11-28', '09:00', '18:00')], [
    ev('김철수', '2026-11-28 09:00:00', '출근'), ev('김철수', '2026-11-28 12:00:00', '퇴근'),
    ev('홍길동', '2026-11-29 09:00:00', '출근'), ev('홍길동', '2026-11-29 12:00:00', '퇴근')
  ]);
  assert.equal(out.results[0].matched, false);
  assert.deepEqual(out.unmatched.map((u) => u.record.name + ' ' + Core.ymd(u.record.day)), ['김철수 2026-11-28', '홍길동 2026-11-29']);
  assert.equal(out.stats.unmatchedEvents, 4);
  assert.equal(out.stats.complete, true);
});

test('이름 괄호(개인번호) 제거 후 매칭, 동명이인 경고', () => {
  const { out } = run([
    row('홍길동(101010)', '2026-11-28', '09:00', '18:00'),
    row('홍길동(202020)', '2026-11-29', '09:00', '18:00')
  ], [ev('홍길동', '2026-11-28 09:00:00', '출근'), ev('홍길동', '2026-11-28 12:00:00', '퇴근')]);
  assert.equal(out.results[0].matched, true);
  assert.equal(out.results[0].check, true);
  assert.ok(out.warnings.some((w) => w.includes('동명이인')));
});

test('같은 날 신청 2건은 각각 계산하고 확인 표시', () => {
  const { r } = run([
    row('홍길동', '2026-11-28', '08:00', '12:00'),
    row('홍길동', '2026-11-28', '13:00', '19:00')
  ], [ev('홍길동', '2026-11-28 08:42:00', '출근'), ev('홍길동', '2026-11-28 20:03:00', '퇴근')]);
  assert.equal(r[0].S, '03:18');
  assert.equal(r[1].S, '06:00');
  assert.ok(r[0].check && r[1].check);
});

test('시간 표기 변환', () => {
  assert.equal(Core.parseHM('24:00'), 1440);
  assert.equal(Core.parseHM(0.375), 540);
  assert.equal(Core.parseDate('26.11.29.'), day('2026-11-29'));
  assert.equal(Core.fmtDur(83), '01:23');
  assert.deepEqual(Core.parseDateTime(46356.5), { day: day('2026-11-30'), minute: 720 });
});
