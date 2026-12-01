/*
 * 초과근무 계산 핵심 로직 (브라우저·Node 공용, 외부 의존성 없음)
 *
 * 시간은 모두 "분" 정수로 다룬다.
 *  - day      : 1970-01-01 기준 일 번호 (UTC 기준 날짜 산술용)
 *  - 상대 분  : 근무일 00:00 기준 분. 자정을 넘긴 퇴근은 1440 이상이 된다.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.OvertimeCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var DAY = 1440;

  var DEFAULT_CONFIG = {
    // getUTCDay 기준: 1=월 ... 5=금. 평일 근무시간(제외 구간)
    workHours: {
      1: [540, 1080], // 월 09:00~18:00
      2: [540, 1080], // 화
      3: [510, 1050], // 수 08:30~17:30
      4: [540, 1080], // 목
      5: [540, 1080]  // 금
    },
    weekdayDeduction: 60, // 평일 1시간 공제
    nightCutoff: 360,     // 06:00 이전 퇴근은 전날 근무의 퇴근으로 본다
    dupWindow: 2          // 같은 상태가 2분 안에 다시 찍히면 중복으로 본다
  };

  // ---------- 날짜·시간 변환 ----------
  function dayFromYMD(y, m, d) { return Math.floor(Date.UTC(y, m - 1, d) / 86400000); }
  function ymd(day) { return new Date(day * 86400000).toISOString().slice(0, 10); }
  function weekday(day) { return new Date(day * 86400000).getUTCDay(); }
  var WEEK_KO = ['일', '월', '화', '수', '목', '금', '토'];

  function parseDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return Math.floor(v.getTime() / 86400000);
    if (typeof v === 'number') return Math.floor(v) - 25569;
    var m = String(v).trim().match(/^(\d{2,4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})/);
    if (!m) return null;
    var y = +m[1]; if (y < 100) y += 2000;
    return dayFromYMD(y, +m[2], +m[3]);
  }

  // 캡스 발생시각 → { day, minute } (초는 버림)
  function parseDateTime(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) {
      var ms = v.getTime(), d = Math.floor(ms / 86400000);
      return { day: d, minute: Math.floor((ms - d * 86400000) / 60000) };
    }
    if (typeof v === 'number') {
      var whole = Math.floor(v), sec = Math.round((v - whole) * 86400);
      return { day: whole - 25569, minute: Math.floor(sec / 60) };
    }
    var m = String(v).trim().match(/^(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})\.?[ T]+(\d{1,2}):(\d{2})/);
    if (!m) return null;
    return { day: dayFromYMD(+m[1], +m[2], +m[3]), minute: +m[4] * 60 + +m[5] };
  }

  // '09:00' / 시간 셀 → 분
  function parseHM(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return v.getUTCHours() * 60 + v.getUTCMinutes();
    if (typeof v === 'number') return v === 1 ? DAY : Math.round((v % 1) * DAY);
    var m = String(v).trim().match(/^(\d{1,2})\s*:\s*(\d{2})/);
    return m ? +m[1] * 60 + +m[2] : null;
  }

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  // 시각 표기. 자정 넘김(1440 이상)은 00:xx 로 적고 nextDay 표시
  function fmtClock(min) {
    var nextDay = min >= DAY, m = ((min % DAY) + DAY) % DAY;
    return { text: pad(Math.floor(m / 60)) + ':' + pad(m % 60), nextDay: nextDay };
  }
  function fmtDur(min) { return pad(Math.floor(min / 60)) + ':' + pad(min % 60); }

  function normName(v) {
    return String(v == null ? '' : v).replace(/\([^)]*\)/g, '').replace(/\s+/g, '');
  }
  function normState(v) {
    var t = String(v == null ? '' : v).trim();
    var keys = ['출근', '퇴근', '외출', '복귀'];
    for (var i = 0; i < keys.length; i++) if (t.indexOf(keys[i]) === 0) return keys[i];
    return null;
  }
  function isHolidayFlag(v) {
    var t = String(v == null ? '' : v).trim().toUpperCase();
    return t === 'O' || t === 'Y' || t === '예' || t === '○';
  }

  // ---------- 구간 연산 ----------
  function merge(iv) {
    var a = iv.filter(function (x) { return x[1] > x[0]; })
      .map(function (x) { return [x[0], x[1]]; })
      .sort(function (p, q) { return p[0] - q[0]; });
    var out = [];
    a.forEach(function (x) {
      var last = out[out.length - 1];
      if (last && x[0] <= last[1]) last[1] = Math.max(last[1], x[1]);
      else out.push(x);
    });
    return out;
  }
  function subtract(iv, a, b) {
    var out = [];
    iv.forEach(function (x) {
      if (x[1] <= a || x[0] >= b) { out.push(x); return; }
      if (x[0] < a) out.push([x[0], a]);
      if (x[1] > b) out.push([b, x[1]]);
    });
    return out;
  }
  function intersect(iv, a, b) {
    return iv.map(function (x) { return [Math.max(x[0], a), Math.min(x[1], b)]; })
      .filter(function (x) { return x[1] > x[0]; });
  }
  function total(iv) { return iv.reduce(function (s, x) { return s + x[1] - x[0]; }, 0); }

  // ---------- 캡스 → 근무 세션 ----------
  /*
   * events: [{ name, org, day, minute, state(원문), ref(원본 행번호) }]
   * 반환: 사람·근무일별 기록 Map(key → record)
   */
  function buildRecords(events, cfg) {
    cfg = cfg || DEFAULT_CONFIG;
    var byName = {};
    var unknown = [];
    events.forEach(function (e) {
      var st = normState(e.state);
      if (!st) { unknown.push(e); return; }
      var key = normName(e.name);
      (byName[key] = byName[key] || []).push({ e: e, st: st, abs: e.day * DAY + e.minute });
    });

    var sessions = [];
    Object.keys(byName).forEach(function (name) {
      var list = byName[name].sort(function (p, q) { return p.abs - q.abs || p.e.ref - q.e.ref; });
      var open = null, lastClosed = null;

      function newSession(item, startAbs, workDay) {
        return { name: name, org: item.e.org, workDay: workDay, startAbs: startAbs, endAbs: null,
          outings: [], outStart: null, events: [], notes: [], check: false, lastSt: null, lastAbs: null };
      }
      // check=true 인 메모는 사람이 확인해야 하는 상황
      function push(s, item, note, check) {
        s.events.push(item.e);
        s.lastSt = item.st; s.lastAbs = item.abs;
        if (note) s.notes.push(note);
        if (check) s.check = true;
      }
      function finish(s, endAbs) {
        s.endAbs = endAbs;
        sessions.push(s);
        lastClosed = s;
      }
      function canContinue(s, item) {
        var d = item.e.day;
        return d === s.workDay || (d === s.workDay + 1 && item.e.minute < cfg.nightCutoff);
      }
      function orphanDay(item) {
        return item.e.minute < cfg.nightCutoff ? item.e.day - 1 : item.e.day;
      }

      list.forEach(function (item) {
        var t = item.abs, hm = fmtClock(item.e.minute).text;
        if (item.st === '출근') {
          if (open && open.lastSt === '출근' && t - open.lastAbs <= cfg.dupWindow) {
            push(open, item, '출근 중복 기록(' + hm + ') 무시'); return;
          }
          if (open) { open.notes.push('퇴근 기록 없음'); finish(open, null); }
          open = newSession(item, t, item.e.day);
          push(open, item);
        } else if (item.st === '외출') {
          if (open && canContinue(open, item)) {
            if (open.outStart == null) { open.outStart = t; push(open, item); }
            else push(open, item, '외출 중복 기록(' + hm + ') 무시');
          } else {
            if (open) { open.notes.push('퇴근 기록 없음'); finish(open, null); }
            open = newSession(item, null, orphanDay(item));
            open.outStart = t;
            push(open, item, '출근 기록 없이 외출(' + hm + ')', true);
          }
        } else if (item.st === '복귀') {
          if (open && canContinue(open, item)) {
            if (open.outStart != null) { open.outings.push([open.outStart, t]); open.outStart = null; push(open, item); }
            else push(open, item, '외출 없이 복귀(' + hm + ') 무시');
          } else {
            if (open) { open.notes.push('퇴근 기록 없음'); finish(open, null); }
            open = newSession(item, t, orphanDay(item));
            var od = orphanDay(item), wkd = weekday(od);
            if (wkd === 0 || wkd === 6) push(open, item, '외출 기록 없이 복귀(' + hm + ') → 복귀 시각을 시작으로 봄', true);
            else push(open, item, '외출 기록 없이 복귀(' + hm + ') → 출장 복귀로 보고 복귀 시각부터 계산');
          }
        } else { // 퇴근
          if (open && canContinue(open, item)) {
            if (open.outStart != null) { open.outings.push([open.outStart, t]); open.outStart = null; }
            push(open, item);
            finish(open, t);
            open = null;
          } else if (!open && lastClosed && lastClosed.endAbs != null && t - lastClosed.endAbs <= cfg.dupWindow) {
            lastClosed.endAbs = t;
            lastClosed.events.push(item.e);
            lastClosed.notes.push('퇴근 중복 기록(' + hm + ')');
          } else {
            if (open) { open.notes.push('퇴근 기록 없음'); finish(open, null); open = null; }
            var s = newSession(item, null, orphanDay(item));
            push(s, item);
            if (item.e.minute < cfg.nightCutoff) s.notes.push('새벽 퇴근(' + hm + ') → 전날 근무로 계산');
            finish(s, t);
          }
        }
      });
      if (open) { open.notes.push('퇴근 기록 없음'); finish(open, null); }
    });

    // 근무일 기준 상대 분으로 바꾸고 사람·날짜별로 묶기
    var records = {};
    sessions.forEach(function (s) {
      var base = s.workDay * DAY;
      var rec = {
        start: s.startAbs == null ? null : s.startAbs - base,
        end: s.endAbs == null ? null : s.endAbs - base,
        outings: s.outings.map(function (o) { return [o[0] - base, o[1] - base]; }),
        pendingOut: s.outStart == null ? null : s.outStart - base,
        events: s.events,
        notes: s.notes,
        check: s.check
      };
      var key = s.name + '|' + s.workDay;
      if (!records[key]) records[key] = { key: key, name: s.name, org: s.org, day: s.workDay, sessions: [], used: false };
      records[key].sessions.push(rec);
    });
    Object.keys(records).forEach(function (k) {
      records[k].sessions.sort(function (a, b) {
        var x = a.start == null ? (a.end == null ? 0 : a.end) : a.start;
        var y = b.start == null ? (b.end == null ? 0 : b.end) : b.start;
        return x - y;
      });
    });
    return { records: records, unknown: unknown };
  }

  // ---------- 하루 계산 ----------
  /*
   * rec    : buildRecords 결과의 사람·날짜 기록
   * apply  : { I, J } 신청 시작·종료(분). 없으면 S 계산 안 함
   * holiday: 휴일 신청여부가 O 인지
   */
  function computeDay(rec, apply, holidayFlag, cfg) {
    cfg = cfg || DEFAULT_CONFIG;
    var wd = weekday(rec.day);
    var holiday = wd === 0 || wd === 6 || !!holidayFlag;
    var work = holiday ? null : cfg.workHours[wd] || null;
    var notes = [], check = false;
    var presence = [];
    // N·O 에는 캡스 시각을 적는다. 평일에 출근(퇴근)이 없으면 근무시작(종료) 시각을 적는다.
    // 휴일에 한쪽만 있으면 있는 시각만 적고 시간합은 비운다.
    var N = null, O = null, incomplete = 0;

    rec.sessions.forEach(function (s) {
      s.notes.forEach(function (n) { notes.push(n); });
      if (s.check) check = true;
      var st = s.start, en = s.end, stFilled = false, enFilled = false;
      if (st == null && work) { st = work[0]; stFilled = true; notes.push('출근 기록 없음 → 시작시간을 평일 근무시작 ' + fmtClock(work[0]).text + '으로'); }
      if (en == null && work) { en = work[1]; enFilled = true; notes.push('퇴근 기록 없음 → 종료시간을 평일 근무종료 ' + fmtClock(work[1]).text + '으로'); }

      if (st != null && (N == null || st < N)) N = st;
      if (en != null && (O == null || en > O)) O = en;

      if (st == null || en == null) {
        check = true; incomplete++;
        notes.push((st == null ? '출근' : '퇴근') + ' 기록이 없어 이 구간은 계산에서 뺌(휴일)');
        return;
      }
      if (en <= st) {
        check = true; incomplete++;
        notes.push('시작 ' + fmtClock(st).text + ' ≥ 종료 ' + fmtClock(en).text + ' → 이 구간은 계산에서 뺌');
        return;
      }
      var iv = [[st, en]];
      s.outings.forEach(function (o) { iv = subtract(iv, o[0], o[1]); });
      if (s.pendingOut != null) {
        iv = subtract(iv, s.pendingOut, en);
        notes.push('외출 후 복귀 기록 없음 → 외출 시각부터 뺌');
      }
      presence = presence.concat(iv);
    });
    presence = merge(presence);

    var S = null, Sraw = null, counted = null, deducted = 0;
    // 계산 가능한 구간이 하나도 없으면 시간합을 비워 둔다(00:00과 구분)
    if (apply && apply.I != null && apply.J != null && !(incomplete && !presence.length)) {
      var I = apply.I, J = apply.J;
      if (J <= I) J += DAY; // 자정 넘는 신청
      counted = intersect(presence, I, J);
      if (work) counted = subtract(counted, work[0], work[1]);
      counted = merge(counted);
      S = Sraw = total(counted);
      if (!holiday && S > 0) { deducted = Math.min(S, cfg.weekdayDeduction); S -= deducted; }
    }
    if (O != null && O >= DAY) notes.push('자정 넘어 퇴근(익일 ' + fmtClock(O).text + ')');

    return {
      holiday: holiday, weekday: WEEK_KO[wd], work: work,
      N: N, O: O,
      presence: presence, counted: counted, Sraw: Sraw, deducted: deducted, S: S,
      check: check, notes: notes
    };
  }

  // ---------- 전체 처리 ----------
  /*
   * rows   : 확인목록 데이터 행 [{ ref, nameRaw, dateRaw, I, J, holidayRaw, G, H }]
   * events : 캡스 이벤트 [{ name, org, day, minute, state, ref }]
   */
  function processAll(rows, events, cfg) {
    cfg = cfg || DEFAULT_CONFIG;
    var built = buildRecords(events, cfg);
    var records = built.records;
    var warnings = [];

    // 동명이인 검사 (괄호 안 번호만 다른 같은 이름)
    var rawByName = {};
    rows.forEach(function (r) {
      var n = normName(r.nameRaw);
      (rawByName[n] = rawByName[n] || {})[String(r.nameRaw).trim()] = true;
    });
    var homonym = {};
    Object.keys(rawByName).forEach(function (n) {
      var raws = Object.keys(rawByName[n]);
      if (raws.length > 1) { homonym[n] = true; warnings.push('동명이인 가능: ' + raws.join(', ') + ' → 캡스는 이름만 있어 구분 불가'); }
    });

    var keyCount = {};
    rows.forEach(function (r) {
      r._day = parseDate(r.dateRaw);
      r._key = normName(r.nameRaw) + '|' + r._day;
      keyCount[r._key] = (keyCount[r._key] || 0) + 1;
    });

    var capsNames = {};
    Object.keys(records).forEach(function (k) { capsNames[records[k].name] = true; });

    var results = rows.map(function (r) {
      var res = { row: r, matched: false, check: false, notes: [] };
      if (r._day == null) { res.check = true; res.notes.push('초과근무일자를 읽을 수 없음: ' + r.dateRaw); return res; }
      var rec = records[r._key];
      if (!rec) {
        if (!capsNames[normName(r.nameRaw)]) res.notes.push('캡스 자료에 이 이름이 없음');
        else res.notes.push('이 날짜의 캡스 기록 없음');
        return res;
      }
      rec.used = true;
      res.matched = true;
      var c = computeDay(rec, { I: r.I, J: r.J }, isHolidayFlag(r.holidayRaw), cfg);
      res.calc = c;
      res.record = rec;
      res.check = c.check;
      res.notes = c.notes.slice();
      if (r.I == null || r.J == null) { res.check = true; res.notes.push('신청시간(I/J)을 읽을 수 없어 시간합 계산 안 함'); }
      if (keyCount[r._key] > 1) { res.check = true; res.notes.push('같은 날 신청이 ' + keyCount[r._key] + '건' + (c.holiday ? ' → 각 신청시간대로 따로 계산' : ' → 평일 1시간 공제는 하루 한 번(앞 건부터)')); }
      if (homonym[normName(r.nameRaw)]) { res.check = true; res.notes.push('동명이인 가능 → 캡스 기록이 누구 것인지 확인 필요'); }
      if (c.work && r.G != null && r.H != null && (r.G !== c.work[0] || r.H !== c.work[1])) {
        res.notes.push('개인근무시간(' + fmtClock(r.G).text + '~' + fmtClock(r.H).text + ')과 기준 근무시간(' +
          fmtClock(c.work[0]).text + '~' + fmtClock(c.work[1]).text + ')이 다름 → 기준 근무시간으로 계산');
      }
      return res;
    });

    // 평일 1시간(저녁) 공제는 사람·날짜당 한 번: 같은 날 신청이 여러 건이면 앞 건부터 공제
    var groups = {};
    results.forEach(function (res) {
      if (res.matched && keyCount[res.row._key] > 1) (groups[res.row._key] = groups[res.row._key] || []).push(res);
    });
    Object.keys(groups).forEach(function (k) {
      var left = cfg.weekdayDeduction;
      groups[k].forEach(function (res) {
        var c = res.calc;
        if (c.holiday || c.Sraw == null) return;
        c.deducted = Math.min(c.Sraw, left);
        left -= c.deducted;
        c.S = c.Sraw - c.deducted;
      });
    });

    var unmatched = Object.keys(records).map(function (k) { return records[k]; })
      .filter(function (r) { return !r.used; })
      .sort(function (a, b) { return a.day - b.day || (a.name < b.name ? -1 : a.name > b.name ? 1 : 0); })
      .map(function (rec) {
        var c = computeDay(rec, null, false, cfg);
        return { record: rec, calc: c };
      });

    // 누락 검증: 캡스 원본 행이 모두 어딘가에 들어갔는지
    var usedRefs = {};
    Object.keys(records).forEach(function (k) {
      records[k].sessions.forEach(function (s) { s.events.forEach(function (e) { usedRefs[e.ref] = (usedRefs[e.ref] || 0) + 1; }); });
    });
    var placed = Object.keys(usedRefs).length;
    var doubled = Object.keys(usedRefs).filter(function (r) { return usedRefs[r] > 1; });
    var matchedEvents = 0, unmatchedEvents = 0;
    Object.keys(records).forEach(function (k) {
      var n = records[k].sessions.reduce(function (s, x) { return s + x.events.length; }, 0);
      if (records[k].used) matchedEvents += n; else unmatchedEvents += n;
    });
    built.unknown.forEach(function (e) { warnings.push('알 수 없는 상태 "' + e.state + '" (캡스 ' + e.ref + '행, ' + e.name + ')'); });

    return {
      results: results,
      unmatched: unmatched,
      warnings: warnings,
      stats: {
        capsEvents: events.length,
        placedEvents: placed,
        unknownEvents: built.unknown.length,
        doubledEvents: doubled.length,
        matchedEvents: matchedEvents,
        unmatchedEvents: unmatchedEvents,
        complete: placed + built.unknown.length === events.length && doubled.length === 0,
        rows: rows.length,
        rowsMatched: results.filter(function (r) { return r.matched; }).length,
        rowsCheck: results.filter(function (r) { return r.check; }).length,
        unmatchedDays: unmatched.length
      }
    };
  }

  return {
    DEFAULT_CONFIG: DEFAULT_CONFIG,
    parseDate: parseDate, parseDateTime: parseDateTime, parseHM: parseHM,
    fmtClock: fmtClock, fmtDur: fmtDur, ymd: ymd, weekday: weekday, dayFromYMD: dayFromYMD,
    normName: normName, normState: normState, isHolidayFlag: isHolidayFlag,
    merge: merge, subtract: subtract, intersect: intersect, total: total,
    buildRecords: buildRecords, computeDay: computeDay, processAll: processAll
  };
});
