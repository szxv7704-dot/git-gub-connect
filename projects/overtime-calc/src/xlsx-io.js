/*
 * 엑셀 읽기·쓰기 (ExcelJS 사용). 브라우저·Node 공용.
 * ExcelJS 객체는 호출하는 쪽에서 넘겨준다.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./core.js'));
  else root.OvertimeIO = factory(root.OvertimeCore);
})(typeof self !== 'undefined' ? self : this, function (Core) {
  'use strict';

  var YELLOW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  var RED = 'FFFF0000';

  function cellVal(cell) {
    var v = cell.value;
    if (v == null) return null;
    if (typeof v === 'object' && !(v instanceof Date)) {
      if (v.richText) return v.richText.map(function (t) { return t.text; }).join('');
      if ('result' in v) return v.result;
      if (v.text != null) return v.text;
    }
    return v;
  }
  function headText(v) {
    return String(v == null ? '' : v).replace(/_x000D_/g, '').replace(/\s+/g, '');
  }
  function clone(o) { return JSON.parse(JSON.stringify(o || {})); }

  // ---------- 캡스 ----------
  function readCaps(ws) {
    var hdr = null, cols = {};
    for (var r = 1; r <= Math.min(10, ws.rowCount) && !hdr; r++) {
      var row = ws.getRow(r), found = {};
      row.eachCell(function (cell, c) {
        var t = headText(cellVal(cell));
        if (t === '발생시각') found.time = c;
        else if (t === '상태') found.state = c;
        else if (t === '이름' || t === '성명') found.name = c;
        else if (t === '조직' || t === '부서' || t === '부서명') found.org = c;
      });
      if (found.time && found.state && found.name) { hdr = r; cols = found; }
    }
    if (!hdr) throw new Error('캡스 파일에서 "발생시각·상태·이름" 머리글을 찾지 못했습니다.');
    var events = [], bad = [];
    for (var i = hdr + 1; i <= ws.rowCount; i++) {
      var rw = ws.getRow(i);
      var name = cellVal(rw.getCell(cols.name));
      var tv = cellVal(rw.getCell(cols.time));
      if ((name == null || name === '') && (tv == null || tv === '')) continue;
      var dt = Core.parseDateTime(tv);
      if (!dt || name == null || name === '') { bad.push(i); continue; }
      events.push({
        name: String(name).trim(),
        org: cols.org ? (cellVal(rw.getCell(cols.org)) || '') : '',
        day: dt.day, minute: dt.minute,
        state: cellVal(rw.getCell(cols.state)),
        ref: i
      });
    }
    return { events: events, badRows: bad, headerRow: hdr };
  }

  // ---------- 확인목록 ----------
  function findListLayout(ws) {
    var top = null;
    for (var r = 1; r <= Math.min(10, ws.rowCount) && !top; r++) {
      ws.getRow(r).eachCell(function (cell) { if (headText(cellVal(cell)) === '성명') top = r; });
    }
    if (!top) throw new Error('초과근무확인목록에서 "성명" 머리글을 찾지 못했습니다.');
    var sub = top + 1, cols = {};
    var colCount = Math.max(ws.columnCount, ws.getRow(top).cellCount, ws.getRow(sub).cellCount);
    for (var c = 1; c <= colCount; c++) {
      var t = headText(cellVal(ws.getRow(top).getCell(c)));
      var s = headText(cellVal(ws.getRow(sub).getCell(c)));
      if (t === '성명') cols.name = c;
      else if (t === '초과근무일자') cols.date = c;
      else if (t === '휴일신청여부') cols.holiday = c;
      else if (t === '개인근무시간') { if (s === '시작시간') cols.G = c; if (s === '종료시간') cols.H = c; }
      else if (t === '초과근무신청시간') { if (s === '시작시간') cols.I = c; if (s === '종료시간') cols.J = c; }
      else if (t === '실제초과근무시간') { if (s === '시작시간') cols.N = c; if (s === '종료시간') cols.O = c; if (s === '시간합') cols.S = c; }
    }
    ['name', 'date', 'I', 'J', 'N', 'O', 'S'].forEach(function (k) {
      if (!cols[k]) throw new Error('초과근무확인목록 머리글을 찾지 못했습니다: ' + k);
    });
    var dataStart = sub + 1, last = sub;
    for (var i = dataStart; i <= ws.rowCount; i++) {
      var n = cellVal(ws.getRow(i).getCell(cols.name));
      if (n != null && String(n).trim() !== '') last = i;
    }
    return { headerRow: top, dataStart: dataStart, lastRow: last, cols: cols, colCount: colCount };
  }

  function readList(ws) {
    var L = findListLayout(ws), rows = [];
    for (var i = L.dataStart; i <= L.lastRow; i++) {
      var rw = ws.getRow(i);
      var name = cellVal(rw.getCell(L.cols.name));
      if (name == null || String(name).trim() === '') continue;
      rows.push({
        ref: i,
        nameRaw: String(name).trim(),
        dateRaw: cellVal(rw.getCell(L.cols.date)),
        I: Core.parseHM(cellVal(rw.getCell(L.cols.I))),
        J: Core.parseHM(cellVal(rw.getCell(L.cols.J))),
        G: L.cols.G ? Core.parseHM(cellVal(rw.getCell(L.cols.G))) : null,
        H: L.cols.H ? Core.parseHM(cellVal(rw.getCell(L.cols.H))) : null,
        holidayRaw: L.cols.holiday ? cellVal(rw.getCell(L.cols.holiday)) : null
      });
    }
    return { layout: L, rows: rows };
  }

  function eventsText(rec) {
    var list = [];
    rec.sessions.forEach(function (s) { s.events.forEach(function (e) { list.push(e); }); });
    list.sort(function (a, b) { return a.day - b.day || a.minute - b.minute; });
    return list.map(function (e) {
      var d = e.day !== rec.day ? '(익일)' : '';
      return Core.normState(e.state) + ' ' + d + Core.fmtClock(e.minute).text;
    }).join(', ');
  }
  function ivText(iv) {
    return (iv || []).map(function (x) { return Core.fmtClock(x[0]).text + '~' + (x[1] >= 1440 ? '익일' : '') + Core.fmtClock(x[1]).text; }).join(', ') || '없음';
  }
  function detailText(res) {
    var c = res.calc, lines = [];
    lines.push('캡스: ' + eventsText(res.record));
    if (c.counted) lines.push('인정구간: ' + ivText(c.counted) + (c.deducted ? ' / 평일 공제 ' + Core.fmtDur(c.deducted) : ''));
    return lines.concat(res.notes).join('\n');
  }

  function setText(cell, text) { cell.value = text; }
  function markCheck(cell, note) {
    var st = clone(cell.style);
    st.fill = YELLOW;
    cell.style = st;
    if (note) cell.note = note;
  }

  /*
   * 결과를 시트에 적는다.
   *  - 매칭된 행: N(캡스 시작), O(캡스 종료), S(인정 시간합)
   *  - 확인이 필요한 행: N/O/S 칸 노란 배경 + 메모
   *  - 캡스에만 있는 기록: 맨 아래에 빨간 글씨 행 추가
   */
  function writeResults(ws, layout, out) {
    var C = layout.cols;
    out.results.forEach(function (res) {
      if (!res.matched) return;
      var row = ws.getRow(res.row.ref), c = res.calc;
      var nCell = row.getCell(C.N), oCell = row.getCell(C.O), sCell = row.getCell(C.S);
      setText(nCell, c.N == null ? null : Core.fmtClock(c.N).text);
      setText(oCell, c.O == null ? null : Core.fmtClock(c.O).text);
      setText(sCell, c.S == null ? null : Core.fmtDur(c.S));
      if (res.check) {
        var note = detailText(res);
        markCheck(nCell); markCheck(oCell); markCheck(sCell, note);
      }
    });

    if (!out.unmatched.length) return;
    var tpl = ws.getRow(layout.lastRow);
    var r = layout.lastRow + 1;
    out.unmatched.forEach(function (u) {
      var row = ws.getRow(r++);
      if (tpl.height) row.height = tpl.height;
      for (var c = 1; c <= layout.colCount; c++) {
        var st = clone(tpl.getCell(c).style);
        st.font = Object.assign({}, st.font || {}, { color: { argb: RED } });
        if (st.fill && st.fill.fgColor && st.fill.fgColor.argb === YELLOW.fgColor.argb) delete st.fill;
        row.getCell(c).style = st;
      }
      if (C.name) row.getCell(C.name).value = u.record.name;
      row.getCell(C.date).value = Core.ymd(u.record.day);
      var calc = u.calc;
      row.getCell(C.N).value = calc.N == null ? null : Core.fmtClock(calc.N).text;
      row.getCell(C.O).value = calc.O == null ? null : Core.fmtClock(calc.O).text;
      var org = u.record.org ? ' / 조직: ' + u.record.org : '';
      row.getCell(C.name).note = '확인목록에 신청 내역 없음' + org + '\n캡스: ' + eventsText(u.record) +
        (calc.notes.length ? '\n' + calc.notes.join('\n') : '');
    });
  }

  return {
    cellVal: cellVal, readCaps: readCaps, readList: readList, findListLayout: findListLayout,
    writeResults: writeResults, eventsText: eventsText, ivText: ivText, detailText: detailText
  };
});
