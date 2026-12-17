/* ==========================================================================
   문서 자동화 · formula.js
   "어려운 함수" 요청을 실제 워크북으로 만든다.

   · 재무: PMT · IPMT · PPMT · NPER · FV · PV · NPV · IRR (+ 상환 스케줄)
   · 다중 조건: SUMIFS · COUNTIFS · AVERAGEIFS · MAXIFS · MINIFS (교차 집계)
   · 조회/참조: VLOOKUP · HLOOKUP · INDEX+MATCH · XLOOKUP (+ IFERROR)
   · 날짜: DATEDIF · EDATE · EOMONTH · NETWORKDAYS · WORKDAY (근속·납기)
   · 통계: STDEV.S · STDEV.P · PERCENTILE.INC · MEDIAN · RANK.EQ
   · 텍스트: LEFT · RIGHT · MID · TRIM · TEXTJOIN
   · 논리: IFS · SWITCH · IFERROR · AND · OR

   원칙
   · 올린 자료가 있으면 그 시트의 셀을 직접 가리킨다 — 숫자를 고치면 다시 계산된다.
   · 자료가 없으면 같은 시트에 빈 입력 표를 두고 수식이 그 표를 가리킨다 — 값을 채우면 계산된다.
   · 값은 지어내지 않는다. 입력이 비어 있으면 수식만 두고 표시값을 비운다.
   · 함수 이름은 ATC.xlfn 이 OOXML 규칙(_xlfn.)에 맞춰 정규화한다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function L(n) { return ATC.xlsx.colLetter(n); }
  function q(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }
  /* analyze.js 는 이 파일보다 뒤에 로드된다 — 호출 시점에 찾는다 */
  function num(v) { return ATC.analyze ? ATC.analyze.num(v) : null; }
  function r2(v) { return typeof v === 'number' && isFinite(v) ? Math.round(v * 100) / 100 : v; }
  function XF() { return ATC.xlsx.XF; }

  /* ------------------------------------------------------------ 날짜 도우미 */
  function serial(v) {
    var d = v instanceof Date ? v : C.parseDate(v);
    if (!d) return null;
    return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  function addMonths(d, n) {
    var y = d.getFullYear(), m = d.getMonth() + n;
    var day = d.getDate();
    var last = new Date(y, m + 1, 0).getDate();
    return new Date(y, m, Math.min(day, last));
  }
  function monthEnd(d) { return new Date(d.getFullYear(), d.getMonth() + 1, 0); }
  function workdays(a, b) {
    var x = new Date(a.getFullYear(), a.getMonth(), a.getDate());
    var y = new Date(b.getFullYear(), b.getMonth(), b.getDate());
    var sign = x <= y ? 1 : -1;
    var lo = sign > 0 ? x : y, hi = sign > 0 ? y : x;
    var n = 0;
    var cur = new Date(lo.getTime());
    while (cur <= hi) {
      var w = cur.getDay();
      if (w !== 0 && w !== 6) n += 1;
      cur.setDate(cur.getDate() + 1);
    }
    return sign * n;
  }
  function pickDates(prof) {
    var found = [];
    prof.catCols.forEach(function (c) {
      var hits = 0, total = 0;
      prof.rows.forEach(function (r) {
        var v = r[c.idx];
        if (s(v) === '') return;
        total += 1;
        if (serial(v) !== null) hits += 1;
      });
      if (total >= 2 && hits >= total * 0.7) found.push(c);
    });
    return found;
  }

  /* ------------------------------------------------------------- 행 계산기 */
  function Sheet(name) {
    this.name = name;
    this.blocks = [];
    this.n = 0;
  }
  Sheet.prototype._push = function (block, rows) {
    this.blocks.push(block);
    this.n += rows;
    return this;
  };
  Sheet.prototype.title = function (t) { return this._push({ t: 'title', text: t }, 1); };
  Sheet.prototype.sub = function (t) { return this._push({ t: 'sub', text: t }, 1); };
  Sheet.prototype.heading = function (t) { return this._push({ t: 'heading', text: t }, 1); };
  Sheet.prototype.note = function (t) { return this._push({ t: 'note', text: t }, 1); };
  Sheet.prototype.space = function (h) { return this._push({ t: 'space', h: h || 1 }, h || 1); };
  Sheet.prototype.kpi = function (items) { return this._push({ t: 'kpi', items: items }, 2); };
  /** 표를 놓을 때 쓸 '첫 데이터 행' — 놓기 전에 계산한다 */
  Sheet.prototype.first = function (header) { return this.n + (header === false ? 1 : 2); };
  Sheet.prototype.table = function (spec) {
    var header = spec.header !== false;
    var rows = spec.rows || [];
    this.blocks.push(Object.assign({ t: 'table' }, spec, { header: header }));
    /* xlsx.js 는 표 뒤에 빈 행을 하나 둔다 — 행 번호 계산에 함께 센다 */
    this.n += (header ? 1 : 0) + rows.length + (spec.totals ? 1 : 0) + (spec.note ? 1 : 0) + 1;
    return this;
  };

  function fcell(formula, cached, style) {
    return { f: formula, v: cached === undefined ? '' : cached, s: style === undefined ? XF().number : style };
  }
  function dateCell(v) {
    var n = serial(v);
    if (n === null) return '';
    return { v: n, s: XF().date };
  }
  function inputCell(type) {
    return { v: '', s: type === 'pct' ? XF().pct : XF().decimal };
  }

  /* -------------------------------------------------------- 자료 위치 설명 */
  function rangeOf(src, colIdx, first, last) {
    return q(src.sheet) + '!$' + L(colIdx + 1) + '$' + first + ':$' + L(colIdx + 1) + '$' + last;
  }
  function cellOf(src, colIdx, row) {
    return q(src.sheet) + '!' + L(colIdx + 1) + row;
  }
  function srcLast(src) { return src.first + src.rows.length - 1; }

  /* ======================================================================
     1) 재무 — 대출 상환·투자안 평가
     ====================================================================== */
  function financeSheet() {
    var sh = new Sheet('재무 분석');
    sh.title('재무 분석 — 대출 상환·투자안');
    sh.sub('회색 입력 칸(연이율·기간·대출금액·현금흐름·할인율)에 값을 넣으면 아래 수식과 스케줄이 다시 계산됩니다.');
    sh.space(1);
    sh.heading('대출 조건 — 입력');
    var f0 = sh.first(true);
    var rate = 'B' + f0, term = 'B' + (f0 + 1), amt = 'B' + (f0 + 2), pay = 'B' + (f0 + 3);
    sh.table({
      cols: [
        { label: '항목', type: 'text', width: 24 },
        { label: '값', type: 'decimal', width: 16 },
        { label: '수식 · 설명', type: 'text', width: 54, wrap: true }
      ],
      rows: [
        ['연이율', inputCell('pct'), '예: 4.9% 는 0.049. 월이율은 연이율÷12 로 계산합니다.'],
        ['기간(개월)', inputCell(), '예: 36'],
        ['대출금액', inputCell(), '받은 금액(원). 상환액은 이 금액을 기준으로 계산합니다.'],
        ['월 상환액', fcell('IFERROR(PMT(' + rate + '/12,' + term + ',-' + amt + '),0)', ''), '=PMT(연이율/12, 기간, -대출금액)'],
        ['총 상환액', fcell('IFERROR(' + pay + '*' + term + ',0)', ''), '=월 상환액 × 기간'],
        ['총 이자', fcell('IFERROR(B' + (f0 + 4) + '-' + amt + ',0)', ''), '=총 상환액 − 대출금액'],
        ['상환 개월(NPER)', fcell('IFERROR(NPER(' + rate + '/12,' + pay + ',-' + amt + '),0)', ''), '=NPER(연이율/12, 월 상환액, -대출금액)'],
        ['적립식 만기액(FV)', fcell('IFERROR(FV(' + rate + '/12,' + term + ',-' + pay + '),0)', ''), '=FV(연이율/12, 기간, -월 상환액) — 같은 금액을 이율로 적립했을 때'],
        ['상환액의 현재가치(PV)', fcell('IFERROR(PV(' + rate + '/12,' + term + ',-' + pay + '),0)', ''), '=PV(연이율/12, 기간, -월 상환액) — 대출금액과 같아야 함(검산)']
      ],
      totals: false,
      note: '입력이 비어 있으면 계산값도 비웁니다(0으로 채우지 않음). 값을 넣는 순간 Excel 이 다시 계산합니다.'
    });
    sh.space(1);
    sh.heading('상환 스케줄 — 월별 원금·이자');
    var sf = sh.first(true);
    var sched = [];
    for (var i = 0; i < 12; i++) {
      var row = sf + i;
      sched.push([
        i + 1,
        fcell('IFERROR($' + pay + ',0)', ''),
        fcell('IFERROR(IPMT($' + rate + '/12,A' + row + ',$' + term + ',-$' + amt + '),0)', ''),
        fcell('IFERROR(PPMT($' + rate + '/12,A' + row + ',$' + term + ',-$' + amt + '),0)', ''),
        fcell('IFERROR(FV($' + rate + '/12,A' + row + ',$' + pay + ',-$' + amt + '),0)', '')
      ]);
    }
    sh.table({
      cols: [
        { label: '회차', type: 'number', width: 8 },
        { label: '상환액', type: 'number', width: 14 },
        { label: '이자(IPMT)', type: 'number', width: 14 },
        { label: '원금(PPMT)', type: 'number', width: 14 },
        { label: '잔액(FV)', type: 'number', width: 16 }
      ],
      rows: sched, totals: false,
      note: '상환액은 매월 같고, 이자 비중은 줄고 원금 비중은 늘어납니다.'
    });
    sh.space(1);
    sh.heading('투자안 평가 — 연도별 현금흐름 입력');
    var cfFirst = sh.first(true);
    var flows = [];
    for (var y = 0; y <= 5; y++) {
      var r = cfFirst + y;
      flows.push([
        y + '년',
        inputCell(),
        fcell('IFERROR(SUM($B$' + cfFirst + ':B' + r + '),0)', '')
      ]);
    }
    sh.table({
      cols: [
        { label: '연도', type: 'text', width: 10 },
        { label: '현금흐름(원)', type: 'number', width: 18 },
        { label: '누적', type: 'number', width: 18 }
      ],
      rows: flows, totals: false,
      note: '0년은 투자(지출)라 보통 음수입니다. 1년차부터 회수액을 넣습니다.'
    });
    var vf = sh.first(true);
    sh.table({
      cols: [
        { label: '항목', type: 'text', width: 22 },
        { label: '값', type: 'decimal', width: 16 },
        { label: '수식', type: 'text', width: 50, wrap: true }
      ],
      rows: [
        ['할인율', inputCell('pct'), '자본비용 또는 목표수익률. 예: 8% 는 0.08'],
        ['NPV(순현재가치)', fcell('IFERROR(B' + cfFirst + '+NPV(B' + vf + ',B' + (cfFirst + 1) + ':B' + (cfFirst + 5) + '),0)', ''), '=NPV(할인율, 1~5년 현금흐름) + 0년 투자액'],
        ['IRR(내부수익률)', fcell('IFERROR(IRR(B' + cfFirst + ':B' + (cfFirst + 5) + '),0)', ''), '=IRR(0~5년 현금흐름). 0보다 크면 할인율보다 수익성이 높습니다.'],
        ['회수 여부', fcell('IF(B' + (vf + 1) + '>0,"회수 가능","회수 불가")', ''), '=IF(NPV>0, …) — NPV 가 0보다 클 때만 회수 가능']
      ],
      totals: false
    });
    sh.note('이 시트의 수식은 모두 입력 칸을 가리킵니다. 값을 넣지 않은 상태에서는 표시값을 비워 둡니다.');
    return { sheet: sh, functions: ['PMT', 'IPMT', 'PPMT', 'NPER', 'FV', 'PV', 'NPV', 'IRR', 'IF', 'IFERROR', 'SUM'] };
  }

  /* ======================================================================
     2) 다중 조건 집계 — SUMIFS·COUNTIFS·AVERAGEIFS·MAXIFS·MINIFS
     ====================================================================== */
  function multiSheet(f, src) {
    var prof = f && f.prof;
    var hasData = !!(prof && src && src.rows && src.rows.length && prof.numCols.length && prof.catCols.length);
    var sh = new Sheet('다중 조건 집계');
    var valCol = null, rowCol = null, colCol = null;
    if (hasData) {
      valCol = prof.numCols.filter(function (c) { return /매출|금액|수량|비용|실적|점수|값/.test(c.header); })[0] || prof.numCols[0];
      var cats = prof.catCols.filter(function (c) { return c.distinct >= 2 && c.distinct <= 12; });
      rowCol = cats[0] || prof.catCols[0];
      colCol = cats.filter(function (c) { return c !== rowCol && c.distinct <= 6; })[0] ||
        prof.catCols.filter(function (c) { return c !== rowCol; })[0] || null;
      if (!valCol || !rowCol) hasData = false;
    }

    if (hasData) {
      sh.title('다중 조건 집계 — ' + rowCol.header + (colCol ? ' × ' + colCol.header : ''));
      sh.sub('원본 시트의 ' + valCol.header + ' 열을 조건 두 개로 나눠 계산합니다. 원본 값을 고치면 그대로 따라옵니다.');
    } else {
      sh.title('다중 조건 집계 — SUMIFS·COUNTIFS');
      sh.sub('아래 원본 표에 부서·월·금액을 채우면 조건별 집계가 계산됩니다. 지금은 입력 전이라 값이 비어 있습니다.');
    }
    sh.space(1);

    if (hasData) {
      var vRange = rangeOf(src, valCol.idx, src.first, srcLast(src));
      var rRange = rangeOf(src, rowCol.idx, src.first, srcLast(src));
      var cRange = colCol ? rangeOf(src, colCol.idx, src.first, srcLast(src)) : '';
      var rowVals = rowCol.list.slice(0, 8);
      var colVals = colCol ? colCol.list.slice(0, 5) : [];

      if (colVals.length) {
        sh.heading(rowCol.header + ' × ' + colCol.header + ' 교차 집계 (SUMIFS)');
        var xf = sh.first(true);
        var headCols = [{ label: rowCol.header, type: 'text', width: 18 }];
        colVals.forEach(function (cv) { headCols.push({ label: cv, type: 'number', width: 13 }); });
        headCols.push({ label: '합계', type: 'number', width: 15 });
        var crossRows = rowVals.map(function (rv, ri) {
          var r = xf + ri;
          var out = [rv];
          var sum = 0;
          colVals.forEach(function (cv, ci) {
            var part = src.rows.filter(function (dr) {
              return s(dr[rowCol.idx]) === s(rv) && s(dr[colCol.idx]) === s(cv);
            }).reduce(function (a, dr) { var v = num(dr[valCol.idx]); return a + (v === null ? 0 : v); }, 0);
            sum += part;
            out.push(fcell('SUMIFS(' + vRange + ',' + rRange + ',$A' + r + ',' + cRange + ',' + L(ci + 2) + '$' + (xf - 1) + ')', r2(part)));
          });
          out.push(fcell('SUM(B' + r + ':' + L(colVals.length + 1) + r + ')', r2(sum)));
          return out;
        });
        sh.table({
          cols: headCols, rows: crossRows, totals: false,
          note: '각 칸 = SUMIFS(' + valCol.header + ', ' + rowCol.header + ' 조건, ' + colCol.header + ' 조건).'
        });
        sh.space(1);
      }

      sh.heading('조건별 건수·합계·평균·최대·최소');
      var cf = sh.first(true);
      var condRows = rowVals.slice(0, 10).map(function (rv, ri) {
        var r = cf + ri;
        var mine = src.rows.filter(function (dr) { return s(dr[rowCol.idx]) === s(rv); });
        var vals = mine.map(function (dr) { return num(dr[valCol.idx]); }).filter(function (x) { return x !== null; });
        var sum = vals.reduce(function (a, b) { return a + b; }, 0);
        return [
          rv,
          fcell('COUNTIFS(' + rRange + ',$A' + r + ')', mine.length),
          fcell('SUMIFS(' + vRange + ',' + rRange + ',$A' + r + ')', r2(sum)),
          fcell('IFERROR(AVERAGEIFS(' + vRange + ',' + rRange + ',$A' + r + '),0)', vals.length ? r2(sum / vals.length) : 0, XF().decimal),
          fcell('IFERROR(_xlfn.MAXIFS(' + vRange + ',' + rRange + ',$A' + r + '),0)', vals.length ? Math.max.apply(null, vals) : 0),
          fcell('IFERROR(_xlfn.MINIFS(' + vRange + ',' + rRange + ',$A' + r + '),0)', vals.length ? Math.min.apply(null, vals) : 0)
        ];
      });
      sh.table({
        cols: [
          { label: rowCol.header, type: 'text', width: 18 },
          { label: '건수(COUNTIFS)', type: 'number', width: 14 },
          { label: '합계(SUMIFS)', type: 'number', width: 15 },
          { label: '평균(AVERAGEIFS)', type: 'decimal', width: 15 },
          { label: '최대(MAXIFS)', type: 'number', width: 14 },
          { label: '최소(MINIFS)', type: 'number', width: 14 }
        ],
        rows: condRows, totals: false,
        note: '조건은 ' + rowCol.header + ' 한 가지입니다. 두 조건을 함께 쓰는 예는 위 교차 집계입니다.'
      });
      return { sheet: sh, functions: ['SUMIFS', 'COUNTIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS', 'AVERAGE', 'SUM'] };
    }

    /* --- 자료가 없을 때: 입력 표를 먼저 놓고 조건 표가 그 범위를 가리킨다 */
    sh.heading('원본 입력 — 부서·월·금액');
    var sf = sh.first(true);
    var blank = [];
    for (var b = 0; b < 12; b++) blank.push(['', '', '']);
    sh.table({
      cols: [
        { label: '부서', type: 'text', width: 16 },
        { label: '월', type: 'text', width: 10 },
        { label: '금액', type: 'number', width: 14 }
      ],
      rows: blank, totals: false
    });
    var sl = sf + 11;
    sh.space(1);
    sh.heading('조건별 집계 — 조건 칸에 부서 이름을 적으세요');
    var cf2 = sh.first(true);
    var condRows2 = [];
    for (var i2 = 0; i2 < 8; i2++) {
      var r2n = cf2 + i2;
      condRows2.push([
        '',
        fcell('COUNTIFS($A$' + sf + ':$A$' + sl + ',$A' + r2n + ')', ''),
        fcell('SUMIFS($C$' + sf + ':$C$' + sl + ',$A$' + sf + ':$A$' + sl + ',$A' + r2n + ')', ''),
        fcell('IFERROR(AVERAGEIFS($C$' + sf + ':$C$' + sl + ',$A$' + sf + ':$A$' + sl + ',$A' + r2n + '),0)', ''),
        fcell('IFERROR(_xlfn.MAXIFS($C$' + sf + ':$C$' + sl + ',$A$' + sf + ':$A$' + sl + ',$A' + r2n + '),0)', ''),
        fcell('IFERROR(_xlfn.MINIFS($C$' + sf + ':$C$' + sl + ',$A$' + sf + ':$A$' + sl + ',$A' + r2n + '),0)', '')
      ]);
    }
    sh.table({
      cols: [
        { label: '조건(부서)', type: 'text', width: 16 },
        { label: '건수', type: 'number', width: 10 },
        { label: '합계', type: 'number', width: 14 },
        { label: '평균', type: 'decimal', width: 12 },
        { label: '최대', type: 'number', width: 14 },
        { label: '최소', type: 'number', width: 14 }
      ],
      rows: condRows2, totals: false,
      note: '조건 칸에 원본 표에 있는 부서를 적으면 그 조건의 건수·합계·평균·최대·최소가 나옵니다.'
    });
    return { sheet: sh, functions: ['SUMIFS', 'COUNTIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS', 'AVERAGE', 'SUM'] };
  }

  /* ======================================================================
     3) 조회·매칭 — VLOOKUP · HLOOKUP · INDEX/MATCH · XLOOKUP
     ====================================================================== */
  function lookupSheet(f, src) {
    var prof = f && f.prof;
    var hasData = !!(prof && src && src.rows && src.rows.length && prof.numCols.length && prof.catCols.length);
    var keyCol = null, numCols = [];
    if (hasData) {
      keyCol = prof.catCols.filter(function (c) {
        return /코드|번호|사번|제품|품목|지점|부서|이름|key|ID/i.test(c.header);
      })[0] || prof.catCols[0];
      numCols = prof.numCols.slice(0, 2);
      if (!keyCol || !numCols.length) hasData = false;
    }
    var sh = new Sheet('조회 매칭');
    sh.title('조회·매칭 — VLOOKUP · INDEX/MATCH · XLOOKUP');
    sh.sub(hasData
      ? '기준 키는 ' + keyCol.header + ', 값은 ' + numCols.map(function (c) { return c.header; }).join('·') + ' 입니다. 원본 표를 그대로 조회합니다.'
      : '아래 기준표를 채우면 조회 수식이 그 표에서 값을 찾습니다. 지금은 입력 전이라 값이 비어 있습니다.');
    sh.space(1);
    sh.heading('조회 기준 데이터');
    var kFirst = sh.first(true);
    var keys = hasData ? keyCol.list.slice(0, 8) : ['', '', '', '', '', '', '', ''];
    var kLast = kFirst + keys.length - 1;
    var tableCols = hasData
      ? [{ label: keyCol.header, type: 'text', width: 18 }].concat(numCols.map(function (c) {
        return { label: c.header, type: 'number', width: 14 };
      }))
      : [{ label: '키', type: 'text', width: 18 }, { label: '값1', type: 'number', width: 14 }, { label: '값2', type: 'number', width: 14 }];

    function srcIndexFor(key) {
      for (var i = 0; i < src.rows.length; i++) if (s(src.rows[i][keyCol.idx]) === s(key)) return i;
      return -1;
    }
    var baseRows = keys.map(function (k, i) {
      var out = [k];
      var nTargets = tableCols.length - 1;
      for (var c = 0; c < nTargets; c++) {
        if (!hasData) { out.push(''); continue; }
        var col = numCols[c];
        var idx = srcIndexFor(k);
        var v = idx >= 0 && col ? num(src.rows[idx][col.idx]) : '';
        if (idx >= 0 && col) {
          out.push(fcell('IFERROR(' + cellOf(src, col.idx, src.first + idx) + ',"")', v === null ? '' : v));
        } else out.push('');
      }
      return out;
    });
    sh.table({ cols: tableCols, rows: baseRows, totals: false });
    var valRange = q(sh.name) + '!$A$' + kFirst + ':$' + L(tableCols.length) + '$' + kLast;

    sh.space(1);
    sh.heading('키별 조회 결과 — 네 가지 방식');
    var qf = sh.first(true);
    var qRows = keys.map(function (k, i) {
      var lookupRef = 'A' + (kFirst + i);
      var idx = hasData ? srcIndexFor(k) : -1;
      var v1 = idx >= 0 && hasData ? num(src.rows[idx][numCols[0].idx]) : '';
      var v2 = idx >= 0 && hasData && numCols[1] ? num(src.rows[idx][numCols[1].idx]) : '';
      var lastColIdx = tableCols.length;
      return [
        k,
        fcell('IFERROR(VLOOKUP(' + lookupRef + ',' + valRange + ',2,FALSE),"없음")', v1 === null ? '' : v1),
        fcell('IFERROR(INDEX($B$' + kFirst + ':$B$' + kLast + ',MATCH(' + lookupRef + ',$A$' + kFirst + ':$A$' + kLast + ',0)),"없음")', v1 === null ? '' : v1),
        fcell('IFERROR(_xlfn.XLOOKUP(' + lookupRef + ',$A$' + kFirst + ':$A$' + kLast + ',$B$' + kFirst + ':$B$' + kLast + ',"없음"),"없음")', v1 === null ? '' : v1),
        fcell('IFERROR(INDEX(' + valRange + ',MATCH(' + lookupRef + ',$A$' + kFirst + ':$A$' + kLast + ',0),' + lastColIdx + '),"없음")', v2 === null ? '' : v2)
      ];
    });
    sh.table({
      cols: [
        { label: '조회 키', type: 'text', width: 18 },
        { label: (numCols[0] ? numCols[0].header : '값1') + ' · VLOOKUP', type: 'number', width: 18 },
        { label: 'INDEX+MATCH', type: 'number', width: 16 },
        { label: 'XLOOKUP', type: 'number', width: 15 },
        { label: (numCols[1] ? numCols[1].header : '값2') + ' · 2번째 열', type: 'number', width: 16 }
      ],
      rows: qRows, totals: false,
      note: '네 방식을 같은 키로 나란히 두었습니다. 키를 바꾸면 네 칸이 함께 바뀝니다.'
    });

    /* --- HLOOKUP: 지표 이름 → 집계값 (가로 표 — 열이 지표, 아래 행이 값) */
    sh.space(1);
    sh.heading('가로 표 조회 (HLOOKUP)');
    var metricLabels = [];
    var metricValues = [];
    var metricCached = [];
    if (hasData) {
      numCols.forEach(function (c) {
        var sum = src.rows.reduce(function (a, dr) { var v = num(dr[c.idx]); return a + (v === null ? 0 : v); }, 0);
        var vals = src.rows.map(function (dr) { return num(dr[c.idx]); }).filter(function (x) { return x !== null; });
        metricLabels.push(c.header + ' 합계');
        metricValues.push('SUM(' + rangeOf(src, c.idx, src.first, srcLast(src)) + ')');
        metricCached.push(r2(sum));
        metricLabels.push(c.header + ' 평균');
        metricValues.push('IFERROR(AVERAGE(' + rangeOf(src, c.idx, src.first, srcLast(src)) + '),0)');
        metricCached.push(vals.length ? r2(sum / vals.length) : 0);
      });
    } else {
      metricLabels = ['값1 합계', '값1 평균', '값2 합계', '값2 평균'];
      metricValues = [
        'SUM(B' + kFirst + ':B' + kLast + ')',
        'IFERROR(AVERAGE(B' + kFirst + ':B' + kLast + '),0)',
        'SUM(C' + kFirst + ':C' + kLast + ')',
        'IFERROR(AVERAGE(C' + kFirst + ':C' + kLast + '),0)'
      ];
      metricCached = ['', '', '', ''];
    }
    var hf = sh.first(false);
    sh.table({
      header: false,
      cols: metricLabels.map(function (lb) { return { label: lb, type: 'number', width: 15 }; }),
      rows: [
        metricLabels,
        metricValues.map(function (fv, i) { return fcell(fv, metricCached[i]); })
      ],
      totals: false,
      note: '지표 이름으로 값을 찾습니다: =HLOOKUP(지표 이름, 이 표, 2, FALSE)'
    });
    var rangeH = '$A$' + hf + ':$' + L(metricLabels.length) + '$' + (hf + 1);
    var hq = sh.first(true);
    var hlRows = metricLabels.map(function (lb, i) {
      return [lb, fcell('HLOOKUP("' + lb.replace(/"/g, '""') + '",' + rangeH + ',2,FALSE)', metricCached[i])];
    });
    sh.table({
      cols: [{ label: '지표', type: 'text', width: 22 }, { label: 'HLOOKUP 값', type: 'number', width: 18 }],
      rows: hlRows, totals: false
    });
    sh.note('조회 결과가 없으면 "없음" 으로 표시합니다(IFERROR).');
    return { sheet: sh, functions: ['VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH', 'XLOOKUP', 'IFERROR', 'SUM'] };
  }

  /* ======================================================================
     4) 날짜 — DATEDIF · EDATE · EOMONTH · NETWORKDAYS · WORKDAY
     ====================================================================== */
  function datesSheet(f, src) {
    var prof = f && f.prof;
    var hasData = !!(prof && src && src.rows && src.rows.length);
    var dCols = hasData ? pickDates(prof) : [];
    var sh = new Sheet('일정 계산');
    sh.title('일정 계산 — 근속일수·납기·영업일');
    sh.sub(hasData && dCols.length
      ? '원본의 날짜 열(' + dCols.map(function (c) { return c.header; }).join('·') + ')로 근속일수·개월·3개월 후·월말·영업일수를 계산합니다.'
      : '시작일·종료일을 채우면 근속일수·개월·3개월 후·월말·영업일수가 계산됩니다. 지금은 입력 전이라 값이 비어 있습니다.');
    sh.space(1);
    sh.heading('기간 계산');
    var df = sh.first(true);
    var nameCol = hasData && prof.nameCol ? prof.nameCol : null;
    var startCol = dCols[0] || null;
    var endCol = dCols[1] || null;
    var nRows = hasData ? Math.min(15, src.rows.length) : 12;
    var rowsOut = [];
    for (var i = 0; i < nRows; i++) {
      var r = df + i;
      var label = '', startV = '', endV = '', sd = null, ed = null;
      if (hasData) {
        var dr = src.rows[i];
        if (nameCol) label = s(dr[nameCol.idx]);
        if (startCol && serial(dr[startCol.idx]) !== null) { startV = dr[startCol.idx]; sd = C.parseDate(startV); }
        if (endCol && serial(dr[endCol.idx]) !== null) { endV = dr[endCol.idx]; ed = C.parseDate(endV); }
      }
      var days = sd && ed ? Math.round((ed - sd) / 86400000) : '';
      var months = '';
      if (sd && ed) {
        months = (ed.getFullYear() - sd.getFullYear()) * 12 + (ed.getMonth() - sd.getMonth());
        if (ed.getDate() < sd.getDate()) months -= 1;
      }
      rowsOut.push([
        label,
        dateCell(startV),
        dateCell(endV),
        fcell('IFERROR(DATEDIF(B' + r + ',C' + r + ',"D"),"")', days),
        fcell('IFERROR(DATEDIF(B' + r + ',C' + r + ',"M"),"")', months),
        sd ? dateCell(addMonths(sd, 3)) : fcell('IFERROR(EDATE(B' + r + ',3),"")', ''),
        sd ? dateCell(monthEnd(sd)) : fcell('IFERROR(EOMONTH(B' + r + ',0),"")', ''),
        fcell('IFERROR(NETWORKDAYS(B' + r + ',C' + r + '),"")', sd && ed ? workdays(sd, ed) : '')
      ]);
    }
    sh.table({
      cols: [
        { label: '대상', type: 'text', width: 16 },
        { label: '시작일', type: 'date', width: 12 },
        { label: '종료일', type: 'date', width: 12 },
        { label: '근속일수(DATEDIF D)', type: 'number', width: 19 },
        { label: '근속개월(DATEDIF M)', type: 'number', width: 19 },
        { label: '3개월 후(EDATE)', type: 'date', width: 16 },
        { label: '월말(EOMONTH)', type: 'date', width: 15 },
        { label: '영업일수(NETWORKDAYS)', type: 'number', width: 20 }
      ],
      rows: rowsOut, totals: false,
      note: '날짜는 엑셀 날짜 일련번호로 들어갑니다. 날짜 서식(yyyy-mm-dd)이 그대로 적용됩니다.'
    });
    sh.space(1);
    sh.heading('납기·마감 계산');
    var lf = sh.first(true);
    var base = 'B' + lf;
    sh.table({
      cols: [
        { label: '항목', type: 'text', width: 26 },
        { label: '값', type: 'date', width: 16 },
        { label: '수식', type: 'text', width: 48, wrap: true }
      ],
      rows: [
        ['기준일(입력)', { v: '', s: XF().date }, '2026-12-18 처럼 날짜를 넣습니다.'],
        ['영업일 10일 후', fcell('IFERROR(WORKDAY(' + base + ',10),"")', ''), '=WORKDAY(기준일, 10) — 주말을 빼고 셉니다.'],
        ['3개월 후', fcell('IFERROR(EDATE(' + base + ',3),"")', ''), '=EDATE(기준일, 3)'],
        ['분기 마지막 날', fcell('IFERROR(EOMONTH(' + base + ',3-MOD(MONTH(' + base + ')-1,3)),"")', ''), '=EOMONTH(기준일, 3-MOD(MONTH(기준일)-1,3))'],
        ['기준일~3개월 후 영업일수', fcell('IFERROR(NETWORKDAYS(' + base + ',EDATE(' + base + ',3)),"")', ''), '=NETWORKDAYS(기준일, EDATE(기준일,3))']
      ],
      totals: false
    });
    sh.note('값 칸의 서식은 날짜입니다. 수식 결과도 날짜로 표시됩니다.');
    return { sheet: sh, functions: ['DATEDIF', 'EDATE', 'EOMONTH', 'NETWORKDAYS', 'WORKDAY', 'MONTH', 'MOD', 'IFERROR'] };
  }

  /* ======================================================================
     5) 통계 — STDEV.S · STDEV.P · PERCENTILE.INC · MEDIAN · RANK.EQ
     ====================================================================== */
  function statsSheet(f, src) {
    var prof = f && f.prof;
    var hasData = !!(prof && src && src.rows && src.rows.length && prof.numCols.length);
    var cols = hasData ? prof.numCols.slice(0, 3) : [];
    var sh = new Sheet('통계 분석');
    sh.title('통계 분석 — 표준편차·백분위·순위');
    sh.sub(hasData
      ? '원본의 숫자 열 ' + cols.map(function (c) { return c.header; }).join('·') + ' 을 그대로 계산합니다.'
      : '아래 값 칸을 채우면 표준편차·백분위·중앙값이 계산됩니다. 지금은 입력 전이라 값이 비어 있습니다.');
    sh.space(1);

    var inputFirst = 0, inputLast = 0;
    if (!hasData) {
      sh.heading('값 입력');
      inputFirst = sh.first(true);
      var blanks = [];
      for (var i0 = 0; i0 < 24; i0++) blanks.push([i0 + 1, '']);
      sh.table({
        cols: [{ label: '번호', type: 'number', width: 8 }, { label: '값', type: 'number', width: 16 }],
        rows: blanks, totals: false
      });
      inputLast = inputFirst + 23;
      sh.space(1);
    }

    sh.heading('기술 통계');
    var tf = sh.first(true);

    function valsOf(col) {
      if (!hasData) return [];
      return src.rows.map(function (dr) { return num(dr[col.idx]); }).filter(function (x) { return x !== null; });
    }
    function stdev(a, sample) {
      if (a.length < 2) return 0;
      var m = a.reduce(function (x, y) { return x + y; }, 0) / a.length;
      var ss = a.reduce(function (x, y) { return x + (y - m) * (y - m); }, 0);
      return Math.round(Math.sqrt(ss / (sample ? a.length - 1 : a.length)) * 1000) / 1000;
    }
    function pctile(a, p) {
      if (!a.length) return 0;
      var b = a.slice().sort(function (x, y) { return x - y; });
      var rank = (b.length - 1) * p;
      var lo = Math.floor(rank), hi = Math.ceil(rank);
      if (lo === hi) return b[lo];
      return Math.round((b[lo] + (b[hi] - b[lo]) * (rank - lo)) * 1000) / 1000;
    }

    var headStat = hasData
      ? [{ label: '통계량', type: 'text', width: 28 }].concat(cols.map(function (c) {
        return { label: c.header, type: 'decimal', width: 15 };
      }))
      : [{ label: '통계량', type: 'text', width: 28 }, { label: '값', type: 'decimal', width: 16 }];

    function statRow(label, fn, cachedFn, style) {
      var out = [label];
      var targets = hasData ? cols : [null];
      targets.forEach(function (col) {
        var f, v;
        if (hasData) {
          var range = rangeOf(src, col.idx, src.first, srcLast(src));
          f = fn(range);
          v = cachedFn(valsOf(col));
        } else {
          var rng = '$B$' + inputFirst + ':$B$' + inputLast;
          f = fn(rng);
          v = '';
        }
        out.push(fcell(f, v, style || XF().decimal));
      });
      return out;
    }

    sh.table({
      cols: headStat,
      rows: [
        statRow('건수(COUNT)', function (r) { return 'COUNT(' + r + ')'; }, function (a) { return a.length; }, XF().number),
        statRow('평균(AVERAGE)', function (r) { return 'IFERROR(AVERAGE(' + r + '),0)'; }, function (a) { return a.length ? Math.round(a.reduce(function (x, y) { return x + y; }, 0) / a.length * 100) / 100 : 0; }),
        statRow('표준편차 표본(_xlfn.STDEV.S)', function (r) { return 'IFERROR(_xlfn.STDEV.S(' + r + '),0)'; }, function (a) { return stdev(a, true); }),
        statRow('표준편차 모집단(_xlfn.STDEV.P)', function (r) { return 'IFERROR(_xlfn.STDEV.P(' + r + '),0)'; }, function (a) { return stdev(a, false); }),
        statRow('중앙값(MEDIAN)', function (r) { return 'IFERROR(MEDIAN(' + r + '),0)'; }, function (a) { return pctile(a, 0.5); }),
        statRow('25% (_xlfn.PERCENTILE.INC)', function (r) { return 'IFERROR(_xlfn.PERCENTILE.INC(' + r + ',0.25),0)'; }, function (a) { return pctile(a, 0.25); }),
        statRow('75% (_xlfn.PERCENTILE.INC)', function (r) { return 'IFERROR(_xlfn.PERCENTILE.INC(' + r + ',0.75),0)'; }, function (a) { return pctile(a, 0.75); }),
        statRow('최소(MIN)', function (r) { return 'IFERROR(MIN(' + r + '),0)'; }, function (a) { return a.length ? Math.min.apply(null, a) : 0; }),
        statRow('최대(MAX)', function (r) { return 'IFERROR(MAX(' + r + '),0)'; }, function (a) { return a.length ? Math.max.apply(null, a) : 0; }),
        statRow('범위(MAX-MIN)', function (r) { return 'IFERROR(MAX(' + r + ')-MIN(' + r + '),0)'; }, function (a) { return a.length ? Math.max.apply(null, a) - Math.min.apply(null, a) : 0; })
      ],
      totals: false,
      note: '표준편차는 표본(STDEV.S)과 모집단(STDEV.P)을 나란히 두었습니다. 백분위는 포함 방식(PERCENTILE.INC)입니다.'
    });

    sh.space(1);
    sh.heading('상위 값과 석차 (RANK.EQ)');
    var rf = sh.first(true);
    var rankCol = hasData ? cols[0] : null;
    var vals0 = hasData ? valsOf(rankCol) : [];
    var pairs = [];
    if (hasData) {
      pairs = src.rows.map(function (dr, i) {
        var v = num(dr[rankCol.idx]);
        if (v === null) return null;
        return { name: prof.nameCol ? s(dr[prof.nameCol.idx]) || ('행 ' + (i + 1)) : ('행 ' + (i + 1)), v: v };
      }).filter(Boolean).sort(function (a, b) { return b.v - a.v; }).slice(0, 8);
    } else {
      for (var i2 = 0; i2 < 8; i2++) pairs.push({ name: '', v: null });
    }
    var rankRange = hasData ? rangeOf(src, rankCol.idx, src.first, srcLast(src)) : '$B$' + inputFirst + ':$B$' + inputLast;
    var rankRows = pairs.map(function (p, i) {
      var r = rf + i;
      var cached = '';
      if (p.v !== null) cached = 1 + vals0.filter(function (x) { return x > p.v; }).length;
      return [
        p.name,
        p.v === null ? '' : p.v,
        fcell('IFERROR(RANK.EQ(B' + r + ',' + rankRange + ',0),"")', cached)
      ];
    });
    sh.table({
      cols: [
        { label: prof && prof.nameCol ? prof.nameCol.header : '대상', type: 'text', width: 18 },
        { label: rankCol ? rankCol.header : '값', type: 'decimal', width: 14 },
        { label: '석차(RANK.EQ)', type: 'number', width: 14 }
      ],
      rows: rankRows, totals: false,
      note: '같은 값이면 같은 석차를 주고 다음 순위를 건너뜁니다(RANK.EQ).'
    });
    return { sheet: sh, functions: ['COUNT', 'AVERAGE', 'STDEV.S', 'STDEV.P', 'MEDIAN', 'PERCENTILE.INC', 'MIN', 'MAX', 'RANK.EQ', 'IFERROR'] };
  }

  /* ======================================================================
     6) 텍스트 — LEFT · RIGHT · MID · TRIM · TEXTJOIN
     ====================================================================== */
  function textSheet(f, src) {
    var prof = f && f.prof;
    var hasData = !!(prof && src && src.rows && src.rows.length && prof.catCols.length);
    var codeCol = null, nameCol = null;
    if (hasData) {
      codeCol = prof.catCols.filter(function (c) { return /코드|번호|사번|품번|ID|key/i.test(c.header); })[0] || prof.catCols[0];
      nameCol = prof.nameCol && prof.nameCol !== codeCol ? prof.nameCol : null;
    }
    var sh = new Sheet('텍스트 가공');
    sh.title('텍스트 가공 — 코드 분리·공백 정리·문자열 결합');
    sh.sub(hasData
      ? '원본의 ' + codeCol.header + (nameCol ? '·' + nameCol.header : '') + ' 열을 나눠 앞자리·뒷자리·중간값을 뽑습니다.'
      : '원문 칸에 코드나 이름을 넣으면 LEFT·RIGHT·MID·TRIM·TEXTJOIN 결과가 나옵니다.');
    sh.space(1);
    sh.heading('문자열 나누기');
    var tf = sh.first(true);
    var nRows = hasData ? Math.min(20, src.rows.length) : 10;
    var rows = [];
    for (var i = 0; i < nRows; i++) {
      var r = tf + i;
      var dr = hasData ? src.rows[i] : null;
      var code = dr && codeCol ? s(dr[codeCol.idx]) : '';
      var ref = hasData && codeCol ? cellOf(src, codeCol.idx, src.first + i) : 'A' + r;
      rows.push([
        hasData ? fcell('IFERROR(' + ref + ',"")', code) : '',
        fcell('IFERROR(LEFT(' + ref + ',4),"")', code ? code.slice(0, 4) : ''),
        fcell('IFERROR(RIGHT(' + ref + ',3),"")', code ? code.slice(-3) : ''),
        fcell('IFERROR(MID(' + ref + ',5,2),"")', code && code.length >= 5 ? code.slice(4, 6) : ''),
        fcell('IFERROR(TRIM(SUBSTITUTE(' + ref + ',"  "," ")),"")', code ? code.replace(/\s+/g, ' ').trim() : ''),
        fcell('IFERROR(_xlfn.TEXTJOIN("-",TRUE,LEFT(' + ref + ',3),MID(' + ref + ',5,4),RIGHT(' + ref + ',4)),"")',
          code ? [code.slice(0, 3), code.slice(4, 8), code.slice(-4)].filter(function (x) { return x; }).join('-') : '')
      ]);
    }
    sh.table({
      cols: [
        { label: '원문', type: 'text', width: 22 },
        { label: '앞 4자리(LEFT)', type: 'text', width: 16 },
        { label: '뒤 3자리(RIGHT)', type: 'text', width: 16 },
        { label: '5~6번째(MID)', type: 'text', width: 15 },
        { label: '공백 정리(TRIM)', type: 'text', width: 20 },
        { label: '결합(TEXTJOIN)', type: 'text', width: 20 }
      ],
      rows: rows, totals: false,
      note: hasData ? '원본 셀을 직접 가리키므로 원본 코드를 고치면 이 표도 바뀝니다.' : '원문 A열을 채우면 옆 칸이 자동으로 채워집니다.'
    });
    if (nameCol) {
      sh.space(1);
      sh.heading('이름·코드 결합 (TEXTJOIN)');
      var jf = sh.first(true);
      var jRows = [];
      var lim = Math.min(12, src.rows.length);
      for (var j = 0; j < lim; j++) {
        var d2 = src.rows[j];
        var nm = s(d2[nameCol.idx]);
        var cd = s(d2[codeCol.idx]);
        jRows.push([
          nm,
          cd,
          fcell('IFERROR(_xlfn.TEXTJOIN(" / ",TRUE,' + cellOf(src, nameCol.idx, src.first + j) + ',' + cellOf(src, codeCol.idx, src.first + j) + '),"")',
            nm || cd ? [nm, cd].filter(Boolean).join(' / ') : '')
        ]);
      }
      sh.table({
        cols: [
          { label: nameCol.header, type: 'text', width: 18 },
          { label: codeCol.header, type: 'text', width: 18 },
          { label: '결합 결과', type: 'text', width: 28 }
        ],
        rows: jRows, totals: false
      });
    }
    return { sheet: sh, functions: ['LEFT', 'RIGHT', 'MID', 'TRIM', 'SUBSTITUTE', 'TEXTJOIN', 'IFERROR'] };
  }

  /* ======================================================================
     7) 논리·등급 — IFS · SWITCH · IFERROR · AND · OR
     ====================================================================== */
  function logicSheet(f, src) {
    var prof = f && f.prof;
    var hasData = !!(prof && src && src.rows && src.rows.length && prof.numCols.length);
    var scoreCol = hasData ? (prof.score || prof.numCols[0]) : null;
    function pickStatus() {
      if (!hasData) return null;
      var prefer = prof.catCols.filter(function (c) { return /상태|진행|단계|구분|구분/.test(c.header); })[0];
      if (prefer) return prefer;
      return prof.catCols.filter(function (c) {
        return c.list.some(function (v) { return /완료|진행|보류/.test(v); });
      })[0] || prof.catCols.filter(function (c) { return c.distinct >= 2 && c.distinct <= 6; })[0] || null;
    }
    var catCol = pickStatus();
    var sh = new Sheet('논리 등급');
    sh.title('논리·등급 — IFS · SWITCH · IFERROR');
    sh.sub(hasData
      ? scoreCol.header + ' 열을 IFS 로 나누고, AND/OR 로 두 조건을 함께 판정합니다.'
      : '점수와 상태를 채우면 IFS 등급·SWITCH 표시·AND/OR 판정이 계산됩니다.');
    sh.space(1);
    sh.heading('등급·판정');
    var tf = sh.first(true);
    var nRows = hasData ? Math.min(20, src.rows.length) : 12;

    /* 등급 기준: 점수(0~100) 열이면 90/80/70/60, 그 밖의 숫자 열이면 실제 분포의 사분위수 */
    var isScore = !!(scoreCol && scoreCol.min >= 0 && scoreCol.max <= 100 && /점수|성적|평가|고과|만족도|달성률|비율|점$/.test(scoreCol.header));
    var vals = hasData ? src.rows.map(function (dr) { return num(dr[scoreCol.idx]); }).filter(function (x) { return x !== null; }) : [];
    function pctile(a, p) {
      if (!a.length) return 0;
      var b = a.slice().sort(function (x, y) { return x - y; });
      var rank = (b.length - 1) * p;
      var lo = Math.floor(rank), hi = Math.ceil(rank);
      if (lo === hi) return b[lo];
      return b[lo] + (b[hi] - b[lo]) * (rank - lo);
    }
    var th = isScore ? [90, 80, 70, 60] : (vals.length ? [pctile(vals, 0.75), pctile(vals, 0.5), pctile(vals, 0.25), 0] : [90, 80, 70, 60]);
    th = th.map(function (x) { return Math.round(x * 100) / 100; });
    var gradeNote = isScore ? '점수 90/80/70/60 기준' : (vals.length ? scoreCol.header + ' 사분위(75%·50%·25%) 기준' : '기본 점수 기준');
    var range = hasData ? rangeOf(src, scoreCol.idx, src.first, srcLast(src)) : '';

    var rows = [];
    for (var i = 0; i < nRows; i++) {
      var r = tf + i;
      var v = '', nm = '', cat = '';
      if (hasData) {
        v = num(src.rows[i][scoreCol.idx]);
        nm = prof.nameCol ? s(src.rows[i][prof.nameCol.idx]) : '';
        cat = catCol ? s(src.rows[i][catCol.idx]) : '';
      }
      var ref = hasData ? cellOf(src, scoreCol.idx, src.first + i) : 'B' + r;
      var catRef = hasData && catCol ? cellOf(src, catCol.idx, src.first + i) : 'C' + r;
      var grade = '';
      if (v !== null && v !== '') {
        grade = v >= th[0] ? 'A' : v >= th[1] ? 'B' : v >= th[2] ? 'C' : 'D';
      }
      var sw = /완료|진행|보류/.test(cat) ? (cat === '완료' ? '마감' : cat === '보류' ? '대기' : '진행 중') : (cat ? '확인' : '');
      var andF, orF, andV = '', orV = '';
      if (hasData) {
        andF = 'IFERROR(IF(AND(' + ref + '>=AVERAGE(' + range + '),' + ref + '>0),"기준 이상","기준 미만"),"기준 미만")';
        orF = 'IFERROR(IF(OR(' + ref + '=MAX(' + range + '),' + ref + '=MIN(' + range + ')),"최고/최저","범위 안"),"범위 안")';
        if (v !== null) {
          var avg = vals.reduce(function (a, b) { return a + b; }, 0) / (vals.length || 1);
          andV = (v >= avg && v > 0) ? '기준 이상' : '기준 미만';
          orV = (v === Math.max.apply(null, vals) || v === Math.min.apply(null, vals)) ? '최고/최저' : '범위 안';
        }
      } else {
        andF = 'IFERROR(IF(AND(' + ref + '>=70,' + ref + '<=100),"정상","확인 필요"),"확인 필요")';
        orF = 'IFERROR(IF(OR(' + ref + '<60,' + ref + '>95),"재검토","유지"),"재검토")';
      }
      rows.push([
        nm,
        hasData ? (v === null ? '' : v) : '',
        hasData ? cat : '',
        fcell('IFERROR(_xlfn.IFS(' + ref + '>=' + th[0] + ',"A",' + ref + '>=' + th[1] + ',"B",' + ref + '>=' + th[2] + ',"C",TRUE,"D"),"D")', grade),
        fcell('IFERROR(_xlfn.SWITCH(' + catRef + ',"완료","마감","진행","진행 중","보류","대기","확인"),"확인")', sw),
        fcell(andF, andV),
        fcell(orF, orV)
      ]);
    }
    sh.table({
      cols: [
        { label: prof && prof.nameCol ? prof.nameCol.header : '대상', type: 'text', width: 16 },
        { label: scoreCol ? scoreCol.header : '점수', type: 'decimal', width: 14 },
        { label: catCol ? catCol.header : '상태', type: 'text', width: 12 },
        { label: '등급(IFS)', type: 'text', width: 12 },
        { label: '상태 표시(SWITCH)', type: 'text', width: 16 },
        { label: 'AND 판정', type: 'text', width: 14 },
        { label: 'OR 판정', type: 'text', width: 14 }
      ],
      rows: rows, totals: false,
      note: gradeNote + ' · IFS 는 위에서부터 처음 맞는 조건을 쓰고, 마지막 TRUE 는 "그 외" 입니다.'
    });
    return { sheet: sh, functions: ['IFS', 'SWITCH', 'IF', 'AND', 'OR', 'AVERAGE', 'MAX', 'MIN', 'IFERROR'] };
  }

  /* ======================================================================
     요청 해석 — 어떤 함수군을 만들어야 하는가
     ====================================================================== */
  var FAMILIES = [
    {
      id: 'finance', label: '재무 함수(PMT·NPV·IRR)',
      re: /(대출|상환|할부|원리금|이자|투자안|순현재가치|내부수익률|NPV|IRR|PMT|PPMT|IPMT|NPER|FV|PV\b|적금|연금|자본\s*예산)/i,
      build: function () { return financeSheet(); }
    },
    {
      id: 'multi', label: '다중 조건 집계(SUMIFS·COUNTIFS)',
      re: /(SUMIFS|COUNTIFS|AVERAGEIFS|MAXIFS|MINIFS|다중\s*조건|복수\s*조건|조건\s*(두|2)\s*개|교차\s*집계|조건별\s*(집계|합계|평균))/i,
      build: multiSheet
    },
    {
      id: 'lookup', label: '조회·매칭(VLOOKUP·INDEX/MATCH·XLOOKUP)',
      re: /(VLOOKUP|HLOOKUP|XLOOKUP|INDEX\s*[·+\/]?\s*MATCH|조회\s*함수|키로\s*찾|코드별로\s*찾|매칭|lookup)/i,
      build: lookupSheet
    },
    {
      id: 'dates', label: '날짜 함수(DATEDIF·NETWORKDAYS)',
      re: /(DATEDIF|EDATE|EOMONTH|NETWORKDAYS|WORKDAY|근속|재직\s*일|연차|납기|마감일|영업일|개월\s*후|만기일)/i,
      build: datesSheet
    },
    {
      id: 'stats', label: '통계 함수(STDEV.S·PERCENTILE.INC)',
      re: /(STDEV|표준\s*편차|PERCENTILE|백분위|중앙값|MEDIAN|분산|변동성|석차|RANK)/i,
      build: statsSheet
    },
    {
      id: 'text', label: '텍스트 함수(LEFT·MID·TEXTJOIN)',
      re: /(TEXTJOIN|CONCAT|LEFT\s*함수|RIGHT\s*함수|MID\s*함수|TRIM|문자열\s*(나누|분리|결합)|코드\s*분리|사번\s*분리|앞\s*\d*\s*자리)/i,
      build: textSheet
    },
    {
      id: 'logic', label: '논리 함수(IFS·SWITCH)',
      re: /(IFS|SWITCH|IFERROR|다중\s*조건\s*(판정|등급)|등급\s*(구간|나누)|구간별\s*판정|조건\s*여러)/i,
      build: logicSheet
    }
  ];

  function detect(text) {
    var t = s(text);
    if (!t) return [];
    return FAMILIES.filter(function (fam) { return fam.re.test(t); });
  }

  function build(f, plan, src) {
    var text = s(plan && plan.raw) || '';
    var fams = detect(text);
    var sheets = [], functions = [], labels = [], checks = [];
    fams.forEach(function (fam) {
      try {
        var out = fam.build(f, src);
        if (!out || !out.sheet) return;
        var name = out.sheet.name;
        var n = 2;
        while (sheets.some(function (x) { return x.name === name; })) { name = out.sheet.name + ' ' + n; n += 1; }
        out.sheet.name = name;
        sheets.push(out.sheet);
        functions = functions.concat(out.functions || []);
        labels.push(fam.label);
        checks.push({ id: 'fn-' + fam.id, label: fam.label, met: true, evidence: '시트 "' + name + '" — ' + (out.functions || []).join(' · ') });
      } catch (err) {
        checks.push({ id: 'fn-' + fam.id, label: fam.label, met: false, evidence: '생성 실패: ' + (err && err.message || err) });
      }
    });
    var uniq = [];
    functions.forEach(function (fn) { if (uniq.indexOf(fn) < 0) uniq.push(fn); });
    return { sheets: sheets, functions: uniq, labels: labels, checks: checks };
  }

  ATC.formula = {
    FAMILIES: FAMILIES,
    detect: detect,
    build: build,
    financeSheet: financeSheet,
    multiSheet: multiSheet,
    lookupSheet: lookupSheet,
    datesSheet: datesSheet,
    statsSheet: statsSheet,
    textSheet: textSheet,
    logicSheet: logicSheet,
    serial: serial
  };
})(window);
