/* ==========================================================================
   문서 자동화 · sheet.js
   엑셀 워크북 모델 — 실제 수식·피벗·차트·조건부 서식·드롭다운
   · 판정(=IF) · 집계(=COUNTIF/AVERAGE/RANK.EQ) · 피벗(SUMIFS·INDEX/MATCH)
   · 모든 값은 셀 범위를 가리키므로 숫자를 고치면 다시 계산된다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var AN = ATC.analyze;
  var XL = ATC.xlsx.XF;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function L(n) { return ATC.xlsx.colLetter(n); }
  function n0(v) { return v === null || v === undefined || !isFinite(v) ? '—' : C.fmtNum(v, 0); }
  function n1(v) { return v === null || v === undefined || !isFinite(v) ? '—' : C.fmtNum(v, 1); }
  function pct(a, b) { return b ? a / b : 0; }
  function isNum(v) { return typeof v === 'number' && isFinite(v); }
  function q(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }

  /* 표의 열 → 엑셀 열(타입 포함) */
  function columnsOf(prof) {
    return prof.headers.map(function (h, i) {
      var nc = prof.numCols.filter(function (c) { return c.idx === i; })[0];
      var wrap = h.length >= 8;
      return {
        label: h,
        type: nc ? (nc.int ? 'number' : 'decimal') : 'text',
        wrap: wrap,
        width: nc ? 11 : Math.min(26, Math.max(10, h.length * 2 + 4))
      };
    });
  }
  function rowsOf(prof) {
    return prof.rows.map(function (r) {
      return prof.headers.map(function (h, i) {
        var nc = prof.numCols.filter(function (c) { return c.idx === i; })[0];
        if (nc) {
          var n = AN.num(r[i]);
          return n === null ? '' : n;
        }
        return s(r[i]);
      });
    });
  }

  /* ------------------------------------------------------- 수식 셀 도우미 */
  function fCell(formula, cached, style) {
    return { f: formula, v: cached === undefined ? '' : cached, s: style === undefined ? XL.number : style };
  }

  /* ======================================================================
     1) 판정 워크북 — 점수 기준 합격/불합격
     ====================================================================== */
  function judgeBook(f, plan) {
    var prof = f.prof;
    var jd = f.jd;
    var book = { title: plan.title, sheets: [], charts: [], pivots: [] };
    var cols = columnsOf(prof);
    var rows = rowsOf(prof);
    var scoreIdx = jd.col.idx;
    var k = cols.length;
    var resultName = jd.mode === 'grade' ? '등급' : '판정';
    var resultCol = k;          /* 0-based */
    var rankCol = k + 1;
    var firstData = 5;          /* 제목1·부제2·빈3·헤더4 */
    var lastData = firstData + rows.length - 1;
    var scoreLetter = L(scoreIdx + 1);
    var resLetter = L(resultCol + 1);
    var rankLetter = L(rankCol + 1);

    var extCols = cols.concat([
      { label: resultName, type: 'text', width: 10 },
      { label: '석차', type: 'number', width: 8 }
    ]);

    var verdictFormula, verdictCalc;
    if (jd.mode === 'grade') {
      var ladder = jd.ladder;
      verdictFormula = function (ref) {
        var body = '"' + (jd.elseLabel || '미달') + '"';
        for (var i = ladder.length - 1; i >= 0; i--) {
          body = 'IF(' + ref + '>=' + ladder[i].min + ',"' + ladder[i].label + '",' + body + ')';
        }
        return 'IF(' + ref + '="","",' + body + ')';
      };
      verdictCalc = function (dataRow) {
        var v = AN.num(dataRow[scoreIdx]);
        if (v === null) return '';
        for (var i = 0; i < ladder.length; i++) if (v >= ladder[i].min) return ladder[i].label;
        return jd.elseLabel || '미달';
      };
    } else {
      var op = jd.op;
      verdictFormula = function (ref) {
        var cond = ref + op.replace('>=', '>=').replace('<=', '<=') + jd.threshold;
        return 'IF(' + ref + '="","",IF(' + ref + op + jd.threshold + ',"' + jd.yes + '","' + jd.no + '"))';
      };
      verdictCalc = function (dataRow) {
        var v = AN.num(dataRow[scoreIdx]);
        if (v === null) return '';
        var ok = op === '>=' ? v >= jd.threshold : op === '>' ? v > jd.threshold : op === '<' ? v < jd.threshold : v <= jd.threshold;
        return ok ? jd.yes : jd.no;
      };
    }

    extCols[resultCol].formula = function (r) { return verdictFormula(L(scoreIdx + 1) + r); };
    extCols[resultCol].calc = function (dr) { return verdictCalc(dr); };
    extCols[resultCol].style = XL.center;
    extCols[rankCol].formula = function (r) {
      return 'IF(' + L(scoreIdx + 1) + r + '="","",RANK.EQ(' + L(scoreIdx + 1) + r + ',$' + scoreLetter + '$' + firstData + ':$' + scoreLetter + '$' + lastData + ',0))';
    };
    extCols[rankCol].calc = function (dr) {
      var v = AN.num(dr[scoreIdx]);
      if (v === null) return '';
      var rank = 1;
      rows.forEach(function (rw) { var x = AN.num(rw[scoreIdx]); if (x !== null && x > v) rank += 1; });
      return rank;
    };

    /* xlsx.js 의 table 은 col.formula 를 '문자열'로만 받는다 → 함수를 문자열로 풀어 둔다 */
    extCols[resultCol].formula = null;
    extCols[rankCol].formula = null;

    var dataRows = rows.map(function (rw, ri) {
      var r = firstData + ri;
      var out = rw.slice();
      out[resultCol] = { f: verdictFormula(L(scoreIdx + 1) + r), v: verdictCalc(rw), s: XL.center };
      out[rankCol] = {
        f: 'IF(' + L(scoreIdx + 1) + r + '="","",RANK.EQ(' + L(scoreIdx + 1) + r + ',$' + scoreLetter + '$' + firstData + ':$' + scoreLetter + '$' + lastData + ',0))',
        v: (function () {
          var v = AN.num(rw[scoreIdx]);
          if (v === null) return '';
          var rank = 1;
          rows.forEach(function (x) { var y = AN.num(x[scoreIdx]); if (y !== null && y > v) rank += 1; });
          return rank;
        })(),
        s: XL.center
      };
      return out;
    });

    book.sheets.push({
      name: '평가 결과',
      tabSelected: true,
      blocks: [
        { t: 'title', text: plan.title + ' — ' + resultName + ' 결과' },
        { t: 'sub', text: '기준: ' + criteriaText(jd) + ' · 대상 ' + rows.length + '명 · 원본 ' + f.sourceLabel },
        { t: 'space', h: 1 },
        { t: 'table', cols: extCols, rows: dataRows, totals: false, autofilter: true }
      ],
      conditionalFormats: [
        {
          sqref: resLetter + firstData + ':' + resLetter + lastData,
          rules: [
            { type: 'cellIs', operator: 'equal', formulas: ['"' + (jd.mode === 'grade' ? jd.ladder[0].label : jd.yes) + '"'], dxfId: 0 },
            { type: 'cellIs', operator: 'equal', formulas: ['"' + (jd.mode === 'grade' ? (jd.elseLabel || '미달') : jd.no) + '"'], dxfId: 1 }
          ]
        },
        {
          sqref: scoreLetter + firstData + ':' + scoreLetter + lastData,
          rules: [{ type: 'dataBar', color: 'FF638EC6', cfvo: [{ type: 'min' }, { type: 'max' }] }]
        }
      ],
      dataValidations: [
        {
          type: 'decimal', operator: 'between', formula1: '0', formula2: '100',
          sqref: scoreLetter + firstData + ':' + scoreLetter + lastData,
          promptTitle: jd.col.header, prompt: '0~100 사이 숫자를 넣습니다. 비워 두면 판정하지 않습니다.',
          errorTitle: '범위 초과', error: '0~100 사이 숫자만 넣을 수 있습니다.'
        }
      ]
    });

    /* ---------------- 집계 시트 */
    var S1 = '평가 결과';
    var resRange = q(S1) + '!$' + resLetter + '$' + firstData + ':$' + resLetter + '$' + lastData;
    var scoreRange = q(S1) + '!$' + scoreLetter + '$' + firstData + ':$' + scoreLetter + '$' + lastData;
    var target = rows.length;

    var summaryCats, summaryVals;
    if (jd.mode === 'grade') {
      summaryCats = jd.ladder.map(function (g) { return g.label; }).concat([jd.elseLabel || '미달']);
      summaryVals = summaryCats.map(function (c) { return jd.dist[c] || 0; });
    } else {
      summaryCats = [jd.yes, jd.no];
      summaryVals = [jd.pass, jd.fail];
    }

    var sumRows = summaryCats.map(function (cat, i) {
      return [
        cat,
        fCell('COUNTIF(' + resRange + ',"' + cat + '")', summaryVals[i], XL.number),
        fCell('IFERROR(B' + (9 + i) + '/$B$' + (9 + summaryCats.length) + ',0)', pct(summaryVals[i], target), XL.pct)
      ];
    });
    sumRows.push([
      '합계',
      fCell('COUNTA(' + scoreRange + ')', target, XL.number),
      fCell('IFERROR(B' + (9 + summaryCats.length) + '/$B$' + (9 + summaryCats.length) + ',0)', target ? 1 : 0, XL.pct)
    ]);

    var avgYes = AN.num(jd.col.values.length ? null : null);
    var yesVals = [], noVals = [];
    rows.forEach(function (rw, i) {
      var v = AN.num(rw[scoreIdx]);
      if (v === null) return;
      var verdict = verdictCalc(rw);
      if (verdict === (jd.mode === 'grade' ? jd.ladder[0].label : jd.yes)) yesVals.push(v);
      else noVals.push(v);
    });
    function avg(a) { return a.length ? a.reduce(function (x, y) { return x + y; }, 0) / a.length : 0; }

    var avgCats = jd.mode === 'grade' ? [jd.ladder[0].label, jd.elseLabel || '미달'] : [jd.yes, jd.no];
    var avgValsA = jd.mode === 'grade' ? yesVals : yesVals;
    var avgValsB = jd.mode === 'grade' ? noVals : noVals;
    var avgFirst = 9 + summaryCats.length + 4;   /* 합계행(9+n) + 빈행 + 헤딩 + 헤더 */
    var avgHeader = avgFirst - 2;                 /* 헤더 행 */
    var avgBody1 = avgFirst;
    var avgBody2 = avgFirst + 1;

    book.sheets.push({
      name: '집계',
      blocks: [
        { t: 'title', text: '집계 — ' + plan.title },
        { t: 'sub', text: '아래 숫자는 위 시트의 수식을 그대로 읽습니다. 점수를 고치면 여기도 바뀝니다.' },
        { t: 'space', h: 1 },
        {
          t: 'kpi', items: [
            { label: '대상 인원', formula: 'COUNTA(' + scoreRange + ')', cached: target },
            { label: jd.mode === 'grade' ? jd.ladder[0].label + ' 인원' : jd.yes + ' 인원', formula: 'COUNTIF(' + resRange + ',"' + (jd.mode === 'grade' ? jd.ladder[0].label : jd.yes) + '")', cached: summaryVals[0] || 0 },
            { label: '평균 점수', formula: 'IFERROR(AVERAGE(' + scoreRange + '),0)', cached: Math.round(avg(jd.col.values) * 100) / 100 },
            { label: '최고 점수', formula: 'MAX(' + scoreRange + ')', cached: jd.col.max || 0 },
            { label: '최저 점수', formula: 'MIN(' + scoreRange + ')', cached: jd.col.min || 0 }
          ]
        },
        { t: 'space', h: 1 },
        { t: 'heading', text: jd.mode === 'grade' ? '등급 분포' : '판정 분포' },
        { t: 'table', cols: [{ label: '구분', type: 'text', width: 12 }, { label: '인원', type: 'number', width: 10 }, { label: '비중', type: 'pct', width: 10 }], rows: sumRows, totals: false },
        { t: 'space', h: 1 },
        { t: 'heading', text: (jd.mode === 'grade' ? '등급별' : '판정별') + ' 평균 점수' },
        {
          t: 'table',
          cols: [{ label: '구분', type: 'text', width: 12 }, { label: '평균 점수', type: 'decimal', width: 12 }, { label: '인원', type: 'number', width: 10 }],
          rows: [
            [avgCats[0], fCell('IFERROR(AVERAGEIF(' + resRange + ',"' + avgCats[0] + '",' + scoreRange + '),0)', Math.round(avg(avgValsA) * 100) / 100, XL.decimal), fCell('COUNTIF(' + resRange + ',"' + avgCats[0] + '")', avgValsA.length, XL.number)],
            [avgCats[1], fCell('IFERROR(AVERAGEIF(' + resRange + ',"' + avgCats[1] + '",' + scoreRange + '),0)', Math.round(avg(avgValsB) * 100) / 100, XL.decimal), fCell('COUNTIF(' + resRange + ',"' + avgCats[1] + '")', avgValsB.length, XL.number)]
          ],
          totals: false
        },
        { t: 'note', text: '합격률 = 합격 인원 ÷ 점수가 입력된 인원. 빈 칸은 분모에서 빠집니다.' }
      ],
      charts: true
    });

    book.charts.push({
      sheetIndex: 1, type: 'doughnut', title: jd.mode === 'grade' ? '등급 분포' : '판정 분포',
      catCol: 'A', cats: summaryCats,
      series: [{ name: '인원', col: 'B', values: summaryVals }],
      firstRow: 9, lastRow: 8 + summaryCats.length, dataLabels: true, legend: 'right'
    });
    book.charts.push({
      sheetIndex: 1, type: 'col', title: avgCats[0] + ' / ' + avgCats[1] + ' 평균 점수',
      catCol: 'A', cats: avgCats,
      series: [{ name: '평균 점수', col: 'B', values: [Math.round(avg(avgValsA) * 10) / 10, Math.round(avg(avgValsB) * 10) / 10] }],
      firstRow: avgBody1, lastRow: avgBody2, numFmt: '0.0', dataLabels: true, legend: 'none'
    });

    /* ---------------- 기준·수식 안내 */
    book.sheets.push({
      name: '기준과 수식',
      blocks: [
        { t: 'title', text: '판정 기준과 수식' },
        { t: 'sub', text: '엑셀에서 점수만 고치면 판정·석차·집계가 다시 계산됩니다.' },
        { t: 'space', h: 1 },
        {
          t: 'table',
          cols: [{ label: '항목', type: 'text', width: 16 }, { label: '내용', type: 'text', width: 60, wrap: true }],
          rows: [
            ['기준 열', jd.col.header + ' (' + L(scoreIdx + 1) + '열)'],
            ['기준', criteriaText(jd)],
            ['판정 수식', '=IF(' + scoreLetter + firstData + '="","",' + (jd.mode === 'grade' ? 'IF(… "' + jd.ladder[0].label + '" …)' : 'IF(' + scoreLetter + firstData + opText(jd.op) + jd.threshold + ',"' + jd.yes + '","' + jd.no + '"))')],
            ['석차 수식', '=RANK.EQ(' + scoreLetter + firstData + ',$' + scoreLetter + '$' + firstData + ':$' + scoreLetter + '$' + lastData + ',0)'],
            ['집계 수식', '=COUNTIF / =AVERAGE / =AVERAGEIF / =MAX / =MIN'],
            ['조건부 서식', resultName + ' 열: ' + (jd.mode === 'grade' ? jd.ladder[0].label : jd.yes) + ' 초록, ' + (jd.mode === 'grade' ? jd.elseLabel || '미달' : jd.no) + ' 빨강 · 점수 열: 데이터 막대'],
            ['입력 규칙', '점수는 0~100. 비우면 판정하지 않고 집계 분모에서도 빠집니다.'],
            ['원본', f.sourceLabel]
          ],
          totals: false
        }
      ]
    });

    book.sheets.forEach(function (sh, i) { if (i === 0) sh.tabSelected = true; });
    return book;
  }

  function opText(op) {
    return op === '>=' ? '>=' : op === '>' ? '>' : op === '<' ? '<' : '<=';
  }
  function criteriaText(jd) {
    if (jd.mode === 'grade') {
      return jd.ladder.map(function (g) { return g.min + '점 이상 ' + g.label; }).join(', ') + ', 그 아래 ' + (jd.elseLabel || '미달');
    }
    return jd.col.header + ' ' + jd.threshold + '점 ' + ATC.prompt.OP_TEXT[jd.op] + ' ' + jd.yes + ', 그 외 ' + jd.no;
  }

  /* ======================================================================
     2) 피벗·대시보드 워크북
     ====================================================================== */
  function pivotBook(f, plan) {
    var prof = f.prof;
    var pv = f.pivot;
    var book = { title: plan.title, sheets: [], charts: [], pivots: [] };
    var cols = columnsOf(prof);
    var rows = rowsOf(prof);
    var firstData = 5;
    var lastData = firstData + rows.length - 1;
    var srcName = '원본 데이터';
    var ref = 'A4:' + L(cols.length) + lastData;

    /* --- 원본 */
    book.sheets.push({
      name: srcName,
      tabSelected: true,
      blocks: [
        { t: 'title', text: plan.title + ' — 원본 데이터' },
        { t: 'sub', text: '이 표를 고치고 피벗을 새로 고치면(Alt+F5) 피벗·차트·KPI 가 함께 바뀝니다. · ' + f.sourceLabel },
        { t: 'space', h: 1 },
        { t: 'table', cols: cols, rows: rows, totals: false, autofilter: true }
      ],
      conditionalFormats: prof.numCols.length ? [{
        sqref: L(prof.numCols[0].idx + 1) + firstData + ':' + L(prof.numCols[0].idx + 1) + lastData,
        rules: [{ type: 'dataBar', color: 'FF638EC6', cfvo: [{ type: 'min' }, { type: 'max' }] }]
      }] : undefined,
      dataValidations: plan.pivot.wants.dropdown ? [{
        type: 'list', options: ['완료', '진행', '보류'], sqref: 'A' + firstData + ':A' + lastData,
        promptTitle: '상태', prompt: '완료 / 진행 / 보류 중에서 고릅니다.'
      }] : undefined
    });

    /* --- 피벗 */
    var pvSpec = {
      name: 'PivotTable1',
      sheetIndex: 1,
      mark: 'pivot1',
      source: {
        sheet: srcName, ref: ref,
        headers: prof.headers, rows: rows,
        types: prof.headers.map(function (h, i) {
          return prof.numCols.some(function (c) { return c.idx === i; }) ? 'number' : 'text';
        })
      },
      rowFields: [pv.rowCol.header],
      colFields: pv.colCol ? [pv.colCol.header] : [],
      values: [{ field: pv.valCol ? pv.valCol.header : prof.headers[0], fn: pv.fn, caption: pv.fnLabel + (pv.valCol ? ': ' + pv.valCol.header : '') }],
      style: 'PivotStyleMedium9'
    };
    var calc = ATC.pivot.compute(pvSpec);
    var gridRows = [calc.header].concat(calc.body).concat([calc.total]);
    book.pivots.push(pvSpec);
    book.sheets.push({
      name: '피벗 분석',
      blocks: [
        { t: 'title', text: '피벗 분석 — ' + pv.rowCol.header + ' 기준' },
        { t: 'sub', text: '엑셀에서 열면 원본 표 기준으로 스스로 새로 고칩니다(네이티브 피벗).' },
        { t: 'space', h: 1 },
        { t: 'grid', rows: gridRows, headerRows: 1, mark: 'pivot1', totalRow: true, types: calc.colTypes }
      ]
    });

    /* --- 요약 (수식) */
    var rowL = L(pv.rowCol.idx + 1);
    var valL = pv.valCol ? L(pv.valCol.idx + 1) : '';
    var vRange = valL && pv.valCol ? q(srcName) + '!$' + valL + '$' + firstData + ':$' + valL + '$' + lastData : '';
    var rRange = q(srcName) + '!$' + rowL + '$' + firstData + ':$' + rowL + '$' + lastData;
    var sumHead = [
      { t: 'title', text: '요약 — ' + pv.rowCol.header + '별 ' + pv.fnLabel },
      { t: 'sub', text: 'SUMIF·AVERAGEIF·RANK.EQ 로 계산합니다. 원본 값을 고치면 그대로 따라옵니다.' },
      { t: 'space', h: 1 }
    ];
    var sumFirst = ATC.xlsx.rowsUsed(sumHead) + 2;   /* 헤더 다음 첫 데이터 행 */
    var sumRows = pv.groups.slice(0, 12).map(function (g, i) {
      var r = sumFirst + i;
      var totalCache = pv.fn === 'average' ? g.avg : g.sum;
      var totalRowGuess = sumFirst + (pv.groups.length > 12 ? 13 : pv.groups.length);
      var formula = pv.valCol
        ? (pv.fn === 'average' ? 'IFERROR(AVERAGEIF(' + rRange + ',A' + r + ',' + vRange + '),0)'
          : pv.fn === 'count' ? 'COUNTIF(' + rRange + ',A' + r + ')'
            : 'SUMIF(' + rRange + ',A' + r + ',' + vRange + ')')
        : 'COUNTIF(' + rRange + ',A' + r + ')';
      return [
        g.key,
        fCell(formula, totalCache === null ? 0 : Math.round(totalCache * 100) / 100, pv.fn === 'average' ? XL.decimal : XL.number),
        fCell('IFERROR(B' + r + '/$B$' + totalRowGuess + ',0)', pct(g.sum, pv.total), XL.pct),
        fCell('IFERROR(RANK.EQ(B' + r + ',$B$' + sumFirst + ':$B$' + (sumFirst + Math.min(12, pv.groups.length) - 1) + ',0),0)',
          rankOf(pv.groups, g), XL.center)
      ];
    });
    /* 그룹이 12개를 넘으면 나머지를 합쳐 한 줄로 */
    if (pv.groups.length > 12) {
      var rest = pv.groups.slice(12);
      sumRows.push([
        '외 ' + rest.length + '곳',
        fCell('SUM(B' + sumFirst + ':B' + (sumFirst + 11) + ')', Math.round(rest.reduce(function (a, g) { return a + (pv.fn === 'average' ? (g.avg || 0) : g.sum); }, 0) * 100) / 100, XL.number),
        fCell('IFERROR(B' + (sumFirst + 12) + '/$B$' + (sumFirst + 13) + ',0)', pct(rest.reduce(function (a, g) { return a + g.sum; }, 0), pv.total), XL.pct),
        fCell('', '', XL.center)
      ]);
    }
    sumRows.push([
      '합계',
      pv.valCol ? fCell('SUM(' + vRange + ')', pv.total, XL.number) : fCell('COUNTA(' + rRange + ')', prof.rowCount, XL.number),
      { v: 1, s: XL.pct },
      fCell('', '', XL.center)
    ]);

    var totalRowNum = sumFirst + sumRows.length - 1;

    book.sheets.push({
      name: '요약',
      blocks: sumHead.concat([
        {
          t: 'table',
          cols: [
            { label: pv.rowCol.header, type: 'text', width: 16 },
            { label: (pv.valCol ? pv.valCol.header + ' ' : '') + pv.fnLabel, type: pv.fn === 'average' ? 'decimal' : 'number', width: 16 },
            { label: '비중', type: 'pct', width: 10 },
            { label: '순위', type: 'number', width: 8 }
          ],
          rows: sumRows, totals: false, autofilter: false
        },
        { t: 'space', h: 1 },
        { t: 'note', text: '합계 행은 원본 전체를 다시 더한 값입니다. 비중은 합계 대비 비율입니다.' }
      ])
    });

    /* --- 대시보드 */
    var groupSpan = Math.min(12, pv.groups.length);
    var lastGroupRow = sumFirst + groupSpan - 1;
    var dashBlocks = [
      { t: 'title', text: '대시보드 — ' + plan.title },
      { t: 'sub', text: 'KPI 와 차트는 요약 시트의 셀을 가리킵니다. 숫자를 바꾸면 그래프도 바뀝니다.' },
      { t: 'space', h: 1 },
      {
        t: 'kpi', items: [
          { label: '집계 단위', formula: 'COUNTA(요약!A' + sumFirst + ':A' + lastGroupRow + ')', cached: pv.groups.length },
          { label: pv.fnLabel, formula: '요약!B' + totalRowNum, cached: pv.total },
          { label: '1위', formula: 'INDEX(요약!A' + sumFirst + ':A' + lastGroupRow + ',MATCH(MAX(요약!B' + sumFirst + ':B' + lastGroupRow + '),요약!B' + sumFirst + ':B' + lastGroupRow + ',0))', cached: (pv.groups[0] || {}).key || '' },
          { label: '1위 값', formula: 'MAX(요약!B' + sumFirst + ':B' + lastGroupRow + ')', cached: pv.groups[0] ? (pv.fn === 'average' ? pv.groups[0].avg : pv.groups[0].sum) : 0 }
        ]
      },
      { t: 'space', h: 1 },
      { t: 'heading', text: '상위 ' + Math.min(8, pv.groups.length) + '곳' }
    ];
    var gridFirst = ATC.xlsx.rowsUsed(dashBlocks) + 1;   /* 표 헤더 행 */
    dashBlocks.push({
      t: 'grid',
      rows: [['구분', pv.fnLabel]].concat(pv.groups.slice(0, 8).map(function (g) {
        return [g.key, pv.fn === 'average' ? Math.round((g.avg || 0) * 10) / 10 : g.sum];
      })),
      headerRows: 1, mark: 'dashTop'
    });
    dashBlocks.push({ t: 'note', text: '피벗 시트에서 값을 바꾸고 새로 고치면 이 표와 차트가 함께 갱신됩니다.' });
    book.sheets.push({ name: '대시보드', blocks: dashBlocks });

    var dashFirst = gridFirst + 1;
    var dashLast = gridFirst + Math.min(8, pv.groups.length);
    book.charts.push({
      sheetIndex: 3, type: 'bar', title: pv.rowCol.header + '별 ' + pv.fnLabel,
      catCol: 'A', cats: pv.groups.slice(0, 8).map(function (g) { return g.key; }),
      series: [{ name: pv.fnLabel, col: 'B', values: pv.groups.slice(0, 8).map(function (g) { return pv.fn === 'average' ? Math.round((g.avg || 0) * 10) / 10 : g.sum; }) }],
      firstRow: dashFirst, lastRow: dashLast, dataLabels: true, legend: 'none'
    });

    /* 상위 5곳 도넛 — 같은 표의 앞 5행을 그대로 쓴다 */
    var top5 = pv.groups.slice(0, 5);
    book.charts.push({
      sheetIndex: 3, type: 'doughnut', title: '상위 5곳 비중',
      catCol: 'A', cats: top5.map(function (g) { return g.key; }),
      series: [{ name: pv.fnLabel, col: 'B', values: top5.map(function (g) { return Math.round((pv.fn === 'average' ? g.avg : g.sum) * 10) / 10; }) }],
      firstRow: dashFirst, lastRow: dashFirst + top5.length - 1, dataLabels: true, legend: 'right'
    });

    /* --- 수식 안내 */
    book.sheets.push({
      name: '수식 안내',
      blocks: [
        { t: 'title', text: '수식 안내' },
        { t: 'sub', text: '이 워크북에 실제로 들어간 함수입니다.' },
        { t: 'space', h: 1 },
        {
          t: 'table',
          cols: [{ label: '위치', type: 'text', width: 16 }, { label: '수식', type: 'text', width: 52, wrap: true }, { label: '설명', type: 'text', width: 40, wrap: true }],
          rows: [
            ['요약 B' + sumFirst, '=SUMIF(' + rowL + '범위, 셀, ' + (valL || '') + '범위)', '그룹별 ' + pv.fnLabel + '을 원본에서 직접 계산'],
            ['요약 C' + sumFirst, '=B' + sumFirst + '/$B$' + totalRowNum, '합계 대비 비중'],
            ['요약 D' + sumFirst, '=RANK.EQ(B' + sumFirst + ', 범위, 0)', '그룹 순위'],
            ['대시보드', '=INDEX/MATCH', '1위 그룹 이름 찾기'],
            ['피벗 분석', '네이티브 PivotTable', 'refreshOnLoad=1 — 열면 원본 기준으로 새로 고침']
          ],
          totals: false
        }
      ]
    });

    return book;
  }

  function rankOf(groups, g) {
    var key = (g.sum || 0);
    var sorted = groups.slice().sort(function (a, b) { return (b.sum || 0) - (a.sum || 0); });
    for (var i = 0; i < sorted.length; i++) if (sorted[i].key === g.key) return i + 1;
    return 0;
  }

  /* ======================================================================
     3) 자료 요약 워크북 (판정·피벗 요청이 없을 때)
     ====================================================================== */
  function dataBook(f, plan) {
    var prof = f.prof;
    var book = { title: plan.title, sheets: [], charts: [], pivots: [] };
    var cols = columnsOf(prof);
    var rows = rowsOf(prof);
    var firstData = 5;
    var lastData = firstData + rows.length - 1;

    var keyCat = prof.catCols.filter(function (c) { return c.distinct > 1 && c.distinct <= 24; })[0] || prof.catCols[0] || null;
    var keyNum = prof.numCols[0] || null;

    /* 요약 */
    var groups = keyCat && keyNum ? AN.groupBy(prof, keyCat, keyNum, 'sum') : [];
    var kpiItems = [
      { label: '행 수', formula: 'COUNTA(' + q('원본 데이터') + '!$A$' + firstData + ':$A$' + lastData + ')', cached: prof.rowCount },
      { label: '열 수', value: String(prof.colCount) },
      { label: keyNum ? keyNum.header + ' 합계' : '합계', formula: 'SUM(' + q('원본 데이터') + '!$' + (keyNum ? L(keyNum.idx + 1) : 'A') + '$' + firstData + ':$' + (keyNum ? L(keyNum.idx + 1) : 'A') + '$' + lastData + ')', cached: keyNum ? Math.round(keyNum.sum * 100) / 100 : '' },
      { label: keyNum ? keyNum.header + ' 평균' : '평균', formula: 'IFERROR(AVERAGE(' + q('원본 데이터') + '!$' + (keyNum ? L(keyNum.idx + 1) : 'A') + '$' + firstData + ':$' + (keyNum ? L(keyNum.idx + 1) : 'A') + '$' + lastData + '),0)', cached: keyNum && keyNum.avg !== null ? Math.round(keyNum.avg * 100) / 100 : '' }
    ];

    book.sheets.push({
      name: '요약',
      blocks: [
        { t: 'title', text: plan.title + ' — 요약' },
        { t: 'sub', text: '행 ' + prof.rowCount + '개 · 열 ' + prof.colCount + '개 · 원본 ' + f.sourceLabel },
        { t: 'space', h: 1 },
        { t: 'kpi', items: kpiItems },
        { t: 'space', h: 1 },
        { t: 'heading', text: '열별 통계' },
        {
          t: 'table',
          cols: [{ label: '열', type: 'text', width: 18 }, { label: '건수', type: 'number', width: 10 }, { label: '평균', type: 'decimal', width: 12 }, { label: '최소', type: 'decimal', width: 12 }, { label: '최대', type: 'decimal', width: 12 }, { label: '합계', type: 'number', width: 14 }],
          rows: prof.numCols.slice(0, 8).map(function (c) {
            var cl = L(c.idx + 1);
            var rng = q('원본 데이터') + '!$' + cl + '$' + firstData + ':$' + cl + '$' + lastData;
            return [c.header,
              fCell('COUNT(' + rng + ')', c.count, XL.number),
              fCell('IFERROR(AVERAGE(' + rng + '),0)', c.avg === null ? 0 : Math.round(c.avg * 100) / 100, XL.decimal),
              fCell('MIN(' + rng + ')', c.min === null ? 0 : c.min, XL.decimal),
              fCell('MAX(' + rng + ')', c.max === null ? 0 : c.max, XL.decimal),
              fCell('SUM(' + rng + ')', Math.round(c.sum * 100) / 100, XL.number)];
          }),
          totals: false
        }
      ]
    });

    /* 항목별 집계 */
    if (groups.length) {
      var gFirst = 5;
      book.sheets.push({
        name: '항목별 집계',
        blocks: [
          { t: 'title', text: keyCat.header + '별 ' + keyNum.header + ' 합계' },
          { t: 'sub', text: 'SUMIF 로 원본에서 직접 계산합니다.' },
          { t: 'space', h: 1 },
          {
            t: 'table',
            cols: [
              { label: keyCat.header, type: 'text', width: 18 },
              { label: '건수', type: 'number', width: 10 },
              { label: keyNum.header + ' 합계', type: 'number', width: 16 },
              { label: '비중', type: 'pct', width: 10 }
            ],
            rows: groups.slice(0, 20).map(function (g, i) {
              var r = gFirst + i;
              var catRange = q('원본 데이터') + '!$' + L(keyCat.idx + 1) + '$' + firstData + ':$' + L(keyCat.idx + 1) + '$' + lastData;
              var numRange = q('원본 데이터') + '!$' + L(keyNum.idx + 1) + '$' + firstData + ':$' + L(keyNum.idx + 1) + '$' + lastData;
              return [
                g.key,
                fCell('COUNTIF(' + catRange + ',A' + r + ')', g.count, XL.number),
                fCell('SUMIF(' + catRange + ',A' + r + ',' + numRange + ')', Math.round(g.sum * 100) / 100, XL.number),
                fCell('IFERROR(C' + r + '/SUM($C$' + gFirst + ':$C$' + (gFirst + Math.min(20, groups.length) - 1) + '),0)', pct(g.sum, keyNum.sum), XL.pct)
              ];
            }),
            totals: false
          }
        ]
      });
    }

    /* 원본 */
    book.sheets.push({
      name: '원본 데이터',
      blocks: [
        { t: 'title', text: '원본 데이터 — ' + f.sourceLabel },
        { t: 'sub', text: '올려 주신 표를 그대로 옮겼습니다. 이 표를 고치면 요약·집계가 다시 계산됩니다.' },
        { t: 'space', h: 1 },
        { t: 'table', cols: cols, rows: rows, totals: false, autofilter: true }
      ],
      dataValidations: plan.pivot && plan.pivot.wants.dropdown ? [{
        type: 'list', options: ['완료', '진행', '보류'], sqref: 'A' + firstData + ':A' + lastData,
        promptTitle: '상태', prompt: '완료 / 진행 / 보류'
      }] : undefined,
      conditionalFormats: keyNum ? [{
        sqref: L(keyNum.idx + 1) + firstData + ':' + L(keyNum.idx + 1) + lastData,
        rules: [{ type: 'dataBar', color: 'FF638EC6', cfvo: [{ type: 'min' }, { type: 'max' }] }]
      }] : undefined
    });

    if (keyCat && keyNum) {
      book.sheets.push({
        name: '차트',
        blocks: [
          { t: 'title', text: keyCat.header + '별 ' + keyNum.header },
          { t: 'sub', text: '항목별 집계 표를 그대로 그린 차트입니다. 표를 고치면 차트도 바뀝니다.' },
          { t: 'space', h: 1 },
          {
            t: 'grid',
            rows: [[keyCat.header, keyNum.header]].concat(groups.slice(0, 8).map(function (g) {
              return [g.key, Math.round(g.sum * 100) / 100];
            })), headerRows: 1, mark: 'chartSrc'
          }
        ]
      });
      book.charts.push({
        sheetIndex: 3, type: 'col', title: keyCat.header + '별 ' + keyNum.header,
        catCol: 'A', cats: groups.slice(0, 8).map(function (g) { return g.key; }),
        series: [{ name: keyNum.header, col: 'B', values: groups.slice(0, 8).map(function (g) { return Math.round(g.sum * 100) / 100; }) }],
        firstRow: 5, lastRow: 4 + Math.min(8, groups.length), dataLabels: true, legend: 'none'
      });
    }

    /* 시간 축이 있으면 추이 차트(선·영역)를 한 장 더 만든다 */
    var timeCol = prof.catCols.filter(function (c) { return /월|분기|일자|날짜|연도|년/.test(c.header); })[0];
    if (timeCol && keyNum) {
      var trend = AN.groupBy(prof, timeCol, keyNum, 'sum').slice().sort(function (a, b) {
        return String(a.key) < String(b.key) ? -1 : String(a.key) > String(b.key) ? 1 : 0;
      });
      if (trend.length >= 2) {
        var tIdx = book.sheets.length;
        book.sheets.push({
          name: '추이',
          blocks: [
            { t: 'title', text: timeCol.header + '별 ' + keyNum.header + ' 추이' },
            { t: 'sub', text: '원본 표를 기간 순서로 묶었습니다. 선·영역 차트 두 가지로 같은 값을 봅니다.' },
            { t: 'space', h: 1 },
            {
              t: 'grid', mark: 'trend',
              rows: [[timeCol.header, keyNum.header + ' 합계']].concat(trend.map(function (g) {
                return [g.key, Math.round(g.sum * 100) / 100];
              })), headerRows: 1
            },
            { t: 'space', h: 1 },
            { t: 'note', text: '이 표를 고치면 위 차트가 함께 바뀝니다.' }
          ]
        });
        book.charts.push({
          sheetIndex: tIdx, type: 'line', title: timeCol.header + '별 ' + keyNum.header + ' (선)',
          catCol: 'A', cats: trend.map(function (g) { return g.key; }),
          series: [{ name: keyNum.header, col: 'B', values: trend.map(function (g) { return Math.round(g.sum * 100) / 100; }) }],
          firstRow: 5, lastRow: 4 + trend.length, legend: 'none', dataLabels: true
        });
        book.charts.push({
          sheetIndex: tIdx, type: 'area', title: timeCol.header + '별 ' + keyNum.header + ' (영역)',
          catCol: 'A', cats: trend.map(function (g) { return g.key; }),
          series: [{ name: keyNum.header, col: 'B', values: trend.map(function (g) { return Math.round(g.sum * 100) / 100; }) }],
          firstRow: 5, lastRow: 4 + trend.length, legend: 'none'
        });
      }
    }

    /* 항목별 집계 시트에 차트 (합계 막대) */
    if (groups.length) {
      book.charts.push({
        sheetIndex: 1, type: 'bar', title: keyCat.header + '별 ' + keyNum.header + ' 합계',
        catCol: 'A', cats: groups.slice(0, 10).map(function (g) { return g.key; }),
        series: [{ name: keyNum.header, col: 'C', values: groups.slice(0, 10).map(function (g) { return Math.round(g.sum * 100) / 100; }) }],
        firstRow: 5, lastRow: 4 + Math.min(10, groups.length), dataLabels: true, legend: 'none'
      });
    }
    return book;
  }

  /* ======================================================================
     4) 자료 없이 요청만 있는 경우 — 빈 입력 양식 + 수식
     ====================================================================== */
  function templateBook(f, plan) {
    var jd = plan.judge;
    var book = { title: plan.title, sheets: [], charts: [], pivots: [] };
    var N = 12;
    var firstData = 5;
    var lastData = firstData + N - 1;

    if (jd && (jd.rules.length || jd.grades.length)) {
      var scoreCol = 3;  /* C */
      var resCol = 4;    /* D */
      var scoreL = L(scoreCol), resL = L(resCol);
      var formula, calc;
      if (jd.grades.length) {
        var ladder = jd.grades;
        formula = function (r) {
          var body = '"' + (jd.grades[jd.grades.length - 1].label + ' 미만') + '"';
          for (var i = ladder.length - 1; i >= 0; i--) body = 'IF(' + scoreL + r + '>=' + ladder[i].min + ',"' + ladder[i].label + '",' + body + ')';
          return 'IF(' + scoreL + r + '="","",' + body + ')';
        };
        calc = function () { return ''; };
      } else {
        var rule = jd.rules[0];
        formula = function (r) { return 'IF(' + scoreL + r + '="","",IF(' + scoreL + r + rule.op + rule.n + ',"' + jd.yes + '","' + jd.no + '"))'; };
        calc = function () { return ''; };
      }
      var rows = [];
      for (var i = 0; i < N; i++) {
        var r = firstData + i;
        rows.push(['', '', '', { f: formula(r), v: '', s: XL.center }]);
      }
      book.sheets.push({
        name: '평가 입력',
        tabSelected: true,
        blocks: [
          { t: 'title', text: plan.title },
          { t: 'sub', text: '기준: ' + (jd.grades.length ? jd.grades.map(function (g) { return g.min + '점 이상 ' + g.label; }).join(', ') : '점수 ' + jd.rules[0].n + '점 ' + ATC.prompt.OP_TEXT[jd.rules[0].op] + ' ' + jd.yes + ' / 그 외 ' + jd.no) },
          { t: 'space', h: 1 },
          {
            t: 'table',
            cols: [
              { label: '번호', type: 'number', width: 7 },
              { label: '이름', type: 'text', width: 12 },
              { label: '점수', type: 'number', width: 8 },
              { label: jd.grades.length ? '등급' : '판정', type: 'text', width: 10 }
            ],
            rows: rows, totals: false, autofilter: false
          },
          { t: 'note', text: '점수를 넣으면 오른쪽 열이 자동으로 판정합니다. 이름과 점수만 채우면 됩니다.' }
        ],
        conditionalFormats: [{
          sqref: resL + firstData + ':' + resL + lastData,
          rules: [
            { type: 'cellIs', operator: 'equal', formulas: ['"' + (jd.grades.length ? jd.grades[0].label : jd.yes) + '"'], dxfId: 0 },
            { type: 'cellIs', operator: 'equal', formulas: ['"' + (jd.grades.length ? jd.grades[jd.grades.length - 1].label + ' 미만' : jd.no) + '"'], dxfId: 1 }
          ]
        }],
        dataValidations: [{
          type: 'decimal', operator: 'between', formula1: '0', formula2: '100',
          sqref: scoreL + firstData + ':' + scoreL + lastData,
          promptTitle: '점수', prompt: '0~100 사이 숫자', errorTitle: '범위 초과', error: '0~100 사이로 입력합니다.'
        }]
      });
      book.sheets.push({
        name: '집계',
        blocks: [
          { t: 'title', text: '집계' },
          { t: 'sub', text: '입력 시트의 판정 열을 셉니다.' },
          { t: 'space', h: 1 },
          {
            t: 'kpi', items: [
              { label: jd.grades.length ? jd.grades[0].label : jd.yes, formula: 'COUNTIF(\'평가 입력\'!$' + resL + '$' + firstData + ':$' + resL + '$' + lastData + ',"' + (jd.grades.length ? jd.grades[0].label : jd.yes) + '")', cached: '' },
              { label: jd.grades.length ? (jd.grades[jd.grades.length - 1].label + ' 미만') : jd.no, formula: 'COUNTIF(\'평가 입력\'!$' + resL + '$' + firstData + ':$' + resL + '$' + lastData + ',"' + (jd.grades.length ? jd.grades[jd.grades.length - 1].label + ' 미만' : jd.no) + '")', cached: '' },
              { label: '평균', formula: 'IFERROR(AVERAGE(\'평가 입력\'!$' + scoreL + '$' + firstData + ':$' + scoreL + '$' + lastData + '),0)', cached: '' },
              { label: '판정 인원', formula: 'COUNTA(\'평가 입력\'!$' + resL + '$' + firstData + ':$' + resL + '$' + lastData + ')', cached: '' }
            ]
          },
          { t: 'space', h: 1 },
          { t: 'note', text: '이 파일은 입력 양식입니다. 점수를 채우면 판정과 집계가 바로 계산됩니다.' }
        ]
      });
      return book;
    }

    /* 일반 빈 양식 */
    book.sheets.push({
      name: '작성 양식',
      blocks: [
        { t: 'title', text: plan.title },
        { t: 'sub', text: '항목과 값을 채우면 옆 시트의 집계가 계산됩니다.' },
        { t: 'space', h: 1 },
        {
          t: 'table',
          cols: [{ label: '항목', type: 'text', width: 22 }, { label: '값', type: 'number', width: 14 }, { label: '비고', type: 'text', width: 30, wrap: true }],
          rows: [['', '', ''], ['', '', ''], ['', '', ''], ['', '', ''], ['', '', ''], ['', '', ''], ['', '', ''], ['', '', '']],
          totals: false
        },
        { t: 'note', text: '값은 숫자로 넣습니다. 합계와 평균은 집계 시트에서 계산됩니다.' }
      ]
    });
    book.sheets.push({
      name: '집계',
      blocks: [
        { t: 'title', text: '집계' },
        { t: 'space', h: 1 },
        {
          t: 'kpi', items: [
            { label: '합계', formula: 'SUM(\'작성 양식\'!$B$5:$B$12)', cached: '' },
            { label: '평균', formula: 'IFERROR(AVERAGE(\'작성 양식\'!$B$5:$B$12),0)', cached: '' },
            { label: '건수', formula: 'COUNT(\'작성 양식\'!$B$5:$B$12)', cached: '' }
          ]
        }
      ]
    });
    return book;
  }

  /* ======================================================================
     웹 자료 시트 — 검색으로 받은 항목과 수치를 출처와 함께 적는다
     ====================================================================== */
  function webSheet(f, plan) {
    var w = f.web;
    if (!w || !w.attempted) return null;
    var items = (w.items || []).slice(0, 24);
    var stats = (w.stats || []).slice(0, 8);
    var figs = (w.figures || []).slice(0, 16);
    var queries = (w.queries || []).map(function (q) { return q.q; }).join(' · ');
    var blocks = [
      { t: 'title', text: plan.title + ' — 웹 자료' },
      { t: 'sub', text: (queries ? '검색어: ' + queries + ' · ' : '') + '원문에서 받은 내용만 옮겼습니다.' },
      { t: 'space', h: 1 }
    ];
    function add(b) { blocks.push(b); }
    function used() { return ATC.xlsx.rowsUsed(blocks); }
    var itemFirst = 0, itemLast = 0, figFirst = 0, figLast = 0;

    if (w.compare && (w.compare.rows || []).length) {
      add({ t: 'heading', text: '비교 — ' + (w.compare.targets || []).join(' · ') });
      add({
        t: 'table',
        cols: [{ label: '지표', type: 'text', width: 16 }]
          .concat((w.compare.targets || []).map(function (n) { return { label: n, type: 'text', width: 20, wrap: true }; }))
          .concat([{ label: '출처', type: 'text', width: 40, wrap: true }]),
        rows: w.compare.rows.map(function (r) {
          return [r.metric].concat(r.values.map(function (v) { return s(v); })).concat([(r.sources || []).join(' / ')]);
        }),
        totals: false,
        rowHeight: 30
      });
      add({ t: 'note', text: '두 원문에서 모두 확인된 값만 비교표에 넣었습니다. 빈 칸(—)은 그 원문에서 해당 수치를 확인하지 못한 것입니다.' });
      add({ t: 'space', h: 1 });
    }

    if (items.length) {
      add({ t: 'heading', text: '찾은 자료 ' + items.length + '건' });
      itemFirst = used() + 2;
      add({
        t: 'table',
        cols: [
          { label: 'No', type: 'number', width: 5 },
          { label: '구분', type: 'text', width: 14 },
          { label: '제목', type: 'text', width: 34, wrap: true },
          { label: '확인 내용', type: 'text', width: 56, wrap: true },
          { label: '날짜', type: 'text', width: 11 },
          { label: '주소', type: 'text', width: 44, wrap: true }
        ],
        rows: items.map(function (it, i) {
          return [i + 1, s(it.provider) || '자료', s(it.title), s(it.snippet), s(it.date) || '—', s(it.url)];
        }),
        totals: false,
        rowHeight: 42
      });
      itemLast = itemFirst + items.length - 1;
      add({ t: 'space', h: 1 });
    }
    if (stats.length) {
      add({ t: 'heading', text: '거시 지표' });
      add({
        t: 'table',
        cols: [
          { label: 'No', type: 'number', width: 5 },
          { label: '출처', type: 'text', width: 14 },
          { label: '지표', type: 'text', width: 32, wrap: true },
          { label: '값', type: 'text', width: 16 },
          { label: '기준연도', type: 'text', width: 10 },
          { label: '주소', type: 'text', width: 44, wrap: true }
        ],
        rows: stats.map(function (x, i) {
          return [i + 1, s(x.source) || 'World Bank', s(x.label), s(x.value), s(x.year) || '—', s(x.url)];
        }),
        totals: false
      });
      add({ t: 'space', h: 1 });
    }
    if (figs.length) {
      add({ t: 'heading', text: '확인한 수치' });
      figFirst = used() + 2;
      add({
        t: 'table',
        cols: [
          { label: 'No', type: 'number', width: 5 },
          { label: '경로', type: 'text', width: 14 },
          { label: '확인 내용', type: 'text', width: 60, wrap: true },
          { label: '수치', type: 'text', width: 14 },
          { label: '원문', type: 'text', width: 26, wrap: true },
          { label: '주소', type: 'text', width: 44, wrap: true }
        ],
        rows: figs.map(function (fv, i) {
          return [i + 1, s(fv.provider) || s(fv.source) || '자료', s(fv.label), s(fv.value), s(fv.source), s(fv.url)];
        }),
        totals: false,
        rowHeight: 32
      });
      figLast = figFirst + figs.length - 1;
      add({ t: 'space', h: 1 });
    }

    if (itemFirst || figFirst) {
      var q = function (name) { return "'" + name.replace(/'/g, "''") + "'"; };
      var self = q('웹 자료');
      function countProvider(provider, wildcard) {
        var arg = '"' + provider + (wildcard ? '*' : '') + '"';
        var parts = [];
        if (itemFirst) parts.push('COUNTIF(' + self + '!$B$' + itemFirst + ':$B$' + itemLast + ',' + arg + ')');
        if (figFirst) parts.push('COUNTIF(' + self + '!$B$' + figFirst + ':$B$' + figLast + ',' + arg + ')');
        return parts.join('+') || '0';
      }
      function cachedProvider(pred) {
        return items.filter(function (it) { return pred(s(it.provider)); }).length +
          figs.filter(function (fv) { return pred(s(fv.provider) || s(fv.source)); }).length;
      }
      var totalRows = items.length + stats.length + figs.length;
      var aaFirst = itemFirst || figFirst;
      var aaLast = Math.max(itemLast, figLast);
      add({ t: 'heading', text: '집계 — 이 시트 기준' });
      add({
        t: 'table',
        cols: [
          { label: '구분', type: 'text', width: 30 },
          { label: '건수', type: 'number', width: 10 }
        ],
        rows: [
          ['자료 항목', { f: (itemFirst ? 'COUNT(' + self + '!$A$' + itemFirst + ':$A$' + itemLast + ')' : '') +
            (figFirst ? (itemFirst ? '+' : '') + 'COUNT(' + self + '!$A$' + figFirst + ':$A$' + figLast + ')' : ''),
            v: (itemFirst ? items.length : 0) + (figFirst ? figs.length : 0) }],
          ['위키백과', { f: countProvider('위키백과'), v: cachedProvider(function (p) { return p === '위키백과'; }) }],
          ['해외 문헌', {
            f: 'COUNTIF(' + self + '!$B$' + aaFirst + ':$B$' + aaLast + ',"OpenAlex")+COUNTIF(' + self + '!$B$' + aaFirst + ':$B$' + aaLast + ',"Crossref")',
            v: cachedProvider(function (p) { return p === 'OpenAlex' || p === 'Crossref'; })
          }],
          ['웹 자료 합계', { v: totalRows }]
        ],
        totals: false
      });
    }
    if (!items.length && !stats.length && !figs.length) {
      add({ t: 'note', text: '공개 API 조회 결과가 없었습니다: ' + (w.errors || []).join(' / ') });
    }
    add({ t: 'note', text: '원문 주소를 열어 값을 확인하세요. 검색한 자료에 없는 수치는 이 파일에 없습니다.' });
    return { name: '웹 자료', blocks: blocks, showGrid: true };
  }

  /* 자료도 조건도 없고 웹에서 찾은 것만 있을 때 — 찾은 수치로 요약 시트를 만든다 */
  function webBook(f, plan) {
    var w = f.web;
    if (!w || !w.attempted) return null;
    var stats = (w.stats || []).slice(0, 4);
    var figs = (w.figures || []).slice(0, 12);
    var items = (w.items || []).slice(0, 16);
    if (!stats.length && !figs.length && !items.length) return null;
    var book = { title: plan.title, sheets: [], charts: [], pivots: [] };

    var kpis = stats.length
      ? stats.map(function (x) { return { label: s(x.label), value: s(x.value) }; })
      : figs.slice(0, 3).map(function (fv) { return { label: s(fv.source) || '자료', value: s(fv.value) }; });
    var queryLine = (w.queries || []).map(function (q) { return q.q; }).join(' · ');

    var blocks = [
      { t: 'title', text: plan.title },
      { t: 'sub', text: (queryLine ? '검색어: ' + queryLine + ' · ' : '') + '원문에서 받은 값만 적었습니다.' },
      { t: 'space', h: 1 },
      { t: 'kpi', items: kpis }
    ];
    if (figs.length) {
      blocks.push({ t: 'space', h: 1 });
      blocks.push({ t: 'heading', text: '확인한 수치' });
      blocks.push({
        t: 'table',
        cols: [
          { label: 'No', type: 'number', width: 5 },
          { label: '출처', type: 'text', width: 16 },
          { label: '확인 내용', type: 'text', width: 64, wrap: true },
          { label: '수치', type: 'text', width: 16 }
        ],
        rows: figs.map(function (fv, i) { return [i + 1, s(fv.provider) || s(fv.source), s(fv.label), s(fv.value)]; }),
        totals: false,
        rowHeight: 34
      });
    }
    if (items.length) {
      blocks.push({ t: 'space', h: 1 });
      blocks.push({ t: 'heading', text: '찾은 자료' });
      blocks.push({
        t: 'table',
        cols: [
          { label: 'No', type: 'number', width: 5 },
          { label: '구분', type: 'text', width: 15 },
          { label: '제목', type: 'text', width: 48, wrap: true },
          { label: '날짜', type: 'text', width: 11 },
          { label: '주소', type: 'text', width: 44, wrap: true }
        ],
        rows: items.map(function (it, i) { return [i + 1, s(it.provider), s(it.title), s(it.date) || '—', s(it.url)]; }),
        totals: false,
        rowHeight: 30
      });
    }
    blocks.push({ t: 'space', h: 1 });
    blocks.push({ t: 'note', text: '값은 검색한 원문에서 그대로 옮겼습니다. 원문 주소를 열어 확인하세요.' });
    book.sheets.push({ name: '요약', blocks: blocks });
    return { book: book, mode: 'web' };
  }

  function build(f, plan, ctx) {
    var out;
    if (f.jd) out = { book: judgeBook(f, plan), mode: 'judge' };
    else if (f.pivot && f.pivot.groups.length) out = { book: pivotBook(f, plan), mode: 'pivot' };
    else if (f.prof) out = { book: dataBook(f, plan), mode: 'data' };
    else {
      var wb = webBook(f, plan);
      if (wb) out = wb;
      else if (ATC.formula && plan && ATC.formula.detect(plan.raw || '').length) {
        /* 함수만 요청한 경우 — 빈 작성 양식 대신 함수 시트를 본문으로 둔다 */
        out = { book: { title: plan.title, sheets: [], charts: [], pivots: [] }, mode: 'functions' };
      } else {
        out = { book: templateBook(f, plan), mode: 'template' };
      }
    }
    var ws = webSheet(f, plan);
    if (ws) {
      out.book.sheets.push(ws);
      out.webSheet = ws.name;
      if (!out.book.charts || !out.book.charts.length) out.book.charts = out.book.charts || [];
    }

    /* 어려운 함수(재무·다중조건·조회·날짜·통계·텍스트·논리) 요청 → 전용 시트 */
    out.functions = [];
    out.familyChecks = [];
    if (ATC.formula && plan && ATC.formula.detect(plan.raw || '').length) {
      var src = null;
      if (f.prof) {
        src = {
          sheet: out.mode === 'judge' ? '평가 결과' : '원본 데이터',
          first: 5,
          rows: rowsOf(f.prof)
        };
      }
      var fam = ATC.formula.build(f, plan, src);
      (fam.sheets || []).forEach(function (sh) { out.book.sheets.push(sh); });
      out.functions = fam.functions || [];
      out.familyChecks = fam.checks || [];
      out.familyLabels = fam.labels || [];
    }
    if (out.book.sheets.length && !out.book.sheets.some(function (sh) { return sh.tabSelected; })) {
      out.book.sheets[0].tabSelected = true;
    }
    return out;
  }

  ATC.sheet = { build: build, judgeBook: judgeBook, pivotBook: pivotBook, dataBook: dataBook, templateBook: templateBook, webBook: webBook };
})(window);
