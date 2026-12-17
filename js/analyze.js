/* ==========================================================================
   문서 자동화 · analyze.js
   표를 실제로 계산한다 — 숫자 열·구분 열·판정 결과·그룹 집계
   · 숫자는 올린 표에서만 계산한다. 없는 값을 지어내지 않는다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var n = C.toNumber(v);
    return n === null || !isFinite(n) ? null : n;
  }

  var SCORE_HINT = /점수|성적|평가|고과|점$|score|grade|실적|달성률|만족도/;
  var CAT_HINT = /부서|지점|팀|담당|이름|성명|직원|제품|품목|상품|지역|채널|구분|분류|유형|공정|학교|학년|반|월|분기|일자|날짜|코드/;

  function profile(table) {
    var headers = (table.headers || []).map(function (h, i) { return s(h) || ('열' + (i + 1)); });
    var rows = (table.rows || []).filter(function (r) {
      return (r || []).some(function (c) { return s(c) !== ''; });
    }).map(function (r) {
      var out = [];
      for (var i = 0; i < headers.length; i++) out.push(r[i] === undefined ? '' : r[i]);
      return out;
    });

    var numCols = [], catCols = [];
    headers.forEach(function (h, i) {
      var vals = rows.map(function (r) { return r[i]; });
      var filled = vals.filter(function (v) { return s(v) !== ''; });
      var nums = filled.map(num).filter(function (n) { return n !== null; });
      var numeric = filled.length > 0 && nums.length >= Math.max(1, Math.ceil(filled.length * 0.7));
      var distinct = {};
      filled.forEach(function (v) { distinct[s(v)] = (distinct[s(v)] || 0) + 1; });
      var distinctList = Object.keys(distinct);
      if (numeric && filled.length) {
        var sum = nums.reduce(function (a, b) { return a + b; }, 0);
        numCols.push({
          idx: i, header: h, values: nums, count: nums.length,
          sum: sum, avg: nums.length ? sum / nums.length : null,
          min: nums.length ? Math.min.apply(null, nums) : null,
          max: nums.length ? Math.max.apply(null, nums) : null,
          int: nums.every(function (n) { return Math.abs(n - Math.round(n)) < 1e-9; }),
          distinct: distinctList.length
        });
      } else {
        catCols.push({ idx: i, header: h, distinct: distinctList.length, list: distinctList, freq: distinct });
      }
    });

    /* 점수로 쓸 숫자 열: 머리말 힌트 → 0~100 범위 → 첫 숫자 열 */
    var score = null;
    var hinted = numCols.filter(function (c) { return SCORE_HINT.test(c.header); });
    var zeroTo100 = numCols.filter(function (c) { return c.min !== null && c.min >= 0 && c.max !== null && c.max <= 100; });
    score = hinted[0] || zeroTo100[0] || numCols[0] || null;

    /* 이름 열: 중복이 적고 글자인 첫 열 */
    var nameCol = catCols.filter(function (c) {
      return /이름|성명|직원|담당|사원|학생|고객|업체|참석/.test(c.header);
    })[0] || catCols.filter(function (c) { return c.distinct >= Math.min(3, rows.length) && c.distinct >= rows.length * 0.6; })[0] || catCols[0] || null;

    return {
      name: table.name || '데이터',
      source: table.source || table.name || '',
      sheet: table.sheet || '',
      headers: headers, rows: rows,
      numCols: numCols, catCols: catCols,
      score: score, nameCol: nameCol,
      rowCount: rows.length,
      colCount: headers.length
    };
  }

  /* 판정 실행 — 계산은 화면에서 실제로 하고, 엑셀에는 같은 조건의 수식을 넣는다 */
  function judge(prof, plan, scoreCol) {
    var jd = (plan && plan.judge) || { rules: [], grades: [] };
    var col = scoreCol || prof.score;
    if (!col) return null;

    if (jd.grades && jd.grades.length) {
      var ladder = jd.grades;
      var results = prof.rows.map(function (r) {
        var v = num(r[col.idx]);
        if (v === null) return '';
        for (var i = 0; i < ladder.length; i++) {
          if (ladder[i].op === '>' ? v > ladder[i].min : v >= ladder[i].min) return ladder[i].label;
        }
        return ladder.elseLabel || '미달';
      });
      var dist = {};
      results.forEach(function (x) { if (x) dist[x] = (dist[x] || 0) + 1; });
      return {
        mode: 'grade', col: col, ladder: ladder, elseLabel: ladder.elseLabel || '미달',
        results: results, dist: dist, header: '등급'
      };
    }

    var rule = (jd.rules && jd.rules[0]) || null;
    if (!rule) return null;
    var op = rule.op || '>=';
    var yes = rule.label || jd.yes || '해당';
    var no = jd.no || '미해당';
    var pass = 0, fail = 0, blank = 0;
    var out = prof.rows.map(function (r) {
      var v = num(r[col.idx]);
      if (v === null) { blank += 1; return ''; }
      var ok = op === '>=' ? v >= rule.n : op === '>' ? v > rule.n : op === '<' ? v < rule.n : v <= rule.n;
      if (ok) pass += 1; else fail += 1;
      return ok ? yes : no;
    });
    return {
      mode: 'judge', col: col, rule: rule, op: op, threshold: rule.n, yes: yes, no: no,
      results: out, pass: pass, fail: fail, blank: blank,
      total: pass + fail, rate: (pass + fail) ? pass / (pass + fail) : 0,
      header: '판정'
    };
  }

  /* 그룹 집계 — 행 축 하나 기준 */
  function groupBy(prof, keyCol, valCol, fn) {
    if (!keyCol) return [];
    var map = {};
    prof.rows.forEach(function (r) {
      var k = s(r[keyCol.idx]) || '(빈 값)';
      var v = valCol ? num(r[valCol.idx]) : 1;
      if (!map[k]) map[k] = { key: k, count: 0, sum: 0, nums: [] };
      map[k].count += 1;
      if (v !== null) { map[k].sum += v; map[k].nums.push(v); }
    });
    return Object.keys(map).map(function (k) {
      var g = map[k];
      return {
        key: g.key, count: g.count, sum: g.sum,
        avg: g.nums.length ? g.sum / g.nums.length : null
      };
    }).sort(function (a, b) {
      var fnKey = fn === 'count' ? 'count' : fn === 'average' ? 'avg' : 'sum';
      return (b[fnKey] || 0) - (a[fnKey] || 0);
    });
  }

  /* 열별 통계표 (워드·PPT 표로 그대로 옮긴다) */
  function statsRows(prof) {
    return prof.numCols.slice(0, 6).map(function (c) {
      return [c.header, c.count + '개', fmt(c.avg, c.int), fmt(c.min, c.int), fmt(c.max, c.int)];
    });
  }
  function fmt(v, int) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    return C.fmtNum(v, int ? 0 : 1);
  }

  /* 문서(PDF·DOCX·PPTX·TXT) 안의 수치 후보 */
  function docNumbers(doc) {
    var text = s(doc && doc.text);
    var out = [];
    var re = /([가-힣A-Za-z][가-힣A-Za-z0-9()·\s%]{1,18}?)\s*[:：]?\s*([0-9][0-9,.]*)\s*(%|％|원|억|만|명|건|개|점|배|시간|일|년|월|톤|대)?/g;
    var m;
    while ((m = re.exec(text)) !== null && out.length < 40) {
      var label = s(m[1]).replace(/\s+/g, ' ');
      if (label.length < 2) continue;
      var value = m[2];
      var unit = m[3] || '';
      if (/^(page|쪽|p)$/i.test(label)) continue;
      out.push({ label: label.slice(-24), value: value + (unit && unit !== '%' && unit !== '％' ? ' ' + unit : unit), raw: m[2], unit: unit });
    }
    return out;
  }

  ATC.analyze = {
    profile: profile,
    judge: judge,
    groupBy: groupBy,
    statsRows: statsRows,
    docNumbers: docNumbers,
    num: num,
    fmt: fmt
  };
})(typeof window !== 'undefined' ? window : globalThis);
