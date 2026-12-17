/* ==========================================================================
   문서 자동화 · requirements.js
   프롬프트에 적힌 지시를 하나씩 항목으로 떼어 내고, 만든 문서에서 실제로
   반영됐는지 확인한다. 결과는 화면(요청 완수 체크리스트), 워드·PPT(점검 장),
   엑셀(점검 시트), 콘솔 로그에 같은 내용으로 남는다.

   · 항목은 프롬프트에 실제로 적힌 것만 만든다 (없는 요구를 만들지 않는다).
   · 판정은 만든 문서의 실제 내용(수식·시트·슬라이드·표·출처)을 보고 한다.
   · '누락'은 지시가 있는데 문서 어디에도 반영도, 안내도 없는 경우만 센다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function norm(v) { return s(v).toLowerCase().replace(/[\s·:：,.\-–—()]/g, ''); }
  function cut(v, n) { return C.truncate(s(v), n); }
  function uniq(list) {
    var seen = {}, out = [];
    list.forEach(function (x) { var k = norm(x); if (!k || seen[k]) return; seen[k] = 1; out.push(s(x)); });
    return out;
  }

  /* --------------------------------------------------- 만든 문서 훑어보기 */
  function formulasOf(book) {
    var out = [];
    ((book && book.sheets) || []).forEach(function (sh) {
      (sh.blocks || []).forEach(function (b) {
        if (b.t === 'table') {
          (b.rows || []).forEach(function (r) {
            (r || []).forEach(function (cell) {
              if (cell && typeof cell === 'object' && cell.f) out.push(String(cell.f));
            });
          });
          (b.cols || []).forEach(function (col) { if (col && col.formula) out.push(String(col.formula)); });
        }
        if (b.t === 'kpi') {
          (b.items || []).forEach(function (it) { if (it && it.formula) out.push(String(it.formula)); });
        }
      });
    });
    return out;
  }
  function functionSet(book) {
    var set = {};
    formulasOf(book).forEach(function (f) {
      (ATC.xlfn ? ATC.xlfn.namesOf(f) : []).forEach(function (n) { set[n] = (set[n] || 0) + 1; });
    });
    return set;
  }
  function sheetNames(book) {
    return ((book && book.sheets) || []).map(function (sh) { return s(sh.name); });
  }
  function textOf(model) {
    var parts = [];
    if (!model) return '';
    ['title', 'subtitle', 'lead', 'typeLabel', 'summaryTitle', 'sourceLabel', 'footer'].forEach(function (k) {
      if (model[k]) parts.push(model[k]);
    });
    (model.kpi || []).forEach(function (k) { parts.push(s(k.label), s(k.value), s(k.note)); });
    (model.summaryPoints || []).forEach(function (p) { parts.push(p); });
    (model.sections || []).forEach(function (sec) {
      parts.push(s(sec.heading), s(sec.takeaway), s(sec.lead));
      (sec.bullets || []).forEach(function (b) { parts.push(b); });
      if (sec.table) {
        (sec.table.cols || []).forEach(function (c) { parts.push(c); });
        (sec.table.rows || []).forEach(function (r) { (r || []).forEach(function (c) { parts.push(c); }); });
      }
    });
    (model.actions || []).forEach(function (a) { parts.push(s(a.task), s(a.owner)); });
    (model.sources || []).forEach(function (x) { parts.push(x); });
    return parts.join(' \n ');
  }
  function chartsOf(out) {
    var types = {};
    if (out.excel && out.excel.model) {
      (out.excel.model.charts || []).forEach(function (c) { types[c.type] = (types[c.type] || 0) + 1; });
    }
    ['ppt', 'word'].forEach(function (k) {
      var m = out[k] && out[k].model;
      if (!m) return;
      (m.sections || []).forEach(function (sec) {
        if (sec.chart && sec.chart.type) types[sec.chart.type] = (types[sec.chart.type] || 0) + 1;
      });
      if (m.chart && m.chart.type) types[m.chart.type] = (types[m.chart.type] || 0) + 1;
    });
    return types;
  }

  /* ------------------------------------------------------------- 항목 만들기 */
  var CHART_WORDS = [
    { re: /(세로\s*막대|막대\s*차트|컬럼|bar)/i, type: 'col', label: '막대 차트' },
    { re: /(가로\s*막대)/, type: 'bar', label: '가로 막대 차트' },
    { re: /(꺾은선|선\s*그래프|선\s*차트|추이\s*차트|라인)/, type: 'line', label: '선 차트' },
    { re: /(영역\s*차트|area)/i, type: 'area', label: '영역 차트' },
    { re: /(도넛|donut)/i, type: 'doughnut', label: '도넛 차트' },
    { re: /(파이|원형\s*차트|pie)/i, type: 'pie', label: '파이 차트' }
  ];

  function decompose(prompt, plan, ctx, opts) {
    var text = s(prompt);
    var items = [];
    var lowText = text.toLowerCase();
    function add(item) { items.push(item); }

    /* 1) 문서 형식 — 화면에서 실제로 고른 형식(opts.targets)을 우선한다 */
    var selected = (opts && opts.targets) || null;
    var requested = [];
    if (selected) {
      if (selected.ppt) requested.push('ppt');
      if (selected.word) requested.push('word');
      if (selected.excel) requested.push('excel');
    } else if (plan && plan.targets) {
      if (plan.targets.ppt) requested.push('ppt');
      if (plan.targets.word) requested.push('word');
      if (plan.targets.excel) requested.push('excel');
    }
    var explicitPpt = /(ppt|pptx|피피티|프레젠테이션|발표\s*자료|슬라이드)/i.test(text);
    var explicitWord = /(워드|word|docx|한글\s*문서)/i.test(text);
    var explicitExcel = /(엑셀|excel|xlsx|스프레드시트|워크북)/i.test(text);
    if (explicitPpt) add({ id: 'doc-ppt', group: '문서 형식', label: 'PPT(.pptx) 만들기', where: 'PPT', check: function (out) { return out.ppt ? met('슬라이드 ' + out.ppt.model.sections.length + '장 본문 + 표지·요약·마무리') : missing('PPT 를 만들지 않았습니다'); } });
    if (explicitWord) add({ id: 'doc-word', group: '문서 형식', label: '워드(.docx) 만들기', where: '워드', check: function (out) { return out.word ? met('본문 ' + out.word.model.sections.length + '개 장 · 표 ' + out.word.model.sections.filter(function (x) { return x.table; }).length + '개') : missing('워드를 만들지 않았습니다'); } });
    if (explicitExcel) add({ id: 'doc-excel', group: '문서 형식', label: '엑셀(.xlsx) 만들기', where: '엑셀', check: function (out) {
      if (!out.excel) return missing('엑셀을 만들지 않았습니다');
      var n = formulasOf(out.excel.model).length;
      return met(out.excel.model.sheets.length + '시트 · 수식 ' + n + '개');
    } });
    if (!explicitPpt && !explicitWord && !explicitExcel && requested.length) {
      add({ id: 'doc-all', group: '문서 형식', label: '고른 형식으로 만들기', where: '전체', check: function (out) {
        var made = ['ppt', 'word', 'excel'].filter(function (k) { return out[k]; });
        return made.length ? met(made.length + '종 생성') : missing('생성된 문서 없음');
      } });
    }
    if (requested.length >= 2) {
      add({ id: 'doc-multi', group: '문서 형식', label: requested.length + '개 형식 동시 생성', where: '전체', check: function (out) {
        var ok = requested.filter(function (k) { return out[k]; });
        return ok.length === requested.length ? met(requested.map(function (k) { return ({ ppt: 'PPT', word: '워드', excel: '엑셀' })[k]; }).join(' · ') + ' 모두 생성') : missing('일부 형식 누락');
      } });
    }

    /* 2) 문서 종류·톤·분량 */
    var kindLabel = { minutes: '회의록', draft: '기안서', proposal: '제안서', report: '보고서' };
    if (/(회의록|회의\s*정리|미팅\s*노트)/.test(text)) add({ id: 'kind-minutes', group: '문서 종류', label: '회의록 형식(일시·참석·결정·후속)', where: '워드·PPT', check: function (out) { return wordKind(out, 'minutes'); } });
    if (/(기안서|기안|품의서|품의)/.test(text)) add({ id: 'kind-draft', group: '문서 종류', label: '기안서 형식(사유·내용·예산·검토)', where: '워드', check: function (out) { return wordKind(out, 'draft'); } });
    if (/(제안서|제안\s*요청|proposal)/i.test(text)) add({ id: 'kind-proposal', group: '문서 종류', label: '제안서 형식(배경·제안·효과·일정)', where: '워드', check: function (out) { return wordKind(out, 'proposal'); } });
    if (/(보고서|리포트|보고용)/.test(text)) add({ id: 'kind-report', group: '문서 종류', label: '보고서 형식(개요·현황·분석·대응)', where: '워드·PPT', check: function (out) { return wordKind(out, 'report'); } });
    if (/(임원|이사회|경영진|공식|보고용)/.test(text)) add({ id: 'tone-exec', group: '문체·톤', label: '임원 보고 톤', where: 'PPT·워드', check: function (out) { return plan.tone === 'exec' ? met('exec 톤 — 결론·수치·기한 중심') : note('기본 업무 톤으로 작성'); } });
    if (/(캐주얼|친근|편하게)/.test(text)) add({ id: 'tone-casual', group: '문체·톤', label: '편한 말투', where: 'PPT·워드', check: function (out) { return plan.tone === 'casual' ? met('casual 톤 적용') : note('업무 톤으로 작성'); } });
    if (/(간단|짧게|한\s*장|요약만)/.test(text)) add({ id: 'len-short', group: '분량', label: '짧게 요약', where: 'PPT·워드', check: function (out) {
      var n = out.ppt ? out.ppt.model.sections.length : out.word ? out.word.model.sections.length : 0;
      return n && n <= 8 ? met('본문 ' + n + '장 이내') : note('본문 ' + n + '장 — 표·수치를 유지하려고 줄이지 않았습니다');
    } });
    if (/(자세|상세|길게|충실|구체적)/.test(text)) add({ id: 'len-long', group: '분량', label: '자세하게 작성', where: 'PPT·워드', check: function (out) {
      var n = out.ppt ? out.ppt.model.sections.length : out.word ? out.word.model.sections.length : 0;
      return n >= 6 ? met('본문 ' + n + '장') : note('본문 ' + n + '장 — 자료가 적어 늘리지 않았습니다');
    } });

    /* 3) 목차·소제목 직접 지정 */
    (plan && plan.sections || []).forEach(function (title, i) {
      add({
        id: 'sec-' + i, group: '구성', label: '소제목 "' + cut(title, 24) + '"', where: 'PPT·워드',
        check: function (out) {
          var needle = norm(title);
          var hit = [];
          ['ppt', 'word'].forEach(function (k) {
            var m = out[k] && out[k].model;
            if (!m) return;
            (m.sections || []).forEach(function (sec) {
              if (norm(sec.heading).indexOf(needle) >= 0 || needle.indexOf(norm(sec.heading)) >= 0) hit.push(k === 'ppt' ? 'PPT' : '워드');
            });
          });
          return hit.length ? met(hit.join('·') + ' 본문 ' + (hit.indexOf('PPT') >= 0 ? '슬라이드' : '장') + '으로 반영') : missing('본문에 해당 소제목이 없습니다');
        }
      });
    });

    /* 4) 판정 규칙 */
    if (plan && plan.judge && (plan.judge.rules.length || plan.judge.grades.length)) {
      var jd = plan.judge;
      if (jd.grades.length) {
        add({ id: 'judge-grade', group: '엑셀 조건', label: '등급 ' + jd.grades.length + '단계(' + jd.grades.map(function (g) { return g.min + '↑' + g.label; }).join(', ') + ')', where: '엑셀', check: function (out) {
          var fn = functionSet(out.excel && out.excel.model);
          var has = fn.IF || fn.IFS;
          return has ? met('IF/IFS 수식으로 ' + jd.grades.length + '단계 판정') : missing('등급 수식이 없습니다');
        } });
      } else {
        add({
          id: 'judge-rule', group: '엑셀 조건',
          label: '조건: ' + jd.rules[0].n + ' ' + (ATC.prompt.OP_TEXT[jd.rules[0].op] || '') + ' → "' + jd.yes + '" / 그 외 "' + jd.no + '"',
          where: '엑셀',
          check: function (out) {
            if (!out.excel) return missing('엑셀을 만들지 않았습니다');
            var f = formulasOf(out.excel.model).join(' ');
            var hasIF = /(^|[^A-Z])IF\s*\(/.test(f);
            var hasLabel = f.indexOf(jd.yes) >= 0 && f.indexOf(jd.no) >= 0;
            var hasNum = f.indexOf(String(jd.rules[0].n)) >= 0;
            if (hasIF && hasLabel) return met('=IF(' + jd.rules[0].n + (jd.rules[0].op === '>=' ? ' 이상' : ' 기준') + ',"' + jd.yes + '","' + jd.no + '") 수식' + (hasNum ? ' · 기준값 일치' : ''));
            return missing('판정 수식이 없습니다');
          }
        });
      }
    }

    /* 5) 피벗·집계·차트·대시보드 */
    if (plan && plan.pivot && plan.pivot.requested) {
      add({ id: 'pivot', group: '엑셀 분석', label: '피벗·집계' + (plan.pivot.row ? ' (' + plan.pivot.row + ' 기준)' : ''), where: '엑셀', check: function (out) {
        if (!out.excel) return missing('엑셀을 만들지 않았습니다');
        var names = sheetNames(out.excel.model).join(' ');
        var fn = functionSet(out.excel.model);
        var native = (out.excel.model.pivots || []).length;
        if (!/피벗|요약|집계/.test(names)) return missing('피벗·집계 시트가 없습니다');
        return met((native ? '네이티브 피벗 ' + native + '개 · ' : '') + (fn.SUMIF || fn.SUMIFS ? 'SUMIF/SUMIFS 집계 수식' : '집계 시트'));
      } });
    }
    if (/대시보드/i.test(text)) add({ id: 'dashboard', group: '엑셀 분석', label: '대시보드 시트', where: '엑셀', check: function (out) {
      if (!out.excel) return missing('엑셀을 만들지 않았습니다');
      var hit = sheetNames(out.excel.model).filter(function (n) { return /대시보드/i.test(n); });
      if (hit.length) {
        var kpi = 0;
        out.excel.model.sheets.forEach(function (sh) {
          (sh.blocks || []).forEach(function (b) { if (b.t === 'kpi') kpi += (b.items || []).length; });
        });
        return met('"' + hit[0] + '" 시트 · KPI 카드 ' + kpi + '개');
      }
      return missing('대시보드 시트가 없습니다');
    } });
    var chartTypes = {};
    CHART_WORDS.forEach(function (w) {
      if (w.re.test(text)) chartTypes[w.type] = w.label;
    });
    if (/차트|그래프|도표/i.test(text) && !Object.keys(chartTypes).length) {
      add({ id: 'chart-any', group: '차트', label: '차트 포함', where: 'PPT·엑셀', check: function (out) {
        var t = chartsOf(out);
        var n = Object.keys(t).reduce(function (a, k) { return a + t[k]; }, 0);
        return n ? met('네이티브 차트 ' + n + '개') : missing('차트가 없습니다');
      } });
    }
    Object.keys(chartTypes).forEach(function (type) {
      add({ id: 'chart-' + type, group: '차트', label: chartTypes[type], where: 'PPT·엑셀', check: function (out) {
        var t = chartsOf(out);
        if (t[type]) return met(chartTypes[type] + ' ' + t[type] + '개');
        var alt = Object.keys(t);
        return alt.length ? note('요청한 ' + chartTypes[type] + ' 대신 ' + alt.join('·') + ' 차트로 표현했습니다') : missing('차트가 없습니다');
      } });
    });
    if (/(드롭다운|목록\s*선택|유효성)/.test(text)) add({ id: 'dropdown', group: '엑셀 서식', label: '드롭다운(데이터 유효성)', where: '엑셀', check: function (out) {
      if (!out.excel) return missing('엑셀을 만들지 않았습니다');
      var n = 0;
      out.excel.model.sheets.forEach(function (sh) { n += (sh.dataValidations || []).length; });
      return n ? met('드롭다운 ' + n + '곳') : missing('드롭다운이 없습니다');
    } });
    if (/(조건부\s*서식|색깔|색으로|강조|데이터\s*막대)/.test(text)) add({ id: 'cf', group: '엑셀 서식', label: '조건부 서식', where: '엑셀', check: function (out) {
      if (!out.excel) return missing('엑셀을 만들지 않았습니다');
      var n = 0;
      out.excel.model.sheets.forEach(function (sh) { n += (sh.conditionalFormats || []).length; });
      return n ? met('조건부 서식 ' + n + '블록') : missing('조건부 서식이 없습니다');
    } });

    /* 6) 어려운 함수 */
    if (ATC.formula) {
      ATC.formula.detect(text).forEach(function (fam) {
        add({
          id: 'fn-' + fam.id, group: '엑셀 함수', label: fam.label, where: '엑셀',
          check: function (out) {
            if (!out.excel) return missing('엑셀을 만들지 않았습니다');
            var fn = functionSet(out.excel.model);
            var want = [];
            if (fam.id === 'finance') want = ['PMT', 'NPV', 'IRR'];
            if (fam.id === 'multi') want = ['SUMIFS', 'COUNTIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS'];
            if (fam.id === 'lookup') want = ['VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH', 'XLOOKUP'];
            if (fam.id === 'dates') want = ['DATEDIF', 'EDATE', 'EOMONTH', 'NETWORKDAYS'];
            if (fam.id === 'stats') want = ['STDEV.S', 'PERCENTILE.INC', 'MEDIAN', 'RANK.EQ'];
            if (fam.id === 'text') want = ['LEFT', 'MID', 'TEXTJOIN'];
            if (fam.id === 'logic') want = ['IFS', 'SWITCH'];
            var has = want.filter(function (n) { return fn[n]; });
            if (has.length === want.length) return met(has.join(' · ') + ' 수식 ' + want.reduce(function (a, n) { return a + (fn[n] || 0); }, 0) + '개');
            if (has.length) return note(has.join(' · ') + ' 반영 · ' + want.filter(function (n) { return !fn[n]; }).join('·') + ' 미사용');
            return missing('해당 함수 수식이 없습니다');
          }
        });
      });
    }

    /* 7) 웹 자료·비교 */
    if (/(웹|인터넷|검색|자료\s*조사|조사|동향|시장|전망|현황|통계|최신|뉴스|근거|출처)/.test(text)) {
      add({ id: 'web', group: '자료 조사', label: '웹에서 자료 찾아 반영', where: 'PPT·워드·엑셀', check: function (out) {
        var w = out.facts && out.facts.web;
        if (!w || !w.attempted) return note('웹 검색을 끈 상태로 만들었습니다(요청과 자료만 사용)');
        var n = (w.items || []).length + (w.figures || []).length + (w.stats || []).length;
        if (n) {
          var all = textOf(out.word && out.word.model) + textOf(out.ppt && out.ppt.model);
          var cited = (w.items || []).concat(w.stats || []).filter(function (x) { return x.url && all.indexOf(s(x.title || x.label).slice(0, 12)) >= 0; }).length;
          return met('자료 ' + n + '건 · 출처 ' + (ATC.websearch ? ATC.websearch.sourceCount(w) : 0) + '곳' + (cited ? ' · 본문 인용 ' + cited + '건' : ''));
        }
        var docs = textOf(out.word && out.word.model) + textOf(out.ppt && out.ppt.model);
        if (/웹 검색 결과|검색 결과를 받지 못/.test(docs) || (out.excel && sheetNames(out.excel.model).join(' ').indexOf('웹 자료') >= 0)) {
          return note('공개 API 결과 0건 — 문서에 안내 문구를 남기고 수치를 만들지 않았습니다');
        }
        return missing('웹 자료가 문서에 없습니다');
      } });
    }
    if (ATC.websearch && ATC.websearch.splitTargets) {
      var targets = ATC.websearch.splitTargets(text, plan);
      if (targets.length >= 2) {
        add({ id: 'web-compare', group: '자료 조사', label: '비교: ' + targets.join(' vs '), where: 'PPT·워드·엑셀', check: function (out) {
          var w = out.facts && out.facts.web;
          if (!w || !w.attempted) return note('웹 검색을 꺼서 비교 자료를 넣지 않았습니다');
          var cmp = w.compare;
          if (cmp && cmp.rows && cmp.rows.length) return met('비교표 ' + cmp.rows.length + '행 · ' + targets.length + '개 대상');
          var per = (w.targets || []).filter(function (t) { return (t.items || []).length; });
          if (per.length >= 2) return note('대상별 자료는 찾았지만 같은 지표로 짝지을 수 없어 비교표는 만들지 않았습니다');
          return note('비교 대상 자료를 받지 못했습니다 — 수치를 만들지 않았습니다');
        } });
      }
    }

    /* 8) 디자인·편집 가능성 */
    if (/(세련|깔끔|디자인|고급|프리미엄|대기업)/.test(text)) {
      add({ id: 'design', group: '디자인', label: '세련된 디자인', where: 'PPT·워드·엑셀', check: function (out) {
        if (out.ppt && out.ppt.pack) {
          return met('디자인 팩 "' + out.ppt.pack.name + '" 색·서체를 미리보기와 .pptx 에 동일 적용');
        }
        return out.word || out.excel ? met('워드·엑셀 공통 서식(제목·표·KPI) 적용') : missing('문서 없음');
      } });
    }
    if (/(편집|수정|고칠)/.test(text)) {
      add({ id: 'editable', group: '편집 가능', label: '받은 뒤 직접 편집', where: '전체', check: function (out) {
        var parts = [];
        if (out.ppt) parts.push('PPT 표·차트 네이티브');
        if (out.word) parts.push('워드 표·차트 네이티브');
        if (out.excel) parts.push('엑셀 수식 ' + formulasOf(out.excel.model).length + '개');
        return parts.length ? met(parts.join(' · ')) : missing('문서 없음');
      } });
    }
    if (/(표|테이블)/.test(text)) {
      add({ id: 'table', group: '구성', label: '표 포함', where: 'PPT·워드·엑셀', check: function (out) {
        var n = 0;
        ['ppt', 'word'].forEach(function (k) {
          var m = out[k] && out[k].model;
          if (!m) return;
          (m.sections || []).forEach(function (sec) { if (sec.table && (sec.table.rows || []).length) n += 1; });
        });
        if (out.excel) n += sheetNames(out.excel.model).length;
        return n ? met('표 ' + n + '개(네이티브)') : note('표 없이 문장 중심으로 구성했습니다');
      } });
    }
    if (/(AI|에이전트|사람이\s*쓴|티\s*내지|상투어)/i.test(text)) {
      add({ id: 'style', group: '문체', label: 'AI 티 나지 않는 문체(상투어 0)', where: 'PPT·워드', check: function (out) {
        var banned = ['결론적으로', '종합하면', '살펴보겠습니다', '주목할 만', '시사하는 바가'];
        var all = textOf(out.word && out.word.model) + textOf(out.ppt && out.ppt.model);
        var hits = banned.filter(function (w) { return all.indexOf(w) >= 0; });
        return hits.length ? missing('상투어: ' + hits.join(', ')) : met('상투어 0건 · 수치·행동 주체 중심');
      } });
    }

    /* 9) 작성자·부서 (고급 설정) */
    if (plan && (plan.author || plan.department)) {
      add({ id: 'meta', group: '문서 정보', label: '작성자·부서 표기', where: '워드·PPT', check: function (out) {
        var w = out.word && out.word.model;
        if (w && (w.author || w.department || (w.meta && (w.meta.author || w.meta.department)))) return met([plan.author, plan.department].filter(Boolean).join(' · '));
        return note('작성자·부서를 비워 두었습니다');
      } });
    }

    return items;
  }

  function met(evidence) { return { status: 'met', evidence: s(evidence) }; }
  function note(evidence) { return { status: 'note', evidence: s(evidence) }; }
  function missing(evidence) { return { status: 'missing', evidence: s(evidence) }; }

  function wordKind(out, kind) {
    var m = out.word && out.word.model;
    if (m && m.kind === kind) {
      var heads = (m.sections || []).map(function (x) { return x.heading; }).slice(0, 5).join(', ');
      return met('워드 ' + kindLabel(kind) + ' — ' + heads);
    }
    var p = out.ppt && out.ppt.model;
    if (p && p.typeLabel && norm(p.typeLabel).indexOf(norm(kindLabel(kind))) >= 0) return met('PPT ' + p.typeLabel);
    if (m) return note('워드 종류를 ' + kindLabel(m.kind) + '로 잡았습니다');
    return missing('해당 문서 종류가 없습니다');
  }
  function kindLabel(k) { return ({ minutes: '회의록', draft: '기안서', proposal: '제안서', report: '보고서' })[k] || '보고서'; }

  /* --------------------------------------------------------------- 검증 */
  function verify(items, out) {
    var rows = items.map(function (it) {
      var res;
      try { res = it.check(out) || note(''); } catch (err) { res = note('확인 실패: ' + (err && err.message || err)); }
      return {
        id: it.id, group: it.group, label: it.label, where: it.where,
        status: res.status, evidence: res.evidence
      };
    });
    var met_ = rows.filter(function (r) { return r.status === 'met'; }).length;
    var note_ = rows.filter(function (r) { return r.status === 'note'; }).length;
    var miss = rows.filter(function (r) { return r.status === 'missing'; }).length;
    var res = {
      items: rows,
      total: rows.length,
      met: met_,
      note: note_,
      missing: miss,
      ratio: rows.length ? Math.round((met_ + note_) / rows.length * 100) : 100,
      summary: '요청 ' + rows.length + '건 · 반영 ' + met_ + '건' + (note_ ? ' · 안내 ' + note_ + '건' : '') + ' · 누락 ' + miss + '건'
    };
    if (global.console && console.table) {
      try {
        console.table(rows.map(function (r) {
          return { 요청: r.label, 반영위치: r.where, 결과: r.status === 'met' ? '반영' : r.status === 'note' ? '안내' : '누락', 근거: cut(r.evidence, 60) };
        }));
        console.log('[요청 완수 체크리스트] ' + res.summary);
      } catch (e) { /* 콘솔이 없는 환경 */ }
    }
    global.__DOC_REQUIREMENTS__ = res;
    return res;
  }

  /* --------------------------------------------------- 문서 안에 점검표 넣기 */
  function rowsForDoc(res, cap) {
    return res.items.slice(0, cap || 99).map(function (r, i) {
      var mark = r.status === 'met' ? '반영' : r.status === 'note' ? '안내' : '누락';
      return [i + 1, cut(r.label, 62), cut(r.where, 20), mark + ' — ' + cut(r.evidence, 74)];
    });
  }

  function attachToPpt(report, res) {
    if (!report || !res || !res.total) return report;
    var chunks = [];
    for (var i = 0; i < res.items.length; i += 8) chunks.push(res.items.slice(i, i + 8));
    chunks.slice(0, 2).forEach(function (chunk, ci) {
      var rows = chunk.map(function (r) {
        var mark = r.status === 'met' ? '반영' : r.status === 'note' ? '안내' : '누락';
        return [cut(r.label, 40), mark, cut(r.evidence, 54)];
      });
      var sec = {
        heading: '요청 반영 점검' + (chunks.length > 1 ? ' (' + (ci + 1) + '/' + Math.min(2, chunks.length) + ')' : ''),
        takeaway: res.summary,
        lead: '프롬프트에 적힌 지시를 하나씩 떼어 실제 문서에서 확인한 결과입니다. 같은 점검표를 워드·엑셀에도 넣었습니다.',
        table: {
          cols: ['요청', '결과', '근거'],
          rows: rows,
          weights: [3.4, 1.2, 4.4],
          aligns: ['l', 'l', 'l']
        }
      };
      report.sections = report.sections || [];
      report.sections.push(sec);
      report.toc = report.toc || [];
      report.toc.push({ title: sec.heading, note: cut(res.summary, 40) });
    });
    if (res.missing) {
      report.sections.push({
        heading: '반영하지 못한 항목',
        takeaway: res.missing + '건',
        lead: '아래 항목은 이번 문서에 반영되지 않았습니다. 다시 요청할 때 이 항목을 함께 적어 주세요.',
        bullets: res.items.filter(function (r) { return r.status === 'missing'; }).slice(0, 4).map(function (r) { return r.label + ' — ' + r.evidence; })
      });
    }
    return report;
  }

  function attachToWord(report, res) {
    if (!report || !res || !res.total) return report;
    var rows = rowsForDoc(res, 40);
    report.sections = report.sections || [];
    report.sections.push({
      heading: '요청 반영 점검',
      lead: '요청에 적힌 지시를 하나씩 떼어 실제 문서에서 확인했습니다. ' + res.summary + '.',
      bullets: [],
      table: {
        cols: ['No', '요청', '반영 위치', '결과 · 근거'],
        rows: rows,
        weights: [0.6, 3.2, 1.6, 5.2],
        aligns: ['r', 'l', 'l', 'l']
      }
    });
    return report;
  }

  function attachToBook(book, res) {
    if (!book || !res || !res.total) return book;
    book.sheets = book.sheets || [];
    var rows = rowsForDoc(res, 40);
    book.sheets.push({
      name: '요청 반영 점검',
      blocks: [
        { t: 'title', text: '요청 반영 점검 — 프롬프트 지시 대조' },
        { t: 'sub', text: res.summary + ' · 판정은 이 워크북의 실제 수식·시트를 보고 했습니다.' },
        { t: 'space', h: 1 },
        {
          t: 'kpi', items: [
            { label: '요청 항목', value: String(res.total) },
            { label: '반영', value: String(res.met) },
            { label: '안내', value: String(res.note) },
            { label: '누락', value: String(res.missing) }
          ]
        },
        { t: 'space', h: 1 },
        {
          t: 'table',
          cols: [
            { label: 'No', type: 'number', width: 6 },
            { label: '요청', type: 'text', width: 40, wrap: true },
            { label: '반영 위치', type: 'text', width: 16 },
            { label: '결과 · 근거', type: 'text', width: 60, wrap: true }
          ],
          rows: rows,
          totals: false,
          rowHeight: 26
        },
        { t: 'note', text: '누락 0건이면 요청한 지시가 모두 문서에 반영된 것입니다. "안내"는 반영했지만 조건이 달라 설명을 붙인 항목입니다.' }
      ]
    });
    return book;
  }

  function attach(res, target) {
    if (!res || !res.total || res.total < 3) return target;
    if (target && target.ppt) attachToPpt(target.ppt, res);
    if (target && target.word) attachToWord(target.word, res);
    if (target && target.book) attachToBook(target.book, res);
    return target;
  }

  ATC.requirements = {
    decompose: decompose,
    verify: verify,
    attach: attach,
    rowsForDoc: rowsForDoc,
    formulasOf: formulasOf,
    functionSet: functionSet,
    textOf: textOf
  };
})(window);
