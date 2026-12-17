/* ==========================================================================
   문서 자동화 · compose.js
   계산된 사실(facts) → PPT·Word 문서 모델
   · 문장은 실제 수치로 쓴다. 자료에 없는 값은 '—' 또는 입력 항목으로 둔다.
   · 상투어(결론적으로·종합하면·살펴보겠습니다 등)를 쓰지 않고, 행동 주체·기한·수치로 쓴다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var AN = ATC.analyze;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function n0(v) { return v === null || v === undefined || !isFinite(v) ? '—' : C.fmtNum(v, 0); }
  function n1(v) { return v === null || v === undefined || !isFinite(v) ? '—' : C.fmtNum(v, 1); }
  function pct(a, b) { return b ? (a / b * 100).toFixed(1) + '%' : '—'; }
  function cut(t, n) { return C.truncate(s(t), n); }
  function uniq(list) {
    var seen = {}, out = [];
    list.forEach(function (x) { var k = s(x); if (!k || seen[k]) return; seen[k] = 1; out.push(k); });
    return out;
  }
  function today() { return C.fmtKoreanDate(new Date()); }

  /* ------------------------------------------------------------ 사실 모으기 */
  function factsOf(ctx, plan) {
    var tables = (ctx && ctx.tables) || [];
    var docs = (ctx && ctx.docs) || [];
    var images = (ctx && ctx.images) || [];
    var table = tables[0] || null;
    var prof = table ? AN.profile(table) : null;
    var scoreCol = null;
    if (prof) {
      /* 요청에 열 이름이 있으면 그 열을 쓴다 */
      var raw = s(plan && plan.raw);
      scoreCol = prof.numCols.filter(function (c) { return raw.indexOf(c.header) >= 0; })[0] || prof.score;
    }
    var jd = prof ? AN.judge(prof, plan, scoreCol) : null;

    var doc = docs[0] || null;
    var docSections = doc ? docBriefs(doc) : [];
    var docNums = doc ? AN.docNumbers(doc) : [];

    var pivot = null;
    if (prof && plan && plan.pivot && plan.pivot.requested) {
      pivot = planPivot(prof, plan);
    }

    var items = [];
    if (prof) items = prof.rows;
    var sourceLabel = [];
    tables.forEach(function (t) { if (t.source && sourceLabel.indexOf(t.source) < 0) sourceLabel.push(t.source); });
    docs.forEach(function (d) { if (d.name && sourceLabel.indexOf(d.name) < 0) sourceLabel.push(d.name); });

    return {
      prof: prof, table: table, jd: jd, doc: doc, docSections: docSections,
      docNums: docNums, pivot: pivot, images: images,
      web: (plan && plan.web) || null,
      files: (ctx && ctx.files) || [],
      sourceLabel: sourceLabel.join(', ') || '입력 자료 없음',
      hasData: !!(prof || doc),
      dateLabel: today(),
      author: s(plan && plan.author) || '',
      department: s(plan && plan.department) || ''
    };
  }

  /* 문서 → 소제목 단위 정리 (PDF·DOCX·PPTX·TXT 공통) */
  function docBriefs(doc) {
    var paras = (doc.paragraphs || []).filter(function (p) { return s(p.text).length > 1; });
    var out = [];
    var cur = null;
    paras.forEach(function (p) {
      var text = s(p.text);
      var isHead = p.level === 1 || p.level === 2 || p.level === 3 ||
        (text.length <= 28 && !/[.。!?]$/.test(text) && /^[가-힣A-Za-z0-9]/.test(text) && !p.bullet);
      if (isHead) {
        if (cur) out.push(cur);
        cur = { heading: text.replace(/^#+\s*/, ''), bullets: [], lead: '' };
        return;
      }
      if (!cur) cur = { heading: s(doc.title) || '본문', bullets: [], lead: '' };
      if (p.bullet) cur.bullets.push(cut(text, 160));
      else if (!cur.lead) cur.lead = cut(text, 220);
      else cur.bullets.push(cut(text, 160));
    });
    if (cur) out.push(cur);
    /* 슬라이드 문서는 슬라이드 제목을 그대로 쓴다 */
    if (!out.length && doc.slides) {
      doc.slides.forEach(function (sl, i) {
        var lines = (sl.lines || []).filter(function (x) { return s(x); });
        out.push({ heading: s(sl.title) || ('슬라이드 ' + (i + 1)), lead: '', bullets: lines.slice(0, 5).map(function (x) { return cut(x, 160); }) });
      });
    }
    return out.filter(function (o) { return o.heading || o.bullets.length; }).slice(0, 18);
  }

  /* 피벗 계획 — 표의 실제 열 이름에 맞춘다 */
  function planPivot(prof, plan) {
    var p = plan.pivot;
    var rowCol = null, colCol = null, valCol = null;
    var keys = [p.row, p.col].filter(Boolean);
    keys.forEach(function (key) {
      var syn = (ATC.prompt && ATC.prompt) ? null : null;
      var match = prof.catCols.filter(function (c) {
        return c.header.indexOf(key) >= 0 || key.indexOf(c.header) >= 0;
      })[0];
      if (match && !rowCol) rowCol = match;
      else if (match && !colCol) colCol = match;
    });
    if (!rowCol) rowCol = prof.catCols.filter(function (c) { return c.distinct > 1 && c.distinct <= 30; })[0] || prof.catCols[0] || null;
    if (!colCol) {
      colCol = prof.catCols.filter(function (c) { return c !== rowCol && /월|분기|일자|날짜|연도|년/.test(c.header); })[0] || null;
    }
    var measures = p.measures || [];
    valCol = prof.numCols.filter(function (c) {
      return measures.some(function (m) { return c.header.indexOf(m) >= 0; });
    })[0] || prof.numCols.filter(function (c) { return c !== prof.score; })[0] || prof.numCols[0] || null;

    if (!rowCol) return null;
    var fn = p.fn === 'average' ? 'average' : p.fn === 'count' ? 'count' : 'sum';
    var groups = AN.groupBy(prof, rowCol, valCol, fn);
    var total = groups.reduce(function (a, g) { return a + (fn === 'count' ? g.count : g.sum); }, 0);
    var byCol = null;
    if (colCol) {
      var map = {};
      prof.rows.forEach(function (r) {
        var g = s(r[rowCol.idx]) || '(빈 값)';
        var c = s(r[colCol.idx]) || '(빈 값)';
        var v = valCol ? AN.num(r[valCol.idx]) : 1;
        map[g] = map[g] || {};
        map[g][c] = (map[g][c] || 0) + (v === null ? 0 : (fn === 'count' ? 1 : v));
      });
      byCol = { map: map, cols: uniq(prof.rows.map(function (r) { return s(r[colCol.idx]) || '(빈 값)'; })) };
    }
    return {
      rowCol: rowCol, colCol: colCol, valCol: valCol, fn: fn,
      groups: groups, total: total, byCol: byCol,
      fnLabel: fn === 'average' ? '평균' : fn === 'count' ? '건수' : '합계'
    };
  }

  /* -------------------------------------------------------------- 공통 조각 */
  function scoreBins(prof) {
    var col = prof.score;
    if (!col || !col.values.length) return null;
    var min = Math.floor(col.min / 10) * 10;
    var max = Math.ceil(col.max / 10) * 10;
    if (max === min) max = min + 10;
    var bins = [];
    for (var b = min; b < max; b += 10) {
      var lo = b, hi = b + 9;
      var count = col.values.filter(function (v) { return v >= lo && (b + 10 === max ? v <= hi + 1 : v <= hi); }).length;
      bins.push({ label: lo + '~' + (b + 10 === max ? hi + 1 : hi), count: count });
    }
    return { bins: bins, min: min, max: max };
  }

  function judgeTable(f) {
    var jd = f.jd;
    if (!jd) return null;
    if (jd.mode === 'grade') {
      var rows = jd.ladder.map(function (g) {
        var c = jd.dist[g.label] || 0;
        return [g.label, g.min + '점 ' + ATC.prompt.OP_TEXT[g.op], n0(c), pct(c, jd.results.length)];
      });
      var miss = jd.dist[jd.elseLabel] || 0;
      rows.push([jd.elseLabel, jd.ladder[jd.ladder.length - 1].min + '점 미만', n0(miss), pct(miss, jd.results.length)]);
      return { cols: ['등급', '기준', '인원', '비중'], rows: rows, weights: [1.4, 2.4, 1.2, 1.2], aligns: ['l', 'l', 'r', 'r'] };
    }
    var total = jd.total;
    return {
      cols: ['구분', '기준', '인원', '비중'],
      rows: [
        [jd.yes, jd.threshold + '점 ' + ATC.prompt.OP_TEXT[jd.op], n0(jd.pass), pct(jd.pass, total)],
        [jd.no, jd.threshold + '점 ' + (jd.op === '>=' ? '미만' : jd.op === '>' ? '이하' : jd.op === '<' ? '이상' : '초과'), n0(jd.fail), pct(jd.fail, total)],
        ['합계', '—', n0(total), '100.0%']
      ],
      weights: [1.4, 2.6, 1.2, 1.2], aligns: ['l', 'l', 'r', 'r']
    };
  }

  function topRows(prof, jd, dir, count) {
    var col = jd ? jd.col : prof.score;
    if (!col) return null;
    var pairs = prof.rows.map(function (r, i) {
      var v = AN.num(r[col.idx]);
      var name = prof.nameCol ? s(r[prof.nameCol.idx]) || ('행 ' + (i + 1)) : ('행 ' + (i + 1));
      return { name: name, value: v, verdict: jd ? jd.results[i] : '', row: r };
    }).filter(function (p) { return p.value !== null; });
    pairs.sort(function (a, b) { return dir === 'desc' ? b.value - a.value : a.value - b.value; });
    var picked = pairs.slice(0, count);
    var cols = [prof.nameCol ? prof.nameCol.header : '이름', col.header];
    if (jd) cols.push(jd.header);
    var rows = picked.map(function (p) {
      var out = [p.name, n1(p.value)];
      if (jd) out.push(p.verdict || '—');
      return out;
    });
    return { cols: cols, rows: rows, weights: jd ? [2.6, 1.4, 1.6] : [3, 1.6], aligns: jd ? ['l', 'r', 'l'] : ['l', 'r'] };
  }

  function statsTable(prof) {
    if (!prof.numCols.length) return null;
    var rows = prof.numCols.slice(0, 6).map(function (c) {
      return [c.header, n0(c.count), n1(c.avg), n1(c.min), n1(c.max)];
    });
    return {
      cols: ['항목', '건수', '평균', '최소', '최대'],
      rows: rows, weights: [2.6, 1.1, 1.2, 1.1, 1.1], aligns: ['l', 'r', 'r', 'r', 'r']
    };
  }

  function groupTable(pv) {
    var cap = 9;
    var rows = pv.groups.slice(0, cap).map(function (g) {
      return [g.key, n0(g.count), pv.fn === 'average' ? n1(g.avg) : n0(g.sum), pct(pv.fn === 'average' ? g.avg : g.sum, pv.fn === 'average' ? (pv.total / Math.max(1, pv.groups.length)) : pv.total)];
    });
    if (pv.groups.length > cap) rows.push(['외 ' + (pv.groups.length - cap) + '곳', '', '', '']);
    return {
      cols: [pv.rowCol.header, '건수', pv.fnLabel + (pv.valCol ? ' ' + pv.valCol.header : ''), '비중'],
      rows: rows, weights: [2.4, 1.1, 1.7, 1.1], aligns: ['l', 'r', 'r', 'r']
    };
  }

  function imgList(f) {
    return (f.images || []).slice(0, 4).map(function (img, i) {
      return Object.assign({}, img, { caption: img.caption || img.name || ('자료 사진 ' + (i + 1)) });
    });
  }

  /* ------------------------------------------------------------- 웹 자료
     검색으로 실제 받은 것만 문서에 넣는다. 항목마다 출처 이름과 주소를 붙인다. */
  function shortUrl(u) {
    return s(u).replace(/^https?:\/\//, '').replace(/\/$/, '');
  }

  function webHas(w) {
    if (!w || !w.attempted) return false;
    return !!((w.items || []).length + (w.figures || []).length + (w.stats || []).length);
  }

  function webSourceRows(w, cap) {
    var rows = [], seen = {};
    function add(provider, title, url) {
      var key = s(url) || s(title);
      if (!key || seen[key]) return;
      seen[key] = 1;
      rows.push({ provider: s(provider) || '자료', title: s(title) || s(url), url: s(url) });
    }
    (w.items || []).forEach(function (it) { add(it.provider, it.title, it.url); });
    (w.stats || []).forEach(function (x) { add(x.source, x.label + (x.year ? ' ' + x.year : ''), x.url); });
    (w.figures || []).forEach(function (fv) { add(fv.provider, fv.source, fv.url); });
    return rows.slice(0, cap || 8);
  }

  function webProviderLine(w) {
    var seen = {}, out = [];
    (w.items || []).forEach(function (it) {
      if (it.provider && !seen[it.provider]) { seen[it.provider] = 1; out.push(it.provider); }
    });
    if ((w.stats || []).length) out.push('World Bank');
    out = uniq(out);
    return out.slice(0, 3).join(' · ') + (out.length > 3 ? ' 등' : '');
  }

  function webSections(f, plan, opt) {
    opt = opt || {};
    var w = f.web;
    var out = [];
    if (!w || !w.attempted) return out;
    var items = (w.items || []).slice();
    var figs = (w.figures || []).slice();
    var stats = (w.stats || []).slice();
    var deep = (w.sections || []).slice();
    var capItems = opt.capItems || 8;
    var capFig = opt.capFig || 6;
    var groups = { wiki: [], academic: [], news: [] };
    items.forEach(function (it) {
      var p = it.provider || '';
      if (/위키|Wikidata/.test(p)) groups.wiki.push(it);
      else if (/OpenAlex|Crossref|OpenAI/.test(p)) groups.academic.push(it);
      else groups.news.push(it);
    });

    /* 비교표 — 같은 지표를 두 대상에서 각각 확인한 것만 넣는다 */
    if (w.compare && (w.compare.rows || []).length) {
      var names = w.compare.targets || [];
      var cols = ['지표'].concat(names).concat(['출처']);
      out.push({
        heading: '비교 — ' + names.join(' · '),
        takeaway: names.join(' vs ') + ' · 지표 ' + w.compare.rows.length + '개',
        lead: names.join('과 ') + '를 같은 지표로 나란히 놓았습니다. 두 원문에서 모두 확인된 값만 넣고, 확인되지 않은 칸은 — 로 두었습니다.',
        table: {
          cols: cols,
          rows: w.compare.rows.slice(0, 7).map(function (r) {
            return [r.metric].concat(r.values.map(function (v) { return cut(v, 20); })).concat([cut((r.sources || []).join(' / '), 34)]);
          }),
          weights: [1.5].concat(names.map(function () { return 1.5; })).concat([2.6]),
          aligns: ['l'].concat(names.map(function () { return 'r'; })).concat(['l'])
        }
      });
    }

    if (groups.wiki.length) {
      var main = groups.wiki[0];
      var mine = deep.filter(function (x) { return (x.provider || '') === '위키백과' || (x.provider || '').indexOf('위키') >= 0; });
      if (mine.length >= 2) {
        out.push({
          heading: '배경 — ' + cut(main.title, 24),
          takeaway: mine.length + '개 항목 · 원문 문장',
          lead: cut(main.snippet, 190),
          bullets: mine.slice(0, 4).map(function (x) {
            return cut(x.heading + ' — ' + (x.lead || ''), 130);
          })
        });
        out.push({
          heading: '항목별 확인 내용',
          takeaway: mine.length + '항목',
          lead: '백과 본문을 소제목별로 나눠 숫자·연도가 있는 문장을 그대로 옮겼습니다.',
          table: {
            cols: ['소제목', '확인 문장', '출처'],
            rows: mine.slice(0, 6).map(function (x) { return [cut(x.heading, 16), cut(x.lead, 76), cut(x.page || main.title, 18)]; }),
            weights: [1.5, 5.4, 1.9], aligns: ['l', 'l', 'l']
          }
        });
      } else {
        out.push({
          heading: '배경 — ' + cut(main.title, 24),
          takeaway: cut(main.title, 52),
          lead: cut(main.snippet, 180),
          bullets: groups.wiki.slice(1, 4).map(function (it) {
            return cut((it.title ? it.title + ' — ' : '') + (it.snippet || it.title), 120);
          })
        });
      }
    }
    if (groups.academic.length) {
      out.push({
        heading: opt.academicHeading || '최근 연구·리포트',
        takeaway: groups.academic.length + '건' + (groups.academic[0].date ? ' · ' + groups.academic[0].date + '년' : ''),
        lead: '공개 문헌에서 제목과 발행 연도를 그대로 옮겼습니다.',
        table: {
          cols: ['연도', '제목', '발행처'],
          rows: groups.academic.slice(0, capItems).map(function (it) {
            return [it.date || '—', cut(it.title, 72), cut(it.snippet || '—', 28)];
          }),
          weights: [1, 5.8, 2.4], aligns: ['r', 'l', 'l']
        }
      });
    }
    if (groups.news.length) {
      out.push({
        heading: '업계 동향',
        takeaway: groups.news.length + '건',
        lead: '공개 게시물의 제목과 날짜입니다. 원문은 출처 장에 있습니다.',
        bullets: groups.news.slice(0, 4).map(function (it) {
          return cut(it.title + (it.date ? ' (' + it.date + ')' : ''), 130);
        })
      });
    }
    if (figs.length) {
      out.push({
        heading: '자료에서 확인한 수치',
        takeaway: figs.length + '개 항목 · 출처 표기',
        lead: '검색한 원문의 문장에서 숫자와 단위를 그대로 옮겼습니다. 문장 전체는 원문에 있습니다.',
        table: {
          cols: ['출처', '확인 내용', '수치'],
          rows: figs.slice(0, capFig).map(function (fv) {
            return [cut(fv.provider || fv.source || '—', 12), cut(fv.label, 78), fv.value || '—'];
          }),
          weights: [1.9, 4.7, 1.3], aligns: ['l', 'l', 'r']
        }
      });
    }
    if (stats.length) {
      out.push({
        heading: '거시 지표',
        takeaway: stats.length + '개 지표 · 최신 발표치',
        lead: 'World Bank 세계개발지표(WDI)에서 받은 값입니다. 기준연도를 함께 적었습니다.',
        table: {
          cols: ['지표', '값', '기준연도'],
          rows: stats.slice(0, 6).map(function (x) { return [cut(x.label, 38), x.value || '—', x.year || '—']; }),
          weights: [4.2, 2, 1.2], aligns: ['l', 'r', 'r']
        }
      });
    }
    var srcRows = webSourceRows(w, opt.capSources || 8);
    if (srcRows.length) {
      out.push({
        heading: '출처',
        takeaway: srcRows.length + '곳 · 원문 주소',
        lead: '문서에 인용한 자료의 원문 주소입니다.',
        table: {
          cols: ['구분', '제목', '주소'],
          rows: srcRows.map(function (src) {
            return [cut(src.provider, 12), cut(src.title, 42), cut(shortUrl(src.url), 38)];
          }),
          weights: [1.4, 3, 3.8], aligns: ['l', 'l', 'l']
        }
      });
    }
    if (!items.length && !figs.length && !stats.length) {
      out.push({
        heading: '웹 검색 결과',
        takeaway: '자료를 받지 못했습니다',
        lead: '검색어 ' + (w.queries || []).map(function (q) { return q.q; }).join(', ') +
          '로 공개 API를 조회했지만 결과를 받지 못했습니다. 네트워크나 API 응답을 확인한 뒤 다시 만들어 주세요.',
        bullets: (w.providers || []).filter(function (p) { return p.status === 'fail'; }).slice(0, 3).map(function (p) {
          return p.label + ' — ' + cut(p.error, 56);
        })
      });
    }
    /* 출처 장은 항상 남긴다 — 본문이 길어도 원문 주소를 빼지 않는다 */
    var cap = opt.max || 6;
    var srcSecs = out.filter(function (o) { return o.heading === '출처'; });
    var rest = out.filter(function (o) { return o.heading !== '출처'; });
    var keep = Math.max(1, cap - srcSecs.length);
    return rest.slice(0, keep).concat(srcSecs);
  }

  function webKpis(f) {
    var w = f.web;
    if (!w) return [];
    if (w.compare && (w.compare.rows || []).length) {
      var first = w.compare.rows[0];
      var names = w.compare.targets || [];
      return names.map(function (n, i) {
        return { label: cut(n, 12), value: cut(first.values[i] || '—', 14), note: first.metric + ' (원문 확인값)' };
      });
    }
    if ((w.stats || []).length) {
      return w.stats.slice(0, 4).map(function (x) {
        return { label: cut(x.label, 14), value: x.value, note: (x.year || '') + ' · World Bank' };
      });
    }
    var figs = (w.figures || []).slice(0, 3).map(function (fv) {
      return { label: cut(fv.source || fv.provider, 14), value: fv.value, note: cut(fv.label, 40) };
    });
    if (figs.length) return figs;
    return [
      { label: '검색 자료', value: String((w.items || []).length) + '건', note: webProviderLine(w) },
      { label: '출처', value: String(webSourceRows(w, 99).length) + '곳', note: '원문 주소 확인' }
    ];
  }

  function webSummary(f) {
    var w = f.web;
    var out = [];
    if (w.compare && (w.compare.rows || []).length) {
      w.compare.rows.slice(0, 2).forEach(function (r) {
        out.push(r.metric + ': ' + (w.compare.targets || []).map(function (n, i) { return n + ' ' + (r.values[i] || '—'); }).join(', '));
      });
    }
    (w.sections || []).slice(0, 2).forEach(function (x) {
      if (out.length >= 3) return;
      var line = cut(x.heading + ' — ' + (x.lead || ''), 108);
      if (out.indexOf(line) < 0 && x.lead) out.push(line);
    });
    (w.figures || []).slice(0, 2).forEach(function (fv) { if (out.length < 3) out.push(cut(fv.label, 108)); });
    (w.items || []).slice(0, 2).forEach(function (it) {
      if (out.length >= 3) return;
      var line = cut(it.title + (it.snippet ? ' — ' + it.snippet : ''), 108);
      if (out.indexOf(line) < 0) out.push(line);
    });
    return uniq(out).slice(0, 3);
  }

  /* --------------------------------------------------------- 요청 목차 반영
     '목차: 개요, 평가 기준, 판정 결과 …' 처럼 사용자가 장 구성을 직접 적으면
     그 순서·제목을 그대로 쓰고, 내용은 이미 만든 장에서 주제가 같은 것을 붙인다. */
  function outlineTokens(x) {
    return String(x || '').toLowerCase().replace(/[^가-힣a-z0-9]+/g, ' ').split(' ').filter(function (w) { return w.length >= 2; });
  }
  function overlapScore(a, b) {
    var A = outlineTokens(a), B = outlineTokens(b), n = 0;
    A.forEach(function (w) {
      if (B.some(function (x) { return x.indexOf(w) >= 0 || w.indexOf(x) >= 0; })) n += 1;
    });
    return n;
  }
  function scaffoldSection(title, f, kind) {
    var bullets = [];
    if (f.jd) {
      var jd = f.jd;
      bullets.push('대상 ' + n0(jd.total) + '명 · ' + (jd.mode === 'grade'
        ? '등급 ' + jd.ladder.length + '단계'
        : jd.threshold + '점 기준 ' + jd.yes + ' ' + n0(jd.pass) + '명 · ' + jd.no + ' ' + n0(jd.fail) + '명'));
      bullets.push('평균 ' + n1(jd.col.avg) + '점 · 최고 ' + n1(jd.col.max) + '점 · 최저 ' + n1(jd.col.min) + '점');
    }
    if (f.pivot && f.pivot.groups.length) {
      bullets.push(f.pivot.rowCol.header + ' ' + n0(f.pivot.groups.length) + '개 · 1위 ' + cut(f.pivot.groups[0].key, 14) + ' ' + n0(f.pivot.groups[0].sum));
    }
    if (f.prof) bullets.push('원본 ' + cut(f.sourceLabel, 36) + ' · ' + n0(f.prof.rowCount) + '행 ' + n0(f.prof.colCount) + '열');
    if (webHas(f.web)) bullets.push('웹 자료 ' + ((f.web.items || []).length + (f.web.stats || []).length) + '건 · 출처 ' + webSourceRows(f.web, 99).length + '곳');
    if (!bullets.length) bullets.push('요청한 목차 순서대로 이 장을 두었습니다. 확정 수치는 앞 장의 표와 같습니다.');
    return { heading: title, takeaway: cut(bullets[0], 60), lead: '', bullets: bullets };
  }

  function applyOutline(sections, plan, f, kind) {
    var titles = (plan && plan.sections) || [];
    if (!titles.length || !sections.length) return sections;
    var pool = sections.slice();
    var used = {};
    var slots = titles.map(function (title) {
      var best = -1, bestScore = 0;
      pool.forEach(function (sec, i) {
        if (used[i]) return;
        var sc = overlapScore(sec.heading, title) * 2 + overlapScore((sec.takeaway || '') + ' ' + (sec.lead || ''), title);
        if (sc > bestScore) { bestScore = sc; best = i; }
      });
      if (best >= 0 && bestScore > 0) {
        used[best] = 1;
        return Object.assign({}, pool[best], { heading: title });
      }
      return null;
    });
    var rest = pool.filter(function (_, i) { return !used[i]; });
    var out = slots.map(function (sec, i) {
      if (sec) return sec;
      if (rest.length) {
        var next = rest.shift();
        return Object.assign({}, next, { heading: titles[i] });
      }
      return scaffoldSection(titles[i], f, kind);
    });
    rest.forEach(function (sec) {
      out.push(Object.assign({}, sec, { heading: cut(sec.heading + ' (추가)', 44) }));
    });
    return out;
  }

  /* ------------------------------------------------------------- PPT 모델 */
  function buildPpt(f, plan, ctx) {
    var title = plan.title;
    var kind = plan.docKind;
    var sections = [];
    var summaryPoints = [];
    var kpis = [];
    var lead = '';
    var table = judgeTable(f);

    if (f.jd) {
      var jd = f.jd;
      var col = jd.col;
      if (jd.mode === 'grade') {
        lead = '대상 ' + n0(jd.results.filter(Boolean).length) + '명의 ' + col.header + '을 ' + jd.ladder.length + '단계로 나눴습니다. 가장 많은 구간은 ' +
          topDist(jd.dist) + '입니다.';
        kpis = [
          { label: '대상', value: n0(jd.results.filter(Boolean).length), note: col.header + ' 기준' },
          { label: '최상위 등급', value: n0(jd.dist[jd.ladder[0].label] || 0), note: jd.ladder[0].label + ' (' + jd.ladder[0].min + '점 이상)' },
          { label: '평균', value: n1(col.avg), note: '최고 ' + n1(col.max) + ' · 최저 ' + n1(col.min) },
          { label: '편차', value: n1(col.max - col.min), note: '최고 − 최저' }
        ];
        summaryPoints = [
          jd.ladder[0].label + ' ' + n0(jd.dist[jd.ladder[0].label] || 0) + '명, ' + jd.elseLabel + ' ' + n0(jd.dist[jd.elseLabel] || 0) + '명으로 갈렸습니다.',
          '평균 ' + n1(col.avg) + '점, 중앙값 ' + n1(median(col.values)) + '점입니다.',
          '등급이 낮은 구간은 상위 구간과 ' + n1(gapBetween(jd)) + '점 차이입니다.'
        ];
        table = judgeTable(f);
        sections.push({
          heading: '등급 기준과 분포', takeaway: jd.ladder[0].label + ' ' + n0(jd.dist[jd.ladder[0].label] || 0) + '명, ' + jd.elseLabel + ' ' + n0(jd.dist[jd.elseLabel] || 0) + '명',
          lead: '기준선을 ' + jd.ladder.map(function (g) { return g.min + '점'; }).join('·') + '으로 두고 ' + col.header + '을 구간별로 집계했습니다.',
          table: table
        });
      } else {
        var ref = jd.total;
        lead = '대상 ' + n0(ref) + '명 가운데 ' + n0(jd.pass) + '명(' + pct(jd.pass, ref) + ')이 ' + jd.threshold + '점 기준을 넘었고, ' +
          n0(jd.fail) + '명(' + pct(jd.fail, ref) + ')이 넘지 못했습니다.';
        kpis = [
          { label: '대상', value: n0(ref), note: col.header + ' 입력 ' + n0(jd.total + jd.blank) + '건' },
          { label: jd.yes, value: n0(jd.pass), note: jd.threshold + '점 이상 · ' + pct(jd.pass, ref) },
          { label: jd.no, value: n0(jd.fail), note: jd.threshold + '점 미만 · ' + pct(jd.fail, ref) },
          { label: '평균', value: n1(col.avg), note: '최고 ' + n1(col.max) + ' · 최저 ' + n1(col.min) }
        ];
        summaryPoints = [
          jd.yes + ' 비율은 ' + pct(jd.pass, ref) + ', ' + jd.no + '은 ' + pct(jd.fail, ref) + '입니다.',
          '평균 ' + n1(col.avg) + '점으로 기준선 ' + jd.threshold + '점을 ' + n1(col.avg - jd.threshold) + '점 ' + (col.avg >= jd.threshold ? '웃돌았습니다' : '밑돌았습니다') + '.',
          '최고 ' + n1(col.max) + '점과 최저 ' + n1(col.min) + '점의 차이는 ' + n1(col.max - col.min) + '점입니다.'
        ];
        sections.push({
          heading: '판정 기준과 결과', takeaway: n0(ref) + '명 중 ' + n0(jd.pass) + '명이 ' + jd.threshold + '점 이상',
          lead: '표의 ' + col.header + ' 열을 ' + jd.threshold + '점 기준으로 나눴습니다. 빈 값 ' + n0(jd.blank) + '건은 판정에서 뺐습니다.',
          table: table
        });
      }

      var bins = scoreBins(f.prof);
      if (bins) {
        sections.push({
          heading: '점수 분포', takeaway: '평균 ' + n1(col.avg) + '점, 최고 ' + n1(col.max) + '점, 최저 ' + n1(col.min) + '점',
          lead: col.header + '을 10점 구간으로 묶었습니다. 세로축은 인원입니다.',
          chart: {
            type: 'col', title: col.header + ' 구간별 인원', catLabel: '구간',
            cats: bins.bins.map(function (b) { return b.label; }),
            series: [{ name: '인원', values: bins.bins.map(function (b) { return b.count; }) }],
            numFmt: '#,##0'
          },
          bullets: [
            topBin(bins.bins) + '이 가장 많습니다.',
            '기준선 ' + jd.threshold + '점을 사이에 두고 ' + (jd.pass >= jd.fail ? '위쪽' : '아래쪽') + '에 ' + n0(Math.max(jd.pass, jd.fail)) + '명이 있습니다.',
            '평균과 중앙값 차이는 ' + n1(Math.abs(col.avg - median(col.values))) + '점입니다.'
          ]
        });
      }

      var top = topRows(f.prof, jd, 'desc', 5);
      if (top) {
        sections.push({
          heading: '상위 5명', takeaway: '최고점 ' + (top.rows[0] ? top.rows[0][1] + '점' : '—'),
          lead: col.header + '이 높은 순서로 다섯 명을 뽑았습니다.',
          table: top
        });
      }
      var low = topRows(f.prof, jd, 'asc', 5);
      if (low && low.rows.length) {
        sections.push({
          heading: '하위 5명과 후속 조치', takeaway: '기준선 아래 ' + n0(jd.fail) + '명은 다음 평가 전에 보완 계획을 받습니다.',
          lead: '점수가 낮은 순서입니다. 담당자는 보완 과제와 기한을 적어 회신합니다.',
          table: low,
          bullets: [
            jd.no + ' ' + n0(jd.fail) + '명은 2주 안에 보완 계획서를 제출합니다.',
            '평가자 ' + (f.author || '담당자') + '는 재평가 일정을 잡아 공지합니다.'
          ]
        });
      }
    } else if (f.pivot) {
      var pv = f.pivot;
      var g0 = pv.groups[0] || { key: '—', sum: 0, count: 0, avg: null };
      var share0 = pv.fn === 'average' ? g0.avg : (pv.total ? g0.sum / pv.total : 0);
      lead = pv.rowCol.header + ' 기준으로 ' + pv.fnLabel + (pv.valCol ? ' ' + pv.valCol.header : '') + '을 집계했습니다. ' +
        g0.key + '이 ' + n0(pv.fn === 'average' ? g0.avg : g0.sum) + (pv.valCol ? pv.valCol.header.replace(/[^\uAC00-\uD7A3]/g, '') : '') + '으로 가장 큽니다' +
        (pv.valCol && pv.fn !== 'count' ? ' (전체의 ' + (share0 * 100).toFixed(1) + '%)' : '') + '.';
      kpis = [
        { label: '집계 단위', value: n0(pv.groups.length), note: pv.rowCol.header + ' 기준' },
        { label: pv.fnLabel + ' 합계', value: n0(pv.total), note: pv.valCol ? pv.valCol.header : '건수' },
        { label: '1위', value: g0.key, note: n0(pv.fn === 'average' ? g0.avg : g0.sum) },
        { label: '평균', value: n1(pv.total / Math.max(1, pv.groups.length)), note: '단위당' }
      ];
      summaryPoints = [
        pv.groups.slice(0, 3).map(function (g) { return g.key + ' ' + n0(pv.fn === 'average' ? g.avg : g.sum); }).join(', ') + ' 순입니다.',
        '상위 3곳이 전체의 ' + pct(pv.groups.slice(0, 3).reduce(function (a, g) { return a + (pv.fn === 'average' ? g.avg : g.sum); }, 0), pv.fn === 'average' ? pv.total : pv.total) + '를 차지합니다.',
        '하위 ' + (pv.groups[pv.groups.length - 1] || {}).key + '은 1위의 ' + pct((pv.groups[pv.groups.length - 1] || {}).sum, g0.sum) + ' 수준입니다.'
      ];
      sections.push({
        heading: '집계 기준', takeaway: pv.rowCol.header + ' × ' + pv.fnLabel,
        lead: '행은 ' + pv.rowCol.header + (pv.colCol ? ', 열은 ' + pv.colCol.header : '') + ', 값은 ' + (pv.valCol ? pv.valCol.header + ' ' + pv.fnLabel : '건수') + '입니다.',
        table: {
          cols: ['구분', '내용'],
          rows: [
            ['행 축', pv.rowCol.header + ' (' + pv.groups.length + '개)'],
            ['열 축', pv.colCol ? pv.colCol.header + ' (' + (pv.byCol ? pv.byCol.cols.length : 0) + '개)' : '없음'],
            ['값', (pv.valCol ? pv.valCol.header : '건수') + ' ' + pv.fnLabel],
            ['대상 행', n0(f.prof.rowCount) + '행'],
            ['원본', f.sourceLabel]
          ],
          weights: [1.4, 5], aligns: ['l', 'l']
        }
      });
      sections.push({
        heading: pv.rowCol.header + '별 ' + pv.fnLabel, takeaway: '1위 ' + g0.key + ' ' + n0(pv.fn === 'average' ? g0.avg : g0.sum),
        lead: '상위 ' + Math.min(9, pv.groups.length) + '곳을 순서대로 적었습니다.',
        table: groupTable(pv),
        chart: {
          type: 'bar', title: pv.rowCol.header + '별 ' + pv.fnLabel, catLabel: pv.rowCol.header,
          cats: pv.groups.slice(0, 8).map(function (g) { return cut(g.key, 10); }),
          series: [{ name: pv.fnLabel, values: pv.groups.slice(0, 8).map(function (g) { return pv.fn === 'average' ? g.avg : g.sum; }) }],
          numFmt: '#,##0'
        }
      });
      sections.push({
        heading: '숫자가 말하는 것', takeaway: '상위 3곳 집중도 ' + pct(pv.groups.slice(0, 3).reduce(function (a, g) { return a + (pv.fn === 'average' ? g.avg : g.sum); }, 0), pv.total),
        bullets: [
          g0.key + '의 비중은 ' + (pv.total ? ((pv.fn === 'average' ? g0.avg : g0.sum) / pv.total * 100).toFixed(1) : '0') + '%입니다.',
          '중간값 그룹은 ' + ((pv.groups[Math.floor(pv.groups.length / 2)] || {}).key || '—') + '이고 ' + n0((pv.groups[Math.floor(pv.groups.length / 2)] || {}).sum) + '입니다.',
          '1위와 최하위의 격차는 ' + n0((g0.sum || 0) - ((pv.groups[pv.groups.length - 1] || {}).sum || 0)) + '입니다.',
          '다음 단계로 ' + pv.rowCol.header + '별 목표를 정하고 월 단위로 다시 집계합니다.'
        ]
      });
    } else if (f.docSections.length) {
      var briefs = f.docSections;
      var main = briefs.filter(function (b) { return !/목차|차례|표지/.test(b.heading); });
      lead = cut((main[0] && main[0].lead) || (main[0] && main[0].bullets[0]) || plan.title + ' 자료를 정리했습니다.', 190);
      kpis = (f.docNums || []).slice(0, 4).map(function (x) { return { label: cut(x.label, 14), value: x.value, note: f.doc && f.doc.name ? f.doc.name : '' }; });
      if (!kpis.length && f.doc && f.doc.pageCount) {
        kpis = [{ label: '원본', value: f.doc.pageCount + (f.doc.kind === 'pptx' ? '장' : '쪽'), note: f.doc.name || '' }];
      }
      summaryPoints = uniq(main.map(function (b) { return b.lead || (b.bullets[0] || ''); }).filter(Boolean)).slice(0, 3).map(function (t) { return cut(t, 105); });
      main.slice(0, 7).forEach(function (b) {
        var sec = { heading: cut(b.heading, 40), takeaway: cut(b.lead || b.bullets[0] || b.heading, 58), lead: cut(b.lead, 170), bullets: b.bullets.slice(0, 4) };
        if (!sec.bullets.length && sec.lead) sec.bullets = [cut(sec.lead, 120)];
        sections.push(sec);
      });
      var bigTable = (f.doc.tables || []).slice().sort(function (a, b) { return (b.rows || []).length - (a.rows || []).length; })[0];
      if (bigTable && bigTable.rows && bigTable.rows.length) {
        sections.push({
          heading: cut(bigTable.name || '자료 표', 40), takeaway: bigTable.rows.length + '행 표를 그대로 옮겼습니다.',
          table: {
            cols: (bigTable.headers || []).slice(0, 7),
            rows: bigTable.rows.slice(0, 8).map(function (r) { return (r || []).slice(0, 7).map(function (x) { return cut(x, 26); }); }),
            weights: (bigTable.headers || []).slice(0, 7).map(function (h, i) { return i === 0 ? 2.6 : 1.6; }),
            aligns: (bigTable.headers || []).slice(0, 7).map(function (h, i) { return i === 0 ? 'l' : 'r'; })
          }
        });
      }
      if (!lead) lead = plan.title + ' 자료의 소제목 ' + main.length + '개를 순서대로 정리했습니다.';
    } else if (webHas(f.web)) {
      /* 자료 파일은 없고 웹에서 찾은 내용이 있다 — 찾은 자료로 본문을 쓴다 */
      var wsec = webSections(f, plan, { capItems: 8, capFig: 5, capSources: 8, max: 6 });
      var firstItem = (f.web.items || [])[0];
      lead = cut((firstItem && firstItem.snippet) || (f.web.figures[0] && f.web.figures[0].label) ||
        (plan.title + ' 관련 공개 자료를 정리했습니다.'), 190);
      kpis = webKpis(f);
      summaryPoints = webSummary(f);
      wsec.forEach(function (sec) { sections.push(sec); });
    } else {
      /* 자료도 검색 결과도 없는 경우 — 수치를 만들지 않고 틀과 입력 항목을 만든다 */
      var struct = defaultStructure(kind, plan);
      lead = plan.title + ' 문서를 ' + struct.length + '개 장으로 잡았습니다. 확정된 수치는 첨부 자료에서 채우고, 없는 값은 입력 항목으로 남겼습니다.';
      kpis = [
        { label: '문서 종류', value: kindLabel(kind), note: plan.title },
        { label: '장 수', value: String(struct.length), note: '본문 기준' },
        { label: '기준일', value: C.fmtDate(new Date()).slice(5).replace('-', '.'), note: '작성 시점' }
      ];
      summaryPoints = struct.slice(0, 3).map(function (x) { return x.heading + ' — ' + x.note; });
      struct.forEach(function (x) {
        sections.push({ heading: x.heading, takeaway: x.note, lead: x.lead, bullets: x.bullets });
      });
    }

    /* 자료로 만든 문서에도 웹에서 찾은 내용을 보강해 붙인다 */
    if (f.hasData && webHas(f.web)) {
      webSections(f, plan, {
        capItems: 6, capFig: 5, capSources: 8, max: 4, academicHeading: '웹에서 찾은 리포트'
      }).forEach(function (sec) {
        if (sections.length < 10) sections.push(sec);
      });
      if (summaryPoints.length < 3) summaryPoints = uniq(summaryPoints.concat(webSummary(f))).slice(0, 3);
    }
    if (f.web && f.web.attempted && !webHas(f.web)) {
      sections.push({
        heading: '웹 검색 결과',
        takeaway: '자료를 받지 못했습니다',
        lead: '검색어 ' + (f.web.queries || []).map(function (q) { return q.q; }).join(', ') +
          '로 조회했지만 결과를 받지 못했습니다. ' + (f.hasData ? '본문 수치는 첨부 자료에서만 계산했습니다. ' : '') +
          '네트워크나 공개 API 응답을 확인한 뒤 다시 만들어 주세요.',
        bullets: ['검색 결과가 없을 때는 수치를 만들지 않습니다.']
      });
    }

    /* 요청에 목차를 직접 적었으면 그 제목·순서로 다시 배치한다 */
    sections = applyOutline(sections, plan, f, plan.docKind);
    var toc = sections.map(function (sec) { return { title: sec.heading, note: cut(sec.takeaway || sec.lead || '', 44) }; });
    var closing = closingOf(f, plan, kpis, sections);

    var report = {
      title: plan.title,
      subtitle: coverLine(f, plan),
      lead: lead,
      typeLabel: kindLabel(plan.docKind) + ' 발표자료',
      summaryTitle: plan.docKind === 'minutes' ? '회의 요지' : '핵심 요약',
      summaryKicker: 'SUMMARY',
      summaryPointsLabel: f.hasData || webHas(f.web) ? '자료에서 확인한 것' : '문서 구성',
      summaryPoints: summaryPoints,
      kpis: kpis.slice(0, 4),
      toc: toc,
      sections: sections.slice(0, (plan && plan.sections && plan.sections.length) ? Math.max(11, plan.sections.length + 3) : 11),
      closing: closing,
      images: imgList(f),
      photoNote: f.images.length ? '요청에 함께 올린 사진입니다.' : '',
      date: f.dateLabel,
      sourceLabel: f.sourceLabel,
      footer: cut(plan.title, 30) + ' · ' + f.dateLabel,
      meta: { author: f.author, department: f.department }
    };
    report.sourceLabel = f.hasData ? cut(f.sourceLabel, 44)
      : (webHas(f.web) ? '웹 자료 ' + ((f.web.items || []).length) + '건 · 출처 ' + webSourceRows(f.web, 99).length + '곳' : '입력 자료 없음');
    return report;
  }

  /* 표지 한 줄 — 자료에서 확인된 핵심만 쓴다 */
  function coverLine(f, plan) {
    if (f.jd) {
      var jd = f.jd;
      if (jd.mode === 'grade') {
        return '대상 ' + n0(jd.results.filter(Boolean).length) + '명 · ' + jd.ladder[0].label + ' ' + n0(jd.dist[jd.ladder[0].label] || 0) + '명 · ' + jd.elseLabel + ' ' + n0(jd.dist[jd.elseLabel] || 0) + '명';
      }
      return '대상 ' + n0(jd.total) + '명 · ' + jd.threshold + '점 이상 ' + jd.yes + ' ' + n0(jd.pass) + '명(' + pct(jd.pass, jd.total) + ')';
    }
    if (f.pivot && f.pivot.groups.length) {
      var pv = f.pivot;
      var g0 = pv.groups[0];
      return pv.rowCol.header + ' ' + n0(pv.groups.length) + '곳 · ' + pv.fnLabel + ' ' + n0(pv.total) + ' · 1위 ' + cut(g0.key, 12);
    }
    if (f.docSections.length) {
      return cut(f.docSections[0].heading + ' 외 ' + Math.max(0, f.docSections.length - 1) + '개 장 — ' + cut(f.sourceLabel, 30), 90);
    }
    if (webHas(f.web)) {
      return '공개 자료 ' + ((f.web.items || []).length + (f.web.stats || []).length) + '건 · 출처 ' +
        webSourceRows(f.web, 99).length + '곳 · ' + cut(webProviderLine(f.web), 40);
    }
    return '자료 없이 요청만으로 만든 초안 — 수치는 본문 입력 항목으로 남겼습니다';
  }

  function gapBetween(jd) {
    var sorted = jd.ladder.slice().sort(function (a, b) { return a.min - b.min; });
    return sorted.length ? sorted[sorted.length - 1].min - sorted[0].min : 0;
  }
  function topDist(dist) {
    var best = null;
    Object.keys(dist).forEach(function (k) { if (!best || dist[k] > dist[best]) best = k; });
    return best ? best + ' ' + dist[best] + '명' : '—';
  }
  function median(vals) {
    if (!vals || !vals.length) return null;
    var a = vals.slice().sort(function (x, y) { return x - y; });
    var m = Math.floor(a.length / 2);
    return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2;
  }
  function topBin(bins) {
    var b = bins.slice().sort(function (x, y) { return y.count - x.count; })[0];
    return b ? b.label + '점 구간(' + b.count + '명)' : '—';
  }
  function kindLabel(kind) {
    return kind === 'minutes' ? '회의록' : kind === 'draft' ? '기안서' : kind === 'proposal' ? '제안서' : '업무 보고서';
  }

  function closingOf(f, plan, kpis, sections) {
    if (f.jd) {
      var jd = f.jd;
      return {
        kicker: 'NEXT',
        title: jd.fail ? jd.no + ' ' + n0(jd.fail) + '명의 보완 계획을 이번 주 안에 받습니다' : '전원이 기준을 넘었습니다. 다음 평가 주기를 유지합니다',
        lead: '평가자 ' + (f.author || '담당자') + '가 개별 피드백을 2주 안에 마치고, 다음 분기 평가에 같은 기준을 적용합니다.'
      };
    }
    if (f.pivot) {
      var pv = f.pivot;
      return {
        kicker: 'NEXT',
        title: cut(pv.rowCol.header + '별 목표를 정하고 월 단위로 다시 집계합니다', 50),
        lead: '이번 집계에서 상위 3곳이 비중을 키웠습니다. 다음 달에는 하위 3곳의 원인을 같은 표에 붙여 비교합니다.'
      };
    }
    if (f.docSections.length) {
      return {
        kicker: 'SOURCE',
        title: cut(plan.title, 46),
        lead: '원본 ' + cut(f.sourceLabel, 40) + '의 내용만 정리했습니다. 원문에 없는 수치는 넣지 않았습니다.'
      };
    }
    if (webHas(f.web)) {
      return {
        kicker: 'SOURCE',
        title: cut('인용한 출처 ' + webSourceRows(f.web, 99).length + '곳을 원문에서 확인했습니다', 46),
        lead: '문서의 수치와 문장은 ' + cut(webProviderLine(f.web), 40) + '에서 받은 자료에 근거합니다. 원문 주소는 출처 장에 적었습니다.'
      };
    }
    return {
      kicker: 'NEXT',
      title: cut(plan.title + ' — 다음 단계', 46),
      lead: '확정된 수치와 일정을 담당자에게 받아 같은 틀에 채웁니다. 회신 기한은 문서 발송 후 영업일 3일입니다.'
    };
  }

  /* 자료가 없을 때 문서 골격 — 문서 종류별 표준 구성 */
  function defaultStructure(kind, plan) {
    if (kind === 'minutes') {
      return [
        { heading: '회의 개요', note: '일시·장소·참석자', lead: '일시와 장소, 참석자, 안건을 먼저 적습니다. 안건은 한 줄에 하나씩 둡니다.', bullets: ['일시: 2026.__.__ __:__', '장소: __ 회의실', '참석: __명 (주관 __)', '안건: __'] },
        { heading: '논의 사항', note: '안건별 발언과 쟁점', lead: '안건별로 누가 무엇을 말했는지, 어떤 수치가 오갔는지 순서대로 적습니다.', bullets: ['안건 1 — 발언자: 핵심 주장과 근거', '안건 2 — 발언자: 반대 근거와 대안', '미결로 남은 쟁점: __'] },
        { heading: '결정 사항', note: '확정된 내용과 근거', lead: '회의에서 확정된 것만 적습니다. 유보한 안건은 다음 회의로 넘깁니다.', bullets: ['확정: __ (근거 __)', '보류: __ — 재검토 시점 __'] },
        { heading: '후속 조치', note: '담당·기한', lead: '누가 언제까지 무엇을 하는지 적고, 다음 회의에서 확인할 항목을 남깁니다.', bullets: ['__ 담당: __까지 __ 제출', '다음 회의: 2026.__.__'] }
      ];
    }
    if (kind === 'draft') {
      return [
        { heading: '기안 사유', note: '왜 지금 필요한가', lead: '문제와 근거를 먼저 적습니다. 왜 지금 처리해야 하는지 기한과 함께 둡니다.', bullets: ['현황: __', '문제: __ (발생 시점 __)', '기한: __까지 처리 필요'] },
        { heading: '기안 내용', note: '무엇을 어떻게', lead: '무엇을 어떤 범위로, 어떤 방식으로 처리할지 적습니다. 예산·인력·계약 조건이 있으면 표로 붙입니다.', bullets: ['대상: __', '방식: __', '범위: __'] },
        { heading: '예산과 일정', note: '금액·기간', lead: '금액과 집행 시기를 적습니다. 확정 전이면 견적 기준임을 밝힙니다.', bullets: ['소요 예산: __원 (부가세 포함)', '집행 시기: 2026.__.__', '일정: 착수 __ ~ 완료 __'] },
        { heading: '검토 의견', note: '협조 부서 의견', lead: '재무·법무 등 협조 부서의 검토 의견을 받아 적습니다.', bullets: ['재무: __', '법무: __', '총무: __'] }
      ];
    }
    if (kind === 'proposal') {
      return [
        { heading: '제안 배경', note: '고객의 현재 상황', lead: '상대가 지금 겪는 문제를 수치로 적습니다. 우리가 추정한 값과 상대가 준 값을 구분합니다.', bullets: ['현재: __', '문제: __', '목표: __'] },
        { heading: '제안 내용', note: '무엇을 제공하는가', lead: '제공 범위와 방식, 기간을 적습니다. 상대가 확인해야 할 조건은 별도로 표시합니다.', bullets: ['범위: __', '방식: __', '기간: __'] },
        { heading: '기대 효과', note: '비용 대비 효과', lead: '효과는 상대가 동의할 수 있는 근거와 함께 적습니다.', bullets: ['절감: __', '개선: __', '정량 근거: __'] },
        { heading: '일정과 비용', note: '단계·금액', lead: '단계별 일정과 금액을 적습니다. 변경 조건도 함께 둡니다.', bullets: ['1단계 __ ~ __: __원', '2단계 __ ~ __: __원', '변경 조건: __'] }
      ];
    }
    return [
      { heading: '개요', note: '무엇을 다루는 문서인가', lead: '다루는 범위와 기준일, 담당을 먼저 적습니다.', bullets: ['범위: __', '기준일: __', '담당: __'] },
      { heading: '현황', note: '확인된 수치', lead: '확인된 수치만 적고, 추정치는 추정이라고 표시합니다.', bullets: ['지표 1: __ (출처 __)', '지표 2: __ (출처 __)'] },
      { heading: '문제', note: '원인과 영향', lead: '원인과 영향을 나눠 적습니다. 영향은 금액이나 시간으로 환산합니다.', bullets: ['원인: __', '영향: __'] },
      { heading: '대응', note: '무엇을 언제까지', lead: '대응 방안과 담당, 기한을 붙입니다.', bullets: ['방안: __', '담당: __', '기한: __'] },
      { heading: '일정과 확인 항목', note: '다음 점검 시점', lead: '진행 상황을 확인할 시점과 항목을 적습니다.', bullets: ['1차 점검: 2026.__.__', '2차 점검: 2026.__.__'] }
    ];
  }
  ATC.composeDefaultStructure = defaultStructure;

  /* ------------------------------------------------------------ Word 모델 */
  function buildWord(f, plan) {
    var kind = plan.docKind;
    var sections = [];
    var actions = [];
    var lead = '';
    var kpis = [];
    var chart = null;

    if (f.jd) {
      var jd = f.jd;
      var col = jd.col;
      lead = '대상 ' + n0(jd.results.filter(Boolean).length) + '명의 ' + col.header + '을 기준으로 판정했습니다. ' +
        (jd.mode === 'grade'
          ? jd.ladder.map(function (g) { return g.label + ' ' + n0(jd.dist[g.label] || 0) + '명'; }).join(', ') + '입니다.'
          : jd.yes + ' ' + n0(jd.pass) + '명(' + pct(jd.pass, jd.total) + '), ' + jd.no + ' ' + n0(jd.fail) + '명(' + pct(jd.fail, jd.total) + ')입니다.');
      kpis = [
        { label: '대상', value: n0(jd.total), note: col.header },
        { label: jd.mode === 'grade' ? jd.ladder[0].label : jd.yes, value: n0(jd.mode === 'grade' ? (jd.dist[jd.ladder[0].label] || 0) : jd.pass), note: jd.mode === 'grade' ? jd.ladder[0].min + '점 이상' : jd.threshold + '점 이상' },
        { label: '평균', value: n1(col.avg), note: '중앙값 ' + n1(median(col.values)) },
        { label: '최고 / 최저', value: n1(col.max) + ' / ' + n1(col.min), note: '차이 ' + n1(col.max - col.min) }
      ];
      sections.push({
        heading: '판정 개요',
        lead: '원본 ' + cut(f.sourceLabel, 40) + '의 ' + col.header + ' 열을 그대로 두고 판정 결과를 별도 열로 붙였습니다. 점수를 고치면 판정과 집계가 함께 바뀝니다.',
        bullets: [
          '대상 ' + n0(jd.total) + '명, 입력 누락 ' + n0(jd.blank) + '건입니다.',
          '기준: ' + (jd.mode === 'grade' ? '등급 ' + jd.ladder.length + '단계' : col.header + ' ' + jd.threshold + '점 ' + ATC.prompt.OP_TEXT[jd.op]) + '.',
          '평균 ' + n1(col.avg) + '점, 중앙값 ' + n1(median(col.values)) + '점으로 차이 ' + n1(Math.abs(col.avg - median(col.values))) + '점입니다.'
        ]
      });
      sections.push({ heading: '판정 기준과 결과', lead: '구간별 인원과 비중입니다. 합계는 판정이 끝난 인원 기준입니다.', table: judgeTable(f) });
      var stats = statsTable(f.prof);
      if (stats) sections.push({ heading: '열별 통계', lead: '표에 들어 있는 숫자 열의 건수·평균·최소·최대입니다.', table: stats });
      var bins = scoreBins(f.prof);
      if (bins) {
        chart = {
          type: 'col', title: col.header + ' 구간별 인원', catLabel: '구간',
          cats: bins.bins.map(function (b) { return b.label; }),
          series: [{ name: '인원', values: bins.bins.map(function (b) { return b.count; }) }],
          note: '세로축은 인원입니다. 기준선을 사이에 두고 분포가 어디에 몰려 있는지 먼저 봅니다.'
        };
      }
      var top = topRows(f.prof, jd, 'desc', 5);
      if (top) sections.push({ heading: '상위 5명', lead: col.header + '이 높은 순서입니다.', table: top });
      var low = topRows(f.prof, jd, 'asc', 5);
      if (low) sections.push({ heading: '하위 5명', lead: '보완이 필요한 순서입니다. 담당자는 다음 항목의 계획을 적어 제출합니다.', table: low });
      actions = [
        { task: jd.no + ' ' + n0(jd.fail) + '명 보완 계획서 접수', owner: f.author || '평가 담당', due: dueIn(14) },
        { task: '개별 피드백 면담 완료', owner: '각 평가자', due: dueIn(10) },
        { task: '재평가 기준 확정 및 공지', owner: '인사 담당', due: dueIn(7) },
        { task: '다음 평가 주기 동일 기준 적용', owner: '평가 담당', due: '2027.03.31' }
      ];
    } else if (f.pivot) {
      var pv = f.pivot;
      var g0 = pv.groups[0] || { key: '—', sum: 0, count: 0, avg: null };
      lead = pv.rowCol.header + ' 기준 ' + pv.fnLabel + '입니다. ' + g0.key + '이 ' + n0(pv.fn === 'average' ? g0.avg : g0.sum) + '으로 가장 크고, 전체 ' + n0(pv.groups.length) + '개 중 상위 3곳이 ' +
        pct(pv.groups.slice(0, 3).reduce(function (a, g) { return a + (pv.fn === 'average' ? g.avg : g.sum); }, 0), pv.total) + '를 차지합니다.';
      kpis = [
        { label: '집계 단위', value: n0(pv.groups.length), note: pv.rowCol.header },
        { label: pv.fnLabel, value: n0(pv.total), note: pv.valCol ? pv.valCol.header : '건수' },
        { label: '1위', value: g0.key, note: n0(pv.fn === 'average' ? g0.avg : g0.sum) },
        { label: '대상 행', value: n0(f.prof.rowCount), note: f.sourceLabel }
      ];
      sections.push({
        heading: '집계 개요',
        lead: '원본 표를 그대로 두고, ' + pv.rowCol.header + (pv.colCol ? '·' + pv.colCol.header : '') + ' 기준으로 ' + (pv.valCol ? pv.valCol.header + ' ' : '') + pv.fnLabel + '을 계산했습니다.',
        table: {
          cols: ['구분', '내용'],
          rows: [
            ['행', pv.rowCol.header + ' (' + pv.groups.length + '개)'],
            ['열', pv.colCol ? pv.colCol.header : '없음'],
            ['값', (pv.valCol ? pv.valCol.header : '건수') + ' ' + pv.fnLabel],
            ['원본', f.sourceLabel]
          ],
          weights: [1.2, 5.2], aligns: ['l', 'l']
        }
      });
      sections.push({ heading: pv.rowCol.header + '별 집계', lead: '상위 ' + Math.min(9, pv.groups.length) + '곳입니다.', table: groupTable(pv) });
      chart = {
        type: 'bar', title: pv.rowCol.header + '별 ' + pv.fnLabel, catLabel: pv.rowCol.header,
        cats: pv.groups.slice(0, 8).map(function (g) { return cut(g.key, 10); }),
        series: [{ name: pv.fnLabel, values: pv.groups.slice(0, 8).map(function (g) { return pv.fn === 'average' ? g.avg : g.sum; }) }],
        note: '가로축은 ' + pv.rowCol.header + ', 값은 ' + pv.fnLabel + '입니다.'
      };
      sections.push({
        heading: '해석',
        lead: '상위와 하위를 나눠 원인을 확인합니다.',
        bullets: [
          g0.key + ' 한 곳이 전체의 ' + (pv.total ? ((pv.fn === 'average' ? g0.avg : g0.sum) / pv.total * 100).toFixed(1) : '0') + '%입니다.',
          '상위 3곳 합계는 ' + n0(pv.groups.slice(0, 3).reduce(function (a, g) { return a + (pv.fn === 'average' ? g.avg : g.sum); }, 0)) + '입니다.',
          '최하위 ' + ((pv.groups[pv.groups.length - 1] || {}).key || '—') + '은 ' + n0((pv.groups[pv.groups.length - 1] || {}).sum) + '입니다.'
        ]
      });
      actions = [
        { task: pv.rowCol.header + '별 목표 설정', owner: '각 ' + pv.rowCol.header + ' 담당', due: dueIn(7) },
        { task: '하위 3곳 원인 분석 보고', owner: '분석 담당', due: dueIn(14) },
        { task: '다음 달 같은 표로 재집계', owner: '데이터 담당', due: dueIn(30) }
      ];
    } else if (f.docSections.length) {
      var briefs = f.docSections.filter(function (b) { return !/목차|차례/.test(b.heading); });
      lead = cut((briefs[0] && briefs[0].lead) || (briefs[0] && briefs[0].bullets[0]) || plan.title + ' 자료를 정리했습니다.', 220);
      kpis = (f.docNums || []).slice(0, 4).map(function (x) { return { label: cut(x.label, 14), value: x.value, note: f.doc.name || '' }; });
      briefs.slice(0, 9).forEach(function (b) {
        sections.push({
          heading: cut(b.heading, 44),
          lead: b.lead,
          bullets: b.bullets.slice(0, 5),
          table: null
        });
      });
      var bigTable = (f.doc.tables || []).slice().sort(function (a, b) { return (b.rows || []).length - (a.rows || []).length; })[0];
      if (bigTable && bigTable.rows && bigTable.rows.length) {
        sections.push({
          heading: cut(bigTable.name || '원문 표', 44),
          lead: '원본 문서의 표를 그대로 옮겼습니다.',
          table: {
            cols: (bigTable.headers || []).slice(0, 8),
            rows: bigTable.rows.slice(0, 30).map(function (r) { return (r || []).slice(0, 8).map(function (x) { return cut(x, 40); }); }),
            weights: (bigTable.headers || []).slice(0, 8).map(function (h, i) { return i === 0 ? 2.4 : 1.4; }),
            aligns: (bigTable.headers || []).slice(0, 8).map(function (h, i) { return i === 0 ? 'l' : 'l'; })
          }
        });
      }
      actions = [
        { task: '정리 내용 확인 후 원문과 대조', owner: f.author || '담당자', due: dueIn(3) },
        { task: '다음 단계 일정 확정', owner: '담당자', due: dueIn(7) }
      ];
    } else if (webHas(f.web)) {
      var wsec = webSections(f, plan, { capItems: 8, capFig: 8, capSources: 12, max: 6 });
      var firstItem = (f.web.items || [])[0];
      lead = cut((firstItem && firstItem.snippet) || (f.web.figures[0] && f.web.figures[0].label) ||
        (plan.title + ' 관련 공개 자료를 정리했습니다.'), 220);
      kpis = webKpis(f);
      wsec.forEach(function (sec) {
        sections.push({
          heading: sec.heading,
          lead: sec.lead,
          bullets: sec.bullets && sec.bullets.length ? sec.bullets : (sec.lead ? [cut(sec.lead, 140)] : []),
          table: sec.table || null
        });
      });
      actions = [
        { task: '인용한 출처 원문 대조', owner: f.author || '작성자', due: dueIn(2) },
        { task: '빠진 항목 추가 조사', owner: '조사 담당', due: dueIn(5) },
        { task: '팀장 검토 후 확정본 배포', owner: '팀장', due: dueIn(7) }
      ];
    } else {
      var struct = defaultStructure(kind, plan);
      lead = plan.title + ' 문서를 ' + struct.length + '개 장으로 잡았습니다. 확정된 수치는 받은 자료에서만 채우고, 없는 값은 입력 항목으로 두었습니다.';
      kpis = [
        { label: '문서 종류', value: kindLabel(kind), note: plan.title },
        { label: '작성일', value: C.fmtDate(new Date()), note: '' }
      ];
      struct.forEach(function (x) {
        sections.push({ heading: x.heading, lead: x.lead, bullets: x.bullets });
      });
      actions = [
        { task: '본문 항목 채우고 수치·일정 확인', owner: f.author || '작성자', due: dueIn(3) },
        { task: '관련 부서 협조 의견 회수', owner: '협조 부서', due: dueIn(7) },
        { task: '팀장 검토 후 확정본 배포', owner: '팀장', due: dueIn(10) }
      ];
    }

    if (f.hasData && webHas(f.web)) {
      webSections(f, plan, {
        capItems: 8, capFig: 6, capSources: 12, max: 4, academicHeading: '웹에서 찾은 리포트'
      }).forEach(function (sec) {
        sections.push({ heading: sec.heading, lead: sec.lead, bullets: sec.bullets || [], table: sec.table || null });
      });
    }
    if (f.web && f.web.attempted && !webHas(f.web)) {
      sections.push({
        heading: '웹 검색 결과',
        lead: '검색어 ' + (f.web.queries || []).map(function (q) { return q.q; }).join(', ') +
          '로 조회했지만 결과를 받지 못했습니다. ' + (f.hasData ? '본문 수치는 첨부 자료에서만 계산했습니다. ' : '') +
          '네트워크나 공개 API 응답을 확인한 뒤 다시 만들어 주세요.',
        bullets: ['검색 결과가 없을 때는 수치를 만들지 않습니다.']
      });
    }

    sections = applyOutline(sections, plan, f, kind);

    return {
      kind: kind,
      typeLabel: kindLabel(kind),
      title: plan.title,
      subtitle: cut(f.hasData ? f.sourceLabel : '작성 기준일 ' + f.dateLabel, 70),
      lead: lead,
      kpis: kpis,
      sections: sections,
      chart: chart,
      actions: actions.slice(0, 6),
      company: '',
      date: f.dateLabel,
      author: f.author,
      department: f.department,
      meta: {
        author: f.author, department: f.department,
        when: f.hasData && plan.docKind === 'minutes' ? f.dateLabel : '',
        attendees: '',
        basis: f.hasData ? cut(f.sourceLabel, 40) : ''
      },
      sources: (function () {
        var list = (f.files || []).filter(function (x) { return x.ok !== false; }).map(function (x) {
          return x.name + ' (' + x.kind + (x.note ? ' · ' + x.note : '') + ')';
        });
        if (webHas(f.web)) {
          webSourceRows(f.web, 12).forEach(function (src) {
            list.push(src.provider + ' · ' + cut(src.title, 70) + (src.url ? ' — ' + src.url : ''));
          });
        }
        if (!list.length) list.push('입력 자료 없음 — 수치는 문서에 적힌 항목만 사용');
        return list;
      })(),
      images: imgList(f),
      photoNote: f.images.length ? '요청과 함께 올린 사진입니다.' : '',
      showToc: true,
      footer: '이 문서는 문서 자동화가 만든 초안입니다. 외부 발송 전 담당자가 수치와 일정을 확인합니다.'
    };
  }

  function dueIn(days) {
    var d = new Date();
    d.setDate(d.getDate() + days);
    return C.fmtDate(d).slice(2).replace(/-/g, '.');
  }

  ATC.compose = {
    facts: factsOf,
    ppt: buildPpt,
    word: buildWord,
    defaultStructure: defaultStructure,
    kindLabel: kindLabel,
    docBriefs: docBriefs,
    planPivot: planPivot
  };
})(window);
