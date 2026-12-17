/* ==========================================================================
   문서 자동화 · preview.js
   내려받을 파일과 같은 모델을 화면으로 그린다 (미리보기 = 파일)
   · PPT: 팩 토큰(바탕·강조색·글꼴) 그대로, 16:9 슬라이드
   · Word: A4 페이지 흐름, 표·콜아웃·KPI·차트
   · Excel: 시트 탭 + 셀 표, 수식 결과(캐시) 그대로
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var esc = C.escHtml;

  function s(v) { return String(v === null || v === undefined ? '' : v); }
  function n0(v) { return (v === null || v === undefined || !isFinite(v)) ? '—' : C.fmtNum(v, 0); }
  function n1(v) { return (v === null || v === undefined || !isFinite(v)) ? '—' : C.fmtNum(v, 1); }

  /* --------------------------------------------------------------- 팩 토큰 */
  function packVars(pack) {
    var p = (pack && pack.palette) || {};
    var st = (pack && pack.style) || {};
    var tone = ATC.design && ATC.design.coverTone ? ATC.design.coverTone(pack) : { bg: '#0e1a2c', ink: '#ffffff' };
    var isDark = p.bg && ATC.design && ATC.design.lum && ATC.design.lum(p.bg) < 0.42;
    return {
      '--s-bg': '#' + (p.bg || 'FFFFFF'),
      '--s-ink': '#' + (p.ink || '111827'),
      '--s-soft': '#' + (p.inkSoft || '64748B'),
      '--s-surface': '#' + (p.surface || 'F5F7FB'),
      '--s-border': '#' + (p.border || 'E2E8F0'),
      '--s-accent': '#' + (p.accent || '2F5BD7'),
      '--s-accent2': '#' + (p.accent2 || 'A9812F'),
      '--s-on-accent': '#' + (p.onAccent || 'FFFFFF'),
      '--s-cover': '#' + String(tone.bg || '0E1A2C').replace('#', ''),
      '--s-cover-ink': '#' + String(tone.ink || 'FFFFFF').replace('#', ''),
      '--s-on-cover-accent': '#' + String(tone.accent || p.accent || '2F5BD7').replace('#', ''),
      '--s-cover-style': st.cover || 'ink'
    };
  }

  function varsStyle(vars) {
    return Object.keys(vars).map(function (k) { return k + ':' + vars[k]; }).join(';');
  }

  function slideHead(eyebrow, title) {
    return '<div class="s-eyebrow">' + esc(eyebrow) + '</div>' +
      '<div class="s-title">' + esc(C.truncate(title, 70)) + '</div>';
  }
  function slideFoot(footer, page, total) {
    return '<div class="s-foot"><span>' + esc(C.truncate(footer || '', 46)) + '</span><span>' + page + ' / ' + total + '</span></div>';
  }
  function slideBody(eyebrow, title, inner, footer, page, total, cls) {
    return '<div class="slide' + (cls ? ' ' + cls : '') + '">' + slideHead(eyebrow, title) + inner + slideFoot(footer, page, total) + '</div>';
  }

  /* ==================================================================
     AI 스펙 미리보기 — report.slides(PPT), blocks(Word), gridPrep(Excel)
     ================================================================== */
  function itemOf(b) {
    if (b === null || b === undefined) return { title: '', body: '' };
    if (typeof b === 'string') return { title: '', body: b };
    return { title: s(b.title || b.label || b.name), body: s(b.body || b.text || b.desc || b.description) };
  }
  function bold(text) {
    return esc(text).replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');
  }
  var PALETTE = ['var(--s-accent)', 'var(--s-accent2)', '#64748b', '#94a3b8', '#0f766e', '#b45309'];
  /** 간단한 SVG 차트 — 파일에는 네이티브 차트가 들어가고, 화면에는 같은 데이터로 그린다 */
  function svgChart(ch) {
    var cats = (ch && ch.cats) || [];
    var series = ((ch && ch.series) || []).slice(0, 4);
    if (!cats.length || !series.length) return '';
    var type = String(ch.type || 'col');
    var W = 600, H = 300, padL = 44, padB = 34, padT = 14, padR = 10;
    var all = [];
    series.forEach(function (se) { (se.values || []).forEach(function (v) { if (isFinite(v)) all.push(Number(v)); }); });
    if (type === 'pie' || type === 'doughnut') {
      var vals = (series[0].values || []).map(function (v) { return Math.max(0, Number(v) || 0); });
      var sum = vals.reduce(function (a, b) { return a + b; }, 0) || 1;
      var a0 = -Math.PI / 2, cx = 150, cy = 150, R = 120;
      var parts = vals.map(function (v, i) {
        var a1 = a0 + v / sum * Math.PI * 2;
        var large = a1 - a0 > Math.PI ? 1 : 0;
        var p = 'M' + cx + ',' + cy + ' L' + (cx + R * Math.cos(a0)).toFixed(1) + ',' + (cy + R * Math.sin(a0)).toFixed(1) +
          ' A' + R + ',' + R + ' 0 ' + large + ' 1 ' + (cx + R * Math.cos(a1)).toFixed(1) + ',' + (cy + R * Math.sin(a1)).toFixed(1) + ' Z';
        a0 = a1;
        return '<path d="' + p + '" style="fill:' + PALETTE[i % PALETTE.length] + ';opacity:' + (1 - Math.floor(i / PALETTE.length) * 0.3) + '" stroke="#fff" stroke-width="2"/>';
      }).join('');
      var hole = type === 'doughnut' ? '<circle cx="150" cy="150" r="62" fill="var(--s-bg,#fff)"/>' : '';
      var legend = cats.slice(0, 8).map(function (c, i) {
        return '<g transform="translate(320,' + (40 + i * 28) + ')"><rect width="14" height="14" rx="3" style="fill:' + PALETTE[i % PALETTE.length] + '"/>' +
          '<text x="22" y="12" font-size="15" fill="currentColor">' + esc(C.truncate(c, 14)) + ' · ' + esc(String(vals[i])) + ' (' + Math.round(vals[i] / sum * 100) + '%)</text></g>';
      }).join('');
      return '<svg class="s-svg" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc(ch.title || '차트') + '">' + parts + hole + legend + '</svg>';
    }
    var max = Math.max.apply(null, all.concat([0])), min = Math.min.apply(null, all.concat([0]));
    if (max === min) max = min + 1;
    var plotW = W - padL - padR, plotH = H - padT - padB;
    function y(v) { return padT + plotH - (v - min) / (max - min) * plotH; }
    var grid = '';
    for (var g = 0; g <= 4; g++) {
      var gv = min + (max - min) * g / 4, gy = y(gv);
      grid += '<line x1="' + padL + '" x2="' + (W - padR) + '" y1="' + gy.toFixed(1) + '" y2="' + gy.toFixed(1) + '" stroke="var(--s-border,#e2e8f0)"/>' +
        '<text x="' + (padL - 6) + '" y="' + (gy + 4).toFixed(1) + '" font-size="12" text-anchor="end" fill="var(--s-soft,#64748b)">' + esc(C.fmtNum(gv, Math.abs(max - min) < 10 ? 1 : 0)) + '</text>';
    }
    var step = plotW / cats.length;
    var labels = cats.map(function (c, i) {
      return '<text x="' + (padL + step * (i + 0.5)).toFixed(1) + '" y="' + (H - 12) + '" font-size="12" text-anchor="middle" fill="var(--s-soft,#64748b)">' + esc(C.truncate(c, cats.length > 8 ? 5 : 10)) + '</text>';
    }).join('');
    var marks = '';
    if (type === 'line' || type === 'area') {
      series.forEach(function (se, si) {
        var pts = cats.map(function (_, i) { return (padL + step * (i + 0.5)).toFixed(1) + ',' + y(Number((se.values || [])[i]) || 0).toFixed(1); });
        if (type === 'area') marks += '<polygon points="' + padL + step * 0.5 + ',' + y(Math.max(min, 0)) + ' ' + pts.join(' ') + ' ' + (padL + step * (cats.length - 0.5)) + ',' + y(Math.max(min, 0)) + '" style="fill:' + PALETTE[si] + ';opacity:.18"/>';
        marks += '<polyline points="' + pts.join(' ') + '" fill="none" style="stroke:' + PALETTE[si] + '" stroke-width="3"/>' +
          pts.map(function (p) { var xy = p.split(','); return '<circle cx="' + xy[0] + '" cy="' + xy[1] + '" r="3.5" style="fill:' + PALETTE[si] + '"/>'; }).join('');
      });
    } else {
      var n = series.length, bw = step * 0.72 / n;
      series.forEach(function (se, si) {
        cats.forEach(function (_, i) {
          var v = Number((se.values || [])[i]) || 0;
          var x = padL + step * i + step * 0.14 + si * bw;
          var y0 = y(Math.max(min, 0)), y1 = y(v);
          marks += '<rect x="' + x.toFixed(1) + '" y="' + Math.min(y0, y1).toFixed(1) + '" width="' + Math.max(1, bw - 2).toFixed(1) + '" height="' + Math.abs(y0 - y1).toFixed(1) + '" rx="2" style="fill:' + PALETTE[si] + '"/>';
        });
      });
    }
    var legendL = series.length > 1 ? series.map(function (se, si) {
      return '<g transform="translate(' + (padL + si * 130) + ',2)"><rect width="10" height="10" rx="2" style="fill:' + PALETTE[si] + '"/><text x="15" y="10" font-size="12" fill="var(--s-soft,#64748b)">' + esc(C.truncate(se.name, 12)) + '</text></g>';
    }).join('') : '';
    return '<svg class="s-svg" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc(ch.title || '차트') + '">' + grid + marks + labels + legendL + '</svg>';
  }

  function richSlide(sl, footer, page, total) {
    var L = String(sl.layout || 'bullets').toLowerCase();
    var eyebrow = (sl.kicker || L.toUpperCase()) + (sl.section ? ' · ' + sl.section : '');
    var lead = sl.lead && L !== 'statement' && L !== 'summary' ? '<div class="s-lead r-lead">' + bold(sl.lead) + '</div>' : '';
    var inner = '';
    if (L === 'summary') {
      var k = (sl.kpis || sl.stats || []).slice(0, 4);
      inner = (sl.lead ? '<div class="s-lead r-lead r-strong">' + bold(sl.lead) + '</div>' : '') +
        (k.length ? '<div class="s-kpis" style="grid-template-columns:repeat(' + k.length + ',1fr)">' + k.map(function (x) {
          return '<div class="s-kpi"><em>' + esc(x.label) + '</em><strong>' + esc(x.value) + '</strong><span>' + esc(x.note || '') + '</span></div>';
        }).join('') + '</div>' : '') +
        '<div class="s-points">' + (sl.bullets || sl.points || []).slice(0, 5).map(function (b) {
          var it = itemOf(b);
          return '<div class="s-point"><i></i><span>' + (it.title ? '<b>' + esc(it.title) + '</b> — ' : '') + bold(it.body) + '</span></div>';
        }).join('') + '</div>';
    } else if (L === 'cards' || L === 'grid') {
      var items = (sl.items || sl.cards || sl.bullets || []).slice(0, 6);
      inner = lead + '<div class="r-cards" style="grid-template-columns:repeat(' + (items.length <= 4 ? items.length : 3) + ',1fr)">' + items.map(function (raw, i) {
        var it = itemOf(raw);
        var val = raw && typeof raw === 'object' ? (raw.value || raw.metric || '') : '';
        return '<div class="r-card"><b class="r-no">' + String(i + 1).padStart(2, '0') + '</b>' + (val ? '<strong class="r-val">' + esc(val) + '</strong>' : '') +
          (it.title ? '<h5>' + esc(it.title) + '</h5>' : '') + '<p>' + bold(it.body) + '</p></div>';
      }).join('') + '</div>';
    } else if (L === 'compare' || L === 'versus') {
      var sides = sl.left ? [sl.left, sl.right || {}] : (sl.items || []).slice(0, 2);
      inner = lead + '<div class="r-compare">' + sides.map(function (sd) {
        return '<div class="r-side' + (sd.highlight || sd.recommended ? ' hl' : '') + '"><h5>' + esc(sd.title || sd.name || '') + '</h5><ul>' +
          (sd.bullets || sd.points || []).slice(0, 6).map(function (b) { var it = itemOf(b); return '<li>' + (it.title ? '<b>' + esc(it.title) + '</b> — ' : '') + bold(it.body) + '</li>'; }).join('') + '</ul></div>';
      }).join('') + '</div>' + (sl.verdict ? '<div class="r-verdict">' + bold(sl.verdict) + '</div>' : '');
    } else if (L === 'process' || L === 'steps') {
      var st = (sl.steps || sl.items || sl.bullets || []).slice(0, 6);
      inner = lead + '<div class="r-steps" style="grid-template-columns:repeat(' + st.length + ',1fr)">' + st.map(function (b, i) {
        var it = itemOf(b);
        return '<div class="r-step"><span class="r-chev">STEP ' + (i + 1) + '</span>' + (it.title ? '<h5>' + esc(it.title) + '</h5>' : '') + '<p>' + bold(it.body) + '</p></div>';
      }).join('') + '</div>';
    } else if (L === 'timeline' || L === 'roadmap') {
      var ms = (sl.milestones || sl.items || []).slice(0, 6);
      inner = lead + '<div class="r-timeline" style="grid-template-columns:repeat(' + ms.length + ',1fr)">' + ms.map(function (b) {
        var it = itemOf(b);
        return '<div class="r-ms"><em>' + esc(b.when || b.date || b.period || '') + '</em><i></i>' + (it.title ? '<h5>' + esc(it.title) + '</h5>' : '') + '<p>' + bold(it.body) + '</p></div>';
      }).join('') + '</div>';
    } else if (L === 'stats' || L === 'numbers' || L === 'kpi') {
      var ss = (sl.stats || sl.items || sl.kpis || []).slice(0, 4);
      inner = lead + '<div class="r-stats" style="grid-template-columns:repeat(' + ss.length + ',1fr)">' + ss.map(function (x) {
        return '<div class="r-stat"><strong>' + esc(x.value) + '</strong><h5>' + esc(x.label || '') + '</h5><p>' + bold(x.note || x.body || '') + '</p></div>';
      }).join('') + '</div>';
    } else if (L === 'statement' || L === 'quote') {
      inner = '<div class="r-statement">' + bold(sl.statement || sl.quote || sl.lead || '') + '</div>' +
        (sl.statement || sl.quote ? (sl.lead ? '<div class="s-lead r-lead">' + bold(sl.lead) + '</div>' : '') : '');
    } else if (L === 'table') {
      var tb = sl.table || {};
      var cols = tb.cols || tb.columns || (tb.rows || [])[0] || [];
      var body = tb.cols || tb.columns ? (tb.rows || []) : (tb.rows || []).slice(1);
      var notes = (sl.bullets || []).slice(0, 4);
      inner = lead + '<div class="r-split' + (notes.length ? '' : ' one') + '"><table class="s-tbl"><thead><tr>' + cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') +
        '</tr></thead><tbody>' + body.slice(0, 12).map(function (r) {
          return '<tr>' + r.map(function (cell, ci) {
            var al = tb.aligns && /^r/.test(tb.aligns[ci] || '') ? 'right' : (typeof cell === 'number' ? 'right' : 'left');
            return '<td style="text-align:' + al + '">' + esc(cell) + '</td>';
          }).join('') + '</tr>';
        }).join('') + '</tbody></table>' +
        (notes.length ? '<div class="r-notes"><h5>' + esc(sl.notesTitle || '핵심 포인트') + '</h5>' + notes.map(function (b) { var it = itemOf(b); return '<p>' + (it.title ? '<b>' + esc(it.title) + '</b> — ' : '') + bold(it.body) + '</p>'; }).join('') + '</div>' : '') + '</div>';
    } else if (L === 'chart') {
      var cn = (sl.bullets || []).slice(0, 4);
      inner = lead + '<div class="r-split' + (cn.length ? '' : ' one') + '"><div class="r-chart">' + (sl.chart && sl.chart.title ? '<h6>' + esc(sl.chart.title) + '</h6>' : '') + svgChart(sl.chart) + '</div>' +
        (cn.length ? '<div class="r-notes"><h5>' + esc(sl.notesTitle || '읽는 법') + '</h5>' + cn.map(function (b) { var it = itemOf(b); return '<p>' + (it.title ? '<b>' + esc(it.title) + '</b> — ' : '') + bold(it.body) + '</p>'; }).join('') + '</div>' : '') + '</div>';
    } else if (L === 'sources' || L === 'references') {
      inner = '<ol class="r-sources">' + (sl.sources || []).slice(0, 14).map(function (src) {
        if (typeof src === 'string') return '<li>' + esc(src) + '</li>';
        return '<li><b>' + esc(src.title || src.url) + '</b><span>' + esc([src.publisher, src.date].filter(Boolean).join(' · ')) + '</span>' +
          (src.url ? '<a href="' + esc(src.url) + '" target="_blank" rel="noopener">' + esc(C.truncate(src.url, 60)) + '</a>' : '') + '</li>';
      }).join('') + '</ol>';
    } else {
      var bl = (sl.bullets || sl.items || []).slice(0, 6);
      inner = lead + '<div class="s-bullets r-bullets">' + bl.map(function (b, i) {
        var it = itemOf(b);
        return '<div class="s-bullet"><b>' + (i + 1) + '</b>' + (it.title ? '<strong>' + esc(it.title) + '</strong>' : '') + '<span>' + bold(it.body) + '</span></div>';
      }).join('') + '</div>';
    }
    var src = sl.source || (typeof sl.sources === 'string' ? sl.sources : '');
    var foot = (sl.note || src) ? '<div class="r-source">' + esc([sl.note, src ? '출처: ' + src : ''].filter(Boolean).join('   ')) + '</div>' : '';
    return '<div class="slide rich lay-' + esc(L) + '">' + slideHead(eyebrow, sl.title || '') + '<div class="r-body">' + inner + '</div>' + foot + slideFoot(footer, page, total) + '</div>';
  }

  function richDeckHtml(report, pack) {
    var vars = packVars(pack);
    var plan = ATC.pptx && ATC.pptx._internals && ATC.pptx._internals.planFromSlides ? ATC.pptx._internals.planFromSlides(report) : [];
    var total = plan.length;
    var out = ['<div class="deck" style="' + varsStyle(vars) + '">'];
    plan.forEach(function (p, i) {
      var page = i + 1;
      if (p.type === 'cover') {
        var meta = [];
        if (report.meta && report.meta.author) meta.push('<span><em>작성</em>' + esc(report.meta.author) + '</span>');
        if (report.date) meta.push('<span><em>기준일</em>' + esc(report.date) + '</span>');
        if (report.sourceLabel) meta.push('<span><em>자료</em>' + esc(C.truncate(report.sourceLabel, 26)) + '</span>');
        out.push('<div class="slide cover"><div class="s-eyebrow">' + esc(report.typeLabel || '발표자료') + '</div><div class="s-title">' + esc(report.title) + '</div>' +
          '<div class="s-rule"></div><div class="s-lead">' + esc(C.truncate(report.subtitle || '', 130)) + '</div><div class="s-meta">' + meta.join('') + '</div></div>');
      } else if (p.type === 'toc') {
        out.push(slideBody('Contents', '목차', '<div class="s-toc">' + report.toc.slice(0, 10).map(function (t, j) {
          return '<div class="s-toc-item"><b>' + String(j + 1).padStart(2, '0') + '</b><span>' + esc(C.truncate(t.title, 34)) + (t.note ? '<em>' + esc(C.truncate(t.note, 44)) + '</em>' : '') + '</span></div>';
        }).join('') + '</div>', report.footer, page, total));
      } else if (p.type === 'closing') {
        var cl = report.closing || { kicker: 'Next', title: report.title, lead: '' };
        out.push('<div class="slide closing"><div class="s-eyebrow">' + esc(cl.kicker || 'Next') + '</div><div class="s-title">' + esc(C.truncate(cl.title || '', 60)) + '</div>' +
          '<div class="s-rule"></div><div class="s-lead">' + esc(C.truncate(cl.lead || '', 160)) + '</div>' +
          '<div class="s-foot"><span>' + esc(C.truncate(report.footer || '', 46)) + '</span><span>' + page + ' / ' + total + '</span></div></div>');
      } else if (p.type === 'photo') {
        out.push(slideBody('Photo', '첨부 사진 ' + p.images.length + '장', '<div class="r-photos">' + p.images.slice(0, 3).map(function (im) {
          return (im.dataUrl || im.url) ? '<img alt="' + esc(im.name || '') + '" src="' + esc(im.dataUrl || im.url) + '">' : '<span>' + esc(im.name || '사진') + '</span>';
        }).join('') + '</div>', report.footer, page, total));
      } else {
        out.push(richSlide(p.slide, report.footer, page, total));
      }
    });
    out.push('</div>');
    return { html: out.join(''), count: total };
  }

  /** Word 블록 미리보기 */
  function blockHtml(b) {
    if (b === null || b === undefined) return '';
    if (typeof b === 'string') return '<p>' + bold(b) + '</p>';
    var t = String(b.type || (b.items ? 'bullets' : b.rows ? 'table' : 'p')).toLowerCase();
    if (t === 'p' || t === 'paragraph' || t === 'text') return '<p>' + bold(b.text || '') + '</p>';
    if (t === 'h' || t === 'h3' || t === 'subheading' || t === 'heading') return '<h3>' + esc(b.text || '') + '</h3>';
    if (t === 'bullets' || t === 'list' || t === 'ul' || t === 'numbered' || t === 'ol' || t === 'steps') {
      var tag = /^(numbered|ol|steps)$/.test(t) ? 'ol' : 'ul';
      return '<' + tag + '>' + (b.items || []).map(function (x) { var it = itemOf(x); return '<li>' + (it.title ? '<b>' + esc(it.title) + '</b> — ' : '') + bold(it.body) + '</li>'; }).join('') + '</' + tag + '>';
    }
    if (t === 'table') {
      var cols = b.cols || b.columns || (b.rows || [])[0] || [];
      var body = b.cols || b.columns ? (b.rows || []) : (b.rows || []).slice(1);
      return '<table class="doc-tbl"><thead><tr>' + cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>' +
        body.map(function (r) {
          return '<tr>' + r.map(function (cell, ci) {
            var al = b.aligns && /^r/.test(b.aligns[ci] || '') ? 'right' : (b.aligns && /^c/.test(b.aligns[ci] || '') ? 'center' : 'left');
            return '<td style="text-align:' + al + '">' + esc(cell) + '</td>';
          }).join('') + '</tr>';
        }).join('') + '</tbody></table>' +
        '<div class="doc-cap">' + esc(b.caption || b.title || '') + (b.source ? ' · 출처: ' + esc(b.source) : '') + '</div>';
    }
    if (t === 'callout' || t === 'box' || t === 'tip' || t === 'warning') {
      return '<div class="doc-box tone-' + esc(b.tone || (t === 'warning' ? 'warn' : 'info')) + '">' + (b.title ? '<b>' + esc(b.title) + '</b>' : '') + '<p>' + bold(b.text || '') + '</p>' +
        ((b.items || []).length ? '<ul>' + b.items.map(function (x) { var it = itemOf(x); return '<li>' + bold((it.title ? it.title + ' — ' : '') + it.body) + '</li>'; }).join('') + '</ul>' : '') + '</div>';
    }
    if (t === 'quote') return '<blockquote class="doc-quote">“' + bold(b.text || '') + '”' + (b.by || b.source ? '<cite>— ' + esc(b.by || b.source) + '</cite>' : '') + '</blockquote>';
    if (t === 'kv' || t === 'facts') {
      return '<table class="doc-tbl doc-kv"><tbody>' + (b.rows || b.items || []).map(function (r) {
        var kv = Array.isArray(r) ? r : [r.label || r.key || '', r.value || ''];
        return '<tr><th>' + esc(kv[0]) + '</th><td>' + esc(kv[1]) + '</td></tr>';
      }).join('') + '</tbody></table>';
    }
    if (t === 'chart') {
      return '<div class="doc-svg">' + svgChart({ type: b.chartType || 'col', cats: b.cats, series: b.series, title: b.title }) + '</div><div class="doc-cap">' + esc(b.title || '') + (b.source ? ' · 출처: ' + esc(b.source) : '') + '</div>';
    }
    return '<p>' + bold(b.text || '') + '</p>';
  }

  function gridExcelHtml(book, index) {
    var prep = book.gridPrep;
    var out = ['<div class="sheet-wrap"><div class="sheet-tabs">'];
    prep.sheets.forEach(function (sh, i) {
      out.push('<button type="button" class="sheet-tab" data-sheet="' + i + '" aria-selected="' + (i === index) + '">' + esc(sh.name) + '</button>');
    });
    out.push('</div><div class="sheet-body">' + ATC.xlsxGrid.previewHtml(prep, index) + '</div>');
    var src = prep.sheets[index].src || {};
    var notes = [];
    if ((src.charts || []).length) notes.push('차트 ' + src.charts.length + '개');
    if ((src.conditionalFormats || []).length) notes.push('조건부 서식 ' + src.conditionalFormats.length + '곳');
    if ((src.dataValidations || []).length) notes.push('데이터 유효성 ' + src.dataValidations.length + '곳');
    if ((src.tables || []).length) notes.push('엑셀 표 ' + src.tables.length + '개');
    notes.push('수식 셀에 마우스를 올리면 수식이 보입니다');
    out.push('<div class="sheet-note">' + esc(notes.join(' · ')) + '</div></div>');
    return out.join('');
  }

  /* --------------------------------------------------------------- PPT */
  function deckHtml(report, pack) {
    if (report.slides && report.slides.length) return richDeckHtml(report, pack);
    var vars = packVars(pack);
    var total = 2 + (report.toc && report.toc.length ? 1 : 0) + report.sections.length + 1;
    var n = 0;
    var out = ['<div class="deck" style="' + varsStyle(vars) + '">'];

    n += 1;
    var meta = [];
    if (report.meta && report.meta.author) meta.push('<span><em>작성</em>' + esc(report.meta.author) + '</span>');
    if (report.date) meta.push('<span><em>기준일</em>' + esc(report.date) + '</span>');
    if (report.sourceLabel) meta.push('<span><em>자료</em>' + esc(C.truncate(report.sourceLabel, 26)) + '</span>');
    out.push('<div class="slide cover">' +
      '<div class="s-eyebrow">' + esc(report.typeLabel || '발표자료') + '</div>' +
      '<div class="s-title">' + esc(report.title) + '</div>' +
      '<div class="s-rule"></div>' +
      '<div class="s-lead">' + esc(C.truncate(report.subtitle || '', 130)) + '</div>' +
      '<div class="s-meta">' + meta.join('') + '</div>' +
      '</div>');

    if (report.toc && report.toc.length) {
      n += 1;
      out.push(slideBody('Contents', '목차',
        '<div class="s-toc">' + report.toc.slice(0, 10).map(function (t, i) {
          return '<div class="s-toc-item"><b>' + (i + 1 < 10 ? '0' + (i + 1) : (i + 1)) + '</b><span>' + esc(C.truncate(t.title, 34)) +
            (t.note ? '<em>' + esc(C.truncate(t.note, 44)) + '</em>' : '') + '</span></div>';
        }).join('') + '</div>', report.footer, n, total));
    }

    n += 1;
    var kpis = (report.kpis || []).slice(0, 4);
    out.push(slideBody('Summary', report.summaryTitle || '핵심 요약',
      '<div class="s-lead" style="max-width:100%;margin-top:1.4cqw">' + esc(C.truncate(report.lead || '', 200)) + '</div>' +
      '<div class="s-kpis" style="grid-template-columns:repeat(' + Math.max(1, kpis.length) + ',1fr)">' + kpis.map(function (k) {
        return '<div class="s-kpi"><em>' + esc(k.label) + '</em><strong>' + esc(k.value) + '</strong><span>' + esc(k.note || '') + '</span></div>';
      }).join('') + '</div>' +
      '<div class="s-points">' + (report.summaryPoints || []).slice(0, 3).map(function (p) {
        return '<div class="s-point"><i></i><span>' + esc(C.truncate(p, 108)) + '</span></div>';
      }).join('') + '</div>', report.footer, n, total));

    (report.sections || []).forEach(function (sec) {
      n += 1;
      if (sec.table && sec.table.rows && sec.table.rows.length) {
        out.push(slideBody('Data · ' + (sec.heading || ''), sec.takeaway || sec.heading,
          (sec.lead ? '<div class="s-lead" style="margin-top:1cqw">' + esc(C.truncate(sec.lead, 150)) + '</div>' : '') +
          (function () {
            var w = sec.table.weights;
            var cols = w && w.length
              ? (function () {
                var sum = w.reduce(function (a, b) { return a + b; }, 0) || 1;
                return '<colgroup>' + w.map(function (x) {
                  return '<col style="width:' + ((x / sum) * 100).toFixed(1) + '%">';
                }).join('') + '</colgroup>';
              })()
              : '';
            return '<table class="s-tbl"' + (cols ? ' style="table-layout:fixed"' : '') + '>' + cols +
              '<thead><tr>' + sec.table.cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>' +
              sec.table.rows.slice(0, 9).map(function (r) {
                return '<tr>' + r.map(function (cell, ci) {
                  var align = sec.table.aligns && sec.table.aligns[ci] === 'r' ? 'right' : 'left';
                  return '<td style="text-align:' + align + '">' + esc(cell) + '</td>';
                }).join('') + '</tr>';
              }).join('') + '</tbody></table>';
          })(), report.footer, n, total));
      }
      if (sec.bullets && sec.bullets.length && (!sec.table || !sec.table.rows.length)) {
        out.push(slideBody('Insight · ' + (sec.heading || ''), sec.takeaway || sec.heading,
          '<div class="s-bullets">' + sec.bullets.slice(0, 4).map(function (b, i) {
            return '<div class="s-bullet"><b>' + (i + 1) + '</b><span>' + esc(C.truncate(b, 150)) + '</span></div>';
          }).join('') + '</div>', report.footer, n, total));
      }
      if (sec.chart && sec.chart.cats && sec.chart.cats.length) {
        n += 1;
        var vals = (sec.chart.series && sec.chart.series[0] && sec.chart.series[0].values) || [];
        var max = Math.max.apply(null, vals.concat([1]));
        out.push(slideBody('Chart · ' + (sec.heading || ''), sec.takeaway || sec.heading,
          '<div class="s-chart">' + sec.chart.cats.slice(0, 10).map(function (c, i) {
            var v = vals[i] || 0;
            return '<div class="s-bar"><b>' + esc(String(v)) + '</b><i style="height:' + Math.max(2, Math.round(v / max * 100)) + '%"></i><em>' + esc(C.truncate(c, 10)) + '</em></div>';
          }).join('') + '</div>', report.footer, n, total));
      }
    });

    n += 1;
    var closing = report.closing || { kicker: 'Next', title: report.title, lead: '' };
    out.push('<div class="slide closing">' +
      '<div class="s-eyebrow">' + esc(closing.kicker || 'Next') + '</div>' +
      '<div class="s-title">' + esc(C.truncate(closing.title || '', 60)) + '</div>' +
      '<div class="s-rule"></div>' +
      '<div class="s-lead">' + esc(C.truncate(closing.lead || '', 160)) + '</div>' +
      '<div class="s-foot"><span>' + esc(C.truncate(report.footer || '', 46)) + '</span><span>' + n + ' / ' + total + '</span></div>' +
      '</div>');
    out.push('</div>');
    return { html: out.join(''), count: total };
  }

  /* --------------------------------------------------------------- Word */
  function wordHtml(report) {
    var KIND_LABEL = { report: '업무 보고서', draft: '업무 기안서', proposal: '제안서', minutes: '회의록' };
    var out = [];
    out.push('<div class="doc-page">');
    out.push('<div class="doc-banner"><em>' + esc(report.typeLabel || KIND_LABEL[report.kind] || '업무 보고서') + '</em>' +
      '<h1>' + esc(report.title) + '</h1>' +
      '<p>' + esc(C.truncate(report.subtitle || '', 90)) + '</p></div>');

    var m = report.meta || {};
    var rows = [
      ['문서번호', 'RPT-' + C.fmtDate(new Date()).replace(/-/g, '') + '-01', '작성일', report.date || ''],
      ['작성부서', m.department || '—', '작성자', m.author || report.author || '—']
    ];
    if (report.kind === 'minutes') rows = [
      ['회의명', report.title, '작성일', report.date || ''],
      ['일시', m.when || '—', '참석', m.attendees || '—']
    ];
    out.push('<table class="doc-info">' + rows.map(function (r) {
      return '<tr><td>' + esc(r[0]) + '</td><td>' + esc(r[1]) + '</td><td>' + esc(r[2]) + '</td><td>' + esc(r[3]) + '</td></tr>';
    }).join('') + '</table>');
    out.push('<div class="doc-note">본 문서는 내부 보고용이며, 외부 배포 시 담당자의 승인을 받습니다.</div>');

    if (report.sections && report.sections.length >= 3) {
      out.push('<div class="doc-sec"><h2><b>00</b>목차</h2><table class="doc-tbl"><thead><tr><th>No</th><th>소제목</th><th>다루는 내용</th></tr></thead><tbody>' +
        report.sections.map(function (sec, i) {
          return '<tr><td>' + (i + 1) + '</td><td>' + esc(C.truncate(sec.heading, 40)) + '</td><td>' + esc(C.truncate(sec.takeaway || sec.lead || '', 56)) + '</td></tr>';
        }).join('') + '</tbody></table></div>');
    }
    if (report.lead) out.push('<div class="doc-callout">' + bold(C.truncate(report.lead, 900)) + '</div>');
    if (report.kpis && report.kpis.length) {
      out.push('<div class="doc-kpis" style="grid-template-columns:repeat(' + Math.max(1, Math.min(4, report.kpis.length)) + ',1fr)">' + report.kpis.slice(0, 4).map(function (k) {
        return '<div class="doc-kpi"><em>' + esc(k.label) + '</em><strong>' + esc(k.value) + '</strong><span>' + esc(k.note || '') + '</span></div>';
      }).join('') + '</div>');
    }

    var secNo = 1;
    (report.sections || []).forEach(function (sec) {
      var thisNo = secNo++;
      out.push('<div class="doc-sec"><h2><b>' + String(thisNo).padStart(2, '0') + '</b>' + esc(sec.heading) + '</h2>');
      if (sec.lead) out.push('<p class="lead">' + bold(C.truncate(sec.lead, 1200)) + '</p>');
      (sec.paragraphs || []).forEach(function (pg) { out.push(blockHtml(pg)); });
      if (sec.bullets && sec.bullets.length) {
        out.push('<ul>' + sec.bullets.slice(0, 12).map(function (b) { var it = itemOf(b); return '<li>' + (it.title ? '<b>' + esc(it.title) + '</b> — ' : '') + bold(C.truncate(it.body, 400)) + '</li>'; }).join('') + '</ul>');
      }
      (sec.blocks || []).forEach(function (bl) { out.push(blockHtml(bl)); });
      if (sec.chart && sec.chart.cats && sec.chart.cats.length) out.push(blockHtml(Object.assign({}, sec.chart, { type: 'chart', chartType: sec.chart.type })));
      if (sec.table && sec.table.rows && sec.table.rows.length) {
        out.push('<table class="doc-tbl"><thead><tr>' + sec.table.cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>' +
          sec.table.rows.map(function (r) {
            return '<tr>' + r.map(function (cell, ci) {
              var align = sec.table.aligns && sec.table.aligns[ci] === 'r' ? 'right' : 'left';
              return '<td style="text-align:' + align + '">' + esc(C.truncate(cell, 60)) + '</td>';
            }).join('') + '</tr>';
          }).join('') + '</tbody></table>');
        out.push('<div class="doc-cap">표 ' + thisNo + '. ' + esc(C.truncate(sec.heading, 40)) + '</div>');
      }
      out.push('</div>');
    });

    if (report.chart && report.chart.cats && report.chart.cats.length) {
      var vals = (report.chart.series && report.chart.series[0] && report.chart.series[0].values) || [];
      var max = Math.max.apply(null, vals.concat([1]));
      out.push('<div class="doc-sec"><h2><b>' + String(secNo++).padStart(2, '0') + '</b>' + esc(report.chart.title || '그래프') + '</h2>');
      if (report.chart.note) out.push('<p class="lead">' + esc(report.chart.note) + '</p>');
      out.push('<div class="doc-chart">' + report.chart.cats.map(function (c, i) {
        return '<div class="b"><i style="height:' + Math.max(3, Math.round((vals[i] || 0) / max * 100)) + '%"></i><em>' + esc(C.truncate(c, 8)) + '</em></div>';
      }).join('') + '</div>');
      out.push('</div>');
    }

    if (report.actions && report.actions.length) {
      out.push('<div class="doc-sec"><h2><b>' + String(secNo++).padStart(2, '0') + '</b>실행 항목</h2>');
      out.push('<table class="doc-tbl"><thead><tr><th>No</th><th>할 일</th><th>담당</th><th>기한</th></tr></thead><tbody>' +
        report.actions.map(function (a, i) {
          return '<tr><td>' + (i + 1) + '</td><td>' + esc(C.truncate(a.task, 70)) + '</td><td>' + esc(a.owner || '—') + '</td><td>' + esc(a.due || '—') + '</td></tr>';
        }).join('') + '</tbody></table></div>');
    }

    if (report.approval !== false) out.push('<div class="doc-sign"><div><b>담당</b>（서명）</div><div><b>팀장</b>（서명）</div><div><b>임원</b>（서명）</div></div>');
    if (report.sources && report.sources.length) {
      out.push('<div class="doc-sources"><h4>출처</h4><ol>' + report.sources.map(function (src) {
        if (typeof src === 'string') return '<li>' + esc(src) + '</li>';
        return '<li>' + esc(src.title || src.url) + (src.publisher || src.date ? ' — ' + esc([src.publisher, src.date].filter(Boolean).join(', ')) : '') +
          (src.url ? ' <a href="' + esc(src.url) + '" target="_blank" rel="noopener">' + esc(C.truncate(src.url, 70)) + '</a>' : '') + '</li>';
      }).join('') + '</ol></div>');
    }
    out.push('</div>');
    return out.join('');
  }

  /* --------------------------------------------------------------- Excel */
  function cellText(cell, type) {
    if (cell && typeof cell === 'object') {
      var v = cell.v;
      if (v === '' || v === null || v === undefined) return { text: '', num: false };
      if (typeof v === 'number') return { text: type === 'pct' ? (v * 100).toFixed(1) + '%' : (type === 'decimal' ? C.fmtNum(v, 1) : C.fmtNum(v, 0)), num: true };
      return { text: String(v), num: false };
    }
    if (typeof cell === 'number') return { text: type === 'pct' ? (cell * 100).toFixed(1) + '%' : (type === 'decimal' ? C.fmtNum(cell, 1) : C.fmtNum(cell, 0)), num: true };
    return { text: s(cell), num: false };
  }

  function sheetHtml(book, index) {
    var sheet = book.sheets[index];
    var rows = [];
    var rowNo = 0;
    var maxCols = 1;

    function push(cells, cls) {
      rowNo += 1;
      var padded = cells.slice();
      maxCols = Math.max(maxCols, padded.length);
      rows.push({ no: rowNo, cells: padded, cls: cls });
    }

    (sheet.blocks || []).forEach(function (b) {
      if (b.t === 'space') { for (var i = 0; i < (b.h || 1); i++) push([], 'space'); return; }
      if (b.t === 'title') { push([{ text: b.text, cls: 'title', span: true }]); return; }
      if (b.t === 'sub') { push([{ text: b.text, cls: 'sub', span: true }]); return; }
      if (b.t === 'heading') { push([{ text: b.text, cls: 'heading', span: true }]); return; }
      if (b.t === 'note') { push([{ text: b.text, cls: 'note', span: true }]); return; }
      if (b.t === 'kpi') {
        push((b.items || []).map(function (it) { return { text: it.label, cls: 'kpil' }; }));
        push((b.items || []).map(function (it) {
          var v = it.formula ? it.cached : it.value;
          return { text: (v === '' || v === null || v === undefined) ? '—' : String(v), cls: 'kpiv', num: true };
        }));
        return;
      }
      if (b.t === 'table') {
        if (b.header !== false) push((b.cols || []).map(function (c) { return { text: c.label, cls: 'th' }; }), 'head');
        (b.rows || []).forEach(function (r) {
          push((b.cols || []).map(function (c, ci) {
            var t = cellText(r[ci], c.type);
            return { text: t.text, num: t.num, cls: t.num ? 'num' : '' };
          }));
        });
        if (b.totals && (b.rows || []).length) push([{ text: b.totalLabel || '합계', cls: 'tot' }], 'total');
        if (b.note) push([{ text: b.note, cls: 'note', span: true }]);
        return;
      }
      if (b.t === 'grid') {
        (b.rows || []).forEach(function (r, ri) {
          var isHead = ri < (b.headerRows === undefined ? 1 : b.headerRows);
          push((r || []).map(function (v) {
            var t = cellText(v, (b.types && b.types[ri === 0 ? 0 : 1]) || 'text');
            return { text: t.text, num: !isHead && t.num, cls: isHead ? 'gridh' : '' };
          }), isHead ? 'head' : '');
        });
        return;
      }
    });

    var html = ['<div class="xl-wrap"><table class="xl"><thead><tr><th class="rowhead"></th>'];
    for (var c = 0; c < maxCols; c++) html.push('<th>' + ATC.xlsx.colLetter(c + 1) + '</th>');
    html.push('</tr></thead><tbody>');
    rows.forEach(function (r) {
      if (r.cells.length === 1 && r.cells[0].span) {
        html.push('<tr><td class="rowhead">' + r.no + '</td><td class="' + r.cells[0].cls + '" colspan="' + maxCols + '">' + esc(r.cells[0].text) + '</td></tr>');
        return;
      }
      html.push('<tr><td class="rowhead">' + r.no + '</td>' + r.cells.map(function (cell) {
        if (cell.cls === 'th') return '<th>' + esc(cell.text) + '</th>';
        var cls = cell.cls || (cell.num ? 'num' : '');
        return '<td class="' + cls + '">' + esc(cell.text) + '</td>';
      }).join('') + '</tr>');
    });
    html.push('</tbody></table></div>');
    return html.join('');
  }

  function excelHtml(book, index) {
    if (book.gridPrep) return gridExcelHtml(book, index);
    var out = ['<div class="sheet-wrap"><div class="sheet-tabs">'];
    book.sheets.forEach(function (sh, i) {
      out.push('<button type="button" class="sheet-tab" data-sheet="' + i + '" aria-selected="' + (i === index) + '">' + esc(sh.name) + '</button>');
    });
    out.push('</div><div class="sheet-body">' + sheetHtml(book, index) + '</div>');
    var charts = (book.charts || []).filter(function (ch) { return (ch.sheetIndex || 0) === index; }).length;
    var pivots = (book.pivots || []).filter(function (p) { return (p.sheetIndex || 0) === index; }).length;
    var notes = [];
    if (charts) notes.push('차트 ' + charts + '개(셀 범위와 연결)');
    if (pivots) notes.push('네이티브 피벗 테이블 ' + pivots + '개 — 열면 자동 새로 고침');
    if ((book.sheets[index].dataValidations || []).length) notes.push('드롭다운 ' + book.sheets[index].dataValidations.length + '곳');
    if ((book.sheets[index].conditionalFormats || []).length) notes.push('조건부 서식 ' + book.sheets[index].conditionalFormats.length + '곳');
    out.push('<div class="sheet-note">' + esc(notes.join(' · ') || '수식과 서식은 내려받는 .xlsx 에 그대로 들어갑니다.') + '</div></div>');
    return out.join('');
  }

  /* --------------------------------------------------------------- facts */
  function factsHtml(kind, model, plan) {
    var cards = [];
    if (kind === 'ppt' && model.slides) {
      var lay = {};
      model.slides.forEach(function (x) { lay[x.layout || 'bullets'] = (lay[x.layout || 'bullets'] || 0) + 1; });
      cards.push({ title: '구성', items: ['표지 · ' + (model.toc && model.toc.length ? '목차 · ' : '') + '본문 ' + model.slides.length + '장 · 마무리',
        '레이아웃: ' + Object.keys(lay).map(function (k) { return k + ' ' + lay[k]; }).join(', '),
        '표·차트는 PowerPoint 네이티브 개체 — 데이터 편집 가능'] });
      return wrapCards(cards);
    }
    if (kind === 'word' && model.sections && model.sections.some(function (x) { return x.blocks; })) {
      var nb = { table: 0, chart: 0, callout: 0 };
      model.sections.forEach(function (x) { (x.blocks || []).forEach(function (b) { if (b && nb[b.type] !== undefined) nb[b.type]++; }); });
      cards.push({ title: '구성', items: ['본문 ' + model.sections.length + '개 장 · 표 ' + nb.table + ' · 차트 ' + nb.chart + ' · 강조 상자 ' + nb.callout,
        '출처 ' + (model.sources || []).length + '건 (클릭 가능한 링크)', '제목 스타일 적용 — Word 탐색 창·목차 자동 생성에 쓰입니다'] });
      return wrapCards(cards);
    }
    if (kind === 'excel' && model.gridPrep) {
      var prep = model.gridPrep;
      var fn = prep.functions || {};
      cards.push({ title: '시트', items: prep.sheets.map(function (sh) {
        var src = sh.src || {};
        return sh.name + ((src.charts || []).length ? ' · 차트 ' + src.charts.length : '') + ((src.conditionalFormats || []).length ? ' · 조건부서식' : '');
      }) });
      cards.push({ title: '들어간 수식 ' + prep.formulaCount + '개', items: Object.keys(fn).sort().map(function (f) { return '<code>=' + esc(f) + '()</code> ' + fn[f] + '곳'; })
        .concat([prep.issues.filter(function (x) { return x.level === 'error'; }).length ? '⚠ 계산 오류 ' + prep.issues.filter(function (x) { return x.level === 'error'; }).length + '곳 — 체크리스트 참고' : '모든 수식을 자체 엔진으로 계산해 오류가 없음을 확인했습니다.']) });
      return wrapCards(cards);
    }
    if (kind === 'ppt') {
      cards.push({
        title: '구성',
        items: [
          '표지 · ' + (model.toc && model.toc.length ? '목차 · ' : '') + '요약 · 본문 ' + model.sections.length + '장 · 마무리',
          '슬라이드마다 네이티브 표와 차트(데이터 편집 가능)',
          '디자인 토큰을 그대로 쓴 .pptx — PowerPoint에서 바로 수정'
        ]
      });
      cards.push({ title: '문체', items: ['결론 먼저, 수치와 행동 주체 중심', '상투어(결론적으로·종합하면) 사용 안 함', '문서에 없는 숫자는 넣지 않음'] });
    } else if (kind === 'word') {
      cards.push({
        title: '구성',
        items: [
          '표지 배너 · 문서 정보표 · ' + (model.kind === 'minutes' ? '회의 정보' : '요약 콜아웃'),
          '본문 ' + model.sections.length + '개 장 · 표 ' + model.sections.filter(function (x) { return x.table; }).length + '개' + (model.chart ? ' · 네이티브 차트 1개' : ''),
          '실행 항목 ' + (model.actions || []).length + '건 · 결재란 · 출처'
        ]
      });
      cards.push({ title: '문서 형식', items: [C.escHtml(ATC.compose.kindLabel(model.kind)) + ' 형식으로 골격을 잡았습니다.', 'A4 · 머리글/바닥글 페이지 번호', '편집 가능한 Word 파일(.docx)'] });
    } else if (kind === 'excel') {
      var book = model;
      var formulas = [];
      (book.sheets || []).forEach(function (sh) {
        (sh.blocks || []).forEach(function (b) {
          if (b.t !== 'table') return;
          (b.rows || []).forEach(function (r) {
            r.forEach(function (cell) {
              if (cell && typeof cell === 'object' && cell.f) formulas.push(cell.f);
            });
          });
        });
      });
      var funcs = {};
      formulas.forEach(function (f) {
        (String(f).match(/[A-Z][A-Z0-9.]*(?=\()/g) || []).forEach(function (fn) { funcs[fn] = (funcs[fn] || 0) + 1; });
      });
      cards.push({
        title: '시트',
        items: book.sheets.map(function (sh, i) {
          var ch = (book.charts || []).filter(function (x) { return (x.sheetIndex || 0) === i; }).length;
          var pv = (book.pivots || []).filter(function (x) { return (x.sheetIndex || 0) === i; }).length;
          return sh.name + (pv ? ' · 피벗' : '') + (ch ? ' · 차트 ' + ch : '');
        })
      });
      cards.push({
        title: '들어간 수식 ' + formulas.length + '개',
        items: Object.keys(funcs).sort().map(function (fn) { return '<code>=' + fn + '()</code> ' + funcs[fn] + '곳'; }).concat(['값을 고치면 판정·집계·차트가 다시 계산됩니다.'])
      });
    }
    return wrapCards(cards);
  }
  function wrapCards(cards) {
    return '<div class="facts">' + cards.map(function (c) {
      return '<div class="fact-card"><h4>' + esc(c.title) + '</h4><ul>' + c.items.map(function (it) {
        return '<li>' + (String(it).indexOf('<code>') >= 0 ? it : esc(it)) + '</li>';
      }).join('') + '</ul></div>';
    }).join('') + '</div>';
  }

  ATC.preview = { deck: deckHtml, word: wordHtml, excel: excelHtml, facts: factsHtml, packVars: packVars };
})(typeof window !== 'undefined' ? window : globalThis);
