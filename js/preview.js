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

  /* --------------------------------------------------------------- PPT */
  /* 슬라이드 구성은 pptx.js build() 의 plan 과 같은 순서·같은 장수를 쓴다.
     (미리보기의 쪽 번호와 .pptx 의 쪽 번호가 어긋나지 않게) */
  function deckPlan(report) {
    var plan = [{ type: 'cover' }];
    if (report.toc && report.toc.length) plan.push({ type: 'toc' });
    plan.push({ type: 'summary' });
    (report.sections || []).forEach(function (sec) {
      var hasChart = !!(sec.chart && sec.chart.cats && sec.chart.cats.length);
      if (sec.table && sec.table.rows && sec.table.rows.length) plan.push({ type: 'table', sec: sec });
      if (hasChart) plan.push({ type: 'chart', sec: sec });
      else if (sec.bullets && sec.bullets.length) plan.push({ type: 'bullets', sec: sec });
    });
    if ((report.images || []).length) plan.push({ type: 'photo' });
    if (report.ab) plan.push({ type: 'ab' });
    if (report.roadmap) plan.push({ type: 'roadmap' });
    plan.push({ type: 'closing' });
    return plan;
  }

  function photoDataUrl(img) {
    try {
      if (!img || !img.bytes) return '';
      var b64 = ATC.zip.base64(img.bytes instanceof Uint8Array ? img.bytes : new Uint8Array(img.bytes));
      return 'data:image/' + (img.ext || 'jpeg') + ';base64,' + b64;
    } catch (e) { return ''; }
  }

  function deckHtml(report, pack) {
    var vars = packVars(pack);
    var plan = deckPlan(report);
    var total = plan.length;
    var n = 0;
    var out = ['<div class="deck" style="' + varsStyle(vars) + '">'];

    plan.forEach(function (step) {
      n += 1;
      if (step.type === 'cover') {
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
        return;
      }
      if (step.type === 'toc') {
        out.push(slideBody('Contents', '목차',
          '<div class="s-toc">' + report.toc.slice(0, 10).map(function (t, i) {
            return '<div class="s-toc-item"><b>' + (i + 1 < 10 ? '0' + (i + 1) : (i + 1)) + '</b><span>' + esc(C.truncate(t.title, 34)) +
              (t.note ? '<em>' + esc(C.truncate(t.note, 44)) + '</em>' : '') + '</span></div>';
          }).join('') + '</div>', report.footer, n, total));
        return;
      }
      if (step.type === 'summary') {
        var kpis = (report.kpis || []).slice(0, 4);
        out.push(slideBody('Summary', report.summaryTitle || '핵심 요약',
          '<div class="s-lead" style="max-width:100%;margin-top:1.4cqw">' + esc(C.truncate(report.lead || '', 200)) + '</div>' +
          '<div class="s-kpis" style="grid-template-columns:repeat(' + Math.max(1, kpis.length) + ',1fr)">' + kpis.map(function (k) {
            return '<div class="s-kpi"><em>' + esc(k.label) + '</em><strong>' + esc(k.value) + '</strong><span>' + esc(k.note || '') + '</span></div>';
          }).join('') + '</div>' +
          '<div class="s-points">' + (report.summaryPoints || []).slice(0, 3).map(function (p) {
            return '<div class="s-point"><i></i><span>' + esc(C.truncate(p, 108)) + '</span></div>';
          }).join('') + '</div>', report.footer, n, total));
        return;
      }
      if (step.type === 'table') {
        var sec = step.sec;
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
                  return '<td style="text-align:' + align + '">' + esc(C.truncate(cell, 88)) + '</td>';
                }).join('') + '</tr>';
              }).join('') + '</tbody></table>';
          })(), report.footer, n, total));
        return;
      }
      if (step.type === 'chart') {
        var sec2 = step.sec;
        var vals = (sec2.chart.series && sec2.chart.series[0] && sec2.chart.series[0].values) || [];
        var max = Math.max.apply(null, vals.concat([1]));
        out.push(slideBody('Chart · ' + (sec2.heading || ''), (sec2.chart.title || sec2.takeaway || sec2.heading),
          '<div class="s-chart">' + sec2.chart.cats.slice(0, 10).map(function (c, i) {
            var v = vals[i] || 0;
            return '<div class="s-bar"><b>' + esc(String(v)) + '</b><i style="height:' + Math.max(2, Math.round(v / max * 100)) + '%"></i><em>' + esc(C.truncate(c, 10)) + '</em></div>';
          }).join('') + '</div>' +
          ((sec2.bullets || []).length ? '<div class="s-points">' + sec2.bullets.slice(0, 3).map(function (b) {
            return '<div class="s-point"><i></i><span>' + esc(C.truncate(b, 96)) + '</span></div>';
          }).join('') + '</div>' : ''), report.footer, n, total));
        return;
      }
      if (step.type === 'bullets') {
        var sec3 = step.sec;
        out.push(slideBody('Insight · ' + (sec3.heading || ''), sec3.takeaway || sec3.heading,
          '<div class="s-bullets">' + sec3.bullets.slice(0, 4).map(function (b, i) {
            return '<div class="s-bullet"><b>' + (i + 1) + '</b><span>' + esc(C.truncate(b, 150)) + '</span></div>';
          }).join('') + '</div>', report.footer, n, total));
        return;
      }
      if (step.type === 'photo') {
        out.push(slideBody('Photo', '첨부 사진',
          '<div class="s-photos">' + (report.images || []).slice(0, 4).map(function (img) {
            var src = photoDataUrl(img);
            return src ? '<figure><img src="' + src + '" alt="' + esc(img.caption || img.name || '사진') + '" loading="lazy"><figcaption>' + esc(C.truncate(img.caption || img.name || '사진', 40)) + '</figcaption></figure>' : '';
          }).join('') + '</div>' + (report.photoNote ? '<div class="s-lead">' + esc(report.photoNote) + '</div>' : ''), report.footer, n, total));
        return;
      }
      if (step.type === 'ab' || step.type === 'roadmap') {
        out.push(slideBody('Plan', '실행 계획', '<div class="s-lead">' + esc('표와 차트는 내려받는 파일에서 그대로 확인할 수 있습니다.') + '</div>', report.footer, n, total));
        return;
      }
      var closing = report.closing || { kicker: 'Next', title: report.title, lead: '' };
      out.push('<div class="slide closing">' +
        '<div class="s-eyebrow">' + esc(closing.kicker || 'Next') + '</div>' +
        '<div class="s-title">' + esc(C.truncate(closing.title || '', 60)) + '</div>' +
        '<div class="s-rule"></div>' +
        '<div class="s-lead">' + esc(C.truncate(closing.lead || '', 160)) + '</div>' +
        '<div class="s-foot"><span>' + esc(C.truncate(report.footer || '', 46)) + '</span><span>' + n + ' / ' + total + '</span></div>' +
        '</div>');
    });
    out.push('</div>');
    return { html: out.join(''), count: total };
  }

  /* --------------------------------------------------------------- Word */
  function wordHtml(report) {
    var KIND_LABEL = { report: '업무 보고서', draft: '업무 기안서', proposal: '제안서', minutes: '회의록' };
    var out = [];
    out.push('<div class="doc-page">');
    out.push('<div class="doc-banner"><em>' + esc(KIND_LABEL[report.kind] || report.typeLabel || '업무 보고서') + '</em>' +
      '<h1>' + esc(report.title) + '</h1>' +
      '<p>' + esc(C.truncate(report.subtitle || '', 90)) + '</p></div>');

    var m = report.meta || {};
    var rows = [
      ['문서번호', 'RPT-' + C.fmtDate(new Date()).replace(/-/g, '') + '-01', '작성일', report.date || ''],
      ['작성부서', m.department || '—', '작성자', report.author || '—']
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
    if (report.lead) out.push('<div class="doc-callout">' + esc(C.truncate(report.lead, 320)) + '</div>');
    if (report.kpis && report.kpis.length) {
      out.push('<div class="doc-kpis" style="grid-template-columns:repeat(' + Math.max(1, Math.min(4, report.kpis.length)) + ',1fr)">' + report.kpis.slice(0, 4).map(function (k) {
        return '<div class="doc-kpi"><em>' + esc(k.label) + '</em><strong>' + esc(k.value) + '</strong><span>' + esc(k.note || '') + '</span></div>';
      }).join('') + '</div>');
    }

    var secNo = 1;
    (report.sections || []).forEach(function (sec) {
      var thisNo = secNo++;
      out.push('<div class="doc-sec"><h2><b>' + String(thisNo).padStart(2, '0') + '</b>' + esc(sec.heading) + '</h2>');
      if (sec.lead) out.push('<p class="lead">' + esc(C.truncate(sec.lead, 420)) + '</p>');
      if (sec.bullets && sec.bullets.length) {
        out.push('<ul>' + sec.bullets.slice(0, 6).map(function (b) { return '<li>' + esc(C.truncate(b, 220)) + '</li>'; }).join('') + '</ul>');
      }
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

    out.push('<div class="doc-sign"><div><b>담당</b>（서명）</div><div><b>팀장</b>（서명）</div><div><b>임원</b>（서명）</div></div>');
    out.push('</div>');
    return out.join('');
  }

  /* --------------------------------------------------------------- Excel */
  function cellText(cell, type) {
    if (cell && typeof cell === 'object') {
      var v = cell.v;
      if (v === '' || v === null || v === undefined) return { text: '', num: false };
      if (typeof v === 'number') return { text: fmtCellNum(v, type), num: true };
      return { text: String(v), num: false };
    }
    if (typeof cell === 'number') return { text: fmtCellNum(cell, type), num: true };
    return { text: s(cell), num: false };
  }

  /* 엑셀 셀 표시 — 소수 칸이라도 정수값이면 정수로(47,625,000.0 → 47,625,000) */
  function fmtCellNum(v, type) {
    if (type === 'pct') return (v * 100).toFixed(1) + '%';
    if (type === 'decimal') return Number.isInteger(v) ? C.fmtNum(v, 0) : C.fmtNum(v, 1);
    return C.fmtNum(v, 0);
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
          var text;
          if (v === '' || v === null || v === undefined) text = '—';
          else if (typeof v === 'number') text = Number.isInteger(v) ? C.fmtNum(v, 0) : C.fmtNum(v, 2);
          else text = String(v);
          return { text: text, cls: 'kpiv', num: true };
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
    return '<div class="facts">' + cards.map(function (c) {
      return '<div class="fact-card"><h4>' + esc(c.title) + '</h4><ul>' + c.items.map(function (it) {
        return '<li>' + (String(it).indexOf('<code>') >= 0 ? it : esc(it)) + '</li>';
      }).join('') + '</ul></div>';
    }).join('') + '</div>';
  }

  ATC.preview = { deck: deckHtml, word: wordHtml, excel: excelHtml, facts: factsHtml, packVars: packVars };
})(window);
