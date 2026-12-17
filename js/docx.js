/* ==========================================================================
   문서 자동화 · docx.js
   의존성 없는 Word(.docx) 빌더 — OOXML(ISO/IEC 29500) 준수, 편집 가능한 네이티브 표
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var esc = C.escXml;

  var W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';

  var INK = '111827';
  var MUTED = '64748B';
  var LINE = 'E2E8F0';
  var ACCENT = '2F5BD7';
  var ACCENT_SOFT = 'EEF2FE';
  var DARK = '0E1A2C';
  var PAPER = 'FFFFFF';

  /* 6자리 hex 만 허용 — 8자리/3자리/`#` 는 Word 복구 팝업의 원인 */
  function hex(v, fallback) {
    var s = String(v === null || v === undefined ? '' : v).trim().replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{8}$/.test(s)) s = s.slice(2);
    if (/^[0-9A-F]{3}$/.test(s)) s = s.split('').map(function (c) { return c + c; }).join('');
    return /^[0-9A-F]{6}$/.test(s) ? s : (fallback || '000000');
  }

  /* w:jc 는 left/right/center/start/end/both 만 허용한다 — 화면용 l/r/c 를 변환 */
  function jcOf(v) {
    var s = String(v || 'left').toLowerCase();
    if (s === 'l') return 'left';
    if (s === 'r') return 'right';
    if (s === 'c') return 'center';
    if (['left', 'right', 'center', 'start', 'end', 'both', 'distribute'].indexOf(s) >= 0) return s;
    return 'left';
  }

  function run(text, o) {
    o = o || {};
    var rpr = '<w:rPr>' +
      '<w:rFonts w:ascii="' + (o.font || 'Segoe UI') + '" w:hAnsi="' + (o.font || 'Segoe UI') + '" w:eastAsia="맑은 고딕"/>' +
      (o.bold ? '<w:b/><w:bCs/>' : '') +
      (o.color ? '<w:color w:val="' + hex(o.color, INK) + '"/>' : '') +
      (o.spacing ? '<w:spacing w:val="' + o.spacing + '"/>' : '') +
      (o.size ? '<w:sz w:val="' + Math.round(o.size * 2) + '"/><w:szCs w:val="' + Math.round(o.size * 2) + '"/>' : '') +
      (o.italic ? '<w:i/><w:iCs/>' : '') +
      (o.underline ? '<w:u w:val="single"/>' : '') +
      '</w:rPr>';
    return '<w:r>' + rpr + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>';
  }

  function para(text, o) {
    o = o || {};
    var ppr = '<w:pPr>' +
      (o.style ? '<w:pStyle w:val="' + o.style + '"/>' : '') +
      (o.keepNext ? '<w:keepNext/>' : '') +
      (o.border ? '<w:pBdr><w:bottom w:val="single" w:sz="' + (o.borderSz || 6) + '" w:space="2" w:color="' + hex(o.borderColor || LINE) + '"/></w:pBdr>' : '') +
      /* before/after 는 twip(1/20pt) 값 — 호출부가 이미 twip 으로 넘긴다 */
      '<w:spacing w:before="' + (o.before === undefined ? 0 : Math.round(o.before)) + '" w:after="' + (o.after === undefined ? 120 : Math.round(o.after)) + '"' +
      (o.line ? ' w:line="' + Math.round(o.line * 240) + '" w:lineRule="auto"' : '') + '/>' +
      (o.indent ? '<w:ind w:left="' + o.indent + '"/>' : '') +
      (o.align ? '<w:jc w:val="' + jcOf(o.align) + '"/>' : '') +
      '</w:pPr>';
    var inner = '';
    if (Array.isArray(text)) {
      text.forEach(function (piece) {
        inner += typeof piece === 'string' ? run(piece, o) : run(piece.text, Object.assign({}, o, piece));
      });
    } else {
      inner = run(text, o);
    }
    return '<w:p>' + ppr + inner + '</w:p>';
  }

  function bullet(text, o) {
    o = o || {};
    var ppr = '<w:pPr>' +
      '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
      '<w:spacing w:before="0" w:after="' + (o.after === undefined ? 60 : o.after) + '" w:line="288" w:lineRule="auto"/>' +
      '</w:pPr>';
    return '<w:p>' + ppr + run(text, Object.assign({}, o, { size: o.size || 10 })) + '</w:p>';
  }

  function cell(text, opts) {
    var o = opts || {};
    var width = o.width || 2000;
    var shade = o.fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + hex(o.fill) + '"/>' : '';
    var borders = o.borders === false ? '<w:tcBorders>' +
      '<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>' +
      '</w:tcBorders>' : '';
    var paras = Array.isArray(o.paragraphs) ? o.paragraphs.join('') : para(String(text === null || text === undefined ? '' : text), {
      size: o.size || 9.5,
      bold: !!o.bold,
      color: o.color || INK,
      align: o.align || 'left',
      after: o.after === undefined ? 0 : o.after,
      before: 0,
      line: o.line || 1.15
    });
    return '<w:tc><w:tcPr>' +
      '<w:tcW w:w="' + width + '" w:type="dxa"/>' +
      (o.gridSpan ? '<w:gridSpan w:val="' + o.gridSpan + '"/>' : '') +
      borders + shade +
      '<w:tcMar><w:top w:w="' + (o.padT === undefined ? 60 : o.padT) + '" w:type="dxa"/><w:left w:w="' + (o.padL || 100) + '" w:type="dxa"/>' +
      '<w:bottom w:w="' + (o.padB === undefined ? 60 : o.padB) + '" w:type="dxa"/><w:right w:w="' + (o.padR || 100) + '" w:type="dxa"/></w:tcMar>' +
      '<w:vAlign w:val="' + (o.vAlign || 'center') + '"/>' +
      '</w:tcPr>' + paras + '</w:tc>';
  }

  function table(rows, opts) {
    var o = opts || {};
    var total = o.width || 9638;
    var nCols = Math.max.apply(null, rows.map(function (r) { return r.length; }));
    var weights = o.weights && o.weights.length === nCols ? o.weights : new Array(nCols).fill(1);
    var sum = weights.reduce(function (a, b) { return a + b; }, 0);
    var widths = weights.map(function (w) { return Math.round((w / sum) * total); });
    var grid = '<w:tblGrid>' + widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('') + '</w:tblGrid>';
    var borderDef = o.borders === false ? '' :
      '<w:tblBorders>' +
      '<w:top w:val="single" w:sz="4" w:space="0" w:color="' + hex(o.lineColor || LINE) + '"/>' +
      '<w:left w:val="nil"/>' +
      '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="' + hex(o.lineColor || LINE) + '"/>' +
      '<w:right w:val="nil"/>' +
      '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="' + hex(o.lineColor || LINE) + '"/>' +
      '<w:insideV w:val="nil"/>' +
      '</w:tblBorders>';
    var tblPr = '<w:tblPr>' +
      '<w:tblW w:w="' + total + '" w:type="dxa"/>' +
      (o.align ? '<w:jc w:val="' + jcOf(o.align) + '"/>' : '') +
      borderDef +
      '<w:tblLayout w:type="fixed"/>' +
      '<w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>' +
      '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>' +
      '</w:tblPr>';

    var trs = rows.map(function (row, ri) {
      var isHead = ri === 0 && o.header !== false;
      var cells = row.map(function (val, ci) {
        return cell(val, {
          width: widths[ci],
          bold: isHead || (o.boldFirst === true && ci === 0),
          fill: isHead ? (o.headFill || ACCENT_SOFT) : (o.zebra && ri % 2 === 0 ? 'F7F8FA' : null),
          color: isHead ? (o.headColor || '1B3168') : INK,
          size: isHead ? (o.headSize || 9) : (o.size || 9.5),
          align: o.aligns && o.aligns[ci] ? o.aligns[ci] : (isHead ? 'left' : (ci === 0 ? 'left' : 'right')),
          padT: isHead ? 90 : 70,
          padB: isHead ? 90 : 70
        });
      }).join('');
      var trPr = '<w:trPr>' + (isHead && o.repeatHeader !== false ? '<w:tblHeader/>' : '') + '<w:cantSplit/>' + '</w:trPr>';
      return '<w:tr>' + trPr + cells + '</w:tr>';
    }).join('');

    return '<w:tbl>' + tblPr + grid + trs + '</w:tbl>' +
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>';
  }

  /* ---------------------------------------------------------------- parts */
  function pageBreak() {
    return '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>';
  }

  /* 빌드 한 번 동안 쌓이는 차트·번호목록·링크 (rels/numbering 생성에 쓴다) */
  var CHARTS = [], NUM_LISTS = 0, LINKS = [];
  function resetParts() { CHARTS = []; NUM_LISTS = 0; LINKS = []; }
  function addChart(chart) {
    CHARTS.push(chart);
    return chartParagraph('rIdC' + CHARTS.length, CHARTS.length - 1);
  }
  function hyperlink(text, url, o) {
    var safe = String(url || '').trim();
    if (!/^https?:\/\//i.test(safe)) return run(text, o);
    LINKS.push(safe);
    var rid = 'rIdL' + LINKS.length;
    return '<w:hyperlink r:id="' + rid + '" w:history="1">' +
      run(text, Object.assign({}, o || {}, { color: ACCENT, underline: true })) + '</w:hyperlink>';
  }
  function numbered(items, o) {
    NUM_LISTS += 1;
    var numId = 1 + NUM_LISTS;
    return items.map(function (t) {
      return '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="' + numId + '"/></w:numPr>' +
        '<w:spacing w:before="0" w:after="70" w:line="300" w:lineRule="auto"/></w:pPr>' +
        richRuns(t, Object.assign({ size: 10.5, color: '334155' }, o || {})) + '</w:p>';
    }).join('');
  }
  /* '**굵게**' 표기를 굵은 런으로 — AI 글의 강조 표시를 살린다 */
  function richRuns(text, o) {
    var t = String(text === null || text === undefined ? '' : text);
    if (typeof text === 'object' && text) {
      var ti = text.title || text.label || '';
      var bo = text.body || text.text || text.desc || '';
      return (ti ? run(ti + (bo ? ' — ' : ''), Object.assign({}, o, { bold: true, color: INK })) : '') + richRuns(bo, o);
    }
    var parts = t.split(/\*\*([^*]+)\*\*/);
    return parts.map(function (piece, i) {
      if (!piece) return '';
      return run(piece, i % 2 ? Object.assign({}, o, { bold: true, color: INK }) : o);
    }).join('');
  }
  function richPara(text, o) {
    o = o || {};
    var ppr = '<w:pPr>' + (o.style ? '<w:pStyle w:val="' + o.style + '"/>' : '') + (o.keepNext ? '<w:keepNext/>' : '') +
      '<w:spacing w:before="' + Math.round((o.before || 0) * 20) + '" w:after="' + Math.round((o.after === undefined ? 6 : o.after) * 20) + '" w:line="' + Math.round((o.line || 1.5) * 240) + '" w:lineRule="auto"/>' +
      (o.align ? '<w:jc w:val="' + jcOf(o.align) + '"/>' : '') + '</w:pPr>';
    return '<w:p>' + ppr + richRuns(text, o) + '</w:p>';
  }
  function boxTable(inner, fill, barColor) {
    return '<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/>' +
      '<w:tblBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="24" w:space="0" w:color="' + hex(barColor || ACCENT) + '"/>' +
      '<w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>' +
      '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="9638"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9638" w:type="dxa"/>' +
      '<w:shd w:val="clear" w:color="auto" w:fill="' + hex(fill || ACCENT_SOFT) + '"/>' +
      '<w:tcMar><w:top w:w="160" w:type="dxa"/><w:left w:w="240" w:type="dxa"/><w:bottom w:w="160" w:type="dxa"/><w:right w:w="200" w:type="dxa"/></w:tcMar>' +
      '</w:tcPr>' + inner + '</w:tc></w:tr></w:tbl>' +
      '<w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:p>';
  }
  var TONES = { info: ['EEF2FE', ACCENT], good: ['ECFDF3', '16A34A'], warn: ['FFF7E6', 'D97706'], bad: ['FEF2F2', 'DC2626'], note: ['F5F7FB', '64748B'] };
  var TABLE_NO = 0, FIG_NO = 0;
  /** 섹션 안의 블록 하나 — p · h · bullets · numbered · table · callout · quote · chart · kv */
  function blockXml(bl) {
    if (bl === null || bl === undefined) return '';
    if (typeof bl === 'string') return richPara(bl, { size: 10.5, color: '334155', after: 6, line: 1.55 });
    var type = String(bl.type || (bl.items ? 'bullets' : bl.rows ? 'table' : 'p')).toLowerCase();
    if (type === 'p' || type === 'paragraph' || type === 'text') return richPara(bl.text || '', { size: 10.5, color: '334155', after: 6, line: 1.55 });
    if (type === 'h' || type === 'h3' || type === 'subheading' || type === 'heading') {
      return para(bl.text || '', { style: 'Heading2', size: 12, bold: true, color: INK, before: 240, after: 100, keepNext: true });
    }
    if (type === 'bullets' || type === 'list' || type === 'ul') {
      return (bl.items || []).map(function (t) {
        return '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
          '<w:spacing w:before="0" w:after="60" w:line="300" w:lineRule="auto"/></w:pPr>' + richRuns(t, { size: 10.5, color: '334155' }) + '</w:p>';
      }).join('');
    }
    if (type === 'numbered' || type === 'ol' || type === 'steps') return numbered(bl.items || []);
    if (type === 'table') {
      var cols = bl.cols || bl.columns || (bl.rows || [])[0] || [];
      var body = bl.cols || bl.columns ? (bl.rows || []) : (bl.rows || []).slice(1);
      if (!cols.length && !body.length) return '';
      TABLE_NO += 1;
      var out = para('표 ' + TABLE_NO + '. ' + (bl.caption || bl.title || ''), { size: 8.5, bold: true, color: MUTED, before: 160, after: 60, keepNext: true });
      var n = Math.max(cols.length, Math.max.apply(null, body.map(function (r) { return r.length; }).concat([0])));
      out += table([cols].concat(body).map(function (r) { var x = r.slice(); while (x.length < n) x.push(''); return x.map(function (v) { return v === null || v === undefined ? '' : String(v); }); }), {
        width: 9638, size: n >= 6 ? 8.5 : 9.5, headSize: n >= 6 ? 8.5 : 9, weights: bl.weights, aligns: bl.aligns, zebra: true, header: true
      });
      if (bl.note || bl.source) out += para([bl.note, bl.source ? '출처: ' + bl.source : ''].filter(Boolean).join('  ·  '), { size: 8, color: MUTED, after: 120 });
      return out;
    }
    if (type === 'callout' || type === 'box' || type === 'tip' || type === 'warning') {
      var tone = TONES[bl.tone] || (type === 'warning' ? TONES.warn : TONES.info);
      var inner = (bl.title ? para(bl.title, { size: 10, bold: true, color: tone[1], after: 60 }) : '') +
        richPara(bl.text || '', { size: 10, color: '1F2937', after: 0, line: 1.45 }) +
        (bl.items || []).map(function (t) { return richPara('· ' + (typeof t === 'string' ? t : (t.title ? t.title + ' — ' : '') + (t.body || t.text || '')), { size: 9.5, color: '1F2937', after: 0, line: 1.4 }); }).join('');
      return boxTable(inner, tone[0], tone[1]);
    }
    if (type === 'quote') {
      return boxTable(richPara('“' + (bl.text || '') + '”', { size: 11, color: INK, italic: true, after: 2, line: 1.45 }) +
        (bl.by || bl.source ? para('— ' + (bl.by || bl.source), { size: 8.5, color: MUTED, after: 0, align: 'right' }) : ''), 'F8FAFC', '94A3B8');
    }
    if (type === 'kv' || type === 'facts') {
      var kv = (bl.rows || bl.items || []).map(function (r) { return Array.isArray(r) ? r : [r.label || r.key || '', r.value || '']; });
      return table(kv, { width: 9638, header: false, weights: [2.4, 7.2], aligns: ['left', 'left'], size: 9.5, zebra: true, boldFirst: true });
    }
    if (type === 'chart') return chartBlock(Object.assign({}, bl, { type: bl.chartType || bl.kind || 'col' }));
    return richPara(bl.text || '', { size: 10.5, color: '334155' });
  }
  function chartBlock(bl) {
    {
      if (!(bl.cats && bl.cats.length && bl.series && bl.series.length)) return '';
      FIG_NO += 1;
      return addChart(bl) + para('그림 ' + FIG_NO + '. ' + (bl.title || '') + (bl.source ? '  ·  출처: ' + bl.source : ''), { size: 8.5, color: MUTED, after: 160, align: 'center' });
    }
  }

  /* 본문 폭(9638 dxa) 안에 들어가는 사진 — dxa 1 = 635 EMU */
  var MAX_W_EMU = 9638 * 635;

  function imageParagraph(img, rid, index) {
    var ratio = (img.width && img.height) ? img.width / img.height : 1.5;
    var cx = MAX_W_EMU;
    var cy = Math.round(cx / ratio);
    var maxH = Math.round(9.2 * 914400);
    if (cy > maxH) { cy = maxH; cx = Math.round(cy * ratio); }
    var id = 100 + index;
    return '<w:p><w:pPr><w:spacing w:before="120" w:after="60"/><w:jc w:val="center"/></w:pPr>' +
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + id + '" name="사진 ' + (index + 1) + '"/>' +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + esc(img.name || ('사진' + (index + 1))) + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  /* 문서 종류별 골격 — 보고서 · 기안서 · 제안서 · 회의록 */
  var KINDS = {
    report: {
      label: '업무 보고서', summary: 'Executive Summary', summarySub: '핵심 요약',
      infoLabel: '문서 정보', actionLabel: 'Action Items  실행 항목',
      sign: ['담당', '팀장', '임원'], note: '본 문서는 내부 보고용이며, 외부 배포 시 담당자의 승인을 받습니다.'
    },
    draft: {
      label: '업무 기안서', summary: '기안 요지', summarySub: 'DRAFT SUMMARY',
      infoLabel: '기안 정보', actionLabel: '이행 계획',
      sign: ['기안자', '검토자', '승인자'], note: '기안 내용은 승인 후 시행하며, 시행 결과는 별도 보고합니다.'
    },
    proposal: {
      label: '제안서', summary: '제안 요약', summarySub: 'PROPOSAL SUMMARY',
      infoLabel: '제안 개요', actionLabel: '실행 항목',
      sign: ['작성', '검토', '승인'], note: '본 제안서의 내용과 견적은 제시된 조건에서 유효합니다.'
    },
    minutes: {
      label: '회의록', summary: '회의 요지', summarySub: 'MEETING SUMMARY',
      infoLabel: '회의 정보', actionLabel: '결정사항 및 실행 항목',
      sign: ['작성자', '진행자', '확인자'], note: '회의 내용은 참석자 확인 후 확정되며, 이후 수정은 별도 합의로 진행합니다.'
    }
  };

  /* 차트 한 장 — 네이티브 차트 파트(word/charts/chart1.xml)를 가리킨다 */
  function chartParagraph(rid, index) {
    var cx = MAX_W_EMU;
    var cy = Math.round(9638 * 635 * 0.52);
    var id = 300 + (index || 0);
    return '<w:p><w:pPr><w:spacing w:before="160" w:after="80"/><w:jc w:val="center"/></w:pPr>' +
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + id + '" name="차트 ' + ((index || 0) + 1) + '"/>' +
      '<wp:cNvGraphicFramePr/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="' + rid + '"/>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  function documentXml(report) {
    var b = [];
    var date = report.date || C.fmtKoreanDate(new Date());
    var kindKey = report.kind && KINDS[report.kind] ? report.kind : 'report';
    var KIND = KINDS[kindKey];
    var typeLabel = report.typeLabel || KIND.label;
    var meta = report.meta || {};
    var docNo = meta.docNo || (kindKey === 'minutes' ? 'MIN-' : kindKey === 'draft' ? 'DRF-' : kindKey === 'proposal' ? 'PRP-' : 'RPT-') + C.fmtDate(new Date()).replace(/-/g, '') + '-01';

    /* ---------------------------------------------------------- 표지 */
    b.push('<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/>' +
      '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>' +
      '<w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>' +
      '<w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="9638"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>' +
      '<w:tc><w:tcPr><w:tcW w:w="9638" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="' + DARK + '"/>' +
      '<w:tcMar><w:top w:w="900" w:type="dxa"/><w:left w:w="620" w:type="dxa"/><w:bottom w:w="900" w:type="dxa"/><w:right w:w="620" w:type="dxa"/></w:tcMar>' +
      '<w:vAlign w:val="center"/></w:tcPr>' +
      para((report.company ? report.company + '  ·  ' : '') + typeLabel, { size: 8, color: '8FA3BF', bold: true, spacing: 40, after: 260, font: 'Consolas' }) +
      para(report.title || '업무 보고서', { size: 26, color: 'FFFFFF', bold: true, after: 120, line: 1.15 }) +
      para(report.subtitle || '', { size: 10.5, color: 'C3D0E2', after: 0, line: 1.35 }) +
      '</w:tc></w:tr></w:tbl>');

    /* 표지 정보 */
    b.push(para('', { after: 260 }));
    var author = meta.author || report.author || '';
    var coverRows;
    if (kindKey === 'minutes') {
      coverRows = [
        ['문서번호', docNo, '작성일', date],
        ['회의명', report.title || '', '주관', meta.department || report.department || '경영지원'],
        ['일시', meta.when || report.when || '—', '장소', meta.place || '—'],
        ['작성자', author || '—', '참석', meta.attendees || report.attendees || '—']
      ];
    } else if (kindKey === 'draft') {
      coverRows = [
        ['문서번호', docNo, '기안일', date],
        ['기안부서', meta.department || report.department || '경영지원', '기안자', author || '—'],
        ['시행일', meta.due || '미정', '공개여부', meta.distribute || '대내'],
        ['관련근거', meta.basis || '—', '보존기간', meta.retention || '3년']
      ];
    } else if (kindKey === 'proposal') {
      coverRows = [
        ['문서번호', docNo, '작성일', date],
        ['제안대상', meta.to || report.client || '—', '작성', author || '—'],
        ['제안기간', meta.period || '—', '예산', meta.budget || '—'],
        ['버전', meta.version || 'v1.0', '유효기간', meta.validity || '제안일로부터 30일']
      ];
    } else {
      coverRows = [
        ['문서번호', docNo, '작성일', date],
        ['작성부서', meta.department || '경영지원', '작성자', author],
        ['배포', meta.distribute || '내부', '버전', meta.version || 'v1.0']
      ];
    }
    if (report.company) coverRows.unshift(['회사', report.company, '문서 종류', typeLabel]);
    b.push(table(coverRows, {
      width: 9638, header: false, borders: true, size: 9, headSize: 8.5,
      weights: [1.2, 3.1, 1.2, 3.1], aligns: ['left', 'left', 'left', 'left'], zebra: true
    }));
    b.push(para(KIND.note, { size: 7.5, color: MUTED, before: 120, after: 0 }));
    b.push(pageBreak());

    /* ------------------------------------------------------------- 목차 */
    if (report.showToc !== false && (report.sections || []).length >= 3) {
      b.push(para([{ text: '목차', bold: true, color: INK, size: 15 }], { before: 0, after: 60 }));
      b.push(para('CONTENTS', { size: 8, bold: true, color: ACCENT, spacing: 40, after: 100 }));
      var tocRows = (report.sections || []).map(function (sec, i) {
        return [String(i + 1).padStart(2, '0'), sec.heading || '', sec.takeaway || C.truncate(sec.lead || '', 60)];
      });
      b.push(table([['No', '소제목', '다루는 내용']].concat(tocRows), {
        width: 9638, size: 9, weights: [0.7, 3.4, 5.9], aligns: ['center', 'left', 'left'], zebra: true, header: true
      }));
      b.push(pageBreak());
    }

    /* --------------------------------------------------- Executive Summary */
    b.push(para([{ text: KIND.summary, bold: true, color: INK, size: 15 }], { before: 0, after: 60 }));
    b.push(para(KIND.summarySub, { size: 8, bold: true, color: ACCENT, spacing: 40, after: 60 }));
    if (report.lead) {
      b.push('<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/>' +
        '<w:tblBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="24" w:space="0" w:color="' + ACCENT + '"/>' +
        '<w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>' +
        '<w:tblLayout w:type="fixed"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="9638"/></w:tblGrid>' +
        '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9638" w:type="dxa"/>' +
        '<w:shd w:val="clear" w:color="auto" w:fill="' + ACCENT_SOFT + '"/>' +
        '<w:tcMar><w:top w:w="220" w:type="dxa"/><w:left w:w="260" w:type="dxa"/><w:bottom w:w="220" w:type="dxa"/><w:right w:w="220" w:type="dxa"/></w:tcMar>' +
        '<w:vAlign w:val="center"/></w:tcPr>' +
        richPara(report.lead, { size: 10.5, color: '1F2937', after: 0, line: 1.45 }) +
        '</w:tc></w:tr></w:tbl>' +
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>');
    }

    /* KPI 카드 */
    if (report.kpis && report.kpis.length) {
      b.push(para('핵심 지표', { size: 9, bold: true, color: ACCENT, spacing: 40, before: 200, after: 80 }));
      var kpis = report.kpis.slice(0, 4);
      var cells = kpis.map(function (k) {
        return cell('', {
          width: Math.floor(9638 / kpis.length), fill: 'F5F7FB', borders: true, vAlign: 'center', padT: 180, padB: 180,
          paragraphs: [
            para(k.label || '', { size: 8, color: MUTED, after: 50 }),
            para(k.value || '', { size: 16, bold: true, color: INK, after: 30 }),
            para(k.note || '', { size: 7.5, color: MUTED, after: 0 })
          ]
        });
      }).join('');
      b.push('<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/>' +
        '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:left w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>' +
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>' +
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/></w:tblBorders>' +
        '<w:tblLayout w:type="fixed"/></w:tblPr>' +
        '<w:tblGrid>' + kpis.map(function () { return '<w:gridCol w:w="' + Math.floor(9638 / kpis.length) + '"/>'; }).join('') + '</w:tblGrid>' +
        '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + cells + '</w:tr></w:tbl>' +
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>');
    }

    /* ------------------------------------------------------------- 본문 */
    var tableNo = 0;
    (report.sections || []).forEach(function (sec, idx) {
      b.push(para([
        { text: String(idx + 1) + '  ', bold: true, color: ACCENT, size: 14 },
        { text: sec.heading || '', bold: true, color: INK, size: 14 }
      ], { style: 'Heading1', before: 320, after: 100, border: true, borderColor: LINE, keepNext: true }));
      if (sec.lead) b.push(richPara(sec.lead, { size: 10.5, color: '334155', after: 5.5, line: 1.55 }));
      (sec.paragraphs || []).forEach(function (t) { b.push(blockXml(t)); });
      (sec.bullets || []).forEach(function (t) {
        b.push('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
          '<w:spacing w:before="0" w:after="60" w:line="288" w:lineRule="auto"/></w:pPr>' + richRuns(t, { size: 10, color: '334155' }) + '</w:p>');
      });
      (sec.blocks || []).forEach(function (bl) { b.push(blockXml(bl)); });
      if (sec.chart && sec.chart.cats && sec.chart.cats.length) b.push(chartBlock(sec.chart));
      if (sec.table && sec.table.rows && sec.table.rows.length) {
        tableNo += 1; TABLE_NO += 1;
        b.push(para('표 ' + TABLE_NO + '. ' + C.truncate(sec.heading || '', 40), { size: 8, bold: true, color: MUTED, before: 120, after: 60, keepNext: true }));
        b.push(table([sec.table.cols].concat(sec.table.rows), {
          width: 9638, size: sec.table.size || 9,
          weights: sec.table.weights, aligns: sec.table.aligns, zebra: true, header: true
        }));
      }
      if (sec.note) b.push(para(sec.note, { size: 8.5, color: MUTED, after: 100, line: 1.4 }));
    });

    /* ------------------------------------------------------------ 그래프 */
    if (report.chart && report.chart.cats && report.chart.cats.length) {
      b.push(para([{ text: String((report.sections || []).length + 1) + '  ', bold: true, color: ACCENT, size: 14 },
        { text: report.chart.title || '그래프', bold: true, color: INK, size: 14 }],
        { before: 320, after: 100, border: true, borderColor: LINE, keepNext: true }));
      if (report.chart.note) b.push(para(report.chart.note, { size: 10, color: '334155', after: 100, line: 1.45 }));
      b.push(addChart(report.chart));
      b.push(para('차트는 원본 수치와 연결되어 있어, 값을 바꾸면 그래프도 함께 바뀝니다.', { size: 8, color: MUTED, after: 100 }));
    }

    /* ------------------------------------------------------------ 사진 */
    if (report.images && report.images.length) {
      b.push(para([{ text: String((report.sections || []).length + 1) + '  ', bold: true, color: ACCENT, size: 14 },
        { text: '첨부 사진', bold: true, color: INK, size: 14 }],
        { before: 320, after: 100, border: true, borderColor: LINE, keepNext: true }));
      if (report.photoNote) b.push(para(report.photoNote, { size: 10.5, color: '334155', after: 120, line: 1.45 }));
      report.images.slice(0, 6).forEach(function (img, i) {
        b.push(imageParagraph(img, 'rId' + (6 + i), i));
        b.push(para((img.caption || img.name || ('사진 ' + (i + 1))) + '  ·  ' + img.width + '×' + img.height, { size: 8.5, color: MUTED, after: 160, align: 'center' }));
      });
    }

    /* ------------------------------------------------------- Action Items */
    if (report.actions && report.actions.length) {
      b.push(para([{ text: String((report.sections || []).length + 1) + '  ', bold: true, color: ACCENT, size: 14 },
        { text: KIND.actionLabel, bold: true, color: INK, size: 14 }],
        { before: 320, after: 100, border: true, borderColor: LINE, keepNext: true }));
      b.push(table([['No', '할 일', '담당', '기한', '상태']].concat(report.actions.map(function (a, i) {
        return [String(i + 1), a.task, a.owner || '—', a.due || '—', a.status || '대기'];
      })), { width: 9638, weights: [0.6, 5.6, 1.5, 1.5, 1.3], aligns: ['left', 'left', 'left', 'left', 'left'], size: 9 }));
    }

    /* ----------------------------------------------------------- 결재란 */
    if (report.approval !== false) b.push(para('결재', { size: 9, bold: true, color: ACCENT, spacing: 40, before: 320, after: 80, keepNext: true }));
    if (report.approval !== false) b.push(table([
      KIND.sign,
      ['（서명）', '（서명）', '（서명）'],
      ['　', '　', '　']
    ], {
      width: 9638, weights: [1, 1, 1], aligns: ['center', 'center', 'center'], size: 9, headSize: 8.5,
      headFill: 'EEF2FE', headColor: '1B3168'
    }));

    /* ------------------------------------------------------- 출처·고지 */
    if (report.sources && report.sources.length) {
      b.push(para('데이터 출처', { size: 8.5, bold: true, color: MUTED, before: 240, after: 60 }));
      report.sources.forEach(function (s, i) {
        if (s && typeof s === 'object') {
          var label = '[' + (i + 1) + '] ' + (s.title || s.url || '');
          var meta = [s.publisher, s.date].filter(Boolean).join(', ');
          b.push('<w:p><w:pPr><w:spacing w:before="0" w:after="40"/></w:pPr>' +
            run(label + (meta ? ' — ' + meta + '  ' : '  '), { size: 8.5, color: '334155' }) +
            (s.url ? hyperlink(s.url, s.url, { size: 8 }) : '') + '</w:p>');
        } else b.push(para('· ' + s, { size: 8, color: MUTED, after: 20 }));
      });
    }
    b.push(para(report.footer || '이 문서는 문서 자동화 가 작성한 초안이며, 외부 발송 전 담당자의 검토를 거칩니다.', {
      size: 7.5, color: '94A3B8', before: 160, after: 0
    }));

    var sectPr = '<w:sectPr><w:headerReference w:type="default" r:id="rId4"/>' +
      '<w:footerReference w:type="default" r:id="rId5"/>' +
      '<w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>' +
      '<w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>';

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document ' + W_NS + '><w:body>' + b.join('') + sectPr + '</w:body></w:document>';
  }

  function stylesXml() {
    function style(id, name, o) {
      o = o || {};
      return '<w:style w:type="paragraph"' + (o.default ? ' w:default="1"' : '') + ' w:styleId="' + id + '">' +
        '<w:name w:val="' + name + '"/><w:basedOn w:val="Normal"/><w:qFormat/>' +
        '<w:pPr><w:spacing w:before="' + (o.before || 0) + '" w:after="' + (o.after || 120) + '" w:line="' + (o.line || 264) + '" w:lineRule="auto"/>' +
        (o.align ? '<w:jc w:val="' + jcOf(o.align) + '"/>' : '') + (o.outline !== undefined ? '<w:outlineLvl w:val="' + o.outline + '"/>' : '') + '</w:pPr>' +
        '<w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="맑은 고딕"/>' +
        (o.bold ? '<w:b/>' : '') + (o.size ? '<w:sz w:val="' + o.size + '"/>' : '') +
        (o.color ? '<w:color w:val="' + hex(o.color) + '"/>' : '') + '</w:rPr></w:style>';
    }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults><w:rPrDefault><w:rPr>' +
      '<w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="맑은 고딕" w:cs="Segoe UI"/>' +
      '<w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/>' +
      '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      style('Normal', 'Normal', { default: true, size: 20, color: INK }) +
      style('Title', 'Title', { size: 44, bold: true, color: INK, before: 0, after: 120 }) +
      style('Heading1', 'heading 1', { size: 28, bold: true, color: INK, before: 280, after: 120, outline: 0 }) +
      style('Heading2', 'heading 2', { size: 24, bold: true, color: '2C333A', before: 220, after: 100, outline: 1 }) +
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>' +
      '<w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>' +
      '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
      '</w:styles>';
  }

  /* 번호 목록마다 1부터 다시 시작 */
  function numsXml() {
    var out = '';
    for (var i = 1; i <= NUM_LISTS; i++) {
      out += '<w:num w:numId="' + (1 + i) + '"><w:abstractNumId w:val="1"/>' +
        '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>';
    }
    return out;
  }
  function numberingXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/>' +
      '<w:pPr><w:ind w:left="360" w:hanging="200"/></w:pPr>' +
      '<w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="맑은 고딕"/><w:color w:val="' + ACCENT + '"/></w:rPr></w:lvl>' +
      '</w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>' +
      '<w:pPr><w:ind w:left="400" w:hanging="300"/></w:pPr>' +
      '<w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="맑은 고딕"/><w:b/><w:color w:val="' + ACCENT + '"/></w:rPr></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      numsXml() +
      '</w:numbering>';
  }

  function headerXml(report) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:hdr ' + W_NS + '>' +
      para([{ text: '문서 자동화', size: 7.5, color: '98A1AA', bold: true, spacing: 30 },
        { text: '   |   ' + (report.title || ''), size: 7.5, color: '98A1AA' }],
        { after: 0, border: true, borderColor: 'E2E6EA', borderSz: 4 }) +
      '</w:hdr>';
  }

  function footerXml() {
    var pageField = '<w:r><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:eastAsia="맑은 고딕"/><w:sz w:val="15"/><w:color w:val="98A1AA"/></w:rPr>' +
      '<w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:rPr><w:sz w:val="15"/><w:color w:val="98A1AA"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
      '<w:r><w:rPr><w:sz w:val="15"/><w:color w:val="98A1AA"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:ftr ' + W_NS + '><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr>' +
      pageField + '</w:p></w:ftr>';
  }

  function coreXml(report) {
    var now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(report.title || '') + '</dc:title>' +
      '<dc:creator>' + esc((report.meta && report.meta.author) || '문서 자동화') + '</dc:creator>' +
      '<cp:lastModifiedBy>문서 자동화</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  function appXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>문서 자동화</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
      '<Company>ATC AX</Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
      '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>';
  }

  function contentTypes(images, hasChart) {
    var defaults = '';
    var exts = {};
    (images || []).forEach(function (img) { exts[img.ext || 'jpg'] = 1; });
    if (exts.jpg || !Object.keys(exts).length) defaults += '<Default Extension="jpg" ContentType="image/jpeg"/>';
    if (exts.png) defaults += '<Default Extension="png" ContentType="image/png"/>';
    if (exts.gif) defaults += '<Default Extension="gif" ContentType="image/gif"/>';
    if (hasChart) defaults += '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>';
    return contentTypesBody(defaults, hasChart);
  }

  function contentTypesBody(defaults, hasChart) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      (defaults || '') +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' +
      '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
      '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
      CHARTS.map(function (c, i) { return '<Override PartName="/word/charts/chart' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'; }).join('') +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';
  }

  function rootRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '</Relationships>';
  }

  function documentRels(images, hasChart) {
    var imgRels = (images || []).map(function (img, i) {
      return '<Relationship Id="rId' + (6 + i) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image' + (i + 1) + '.' + (img.ext || 'jpg') + '"/>';
    }).join('');
    var chartRel = CHARTS.map(function (c, i) {
      return '<Relationship Id="rIdC' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart' + (i + 1) + '.xml"/>';
    }).join('') + LINKS.map(function (u, i) {
      return '<Relationship Id="rIdL' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + esc(u) + '" TargetMode="External"/>';
    }).join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
      '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
      chartRel +
      imgRels +
      '</Relationships>';
  }

  function build(report) {
    report = report || {};
    resetParts(); TABLE_NO = 0; FIG_NO = 0;
    var images = (report.images || []).slice(0, 6);
    var doc = documentXml(report);           /* 차트·링크·번호목록이 여기서 모인다 */
    var hasChart = CHARTS.length > 0;
    var files = [
      { name: '[Content_Types].xml', data: contentTypes(images, hasChart) },
      { name: '_rels/.rels', data: rootRels() },
      { name: 'word/document.xml', data: doc },
      { name: 'word/_rels/document.xml.rels', data: documentRels(images, hasChart) },
      { name: 'word/styles.xml', data: stylesXml() },
      { name: 'word/numbering.xml', data: numberingXml() },
      { name: 'word/header1.xml', data: headerXml(report) },
      { name: 'word/footer1.xml', data: footerXml() },
      { name: 'docProps/core.xml', data: coreXml(report) },
      { name: 'docProps/app.xml', data: appXml() }
    ];
    images.forEach(function (img, i) {
      files.push({ name: 'word/media/image' + (i + 1) + '.' + (img.ext || 'jpg'), data: img.bytes });
    });
    if (ATC.chartkit) {
      CHARTS.forEach(function (chart, i) {
        var parts = ATC.chartkit.partsOf(chart, i + 1);
        files.push({ name: 'word/charts/chart' + (i + 1) + '.xml', data: parts.chartXml });
        files.push({ name: 'word/charts/_rels/chart' + (i + 1) + '.xml.rels', data: parts.rels });
        files.push({ name: 'word/embeddings/Microsoft_Excel_Worksheet' + (i + 1) + '.xlsx', data: parts.workbook });
      });
    }
    return ATC.zip.zip(files);
  }

  ATC.docx = { build: build, documentXml: documentXml, stylesXml: stylesXml };
})(typeof window !== 'undefined' ? window : globalThis);
