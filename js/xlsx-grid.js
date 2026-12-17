/* ==========================================================================
   문서 자동화 · xlsx-grid.js
   셀 주소로 직접 짜는 시트(그리드 시트) — AI 엔진이 쓰는 엑셀 형식
   · 값·수식을 원하는 칸에 놓고, 범위별 서식·표시 형식·병합·틀 고정·조건부 서식·
     드롭다운·차트·Excel 표·이름 정의까지 지정한다.
   · 모든 수식은 formula.js 로 먼저 계산해 캐시 값을 넣고, 오류(#REF!·#NAME? …)를
     목록으로 돌려준다 → AI 엔진이 고쳐서 다시 만든다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var F = ATC.formula;
  function esc(s) { return ATC.core.escXml(s); }

  /* ----------------------------------------------------------- 서식 사전 */
  var INK = '14181D', MUTED = '6B7480', LINE = 'D9DEE5', SOFT = 'F5F7F9', ACCENT = '2F5BD7', ACCENT_SOFT = 'EBF0FC';
  var PRESET = {
    title: { bold: true, size: 16, color: INK, v: 'center' },
    subtitle: { size: 10, color: MUTED, v: 'center' },
    section: { bold: true, size: 12, color: ACCENT, border: 'bottom', v: 'center' },
    header: { bold: true, color: 'FFFFFF', fill: INK, h: 'center', v: 'center', wrap: true, border: 'all' },
    subheader: { bold: true, color: INK, fill: 'E9EDF3', h: 'center', v: 'center', wrap: true, border: 'all' },
    cell: { border: 'all', v: 'center' },
    text: { v: 'center' },
    total: { bold: true, fill: 'EEF1F5', border: 'all', v: 'center' },
    input: { color: '1F4E9A', fill: 'FFF8E1', border: 'all', v: 'center' },
    note: { size: 9, color: MUTED, wrap: true, v: 'top' },
    kpiLabel: { size: 9, color: MUTED, fill: SOFT, border: 'all', v: 'center' },
    kpiValue: { bold: true, size: 15, color: INK, fill: SOFT, border: 'all', v: 'center' },
    highlight: { bold: true, fill: ACCENT_SOFT, border: 'all', v: 'center' },
    good: { bold: true, color: '1F7A3D', fill: 'E8F5E9', border: 'all', v: 'center' },
    bad: { bold: true, color: 'B42318', fill: 'FDE7E7', border: 'all', v: 'center' },
    warn: { bold: true, color: 'A15C00', fill: 'FFF4E5', border: 'all', v: 'center' },
    link: { color: ACCENT, underline: true }
  };
  var DXF = { good: 0, bad: 1, warn: 2, accent: 3, highlight: 3 };

  /* 엑셀이 허용하는 표시 형식만 남긴다 */
  function safeNumFmt(code) {
    var s = String(code || '').trim();
    if (!s || s.length > 120 || /[<>]/.test(s.replace(/\[[<>=]+[\d.]+\]/g, ''))) return '';
    return s;
  }

  function hex6(c) {
    var s = String(c || '').replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{8}$/.test(s)) s = s.slice(2);
    if (/^[0-9A-F]{3}$/.test(s)) s = s.split('').map(function (x) { return x + x; }).join('');
    return /^[0-9A-F]{6}$/.test(s) ? s : '';
  }

  /* ----------------------------------------------------- 서식 등록부 */
  /* 기본 스타일(xlsx.js 의 30개) 뒤에 그리드 시트가 쓰는 조합을 붙인다 */
  function StyleRegistry(base) {
    this.base = base;            /* { fonts, fills, borders, xfs } 기본 개수 */
    this.fonts = []; this.fills = []; this.borders = []; this.numFmts = []; this.xfs = [];
    this.fontKey = {}; this.fillKey = {}; this.borderKey = {}; this.fmtKey = {}; this.xfKey = {};
  }
  StyleRegistry.prototype.numFmtId = function (code) {
    var builtin = { 'General': 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '@': 49 };
    if (!code) return 0;
    if (code in builtin) return builtin[code];
    if (!(code in this.fmtKey)) { this.fmtKey[code] = 200 + this.numFmts.length; this.numFmts.push({ id: this.fmtKey[code], code: code }); }
    return this.fmtKey[code];
  };
  StyleRegistry.prototype.font = function (d) {
    var key = [d.bold ? 1 : 0, d.italic ? 1 : 0, d.underline ? 1 : 0, d.size || 10, hex6(d.color) || INK].join('|');
    if (!(key in this.fontKey)) {
      this.fontKey[key] = this.base.fonts + this.fonts.length;
      this.fonts.push('<font>' + (d.bold ? '<b/>' : '') + (d.italic ? '<i/>' : '') + (d.underline ? '<u/>' : '') +
        '<sz val="' + (d.size || 10) + '"/><color rgb="FF' + (hex6(d.color) || INK) + '"/><name val="맑은 고딕"/><family val="2"/></font>');
    }
    return this.fontKey[key];
  };
  StyleRegistry.prototype.fill = function (color) {
    var c = hex6(color);
    if (!c) return 0;
    if (!(c in this.fillKey)) {
      this.fillKey[c] = this.base.fills + this.fills.length;
      this.fills.push('<fill><patternFill patternType="solid"><fgColor rgb="FF' + c + '"/><bgColor indexed="64"/></patternFill></fill>');
    }
    return this.fillKey[c];
  };
  StyleRegistry.prototype.border = function (kind) {
    if (!kind || kind === 'none') return 0;
    if (!(kind in this.borderKey)) {
      var line = '<color rgb="FF' + LINE + '"/>';
      var xml;
      if (kind === 'bottom') xml = '<border><left/><right/><top/><bottom style="thin">' + line + '</bottom><diagonal/></border>';
      else if (kind === 'top') xml = '<border><left/><right/><top style="thin">' + line + '</top><bottom/><diagonal/></border>';
      else if (kind === 'thick-bottom') xml = '<border><left/><right/><top/><bottom style="medium"><color rgb="FF' + INK + '"/></bottom><diagonal/></border>';
      else if (kind === 'double-top') xml = '<border><left style="thin">' + line + '</left><right style="thin">' + line + '</right><top style="double"><color rgb="FF' + INK + '"/></top><bottom style="thin">' + line + '</bottom><diagonal/></border>';
      else xml = '<border><left style="thin">' + line + '</left><right style="thin">' + line + '</right><top style="thin">' + line + '</top><bottom style="thin">' + line + '</bottom><diagonal/></border>';
      this.borderKey[kind] = this.base.borders + this.borders.length;
      this.borders.push(xml);
    }
    return this.borderKey[kind];
  };
  StyleRegistry.prototype.xf = function (d) {
    var fmt = this.numFmtId(d.numFmt);
    var font = this.font(d);
    var fill = this.fill(d.fill);
    var border = this.border(d.border);
    var align = [];
    if (d.h) align.push('horizontal="' + d.h + '"');
    align.push('vertical="' + (d.v || 'center') + '"');
    if (d.wrap) align.push('wrapText="1"');
    if (d.indent) align.push('indent="' + Math.min(10, Math.max(0, Math.floor(d.indent))) + '"');
    var key = [fmt, font, fill, border, align.join(' ')].join('#');
    if (!(key in this.xfKey)) {
      this.xfKey[key] = this.base.xfs + this.xfs.length;
      this.xfs.push('<xf numFmtId="' + fmt + '" fontId="' + font + '" fillId="' + fill + '" borderId="' + border + '" xfId="0"' +
        (fmt ? ' applyNumberFormat="1"' : '') + ' applyFont="1"' + (fill ? ' applyFill="1"' : '') + (border ? ' applyBorder="1"' : '') +
        ' applyAlignment="1"><alignment ' + align.join(' ') + '/></xf>');
    }
    return this.xfKey[key];
  };

  /* ------------------------------------------------------------ 값 정리 */
  function normValue(v) {
    if (v === null || v === undefined) return { v: null };
    if (typeof v === 'number') return isFinite(v) ? { v: v } : { v: null };
    if (typeof v === 'boolean') return { v: v };
    if (typeof v === 'object') {
      if (v.f || v.formula) return { f: String(v.f || v.formula).replace(/^=/, '') };
      if ('v' in v) return normValue(v.v);
      return { v: null };
    }
    var s = String(v);
    if (/^=./.test(s)) return { f: s.slice(1) };
    if (/^'/.test(s)) return { v: s.slice(1) };      /* 글자로 남기기 */
    var t = s.trim();
    if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) return { v: Number(t.replace(/,/g, '')), autoFmt: /\./.test(t) ? '#,##0.00' : '#,##0' };
    if (/^-?\d+(\.\d+)?%$/.test(t)) return { v: Number(t.slice(0, -1)) / 100, autoFmt: /\./.test(t) ? '0.0%' : '0%' };
    var dm = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
    if (dm) return { v: F.ymdToSerial(Number(dm[1]), Number(dm[2]), Number(dm[3])), autoFmt: 'yyyy-mm-dd' };
    if (/^-?\d+(\.\d+)?$/.test(t) && !/^0\d/.test(t) && t.length < 16) return { v: Number(t) };
    return { v: s };
  }

  function forEachCell(range, fn) {
    var r = F.parseRange(range);
    if (!r) return false;
    var count = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);
    if (count > 200000) return false;
    for (var i = r.r1; i <= r.r2; i++) for (var j = r.c1; j <= r.c2; j++) fn(i, j);
    return true;
  }

  function sheetNameOk(name) {
    return String(name || '').replace(/[\\\/\?\*\[\]:]/g, ' ').trim().slice(0, 31) || 'Sheet';
  }

  /* ------------------------------------------------------- 준비(계산) */
  /* spec: { title, sheets:[{ name, cells:{A1:…}, ranges:[{at, rows}], styles:[…], … }], names:[{name, ref}] } */
  function prepare(spec) {
    var issues = [];
    var used = {};
    var sheets = (spec.sheets || []).map(function (sh, idx) {
      var name = sheetNameOk(sh.name || ('Sheet' + (idx + 1)));
      var base = name, k = 2;
      while (used[name.toUpperCase()]) { name = (base.slice(0, 27) + ' ' + k++); }
      used[name.toUpperCase()] = 1;
      if (name !== sh.name && sh.name) issues.push({ level: 'warn', sheet: name, message: '시트 이름 "' + sh.name + '"을 "' + name + '"(으)로 바꿨습니다(31자·특수문자 제한).' });
      var cells = {};
      var autoFmt = {};
      function put(addr, raw) {
        var p = F.parseA1(addr);
        if (!p) { issues.push({ level: 'error', sheet: name, cell: addr, message: '셀 주소가 잘못되었습니다: ' + addr }); return; }
        var nv = normValue(raw);
        var key = F.a1(p.r, p.c);
        if (nv.f !== undefined) cells[key] = { f: nv.f };
        else if (nv.v !== null && nv.v !== '') cells[key] = { v: nv.v };
        else delete cells[key];
        if (nv.autoFmt) autoFmt[key] = nv.autoFmt;
      }
      (sh.ranges || sh.blocks || []).forEach(function (blk) {
        var start = F.parseA1(blk.at || blk.start || 'A1');
        if (!start) { issues.push({ level: 'error', sheet: name, message: '범위 시작 주소가 잘못되었습니다: ' + blk.at }); return; }
        (blk.rows || []).forEach(function (row, i) {
          (row || []).forEach(function (val, j) {
            if (val === null || val === undefined || val === '') return;
            put(F.a1(start.r + i, start.c + j), val);
          });
        });
      });
      Object.keys(sh.cells || {}).forEach(function (addr) { put(addr, sh.cells[addr]); });
      return { src: sh, name: name, cells: cells, autoFmt: autoFmt };
    });

    var book = new F.Book(sheets.map(function (s) { return { name: s.name, cells: s.cells }; }));
    book.names = {};
    (spec.names || []).forEach(function (n) {
      if (n && n.name && n.ref && /^[A-Za-z_\u3131-\uD79D][A-Za-z0-9_.\u3131-\uD79D]*$/.test(n.name)) book.names[n.name.toUpperCase()] = String(n.ref).replace(/^=/, '');
    });
    book.recalc();

    /* 수식 점검 — 결과 오류·문법 오류·모르는 함수 */
    var formulaCount = 0, fnUse = {}, unsupported = {};
    sheets.forEach(function (s) {
      var data = book.sheet(s.name);
      Object.keys(data.cells).forEach(function (k) {
        var cell = data.cells[k];
        if (cell.f === undefined) return;
        formulaCount++;
        var rc = k.split(',').map(Number);
        var addr = F.a1(rc[0], rc[1]);
        var chk = F.check(cell.f);
        (chk.functions || []).forEach(function (fn) { fnUse[fn] = (fnUse[fn] || 0) + 1; });
        if (chk.error) { issues.push({ level: 'error', sheet: s.name, cell: addr, formula: '=' + cell.f, message: '수식 문법 오류: ' + chk.error }); return; }
        if (chk.unknown && chk.unknown.length) { issues.push({ level: 'error', sheet: s.name, cell: addr, formula: '=' + cell.f, message: '엑셀에 없는 함수: ' + chk.unknown.join(', ') }); return; }
        (cell.unsupported || []).forEach(function (u) { unsupported[u] = 1; });
        var res = book.result(s.name, addr);
        if (F.isErr(res)) {
          var msg = { '#REF!': '참조가 잘못되었습니다(없는 시트·범위)', '#NAME?': '이름을 알 수 없습니다', '#DIV/0!': '0으로 나눕니다', '#VALUE!': '값 형식이 맞지 않습니다', '#N/A': '찾는 값이 없습니다', '#SPILL!': '결과가 퍼질 자리에 다른 값이 있습니다', '#CALC!': '순환 참조이거나 빈 결과입니다', '#NUM!': '숫자 계산 범위를 벗어났습니다' }[res.err] || '';
          issues.push({ level: res.err === '#N/A' ? 'warn' : 'error', sheet: s.name, cell: addr, formula: '=' + cell.f, result: res.err, message: res.err + ' ' + msg });
        }
      });
    });
    return { spec: spec, book: book, sheets: sheets, issues: issues, formulaCount: formulaCount, functions: fnUse, unsupported: Object.keys(unsupported) };
  }

  /* -------------------------------------------------- 셀 서식 계산 */
  function cellStyles(prep, s) {
    var map = {};        /* addr → style desc */
    function merge(addr, d) { map[addr] = Object.assign({}, map[addr] || {}, d); }
    (s.src.styles || []).forEach(function (st) {
      if (!st || !st.range) return;
      var d = {};
      if (st.style && PRESET[st.style]) Object.assign(d, PRESET[st.style]);
      ['bold', 'italic', 'underline', 'wrap', 'indent'].forEach(function (k) { if (st[k] !== undefined) d[k] = st[k]; });
      if (st.size) d.size = Math.max(7, Math.min(36, Number(st.size) || 10));
      if (st.color) d.color = st.color;
      if (st.fill) d.fill = st.fill;
      if (st.border) d.border = st.border;
      if (st.align) d.h = { left: 'left', center: 'center', right: 'right' }[st.align] || undefined;
      if (st.valign) d.v = { top: 'top', center: 'center', bottom: 'bottom' }[st.valign] || 'center';
      var fmt = safeNumFmt(st.numFmt || st.format);
      if (fmt) d.numFmt = fmt;
      forEachCell(st.range, function (r, c) { merge(F.a1(r, c), d); });
    });
    return map;
  }

  /* 값이 숫자면 기본 표시 형식을 고른다 — 큰 수는 천 단위 쉼표 */
  function defaultFmt(v) {
    if (typeof v !== 'number') return '';
    if (Number.isInteger(v)) return Math.abs(v) >= 1000 ? '#,##0' : '';
    return Math.abs(v) >= 1000 ? '#,##0.00' : '0.00';
  }

  function displayText(v, fmt) {
    if (v === null || v === undefined) return '';
    if (F.isErr(v)) return v.err;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number' && fmt) {
      try { return F.formatValue(v, fmt); } catch (e) { return F.display(v); }
    }
    return F.display(v);
  }

  function textWidth(t) {
    var n = 0;
    for (var i = 0; i < t.length; i++) n += t.charCodeAt(i) > 0x2E80 ? 2 : 1;
    return n;
  }

  /* ------------------------------------------------------- 시트 XML */
  function sheetXml(prep, sIndex, reg, opts) {
    opts = opts || {};
    var s = prep.sheets[sIndex];
    var src = s.src;
    var book = prep.book;
    var data = book.sheet(s.name);
    var styles = cellStyles(prep, s);
    var key = s.name.toUpperCase();

    /* 값이 있는 모든 칸(스필 포함)과 서식만 있는 칸을 모은다 */
    var all = {};
    Object.keys(data.cells).forEach(function (k) { all[k] = 1; });
    Object.keys(book.spills).forEach(function (id) { if (id.indexOf(key + '|') === 0) all[id.slice(key.length + 1)] = 1; });
    Object.keys(styles).forEach(function (addr) { var p = F.parseA1(addr); all[p.r + ',' + p.c] = 1; });
    var keys = Object.keys(all).map(function (k) { var rc = k.split(',').map(Number); return { r: rc[0], c: rc[1] }; });
    keys.sort(function (a, b) { return a.r - b.r || a.c - b.c; });

    var maxR = 0, maxC = 0;
    var widths = {};
    var merges = (src.merges || []).filter(function (m) { return F.parseRange(m); });
    var mergedAway = {};
    merges.forEach(function (m) {
      var r = F.parseRange(m);
      for (var i = r.r1; i <= r.r2; i++) for (var j = r.c1; j <= r.c2; j++) if (i !== r.r1 || j !== r.c1) mergedAway[i + ',' + j] = 1;
    });

    /* 병합 셀의 시작점은 너비 계산에서 뺀다 */
    var mergeHead = {};
    merges.forEach(function (m) { var r = F.parseRange(m); if (r.c2 > r.c1) mergeHead[r.r1 + ',' + r.c1] = 1; });
    /* 행마다 채워진 셀 — 제목·메모처럼 혼자 있는 글자는 오른쪽 빈칸으로 넘쳐 보이므로 열 너비를 키우지 않는다 */
    var filled = {};
    keys.forEach(function (p) {
      var c0 = data.cells[p.r + ',' + p.c];
      if (c0 || book.spills[key + '|' + p.r + ',' + p.c]) filled[p.r + ',' + p.c] = 1;
    });
    function overflowText(p, cell, value) {
      if (!cell || cell.f !== undefined || typeof value !== 'string') return false;
      return !filled[p.r + ',' + (p.c + 1)] && textWidth(value) > 14;
    }

    var rows = {};
    var dynamicUsed = false;
    keys.forEach(function (p) {
      var addr = F.a1(p.r, p.c);
      var k = p.r + ',' + p.c;
      var cell = data.cells[k];
      var spill = book.spills[key + '|' + k];
      var value = cell ? (cell.f !== undefined ? book.result(s.name, addr) : cell.v) : (spill ? spill.value : null);
      var desc = Object.assign({}, styles[addr] || {});
      if (!desc.numFmt) desc.numFmt = s.autoFmt[addr] || defaultFmt(value);
      if (desc.h === undefined && typeof value === 'number') desc.h = 'right';
      var st = reg.xf(desc);
      maxR = Math.max(maxR, p.r); maxC = Math.max(maxC, p.c);
      var shown = displayText(value, desc.numFmt);
      if (!mergedAway[k] && !mergeHead[k] && !desc.wrap && !overflowText(p, cell, value) && !(styles[addr] && (styles[addr].size || 10) >= 14 && !cell)) {
        var w = textWidth(shown) * ((desc.size || 10) / 10) + 2;
        if (!(cell && cell.f === undefined && typeof value === 'string' && value.length > 40 && (desc.size || 10) >= 14)) widths[p.c] = Math.max(widths[p.c] || 0, w);
      }
      var xml;
      var r = ' r="' + addr + '" s="' + st + '"';
      if (cell && cell.f !== undefined) {
        var fileF;
        try { fileF = F.toFile(cell.f); } catch (e) { fileF = cell.f; }
        var raw = book.memo[key + '|' + k];
        var anchor = book.anchors[key + '|' + k];
        var isArray = !!anchor || cell.lifted || (function () { try { return F.usesDynamic(F.parse(cell.f)); } catch (e) { return false; } })();
        var vxml = cachedXml(value);
        if (cell.unsupported && cell.unsupported.length) vxml = { t: '', v: '' };
        if (isArray && !cell.spillBlocked) {
          dynamicUsed = true;
          var refText = anchor ? addr + ':' + F.a1(p.r + anchor.h - 1, p.c + anchor.w - 1) : addr;
          xml = '<c' + r + ' cm="1"' + vxml.t + '><f t="array" ref="' + refText + '">' + esc(fileF) + '</f>' + vxml.v + '</c>';
        } else {
          xml = '<c' + r + vxml.t + '><f>' + esc(fileF) + '</f>' + vxml.v + '</c>';
        }
        void raw;
      } else if (spill || (cell && cell.f === undefined)) {
        var cx = cachedXml(value, true);
        xml = '<c' + r + cx.t + '>' + cx.v + '</c>';
      } else {
        xml = '<c' + r + '/>';
      }
      (rows[p.r] = rows[p.r] || []).push(xml);
    });

    var rowHeights = src.rowHeights || {};
    var rowNums = Object.keys(rows).map(Number).sort(function (a, b) { return a - b; });
    Object.keys(rowHeights).forEach(function (rn) { var n = Number(rn) - 1; if (n >= 0 && !rows[n]) { rows[n] = []; rowNums.push(n); } });
    rowNums = rowNums.filter(function (v, i, a) { return a.indexOf(v) === i; }).sort(function (a, b) { return a - b; });
    var sheetData = rowNums.map(function (rn) {
      var h = rowHeights[rn + 1];
      return '<row r="' + (rn + 1) + '"' + (h ? ' ht="' + Math.max(8, Math.min(200, Number(h))) + '" customHeight="1"' : '') + '>' + rows[rn].join('') + '</row>';
    }).join('');

    /* 열 너비 — 지정값 우선, 없으면 내용 길이로 */
    var colW = {};
    Object.keys(widths).forEach(function (c) { colW[c] = Math.min(60, Math.max(9, Math.round(widths[c] + 1))); });
    Object.keys(src.colWidths || {}).forEach(function (col) {
      var c = /^\d+$/.test(col) ? Number(col) - 1 : F.colToNum(col);
      var w = Number(src.colWidths[col]);
      if (c >= 0 && isFinite(w)) colW[c] = Math.max(2, Math.min(120, w));
    });
    s.colW = colW;        /* 미리보기가 같은 너비를 쓰도록 남겨 둔다 */
    var colIdx = Object.keys(colW).map(Number).sort(function (a, b) { return a - b; });
    var colsXml = colIdx.length ? '<cols>' + colIdx.map(function (c) {
      return '<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + colW[c] + '" customWidth="1"/>';
    }).join('') + '</cols>' : '';

    /* 틀 고정 */
    var pane = '';
    var fr = src.freeze ? F.parseA1(src.freeze) : null;
    if (fr && (fr.r > 0 || fr.c > 0)) {
      var activePane = fr.r > 0 && fr.c > 0 ? 'bottomRight' : (fr.r > 0 ? 'bottomLeft' : 'topRight');
      pane = '<pane' + (fr.c > 0 ? ' xSplit="' + fr.c + '"' : '') + (fr.r > 0 ? ' ySplit="' + fr.r + '"' : '') +
        ' topLeftCell="' + F.a1(fr.r, fr.c) + '" activePane="' + activePane + '" state="frozen"/>' +
        '<selection pane="' + activePane + '" activeCell="' + F.a1(fr.r, fr.c) + '" sqref="' + F.a1(fr.r, fr.c) + '"/>';
    }
    var views = '<sheetViews><sheetView workbookViewId="0"' + (opts.tabSelected ? ' tabSelected="1"' : '') +
      (src.showGrid === false ? ' showGridLines="0"' : '') + (src.zoom ? ' zoomScale="' + Math.max(50, Math.min(200, src.zoom)) + '"' : '') + '>' +
      (pane || '<selection activeCell="A1" sqref="A1"/>') + '</sheetView></sheetViews>';

    var tabColor = hex6(src.tabColor);
    var sheetPr = '<sheetPr>' + (tabColor ? '<tabColor rgb="FF' + tabColor + '"/>' : '') + '<pageSetUpPr fitToPage="1"/></sheetPr>';
    var dimension = '<dimension ref="A1:' + F.a1(Math.max(0, maxR), Math.max(0, maxC)) + '"/>';

    /* 표(ListObject)가 있으면 시트 autoFilter 는 쓰지 않는다 */
    var af = '';
    var hasTables = (src.tables || []).length > 0;
    if (src.autoFilter && !hasTables && F.parseRange(src.autoFilter)) af = '<autoFilter ref="' + esc(src.autoFilter.replace(/\$/g, '')) + '"/>';

    var mergeXml = merges.length ? '<mergeCells count="' + merges.length + '">' + merges.map(function (m) {
      return '<mergeCell ref="' + esc(m.replace(/\$/g, '')) + '"/>';
    }).join('') + '</mergeCells>' : '';

    var cfXml = conditionalXml(src.conditionalFormats || src.conditional || []);
    var dvXml = validationXml(src.dataValidations || src.validations || []);

    var orientation = src.orientation === 'portrait' ? 'portrait' : 'landscape';
    var rIds = opts.relIds || {};
    var tableParts = (opts.tables || []).length ? '<tableParts count="' + opts.tables.length + '">' + opts.tables.map(function (t) {
      return '<tablePart r:id="' + t.rId + '"/>';
    }).join('') + '</tableParts>' : '';

    return {
      dynamic: dynamicUsed,
      xml: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        sheetPr + dimension + views +
        '<sheetFormatPr defaultRowHeight="18"/>' + colsXml +
        '<sheetData>' + sheetData + '</sheetData>' +
        af + mergeXml + cfXml + dvXml +
        '<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
        '<pageSetup paperSize="9" orientation="' + orientation + '" fitToWidth="1" fitToHeight="0"/>' +
        (rIds.drawing ? '<drawing r:id="' + rIds.drawing + '"/>' : '') +
        tableParts +
        '</worksheet>'
    };
  }

  function cachedXml(v, literal) {
    if (v === null || v === undefined) return { t: literal ? '' : '', v: '' };
    if (F.isErr(v)) return { t: ' t="e"', v: '<v>' + esc(v.err) + '</v>' };
    if (typeof v === 'boolean') return { t: ' t="b"', v: '<v>' + (v ? 1 : 0) + '</v>' };
    if (typeof v === 'number') return isFinite(v) ? { t: '', v: '<v>' + v + '</v>' } : { t: ' t="e"', v: '<v>#NUM!</v>' };
    if (literal) {
      var sp = /^\s|\s$|\n/.test(String(v)) ? ' xml:space="preserve"' : '';
      return { t: ' t="inlineStr"', v: '<is><t' + sp + '>' + esc(v) + '</t></is>' };
    }
    return { t: ' t="str"', v: '<v>' + esc(v) + '</v>' };
  }

  /* ------------------------------------------------ 조건부 서식 */
  var CF_OPS = { '>': 'greaterThan', '>=': 'greaterThanOrEqual', '<': 'lessThan', '<=': 'lessThanOrEqual', '=': 'equal', '<>': 'notEqual',
    greaterThan: 'greaterThan', greaterThanOrEqual: 'greaterThanOrEqual', lessThan: 'lessThan', lessThanOrEqual: 'lessThanOrEqual',
    equal: 'equal', notEqual: 'notEqual', between: 'between', notBetween: 'notBetween' };
  function cfValue(v) {
    if (typeof v === 'number') return String(v);
    var s = String(v === undefined || v === null ? '' : v);
    if (/^=/.test(s)) return safeFile(s.slice(1));
    if (/^-?\d+(\.\d+)?$/.test(s)) return s;
    return '"' + s.replace(/"/g, '""') + '"';
  }
  function safeFile(f) { try { return F.toFile(f); } catch (e) { return f; } }
  function conditionalXml(list) {
    var prio = 1;
    var out = [];
    (list || []).forEach(function (cf) {
      if (!cf || !cf.range) return;
      var sqref = String(cf.range).replace(/\$/g, '').replace(/,/g, ' ');
      var dxf = DXF[cf.style] !== undefined ? DXF[cf.style] : 3;
      var type = cf.type || 'cellIs';
      var rule = '';
      var p = prio++;
      if (type === 'cellIs') {
        var op = CF_OPS[cf.operator] || 'greaterThanOrEqual';
        var f1 = cfValue(cf.value !== undefined ? cf.value : cf.min);
        var f2 = op === 'between' || op === 'notBetween' ? '<formula>' + esc(cfValue(cf.max)) + '</formula>' : '';
        rule = '<cfRule type="cellIs" dxfId="' + dxf + '" priority="' + p + '" operator="' + op + '"><formula>' + esc(f1) + '</formula>' + f2 + '</cfRule>';
      } else if (type === 'expression' || type === 'formula') {
        rule = '<cfRule type="expression" dxfId="' + dxf + '" priority="' + p + '"><formula>' + esc(safeFile(String(cf.formula || 'FALSE').replace(/^=/, ''))) + '</formula></cfRule>';
      } else if (type === 'dataBar') {
        rule = '<cfRule type="dataBar" priority="' + p + '"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF' + (hex6(cf.color) || '638EC6') + '"/></dataBar></cfRule>';
      } else if (type === 'colorScale') {
        var three = cf.colors && cf.colors.length === 3 || !cf.colors;
        var cols = (cf.colors || ['F8696B', 'FFEB84', '63BE7B']).map(hex6).filter(Boolean);
        rule = '<cfRule type="colorScale" priority="' + p + '"><colorScale><cfvo type="min"/>' + (three ? '<cfvo type="percentile" val="50"/>' : '') + '<cfvo type="max"/>' +
          cols.map(function (c) { return '<color rgb="FF' + c + '"/>'; }).join('') + '</colorScale></cfRule>';
      } else if (type === 'iconSet') {
        var sets = { '3TrafficLights1': 1, '3Arrows': 1, '3Symbols': 1, '3Flags': 1, '4Arrows': 1, '5Arrows': 1, '3Stars': 1, '4Rating': 1, '5Rating': 1 };
        var set = sets[cf.iconSet] ? cf.iconSet : '3TrafficLights1';
        var n = Number(set.charAt(0));
        var cfvo = '<cfvo type="percent" val="0"/>';
        for (var i = 1; i < n; i++) cfvo += '<cfvo type="percent" val="' + Math.round(i * 100 / n) + '"/>';
        rule = '<cfRule type="iconSet" priority="' + p + '"><iconSet iconSet="' + set + '">' + cfvo + '</iconSet></cfRule>';
      } else if (type === 'top10' || type === 'bottom10') {
        rule = '<cfRule type="top10" dxfId="' + dxf + '" priority="' + p + '"' + (type === 'bottom10' ? ' bottom="1"' : '') + (cf.percent ? ' percent="1"' : '') +
          ' rank="' + Math.max(1, Math.min(500, Number(cf.rank) || 3)) + '"/>';
      } else if (type === 'duplicate' || type === 'duplicateValues') {
        rule = '<cfRule type="duplicateValues" dxfId="' + dxf + '" priority="' + p + '"/>';
      } else if (type === 'aboveAverage' || type === 'belowAverage') {
        rule = '<cfRule type="aboveAverage" dxfId="' + dxf + '" priority="' + p + '"' + (type === 'belowAverage' ? ' aboveAverage="0"' : '') + '/>';
      } else if (type === 'containsText') {
        var txt = String(cf.text || '');
        var first = sqref.split(/[ :]/)[0];
        rule = '<cfRule type="containsText" dxfId="' + dxf + '" priority="' + p + '" operator="containsText" text="' + esc(txt) + '"><formula>' +
          esc('NOT(ISERROR(SEARCH("' + txt.replace(/"/g, '""') + '",' + first + ')))') + '</formula></cfRule>';
      } else { prio--; return; }
      out.push('<conditionalFormatting sqref="' + esc(sqref) + '">' + rule + '</conditionalFormatting>');
    });
    return out.join('');
  }

  /* ------------------------------------------------ 데이터 유효성 */
  function validationXml(list) {
    var items = (list || []).filter(function (d) { return d && d.range; }).map(function (d) {
      var type = { list: 'list', whole: 'whole', decimal: 'decimal', date: 'date', textLength: 'textLength', custom: 'custom' }[d.type] || 'list';
      var attrs = ' type="' + type + '"';
      var op = d.operator ? CF_OPS[d.operator] : (type !== 'list' && type !== 'custom' ? 'between' : '');
      if (op && type !== 'list' && type !== 'custom') attrs += ' operator="' + op + '"';
      attrs += ' allowBlank="1" showInputMessage="1" showErrorMessage="1"';
      if (d.prompt) attrs += ' promptTitle="' + esc(String(d.promptTitle || '입력 안내').slice(0, 32)) + '" prompt="' + esc(String(d.prompt).slice(0, 250)) + '"';
      if (d.error) attrs += ' errorTitle="' + esc(String(d.errorTitle || '입력 오류').slice(0, 32)) + '" error="' + esc(String(d.error).slice(0, 250)) + '"';
      attrs += ' sqref="' + esc(String(d.range).replace(/\$/g, '').replace(/,/g, ' ')) + '"';
      var inner = '';
      if (type === 'list') {
        var f1 = d.source ? safeFile(String(d.source).replace(/^=/, '')) : '"' + (d.options || []).map(function (o) { return String(o).replace(/[",]/g, ' '); }).join(',').slice(0, 250) + '"';
        inner = '<formula1>' + esc(f1) + '</formula1>';
      } else if (type === 'custom') {
        inner = '<formula1>' + esc(safeFile(String(d.formula || 'TRUE').replace(/^=/, ''))) + '</formula1>';
      } else {
        var lo = d.min !== undefined ? d.min : d.value;
        var dateVal = function (x) { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(x)); return m ? String(F.ymdToSerial(+m[1], +m[2], +m[3])) : cfValue(x); };
        if (lo !== undefined) inner += '<formula1>' + esc(type === 'date' ? dateVal(lo) : cfValue(lo)) + '</formula1>';
        if (d.max !== undefined && (op === 'between' || op === 'notBetween')) inner += '<formula2>' + esc(type === 'date' ? dateVal(d.max) : cfValue(d.max)) + '</formula2>';
      }
      return '<dataValidation' + attrs + '>' + inner + '</dataValidation>';
    });
    return items.length ? '<dataValidations count="' + items.length + '">' + items.join('') + '</dataValidations>' : '';
  }

  /* --------------------------------------------------- 차트 → xlsx-adv 스펙 */
  function chartSpecs(prep, sIndex) {
    var s = prep.sheets[sIndex];
    var out = [];
    (s.src.charts || []).forEach(function (ch, k) {
      var cr = F.parseRange(ch.categories || ch.cats || '');
      var series = (ch.series || []).map(function (se) { return { name: se.name, r: F.parseRange(se.values || se.range || '') }; }).filter(function (x) { return x.r; });
      if (!cr || !series.length) { prep.issues.push({ level: 'warn', sheet: s.name, message: '차트 "' + (ch.title || k + 1) + '"의 범위를 읽지 못해 넣지 않았습니다.' }); return; }
      var srcSheet = cr.sheet || s.name;
      if (cr.c1 !== cr.c2 || series.some(function (x) { return x.r.c1 !== x.r.c2 || x.r.r1 !== cr.r1 || x.r.r2 !== cr.r2 || (x.r.sheet || s.name) !== srcSheet; })) {
        prep.issues.push({ level: 'warn', sheet: s.name, message: '차트 "' + (ch.title || k + 1) + '"는 항목과 값이 같은 행 범위의 세로 열이어야 합니다.' });
        return;
      }
      function vals(col) {
        var out2 = [];
        for (var r = cr.r1; r <= cr.r2; r++) out2.push(prep.book.cellValue(srcSheet, r, col));
        return out2;
      }
      var cats = vals(cr.c1).map(function (v) { return F.display(v); });
      var type = { column: 'col', col: 'col', bar: 'bar', line: 'line', area: 'area', pie: 'pie', doughnut: 'doughnut' }[ch.type] || 'col';
      var at = F.parseA1(ch.at || ch.anchor || '') || { r: 1, c: (prep.book.sheet(s.name).maxC || 5) + 2 };
      var size = ch.size || {};
      var wCols = Math.max(4, Math.min(20, Number(size.cols) || 8));
      var hRows = Math.max(8, Math.min(40, Number(size.rows) || 16));
      out.push({
        type: type,
        title: ch.title || '',
        sourceSheet: srcSheet,
        catCol: F.numToCol(cr.c1),
        cats: cats,
        firstRow: cr.r1 + 1,
        lastRow: cr.r2 + 1,
        numFmt: safeNumFmt(ch.numFmt) || '#,##0',
        dataLabels: ch.dataLabels === true || type === 'pie' || type === 'doughnut',
        series: series.map(function (x, i) {
          return {
            name: x.name || ('계열 ' + (i + 1)),
            col: F.numToCol(x.r.c1),
            color: hex6((ch.colors || [])[i]) || undefined,
            values: vals(x.r.c1).map(function (v) { return typeof v === 'number' ? v : 0; })
          };
        }),
        anchor: { from: { col: at.c, row: at.r }, to: { col: at.c + wCols, row: at.r + hRows } }
      });
    });
    return out;
  }

  function tableSpecs(prep, sIndex) {
    var s = prep.sheets[sIndex];
    var out = [];
    (s.src.tables || []).forEach(function (t, k) {
      var r = F.parseRange(t.range || '');
      if (!r || r.r2 <= r.r1) return;
      var names = [];
      var bad = false;
      for (var c = r.c1; c <= r.c2; c++) {
        var cell = prep.book.sheet(s.name).cells[r.r1 + ',' + c];
        if (!cell || cell.f !== undefined || cell.v === null || cell.v === '') { bad = true; break; }
        names.push({ name: String(cell.v) });
      }
      if (bad) { prep.issues.push({ level: 'warn', sheet: s.name, message: 'Excel 표 ' + t.range + '의 머리글이 비었거나 수식이라 표로 만들지 않았습니다.' }); return; }
      out.push({
        name: ATC.xlsxAdv.tableName(t.name || s.name, k + 1),
        ref: F.a1(r.r1, r.c1) + ':' + F.a1(r.r2, r.c2),
        columns: names,
        style: /^TableStyle(Light|Medium|Dark)\d{1,2}$/.test(t.style || '') ? t.style : 'TableStyleMedium2'
      });
    });
    return out;
  }

  /* ------------------------------------------------------- 미리보기 */
  function previewHtml(prep, sIndex) {
    var s = prep.sheets[sIndex];
    var book = prep.book;
    var data = book.sheet(s.name);
    var key = s.name.toUpperCase();
    var styles = cellStyles(prep, s);
    var maxR = data.maxR, maxC = data.maxC;
    Object.keys(book.spills).forEach(function (id) {
      if (id.indexOf(key + '|') !== 0) return;
      var rc = id.slice(key.length + 1).split(',').map(Number);
      maxR = Math.max(maxR, rc[0]); maxC = Math.max(maxC, rc[1]);
    });
    maxR = Math.min(maxR, 199); maxC = Math.min(maxC, 25);
    var spans = {}, hidden = {};
    (s.src.merges || []).forEach(function (m) {
      var r = F.parseRange(m);
      if (!r) return;
      spans[r.r1 + ',' + r.c1] = { rs: r.r2 - r.r1 + 1, cs: r.c2 - r.c1 + 1 };
      for (var i = r.r1; i <= r.r2; i++) for (var j = r.c1; j <= r.c2; j++) if (i !== r.r1 || j !== r.c1) hidden[i + ',' + j] = 1;
    });
    var e = ATC.core.escHtml;
    var html = ['<div class="xl-wrap"><table class="xl xl-grid">'];
    if (s.colW) {   /* 실제 파일의 열 너비(문자 수)를 픽셀로 */
      var cg = ['<colgroup><col style="width:40px">'];
      for (var ci = 0; ci <= maxC; ci++) cg.push('<col style="width:' + Math.round((s.colW[ci] || 9) * 7.4 + 6) + 'px">');
      html.push(cg.join('') + '</colgroup>');
    }
    html.push('<thead><tr><th class="rowhead"></th>');
    for (var c = 0; c <= maxC; c++) html.push('<th>' + F.numToCol(c) + '</th>');
    html.push('</tr></thead><tbody>');
    for (var r = 0; r <= maxR; r++) {
      html.push('<tr><td class="rowhead">' + (r + 1) + '</td>');
      for (var cc = 0; cc <= maxC; cc++) {
        var k = r + ',' + cc;
        if (hidden[k]) continue;
        var addr = F.a1(r, cc);
        var cell = data.cells[k];
        var spill = book.spills[key + '|' + k];
        var v = cell ? (cell.f !== undefined ? book.result(s.name, addr) : cell.v) : (spill ? spill.value : null);
        var st = styles[addr] || {};
        var fmt = st.numFmt || s.autoFmt[addr] || defaultFmt(v);
        var css = [];
        if (st.bold) css.push('font-weight:700');
        if (st.size && st.size !== 10) css.push('font-size:' + Math.round(st.size * 1.15) + 'px');
        if (hex6(st.color)) css.push('color:#' + hex6(st.color));
        if (hex6(st.fill)) css.push('background:#' + hex6(st.fill));
        if (st.h) css.push('text-align:' + st.h);
        else if (typeof v === 'number') css.push('text-align:right');
        if (st.wrap) css.push('white-space:normal');
        var cls = [];
        if (cell && cell.f !== undefined) cls.push('fx');
        if (F.isErr(v)) cls.push('xerr');
        var sp = spans[k];
        html.push('<td' + (sp ? ' rowspan="' + sp.rs + '" colspan="' + sp.cs + '"' : '') +
          (cls.length ? ' class="' + cls.join(' ') + '"' : '') + (css.length ? ' style="' + css.join(';') + '"' : '') +
          (cell && cell.f !== undefined ? ' title="' + e('=' + cell.f) + '"' : '') + '>' + e(displayText(v, fmt)) + '</td>');
      }
      html.push('</tr>');
    }
    html.push('</tbody></table></div>');
    return html.join('');
  }

  ATC.xlsxGrid = {
    prepare: prepare,
    sheetXml: sheetXml,
    chartSpecs: chartSpecs,
    tableSpecs: tableSpecs,
    previewHtml: previewHtml,
    StyleRegistry: StyleRegistry,
    PRESET: PRESET
  };
})(typeof window !== 'undefined' ? window : globalThis);
