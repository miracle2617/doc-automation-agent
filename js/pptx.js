/* ==========================================================================
   문서 자동화 · pptx.js
   의존성 없는 PowerPoint(.pptx) 빌더 — 16:9 와이드
   · 디자인 팩(60종) 토큰을 그대로 먹인다: 바탕·서피스·강조색·테두리·모서리
     · 표지/마무리 스타일(ink·block·rule·paper·grad) · 크롬(bar·hairline·rule·masthead·minimal)
     · 표 헤더(accent·ink·tint) · 폰트 계층(serif·sans·mono·display)
   · 모든 내용은 네이티브 텍스트·표 (이미지 고정 없음) → PowerPoint에서 바로 편집
   · ISO/IEC 29500 준수: algn="ctr", 6자리 srgbClr, 빈 텍스트상자의 a:p 보장
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var esc = C.escXml;

  var EMU = 914400;
  var SW = 12192000;
  var SH = 6858000;
  function inch(v) { return Math.round(v * EMU); }

  /* 슬라이드마다 도형 id 를 1부터 다시 매긴다 (중복 id 는 PowerPoint 복구 팝업의 원인) */
  var SID = 1;
  function nid() { SID += 1; return SID; }

  /* ------------------------------------------------------------- 테마 기본값
     디자인 팩을 고르지 않아도 지금까지의 네이비 브리핑으로 동작한다. */
  var DEFAULT_THEME = {
    bg: 'FFFFFF', bgGrad: null, ink: '111827', soft: '64748B',
    surface: 'F5F7FB', band: 'F5F7FB', border: 'E2E8F0',
    accent: '2F5BD7', accent2: 'A9812F', accentText: '2F5BD7', accentSoft: 'EEF2FE',
    onAccent: 'FFFFFF', onDark: 'FFFFFF',
    head: 'sans', body: 'sans',
    cover: 'ink', chrome: 'bar', tableHead: 'accent',
    rounded: false, radius: 0.05,
    darkCover: '0E1A2C',
    dark: true
  };
  var T = DEFAULT_THEME;

  function hex(v, fb) {
    var s = String(v === null || v === undefined ? '' : v).trim().replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{8}$/.test(s)) s = s.slice(2);
    if (/^[0-9A-F]{3}$/.test(s)) s = s.split('').map(function (c) { return c + c; }).join('');
    return /^[0-9A-F]{6}$/.test(s) ? s : (fb || '000000');
  }
  function algnOf(v) {
    var s = String(v || '').toLowerCase();
    if (s === 'c' || s === 'center' || s === 'ctr') return 'ctr';
    if (s === 'r' || s === 'right') return 'r';
    if (s === 'just' || s === 'justify') return 'just';
    return 'l';
  }
  function lumOf(h) {
    var r = parseInt(h.slice(0, 2), 16) / 255, g = parseInt(h.slice(2, 4), 16) / 255, b = parseInt(h.slice(4, 6), 16) / 255;
    function ch(c) { return c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4); }
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b);
  }
  function contrastOf(a, b) {
    var la = lumOf(a), lb = lumOf(b);
    return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
  }
  function mixHex(a, b, t) {
    var A = [a.slice(0, 2), a.slice(2, 4), a.slice(4, 6)].map(function (x) { return parseInt(x, 16); });
    var B = [b.slice(0, 2), b.slice(2, 4), b.slice(4, 6)].map(function (x) { return parseInt(x, 16); });
    return A.map(function (v, i) {
      return ('0' + Math.round(v + (B[i] - v) * t).toString(16)).slice(-2);
    }).join('').toUpperCase();
  }
  function onColor(bg) {
    return contrastOf('FFFFFF', bg) >= contrastOf('111111', bg) ? 'FFFFFF' : '111111';
  }

  /* 팩 데이터 → 이 빌더가 쓰는 테마 */
  function themeOf(design) {
    var d = design || (ATC.design && ATC.design.current && ATC.design.current(null));
    if (!d || !d.palette) return DEFAULT_THEME;
    var p = d.palette, s = d.style || {};
    var bg = hex(p.bg, 'FFFFFF');
    var ink = hex(p.ink, '111111');
    var isDark = lumOf(bg) < 0.42;
    var darkCover = isDark ? bg : mixHex(ink, bg, 0.06);
    return {
      bg: bg,
      bgGrad: p.bgGrad && p.bgGrad.length === 2 ? [hex(p.bgGrad[0]), hex(p.bgGrad[1])] : null,
      ink: ink,
      soft: hex(p.inkSoft, '64748B'),
      surface: hex(p.surface, 'F5F7FB'),
      band: hex(p.band, 'F5F7FB'),
      border: hex(p.border, 'E2E8F0'),
      accent: hex(p.accent, '2F5BD7'),
      accent2: hex(p.accent2, 'A9812F'),
      accentText: hex(p.accentText, hex(p.accent, '2F5BD7')),
      accentSoft: hex(p.accentSoft, 'EEF2FE'),
      onAccent: hex(p.onAccent, 'FFFFFF'),
      onDark: hex(p.onDark, 'FFFFFF'),
      head: (d.font && d.font.head) || 'sans',
      body: (d.font && d.font.body) || 'sans',
      cover: s.cover || 'ink',
      chrome: s.chrome || 'bar',
      tableHead: s.tableHead || 'accent',
      rounded: !!s.rounded,
      radius: typeof s.radius === 'number' ? s.radius : 0.05,
      darkCover: darkCover,
      dark: isDark
    };
  }

  /* ------------------------------------------------------------ 런/문단 */
  var PPT_FONT = {
    serif: { latin: 'Georgia', ea: '바탕' },
    mono: { latin: 'Consolas', ea: '맑은 고딕' },
    display: { latin: 'Arial Black', ea: '맑은 고딕' },
    sans: { latin: 'Segoe UI', ea: '맑은 고딕' }
  };
  function fontPair(kind) { return PPT_FONT[kind] || PPT_FONT.sans; }

  function run(text, o) {
    o = o || {};
    var kind = o.font === 'head' ? T.head : (o.font || T.body);
    var f = fontPair(kind);
    var rpr = '<a:rPr lang="ko-KR" sz="' + Math.round((o.size || 10) * 100) + '"' +
      (o.bold ? ' b="1"' : '') +
      (o.italic ? ' i="1"' : '') +
      (o.spc ? ' spc="' + Math.round(o.spc) + '"' : '') +
      ' dirty="0">' +
      '<a:solidFill><a:srgbClr val="' + hex(o.color, T.ink) + '"/></a:solidFill>' +
      '<a:latin typeface="' + esc(f.latin) + '"/><a:ea typeface="' + esc(f.ea) + '"/>' +
      '</a:rPr>';
    return '<a:r>' + rpr + '<a:t>' + esc(text) + '</a:t></a:r>';
  }

  function para(text, o) {
    o = o || {};
    var ppr = '<a:pPr algn="' + algnOf(o.align) + '">' +
      '<a:lnSpc><a:spcPct val="' + Math.round((o.line || 1.18) * 100000) + '"/></a:lnSpc>' +
      '<a:spcBef><a:spcPts val="' + Math.round((o.before || 0) * 100) + '"/></a:spcBef>' +
      '<a:spcAft><a:spcPts val="' + Math.round((o.after === undefined ? 2 : o.after) * 100) + '"/></a:spcAft>' +
      '<a:buNone/></a:pPr>';
    var inner = Array.isArray(text) ? text.map(function (piece) {
      return typeof piece === 'string' ? run(piece, o) : run(piece.text, Object.assign({}, o, piece));
    }).join('') : run(text, o);
    return '<a:p>' + ppr + inner + '</a:p>';
  }

  function textBox(id, x, y, w, h, paras, o) {
    o = o || {};
    var body = Array.isArray(paras) ? paras.join('') : para(paras, o);
    if (!body) body = '<a:p><a:endParaRPr lang="ko-KR"/></a:p>';
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="TextBox ' + id + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      (o.fill ? '<a:solidFill><a:srgbClr val="' + hex(o.fill) + '"/></a:solidFill>' : '<a:noFill/>') +
      '<a:ln>' + (o.line ? '<a:solidFill><a:srgbClr val="' + hex(o.line) + '"/></a:solidFill>' : '<a:noFill/>') + '</a:ln>' +
      '</p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" anchor="' + (o.anchor || 't') + '" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr>' +
      '<a:lstStyle/>' + body + '</p:txBody></p:sp>';
  }

  function rect(id, x, y, w, h, fill, radiusAdj) {
    var prst = radiusAdj ? 'roundRect' : 'rect';
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="Rect ' + id + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="' + prst + '"><a:avLst>' +
      (radiusAdj ? '<a:gd name="adj" fmla="val ' + Math.round(radiusAdj * 100000) + '"/>' : '') +
      '</a:avLst></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="' + hex(fill) + '"/></a:solidFill>' +
      '<a:ln><a:noFill/></a:ln></p:spPr>' +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>';
  }

  /** 슬라이드에 사진 한 장 (r:embed 는 슬라이드 관계 ID) */
  function picShape(id, x, y, w, h, rid, name) {
    return '<p:pic><p:nvPicPr><p:cNvPr id="' + id + '" name="' + esc(name || '사진') + '"/>' +
      '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  }

  function line(id, x, y, w, h, color) {
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="Line ' + id + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="' + hex(color) + '"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>' +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>';
  }

  /* --------------------------------------------------------------- 표 */
  function tablePalette() {
    if (T.tableHead === 'ink') {
      if (T.dark) {
        /* 다크 바탕에서는 잉크색을 그대로 채우면 너무 무겁다 — 살짝 띄운 판 + 밝은 글자 */
        return { headFill: mixHex(T.bg, T.ink, 0.16), headInk: T.ink, row: T.band, line: T.border, body: T.ink };
      }
      return { headFill: T.ink, headInk: contrastOf(T.bg, T.ink) >= 4 ? T.bg : onColor(T.ink), row: T.band, line: T.border, body: T.ink };
    }
    if (T.tableHead === 'tint') {
      return { headFill: T.accentSoft, headInk: contrastOf(T.ink, T.accentSoft) >= 4 ? T.ink : onColor(T.accentSoft), row: T.band, line: T.border, body: T.ink };
    }
    return { headFill: T.accent, headInk: T.onAccent, row: T.band, line: T.border, body: T.ink };
  }

  /** 표 — 팩의 헤더 색/교차 음영, 셀 여백·줄바꿈 안전 */
  function tableShape(id, x, y, w, rows, o) {
    o = o || {};
    var tp = tablePalette();
    var nCols = Math.max.apply(null, rows.map(function (r) { return r.length; }));
    var weights = o.weights && o.weights.length === nCols ? o.weights : new Array(nCols).fill(1);
    var sum = weights.reduce(function (a, b) { return a + b; }, 0);
    var cols = weights.map(function (wt) { return Math.round((wt / sum) * w); });
    var headH = inch(o.headH || 0.36);
    var rowH = inch(o.rowH || 0.3);
    var h = headH + rowH * Math.max(0, rows.length - 1);

    var trs = rows.map(function (row, ri) {
      var isHead = ri === 0 && o.header !== false;
      var cells = [];
      for (var ci = 0; ci < nCols; ci++) {
        var val = row[ci] === undefined || row[ci] === null ? '' : String(row[ci]);
        var align = isHead ? (ci === 0 ? 'l' : 'r') : (o.aligns && o.aligns[ci] ? o.aligns[ci] : (ci === 0 ? 'l' : 'r'));
        var size = isHead ? (o.headSize || 8.5) : (o.size || 9);
        /* 칸 너비·글자 크기로 몇 자까지 들어가는지 재서 자른다 — 긴 문장이 표를 뚫고 나가지 않게 */
        var colIn = (cols[ci] || inch(1)) / EMU;
        var perLine = Math.max(4, Math.floor(colIn / (size * 0.0139)));
        var lines = (o.rowH || 0.3) >= 0.34 ? 2 : 1;
        var maxChars = Math.max(6, perLine * lines - 1);
        val = C.truncate(val, maxChars);
        cells.push('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' +
          '<a:p><a:pPr algn="' + algnOf(align) + '"><a:buNone/></a:pPr>' +
          run(val, {
            size: size,
            bold: isHead,
            color: isHead ? tp.headInk : tp.body,
            font: 'body'
          }) + '</a:p></a:txBody>' +
          '<a:tcPr marL="' + inch(0.09) + '" marR="' + inch(0.09) + '" marT="' + inch(0.035) + '" marB="' + inch(0.035) + '" anchor="ctr">' +
          '<a:lnB w="6350"><a:solidFill><a:srgbClr val="' + hex(isHead ? T.accent : tp.line) + '"/></a:solidFill></a:lnB>' +
          '<a:solidFill><a:srgbClr val="' + hex(isHead ? tp.headFill : (ri % 2 === 0 ? T.bg : tp.row)) + '"/></a:solidFill>' +
          '</a:tcPr></a:tc>');
      }
      return '<a:tr h="' + (isHead ? headH : rowH) + '">' + cells.join('') + '</a:tr>';
    }).join('');

    return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="Table ' + id + '"/>' +
      '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
      '<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>' +
      cols.map(function (cw) { return '<a:gridCol w="' + cw + '"/>'; }).join('') +
      '</a:tblGrid>' + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  }

  /* ---------------------------------------------------------- 슬라이드 XML */
  function slideXml(shapes, bg) {
    var bgXml = '';
    if (bg && typeof bg === 'object' && bg.grad) {
      bgXml = '<p:bg><p:bgPr><a:gradFill rotWithShape="1"><a:gsLst>' +
        '<a:gs pos="0"><a:srgbClr val="' + hex(bg.grad[0]) + '"/></a:gs>' +
        '<a:gs pos="100000"><a:srgbClr val="' + hex(bg.grad[1]) + '"/></a:gs>' +
        '</a:gsLst><a:lin ang="2700000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>';
    } else if (bg) {
      var c = typeof bg === 'object' ? bg.color : bg;
      bgXml = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + hex(c) + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
    }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:cSld>' + bgXml +
      '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      shapes.join('') + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  }

  /* ------------------------------------------------------------ theme/part */
  function themeXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AI Team Command">' +
      '<a:themeElements><a:clrScheme name="AI Team Command">' +
      '<a:dk1><a:srgbClr val="' + T.ink + '"/></a:dk1><a:lt1><a:srgbClr val="' + T.bg + '"/></a:lt1>' +
      '<a:dk2><a:srgbClr val="' + T.soft + '"/></a:dk2><a:lt2><a:srgbClr val="' + T.surface + '"/></a:lt2>' +
      '<a:accent1><a:srgbClr val="' + T.accent + '"/></a:accent1><a:accent2><a:srgbClr val="' + T.accent2 + '"/></a:accent2>' +
      '<a:accent3><a:srgbClr val="' + T.accentText + '"/></a:accent3><a:accent4><a:srgbClr val="' + T.border + '"/></a:accent4>' +
      '<a:accent5><a:srgbClr val="' + T.accentSoft + '"/></a:accent5><a:accent6><a:srgbClr val="' + T.soft + '"/></a:accent6>' +
      '<a:hlink><a:srgbClr val="' + T.accentText + '"/></a:hlink><a:folHlink><a:srgbClr val="' + T.soft + '"/></a:folHlink>' +
      '</a:clrScheme>' +
      '<a:fontScheme name="AI Team Command"><a:majorFont><a:latin typeface="' + esc(fontPair(T.head).latin) + '"/><a:ea typeface="' + esc(fontPair(T.head).ea) + '"/><a:cs typeface=""/></a:majorFont>' +
      '<a:minorFont><a:latin typeface="' + esc(fontPair(T.body).latin) + '"/><a:ea typeface="' + esc(fontPair(T.body).ea) + '"/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
      '<a:fmtScheme name="AI Team Command">' +
      '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
      '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
      '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
      '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
      '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
      '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>' +
      '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
      '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
      '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements>' +
      '<a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
  }

  var MASTER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '</p:spTree></p:cSld>' +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" ' +
    'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="2800" b="1"/></a:lvl1pPr></p:titleStyle>' +
    '<p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="1400"/></a:lvl1pPr></p:bodyStyle>' +
    '<p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>';

  var LAYOUT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">' +
    '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';

  var PRES_PROPS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>';

  var VIEW_PROPS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>' +
    '<p:gridSpacing cx="72008" cy="72008"/></p:viewPr>';

  /* ------------------------------------------------------------- helpers */
  function fitSize(text, base, maxLen) {
    var n = String(text || '').length;
    if (n > maxLen) return Math.max(11, base - 5);
    if (n > maxLen * 0.75) return Math.max(12, base - 3);
    if (n > maxLen * 0.55) return Math.max(13, base - 1.5);
    return base;
  }
  /* 표지·마무리 바탕 */
  function coverBg() {
    if (T.cover === 'grad' && T.bgGrad) return { grad: T.bgGrad, ink: onColor(T.bgGrad[0]) };
    if (T.cover === 'ink') return { color: T.darkCover, ink: onColor(T.darkCover) };
    return { color: T.bg, ink: T.ink };
  }
  function cornerAdj() { return T.rounded ? Math.max(0.02, Math.min(0.18, T.radius * 2)) : 0; }
  function card(id, x, y, w, h, fill, withBorder) {
    var s = rect(id, x, y, w, h, fill || T.surface, cornerAdj());
    return s;
  }

  /* 머리말(크롬) — 팩마다 다섯 가지 결 */
  function slideHeader(eyebrow, title, page, total, footerText) {
    var s = [];
    var chrome = T.chrome;
    var eyebrowColor = T.accentText;
    var titleY = 0.98;

    if (chrome === 'bar') {
      s.push(rect(nid(), 0, 0, SW, inch(0.06), T.accent));
      s.push(textBox(nid(), inch(0.62), inch(0.24), inch(6.4), inch(0.22),
        [para('문서 자동화  ·  ' + eyebrow, { size: 8.5, color: eyebrowColor, bold: true, spc: 40 })], {}));
      s.push(textBox(nid(), inch(10.3), inch(0.24), inch(2.45), inch(0.22),
        [para(page + ' / ' + total, { size: 8.5, color: T.soft, align: 'r' })], {}));
      titleY = 0.98;
      s.push(line(nid(), inch(0.62), inch(1.76), inch(12.1), inch(0.012), T.border));
    } else if (chrome === 'hairline') {
      s.push(line(nid(), inch(0.62), inch(0.44), inch(12.1), inch(0.008), T.border));
      s.push(textBox(nid(), inch(0.62), inch(0.53), inch(6.4), inch(0.22),
        [para(eyebrow, { size: 8, color: eyebrowColor, bold: true, spc: 100 })], {}));
      s.push(textBox(nid(), inch(10.3), inch(0.53), inch(2.45), inch(0.22),
        [para(page + ' / ' + total, { size: 8, color: T.soft, align: 'r' })], {}));
      titleY = 0.86;
      s.push(line(nid(), inch(0.62), inch(1.7), inch(0.9), inch(0.035), T.accent));
    } else if (chrome === 'rule') {
      s.push(textBox(nid(), inch(0.62), inch(0.5), inch(6.4), inch(0.22),
        [para(eyebrow, { size: 8, color: T.soft, bold: true, spc: 100 })], {}));
      s.push(textBox(nid(), inch(10.3), inch(0.5), inch(2.45), inch(0.22),
        [para(page + ' / ' + total, { size: 8, color: T.soft, align: 'r' })], {}));
      titleY = 0.82;
      s.push(line(nid(), inch(0.62), inch(1.66), inch(1.0), inch(0.05), T.accent));
    } else if (chrome === 'masthead') {
      s.push(line(nid(), inch(0.62), inch(0.46), inch(12.1), inch(0.014), T.ink));
      s.push(textBox(nid(), inch(0.62), inch(0.56), inch(8.4), inch(0.22),
        [para(eyebrow.toUpperCase(), { size: 8, color: eyebrowColor, bold: true, spc: 180, font: 'head' })], {}));
      s.push(textBox(nid(), inch(10.3), inch(0.56), inch(2.45), inch(0.22),
        [para(page + ' / ' + total, { size: 8, color: T.soft, align: 'r' })], {}));
      titleY = 0.9;
      s.push(line(nid(), inch(0.62), inch(1.78), inch(12.1), inch(0.012), T.accent));
    } else { /* minimal */
      s.push(textBox(nid(), inch(0.62), inch(0.5), inch(8.4), inch(0.22),
        [para(eyebrow, { size: 8, color: T.soft, spc: 120 })], {}));
      s.push(textBox(nid(), inch(10.3), inch(0.5), inch(2.45), inch(0.22),
        [para(page + ' / ' + total, { size: 8, color: T.soft, align: 'r' })], {}));
      titleY = 0.84;
    }

    var tSize = fitSize(title, T.head === 'display' ? 24 : 22, 62);
    s.push(textBox(nid(), inch(0.62), inch(titleY), inch(12.1), inch(0.72),
      [para(title, { size: tSize, color: T.ink, bold: true, line: 1.1, font: 'head' })], {}));

    /* 푸터 */
    if (chrome !== 'minimal') {
      s.push(line(nid(), inch(0.62), inch(6.92), inch(12.1), inch(0.008), T.border));
    }
    s.push(textBox(nid(), inch(0.62), inch(7.0), inch(8.6), inch(0.22),
      [para(footerText || '문서 자동화 · PPT·워드·엑셀 자동 생성', { size: 7.5, color: T.soft })], {}));
    return s;
  }

  /* ------------------------------------------------------------- 표지 */
  function coverSlide(deck, page, total) {
    var s = [];
    var cb = coverBg();
    var bgSpec = cb.grad ? { grad: cb.grad } : cb.color;
    var ink = cb.ink;
    var coverBase = cb.grad ? cb.grad[0] : cb.color;
    var accentRule = T.accent;
    if (contrastOf(accentRule, coverBase) < 1.8) accentRule = T.accent2;
    if (contrastOf(accentRule, coverBase) < 2.0) accentRule = mixHex(coverBase, ink, 0.6);

    if (T.cover === 'block') {
      /* 왼쪽 강조 패널 + 오른쪽 여백 */
      s.push(rect(nid(), 0, 0, inch(5.15), SH, T.accent));
      s.push(rect(nid(), inch(5.15), 0, inch(0.05), SH, T.accent2));
      s.push(textBox(nid(), inch(0.8), inch(1.0), inch(4.0), inch(0.26),
        [para('문서 자동화', { size: 9, color: T.onAccent, bold: true, spc: 200, font: 'head' })], {}));
      var bt = fitSize(deck.title, T.head === 'display' ? 34 : 32, 24);
      s.push(textBox(nid(), inch(0.8), inch(1.9), inch(4.0), inch(2.4),
        [para(deck.title || '문서 초안', { size: bt, color: T.onAccent, bold: true, line: 1.05, font: 'head' })], {}));
      s.push(rect(nid(), inch(0.8), inch(4.45), inch(0.9), inch(0.05), T.onAccent));
      s.push(textBox(nid(), inch(5.85), inch(1.15), inch(6.9), inch(0.26),
        [para(deck.typeLabel || '경영 브리핑', { size: 9.5, color: T.accentText, bold: true, spc: 120 })], {}));
      s.push(textBox(nid(), inch(5.85), inch(1.6), inch(6.9), inch(1.6),
        [para(deck.subtitle || '', { size: 15, color: T.ink, line: 1.4, font: 'head' })], {}));
      var metas = metaList(deck);
      metas.forEach(function (m, i) {
        s.push(textBox(nid(), inch(5.85), inch(3.6 + i * 0.62), inch(2.0), inch(0.22),
          [para(m[0], { size: 7.5, color: T.soft, bold: true })], {}));
        s.push(textBox(nid(), inch(7.85), inch(3.6 + i * 0.62), inch(4.6), inch(0.28),
          [para(m[1], { size: 10, color: T.ink })], {}));
      });
      s.push(textBox(nid(), inch(5.85), inch(6.6), inch(6.9), inch(0.24),
        [para('문서 자동화 · ' + (deck.footer || '문서 자동화'), { size: 7.5, color: T.soft })], {}));
      return { shapes: s, bg: bgSpec };
    }

    if (T.cover === 'paper') {
      /* 여백이 넓은 중앙 정렬 표지 — 얇은 테두리 프레임 */
      s.push(textBox(nid(), inch(0.62), inch(1.25), inch(12.1), inch(0.26),
        [para('문서 자동화', { size: 9, color: T.accentText, bold: true, spc: 260, align: 'ctr' })], {}));
      var pt = fitSize(deck.title, 36, 30);
      s.push(textBox(nid(), inch(1.2), inch(1.95), inch(10.9), inch(2.0),
        [para(deck.title || '문서 초안', { size: pt, color: T.ink, bold: true, line: 1.08, align: 'ctr', font: 'head' })], {}));
      s.push(rect(nid(), inch(6.17), inch(4.12), inch(1.0), inch(0.04), accentRule));
      s.push(textBox(nid(), inch(2.2), inch(4.4), inch(8.9), inch(0.9),
        [para(deck.subtitle || '', { size: 13, color: T.soft, line: 1.4, align: 'ctr' })], {}));
      var pm = [deck.date || '', (deck.meta && deck.meta.author) || '', deck.sourceLabel || '스마트 엔진'];
      s.push(textBox(nid(), inch(1.2), inch(6.15), inch(10.9), inch(0.3),
        [para(pm.filter(Boolean).join('   ·   '), { size: 9.5, color: T.soft, align: 'ctr' })], {}));
      s.push(line(nid(), inch(1.2), inch(6.7), inch(10.9), inch(0.008), T.border));
      s.push(textBox(nid(), inch(1.2), inch(6.85), inch(8.0), inch(0.24),
        [para('문서 자동화 · ' + (deck.footer || '문서 자동화'), { size: 7.5, color: T.soft })], {}));
      return { shapes: s, bg: bgSpec };
    }

    if (T.cover === 'grad') {
      s.push(textBox(nid(), inch(0.95), inch(1.1), inch(8), inch(0.26),
        [para('문서 자동화  ·  ' + (deck.typeLabel || '경영 브리핑'), { size: 9.5, color: ink, bold: true, spc: 140 })], {}));
      var gt = fitSize(deck.title, 40, 34);
      s.push(textBox(nid(), inch(0.95), inch(1.95), inch(10.6), inch(2.2),
        [para(deck.title || '문서 초안', { size: gt, color: ink, bold: true, line: 1.06, font: 'head' })], {}));
      s.push(rect(nid(), inch(0.95), inch(4.2), inch(1.0), inch(0.05), T.onAccent));
      s.push(textBox(nid(), inch(0.95), inch(4.5), inch(9.4), inch(0.9),
        [para(deck.subtitle || '', { size: 13, color: ink, line: 1.4 })], {}));
      var gm = metaList(deck);
      gm.forEach(function (m, i) {
        s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.2), inch(2.6), inch(0.22),
          [para(m[0], { size: 7.5, color: ink, bold: true })], {}));
        s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.44), inch(2.8), inch(0.3),
          [para(m[1], { size: 10, color: ink })], {}));
      });
      s.push(textBox(nid(), inch(0.95), inch(7.05), inch(7), inch(0.22),
        [para('문서 자동화 · ' + (deck.footer || '문서 자동화'), { size: 8, color: ink })], {}));
      return { shapes: s, bg: bgSpec };
    }

    if (T.cover === 'rule') {
      s.push(textBox(nid(), inch(0.95), inch(1.15), inch(8), inch(0.26),
        [para('문서 자동화  ·  ' + (deck.typeLabel || '경영 브리핑'), { size: 9.5, color: T.accentText, bold: true, spc: 140 })], {}));
      var rt = fitSize(deck.title, 38, 30);
      s.push(textBox(nid(), inch(0.95), inch(1.75), inch(10.6), inch(2.1),
        [para(deck.title || '문서 초안', { size: rt, color: T.ink, bold: true, line: 1.06, font: 'head' })], {}));
      s.push(rect(nid(), inch(0.95), inch(3.95), inch(1.2), inch(0.055), accentRule));
      s.push(textBox(nid(), inch(0.95), inch(4.25), inch(9.4), inch(0.9),
        [para(deck.subtitle || '', { size: 13, color: T.soft, line: 1.4 })], {}));
      var rm = [
        ['작성', (deck.meta && deck.meta.author) || ''],
        ['기준일', deck.date || ''],
        ['데이터', deck.sourceLabel || '스마트 엔진']
      ];
      rm.forEach(function (m, i) {
        s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.1), inch(2.6), inch(0.22),
          [para(m[0], { size: 7.5, color: T.soft, bold: true })], {}));
        s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.35), inch(2.8), inch(0.3),
          [para(m[1], { size: 10, color: T.ink })], {}));
      });
      s.push(line(nid(), inch(0.95), inch(6.95), inch(11.4), inch(0.008), T.border));
      s.push(textBox(nid(), inch(0.95), inch(7.05), inch(7), inch(0.22),
        [para('문서 자동화 · ' + (deck.footer || '문서 자동화'), { size: 8, color: T.soft })], {}));
      return { shapes: s, bg: bgSpec };
    }

    /* ink — 진한 바탕 표지 (다크 팩 기본) */
    s.push(rect(nid(), 0, 0, inch(0.16), SH, T.accent));
    s.push(rect(nid(), inch(0.16), 0, inch(0.05), SH, T.accent2));
    s.push(textBox(nid(), inch(0.95), inch(0.9), inch(8), inch(0.26),
      [para('문서 자동화  ·  ' + (deck.typeLabel || '경영 브리핑'), { size: 9.5, color: accentRule, bold: true, spc: 140 })], {}));
    var it = fitSize(deck.title, 40, 34);
    s.push(textBox(nid(), inch(0.95), inch(1.75), inch(10.6), inch(2.2),
      [para(deck.title || '문서 초안', { size: it, color: ink, bold: true, line: 1.06, font: 'head' })], {}));
    s.push(rect(nid(), inch(0.95), inch(4.05), inch(1.0), inch(0.05), T.accent2));
    s.push(textBox(nid(), inch(0.95), inch(4.35), inch(9.4), inch(0.9),
      [para(deck.subtitle || '', { size: 13, color: mixHex(ink, cb.color || T.darkCover, 0.28), line: 1.4 })], {}));
    var im = metaList(deck);
    im.forEach(function (m, i) {
      s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.15), inch(2.6), inch(0.22),
        [para(m[0], { size: 7.5, color: mixHex(ink, cb.color || T.darkCover, 0.5), bold: true })], {}));
      s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.4), inch(2.8), inch(0.3),
        [para(m[1], { size: 10, color: mixHex(ink, cb.color || T.darkCover, 0.12) })], {}));
    });
    s.push(textBox(nid(), inch(11.2), inch(0.62), inch(1.5), inch(0.7),
      [para('01', { size: 34, color: mixHex(ink, cb.color || T.darkCover, 0.86), bold: true, align: 'r', font: 'head' })], {}));
    s.push(textBox(nid(), inch(0.95), inch(7.05), inch(7), inch(0.22),
      [para('문서 자동화 · ' + (deck.footer || '문서 자동화'), { size: 8, color: mixHex(ink, cb.color || T.darkCover, 0.5) })], {}));
    return { shapes: s, bg: bgSpec };
  }

  /* ------------------------------------------------------------ KPI 카드 */
  function kpiCards(kpis, x, y, w, h) {
    var s = [];
    var n = Math.max(1, Math.min(4, kpis.length));
    var gap = inch(0.16);
    var cw = Math.round((w - gap * (n - 1)) / n);
    kpis.slice(0, n).forEach(function (k, i) {
      var cx = x + i * (cw + gap);
      if (T.rounded) {
        s.push(rect(nid(), cx, y, cw, h, T.surface, cornerAdj()));
        s.push(rect(nid(), cx + inch(0.22), y + inch(0.16), inch(0.42), inch(0.045), T.accent));
      } else {
        s.push(rect(nid(), cx, y, cw, h, T.surface));
        s.push(rect(nid(), cx, y, inch(0.045), h, T.accent));
      }
      s.push(textBox(nid(), cx + inch(0.24), y + inch(0.18), cw - inch(0.4), inch(0.22),
        [para(k.label, { size: 8.5, color: T.soft, bold: true })], {}));
      s.push(textBox(nid(), cx + inch(0.24), y + inch(0.44), cw - inch(0.4), inch(0.44),
        [para(k.value, { size: 20, color: T.ink, bold: true, font: 'head' })], {}));
      s.push(textBox(nid(), cx + inch(0.24), y + h - inch(0.34), cw - inch(0.4), inch(0.22),
        [para(k.note || '', { size: 7.5, color: T.soft })], {}));
    });
    return s;
  }

  function summarySlide(deck, page, total) {
    var s = [];
    s = s.concat(slideHeader((deck.summaryKicker || 'EXECUTIVE SUMMARY') + ' · ' + (deck.summaryTitle || '오늘의 결론'), deck.summaryTitle || '오늘의 결론', page, total, deck.footer));
    s.push(textBox(nid(), inch(0.62), inch(1.95), inch(12.1), inch(0.72),
      [para(C.truncate(deck.lead || '', 190), { size: 12, color: T.ink, line: 1.45 })], {}));
    s = s.concat(kpiCards(deck.kpis || [], inch(0.62), inch(2.85), inch(12.1), inch(1.35)));

    var points = (deck.summaryPoints || []).slice(0, 3);
    if (points.length) {
      s.push(textBox(nid(), inch(0.62), inch(4.55), inch(4), inch(0.24),
        [para(deck.summaryPointsLabel || '이번 점검에서 확인한 것', { size: 9, color: T.accentText, bold: true })], {}));
      points.forEach(function (p, i) {
        var y = inch(4.92) + i * inch(0.56);
        if (T.rounded) {
          s.push(rect(nid(), inch(0.62), y + inch(0.1), inch(0.12), inch(0.12), T.accent, 0.5));
        } else {
          s.push(rect(nid(), inch(0.62), y + inch(0.07), inch(0.1), inch(0.1), T.accent));
        }
        s.push(textBox(nid(), inch(0.86), y, inch(11.5), inch(0.5),
          [para(C.truncate(p, 108), { size: 10.5, color: T.ink, line: 1.3 })], {}));
      });
    }
    return s;
  }

  /* ------------------------------------------------------------- 목차 */
  function tocSlide(deck, page, total) {
    var s = [];
    s = s.concat(slideHeader('CONTENTS · 목차', deck.tocTitle || '목차', page, total, deck.footer));
    var items = (deck.toc || []).slice(0, 10);
    var perCol = Math.ceil(items.length / 2) || 1;
    items.forEach(function (it, i) {
      var col = Math.floor(i / perCol);
      var row = i % perCol;
      var x = inch(0.62) + col * inch(6.3);
      var y = inch(2.15) + row * inch(0.82);
      s.push(textBox(nid(), x, y, inch(0.62), inch(0.4),
        [para((i + 1) < 10 ? '0' + (i + 1) : String(i + 1), { size: 16, color: T.accentText, bold: true, font: 'head' })], {}));
      s.push(textBox(nid(), x + inch(0.72), y - inch(0.02), inch(4.9), inch(0.3),
        [para(C.truncate(it.title, 34), { size: 12, color: T.ink, bold: true, line: 1.15 })], {}));
      if (it.note) {
        s.push(textBox(nid(), x + inch(0.72), y + inch(0.32), inch(4.9), inch(0.26),
          [para(C.truncate(it.note, 46), { size: 8.5, color: T.soft })], {}));
      }
      s.push(line(nid(), x + inch(0.72), y + inch(0.7), inch(4.9), inch(0.008), T.border));
    });
    return s;
  }

  /* ------------------------------------------------------------- 차트 */
  function chartShape(id, x, y, w, h, rid, name) {
    return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="' + esc(name || '차트') + '"/>' +
      '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="' + rid + '"/></a:graphicData></a:graphic></p:graphicFrame>';
  }

  function chartSlide(section, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('CHART · ' + (section.heading || '그래프'), C.truncate((section.chart && section.chart.title) || section.takeaway || section.heading || '', 60), page, total, deck.footer));
    var hasNotes = (section.bullets || []).length > 0;
    var cw = hasNotes ? inch(8.7) : inch(12.1);
    s.push(chartShape(nid(), inch(0.62), inch(2.05), cw, inch(4.75), 'rId2', section.heading || '차트'));
    if (hasNotes) {
      var x = inch(9.55);
      s.push(rect(nid(), x, inch(2.05), inch(3.17), inch(4.75), T.surface, cornerAdj()));
      s.push(rect(nid(), x, inch(2.05), inch(0.045), inch(4.75), T.accent));
      s.push(textBox(nid(), x + inch(0.22), inch(2.24), inch(2.75), inch(0.24),
        [para('읽는 법', { size: 8.5, color: T.accentText, bold: true })], {}));
      var ys = inch(2.62);
      (section.bullets || []).slice(0, 4).forEach(function (b) {
        s.push(textBox(nid(), x + inch(0.22), ys, inch(2.75), inch(0.9),
          [para(C.truncate(b, 90), { size: 9.5, color: T.ink, line: 1.35 })], {}));
        ys += inch(1.02);
      });
    }
    if (section.note) {
      s.push(textBox(nid(), inch(0.62), inch(6.86), inch(11.5), inch(0.24),
        [para(C.truncate(section.note, 130), { size: 8, color: T.soft })], {}));
    }
    return s;
  }

  function tableSlide(section, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('DATA · ' + (section.heading || '데이터'), C.truncate(section.takeaway || section.heading || '', 60), page, total, deck.footer));
    if (section.lead) {
      s.push(textBox(nid(), inch(0.62), inch(1.92), inch(12.1), inch(0.4),
        [para(C.truncate(section.lead, 170), { size: 10, color: T.soft, line: 1.35 })], {}));
    }
    var rows = [section.table.cols].concat(section.table.rows);
    var maxRows = 9;
    var cut = rows.length > maxRows;
    var shown = rows.slice(0, maxRows);
    var top = section.lead ? inch(2.42) : inch(2.1);
    var avail = inch(6.85) - top;
    var rowH = Math.min(0.42, Math.max(0.26, (avail - 0.36) / Math.max(1, shown.length - 1)));
    s.push(tableShape(nid(), inch(0.62), top, inch(12.1), shown, {
      weights: section.table.weights, aligns: section.table.aligns, size: 9, headSize: 8.5, rowH: rowH
    }));
    if (cut) {
      s.push(textBox(nid(), inch(0.62), inch(6.62), inch(11.5), inch(0.22),
        [para('전체 ' + (rows.length - 1) + '행 중 ' + (maxRows - 1) + '행 표시 · 전체 데이터는 Excel 참조', { size: 7.5, color: T.soft })], {}));
    }
    if (section.foot) {
      s.push(rect(nid(), inch(0.62), inch(5.62), inch(12.1), inch(0.95), T.band, cornerAdj()));
      s.push(rect(nid(), inch(0.62), inch(5.62), inch(0.055), inch(0.95), T.accent));
      s.push(textBox(nid(), inch(0.85), inch(5.76), inch(11.6), inch(0.7),
        [para(C.truncate(section.foot, 150), { size: 10, color: T.ink, line: 1.4 })], {}));
    }
    if (section.note) {
      s.push(textBox(nid(), inch(0.62), inch(6.62), inch(11.5), inch(0.22),
        [para(C.truncate(section.note, 110), { size: 7.5, color: T.soft })], {}));
    }
    return s;
  }

  function bulletsSlide(section, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('INSIGHT · ' + (section.heading || ''), C.truncate(section.takeaway || section.heading || '', 60), page, total, deck.footer));
    var bullets = (section.bullets || []).slice(0, 4);
    bullets.forEach(function (b, i) {
      var y = inch(2.1) + i * inch(1.05);
      var chipRadius = T.rounded ? 0.2 : 0;
      s.push(rect(nid(), inch(0.62), y, inch(0.4), inch(0.4), T.accent, chipRadius));
      s.push(textBox(nid(), inch(0.62), y + inch(0.075), inch(0.4), inch(0.28),
        [para(String(i + 1), { size: 10.5, color: T.onAccent, bold: true, align: 'ctr' })], {}));
      s.push(textBox(nid(), inch(1.22), y, inch(11.3), inch(0.9),
        [para(C.truncate(b, 150), { size: 11.5, color: T.ink, line: 1.35 })], {}));
    });
    if (section.note) {
      s.push(textBox(nid(), inch(0.62), inch(6.5), inch(11.5), inch(0.24),
        [para(C.truncate(section.note, 120), { size: 8, color: T.soft })], {}));
    }
    return s;
  }

  function abSlide(proposal, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('DECISION · 해결안 A/B', C.truncate(proposal.title, 58), page, total, deck.footer));
    s.push(textBox(nid(), inch(0.62), inch(1.92), inch(12.1), inch(0.5),
      [para(C.truncate(proposal.problem, 160), { size: 10, color: T.soft, line: 1.35 })], {}));
    var opts = proposal.options.slice(0, 2);
    opts.forEach(function (o, i) {
      var x = inch(0.62) + i * inch(6.2);
      var w = inch(5.9);
      var recommended = proposal.recommend === o.id;
      s.push(rect(nid(), x, inch(2.5), w, inch(4.1), recommended ? T.accentSoft : T.surface, cornerAdj()));
      s.push(rect(nid(), x, inch(2.5), w, inch(0.5), recommended ? T.accent : (T.dark ? mixHex(T.ink, T.bg, 0.6) : T.ink), recommended ? cornerAdj() : 0));
      s.push(textBox(nid(), x + inch(0.22), inch(2.6), w - inch(0.44) - (recommended ? inch(0.95) : 0), inch(0.3),
        [para([{ text: o.id + '안  ', bold: true, color: recommended ? T.onAccent : (T.dark ? T.bg : onColor(T.ink)), size: 10 },
          { text: o.name, color: recommended ? T.onAccent : (T.dark ? T.bg : onColor(T.ink)), size: 9.5 }], {})], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(3.12), w - inch(0.44), inch(0.9),
        [para(C.truncate(o.summary, 115), { size: 9.5, color: T.ink, line: 1.35 })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(4.12), w - inch(0.44), inch(0.24),
        [para('기대 효과', { size: 7.5, color: T.soft, bold: true })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(4.36), w - inch(0.44), inch(0.4),
        [para(o.impact && o.impact.amount ? ATC.agents.short(o.impact.amount) : (o.impact ? o.impact.label : '—'),
          { size: 14, color: recommended ? T.accentText : T.ink, bold: true, font: 'head' })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(4.86), w - inch(0.44), inch(0.5),
        [para('투입 ' + (o.effort || '—') + '  ·  ' + (o.when || ''), { size: 8, color: T.ink })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(5.42), w - inch(0.44), inch(0.55),
        [para('위험: ' + C.truncate(o.risk || '', 62), { size: 7.5, color: T.accent2 })], {}));
      if (recommended) {
        s.push(rect(nid(), x + w - inch(1.02), inch(2.6), inch(0.82), inch(0.26), T.accent2, 0.3));
        s.push(textBox(nid(), x + w - inch(1.02), inch(2.63), inch(0.82), inch(0.2),
          [para('추천', { size: 7, color: onColor(T.accent2), bold: true, align: 'ctr' })], {}));
      }
    });
    return s;
  }

  function roadmapSlide(state, page, total, deck) {
    var s = [];
    var tasks = (state && state.tasks && state.tasks.length) ? state.tasks : ((ATC.office && ATC.office.tasksOf) ? ATC.office.tasksOf(state || {}) : []);
    var shown = tasks.slice(0, 6);
    s = s.concat(slideHeader('ROADMAP · 실행 로드맵', '승인된 실행 과제 ' + tasks.length + '개 — 담당·기한', page, total, deck.footer));
    var startY = inch(2.15);
    var colW = inch(12.1);
    s.push(rect(nid(), inch(0.62), startY + inch(0.28), colW, inch(0.03), T.border));
    var n = Math.max(1, shown.length);
    var step = colW / n;
    shown.forEach(function (t, i) {
      var cx = inch(0.62) + Math.round(step * i + step / 2) - inch(0.09);
      var done = t.status === '완료';
      s.push(rect(nid(), cx - inch(0.02), startY + inch(0.18), inch(0.22), inch(0.22), done ? T.accent : (t.status === '미승인' ? T.soft : T.accent2), 0.5));
      s.push(textBox(nid(), cx - inch(0.5), startY - inch(0.16), inch(1.2), inch(0.22),
        [para('D+' + (i + 1), { size: 7.5, color: T.soft, align: 'ctr' })], {}));
    });
    var items = shown.map(function (t, i) {
      var y = inch(2.85) + i * inch(0.66);
      return [
        textBox(nid(), inch(0.62), y, inch(0.5), inch(0.3), [para(String(i + 1), { size: 9, color: T.accentText, bold: true })], {}),
        textBox(nid(), inch(1.15), y, inch(7.9), inch(0.55), [para(C.truncate(t.task, 78), { size: 9.5, color: T.ink, line: 1.25 })], {}),
        textBox(nid(), inch(9.2), y, inch(1.7), inch(0.3), [para(t.owner || '—', { size: 8.5, color: T.soft })], {}),
        textBox(nid(), inch(11.0), y, inch(1.2), inch(0.3), [para(t.due || '—', { size: 8.5, color: T.soft })], {}),
        textBox(nid(), inch(12.2), y, inch(0.6), inch(0.3), [para(t.status || '대기', { size: 8, color: t.status === '완료' ? T.accentText : T.soft })], {})
      ];
    });
    items.forEach(function (group) { group.forEach(function (sh) { s.push(sh); }); });
    return s;
  }

  function photoSlide(images, page, total, deck) {
    var s = [];
    var many = images.length > 1;
    s = s.concat(slideHeader('PHOTO · 첨부 사진', many ? '사진 ' + images.length + '장' : (images[0].name || '사진'), page, total, deck.footer));
    var note = deck.photoNote || '';
    if (note) {
      s.push(textBox(nid(), inch(0.62), inch(1.62), inch(12.1), inch(0.5),
        [para(C.truncate(note, 150), { size: 10, color: T.soft, line: 1.35 })], {}));
    }
    var top = note ? inch(2.16) : inch(1.72);
    var areaH = SH - top - inch(0.75);
    var n = Math.min(images.length, 3);
    var gap = inch(0.25);
    var each = Math.floor((inch(12.1) - gap * (n - 1)) / n);
    images.slice(0, n).forEach(function (img, i) {
      var ratio = (img.width && img.height) ? img.width / img.height : 1.4;
      var w = each;
      var h = Math.round(w / ratio);
      if (h > areaH) { h = areaH; w = Math.round(h * ratio); }
      var x = inch(0.62) + i * (each + gap) + Math.round((each - w) / 2);
      var y = top + Math.round((areaH - h) / 2);
      s.push(picShape(nid(), x, y, w, h, 'rId' + (2 + i), img.name || ('사진 ' + (i + 1))));
      s.push(textBox(nid(), x, Math.min(SH - inch(0.6), y + h + inch(0.06)), w, inch(0.26),
        [para(C.truncate(img.caption || img.name || '', 40), { size: 8, color: T.soft, align: 'ctr' })], {}));
    });
    if (images.length > 3) {
      s.push(textBox(nid(), inch(0.62), SH - inch(0.5), inch(6), inch(0.24),
        [para('사진 ' + (images.length - 3) + '장은 Word·Excel에 모두 들어 있습니다.', { size: 8, color: T.soft })], {}));
    }
    return { shapes: s, bg: T.bg };
  }

  function metaList(deck) {
    var list = [
      ['작성', (deck.meta && deck.meta.author) || ''],
      ['기준일', deck.date || ''],
      ['데이터', deck.sourceLabel || '']
    ];
    return list.filter(function (m) { return String(m[1] || '').trim() !== ''; });
  }

  function closingSlide(deck, page, total) {
    var s = [];
    var cl = deck.closing || {};
    var clKicker = cl.kicker || 'NEXT STEP';
    var clTitle = cl.title || '점검은 끝났습니다. 결정만 남았습니다.';
    var clLead = cl.lead || '고른 안은 담당과 기한이 붙어 실행되고, 문서와 메일로 남습니다. 외부 발송은 확인을 거칩니다.';
    var cb = coverBg();
    var bgSpec = cb.grad ? { grad: cb.grad } : cb.color;
    var ink = cb.ink;
    var base = cb.grad ? cb.grad[0] : cb.color;

    if (T.cover === 'block') {
      s.push(rect(nid(), 0, 0, inch(5.15), SH, T.accent));
      s.push(rect(nid(), inch(5.15), 0, inch(0.05), SH, T.accent2));
      s.push(textBox(nid(), inch(0.8), inch(2.6), inch(0.9), inch(0.04), T.onAccent));
      s.push(textBox(nid(), inch(0.8), inch(2.95), inch(4.0), inch(0.26),
        [para(clKicker, { size: 9.5, color: T.onAccent, bold: true, spc: 160 })], {}));
      s.push(textBox(nid(), inch(5.85), inch(2.2), inch(6.9), inch(0.26),
        [para(clKicker, { size: 9.5, color: T.accentText, bold: true, spc: 160 })], {}));
      s.push(textBox(nid(), inch(5.85), inch(2.6), inch(6.9), inch(1.4),
        [para(clTitle, { size: 24, color: T.ink, bold: true, line: 1.15, font: 'head' })], {}));
      s.push(textBox(nid(), inch(5.85), inch(4.0), inch(6.6), inch(1.2),
        [para(clLead, { size: 11, color: T.soft, line: 1.45 })], {}));
      s.push(textBox(nid(), inch(5.85), inch(7.0), inch(6.9), inch(0.24),
        [para((deck.footer || '문서 자동화') + '  ·  ' + page + ' / ' + total, { size: 8.5, color: T.soft, align: 'r' })], {}));
      return { shapes: s, bg: bgSpec };
    }

    if (T.cover === 'ink') {
      s.push(rect(nid(), 0, 0, inch(0.16), SH, T.accent));
      s.push(rect(nid(), inch(0.16), 0, inch(0.05), SH, T.accent2));
    }
    var clAccent = T.accent;
    if (contrastOf(clAccent, base) < 1.8) clAccent = T.accent2;
    s.push(textBox(nid(), inch(0.95), inch(2.2), inch(9), inch(0.26),
      [para(clKicker, { size: 9.5, color: T.cover === 'ink' ? clAccent : T.accentText, bold: true, spc: 160 })], {}));
    s.push(textBox(nid(), inch(0.95), inch(2.58), inch(10.6), inch(1.0),
      [para(clTitle, { size: 26, color: ink, bold: true, line: 1.15, font: 'head' })], {}));
    s.push(rect(nid(), inch(0.95), inch(3.74), inch(1.0), inch(0.05), clAccent));
    s.push(textBox(nid(), inch(0.95), inch(4.02), inch(9.8), inch(1.0),
      [para(clLead, { size: 11.5, color: mixHex(ink, base, 0.28), line: 1.45 })], {}));
    s.push(textBox(nid(), inch(0.95), inch(5.3), inch(9), inch(0.24),
      [para(deck.footer || '문서 자동화', { size: 8.5, color: mixHex(ink, base, 0.5) })], {}));
    s.push(textBox(nid(), inch(11.2), inch(6.5), inch(1.5), inch(0.4),
      [para(page + ' / ' + total, { size: 8.5, color: mixHex(ink, base, 0.5), align: 'r' })], {}));
    return { shapes: s, bg: bgSpec };
  }

  /* -------------------------------------------------------------- assemble */
  function build(report, design) {
    T = themeOf(design);
    var deck = {
      title: report.title,
      subtitle: report.subtitle,
      lead: report.lead,
      kpis: report.kpis || [],
      meta: report.meta || {},
      date: report.date,
      typeLabel: report.typeLabel,
      sourceLabel: report.sourceLabel,
      summaryTitle: report.summaryTitle,
      summaryKicker: report.summaryKicker,
      summaryPointsLabel: report.summaryPointsLabel,
      summaryPoints: report.summaryPoints || [],
      closing: report.closing || null,
      footer: report.footer || '문서 자동화 · PPT·워드·엑셀 자동 생성',
      photoNote: report.photoNote || '',
      toc: report.toc || [],
      tocTitle: report.tocTitle || '목차'
    };

    var plan = [];
    plan.push({ type: 'cover' });
    if (report.toc && report.toc.length) plan.push({ type: 'toc' });
    plan.push({ type: 'summary' });
    (report.sections || []).forEach(function (sec) {
      var hasChart = !!(sec.chart && sec.chart.cats && sec.chart.cats.length);
      if (sec.table && sec.table.rows && sec.table.rows.length) plan.push({ type: 'table', section: sec });
      if (hasChart) plan.push({ type: 'chart', section: sec });
      else if (sec.bullets && sec.bullets.length) plan.push({ type: 'bullets', section: sec });
    });
    var photos = (report.images || []).slice(0, 6);
    if (photos.length) plan.push({ type: 'photo', images: photos });
    if (report.ab) plan.push({ type: 'ab', proposal: report.ab });
    if (report.roadmap) plan.push({ type: 'roadmap' });
    plan.push({ type: 'closing' });

    var media = [];
    (report.images || []).slice(0, 6).forEach(function (img, i) {
      img.mediaName = 'image' + (i + 1) + '.' + (img.ext || 'jpg');
      media.push({ name: 'ppt/media/' + img.mediaName, data: img.bytes });
    });
    var chartNo = 0;
    var chartParts = [];
    var chartCount = plan.filter(function (sl) { return sl.type === 'chart'; }).length;

    var total = plan.length;
    var files = [
      { name: '[Content_Types].xml', data: contentTypes(total, media, chartCount) },
      { name: '_rels/.rels', data: rootRels() },
      { name: 'ppt/presentation.xml', data: presentationXml(total) },
      { name: 'ppt/_rels/presentation.xml.rels', data: presentationRels(total) },
      { name: 'ppt/theme/theme1.xml', data: themeXml() },
      { name: 'ppt/slideMasters/slideMaster1.xml', data: MASTER },
      { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: masterRels() },
      { name: 'ppt/slideLayouts/slideLayout1.xml', data: LAYOUT },
      { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: layoutRels() },
      { name: 'ppt/presProps.xml', data: PRES_PROPS },
      { name: 'ppt/viewProps.xml', data: VIEW_PROPS },
      { name: 'docProps/core.xml', data: coreXml(report.title) },
      { name: 'docProps/app.xml', data: appXml(total) }
    ].concat(media);

    plan.forEach(function (sl, i) {
      var page = i + 1;
      var out;
      SID = 1;
      if (sl.type === 'cover') out = coverSlide(deck, page, total);
      else if (sl.type === 'summary') out = { shapes: summarySlide(deck, page, total), bg: T.bg };
      else if (sl.type === 'table') out = { shapes: tableSlide(sl.section, page, total, deck), bg: T.bg };
      else if (sl.type === 'bullets') out = { shapes: bulletsSlide(sl.section, page, total, deck), bg: T.bg };
      else if (sl.type === 'ab') out = { shapes: abSlide(sl.proposal, page, total, deck), bg: T.bg };
      else if (sl.type === 'roadmap') out = { shapes: roadmapSlide(report.state, page, total, deck), bg: T.bg };
      else if (sl.type === 'toc') out = { shapes: tocSlide(deck, page, total), bg: T.bg };
      else if (sl.type === 'chart') {
        chartNo += 1;
        out = { shapes: chartSlide(sl.section, page, total, deck), bg: T.bg };
        chartParts.push(sl.section.chart);
      }
      else if (sl.type === 'photo') out = photoSlide(sl.images, page, total, deck);
      else out = closingSlide(deck, page, total);
      files.push({ name: 'ppt/slides/slide' + page + '.xml', data: slideXml(out.shapes, out.bg) });
      files.push({ name: 'ppt/slides/_rels/slide' + page + '.xml.rels', data: slideRels(sl.type === 'photo' ? sl.images : null, sl.type === 'chart' ? chartNo : 0) });
    });
    /* 차트 파트 — 임베디드 워크북까지 넣어 PowerPoint 안에서 '데이터 편집'이 된다 */
    chartParts.forEach(function (chart, idx) {
      var parts = chartPartsOf(chart, idx + 1);
      files.push({ name: 'ppt/charts/chart' + (idx + 1) + '.xml', data: parts.chartXml });
      files.push({ name: 'ppt/charts/_rels/chart' + (idx + 1) + '.xml.rels', data: parts.rels });
      files.push({ name: 'ppt/embeddings/Microsoft_Excel_Worksheet' + (idx + 1) + '.xlsx', data: parts.workbook });
    });
    return ATC.zip.zip(files);
  }

  /* 차트 스펙(cats · series[{name,values}]) → 차트 파트 + 임베디드 워크북 */
  function chartPartsOf(chart, idx) {
    if (ATC.chartkit && ATC.chartkit.partsOf) return ATC.chartkit.partsOf(chart, idx);
    throw new Error('chartkit missing');
  }

  function presentationXml(count) {
    var ids = [];
    for (var i = 0; i < count; i++) ids.push('<p:sldId id="' + (256 + i) + '" r:id="rId' + (i + 2) + '"/>');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">' +
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
      '<p:sldIdLst>' + ids.join('') + '</p:sldIdLst>' +
      '<p:sldSz cx="' + SW + '" cy="' + SH + '"/>' +
      '<p:notesSz cx="6858000" cy="9144000"/>' +
      '<p:defaultTextStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr></p:defaultTextStyle>' +
      '</p:presentation>';
  }

  function presentationRels(count) {
    var rels = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>';
    for (var i = 0; i < count; i++) {
      rels += '<Relationship Id="rId' + (i + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + (i + 1) + '.xml"/>';
    }
    var base = count + 2;
    rels += '<Relationship Id="rId' + base + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>' +
      '<Relationship Id="rId' + (base + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>' +
      '<Relationship Id="rId' + (base + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + '</Relationships>';
  }

  function masterRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>' +
      '</Relationships>';
  }

  function layoutRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
      '</Relationships>';
  }

  function slideRels(images, chartIdx) {
    var imgRels = (images || []).map(function (img, i) {
      return '<Relationship Id="rId' + (2 + i) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/' + img.mediaName + '"/>';
    }).join('');
    var chartRel = chartIdx
      ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + chartIdx + '.xml"/>'
      : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
      chartRel +
      imgRels +
      '</Relationships>';
  }

  function contentTypes(count, media, chartCount) {
    var imgDefaults = '';
    if (media && media.length) {
      var exts = {};
      media.forEach(function (m) { exts[m.name.split('.').pop()] = 1; });
      if (exts.jpg) imgDefaults += '<Default Extension="jpg" ContentType="image/jpeg"/>';
      if (exts.png) imgDefaults += '<Default Extension="png" ContentType="image/png"/>';
      if (exts.gif) imgDefaults += '<Default Extension="gif" ContentType="image/gif"/>';
    }
    var chartDefaults = chartCount ? '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>' : '';
    var chartOverrides = '';
    for (var k = 0; k < (chartCount || 0); k++) {
      chartOverrides += '<Override PartName="/ppt/charts/chart' + (k + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>';
    }
    var overrides = '';
    for (var i = 0; i < count; i++) {
      overrides += '<Override PartName="/ppt/slides/slide' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
    }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      imgDefaults +
      chartDefaults +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>' +
      '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>' +
      overrides +
      chartOverrides +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';
  }

  function rootRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '</Relationships>';
  }

  function coreXml(title) {
    var now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(title || '') + '</dc:title><dc:creator>문서 자동화</dc:creator>' +
      '<cp:lastModifiedBy>문서 자동화</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  function appXml(n) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>문서 자동화</Application><PresentationFormat>Widescreen</PresentationFormat>' +
      '<Slides>' + n + '</Slides><Company>문서 자동화</Company><AppVersion>16.0000</AppVersion></Properties>';
  }

  ATC.pptx = {
    build: build,
    themeOf: themeOf,
    slideXml: slideXml,
    _internals: {
      coverSlide: coverSlide, summarySlide: summarySlide, tableSlide: tableSlide,
      abSlide: abSlide, roadmapSlide: roadmapSlide, tablePalette: tablePalette,
      tocSlide: tocSlide, chartSlide: chartSlide, chartPartsOf: chartPartsOf,
      themeOf: themeOf
    }
  };
})(window);
