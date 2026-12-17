/* ==========================================================================
   문서 자동화 · design.js
   60종 PPT 디자인 팩을 화면(CSS 변수)과 .pptx(테마) 양쪽에 같은 값으로 먹인다.
   · 팩 데이터: js/design-packs.js (design-diversity catalog v2 · MIT)
   · 미리보기 = CSS 변수, 내려받기 = js/pptx.js 가 같은 토큰을 읽는다
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});

  var DATA = global.ATC_DESIGN_PACKS || { packs: [], groups: [], default: null };
  var byId = {};
  (DATA.packs || []).forEach(function (p) { byId[p.id] = p; });

  /* 옛 화면(네이비 브리핑)을 팩으로 표현한 기본값 — 데이터가 없을 때도 깨지지 않게 */
  var LEGACY = {
    id: 'legacy-navy',
    name: '네이비 브리핑',
    family: 'legacy',
    group: 'exec',
    summary: '기본 제공 디자인',
    axes: {},
    slides: 20,
    mode: 'dark',
    palette: {
      bg: 'FFFFFF', bgGrad: null, ink: '111827', inkSoft: '64748B',
      surface: 'F5F7FB', band: 'F5F7FB', border: 'E2E8F0',
      accent: '2F5BD7', accent2: 'A9812F', accentText: '2F5BD7', accentSoft: 'EEF2FE',
      onAccent: 'FFFFFF', onDark: 'FFFFFF'
    },
    font: { head: 'sans', body: 'sans', label: 'Segoe UI · 맑은 고딕' },
    style: { cover: 'ink', chrome: 'bar', tableHead: 'accent', rounded: false, radius: 0 },
    darkCover: '0E1A2C',
    thumb: '',
    recommended: false,
    tier: 'standard'
  };
  /* 어두운 표지 전용 바탕: 팩 bg 가 밝아도 표지는 진하게 */
  LEGACY.darkCover = '0E1A2C';

  function list() { return DATA.packs || []; }
  function groups() { return DATA.groups || []; }
  function get(id) { return byId[id] || null; }
  function defaultId() {
    var d = DATA['default'];
    if (d && byId[d]) return d;
    var rec = (DATA.packs || []).filter(function (p) { return p.recommended; })[0];
    return rec ? rec.id : (DATA.packs && DATA.packs[0] ? DATA.packs[0].id : null);
  }
  /** state.pptDesign → 팩 객체 (없거나 잘못된 id 면 기본 추천) */
  function current(state) {
    var id = state && state.pptDesign;
    return byId[id] || byId[defaultId()] || LEGACY;
  }

  /* ------------------------------------------------------------- 색 유틸 */
  function rgb(h) {
    h = String(h || '000000').replace('#', '');
    return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
  }
  function lum(h) {
    var c = rgb(h).map(function (v) {
      v = v / 255;
      return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
    });
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2];
  }
  function contrast(a, b) {
    var la = lum(a), lb = lum(b);
    return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
  }
  function mix(a, b, t) {
    var A = rgb(a), B = rgb(b);
    return [0, 1, 2].map(function (i) {
      return ('0' + Math.round(A[i] + (B[i] - A[i]) * t).toString(16)).slice(-2);
    }).join('').toUpperCase();
  }
  /** bg 위에서 읽히는 글자색 (PPT 표지 위 텍스트 등) */
  function on(bg) {
    return contrast('FFFFFF', bg) >= contrast('111111', bg) ? 'FFFFFF' : '111111';
  }

  /* ---------------------------------------------------------- 웹 폰트 스택 */
  var WEB_FONT = {
    serif: "Georgia, 'Times New Roman', 'Noto Serif KR', 'Nanum Myeongjo', '바탕', Batang, serif",
    mono: "'IBM Plex Mono', 'D2Coding', 'Consolas', 'Courier New', ui-monospace, monospace",
    display: "'Archivo Black', 'Arial Black', 'Segoe UI Black', 'Segoe UI', '맑은 고딕', system-ui, sans-serif",
    sans: "'Pretendard', 'Segoe UI', system-ui, '맑은 고딕', 'Malgun Gothic', 'Noto Sans KR', sans-serif"
  };
  /* PowerPoint 서체: 이 PC에 거의 다 있는 서체로 근사한다(임베드는 하지 않음) */
  var PPT_FONT = {
    serif: { latin: 'Georgia', ea: '바탕' },
    mono: { latin: 'Consolas', ea: '맑은 고딕' },
    display: { latin: 'Arial Black', ea: '맑은 고딕' },
    sans: { latin: 'Segoe UI', ea: '맑은 고딕' }
  };

  function webFont(kind) { return WEB_FONT[kind] || WEB_FONT.sans; }
  function pptFont(kind) { return PPT_FONT[kind] || PPT_FONT.sans; }

  /** 표지·마무리 바탕/글자색 — pptx.js 의 coverBg() 와 같은 규칙 */
  function coverTone(pack) {
    var p = (pack && pack.palette) || LEGACY.palette;
    var s = (pack && pack.style) || LEGACY.style;
    var bg = p.bg, ink = p.ink;
    var isDark = lum(bg) < 0.42;
    if (s.cover === 'grad' && p.bgGrad) {
      var gAccent = [p.accent, p.accent2].filter(function (c) { return contrast(c, p.bgGrad[0]) >= 2.2; })[0];
      return { bg: p.bgGrad[0], grad: p.bgGrad, ink: on(p.bgGrad[0]), accent: gAccent || mix(p.bgGrad[0], 'FFFFFF', 0.62) };
    }
    if (s.cover === 'ink') {
      var darkCover = isDark ? bg : mix(ink, bg, 0.06);
      return { bg: darkCover, grad: null, ink: on(darkCover), accent: p.accent };
    }
    return { bg: bg, grad: null, ink: ink, accent: p.accent };
  }

  /** 미리보기용 CSS 변수 문자열 */
  function cssVars(pack) {
    var p = (pack && pack.palette) || LEGACY.palette;
    var s = (pack && pack.style) || LEGACY.style;
    var tone = coverTone(pack);
    var vars = {
      '--pk-bg': '#' + p.bg,
      '--pk-ink': '#' + p.ink,
      '--pk-ink-soft': '#' + p.inkSoft,
      '--pk-surface': '#' + p.surface,
      '--pk-band': '#' + p.band,
      '--pk-border': '#' + p.border,
      '--pk-accent': '#' + p.accent,
      '--pk-accent2': '#' + p.accent2,
      '--pk-accent-text': '#' + p.accentText,
      '--pk-accent-soft': '#' + p.accentSoft,
      '--pk-on-accent': '#' + p.onAccent,
      '--pk-on-dark': '#' + p.onDark,
      '--pk-head': webFont((pack && pack.font && pack.font.head) || 'sans'),
      '--pk-body': webFont((pack && pack.font && pack.font.body) || 'sans'),
      '--pk-radius': (s.rounded ? Math.max(4, Math.round((s.radius || 0.05) * 200)).toString() + 'px' : '2px'),
      '--pk-cover-bg': '#' + tone.bg,
      '--pk-cover-ink': '#' + tone.ink,
      '--pk-cover-accent': '#' + (contrast(tone.accent, tone.bg) < 1.8 ? p.accent2 : tone.accent),
      '--pk-bg-grad': tone.grad ? ('linear-gradient(120deg, #' + tone.grad[0] + ' 0%, #' + tone.grad[1] + ' 100%)') : 'none'
    };
    return Object.keys(vars).map(function (k) { return k + ':' + vars[k]; }).join(';');
  }

  /* 추천 필터 · 검색 · 카테고리 */
  function filtered(opts) {
    opts = opts || {};
    var q = String(opts.q || '').trim().toLowerCase();
    var g = opts.group || 'all';
    return list().filter(function (p) {
      if (g === 'rec' && !p.recommended) return false;
      if (g !== 'all' && g !== 'rec' && p.group !== g) return false;
      if (!q) return true;
      var hay = [p.name, p.id, p.summary, p.family, (p.font && p.font.label) || '',
        (p.axes && (p.axes.color + ' ' + p.axes.type + ' ' + p.axes.layout)) || '', p.mode].join(' ').toLowerCase();
      return hay.indexOf(q) >= 0;
    });
  }
  function groupLabel(id) {
    var g = groups().filter(function (x) { return x.id === id; })[0];
    return g ? g.label : id;
  }

  ATC.design = {
    LEGACY: LEGACY,
    list: list,
    groups: groups,
    get: get,
    current: current,
    defaultId: defaultId,
    filtered: filtered,
    groupLabel: groupLabel,
    cssVars: cssVars,
    coverTone: coverTone,
    webFont: webFont,
    pptFont: pptFont,
    on: on,
    mix: mix,
    contrast: contrast,
    lum: lum,
    meta: DATA
  };
})(typeof window !== 'undefined' ? window : globalThis);
