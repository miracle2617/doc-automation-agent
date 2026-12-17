/* ==========================================================================
   문서 자동화 · formula.js
   엑셀 수식 엔진 — 해석(토큰·구문 트리) · 계산 · 파일 저장용 변환
   · 기본 함수부터 XLOOKUP·FILTER·UNIQUE·SORT·LET·LAMBDA·SUMIFS·IRR 까지 계산한다.
   · 계산값은 .xlsx 에 캐시로 넣어, 엑셀이 아닌 뷰어(미리보기·모바일)에서도 값이 보인다.
   · 엑셀 2010 이후 함수는 파일에 `_xlfn.` 접두어를 붙여 저장해야 #NAME? 이 나지 않는다.
     동적 배열(FILTER·SORT·UNIQUE·SEQUENCE …)은 셀 메타데이터(cm=1)와 함께 저장한다.
   · 계산할 수 없는 함수는 오류를 숨기지 않고 '미검증'으로 돌려준다(엑셀이 열 때 다시 계산).
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});

  /* ------------------------------------------------------------ 값 형식 */
  function Err(code) { this.err = code; }
  Err.prototype.toString = function () { return this.err; };
  var E = {
    NA: new Err('#N/A'), VALUE: new Err('#VALUE!'), REF: new Err('#REF!'), DIV0: new Err('#DIV/0!'),
    NUM: new Err('#NUM!'), NAME: new Err('#NAME?'), NULL: new Err('#NULL!'), SPILL: new Err('#SPILL!'),
    CALC: new Err('#CALC!')
  };
  function errOf(code) {
    var k = Object.keys(E).filter(function (x) { return E[x].err === code; })[0];
    return k ? E[k] : new Err(code);
  }
  function isErr(v) { return v instanceof Err; }

  /* 엔진이 모르는 함수 — 값 대신 '미지원'으로 표시해 둔다 */
  function Unsupported(name) { this.name = name; }

  function Mat(rows) { this.rows = rows; }
  Mat.prototype.h = function () { return this.rows.length; };
  Mat.prototype.w = function () { return this.rows.length ? this.rows[0].length : 0; };
  function isMat(v) { return v instanceof Mat; }

  function Ref(sheet, r1, c1, r2, c2) {
    this.sheet = sheet;
    this.r1 = Math.min(r1, r2); this.c1 = Math.min(c1, c2);
    this.r2 = Math.max(r1, r2); this.c2 = Math.max(c1, c2);
  }
  Ref.prototype.h = function () { return this.r2 - this.r1 + 1; };
  Ref.prototype.w = function () { return this.c2 - this.c1 + 1; };
  function isRef(v) { return v instanceof Ref; }

  function Lambda(params, body, env) { this.params = params; this.body = body; this.env = env; }
  function isLambda(v) { return v instanceof Lambda; }

  /* ------------------------------------------------------------ 주소 */
  function colToNum(letters) {
    var n = 0;
    letters = letters.toUpperCase();
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }
  function numToCol(n) {
    var s = '';
    n += 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function a1(r, c) { return numToCol(c) + (r + 1); }
  function parseA1(text) {
    var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(text).trim());
    if (!m) return null;
    return { r: Number(m[2]) - 1, c: colToNum(m[1]) };
  }
  function parseRange(text) {
    var t = String(text).trim();
    var sheet = null;
    var bang = t.lastIndexOf('!');
    if (bang > 0) {
      sheet = t.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
      t = t.slice(bang + 1);
    }
    var parts = t.split(':');
    var p1 = parseA1(parts[0]);
    var p2 = parts[1] ? parseA1(parts[1]) : p1;
    if (!p1 || !p2) return null;
    return { sheet: sheet, r1: Math.min(p1.r, p2.r), c1: Math.min(p1.c, p2.c), r2: Math.max(p1.r, p2.r), c2: Math.max(p1.c, p2.c) };
  }

  /* ------------------------------------------------------------ 토큰 */
  var ERR_LIT = /^#(N\/A|REF!|DIV\/0!|VALUE!|NUM!|NAME\?|NULL!|SPILL!|CALC!|GETTING_DATA)/i;
  var ID_CH = 'A-Za-z0-9_.\\\\\u00C0-\uFFEF';
  var SHEET_RE = new RegExp('^([A-Za-z_\u00C0-\uFFEF][' + ID_CH + ' ]*?)!');
  var CELL_RE = /^\$?[A-Za-z]{1,3}\$?\d+/;
  var COLRANGE_RE = /^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![A-Za-z0-9_(])/;
  var ROWRANGE_RE = /^\$?\d+:\$?\d+(?![0-9.])/;
  var IDENT_RE = new RegExp('^[A-Za-z_\\\\\u00C0-\uFFEF][' + ID_CH + ']*');

  function tokenize(src) {
    var s = String(src);
    var i = 0, out = [];
    function prevIsOperand() {
      var p = out[out.length - 1];
      if (!p) return false;
      return p.t === 'num' || p.t === 'str' || p.t === 'bool' || p.t === 'ref' || p.t === 'err' ||
        p.t === 'name' || p.t === 'arr' || (p.t === 'op' && (p.v === ')' || p.v === '%' || p.v === '#'));
    }
    function refToken(sheet, rest) {
      var m;
      if ((m = COLRANGE_RE.exec(rest))) return { len: m[0].length, tok: { t: 'ref', sheet: sheet, kind: 'col', text: m[0] } };
      if ((m = ROWRANGE_RE.exec(rest))) return { len: m[0].length, tok: { t: 'ref', sheet: sheet, kind: 'row', text: m[0] } };
      if ((m = CELL_RE.exec(rest))) {
        var after = rest.charAt(m[0].length);
        if (after === '(' || /[A-Za-z0-9_]/.test(after)) return null;
        var len = m[0].length;
        var m2 = /^:(\$?[A-Za-z]{1,3}\$?\d+)/.exec(rest.slice(len));
        if (m2 && !/[A-Za-z0-9_(]/.test(rest.charAt(len + m2[0].length))) len += m2[0].length;
        return { len: len, tok: { t: 'ref', sheet: sheet, kind: 'cell', text: rest.slice(0, len) } };
      }
      return null;
    }
    while (i < s.length) {
      var ch = s.charAt(i);
      var rest = s.slice(i);
      if (/\s/.test(ch)) { i++; continue; }
      if (ch === '"') {
        var j = i + 1, str = '';
        while (j < s.length) {
          if (s.charAt(j) === '"') {
            if (s.charAt(j + 1) === '"') { str += '"'; j += 2; continue; }
            break;
          }
          str += s.charAt(j); j++;
        }
        if (j >= s.length) throw new SyntaxError('따옴표가 닫히지 않았습니다');
        out.push({ t: 'str', v: str });
        i = j + 1; continue;
      }
      if (ch === '#') {
        if (prevIsOperand() && out[out.length - 1].t === 'ref') { out.push({ t: 'op', v: '#' }); i++; continue; }
        var em = ERR_LIT.exec(rest);
        if (em) { out.push({ t: 'err', v: em[0].toUpperCase() }); i += em[0].length; continue; }
        throw new SyntaxError('알 수 없는 오류 값: ' + rest.slice(0, 8));
      }
      if (ch === '{') {
        var k = i + 1, depth = 0, buf = '';
        while (k < s.length && (s.charAt(k) !== '}' || depth)) {
          if (s.charAt(k) === '"') {
            var q = k + 1;
            while (q < s.length && !(s.charAt(q) === '"' && s.charAt(q + 1) !== '"')) q += s.charAt(q) === '"' ? 2 : 1;
            buf += s.slice(k, q + 1); k = q + 1; continue;
          }
          buf += s.charAt(k); k++;
        }
        out.push({ t: 'arr', v: parseArrayConst(buf), text: '{' + buf + '}' });
        i = k + 1; continue;
      }
      if (ch === "'") {
        var e = i + 1, name = '';
        while (e < s.length) {
          if (s.charAt(e) === "'") { if (s.charAt(e + 1) === "'") { name += "'"; e += 2; continue; } break; }
          name += s.charAt(e); e++;
        }
        if (s.charAt(e + 1) !== '!') throw new SyntaxError('시트 이름 뒤에 ! 가 없습니다');
        var rt = refToken(name, s.slice(e + 2));
        if (!rt) throw new SyntaxError('시트 참조가 잘못되었습니다');
        out.push(rt.tok); i = e + 2 + rt.len; continue;
      }
      if (/[0-9.]/.test(ch)) {
        if (!prevIsOperand()) {
          var rr = ROWRANGE_RE.exec(rest);
          if (rr) { out.push({ t: 'ref', sheet: null, kind: 'row', text: rr[0] }); i += rr[0].length; continue; }
        }
        var nm = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(rest);
        if (nm) { out.push({ t: 'num', v: Number(nm[0]), text: nm[0] }); i += nm[0].length; continue; }
      }
      if (ch === '$' || /[A-Za-z_\\\u00C0-\uFFEF]/.test(ch)) {
        var sm = SHEET_RE.exec(rest);
        if (sm) {
          var rt2 = refToken(sm[1], rest.slice(sm[0].length));
          if (rt2) { out.push(rt2.tok); i += sm[0].length + rt2.len; continue; }
        }
        var rt3 = refToken(null, rest);
        if (rt3) { out.push(rt3.tok); i += rt3.len; continue; }
        var im = IDENT_RE.exec(rest);
        if (im) {
          var word = im[0];
          var next = s.charAt(i + word.length);
          if (/^(TRUE|FALSE)$/i.test(word) && next !== '(') out.push({ t: 'bool', v: /^TRUE$/i.test(word) });
          else out.push({ t: next === '(' ? 'fn' : 'name', v: word });
          i += word.length; continue;
        }
      }
      var two = rest.slice(0, 2);
      if (two === '<=' || two === '>=' || two === '<>') { out.push({ t: 'op', v: two }); i += 2; continue; }
      if ('+-*/^&=<>%(),;:@'.indexOf(ch) >= 0) { out.push({ t: 'op', v: ch === ';' ? ',' : ch }); i++; continue; }
      throw new SyntaxError('해석할 수 없는 글자: ' + ch);
    }
    return out;
  }

  function parseArrayConst(body) {
    return splitTop(body, ';').map(function (row) {
      return splitTop(row, ',').map(function (cell) {
        var t = cell.trim();
        if (/^".*"$/.test(t)) return t.slice(1, -1).replace(/""/g, '"');
        if (/^(TRUE|FALSE)$/i.test(t)) return /^TRUE$/i.test(t);
        if (/^#/.test(t)) return errOf(t.toUpperCase());
        var n = Number(t);
        return isFinite(n) ? n : t;
      });
    });
  }
  function splitTop(s, sep) {
    var out = [], buf = '', inQ = false;
    for (var i = 0; i < s.length; i++) {
      var ch = s.charAt(i);
      if (ch === '"') inQ = !inQ;
      if (ch === sep && !inQ) { out.push(buf); buf = ''; continue; }
      buf += ch;
    }
    out.push(buf);
    return out;
  }

  /* ------------------------------------------------------------ 구문 트리 */
  var BIN = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5, ':': 8 };

  function parse(src) {
    var text = String(src || '').trim();
    if (text.charAt(0) === '=') text = text.slice(1);
    var toks = tokenize(text);
    var p = 0;
    function peek() { return toks[p]; }
    function next() { return toks[p++]; }
    function expectOp(v) {
      var t = next();
      if (!t || t.t !== 'op' || t.v !== v) throw new SyntaxError('"' + v + '" 가 필요합니다');
    }
    function parseExpr(minPrec) {
      var left = parseUnary();
      for (;;) {
        var t = peek();
        if (!t || t.t !== 'op' || !BIN[t.v] || BIN[t.v] < minPrec) break;
        var op = t.v;
        next();
        var right = parseExpr(op === '^' ? BIN[op] : BIN[op] + 1);
        left = { t: 'bin', op: op, a: left, b: right };
      }
      return left;
    }
    function parseUnary() {
      var t = peek();
      if (t && t.t === 'op' && (t.v === '-' || t.v === '+')) {
        next();
        return { t: 'un', op: t.v, a: parseUnary() };
      }
      if (t && t.t === 'op' && t.v === '@') { next(); return parseUnary(); }
      return parsePostfix();
    }
    function parsePostfix() {
      var node = parsePrimary();
      for (;;) {
        var t = peek();
        if (t && t.t === 'op' && t.v === '%') { next(); node = { t: 'pct', a: node }; continue; }
        if (t && t.t === 'op' && t.v === '#') { next(); node = { t: 'spill', a: node }; continue; }
        if (t && t.t === 'op' && t.v === '(' && (node.t === 'fn' || node.t === 'paren')) {
          next();
          node = { t: 'call', callee: node, args: parseArgs() };
          continue;
        }
        break;
      }
      return node;
    }
    function parseArgs() {
      var args = [];
      if (peek() && peek().t === 'op' && peek().v === ')') { next(); return args; }
      for (;;) {
        var t = peek();
        if (t && t.t === 'op' && (t.v === ',' || t.v === ')')) args.push({ t: 'missing' });
        else args.push(parseExpr(1));
        var sep = next();
        if (!sep || sep.t !== 'op') throw new SyntaxError('괄호가 닫히지 않았습니다');
        if (sep.v === ')') break;
        if (sep.v !== ',') throw new SyntaxError('인수 구분이 잘못되었습니다');
      }
      return args;
    }
    function parsePrimary() {
      var t = next();
      if (!t) throw new SyntaxError('수식이 끝나지 않았습니다');
      if (t.t === 'num') return { t: 'num', v: t.v, text: t.text };
      if (t.t === 'str') return { t: 'str', v: t.v };
      if (t.t === 'bool') return { t: 'bool', v: t.v };
      if (t.t === 'err') return { t: 'err', v: t.v };
      if (t.t === 'arr') return { t: 'arr', v: t.v, text: t.text };
      if (t.t === 'ref') return { t: 'ref', sheet: t.sheet, kind: t.kind, text: t.text };
      if (t.t === 'name') return { t: 'name', v: t.v };
      if (t.t === 'fn') {
        expectOp('(');
        return { t: 'fn', name: t.v, args: parseArgs() };
      }
      if (t.t === 'op' && t.v === '(') {
        var inner = parseExpr(1);
        expectOp(')');
        return { t: 'paren', a: inner };
      }
      throw new SyntaxError('예상하지 못한 기호: ' + (t.v || t.t));
    }
    var ast = parseExpr(1);
    if (p < toks.length) throw new SyntaxError('수식 끝에 남는 기호가 있습니다: ' + (toks[p].v || toks[p].t));
    return ast;
  }

  /* ---------------------------------------------- 파일 저장용 수식 문자열 */
  /* 엑셀 2010 이후 함수는 _xlfn. 을 붙여야 엑셀이 인식한다 (OOXML 저장 규칙) */
  var XLFN = ('ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR ' +
    'BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T ' +
    'COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE ' +
    'FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE ' +
    'GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV ' +
    'MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC ' +
    'PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE ' +
    'SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRIMRANGE UNICHAR UNICODE ' +
    'UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEIBULL.DIST WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ANCHORARRAY PERCENTOF').split(' ');
  var XLWS = { FILTER: 1, SORT: 1 };
  var XLFN_SET = {};
  XLFN.forEach(function (n) { XLFN_SET[n] = 1; });
  /* 결과가 여러 칸으로 퍼지는(동적 배열) 함수 */
  var DYNAMIC = ('FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY TAKE DROP CHOOSECOLS CHOOSEROWS VSTACK HSTACK TOCOL TOROW WRAPROWS WRAPCOLS ' +
    'TEXTSPLIT EXPAND MAKEARRAY MAP BYROW BYCOL SCAN TRANSPOSE MUNIT GROUPBY PIVOTBY').split(' ');
  var DYNAMIC_SET = {};
  DYNAMIC.forEach(function (n) { DYNAMIC_SET[n] = 1; });

  function bareName(name) {
    return String(name).replace(/^_xlfn\._xlws\./i, '').replace(/^_xlfn\./i, '').replace(/^_xlws\./i, '').toUpperCase();
  }

  function sheetRefText(sheet) {
    if (sheet === null || sheet === undefined) return '';
    if (/^[A-Za-z_][A-Za-z0-9_]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet)) return sheet + '!';
    return "'" + String(sheet).replace(/'/g, "''") + "'!";
  }

  function serialize(node, opts, scope) {
    opts = opts || {};
    scope = scope || {};
    function S(n, sc) { return serialize(n, opts, sc || scope); }
    switch (node.t) {
      case 'num': return node.text || String(node.v);
      case 'str': return '"' + String(node.v).replace(/"/g, '""') + '"';
      case 'bool': return node.v ? 'TRUE' : 'FALSE';
      case 'err': return node.v;
      case 'arr': return node.text;
      case 'missing': return '';
      case 'ref': return sheetRefText(node.sheet) + node.text;
      case 'name': {
        var nm = node.v;
        if (opts.file && scope[nm.toUpperCase()]) return '_xlpm.' + nm;
        return nm;
      }
      case 'paren': return '(' + S(node.a) + ')';
      case 'pct': return S(node.a) + '%';
      case 'spill': return opts.file ? '_xlfn.ANCHORARRAY(' + S(node.a) + ')' : S(node.a) + '#';
      case 'un': return node.op + S(node.a);
      case 'bin': return S(node.a) + node.op + S(node.b);
      case 'call': return S(node.callee) + '(' + node.args.map(function (a) { return S(a); }).join(',') + ')';
      case 'fn': {
        var bare = bareName(node.name);
        var callName = node.name;
        if (scope[String(node.name).toUpperCase()]) callName = opts.file ? '_xlpm.' + node.name : node.name;
        else if (opts.file) {
          if (XLWS[bare]) callName = '_xlfn._xlws.' + bare;
          else if (XLFN_SET[bare]) callName = '_xlfn.' + bare;
          else callName = bare;
        } else callName = bare;
        if (bare === 'LET' || bare === 'LAMBDA') {
          var inner = Object.assign({}, scope);
          var parts = [];
          node.args.forEach(function (a, idx) {
            var isLast = idx === node.args.length - 1;
            var isParam = bare === 'LAMBDA' ? !isLast : (idx % 2 === 0 && !isLast);
            if (isParam && a.t === 'name') {
              inner[a.v.toUpperCase()] = 1;
              parts.push(opts.file ? '_xlpm.' + a.v : a.v);
            } else parts.push(serialize(a, opts, inner));
          });
          return callName + '(' + parts.join(',') + ')';
        }
        return callName + '(' + node.args.map(function (a) { return S(a); }).join(',') + ')';
      }
    }
    return '';
  }

  /* 파일에 넣을 수식 — 앞의 '=' 없이, _xlfn 접두어를 붙여서 */
  function toFile(formula) {
    return serialize(parse(formula), { file: true });
  }

  function usesDynamic(node) {
    var found = false;
    (function walk(n) {
      if (!n || found) return;
      if (n.t === 'fn' && DYNAMIC_SET[bareName(n.name)]) { found = true; return; }
      if (n.t === 'spill') { found = true; return; }
      ['a', 'b', 'callee'].forEach(function (k) { if (n[k]) walk(n[k]); });
      (n.args || []).forEach(walk);
    })(node);
    return found;
  }

  function functionsIn(node) {
    var out = {};
    (function walk(n) {
      if (!n) return;
      if (n.t === 'fn') out[bareName(n.name)] = 1;
      ['a', 'b', 'callee'].forEach(function (k) { if (n[k]) walk(n[k]); });
      (n.args || []).forEach(walk);
    })(node);
    return Object.keys(out);
  }

  /* ------------------------------------------------------------ 강제 변환 */
  var EPOCH = Date.UTC(1899, 11, 30);
  function dateToSerial(d) { return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EPOCH) / 86400000); }
  function ymdToSerial(y, m, d) { return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000); }
  function serialToDate(n) { return new Date(EPOCH + Math.floor(n) * 86400000); }
  function parseDateText(t) {
    var m = /^\s*(\d{4})[-./년\s]+(\d{1,2})[-./월\s]+(\d{1,2})\s*일?\s*$/.exec(t);
    if (m) return ymdToSerial(Number(m[1]), Number(m[2]), Number(m[3]));
    return null;
  }

  function scalar(v) {
    if (isRef(v)) v = deref(v);
    if (isMat(v)) v = v.rows.length && v.rows[0].length ? v.rows[0][0] : null;
    return v;
  }
  function toNum(v) {
    v = scalar(v);
    if (isErr(v)) throw v;
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (isLambda(v)) throw E.CALC;
    var t = String(v).trim().replace(/,/g, '');
    if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?%$/.test(t)) return Number(t.slice(0, -1)) / 100;
    if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return Number(t);
    var ds = parseDateText(t);
    if (ds !== null) return ds;
    throw E.VALUE;
  }
  function toStr(v) {
    v = scalar(v);
    if (isErr(v)) throw v;
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return numText(v);
    return String(v);
  }
  function numText(n) {
    if (!isFinite(n)) return '#NUM!';
    if (Number.isInteger(n)) return String(n);
    return String(Number(n.toPrecision(15)));
  }
  function toBool(v) {
    v = scalar(v);
    if (isErr(v)) throw v;
    if (typeof v === 'boolean') return v;
    if (v === null || v === undefined || v === '') return false;
    if (typeof v === 'number') return v !== 0;
    var t = String(v).toUpperCase();
    if (t === 'TRUE') return true;
    if (t === 'FALSE') return false;
    throw E.VALUE;
  }

  /* ------------------------------------------------------------ 통합 문서 */
  /* sheets: [{ name, cells: { 'A1': value | {f:'=…'} } }] */
  function Book(sheets) {
    var self = this;
    this.sheets = {};
    this.order = [];
    (sheets || []).forEach(function (sh) {
      var key = String(sh.name).toUpperCase();
      var data = { name: sh.name, cells: {}, maxR: 0, maxC: 0 };
      Object.keys(sh.cells || {}).forEach(function (addr) {
        var p = parseA1(addr);
        if (!p) return;
        var raw = sh.cells[addr];
        var cell = {};
        if (raw && typeof raw === 'object' && raw.f) cell.f = String(raw.f).replace(/^=/, '');
        else if (typeof raw === 'string' && /^=./.test(raw)) cell.f = raw.slice(1);
        else cell.v = raw && typeof raw === 'object' && 'v' in raw ? raw.v : raw;
        data.cells[p.r + ',' + p.c] = cell;
        data.maxR = Math.max(data.maxR, p.r);
        data.maxC = Math.max(data.maxC, p.c);
      });
      self.sheets[key] = data;
      self.order.push(key);
    });
    this.spills = {};      /* 'SHEET|r,c' → { anchor, value } */
    this.anchors = {};     /* 'SHEET|r,c' → { h, w } */
    this.memo = {};
    this.stack = {};
  }
  Book.prototype.sheet = function (name) {
    if (name === null || name === undefined) return null;
    return this.sheets[String(name).toUpperCase()] || null;
  };
  Book.prototype.cellValue = function (sheetName, r, c) {
    var sh = this.sheet(sheetName);
    if (!sh) throw E.REF;
    var key = r + ',' + c;
    var cell = sh.cells[key];
    var id = sh.name.toUpperCase() + '|' + key;
    if (!cell) {
      var sp = this.spills[id];
      return sp ? sp.value : null;
    }
    if (cell.f === undefined) return cell.v === undefined ? null : cell.v;
    var res = this.evalCell(sh, r, c);
    if (isMat(res)) return res.rows[0][0];
    return res;
  };
  Book.prototype.evalCell = function (sh, r, c) {
    var id = sh.name.toUpperCase() + '|' + r + ',' + c;
    if (id in this.memo) return this.memo[id];
    if (this.stack[id]) return E.CALC;      /* 순환 참조 */
    this.stack[id] = true;
    var cell = sh.cells[r + ',' + c];
    var out;
    var ctx = { book: this, sheet: sh.name, row: r, col: c, env: {}, lifted: false, unsupported: [] };
    try {
      if (!cell.ast) cell.ast = parse(cell.f);
      out = evaluate(cell.ast, ctx);
      if (isRef(out)) out = deref(out);
      if (isLambda(out)) out = E.CALC;
      if (isMat(out) && out.h() === 1 && out.w() === 1) out = out.rows[0][0];
    } catch (e) {
      if (isErr(e)) out = e;
      else if (e instanceof Unsupported) { out = null; ctx.unsupported.push(e.name); }
      else if (e instanceof SyntaxError) { out = E.NAME; cell.syntax = e.message; }
      else { out = E.VALUE; cell.crash = String(e && e.message || e); }
    }
    cell.lifted = ctx.lifted;
    cell.unsupported = ctx.unsupported;
    delete this.stack[id];
    this.memo[id] = out;
    return out;
  };
  /* 전체 계산 — 퍼지는 결과(스필)가 다른 셀에 영향을 주므로 두 번 돈다 */
  Book.prototype.recalc = function () {
    var self = this;
    function snap(m) {
      return JSON.stringify(Object.keys(m).sort().map(function (k) { var v = m[k].value; return [k, isErr(v) ? v.err : v]; }));
    }
    /* 스필이 다른 스필을 참조하면 값이 한 단계씩 늦게 채워지므로, 키와 값이 모두 안정될 때까지 반복 */
    for (var pass = 0; pass < 8; pass++) {
      var before = snap(self.spills);
      self.memo = {};
      var nextSpills = {}, nextAnchors = {};
      self.order.forEach(function (key) {
        var sh = self.sheets[key];
        Object.keys(sh.cells).forEach(function (k) {
          var cell = sh.cells[k];
          if (cell.f === undefined) return;
          var rc = k.split(',').map(Number);
          var res = self.evalCell(sh, rc[0], rc[1]);
          if (!isMat(res)) return;
          var h = res.h(), w = res.w();
          /* 퍼질 자리에 값이 있으면 #SPILL! */
          var blocked = false;
          for (var i = 0; i < h && !blocked; i++) {
            for (var j = 0; j < w; j++) {
              if (i === 0 && j === 0) continue;
              if (sh.cells[(rc[0] + i) + ',' + (rc[1] + j)]) { blocked = true; break; }
            }
          }
          if (blocked) { self.memo[key + '|' + k] = E.SPILL; cell.spillBlocked = true; return; }
          nextAnchors[key + '|' + k] = { h: h, w: w };
          for (var a = 0; a < h; a++) {
            for (var b = 0; b < w; b++) {
              if (a === 0 && b === 0) continue;
              nextSpills[key + '|' + (rc[0] + a) + ',' + (rc[1] + b)] = { anchor: k, value: res.rows[a][b] };
            }
          }
        });
      });
      self.spills = nextSpills;
      self.anchors = nextAnchors;
      if (snap(nextSpills) === before && pass > 0) break;
    }
    return this;
  };
  Book.prototype.result = function (sheetName, addr) {
    var p = parseA1(addr);
    var sh = this.sheet(sheetName);
    if (!p || !sh) return null;
    var key = p.r + ',' + p.c;
    var id = sh.name.toUpperCase() + '|' + key;
    var out;
    if (id in this.memo) out = this.memo[id];
    else if (this.spills[id]) out = this.spills[id].value;
    else {
      var cell = sh.cells[key];
      out = cell ? (cell.f !== undefined ? this.evalCell(sh, p.r, p.c) : cell.v) : null;
    }
    if (isMat(out)) out = out.rows[0][0];
    return out;
  };

  /* ------------------------------------------------------------ 참조 → 값 */
  var CUR_BOOK = null;
  function deref(ref) {
    var book = ref.book || CUR_BOOK;
    var rows = [];
    for (var r = ref.r1; r <= ref.r2; r++) {
      var line = [];
      for (var c = ref.c1; c <= ref.c2; c++) line.push(book.cellValue(ref.sheet, r, c));
      rows.push(line);
    }
    return new Mat(rows);
  }
  function asMat(v) {
    if (isRef(v)) return deref(v);
    if (isMat(v)) return v;
    return new Mat([[v]]);
  }
  function flat(v) {
    var m = asMat(v), out = [];
    m.rows.forEach(function (row) { row.forEach(function (x) { out.push(x); }); });
    return out;
  }

  function refFromNode(node, ctx) {
    var sheet = node.sheet || ctx.sheet;
    var sh = ctx.book.sheet(sheet);
    if (!sh) throw E.REF;
    var t = node.text.replace(/\$/g, '');
    var ref;
    if (node.kind === 'col') {
      var cs = t.split(':');
      ref = new Ref(sh.name, 0, colToNum(cs[0]), Math.max(sh.maxR, 0), colToNum(cs[1]));
    } else if (node.kind === 'row') {
      var rs = t.split(':');
      ref = new Ref(sh.name, Number(rs[0]) - 1, 0, Number(rs[1]) - 1, Math.max(sh.maxC, 0));
    } else {
      var pr = parseRange(t);
      ref = new Ref(sh.name, pr.r1, pr.c1, pr.r2, pr.c2);
    }
    ref.book = ctx.book;
    return ref;
  }

  /* ------------------------------------------------------------ 배열 확장 */
  function broadcast(a, b, fn, ctx) {
    var A = isRef(a) ? deref(a) : a, B = isRef(b) ? deref(b) : b;
    if (!isMat(A) && !isMat(B)) return fn(A, B);
    if (ctx) ctx.lifted = true;
    var MA = asMat(A), MB = asMat(B);
    var h = Math.max(MA.h(), MB.h()), w = Math.max(MA.w(), MB.w());
    var rows = [];
    for (var i = 0; i < h; i++) {
      var line = [];
      for (var j = 0; j < w; j++) {
        var x = pick(MA, i, j), y = pick(MB, i, j);
        if (x === undefined || y === undefined) { line.push(E.NA); continue; }
        try { line.push(fn(x, y)); } catch (e) { if (isErr(e)) line.push(e); else throw e; }
      }
      rows.push(line);
    }
    return new Mat(rows);
  }
  function pick(M, i, j) {
    var h = M.h(), w = M.w();
    var ii = h === 1 ? 0 : i, jj = w === 1 ? 0 : j;
    if (ii >= h || jj >= w) return undefined;
    return M.rows[ii][jj];
  }
  function mapMat(v, fn, ctx) {
    var M = isRef(v) ? deref(v) : v;
    if (!isMat(M)) return fn(M);
    if (ctx) ctx.lifted = true;
    return new Mat(M.rows.map(function (row) {
      return row.map(function (x) { try { return fn(x); } catch (e) { if (isErr(e)) return e; throw e; } });
    }));
  }

  /* ------------------------------------------------------------ 비교 */
  function typeRank(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === 'number') return 1;
    if (typeof v === 'string') return 2;
    if (typeof v === 'boolean') return 3;
    return 4;
  }
  function compare(a, b) {
    if (isErr(a)) throw a;
    if (isErr(b)) throw b;
    if (a === null || a === undefined) a = typeof b === 'string' ? '' : (typeof b === 'boolean' ? false : 0);
    if (b === null || b === undefined) b = typeof a === 'string' ? '' : (typeof a === 'boolean' ? false : 0);
    var ta = typeRank(a), tb = typeRank(b);
    if (ta !== tb) return ta < tb ? -1 : 1;
    if (ta === 2) {
      var x = a.toLowerCase(), y = b.toLowerCase();
      return x < y ? -1 : x > y ? 1 : 0;
    }
    if (ta === 3) return a === b ? 0 : (a ? 1 : -1);
    return a < b ? -1 : a > b ? 1 : 0;
  }
  function binop(op, a, b) {
    switch (op) {
      case '+': return finite(toNum(a) + toNum(b));
      case '-': return finite(toNum(a) - toNum(b));
      case '*': return finite(toNum(a) * toNum(b));
      case '/': { var d = toNum(b); var n = toNum(a); if (d === 0) throw E.DIV0; return finite(n / d); }
      case '^': return finite(Math.pow(toNum(a), toNum(b)));
      case '&': return toStr(a) + toStr(b);
      case '=': return compare(a, b) === 0;
      case '<>': return compare(a, b) !== 0;
      case '<': return compare(a, b) < 0;
      case '>': return compare(a, b) > 0;
      case '<=': return compare(a, b) <= 0;
      case '>=': return compare(a, b) >= 0;
    }
    throw E.VALUE;
  }
  function finite(n) { if (!isFinite(n)) throw E.NUM; return n; }

  /* ------------------------------------------------------------ 평가 */
  function evaluate(node, ctx) {
    CUR_BOOK = ctx.book;
    switch (node.t) {
      case 'num': return node.v;
      case 'str': return node.v;
      case 'bool': return node.v;
      case 'err': return errOf(node.v);
      case 'missing': return null;
      case 'arr': return new Mat(node.v.map(function (r) { return r.slice(); }));
      case 'ref': return refFromNode(node, ctx);
      case 'paren': return evaluate(node.a, ctx);
      case 'name': {
        var key = node.v.toUpperCase().replace(/^_XLPM\./, '');
        if (key in ctx.env) return ctx.env[key];
        var nr = ctx.book.names && ctx.book.names[key];
        if (nr) return evaluate(parse(nr), ctx);
        throw E.NAME;
      }
      case 'pct': return mapMat(evaluate(node.a, ctx), function (x) { return toNum(x) / 100; }, ctx);
      case 'un': {
        var u = evaluate(node.a, ctx);
        return mapMat(u, function (x) { return node.op === '-' ? -toNum(x) : toNum(x); }, ctx);
      }
      case 'spill': {
        var anchor = evaluate(node.a, ctx);
        if (!isRef(anchor)) throw E.REF;
        var id = anchor.sheet.toUpperCase() + '|' + anchor.r1 + ',' + anchor.c1;
        var info = ctx.book.anchors[id];
        if (!info) {
          var sh = ctx.book.sheet(anchor.sheet);
          var res = sh && sh.cells[anchor.r1 + ',' + anchor.c1] ? ctx.book.evalCell(sh, anchor.r1, anchor.c1) : null;
          if (isMat(res)) info = { h: res.h(), w: res.w() };
          else info = { h: 1, w: 1 };
        }
        var rr = new Ref(anchor.sheet, anchor.r1, anchor.c1, anchor.r1 + info.h - 1, anchor.c1 + info.w - 1);
        rr.book = ctx.book;
        return rr;
      }
      case 'bin': {
        if (node.op === ':') {
          var ra = evaluate(node.a, ctx), rb = evaluate(node.b, ctx);
          if (!isRef(ra) || !isRef(rb)) throw E.REF;
          var u2 = new Ref(ra.sheet, Math.min(ra.r1, rb.r1), Math.min(ra.c1, rb.c1), Math.max(ra.r2, rb.r2), Math.max(ra.c2, rb.c2));
          u2.book = ctx.book;
          return u2;
        }
        var a = evaluate(node.a, ctx), b = evaluate(node.b, ctx);
        if (isLambda(a) || isLambda(b)) throw E.CALC;
        return broadcast(a, b, function (x, y) { return binop(node.op, x, y); }, ctx);
      }
      case 'call': {
        var callee = evaluate(node.callee, ctx);
        if (!isLambda(callee)) throw E.VALUE;
        return invoke(callee, node.args.map(function (x) { return evaluate(x, ctx); }), ctx);
      }
      case 'fn': {
        var nm = bareName(node.name);
        if (nm.toUpperCase().indexOf('_XLPM.') === 0) nm = nm.slice(6);
        if (nm in ctx.env && isLambda(ctx.env[nm])) {
          return invoke(ctx.env[nm], node.args.map(function (x) { return evaluate(x, ctx); }), ctx);
        }
        var def = FN[nm];
        if (!def) {
          if (KNOWN_UNEVALUATED[nm]) throw new Unsupported(nm);
          throw E.NAME;
        }
        if (def.lazy) return def.f(node.args, ctx);
        var vals = node.args.map(function (x) { return evaluate(x, ctx); });
        if (def.min !== undefined && vals.length < def.min) throw E.VALUE;
        return def.f(vals, ctx);
      }
    }
    throw E.VALUE;
  }

  function invoke(lam, vals, ctx) {
    if (vals.length > lam.params.length) throw E.VALUE;
    var env = Object.assign({}, lam.env);
    lam.params.forEach(function (p, i) { env[p] = i < vals.length ? vals[i] : null; });
    var sub = Object.assign({}, ctx, { env: env });
    var out = evaluate(lam.body, sub);
    if (sub.lifted) ctx.lifted = true;
    return out;
  }

  /* ------------------------------------------------------------ 함수 표 */
  var FN = {};
  /* 엔진에서 계산하지 않지만 엑셀에는 있는 함수 — 파일에는 그대로 넣고 '열 때 계산'으로 표시 */
  var KNOWN_UNEVALUATED = {};
  ('RAND RANDBETWEEN RANDARRAY NOW INFO CELL HYPERLINK IMAGE GETPIVOTDATA WEBSERVICE FILTERXML STOCKHISTORY GROUPBY PIVOTBY ' +
    'NORM.INV NORM.S.INV T.INV T.INV.2T T.DIST T.DIST.2T T.DIST.RT CHISQ.DIST CHISQ.INV F.DIST F.INV BETA.DIST GAMMA.DIST ' +
    'FORECAST.ETS FORECAST.ETS.CONFINT LINEST LOGEST GROWTH TREND MDETERM MINVERSE MMULT CONVERT REGEXEXTRACT REGEXREPLACE REGEXTEST DGET DSUM DAVERAGE DCOUNT')
    .split(' ').forEach(function (n) { KNOWN_UNEVALUATED[n] = 1; });

  function def(names, f, opts) {
    names.split(' ').forEach(function (n) { FN[n] = Object.assign({ f: f }, opts || {}); });
  }
  function lazy(names, f) { def(names, f, { lazy: true }); }

  /* 숫자 모으기 — 범위 안의 글자·논리값은 건너뛰고, 직접 넣은 값은 숫자로 바꾼다 */
  function collectNums(vals, opt) {
    var out = [];
    opt = opt || {};
    vals.forEach(function (v) {
      if (isRef(v) || isMat(v)) {
        flat(v).forEach(function (x) {
          if (isErr(x)) throw x;
          if (typeof x === 'number') out.push(x);
          else if (opt.countA && x !== null && x !== '') out.push(typeof x === 'boolean' ? (x ? 1 : 0) : 0);
        });
      } else if (v !== null && v !== undefined) {
        if (isErr(v)) throw v;
        out.push(toNum(v));
      }
    });
    return out;
  }
  function sum(a) { var s = 0; for (var i = 0; i < a.length; i++) s += a[i]; return s; }
  function mean(a) { if (!a.length) throw E.DIV0; return sum(a) / a.length; }
  function variance(a, sample) {
    if (a.length < (sample ? 2 : 1)) throw E.DIV0;
    var m = mean(a), s = 0;
    a.forEach(function (x) { s += (x - m) * (x - m); });
    return s / (a.length - (sample ? 1 : 0));
  }
  function sorted(a) { return a.slice().sort(function (x, y) { return x - y; }); }
  function percentileInc(a, k) {
    if (!a.length || k < 0 || k > 1) throw E.NUM;
    var s = sorted(a), pos = (s.length - 1) * k, lo = Math.floor(pos), hi = Math.ceil(pos);
    return s[lo] + (s[hi] - s[lo]) * (pos - lo);
  }
  function percentileExc(a, k) {
    var s = sorted(a), n = s.length, pos = (n + 1) * k - 1;
    if (pos < 0 || pos > n - 1) throw E.NUM;
    var lo = Math.floor(pos), hi = Math.ceil(pos);
    return s[lo] + (s[hi] - s[lo]) * (pos - lo);
  }

  /* 집계 */
  def('SUM', function (v) { return sum(collectNums(v)); });
  def('AVERAGE', function (v) { return mean(collectNums(v)); });
  def('AVERAGEA', function (v) { return mean(collectNums(v, { countA: true })); });
  def('MIN', function (v) { var a = collectNums(v); return a.length ? Math.min.apply(null, a) : 0; });
  def('MAX', function (v) { var a = collectNums(v); return a.length ? Math.max.apply(null, a) : 0; });
  def('MINA', function (v) { var a = collectNums(v, { countA: true }); return a.length ? Math.min.apply(null, a) : 0; });
  def('MAXA', function (v) { var a = collectNums(v, { countA: true }); return a.length ? Math.max.apply(null, a) : 0; });
  def('PRODUCT', function (v) { var a = collectNums(v); return a.reduce(function (p, x) { return p * x; }, a.length ? 1 : 0); });
  def('COUNT', function (v) {
    var n = 0;
    v.forEach(function (x) {
      if (isRef(x) || isMat(x)) flat(x).forEach(function (y) { if (typeof y === 'number') n++; });
      else { try { toNum(x); if (x !== null) n++; } catch (e) { /* 숫자 아님 */ } }
    });
    return n;
  });
  def('COUNTA', function (v) {
    var n = 0;
    v.forEach(function (x) {
      if (isRef(x) || isMat(x)) flat(x).forEach(function (y) { if (y !== null && y !== undefined && y !== '') n++; });
      else if (x !== null) n++;
    });
    return n;
  });
  def('COUNTBLANK', function (v) { return flat(v[0]).filter(function (y) { return y === null || y === ''; }).length; });
  def('MEDIAN', function (v) { var a = sorted(collectNums(v)); if (!a.length) throw E.NUM; var m = Math.floor(a.length / 2); return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; });
  def('MODE MODE.SNGL', function (v) {
    var a = collectNums(v), cnt = {}, best = null, bestN = 1;
    a.forEach(function (x) { cnt[x] = (cnt[x] || 0) + 1; if (cnt[x] > bestN) { bestN = cnt[x]; best = x; } });
    if (best === null) throw E.NA;
    return best;
  });
  def('STDEV STDEV.S', function (v) { return Math.sqrt(variance(collectNums(v), true)); });
  def('STDEVP STDEV.P', function (v) { return Math.sqrt(variance(collectNums(v), false)); });
  def('VAR VAR.S', function (v) { return variance(collectNums(v), true); });
  def('VARP VAR.P', function (v) { return variance(collectNums(v), false); });
  def('GEOMEAN', function (v) { var a = collectNums(v); if (!a.length || a.some(function (x) { return x <= 0; })) throw E.NUM; return Math.exp(sum(a.map(Math.log)) / a.length); });
  def('HARMEAN', function (v) { var a = collectNums(v); if (!a.length || a.some(function (x) { return x <= 0; })) throw E.NUM; return a.length / sum(a.map(function (x) { return 1 / x; })); });
  def('AVEDEV', function (v) { var a = collectNums(v), m = mean(a); return mean(a.map(function (x) { return Math.abs(x - m); })); });
  def('DEVSQ', function (v) { var a = collectNums(v), m = mean(a); return sum(a.map(function (x) { return (x - m) * (x - m); })); });
  def('SUMSQ', function (v) { return sum(collectNums(v).map(function (x) { return x * x; })); });
  def('LARGE', function (v) { var a = sorted(collectNums([v[0]])).reverse(); var k = toNum(v[1]); if (k < 1 || k > a.length) throw E.NUM; return a[Math.ceil(k) - 1]; });
  def('SMALL', function (v) { var a = sorted(collectNums([v[0]])); var k = toNum(v[1]); if (k < 1 || k > a.length) throw E.NUM; return a[Math.ceil(k) - 1]; });
  def('PERCENTILE PERCENTILE.INC', function (v) { return percentileInc(collectNums([v[0]]), toNum(v[1])); });
  def('PERCENTILE.EXC', function (v) { return percentileExc(collectNums([v[0]]), toNum(v[1])); });
  def('QUARTILE QUARTILE.INC', function (v) { return percentileInc(collectNums([v[0]]), toNum(v[1]) / 4); });
  def('QUARTILE.EXC', function (v) { return percentileExc(collectNums([v[0]]), toNum(v[1]) / 4); });
  def('PERCENTRANK PERCENTRANK.INC', function (v) {
    var a = sorted(collectNums([v[0]])), x = toNum(v[1]), sig = v[2] === undefined ? 3 : toNum(v[2]);
    if (!a.length || x < a[0] || x > a[a.length - 1]) throw E.NA;
    var below = a.filter(function (y) { return y < x; }).length;
    var eq = a.indexOf(x);
    var r;
    if (eq >= 0) r = below / (a.length - 1 || 1);
    else {
      var lo = a[below - 1], hi = a[below];
      r = ((below - 1) + (x - lo) / (hi - lo)) / (a.length - 1);
    }
    var p = Math.pow(10, sig);
    return Math.floor(r * p) / p;
  });
  def('RANK RANK.EQ RANK.AVG', function (v, ctx) {
    var x = toNum(v[0]), a = collectNums([v[1]]), asc = v[2] !== undefined && v[2] !== null && toNum(v[2]) !== 0;
    if (a.indexOf(x) < 0) throw E.NA;
    var better = a.filter(function (y) { return asc ? y < x : y > x; }).length;
    return better + 1;
  });
  FN['RANK.AVG'] = { f: function (v) {
    var x = toNum(v[0]), a = collectNums([v[1]]), asc = v[2] !== undefined && v[2] !== null && toNum(v[2]) !== 0;
    if (a.indexOf(x) < 0) throw E.NA;
    var better = a.filter(function (y) { return asc ? y < x : y > x; }).length;
    var same = a.filter(function (y) { return y === x; }).length;
    return better + (same + 1) / 2;
  } };
  function pairs(v) {
    var X = flat(v[0]), Y = flat(v[1]);
    if (X.length !== Y.length) throw E.NA;
    var xs = [], ys = [];
    X.forEach(function (x, i) { if (typeof x === 'number' && typeof Y[i] === 'number') { xs.push(x); ys.push(Y[i]); } });
    return { x: xs, y: ys };
  }
  def('CORREL PEARSON', function (v) {
    var p = pairs(v), mx = mean(p.x), my = mean(p.y), sxy = 0, sxx = 0, syy = 0;
    p.x.forEach(function (x, i) { sxy += (x - mx) * (p.y[i] - my); sxx += (x - mx) * (x - mx); syy += (p.y[i] - my) * (p.y[i] - my); });
    if (!sxx || !syy) throw E.DIV0;
    return sxy / Math.sqrt(sxx * syy);
  });
  def('RSQ', function (v) { var r = FN.CORREL.f(v); return r * r; });
  function linreg(ys, xs) {
    var mx = mean(xs), my = mean(ys), sxy = 0, sxx = 0;
    xs.forEach(function (x, i) { sxy += (x - mx) * (ys[i] - my); sxx += (x - mx) * (x - mx); });
    if (!sxx) throw E.DIV0;
    var slope = sxy / sxx;
    return { slope: slope, intercept: my - slope * mx };
  }
  def('SLOPE', function (v) { var p = pairs([v[0], v[1]]); return linreg(p.x, p.y).slope; });
  def('INTERCEPT', function (v) { var p = pairs([v[0], v[1]]); return linreg(p.x, p.y).intercept; });
  def('FORECAST FORECAST.LINEAR', function (v) {
    var x = toNum(v[0]), p = pairs([v[1], v[2]]), lr = linreg(p.x, p.y);
    return lr.intercept + lr.slope * x;
  });
  def('COVARIANCE.P COVAR', function (v) { var p = pairs(v), mx = mean(p.x), my = mean(p.y); return mean(p.x.map(function (x, i) { return (x - mx) * (p.y[i] - my); })); });
  def('COVARIANCE.S', function (v) { var p = pairs(v), mx = mean(p.x), my = mean(p.y); if (p.x.length < 2) throw E.DIV0; return sum(p.x.map(function (x, i) { return (x - mx) * (p.y[i] - my); })) / (p.x.length - 1); });
  def('STANDARDIZE', function (v) { return (toNum(v[0]) - toNum(v[1])) / toNum(v[2]); });
  function normCdf(z) {
    var t = 1 / (1 + 0.2316419 * Math.abs(z));
    var d = 0.3989422804014327 * Math.exp(-z * z / 2);
    var p = d * t * (0.319381530 + t * (-0.356563782 + t * (1.781477937 + t * (-1.821255978 + t * 1.330274429))));
    return z > 0 ? 1 - p : p;
  }
  def('NORM.DIST NORMDIST', function (v) {
    var x = toNum(v[0]), m = toNum(v[1]), s = toNum(v[2]), cum = toBool(v[3]);
    if (s <= 0) throw E.NUM;
    return cum ? normCdf((x - m) / s) : Math.exp(-0.5 * Math.pow((x - m) / s, 2)) / (s * Math.sqrt(2 * Math.PI));
  });
  def('NORM.S.DIST NORMSDIST', function (v) { var z = toNum(v[0]); return v[1] === undefined || toBool(v[1]) ? normCdf(z) : Math.exp(-z * z / 2) / Math.sqrt(2 * Math.PI); });

  /* 조건 집계 */
  function wildRe(s) {
    var out = '';
    for (var i = 0; i < s.length; i++) {
      var ch = s.charAt(i);
      if (ch === '~' && i + 1 < s.length) { out += s.charAt(++i).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); continue; }
      if (ch === '*') out += '.*';
      else if (ch === '?') out += '.';
      else out += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    return new RegExp('^' + out + '$', 'i');
  }
  function criteria(c) {
    c = scalar(c);
    if (isErr(c)) throw c;
    if (typeof c === 'number' || typeof c === 'boolean') return function (x) { return x === c || (typeof x === 'string' && x.trim() !== '' && Number(x) === c); };
    if (c === null || c === undefined) c = '';
    var s = String(c);
    var m = /^(<=|>=|<>|=|<|>)(.*)$/.exec(s);
    var op = m ? m[1] : '=', rhs = m ? m[2] : s;
    var n = rhs.trim() !== '' && isFinite(Number(rhs.replace(/,/g, ''))) ? Number(rhs.replace(/,/g, '')) : null;
    var ds = n === null ? parseDateText(rhs) : null;
    if (ds !== null) n = ds;
    if (n !== null) {
      return function (x) {
        if (typeof x !== 'number') {
          if (op === '<>') return true;
          return false;
        }
        switch (op) {
          case '=': return x === n; case '<>': return x !== n; case '<': return x < n;
          case '>': return x > n; case '<=': return x <= n; case '>=': return x >= n;
        }
        return false;
      };
    }
    if (op === '=' || op === '<>') {
      if (rhs === '') {
        return op === '=' ? function (x) { return x === null || x === ''; } : function (x) { return !(x === null || x === ''); };
      }
      var re = /[*?]/.test(rhs) ? wildRe(rhs) : null;
      var low = rhs.toLowerCase();
      var eq = function (x) {
        if (x === null || x === undefined) return false;
        var t = typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x);
        return re ? re.test(t) : t.toLowerCase() === low;
      };
      return op === '=' ? eq : function (x) { return !eq(x); };
    }
    return function (x) {
      if (typeof x !== 'string') return false;
      var a = x.toLowerCase(), b = rhs.toLowerCase();
      switch (op) { case '<': return a < b; case '>': return a > b; case '<=': return a <= b; case '>=': return a >= b; }
      return false;
    };
  }
  function multiMask(vals, start) {
    var mats = [], preds = [];
    for (var i = start; i + 1 < vals.length; i += 2) { mats.push(flat(vals[i])); preds.push(criteria(vals[i + 1])); }
    if (!mats.length) throw E.VALUE;
    var n = mats[0].length;
    mats.forEach(function (m) { if (m.length !== n) throw E.VALUE; });
    var mask = [];
    for (var k = 0; k < n; k++) mask.push(mats.every(function (m, j) { return preds[j](m[k]); }));
    return mask;
  }
  function maskedNums(range, mask) {
    var vals = flat(range), out = [];
    if (vals.length !== mask.length) throw E.VALUE;
    mask.forEach(function (on, i) { if (on && typeof vals[i] === 'number') out.push(vals[i]); });
    return out;
  }
  /* 조건(criteria)이 배열이면 결과도 배열로 펼친다: COUNTIF(A:A, D2:D5) */
  function liftCriteria(vals, idxs, fn, ctx) {
    var arrIdx = idxs.filter(function (i) { return isRef(vals[i]) && vals[i].h() * vals[i].w() > 1 || isMat(vals[i]); });
    if (!arrIdx.length) return fn(vals);
    ctx.lifted = true;
    var M = asMat(vals[arrIdx[0]]);
    return new Mat(M.rows.map(function (row, i) {
      return row.map(function (_, j) {
        var copy = vals.slice();
        arrIdx.forEach(function (k) { copy[k] = asMat(vals[k]).rows[i] ? asMat(vals[k]).rows[i][j] : null; });
        try { return fn(copy); } catch (e) { if (isErr(e)) return e; throw e; }
      });
    }));
  }
  def('COUNTIF', function (v, ctx) { return liftCriteria(v, [1], function (w) { return multiMask(w, 0).filter(Boolean).length; }, ctx); });
  def('COUNTIFS', function (v, ctx) {
    var idx = []; for (var i = 1; i < v.length; i += 2) idx.push(i);
    return liftCriteria(v, idx, function (w) { return multiMask(w, 0).filter(Boolean).length; }, ctx);
  });
  def('SUMIF', function (v, ctx) {
    return liftCriteria(v, [1], function (w) {
      var mask = multiMask([w[0], w[1]], 0);
      return sum(maskedNums(w[2] !== undefined ? sameShape(w[2], w[0]) : w[0], mask));
    }, ctx);
  });
  def('AVERAGEIF', function (v, ctx) {
    return liftCriteria(v, [1], function (w) {
      var mask = multiMask([w[0], w[1]], 0);
      return mean(maskedNums(w[2] !== undefined ? sameShape(w[2], w[0]) : w[0], mask));
    }, ctx);
  });
  function idxPairs(n) { var o = []; for (var i = 2; i < n; i += 2) o.push(i); return o; }
  def('SUMIFS', function (v, ctx) { return liftCriteria(v, idxPairs(v.length), function (w) { return sum(maskedNums(w[0], multiMask(w, 1))); }, ctx); });
  def('AVERAGEIFS', function (v, ctx) { return liftCriteria(v, idxPairs(v.length), function (w) { return mean(maskedNums(w[0], multiMask(w, 1))); }, ctx); });
  def('MAXIFS', function (v, ctx) { return liftCriteria(v, idxPairs(v.length), function (w) { var a = maskedNums(w[0], multiMask(w, 1)); return a.length ? Math.max.apply(null, a) : 0; }, ctx); });
  def('MINIFS', function (v, ctx) { return liftCriteria(v, idxPairs(v.length), function (w) { var a = maskedNums(w[0], multiMask(w, 1)); return a.length ? Math.min.apply(null, a) : 0; }, ctx); });
  /* SUMIF(A1:A10, "x", B1) 처럼 합계 범위를 짧게 준 경우 — 엑셀은 같은 크기로 늘려 쓴다 */
  function sameShape(sumRange, critRange) {
    if (isRef(sumRange) && isRef(critRange)) {
      var r = new Ref(sumRange.sheet, sumRange.r1, sumRange.c1, sumRange.r1 + critRange.h() - 1, sumRange.c1 + critRange.w() - 1);
      r.book = sumRange.book;
      return r;
    }
    return sumRange;
  }
  def('SUMPRODUCT', function (v) {
    var mats = v.map(asMat);
    var h = mats[0].h(), w = mats[0].w();
    mats.forEach(function (m) { if (m.h() !== h || m.w() !== w) throw E.VALUE; });
    var s = 0;
    for (var i = 0; i < h; i++) {
      for (var j = 0; j < w; j++) {
        var p = 1;
        for (var k = 0; k < mats.length; k++) {
          var x = mats[k].rows[i][j];
          if (isErr(x)) throw x;
          p *= typeof x === 'number' ? x : (typeof x === 'boolean' && mats.length === 1 ? 0 : (typeof x === 'boolean' ? (x ? 1 : 0) : 0));
        }
        s += p;
      }
    }
    return s;
  });
  var AGG_MAP = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV', 8: 'STDEVP', 9: 'SUM', 10: 'VAR', 11: 'VARP', 12: 'MEDIAN', 13: 'MODE', 14: 'LARGE', 15: 'SMALL', 16: 'PERCENTILE.INC', 17: 'QUARTILE.INC' };
  def('SUBTOTAL', function (v) {
    var name = AGG_MAP[toNum(v[0]) % 100];
    if (!name || toNum(v[0]) % 100 > 11) throw E.VALUE;
    return FN[name].f(v.slice(1));
  });
  def('AGGREGATE', function (v) {
    var code = toNum(v[0]), name = AGG_MAP[code];
    if (!name) throw E.VALUE;
    var optv = toNum(v[1]);
    var ignoreErr = [2, 3, 6, 7].indexOf(optv) >= 0;
    var src = v.slice(2);
    if (ignoreErr) src = src.map(function (x, i) { return code >= 14 && i > 0 ? x : new Mat([flat(x).filter(function (y) { return !isErr(y); })]); });
    return FN[name].f(src);
  });

  /* 논리 */
  lazy('IF', function (args, ctx) {
    var c = evaluate(args[0], ctx);
    if (isRef(c) || isMat(c)) {
      var t = args[1] ? evaluate(args[1], ctx) : true;
      var f = args.length > 2 ? evaluate(args[2], ctx) : false;
      ctx.lifted = true;
      var CM = asMat(c), TM = asMat(t), FM = asMat(f);
      var h = Math.max(CM.h(), TM.h(), FM.h()), w = Math.max(CM.w(), TM.w(), FM.w());
      var rows = [];
      for (var i = 0; i < h; i++) {
        var line = [];
        for (var j = 0; j < w; j++) {
          var cv = pick(CM, i, j);
          try {
            if (cv === undefined) { line.push(E.NA); continue; }
            var picked = toBool(cv) ? pick(TM, i, j) : pick(FM, i, j);
            line.push(picked === undefined ? E.NA : picked);
          } catch (e) { if (isErr(e)) line.push(e); else throw e; }
        }
        rows.push(line);
      }
      return new Mat(rows);
    }
    if (toBool(c)) return args.length > 1 ? (args[1].t === 'missing' ? 0 : evaluate(args[1], ctx)) : true;
    return args.length > 2 ? (args[2].t === 'missing' ? 0 : evaluate(args[2], ctx)) : false;
  });
  lazy('IFS', function (args, ctx) {
    for (var i = 0; i + 1 < args.length; i += 2) {
      if (toBool(evaluate(args[i], ctx))) return evaluate(args[i + 1], ctx);
    }
    throw E.NA;
  });
  lazy('IFERROR', function (args, ctx) {
    try {
      var v = evaluate(args[0], ctx);
      if (isRef(v)) v = deref(v);
      if (isMat(v)) return mapMat(v, function (x) { return isErr(x) ? evaluate(args[1], ctx) : x; }, ctx);
      if (isErr(v)) return evaluate(args[1], ctx);
      return v;
    } catch (e) { if (isErr(e)) return evaluate(args[1], ctx); throw e; }
  });
  lazy('IFNA', function (args, ctx) {
    try {
      var v = evaluate(args[0], ctx);
      if (isRef(v)) v = deref(v);
      if (isMat(v)) return mapMat(v, function (x) { return isErr(x) && x.err === '#N/A' ? evaluate(args[1], ctx) : x; }, ctx);
      if (isErr(v) && v.err === '#N/A') return evaluate(args[1], ctx);
      return v;
    } catch (e) { if (isErr(e) && e.err === '#N/A') return evaluate(args[1], ctx); throw e; }
  });
  def('AND', function (v) { var all = true, any = false; v.forEach(function (x) { flat(x).forEach(function (y) { if (y === null || typeof y === 'string') return; any = true; if (!toBool(y)) all = false; }); }); if (!any) throw E.VALUE; return all; });
  def('OR', function (v) { var r = false, any = false; v.forEach(function (x) { flat(x).forEach(function (y) { if (y === null || typeof y === 'string') return; any = true; if (toBool(y)) r = true; }); }); if (!any) throw E.VALUE; return r; });
  def('XOR', function (v) { var n = 0; v.forEach(function (x) { flat(x).forEach(function (y) { if (y !== null && typeof y !== 'string' && toBool(y)) n++; }); }); return n % 2 === 1; });
  def('NOT', function (v, ctx) { return mapMat(v[0], function (x) { return !toBool(x); }, ctx); });
  def('TRUE', function () { return true; });
  def('FALSE', function () { return false; });
  lazy('SWITCH', function (args, ctx) {
    var x = scalar(evaluate(args[0], ctx));
    var i = 1;
    for (; i + 1 < args.length; i += 2) {
      if (compare(x, scalar(evaluate(args[i], ctx))) === 0) return evaluate(args[i + 1], ctx);
    }
    if (i < args.length) return evaluate(args[i], ctx);
    throw E.NA;
  });
  lazy('CHOOSE', function (args, ctx) {
    var idx = evaluate(args[0], ctx);
    if (isRef(idx) || isMat(idx)) {
      return mapMat(idx, function (k) {
        var n = Math.floor(toNum(k));
        if (n < 1 || n >= args.length) throw E.VALUE;
        return scalar(evaluate(args[n], ctx));
      }, ctx);
    }
    var n = Math.floor(toNum(idx));
    if (n < 1 || n >= args.length) throw E.VALUE;
    return evaluate(args[n], ctx);
  });
  lazy('LET', function (args, ctx) {
    if (args.length < 3 || args.length % 2 === 0) throw E.VALUE;
    var env = Object.assign({}, ctx.env);
    var sub = Object.assign({}, ctx, { env: env });
    for (var i = 0; i + 1 < args.length; i += 2) {
      if (args[i].t !== 'name') throw E.VALUE;
      env[args[i].v.toUpperCase().replace(/^_XLPM\./, '')] = evaluate(args[i + 1], sub);
    }
    var out = evaluate(args[args.length - 1], sub);
    if (sub.lifted) ctx.lifted = true;
    return out;
  });
  lazy('LAMBDA', function (args, ctx) {
    var params = args.slice(0, -1).map(function (a) {
      if (a.t !== 'name') throw E.VALUE;
      return a.v.toUpperCase().replace(/^_XLPM\./, '');
    });
    return new Lambda(params, args[args.length - 1], Object.assign({}, ctx.env));
  });
  def('MAP', function (v, ctx) {
    var lam = v[v.length - 1];
    if (!isLambda(lam)) throw E.VALUE;
    var arrs = v.slice(0, -1).map(asMat);
    ctx.lifted = true;
    return new Mat(arrs[0].rows.map(function (row, i) {
      return row.map(function (_, j) { return scalar(invoke(lam, arrs.map(function (m) { return m.rows[i][j]; }), ctx)); });
    }));
  });
  def('BYROW', function (v, ctx) {
    var M = asMat(v[0]), lam = v[1];
    if (!isLambda(lam)) throw E.VALUE;
    return new Mat(M.rows.map(function (row) { return [scalar(invoke(lam, [new Mat([row])], ctx))]; }));
  });
  def('BYCOL', function (v, ctx) {
    var M = asMat(v[0]), lam = v[1];
    if (!isLambda(lam)) throw E.VALUE;
    var out = [];
    for (var j = 0; j < M.w(); j++) out.push(scalar(invoke(lam, [new Mat(M.rows.map(function (r) { return [r[j]]; }))], ctx)));
    return new Mat([out]);
  });
  def('REDUCE', function (v, ctx) {
    var acc = v[0], M = asMat(v[1]), lam = v[2];
    if (!isLambda(lam)) throw E.VALUE;
    M.rows.forEach(function (row) { row.forEach(function (x) { acc = invoke(lam, [acc, x], ctx); }); });
    return acc;
  });
  def('SCAN', function (v, ctx) {
    var acc = v[0], M = asMat(v[1]), lam = v[2];
    if (!isLambda(lam)) throw E.VALUE;
    return new Mat(M.rows.map(function (row) { return row.map(function (x) { acc = scalar(invoke(lam, [acc, x], ctx)); return acc; }); }));
  });
  def('MAKEARRAY', function (v, ctx) {
    var h = toNum(v[0]), w = toNum(v[1]), lam = v[2], rows = [];
    for (var i = 1; i <= h; i++) { var line = []; for (var j = 1; j <= w; j++) line.push(scalar(invoke(lam, [i, j], ctx))); rows.push(line); }
    return new Mat(rows);
  });

  /* 정보 */
  function isFn(test) { return function (v, ctx) { return mapMat(v[0], test, ctx); }; }
  def('ISBLANK', isFn(function (x) { return x === null || x === undefined; }));
  def('ISNUMBER', isFn(function (x) { return typeof x === 'number'; }));
  def('ISTEXT', isFn(function (x) { return typeof x === 'string'; }));
  def('ISNONTEXT', isFn(function (x) { return typeof x !== 'string'; }));
  def('ISLOGICAL', isFn(function (x) { return typeof x === 'boolean'; }));
  def('ISEVEN', isFn(function (x) { return Math.floor(Math.abs(toNum(x))) % 2 === 0; }));
  def('ISODD', isFn(function (x) { return Math.floor(Math.abs(toNum(x))) % 2 === 1; }));
  lazy('ISERROR', function (a, ctx) { try { var v = evaluate(a[0], ctx); return mapMat(v, function (x) { return isErr(x); }, ctx); } catch (e) { if (isErr(e)) return true; throw e; } });
  lazy('ISERR', function (a, ctx) { try { var v = evaluate(a[0], ctx); return mapMat(v, function (x) { return isErr(x) && x.err !== '#N/A'; }, ctx); } catch (e) { if (isErr(e)) return e.err !== '#N/A'; throw e; } });
  lazy('ISNA', function (a, ctx) { try { var v = evaluate(a[0], ctx); return mapMat(v, function (x) { return isErr(x) && x.err === '#N/A'; }, ctx); } catch (e) { if (isErr(e)) return e.err === '#N/A'; throw e; } });
  lazy('ISREF', function (a, ctx) { try { return isRef(evaluate(a[0], ctx)); } catch (e) { return false; } });
  def('NA', function () { return E.NA; });
  def('N', function (v) { var x = scalar(v[0]); return typeof x === 'number' ? x : (x === true ? 1 : 0); });
  def('T', function (v) { var x = scalar(v[0]); return typeof x === 'string' ? x : ''; });
  def('TYPE', function (v) { var x = v[0]; if (isMat(x) || isRef(x) && x.h() * x.w() > 1) return 64; x = scalar(x); if (typeof x === 'number' || x === null) return 1; if (typeof x === 'string') return 2; if (typeof x === 'boolean') return 4; return 16; });
  def('ERROR.TYPE', function (v) { var x = scalar(v[0]); var m = { '#NULL!': 1, '#DIV/0!': 2, '#VALUE!': 3, '#REF!': 4, '#NAME?': 5, '#NUM!': 6, '#N/A': 7, '#SPILL!': 9, '#CALC!': 14 }; if (!isErr(x)) throw E.NA; return m[x.err] || 8; });

  /* 수학 */
  function num1(f) { return function (v, ctx) { return mapMat(v[0], function (x) { return finite(f(toNum(x))); }, ctx); }; }
  function num2(f) { return function (v, ctx) { return broadcast(v[0], v[1] === undefined ? null : v[1], function (x, y) { return finite(f(toNum(x), y === null || y === undefined ? undefined : toNum(y))); }, ctx); }; }
  function roundTo(x, d, mode) {
    var p = Math.pow(10, d || 0);
    var y = Math.abs(x) * p;
    y = Number(y.toPrecision(15));
    var r = mode === 'up' ? Math.ceil(y) : mode === 'down' ? Math.floor(y) : Math.round(y);
    return (x < 0 ? -r : r) / p;
  }
  def('ABS', num1(Math.abs));
  def('SQRT', num1(function (x) { if (x < 0) throw E.NUM; return Math.sqrt(x); }));
  def('EXP', num1(Math.exp));
  def('LN', num1(function (x) { if (x <= 0) throw E.NUM; return Math.log(x); }));
  def('LOG10', num1(function (x) { if (x <= 0) throw E.NUM; return Math.log(x) / Math.LN10; }));
  def('LOG', num2(function (x, b) { if (x <= 0) throw E.NUM; return Math.log(x) / Math.log(b === undefined ? 10 : b); }));
  def('INT', num1(Math.floor));
  def('SIGN', num1(function (x) { return x > 0 ? 1 : x < 0 ? -1 : 0; }));
  def('EVEN', num1(function (x) { var y = Math.ceil(Math.abs(x) / 2) * 2; return x < 0 ? -y : y; }));
  def('ODD', num1(function (x) { var y = Math.ceil(Math.abs(x)); if (y % 2 === 0) y += 1; return x < 0 ? -y : y; }));
  def('ROUND', num2(function (x, d) { return roundTo(x, d || 0); }));
  def('ROUNDUP', num2(function (x, d) { return roundTo(x, d || 0, 'up'); }));
  def('ROUNDDOWN', num2(function (x, d) { return roundTo(x, d || 0, 'down'); }));
  def('TRUNC', num2(function (x, d) { return roundTo(x, d || 0, 'down'); }));
  def('MOD', num2(function (x, d) { if (d === 0) throw E.DIV0; return x - d * Math.floor(x / d); }));
  def('QUOTIENT', num2(function (x, d) { if (d === 0) throw E.DIV0; return Math.trunc(x / d); }));
  def('POWER', num2(function (x, y) { return Math.pow(x, y); }));
  def('MROUND', num2(function (x, m) { if (!m) return 0; if (x * m < 0) throw E.NUM; return Math.round(x / m) * m; }));
  def('CEILING CEILING.MATH CEILING.PRECISE ISO.CEILING', num2(function (x, s) { s = s === undefined ? 1 : Math.abs(s); if (!s) return 0; return Math.ceil(x / s) * s; }));
  def('FLOOR FLOOR.MATH FLOOR.PRECISE', num2(function (x, s) { s = s === undefined ? 1 : Math.abs(s); if (!s) return 0; return Math.floor(x / s) * s; }));
  def('PI', function () { return Math.PI; });
  def('SIN', num1(Math.sin)); def('COS', num1(Math.cos)); def('TAN', num1(Math.tan));
  def('ASIN', num1(Math.asin)); def('ACOS', num1(Math.acos)); def('ATAN', num1(Math.atan));
  def('ATAN2', num2(function (x, y) { return Math.atan2(y, x); }));
  def('DEGREES', num1(function (x) { return x * 180 / Math.PI; }));
  def('RADIANS', num1(function (x) { return x * Math.PI / 180; }));
  def('FACT', num1(function (x) { if (x < 0) throw E.NUM; var r = 1; for (var i = 2; i <= Math.floor(x); i++) r *= i; return r; }));
  function comb(n, k) { if (k < 0 || k > n) throw E.NUM; var r = 1; for (var i = 1; i <= k; i++) r = r * (n - k + i) / i; return Math.round(r); }
  def('COMBIN', num2(function (n, k) { return comb(Math.floor(n), Math.floor(k)); }));
  def('PERMUT', num2(function (n, k) { return comb(Math.floor(n), Math.floor(k)) * FN.FACT.f([Math.floor(k)]); }));
  def('GCD', function (v) { var a = collectNums(v).map(Math.floor); return a.reduce(function g(x, y) { return y ? g(y, x % y) : x; }, 0); });
  def('LCM', function (v) { var a = collectNums(v).map(Math.floor); return a.reduce(function (x, y) { var g = (function gg(p, q) { return q ? gg(q, p % q) : p; })(x, y); return g ? x * y / g : 0; }, 1); });
  def('SUMX2MY2', function (v) { var p = pairs(v); return sum(p.x.map(function (x, i) { return x * x - p.y[i] * p.y[i]; })); });

  /* 글자 */
  function str1(f) { return function (v, ctx) { return mapMat(v[0], function (x) { return f(toStr(x)); }, ctx); }; }
  def('LEN', str1(function (s) { return s.length; }));
  def('LOWER', str1(function (s) { return s.toLowerCase(); }));
  def('UPPER', str1(function (s) { return s.toUpperCase(); }));
  def('PROPER', str1(function (s) { return s.toLowerCase().replace(/(^|[^A-Za-z])([a-z])/g, function (m, a, b) { return a + b.toUpperCase(); }); }));
  def('TRIM', str1(function (s) { return s.replace(/ +/g, ' ').trim(); }));
  def('CLEAN', str1(function (s) { return s.replace(/[\x00-\x1F]/g, ''); }));
  def('LEFT', function (v, ctx) { return broadcast(v[0], v[1] === undefined ? 1 : v[1], function (s, n) { n = toNum(n); if (n < 0) throw E.VALUE; return toStr(s).slice(0, n); }, ctx); });
  def('RIGHT', function (v, ctx) { return broadcast(v[0], v[1] === undefined ? 1 : v[1], function (s, n) { n = toNum(n); if (n < 0) throw E.VALUE; s = toStr(s); return n ? s.slice(-n) : ''; }, ctx); });
  def('MID', function (v, ctx) { var st = toNum(v[1]), n = toNum(v[2]); if (st < 1 || n < 0) throw E.VALUE; return mapMat(v[0], function (s) { return toStr(s).substr(st - 1, n); }, ctx); });
  def('REPT', function (v) { var n = toNum(v[1]); if (n < 0) throw E.VALUE; return new Array(Math.floor(n) + 1).join(toStr(v[0])); });
  def('CONCATENATE CONCAT', function (v) { return v.map(function (x) { return isRef(x) || isMat(x) ? flat(x).map(toStr).join('') : toStr(x); }).join(''); });
  def('TEXTJOIN', function (v) {
    var sep = toStr(v[0]), skip = toBool(v[1]), parts = [];
    v.slice(2).forEach(function (x) { flat(x).forEach(function (y) { if (isErr(y)) throw y; var s = toStr(y); if (skip && s === '') return; parts.push(s); }); });
    return parts.join(sep);
  });
  def('SUBSTITUTE', function (v, ctx) {
    var oldT = toStr(v[1]), newT = toStr(v[2]), nth = v[3] === undefined ? null : toNum(v[3]);
    return mapMat(v[0], function (x) {
      var s = toStr(x);
      if (!oldT) return s;
      if (nth === null) return s.split(oldT).join(newT);
      var idx = -1;
      for (var i = 0; i < nth; i++) { idx = s.indexOf(oldT, idx + 1); if (idx < 0) return s; }
      return s.slice(0, idx) + newT + s.slice(idx + oldT.length);
    }, ctx);
  });
  def('REPLACE', function (v) { var s = toStr(v[0]), st = toNum(v[1]), n = toNum(v[2]); return s.slice(0, st - 1) + toStr(v[3]) + s.slice(st - 1 + n); });
  def('FIND', function (v, ctx) {
    var needle = toStr(v[0]), start = v[2] === undefined ? 1 : toNum(v[2]);
    return mapMat(v[1], function (x) { var i = toStr(x).indexOf(needle, start - 1); if (i < 0) throw E.VALUE; return i + 1; }, ctx);
  });
  def('SEARCH', function (v, ctx) {
    var needle = toStr(v[0]), start = v[2] === undefined ? 1 : toNum(v[2]);
    var re = /[*?~]/.test(needle) ? new RegExp(wildRe(needle).source.replace(/^\^|\$$/g, ''), 'i') : null;
    return mapMat(v[1], function (x) {
      var s = toStr(x).slice(start - 1);
      var i = re ? s.search(re) : s.toLowerCase().indexOf(needle.toLowerCase());
      if (i < 0) throw E.VALUE;
      return i + start;
    }, ctx);
  });
  def('EXACT', function (v) { return toStr(v[0]) === toStr(v[1]); });
  def('VALUE NUMBERVALUE', function (v, ctx) { return mapMat(v[0], function (x) { return typeof x === 'number' ? x : toNum(String(x).replace(/[원₩$€\s]/g, '')); }, ctx); });
  def('CHAR UNICHAR', function (v) { return String.fromCharCode(toNum(v[0])); });
  def('CODE UNICODE', function (v) { var s = toStr(v[0]); if (!s) throw E.VALUE; return s.charCodeAt(0); });
  def('TEXTBEFORE', function (v) { var s = toStr(v[0]), d = toStr(v[1]), n = v[2] === undefined ? 1 : toNum(v[2]); var parts = s.split(d); if (parts.length <= Math.abs(n)) { if (v[5] !== undefined) return v[5]; throw E.NA; } return n > 0 ? parts.slice(0, n).join(d) : parts.slice(0, parts.length + n).join(d); });
  def('TEXTAFTER', function (v) { var s = toStr(v[0]), d = toStr(v[1]), n = v[2] === undefined ? 1 : toNum(v[2]); var parts = s.split(d); if (parts.length <= Math.abs(n)) { if (v[5] !== undefined) return v[5]; throw E.NA; } return n > 0 ? parts.slice(n).join(d) : parts.slice(parts.length + n).join(d); });
  def('TEXTSPLIT', function (v) {
    var s = toStr(v[0]), cd = v[1] === undefined || v[1] === null ? null : toStr(v[1]), rd = v[2] === undefined || v[2] === null ? null : toStr(v[2]);
    var rows = rd ? s.split(rd) : [s];
    var out = rows.map(function (r) { return cd ? r.split(cd) : [r]; });
    var w = Math.max.apply(null, out.map(function (r) { return r.length; }));
    return new Mat(out.map(function (r) { while (r.length < w) r.push(E.NA); return r; }));
  });
  def('FIXED', function (v) { var d = v[1] === undefined ? 2 : toNum(v[1]); var noComma = v[2] !== undefined && toBool(v[2]); return fmtNumber(toNum(v[0]), d, !noComma); });
  def('DOLLAR', function (v) { return '$' + fmtNumber(toNum(v[0]), v[1] === undefined ? 2 : toNum(v[1]), true); });
  function fmtNumber(n, d, comma) {
    var s = roundTo(n, d).toFixed(Math.max(0, d));
    if (comma) { var p = s.split('.'); p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ','); s = p.join('.'); }
    return s;
  }
  def('TEXT', function (v, ctx) { var f = toStr(v[1]); return mapMat(v[0], function (x) { return formatValue(scalar(x), f); }, ctx); });

  /* 엑셀 표시 형식 — 자주 쓰는 형식만 그대로 흉내 낸다 */
  var DOW_KO = ['일', '월', '화', '수', '목', '금', '토'];
  var DOW_EN = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  function formatValue(x, fmt) {
    if (isErr(x)) throw x;
    if (typeof x === 'string' && !/^[-+]?[\d.,]+%?$/.test(x)) return fmt.indexOf('@') >= 0 ? fmt.replace('@', x) : x;
    var n = toNum(x);
    var sections = splitTop(fmt, ';');
    var f = sections[0];
    if (n < 0 && sections[1]) { f = sections[1]; n = Math.abs(n); }
    else if (n === 0 && sections[2]) f = sections[2];
    var plain = f.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
    if (/[ymdhsaA]|aaa|ddd/i.test(plain) && !/[#0]/.test(plain)) {
      var d = serialToDate(n);
      var frac = n - Math.floor(n);
      var hh = Math.floor(frac * 24), mi = Math.floor(frac * 1440) % 60, ss = Math.round(frac * 86400) % 60;
      return f.replace(/"([^"]*)"|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|aaaa|aaa|hh|h|ss|s|\[[^\]]*\]/gi, function (tok, lit) {
        if (lit !== undefined) return lit;
        var t = tok.toLowerCase();
        if (t.charAt(0) === '[') return '';
        if (t === 'yyyy') return String(d.getUTCFullYear());
        if (t === 'yy') return String(d.getUTCFullYear()).slice(2);
        if (t === 'mmmm') return d.toLocaleString('en-US', { month: 'long', timeZone: 'UTC' });
        if (t === 'mmm') return d.toLocaleString('en-US', { month: 'short', timeZone: 'UTC' });
        if (t === 'mm') return f.toLowerCase().indexOf('h') >= 0 && /h+.?mm|mm.?ss/i.test(f) ? pad(mi) : pad(d.getUTCMonth() + 1);
        if (t === 'm') return String(d.getUTCMonth() + 1);
        if (t === 'dddd') return DOW_EN[d.getUTCDay()];
        if (t === 'ddd') return DOW_EN[d.getUTCDay()].slice(0, 3);
        if (t === 'dd') return pad(d.getUTCDate());
        if (t === 'd') return String(d.getUTCDate());
        if (t === 'aaaa') return DOW_KO[d.getUTCDay()] + '요일';
        if (t === 'aaa') return DOW_KO[d.getUTCDay()];
        if (t === 'hh') return pad(hh);
        if (t === 'h') return String(hh);
        if (t === 'ss') return pad(ss);
        if (t === 's') return String(ss);
        return tok;
      });
    }
    var pctN = (plain.match(/%/g) || []).length;
    var val = n * Math.pow(100, pctN);
    var m = /([#0,]*[#0])(\.([0#]+))?/.exec(plain);
    if (!m) return f.replace(/"([^"]*)"/g, '$1');
    var decimals = m[3] ? m[3].length : 0;
    var useComma = /,/.test(m[1]);
    var trailingCommas = (/(,+)(?=[^#0]*$)/.exec(m[1]) || [''])[0].length;
    if (trailingCommas && /[#0],+$/.test(m[1])) val = val / Math.pow(1000, trailingCommas);
    var body = fmtNumber(val, decimals, useComma && !/[#0],+$/.test(m[1]) || /,[#0]/.test(m[1]));
    var minInt = (m[1].replace(/[^0]/g, '')).length;
    var parts = body.split('.');
    var intDigits = parts[0].replace(/[-,]/g, '');
    if (intDigits.length < minInt) parts[0] = (val < 0 ? '-' : '') + new Array(minInt - intDigits.length + 1).join('0') + parts[0].replace('-', '');
    if (minInt === 0 && parts[0] === '0') parts[0] = '';
    body = parts.join('.');
    var idx = f.indexOf(m[0]);
    var head = f.slice(0, idx).replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
    var tail = f.slice(idx + m[0].length).replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
    if (sections[1] === undefined && n < 0 && body.charAt(0) !== '-') body = '-' + body;
    return head + body + tail;
  }
  function pad(n) { return (n < 10 ? '0' : '') + n; }

  /* 날짜 */
  function todaySerial() { return dateToSerial(new Date()); }
  def('TODAY', function () { return todaySerial(); });
  def('DATE', function (v) {
    var y = Math.floor(toNum(v[0])), m = Math.floor(toNum(v[1])), d = Math.floor(toNum(v[2]));
    if (y < 1900) y += 1900;
    return ymdToSerial(y, m, d);
  });
  def('DATEVALUE', function (v) { var s = parseDateText(toStr(v[0])); if (s === null) throw E.VALUE; return s; });
  def('YEAR', num1(function (n) { return serialToDate(n).getUTCFullYear(); }));
  def('MONTH', num1(function (n) { return serialToDate(n).getUTCMonth() + 1; }));
  def('DAY', num1(function (n) { return serialToDate(n).getUTCDate(); }));
  def('HOUR', num1(function (n) { return Math.floor((n - Math.floor(n)) * 24 + 1e-9); }));
  def('MINUTE', num1(function (n) { return Math.floor((n - Math.floor(n)) * 1440 + 1e-9) % 60; }));
  def('SECOND', num1(function (n) { return Math.round((n - Math.floor(n)) * 86400) % 60; }));
  def('TIME', function (v) { return (toNum(v[0]) * 3600 + toNum(v[1]) * 60 + toNum(v[2])) / 86400; });
  def('WEEKDAY', function (v, ctx) {
    var type = v[1] === undefined ? 1 : toNum(v[1]);
    return mapMat(v[0], function (x) {
      var dow = serialToDate(toNum(x)).getUTCDay();
      if (type === 2) return dow === 0 ? 7 : dow;
      if (type === 3) return dow === 0 ? 6 : dow - 1;
      return dow + 1;
    }, ctx);
  });
  def('WEEKNUM ISOWEEKNUM', function (v) {
    var d = serialToDate(toNum(v[0]));
    var t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
    var dayNum = t.getUTCDay() || 7;
    t.setUTCDate(t.getUTCDate() + 4 - dayNum);
    var yearStart = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
    return Math.ceil(((t - yearStart) / 86400000 + 1) / 7);
  });
  function addMonths(serial, months, eom) {
    var d = serialToDate(serial);
    var y = d.getUTCFullYear(), m = d.getUTCMonth() + months;
    var target = new Date(Date.UTC(y, m + (eom ? 1 : 0), eom ? 0 : 1));
    if (eom) return dateToSerialUTC(target);
    var last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
    target.setUTCDate(Math.min(d.getUTCDate(), last));
    return dateToSerialUTC(target);
  }
  function dateToSerialUTC(d) { return Math.round((d.getTime() - EPOCH) / 86400000); }
  def('EDATE', function (v) { return addMonths(toNum(v[0]), Math.trunc(toNum(v[1])), false); });
  def('EOMONTH', function (v) { return addMonths(toNum(v[0]), Math.trunc(toNum(v[1])), true); });
  def('DAYS', function (v) { return Math.floor(toNum(v[0])) - Math.floor(toNum(v[1])); });
  def('DAYS360', function (v) {
    var a = serialToDate(toNum(v[0])), b = serialToDate(toNum(v[1]));
    var d1 = Math.min(a.getUTCDate(), 30), d2 = b.getUTCDate();
    if (d2 === 31 && d1 === 30) d2 = 30;
    return (b.getUTCFullYear() - a.getUTCFullYear()) * 360 + (b.getUTCMonth() - a.getUTCMonth()) * 30 + d2 - d1;
  });
  def('DATEDIF', function (v) {
    var s = toNum(v[0]), e = toNum(v[1]), unit = toStr(v[2]).toUpperCase();
    if (s > e) throw E.NUM;
    var a = serialToDate(s), b = serialToDate(e);
    var months = (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + (b.getUTCMonth() - a.getUTCMonth());
    if (b.getUTCDate() < a.getUTCDate()) months -= 1;
    if (unit === 'D') return Math.floor(e) - Math.floor(s);
    if (unit === 'M') return months;
    if (unit === 'Y') return Math.floor(months / 12);
    if (unit === 'YM') return months % 12;
    if (unit === 'MD') { var t = new Date(Date.UTC(b.getUTCFullYear(), b.getUTCMonth() - (b.getUTCDate() < a.getUTCDate() ? 1 : 0), a.getUTCDate())); return Math.round((b - t) / 86400000); }
    if (unit === 'YD') { var t2 = new Date(Date.UTC(b.getUTCFullYear(), a.getUTCMonth(), a.getUTCDate())); if (t2 > b) t2.setUTCFullYear(t2.getUTCFullYear() - 1); return Math.round((b - t2) / 86400000); }
    throw E.NUM;
  });
  def('YEARFRAC', function (v) { var a = toNum(v[0]), b = toNum(v[1]), basis = v[2] === undefined ? 0 : toNum(v[2]); var d = Math.abs(b - a); return basis === 1 ? d / 365.25 : basis === 2 ? d / 360 : basis === 3 ? d / 365 : FN.DAYS360.f([Math.min(a, b), Math.max(a, b)]) / 360; });
  function holidaySet(h) { var o = {}; if (h !== undefined && h !== null) flat(h).forEach(function (x) { if (typeof x === 'number') o[Math.floor(x)] = 1; }); return o; }
  function isWeekend(serial, wk) { var dow = serialToDate(serial).getUTCDay(); return wk ? wk[dow] : (dow === 0 || dow === 6); }
  function weekendMask(code) {
    if (code === undefined || code === null) return null;
    if (typeof code === 'string' && /^[01]{7}$/.test(code)) { var m = {}; for (var i = 0; i < 7; i++) m[(i + 1) % 7] = code.charAt(i) === '1'; return m; }
    var n = toNum(code);
    var pairsMap = { 1: [6, 0], 2: [0, 1], 3: [1, 2], 4: [2, 3], 5: [3, 4], 6: [4, 5], 7: [5, 6], 11: [0], 12: [1], 13: [2], 14: [3], 15: [4], 16: [5], 17: [6] };
    var days = pairsMap[n] || [6, 0], out = {};
    days.forEach(function (d) { out[d] = true; });
    return out;
  }
  function networkdays(a, b, hol, wk) {
    var s = Math.floor(a), e = Math.floor(b), sign = 1;
    if (s > e) { var t = s; s = e; e = t; sign = -1; }
    var n = 0;
    for (var d = s; d <= e; d++) if (!isWeekend(d, wk) && !hol[d]) n++;
    return n * sign;
  }
  def('NETWORKDAYS', function (v) { return networkdays(toNum(v[0]), toNum(v[1]), holidaySet(v[2]), null); });
  def('NETWORKDAYS.INTL', function (v) { return networkdays(toNum(v[0]), toNum(v[1]), holidaySet(v[3]), weekendMask(v[2] === undefined ? 1 : scalar(v[2]))); });
  function workday(start, days, hol, wk) {
    var d = Math.floor(start), step = days >= 0 ? 1 : -1, left = Math.abs(Math.trunc(days));
    while (left > 0) { d += step; if (!isWeekend(d, wk) && !hol[d]) left--; }
    return d;
  }
  def('WORKDAY', function (v) { return workday(toNum(v[0]), toNum(v[1]), holidaySet(v[2]), null); });
  def('WORKDAY.INTL', function (v) { return workday(toNum(v[0]), toNum(v[1]), holidaySet(v[3]), weekendMask(v[2] === undefined ? 1 : scalar(v[2]))); });

  /* 재무 */
  function pmt(rate, nper, pv, fv, type) {
    fv = fv || 0; type = type || 0;
    if (rate === 0) return -(pv + fv) / nper;
    var p = Math.pow(1 + rate, nper);
    return -(rate * (fv + pv * p)) / ((1 + rate * type) * (p - 1));
  }
  function fvf(rate, nper, payment, pv, type) {
    pv = pv || 0; type = type || 0;
    if (rate === 0) return -(pv + payment * nper);
    var p = Math.pow(1 + rate, nper);
    return -(pv * p + payment * (1 + rate * type) * (p - 1) / rate);
  }
  function opt(v, i, d) { return v[i] === undefined || v[i] === null ? d : toNum(v[i]); }
  def('PMT', function (v) { return pmt(toNum(v[0]), toNum(v[1]), toNum(v[2]), opt(v, 3, 0), opt(v, 4, 0)); });
  def('FV', function (v) { return fvf(toNum(v[0]), toNum(v[1]), toNum(v[2]), opt(v, 3, 0), opt(v, 4, 0)); });
  def('PV', function (v) {
    var rate = toNum(v[0]), nper = toNum(v[1]), payment = toNum(v[2]), fv = opt(v, 3, 0), type = opt(v, 4, 0);
    if (rate === 0) return -(fv + payment * nper);
    var p = Math.pow(1 + rate, nper);
    return -(fv + payment * (1 + rate * type) * (p - 1) / rate) / p;
  });
  def('NPER', function (v) {
    var rate = toNum(v[0]), payment = toNum(v[1]), pv = toNum(v[2]), fv = opt(v, 3, 0), type = opt(v, 4, 0);
    if (rate === 0) return -(pv + fv) / payment;
    var num = payment * (1 + rate * type) - fv * rate, den = pv * rate + payment * (1 + rate * type);
    return Math.log(num / den) / Math.log(1 + rate);
  });
  function ipmt(rate, per, nper, pv, fv, type) {
    var p = pmt(rate, nper, pv, fv, type);
    var interest = per === 1 ? (type === 1 ? 0 : -pv * rate) : (type === 1 ? fvf(rate, per - 2, p, pv, 1) - p : fvf(rate, per - 1, p, pv, 0)) * rate;
    return interest;
  }
  def('IPMT', function (v) { return ipmt(toNum(v[0]), toNum(v[1]), toNum(v[2]), toNum(v[3]), opt(v, 4, 0), opt(v, 5, 0)); });
  def('PPMT', function (v) { var r = toNum(v[0]), per = toNum(v[1]), n = toNum(v[2]), pv = toNum(v[3]), fv = opt(v, 4, 0), t = opt(v, 5, 0); return pmt(r, n, pv, fv, t) - ipmt(r, per, n, pv, fv, t); });
  def('CUMIPMT', function (v) { var s = 0; for (var p = toNum(v[3]); p <= toNum(v[4]); p++) s += ipmt(toNum(v[0]), p, toNum(v[1]), toNum(v[2]), 0, toNum(v[5])); return s; });
  def('CUMPRINC', function (v) { var s = 0; for (var p = toNum(v[3]); p <= toNum(v[4]); p++) s += pmt(toNum(v[0]), toNum(v[1]), toNum(v[2]), 0, toNum(v[5])) - ipmt(toNum(v[0]), p, toNum(v[1]), toNum(v[2]), 0, toNum(v[5])); return s; });
  def('NPV', function (v) { var r = toNum(v[0]), flows = collectNums(v.slice(1)), s = 0; flows.forEach(function (c, i) { s += c / Math.pow(1 + r, i + 1); }); return s; });
  function solve(f, guess) {
    var x = guess;
    for (var i = 0; i < 100; i++) {
      var y = f(x), h = 1e-7, d = (f(x + h) - y) / h;
      if (!isFinite(d) || d === 0) break;
      var nx = x - y / d;
      if (Math.abs(nx - x) < 1e-10) return nx;
      x = nx;
    }
    if (Math.abs(f(x)) < 1e-6) return x;
    throw E.NUM;
  }
  def('IRR', function (v) {
    var flows = collectNums([v[0]]), g = v[1] === undefined ? 0.1 : toNum(v[1]);
    return solve(function (r) { var s = 0; flows.forEach(function (c, i) { s += c / Math.pow(1 + r, i); }); return s; }, g);
  });
  def('XNPV', function (v) { var r = toNum(v[0]), c = flat(v[1]).map(toNum), d = flat(v[2]).map(toNum); var s = 0; c.forEach(function (x, i) { s += x / Math.pow(1 + r, (d[i] - d[0]) / 365); }); return s; });
  def('XIRR', function (v) { var c = flat(v[0]).map(toNum), d = flat(v[1]).map(toNum); return solve(function (r) { var s = 0; c.forEach(function (x, i) { s += x / Math.pow(1 + r, (d[i] - d[0]) / 365); }); return s; }, v[2] === undefined ? 0.1 : toNum(v[2])); });
  def('MIRR', function (v) {
    var c = collectNums([v[0]]), fr = toNum(v[1]), rr = toNum(v[2]), n = c.length;
    var pos = 0, neg = 0;
    c.forEach(function (x, i) { if (x > 0) pos += x * Math.pow(1 + rr, n - 1 - i); else neg += x / Math.pow(1 + fr, i); });
    if (!neg || !pos) throw E.DIV0;
    return Math.pow(-pos / neg, 1 / (n - 1)) - 1;
  });
  def('RATE', function (v) {
    var n = toNum(v[0]), p = toNum(v[1]), pv = toNum(v[2]), fv = opt(v, 3, 0), t = opt(v, 4, 0), g = opt(v, 5, 0.1);
    return solve(function (r) { return Math.abs(r) < 1e-12 ? pv + p * n + fv : pv * Math.pow(1 + r, n) + p * (1 + r * t) * (Math.pow(1 + r, n) - 1) / r + fv; }, g);
  });
  def('EFFECT', function (v) { var r = toNum(v[0]), n = Math.floor(toNum(v[1])); return Math.pow(1 + r / n, n) - 1; });
  def('NOMINAL', function (v) { var r = toNum(v[0]), n = Math.floor(toNum(v[1])); return n * (Math.pow(1 + r, 1 / n) - 1); });
  def('SLN', function (v) { return (toNum(v[0]) - toNum(v[1])) / toNum(v[2]); });
  def('SYD', function (v) { var c = toNum(v[0]), s = toNum(v[1]), l = toNum(v[2]), p = toNum(v[3]); return (c - s) * (l - p + 1) * 2 / (l * (l + 1)); });
  def('DDB', function (v) {
    var cost = toNum(v[0]), salv = toNum(v[1]), life = toNum(v[2]), per = toNum(v[3]), f = opt(v, 4, 2), book = cost, dep = 0;
    for (var i = 1; i <= per; i++) { dep = Math.min(book * f / life, Math.max(0, book - salv)); book -= dep; }
    return dep;
  });
  def('PDURATION', function (v) { return (Math.log(toNum(v[2])) - Math.log(toNum(v[1]))) / Math.log(1 + toNum(v[0])); });
  def('RRI', function (v) { return Math.pow(toNum(v[2]) / toNum(v[1]), 1 / toNum(v[0])) - 1; });

  /* 찾기·참조 */
  function lookupIndex(arr, key, mode, search) {
    /* mode: 0 정확, -1 정확 또는 작은 값, 1 정확 또는 큰 값, 2 와일드카드 */
    var n = arr.length, i;
    var order = [];
    for (i = 0; i < n; i++) order.push(i);
    if (search === -1) order.reverse();
    if (mode === 2 && typeof key === 'string') {
      var re = wildRe(key);
      for (i = 0; i < order.length; i++) if (arr[order[i]] !== null && re.test(String(arr[order[i]]))) return order[i];
      return -1;
    }
    var best = -1;
    for (i = 0; i < order.length; i++) {
      var x = arr[order[i]];
      if (x === null || x === undefined) continue;
      if (typeRank(x) !== typeRank(key) && !(typeof key === 'number' && typeof x === 'string' && x.trim() !== '' && Number(x) === key)) continue;
      var c = typeof key === 'number' && typeof x === 'string' ? 0 : compare(x, key);
      if (c === 0) return order[i];
      if (mode === -1 && c < 0 && (best < 0 || compare(x, arr[best]) > 0)) best = order[i];
      if (mode === 1 && c > 0 && (best < 0 || compare(x, arr[best]) < 0)) best = order[i];
    }
    return mode === 0 ? -1 : best;
  }
  /* 정렬된 범위에서 '작거나 같은 값 중 가장 큰 것' (VLOOKUP TRUE · MATCH 1) */
  function approxSorted(arr, key, desc) {
    var best = -1;
    for (var i = 0; i < arr.length; i++) {
      var x = arr[i];
      if (x === null || typeRank(x) !== typeRank(key)) continue;
      var c = compare(x, key);
      if (!desc && c <= 0) best = i;
      if (desc && c >= 0) best = i;
      if (!desc && c > 0) break;
    }
    return best;
  }
  function lookupLift(keyVal, ctx, fn) {
    var K = isRef(keyVal) ? deref(keyVal) : keyVal;
    if (isMat(K)) { ctx.lifted = true; return mapMat(K, function (k) { return fn(k); }, ctx); }
    return fn(K);
  }
  def('VLOOKUP', function (v, ctx) {
    var T = asMat(v[1]), col = Math.floor(toNum(v[2])), approx = v[3] === undefined || v[3] === null ? true : toBool(v[3]);
    if (col < 1 || col > T.w()) throw E.REF;
    var first = T.rows.map(function (r) { return r[0]; });
    return lookupLift(v[0], ctx, function (key) {
      key = scalar(key);
      var i = approx ? approxSorted(first, key) : lookupIndex(first, key, typeof key === 'string' && /[*?]/.test(key) ? 2 : 0);
      if (i < 0) throw E.NA;
      return T.rows[i][col - 1];
    });
  });
  def('HLOOKUP', function (v, ctx) {
    var T = asMat(v[1]), row = Math.floor(toNum(v[2])), approx = v[3] === undefined || v[3] === null ? true : toBool(v[3]);
    if (row < 1 || row > T.h()) throw E.REF;
    var first = T.rows[0];
    return lookupLift(v[0], ctx, function (key) {
      key = scalar(key);
      var i = approx ? approxSorted(first, key) : lookupIndex(first, key, typeof key === 'string' && /[*?]/.test(key) ? 2 : 0);
      if (i < 0) throw E.NA;
      return T.rows[row - 1][i];
    });
  });
  def('LOOKUP', function (v, ctx) {
    var L = flat(v[1]), R = v[2] !== undefined ? flat(v[2]) : null;
    return lookupLift(v[0], ctx, function (key) {
      var i = approxSorted(L, scalar(key));
      if (i < 0) throw E.NA;
      return R ? R[i] : L[i];
    });
  });
  def('MATCH', function (v, ctx) {
    var arr = flat(v[1]), type = v[2] === undefined || v[2] === null ? 1 : toNum(v[2]);
    return lookupLift(v[0], ctx, function (key) {
      key = scalar(key);
      var i = type === 0 ? lookupIndex(arr, key, typeof key === 'string' && /[*?]/.test(key) ? 2 : 0) : approxSorted(arr, key, type < 0);
      if (i < 0) throw E.NA;
      return i + 1;
    });
  });
  def('XMATCH', function (v, ctx) {
    var arr = flat(v[1]), mode = v[2] === undefined || v[2] === null ? 0 : toNum(v[2]), search = v[3] === undefined || v[3] === null ? 1 : toNum(v[3]);
    return lookupLift(v[0], ctx, function (key) {
      var i = lookupIndex(arr, scalar(key), mode, search);
      if (i < 0) throw E.NA;
      return i + 1;
    });
  });
  def('XLOOKUP', function (v, ctx) {
    var L = asMat(v[1]), R = asMat(v[2]);
    var vertical = L.w() === 1;
    var keys = flat(L);
    var notFound = v[3];
    var mode = v[4] === undefined || v[4] === null ? 0 : toNum(v[4]);
    var search = v[5] === undefined || v[5] === null ? 1 : toNum(v[5]);
    if ((vertical ? R.h() : R.w()) !== keys.length) throw E.VALUE;
    function one(key) {
      var i = lookupIndex(keys, scalar(key), mode, search);
      if (i < 0) {
        if (notFound !== undefined && notFound !== null) return scalar(notFound);
        throw E.NA;
      }
      if (vertical) return R.w() === 1 ? R.rows[i][0] : new Mat([R.rows[i].slice()]);
      return R.h() === 1 ? R.rows[0][i] : new Mat(R.rows.map(function (r) { return [r[i]]; }));
    }
    var K = isRef(v[0]) ? deref(v[0]) : v[0];
    if (isMat(K) && K.h() * K.w() > 1) {
      ctx.lifted = true;
      return mapMat(K, function (k) { var r = one(k); return isMat(r) ? r.rows[0][0] : r; }, ctx);
    }
    return one(K);
  });
  def('INDEX', function (v) {
    var src = v[0];
    var r = v[1] === undefined || v[1] === null ? 0 : Math.floor(toNum(v[1]));
    var c = v[2] === undefined || v[2] === null ? 0 : Math.floor(toNum(v[2]));
    var h = isRef(src) ? src.h() : asMat(src).h(), w = isRef(src) ? src.w() : asMat(src).w();
    if (h === 1 && v[2] === undefined && r > 0) { c = r; r = 1; }
    else if (w === 1 && c === 0 && r > 0) c = 1;
    if (r < 0 || c < 0 || r > h || c > w) throw E.REF;
    if (isRef(src)) {
      var out = new Ref(src.sheet, r ? src.r1 + r - 1 : src.r1, c ? src.c1 + c - 1 : src.c1, r ? src.r1 + r - 1 : src.r2, c ? src.c1 + c - 1 : src.c2);
      out.book = src.book;
      return out;
    }
    var M = asMat(src);
    if (r && c) return M.rows[r - 1][c - 1];
    if (r) return new Mat([M.rows[r - 1].slice()]);
    if (c) return new Mat(M.rows.map(function (row) { return [row[c - 1]]; }));
    return M;
  });
  def('OFFSET', function (v) {
    var base = v[0];
    if (!isRef(base)) throw E.VALUE;
    var r = Math.floor(toNum(v[1])), c = Math.floor(toNum(v[2]));
    var h = v[3] === undefined || v[3] === null ? base.h() : Math.floor(toNum(v[3]));
    var w = v[4] === undefined || v[4] === null ? base.w() : Math.floor(toNum(v[4]));
    if (base.r1 + r < 0 || base.c1 + c < 0 || h < 1 || w < 1) throw E.REF;
    var out = new Ref(base.sheet, base.r1 + r, base.c1 + c, base.r1 + r + h - 1, base.c1 + c + w - 1);
    out.book = base.book;
    return out;
  });
  def('INDIRECT', function (v, ctx) {
    var t = toStr(v[0]);
    var pr = parseRange(t);
    if (!pr) throw E.REF;
    var sh = ctx.book.sheet(pr.sheet || ctx.sheet);
    if (!sh) throw E.REF;
    var out = new Ref(sh.name, pr.r1, pr.c1, pr.r2, pr.c2);
    out.book = ctx.book;
    return out;
  });
  def('ADDRESS', function (v) {
    var r = toNum(v[0]), c = toNum(v[1]), abs = v[2] === undefined ? 1 : toNum(v[2]);
    var cr = abs === 1 || abs === 3 ? '$' : '', rr = abs === 1 || abs === 2 ? '$' : '';
    var sheet = v[4] !== undefined ? sheetRefText(toStr(v[4])) : '';
    return sheet + cr + numToCol(c - 1) + rr + r;
  });
  lazy('ROW', function (a, ctx) {
    if (!a.length) return ctx.row + 1;
    var ref = evaluate(a[0], ctx);
    if (!isRef(ref)) throw E.VALUE;
    if (ref.h() === 1) return ref.r1 + 1;
    var rows = []; for (var i = ref.r1; i <= ref.r2; i++) rows.push([i + 1]);
    return new Mat(rows);
  });
  lazy('COLUMN', function (a, ctx) {
    if (!a.length) return ctx.col + 1;
    var ref = evaluate(a[0], ctx);
    if (!isRef(ref)) throw E.VALUE;
    if (ref.w() === 1) return ref.c1 + 1;
    var line = []; for (var j = ref.c1; j <= ref.c2; j++) line.push(j + 1);
    return new Mat([line]);
  });
  def('ROWS', function (v) { var x = v[0]; return isRef(x) ? x.h() : asMat(x).h(); });
  def('COLUMNS', function (v) { var x = v[0]; return isRef(x) ? x.w() : asMat(x).w(); });
  def('TRANSPOSE', function (v) { var M = asMat(v[0]), out = []; for (var j = 0; j < M.w(); j++) out.push(M.rows.map(function (r) { return r[j]; })); return new Mat(out); });
  def('HYPERLINK', function (v) { return v[1] !== undefined ? toStr(v[1]) : toStr(v[0]); });
  def('FORMULATEXT', function (v, ctx) { var r = v[0]; if (!isRef(r)) throw E.NA; var sh = ctx.book.sheet(r.sheet); var cell = sh.cells[r.r1 + ',' + r.c1]; if (!cell || cell.f === undefined) throw E.NA; return '=' + cell.f; });

  /* 동적 배열 */
  def('FILTER', function (v) {
    var M = asMat(v[0]), cond = asMat(v[1]);
    var byRow = cond.w() === 1 && cond.h() === M.h();
    var byCol = !byRow && cond.h() === 1 && cond.w() === M.w();
    if (!byRow && !byCol) throw E.VALUE;
    var out;
    if (byRow) out = M.rows.filter(function (_, i) { var c = cond.rows[i][0]; if (isErr(c)) throw c; return toBool(c); });
    else {
      var keep = cond.rows[0].map(function (c) { if (isErr(c)) throw c; return toBool(c); });
      out = M.rows.map(function (r) { return r.filter(function (_, j) { return keep[j]; }); });
      if (!out.length || !out[0].length) out = [];
    }
    if (!out.length) {
      if (v[2] !== undefined) return v[2];
      throw E.CALC;
    }
    return new Mat(out.map(function (r) { return r.slice(); }));
  });
  def('UNIQUE', function (v) {
    var M = asMat(v[0]), byCol = v[1] !== undefined && v[1] !== null && toBool(v[1]), once = v[2] !== undefined && v[2] !== null && toBool(v[2]);
    var items = byCol ? M.rows[0].map(function (_, j) { return M.rows.map(function (r) { return r[j]; }); }) : M.rows;
    var counts = {}, order = [];
    items.forEach(function (it) {
      var k = JSON.stringify(it.map(function (x) { return typeof x === 'string' ? 's:' + x.toLowerCase() : x; }));
      if (!(k in counts)) { counts[k] = 0; order.push({ k: k, it: it }); }
      counts[k]++;
    });
    var out = order.filter(function (o) { return !once || counts[o.k] === 1; }).map(function (o) { return o.it.slice(); });
    if (!out.length) throw E.CALC;
    if (byCol) { var t = []; for (var i = 0; i < out[0].length; i++) t.push(out.map(function (c) { return c[i]; })); return new Mat(t); }
    return new Mat(out);
  });
  function sortRows(rows, keys) {
    return rows.map(function (r, i) { return { r: r, i: i }; }).sort(function (a, b) {
      for (var k = 0; k < keys.length; k++) {
        var x = keys[k].get(a), y = keys[k].get(b);
        var c = compare(x === null ? '' : x, y === null ? '' : y);
        if (x === null && y !== null) c = 1;
        if (y === null && x !== null) c = -1;
        if (c) return keys[k].desc ? -c : c;
      }
      return a.i - b.i;
    }).map(function (o) { return o.r; });
  }
  def('SORT', function (v) {
    var M = asMat(v[0]);
    var idx = v[1] === undefined || v[1] === null ? 1 : Math.floor(toNum(v[1]));
    var desc = v[2] !== undefined && v[2] !== null && toNum(v[2]) === -1;
    var byCol = v[3] !== undefined && v[3] !== null && toBool(v[3]);
    if (byCol) {
      var cols = M.rows[0].map(function (_, j) { return M.rows.map(function (r) { return r[j]; }); });
      var sc = sortRows(cols, [{ get: function (o) { return o.r[idx - 1]; }, desc: desc }]);
      var t = []; for (var i = 0; i < M.h(); i++) t.push(sc.map(function (c) { return c[i]; }));
      return new Mat(t);
    }
    if (idx < 1 || idx > M.w()) throw E.VALUE;
    return new Mat(sortRows(M.rows, [{ get: function (o) { return o.r[idx - 1]; }, desc: desc }]));
  });
  def('SORTBY', function (v) {
    var M = asMat(v[0]), keys = [];
    for (var i = 1; i < v.length; i += 2) {
      var col = flat(v[i]);
      if (col.length !== M.h()) throw E.VALUE;
      (function (c, desc) { keys.push({ get: function (o) { return c[o.i]; }, desc: desc }); })(col, v[i + 1] !== undefined && toNum(v[i + 1]) === -1);
    }
    return new Mat(sortRows(M.rows, keys));
  });
  def('SEQUENCE', function (v) {
    var h = Math.floor(toNum(v[0])), w = v[1] === undefined || v[1] === null ? 1 : Math.floor(toNum(v[1]));
    var start = opt(v, 2, 1), step = opt(v, 3, 1);
    if (h < 1 || w < 1) throw E.CALC;
    var rows = [], k = 0;
    for (var i = 0; i < h; i++) { var line = []; for (var j = 0; j < w; j++) { line.push(start + step * k); k++; } rows.push(line); }
    return new Mat(rows);
  });
  def('TAKE', function (v) {
    var M = asMat(v[0]), r = v[1] === undefined || v[1] === null ? M.h() : Math.trunc(toNum(v[1])), c = v[2] === undefined || v[2] === null ? M.w() : Math.trunc(toNum(v[2]));
    var rows = r >= 0 ? M.rows.slice(0, r) : M.rows.slice(r);
    rows = rows.map(function (row) { return c >= 0 ? row.slice(0, c) : row.slice(c); });
    if (!rows.length || !rows[0].length) throw E.CALC;
    return new Mat(rows);
  });
  def('DROP', function (v) {
    var M = asMat(v[0]), r = v[1] === undefined || v[1] === null ? 0 : Math.trunc(toNum(v[1])), c = v[2] === undefined || v[2] === null ? 0 : Math.trunc(toNum(v[2]));
    var rows = r >= 0 ? M.rows.slice(r) : M.rows.slice(0, r);
    rows = rows.map(function (row) { return c >= 0 ? row.slice(c) : row.slice(0, c); });
    if (!rows.length || !rows[0].length) throw E.CALC;
    return new Mat(rows);
  });
  def('CHOOSECOLS', function (v) { var M = asMat(v[0]), idx = v.slice(1).map(function (x) { var n = Math.trunc(toNum(x)); return n < 0 ? M.w() + n : n - 1; }); return new Mat(M.rows.map(function (r) { return idx.map(function (j) { if (j < 0 || j >= r.length) throw E.VALUE; return r[j]; }); })); });
  def('CHOOSEROWS', function (v) { var M = asMat(v[0]), idx = v.slice(1).map(function (x) { var n = Math.trunc(toNum(x)); return n < 0 ? M.h() + n : n - 1; }); return new Mat(idx.map(function (i) { if (i < 0 || i >= M.h()) throw E.VALUE; return M.rows[i].slice(); })); });
  def('VSTACK', function (v) {
    var ms = v.map(asMat), w = Math.max.apply(null, ms.map(function (m) { return m.w(); })), rows = [];
    ms.forEach(function (m) { m.rows.forEach(function (r) { var line = r.slice(); while (line.length < w) line.push(E.NA); rows.push(line); }); });
    return new Mat(rows);
  });
  def('HSTACK', function (v) {
    var ms = v.map(asMat), h = Math.max.apply(null, ms.map(function (m) { return m.h(); })), rows = [];
    for (var i = 0; i < h; i++) { var line = []; ms.forEach(function (m) { for (var j = 0; j < m.w(); j++) line.push(i < m.h() ? m.rows[i][j] : E.NA); }); rows.push(line); }
    return new Mat(rows);
  });
  def('TOCOL', function (v) { var ign = opt(v, 1, 0); return new Mat(flat(v[0]).filter(function (x) { return !(ign % 2 === 1 && (x === null || x === '')) && !(ign >= 2 && isErr(x)); }).map(function (x) { return [x]; })); });
  def('TOROW', function (v) { var ign = opt(v, 1, 0); return new Mat([flat(v[0]).filter(function (x) { return !(ign % 2 === 1 && (x === null || x === '')) && !(ign >= 2 && isErr(x)); })]); });
  def('WRAPROWS', function (v) { var a = flat(v[0]), n = Math.floor(toNum(v[1])), rows = []; for (var i = 0; i < a.length; i += n) { var line = a.slice(i, i + n); while (line.length < n) line.push(v[2] !== undefined ? scalar(v[2]) : E.NA); rows.push(line); } return new Mat(rows); });
  def('WRAPCOLS', function (v) { var M = FN.WRAPROWS.f(v); return FN.TRANSPOSE.f([M]); });
  def('EXPAND', function (v) { var M = asMat(v[0]), h = opt(v, 1, M.h()), w = opt(v, 2, M.w()), pad2 = v[3] !== undefined ? scalar(v[3]) : E.NA, rows = []; for (var i = 0; i < h; i++) { var line = []; for (var j = 0; j < w; j++) line.push(i < M.h() && j < M.w() ? M.rows[i][j] : pad2); rows.push(line); } return new Mat(rows); });
  def('ANCHORARRAY', function (v) { return v[0]; });

  /* ------------------------------------------------------------ 검사 */
  /* 수식 한 줄을 해석만 해 본다 — 문법 오류·모르는 함수를 미리 잡는다 */
  function check(formula) {
    try {
      var ast = parse(formula);
      var fns = functionsIn(ast);
      var unknown = fns.filter(function (n) { return !FN[n] && !KNOWN_UNEVALUATED[n]; });
      return { ok: !unknown.length, ast: ast, functions: fns, unknown: unknown, dynamic: usesDynamic(ast) };
    } catch (e) {
      return { ok: false, error: e.message || String(e) };
    }
  }

  /* 화면 표시용 값 */
  function display(v) {
    if (v === null || v === undefined) return '';
    if (isErr(v)) return v.err;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return numText(v);
    return String(v);
  }

  ATC.formula = {
    parse: parse,
    tokenize: tokenize,
    serialize: serialize,
    toFile: toFile,
    check: check,
    usesDynamic: usesDynamic,
    functionsIn: functionsIn,
    Book: Book,
    isErr: isErr,
    isMat: isMat,
    Mat: Mat,
    display: display,
    formatValue: formatValue,
    parseA1: parseA1,
    parseRange: parseRange,
    a1: a1,
    colToNum: colToNum,
    numToCol: numToCol,
    dateToSerial: dateToSerial,
    ymdToSerial: ymdToSerial,
    serialToDate: serialToDate,
    functionList: function () { return Object.keys(FN).sort(); },
    unevaluatedList: function () { return Object.keys(KNOWN_UNEVALUATED).sort(); },
    XLFN: XLFN_SET
  };
})(typeof window !== 'undefined' ? window : globalThis);
