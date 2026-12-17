/* ==========================================================================
   문서 자동화 · prompt.js
   한 줄 요청을 '무엇을 만들지'로 해석한다.
   · 대상 문서(PPT·워드·엑셀)와 문서 종류(보고서·기안서·제안서·회의록)
   · 판정 규칙(70점 이상 합격 / 미만 불합격), 등급 구간(90 이상 A …)
   · 피벗 축(행·열)과 값(합계·평균·건수), 차트·대시보드·드롭다운 요구
   · 목차·소제목을 직접 적어 준 경우
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});

  var DOC_WORDS = {
    ppt: ['ppt', '피피티', '피피', '프레젠테이션', '발표자료', '발표 자료', '슬라이드', '프리젠테이션', 'pptx', 'deck'],
    word: ['워드', 'word', 'docx', '보고서', '기안서', '기안', '제안서', '회의록', '문서로', '문서를', '한글문서'],
    excel: ['엑셀', 'excel', 'xlsx', '스프레드시트', '시트', '표로', '장부', '집계표', '워크북']
  };

  var OPS = {
    '이상': '>=', '초과': '>', '미만': '<', '이하': '<=',
    '>=': '>=', '<=': '<=', '>': '>', '<': '<'
  };
  var OP_TEXT = { '>=': '이상', '>': '초과', '<': '미만', '<=': '이하' };

  var ROW_SYN = {
    '부서': ['부서', '팀별', '부서별', '조직'],
    '지점': ['지점', '매장', '점포', '센터'],
    '담당': ['담당', '담당자', '영업사원', '직원', '인원', '사원'],
    '제품': ['제품', '품목', '상품', '품번', '모델'],
    '채널': ['채널', '경로'],
    '지역': ['지역', '시도', '권역'],
    '월': ['월별', '월', '월간'],
    '분기': ['분기', '분기별', '쿼터'],
    '고객': ['고객', '거래처', '업체'],
    '공정': ['공정', '라인'],
    '학교': ['학교', '학년', '반'],
    '분류': ['분류', '구분', '유형', '카테고리']
  };
  var MEASURE_WORDS = {
    '매출': ['매출', '매출액', '판매액'],
    '수량': ['수량', '판매량', '개수'],
    '금액': ['금액', '비용', '원가', '지출'],
    '건수': ['건수', '건'],
    '합계': ['합계', '총합'],
    '평균': ['평균', '평균값']
  };

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }

  /* 한국어 조사만 떼어 낸다 — '평가'의 '가'처럼 낱말 일부는 건드리지 않는다 */
  function stripParticle(t) {
    var m = String(t).match(/(으로|로|에서|에게|부터|까지|과|와|랑|을|를|은|는|이|가|의|에|도)$/);
    if (!m) return t;
    var p = m[1];
    var rest = t.slice(0, t.length - p.length);
    if (rest.length < 2) return t;
    var code = rest.charCodeAt(rest.length - 1);
    if (code < 0xAC00 || code > 0xD7A3) return t;
    var hasBatchim = (code - 0xAC00) % 28 !== 0;
    var afterBatchim = ['이', '은', '을', '과', '으로', '에서', '에게', '부터', '까지', '도', '의', '에'].indexOf(p) >= 0;
    var afterVowel = ['가', '는', '를', '와', '로'].indexOf(p) >= 0;
    if (afterBatchim && !hasBatchim) return t;
    if (afterVowel && hasBatchim) return t;
    return rest;
  }

  /* '불합격으로' → '불합격' 처럼 조사·꼬리를 떼어 낸다 */
  function cleanLabel(x) {
    var t = s(x);
    t = t.replace(/[.,;:!?]+$/g, '');
    t = t.replace(/(으로|로|을|를|은|는|이|가|와|과|도|만|요|임|입니다)$/g, '');
    return t.trim();
  }
  function low(v) { return s(v).toLowerCase(); }
  function has(text, re) { return re.test(text); }
  function uniq(list) {
    var seen = {}, out = [];
    list.forEach(function (x) { var k = s(x); if (!k || seen[k]) return; seen[k] = 1; out.push(k); });
    return out;
  }

  function detectTargets(text) {
    var t = low(text);
    var out = { ppt: false, word: false, excel: false };
    Object.keys(DOC_WORDS).forEach(function (k) {
      DOC_WORDS[k].forEach(function (w) {
        if (t.indexOf(w) >= 0) out[k] = true;
      });
    });
    /* '보고서'는 워드로, '발표자료'는 PPT 로 읽되, 하나도 없으면 셋 다 만든다 */
    if (!out.ppt && !out.word && !out.excel) { out.ppt = true; out.word = true; out.excel = true; }
    /* 'ppt 로 정리해줘' 처럼 한 가지만 콕 집은 경우 */
    if (has(t, /(ppt|피피티|슬라이드|발표자료)\s*(만|로|를|랑)?\s*(만들|정리|요약|작성)/) && !has(t, /(워드|엑셀|보고서|회의록|기안)/)) {
      out.ppt = true; out.word = false; out.excel = false;
    }
    return out;
  }

  function detectKind(text) {
    var t = s(text);
    if (/회의록|회의\s*정리|미팅\s*노트|회의\s*내용/.test(t)) return 'minutes';
    if (/기안서|기안|품의서|품의/.test(t)) return 'draft';
    if (/제안서|제안\s*요청|proposal/i.test(t)) return 'proposal';
    return 'report';
  }

  var QUESTION_TAIL = /(만들어\s*줘|만들어\s*주세요|만들어|작성해\s*줘|작성해\s*주세요|작성해|써\s*줘|써\s*주세요|정리해\s*줘|정리해\s*주세요|정리해|뽑아\s*줘|뽑아\s*주세요|생성해\s*줘|생성해\s*주세요|생성해|만들|작성|정리|생성|줘|주세요|부탁해|부탁드립니다|해줘|해\s*주세요)\s*$/;

  function cleanTitle(x) {
    var t = s(x);
    t = t.replace(/^[\s"'“”‘’「」『』\[\](){},.:;·\-–—]+|[\s"'“”‘’「」『』\[\](){},.:;·\-–—]+$/g, '');
    t = t.replace(/(에\s*대한|에\s*관한|관련|대한|관한)\s*$/, '');
    t = t.replace(/(을|를|의|에|에서|으로|로|와|과)\s*$/, '');
    t = t.replace(QUESTION_TAIL, '').trim();
    t = t.replace(/(보고서|기안서|제안서|회의록|발표자료|프레젠테이션|ppt|워드|엑셀|문서|자료)\s*$/i, '').trim();
    t = t.replace(/[,\s]+$/, '');
    return t;
  }

  function detectTitle(text) {
    var t = s(text);
    /* '업무 고과 평가에서 70점 이상…' → 기준 숫자 앞의 대상이 제목이다 */
    var mr = t.match(/^(.{2,40}?)\s*에서?\s*\d+(?:\.\d+)?\s*(?:점|개|건|명|%)/);
    if (mr) {
      var c0 = stripParticle(cleanTitle(mr[1]));
      if (c0.length >= 2) return c0;
    }
    var quoted = t.match(/[「『"“']([^」』"”']{2,40})[」』"”']/);
    if (quoted) return cleanTitle(quoted[1]);
    var m = t.match(/([가-힣A-Za-z0-9()\s·\-]{2,40}?)\s*(보고서|기안서|제안서|회의록)\s*(?:를|을|로|랑|과|와)?/);
    if (m) {
      var cand = cleanTitle(m[1]);
      cand = cand.replace(/^(오늘|내일|이번\s*주|다음\s*주|내일까지|제발|좀|그|이|저|우리|간단한|자세한|완벽한|깔끔한)\s+/g, '').trim();
      if (cand.length >= 2) return cand;
    }
    var m2 = t.match(/^([가-힣A-Za-z0-9()\s·\-]{2,40}?)\s*(?:에\s*대해|에\s*관해|관련|건으로|사안)/);
    if (m2) return cleanTitle(m2[1]);
    /* '… 만들어줘' 앞의 첫 구절을 제목으로 */
    var m3 = t.match(/^(.{2,60}?)\s*(?:만들어|작성해|작성|정리해|정리|뽑아|생성해|생성|써\s*줘|부탁)/);
    if (m3) {
      var head = m3[1].split(/[,·]/)[0];
      /* '3학년 성적에서 총점 250점' → 숫자 기준 앞에서 끊는다 */
      var cutAt = head.search(/(에서|에|의)\s*[가-힣A-Za-z\s]{0,10}\d/);
      if (cutAt > 1) head = head.slice(0, cutAt);
      var cand2 = cleanTitle(head);
      cand2 = cand2.replace(/\s*(피벗|차트|그래프|대시보드|테이블|슬라이드|자료|문서|파일|엑셀|워드|ppt|피피티|표|시트)\s*$/gi, '').trim();
      cand2 = cleanTitle(cand2);
      cand2 = cand2.replace(/^(좀|그|이|저|우리|간단한|자세한|완벽한|깔끔한)\s+/g, '').trim();
      cand2 = stripParticle(cand2).replace(/\s*(및)$/g, '').trim();
      if (cand2.length >= 2) return cand2.slice(0, 40);
    }
    return '';
  }

  /* ---------------------------------------------- 조건 판정·등급 규칙 */
  function parseRules(text) {
    var t = s(text);
    var rules = [];
    var re = /(\d+(?:\.\d+)?)\s*(점|개|건|명|%|퍼센트|원)?\s*(이상|초과|미만|이하|>=|<=|>|<)\s*(?:은|는|이|가|이면|이면은|일\s*때|경우)?\s*([가-힣A-Za-z0-9]{1,12})?/g;
    var m;
    while ((m = re.exec(t)) !== null) {
      var label = s(m[4]);
      /* 문법 조사·불필요한 단어는 라벨이 아니다 */
      label = cleanLabel(label);
      if (/^(은|는|이|가|을|를|만|점|때|경우|직원|학생|사람|명|건)$/.test(label)) label = '';
      rules.push({
        n: Number(m[1]),
        unit: m[2] || '',
        op: OPS[m[3]] || '>=',
        label: label
      });
    }
    /* '70점 이상은 합격 미만은 불합격' → 숫자 없는 반대 조건을 앞 규칙에 붙인다 */
    var bare = /(이상|초과|미만|이하)\s*(?:은|는|이|가|이면)?\s*([가-힣A-Za-z]{2,10})/g;
    var bareList = [];
    var bm;
    while ((bm = bare.exec(t)) !== null) {
      var lb = cleanLabel(bm[2]);
      if (/^(직원|학생|사람|대상|경우|때|만|그|이|저)$/.test(lb)) continue;
      bareList.push({ op: OPS[bm[1]], label: lb });
    }

    if (!rules.length) {
      /* 숫자 없는 서술: '합격 불합격' 두 단어만 있는 경우 */
      return { rules: [], grades: [], threshold: null, yes: '', no: '' };
    }

    var withLabel = rules.filter(function (r) { return r.label; });
    /* 같은 숫자에 대한 여러 조건이면 등급 사다리로 해석 (90 이상 A, 80 이상 B …) */
    var distinctN = uniq(rules.map(function (r) { return r.n; }));
    var isLadder = withLabel.length >= 2 && distinctN.length >= 2 &&
      withLabel.every(function (r) { return r.op === '>=' || r.op === '>'; });

    if (isLadder) {
      var grades = withLabel.slice().sort(function (a, b) { return b.n - a.n; }).map(function (r) {
        return { min: r.n, op: r.op, label: r.label };
      });
      var elseLabel = (t.match(/그\s*외|기타|나머지|미달|하위/) ? '미달' : grades[grades.length - 1].label + ' 미만');
      return { rules: [], grades: grades, threshold: grades[grades.length - 1].min, yes: grades[0].label, no: elseLabel, unit: withLabel[0].unit };
    }

    var rule = withLabel[0] || rules[0];
    var yes = rule.label;
    var no = '';
    var opp = { '>=': '<', '>': '<=', '<': '>=', '<=': '>' }[rule.op];
    bareList.forEach(function (b) {
      if (b.op === opp && b.label !== yes && !no) no = b.label;
    });
    if (!yes) {
      if (/합격/.test(t)) yes = '합격';
      else if (/적합/.test(t)) yes = '적합';
      else if (/달성/.test(t)) yes = '달성';
      else yes = '해당';
    }
    if (!no) {
      if (/불합격/.test(t)) no = '불합격';
      else if (/부적합/.test(t)) no = '부적합';
      else if (/미달/.test(t)) no = '미달';
      else no = yes === '합격' ? '불합격' : '미해당';
    }
    return { rules: [{ n: rule.n, op: rule.op, label: yes, unit: rule.unit || '' }], grades: [], threshold: rule.n, yes: yes, no: no, unit: rule.unit || '' };
  }

  /* ---------------------------------------------- 피벗 축·값 */
  function detectPivot(text) {
    var t = s(text);
    var wants = {
      pivot: /피벗|pivot/i.test(t),
      dashboard: /대시보드|dashboard/i.test(t),
      chart: /차트|그래프|도표|chart/i.test(t),
      dropdown: /드롭다운|목록|유효성/i.test(t),
      conditional: /조건부\s*서식|색깔|색으로|강조/i.test(t)
    };
    var dims = [];
    Object.keys(ROW_SYN).forEach(function (key) {
      ROW_SYN[key].forEach(function (syn) {
        if (t.indexOf(syn) >= 0) {
          dims.push({ key: key, at: t.indexOf(syn) });
        }
      });
    });
    dims.sort(function (a, b) { return a.at - b.at; });
    var rowKeys = uniq(dims.map(function (d) { return d.key; })).filter(function (k) { return k !== '월' && k !== '분기'; });
    var timeKeys = uniq(dims.map(function (d) { return d.key; })).filter(function (k) { return k === '월' || k === '분기'; });
    var measures = [];
    Object.keys(MEASURE_WORDS).forEach(function (key) {
      MEASURE_WORDS[key].forEach(function (syn) {
        if (t.indexOf(syn) >= 0) measures.push(key);
      });
    });
    measures = uniq(measures).filter(function (m) { return m !== '합계' && m !== '평균'; });
    var fn = /평균/.test(t) ? 'average' : (/건수|개수/.test(t) ? 'count' : 'sum');
    return {
      wants: wants,
      row: rowKeys[0] || '',
      col: timeKeys[0] || (rowKeys[1] || ''),
      measures: measures,
      fn: fn,
      requested: wants.pivot || wants.dashboard || /별\s*(집계|분석|합계|현황)/.test(t)
    };
  }

  /* ---------------------------------------------- 목차 직접 지정 */
  function detectSections(text) {
    var t = s(text);
    var out = [];
    var m = t.match(/목차\s*[:：]\s*([^\n]+)/);
    if (!m) m = t.match(/구성\s*[:：]\s*([^\n]+)/);
    if (m) {
      out = m[1].split(/[,·\/>→]|\s{2,}/).map(function (x) { return s(x).replace(/^\d+[.)]\s*/, ''); }).filter(function (x) { return x.length >= 2; });
    }
    if (!out.length) {
      var numbered = t.match(/(?:^|\s)(\d+)[.)]\s*([^\d\n]{2,20}?)(?=\s+\d+[.)]\s|$)/g);
      if (numbered && numbered.length >= 3) {
        out = numbered.map(function (x) { return s(x.replace(/^\s*\d+[.)]\s*/, '')); });
      }
    }
    return out.slice(0, 8);
  }

  function parse(text, ctx) {
    var t = s(text);
    var targets = detectTargets(t);
    var kind = detectKind(t);
    var title = detectTitle(t);
    var judge = parseRules(t);
    var pivot = detectPivot(t);
    var sections = detectSections(t);

    var tone = 'business';
    if (/캐주얼|친근|편하게/.test(t)) tone = 'casual';
    if (/임원|이사회|보고용|공식/.test(t)) tone = 'exec';

    var length = 'normal';
    if (/간단|짧게|한\s*장|요약만/.test(t)) length = 'short';
    if (/자세|상세|길게|충실/.test(t)) length = 'long';

    var plan = {
      raw: t,
      targets: targets,
      kinds: {},
      docKind: kind,
      title: title,
      judge: judge,
      pivot: pivot,
      sections: sections,
      tone: tone,
      length: length,
      wantsPpt: targets.ppt,
      wantsWord: targets.word,
      wantsExcel: targets.excel,
      fileName: ''
    };
    plan.kinds = { ppt: kind === 'minutes' ? 'minutes' : 'deck', word: kind, excel: 'sheet' };
    /* 첨부 파일 이름으로 제목 보완 */
    if (ctx && (ctx.tables || []).length && !plan.title) {
      var src = s(ctx.tables[0].source || ctx.tables[0].name).replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
      plan.fileName = s(ctx.tables[0].source);
      plan.title = src;
    }
    if (!plan.title && ctx && (ctx.docs || []).length) {
      var d = ctx.docs[0];
      plan.fileName = s(d.name);
      plan.title = s(d.title) || s(d.name).replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
    }
    /* '올린 보고서' 처럼 가리키는 말만 남은 제목은 파일 이름으로 대신한다 */
    var weak = ['올린', '첨부', '이', '그', '저', '위', '아래', '해당', '파일', '내용'];
    var ruleLike = /^\d/.test(plan.title) || /(이상|미만|초과|이하|합격|불합격)/.test(plan.title);
    if (ruleLike && !/[가-힣]{2,}\s*[가-힣]/.test(plan.title.replace(/(이상|미만|초과|이하|합격|불합격)/g, ''))) plan.title = '';
    /* "올린 내용을" 처럼 가리키는 말·조사만 남았는가 */
    var pointerOnly = !!plan.title && plan.title.split(/\s+/).every(function (w) {
      var bare = w.replace(/(으로|에서|에게|을|를|이|가|은|는|로|의|와|과|도|만)$/, '');
      return !bare || weak.indexOf(bare) >= 0 || weak.indexOf(w) >= 0 || /^(자료|문서|보고서|것)$/.test(bare);
    });
    if (ctx && (ctx.tables || []).length && (!plan.title || plan.title.length < 4 || weak.indexOf(plan.title) >= 0 || pointerOnly)) {
      var src2 = s(ctx.tables[0].source || ctx.tables[0].name).replace(/\.[^.]+$/, '').replace(/[_]+/g, ' ').trim();
      if (src2) plan.title = src2;
    } else if (pointerOnly && ctx && (ctx.docs || []).length) {
      var d2 = ctx.docs[0];
      plan.fileName = s(d2.name);
      plan.title = s(d2.title) || s(d2.name).replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
    } else if (pointerOnly) {
      plan.title = '';
    }
    if (!plan.title || plan.title.length < 3) plan.title = kind === 'minutes' ? '회의록' : kind === 'draft' ? '업무 기안' : kind === 'proposal' ? '제안' : '업무 보고';
    plan.title = plan.title.replace(/\s{2,}/g, ' ').slice(0, 46);
    return plan;
  }

  ATC.prompt = {
    parse: parse,
    parseRules: parseRules,
    detectPivot: detectPivot,
    detectTitle: detectTitle,
    cleanTitle: cleanTitle,
    OP_TEXT: OP_TEXT
  };
})(typeof window !== 'undefined' ? window : globalThis);
