/* ==========================================================================
   문서 자동화 · app.js
   화면 조작 — 요청 → 자료 → 문서 선택 → 생성·미리보기·내려받기
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = global.ATC;
  var C = ATC.core;

  var $ = function (sel, root) { return (root || document).querySelector(sel); };
  var $$ = function (sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); };

  var state = {
    prompt: '',
    targets: { ppt: true, word: true, excel: true },
    manual: false,
    files: [],
    ctx: null,
    packId: null,
    busy: false,
    out: { ppt: null, word: null, excel: null },
    tab: 'ppt',
    sheetIndex: 0,
    web: true,
    webResult: null,
    reqs: null,
    adv: { author: '', dept: '', key: '' }
  };

  /* ---------------------------------------------------------------- 저장 */
  function loadPrefs() {
    try {
      var raw = localStorage.getItem('docauto.prefs');
      if (raw) state.adv = Object.assign(state.adv, JSON.parse(raw));
      var pack = localStorage.getItem('docauto.pack');
      if (pack) state.packId = pack;
      var web = localStorage.getItem('docauto.web');
      if (web === '0') state.web = false;
      if (web === '1') state.web = true;
    } catch (e) { /* 저장소를 못 쓰는 환경 */ }
    if (!state.packId && ATC.design) state.packId = ATC.design.defaultId();
  }
  function savePrefs() {
    try {
      localStorage.setItem('docauto.prefs', JSON.stringify(state.adv));
      if (state.packId) localStorage.setItem('docauto.pack', state.packId);
      localStorage.setItem('docauto.web', state.web ? '1' : '0');
    } catch (e) { /* 무시 */ }
  }

  function toast(msg) {
    var el = $('#toast');
    el.textContent = msg;
    el.classList.add('on');
    clearTimeout(toast.timer);
    toast.timer = setTimeout(function () { el.classList.remove('on'); }, 2600);
  }

  /* ---------------------------------------------------------------- 팩 */
  function currentPack() {
    return (ATC.design && ATC.design.get(state.packId)) || (ATC.design && ATC.design.current(null)) || null;
  }
  function paintPack() {
    var pack = currentPack();
    if (!pack) return;
    $('#packName').textContent = pack.name;
    var p = pack.palette || {};
    $('#packSwatches').innerHTML = ['bg', 'accent', 'accent2', 'ink'].map(function (k) {
      return '<i style="background:#' + (p[k] || 'ffffff') + '"></i>';
    }).join('');
  }

  function renderPackGrid() {
    var grid = $('#packGrid');
    var q = ($('#packSearch').value || '').trim().toLowerCase();
    var group = grid.getAttribute('data-group') || '';
    var packs = (ATC.design ? ATC.design.list() : []).filter(function (p) {
      if (group && p.group !== group) return false;
      if (!q) return true;
      return (p.name + ' ' + (p.summary || '') + ' ' + (p.family || '')).toLowerCase().indexOf(q) >= 0;
    });
    grid.innerHTML = packs.map(function (p) {
      var pal = p.palette || {};
      var sw = ['bg', 'surface', 'accent', 'accent2', 'ink'].map(function (k) {
        return '<i style="background:#' + (pal[k] || 'fff') + '"></i>';
      }).join('');
      var thumb = p.thumb
        ? '<img class="pack-thumb" src="' + p.thumb + '" alt="" loading="lazy">'
        : '<span class="pack-thumb ph" style="background:#' + (pal.bg || 'E5E7EB') + ';color:#' + (pal.ink || '111') + '">' + (p.name || '').slice(0, 2) + '</span>';
      return '<button type="button" class="pack-card" data-pack="' + p.id + '" aria-pressed="' + (p.id === state.packId) + '">' +
        thumb + (p.recommended ? '<span class="pack-badge">추천</span>' : '') +
        '<span class="pack-meta"><strong>' + C.escHtml(p.name) + '</strong><em>' + C.escHtml(C.truncate(p.summary || '', 52)) + '</em>' +
        '<span class="pack-swatch">' + sw + '</span></span></button>';
    }).join('') || '<p class="pack-empty">해당하는 디자인이 없습니다.</p>';
    $('#packCount').textContent = packs.length + '개';
  }

  function renderPackGroups() {
    var groups = (ATC.design ? ATC.design.groups() : []) || [];
    var el = $('#packGroups');
    el.innerHTML = '<button type="button" data-group="" aria-pressed="true">전체</button>' + groups.map(function (g) {
      return '<button type="button" data-group="' + g.id + '" aria-pressed="false">' + C.escHtml(g.label) + '</button>';
    }).join('');
    $$('button', el).forEach(function (b) {
      b.addEventListener('click', function () {
        $$('button', el).forEach(function (x) { x.setAttribute('aria-pressed', 'false'); });
        b.setAttribute('aria-pressed', 'true');
        $('#packGrid').setAttribute('data-group', b.getAttribute('data-group') || '');
        renderPackGrid();
      });
    });
  }

  /* ---------------------------------------------------------------- 요청 해석 */
  var EXPLICIT = /(ppt|피피티|프레젠테이션|발표\s*자료|슬라이드|워드|word|보고서|기안|제안서|회의록|엑셀|excel|스프레드시트|xlsx|시트)/i;

  function readPrompt() {
    state.prompt = $('#prompt').value;
    var plan = ATC.prompt.parse(state.prompt, state.ctx);
    if (EXPLICIT.test(state.prompt) && !state.manual) {
      state.targets = { ppt: plan.targets.ppt, word: plan.targets.word, excel: plan.targets.excel };
    }
    paintTargets();
    var kindText = { report: '업무 보고서', draft: '기안서', proposal: '제안서', minutes: '회의록' }[plan.docKind];
    var parts = [];
    if (plan.judge && (plan.judge.rules.length || plan.judge.grades.length)) {
      parts.push(plan.judge.grades.length
        ? '등급 ' + plan.judge.grades.length + '단계'
        : plan.judge.rules[0].n + (plan.judge.rules[0].unit || '점') + ' ' + ATC.prompt.OP_TEXT[plan.judge.rules[0].op] + ' ' + plan.judge.yes);
    }
    if (plan.pivot && plan.pivot.requested) parts.push('피벗·집계');
    if (plan.sections.length) parts.push('목차 ' + plan.sections.length + '개');
    $('#promptHint').textContent = parts.length
      ? '요청에서 잡은 것: ' + parts.join(' · ') + ' · 문서는 ' + kindText + '로 씁니다.'
      : '파일을 올리면 그 자료의 수치로 문서를 만듭니다.';
    $$('#examples button').forEach(function (b) {
      b.classList.toggle('used', b.getAttribute('data-fill') === state.prompt.trim());
    });
    paintWebHint();
  }

  function paintTargets() {
    $$('#docTypes .doc-type').forEach(function (b) {
      b.setAttribute('aria-pressed', String(!!state.targets[b.getAttribute('data-doc')]));
    });
    $('#packRow').classList.toggle('off', !state.targets.ppt);
  }

  /* -------------------------------------------------------------- 웹 검색 */
  function paintWebToggle() {
    var box = $('#webSearch');
    if (box) box.checked = !!state.web;
    var row = $('#webRow');
    if (row) row.classList.toggle('off', !state.web);
    var badge = $('#webBadge');
    if (badge) badge.textContent = state.web ? '공개 API' : '꺼짐';
    paintWebHint();
  }

  function paintWebHint() {
    var el = $('#webHint');
    if (!el) return;
    var text = ($('#prompt') && $('#prompt').value) || '';
    if (!state.web) {
      el.textContent = '웹 검색을 꺼 두었습니다. 요청과 올린 자료로만 만듭니다.';
      return;
    }
    if (!text.trim()) {
      el.textContent = '시장·동향·기업·비교 같은 조사 요청이면 공개 자료를 직접 찾아 출처와 함께 넣습니다.';
      return;
    }
    if (ATC.websearch.needsSearch(text)) {
      var plan = ATC.prompt.parse(text, state.ctx);
      var q = ATC.websearch.buildQueries(text, plan).queries;
      el.textContent = '검색 예정: ' + q.join(' · ');
    } else {
      el.textContent = '이 요청은 올린 자료 계산이라 웹 검색을 건너뜁니다. 조사가 필요하면 요청에 "동향"이나 "조사"를 넣어 주세요.';
    }
  }

  function paintWebProgress(stage, data) {
    var el = $('#webProgress');
    if (!el) return;
    if (!stage) {
      el.hidden = true;
      el.innerHTML = '';
      el.classList.remove('done');
      return;
    }
    var queries = (data && data.queries) || [];
    var qHtml = queries.length ? '<div class="wp-queries">' + queries.map(function (q) {
      return '<span>' + C.escHtml(q.q || q) + '</span>';
    }).join('') + '</div>' : '';
    el.hidden = false;

    if (stage === 'done') {
      var w = data || {};
      var n = (w.items || []).length;
      var srcs = ATC.websearch.sourceCount(w);
      var provHtml = (w.providers || []).map(function (p) {
        var cls = p.count ? ' ok' : (p.status === 'fail' ? ' fail' : '');
        return '<span class="wp-chip' + cls + '">' + C.escHtml(p.label) +
          (p.count ? '<b>' + p.count + '</b>' : (p.status === 'fail' ? '<b>실패</b>' : '')) + '</span>';
      }).join('');
      el.classList.add('done');
      el.innerHTML = '<div class="wp-head"><span class="wp-dot"></span><b>' +
        (n || srcs || (w.stats || []).length ? '웹 자료 ' + n + '건 · 출처 ' + srcs + '곳 반영' : '웹 자료를 찾지 못했습니다') +
        '</b><em>' + (w.tookMs ? (w.tookMs / 1000).toFixed(1) + '초' : '') + '</em></div>' + qHtml +
        (provHtml ? '<div class="wp-chips">' + provHtml + '</div>' : '');
      return;
    }
    el.classList.remove('done');
    el.innerHTML = '<div class="wp-head"><span class="wp-dot"></span><b>' +
      (stage === 'search' ? '공개 자료를 찾는 중' : '검색어를 만드는 중') + '</b><em>' +
      queries.length + '개 검색어 · 문헌·백과·통계</em></div>' + qHtml;
  }

  /* ---------------------------------------------------------------- 파일 */
  function fmtKind(kind) {
    return ({ xlsx: 'XLSX', docx: 'DOCX', pptx: 'PPTX', pdf: 'PDF', table: 'TABLE', doc: 'TEXT', image: 'IMG', text: 'TEXT' })[kind] || 'FILE';
  }

  function renderFiles() {
    var list = $('#fileList');
    if (!state.files.length) { list.innerHTML = ''; return; }
    list.innerHTML = state.files.map(function (f, i) {
      var ok = f.info.ok !== false;
      return '<li class="' + (ok ? '' : 'err') + '">' +
        '<span class="fkind">' + fmtKind(f.info.kind) + '</span>' +
        '<span class="fname" title="' + C.escHtml(f.name) + '">' + C.escHtml(f.name) + '</span>' +
        '<span class="fnote">' + C.escHtml(ok ? (f.info.note || '') : (f.info.error || '읽지 못했습니다')) + '</span>' +
        '<button type="button" class="fdel" data-del="' + i + '" aria-label="' + C.escHtml(f.name) + ' 빼기">✕</button>' +
        '</li>';
    }).join('');
    $$('#fileList .fdel').forEach(function (b) {
      b.addEventListener('click', function () {
        state.files.splice(Number(b.getAttribute('data-del')), 1);
        rebuildCtx();
      });
    });
  }

  function rebuildCtx() {
    var tables = [], docs = [], images = [];
    state.files.forEach(function (f) {
      (f.tables || []).forEach(function (t) { tables.push(t); });
      (f.docs || []).forEach(function (d) { docs.push(d); });
      (f.images || []).forEach(function (i) { images.push(i); });
    });
    state.ctx = { tables: tables, docs: docs, images: images, files: state.files.map(function (f) { return f.info; }) };
    renderFiles();
    readPrompt();
  }

  async function addFiles(fileList) {
    var arr = Array.prototype.slice.call(fileList || []);
    if (!arr.length) return;
    var big = arr.filter(function (f) { return f.size > 20 * 1024 * 1024; });
    arr = arr.filter(function (f) { return f.size <= 20 * 1024 * 1024; });
    if (big.length) toast('20MB 가 넘는 파일 ' + big.length + '개는 올리지 않았습니다.');
    if (!arr.length) return;
    var drop = $('#drop');
    drop.classList.add('busy');
    try {
      var res = await ATC.ingest.readFiles(arr);
      arr.forEach(function (f, i) {
        var info = (res.files || [])[i] || { kind: 'text', ok: true, note: '' };
        state.files.push({
          name: f.name,
          info: info,
          tables: (res.tables || []).filter(function (t) { return t.source === f.name; }),
          docs: (res.docs || []).filter(function (d) { return d.name === f.name; }),
          images: (res.images || []).filter(function (im) { return im.name === f.name; })
        });
      });
      (res.errors || []).forEach(function (e) { toast(e.name + ': ' + e.message); });
      rebuildCtx();
    } catch (err) {
      toast('파일을 읽지 못했습니다: ' + (err.message || err));
    } finally {
      drop.classList.remove('busy');
    }
  }

  /* ---------------------------------------------------------------- 생성 */
  function fileBase(title) {
    return C.slug(title || '문서') || 'document';
  }

  function setBusy(on, label) {
    state.busy = on;
    var btn = $('#go');
    btn.classList.toggle('busy', on);
    btn.disabled = on;
    $('.cta-label', btn).textContent = label || '문서 만들기';
  }

  /* ------------------------------------------------------- 문장 다듬기(BYOK)
     키가 있을 때만, 숫자를 하나도 바꾸지 않는 범위에서 문장만 고친다.
     숫자가 달라지면 그 필드는 버리고 원문을 그대로 쓴다. */
  var BANNED_WORDS = ['결론적으로', '종합하면', '살펴보겠습니다', '주목할 만', '시사하는 바가'];

  function numbersIn(text) {
    return (String(text || '').match(/[0-9]+(?:[.,][0-9]+)?/g) || []).join('|');
  }

  function polishFields(report) {
    var out = [];
    if (report.lead) out.push({ path: 'lead' });
    (report.summaryPoints || []).forEach(function (_, i) { out.push({ path: 'summaryPoints.' + i, text: report.summaryPoints[i] }); });
    (report.sections || []).forEach(function (sec, si) {
      if (sec.lead) out.push({ path: 'sections.' + si + '.lead', text: sec.lead });
      (sec.bullets || []).forEach(function (b, bi) { out.push({ path: 'sections.' + si + '.bullets.' + bi, text: b }); });
    });
    var items = out.map(function (o) {
      return { path: o.path, text: o.text === undefined ? (o.path === 'lead' ? report.lead : '') : o.text };
    });
    return items;
  }

  function applyPolished(report, items, refined) {
    var map = {};
    (refined || []).forEach(function (r) { if (r && r.path) map[r.path] = String(r.text || ''); });
    var applied = 0;
    items.forEach(function (it) {
      var next = map[it.path];
      if (!next || next.length < 8) return;
      if (numbersIn(next) !== numbersIn(it.text)) return;   /* 숫자가 바뀌면 버린다 */
      if (BANNED_WORDS.some(function (w) { return next.indexOf(w) >= 0; })) return;
      var parts = it.path.split('.');
      if (parts[0] === 'lead') { report.lead = next; applied++; return; }
      if (parts[0] === 'summaryPoints') { report.summaryPoints[Number(parts[1])] = next; applied++; return; }
      if (parts[0] === 'sections') {
        var sec = report.sections[Number(parts[1])];
        if (!sec) return;
        if (parts[2] === 'lead') { sec.lead = next; applied++; return; }
        if (parts[2] === 'bullets') { sec.bullets[Number(parts[3])] = next; applied++; }
      }
    });
    return applied;
  }

  async function polishWithAI(reports, key) {
    if (!key) return 0;
    var items = [];
    reports.forEach(function (r, ri) {
      polishFields(r.model).forEach(function (it) { items.push({ path: ri + '::' + it.path, text: it.text }); });
    });
    if (!items.length) return 0;
    var body = {
      model: 'gpt-4o-mini',
      temperature: 0.3,
      messages: [
        {
          role: 'system',
          content: '당신은 한국 기업 실무 문서 편집자입니다. 주어진 문장을 더 자연스러운 업무 문체로 다듬습니다. ' +
            '규칙: 1) 숫자·단위·고유명사는 절대 바꾸지 않는다 2) 없는 사실을 더하지 않는다 3) "결론적으로, 종합하면, 살펴보겠습니다, 주목할 만합니다" 같은 상투어를 쓰지 않는다 ' +
            '4) 문장은 40자 안팎으로 짧게 5) 입력과 같은 JSON 배열 [{path, text}] 로만 답한다'
        },
        { role: 'user', content: JSON.stringify(items) }
      ],
      response_format: { type: 'json_object' }
    };
    var ctrl = new AbortController();
    var timer = setTimeout(function () { ctrl.abort(); }, 12000);
    try {
      var res = await fetch('https://api.openai.com/v1/chat/completions', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + key },
        body: JSON.stringify(body),
        signal: ctrl.signal
      });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      var data = await res.json();
      var raw = (data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content) || '';
      var parsed = JSON.parse(raw);
      var list = parsed.items || parsed.data || parsed;
      if (!Array.isArray(list)) return 0;
      var applied = 0;
      reports.forEach(function (r, ri) {
        var mine = list.filter(function (x) { return x && String(x.path || '').indexOf(ri + '::') === 0; })
          .map(function (x) { return { path: String(x.path).slice(String(ri + '::').length), text: x.text }; });
        var own = polishFields(r.model);
        applied += applyPolished(r.model, own, mine);
      });
      return applied;
    } catch (e) {
      return 0;
    } finally {
      clearTimeout(timer);
    }
  }

  async function generate() {
    if (state.busy) return;
    readPrompt();
    var text = ($('#prompt').value || '').trim();
    if (!text && !state.files.length) {
      toast('만들 내용을 한 줄 적어 주세요.');
      $('#prompt').focus();
      return;
    }
    if (!state.targets.ppt && !state.targets.word && !state.targets.excel) {
      toast('문서 종류를 하나 이상 골라 주세요.');
      return;
    }
    setBusy(true, state.web ? '자료 찾는 중' : '만드는 중');
    state.out = { ppt: null, word: null, excel: null };
    state.reqs = null;
    paintRequirements();
    var buildErrors = [];

    await new Promise(function (r) { setTimeout(r, 30); });
    try {
      var plan = ATC.prompt.parse(text, state.ctx);
      plan.author = state.adv.author || '';
      plan.department = state.adv.dept || '';
      if (!plan.title) plan.title = '업무 문서';

      /* 웹 자료 — 실제 공개 API 로 찾은 것만 plan.web 에 담는다 */
      state.webResult = null;
      plan.web = null;
      var wantWeb = !!(state.web && ATC.websearch && ATC.websearch.needsSearch(text));
      if (wantWeb) {
        var qs = ATC.websearch.buildQueries(text, plan).queries.map(function (q) { return { q: q }; });
        paintWebProgress('queries', { queries: qs });
        try {
          var web = await ATC.websearch.collect(text, plan, {
            key: state.adv.key || '',
            onProgress: function (p) {
              if (p && p.stage === 'done') paintWebProgress('done', p.result);
              else if (p) paintWebProgress(p.stage, p);
            }
          });
          plan.web = web;
          state.webResult = web;
          paintWebProgress('done', web);
        } catch (err) {
          plan.web = {
            attempted: true, error: String(err && err.message || err), queries: qs,
            items: [], figures: [], stats: [], providers: [], errors: [String(err && err.message || err)]
          };
          state.webResult = plan.web;
          paintWebProgress('done', plan.web);
        }
      } else if (state.web === false) {
        paintWebProgress(null);
      }

      setBusy(true, '만드는 중');
      var facts = ATC.compose.facts(state.ctx, plan);
      var base = fileBase(plan.title);
      var stamp = C.fmtDate(new Date()).replace(/-/g, '');
      var result = { plan: plan, facts: facts, files: [] };

      /* 문장 다듬기 — 키가 있을 때만, 숫자는 그대로 */
      var drafted = [];
      if (state.targets.ppt) drafted.push({ kind: 'ppt', model: ATC.compose.ppt(facts, plan, state.ctx) });
      if (state.targets.word) drafted.push({ kind: 'word', model: ATC.compose.word(facts, plan) });
      var polished = 0;
      if (state.adv.key) {
        setBusy(true, '문장 다듬는 중');
        polished = await polishWithAI(drafted, state.adv.key);
        setBusy(true, '만드는 중');
      }
      var pptModel = null, wordModel = null;
      drafted.forEach(function (d) { if (d.kind === 'ppt') pptModel = d.model; if (d.kind === 'word') wordModel = d.model; });

      /* 엑셀 모델(수식·시트)은 먼저 만들고, 요청 점검은 이 모델을 실제로 훑어서 한다 */
      var built = null;
      if (state.targets.excel) {
        try {
          built = ATC.sheet.build(facts, plan, state.ctx);
        } catch (err) {
          console.error(err);
          buildErrors.push('엑셀 모델: ' + (err && err.message || err));
        }
      }

      /* 요청 완수 체크리스트 — 프롬프트 지시를 항목으로 떼어 실제 문서와 대조 */
      var reqRes = null;
      if (ATC.requirements) {
        try {
          var items = ATC.requirements.decompose($('#prompt').value || text, plan, state.ctx, { targets: state.targets });
          reqRes = ATC.requirements.verify(items, {
            plan: plan, facts: facts, web: state.webResult,
            ppt: pptModel ? { model: pptModel, pack: currentPack() } : null,
            word: wordModel ? { model: wordModel } : null,
            excel: built ? { model: built.book, mode: built.mode } : null
          });
          ATC.requirements.attach(reqRes, { ppt: pptModel, word: wordModel, book: built ? built.book : null });
        } catch (err) {
          console.error(err);
          reqRes = { items: [], total: 0, met: 0, note: 0, missing: 0, ratio: 100, summary: '점검표를 만들지 못했습니다' };
        }
      }
      state.reqs = reqRes;

      if (state.targets.ppt && pptModel) {
        try {
          var report = pptModel;
          report.footer = C.truncate(plan.title, 26) + ' · ' + facts.dateLabel;
          var pack = currentPack();
          var pptBytes = ATC.pptx.build(report, pack);
          result.ppt = { model: report, pack: pack, bytes: pptBytes, name: base + '_' + stamp + '.pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
        } catch (err) {
          console.error(err);
          buildErrors.push('PPT 파일: ' + (err && err.message || err));
        }
      }
      if (state.targets.word && wordModel) {
        try {
          var docxBytes = ATC.docx.build(wordModel);
          result.word = { model: wordModel, bytes: docxBytes, name: base + '_' + stamp + '.docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };
        } catch (err) {
          console.error(err);
          buildErrors.push('워드 파일: ' + (err && err.message || err));
        }
      }
      if (state.targets.excel && built) {
        try {
          var xlsxBytes = ATC.xlsx.build(built.book);
          result.excel = { model: built.book, mode: built.mode, functions: built.functions || [], bytes: xlsxBytes, name: base + '_' + stamp + '.xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
        } catch (err) {
          console.error(err);
          buildErrors.push('엑셀 파일: ' + (err && err.message || err));
        }
      }

      state.out = { ppt: result.ppt || null, word: result.word || null, excel: result.excel || null };
      state.plan = plan;
      state.facts = facts;
      state.sheetIndex = 0;
      var first = state.out.ppt ? 'ppt' : state.out.word ? 'word' : 'excel';
      state.tab = first;
      paintResult();
      paintRequirements();
      if (window.matchMedia('(max-width: 1080px)').matches) {
        var r = $('#result');
        if (r && r.scrollIntoView) r.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      var webNote = '';
      if (plan.web && plan.web.attempted) {
        var wn = (plan.web.items || []).length + (plan.web.stats || []).length;
        webNote = wn ? ' · 웹 자료 ' + wn + '건 반영' : ' · 웹 자료 없음';
      }
      var reqNote = reqRes && reqRes.total ? ' · 요청 ' + reqRes.total + '건 반영(누락 ' + reqRes.missing + ')' : '';
      if (buildErrors.length) {
        toast('일부 문서를 만들지 못했습니다: ' + buildErrors.join(' / '));
      } else {
        toast((polished
          ? '문서를 만들었습니다 · 문장 ' + polished + '곳을 다듬었습니다(숫자는 그대로).'
          : '문서를 만들었습니다. 미리보기에서 확인하고 내려받으세요.') + webNote + reqNote);
      }
    } catch (err) {
      console.error(err);
      toast('문서를 만들지 못했습니다: ' + (err.message || err));
    } finally {
      setBusy(false);
    }
  }

  function paintRequirements() {
    var el = $('#reqPanel');
    if (!el) return;
    var res = state.reqs;
    if (!res || !res.total) {
      el.hidden = true;
      el.innerHTML = '';
      return;
    }
    el.hidden = false;
    function badge(st) {
      if (st === 'met') return '<span class="req-badge ok">반영</span>';
      if (st === 'note') return '<span class="req-badge note">안내</span>';
      return '<span class="req-badge miss">누락</span>';
    }
    var groups = {};
    (res.items || []).forEach(function (it) {
      if (!groups[it.group]) groups[it.group] = [];
      groups[it.group].push(it);
    });
    var done = res.met + res.note;
    var pct = res.total ? Math.round(done / res.total * 100) : 100;
    var listHtml = Object.keys(groups).map(function (g) {
      return '<li class="req-group"><b>' + C.escHtml(g) + '</b><ul>' + groups[g].map(function (it) {
        return '<li class="req-item ' + (it.status || 'note') + '">' + badge(it.status) +
          '<span class="req-label">' + C.escHtml(it.label) + '</span>' +
          '<span class="req-ev">' + C.escHtml(it.evidence || '') + '</span></li>';
      }).join('') + '</ul></li>';
    }).join('');
    el.innerHTML = '<div class="req-head">' +
      '<div class="req-title"><b>요청 완수 점검</b><em>' + C.escHtml(res.summary) + '</em></div>' +
      '<div class="req-bar" aria-hidden="true"><i style="width:' + pct + '%"></i></div>' +
      '<button type="button" class="req-toggle" aria-expanded="false">항목 보기 (' + res.total + ')</button>' +
      '</div>' +
      (res.missing
        ? '<p class="req-warn">반영하지 못한 항목 ' + res.missing + '건 — 아래 목록에서 “누락”을 확인하세요.</p>'
        : '<p class="req-ok">프롬프트에 적은 지시 ' + res.total + '개를 모두 반영했습니다(누락 0).</p>') +
      '<ul class="req-list" hidden>' + listHtml + '</ul>';
  }

  function paintResult() {
    var has = state.out.ppt || state.out.word || state.out.excel;
    $('#empty').hidden = !!has;
    $('#previewArea').hidden = !has;
    [['ppt', '#cnt-ppt'], ['word', '#cnt-word'], ['excel', '#cnt-excel']].forEach(function (pair) {
      var el = $(pair[1]);
      el.textContent = state.out[pair[0]] ? '1' : '0';
      el.setAttribute('data-zero', state.out[pair[0]] ? '0' : '1');
    });
    $$('#resultTabs .rtab').forEach(function (b) {
      var k = b.getAttribute('data-tab');
      b.setAttribute('aria-selected', String(k === state.tab));
      b.disabled = !state.out[k];
    });
    var dl = $('#dlOne');
    dl.disabled = !state.out[state.tab];
    if (!has) return;

    var plan = state.plan || {};
    var metaBits = ['<b>' + C.escHtml(plan.title || '') + '</b>'];
    if (state.facts && state.facts.hasData) metaBits.push('자료: ' + C.escHtml(C.truncate(state.facts.sourceLabel, 44)));
    else if (state.webResult && state.webResult.attempted && ATC.websearch.sourceCount(state.webResult)) {
      metaBits.push('웹 자료 ' + (state.webResult.items || []).length + '건 · 출처 ' + ATC.websearch.sourceCount(state.webResult) + '곳');
    } else metaBits.push('요청만으로 구성 · 수치는 입력 항목');
    if (state.webResult && state.webResult.attempted) {
      metaBits.push('웹 검색 ' + (state.webResult.queries || []).length + '개 검색어 · ' + ((state.webResult.tookMs || 0) / 1000).toFixed(1) + '초');
    }
    metaBits.push('기준일 ' + C.fmtDate(new Date()));
    $('#previewMeta').innerHTML = metaBits.map(function (m) { return '<span>' + m + '</span>'; }).join('');

    var host = $('#preview');
    if (state.tab === 'ppt' && state.out.ppt) {
      var d = ATC.preview.deck(state.out.ppt.model, state.out.ppt.pack);
      host.innerHTML = d.html;
      $('#previewFoot').innerHTML = '<div>' + d.count + '장 · 16:9 · 표·차트 편집 가능 · 디자인: ' + C.escHtml(state.out.ppt.pack ? state.out.ppt.pack.name : '기본') + '</div>';
      host.appendChild(makeFacts('ppt', state.out.ppt.model));
    } else if (state.tab === 'word' && state.out.word) {
      host.innerHTML = ATC.preview.word(state.out.word.model);
      $('#previewFoot').innerHTML = '<div>A4 · 문서 종류: ' + C.escHtml(ATC.compose.kindLabel(state.out.word.model.kind)) + ' · 머리글·바닥글 페이지 번호</div>';
      host.appendChild(makeFacts('word', state.out.word.model));
    } else if (state.tab === 'excel' && state.out.excel) {
      host.innerHTML = ATC.preview.excel(state.out.excel.model, state.sheetIndex);
      $('#previewFoot').innerHTML = '<div>' + state.out.excel.model.sheets.length + '시트 · ' + (state.out.excel.mode === 'judge' ? '판정 수식' : state.out.excel.mode === 'pivot' ? '피벗·대시보드' : state.out.excel.mode === 'data' ? '자료 집계' : state.out.excel.mode === 'web' ? '웹 자료' : state.out.excel.mode === 'functions' ? '함수 워크북(입력하면 계산)' : '입력 양식') + (state.out.excel.mode === 'web' ? ' · 출처 시트 포함' : ' · 수정하면 다시 계산됩니다') + '</div>';
      host.appendChild(makeFacts('excel', state.out.excel.model));
      $$('.sheet-tab', host).forEach(function (b) {
        b.addEventListener('click', function () {
          state.sheetIndex = Number(b.getAttribute('data-sheet'));
          paintResult();
        });
      });
    }
    $('#downloadRow') && $('#downloadRow').remove();
    var row = document.createElement('div');
    row.id = 'downloadRow';
    row.style.cssText = 'display:flex;gap:8px;flex-wrap:wrap;margin-top:14px';
    Object.keys(state.out).forEach(function (k) {
      if (!state.out[k]) return;
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'ghost-btn';
      b.textContent = ({ ppt: 'PPT 내려받기', word: '워드 내려받기', excel: '엑셀 내려받기' })[k];
      b.addEventListener('click', function () { download(k); });
      row.appendChild(b);
    });
    host.appendChild(row);
  }

  function webCard() {
    var w = state.webResult;
    if (!w || !w.attempted) return null;
    var rows = [], seen = {};
    function add(p, t, u, d) {
      var k = u || t;
      if (!k || seen[k]) return;
      seen[k] = 1;
      rows.push({ p: p, t: t, u: u, d: d });
    }
    (w.items || []).forEach(function (it) { add(it.provider, it.title, it.url, it.date); });
    (w.stats || []).forEach(function (x) { add(x.source, x.label + ' ' + (x.value || ''), x.url, x.year); });

    var card = document.createElement('div');
    card.className = 'fact-card';
    card.style.gridColumn = '1 / -1';
    var head = '웹 출처 ' + rows.length + '곳';
    if (!rows.length) {
      card.innerHTML = '<h4>' + C.escHtml(head) + '</h4><ul class="web-src"><li>' +
        C.escHtml('검색 결과를 받지 못했습니다. ' + (w.errors || []).join(' / ')) + '</li></ul>';
      return card;
    }
    card.innerHTML = '<h4>' + C.escHtml(head) + ' · ' + C.escHtml((w.queries || []).map(function (q) { return q.q; }).join(' · ')) +
      '</h4><ul class="web-src">' + rows.slice(0, 10).map(function (r) {
        var label = C.escHtml(C.truncate((r.p ? r.p + ' · ' : '') + (r.t || ''), 92));
        var link = r.u ? ' <a href="' + C.escHtml(r.u) + '" target="_blank" rel="noopener">원문</a>' : '';
        return '<li>' + label + link + '</li>';
      }).join('') + '</ul>';
    return card;
  }

  function makeFacts(kind, model) {
    var wrap = document.createElement('div');
    wrap.innerHTML = ATC.preview.facts(kind, model, state.plan);
    var factsEl = wrap.firstElementChild;
    var card = webCard();
    if (card && factsEl) factsEl.appendChild(card);
    return wrap;
  }

  function download(kind) {
    var o = state.out[kind];
    if (!o) return;
    C.download(o.name, o.bytes, o.mime);
    toast(o.name + ' 을(를) 내려받았습니다.');
  }

  /* ---------------------------------------------------------------- 초기화 */
  function reset() {
    state.files = [];
    state.ctx = null;
    state.out = { ppt: null, word: null, excel: null };
    state.webResult = null;
    state.reqs = null;
    paintRequirements();
    paintWebProgress(null);
    state.manual = false;
    state.targets = { ppt: true, word: true, excel: true };
    $('#prompt').value = '';
    renderFiles();
    readPrompt();
    paintResult();
  }

  function bind() {
    $('#prompt').addEventListener('input', C.debounce(readPrompt, 220));
    $('#clearPrompt').addEventListener('click', function () { $('#prompt').value = ''; readPrompt(); $('#prompt').focus(); });
    $$('#examples button').forEach(function (b) {
      b.addEventListener('click', function () {
        $('#prompt').value = b.getAttribute('data-fill');
        readPrompt();
        $('#prompt').focus();
      });
    });

    var drop = $('#drop');
    var input = $('#file');
    input.addEventListener('change', function () { addFiles(input.files); input.value = ''; });
    ['dragenter', 'dragover'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); });
    });
    drop.addEventListener('drop', function (e) {
      if (e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files);
    });
    drop.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); }
    });

    $$('#docTypes .doc-type').forEach(function (b) {
      b.addEventListener('click', function () {
        var k = b.getAttribute('data-doc');
        state.targets[k] = !state.targets[k];
        state.manual = true;
        paintTargets();
      });
    });

    var webBox = $('#webSearch');
    if (webBox) {
      webBox.addEventListener('change', function () {
        state.web = !!webBox.checked;
        savePrefs();
        paintWebToggle();
      });
    }

    $('#go').addEventListener('click', generate);
    $('#reset').addEventListener('click', reset);
    $('#dlOne').addEventListener('click', function () { download(state.tab); });
    var reqPanel = $('#reqPanel');
    if (reqPanel) {
      reqPanel.addEventListener('click', function (e) {
        var btn = e.target.closest ? e.target.closest('.req-toggle') : null;
        if (!btn) return;
        var list = $('.req-list', reqPanel);
        if (!list) return;
        var open = list.hidden;
        list.hidden = !open;
        btn.setAttribute('aria-expanded', String(open));
        btn.textContent = (open ? '항목 닫기' : '항목 보기') + ' (' + (state.reqs ? state.reqs.total : 0) + ')';
      });
    }

    $$('#resultTabs .rtab').forEach(function (b) {
      b.addEventListener('click', function () {
        if (!state.out[b.getAttribute('data-tab')]) return;
        state.tab = b.getAttribute('data-tab');
        paintResult();
      });
    });

    /* 팩 모달 */
    var modal = $('#packModal');
    $('#openPacks').addEventListener('click', function () {
      modal.hidden = false;
      renderPackGroups();
      renderPackGrid();
      $('#packSearch').focus();
    });
    $('#closePacks').addEventListener('click', function () { modal.hidden = true; });
    modal.addEventListener('click', function (e) { if (e.target === modal) modal.hidden = true; });
    $('#packSearch').addEventListener('input', C.debounce(renderPackGrid, 160));
    $('#packGrid').addEventListener('click', function (e) {
      var card = e.target.closest ? e.target.closest('.pack-card') : null;
      if (!card) return;
      $$('#packGrid .pack-card').forEach(function (c) { c.setAttribute('aria-pressed', 'false'); });
      card.setAttribute('aria-pressed', 'true');
      state.packId = card.getAttribute('data-pack');
    });
    $('#applyPack').addEventListener('click', function () {
      savePrefs();
      paintPack();
      modal.hidden = true;
      if (state.out.ppt) toast('디자인을 바꿨습니다. 문서 만들기를 다시 누르면 적용됩니다.');
    });

    /* 고급 설정 */
    var adv = $('#advPanel');
    $('#advBtn').addEventListener('click', function () {
      adv.hidden = !adv.hidden;
      $('#advBtn').setAttribute('aria-expanded', String(!adv.hidden));
      if (!adv.hidden) {
        $('#advAuthor').value = state.adv.author || '';
        $('#advDept').value = state.adv.dept || '';
        $('#advKey').value = state.adv.key || '';
        $('#advAuthor').focus();
      }
    });
    $('#closeAdv').addEventListener('click', function () {
      adv.hidden = true;
      $('#advBtn').setAttribute('aria-expanded', 'false');
    });
    $('#saveAdv').addEventListener('click', function () {
      state.adv.author = $('#advAuthor').value.trim();
      state.adv.dept = $('#advDept').value.trim();
      state.adv.key = $('#advKey').value.trim();
      savePrefs();
      adv.hidden = true;
      $('#advBtn').setAttribute('aria-expanded', 'false');
      toast('저장했습니다.');
    });

    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        if (!modal.hidden) modal.hidden = true;
        if (!adv.hidden) { adv.hidden = true; $('#advBtn').setAttribute('aria-expanded', 'false'); }
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') generate();
    });
  }

  function init() {
    loadPrefs();
    if (!ATC.design) {
      toast('디자인 데이터를 불러오지 못했습니다. 새로고침해 주세요.');
    }
    paintPack();
    bind();
    paintWebToggle();
    renderFiles();
    readPrompt();
    paintResult();
  }

  /* 점검·테스트용 창구 — 화면과 같은 함수를 그대로 쓴다 */
  global.DOCAPI = {
    state: state,
    generate: generate,
    setPrompt: function (t) { $('#prompt').value = t; readPrompt(); },
    setTargets: function (t) { state.targets = Object.assign({}, state.targets, t); state.manual = true; paintTargets(); },
    setPack: function (id) { state.packId = id; paintPack(); },
    setWeb: function (on) { state.web = !!on; paintWebToggle(); },
    web: function () { return state.webResult; },
    addFiles: addFiles,
    base64: function (kind) {
      var o = state.out[kind];
      if (!o) return null;
      return { name: o.name, b64: ATC.zip.base64(o.bytes), size: o.bytes.length };
    },
    plan: function () { return ATC.prompt.parse(state.prompt, state.ctx); },
    facts: function () { return state.facts || null; },
    requirements: function () { return state.reqs || null; },
    functions: function () { return (state.out.excel && state.out.excel.functions) || []; }
  };

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})(window);
