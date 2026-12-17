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
    adv: { author: '', dept: '', key: '', provider: 'claude', claudeKey: '', claudeModel: 'claude-opus-5-5', effort: 'high', openaiModel: '' },
    run: null,          /* AI 실행 상태 (단계·체크리스트·출처) */
    aiResult: null,
    testProvider: null  /* 점검용 가짜 제공자 */
  };

  /* ---------------------------------------------------------------- AI 엔진 설정 */
  function aiCfg() {
    var a = state.adv;
    return {
      provider: a.provider === 'openai' ? 'openai' : 'claude',
      claudeKey: a.claudeKey || '', claudeModel: a.claudeModel || 'claude-opus-5-5',
      effort: a.effort || 'high',
      openaiKey: a.key || '', openaiModel: a.openaiModel || '',
      customProvider: state.testProvider || undefined
    };
  }
  function aiOn() { return !!(ATC.ai && (state.testProvider || ATC.ai.available(aiCfg()))); }
  function modelLabel() {
    var c = aiCfg();
    if (state.testProvider) return '테스트 엔진';
    if (c.provider === 'openai') return 'OpenAI ' + (c.openaiModel || 'gpt-5');
    var m = (ATC.ai.CLAUDE_MODELS || []).filter(function (x) { return x.id === c.claudeModel; })[0];
    return m ? m.label.replace(/\s*\(.*\)$/, '') : c.claudeModel;
  }
  function paintEngine() {
    var on = aiOn();
    var chip = $('#aiChip');
    if (chip) {
      chip.classList.toggle('on', on);
      $('span', chip).textContent = on ? modelLabel() : 'AI 엔진 꺼짐';
      chip.title = on ? 'AI 엔진 사용 중 — 눌러서 설정' : 'API 키를 넣으면 AI 엔진(리서치·체크리스트·검증)이 켜집니다';
    }
    var row = $('#engineRow');
    if (row) {
      row.className = 'engine-row' + (on ? ' on' : '');
      row.innerHTML = on
        ? '<b>AI 엔진</b><span>' + C.escHtml(modelLabel()) + ' · 지시사항 체크리스트 → ' + (state.web ? '웹 조사·원문 확인 → ' : '') + '작성 → 자동 검증·보완</span>'
        : '<b>기본 엔진</b><span>규칙 기반으로 바로 만듭니다. 심층 조사와 지시사항 검증은 <button type="button" class="inline-link" id="engineSetup">AI 키 넣기</button></span>';
      var su = $('#engineSetup');
      if (su) su.addEventListener('click', openAdv);
    }
    var note = $('#ctaNote');
    if (note) {
      note.textContent = on
        ? '요청과 첨부 자료 내용은 선택한 AI 제공자 API 로만 전송됩니다. 파일 생성은 이 브라우저 안에서 합니다.'
        : '서버로 보내지 않습니다. 파일은 이 브라우저 안에서만 읽습니다.';
    }
    var badge = $('#webBadge');
    if (badge) badge.textContent = on ? 'AI 웹 검색' : '공개 API';
  }
  function openAdv() {
    var adv = $('#advPanel');
    adv.hidden = false;
    $('#advBtn').setAttribute('aria-expanded', 'true');
    fillAdv();
    var first = state.adv.provider === 'openai' ? $('#advKey') : $('#advClaudeKey');
    if (first) first.focus();
  }
  function fillAdv() {
    $('#advAuthor').value = state.adv.author || '';
    $('#advDept').value = state.adv.dept || '';
    $('#advKey').value = state.adv.key || '';
    $('#advClaudeKey').value = state.adv.claudeKey || '';
    $('#advOpenaiModel').value = state.adv.openaiModel || '';
    $('#advEffort').value = state.adv.effort || 'high';
    var sel = $('#advClaudeModel');
    if (sel && !sel.options.length) {
      (ATC.ai ? ATC.ai.CLAUDE_MODELS : []).forEach(function (m) {
        var o = document.createElement('option'); o.value = m.id; o.textContent = m.label; sel.appendChild(o);
      });
    }
    if (sel) sel.value = state.adv.claudeModel || 'claude-opus-5-5';
    paintProvider(state.adv.provider || 'claude');
  }
  function paintProvider(pv) {
    $$('#advProvider [data-provider]').forEach(function (b) { b.setAttribute('aria-checked', String(b.getAttribute('data-provider') === pv)); });
    $$('#advPanel .prov').forEach(function (d) { d.hidden = d.getAttribute('data-prov') !== pv; });
    $('#advPanel').setAttribute('data-provider', pv);
  }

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
    if (aiOn()) {
      var aiOk = await generateAI(text);
      if (aiOk) return;
    }
    setBusy(true, state.web ? '자료 찾는 중' : '만드는 중');
    state.out = { ppt: null, word: null, excel: null };
    state.aiResult = null;
    if (!state.run || state.run.status !== 'fail') state.run = null;
    paintRun();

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

      if (state.targets.ppt) {
        var report = pptModel || ATC.compose.ppt(facts, plan, state.ctx);
        report.footer = C.truncate(plan.title, 26) + ' · ' + facts.dateLabel;
        var pack = currentPack();
        var pptBytes = ATC.pptx.build(report, pack);
        result.ppt = { model: report, pack: pack, bytes: pptBytes, name: base + '_' + stamp + '.pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
      }
      if (state.targets.word) {
        var wreport = wordModel || ATC.compose.word(facts, plan);
        var docxBytes = ATC.docx.build(wreport);
        result.word = { model: wreport, bytes: docxBytes, name: base + '_' + stamp + '.docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };
      }
      if (state.targets.excel) {
        var built = ATC.sheet.build(facts, plan, state.ctx);
        var xlsxBytes = ATC.xlsx.build(built.book);
        result.excel = { model: built.book, mode: built.mode, bytes: xlsxBytes, name: base + '_' + stamp + '.xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
      }

      state.out = { ppt: result.ppt || null, word: result.word || null, excel: result.excel || null };
      state.plan = plan;
      state.facts = facts;
      state.sheetIndex = 0;
      var first = state.out.ppt ? 'ppt' : state.out.word ? 'word' : 'excel';
      state.tab = first;
      paintResult();
      if (window.matchMedia('(max-width: 1080px)').matches) {
        var r = $('#result');
        if (r && r.scrollIntoView) r.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      var webNote = '';
      if (plan.web && plan.web.attempted) {
        var wn = (plan.web.items || []).length + (plan.web.stats || []).length;
        webNote = wn ? ' · 웹 자료 ' + wn + '건 반영' : ' · 웹 자료 없음';
      }
      toast((polished
        ? '문서를 만들었습니다 · 문장 ' + polished + '곳을 다듬었습니다(숫자는 그대로).'
        : '문서를 만들었습니다. 미리보기에서 확인하고 내려받으세요.') + webNote);
    } catch (err) {
      console.error(err);
      toast('문서를 만들지 못했습니다: ' + (err.message || err));
    } finally {
      setBusy(false);
    }
  }

  /* ---------------------------------------------------------------- AI 생성 */
  var PHASES = [
    { key: 'plan', label: '요구사항 정리' },
    { key: 'research', label: '웹 조사·원문 확인' },
    { key: 'author', label: '문서 작성' },
    { key: 'verify', label: '수식 계산·요구사항 대조' },
    { key: 'repair', label: '보완' }
  ];
  var runAbort = null;

  async function generateAI(text) {
    var targets = ['ppt', 'word', 'excel'].filter(function (k) { return state.targets[k]; });
    var plan0 = ATC.prompt.parse(text, state.ctx);
    state.run = { status: 'run', phases: {}, checklist: [], tools: [], research: null, issues: [], startedAt: Date.now(), error: '' };
    PHASES.forEach(function (p) { state.run.phases[p.key] = { status: 'wait', message: '' }; });
    state.aiResult = null;
    paintRun();
    setBusy(true, 'AI 작업 중');
    runAbort = typeof AbortController !== 'undefined' ? new AbortController() : null;
    var result;
    try {
      result = await ATC.ai.run({
        prompt: text || '첨부한 자료로 문서를 만들어 주세요.', targets: targets, ctx: state.ctx, web: state.web,
        author: state.adv.author || '', department: state.adv.dept || '',
        dateLabel: C.fmtKoreanDate ? C.fmtKoreanDate(new Date()) : C.fmtDate(new Date()),
        signal: runAbort ? runAbort.signal : undefined
      }, aiCfg(), onRunEvent);
    } catch (err) {
      console.error(err);
      var aborted = runAbort && runAbort.signal.aborted;
      state.run.status = 'fail';
      state.run.finishedAt = Date.now();
      state.run.error = aborted ? '작업을 취소했습니다.' : friendlyError(err) + ' 이번 문서는 기본 엔진(규칙 기반)으로 대신 만들었습니다.';
      Object.keys(state.run.phases).forEach(function (k) {   /* 돌던 단계는 멈춤으로 표시 */
        var ph = state.run.phases[k];
        if (ph && ph.status === 'run') { ph.status = 'fail'; ph.message = aborted ? '취소됨' : '중단됨'; }
      });
      paintRun();
      setBusy(false);
      if (aborted) { toast('작업을 취소했습니다.'); return true; }
      toast('AI 엔진 오류: ' + state.run.error + ' — 기본 엔진으로 만듭니다.');
      return false;
    } finally {
      runAbort = null;
    }

    try {
      setBusy(true, '파일 만드는 중');
      var base = fileBase(result.plan.title || plan0.title || '업무 문서');
      var stamp = C.fmtDate(new Date()).replace(/-/g, '');
      var out = { ppt: null, word: null, excel: null };
      if (result.reports.ppt) {
        var pack = currentPack();
        out.ppt = { model: result.reports.ppt, pack: pack, bytes: ATC.pptx.build(result.reports.ppt, pack), name: base + '_' + stamp + '.pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
      }
      if (result.reports.word) {
        out.word = { model: result.reports.word, bytes: ATC.docx.build(result.reports.word), name: base + '_' + stamp + '.docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };
      }
      if (result.excelPrep) {
        var model = { gridPrep: result.excelPrep, sheets: result.excelPrep.sheets.map(function (x) { return { name: x.name }; }) };
        out.excel = { model: model, mode: 'ai', bytes: ATC.xlsx.build({ title: result.plan.title, gridPrep: result.excelPrep }), name: base + '_' + stamp + '.xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
      }
      state.out = out;
      state.plan = Object.assign({}, plan0, { title: result.plan.title || plan0.title });
      state.facts = null;
      state.webResult = null;
      state.aiResult = result;
      state.run.status = 'done';
      state.run.finishedAt = Date.now();
      /* 모두 충족·오류 없음이면 요약 한 줄로 접어 미리보기가 바로 보이게 한다 */
      state.run.collapsed = state.run.checklist.every(function (c) { return c.status === 'met'; }) &&
        !(state.run.issues || []).some(function (x) { return x.level === 'error'; });
      state.sheetIndex = 0;
      state.tab = out.ppt ? 'ppt' : out.word ? 'word' : 'excel';
      paintRun();
      paintResult();
      var met = result.checklist.filter(function (c) { return c.status === 'met'; }).length;
      toast('문서를 만들었습니다 · 요구사항 ' + met + '/' + result.checklist.length + ' 충족' + (result.research && result.research.sources.length ? ' · 출처 ' + result.research.sources.length + '곳' : ''));
    } catch (err2) {
      console.error(err2);
      state.run.status = 'fail';
      state.run.error = '파일을 만들지 못했습니다: ' + (err2.message || err2);
      paintRun();
      toast(state.run.error);
    } finally {
      setBusy(false);
    }
    return true;
  }

  function friendlyError(err) {
    var m = String((err && err.message) || err || '');
    var st = err && (err.status || (err.error && err.error.status));
    if (st === 401 || /401|authentication|invalid x-api-key|Incorrect API key/i.test(m)) return 'API 키가 올바르지 않습니다. 설정에서 키를 확인해 주세요.';
    if (st === 403 || /403|permission/i.test(m)) return '이 키로는 해당 모델이나 기능을 쓸 수 없습니다(권한).';
    if (st === 429 || /429|rate limit/i.test(m)) return '요청이 많아 잠시 막혔습니다. 1분 뒤 다시 시도해 주세요.';
    if (st === 529 || /overloaded/i.test(m)) return 'AI 서버가 붐빕니다. 잠시 뒤 다시 시도해 주세요.';
    if (/credit|billing|balance/i.test(m)) return '크레딧(잔액)이 부족합니다. 제공자 콘솔에서 결제 정보를 확인해 주세요.';
    if (/Failed to fetch|NetworkError|network/i.test(m)) return '네트워크 오류로 AI 서버에 닿지 못했습니다.';
    return m.slice(0, 200);
  }

  function onRunEvent(ev) {
    var run = state.run;
    if (!run || !ev) return;
    var ph = run.phases[ev.phase];
    if (ph) {
      if (ev.status === 'tool') {
        run.tools.push({ tool: ev.tool, query: ev.query });
      } else {
        ph.status = ev.status === 'doc' ? 'run' : ev.status;
        ph.message = ev.message || ph.message;
      }
    }
    if (ev.checklist) run.checklist = ev.checklist.map(function (c) { return Object.assign({}, c); });
    if (ev.research) run.research = ev.research;
    if (ev.issues) run.issues = ev.issues;
    if (ev.phase === 'author' && ev.status === 'doc') setBusy(true, ev.message);
    else if (ev.message && ev.status === 'run') setBusy(true, PHASES.filter(function (p) { return p.key === ev.phase; }).map(function (p) { return p.label; })[0] || 'AI 작업 중');
    paintRun();
  }

  var STATUS_LABEL = { met: '충족', partial: '일부', missing: '누락', claimed: '작성 보고', unknown: '확인 필요', pending: '대기' };
  function paintRun() {
    var box = $('#aiRun');
    if (!box) return;
    var run = state.run;
    if (!run) { box.hidden = true; box.innerHTML = ''; return; }
    box.hidden = false;
    var e = C.escHtml;
    var html = [];
    var secs = run.finishedAt ? Math.round((run.finishedAt - run.startedAt) / 1000) : Math.round((Date.now() - run.startedAt) / 1000);
    var head = run.status === 'run' ? 'AI가 작업하는 중' : run.status === 'done' ? '작업 완료' : '작업 중단';
    html.push('<div class="run-head"><div><strong>' + e(head) + '</strong><span>' + e(modelLabel()) + (run.status !== 'run' ? ' · ' + secs + '초' : '') +
      (state.aiResult && state.aiResult.usage ? ' · 토큰 ' + C.fmtNum(state.aiResult.usage.input + state.aiResult.usage.output, 0) : '') + '</span></div>' +
      (run.status === 'run' ? '<button type="button" class="text-btn" id="cancelRun">취소</button>' : '<button type="button" class="text-btn" id="toggleRun">' + (run.collapsed ? '자세히' : '접기') + '</button>') + '</div>');
    if (run.error) html.push('<div class="run-error">' + e(run.error) + '</div>');
    if (!run.collapsed || run.status === 'run') {
      html.push('<ol class="run-steps">' + PHASES.map(function (p) {
        var st = run.phases[p.key] || { status: 'wait' };
        return '<li class="st-' + e(st.status) + '"><i aria-hidden="true"></i><b>' + e(p.label) + '</b><span>' + e(st.message || '') + '</span></li>';
      }).join('') + '</ol>');
      if (run.tools.length) {
        html.push('<div class="run-tools"><em>검색·열람 ' + run.tools.length + '회</em>' + run.tools.slice(-8).map(function (t) {
          return '<span title="' + e(t.query) + '">' + (t.tool === 'web_fetch' ? '📄 ' : '🔎 ') + e(C.truncate(t.query, 38)) + '</span>';
        }).join('') + '</div>');
      }
    }
    var showList = run.checklist;
    if (run.checklist.length && run.collapsed && run.status !== 'run') {
      showList = run.checklist.filter(function (c) { return c.status !== 'met'; });
      var nMet = run.checklist.length - showList.length;
      var nSrc = run.research && run.research.sources ? run.research.sources.length : 0;
      html.push('<div class="run-mini"><span class="ck-badge">' + (showList.length ? '확인 필요' : '모두 충족') + '</span>지시사항 ' + nMet + ' / ' + run.checklist.length + ' 충족' +
        (nSrc ? ' · 확인한 출처 ' + nSrc + '곳' : '') + (run.tools.length ? ' · 검색·열람 ' + run.tools.length + '회' : '') + '</div>');
    }
    if (showList.length) {
      var met = run.checklist.filter(function (c) { return c.status === 'met'; }).length;
      html.push('<div class="run-check"><h4>지시사항 체크리스트 <span>' + met + ' / ' + run.checklist.length + '</span></h4><ul>' + showList.map(function (c) {
        return '<li class="ck-' + e(c.status) + '"><span class="ck-badge">' + e(STATUS_LABEL[c.status] || c.status) + '</span>' +
          '<span class="ck-text"><b>' + e(c.id) + '</b> ' + e(c.text) + (c.implicit ? ' <em>(암묵적)</em>' : '') +
          (c.note && c.status !== 'pending' ? '<small>' + e(C.truncate(c.note, 140)) + '</small>' : '') +
          (c.fix && c.status !== 'met' && run.status !== 'run' ? '<small class="ck-fix">남은 일: ' + e(C.truncate(c.fix, 140)) + '</small>' : '') + '</span>' +
          '<span class="ck-docs">' + (c.docs || []).map(function (d) { return '<i>' + ({ ppt: 'P', word: 'W', excel: 'X' })[d] + '</i>'; }).join('') + '</span></li>';
      }).join('') + '</ul></div>');
    }
    var rs = run.research;
    if (run.collapsed && run.status !== 'run') rs = null;
    if (rs && (rs.sources || []).length) {
      html.push('<details class="run-src"' + (run.status === 'done' ? '' : ' open') + '><summary>확인한 출처 ' + rs.sources.length + '곳' + (rs.dropped ? ' · 확인 안 된 사실 ' + rs.dropped + '개 제외' : '') + '</summary><ol>' +
        rs.sources.map(function (s2) {
          return '<li><a href="' + e(s2.url) + '" target="_blank" rel="noopener">' + e(C.truncate(s2.title || s2.url, 80)) + '</a>' +
            '<span>' + e([s2.publisher, s2.date].filter(Boolean).join(' · ')) + (s2.fetched ? ' · 원문 확인' : '') + '</span></li>';
        }).join('') + '</ol>' + ((rs.gaps || []).length ? '<p class="run-gaps">확인하지 못한 것: ' + e(rs.gaps.join(' / ')) + '</p>' : '') + '</details>');
    } else if (rs && rs.error) {
      html.push('<div class="run-error soft">웹 조사 실패: ' + e(rs.error) + ' — 조사 없이 작성했습니다.</div>');
    }
    var errs = (run.issues || []).filter(function (x) { return x.level === 'error'; });
    if (run.status !== 'run' && errs.length) {
      html.push('<div class="run-issues"><b>남은 자동 점검 오류 ' + errs.length + '건</b><ul>' + errs.slice(0, 6).map(function (x) {
        return '<li>[' + e(({ ppt: 'PPT', word: 'Word', excel: 'Excel' })[x.doc] || x.doc) + '] ' + e(x.where ? x.where + ' — ' : '') + e(C.truncate(x.message, 120)) + '</li>';
      }).join('') + '</ul></div>');
    }
    box.innerHTML = html.join('');
    var cancel = $('#cancelRun');
    if (cancel) cancel.addEventListener('click', function () { if (runAbort) runAbort.abort(); });
    var tg = $('#toggleRun');
    if (tg) tg.addEventListener('click', function () { run.collapsed = !run.collapsed; paintRun(); });
    if (run.status === 'run') {
      $('#empty').hidden = true;
      clearTimeout(paintRun.t);
      paintRun.t = setTimeout(function () { if (state.run === run && run.status === 'run') paintRun(); }, 1000);
    }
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
    if (state.aiResult) {
      var ar = state.aiResult;
      metaBits.push('AI 엔진 · ' + C.escHtml(modelLabel()));
      if (ar.research && ar.research.sources.length) metaBits.push('확인한 출처 ' + ar.research.sources.length + '곳');
      metaBits.push('요구사항 ' + ar.checklist.filter(function (c) { return c.status === 'met'; }).length + '/' + ar.checklist.length + ' 충족');
    } else if (state.facts && state.facts.hasData) metaBits.push('자료: ' + C.escHtml(C.truncate(state.facts.sourceLabel, 44)));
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
      $('#previewFoot').innerHTML = '<div>A4 · 문서 종류: ' + C.escHtml(state.out.word.model.typeLabel || ATC.compose.kindLabel(state.out.word.model.kind)) + ' · 머리글·바닥글 페이지 번호</div>';
      host.appendChild(makeFacts('word', state.out.word.model));
    } else if (state.tab === 'excel' && state.out.excel) {
      host.innerHTML = ATC.preview.excel(state.out.excel.model, state.sheetIndex);
      $('#previewFoot').innerHTML = state.out.excel.mode === 'ai'
        ? '<div>' + state.out.excel.model.sheets.length + '시트 · 수식 ' + state.out.excel.model.gridPrep.formulaCount + '개 · Excel 에서 열면 전체 다시 계산</div>'
        : '<div>' + state.out.excel.model.sheets.length + '시트 · ' + (state.out.excel.mode === 'judge' ? '판정 수식' : state.out.excel.mode === 'pivot' ? '피벗·대시보드' : state.out.excel.mode === 'data' ? '자료 집계' : state.out.excel.mode === 'web' ? '웹 자료' : '입력 양식') + (state.out.excel.mode === 'web' ? ' · 출처 시트 포함' : ' · 수정하면 다시 계산됩니다') + '</div>';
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
    state.run = null;
    state.aiResult = null;
    paintRun();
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
        paintEngine();
      });
    }

    $('#go').addEventListener('click', generate);
    $('#reset').addEventListener('click', reset);
    $('#dlOne').addEventListener('click', function () { download(state.tab); });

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

    /* 설정 */
    var adv = $('#advPanel');
    $('#advBtn').addEventListener('click', function () {
      if (adv.hidden) openAdv();
      else { adv.hidden = true; $('#advBtn').setAttribute('aria-expanded', 'false'); }
    });
    $('#aiChip').addEventListener('click', openAdv);
    $('#closeAdv').addEventListener('click', function () {
      adv.hidden = true;
      $('#advBtn').setAttribute('aria-expanded', 'false');
    });
    $$('#advProvider [data-provider]').forEach(function (b) {
      b.addEventListener('click', function () { paintProvider(b.getAttribute('data-provider')); });
    });
    $('#saveAdv').addEventListener('click', function () {
      state.adv.author = $('#advAuthor').value.trim();
      state.adv.dept = $('#advDept').value.trim();
      state.adv.key = $('#advKey').value.trim();
      state.adv.claudeKey = $('#advClaudeKey').value.trim();
      state.adv.claudeModel = $('#advClaudeModel').value || 'claude-opus-5-5';
      state.adv.openaiModel = $('#advOpenaiModel').value.trim();
      state.adv.effort = $('#advEffort').value || 'high';
      state.adv.provider = adv.getAttribute('data-provider') || 'claude';
      savePrefs();
      adv.hidden = true;
      $('#advBtn').setAttribute('aria-expanded', 'false');
      paintEngine();
      toast(aiOn() ? '저장했습니다 · AI 엔진: ' + modelLabel() : '저장했습니다 · 키가 없어 기본 엔진으로 만듭니다.');
    });
    $('#clearKeys').addEventListener('click', function () {
      state.adv.key = ''; state.adv.claudeKey = '';
      $('#advKey').value = ''; $('#advClaudeKey').value = '';
      savePrefs();
      paintEngine();
      toast('이 브라우저에 저장된 API 키를 지웠습니다.');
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
    paintEngine();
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
    /* AI 경로 점검용 — 가짜 제공자를 꽂으면 키 없이 전체 흐름을 돌려 볼 수 있다 */
    setTestProvider: function (p) { state.testProvider = p || null; paintEngine(); },
    aiResult: function () { return state.aiResult; },
    run: function () { return state.run; }
  };

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})(window);
