/* ==========================================================================
   문서 자동화 · ai-engine.js
   AI 작성 엔진 — 프롬프트의 지시를 하나도 빠뜨리지 않도록 단계를 나눈다.

     1) 계획   지시를 요구사항 체크리스트(R1, R2 …)로 쪼갠다
     2) 조사   웹 검색·페이지 읽기로 사실과 출처를 모은다 (실제로 열어 본 URL만 출처로 인정)
     3) 작성   문서마다(PPT·Word·Excel) 구조화된 JSON 스펙을 만든다
     4) 검증   엑셀 수식을 자체 엔진으로 계산해 오류를 찾고, 요구사항 충족 여부를 다시 검토한다
     5) 보완   빠졌거나 틀린 것을 한 번 더 고친다

   제공자: Claude(공식 SDK, 브라우저 번들) · OpenAI(Responses API)
   키는 이 브라우저(localStorage)에만 있고, 요청은 브라우저에서 제공자 API로 직접 간다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});

  var CLAUDE_MODELS = [
    { id: 'claude-opus-5-5', label: 'Claude Opus 5.5 (권장 · 가장 정확)' },
    { id: 'claude-sonnet-5-5', label: 'Claude Sonnet 5.5 (빠름)' },
    { id: 'claude-haiku-5-5', label: 'Claude Haiku 5.5 (가장 저렴)' }
  ];
  var DEFAULTS = { provider: 'claude', claudeModel: 'claude-opus-5-5', effort: 'high', openaiModel: 'gpt-5' };

  /* ------------------------------------------------------------ SDK 로딩 */
  var sdkPromise = null;
  function loadClaudeSdk() {
    if (global.AnthropicSDK) return Promise.resolve(global.AnthropicSDK);
    if (sdkPromise) return sdkPromise;
    sdkPromise = new Promise(function (resolve, reject) {
      if (typeof document === 'undefined') { reject(new Error('Claude SDK 를 불러올 수 없습니다.')); return; }
      var s = document.createElement('script');
      s.src = 'js/vendor/anthropic-sdk.js';
      s.onload = function () { global.AnthropicSDK ? resolve(global.AnthropicSDK) : reject(new Error('Claude SDK 로딩 실패')); };
      s.onerror = function () { sdkPromise = null; reject(new Error('Claude SDK 파일을 불러오지 못했습니다.')); };
      document.head.appendChild(s);
    });
    return sdkPromise;
  }

  /* ------------------------------------------------------------ JSON 파싱 */
  /** 모델 답에서 JSON 객체를 꺼낸다 — 코드펜스·앞뒤 설명·끝 쉼표를 견딘다 */
  function parseJson(text) {
    var t = String(text || '').trim();
    var fence = t.match(/```(?:json)?\s*([\s\S]*?)```/i);
    if (fence && fence[1].indexOf('{') >= 0) t = fence[1];
    var a = t.indexOf('{');
    if (a < 0) throw new Error('JSON 이 없습니다');
    /* 괄호 짝을 맞춰 첫 번째 완결된 객체를 자른다 */
    var depth = 0, inStr = false, esc = false, end = -1;
    for (var i = a; i < t.length; i++) {
      var ch = t[i];
      if (inStr) {
        if (esc) esc = false;
        else if (ch === '\\') esc = true;
        else if (ch === '"') inStr = false;
        continue;
      }
      if (ch === '"') inStr = true;
      else if (ch === '{' || ch === '[') depth++;
      else if (ch === '}' || ch === ']') { depth--; if (depth === 0) { end = i; break; } }
    }
    var body = end > 0 ? t.slice(a, end + 1) : t.slice(a);
    try { return JSON.parse(body); } catch (e1) {
      var fixed = body
        .replace(/,\s*([}\]])/g, '$1')                 /* 끝 쉼표 */
        .replace(/[\u201C\u201D]/g, '"')               /* 둥근 따옴표 */
        .replace(/\bNaN\b|\bInfinity\b/g, 'null');
      try { return JSON.parse(fixed); } catch (e2) {
        var err = new Error('JSON 형식 오류: ' + e1.message);
        err.raw = body;
        throw err;
      }
    }
  }

  /* ------------------------------------------------------------ 제공자: Claude */
  function claudeProvider(cfg) {
    var clientP = null;
    function client() {
      if (!clientP) {
        clientP = loadClaudeSdk().then(function (SDK) {
          return new SDK({ apiKey: cfg.claudeKey, dangerouslyAllowBrowser: true, maxRetries: 2, timeout: 15 * 60 * 1000 });
        });
      }
      return clientP;
    }
    /**
     * 한 번의 대화 호출. 서버 도구(웹 검색·페이지 읽기)가 길어지면 pause_turn 으로 끊기므로
     * 받은 내용을 그대로 이어 붙여 다시 보낸다.
     */
    async function call(o) {
      var c = await client();
      var messages = [{ role: 'user', content: o.user }];
      var blocks = [];
      var usage = { input: 0, output: 0 };
      for (var round = 0; round < 8; round++) {
        var params = {
          model: cfg.claudeModel || DEFAULTS.claudeModel,
          max_tokens: o.maxTokens || 16000,
          system: o.system,
          messages: messages,
          thinking: { type: 'adaptive' },
          output_config: { effort: o.effort || cfg.effort || DEFAULTS.effort },
          /* 정책상 거절되면 서버가 대체 모델로 자동 재시도 */
          betas: ['server-side-fallback-2026-07-01'],
          fallbacks: 'default'
        };
        if (o.tools) params.tools = o.tools;
        if (o.signal && o.signal.aborted) throw new Error('취소했습니다');
        var stream = c.beta.messages.stream(params, o.signal ? { signal: o.signal } : undefined);
        if (o.onDelta) {
          stream.on('text', function (d) { o.onDelta(d); });
        }
        if (o.onBlock) {
          stream.on('contentBlock', function (b) { o.onBlock(b); });
        }
        var msg = await stream.finalMessage();
        if (msg.usage) { usage.input += msg.usage.input_tokens || 0; usage.output += msg.usage.output_tokens || 0; }
        blocks = blocks.concat(msg.content || []);
        if (msg.stop_reason === 'pause_turn') {
          messages = messages.concat([{ role: 'assistant', content: msg.content }]);
          continue;
        }
        if (msg.stop_reason === 'refusal') throw new Error('모델이 이 요청을 처리하지 않았습니다(안전 정책). 요청 문구를 바꿔 다시 시도해 주세요.');
        var text = (msg.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
        if (msg.stop_reason === 'max_tokens' && o.expectJson) {
          var e = new Error('답이 길이 한도에서 잘렸습니다');
          e.truncated = true; e.text = text;
          throw e;
        }
        return { text: text, blocks: blocks, usage: usage, model: msg.model };
      }
      throw new Error('조사 단계가 너무 길어졌습니다(도구 호출 반복).');
    }
    return {
      name: 'claude',
      label: 'Claude',
      call: call,
      webTools: function (maxSearch) {
        return [
          { type: 'web_search_20260318', name: 'web_search', max_uses: maxSearch || 8,
            user_location: { type: 'approximate', country: 'KR', timezone: 'Asia/Seoul' } },
          { type: 'web_fetch_20260318', name: 'web_fetch', max_uses: 6 }
        ];
      },
      /** 실제로 검색 결과로 받았거나 열어 본 URL — 출처 검증에 쓴다 */
      retrieved: function (blocks) {
        var out = {};
        (blocks || []).forEach(function (b) {
          if (b.type === 'web_search_tool_result' && Array.isArray(b.content)) {
            b.content.forEach(function (r) {
              if (r && r.url) out[normUrl(r.url)] = { url: r.url, title: r.title || '', age: r.page_age || '' };
            });
          }
          if (b.type === 'web_fetch_tool_result' && b.content && b.content.url) {
            var u = b.content.url;
            var title = (b.content.content && b.content.content.title) || '';
            out[normUrl(u)] = { url: u, title: title, fetched: true, at: b.content.retrieved_at || '' };
          }
        });
        return out;
      },
      toolErrors: function (blocks) {
        var errs = [];
        (blocks || []).forEach(function (b) {
          if ((b.type === 'web_search_tool_result' || b.type === 'web_fetch_tool_result') && b.content && !Array.isArray(b.content) && b.content.error_code) {
            errs.push(b.type.replace('_tool_result', '') + ': ' + b.content.error_code);
          }
        });
        return errs;
      },
      searches: function (blocks) {
        return (blocks || []).filter(function (b) { return b.type === 'server_tool_use'; }).map(function (b) {
          return { tool: b.name, query: (b.input && (b.input.query || b.input.url)) || '' };
        });
      }
    };
  }

  /* ------------------------------------------------------------ 제공자: OpenAI */
  function openaiProvider(cfg) {
    async function call(o) {
      var body = {
        model: cfg.openaiModel || DEFAULTS.openaiModel,
        input: [{ role: 'system', content: o.system }, { role: 'user', content: o.user }],
        max_output_tokens: o.maxTokens || 16000
      };
      if (o.tools) { body.tools = o.tools; body.include = ['web_search_call.action.sources']; }
      if (o.expectJson && !o.tools) body.text = { format: { type: 'json_object' } };
      var res = await fetch('https://api.openai.com/v1/responses', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + cfg.openaiKey },
        body: JSON.stringify(body),
        signal: o.signal
      });
      var data = await res.json().catch(function () { return {}; });
      if (!res.ok) throw new Error('OpenAI ' + res.status + ': ' + ((data.error && data.error.message) || res.statusText));
      var text = '';
      var blocks = data.output || [];
      blocks.forEach(function (item) {
        if (item.type === 'message') (item.content || []).forEach(function (c) { if (c.type === 'output_text') text += c.text; });
      });
      if (data.status === 'incomplete' && o.expectJson) {
        var e = new Error('답이 길이 한도에서 잘렸습니다'); e.truncated = true; e.text = text; throw e;
      }
      return { text: text, blocks: blocks, usage: { input: (data.usage && data.usage.input_tokens) || 0, output: (data.usage && data.usage.output_tokens) || 0 }, model: data.model };
    }
    return {
      name: 'openai',
      label: 'OpenAI',
      call: call,
      webTools: function () { return [{ type: 'web_search' }]; },
      retrieved: function (blocks) {
        var out = {};
        (blocks || []).forEach(function (item) {
          if (item.type === 'message') (item.content || []).forEach(function (c) {
            (c.annotations || []).forEach(function (a) { if (a.type === 'url_citation' && a.url) out[normUrl(a.url)] = { url: a.url, title: a.title || '' }; });
          });
          if (item.type === 'web_search_call' && item.action && item.action.sources) {
            item.action.sources.forEach(function (s) { if (s.url) out[normUrl(s.url)] = { url: s.url, title: s.title || '' }; });
          }
        });
        return out;
      },
      toolErrors: function () { return []; },
      searches: function (blocks) {
        return (blocks || []).filter(function (b) { return b.type === 'web_search_call'; }).map(function (b) {
          return { tool: 'web_search', query: (b.action && b.action.query) || '' };
        });
      }
    };
  }

  function normUrl(u) {
    return String(u || '').trim().replace(/^https?:\/\//i, '').replace(/^www\./i, '').replace(/[#?].*$/, '').replace(/\/+$/, '').toLowerCase();
  }

  function providerFor(cfg) {
    if (cfg.customProvider) return cfg.customProvider;     /* 테스트·확장용 */
    if (cfg.provider === 'openai') {
      if (!cfg.openaiKey) throw new Error('OpenAI API 키가 없습니다.');
      return openaiProvider(cfg);
    }
    if (!cfg.claudeKey) throw new Error('Claude API 키가 없습니다.');
    return claudeProvider(cfg);
  }
  function available(cfg) {
    cfg = cfg || {};
    if (cfg.provider === 'openai') return !!cfg.openaiKey;
    return !!cfg.claudeKey;
  }

  /** JSON 을 기대하는 호출 — 깨지면 한 번 고쳐 달라고 다시 묻는다 */
  async function callJson(p, o) {
    var first;
    try {
      first = await p.call(Object.assign({}, o, { expectJson: true }));
      return { json: parseJson(first.text), res: first };
    } catch (err) {
      var broken = err.truncated ? err.text : (err.raw || (first && first.text) || '');
      if (!broken && !err.truncated && !/JSON/.test(String(err.message))) throw err;
      var hint = err.truncated
        ? 'Your previous answer was cut off at the length limit. Produce the complete JSON again, more compactly (shorter prose, fewer rows where the brief allows), and make sure it is complete and valid.'
        : 'Your previous answer was not valid JSON (' + err.message + '). Return the same content as one valid JSON object, nothing else.';
      var again = await p.call(Object.assign({}, o, {
        expectJson: true,
        user: o.user + '\n\n---\n' + hint + (broken ? '\n\nPrevious answer (for reference):\n' + String(broken).slice(0, 20000) : '')
      }));
      return { json: parseJson(again.text), res: again };
    }
  }

  /* ------------------------------------------------------------ 입력 정리 */
  function today() {
    var d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  /** 첨부 파일 → 모델에 줄 요약 (표는 T1, T2 … 이름으로 엑셀에서 통째로 끌어 쓸 수 있다) */
  function contextOf(ctx, budget) {
    budget = budget || 60000;
    if (!ctx) return { text: '', tables: [] };
    var out = [];
    var tables = (ctx.tables || []).slice(0, 12).map(function (t, i) {
      return { id: 'T' + (i + 1), name: t.name || ('표 ' + (i + 1)), headers: t.headers || [], rows: t.rows || [] };
    });
    tables.forEach(function (t) {
      var head = '### ' + t.id + ' — ' + t.name + ' (' + t.rows.length + '행 × ' + t.headers.length + '열)\n';
      var maxRows = t.rows.length > 80 ? 40 : t.rows.length;
      var lines = [t.headers.join('\t')].concat(t.rows.slice(0, maxRows).map(function (r) { return r.map(function (v) { return v === null || v === undefined ? '' : String(v); }).join('\t'); }));
      if (t.rows.length > maxRows) lines.push('… (이하 ' + (t.rows.length - maxRows) + '행 생략 — 엑셀에서는 {"table":"' + t.id + '"} 로 전체 행을 넣을 수 있음)');
      out.push(head + lines.join('\n'));
    });
    (ctx.docs || []).slice(0, 6).forEach(function (d, i) {
      var text = String(d.text || '').slice(0, 12000);
      if (text) out.push('### 문서 D' + (i + 1) + ' — ' + (d.name || '') + '\n' + text);
    });
    if ((ctx.images || []).length) out.push('### 사진 ' + ctx.images.length + '장 (문서에 자동 첨부됨): ' + ctx.images.map(function (im) { return im.name || ''; }).join(', '));
    var text = out.join('\n\n');
    if (text.length > budget) text = text.slice(0, budget) + '\n… (첨부 내용이 길어 일부만 전달)';
    return { text: text, tables: tables };
  }

  var LANG_RULE = 'Write every piece of document text in the same language as the user\'s request (Korean request → natural, professional Korean business writing; avoid translationese).';

  /* ------------------------------------------------------------ 1) 계획 */
  var PLAN_SYSTEM = [
    'You are the planning stage of a document-automation agent that produces PowerPoint, Word and Excel files from a user\'s request.',
    'Your job: read the request and turn every instruction in it into an explicit, checkable requirement, so that later stages can be verified against it and nothing the user asked for is lost.',
    'Split compound sentences into separate requirements. Keep the user\'s own wording where possible. Include formatting, length, tone, audience, data, formula, chart and design instructions, and constraints like "only", "must", "don\'t". Add implicit requirements only when they clearly follow from the request (mark them implicit) — never invent scope the user did not ask for.',
    'Decide whether factual web research is needed (current facts, statistics, market data, laws, prices, recent events, named organisations) and list focused research questions.',
    LANG_RULE,
    'Answer with one JSON object only.'
  ].join('\n');

  function planUser(input) {
    return [
      '오늘 날짜: ' + today(),
      '만들 문서: ' + input.targets.join(', '),
      input.web ? '웹 조사: 허용' : '웹 조사: 사용자가 끔 (조사 질문은 비워 둘 것)',
      input.context ? '첨부 자료가 있음 (아래 요약)' : '첨부 자료 없음',
      '',
      '<request>',
      input.prompt,
      '</request>',
      input.context ? '\n<attachments>\n' + input.context.slice(0, 20000) + '\n</attachments>' : '',
      '',
      'Return JSON with this shape:',
      '{',
      '  "title": "document title",',
      '  "topic": "one-line description of the subject",',
      '  "audience": "who will read it", "tone": "e.g. 보고용 간결체",',
      '  "docKind": "report | draft | proposal | minutes | research | plan | guide | other",',
      '  "length": { "pptSlides": number|null, "wordPages": number|null, "excelSheets": number|null },',
      '  "requirements": [ { "id": "R1", "text": "one checkable requirement", "docs": ["ppt","word","excel"], "type": "content|data|formula|chart|format|length|tone|design|other", "implicit": false } ],',
      '  "needsResearch": true|false,',
      '  "researchQuestions": ["specific question", "..."],',
      '  "excelIdeas": "if excel is requested: which sheets, tables, formulas and charts would fully serve the request",',
      '  "outline": "short outline of the key messages the documents should carry"',
      '}',
      'requirements.docs lists which of the requested documents each requirement applies to (only from: ' + input.targets.join(', ') + ').'
    ].join('\n');
  }

  /* ------------------------------------------------------------ 2) 조사 */
  var RESEARCH_SYSTEM = [
    'You are the research stage of a document-automation agent. Use web search and web fetch to answer the research questions with accurate, current, verifiable facts.',
    'Prefer primary and authoritative sources: government and statistics agencies, regulators, official company filings and press releases, international organisations, peer-reviewed or well-known research firms, major news outlets. Open (fetch) the most important pages to confirm the exact figures rather than relying on search snippets.',
    'Record each fact with the exact number, unit, period/date and the source it came from. If sources disagree, say so and prefer the most authoritative and most recent. If you could not verify something, list it under gaps instead of guessing.',
    'Only cite URLs you actually saw in search results or fetched in this session.',
    'Today is ' + today() + '. Note how recent each figure is.',
    LANG_RULE,
    'Finish with one JSON object only (after your tool use).'
  ].join('\n');

  function researchUser(input, plan) {
    return [
      '<request>', input.prompt, '</request>',
      '',
      '주제: ' + (plan.topic || plan.title || ''),
      '조사 질문:',
      (plan.researchQuestions || []).map(function (q, i) { return (i + 1) + '. ' + q; }).join('\n'),
      '',
      'Return JSON:',
      '{',
      '  "summary": "3-6 sentence synthesis of what the research established",',
      '  "sources": [ { "id": 1, "title": "page title", "publisher": "organisation", "date": "YYYY-MM or YYYY-MM-DD if known", "url": "https://..." } ],',
      '  "findings": [ { "fact": "precise statement with number and unit", "value": "number as text if any", "period": "the year/date the number refers to", "source": 1 } ],',
      '  "gaps": ["what could not be verified"]',
      '}',
      'Aim for 8-25 findings that directly serve the request; every finding must point to a source id.'
    ].join('\n');
  }

  /* ------------------------------------------------------------ 3) 작성 — 스키마 */
  var PPT_SCHEMA = [
    'PowerPoint spec (JSON):',
    '{',
    '  "title": "deck title", "subtitle": "one line", "typeLabel": "e.g. 경영 보고 / 리서치 브리핑 / 제안서",',
    '  "toc": [ { "title": "chapter", "note": "what it covers" } ],          // include when the deck has 7+ content slides',
    '  "slides": [ <content slides, in order — cover, table of contents and closing are added automatically> ],',
    '  "closing": { "kicker": "NEXT STEP", "title": "closing message", "lead": "one or two sentences" },',
    '  "coverage": [ { "id": "R1", "where": "slide 3, 5" } ]',
    '}',
    'Every slide: { "layout": one of the layouts below, "title": a full-sentence takeaway headline (what the reader should conclude, max ~40 Korean characters), "kicker": optional short section label, "lead": optional one-sentence context, "source": short source label like "통계청(2026)" when the slide uses researched facts, "note": optional footnote }',
    'Layouts and their fields:',
    '- "summary": "lead" (the key conclusion), "kpis": [ {"label","value","note"} ] (2-4), "bullets": 3-5 key points. Use as the first content slide.',
    '- "bullets": "bullets": 3-6 items, each either a string or {"title","body"} (title ≤ 14 chars, body 1-2 sentences).',
    '- "cards": "items": 2-6 {"title","body","value"(optional big number)}. Good for categories, options, pillars.',
    '- "compare": "left" and "right": {"title","bullets":[...],"highlight":true for the recommended side}, "verdict": one-sentence conclusion.',
    '- "process": "steps": 3-6 {"title","body"}. Sequential procedures.',
    '- "timeline": "milestones": 3-6 {"when","title","body"}. Schedules and roadmaps.',
    '- "stats": "stats": 2-4 {"value","label","note"}. Big headline numbers.',
    '- "table": "table": {"cols":[...],"rows":[[...]],"aligns":["l","r",...]}, optional "bullets" (2-4 short takeaways shown beside the table). Up to ~10 rows.',
    '- "chart": "chart": {"type":"col|bar|line|area|pie|doughnut","title","catLabel","cats":[...],"series":[{"name","values":[numbers]}],"numFmt":"#,##0"}, optional "bullets" (2-4 reading notes). values must be plain numbers and match cats in length.',
    '- "statement": "statement": one strong sentence, optional "lead", optional "bullets" (≤3).',
    'Vary layouts to fit the content (do not make every slide bullets). Keep text tight: slides are read, not studied.'
  ].join('\n');

  var WORD_SCHEMA = [
    'Word spec (JSON):',
    '{',
    '  "kind": "report | draft | proposal | minutes", "typeLabel": "e.g. 업무 보고서 / 기안서 / 리서치 보고서",',
    '  "title", "subtitle", "lead": "executive summary paragraph (3-5 sentences, the conclusion first)",',
    '  "kpis": [ {"label","value","note"} ],              // 0-4 key figures',
    '  "sections": [ {',
    '     "heading": "section title", "takeaway": "one-line summary for the table of contents",',
    '     "lead": "opening paragraph",',
    '     "blocks": [ ordered content blocks ]',
    '  } ],',
    '  "actions": [ {"task","owner","due"} ],             // when the request implies follow-up work',
    '  "approval": true|false,                           // include the sign-off table (결재란) — true for internal reports/drafts/proposals, false for research or reference documents',
    '  "meta": { "to", "period", "budget", "when", "place", "attendees" }, // optional cover fields for proposal/minutes',
    '  "coverage": [ { "id": "R1", "where": "section 2" } ]',
    '}',
    'Block types: {"type":"p","text"} paragraph · {"type":"h","text"} sub-heading · {"type":"bullets","items":[string|{"title","body"}]} · {"type":"numbered","items":[...]} · {"type":"table","caption","cols":[...],"rows":[[...]],"aligns":["left","right",...],"source"} · {"type":"callout","tone":"info|good|warn|bad","title","text"} · {"type":"quote","text","by"} · {"type":"kv","rows":[["label","value"]]} · {"type":"chart","chartType":"col|bar|line|pie","title","cats":[...],"series":[{"name","values":[numbers]}],"source"}.',
    'Use **bold** inside text for key phrases. Cite researched facts with bracketed source numbers like [1] that match the research source ids.',
    'Write substantive prose: explain the why and the so-what, not just lists. Each section should normally have 2-5 blocks.'
  ].join('\n');

  function excelSchema() {
    var fnList = ATC.formula ? ATC.formula.functionList().length : 0;
    return [
      'Excel spec (JSON) — you design the actual spreadsheet cell by cell:',
      '{',
      '  "title": "workbook title",',
      '  "sheets": [ {',
      '     "name": "sheet name (≤31 chars, no []:*?/\\\\)",',
      '     "cells": { "A1": "title text", "B3": 123, "C5": "=SUM(C2:C4)" },        // single cells; strings starting with = are formulas',
      '     "ranges": [ { "at": "A4", "rows": [["header1","header2"],["a",1],["b","=B5*2"]] } ],   // blocks of rows written from the anchor cell',
      '     "styles": [ { "range": "A4:F4", "style": "header" } ],',
      '     "merges": ["A1:F1"], "colWidths": { "A": 14 }, "rowHeights": { "1": 30 },',
      '     "freeze": "A5", "autoFilter": "A4:F20",',
      '     "conditionalFormats": [ { "range": "E5:E20", "type": "cellIs", "operator": ">=", "value": 90, "style": "good" } ],',
      '     "dataValidations": [ { "range": "C5:C20", "type": "list", "options": ["A","B"] } ],',
      '     "charts": [ { "type": "col|bar|line|area|pie|doughnut", "title", "categories": "A5:A10", "series": [ { "name": "매출", "values": "C5:C10" } ], "at": "H4" } ],',
      '     "tables": [ { "range": "A4:F20", "name": "SalesTable", "style": "TableStyleMedium2" } ],',
      '     "tabColor": "2F5BD7", "showGrid": false, "orientation": "landscape"',
      '  } ],',
      '  "names": [ { "name": "TaxRate", "ref": "\'설정\'!$B$2" } ],',
      '  "coverage": [ { "id": "R1", "where": "sheet 분석 E5:E20" } ]',
      '}',
      'Cell values: numbers as JSON numbers; percentages may be "12.5%"; dates as "2026-12-17"; text that looks like a number but must stay text: prefix with an apostrophe (\'00123).',
      'Attached tables can be inserted in full without retyping: { "at": "A4", "table": "T1" } inside "ranges" writes the header row at A4 and all data rows below it (you are told each table\'s row count, so you know the last row).',
      'Style presets: title, subtitle, section, header, subheader, cell, text, total, input (blue editable inputs), note, kpiLabel, kpiValue, highlight, good, bad, warn, link. You can also set bold, italic, size, color, fill, border (all|bottom|top|thick-bottom|double-top|none), align, valign, wrap, indent and numFmt (e.g. "#,##0", "0.0%", "yyyy-mm-dd", "#,##0\\"원\\"") on any style entry.',
      'Conditional format types: cellIs (operator =,<>,>,>=,<,<=,between with value/min/max), expression (formula), dataBar, colorScale, iconSet, top10, bottom10, duplicate, aboveAverage, belowAverage, containsText (text). Styles: good, bad, warn, accent, highlight.',
      'Data validation types: list (options or source range), whole, decimal, date, textLength, custom (formula), with operator/min/max and optional prompt/error messages.',
      'Formulas: write them exactly as in Excel (English function names, comma separators). The workbook is computed by a ' + fnList + '-function engine and opened in Excel 365 with full recalculation, so you may use any Excel function: XLOOKUP, XMATCH, FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, LET, LAMBDA, MAP, BYROW, REDUCE, TEXTSPLIT, VSTACK, HSTACK, TAKE, DROP, CHOOSECOLS, IFS, SWITCH, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, SUMPRODUCT, INDEX/MATCH, OFFSET, INDIRECT, AGGREGATE, SUBTOTAL, RANK.EQ, PERCENTILE.INC, QUARTILE.INC, STDEV.S, CORREL, FORECAST.LINEAR, TREND-style analysis, NPV, IRR, XNPV, XIRR, PMT, IPMT, PPMT, RATE, EDATE, EOMONTH, NETWORKDAYS, WORKDAY, DATEDIF, TEXT, TEXTJOIN, etc.',
      'Dynamic-array formulas (FILTER, UNIQUE, SORT, SEQUENCE, …) spill: leave the cells below/right of them empty, and refer to the whole result with the spill operator, e.g. =SUM(F5#).',
      'Make the workbook genuinely useful and live: keep inputs (assumptions, raw data) separate from calculations, compute totals/ratios/rankings with formulas instead of typing results, and reference input cells instead of hard-coding constants. Add a dashboard/summary area when it helps. Every number shown must either be source data or a formula.'
    ].join('\n');
  }

  var AUTHOR_SYSTEM = [
    'You are the authoring stage of a document-automation agent. You write the complete content of one business document as a structured JSON spec that the app renders into a real Office file with its own professional design.',
    'Quality bar: the result must be ready to hand to a manager — accurate, specific, well-structured, core-focused (lead with conclusions, cut filler), and it must satisfy every requirement in the checklist. If a requirement cannot be satisfied (for example data that does not exist), satisfy it as far as possible and explain the limitation inside the document.',
    'Facts and numbers: use the research findings and attached data. Do not invent statistics, quotes, names or sources. When you need an illustrative or assumed number (for a template, plan or scenario), label it clearly as 예시/가정/추정.',
    LANG_RULE,
    'Answer with one JSON object only, matching the spec. In "coverage", map every requirement id that applies to this document to where it is satisfied.'
  ].join('\n');

  function researchBrief(research) {
    if (!research || !research.findings || !research.findings.length) return '';
    var src = (research.sources || []).map(function (s) {
      return '[' + s.id + '] ' + [s.title, s.publisher, s.date].filter(Boolean).join(' · ') + (s.verified === false ? ' (주의: 검증되지 않은 출처)' : '');
    }).join('\n');
    var facts = research.findings.map(function (f) {
      return '- ' + f.fact + (f.period ? ' (' + f.period + ')' : '') + ' [' + f.source + ']';
    }).join('\n');
    return '<research>\n요약: ' + (research.summary || '') + '\n\n사실:\n' + facts + '\n\n출처:\n' + src +
      ((research.gaps || []).length ? '\n\n확인하지 못한 것: ' + research.gaps.join('; ') : '') + '\n</research>';
  }

  function reqList(plan, kind) {
    return (plan.requirements || []).filter(function (r) {
      return !r.docs || !r.docs.length || r.docs.indexOf(kind) >= 0;
    });
  }

  function authorUser(kind, input, plan, research) {
    var schema = kind === 'ppt' ? PPT_SCHEMA : kind === 'word' ? WORD_SCHEMA : excelSchema();
    var reqs = reqList(plan, kind);
    var lengthHint = '';
    if (kind === 'ppt') lengthHint = plan.length && plan.length.pptSlides
      ? '요청된 슬라이드 수: 전체 ' + plan.length.pptSlides + '장. 앱이 표지 1장과 마무리 1장을 자동으로 붙이고, "toc" 를 넣으면 목차 1장이 더 붙는다. 그러므로 "slides" 개수 = ' + plan.length.pptSlides + ' − 2 − (목차를 넣으면 1). 전체 장수가 정확히 ' + plan.length.pptSlides + '장이 되게 할 것.'
      : '분량 지정 없음: 내용에 맞게 본문 슬라이드 8~14장 내외';
    if (kind === 'word') lengthHint = plan.length && plan.length.wordPages ? '요청된 분량: 약 ' + plan.length.wordPages + '쪽' : '분량 지정 없음: 내용에 맞게 충실하게(보통 4~8개 섹션)';
    if (kind === 'excel') lengthHint = plan.excelIdeas ? '엑셀 구성 아이디어: ' + plan.excelIdeas : '';
    return [
      '오늘 날짜: ' + today(),
      '<request>', input.prompt, '</request>',
      '',
      '문서 제목(계획): ' + (plan.title || ''),
      '독자: ' + (plan.audience || '') + ' / 어조: ' + (plan.tone || ''),
      '핵심 흐름: ' + (plan.outline || ''),
      lengthHint,
      '',
      'Requirements this document must satisfy:',
      reqs.map(function (r) { return r.id + '. ' + r.text + (r.implicit ? ' (implicit)' : ''); }).join('\n') || '(none beyond the request)',
      '',
      researchBrief(research),
      input.context ? '<attachments>\n' + input.context + '\n</attachments>' : '',
      input.otherDocs && input.otherDocs.length ? 'The user also gets these documents from the same request: ' + input.otherDocs.join(', ') + '. Keep numbers and messages consistent across them; this document should stand on its own.' : '',
      '',
      schema
    ].filter(Boolean).join('\n');
  }

  /* ------------------------------------------------------------ 4) 검증 */
  /** 프로그램 검사 — 스펙 구조·차트 데이터·엑셀 수식 결과 */
  function checkSpec(kind, spec, prep, want) {
    var issues = [];
    if (!spec || typeof spec !== 'object') return [{ level: 'error', message: '스펙이 비어 있습니다' }];
    if (kind === 'ppt') {
      var slides = spec.slides || [];
      if (!slides.length) issues.push({ level: 'error', message: '본문 슬라이드가 없습니다' });
      if (want && want.pptSlides) {
        var totalSlides = slides.length + 2 + ((spec.toc || []).length ? 1 : 0);
        if (totalSlides !== want.pptSlides) issues.push({ level: 'error', message: '전체 슬라이드가 ' + totalSlides + '장입니다(표지·목차·마무리 포함). 요청은 ' + want.pptSlides + '장 — "slides" 개수를 맞추세요' });
      }
      slides.forEach(function (sl, i) {
        var where = '슬라이드 ' + (i + 1);
        if (!sl.title) issues.push({ level: 'warn', where: where, message: '제목이 없습니다' });
        if (sl.layout === 'chart') issues = issues.concat(chartIssues(sl.chart, where));
        if (sl.layout === 'table' && !(sl.table && (sl.table.rows || []).length)) issues.push({ level: 'error', where: where, message: '표 데이터가 비었습니다' });
      });
    }
    if (kind === 'word') {
      if (!(spec.sections || []).length) issues.push({ level: 'error', message: '본문 섹션이 없습니다' });
      (spec.sections || []).forEach(function (sec, i) {
        var where = '섹션 ' + (i + 1);
        if (!sec.heading) issues.push({ level: 'warn', where: where, message: '제목이 없습니다' });
        (sec.blocks || []).forEach(function (b) {
          if (b && b.type === 'chart') issues = issues.concat(chartIssues({ cats: b.cats, series: b.series }, where));
        });
        if (!sec.lead && !(sec.blocks || []).length && !(sec.bullets || []).length) issues.push({ level: 'error', where: where, message: '내용이 비었습니다' });
      });
    }
    if (kind === 'excel' && prep) {
      prep.issues.forEach(function (it) {
        issues.push({ level: it.level, where: it.sheet + (it.cell ? '!' + it.cell : ''), message: it.message + (it.formula ? ' — =' + it.formula : '') });
      });
      if (!prep.formulaCount) issues.push({ level: 'warn', message: '수식이 하나도 없습니다 — 계산은 수식으로 넣어야 합니다' });
    }
    return issues;
  }
  function chartIssues(ch, where) {
    var out = [];
    if (!ch || !ch.cats || !ch.cats.length || !ch.series || !ch.series.length) return [{ level: 'error', where: where, message: '차트 데이터가 비었습니다' }];
    ch.series.forEach(function (s) {
      var vals = s.values || [];
      if (vals.length !== ch.cats.length) out.push({ level: 'error', where: where, message: '차트 계열 "' + (s.name || '') + '" 값 개수(' + vals.length + ')가 항목 수(' + ch.cats.length + ')와 다릅니다' });
      if (vals.some(function (v) { return typeof v !== 'number' || !isFinite(v); })) out.push({ level: 'error', where: where, message: '차트 값에 숫자가 아닌 것이 있습니다' });
    });
    return out;
  }

  /** 문서 내용을 검토용 텍스트로 (요구사항 충족 판정에 쓴다) */
  function outlineOf(kind, spec, prep) {
    var L = [];
    if (kind === 'ppt') {
      L.push('[PPT] ' + (spec.title || '') + ' — ' + (spec.subtitle || ''));
      (spec.slides || []).forEach(function (sl, i) {
        L.push('슬라이드 ' + (i + 2) + ' (' + sl.layout + '): ' + (sl.title || ''));
        if (sl.lead) L.push('  ' + sl.lead);
        ['bullets', 'items', 'steps', 'milestones', 'stats', 'kpis'].forEach(function (k) {
          (sl[k] || []).forEach(function (b) { L.push('  - ' + (typeof b === 'string' ? b : [b.when, b.value, b.label, b.title, b.body, b.note].filter(Boolean).join(' / '))); });
        });
        if (sl.left) L.push('  A: ' + (sl.left.title || '') + ' — ' + (sl.left.bullets || []).join('; '));
        if (sl.right) L.push('  B: ' + (sl.right.title || '') + ' — ' + (sl.right.bullets || []).join('; '));
        if (sl.verdict) L.push('  결론: ' + sl.verdict);
        if (sl.statement) L.push('  ' + sl.statement);
        if (sl.table) L.push('  표: ' + (sl.table.cols || []).join(' | ') + ' (' + (sl.table.rows || []).length + '행)');
        if (sl.chart) L.push('  차트(' + sl.chart.type + '): ' + (sl.chart.cats || []).join(',') + ' / ' + (sl.chart.series || []).map(function (s) { return s.name + '=' + (s.values || []).join(','); }).join('; '));
        if (sl.source) L.push('  출처: ' + sl.source);
      });
    }
    if (kind === 'word') {
      L.push('[Word] ' + (spec.title || '') + ' — ' + (spec.subtitle || ''));
      L.push('요약: ' + (spec.lead || ''));
      (spec.sections || []).forEach(function (sec, i) {
        L.push((i + 1) + '. ' + (sec.heading || ''));
        if (sec.lead) L.push('  ' + sec.lead);
        (sec.blocks || []).forEach(function (b) {
          if (!b) return;
          if (typeof b === 'string') { L.push('  ' + b); return; }
          if (b.type === 'table') L.push('  [표] ' + (b.caption || '') + ': ' + (b.cols || []).join(' | ') + ' (' + (b.rows || []).length + '행)');
          else if (b.type === 'chart') L.push('  [차트] ' + (b.title || ''));
          else if (b.items) L.push('  [' + b.type + '] ' + b.items.map(function (x) { return typeof x === 'string' ? x : (x.title || '') + ' ' + (x.body || ''); }).join(' / '));
          else L.push('  [' + (b.type || 'p') + '] ' + (b.title ? b.title + ': ' : '') + (b.text || ''));
        });
      });
      if ((spec.actions || []).length) L.push('실행 항목: ' + spec.actions.map(function (a) { return a.task + '(' + (a.owner || '') + ', ' + (a.due || '') + ')'; }).join('; '));
    }
    if (kind === 'excel' && prep) {
      L.push('[Excel] ' + (spec.title || ''));
      var F = ATC.formula;
      prep.sheets.forEach(function (sh) {
        var src = sh.src || {};
        L.push('시트 "' + sh.name + '"' + (src.charts && src.charts.length ? ' · 차트 ' + src.charts.length + '개' : '') +
          (src.conditionalFormats && src.conditionalFormats.length ? ' · 조건부서식 ' + src.conditionalFormats.length : '') +
          (src.dataValidations && src.dataValidations.length ? ' · 데이터 유효성 ' + src.dataValidations.length : ''));
        var keys = Object.keys(sh.cells).map(function (k) { var p = k.split(',').map(Number); return { r: p[0], c: p[1], k: k }; })
          .sort(function (a, b) { return a.r - b.r || a.c - b.c; });
        var shown = 0;
        keys.forEach(function (p) {
          if (shown > 140) return;
          var cell = sh.cells[p.k];
          var addr = F.a1(p.r, p.c);
          if (cell.f !== undefined) {
            L.push('  ' + addr + ' =' + cell.f + '  → ' + F.display(prep.book.result(sh.name, addr)));
            shown++;
          } else if (p.c === 0 || p.r < 6) {
            L.push('  ' + addr + ' ' + String(cell.v).slice(0, 60));
            shown++;
          }
        });
        if (keys.length > shown) L.push('  … 셀 ' + keys.length + '개 중 일부만 표시');
      });
    }
    return L.join('\n');
  }

  var REVIEW_SYSTEM = [
    'You are the verification stage of a document-automation agent. You get the user\'s request, a numbered requirement checklist, and an outline of the documents that were produced (Excel formulas are shown with their computed results).',
    'Judge each requirement strictly against what the documents actually contain: "met" only when it is clearly and fully satisfied, "partial" when part is missing or weak, "missing" when absent. Also flag factual or logical problems you notice (wrong totals, numbers that contradict the research, formulas computing the wrong thing, broken structure).',
    'For anything not met, write a concrete fix instruction that names the document and location.',
    LANG_RULE,
    'Answer with one JSON object only.'
  ].join('\n');

  function reviewUser(input, plan, outlines, progIssues) {
    return [
      '<request>', input.prompt, '</request>',
      '',
      'Requirements:',
      (plan.requirements || []).map(function (r) { return r.id + '. [' + (r.docs || []).join(',') + '] ' + r.text; }).join('\n'),
      '',
      'Automatic checks found:',
      progIssues.length ? progIssues.map(function (x) { return '- [' + x.doc + '] ' + (x.where ? x.where + ': ' : '') + x.message; }).join('\n') : '- none',
      '',
      '<documents>',
      outlines.join('\n\n'),
      '</documents>',
      '',
      'Return JSON:',
      '{ "results": [ { "id": "R1", "status": "met|partial|missing", "evidence": "where/how it is satisfied", "fix": "what to change (empty if met)", "docs": ["ppt"|"word"|"excel"] } ],',
      '  "problems": [ { "doc": "ppt|word|excel", "where": "...", "problem": "...", "fix": "..." } ],',
      '  "score": 0-100 }'
    ].join('\n');
  }

  var REPAIR_SYSTEM = [
    'You are the repair stage of a document-automation agent. You receive a document spec (JSON) and a list of problems found by automatic checks and by a reviewer.',
    'Fix every listed problem and keep everything that was already good. Do not shorten or drop content that is not mentioned. Return the complete corrected spec as one JSON object with the same structure (including an updated "coverage").',
    LANG_RULE
  ].join('\n');

  function repairUser(kind, input, plan, spec, problems, research) {
    return [
      '<request>', input.prompt, '</request>',
      '',
      'Requirements for this document:',
      reqList(plan, kind).map(function (r) { return r.id + '. ' + r.text; }).join('\n'),
      '',
      'Problems to fix:',
      problems.map(function (p, i) { return (i + 1) + '. ' + (p.where ? p.where + ': ' : '') + p.message + (p.fix ? ' → ' + p.fix : ''); }).join('\n'),
      '',
      researchBrief(research),
      input.context ? '<attachments>\n' + input.context.slice(0, 30000) + '\n</attachments>' : '',
      '',
      kind === 'ppt' ? PPT_SCHEMA : kind === 'word' ? WORD_SCHEMA : excelSchema(),
      '',
      'Current spec:',
      JSON.stringify(spec)
    ].filter(Boolean).join('\n');
  }

  /* ------------------------------------------------------------ 엑셀 표 참조 풀기 */
  /** ranges 의 {table:"T1"} 를 첨부 표의 실제 행으로 바꾼다 */
  function resolveTables(spec, tables) {
    var byId = {};
    (tables || []).forEach(function (t) { byId[t.id.toUpperCase()] = t; byId[String(t.name).toUpperCase()] = t; });
    (spec.sheets || []).forEach(function (sh) {
      (sh.ranges || []).forEach(function (rg) {
        if (!rg || rg.rows || !rg.table) return;
        var t = byId[String(rg.table).toUpperCase()];
        if (!t) { rg.rows = [['(첨부 표 ' + rg.table + ' 를 찾지 못했습니다)']]; return; }
        var rows = t.rows.map(function (r) {
          return r.map(function (v) {
            if (typeof v === 'string' && /^=/.test(v)) return "'" + v;  /* 원본의 = 로 시작하는 글자는 수식이 아니다 */
            return v;
          });
        });
        rg.rows = rg.header === false ? rows : [t.headers].concat(rows);
      });
    });
    return spec;
  }

  /* ------------------------------------------------------------ 스펙 → 렌더 모델 */
  function sanitizeChart(ch) {
    if (!ch) return ch;
    var cats = (ch.cats || ch.categories || []).map(String);
    return {
      type: String(ch.type || ch.chartType || 'col').toLowerCase(), title: ch.title || '', catLabel: ch.catLabel || '구분',
      cats: cats,
      series: (ch.series || []).map(function (s) {
        return { name: s.name || '', values: cats.map(function (_, i) { var v = (s.values || [])[i]; var n = typeof v === 'number' ? v : parseFloat(String(v).replace(/[,%\s]/g, '')); return isFinite(n) ? n : 0; }) };
      }),
      numFmt: ch.numFmt || '#,##0', note: ch.note || '', source: ch.source || ''
    };
  }

  function pptReport(spec, ctxInfo) {
    var slides = (spec.slides || []).map(function (sl) {
      var x = Object.assign({}, sl);
      if (x.chart) x.chart = sanitizeChart(x.chart);
      return x;
    });
    var verified = (ctxInfo.sources || []);
    if (verified.length && !ctxInfo.fixedSlides && !slides.some(function (s) { return /^(sources|references)$/i.test(s.layout || ''); })) {
      slides.push({ layout: 'sources', title: '참고 자료', kicker: 'REFERENCES', sources: verified });
    }
    return {
      title: spec.title || ctxInfo.title, subtitle: spec.subtitle || '', typeLabel: spec.typeLabel || '보고서',
      date: ctxInfo.dateLabel, meta: { author: ctxInfo.author || '' },
      sourceLabel: verified.length ? '웹 리서치 ' + verified.length + '건' : (ctxInfo.hasFiles ? '첨부 자료' : 'AI 작성'),
      toc: (spec.toc || []).slice(0, 10), slides: slides,
      closing: spec.closing || null,
      footer: (spec.title || ctxInfo.title || '').slice(0, 26) + ' · ' + ctxInfo.dateLabel,
      images: ctxInfo.images || []
    };
  }

  function wordReport(spec, ctxInfo) {
    var sections = (spec.sections || []).map(function (sec) {
      var x = Object.assign({}, sec);
      x.blocks = (sec.blocks || []).map(function (b) {
        if (b && b.type === 'chart') {
          var c = sanitizeChart({ type: b.chartType || b.kind, title: b.title, cats: b.cats, series: b.series, numFmt: b.numFmt });
          return Object.assign({ type: 'chart', chartType: c.type, source: b.source }, { title: c.title, cats: c.cats, series: c.series, numFmt: c.numFmt, catLabel: c.catLabel });
        }
        return b;
      });
      return x;
    });
    var kind = ['report', 'draft', 'proposal', 'minutes'].indexOf(spec.kind) >= 0 ? spec.kind : 'report';
    return {
      kind: kind, typeLabel: spec.typeLabel || '', title: spec.title || ctxInfo.title, subtitle: spec.subtitle || '',
      lead: spec.lead || '', kpis: (spec.kpis || []).slice(0, 4), sections: sections,
      actions: spec.actions || [], approval: spec.approval !== undefined ? !!spec.approval : (kind !== 'report'),
      date: ctxInfo.dateLabel,
      meta: Object.assign({}, spec.meta || {}, { author: ctxInfo.author || '', department: ctxInfo.department || '' }),
      sources: ctxInfo.sources || [],
      images: ctxInfo.images || [],
      footer: '이 문서는 AI가 웹 조사와 첨부 자료를 바탕으로 작성한 초안입니다. 수치와 출처는 배포 전에 한 번 더 확인하세요.'
    };
  }

  /* ------------------------------------------------------------ 실행 */
  /**
   * @param input { prompt, targets:['ppt','word','excel'], ctx, web, author, department, dateLabel }
   * @param cfg   { provider, claudeKey, claudeModel, effort, openaiKey, openaiModel }
   * @param on    (event) => void   — 단계·체크리스트·출처를 화면에 알린다
   * @returns { plan, research, specs:{ppt,word,excel}, reports:{ppt,word}, excelPrep, checklist, issues, usage, provider }
   */
  async function run(input, cfg, on) {
    on = on || function () {};
    var p = providerFor(cfg);
    var usage = { input: 0, output: 0 };
    function add(res) { if (res && res.usage) { usage.input += res.usage.input; usage.output += res.usage.output; } }
    var ctxSum = contextOf(input.ctx);
    var base = { prompt: input.prompt, targets: input.targets, web: input.web, context: ctxSum.text };

    /* 1) 계획 */
    on({ phase: 'plan', status: 'run', message: '지시사항을 요구사항 목록으로 나누는 중' });
    var planOut = await callJson(p, { system: PLAN_SYSTEM, user: planUser(base), maxTokens: 8000, effort: 'medium', signal: input.signal });
    add(planOut.res);
    var plan = planOut.json || {};
    plan.requirements = (plan.requirements || []).map(function (r, i) {
      return { id: r.id || ('R' + (i + 1)), text: String(r.text || ''), docs: (r.docs || []).filter(function (d) { return input.targets.indexOf(d) >= 0; }), type: r.type || 'other', implicit: !!r.implicit };
    }).filter(function (r) { return r.text; });
    plan.requirements.forEach(function (r) { if (!r.docs.length) r.docs = input.targets.slice(); });
    var checklist = plan.requirements.map(function (r) { return { id: r.id, text: r.text, docs: r.docs, implicit: r.implicit, status: 'pending', note: '' }; });
    on({ phase: 'plan', status: 'done', message: '요구사항 ' + checklist.length + '개', plan: plan, checklist: checklist });

    /* 2) 조사 */
    var research = null;
    if (input.web && plan.needsResearch !== false && (plan.researchQuestions || []).length) {
      on({ phase: 'research', status: 'run', message: '웹에서 자료를 찾고 원문을 확인하는 중', questions: plan.researchQuestions });
      try {
        var rres = await p.call({
          system: RESEARCH_SYSTEM, user: researchUser(base, plan), tools: p.webTools(10), maxTokens: 16000,
          effort: cfg.effort === 'low' ? 'medium' : 'high', expectJson: false, signal: input.signal,
          onBlock: function (b) {
            if (b && b.type === 'server_tool_use') on({ phase: 'research', status: 'tool', tool: b.name, query: (b.input && (b.input.query || b.input.url)) || '' });
          }
        });
        add(rres);
        try { research = parseJson(rres.text); } catch (perr) {
          /* 조사 글은 있는데 JSON 이 깨졌으면 도구 없이 JSON 으로만 다시 정리시킨다 */
          var conv = await callJson(p, {
            system: 'Convert the research notes into the requested JSON. Keep only facts and sources that appear in the notes. ' + LANG_RULE,
            user: researchUser(base, plan) + '\n\n<notes>\n' + String(rres.text || '').slice(0, 40000) + '\n</notes>',
            maxTokens: 12000, effort: 'low', signal: input.signal
          });
          add(conv.res);
          research = conv.json;
        }
        var seen = p.retrieved(rres.blocks);
        var searches = p.searches(rres.blocks);
        var toolErrs = p.toolErrors(rres.blocks);
        /* 실제로 본 URL 만 출처로 인정 */
        research.sources = (research.sources || []).map(function (s, i) {
          var hit = seen[normUrl(s.url)];
          return { id: s.id || (i + 1), title: s.title || (hit && hit.title) || s.url, publisher: s.publisher || '', date: s.date || '', url: s.url || '', verified: !!hit, fetched: !!(hit && hit.fetched) };
        });
        var okIds = {};
        research.sources.forEach(function (s) { if (s.verified) okIds[s.id] = 1; });
        var dropped = (research.findings || []).filter(function (f) { return !okIds[f.source]; }).length;
        research.findings = (research.findings || []).filter(function (f) { return okIds[f.source]; });
        research.sources = research.sources.filter(function (s) { return s.verified; });
        research.searches = searches;
        research.toolErrors = toolErrs;
        research.dropped = dropped;
        on({ phase: 'research', status: 'done', message: '출처 ' + research.sources.length + '곳 · 사실 ' + research.findings.length + '개' + (dropped ? ' (검증 안 된 ' + dropped + '개 제외)' : ''), research: research });
      } catch (err) {
        if (input.signal && input.signal.aborted) throw err;
        research = { summary: '', sources: [], findings: [], gaps: ['웹 조사 실패: ' + (err.message || err)], error: String(err.message || err) };
        on({ phase: 'research', status: 'fail', message: '웹 조사를 마치지 못했습니다: ' + (err.message || err), research: research });
      }
    } else {
      on({ phase: 'research', status: 'skip', message: input.web ? '조사가 필요 없는 요청' : '웹 조사 꺼짐' });
    }

    /* 출처 번호를 1..n 으로 다시 매긴다 (문서의 [n] 표기와 맞추기 위해 원래 id 를 유지) */
    var sources = research ? research.sources.map(function (s) { return { id: s.id, title: s.title, publisher: s.publisher, date: s.date, url: s.url }; }) : [];

    /* 3) 작성 — 문서별로 동시에 */
    on({ phase: 'author', status: 'run', message: input.targets.map(label).join('·') + ' 작성 중' });
    var specs = {};
    await Promise.all(input.targets.map(async function (kind) {
      var others = input.targets.filter(function (k) { return k !== kind; }).map(label);
      var out = await callJson(p, {
        system: AUTHOR_SYSTEM, user: authorUser(kind, Object.assign({}, base, { otherDocs: others }), plan, research),
        maxTokens: kind === 'excel' ? 48000 : 32000, signal: input.signal
      });
      add(out.res);
      specs[kind] = out.json;
      on({ phase: 'author', status: 'doc', doc: kind, message: label(kind) + ' 초안 완료' });
    }));
    on({ phase: 'author', status: 'done', message: '초안 완료' });

    /* 4) 검증 */
    function prepExcel() {
      if (!specs.excel) return null;
      resolveTables(specs.excel, ctxSum.tables);
      return ATC.xlsxGrid.prepare(specs.excel);
    }
    var excelPrep = null;
    function verifyProgram() {
      var all = [];
      try { excelPrep = prepExcel(); } catch (e) { all.push({ doc: 'excel', level: 'error', message: '엑셀 스펙을 읽지 못했습니다: ' + e.message }); }
      input.targets.forEach(function (kind) {
        checkSpec(kind, specs[kind], kind === 'excel' ? excelPrep : null, plan.length).forEach(function (x) { x.doc = kind; all.push(x); });
      });
      return all;
    }
    on({ phase: 'verify', status: 'run', message: '수식 계산·구조 점검 중' });
    var progIssues = verifyProgram();
    var outlines = input.targets.map(function (k) { return outlineOf(k, specs[k] || {}, k === 'excel' ? excelPrep : null); });
    var review = null;
    try {
      on({ phase: 'verify', status: 'run', message: '요구사항을 하나씩 대조하는 중' });
      var rv = await callJson(p, { system: REVIEW_SYSTEM, user: reviewUser(base, plan, outlines, progIssues), maxTokens: 12000, effort: 'high', signal: input.signal });
      add(rv.res);
      review = rv.json;
    } catch (err) {
      if (input.signal && input.signal.aborted) throw err;
      review = null;
    }
    applyReview(checklist, review, specs);
    on({ phase: 'verify', status: 'done', message: summaryOf(checklist, progIssues), checklist: checklist, issues: progIssues });

    /* 5) 보완 — 한 번 */
    var needFix = {};
    progIssues.forEach(function (x) { if (x.level === 'error') (needFix[x.doc] = needFix[x.doc] || []).push(x); });
    checklist.forEach(function (c) {
      if (c.status === 'met') return;
      c.docs.forEach(function (d) { (needFix[d] = needFix[d] || []).push({ message: '요구사항 ' + c.id + ' 미충족: ' + c.text, fix: c.fix || '' }); });
    });
    ((review && review.problems) || []).forEach(function (pr) {
      if (input.targets.indexOf(pr.doc) < 0) return;
      (needFix[pr.doc] = needFix[pr.doc] || []).push({ where: pr.where, message: pr.problem, fix: pr.fix });
    });
    var repaired = Object.keys(needFix).filter(function (k) { return specs[k] && needFix[k].length; });
    if (repaired.length) {
      on({ phase: 'repair', status: 'run', message: repaired.map(label).join('·') + ' 보완 중 (' + repaired.reduce(function (n, k) { return n + needFix[k].length; }, 0) + '건)' });
      await Promise.all(repaired.map(async function (kind) {
        try {
          var fx = await callJson(p, {
            system: REPAIR_SYSTEM, user: repairUser(kind, base, plan, specs[kind], needFix[kind], research),
            maxTokens: kind === 'excel' ? 48000 : 32000, signal: input.signal
          });
          add(fx.res);
          if (fx.json && typeof fx.json === 'object') specs[kind] = fx.json;
        } catch (err) {
          if (input.signal && input.signal.aborted) throw err;
          on({ phase: 'repair', status: 'warn', message: label(kind) + ' 보완 실패: ' + (err.message || err) });
        }
      }));
      progIssues = verifyProgram();
      outlines = input.targets.map(function (k) { return outlineOf(k, specs[k] || {}, k === 'excel' ? excelPrep : null); });
      try {
        on({ phase: 'repair', status: 'run', message: '보완 결과를 다시 대조하는 중' });
        var rv2 = await callJson(p, { system: REVIEW_SYSTEM, user: reviewUser(base, plan, outlines, progIssues), maxTokens: 12000, effort: 'medium', signal: input.signal });
        add(rv2.res);
        applyReview(checklist, rv2.json, specs);
        review = rv2.json;
      } catch (err) {
        if (input.signal && input.signal.aborted) throw err;
      }
      on({ phase: 'repair', status: 'done', message: summaryOf(checklist, progIssues), checklist: checklist, issues: progIssues });
    } else {
      on({ phase: 'repair', status: 'skip', message: '보완할 것이 없습니다' });
    }

    /* 렌더 모델 */
    var info = {
      title: plan.title || '업무 문서', dateLabel: input.dateLabel || today(), author: input.author, department: input.department,
      sources: sources, images: (input.ctx && input.ctx.images) || [],
      fixedSlides: !!(plan.length && plan.length.pptSlides), hasFiles: !!(input.ctx && ((input.ctx.tables || []).length || (input.ctx.docs || []).length))
    };
    var reports = {};
    if (specs.ppt) reports.ppt = pptReport(specs.ppt, info);
    if (specs.word) reports.word = wordReport(specs.word, info);
    return {
      plan: plan, research: research, specs: specs, reports: reports, excelPrep: excelPrep,
      checklist: checklist, issues: progIssues, review: review, usage: usage, provider: p.label,
      model: cfg.provider === 'openai' ? (cfg.openaiModel || DEFAULTS.openaiModel) : (cfg.claudeModel || DEFAULTS.claudeModel)
    };
  }

  function label(k) { return k === 'ppt' ? 'PPT' : k === 'word' ? 'Word' : 'Excel'; }
  function applyReview(checklist, review, specs) {
    var byId = {};
    ((review && review.results) || []).forEach(function (r) { byId[String(r.id)] = r; });
    checklist.forEach(function (c) {
      var r = byId[c.id];
      if (r) {
        c.status = ['met', 'partial', 'missing'].indexOf(r.status) >= 0 ? r.status : 'partial';
        c.note = r.evidence || '';
        c.fix = r.fix || '';
      } else if (c.status === 'pending') {
        /* 검토 답이 없으면 작성 단계의 자기 보고(coverage)만 근거로 '확인 필요' */
        var where = [];
        Object.keys(specs).forEach(function (k) {
          ((specs[k] && specs[k].coverage) || []).forEach(function (cv) { if (String(cv.id) === c.id) where.push(label(k) + ' ' + (cv.where || '')); });
        });
        c.status = where.length ? 'claimed' : 'unknown';
        c.note = where.join(' · ');
      }
    });
  }
  function summaryOf(checklist, issues) {
    var met = checklist.filter(function (c) { return c.status === 'met'; }).length;
    var errs = issues.filter(function (x) { return x.level === 'error'; }).length;
    return '요구사항 ' + met + '/' + checklist.length + ' 충족' + (errs ? ' · 자동 점검 오류 ' + errs + '건' : '');
  }

  ATC.ai = {
    run: run,
    available: available,
    parseJson: parseJson,
    contextOf: contextOf,
    resolveTables: resolveTables,
    pptReport: pptReport,
    wordReport: wordReport,
    checkSpec: checkSpec,
    outlineOf: outlineOf,
    sanitizeChart: sanitizeChart,
    normUrl: normUrl,
    loadClaudeSdk: loadClaudeSdk,
    CLAUDE_MODELS: CLAUDE_MODELS,
    DEFAULTS: DEFAULTS,
    _providers: { claude: claudeProvider, openai: openaiProvider }
  };
})(typeof window !== 'undefined' ? window : globalThis);
