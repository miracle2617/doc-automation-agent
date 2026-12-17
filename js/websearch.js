/* ==========================================================================
   문서 자동화 · websearch.js
   프롬프트로 공개 자료를 실제로 찾는다 — 지어내지 않고, 찾은 것만 쓴다.

   · 브라우저(API 키 없음): 위키백과(ko/en) · Wikidata · OpenAlex · Crossref ·
     Hacker News · World Bank · DuckDuckGo Instant Answer — CORS 를 허용하는 공개 API 만.
   · OpenAI 키가 있으면 Responses API 의 web_search_preview 도구를 먼저 쓴다.
   · python/app.py serve 로 열면 /api/search (구글 뉴스·위키백과·OpenAlex) 를 함께 쓴다.
   · 실패한 경로는 숨기지 않고 결과에 status 로 남긴다. 못 찾으면 빈 배열이다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function cut(t, n) { return C.truncate(s(t), n); }
  function low(v) { return s(v).toLowerCase(); }
  function uniqBy(list, key) {
    var seen = {}, out = [];
    list.forEach(function (x) {
      var k = s(key(x));
      if (!k || seen[k]) return;
      seen[k] = 1;
      out.push(x);
    });
    return out;
  }

  /* ------------------------------------------------------- 검색이 필요한 요청 */
  var RESEARCH_RE = /(동향|트렌드|추세|시장|산업|업계|전망|현황|통계|조사|분석|비교|경쟁|정책|규제|사례|최신|뉴스|기사|리서치|규모|점유율|기업|브랜드|기술|생태계|규제|수출|수입|물가|금리|환율|투자)/;
  var EXPLICIT_RE = /(알아봐|찾아봐|검색해|조사해|최신\s*정보|자료\s*좀|근거)/;

  function needsSearch(prompt) {
    var t = s(prompt);
    if (!t) return false;
    return RESEARCH_RE.test(t) || EXPLICIT_RE.test(t);
  }

  /* 검색어 만들기 — 제목에서 명령 꼬리를 떼고, 요청에 맞는 말을 붙인다 */
  function buildQueries(prompt, plan) {
    var raw = s(prompt);
    var topic = s(plan && plan.title).replace(/^[\s"'“”‘’「」『』]+|[\s"'“”‘’「」『』]+$/g, '');
    if (!topic) {
      topic = raw.replace(/(만들어\s*줘|만들어\s*주세요|작성해\s*줘|작성해\s*주세요|정리해\s*줘|정리해\s*주세요|뽑아\s*줘|생성해\s*줘|부탁\s*드립니다|해\s*주세요|해줘|줘|주세요)/g, '');
      topic = topic.split(/[,·\n]/)[0];
    }
    var yearM = raw.match(/(20\d\d)\s*년/);
    var year = yearM ? yearM[1] : '';
    var base = topic.replace(/\s*(보고서|발표자료|자료|문서|제안서|기획서|회의록)$/g, '').trim() || topic;

    /* '반도체 시장 동향과 주요 기업 비교' → '반도체 시장' : 검색어는 주제만 남긴다 */
    var subject = base.split(/\s*(?:과|와|및|,|·)\s*/)[0]
      .replace(/\s*(동향|트렌드|추세|전망|현황|분석|조사|비교|주요\s*기업|기업|규제|정책)\s*$/g, '')
      .trim();
    if (subject.length < 2) subject = base;
    var plain = subject.replace(/\s*20\d\d\s*년?/g, '').trim() || subject;
    var list = [];
    function add(q) {
      q = s(q).replace(/\s{2,}/g, ' ');
      if (q.length < 2) return;
      if (list.indexOf(q) >= 0) return;
      list.push(q);
    }
    add(plain);
    if (year) add(plain + ' ' + year);
    if (/동향|트렌드|추세|전망|현황/.test(raw)) add(plain + ' 동향');
    else if (/기업|브랜드|업체/.test(raw)) add(plain + ' 주요 기업');
    else if (/시장|규모|점유율/.test(raw)) add(plain + ' 시장 규모');
    else if (/정책|규제/.test(raw)) add(plain + ' 정책');
    return { queries: list.slice(0, 3), topic: plain, year: year };
  }

  /* ------------------------------------------------------------ 숫자·수치 뽑기 */
  var UNIT_RE = /(%|％|퍼센트|조|억|만|천|달러|원|엔|위안|유로|명|개|건|대|톤|배|포인트|위\b)/;
  var VALUE_RE = /([0-9][0-9,.]*)\s*(%|％|퍼센트|조|억|만|천|달러|원|엔|위안|유로|명|개|건|대|톤|배|포인트)/;

  function sentencesOf(text) {
    return s(text)
      .replace(/\r/g, '')
      .replace(/\n{2,}/g, '\n')
      .split(/(?<=[.!?。])\s+|\n+/)
      .map(function (x) { return s(x); });
  }

  var FIG_HINT = /(점유율|규모|매출|성장|생산|수출|수입|투자|판매|비중|증가|감소|달러|억|조|전망|비율|상승|하락|market|revenue|share|growth|billion|million)/i;
  var WEAK_WORD = /^(시장|기업|산업|동향|전망|현황|규모|자료|보고서|분석|조사)$/;

  function figuresFrom(text, src, cap, keywords) {
    var out = [];
    var words = (keywords || []).filter(function (w) { return s(w).length >= 2; });
    sentencesOf(text).forEach(function (sent) {
      if (sent.length < 14 || sent.length > 200) return;
      if (!VALUE_RE.test(sent)) return;
      var nums = sent.match(/[0-9][0-9,.]*/g) || [];
      /* 한 자리 숫자만 있는 문장은 수치로 보지 않는다 (연도·순번) */
      var meaningful = nums.filter(function (x) { return x.replace(/[.,]/g, '').length >= 2; });
      if (!meaningful.length) return;
      /* '시장(市長)'처럼 흔한 말만 걸린 문장은 빼고, 주제어가 걸린 문장을 고른다 */
      var score = 0;
      words.forEach(function (w) {
        if (sent.indexOf(w) < 0) return;
        score += WEAK_WORD.test(w) ? 1 : 3;
      });
      if (FIG_HINT.test(sent)) score += 1;
      if (score < 2) return;
      var m = sent.match(VALUE_RE);
      out.push({
        label: cut(sent, 118),
        value: m ? (m[1] + m[2]) : meaningful[0],
        source: src.title || '',
        url: src.url || '',
        provider: src.provider || '',
        score: score
      });
    });
    out = uniqBy(out, function (f) { return f.label; });
    out.sort(function (a, b) { return b.score - a.score; });
    return out.slice(0, cap || 4);
  }

  /* ------------------------------------------------------------------ HTTP */
  var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };

  /* 한 경로가 늦어도 문서 만들기를 붙잡지 않도록 상한을 둔다 */
  function withTimeout(promise, ms, label) {
    return Promise.race([promise, new Promise(function (_, reject) {
      setTimeout(function () { reject(new Error((label || '요청') + ' 시간 초과 ' + Math.round(ms / 1000) + '초')); }, ms);
    })]);
  }

  function fetchJson(url, signal, timeoutMs) {
    var ctrl = new AbortController();
    var timer = setTimeout(function () { ctrl.abort(); }, timeoutMs || 8000);
    var onAbort = function () { ctrl.abort(); };
    if (signal) {
      if (signal.aborted) ctrl.abort();
      else signal.addEventListener('abort', onAbort);
    }
    return fetch(url, { signal: ctrl.signal, credentials: 'omit', headers: { Accept: 'application/json' } })
      .then(function (res) {
        if (!res.ok) throw new Error('HTTP ' + res.status);
        return res.json();
      })
      .then(function (data) {
        clearTimeout(timer);
        if (signal) signal.removeEventListener('abort', onAbort);
        return data;
      }, function (err) {
        clearTimeout(timer);
        if (signal) signal.removeEventListener('abort', onAbort);
        throw err;
      });
  }

  function fetchText(url, signal, timeoutMs) {
    var ctrl = new AbortController();
    var timer = setTimeout(function () { ctrl.abort(); }, timeoutMs || 9000);
    var onAbort = function () { ctrl.abort(); };
    if (signal) {
      if (signal.aborted) ctrl.abort();
      else signal.addEventListener('abort', onAbort);
    }
    return fetch(url, { signal: ctrl.signal, credentials: 'omit' })
      .then(function (res) {
        if (!res.ok) throw new Error('HTTP ' + res.status);
        return res.text();
      })
      .then(function (t) {
        clearTimeout(timer);
        if (signal) signal.removeEventListener('abort', onAbort);
        return t;
      }, function (err) {
        clearTimeout(timer);
        if (signal) signal.removeEventListener('abort', onAbort);
        throw err;
      });
  }

  /* ------------------------------------------------------------ 위키백과 */
  function wikiSearch(lang, q, limit) {
    var url = 'https://' + lang + '.wikipedia.org/w/api.php?action=query&list=search' +
      '&srsearch=' + encodeURIComponent(q) + '&srlimit=' + (limit || 3) +
      '&srnamespace=0&format=json&origin=*';
    return fetchJson(url, null, 7000).then(function (d) {
      return ((d.query && d.query.search) || []).map(function (x) { return x.title; });
    });
  }

  function wikiPage(lang, title) {
    var url = 'https://' + lang + '.wikipedia.org/w/api.php?action=query' +
      '&prop=extracts|info&explaintext=1&exsectionformat=plain&redirects=1&inprop=url' +
      '&titles=' + encodeURIComponent(title) + '&format=json&origin=*';
    return fetchJson(url, null, 9000).then(function (d) {
      var pages = (d.query && d.query.pages) || {};
      var key = Object.keys(pages)[0];
      var p = key ? pages[key] : null;
      if (!p || p.missing !== undefined || !s(p.extract)) return null;
      return {
        title: p.title,
        url: p.fullurl || ('https://' + lang + '.wikipedia.org/wiki/' + encodeURIComponent(p.title)),
        text: s(p.extract),
        lang: lang
      };
    });
  }

  async function runWikipedia(ctx) {
    var q = ctx.termKo;
    var titles = await wikiSearch('ko', q, 3).catch(function () { return []; });
    var pages = await Promise.all(titles.slice(0, 2).map(function (t) {
      return wikiPage('ko', t).catch(function () { return null; });
    }));
    if (ctx.termEn) {
      var enTitles = await wikiSearch('en', ctx.termEn, 2).catch(function () { return []; });
      pages = pages.concat(await Promise.all(enTitles.slice(0, 1).map(function (t) {
        return wikiPage('en', t).catch(function () { return null; });
      })));
    }
    /* 주제어가 제목·본문에 걸린 문서를 앞에 둔다 */
    var keys = s(ctx.topic).split(/\s+/).concat(s(ctx.termEn).split(/\s+/))
      .filter(function (w) { return w.length >= 2; });
    pages = pages.filter(Boolean).map(function (p) {
      var sc = 0;
      keys.forEach(function (k) {
        if (p.title.indexOf(k) >= 0) sc += 3;
        else if (p.text.slice(0, 2000).indexOf(k) >= 0) sc += 1;
      });
      return { page: p, score: sc };
    }).sort(function (a, b) { return b.score - a.score; });
    var top = pages.filter(function (x) { return x.score > 0; }).map(function (x) { return x.page; });
    if (!top.length) top = pages.slice(0, 1).map(function (x) { return x.page; });

    var items = [], figures = [];
    top.forEach(function (p) {
      var lead = sentencesOf(p.text).slice(0, 3).join(' ');
      items.push({
        provider: p.lang === 'en' ? '위키백과(EN)' : '위키백과',
        title: p.title,
        url: p.url,
        snippet: cut(lead || p.text, 260),
        date: ''
      });
      figures = figures.concat(figuresFrom(p.text, { title: p.title, url: p.url, provider: '위키백과' }, 4,
        s(ctx.topic).split(/\s+/).concat(['점유율', '매출', '수출', '성장'])));
    });
    return { items: items, figures: figures.slice(0, 8) };
  }

  /* -------------------------------------------------------------- Wikidata */
  function labelOf(h) {
    if (!h) return '';
    if (h.display && h.display.label) return s(h.display.label.value);
    return s(h.label);
  }
  function descriptionOf(h) {
    if (!h) return '';
    if (h.display && h.display.description) return s(h.display.description.value);
    return s(h.description);
  }

  async function runWikidata(ctx) {
    function ask(term) {
      return fetchJson('https://www.wikidata.org/w/api.php?action=wbsearchentities' +
        '&search=' + encodeURIComponent(term) + '&language=ko&uselang=ko&limit=3&format=json&origin=*', null, 6000);
    }
    var d = await ask(ctx.topic).catch(function () { return { search: [] }; });
    if (!((d.search || []).length)) {
      var head = s(ctx.topic).split(/\s+/)[0];
      if (head && head !== ctx.topic) d = await ask(head).catch(function () { return { search: [] }; });
    }
    var items = (d.search || []).slice(0, 3).map(function (h) {
      return {
        provider: 'Wikidata',
        title: labelOf(h) || h.id,
        url: (s(h.concepturi) || ('https://www.wikidata.org/wiki/' + h.id)).replace(/^http:/, 'https:'),
        snippet: descriptionOf(h),
        date: ''
      };
    }).filter(function (x) { return x.title && x.snippet; });
    return { items: items };
  }

  /* 한국어 주제 → 영어 표기 (OpenAlex·Crossref·Hacker News 검색용) */
  var enCache = {};
  async function englishOf(term) {
    if (!term) return '';
    if (enCache[term] !== undefined) return enCache[term];
    var d = await fetchJson('https://www.wikidata.org/w/api.php?action=wbsearchentities' +
      '&search=' + encodeURIComponent(term) + '&language=ko&uselang=ko&limit=1&format=json&origin=*', null, 5000);
    var hit = (d.search || [])[0];
    if (!hit || !hit.id) { enCache[term] = ''; return ''; }
    var e = await fetchJson('https://www.wikidata.org/w/api.php?action=wbgetentities&ids=' + hit.id +
      '&props=labels|sitelinks&languages=en&sitefilter=enwiki&format=json&origin=*', null, 5000);
    var ent = e.entities && e.entities[hit.id];
    if (!ent) { enCache[term] = ''; return ''; }
    var label = ent.labels && ent.labels.en && s(ent.labels.en.value);
    var sk = ent.sitelinks && ent.sitelinks.enwiki && s(ent.sitelinks.enwiki.title);
    enCache[term] = label || sk || '';
    return enCache[term];
  }

  async function resolveEnglish(topic) {
    var tries = [topic];
    var first = s(topic).split(/\s+/)[0];
    if (first && first !== topic) tries.push(first);
    for (var i = 0; i < tries.length; i++) {
      try {
        var en = await englishOf(tries[i]);
        if (en) return en;
      } catch (err) { /* 다음 후보 */ }
    }
    return '';
  }

  /* 검색어의 핵심 낱말이 제목·초록에 없는 결과는 버린다 (검색 API 의 느슨한 매칭 방지) */
  function primaryToken(term) {
    var list = s(term).toLowerCase().split(/[^a-z0-9가-힣]+/).filter(function (w) { return w.length >= 2; });
    return list[0] || '';
  }
  function relatedText(text, token) {
    if (!token) return true;
    return s(text).toLowerCase().indexOf(token) >= 0;
  }

  /* -------------------------------------------------------------- OpenAlex */
  function abstractOf(work) {
    var inv = work && work.abstract_inverted_index;
    if (!inv) return '';
    var slots = [];
    Object.keys(inv).forEach(function (word) {
      (inv[word] || []).forEach(function (pos) { slots[pos] = word; });
    });
    return slots.filter(function (x) { return x; }).join(' ');
  }

  async function runOpenAlex(ctx) {
    var market = /(시장|동향|전망|현황|트렌드|추세|점유율|규모)/.test(ctx.prompt);
    var term = ctx.termEn ? (market ? ctx.termEn + ' market' : ctx.termEn) : ctx.termKo;
    var url = 'https://api.openalex.org/works?search=' + encodeURIComponent(term) +
      '&per-page=5' +
      (market || Number(ctx.year) >= 2024 ? '&filter=from_publication_date:2023-01-01' : '') +
      '&mailto=docauto@users.noreply.github.com';
    var d = await fetchJson(url, null, 9000);
    var token = primaryToken(term);
    var items = ((d.results) || []).filter(function (w) {
      if (!s(w.display_name)) return false;
      return relatedText(w.display_name + ' ' + abstractOf(w), token);
    }).slice(0, 4).map(function (w) {
      var host = (w.primary_location && w.primary_location.source && w.primary_location.source.display_name) || '';
      return {
        provider: 'OpenAlex',
        title: w.display_name,
        url: w.doi ? String(w.doi) : (w.primary_location && w.primary_location.landing_page_url) || w.id,
        snippet: cut(abstractOf(w) || host, 230),
        date: w.publication_year ? String(w.publication_year) : ''
      };
    });
    return { items: items };
  }

  /* -------------------------------------------------------------- Crossref */
  async function runCrossref(ctx) {
    var term = ctx.termEn || ctx.termKo;
    var url = 'https://api.crossref.org/works?rows=4&query=' + encodeURIComponent(term) +
      '&mailto=docauto@users.noreply.github.com';
    var d = await fetchJson(url, null, 9000);
    var token = primaryToken(term);
    var items = (((d.message || {}).items) || []).map(function (w) {
      var title = (w.title || [])[0] || '';
      if (!s(title)) return null;
      if (!relatedText(title, token)) return null;
      var year = '';
      var pub = w.published || w['published-print'] || w['published-online'];
      if (pub && pub['date-parts'] && pub['date-parts'][0]) year = String(pub['date-parts'][0][0] || '');
      var host = (w['container-title'] || [])[0] || w.publisher || '';
      return {
        provider: 'Crossref',
        title: title,
        url: w.DOI ? ('https://doi.org/' + w.DOI) : '',
        snippet: cut(host, 160),
        date: year
      };
    }).filter(Boolean).slice(0, 3);
    return { items: items };
  }

  /* ----------------------------------------------------------- Hacker News */
  async function runHackerNews(ctx) {
    if (!ctx.termEn) return { items: [] };
    var d = await fetchJson('https://hn.algolia.com/api/v1/search?query=' + encodeURIComponent(ctx.termEn) +
      '&tags=story&hitsPerPage=8', null, 7000);
    var token = primaryToken(ctx.termEn);
    var items = ((d.hits) || []).filter(function (h) {
      return s(h.title) && relatedText(h.title, token);
    }).slice(0, 3).map(function (h) {
      return {
        provider: 'Hacker News',
        title: h.title,
        url: s(h.url) || ('https://news.ycombinator.com/item?id=' + h.objectID),
        snippet: cut('Hacker News · ' + (h.points || 0) + ' points · ' + s(h.created_at || '').slice(0, 10), 120),
        date: s(h.created_at || '').slice(0, 10)
      };
    });
    return { items: items };
  }

  /* ------------------------------------------------------------- World Bank */
  var WB_IND = [
    { code: 'NY.GDP.MKTP.CD', label: '명목 GDP', unit: 'usd' },
    { code: 'NY.GDP.MKTP.KD.ZG', label: 'GDP 성장률', unit: '%' },
    { code: 'FP.CPI.TOTL.ZG', label: '소비자물가 상승률', unit: '%' },
    { code: 'NE.TRD.GNFS.ZS', label: '무역 비중(GDP 대비)', unit: '%' },
    { code: 'SP.POP.TOTL', label: '인구', unit: 'count' }
  ];
  var ECON_RE = /(경제|시장|산업|성장|물가|금리|무역|수출|수입|GDP|국내총생산|인구|고용|소비)/;

  function countryOf(prompt) {
    if (/미국|US\b|USA|미국\b/.test(prompt)) return { code: 'USA', label: '미국' };
    if (/중국/.test(prompt)) return { code: 'CHN', label: '중국' };
    if (/일본/.test(prompt)) return { code: 'JPN', label: '일본' };
    if (/세계|글로벌/.test(prompt)) return { code: 'WLD', label: '세계' };
    return { code: 'KOR', label: '한국' };
  }

  function fmtWb(v, unit) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    if (unit === '%') return C.fmtNum(v, 2) + '%';
    if (unit === 'count') return C.fmtNum(v, 0) + '명';
    if (Math.abs(v) >= 1e12) return C.fmtNum(v / 1e12, 2) + '조 달러';
    if (Math.abs(v) >= 1e8) return C.fmtNum(v / 1e8, 0) + '억 달러';
    return C.fmtNum(v, 0) + ' 달러';
  }

  async function runWorldBank(ctx) {
    if (!ECON_RE.test(ctx.prompt)) return { stats: [] };
    var co = countryOf(ctx.prompt);
    var list = WB_IND.slice(0, 3);
    var parts = await Promise.all(list.map(function (ind) {
      var url = 'https://api.worldbank.org/v2/country/' + co.code + '/indicator/' + ind.code +
        '?format=json&per_page=80&date=2019:2026';
      return fetchJson(url, null, 5000).then(function (d) {
        var rows = (d && d[1]) || [];
        var hit = rows.filter(function (r) { return r && r.value !== null && r.value !== undefined; })
          .sort(function (a, b) { return Number(b.date) - Number(a.date); })[0];
        if (!hit) return null;
        return {
          label: ind.label + ' · ' + co.label,
          value: fmtWb(hit.value, ind.unit),
          year: String(hit.date),
          source: 'World Bank',
          url: 'https://data.worldbank.org/indicator/' + ind.code + '?locations=' + co.code
        };
      }).catch(function () { return null; });
    }));
    return { stats: parts.filter(Boolean) };
  }

  /* ------------------------------------------------------ DuckDuckGo Instant */
  async function runDuckDuckGo(ctx) {
    var raw = await fetchText('https://api.duckduckgo.com/?q=' + encodeURIComponent(ctx.termKo) +
      '&format=json&no_html=1&skip_disambig=1', null, 5000);
    var d = {};
    try { d = JSON.parse(raw); } catch (err) { return { items: [] }; }
    var items = [];
    if (s(d.AbstractText) && s(d.AbstractURL)) {
      items.push({
        provider: 'DuckDuckGo',
        title: s(d.Heading) || ctx.termKo,
        url: s(d.AbstractURL),
        snippet: cut(d.AbstractText, 240),
        date: ''
      });
    }
    ((d.RelatedTopics) || []).slice(0, 3).forEach(function (t) {
      if (t && s(t.Text) && s(t.FirstURL)) {
        items.push({ provider: 'DuckDuckGo', title: cut(t.Text, 60), url: t.FirstURL, snippet: cut(t.Text, 200), date: '' });
      }
    });
    return { items: uniqBy(items, function (x) { return x.url; }).slice(0, 2) };
  }

  /* --------------------------------------------------- OpenAI 웹검색 (BYOK) */
  function parseResponses(data) {
    var text = '';
    var items = [];
    var seen = {};
    ((data && data.output) || []).forEach(function (item) {
      if (item.type !== 'message' || !item.content) return;
      item.content.forEach(function (part) {
        if (part.type !== 'output_text') return;
        text += s(part.text) + '\n';
        (part.annotations || []).forEach(function (a) {
          if (!a || a.type !== 'url_citation' || !s(a.url)) return;
          if (seen[a.url]) return;
          seen[a.url] = 1;
          items.push({
            provider: 'OpenAI 웹검색',
            title: s(a.title) || s(a.url),
            url: s(a.url),
            snippet: '',
            date: ''
          });
        });
      });
    });
    return { text: text, items: items };
  }

  async function runOpenAI(ctx, key) {
    var instruction = '문서 작성에 쓸 사실을 웹에서 찾아 정리한다.\n' +
      '요청: ' + ctx.prompt + '\n' +
      '규칙: 실제 검색 결과에 있는 내용만 쓴다. 확인되지 않으면 빈 배열로 둔다. 추정하지 않는다.\n' +
      'JSON 하나로만 답한다: {"summary":"3문장 이내",' +
      '"facts":[{"label":"항목","value":"수치+단위","source_title":"출처 제목","source_url":"https://..."}],' +
      '"sources":[{"title":"출처 제목","url":"https://..."}]}';
    var body = {
      model: 'gpt-4o-mini',
      tools: [{ type: 'web_search_preview' }],
      input: instruction
    };
    var res = await fetch('https://api.openai.com/v1/responses', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + key },
      body: JSON.stringify(body)
    });
    if (!res.ok) {
      var detail = '';
      try { var e = await res.json(); detail = (e.error && e.error.message) || ''; } catch (err) { /* 무시 */ }
      throw new Error('HTTP ' + res.status + (detail ? ' · ' + cut(detail, 80) : ''));
    }
    var data = await res.json();
    var parsed = parseResponses(data);
    var figures = [];
    var jsonText = (parsed.text.match(/\{[\s\S]*\}/) || [''])[0];
    if (jsonText) {
      try {
        var obj = JSON.parse(jsonText);
        (obj.facts || []).forEach(function (f) {
          if (!s(f && f.label)) return;
          figures.push({
            label: cut(f.label + (s(f.value) ? ' — ' + s(f.value) : ''), 118),
            value: s(f.value) || '—',
            source: s(f.source_title) || 'OpenAI 웹검색',
            url: s(f.source_url) || '',
            provider: 'OpenAI 웹검색'
          });
        });
        (obj.sources || []).forEach(function (src) {
          if (!s(src && src.url)) return;
          if (parsed.items.some(function (x) { return x.url === src.url; })) return;
          parsed.items.push({ provider: 'OpenAI 웹검색', title: s(src.title) || s(src.url), url: s(src.url), snippet: '', date: '' });
        });
      } catch (err) { /* JSON 이 아니면 본문에서 수치만 뽑는다 */ }
    }
    if (!figures.length && parsed.text) {
      figures = figuresFrom(parsed.text, { title: 'OpenAI 웹검색', url: '', provider: 'OpenAI 웹검색' }, 6);
    }
    parsed.items = parsed.items.slice(0, 10).map(function (it) {
      return Object.assign({}, it, { snippet: it.snippet || cut(parsed.text, 200) });
    });
    return { items: parsed.items, figures: figures.slice(0, 10) };
  }

  /* ------------------------------------------- 로컬 서버(/api/search) 감지 */
  var serverCache = null;
  function hasServer() {
    if (serverCache !== null) return Promise.resolve(serverCache);
    var h = location.hostname;
    if (!(h === 'localhost' || h === '127.0.0.1' || h === '0.0.0.0')) {
      serverCache = false;
      return Promise.resolve(false);
    }
    var ctrl = new AbortController();
    var timer = setTimeout(function () { ctrl.abort(); }, 1800);
    return fetch(location.href, { method: 'HEAD', signal: ctrl.signal, credentials: 'omit' })
      .then(function (res) {
        clearTimeout(timer);
        serverCache = res.headers.get('X-Docauto-Search') === '1';
        return serverCache;
      })
      .catch(function () {
        clearTimeout(timer);
        serverCache = false;
        return false;
      });
  }

  async function runServer(ctx) {
    var out = { items: [], figures: [], stats: [] };
    var list = ctx.queries.slice(0, 2);
    for (var i = 0; i < list.length; i++) {
      try {
        var d = await fetchJson('/api/search?q=' + encodeURIComponent(list[i].q) + '&lang=ko', null, 12000);
        (d.items || []).forEach(function (it) {
          out.items.push({
            provider: s(it.provider) || '뉴스',
            title: s(it.title),
            url: s(it.url),
            snippet: s(it.snippet),
            date: s(it.date)
          });
        });
        (d.figures || []).forEach(function (f) { out.figures.push(f); });
        (d.stats || []).forEach(function (x) { out.stats.push(x); });
      } catch (err) { /* 서버 검색은 없어도 나머지로 만든다 */ }
    }
    return out;
  }

  /* ------------------------------------------------------------ 실행·병합 */
  var PRIORITY = ['뉴스', 'OpenAI 웹검색', '위키백과', '위키백과(EN)', 'Wikidata', 'OpenAlex', 'Crossref', 'Hacker News', 'DuckDuckGo'];

  function providerRank(p) {
    var i = PRIORITY.indexOf(p);
    return i < 0 ? PRIORITY.length : i;
  }

  function mergeItems(lists) {
    var all = [];
    lists.forEach(function (l) { (l || []).forEach(function (x) { if (x && x.title) all.push(x); }); });
    all = uniqBy(all, function (x) { return low(x.url) || low(x.title); });
    all = uniqBy(all, function (x) { return low(x.title); });
    all.sort(function (a, b) {
      var d = providerRank(a.provider) - providerRank(b.provider);
      if (d) return d;
      return String(b.date || '').localeCompare(String(a.date || ''));
    });
    return all;
  }

  async function collect(prompt, plan, opts) {
    opts = opts || {};
    var started = Date.now();
    var det = buildQueries(prompt, plan);
    var out = {
      attempted: false,
      mode: '',
      topic: det.topic,
      year: det.year,
      queries: det.queries.map(function (q) { return { q: q }; }),
      items: [],
      figures: [],
      stats: [],
      providers: [],
      errors: [],
      tookMs: 0,
      keyed: false
    };
    if (!det.queries.length) return out;
    out.attempted = true;
    if (opts.onProgress) opts.onProgress({ stage: 'queries', queries: out.queries });

    var ctx = {
      prompt: s(prompt),
      topic: det.topic,
      year: det.year,
      termKo: det.queries[0],
      termEn: /[A-Za-z]{3,}/.test(det.topic) ? det.topic : '',
      queries: out.queries
    };

    /* 영어 표기 확인 — OpenAlex·Crossref·Hacker News 검색용 (실패해도 진행) */
    if (!ctx.termEn) {
      ctx.termEn = await Promise.race([resolveEnglish(det.topic), sleep(2600).then(function () { return ''; })]);
    }

    var CAP = 9000;
    var jobs = [
      { id: 'wikipedia', label: '위키백과', run: function () { return runWikipedia(ctx); } },
      { id: 'wikidata', label: 'Wikidata', run: function () { return runWikidata(ctx); } },
      { id: 'openalex', label: 'OpenAlex', run: function () { return runOpenAlex(ctx); } },
      { id: 'crossref', label: 'Crossref', run: function () { return runCrossref(ctx); } },
      { id: 'hn', label: 'Hacker News', run: function () { return runHackerNews(ctx); } },
      { id: 'worldbank', label: 'World Bank', run: function () { return runWorldBank(ctx); } },
      { id: 'ddg', label: 'DuckDuckGo', run: function () { return runDuckDuckGo(ctx); } }
    ];
    if (await hasServer()) {
      jobs.unshift({ id: 'server', label: '로컬 검색 서버', cap: 16000, run: function () { return runServer(ctx); } });
    }
    if (opts.key) {
      out.keyed = true;
      jobs.unshift({ id: 'openai', label: 'OpenAI 웹검색', cap: 24000, run: function () { return runOpenAI(ctx, opts.key); } });
    }
    if (opts.onProgress) {
      opts.onProgress({ stage: 'search', queries: out.queries, providers: jobs.map(function (j) { return { label: j.label, status: 'wait' }; }) });
    }

    var results = await Promise.all(jobs.map(function (job) {
      var t0 = Date.now();
      return withTimeout(Promise.resolve().then(function () { return job.run(); }), job.cap || CAP, job.label)
        .then(function (r) { return { job: job, ok: true, data: r || {}, ms: Date.now() - t0 }; })
        .catch(function (err) { return { job: job, ok: false, error: s(err && err.message) || '실패', ms: Date.now() - t0 }; });
    }));

    var itemLists = [], figureLists = [];
    results.forEach(function (r) {
      var data = r.data || {};
      var items = data.items || [];
      var figs = data.figures || [];
      if (r.ok) {
        itemLists.push(items);
        figureLists.push(figs);
        if (data.stats && data.stats.length) out.stats = out.stats.concat(data.stats);
      }
      var count = r.ok ? (items.length + figs.length + ((data.stats || []).length)) : 0;
      /* DuckDuckGo 는 덤으로 시도하는 경로 — 비어 있거나 실패해도 문서에는 영향이 없다 */
      var soft = r.job.id === 'ddg';
      out.providers.push({
        id: r.job.id,
        label: r.job.label,
        ok: r.ok,
        count: count,
        ms: r.ms,
        error: r.ok || soft ? '' : r.error,
        status: !r.ok ? (soft ? 'empty' : 'fail') : count ? 'ok' : 'empty'
      });
      if (!r.ok && !soft) out.errors.push(r.job.label + ': ' + r.error);
    });

    out.items = mergeItems(itemLists).slice(0, 18);
    out.figures = uniqBy(figureLists.reduce(function (a, b) { return a.concat(b); }, []), function (f) { return f.label; })
      .map(function (f) { return { label: f.label, value: f.value, source: f.source, url: f.url, provider: f.provider }; })
      .slice(0, 16);
    out.stats = uniqBy(out.stats, function (x) { return x.label; }).slice(0, 6);
    out.mode = out.keyed ? 'openai+public' : (out.providers.some(function (p) { return p.id === 'server' && p.count; }) ? 'server+public' : 'public');
    out.tookMs = Date.now() - started;
    if (opts.onProgress) opts.onProgress({ stage: 'done', result: out });
    return out;
  }

  ATC.websearch = {
    needsSearch: needsSearch,
    buildQueries: buildQueries,
    collect: collect,
    figuresFrom: figuresFrom,
    hasServer: hasServer,
    providersOf: function (r) {
      return ((r && r.providers) || []).filter(function (p) { return p.count; }).map(function (p) { return p.label + ' ' + p.count; }).join(' · ');
    },
    sourceCount: function (r) {
      var seen = {};
      ((r && r.items) || []).forEach(function (x) { if (x.url) seen[x.url] = 1; });
      ((r && r.stats) || []).forEach(function (x) { if (x.url) seen[x.url] = 1; });
      ((r && r.figures) || []).forEach(function (x) { if (x.url) seen[x.url] = 1; });
      return Object.keys(seen).length;
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);
