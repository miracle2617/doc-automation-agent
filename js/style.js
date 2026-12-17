/* ==========================================================================
   문서 자동화 · style.js
   문서·메일 문체 규칙과 Live AI(BYOK) 호출
   · 사람이 쓴 보고서처럼: 두괄식, 실제 수치, 짧은 문장, 상투어 금지
   · 키는 브라우저에만 저장하고, 호출은 사용자가 누를 때만 나간다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});

  var SYSTEM_PROMPT = [
    '너는 한국 대기업 경영기획팀에서 10년 넘게 보고서를 써 온 실무자다.',
    '아래 규칙을 지켜 문장을 다듬는다.',
    '1. 두괄식으로 쓴다. 첫 문장에 결론과 핵심 수치를 넣는다.',
    '2. 숫자는 원문에 있는 값만 쓴다. 없는 수치를 만들지 않는다.',
    '3. "AI가 분석한 결과", "종합적으로 살펴보겠습니다", "다양한 측면에서 긍정적인 효과가 기대됩니다",',
    '   "체계적인 접근이 필요합니다" 같은 상투어·번역투를 쓰지 않는다.',
    '4. 한 문장은 40자 안팎으로 끊고, 실제 담당자·기한·금액처럼 행동으로 이어지는 말을 쓴다.',
    '5. 형용사 대신 근거를 쓴다. "매우 중요" 대신 "미청구 4건 2,320만원"처럼 적는다.',
    '6. 문서에 "AI", "인공지능", "생성"이라는 말을 쓰지 않는다. 사람이 쓴 업무 문서로 읽히게 한다.',
    '7. 출력은 다듬은 본문만. 설명·머리말·따옴표를 붙이지 않는다.'
  ].join('\n');

  /** OpenAI 호환 /chat/completions 호출 — 실패는 그대로 알린다(조용히 삼키지 않음) */
  async function polish(settings, text, opts) {
    opts = opts || {};
    if (!settings || !settings.aiKey) throw new Error('AI 키가 없습니다. 고급 설정에서 키를 넣어 주세요.');
    var base = String(settings.aiBase || 'https://api.openai.com/v1').replace(/\/+$/, '');
    var res = await fetch(base + '/chat/completions', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: 'Bearer ' + settings.aiKey
      },
      body: JSON.stringify({
        model: settings.aiModel || 'gpt-4o-mini',
        temperature: 0.3,
        messages: [
          { role: 'system', content: SYSTEM_PROMPT },
          { role: 'user', content: text }
        ]
      })
    });
    var raw = await res.text();
    var json = null;
    try { json = JSON.parse(raw); } catch (e) { json = null; }
    if (!res.ok) {
      var msg = json && json.error && json.error.message ? json.error.message : raw.slice(0, 200);
      throw new Error('HTTP ' + res.status + ' — ' + msg);
    }
    var out = json && json.choices && json.choices[0] && json.choices[0].message ? json.choices[0].message.content : '';
    if (!out) throw new Error('응답이 비어 있습니다.');
    return out.trim();
  }

  ATC.style = { SYSTEM_PROMPT: SYSTEM_PROMPT, polish: polish };
})(typeof window !== 'undefined' ? window : globalThis);
