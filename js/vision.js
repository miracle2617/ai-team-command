/* ==========================================================================
   AI TEAM COMMAND · vision.js
   사진 속 글자·표 읽기 (BYOK · OpenAI 호환 Vision API)
   · 사용자가 승인한 뒤에만 사진을 외부로 보낸다 (app.js 승인 모달)
   · 키가 없으면 아무것도 꾸며내지 않는다 — 호출 자체를 하지 않는다
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});

  var PROMPT = '이 사진에 있는 표나 영수증·문서의 글자를 그대로 읽어 주세요. ' +
    '표라면 첫 줄에 열 이름을 넣고 탭(TAB)으로 구분한 TSV 만 출력하세요. ' +
    '설명 문장, 마크다운 기호, 코드블록(```)은 쓰지 마세요. ' +
    '보이지 않는 값은 추측하지 말고 비워 두세요. 표가 없으면 글자를 줄바꿈으로만 적어 주세요.';

  function endpoint(base) {
    return String(base || 'https://api.openai.com/v1').replace(/\/+$/, '') + '/chat/completions';
  }

  async function callVision(settings, image) {
    var key = settings && settings.aiKey;
    if (!key) throw new Error('AI API 키가 없습니다. 고급 설정에서 키를 먼저 넣어 주세요.');
    var model = settings.aiModel || 'gpt-4o-mini';
    var body = {
      model: model,
      temperature: 0,
      max_tokens: 1600,
      messages: [
        { role: 'system', content: '너는 사진에서 표를 정확히 옮겨 적는 도구다. 주어진 형식만 출력한다.' },
        { role: 'user', content: [
          { type: 'text', text: PROMPT },
          { type: 'image_url', image_url: { url: image.dataUrl, detail: 'high' } }
        ] }
      ]
    };
    var ctrl = typeof AbortController === 'function' ? new AbortController() : null;
    var timer = ctrl ? setTimeout(function () { ctrl.abort(); }, 60000) : null;
    var res;
    try {
      res = await fetch(endpoint(settings.aiBase), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + key },
        body: JSON.stringify(body),
        signal: ctrl ? ctrl.signal : undefined
      });
    } catch (e) {
      if (timer) clearTimeout(timer);
      throw new Error('사진을 보내지 못했습니다 (네트워크 또는 CORS). 키·주소를 확인해 주세요.');
    }
    if (timer) clearTimeout(timer);
    if (!res.ok) {
      var msg = '';
      try { var j = await res.json(); msg = (j.error && j.error.message) || ''; } catch (e2) { /* ignore */ }
      throw new Error('AI 응답 오류 (HTTP ' + res.status + ')' + (msg ? ' — ' + msg : '') + '. 모델이 사진을 지원하는지 확인해 주세요.');
    }
    var data = await res.json();
    var text = data && data.choices && data.choices[0] && data.choices[0].message ? data.choices[0].message.content : '';
    if (!text) throw new Error('AI가 빈 답을 보냈습니다.');
    return String(text);
  }

  /** AI 답변 → 표 (탭 구분 우선, 없으면 쉼표·공백) */
  function parseTable(text, name) {
    var t = String(text || '').replace(/```[a-z]*\n?/gi, '').replace(/```/g, '').trim();
    if (!t) return null;
    var lines = t.split(/\r?\n/).filter(function (l) { return l.trim() !== ''; });
    if (!lines.length) return null;
    var delim = (lines[0].indexOf('\t') >= 0) ? '\t' : (lines[0].indexOf(',') >= 0 ? ',' : null);
    var matrix = lines.map(function (l) {
      if (delim) return l.split(delim).map(function (c) { return c.trim(); });
      return l.trim().split(/\s{2,}/).map(function (c) { return c.trim(); });
    });
    var width = Math.max.apply(null, matrix.map(function (r) { return r.length; }));
    if (width < 2) return { text: t, table: null };
    var headers = matrix[0];
    var rows = matrix.slice(1);
    return {
      text: t,
      table: { name: name, source: name, headers: headers, rows: rows }
    };
  }

  ATC.vision = {
    available: function (settings) { return !!(settings && settings.aiKey); },
    read: callVision,
    parseTable: parseTable
  };
})(window);
