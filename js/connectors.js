/* ==========================================================================
   AI TEAM COMMAND · connectors.js
   외부 소프트웨어 연결 — CRM · 태스크보드 · 팀 채팅 · 메일 · 커스텀 API
   · 안전장치: 기본은 읽기 전용. 쓰기(POST/PUT/PATCH)는 승인 카드를 거친다. DELETE 는 기본 차단.
   · 실패를 성공으로 속이지 않는다: CORS 차단 / 타임아웃 / HTTP 오류를 구분해 보여 준다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  var MASK = '••••••••';

  var CATALOG = [
    {
      id: 'hubspot', name: 'HubSpot', group: 'CRM', accent: '#FF7A59', cors: 'allowed',
      easy: '영업 파이프라인에 태스크를 만들고 담당을 지정합니다.',
      auth: 'bearer', tokenLabel: 'Private app 토큰', fields: [{ key: 'token', label: '토큰' }],
      actions: [
        { id: 'contacts', label: '연락처 조회 (읽기)', method: 'GET', url: 'https://api.hubapi.com/crm/v3/objects/contacts?limit=5' },
        { id: 'task', label: '태스크 생성 (쓰기)', method: 'POST', url: 'https://api.hubapi.com/crm/v3/objects/tasks', external: true, body: '{\n  "properties": {\n    "hs_task_subject": "{{task}}",\n    "hs_task_body": "{{note}}",\n    "hs_timestamp": "{{due}}",\n    "hs_task_status": "NOT_STARTED"\n  }\n}' }
      ]
    },
    {
      id: 'salesforce', name: 'Salesforce', group: 'CRM', accent: '#00A1E0', cors: 'allowed',
      easy: '표준 객체에 태스크를 기록합니다. 인스턴스 주소가 필요합니다.',
      auth: 'bearer', tokenLabel: 'OAuth 액세스 토큰', fields: [{ key: 'base', label: '인스턴스 URL', placeholder: 'https://my.salesforce.com' }, { key: 'token', label: '토큰' }],
      actions: [
        { id: 'query', label: '태스크 조회 (읽기)', method: 'GET', url: '{{base}}/services/data/v60.0/query?q=SELECT+Id,Subject+FROM+Task+LIMIT+5' },
        { id: 'task', label: '태스크 생성 (쓰기)', method: 'POST', url: '{{base}}/services/data/v60.0/sobjects/Task', external: true, body: '{\n  "Subject": "{{task}}",\n  "Description": "{{note}}",\n  "ActivityDate": "{{due}}",\n  "Status": "Not Started"\n}' }
      ]
    },
    {
      id: 'jira', name: 'Jira', group: '태스크보드', accent: '#0052CC', cors: 'allowed',
      easy: '이슈를 만들어 담당자와 마감일을 지정합니다.',
      auth: 'basic', tokenLabel: '이메일 + API 토큰', fields: [{ key: 'base', label: '사이트 URL', placeholder: 'https://회사.atlassian.net' }, { key: 'username', label: '이메일' }, { key: 'token', label: 'API 토큰' }],
      actions: [
        { id: 'search', label: '이슈 조회 (읽기)', method: 'GET', url: '{{base}}/rest/api/3/search?maxResults=5&jql=order+by+updated' },
        { id: 'issue', label: '이슈 생성 (쓰기)', method: 'POST', url: '{{base}}/rest/api/3/issue', external: true, body: '{\n  "fields": {\n    "project": { "key": "{{projectKey}}" },\n    "summary": "{{task}}",\n    "description": "{{note}}",\n    "issuetype": { "name": "Task" },\n    "duedate": "{{due}}"\n  }\n}' }
      ]
    },
    {
      id: 'asana', name: 'Asana', group: '태스크보드', accent: '#F06A6A', cors: 'allowed',
      easy: '프로젝트에 태스크를 만들고 담당을 붙입니다.',
      auth: 'bearer', tokenLabel: 'Personal access token', fields: [{ key: 'token', label: '토큰' }, { key: 'project', label: '프로젝트 ID' }],
      actions: [
        { id: 'projects', label: '프로젝트 조회 (읽기)', method: 'GET', url: 'https://app.asana.com/api/1.0/projects?limit=5' },
        { id: 'task', label: '태스크 생성 (쓰기)', method: 'POST', url: 'https://app.asana.com/api/1.0/tasks', external: true, body: '{\n  "data": {\n    "name": "{{task}}",\n    "notes": "{{note}}",\n    "due_on": "{{due}}",\n    "projects": ["{{project}}"]\n  }\n}' }
      ]
    },
    {
      id: 'notion', name: 'Notion', group: '태스크보드', accent: '#111111', cors: 'blocked',
      easy: '데이터베이스에 회의·결정 기록을 남깁니다.',
      auth: 'apikey', keyName: 'Authorization', keyPrefix: 'Bearer ', tokenLabel: 'Integration 토큰',
      fields: [{ key: 'token', label: '토큰' }, { key: 'database', label: '데이터베이스 ID' }],
      note: 'Notion API 는 브라우저 직접 호출(CORS)을 허용하지 않습니다. 프록시 주소를 넣어야 실제로 전송됩니다.',
      actions: [
        { id: 'page', label: '페이지 만들기 (쓰기)', method: 'POST', url: 'https://api.notion.com/v1/pages', external: true, headers: { 'Notion-Version': '2022-06-28' }, body: '{\n  "parent": { "database_id": "{{database}}" },\n  "properties": { "이름": { "title": [{ "text": { "content": "{{task}}" } }] } }\n}' }
      ]
    },
    {
      id: 'slack', name: 'Slack', group: '팀 채팅', accent: '#611F69', cors: 'allowed',
      easy: '채널에 오늘의 브리핑을 올립니다.',
      auth: 'none', tokenLabel: 'Incoming Webhook URL', fields: [{ key: 'webhook', label: 'Webhook URL', placeholder: 'https://hooks.slack.com/services/…' }],
      actions: [
        { id: 'webhook', label: '채널 알림 (쓰기)', method: 'POST', url: '{{webhook}}', external: true, body: '{\n  "text": "{{text}}"\n}' }
      ]
    },
    {
      id: 'teams', name: 'Microsoft Teams', group: '팀 채팅', accent: '#4B53BC', cors: 'allowed',
      easy: '팀 채널에 브리핑 카드를 보냅니다.',
      auth: 'none', tokenLabel: 'Incoming Webhook URL', fields: [{ key: 'webhook', label: 'Webhook URL', placeholder: 'https://…webhook.office.com/…' }],
      actions: [
        { id: 'webhook', label: '채널 알림 (쓰기)', method: 'POST', url: '{{webhook}}', external: true, body: '{\n  "text": "{{text}}"\n}' }
      ]
    },
    {
      id: 'gmail', name: 'Gmail', group: '메일', accent: '#D93025', cors: 'allowed',
      easy: 'Gmail 로 점검 결과를 발송합니다.',
      auth: 'bearer', tokenLabel: 'OAuth 액세스 토큰', fields: [{ key: 'token', label: '토큰' }],
      note: 'Gmail API 는 OAuth 토큰이 필요합니다. 토큰이 없으면 「Gmail 작성 창」으로 초안만 열 수 있습니다.',
      actions: [
        { id: 'list', label: '받은편지함 조회 (읽기)', method: 'GET', url: 'https://gmail.googleapis.com/gmail/v1/users/me/messages?maxResults=5' },
        { id: 'send', label: '메일 발송 (쓰기)', method: 'POST', url: 'https://gmail.googleapis.com/gmail/v1/users/me/messages/send', external: true, body: '{\n  "raw": "{{raw}}"\n}' }
      ]
    },
    {
      id: 'outlook', name: 'Outlook', group: '메일', accent: '#0078D4', cors: 'allowed',
      easy: 'Microsoft 365 계정으로 메일을 보냅니다.',
      auth: 'bearer', tokenLabel: 'Graph 액세스 토큰', fields: [{ key: 'token', label: '토큰' }],
      actions: [
        { id: 'send', label: '메일 발송 (쓰기)', method: 'POST', url: 'https://graph.microsoft.com/v1.0/me/sendMail', external: true, body: '{\n  "message": {\n    "subject": "{{subject}}",\n    "body": { "contentType": "Text", "content": "{{body}}" },\n    "toRecipients": [{ "emailAddress": { "address": "{{to}}" } }]\n  }\n}' }
      ]
    },
    {
      id: 'naver', name: '네이버 메일', group: '메일', accent: '#03C75A', cors: 'unknown',
      easy: '네이버 메일은 사내 브릿지(게이트웨이) 주소로 보냅니다.',
      auth: 'apikey', keyName: 'X-Bridge-Key', tokenLabel: '브릿지 키',
      fields: [{ key: 'gateway', label: '브릿지 주소', placeholder: 'https://…/naver' }, { key: 'token', label: '브릿지 키' }],
      note: '브라우저는 네이버 메일(SMTP)에 직접 접속할 수 없습니다. 브릿지 주소가 없으면 「메일 앱」으로 초안만 열립니다.',
      actions: [
        { id: 'send', label: '메일 발송 (쓰기)', method: 'POST', url: '{{gateway}}/send', external: true, body: '{\n  "to": "{{to}}",\n  "subject": "{{subject}}",\n  "body": "{{body}}"\n}' }
      ]
    },
    {
      id: 'custom', name: '커스텀 API · 웹훅', group: '고급', accent: '#5B8CFF', cors: 'unknown',
      easy: '우리 회사 시스템에 직접 쏩니다. 주소와 본문만 넣으면 됩니다.',
      auth: 'none', tokenLabel: '', fields: [{ key: 'base', label: 'URL', placeholder: 'https://…' }, { key: 'token', label: '토큰(선택)' }],
      actions: [
        { id: 'post', label: 'POST 요청 (쓰기)', method: 'POST', url: '{{base}}', external: true, body: '{\n  "title": "{{task}}",\n  "date": "{{date}}",\n  "body": "{{note}}"\n}' },
        { id: 'get', label: 'GET 요청 (읽기)', method: 'GET', url: '{{base}}' }
      ]
    }
  ];

  function byId(id) {
    for (var i = 0; i < CATALOG.length; i++) if (CATALOG[i].id === id) return CATALOG[i];
    return null;
  }

  function instance(catalogId, actionId) {
    var cat = byId(catalogId) || byId('custom');
    var act = null;
    (cat.actions || []).forEach(function (a) { if (a.id === actionId) act = a; });
    act = act || cat.actions[0];
    var inst = {
      id: 'c-' + cat.id,
      catalogId: cat.id,
      name: cat.name,
      actionId: act.id,
      method: act.method,
      url: act.url,
      body: act.body || '',
      headers: Object.assign({ 'Content-Type': 'application/json' }, act.headers || {}),
      auth: { type: cat.auth || 'none', keyName: cat.keyName || 'X-API-Key', keyPrefix: cat.keyPrefix || '', token: '', username: '', password: '' },
      values: {},
      proxy: '',
      mode: 'live',
      external: act.external !== false,
      note: cat.note || '',
      policy: { readOnly: true, allowDelete: false }
    };
    (cat.fields || []).forEach(function (f) {
      inst.values[f.key] = f.key === 'base' || f.key === 'webhook' || f.key === 'gateway' ? '' : '';
    });
    return inst;
  }

  /* ------------------------------------------------------------- 요청 조립 */
  function fill(tpl, vars) {
    var missing = [];
    var out = String(tpl || '').replace(/\{\{\s*([\w.$-]+)\s*\}\}/g, function (m, key) {
      var v = vars[key];
      if (v === undefined || v === null || v === '') { missing.push(key); return m; }
      return typeof v === 'object' ? JSON.stringify(v) : String(v);
    });
    return { text: out, missing: missing.filter(function (v, i, a) { return a.indexOf(v) === i; }) };
  }

  function resolvedUrl(inst, vars) {
    var v = Object.assign({}, vars, inst.values || {});
    if (inst.values && inst.values.base) v.base = inst.values.base;
    if (inst.values && inst.values.webhook) v.webhook = inst.values.webhook;
    if (inst.values && inst.values.gateway) v.gateway = inst.values.gateway;
    var url = fill(inst.url, v).text;
    if (inst.proxy) {
      url = inst.proxy.indexOf('{url}') >= 0
        ? inst.proxy.replace('{url}', encodeURIComponent(url))
        : inst.proxy + (inst.proxy.indexOf('?') >= 0 ? '&' : '?') + 'url=' + encodeURIComponent(url);
    }
    return url;
  }

  function buildRequest(inst, vars) {
    var v = Object.assign({}, vars, inst.values || {});
    if (inst.values && inst.values.base) v.base = inst.values.base;
    if (inst.values && inst.values.webhook) v.webhook = inst.values.webhook;
    if (inst.values && inst.values.gateway) v.gateway = inst.values.gateway;
    var url = fill(inst.url, v);
    var head = {};
    Object.keys(inst.headers || {}).forEach(function (k) { head[k] = fill(inst.headers[k], v).text; });
    var auth = inst.auth || { type: 'none' };
    if (auth.type === 'bearer' && auth.token) head.Authorization = 'Bearer ' + auth.token;
    if (auth.type === 'apikey' && auth.token) {
      if ((auth.keyName || '').toLowerCase() === 'authorization') head.Authorization = (auth.keyPrefix || '') + auth.token;
      else head[auth.keyName || 'X-API-Key'] = auth.token;
    }
    if (auth.type === 'basic' && (auth.username || auth.password)) {
      try { head.Authorization = 'Basic ' + global.btoa(unescape(encodeURIComponent((auth.username || '') + ':' + (auth.password || '')))); } catch (e) { /* noop */ }
    }
    var bodyRes = inst.method === 'GET' ? { text: '', missing: [] } : fill(inst.body || '', v);
    return {
      method: String(inst.method || 'GET').toUpperCase(),
      url: url.text,
      headers: head,
      body: inst.method === 'GET' ? '' : bodyRes.text,
      missing: url.missing.concat(bodyRes.missing),
      proxied: !!inst.proxy
    };
  }

  function maskHeaders(h) {
    var out = {};
    Object.keys(h || {}).forEach(function (k) {
      out[k] = /authorization|api-key|x-bridge-key|token/i.test(k) ? (String(h[k]).split(' ')[0] + ' ' + MASK).trim() : h[k];
    });
    return out;
  }

  function guard(inst, req) {
    var isWrite = ['POST', 'PUT', 'PATCH', 'DELETE'].indexOf(req.method) >= 0;
    if (req.method === 'DELETE' && !(inst.policy && inst.policy.allowDelete)) {
      return { blocked: true, reason: '삭제(DELETE) 요청은 안전장치에서 차단되어 있습니다. 고급 설정에서 허용하기 전에는 실행되지 않습니다.' };
    }
    if (isWrite && inst.external === false) {
      return { blocked: false, needsApproval: false };
    }
    return { blocked: false, needsApproval: isWrite && !(inst.policy && inst.policy.readOnly === false) };
  }

  async function fetchJson(url, opts, timeout) {
    var ctrl = new AbortController();
    var timer = setTimeout(function () { ctrl.abort(); }, timeout || 12000);
    try {
      var res = await fetch(url, Object.assign({}, opts, { signal: ctrl.signal, mode: 'cors', credentials: 'omit', cache: 'no-store' }));
      clearTimeout(timer);
      var text = await res.text();
      var json = null;
      try { json = JSON.parse(text); } catch (e) { json = null; }
      return { res: res, text: text, json: json };
    } catch (e) {
      clearTimeout(timer);
      throw e;
    }
  }

  /**
   * 실행. mode: 'test'(읽기 확인) | 'send'(쓰기)
   * 반환: {kind, ok, sent, status, ms, request, message, response}
   */
  async function execute(inst, vars, opts) {
    opts = opts || {};
    var req = buildRequest(inst, vars);
    var g = guard(inst, req);
    if (g.blocked) {
      return { kind: 'blocked-policy', ok: false, sent: false, request: { method: req.method, url: req.url, headers: maskHeaders(req.headers), body: req.body }, message: g.reason };
    }
    if (g.needsApproval && !opts.approved) {
      return { kind: 'needs-approval', ok: false, sent: false, request: { method: req.method, url: req.url, headers: maskHeaders(req.headers), body: req.body }, missing: req.missing, message: '이 요청은 외부로 나갑니다. 승인 카드에서 허락해야 전송됩니다.' };
    }
    if (!/^https?:\/\//i.test(req.url)) {
      return { kind: 'config', ok: false, sent: false, request: { method: req.method, url: req.url, headers: maskHeaders(req.headers), body: req.body }, message: '주소가 비어 있거나 http(s)가 아닙니다. 연결 설정에서 주소를 넣어 주세요.' };
    }

    var started = Date.now();
    var attempts = 0, lastErr = null, result = null;
    while (attempts < 3) {
      attempts += 1;
      try {
        result = await fetchJson(req.url, {
          method: req.method,
          headers: req.headers,
          body: req.method === 'GET' ? undefined : (req.body || undefined)
        }, opts.timeout || 12000);
        if (result.res.status >= 500 && attempts < 3) { await sleep(400 * attempts); continue; }
        break;
      } catch (e) {
        lastErr = e;
        if (attempts < 3) { await sleep(400 * attempts); continue; }
      }
    }

    if (!result) {
      var timedOut = lastErr && (lastErr.name === 'AbortError' || lastErr.name === 'TimeoutError');
      return {
        kind: timedOut ? 'timeout' : 'cors',
        ok: false, sent: false, status: null, ms: Date.now() - started, attempts: attempts,
        request: { method: req.method, url: req.url, headers: maskHeaders(req.headers), body: req.body },
        message: timedOut
          ? '12초 안에 응답이 없습니다. 주소가 맞는지, 서버가 살아 있는지 확인해 주세요.'
          : '브라우저가 이 주소로의 요청을 막았습니다(대부분 CORS). 전송되지 않았습니다. 프록시 주소를 넣거나 다른 연결 방법을 쓰세요.'
      };
    }

    var ok = result.res.ok;
    var providerFail = result.json && result.json.ok === false;
    return {
      kind: ok && !providerFail ? 'ok' : (ok ? 'api-error' : 'http'),
      ok: ok && !providerFail,
      sent: true, status: result.res.status, statusText: result.res.statusText,
      ms: Date.now() - started, attempts: attempts,
      request: { method: req.method, url: req.url, headers: maskHeaders(req.headers), body: req.body },
      response: { text: C.truncate(result.text || '', 1200), json: result.json },
      message: ok && !providerFail
        ? 'HTTP ' + result.res.status + ' · ' + (Date.now() - started) + 'ms' + (attempts > 1 ? ' · ' + attempts + '회 시도' : '')
        : 'HTTP ' + result.res.status + ' — ' + C.truncate(providerFail ? (result.json.error || 'API 거부') : (result.text || result.res.statusText), 200)
    };
  }

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function buildRawEmail(mail) {
    function b64(s) { try { return global.btoa(unescape(encodeURIComponent(s))); } catch (e) { return ''; } }
    var raw = [
      'To: ' + (mail.to || ''),
      'Subject: =?UTF-8?B?' + b64(mail.subject || '') + '?=',
      'MIME-Version: 1.0',
      'Content-Type: text/plain; charset=UTF-8',
      'Content-Transfer-Encoding: base64',
      '',
      b64(mail.body || '')
    ].join('\r\n');
    return b64(raw).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }

  ATC.connectors = {
    CATALOG: CATALOG,
    MASK: MASK,
    byId: byId,
    instance: instance,
    buildRequest: buildRequest,
    maskHeaders: maskHeaders,
    guard: guard,
    execute: execute,
    buildRawEmail: buildRawEmail
  };
})(window);
