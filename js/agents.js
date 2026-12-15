/* ==========================================================================
   AI TEAM COMMAND · agents.js
   12 AI 에이전트 분석 엔진
   Module 1 부서 팀장 4 · Module 2 교차검증 3(+총괄) · Module 3 결정·실행 4
   · 모든 문장의 숫자는 metrics 에서 계산된 값. 계산 불가면 '미확인'으로 남긴다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var D = ATC.dataset;

  function n(v) { return v === null || v === undefined || isNaN(Number(v)) ? '—' : C.fmtNum(v); }
  function money(v) { return n(Math.round(v)) + '원'; }
  function short(v) {
    var a = Math.abs(Number(v) || 0);
    if (a >= 100000000) return (v / 100000000).toFixed(1).replace(/\.0$/, '') + '억원';
    if (a >= 10000) return C.fmtNum(Math.round(v / 10000)) + '만원';
    return n(Math.round(v)) + '원';
  }
  function pct(v, d) { return v === null || v === undefined || isNaN(v) ? '—' : (v * 100).toFixed(d === undefined ? 1 : d) + '%'; }
  function safeDiv(a, b) { return b ? a / b : null; }
  function delta(cur, prev) {
    if (cur === null || cur === undefined || prev === null || prev === undefined || !prev) return null;
    return (cur - prev) / Math.abs(prev);
  }
  function deltaLabel(v) {
    if (v === null) return '전일 비교 없음';
    var s = (v > 0 ? '+' : '') + (v * 100).toFixed(1) + '%';
    return '전일 ' + s;
  }

  var WEEKDAY = ['일', '월', '화', '수', '목', '금', '토'];
  function dateLabel(iso) {
    if (!iso) return '';
    var p = String(iso).split('-');
    if (p.length < 3) return iso;
    var d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
    return Number(p[1]) + '/' + Number(p[2]) + '(' + WEEKDAY[d.getDay()] + ')';
  }

  /* -------------------------------------------------------------- 편제 */
  var ROSTER = [
    { id: 'jev', code: 'JEV', name: 'Jev', role: '총괄 교차검증', module: 2, lead: true,
      desc: '부서 보고를 서로 맞대어 수치가 어긋난 곳을 찾고, 전사 판정을 내립니다.' },
    { id: 'marketing', code: 'MAR-1', name: '마케팅 팀장', role: '부서 팀장', module: 1, dept: 'marketing',
      desc: '채널별 리드·MQL·SQL과 광고비를 집계해 오늘의 마케팅 보고를 씁니다.' },
    { id: 'sales', code: 'SAL-1', name: '영업 팀장', role: '부서 팀장', module: 1, dept: 'sales',
      desc: '통화·미팅·제안·계약을 담당자별로 집계하고 파이프라인 정체를 표시합니다.' },
    { id: 'support', code: 'CS-1', name: '고객지원 팀장', role: '부서 팀장', module: 1, dept: 'support',
      desc: '유입·해결·첫 응답·만족도를 채널별로 집계하고 적체를 보고합니다.' },
    { id: 'finance', code: 'FIN-1', name: '재무·운영 팀장', role: '부서 팀장', module: 1, dept: 'finance',
      desc: '청구·수금·미수금과 운영 처리량·지연을 함께 봅니다.' },
    { id: 'funnel', code: 'AUD-1', name: '퍼널 감사관', role: '교차검증', module: 2, audit: 'funnel',
      desc: '마케팅 리드와 영업 접촉 사이에서 사라진 건수를 계산합니다.' },
    { id: 'billing', code: 'AUD-2', name: '청구 감사관', role: '교차검증', module: 2, audit: 'billing',
      desc: '계약 완료와 청구 발행 사이의 누락 금액을 계산합니다.' },
    { id: 'bottleneck', code: 'AUD-3', name: '병목 감사관', role: '교차검증', module: 2, audit: 'bottleneck',
      desc: '고객지원 적체와 운영 지연이 같은 원인인지 맞춰 봅니다.' },
    { id: 'docs', code: 'EXE-1', name: '문서 에이전트', role: '실행', module: 3, exec: 'docs',
      desc: '승인된 결정을 Word·Excel·PowerPoint 산출물로 만듭니다.' },
    { id: 'mail', code: 'EXE-2', name: '메일 에이전트', role: '실행', module: 3, exec: 'mail',
      desc: '결론 우선 한국어 업무 메일 초안을 쓰고, 승인 뒤 발송합니다.' },
    { id: 'crm', code: 'EXE-3', name: 'CRM·태스크보드', role: '실행', module: 3, exec: 'crm',
      desc: '담당자·마감일이 붙은 태스크를 만들고 CRM에 기록합니다.' },
    { id: 'chat', code: 'EXE-4', name: '팀 채팅·API', role: '실행', module: 3, exec: 'chat',
      desc: 'Slack·Teams 알림과 REST/Webhook 호출을 실행합니다.' }
  ];

  function roster() { return ROSTER.map(function (a) { return Object.assign({}, a); }); }

  /* ------------------------------------------------------- 부서별 보고서 */
  function buildDeptReports(m, profile) {
    var out = {};
    var mk = m.marketing.fields, sv = m.sales.fields, sp = m.support.fields, fi = m.finance.fields, op = m.ops.fields;
    var mkP = m.marketing.prev, svP = m.sales.prev, spP = m.support.prev, fiP = m.finance.prev, opP = m.ops.prev;

    var has = function (dept, key) { return !!(m[dept] && m[dept].coverage[key]); };

    /* ---- 마케팅 ---- */
    (function () {
      var kpis = [];
      if (has('marketing', 'leads')) kpis.push({ key: 'leads', label: '리드', value: n(mk.leads) + '건', delta: delta(mk.leads, mkP.leads), note: '채널 ' + ((m.marketing.dims.channel || []).length || 0) + '곳 합계' });
      if (has('marketing', 'mql')) kpis.push({ key: 'mql', label: 'MQL', value: n(mk.mql) + '건', delta: delta(mk.mql, mkP.mql), note: '리드의 ' + pct(safeDiv(mk.mql, mk.leads)) });
      if (has('marketing', 'sql')) kpis.push({ key: 'sql', label: 'SQL', value: n(mk.sql) + '건', delta: delta(mk.sql, mkP.sql), note: 'MQL→SQL ' + pct(safeDiv(mk.sql, mk.mql)) });
      if (has('marketing', 'spend')) kpis.push({ key: 'spend', label: '광고비', value: short(mk.spend), delta: delta(mk.spend, mkP.spend), note: '리드당 ' + (safeDiv(mk.spend, mk.leads) ? money(safeDiv(mk.spend, mk.leads)) : '—') });

      var done = [], stuck = [], next = [];
      if (has('marketing', 'leads')) done.push('채널 ' + (m.marketing.dims.channel || []).length + '곳에서 리드 ' + n(mk.leads) + '건 유입');
      if (has('marketing', 'mql')) done.push('MQL ' + n(mk.mql) + '건 확보 (리드의 ' + pct(safeDiv(mk.mql, mk.leads)) + ')');
      if (has('marketing', 'sql')) done.push('영업 이관 SQL ' + n(mk.sql) + '건');
      if (has('marketing', 'spend')) done.push('광고비 ' + short(mk.spend) + ' 집행');

      if (has('marketing', 'leads') && has('sales', 'calls')) {
        var gap = mk.leads - sv.calls;
        if (gap > 0) stuck.push('리드 ' + n(mk.leads) + '건 대비 영업 통화 ' + n(sv.calls) + '건 — ' + n(gap) + '건이 아직 접촉되지 않았습니다 (' + pct(safeDiv(gap, mk.leads)) + ')');
      }
      if (has('marketing', 'mql') && has('sales', 'meetings')) {
        var mg = mk.sql - sv.meetings;
        if (mg > 0) stuck.push('영업적격(SQL) ' + n(mk.sql) + '건 중 미팅 성사 ' + n(sv.meetings) + '건 — ' + n(mg) + '건 미진행');
      }
      var chans = (m.marketing.dims.channel || []).slice().sort(function (a, b) { return (b.leads || 0) - (a.leads || 0); });
      if (chans.length) next.push('리드 최다 채널 「' + chans[0].name + '」(' + n(chans[0].leads) + '건) 후속 접촉 우선 배분');
      if (has('marketing', 'spend') && has('marketing', 'leads') && safeDiv(mk.spend, mk.leads)) {
        var worst = null;
        (m.marketing.dims.channel || []).forEach(function (c) {
          if (!c.leads || !c.spend) return;
          var cpl = c.spend / c.leads;
          if (!worst || cpl > worst.cpl) worst = { name: c.name, cpl: cpl };
        });
        if (worst) next.push('리드당 비용 최고 채널 「' + worst.name + '」(' + money(worst.cpl) + ') 예산 재점검');
      }
      out.marketing = {
        dept: 'marketing', title: '마케팅 데일리', subtitle: dateLabel(m.marketing.latestDate) + ' · 채널 ' + ((m.marketing.dims.channel || []).length || 0) + '곳',
        headline: has('marketing', 'leads') ? '리드 ' + n(mk.leads) + '건 유입, MQL ' + pct(safeDiv(mk.mql, mk.leads)) + ' 전환' : '마케팅 데이터가 충분하지 않습니다',
        kpis: kpis, done: done, stuck: stuck, next: next,
        dims: (m.marketing.dims.channel || []).map(function (c) { return { name: c.name, leads: c.leads || 0, mql: c.mql || 0, sql: c.sql || 0, spend: c.spend || 0 }; }),
        dimLabel: '채널', measured: m.marketing.coverage, missing: m.meta.coverage.marketing.missing
      };
    })();

    /* ---- 영업 ---- */
    (function () {
      var kpis = [];
      if (has('sales', 'calls')) kpis.push({ key: 'calls', label: '통화', value: n(sv.calls) + '건', delta: delta(sv.calls, svP.calls), note: '담당 ' + ((m.sales.dims.rep || []).length || 0) + '명' });
      if (has('sales', 'meetings')) kpis.push({ key: 'meetings', label: '미팅', value: n(sv.meetings) + '건', delta: delta(sv.meetings, svP.meetings), note: '통화→미팅 ' + pct(safeDiv(sv.meetings, sv.calls)) });
      if (has('sales', 'proposals')) kpis.push({ key: 'proposals', label: '제안서', value: n(sv.proposals) + '건', delta: delta(sv.proposals, svP.proposals), note: '미팅→제안 ' + pct(safeDiv(sv.proposals, sv.meetings)) });
      if (has('sales', 'won')) kpis.push({ key: 'won', label: '계약', value: n(sv.won) + '건', delta: delta(sv.won, svP.won), note: has('sales', 'wonAmount') ? short(sv.wonAmount) + ' 체결' : '금액 미확인' });
      if (has('sales', 'wonAmount') && has('sales', 'won')) kpis.push({ key: 'avgDeal', label: '평균 계약단가', value: short(safeDiv(sv.wonAmount, sv.won)), delta: delta(safeDiv(sv.wonAmount, sv.won), safeDiv(svP.wonAmount, svP.won)), note: '계약금액 ÷ 계약건수' });

      var done = [], stuck = [], next = [];
      if (has('sales', 'won')) done.push('계약 ' + n(sv.won) + '건' + (has('sales', 'wonAmount') ? ' · ' + money(sv.wonAmount) : ''));
      if (has('sales', 'calls')) done.push('통화 ' + n(sv.calls) + '건, 미팅 ' + n(sv.meetings) + '건, 제안 ' + n(sv.proposals) + '건');
      if (has('sales', 'proposals') && has('sales', 'won')) done.push('제안→계약 성사율 ' + pct(safeDiv(sv.won, sv.proposals)));
      if (has('sales', 'meetings') && has('sales', 'proposals')) {
        var miss = sv.meetings - sv.proposals;
        if (miss > 0) stuck.push('미팅 ' + n(sv.meetings) + '건 중 제안서 ' + n(sv.proposals) + '건 — ' + n(miss) + '건 제안 미작성');
      }
      if (has('sales', 'won') && has('finance', 'invoices')) {
        var unb = sv.won - fi.invoices;
        if (unb > 0) stuck.push('계약 ' + n(sv.won) + '건 대비 청구 ' + n(fi.invoices) + '건 — ' + n(unb) + '건 청구 누락(재무 확인 필요)');
      }
      var reps = (m.sales.dims.rep || []).slice().sort(function (a, b) { return (b.won || 0) - (a.won || 0); });
      if (reps.length) next.push('계약 1위 ' + reps[0].name + '(' + n(reps[0].won) + '건) — 우수 통화 스크립트 공유');
      if (has('sales', 'calls') && has('marketing', 'leads')) {
        next.push('미접촉 리드 ' + n(Math.max(0, mk.leads - sv.calls)) + '건 배분 후 48시간 내 1차 연락');
      }
      out.sales = {
        dept: 'sales', title: '영업 데일리', subtitle: dateLabel(m.sales.latestDate) + ' · 담당 ' + ((m.sales.dims.rep || []).length || 0) + '명',
        headline: has('sales', 'won') ? '계약 ' + n(sv.won) + '건' + (has('sales', 'wonAmount') ? ' · ' + short(sv.wonAmount) : '') + ', 제안→계약 ' + pct(safeDiv(sv.won, sv.proposals)) : '영업 데이터가 충분하지 않습니다',
        kpis: kpis, done: done, stuck: stuck, next: next,
        dims: (m.sales.dims.rep || []).map(function (r) { return { name: r.name, calls: r.calls || 0, meetings: r.meetings || 0, proposals: r.proposals || 0, won: r.won || 0, wonAmount: r.wonAmount || 0 }; }),
        dimLabel: '담당', measured: m.sales.coverage, missing: m.meta.coverage.sales.missing
      };
    })();

    /* ---- 고객지원 ---- */
    (function () {
      var kpis = [];
      if (has('support', 'ticketsIn')) kpis.push({ key: 'ticketsIn', label: '유입 문의', value: n(sp.ticketsIn) + '건', delta: delta(sp.ticketsIn, spP.ticketsIn), note: '채널 ' + ((m.support.dims.channel || []).length || 0) + '곳' });
      if (has('support', 'resolved')) kpis.push({ key: 'resolved', label: '해결', value: n(sp.resolved) + '건', delta: delta(sp.resolved, spP.resolved), note: '해결률 ' + pct(safeDiv(sp.resolved, sp.ticketsIn)) });
      if (has('support', 'ticketsIn') && has('support', 'resolved')) kpis.push({ key: 'backlog', label: '미해결', value: n(sp.ticketsIn - sp.resolved) + '건', delta: null, note: '유입 − 해결' });
      if (has('support', 'firstResponse')) kpis.push({ key: 'frt', label: '첫 응답', value: Math.round(sp.firstResponse) + '분', delta: null, note: '목표 ' + (profile.slaMinutes || 30) + '분' });
      if (has('support', 'csat')) kpis.push({ key: 'csat', label: 'CSAT', value: (sp.csat !== null ? sp.csat.toFixed(2) : '—'), delta: null, note: '5점 만점 가중평균' });

      var done = [], stuck = [], next = [];
      if (has('support', 'resolved')) done.push('문의 ' + n(sp.resolved) + '건 해결 (유입 ' + n(sp.ticketsIn) + '건)');
      if (has('support', 'firstResponse')) done.push('첫 응답 평균 ' + Math.round(sp.firstResponse) + '분');
      if (has('support', 'csat')) done.push('만족도 ' + sp.csat.toFixed(2) + '점');
      if (has('support', 'ticketsIn') && has('support', 'resolved')) {
        var back = sp.ticketsIn - sp.resolved;
        if (back > 0) stuck.push('미해결 ' + n(back) + '건 적체 — 유입의 ' + pct(safeDiv(back, sp.ticketsIn)));
      }
      if (has('support', 'firstResponse') && sp.firstResponse > (profile.slaMinutes || 30)) {
        stuck.push('첫 응답 ' + Math.round(sp.firstResponse) + '분으로 목표 ' + (profile.slaMinutes || 30) + '분 초과 (' + Math.round(sp.firstResponse - (profile.slaMinutes || 30)) + '분)');
      }
      var slow = (m.support.dims.channel || []).filter(function (c) { return (c.firstResponse || 0) > (profile.slaMinutes || 30); });
      if (slow.length) stuck.push('SLA 초과 채널: ' + slow.map(function (c) { return c.name + ' ' + Math.round(c.firstResponse) + '분'; }).join(' · '));
      if (has('ops', 'blocked') && op.blocked > 0) stuck.push('운영 지연 ' + n(op.blocked) + '건이 CS 적체와 겹칩니다');
      next.push('SLA 초과 채널 응대 인력 재배치');
      next.push('반복 문의 상위 유형 FAQ·셀프서비스 후보 정리');
      (m.support.dims.channel || []).slice().sort(function (a, b) { return (b.ticketsIn || 0) - (a.ticketsIn || 0); }).slice(0, 2).forEach(function (c) {
        next.push('「' + c.name + '」 문의 ' + n(c.ticketsIn) + '건 · 첫 응답 ' + Math.round(c.firstResponse || 0) + '분');
      });

      out.support = {
        dept: 'support', title: '고객지원 데일리', subtitle: dateLabel(m.support.latestDate) + ' · 채널 ' + ((m.support.dims.channel || []).length || 0) + '곳',
        headline: has('support', 'ticketsIn') ? '문의 ' + n(sp.ticketsIn) + '건 중 ' + n(sp.resolved) + '건 해결 — ' + n(Math.max(0, sp.ticketsIn - sp.resolved)) + '건 적체' : '고객지원 데이터가 충분하지 않습니다',
        kpis: kpis, done: done, stuck: stuck, next: next,
        dims: (m.support.dims.channel || []).map(function (c) { return { name: c.name, ticketsIn: c.ticketsIn || 0, resolved: c.resolved || 0, firstResponse: c.firstResponse || 0, csat: c.csat || 0 }; }),
        dimLabel: '채널', measured: m.support.coverage, missing: m.meta.coverage.support.missing
      };
    })();

    /* ---- 재무·운영 ---- */
    (function () {
      var kpis = [];
      if (has('finance', 'invoices')) kpis.push({ key: 'invoices', label: '청구 발행', value: n(fi.invoices) + '건', delta: delta(fi.invoices, fiP.invoices), note: has('finance', 'invoicedAmount') ? short(fi.invoicedAmount) + ' 발행' : '' });
      if (has('finance', 'collected')) kpis.push({ key: 'collected', label: '수금', value: n(fi.collected) + '건', delta: delta(fi.collected, fiP.collected), note: has('finance', 'collectedAmount') ? short(fi.collectedAmount) + ' 입금' : '' });
      if (has('finance', 'overdue')) kpis.push({ key: 'overdue', label: '미수금', value: short(fi.overdue), delta: delta(fi.overdue, fiP.overdue), note: '누적 잔액' });
      if (has('ops', 'tasksDone')) kpis.push({ key: 'tasksDone', label: '완료 업무', value: n(op.tasksDone) + '건', delta: delta(op.tasksDone, opP.tasksDone), note: '운영 팀 합계' });
      if (has('ops', 'blocked')) kpis.push({ key: 'blocked', label: '지연 업무', value: n(op.blocked) + '건', delta: delta(op.blocked, opP.blocked), note: has('ops', 'cycle') ? '평균 처리 ' + Math.round(op.cycle) + '시간' : '' });

      var done = [], stuck = [], next = [];
      if (has('finance', 'invoices')) done.push('청구 ' + n(fi.invoices) + '건 발행' + (has('finance', 'invoicedAmount') ? ' (' + money(fi.invoicedAmount) + ')' : ''));
      if (has('finance', 'collected')) done.push('수금 ' + n(fi.collected) + '건' + (has('finance', 'collectedAmount') ? ' ' + money(fi.collectedAmount) : ''));
      if (has('ops', 'tasksDone')) done.push('운영 업무 ' + n(op.tasksDone) + '건 완료');
      if (has('finance', 'overdue')) stuck.push('미수금 잔액 ' + money(fi.overdue));
      if (has('ops', 'blocked') && op.blocked > 0) stuck.push('지연 업무 ' + n(op.blocked) + '건' + (has('ops', 'cycle') ? ' · 평균 처리 ' + Math.round(op.cycle) + '시간' : ''));
      if (has('sales', 'won') && has('finance', 'invoices') && sv.won > fi.invoices) {
        stuck.push('계약 ' + n(sv.won) + '건 대비 청구 ' + n(fi.invoices) + '건 — ' + n(sv.won - fi.invoices) + '건 미청구');
      }
      next.push('미청구 계약 즉시 청구 발행');
      next.push('지연 업무 원인별 담당 지정');
      next.push('미수금 연체 구간별 독촉 일정');

      out.finance = {
        dept: 'finance', title: '재무·운영 데일리', subtitle: dateLabel(m.finance.latestDate || m.ops.latestDate) + ' · 청구·수금·운영',
        headline: has('finance', 'invoices') ? '청구 ' + n(fi.invoices) + '건 ' + short(fi.invoicedAmount || 0) + ', 미수금 ' + short(fi.overdue || 0) : '재무 데이터가 충분하지 않습니다',
        kpis: kpis, done: done, stuck: stuck, next: next,
        dims: (m.ops.dims.team || []).map(function (t) { return { name: t.name, tasksDone: t.tasksDone || 0, blocked: t.blocked || 0, cycle: t.cycle || 0 }; }),
        dimLabel: '운영 팀', measured: Object.assign({}, m.finance.coverage, m.ops.coverage), missing: m.meta.coverage.finance.missing.concat(m.meta.coverage.ops.missing),
        ops: { tasksDone: op.tasksDone, blocked: op.blocked, cycle: op.cycle }
      };
    })();

    return out;
  }

  /* ------------------------------------------------------ 교차검증 갭 계산 */
  function buildGaps(m, profile) {
    var gaps = [];
    var mk = m.marketing.fields, sv = m.sales.fields, sp = m.support.fields, fi = m.finance.fields, op = m.ops.fields;
    var cov = m.meta.coverage;

    var conv = (m.marketing.coverage.leads && m.sales.coverage.won) ? safeDiv(sv.won, mk.leads) : null;
    var avgDeal = (m.sales.coverage.won && m.sales.coverage.wonAmount) ? safeDiv(sv.wonAmount, sv.won) : null;

    /* 1) 퍼널 갭 */
    if (m.marketing.coverage.leads && m.sales.coverage.calls) {
      var gap = mk.leads - sv.calls;
      if (gap > 0) {
        var g = {
          id: 'funnel', agent: 'funnel', auditor: '퍼널 감사관', code: 'AUD-1',
          title: '마케팅 리드 ' + n(mk.leads) + '건 중 ' + n(gap) + '건이 영업 접촉 전에 멈췄습니다',
          short: '리드 ' + n(mk.leads) + ' vs 통화 ' + n(sv.calls) + ' → ' + n(gap) + '건 미접촉',
          a: { label: '마케팅 리드', value: mk.leads, unit: '건', src: '마케팅 · 채널 ' + ((m.marketing.dims.channel || []).length || 0) + '곳' },
          b: { label: '영업 통화', value: sv.calls, unit: '건', src: '영업 · 담당 ' + ((m.sales.dims.rep || []).length || 0) + '명' },
          gap: gap, gapUnit: '건', gapLabel: '미접촉 추정', gapPct: safeDiv(gap, mk.leads),
          evidence: [
            { text: '리드 ' + n(mk.leads) + '건 − 통화 ' + n(sv.calls) + '건 = ' + n(gap) + '건', calc: '리드 − 통화' },
            { text: 'MQL ' + n(mk.mql) + '건(리드의 ' + pct(safeDiv(mk.mql, mk.leads)) + ') 중 SQL ' + n(mk.sql) + '건 이관', calc: 'SQL ÷ MQL = ' + pct(safeDiv(mk.sql, mk.mql)) }
          ]
        };
        if (conv && avgDeal) {
          var amount = gap * conv * avgDeal;
          g.money = {
            amount: amount,
            label: '파이프라인 기대매출',
            calc: n(gap) + '건 × 전환율 ' + pct(conv, 2) + ' × 평균단가 ' + short(avgDeal),
            basis: '오늘 실측 계약 ' + n(sv.won) + '건 ÷ 리드 ' + n(mk.leads) + '건, 계약금액 ' + short(sv.wonAmount) + ' ÷ ' + n(sv.won) + '건',
            kind: 'estimate'
          };
        }
        gaps.push(g);
      }
    }

    /* 2) 청구 갭 */
    if (m.sales.coverage.won && m.finance.coverage.invoices) {
      var invGap = sv.won - fi.invoices;
      if (invGap > 0) {
        var amtGap = (m.sales.coverage.wonAmount && m.finance.coverage.invoicedAmount) ? sv.wonAmount - fi.invoicedAmount : null;
        gaps.push({
          id: 'billing', agent: 'billing', auditor: '청구 감사관', code: 'AUD-2',
          title: '계약 ' + n(sv.won) + '건 중 ' + n(invGap) + '건이 청구되지 않았습니다',
          short: '계약 ' + n(sv.won) + ' vs 청구 ' + n(fi.invoices) + ' → ' + n(invGap) + '건 미청구',
          a: { label: '계약 완료', value: sv.won, unit: '건', src: '영업 · 담당 ' + ((m.sales.dims.rep || []).length || 0) + '명' },
          b: { label: '청구 발행', value: fi.invoices, unit: '건', src: '재무 · 청구' },
          gap: invGap, gapUnit: '건', gapLabel: '미청구', gapPct: safeDiv(invGap, sv.won),
          evidence: [
            { text: '계약 ' + n(sv.won) + '건 − 청구 ' + n(fi.invoices) + '건 = ' + n(invGap) + '건', calc: '계약 − 청구' }
          ].concat(amtGap !== null ? [{ text: '계약금액 ' + money(sv.wonAmount) + ' − 청구금액 ' + money(fi.invoicedAmount) + ' = ' + money(amtGap), calc: '계약금액 − 청구금액' }] : []),
          money: amtGap !== null && amtGap > 0 ? {
            amount: amtGap, label: '즉시 회수 가능한 미청구 금액', calc: '계약금액 − 청구금액', basis: '영업·재무 실측', kind: 'measured'
          } : null
        });
      }
    }

    /* 3) CS·운영 병목 */
    if (m.support.coverage.ticketsIn && m.support.coverage.resolved) {
      var backlog = sp.ticketsIn - sp.resolved;
      if (backlog > 0) {
        var sla = profile.slaMinutes || 30;
        var overSla = m.support.coverage.firstResponse ? Math.round(sp.firstResponse - sla) : null;
        var blocked = m.ops.coverage.blocked ? op.blocked : null;
        gaps.push({
          id: 'bottleneck', agent: 'bottleneck', auditor: '병목 감사관', code: 'AUD-3',
          title: '문의 ' + n(sp.ticketsIn) + '건 중 ' + n(backlog) + '건이 해결되지 않고 쌓였습니다',
          short: '유입 ' + n(sp.ticketsIn) + ' vs 해결 ' + n(sp.resolved) + ' → ' + n(backlog) + '건 적체',
          a: { label: '유입 문의', value: sp.ticketsIn, unit: '건', src: '고객지원 · 채널 ' + ((m.support.dims.channel || []).length || 0) + '곳' },
          b: { label: '해결', value: sp.resolved, unit: '건', src: '고객지원 · 해결' },
          gap: backlog, gapUnit: '건', gapLabel: '미해결', gapPct: safeDiv(backlog, sp.ticketsIn),
          evidence: [
            { text: '유입 ' + n(sp.ticketsIn) + '건 − 해결 ' + n(sp.resolved) + '건 = ' + n(backlog) + '건', calc: '유입 − 해결' },
            m.support.coverage.firstResponse ? { text: '첫 응답 평균 ' + Math.round(sp.firstResponse) + '분 (목표 ' + sla + '분)' + (overSla > 0 ? ' — ' + overSla + '분 초과' : ''), calc: '가중평균' } : { text: '첫 응답 열 미확인', calc: '' },
            blocked !== null ? { text: '운영 지연 업무 ' + n(blocked) + '건이 동시에 보고됨', calc: '운영 · 지연업무' } : { text: '운영 지연 데이터 미확인', calc: '' }
          ],
          money: null
        });
      }
    }

    /* 4) 제안 미작성 (영업 내부 파이프라인) */
    if (m.sales.coverage.meetings && m.sales.coverage.proposals) {
      var propGap = sv.meetings - sv.proposals;
      if (propGap > 0) {
        gaps.push({
          id: 'proposal', agent: 'jev', auditor: 'Jev 직접 확인', code: 'JEV',
          title: '미팅 ' + n(sv.meetings) + '건 중 ' + n(propGap) + '건은 제안서가 없습니다',
          short: '미팅 ' + n(sv.meetings) + ' vs 제안 ' + n(sv.proposals) + ' → ' + n(propGap) + '건 미제안',
          a: { label: '미팅 성사', value: sv.meetings, unit: '건', src: '영업' },
          b: { label: '제안서 작성', value: sv.proposals, unit: '건', src: '영업' },
          gap: propGap, gapUnit: '건', gapLabel: '미제안', gapPct: safeDiv(propGap, sv.meetings),
          evidence: [{ text: '미팅 ' + n(sv.meetings) + '건 − 제안 ' + n(sv.proposals) + '건 = ' + n(propGap) + '건', calc: '미팅 − 제안' }],
          money: conv && avgDeal && m.sales.coverage.won && m.sales.coverage.proposals ? {
            amount: propGap * safeDiv(sv.won, sv.proposals) * avgDeal,
            label: '제안 전환 시 기대매출',
            calc: n(propGap) + '건 × 제안→계약 ' + pct(safeDiv(sv.won, sv.proposals), 2) + ' × 평균단가 ' + short(avgDeal),
            basis: '오늘 실측 성사율', kind: 'estimate'
          } : null
        });
      }
    }

    /* 5) 운영 지연 (CS와 별개로 남는 경우) */
    if (m.ops.coverage.blocked && op.blocked > 0) {
      var already = gaps.some(function (g) { return g.id === 'bottleneck'; });
      gaps.push({
        id: 'ops', agent: 'bottleneck', auditor: '병목 감사관', code: 'AUD-3',
        title: '지연 업무 ' + n(op.blocked) + '건' + (m.ops.coverage.cycle ? ' — 평균 처리 ' + Math.round(op.cycle) + '시간' : ''),
        short: '지연 ' + n(op.blocked) + '건' + (already ? ' · CS 적체와 동시 발생' : ''),
        a: { label: '완료 업무', value: op.tasksDone || 0, unit: '건', src: '운영 · 팀 ' + ((m.ops.dims.team || []).length || 0) + '곳' },
        b: { label: '지연 업무', value: op.blocked, unit: '건', src: '운영 · 지연' },
        gap: op.blocked, gapUnit: '건', gapLabel: '지연', gapPct: safeDiv(op.blocked, (op.tasksDone || 0) + op.blocked),
        evidence: [
          { text: '완료 ' + n(op.tasksDone) + '건 중 지연 ' + n(op.blocked) + '건 (' + pct(safeDiv(op.blocked, (op.tasksDone || 0) + op.blocked)) + ')', calc: '지연 ÷ (완료+지연)' }
        ].concat(m.ops.coverage.cycle ? [{ text: '평균 처리 시간 ' + Math.round(op.cycle) + '시간', calc: '완료 업무 가중평균' }] : []),
        money: null
      });
    }

    gaps.forEach(function (g, i) {
      g.num = 'G' + (i + 1);
      g.severity = gapSeverity(g);
      g.severityLabel = g.severity === 'high' ? '높음' : g.severity === 'mid' ? '주의' : '낮음';
    });
    return gaps;
  }

  function gapSeverity(g) {
    var p = g.gapPct || 0;
    if (g.money && g.money.kind === 'measured' && g.money.amount > 10000000) return 'high';
    if (p >= 0.25) return 'high';
    if (p >= 0.1) return 'mid';
    return 'low';
  }

  /* ------------------------------------------------------ 2안 의사결정 카드 */
  function buildProposals(gaps, m, profile) {
    var proposals = [];
    var sv = m.sales.fields, mk = m.marketing.fields, sp = m.support.fields, op = m.ops.fields;
    var conv = (m.marketing.coverage.leads && m.sales.coverage.won) ? safeDiv(sv.won, mk.leads) : null;
    var avgDeal = (m.sales.coverage.won && m.sales.coverage.wonAmount) ? safeDiv(sv.wonAmount, sv.won) : null;
    var salesTeam = (m.sales.dims.rep || []).length || 2;
    var supportTeam = Math.max(2, (m.support.dims.channel || []).length);
    var today = m.meta.asOf;

    function due(days) {
      var d = new Date(today + 'T09:00:00');
      if (isNaN(d.getTime())) d = new Date();
      var added = 0;
      while (added < days) {
        d.setDate(d.getDate() + 1);
        if (d.getDay() !== 0 && d.getDay() !== 6) added += 1;
      }
      return C.fmtDate(d);
    }

    gaps.forEach(function (g) {
      if (g.id === 'funnel' && conv && avgDeal) {
        var recover = Math.min(g.gap, Math.round(g.gap * 0.6));
        proposals.push({
          id: 'D1', gapId: g.id, title: '미접촉 리드 ' + n(g.gap) + '건, 이번 주에 연락할까요?',
          dept: 'sales', owner: '영업팀장', ownerName: profile.salesLead || '영업팀장',
          problem: '마케팅이 만든 리드 ' + n(g.a.value) + '건 중 영업이 통화한 건은 ' + n(g.b.value) + '건입니다. ' + n(g.gap) + '건(' + pct(g.gapPct) + ')은 한 번도 접촉되지 않았습니다.',
          loss: g.money ? { amount: g.money.amount, label: g.money.label, calc: g.money.calc } : null,
          options: [
            {
              id: 'A', name: '즉시 배분 · 48시간 내 1차 연락',
              summary: '미접촉 ' + n(g.gap) + '건 중 상위 60%(' + n(recover) + '건)를 영업 ' + salesTeam + '명에게 나눠 배분하고, 48시간 안에 1차 통화를 겁니다.',
              impact: { amount: Math.round(recover * conv * avgDeal), label: '회수 기대매출', calc: n(recover) + '건 × ' + pct(conv, 2) + ' × ' + short(avgDeal) },
              effort: '영업 ' + salesTeam + '명 · 1인당 약 3시간', when: 'D+2 (' + due(2) + ')', risk: '이번 주는 잡히지만 다음 주에 같은 누수가 반복될 수 있습니다.',
              steps: [
                { title: '미접촉 리드 ' + n(g.gap) + '건 리스트 확정 및 담당자 배분', owner: profile.salesLead || '영업팀장', dueDays: 1, priority: '높음' },
                { title: '1차 통화 결과 CRM 기록 (부재·거절·관심)', owner: '영업 담당 ' + salesTeam + '명', dueDays: 2, priority: '높음' },
                { title: '관심 리드 미팅 전환 및 제안서 발송', owner: profile.salesLead || '영업팀장', dueDays: 4, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '리드 스코어링 후 자동 라우팅',
              summary: 'MQL ' + n(mk.mql) + '건 기준으로 점수를 매겨 상위 40%만 영업에 넘기고, 나머지는 마케팅이 자동 너처링으로 돌립니다.',
              impact: { amount: Math.round(mk.mql * 0.4 * conv * avgDeal), label: '전환 기대매출', calc: n(Math.round(mk.mql * 0.4)) + '건 × ' + pct(conv, 2) + ' × ' + short(avgDeal) },
              effort: '마케팅 1명 · 영업 1명 · 규칙 설계 2일', when: 'D+7 (' + due(7) + ')', risk: '이번 주 손실은 그대로 남고, 규칙이 자리잡기까지 1~2주 걸립니다.',
              steps: [
                { title: '리드 점수 규칙 정의 (채널·직무·예산·반응)', owner: '마케팅 팀장', dueDays: 3, priority: '보통' },
                { title: 'CRM 자동 라우팅 규칙 등록 및 테스트', owner: 'CRM 담당', dueDays: 5, priority: '보통' },
                { title: '미접촉 리드 너처링 시퀀스 3단계 발송', owner: '마케팅 팀장', dueDays: 7, priority: '보통' }
              ]
            }
          ],
          recommend: g.severity === 'high' ? 'A' : 'B',
          reason: g.severity === 'high'
            ? '미접촉 비율이 ' + pct(g.gapPct) + '로 높고 회수 금액(' + short(Math.round(recover * conv * avgDeal)) + ')이 커서, 이번 주 안에 손으로라도 접촉하는 A안을 먼저 실행하고 B안을 다음 주에 붙이는 편이 낫습니다.'
            : '누수 규모가 크지 않아 매주 반복되지 않도록 구조를 고치는 B안이 비용 대비 낫습니다.'
        });
      }

      if (g.id === 'billing') {
        var amount = g.money ? g.money.amount : null;
        proposals.push({
          id: 'D2', gapId: g.id, title: '미청구 ' + n(g.gap) + '건' + (amount ? ' ' + short(amount) : '') + ', 오늘 발행할까요?',
          dept: 'finance', owner: '재무팀장', ownerName: profile.financeLead || '재무팀장',
          problem: '영업이 계약 ' + n(g.a.value) + '건을 마감했는데 재무 청구는 ' + n(g.b.value) + '건입니다. ' + n(g.gap) + '건' + (amount ? ' · ' + money(amount) : '') + '이 아직 청구서로 나가지 않았습니다.',
          loss: g.money ? { amount: g.money.amount, label: g.money.label, calc: g.money.calc } : null,
          options: [
            {
              id: 'A', name: '미청구 건 즉시 발행',
              summary: '청구 누락 ' + n(g.gap) + '건' + (amount ? ' ' + short(amount) : '') + '을 오늘 안에 발행하고, 입금 예정일을 영업에 회신합니다.',
              impact: amount ? { amount: amount, label: '즉시 회수 대상', calc: '계약금액 − 청구금액' } : null,
              effort: '재무 1명 · 2시간', when: 'D+1 (' + due(1) + ')', risk: '이번 건은 해결되지만 다음 계약에서 또 빠질 수 있습니다.',
              steps: [
                { title: '미청구 계약 ' + n(g.gap) + '건 원장 대사 및 청구서 발행', owner: profile.financeLead || '재무팀장', dueDays: 1, priority: '높음' },
                { title: '영업 담당자에게 입금 예정일 회신 요청', owner: profile.financeLead || '재무팀장', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '계약→청구 자동 트리거',
              summary: 'CRM에서 계약 완료 상태가 되면 청구 태스크가 자동 생성되도록 연결하고, 이번 ' + n(g.gap) + '건도 같은 흐름으로 처리합니다.',
              impact: amount ? { amount: amount, label: '회수 + 재발 방지', calc: '이번 건 즉시 + 이후 누락 0 목표' } : null,
              effort: 'CRM·재무 2명 · 5일', when: 'D+5 (' + due(5) + ')', risk: '설정 전까지 미청구가 더 쌓일 수 있습니다.',
              steps: [
                { title: '계약 완료 → 청구 태스크 자동 생성 규칙 등록', owner: 'CRM 담당', dueDays: 4, priority: '높음' },
                { title: '이번 미청구 ' + n(g.gap) + '건 자동 흐름으로 발행', owner: profile.financeLead || '재무팀장', dueDays: 5, priority: '높음' },
                { title: '주간 청구 누락 점검 리포트 정착', owner: '재무팀장', dueDays: 10, priority: '보통' }
              ]
            }
          ],
          recommend: 'A',
          reason: '미청구는 이미 발생한 현금이라 늦어질수록 회수 위험이 커집니다. A로 오늘 발행하고, B를 같은 주에 붙여 재발을 막는 순서가 맞습니다.'
        });
      }

      if (g.id === 'bottleneck') {
        proposals.push({
          id: 'D3', gapId: g.id, title: '적체 ' + n(g.gap) + '건, 인력을 옮길까요?',
          dept: 'support', owner: '고객지원팀장', ownerName: profile.supportLead || '고객지원팀장',
          problem: '문의 ' + n(g.a.value) + '건이 들어왔는데 ' + n(g.b.value) + '건만 해결됐습니다. ' + n(g.gap) + '건이 남았고' + (m.support.coverage.firstResponse ? ' 첫 응답은 평균 ' + Math.round(sp.firstResponse) + '분으로 목표 ' + (profile.slaMinutes || 30) + '분을 넘습니다.' : ' 응답 시간 데이터는 미확인입니다.'),
          loss: null,
          options: [
            {
              id: 'A', name: '적체 우선 처리 · 인력 재배치',
              summary: '미해결 ' + n(g.gap) + '건을 오래된 순으로 처리하고, 첫 응답이 느린 채널에 인력 1명을 옮깁니다.',
              impact: { amount: null, label: '적체 0건 · 첫 응답 ' + (profile.slaMinutes || 30) + '분 이내 목표', calc: '적체 ' + n(g.gap) + '건 소진' },
              effort: '고객지원 ' + supportTeam + '명 중 1명 재배치', when: 'D+2 (' + due(2) + ')', risk: '문의가 계속 늘면 다음 주에 다시 쌓입니다.',
              steps: [
                { title: '미해결 ' + n(g.gap) + '건 오래된 순 우선 처리', owner: profile.supportLead || '고객지원팀장', dueDays: 1, priority: '높음' },
                { title: 'SLA 초과 채널에 응대 인력 1명 재배치', owner: profile.supportLead || '고객지원팀장', dueDays: 2, priority: '높음' },
                { title: '지연 업무 ' + n(op.blocked || 0) + '건 원인 태그 정리', owner: '운영팀장', dueDays: 3, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '셀프서비스 · 자동 분류',
              summary: '반복 문의 상위 유형을 FAQ로 만들고, 문의를 자동 분류해 담당 큐로 보냅니다.',
              impact: { amount: null, label: '유입 20% 감소 목표', calc: '문의 ' + n(g.a.value) + '건 × 20% ≈ ' + n(Math.round(g.a.value * 0.2)) + '건 절감' },
              effort: '고객지원 1명 · 운영 1명 · 7일', when: 'D+7 (' + due(7) + ')', risk: '이번 주 적체는 그대로 남습니다.',
              steps: [
                { title: '반복 문의 상위 5유형 추출 및 FAQ 작성', owner: '고객지원팀장', dueDays: 4, priority: '보통' },
                { title: '문의 자동 분류 규칙 등록', owner: '운영팀장', dueDays: 6, priority: '보통' },
                { title: '셀프서비스 안내 문구 게시', owner: '마케팅 팀장', dueDays: 7, priority: '낮음' }
              ]
            }
          ],
          recommend: 'A',
          reason: '오늘 이미 ' + n(g.gap) + '건이 쌓여 고객이 기다리고 있습니다. A로 적체를 먼저 없애고 B를 이어서 붙이는 편이 안전합니다.'
        });
      }

      if (g.id === 'proposal') {
        proposals.push({
          id: 'D4', gapId: g.id, title: '제안서 없는 미팅 ' + n(g.gap) + '건, 이번 주에 정리할까요?',
          dept: 'sales', owner: '영업팀장', ownerName: profile.salesLead || '영업팀장',
          problem: '미팅 ' + n(g.a.value) + '건 중 제안서가 나간 건은 ' + n(g.b.value) + '건입니다. ' + n(g.gap) + '건은 미팅만 하고 다음 단계로 넘어가지 못했습니다.',
          loss: g.money ? { amount: g.money.amount, label: g.money.label, calc: g.money.calc } : null,
          options: [
            {
              id: 'A', name: '미제안 미팅 우선 정리',
              summary: '제안서가 없는 ' + n(g.gap) + '건을 이번 주 안에 작성·발송하고, 미팅 내용을 CRM에 남깁니다.',
              impact: g.money ? { amount: g.money.amount, label: '제안 전환 시 기대매출', calc: g.money.calc } : null,
              effort: '영업 ' + salesTeam + '명 · 1인당 1건', when: 'D+3 (' + due(3) + ')', risk: '제안 품질이 떨어지면 성사율이 낮아집니다.',
              steps: [
                { title: '미제안 미팅 ' + n(g.gap) + '건 담당별 배정', owner: profile.salesLead || '영업팀장', dueDays: 1, priority: '높음' },
                { title: '제안서 작성·발송 및 CRM 단계 갱신', owner: '영업 담당', dueDays: 3, priority: '높음' }
              ]
            },
            {
              id: 'B', name: '제안 템플릿 표준화',
              summary: '업종별 제안 템플릿 3종을 만들어 작성 시간을 줄이고, 미팅 후 48시간 내 발송 규칙을 정합니다.',
              impact: null,
              effort: '영업 1명 · 마케팅 1명 · 5일', when: 'D+5 (' + due(5) + ')', risk: '이번 주 미제안 건은 그대로 남습니다.',
              steps: [
                { title: '업종별 제안 템플릿 3종 작성', owner: '마케팅 팀장', dueDays: 4, priority: '보통' },
                { title: '미팅 후 48시간 내 제안 발송 규칙 공지', owner: profile.salesLead || '영업팀장', dueDays: 5, priority: '보통' }
              ]
            }
          ],
          recommend: 'A',
          reason: '이미 만난 고객이라 회수 가능성이 가장 높습니다. A로 이번 주에 정리하고 템플릿(B)은 다음 주에 붙이세요.'
        });
      }

      if (g.id === 'ops') {
        proposals.push({
          id: 'D' + (proposals.length + 1), gapId: g.id, title: '지연 업무 ' + n(g.gap) + '건, 원인부터 정리할까요?',
          dept: 'ops', owner: '운영팀장', ownerName: profile.opsLead || '운영팀장',
          problem: '완료 ' + n(g.a.value) + '건 중 ' + n(g.b.value) + '건이 지연 상태입니다' + (m.ops.coverage.cycle ? '. 평균 처리 시간은 ' + Math.round(op.cycle) + '시간입니다.' : '.'),
          loss: null,
          options: [
            {
              id: 'A', name: '지연 건 원인별 담당 지정',
              summary: '지연 ' + n(g.gap) + '건의 막힌 지점(승인·재고·정보)을 태그로 나누고 담당과 기한을 지정합니다.',
              impact: { amount: null, label: '지연 0건 목표', calc: '지연 ' + n(g.gap) + '건 해소' },
              effort: '운영 ' + ((m.ops.dims.team || []).length || 2) + '팀 · 1일', when: 'D+2 (' + due(2) + ')', risk: '근본 원인이 반복되면 다시 쌓입니다.',
              steps: [
                { title: '지연 ' + n(g.gap) + '건 원인 태그 및 담당 지정', owner: profile.opsLead || '운영팀장', dueDays: 1, priority: '높음' },
                { title: '데일리 15분 스탠드업으로 막힌 건 공유', owner: profile.opsLead || '운영팀장', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '부서 간 이관 자동화',
              summary: '고객지원 티켓 태그에 따라 운영 큐로 자동 이관되게 만들어 사람이 옮기지 않도록 합니다.',
              impact: { amount: null, label: '이관 지연 감소', calc: '수동 이관 제거' },
              effort: '운영·CS 2명 · 10일', when: 'D+10 (' + due(10) + ')', risk: '설정 전까지 지연이 계속될 수 있습니다.',
              steps: [
                { title: '티켓 태그 ↔ 운영 큐 매핑표 작성', owner: '운영팀장', dueDays: 5, priority: '보통' },
                { title: '자동 이관 규칙 등록 및 시범 운영', owner: '운영팀장', dueDays: 10, priority: '보통' }
              ]
            }
          ],
          recommend: 'A',
          reason: '지연은 원인을 알아야 줄일 수 있습니다. A로 이번 주에 막힌 지점을 드러내고, 반복되는 원인만 B로 자동화하세요.'
        });
      }
    });

    return proposals;
  }

  /* ------------------------------------------------------ 아침 1페이지 브리핑 */
  function buildBrief(m, deptReports, gaps, proposals) {
    var done = [], stuck = [], needsCall = [];
    ['marketing', 'sales', 'support', 'finance'].forEach(function (d) {
      var r = deptReports[d];
      if (!r) return;
      (r.done || []).slice(0, 2).forEach(function (t) { done.push({ text: t, dept: d }); });
      (r.stuck || []).slice(0, 2).forEach(function (t) { stuck.push({ text: t, dept: d, severity: 'mid' }); });
    });
    gaps.forEach(function (g) {
      if (g.severity === 'high') stuck.push({ text: g.short, dept: g.id, severity: 'high', gapId: g.id });
    });
    proposals.forEach(function (p) {
      needsCall.push({ text: p.title, proposalId: p.id, dept: p.dept, impact: p.loss ? short(p.loss.amount) : (p.options[0].impact && p.options[0].impact.amount ? short(p.options[0].impact.amount) : '') });
    });

    var mk = m.marketing.fields, sv = m.sales.fields, sp = m.support.fields, fi = m.finance.fields, op = m.ops.fields;
    var kpis = [
      { label: '리드', value: m.marketing.coverage.leads ? n(mk.leads) : '—', unit: '건', note: '마케팅' },
      { label: '계약', value: m.sales.coverage.won ? n(sv.won) : '—', unit: '건', note: m.sales.coverage.wonAmount ? short(sv.wonAmount) : '' },
      { label: '미청구', value: (m.sales.coverage.won && m.finance.coverage.invoices) ? n(Math.max(0, sv.won - fi.invoices)) : '—', unit: '건', note: '영업↔재무', tone: 'warn' },
      { label: '미해결 문의', value: (m.support.coverage.ticketsIn && m.support.coverage.resolved) ? n(Math.max(0, sp.ticketsIn - sp.resolved)) : '—', unit: '건', note: '고객지원', tone: 'warn' },
      { label: '지연 업무', value: m.ops.coverage.blocked ? n(op.blocked) : '—', unit: '건', note: '운영', tone: 'warn' }
    ];

    var high = gaps.filter(function (g) { return g.severity === 'high'; }).length;
    var verdict = gaps.length === 0 ? '정상' : high > 0 ? '주의' : '관찰';
    var verdictLine = gaps.length === 0
      ? '부서 간 수치가 맞습니다. 오늘 추가로 결정할 갭은 없습니다.'
      : '부서 간 어긋난 수치 ' + gaps.length + '건을 찾았고, 그중 ' + high + '건은 오늘 결정이 필요합니다.';

    return {
      date: m.meta.asOf,
      dateLabel: C.fmtKoreanDate(new Date(m.meta.asOf + 'T09:00:00')),
      done: done, stuck: stuck, needsCall: needsCall, kpis: kpis,
      verdict: verdict, verdictLine: verdictLine,
      counts: { done: done.length, stuck: stuck.length, call: needsCall.length }
    };
  }

  /* ------------------------------------------------------------ 메일 초안 */
  function mailDraft(state) {
    var m = state.metrics, brief = state.brief, profile = state.profile;
    if (!m || !brief) return null;
    var gaps = state.gaps || [];
    var decisions = state.proposals || [];
    var approved = decisions.filter(function (p) { return p.status === 'approved'; });
    var line = '';

    var subject = '[' + (profile.company || '전사') + '] ' + dateLabel(m.meta.asOf) + ' 운영 점검 — ';
    var top = gaps.filter(function (g) { return g.money && g.money.amount; }).sort(function (a, b) { return b.money.amount - a.money.amount; })[0];
    subject += top ? top.short : (gaps[0] ? gaps[0].short : '이상 없음');

    var body = [];
    body.push('안녕하세요. ' + (profile.company || '') + ' ' + (profile.department || '경영지원') + ' ' + (profile.author || '') + '입니다.');
    body.push('');
    body.push('「' + dateLabel(m.meta.asOf) + ' 전사 운영 점검」 결과를 정리해 공유드립니다.');
    body.push('');
    body.push('먼저 결론부터 말씀드리면, ' + brief.verdictLine);
    if (top && top.money) {
      body.push('가장 큰 금액은 ' + top.money.label + ' ' + money(top.money.amount) + '입니다 (' + top.money.calc + ').');
    }
    body.push('');
    body.push('■ 핵심 지표');
    brief.kpis.forEach(function (k) {
      if (k.value === '—') return;
      body.push('- ' + k.label + ': ' + k.value + k.unit + (k.note ? ' (' + k.note + ')' : ''));
    });
    body.push('');
    body.push('■ 확인 부탁드리는 사항');
    gaps.slice(0, 4).forEach(function (g, i) {
      body.push((i + 1) + '. ' + g.title);
      body.push('   - 근거: ' + g.evidence[0].text);
      if (g.money) body.push('   - 금액: ' + g.money.label + ' ' + money(g.money.amount) + ' (' + g.money.calc + ')');
    });
    if (!gaps.length) body.push('1. 부서 간 수치 불일치는 발견되지 않았습니다.');
    body.push('');
    body.push('■ 회신 기한');
    var dueDate = replyDeadline(m.meta.asOf, 3);
    body.push(dueDate + '까지 회신 주시면 담당자 배정과 마감일을 확정해 실행하겠습니다.');
    if (approved.length) {
      body.push('');
      body.push('■ 이미 승인된 실행 (' + approved.length + '건)');
      approved.forEach(function (p) {
        var opt = p.options.filter(function (o) { return o.id === p.selected; })[0];
        body.push('- ' + p.title + ' → ' + (opt ? opt.name : '') + ' / 담당 ' + p.ownerName);
      });
    }
    body.push('');
    body.push('감사합니다.');
    body.push('');
    body.push((profile.author || '') + ' 드림');
    if (profile.signature) body.push(profile.signature);

    return {
      to: profile.mailTo || '',
      cc: profile.mailCc || '',
      subject: subject,
      body: body.join('\n'),
      replyDue: dueDate,
      tone: profile.tone || '정중'
    };
  }

  function replyDeadline(asOf, days) {
    var d = new Date((asOf || C.fmtDate(new Date())) + 'T09:00:00');
    if (isNaN(d.getTime())) d = new Date();
    var added = 0;
    while (added < days) {
      d.setDate(d.getDate() + 1);
      if (d.getDay() !== 0 && d.getDay() !== 6) added += 1;
    }
    return C.fmtKoreanDate(d);
  }

  /* ----------------------------------------------------------- 전체 실행 */
  /** 어떤 분석으로 갈지 — 4개 부서 데이터면 부서 점검, 아니면 범용 분석, 표가 없으면 문서 분석 */
  function activeMode(metrics, tables, docs) {
    var hit = false;
    (D.DEPTS || []).forEach(function (d) {
      var cov = (metrics[d] && metrics[d].coverage) || {};
      Object.keys(cov).forEach(function (k) { if (cov[k]) hit = true; });
    });
    if (hit) return 'dept';
    if (tables && tables.length) return 'generic';
    if (docs && docs.length) return 'doc';
    return 'empty';
  }

  function genericBrief(a, proposals) {
    var stuck = a.insights.filter(function (x) { return x.severity !== 'low'; }).slice(0, 4);
    var high = a.insights.filter(function (x) { return x.severity === 'high'; }).length;
    return {
      title: a.title,
      date: a.asOf || '',
      done: a.done.map(function (t) { return { text: t, dept: 'data' }; }),
      stuck: stuck.map(function (x) { return { text: x.title, dept: 'insight', severity: x.severity }; }),
      needsCall: proposals.map(function (p) { return { text: p.title, proposalId: p.id, dept: 'general', impact: '' }; }),
      kpis: a.kpis,
      verdict: high > 0 ? '주의' : (stuck.length ? '관찰' : '정상'),
      verdictLine: '표 ' + C.fmtNum(a.rows) + '행 · ' + a.cols + '열을 열 이름 그대로 분석했습니다. ' +
        (a.insights.length
          ? ('확인이 필요한 점 ' + a.insights.length + '가지를 찾았습니다' + (high ? ', 그중 ' + high + '가지는 오늘 결정이 필요합니다.' : '.'))
          : '눈에 띄는 이상치는 없습니다.'),
      counts: { done: a.done.length, stuck: stuck.length, call: proposals.length }
    };
  }

  function docBrief(d) {
    var photoOnly = d.images && d.images.length && !(d.paragraphs || []).length;
    return {
      title: d.title,
      date: '',
      done: d.done.map(function (t) { return { text: t, dept: 'doc' }; }),
      stuck: d.insights.slice(0, 4).map(function (x) { return { text: x.title, dept: 'doc', severity: x.severity }; }),
      needsCall: (d.plans || []).map(function (p) { return { text: p.title, proposalId: p.id, dept: 'doc', impact: '' }; }),
      kpis: d.kpis,
      verdict: photoOnly ? '사진' : '문서',
      verdictLine: photoOnly
        ? '사진 ' + d.images.length + '장을 문서로 만들었습니다. Word·PPT·Excel에 사진이 그대로 들어가고, 아래에 적은 메모가 설명으로 함께 실립니다.'
        : '표가 없는 글 문서라서 집계 대신 요약으로 정리했습니다. ' + C.fmtNum(d.chars) + '자 · 문단 ' + d.paragraphs.length + '개 · 소제목 ' + d.sections.length + '개를 읽었습니다.',
      counts: { done: d.done.length, stuck: d.insights.length, call: (d.plans || []).length }
    };
  }

  function emptyBrief() {
    return {
      title: '아직 분석할 내용이 없습니다', done: [], stuck: [], needsCall: [],
      kpis: [], verdict: '대기', verdictLine: '데이터를 넣으면 점검이 시작됩니다.', counts: { done: 0, stuck: 0, call: 0 }
    };
  }

  /** 문서 모드의 A/B — 문서를 어떻게 쓸지 */
  function docPlans(d, profile) {
    var asOf = C.fmtDate(new Date());
    var due = function (n) { return ATC.generic.bizDays(asOf, n); };
    var out = [];
    var first = d.sections[0];
    out.push({
      id: 'P1', dept: 'doc', owner: '담당', ownerName: profile.opsLead || '담당자',
      title: '이 문서를 보고서로 다시 만들까요?',
      problem: '표가 없는 글 문서입니다. 원문을 그대로 쓰는 대신 ' + (d.sections.length || 1) + '개 소제목으로 나눠 보고서 형식으로 정리할 수 있습니다.',
      loss: null,
      options: [
        {
          id: 'A', name: '요약 보고서로 재구성',
          summary: '핵심 문장 ' + (d.summary.length || 0) + '개와 소제목 ' + (d.sections.length || 1) + '개를 살려 Word 보고서로 다시 씁니다.',
          impact: { amount: null, label: 'Word·PPT 초안', calc: '문단 ' + d.paragraphs.length + '개' },
          effort: '담당 1명 · 30분', when: 'D+1 (' + due(1) + ')', risk: '원문의 뉘앙스가 줄어들 수 있습니다.',
          steps: [
            { title: '핵심 문장·소제목 확인', owner: profile.opsLead || '담당자', dueDays: 1, priority: '보통' },
            { title: 'Word 보고서로 다듬기', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }
          ]
        },
        {
          id: 'B', name: '원문 그대로 공유',
          summary: '원문을 그대로 두고, 메일 본문에 3줄 요약만 붙여 공유합니다.',
          impact: { amount: null, label: '메일 초안', calc: '요약 3줄' },
          effort: '담당 1명 · 10분', when: 'D+1 (' + due(1) + ')', risk: '받는 사람이 원문을 끝까지 읽지 않을 수 있습니다.',
          steps: [{ title: '3줄 요약 확인 후 메일 발송', owner: profile.opsLead || '담당자', dueDays: 1, priority: '보통' }]
        }
      ],
      recommend: 'A',
      reason: '문서가 길수록 요약이 먼저입니다. A로 보고서를 만들고, 공유는 메일로 하면 됩니다.'
    });
    return out;
  }

  var ANALYST_ROSTER = [
    { id: 'structure', code: 'DATA-1', name: '표 구조 분석', role: '분석 담당', module: 1, desc: '올린 표의 열 이름과 형식(글자·숫자·날짜)을 그대로 읽어 업무 구조를 파악합니다.' },
    { id: 'group', code: 'DATA-2', name: '항목 집계', role: '분석 담당', module: 1, desc: '기준 열별로 합계·평균·비중을 계산하고 순위를 매깁니다.' },
    { id: 'quality', code: 'DATA-3', name: '데이터 품질', role: '분석 담당', module: 1, desc: '이상치·빈 칸·음수·중복 행을 찾아냅니다.' },
    { id: 'insight', code: 'DATA-4', name: '개선안 도출', role: '분석 담당', module: 1, desc: '찾은 문제를 A/B 두 가지 실행안으로 바꿉니다.' },
    { id: 'jev', code: 'JEV', name: '총괄 검토', role: '총괄', module: 2, lead: true, desc: '분석 결과를 한 장으로 정리해 오늘 결정할 것을 남깁니다.' },
    { id: 'docs', code: 'EXE-1', name: '문서 에이전트', role: '실행', module: 3, exec: 'docs', desc: '분석 결과를 Word·Excel·PowerPoint 산출물로 만듭니다.' },
    { id: 'mail', code: 'EXE-2', name: '메일 에이전트', role: '실행', module: 3, exec: 'mail', desc: '결론 우선 한국어 업무 메일 초안을 씁니다.' },
    { id: 'crm', code: 'EXE-3', name: '태스크보드', role: '실행', module: 3, exec: 'crm', desc: '담당·마감일이 붙은 실행 과제를 만듭니다.' }
  ];

  function agentsFor(mode, metrics, out) {
    if (mode === 'dept') {
      return roster().map(function (a) {
        var st = { state: 'idle', note: '대기' };
        if (a.module === 1) {
          var cov = metrics.meta.coverage[a.dept];
          var rep = out.deptReports[a.dept];
          var hasStuck = rep && rep.stuck && rep.stuck.length;
          st = cov.have === 0
            ? { state: 'blocked', note: '데이터 없음' }
            : { state: hasStuck ? 'warn' : 'ok', note: hasStuck ? '이슈 ' + rep.stuck.length + '건' : '보고 완료' };
        } else if (a.module === 2) {
          if (a.id === 'jev') st = { state: out.gaps.length ? 'warn' : 'ok', note: out.gaps.length ? '갭 ' + out.gaps.length + '건' : '이상 없음' };
          else {
            var mine = out.gaps.filter(function (g) { return g.agent === a.id; });
            st = { state: mine.length ? 'warn' : 'ok', note: mine.length ? '갭 ' + mine.length + '건' : '이상 없음' };
          }
        } else {
          st = { state: out.proposals.length ? 'ready' : 'idle', note: out.proposals.length ? '결정 ' + out.proposals.length + '건 대기' : '대기' };
        }
        return Object.assign({}, a, st);
      });
    }

    var g = out.generic, d = out.doc;
    var main = g ? g.main : null;
    var numCols = main ? main.columns.filter(function (c) { return c.type === 'number' && !c.isId; }).length : 0;
    var notes = {
      structure: main ? main.columns.length + '열 · ' + (main.rowCount || 0) + '행' : (d ? '문단 ' + d.paragraphs.length + '개' : '—'),
      group: g && g.dim ? '「' + g.dim.name + '」 ' + (g.group ? g.group.rows.length : 0) + '가지' : (d ? '소제목 ' + d.sections.length + '개' : '—'),
      quality: g ? (g.insights.filter(function (x) { return ['outlier', 'missing', 'negative', 'duplicate'].indexOf(x.kind) >= 0; }).length + '가지 확인') : (d ? '확인 문장 ' + (d.actionLines || []).length + '개' : '—'),
      insight: out.proposals.length + '건 개선안'
    };
    return ANALYST_ROSTER.map(function (a) {
      var st = { state: 'ok', note: notes[a.id] || '완료' };
      if (a.module === 3) st = { state: out.proposals.length ? 'ready' : 'ok', note: out.proposals.length ? '결정 ' + out.proposals.length + '건 대기' : '문서 준비됨' };
      if (a.id === 'quality' && g && g.insights.filter(function (x) { return x.severity === 'high'; }).length) st = { state: 'warn', note: notes.quality };
      if (a.id === 'jev') st = { state: g && g.insights.some(function (x) { return x.severity === 'high'; }) ? 'warn' : 'ok', note: out.proposals.length ? '결정 ' + out.proposals.length + '건' : '이상 없음' };
      return Object.assign({}, a, st);
    });
  }

  function run(tables, profile, opts) {
    opts = opts || {};
    var metrics = D.buildMetrics(tables || []);
    var mode = opts.mode || activeMode(metrics, tables || [], (opts.docs && opts.docs.length) ? opts.docs : (opts.images || []));
    var out = { metrics: metrics, mode: mode, deptReports: {}, gaps: [], proposals: [], generic: null, doc: null };

    if (mode === 'generic') {
      var g = ATC.generic.analyze(tables || []);
      if (g) {
        out.generic = g;
        g.asOf = metrics.meta.asOf;
        out.proposals = ATC.generic.proposalsOf(g, profile, metrics.meta.asOf);
        out.brief = genericBrief(g, out.proposals);
      } else mode = (opts.docs && opts.docs.length) ? 'doc' : 'empty';
    }

    if (mode === 'doc') {
      var d = ATC.docAnalysis.analyze(opts.docs || []);
      if (!d && opts.images && opts.images.length) d = ATC.docAnalysis.analyzeImages(opts.images);
      if (d) {
        out.doc = d;
        d.plans = docPlans(d, profile);
        out.proposals = d.plans;
        out.brief = docBrief(d);
      } else { out.brief = emptyBrief(); mode = 'empty'; }
    }

    if (mode === 'dept') {
      out.deptReports = buildDeptReports(metrics, profile);
      out.gaps = buildGaps(metrics, profile);
      out.proposals = buildProposals(out.gaps, metrics, profile);
      out.brief = buildBrief(metrics, out.deptReports, out.gaps, out.proposals);
    }

    metrics.meta.mode = mode;
    if (mode === 'generic' && out.generic) {
      metrics.meta.genericRows = out.generic.rows;
      metrics.meta.genericCols = out.generic.cols;
    }
    out.agents = agentsFor(mode === 'empty' ? 'generic' : mode, metrics, out);
    out.runAt = new Date();
    return out;
  }

  ATC.agents = {
    ROSTER: ROSTER,
    roster: roster,
    run: run,
    mailDraft: mailDraft,
    replyDeadline: replyDeadline,
    money: money,
    short: short,
    fmtN: n,
    dateLabel: dateLabel,
    buildGaps: buildGaps,
    buildProposals: buildProposals,
    buildBrief: buildBrief,
    buildDeptReports: buildDeptReports,
    activeMode: activeMode,
    genericBrief: genericBrief,
    docBrief: docBrief,
    agentsFor: agentsFor
  };
})(window);
