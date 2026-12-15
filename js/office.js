/* ==========================================================================
   AI TEAM COMMAND · office.js
   1페이지 브리핑 → Excel · Word · PowerPoint · 메일
   · 화면 미리보기와 내려받는 파일이 같은 모델(models)에서 나온다.
   · 수식은 실제 계산식(=SUM, =AVERAGE, =IFERROR)으로 들어간다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var A = ATC.agents;

  var XF = ATC.xlsx.XF;
  var n = A.fmtN, short = A.short, money = A.money, pctOf = function (v) { return v === null || v === undefined || isNaN(v) ? '—' : (v * 100).toFixed(1) + '%'; };

  function deptLabel(key) {
    var meta = ATC.dataset.DEPT_META[key];
    return meta ? meta.label : key;
  }

  function base(state) {
    var m = state.metrics, brief = state.brief, p = state.profile;
    var dateIso = m.meta.asOf;
    return {
      company: p.company || '전사',
      department: p.department || '경영지원',
      author: p.author || '',
      dateIso: dateIso,
      dateLabel: A.dateLabel(dateIso),
      dateLong: C.fmtKoreanDate(new Date(dateIso + 'T09:00:00')),
      sourceLabel: state.dataLabel || '예시 데이터',
      brief: brief
    };
  }

  /* --------------------------------------------------------- 부서 요약 행 */
  function deptRows(state) {
    var out = [];
    ['marketing', 'sales', 'support', 'finance'].forEach(function (d) {
      var r = state.deptReports[d];
      if (!r) return;
      var key = r.kpis.filter(function (k) { return k.key !== 'avgDeal'; }).slice(0, 2).map(function (k) { return k.label + ' ' + k.value; }).join(' · ');
      out.push({
        dept: deptLabel(d),
        headline: r.headline,
        key: key || '데이터 없음',
        issue: (r.stuck && r.stuck[0]) || '특이 이슈 없음',
        status: (r.stuck && r.stuck.length) ? '확인 필요' : '정상',
        raw: r
      });
    });
    return out;
  }

  function tasksOf(state) {
    if (state.tasks && state.tasks.length) return state.tasks.map(function (t) { return Object.assign({}, t); });
    /* 승인 전이면 추천안의 단계를 '미승인'으로 보여 준다 (없는 실적을 만들지 않는다) */
    var out = [];
    (state.proposals || []).forEach(function (p) {
      var opt = p.options.filter(function (o) { return o.id === (p.selected || p.recommend); })[0];
      if (!opt) return;
      opt.steps.forEach(function (s, i) {
        out.push({ id: p.id + '-' + i, decisionId: p.id, decision: p.title, task: s.title, owner: s.owner, due: '', priority: s.priority, status: p.status === 'approved' ? '대기' : '미승인', done: 0 });
      });
    });
    return out;
  }

  /* -------------------------------------------------------------- Excel */
  function excelSheets(state) {
    var b = base(state);
    var m = state.metrics, brief = b.brief;
    var mk = m.marketing.fields, sv = m.sales.fields, sp = m.support.fields, fi = m.finance.fields, op = m.ops.fields;
    var cov = m.meta.coverage;

    /* 1) 1페이지 경영 브리핑 */
    var briefTable4 = { t: 'table', header: true, totals: false, cols: [
      { label: '구분', type: 'text', width: 16 },
      { label: '내용', type: 'text', width: 52, wrap: true },
      { label: '수치', type: 'text', width: 22 },
      { label: '상태', type: 'text', width: 12 }
    ], rows: [] };
    brief.done.slice(0, 6).forEach(function (d) {
      briefTable4.rows.push(['끝난 일 · ' + deptLabel(d.dept), d.text, '', '완료']);
    });
    brief.stuck.slice(0, 6).forEach(function (d) {
      briefTable4.rows.push(['막힌 일', d.text, '', d.severity === 'high' ? '높음' : '주의']);
    });
    brief.needsCall.slice(0, 6).forEach(function (d) {
      briefTable4.rows.push(['결정 필요 · ' + deptLabel(d.dept), d.text, d.impact || '', '대기']);
    });

    var sheet1 = {
      name: '1페이지 경영 브리핑',
      previewName: '1페이지 경영 브리핑',
      blocks: [
        { t: 'title', text: '1페이지 경영 브리핑' },
        { t: 'sub', text: b.company + ' · ' + b.dateLong + ' · 12 AI 에이전트 점검 · 데이터: ' + b.sourceLabel },
        { t: 'space', h: 1 },
        { t: 'kpi', items: brief.kpis.map(function (k) { return { label: k.label + (k.note ? ' · ' + k.note : ''), value: k.value === '—' ? '미확인' : k.value + k.unit }; }) },
        { t: 'space', h: 1 },
        { t: 'heading', text: '오늘 끝난 일 / 막힌 일 / 대표님이 결정할 일' },
        briefTable4,
        { t: 'note', text: '합계 판정: ' + brief.verdict + ' — ' + brief.verdictLine }
      ]
    };

    /* 2) 부서별 성과 — 건수 / 금액 / 시간 3개 표 */
    function perfTable(title, rows, opts) {
      opts = opts || {};
      var totals = opts.totals !== false && rows.length > 0;
      return [
        { t: 'heading', text: title },
        { t: 'table', header: true, autofilter: true, totals: totals, totalFn: opts.totalFn || 'SUM', totalLabel: opts.totalLabel || '합계', cols: [
          { label: '부서', type: 'text', width: 16 },
          { label: '지표', type: 'text', width: 20 },
          { label: '값', type: 'number', width: 14 },
          { label: '단위', type: 'text', width: 8 },
          { label: '전일', type: 'number', width: 14 },
          { label: '증감', type: 'pct', width: 12, formula: 'IFERROR((C{r}-E{r})/ABS(E{r}),"")', calc: function (r) { return r[7]; } },
          { label: '비고', type: 'text', width: 34, wrap: true }
        ], rows: rows },
        opts.note ? { t: 'note', text: opts.note } : { t: 'space', h: 1 }
      ];
    }

    var countRows = [], moneyRows = [], timeRows = [];
    function push(dept, label, cur, prev, unit, note, group) {
      if (cur === null || cur === undefined) return;
      var d = (prev !== null && prev !== undefined && prev !== 0) ? (cur - prev) / Math.abs(prev) : null;
      var row = [deptLabel(dept), label, cur, unit, (prev === null || prev === undefined) ? '' : prev, '', note || ''];
      row[7] = d; /* 증감 계산용 캐시 (표시 열은 수식이 대신한다) */
      (group || countRows).push(row);
    }
    if (cov.marketing.have) {
      if (m.marketing.coverage.leads) push('marketing', '리드', mk.leads, m.marketing.prev.leads, '건', '채널 ' + ((m.marketing.dims.channel || []).length || 0) + '곳');
      if (m.marketing.coverage.mql) push('marketing', 'MQL', mk.mql, m.marketing.prev.mql, '건', '리드의 ' + pctOf(mk.leads ? mk.mql / mk.leads : null));
      if (m.marketing.coverage.sql) push('marketing', 'SQL', mk.sql, m.marketing.prev.sql, '건', '영업 이관');
      if (m.marketing.coverage.spend) push('marketing', '광고비', mk.spend, m.marketing.prev.spend, '원', '리드당 ' + (mk.leads ? money(mk.spend / mk.leads) : '—'), moneyRows);
    }
    if (m.sales.coverage.calls) push('sales', '통화', sv.calls, m.sales.prev.calls, '건', '담당 ' + ((m.sales.dims.rep || []).length || 0) + '명');
    if (m.sales.coverage.meetings) push('sales', '미팅', sv.meetings, m.sales.prev.meetings, '건', '');
    if (m.sales.coverage.proposals) push('sales', '제안서', sv.proposals, m.sales.prev.proposals, '건', '');
    if (m.sales.coverage.won) push('sales', '계약', sv.won, m.sales.prev.won, '건', '');
    if (m.sales.coverage.wonAmount) push('sales', '계약금액', sv.wonAmount, m.sales.prev.wonAmount, '원', m.sales.coverage.won ? '평균 ' + short(sv.wonAmount / sv.won) : '', moneyRows);
    if (m.support.coverage.ticketsIn) push('support', '유입 문의', sp.ticketsIn, m.support.prev.ticketsIn, '건', '');
    if (m.support.coverage.resolved) push('support', '해결', sp.resolved, m.support.prev.resolved, '건', '');
    if (m.support.coverage.firstResponse) push('support', '첫 응답', Math.round(sp.firstResponse), m.support.prev.firstResponse ? Math.round(m.support.prev.firstResponse) : null, '분', '목표 ' + (state.profile.slaMinutes || 30) + '분', timeRows);
    if (m.support.coverage.csat) push('support', 'CSAT', Math.round(sp.csat * 100) / 100, m.support.prev.csat ? Math.round(m.support.prev.csat * 100) / 100 : null, '점', '5점 만점', timeRows);
    if (m.finance.coverage.invoices) push('finance', '청구 발행', fi.invoices, m.finance.prev.invoices, '건', '');
    if (m.finance.coverage.collected) push('finance', '수금', fi.collected, m.finance.prev.collected, '건', '');
    if (m.finance.coverage.invoicedAmount) push('finance', '청구금액', fi.invoicedAmount, m.finance.prev.invoicedAmount, '원', '', moneyRows);
    if (m.finance.coverage.collectedAmount) push('finance', '수금금액', fi.collectedAmount, m.finance.prev.collectedAmount, '원', '', moneyRows);
    if (m.finance.coverage.overdue) push('finance', '미수금', fi.overdue, m.finance.prev.overdue, '원', '누적 잔액', moneyRows);
    if (m.ops.coverage.tasksDone) push('ops', '완료 업무', op.tasksDone, m.ops.prev.tasksDone, '건', '');
    if (m.ops.coverage.blocked) push('ops', '지연 업무', op.blocked, m.ops.prev.blocked, '건', '');
    if (m.ops.coverage.cycle) push('ops', '평균 처리', Math.round(op.cycle), m.ops.prev.cycle ? Math.round(m.ops.prev.cycle) : null, '시간', '', timeRows);

    var sheet2 = {
      name: '부서별 성과',
      previewName: '부서별 성과',
      blocks: [{ t: 'title', text: '부서별 성과' },
        { t: 'sub', text: b.dateLong + ' 기준 · 증감 = (오늘 − 전일) ÷ 전일 · 빈칸은 데이터에 없어 계산하지 않은 값' },
        { t: 'space', h: 1 }]
        .concat(perfTable('건수 지표', countRows, { totalFn: 'SUM', totalLabel: '건수 합계', note: '건수 합계는 단순 합계입니다. 단위가 다른 지표를 더하지 않도록 금액·시간은 아래에 따로 두었습니다.' }))
        .concat(perfTable('금액 지표 (원)', moneyRows, { totalFn: 'SUM', totalLabel: '금액 합계' }))
        .concat(perfTable('시간·만족도 (참고)', timeRows, { totals: false, note: '시간·만족도는 단순 합계가 의미가 없어 합계 행을 두지 않았습니다.' }))
    };

    /* 3) 숫자 대조 */
    var gapRows = (state.gaps || []).map(function (g) {
      return [g.num, g.short, g.a.label, g.a.value, g.b.label, g.b.value, '', '', (g.money ? g.money.amount : ''), g.severityLabel, g.evidence.map(function (e) { return e.text; }).join(' / ')];
    });
    var sheet3 = {
      name: '숫자 대조',
      previewName: '부서 간 숫자 대조',
      blocks: [
        { t: 'title', text: '부서 간 숫자 대조 (Cross-Check)' },
        { t: 'sub', text: '차이 = A측 − B측 · 차이율 = 차이 ÷ A측 · 음수는 B측이 더 많다는 뜻' },
        { t: 'space', h: 1 },
        gapRows.length ? {
          t: 'table', header: true, autofilter: true, totals: true, totalLabel: '합계', cols: [
            { label: '번호', type: 'text', width: 7 },
            { label: '구분', type: 'text', width: 30, wrap: true },
            { label: 'A측', type: 'text', width: 14 },
            { label: 'A값', type: 'number', width: 11 },
            { label: 'B측', type: 'text', width: 14 },
            { label: 'B값', type: 'number', width: 11 },
            { label: '차이', type: 'number', width: 11, formula: 'D{r}-F{r}', calc: function (r) { return (Number(r[3]) || 0) - (Number(r[5]) || 0); } },
            { label: '차이율', type: 'pct', width: 10, formula: 'IFERROR(G{r}/D{r},"")', calc: function (r) { return r[3] ? ((Number(r[3]) - Number(r[5])) / Number(r[3])) : null; } },
            { label: '금액(원)', type: 'number', width: 16 },
            { label: '심각도', type: 'text', width: 9 },
            { label: '근거', type: 'text', width: 46, wrap: true }
          ], rows: gapRows
        } : { t: 'note', text: '대조할 갭이 없습니다. (부서별 수치가 맞거나, 비교할 지표가 데이터에 없습니다.)' },
        { t: 'note', text: '모든 값은 업로드된 표(또는 예시 데이터)에서 직접 계산했습니다. 계산할 수 없는 항목은 비워 두었습니다.' }
      ]
    };

    /* 4) 실행 과제 */
    var tasks = tasksOf(state);
    var taskRows = tasks.map(function (t, i) {
      return [String(i + 1), t.decision || '—', t.task, t.owner || '—', t.due || '—', t.priority || '보통', t.status || '대기', (t.status === '완료' ? 1 : 0)];
    });
    var sheet4 = {
      name: '실행 과제',
      previewName: '실행 과제',
      blocks: [
        { t: 'title', text: '실행 과제' },
        { t: 'sub', text: '해결안을 승인하면 담당·기한이 붙은 과제가 생성됩니다. 완료 열(1/0) 합계 = 완료 건수' },
        { t: 'space', h: 1 },
        taskRows.length ? {
          t: 'table', header: true, autofilter: true, totals: true, totalLabel: '완료 합계', cols: [
            { label: 'No', type: 'text', width: 6 },
            { label: '해결안', type: 'text', width: 26, wrap: true },
            { label: '과제', type: 'text', width: 48, wrap: true },
            { label: '담당', type: 'text', width: 18 },
            { label: '기한', type: 'text', width: 12 },
            { label: '우선순위', type: 'text', width: 10 },
            { label: '상태', type: 'text', width: 10 },
            { label: '완료(1/0)', type: 'number', width: 10 }
          ], rows: taskRows
        } : { t: 'note', text: '아직 생성된 과제가 없습니다. 「해결안 선택」에서 A 또는 B를 고르면 여기에 담당·기한이 채워집니다.' },
        { t: 'note', text: '기한은 승인일 기준 영업일 계산입니다. 주말·공휴일은 반영하지 않습니다.' }
      ]
    };

    return [sheet1, sheet2, sheet3, sheet4];
  }

  function xlsx(state) {
    var sheets = excelSheets(state);
    var gaps = state.gaps || [];
    var wb = {
      title: '1페이지 경영 브리핑 · ' + base(state).dateIso,
      sheets: sheets.map(function (s) { return { name: s.name, blocks: s.blocks }; })
    };
    var imgs = imagesOf(state);
    if (imgs.length) {
      var pIdx = sheets.length;
      wb.sheets.push({ name: '사진', blocks: [
        { t: 'title', text: '첨부 사진' },
        { t: 'sub', text: (state.photoNote || '') || ('올린 사진 ' + imgs.length + '장') },
        { t: 'space', h: 1 }
      ] });
      wb.pictures = imgs.slice(0, 6).map(function (img, i) {
        return { sheetIndex: pIdx, name: img.name, bytes: img.bytes, ext: img.ext, anchor: { from: { col: 0, row: 4 + i * 21 }, to: { col: 6, row: 23 + i * 21 } } };
      });
    }
    if (gaps.length) {
      wb.charts = [{
        sheetIndex: 2,
        title: 'A측 vs B측 — 부서 간 숫자 차이',
        catCol: 'A',
        cats: gaps.map(function (g) { return g.num; }),
        series: [
          { name: 'A측', col: 'D', values: gaps.map(function (g) { return g.a.value; }), color: '2F5BD7' },
          { name: 'B측', col: 'F', values: gaps.map(function (g) { return g.b.value; }), color: '94A3B8' }
        ]
      }];
    }
    return ATC.xlsx.build(wb);
  }

  /* ---------------------------------------------------------------- Word */
  function docModel(state) {
    var b = base(state), m = state.metrics, brief = b.brief;
    var rows = deptRows(state);
    var gaps = state.gaps || [];
    var proposals = (state.proposals || []).map(function (p) {
      var opt = p.options.filter(function (o) { return o.id === (p.selected || p.recommend); })[0];
      return [p.title.replace(/\?$/, ''), p.status === 'approved' ? '승인 · ' + (opt ? opt.name : '') : '미승인 (추천 ' + p.recommend + '안)', p.ownerName || p.owner, opt ? opt.when : '—', opt && opt.impact && opt.impact.amount ? short(opt.impact.amount) : (opt && opt.impact ? opt.impact.label : '—')];
    });
    var tasks = tasksOf(state);

    var report = {
      title: '전사 운영 점검 보고',
      subtitle: b.company + ' · ' + b.dateLong + ' · 전사 운영 점검',
      typeLabel: '경영 브리핑',
      company: b.company,
      date: b.dateLong,
      lead: brief.verdictLine + ' 가장 큰 금액은 ' + (function () {
        var t = gaps.filter(function (g) { return g.money && g.money.amount; }).sort(function (x, y) { return y.money.amount - x.money.amount; })[0];
        return t ? t.money.label + ' ' + short(t.money.amount) + '(' + t.money.calc + ')' : '갭 없음';
      })() + '입니다.',
      kpis: brief.kpis.slice(0, 4).map(function (k) { return { label: k.label, value: k.value === '—' ? '미확인' : k.value + k.unit, note: k.note || '' }; }),
      meta: { author: b.author || state.profile.name || '', department: b.department, docNo: 'ATC-' + (b.dateIso || '').replace(/-/g, '') + '-01', distribute: '내부 경영진', version: 'v1.0' },
      sections: [
        {
          heading: '부서별 오늘의 결과',
          lead: '네 부서가 오늘 남긴 숫자를 그대로 모았습니다. 확인이 필요한 항목은 오른쪽에 적었습니다.',
          table: {
            cols: ['부서', '핵심 결과', '주요 수치', '확인 필요'],
            rows: rows.map(function (r) { return [r.dept, r.headline, r.key, r.issue]; }),
            weights: [1.3, 3.1, 2.5, 2.5],
            aligns: ['left', 'left', 'left', 'left'],
            size: 8.5
          },
          note: '자료: ' + b.sourceLabel + ' · 기준일 ' + b.dateIso
        },
        {
          heading: '부서 간 숫자 대조',
          lead: gaps.length ? '부서끼리 맞대어 보니 ' + gaps.length + '건이 어긋났습니다. 가장 큰 차이는 ' + gaps[0].short + '입니다.' : '부서 간 수치가 서로 맞습니다.',
          table: gaps.length ? {
            cols: ['구분', 'A측', 'B측', '차이', '금액'],
            rows: gaps.map(function (g) { return [g.short, n(g.a.value) + '건', n(g.b.value) + '건', n(g.gap) + g.gapUnit, g.money ? short(g.money.amount) : '—']; }),
            weights: [4.2, 1.4, 1.4, 1.3, 1.7],
            aligns: ['left', 'right', 'right', 'right', 'right'],
            size: 8.5
          } : null,
          bullets: gaps.length ? [] : ['모든 부서의 수치가 서로 일치합니다.'],
          note: gaps.length ? '차이 = A측 − B측 · 금액은 실측 차액 또는 전환율 기반 추정(계산식은 화면에 표시)' : ''
        },
        {
          heading: '오늘 결정할 것',
          lead: proposals.length ? '차이마다 두 가지 안을 만들었습니다. 고른 안만 실행되고, 나머지는 실행되지 않습니다.' : '결정할 항목이 없습니다.',
          table: proposals.length ? {
            cols: ['결정할 일', '상태', '담당', '기한', '효과'],
            rows: proposals,
            weights: [4.6, 2.4, 1.5, 1.5, 1.6],
            aligns: ['left', 'left', 'left', 'left', 'right'],
            size: 8
          } : null
        }
      ],
      actions: tasks.slice(0, 10).map(function (t) {
        return { task: t.task, owner: t.owner || '—', due: t.due || '—', status: t.status || '대기' };
      }),
      sources: [
        '데이터: ' + b.sourceLabel + ' (표 ' + m.meta.tables + '개 · 행 ' + n(m.meta.rows) + '개)',
        '기준일: ' + b.dateIso + ' · 부서별 최신 날짜를 자동 선택',
        '집계: 업로드 데이터에서 직접 계산 (데이터에 없는 수치는 비움)'
      ],
      footer: '외부 발송 전 담당자 최종 확인.'
    };
    return report;
  }

  function docx(state) {
    return ATC.docx.build(docModel(state));
  }

  /* ----------------------------------------------------------------- PPT */
  function pptModel(state) {
    var b = base(state), m = state.metrics, brief = b.brief;
    var rows = deptRows(state);
    var gaps = state.gaps || [];
    var proposals = state.proposals || [];
    var tasks = tasksOf(state);

    var sections = [
      {
        heading: '부서별 오늘의 결과',
        takeaway: '부서 4곳의 오늘 결과 — 확인이 필요한 곳은 ' + rows.filter(function (r) { return r.status !== '정상'; }).length + '곳',
        lead: '네 부서가 오늘 남긴 숫자입니다. 확인이 필요한 곳은 맨 오른쪽 상태 열에 적었습니다.',
        table: {
          cols: ['부서', '핵심 결과', '주요 수치', '상태'],
          rows: rows.map(function (r) { return [r.dept, C.truncate(r.headline, 56), r.key, r.status]; }),
          weights: [1.2, 5.2, 3.2, 1.4],
          aligns: ['l', 'l', 'l', 'l']
        },
        foot: '확인이 필요한 곳은 네 곳 중 ' + rows.filter(function (r) { return r.status !== '정상'; }).length + '곳입니다. 막힌 항목은 다음 장에서 부서 간 숫자로 이어집니다.'
      },
      {
        heading: '부서 간 숫자 대조',
        takeaway: gaps.length ? '숫자 차이 ' + gaps.length + '건 — 가장 큰 금액 ' + (gaps.filter(function (g) { return g.money; }).sort(function (x, y) { return y.money.amount - x.money.amount; })[0] ? short(gaps.filter(function (g) { return g.money; }).sort(function (x, y) { return y.money.amount - x.money.amount; })[0].money.amount) : '없음') : '부서 간 수치가 서로 맞습니다',
        lead: '마케팅↔영업, 영업↔재무, 고객지원↔운영을 서로 맞대어 계산한 차이입니다.',
        table: gaps.length ? {
          cols: ['구분', 'A측', 'B측', '차이', '금액'],
          rows: gaps.map(function (g) { return [C.truncate(g.short, 40), n(g.a.value), n(g.b.value), n(g.gap) + g.gapUnit, g.money ? short(g.money.amount) : '—']; }),
          weights: [5, 1.4, 1.4, 1.4, 1.6],
          aligns: ['l', 'r', 'r', 'r', 'r']
        } : null,
        foot: gaps.length && gaps.filter(function (g) { return g.money; })[0]
          ? '금액이 가장 큰 건은 ' + gaps.filter(function (g) { return g.money; }).sort(function (x, y) { return y.money.amount - x.money.amount; })[0].money.label + ' ' + short(gaps.filter(function (g) { return g.money; }).sort(function (x, y) { return y.money.amount - x.money.amount; })[0].money.amount) + '입니다. 오늘 처리하면 이번 주 안에 회수됩니다.'
          : '',
        bullets: gaps.length ? [] : ['모든 부서의 수치가 일치합니다.']
      },
      {
        heading: '오늘 결정할 것 (A/B)',
        takeaway: proposals.length ? '해결안 ' + proposals.length + '건 — 대표님 선택 대기' : '결정할 항목 없음',
        lead: '차이마다 두 가지 안을 준비했습니다. 고른 안만 실행됩니다.',
        table: proposals.length ? {
          cols: ['결정할 일', '추천', '담당', '기한', '효과'],
          rows: proposals.map(function (p) {
            var opt = p.options.filter(function (o) { return o.id === p.recommend; })[0];
            return [C.truncate(p.title.replace(/\?$/, ''), 44), p.recommend + '안', p.ownerName || p.owner, opt ? opt.when.replace(/\s*\(.*\)/, '') : '—', opt && opt.impact && opt.impact.amount ? short(opt.impact.amount) : (opt && opt.impact ? C.truncate(opt.impact.label, 14) : '—')];
          }),
          weights: [5.2, 1.2, 1.8, 1.2, 1.6],
          aligns: ['l', 'l', 'l', 'l', 'r']
        } : null,
        foot: proposals.length ? '추천은 ' + proposals[0].recommend + '안입니다. 오늘 승인하면 담당과 기한이 바로 붙습니다.' : ''
      }
    ];

    var topMoney = gaps.filter(function (g) { return g.money && g.money.amount; }).sort(function (x, y) { return y.money.amount - x.money.amount; })[0];
    var humanLead = brief.verdictLine + (topMoney ? ' 금액이 가장 큰 건은 ' + topMoney.money.label + ' ' + short(topMoney.money.amount) + '입니다.' : '');
    return {
      title: '전사 운영 점검',
      subtitle: b.company + ' · ' + b.dateLong,
      lead: humanLead,
      typeLabel: '경영 브리핑',
      summaryTitle: '오늘의 결론',
      kpis: brief.kpis.slice(0, 4).map(function (k) { return { label: k.label, value: k.value === '—' ? '미확인' : k.value + k.unit, note: k.note || '' }; }),
      summaryPoints: [
        brief.done[0] ? brief.done[0].text : '완료 보고 없음',
        brief.stuck[0] ? brief.stuck[0].text : '막힌 일 없음',
        brief.needsCall[0] ? '결정 필요: ' + brief.needsCall[0].text : '결정 대기 없음'
      ],
      sections: sections,
      actions: tasks.slice(0, 9).map(function (t) { return { task: t.task, owner: t.owner || '—', due: t.due || '—', status: t.status || '대기' }; }),
      meta: { author: b.author },
      date: b.dateLong,
      sourceLabel: b.sourceLabel,
      footer: 'AI TEAM COMMAND · 12 AI 에이전트 전사 운영 점검',
      state: state,
      ab: (state.proposals || [])[0] || null,
      roadmap: (state.proposals || []).length > 0
    };
  }

  /** 고른 디자인 팩(60종)을 그대로 먹여 PPTX 를 만든다 */
  function pptDesignOf(state) {
    return (ATC.design && ATC.design.current) ? ATC.design.current(state) : null;
  }

  function pptx(state) {
    return ATC.pptx.build(pptModel(state), pptDesignOf(state));
  }

  /* ---------------------------------------------------------------- 메일 */
  function mail(state) {
    var mode = state.analysisMode || 'dept';
    if (mode === 'generic' && state.generic) return genericMail(state);
    if (mode === 'doc' && state.doc) return docMail(state);
    return A.mailDraft(state);
  }

  /* -------------------------------------------------------------- 공통 */
  function bytesToBase64(bytes) {
    return ATC.zip.base64(bytes);
  }

  /** 분석 종류에 맞는 문서 모델 묶음 — 없으면 null (부서 점검 기본 경로) */
  function bundleFor(state) {
    var mode = state.analysisMode || 'dept';
    var imgs = (state.images || []).length;
    if (mode === 'generic' && state.generic) {
      return {
        title: state.generic.title,
        workbook: genericExcelSheets(state),
        docModel: genericDocModel(state),
        pptModel: genericPptModel(state),
        mail: genericMail(state)
      };
    }
    if (mode === 'doc' && state.doc) {
      var onlyPhotos = !(state.doc.paragraphs || []).length && !(state.doc.text || '').trim();
      if (onlyPhotos && imgs) {
        return { title: '사진 ' + imgs + '장', workbook: photoExcel(state), docModel: photoDocModel(state), pptModel: photoPptModel(state), mail: docMail(state) };
      }
      return { title: state.doc.title, workbook: docExcelSheets(state), docModel: docDocModel(state), pptModel: docPptModel(state), mail: docMail(state) };
    }
    if (imgs && !state.tables.length) {
      return { title: '사진 ' + imgs + '장', workbook: photoExcel(state), docModel: photoDocModel(state), pptModel: photoPptModel(state), mail: docMail(state) };
    }
    return {
      title: '전사 운영 점검',
      workbook: null,
      docModel: withPhotos(docModel(state), state),
      pptModel: withPhotos(pptModel(state), state),
      mail: A.mailDraft(state)
    };
  }

  function build(state, kind) {
    var prompt = state.mode === 'prompt';
    var bundle = prompt ? null : bundleFor(state);
    if (kind === 'xlsx') {
      var promptXlsx;
      if (prompt) {
        if (state.filePlan && ATC.fileReport) {
          var fm = ATC.fileReport.models(state);
          promptXlsx = ATC.xlsx.build({ title: state.filePlan.title, sheets: fm ? fm.excel : [], charts: fm ? fm.charts : [] });
        } else if (state.prompt.excelPlan) {
          var plan = state.prompt.excelPlan;
          promptXlsx = ATC.xlsx.build({ title: plan.title, sheets: plan.sheets, charts: plan.charts, pivots: plan.pivots });
        } else {
          promptXlsx = ATC.xlsx.build({ title: state.prompt.title, sheets: promptExcelSheets(state) });
        }
      }
      var bytes = prompt ? promptXlsx : (bundle && bundle.workbook
        ? ATC.xlsx.build({ title: bundle.title, sheets: bundle.workbook.sheets, charts: bundle.workbook.charts, pictures: bundle.workbook.pictures, pivots: bundle.workbook.pivots })
        : xlsx(state));
      return { bytes: bytes, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', ext: 'xlsx', label: 'Excel' };
    }
    if (kind === 'docx') {
      var docM = prompt ? withPhotos(promptDocModel(state), state) : (bundle ? bundle.docModel : docModel(state));
      return { bytes: ATC.docx.build(docM), mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', ext: 'docx', label: 'Word' };
    }
    if (kind === 'pptx') {
      var pptM = prompt ? withPhotos(promptPptModel(state), state) : (bundle ? bundle.pptModel : pptModel(state));
      return { bytes: ATC.pptx.build(pptM, pptDesignOf(state)), mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', ext: 'pptx', label: 'PowerPoint' };
    }
    return null;
  }

  function fileName(state, kind) {
    var d = (state.metrics && state.metrics.meta.asOf) || C.fmtDate(new Date());
    var company = (state.profile.company || '전사').replace(/\s+/g, '');
    var mode = state.analysisMode || 'dept';
    var genericTitle = mode === 'generic' && state.generic ? state.generic.title
      : (mode === 'doc' && state.doc ? state.doc.title : (state.images && state.images.length ? '사진' + state.images.length + "장" : ''));
    var baseName = state.mode === 'prompt'
      ? (state.filePlan ? '' : company + '_') + String(state.filePlan ? state.filePlan.title : state.prompt.title).replace(/[\\/:*?"<>|\s]+/g, '_').slice(0, 40) + '_' + d.replace(/-/g, '')
      : (genericTitle
        ? company + '_' + String(genericTitle).replace(/[\\/:*?"<>|\s「」『』]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) + '_' + d.replace(/-/g, '')
        : company + '_운영점검_' + d.replace(/-/g, ''));
    if (kind === 'mail') return baseName + '_메일초안.txt';
    return baseName + '.' + kind;
  }


  /* ======================================================================
     문서 작성 모드 — 첨부 데이터 없이 자연어 요청만으로 만든 문서
     수치는 만들지 않는다. 채워야 하는 칸은 '입력 필요'로 두고 엑셀에서 계산한다.
     ====================================================================== */
  function promptBase(state) {
    var p = state.prompt;
    var prof = state.profile || {};
    return {
      p: p,
      company: prof.company || '',
      dateLong: C.fmtKoreanDate(new Date()),
      author: prof.author || '',
      docsLabel: p.docs.map(function (d) { return ({ docx: 'Word', pptx: 'PPT', xlsx: 'Excel', mail: '메일' })[d]; }).join(' · ')
    };
  }


  /* ------------------------------------------------------ 규칙 판정 워크북 */
  function judgmentFormula(rule, colLetter) {
    var c = colLetter || 'C';
    var ref = c + '{r}';
    if (rule.kind === 'grades') {
      var inner = '"' + rule.failLabel + '"';
      for (var i = rule.bands.length - 1; i >= 0; i--) {
        inner = 'IF(' + ref + '>=' + rule.bands[i].min + ',"' + rule.bands[i].label + '",' + inner + ')';
      }
      return 'IF(' + ref + '="","",' + inner + ')';
    }
    var th = rule.percent && rule.threshold > 1 ? rule.threshold / 100 : rule.threshold;
    if (rule.percent) th = rule.threshold / 100;
    return 'IF(' + ref + '="","",IF(' + ref + '>=' + th + ',"' + rule.passLabel + '","' + rule.failLabel + '"))';
  }

  function ruleCount(rows, rule) {
    var pass = 0, fail = 0, sum = 0, n = 0, max = null, min = null;
    rows.forEach(function (r) {
      if (r.value === null || r.value === undefined || isNaN(r.value)) return;
      var j = ATC.promptdoc.judgmentFor(rule, r.value);
      if (j === rule.passLabel || (rule.kind === 'grades' && j === rule.bands[0].label)) pass += 1;
      else fail += 1;
      sum += r.value; n += 1;
      if (max === null || r.value > max) max = r.value;
      if (min === null || r.value < min) min = r.value;
    });
    return { pass: pass, fail: fail, sum: sum, n: n, avg: n ? sum / n : null, max: max, min: min };
  }

  function ruleExcelSheets(state) {
    var p = state.prompt, r = p.rule;
    var rows = (p.ruleRows || []).slice(0, 60);
    var n = Math.max(rows.length, 12);
    var stat = ruleCount(rows, r);
    var scoreType = r.percent ? 'pct' : 'number';
    var dataRows = [];
    for (var i = 0; i < n; i++) {
      var item = rows[i];
      var val = item ? item.value : '';
      var judged = item ? ATC.promptdoc.judgmentFor(r, item.value) : '';
      dataRows.push([String(i + 1), item ? item.name : '', val,
        { f: judgmentFormula(r, 'C'), v: judged || undefined, s: XF.text }, '']);
    }

    var scoreCol = { label: r.scoreHeader + (r.percent ? ' (%)' : ''), type: scoreType, width: 14 };
    var table1 = {
      t: 'table', header: true, autofilter: true, totals: false, cols: [
        { label: 'No', type: 'text', width: 6 },
        { label: '이름', type: 'text', width: 16 },
        scoreCol,
        { label: '판정', type: 'text', width: 12 },
        { label: '비고', type: 'text', width: 24, wrap: true }
      ], rows: dataRows
    };

    var passLabel = r.kind === 'grades' ? r.bands[0].label + ' 등급' : r.passLabel;
    var failLabel = r.kind === 'grades' ? (r.failLabel + ' 이하') : r.failLabel;

    var judgeFirst = 5;                       /* 표 헤더 4행 → 데이터 5행부터 */
    var judgeLast = judgeFirst + n - 1;
    var sheet1 = {
      name: '판정표',
      previewName: '판정표',
      freeze: 4,
      /* 판정·점수 열에 실제 조건부 서식과 드롭다운을 건다 */
      conditionalFormats: [
        { sqref: 'D' + judgeFirst + ':D' + judgeLast, rules: [
          { type: 'cellIs', operator: 'equal', formulas: ['"' + (r.kind === 'grades' ? r.bands[0].label : r.passLabel) + '"'], dxfId: 0 },
          { type: 'cellIs', operator: 'equal', formulas: ['"' + r.failLabel + '"'], dxfId: 1 }
        ] },
        { sqref: 'C' + judgeFirst + ':C' + judgeLast, rules: [{ type: 'dataBar', color: 'FF638EC6' }] }
      ],
      dataValidations: [
        { type: 'list', sqref: 'D' + judgeFirst + ':D' + judgeLast,
          options: r.kind === 'grades' ? r.bands.map(function (b) { return b.label; }).concat([r.failLabel]) : [r.passLabel, r.failLabel],
          promptTitle: '판정', prompt: '보통은 수식이 자동으로 채웁니다. 직접 골라도 색이 함께 바뀝니다.' }
      ],
      blocks: [
        { t: 'title', text: p.title },
        { t: 'sub', text: '기준: ' + (r.sample || '') + ' · 점수를 바꾸면 판정이 자동으로 바뀝니다 · 단위: ' + (r.percent ? '%' : '점') },
        { t: 'space', h: 1 },
        table1,
        { t: 'heading', text: '집계 (수식으로 자동 계산)' },
        { t: 'table', header: true, totals: false, cols: [
          { label: '구분', type: 'text', width: 18 },
          { label: '인원', type: 'number', width: 12 }
        ], rows: [
          [{ v: '응시 인원', s: XF.text }, { f: 'COUNTA(C{first}:C{last})', v: stat.n }],
          [{ v: passLabel + ' 인원', s: XF.text }, { f: 'COUNTIF(D{first}:D{last},"' + (r.kind === 'grades' ? r.bands[0].label : r.passLabel) + '")', v: stat.pass }],
          [{ v: failLabel + ' 인원', s: XF.text }, { f: 'COUNTIF(D{first}:D{last},"' + (r.kind === 'grades' ? r.failLabel : r.failLabel) + '")', v: stat.fail }]
        ] },
        { t: 'space', h: 1 },
        { t: 'table', header: true, totals: false, cols: [
          { label: '통계', type: 'text', width: 18 },
          { label: '값', type: 'decimal', width: 12 }
        ], rows: [
          [{ v: (r.percent ? '평균 (%)' : '평균 점수'), s: XF.text }, { f: 'IFERROR(AVERAGE(C{first}:C{last}),"")', v: stat.avg === null ? undefined : (r.percent ? Math.round(stat.avg * 10000) / 10000 : Math.round(stat.avg * 10) / 10) }],
          [{ v: (r.percent ? '최고 (%)' : '최고 점수'), s: XF.text }, { f: 'IFERROR(MAX(C{first}:C{last}),"")', v: stat.max === null ? undefined : (r.percent ? stat.max : stat.max) }],
          [{ v: (r.percent ? '최저 (%)' : '최저 점수'), s: XF.text }, { f: 'IFERROR(MIN(C{first}:C{last}),"")', v: stat.min === null ? undefined : stat.min }],
          [{ v: '기준선', s: XF.text }, { v: r.percent ? r.threshold / 100 : r.threshold, s: XF.decimal }]
        ] },
        { t: 'space', h: 1 },
        { t: 'table', header: true, totals: false, cols: [
          { label: '비율', type: 'text', width: 18 },
          { label: '값', type: 'pct', width: 12, formula: 'IFERROR(COUNTIF(D{first}:D{last},"' + (r.kind === 'grades' ? r.bands[0].label : r.passLabel) + '")/COUNTA(C{first}:C{last}),"")', calc: function () { return stat.n ? stat.pass / stat.n : null; } }
        ], rows: [[{ v: (r.kind === 'grades' ? r.bands[0].label + ' 비율' : r.passLabel + '률'), s: XF.text }, '']] },
        { t: 'note', text: '판정 열은 =IF(점수>=기준,"' + r.passLabel + '","' + r.failLabel + '") 수식입니다. 점수를 고치면 판정·집계가 즉시 다시 계산됩니다.' }
      ]
    };

    var sheet2 = {
      name: '기준과 사용법',
      previewName: '기준과 사용법',
      blocks: [
        { t: 'title', text: '기준과 사용법' },
        { t: 'sub', text: '수식을 직접 확인할 수 있게 적어 두었습니다. 필요하면 기준만 바꿔도 됩니다.' },
        { t: 'space', h: 1 },
        { t: 'table', header: true, totals: false, cols: [
          { label: '항목', type: 'text', width: 16 },
          { label: '내용', type: 'text', width: 78, wrap: true }
        ], rows: [
          ['요청', p.raw],
          ['판정 기준', r.sample || ''],
          ['판정 수식', '= ' + judgmentFormula(r, 'C').replace(/\{r\}/g, '5')],
          ['집계 수식', '합격 인원 =COUNTIF(판정열,"' + (r.kind === 'grades' ? r.bands[0].label : r.passLabel) + '"), 평균 =AVERAGE(점수열), 응시 인원 =COUNTA(점수열)'],
          ['행 추가', '마지막 행의 판정 셀을 아래로 드래그하면 같은 수식이 복사됩니다. 집계 범위도 함께 넓혀 주세요.'],
          ['데이터 출처', p.ruleSource === '첨부 파일' ? '첨부하신 파일의 점수 열을 그대로 옮겼습니다.' : (p.ruleSource === '본문 명단' ? '요청 문장에 적어 주신 명단을 옮겼습니다.' : '데이터가 없어 빈 입력 양식으로 만들었습니다. 점수만 입력하면 됩니다.')]
        ] },
        { t: 'note', text: '이 파일의 숫자는 입력하신 값과 수식 계산 결과뿐입니다. 임의의 점수를 만들어 넣지 않았습니다.' }
      ]
    };

    return [sheet1, sheet2];
  }

  function promptExcelSheets(state) {
    if (state.filePlan && ATC.fileReport) {
      var fm = ATC.fileReport.models(state);
      return fm ? fm.excel : [];
    }
    if (state.prompt && state.prompt.excelPlan) return state.prompt.excelPlan.sheets;
    if (state.prompt && state.prompt.rule) return ruleExcelSheets(state);
    var b = promptBase(state), p = b.p;
    var rows = [];
    var sheet1 = {
      name: '요청 개요',
      previewName: '요청 개요',
      blocks: [
        { t: 'title', text: p.title },
        { t: 'sub', text: (b.company ? b.company + ' · ' : '') + b.dateLong + ' · 요청 기반 문서 (첨부 데이터 없음)' },
        { t: 'space', h: 1 },
        { t: 'table', header: false, totals: false, cols: [
          { label: '항목', type: 'text', width: 16 },
          { label: '내용', type: 'text', width: 62, wrap: true }
        ], rows: [
          ['요청 원문', p.raw],
          ['주제', p.topic],
          ['문서 종류', b.docsLabel],
          ['기간', p.weeks + '주 (' + p.schedule[0].start + ' ~ ' + p.schedule[p.schedule.length - 1].end + ')'],
          ['대상', p.audience.label],
          ['성격', p.kindLabel + ' · 템플릿 기반']
        ] },
        { t: 'note', text: '첨부 데이터가 없어 매출·실적 같은 수치는 넣지 않았습니다. 성과 지표의 목표·실적 칸을 채우면 달성률이 자동 계산됩니다.' }
      ]
    };

    var scheduleRows = p.schedule.map(function (r) {
      return [String(r.no), r.phase, r.task, r.owner, r.start, r.end, r.days, ''];
    });
    var sheet2 = {
      name: '추진 일정',
      previewName: '추진 일정',
      blocks: [
        { t: 'title', text: '추진 일정 (WBS)' },
        { t: 'sub', text: '기준일 ' + C.fmtDate(new Date()) + ' · 주말 제외 영업일 · 단위: 일' },
        { t: 'space', h: 1 },
        { t: 'table', header: true, autofilter: true, totals: true, totalLabel: '기간 합계', cols: [
          { label: 'No', type: 'text', width: 6 },
          { label: '단계', type: 'text', width: 16 },
          { label: '과제', type: 'text', width: 46, wrap: true },
          { label: '담당', type: 'text', width: 14 },
          { label: '시작일', type: 'date', width: 12 },
          { label: '종료일', type: 'date', width: 12 },
          { label: '기간(일)', type: 'number', width: 10 },
          { label: '진행률', type: 'pct', width: 10 }
        ], rows: scheduleRows },
        { t: 'note', text: '진행률 칸에 0~1 사이 값을 넣으면 표시 형식이 %로 바뀝니다.' }
      ]
    };

    var checkRows = p.checklist.map(function (c) {
      return [String(c.no), c.task, c.owner, c.due, 0];
    });
    var sheet3 = {
      name: '체크리스트',
      previewName: '체크리스트',
      blocks: [
        { t: 'title', text: '실행 체크리스트' },
        { t: 'sub', text: '완료 열에 1을 넣으면 아래 합계가 올라갑니다.' },
        { t: 'space', h: 1 },
        { t: 'table', header: true, autofilter: true, totals: true, totalLabel: '완료 합계', cols: [
          { label: 'No', type: 'text', width: 6 },
          { label: '항목', type: 'text', width: 52, wrap: true },
          { label: '담당', type: 'text', width: 14 },
          { label: '기한', type: 'text', width: 12 },
          { label: '완료(1/0)', type: 'number', width: 10 }
        ], rows: checkRows }
      ]
    };

    var kpiRows = p.kpis.map(function (k, i) {
      return [String(i + 1), k.name, '', '', '', k.method];
    });
    var sheet4 = {
      name: 'KPI 트래킹',
      previewName: 'KPI 트래킹',
      blocks: [
        { t: 'title', text: '성과 지표 (KPI)' },
        { t: 'sub', text: '목표·실적을 입력하면 달성률이 자동 계산됩니다 · 수치는 첨부 데이터가 없어 비워 두었습니다' },
        { t: 'space', h: 1 },
        { t: 'table', header: true, autofilter: true, totals: false, cols: [
          { label: 'No', type: 'text', width: 6 },
          { label: '지표', type: 'text', width: 24 },
          { label: '목표', type: 'number', width: 12 },
          { label: '실적', type: 'number', width: 12 },
          { label: '달성률', type: 'pct', width: 12, formula: 'IFERROR(D{r}/C{r},"")', calc: function (r) { return (r[2] && r[3]) ? Number(r[3]) / Number(r[2]) : null; } },
          { label: '측정 방법', type: 'text', width: 34, wrap: true }
        ], rows: kpiRows },
        { t: 'note', text: '목표가 비어 있으면 달성률은 빈칸으로 남습니다(IFERROR). 숫자를 지어내지 않습니다.' }
      ]
    };

    return [sheet1, sheet2, sheet3, sheet4];
  }

  function promptDocModel(state) {
    if (state.filePlan && ATC.fileReport) {
      return state.filePlan.mode === 'data'
        ? ATC.fileReport.dataWordModel(state.filePlan)
        : ATC.fileReport.docWordModel(state.filePlan);
    }
    var b = promptBase(state), p = b.p;
    var sections = [{
      heading: '요청과 해석',
      lead: '요청하신 내용을 이렇게 정리했습니다. 범위나 기간이 다르면 말씀해 주세요.',
      table: {
        cols: ['항목', '내용'],
        rows: [['요청 원문', p.raw], ['주제', p.topic], ['문서', b.docsLabel], ['기간', p.weeks + '주'], ['대상', p.audience.label]],
        weights: [1, 5], aligns: ['left', 'left'], size: 9
      },
      note: '첨부 데이터가 없으므로 매출·실적 같은 수치는 쓰지 않았습니다.'
    }];
    if (p.rule) {
      sections.push({
        heading: '판정 기준',
        lead: '기준을 엑셀 수식으로 넣었습니다. 점수만 고치면 판정과 집계가 바로 따라옵니다.',
        table: {
          cols: ['항목', '내용'],
          rows: [
            ['기준', p.rule.sample || ''],
            ['판정 수식', '=IF(' + (p.rule.percent ? '달성률' : '점수') + '>= ' + (p.rule.percent ? p.rule.threshold / 100 : p.rule.threshold) + ', "' + p.rule.passLabel + '", "' + p.rule.failLabel + '")'],
            ['집계', '합격 인원 COUNTIF · 평균 AVERAGE · 응시 인원 COUNTA'],
            ['대상', p.rule.scoreHeader]
          ],
          weights: [1.2, 5], aligns: ['left', 'left'], size: 9
        },
        note: '엑셀 「판정표」 시트에 실제 수식으로 들어가 있습니다.'
      });
    }
    p.sections.forEach(function (sec) {
      if (sec.heading === '추진 일정') {
        sections.push({
          heading: '성과 지표 (KPI)',
          lead: '목표값은 비워 두었습니다. 확인되는 대로 채우면 달성률을 계산할 수 있습니다.',
          table: {
            cols: ['지표', '목표', '실적', '측정 방법'],
            rows: p.kpis.map(function (k) { return [k.name, '입력 필요', '입력 필요', k.method]; }),
            weights: [2, 1.2, 1.2, 3], aligns: ['left', 'right', 'right', 'left'], size: 8.5
          }
        });
      }
      sections.push(sec);
    });
    sections.push({
      heading: '다음 단계',
      bullets: [
        '이 문서의 범위·일정·담당을 확인해 주세요.',
        '확인된 내용을 기준으로 승인하면 담당·기한이 확정됩니다.',
        '성과 지표의 목표값을 정하면 엑셀에서 달성률이 자동 계산됩니다.'
      ]
    });

    return {
      title: p.title,
      subtitle: (b.company ? b.company + ' · ' : '') + b.dateLong + ' · 요청 기반 초안',
      typeLabel: p.kindLabel,
      company: b.company,
      date: b.dateLong,
      lead: '「' + p.topic + '」 건으로 ' + b.docsLabel + ' 문서를 만들었습니다. 확인된 내용만 담았고, 수치는 비워 두었습니다.',
      kpis: [
        { label: '요청 문서', value: p.docs.length + '종', note: b.docsLabel },
        { label: '기간', value: p.weeks + '주', note: p.schedule[0].start + ' ~ ' + p.schedule[p.schedule.length - 1].end },
        { label: '대상', value: p.audience.label, note: '보고 대상' },
        { label: '수치', value: '미입력', note: '데이터 없음 · 임의 수치 없음' }
      ],
      meta: { author: b.author, department: (state.profile.department || ''), docNo: 'ATC-' + C.fmtDate(new Date()).replace(/-/g, '') + '-01', distribute: '내부', version: 'v1.0' },
      sections: sections,
      actions: p.checklist.slice(0, 8).map(function (c) { return { task: c.task, owner: c.owner, due: c.due, status: '대기' }; }),
      sources: ['요청: "' + p.raw + '"', '작성: AI TEAM COMMAND · 프롬프트 기반 템플릿', '첨부 데이터 없음 — 수치는 담당자 입력'],
      footer: '수치와 기한은 담당자 확인 뒤 확정합니다. 외부 발송 전 최종 확인.'
    };
  }

  function promptPptModel(state) {
    if (state.filePlan && ATC.fileReport) {
      return state.filePlan.mode === 'data'
        ? ATC.fileReport.dataPptModel(state.filePlan)
        : ATC.fileReport.docPptModel(state.filePlan);
    }
    var b = promptBase(state), p = b.p;
    var tableSections = [];
    p.sections.forEach(function (sec) {
      if (sec.table && sec.table.rows && sec.table.rows.length) {
        tableSections.push({
          heading: sec.heading,
          takeaway: sec.heading + ' — ' + sec.table.rows.length + '개 항목',
          lead: sec.lead || '',
          table: sec.table
        });
      } else if (sec.bullets && sec.bullets.length) {
        tableSections.push({ heading: sec.heading, takeaway: sec.heading, lead: sec.lead || '', bullets: sec.bullets });
      }
    });
    return {
      title: p.title,
      subtitle: (b.company ? b.company + ' · ' : '') + b.dateLong,
      lead: '「' + p.topic + '」 요청을 ' + p.weeks + '주 일정으로 정리했습니다. 확인된 내용만 담았고, 수치는 비워 두었습니다.',
      typeLabel: p.kindLabel,
      summaryTitle: '요청 요약',
      kpis: [
        { label: '문서', value: p.docs.length + '종', note: b.docsLabel },
        { label: '기간', value: p.weeks + '주', note: '영업일 기준' },
        { label: '대상', value: p.audience.label, note: '' },
        { label: '수치', value: '미입력', note: '임의 수치 없음' }
      ],
      summaryPoints: [
        '주제: ' + p.topic,
        '범위: ' + (p.kindLabel) + ' · ' + p.audience.label + ' 보고',
        '다음 단계: 범위·일정 확인 후 승인'
      ],
      sections: tableSections,
      actions: p.checklist.slice(0, 8).map(function (c) { return { task: c.task, owner: c.owner, due: c.due, status: '대기' }; }),
      meta: { author: b.author },
      date: b.dateLong,
      sourceLabel: '자연어 요청',
      footer: 'AI TEAM COMMAND · 요청 기반 문서'
    };
  }

  /* ======================================================================
     범용 분석(모든 업무) · 문서 요약 · 사진 — Word · Excel · PPT · 메일
     올라온 파일의 실제 열 이름과 용어를 그대로 쓴다. 부서 틀에 맞추지 않는다.
     ====================================================================== */
  function imagesOf(state) {
    var note = (state.photoNote || '').trim();
    return (state.images || []).map(function (img, i) {
      return Object.assign({}, img, { caption: i === 0 ? note : (img.caption || '') });
    });
  }

  function withPhotos(model, state) {
    if (!model) return model;
    var imgs = imagesOf(state);
    if (imgs.length) {
      model.images = imgs;
      model.photoNote = (state.photoNote || '').trim();
    }
    return model;
  }

  var TYPE_LABEL = { text: '글자', number: '숫자', date: '날짜' };

  function fmtCellNum(v) {
    if (v === null || v === undefined || v === '') return '—';
    if (typeof v !== 'number' || !isFinite(v)) return String(v);
    return Math.abs(v) >= 100000 ? C.fmtCompact(v) : C.fmtNum(v, Math.abs(v) % 1 ? 1 : 0);
  }

  function genericBase(state) {
    var g = state.generic || {};
    var today = (state.metrics && state.metrics.meta && state.metrics.meta.asOf) || C.fmtDate(new Date());
    return {
      g: g,
      company: state.profile.company || '',
      dateIso: today,
      dateLong: C.fmtKoreanDate(new Date(today + 'T09:00:00')),
      sourceLabel: state.dataLabel || (g.main ? g.main.name : '업로드 파일'),
      author: state.profile.author || ''
    };
  }

  function genericDocModel(state) {
    var b = genericBase(state), g = b.g;
    if (!g) return null;
    var dim = g.dim ? g.dim.name : '항목';
    var measures = g.measures || [];
    var m0 = measures[0];
    var main = g.main || { columns: [], headers: [], rowCount: 0 };

    var colRows = main.columns.slice(0, 14).map(function (c) {
      return [c.name, TYPE_LABEL[c.type] || c.type, C.fmtNum(c.count),
        c.type === 'number' ? fmtCellNum(c.sum) + ' / ' + fmtCellNum(c.avg) : (c.top ? '최다 ' + c.top.value : '—'),
        c.missing ? C.fmtNum(c.missing) : '0'];
    });

    var groupRows = (g.group ? g.group.rows : []).slice(0, 12).map(function (r) {
      var row = [r.name];
      measures.forEach(function (m) { row.push(fmtCellNum(r.sums[m.name])); });
      row.push(C.fmtPct(r.share || 0, 1));
      row.push(C.fmtNum(r.count));
      return row;
    });

    var insightRows = g.insights.map(function (x) {
      return [x.short || x.title, x.title, x.evidence && x.evidence[0] ? x.evidence[0].text : ''];
    });

    var sections = [{
      heading: '데이터 개요 — ' + (g.main ? g.main.name : ''),
      lead: '표 ' + g.profiles.length + '개 · ' + C.fmtNum(g.rows) + '행을 읽었습니다. 열 이름은 파일에 적힌 그대로입니다.',
      table: {
        cols: ['열 이름', '형식', '값', m0 ? '합계 / 평균' : '대표 값', '빈 칸'],
        rows: colRows,
        weights: [3.2, 1.2, 1.2, 2.6, 1.1],
        aligns: ['left', 'left', 'right', 'right', 'right'],
        size: 8.5
      },
      note: '자료: ' + b.sourceLabel + ' · 기준일 ' + b.dateIso
    }];

    if (g.dim && g.group && groupRows.length) {
      sections.push({
        heading: '「' + dim + '」별 ' + measures.map(function (m) { return '「' + m.name + '」'; }).join('·') + ' 집계',
        lead: '「' + dim + '」 ' + g.group.rows.length + '가지로 나눠 합계와 비중을 계산했습니다. 1위는 「' + g.group.rows[0].name + '」입니다.',
        table: {
          cols: [dim].concat(measures.map(function (m) { return m.name + ' 합계'; })).concat(['비중', '건수']),
          rows: groupRows,
          weights: [2.2].concat(measures.map(function () { return 2; })).concat([1.2, 1]),
          aligns: ['left'].concat(measures.map(function () { return 'right'; })).concat(['right', 'right']),
          size: 8.5
        },
        note: '비중 = 해당 ' + dim + ' 합계 ÷ 전체 합계'
      });
    }

    if (g.trend && g.trend.series.length > 1) {
      var rows = g.trend.series.slice(-12).map(function (x) { return [x.label, Math.round(x.value)]; });
      sections.push({
        heading: '「' + g.dateCol.name + '」별 추이',
        lead: '가장 최근 구간은 「' + g.trend.latest.label + '」 ' + ATC.generic.compact2(g.trend.latest.value) + '입니다.',
        table: { cols: [g.dateCol.name, m0 ? m0.name + ' 합계' : '합계'], rows: rows, weights: [2, 2], aligns: ['left', 'right'], size: 8.5 },
        note: '합계 기준 · 값이 없는 구간은 표시하지 않았습니다'
      });
    }

    sections.push({
      heading: '확인할 점',
      lead: g.insights.length ? '표에서 찾은 점 ' + g.insights.length + '가지입니다. 각 항목의 근거는 계산식으로 확인할 수 있습니다.' : '눈에 띄는 이상치는 없습니다.',
      table: {
        cols: ['구분', '내용', '근거'],
        rows: insightRows,
        weights: [3.4, 4, 3],
        aligns: ['left', 'left', 'left'],
        size: 8
      }
    });

    if ((state.docs || []).length) {
      var docsWithText = state.docs.filter(function (d) { return (d.paragraphs || []).length; });
      if (docsWithText.length) {
        var dRows = [];
        docsWithText.forEach(function (d) {
          (d.summary && d.summary.length ? d.summary : (d.paragraphs || []).slice(0, 2).map(function (p) { return p.text; })).slice(0, 2).forEach(function (t) {
            dRows.push([d.name || '문서', C.truncate(t, 90)]);
          });
        });
        sections.push({
          heading: '함께 올린 문서',
          lead: '같은 파일에 들어 있던 글 내용입니다. 표 수치와 함께 보시면 맥락이 이어집니다.',
          table: { cols: ['문서', '핵심 문장'], rows: dRows, weights: [1.6, 8], aligns: ['left', 'left'], size: 8.5 }
        });
      }
    }

    var proposals = state.proposals || [];
    var decisions = proposals.map(function (p) {
      var opt = p.options.filter(function (o) { return o.id === (p.selected || p.recommend); })[0];
      return [p.title.replace(/\?$/, ''), p.status === 'approved' ? '승인 · ' + (opt ? opt.name : '') : '미승인 (추천 ' + p.recommend + '안)', p.ownerName || p.owner, opt ? opt.when : '—', opt && opt.impact && opt.impact.amount ? short(opt.impact.amount) : (opt && opt.impact ? opt.impact.label : '—')];
    });
    if (decisions.length) {
      sections.push({
        heading: '오늘 결정할 일',
        lead: '확인이 필요한 점마다 두 가지 안을 준비했습니다. 고른 안만 담당·기한이 붙어 실행됩니다.',
        table: { cols: ['결정할 일', '상태', '담당', '기한', '효과'], rows: decisions, weights: [4.6, 2.4, 1.5, 1.5, 1.6], aligns: ['left', 'left', 'left', 'left', 'right'], size: 8 }
      });
    }

    return withPhotos({
      title: g.title,
      subtitle: b.company + ' · ' + b.dateLong + ' · ' + b.sourceLabel,
      typeLabel: '업무 분석',
      company: b.company,
      date: b.dateLong,
      lead: (m0 ? '「' + m0.name + '」 합계 ' + fmtCellNum(m0.sum) + ', 평균 ' + fmtCellNum(m0.avg) + '. ' : '') +
        (g.dim && g.group ? '「' + dim + '」 ' + g.group.rows.length + '가지 중 「' + g.group.rows[0].name + '」이 ' + C.fmtPct(g.group.rows[0].share || 0, 1) + '로 가장 큽니다. ' : '') +
        '확인이 필요한 점 ' + g.insights.length + '가지를 정리했습니다.',
      kpis: g.kpis,
      meta: { author: b.author, department: state.profile.department || '', docNo: 'ATC-' + b.dateIso.replace(/-/g, '') + '-01', distribute: '내부 보고', version: 'v1.0' },
      sections: sections,
      actions: tasksOf(state).slice(0, 10).map(function (t) { return { task: t.task, owner: t.owner || '—', due: t.due || '—', status: t.status || '대기' }; }),
      sources: [
        '데이터: ' + b.sourceLabel + ' (표 ' + g.profiles.length + '개 · 행 ' + C.fmtNum(g.rows) + '개)',
        '계산: 합계·평균·최소·최대·비중·사분위 이상치 — 모두 올린 표에서 직접 계산',
        '빈 칸·음수·중복은 별도로 세어 확인할 점에 적었습니다'
      ],
      footer: '외부 발송 전 담당자 최종 확인.'
    }, state);
  }

  function genericPptModel(state) {
    var b = genericBase(state), g = b.g;
    if (!g) return null;
    var dim = g.dim ? g.dim.name : '항목';
    var measures = g.measures || [];
    var main = g.main || { columns: [] };

    var sections = [{
      heading: '데이터 개요',
      takeaway: main.columns.length + '개 열 · ' + C.fmtNum(g.rows) + '행',
      lead: '파일에 적힌 열 이름을 그대로 읽었습니다.',
      table: {
        cols: ['열 이름', '형식', '값', '빈 칸'],
        rows: main.columns.slice(0, 7).map(function (c) {
          return [c.name, TYPE_LABEL[c.type] || c.type, c.type === 'number' ? fmtCellNum(c.sum) : (c.top ? c.top.value : '—'), String(c.missing || 0)];
        }),
        weights: [3.4, 1.2, 3, 1], aligns: ['l', 'l', 'r', 'r']
      },
      foot: '합계는 숫자 열에만 계산했습니다.'
    }];

    if (g.dim && g.group) {
      sections.push({
        heading: '「' + dim + '」별 집계',
        takeaway: dim + ' ' + g.group.rows.length + '가지 — 1위 「' + g.group.rows[0].name + '」 ' + C.fmtPct(g.group.rows[0].share || 0, 1),
        lead: measures.map(function (m) { return '「' + m.name + '」'; }).join('·') + ' 합계와 비중입니다.',
        table: {
          cols: [dim].concat(measures.map(function (m) { return m.name; })).concat(['비중']),
          rows: g.group.rows.slice(0, 7).map(function (r) {
            return [r.name].concat(measures.map(function (m) { return fmtCellNum(r.sums[m.name]); })).concat([C.fmtPct(r.share || 0, 1)]);
          }),
          weights: [2.4].concat(measures.map(function () { return 2; })).concat([1.2]),
          aligns: ['l'].concat(measures.map(function () { return 'r'; })).concat(['r'])
        },
        foot: '비중 = 해당 ' + dim + ' 합계 ÷ 전체 합계'
      });
    }

    sections.push({
      heading: '확인할 점',
      takeaway: g.insights.length + '가지 — ' + (g.insights.filter(function (x) { return x.severity === 'high'; }).length) + '가지가 우선',
      bullets: g.insights.slice(0, 4).map(function (x) { return x.title; }),
      lead: '표에서 계산한 결과입니다.'
    });

    return withPhotos({
      title: g.title,
      subtitle: b.company + ' · ' + b.dateLong + ' · ' + b.sourceLabel,
      lead: (measures[0] ? '「' + measures[0].name + '」 합계 ' + fmtCellNum(measures[0].sum) + '. ' : '') + '확인이 필요한 점 ' + g.insights.length + '가지.',
      typeLabel: '업무 분석',
      summaryTitle: '오늘의 결론',
      kpis: g.kpis.slice(0, 4),
      summaryPoints: g.done.slice(0, 3),
      sections: sections,
      actions: tasksOf(state).slice(0, 9).map(function (t) { return { task: t.task, owner: t.owner || '—', due: t.due || '—', status: t.status || '대기' }; }),
      meta: { author: b.author },
      date: b.dateLong,
      sourceLabel: b.sourceLabel,
      footer: 'AI TEAM COMMAND · 업무 분석',
      state: state,
      ab: (state.proposals || [])[0] || null
    }, state);
  }

  /* ------------------------------------------------------------ 시트 계산 */
  function blockHeight(b) {
    if (!b) return 0;
    if (b.t === 'space') return b.h || 1;
    if (b.t === 'kpi') return 2;
    if (b.t === 'grid') return (b.rows || []).length;
    if (b.t === 'table') return (b.header === false ? 0 : 1) + (b.rows || []).length + (b.totals ? 1 : 0);
    return 1;
  }
  function rowsBefore(blocks, idx) {
    var r = 0;
    for (var i = 0; i < idx; i++) r += blockHeight(blocks[i]);
    return r;
  }

  function genericExcelSheets(state) {
    var b = genericBase(state), g = b.g;
    if (!g) return { sheets: [], charts: [], pictures: [], pivots: [] };
    var dim = g.dim ? g.dim.name : '항목';
    var measures = g.measures || [];
    var m0 = measures[0] || null;
    var main = g.main || { columns: [], headers: [], rows: [] };
    var group = g.group;
    var groupRows = group ? group.rows : [];
    var L = ATC.xlsx.colLetter;

    /* ---------------------------------------------------- 1) 1페이지 요약 */
    var kpiItems = g.kpis.map(function (k) { return { label: k.label + (k.note ? ' · ' + k.note : ''), value: k.value + (k.unit || '') }; });
    var insightRows = g.insights.map(function (x, i) { return [String(i + 1), x.short || '', x.title, x.evidence && x.evidence[0] ? x.evidence[0].text : '']; });
    var sheet1 = {
      name: '1페이지 요약',
      previewName: '1페이지 요약',
      blocks: [
        { t: 'title', text: g.title },
        { t: 'sub', text: b.company + ' · ' + b.dateLong + ' · 원본: ' + b.sourceLabel + ' · 행 ' + C.fmtNum(g.rows) + '개' },
        { t: 'space', h: 1 },
        { t: 'kpi', items: kpiItems },
        { t: 'space', h: 1 },
        { t: 'heading', text: '확인할 점' },
        {
          t: 'table', header: true, autofilter: false, totals: false, cols: [
            { label: 'No', type: 'text', width: 6 },
            { label: '구분', type: 'text', width: 30, wrap: true },
            { label: '내용', type: 'text', width: 52, wrap: true },
            { label: '근거', type: 'text', width: 40, wrap: true }
          ], rows: insightRows
        },
        { t: 'note', text: '모든 수치는 업로드한 표에서 직접 계산했습니다. 데이터에 없는 값은 비워 두었습니다.' }
      ]
    };

    /* ------------------------------------------- 2) 항목별 집계 (표 + 피벗) */
    var gCols = [{ label: dim, type: 'text', width: 22 }];
    measures.forEach(function (m) { gCols.push({ label: m.name + ' 합계', type: 'number', width: 16 }); });
    measures.forEach(function (m) { gCols.push({ label: m.name + ' 평균', type: 'decimal', width: 14 }); });
    gCols.push({ label: '비중', type: 'pct', width: 10 });
    gCols.push({ label: '건수', type: 'number', width: 10 });
    var gRows = groupRows.map(function (r) {
      var row = [r.name];
      measures.forEach(function (m) { row.push(Math.round(r.sums[m.name] * 100) / 100); });
      measures.forEach(function (m) { row.push(r.avgs[m.name] === null || r.avgs[m.name] === undefined ? '' : Math.round(r.avgs[m.name] * 100) / 100); });
      row.push(r.share === null || r.share === undefined ? '' : r.share);
      row.push(r.count);
      return row;
    });
    var groupBlocks = [
      { t: 'title', text: '「' + dim + '」별 집계' },
      { t: 'sub', text: dim + ' ' + groupRows.length + '가지 · 비중 = 해당 합계 ÷ 전체 합계 · 합계 행은 =SUBTOTAL' },
      { t: 'space', h: 1 },
      { t: 'table', header: true, autofilter: true, totals: true, totalLabel: '합계', cols: gCols, rows: gRows },
      { t: 'note', text: '값을 고치면 합계 행이 다시 계산됩니다. 오른쪽 차트도 같은 범위를 봅니다.' }
    ];
    var groupHeadRow = rowsBefore(groupBlocks, 3) + 1;      /* 표 헤더 행 (1-based) */
    var groupFirst = groupHeadRow + 1;
    var groupLast = groupHeadRow + gRows.length;
    var aggSheet = {
      name: '항목별 집계',
      previewName: '항목별 집계',
      conditionalFormats: measures.length ? [{
        sqref: 'B' + groupFirst + ':B' + groupLast,
        rules: [{ type: 'dataBar', color: 'FF638EC6' }]
      }] : [],
      blocks: groupBlocks
    };

    /* ------------------------------------------------------- 3) 피벗 분석 */
    var srcName = '원본 데이터';
    var srcCols = main.headers.map(function (h, i) {
      var c = main.columns[i] || { type: 'text' };
      return { label: h, type: c.type === 'number' ? 'number' : 'text', width: Math.min(26, Math.max(10, String(h).length * 2 + 2)) };
    });
    var srcBlocks = [
      { t: 'title', text: '원본 데이터 (' + b.sourceLabel + ')' },
      { t: 'sub', text: '올린 파일의 표를 그대로 옮겼습니다 · ' + C.fmtNum(main.rowCount) + '행' + (main.rowCount > 500 ? ' 중 앞 500행' : '') + ' · 이 범위가 피벗·차트의 원본입니다' },
      { t: 'space', h: 1 },
      { t: 'table', header: true, autofilter: false, totals: false, cols: srcCols, rows: srcRowsOf(main) },
      { t: 'note', text: '값을 바꾼 뒤 피벗 테이블에서 마우스 오른쪽 → 새로 고침을 누르면 집계가 다시 계산됩니다.' }
    ];
    var srcHeadRow = rowsBefore(srcBlocks, 3) + 1;
    var srcRef = 'A' + srcHeadRow + ':' + L(Math.max(0, srcCols.length - 1)) + (srcHeadRow + main.rows.length);

    var pivots = [], pivotSheet = null;
    if (dim && m0 && groupRows.length) {
      var pivotSpec = {
        name: 'Pivot_' + String(dim).replace(/[^A-Za-z0-9가-힣]/g, '').slice(0, 12),
        mark: 'pivot1',
        sheetIndex: 0,                 /* 아래에서 실제 인덱스로 바꾼다 */
        style: 'PivotStyleMedium9',
        source: { sheet: srcName, ref: srcRef, headers: main.headers.slice(), rows: main.rows.slice(0, 500), types: srcCols.map(function (c) { return c.type; }) },
        rowFields: [dim],
        colFields: [],
        values: measures.slice(0, 2).map(function (m) { return { field: m.name, fn: 'sum', caption: m.name + ' 합계' }; })
      };
      var calc = ATC.pivot.compute(pivotSpec);
      var pivotRows = [calc.header].concat(calc.body).concat([calc.total]);
      pivotSheet = {
        name: '피벗 분석',
        previewName: '피벗 분석',
        blocks: [
          { t: 'title', text: '「' + dim + '」 피벗 테이블' },
          { t: 'sub', text: '엑셀 피벗 테이블입니다. 열면 원본 데이터 기준으로 자동 새로 고침됩니다 · 값: ' + measures.slice(0, 2).map(function (m) { return m.name; }).join(', ') },
          { t: 'space', h: 1 },
          { t: 'grid', mark: 'pivot1', rows: pivotRows, headerRows: 1, totalRow: true, types: calc.colTypes, widths: [18].concat(calc.header.slice(1).map(function () { return 15; })) },
          { t: 'note', text: '셀을 누르면 오른쪽에 피벗 필드 목록이 보입니다. 행·값을 바꿔 다른 각도로 볼 수 있습니다.' }
        ]
      };
      pivots.push(pivotSpec);
    }

    /* ---------------------------------------------------- 4) 열별 통계 */
    var statRows = main.columns.map(function (c) {
      return [c.name, TYPE_LABEL[c.type] || c.type, C.fmtNum(c.count), C.fmtNum(c.missing), C.fmtNum(c.distinct),
        c.type === 'number' ? Math.round(c.sum * 100) / 100 : '', c.type === 'number' ? Math.round((c.avg || 0) * 100) / 100 : '',
        c.type === 'number' ? c.min : '', c.type === 'number' ? c.max : '', (c.type === 'text' && c.top) ? c.top.value : ''];
    });
    var sheetStats = {
      name: '열별 통계',
      previewName: '열별 통계',
      blocks: [
        { t: 'title', text: '열별 통계' },
        { t: 'sub', text: '형식은 값으로 자동 판별했습니다 · 빈 칸·고유값은 데이터 품질 점검용' },
        { t: 'space', h: 1 },
        {
          t: 'table', header: true, autofilter: true, totals: false, cols: [
            { label: '열 이름', type: 'text', width: 22 },
            { label: '형식', type: 'text', width: 8 },
            { label: '값', type: 'number', width: 8 },
            { label: '빈 칸', type: 'number', width: 8 },
            { label: '고유값', type: 'number', width: 9 },
            { label: '합계', type: 'number', width: 15 },
            { label: '평균', type: 'decimal', width: 13 },
            { label: '최소', type: 'number', width: 12 },
            { label: '최대', type: 'number', width: 13 },
            { label: '최다 값', type: 'text', width: 20, wrap: true }
          ], rows: statRows
        },
        { t: 'note', text: '번호·코드처럼 값이 모두 다른 열은 합계에서 뺐습니다(합계가 의미 없음).' }
      ]
    };

    /* ---------------------------------------------------- 5) 대시보드 */
    var sumRow = srcHeadRow + 1;
    var sumEnd = srcHeadRow + Math.min(main.rows.length, 500);
    var measureCols = main.columns.map(function (c, i) { return { c: c, letter: L(i) }; })
      .filter(function (x) { return x.c.type === 'number' && !x.c.isId; });
    var dashBlocks = [
      { t: 'title', text: '대시보드 — ' + b.sourceLabel },
      { t: 'sub', text: b.company + ' · ' + b.dateLong + ' · 원본 ' + C.fmtNum(main.rowCount) + '행에서 계산' },
      { t: 'space', h: 1 },
      { t: 'kpi', items: g.kpis.slice(0, 4).map(function (k) { return { label: k.label, value: k.value + (k.unit || '') }; }) },
      { t: 'space', h: 1 },
      { t: 'heading', text: '원본에서 자동 계산되는 수식' }
    ];
    if (measureCols.length) {
      var fRows = measureCols.slice(0, 3).map(function (mc) {
        var rng = "'" + srcName + "'!" + mc.letter + sumRow + ':' + mc.letter + sumEnd;
        return [
          { v: mc.c.name + ' 합계', s: XF.text }, { f: 'SUM(' + rng + ')', v: Math.round(mc.c.sum * 100) / 100 },
          { v: mc.c.name + ' 평균', s: XF.text }, { f: 'IFERROR(AVERAGE(' + rng + '),0)', v: Math.round((mc.c.avg || 0) * 100) / 100 },
          { v: mc.c.name + ' 최대', s: XF.text }, { f: 'MAX(' + rng + ')', v: mc.c.max }
        ];
      });
      dashBlocks.push({
        t: 'table', header: true, totals: false, cols: [
          { label: '지표', type: 'text', width: 18 }, { label: '합계', type: 'number', width: 16 },
          { label: '지표', type: 'text', width: 18 }, { label: '평균', type: 'decimal', width: 14 },
          { label: '지표', type: 'text', width: 18 }, { label: '최대', type: 'number', width: 16 }
        ], rows: fRows
      });
    }
    dashBlocks.push({ t: 'note', text: '수식은 원본 데이터 시트를 직접 가리킵니다. 원본을 고치면 이 칸이 다시 계산됩니다.' });
    var dashSheet = { name: '대시보드', previewName: '대시보드', blocks: dashBlocks };

    var sheets = [sheet1, aggSheet];
    sheets.push(pivotSheet || { name: '피벗 분석', previewName: '피벗 분석', blocks: [{ t: 'title', text: '피벗 분석' }, { t: 'note', text: '기준 열(글자)과 숫자 열이 있어야 피벗을 만들 수 있습니다.' }] });
    sheets.push(sheetStats, { name: srcName, previewName: '원본 데이터', tables: [{ seed: 'Data', ref: srcRef, columns: srcCols.map(function (c) { return { name: c.label }; }) }], blocks: srcBlocks }, dashSheet);
    var pivotIdx = 2;
    if (pivots.length) pivots[0].sheetIndex = pivotIdx;
    var dashIdx = sheets.length - 1;

    /* 사진 */
    var pics = [];
    var imgs = imagesOf(state);
    if (imgs.length) {
      var pIdx = sheets.length;
      imgs.slice(0, 6).forEach(function (img, i) {
        pics.push({
          sheetIndex: pIdx, name: img.name || ('사진 ' + (i + 1)), bytes: img.bytes, ext: img.ext,
          anchor: { from: { col: 0, row: 4 + i * 21 }, to: { col: 6, row: 23 + i * 21 } }
        });
      });
      sheets.push({
        name: '사진', previewName: '사진',
        blocks: [
          { t: 'title', text: '첨부 사진' },
          { t: 'sub', text: (state.photoNote || '') || '올린 사진 ' + imgs.length + '장' },
          { t: 'space', h: 1 },
          { t: 'note', text: imgs.map(function (i) { return i.name + ' (' + i.width + '×' + i.height + ')'; }).join(' · ') }
        ]
      });
    }

    /* 차트 — 대시보드에서 항목별 집계 표를 본다 */
    var charts = [];
    if (groupRows.length && m0) {
      charts.push({
        sheetIndex: dashIdx, sourceSheet: '항목별 집계', type: 'col',
        title: '「' + dim + '」별 ' + m0.name,
        catCol: 'A', cats: groupRows.map(function (r) { return r.name; }),
        series: [{ name: m0.name, col: 'B', values: gRows.map(function (r) { return r[1]; }), color: '2F5BD7' }],
        firstRow: groupFirst, lastRow: groupLast,
        anchor: { from: { col: 0, row: 10 }, to: { col: 8, row: 31 } },
        legend: 'none', dataLabels: true
      });
      charts.push({
        sheetIndex: dashIdx, sourceSheet: '항목별 집계', type: 'pie',
        title: '「' + dim + '」 비중',
        catCol: 'A', cats: groupRows.map(function (r) { return r.name; }),
        series: [{ name: m0.name, col: 'B', values: gRows.map(function (r) { return r[1]; }) }],
        firstRow: groupFirst, lastRow: groupLast,
        anchor: { from: { col: 9, row: 10 }, to: { col: 16, row: 31 } },
        dataLabels: true
      });
    }

    return { sheets: sheets, charts: charts, pictures: pics, pivots: pivots };
  }

  function srcRowsOf(main) {
    return main.rows.slice(0, 500).map(function (r) {
      return main.headers.map(function (_, i) { return r[i] === undefined ? '' : r[i]; });
    });
  }

  /* ------------------------------------------------------------ 문서 모드 */
  function docBase(state) {
    var d = state.doc || {};
    var today = (state.metrics && state.metrics.meta && state.metrics.meta.asOf) || C.fmtDate(new Date());
    return {
      d: d,
      company: state.profile.company || '',
      dateIso: today,
      dateLong: C.fmtKoreanDate(new Date(today + 'T09:00:00')),
      sourceLabel: state.dataLabel || (d.main ? d.main.name : '문서'),
      author: state.profile.author || ''
    };
  }

  function docDocModel(state) {
    var b = docBase(state), d = b.d;
    if (!d) return null;
    var sections = [];
    sections.push({
      heading: '요약',
      lead: d.summary[0] || '문서에서 표를 찾지 못해 본문을 글로 정리했습니다.',
      bullets: d.summary.slice(1, 4),
      note: '요약은 문서에서 자주 나온 말과 앞쪽 문장을 기준으로 골랐습니다.'
    });
    if (d.sections.length) {
      sections.push({
        heading: '소제목별 정리',
        lead: '문서의 소제목 ' + d.sections.length + '개를 순서대로 정리했습니다.',
        table: {
          cols: ['소제목', '첫 문장', '분량'],
          rows: d.sections.slice(0, 12).map(function (sec) { return [sec.heading, C.truncate(sec.lead || '', 80), C.fmtNum(sec.chars) + '자']; }),
          weights: [2.4, 6, 1.2], aligns: ['left', 'left', 'right'], size: 8.5
        }
      });
    }
    if (d.actionLines.length) {
      sections.push({
        heading: '확인이 필요한 문장',
        lead: '요청·확인·검토가 들어간 문장입니다. 실행 항목으로 옮겨 담았습니다.',
        bullets: d.actionLines.map(function (p) { return C.truncate(p.text, 120); })
      });
    }
    if (d.tables.length) {
      sections.push({
        heading: '문서 안의 표',
        lead: '문서에 들어 있던 표 ' + d.tables.length + '개입니다.',
        table: {
          cols: ['표', '행', '열', '첫 줄'],
          rows: d.tables.slice(0, 6).map(function (t) { return [t.name, String(t.rows.length), String(t.headers.length), C.truncate(t.headers.join(' · '), 60)]; }),
          weights: [1.4, 0.8, 0.8, 5], aligns: ['left', 'right', 'right', 'left'], size: 8.5
        }
      });
    }
    return withPhotos({
      title: d.title,
      subtitle: b.company + ' · ' + b.dateLong + ' · 원문: ' + b.sourceLabel,
      typeLabel: '문서 요약',
      company: b.company,
      date: b.dateLong,
      lead: d.summary[0] || ('문서 ' + C.fmtNum(d.chars) + '자를 읽어 요약했습니다.'),
      kpis: d.kpis,
      meta: { author: b.author, department: state.profile.department || '', docNo: 'ATC-' + b.dateIso.replace(/-/g, '') + '-01', distribute: '내부', version: 'v1.0' },
      sections: sections,
      actions: tasksOf(state).slice(0, 8).map(function (t) { return { task: t.task, owner: t.owner || '—', due: t.due || '—', status: t.status || '대기' }; }),
      sources: ['원문: ' + b.sourceLabel, '글자 ' + C.fmtNum(d.chars) + '자 · 문단 ' + d.paragraphs.length + '개', '요약·키워드는 원문에서 계산 (없는 내용을 만들지 않음)'],
      footer: '원문을 그대로 옮긴 것이 아니라 요약한 문서입니다. 외부 발송 전 원문과 대조해 주세요.'
    }, state);
  }

  function docPptModel(state) {
    var b = docBase(state), d = b.d;
    if (!d) return null;
    var sections = [];
    if (d.sections.length) {
      sections.push({
        heading: '소제목별 정리',
        takeaway: '소제목 ' + d.sections.length + '개',
        table: {
          cols: ['소제목', '첫 문장'],
          rows: d.sections.slice(0, 7).map(function (sec) { return [C.truncate(sec.heading, 24), C.truncate(sec.lead || '', 56)]; }),
          weights: [2.2, 6], aligns: ['l', 'l']
        }
      });
    }
    if (d.keywords.length) {
      sections.push({
        heading: '핵심 키워드',
        takeaway: d.keywords.slice(0, 3).map(function (k) { return k.word; }).join(' · '),
        bullets: d.keywords.slice(0, 5).map(function (k) { return k.word + ' — ' + k.count + '번'; })
      });
    }
    return withPhotos({
      title: d.title,
      subtitle: b.company + ' · ' + b.dateLong,
      lead: d.summary[0] || '문서를 요약했습니다.',
      typeLabel: '문서 요약',
      summaryTitle: '문서 요약',
      kpis: d.kpis.slice(0, 4),
      summaryPoints: d.summary.slice(0, 3),
      sections: sections,
      actions: tasksOf(state).slice(0, 8).map(function (t) { return { task: t.task, owner: t.owner || '—', due: t.due || '—', status: t.status || '대기' }; }),
      meta: { author: b.author },
      date: b.dateLong,
      sourceLabel: b.sourceLabel,
      footer: 'AI TEAM COMMAND · 문서 요약',
      state: state,
      ab: (state.proposals || [])[0] || null
    }, state);
  }

  function docExcelSheets(state) {
    var b = docBase(state), d = b.d;
    if (!d) return { sheets: [], charts: [], pictures: [] };
    var sheets = [{
      name: '요약',
      previewName: '요약',
      blocks: [
        { t: 'title', text: d.title },
        { t: 'sub', text: b.company + ' · ' + b.dateLong + ' · 원문: ' + b.sourceLabel },
        { t: 'space', h: 1 },
        { t: 'kpi', items: d.kpis.map(function (k) { return { label: k.label + (k.note ? ' · ' + k.note : ''), value: k.value + (k.unit || '') }; }) },
        { t: 'space', h: 1 },
        { t: 'heading', text: '핵심 문장' },
        { t: 'table', header: true, totals: false, cols: [{ label: 'No', type: 'text', width: 6 }, { label: '문장', type: 'text', width: 80, wrap: true }], rows: d.summary.map(function (s2, i) { return [String(i + 1), s2]; }) },
        { t: 'note', text: '요약은 원문에서 계산해 고른 문장입니다. 없는 내용을 만들지 않았습니다.' }
      ]
    }];
    if (d.sections.length) {
      sheets.push({
        name: '소제목',
        previewName: '소제목',
        blocks: [
          { t: 'title', text: '소제목별 정리' },
          { t: 'space', h: 1 },
          { t: 'table', header: true, autofilter: true, totals: false, cols: [{ label: 'No', type: 'text', width: 6 }, { label: '소제목', type: 'text', width: 24 }, { label: '첫 문장', type: 'text', width: 60, wrap: true }, { label: '분량(자)', type: 'number', width: 10 }], rows: d.sections.map(function (sec, i) { return [String(i + 1), sec.heading, sec.lead || '', sec.chars]; }) }
        ]
      });
    }
    if (d.keywords.length) {
      sheets.push({
        name: '키워드',
        previewName: '키워드',
        blocks: [
          { t: 'title', text: '핵심 키워드' },
          { t: 'sub', text: '문서에서 자주 나온 말 (조사·불용어 제외)' },
          { t: 'space', h: 1 },
          { t: 'table', header: true, totals: false, cols: [{ label: '순위', type: 'text', width: 6 }, { label: '키워드', type: 'text', width: 20 }, { label: '횟수', type: 'number', width: 10 }], rows: d.keywords.map(function (k, i) { return [String(i + 1), k.word, k.count]; }) }
        ]
      });
    }
    if (d.paragraphs.length) {
      sheets.push({
        name: '문단',
        previewName: '문단',
        blocks: [
          { t: 'title', text: '문단 목록 (원문 순서)' },
          { t: 'sub', text: '소제목은 [소제목] 으로 표시했습니다 · ' + d.paragraphs.length + '개' },
          { t: 'space', h: 1 },
          { t: 'grid', rows: [['No', '구분', '문단']].concat(d.paragraphs.slice(0, 300).map(function (p, i) { return [String(i + 1), p.level ? '소제목' : (p.bullet ? '목록' : '본문'), p.text]; })), types: ['text', 'text', 'text'], headerRows: 1, widths: [7, 10, 90] }
        ]
      });
    }
    var pics = [];
    var imgs = imagesOf(state);
    if (imgs.length) {
      var idx = sheets.length;
      imgs.slice(0, 6).forEach(function (img, i) {
        pics.push({ sheetIndex: idx, name: img.name, bytes: img.bytes, ext: img.ext, anchor: { from: { col: 0, row: 4 + i * 21 }, to: { col: 6, row: 23 + i * 21 } } });
      });
      sheets.push({ name: '사진', previewName: '사진', blocks: [{ t: 'title', text: '첨부 사진' }, { t: 'sub', text: (state.photoNote || '') || '올린 사진 ' + imgs.length + '장' }, { t: 'space', h: 1 }] });
    }
    return { sheets: sheets, charts: [], pictures: pics };
  }

  /* 사진만 올라온 경우 */
  function photoDocModel(state) {
    var imgs = imagesOf(state);
    var today = C.fmtDate(new Date());
    return withPhotos({
      title: '사진 ' + imgs.length + '장 문서화',
      subtitle: (state.profile.company || '') + ' · ' + C.fmtKoreanDate(new Date()) + ' · 사진 기록',
      typeLabel: '사진 기록',
      company: state.profile.company || '',
      date: C.fmtKoreanDate(new Date()),
      lead: (state.photoNote ? '「' + state.photoNote + '」 — ' : '') + '사진 ' + imgs.length + '장을 문서에 담았습니다.',
      kpis: [{ label: '사진', value: imgs.length + '장', note: '' }, { label: '해상도', value: imgs[0] ? imgs[0].width + '×' + imgs[0].height : '—', note: '' }],
      meta: { author: state.profile.author || '', department: state.profile.department || '', docNo: 'ATC-' + today.replace(/-/g, '') + '-01', distribute: '내부', version: 'v1.0' },
      sections: [{ heading: '사진 설명', lead: state.photoNote || '사진 설명을 적으면 이 자리에 들어갑니다.', bullets: imgs.map(function (i) { return i.name + ' (' + i.width + '×' + i.height + ')'; }) }],
      actions: [],
      sources: ['사진: ' + imgs.map(function (i) { return i.name; }).join(', ')],
      footer: '사진 속 글자는 자동으로 읽지 않았습니다. AI 키 연결 시 사진에서 글자를 뽑아 표로 만들 수 있습니다.'
    }, state);
  }

  function photoPptModel(state) {
    var imgs = imagesOf(state);
    return withPhotos({
      title: '사진 ' + imgs.length + '장',
      subtitle: (state.profile.company || '') + ' · ' + C.fmtKoreanDate(new Date()),
      lead: state.photoNote || '올린 사진을 모았습니다.',
      typeLabel: '사진 기록',
      summaryTitle: '사진 요약',
      kpis: [{ label: '사진', value: imgs.length + '장', note: '' }, { label: '해상도', value: imgs[0] ? imgs[0].width + '×' + imgs[0].height : '—', note: '' }, { label: '형식', value: imgs[0] ? imgs[0].ext.toUpperCase() : '—', note: '' }],
      summaryPoints: imgs.slice(0, 3).map(function (i) { return i.name; }),
      sections: [],
      actions: [],
      meta: { author: state.profile.author || '' },
      date: C.fmtKoreanDate(new Date()),
      sourceLabel: '사진',
      footer: 'AI TEAM COMMAND · 사진 기록',
      state: state,
      ab: null
    }, state);
  }

  function photoExcel(state) {
    var imgs = imagesOf(state);
    var pics = imgs.slice(0, 6).map(function (img, i) {
      return { sheetIndex: 0, name: img.name, bytes: img.bytes, ext: img.ext, anchor: { from: { col: 0, row: 5 + i * 21 }, to: { col: 6, row: 24 + i * 21 } } };
    });
    return {
      sheets: [{
        name: '사진',
        previewName: '사진',
        blocks: [
          { t: 'title', text: '사진 ' + imgs.length + '장' },
          { t: 'sub', text: (state.photoNote || '') || (state.profile.company || '') + ' · ' + C.fmtKoreanDate(new Date()) },
          { t: 'space', h: 1 },
          { t: 'note', text: imgs.map(function (i) { return i.name + ' (' + i.width + '×' + i.height + ')'; }).join(' · ') }
        ]
      }],
      charts: [],
      pictures: pics
    };
  }

  /* ---------------------------------------------------------------- 메일 */
  function genericMail(state) {
    var b = genericBase(state), g = b.g, p = state.profile;
    if (!g) return null;
    var dim = g.dim ? g.dim.name : '항목';
    var m0 = (g.measures || [])[0];
    var subject = '[' + (p.company || '업무') + '] ' + (m0 ? m0.name : '데이터') + ' 분석 — ' + (g.group && g.group.rows.length ? '「' + g.group.rows[0].name + '」 ' + C.fmtPct(g.group.rows[0].share || 0, 1) : C.fmtNum(g.rows) + '행');
    var body = [];
    body.push('안녕하세요. ' + (p.company || '') + ' ' + (p.department || '') + ' ' + (p.author || '') + '입니다.');
    body.push('');
    body.push('「' + b.sourceLabel + '」 자료(' + C.fmtNum(g.rows) + '행 · ' + g.cols + '열)를 정리해 공유드립니다.');
    body.push('');
    body.push('■ 요약');
    g.kpis.forEach(function (k) {
      body.push('- ' + k.label + ': ' + k.value + (k.unit || '') + (k.note ? ' (' + k.note + ')' : ''));
    });
    body.push('');
    body.push('■ 확인 부탁드리는 점');
    g.insights.slice(0, 4).forEach(function (x, i) {
      body.push((i + 1) + '. ' + x.title);
      if (x.evidence && x.evidence[0]) body.push('   - 근거: ' + x.evidence[0].text);
    });
    if (state.proposals.length) {
      body.push('');
      body.push('■ 함께 정할 일');
      state.proposals.forEach(function (pr) {
        var opt = pr.options.filter(function (o) { return o.id === (pr.selected || pr.recommend); })[0];
        body.push('- ' + pr.title + ' → ' + (pr.status === 'approved' ? '승인: ' : '추천: ') + (opt ? opt.name : '') + ' / 담당 ' + (pr.ownerName || '—'));
      });
    }
    if (imgsNote(state)) body.push('', '※ 사진 ' + state.images.length + '장을 함께 첨부했습니다.');
    body.push('');
    body.push('원본 표는 첨부한 Word·Excel 파일에 그대로 들어 있습니다.');
    body.push('');
    body.push('감사합니다.');
    body.push('');
    body.push((p.author || '') + ' 드림');
    if (p.signature) body.push(p.signature);
    return { to: p.mailTo || '', cc: p.mailCc || '', subject: subject, body: body.join('\n'), replyDue: ATC.agents.replyDeadline(b.dateIso, 3), tone: p.tone || '정중' };
  }

  function imgsNote(state) {
    return (state.images || []).length > 0;
  }

  function docMail(state) {
    var b = docBase(state), d = b.d, p = state.profile;
    if (!d) return null;
    var subject = '[' + (p.company || '업무') + '] ' + (d.main ? d.main.name : '문서') + ' 요약 공유';
    var body = [];
    body.push('안녕하세요. ' + (p.company || '') + ' ' + (p.department || '') + ' ' + (p.author || '') + '입니다.');
    body.push('');
    body.push('「' + b.sourceLabel + '」 문서를 읽고 요약해 공유드립니다.');
    body.push('');
    body.push('■ 세 줄 요약');
    (d.summary.length ? d.summary : ['문서에서 표를 찾지 못해 본문을 요약했습니다.']).slice(0, 3).forEach(function (s2, i) { body.push((i + 1) + '. ' + s2); });
    if (d.sections.length) {
      body.push('');
      body.push('■ 목차');
      d.sections.slice(0, 8).forEach(function (sec, i) { body.push((i + 1) + '. ' + sec.heading); });
    }
    if (d.actionLines.length) {
      body.push('');
      body.push('■ 확인 부탁드리는 문장');
      d.actionLines.slice(0, 4).forEach(function (x, i) { body.push((i + 1) + '. ' + C.truncate(x.text, 100)); });
    }
    if (imgsNote(state)) body.push('', '※ 사진 ' + state.images.length + '장을 함께 첨부했습니다.');
    body.push('');
    body.push('전체 내용은 첨부한 Word·PPT·Excel 파일로 확인해 주세요.');
    body.push('');
    body.push('감사합니다.');
    body.push('');
    body.push((p.author || '') + ' 드림');
    if (p.signature) body.push(p.signature);
    return { to: p.mailTo || '', cc: p.mailCc || '', subject: subject, body: body.join('\n'), replyDue: ATC.agents.replyDeadline(b.dateIso, 3), tone: p.tone || '정중' };
  }

  ATC.office = {
    base: base,
    excelSheets: excelSheets,
    docModel: docModel,
    pptModel: pptModel,
    pptDesignOf: pptDesignOf,
    tasksOf: tasksOf,
    deptRows: deptRows,
    build: build,
    fileName: fileName,
    mail: mail,
    promptExcelSheets: promptExcelSheets,
    ruleExcelSheets: ruleExcelSheets,
    judgmentFormula: judgmentFormula,
    promptDocModel: promptDocModel,
    promptPptModel: promptPptModel,
    imagesOf: imagesOf,
    bundleFor: bundleFor,
    withPhotos: withPhotos,
    genericDocModel: genericDocModel,
    genericPptModel: genericPptModel,
    genericExcelSheets: genericExcelSheets,
    docDocModel: docDocModel,
    docPptModel: docPptModel,
    docExcelSheets: docExcelSheets,
    photoDocModel: photoDocModel,
    photoPptModel: photoPptModel,
    photoExcel: photoExcel,
    genericMail: genericMail,
    docMail: docMail,
    bytesToBase64: bytesToBase64
  };
})(window);
