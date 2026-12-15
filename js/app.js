/* ==========================================================================
   AI TEAM COMMAND · app.js
   12 AI 에이전트 전사 운영 점검 — 화면
   · 처음 온 사람도 3단계(데이터 → 점검 → 결정/문서)로 끝낼 수 있게 구성
   · 고급 기능(커넥터·API 키·자동 실행)은 '고급 설정' 탭에 모아 둔다
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = global.ATC;
  var C = ATC.core;
  var A = ATC.agents;
  var D = ATC.dataset;
  var O = ATC.office;
  var P = ATC.promptdoc;

  var LS_KEY = 'atc.state.v1';
  var h = C.escHtml;

  var DEFAULT_PROFILE = {
    company: '한울상사',
    department: '경영지원',
    author: '박영준',
    name: '박영준',
    mailTo: '',
    mailCc: '',
    signature: '',
    slaMinutes: 30,
    salesLead: '영업팀장',
    financeLead: '재무팀장',
    supportLead: '고객지원팀장',
    opsLead: '운영팀장',
    tone: '정중'
  };

  var state = {
    mode: 'data',
    view: 'home',
    tables: [],
    docs: [],
    images: [],
    photoNote: '',
    generic: null,
    doc: null,
    analysisMode: 'dept',
    dataLabel: '',
    metrics: null,
    deptReports: null,
    gaps: [],
    proposals: [],
    brief: null,
    agents: [],
    profile: Object.assign({}, DEFAULT_PROFILE),
    tasks: [],
    log: [],
    prompt: null,
    promptMail: null,
    promptText: '',
    connectors: {},
    settings: { theme: 'dark', aiBase: 'https://api.openai.com/v1', aiModel: 'gpt-4o-mini', aiKey: '', autoTime: '08:30' },
    docEdits: {},
    pptDesign: (ATC.design && ATC.design.defaultId()) || null,
    pkPanel: false,
    pkQuery: '',
    pkGroup: 'all',
    running: false
  };

  /* ------------------------------------------------------------ 저장/복원 */
  function save() {
    try {
      localStorage.setItem(LS_KEY, JSON.stringify({
        profile: state.profile,
        settings: state.settings,
        connectors: state.connectors,
        pptDesign: state.pptDesign,
        theme: document.documentElement.getAttribute('data-theme')
      }));
    } catch (e) { /* 저장 공간이 없어도 화면은 계속 동작한다 */ }
  }
  function load() {
    try {
      var raw = localStorage.getItem(LS_KEY);
      if (!raw) return;
      var saved = JSON.parse(raw);
      if (saved.profile) state.profile = Object.assign({}, DEFAULT_PROFILE, saved.profile);
      if (saved.settings) state.settings = Object.assign(state.settings, saved.settings);
      if (saved.connectors) state.connectors = saved.connectors;
      if (saved.pptDesign && ATC.design.get(saved.pptDesign)) state.pptDesign = saved.pptDesign;
      if (saved.theme) document.documentElement.setAttribute('data-theme', saved.theme);
    } catch (e) { /* 무시 */ }
  }

  /* --------------------------------------------------------------- 공통 UI */
  function toast(text, kind) {
    var root = document.getElementById('toast');
    var el = document.createElement('div');
    el.className = 'toast ' + (kind || '');
    el.innerHTML = '<span>' + h(text) + '</span>';
    root.appendChild(el);
    setTimeout(function () { el.classList.add('in'); }, 10);
    setTimeout(function () {
      el.classList.remove('in');
      setTimeout(function () { if (el.parentNode) el.parentNode.removeChild(el); }, 300);
    }, 3200);
  }

  function log(kind, text) {
    state.log.unshift({ time: C.fmtTime(new Date()), kind: kind, text: text });
    if (state.log.length > 60) state.log.length = 60;
  }

  function badge(sev) {
    var map = { high: ['높음', 'badge danger'], mid: ['주의', 'badge warn'], low: ['낮음', 'badge ok'] };
    var m = map[sev] || ['—', 'badge'];
    return '<span class="' + m[1] + '">' + m[0] + '</span>';
  }

  function moneyText(v) {
    if (v === null || v === undefined) return '—';
    return Math.abs(v) >= 1000000 ? A.short(v) : A.money(v);
  }

  function pctText(v, d) {
    return (v === null || v === undefined || isNaN(v)) ? '—' : (v * 100).toFixed(d === undefined ? 1 : d) + '%';
  }

  function deltaHtml(v) {
    if (v === null || v === undefined || isNaN(v)) return '<span class="delta flat">비교 없음</span>';
    var cls = v > 0 ? 'up' : v < 0 ? 'down' : 'flat';
    return '<span class="delta ' + cls + '">' + (v > 0 ? '▲' : v < 0 ? '▼' : '—') + ' ' + Math.abs(v * 100).toFixed(1) + '%</span>';
  }

  function emptyCard(title, desc, actions) {
    return '<div class="empty"><div class="empty-ico">🤖</div><h3>' + h(title) + '</h3><p>' + h(desc) + '</p>' +
      '<div class="empty-actions">' + actions + '</div></div>';
  }

  function hasData() { return !!(state.metrics && state.metrics.meta); }

  /* --------------------------------------------------------------- 껍데기 */
  function render() {
    document.querySelectorAll('.tab').forEach(function (t) {
      t.classList.toggle('active', t.getAttribute('data-view') === state.view);
    });
    var chip = document.getElementById('dataChip');
    if (state.mode === 'prompt') {
      chip.className = 'chip ok';
      chip.innerHTML = '<b>문서 작성 모드</b><span class="chip-detail"> · 요청 기반</span>';
    } else if (hasData()) {
      chip.className = 'chip ok';
      chip.innerHTML = '<b>' + h(state.dataLabel || '데이터') + '</b><span class="chip-detail"> · ' + A.dateLabel(state.metrics.meta.asOf) + ' · ' + state.metrics.meta.tables + '표 ' + C.fmtNum(state.metrics.meta.rows) + '행</span>';
    } else {
      chip.className = 'chip';
      chip.innerHTML = '아직 데이터가 없어요';
    }
    var main = document.getElementById('main');
    var views = {
      home: viewHome, dept: viewDept, gaps: viewGaps, decide: viewDecide, docs: viewDocs, advanced: viewAdvanced
    };
    main.innerHTML = (views[state.view] || viewHome)();
    fitPpt();
    main.scrollTop = 0;
    window.scrollTo({ top: 0, behavior: 'instant' in window ? 'instant' : 'auto' });
    save();
  }

  function fitPpt() {
    document.querySelectorAll('.ppt-frame').forEach(function (f) {
      var s = f.clientWidth / 1280;
      var c = f.querySelector('.pk-canvas') || f.querySelector('.ppt-canvas');
      if (c) c.style.transform = 'scale(' + s + ')';
      f.style.height = Math.round(f.clientWidth * 0.5625) + 'px';
    });
  }
  window.addEventListener('resize', fitPpt);

  /* ------------------------------------------------------------ 3단계 표시 */
  function stepsHtml() {
    var s1 = state.mode === 'prompt' ? !!state.prompt : hasData();
    var s2 = state.mode === 'prompt' ? !!state.prompt : hasData();
    var s3 = state.tasks.length > 0 || state.log.some(function (l) { return /다운로드|메일/.test(l.text); });
    return '<ol class="steps">' +
      '<li class="' + (s1 ? 'done' : '') + '"><span class="num">1</span><div><b>데이터 넣기</b><em>예시·파일·글로 요청</em></div></li>' +
      '<li class="' + (s2 ? 'done' : '') + '"><span class="num">2</span><div><b>12 AI 점검 실행</b><em>부서 보고 · 숫자 대조</em></div></li>' +
      '<li class="' + (s3 ? 'done' : '') + '"><span class="num">3</span><div><b>결정하고 문서 받기</b><em>A/B 선택 · Word·Excel·PPT</em></div></li>' +
      '</ol>';
  }

  /* ------------------------------------------------------------ 분석 종류 */
  function amode() { return state.analysisMode || 'dept'; }

  function centerTitle() {
    if (amode() === 'generic' && state.generic) return state.generic.title;
    if (amode() === 'doc' && state.doc) return state.doc.title;
    return '오늘의 1장 브리핑';
  }

  function briefCols() {
    if (amode() === 'generic') return [
      { key: 'done', title: '읽은 내용', cls: 'done', ico: '✓' },
      { key: 'stuck', title: '확인이 필요한 점', cls: 'stuck', ico: '!' },
      { key: 'needsCall', title: '오늘 정할 일', cls: 'call', ico: '?' }
    ];
    if (amode() === 'doc') return [
      { key: 'done', title: '읽은 내용', cls: 'done', ico: '✓' },
      { key: 'stuck', title: '확인할 점', cls: 'stuck', ico: '!' },
      { key: 'needsCall', title: '만들 문서', cls: 'call', ico: '?' }
    ];
    return [
      { key: 'done', title: '오늘 끝난 일', cls: 'done', ico: '✓' },
      { key: 'stuck', title: '막힌 일', cls: 'stuck', ico: '!' },
      { key: 'needsCall', title: '대표님이 결정할 일', cls: 'call', ico: '?' }
    ];
  }

  function sevBadge(sev) {
    var map = { high: ['높음', 'badge danger'], mid: ['주의', 'badge warn'], low: ['참고', 'badge ok'] };
    var m = map[sev] || ['—', 'badge'];
    return '<span class="' + m[1] + '">' + m[0] + '</span>';
  }

  function insightCardHtml(x, idx) {
    var cmp = x.compare;
    var max = cmp ? Math.max(Math.abs(cmp.a.value || 0), Math.abs(cmp.b.value || 0)) || 1 : 1;
    return '<article class="card gap-card" id="insight-' + h(x.id) + '">' +
      '<div class="gap-card-head"><span class="gap-num">' + (idx === undefined ? '·' : (idx + 1)) + '</span>' +
      '<div class="gap-card-title"><h2>' + h(x.title) + '</h2><p>' + h(x.detail || '') + '</p></div>' + sevBadge(x.severity) + '</div>' +
      (cmp ? '<div class="compare">' +
        '<div class="cmp"><span>' + h(cmp.a.label) + '</span><b>' + h(fmtScore(cmp.a.value)) + '</b><div class="bar"><i style="width:' + Math.round(Math.abs(cmp.a.value || 0) / max * 100) + '%"></i></div></div>' +
        '<div class="cmp-gap"><span>차이</span><b>' + h(fmtScore(Math.abs((cmp.a.value || 0) - (cmp.b.value || 0)))) + '</b><em>' + (cmp.a.value ? ((Math.abs((cmp.a.value || 0) - (cmp.b.value || 0)) / Math.abs(cmp.a.value)) * 100).toFixed(1) + '%' : '—') + '</em></div>' +
        '<div class="cmp b"><span>' + h(cmp.b.label) + '</span><b>' + h(fmtScore(cmp.b.value)) + '</b><div class="bar b"><i style="width:' + Math.round(Math.abs(cmp.b.value || 0) / max * 100) + '%"></i></div></div>' +
        '</div>' : '') +
      '<div class="evidence">' + (x.evidence || []).map(function (e) {
        return '<div class="ev"><span>' + h(e.text) + '</span>' + (e.calc ? '<code>' + h(e.calc) + '</code>' : '') + '</div>';
      }).join('') + '</div>' +
      (x.kind === 'concentration' || x.kind === 'outlier' || x.kind === 'missing' || x.kind === 'trend' || x.kind === 'negative' || x.kind === 'duplicate'
        ? '<div class="gap-actions"><button class="btn primary small" data-act="goto-decision" data-v="' + h(x.insightProposal || '') + '">이 항목의 A/B 안 보기 →</button></div>' : '') +
      '</article>';
  }

  function fmtScore(v) {
    if (v === null || v === undefined || isNaN(v)) return '—';
    var a = Math.abs(Number(v));
    if (a >= 100000) return A.short(v);
    if (a % 1) return C.fmtNum(v, 1);
    return C.fmtNum(v);
  }

  /* 항목(열)별 요약 카드 */
  function columnCardsHtml() {
    var g = state.generic;
    if (!g) return '';
    var dim = g.dim;
    var measures = g.measures || [];
    return '<div class="card"><div class="card-head"><h2>항목별 요약</h2><button class="link" data-act="go" data-v="dept">자세히 보기 →</button></div>' +
      '<div class="dept-mini">' + measures.slice(0, 4).map(function (m) {
        return '<button class="dept-mini-card" data-act="go" data-v="dept">' +
          '<span class="dept-mini-name"><i style="--c:#4F7CFF"></i>' + h(m.name) + '</span>' +
          '<b>합계 ' + h(fmtScore(m.sum)) + ' · 평균 ' + h(fmtScore(m.avg)) + '</b>' +
          '<em>최대 ' + h(fmtScore(m.max)) + ' · 최소 ' + h(fmtScore(m.min)) + ' · ' + C.fmtNum(m.count) + '건</em>' +
          '</button>';
      }).join('') + '</div>' +
      (g.group && g.group.rows.length ? '<div class="table-wrap mini"><table><thead><tr><th>' + h(dim ? dim.name : '구분') + '</th><th class="num">' + h(measures[0] ? measures[0].name : '합계') + '</th><th class="num">비중</th><th class="num">건수</th></tr></thead><tbody>' +
        g.group.rows.slice(0, 6).map(function (r) {
          return '<tr><td>' + h(r.name) + '</td><td class="num">' + h(fmtScore(measures[0] ? r.sums[measures[0].name] : 0)) + '</td><td class="num">' + (r.share === null ? '—' : C.fmtPct(r.share, 1)) + '</td><td class="num">' + C.fmtNum(r.count) + '</td></tr>';
        }).join('') + '</tbody></table></div>' : '') +
      '</div>';
  }

  function insightSummaryHtml() {
    var list = (state.generic && state.generic.insights) || (state.doc && state.doc.insights) || [];
    if (!list.length) return '';
    return '<div class="card"><div class="card-head"><h2>' + (amode() === 'doc' ? '문서에서 찾은 점' : '확인이 필요한 점') + '</h2><button class="link" data-act="go" data-v="gaps">전체 보기 →</button></div>' +
      '<div class="gap-mini">' + list.slice(0, 3).map(function (x, i) {
        return '<div class="gap-row">' +
          '<div class="gap-title"><span class="gap-num">' + (i + 1) + '</span><b>' + h(x.title) + '</b>' + sevBadge(x.severity) + '</div>' +
          '<div class="gap-bar"><span>' + h(x.short || '') + '</span></div>' +
          '</div>';
      }).join('') + '</div></div>';
  }

  /* --------------------------------------------------------- 범용 분석 화면 */
  function viewGenericDept() {
    var g = state.generic;
    if (!g) return modeMismatch('분석 결과가 없습니다', '파일을 다시 올려 주세요.');
    var dim = g.dim;
    var measures = g.measures || [];
    var main = g.main;
    return '<div class="page">' +
      '<div class="page-head"><h1>' + h(g.title) + '</h1>' +
      '<p>' + h(g.label) + ' · 파일에 적힌 열 이름 그대로 집계했습니다. 마케팅·영업 같은 부서 이름을 붙이지 않았습니다.</p></div>' +
      '<div class="kpis">' + g.kpis.map(function (k) {
        return '<div class="kpi"><span class="kpi-label">' + h(k.label) + '</span><strong class="kpi-value">' + h(k.value) + '<small>' + h(k.unit || '') + '</small></strong><span class="kpi-note">' + h(k.note || '') + '</span></div>';
      }).join('') + '</div>' +
      measures.slice(0, 4).map(function (m) {
        var group = g.group;
        return '<article class="card dept-card">' +
          '<div class="dept-head"><span class="dept-code" style="--c:#4F7CFF">' + h(m.name.slice(0, 3)) + '</span><div><h2>' + h(m.name) + ' <small>숫자 열</small></h2><p>' + C.fmtNum(m.count) + '건 · 빈 칸 ' + C.fmtNum(m.missing) + '개</p></div></div>' +
          '<p class="dept-headline">합계 ' + h(fmtScore(m.sum)) + ' · 평균 ' + h(fmtScore(m.avg)) + ' · 최대 ' + h(fmtScore(m.max)) + ' · 최소 ' + h(fmtScore(m.min)) + '</p>' +
          '<div class="dept-kpis">' +
          '<div class="dk"><span>합계</span><b>' + h(fmtScore(m.sum)) + '</b><span class="delta flat">전체</span></div>' +
          '<div class="dk"><span>평균</span><b>' + h(fmtScore(m.avg)) + '</b><span class="delta flat">' + C.fmtNum(m.count) + '건</span></div>' +
          '<div class="dk"><span>최대</span><b>' + h(fmtScore(m.max)) + '</b><span class="delta flat">최소 ' + h(fmtScore(m.min)) + '</span></div>' +
          '<div class="dk"><span>중앙값</span><b>' + h(fmtScore(m.median)) + '</b><span class="delta flat">이상치 ' + (m.outliers ? m.outliers.length : 0) + '건</span></div>' +
          '</div>' +
          (group && group.rows.length ? '<div class="table-wrap mini"><table><thead><tr><th>' + h(dim.name) + '</th><th class="num">합계</th><th class="num">평균</th><th class="num">비중</th><th class="num">건수</th></tr></thead><tbody>' +
            group.rows.slice(0, 8).map(function (r) {
              return '<tr><td>' + h(r.name) + '</td><td class="num">' + h(fmtScore(r.sums[m.name])) + '</td><td class="num">' + h(fmtScore(r.avgs[m.name])) + '</td><td class="num">' + (m === measures[0] && r.share !== null ? C.fmtPct(r.share, 1) : '—') + '</td><td class="num">' + C.fmtNum(r.count) + '</td></tr>';
            }).join('') + '</tbody></table></div>' : '') +
          '</article>';
      }).join('') +
      '<div class="card"><div class="card-head"><h2>열별 통계 — ' + h(main.name) + '</h2><span class="muted small">숫자 ' + measures.length + '개 · 글자 ' + main.columns.filter(function (c) { return c.type === 'text'; }).length + '개 · 날짜 ' + main.columns.filter(function (c) { return c.type === 'date'; }).length + '개</span></div>' +
      '<div class="table-wrap"><table><thead><tr><th>열 이름</th><th>형식</th><th class="num">값</th><th class="num">빈 칸</th><th class="num">고유값</th><th class="num">합계</th><th class="num">평균</th><th>최다 값</th></tr></thead><tbody>' +
      main.columns.map(function (c) {
        return '<tr><td>' + h(c.name) + '</td><td>' + h({ text: '글자', number: '숫자', date: '날짜' }[c.type] || c.type) + '</td>' +
          '<td class="num">' + C.fmtNum(c.count) + '</td><td class="num">' + C.fmtNum(c.missing) + '</td><td class="num">' + C.fmtNum(c.distinct) + '</td>' +
          '<td class="num">' + (c.type === 'number' ? h(fmtScore(c.sum)) : '—') + '</td>' +
          '<td class="num">' + (c.type === 'number' ? h(fmtScore(c.avg)) : '—') + '</td>' +
          '<td>' + h(c.type === 'text' && c.top ? c.top.value + (c.top.count ? ' (' + c.top.count + ')' : '') : '—') + '</td></tr>';
      }).join('') + '</tbody></table></div>' +
      '<p class="note">표 미리보기: ' + h(main.headers.slice(0, 8).join(' · ')) + (main.headers.length > 8 ? ' …' : '') + '</p></div>' +
      otherSheetsHtml() +
      docContextHtml() +
      '</div>';
  }

  /* 함께 읽은 다른 시트 */
  function otherSheetsHtml() {
    var others = (state.generic && state.generic.others) || [];
    if (!others.length) return '';
    return '<div class="card"><div class="card-head"><h2>함께 읽은 시트</h2><span class="muted small">대표 표로 쓰지 않았지만 수치는 읽혔습니다</span></div>' +
      '<div class="chips">' + others.map(function (o) {
        return '<span class="pill">' + h(o.name.split('·').pop().trim()) + ' · ' + C.fmtNum(o.rows) + '행 · ' + o.cols + '열</span>';
      }).join('') + '</div></div>';
  }

  /* 함께 올린 글 문서(Word·TXT)가 있으면 요약을 같이 보여 준다 */
  function docContextHtml() {
    var docs = (state.docs || []).filter(function (d) { return (d.paragraphs || []).length; });
    if (!docs.length) return '';
    return '<div class="card"><div class="card-head"><h2>함께 올린 문서</h2><span class="muted small">표 수치와 함께 보세요</span></div>' +
      docs.map(function (d) {
        return '<div class="mini-doc"><span class="mini-label">' + h(d.name || '문서') + ' · 문단 ' + (d.paragraphs || []).length + '개</span>' +
          ((d.summary && d.summary.length) ? '<ul class="log">' + d.summary.slice(0, 3).map(function (t, i) { return '<li><time>' + (i + 1) + '</time><span>' + h(t) + '</span></li>'; }).join('') + '</ul>' : '<p class="muted small">' + h(C.truncate((d.paragraphs[0] || {}).text || '', 200)) + '</p>') +
          '</div>';
      }).join('') + '</div>';
  }

  function viewGenericGaps() {
    var g = state.generic;
    if (!g) return modeMismatch('분석 결과가 없습니다', '파일을 다시 올려 주세요.');
    return '<div class="page">' +
      '<div class="page-head"><h1>확인이 필요한 점</h1><p>「' + h(g.main.name) + '」에서 계산한 결과입니다. 집중도·추세·이상치·빈 칸·중복을 차례로 확인했습니다.</p></div>' +
      '<div class="jev card"><div class="jev-head"><span class="jev-badge">DATA</span><div><h2>표 데이터 점검</h2><p>' + h(state.brief.verdictLine) + '</p></div></div>' +
      '<div class="jev-stats"><div><b>' + g.insights.length + '</b><span>찾은 점</span></div>' +
      '<div><b>' + g.insights.filter(function (x) { return x.severity !== 'low'; }).length + '</b><span>확인 필요</span></div>' +
      '<div><b>' + C.fmtNum(g.rows) + '</b><span>읽은 행</span></div></div></div>' +
      g.insights.map(function (x, i) {
        var pr = (state.proposals || []).filter(function (p) { return p.gapId === x.id || p.insightId === x.id; })[0];
        x.insightProposal = pr ? pr.gapId || x.id : '';
        return insightCardHtml(x, i);
      }).join('') +
      '</div>';
  }

  function viewDocSummary(kind) {
    var d = state.doc;
    if (!d) return modeMismatch('문서를 읽지 못했습니다', '파일을 다시 올려 주세요.');
    if (kind === 'dept') {
      return '<div class="page">' +
        '<div class="page-head"><h1>' + h(d.title) + '</h1><p>표가 없는 글 문서입니다. 본문 ' + C.fmtNum(d.chars) + '자 · 문단 ' + d.paragraphs.length + '개 · 소제목 ' + d.sections.length + '개를 읽었습니다.</p></div>' +
        '<div class="kpis">' + d.kpis.map(function (k) {
          return '<div class="kpi"><span class="kpi-label">' + h(k.label) + '</span><strong class="kpi-value">' + h(k.value) + '<small>' + h(k.unit || '') + '</small></strong><span class="kpi-note">' + h(k.note || '') + '</span></div>';
        }).join('') + '</div>' +
        '<div class="card"><div class="card-head"><h2>세 줄 요약</h2><span class="muted small">원문에서 고른 문장</span></div>' +
        (d.summary.length ? '<ul class="log">' + d.summary.map(function (s2, i) { return '<li><time>' + (i + 1) + '</time><span>' + h(s2) + '</span></li>'; }).join('') + '</ul>' : '<p class="muted">요약할 문장이 없습니다.</p>') + '</div>' +
        (d.sections.length ? '<div class="card"><div class="card-head"><h2>소제목별 정리</h2></div><div class="table-wrap"><table><thead><tr><th>소제목</th><th>첫 문장</th><th class="num">분량</th></tr></thead><tbody>' +
          d.sections.map(function (sec) { return '<tr><td>' + h(sec.heading) + '</td><td>' + h(C.truncate(sec.lead || '', 90)) + '</td><td class="num">' + C.fmtNum(sec.chars) + '자</td></tr>'; }).join('') +
          '</tbody></table></div></div>' : '') +
        (d.keywords.length ? '<div class="card"><div class="card-head"><h2>핵심 키워드</h2></div><div class="chips">' + d.keywords.map(function (k) { return '<span class="pill">' + h(k.word) + ' ' + k.count + '</span>'; }).join('') + '</div></div>' : '') +
        '</div>';
    }
    return '<div class="page">' +
      '<div class="page-head"><h1>문서에서 확인할 점</h1><p>요청·확인·기한이 들어간 문장을 모았습니다.</p></div>' +
      (d.insights.length ? d.insights.map(insightCardHtml).join('') : emptyCard('특별히 확인할 점이 없습니다', '문서가 짧거나 요청 문장이 없습니다.', '')) +
      (d.actionLines.length ? '<div class="card"><div class="card-head"><h2>확인이 필요한 문장</h2></div><ul class="log">' +
        d.actionLines.map(function (p, i) { return '<li><time>' + (i + 1) + '</time><span>' + h(C.truncate(p.text, 140)) + '</span></li>'; }).join('') + '</ul></div>' : '') +
      '</div>';
  }

  /* --------------------------------------------------------------- 홈 화면 */
  function viewHome() {
    if (state.mode === 'prompt' && state.prompt) return promptWorkspaceHtml();
    return '<div class="workspace">' +
      '<aside class="ws-side">' + inputPanelHtml() + '</aside>' +
      '<section class="ws-main">' + (hasData() ? centerHtml() : centerEmptyHtml()) + '</section>' +
      '<aside class="ws-side right">' + outputPanelHtml() + '</aside>' +
      '</div>';
  }

  function inputPanelHtml() {
    if (hasData()) {
      return '<div class="side-card">' +
        '<div class="side-head"><span class="step-dot">1</span><div><h2>데이터</h2><p>' + h(state.dataLabel) + ' · ' + A.dateLabel(state.metrics.meta.asOf) + '</p></div></div>' +
        '<button class="btn ghost block" data-act="sample">예시 데이터로 다시 점검</button>' +
        '<label class="drop small" id="drop">' +
        '<input type="file" id="fileInput" multiple>' +
        '<span class="drop-ico">📄</span><b>다른 파일 올리기</b><em>엑셀 · PDF · PPT · Word · CSV · 사진</em>' +
        '</label>' +
        photoNoteHtml() +
        '<div class="or"><span>또는 글로 요청</span></div>' +
        '<textarea id="promptInput" class="prompt-input" rows="2" placeholder="예) 부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘">' + h(state.promptText || '') + '</textarea>' +
        '<div class="chips">' +
        '<button class="chip-btn" data-act="ex-prompt" data-v="수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로 만들어줘">합격 판정표</button>' +
        '<button class="chip-btn" data-act="ex-prompt" data-v="부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘">피벗·대시보드</button>' +
        '<button class="chip-btn" data-act="ex-prompt" data-v="신규 프로젝트 착수 보고서 PPT와 워드, 일정 엑셀 만들어줘">착수 보고서</button>' +
        '</div>' +
        '<button class="btn ghost block" data-act="prompt-run">글로 문서 만들기 →</button>' +
        '</div>' +
        '<div class="side-help"><button class="link" data-act="go" data-v="advanced">고급 설정 (외부 연결 · AI 키)</button></div>';
    }
    return '<div class="side-card">' +
      '<div class="side-head"><span class="step-dot">1</span><div><h2>무엇을 할까요?</h2><p>셋 중 하나만 하면 됩니다.</p></div></div>' +
      '<button class="btn primary block big" data-act="sample">예시 데이터로 점검하기</button>' +
      '<p class="side-hint">가상 회사 2주 데이터로 전체 흐름을 바로 볼 수 있어요.</p>' +
      '<div class="or"><span>또는</span></div>' +
      '<label class="drop small" id="drop">' +
      '<input type="file" id="fileInput" multiple>' +
      '<span class="drop-ico">📄</span><b>파일·사진 올리기</b><em>엑셀 · PDF · PPT · Word · CSV · 사진(JPG/PNG)</em>' +
      '</label>' +
      photoNoteHtml() +
      '<button class="link block" data-act="xlsx-tip">어떤 파일이 되는지 보기</button>' +
      '<div class="or"><span>또는 글로 요청</span></div>' +
      '<textarea id="promptInput" class="prompt-input" rows="3" placeholder="예) 부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘">' + h(state.promptText || '') + '</textarea>' +
      '<div class="chips">' +
      '<button class="chip-btn" data-act="ex-prompt" data-v="수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로 만들어줘">합격 판정표</button>' +
      '<button class="chip-btn" data-act="ex-prompt" data-v="부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘">피벗·대시보드</button>' +
      '<button class="chip-btn" data-act="ex-prompt" data-v="지점별·월별 피벗 분석 대시보드 만들어줘">지점×월 대시보드</button>' +
      '<button class="chip-btn" data-act="ex-prompt" data-v="신규 프로젝트 착수 보고서 PPT와 워드, 일정 엑셀 만들어줘">착수 보고서</button>' +
      '<button class="chip-btn" data-act="ex-prompt" data-v="고객 불만 감소 대책 회의록이랑 메일 초안 써줘">불만 대책</button>' +
      '</div>' +
      '<button class="btn ghost block" data-act="prompt-run">글로 문서 만들기 →</button>' +
      '</div>' +
      '<div class="side-help">' +
      '<p><b>어려우면 예시부터.</b> 예시 데이터를 누르면 점검·결정·문서까지 한 번에 보여 드려요.</p>' +
      '<button class="link" data-act="go" data-v="advanced">고급 설정 (외부 연결 · AI 키)</button>' +
      '</div>';
  }

  function centerEmptyHtml() {
    return '<div class="center-empty">' +
      '<div class="hero-line"><span class="step-dot">2</span><h1>12 AI가 오늘의 회사를 점검합니다</h1></div>' +
      '<p class="hero-desc">부서 팀장 4명이 보고를 쓰고, 감사관 3명이 부서끼리 숫자를 맞대어 차이를 찾습니다. 대표님은 고르기만 하면 됩니다.</p>' +
      '<div class="flow-cards">' +
      '<div class="flow-card"><span>1</span><h3>데이터</h3><p>예시 클릭 또는 엑셀·CSV 업로드</p></div>' +
      '<div class="flow-card"><span>2</span><h3>점검</h3><p>부서 보고 · 숫자 대조 · A/B 안</p></div>' +
      '<div class="flow-card"><span>3</span><h3>문서</h3><p>Word · Excel · PPT · 메일</p></div>' +
      '</div>' +
      '<div class="hero-note">왼쪽에서 <b>예시 데이터로 점검하기</b>를 눌러 보세요. 3초면 끝납니다.</div>' +
      '</div>';
  }

  function centerHtml() {
    var b = state.brief;
    return '<div class="center-head">' +
      '<div class="center-title"><span class="step-dot">2</span><h1>' + h(centerTitle()) + '</h1>' +
      '<span class="muted">' + h(A.dateLabel(state.metrics.meta.asOf)) + ' · ' + h(state.dataLabel) + '</span></div>' +
      '<div class="center-actions"><button class="btn ghost small" data-act="run-again">다시 점검</button><button class="btn ghost small" data-act="reset">데이터 바꾸기</button></div>' +
      '</div>' +
      '<div class="verdict ' + (b.verdict === '주의' ? 'warn' : 'ok') + '">' +
      '<div class="verdict-left"><span class="verdict-badge">' + (amode() === 'dept' ? '12 AI 종합 판정' : (amode() === 'doc' ? '문서 판정' : '표 데이터 판정')) + '</span><strong>' + h(b.verdict) + '</strong></div>' +
      '<p>' + h(b.verdictLine) + '</p>' +
      '</div>' +
      kpiStripHtml() +
      '<div class="card brief-card"><div class="card-head"><h2>오늘 끝난 일 · 막힌 일 · 결정할 일</h2>' +
      '<button class="link" data-act="go" data-v="docs">문서로 받기 →</button></div>' + briefHtml() + '</div>' +
      (amode() === 'dept' ? deptSummaryHtml() : (amode() === 'generic' ? columnCardsHtml() : '')) +
      (amode() === 'dept' ? gapSummaryHtml() : insightSummaryHtml()) +
      agentLineHtml();
  }

  function kpiStripHtml() {
    var b = state.brief;
    if (!b) return '';
    return '<div class="kpis">' + b.kpis.map(function (k) {
      return '<div class="kpi ' + (k.tone === 'warn' ? 'warn' : '') + '">' +
        '<span class="kpi-label">' + h(k.label) + '</span>' +
        '<strong class="kpi-value">' + h(k.value) + '<small>' + h(k.unit || '') + '</small></strong>' +
        '<span class="kpi-note">' + h(k.note || '') + '</span></div>';
    }).join('') + '</div>';
  }

  function briefHtml() {
    var b = state.brief;
    if (!b) return '';
    var cols = briefCols();
    return '<div class="brief">' + cols.map(function (c) {
      var items = (b[c.key] || []).slice(0, 4);
      return '<div class="brief-col ' + c.cls + '">' +
        '<div class="brief-head"><span class="brief-ico">' + c.ico + '</span><h3>' + c.title + '</h3><span class="brief-count">' + (b[c.key] || []).length + '</span></div>' +
        (items.length ? '<ul>' + items.map(function (it) {
          return '<li>' + h(it.text) + (it.impact ? '<span class="impact">' + h(it.impact) + '</span>' : '') + '</li>';
        }).join('') + '</ul>' : '<p class="muted small">항목이 없습니다.</p>') +
        '</div>';
    }).join('') + '</div>';
  }

  function deptSummaryHtml() {
    return '<div class="card"><div class="card-head"><h2>부서별 보고</h2><button class="link" data-act="go" data-v="dept">자세히 보기 →</button></div>' +
      '<div class="dept-mini">' + ['marketing', 'sales', 'support', 'finance'].map(function (d) {
        var r = state.deptReports[d], meta = D.DEPT_META[d];
        if (!r) return '';
        return '<button class="dept-mini-card" data-act="go" data-v="dept">' +
          '<span class="dept-mini-name"><i style="--c:' + meta.color + '"></i>' + meta.label + '</span>' +
          '<b>' + h(r.headline) + '</b>' +
          '<em>' + (r.stuck && r.stuck.length ? r.stuck[0] : '특이 이슈 없음') + '</em>' +
          '</button>';
      }).join('') + '</div></div>';
  }

  function gapSummaryHtml() {
    var gaps = state.gaps.slice(0, 3);
    if (!gaps.length) return '';
    return '<div class="card"><div class="card-head"><h2>숫자 대조 · 결정할 일</h2><button class="link" data-act="go" data-v="decide">해결안 전체 →</button></div>' +
      '<div class="gap-mini">' + gaps.map(function (g) {
        return '<div class="gap-row">' +
          '<div class="gap-title"><span class="gap-num">' + g.num + '</span><b>' + h(g.short) + '</b>' + badge(g.severity) + '</div>' +
          '<div class="gap-bar"><div class="bar"><i style="width:' + Math.min(100, Math.round((g.gapPct || 0) * 100)) + '%"></i></div>' +
          '<span>' + (g.money ? A.short(g.money.amount) + ' 영향' : pctText(g.gapPct) + ' 차이') + '</span></div>' +
          '<button class="btn small" data-act="goto-decision" data-v="' + g.id + '">A/B 보기</button>' +
          '</div>';
      }).join('') + '</div></div>';
  }

  function agentLineHtml() {
    var ok = state.agents.filter(function (a) { return a.state === 'ok' || a.state === 'ready'; }).length;
    var warn = state.agents.filter(function (a) { return a.state === 'warn'; }).length;
    return '<div class="agent-line"><span class="agent-dots">' + state.agents.map(function (a) {
      return '<i class="' + a.state + '" title="' + h(a.code + ' ' + a.name + ' · ' + a.note) + '"></i>';
    }).join('') + '</span>' +
      '<span class="muted small">' + state.agents.length + ' AI 에이전트 · 정상 ' + ok + ' · 확인 ' + warn + '</span>' +
      '<button class="link" data-act="agent">점검단 보기</button></div>';
  }

  function outputPanelHtml() {
    if (!hasData()) {
      return '<div class="side-card"><div class="side-head"><span class="step-dot">3</span><div><h2>받을 문서</h2><p>점검이 끝나면 여기에 생깁니다.</p></div></div>' +
        '<div class="out-placeholder">' + ['Word 보고서', 'Excel 표', 'PPT 보고', '메일 초안'].map(function (t) {
          return '<div class="out-ghost"><span>📄</span>' + t + '</div>';
        }).join('') + '</div></div>';
    }
    var docs = [
      { k: 'docx', ico: '📝', name: 'Word 보고서', desc: '결재란·요약·표 포함' },
      { k: 'xlsx', ico: '📊', name: 'Excel 표', desc: (function () { var n = (buildModels().excel || []).length; return (n ? n + '시트' : '4시트') + ' · 수식 포함'; })() },
      { k: 'pptx', ico: '📈', name: 'PPT 보고', desc: '16:9 · 네이티브 표' },
      { k: 'mail', ico: '✉️', name: '메일 초안', desc: '결론 우선 · 회신 기한' }
    ];
    var doc = buildModels().doc;
    return '<div class="side-card">' +
      '<div class="side-head"><span class="step-dot">3</span><div><h2>받을 문서</h2><p>눌러서 바로 내려받으세요.</p></div></div>' +
      '<div class="out-list">' + docs.map(function (d) {
        return '<button class="out-item" data-act="download" data-v="' + d.k + '"><span>' + d.ico + '</span><div><b>' + d.name + '</b><em>' + d.desc + '</em></div><i>↓</i></button>';
      }).join('') + '</div>' +
      '<div class="mini-doc"><span class="mini-label">미리보기</span><b>' + h(doc.title) + '</b><p>' + h(C.truncate(doc.lead || '', 96)) + '</p>' +
      '<button class="btn ghost small block" data-act="go" data-v="docs">문서·메일 크게 보기 →</button></div>' +
      '</div>' +
      '<div class="side-card log-mini"><h3>실행 기록</h3>' +
      (state.log.length ? '<ul>' + state.log.slice(0, 4).map(function (l) { return '<li><time>' + h(l.time) + '</time>' + h(l.text) + '</li>'; }).join('') + '</ul>' : '<p class="muted small">아직 기록이 없습니다.</p>') +
      '</div>';
  }

  function promptPreviewHtml() {
    var m = buildModels();
    var first = state.prompt.docs[0];
    if (!first || first === 'xlsx') return xlsxPreview(m.excel);
    if (first === 'pptx') return pptPreview(m.ppt);
    if (first === 'mail') return mailPreview(m.mail);
    return docPreview(m.doc);
  }

  /* ------------------------------------------------------------- 프롬프트 결과 */
  var FILE_KIND_LABEL = { pdf: 'PDF', pptx: 'PowerPoint', docx: 'Word', xlsx: 'Excel', table: '표', doc: '글 문서', text: '글 문서', image: '사진', json: 'JSON' };

  /** 지금 참조 중인 파일 — 프롬프트 모드에서도 한눈에 보이게 */
  function refFilesHtml() {
    var fp = state.filePlan;
    if (!fp) return '';
    var infos = (state.fileRefs || []).filter(function (f) { return f && f.ok !== false; });
    var items = infos.map(function (f) {
      var kind = FILE_KIND_LABEL[f.kind] || f.kind || '파일';
      return '<li><b>' + h(f.name) + '</b><em>' + h(kind + (f.note ? ' · ' + f.note : '')) + '</em></li>';
    }).join('');
    var summary = fp.mode === 'doc'
      ? '문서 ' + (fp.pageCount ? fp.pageCount + (fp.kind === 'pptx' ? '장' : '쪽') + ' · ' : '') + '소제목 ' + fp.sections.length + '개 · 표 ' + fp.tableCount + '개를 읽었습니다'
      : '원본 ' + C.fmtNum(fp.table.rows.length) + '행 × ' + fp.table.headers.length + '열 유지 · 계산 열 ' + fp.table.added.length + '개 추가';
    return '<div class="ref-box">' +
      '<div class="ref-head"><span class="pill ok">이 파일 기준으로 만듭니다</span></div>' +
      (items ? '<ul class="ref-list">' + items + '</ul>' : '<p class="ref-name">' + h(fp.fileName) + '</p>') +
      '<p class="ref-sum">' + h(summary) + '</p>' +
      '</div>';
  }

  /** 데이터 파일 + 프롬프트일 때 — 실제 들어간 수식을 그대로 보여 준다 */
  function fileFormulaDocHtml() {
    var fp = state.filePlan;
    if (!fp || fp.mode !== 'data') return '';
    var t = fp.table;
    var codes = t.added.slice(0, 3).map(function (a) {
      return '<code>' + h(a.name) + ' =' + h(a.formula(2)) + '</code>';
    }).join('');
    var agg = '<code>집계 =COUNTA · COUNTIF · AVERAGE · MAX · MIN</code>';
    return '<div class="mini-doc"><span class="mini-label">들어 있는 수식 (' + t.added.length + '개)</span>' +
      (codes || '<code>추가 계산 열 없음 — 원본만 옮겼습니다</code>') + agg +
      '<p class="muted small">원본 ' + C.fmtNum(t.rows.length) + '행의 값은 그대로 두었습니다. 점수를 고치면 판정·집계가 다시 계산됩니다.</p></div>';
  }

  function promptRuleBoxHtml(p) {
    if (!p.rule) return '';
    var applied = p.ruleSource === '첨부 파일'
      ? (state.filePlan && state.filePlan.mode === 'data'
        ? '올린 파일 ' + C.fmtNum(state.filePlan.table.rows.length) + '행의 「' + state.filePlan.table.targetName + '」 열에 적용했습니다.'
        : '첨부 파일에 적용했습니다.')
      : (p.ruleSource === '본문 명단' ? '요청에 적힌 명단 ' + (p.ruleRows || []).length + '명에 적용했습니다.' : '빈 입력 양식 12행으로 만들었습니다.');
    return '<div class="rule-box"><b>조건식을 찾았어요</b><span>' + h(p.rule.sample || '') + '</span><em>' + h(applied) + '</em></div>';
  }

  /** 왼쪽 요약 — 파일을 올렸으면 파일 기준 값으로 바꾼다 */
  function planReqListHtml(p, label) {
    var fp = state.filePlan;
    var rows = [];
    if (fp && fp.mode === 'doc') {
      rows.push(['원본', fp.fileName]);
      rows.push(['문서', p.docs.map(function (d) { return label[d][0]; }).join(' · ')]);
      rows.push(['읽은 양', (fp.pageCount ? fp.pageCount + (fp.kind === 'pptx' ? '장' : '쪽') + ' · ' : '') + '소제목 ' + fp.sections.length + '개']);
      rows.push(['표', fp.tableCount + '개']);
      rows.push(['제목', fp.title]);
    } else if (fp && fp.mode === 'data') {
      var t = fp.table;
      rows.push(['원본', fp.fileName]);
      rows.push(['문서', p.docs.map(function (d) { return label[d][0]; }).join(' · ')]);
      rows.push(['행·열', C.fmtNum(t.rows.length) + '행 × ' + t.headers.length + '열']);
      rows.push(['대상 열', t.targetName + (t.threshold === null ? '' : ' · ' + t.threshold + ' 이상')]);
      rows.push(['추가한 열', t.added.length ? t.added.map(function (a) { return a.name; }).join(' · ') : '없음']);
    } else {
      rows.push(['주제', p.topic]);
      rows.push(['문서', p.docs.map(function (d) { return label[d][0]; }).join(' · ')]);
      rows.push(['종류', p.kindLabel]);
      rows.push(['기간', p.weeks + '주']);
      rows.push(['대상', p.audience.label]);
    }
    return '<dl class="req-list">' + rows.map(function (r) {
      return '<div><dt>' + h(r[0]) + '</dt><dd>' + h(r[1]) + '</dd></div>';
    }).join('') + '</dl>';
  }

  function promptWorkspaceHtml() {
    var p = state.prompt;
    var eplan = p.excelPlan;
    var label = { docx: ['Word', '보고서 · 결재란', '📝'], pptx: ['PowerPoint', '보고용 16:9', '📈'], xlsx: ['Excel', '피벗·차트·대시보드', '📊'], mail: ['메일 초안', '검토 요청', '✉️'] };
    if (eplan) return planWorkspaceHtml(p, eplan, label);
    return '<div class="workspace">' +
      '<aside class="ws-side"><div class="side-card">' +
      '<div class="side-head"><span class="step-dot">1</span><div><h2>' + (state.filePlan ? '이 파일을 이렇게 읽었어요' : '요청을 이렇게 이해했어요') + '</h2><p>' + (state.filePlan ? '파일을 바꾸거나 요청을 다시 쓰면 바로 반영됩니다.' : '다르면 다시 써 주세요.') + '</p></div></div>' +
      refFilesHtml() +
      planReqListHtml(p, label) +
      promptRuleBoxHtml(p) +
      miniDropHtml(state.filePlan ? '다른 파일로 바꾸기 · 추가' : '이 요청에 파일·사진 붙이기') +
      photoNoteHtml() +
      '<button class="btn ghost block" data-act="prompt-reset">요청 다시 쓰기</button>' +
      '</div></aside>' +
      '<section class="ws-main">' +
      '<div class="center-head"><div class="center-title"><span class="step-dot">2</span><h1>' + h(p.title) + '</h1></div>' +
      '<div class="center-actions"><button class="btn ghost small" data-act="go" data-v="docs">크게 보기</button></div></div>' +
      '<div class="req-preview">' + promptPreviewHtml() + '</div>' +
      '<div class="preview-foot"><span class="muted small">문서 전체는 「문서·메일 받기」에서 크게 볼 수 있습니다.</span>' +
      '<button class="btn ghost small" data-act="go" data-v="docs">전체 보기 →</button></div>' +
      '</section>' +
      '<aside class="ws-side right"><div class="side-card">' +
      '<div class="side-head"><span class="step-dot">3</span><div><h2>받을 문서</h2><p>요청하신 ' + p.docs.length + '종입니다.</p></div></div>' +
      '<div class="out-list">' + p.docs.map(function (d) {
        return '<button class="out-item" data-act="download" data-v="' + d + '"><span>' + label[d][2] + '</span><div><b>' + label[d][0] + '</b><em>' + label[d][1] + '</em></div><i>↓</i></button>';
      }).join('') + '</div>' +
      (state.filePlan && state.filePlan.mode === 'data' ? fileFormulaDocHtml() :
        (state.filePlan ? '<div class="mini-doc"><span class="mini-label">원본</span><p>' + h(state.filePlan.fileName) + ' 의 문장과 수치를 그대로 옮겼습니다. 새 수치는 만들지 않았습니다.</p></div>' :
        (p.rule ? '<div class="mini-doc"><span class="mini-label">들어 있는 수식</span>' +
        '<code>D6 =' + h(O.judgmentFormula(p.rule, 'C').replace(/\{r\}/g, '6').replace(/</g, '<')) + '</code>' +
        '<code>합격 인원 =COUNTIF(D6:D17,"' + h(p.rule.passLabel) + '")</code>' +
        '<code>평균 =AVERAGE(C6:C17)</code>' +
        '<p class="muted small">점수를 바꾸면 판정이 자동으로 다시 계산됩니다.</p></div>'
        : '<div class="mini-doc"><span class="mini-label">안내</span><p>첨부 데이터가 없어 수치는 비워 두었습니다. 필요한 값만 채우면 됩니다.</p></div>'))) +
      '</div></aside>' +
      '</div>';
  }

  /* 피벗·대시보드 요청 결과 — 왼쪽에 무엇으로 읽었는지, 가운데에 표·차트 */
  function planWorkspaceHtml(p, plan, label) {
    var m = plan.meta || {};
    var sheets = plan.sheets || [];
    return '<div class="workspace">' +
      '<aside class="ws-side"><div class="side-card">' +
      '<div class="side-head"><span class="step-dot">1</span><div><h2>이렇게 만들었어요</h2><p>필요하면 한 줄 더 적어 주세요.</p></div></div>' +
      '<dl class="req-list">' +
      '<div><dt>행 기준</dt><dd>' + h(m.rowField || '—') + '</dd></div>' +
      '<div><dt>열 기준</dt><dd>' + h(m.colField || '없음(행만)') + '</dd></div>' +
      '<div><dt>값</dt><dd>' + h((m.values || []).map(function (v) { return v.caption || v.field; }).join(' · ')) + '</dd></div>' +
      '<div><dt>원본</dt><dd>' + h(m.isExample ? '예시 값 ' + C.fmtNum(m.rows || 0) + '행' : (m.source || '') + ' ' + C.fmtNum(m.rows || 0) + '행') + '</dd></div>' +
      '<div><dt>시트</dt><dd>' + h(sheets.map(function (s) { return s.name; }).join(' · ')) + '</dd></div>' +
      '</dl>' +
      '<div class="plan-badges"><span class="pill ok">피벗 테이블</span><span class="pill">차트 ' + (plan.charts || []).length + '개</span><span class="pill">수식 ' + (plan.formulas || []).length + '개</span></div>' +
      (m.fieldNote ? '<p class="side-hint">' + h(m.fieldNote) + '</p>' : '') +
      (m.isExample ? '<p class="side-hint">표시된 숫자는 기능을 보여 드리기 위한 <b>예시 값</b>입니다. [원본 데이터] 시트의 값을 실제 값으로 바꾸면 피벗·차트·KPI 가 함께 바뀝니다.</p>' : '') +
      miniDropHtml('이 요청에 파일·사진 붙이기') +
      photoNoteHtml() +
      '<button class="btn ghost block" data-act="prompt-reset">요청 다시 쓰기</button>' +
      '</div></aside>' +
      '<section class="ws-main">' +
      '<div class="center-head"><div class="center-title"><span class="step-dot">2</span><h1>' + h(p.title) + '</h1></div>' +
      '<div class="center-actions"><button class="btn ghost small" data-act="go" data-v="docs">크게 보기</button></div></div>' +
      '<div class="req-preview">' + xlsxPreview(sheets) + '</div>' +
      '<div class="preview-foot"><span class="muted small">엑셀에서 열면 피벗이 원본 기준으로 자동 새로 고침됩니다.</span>' +
      '<button class="btn ghost small" data-act="go" data-v="docs">전체 보기 →</button></div>' +
      '</section>' +
      '<aside class="ws-side right"><div class="side-card">' +
      '<div class="side-head"><span class="step-dot">3</span><div><h2>받을 파일</h2><p>프롬프트 한 줄로 만든 엑셀입니다.</p></div></div>' +
      '<div class="out-list"><button class="out-item" data-act="download" data-v="xlsx"><span>📊</span><div><b>Excel</b><em>피벗 · 대시보드 · 5시트</em></div><i>↓</i></button></div>' +
      '<div class="mini-doc"><span class="mini-label">들어 있는 수식</span>' +
      (plan.formulas || []).slice(0, 4).map(function (f) {
        return '<code>' + h(f.cell.split('!').pop()) + ' =' + h(C.truncate(f.formula, 46)) + '</code>';
      }).join('') +
      '<p class="muted small">수식을 몰라도 됩니다. 칸만 채우면 다시 계산됩니다.</p></div>' +
      '</div></aside>' +
      '</div>';
  }

  /* -------------------------------------------------------------- 부서 보고 */
  function viewDept() {
    if (state.mode !== 'prompt' && amode() === 'generic') return viewGenericDept();
    if (state.mode !== 'prompt' && amode() === 'doc') return viewDocSummary('dept');
    if (state.mode === 'prompt') return modeMismatch('문서 작성 모드예요', '부서별 점검은 회사 데이터가 있어야 합니다. 문서는 「문서·메일 받기」에서 확인하세요.');
    if (!hasData()) return '<div class="page">' + emptyCard('아직 점검하지 않았어요', '데이터를 넣고 점검을 실행하면 부서 4곳의 오늘 보고가 나옵니다.', '<button class="btn primary" data-act="go" data-v="home">데이터 넣으러 가기</button>') + '</div>';
    var order = ['marketing', 'sales', 'support', 'finance'];
    return '<div class="page"><div class="page-head"><h1>부서 보고</h1><p>부서 AI 팀장 4명이 오늘 한 일·막힌 일·내일 할 일을 정리했습니다. 모든 숫자는 올린 데이터에서 계산했습니다.</p></div>' +
      '<div class="dept-grid">' + order.map(function (d) {
        var r = state.deptReports[d];
        var meta = D.DEPT_META[d];
        if (!r) return '';
        return '<article class="card dept-card">' +
          '<div class="dept-head"><span class="dept-code" style="--c:' + meta.color + '">' + meta.agent + '</span><div><h2>' + meta.label + ' <small>AI 팀장</small></h2><p>' + h(r.subtitle) + '</p></div></div>' +
          '<p class="dept-headline">' + h(r.headline) + '</p>' +
          '<div class="dept-kpis">' + r.kpis.slice(0, 4).map(function (k) {
            return '<div class="dk"><span>' + h(k.label) + '</span><b>' + h(k.value) + '</b>' + deltaHtml(k.delta) + '</div>';
          }).join('') + '</div>' +
          '<div class="lists">' +
          listBlock('오늘 한 일', r.done, 'ok') +
          listBlock('막힌 일', r.stuck, 'warn') +
          listBlock('다음 할 일', r.next, 'next') +
          '</div>' +
          (r.missing && r.missing.length ? '<p class="coverage">데이터에 없어 계산하지 않은 항목: ' + h(r.missing.join(', ')) + '</p>' : '') +
          dimTable(r) +
          '</article>';
      }).join('') + '</div></div>';
  }

  function listBlock(title, items, cls) {
    if (!items || !items.length) return '<div class="list-block ' + cls + '"><h4>' + title + '</h4><p class="muted">없음</p></div>';
    return '<div class="list-block ' + cls + '"><h4>' + title + '</h4><ul>' + items.slice(0, 4).map(function (t) { return '<li>' + h(t) + '</li>'; }).join('') + '</ul></div>';
  }

  function dimTable(r) {
    if (!r.dims || !r.dims.length) return '';
    var keys = Object.keys(r.dims[0]).filter(function (k) { return k !== 'name'; });
    var labels = { leads: '리드', mql: 'MQL', sql: 'SQL', spend: '지출', calls: '통화', meetings: '미팅', proposals: '제안', won: '계약', wonAmount: '계약금액', ticketsIn: '문의', resolved: '해결', firstResponse: '첫응답', csat: 'CSAT', tasksDone: '완료', blocked: '지연', cycle: '평균처리' };
    return '<div class="table-wrap mini"><table><thead><tr><th>' + h(r.dimLabel || '구분') + '</th>' +
      keys.map(function (k) { return '<th class="num">' + h(labels[k] || k) + '</th>'; }).join('') + '</tr></thead><tbody>' +
      r.dims.slice(0, 8).map(function (row) {
        return '<tr><td>' + h(row.name) + '</td>' + keys.map(function (k) {
          var v = row[k];
          if (v === null || v === undefined) return '<td class="num">—</td>';
          if (k === 'wonAmount' || k === 'spend') return '<td class="num">' + h(A.short(v)) + '</td>';
          if (k === 'firstResponse' || k === 'cycle') return '<td class="num">' + Math.round(v) + '분</td>';
          if (k === 'csat') return '<td class="num">' + Number(v).toFixed(2) + '</td>';
          if (k === 'leads' || k === 'mql' || k === 'sql' || k === 'calls' || k === 'meetings' || k === 'proposals' || k === 'won' || k === 'ticketsIn' || k === 'resolved' || k === 'tasksDone' || k === 'blocked') return '<td class="num">' + C.fmtNum(v) + '</td>';
          return '<td class="num">' + h(String(v)) + '</td>';
        }).join('') + '</tr>';
      }).join('') + '</tbody></table></div>';
  }

  /* -------------------------------------------------------------- 숫자 대조 */
  function viewGaps() {
    if (state.mode !== 'prompt' && amode() === 'generic') return viewGenericGaps();
    if (state.mode !== 'prompt' && amode() === 'doc') return viewDocSummary('gaps');
    if (state.mode === 'prompt') return modeMismatch('문서 작성 모드예요', '숫자 대조는 회사 데이터가 있어야 합니다. 요청 문서는 「문서·메일 받기」에 있어요.');
    if (!hasData()) return '<div class="page">' + emptyCard('아직 점검하지 않았어요', '데이터를 넣으면 마케팅↔영업, 영업↔재무, 고객지원↔운영 숫자를 맞대어 차이를 찾습니다.', '<button class="btn primary" data-act="go" data-v="home">데이터 넣으러 가기</button>') + '</div>';
    var g = state.gaps;
    return '<div class="page">' +
      '<div class="page-head"><h1>부서 간 숫자 대조</h1><p>한 부서 보고만으로는 안 보이는 차이를 찾습니다. 예: 마케팅 리드 264 vs 영업 통화 86 → 178건이 어디로 갔지?</p></div>' +
      '<div class="jev card">' +
      '<div class="jev-head"><span class="jev-badge">JEV</span><div><h2>총괄 교차검증</h2><p>' + h(state.brief.verdictLine) + '</p></div></div>' +
      '<div class="jev-stats"><div><b>' + g.length + '</b><span>찾은 차이</span></div><div><b>' + g.filter(function (x) { return x.severity === 'high'; }).length + '</b><span>오늘 결정 필요</span></div><div><b>' + (state.metrics.meta.coverage.marketing.have + state.metrics.meta.coverage.sales.have + state.metrics.meta.coverage.support.have + state.metrics.meta.coverage.finance.have + state.metrics.meta.coverage.ops.have) + '</b><span>확인된 지표</span></div></div>' +
      '</div>' +
      (g.length ? g.map(gapCardHtml).join('') : emptyCard('부서 간 수치가 서로 맞습니다', '오늘 데이터에서는 어긋난 숫자를 찾지 못했습니다. 새 데이터로 다시 점검해 보세요.', '<button class="btn ghost" data-act="run-again">다시 점검</button>')) +
      '</div>';
  }

  function gapCardHtml(g) {
    var max = Math.max(g.a.value || 0, g.b.value || 0) || 1;
    return '<article class="card gap-card" id="gap-' + g.id + '">' +
      '<div class="gap-card-head"><span class="gap-num">' + g.num + '</span>' +
      '<div class="gap-card-title"><h2>' + h(g.title) + '</h2><p>' + h(g.auditor) + ' · ' + h(g.a.src) + ' ↔ ' + h(g.b.src) + '</p></div>' + badge(g.severity) + '</div>' +
      '<div class="compare">' +
      '<div class="cmp"><span>' + h(g.a.label) + '</span><b>' + C.fmtNum(g.a.value) + g.a.unit + '</b><div class="bar"><i style="width:' + Math.round((g.a.value / max) * 100) + '%"></i></div></div>' +
      '<div class="cmp-gap"><span>차이</span><b>' + C.fmtNum(g.gap) + g.gapUnit + '</b><em>' + pctText(g.gapPct) + '</em></div>' +
      '<div class="cmp b"><span>' + h(g.b.label) + '</span><b>' + C.fmtNum(g.b.value) + g.b.unit + '</b><div class="bar b"><i style="width:' + Math.round((g.b.value / max) * 100) + '%"></i></div></div>' +
      '</div>' +
      '<div class="evidence">' + g.evidence.map(function (e) {
        return '<div class="ev"><span>' + h(e.text) + '</span>' + (e.calc ? '<code>' + h(e.calc) + '</code>' : '') + '</div>';
      }).join('') + '</div>' +
      (g.money ? '<div class="money"><div><span>' + h(g.money.label) + '</span><b>' + moneyText(g.money.amount) + '</b></div>' +
        '<p>계산: ' + h(g.money.calc) + (g.money.basis ? ' · 근거: ' + h(g.money.basis) : '') + ' <span class="tag">' + (g.money.kind === 'measured' ? '실측' : '추정') + '</span></p></div>' : '') +
      '<div class="gap-actions"><button class="btn primary small" data-act="goto-decision" data-v="' + g.id + '">이 차이의 A/B 안 보기 →</button></div>' +
      '</article>';
  }

  /* ----------------------------------------------------------- 해결안 선택 */
  function viewDecide() {
    if (state.mode === 'prompt') return modeMismatch('문서 작성 모드예요', 'A/B 결정은 데이터 점검에서 나옵니다. 지금은 요청하신 문서를 받아 보세요.');
    if (!hasData()) return '<div class="page">' + emptyCard('결정할 항목이 아직 없어요', '먼저 점검을 실행하면 차이마다 A/B 두 가지 해결안이 만들어집니다.', '<button class="btn primary" data-act="go" data-v="home">데이터 넣으러 가기</button>') + '</div>';
    var list = state.proposals;
    var approved = list.filter(function (p) { return p.status === 'approved'; }).length;
    var headTitle = amode() === 'dept' ? '해결안 선택' : (amode() === 'doc' ? '문서 활용안 선택' : '개선안 선택');
    var headDesc = amode() === 'dept'
      ? '각 차이마다 두 가지 안을 준비했습니다. 고른 안만 담당·기한이 붙어 실행됩니다.'
      : '확인이 필요한 점마다 두 가지 안을 준비했습니다. 고른 안만 담당·기한이 붙어 실행됩니다.';
    return '<div class="page">' +
      '<div class="page-head"><h1>' + headTitle + '</h1><p>' + headDesc + ' 승인 ' + approved + ' / ' + list.length + '건</p></div>' +
      (list.length ? list.map(decisionCardHtml).join('') : emptyCard('결정할 항목이 없습니다', '오늘 데이터에서는 갭이 발견되지 않았습니다.', '')) +
      '</div>';
  }

  function decisionCardHtml(p) {
    var approvedOpt = p.options.filter(function (o) { return o.id === p.selected; })[0];
    var status = p.status === 'approved'
      ? '<span class="badge ok">승인됨 · ' + p.selected + '안</span>'
      : '<span class="badge warn">결정 대기</span>';
    return '<article class="card decision ' + (p.status === 'approved' ? 'approved' : '') + '" id="dec-' + p.id + '">' +
      '<div class="dec-head"><div><span class="dec-num">' + p.id + '</span><h2>' + h(p.title) + '</h2></div>' + status + '</div>' +
      '<p class="dec-problem">' + h(p.problem) + '</p>' +
      (p.loss ? '<div class="dec-loss"><span>예상 손실</span><b>' + moneyText(p.loss.amount) + '</b><em>' + h(p.loss.calc) + '</em></div>' : '') +
      '<div class="options">' + p.options.map(function (o) {
        var chosen = p.selected === o.id;
        var rec = p.recommend === o.id;
        return '<div class="option ' + (chosen ? 'chosen' : '') + ' ' + (rec ? 'rec' : '') + '">' +
          (rec ? '<span class="rec-tag">추천</span>' : '') +
          '<div class="opt-head"><span class="opt-id">' + o.id + '안</span><h3>' + h(o.name) + '</h3></div>' +
          '<p>' + h(o.summary) + '</p>' +
          '<dl>' +
          '<div><dt>기대 효과</dt><dd>' + (o.impact && o.impact.amount ? A.short(o.impact.amount) : (o.impact ? o.impact.label : '—')) + '</dd></div>' +
          '<div><dt>투입</dt><dd>' + h(o.effort) + '</dd></div>' +
          '<div><dt>시점</dt><dd>' + h(o.when) + '</dd></div>' +
          '<div><dt>위험</dt><dd>' + h(o.risk) + '</dd></div>' +
          '</dl>' +
          '<div class="opt-steps"><span>실행 과제 ' + o.steps.length + '개</span><ul>' + o.steps.map(function (s) { return '<li>' + h(s.title) + '</li>'; }).join('') + '</ul></div>' +
          '<button class="btn ' + (chosen ? 'ok' : (rec ? 'primary' : 'ghost')) + ' block" data-act="approve" data-p="' + p.id + '" data-o="' + o.id + '"' + (p.status === 'approved' && chosen ? ' disabled' : '') + '>' +
          (chosen ? '✓ 이 안으로 승인됨' : '이 안으로 결정하기') + '</button>' +
          '</div>';
      }).join('') + '</div>' +
      '<div class="dec-reason"><b>추천 이유</b><p>' + h(p.reason) + '</p></div>' +
      (p.status === 'approved' ? '<div class="dec-exec"><b>실행</b>' +
        '<button class="btn small" data-act="download" data-v="docx">Word로 받기</button>' +
        '<button class="btn small" data-act="download" data-v="pptx">PPT로 받기</button>' +
        '<button class="btn small" data-act="goto-mail">메일 초안 보기</button>' +
        '<button class="btn small ghost" data-act="connector-open" data-v="jira">태스크보드에 만들기</button>' +
        '<button class="btn small ghost" data-act="connector-open" data-v="slack">팀 채팅에 알리기</button>' +
        '<span class="muted small">' + (approvedOpt ? '담당 ' + approvedOpt.steps[0].owner + ' · ' + approvedOpt.when : '') + '</span></div>' : '') +
      '</article>';
  }

  /* --------------------------------------------------------- 문서·메일 받기 */
  function viewDocs() {
    if (state.mode === 'prompt' && !state.prompt) return modeMismatch('아직 요청한 문서가 없어요', '「오늘의 점검」에서 글로 요청하기를 눌러 주세요.');
    if (state.mode !== 'prompt' && !hasData()) return '<div class="page">' + emptyCard('아직 만들 문서가 없어요', '데이터를 넣고 점검을 실행하면 Excel·Word·PPT·메일 초안이 만들어집니다.', '<button class="btn primary" data-act="go" data-v="home">데이터 넣으러 가기</button>') + '</div>';
    var models = buildModels();
    var tab = state.docTab || 'docx';
    var allTabs = [
      { id: 'docx', label: 'Word 보고서', ico: '📝' },
      { id: 'pptx', label: 'PPT 보고', ico: '📈' },
      { id: 'xlsx', label: 'Excel 표', ico: '📊' },
      { id: 'mail', label: '메일 초안', ico: '✉️' }
    ];
    var tabs = state.mode === 'prompt'
      ? allTabs.filter(function (t) { return (state.prompt.docs || []).indexOf(t.id) >= 0; })
      : allTabs;
    return '<div class="page">' +
      '<div class="page-head"><h1>문서·메일 받기</h1><p>' + (state.mode === 'prompt'
        ? (state.prompt.excelPlan
          ? '프롬프트 한 줄로 만든 엑셀입니다. 피벗 테이블 · 네이티브 차트 · 조건부 서식 · 드롭다운이 들어 있고, 수식은 이미 채워져 있습니다.'
          : '요청만으로 만든 문서입니다. 수치는 비워 두었고, 채우면 엑셀에서 자동 계산됩니다.')
        : '점검 결과를 대기업 보고 형식으로 정리했습니다. 미리보기에서 제목·요약을 고치면 파일에 반영됩니다.') + '</p></div>' +
      '<div class="doc-tabs">' + tabs.map(function (t) {
        return '<button class="doc-tab ' + (tab === t.id ? 'active' : '') + '" data-act="doc-tab" data-v="' + t.id + '"><span>' + t.ico + '</span>' + t.label + '</button>';
      }).join('') + '</div>' +
      '<div class="doc-toolbar">' +
      '<button class="btn primary" data-act="download" data-v="' + tab + '">' + (tab === 'mail' ? '메일 초안 복사' : '내려받기 (.') + (tab === 'mail' ? '' : tab) + (tab === 'mail' ? '' : ')') + '</button>' +
      (tab === 'pptx' ? '<button class="btn ghost" data-act="design-toggle">디자인 바꾸기</button>' : '') +
      (state.settings.aiKey ? '<button class="btn ghost" data-act="ai-polish">문장 다듬기 (AI)</button>' : '') +
      (tab === 'mail' ? '<button class="btn ghost" data-act="mail-copy">본문 복사</button><button class="btn ghost" data-act="gmail">Gmail 작성 창</button><button class="btn ghost" data-act="mailto">메일 앱</button><button class="btn ghost" data-act="connector-open" data-v="gmail">연결해서 바로 보내기</button>' : '') +
      '<span class="muted small">' + (tab === 'docx' ? '제목과 요약은 미리보기에서 직접 고칠 수 있어요' : tab === 'pptx' ? '네이티브 표 · 16:9 · 디자인 ' + ATC.design.current(state).name : tab === 'xlsx' ? (state.prompt && state.prompt.excelPlan ? '피벗 · 차트 ' + state.prompt.excelPlan.charts.length + '개 · 조건부 서식 · 드롭다운 포함' : '수식 · 서식 · 자동 필터 · 틀 고정 포함') : '받는 사람은 고급 설정에서 바꿀 수 있어요') + '</span>' +
      '</div>' +
      (tab === 'pptx' ? pptPickerHtml() : '') +
      '<div class="doc-preview">' + (tab === 'docx' ? docPreview(models.doc) : tab === 'pptx' ? pptPreview(models.ppt) : tab === 'xlsx' ? xlsxPreview(models.excel) : mailPreview(models.mail)) + '</div>' +
      '<div class="card log-card"><div class="card-head"><h2>실행 기록</h2><span class="muted small">실제로 누른 것만 기록합니다</span></div>' +
      (state.log.length ? '<ul class="log">' + state.log.map(function (l) { return '<li><time>' + h(l.time) + '</time><span class="log-' + h(l.kind) + '">' + h(l.text) + '</span></li>'; }).join('') + '</ul>' : '<p class="muted">아직 기록이 없습니다.</p>') +
      '</div></div>';
  }

  function modeMismatch(title, desc) {
    return '<div class="page">' + emptyCard(title, desc,
      '<button class="btn primary" data-act="reset">데이터 점검으로 전환</button><button class="btn ghost" data-act="go" data-v="docs">문서 보기</button>') + '</div>';
  }

  /* ------------------------------------------------------------- 고급 설정 */
  function viewAdvanced() {
    var p = state.profile;
    return '<div class="page">' +
      '<div class="page-head"><h1>고급 설정</h1><p>처음 쓰는 분은 건드리지 않아도 됩니다. 회사 정보·외부 연결·AI 키를 여기서 설정합니다.</p></div>' +
      '<div class="acc">' +
      accItem('profile', '① 회사·작성자 정보', '문서 표지, 메타 표, 메일 서명에 쓰입니다.', true,
        '<div class="form-grid">' +
        field('회사명', 'company', p.company) +
        field('부서', 'department', p.department) +
        field('작성자', 'author', p.author) +
        field('받는 사람(메일)', 'mailTo', p.mailTo, 'email', '예: ceo@company.com') +
        field('참조(메일)', 'mailCc', p.mailCc, 'email', '쉼표로 구분') +
        field('첫 응답 목표(분)', 'slaMinutes', p.slaMinutes, 'number') +
        '</div>' +
        '<div class="form-grid"><div class="field wide"><label>메일 서명</label><textarea data-profile="signature" rows="2" placeholder="예) 한울상사 경영지원 박영준 · 010-0000-0000">' + h(p.signature || '') + '</textarea></div></div>' +
        '<button class="btn primary" data-act="save-profile">저장</button>') +
      accItem('connectors', '② 외부 프로그램 연결', 'CRM·태스크보드·팀 채팅·메일로 결과를 보냅니다. 기본은 읽기 전용 안전장치가 켜져 있습니다.', false,
        connectorsHtml()) +
      accItem('ai', '③ AI 키 (선택)', '키가 없어도 모든 계산과 문서 생성이 됩니다. 키를 넣으면 요약 문장을 AI로 다듬을 수 있습니다.', false,
        '<div class="form-grid">' +
        '<div class="field wide"><label>API 주소</label><input data-ai="aiBase" value="' + h(state.settings.aiBase) + '" placeholder="https://api.openai.com/v1"></div>' +
        '<div class="field"><label>모델</label><input data-ai="aiModel" value="' + h(state.settings.aiModel) + '" placeholder="gpt-4o-mini"></div>' +
        '<div class="field"><label>API 키</label><input data-ai="aiKey" type="password" value="' + h(state.settings.aiKey) + '" placeholder="sk-..."></div>' +
        '</div><p class="muted small">키는 이 브라우저(localStorage)에만 저장되며 서버로 보내지 않습니다.</p>' +
        '<button class="btn ghost" data-act="ai-test">연결 테스트</button> <button class="btn primary" data-act="save-ai">저장</button>' +
        '<details class="prompt-rules"><summary>AI에 넣는 문체 규칙 보기</summary><pre class="code block">' + h(ATC.style.SYSTEM_PROMPT) + '</pre></details>') +
      accItem('auto', '④ 매일 아침 자동 실행', '브라우저가 닫혀 있으면 자동 실행되지 않습니다. Pickle 예약 작업이나 서버 cron에 이 화면을 연결해야 합니다.', false,
        '<div class="form-grid"><div class="field"><label>희망 시각</label><input data-auto="autoTime" type="time" value="' + h(state.settings.autoTime) + '"></div></div>' +
        '<p class="muted small">지금은 설정만 저장합니다. 자동 실행은 아래 주소를 예약 작업에 연결해 주세요.</p>' +
        '<code class="code">' + h(location.origin + location.pathname) + '</code>' +
        '<button class="btn ghost" data-act="save-auto">저장</button>') +
      '</div></div>';
  }

  function accItem(id, title, desc, open, body) {
    return '<details class="acc-item" ' + (open ? 'open' : '') + ' id="acc-' + id + '"><summary><div><h2>' + h(title) + '</h2><p>' + h(desc) + '</p></div><span class="chev">▾</span></summary><div class="acc-body">' + body + '</div></details>';
  }

  function field(label, key, value, type, ph) {
    return '<div class="field"><label>' + h(label) + '</label><input data-profile="' + key + '" type="' + (type || 'text') + '" value="' + h(value === null || value === undefined ? '' : value) + '" placeholder="' + h(ph || '') + '"></div>';
  }

  function connectorsHtml() {
    return '<p class="muted small">연결을 누르면 주소와 토큰을 넣고 실제로 호출해 볼 수 있습니다. 저장은 이 브라우저에만 됩니다.</p>' +
      '<div class="conn-grid">' + ATC.connectors.CATALOG.map(function (cat) {
        var inst = state.connectors[cat.id];
        var has = inst && inst.auth && inst.auth.token || (inst && inst.values && Object.keys(inst.values).some(function (k) { return inst.values[k]; }));
        var last = state.connLast && state.connLast[cat.id];
        return '<div class="conn-card"><div class="conn-top"><span class="conn-dot" style="--c:' + cat.accent + '"></span><b>' + h(cat.name) + '</b><span class="badge ' + (has ? 'ok' : '') + '">' + (has ? '설정됨' : '미설정') + '</span></div>' +
          '<p>' + h(cat.easy) + '</p>' +
          (cat.cors === 'blocked' ? '<p class="conn-warn">브라우저 차단(CORS) · 프록시 필요</p>' : '') +
          (last ? '<p class="conn-last ' + (last.ok ? 'ok' : 'err') + '">최근: ' + h(last.message) + '</p>' : '') +
          '<button class="btn small ghost" data-act="connector-open" data-v="' + cat.id + '">연결 설정</button></div>';
      }).join('') + '</div>';
  }

  /* --------------------------------------------------------------- 미리보기 */
  function buildModels() {
    if (state.mode === 'prompt') {
      var doc = O.promptDocModel(state);
      return {
        doc: applyEdits(doc),
        ppt: O.promptPptModel(state),
        excel: O.promptExcelSheets(state),
        mail: state.promptMail
      };
    }
    var bundle = O.bundleFor ? O.bundleFor(state) : null;
    if (bundle && bundle.docModel) {
      return {
        doc: applyEdits(bundle.docModel),
        ppt: bundle.pptModel,
        excel: (bundle.workbook && bundle.workbook.sheets) || [],
        mail: bundle.mail
      };
    }
    return {
      doc: applyEdits(O.docModel(state)),
      ppt: O.pptModel(state),
      excel: O.excelSheets(state),
      mail: O.mail(state)
    };
  }

  function applyEdits(model) {
    var e = state.docEdits || {};
    if (!model) return model;
    if (e.title) model.title = e.title;
    if (e.lead) model.lead = e.lead;
    (model.sections || []).forEach(function (sec, i) {
      if (e['sec' + i]) sec.lead = e['sec' + i];
    });
    if (e.action0 && model.actions && model.actions[0]) model.actions[0].task = e.action0;
    return model;
  }

  function docPreview(model) {
    if (!model) return '';
    return '<div class="paper">' +
      '<div class="paper-cover">' +
      '<span class="paper-eyebrow">' + h((model.company || '') + ' · ' + (model.typeLabel || '')) + '</span>' +
      '<h2 contenteditable="true" data-edit="title" spellcheck="false">' + h(model.title) + '</h2>' +
      '<p>' + h(model.subtitle || '') + '</p>' +
      '<div class="paper-meta"><span>문서번호 ' + h((model.meta && model.meta.docNo) || '—') + '</span><span>' + h(model.date) + '</span><span>' + h((model.meta && model.meta.author) || '') + '</span></div>' +
      '</div>' +
      '<div class="paper-body">' +
      '<div class="paper-label">EXECUTIVE SUMMARY</div>' +
      '<p class="paper-lead" contenteditable="true" data-edit="lead" spellcheck="false">' + h(model.lead || '') + '</p>' +
      '<div class="paper-kpis">' + (model.kpis || []).map(function (k) {
        return '<div><span>' + h(k.label) + '</span><b>' + h(k.value) + '</b><em>' + h(k.note || '') + '</em></div>';
      }).join('') + '</div>' +
      (model.sections || []).map(function (sec, i) {
        return '<section class="paper-sec"><h3><i>' + (i + 1) + '</i>' + h(sec.heading) + '</h3>' +
          (sec.lead ? '<p contenteditable="true" data-edit="sec' + i + '" spellcheck="false">' + h(sec.lead) + '</p>' : '') +
          (sec.bullets || []).map(function (b) { return '<p class="bullet">• ' + h(b) + '</p>'; }).join('') +
          (sec.table ? '<div class="table-wrap"><table><thead><tr>' + sec.table.cols.map(function (c, ci) {
            return '<th class="' + (sec.table.aligns && sec.table.aligns[ci] === 'right' ? 'num' : '') + '">' + h(c) + '</th>';
          }).join('') + '</tr></thead><tbody>' + sec.table.rows.map(function (row) {
            return '<tr>' + row.map(function (cell, ci) {
              return '<td class="' + (sec.table.aligns && sec.table.aligns[ci] === 'right' ? 'num' : '') + '">' + h(cell) + '</td>';
            }).join('') + '</tr>';
          }).join('') + '</tbody></table></div>' : '') +
          (sec.note ? '<p class="note">' + h(sec.note) + '</p>' : '') +
          '</section>';
      }).join('') +
      (model.actions && model.actions.length ? '<section class="paper-sec"><h3><i>' + ((model.sections || []).length + 1) + '</i>Action Items</h3>' +
        '<div class="table-wrap"><table><thead><tr><th>No</th><th>할 일</th><th>담당</th><th>기한</th><th>상태</th></tr></thead><tbody>' +
        model.actions.map(function (a, i) { return '<tr><td>' + (i + 1) + '</td><td>' + h(a.task) + '</td><td>' + h(a.owner) + '</td><td>' + h(a.due) + '</td><td>' + h(a.status) + '</td></tr>'; }).join('') +
        '</tbody></table></div></section>' : '') +
      '<section class="paper-sec"><h3><i>' + ((model.sections || []).length + 2) + '</i>결재</h3>' +
      '<div class="table-wrap"><table class="approve"><thead><tr><th>담당</th><th>팀장</th><th>임원</th></tr></thead><tbody><tr><td>（서명）</td><td>（서명）</td><td>（서명）</td></tr></tbody></table></div></section>' +
      '<p class="paper-foot">' + h(model.footer || '') + '</p>' +
      '</div></div>';
  }

  /* ============================================================ PPT 디자인
     60종 디자인 팩 선택기 + 미리보기.
     미리보기 CSS 변수와 .pptx 테마가 같은 토큰(palette/style)을 읽는다. */
  var PK = ATC.design;

  function fontShort(pack) {
    var t = String((pack.font && pack.font.label) || '').split(' · ')[0];
    return t ? C.truncate(t, 22) : '기본 글꼴';
  }

  function pkSwatches(pack) {
    var p = pack.palette;
    var cols = [p.bg, p.surface, p.ink, p.accent, p.accent2];
    return '<span class="pk-swatches" aria-hidden="true">' + cols.map(function (c) {
      return '<i style="background:#' + c + '"></i>';
    }).join('') + '</span>';
  }

  function pkCardHtml(pack) {
    var active = PK.current(state).id === pack.id;
    return '<button type="button" class="pk-card' + (active ? ' active' : '') + '" data-act="design-pick" data-v="' + h(pack.id) + '" aria-pressed="' + (active ? 'true' : 'false') + '">' +
      '<span class="pk-thumb"><img src="' + h(pack.thumb) + '" alt="' + h(pack.name) + ' 표지 예시" loading="lazy" decoding="async"></span>' +
      '<span class="pk-card-txt"><b>' + h(pack.name) + '</b>' +
      '<em>' + h(PK.groupLabel(pack.group)) + ' · ' + (pack.mode === 'dark' ? '다크' : '라이트') + ' · ' + h(fontShort(pack)) + '</em>' +
      pkSwatches(pack) + '</span>' +
      (pack.recommended ? '<span class="pk-flag">추천</span>' : '') +
      (active ? '<span class="pk-check" aria-hidden="true">✓</span>' : '') +
      '</button>';
  }

  function pkFilters() {
    var groups = [{ id: 'all', label: '전체 60' }, { id: 'rec', label: '추천' }].concat(PK.groups());
    return groups.map(function (g) {
      var on = (state.pkGroup || 'all') === g.id;
      return '<button type="button" class="pk-chip' + (on ? ' on' : '') + '" data-act="design-group" data-v="' + h(g.id) + '" aria-pressed="' + (on ? 'true' : 'false') + '">' + h(g.label) + '</button>';
    }).join('');
  }

  function pkGridHtml() {
    var items = PK.filtered({ q: state.pkQuery, group: state.pkGroup });
    if (!items.length) {
      return '<p class="pk-empty">조건에 맞는 디자인이 없어요. 검색어를 지우거나 「전체 60」을 눌러 보세요.</p>';
    }
    return items.map(pkCardHtml).join('');
  }

  function pptPickerHtml() {
    var pack = PK.current(state);
    var total = PK.list().length;
    var open = !!state.pkPanel;
    var recs = PK.list().filter(function (p) { return p.recommended; });
    return '<section class="pk-picker" style="' + PK.cssVars(pack) + '" aria-label="PPT 디자인 선택">' +
      '<div class="pk-head">' +
        '<div class="pk-head-txt"><h2>PPT 디자인 <b>' + total + '종</b> <small>Github Design-Diversity</small></h2>' +
        '<p>지금은 <b>' + h(pack.name) + '</b>로 만들어집니다. 그냥 내려받아도 되고, 마음에 안 들면 아래에서 눌러 바꾸세요.</p></div>' +
        '<button type="button" class="btn ghost small" data-act="design-toggle" aria-expanded="' + (open ? 'true' : 'false') + '">' + (open ? '접기 ▴' : '디자인 60종 고르기 ▾') + '</button>' +
      '</div>' +
      '<div class="pk-current">' +
        '<span class="pk-thumb big"><img src="' + h(pack.thumb) + '" alt="' + h(pack.name) + ' 표지 예시"></span>' +
        '<div class="pk-current-txt">' +
          '<span class="pk-tag">' + h(PK.groupLabel(pack.group)) + ' · ' + (pack.mode === 'dark' ? '다크' : '라이트') + '</span>' +
          '<b>' + h(pack.name) + '</b>' +
          '<em>글꼴 ' + h(pack.font.label || '기본') + ' · 표지 ' + h({ ink: '진한 바탕', block: '컬러 블록', rule: '룰 라인', paper: '여백형', grad: '그라디언트' }[pack.style.cover] || '기본') + '</em>' +
          '<p>' + h(C.truncate(pack.summary || '', 110)) + '</p>' +
          pkSwatches(pack) +
          (pack.id !== PK.defaultId() ? '<button type="button" class="link small" data-act="design-reset">추천 디자인으로 되돌리기</button>' : '<span class="pk-default">추천 기본 디자인</span>') +
        '</div>' +
      '</div>' +
      (open
        ? '<div class="pk-panel">' +
            '<div class="pk-tools">' +
              '<input class="pk-search" id="pkSearch" type="search" placeholder="이름·색·분위기로 찾기 (예: 다크, 세리프, IR)" value="' + h(state.pkQuery || '') + '" aria-label="PPT 디자인 검색" autocomplete="off">' +
              '<span class="muted small" id="pkCount">' + PK.filtered({ q: state.pkQuery, group: state.pkGroup }).length + '개</span>' +
            '</div>' +
            '<div class="pk-groups">' + pkFilters() + '</div>' +
            '<div class="pk-grid" id="pkGrid">' + pkGridHtml() + '</div>' +
          '</div>'
        : '<div class="pk-strip">' + recs.slice(0, 6).map(pkCardHtml).join('') + '</div>') +
      '<p class="pk-note">디자인 팩 60종은 <b>epoko77-ai/design-diversity</b>(MIT · 디자인 명세·토큰)에서 가져와 앱 안에 내장했습니다. 외부 CDN 없이 동작하고, 고른 디자인은 미리보기와 <b>.pptx</b> 파일에 똑같이 적용됩니다.</p>' +
      '</section>';
  }

  /* 미리보기 — 실제 .pptx 와 같은 순서·구성, 같은 토큰 */
  function pptPreview(model) {
    if (!model) return '';
    var pack = PK.current(state);
    var st = pack.style;
    var slides = [{ type: 'cover', title: model.title, subtitle: model.subtitle }];
    slides.push({ type: 'summary', title: model.summaryTitle || '요약', kpis: model.kpis, lead: model.lead, points: model.summaryPoints });
    (model.sections || []).forEach(function (s) { slides.push({ type: 'section', sec: s }); });
    if (model.ab && model.ab.options && model.ab.options.length) slides.push({ type: 'ab', proposal: model.ab });
    if (model.actions && model.actions.length) slides.push({ type: 'plan', actions: model.actions });
    slides.push({ type: 'closing' });
    var total = slides.length;

    var scope = 'pk-scope pk-v-' + st.cover + ' pk-chrome-' + st.chrome + ' pk-th-' + st.tableHead +
      (st.rounded ? ' pk-round' : '') + (pack.mode === 'dark' ? ' pk-mode-dark' : ' pk-mode-light');

    function frame(inner, i, cls) {
      return '<div class="ppt-frame"><div class="pk-canvas ' + (cls || '') + '">' + inner +
        '<em class="pk-page">' + (i + 1) + ' / ' + total + '</em></div></div>';
    }

    function metaHtml(cls) {
      var items = [
        ['작성', (model.meta && model.meta.author) || ''],
        ['기준일', model.date || ''],
        ['데이터', model.sourceLabel || '스마트 엔진']
      ];
      if (cls === 'line') {
        return '<p class="pk-meta-line">' + items.map(function (m) { return h(m[1]); }).filter(Boolean).join('   ·   ') + '</p>';
      }
      return '<dl class="pk-meta">' + items.map(function (m) {
        return '<div><dt>' + h(m[0]) + '</dt><dd>' + h(m[1]) + '</dd></div>';
      }).join('') + '</dl>';
    }

    function headHtml(eyebrow, title, i) {
      return '<i class="pk-topbar"></i>' +
        '<span class="pk-eyebrow">' + h(eyebrow) + '</span>' +
        '<span class="pk-pageno">' + (i + 1) + ' / ' + total + '</span>' +
        '<h3 class="pk-title">' + h(title) + '</h3>' +
        '<i class="pk-titlerule"></i>' +
        '<span class="pk-foot">' + h(model.footer || 'AI TEAM COMMAND') + '</span>';
    }

    function coverHtml(s, i) {
      if (st.cover === 'block') {
        return '<div class="pk-block-panel"><span class="pk-eyebrow">AI TEAM COMMAND</span>' +
          '<h2>' + h(s.title) + '</h2><i class="pk-cov-rule"></i></div>' +
          '<div class="pk-cover-side"><span class="pk-kicker">' + h(model.typeLabel || '경영 브리핑') + '</span>' +
          '<p class="pk-cov-sub">' + h(s.subtitle || '') + '</p>' + metaHtml() + '</div>' +
          '<span class="pk-foot">' + h(model.footer || 'AI TEAM COMMAND') + '</span>';
      }
      if (st.cover === 'paper') {
        return '<span class="pk-eyebrow center">AI TEAM COMMAND</span>' +
          '<h2 class="center">' + h(s.title) + '</h2><i class="pk-cov-rule center"></i>' +
          '<p class="pk-cov-sub center">' + h(s.subtitle || '') + '</p>' + metaHtml('line') +
          '<span class="pk-foot">' + h(model.footer || 'AI TEAM COMMAND') + '</span>';
      }
      return (st.cover === 'ink' ? '<i class="pk-spine"></i><i class="pk-spine2"></i>' : '') +
        '<span class="pk-eyebrow">AI TEAM COMMAND · ' + h(model.typeLabel || '경영 브리핑') + '</span>' +
        '<h2>' + h(s.title) + '</h2><i class="pk-cov-rule"></i>' +
        '<p class="pk-cov-sub">' + h(s.subtitle || '') + '</p>' + metaHtml() +
        '<span class="pk-foot">' + h(model.footer || 'AI TEAM COMMAND') + '</span>';
    }

    function kpisHtml(kpis) {
      return '<div class="pk-kpis">' + (kpis || []).slice(0, 4).map(function (k) {
        return '<div class="pk-kpi"><span>' + h(k.label) + '</span><b>' + h(k.value) + '</b><em>' + h(k.note || '') + '</em></div>';
      }).join('') + '</div>';
    }

    function tableHtml(table) {
      var weights = table.weights && table.weights.length === table.cols.length ? table.weights : null;
      var sum = weights ? weights.reduce(function (a, b) { return a + b; }, 0) : 1;
      var cols = weights ? '<colgroup>' + weights.map(function (w) {
        return '<col style="width:' + (w / sum * 100).toFixed(2) + '%">';
      }).join('') + '</colgroup>' : '';
      return '<div class="pk-table"><table>' + cols + '<thead><tr>' + table.cols.map(function (c) { return '<th>' + h(c) + '</th>'; }).join('') +
        '</tr></thead><tbody>' + table.rows.slice(0, 7).map(function (r) {
          return '<tr>' + r.map(function (c) { return '<td>' + h(C.truncate(c, 44)) + '</td>'; }).join('') + '</tr>';
        }).join('') + '</tbody></table></div>';
    }

    return '<div class="ppt-note"><b>' + h(pack.name) + '</b> 디자인으로 미리보기 중입니다. 내려받으면 같은 바탕·강조색·글꼴·표 스타일이 16:9 네이티브 .pptx(텍스트·표 그대로 편집)로 들어갑니다.</div>' +
      '<div class="ppt-grid ' + scope + '" style="' + PK.cssVars(pack) + '">' +
      slides.map(function (s, i) {
        if (s.type === 'cover') return frame(coverHtml(s, i), i, 'pk-cover');
        if (s.type === 'closing') {
          return frame((st.cover === 'block'
            ? '<div class="pk-block-panel"><span class="pk-eyebrow">NEXT STEP</span></div><div class="pk-cover-side"><span class="pk-kicker">NEXT STEP</span><h2 class="pk-mid">점검은 끝났습니다. 결정만 남았습니다.</h2><p class="pk-cov-sub">고른 안은 담당과 기한이 붙어 실행되고, 문서와 메일로 남습니다.</p></div>'
            : (st.cover === 'ink' ? '<i class="pk-spine"></i><i class="pk-spine2"></i>' : '') + '<span class="pk-eyebrow">NEXT STEP</span><h2 class="pk-mid">점검은 끝났습니다. 결정만 남았습니다.</h2><i class="pk-cov-rule"></i><p class="pk-cov-sub">고른 안은 담당과 기한이 붙어 실행되고, 문서와 메일로 남습니다.</p>'), i, 'pk-cover pk-closing');
        }
        if (s.type === 'summary') {
          return frame(headHtml('EXECUTIVE SUMMARY · 오늘의 결론', s.title, i) +
            '<div class="pk-content"><p class="pk-lead">' + h(C.truncate(s.lead || '', 130)) + '</p>' + kpisHtml(s.kpis) +
            '<div class="pk-points">' + (s.points || []).slice(0, 3).map(function (p) {
              return '<div><i></i><span>' + h(C.truncate(p, 62)) + '</span></div>';
            }).join('') + '</div></div>', i);
        }
        if (s.type === 'ab') {
          var pr = s.proposal;
          return frame(headHtml('DECISION · 해결안 A/B', C.truncate(pr.title || '', 46), i) +
            '<div class="pk-content">' +
            '<p class="pk-lead">' + h(C.truncate(pr.problem || '', 120)) + '</p>' +
            '<div class="pk-ab">' + (pr.options || []).slice(0, 2).map(function (o) {
              var rec = pr.recommend === o.id;
              var impact = o.impact && o.impact.amount ? ATC.agents.short(o.impact.amount) : (o.impact ? o.impact.label : '—');
              return '<div class="pk-ab-card' + (rec ? ' rec' : '') + '">' +
                '<div class="pk-ab-head"><b>' + h(o.id) + '안</b><span>' + h(o.name) + '</span>' + (rec ? '<i>추천</i>' : '') + '</div>' +
                '<p>' + h(C.truncate(o.summary || '', 96)) + '</p>' +
                '<em>기대 효과</em><b class="pk-ab-impact">' + h(impact) + '</b>' +
                '<span class="pk-ab-meta">투입 ' + h(o.effort || '—') + ' · ' + h(o.when || '') + '</span>' +
                '</div>';
            }).join('') + '</div></div>', i);
        }
        if (s.type === 'plan') {
          return frame(headHtml('ROADMAP · 실행 로드맵', '실행 과제 ' + s.actions.length + '개 — 담당·기한', i) +
            '<div class="pk-content"><div class="pk-rows">' + s.actions.slice(0, 6).map(function (a, j) {
              return '<div><b>' + (j + 1) + '</b><span class="pk-row-task">' + h(C.truncate(a.task, 60)) + '</span><span class="pk-row-owner">' + h(a.owner) + '</span><span class="pk-row-due">' + h(a.due) + '</span></div>';
            }).join('') + '</div></div>', i);
        }
        var sec = s.sec;
        return frame(headHtml('DATA · ' + (sec.heading || ''), C.truncate(sec.takeaway || sec.heading || '', 52), i) +
          '<div class="pk-content">' +
          (sec.lead ? '<p class="pk-lead">' + h(C.truncate(sec.lead, 120)) + '</p>' : '') +
          (sec.table ? tableHtml(sec.table)
            : '<div class="pk-bullets">' + (sec.bullets || []).slice(0, 4).map(function (b, j) {
              return '<div><i>' + (j + 1) + '</i><span>' + h(C.truncate(b, 80)) + '</span></div>';
            }).join('') + '</div>') +
          '</div>', i);
      }).join('') + '</div>';
  }

  /* 피벗 표 미리보기 — 엑셀과 같은 색으로 그린다 */
  function gridPreview(b) {
    var rows = b.rows || [];
    if (!rows.length) return '';
    var types = b.types || [];
    var hRows = b.headerRows === undefined ? 1 : b.headerRows;
    var totalRow = !!b.totalRow;
    function fmt(v, type) {
      if (v === null || v === undefined || v === '') return '';
      if (typeof v === 'number') {
        return type === 'pct' ? (v * 100).toFixed(1) + '%' : (type === 'decimal' ? C.fmtNum(v, 1) : C.fmtNum(v));
      }
      return String(v);
    }
    return '<div class="table-wrap"><table class="sheet-table grid-table"><thead>' +
      rows.slice(0, hRows).map(function (row) {
        return '<tr>' + row.map(function (v, ci) {
          var type = types[ci] || 'text';
          return '<th class="' + (type === 'text' ? '' : 'num') + '">' + h(fmt(v, type)) + '</th>';
        }).join('') + '</tr>';
      }).join('') + '</thead><tbody>' +
      rows.slice(hRows).map(function (row, ri) {
        var isTotal = totalRow && ri === rows.length - hRows - 1;
        return '<tr class="' + (isTotal ? 'grid-total' : '') + '">' + row.map(function (v, ci) {
          var type = types[ci] || 'text';
          return '<td class="' + (type === 'text' ? '' : 'num') + '">' + h(fmt(v, type)) + '</td>';
        }).join('') + '</tr>';
      }).join('') + '</tbody></table></div>';
  }

  /* 차트 미리보기 — 내려받는 파일과 같은 셀 범위를 그대로 막대로/선으로 그린다 */
  function miniChart(spec) {
    var cats = spec.cats || [];
    var se = (spec.series || [])[0] || { values: [] };
    var vals = se.values || [];
    if (!cats.length || !vals.length) return '';
    var W = 320, H = 150, pad = 22;
    var max = Math.max.apply(null, vals.concat([1]));
    var body = '';
    if (spec.type === 'pie' || spec.type === 'doughnut') {
      var total = vals.reduce(function (a, b) { return a + (Number(b) || 0); }, 0) || 1;
      var start = -Math.PI / 2, cx = 90, cy = 75, r = 58;
      var colors = ['#2F5BD7', '#2FA36B', '#E4A24A', '#9A7BEA', '#58B6C8', '#D9615B'];
      body = vals.map(function (v, i) {
        var ang = (Number(v) || 0) / total * Math.PI * 2;
        var x1 = cx + r * Math.cos(start), y1 = cy + r * Math.sin(start);
        var x2 = cx + r * Math.cos(start + ang), y2 = cy + r * Math.sin(start + ang);
        var large = ang > Math.PI ? 1 : 0;
        var d = 'M' + cx + ' ' + cy + ' L' + x1.toFixed(1) + ' ' + y1.toFixed(1) + ' A' + r + ' ' + r + ' 0 ' + large + ' 1 ' + x2.toFixed(1) + ' ' + y2.toFixed(1) + ' Z';
        start += ang;
        return '<path d="' + d + '" fill="' + colors[i % colors.length] + '" stroke="#0F151C" stroke-width="1"/>';
      }).join('') +
        (spec.type === 'doughnut' ? '<circle cx="' + cx + '" cy="' + cy + '" r="30" fill="var(--card,#131A23)"/>' : '');
    } else if (spec.type === 'line') {
      var step = (W - pad * 2) / Math.max(1, vals.length - 1);
      var pts = vals.map(function (v, i) {
        return (pad + i * step).toFixed(1) + ',' + (H - pad - (Number(v) || 0) / max * (H - pad * 2)).toFixed(1);
      });
      body = '<polyline points="' + pts.join(' ') + '" fill="none" stroke="' + (se.color ? '#' + se.color : '#2FA36B') + '" stroke-width="2.5"/>' +
        vals.map(function (v, i) {
          var cx2 = pad + i * step, cy2 = H - pad - (Number(v) || 0) / max * (H - pad * 2);
          return '<circle cx="' + cx2.toFixed(1) + '" cy="' + cy2.toFixed(1) + '" r="3" fill="' + (se.color ? '#' + se.color : '#2FA36B') + '"/>';
        }).join('');
    } else {
      var n = vals.length;
      var bw = (W - pad * 2) / n * 0.6;
      body = vals.map(function (v, i) {
        var x = pad + (W - pad * 2) / n * (i + 0.2);
        var bh = (Number(v) || 0) / max * (H - pad * 2);
        return '<rect x="' + x.toFixed(1) + '" y="' + (H - pad - bh).toFixed(1) + '" width="' + bw.toFixed(1) + '" height="' + bh.toFixed(1) +
          '" rx="2" fill="' + (se.color ? '#' + se.color : '#2F5BD7') + '" opacity="0.92"/>';
      }).join('');
    }
    var labels = spec.type === 'pie' || spec.type === 'doughnut' ? '' :
      cats.map(function (c, i) {
        var step2 = (W - pad * 2) / Math.max(1, cats.length);
        return '<text x="' + (pad + step2 * (i + 0.5)).toFixed(1) + '" y="' + (H - 5) + '" text-anchor="middle" font-size="9" fill="#8A94A6">' + h(C.truncate(String(c), 6)) + '</text>';
      }).join('');
    var legend = (spec.type === 'pie' || spec.type === 'doughnut')
      ? '<g>' + cats.slice(0, 6).map(function (c, i) {
        return '<rect x="190" y="' + (24 + i * 18) + '" width="9" height="9" rx="2" fill="' + ['#2F5BD7', '#2FA36B', '#E4A24A', '#9A7BEA', '#58B6C8', '#D9615B'][i % 6] + '"/>' +
          '<text x="205" y="' + (32 + i * 18) + '" font-size="9" fill="#B4BECD">' + h(C.truncate(String(c), 8)) + '</text>';
      }).join('') + '</g>' : '';
    return '<figure class="mini-chart"><figcaption>' + h(spec.title || '') + '</figcaption>' +
      '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + h(spec.title || '차트') + '">' +
      '<line x1="' + pad + '" y1="' + (H - pad) + '" x2="' + (W - 4) + '" y2="' + (H - pad) + '" stroke="#2A3340" stroke-width="1"/>' +
      body + labels + legend + '</svg></figure>';
  }

  function planExtrasHtml() {
    var plan = state.prompt && state.prompt.excelPlan;
    if (!plan) return '';
    var sheetIdx = state.sheetTab || 0;
    var charts = (plan.charts || []).filter(function (c) { return (c.sheetIndex || 0) === sheetIdx; });
    var m = plan.meta || {};
    return '<div class="pivot-report">' +
      '<div class="pivot-chips">' +
      '<span class="pill ok">피벗 테이블</span>' +
      '<span class="pill">' + h(m.rowField || '') + ' × ' + h(m.colField || '—') + '</span>' +
      '<span class="pill">' + ((m.values || []).map(function (v) { return h(v.field); }).join(' · ') || '') + '</span>' +
      '<span class="pill ' + (m.isExample ? 'warn' : '') + '">' + h(m.isExample ? '예시 값' : (m.source || '첨부 데이터')) + ' · ' + C.fmtNum(m.rows || 0) + '행</span>' +
      '</div>' +
      '<div class="mini-charts">' + charts.map(miniChart).join('') + '</div>' +
      '<div class="formula-list"><b>자동으로 들어간 수식 ' + (plan.formulas || []).length + '개</b><ul>' +
      (plan.formulas || []).map(function (f) {
        return '<li><code>' + h(f.cell) + '</code> <span class="fml">=' + h(f.formula) + '</span><em>' + h(f.desc) + '</em></li>';
      }).join('') + '</ul></div>' +
      '</div>';
  }

  function xlsxPreview(sheets) {
    if (!sheets) return '';
    var active = Math.min(state.sheetTab || 0, Math.max(0, sheets.length - 1));
    return '<div class="sheet-tabs">' + sheets.map(function (s, i) {
      return '<button class="sheet-tab ' + (i === active ? 'active' : '') + '" data-act="sheet-tab" data-v="' + i + '">' + h(s.previewName || s.name) + '</button>';
    }).join('') + '</div>' +
      sheets.map(function (s, i) {
        return '<div class="sheet ' + (i === active ? 'active' : '') + '" data-sheet="' + i + '">' +
          s.blocks.map(function (b) {
            if (b.t === 'title') return '<h3 class="x-title">' + h(b.text) + '</h3>';
            if (b.t === 'sub') return '<p class="x-sub">' + h(b.text) + '</p>';
            if (b.t === 'heading') return '<h4 class="x-heading">' + h(b.text) + '</h4>';
            if (b.t === 'note') return '<p class="x-note">' + h(b.text) + '</p>';
            if (b.t === 'space') return '<div class="x-space"></div>';
            if (b.t === 'kpi') return '<div class="x-kpi">' + (b.items || []).map(function (it) {
              return '<div><span>' + h(it.label) + '</span><b>' + h(it.value) + '</b></div>';
            }).join('') + '</div>';
            if (b.t === 'grid') return gridPreview(b);
            if (b.t === 'table') {
              var colsDef = b.cols || [];
              var totalW = colsDef.reduce(function (a, c) { return a + (c.width || 12); }, 0) || 1;
              return '<div class="table-wrap"><table class="sheet-table" style="table-layout:fixed"><colgroup>' +
                colsDef.map(function (c) { return '<col style="width:' + ((c.width || 12) / totalW * 100).toFixed(1) + '%">'; }).join('') +
                '</colgroup><thead><tr>' + colsDef.map(function (c) {
                return '<th class="' + (c.type === 'number' || c.type === 'pct' || c.type === 'decimal' ? 'num' : '') + '">' + h(c.label) + '</th>';
              }).join('') + '</tr></thead><tbody>' +
                (b.rows || []).map(function (row) {
                  return '<tr>' + (b.cols || []).map(function (c, ci) {
                    var v = row[ci];
                    if (v && typeof v === 'object') v = (v.v !== undefined ? v.v : '');
                    if (c.formula) {
                      var num = typeof c.calc === 'function' ? c.calc(row) : null;
                      v = (num === null || num === undefined || isNaN(num)) ? '' : (c.type === 'pct' ? (num * 100).toFixed(1) + '%' : C.fmtNum(num, 1));
                    } else if (typeof v === 'number') {
                      v = c.type === 'pct' ? (v * 100).toFixed(1) + '%' : (c.type === 'decimal' ? C.fmtNum(v, 1) : C.fmtNum(v));
                    }
                    return '<td class="' + (c.type === 'number' || c.type === 'pct' || c.type === 'decimal' ? 'num' : '') + '"' + (c.wrap ? ' style="white-space:normal;word-break:break-word"' : '') + '>' + h(v === null || v === undefined ? '' : v) + '</td>';
                  }).join('') + '</tr>';
                }).join('') + '</tbody></table></div>';
            }
            return '';
          }).join('') + '</div>';
      }).join('') +
      (state.prompt && state.prompt.excelPlan ? planExtrasHtml(sheets) : '') +
      (state.prompt && state.prompt.rule ? '<div class="formula-list"><b>들어 있는 실제 수식</b><ul>' +
        '<li><code>D6</code> =' + h(O.judgmentFormula(state.prompt.rule, 'C').replace(/\{r\}/g, '6')) + '</li>' +
        '<li><code>합격 인원</code> =COUNTIF(D6:D17,"' + h(state.prompt.rule.passLabel) + '")</li>' +
        '<li><code>평균</code> =AVERAGE(C6:C17)</li>' +
        '<li><code>응시 인원</code> =COUNTA(C6:C17)</li>' +
        '<li><code>비율</code> =COUNTIF(D6:D17,"' + h(state.prompt.rule.passLabel) + '")/COUNTA(C6:C17)</li></ul>' +
        '<p class="muted small">엑셀에서 점수를 바꾸면 판정·집계가 자동으로 다시 계산됩니다.</p></div>' : '');
  }

  function mailPreview(mail) {
    if (!mail) return '<p class="muted">메일 초안을 만들 수 없습니다.</p>';
    return '<div class="mail"><div class="mail-head"><div><span>받는 사람</span><b>' + h(mail.to || '지정 필요 (고급 설정)') + '</b></div>' +
      (mail.cc ? '<div><span>참조</span><b>' + h(mail.cc) + '</b></div>' : '') +
      '<div><span>제목</span><b>' + h(mail.subject) + '</b></div></div>' +
      '<pre class="mail-body" id="mailBody">' + h(mail.body) + '</pre>' +
      '<p class="muted small">외부 발송은 「연결해서 바로 보내기」에서 승인 카드를 거쳐야 나갑니다.</p></div>';
  }

  /* ------------------------------------------------------------ 점검 실행 */
  function runAnalysis(opts) {
    opts = opts || {};
    if (!state.tables.length && !state.docs.length && !(state.images || []).length) { toast('먼저 데이터를 넣어 주세요.', 'warn'); return; }
    state.mode = 'data';
    state.docEdits = {};
    var result = A.run(state.tables, state.profile, { docs: state.docs || [], images: state.images || [], mode: opts.mode });
    state.analysisMode = result.mode;
    state.generic = result.generic || null;
    state.doc = result.doc || null;
    state.metrics = result.metrics;
    state.deptReports = result.deptReports;
    state.gaps = result.gaps;
    state.proposals = result.proposals;
    state.brief = result.brief;
    state.agents = result.agents;
    /* 이전에 승인한 결정은 유지 */
    var prev = {};
    (state.approvals || []).forEach(function (a) { prev[a.id] = a; });
    state.proposals.forEach(function (p) {
      if (prev[p.id]) { p.status = 'approved'; p.selected = prev[p.id].selected; }
    });
    if (!state.approvals) state.approvals = [];
    if (result.mode === 'dept') {
      log('ok', '12 AI 점검 완료 · 표 ' + state.metrics.meta.tables + '개 / 행 ' + C.fmtNum(state.metrics.meta.rows) + '개');
      toast('점검 완료 — 숫자 차이 ' + state.gaps.length + '건을 찾았습니다.', 'ok');
    } else if (result.mode === 'generic' && state.generic) {
      var g = state.generic;
      log('ok', '범용 분석 완료 · 행 ' + C.fmtNum(g.rows) + '개 · 열 ' + g.cols + '개 · 확인할 점 ' + g.insights.length + '가지');
      toast('분석 완료 — ' + (g.dim ? '「' + g.dim.name + '」별 집계와 ' : '') + '확인할 점 ' + g.insights.length + '가지를 찾았습니다.', 'ok');
    } else if (result.mode === 'doc' && state.doc) {
      log('ok', '문서 분석 완료 · 문단 ' + state.doc.paragraphs.length + '개 · 확인 문장 ' + (state.doc.actionLines || []).length + '개');
      toast('문서를 읽었습니다 — 요약·보고서·PPT로 만들 수 있어요.', 'ok');
    } else {
      log('ok', '분석할 내용이 없습니다.');
      toast('분석할 표나 글이 없습니다.', 'warn');
    }
    render();
  }

  function loadSample() {
    state.tables = D.sampleTables();
    state.dataLabel = '예시 데이터 · 한울상사';
    state.mode = 'data';
    state.approvals = [];
    state.tasks = [];
    state.log = [];
    runAnalysis();
  }

  function kindLabelOf(t, res) {
    var c = D.classify(t);
    if (c.role) return D.DEPT_META[c.role].label + (c.confidence === 'low' ? ' (확인 필요)' : '');
    return '일반 표 · 자동 분석';
  }

  function miniDropHtml(label) {
    return '<label class="drop small" id="drop"><input type="file" id="fileInput" multiple>' +
      '<span class="drop-ico">📄</span><b>' + h(label || '파일·사진 추가') + '</b><em>엑셀 · CSV · TXT · Word · 사진</em></label>';
  }

  function photoNoteHtml() {
    if (!(state.images || []).length) return '';
    return '<div class="photo-box">' +
      '<div class="photo-head"><b>사진 ' + state.images.length + '장</b><button class="link small" data-act="photo-clear">모두 빼기</button></div>' +
      '<div class="photo-strip">' + state.images.map(function (img, i) {
        return '<figure class="photo-thumb" title="' + h(img.name) + '">' +
          '<img src="' + img.thumb + '" alt="' + h(img.name) + ' 사진">' +
          '<figcaption>' + h(img.width + '×' + img.height) + '</figcaption>' +
          '<button class="photo-x" data-act="photo-del" data-v="' + i + '" aria-label="사진 빼기">×</button>' +
          '</figure>';
      }).join('') + '</div>' +
      '<textarea id="photoNote" class="prompt-input" rows="2" placeholder="사진 설명 (예: 12월 매출 영수증, 현장 사진 — 이 문장이 문서에 함께 들어갑니다)">' + h(state.photoNote || '') + '</textarea>' +
      '<p class="side-hint">사진은 Word·PPT·Excel에 그대로 들어갑니다. ' +
      (state.settings.aiKey ? 'AI 키가 연결되어 있어 사진 속 글자·표를 읽어 표로 만들 수 있습니다. <button class="link small" data-act="photo-vision">사진 읽기 (AI)</button>' : '사진 속 글자를 자동으로 읽으려면 고급 설정에서 OpenAI API 키를 연결해 주세요. 지금은 사진이 문서에 들어가고, 위에 메모를 적으면 그 내용이 함께 반영됩니다.') +
      '</p></div>';
  }

  async function handleFiles(files) {
    var list = Array.prototype.slice.call(files || []);
    if (!list.length) return;
    toast('파일을 읽는 중…');
    try {
      var res = await D.readFiles(list);
      var okFiles = (res.files || []).filter(function (f) { return f.ok; });
      if (!res.tables.length && !res.docs.length && !res.images.length) {
        var msg = res.errors.length ? res.errors.map(function (e) { return e.name + ': ' + e.message; }).join('\n') : '읽을 수 있는 내용을 찾지 못했습니다.';
        throw new Error(msg);
      }
      state.fileRefs = res.files || [];
      if (res.images.length) {
        state.images = (state.images || []).concat(res.images);
      }

      /* 프롬프트 모드에서는 지금 요청에 첨부로 붙인다 */
      if (state.mode === 'prompt' && state.prompt) {
        if (res.tables.length) state.tables = res.tables;
        if (res.docs.length) state.docs = res.docs;
        log('file', '요청에 파일 ' + list.length + '개를 첨부했습니다 · ' + list.map(function (f) { return f.name; }).join(', '));
        toast('요청에 첨부했습니다. 다시 만들어 볼게요.', 'ok');
        runPrompt(state.prompt.raw || state.promptText);
        return;
      }

      /* 사진만 추가한 경우에는 이미 분석한 표를 지우지 않는다 */
      var photoOnly = !res.tables.length && !res.docs.length && res.images.length &&
        (state.tables.length || state.docs.length) && state.metrics;
      if (photoOnly) {
        log('file', '사진 ' + res.images.length + '장을 기존 분석에 붙였습니다 · ' + list.map(function (f) { return f.name; }).join(', '));
        toast('사진 ' + res.images.length + '장을 붙였습니다. 문서에 함께 들어갑니다.', 'ok');
        runAnalysis({ mode: state.analysisMode });
        return;
      }

      state.tables = res.tables;
      state.docs = res.docs;
      state.dataLabel = list.map(function (f) { return f.name; }).join(', ');
      state.mode = 'data';
      state.approvals = [];
      state.tasks = [];
      state.log = [];

      var lines = [];
      res.tables.forEach(function (t) {
        lines.push(t.name + ' → ' + kindLabelOf(t, res) + ' (' + C.fmtNum(t.rows.length) + '행)');
      });
      res.docs.forEach(function (d) {
        lines.push((d.name || '문서') + ' → 글 문서 · 요약 (' + (d.paragraphs || []).length + '문단)');
      });
      res.images.forEach(function (img) {
        lines.push(img.name + ' → 사진 ' + img.width + '×' + img.height);
      });
      (res.errors || []).forEach(function (e) {
        lines.push(e.name + ' → 읽지 못함 (' + e.message + ')');
      });
      log('file', '파일 ' + list.length + '개를 읽었습니다 · ' + lines.join(' / '));
      if (res.errors.length) {
        toast(list.length - res.errors.length + '개를 읽었습니다. ' + res.errors.length + '개는 읽지 못했어요.', 'warn');
      } else {
        var head = res.tables.length
          ? (okFiles.length + '개 파일 · ' + res.tables.length + '개 표를 읽었습니다')
          : (res.docs.length ? (res.docs[0].name || '문서') + ' 문서를 읽었습니다' : '사진 ' + res.images.length + '장을 넣었습니다');
        toast(head, 'ok');
      }
      runAnalysis();
    } catch (e) {
      showError('파일을 읽지 못했어요', e.message, [
        { label: '예시로 먼저 체험', act: 'sample' },
        { label: '어떤 파일이 되는지 보기', act: 'xlsx-tip' }
      ]);
    }
  }

  function runPrompt(text) {
    var t = String(text || '').trim();
    if (!t) { toast('만들고 싶은 문서를 한 줄로 적어 주세요.', 'warn'); return; }
    state.promptText = t;
    state.mode = 'prompt';
    state.prompt = P.parse(t, state.profile, state.tables);

    /* 올린 파일이 있으면 그 파일 내용을 기준으로 문서를 다시 세운다 */
    state.filePlan = null;
    if (ATC.fileReport && ((state.tables || []).length || (state.docs || []).length)) {
      try {
        state.filePlan = ATC.fileReport.plan(state, t);
      } catch (e) {
        state.filePlan = null;
        log('warn', '파일 내용을 문서로 옮기지 못했습니다: ' + (e.message || e));
      }
    }
    if (state.filePlan) {
      var fp = state.filePlan;
      state.prompt.docs = (fp.requested || state.prompt.docs).slice();
      state.prompt.title = fp.title;
      state.prompt.topic = fp.title;
      state.prompt.kindLabel = fp.mode === 'doc' ? '문서 요약' : '업무 처리';
      state.prompt.basedOnFile = true;
      if (fp.mode === 'data' && fp.table && fp.table.req && fp.table.req.threshold !== null) {
        state.prompt.rule = {
          kind: fp.table.req.grades ? 'grades' : 'passfail',
          bands: fp.table.req.gradeBands || [],
          threshold: fp.table.req.threshold,
          passLabel: fp.table.passLabel,
          failLabel: fp.table.failLabel,
          percent: !!fp.table.req.percent,
          subject: fp.table.targetName,
          scoreHeader: fp.table.targetName,
          unit: fp.table.req.percent ? '%' : '점',
          sample: fp.table.targetName + ' ' + fp.table.req.threshold + (fp.table.req.percent ? '%' : '점') + ' 이상 ' + fp.table.passLabel +
            ' / 미만 ' + fp.table.failLabel
        };
        state.prompt.ruleRows = [];
        state.prompt.ruleSource = '첨부 파일';
      } else if (fp.mode === 'data') {
        state.prompt.rule = null;
      }
    }

    if (state.prompt.rule && !state.filePlan && state.tables && state.tables.length) {
      var rows = P.ruleRowsFromTables(state.tables, state.prompt.rule);
      if (rows.length) { state.prompt.ruleRows = rows; state.prompt.ruleSource = '첨부 파일'; }
    } else if (state.prompt.rule && !state.filePlan && state.prompt.ruleRows && state.prompt.ruleRows.length) {
      state.prompt.ruleSource = '본문 명단';
    }
    state.promptMail = state.filePlan
      ? (state.filePlan.mode === 'doc'
        ? ATC.fileReport.docMail(state.filePlan, state.profile)
        : ATC.fileReport.dataMail(state.filePlan, state.profile))
      : P.mailFor(state.prompt, state.profile);
    state.docEdits = {};
    state.sheetTab = 0;
    state.docTab = (state.prompt.rule || state.prompt.excelPlan) ? 'xlsx' : (state.prompt.docs.indexOf('pptx') >= 0 ? 'pptx' : (state.prompt.docs.indexOf('docx') >= 0 ? 'docx' : 'xlsx'));
    log('ok', '요청 분석: ' + state.prompt.title + ' · ' + state.prompt.docs.length + '종 문서');
    toast('요청을 이해했어요. 문서 ' + state.prompt.docs.length + '종을 만들었습니다.', 'ok');
    state.view = 'home';
    render();
  }

  function promptPreviewHtml() {
    var m = buildModels();
    var first = state.prompt.docs[0];
    if (!first || first === 'xlsx') return xlsxPreview(m.excel);
    if (first === 'pptx') return pptPreview(m.ppt);
    if (first === 'mail') return mailPreview(m.mail);
    return docPreview(m.doc);
  }

  /* ------------------------------------------------------------- 프롬프트 결과 */
  function promptResultHtml() {
    var p = state.prompt;
    var label = { docx: ['Word', '보고서 · 결재란', '📝'], pptx: ['PowerPoint', '보고용 16:9', '📈'], xlsx: ['Excel', '일정·체크리스트·KPI', '📊'], mail: ['메일 초안', '검토 요청', '✉️'] };
    return '<div class="page">' + stepsHtml() +
      '<div class="req-card card">' +
      '<div class="req-head"><span class="pill ok">요청 이해 완료</span><span class="muted">첨부 데이터 없이 만든 문서입니다</span>' +
      '<button class="btn ghost small" data-act="prompt-reset">요청 다시 쓰기</button></div>' +
      '<div class="req-grid">' +
      '<div><span>주제</span><b>' + h(p.topic) + '</b></div>' +
      '<div><span>문서</span><b>' + h(p.docs.map(function (d) { return label[d][0]; }).join(' · ')) + '</b></div>' +
      '<div><span>종류</span><b>' + h(p.kindLabel) + '</b></div>' +
      '<div><span>기간</span><b>' + p.weeks + '주</b></div>' +
      '<div><span>대상</span><b>' + h(p.audience.label) + '</b></div>' +
      '<div><span>시작일</span><b>' + h(p.schedule[0].start) + '</b></div>' +
      '</div>' +
      (p.rule ? '<div class="rule-box"><b>조건식을 찾았어요</b><span>' + h(p.rule.sample || '') + '</span>' +
        '<code>D6 = ' + h(O.judgmentFormula(p.rule, 'C').replace(/\{r\}/g, '6')) + '</code>' +
        '<em>점수를 바꾸면 판정과 집계가 엑셀에서 자동으로 다시 계산됩니다. ' + (p.ruleSource === '첨부 파일' ? '첨부 파일 ' + (p.ruleRows || []).length + '행에 적용했습니다.' : (p.ruleSource === '본문 명단' ? '요청에 적힌 명단 ' + (p.ruleRows || []).length + '명에 적용했습니다.' : '빈 입력 양식 12행으로 만들었습니다.')) + '</em></div>' : '') +
      '<p class="req-note">수치는 넣지 않았어요. 목표·실적 칸을 채우면 엑셀에서 달성률이 자동 계산됩니다.</p>' +
      '</div>' +
      '<div class="out-grid">' + p.docs.map(function (d) {
        return '<button class="out-card" data-act="download" data-v="' + d + '"><span class="out-ico">' + label[d][2] + '</span><b>' + label[d][0] + '</b><em>' + label[d][1] + '</em><span class="out-dl">내려받기 ↓</span></button>';
      }).join('') + '</div>' +
      '<div class="card"><div class="card-head"><h2>문서 미리보기</h2><button class="link" data-act="go" data-v="docs">크게 보기 →</button></div>' +
      '<div class="req-preview">' + docPreview(buildModels().doc) + '</div></div>' +
      '</div>';
  }

  /* ---------------------------------------------------------------- 승인 */
  function approve(pid, oid) {
    var p = state.proposals.filter(function (x) { return x.id === pid; })[0];
    if (!p) return;
    var opt = p.options.filter(function (o) { return o.id === oid; })[0];
    if (!opt) return;
    p.status = 'approved';
    p.selected = oid;
    var baseDate = state.metrics.meta.asOf;
    var start = new Date(baseDate + 'T09:00:00');
    var tasks = opt.steps.map(function (s, i) {
      var due = P.addBusinessDays(start, s.dueDays || (i + 1));
      return {
        id: pid + '-' + i, decisionId: pid, decision: p.title, task: s.title,
        owner: s.owner || p.ownerName, due: C.fmtDate(due), priority: s.priority || '보통',
        status: '대기', done: 0, createdAt: new Date()
      };
    });
    state.tasks = state.tasks.filter(function (t) { return t.decisionId !== pid; }).concat(tasks);
    state.approvals = (state.approvals || []).filter(function (a) { return a.id !== pid; });
    state.approvals.push({ id: pid, selected: oid, at: C.fmtDateTime(new Date()) });
    log('ok', '결정: ' + p.title + ' → ' + oid + '안 · 과제 ' + tasks.length + '개 생성');
    toast(oid + '안으로 승인했습니다. 실행 과제 ' + tasks.length + '개가 생겼어요.', 'ok');
    render();
  }

  /* -------------------------------------------------------------- 다운로드 */
  function download(kind) {
    if (kind === 'mail') {
      var m = state.mode === 'prompt' ? state.promptMail : O.mail(state);
      C.download(O.fileName(state, 'mail'), m.subject + '\n\n' + m.body, 'text/plain;charset=utf-8');
      log('file', '메일 초안을 텍스트로 저장했습니다.');
      toast('메일 초안을 저장했어요.', 'ok');
      render();
      return;
    }
    try {
      var built = O.build(state, kind);
      C.download(O.fileName(state, kind), built.bytes, built.mime);
      log('file', built.label + ' 파일을 내려받았습니다 (' + C.bytesToSize(built.bytes.length) + ')');
      toast(built.label + ' 파일을 만들었어요 (' + C.bytesToSize(built.bytes.length) + ')', 'ok');
      render();
    } catch (e) {
      showError('파일을 만들지 못했어요', e.message, [{ label: '다시 시도', act: 'download', v: kind }]);
    }
  }

  function copyText(text, okMsg) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(function () { toast(okMsg || '복사했어요.', 'ok'); });
    } else {
      var ta = document.createElement('textarea');
      ta.value = text; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); toast(okMsg || '복사했어요.', 'ok'); } catch (e) { toast('복사가 막혔어요. 본문을 직접 선택해 주세요.', 'warn'); }
      document.body.removeChild(ta);
    }
  }

  /* --------------------------------------------------------------- 모달 */
  function modal(html, opts) {
    opts = opts || {};
    var root = document.getElementById('modalRoot');
    root.innerHTML = '<div class="modal-back' + (opts.wide ? ' wide' : '') + '"><div class="modal"><button class="modal-x" data-act="modal-close">✕</button>' + html + '</div></div>';
    root.classList.add('open');
  }
  function closeModal() {
    var root = document.getElementById('modalRoot');
    root.classList.remove('open'); root.innerHTML = '';
  }

  function showError(title, message, actions) {
    modal('<h2>' + h(title) + '</h2>' +
      '<p class="modal-lead">' + h(message) + '</p>' +
      '<div class="modal-actions">' + (actions || []).map(function (a) {
        return '<button class="btn primary" data-act="' + a.act + '"' + (a.v ? ' data-v="' + a.v + '"' : '') + '>' + h(a.label) + '</button>';
      }).join('') + '<button class="btn ghost" data-act="modal-close">닫기</button></div>');
  }

  function xlsxTip() {
    modal('<h2>어떤 파일이 되나요?</h2>' +
      '<p class="modal-lead">첫 줄에 열 이름만 있으면 됩니다. 업무 종류는 상관없습니다 — 마케팅·영업이 아니어도 올린 파일의 열 이름 그대로 분석합니다.</p>' +
      '<div class="tip-grid">' +
      '<div><b>엑셀 · CSV · TSV · JSON</b><p>표로 읽어 항목별 합계·평균·비중·이상치를 계산합니다. 한글 EUC-KR CSV도 깨지지 않습니다.</p></div>' +
      '<div><b>Word(.docx) · PDF · PPT(.pptx) · TXT · MD</b><p>표가 있으면 표로, 없으면 본문을 요약해 보고서·PPT·메일로 만듭니다. PDF는 글자 레이어를 직접 읽고, 스캔 이미지 PDF는 안내합니다.</p></div>' +
      '<div><b>사진(JPG·PNG)</b><p>Word·PPT·Excel에 사진이 그대로 들어갑니다. 메모를 적으면 함께 실립니다.</p></div>' +
      '<div><b>4개 부서 데이터</b><p>마케팅·영업·고객지원·재무 열이 있으면 12 AI 부서 점검으로 이어집니다.</p></div>' +
      '</div>' +
      '<p class="muted small">예) 지점·품목·공정·학생·담당자·날짜·수량·점수·금액·상태 — 어떤 열 이름이든 그대로 씁니다. 여러 시트(.xlsx)도 읽습니다.</p>' +
      '<p class="muted small">파일을 올린 뒤 프롬프트를 쓰면 그 파일 내용 그대로 만듭니다. 예) 「경제 전망 보고서.pdf」 + "내용 정리해서 PPT로" · 「3학년 성적.xlsx」 + "80점 이상 합격/불합격 나눠줘"</p>' +
      '<div class="modal-actions"><button class="btn primary" data-act="sample">먼저 예시로 확인</button><button class="btn ghost" data-act="modal-close">닫기</button></div>');
  }

  /* ------------------------------------------------------------- 커넥터 모달 */
  function connectorOpen(id) {
    var cat = ATC.connectors.byId(id);
    if (!cat) return;
    var inst = state.connectors[id] || ATC.connectors.instance(id);
    var actId = inst.actionId;
    var act = (cat.actions.filter(function (a) { return a.id === actId; })[0]) || cat.actions[0];
    var body = '<h2>' + h(cat.name) + ' 연결</h2>' +
      '<p class="modal-lead">' + h(cat.easy) + '</p>' +
      (cat.note ? '<p class="conn-warn">' + h(cat.note) + '</p>' : '') +
      '<div class="form-grid">' +
      (cat.fields || []).map(function (f) {
        var val = f.key === 'token' ? (inst.auth && inst.auth.token || '') : (inst.values && inst.values[f.key] || '');
        if (f.key === 'username') val = inst.auth.username || '';
        return '<div class="field"><label>' + h(f.label) + '</label><input data-conn-field="' + f.key + '" type="' + (f.key === 'token' ? 'password' : 'text') + '" value="' + h(val) + '" placeholder="' + h(f.placeholder || '') + '"></div>';
      }).join('') +
      '<div class="field"><label>동작</label><select data-conn-action>' + cat.actions.map(function (a) {
        return '<option value="' + a.id + '"' + (a.id === actId ? ' selected' : '') + '>' + h(a.label) + '</option>';
      }).join('') + '</select></div>' +
      '</div>' +
      '<label class="switch"><input type="checkbox" data-conn-policy ' + (inst.policy && inst.policy.readOnly ? 'checked' : '') + '> <span>안전장치: 읽기 전용 (쓰기 요청은 승인 카드를 거침)</span></label>' +
      '<div class="modal-actions"><button class="btn primary" data-act="conn-test" data-v="' + id + '">연결 테스트 (읽기)</button>' +
      '<button class="btn ghost" data-act="conn-send" data-v="' + id + '">결과 보내기 (쓰기)</button>' +
      '<button class="btn ghost" data-act="conn-save" data-v="' + id + '">저장</button></div>' +
      '<div id="connResult" class="conn-result"></div>';
    modal(body);
  }

  function readConnForm() {
    var fields = {};
    document.querySelectorAll('[data-conn-field]').forEach(function (el) { fields[el.getAttribute('data-conn-field')] = el.value; });
    var actEl = document.querySelector('[data-conn-action]');
    var policyEl = document.querySelector('[data-conn-policy]');
    return { fields: fields, actionId: actEl ? actEl.value : null, readOnly: policyEl ? policyEl.checked : true };
  }

  function saveConn(id) {
    var f = readConnForm();
    var inst = state.connectors[id] || ATC.connectors.instance(id);
    if (f.fields.token !== undefined) inst.auth.token = f.fields.token;
    if (f.fields.username !== undefined) inst.auth.username = f.fields.username;
    Object.keys(f.fields).forEach(function (k) {
      if (k === 'token' || k === 'username') return;
      if (!inst.values) inst.values = {};
      inst.values[k] = f.fields[k];
    });
    if (f.actionId) {
      var fresh = ATC.connectors.instance(id, f.actionId);
      inst.actionId = f.actionId; inst.method = fresh.method; inst.url = fresh.url; inst.body = fresh.body; inst.headers = fresh.headers; inst.external = fresh.external;
    }
    inst.policy = { readOnly: f.readOnly, allowDelete: false };
    state.connectors[id] = inst;
    save();
    toast('연결 정보를 저장했어요 (이 브라우저에만).', 'ok');
  }

  function connVars() {
    var m = state.metrics;
    var b = state.brief;
    var top = (state.gaps || []).filter(function (g) { return g.money; })[0];
    var mail = state.mode === 'prompt' ? state.promptMail : O.mail(state);
    return {
      company: state.profile.company,
      date: m ? m.meta.asOf : C.fmtDate(new Date()),
      subject: mail ? mail.subject : '운영 점검',
      body: mail ? mail.body : '',
      text: b ? '[' + state.profile.company + '] ' + A.dateLabel(m.meta.asOf) + ' 운영 점검 — ' + b.verdictLine : '운영 점검',
      to: state.profile.mailTo,
      task: top ? top.title : '운영 점검 후속 조치',
      note: b ? b.verdictLine : '',
      owner: state.profile.salesLead,
      due: A.replyDeadline(m ? m.meta.asOf : C.fmtDate(new Date()), 2),
      projectKey: 'OPS',
      project: '',
      database: '',
      raw: ATC.connectors.buildRawEmail(mail || { to: '', subject: '', body: '' })
    };
  }

  async function connTest(id) {
    saveConn(id);
    var inst = state.connectors[id];
    var out = document.getElementById('connResult');
    if (out) out.innerHTML = '<p class="muted">연결하는 중…</p>';
    var res = await ATC.connectors.execute(inst, connVars(), { mode: 'test' });
    state.connLast = state.connLast || {};
    state.connLast[id] = res;
    if (out) out.innerHTML = connResultHtml(res);
    toast(res.ok ? '연결 성공 — HTTP ' + res.status : '연결 실패 — ' + res.message, res.ok ? 'ok' : 'warn');
  }

  async function connSend(id) {
    saveConn(id);
    var inst = state.connectors[id];
    var req = ATC.connectors.buildRequest(inst, connVars());
    var g = ATC.connectors.guard(inst, req);
    if (g.blocked) { toast(g.reason, 'warn'); return; }
    if (g.needsApproval) {
      approvalCard(req, inst, function () { doConnSend(id, true); });
      return;
    }
    doConnSend(id, false);
  }

  async function doConnSend(id, approved) {
    var inst = state.connectors[id];
    var out = document.getElementById('connResult');
    if (out) out.innerHTML = '<p class="muted">보내는 중…</p>';
    var res = await ATC.connectors.execute(inst, connVars(), { approved: approved });
    state.connLast = state.connLast || {};
    state.connLast[id] = res;
    if (out) out.innerHTML = connResultHtml(res);
    log(res.ok ? 'ok' : 'warn', '커넥터 ' + inst.name + ' ' + (res.ok ? '전송 성공' : '실패: ' + res.message));
    toast(res.ok ? '전송했습니다 — HTTP ' + res.status : res.message, res.ok ? 'ok' : 'warn');
    if (res.ok) closeModal();
    render();
  }

  function connResultHtml(res) {
    return '<div class="result-box ' + (res.ok ? 'ok' : 'err') + '">' +
      '<b>' + (res.ok ? '성공' : '실패') + '</b> <span>' + h(res.message || '') + '</span>' +
      (res.status ? '<em>HTTP ' + res.status + ' · ' + res.ms + 'ms' + (res.attempts > 1 ? ' · ' + res.attempts + '회 시도' : '') + '</em>' : '') +
      '<details><summary>요청 미리보기</summary><pre>' + h(res.request.method + ' ' + res.request.url + '\n\n' + (res.request.body || '')) + '</pre></details>' +
      (res.response ? '<details><summary>응답</summary><pre>' + h(res.response.text || '') + '</pre></details>' : '') +
      '</div>';
  }

  function approvalCard(req, inst, onApprove) {
    modal('<h2>외부로 보낼까요?</h2>' +
      '<p class="modal-lead">' + h(inst.name) + ' 에 아래 요청이 실제로 전송됩니다. 내용을 확인하고 허락해 주세요.</p>' +
      '<dl class="approve-dl"><div><dt>대상</dt><dd>' + h(req.url) + '</dd></div>' +
      '<div><dt>방식</dt><dd>' + h(req.method) + '</dd></div>' +
      '<div><dt>인증</dt><dd>•••• (저장된 토큰 사용)</dd></div></dl>' +
      (req.body ? '<pre class="approve-body">' + h(req.body) + '</pre>' : '') +
      (req.missing.length ? '<p class="conn-warn">비어 있는 값: ' + h(req.missing.join(', ')) + '</p>' : '') +
      '<div class="modal-actions"><button class="btn primary" data-act="approve-send">허락하고 보내기</button>' +
      '<button class="btn ghost" data-act="modal-close">취소</button></div>');
    state._onApprove = function () { closeModal(); onApprove(); };
  }

  /* ---------------------------------------------------------------- 이벤트 */
  var handlers = {
    'sample': function () { loadSample(); },
    'run-again': function () { runAnalysis(); },
    'reset': function () {
      state.mode = 'data'; state.tables = []; state.metrics = null; state.deptReports = null;
      state.gaps = []; state.proposals = []; state.brief = null; state.agents = [];
      state.tasks = []; state.approvals = []; state.log = []; state.prompt = null; state.dataLabel = '';
      state.docs = []; state.images = []; state.photoNote = ''; state.generic = null; state.doc = null; state.analysisMode = 'dept';
      state.filePlan = null; state.fileRefs = [];
      render();
    },
    'go': function (el) { state.view = el.getAttribute('data-v'); render(); },
    'goto-decision': function (el) {
      state.view = 'decide'; render();
      var gid = el.getAttribute('data-v');
      var p = state.proposals.filter(function (x) { return x.gapId === gid; })[0];
      if (p) {
        var node = document.getElementById('dec-' + p.id);
        if (node) node.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    },
    'approve': function (el) { approve(el.getAttribute('data-p'), el.getAttribute('data-o')); },
    'download': function (el) { download(el.getAttribute('data-v')); },
    'doc-tab': function (el) { state.docTab = el.getAttribute('data-v'); render(); },
    'design-toggle': function () { state.pkPanel = !state.pkPanel; state.view = 'docs'; state.docTab = 'pptx'; render(); },
    'design-group': function (el) { state.pkGroup = el.getAttribute('data-v'); state.pkPanel = true; render(); },
    'design-reset': function () { state.pptDesign = PK.defaultId(); save(); render(); toast('추천 디자인으로 되돌렸어요.', 'ok'); },
    'design-pick': function (el) {
      var id = el.getAttribute('data-v');
      var pack = PK.get(id);
      if (!pack) return;
      state.pptDesign = id;
      save();
      render();
      log('file', 'PPT 디자인 선택: ' + pack.name);
      toast('「' + pack.name + '」 디자인으로 바꿨어요. 미리보기와 내려받기 파일에 바로 적용됩니다.', 'ok');
      var anchor = document.querySelector('.pk-picker');
      if (anchor && anchor.scrollIntoView) anchor.scrollIntoView({ behavior: 'smooth', block: 'start' });
    },
    'sheet-tab': function (el) {
      document.querySelectorAll('.sheet-tab').forEach(function (b) { b.classList.toggle('active', b === el); });
      document.querySelectorAll('.sheet').forEach(function (s) { s.classList.toggle('active', s.getAttribute('data-sheet') === el.getAttribute('data-v')); });
      state.sheetTab = Number(el.getAttribute('data-v')) || 0;
      var charts = document.querySelectorAll('.mini-charts');
      if (charts.length && state.prompt && state.prompt.excelPlan) {
        var plan = state.prompt.excelPlan;
        var list = (plan.charts || []).filter(function (c) { return (c.sheetIndex || 0) === state.sheetTab; });
        charts.forEach(function (wrap) { wrap.innerHTML = list.map(miniChart).join(''); });
      }
    },
    'mail-copy': function () { var m = state.mode === 'prompt' ? state.promptMail : O.mail(state); copyText(m.body, '메일 본문을 복사했어요.'); },
    'gmail': function () {
      var m = state.mode === 'prompt' ? state.promptMail : O.mail(state);
      var url = 'https://mail.google.com/mail/?view=cm&fs=1&to=' + encodeURIComponent(m.to || '') + '&su=' + encodeURIComponent(m.subject) + '&body=' + encodeURIComponent(m.body);
      window.open(url, '_blank', 'noopener');
      log('mail', 'Gmail 작성 창을 열었습니다 (발송은 사용자가 직접).');
      render();
    },
    'mailto': function () {
      var m = state.mode === 'prompt' ? state.promptMail : O.mail(state);
      location.href = 'mailto:' + encodeURIComponent(m.to || '') + '?subject=' + encodeURIComponent(m.subject) + '&body=' + encodeURIComponent(m.body);
      log('mail', '메일 앱으로 초안을 넘겼습니다.');
    },
    'goto-mail': function () { state.view = 'docs'; state.docTab = 'mail'; render(); },
    'prompt-run': function () { const el = document.getElementById('promptInput'); runPrompt(el ? el.value : state.promptText); },
    'ex-prompt': function (el) {
      const input = document.getElementById('promptInput');
      var v = el.getAttribute('data-v');
      if (input) { input.value = v; input.focus(); input.setSelectionRange(v.length, v.length); }
      state.promptText = v;
    },
    'prompt-reset': function () { state.mode = 'data'; state.prompt = null; state.promptMail = null; state.filePlan = null; render(); },
    'xlsx-tip': function () { xlsxTip(); },
    'modal-close': function () { closeModal(); },
    'approve-send': function () { if (state._onApprove) state._onApprove(); },
    'connector-open': function (el) { connectorOpen(el.getAttribute('data-v')); },
    'conn-save': function (el) { saveConn(el.getAttribute('data-v')); },
    'conn-test': function (el) { connTest(el.getAttribute('data-v')); },
    'conn-send': function (el) { connSend(el.getAttribute('data-v')); },
    'save-profile': function () {
      document.querySelectorAll('[data-profile]').forEach(function (el) {
        var k = el.getAttribute('data-profile');
        state.profile[k] = el.type === 'number' ? Number(el.value) : el.value;
      });
      if (hasData()) runAnalysis();
      save(); toast('회사 정보를 저장했어요.', 'ok');
    },
    'save-ai': function () {
      document.querySelectorAll('[data-ai]').forEach(function (el) { state.settings[el.getAttribute('data-ai')] = el.value; });
      save(); toast('AI 설정을 저장했어요.', 'ok');
    },
    'save-auto': function () {
      document.querySelectorAll('[data-auto]').forEach(function (el) { state.settings[el.getAttribute('data-auto')] = el.value; });
      save(); toast('자동 실행 시각을 저장했어요.', 'ok');
    },
    'ai-polish': async function () {
      if (!state.settings.aiKey) { toast('고급 설정에서 AI 키를 먼저 넣어 주세요.', 'warn'); return; }
      var model = buildModels().doc;
      var src = (state.docEdits.lead || model.lead || '') + '\n\n' +
        (model.sections || []).map(function (x, i) { return (i + 1) + '. ' + x.heading + ' — ' + (x.lead || ''); }).join('\n');
      modal('<h2>AI로 문장을 다듬을까요?</h2>' +
        '<p class="modal-lead">요약과 각 장의 첫 문장을 ' + h(state.settings.aiBase) + ' 로 보내 사람이 쓴 보고서 문체로 고칩니다. 회사 내부 문장이 외부로 나가는 점을 확인해 주세요.</p>' +
        '<pre class="approve-body">' + h(C.truncate(src, 600)) + '</pre>' +
        '<div class="modal-actions"><button class="btn primary" data-act="ai-polish-go">보내고 다듬기</button><button class="btn ghost" data-act="modal-close">취소</button></div>');
    },
    'ai-polish-go': async function () {
      closeModal();
      var model = buildModels().doc;
      var src = (state.docEdits.lead || model.lead || '');
      toast('문장을 다듬는 중…');
      try {
        var out = await ATC.style.polish(state.settings, src);
        state.docEdits.lead = out;
        log('ok', 'AI로 요약 문장을 다듬었습니다.');
        toast('요약 문장을 다듬었습니다.', 'ok');
        render();
      } catch (e) {
        showError('AI 호출에 실패했어요', e.message, [{ label: '고급 설정에서 키 확인', act: 'go', v: 'advanced' }]);
      }
    },
    'ai-test': async function () {
      var key = state.settings.aiKey;
      if (!key) { toast('API 키를 먼저 넣어 주세요.', 'warn'); return; }
      toast('연결을 확인하는 중…');
      try {
        var res = await fetch(state.settings.aiBase.replace(/\/$/, '') + '/models', { headers: { Authorization: 'Bearer ' + key } });
        if (!res.ok) throw new Error('HTTP ' + res.status + ' — 키나 주소를 확인해 주세요.');
        toast('AI 연결 성공', 'ok');
      } catch (e) {
        toast('AI 연결 실패: ' + (e.message || '네트워크/CORS'), 'warn');
      }
    },
    'agent': function (el) {
      var id = el.getAttribute('data-v');
      var a = state.agents.filter(function (x) { return x.id === id; })[0];
      if (!a) return;
      var target = a.module === 1 ? 'dept' : a.module === 2 ? 'gaps' : 'decide';
      modal('<h2>' + h(a.code) + ' · ' + h(a.name) + '</h2><p class="modal-lead">' + h(a.desc) + '</p>' +
        '<p class="muted">현재 상태: ' + h(a.note) + '</p>' +
        '<div class="modal-actions"><button class="btn primary" data-act="agent-go" data-v="' + target + '">관련 화면 열기</button><button class="btn ghost" data-act="modal-close">닫기</button></div>');
    },
    'agent-go': function (el) { closeModal(); state.view = el.getAttribute('data-v'); render(); },
    'photo-del': function (el) {
      var i = Number(el.getAttribute('data-v'));
      state.images = (state.images || []).filter(function (_, k) { return k !== i; });
      render();
    },
    'photo-clear': function () { state.images = []; state.photoNote = ''; render(); toast('사진을 모두 뺐습니다.', 'ok'); },
    'photo-vision': function () {
      if (!(state.images || []).length) { toast('사진을 먼저 올려 주세요.', 'warn'); return; }
      if (!ATC.vision.available(state.settings)) {
        toast('고급 설정에서 OpenAI API 키를 먼저 연결해 주세요.', 'warn');
        return;
      }
      modal('<h2>사진 속 글자를 AI로 읽을까요?</h2>' +
        '<p class="modal-lead">사진 ' + state.images.length + '장을 ' + h(state.settings.aiBase || 'https://api.openai.com/v1') + ' 로 보내 표·글자를 추출합니다. 회사 자료·개인정보가 사진에 있으면 보내지 마세요.</p>' +
        '<div class="modal-actions"><button class="btn primary" data-act="photo-vision-go">보내고 읽기</button><button class="btn ghost" data-act="modal-close">취소</button></div>');
    },
    'photo-vision-go': async function () {
      closeModal();
      toast('사진을 읽는 중…');
      try {
        var tables = [];
        for (var i = 0; i < state.images.length; i++) {
          var img = state.images[i];
          var text = await ATC.vision.read(state.settings, img);
          var parsed = ATC.vision.parseTable(text, img.name);
          if (parsed && parsed.table && parsed.table.rows.length) tables.push(parsed.table);
          else if (parsed && parsed.text) {
            var d = ATC.fileRead.textDoc(img.name + '.txt', parsed.text);
            d.source = img.name;
            state.docs = (state.docs || []).concat(d);
          }
        }
        if (tables.length) {
          state.tables = (state.tables || []).concat(tables);
          log('ok', '사진에서 표 ' + tables.length + '개를 읽었습니다 (AI Vision).');
          toast('사진에서 표 ' + tables.length + '개를 읽었습니다.', 'ok');
        } else {
          log('ok', '사진에서 글자를 읽었습니다 (AI Vision).');
          toast('사진에서 읽은 글을 문서로 정리했습니다.', 'ok');
        }
        runAnalysis();
      } catch (e) {
        showError('사진을 읽지 못했어요', e.message, [
          { label: '고급 설정에서 키 확인', act: 'go', v: 'advanced' },
          { label: '사진은 그대로 문서에 넣기', act: 'run-again' }
        ]);
      }
    }
  };

  document.addEventListener('click', function (ev) {
    var el = ev.target.closest('[data-act]');
    if (!el) return;
    var act = el.getAttribute('data-act');
    if (handlers[act]) {
      ev.preventDefault();
      handlers[act](el, ev);
    }
  });

  document.addEventListener('input', function (ev) {
    var el = ev.target;
    if (el.id === 'pkSearch') {
      state.pkQuery = el.value;
      var grid = document.getElementById('pkGrid');
      var count = document.getElementById('pkCount');
      if (grid) grid.innerHTML = pkGridHtml();
      if (count) count.textContent = PK.filtered({ q: state.pkQuery, group: state.pkGroup }).length + '개';
      return;
    }
    if (el.hasAttribute && el.hasAttribute('data-edit')) {
      state.docEdits[el.getAttribute('data-edit')] = el.textContent;
    }
  });
  document.addEventListener('blur', function (ev) {
    var el = ev.target;
    if (el.hasAttribute && el.hasAttribute('data-edit')) {
      state.docEdits[el.getAttribute('data-edit')] = el.textContent;
      toast('수정 내용을 저장했어요. 내려받기에 반영됩니다.', 'ok');
    }
  }, true);

  document.addEventListener('change', function (ev) {
    var el = ev.target;
    if (el && el.id === 'fileInput') {
      var picked = Array.prototype.slice.call(el.files || []);
      el.value = '';            /* 같은 파일을 다시 골라도 change 가 다시 발생하게 */
      handleFiles(picked);
    }
  });

  document.addEventListener('input', function (ev) {
    if (ev.target && ev.target.id === 'photoNote') state.photoNote = ev.target.value;
  });

  document.addEventListener('dragover', function (ev) {
    var drop = ev.target.closest('#drop');
    if (drop) { ev.preventDefault(); drop.classList.add('over'); }
  });
  document.addEventListener('dragleave', function (ev) {
    var drop = ev.target.closest('#drop');
    if (drop) drop.classList.remove('over');
  });
  document.addEventListener('drop', function (ev) {
    var drop = ev.target.closest('#drop');
    if (drop) {
      ev.preventDefault(); drop.classList.remove('over');
      handleFiles(ev.dataTransfer.files);
    }
  });

  document.querySelectorAll('.tab').forEach(function (t) {
    t.addEventListener('click', function () {
      state.view = t.getAttribute('data-view');
      render();
    });
  });

  document.getElementById('themeBtn').addEventListener('click', function () {
    var cur = document.documentElement.getAttribute('data-theme');
    var next = cur === 'dark' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', next);
    save();
  });

  /* ---------------------------------------------------------------- 시작 */
  load();
  render();
  window.ATC_APP = {
    state: state,
    run: runAnalysis,
    loadSample: loadSample,
    runPrompt: runPrompt,
    handleFiles: handleFiles,
    download: download,
    approve: approve,
    buildModels: buildModels,
    exportBase64: function (kind) {
      if (kind === 'mail') {
        var m = state.mode === 'prompt' ? state.promptMail : O.mail(state);
        var txt = m.subject + '\n\n' + m.body;
        var bytes = new TextEncoder().encode(txt);
        return { b64: ATC.zip.base64(bytes), size: bytes.length, name: O.fileName(state, 'mail') };
      }
      var built = O.build(state, kind);
      return { b64: ATC.zip.base64(built.bytes), size: built.bytes.length, name: O.fileName(state, kind) };
    },
    mailData: function () { return state.mode === 'prompt' ? state.promptMail : O.mail(state); },
    render: render,
    parser: { classify: D.classify, readFiles: D.readFiles }
  };
})(window);
