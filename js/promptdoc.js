/* ==========================================================================
   AI TEAM COMMAND · promptdoc.js
   첨부 파일 없이 자연어 요청만으로 문서 세트(Word·PPT·Excel·메일)를 만든다.
   · 요청에서 주제·문서 종류·기간·대상을 읽어 목차와 일정을 구조화한다.
   · 데이터가 없으므로 매출·실적 같은 수치는 절대 만들지 않는다.
     숫자가 필요한 칸은 '입력 필요'로 비워 두고, 엑셀에서 채우면 계산되게 만든다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  var KIND_DEFS = [
    { id: 'minutes', label: '회의록', kw: ['회의록', '회의 정리', '회의내용', '미팅노트', '미팅 정리', '논의 정리'] },
    { id: 'fix', label: '대책안', kw: ['대책', '개선', '감소', '줄이', '줄여', '해결', '불만', '클레임', '문제', '리콜', '재발'] },
    { id: 'plan', label: '추진 계획', kw: ['착수', '계획', '프로젝트', '일정', '킥오프', 'kickoff', '로드맵', '도입'] },
    { id: 'proposal', label: '제안서', kw: ['제안', '견적', '입찰', '수주', '제안서'] },
    { id: 'report', label: '보고서', kw: ['보고', '리포트', '분석', '현황', '실적', '결과'] }
  ];

  var DOC_WORDS = [
    { id: 'pptx', kw: ['ppt', '피피티', '파워포인트', '프레젠테이션', '발표자료', '슬라이드'] },
    { id: 'docx', kw: ['워드', 'word', '공문', '보고서', '문서', '회의록', '대책안', '계획서', '제안서'] },
    { id: 'xlsx', kw: ['엑셀', 'excel', '스프레드시트', '일정표', '일정', '표로', '시트', '간트'] },
    { id: 'mail', kw: ['메일', '이메일', '메일초안', '메일 초안', '안내문'] }
  ];

  var STOP = ['만들어줘', '만들어', '작성해줘', '작성해', '써줘', '써주세요', '해줘', '해주세요', '부탁해', '부탁드려', '정리해줘', '정리해', '준비해줘', '뽑아줘', '생성해줘', '좀'];

  function norm(s) {
    return String(s || '').replace(/\s+/g, ' ').trim();
  }

  function detectKind(text) {
    var t = text.toLowerCase();
    var best = null, bestScore = 0;
    KIND_DEFS.forEach(function (k) {
      var score = 0;
      k.kw.forEach(function (w) { if (t.indexOf(w.toLowerCase()) >= 0) score += w.length; });
      if (score > bestScore) { bestScore = score; best = k.id; }
    });
    return best || 'report';
  }

  function detectDocs(text) {
    var t = text.toLowerCase();
    var out = [];
    DOC_WORDS.forEach(function (d) {
      if (d.kw.some(function (w) { return t.indexOf(w.toLowerCase()) >= 0; })) out.push(d.id);
    });
    /* 문서를 하나도 말하지 않으면 네 가지를 모두 만든다 */
    if (!out.length) return ['docx', 'pptx', 'xlsx', 'mail'];
    /* 워드/피피티/엑셀을 말하면 메일 초안도 함께 제공 (요청에 메일이 없어도 '보고용'으로 유용) */
    return out;
  }

  function detectWeeks(text) {
    var m = text.match(/(\d+)\s*(주|주일|주차)/);
    if (m) return C.clamp(Number(m[1]), 1, 26);
    m = text.match(/(\d+)\s*개월/);
    if (m) return C.clamp(Number(m[1]) * 4, 1, 52);
    m = text.match(/(\d+)\s*일/);
    if (m) return C.clamp(Math.ceil(Number(m[1]) / 7), 1, 26);
    return 4;
  }

  function detectAudience(text) {
    if (/대표|경영진|임원|이사회/.test(text)) return { key: 'exec', label: '대표·경영진' };
    if (/고객|외부|거래처|파트너/.test(text)) return { key: 'external', label: '외부 파트너' };
    if (/팀|부서|실무/.test(text)) return { key: 'team', label: '팀·실무진' };
    return { key: 'exec', label: '대표·경영진' };
  }

  function extractTopic(text) {
    var t = norm(text);
    /* 요청 문장에서 문서 종류·요청 동사를 걷어낸다 */
    DOC_WORDS.forEach(function (d) {
      d.kw.forEach(function (w) {
        t = t.replace(new RegExp(w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'), ' ');
      });
    });
    STOP.forEach(function (w) {
      t = t.replace(new RegExp(w + '(과|와|랑|을|를|으로|로)?', 'g'), ' ');
    });
    t = t.replace(/[,\u00B7·/|]+/g, ' ');
    t = t.replace(/\s(와|과|랑|및|그리고)\s/g, ' ');
    t = t.replace(/^(와|과|랑|및)\s+/, '').replace(/\s+(와|과|랑|및)$/, '');
    t = t.replace(/\s+/g, ' ').trim();
    t = t.replace(/^[「『"'(\[]+|[」』"')\]]+$/g, '').trim();
    t = t.replace(/(을|를|의|에|에서|으로|로)$/g, '').trim();
    if (!t) return '신규 과제';
    return t.length > 42 ? t.slice(0, 42) + '…' : t;
  }

  function titleFor(kind, topic) {
    var suffix = {
      minutes: ' 회의록', fix: ' 대책안', plan: ' 추진 계획', proposal: ' 제안서', report: ' 보고서'
    };
    if (kind === 'plan' && /계획|착수/.test(topic)) return topic;
    if (kind === 'minutes' && /회의록/.test(topic)) return topic;
    if (kind === 'fix' && /대책/.test(topic)) return topic;
    if (kind === 'report' && /보고서/.test(topic)) return topic;
    return topic + (suffix[kind] || ' 문서');
  }

  function addBusinessDays(date, days) {
    var d = new Date(date.getTime());
    var added = 0;
    while (added < days) {
      d.setDate(d.getDate() + 1);
      if (d.getDay() !== 0 && d.getDay() !== 6) added += 1;
    }
    return d;
  }

  function buildSchedule(parsed, startDate) {
    var weeks = parsed.weeks;
    var phases = [
      { name: '1. 착수', task: '현황 파악·이해관계자 정리', owner: 'PM' },
      { name: '2. 설계', task: '실행안·범위 확정, 승인 요청', owner: 'PM · 실무' },
      { name: '3. 실행', task: '과제 실행 및 주간 점검', owner: '실무팀' },
      { name: '4. 마무리', task: '결과 정리·보고, 개선안 반영', owner: 'PM' }
    ];
    var per = Math.max(1, Math.round(weeks / 4));
    var rows = [];
    var cursor = startDate.getTime();
    phases.forEach(function (p, i) {
      var start = new Date(cursor);
      var end = addBusinessDays(start, per * 5 - 1);
      rows.push({
        no: i + 1,
        phase: p.name,
        task: p.task.replace('현황', parsed.topic + ' 현황'),
        owner: p.owner,
        start: C.fmtDate(start),
        end: C.fmtDate(end),
        days: per * 7
      });
      cursor = addBusinessDays(end, 1).getTime();
    });
    return rows;
  }

  function kpisFor(kind, topic) {
    var sets = {
      plan: [
        { name: '일정 준수율', method: '계획 대비 완료 과제 수', unit: '%' },
        { name: '산출물 완성도', method: '검토 의견 반영 건수', unit: '건' },
        { name: '이해관계자 승인', method: '승인 완료 단계 수', unit: '단계' },
        { name: '예산 집행률', method: '집행액 ÷ 계획액', unit: '%' }
      ],
      fix: [
        { name: '불만 건수', method: '기간 내 접수 건수', unit: '건' },
        { name: '재발률', method: '재접수 ÷ 전체 접수', unit: '%' },
        { name: '평균 응답시간', method: '첫 응답까지 걸린 시간', unit: '분' },
        { name: '만족도', method: '5점 만점 설문', unit: '점' }
      ],
      minutes: [
        { name: '액션아이템 완료율', method: '완료 ÷ 전체 액션', unit: '%' },
        { name: '후속 처리일', method: '회의 후 처리까지 걸린 일수', unit: '일' },
        { name: '참석률', method: '참석 인원 ÷ 초대 인원', unit: '%' }
      ],
      proposal: [
        { name: '제안 채택률', method: '채택 ÷ 제안', unit: '%' },
        { name: '견적 정확도', method: '실제 비용 ÷ 제안 비용', unit: '%' },
        { name: '검토 소요일', method: '제안 후 회신까지', unit: '일' }
      ],
      report: [
        { name: '핵심 지표 1', method: '측정 방법 입력', unit: '' },
        { name: '핵심 지표 2', method: '측정 방법 입력', unit: '' },
        { name: '핵심 지표 3', method: '측정 방법 입력', unit: '' }
      ]
    };
    return (sets[kind] || sets.report).map(function (k) {
      return { name: k.name, target: '', actual: '', method: k.method, unit: k.unit };
    });
  }

  function risksFor(kind) {
    var base = [
      { risk: '일정 지연', impact: '중', response: '주간 점검에서 지연 과제를 먼저 꺼내고 담당·기한 재조정', owner: 'PM' },
      { risk: '담당자 부재·겸임', impact: '중', response: '업무별 대체 담당을 사전에 지정', owner: '팀장' },
      { risk: '범위 확대', impact: '높음', response: '이번 단계에서 하지 않을 일을 문서에 명시', owner: 'PM' }
    ];
    if (kind === 'fix') base.push({ risk: '현상만 가리고 재발', impact: '높음', response: '원인 태그를 남기고 2주 뒤 재발률 재측정', owner: '고객지원' });
    if (kind === 'proposal') base.push({ risk: '비용 과소 산정', impact: '높음', response: '견적에 예비비 항목을 별도 표기', owner: '재무' });
    return base;
  }

  function sectionsFor(parsed) {
    var t = parsed.topic, k = parsed.kind;
    var sections = [];

    if (k === 'minutes') {
      sections.push({ heading: '회의 개요', lead: '「' + t + '」 회의에서 나온 내용을 정리했습니다. 일시와 참석자는 실제 값으로 채워 주세요.',
        table: { cols: ['항목', '내용'], rows: [['일시', '입력 필요'], ['장소', '입력 필요'], ['참석', '입력 필요'], ['목적', t + ' 관련 의사결정']], weights: [1, 4], aligns: ['left', 'left'], size: 9 } });
      sections.push({ heading: '안건', bullets: ['안건 1 — ' + t + ' 현황 공유', '안건 2 — 쟁점과 대안 논의', '안건 3 — 후속 조치 확정'] });
      sections.push({ heading: '결정 사항', bullets: ['결정 1 — (회의에서 확정된 내용을 적어 주세요)', '결정 2 — (담당과 기한을 함께 적습니다)'],
        note: '결정이 없었다면 「보류」와 사유를 적는 편이 좋습니다.' });
    } else if (k === 'fix') {
      sections.push({ heading: '문제 정의', lead: '무엇이 문제인지부터 한 줄로 정리했습니다. 확인되는 대로 아래 표를 채우면 됩니다.',
        bullets: ['현상 — (언제부터, 어떤 고객·채널에서 발생했는지 적어 주세요)', '영향 — 응대 시간·재문의·이탈 가능성', '현재 대응 — 임시 조치와 한계'] });
      sections.push({ heading: '원인 가설', table: { cols: ['가설', '확인 방법', '확인 결과'], rows: [['안내 부족', '문의 유형 분류', '입력 필요'], ['처리 지연', '첫 응답 시간 측정', '입력 필요'], ['담당 과부하', '인당 처리 건수', '입력 필요']], weights: [2, 3, 1.4], aligns: ['left', 'left', 'left'], size: 9 } });
      sections.push({ heading: '대책', table: { cols: ['구분', '대책', '담당', '기한'], rows: [['즉시', '적체 우선 처리·인력 재배치', '고객지원', 'D+2'], ['구조', '반복 문의 FAQ·자동 분류', '운영', 'D+7'], ['예방', '원인 태그와 재발 점검', 'PM', 'D+14']], weights: [1, 4, 1.4, 1], aligns: ['left', 'left', 'left', 'left'], size: 9 } });
    } else if (k === 'proposal') {
      sections.push({ heading: '제안 배경', lead: '제안드리는 이유를 세 줄로 정리했습니다.', bullets: ['현재 상황 — (고객이 겪는 불편을 적어 주세요)', '기회 — 지금 진행할 때의 이점', '요청 사항 — 검토해 주실 범위'] });
      sections.push({ heading: '제안 내용', bullets: ['1단계 — 현황 진단과 범위 확정', '2단계 — 실행안 적용', '3단계 — 결과 측정과 개선'] });
      sections.push({ heading: '기대 효과', bullets: ['정량 효과 — (측정 지표와 목표를 적어 주세요)', '정성 효과 — 응대 품질·브랜드 신뢰'], note: '확인되지 않은 수치는 넣지 않았습니다. 측정값이 나오면 이 자리에 적습니다.' });
    } else if (k === 'plan') {
      sections.push({ heading: '추진 배경과 목적', lead: '무엇을, 왜, 어디까지 할지 정리했습니다.', bullets: ['배경 — (왜 지금 시작하는지 적어 주세요)', '목적 — 이번 추진으로 얻으려는 결과', '성공 기준 — 일정·산출물·승인 3가지'] });
      sections.push({ heading: '추진 범위', table: { cols: ['구분', '내용'], rows: [['포함', t + ' 실행에 필요한 과제·산출물'], ['제외', '이번 단계에서 다루지 않는 범위(명시 필요)']], weights: [1, 5], aligns: ['left', 'left'], size: 9 } });
    } else {
      sections.push({ heading: '배경', lead: '확인된 내용만 담았습니다. 빠진 항목은 알려 주세요.', bullets: ['현황 — (확인된 사실을 적어 주세요)', '쟁점 — 결정이 필요한 부분', '요청 — 검토·승인 범위'] });
    }

    sections.push({
      heading: '추진 일정',
      lead: parsed.weeks + '주 일정을 영업일 기준으로 나눴습니다. 주말은 뺐고, 공휴일은 반영하지 않았습니다.',
      table: {
        cols: ['단계', '과제', '담당', '시작', '종료'],
        rows: parsed.schedule.map(function (r) { return [r.phase, r.task, r.owner, r.start, r.end]; }),
        weights: [1.2, 4, 1.2, 1.3, 1.3], aligns: ['left', 'left', 'left', 'left', 'left'], size: 8.5
      },
      note: '기한은 영업일 기준입니다.'
    });

    sections.push({
      heading: '역할 분담',
      table: {
        cols: ['역할', '담당', '책임', '협조'],
        rows: [
          ['의사결정', '대표·경영진', '승인·우선순위 조정', '—'],
          ['총괄', 'PM', '일정·산출물 관리', '전 부서'],
          ['실행', '실무팀', '과제 수행', 'PM'],
          ['지원', '재무·운영', '예산·시스템 지원', 'PM']
        ],
        weights: [1.2, 1.6, 3, 1.4], aligns: ['left', 'left', 'left', 'left'], size: 9
      }
    });

    sections.push({
      heading: '리스크와 대응',
      table: {
        cols: ['리스크', '영향', '대응', '담당'],
        rows: parsed.risks.map(function (r) { return [r.risk, r.impact, r.response, r.owner]; }),
        weights: [1.6, 0.8, 4.2, 1.2], aligns: ['left', 'left', 'left', 'left'], size: 9
      }
    });

    return sections;
  }

  function checklistFor(parsed) {
    var t = parsed.topic;
    var items = [
      { task: '이해관계자 확정 및 역할 공유', owner: 'PM', dueDays: 2 },
      { task: t + ' 범위·제외 항목 문서화', owner: 'PM', dueDays: 3 },
      { task: '실행 과제별 담당·기한 배정', owner: '팀장', dueDays: 5 },
      { task: '필요 자원·예산 확인', owner: '재무', dueDays: 7 },
      { task: '1차 진행 점검 회의', owner: 'PM', dueDays: 10 },
      { task: '중간 결과 보고', owner: 'PM', dueDays: 14 },
      { task: '최종 산출물 검토·승인', owner: '경영진', dueDays: parsed.weeks * 7 - 2 },
      { task: '회고 및 개선안 반영', owner: 'PM', dueDays: parsed.weeks * 7 }
    ];
    var start = parsed.startDate;
    return items.map(function (it, i) {
      return { no: i + 1, task: it.task, owner: it.owner, due: C.fmtDate(addBusinessDays(start, it.dueDays)), done: 0 };
    });
  }


  /* ======================================================================
     조건·규칙 파서 — "80점 이상은 합격, 80점 미만은 불합격" 같은 문장을
     실제 엑셀 수식(=IF(C5>=80,"합격","불합격"))으로 바꾼다.
     ====================================================================== */
  var LABEL_STOP = ['이상', '미만', '이하', '초과', '점수', '성적', '기준', '경우', '때', '그', '이', '가', '은', '는', '을', '를', '점', '명'];

  function cleanLabel(s) {
    return String(s || '')
      .replace(/^[\s"'「『(]+|[\s"'」』).,;:]+$/g, '')
      .replace(/(을|를|은|는|이|가|의|로|으로)$/, '')
      .trim();
  }

  function extractSubject(text) {
    var m = String(text).match(/([가-힣A-Za-z]{2,14})\s*(?:\d+(?:\.\d+)?\s*(?:점|%|퍼센트))/);
    if (m) {
      return m[1].replace(/(이|가|은|는|의|에서|을|를|로)$/, '').trim();
    }
    if (/달성률|달성율|목표\s*대비/.test(text)) return '달성률';
    if (/등급|학점/.test(text)) return '점수';
    return '';
  }

  function parseRule(text) {
    var t = String(text || '');
    var percent = /%|퍼센트|달성률|달성율|비율/.test(t);
    var bands = [];
    var m;
    var re = /(\d+(?:\.\d+)?)\s*(점|%|퍼센트)?\s*(이상|초과)\s*(?:은|는|이|가|:)?\s*([가-힣A-Za-z0-9]+)/g;
    while ((m = re.exec(t)) !== null) {
      var label = cleanLabel(m[4]);
      if (!label || LABEL_STOP.indexOf(label) >= 0) continue;
      if (bands.some(function (b) { return b.min === Number(m[1]); })) continue;
      bands.push({ min: Number(m[1]), label: label });
    }
    var fail = null;
    var rf = /(\d+(?:\.\d+)?)\s*(점|%|퍼센트)?\s*(미만|이하)\s*(?:은|는|이|가|:)?\s*([가-힣A-Za-z0-9]+)/g;
    while ((m = rf.exec(t)) !== null) {
      var l2 = cleanLabel(m[4]);
      if (!l2 || LABEL_STOP.indexOf(l2) >= 0) continue;
      fail = { max: Number(m[1]), label: l2 };
    }
    if (!bands.length && !fail) return null;

    bands.sort(function (a, b) { return b.min - a.min; });
    var grades = bands.length >= 2;
    var subject = extractSubject(t);
    if (!subject) subject = percent ? '달성률' : '점수';
    var scoreHeader = /점수|성적|달성률|달성율|비율/.test(subject) ? subject : subject + (percent ? ' 달성률' : ' 점수');
    var passLabel = bands.length ? bands[0].label : '통과';
    var failLabel = fail ? fail.label : (grades && /^[A-F]$/.test(bands[0].label) ? 'F' : '미달');

    return {
      kind: grades ? 'grades' : (percent ? 'percent' : 'passfail'),
      bands: bands,
      threshold: bands.length ? bands[0].min : (fail ? fail.max : null),
      passLabel: passLabel,
      failLabel: failLabel,
      percent: percent,
      subject: subject,
      scoreHeader: scoreHeader,
      unit: percent ? '%' : '점',
      sample: bands.length ? (bands[0].min + (percent ? '%' : '점') + ' 이상 ' + passLabel) + (fail ? ' / ' + fail.max + (percent ? '%' : '점') + ' 미만 ' + fail.label : '') : ''
    };
  }

  /** 첨부 표에서 (이름, 값) 행을 뽑는다 — 점수/비율 열과 이름 열을 자동 탐색 */
  function ruleRowsFromTables(tables, rule) {
    if (!tables || !tables.length) return [];
    var scoreRe = rule.percent ? /달성|비율|률|율|percent|rate|score|점수|값|value/i : /점수|성적|score|점|값|value|실적/i;
    var nameRe = /이름|성명|name|학생|직원|담당|대상/i;
    var out = [];
    tables.forEach(function (tbl) {
      var scoreIdx = -1, nameIdx = -1;
      (tbl.headers || []).forEach(function (hd, i) {
        if (scoreIdx < 0 && scoreRe.test(String(hd))) {
          var numeric = (tbl.rows || []).filter(function (r) { return C.toNumber(r[i]) !== null; }).length;
          if (numeric >= Math.max(1, Math.floor(tbl.rows.length * 0.5))) scoreIdx = i;
        }
        if (nameIdx < 0 && nameRe.test(String(hd))) nameIdx = i;
      });
      if (scoreIdx < 0) return;
      (tbl.rows || []).slice(0, 60).forEach(function (r) {
        var v = C.toNumber(r[scoreIdx]);
        if (v === null) return;
        if (rule.percent && v > 1) v = v / 100;
        out.push({ name: nameIdx >= 0 ? String(r[nameIdx]) : '', value: v });
      });
    });
    return out;
  }

  /** 본문에 적힌 명단("홍길동 95, 김철수 78")을 읽는다 — 애매하면 만들지 않는다 */
  function ruleRowsFromText(text) {
    var t = String(text || '');
    var pairs = [];
    var re = /([가-힣]{2,4})\s*(?:님|씨|학생)?\s*(?:은|는|이|가|:)?\s*(\d{1,3}(?:\.\d+)?)\s*(?:점|%)?/g;
    var m;
    while ((m = re.exec(t)) !== null) {
      var name = m[1];
      if (/점수|성적|합격|불합격|이상|미만|기준|달성|미달|등급|판정|엑셀|파일/.test(name)) continue;
      pairs.push({ name: name, value: Number(m[2]) });
    }
    /* 같은 이름이 두 번 이상 잡히면 문장 해석이 틀린 것이므로 쓰지 않는다 */
    var names = {};
    pairs.forEach(function (p) { names[p.name] = (names[p.name] || 0) + 1; });
    var dup = Object.keys(names).some(function (k) { return names[k] > 1; });
    if (pairs.length < 2 || dup) return [];
    return pairs.slice(0, 60);
  }

  function judgmentFor(rule, v) {
    if (v === null || v === undefined || isNaN(v)) return '';
    if (rule.kind === 'grades') {
      for (var i = 0; i < rule.bands.length; i++) {
        if (v >= rule.bands[i].min) return rule.bands[i].label;
      }
      return rule.failLabel;
    }
    var th = rule.threshold;
    return v >= th ? rule.passLabel : rule.failLabel;
  }

  function parse(text, profile, tables) {
    var raw = norm(text);
    var kind = detectKind(raw);
    var docs = detectDocs(raw);
    var topic = extractTopic(raw);
    var weeks = detectWeeks(raw);
    var audience = detectAudience(raw);
    var startDate = addBusinessDays(new Date(), 1);

    var parsed = {
      raw: raw,
      topic: topic,
      kind: kind,
      kindLabel: (KIND_DEFS.filter(function (k) { return k.id === kind; })[0] || {}).label || '문서',
      title: titleFor(kind, topic),
      docs: docs,
      weeks: weeks,
      audience: audience,
      startDate: startDate
    };
    /* 규칙(조건식)을 먼저 읽는다 — 주제·제목이 규칙에 맞게 정리된다 */
    parsed.rule = parseRule(raw);
    if (parsed.rule) {
      parsed.topic = parsed.rule.subject || parsed.topic;
      parsed.title = (parsed.rule.subject || '점수') + ' 판정표';
      parsed.kindLabel = parsed.rule.kind === 'grades' ? '등급 판정' : '합격 판정';
      var fromText = ruleRowsFromText(raw);
      parsed.ruleRows = fromText;
      parsed.ruleSource = fromText.length ? '본문 명단' : '입력 양식';
      if (parsed.docs.indexOf('xlsx') < 0) parsed.docs.push('xlsx');
    }
    /* 피벗 · 차트 · 대시보드 요청이면 엑셀 설계도를 함께 만든다 (규칙 판정과는 별개) */
    parsed.excelPlan = null;
    if (ATC.excelAI && !parsed.rule && ATC.excelAI.detect(raw)) {
      try {
        parsed.excelPlan = ATC.excelAI.plan({ text: raw, tables: tables || null, profile: profile || {}, today: new Date() });
        var pm = parsed.excelPlan.meta;
        parsed.topic = pm.rowField + (pm.colField ? ' · ' + pm.colField : '') + ' 분석';
        parsed.title = parsed.topic + ' 피벗 대시보드';
        parsed.kindLabel = '피벗 · 대시보드';
        parsed.docs = ['xlsx'];
      } catch (e) {
        parsed.excelPlan = null;
      }
    }
    parsed.schedule = buildSchedule(parsed, startDate);
    parsed.kpis = kpisFor(kind, parsed.topic);
    parsed.risks = risksFor(kind);
    parsed.checklist = checklistFor(parsed);
    parsed.sections = sectionsFor(parsed);
    parsed.createdAt = new Date();
    return parsed;
  }

  function mailFor(parsed, profile) {
    var subject = '[' + (profile.company || '') + '] ' + parsed.title + ' 검토 요청';
    var body = [
      '안녕하세요. ' + (profile.company || '') + ' ' + (profile.department || '') + ' ' + (profile.author || '') + '입니다.',
      '',
      '「' + parsed.title + '」 초안을 정리해 공유드립니다. 검토 후 회신 부탁드립니다.',
      '',
      '■ 요약',
      '- 주제: ' + parsed.topic,
      '- 문서: ' + parsed.docs.map(function (d) { return ({ docx: 'Word', pptx: 'PPT', xlsx: 'Excel', mail: '메일' })[d]; }).join(' · '),
      '- 기간: ' + parsed.weeks + '주 (' + parsed.schedule[0].start + ' ~ ' + parsed.schedule[parsed.schedule.length - 1].end + ')',
      '',
      '■ 확인 부탁드리는 사항',
      '1. 추진 범위에서 빠진 항목이 없는지',
      '2. 일정과 담당이 실제 가용 인력과 맞는지',
      '3. 성과 지표의 목표값 (초안에는 비워 두었습니다)',
      '',
      '■ 회신 기한',
      A.replyDeadline(C.fmtDate(new Date()), 3) + '까지 회신 주시면 일정에 반영하겠습니다.',
      '',
      '감사합니다.',
      '',
      (profile.author || '') + ' 드림'
    ];
    if (profile.signature) body.push(profile.signature);
    return { to: profile.mailTo || '', cc: profile.mailCc || '', subject: subject, body: body.join('\n') };
  }

  ATC.promptdoc = {
    parse: parse,
    parseRule: parseRule,
    ruleRowsFromTables: ruleRowsFromTables,
    ruleRowsFromText: ruleRowsFromText,
    judgmentFor: judgmentFor,
    mailFor: mailFor,
    KIND_DEFS: KIND_DEFS,
    DOC_WORDS: DOC_WORDS,
    extractTopic: extractTopic,
    detectDocs: detectDocs,
    addBusinessDays: addBusinessDays
  };

  var A = ATC.agents || {};
})(window);
