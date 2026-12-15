/* ==========================================================================
   AI TEAM COMMAND · filereport.js
   "올린 파일 + 프롬프트" 유동 결합 엔진
   · 문서(PDF·PPTX·DOCX·TXT·MD)를 올리면 그 문서의 실제 소제목·문단·수치·표로
     PPT·Word·Excel·메일을 만든다 (고정 템플릿 문구를 쓰지 않는다)
   · 표(XLSX·CSV·TSV·JSON)를 올리면 원본 열과 행을 100% 유지한 채
     프롬프트가 요구한 계산 열(판정·등급·합계·평균·순위)을 실제 수식으로 더하고
     집계 시트·차트까지 올린 데이터 그대로 만든다
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function low(v) { return s(v).toLowerCase(); }
  function uniq(list) {
    var seen = {}, out = [];
    list.forEach(function (x) { var k = s(x); if (!k || seen[k]) return; seen[k] = 1; out.push(k); });
    return out;
  }

  var NUM_UNIT = '(?:%p|%|퍼센트|포인트|pt|조\\s?원|억\\s?원|억|만\\s?원|원|달러|불|엔|개|건|명|곳|배|쪽|페이지|시간|분|일|주|개월|년)';

  function countKorean(t) {
    var n = 0;
    for (var i = 0; i < t.length; i++) if (t.charCodeAt(i) >= 0xac00 && t.charCodeAt(i) <= 0xd7a3) n += 1;
    return n;
  }

  /** 문장으로 자른다 (한국어 종결 + 마침표) */
  function sentences(text) {
    return String(text || '')
      .replace(/\s+/g, ' ')
      .split(/(?<=[.。!?])\s+|(?<=다\.)\s*/)
      .map(function (x) { return x.trim(); })
      .filter(function (x) { return x.length >= 12; });
  }

  var NUM_STOP = /^(보다|그|이|저|및|등|약|총|현재|지난|올해|내년|작년|전년|동기|대비|가운데|이상|미만|이하|초과|그리고|또한|다만|특히|즉|한편|이때|당시|이번|다음|첫째|둘째|셋째|자료|출처|작성|기준|단위|합계|전체|평균)$/;
  var CREDIT = /^(자료|출처|작성|문의|담당|배포|보고|기준일|단위)\s*[:：]/;

  /** 문장에서 핵심 수치를 뽑는다 — 값과 그 앞의 말(지표 이름)을 함께 */
  function keyNumbers(text) {
    var out = [], seen = {};
    var lines = String(text || '').split(/\n+/);
    lines.forEach(function (line) {
      var flat = line.replace(/\s+/g, ' ').trim();
      if (!flat) return;
      var re = new RegExp('([가-힣A-Za-z][가-힣A-Za-z0-9·]*(?: [가-힣A-Za-z][가-힣A-Za-z0-9·]*){0,3})\\s*[:：]?\\s*([+-]?\\d[\\d,]*(?:\\.\\d+)?)\\s*(' + NUM_UNIT + ')', 'g');
      var m;
      while ((m = re.exec(flat)) !== null) {
        var rawLabel = s(m[1]).replace(/^(그리고|또한|이는|한편|다만|특히|즉|및|그|이|저|약|총|현재|지난|올해|내년|작년|전년|동기|대비)\s+/, '');
        var label = rawLabel.replace(/\s+/g, ' ').trim();
        if (!/(물가|증가|평가|국가|시가|단가|최저가|최고가|공급가|사이|놀이|길이|높이)$/.test(label)) {
          label = label.replace(/(은|는|이|가|을|를|의|에서|으로|로|와|과|도)$/, '').trim();
        }
        while (NUM_STOP.test(label)) {
          var sp = label.indexOf(' ');
          if (sp < 0) { label = ''; break; }
          label = label.slice(sp + 1).trim();
        }
        var num = m[2];
        var unit = s(m[3]).replace(/\s/g, '');
        if (!label || label.length < 2 || label.length > 22) continue;
        if (/^(년|월|일|분기|주차)$/.test(label)) continue;
        if (flat.length > 120 && label.length > 14) continue;
        var key = label + '|' + num + '|' + unit;
        if (seen[key]) continue;
        seen[key] = 1;
        out.push({ label: label, value: num, unit: unit, text: label + ' ' + num + unit, metricList: /·/.test(flat) });
      }
    });
    return out;
  }

  function compactNum(v) {
    var n = C.toNumber(String(v).replace(/,/g, ''));
    if (n === null) return String(v);
    if (Math.abs(n) >= 100000000) return (Math.round(n / 1000000) / 100) + '억';
    if (Math.abs(n) >= 10000) return C.fmtNum(Math.round(n / 1000) / 10) + '만';
    return C.fmtNum(Math.round(n * 10) / 10);
  }

  /* ======================================================================
     문서 → 구조 (소제목 · 문단 · 표)
     ====================================================================== */
  function tableToPpt(table) {
    var headers = (table.headers || []).slice(0, 7);
    var rows = (table.rows || []).slice(0, 8).map(function (r) {
      return headers.map(function (_, i) { return s(r[i]); });
    });
    var numeric = headers.map(function (h, i) {
      var n = 0;
      (table.rows || []).slice(0, 8).forEach(function (r) { if (C.toNumber(r[i]) !== null) n += 1; });
      return n >= Math.max(2, Math.floor(Math.min(8, (table.rows || []).length) * 0.6));
    });
    return {
      cols: headers,
      rows: rows,
      weights: headers.map(function (h, i) { return numeric[i] ? 1.3 : Math.max(1.6, Math.min(4.2, countKorean(h) * 0.8 + 1.2)); }),
      aligns: headers.map(function (h, i) { return numeric[i] ? 'r' : 'l'; }),
      size: 8.5
    };
  }

  function splitSections(doc) {
    var paragraphs = (doc.paragraphs || []).filter(function (p) { return s(p.text); });
    var out = [];
    var cur = null;
    paragraphs.forEach(function (p) {
      if (p.level) {
        cur = { heading: s(p.text), paras: [], page: p.page || p.slide || 0 };
        out.push(cur);
        return;
      }
      if (!cur) { cur = { heading: '', paras: [], page: p.page || 0 }; out.push(cur); }
      cur.paras.push(p);
    });
    return out.filter(function (sec) {
      return s(sec.heading) || sec.paras.length;
    });
  }

  function sectionOfDoc(doc) {
    var tables = doc.tables || [];
    var usedTables = {};
    var sections = [];

    /* PPTX 는 슬라이드가 곧 장이다 */
    if (doc.kind === 'pptx' && doc.slides && doc.slides.length) {
      doc.slides.forEach(function (sl, i) {
        var bullets = (sl.lines || []).filter(function (x) { return s(x); });
        var table = (sl.tables || [])[0] || null;
        if (table) usedTables[table.name] = 1;
        var isCover = i === 0 && bullets.length <= 1;
        sections.push({
          heading: s(sl.title) || ('슬라이드 ' + (i + 1)),
          paras: bullets.map(function (t) { return { text: s(t), bullet: true }; }),
          table: table,
          page: i + 1,
          cover: isCover
        });
      });
      /* 슬라이드에 붙지 않은 표는 마지막에 */
      tables.forEach(function (t) {
        if (usedTables[t.name]) return;
        sections.push({ heading: t.title || '표', paras: [], table: t, page: 0 });
      });
      return sections;
    }

    var split = splitSections(doc);
    split.forEach(function (sec) {
      sections.push({ heading: sec.heading, paras: sec.paras, table: null, page: sec.page });
    });
    /* 1차: 표 제목 == 소제목 */
    sections.forEach(function (sec) {
      tables.forEach(function (t) {
        if (usedTables[t.name] || sec.table) return;
        if (s(t.title) && s(sec.heading) && s(t.title) === s(sec.heading)) { sec.table = t; usedTables[t.name] = 1; }
      });
    });
    /* 2차: 같은 페이지의 마지막 소제목에 붙인다 (표는 보통 그 장 끝에 온다) */
    tables.forEach(function (t) {
      if (usedTables[t.name]) return;
      var onPage = sections.filter(function (sec) { return t.page && sec.page === t.page; });
      var host = onPage.length ? onPage[onPage.length - 1] : null;
      if (host && !host.table) { host.table = t; usedTables[t.name] = 1; }
    });
    tables.forEach(function (t) {
      if (usedTables[t.name]) return;
      sections.push({ heading: t.title || ('표 ' + (sections.length + 1)), paras: [], table: t, page: t.page || 0 });
    });
    return sections;
  }

  /** 소제목 하나 → 발표용 요약(리드·불릿·표) */
  function briefSection(sec, index) {
    var texts = sec.paras.map(function (p) { return s(p.text); })
      .filter(function (t) { return t && !CREDIT.test(t) && !/^[~\-–—]{3,}$/.test(t); });
    var joined = texts.join(' ');
    var sents = sentences(joined);
    var lead = texts.length ? C.truncate(texts[0], 190) : '';
    if (sec.table && !lead) lead = (sec.table.rows || []).length + '개 항목을 표로 정리했습니다.';

    /* 숫자가 들어간 문장을 먼저, 그다음 앞 문장 */
    var picks = [];
    var bullets = sec.paras.filter(function (p) { return p.bullet; }).map(function (p) { return s(p.text); });
    picks = picks.concat(bullets);
    sents.forEach(function (t) {
      if (/[0-9]/.test(t) && picks.indexOf(t) < 0) picks.push(t);
    });
    sents.forEach(function (t) { if (picks.indexOf(t) < 0) picks.push(t); });
    var out = uniq(picks.map(function (t) { return C.truncate(t, 150); })).slice(0, 5);
    /* 리드(첫 문장)와 같은 문장은 불릿에서 빼 중복을 없앤다 */
    if (lead) {
      var head = lead.replace(/\s+/g, '');
      out = out.filter(function (t) {
        var x = t.replace(/\s+/g, '');
        return head.indexOf(x.slice(0, Math.min(20, x.length))) !== 0;
      });
    }

    var takeaway = out.length ? C.truncate(out[0], 74) : (sec.heading || ('항목 ' + (index + 1)));
    var nums = keyNumbers(texts.join('\n')).slice(0, 2);
    if (!out.length && nums.length) {
      takeaway = C.truncate(nums.map(function (n) { return n.label + ' ' + n.value + n.unit; }).join(' · '), 74);
    }
    return {
      heading: sec.heading || ('항목 ' + (index + 1)),
      takeaway: takeaway,
      lead: lead,
      bullets: out,
      table: sec.table ? tableToPpt(sec.table) : null,
      numbers: keyNumbers(joined),
      page: sec.page
    };
  }

  /** 수치 후보 → 발표용 지표 4개 (문장이 아니라 지표 이름만) */
  function pickKpis(nums) {
    var VERB = /(힘입어|예상|전망|들어설|가능|늘어|줄어|올라|내려|그칠|웃돕|이어져|보입니다|입니다|합니다|했습니다|인하|상승|하락|차지|기록|달성|확대|축소|감소|증가|유지)/;
    var PARTICLE = /^(로|으로|는|은|가|이|에|에서|과|와|도|만|보다|까지|부터|및)\s+/;
    function stripEnd(x) {
      if (/(물가|증가|평가|국가|시가|단가|최저가|최고가|공급가|사이|놀이|길이|높이)$/.test(x)) return x;
      return x.replace(/(으로|로|은|는|이|가|을|를|의|에서|와|과|도|만)$/, '');
    }
    function cleanLabel(t) {
      var x = s(t).replace(PARTICLE, '').trim();
      x = x.replace(/^(그|이|저|그리고|또한|다만|특히|즉|한편|약|총|현재)\s+/, '').trim();
      return stripEnd(x);
    }
    var scored = [];
    nums.forEach(function (n) {
      var label = cleanLabel(n.label);
      if (!label || label.length < 2) return;
      if (VERB.test(label)) return;
      if (/^(회|율|로|는|은|이|가|를|을|에|와|과)\s/.test(label)) return;
      if (/·/.test(label)) return;
      if (/(인|한|된|할|될|는|은)$/.test(label) && label.length <= 6) return;
      var score = 0;
      if (n.metricList) score += 3;
      if (/%|퍼센트/.test(n.unit)) score += 2;
      if (/원|억|달러/.test(n.unit)) score += 2;
      if (/^\d{4}년/.test(label) || /년$/.test(label)) score -= 2;
      if (label.length <= 10) score += 1;
      scored.push({ n: n, label: label, score: score });
    });
    scored.sort(function (a, b) { return b.score - a.score; });
    var out = [], seen = {}, usedValue = {};
    scored.forEach(function (x) {
      if (out.length >= 4) return;
      var lk = x.label.replace(/\s/g, '');
      var vk = x.n.value + x.n.unit;
      if (seen[lk] || usedValue[vk]) return;
      seen[lk] = 1; usedValue[vk] = 1;
      out.push({ label: C.truncate(x.label, 16), value: x.n.value + x.n.unit, unit: '', note: '' });
    });
    return out;
  }

  /* ======================================================================
     문서 + 프롬프트 → 계획
     ====================================================================== */
  function docPlan(state, promptText, requested) {
    var docs = state.docs || [];
    var main = docs[0] || {};
    var name = s(main.name || (state.fileRefs && state.fileRefs[0] && state.fileRefs[0].name) || '문서');
    var baseName = name.replace(/\.[^.]+$/, '');

    var title = s(main.title) || baseName;
    /* 파일 이름이 '경제_전망_보고서' 같으면 띄어 쓴 제목으로 */
    if (!s(main.title)) title = baseName.replace(/[_-]+/g, ' ').trim();

    var sections = sectionOfDoc(main);
    if (!sections.length) return null;
    /* 표지 슬라이드(제목+한 줄)는 본문 목차에서 뺀다 */
    var body = sections.filter(function (sec) { return !sec.cover; });
    if (!body.length) body = sections;

    var briefs = body.map(briefSection).filter(function (b) {
      /* 제목·부제 줄만 있는 장, 표만 있는 장은 살리고 빈 장은 버린다 */
      return (b.bullets && b.bullets.length) || (b.table && b.table.rows && b.table.rows.length);
    });
    /* '핵심 수치' 장은 아래 지표 표로 다시 만들므로 중복되면 뺀다 */
    if (briefs.length > 1) {
      briefs = briefs.filter(function (b, i) {
        if (!/핵심\s*(수치|지표)|주요\s*지표/.test(b.heading)) return true;
        return (b.table && b.table.rows && b.table.rows.length) || i === 0;
      });
    }
    /* 첫 장이 문서 제목과 같으면(표지) 목차에서 뺀다 */
    if (briefs.length > 1 && s(briefs[0].heading) === s(title)) briefs.shift();
    /* 요약 성격의 장을 찾는다 */
    var summarySec = briefs.filter(function (b) { return /요약|개요|summary|핵심|abstract|executive/i.test(b.heading); })[0] || null;
    var conclusionSec = briefs.filter(function (b) { return /결론|제언|시사점|전망|다음\s*단계|개선|실행/i.test(b.heading); }).slice(-1)[0] || null;

    var numberLines = briefs.map(function (b) { return (b.bullets || []).join('\n'); }).join('\n');
    var nums = keyNumbers(s(main.text) || numberLines);
    var kpis = pickKpis(nums);

    var summaryPoints = [];
    if (summarySec) summaryPoints = summarySec.bullets.slice(0, 4);
    if (summaryPoints.length < 2) {
      summaryPoints = uniq(briefs.map(function (b) { return b.takeaway; })).slice(0, 4);
    }

    var pageCount = main.pageCount || (main.slides ? main.slides.length : 0);
    var tableCount = (main.tables || []).length;

    return {
      mode: 'doc',
      kind: main.kind || 'doc',
      fileName: name,
      sourceLabel: name,
      title: title,
      subtitle: name + (pageCount ? ' · ' + (main.kind === 'pptx' ? '슬라이드 ' + pageCount + '장' : pageCount + '쪽') : ''),
      lead: summarySec && summarySec.lead ? summarySec.lead : (briefs[0] ? briefs[0].lead : ''),
      sections: briefs,
      summary: summarySec,
      conclusion: conclusionSec,
      summaryPoints: summaryPoints,
      kpis: kpis,
      numbers: nums,
      tables: main.tables || [],
      pageCount: pageCount,
      tableCount: tableCount,
      chars: s(main.text).replace(/\s/g, '').length,
      requested: requested,
      raw: promptText
    };
  }

  function docPptModel(plan) {
    var secs = plan.sections.filter(function (b) { return b !== plan.summary; });
    var max = 8;
    var picked = secs.slice(0, max);
    var sections = picked.map(function (b) {
      var sec = {
        heading: b.heading,
        takeaway: b.takeaway,
        lead: b.lead,
        bullets: b.bullets,
        foot: ''
      };
      if (b.table && b.table.rows.length) { sec.table = b.table; }
      else { sec.bullets = (b.bullets || []).slice(0, 4); }
      return sec;
    });
    var actions = [];
    var src = plan.conclusion || plan.sections[plan.sections.length - 1];
    if (src) {
      (src.bullets || []).slice(0, 6).forEach(function (t) {
        actions.push({ task: C.truncate(t, 90), owner: '—', due: '—', status: '' });
      });
    }
    return {
      title: plan.title,
      subtitle: plan.subtitle,
      lead: plan.lead,
      typeLabel: '문서 요약',
      summaryTitle: '핵심 요약',
      summaryKicker: 'DOCUMENT SUMMARY',
      summaryPointsLabel: plan.fileName + ' 에서 읽은 핵심',
      kpis: plan.kpis.length ? plan.kpis : [{ label: '문서', value: plan.kind.toUpperCase(), unit: '', note: plan.fileName }],
      summaryPoints: plan.summaryPoints,
      sections: sections,
      actions: actions,
      meta: { author: (plan.author || '') },
      date: C.fmtKoreanDate(new Date()),
      sourceLabel: plan.fileName,
      closing: (function () {
        var c = plan.conclusion;
        if (c && (c.bullets || []).length) {
          return {
            kicker: 'CONCLUSION',
            title: C.truncate(c.heading + ' — ' + (c.bullets[0] || ''), 58),
            lead: C.truncate((c.bullets[1] || c.lead || ''), 150)
          };
        }
        return {
          kicker: 'SOURCE',
          title: C.truncate(plan.title, 46),
          lead: '원본: ' + plan.fileName + (plan.pageCount ? ' · ' + plan.pageCount + (plan.kind === 'pptx' ? '장' : '쪽') : '') + ' · 문서에 적힌 내용만 정리했습니다.'
        };
      })(),
      footer: C.truncate(plan.title, 30)
    };
  }

  function docSectionsForWord(plan) {
    var out = [];
    var summary = plan.summary;
    out.push({
      heading: '문서 개요',
      lead: plan.fileName + ' · ' + (plan.pageCount ? plan.pageCount + (plan.kind === 'pptx' ? '장' : '쪽') + ' · ' : '') + '소제목 ' + plan.sections.length + '개 · 표 ' + plan.tableCount + '개',
      bullets: plan.summaryPoints.length ? plan.summaryPoints : [plan.lead],
      note: '이 문서는 올려 주신 ' + plan.fileName + ' 의 내용을 그대로 정리한 것입니다.'
    });
    if (plan.kpis.length) {
      out.push({
        heading: '핵심 수치',
        lead: '문서에 적힌 수치를 그대로 옮겼습니다.',
        table: {
          cols: ['지표', '값', '출처'],
          rows: plan.kpis.map(function (k) { return [k.label, k.value, plan.fileName]; }),
          weights: [3, 2, 3], aligns: ['l', 'r', 'l'], size: 9
        }
      });
    }
    plan.sections.forEach(function (b) {
      if (b === plan.summary) return;
      var sec = {
        heading: b.heading,
        lead: b.lead,
        bullets: b.bullets.slice(0, 5)
      };
      if (b.table && b.table.rows.length) {
        sec.table = { cols: b.table.cols, rows: b.table.rows, weights: b.table.weights, aligns: b.table.aligns, size: 8.5 };
      }
      out.push(sec);
    });
    return out;
  }

  function docWordModel(plan) {
    return {
      title: plan.title,
      subtitle: plan.fileName + ' · ' + C.fmtKoreanDate(new Date()) + ' · 문서 요약',
      typeLabel: '문서 요약',
      company: '',
      date: C.fmtKoreanDate(new Date()),
      lead: plan.lead || (plan.title + ' 문서의 내용을 소제목과 수치 중심으로 정리했습니다.'),
      kpis: plan.kpis.length ? plan.kpis : [{ label: '소제목', value: String(plan.sections.length), unit: '개', note: plan.fileName }],
      meta: { author: '', department: '', docNo: 'ATC-' + C.fmtDate(new Date()).replace(/-/g, '') + '-01', distribute: '내부', version: 'v1.0' },
      sections: docSectionsForWord(plan),
      actions: (plan.conclusion ? plan.conclusion.bullets : []).slice(0, 6).map(function (t) {
        return { task: C.truncate(t, 90), owner: '—', due: '—', status: '' };
      }),
      sources: [
        '원본: ' + plan.fileName + (plan.pageCount ? ' · ' + plan.pageCount + (plan.kind === 'pptx' ? '장' : '쪽') : ''),
        '문단 ' + plan.sections.length + '개 장 · 표 ' + plan.tableCount + '개를 문서 순서대로 옮겼습니다',
        '수치는 원본 문서에 적힌 값 그대로이며, 새로 계산하거나 추정하지 않았습니다'
      ],
      footer: '원본 문서(' + plan.fileName + ')의 내용을 요약한 문서입니다. 외부 배포 전 원문과 대조해 주세요.'
    };
  }

  function docExcelSheets(plan) {
    var sheets = [];
    sheets.push({
      name: '문서 요약',
      previewName: '문서 요약',
      blocks: [
        { t: 'title', text: plan.title },
        { t: 'sub', text: plan.fileName + ' · ' + C.fmtKoreanDate(new Date()) + ' · 소제목 ' + plan.sections.length + '개 · 표 ' + plan.tableCount + '개' },
        { t: 'space', h: 1 },
        { t: 'kpi', items: (plan.kpis.length ? plan.kpis : [{ label: '소제목', value: String(plan.sections.length), unit: '개', note: '' }]).map(function (k) { return { label: k.label, value: k.value + (k.unit || '') }; }) },
        { t: 'space', h: 1 },
        { t: 'heading', text: '핵심 요약' },
        {
          t: 'table', header: true, totals: false, cols: [
            { label: 'No', type: 'text', width: 6 },
            { label: '내용', type: 'text', width: 90, wrap: true }
          ], rows: plan.summaryPoints.map(function (x, i) { return [String(i + 1), x]; })
        },
        { t: 'note', text: '원본: ' + plan.fileName + ' — 문서에 적힌 문장과 수치만 옮겼습니다.' }
      ]
    });

    sheets.push({
      name: '소제목별 정리',
      previewName: '소제목별 정리',
      blocks: [
        { t: 'title', text: '소제목별 정리' },
        { t: 'sub', text: '문서 순서대로 소제목과 첫 문장을 옮겼습니다' },
        { t: 'space', h: 1 },
        {
          t: 'table', header: true, autofilter: true, totals: false, cols: [
            { label: 'No', type: 'text', width: 6 },
            { label: '소제목', type: 'text', width: 30, wrap: true },
            { label: '첫 문장', type: 'text', width: 80, wrap: true },
            { label: '표', type: 'text', width: 8 }
          ], rows: plan.sections.map(function (b, i) {
            return [String(i + 1), b.heading, b.lead || '', b.table && b.table.rows.length ? '표 ' + b.table.rows.length + '행' : '—'];
          })
        }
      ]
    });

    if (plan.numbers.length) {
      sheets.push({
        name: '수치 정리',
        previewName: '수치 정리',
        blocks: [
          { t: 'title', text: '수치 정리' },
          { t: 'sub', text: '문서에 적힌 숫자를 지표 이름과 함께 모았습니다 · 추정값 없음' },
          { t: 'space', h: 1 },
          {
            t: 'table', header: true, autofilter: true, totals: false, cols: [
              { label: 'No', type: 'text', width: 6 },
              { label: '지표', type: 'text', width: 30, wrap: true },
              { label: '값', type: 'text', width: 16 },
              { label: '단위', type: 'text', width: 10 }
            ], rows: plan.numbers.slice(0, 60).map(function (n, i) { return [String(i + 1), n.label, n.value, n.unit]; })
          }
        ]
      });
    }

    if (plan.tables.length) {
      var blocks = [
        { t: 'title', text: '표 데이터' },
        { t: 'sub', text: '원본 문서의 표 ' + plan.tables.length + '개를 그대로 옮겼습니다' }
      ];
      plan.tables.slice(0, 6).forEach(function (tbl) {
        blocks.push({ t: 'space', h: 1 });
        blocks.push({ t: 'heading', text: tbl.name + (tbl.title ? ' — ' + C.truncate(tbl.title, 40) : '') });
        blocks.push({
          t: 'table', header: true, totals: false,
          cols: (tbl.headers || []).map(function (h) { return { label: h, type: 'text', width: Math.min(30, Math.max(10, String(h).length * 2 + 4)), wrap: true }; }),
          rows: (tbl.rows || []).slice(0, 40).map(function (r) { return (tbl.headers || []).map(function (_, i) { return r[i] === undefined ? '' : r[i]; }); })
        });
      });
      sheets.push({ name: '표 데이터', previewName: '표 데이터', blocks: blocks });
    }
    return sheets;
  }

  function docMail(plan, profile) {
    profile = profile || {};
    var subject = '[' + (profile.company || '') + '] ' + plan.title + ' 요약 공유';
    var body = [
      '안녕하세요. ' + [(profile.company || ''), (profile.department || ''), (profile.author || '')].filter(Boolean).join(' ') + '입니다.',
      '',
      '「' + plan.title + '」 파일(' + plan.fileName + ')을 읽고 핵심만 정리해 공유드립니다.',
      '',
      '■ 핵심 요약'
    ];
    (plan.summaryPoints.length ? plan.summaryPoints : [plan.lead]).slice(0, 4).forEach(function (t, i) {
      body.push((i + 1) + '. ' + C.truncate(t, 160));
    });
    if (plan.kpis.length) {
      body.push('');
      body.push('■ 핵심 수치');
      plan.kpis.forEach(function (k) { body.push('- ' + k.label + ': ' + k.value + (k.unit || '')); });
    }
    body.push('');
    body.push('■ 목차');
    plan.sections.slice(0, 8).forEach(function (b) { body.push('- ' + b.heading); });
    body.push('');
    body.push('원문 파일은 그대로 두고, 위 내용은 문서에 적힌 문장과 수치만 옮겼습니다. 더 자세히 볼 부분을 알려 주시면 그 장을 따로 정리하겠습니다.');
    body.push('');
    body.push('감사합니다.');
    body.push('');
    body.push((profile.author || '') + ' 드림');
    if (profile.signature) body.push(profile.signature);
    return { to: profile.mailTo || '', cc: profile.mailCc || '', subject: subject, body: body.join('\n') };
  }

  /* ======================================================================
     표 + 프롬프트 → 계획 (원본 유지 + 계산 열 + 집계)
     ====================================================================== */
  function isNumericCol(table, i, sample) {
    var rows = (table.rows || []).slice(0, sample || 40);
    var n = 0, tot = 0;
    rows.forEach(function (r) {
      if (s(r[i]) === '') return;
      tot += 1;
      if (C.toNumber(r[i]) !== null) n += 1;
    });
    return tot >= 2 && n >= tot * 0.8;
  }

  function colKind(table, i) {
    if (isNumericCol(table, i)) return 'number';
    var dates = 0, tot = 0;
    (table.rows || []).slice(0, 40).forEach(function (r) {
      var v = s(r[i]);
      if (!v) return;
      tot += 1;
      if (C.parseDate(v)) dates += 1;
    });
    return tot >= 2 && dates >= tot * 0.8 ? 'date' : 'text';
  }

  function headerIndex(table, words) {
    var headers = table.headers || [];
    for (var w = 0; w < words.length; w++) {
      var word = s(words[w]);
      if (word.length < 2) continue;
      var normWord = word.replace(/\s/g, '');
      for (var i = 0; i < headers.length; i++) {
        var h = s(headers[i]).replace(/\s/g, '');
        if (!h) continue;
        if (h === normWord) return i;
      }
      for (var j = 0; j < headers.length; j++) {
        var h2 = s(headers[j]).replace(/\s/g, '');
        if (h2 && (h2.indexOf(normWord) >= 0 || normWord.indexOf(h2) >= 0) && h2.length >= 2) return j;
      }
    }
    return -1;
  }

  function pickTable(tables) {
    var scored = (tables || []).map(function (t) {
      var numeric = 0;
      (t.headers || []).forEach(function (h, i) { if (isNumericCol(t, i)) numeric += 1; });
      return { table: t, score: numeric * 10 + Math.min(50, (t.rows || []).length / 10) };
    }).sort(function (a, b) { return b.score - a.score; });
    return scored.length ? scored[0].table : null;
  }

  /** 프롬프트에서 대상 열·기준값·요구 계산을 읽는다 */
  function readRequest(text, table) {
    var t = String(text || '');
    var flat = t.replace(/\s/g, '');
    var headers = table.headers || [];
    var rule = ATC.promptdoc && ATC.promptdoc.parseRule ? ATC.promptdoc.parseRule(t) : null;

    var numericCols = [];
    headers.forEach(function (h, i) { if (isNumericCol(table, i)) numericCols.push(i); });

    /* 1) 프롬프트에 적힌 열 이름 — 가장 긴 이름을 먼저 */
    var explicit = -1, explicitLen = 0;
    headers.forEach(function (h, i) {
      var name = s(h).replace(/\s/g, '');
      if (name.length < 2 || numericCols.indexOf(i) < 0) return;
      if (flat.indexOf(name) >= 0 && name.length > explicitLen) { explicit = i; explicitLen = name.length; }
    });

    /* 2) 기준값 */
    var threshold = rule ? rule.threshold : null;
    if (threshold === null || threshold === undefined) {
      var m = t.match(/(\d+(?:\.\d+)?)\s*(억|만|천)?\s*원?\s*(이상|초과|미만|이하)/);
      if (m) {
        var mult = m[2] === '억' ? 100000000 : m[2] === '만' ? 10000 : m[2] === '천' ? 1000 : 1;
        threshold = Number(m[1]) * mult;
      }
    }
    var percent = /%|퍼센트|달성률|달성율|비율/.test(t);

    /* 3) 과목 열 (총점·번호·순위 같은 요약 열 제외) */
    var subjectCols = numericCols.filter(function (i) {
      var h = s(headers[i]);
      if (/번호|no\b|id\b|코드|총점|합계|총합|평균|순위|석차|등수|rank|백분위|등급|연도|년도|주차|분기/i.test(h)) return false;
      if (/^(월|일|날짜|기간)$/.test(h)) return false;
      return true;
    });

    var totalIdx = headerIndex(table, ['총점', '합계', '총합', 'total', '합산']);
    var scoreIdx = headerIndex(table, ['점수', '성적', 'score', '평점']);

    /* 4) 대상 열 결정 */
    var target = explicit;
    if (target < 0) {
      var looksSubjectScale = subjectCols.length > 0;
      if (threshold !== null && threshold > 100 && totalIdx >= 0) target = totalIdx;
      else if (looksSubjectScale) target = subjectCols[0];
      else if (totalIdx >= 0) target = totalIdx;
      else if (scoreIdx >= 0) target = scoreIdx;
      else if (numericCols.length) target = numericCols[0];
    }

    /* 5) 라벨 — 프롬프트에 적힌 말을 우선한다 (…이면 합격 같은 문장 대응) */
    function cleanLabel(v) {
      var x = s(v).replace(/^(이면|면|은|는|이|가|을|를|의|으로|로)\s*/, '');
      if (!/(물가|증가|평가|국가|시가|단가|최저가|최고가|공급가|사이|놀이|길이|높이)$/.test(x)) {
        x = x.replace(/(으로|로|은|는|이|가|을|를|의|에서|와|과)$/, '');
      }
      return x.replace(/[^가-힣A-Za-z0-9]$/, '');
    }
    var passLabel = '합격', failLabel = '불합격';
    if (rule && rule.passLabel) {
      var pl = cleanLabel(rule.passLabel);
      if (pl && pl.length >= 1 && !/^(면|이면|경우|때|그|이|저)$/.test(pl)) passLabel = pl;
    }
    if (rule && rule.failLabel) {
      var fl = cleanLabel(rule.failLabel);
      if (fl && fl.length >= 1 && !/^(면|이면|경우|때|그|이|저)$/.test(fl)) failLabel = fl;
    }
    /* 규칙 파서가 못 읽은 문장(예: 1억 이상이면 우수)은 '이상/미만' 뒤의 말을 라벨로 */
    if (!rule) {
      var mp = t.match(/(?:이상|초과)\s*(?:이면|면|은|는|이|가)?\s*([가-힣A-Za-z]{1,8})/);
      var mf = t.match(/(?:미만|이하)\s*(?:이면|면|은|는|이|가)?\s*([가-힣A-Za-z]{1,8})/);
      if (mp) { var pl2 = cleanLabel(mp[1]); if (pl2 && pl2.length >= 1) passLabel = pl2; }
      if (mf) { var fl2 = cleanLabel(mf[1]); if (fl2 && fl2.length >= 1) failLabel = fl2; }
    }
    if (/불합격|탈락/.test(t)) failLabel = '불합격';
    if (/미달/.test(t)) failLabel = '미달';
    if (/합격/.test(t)) passLabel = '합격';
    if (/통과/.test(t)) passLabel = '통과';
    if (/불합격/.test(t)) passLabel = '합격';

    /* 등급 구간 */
    var gradeBands = rule && rule.kind === 'grades' && rule.bands && rule.bands.length ? rule.bands.slice() : null;
    if (!gradeBands && /등급|학점/.test(t)) {
      var bandRe = /(\d+(?:\.\d+)?)\s*(점|%)?\s*이상\s*(?:은|는|이|가)?\s*([A-F]|[가-힣]{1,3})/g, mm;
      var bands = [];
      while ((mm = bandRe.exec(t)) !== null) {
        var label = cleanLabel(mm[3]);
        if (!label || /^(이상|미만|면|경우)$/.test(label)) continue;
        bands.push({ min: Number(mm[1]), label: label });
      }
      if (bands.length) gradeBands = bands.sort(function (a, b) { return b.min - a.min; });
    }

    var hasTotalHeader = totalIdx >= 0;
    var wants = {
      passfail: /합격|불합격|판정|통과|미달|이상|미만|이하|초과/.test(t),
      grades: !!gradeBands || /등급|학점|등수/.test(t),
      total: /합계|총점|총합|합산|더해|더하/.test(t) && !hasTotalHeader && subjectCols.length >= 2,
      average: /평균|평균값/.test(t),
      rank: /순위|석차|등수|랭킹|rank/i.test(t),
      sort: /정렬|높은\s*순|낮은\s*순/.test(t)
    };
    if (!wants.passfail && rule) wants.passfail = true;

    return {
      target: target,
      targetName: target >= 0 ? s(headers[target]) : '값',
      numericCols: numericCols,
      subjectCols: subjectCols,
      totalIdx: totalIdx,
      threshold: threshold,
      percent: percent,
      passLabel: passLabel,
      failLabel: failLabel,
      gradeBands: gradeBands,
      wants: wants,
      rule: rule,
      raw: t
    };
  }

  function colLetter(i) {
    return ATC.xlsx && ATC.xlsx.colLetter ? ATC.xlsx.colLetter(i + 1) : String.fromCharCode(65 + i);
  }

  function dataPlan(state, promptText, requested) {
    var table = pickTable(state.tables || []);
    if (!table) return null;
    var req = readRequest(promptText, table);
    var headers = (table.headers || []).slice();
    var rows = (table.rows || []).map(function (r) { return headers.map(function (_, i) { return r[i] === undefined ? '' : r[i]; }); });
    var existing = {};
    headers.forEach(function (h) { existing[s(h)] = 1; });

    var added = [];
    var targetLetter = req.target >= 0 ? colLetter(req.target) : '';
    var nameIdx = headerIndex(table, ['이름', '성명', '학생', '직원', '담당', 'name', '대상']);

    /* 판정 열 (합격/불합격) */
    var passLetter = '';
    var gradesOnly = req.gradeBands && !/합격|불합격|판정|통과|미달/.test(req.raw);
    if (req.wants.passfail && !gradesOnly && req.target >= 0 && req.threshold !== null) {
      var label = '판정';
      var n = 2;
      while (existing[label]) { n += 1; label = '판정 ' + n; }
      existing[label] = 1;
      passLetter = colLetter(headers.length + added.length);
      added.push({
        key: 'pass', name: label, type: 'text', letter: passLetter,
        formula: function (r) {
          return 'IF(' + targetLetter + r + '="","",IF(' + targetLetter + r + '>=' + req.threshold + ',"' + req.passLabel + '","' + req.failLabel + '"))';
        },
        value: function (row) {
          var v = C.toNumber(row[req.target]);
          if (v === null) return '';
          return v >= req.threshold ? req.passLabel : req.failLabel;
        }
      });
    }

    /* 등급 열 */
    if (req.wants.grades && req.target >= 0) {
      var bands = req.gradeBands || [{ min: 90, label: 'A' }, { min: 80, label: 'B' }, { min: 70, label: 'C' }, { min: 60, label: 'D' }];
      var failLabel = 'F';
      var gLabel = '등급';
      if (existing[gLabel]) gLabel = '등급 2';
      existing[gLabel] = 1;
      added.push({
        key: 'grade', name: gLabel, type: 'text', letter: colLetter(headers.length + added.length),
        formula: function (r) {
          var inner = '"' + failLabel + '"';
          for (var i = bands.length - 1; i >= 0; i--) inner = 'IF(' + targetLetter + r + '>=' + bands[i].min + ',"' + bands[i].label + '",' + inner + ')';
          return 'IF(' + targetLetter + r + '="","",' + inner + ')';
        },
        value: function (row) {
          var v = C.toNumber(row[req.target]);
          if (v === null) return '';
          for (var i = 0; i < bands.length; i++) if (v >= bands[i].min) return bands[i].label;
          return failLabel;
        }
      });
    }

    /* 합계 열 */
    var totalLetter = '';
    var sumCols = req.subjectCols.slice();
    if (!sumCols.length && req.target >= 0) sumCols = [req.target];
    var hasTotalHeader = headerIndex(table, ['총점', '합계', '총합']) >= 0;
    if (req.wants.total && sumCols.length >= 2) {
      var tLabel = existing['합계'] ? '합계 2' : '합계';
      existing[tLabel] = 1;
      totalLetter = colLetter(headers.length + added.length);
      added.push({
        key: 'total', name: tLabel, type: 'number', letter: totalLetter,
        formula: function (r) {
          return 'SUM(' + sumCols.map(function (i) { return colLetter(i) + r; }).join(',') + ')';
        },
        value: function (row) {
          var sum = 0, has = false;
          sumCols.forEach(function (i) { var v = C.toNumber(row[i]); if (v !== null) { sum += v; has = true; } });
          return has ? Math.round(sum * 100) / 100 : '';
        }
      });
    }

    /* 평균 열 */
    var avgLetter = '';
    if (req.wants.average && sumCols.length) {
      var aLabel = existing['평균'] ? '평균 2' : '평균';
      existing[aLabel] = 1;
      avgLetter = colLetter(headers.length + added.length);
      added.push({
        key: 'average', name: aLabel, type: 'decimal', letter: colLetter(headers.length + added.length),
        formula: function (r) {
          return 'IFERROR(AVERAGE(' + sumCols.map(function (i) { return colLetter(i) + r; }).join(',') + '),"")';
        },
        value: function (row) {
          var sum = 0, n = 0;
          sumCols.forEach(function (i) { var v = C.toNumber(row[i]); if (v !== null) { sum += v; n += 1; } });
          return n ? Math.round(sum / n * 100) / 100 : '';
        }
      });
    }

    /* 순위 열 */
    if (req.wants.rank && req.target >= 0) {
      var rankOn = avgLetter || totalLetter || targetLetter;
      var rLabel = existing['순위'] ? '순위 2' : '순위';
      existing[rLabel] = 1;
      added.push({
        key: 'rank', name: rLabel, type: 'number', letter: colLetter(headers.length + added.length),
        formula: function (r) {
          return 'IFERROR(RANK.EQ(' + rankOn + r + ',' + rankOn + '$5:' + rankOn + '$' + (5 + rows.length - 1) + ',0),"")';
        },
        value: function (row) {
          var myVal = C.toNumber(totalLetter ? row[req.target] : row[req.target]);
          void myVal;
          return null; /* 아래에서 전체를 보고 계산한다 */
        }
      });
    }

    var planTable = {
      name: s(table.name) || '업로드 표',
      headers: headers,
      rows: rows,
      added: added,
      target: req.target,
      targetName: req.targetName,
      threshold: req.threshold,
      passLabel: req.passLabel,
      failLabel: req.failLabel,
      passLetter: passLetter,
      rankLetter: added.filter(function (a) { return a.key === 'rank'; })[0],
      totalLetter: totalLetter,
      nameIdx: nameIdx,
      req: req
    };

    /* 순위 값은 전체 값 기준으로 계산 */
    var rankCol = added.filter(function (a) { return a.key === 'rank'; })[0];
    if (rankCol) {
      var rankOnKey = avgLetter ? 'avg' : (totalLetter ? 'total' : 'target');
      var values = rows.map(function (row) {
        if (rankOnKey === 'avg' || rankOnKey === 'total') {
          var tot = 0, has = false;
          sumCols.forEach(function (i) { var v = C.toNumber(row[i]); if (v !== null) { tot += v; has = true; } });
          if (!has) return null;
          return rankOnKey === 'avg' ? Math.round(tot / sumCols.filter(function (i) { return C.toNumber(row[i]) !== null; }).length * 100) / 100 : tot;
        }
        return C.toNumber(row[req.target]);
      });
      var sorted = values.filter(function (v) { return v !== null; }).slice().sort(function (a, b) { return b - a; });
      rankCol.value = function (row) {
        var idx = rows.indexOf(row);
        var v = values[idx];
        if (v === null || v === undefined) return '';
        var rank = 1;
        for (var i = 0; i < sorted.length; i++) if (sorted[i] > v) rank += 1;
        return rank;
      };
    }

    var titleBits = [];
    if (req.wants.passfail) titleBits.push(req.passLabel + '·' + req.failLabel + ' 판정');
    if (req.wants.grades) titleBits.push('등급');
    if (req.wants.rank) titleBits.push('순위');
    if (req.wants.total) titleBits.push('합계');
    if (req.wants.average) titleBits.push('평균');
    var title = (s(table.name).replace(/\.[^.]+$/, '').split('·').pop().trim() || '업무 표') +
      (titleBits.length ? ' ' + titleBits.join('·') : ' 정리');

    return {
      mode: 'data',
      kind: 'table',
      fileName: s(table.name),
      sourceLabel: s(table.name),
      title: title,
      subtitle: planTable.name + ' · ' + C.fmtNum(rows.length) + '행 × ' + C.fmtNum(headers.length) + '열',
      table: planTable,
      allTables: state.tables || [],
      requested: requested,
      raw: promptText
    };
  }

  /* ======================================================================
     데이터 계획 → Excel / Word / PPT / 메일
     ====================================================================== */
  function totalRows(plan, startRow) {
    var base = startRow || 2;
    return plan.table.rows.map(function (row, i) {
      var out = row.slice();
      plan.table.added.forEach(function (a) { out.push(a.value ? a.value(row) : ''); });
      return { row: row, out: out, r: base + i };
    });
  }

  function passCounts(plan) {
    var t = plan.table;
    var res = { n: 0, pass: 0, fail: 0, passLabel: t.passLabel, failLabel: t.failLabel };
    if (!t.passLetter) return res;
    t.rows.forEach(function (row) {
      var v = C.toNumber(row[t.target]);
      if (v === null) return;
      res.n += 1;
      if (v >= t.threshold) res.pass += 1; else res.fail += 1;
    });
    return res;
  }

  function statOf(plan, idx) {
    var vals = [];
    plan.table.rows.forEach(function (r) { var v = C.toNumber(r[idx]); if (v !== null) vals.push(v); });
    vals.sort(function (a, b) { return a - b; });
    var sum = vals.reduce(function (a, b) { return a + b; }, 0);
    return {
      n: vals.length, sum: sum, avg: vals.length ? sum / vals.length : null,
      min: vals.length ? vals[0] : null, max: vals.length ? vals[vals.length - 1] : null
    };
  }

  function dataExcel(plan) {
    var t = plan.table;
    var sheets = [];
    var L = colLetter;
    var dataRows = totalRows(plan, 5);

    /* 1) 원본 유지 + 계산 열 */
    var cols = t.headers.map(function (h, i) {
      var kind = colKind({ headers: t.headers, rows: t.rows }, i);
      return {
        label: h,
        type: kind === 'number' ? 'number' : (kind === 'date' ? 'date' : 'text'),
        width: Math.min(28, Math.max(9, countKorean(h) * 2 + Math.max(8, String(h).length + 4))),
        wrap: kind === 'text' && countKorean(h) > 6
      };
    });
    t.added.forEach(function (a) {
      cols.push({ label: a.name, type: a.type, width: a.type === 'text' ? 14 : 12 });
    });
    var tableRows = dataRows.map(function (d) {
      var out = d.out.map(function (v, i) {
        if (i < t.headers.length) return v;
        var a = t.added[i - t.headers.length];
        return { f: a.formula(d.r), v: d.out[i], s: a.type === 'text' ? ATC.xlsx.XF.text : (a.type === 'decimal' ? ATC.xlsx.XF.decimal : ATC.xlsx.XF.number) };
      });
      return out;
    });

    var dataSheetName = (s(t.name).split('·').pop().trim().replace(/[\\\/\?\*\[\]:]/g, ' ') || '데이터').slice(0, 26);
    var firstRow = 5;    /* 제목·부제·공백 후 헤더 4행, 데이터 5행부터 */
    var lastRow = firstRow + tableRows.length - 1;

    var addedNotes = t.added.map(function (a) {
      return a.name + ' = ' + a.formula(firstRow);
    });

    var sheetData = {
      name: dataSheetName + ' 판정',
      previewName: dataSheetName + ' 판정',
      freeze: 4,
      conditionalFormats: t.passLetter ? [{
        sqref: t.passLetter + firstRow + ':' + t.passLetter + lastRow,
        rules: [
          { type: 'cellIs', operator: 'equal', formulas: ['"' + t.passLabel + '"'], dxfId: 0 },
          { type: 'cellIs', operator: 'equal', formulas: ['"' + t.failLabel + '"'], dxfId: 1 }
        ]
      }] : [],
      blocks: [
        { t: 'title', text: plan.title },
        { t: 'sub', text: '원본 ' + C.fmtNum(t.rows.length) + '행 × ' + t.headers.length + '열을 그대로 두고, 요청하신 ' + (t.added.length ? t.added.map(function (a) { return '「' + a.name + '」'; }).join('·') + ' 열을 더했습니다' : '내용을 정리했습니다') },
        { t: 'space', h: 1 },
        { t: 'table', header: true, autofilter: true, totals: false, cols: cols, rows: tableRows },
        { t: 'note', text: addedNotes.length ? '계산 열은 수식입니다 · ' + addedNotes.join(' · ') : '원본 값을 그대로 옮겼습니다.' }
      ]
    };
    sheets.push(sheetData);

    /* 2) 집계 — 전부 실제 수식 */
    var stat = t.target >= 0 ? statOf(plan, t.target) : null;
    var counts = passCounts(plan);
    var dataRef = "'" + dataSheetName + ' 판정' + "'!";
    var targetRef = dataRef + (t.target >= 0 ? L(t.target) : 'A') + firstRow + ':' + (t.target >= 0 ? L(t.target) : 'A') + lastRow;
    var passRef = t.passLetter ? dataRef + t.passLetter + firstRow + ':' + t.passLetter + lastRow : targetRef;

    function blockHeight(b) {
      if (!b) return 0;
      if (b.t === 'space') return b.h || 1;
      if (b.t === 'kpi') return 2;
      if (b.t === 'table') return (b.header === false ? 0 : 1) + (b.rows || []).length + (b.totals ? 1 : 0);
      return 1;
    }
    function rowsBefore(list, idx) {
      var r = 0;
      for (var i = 0; i < idx; i++) r += blockHeight(list[i]);
      return r;
    }

    var sumBlocks = [
      { t: 'title', text: plan.title + ' — 집계' },
      { t: 'sub', text: '수식으로 자동 계산됩니다 · 기준: ' + (t.targetName || '—') + (t.threshold !== null ? ' ' + t.threshold + ' 이상 ' + t.passLabel : '') },
      { t: 'space', h: 1 },
      { t: 'kpi', items: t.passLetter ? [
        { label: '원본 행', value: C.fmtNum(t.rows.length) + '행' },
        { label: (t.targetName || '대상') + ' 평균', value: stat && stat.avg !== null ? String(Math.round(stat.avg * 10) / 10) : '—' },
        { label: t.passLabel, value: C.fmtNum(counts.pass) + '명' },
        { label: '판정 비율', value: counts.n ? C.fmtPct(counts.pass / counts.n, 1) : '—' }
      ] : [
        { label: '원본 행', value: C.fmtNum(t.rows.length) + '행' },
        { label: (t.targetName || '대상') + ' 평균', value: stat && stat.avg !== null ? String(Math.round(stat.avg * 10) / 10) : '—' },
        { label: (t.targetName || '대상') + ' 최고', value: stat && stat.max !== null ? String(stat.max) : '—' },
        { label: '추가한 열', value: t.added.length ? t.added.map(function (a) { return a.name; }).join('·') : '없음' }
      ] },
      { t: 'space', h: 1 }
    ];

    var distFirst = 0, distLast = 0, statFirst = 0;
    if (t.passLetter) {
      sumBlocks.push({ t: 'heading', text: '판정 집계' });
      var judgeIdx = sumBlocks.length;
      var judgeRows = [
        [{ v: '판정 대상', s: ATC.xlsx.XF.text }, { f: 'COUNTA(' + passRef + ')', v: counts.n }],
        [{ v: t.passLabel, s: ATC.xlsx.XF.text }, { f: 'COUNTIF(' + passRef + ',"' + t.passLabel + '")', v: counts.pass }],
        [{ v: t.failLabel, s: ATC.xlsx.XF.text }, { f: 'COUNTIF(' + passRef + ',"' + t.failLabel + '")', v: counts.fail }]
      ];
      sumBlocks.push({
        t: 'table', header: true, totals: false, cols: [
          { label: '구분', type: 'text', width: 20 },
          { label: '인원', type: 'number', width: 12 }
        ], rows: judgeRows
      });
      var judgeFirst = rowsBefore(sumBlocks, judgeIdx) + 2;
      judgeRows.push([
        { v: t.passLabel + '률', s: ATC.xlsx.XF.text },
        { f: 'IFERROR(B' + (judgeFirst + 1) + '/B' + judgeFirst + ',"")', v: counts.n ? counts.pass / counts.n : undefined, s: ATC.xlsx.XF.pct }
      ]);
      sumBlocks.push({ t: 'space', h: 1 });
      sumBlocks.push({ t: 'heading', text: '판정 분포 (차트 원본)' });
      var distIdx = sumBlocks.length;
      sumBlocks.push({
        t: 'table', header: true, totals: false, cols: [
          { label: '판정', type: 'text', width: 16 },
          { label: '인원', type: 'number', width: 12 }
        ], rows: [
          [t.passLabel, { f: 'COUNTIF(' + passRef + ',"' + t.passLabel + '")', v: counts.pass }],
          [t.failLabel, { f: 'COUNTIF(' + passRef + ',"' + t.failLabel + '")', v: counts.fail }]
        ]
      });
      distFirst = rowsBefore(sumBlocks, distIdx) + 2;
      distLast = distFirst + 1;
    }

    sumBlocks.push({ t: 'space', h: 1 });
    sumBlocks.push({ t: 'heading', text: (t.targetName || '대상') + ' 통계' });
    var statIdx = sumBlocks.length;
    sumBlocks.push({
      t: 'table', header: true, totals: false, cols: [
        { label: '통계', type: 'text', width: 20 },
        { label: '값', type: 'decimal', width: 14 }
      ], rows: [
        [{ v: '평균', s: ATC.xlsx.XF.text }, { f: 'IFERROR(AVERAGE(' + targetRef + '),"")', v: stat && stat.avg !== null ? Math.round(stat.avg * 100) / 100 : undefined }],
        [{ v: '최고', s: ATC.xlsx.XF.text }, { f: 'MAX(' + targetRef + ')', v: stat ? stat.max : undefined }],
        [{ v: '최저', s: ATC.xlsx.XF.text }, { f: 'MIN(' + targetRef + ')', v: stat ? stat.min : undefined }],
        [{ v: '합계', s: ATC.xlsx.XF.text }, { f: 'SUM(' + targetRef + ')', v: stat ? Math.round(stat.sum * 100) / 100 : undefined }],
        [{ v: '판정 기준', s: ATC.xlsx.XF.text }, { v: t.threshold === null ? '—' : t.threshold + ' 이상', s: ATC.xlsx.XF.text }]
      ]
    });
    statFirst = rowsBefore(sumBlocks, statIdx) + 2;
    sumBlocks.push({ t: 'note', text: '통계·집계는 모두 수식입니다. 원본 시트의 값을 고치면 다시 계산됩니다.' });

    /* 순위·평균을 요청했으면 이름별 차트 원본을 함께 만든다 */
    var nameChart = null;
    if (!t.passLetter && t.nameIdx >= 0 && (t.req.wants.rank || t.req.wants.average)) {
      sumBlocks.push({ t: 'space', h: 1 });
      sumBlocks.push({ t: 'heading', text: '이름별 ' + (t.req.wants.average ? '평균' : t.targetName) + ' (차트 원본)' });
      var nameIdx2 = sumBlocks.length;
      var rowsForChart = plan.table.rows.slice(0, 12).map(function (row) {
        var name = s(row[t.nameIdx]) || '—';
        var val = null;
        if (t.req.wants.average && sumCols2().length) {
          var sum = 0, n2 = 0;
          sumCols2().forEach(function (i) { var v = C.toNumber(row[i]); if (v !== null) { sum += v; n2 += 1; } });
          val = n2 ? Math.round(sum / n2 * 10) / 10 : null;
        } else {
          val = C.toNumber(row[t.target]);
        }
        return [name, val === null ? '' : val];
      });
      sumBlocks.push({
        t: 'table', header: true, totals: false, cols: [
          { label: '이름', type: 'text', width: 18 },
          { label: t.req.wants.average ? '평균' : t.targetName, type: 'decimal', width: 12 }
        ], rows: rowsForChart
      });
      var nameFirst = rowsBefore(sumBlocks, nameIdx2) + 2;
      nameChart = {
        sheetIndex: 1, sourceSheet: '집계', type: 'col',
        title: '이름별 ' + (t.req.wants.average ? '평균' : t.targetName),
        catCol: 'A', cats: rowsForChart.map(function (r) { return String(r[0]); }),
        series: [{ name: t.req.wants.average ? '평균' : t.targetName, col: 'B', values: rowsForChart.map(function (r) { return typeof r[1] === 'number' ? r[1] : 0; }) }],
        firstRow: nameFirst, lastRow: nameFirst + rowsForChart.length - 1,
        anchor: { from: { col: 0, row: 22 }, to: { col: 8, row: 41 } },
        dataLabels: true
      };
    }

    function sumCols2() {
      return (t.req.subjectCols || []).filter(function (i) { return i >= 0; });
    }

    var sumSheetName = '집계';
    var sumSheet = { name: sumSheetName, previewName: sumSheetName, blocks: sumBlocks };
    sheets.push(sumSheet);

    /* 3) 요청과 기준 */
    sheets.push({
      name: '요청과 기준',
      previewName: '요청과 기준',
      blocks: [
        { t: 'title', text: '요청과 기준' },
        { t: 'sub', text: '어떤 열에 어떤 수식을 넣었는지 그대로 적었습니다' },
        { t: 'space', h: 1 },
        { t: 'table', header: true, totals: false, cols: [
          { label: '항목', type: 'text', width: 18 },
          { label: '내용', type: 'text', width: 80, wrap: true }
        ], rows: [
          ['요청', plan.raw],
          ['원본 파일', plan.fileName],
          ['대상 열', t.targetName + ' (' + (t.target >= 0 ? L(t.target) : '—') + '열)'],
          ['기준', t.threshold === null ? '—' : '이상 ' + t.threshold + ' → ' + t.passLabel + ' / 미만 → ' + t.failLabel],
          ['추가한 열', t.added.length ? t.added.map(function (a) { return a.name; }).join(' · ') : '없음'],
          ['판정 수식', t.passLetter ? '=' + t.added[0].formula(firstRow) : '—'],
          ['집계', '판정 대상 COUNTA · ' + t.passLabel + ' COUNTIF · ' + t.failLabel + ' COUNTIF · 평균 AVERAGE · 최고 MAX · 최저 MIN'],
          ['원본 유지', t.rows.length + '행 × ' + t.headers.length + '열을 한 칸도 바꾸지 않고 그대로 옮겼습니다']
        ] }
      ]
    });

    /* 4) 함께 올린 다른 시트 (원본 그대로) */
    var others = (plan.allTables || []).filter(function (x) { return x !== pickTable(plan.allTables); });
    others.slice(0, 4).forEach(function (tbl, i) {
      sheets.push({
        name: ('원본 ' + (i + 2) + ' ' + (s(tbl.sheet) || s(tbl.name).split('·').pop())).slice(0, 28),
        previewName: '원본 ' + (i + 2),
        blocks: [
          { t: 'title', text: s(tbl.name) },
          { t: 'sub', text: '함께 올린 표를 그대로 옮겼습니다 · ' + C.fmtNum((tbl.rows || []).length) + '행' },
          { t: 'space', h: 1 },
          { t: 'table', header: true, totals: false, cols: (tbl.headers || []).map(function (h) {
            return { label: h, type: 'text', width: Math.min(26, Math.max(10, String(h).length * 2 + 4)) };
          }), rows: (tbl.rows || []).slice(0, 300).map(function (r) {
            return (tbl.headers || []).map(function (_, k) { return r[k] === undefined ? '' : r[k]; });
          }) }
        ]
      });
    });

    var charts = [];
    if (counts.n) {
      charts.push({
        sheetIndex: 1, sourceSheet: sumSheetName, type: 'pie',
        title: t.passLabel + ' / ' + t.failLabel + ' 분포',
        catCol: 'A', cats: [t.passLabel, t.failLabel],
        series: [{ name: '인원', col: 'B', values: [counts.pass, counts.fail] }],
        firstRow: distFirst, lastRow: distLast,
        anchor: { from: { col: 0, row: 24 }, to: { col: 7, row: 43 } },
        dataLabels: true
      });
      charts.push({
        sheetIndex: 1, sourceSheet: sumSheetName, type: 'col',
        title: t.targetName + ' 평균·최고·최저',
        catCol: 'A', cats: ['평균', '최고', '최저'],
        series: [{ name: t.targetName, col: 'B', values: [stat && stat.avg !== null ? Math.round(stat.avg * 10) / 10 : 0, stat ? stat.max : 0, stat ? stat.min : 0] }],
        firstRow: statFirst, lastRow: statFirst + 2,
        anchor: { from: { col: 8, row: 24 }, to: { col: 15, row: 43 } },
        dataLabels: true
      });
    } else if (nameChart) {
      charts.push(nameChart);
    }

    return { sheets: sheets, charts: charts, pictures: [] };
  }

  function dataWordModel(plan) {
    var t = plan.table;
    var counts = passCounts(plan);
    var stat = t.target >= 0 ? statOf(plan, t.target) : null;
    var preview = totalRows(plan).slice(0, 12);
    var allCols = t.headers.concat(t.added.map(function (a) { return a.name; }));
    var wordIdx = showColsOf(t, 8);
    var cols = wordIdx.map(function (i) { return allCols[i]; });
    return {
      title: plan.title,
      subtitle: plan.fileName + ' · ' + C.fmtKoreanDate(new Date()) + ' · 업무 처리 결과',
      typeLabel: '업무 처리',
      company: '',
      date: C.fmtKoreanDate(new Date()),
      lead: '원본 ' + C.fmtNum(t.rows.length) + '행을 그대로 두고 ' +
        (t.added.length ? t.added.map(function (a) { return '「' + a.name + '」'; }).join('·') + ' 열을 수식으로 더했습니다.' : '요청하신 정리를 반영했습니다.') +
        (t.passLetter ? ' ' + t.passLabel + ' ' + counts.pass + '명 · ' + t.failLabel + ' ' + counts.fail + '명입니다.' : ''),
      kpis: [
        { label: '원본 행', value: C.fmtNum(t.rows.length), unit: '행', note: '열 ' + t.headers.length + '개' },
        { label: '대상', value: t.targetName, unit: '', note: t.threshold === null ? '' : t.threshold + ' 이상' },
        { label: t.passLabel, value: C.fmtNum(counts.pass), unit: '명', note: counts.n ? C.fmtPct(counts.pass / counts.n, 1) : '' },
        { label: t.failLabel, value: C.fmtNum(counts.fail), unit: '명', note: counts.n ? C.fmtPct(counts.fail / counts.n, 1) : '' }
      ],
      meta: { author: '', department: '', docNo: 'ATC-' + C.fmtDate(new Date()).replace(/-/g, '') + '-01', distribute: '내부', version: 'v1.0' },
      sections: [
        {
          heading: '요청과 처리 방식',
          table: {
            cols: ['항목', '내용'],
            rows: [
              ['요청', C.truncate(plan.raw, 160)],
              ['원본', plan.fileName + ' · ' + C.fmtNum(t.rows.length) + '행 × ' + t.headers.length + '열'],
              ['대상 열', t.targetName],
              ['기준', t.threshold === null ? '—' : '이상 ' + t.threshold + ' → ' + t.passLabel + ' / 미만 → ' + t.failLabel],
              ['추가한 열', t.added.length ? t.added.map(function (a) { return a.name; }).join(' · ') : '없음'],
              ['원본 유지', '모든 행·열을 그대로 두었습니다 (값 수정 없음)']
            ],
            weights: [1.3, 6], aligns: ['l', 'l'], size: 9
          }
        },
        {
          heading: '판정 결과 (앞 12행)',
          lead: '아래 표는 원본 열에 계산 열을 더한 결과입니다. 전체 ' + C.fmtNum(t.rows.length) + '행은 Excel 파일에 있습니다.',
          table: {
            cols: cols,
            rows: preview.map(function (d) { return wordIdx.map(function (i) { return d.out[i]; }); }),
            weights: cols.map(function () { return 1.4; }),
            aligns: cols.map(function () { return 'r'; }),
            size: 8
          }
        },
        {
          heading: '집계',
          table: {
            cols: ['구분', '인원', '비율'],
            rows: [
              ['판정 대상', C.fmtNum(counts.n), '100.0%'],
              [t.passLabel, C.fmtNum(counts.pass), counts.n ? C.fmtPct(counts.pass / counts.n, 1) : '—'],
              [t.failLabel, C.fmtNum(counts.fail), counts.n ? C.fmtPct(counts.fail / counts.n, 1) : '—']
            ],
            weights: [2, 1.2, 1.2], aligns: ['l', 'r', 'r'], size: 9
          },
          note: stat ? (t.targetName + ' 평균 ' + (stat.avg === null ? '—' : Math.round(stat.avg * 10) / 10) + ' · 최고 ' + stat.max + ' · 최저 ' + stat.min) : ''
        }
      ],
      actions: [],
      sources: [
        '원본: ' + plan.fileName + ' (' + t.rows.length + '행 × ' + t.headers.length + '열, 값 수정 없음)',
        '계산 열: ' + (t.added.length ? t.added.map(function (a) { return a.name + ' =IF/SUM/AVERAGE/RANK.EQ'; }).join(' · ') : '없음'),
        '집계: COUNTA · COUNTIF · AVERAGE · MAX · MIN'
      ],
      footer: '원본 파일의 값을 그대로 두고 계산 열만 더했습니다. 외부 발송 전 원본과 대조해 주세요.'
    };
  }

  /** 표를 문서에 옮길 때 보여 줄 열 — 이름·대상·총점·추가한 열은 반드시 포함 */
  function showColsOf(t, max) {
    max = max || 7;
    var total = t.headers.length + t.added.length;
    var must = [];
    if (t.nameIdx >= 0) must.push(t.nameIdx);
    if (t.target >= 0) must.push(t.target);
    if (t.req && t.req.totalIdx >= 0) must.push(t.req.totalIdx);
    for (var a = 0; a < t.added.length; a++) must.push(t.headers.length + a);
    var out = [];
    must.forEach(function (i) { if (i >= 0 && i < total && out.indexOf(i) < 0) out.push(i); });
    for (var i = 0; i < total && out.length < max; i++) if (out.indexOf(i) < 0) out.push(i);
    out = out.slice(0, max).sort(function (a, b) { return a - b; });
    return out;
  }

  function dataPptModel(plan) {
    var t = plan.table;
    var counts = passCounts(plan);
    var stat = t.target >= 0 ? statOf(plan, t.target) : null;
    var preview = totalRows(plan).slice(0, 8);
    var cols = t.headers.concat(t.added.map(function (a) { return a.name; }));
    var showIdx = showColsOf(t, 7);
    var showCols = showIdx.map(function (i) { return cols[i]; });
    var sections = [];
    sections.push({
      heading: '데이터 개요',
      takeaway: t.rows.length + '행 × ' + t.headers.length + '열 — 원본 그대로',
      lead: '올려 주신 표의 열 이름을 그대로 썼습니다.',
      table: {
        cols: ['열 이름', '형식', '값'],
        rows: t.headers.slice(0, 7).map(function (h, i) {
          var kind = colKind({ headers: t.headers, rows: t.rows }, i);
          var st = kind === 'number' ? statOf(plan, i) : null;
          return [h, kind === 'number' ? '숫자' : (kind === 'date' ? '날짜' : '글자'), st ? '합계 ' + C.fmtNum(Math.round(st.sum)) : '—'];
        }),
        weights: [3, 1.4, 2.6], aligns: ['l', 'l', 'r']
      }
    });
    if (t.added.length) {
      sections.push({
        heading: t.added.map(function (a) { return a.name; }).join(' · ') + ' 계산 결과',
        takeaway: t.passLetter ? t.passLabel + ' ' + counts.pass + '명 · ' + t.failLabel + ' ' + counts.fail + '명' : '원본에 계산 열을 더했습니다',
        lead: '계산은 엑셀 수식으로 넣었습니다. 점수를 고치면 자동으로 다시 계산됩니다.',
        table: {
          cols: showCols,
          rows: preview.map(function (d) { return showIdx.map(function (i) { return d.out[i]; }); }),
          weights: showCols.map(function () { return 1.4; }),
          aligns: showCols.map(function (h, i) { return i >= 2 ? 'r' : 'l'; })
        },
        foot: t.threshold === null ? '' : '기준: ' + t.targetName + ' ' + t.threshold + ' 이상 ' + t.passLabel
      });
    }
    sections.push({
      heading: '집계',
      takeaway: counts.n ? t.passLabel + '률 ' + C.fmtPct(counts.pass / counts.n, 1) : '집계',
      bullets: [
        '판정 대상 ' + counts.n + '명 중 ' + t.passLabel + ' ' + counts.pass + '명, ' + t.failLabel + ' ' + counts.fail + '명',
        t.targetName + ' 평균 ' + (stat && stat.avg !== null ? Math.round(stat.avg * 10) / 10 : '—') + ' · 최고 ' + (stat ? stat.max : '—') + ' · 최저 ' + (stat ? stat.min : '—'),
        '원본 ' + t.rows.length + '행의 값은 하나도 바꾸지 않았습니다'
      ]
    });
    return {
      title: plan.title,
      subtitle: plan.fileName + ' · ' + C.fmtKoreanDate(new Date()),
      lead: '원본 표에 요청하신 계산을 더해 정리했습니다.',
      typeLabel: '업무 처리',
      summaryTitle: '요약',
      summaryKicker: 'WORK RESULT',
      summaryPointsLabel: '요청과 처리 결과',
      kpis: [
        { label: '원본 행', value: C.fmtNum(t.rows.length), unit: '행', note: '열 ' + t.headers.length + '개' },
        { label: '대상', value: C.truncate(t.targetName, 10), unit: '', note: t.threshold === null ? '' : t.threshold + ' 이상' },
        { label: t.passLabel, value: C.fmtNum(counts.pass), unit: '명', note: counts.n ? C.fmtPct(counts.pass / counts.n, 1) : '' },
        { label: t.failLabel, value: C.fmtNum(counts.fail), unit: '명', note: '' }
      ],
      summaryPoints: [
        '요청: ' + C.truncate(plan.raw, 60),
        '처리: 원본 열 유지 + ' + (t.added.length ? t.added.map(function (a) { return a.name; }).join('·') + ' 열 추가' : '정리'),
        '결과: ' + (counts.n ? t.passLabel + ' ' + counts.pass + '명 / ' + t.failLabel + ' ' + counts.fail + '명' : '원본 그대로')
      ],
      sections: sections,
      actions: [],
      meta: { author: '' },
      date: C.fmtKoreanDate(new Date()),
      sourceLabel: plan.fileName,
      closing: {
        kicker: 'RESULT',
        title: counts.n ? t.passLabel + ' ' + counts.pass + '명 · ' + t.failLabel + ' ' + counts.fail + '명' : '원본 ' + t.rows.length + '행 유지',
        lead: '원본 ' + plan.fileName + ' 의 값은 그대로 두고 ' + (t.added.length ? t.added.map(function (a) { return a.name; }).join('·') + ' 열만 더했습니다.' : '정리했습니다.')
      },
      footer: C.truncate(plan.title, 30)
    };
  }

  function dataMail(plan, profile) {
    profile = profile || {};
    var t = plan.table;
    var counts = passCounts(plan);
    var subject = '[' + (profile.company || '') + '] ' + plan.title + ' 결과';
    var body = [
      '안녕하세요. ' + [(profile.company || ''), (profile.department || ''), (profile.author || '')].filter(Boolean).join(' ') + '입니다.',
      '',
      '「' + plan.fileName + '」 파일로 요청하신 처리를 마쳤습니다.',
      '',
      '■ 처리 내용',
      '- 원본: ' + t.rows.length + '행 × ' + t.headers.length + '열 (값 수정 없이 그대로 유지)',
      '- 대상 열: ' + t.targetName + (t.threshold === null ? '' : ' · 기준 ' + t.threshold + ' 이상 ' + t.passLabel),
      '- 추가한 열: ' + (t.added.length ? t.added.map(function (a) { return a.name; }).join(', ') : '없음'),
      ''
    ];
    if (counts.n) {
      body.push('■ 결과');
      body.push('- ' + t.passLabel + ': ' + counts.pass + '명 (' + C.fmtPct(counts.pass / counts.n, 1) + ')');
      body.push('- ' + t.failLabel + ': ' + counts.fail + '명 (' + C.fmtPct(counts.fail / counts.n, 1) + ')');
      body.push('');
    }
    body.push('계산 열과 집계는 엑셀 수식으로 들어가 있어, 점수를 고치면 결과가 자동으로 바뀝니다.');
    body.push('첨부한 엑셀 파일에서 확인해 주세요.');
    body.push('');
    body.push('감사합니다.');
    body.push('');
    body.push((profile.author || '') + ' 드림');
    if (profile.signature) body.push(profile.signature);
    return { to: profile.mailTo || '', cc: profile.mailCc || '', subject: subject, body: body.join('\n') };
  }

  /* ======================================================================
     공개 API
     ====================================================================== */
  function plan(state, promptText) {
    var requested = state.prompt && state.prompt.docs ? state.prompt.docs.slice() : [];
    var text = s(promptText || (state.prompt && state.prompt.raw) || '');
    var hasDocs = (state.docs || []).length > 0;
    var hasTables = (state.tables || []).length > 0;
    if (!hasDocs && !hasTables) return null;

    var wanted = refineDocs(requested, hasDocs ? 'doc' : 'data', text);

    if (hasDocs) {
      var dp = docPlan(state, text, wanted);
      if (dp) {
        dp.requested = wanted;
        return dp;
      }
    }
    if (hasTables) {
      var tp = dataPlan(state, text, wanted);
      if (tp) {
        tp.requested = wanted;
        return tp;
      }
    }
    return null;
  }

  /** 요청한 문서 형식 — '보고서' 같은 명사 때문에 워드가 끼어들지 않게 */
  function refineDocs(docs, mode, text) {
    var t = String(text || '').toLowerCase();
    var out = [];
    if (/ppt|피피티|파워포인트|프레젠테이션|발표|슬라이드/.test(t)) out.push('pptx');
    if (/워드|word|공문|보고서로|문서로/.test(t)) out.push('docx');
    if (/엑셀|excel|스프레드시트|표로|시트/.test(t)) out.push('xlsx');
    if (/메일|이메일|안내문/.test(t)) out.push('mail');
    if (!out.length) {
      if (mode === 'doc') out = ['pptx'];
      else out = ['xlsx'];
    }
    /* 데이터 파일인데 PPT·워드만 요청하면 그대로 만든다 (표 요약 발표자료) */
    if (mode === 'data' && out.indexOf('xlsx') < 0 && (out.indexOf('pptx') >= 0 || out.indexOf('docx') >= 0)) {
      /* 표를 문서로 요약 — 엑셀 원본도 함께 주는 편이 낫지만 요청대로 만든다 */
    }
    return out;
  }

  function models(state) {
    var p = state.filePlan;
    if (!p) return null;
    if (p.mode === 'doc') {
      return {
        doc: docWordModel(p),
        ppt: docPptModel(p),
        excel: docExcelSheets(p),
        charts: [],
        mail: state.promptMail || docMail(p, state.profile)
      };
    }
    var xl = dataExcel(p);
    return {
      doc: dataWordModel(p),
      ppt: dataPptModel(p),
      excel: xl.sheets,
      charts: xl.charts,
      mail: state.promptMail || dataMail(p, state.profile)
    };
  }

  ATC.fileReport = {
    plan: plan,
    models: models,
    docPptModel: docPptModel,
    docWordModel: docWordModel,
    docExcelSheets: docExcelSheets,
    docMail: docMail,
    dataExcel: dataExcel,
    dataWordModel: dataWordModel,
    dataPptModel: dataPptModel,
    dataMail: dataMail,
    readRequest: readRequest,
    keyNumbers: keyNumbers,
    pickKpis: pickKpis,
    refineDocs: refineDocs,
    passCounts: passCounts
  };
})(window);
