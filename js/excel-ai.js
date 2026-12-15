/* ==========================================================================
   AI TEAM COMMAND · excel-ai.js
   프롬프트 한 줄 → 엑셀 피벗 · 차트 · 대시보드 설계
   · "부서별 매출 합계와 건수를 피벗 테이블이랑 차트로 만들어줘"
     같은 문장에서 행 기준(부서) · 열 기준(월) · 값(매출 합계, 건수)을 읽는다.
   · 어려운 함수는 사용자가 쓰지 않는다 — SUMIFS · RANK.EQ · INDEX/MATCH ·
     IFERROR · MEDIAN · STDEV.S 를 파일 안에 미리 넣고, '수식 안내' 시트에
     한글 설명을 붙인다.
   · 숫자는 지어내지 않는다. 첨부 데이터가 없으면 '예시 값'이라고 표에 밝히고
     실제 값을 붙여 넣으면 피벗·차트·KPI 가 함께 바뀌도록 만든다.
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var XF = ATC.xlsx.XF;
  var P = ATC.pivot;

  /* ------------------------------------------------------------ 낱말 사전 */
  var DIMS = [
    { key: '부서', syn: ['부서', '팀별', '팀', '조직', '사업부', '본부'], members: ['영업1팀', '영업2팀', '마케팅', '고객지원'] },
    { key: '지점', syn: ['지점', '매장', '점포', '지사', '영업소', '점별'], members: ['강남점', '잠실점', '부천점', '인천점'] },
    { key: '월', syn: ['월별', '월', '달', '월간', 'month'], members: null },
    { key: '분기', syn: ['분기', '쿼터'], members: ['1분기', '2분기', '3분기', '4분기'] },
    { key: '담당', syn: ['담당자', '담당', '영업사원', '직원', '사원', '인별'], members: ['김민수', '이서연', '박지훈', '최유진'] },
    { key: '제품', syn: ['제품', '상품', '품목', '모델'], members: ['A형', 'B형', 'C형'] },
    { key: '채널', syn: ['채널', '경로', '매체'], members: ['온라인', '오프라인', '제휴'] },
    { key: '지역', syn: ['지역', '권역'], members: ['수도권', '충청', '영남'] }
  ];

  var MEASURES = [
    { key: '매출', syn: ['매출액', '매출', '판매액', '금액', '수익'], money: true, fn: 'sum' },
    { key: '건수', syn: ['건수', '계약건수', '주문건수', '판매건수', '건'], money: false, fn: 'count' },
    { key: '수량', syn: ['수량', '개수', '판매수량'], money: false, fn: 'sum' },
    { key: '비용', syn: ['비용', '지출', '광고비', '원가'], money: true, fn: 'sum' },
    { key: '이익', syn: ['이익', '영업이익', '순이익'], money: true, fn: 'sum' }
  ];

  var FN_WORDS = [
    { fn: 'average', syn: ['평균'] },
    { fn: 'max', syn: ['최대', '최고'] },
    { fn: 'min', syn: ['최소', '최저'] },
    { fn: 'count', syn: ['개수', '건수'] },
    { fn: 'sum', syn: ['합계', '총합', '합'] }
  ];

  var INTENT = {
    pivot: /피벗|pivot|집계표|교차표|요약표/,
    dashboard: /대시보드|dashboard|현황판|한\s*눈에|한눈에/,
    chart: /차트|그래프|시각화|chart/,
    excel: /엑셀|excel|xlsx|스프레드시트|시트/
  };

  function has(text, re) { return re.test(String(text || '')); }

  function norm(s) {
    return String(s || '').toLowerCase().replace(/\s+/g, ' ');
  }

  /* ------------------------------------------------------------- 의도 판별 */
  function detect(text) {
    var t = norm(text);
    var pivot = has(t, INTENT.pivot);
    var dash = has(t, INTENT.dashboard);
    var chart = has(t, INTENT.chart);
    var excel = has(t, INTENT.excel);
    /* 피벗·대시보드·차트 중 하나라도 말하면 '엑셀 자동화'로 본다 */
    if (!(pivot || dash || chart)) return null;
    if (!excel && !pivot && !dash) return null;
    return {
      pivot: pivot || dash || /집계/.test(t),
      dashboard: dash || (pivot && chart),
      chart: chart || dash
    };
  }

  /* --------------------------------------------------------- 문장 → 필드 */
  function findDims(text) {
    var t = norm(text);
    var found = [];
    DIMS.forEach(function (d) {
      var hit = null;
      d.syn.forEach(function (s) {
        var re = new RegExp(s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(별|\\s*별|마다)?', 'g');
        var m = re.exec(t);
        if (m) {
          var at = m.index;
          if (!hit || at < hit.at) hit = { at: at, word: s, byul: !!m[1] };
        }
      });
      if (hit) found.push({ key: d.key, at: hit.at, members: d.members });
    });
    found.sort(function (a, b) { return a.at - b.at; });
    /* 중복 제거 */
    var seen = {}, out = [];
    found.forEach(function (f) { if (!seen[f.key]) { seen[f.key] = 1; out.push(f); } });
    return out;
  }

  function findMeasures(text, dims) {
    var t = norm(text);
    var out = [];
    MEASURES.forEach(function (m) {
      var at = -1, word = null;
      m.syn.forEach(function (s) {
        var i = t.indexOf(s);
        if (i >= 0 && (at < 0 || i < at)) { at = i; word = s; }
      });
      if (at < 0) return;
      /* 같은 자리의 '건'은 건수가 아니라 조사일 수 있으니 한 글자 낱말은 건너뛴다 */
      if (word === '건' && at > 0) return;
      var fn = m.fn;
      FN_WORDS.forEach(function (f) {
        f.syn.forEach(function (s) {
          var near = t.slice(Math.max(0, at - 8), at + word.length + 8);
          if (near.indexOf(s) >= 0) fn = f.fn;
        });
      });
      out.push({ at: at, field: m.key, fn: fn, money: m.money });
    });
    out.sort(function (a, b) { return a.at - b.at; });
    return out.filter(function (v, i, arr) { return arr.findIndex(function (x) { return x.field === v.field; }) === i; });
  }

  function monthLabels(today) {
    var d = today || new Date();
    var out = [];
    for (var i = 2; i >= 0; i--) {
      var m = new Date(d.getFullYear(), d.getMonth() - i, 1);
      out.push((m.getMonth() + 1) + '월');
    }
    return out;
  }

  function membersFor(dim, today) {
    if (dim === '월') return monthLabels(today);
    var d = DIMS.filter(function (x) { return x.key === dim; })[0];
    return (d && d.members) || ['A', 'B', 'C'];
  }

  /* --------------------------------------------------------- 예시 데이터 */
  function mulberry32(a) {
    return function () {
      a |= 0; a = a + 0x6D2B79F5 | 0;
      var t = Math.imul(a ^ a >>> 15, 1 | a);
      t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
      return ((t ^ t >>> 14) >>> 0) / 4294967296;
    };
  }

  /** 필드 조합에 맞는 '예시' 표를 만든다 — 화면·파일에 예시라고 표시한다 */
  function exampleTable(dims, values, today) {
    var rand = mulberry32(20261215);
    var d0 = dims[0] || '부서';
    var d1 = dims[1] || null;
    var m0 = membersFor(d0, today);
    var m1 = d1 ? membersFor(d1, today) : [''];
    var headers = [d0].concat(d1 ? [d1] : []).concat(values.map(function (v) { return v.field; }));
    var rows = [];
    m0.forEach(function (a, ai) {
      m1.forEach(function (b, bi) {
        var row = [a];
        if (d1) row.push(b);
        values.forEach(function (v, vi) {
          if (v.field === '건수' || v.field === '수량') {
            row.push(6 + Math.round(rand() * 26 + ai * 3 + bi * 2));
          } else if (v.field === '비용') {
            row.push(Math.round((1200000 + rand() * 2400000 + ai * 120000) / 1000) * 1000);
          } else {
            row.push(Math.round((14000000 + rand() * 16000000 + ai * 2400000 + bi * 900000) / 10000) * 10000);
          }
        });
        rows.push(row);
      });
    });
    return {
      headers: headers,
      rows: rows,
      types: headers.map(function (h) { return values.some(function (v) { return v.field === h; }) ? 'number' : 'text'; }),
      source: '예시'
    };
  }

  /* 첨부 표의 열 이름이 요청과 다를 때 쓸 별칭 */
  var MEASURE_ALIAS = {
    '매출': ['매출', '매출액', '계약금액', '판매액', '금액', '수익', 'amount', 'sales', 'revenue'],
    '건수': ['건수', '계약건수', '주문건수', '판매건수', '수량', 'count', 'qty'],
    '수량': ['수량', '개수', 'qty', 'count'],
    '비용': ['비용', '지출', '광고비', '원가', 'cost', 'spend'],
    '이익': ['이익', '영업이익', '순이익', 'profit']
  };

  function looksLikeDate(v) {
    if (typeof v !== 'string') return false;
    return /^\d{4}[-.\/]\d{1,2}[-.\/]\d{1,2}/.test(v) || /^\d{4}[-.\/]\d{1,2}$/.test(v);
  }

  /** 올린 파일(표)을 그대로 피벗 원본으로 쓴다 */
  function tableFromData(tables, dims, values) {
    if (!tables || !tables.length) return null;
    var best = null, bestScore = -1;
    tables.forEach(function (tb) {
      var numeric = (tb.headers || []).filter(function (h, i) {
        return (tb.rows || []).some(function (r) { return C.toNumber(r[i]) !== null; });
      }).length;
      var score = numeric * 2 + (tb.rows || []).length / 100;
      if ((tb.rows || []).length >= 3 && score > bestScore) { bestScore = score; best = tb; }
    });
    if (!best) return null;
    var headers = best.headers.map(function (h) { return String(h).trim(); });
    var types = headers.map(function (h, i) {
      var nums = best.rows.filter(function (r) { return C.toNumber(r[i]) !== null; }).length;
      return nums >= Math.max(1, Math.floor(best.rows.length * 0.6)) ? 'number' : 'text';
    });
    var rows = best.rows.slice(0, 2000).map(function (r) { return r.slice(0, headers.length); });

    /* 요청이 '월별'인데 표에 날짜만 있으면 월 열을 만들어 준다 */
    var dateIdx = -1;
    headers.forEach(function (h, i) {
      if (dateIdx >= 0) return;
      if (types[i] !== 'text') return;
      var hits = rows.filter(function (r) { return looksLikeDate(r[i]); }).length;
      if (hits >= Math.max(2, rows.length * 0.6)) dateIdx = i;
    });
    var wantMonth = dims.some(function (d) { return d === '월' || d === '분기'; });
    if (dateIdx >= 0 && wantMonth) {
      var hasMonth = headers.indexOf('월') >= 0;
      var hasQuarter = headers.indexOf('분기') >= 0;
      if (!hasMonth && dims.indexOf('월') >= 0) {
        headers.push('월');
        types.push('text');
        rows = rows.map(function (r) {
          var m = String(r[dateIdx]).match(/^\d{4}[-.\/](\d{1,2})/);
          return r.concat([m ? (Number(m[1]) + '월') : '']);
        });
      }
      if (!hasQuarter && dims.indexOf('분기') >= 0) {
        headers.push('분기');
        types.push('text');
        rows = rows.map(function (r) {
          var m = String(r[dateIdx]).match(/^\d{4}[-.\/](\d{1,2})/);
          return r.concat([m ? (Math.floor((Number(m[1]) - 1) / 3) + 1) + '분기' : '']);
        });
      }
    }

    /* 날짜 열 말고 묶을 만한 글자 열 (담당·지점 등) */
    var textField = null;
    headers.forEach(function (h, i) {
      if (textField || i === dateIdx || types[i] !== 'text' || h === '월' || h === '분기') return;
      textField = h;
    });
    return {
      headers: headers,
      rows: rows,
      types: types,
      source: best.name || '첨부 데이터',
      hasDate: dateIdx >= 0,
      textField: textField
    };
  }

  /* --------------------------------------------------------- 레이아웃 커서 */
  function Cursor() { this.row = 0; this.blocks = []; }
  Cursor.prototype.title = function (t) { this.blocks.push({ t: 'title', text: t }); this.row += 1; };
  Cursor.prototype.sub = function (t) { this.blocks.push({ t: 'sub', text: t }); this.row += 1; };
  Cursor.prototype.heading = function (t) { this.blocks.push({ t: 'heading', text: t }); this.row += 1; };
  Cursor.prototype.note = function (t) { this.blocks.push({ t: 'note', text: t }); this.row += 1; };
  Cursor.prototype.space = function (h) { this.blocks.push({ t: 'space', h: h || 1 }); this.row += (h || 1); };
  Cursor.prototype.kpi = function (items) { this.blocks.push({ t: 'kpi', items: items }); this.row += 2; };
  /** 표의 첫 행(헤더) 번호를 돌려준다 */
  Cursor.prototype.table = function (def) {
    var first = this.row + 1;
    this.blocks.push(def);
    this.row += (def.header === false ? 0 : 1) + (def.rows || []).length +
      (def.totals ? 1 : 0) + (def.note ? 1 : 0) + 1;
    return first;
  };
  Cursor.prototype.grid = function (def) {
    var first = this.row + 1;
    this.blocks.push(def);
    this.row += (def.rows || []).length;
    return first;
  };

  function money(n) {
    if (n === null || n === undefined || isNaN(n)) return '—';
    return C.fmtNum(Math.round(n));
  }

  /* ------------------------------------------------------------- 설계 */
  /**
   * input: {text, tables, profile, today}
   * → {title, sheets, charts, pivots, preview, formulas, meta}
   */
  function plan(input) {
    var text = String((input && input.text) || '');
    var today = (input && input.today) || new Date();
    var intent = detect(text) || { pivot: true, dashboard: true, chart: true };
    var dimsFound = findDims(text);
    var measures = findMeasures(text, dimsFound);

    var dims = dimsFound.map(function (d) { return d.key; }).slice(0, 2);
    if (!dims.length) dims = ['부서', '월'];
    if (dims.length === 1 && /월별|추이|월간/.test(text)) dims = [dims[0], '월'];
    var values = measures.length ? measures : [{ field: '매출', fn: 'sum', money: true }, { field: '건수', fn: 'count' }];
    if (values.length > 2) values = values.slice(0, 2);

    var src = tableFromData(input && input.tables, dims, values) || exampleTable(dims, values, today);
    var isExample = src.source === '예시';

    /* 첨부 데이터의 열 이름이 다르면 그 열을 쓴다 */
    var rowField = src.headers.indexOf(dims[0]) >= 0 ? dims[0]
      : (src.textField || src.headers.filter(function (h, i) { return src.types[i] === 'text'; })[0]);
    var colField = dims[1] ? (src.headers.indexOf(dims[1]) >= 0 ? dims[1] : (src.headers.filter(function (h, i) { return src.types[i] === 'text' && h !== rowField; })[0] || null)) : null;
    var valueFields = values.map(function (v) {
      var alias = MEASURE_ALIAS[v.field] || [];
      var byAlias = null;
      alias.forEach(function (a) {
        if (byAlias) return;
        var hit = src.headers.filter(function (x, i) { return src.types[i] === 'number' && String(x).toLowerCase().indexOf(a.toLowerCase()) >= 0; })[0];
        if (hit) byAlias = hit;
      });
      var h = src.headers.indexOf(v.field) >= 0 ? v.field : (byAlias || src.headers.filter(function (x, i) { return src.types[i] === 'number'; })[v.money ? 0 : 1]);
      return { field: h || src.headers[src.headers.length - 1], fn: v.fn, money: v.money, caption: P.fnLabel(v.fn) + ': ' + (h || v.field), numFmtId: v.money ? 164 : 164 };
    }).filter(function (v) { return v.field; });
    if (!valueFields.length) valueFields = [{ field: src.headers[src.headers.length - 1], fn: 'sum', money: true, caption: '합계: ' + src.headers[src.headers.length - 1], numFmtId: 164 }];
    if (!rowField) rowField = src.headers[0];

    var nRows = src.rows.length;
    var fieldNote = '';
    if (rowField && dims[0] && rowField !== dims[0]) {
      fieldNote = '요청하신 「' + dims[0] + '」 열이 표에 없어 「' + rowField + '」 로 묶었습니다.';
    }
    if (colField && dims[1] && colField !== dims[1]) {
      fieldNote += (fieldNote ? ' ' : '') + '「' + dims[1] + '」 열이 없어 「' + colField + '」 를 열 기준으로 썼습니다.';
    }
    var headerRow = 5;
    var firstData = headerRow + 1;
    var lastData = headerRow + nRows;
    var srcRef = 'A' + headerRow + ':' + ATC.xlsx.colLetter(src.headers.length) + lastData;
    var srcSheetName = '원본 데이터';
    var dataColLetter = function (h) { return ATC.xlsx.colLetter(src.headers.indexOf(h) + 1); };
    var rowColL = dataColLetter(rowField);

    /* ---------------- 1) 원본 데이터 ----------------
       열: 원본 열 + 상태(드롭다운) */
    var statusCol = src.headers.length + 1;
    var statusL = ATC.xlsx.colLetter(statusCol);
    var entryRows = src.rows.map(function (r, i) {
      return r.concat([i % 5 === 0 ? '진행' : '완료']);
    });
    var entryCols = src.headers.map(function (h, i) {
      var w = i === 0 ? 14 : 12;
      if (src.types[i] === 'number') {
        var mx = 0;
        src.rows.forEach(function (r) { var n = Math.abs(C.toNumber(r[i]) || 0); if (n > mx) mx = n; });
        w = Math.max(10, Math.min(20, String(Math.round(mx)).replace(/\B(?=(\d{3})+(?!\d))/g, ',').length + 2));
      }
      return { label: h, type: src.types[i] === 'number' ? 'number' : 'text', width: w };
    }).concat([{ label: '상태', type: 'text', width: 10 }]);

    var c1 = new Cursor();
    c1.title(srcSheetName);
    c1.sub(isExample
      ? '예시 값입니다 · ' + src.headers.join(' / ') + ' · 아래 표의 값을 실제 값으로 바꾸면 피벗·차트·KPI 가 함께 바뀝니다'
      : src.source + ' 에서 읽은 표 · ' + C.fmtNum(nRows) + '행 · 이 표가 피벗과 차트의 원본입니다');
    c1.note('노란 표 범위를 늘리거나 값을 고친 뒤, [피벗 분석] 시트에서 새로 고침(Alt+F5)을 누르면 차트와 KPI 가 다시 계산됩니다.');
    if (fieldNote) c1.note(fieldNote);
    c1.space(1);
    var tableFirstRow = c1.table({
      t: 'table', header: true, autofilter: false, totals: false,
      cols: entryCols,
      rows: entryRows,
      rowHeight: 18
    });
    var entrySheet = {
      name: srcSheetName,
      previewName: srcSheetName,
      freeze: tableFirstRow,
      conditionalFormats: [
        { sqref: valueFields[0] ? dataColLetter(valueFields[0].field) + firstData + ':' + dataColLetter(valueFields[0].field) + lastData : 'B6:B10', rules: [{ type: 'dataBar', color: 'FF638EC6' }] },
        { sqref: statusL + firstData + ':' + statusL + lastData, rules: [
          { type: 'cellIs', operator: 'equal', formulas: ['"완료"'], dxfId: 0 },
          { type: 'cellIs', operator: 'equal', formulas: ['"진행"'], dxfId: 2 },
          { type: 'cellIs', operator: 'equal', formulas: ['"보류"'], dxfId: 1 }
        ] }
      ],
      dataValidations: [{
        type: 'list', sqref: statusL + firstData + ':' + statusL + lastData,
        options: ['완료', '진행', '보류'],
        promptTitle: '상태', prompt: '완료 / 진행 / 보류 중에서 고르세요.',
        errorTitle: '목록에 없는 값', error: '드롭다운에서 고르거나 완료·진행·보류 중 하나를 입력하세요.'
      }],
      tables: [{
        seed: 'Data', ref: srcRef, style: 'TableStyleMedium2',
        columns: src.headers.map(function (h) { return { name: h }; })
      }],
      blocks: c1.blocks
    };

    /* ---------------- 2) 피벗 분석 ---------------- */
    var pivotSpec = {
      name: 'Pivot_' + rowField.replace(/[^A-Za-z0-9가-힣]/g, ''),
      mark: 'pivot1',
      sheetIndex: 1,
      style: 'PivotStyleMedium9',
      source: { sheet: srcSheetName, ref: srcRef, headers: src.headers, rows: src.rows, types: src.types },
      rowFields: [rowField],
      colFields: colField ? [colField] : [],
      values: valueFields.map(function (v) { return { field: v.field, fn: v.fn, caption: v.caption, numFmtId: 164 }; })
    };
    var calc = P.compute(pivotSpec);
    var members = calc.rowItems.map(function (ri) { return ri.join(' · '); });
    var pivotRows = [calc.header].concat(calc.body).concat([calc.total]);
    var lastPivotCol = ATC.xlsx.colLetter(calc.header.length);
    var gCount = Math.max(1, calc.groups.length);
    var vCount = valueFields.length;
    /* 피벗 표 안에서 값 i 의 '합계' 열 위치 (문자 / 행 배열 인덱스) */
    function valColL(vi) { return ATC.xlsx.colLetter(2 + (calc.hasTotalCol ? gCount * vCount : 0) + vi); }
    function valIdx(vi) { return 1 + (calc.hasTotalCol ? gCount * vCount : 0) + vi; }
    var totalColL = valColL(0);
    var totalIdx = valIdx(0);
    var totalColL2 = vCount > 1 ? valColL(1) : null;
    var totalIdx2 = vCount > 1 ? valIdx(1) : null;

    var c2 = new Cursor();
    c2.title(rowField + (colField ? ' · ' + colField : '') + ' 피벗 분석');
    c2.sub('엑셀 피벗 테이블입니다. 파일을 열면 원본 데이터 기준으로 자동으로 새로 고칩니다.');
    c2.space(1);
    var pivotFirst = c2.grid({
      t: 'grid', mark: 'pivot1',
      rows: pivotRows,
      headerRows: 1, totalRow: true,
      types: calc.colTypes,
      widths: [16].concat(calc.header.slice(1).map(function () { return 15; }))
    });
    c2.space(1);
    c2.note('행: ' + rowField + (colField ? ' · 열: ' + colField : '') + ' · 값: ' +
      valueFields.map(function (v) { return v.caption; }).join(', ') +
      ' — 셀을 누르면 오른쪽에 피벗 필드 목록이 보입니다.');
    var pivotLast = pivotFirst + pivotRows.length - 1;

    var pivotSheet = {
      name: '피벗 분석',
      previewName: '피벗 분석',
      freeze: pivotFirst,
      conditionalFormats: [{
        sqref: 'B' + (pivotFirst + 1) + ':' + lastPivotCol + (pivotLast - 1),
        rules: [{ type: 'colorScale', cfvo: [{ type: 'min' }, { type: 'percentile', val: 50 }, { type: 'max' }], colors: ['FFF8696B', 'FFFFEB84', 'FF63BE7B'] }]
      }],
      blocks: c2.blocks
    };

    /* ---------------- 3) 요약(수식) ----------------
       SUMIFS · RANK.EQ · INDEX/MATCH · IFERROR · MEDIAN · STDEV.S 를 미리 넣는다 */
    var q = "'" + srcSheetName + "'";
    var sumL = dataColLetter(valueFields[0].field);
    var sumL2 = valueFields[1] ? dataColLetter(valueFields[1].field) : null;
    var rng = function (col) { return q + '!$' + col + '$' + firstData + ':$' + col + '$' + lastData; };
    var pivotQ = "'피벗 분석'!";
    var firstPivotBody = pivotFirst + 1;
    var lastPivotBody = pivotFirst + calc.body.length;
    var totalRowNum = pivotLast;
    var catRange = pivotQ + '$A$' + firstPivotBody + ':$A$' + lastPivotBody;
    var valRange = pivotQ + '$' + totalColL + '$' + firstPivotBody + ':$' + totalColL + '$' + lastPivotBody;

    var c3 = new Cursor();
    c3.title('요약 — 수식으로 자동 계산');
    c3.sub('함수를 직접 쓰지 않아도 됩니다. 아래 표는 전부 실제 수식이며, 원본 값을 바꾸면 다시 계산됩니다.');
    c3.space(1);
    /* 위치를 먼저 잡고 수식을 만든다 (수식이 자기 칸을 가리켜야 하므로) */
    var sumHeaderRow = c3.row + 1;
    var sumFirst = sumHeaderRow + 1;
    var sumLast = sumFirst + Math.max(0, members.length - 1);

    /* 미리보기·다른 뷰어에서도 숫자가 보이도록 계산 결과를 캐시로 함께 넣는다 */
    var v0Idx = src.headers.indexOf(valueFields[0].field);
    var v1Idx = valueFields[1] ? src.headers.indexOf(valueFields[1].field) : -1;
    var rowIdx0 = src.headers.indexOf(rowField);
    var sumBy = {}, cntBy = {}, sum2By = {};
    var allVals = [];
    src.rows.forEach(function (r) {
      var key = String(r[rowIdx0] === undefined || r[rowIdx0] === null ? '' : r[rowIdx0]);
      var n0 = C.toNumber(r[v0Idx]);
      var n1 = v1Idx >= 0 ? C.toNumber(r[v1Idx]) : null;
      if (n0 !== null) {
        sumBy[key] = (sumBy[key] || 0) + n0;
        allVals.push(n0);
      }
      if (!isBlankCell(r[v0Idx])) cntBy[key] = (cntBy[key] || 0) + 1;
      if (n1 !== null) sum2By[key] = (sum2By[key] || 0) + n1;
    });
    function isBlankCell(v) { return v === null || v === undefined || v === ''; }
    var grandSum = allVals.reduce(function (a, b) { return a + b; }, 0);
    var sorted = allVals.slice().sort(function (a, b) { return a - b; });
    function median(arr) {
      if (!arr.length) return 0;
      var m = Math.floor(arr.length / 2);
      return arr.length % 2 ? arr[m] : (arr[m - 1] + arr[m]) / 2;
    }
    function stdev(arr) {
      if (arr.length < 2) return 0;
      var mean = arr.reduce(function (a, b) { return a + b; }, 0) / arr.length;
      var v = arr.reduce(function (a, b) { return a + (b - mean) * (b - mean); }, 0) / (arr.length - 1);
      return Math.sqrt(v);
    }
    var rankMap = {};
    Object.keys(sumBy).sort(function (a, b) { return sumBy[b] - sumBy[a]; }).forEach(function (k, i) { rankMap[k] = i + 1; });
    /* 예시 데이터일 때만 목표를 예시로 채운다 (실제 데이터에는 절대 넣지 않는다) */
    var targets = {};
    members.forEach(function (nm) {
      if (!isExample) return;
      var v = sumBy[nm] || 0;
      targets[nm] = Math.max(1000000, Math.ceil(v * 1.06 / 1000000) * 1000000);
    });

    var summaryRows = members.map(function (nm, i) {
      var r = sumFirst + i;
      var mine = sumBy[nm] || 0;
      var target = targets[nm];
      var rate = target ? mine / target : null;
      var grade = rate === null ? '' : (rate >= 1 ? '달성' : (rate >= 0.8 ? '근접' : '미달'));
      return [
        { v: nm, s: XF.gridText },
        { f: 'SUMIFS(' + rng(sumL) + ',' + rng(rowColL) + ',A' + r + ')', v: mine, s: XF.pivotNumber },
        sumL2
          ? { f: 'SUMIFS(' + rng(sumL2) + ',' + rng(rowColL) + ',A' + r + ')', v: sum2By[nm] || 0, s: XF.pivotNumber }
          : { v: '', s: XF.gridText },
        { f: 'IFERROR(B' + r + '/SUM($B$' + sumFirst + ':$B$' + sumLast + '),0)', v: grandSum ? mine / grandSum : 0, s: XF.gridPct },
        { f: 'RANK.EQ(B' + r + ',$B$' + sumFirst + ':$B$' + sumLast + ',0)', v: rankMap[nm] || null, s: XF.center },
        { v: target === undefined ? '' : target, s: XF.pivotNumber },
        { f: 'IFERROR(B' + r + '/F' + r + ',0)', v: rate === null ? '' : rate, s: XF.gridPct },
        { f: 'IF(G' + r + '="","",IF(G' + r + '>=1,"달성",IF(G' + r + '>=0.8,"근접","미달")))', v: grade, s: XF.center }
      ];
    });
    c3.table({
      t: 'table', header: true, totals: false,
      cols: [
        { label: rowField, type: 'text', width: 16 },
        { label: valueFields[0].field + ' 합계', type: 'number', width: 16 },
        { label: valueFields[1] ? valueFields[1].field + ' 합계' : '—', type: 'number', width: 14 },
        { label: '비중', type: 'pct', width: 10 },
        { label: '순위', type: 'number', width: 8 },
        { label: '목표', type: 'number', width: 14 },
        { label: '달성률', type: 'pct', width: 10 },
        { label: '등급', type: 'text', width: 10 }
      ],
      rows: summaryRows,
      note: '비중 =IFERROR(내 매출 ÷ 전체) · 순위 =RANK.EQ · 달성률 =IFERROR(매출 ÷ 목표) — 목표 칸만 채우면 등급이 자동으로 나옵니다.'
    });

    /* 기간별 증감률 */
    c3.space(1);
    c3.heading('기간별 증감률');
    var trendHeaderRow = c3.row + 1;
    var trendFirst = trendHeaderRow + 1;
    var monthCol = colField ? dataColLetter(colField) : null;
    var groupSums = (calc.groupTotals || []).map(function (t) { return t[0] || 0; });
    var trendRows = (colField ? calc.groups : []).map(function (g, gi) {
      var r = trendFirst + gi;
      var cur = groupSums[gi] || 0;
      var prev = gi > 0 ? (groupSums[gi - 1] || 0) : null;
      var growth = prev ? (cur - prev) / prev : null;
      return [
        { v: g.label, s: XF.gridText },
        { f: 'SUMIFS(' + rng(sumL) + ',' + rng(monthCol) + ',A' + r + ')', v: cur, s: XF.pivotNumber },
        gi === 0 ? { v: '—', s: XF.center }
          : { f: 'IFERROR((B' + r + '-B' + (r - 1) + ')/B' + (r - 1) + ',0)', v: growth === null ? '' : growth, s: XF.gridPct }
      ];
    });
    var trendLast = trendFirst + Math.max(0, trendRows.length - 1);
    c3.table({
      t: 'table', header: true, totals: false,
      cols: [
        { label: colField || '기간', type: 'text', width: 14 },
        { label: valueFields[0].field + ' 합계', type: 'number', width: 16 },
        { label: '전기 대비', type: 'pct', width: 12 }
      ],
      rows: trendRows,
      note: '전기 대비 =IFERROR((이번 − 지난)/지난,0) — 첫 줄은 비교 대상이 없어 비어 있습니다.'
    });

    /* 통계 요약 */
    c3.space(1);
    c3.heading('통계 요약');
    c3.table({
      t: 'table', header: true, totals: false,
      cols: [{ label: '통계', type: 'text', width: 14 }, { label: valueFields[0].field, type: 'number', width: 18 }],
      rows: [
        [{ v: '합계', s: XF.gridText }, { f: 'SUM(' + rng(sumL) + ')', v: grandSum, s: XF.pivotNumber }],
        [{ v: '평균', s: XF.gridText }, { f: 'IFERROR(AVERAGE(' + rng(sumL) + '),0)', v: allVals.length ? grandSum / allVals.length : 0, s: XF.pivotNumber }],
        [{ v: '중앙값', s: XF.gridText }, { f: 'MEDIAN(' + rng(sumL) + ')', v: median(sorted), s: XF.pivotNumber }],
        [{ v: '표준편차', s: XF.gridText }, { f: 'IFERROR(STDEV.S(' + rng(sumL) + '),0)', v: stdev(allVals), s: XF.pivotNumber }],
        [{ v: '최대', s: XF.gridText }, { f: 'MAX(' + rng(sumL) + ')', v: allVals.length ? Math.max.apply(null, allVals) : 0, s: XF.pivotNumber }],
        [{ v: '최소', s: XF.gridText }, { f: 'MIN(' + rng(sumL) + ')', v: allVals.length ? Math.min.apply(null, allVals) : 0, s: XF.pivotNumber }],
        [{ v: '건수', s: XF.gridText }, { f: 'COUNTA(' + rng(sumL) + ')', v: allVals.length, s: XF.pivotNumber }],
        [{ v: '조건 평균 (' + (members[0] || '') + ')', s: XF.gridText, wrap: true },
          { f: 'IFERROR(AVERAGEIF(' + rng(rowColL) + ',A' + sumFirst + ',' + rng(sumL) + '),0)',
            v: cntBy[members[0]] ? (sumBy[members[0]] || 0) / cntBy[members[0]] : 0, s: XF.pivotNumber }],
        [{ v: '조건 건수 (' + (members[0] || '') + ')', s: XF.gridText, wrap: true },
          { f: 'COUNTIFS(' + rng(rowColL) + ',A' + sumFirst + ',' + rng(sumL) + ',">0")',
            v: (src.rows || []).filter(function (r) {
              return String(r[rowIdx0]) === String(members[0]) && C.toNumber(r[v0Idx]) > 0;
            }).length, s: XF.pivotNumber }]
      ],
      note: 'MEDIAN · STDEV.S · COUNTA 모두 실제 함수입니다.'
    });

    var summarySheet = {
      name: '요약(수식)',
      previewName: '요약 · 수식',
      conditionalFormats: [
        { sqref: 'G' + sumFirst + ':G' + sumLast, rules: [
          { type: 'cellIs', operator: 'greaterThanOrEqual', formulas: ['1'], dxfId: 0 },
          { type: 'cellIs', operator: 'lessThan', formulas: ['0.8'], dxfId: 1 }
        ] },
        { sqref: 'H' + sumFirst + ':H' + sumLast, rules: [
          { type: 'cellIs', operator: 'equal', formulas: ['"달성"'], dxfId: 0 },
          { type: 'cellIs', operator: 'equal', formulas: ['"미달"'], dxfId: 1 },
          { type: 'cellIs', operator: 'equal', formulas: ['"근접"'], dxfId: 2 }
        ] }
      ],
      dataValidations: [
        { type: 'decimal', operator: 'greaterThan', formula1: '0', sqref: 'F' + sumFirst + ':F' + sumLast,
          promptTitle: '목표', prompt: '목표 금액을 넣으면 달성률과 등급이 자동으로 계산됩니다.' },
        { type: 'list', sqref: 'H' + sumFirst + ':H' + sumLast, options: ['달성', '근접', '미달'],
          promptTitle: '등급', prompt: '등급은 수식이 자동으로 붙입니다. 직접 골라도 색이 함께 바뀝니다.' }
      ],
      blocks: c3.blocks
    };

    /* ---------------- 4) 대시보드 ---------------- */
    var totalSum = calc.total[totalIdx];
    var bestIdx = 0;
    calc.body.forEach(function (r, i) {
      if (r[totalIdx] > calc.body[bestIdx][totalIdx]) bestIdx = i;
    });
    var kpiItems = [
      { label: '총 ' + valueFields[0].field, value: money(totalSum), formula: 'SUM(' + rng(sumL) + ')', cached: totalSum },
      { label: valueFields[1] ? '총 ' + valueFields[1].field : '행 수', value: C.fmtNum(nRows), formula: 'COUNTA(' + rng(rowColL) + ')', cached: nRows },
      { label: '1위 ' + rowField, value: members[bestIdx] || '—', cached: members[bestIdx] || '', formula: 'INDEX(' + catRange + ',MATCH(MAX(' + valRange + '),' + valRange + ',0))' },
      { label: '행당 평균', value: money(nRows ? totalSum / nRows : 0), formula: 'IFERROR(A5/B5,0)', cached: nRows ? Math.round(totalSum / nRows) : 0 }
    ];

    var c4 = new Cursor();
    c4.title('매출 대시보드');
    c4.sub((input && input.profile && input.profile.company ? input.profile.company + ' · ' : '') +
      '피벗 · 차트 · KPI 자동 구성 · ' + C.fmtDate(today));
    c4.space(1);
    var kpiRow = c4.row + 1;
    c4.kpi(kpiItems);
    c4.space(1);
    c4.heading(rowField + '별 한눈 요약');

    var dashHeaderRow = c4.row + 1;
    var dashFirst = dashHeaderRow + 1;
    var dashLast = dashFirst + Math.max(0, members.length - 1);
    var ranked = calc.body.map(function (r, i) { return { i: i, v: r[totalIdx] || 0 }; })
      .sort(function (a, b) { return b.v - a.v; });
    var rankOf = {};
    ranked.forEach(function (o, k) { rankOf[o.i] = k + 1; });
    var dashRows = members.map(function (nm, i) {
      var pr = firstPivotBody + i;
      var prRef = pivotQ + '$' + totalColL + '$' + pr;
      var v = calc.body[i] ? calc.body[i][totalIdx] : null;
      return [
        { v: nm, s: XF.gridText },
        { f: prRef, v: v, s: XF.pivotNumber },
        { f: 'IFERROR(' + prRef + '/' + pivotQ + '$' + totalColL + '$' + totalRowNum + ',0)', v: totalSum ? (v || 0) / totalSum : 0, s: XF.gridPct },
        { f: 'RANK.EQ(' + prRef + ',' + valRange + ',0)', v: rankOf[i] || null, s: XF.center }
      ];
    });
    c4.table({
      t: 'table', header: true, totals: true, totalLabel: '합계',
      totalCache: [null, totalSum, 1, null],
      cols: [
        { label: rowField, type: 'text', width: 16 },
        { label: valueFields[0].field, type: 'number', width: 16 },
        { label: '비중', type: 'pct', width: 10 },
        { label: '순위', type: 'number', width: 8 }
      ],
      rows: dashRows
    });

    c4.space(1);
    c4.note(isExample
      ? '표시된 숫자는 기능을 보여 드리기 위한 예시 값입니다. [원본 데이터] 시트의 값을 실제 값으로 바꾸면 피벗·차트·KPI 가 함께 바뀝니다.'
      : '원본 데이터(' + src.source + ')에서 계산한 값입니다. 원본을 고치면 피벗·차트·KPI 가 함께 바뀝니다.');

    var charts = [];
    var chartBase = c4.row + 2;
    if (members.length) {
      charts.push({
        sheetIndex: 3, sourceSheet: '피벗 분석', type: 'col',
        title: rowField + '별 ' + valueFields[0].field,
        catCol: 'A', cats: members,
        series: [{ name: valueFields[0].caption, col: totalColL, values: calc.body.map(function (r) { return r[totalIdx]; }), color: '2F5BD7' }],
        firstRow: firstPivotBody, lastRow: lastPivotBody,
        anchor: { from: { col: 0, row: chartBase }, to: { col: 7, row: chartBase + 19 } },
        legend: 'none', dataLabels: true
      });
      if (trendRows.length > 1) {
        charts.push({
          sheetIndex: 3, sourceSheet: '요약(수식)', type: 'line',
          title: colField + '별 ' + valueFields[0].field + ' 추이',
          catCol: 'A', cats: calc.groups.map(function (g) { return g.label; }),
          series: [{ name: valueFields[0].caption, col: 'B', values: (calc.groupTotals || []).map(function (t) { return t[0]; }), color: '2FA36B' }],
          firstRow: trendFirst, lastRow: trendLast,
          anchor: { from: { col: 8, row: chartBase }, to: { col: 15, row: chartBase + 19 } },
          legend: 'none', dataLabels: true
        });
      }
      if (!(trendRows.length > 1) && vCount > 1) {
        charts.push({
          sheetIndex: 3, sourceSheet: '피벗 분석', type: 'bar',
          title: rowField + '별 ' + valueFields[1].field,
          catCol: 'A', cats: members,
          series: [{ name: valueFields[1].caption, col: totalColL2, values: calc.body.map(function (r) { return r[totalIdx2]; }), color: 'E4A24A' }],
          firstRow: firstPivotBody, lastRow: lastPivotBody,
          anchor: { from: { col: 8, row: chartBase }, to: { col: 15, row: chartBase + 19 } },
          legend: 'none', dataLabels: true
        });
      }
      charts.push({
        sheetIndex: 3, sourceSheet: '피벗 분석', type: 'pie',
        title: rowField + ' 비중',
        catCol: 'A', cats: members,
        series: [{ name: valueFields[0].caption, col: totalColL, values: calc.body.map(function (r) { return r[totalIdx]; }) }],
        firstRow: firstPivotBody, lastRow: lastPivotBody,
        anchor: { from: { col: 0, row: chartBase + 20 }, to: { col: 7, row: chartBase + 39 } },
        dataLabels: true
      });
    }

    var dashboard = {
      name: '대시보드',
      previewName: '대시보드',
      showGrid: false,
      conditionalFormats: [{
        sqref: 'B' + dashFirst + ':B' + dashLast,
        rules: [{ type: 'dataBar', color: 'FF7FB2F0' }]
      }],
      blocks: c4.blocks
    };

    /* ---------------- 5) 수식 안내 ---------------- */
    var formulas = [
      { cell: '요약(수식)!B' + sumFirst, formula: 'SUMIFS(' + rng(sumL) + ',' + rng(rowColL) + ',A' + sumFirst + ')', desc: '조건에 맞는 값만 더합니다 — "' + rowField + '가 A' + sumFirst + '인 행의 ' + valueFields[0].field + ' 합계"' },
      { cell: '요약(수식)!D' + sumFirst, formula: 'IFERROR(B' + sumFirst + '/SUM($B$' + sumFirst + ':$B$' + sumLast + '),0)', desc: '전체에서 차지하는 비중. 0으로 나누면 0으로 보이게 IFERROR 로 감쌌습니다.' },
      { cell: '요약(수식)!E' + sumFirst, formula: 'RANK.EQ(B' + sumFirst + ',$B$' + sumFirst + ':$B$' + sumLast + ',0)', desc: '순위 (0은 내림차순 — 큰 값이 1등)' },
      { cell: '요약(수식)!G' + sumFirst, formula: 'IFERROR(B' + sumFirst + '/F' + sumFirst + ',0)', desc: '목표 대비 달성률. 목표가 비어 있으면 0으로 표시됩니다.' },
      { cell: '요약(수식)!H' + sumFirst, formula: 'IF(G' + sumFirst + '>=1,"달성",IF(G' + sumFirst + '>=0.8,"근접","미달"))', desc: '구간별 등급 — IF 를 겹쳐 3단계로 나눕니다.' },
      { cell: '대시보드!C4', formula: 'INDEX(' + catRange + ',MATCH(MAX(' + valRange + '),' + valRange + ',0))', desc: rowField + ' ' + valueFields[0].field + ' 1위 이름 찾기 (INDEX + MATCH)' },
      { cell: '대시보드!B' + dashFirst, formula: pivotQ + '$' + totalColL + '$' + firstPivotBody, desc: '피벗 셀을 직접 참조 — 피벗을 새로 고치면 이 값도 따라 바뀝니다.' },
      { cell: '요약(수식) 통계', formula: 'MEDIAN · STDEV.S · COUNTA', desc: '중앙값 · 표준편차 · 개수 — 통계 함수도 그대로 들어 있습니다.' },
      { cell: '원본 데이터!상태', formula: '데이터 유효성 — 완료 / 진행 / 보류', desc: '드롭다운으로만 입력되고, 값에 따라 초록·주황·빨강으로 색이 바뀝니다.' },
      { cell: '피벗 분석!A' + pivotFirst, formula: 'PivotTable + pivotCache (refreshOnLoad=1)', desc: '엑셀 피벗 테이블입니다. 열면 원본 데이터 기준으로 스스로 새로 고칩니다.' }
    ];

    var c5 = new Cursor();
    c5.title('수식 안내');
    c5.sub('이 파일에 들어 있는 함수를 한글로 풀었습니다. 외울 필요 없이 칸만 채우면 됩니다.');
    c5.space(1);
    c5.table({
      t: 'table', header: true, totals: false,
      cols: [
        { label: '위치', type: 'text', width: 20 },
        { label: '수식', type: 'text', width: 44, wrap: true },
        { label: '설명', type: 'text', width: 52, wrap: true }
      ],
      rows: formulas.map(function (f) { return [f.cell, f.formula, f.desc]; }),
      note: '자동으로 들어간 수식입니다. 필요 없는 줄은 지워도 나머지는 그대로 동작합니다.'
    });

    var guideSheet = { name: '수식 안내', previewName: '수식 안내', blocks: c5.blocks };

    /* 재무(대출·투자) 이야기가 나오면 PMT · NPV · IRR 계산 시트를 덧붙인다 */
    var sheetsOut = [entrySheet, pivotSheet, summarySheet, dashboard, guideSheet];
    if (/대출|상환|이자|투자|IRR|NPV|PMT|순현재|회수/.test(text)) {
      var c6 = new Cursor();
      c6.title('재무 계산');
      c6.sub('값을 넣으면 월 상환액 · 순현재가치 · 내부수익률이 바로 계산됩니다. 함수는 이미 들어 있습니다.');
      c6.space(1);
      var loanHeader = c6.row + 1;
      var loanFirst = loanHeader + 1;
      c6.table({
        t: 'table', header: true, totals: false,
        cols: [{ label: '항목', type: 'text', width: 20 }, { label: '값', type: 'text', width: 20 }],
        rows: [
          [{ v: '대출금액(원)', s: XF.gridText }, { v: '', s: XF.pivotNumber }],
          [{ v: '연이율(%)', s: XF.gridText }, { v: '', s: XF.pivotNumber }],
          [{ v: '기간(개월)', s: XF.gridText }, { v: '', s: XF.pivotNumber }],
          [{ v: '월 상환액(원)', s: XF.gridText }, { f: 'IFERROR(PMT(B' + (loanFirst + 1) + '/12/100,B' + (loanFirst + 2) + ',-B' + loanFirst + '),"입력 필요")', v: '', s: XF.pivotNumber }]
        ],
        note: '월 상환액 =PMT(연이율/12, 기간, -대출금액) — 세 개만 넣으면 됩니다.'
      });
      c6.space(1);
      c6.heading('투자 현금흐름');
      var cfHeader = c6.row + 1;
      var cfFirst = cfHeader + 1;
      var cfRows = ['0년차(투자)', '1년차', '2년차', '3년차', '4년차'].map(function (label, i) {
        return [{ v: label, s: XF.gridText }, { v: i === 0 ? -10000000 : 3000000, s: XF.pivotNumber }];
      });
      c6.table({
        t: 'table', header: true, totals: false,
        cols: [{ label: '연차', type: 'text', width: 16 }, { label: '현금흐름', type: 'number', width: 18 }],
        rows: cfRows,
        note: '금액은 예시입니다. 실제 투자 금액으로 바꿔 주세요.'
      });
      c6.space(1);
      c6.heading('계산 결과');
      c6.table({
        t: 'table', header: true, totals: false,
        cols: [{ label: '지표', type: 'text', width: 20 }, { label: '값', type: 'text', width: 18 }],
        rows: [
          [{ v: '할인율(%)', s: XF.gridText }, { v: 10, s: XF.pivotNumber }],
          [{ v: '순현재가치 NPV', s: XF.gridText }, { f: 'IFERROR(NPV(B' + (cfFirst + cfRows.length + 2) + '/100,B' + (cfFirst + 1) + ':B' + (cfFirst + cfRows.length - 1) + ')+B' + cfFirst + ',"입력 필요")', v: '', s: XF.pivotNumber }],
          [{ v: '내부수익률 IRR', s: XF.gridText }, { f: 'IFERROR(IRR(B' + cfFirst + ':B' + (cfFirst + cfRows.length - 1) + '),"입력 필요")', v: '', s: XF.gridPct }]
        ],
        note: 'NPV 는 첫 해 이전 투자액을 따로 더합니다. IRR 은 현금흐름 범위만 주면 됩니다.'
      });
      sheetsOut.push({ name: '재무 계산', previewName: '재무 계산', blocks: c6.blocks });
    }

    return {
      title: (input && input.profile && input.profile.company ? input.profile.company + '_' : '') +
        rowField + (colField ? '_' + colField : '') + '_피벗_대시보드',
      intent: intent,
      meta: {
        rowField: rowField, colField: colField, values: valueFields,
        source: src.source, isExample: isExample, rows: nRows, fieldNote: fieldNote,
        members: members, groups: calc.groups.map(function (g) { return g.label; }),
        pivotFirst: pivotFirst, srcRef: srcRef, calc: calc,
        sumFirst: sumFirst, sumLast: sumLast, dashFirst: dashFirst
      },
      sheets: sheetsOut,
      charts: charts,
      pivots: [pivotSpec],
      formulas: formulas
    };
  }

  ATC.excelAI = {
    detect: detect,
    plan: plan,
    findDims: findDims,
    findMeasures: findMeasures,
    exampleTable: exampleTable
  };
})(window);
