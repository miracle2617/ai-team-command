/* ==========================================================================
   AI TEAM COMMAND · generic.js
   범용 업무 분석 — 마케팅·영업·고객지원·재무가 아닌 어떤 표든
   올라온 파일의 실제 열 이름 그대로 집계·이상치·누락·추세·개선안을 계산한다.
   · 부서 틀에 끼워 맞추지 않는다. 열 이름이 곧 업무 용어다.
   · 모든 수치는 올린 표에서 직접 계산한 값만 쓴다 (창작 금지).
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  var DIM_HINT = /지점|부서|팀|품목|공정|학생|담당|지역|분류|유형|카테고리|채널|고객|상품|제품|업체|거래처|공급|라인|설비|항목|이름|성명|반|학과|학년|직무|업무|프로젝트|현장|매장|점포|창고|노선|차량|기사|업종|브랜드|모델|규격|등급|상태|구분|월|분기|주차/;
var ID_HINT = /(^|\s)(no|id|번호|순번|코드|학번|사번|전화|연락처|우편)/i;
  var DATE_HINT = /날짜|일자|date|일시|기간|거래일|집계일|작성일|등록일|월|분기|연도|년도|시간/i;

  function s(v) { return String(v === null || v === undefined ? '' : v).trim(); }
  function uniqCount(values) {
    var m = {}, n = 0;
    values.forEach(function (v) { var k = s(v); if (!k) return; if (!m[k]) { m[k] = 0; n += 1; } m[k] += 1; });
    return { distinct: n, freq: m };
  }
  function quantile(sorted, q) {
    if (!sorted.length) return null;
    var pos = (sorted.length - 1) * q;
    var base = Math.floor(pos), rest = pos - base;
    if (sorted[base + 1] !== undefined) return sorted[base] + rest * (sorted[base + 1] - sorted[base]);
    return sorted[base];
  }

  /* ------------------------------------------------------------ 열 프로파일 */
  function profileColumn(headers, rows, i) {
    var name = s(headers[i]) || ('열' + (i + 1));
    var raw = rows.map(function (r) { return r[i]; });
    var nonEmpty = [], nums = [], dateHits = 0;
    raw.forEach(function (v) {
      var t = s(v);
      if (!t) return;
      nonEmpty.push(t);
      var num = C.toNumber(t);
      if (num !== null && isFinite(num)) nums.push(num);
      if (C.isDateLike(t) || C.parseDate(t)) dateHits += 1;
    });
    var total = rows.length;
    var distinctInfo = uniqCount(nonEmpty);
    var type = 'text';
    if (dateHits >= Math.max(2, nonEmpty.length * 0.7) && nums.length < nonEmpty.length * 0.6) type = 'date';
    else if (nums.length >= Math.max(2, nonEmpty.length * 0.7)) type = 'number';

    var col = {
      index: i, name: name, type: type,
      count: nonEmpty.length, missing: total - nonEmpty.length,
      distinct: distinctInfo.distinct,
      top: null,
      isId: false,
      isDateName: DATE_HINT.test(name)
    };
    if (distinctInfo.distinct) {
      var topKey = null, topCount = -1;
      Object.keys(distinctInfo.freq).forEach(function (k) {
        if (distinctInfo.freq[k] > topCount) { topCount = distinctInfo.freq[k]; topKey = k; }
      });
      col.top = { value: topKey, count: topCount, share: total ? topCount / total : null };
    }
    if (type === 'number') {
      var sorted = nums.slice().sort(function (a, b) { return a - b; });
      var sum = nums.reduce(function (a, b) { return a + b; }, 0);
      var mean = nums.length ? sum / nums.length : null;
      var q1 = quantile(sorted, 0.25), q3 = quantile(sorted, 0.75);
      var iqr = (q1 === null || q3 === null) ? 0 : q3 - q1;
      var lo = q1 === null ? null : q1 - 1.5 * iqr;
      var hi = q3 === null ? null : q3 + 1.5 * iqr;
      var outliers = [];
      if (nums.length >= 8 && iqr > 0) {
        rows.forEach(function (r, ri) {
          var num = C.toNumber(r[i]);
          if (num === null) return;
          if (num < lo || num > hi) outliers.push({ row: ri, value: num });
        });
      }
      col.sum = sum;
      col.avg = mean;
      col.min = sorted.length ? sorted[0] : null;
      col.max = sorted.length ? sorted[sorted.length - 1] : null;
      col.median = quantile(sorted, 0.5);
      col.q1 = q1; col.q3 = q3;
      col.nums = nums;
      col.negative = nums.filter(function (v) { return v < 0; }).length;
      col.zero = nums.filter(function (v) { return v === 0; }).length;
      col.outliers = outliers;
      col.isId = nums.length >= 8 && distinctInfo.distinct === nums.length && (nums.length === total) &&
        (ID_HINT.test(name) || (col.min !== null && col.max !== null && col.max - col.min + 1 === nums.length && col.min >= 0));
    } else if (type === 'date') {
      var dates = {};
      nonEmpty.forEach(function (v) { var d = C.parseDate(v); if (d) dates[C.fmtDate(d)] = 1; });
      col.dates = Object.keys(dates).sort();
    }
    return col;
  }

  function profileTable(table) {
    var headers = table.headers || [];
    var rows = (table.rows || []).filter(function (r) { return Array.isArray(r); });
    var columns = headers.map(function (x, i) { return profileColumn(headers, rows, i); });
    return { name: table.name || '표', headers: headers, rows: rows, rowCount: rows.length, columns: columns };
  }

  /* --------------------------------------------------------- 기준 열 고르기 */
  function pickPrimaryDim(profile) {
    var texts = profile.columns.filter(function (c) { return c.type === 'text' && c.distinct >= 2; });
    if (!texts.length) return null;
    var groups = texts.filter(function (c) { return c.distinct <= Math.max(2, Math.min(80, profile.rowCount)); });
    var pool = groups.length ? groups : texts;
    var hinted = pool.filter(function (c) { return DIM_HINT.test(c.name) && !ID_HINT.test(c.name); });
    if (hinted.length) {
      hinted.sort(function (a, b) { return a.distinct - b.distinct; });
      return hinted[0];
    }
    pool.sort(function (a, b) {
      var da = a.distinct === profile.rowCount ? 1 : 0;
      var db = b.distinct === profile.rowCount ? 1 : 0;
      if (da !== db) return da - db;
      return a.distinct - b.distinct;
    });
    return pool[0];
  }

  function pickMeasures(profile, limit) {
    var nums = profile.columns.filter(function (c) { return c.type === 'number' && !c.isId && c.count > 0; });
    nums.sort(function (a, b) {
      var sa = Math.abs(a.sum || 0), sb = Math.abs(b.sum || 0);
      if (sb !== sa) return sb - sa;
      return a.index - b.index;
    });
    return nums.slice(0, limit || 4);
  }

  function pickDateCol(profile) {
    var dates = profile.columns.filter(function (c) { return c.type === 'date' && c.dates && c.dates.length >= 2; });
    if (dates.length) return dates[0];
    var named = profile.columns.filter(function (c) { return c.type === 'text' && c.isDateName && c.distinct >= 2 && c.distinct <= 60; });
    return named[0] || null;
  }

  /* --------------------------------------------------------------- 그룹 집계 */
  function groupBy(profile, dim, measures) {
    if (!dim) return null;
    var map = {}, order = [];
    profile.rows.forEach(function (r) {
      var key = s(r[dim.index]) || '(빈 값)';
      if (!map[key]) { map[key] = { name: key, count: 0, values: {} }; order.push(key); measures.forEach(function (m) { map[key].values[m.name] = []; }); }
      map[key].count += 1;
      measures.forEach(function (m) {
        var num = C.toNumber(r[m.index]);
        if (num !== null && isFinite(num)) map[key].values[m.name].push(num);
      });
    });
    var rows = order.map(function (k) {
      var g = map[k];
      var item = { name: k, count: g.count, values: {}, sums: {}, avgs: {} };
      measures.forEach(function (m) {
        var arr = g.values[m.name];
        var sum = arr.reduce(function (a, b) { return a + b; }, 0);
        item.sums[m.name] = sum;
        item.avgs[m.name] = arr.length ? sum / arr.length : null;
        item.values[m.name] = arr.length ? sum : null;
      });
      return item;
    });
    var main = measures[0];
    var total = main ? rows.reduce(function (a, b) { return a + (b.sums[main.name] || 0); }, 0) : 0;
    rows.forEach(function (r) {
      r.share = main && total ? (r.sums[main.name] || 0) / total : null;
    });
    if (main) rows.sort(function (a, b) { return (b.sums[main.name] || 0) - (a.sums[main.name] || 0); });
    else rows.sort(function (a, b) { return b.count - a.count; });
    return { dim: dim, measures: measures, rows: rows, total: total };
  }

  function trendOf(profile, dateCol, measure) {
    if (!dateCol || !measure) return null;
    var buckets = {};
    profile.rows.forEach(function (r) {
      var key = dateKeyOf(dateCol, r[dateCol.index]);
      if (!key) return;
      var num = C.toNumber(r[measure.index]);
      if (num === null || !isFinite(num)) return;
      buckets[key] = (buckets[key] || 0) + num;
    });
    var keys = Object.keys(buckets).sort();
    if (keys.length < 2) return null;
    var latest = keys[keys.length - 1], prev = keys[keys.length - 2];
    var delta = buckets[prev] ? (buckets[latest] - buckets[prev]) / Math.abs(buckets[prev]) : null;
    var series = keys.map(function (k) { return { label: k, value: buckets[k] }; });
    return { latest: { label: latest, value: buckets[latest] }, prev: { label: prev, value: buckets[prev] }, delta: delta, series: series };
  }

  function dateKeyOf(col, v) {
    var t = s(v);
    if (!t) return '';
    if (/^\d{4}[-./]\d{1,2}$/.test(t)) return t.replace(/[./]/g, '-');
    var d = C.parseDate(t);
    if (d) return C.fmtDate(d);
    if (col.type === 'date') return t.slice(0, 10);
    return t;
  }

  /* --------------------------------------------------------------- 분석 본체 */
  function analyze(tables) {
    var profiles = (tables || []).map(profileTable).filter(function (p) { return p.rowCount > 0; });
    if (!profiles.length) return null;
    /* 대표 표: 숫자 열과 행이 가장 많은 표 */
    var main = profiles.slice().sort(function (a, b) {
      var na = a.columns.filter(function (c) { return c.type === 'number' && !c.isId; }).length;
      var nb = b.columns.filter(function (c) { return c.type === 'number' && !c.isId; }).length;
      if (nb !== na) return nb - na;
      return b.rowCount - a.rowCount;
    })[0];
    var dim = pickPrimaryDim(main);
    var measures = pickMeasures(main, 4);
    var dateCol = pickDateCol(main);
    var group = groupBy(main, dim, measures);
    var trend = trendOf(main, dateCol, measures[0]);
    var allRows = profiles.reduce(function (a, p) { return a + p.rowCount; }, 0);

    var insights = buildInsights(main, group, measures, dateCol, trend);
    var others = profiles.filter(function (p) { return p !== main; }).map(function (p) {
      return { name: p.name, rows: p.rowCount, cols: p.columns.length };
    });
    /* 다른 시트도 그대로 읽었다 — 문제가 보이면 함께 알린다 */
    profiles.forEach(function (p, pi) {
      if (p === main) return;
      var probs = [];
      p.columns.forEach(function (c) {
        if (c.type === 'number' && c.negative) probs.push('「' + c.name + '」 음수 ' + c.negative + '건');
        if (c.missing) probs.push('「' + c.name + '」 빈 칸 ' + c.missing + '개');
        if (c.outliers && c.outliers.length) probs.push('「' + c.name + '」 이상치 ' + c.outliers.length + '건');
      });
      var sheetName = String(p.name).split('·').pop().trim();
      insights.push({
        id: 'sheet-' + pi, kind: 'sheet', severity: probs.length ? 'mid' : 'low',
        title: '「' + sheetName + '」 시트 ' + p.rowCount + '행 — ' + (probs.length ? probs.slice(0, 2).join(' · ') : '특이 사항 없음'),
        short: probs.length ? probs.slice(0, 3).join(' · ') : '함께 읽은 다른 시트',
        detail: probs.length
          ? '이 시트에서 확인할 값이 보입니다. 대표 표로 쓰지 않았지만 수치는 그대로 읽었습니다.'
          : '이 시트는 대표 표로 쓰지 않았지만 행·열을 그대로 읽었습니다.',
        compare: null,
        evidence: [{ text: '열: ' + p.columns.slice(0, 6).map(function (c) { return c.name; }).join(' · '), calc: p.columns.length + '열 · ' + p.rowCount + '행' }]
      });
    });
    var kpis = buildKpis(main, group, measures, dateCol, allRows);
    var done = buildDone(main, group, measures, profiles, allRows);
    var stuck = insights.filter(function (x) { return x.kind !== 'ok'; }).map(function (x) { return x.title; });

    return {
      mode: 'generic',
      profiles: profiles,
      tables: profiles.map(function (p) { return { name: p.name, rows: p.rowCount, cols: p.headers.length }; }),
      main: main,
      dim: dim,
      measures: measures,
      dateCol: dateCol,
      group: group,
      trend: trend,
      insights: insights.slice(0, 8),
      others: others,
      kpis: kpis,
      done: done,
      stuck: stuck,
      rows: allRows,
      cols: main.headers.length,
      label: summarizeLabel(main, dim, measures),
      title: titleOf(main, dim, measures)
    };
  }

  function summarizeLabel(main, dim, measures) {
    var parts = [];
    if (dim) parts.push('「' + dim.name + '」 ' + dim.distinct + '가지');
    if (measures.length) parts.push('「' + measures[0].name + '」 등 숫자 ' + measures.length + '개');
    else parts.push('숫자 열 없음');
    return '행 ' + main.rowCount + '개 · ' + parts.join(' · ');
  }

  function titleOf(main, dim, measures) {
    var base = main.name.replace(/\.[^.]+$/, '');
    if (dim && measures.length) return '「' + dim.name + '」별 「' + measures[0].name + '」 분석';
    if (measures.length) return '「' + main.name + '」 ' + measures[0].name + ' 분석';
    return '「' + main.name + '」 표 분석';
  }

  function buildKpis(main, group, measures, dateCol, allRows) {
    var out = [];
    out.push({ label: '읽은 행', value: C.fmtNum(allRows), unit: '행', note: '표 ' + (main ? main.columns.length : 0) + '열 기준' });
    if (measures[0]) {
      var m0 = measures[0];
      out.push({ label: m0.name + ' 합계', value: C.fmtCompact(m0.sum), unit: '', note: '평균 ' + C.fmtCompact(m0.avg) + ' · ' + m0.count + '건' });
    }
    if (measures[1]) {
      out.push({ label: measures[1].name + ' 합계', value: C.fmtCompact(measures[1].sum), unit: '', note: '최대 ' + C.fmtCompact(measures[1].max) });
    }
    if (group && group.rows.length) {
      out.push({ label: '1위 ' + group.dim.name, value: C.truncate(group.rows[0].name, 12), unit: '', note: measures[0] ? C.fmtCompact(group.rows[0].sums[measures[0].name]) + ' · ' + C.fmtPct(group.rows[0].share || 0) : group.rows[0].count + '건' });
    }
    if (dateCol && dateCol.dates && dateCol.dates.length) {
      var raws = [];
      main.rows.forEach(function (r) {
        var v = s(r[dateCol.index]);
        if (v && raws.indexOf(v) < 0) raws.push(v);
      });
      raws.sort();
      var a0 = raws[0], a1 = raws[raws.length - 1];
      var span = a0 === a1 ? a0 : (a0 + ' ~ ' + a1);
      var mSpan = null;
      var m0 = a0.match(/^(\d{4})[-./](\d{1,2})$/), m1 = a1.match(/^(\d{4})[-./](\d{1,2})$/);
      if (m0 && m1 && m0[1] === m1[1]) {
        mSpan = m0[2] + '~' + m1[2] + '월';
        span = mSpan;
      }
      out.push({
        label: '기간',
        value: C.truncate(span, 14),
        unit: '',
        note: dateCol.name + ' ' + dateCol.dates.length + '가지' + (mSpan ? ' · ' + m0[1] + '년' : '')
      });
    } else if (measures.length > 2) {
      out.push({ label: measures[2].name, value: C.fmtCompact(measures[2].sum), unit: '', note: '최소 ' + C.fmtCompact(measures[2].min) });
    }
    return out.slice(0, 5);
  }

  function buildDone(main, group, measures, profiles, allRows) {
    var out = [];
    out.push('표 ' + profiles.length + '개 · 행 ' + C.fmtNum(allRows) + '개를 읽어 열 이름 그대로 집계했습니다');
    if (group && group.rows.length) {
      out.push('「' + group.dim.name + '」 ' + group.rows.length + '가지로 나눠 ' + measures.map(function (m) { return '「' + m.name + '」'; }).join('·') + ' 합계를 계산');
    }
    if (measures.length) {
      out.push('「' + measures[0].name + '」 합계 ' + C.fmtCompact(measures[0].sum) + ' · 평균 ' + C.fmtCompact(measures[0].avg) + ' · 최대 ' + C.fmtCompact(measures[0].max) + ' · 최소 ' + C.fmtCompact(measures[0].min));
    }
    var textCols = main.columns.filter(function (c) { return c.type === 'text'; }).length;
    if (textCols) out.push('글자 열 ' + textCols + '개(항목·분류)를 기준으로 묶어 계산');
    return out.slice(0, 4);
  }

  function buildInsights(main, group, measures, dateCol, trend) {
    var out = [];
    var m0 = measures[0];

    if (group && m0 && group.rows.length >= 2) {
      var top = group.rows[0], bottom = group.rows[group.rows.length - 1];
      var share = top.share || 0;
      var ratio = (bottom.sums[m0.name] ? Math.abs(top.sums[m0.name] / bottom.sums[m0.name]) : null);
      out.push({
        id: 'concentration', kind: 'concentration', severity: share >= 0.5 ? 'high' : share >= 0.3 ? 'mid' : 'low',
        title: '「' + top.name + '」 한 곳이 ' + m0.name + ' ' + C.fmtPct(share, 1) + '를 차지합니다',
        short: group.dim.name + ' ' + group.rows.length + '곳 중 「' + top.name + '」 ' + C.fmtPct(share, 1),
        detail: '「' + top.name + '」 ' + C.fmtCompact(top.sums[m0.name]) + ' (전체 ' + C.fmtCompact(group.total) + '). ' +
          (ratio && ratio >= 2 ? '최하위 「' + bottom.name + '」의 ' + ratio.toFixed(1) + '배입니다.' : '고르게 나뉘어 있습니다.'),
        compare: { a: { label: group.dim.name + ' 전체 ' + m0.name, value: group.total }, b: { label: '1위 ' + top.name, value: top.sums[m0.name] } },
        evidence: [
          { text: '「' + top.name + '」 ' + C.fmtCompact(top.sums[m0.name]) + ' ÷ 전체 ' + C.fmtCompact(group.total) + ' = ' + C.fmtPct(share, 1), calc: '비중' },
          { text: '최하위 「' + bottom.name + '」 ' + C.fmtCompact(bottom.sums[m0.name]) + (ratio ? ' · 1위의 1/' + ratio.toFixed(1) : ''), calc: '최소 그룹' }
        ]
      });
    }

    if (trend && trend.delta !== null) {
      var up = trend.delta >= 0;
      out.push({
        id: 'trend', kind: 'trend', severity: Math.abs(trend.delta) >= 0.2 ? 'high' : 'mid',
        title: '최근 「' + trend.latest.label + '」 ' + m0.name + ' ' + (up ? '+' : '−') + Math.abs(trend.delta * 100).toFixed(1) + '% (' + dateCol.name + ')',
        short: trend.prev.label + ' ' + C.fmtCompact(trend.prev.value) + ' → ' + trend.latest.label + ' ' + C.fmtCompact(trend.latest.value),
        detail: dateCol.name + ' 별로 ' + m0.name + ' 합계를 비교했습니다. ' + (up ? '늘었습니다.' : '줄었습니다.'),
        compare: { a: { label: trend.prev.label, value: trend.prev.value }, b: { label: trend.latest.label, value: trend.latest.value } },
        evidence: [
          { text: trend.prev.label + ' ' + C.fmtCompact(trend.prev.value) + ' → ' + trend.latest.label + ' ' + C.fmtCompact(trend.latest.value), calc: '(최근 − 직전) ÷ 직전 = ' + (trend.delta * 100).toFixed(1) + '%' }
        ]
      });
    }

    var outlierTotal = 0, outlierCols = [];
    measures.forEach(function (m) {
      if (m.outliers && m.outliers.length) { outlierTotal += m.outliers.length; outlierCols.push({ col: m, list: m.outliers }); }
    });
    if (outlierTotal) {
      var first = outlierCols[0];
      var vals = first.list.map(function (o) { return o.value; }).sort(function (a, b) { return b - a; });
      out.push({
        id: 'outlier', kind: 'outlier', severity: outlierTotal >= 5 ? 'high' : 'mid',
        title: '「' + first.col.name + '」 이상치 ' + outlierTotal + '건 — 최대 ' + C.fmtCompact(vals[0]),
        short: (outlierCols.map(function (o) { return o.col.name + ' ' + o.list.length + '건'; }).join(' · ')) + ' (사분위 범위 밖)',
        detail: '다른 값들과 크게 벌어진 값입니다. 입력 오류인지 실제 큰 건인지 확인이 필요합니다.',
        compare: { a: { label: first.col.name + ' 중앙값', value: first.col.median }, b: { label: '최대 이상치', value: vals[0] } },
        evidence: [
          { text: '중앙값 ' + C.fmtCompact(first.col.median) + ' · 최대 ' + C.fmtCompact(vals[0]) + ' · 최소 ' + C.fmtCompact(first.col.min), calc: '사분위(Q1 ' + C.fmtCompact(first.col.q1) + ' ~ Q3 ' + C.fmtCompact(first.col.q3) + ') 밖' }
        ],
        rows: outlierCols
      });
    }

    var missingCols = main.columns.filter(function (c) { return c.missing > 0; });
    if (missingCols.length) {
      var missingTotal = missingCols.reduce(function (a, c) { return a + c.missing; }, 0);
      var pctMissing = main.rowCount ? missingTotal / (main.rowCount * main.columns.length) : 0;
      out.push({
        id: 'missing', kind: 'missing', severity: pctMissing >= 0.1 ? 'high' : 'mid',
        title: '빈 칸 ' + C.fmtNum(missingTotal) + '개 — ' + missingCols.slice(0, 3).map(function (c) { return '「' + c.name + '」 ' + c.missing; }).join(' · '),
        short: '전체 ' + C.fmtPct(pctMissing, 1) + '가 비어 있음',
        detail: '빈 칸이 있는 열은 합계·평균이 실제보다 작아질 수 있습니다.',
        compare: { a: { label: '전체 칸', value: main.rowCount * main.columns.length }, b: { label: '빈 칸', value: missingTotal } },
        evidence: [{ text: missingCols.slice(0, 4).map(function (c) { return c.name + ' ' + c.missing + '칸'; }).join(' · '), calc: '빈 칸 ÷ 전체 칸 = ' + C.fmtPct(pctMissing, 1) }]
      });
    }

    var negCols = main.columns.filter(function (c) { return c.type === 'number' && c.negative > 0; });
    if (negCols.length) {
      var negTotal = negCols.reduce(function (a, c) { return a + c.negative; }, 0);
      out.push({
        id: 'negative', kind: 'negative', severity: 'mid',
        title: '음수 값 ' + C.fmtNum(negTotal) + '건 — ' + negCols.map(function (c) { return '「' + c.name + '」 ' + c.negative; }).join(' · '),
        short: '반품·조정·환불이면 정상, 아니면 입력 오류',
        detail: '음수가 들어간 열은 합계를 줄입니다. 사유가 표시돼 있지 않으면 확인이 필요합니다.',
        compare: { a: { label: negCols[0].name + ' 합계', value: negCols[0].sum }, b: { label: '음수 최소', value: negCols[0].min } },
        evidence: [{ text: '「' + negCols[0].name + '」 음수 ' + negCols[0].negative + '건 · 합계 ' + C.fmtCompact(negCols[0].sum), calc: '0보다 작은 값 세기' }]
      });
    }

    var dupRows = duplicateRows(main);
    if (dupRows > 0) {
      out.push({
        id: 'duplicate', kind: 'duplicate', severity: 'mid',
        title: '완전히 같은 행 ' + C.fmtNum(dupRows) + '건이 겹칩니다',
        short: '같은 값이 두 번 들어가면 합계가 두 배로 잡힙니다',
        detail: '모든 열의 값이 같은 행을 찾았습니다. 집계 전에 지울지 확인해 주세요.',
        compare: { a: { label: '읽은 행', value: main.rowCount }, b: { label: '중복 제외 행', value: main.rowCount - dupRows } },
        evidence: [{ text: main.rowCount + '행 − 중복 ' + dupRows + '행 = ' + (main.rowCount - dupRows) + '행', calc: '중복 행 세기' }]
      });
    }

    var idCols = main.columns.filter(function (c) { return c.isId; });
    if (idCols.length) {
      out.push({
        id: 'id', kind: 'id', severity: 'low',
        title: '「' + idCols[0].name + '」은(는) 값이 모두 달라 합계에서 뺐습니다',
        short: '번호·코드 열은 더해도 의미가 없습니다',
        detail: '이 열은 항목을 구분하는 값이라 집계 대상에서 제외하고, 나머지 숫자 열로 계산했습니다.',
        compare: null,
        evidence: [{ text: '「' + idCols.map(function (c) { return c.name; }).join('·') + '」 ' + main.rowCount + '행 모두 다른 값', calc: '고유값 = 행 수' }]
      });
    }

    if (!measures.length) {
      out.push({
        id: 'notext', kind: 'notext', severity: 'low',
        title: '숫자로 된 열이 없어 항목 목록으로 정리했습니다',
        short: '글자 열 ' + main.columns.filter(function (c) { return c.type === 'text'; }).length + '개만 있습니다',
        detail: '합계·평균 대신 항목별 개수와 분포를 계산했습니다. 숫자 열을 넣으면 자동으로 집계가 붙습니다.',
        compare: null,
        evidence: [{ text: '열: ' + main.headers.slice(0, 6).join(' · '), calc: '' }]
      });
    }

    if (!out.length) {
      out.push({
        id: 'ok', kind: 'ok', severity: 'low',
        title: '표에서 눈에 띄는 이상치는 찾지 못했습니다',
        short: '빈 칸·음수·중복·이상치 없음',
        detail: '모든 값이 고르게 들어 있습니다. 다른 기간 데이터를 올려 비교해 보세요.',
        compare: null,
        evidence: [{ text: main.rowCount + '행 · ' + main.headers.length + '열 검사', calc: '' }]
      });
    }
    return out.slice(0, 6);
  }

  function duplicateRows(profile) {
    var seen = {}, dup = 0;
    profile.rows.forEach(function (r) {
      var key = r.map(function (v) { return s(v); }).join('\u0001');
      if (!key.replace(/\u0001/g, '')) return;
      if (seen[key]) { dup += 1; return; }
      seen[key] = 1;
    });
    return dup;
  }

  ATC.generic = {
    analyze: analyze,
    profileTable: profileTable,
    profileColumn: profileColumn,
    groupBy: groupBy,
    trendOf: trendOf,
    pickPrimaryDim: pickPrimaryDim,
    pickMeasures: pickMeasures
  };
})(window);

/* ==========================================================================
   개선안(A/B)·실행 과제 — 올라온 표의 실제 열 이름으로 만든다
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = global.ATC;
  var C = ATC.core;

  function bizDays(fromIso, days) {
    var d = new Date((fromIso || C.fmtDate(new Date())) + 'T09:00:00');
    if (isNaN(d.getTime())) d = new Date();
    var added = 0;
    while (added < days) {
      d.setDate(d.getDate() + 1);
      if (d.getDay() !== 0 && d.getDay() !== 6) added += 1;
    }
    return C.fmtDate(d);
  }

  function proposalsOf(a, profile, asOf) {
    if (!a) return [];
    var out = [];
    var m0 = a.measures[0];
    var dimName = a.dim ? a.dim.name : '항목';
    var mName = m0 ? m0.name : '값';
    var due = function (n) { return bizDays(asOf, n); };

    a.insights.forEach(function (ins) {
      if (ins.kind === 'concentration') {
        var topName = ins.compare ? ins.compare.b.label.replace('1위 ', '') : '';
        out.push({
          id: 'P' + (out.length + 1), insightId: ins.id, dept: 'general', owner: '담당', ownerName: profile.opsLead || '담당자',
          title: '「' + topName + '」 비중 ' + C.fmtPct((ins.compare ? ins.compare.b.value / (ins.compare.a.value || 1) : 0), 1) + ', 이대로 갈까요?',
          problem: ins.detail,
          loss: null,
          options: [
            {
              id: 'A', name: '상위 ' + dimName + '부터 집중 점검',
              summary: '「' + topName + '」의 ' + mName + ' 내역을 먼저 확인하고, 다른 ' + dimName + '와 무엇이 다른지 비교합니다.',
              impact: { amount: null, label: '상위 ' + dimName + ' 확인', calc: dimName + ' ' + (a.group ? a.group.rows.length : 0) + '곳 중 1위' },
              effort: '담당 1명 · 반나절', when: 'D+2 (' + due(2) + ')', risk: '1위만 보면 나머지의 문제를 놓칠 수 있습니다.',
              steps: [
                { title: '「' + topName + '」 ' + mName + ' 내역 원본 대조', owner: profile.opsLead || '담당자', dueDays: 1, priority: '높음' },
                { title: '상위 3개 ' + dimName + ' 비교표 작성', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '전체 ' + dimName + ' 편차 관리',
              summary: dimName + '별 ' + mName + ' 편차를 표준으로 두고, 평균에서 크게 벗어난 ' + dimName + '를 매주 자동 표시합니다.',
              impact: { amount: null, label: '편차 자동 표시', calc: dimName + ' ' + (a.group ? a.group.rows.length : 0) + '곳' },
              effort: '담당 1명 · 3일', when: 'D+5 (' + due(5) + ')', risk: '규칙을 정하기 전까지는 수작업입니다.',
              steps: [
                { title: dimName + '별 ' + mName + ' 편차 기준(평균 ±20%) 정하기', owner: profile.opsLead || '담당자', dueDays: 3, priority: '보통' },
                { title: '주간 편차 표를 엑셀 대시보드로 고정', owner: profile.opsLead || '담당자', dueDays: 5, priority: '보통' }
              ]
            }
          ],
          recommend: ins.severity === 'high' ? 'A' : 'B',
          reason: ins.severity === 'high'
            ? '한 곳에 몰려 있으면 그 한 곳이 흔들릴 때 전체가 흔들립니다. A로 원인을 먼저 확인하는 편이 빠릅니다.'
            : '비중이 크지 않아 매주 자동으로 보이게 만드는 B가 오래 갑니다.'
        });
      }

      if (ins.kind === 'outlier') {
        var col = ins.rows && ins.rows[0] ? ins.rows[0].col : null;
        out.push({
          id: 'P' + (out.length + 1), insightId: ins.id, dept: 'general', owner: '담당', ownerName: profile.opsLead || '담당자',
          title: '이상치 ' + (ins.rows ? ins.rows.reduce(function (x, r) { return x + r.list.length; }, 0) : 0) + '건, 확인할까요?',
          problem: ins.detail + ' 「' + (col ? col.name : mName) + '」 기준입니다.',
          loss: null,
          options: [
            {
              id: 'A', name: '이상치 원본 대조',
              summary: '사분위 범위를 벗어난 값을 원본 자료와 하나씩 맞춰 봅니다. 입력 오류면 고치고, 실제 큰 건이면 메모를 남깁니다.',
              impact: { amount: null, label: '이상치 확인', calc: (ins.rows ? ins.rows.reduce(function (x, r) { return x + r.list.length; }, 0) : 0) + '건' },
              effort: '담당 1명 · 2시간', when: 'D+1 (' + due(1) + ')', risk: '건수가 많으면 시간이 걸립니다.',
              steps: [
                { title: '「' + (col ? col.name : mName) + '」 이상치 목록 뽑아 원본 대조', owner: profile.opsLead || '담당자', dueDays: 1, priority: '높음' },
                { title: '확인 결과를 비고 열에 기록', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '입력 범위 검증 추가',
              summary: '「' + (col ? col.name : mName) + '」에 허용 범위를 정해, 벗어난 값은 입력 단계에서 표시되도록 엑셀 서식을 겁니다.',
              impact: { amount: null, label: '재발 방지', calc: '입력 규칙' },
              effort: '담당 1명 · 1일', when: 'D+4 (' + due(4) + ')', risk: '이번 이상치는 그대로 남습니다.',
              steps: [
                { title: '「' + (col ? col.name : mName) + '」 허용 범위 결정', owner: profile.opsLead || '담당자', dueDays: 3, priority: '보통' },
                { title: '조건부 서식·데이터 유효성 설정', owner: profile.opsLead || '담당자', dueDays: 4, priority: '보통' }
              ]
            }
          ],
          recommend: 'A',
          reason: '이상치는 이미 들어 있는 값이라, 원본과 맞춰 보기 전에는 집계를 믿기 어렵습니다. A로 먼저 확인하세요.'
        });
      }

      if (ins.kind === 'missing') {
        var missingCols = a.main.columns.filter(function (c) { return c.missing > 0; }).slice(0, 3);
        out.push({
          id: 'P' + (out.length + 1), insightId: ins.id, dept: 'general', owner: '담당', ownerName: profile.opsLead || '담당자',
          title: '빈 칸 ' + C.fmtNum(missingCols.reduce(function (x, c) { return x + c.missing; }, 0)) + '개, 채울까요?',
          problem: ins.detail + ' 빈 칸이 있는 열: ' + missingCols.map(function (c) { return '「' + c.name + '」'; }).join(' · '),
          loss: null,
          options: [
            {
              id: 'A', name: '빈 칸 담당자 확인',
              summary: '비어 있는 칸을 ' + (a.dim ? '「' + a.dim.name + '」' : '행') + ' 기준으로 나눠 담당자에게 채워 달라고 요청합니다.',
              impact: { amount: null, label: '빈 칸 정리', calc: missingCols.map(function (c) { return c.name + ' ' + c.missing; }).join(' · ') },
              effort: '담당자별 확인 · 1~2일', when: 'D+2 (' + due(2) + ')', risk: '담당자가 모르는 값이면 끝까지 비어 있을 수 있습니다.',
              steps: [
                { title: '빈 칸 목록을 담당자별로 나누기', owner: profile.opsLead || '담당자', dueDays: 1, priority: '높음' },
                { title: '회신 받아 원본에 채우기', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '필수 입력 양식으로 교체',
              summary: '「' + missingCols[0].name + '」처럼 꼭 필요한 열을 필수로 지정한 입력 양식을 만들어, 다음부터 빈 칸이 생기지 않게 합니다.',
              impact: { amount: null, label: '재발 방지', calc: '필수 항목 ' + missingCols.length + '개' },
              effort: '담당 1명 · 3일', when: 'D+5 (' + due(5) + ')', risk: '이번 데이터의 빈 칸은 그대로 남습니다.',
              steps: [
                { title: '필수 항목 정하기', owner: profile.opsLead || '담당자', dueDays: 3, priority: '보통' },
                { title: '입력 양식 배포 및 공지', owner: profile.opsLead || '담당자', dueDays: 5, priority: '보통' }
              ]
            }
          ],
          recommend: 'A',
          reason: '빈 칸은 합계를 작게 만듭니다. A로 이번 데이터부터 채우고, B로 다음 입력을 막는 순서가 맞습니다.'
        });
      }

      if (ins.kind === 'trend') {
        var down = a.trend && a.trend.delta < 0;
        out.push({
          id: 'P' + (out.length + 1), insightId: ins.id, dept: 'general', owner: '담당', ownerName: profile.opsLead || '담당자',
          title: '최근 ' + mName + ' ' + (down ? '하락' : '상승') + ' ' + Math.abs((a.trend ? a.trend.delta : 0) * 100).toFixed(1) + '%, 원인 볼까요?',
          problem: ins.detail,
          loss: null,
          options: [
            {
              id: 'A', name: '최근 기간 원인 확인',
              summary: '「' + (a.trend ? a.trend.latest.label : '최근') + '」에 무엇이 달라졌는지 ' + dimName + '별로 나눠 확인합니다.',
              impact: { amount: null, label: '변동 원인 확인', calc: (a.dateCol ? a.dateCol.name : '') + ' 기준' },
              effort: '담당 1명 · 2시간', when: 'D+1 (' + due(1) + ')', risk: '단순 변동이면 원인을 찾지 못할 수 있습니다.',
              steps: [
                { title: dimName + '별 최근 ' + mName + ' 비교표 만들기', owner: profile.opsLead || '담당자', dueDays: 1, priority: '높음' },
                { title: '변동이 큰 ' + dimName + ' 3곳 사유 확인', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: '추세 알림 자동화',
              summary: '같은 표를 다음 달에도 올리면 자동으로 비교해, ' + Math.abs(20) + '% 이상 변동 시 화면에 표시되도록 합니다.',
              impact: { amount: null, label: '자동 비교', calc: '기준 ±20%' },
              effort: '담당 1명 · 1일', when: 'D+4 (' + due(4) + ')', risk: '이번 변동은 직접 보지 않으면 지나갑니다.',
              steps: [
                { title: '월별 파일 이름 규칙 정하기', owner: profile.opsLead || '담당자', dueDays: 3, priority: '보통' },
                { title: '변동 기준(±20%) 정해 화면에 고정', owner: profile.opsLead || '담당자', dueDays: 4, priority: '보통' }
              ]
            }
          ],
          recommend: down ? 'A' : 'B',
          reason: down ? '줄어든 원인을 모르면 다음에도 반복됩니다. A로 먼저 확인하세요.' : '늘어난 것은 좋은 신호입니다. B로 자동 비교를 붙여 계속 보이게 하세요.'
        });
      }

      if (ins.kind === 'negative' || ins.kind === 'duplicate') {
        var neg = ins.kind === 'negative';
        out.push({
          id: 'P' + (out.length + 1), insightId: ins.id, dept: 'general', owner: '담당', ownerName: profile.opsLead || '담당자',
          title: (neg ? '음수 값' : '중복 행') + ' 확인, 오늘 처리할까요?',
          problem: ins.detail,
          loss: null,
          options: [
            {
              id: 'A', name: neg ? '음수 사유 확인' : '중복 행 확인·정리',
              summary: neg ? '음수로 들어간 값이 반품·조정인지 입력 오류인지 확인하고, 사유를 비고 열에 남깁니다.'
                : '모든 열이 같은 행을 찾아 하나만 남기고, 왜 두 번 들어갔는지 확인합니다.',
              impact: { amount: null, label: neg ? '사유 기록' : '중복 제거', calc: (neg ? ins.title : ins.title) },
              effort: '담당 1명 · 1시간', when: 'D+1 (' + due(1) + ')', risk: '실제로 두 번 발생한 건이면 지우면 안 됩니다.',
              steps: [
                { title: neg ? '음수 값 원본 확인 및 사유 기록' : '중복 행 원본 확인', owner: profile.opsLead || '담당자', dueDays: 1, priority: '높음' },
                { title: '확인 후 원본 표 정리', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }
              ]
            },
            {
              id: 'B', name: neg ? '조정 열 분리' : '중복 방지 규칙',
              summary: neg ? '반품·조정 금액을 별도 열로 빼서, 매출 합계와 섞이지 않게 합니다.'
                : '항목을 구분하는 열(예: ' + (a.main.headers[0] || '번호') + ')에 중복 방지 규칙을 넣습니다.',
              impact: { amount: null, label: '재발 방지', calc: '입력 규칙' },
              effort: '담당 1명 · 3일', when: 'D+5 (' + due(5) + ')', risk: '표 구조를 바꾸면 기존 수식도 손봐야 합니다.',
              steps: [
                { title: '열 구조 변경안 정리', owner: profile.opsLead || '담당자', dueDays: 3, priority: '보통' },
                { title: '양식 수정 후 팀 공지', owner: profile.opsLead || '담당자', dueDays: 5, priority: '보통' }
              ]
            }
          ],
          recommend: 'A',
          reason: '이미 들어 있는 값이라 원본 확인이 먼저입니다. A로 정리하고 B로 재발을 막으세요.'
        });
      }
    });

    if (!out.length && a.measures.length) {
      var top = a.group && a.group.rows.length ? a.group.rows[0] : null;
      out.push({
        id: 'P1', insightId: 'summary', dept: 'general', owner: '담당', ownerName: profile.opsLead || '담당자',
        title: '「' + mName + '」 ' + C.fmtCompact(m0.sum) + ' 기준으로 다음 할 일을 정할까요?',
        problem: '표에서 큰 문제는 보이지 않았습니다. 대신 ' + (top ? '「' + top.name + '」이 가장 크고, ' : '') + '합계·평균은 위와 같습니다.',
        loss: null,
        options: [
          {
            id: 'A', name: '이번 주 실적 점검 회의',
            summary: '위 수치를 그대로 회의 자료로 써서, ' + dimName + '별로 다음 주 목표를 정합니다.',
            impact: { amount: null, label: '목표 설정', calc: dimName + '별' },
            effort: '담당 1명 · 1시간', when: 'D+3 (' + due(3) + ')', risk: '목표 근거가 약하면 다음 주에 흐지부지됩니다.',
            steps: [{ title: dimName + '별 목표 초안 작성', owner: profile.opsLead || '담당자', dueDays: 2, priority: '보통' }]
          },
          {
            id: 'B', name: '다음 달 데이터와 비교',
            summary: '같은 양식으로 다음 달 데이터를 올려 자동 비교표를 만듭니다.',
            impact: { amount: null, label: '비교 기준', calc: '월 1회' },
            effort: '담당 1명 · 30분', when: 'D+7 (' + due(7) + ')', risk: '이번 달은 기록만 남습니다.',
            steps: [{ title: '다음 달 파일 양식 고정', owner: profile.opsLead || '담당자', dueDays: 5, priority: '낮음' }]
          }
        ],
        recommend: 'A',
        reason: '지금 있는 숫자로 바로 쓸 수 있는 것이 목표 설정입니다. B는 데이터가 쌓인 뒤에 효과가 큽니다.'
      });
    }
    out.forEach(function (x) { x.gapId = x.insightId; });
    return out.slice(0, 4);
  }

  ATC.generic.proposalsOf = proposalsOf;
  ATC.generic.bizDays = bizDays;
})(window);

/* ==========================================================================
   문서(.txt/.md/.docx) 분석 — 표가 없어도 요약·보고서·PPT·메일을 만든다
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = global.ATC;
  var C = ATC.core;

  var STOP = ('그리고 그러나 하지만 또한 따라서 즉 및 등 것 수 있 하 되 이 그 저 나 너 우리 저희 여러 매우 정말 모두 각 더 가장 많은 있는 없는 위한 대한 통해 대해 에서 으로 하고 합니다 입니다 습니다 있다 없다 이다 아니다 같은 다른 때 경우 내용 관련 부분 정도 다음 이번 지난 오늘 내일 어제 위 아래 먼저 다시 또한 혹은 또는 및 자료 문서 보고서 작성 확인 필요 진행 계획 예정 관련 사항 기본 주요 최종 전체 각각 그것 이것 저것 무엇 어떤 어떻게 왜 언제 어디 누구').split(/\s+/);

  function tokenize(text) {
    var words = String(text || '').toLowerCase().match(/[가-힣]{2,}|[a-z][a-z0-9]{1,}/g) || [];
    var counts = {};
    words.forEach(function (w) {
      if (STOP.indexOf(w) >= 0) return;
      if (w.length < 2) return;
      counts[w] = (counts[w] || 0) + 1;
    });
    return Object.keys(counts).map(function (w) { return { word: w, count: counts[w] }; })
      .sort(function (a, b) { return b.count - a.count || a.word.localeCompare(b.word); });
  }

  function sentencesOf(text) {
    return String(text || '')
      .replace(/\n+/g, ' ')
      .split(/(?<=[.。!?])\s+|(?<=다\.)\s*/)
      .map(function (s) { return s.trim(); })
      .filter(function (s) { return s.length >= 12; });
  }

  function sectionsOf(paragraphs) {
    var out = [];
    var cur = null;
    paragraphs.forEach(function (p) {
      if (p.level) {
        cur = { heading: p.text, level: p.level, paragraphs: [] };
        out.push(cur);
        return;
      }
      if (!cur) { cur = { heading: p.bullet ? '목록' : '본문', level: 2, paragraphs: [] }; out.push(cur); }
      cur.paragraphs.push(p);
    });
    out.forEach(function (sec) {
      var joined = sec.paragraphs.map(function (p) { return p.text; }).join(' ');
      sec.chars = joined.length;
      sec.lead = sec.paragraphs.length ? C.truncate(sec.paragraphs[0].text, 160) : '';
      sec.bullets = sec.paragraphs.filter(function (p) { return p.bullet; }).slice(0, 5).map(function (p) { return C.truncate(p.text, 120); });
    });
    return out;
  }

  function analyze(docs) {
    var list = (docs || []).slice();
    if (!list.length) return null;
    var main = list[0];
    var text = list.map(function (d) { return d.text || ''; }).join('\n\n');
    var paragraphs = [];
    list.forEach(function (d) { paragraphs = paragraphs.concat(d.paragraphs || []); });
    var tables = [];
    list.forEach(function (d) { tables = tables.concat(d.tables || []); });
    var sentences = sentencesOf(text);
    var keywords = tokenize(text).slice(0, 12);
    var sections = sectionsOf(paragraphs);

    /* 핵심 문장: 키워드 빈도 가중치 + 앞쪽 문장 가산 */
    var weight = {};
    keywords.forEach(function (k) { weight[k.word] = k.count; });
    var scored = sentences.map(function (s, i) {
      var t = s.toLowerCase();
      var score = 0;
      Object.keys(weight).forEach(function (w) { if (t.indexOf(w) >= 0) score += weight[w]; });
      score = score / Math.max(8, s.length) * 10 + (i < 5 ? 1.5 : 0);
      return { text: s, score: score };
    }).sort(function (a, b) { return b.score - a.score; });
    var summary = scored.slice(0, 3).map(function (x) { return x.text; });

    var numSentences = sentences.filter(function (s) { return /\d/.test(s); }).length;
    var dateHits = (text.match(/\d{1,4}\s*[년월일]|\d{1,2}\s*\/\s*\d{1,2}|까지|기한|마감/g) || []).length;
    var actionLines = paragraphs.filter(function (p) { return /요청|검토|확인|진행|작성|제출|공유|결정|필요|부탁/.test(p.text); }).slice(0, 6);

    var kpis = [
      { label: '글자 수', value: C.fmtNum(text.replace(/\s/g, '').length), unit: '자', note: '공백 제외' },
      { label: '문단', value: C.fmtNum(paragraphs.length), unit: '개', note: '표 ' + tables.length + '개' },
      { label: '핵심 키워드', value: String(keywords.length), unit: '개', note: keywords.slice(0, 3).map(function (k) { return k.word; }).join(' · ') },
      { label: '기한·일정 표현', value: String(dateHits), unit: '곳', note: '숫자 포함 문장 ' + numSentences + '개' }
    ];

    var done = [];
    done.push('문서 ' + list.length + '개 · 문단 ' + paragraphs.length + '개를 읽었습니다');
    if (keywords.length) done.push('가장 많이 나온 말: ' + keywords.slice(0, 5).map(function (k) { return k.word + '(' + k.count + ')'; }).join(' · '));
    if (sections.length) done.push('소제목 ' + sections.length + '개로 나눠 정리했습니다');

    var insights = [];
    if (keywords.length) {
      insights.push({
        id: 'doc-keyword', kind: 'doc', severity: 'low',
        title: '핵심어: ' + keywords.slice(0, 5).join(' · '),
        short: '문서에서 가장 자주 나온 말',
        detail: '이 문서의 주제는 「' + (keywords[0] ? keywords[0].word : '') + '」 쪽으로 읽힙니다. 요약·보고서의 제목과 첫 문장에 반영했습니다.'
      });
    }
    if (dateHits) {
      insights.push({
        id: 'doc-date', kind: 'doc', severity: 'mid',
        title: '기한·일정 표현 ' + dateHits + '곳 — 일정표로 정리했습니다',
        short: '숫자·날짜가 들어간 문장 ' + numSentences + '개',
        detail: '문서에 적힌 날짜와 기한을 엑셀 「일정」 시트와 Word 「확인 사항」에 옮겼습니다.'
      });
    }
    if (actionLines.length) {
      insights.push({
        id: 'doc-action', kind: 'doc', severity: 'mid',
        title: '확인이 필요한 문장 ' + actionLines.length + '개',
        short: '요청·확인·검토가 들어간 문장',
        detail: '실행 항목으로 옮겨 담았습니다: 「' + C.truncate(actionLines[0].text, 60) + '」'
      });
    }
    if (!insights.length) {
      insights.push({
        id: 'doc-plain', kind: 'doc', severity: 'low',
        title: '표가 없는 글 문서입니다',
        short: '본문 요약과 문서 초안으로 정리했습니다',
        detail: '숫자 표가 없어 집계 대신 문단 요약으로 만들었습니다.'
      });
    }

    return {
      mode: 'doc',
      docs: list,
      main: main,
      text: text,
      paragraphs: paragraphs,
      tables: tables,
      sections: sections,
      keywords: keywords,
      sentences: sentences,
      summary: summary,
      actionLines: actionLines,
      kpis: kpis,
      done: done,
      stuck: insights.filter(function (i) { return i.severity !== 'low'; }).map(function (i) { return i.title; }),
      insights: insights,
      chars: text.replace(/\s/g, '').length,
      title: '「' + String(main.name || '문서').replace(/\.[^.]+$/, '') + '」 문서 요약'
    };
  }

  ATC.docAnalysis = { analyze: analyze, tokenize: tokenize, sentencesOf: sentencesOf };
})(window);

/* 사진만 올라온 경우 — 사진을 문서에 넣고, 사진 정보로 요약을 만든다 */
(function (global) {
  'use strict';
  var ATC = global.ATC;
  var C = ATC.core;

  function analyzeImages(images) {
    var list = (images || []).slice();
    if (!list.length) return null;
    var totalMb = list.reduce(function (a, i) { return a + (i.bytes ? i.bytes.length : 0); }, 0);
    var kpis = [
      { label: '사진', value: String(list.length), unit: '장', note: list.map(function (i) { return i.width + '×' + i.height; }).slice(0, 2).join(' · ') },
      { label: '용량', value: totalMb > 1024 * 1024 ? (totalMb / 1024 / 1024).toFixed(1) : String(Math.max(1, Math.round(totalMb / 1024))), unit: totalMb > 1024 * 1024 ? 'MB' : 'KB', note: '문서에 들어갈 크기' },
      { label: '형식', value: list.map(function (i) { return i.ext.toUpperCase(); }).join('·'), unit: '', note: 'Word·PPT·Excel 공통 삽입' },
      { label: '글자 추출', value: '키 필요', unit: '', note: 'OpenAI 키 연결 시 사진 속 글자 자동 추출' }
    ];
    return {
      mode: 'doc',
      docs: [],
      images: list,
      main: { name: list[0].name },
      text: '',
      paragraphs: [],
      tables: [],
      sections: [],
      keywords: [],
      sentences: [],
      summary: [],
      actionLines: [],
      kpis: kpis,
      done: ['사진 ' + list.length + '장을 읽었습니다 (' + list.map(function (i) { return i.name; }).join(', ') + ')', 'Word·PPT·Excel에 그대로 들어갈 수 있게 준비했습니다'],
      stuck: ['사진 속 글자·표는 자동으로 읽지 않았습니다 (API 키 연결 또는 메모 입력 시 반영)'],
      insights: [{
        id: 'photo', kind: 'doc', severity: 'low',
        title: '사진 ' + list.length + '장 — 문서에 첨부했습니다',
        short: 'Word·PPT·Excel에 사진이 들어갑니다',
        detail: '사진 아래에 메모를 적으면 그 문장이 문서의 설명으로 함께 들어갑니다.'
      }],
      chars: 0,
      title: '사진 ' + list.length + '장 문서화',
      plans: []
    };
  }

  ATC.docAnalysis.analyzeImages = analyzeImages;
})(window);
