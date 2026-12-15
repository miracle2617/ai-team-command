/* ==========================================================================
   AI TEAM COMMAND · dataset.js
   전사 운영 데이터 — 예시 데이터 생성 + 업로드 파일 파싱 + 부서별 지표 집계
   · 창작 금지 원칙: 화면에 쓰는 수치는 모두 여기서 실제로 더하고 나눈 값이다.
   · 지원: .csv / .tsv / .json / .md / .txt / .xlsx
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  /* --------------------------------------------------------------- 필드 정의 */
  var DEPTS = ['marketing', 'sales', 'support', 'finance', 'ops'];

  var DEPT_META = {
    marketing: { key: 'marketing', label: '마케팅', agent: 'MAR-1', role: '부서 팀장', color: '#4F7CFF' },
    sales: { key: 'sales', label: '영업', agent: 'SAL-1', role: '부서 팀장', color: '#2FA36B' },
    support: { key: 'support', label: '고객지원', agent: 'CS-1', role: '부서 팀장', color: '#E4A24A' },
    finance: { key: 'finance', label: '재무·운영', agent: 'FIN-1', role: '부서 팀장', color: '#9A7BEA' },
    ops: { key: 'ops', label: '운영 실행', agent: 'OPS-1', role: '부서 팀장', color: '#58B6C8' }
  };

  var FIELDS = {
    marketing: [
      { key: 'leads', label: '리드', type: 'count', syn: ['리드', 'lead', 'leads', '유입건수', '상담신청', '신규문의', '인바운드건수'] },
      { key: 'mql', label: 'MQL', type: 'count', syn: ['mql', '마케팅적격', '적격리드', '마케팅적격리드'] },
      { key: 'sql', label: 'SQL', type: 'count', syn: ['sql', '영업적격', '영업이관', '영업적격리드'] },
      { key: 'spend', label: '광고 지출', type: 'money', syn: ['지출', '광고비', '비용', 'spend', 'cost', '예산', '마케팅비'] }
    ],
    sales: [
      { key: 'calls', label: '통화', type: 'count', syn: ['통화', '콜', '전화', 'calls', 'call', '아웃바운드', '연락'] },
      { key: 'meetings', label: '미팅', type: 'count', syn: ['미팅', '회의', 'meetings', 'meeting', '상담건수'] },
      { key: 'proposals', label: '제안서', type: 'count', syn: ['제안', '제안서', '견적', 'proposals', 'proposal', '견적서'] },
      { key: 'won', label: '계약', type: 'count', syn: ['계약건수', '계약', '성사', 'won', 'deals', '수주', '체결'] },
      { key: 'wonAmount', label: '계약금액', type: 'money', syn: ['계약금액', '계약액', '수주금액', 'won_amount', 'contract_value', '매출액', '금액'] }
    ],
    support: [
      { key: 'ticketsIn', label: '유입 문의', type: 'count', syn: ['유입문의', '문의', '티켓', 'tickets', 'tickets_in', '인바운드', '접수'] },
      { key: 'resolved', label: '해결', type: 'count', syn: ['해결', '처리완료', '종결', 'resolved', 'closed', '처리'] },
      { key: 'firstResponse', label: '첫 응답(분)', type: 'minutes', syn: ['첫응답', '최초응답', '응답시간', '첫응답시간', 'first_response', 'frt', '응답(분)'] },
      { key: 'csat', label: 'CSAT', type: 'score', syn: ['csat', '만족도', '고객만족도', 'satisfaction', '평점'] }
    ],
    finance: [
      { key: 'invoices', label: '청구 발행', type: 'count', syn: ['청구발행', '청구건수', '청구', 'invoices', 'billed', '발행건수'] },
      { key: 'invoicedAmount', label: '청구금액', type: 'money', syn: ['청구금액', '청구액', 'billed_amount', 'invoice_amount', '세금계산서'] },
      { key: 'collected', label: '수금 완료', type: 'count', syn: ['수금완료', '수금건수', 'collected', 'paid', '입금건수'] },
      { key: 'collectedAmount', label: '수금금액', type: 'money', syn: ['수금금액', '입금액', 'collected_amount', 'paid_amount', '수금액'] },
      { key: 'overdue', label: '미수금', type: 'money', syn: ['미수금', '연체', 'overdue', 'receivable', '미수'] }
    ],
    ops: [
      { key: 'tasksDone', label: '완료 업무', type: 'count', syn: ['완료업무', '처리건수', 'tasks_done', 'done', '완료건수'] },
      { key: 'blocked', label: '지연 업무', type: 'count', syn: ['지연업무', '지연', '막힘', 'blocked', 'delay', '병목', '보류'] },
      { key: 'cycle', label: '평균 처리(시간)', type: 'hours', syn: ['평균처리', '리드타임', 'cycle', '소요시간', '처리시간', 'lead_time'] }
    ]
  };

  var DIM_SYN = {
    channel: ['채널', '경로', '매체', 'channel', 'source', '유입경로'],
    rep: ['담당', '담당자', '영업', 'rep', 'owner', '이름', 'name', '직원'],
    team: ['팀', '부서', 'team', 'dept', '그룹', '조직'],
    campaign: ['캠페인', 'campaign', '광고명']
  };

  var DATE_SYN = ['날짜', '일자', '기준일', 'date', 'day', '일시', '집계일', '거래일'];
  var DEPT_SYN = ['부서', '조직', 'department', 'dept', 'div', '사업부'];

  function norm(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/[\s_\-()[\]]/g, '')
      .toLowerCase();
  }

  function headerScore(header, synList) {
    var h = norm(header);
    if (!h) return 0;
    var best = 0;
    synList.forEach(function (syn) {
      var s = norm(syn);
      if (!s) return;
      if (h === s) best = Math.max(best, 3);
      else if (h.indexOf(s) === 0 || s.indexOf(h) === 0) best = Math.max(best, 2);
      else if (h.indexOf(s) >= 0 || s.indexOf(h) >= 0) best = Math.max(best, 1);
    });
    return best;
  }

  function detectColumn(headers, synList) {
    var best = -1, bestScore = 0;
    headers.forEach(function (h, i) {
      var sc = headerScore(h, synList);
      if (sc > bestScore) { bestScore = sc; best = i; }
    });
    return bestScore >= 2 ? best : -1;
  }

  /* ------------------------------------------------------------- 표 분류 */
  function classify(table) {
    var headers = table.headers || [];
    var scores = {}, matches = {}, strong = {};
    DEPTS.forEach(function (d) {
      scores[d] = 0; matches[d] = 0; strong[d] = 0;
      FIELDS[d].forEach(function (f) {
        var idx = detectColumn(headers, f.syn);
        if (idx >= 0) {
          var sc = headerScore(headers[idx], f.syn);
          scores[d] += sc + 1;
          matches[d] += 1;
          if (sc >= 3) strong[d] += 1;
        }
      });
    });
    /*
     * 부서 데이터로 볼 조건: 그 부서 지표 열이 2개 이상이고,
     * 그중 하나는 이름이 정확히 맞아야 한다.
     * (지점·품목·매출·수량 같은 일반 표를 부서 표로 끌어들이지 않기 위한 기준)
     */
    var role = 'marketing', best = -1;
    DEPTS.forEach(function (d) {
      var qualified = matches[d] >= 2 && strong[d] >= 1;
      var sc = qualified ? scores[d] : 0;
      if (sc > best) { best = sc; role = d; }
    });
    if (best <= 0) role = '';
    return { role: role, scores: scores, matches: matches, confidence: best >= 8 ? 'high' : best >= 5 ? 'mid' : best > 0 ? 'low' : 'none' };
  }

  function buildMapping(table, role) {
    var headers = table.headers || [];
    var map = { role: role, dateCol: detectColumn(headers, DATE_SYN), deptCol: detectColumn(headers, DEPT_SYN), dims: {}, fields: {} };
    var d = DIM_SYN;
    map.dims.channel = detectColumn(headers, d.channel);
    map.dims.rep = detectColumn(headers, d.rep);
    map.dims.team = detectColumn(headers, d.team);
    map.dims.campaign = detectColumn(headers, d.campaign);
    (FIELDS[role] || []).forEach(function (f) {
      map.fields[f.key] = detectColumn(headers, f.syn);
    });
    return map;
  }

  function fieldScore(map) {
    var n = 0, tot = 0;
    Object.keys(map.fields || {}).forEach(function (k) {
      tot += 1;
      if (map.fields[k] >= 0) n += 1;
    });
    return tot ? n / tot : 0;
  }

  /* ------------------------------------------------------- 파일 → 표 변환 */
  function rowObjects(headers, rows) {
    return rows.map(function (r) {
      var o = {};
      headers.forEach(function (h, i) { o[h] = r[i] === undefined ? '' : r[i]; });
      return o;
    });
  }

  function toTable(name, matrix) {
    var rows = matrix.filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });
    if (!rows.length) return null;
    /* 헤더 행: 위쪽 제목·메모 행을 건너뛰고 실제 열 이름 행을 고른다 */
    var headIdx = C.pickHeaderRow(rows, 10);
    var headers = rows[headIdx].map(function (h, i) { return String(h).trim() || ('열' + (i + 1)); });
    /* 중복 헤더 정리 */
    var seen = {};
    headers = headers.map(function (h) {
      if (seen[h]) { seen[h] += 1; return h + ' ' + seen[h]; }
      seen[h] = 1; return h;
    });
    var width = headers.length;
    var body = rows.slice(headIdx + 1).map(function (r) {
      var out = [];
      for (var j = 0; j < width; j++) out.push(r[j] === undefined ? '' : r[j]);
      return out;
    });
    if (!body.length) return null;
    var title = headIdx > 0 ? rows.slice(0, headIdx).map(function (r) {
      return r.filter(function (c) { return String(c).trim() !== ''; }).join(' ');
    }).filter(Boolean).join(' · ') : '';
    return { name: name, headers: headers, rows: body, source: name, title: title, headerRow: headIdx + 1 };
  }

  /** JSON 값 → 표 (중첩 객체는 점 표기로 펼친다) */
  function flattenObject(obj, prefix, out) {
    Object.keys(obj || {}).forEach(function (k) {
      var v = obj[k];
      var key = prefix ? prefix + '.' + k : k;
      if (v && typeof v === 'object' && !Array.isArray(v)) flattenObject(v, key, out);
      else if (Array.isArray(v)) out[key] = v.map(function (x) { return (x && typeof x === 'object') ? JSON.stringify(x) : x; }).join(' | ');
      else out[key] = (v === null || v === undefined) ? '' : v;
    });
    return out;
  }

  function parseTextTables(name, text) {
    var t = String(text || '').replace(/^\uFEFF/, '').trim();
    if (!t) return [];
    var ext = name.split('.').pop().toLowerCase();

    if (ext === 'json') {
      var data;
      try {
        data = JSON.parse(t);
      } catch (e) {
        throw new Error('JSON 을 해석하지 못했습니다 — ' + e.message);
      }
      if (Array.isArray(data)) {
        if (!data.length) return [];
        var sample = data[0];
        if (sample && typeof sample === 'object' && !Array.isArray(sample)) {
          var keys = [];
          data.forEach(function (o) { Object.keys(o || {}).forEach(function (k) { if (keys.indexOf(k) < 0) keys.push(k); }); });
          return [{
            name: name, source: name,
            headers: keys,
            rows: data.map(function (obj) {
              var flat = flattenObject(obj, '', {});
              return keys.map(function (k) { return flat[k] === undefined || flat[k] === null ? '' : flat[k]; });
            })
          }];
        }
        /* 값만 늘어선 배열 → 한 열짜리 표 */
        return [{ name: name, source: name, headers: ['값'], rows: data.map(function (v) { return [v === null || v === undefined ? '' : (typeof v === 'object' ? JSON.stringify(v) : v)]; }) }];
      }
      if (data && typeof data === 'object') {
        var tables = [];
        Object.keys(data).forEach(function (k) {
          var v = data[k];
          if (Array.isArray(v) && v.length) tables = tables.concat(parseTextTables(k + '.json', JSON.stringify(v)));
        });
        if (tables.length) return tables;
        /* 단일 객체 → 한 행짜리 표 */
        var flat1 = flattenObject(data, '', {});
        var ks = Object.keys(flat1);
        if (ks.length) return [{ name: name, source: name, headers: ks, rows: [ks.map(function (k) { return flat1[k]; })] }];
      }
      return [];
    }

    if (ext === 'md') {
      var mdTables = [];
      var blocks = t.split(/\n\s*\n/);
      blocks.forEach(function (block, bi) {
        var lines = block.split('\n').filter(function (l) { return l.indexOf('|') >= 0; });
        if (lines.length >= 2) {
          var matrix = lines
            .filter(function (l) { return !/^\s*\|?[\s:|-]+\|[\s:|-]*$/.test(l); })
            .map(function (l) {
              return l.replace(/^\s*\|/, '').replace(/\|\s*$/, '').split('|').map(function (c) { return c.trim(); });
            });
          var tbl = toTable(name + (bi ? ' #' + (bi + 1) : ''), matrix);
          if (tbl && tbl.headers.length >= 2) mdTables.push(tbl);
        }
      });
      if (mdTables.length) return mdTables;
    }

    var delim = ext === 'tsv' ? '\t' : C.detectDelimiter(t);
    var matrix2 = C.parseDelimited(t, delim);
    /* 글 문서를 표로 착각하지 않는다 — 대부분의 줄이 같은 칸 수여야 표다 */
    if (!looksTabular(matrix2)) return [];
    var table = toTable(name, matrix2);
    if (!table) return [];
    if (table.headers.length < 2 && !isNumericColumn(table)) return [];
    return [table];
  }

  function looksTabular(matrix) {
    if (!matrix || matrix.length < 2) return false;
    var counts = {}, modal = 0, modalN = 0;
    matrix.forEach(function (r) {
      var w = r.length;
      counts[w] = (counts[w] || 0) + 1;
      if (counts[w] > modalN) { modalN = counts[w]; modal = w; }
    });
    if (modal < 2) return false;
    return modalN >= Math.max(2, Math.round(matrix.length * 0.6));
  }

  function isNumericColumn(table) {
    if (table.rows.length < 5) return false;
    var nums = table.rows.filter(function (r) { return C.toNumber(r[0]) !== null; }).length;
    return nums >= table.rows.length * 0.8;
  }

  var IMAGE_EXT = ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp', 'heic', 'heif', 'avif'];

  function looksZipName(files) {
    return !!(files && (ATC.xlsxRead.fileOf(files, 'xl/workbook.xml') || ATC.xlsxRead.fileOf(files, 'word/document.xml') || ATC.xlsxRead.fileOf(files, 'ppt/presentation.xml')));
  }

  function looksPdfName(bytes) {
    return !!(bytes && bytes.length > 5 && String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) === '%PDF');
  }

  /**
   * 업로드 파일 목록 → { tables, docs, images, files, errors }
   * · 표(.xlsx/.csv/.tsv/.json/.md/.txt/.docx 표)는 tables 로
   * · 표가 없는 글 문서(.txt/.md/.docx)는 docs 로
   * · 사진은 images 로 (문서에 그대로 들어간다)
   */
  async function readFiles(files) {
    var list = Array.prototype.slice.call(files || []);
    var result = { tables: [], docs: [], images: [], files: [], errors: [] };

    for (var i = 0; i < list.length; i++) {
      var f = list[i];
      var name = f.name || ('업로드 ' + (i + 1));
      var ext = (name.split('.').pop() || '').toLowerCase();
      var info = { name: name, kind: 'text', encoding: '', size: f.size || 0, ok: true, note: '' };
      try {
        if (ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx') {
          if (!ATC.xlsxRead || !ATC.xlsxRead.supported) throw new Error('.xlsx 를 읽으려면 최신 브라우저가 필요합니다. CSV 로 저장해 올려 주세요.');
          var buf = await f.arrayBuffer();
          var sheets = await ATC.xlsxRead.readXlsx(buf);
          sheets.forEach(function (s) {
            result.tables.push({ name: name + ' · ' + s.name, headers: s.headers, rows: s.rows, source: name, sheet: s.name, title: s.title || '' });
          });
          info.kind = 'xlsx';
          info.note = '시트 ' + sheets.length + '개';
        } else if (ext === 'xls' || ext === 'xlsb') {
          throw new Error('구형 .xls 는 지원하지 않습니다. Excel에서 .xlsx 또는 CSV 로 저장해 올려 주세요.');
        } else if (ext === 'docx' || ext === 'docm') {
          var dbuf = await f.arrayBuffer();
          var doc = await ATC.fileRead.readDocx(dbuf);
          doc.name = name;
          doc.source = name;
          result.docs.push(doc);
          doc.tables.forEach(function (t) {
            result.tables.push({ name: name + ' · ' + t.name, headers: t.headers, rows: t.rows, source: name, fromDoc: true, sheet: t.name, title: t.title || '' });
          });
          info.kind = 'docx';
          info.note = '문단 ' + doc.paragraphs.length + '개 · 표 ' + doc.tables.length + '개';
        } else if (ext === 'pptx' || ext === 'potx' || ext === 'ppsx') {
          var pbuf = await f.arrayBuffer();
          var pptDoc = await ATC.fileRead.readPptx(pbuf);
          pptDoc.name = name;
          pptDoc.source = name;
          result.docs.push(pptDoc);
          pptDoc.tables.forEach(function (t) {
            result.tables.push({ name: name + ' · ' + t.name, headers: t.headers, rows: t.rows, source: name, fromDoc: true, sheet: t.name, title: t.title || '' });
          });
          info.kind = 'pptx';
          info.note = '슬라이드 ' + pptDoc.slides.length + '장 · 표 ' + pptDoc.tables.length + '개';
        } else if (ext === 'ppt') {
          throw new Error('구형 .ppt 는 지원하지 않습니다. PowerPoint에서 .pptx 로 저장해 올려 주세요.');
        } else if (ext === 'pdf') {
          var pdbuf = await f.arrayBuffer();
          try {
            var pdfDoc = await ATC.fileRead.readPdf(pdbuf, name);
            pdfDoc.source = name;
            result.docs.push(pdfDoc);
            info.kind = 'pdf';
            info.note = 'PDF ' + pdfDoc.pageCount + '쪽 · 문단 ' + pdfDoc.paragraphs.length + '개';
          } catch (pdfErr) {
            if (pdfErr.code === 'PDF_SCANNED') {
              info.ok = false;
              info.error = pdfErr.message;
              info.kind = 'pdf';
              result.errors.push({ name: name, message: pdfErr.message, code: 'PDF_SCANNED' });
              result.files.push(info);
              continue;
            }
            throw pdfErr;
          }
        } else if (ext === 'doc') {
          throw new Error('구형 .doc 은 지원하지 않습니다. Word에서 .docx 로 저장해 올려 주세요.');
        } else if (IMAGE_EXT.indexOf(ext) >= 0 || /^image\//.test(f.type || '')) {
          if (!ATC.image) throw new Error('사진을 읽는 기능을 불러오지 못했습니다. 새로 고침 후 다시 시도해 주세요.');
          var img = await ATC.image.fromFile(f);
          result.images.push(img);
          info.kind = 'image';
          info.note = img.width + '×' + img.height + ' 사진';
        } else {
          var buf2 = await f.arrayBuffer();
          var bytes2 = new Uint8Array(buf2);
          /* 확장자가 틀려도 실제 내용으로 판별한다 */
          /* 확장자를 바꿔 올린 사진도 사진으로 읽는다 (PNG·JPG·GIF 서명) */
          if (ATC.image && ATC.fileRead.isImageBytes && ATC.fileRead.isImageBytes(bytes2)) {
            var img2 = await ATC.image.fromBlob(new Blob([bytes2]), name.replace(/\.[^.]+$/, '') + '.jpg');
            result.images.push(img2);
            info.kind = 'image';
            info.note = img2.width + '×' + img2.height + ' 사진';
          } else if (ATC.fileRead.isZip(bytes2)) {
            var zfiles = await ATC.xlsxRead.unzip(bytes2);
            if (ATC.xlsxRead.fileOf(zfiles, 'xl/workbook.xml')) {
              var sheets2 = await ATC.xlsxRead.readXlsx(bytes2);
              sheets2.forEach(function (s) {
                result.tables.push({ name: name + ' · ' + s.name, headers: s.headers, rows: s.rows, source: name, sheet: s.name, title: s.title || '' });
              });
              info.kind = 'xlsx';
            } else if (ATC.xlsxRead.fileOf(zfiles, 'word/document.xml')) {
              var doc2 = await ATC.fileRead.readDocx(bytes2);
              doc2.name = name; doc2.source = name;
              result.docs.push(doc2);
              doc2.tables.forEach(function (t) {
                result.tables.push({ name: name + ' · ' + t.name, headers: t.headers, rows: t.rows, source: name, fromDoc: true, sheet: t.name, title: t.title || '' });
              });
              info.kind = 'docx';
            } else if (ATC.xlsxRead.fileOf(zfiles, 'ppt/presentation.xml')) {
              var ppt2 = await ATC.fileRead.readPptx(bytes2);
              ppt2.name = name; ppt2.source = name;
              result.docs.push(ppt2);
              ppt2.tables.forEach(function (t) {
                result.tables.push({ name: name + ' · ' + t.name, headers: t.headers, rows: t.rows, source: name, fromDoc: true, sheet: t.name, title: t.title || '' });
              });
              info.kind = 'pptx';
              info.note = '슬라이드 ' + ppt2.slides.length + '장';
            } else {
              throw new Error('압축(ZIP) 파일이라 표로 읽을 수 없습니다. Excel·Word·PowerPoint 파일이면 그대로, 표라면 CSV 로 저장해 올려 주세요.');
            }
          } else if (looksPdfName(bytes2)) {
            var pdfDoc2 = await ATC.fileRead.readPdf(bytes2, name);
            pdfDoc2.source = name;
            result.docs.push(pdfDoc2);
            info.kind = 'pdf';
            info.note = 'PDF ' + pdfDoc2.pageCount + '쪽';
          } else if (ATC.fileRead.looksBinary(bytes2)) {
            throw new Error('글자로 읽을 수 없는 파일입니다(사진·압축·실행 파일 등). Excel·Word·CSV·TXT·사진 파일을 올려 주세요.');
          } else {
            var dec = ATC.fileRead.decodeText(bytes2);
            var txt = dec.text;
            info.encoding = dec.encoding;
            if (!txt.trim()) throw new Error('파일 내용이 비어 있습니다.');
            var tables2 = parseTextTables(name, txt);
            if (tables2.length) {
              tables2.forEach(function (t) { result.tables.push(t); });
              info.kind = 'table';
              info.note = '행 ' + tables2.reduce(function (a, t) { return a + t.rows.length; }, 0) + '개';
            } else {
              var docText = ATC.fileRead.textDoc(name, txt);
              docText.source = name;
              docText.name = name;
              result.docs.push(docText);
              info.kind = 'doc';
              info.note = '문단 ' + docText.paragraphs.length + '개';
            }
          }
        }
      } catch (e) {
        info.ok = false;
        info.error = e.message || String(e);
        result.errors.push({ name: name, message: info.error });
      }
      result.files.push(info);
    }
    return result;
  }

  /* ----------------------------------------------------- 표 → 부서별 지표 */
  function sumCol(rows, idx) {
    if (idx === undefined || idx < 0) return { value: 0, n: 0 };
    var total = 0, n = 0;
    rows.forEach(function (r) {
      var v = C.toNumber(r[idx]);
      if (v !== null && isFinite(v)) { total += v; n += 1; }
    });
    return { value: total, n: n };
  }

  function weightedAvg(pairs) {
    var num = 0, den = 0;
    pairs.forEach(function (p) {
      var a = C.toNumber(p[0]), w = C.toNumber(p[1]);
      if (a !== null && w !== null && w > 0) { num += a * w; den += w; }
    });
    return den ? num / den : null;
  }

  function dateKey(v) {
    var s = String(v || '').trim();
    if (!s) return '';
    var d = C.parseDate(s);
    if (d) return C.fmtDate(d);
    return s.slice(0, 10);
  }

  function uniqueDates(rows, idx) {
    var seen = {};
    rows.forEach(function (r) {
      var k = dateKey(r[idx]);
      if (k) seen[k] = 1;
    });
    return Object.keys(seen).sort();
  }

  function groupBy(rows, idx) {
    var map = {}, order = [];
    if (idx === undefined || idx < 0) return [];
    rows.forEach(function (r) {
      var k = String(r[idx] === undefined || r[idx] === null ? '' : r[idx]).trim() || '미지정';
      if (!map[k]) { map[k] = []; order.push(k); }
      map[k].push(r);
    });
    return order.map(function (k) { return { key: k, rows: map[k] }; });
  }

  function metricsForRows(rows, map, prevRows) {
    var out = { fields: {}, prev: {}, coverage: {}, dims: {} };
    var defs = FIELDS[map.role] || [];
    defs.forEach(function (f) {
      var idx = map.fields[f.key];
      if (idx === undefined || idx < 0) { out.coverage[f.key] = false; return; }
      var res = sumCol(rows, idx);
      out.coverage[f.key] = res.n > 0;
      if (f.type === 'minutes' || f.type === 'hours' || f.type === 'score') {
        /* 시간·만족도는 건수 가중 평균 — 건수 열이 있으면 그 열을 가중치로 쓴다 */
        var wIdx = map.fields[map.role === 'support' ? 'ticketsIn' : (map.role === 'ops' ? 'tasksDone' : '')];
        out.fields[f.key] = weightedAvg(rows.map(function (r) { return [r[idx], wIdx >= 0 ? r[wIdx] : 1]; }));
        if (prevRows) out.prev[f.key] = weightedAvg(prevRows.map(function (r) { return [r[idx], wIdx >= 0 ? r[wIdx] : 1]; }));
      } else {
        out.fields[f.key] = res.value;
        if (prevRows) out.prev[f.key] = sumCol(prevRows, idx).value;
      }
    });

    /* 차원(채널/담당/팀)별 분해 */
    var dimKey = map.role === 'marketing' ? 'channel' : map.role === 'sales' ? 'rep' : (map.role === 'support' ? 'channel' : 'team');
    var dimIdx = map.dims[dimKey];
    if (dimIdx === undefined || dimIdx < 0) {
      Object.keys(map.dims).some(function (k) {
        if (map.dims[k] >= 0) { dimKey = k; dimIdx = map.dims[k]; return true; }
        return false;
      });
    }
    if (dimIdx >= 0) {
      out.dimKey = dimKey;
      out.dims[dimKey] = groupBy(rows, dimIdx).map(function (g) {
        var item = { name: g.key };
        defs.forEach(function (f) {
          var idx = map.fields[f.key];
          if (idx !== undefined && idx >= 0) {
            item[f.key] = (f.type === 'minutes' || f.type === 'hours' || f.type === 'score')
              ? weightedAvg(g.rows.map(function (r) { return [r[idx], 1]; }))
              : sumCol(g.rows, idx).value;
          }
        });
        return item;
      });
    }
    return out;
  }

  /**
   * 표 목록 → 부서별 지표.
   * tables: [{name, headers, rows, role?}]  (role 을 지정하면 자동 분류를 덮어쓴다)
   */
  function buildMetrics(tables, opts) {
    opts = opts || {};
    var prepared = [];

    tables.forEach(function (t) {
      var role = t.role || classify(t).role;
      if (!role) return;
      var map = t.map && t.map.role === role ? t.map : buildMapping(t, role);
      /* 부서 열이 있으면 부서별로 쪼갠다 */
      if (map.deptCol >= 0 && !t.noSplit) {
        var groups = groupBy(t.rows, map.deptCol);
        var matched = 0;
        groups.forEach(function (g) {
          var gRole = roleFromText(g.key);
          if (!gRole) return;
          matched += 1;
          var subRows = g.rows.map(function (r) {
            var copy = r.slice();
            copy[map.deptCol] = '';
            return copy;
          });
          prepared.push({ role: gRole, headers: t.headers, rows: subRows, map: Object.assign({}, map, { role: gRole, deptCol: -1 }), source: t.name + ' · ' + g.key });
        });
        if (matched) return;
      }
      prepared.push({ role: role, headers: t.headers, rows: t.rows, map: map, source: t.name });
    });

    var metrics = {};
    DEPTS.forEach(function (d) {
      var candidates = prepared.filter(function (p) { return p.role === d; });
      var m = { fields: {}, prev: {}, coverage: {}, dims: {}, sources: [], rows: 0, latestDate: '', prevDate: '', dates: [] };
      var used = null;
      candidates.forEach(function (c) {
        if (!used || fieldScore(c.map) > fieldScore(used.map)) used = c;
      });
      if (used) {
        var dateIdx = used.map.dateCol;
        var dates = dateIdx >= 0 ? uniqueDates(used.rows, dateIdx) : [];
        var latest = dates.length ? dates[dates.length - 1] : '';
        var prev = dates.length > 1 ? dates[dates.length - 2] : '';
        var latestRows = latest ? used.rows.filter(function (r) { return dateKey(r[dateIdx]) === latest; }) : used.rows;
        var prevRows = prev ? used.rows.filter(function (r) { return dateKey(r[dateIdx]) === prev; }) : null;
        var res = metricsForRows(latestRows, used.map, prevRows);
        m.fields = res.fields;
        m.prev = res.prev;
        m.coverage = res.coverage;
        m.dims = res.dims;
        m.dimKey = res.dimKey;
        m.sources = [used.source];
        m.rows = used.rows.length;
        m.latestDate = latest;
        m.prevDate = prev;
        m.dates = dates;
        m.map = used.map;
        m.headers = used.headers;
        /* 같은 부서의 다른 표에서 이 표에 없는 지표만 보완 */
        candidates.forEach(function (c) {
          if (c === used) return;
          m.sources.push(c.source);
          var map2 = c.map;
          (FIELDS[d] || []).forEach(function (f) {
            if (m.coverage[f.key]) return;
            var idx = map2.fields[f.key];
            if (idx === undefined || idx < 0) return;
            var res2 = sumCol(c.rows, idx);
            if (res2.n) { m.fields[f.key] = res2.value; m.coverage[f.key] = true; }
          });
        });
      }
      metrics[d] = m;
    });

    /* 분석 기준일: 가장 많이 등장한 최신 날짜 */
    var counters = {};
    DEPTS.forEach(function (d) {
      var dt = metrics[d].latestDate;
      if (dt) counters[dt] = (counters[dt] || 0) + 1;
    });
    var asOf = Object.keys(counters).sort().pop() || C.fmtDate(new Date());
    metrics.meta = {
      asOf: asOf,
      asOfLabel: asOf,
      tables: tables.length,
      rows: tables.reduce(function (a, t) { return a + t.rows.length; }, 0),
      coverage: coverageSummary(metrics),
      builtAt: new Date()
    };
    return metrics;
  }

  function roleFromText(text) {
    var t = norm(text);
    if (/마케팅|marketing|광고|그로스|growth/.test(t)) return 'marketing';
    if (/영업|sales|세일즈|영업팀/.test(t)) return 'sales';
    if (/고객|cs|support|상담|서비스/.test(t)) return 'support';
    if (/재무|finance|회계|경영지원|운영팀|ops/.test(t)) return 'finance';
    if (/물류|운영|실행|ops|operation/.test(t)) return 'ops';
    return '';
  }

  function coverageSummary(metrics) {
    var out = {};
    DEPTS.forEach(function (d) {
      var cov = metrics[d].coverage || {};
      var defs = FIELDS[d];
      var have = defs.filter(function (f) { return cov[f.key]; }).length;
      out[d] = { have: have, total: defs.length, pct: have / defs.length, missing: defs.filter(function (f) { return !cov[f.key]; }).map(function (f) { return f.label; }) };
    });
    return out;
  }

  /* --------------------------------------------------------- 예시 데이터 */
  var DATES = ['2026-11-30', '2026-12-01', '2026-12-02', '2026-12-03', '2026-12-04', '2026-12-07', '2026-12-08', '2026-12-09', '2026-12-10', '2026-12-11', '2026-12-14'];
  var FACTOR = [0.82, 0.85, 0.88, 0.90, 0.93, 0.86, 0.89, 0.92, 0.95, 0.91, 1.0];
  var WEEKDAY_KR = ['일', '월', '화', '수', '목', '금', '토'];

  function seeded(seed) {
    var s = seed % 2147483647;
    if (s <= 0) s += 2147483646;
    return function () { s = (s * 16807) % 2147483647; return (s - 1) / 2147483646; };
  }

  var MARKETING_BASE = [
    ['네이버 검색광고', 96, 44, 18, 1450000],
    ['메타 광고', 78, 32, 12, 1100000],
    ['인스타그램', 34, 12, 5, 550000],
    ['블로그·SEO', 22, 16, 7, 250000],
    ['오프라인 세미나', 34, 18, 6, 500000]
  ];
  var SALES_BASE = [
    ['김서연', 24, 10, 7, 6, 29400000],
    ['이민호', 22, 9, 6, 5, 24600000],
    ['박지훈', 21, 8, 5, 4, 18900000],
    ['최유진', 19, 7, 4, 3, 13500000]
  ];
  var SUPPORT_BASE = [
    ['전화', 34, 32, 12, 4.5],
    ['카카오톡', 28, 21, 26, 4.2],
    ['이메일', 22, 14, 88, 3.9],
    ['게시판', 12, 7, 64, 4.0]
  ];
  var OPS_BASE = [
    ['운영팀', 18, 2, 18],
    ['CS운영', 14, 2, 30],
    ['물류', 12, 1, 26],
    ['IT', 14, 1, 30]
  ];
  var FINANCE_LAST = { invoices: 14, invoicedAmount: 63200000, collected: 11, collectedAmount: 58000000, overdue: 21400000 };

  function jitter(rand, v, pct) {
    var f = 1 + (rand() * 2 - 1) * (pct || 0.08);
    return Math.max(0, Math.round(v * f));
  }

  function sampleTables() {
    var rand = seeded(20261214);
    var marketing = [], sales = [], support = [], finance = [], ops = [];

    DATES.forEach(function (date, di) {
      var f = FACTOR[di];
      MARKETING_BASE.forEach(function (b) {
        var leads = jitter(rand, b[1] * f, 0.07);
        marketing.push([date, b[0], jitter(rand, b[4] * f, 0.05), leads, jitter(rand, b[2] * f, 0.06), jitter(rand, b[3] * f, 0.08)]);
      });
      SALES_BASE.forEach(function (b) {
        var won = Math.max(0, Math.round(b[4] * f + (rand() - 0.5) * 1.6));
        sales.push([date, b[0], jitter(rand, b[1] * f, 0.06), jitter(rand, b[2] * f, 0.08), jitter(rand, b[3] * f, 0.08), won, won * (4600000 + Math.round(rand() * 5) * 100000)]);
      });
      SUPPORT_BASE.forEach(function (b) {
        support.push([date, b[0], jitter(rand, b[1] * f, 0.06), jitter(rand, b[2] * f, 0.07), Math.round(b[3] * (1.9 - f) * 10) / 10, Math.round(b[4] * 10) / 10]);
      });
      OPS_BASE.forEach(function (b) {
        ops.push([date, b[0], jitter(rand, b[1] * f, 0.05), Math.max(0, Math.round(b[2] * (1.7 - f) + (rand() - 0.5) * 1.4)), Math.round(b[3] * (1.6 - f * 0.6))]);
      });
      finance.push([date, FINANCE_LAST.invoices, FINANCE_LAST.invoicedAmount, FINANCE_LAST.collected, FINANCE_LAST.collectedAmount, FINANCE_LAST.overdue + (DATES.length - di) * 900000]);
    });

    /* 마지막 날은 화면에 보이는 갭이 정확히 재현되도록 고정값으로 덮는다 */
    var last = DATES[DATES.length - 1];
    marketing = marketing.filter(function (r) { return r[0] !== last; });
    MARKETING_BASE.forEach(function (b) { marketing.push([last, b[0], b[4], b[1], b[2], b[3]]); });
    sales = sales.filter(function (r) { return r[0] !== last; });
    SALES_BASE.forEach(function (b) { sales.push([last, b[0], b[1], b[2], b[3], b[4], b[5]]); });
    support = support.filter(function (r) { return r[0] !== last; });
    SUPPORT_BASE.forEach(function (b) { support.push([last, b[0], b[1], b[2], b[3], b[4]]); });
    ops = ops.filter(function (r) { return r[0] !== last; });
    OPS_BASE.forEach(function (b) { ops.push([last, b[0], b[1], b[2], b[3]]); });
    finance = finance.filter(function (r) { return r[0] !== last; });
    finance.push([last, FINANCE_LAST.invoices, FINANCE_LAST.invoicedAmount, FINANCE_LAST.collected, FINANCE_LAST.collectedAmount, FINANCE_LAST.overdue]);

    var byDate = function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0; };

    return [
      { name: '마케팅 일일 성과.csv', headers: ['날짜', '채널', '지출', '리드', 'MQL', 'SQL'], rows: marketing.sort(byDate), role: 'marketing' },
      { name: '영업 일일 성과.csv', headers: ['날짜', '담당', '통화', '미팅', '제안서', '계약건수', '계약금액'], rows: sales.sort(byDate), role: 'sales' },
      { name: '고객지원 일일 성과.csv', headers: ['날짜', '채널', '유입문의', '해결', '첫응답(분)', 'CSAT'], rows: support.sort(byDate), role: 'support' },
      { name: '재무 일일 성과.csv', headers: ['날짜', '청구발행', '청구금액', '수금완료', '수금금액', '미수금'], rows: finance.sort(byDate), role: 'finance' },
      { name: '운영 일일 성과.csv', headers: ['날짜', '팀', '완료업무', '지연업무', '평균처리(시간)'], rows: ops.sort(byDate), role: 'ops' }
    ];
  }

  function toCsv(table) {
    var lines = [table.headers.join(',')];
    table.rows.forEach(function (r) {
      lines.push(r.map(function (v) {
        var s = String(v === null || v === undefined ? '' : v);
        return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
      }).join(','));
    });
    return lines.join('\n');
  }

  ATC.dataset = {
    DEPTS: DEPTS,
    DEPT_META: DEPT_META,
    FIELDS: FIELDS,
    DATES: DATES,
    WEEKDAY_KR: WEEKDAY_KR,
    sampleTables: sampleTables,
    toCsv: toCsv,
    readFiles: readFiles,
    parseTextTables: parseTextTables,
    classify: classify,
    buildMapping: buildMapping,
    buildMetrics: buildMetrics,
    fieldScore: fieldScore,
    dateKey: dateKey,
    roleFromText: roleFromText,
    norm: norm
  };
})(window);
