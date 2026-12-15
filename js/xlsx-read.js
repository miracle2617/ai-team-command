/* ==========================================================================
   AI TEAM COMMAND · xlsx-read.js
   브라우저에서 .xlsx 를 직접 읽는다 — ZIP(deflate) 해제 + 시트 XML 파싱
   · DecompressionStream('deflate-raw') 사용 (Chrome 80+ / Safari 16.4+ / Edge)
   · 공유문자열·인라인문자열·수식 결과·날짜 서식(serial) 처리
   · 지원하지 않는 브라우저에서는 명확히 실패를 알린다 (거짓 파싱 없음)
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;

  function u16(dv, o) { return dv.getUint16(o, true); }
  function u32(dv, o) { return dv.getUint32(o, true); }

  /* --------------------------------------------------------------- unzip */
  async function inflateRaw(bytes) {
    if (typeof global.DecompressionStream !== 'function') {
      throw new Error('이 브라우저는 압축 해제(DecompressionStream)를 지원하지 않습니다. CSV로 저장해 올려 주세요.');
    }
    var ds = new global.DecompressionStream('deflate-raw');
    var stream = new Blob([bytes]).stream().pipeThrough(ds);
    var buf = await new Response(stream).arrayBuffer();
    return new Uint8Array(buf);
  }

  async function unzip(buffer) {
    var bytes = new Uint8Array(buffer);
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    /* EOCD 찾기 (마지막 66KB) */
    var eocd = -1;
    var min = Math.max(0, bytes.length - 66000);
    for (var i = bytes.length - 22; i >= min; i--) {
      if (u32(dv, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('ZIP 구조를 찾지 못했습니다(.xlsx 파일이 맞는지 확인).');
    var count = u16(dv, eocd + 10);
    var cdOffset = u32(dv, eocd + 16);
    var files = {};
    var p = cdOffset;
    for (var n = 0; n < count; n++) {
      if (u32(dv, p) !== 0x02014b50) break;
      var method = u16(dv, p + 10);
      var compSize = u32(dv, p + 20);
      var nameLen = u16(dv, p + 28);
      var extraLen = u16(dv, p + 30);
      var commentLen = u16(dv, p + 32);
      var localOff = u32(dv, p + 42);
      var name = new TextDecoder('utf-8').decode(bytes.subarray(p + 46, p + 46 + nameLen));
      if (u32(dv, localOff) === 0x04034b50) {
        var lNameLen = u16(dv, localOff + 26);
        var lExtraLen = u16(dv, localOff + 28);
        var dataStart = localOff + 30 + lNameLen + lExtraLen;
        var raw = bytes.subarray(dataStart, dataStart + compSize);
        if (method === 0) files[name] = raw;
        else if (method === 8) files[name] = await inflateRaw(raw);
      }
      p += 46 + nameLen + extraLen + commentLen;
    }
    return files;
  }

  /* ------------------------------------------------------------- parsing */
  function text(bytes) {
    return new TextDecoder('utf-8').decode(bytes || new Uint8Array());
  }
  function parseXml(str) {
    return new DOMParser().parseFromString(str, 'application/xml');
  }
  function tag(node, name) {
    return node.getElementsByTagName(name);
  }
  function colIndex(ref) {
    var m = String(ref || '').match(/^([A-Z]+)/);
    if (!m) return 0;
    var s = m[1], n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return n - 1;
  }

  function sharedStrings(files) {
    var part = files['xl/sharedStrings.xml'];
    if (!part) return [];
    var doc = parseXml(text(part));
    var sis = doc.getElementsByTagName('si');
    var out = [];
    for (var i = 0; i < sis.length; i++) {
      var ts = sis[i].getElementsByTagName('t');
      var s = '';
      for (var j = 0; j < ts.length; j++) s += ts[j].textContent;
      out.push(s);
    }
    return out;
  }

  function dateStyles(files) {
    var part = files['xl/styles.xml'];
    if (!part) return {};
    var doc = parseXml(text(part));
    var fmts = {};
    var numFmts = tag(doc, 'numFmt');
    for (var i = 0; i < numFmts.length; i++) {
      fmts[numFmts[i].getAttribute('numFmtId')] = numFmts[i].getAttribute('formatCode') || '';
    }
    var builtinDate = { '14': 1, '15': 1, '16': 1, '17': 1, '18': 1, '19': 1, '20': 1, '21': 1, '22': 1, '45': 1, '46': 1, '47': 1 };
    var xfDoc = tag(doc, 'cellXfs')[0];
    var map = {};
    if (!xfDoc) return map;
    var xfs = tag(xfDoc, 'xf');
    for (var k = 0; k < xfs.length; k++) {
      var id = xfs[k].getAttribute('numFmtId') || '0';
      var code = fmts[id] || '';
      var isDate = builtinDate[id] || /(y{2,}|d{1,2}|m{1,2})[^\w]*$/.test(code) && /[ymd]/i.test(code.replace(/"[^"]*"/g, ''));
      if (/[ymd]/i.test(code) && !/[#0]/.test(code)) isDate = true;
      map[String(k)] = !!isDate;
    }
    return map;
  }

  function serialToDate(n) {
    var ms = Math.round((n - 25569) * 86400 * 1000);
    var d = new Date(ms);
    if (isNaN(d.getTime())) return null;
    return d;
  }

  function sheetTable(doc, sst, dateMap, name) {
    var rows = [];
    var trs = doc.getElementsByTagName('row');
    for (var r = 0; r < trs.length; r++) {
      var cells = trs[r].getElementsByTagName('c');
      var arr = [];
      for (var c = 0; c < cells.length; c++) {
        var cell = cells[c];
        var idx = colIndex(cell.getAttribute('r'));
        var t = cell.getAttribute('t');
        var vNode = cell.getElementsByTagName('v')[0];
        var val = '';
        if (t === 's') {
          val = sst[Number(vNode && vNode.textContent)] || '';
        } else if (t === 'inlineStr') {
          var isNode = cell.getElementsByTagName('t')[0];
          val = isNode ? isNode.textContent : '';
        } else if (t === 'str' || t === 'b') {
          val = vNode ? vNode.textContent : '';
        } else if (vNode) {
          var num = Number(vNode.textContent);
          if (isFinite(num)) {
            var sIdx = cell.getAttribute('s');
            if (sIdx && dateMap[sIdx] && num > 20000 && num < 80000) {
              var d = serialToDate(num);
              val = d ? C.fmtDate(d) : String(num);
            } else {
              val = num;
            }
          } else val = vNode.textContent;
        }
        while (arr.length < idx) arr.push('');
        arr[idx] = val;
      }
      if (arr.some(function (x) { return String(x).trim() !== ''; })) rows.push(arr);
    }
    if (!rows.length) return null;

    /* 헤더 행: 앞 10행 중 채워진 칸이 가장 많은 행 */
    var headIdx = 0, best = -1;
    for (var i = 0; i < Math.min(10, rows.length); i++) {
      var filled = rows[i].filter(function (x) { return String(x).trim() !== ''; }).length;
      if (filled > best) { best = filled; headIdx = i; }
    }
    var headers = rows[headIdx].map(function (h, i) { return String(h).trim() || ('열' + (i + 1)); });
    var width = headers.length;
    var body = rows.slice(headIdx + 1).map(function (row) {
      var out = [];
      for (var i = 0; i < width; i++) out.push(row[i] === undefined ? '' : row[i]);
      return out;
    }).filter(function (row) { return row.some(function (x) { return String(x).trim() !== ''; }); });

    return { name: name, headers: headers, rows: body };
  }

  /** ArrayBuffer → [{name, headers, rows}] */
  async function readXlsx(buffer) {
    var files = await unzip(buffer);
    var wb = files['xl/workbook.xml'];
    if (!wb) throw new Error('.xlsx 안에서 workbook.xml 을 찾지 못했습니다.');
    var sst = sharedStrings(files);
    var dateMap = dateStyles(files);
    var doc = parseXml(text(wb));
    var sheets = tag(doc, 'sheet');
    var relDoc = files['xl/_rels/workbook.xml.rels'] ? parseXml(text(files['xl/_rels/workbook.xml.rels'])) : null;
    var relMap = {};
    if (relDoc) {
      var rels = tag(relDoc, 'Relationship');
      for (var i = 0; i < rels.length; i++) relMap[rels[i].getAttribute('Id')] = rels[i].getAttribute('Target');
    }
    var out = [];
    for (var s = 0; s < sheets.length; s++) {
      var rid = (sheets[s].getAttribute('r:id') || sheets[s].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
      var target = relMap[rid] || ('worksheets/sheet' + (s + 1) + '.xml');
      var path = 'xl/' + String(target).replace(/^\/?xl\//, '').replace(/^\.\//, '');
      if (!files[path]) continue;
      var table = sheetTable(parseXml(text(files[path])), sst, dateMap, sheets[s].getAttribute('name') || ('시트' + (s + 1)));
      if (table && table.rows.length) out.push(table);
    }
    if (!out.length) throw new Error('읽을 수 있는 데이터 행이 없습니다.');
    return out;
  }

  function tableToTsv(table) {
    var lines = [table.headers.join('\t')];
    table.rows.forEach(function (r) { lines.push(r.join('\t')); });
    return lines.join('\n');
  }

  ATC.xlsxRead = { readXlsx: readXlsx, tableToTsv: tableToTsv, supported: typeof global.DecompressionStream === 'function' };
})(window);
