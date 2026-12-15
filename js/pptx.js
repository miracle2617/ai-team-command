/* ==========================================================================
   AI TEAM COMMAND · pptx.js
   의존성 없는 PowerPoint(.pptx) 빌더 — 16:9 와이드, 대기업 보고서 스타일
   · 딥 네이비 + 블루 포인트, 상단 헤더 바 · Action Title · 페이지 번호/푸터
   · KPI 카드 · 네이티브 표(헤더 진한 음영 + 교차 음영) · A/B 비교 · 실행 로드맵
   · ISO/IEC 29500 준수: algn="ctr", 6자리 srgbClr, 빈 텍스트상자의 a:p 보장
   ========================================================================== */
(function (global) {
  'use strict';
  var ATC = (global.ATC = global.ATC || {});
  var C = ATC.core;
  var esc = C.escXml;

  var EMU = 914400;
  var SW = 12192000;
  var SH = 6858000;
  function inch(v) { return Math.round(v * EMU); }

  /* 슬라이드마다 도형 id 를 1부터 다시 매긴다 (중복 id 는 PowerPoint 복구 팝업의 원인) */
  var SID = 1;
  function nid() { SID += 1; return SID; }

  var NAVY = '0E1A2C';
  var NAVY2 = '17293F';
  var INK = '111827';
  var BODY = '334155';
  var MUTED = '64748B';
  var LINE = 'E2E8F0';
  var SOFT = 'F5F7FB';
  var POINT = '2F5BD7';
  var POINT_DARK = '1E3E9E';
  var POINT_LIGHT = '9DB4F0';
  var WARN = 'B45309';
  var DANGER = 'B42318';
  var PAPER = 'FFFFFF';
  var GOLD = 'A9812F';

  function hex(v, fb) {
    var s = String(v === null || v === undefined ? '' : v).trim().replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{8}$/.test(s)) s = s.slice(2);
    if (/^[0-9A-F]{3}$/.test(s)) s = s.split('').map(function (c) { return c + c; }).join('');
    return /^[0-9A-F]{6}$/.test(s) ? s : (fb || '000000');
  }
  function algnOf(v) {
    var s = String(v || '').toLowerCase();
    if (s === 'c' || s === 'center' || s === 'ctr') return 'ctr';
    if (s === 'r' || s === 'right') return 'r';
    if (s === 'just' || s === 'justify') return 'just';
    return 'l';
  }

  function run(text, o) {
    o = o || {};
    return '<a:r><a:rPr lang="ko-KR" sz="' + Math.round((o.size || 10) * 100) + '"' +
      (o.bold ? ' b="1"' : '') + ' dirty="0">' +
      '<a:solidFill><a:srgbClr val="' + hex(o.color, INK) + '"/></a:solidFill>' +
      '<a:latin typeface="Segoe UI"/><a:ea typeface="맑은 고딕"/>' +
      '</a:rPr><a:t>' + esc(text) + '</a:t></a:r>';
  }

  function para(text, o) {
    o = o || {};
    var ppr = '<a:pPr algn="' + algnOf(o.align) + '">' +
      '<a:lnSpc><a:spcPct val="' + Math.round((o.line || 1.18) * 100000) + '"/></a:lnSpc>' +
      '<a:spcBef><a:spcPts val="' + Math.round((o.before || 0) * 100) + '"/></a:spcBef>' +
      '<a:spcAft><a:spcPts val="' + Math.round((o.after === undefined ? 2 : o.after) * 100) + '"/></a:spcAft>' +
      '<a:buNone/></a:pPr>';
    var inner = Array.isArray(text) ? text.map(function (piece) {
      return typeof piece === 'string' ? run(piece, o) : run(piece.text, Object.assign({}, o, piece));
    }).join('') : run(text, o);
    return '<a:p>' + ppr + inner + '</a:p>';
  }

  function textBox(id, x, y, w, h, paras, o) {
    o = o || {};
    var body = Array.isArray(paras) ? paras.join('') : para(paras, o);
    if (!body) body = '<a:p><a:endParaRPr lang="ko-KR"/></a:p>';
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="TextBox ' + id + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      (o.fill ? '<a:solidFill><a:srgbClr val="' + hex(o.fill) + '"/></a:solidFill>' : '<a:noFill/>') +
      '<a:ln>' + (o.line ? '<a:solidFill><a:srgbClr val="' + hex(o.line) + '"/></a:solidFill>' : '<a:noFill/>') + '</a:ln>' +
      '</p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" anchor="' + (o.anchor || 't') + '" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr>' +
      '<a:lstStyle/>' + body + '</p:txBody></p:sp>';
  }

  function rect(id, x, y, w, h, fill, radius) {
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="Rect ' + id + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="' + (radius ? 'roundRect' : 'rect') + '"><a:avLst>' +
      (radius ? '<a:gd name="adj" fmla="val ' + Math.round(radius * 100000) + '"/>' : '') + '</a:avLst></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="' + hex(fill) + '"/></a:solidFill>' +
      '<a:ln><a:noFill/></a:ln></p:spPr>' +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>';
  }

  function line(id, x, y, w, h, color) {
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="Line ' + id + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="' + hex(color) + '"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>' +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>';
  }

  /** 표 — 헤더 진한 음영 + 행 교차 음영, 셀 여백·줄바꿈 안전 */
  function tableShape(id, x, y, w, rows, o) {
    o = o || {};
    var nCols = Math.max.apply(null, rows.map(function (r) { return r.length; }));
    var weights = o.weights && o.weights.length === nCols ? o.weights : new Array(nCols).fill(1);
    var sum = weights.reduce(function (a, b) { return a + b; }, 0);
    var cols = weights.map(function (wt) { return Math.round((wt / sum) * w); });
    var headH = inch(o.headH || 0.36);
    var rowH = inch(o.rowH || 0.3);
    var h = headH + rowH * Math.max(0, rows.length - 1);

    var trs = rows.map(function (row, ri) {
      var isHead = ri === 0 && o.header !== false;
      var cells = [];
      for (var ci = 0; ci < nCols; ci++) {
        var val = row[ci] === undefined || row[ci] === null ? '' : String(row[ci]);
        var align = isHead ? (ci === 0 ? 'l' : 'r') : (o.aligns && o.aligns[ci] ? o.aligns[ci] : (ci === 0 ? 'l' : 'r'));
        cells.push('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' +
          '<a:p><a:pPr algn="' + algnOf(align) + '"><a:buNone/></a:pPr>' +
          run(val, { size: isHead ? (o.headSize || 8.5) : (o.size || 9), bold: isHead, color: isHead ? PAPER : INK }) + '</a:p></a:txBody>' +
          '<a:tcPr marL="' + inch(0.09) + '" marR="' + inch(0.09) + '" marT="' + inch(0.035) + '" marB="' + inch(0.035) + '" anchor="ctr">' +
          '<a:lnB w="6350"><a:solidFill><a:srgbClr val="' + (isHead ? POINT : LINE) + '"/></a:solidFill></a:lnB>' +
          '<a:solidFill><a:srgbClr val="' + (isHead ? NAVY2 : (ri % 2 === 0 ? PAPER : SOFT)) + '"/></a:solidFill>' +
          '</a:tcPr></a:tc>');
      }
      return '<a:tr h="' + (isHead ? headH : rowH) + '">' + cells.join('') + '</a:tr>';
    }).join('');

    return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="Table ' + id + '"/>' +
      '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
      '<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>' +
      cols.map(function (cw) { return '<a:gridCol w="' + cw + '"/>'; }).join('') +
      '</a:tblGrid>' + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  }

  function slideXml(shapes, bg) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:cSld>' + (bg ? '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + hex(bg) + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' : '') +
      '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      shapes.join('') + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  }

  /* ------------------------------------------------------------ theme/part */
  var THEME = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AI Team Command">' +
    '<a:themeElements><a:clrScheme name="AI Team Command">' +
    '<a:dk1><a:srgbClr val="0E1A2C"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="17293F"/></a:dk2><a:lt2><a:srgbClr val="F5F7FB"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="2F5BD7"/></a:accent1><a:accent2><a:srgbClr val="9DB4F0"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="334155"/></a:accent3><a:accent4><a:srgbClr val="E2E8F0"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="A9812F"/></a:accent5><a:accent6><a:srgbClr val="64748B"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="2F5BD7"/></a:hlink><a:folHlink><a:srgbClr val="64748B"/></a:folHlink>' +
    '</a:clrScheme>' +
    '<a:fontScheme name="AI Team Command"><a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="AI Team Command">' +
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
    '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>' +
    '<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements>' +
    '<a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';

  var MASTER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '</p:spTree></p:cSld>' +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" ' +
    'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="2800" b="1"/></a:lvl1pPr></p:titleStyle>' +
    '<p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="1400"/></a:lvl1pPr></p:bodyStyle>' +
    '<p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>';

  var LAYOUT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">' +
    '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';

  var PRES_PROPS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>';

  var VIEW_PROPS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>' +
    '<p:gridSpacing cx="72008" cy="72008"/></p:viewPr>';

  /* ------------------------------------------------------------- helpers */
  function fitSize(text, base, maxLen) {
    var n = String(text || '').length;
    if (n > maxLen) return Math.max(11, base - 5);
    if (n > maxLen * 0.75) return Math.max(12, base - 3);
    if (n > maxLen * 0.55) return Math.max(13, base - 1.5);
    return base;
  }

  function slideHeader(eyebrow, title, page, total, footerText) {
    var s = [];
    /* 상단 헤더 바 */
    s.push(rect(nid(), 0, 0, SW, inch(0.82), PAPER));
    s.push(rect(nid(), 0, 0, SW, inch(0.06), POINT));
    s.push(textBox(nid(), inch(0.62), inch(0.24), inch(6.4), inch(0.22),
      [para('AI TEAM COMMAND  ·  ' + eyebrow, { size: 8.5, color: POINT, bold: true })], {}));
    s.push(textBox(nid(), inch(10.3), inch(0.24), inch(2.45), inch(0.22),
      [para(page + ' / ' + total, { size: 8.5, color: MUTED, align: 'r' })], {}));
    var tSize = fitSize(title, 22, 62);
    s.push(textBox(nid(), inch(0.62), inch(0.98), inch(12.1), inch(0.72),
      [para(title, { size: tSize, color: INK, bold: true, line: 1.1 })], {}));
    s.push(line(nid(), inch(0.62), inch(1.76), inch(12.1), inch(0.012), LINE));
    /* 푸터 */
    s.push(line(nid(), inch(0.62), inch(6.92), inch(12.1), inch(0.008), LINE));
    s.push(textBox(nid(), inch(0.62), inch(7.0), inch(8.6), inch(0.22),
      [para(footerText || 'AI TEAM COMMAND · 12 AI 에이전트 전사 운영 점검', { size: 7.5, color: MUTED })], {}));
    return s;
  }

  /* ------------------------------------------------------------- slides */
  function coverSlide(deck, page, total) {
    var s = [];
    s.push(rect(nid(), 0, 0, SW, SH, NAVY));
    s.push(rect(nid(), 0, 0, inch(0.16), SH, POINT));
    s.push(rect(nid(), inch(0.16), 0, inch(0.05), SH, GOLD));
    s.push(textBox(nid(), inch(0.95), inch(0.9), inch(8), inch(0.26),
      [para('AI TEAM COMMAND  ·  ' + (deck.typeLabel || '경영 브리핑'), { size: 9.5, color: POINT_LIGHT, bold: true })], {}));
    var titleSize = fitSize(deck.title, 40, 34);
    s.push(textBox(nid(), inch(0.95), inch(1.75), inch(10.6), inch(2.2),
      [para(deck.title || '전사 운영 점검', { size: titleSize, color: PAPER, bold: true, line: 1.06 })], {}));
    s.push(rect(nid(), inch(0.95), inch(4.05), inch(1.0), inch(0.05), GOLD));
    s.push(textBox(nid(), inch(0.95), inch(4.35), inch(9.4), inch(0.9),
      [para(deck.subtitle || '', { size: 13, color: 'C7D2E4', line: 1.4 })], {}));
    var meta = [
      ['작성', (deck.meta && deck.meta.author) || ''],
      ['기준일', deck.date || ''],
      ['데이터', deck.sourceLabel || '스마트 엔진']
    ];
    meta.forEach(function (m, i) {
      s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.15), inch(2.6), inch(0.22),
        [para(m[0], { size: 7.5, color: '7E8FA6', bold: true })], {}));
      s.push(textBox(nid(), inch(0.95 + i * 3.0), inch(6.4), inch(2.8), inch(0.3),
        [para(m[1], { size: 10, color: 'E6ECF5' })], {}));
    });
    s.push(textBox(nid(), inch(11.2), inch(0.62), inch(1.5), inch(0.7),
      [para('01', { size: 34, color: '25374F', bold: true, align: 'r' })], {}));
    s.push(textBox(nid(), inch(0.95), inch(7.05), inch(7), inch(0.22),
      [para('AI TEAM COMMAND · 전사 운영 점검', { size: 8, color: '7E8FA6' })], {}));
    return s;
  }

  function kpiCards(kpis, x, y, w, h) {
    var s = [];
    var n = Math.max(1, Math.min(4, kpis.length));
    var gap = inch(0.16);
    var cw = Math.round((w - gap * (n - 1)) / n);
    kpis.slice(0, n).forEach(function (k, i) {
      var cx = x + i * (cw + gap);
      s.push(rect(nid(), cx, y, cw, h, SOFT, 0.05));
      s.push(rect(nid(), cx, y, inch(0.045), h, (k.tone === 'warn' ? WARN : POINT)));
      s.push(textBox(nid(), cx + inch(0.22), y + inch(0.16), cw - inch(0.36), inch(0.22),
        [para(k.label, { size: 8.5, color: MUTED, bold: true })], {}));
      s.push(textBox(nid(), cx + inch(0.22), y + inch(0.42), cw - inch(0.36), inch(0.44),
        [para(k.value, { size: 20, color: INK, bold: true })], {}));
      s.push(textBox(nid(), cx + inch(0.22), y + h - inch(0.34), cw - inch(0.36), inch(0.22),
        [para(k.note || '', { size: 7.5, color: MUTED })], {}));
    });
    return s;
  }

  function summarySlide(deck, page, total) {
    var s = [];
    s = s.concat(slideHeader('EXECUTIVE SUMMARY · 오늘의 결론', deck.summaryTitle || '오늘의 결론', page, total, deck.footer));
    s.push(textBox(nid(), inch(0.62), inch(1.95), inch(12.1), inch(0.72),
      [para(C.truncate(deck.lead || '', 190), { size: 12, color: BODY, line: 1.45 })], {}));
    s = s.concat(kpiCards(deck.kpis || [], inch(0.62), inch(2.85), inch(12.1), inch(1.35)));
    
    var points = (deck.summaryPoints || []).slice(0, 3);
    if (points.length) {
      s.push(textBox(nid(), inch(0.62), inch(4.55), inch(4), inch(0.24),
        [para('이번 점검에서 확인한 것', { size: 9, color: POINT, bold: true })], {}));
      points.forEach(function (p, i) {
        var y = inch(4.92) + i * inch(0.56);
        s.push(rect(nid(), inch(0.62), y + inch(0.07), inch(0.1), inch(0.1), POINT));
        s.push(textBox(nid(), inch(0.86), y, inch(11.5), inch(0.5),
          [para(C.truncate(p, 108), { size: 10.5, color: BODY, line: 1.3 })], {}));
      });
    }
    return s;
  }

  function tableSlide(section, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('DATA · ' + (section.heading || '데이터'), C.truncate(section.takeaway || section.heading || '', 60), page, total, deck.footer));
    if (section.lead) {
      s.push(textBox(nid(), inch(0.62), inch(1.92), inch(12.1), inch(0.4),
        [para(C.truncate(section.lead, 170), { size: 10, color: MUTED, line: 1.35 })], {}));
    }
    var rows = [section.table.cols].concat(section.table.rows);
    var maxRows = 9;
    var cut = rows.length > maxRows;
    var shown = rows.slice(0, maxRows);
    var top = section.lead ? inch(2.42) : inch(2.1);
    var avail = inch(6.85) - top;
    var rowH = Math.min(0.42, Math.max(0.26, (avail - 0.36) / Math.max(1, shown.length - 1)));
    s.push(tableShape(nid(), inch(0.62), top, inch(12.1), shown, {
      weights: section.table.weights, aligns: section.table.aligns, size: 9, headSize: 8.5, rowH: rowH
    }));
    if (cut) {
      s.push(textBox(nid(), inch(0.62), inch(6.62), inch(11.5), inch(0.22),
        [para('전체 ' + (rows.length - 1) + '행 중 ' + (maxRows - 1) + '행 표시 · 전체 데이터는 Excel 참조', { size: 7.5, color: MUTED })], {}));
    }
    if (section.foot) {
      s.push(rect(nid(), inch(0.62), inch(5.62), inch(12.1), inch(0.95), SOFT, 0.04));
      s.push(rect(nid(), inch(0.62), inch(5.62), inch(0.055), inch(0.95), POINT));
      s.push(textBox(nid(), inch(0.85), inch(5.76), inch(11.6), inch(0.7),
        [para(C.truncate(section.foot, 150), { size: 10, color: BODY, line: 1.4 })], {}));
    }
    if (section.note) {
      s.push(textBox(nid(), inch(0.62), inch(6.62), inch(11.5), inch(0.22),
        [para(C.truncate(section.note, 110), { size: 7.5, color: MUTED })], {}));
    }
    return s;
  }

  function bulletsSlide(section, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('INSIGHT · ' + (section.heading || ''), C.truncate(section.takeaway || section.heading || '', 60), page, total, deck.footer));
    var bullets = (section.bullets || []).slice(0, 4);
    bullets.forEach(function (b, i) {
      var y = inch(2.1) + i * inch(1.05);
      s.push(rect(nid(), inch(0.62), y, inch(0.4), inch(0.4), POINT, 0.2));
      s.push(textBox(nid(), inch(0.62), y + inch(0.075), inch(0.4), inch(0.28),
        [para(String(i + 1), { size: 10.5, color: PAPER, bold: true, align: 'ctr' })], {}));
      s.push(textBox(nid(), inch(1.22), y, inch(11.3), inch(0.9),
        [para(C.truncate(b, 150), { size: 11.5, color: BODY, line: 1.35 })], {}));
    });
    if (section.note) {
      s.push(textBox(nid(), inch(0.62), inch(6.5), inch(11.5), inch(0.24),
        [para(C.truncate(section.note, 120), { size: 8, color: MUTED })], {}));
    }
    return s;
  }

  function abSlide(proposal, page, total, deck) {
    var s = [];
    s = s.concat(slideHeader('DECISION · 해결안 A/B', C.truncate(proposal.title, 58), page, total, deck.footer));
    s.push(textBox(nid(), inch(0.62), inch(1.92), inch(12.1), inch(0.5),
      [para(C.truncate(proposal.problem, 160), { size: 10, color: MUTED, line: 1.35 })], {}));
    var opts = proposal.options.slice(0, 2);
    opts.forEach(function (o, i) {
      var x = inch(0.62) + i * inch(6.2);
      var w = inch(5.9);
      var recommended = proposal.recommend === o.id;
      s.push(rect(nid(), x, inch(2.5), w, inch(4.1), recommended ? 'EEF2FE' : SOFT, 0.04));
      s.push(rect(nid(), x, inch(2.5), w, inch(0.5), recommended ? POINT : '475569'));
      s.push(textBox(nid(), x + inch(0.22), inch(2.6), w - inch(0.44) - (recommended ? inch(0.95) : 0), inch(0.3),
        [para([{ text: o.id + '안  ', bold: true, color: PAPER, size: 10 }, { text: o.name, color: PAPER, size: 9.5 }], {})], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(3.12), w - inch(0.44), inch(0.9),
        [para(C.truncate(o.summary, 115), { size: 9.5, color: BODY, line: 1.35 })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(4.12), w - inch(0.44), inch(0.24),
        [para('기대 효과', { size: 7.5, color: MUTED, bold: true })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(4.36), w - inch(0.44), inch(0.4),
        [para(o.impact && o.impact.amount ? ATC.agents.short(o.impact.amount) : (o.impact ? o.impact.label : '—'), { size: 14, color: recommended ? POINT_DARK : INK, bold: true })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(4.86), w - inch(0.44), inch(0.5),
        [para('투입 ' + (o.effort || '—') + '  ·  ' + (o.when || ''), { size: 8, color: BODY })], {}));
      s.push(textBox(nid(), x + inch(0.22), inch(5.42), w - inch(0.44), inch(0.55),
        [para('위험: ' + C.truncate(o.risk || '', 62), { size: 7.5, color: WARN })], {}));
      if (recommended) {
        s.push(rect(nid(), x + w - inch(1.02), inch(2.6), inch(0.82), inch(0.26), GOLD, 0.3));
        s.push(textBox(nid(), x + w - inch(1.02), inch(2.63), inch(0.82), inch(0.2),
          [para('추천', { size: 7, color: PAPER, bold: true, align: 'ctr' })], {}));
      }
    });
    return s;
  }

  function roadmapSlide(state, page, total, deck) {
    var s = [];
    var tasks = state.tasks && state.tasks.length ? state.tasks : ATC.office.tasksOf(state);
    var shown = tasks.slice(0, 6);
    s = s.concat(slideHeader('ROADMAP · 실행 로드맵', '승인된 실행 과제 ' + tasks.length + '개 — 담당·기한', page, total, deck.footer));
    var startY = inch(2.15);
    var colW = inch(12.1);
    s.push(rect(nid(), inch(0.62), startY + inch(0.28), colW, inch(0.03), LINE));
    var n = Math.max(1, shown.length);
    var step = colW / n;
    shown.forEach(function (t, i) {
      var cx = inch(0.62) + Math.round(step * i + step / 2) - inch(0.09);
      var done = t.status === '완료';
      s.push(rect(nid(), cx - inch(0.02), startY + inch(0.18), inch(0.22), inch(0.22), done ? POINT : (t.status === '미승인' ? '94A3B8' : GOLD), 0.5));
      s.push(textBox(nid(), cx - inch(0.5), startY - inch(0.16), inch(1.2), inch(0.22),
        [para('D+' + (i + 1), { size: 7.5 , color: MUTED, align: 'ctr' })], {}));
    });
    var items = shown.map(function (t, i) {
      var y = inch(2.85) + i * inch(0.66);
      return [
        textBox(nid(), inch(0.62), y, inch(0.5), inch(0.3), [para(String(i + 1), { size: 9, color: POINT, bold: true })], {}),
        textBox(nid(), inch(1.15), y, inch(7.9), inch(0.55), [para(C.truncate(t.task, 78), { size: 9.5, color: INK, line: 1.25 })], {}),
        textBox(nid(), inch(9.2), y, inch(1.7), inch(0.3), [para(t.owner || '—', { size: 8.5, color: BODY })], {}),
        textBox(nid(), inch(11.0), y, inch(1.2), inch(0.3), [para(t.due || '—', { size: 8.5, color: BODY })], {}),
        textBox(nid(), inch(12.2), y, inch(0.6), inch(0.3), [para(t.status || '대기', { size: 8, color: t.status === '완료' ? POINT : MUTED })], {})
      ];
    });
    items.forEach(function (group) { group.forEach(function (sh) { s.push(sh); }); });
    return s;
  }

  function closingSlide(deck, page, total) {
    var s = [];
    s.push(rect(nid(), 0, 0, SW, SH, NAVY));
    s.push(rect(nid(), 0, 0, inch(0.16), SH, POINT));
    s.push(textBox(nid(), inch(0.95), inch(2.2), inch(9), inch(0.26),
      [para('NEXT STEP', { size: 9.5, color: POINT_LIGHT, bold: true })], {}));
    s.push(textBox(nid(), inch(0.95), inch(2.58), inch(10.6), inch(1.0),
      [para('점검은 끝났습니다. 결정만 남았습니다.', { size: 28, color: PAPER, bold: true, line: 1.15 })], {}));
    s.push(textBox(nid(), inch(0.95), inch(3.8), inch(9.8), inch(1.0),
      [para('고른 안은 담당과 기한이 붙어 실행되고, 문서와 메일로 남습니다. 외부 발송은 확인을 거칩니다.', { size: 11.5, color: 'C7D2E4', line: 1.45 })], {}));
    s.push(textBox(nid(), inch(0.95), inch(5.3), inch(9), inch(0.24),
      [para(deck.footer || 'AI TEAM COMMAND', { size: 8.5, color: '7E8FA6' })], {}));
    s.push(textBox(nid(), inch(11.2), inch(6.5), inch(1.5), inch(0.4),
      [para(page + ' / ' + total, { size: 8.5, color: '7E8FA6', align: 'r' })], {}));
    return s;
  }

  /* -------------------------------------------------------------- assemble */
  function build(report) {
    var deck = {
      title: report.title,
      subtitle: report.subtitle,
      lead: report.lead,
      kpis: report.kpis || [],
      meta: report.meta || {},
      date: report.date,
      typeLabel: report.typeLabel,
      sourceLabel: report.sourceLabel,
      summaryTitle: report.summaryTitle,
      summaryPoints: report.summaryPoints || [],
      footer: report.footer || 'AI TEAM COMMAND · 12 AI 에이전트 전사 운영 점검'
    };

    var plan = [];
    plan.push({ type: 'cover' });
    plan.push({ type: 'summary' });
    (report.sections || []).forEach(function (sec) {
      if (sec.table && sec.table.rows && sec.table.rows.length) plan.push({ type: 'table', section: sec });
      else if (sec.bullets && sec.bullets.length) plan.push({ type: 'bullets', section: sec });
    });
    if (report.ab) plan.push({ type: 'ab', proposal: report.ab });
    if (report.roadmap) plan.push({ type: 'roadmap' });
    plan.push({ type: 'closing' });

    var total = plan.length;
    var files = [
      { name: '[Content_Types].xml', data: contentTypes(total) },
      { name: '_rels/.rels', data: rootRels() },
      { name: 'ppt/presentation.xml', data: presentationXml(total) },
      { name: 'ppt/_rels/presentation.xml.rels', data: presentationRels(total) },
      { name: 'ppt/theme/theme1.xml', data: THEME },
      { name: 'ppt/slideMasters/slideMaster1.xml', data: MASTER },
      { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: masterRels() },
      { name: 'ppt/slideLayouts/slideLayout1.xml', data: LAYOUT },
      { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: layoutRels() },
      { name: 'ppt/presProps.xml', data: PRES_PROPS },
      { name: 'ppt/viewProps.xml', data: VIEW_PROPS },
      { name: 'docProps/core.xml', data: coreXml(report.title) },
      { name: 'docProps/app.xml', data: appXml(total) }
    ];

    plan.forEach(function (sl, i) {
      var page = i + 1;
      var shapes;
      SID = 1;
      if (sl.type === 'cover') shapes = coverSlide(deck, page, total);
      else if (sl.type === 'summary') shapes = summarySlide(deck, page, total);
      else if (sl.type === 'table') shapes = tableSlide(sl.section, page, total, deck);
      else if (sl.type === 'bullets') shapes = bulletsSlide(sl.section, page, total, deck);
      else if (sl.type === 'ab') shapes = abSlide(sl.proposal, page, total, deck);
      else if (sl.type === 'roadmap') shapes = roadmapSlide(report.state, page, total, deck);
      else shapes = closingSlide(deck, page, total);
      files.push({ name: 'ppt/slides/slide' + page + '.xml', data: slideXml(shapes, sl.type === 'cover' || sl.type === 'closing' ? NAVY : null) });
      files.push({ name: 'ppt/slides/_rels/slide' + page + '.xml.rels', data: slideRels() });
    });
    return ATC.zip.zip(files);
  }

  function presentationXml(count) {
    var ids = [];
    for (var i = 0; i < count; i++) ids.push('<p:sldId id="' + (256 + i) + '" r:id="rId' + (i + 2) + '"/>');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">' +
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
      '<p:sldIdLst>' + ids.join('') + '</p:sldIdLst>' +
      '<p:sldSz cx="' + SW + '" cy="' + SH + '"/>' +
      '<p:notesSz cx="6858000" cy="9144000"/>' +
      '<p:defaultTextStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr></p:defaultTextStyle>' +
      '</p:presentation>';
  }

  function presentationRels(count) {
    var rels = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>';
    for (var i = 0; i < count; i++) {
      rels += '<Relationship Id="rId' + (i + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + (i + 1) + '.xml"/>';
    }
    var base = count + 2;
    rels += '<Relationship Id="rId' + base + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>' +
      '<Relationship Id="rId' + (base + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>' +
      '<Relationship Id="rId' + (base + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + '</Relationships>';
  }

  function masterRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>' +
      '</Relationships>';
  }

  function layoutRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
      '</Relationships>';
  }

  function slideRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
      '</Relationships>';
  }

  function contentTypes(count) {
    var overrides = '';
    for (var i = 0; i < count; i++) {
      overrides += '<Override PartName="/ppt/slides/slide' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
    }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>' +
      '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>' +
      overrides +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';
  }

  function rootRels() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '</Relationships>';
  }

  function coreXml(title) {
    var now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(title || '') + '</dc:title><dc:creator>AI TEAM COMMAND</dc:creator>' +
      '<cp:lastModifiedBy>AI TEAM COMMAND</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  function appXml(n) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>AI TEAM COMMAND</Application><PresentationFormat>Widescreen</PresentationFormat>' +
      '<Slides>' + n + '</Slides><Company>AI TEAM COMMAND</Company><AppVersion>16.0000</AppVersion></Properties>';
  }

  ATC.pptx = {
    build: build,
    slideXml: slideXml,
    _internals: { coverSlide: coverSlide, summarySlide: summarySlide, tableSlide: tableSlide, abSlide: abSlide, roadmapSlide: roadmapSlide }
  };
})(window);
