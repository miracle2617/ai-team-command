#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AI TEAM COMMAND — 파일 + 프롬프트 유동 생성 QA.

  1) 경제_전망_보고서.pdf  + "…내용 정리해서 ppt로 만들어줘"  → PPT 내용 검증
  2) 3학년_성적.xlsx       + "80점 이상이면 합격 … 불합격"     → 원본 15행 유지 + 수식 검증
  3) 2027_사업전략_보고서.pptx 업로드                          → 슬라이드·표 추출 + 워드 변환
  4) 1440/390 화면·콘솔 오류·가로 스크롤 0 + 문서 3종 열기 검증

사용: python3 tests/qa_file_prompt.py
"""
import base64
import functools
import http.server
import json
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(ROOT, 'tests', 'fixtures')
OUT = os.path.join(ROOT, 'tests', 'out', 'fileprompt')
PORT = 8161

BANNED = ['전사 운영 점검', '한울상사', '부서 4곳', '신규 프로젝트 착수', '한울']


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def pptx_text(path):
    from pptx import Presentation
    prs = Presentation(path)
    out = []
    tables = 0
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                out.append(sh.text_frame.text)
            if getattr(sh, 'has_table', False) and sh.has_table:
                tables += 1
                for row in sh.table.rows:
                    for cell in row.cells:
                        out.append(cell.text)
    return {'slides': len(prs.slides), 'tables': tables, 'text': '\n'.join(out)}


def docx_text(path):
    import docx
    d = docx.Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    return {'paras': len(d.paragraphs), 'tables': len(d.tables), 'text': '\n'.join(parts)}


def reset(pg):
    pg.evaluate('''() => { const s = ATC_APP.state;
        s.tables = []; s.docs = []; s.images = []; s.metrics = null; s.generic = null; s.doc = null;
        s.mode = 'data'; s.prompt = null; s.promptMail = null; s.filePlan = null; s.fileRefs = [];
        s.dataLabel = ''; s.view = 'home'; ATC_APP.render(); }''')


def run_case(pg, fixture, prompt, want_kind):
    reset(pg)
    pg.set_input_files('#fileInput', os.path.join(FIX, fixture))
    pg.wait_for_timeout(1800)
    pg.fill('#promptInput', prompt)
    pg.click('[data-act="prompt-run"]')
    pg.wait_for_timeout(1500)
    state = pg.evaluate('''() => { const s = ATC_APP.state, fp = s.filePlan;
        return { mode: s.mode, analysis: s.analysisMode, docs: s.prompt ? s.prompt.docs : null,
          title: s.prompt ? s.prompt.title : null,
          planKind: fp ? fp.mode : null,
          planSections: fp && fp.sections ? fp.sections.length : 0,
          planTable: fp && fp.table ? {rows: fp.table.rows.length, headers: fp.table.headers,
            added: fp.table.added.map(a => a.name), target: fp.table.targetName, threshold: fp.table.threshold} : null,
          mail: s.promptMail ? s.promptMail.subject : null,
          log: (s.log || []).slice(-3).map(x => x.text),
          modal: document.querySelector('#modalRoot') ? document.querySelector('#modalRoot').innerText.slice(0, 200) : '' };
    }''')
    shot = pg.screenshot(path=os.path.join(OUT, f'{fixture}-{want_kind}-home.png'), full_page=True)
    docs = {}
    for kind in ('pptx', 'docx', 'xlsx'):
        r = pg.evaluate(f'() => ATC_APP.exportBase64("{kind}")')
        p = os.path.join(OUT, f'{fixture}-{want_kind}.{kind}')
        with open(p, 'wb') as f:
            f.write(base64.b64decode(r['b64']))
        docs[kind] = p
    return state, docs


def main():
    os.makedirs(OUT, exist_ok=True)
    serve()
    from playwright.sync_api import sync_playwright
    problems, results = [], []

    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        pg = ctx.new_page()
        errors = []

        def on_err(e):
            errors.append(str(e))

        pg.on('pageerror', on_err)
        pg.on('console', lambda m: errors.append('console: ' + m.text) if m.type == 'error' else None)
        pg.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        pg.wait_for_timeout(300)

        # ---------------------------------------------------- 1) PDF → PPT
        state, docs = run_case(pg, '경제_전망_보고서.pdf',
                               '경제 전망 보고서 파일을 바탕으로 내용 정리해서 ppt로 만들어줘', 'pdf')
        results.append(('1 PDF+PPT', state))
        if state['planKind'] != 'doc':
            problems.append('① PDF: 파일 기준 계획이 만들어지지 않음 (%s)' % state['planKind'])
        if 'pptx' not in (state['docs'] or []):
            problems.append('① PDF: ppt 요청이 문서 목록에 없음 %s' % state['docs'])
        if 'docx' in (state['docs'] or []):
            problems.append('① PDF: 요청하지 않은 워드가 함께 생성됨 %s' % state['docs'])
        if state['planSections'] < 5:
            problems.append('① PDF: 소제목 %d개 (5개 이상 기대)' % state['planSections'])
        ppt = pptx_text(docs['pptx'])
        if ppt['slides'] < 5:
            problems.append('① PDF: PPT 슬라이드 %d장 (5장 이상 기대)' % ppt['slides'])
        for kw in ('경제', '성장률', '반도체', '2.9', '조선', '관세'):
            if kw not in ppt['text']:
                problems.append('① PDF: PPT에 "%s" 없음' % kw)
        for bad in BANNED:
            if bad in ppt['text']:
                problems.append('① PDF: 고정 문구 "%s" 발견' % bad)
        if not state['mail'] or '경제 전망' not in (state['mail'] or ''):
            problems.append('① PDF: 메일 제목이 문서 기준이 아님 (%s)' % state['mail'])
        word = docx_text(docs['docx'])
        for kw in ('경제', '성장률', '반도체'):
            if kw not in word['text']:
                problems.append('① PDF: Word에 "%s" 없음' % kw)
        for bad in BANNED:
            if bad in word['text']:
                problems.append('① PDF: Word에 고정 문구 "%s" 발견' % bad)
        print('① PDF  slides=%d tables=%d parag=%d' % (ppt['slides'], ppt['tables'], word['paras']))

        # ------------------------------------------- 2) XLSX → 합격/불합격
        state, docs = run_case(pg, '3학년_성적.xlsx',
                               '해당 파일을 80점 이상이면 합격 80점 미만이면 불합격 나눠줘', 'xlsx')
        results.append(('2 XLSX+판정', state))
        if state['planKind'] != 'data':
            problems.append('② XLSX: 표 기반 계획이 아님 (%s)' % state['planKind'])
        t = state['planTable'] or {}
        if t.get('rows') != 15:
            problems.append('② XLSX: 원본 행 %s (15 기대)' % t.get('rows'))
        if t.get('added') != ['판정']:
            problems.append('② XLSX: 추가 열 %s' % t.get('added'))
        if t.get('target') != '국어' or t.get('threshold') != 80:
            problems.append('② XLSX: 대상 열/기준 %s %s' % (t.get('target'), t.get('threshold')))

        from openpyxl import load_workbook
        wb = load_workbook(docs['xlsx'])
        wbv = load_workbook(docs['xlsx'], data_only=True)
        ws = wb[wb.sheetnames[0]]
        header = [c.value for c in ws[4]]
        want_head = ['반', '번호', '이름', '국어', '영어', '수학', '과학', '총점', '판정']
        if header != want_head:
            problems.append('② XLSX: 머리글이 원본과 다름 %s' % header)
        src = load_workbook(os.path.join(FIX, '3학년_성적.xlsx'))['3학년 성적']
        src_rows = [[c.value for c in r] for r in src.iter_rows(min_row=2, max_row=16)]
        got_rows = [[ws.cell(r, c).value for c in range(1, 9)] for r in range(5, 20)]
        if got_rows != src_rows:
            problems.append('② XLSX: 원본 값이 바뀌었거나 행이 빠짐')
        if ws.cell(5, 9).value != '=IF(D5="","",IF(D5>=80,"합격","불합격"))':
            problems.append('② XLSX: 판정 수식이 다름 %s' % ws.cell(5, 9).value)
        ws2 = wb['집계']
        text2 = '\n'.join(str(c.value) for row in ws2.iter_rows() for c in row if c.value)
        if 'COUNTIF' not in text2 or 'COUNTA' not in text2 or 'AVERAGE' not in text2:
            problems.append('② XLSX: 집계 시트에 COUNTIF/COUNTA/AVERAGE 없음')
        # 캐시된 판정값과 집계 일치
        cached = [wbv[wb.sheetnames[0]].cell(r, 9).value for r in range(5, 20)]
        expect = ['합격' if r[3] >= 80 else '불합격' for r in src_rows]
        if cached != expect:
            problems.append('② XLSX: 판정 캐시값 불일치 %s' % cached)
        charts = sum(len(getattr(x, '_charts', [])) for x in wb.worksheets)
        if charts < 1:
            problems.append('② XLSX: 차트가 없음')
        print('② XLSX  rows=%d charts=%d 합격=%d' % (t.get('rows'), charts, cached.count('합격')))

        # ------------------------------------------------ 3) PPTX 업로드
        state, docs = run_case(pg, '2027_사업전략_보고서.pptx',
                               '이 파일 내용을 정리해서 워드 보고서로 만들어줘', 'pptx')
        results.append(('3 PPTX업로드', state))
        if state['planKind'] != 'doc':
            problems.append('③ PPTX: 문서 계획이 아님 (%s)' % state['planKind'])
        if state['planSections'] < 4:
            problems.append('③ PPTX: 소제목 %d개 (4개 이상 기대)' % state['planSections'])
        word = docx_text(docs['docx'])
        for kw in ('2027년 사업 전략 보고서', '시장 환경', '1조 4,200억', '실행 과제'):
            if kw not in word['text']:
                problems.append('③ PPTX: Word에 "%s" 없음' % kw)
        if '매출' not in word['text'] or '목표' not in word['text']:
            problems.append('③ PPTX: 표(매출/목표)가 Word에 없음')
        for bad in BANNED:
            if bad in word['text']:
                problems.append('③ PPTX: 고정 문구 "%s" 발견' % bad)
        print('③ PPTX slides→%d sections, word paras=%d tables=%d' % (state['planSections'], word['paras'], word['tables']))

        # ------------------------------- 3-1) 글자 없는 스캔 PDF 안내
        reset(pg)
        pg.set_input_files('#fileInput', os.path.join(FIX, '스캔_이미지.pdf'))
        pg.wait_for_timeout(1500)
        modal = pg.evaluate('() => (document.querySelector("#modalRoot") || {}).innerText || ""')
        if '스캔된 이미지 PDF' not in modal:
            problems.append('③-1 스캔 PDF 안내 문구가 없음: %s' % modal[:120])
        pg.evaluate('() => { const b = document.querySelector("[data-act=\'modal-close\']"); if (b) b.click(); }')
        pg.wait_for_timeout(200)

        # ------------------------------------------- 4) 화면·스크롤·콘솔
        # 프롬프트(파일 기준) 화면으로 돌아와 배지·스크롤 확인
        reset(pg)
        pg.set_input_files('#fileInput', os.path.join(FIX, '3학년_성적.xlsx'))
        pg.wait_for_timeout(1600)
        pg.fill('#promptInput', '해당 파일을 80점 이상이면 합격 80점 미만이면 불합격 나눠줘')
        pg.click('[data-act="prompt-run"]')
        pg.wait_for_timeout(1200)
        for width, label in ((1440, '1440'), (390, '390')):
            pg.set_viewport_size({'width': width, 'height': 1000})
            pg.wait_for_timeout(300)
            sw = pg.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
            if sw[0] > sw[1] + 2:
                problems.append('④ %spx 가로 스크롤 %s' % (label, sw))
            pg.screenshot(path=os.path.join(OUT, f'ui-{label}.png'), full_page=True)
            for view in ('docs',):
                pg.click(f'.tab[data-view="{view}"]')
                pg.wait_for_timeout(300)
                sw2 = pg.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
                if sw2[0] > sw2[1] + 2:
                    problems.append('④ %spx 문서 탭 가로 스크롤 %s' % (label, sw2))
                pg.screenshot(path=os.path.join(OUT, f'ui-{label}-docs.png'), full_page=True)
            pg.click('.tab[data-view="home"]')
            pg.wait_for_timeout(200)

        # 참조 파일 배지가 보이는지
        body = pg.evaluate('() => document.body.innerText')
        if '이 파일 기준으로 만듭니다' not in body:
            problems.append('④ 프롬프트 화면에 참조 파일 배지가 없음')

        b.close()

    print('\n=== 결과 ===')
    for name, st in results:
        print(name, json.dumps(st, ensure_ascii=False)[:400])
    print('\n페이지·콘솔 오류:', errors[:6] if errors else '없음')
    print('문제:', problems if problems else '없음')
    return 1 if (problems or errors) else 0


if __name__ == '__main__':
    sys.exit(main())
