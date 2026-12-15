#!/usr/bin/env python3
"""AI TEAM COMMAND — 업로드 전수 QA.

  10종 실전 파일(UTF-8 CSV · EUC-KR CSV · 일반 xlsx · 접두사 xlsx · docx · txt · md · json · png · jpg)을
  실제 #fileInput 으로 올려
    · 인식 결과(분석 모드 · 행/열 · 브리핑)
    · 화면 5개 탭 렌더(콘솔/페이지 오류 0)
    · 사진이 들어간 docx/xlsx/pptx 생성 및 열기 검증(XSD 위반·이미지 삽입)
  를 확인하고 스크린샷을 남긴다.
"""
import base64
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(ROOT, 'tests', 'fixtures')
OUT = os.path.join(ROOT, 'tests', 'out', 'uploads')
PORT = 8144

HTML_TO_TEXT = '() => document.body.innerText'

CASES = [
    # (파일, 기대 모드, 설명)
    ('dept_utf8.csv', 'dept', 'UTF-8 CSV · 부서 데이터'),
    ('매출_지점별_2026.csv', 'generic', 'EUC-KR 한글 CSV · 일반 매출'),
    ('성적표.xlsx', 'generic', '일반 Excel · 성적표+재고'),
    ('ERP_공정실적_2026.xlsx', 'generic', '접두사 x: + 상단 제목 3줄'),
    ('운영회의_메모.docx', 'generic', 'Word 문서 (표 포함)'),
    ('고객응대_메모.txt', 'doc', '표 없는 TXT 메모'),
    ('설비점검_결과.md', 'doc', '표 없는 MD'),
    ('지점매출.json', 'generic', 'JSON 배열'),
    ('영수증_사진.png', 'doc', '사진 PNG'),
    ('현장_사진.jpg', 'doc', '사진 JPG'),
]


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def open_with_libs(path, kind):
    """생성 파일을 실제 라이브러리로 열어 구조를 확인한다 (XSD 위반/깨진 패키지 탐지)."""
    if kind == 'docx':
        import docx
        d = docx.Document(path)
        return {
            'paragraphs': len(d.paragraphs),
            'tables': len(d.tables),
            'images': len(d.inline_shapes),
            'text_head': (d.paragraphs[0].text if d.paragraphs else '')[:40],
        }
    if kind == 'xlsx':
        from openpyxl import load_workbook
        wb = load_workbook(path)
        charts = sum(len(getattr(ws, '_charts', [])) for ws in wb.worksheets)
        images = sum(len(getattr(ws, '_images', [])) for ws in wb.worksheets)
        rows = sum(ws.max_row for ws in wb.worksheets)
        return {'sheets': wb.sheetnames, 'charts': charts, 'images': images, 'rows': rows}
    if kind == 'pptx':
        from pptx import Presentation
        prs = Presentation(path)
        pics = 0
        for s in prs.slides:
            for sh in s.shapes:
                if sh.shape_type is not None and 'PICTURE' in str(sh.shape_type):
                    pics += 1
        return {'slides': len(prs.slides), 'pictures': pics}
    return {}


def main():
    os.makedirs(OUT, exist_ok=True)
    httpd = serve()
    from playwright.sync_api import sync_playwright
    fails, problems = [], []
    results = []

    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        pg = ctx.new_page()
        errors, console = [], []
        pg.on('pageerror', lambda e: errors.append(str(e)))
        pg.on('console', lambda m: console.append(m.text) if m.type == 'error' else None)
        pg.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        pg.wait_for_timeout(300)

        for idx, (name, want_mode, desc) in enumerate(CASES, 1):
            path = os.path.join(FIX, name)
            before = len(errors)
            pg.evaluate('() => { ATC_APP.state.tables = []; ATC_APP.state.docs = []; ATC_APP.state.images = []; ATC_APP.state.metrics = null; ATC_APP.state.generic = null; ATC_APP.state.doc = null; ATC_APP.state.mode = "data"; ATC_APP.state.view = "home"; ATC_APP.render(); }')
            pg.set_input_files('#fileInput', path)
            pg.wait_for_timeout(1500)
            mode = pg.evaluate('() => ATC_APP.state.analysisMode')
            state = pg.evaluate('''() => {
                const s = ATC_APP.state;
                const g = s.generic, d = s.doc;
                return {
                  mode: s.analysisMode,
                  tables: s.tables.length, docs: (s.docs||[]).length, images: (s.images||[]).length,
                  rows: g ? g.rows : (d ? (d.paragraphs||[]).length : s.metrics.meta.rows),
                  cols: g ? g.cols : (d ? (d.sections||[]).length : s.metrics.meta.tables),
                  dim: g && g.dim ? g.dim.name : null,
                  measures: g ? g.measures.map(m => m.name) : [],
                  insights: g ? g.insights.length : (d ? (d.insights||[]).length : s.gaps.length),
                  proposals: (s.proposals||[]).length,
                  kpis: (s.brief && s.brief.kpis || []).map(k => k.label + ' ' + k.value),
                  verdict: s.brief ? s.brief.verdict : null,
                  head: document.querySelector('.center-title h1') ? document.querySelector('.center-title h1').innerText : null
                };
            }''')
            text = pg.evaluate(HTML_TO_TEXT)
            if '미인식' in text:
                problems.append('%s: 화면에 "미인식" 표시' % name)
            if mode != want_mode:
                problems.append('%s: 분석 모드 %s (기대 %s)' % (name, mode, want_mode))
            if len(errors) > before:
                problems.append('%s: 페이지 오류 %s' % (name, errors[before:]))

            pg.screenshot(path=os.path.join(OUT, f'{idx:02d}-{name}-home.png'), full_page=True)
            for view in ('dept', 'gaps', 'decide', 'docs'):
                pg.click(f'.tab[data-view="{view}"]')
                pg.wait_for_timeout(320)
                body_len = pg.evaluate('() => document.body.innerText.length')
                if body_len < 120:
                    problems.append('%s: %s 탭이 비어 있음 (%d자)' % (name, view, body_len))
            pg.screenshot(path=os.path.join(OUT, f'{idx:02d}-{name}-docs.png'), full_page=True)

            # 문서 3종 생성 + 실제 열기 검증
            exported = {}
            for kind in ('docx', 'xlsx', 'pptx'):
                r = pg.evaluate(f'() => ATC_APP.exportBase64("{kind}")')
                fpath = os.path.join(OUT, f'{idx:02d}-{name}.{kind}')
                with open(fpath, 'wb') as f:
                    f.write(base64.b64decode(r['b64']))
                try:
                    exported[kind] = open_with_libs(fpath, kind)
                except Exception as e:
                    fails.append('%s: %s 생성물을 열지 못함 — %s' % (name, kind, e))
                    exported[kind] = {'error': str(e)}
            if state['images']:
                for kind in ('docx', 'xlsx', 'pptx'):
                    info = exported.get(kind, {})
                    n = info.get('images', info.get('pictures', 0))
                    if not n:
                        problems.append('%s: %s 에 사진이 들어가지 않음' % (name, kind))
            results.append({'file': name, 'desc': desc, 'mode': mode, 'state': state, 'docs': exported})
            print(f"{idx:02d} {name:34s} mode={mode:8s} rows={state['rows']} cols={state['cols']} "
                  f"dim={state['dim']} insights={state['insights']} proposals={state['proposals']} "
                  f"docx={exported['docx']} xlsx={exported['xlsx']} pptx={exported['pptx']}")

        pg.click('.tab[data-view="home"]'); pg.wait_for_timeout(300)
        # 같은 파일 다시 올리기 (change 이벤트 재발생)
        pg.set_input_files('#fileInput', os.path.join(FIX, '성적표.xlsx'))
        pg.wait_for_timeout(1200)
        first = pg.evaluate('() => ATC_APP.state.tables.length')
        pg.set_input_files('#fileInput', os.path.join(FIX, '성적표.xlsx'))
        pg.wait_for_timeout(1200)
        second = pg.evaluate('() => ATC_APP.state.tables.length')
        if first != second or second == 0:
            problems.append('같은 파일 재업로드 실패 (%s → %s)' % (first, second))

        # 드래그&드롭 (drop 이벤트로 파일 전달)
        pg.evaluate('''async () => {
            const resp = await fetch('tests/fixtures/지점매출.json');
            const blob = await resp.blob();
            const file = new File([blob], '지점매출.json', {type: 'application/json'});
            const dt = new DataTransfer(); dt.items.add(file);
            const drop = document.getElementById('drop');
            drop.dispatchEvent(new DragEvent('dragover', {bubbles: true, dataTransfer: dt}));
            drop.dispatchEvent(new DragEvent('drop', {bubbles: true, dataTransfer: dt}));
        }''')
        pg.wait_for_timeout(1500)
        drop_mode = pg.evaluate('() => ATC_APP.state.analysisMode')
        if drop_mode != 'generic':
            problems.append('드래그&드롭 업로드 실패 (mode=%s)' % drop_mode)

        # 모바일 390px 업로드
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2, has_touch=True)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        mp.wait_for_timeout(300)
        mp.set_input_files('#fileInput', os.path.join(FIX, '매출_지점별_2026.csv'))
        mp.wait_for_timeout(1600)
        mscroll = mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
        mmode = mp.evaluate('() => ATC_APP.state.analysisMode')
        mp.screenshot(path=os.path.join(OUT, '90-mobile-euckr-home.png'), full_page=True)
        mp.click('.tab[data-view="docs"]')
        mp.wait_for_timeout(400)
        mp.screenshot(path=os.path.join(OUT, '91-mobile-euckr-docs.png'), full_page=True)
        mscroll2 = mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
        if mmode != 'generic':
            problems.append('모바일 EUC-KR 업로드 실패 (mode=%s)' % mmode)
        if mscroll[0] > mscroll[1] + 2 or mscroll2[0] > mscroll2[1] + 2:
            problems.append('모바일 가로 스크롤 발생 %s / %s' % (mscroll, mscroll2))

        # 사진 + 메모 → 문서 3종에 사진 삽입
        pg.evaluate('() => { ATC_APP.state.tables=[]; ATC_APP.state.docs=[]; ATC_APP.state.images=[]; ATC_APP.state.metrics=null; ATC_APP.state.generic=null; ATC_APP.state.doc=null; ATC_APP.state.view="home"; ATC_APP.render(); }')
        pg.set_input_files('#fileInput', [os.path.join(FIX, '현장_사진.jpg'), os.path.join(FIX, '영수증_사진.png')])
        pg.wait_for_timeout(2000)
        pg.fill('#photoNote', '12월 15일 프레스 2라인 현장 사진과 영수증')
        pg.wait_for_timeout(200)
        photo_state = pg.evaluate('''() => ({mode: ATC_APP.state.analysisMode, images: ATC_APP.state.images.length,
            note: ATC_APP.state.photoNote, kpis: (ATC_APP.state.brief.kpis||[]).map(k=>k.label)})''')
        pg.screenshot(path=os.path.join(OUT, '92-photos-home.png'), full_page=True)
        photo_docs = {}
        for kind in ('docx', 'xlsx', 'pptx'):
            r = pg.evaluate(f'() => ATC_APP.exportBase64("{kind}")')
            fpath = os.path.join(OUT, f'92-photos.{kind}')
            with open(fpath, 'wb') as f:
                f.write(base64.b64decode(r['b64']))
            photo_docs[kind] = open_with_libs(fpath, kind)
        for kind in ('docx', 'xlsx', 'pptx'):
            info = photo_docs[kind]
            n = info.get('images', info.get('pictures', 0))
            if not n:
                problems.append('사진 문서 %s 에 사진이 없음' % kind)
        print('photos', photo_state, photo_docs)

        # 사진 + 표 함께 → 표 분석 + 사진 삽입
        pg.set_input_files('#fileInput', os.path.join(FIX, '성적표.xlsx'))
        pg.wait_for_timeout(1600)
        mix = pg.evaluate('''() => ({mode: ATC_APP.state.analysisMode, images: ATC_APP.state.images.length,
            measures: ATC_APP.state.generic ? ATC_APP.state.generic.measures.map(m=>m.name) : []})''')
        mixed = {}
        for kind in ('docx', 'xlsx', 'pptx'):
            r = pg.evaluate(f'() => ATC_APP.exportBase64("{kind}")')
            fpath = os.path.join(OUT, f'93-mixed.{kind}')
            with open(fpath, 'wb') as f:
                f.write(base64.b64decode(r['b64']))
            mixed[kind] = open_with_libs(fpath, kind)
        print('mixed', mix, mixed)
        if mix['mode'] != 'generic':
            problems.append('표+사진 혼합 업로드 실패 (mode=%s)' % mix['mode'])
        if not mixed['docx'].get('images'):
            problems.append('표+사진 docx 에 사진 없음')

        # 예외 파일: 빈 파일 · 확장자만 바꾼 사진 · 구형 .xls · 대용량
        def reset_view():
            pg.evaluate('() => { ATC_APP.state.tables=[];ATC_APP.state.docs=[];ATC_APP.state.images=[];ATC_APP.state.metrics=null;ATC_APP.state.generic=null;ATC_APP.state.doc=null;ATC_APP.state.view="home";ATC_APP.render(); }')

        reset_view()
        pg.set_input_files('#fileInput', os.path.join(FIX, '빈파일.csv'))
        pg.wait_for_timeout(1200)
        empty_modal = pg.evaluate('() => { const m=document.querySelector("#modalRoot"); return m ? m.innerText : "" }')
        if '읽지 못했' not in empty_modal and '비어' not in empty_modal:
            problems.append('빈 파일 안내가 없음')
        pg.click('[data-act="modal-close"]')
        pg.wait_for_timeout(200)

        reset_view()
        pg.set_input_files('#fileInput', os.path.join(FIX, '사진_확장자바꿈.csv'))
        pg.wait_for_timeout(1600)
        if pg.evaluate('() => (ATC_APP.state.images||[]).length') != 1:
            problems.append('확장자를 바꾼 사진을 사진으로 인식하지 못함')

        reset_view()
        pg.set_input_files('#fileInput', os.path.join(FIX, '구형.xls'))
        pg.wait_for_timeout(1200)
        xls_modal = pg.evaluate('() => { const m=document.querySelector("#modalRoot"); return m ? m.innerText : "" }')
        if '.xlsx' not in xls_modal:
            problems.append('구형 .xls 안내가 없음')
        pg.click('[data-act="modal-close"]')
        pg.wait_for_timeout(200)

        reset_view()
        pg.set_input_files('#fileInput', os.path.join(FIX, '대용량_3000행.csv'))
        pg.wait_for_timeout(3000)
        big = pg.evaluate('() => ({mode: ATC_APP.state.analysisMode, rows: ATC_APP.state.generic ? ATC_APP.state.generic.rows : 0, groups: ATC_APP.state.generic && ATC_APP.state.generic.group ? ATC_APP.state.generic.group.rows.length : 0})')
        print('big csv', big)
        if big['rows'] != 3000 or big['groups'] != 40:
            problems.append('대용량 CSV 집계 오류 %s' % big)

        b.close()

    print('\n=== 결과 ===')
    for r in results:
        print(f"{r['file']}: {r['mode']} · {r['state']['head']} · kpi={r['state']['kpis']}")
    print('\n페이지 오류:', errors[:10])
    print('콘솔 오류:', console[:10])
    print('문제:', problems if problems else '없음')
    print('실패:', fails if fails else '없음')
    return 1 if (problems or fails or errors or console) else 0


if __name__ == '__main__':
    sys.exit(main())
