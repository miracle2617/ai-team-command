#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""라이브(https://miracle2617.github.io/ai-team-command/)에서 PDF+PPT / 성적표+판정 재검증."""
import base64
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(ROOT, 'tests', 'fixtures')
OUT = os.path.join(ROOT, 'tests', 'out', 'live_fp')
LIVE = 'https://miracle2617.github.io/ai-team-command/'

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from qa_file_prompt import pptx_text, docx_text  # noqa: E402


def open_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    wbv = load_workbook(path, data_only=True)
    return wb, wbv


def main():
    os.makedirs(OUT, exist_ok=True)
    from playwright.sync_api import sync_playwright
    problems = []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        pg = ctx.new_page()
        errors = []
        pg.on('pageerror', lambda e: errors.append(str(e)))
        pg.on('console', lambda m: errors.append('console: ' + m.text) if m.type == 'error' else None)
        pg.goto(LIVE + '?v=' + str(int(__import__('time').time())), wait_until='networkidle')
        pg.wait_for_timeout(500)

        # 1) PDF → PPT
        pg.set_input_files('#fileInput', os.path.join(FIX, '경제_전망_보고서.pdf'))
        pg.wait_for_timeout(2500)
        pg.fill('#promptInput', '경제 전망 보고서 파일을 바탕으로 내용 정리해서 ppt로 만들어줘')
        pg.click('[data-act="prompt-run"]')
        pg.wait_for_timeout(2000)
        st = pg.evaluate('''() => { const s = ATC_APP.state, fp = s.filePlan;
            return { plan: fp ? fp.mode : null, docs: s.prompt ? s.prompt.docs : null,
                     sections: fp && fp.sections ? fp.sections.length : 0, title: s.prompt && s.prompt.title }; }''')
        pg.screenshot(path=os.path.join(OUT, 'live-pdf-home.png'), full_page=True)
        r = pg.evaluate('() => ATC_APP.exportBase64("pptx")')
        ppt_path = os.path.join(OUT, 'live-경제전망.pptx')
        open(ppt_path, 'wb').write(base64.b64decode(r['b64']))
        ppt = pptx_text(ppt_path)
        if st['plan'] != 'doc' or 'pptx' not in (st['docs'] or []):
            problems.append('라이브 PDF: 계획/문서 종류 이상 %s' % st)
        for kw in ('경제', '성장률', '반도체', '2.9'):
            if kw not in ppt['text']:
                problems.append('라이브 PDF: PPT에 "%s" 없음' % kw)
        for bad in ('전사 운영 점검', '한울상사'):
            if bad in ppt['text']:
                problems.append('라이브 PDF: 고정 문구 "%s"' % bad)
        print('LIVE PDF plan=%s docs=%s sections=%s slides=%d' % (st['plan'], st['docs'], st['sections'], ppt['slides']))

        # 2) 성적표 → 판정 XLSX
        pg.evaluate('''() => { const s = ATC_APP.state;
            s.tables = []; s.docs = []; s.metrics = null; s.generic = null; s.doc = null;
            s.prompt = null; s.filePlan = null; s.mode = 'data'; s.view = 'home'; ATC_APP.render(); }''')
        pg.set_input_files('#fileInput', os.path.join(FIX, '3학년_성적.xlsx'))
        pg.wait_for_timeout(2500)
        pg.fill('#promptInput', '해당 파일을 80점 이상이면 합격 80점 미만이면 불합격 나눠줘')
        pg.click('[data-act="prompt-run"]')
        pg.wait_for_timeout(2000)
        st2 = pg.evaluate('''() => { const s = ATC_APP.state, fp = s.filePlan;
            return { plan: fp ? fp.mode : null, rows: fp && fp.table ? fp.table.rows.length : 0,
                     added: fp && fp.table ? fp.table.added.map(a => a.name) : [], target: fp && fp.table ? fp.table.targetName : null }; }''')
        pg.screenshot(path=os.path.join(OUT, 'live-xlsx-home.png'), full_page=True)
        r = pg.evaluate('() => ATC_APP.exportBase64("xlsx")')
        xls_path = os.path.join(OUT, 'live-성적판정.xlsx')
        open(xls_path, 'wb').write(base64.b64decode(r['b64']))
        wb, wbv = open_xlsx(xls_path)
        ws = wb[wb.sheetnames[0]]
        head = [c.value for c in ws[4]]
        cached = [wbv[wb.sheetnames[0]].cell(r2, 9).value for r2 in range(5, 20)]
        if st2['plan'] != 'data' or st2['rows'] != 15 or st2['added'] != ['판정']:
            problems.append('라이브 XLSX: 계획 이상 %s' % st2)
        if head != ['반', '번호', '이름', '국어', '영어', '수학', '과학', '총점', '판정']:
            problems.append('라이브 XLSX: 머리글 %s' % head)
        if ws.cell(5, 9).value != '=IF(D5="","",IF(D5>=80,"합격","불합격"))':
            problems.append('라이브 XLSX: 판정 수식 %s' % ws.cell(5, 9).value)
        if cached.count('합격') != 10 or cached.count('불합격') != 5:
            problems.append('라이브 XLSX: 판정 캐시 %s' % cached)
        print('LIVE XLSX plan=%s rows=%s added=%s 합격=%d' % (st2['plan'], st2['rows'], st2['added'], cached.count('합격')))

        # 3) 모바일 화면
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.goto(LIVE + '?v=m', wait_until='networkidle')
        mp.set_input_files('#fileInput', os.path.join(FIX, '3학년_성적.xlsx'))
        mp.wait_for_timeout(2500)
        mp.fill('#promptInput', '해당 파일을 80점 이상이면 합격 80점 미만이면 불합격 나눠줘')
        mp.click('[data-act="prompt-run"]')
        mp.wait_for_timeout(1800)
        sw = mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
        if sw[0] > sw[1] + 2:
            problems.append('라이브 모바일 가로 스크롤 %s' % sw)
        mp.screenshot(path=os.path.join(OUT, 'live-mobile-390.png'), full_page=True)

        b.close()

    print('페이지·콘솔 오류:', errors[:6] if errors else '없음')
    print('문제:', problems if problems else '없음')
    return 1 if problems or errors else 0


if __name__ == '__main__':
    sys.exit(main())
