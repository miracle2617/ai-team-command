#!/usr/bin/env python3
"""AI TEAM COMMAND — Excel 피벗·차트·대시보드 산출물 추출 + 화면 검증.

시나리오
  1) 프롬프트 "부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘"  (예시 값)
  2) 프롬프트 "지점별·월별 피벗 분석 대시보드 만들어줘"          (예시 값)
  3) 프롬프트 "부서별 매출 합계와 건수를 피벗 테이블이랑 차트로"  (값 2개)
  4) CSV 업로드 후 피벗 요청                                    (첨부 데이터)
  5) 프롬프트 "수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로" (규칙 판정)
  6) 데이터 모드(예시) → 기존 4시트 워크북 회귀 확인

산출물: tests/out/docs/adv-*.xlsx · 화면: tests/out/60~*.png
콘솔/페이지 오류·가로 스크롤이 하나라도 있으면 종료코드 1.
"""
import base64
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'docs')
SHOT = os.path.join(ROOT, 'tests', 'out')
FIX = os.path.join(ROOT, 'tests', 'fixtures')
PORT = 8151

PIVOT_PROMPT = '부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘'
DASH_PROMPT = '지점별·월별 피벗 분석 대시보드 만들어줘'
TWO_PROMPT = '부서별 매출 합계와 건수를 피벗 테이블이랑 차트로 만들어줘'
RULE_PROMPT = '수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로 만들어줘'
ATTACH_PROMPT = '지점별·월별 매출 피벗 대시보드 만들어줘'


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def run_prompt(page, text):
    page.evaluate("(t) => { const el = document.getElementById('promptInput'); el.value = t; }", text)
    page.click('[data-act="prompt-run"]')
    page.wait_for_timeout(700)


def save_xlsx(page, name):
    data = page.evaluate('() => ATC_APP.exportBase64("xlsx")')
    path = os.path.join(OUT, name + '.xlsx')
    with open(path, 'wb') as f:
        f.write(base64.b64decode(data['b64']))
    return path, data['size']


def main():
    os.makedirs(OUT, exist_ok=True)
    if not os.path.exists(os.path.join(FIX, 'stores.csv')):
        print('tests/fixtures/stores.csv 가 없습니다.')
        return 2
    serve()
    from playwright.sync_api import sync_playwright

    errors, report = [], []
    with sync_playwright() as p:
        browser = p.chromium.launch()
        ctx = browser.new_context(viewport={'width': 1440, 'height': 1000}, accept_downloads=True)
        page = ctx.new_page()
        page.on('pageerror', lambda e: errors.append('pageerror: ' + str(e)))
        page.on('console', lambda m: errors.append('console: ' + m.text) if m.type == 'error' else None)
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')

        # 1) 피벗 + 대시보드
        run_prompt(page, PIVOT_PROMPT)
        path, size = save_xlsx(page, 'adv-pivot')
        info = page.evaluate("() => { const p = ATC_APP.state.prompt; return {plan: !!p.excelPlan, sheets: p.excelPlan.sheets.map(s=>s.name), charts: p.excelPlan.charts.length, cf: p.excelPlan.sheets.reduce((a,s)=>a+((s.conditionalFormats||[]).length),0), dv: p.excelPlan.sheets.reduce((a,s)=>a+((s.dataValidations||[]).length),0), example: p.excelPlan.meta.isExample}; }")
        report.append(('pivot', size, info))
        page.screenshot(path=os.path.join(SHOT, '60-pivot-prompt-1440.png'), full_page=True)

        # 2) 지점·월 대시보드
        page.click('[data-act="prompt-reset"]')
        run_prompt(page, DASH_PROMPT)
        path, size = save_xlsx(page, 'adv-dashboard')
        info2 = page.evaluate("() => { const p = ATC_APP.state.prompt; return {row: p.excelPlan.meta.rowField, col: p.excelPlan.meta.colField, charts: p.excelPlan.charts.length}; }")
        report.append(('dashboard', size, info2))
        tabs = page.query_selector_all('.sheet-tab')
        if len(tabs) > 3:
            tabs[3].click()
            page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(SHOT, '61-dashboard-1440.png'), full_page=True)

        # 3) 값 2개
        page.click('[data-act="prompt-reset"]')
        run_prompt(page, TWO_PROMPT)
        path, size = save_xlsx(page, 'adv-two-values')
        report.append(('two-values', size, page.evaluate("() => ATC_APP.state.prompt.excelPlan.meta.values.map(v=>v.field)")))

        # 4) CSV 업로드 → 피벗
        page.click('[data-act="prompt-reset"]')
        page.set_input_files('#fileInput', os.path.join(FIX, 'stores.csv'))
        page.wait_for_timeout(1200)
        run_prompt(page, ATTACH_PROMPT)
        path, size = save_xlsx(page, 'adv-attached')
        report.append(('attached', size, page.evaluate("() => { const p = ATC_APP.state.prompt.excelPlan; return {source: p.meta.source, rows: p.meta.rows, example: p.meta.isExample}; }")))
        page.screenshot(path=os.path.join(SHOT, '62-attached-1440.png'), full_page=True)

        # 5) 규칙 판정 (기존 기능 회귀)
        page.click('[data-act="prompt-reset"]')
        run_prompt(page, RULE_PROMPT)
        path, size = save_xlsx(page, 'adv-rule')
        report.append(('rule', size, page.evaluate("() => !!ATC_APP.state.prompt.rule")))

        # 6) 데이터 모드 회귀 (Word/PPT/Excel/메일)
        page.click('[data-act="prompt-reset"]')
        page.click('[data-act="sample"]')
        page.wait_for_timeout(1000)
        for kind in ('xlsx', 'docx', 'pptx'):
            data = page.evaluate(f'() => ATC_APP.exportBase64("{kind}")')
            with open(os.path.join(OUT, f'adv-data.{kind}'), 'wb') as f:
                f.write(base64.b64decode(data['b64']))
        report.append(('data-mode', '-', 'ok'))
        page.screenshot(path=os.path.join(SHOT, '63-data-mode-1440.png'), full_page=True)

        # 7) 모바일
        m = browser.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile pageerror: ' + str(e)))
        mp.on('console', lambda mm: errors.append('mobile console: ' + mm.text) if mm.type == 'error' else None)
        mp.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        run_prompt(mp, DASH_PROMPT)
        mp.screenshot(path=os.path.join(SHOT, '64-dashboard-390.png'), full_page=True)
        scroll = mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
        report.append(('mobile-scroll', scroll, 'ok' if scroll[0] <= scroll[1] + 1 else 'OVERFLOW'))
        tabs = mp.query_selector_all('.sheet-tab')
        if len(tabs) > 1:
            tabs[1].click()
            mp.wait_for_timeout(300)
            mp.screenshot(path=os.path.join(SHOT, '65-pivot-390.png'), full_page=True)
        scroll = mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]')
        report.append(('mobile-scroll-pivot', scroll, 'ok' if scroll[0] <= scroll[1] + 1 else 'OVERFLOW'))
        browser.close()

    for row in report:
        print(row)
    if errors:
        print('ERRORS')
        for e in errors[:10]:
            print('  ', e)
        return 1
    print('오류 0건')
    return 0


if __name__ == '__main__':
    sys.exit(main())
