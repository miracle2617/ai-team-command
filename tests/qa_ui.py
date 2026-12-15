#!/usr/bin/env python3
"""AI TEAM COMMAND — 로컬 화면 점검 (콘솔 오류 0 · 가로 스크롤 0 · 스크린샷)."""
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PORT = 8131


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def main():
    out = os.path.join(ROOT, 'tests', 'out')
    os.makedirs(out, exist_ok=True)
    httpd = serve()
    from playwright.sync_api import sync_playwright
    errors, logs = [], []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000}, device_scale_factor=1)
        page = ctx.new_page()
        page.on('console', lambda m: logs.append((m.type, m.text)) if m.type in ('error', 'warning') else None)
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        page.wait_for_timeout(400)
        page.screenshot(path=os.path.join(out, '01-empty-1440.png'), full_page=True)

        page.click('[data-act="sample"]')
        page.wait_for_timeout(900)
        page.screenshot(path=os.path.join(out, '02-home-1440.png'), full_page=True)

        print('scrollWidth', page.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
        print('kpi', page.evaluate('() => document.querySelectorAll(".kpi").length'))
        print('gaps', page.evaluate('() => document.querySelectorAll(".gap-row").length'))

        for view, name in [('dept', '03-dept'), ('gaps', '04-gaps'), ('decide', '05-decide'), ('docs', '06-docs'), ('advanced', '07-advanced')]:
            page.click(f'.tab[data-view="{view}"]')
            page.wait_for_timeout(350)
            page.screenshot(path=os.path.join(out, f'{name}-1440.png'), full_page=True)
            print(view, 'scroll', page.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))

        # 모바일
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2, is_mobile=False, has_touch=True)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile:' + str(e)))
        mp.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        mp.click('[data-act="sample"]')
        mp.wait_for_timeout(700)
        mp.screenshot(path=os.path.join(out, '11-home-390.png'), full_page=True)
        print('mobile scroll', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
        mp.click('.tab[data-view="docs"]')
        mp.wait_for_timeout(400)
        mp.screenshot(path=os.path.join(out, '12-docs-390.png'), full_page=True)
        print('mobile docs scroll', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))

        # 문서 미리보기 탭
        page.click('.tab[data-view="docs"]')
        page.wait_for_timeout(400)
        page.screenshot(path=os.path.join(out, '08-docs-word-1440.png'), full_page=True)
        page.click('[data-act="doc-tab"][data-v="pptx"]')
        page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(out, '09-docs-ppt-1440.png'), full_page=True)
        page.click('[data-act="doc-tab"][data-v="xlsx"]')
        page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(out, '10-docs-excel-1440.png'), full_page=True)

        # 프롬프트 모드
        page.click('.tab[data-view="home"]')
        page.evaluate('() => { document.getElementById("promptInput").value = "수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로 만들어줘"; }')
        page.click('[data-act="prompt-run"]')
        page.wait_for_timeout(500)
        page.screenshot(path=os.path.join(out, '13-prompt-1440.png'), full_page=True)
        page.click('.tab[data-view="docs"]')
        page.wait_for_timeout(400)
        page.screenshot(path=os.path.join(out, '14-prompt-excel-1440.png'), full_page=True)

        b.close()
    httpd.shutdown()
    print('errors:', errors)
    print('console:', logs[:10])
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
