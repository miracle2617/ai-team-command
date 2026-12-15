#!/usr/bin/env python3
"""미리보기 확대 점검 — 팩별 표지/본문/표 슬라이드를 1장씩 크게 캡처한다."""
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'design', 'zoom')
PORT = 8143
PACKS = sys.argv[1:] or ['ppt-consulting-precision-grid', 'ppt-dark-tech', 'ppt-editorial-magazine',
                         'ppt-bauhaus-geometric', 'ppt-glassmorphism', 'ppt-samsung-ir-restrained']


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                      '.js': 'text/javascript', '.webp': 'image/webp'}

    def log_message(self, *a):
        pass


def main():
    os.makedirs(OUT, exist_ok=True)
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1400, 'height': 1200}, device_scale_factor=2)
        page = ctx.new_page()
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        page.click('[data-act="sample"]')
        page.wait_for_timeout(700)
        page.click('.tab[data-view="docs"]')
        page.wait_for_timeout(250)
        page.click('[data-act="doc-tab"][data-v="pptx"]')
        page.wait_for_timeout(350)
        page.evaluate('() => { const g = document.querySelector(".ppt-grid"); if (g) { g.style.maxWidth = "1240px"; } }')
        for slug in PACKS:
            page.evaluate('(id) => { ATC_APP.state.pptDesign = id; ATC_APP.render(); }', slug)
            page.wait_for_timeout(300)
            page.evaluate('() => { const g = document.querySelector(".ppt-grid"); if (g) { g.style.maxWidth = "1240px"; } }')
            frames = page.locator('.ppt-grid .ppt-frame')
            n = frames.count()
            for i in range(min(n, 8)):
                frames.nth(i).scroll_into_view_if_needed()
                frames.nth(i).screenshot(path=os.path.join(OUT, f'{slug}-{i + 1}.png'))
            print(slug, 'frames', n)
        b.close()
    httpd.shutdown()


if __name__ == '__main__':
    main()
