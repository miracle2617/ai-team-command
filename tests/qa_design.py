#!/usr/bin/env python3
"""AI TEAM COMMAND — 디자인 팩 60종 로컬 점검.

  1) 화면: 콘솔 오류 0 · 가로 스크롤 0 · 피커 카드 60개 · 검색/카테고리 동작 · 미리보기 전환
  2) 파일: 60팩 각각 .pptx 생성 → tests/out/design/<slug>.pptx 로 저장
  3) 스크린샷: 피커 열린 화면, 서로 다른 팩의 미리보기
사용: python3 tests/qa_design.py [--no-export]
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
OUT = os.path.join(ROOT, 'tests', 'out', 'design')
PORT = 8141


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                      '.js': 'text/javascript', '.webp': 'image/webp', '.svg': 'image/svg+xml'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def main():
    do_export = '--no-export' not in sys.argv
    os.makedirs(OUT, exist_ok=True)
    httpd = serve()
    from playwright.sync_api import sync_playwright
    errors, console = [], []
    fail = 0
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000}, device_scale_factor=1)
        page = ctx.new_page()
        page.on('console', lambda m: console.append((m.type, m.text)) if m.type in ('error', 'warning') else None)
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        page.wait_for_timeout(300)

        # 데이터 넣고 문서 화면으로
        page.click('[data-act="sample"]')
        page.wait_for_timeout(800)
        page.click('.tab[data-view="docs"]')
        page.wait_for_timeout(300)
        page.click('[data-act="doc-tab"][data-v="pptx"]')
        page.wait_for_timeout(500)

        total = page.evaluate('() => ATC.design.list().length')
        print('design packs in app:', total)
        if total != 60:
            fail += 1
            print('!! 팩 수가 60이 아님')

        print('thumb img:', page.evaluate('() => { const i = document.querySelector(".pk-picker .pk-thumb img"); return i ? [i.getAttribute("src"), i.naturalWidth] : null }'))
        page.screenshot(path=os.path.join(OUT, '01-picker-collapsed-1440.png'), full_page=True)

        # 피커 열기
        page.click('[data-act="design-toggle"]')
        page.wait_for_timeout(400)
        cards = page.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length')
        print('cards:', cards)
        if cards != 60:
            fail += 1
        page.screenshot(path=os.path.join(OUT, '02-picker-open-1440.png'), full_page=True)

        # 검색
        page.fill('#pkSearch', '다크')
        page.wait_for_timeout(300)
        n_dark = page.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length')
        print('search 다크:', n_dark)
        page.fill('#pkSearch', '세리프')
        page.wait_for_timeout(300)
        n_serif = page.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length')
        print('search 세리프:', n_serif)
        page.fill('#pkSearch', 'zzzz')
        page.wait_for_timeout(250)
        empty = page.evaluate('() => !!document.querySelector(".pk-empty")')
        print('empty state:', empty)
        page.fill('#pkSearch', '')
        page.wait_for_timeout(250)

        # 카테고리
        groups = page.evaluate('() => ATC.design.groups().map(g => g.id)')
        counts = {}
        for g in groups:
            page.click(f'[data-act="design-group"][data-v="{g}"]')
            page.wait_for_timeout(180)
            counts[g] = page.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length')
        print('group counts:', counts)
        if sum(counts.values()) != 60:
            fail += 1
            print('!! 카테고리 합계가 60이 아님')

        # 추천 필터
        page.click('[data-act="design-group"][data-v="rec"]')
        page.wait_for_timeout(200)
        print('recommended:', page.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length'))
        page.click('[data-act="design-group"][data-v="all"]')
        page.wait_for_timeout(200)

        # 팩 선택 → 미리보기 전환 확인
        samples = ['ppt-consulting-precision-grid', 'ppt-dark-tech', 'ppt-editorial-magazine',
                   'ppt-bauhaus-geometric', 'ppt-samsung-ir-restrained', 'ppt-kakao-friendly-card-news']
        for i, slug in enumerate(samples):
            page.evaluate('(id) => { ATC_APP.state.pptDesign = id; ATC_APP.render(); }', slug)
            page.wait_for_timeout(320)
            vars_ = page.evaluate('() => { const el = document.querySelector(".ppt-grid.pk-scope"); if (!el) return null; const s = getComputedStyle(el); return [s.getPropertyValue("--pk-bg").trim(), s.getPropertyValue("--pk-accent").trim(), s.getPropertyValue("--pk-head").trim().slice(0, 24)] }')
            print('apply', slug, vars_)
            page.screenshot(path=os.path.join(OUT, f'03-preview-{i}-{slug}.png'), full_page=True)

        page.evaluate('() => { ATC_APP.state.pptDesign = ATC.design.defaultId(); ATC_APP.render(); }')
        page.wait_for_timeout(250)

        # 모바일
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2, has_touch=True)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        mp.click('[data-act="sample"]')
        mp.wait_for_timeout(700)
        mp.click('.tab[data-view="docs"]')
        mp.wait_for_timeout(300)
        mp.click('[data-act="doc-tab"][data-v="pptx"]')
        mp.wait_for_timeout(400)
        print('mobile scroll', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
        if mp.evaluate('() => document.documentElement.scrollWidth > window.innerWidth + 1'):
            fail += 1
            print('!! 모바일 가로 스크롤')
        mp.screenshot(path=os.path.join(OUT, '04-mobile-390.png'), full_page=True)
        mp.click('[data-act="design-toggle"]')
        mp.wait_for_timeout(400)
        mp.screenshot(path=os.path.join(OUT, '05-mobile-picker-390.png'), full_page=True)
        print('mobile picker scroll', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))

        # 60팩 .pptx 생성
        if do_export:
            ids = page.evaluate('() => ATC.design.list().map(p => p.id)')
            written = []
            for slug in ids:
                data = page.evaluate('''(id) => {
                    ATC_APP.state.pptDesign = id;
                    const r = ATC_APP.exportBase64('pptx');
                    return { b64: r.b64, size: r.size, name: r.name };
                }''', slug)
                path = os.path.join(OUT, slug + '.pptx')
                with open(path, 'wb') as f:
                    f.write(base64.b64decode(data['b64']))
                written.append((slug, data['size']))
            print('exported:', len(written), 'files · bytes', sum(w[1] for w in written))
            json.dump(written, open(os.path.join(OUT, 'sizes.json'), 'w'))

        b.close()
    httpd.shutdown()
    print('errors:', errors)
    print('console:', console[:8])
    if errors:
        fail += 1
    print('RESULT:', 'FAIL' if fail else 'PASS')
    return 1 if fail else 0


if __name__ == '__main__':
    sys.exit(main())
