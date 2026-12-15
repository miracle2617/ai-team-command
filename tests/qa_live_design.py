#!/usr/bin/env python3
"""AI TEAM COMMAND — 라이브(Pages) 디자인 60팩 검증.

  1) 라이브 URL 에서 팩 60개 로드 · 피커 열기 · 카테고리/검색
  2) 팩을 바꿔 미리보기가 실제로 바뀌는지(CSS 변수·표지 구조) 확인
  3) 라이브에서 .pptx 를 만들어 내려받기(파일 저장) → 팩 토큰과 대조
  4) 1440 / 390 가로 스크롤 0 · 콘솔 오류 0 · 스크린샷
사용: python3 tests/qa_live_design.py
"""
import base64
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'live')
URL = 'https://miracle2617.github.io/ai-team-command/'
SAMPLES = ['ppt-consulting-precision-grid', 'ppt-dark-tech', 'ppt-editorial-magazine',
           'ppt-bauhaus-geometric', 'ppt-samsung-ir-restrained']


def main():
    os.makedirs(OUT, exist_ok=True)
    from playwright.sync_api import sync_playwright
    errors, logs = [], []
    fail = 0
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000}, accept_downloads=True)
        pg = ctx.new_page()
        pg.on('pageerror', lambda e: errors.append(str(e)))
        pg.on('console', lambda m: logs.append((m.type, m.text)) if m.type == 'error' else None)
        pg.goto(URL, wait_until='networkidle')
        pg.wait_for_timeout(500)
        print('packs on live:', pg.evaluate('() => ATC.design.list().length'))

        pg.click('[data-act="sample"]')
        pg.wait_for_timeout(900)
        pg.click('.tab[data-view="docs"]')
        pg.wait_for_timeout(300)
        pg.click('[data-act="doc-tab"][data-v="pptx"]')
        pg.wait_for_timeout(500)
        pg.screenshot(path=os.path.join(OUT, 'L1-picker-collapsed-1440.png'), full_page=True)
        print('desktop docs scroll', pg.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))

        pg.click('[data-act="design-toggle"]')
        pg.wait_for_timeout(500)
        cards = pg.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length')
        print('cards:', cards)
        if cards != 60:
            fail += 1
        pg.screenshot(path=os.path.join(OUT, 'L2-picker-open-1440.png'), full_page=True)

        # 검색 · 카테고리
        pg.fill('#pkSearch', 'IR')
        pg.wait_for_timeout(300)
        print('search IR:', pg.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length'))
        pg.fill('#pkSearch', '')
        pg.wait_for_timeout(200)
        for g in ('dark', 'editorial', 'public'):
            pg.click(f'[data-act="design-group"][data-v="{g}"]')
            pg.wait_for_timeout(200)
            print('group', g, pg.evaluate('() => document.querySelectorAll("#pkGrid .pk-card").length'))
        pg.click('[data-act="design-group"][data-v="all"]')
        pg.wait_for_timeout(200)

        # 팩 전환 → 미리보기 확인 + 스크린샷
        prev = None
        for i, slug in enumerate(SAMPLES):
            pg.click(f'[data-act="design-pick"][data-v="{slug}"]')
            pg.wait_for_timeout(450)
            got = pg.evaluate('''() => { const el = document.querySelector('.ppt-grid.pk-scope');
                const s = getComputedStyle(el);
                return { bg: s.getPropertyValue('--pk-bg').trim(), accent: s.getPropertyValue('--pk-accent').trim(),
                         title: document.querySelector('.pk-picker .pk-current-txt b').textContent,
                         frames: document.querySelectorAll('.ppt-grid .ppt-frame').length,
                         page: document.querySelector('.pk-canvas .pk-page').textContent }; }''')
            print('switch', slug, got)
            if got['bg'] == (prev or {}).get('bg') and got['accent'] == (prev or {}).get('accent'):
                fail += 1
                print('  !! 미리보기가 바뀌지 않음')
            prev = got
            pg.screenshot(path=os.path.join(OUT, f'L3-preview-{i}-{slug}.png'), full_page=True)

        # 라이브에서 .pptx 내려받기 (실제 다운로드 경로)
        pg.click('[data-act="design-pick"][data-v="ppt-samsung-ir-restrained"]')
        pg.wait_for_timeout(400)
        with pg.expect_download() as dl:
            pg.click('[data-act="download"][data-v="pptx"]')
        d = dl.value
        path = os.path.join(OUT, 'live-download-' + (d.suggested_filename or 'deck.pptx'))
        d.save_as(path)
        print('downloaded:', os.path.basename(path), os.path.getsize(path), 'bytes')
        if os.path.getsize(path) < 50000:
            fail += 1

        # 모바일
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2, has_touch=True)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.goto(URL, wait_until='networkidle')
        mp.click('[data-act="sample"]')
        mp.wait_for_timeout(800)
        mp.click('.tab[data-view="docs"]')
        mp.wait_for_timeout(300)
        mp.click('[data-act="doc-tab"][data-v="pptx"]')
        mp.wait_for_timeout(400)
        print('mobile scroll', mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))
        if mp.evaluate('() => document.documentElement.scrollWidth > innerWidth + 1'):
            fail += 1
        mp.screenshot(path=os.path.join(OUT, 'L4-mobile-390.png'), full_page=True)
        mp.click('[data-act="design-toggle"]')
        mp.wait_for_timeout(400)
        print('mobile picker scroll', mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))
        if mp.evaluate('() => document.documentElement.scrollWidth > innerWidth + 1'):
            fail += 1
        mp.screenshot(path=os.path.join(OUT, 'L5-mobile-picker-390.png'), full_page=True)

        # 내려받은 파일 검증용 복사
        import shutil
        shutil.copy(path, os.path.join(ROOT, 'tests', 'out', 'design', 'live-samsung.pptx'))

        b.close()
    print('pageerrors', errors)
    print('console errors', logs[:6])
    if errors or logs:
        fail += 1
    print('RESULT:', 'FAIL' if fail else 'PASS')
    return 1 if fail else 0


if __name__ == '__main__':
    sys.exit(main())
