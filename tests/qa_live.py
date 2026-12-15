#!/usr/bin/env python3
"""AI TEAM COMMAND — 라이브(Pages) 최종 검증."""
import base64
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out')
URL = 'https://miracle2617.github.io/ai-team-command/'


def main():
    from playwright.sync_api import sync_playwright
    errors, logs = [], []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        pg = ctx.new_page()
        pg.on('pageerror', lambda e: errors.append(str(e)))
        pg.on('console', lambda m: logs.append((m.type, m.text)) if m.type == 'error' else None)
        pg.goto(URL, wait_until='networkidle')
        pg.wait_for_timeout(600)
        pg.screenshot(path=os.path.join(OUT, '50-live-empty-1440.png'), full_page=True)

        pg.click('[data-act="sample"]')
        pg.wait_for_timeout(900)
        pg.screenshot(path=os.path.join(OUT, '51-live-home-1440.png'), full_page=True)
        print('desktop scroll', pg.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))

        for view, name in [('dept', '52-live-dept'), ('gaps', '53-live-gaps'), ('decide', '54-live-decide'), ('docs', '55-live-docs'), ('advanced', '56-live-advanced')]:
            pg.click(f'.tab[data-view="{view}"]')
            pg.wait_for_timeout(400)
            pg.screenshot(path=os.path.join(OUT, f'{name}-1440.png'), full_page=True)
            print(view, pg.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))

        # 라이브에서 실제 파일 생성
        pg.click('.tab[data-view="home"]')
        for k in ('xlsx', 'docx', 'pptx'):
            r = pg.evaluate(f'() => ATC_APP.exportBase64("{k}")')
            path = os.path.join(OUT, 'docs', f'live.{k}')
            with open(path, 'wb') as f:
                f.write(base64.b64decode(r['b64']))
            print('live export', k, r['size'])

        # 규칙 프롬프트
        pg.evaluate('() => { document.getElementById("promptInput").value = "수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로 만들어줘"; }')
        pg.click('[data-act="prompt-run"]')
        pg.wait_for_timeout(600)
        pg.screenshot(path=os.path.join(OUT, '57-live-prompt-1440.png'), full_page=True)
        r = pg.evaluate('() => ATC_APP.exportBase64("xlsx")')
        with open(os.path.join(OUT, 'docs', 'live-rule.xlsx'), 'wb') as f:
            f.write(base64.b64decode(r['b64']))
        print('live rule export', r['size'])

        # 피벗 · 대시보드 (라이브)
        pg.evaluate('() => ATC_APP.runPrompt("지점별·월별 피벗 분석 대시보드 만들어줘")')
        pg.wait_for_timeout(900)
        pg.screenshot(path=os.path.join(OUT, '57b-live-pivot-1440.png'), full_page=True)
        print('pivot scroll', pg.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))
        print('pivot plan', pg.evaluate('() => { const p = ATC_APP.state.prompt; return p.excelPlan ? [p.excelPlan.sheets.length, p.excelPlan.charts.length] : null; }'))
        r = pg.evaluate('() => ATC_APP.exportBase64("xlsx")')
        with open(os.path.join(OUT, 'docs', 'live-pivot.xlsx'), 'wb') as f:
            f.write(base64.b64decode(r['b64']))
        print('live pivot export', r['size'])
        tabs = pg.query_selector_all('.sheet-tab')
        if len(tabs) > 3:
            tabs[3].click()
            pg.wait_for_timeout(300)
            pg.screenshot(path=os.path.join(OUT, '57c-live-dashboard-1440.png'), full_page=True)

        # 모바일
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.goto(URL, wait_until='networkidle')
        mp.click('[data-act="sample"]')
        mp.wait_for_timeout(800)
        mp.screenshot(path=os.path.join(OUT, '58-live-home-390.png'), full_page=True)
        print('mobile scroll', mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))
        mp.click('.tab[data-view="docs"]')
        mp.wait_for_timeout(400)
        mp.screenshot(path=os.path.join(OUT, '59-live-docs-390.png'), full_page=True)
        print('mobile docs scroll', mp.evaluate('() => [document.documentElement.scrollWidth, innerWidth]'))

        b.close()
    print('pageerrors', errors)
    print('console errors', logs[:5])
    return 1 if errors or logs else 0


if __name__ == '__main__':
    sys.exit(main())
