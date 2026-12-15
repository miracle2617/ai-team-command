#!/usr/bin/env python3
"""AI TEAM COMMAND — 보안 점검.

  1) CSP 메타 태그 · 외부 CDN/스크립트 0건 · 인라인 핸들러 0건
  2) 업로드 파일 셀에 섞인 스크립트가 실행되지 않는지(XSS)
  3) API 키가 URL·콘솔·화면에 노출되지 않는지
  4) 외부 전송 전 승인 게이트 · 읽기 전용/DELETE 가드레일
"""
import functools
import http.server
import os
import re
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PORT = 8137
XSS_CSV = '''날짜,채널,지출,리드,MQL,SQL
2026-12-14,"<img src=x onerror=""window.__xss=1"">",1000,10,5,2
2026-12-14,"<script>window.__xss=2</script>",1000,10,5,2
'''


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def static_checks():
    problems = []
    html = open(os.path.join(ROOT, 'index.html'), encoding='utf-8').read()
    if 'Content-Security-Policy' not in html:
        problems.append('CSP 메타 태그 없음')
    if "script-src 'self'" not in html:
        problems.append("CSP script-src 'self' 없음")
    if re.search(r'<script[^>]+src="https?://', html):
        problems.append('외부 스크립트 태그 발견')
    if re.search(r'<link[^>]+href="https?://', html):
        problems.append('외부 스타일/폰트 발견')
    if re.search(r'\son\w+\s*=', html):
        problems.append('인라인 이벤트 핸들러 발견')
    for base, _, files in os.walk(os.path.join(ROOT, 'js')):
        for f in files:
            src = open(os.path.join(base, f), encoding='utf-8').read()
            for m in re.finditer(r'''(?:src|href)\s*=\s*["']https?://[^"']+''', src):
                problems.append(f'{f}: 외부 리소스 참조 {m.group(0)[:60]}')
            if 'eval(' in src:
                problems.append(f'{f}: eval 사용')
    css = open(os.path.join(ROOT, 'css', 'app.css'), encoding='utf-8').read()
    if re.search(r'@import\s+url\(["\']?https?://', css):
        problems.append('CSS 외부 @import')
    return problems


def main():
    problems = static_checks()
    fixture = os.path.join(ROOT, 'tests', 'fixtures', 'xss.csv')
    os.makedirs(os.path.dirname(fixture), exist_ok=True)
    with open(fixture, 'w', encoding='utf-8') as f:
        f.write(XSS_CSV)

    httpd = serve()
    from playwright.sync_api import sync_playwright
    console = []
    xss = []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 900})
        page = ctx.new_page()
        page.on('console', lambda m: console.append(m.text))
        page.on('pageerror', lambda e: problems.append('pageerror: ' + str(e)))
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')

        # 3) 키 노출 — 커넥터에 가짜 토큰을 넣고 요청을 조립
        page.evaluate("""() => {
          const inst = ATC.connectors.instance('gmail', 'send');
          inst.auth.token = 'SECRET-TOKEN-123';
          inst.values = {};
          const req = ATC.connectors.buildRequest(inst, {});
          window.__sec = {
            url: req.url,
            headers: ATC.connectors.maskHeaders(req.headers),
            mask: ATC.connectors.MASK,
            post: ATC.connectors.guard(inst, req),
            del: ATC.connectors.guard(inst, { method: 'DELETE', url: req.url, headers: {}, missing: [] })
          };
        }""")
        sec = page.evaluate('() => window.__sec')
        if 'SECRET-TOKEN-123' in sec['url']:
            problems.append('토큰이 URL 에 들어감')
        if 'SECRET-TOKEN-123' in str(sec['headers']):
            problems.append('마스킹된 헤더에 토큰 노출')
        if '••' not in str(sec['headers'].get('Authorization', '')):
            problems.append('Authorization 마스킹 실패: ' + str(sec['headers']))
        if not sec['post'].get('needsApproval'):
            problems.append('쓰기(POST) 요청에 승인 게이트 없음')
        if not sec['del'].get('blocked'):
            problems.append('DELETE 차단 가드레일 없음')

        # 2) XSS — 악성 셀이 든 CSV 업로드
        page.set_input_files('#fileInput', fixture)
        page.wait_for_timeout(900)
        page.click('.tab[data-view="dept"]')
        page.wait_for_timeout(400)
        xss.append(page.evaluate('() => window.__xss || null'))
        injected = page.evaluate('() => document.querySelectorAll("#main img, #main script").length')
        if injected:
            problems.append(f'주입된 img/script 요소 {injected}개')
        body_text = page.evaluate('() => document.querySelector("#main").innerText')
        if 'onerror' in body_text and '<img' in body_text:
            pass  # 텍스트로 이스케이프되어 보이는 것은 정상

        # 콘솔에 토큰이 찍히지 않았는지
        if any('SECRET-TOKEN-123' in c for c in console):
            problems.append('콘솔에 토큰 출력')

        # 승인 카드 동작 (외부 전송은 하지 않음 — 게이트만 확인)
        page.click('.tab[data-view="advanced"]')
        page.wait_for_timeout(300)
        page.evaluate('() => { const d = document.getElementById("acc-connectors"); if (d) d.open = true; }')
        page.wait_for_timeout(200)
        page.click('[data-act="connector-open"][data-v="slack"]')
        page.wait_for_timeout(300)
        has_switch = page.evaluate('() => !!document.querySelector("[data-conn-policy]")')
        if not has_switch:
            problems.append('읽기 전용 안전장치 UI 없음')

        b.close()
    httpd.shutdown()

    print('정적 검사:', '이상 없음' if not static_checks() else static_checks())
    print('XSS 실행값:', xss)
    print('토큰 URL 포함:', 'SECRET-TOKEN-123' in sec['url'])
    print('마스킹 헤더:', sec['headers'])
    print('POST 승인 필요:', sec['post'].get('needsApproval'), '| DELETE 차단:', sec['del'].get('blocked'))
    print('콘솔 로그 수:', len(console))
    print('\n문제:', len(problems))
    for p_ in problems:
        print(' -', p_)
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
