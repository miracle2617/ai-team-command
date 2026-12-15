#!/usr/bin/env python3
"""AI TEAM COMMAND — 브라우저에서 실제 생성한 Office 파일을 꺼내 검증용으로 저장.

시나리오
  1) 데이터 모드(예시)                → xlsx / docx / pptx / mail
  2) 자연어 프롬프트(규칙, 데이터 없음) → 규칙 판정 xlsx (실수식)
  3) 자연어 프롬프트(규칙, CSV 첨부)   → 규칙 판정 xlsx (행마다 수식)
  4) 자연어 프롬프트(프로젝트 문서)     → xlsx / docx / pptx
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
FIX = os.path.join(ROOT, 'tests', 'fixtures')
PORT = 8133
RULE_PROMPT = '수학점수 80점 이상은 합격 80점 미만은 불합격을 엑셀파일로 만들어줘'
PROJECT_PROMPT = '신규 프로젝트 착수 보고서 PPT와 워드, 일정 엑셀 만들어줘'


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def save(page, prefix, kinds):
    written = []
    for k in kinds:
        data = page.evaluate(f'() => ATC_APP.exportBase64("{k}")')
        path = os.path.join(OUT, f'{prefix}.{k}')
        with open(path, 'wb') as f:
            f.write(base64.b64decode(data['b64']))
        written.append((path, data['size']))
    mail = page.evaluate('() => ATC_APP.mailData()')
    if mail and 'mail' in kinds:
        with open(os.path.join(OUT, f'{prefix}-mail.txt'), 'w', encoding='utf-8') as f:
            f.write('제목: ' + mail['subject'] + '\n\n' + mail['body'])
    return written


def main():
    os.makedirs(OUT, exist_ok=True)
    os.makedirs(FIX, exist_ok=True)
    csv_path = os.path.join(FIX, 'students.csv')
    if not os.path.exists(csv_path):
        with open(csv_path, 'w', encoding='utf-8-sig') as f:
            f.write('이름,수학점수\n홍길동,95\n김철수,82\n이영희,79\n박민수,64\n최지훈,91\n정수진,88\n')
    httpd = serve()
    from playwright.sync_api import sync_playwright

    written, errors = [], []
    with sync_playwright() as p:
        browser = p.chromium.launch()
        ctx = browser.new_context(viewport={'width': 1440, 'height': 1000}, accept_downloads=True)
        page = ctx.new_page()
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')

        # 1) 데이터 모드
        page.click('[data-act="sample"]')
        page.wait_for_timeout(800)
        written += save(page, 'data', ['xlsx', 'docx', 'pptx', 'mail'])

        # 2) 규칙 프롬프트 (데이터 없음)
        page.click('.tab[data-view="home"]')
        page.evaluate('() => { document.getElementById("promptInput").value = ' + repr(RULE_PROMPT) + '; }')
        page.click('[data-act="prompt-run"]')
        page.wait_for_timeout(600)
        written += save(page, 'rule-empty', ['xlsx', 'docx', 'mail'])
        rule_state = page.evaluate('() => ({rule: ATC_APP.state.prompt.rule, title: ATC_APP.state.prompt.title, rows: (ATC_APP.state.prompt.ruleRows||[]).length})')
        print('rule-empty:', rule_state)

        # 3) 규칙 + CSV 첨부
        page.click('.tab[data-view="home"]')
        page.click('[data-act="prompt-reset"]')
        page.wait_for_timeout(200)
        page.set_input_files('#fileInput', csv_path)
        page.wait_for_timeout(900)
        page.click('.tab[data-view="home"]')
        page.evaluate('() => { document.getElementById("promptInput").value = ' + repr(RULE_PROMPT) + '; }')
        page.click('[data-act="prompt-run"]')
        page.wait_for_timeout(600)
        written += save(page, 'rule-csv', ['xlsx'])
        print('rule-csv rows:', page.evaluate('() => (ATC_APP.state.prompt.ruleRows||[]).length'))

        # 4) 프로젝트 문서 프롬프트
        page.click('.tab[data-view="home"]')
        page.click('[data-act="prompt-reset"]')
        page.evaluate('() => { document.getElementById("promptInput").value = ' + repr(PROJECT_PROMPT) + '; }')
        page.click('[data-act="prompt-run"]')
        page.wait_for_timeout(600)
        written += save(page, 'project', ['xlsx', 'docx', 'pptx', 'mail'])
        print('project docs:', page.evaluate('() => ATC_APP.state.prompt.docs'))

        # 미리보기 스크린샷
        page.click('.tab[data-view="docs"]')
        page.wait_for_timeout(400)
        page.screenshot(path=os.path.join(ROOT, 'tests', 'out', '08-docx-preview.png'), full_page=True)
        page.click('[data-act="doc-tab"][data-v="pptx"]')
        page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(ROOT, 'tests', 'out', '09-pptx-preview.png'), full_page=True)
        page.click('[data-act="doc-tab"][data-v="xlsx"]')
        page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(ROOT, 'tests', 'out', '10-xlsx-preview.png'), full_page=True)

        browser.close()
    httpd.shutdown()

    for path, size in written:
        print(f'{os.path.relpath(path, ROOT):46s} {size/1024:8.1f} KB')
    if errors:
        print('페이지 오류:', errors)
        return 1
    print(f'{len(written)}개 파일 생성 완료')
    return 0


if __name__ == '__main__':
    sys.exit(main())
