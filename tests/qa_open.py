#!/usr/bin/env python3
"""AI TEAM COMMAND — 실물 파일 교차 열기 검사.

  · openpyxl / python-docx / python-pptx 로 실제로 열어 구조·수식·표·차트를 확인
  · PowerPoint 도형이 슬라이드 경계를 벗어나거나 겹치는지 계산
  · 규칙 판정표의 =IF / =COUNTIF / =AVERAGE 수식이 살아 있는지 확인
"""
import glob
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
DOCS = os.path.join(HERE, 'out', 'docs')


def check_xlsx(path):
    from openpyxl import load_workbook
    issues = []
    wb = load_workbook(path)
    formulas = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    formulas.append((ws.title, c.coordinate, c.value))
    charts = sum(len(getattr(ws, '_charts', [])) for ws in wb.worksheets)
    pivots = sum(len(getattr(ws, '_pivots', []) or []) for ws in wb.worksheets)
    cf = sum(len(ws.conditional_formatting) for ws in wb.worksheets)
    dv = sum(len(ws.data_validations.dataValidation) if ws.data_validations else 0 for ws in wb.worksheets)
    tables = sum(len(ws.tables) for ws in wb.worksheets)
    return {
        'sheets': wb.sheetnames,
        'formulas': formulas,
        'charts': charts,
        'pivots': pivots,
        'cf': cf,
        'dv': dv,
        'tables': tables,
        'freeze': [ws.freeze_panes for ws in wb.worksheets],
        'autofilter': [str(ws.auto_filter.ref) if ws.auto_filter and ws.auto_filter.ref else None for ws in wb.worksheets],
        'widths': [round(ws.column_dimensions['A'].width or 0, 1) for ws in wb.worksheets],
    }


def check_docx(path):
    import docx
    d = docx.Document(path)
    tables = []
    for t in d.tables:
        tables.append({'rows': len(t.rows), 'cols': len(t.columns), 'head': [c.text.strip()[:18] for c in t.rows[0].cells]})
    return {
        'paragraphs': len(d.paragraphs),
        'tables': tables,
        'header': d.sections[0].header.paragraphs[0].text if d.sections else '',
        'footer': d.sections[0].footer.paragraphs[0].text if d.sections else '',
        'has_page_break': any('w:br' in p._p.xml and 'page' in p._p.xml for p in d.paragraphs),
    }


def check_pptx(path):
    from pptx import Presentation
    from pptx.util import Emu
    prs = Presentation(path)
    W, H = prs.slide_width, prs.slide_height
    out = []
    issues = []
    for i, slide in enumerate(prs.slides, 1):
        charts = 0
        tables = 0
        boxes = []
        for sh in slide.shapes:
            if getattr(sh, 'has_chart', False):
                charts += 1
            if getattr(sh, 'has_table', False):
                tables += 1
            if sh.left is None or sh.top is None or sh.width is None or sh.height is None:
                continue
            if sh.left < 0 or sh.top < 0 or sh.left + sh.width > W + 1000 or sh.top + sh.height > H + 1000:
                issues.append(f'slide{i}: 경계 이탈 {sh.name} ({sh.left},{sh.top},{sh.width},{sh.height})')
            if sh.has_text_frame and sh.text_frame.text.strip():
                txt = sh.text_frame.text
                size = max([r.font.size.pt if r.font.size else 10 for p in sh.text_frame.paragraphs for r in p.runs] or [10])
                # 한글 1자 ≈ 글자크기*1.0, 영문 0.55 — 줄 수 추정
                units = sum(1.0 if ord(ch) > 0x2E80 else 0.55 for ch in txt)
                per_line = max(1.0, (sh.width / 914400) * 72 / max(size, 6) * 0.95)
                lines = 0
                for part in txt.split('\n'):
                    u = sum(1.0 if ord(ch) > 0x2E80 else 0.55 for ch in part)
                    lines += max(1, math.ceil(u / per_line))
                need = lines * size * 1.32 / 72 * 914400
                if need > sh.height * 1.35 and size >= 11:
                    issues.append(f'slide{i}: 텍스트 넘칠 수 있음 {sh.name} need={int(need)} h={sh.height} "{txt[:24]}"')
            if sh.has_text_frame and sh.text_frame.text.strip():
                boxes.append((sh.name, sh.left, sh.top, sh.width, sh.height))
        # 텍스트 상자끼리 겹침(같은 슬라이드)
        for a in range(len(boxes)):
            for b in range(a + 1, len(boxes)):
                n1, x1, y1, w1, h1 = boxes[a]
                n2, x2, y2, w2, h2 = boxes[b]
                ox = min(x1 + w1, x2 + w2) - max(x1, x2)
                oy = min(y1 + h1, y2 + h2) - max(y1, y2)
                if ox > 60000 and oy > 60000:
                    issues.append(f'slide{i}: 텍스트 겹침 {n1} ↔ {n2} ({ox},{oy})')
        out.append({'slide': i, 'shapes': len(slide.shapes), 'tables': tables, 'charts': charts})
    return {'slides': len(prs.slides), 'size': (W, H), 'detail': out, 'issues': issues}


def main():
    fail = 0
    docs = sys.argv[1] if len(sys.argv) > 1 else DOCS
    files = sorted(glob.glob(os.path.join(docs, '*')))
    for path in files:
        name = os.path.basename(path)
        ext = name.rsplit('.', 1)[-1]
        if ext not in ('xlsx', 'docx', 'pptx'):
            continue
        print(f'\n=== {name} ===')
        try:
            if ext == 'xlsx':
                info = check_xlsx(path)
                print(' sheets:', info['sheets'])
                print(' charts:', info['charts'], '| pivots:', info['pivots'], '| cf:', info['cf'], '| dv:', info['dv'], '| tables:', info['tables'])
                print(' freeze:', info['freeze'], '| filter:', info['autofilter'])
                print(' formulas:', len(info['formulas']))
                for s in info['formulas'][:4]:
                    print('   ', s[0], s[1], s[2][:88])
                if name.startswith('adv-pivot') or name.startswith('adv-dashboard') or name.startswith('adv-two') or name.startswith('adv-attached'):
                    need = ['SUMIFS(', 'RANK.EQ(', 'INDEX(', 'MATCH(', 'IFERROR(', 'MEDIAN(', 'STDEV.S(']
                    text = ' '.join(f[2] for f in info['formulas'])
                    missing = [n for n in need if n not in text]
                    if missing:
                        print('  !! 피벗 워크북 수식 누락:', missing)
                        fail += 1
                    if not info['pivots']:
                        print('  !! 피벗 테이블을 읽지 못했습니다')
                        fail += 1
                    if not info['charts']:
                        print('  !! 차트를 읽지 못했습니다')
                        fail += 1
                    if not info['cf'] or not info['dv'] or not info['tables']:
                        print('  !! 조건부 서식/유효성/표 누락', info['cf'], info['dv'], info['tables'])
                        fail += 1
                if name.startswith('rule'):
                    text = ' '.join(f[2] for f in info['formulas'])
                    need = ['IF(', 'COUNTIF(', 'AVERAGE(', 'COUNTA(']
                    for n in need:
                        if n not in text:
                            print('  !! 규칙 수식 누락:', n)
                            fail += 1
            elif ext == 'docx':
                info = check_docx(path)
                print(' paragraphs:', info['paragraphs'], '| tables:', len(info['tables']), '| page break:', info['has_page_break'])
                print(' header:', info['header'][:60], '| footer:', info['footer'][:40])
                for t in info['tables'][:6]:
                    print('   table', t['rows'], 'x', t['cols'], t['head'][:4])
            else:
                info = check_pptx(path)
                print(' slides:', info['slides'], 'size:', info['size'])
                print(' detail:', [(d['slide'], d['shapes'], d['tables'], d['charts']) for d in info['detail']])
                if info['issues']:
                    print('  !! 문제', len(info['issues']))
                    for i in info['issues'][:10]:
                        print('    -', i)
                    fail += 1
                else:
                    print(' 경계/겹침/넘침 문제 0')
        except Exception as e:
            print('  !! 열기 실패:', e)
            fail += 1
    print('\n실패 파일:', fail)
    return 1 if fail else 0


if __name__ == '__main__':
    sys.exit(main())
