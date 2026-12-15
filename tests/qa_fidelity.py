#!/usr/bin/env python3
"""AI TEAM COMMAND — 디자인 팩 ↔ .pptx 충실도 검사.

각 팩의 tokens(js/design-packs.js)와 실제 생성된 .pptx 안의 색·글꼴이 같은지 확인한다.
  1) 테마(theme1.xml) 색: dk1=ink, lt1=bg, accent1=accent
  2) 표지·본문 슬라이드 배경(p:bg)
  3) 표 헤더 채움색 (accent / ink / tint 규칙)
  4) majorFont·minorFont 의 서체(계층별 근사 서체)
  5) 표가 네이티브 graphicFrame(a:tbl)인지, 텍스트가 a:t 인지(그림 고정 아님)
사용: python3 tests/qa_fidelity.py [pptx 폴더]
"""
import glob
import json
import os
import re
import sys

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
}
PPT_FONT = {
    'serif': ('Georgia', '바탕'),
    'mono': ('Consolas', '맑은 고딕'),
    'display': ('Arial Black', '맑은 고딕'),
    'sans': ('Segoe UI', '맑은 고딕'),
}


def load_packs():
    src = open(os.path.join(ROOT, 'js', 'design-packs.js'), encoding='utf-8').read()
    data = json.loads(src[src.index('{'):src.rindex(';')])
    return {p['id']: p for p in data['packs']}


def hexes(xml):
    return [e.get('val') for e in xml.iter('{%s}srgbClr' % NS['a']) if e.get('val')]


def table_head_fill(slide_xml):
    for tc in slide_xml.iter('{%s}tc' % NS['a']):
        fill = tc.find('.//a:tcPr/a:solidFill/a:srgbClr', NS)
        if fill is not None:
            return fill.get('val')
    return None


def main():
    folder = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, 'out', 'design')
    packs = load_packs()
    files = sorted(glob.glob(os.path.join(folder, '*.pptx')))
    bad = 0
    checked = 0
    for path in files:
        slug = os.path.basename(path)[:-5]
        pack = packs.get(slug)
        if not pack:
            print('?? 팩 없음', slug)
            bad += 1
            continue
        pal = pack['palette']
        import zipfile
        z = zipfile.ZipFile(path)
        theme = etree.fromstring(z.read('ppt/theme/theme1.xml'))
        clr = {e.getparent().getparent().tag.split('}')[1]: e.get('val')
               for e in theme.iter('{%s}srgbClr' % NS['a'])
               for e in [e]}
        # clrScheme 직접 자식만
        scheme = theme.find('.//a:clrScheme', NS)
        slot = {}
        for child in scheme:
            srgb = child.find('a:srgbClr', NS)
            if srgb is not None:
                slot[child.tag.split('}')[1]] = srgb.get('val')
        problems = []
        if slot.get('dk1') != pal['ink']:
            problems.append('dk1 %s ≠ ink %s' % (slot.get('dk1'), pal['ink']))
        if slot.get('lt1') != pal['bg']:
            problems.append('lt1 %s ≠ bg %s' % (slot.get('lt1'), pal['bg']))
        if slot.get('accent1') != pal['accent']:
            problems.append('accent1 %s ≠ accent %s' % (slot.get('accent1'), pal['accent']))

        major = theme.find('.//a:majorFont/a:latin', NS).get('typeface')
        minor = theme.find('.//a:minorFont/a:latin', NS).get('typeface')
        want_head = PPT_FONT[pack['font']['head']][0]
        want_body = PPT_FONT[pack['font']['body']][0]
        if major != want_head:
            problems.append('majorFont %s ≠ %s' % (major, want_head))
        if minor != want_body:
            problems.append('minorFont %s ≠ %s' % (minor, want_body))

        slides = sorted([n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)],
                        key=lambda n: int(re.search(r'slide(\d+)', n).group(1)))
        if len(slides) != 8:
            problems.append('슬라이드 %d장(8장 기대)' % len(slides))
        # 표지 배경
        cover = etree.fromstring(z.read(slides[0]))
        bg = cover.find('.//p:bg/p:bgPr', NS)
        tone_ok = False
        grad = bg.find('a:gradFill/a:gsLst', NS)
        if grad is not None:
            got = [g.find('a:srgbClr', NS).get('val') for g in grad]
            tone_ok = got == [pack['palette']['bgGrad'][0], pack['palette']['bgGrad'][1]] if pal.get('bgGrad') else False
        else:
            got = bg.find('a:solidFill/a:srgbClr', NS).get('val')
            is_dark = pal['bg'] != 'FFFFFF' and pack['mode'] == 'dark'
            if pack['style']['cover'] == 'ink':
                expect = pal['bg'] if is_dark else None
                tone_ok = True if expect is None else got == expect
            else:
                tone_ok = got == pal['bg']
        if not tone_ok:
            problems.append('표지 배경 불일치')

        # 본문 배경 + 표 헤더
        body = etree.fromstring(z.read(slides[1]))
        bgb = body.find('.//p:bg/p:bgPr/a:solidFill/a:srgbClr', NS)
        if bgb is None or bgb.get('val') != pal['bg']:
            problems.append('본문 배경 %s ≠ %s' % (None if bgb is None else bgb.get('val'), pal['bg']))

        tables = 0
        heads = set()
        runs = 0
        pics = 0
        for name in slides:
            xml = etree.fromstring(z.read(name))
            tables += len(xml.findall('.//a:tbl', NS))
            runs += len(xml.findall('.//a:t', NS))
            pics += len(xml.findall('.//p:pic', NS))
            if xml.find('.//a:tbl', NS) is not None:
                heads.add(table_head_fill(xml))
        if tables < 3:
            problems.append('네이티브 표 %d개(3개 이상 기대)' % tables)
        if pics:
            problems.append('이미지 도형 %d개(0개 기대)' % pics)
        if runs < 100:
            problems.append('텍스트 런 %d개(100개 이상 기대)' % runs)

        want_head_fill = None
        if pack['style']['tableHead'] == 'accent':
            want_head_fill = pal['accent']
        elif pack['style']['tableHead'] == 'tint':
            want_head_fill = pal['accentSoft']
        for h in heads:
            if h is None:
                problems.append('표 헤더 채움 없음')
            elif want_head_fill and h != want_head_fill:
                problems.append('표 헤더 %s ≠ %s' % (h, want_head_fill))

        checked += 1
        if problems:
            bad += 1
            print('%-42s %s' % (slug, ' / '.join(problems)))
    print('\n검사 %d개 · 불일치 %d개' % (checked, bad))
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
