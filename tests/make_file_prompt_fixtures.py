#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PDF·PPT·성적표 실전 테스트 파일 생성 (qa_file_prompt.py 가 사용)."""
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIX = os.path.join(ROOT, 'tests', 'fixtures')
FONT = '/workspace/fonts/NanumGothic-Regular.ttf'
FONT_B = '/workspace/fonts/NanumGothic-Bold.ttf'


def make_pdf():
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                    TableStyle, PageBreak)
    from reportlab.lib.styles import ParagraphStyle

    pdfmetrics.registerFont(TTFont('Nanum', FONT))
    pdfmetrics.registerFont(TTFont('NanumB', FONT_B))

    title = ParagraphStyle('title', fontName='NanumB', fontSize=24, leading=30, spaceAfter=8)
    h1 = ParagraphStyle('h1', fontName='NanumB', fontSize=15, leading=20, spaceBefore=12, spaceAfter=6)
    h2 = ParagraphStyle('h2', fontName='NanumB', fontSize=12, leading=16, spaceBefore=8, spaceAfter=4)
    body = ParagraphStyle('body', fontName='Nanum', fontSize=10, leading=16, spaceAfter=4)
    small = ParagraphStyle('small', fontName='Nanum', fontSize=8.5, leading=12, textColor=colors.HexColor('#444444'))
    bullet = ParagraphStyle('bullet', parent=body, leftIndent=10, bulletIndent=2)

    path = os.path.join(FIX, '경제_전망_보고서.pdf')
    doc = SimpleDocTemplate(path, pagesize=A4, topMargin=22 * mm, bottomMargin=20 * mm,
                            leftMargin=20 * mm, rightMargin=20 * mm,
                            title='2027년 경제 전망 보고서', author='경제연구센터')
    S = []
    S.append(Paragraph('2027년 경제 전망 보고서', title))
    S.append(Paragraph('경제연구센터 · 2026년 12월 · 대외비', small))
    S.append(Spacer(1, 10))
    S.append(Paragraph('요약', h1))
    S.append(Paragraph('2027년 세계 경제는 완만한 회복 국면에 들어설 전망입니다. 세계 GDP 성장률은 2.9%로 2026년 2.6%보다 0.3%p 높아질 것으로 예상합니다. 국내 경제는 수출 회복에 힘입어 2.1% 성장이 가능하지만 내수 부진과 가계부채가 제약 요인입니다.', body))
    S.append(Paragraph('물가 상승률은 2.4%로 목표 범위에 근접하고, 기준금리는 연내 2회 인하되어 2.25%까지 내려갈 것으로 봅니다. 반도체와 인공지능 인프라 투자가 설비투자를 이끌고, 자동차와 2차전지는 관세 부담으로 성장 폭이 제한적입니다.', body))
    S.append(Paragraph('핵심 수치', h2))
    S.append(Paragraph('세계 성장률 2.9% · 국내 성장률 2.1% · 소비자물가 2.4% · 수출 증가율 4.2% · 기준금리 2.25% · 원/달러 평균 1,285원', body))
    S.append(PageBreak())

    S.append(Paragraph('1. 세계 경제 전망', h1))
    S.append(Paragraph('미국은 소비와 고용이 견조해 2.2% 성장이 예상됩니다. 유럽은 1.3%로 회복이 더디고, 중국은 부동산 침체가 이어져 4.4% 성장에 그칠 전망입니다. 신흥국은 인도 6.5%, 동남아 4.8%로 상대적으로 빠릅니다.', body))
    S.append(Paragraph('세계 교역량은 3.1% 늘어납니다. 공급망 재편과 관세 장벽이 비용을 높이지만, 인공지능 관련 설비 수요가 이를 일부 상쇄합니다.', body))
    S.append(Paragraph('2. 국내 경제 전망', h1))
    S.append(Paragraph('국내 성장률은 2.1%로 잠재성장률을 소폭 웃돕니다. 민간소비는 1.7% 증가에 그치고, 설비투자는 반도체 중심으로 5.4% 늘어납니다.', body))
    S.append(Paragraph('수출은 반도체와 인공지능 서버 수요로 4.2% 증가합니다. 반면 자동차 수출은 미국 관세 영향으로 1.1% 감소할 수 있습니다.', body))
    S.append(Paragraph('3. 산업·섹터 전망', h1))
    S.append(Paragraph('섹터별로 온도 차가 큽니다. 반도체는 고대역폭 메모리 수요로 가장 밝고, 조선과 방산은 수주 잔고가 뒷받침합니다. 건설과 유통은 내수 부진으로 어렵습니다.', body))
    data = [
        ['섹터', '2027년 전망', '성장률', '핵심 근거'],
        ['반도체', '매우 긍정', '12.5%', 'HBM·AI 서버 수요'],
        ['조선', '긍정', '7.8%', '수주 잔고 3년치'],
        ['방산', '긍정', '8.2%', '유럽·중동 수출 확대'],
        ['자동차', '중립', '-1.1%', '미국 관세 부담'],
        ['2차전지', '중립', '2.4%', '전기차 수요 둔화'],
        ['건설', '부정', '-2.6%', '내수·부동산 침체'],
        ['유통', '부정', '0.8%', '소비심리 위축'],
    ]
    t = Table([[Paragraph(c, small) for c in row] for row in data], colWidths=[30 * mm, 30 * mm, 25 * mm, 60 * mm])
    t.setStyle(TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#BBBBBB')),
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#EEF2FE')),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ]))
    S.append(Spacer(1, 4))
    S.append(t)
    S.append(PageBreak())

    S.append(Paragraph('4. 리스크 요인', h1))
    S.append(Paragraph('첫째, 미국 관세 확대입니다. 자동차·2차전지·철강에 추가 관세가 붙으면 수출 증가율이 1.5%p 낮아질 수 있습니다.', body))
    S.append(Paragraph('둘째, 가계부채입니다. 총부채원리금상환비율 규제가 강화되면 소비 회복이 6개월 늦어질 수 있습니다.', body))
    S.append(Paragraph('셋째, 지정학 리스크입니다. 해상 운임이 20% 오르면 소비자물가가 0.3%p 추가 상승합니다.', body))
    S.append(Paragraph('5. 결론 및 제언', h1))
    S.append(Paragraph('2027년은 회복과 불확실성이 공존하는 해입니다. 기업은 반도체·인공지능·방산처럼 구조적 수요가 있는 분야에 투자를 집중하고, 자동차·건설은 현금 흐름을 지키는 전략이 필요합니다.', body))
    S.append(Paragraph('정책 측면에서는 내수 보완을 위한 소비 촉진과 함께 가계부채 관리를 병행해야 합니다. 금리 인하 시점을 활용해 설비투자 계획을 앞당기는 것이 유리합니다.', body))
    S.append(Paragraph('자료: 경제연구센터 2027년 전망 모델 · 2026년 12월 기준', small))
    doc.build(S)
    return path


def make_pptx():
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    def slide(title, bullets):
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = title
        tf = s.placeholders[1].text_frame
        tf.text = bullets[0]
        for b in bullets[1:]:
            tf.add_paragraph().text = b
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = Pt(16)
        return s

    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = '2027년 사업 전략 보고서'
    s0.placeholders[1].text = '전략기획팀 · 2026년 12월'

    slide('시장 환경', ['국내 성장률 2.1%, 물가 2.4% 전망', '반도체·인공지능 수요가 투자를 이끈다', '자동차·건설은 관세와 내수 부진으로 둔화'])
    slide('당사 현황', ['2026년 매출 1조 2,400억원, 영업이익 1,180억원', '수출 비중 62%, 내수 비중 38%', '고객사 상위 5곳 의존도 47%'])
    s = slide('2027년 목표', ['매출 1조 4,200억원 (+14.5%)', '영업이익률 10.4% (2026년 9.5%)', '신제품 매출 비중 18%'])
    tbl = s.shapes.add_table(5, 4, Inches(1), Inches(4.4), Inches(11), Inches(2)).table
    rows = [['구분', '2026년', '2027년 목표', '증가율'],
            ['매출', '1조 2,400억', '1조 4,200억', '+14.5%'],
            ['영업이익', '1,180억', '1,477억', '+25.2%'],
            ['수출 비중', '62%', '68%', '+6%p'],
            ['신제품 비중', '9%', '18%', '+9%p']]
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            tbl.cell(i, j).text = v
    slide('실행 과제', ['인공지능 서버용 부품 라인 증설 (3월)', '동남아 거점 2곳 신설 (상반기)', '고객사 다변화로 상위 5곳 의존도 40% 이하', '원가 절감 320억원 달성'])
    slide('리스크 관리', ['관세 확대 시 수출 증가율 1.5%p 하락', '핵심 부품 단일 공급사 의존', '환율 1,350원 돌파 시 원가 부담 90억원'])

    path = os.path.join(FIX, '2027_사업전략_보고서.pptx')
    prs.save(path)
    return path


def make_grades():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = '3학년 성적'
    headers = ['반', '번호', '이름', '국어', '영어', '수학', '과학', '총점']
    ws.append(headers)
    rows = [
        ('3-1', 1, '강민수', 88, 92, 79, 85), ('3-1', 2, '김하늘', 95, 88, 100, 91),
        ('3-1', 3, '박서준', 72, 65, 58, 70), ('3-1', 4, '이윤서', 91, 94, 87, 89),
        ('3-1', 5, '정다은', 84, 79, 92, 88), ('3-2', 1, '최지훈', 78, 82, 74, 80),
        ('3-2', 2, '한서연', 96, 91, 98, 94), ('3-2', 3, '오세준', 63, 58, 71, 66),
        ('3-2', 4, '윤채원', 89, 85, 90, 87), ('3-2', 5, '임도현', 81, 76, 83, 79),
        ('3-3', 1, '서지우', 92, 89, 95, 93), ('3-3', 2, '남기태', 68, 72, 61, 65),
        ('3-3', 3, '백수빈', 85, 90, 88, 86), ('3-3', 4, '조은결', 74, 81, 77, 75),
        ('3-3', 5, '권태윤', 97, 93, 99, 96),
    ]
    for r in rows:
        ws.append(list(r) + [r[3] + r[4] + r[5] + r[6]])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DCE6F1')
    ws.freeze_panes = 'A2'
    for col, w in zip('ABCDEFGH', [8, 7, 12, 8, 8, 8, 8, 9]):
        ws.column_dimensions[col].width = w
    path = os.path.join(FIX, '3학년_성적.xlsx')
    wb.save(path)
    return path


if __name__ == '__main__':
    os.makedirs(FIX, exist_ok=True)
    for fn in (make_pdf, make_pptx, make_grades):
        print('created', fn())
