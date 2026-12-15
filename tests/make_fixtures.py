#!/usr/bin/env python3
"""AI TEAM COMMAND — 업로드 QA 용 실전 테스트 파일 생성.

  · UTF-8 CSV / EUC-KR(CP949) CSV / 일반 Excel / 네임스페이스 접두사 xlsx
  · 표 포함 docx / 표 없는 txt·md / JSON / 사진 PNG·JPG
"""
import json
import os
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'fixtures')


def ensure():
    os.makedirs(OUT, exist_ok=True)


# ---------------------------------------------------------------- 1) UTF-8 CSV (부서)
def dept_utf8():
    rows = [['날짜', '채널', '지출', '리드', 'MQL', 'SQL']]
    base = [('네이버 검색광고', 1450000, 96, 44, 18), ('메타 광고', 1100000, 78, 32, 12), ('블로그·SEO', 250000, 22, 16, 7)]
    for d in ['2026-12-10', '2026-12-11', '2026-12-14']:
        for name, spend, leads, mql, sql in base:
            rows.append([d, name, str(spend), str(leads), str(mql), str(sql)])
    path = os.path.join(OUT, 'dept_utf8.csv')
    with open(path, 'w', encoding='utf-8', newline='') as f:
        for r in rows:
            f.write(','.join(r) + '\n')
    return path


# ------------------------------------------------------- 2) EUC-KR 매출 CSV (일반 표)
def store_euckr():
    rows = [['지점', '월', '매출', '수량', '비용', '담당']]
    data = [
        ('강남점', '2026-10', 42500000, 320, 21000000, '김서연'),
        ('강남점', '2026-11', 46800000, 351, 22400000, '김서연'),
        ('강남점', '2026-12', 51200000, 389, 24100000, '김서연'),
        ('송내점', '2026-10', 18300000, 142, 11200000, '이민호'),
        ('송내점', '2026-11', 19100000, 151, 11500000, '이민호'),
        ('송내점', '2026-12', 17600000, 138, 11900000, '이민호'),
        ('부평점', '2026-10', 22400000, 176, 13100000, '박지훈'),
        ('부평점', '2026-11', 23900000, 188, 13600000, '박지훈'),
        ('부평점', '2026-12', 24800000, 199, 13900000, '박지훈'),
        ('일산점', '2026-10', 9800000, 78, 8100000, '최유진'),
        ('일산점', '2026-11', 10200000, 82, 8300000, '최유진'),
        ('일산점', '2026-12', 10900000, 88, 8600000, '최유진'),
    ]
    for d in data:
        rows.append([str(x) for x in d])
    text = '\n'.join(','.join(r) for r in rows) + '\n'
    path = os.path.join(OUT, '매출_지점별_2026.csv')
    with open(path, 'wb') as f:
        f.write(text.encode('euc-kr'))
    return path


# --------------------------------------------------------- 3) 성적표 xlsx (openpyxl)
def grades_xlsx():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '성적'
    ws.append(['이름', '반', '국어', '영어', '수학', '총점'])
    data = [
        ('강민수', '1반', 88, 92, 79), ('김하늘', '1반', 95, 88, 100), ('박서준', '1반', 72, 65, 58),
        ('이윤서', '2반', 91, 94, 87), ('정다은', '2반', 84, 79, 92), ('최지호', '2반', 66, 71, 60),
        ('한예린', '3반', 100, 98, 96), ('오세훈', '3반', 58, 62, 49), ('윤재민', '3반', 79, 83, 71),
        ('서지우', '4반', 87, 85, 90), ('남기훈', '4반', 93, 90, 88), ('조은비', '4반', 74, 68, 77),
    ]
    for name, cls, k, e, m in data:
        ws.append([name, cls, k, e, m, k + e + m])
    ws2 = wb.create_sheet('재고')
    ws2.append(['품목', '창고', '입고', '출고', '재고수량', '단가'])
    inv = [('A-100 커피원두', '부천창고', 320, 298, 22, 18000), ('B-200 생수 2L', '부천창고', 1200, 1180, 20, 700),
           ('C-300 종이컵', '인천창고', 5000, 4200, 800, 45), ('D-400 우유 1L', '인천창고', 900, 910, -10, 1600),
           ('E-500 초콜릿', '부천창고', 640, 610, 30, 3200)]
    for r in inv:
        ws2.append(list(r))
    path = os.path.join(OUT, '성적표.xlsx')
    wb.save(path)
    return path


# ------------------------------------- 4) 네임스페이스 접두사 + 상단 제목 3줄 xlsx
def prefixed_xlsx():
    path = os.path.join(OUT, 'ERP_공정실적_2026.xlsx')
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    def cell(ref, value, style=None):
        s = ' s="%s"' % style if style is not None else ''
        if isinstance(value, (int, float)):
            return '<x:c r="%s"%s><x:v>%s</x:v></x:c>' % (ref, s, value)
        return '<x:c r="%s"%s t="inlineStr"><x:is><x:t>%s</x:t></x:is></x:c>' % (ref, s, value)

    rows = []
    # 위쪽 제목 3줄 (병합 셀)
    rows.append('<x:row r="1">' + cell('A1', '2026년 하반기 공정별 생산실적 보고서') + '</x:row>')
    rows.append('<x:row r="2">' + cell('A2', '작성부서: 생산관리팀   기준일: 2026-12-14') + '</x:row>')
    rows.append('<x:row r="3">' + cell('A3', '(단위: EA / 시간)') + '</x:row>')
    header = ['공정', '라인', '생산수량', '불량수량', '작업시간', '담당']
    rows.append('<x:row r="4">' + ''.join(cell('%s4' % chr(65 + i), v) for i, v in enumerate(header)) + '</x:row>')
    data = [
        ('절단', '1라인', 12500, 132, 320, '김현우'),
        ('절단', '2라인', 11800, 98, 305, '이정민'),
        ('프레스', '1라인', 9800, 410, 288, '박기찬'),
        ('프레스', '2라인', 10150, 366, 292, '최동현'),
        ('도장', '1라인', 8600, 78, 260, '정소영'),
        ('조립', '1라인', 7900, 45, 240, '한지민'),
        ('조립', '2라인', 8050, 62, 246, '오세진'),
        ('검사', '1라인', 15600, 12, 180, '감사'),
        ('포장', '1라인', 15400, 21, 172, '김나래'),
    ]
    for i, d in enumerate(data, start=5):
        cells = ''.join(cell('%s%d' % (chr(65 + j), i), v) for j, v in enumerate(d))
        rows.append('<x:row r="%d">%s</x:row>' % (i, cells))
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<x:worksheet xmlns:x="%s" xmlns:r="%s"><x:sheetData>%s</x:sheetData>'
             '<x:mergeCells count="3"><x:mergeCell ref="A1:F1"/><x:mergeCell ref="A2:F2"/><x:mergeCell ref="A3:F3"/></x:mergeCells>'
             '</x:worksheet>') % (ns, rns, ''.join(rows))
    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<x:workbook xmlns:x="%s" xmlns:r="%s"><x:sheets>'
                '<x:sheet name="공정실적" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>') % (ns, rns)
    wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               '<Relationship Id="rId1" Type="%s/worksheet" Target="worksheets/sheet1.xml"/></Relationships>') % rns
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="%s/officeDocument" Target="xl/workbook.xml"/></Relationships>') % rns
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
          '</Types>')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', ct)
        z.writestr('_rels/.rels', root_rels)
        z.writestr('xl/workbook.xml', workbook)
        z.writestr('xl/_rels/workbook.xml.rels', wb_rels)
        z.writestr('xl/worksheets/sheet1.xml', sheet)
    return path


# ------------------------------------------------------------- 5) 표 포함 docx
def memo_docx():
    import docx
    d = docx.Document()
    d.add_heading('12월 2주차 운영 회의 메모', level=1)
    d.add_paragraph('일시: 2026-12-15 10:00 · 장소: 3층 회의실 · 작성: 박영준')
    d.add_heading('1. 논의 사항', level=2)
    d.add_paragraph('배송 지연이 3주째 이어지고 있어 택배사 변경을 검토한다. 12월 20일까지 견적을 받기로 했다.')
    d.add_heading('2. 지점별 실적', level=2)
    t = d.add_table(rows=1, cols=3)
    hdr = t.rows[0].cells
    hdr[0].text = '지점'
    hdr[1].text = '매출'
    hdr[2].text = '목표'
    for name, amt, goal in [('강남점', '51,200,000', '48,000,000'), ('송내점', '17,600,000', '20,000,000'), ('부평점', '24,800,000', '23,000,000')]:
        row = t.add_row().cells
        row[0].text = name
        row[1].text = amt
        row[2].text = goal
    d.add_heading('3. 결정 필요', level=2)
    d.add_paragraph('택배사 변경 여부를 12월 18일까지 결정해야 한다. 담당: 물류팀 김현우.')
    path = os.path.join(OUT, '운영회의_메모.docx')
    d.save(path)
    return path


# ------------------------------------------------------------ 6) 표 없는 txt
def memo_txt():
    text = """12월 고객 응대 개선 메모

최근 3주 동안 전화 문의 대기 시간이 평균 4분 30초로 늘었다. 지난달에는 2분 10초였다.
원인은 상담 인력 2명이 연차를 쓰면서 동시에 빠진 탓이 크다.

우선 할 일
- 오전 10시~12시 집중 시간대에 인력 1명 추가 배치
- 자주 묻는 질문 상위 10개를 정리해 안내 문구로 게시
- 12월 22일까지 응대 매뉴얼 초안 작성

결정이 필요한 것: 야간 상담을 챗봇으로 돌릴지, 인력을 늘릴지 12월 20일까지 정해야 한다.
작성: 고객지원팀 박영준
"""
    path = os.path.join(OUT, '고객응대_메모.txt')
    with open(path, 'w', encoding='utf-8') as f:
        f.write(text)
    return path


def report_md():
    text = """# 2026년 설비 점검 결과

## 점검 개요
- 기간: 2026-12-01 ~ 2026-12-12
- 대상: 3개 라인 42대
- 점검자: 설비팀

## 주요 발견
프레스 2라인 모터 진동이 기준치를 넘었다. 즉시 교체가 필요하다.
도장 라인 배기 필터 3개가 막혀 있어 교체 주기를 앞당겨야 한다.

## 조치 계획
1. 프레스 2라인 모터 교체 — 12월 19일, 담당 김현우
2. 도장 필터 교체 — 12월 17일, 담당 정소영
3. 나머지 40대는 정상, 3월에 재점검

## 비용
모터 교체 320만원, 필터 45만원으로 예상한다.
"""
    path = os.path.join(OUT, '설비점검_결과.md')
    with open(path, 'w', encoding='utf-8') as f:
        f.write(text)
    return path


def data_json():
    rows = [
        {'지점': '강남점', '월': '2026-11', '매출': 46800000, '방문객': 12400},
        {'지점': '강남점', '월': '2026-12', '매출': 51200000, '방문객': 13100},
        {'지점': '송내점', '월': '2026-11', '매출': 19100000, '방문객': 6200},
        {'지점': '송내점', '월': '2026-12', '매출': 17600000, '방문객': 5900},
        {'지점': '부평점', '월': '2026-11', '매출': 23900000, '방문객': 8100},
        {'지점': '부평점', '월': '2026-12', '매출': 24800000, '방문객': 8400},
    ]
    path = os.path.join(OUT, '지점매출.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump({'rows': rows}, f, ensure_ascii=False, indent=1)
    return path


def photos():
    from PIL import Image, ImageDraw
    png = os.path.join(OUT, '영수증_사진.png')
    img = Image.new('RGB', (900, 1200), '#FDFDF7')
    dr = ImageDraw.Draw(img)
    dr.rectangle([40, 40, 860, 1160], outline='#333333', width=3)
    dr.text((90, 90), 'HANYANG STORE', fill='#111111')
    dr.text((90, 140), '2026-12-15  19:04', fill='#111111')
    for i, line in enumerate(['Coffee bean 2 x 18,000 = 36,000', 'Water 2L 4 x 700 = 2,800', 'Paper cup 1 x 4,500 = 4,500']):
        dr.text((90, 200 + i * 40), line, fill='#111111')
    dr.line([80, 900, 820, 900], fill='#333333', width=2)
    dr.text((90, 930), 'TOTAL  43,300 KRW', fill='#111111')
    img.save(png)

    jpg = os.path.join(OUT, '현장_사진.jpg')
    img2 = Image.new('RGB', (1400, 1000), '#9FB4C7')
    dr2 = ImageDraw.Draw(img2)
    dr2.rectangle([0, 700, 1400, 1000], fill='#5E7283')
    for x in range(100, 1300, 260):
        dr2.rectangle([x, 420, x + 160, 700], fill='#C9D4DE', outline='#3C4A55', width=4)
    dr2.text((60, 60), 'PRESS LINE 2 - 2026-12-15', fill='#12202B')
    img2.save(jpg, quality=88)
    return png, jpg


def edge_cases():
    made = []
    empty = os.path.join(OUT, '빈파일.csv')
    open(empty, 'w').close()
    made.append(empty)

    # 확장자만 CSV 로 바꾼 사진 (내용으로 판별하는지)
    from PIL import Image
    fake = os.path.join(OUT, '사진_확장자바꿈.csv')
    Image.new('RGB', (640, 480), '#778899').save(fake, format='JPEG')
    made.append(fake)

    # 구형 .xls (지원하지 않음 → 안내 메시지)
    xls = os.path.join(OUT, '구형.xls')
    with open(xls, 'wb') as f:
        f.write(b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' + b'\x00' * 64)
    made.append(xls)

    # 3000행 CSV (성능·정확도)
    big = os.path.join(OUT, '대용량_3000행.csv')
    with open(big, 'w', encoding='utf-8') as f:
        f.write('지점,매출\n')
        for i in range(3000):
            f.write('지점%d,%d\n' % (i % 40, 1000 + i * 7))
    made.append(big)
    return made


def main():
    ensure()
    made = [dept_utf8(), store_euckr(), grades_xlsx(), prefixed_xlsx(), memo_docx(), memo_txt(), report_md(), data_json()]
    made.extend(photos())
    made.extend(edge_cases())
    for p in made:
        print(os.path.relpath(p, HERE), os.path.getsize(p), 'bytes')
    print('fixtures:', len(made))


if __name__ == '__main__':
    main()
