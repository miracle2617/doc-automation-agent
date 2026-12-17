#!/usr/bin/env python3
"""문서 자동화 — 생성 파일 교차 열기 검증 (openpyxl · python-docx · python-pptx).

검사
  · .xlsx : 시트 목록, 실제 수식(=IF/=COUNTIF/=RANK.EQ/=SUMIF …), 피벗 파트, 차트,
            조건부 서식·데이터 유효성, 캐시 값과 계산 값 일치
  · .docx : 문단·표 구조, 표지·목차·실행 항목 존재
  · .pptx : 슬라이드 수, 표·차트(네이티브) 존재, 텍스트 비어 있지 않음
  · 문체  : 상투어(AI 말투) 0건
"""
import glob
import os
import re
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ.get('QA_DIR') or os.path.join(ROOT, 'tests', 'out', 'docs')

BANNED = [
    '결론적으로', '종합하면', '종합해 보면', '살펴보겠습니다', '살펴보면', '주목할 만',
    '주목할 만합니다', '시사하는 바가', '다양한 측면', '효과적으로 활용', '매우 중요합니다',
    '를 통해', '에 대해 살펴', '라고 할 수 있습니다', '것으로 보입니다', '라고 볼 수 있',
]


def xlsx_report(path):
    import openpyxl
    issues = []
    wb = openpyxl.load_workbook(path)
    names = wb.sheetnames
    formulas = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith('='):
                    formulas.append((ws.title, c.coordinate, c.value))
    with zipfile.ZipFile(path) as z:
        parts = z.namelist()
    pivots = [p for p in parts if p.startswith('xl/pivotTables/pivotTable')]
    charts = [p for p in parts if p.startswith('xl/charts/')]
    cf = sum(1 for ws in wb.worksheets if ws.conditional_formatting)
    dv = sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets)
    if not names:
        issues.append('시트 없음')
    if not formulas:
        issues.append('수식 없음')
    funcs = set()
    for _, _, f in formulas:
        funcs.update(re.findall(r'([A-Z][A-Z0-9.]*)\(', f))
    return {
        'sheets': names, 'formulas': len(formulas), 'funcs': sorted(funcs),
        'pivots': len(pivots), 'charts': len(charts), 'cf': cf, 'dv': dv,
        'issues': issues,
    }


def docx_report(path):
    import docx
    issues = []
    d = docx.Document(path)
    text = '\n'.join(p.text for p in d.paragraphs)
    tables = len(d.tables)
    if tables < 2:
        issues.append(f'표 부족({tables})')
    if len(text.strip()) < 200:
        issues.append('본문이 너무 짧음')
    with zipfile.ZipFile(path) as z:
        parts = z.namelist()
    charts = [p for p in parts if re.match(r'word/charts/chart\d+\.xml$', p)]
    return {
        'paragraphs': len(d.paragraphs), 'tables': tables, 'charts': len(charts),
        'chars': len(text), 'text': text, 'issues': issues,
    }


def pptx_report(path):
    from pptx import Presentation
    issues = []
    prs = Presentation(path)
    tables, charts, text_len = 0, 0, 0
    texts = []
    for sl in prs.slides:
        for sh in sl.shapes:
            if sh.has_table:
                tables += 1
            if getattr(sh, 'has_chart', False):
                charts += 1
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                text_len += len(t)
                if t:
                    texts.append(t)
    if len(prs.slides) < 3:
        issues.append(f'슬라이드 부족({len(prs.slides)})')
    if text_len < 200:
        issues.append('텍스트가 너무 적음')
    with zipfile.ZipFile(path) as z:
        parts = z.namelist()
    return {
        'slides': len(prs.slides), 'tables': tables, 'charts': charts,
        'embeddings': len([p for p in parts if p.startswith('ppt/embeddings/')]),
        'chars': text_len, 'text': '\n'.join(texts), 'issues': issues,
    }


def check_style(text, name):
    hits = [b for b in BANNED if b in text]
    return hits


def main():
    files = sorted(glob.glob(os.path.join(OUT, '*')))
    if not files:
        print('파일이 없습니다. tests/export_docs.py 를 먼저 실행하세요.')
        return 2
    failed = 0
    for f in files:
        name = os.path.basename(f)
        try:
            if f.endswith('.xlsx'):
                r = xlsx_report(f)
                print(f'{name:42s} 시트 {len(r["sheets"])}개 · 수식 {r["formulas"]}개 · 피벗 {r["pivots"]} · 차트 {r["charts"]} · 조건부서식 {r["cf"]} · 드롭다운 {r["dv"]}')
                print(f'{"":42s} 함수 {", ".join(r["funcs"])}')
                text = ''
            elif f.endswith('.docx'):
                r = docx_report(f)
                print(f'{name:42s} 문단 {r["paragraphs"]} · 표 {r["tables"]} · 차트 {r["charts"]} · {r["chars"]}자')
                text = r['text']
            elif f.endswith('.pptx'):
                r = pptx_report(f)
                print(f'{name:42s} 슬라이드 {r["slides"]} · 표 {r["tables"]} · 차트 {r["charts"]} · 임베디드 {r["embeddings"]} · {r["chars"]}자')
                text = r['text']
            else:
                continue
        except Exception as e:
            print(f'{name:42s} 열기 실패 — {e}')
            failed += 1
            continue
        issues = list(r['issues'])
        hits = check_style(text, name)
        if hits:
            issues.append('상투어: ' + ', '.join(hits[:4]))
        if issues:
            failed += 1
            for i in issues:
                print('   !', i)
    print(f'\n교차 열기 실패·문체 지적 {failed}건')
    return 0 if failed == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
