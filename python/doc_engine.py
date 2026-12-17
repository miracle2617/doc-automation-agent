#!/usr/bin/env python3
"""문서 자동화 — Python 엔진 (CLI · 로컬 서버 · 라이브러리)

브라우저 앱과 같은 규칙으로 PPTX · DOCX · XLSX 를 만든다.
  · 엑셀: 실제 수식(=IF, =COUNTIF, =AVERAGE, =RANK.EQ, =SUMIF, =AVERAGEIF) + 조건부 서식
         + 데이터 유효성(드롭다운) + 네이티브 차트(셀 범위 연결)
  · 워드: 표지 배너 · 문서 정보표 · 목차 · 요약 콜아웃 · KPI · 본문 · 표 · 실행 항목 · 결재란
  · PPT : 16:9 · 표지 · 목차 · 요약(KPI) · 본문(표/차트) · 마무리, 네이티브 차트(임베디드 워크북)

사용 예
  python3 python/app.py make --prompt "고과 평가 70점 이상 합격, 미만 불합격 엑셀 만들어줘" \\
      --file tests/fixtures/고과평가_2026.csv --out out/
  python3 python/app.py serve --port 8080
"""
from __future__ import annotations

import csv
import io
import json
import os
import re
from datetime import date, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

# ----------------------------------------------------------------- 문체 규칙
BANNED = ['결론적으로', '종합하면', '살펴보겠습니다', '주목할 만', '시사하는 바가', '라고 할 수 있습니다']
TODAY = date.today()


def kr_date(d: date | None = None) -> str:
    d = d or TODAY
    return f'{d.year}년 {d.month}월 {d.day}일'


def fmt(n, digits=0):
    if n is None:
        return '—'
    try:
        return f'{n:,.{digits}f}'
    except (TypeError, ValueError):
        return str(n)


def pct(a, b):
    return f'{(a / b * 100):.1f}%' if b else '—'


# --------------------------------------------------------------- 요청 해석
OPS = {'이상': '>=', '초과': '>', '미만': '<', '이하': '<='}
OP_TEXT = {'>=': '이상', '>': '초과', '<': '미만', '<=': '이하'}
DOC_WORDS = {
    'ppt': ['ppt', '피피티', '프레젠테이션', '발표자료', '슬라이드'],
    'word': ['워드', 'word', 'docx', '보고서', '기안', '제안서', '회의록'],
    'excel': ['엑셀', 'excel', 'xlsx', '스프레드시트', '시트'],
}


def clean_label(x: str) -> str:
    x = re.sub(r'[.,;:!?]+$', '', (x or '').strip())
    return re.sub(r'(으로|로|을|를|은|는|이|가|와|과|도|만|요)$', '', x).strip()


def parse_request(text: str, source_title: str = '') -> dict:
    t = (text or '').strip()
    low = t.lower()
    targets = {k: any(w in low for w in ws) for k, ws in DOC_WORDS.items()}
    if not any(targets.values()):
        targets = {'ppt': True, 'word': True, 'excel': True}

    kind = 'report'
    if re.search(r'회의록|회의\s*정리', t):
        kind = 'minutes'
    elif re.search(r'기안서|기안|품의', t):
        kind = 'draft'
    elif re.search(r'제안서|제안', t):
        kind = 'proposal'

    m = re.search(r'(\d+(?:\.\d+)?)\s*점?\s*(이상|초과|미만|이하)\s*(?:은|는|이면)?\s*([가-힣A-Za-z]{1,10})?', t)
    judge = None
    if m:
        thr = float(m.group(1))
        op = OPS[m.group(2)]
        yes = clean_label(m.group(3) or '') or ('합격' if '합격' in t else '해당')
        no = ''
        for mo in re.finditer(r'(이상|초과|미만|이하)\s*(?:은|는|이면)?\s*([가-힣A-Za-z]{2,10})', t):
            lab = clean_label(mo.group(2))
            if OPS[mo.group(1)] != op and lab and lab != yes:
                no = lab
                break
        if not no:
            no = '불합격' if '불합격' in t else '미해당'
        judge = {'threshold': thr, 'op': op, 'yes': yes, 'no': no,
                 'n': int(thr) if thr.is_integer() else thr}

    title = ''
    q = re.search(r'[「『"“\']([^」』"”\']{2,40})[」』"”\']', t)
    if q:
        title = q.group(1)
    else:
        mt = re.search(r'([가-힣A-Za-z0-9()\s·\-]{2,40}?)\s*(보고서|기안서|제안서|회의록)', t)
        if mt:
            title = clean_label(mt.group(1))
            title = re.sub(r'^(올린|첨부|이|그|저|위|아래|해당|파일|내용)\s*', '', title).strip()
    if (not title or len(title) < 2) and source_title:
        title = os.path.splitext(os.path.basename(source_title))[0].replace('_', ' ')
    if not title:
        title = {'minutes': '회의록', 'draft': '업무 기안', 'proposal': '제안', 'report': '업무 보고'}[kind]

    return {'raw': t, 'targets': targets, 'kind': kind, 'title': title.strip()[:46],
            'judge': judge, 'source': os.path.basename(source_title) if source_title else ''}


# --------------------------------------------------------------- 자료 읽기
def read_source(path: str) -> dict:
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.csv', '.tsv', '.txt'):
        raw = open(path, 'rb').read()
        for enc in ('utf-8-sig', 'utf-8', 'cp949', 'euc-kr'):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise SystemExit(f'{path}: 인코딩을 알 수 없습니다.')
        delim = '\t' if ext == '.tsv' else ','
        if ext == '.txt':
            delim = '\t' if '\t' in text.split('\n')[0] else ','
        rows = [r for r in csv.reader(io.StringIO(text), delimiter=delim) if any(c.strip() for c in r)]
        if len(rows) < 2:
            return {'type': 'doc', 'text': text, 'name': os.path.basename(path)}
        width = max(len(r) for r in rows)
        rows = [r + [''] * (width - len(r)) for r in rows]
        return {'type': 'table', 'headers': rows[0], 'rows': rows[1:], 'name': os.path.basename(path)}
    if ext in ('.xlsx', '.xlsm'):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        rows = [[('' if c is None else c) for c in r] for r in ws.iter_rows(values_only=True)]
        rows = [r for r in rows if any(str(c).strip() for c in r)]
        head = 0
        for i, r in enumerate(rows[:12]):
            if sum(1 for c in r if str(c).strip()) >= 2:
                head = i
                break
        return {'type': 'table', 'headers': [str(c).strip() or f'열{i+1}' for i, c in enumerate(rows[head])],
                'rows': rows[head + 1:], 'name': f'{os.path.basename(path)} · {ws.title}'}
    if ext == '.docx':
        import docx
        d = docx.Document(path)
        lines = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        tables = []
        for t in d.tables:
            rows = [[c.text.strip() for c in r.cells] for r in t.rows]
            if len(rows) >= 2:
                tables.append({'headers': rows[0], 'rows': rows[1:]})
        return {'type': 'doc', 'text': '\n'.join(lines), 'paragraphs': lines, 'tables': tables, 'name': os.path.basename(path)}
    if ext == '.pdf':
        from pypdf import PdfReader
        reader = PdfReader(path)
        text = '\n'.join((page.extract_text() or '') for page in reader.pages)
        return {'type': 'doc', 'text': text, 'paragraphs': [l.strip() for l in text.split('\n') if l.strip()],
                'pages': len(reader.pages), 'name': os.path.basename(path)}
    raise SystemExit(f'{ext}: 지원하지 않는 형식입니다. (.csv .xlsx .docx .pdf .txt)')


def profile(data: dict) -> dict:
    if not data or data.get('type') != 'table':
        return {}
    headers = [str(h).strip() for h in data['headers']]
    rows = data['rows']
    nums, cats = [], []
    for i, h in enumerate(headers):
        vals = [r[i] for r in rows if str(r[i]).strip() != '']
        ns = []
        for v in vals:
            try:
                ns.append(float(str(v).replace(',', '')))
            except ValueError:
                pass
        if vals and len(ns) >= max(1, int(len(vals) * 0.7)):
            nums.append({'idx': i, 'header': h, 'values': ns,
                         'sum': sum(ns), 'avg': sum(ns) / len(ns) if ns else None,
                         'min': min(ns) if ns else None, 'max': max(ns) if ns else None})
        else:
            cats.append({'idx': i, 'header': h, 'distinct': len({str(v) for v in vals})})
    score = None
    for n in nums:
        if re.search(r'점수|성적|평가|고과|score', n['header']):
            score = n
            break
    if score is None:
        score = next((n for n in nums if n['min'] is not None and n['min'] >= 0 and n['max'] <= 100), nums[0] if nums else None)
    name_col = next((c for c in cats if re.search(r'이름|성명|직원|담당', c['header'])), cats[0] if cats else None)
    return {'headers': headers, 'rows': rows, 'nums': nums, 'cats': cats, 'score': score,
            'name_col': name_col, 'row_count': len(rows), 'col_count': len(headers)}


def judge_rows(prof: dict, judge: dict) -> dict:
    col = prof['score']
    op, thr = judge['op'], judge['n']
    yes, no = judge['yes'], judge['no']
    results, npass, nfail = [], 0, 0
    for r in prof['rows']:
        try:
            v = float(str(r[col['idx']]).replace(',', ''))
        except ValueError:
            results.append('')
            continue
        ok = {'>=': v >= thr, '>': v > thr, '<': v < thr, '<=': v <= thr}[op]
        results.append(yes if ok else no)
        npass += 1 if ok else 0
        nfail += 0 if ok else 1
    return {'results': results, 'pass': npass, 'fail': nfail,
            'total': npass + nfail, 'rate': (npass / (npass + nfail)) if (npass + nfail) else 0}


# ------------------------------------------------------------------ 엑셀
def build_xlsx(plan, prof, data, out_path):
    if not plan.get('judge'):
        return build_xlsx_data(plan, prof, data, out_path)
    import openpyxl
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.formatting.rule import CellIsRule, DataBarRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '평가 결과'
    ink, accent, soft = '14181D', '2F5BD7', 'F5F7FB'
    thin = Side(style='thin', color='D9DEE5')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = prof['headers'] + (['판정', '석차'] if plan['judge'] and prof else [])
    ws.append([plan['title'] + ' — 판정 결과'])
    ws['A1'].font = Font(size=14, bold=True, color=ink)
    ws.append([f'기준: {plan["judge"]["n"]}점 {OP_TEXT[plan["judge"]["op"]]} {plan["judge"]["yes"]}, 그 외 {plan["judge"]["no"]} · 대상 {prof["row_count"]}명 · 원본 {data["name"]}'])
    ws.append([])
    ws.append(headers)
    head_row = 4
    for c in ws[head_row]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=ink)
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = border

    judge = plan['judge']
    score_idx = prof['score']['idx']
    score_col = get_column_letter(score_idx + 1)
    first, last = head_row + 1, head_row + prof['row_count']
    result_col = get_column_letter(len(prof['headers']) + 1)

    for i, r in enumerate(prof['rows']):
        excel_row = first + i
        ws.append(list(r))
        ref = f'{score_col}{excel_row}'
        ws[f'{result_col}{excel_row}'] = f'=IF({ref}="","",IF({ref}{judge["op"]}{judge["n"]},"{judge["yes"]}","{judge["no"]}"))'
        ws[f'{result_col}{excel_row}'].alignment = Alignment(horizontal='center')
        rank_col = get_column_letter(len(prof['headers']) + 2)
        ws[f'{rank_col}{excel_row}'] = f'=IF({ref}="","",RANK.EQ({ref},${score_col}${first}:${score_col}${last},0))'
        ws[f'{rank_col}{excel_row}'].alignment = Alignment(horizontal='center')

    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = f'A{first}'
    ws.auto_filter.ref = f'A{head_row}:{get_column_letter(len(headers))}{last}'

    ws.conditional_formatting.add(f'{result_col}{first}:{result_col}{last}',
        CellIsRule(operator='equal', formula=[f'"{judge["yes"]}"'],
                   fill=PatternFill('solid', fgColor='E8F5E9'), font=Font(color='1F7A3D', bold=True)))
    ws.conditional_formatting.add(f'{result_col}{first}:{result_col}{last}',
        CellIsRule(operator='equal', formula=[f'"{judge["no"]}"'],
                   fill=PatternFill('solid', fgColor='FDE7E7'), font=Font(color='B42318', bold=True)))
    ws.conditional_formatting.add(f'{score_col}{first}:{score_col}{last}',
        DataBarRule(start_type='min', end_type='max', color='FF638EC6'))
    dv = DataValidation(type='decimal', operator='between', formula1='0', formula2='100', allow_blank=True,
                        promptTitle='점수', prompt='0~100 사이 숫자', error='0~100 사이로 입력합니다.', showErrorMessage=True)
    dv.add(f'{score_col}{first}:{score_col}{last}')
    ws.add_data_validation(dv)

    # 집계 시트 — 수식
    s = wb.create_sheet('집계')
    s.append(['집계 — ' + plan['title']])
    s['A1'].font = Font(size=14, bold=True)
    s.append(['판정 열을 COUNTIF 로, 점수는 AVERAGE·MAX·MIN 으로 읽습니다.'])
    s.append([])
    q = "'평가 결과'"
    res_range = f'{q}!${result_col}${first}:${result_col}${last}'
    score_range = f'{q}!${score_col}${first}:${score_col}${last}'
    kpis = [
        ('대상 인원', f'=COUNTA({score_range})'),
        (judge['yes'] + ' 인원', f'=COUNTIF({res_range},"{judge["yes"]}")'),
        ('평균 점수', f'=IFERROR(AVERAGE({score_range}),0)'),
        ('최고 점수', f'=MAX({score_range})'),
        ('최저 점수', f'=MIN({score_range})'),
    ]
    for i, (label, formula) in enumerate(kpis):
        s.cell(row=4, column=i + 1, value=label).font = Font(size=9, color='667085')
        c = s.cell(row=5, column=i + 1, value=formula)
        c.font = Font(size=14, bold=True)
        s.column_dimensions[get_column_letter(i + 1)].width = max(14, len(label) * 2)

    s.append([])
    s.append(['구분', '인원', '비중'])
    dist_head = s.max_row
    rows = [(judge['yes'], f'=COUNTIF({res_range},"{judge["yes"]}")'),
            (judge['no'], f'=COUNTIF({res_range},"{judge["no"]}")'),
            ('합계', f'=COUNTA({score_range})')]
    for i, (label, formula) in enumerate(rows):
        r = dist_head + 1 + i
        s.cell(row=r, column=1, value=label)
        s.cell(row=r, column=2, value=formula)
        s.cell(row=r, column=3, value=f'=IFERROR(B{r}/$B${dist_head + 3},0)').number_format = '0.0%'
    for c in s[dist_head]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=ink)

    pie = PieChart()
    pie.title = '판정 분포'
    pie.add_data(Reference(s, min_col=2, min_row=dist_head, max_row=dist_head + 2), titles_from_data=True)
    pie.set_categories(Reference(s, min_col=1, min_row=dist_head + 1, max_row=dist_head + 2))
    s.add_chart(pie, 'E4')

    bar = BarChart()
    bar.title = '판정별 인원'
    bar.add_data(Reference(s, min_col=2, min_row=dist_head, max_row=dist_head + 2), titles_from_data=True)
    bar.set_categories(Reference(s, min_col=1, min_row=dist_head + 1, max_row=dist_head + 2))
    s.add_chart(bar, 'E20')

    # 기준과 수식 안내
    g = wb.create_sheet('기준과 수식')
    g.append(['항목', '내용'])
    for row in [
        ('기준 열', prof['score']['header'] + f' ({score_col}열)'),
        ('판정 수식', f'=IF({score_col}{first}="","",IF({score_col}{first}{judge["op"]}{judge["n"]},"{judge["yes"]}","{judge["no"]}"))'),
        ('석차 수식', f'=RANK.EQ({score_col}{first},${score_col}${first}:${score_col}${last},0)'),
        ('집계 수식', '=COUNTIF / =AVERAGE / =MAX / =MIN'),
        ('다시 계산', '점수만 고치면 판정·석차·집계·차트가 함께 바뀝니다.'),
    ]:
        g.append(list(row))
    g.column_dimensions['A'].width = 14
    g.column_dimensions['B'].width = 68
    for c in g[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=ink)

    wb.save(out_path)
    return out_path


def build_xlsx_data(plan, prof, data, out_path):
    """판정 규칙이 없는 자료는 '요약 · 항목별 집계 · 원본' 워크북으로 만든다."""
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import DataBarRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    ink, accent = '14181D', '2F5BD7'
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = '요약'
    s.append([plan['title'] + ' — 요약'])
    s['A1'].font = Font(size=14, bold=True, color=ink)
    s.append([f'행 {prof["row_count"]}개 · 열 {prof["col_count"]}개 · 원본 {data["name"]}'])
    s.append([])

    src = wb.create_sheet('원본 데이터')
    src.append(prof['headers'])
    for c in src[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=ink)
        c.alignment = Alignment(horizontal='center')
    for r in prof['rows']:
        src.append(list(r))
    for i in range(1, prof['col_count'] + 1):
        src.column_dimensions[get_column_letter(i)].width = 15
    src.freeze_panes = 'A2'

    first, last = 2, 1 + prof['row_count']
    qsrc = "'원본 데이터'"
    kpi = [('행 수', f'=COUNTA({qsrc}!$A${first}:$A${last})')]
    for n in prof['nums'][:3]:
        col = get_column_letter(n['idx'] + 1)
        kpi.append((n['header'] + ' 합계', f'=SUM({qsrc}!${col}${first}:${col}${last})'))
    for i, (label, formula) in enumerate(kpi):
        s.cell(row=4, column=i + 1, value=label).font = Font(size=9, color='667085')
        s.cell(row=5, column=i + 1, value=formula).font = Font(size=14, bold=True)
        s.column_dimensions[get_column_letter(i + 1)].width = 16

    s.append([])
    s.append(['열', '건수', '평균', '최소', '최대', '합계'])
    head = s.max_row
    for c in s[head]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=ink)
    for n in prof['nums'][:8]:
        col = get_column_letter(n['idx'] + 1)
        rng = f'{qsrc}!${col}${first}:${col}${last}'
        s.append([n['header'], f'=COUNT({rng})', f'=IFERROR(AVERAGE({rng}),0)', f'=MIN({rng})', f'=MAX({rng})', f'=SUM({rng})'])

    # 항목별 집계
    cat = next((c for c in prof['cats'] if 1 < c['distinct'] <= 24), prof['cats'][0] if prof['cats'] else None)
    num = prof['nums'][0] if prof['nums'] else None
    if cat and num:
        g = wb.create_sheet('항목별 집계')
        g.append([cat['header'], '건수', num['header'] + ' 합계'])
        for c in g[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor=ink)
        groups = {}
        for r in prof['rows']:
            k = str(r[cat['idx']]) or '(빈 값)'
            try:
                v = float(str(r[num['idx']]).replace(',', ''))
            except ValueError:
                v = 0
            groups.setdefault(k, [0, 0.0])
            groups[k][0] += 1
            groups[k][1] += v
        cat_col = get_column_letter(cat['idx'] + 1)
        num_col = get_column_letter(num['idx'] + 1)
        for i, (k, (cnt, total)) in enumerate(sorted(groups.items(), key=lambda x: -x[1][1])[:20], start=2):
            g.append([k, f'=COUNTIF({qsrc}!${cat_col}${first}:${cat_col}${last},A{i})',
                      f'=SUMIF({qsrc}!${cat_col}${first}:${cat_col}${last},A{i},{qsrc}!${num_col}${first}:${num_col}${last})'])
        for i in range(1, 4):
            g.column_dimensions[get_column_letter(i)].width = 18
        chart = BarChart()
        chart.title = f'{cat["header"]}별 {num["header"]} 합계'
        chart.add_data(Reference(g, min_col=3, min_row=1, max_row=min(21, g.max_row)), titles_from_data=True)
        chart.set_categories(Reference(g, min_col=1, min_row=2, max_row=min(21, g.max_row)))
        g.add_chart(chart, 'E2')

    src.conditional_formatting.add(f'{get_column_letter(prof["nums"][0]["idx"] + 1)}{first}:{get_column_letter(prof["nums"][0]["idx"] + 1)}{last}',
        DataBarRule(start_type='min', end_type='max', color='FF638EC6')) if prof['nums'] else None

    wb.save(out_path)
    return out_path


# ------------------------------------------------------------------ 워드
def build_docx(plan, prof, data, out_path):
    import docx
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    KIND_LABEL = {'report': '업무 보고서', 'draft': '업무 기안서', 'proposal': '제안서', 'minutes': '회의록'}
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    for attr in ('left_margin', 'right_margin'):
        setattr(sec, attr, Cm(2.2))
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)

    style = d.styles['Normal']
    style.font.name = '맑은 고딕'
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '맑은 고딕')

    def shade(cell, hex_fill):
        tcPr = cell._tc.get_or_add_tcPr()
        el = docx.oxml.parse_xml(
            f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:val="clear" w:color="auto" w:fill="{hex_fill}"/>')
        tcPr.append(el)

    # 표지 배너
    banner = d.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = banner.cell(0, 0)
    shade(cell, '0E1A2C')
    cell.text = ''
    p = cell.paragraphs[0]
    r = p.add_run(KIND_LABEL[plan['kind']])
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(0x8F, 0xA3, 0xBF)
    r.font.bold = True
    p2 = cell.add_paragraph()
    r2 = p2.add_run(plan['title'])
    r2.font.size = Pt(24)
    r2.font.bold = True
    r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p3 = cell.add_paragraph()
    r3 = p3.add_run((data or {}).get('name', '') or '작성 기준일 ' + kr_date())
    r3.font.size = Pt(10)
    r3.font.color.rgb = RGBColor(0xC3, 0xD0, 0xE2)

    d.add_paragraph()
    info = d.add_table(rows=3, cols=4)
    info.style = 'Table Grid'
    today = TODAY.strftime('%Y-%m-%d')
    pairs = [
        ('문서번호', f'RPT-{TODAY.strftime("%Y%m%d")}-01', '작성일', kr_date()),
        ('작성부서', '경영기획팀', '작성자', '—'),
        ('배포', '내부', '버전', 'v1.0'),
    ]
    for i, row in enumerate(pairs):
        for j, val in enumerate(row):
            c = info.cell(i, j)
            c.text = str(val)
            for para in c.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(9)
            if j % 2 == 0:
                shade(c, 'F8FAFC')

    note = d.add_paragraph('본 문서는 내부 보고용이며, 외부 배포 시 담당자의 승인을 받습니다.')
    note.runs[0].font.size = Pt(7.5)
    note.runs[0].font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

    if plan['judge'] and prof:
        jr = judge_rows(prof, plan['judge'])
        lead = (f'대상 {prof["row_count"]}명의 {prof["score"]["header"]}을 {plan["judge"]["n"]}점 기준으로 판정했습니다. '
                f'{plan["judge"]["yes"]} {jr["pass"]}명({pct(jr["pass"], jr["total"])}), '
                f'{plan["judge"]["no"]} {jr["fail"]}명({pct(jr["fail"], jr["total"])})입니다.')
    elif prof:
        lead = f'올린 자료 {prof["row_count"]}행 {prof["col_count"]}열을 기준으로 정리했습니다.'
    elif data and data.get('type') == 'doc':
        lead = (data.get('text') or '')[:180]
    else:
        lead = '자료 없이 요청만으로 만든 초안입니다. 확정된 수치는 받은 자료에서만 채웁니다.'

    d.add_heading(KIND_LABEL[plan['kind']] + ' 요지', level=1)
    d.add_paragraph(lead)

    # 목차
    outline = []
    if prof:
        outline = ['판정 개요', '판정 기준과 결과', '열별 통계', '상위 5명', '하위 5명']
    elif data and data.get('type') == 'doc':
        outline = [p for p in (data.get('paragraphs') or [])[:6] if len(p) <= 30] or ['본문 정리']
    else:
        outline = ['개요', '현황', '문제', '대응', '일정과 확인 항목']
    d.add_heading('목차', level=2)
    for i, title in enumerate(outline, 1):
        d.add_paragraph(f'{i:02d}. {title}')

    # 본문
    if prof and plan['judge']:
        jr = judge_rows(prof, plan['judge'])
        d.add_heading('판정 개요', level=2)
        d.add_paragraph(f'원본 {data["name"]}의 {prof["score"]["header"]} 열을 그대로 두고 판정 열을 더했습니다. '
                        f'점수를 고치면 판정과 집계가 엑셀에서 함께 바뀝니다.')
        for line in [
            f'대상 {prof["row_count"]}명, 평균 {fmt(prof["score"]["avg"], 1)}점, '
            f'최고 {fmt(prof["score"]["max"], 1)}점, 최저 {fmt(prof["score"]["min"], 1)}점입니다.',
            f'기준은 {plan["judge"]["n"]}점 {OP_TEXT[plan["judge"]["op"]]} {plan["judge"]["yes"]}입니다.',
            f'{plan["judge"]["yes"]} 비율은 {pct(jr["pass"], jr["total"])}입니다.',
        ]:
            d.add_paragraph(line, style='List Bullet')

        d.add_heading('판정 기준과 결과', level=2)
        t = d.add_table(rows=1, cols=4)
        t.style = 'Table Grid'
        for i, h in enumerate(['구분', '기준', '인원', '비중']):
            t.cell(0, i).text = h
            shade(t.cell(0, i), '14181D')
            for para in t.cell(0, i).paragraphs:
                for run in para.runs:
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                    run.font.bold = True
                    run.font.size = Pt(9)
        for label, crit, n in [
            (plan['judge']['yes'], f'{plan["judge"]["n"]}점 {OP_TEXT[plan["judge"]["op"]]}', jr['pass']),
            (plan['judge']['no'], f'{plan["judge"]["n"]}점 미만', jr['fail']),
            ('합계', '—', jr['total']),
        ]:
            cells = t.add_row().cells
            for i, v in enumerate([label, crit, str(n), pct(n, jr['total'])]):
                cells[i].text = v
                for para in cells[i].paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(9)

        d.add_heading('열별 통계', level=2)
        t2 = d.add_table(rows=1, cols=5)
        t2.style = 'Table Grid'
        for i, h in enumerate(['항목', '건수', '평균', '최소', '최대']):
            t2.cell(0, i).text = h
            for para in t2.cell(0, i).paragraphs:
                for run in para.runs:
                    run.font.bold = True
                    run.font.size = Pt(9)
        for n in prof['nums'][:6]:
            cells = t2.add_row().cells
            for i, v in enumerate([n['header'], str(len(n['values'])), fmt(n['avg'], 1), fmt(n['min'], 1), fmt(n['max'], 1)]):
                cells[i].text = v
                for para in cells[i].paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(9)

        pairs = sorted(
            [(prof['rows'][i], prof['score'], jr['results'][i]) for i in range(len(prof['rows']))],
            key=lambda x: -float(str(x[0][prof['score']['idx']]).replace(',', '') or 0))
        for title, subset in [('상위 5명', pairs[:5]), ('하위 5명', pairs[-5:][::-1])]:
            d.add_heading(title, level=2)
            t3 = d.add_table(rows=1, cols=3)
            t3.style = 'Table Grid'
            for i, h in enumerate(['이름', prof['score']['header'], '판정']):
                t3.cell(0, i).text = h
            for row, _col, verdict in subset:
                name = row[prof['name_col']['idx']] if prof['name_col'] else ''
                cells = t3.add_row().cells
                cells[0].text = str(name)
                cells[1].text = fmt(float(str(row[prof['score']['idx']]).replace(',', '')), 1)
                cells[2].text = verdict
    elif data and data.get('type') == 'doc':
        paras = data.get('paragraphs') or []
        d.add_heading('본문 정리', level=2)
        for p in paras[:40]:
            d.add_paragraph(p)
    else:
        for title in outline:
            d.add_heading(title, level=2)
            d.add_paragraph(f'{title}에 들어갈 내용을 적습니다. 확정된 수치와 담당, 기한을 함께 둡니다.')
            d.add_paragraph('항목: ______', style='List Bullet')

    d.add_heading('실행 항목', level=2)
    actions = [('본문 수치 확인 및 확정', '작성자', '3일 이내'),
               ('관련 부서 검토 의견 회수', '협조 부서', '7일 이내'),
               ('최종본 배포', '팀장', '10일 이내')]
    at = d.add_table(rows=1, cols=4)
    at.style = 'Table Grid'
    for i, h in enumerate(['No', '할 일', '담당', '기한']):
        at.cell(0, i).text = h
    for i, (task, owner, due) in enumerate(actions, 1):
        cells = at.add_row().cells
        for j, v in enumerate([str(i), task, owner, due]):
            cells[j].text = v
            for para in cells[j].paragraphs:
                for run in para.runs:
                    run.font.size = Pt(9)

    d.add_heading('결재', level=2)
    sign = d.add_table(rows=2, cols=3)
    sign.style = 'Table Grid'
    for i, h in enumerate(['담당', '팀장', '임원']):
        sign.cell(0, i).text = h
        sign.cell(1, i).text = '（서명）'

    d.add_paragraph()
    src = d.add_paragraph('데이터 출처: ' + (data['name'] if data else '입력 자료 없음'))
    src.runs[0].font.size = Pt(8)
    src.runs[0].font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

    d.save(out_path)
    _normalize_docx(out_path)
    return out_path


def _normalize_docx(path: str) -> None:
    """python-docx 기본 템플릿의 w:zoom 에 percent 가 빠져 있다 — 스키마 필수 속성을 채운다."""
    import re
    import shutil
    import zipfile
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == 'word/settings.xml':
                xml = data.decode('utf-8')
                xml = re.sub(r'<w:zoom(?![^>]*\bw:percent=)([^/>]*)/>', r'<w:zoom\1 w:percent="100"/>', xml)
                data = xml.encode('utf-8')
            dst.writestr(item, data)
    shutil.move(tmp, path)


# ------------------------------------------------------------------- PPT
def load_packs():
    """js/design-packs.js 의 JSON 본문을 그대로 읽어 60팩을 쓴다."""
    path = os.path.join(ROOT, 'js', 'design-packs.js')
    if not os.path.exists(path):
        return {}, []
    raw = open(path, encoding='utf-8').read()
    body = raw.split('=', 1)[1].strip().rstrip(';')
    try:
        data = json.loads(body)
    except json.JSONDecodeError:
        return {}, []
    packs = {p['id']: p for p in data.get('packs', [])}
    default = data.get('default') or next((p['id'] for p in data.get('packs', []) if p.get('recommended')), None)
    return packs, data.get('packs', []), default


def build_pptx(plan, prof, data, out_path, pack_id=None):
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Emu, Inches, Pt

    loaded = load_packs()
    packs, pack_list, default_id = loaded if len(loaded) == 3 else ({}, [], None)
    pack = packs.get(pack_id) or packs.get(default_id) or {}
    pal = pack.get('palette', {})
    accent = pal.get('accent', '2F5BD7')
    ink = pal.get('ink', '111827')
    bg = pal.get('bg', 'FFFFFF')
    soft = pal.get('inkSoft', '64748B')
    dark_cover = ink if int(bg[:2], 16) < 90 else '0E1A2C'

    def rgb(h):
        h = h.lstrip('#')
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    def textbox(slide, x, y, w, h, text, size=14, bold=False, color=ink, align=PP_ALIGN.LEFT, line=None):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = rgb(color)
        run.font.name = '맑은 고딕'
        if line:
            p.line_spacing = line
        return box

    def bg_fill(slide, color):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(color)

    def rect(slide, x, y, w, h, color):
        from pptx.enum.shapes import MSO_SHAPE
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(color)
        sh.line.fill.background()
        return sh

    def header(slide, eyebrow, title, page, total):
        rect(slide, 0, 0, 13.333, 0.05, accent)
        textbox(slide, 0.6, 0.28, 8, 0.3, eyebrow.upper(), 9, True, accent)
        textbox(slide, 11.3, 0.28, 1.4, 0.3, f'{page} / {total}', 9, False, soft, PP_ALIGN.RIGHT)
        textbox(slide, 0.6, 0.72, 12.1, 0.9, title, 24, True, ink, line=1.12)
        textbox(slide, 0.6, 6.95, 8, 0.3, plan['title'] + ' · ' + kr_date(), 8, False, soft)

    sections = []
    if prof and plan['judge']:
        jr = judge_rows(prof, plan['judge'])
        sections = [
            {'h': '판정 기준과 결과', 'lead': f'원본 {data["name"]}의 {prof["score"]["header"]} 열을 {plan["judge"]["n"]}점 기준으로 나눴습니다.'},
            {'h': '열별 통계', 'lead': '숫자 열의 건수·평균·최소·최대입니다.'},
            {'h': '상위·하위 명단', 'lead': '점수 순서로 다섯 명씩 뽑았습니다.'},
        ]
    elif data and data.get('type') == 'doc':
        sections = [{'h': t, 'lead': ''} for t in (data.get('paragraphs') or [])[:6] if 2 <= len(t) <= 30] or [{'h': '본문 정리', 'lead': ''}]
    else:
        sections = [
            {'h': '개요', 'lead': '다루는 범위와 기준일, 담당을 먼저 적습니다.'},
            {'h': '현황', 'lead': '확인된 수치만 적고, 추정치는 추정이라고 표시합니다.'},
            {'h': '문제', 'lead': '원인과 영향을 나눠 적습니다.'},
            {'h': '대응', 'lead': '대응 방안에 담당과 기한을 붙입니다.'},
        ]

    total = 3 + len(sections) + 1
    blank = prs.slide_layouts[6]

    # 표지
    s = prs.slides.add_slide(blank)
    bg_fill(s, dark_cover)
    rect(s, 0, 0, 0.16, 7.5, accent)
    textbox(s, 0.95, 0.9, 9, 0.3, {'report': '업무 보고서', 'draft': '기안서', 'proposal': '제안서', 'minutes': '회의록'}[plan['kind']] + ' 발표자료', 10, True, accent)
    textbox(s, 0.95, 1.9, 10.6, 1.6, plan['title'], 40, True, 'FFFFFF', line=1.05)
    rect(s, 0.95, 4.0, 1.0, 0.05, accent)
    sub = ''
    if prof and plan['judge']:
        jr = judge_rows(prof, plan['judge'])
        sub = f'대상 {prof["row_count"]}명 · {plan["judge"]["n"]}점 이상 {plan["judge"]["yes"]} {jr["pass"]}명({pct(jr["pass"], jr["total"])})'
    elif data:
        sub = data.get('name', '')
    else:
        sub = '요청만으로 만든 초안 — 수치는 본문 입력 항목으로 남겼습니다'
    textbox(s, 0.95, 4.3, 10, 0.8, sub, 14, False, 'C9D3E0')
    textbox(s, 0.95, 6.4, 9, 0.3, '기준일 ' + kr_date() + '   ·   ' + (data.get('name', '') if data else '자료 없음'), 10, False, '8FA3BF')

    # 목차
    s = prs.slides.add_slide(blank)
    header(s, 'Contents · 목차', '목차', 2, total)
    for i, sec in enumerate(sections[:8]):
        col, row = divmod(i, 4)
        textbox(s, 0.62 + col * 6.3, 2.0 + row * 1.05, 0.7, 0.4, f'{i+1:02d}', 16, True, accent)
        textbox(s, 1.3 + col * 6.3, 1.98 + row * 1.05, 4.8, 0.4, sec['h'], 13, True, ink)
        if sec['lead']:
            textbox(s, 1.3 + col * 6.3, 2.3 + row * 1.05, 4.8, 0.4, sec['lead'][:46], 9, False, soft)

    # 요약
    s = prs.slides.add_slide(blank)
    header(s, 'Summary · 핵심 요약', '핵심 요약', 3, total)
    if prof and plan['judge']:
        jr = judge_rows(prof, plan['judge'])
        lead = (f'대상 {prof["row_count"]}명 가운데 {jr["pass"]}명({pct(jr["pass"], jr["total"])})이 '
                f'{plan["judge"]["n"]}점 기준을 넘었고, {jr["fail"]}명이 넘지 못했습니다.')
        kpis = [('대상', f'{prof["row_count"]}명', prof['score']['header']),
                (plan['judge']['yes'], f'{jr["pass"]}명', pct(jr['pass'], jr['total'])),
                (plan['judge']['no'], f'{jr["fail"]}명', pct(jr['fail'], jr['total'])),
                ('평균', fmt(prof['score']['avg'], 1), f'최고 {fmt(prof["score"]["max"], 1)}')]
    elif prof:
        lead = f'자료 {prof["row_count"]}행을 열 {prof["col_count"]}개로 정리했습니다.'
        kpis = [('행', str(prof['row_count']), ''), ('열', str(prof['col_count']), '')]
    elif data and data.get('type') == 'doc':
        lead = ((data.get('text') or '')[:170]).replace('\n', ' ')
        kpis = [('쪽', str(data.get('pages', '—')), '')]
    else:
        lead = plan['title'] + ' 문서를 ' + str(len(sections)) + '개 장으로 잡았습니다. 확정된 수치는 받은 자료에서만 채웁니다.'
        kpis = [('문서', plan['kind'], ''), ('장 수', str(len(sections)), '')]

    textbox(s, 0.62, 1.8, 12.1, 0.9, lead[:190], 13, False, '334155', line=1.45)
    n = max(1, len(kpis))
    for i, (label, value, note) in enumerate(kpis[:4]):
        x = 0.62 + i * (12.1 / n)
        rect(s, x, 3.0, 12.1 / n - 0.14, 1.3, 'F5F7FB')
        rect(s, x, 3.0, 0.04, 1.3, accent)
        textbox(s, x + 0.2, 3.15, 2.6, 0.3, label, 9, True, soft)
        textbox(s, x + 0.2, 3.45, 2.6, 0.5, value, 22, True, ink)
        textbox(s, x + 0.2, 3.95, 2.7, 0.3, note, 8, False, soft)

    # 본문
    page = 4
    for idx, sec in enumerate(sections):
        s = prs.slides.add_slide(blank)
        header(s, f'{idx+1:02d} · {sec["h"]}', sec['h'], page, total)
        if sec['lead']:
            textbox(s, 0.62, 1.62, 12.1, 0.5, sec['lead'][:150], 11, False, '475569')
        if prof and idx == 0 and plan['judge']:
            jr = judge_rows(prof, plan['judge'])
            rows = [['구분', '기준', '인원', '비중'],
                    [plan['judge']['yes'], f'{plan["judge"]["n"]}점 {OP_TEXT[plan["judge"]["op"]]}', str(jr['pass']), pct(jr['pass'], jr['total'])],
                    [plan['judge']['no'], f'{plan["judge"]["n"]}점 미만', str(jr['fail']), pct(jr['fail'], jr['total'])],
                    ['합계', '—', str(jr['total']), '100.0%']]
            shape = s.shapes.add_table(len(rows), 4, Inches(0.62), Inches(2.3), Inches(12.1), Inches(2.4))
            tbl = shape.table
            for ri, row in enumerate(rows):
                for ci, val in enumerate(row):
                    cell = tbl.cell(ri, ci)
                    cell.text = val
                    para = cell.text_frame.paragraphs[0]
                    for run in para.runs:
                        run.font.size = Pt(11)
                        run.font.bold = ri == 0
                        run.font.color.rgb = rgb('FFFFFF' if ri == 0 else ink)
                    if ri == 0:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = rgb(accent)
        elif prof and idx == 1:
            chart_data = CategoryChartData()
            chart_data.categories = [n['header'] for n in prof['nums'][:6]]
            chart_data.add_series('평균', [round(n['avg'] or 0, 1) for n in prof['nums'][:6]])
            gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.62), Inches(2.1), Inches(12.1), Inches(4.4), chart_data)
            chart = gf.chart
            chart.has_legend = False
            chart.font.size = Pt(10)
        else:
            bullets = []
            if prof and idx == 2:
                pairs = sorted(prof['rows'], key=lambda r: -float(str(r[prof['score']['idx']]).replace(',', '') or 0))[:5]
                bullets = [f'{r[prof["name_col"]["idx"]] if prof["name_col"] else ""} — {fmt(float(str(r[prof["score"]["idx"]]).replace(",", "")), 1)}점' for r in pairs]
            elif data and data.get('type') == 'doc':
                bullets = [p for p in (data.get('paragraphs') or [])][idx * 4: idx * 4 + 4]
            else:
                bullets = ['항목과 수치를 확정해 적습니다.', '담당과 기한을 함께 둡니다.', '확인 필요 사항을 남깁니다.']
            for i, b in enumerate(bullets[:4]):
                y = 2.2 + i * 1.0
                rect(s, 0.62, y, 0.42, 0.42, accent)
                textbox(s, 0.62, y + 0.06, 0.42, 0.3, str(i + 1), 11, True, 'FFFFFF', PP_ALIGN.CENTER)
                textbox(s, 1.25, y - 0.02, 11.2, 0.8, b[:150], 13, False, ink, line=1.35)
        page += 1

    # 마무리
    s = prs.slides.add_slide(blank)
    bg_fill(s, dark_cover)
    textbox(s, 0.95, 2.4, 8, 0.3, 'NEXT', 10, True, accent)
    textbox(s, 0.95, 2.8, 10.6, 1.2, '다음 단계 — 담당과 기한을 정해 배포합니다', 28, True, 'FFFFFF')
    textbox(s, 0.95, 4.2, 9.6, 0.9, '확정된 수치와 일정을 담당자에게 받아 같은 틀에 채웁니다. 회신 기한은 문서 발송 후 영업일 3일입니다.', 13, False, 'C9D3E0')

    prs.save(out_path)
    _normalize_pptx(out_path)
    return out_path


def _normalize_pptx(path: str) -> None:
    """python-pptx 가 만드는 차트 축 id 는 음수일 수 있다.
    OOXML 스키마(c:axId val)는 xs:unsignedInt 이므로 양수로 다시 매핑한다."""
    import re
    import shutil
    import tempfile
    import zipfile
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if re.match(r'ppt/charts/chart\d+\.xml$', item.filename):
                xml = data.decode('utf-8')
                ax = set(re.findall(r'<c:(?:axId|crossAx) val="(-?\d+)"', xml))
                mapping = {}
                for v in ax:
                    iv = int(v)
                    mapping[v] = str(iv if iv >= 0 else (2 ** 31 - abs(iv)))
                for old, new in mapping.items():
                    xml = xml.replace(f'<c:axId val="{old}"', f'<c:axId val="{new}"')
                    xml = xml.replace(f'<c:crossAx val="{old}"', f'<c:crossAx val="{new}"')
                data = xml.encode('utf-8')
            dst.writestr(item, data)
    shutil.move(tmp, path)


# ------------------------------------------------------------------ 파이프
def make(prompt: str, files: list[str], out_dir: str, pack: str | None = None) -> dict:
    os.makedirs(out_dir, exist_ok=True)
    data = None
    for f in files:
        data = read_source(f)
        break
    plan = parse_request(prompt, files[0] if files else '')
    prof = profile(data) if data else {}
    stamp = TODAY.strftime('%Y%m%d')
    base = re.sub(r'[^0-9A-Za-z가-힣]+', '-', plan['title']).strip('-') or 'document'
    written = {}
    if plan['targets'].get('excel') and prof:
        written['xlsx'] = build_xlsx(plan, prof, data, os.path.join(out_dir, f'{base}_{stamp}.xlsx'))
    if plan['targets'].get('word'):
        written['docx'] = build_docx(plan, prof, data, os.path.join(out_dir, f'{base}_{stamp}.docx'))
    if plan['targets'].get('ppt'):
        written['pptx'] = build_pptx(plan, prof, data, os.path.join(out_dir, f'{base}_{stamp}.pptx'), pack)
    return {'plan': plan, 'files': written}


if __name__ == '__main__':
    import argparse
    ap = argparse.ArgumentParser(description='문서 자동화 Python 엔진')
    sub = ap.add_subparsers(dest='cmd')
    mk = sub.add_parser('make', help='프롬프트와 파일로 문서를 만든다')
    mk.add_argument('--prompt', required=True)
    mk.add_argument('--file', action='append', default=[])
    mk.add_argument('--out', default='out')
    mk.add_argument('--pack', default=None, help='디자인 팩 id (예: ppt-consulting-precision-grid)')
    args = ap.parse_args()
    if args.cmd == 'make':
        result = make(args.prompt, args.file, args.out, args.pack)
        print(json.dumps({'plan': result['plan'], 'files': result['files']}, ensure_ascii=False, indent=2))
    else:
        ap.print_help()
