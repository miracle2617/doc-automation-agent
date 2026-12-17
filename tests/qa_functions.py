#!/usr/bin/env python3
"""문서 자동화 — 엑셀 함수 검증 (접두사 규칙 · 수식 문법 · 독립 계산 대조)

1) 파일에 실제로 저장된 수식에서 함수 이름을 뽑아 OOXML 접두사(_xlfn.) 규칙을 검사한다.
   - 2007년 이후 함수(MAXIFS·MINIFS·XLOOKUP·IFS·SWITCH·TEXTJOIN·STDEV.S·PERCENTILE.INC·RANK.EQ …)는
     반드시 `_xlfn.` 이 붙어야 Excel 이 알아본다. 없으면 #NAME? 이 된다.
   - 원래 규격에 있는 함수(SUMIFS·COUNTIFS·VLOOKUP·PMT·DATEDIF …)에 붙으면 그것도 #NAME? 이 된다.
2) 수식의 괄호·따옴표 짝을 검사한다.
3) openpyxl·formulas 두 라이브러리로 파일을 열어, formulas 가 독립적으로 다시 계산한 값과
   파일에 저장된 캐시값을 대조한다 (수식이 실제로 의도한 값을 내는지 교차 검증).

사용: python3 tests/qa_functions.py [파일들...]
종료코드 0 = 접두사 위반 0 · 계산 불일치 0
"""
import glob
import math
import os
import re
import sys

from lxml import etree
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'out', 'docs')
SML = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

# [MS-XLSX] 2.2.3 Future functions — 접두사가 필요한 함수
FUTURE = set("""
ACOT ACOTH AGGREGATE ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV
BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE
CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT
CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP
ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE
FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS
HSTACK HYPGEOM.DIST IFNA IFS ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV
MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST
NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC
PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ
REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH
T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT
TOCOL TOROW UNICHAR UNICODE UNIQUE VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS
XLOOKUP XMATCH XOR Z.TEST
""".split())

# 접두사가 없는 함수 (원래 규격 + 개별 규칙)
CLASSIC = set("""
SUM SUMIF SUMIFS SUMPRODUCT COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS AVERAGE AVERAGEA AVERAGEIF
AVERAGEIFS MAX MIN MAXA MINA MEDIAN MODE RANK PERCENTILE QUARTILE STDEV STDEVP VAR VARP
IF IFERROR AND OR NOT TRUE FALSE NA VLOOKUP HLOOKUP LOOKUP INDEX MATCH CHOOSE OFFSET INDIRECT
ROWS COLUMNS PMT PPMT IPMT FV PV NPV IRR MIRR NPER RATE SLN SYD DB DDB
DATEDIF DATE DATEVALUE DAY MONTH YEAR EDATE EOMONTH NETWORKDAYS WORKDAY TODAY NOW WEEKDAY WEEKNUM
TIME HOUR MINUTE SECOND LEFT RIGHT MID LEN TRIM UPPER LOWER PROPER SUBSTITUTE REPLACE FIND SEARCH
TEXT VALUE REPT EXACT CLEAN CHAR CODE ROUND ROUNDUP ROUNDDOWN INT ABS MOD QUOTIENT POWER SQRT EXP
LN LOG LOG10 CEILING FLOOR SIGN RAND RANDBETWEEN GCD LCM ISBLANK ISERROR ISERR ISNA ISNUMBER
ISTEXT ISLOGICAL ISEVEN ISODD TYPE N T CONCATENATE CORREL LARGE SMALL SUBTOTAL ADDRESS AREAS ROW
COLUMN TRANSPOSE MMULT MINVERSE MDETERM NETWORKDAYS.INTL WORKDAY.INTL ISO.CEILING ECMA.CEILING
""".split())

CALL_RE = re.compile(r'(_xlfn\._xlws\.|_xlfn\.|_xlws\.)?([A-Za-z_][A-Za-z0-9_.]*)\s*\(')


def formulas_from_xml(path):
    """파일에 실제 수식(<f>)으로 저장된 셀만 — (시트, 셀, 수식).
    안내 문구로 적은 '=RANK.EQ(...)' 같은 텍스트는 제외한다."""
    out = []
    wb = openpyxl.load_workbook(path, data_only=False)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == 'f' and isinstance(c.value, str):
                    out.append((ws.title, c.coordinate, c.value))
    return out


def strip_strings(f):
    """따옴표 안(문자열·시트 이름)을 지워 함수 이름만 남긴다"""
    out = []
    i = 0
    while i < len(f):
        ch = f[i]
        if ch == '"':
            i += 1
            while i < len(f):
                if f[i] == '"':
                    if i + 1 < len(f) and f[i + 1] == '"':
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            out.append(' ')
            continue
        if ch == "'":
            i += 1
            while i < len(f):
                if f[i] == "'":
                    if i + 1 < len(f) and f[i + 1] == "'":
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            out.append(' ')
            continue
        out.append(ch)
        i += 1
    return ''.join(out)


def audit_formula(f):
    issues = []
    bare = strip_strings(f)
    # 괄호·따옴표 짝
    depth = 0
    for ch in bare:
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
            if depth < 0:
                issues.append(('syntax', '닫는 괄호가 더 많음'))
                break
    if depth > 0:
        issues.append(('syntax', '괄호가 닫히지 않음'))
    if bare.count('"') % 2:
        issues.append(('syntax', '따옴표 짝이 맞지 않음'))
    for m in CALL_RE.finditer(bare):
        prefix, name = m.group(1) or '', m.group(2)
        up = name.upper()
        if re.fullmatch(r'[A-Z]{1,3}[0-9]+', up):
            continue   # 셀 주소
        if up in FUTURE and not prefix:
            issues.append(('prefix_missing', name))
        elif prefix and up in CLASSIC:
            issues.append(('prefix_unneeded', prefix + name))
        elif prefix and up not in FUTURE and up not in CLASSIC:
            issues.append(('prefix_unknown', prefix + name))
        elif not prefix and up not in FUTURE and up not in CLASSIC:
            issues.append(('unknown_function', name))
    return issues


def flatten(v):
    """formulas 결과값 → 파이썬 값"""
    while isinstance(v, list):
        if not v:
            return None
        v = v[0]
    if v is None:
        return None
    if isinstance(v, str):
        return v
    try:
        import numpy as np
        if isinstance(v, np.ndarray):
            return flatten(v.tolist())
        if isinstance(v, (np.floating, np.integer)):
            return float(v)
    except Exception:
        pass
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    if hasattr(v, 'value'):
        return flatten(v.value)
    return v


def compare_values(cached, computed):
    if isinstance(computed, str) and computed.startswith('#'):
        return 'error', computed
    if isinstance(computed, str) and computed == '#NAME?':
        return 'error', computed
    if cached in (None, '') and (computed in (None, '', 0, 0.0)):
        return 'blank', None
    if cached in (None, ''):
        return 'blank', None
    if isinstance(computed, str) and not isinstance(cached, (int, float)):
        if str(cached).strip() == computed.strip():
            return 'ok', None
        return 'diff', f'{cached!r} ≠ {computed!r}'
    try:
        a = float(cached)
        b = float(computed)
    except Exception:
        return 'diff', f'{cached!r} ≠ {computed!r}'
    if abs(a - b) <= max(0.02, abs(a) * 1e-6):
        return 'ok', None
    return 'diff', f'{a:,.4f} ≠ {b:,.4f}'


def evaluate(path):
    """formulas 로 독립 재계산 → {(시트, 셀): 값}"""
    try:
        import formulas
    except Exception:
        return None, 'formulas 라이브러리 없음'
    try:
        xl = formulas.ExcelModel().loads(path).finish()
        sol = xl.calculate()
    except Exception as e:
        return None, f'{type(e).__name__}: {str(e)[:160]}'
    out = {}
    for key, val in sol.items():
        m = re.match(r"^'?\[[^\]]+\](.+?)'?!([A-Z]+\d+)$", key)
        if not m:
            continue
        out[(m.group(1), m.group(2))] = flatten(getattr(val, 'value', val))
    return out, ''


# ---------------------------------------------------------------- 재무 검증
# 값을 넣은 뒤 formulas 로 다시 계산해, Python 으로 직접 계산한 값과 대조한다.
# (수식 인자 순서가 틀리면 PMT·NPV·IRR 이 다르게 나온다)
def pmt(rate, nper, pv):
    if rate == 0:
        return -pv / nper
    return -pv * rate / (1 - (1 + rate) ** -nper)


def fv0(rate, nper, payment):
    if rate == 0:
        return -payment * nper
    return -payment * ((1 + rate) ** nper - 1) / rate


def pv0(rate, nper, payment):
    if rate == 0:
        return -payment * nper
    return -payment * (1 - (1 + rate) ** -nper) / rate


def nper0(rate, payment, pv_val):
    if rate == 0:
        return -pv_val / payment
    return math.log((payment / rate) / (pv_val + payment / rate)) / math.log(1 + rate)


def npv0(rate, flows):
    return flows[0] + sum(cf / (1 + rate) ** (i + 1) for i, cf in enumerate(flows[1:]))


def irr0(flows):
    lo, hi = -0.99, 2.0
    for _ in range(200):
        mid = (lo + hi) / 2
        if npv0(mid, flows) > 0:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def check_finance(path):
    """재무 시트에 값을 넣고 계산이 맞는지 확인 — (검사수, 불일치목록)"""
    import shutil
    import tempfile
    wb = openpyxl.load_workbook(path)
    if '재무 분석' not in wb.sheetnames:
        return 0, []
    ws = wb['재무 분석']
    rows = {}
    for r in range(1, ws.max_row + 1):
        label = ws.cell(row=r, column=1).value
        if isinstance(label, str):
            rows.setdefault(label.strip(), r)
    need = ['연이율', '기간(개월)', '대출금액', '할인율', '0년', '5년']
    missing = [n for n in need if n not in rows]
    if missing:
        return 0, [f'재무 시트 입력 칸 없음: {missing}']

    rate, term, amt, disc = 0.049, 36, 30000000, 0.08
    flows = [-50000000, 15000000, 18000000, 20000000, 12000000, 8000000]
    ws.cell(row=rows['연이율'], column=2).value = rate
    ws.cell(row=rows['기간(개월)'], column=2).value = term
    ws.cell(row=rows['대출금액'], column=2).value = amt
    ws.cell(row=rows['할인율'], column=2).value = disc
    for y, cf in enumerate(flows):
        ws.cell(row=rows[f'{y}년'], column=2).value = cf
    tmp = tempfile.mktemp(suffix='.xlsx')
    wb.save(tmp)
    computed, err = evaluate(tmp)
    try:
        os.remove(tmp)
    except OSError:
        pass
    if computed is None:
        return 0, [f'재무 시트 재계산 실패 — {err}']

    m_rate = rate / 12
    pay = pmt(m_rate, term, -amt)          # 수식과 같은 인자(대출금액은 음수)
    expect = {
        '월 상환액': pay,
        '총 상환액': pay * term,
        '총 이자': pay * term - amt,
        '상환 개월(NPER)': nper0(m_rate, pay, -amt),
        '적립식 만기액(FV)': fv0(m_rate, term, -pay),
        '상환액의 현재가치(PV)': pv0(m_rate, term, -pay),
        'NPV(순현재가치)': npv0(disc, flows),
        'IRR(내부수익률)': irr0(flows)
    }
    issues = []
    checked = 0
    for label, want in expect.items():
        r = rows.get(label)
        if not r:
            issues.append(f'라벨 없음: {label}')
            continue
        cell = openpyxl.utils.get_column_letter(2) + str(r)
        got = computed.get(('재무 분석', cell))
        checked += 1
        if not isinstance(got, (int, float)):
            issues.append(f'{label}({cell}) 계산값 없음 — {got}')
            continue
        if abs(got - want) > max(1.0, abs(want) * 1e-4):
            issues.append(f'{label}({cell}) {got:,.2f} ≠ 기대 {want:,.2f}')
    return checked, issues


def main():
    files = sys.argv[1:]
    if not files:
        files = sorted(glob.glob(os.path.join(OUT, '*.xlsx')))
    if not files:
        print('검증할 xlsx 가 없습니다. 먼저 tests/export_docs.py 를 실행하세요.')
        return 2
    total_issues = 0
    total_diff = 0
    total_cells = 0
    funcs_seen = {}
    for f in files:
        name = os.path.basename(f)
        forms = formulas_from_xml(f)
        issues = []
        for sheet, cell, fm in forms:
            for kind, detail in audit_formula(fm):
                issues.append(f'{sheet}!{cell} {kind}: {detail} — {fm[:90]}')
            for m in CALL_RE.finditer(strip_strings(fm)):
                up = (m.group(2) or '').upper()
                if up and not re.fullmatch(r'[A-Z]{1,3}[0-9]+', up):
                    funcs_seen[up] = funcs_seen.get(up, 0) + 1
        computed, err = evaluate(f)
        diffs, errors, blanks, oks = [], [], 0, 0
        if computed is None:
            errors.append('재계산 실패 — ' + err)
        else:
            wb = openpyxl.load_workbook(f, data_only=True)
            for sheet, cell, fm in forms:
                cached = wb[sheet][cell].value
                got = computed.get((sheet, cell), 'MISSING')
                if got == 'MISSING':
                    if cached in (None, ''):
                        blanks += 1
                        continue
                    diffs.append(f'{sheet}!{cell} 계산값 없음 (저장값 {cached!r})')
                    continue
                state, detail = compare_values(cached, got)
                if state == 'ok':
                    oks += 1
                elif state == 'blank':
                    blanks += 1
                elif state == 'error':
                    errors.append(f'{sheet}!{cell} 오류값 {detail} — {fm[:80]}')
                else:
                    diffs.append(f'{sheet}!{cell} {detail} — {fm[:80]}')
        total_cells += len(forms)
        status = 'OK' if not issues and not diffs and not errors else (
            f'접두사 {len(issues)} · 불일치 {len(diffs)} · 오류 {len(errors)}')
        print(f'{name:32s} 수식 {len(forms):4d}  계산일치 {oks:4d}  빈칸 {blanks:4d}  {status}')
        for i in issues[:6]:
            print('    - 접두사', i)
        for i in diffs[:6]:
            print('    - 불일치', i)
        for i in errors[:6]:
            print('    - 오류  ', i)
        total_issues += len(issues)
        total_diff += len(diffs) + len(errors)
    print('\n검사한 수식 %d개 · 접두사 위반 %d · 계산 불일치 %d' % (total_cells, total_issues, total_diff))
    print('사용된 함수 %d종: %s' % (len(funcs_seen), ', '.join(sorted(funcs_seen))))

    fin = os.path.join(OUT, 'I-finance.xlsx')
    fin_bad = 0
    if os.path.exists(fin):
        checked, issues = check_finance(fin)
        print('\n재무 계산 검증 — 입력을 넣고 재계산: %d개 항목' % checked)
        for i in issues[:8]:
            print('    -', i)
        fin_bad = len(issues)
        if not issues:
            print('    PMT·NPER·FV·PV·NPV·IRR 모두 Python 독립 계산과 일치')
    return 0 if total_issues == 0 and total_diff == 0 and fin_bad == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
