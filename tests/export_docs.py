#!/usr/bin/env python3
"""문서 자동화 — 실제 생성 파일을 브라우저에서 만들어 tests/out/docs 에 저장한다.

시나리오
  A. 프롬프트만: 고과 70점 합격/불합격            → xlsx (빈 입력 양식 + 실수식)
  B. 고과 CSV(EUC-KR) 첨부 + 같은 조건             → xlsx (원본 열 보존 + 판정 수식)
  C. 지점 매출 CSV 첨부 + 피벗·대시보드             → xlsx (네이티브 피벗 + 차트)
  D. PDF 첨부 + PPT 요약                           → pptx
  E. PDF 첨부 + 워드 보고서                        → docx
  F. 회의록 / 기안서 / 제안서                       → docx 3종
  G. 디자인 60팩 중 8팩 PPT                         → pptx 8개
  H. 성적 xlsx 첨부 + 자료 요약                     → xlsx (요약·집계·차트)
  I. 재무 함수(PMT·NPV·IRR) 요청                     → xlsx (상환 스케줄·투자안)
  J. 인사 CSV + 어려운 함수 총동원                   → xlsx (다중조건·조회·날짜·통계·텍스트·논리)
  K. 웹 조사 + 두 기업 비교 보고서                   → pptx · docx · xlsx (비교표)
  L. 복합 다중 지시(목차·톤·조건·차트·서식·함수)     → pptx · docx · xlsx
"""
import base64
import glob
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'docs')
FIX = os.path.join(ROOT, 'tests', 'fixtures')
PORT = int(os.environ.get('PORT', 8133))

JUDGE_PROMPT = '업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 직원 평가 엑셀 파일 만들어줘'
PIVOT_PROMPT = '지점별·월별 매출 피벗 분석 대시보드 만들어줘'
FINANCE_PROMPT = '대출 상환 스케줄과 투자안 NPV·IRR·PMT·FV·PV·NPER 까지 들어간 재무 분석 엑셀 만들어줘'
FUNCS_PROMPT = ('인사 근태 자료로 부서별 다중 조건 집계(SUMIFS·COUNTIFS·AVERAGEIFS·MAXIFS·MINIFS), '
                '사번 조회(VLOOKUP·INDEX/MATCH·XLOOKUP), 근속일수와 영업일(DATEDIF·NETWORKDAYS·EDATE·EOMONTH), '
                '연봉 표준편차와 백분위(STDEV.S·PERCENTILE.INC·MEDIAN·RANK.EQ), 사번 분리(LEFT·MID·TEXTJOIN), '
                '등급 판정(IFS·SWITCH)까지 들어간 엑셀 만들어줘')
COMPARE_PROMPT = '2026년 반도체 시장 동향과 삼성전자 vs SK하이닉스 비교 보고서 PPT와 워드, 엑셀로 만들어줘'
COMPLEX_PROMPT = ('업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 정리하되 직원별 점수 분포와 부서별 비교 차트, '
                  '합격 판정 색깔 강조, 상태 드롭다운, 근속일수(DATEDIF)·영업일(NETWORKDAYS), 표준편차(STDEV.S)까지 넣고 '
                  '목차: 개요, 평가 기준, 판정 결과, 부서별 비교, 후속 조치 로 구성해서 임원 보고용 PPT와 워드, 엑셀을 만들어줘')


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


MISMATCH = []


def save(page, prefix):
    written = []
    for key, ext in (('excel', 'xlsx'), ('word', 'docx'), ('ppt', 'pptx')):
        data = page.evaluate(f'() => DOCAPI.base64("{key}")')
        if not data:
            continue
        path = os.path.join(OUT, f'{prefix}.{ext}')
        with open(path, 'wb') as f:
            f.write(base64.b64decode(data['b64']))
        written.append((os.path.basename(path), data['size']))
        if key == 'ppt':
            # 미리보기 장수와 실제 .pptx 장수가 같아야 한다
            from pptx import Presentation
            real = len(Presentation(path).slides)
            prev = page.evaluate('() => ATC.preview.deck(DOCAPI.state.out.ppt.model, DOCAPI.state.out.ppt.pack).count')
            if real != prev:
                MISMATCH.append(f'{prefix}: 미리보기 {prev}장 ≠ 파일 {real}장')
    return written


def reset(page):
    page.evaluate('() => { document.querySelector("#reset").click(); }')
    page.wait_for_timeout(120)


def attach(page, path):
    page.set_input_files('#file', path)
    page.wait_for_timeout(1200)


def run(page, prompt, targets=None):
    page.evaluate('(t) => { DOCAPI.setPrompt(t); }', prompt)
    if targets:
        page.evaluate('(t) => DOCAPI.setTargets(t)', targets)
    page.evaluate('() => DOCAPI.generate()')
    page.wait_for_function('() => !DOCAPI.state.busy', timeout=120000)
    page.wait_for_timeout(250)


def main():
    os.makedirs(OUT, exist_ok=True)
    for old in glob.glob(os.path.join(OUT, '*.xlsx')) + glob.glob(os.path.join(OUT, '*.docx')) + glob.glob(os.path.join(OUT, '*.pptx')):
        try:
            os.remove(old)     # 지난 실행의 파일로 검증하지 않도록 비운다
        except OSError:
            pass
    serve()
    from playwright.sync_api import sync_playwright
    errors = []
    total = []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        page = ctx.new_page()
        page.on('pageerror', lambda e: errors.append('pageerror: ' + str(e)))
        page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')

        # A. 프롬프트만 (엑셀)
        reset(page)
        run(page, JUDGE_PROMPT)
        total += save(page, 'A-judge-empty')
        print('A', page.evaluate('() => ({mode: DOCAPI.state.out.excel && DOCAPI.state.out.excel.mode, sheets: DOCAPI.state.out.excel && DOCAPI.state.out.excel.model.sheets.length})'))

        # B. 고과 CSV (EUC-KR) 첨부
        reset(page)
        attach(page, os.path.join(FIX, '고과평가_2026.csv'))
        run(page, JUDGE_PROMPT)
        total += save(page, 'B-judge-csv')
        print('B', page.evaluate('() => ({mode: DOCAPI.state.out.excel && DOCAPI.state.out.excel.mode, facts: DOCAPI.facts() && {rows: DOCAPI.facts().prof.rowCount, pass: DOCAPI.facts().jd.pass, fail: DOCAPI.facts().jd.fail, avg: Math.round(DOCAPI.facts().jd.col.avg*10)/10}})'))

        # C. 지점 매출 → 피벗·대시보드
        reset(page)
        attach(page, os.path.join(FIX, '지점매출_2026.csv'))
        run(page, PIVOT_PROMPT, {'excel': True})
        total += save(page, 'C-pivot')
        print('C', page.evaluate('() => ({mode: DOCAPI.state.out.excel && DOCAPI.state.out.excel.mode, pivots: DOCAPI.state.out.excel && DOCAPI.state.out.excel.model.pivots.length, charts: DOCAPI.state.out.excel && DOCAPI.state.out.excel.model.charts.length, groups: DOCAPI.facts().pivot && DOCAPI.facts().pivot.groups.length})'))

        # D. PDF → PPT
        reset(page)
        attach(page, os.path.join(FIX, '경제_전망_보고서.pdf'))
        run(page, '올린 보고서 내용으로 PPT 만들어줘', {'ppt': True, 'word': False, 'excel': False})
        total += save(page, 'D-pdf-ppt')
        print('D', page.evaluate('() => ({slides: DOCAPI.state.out.ppt && DOCAPI.state.out.ppt.model.sections.length, title: DOCAPI.state.out.ppt && DOCAPI.state.out.ppt.model.title})'))

        # E. PDF → 워드
        reset(page)
        attach(page, os.path.join(FIX, '경제_전망_보고서.pdf'))
        run(page, '올린 내용을 워드 보고서로 정리해줘', {'ppt': False, 'word': True, 'excel': False})
        total += save(page, 'E-pdf-word')
        print('E', page.evaluate('() => ({sections: DOCAPI.state.out.word && DOCAPI.state.out.word.model.sections.length, kind: DOCAPI.state.out.word && DOCAPI.state.out.word.model.kind})'))

        # F. 회의록 / 기안서 / 제안서
        for i, (prompt, name) in enumerate([
            ('12월 주간 운영 회의록 만들어줘', 'F-minutes'),
            ('사무용 비품 구매 기안서 만들어줘', 'F-draft'),
            ('협력사 물류 자동화 제안서 만들어줘', 'F-proposal'),
        ]):
            reset(page)
            run(page, prompt, {'ppt': False, 'word': True, 'excel': False})
            total += save(page, name)
            print('F', name, page.evaluate('() => DOCAPI.state.out.word && DOCAPI.state.out.word.model.kind'))

        # G. 디자인 8팩
        packs = page.evaluate('() => ATC.design.list().filter(p=>p.recommended).map(p=>p.id).concat(ATC.design.list().slice(0,20).map(p=>p.id))')
        seen, picked = set(), []
        for pid in packs:
            if pid in seen:
                continue
            seen.add(pid)
            picked.append(pid)
            if len(picked) >= 8:
                break
        reset(page)
        attach(page, os.path.join(FIX, '고과평가_2026.csv'))
        run(page, JUDGE_PROMPT + ' PPT와 워드로도 만들어줘', {'ppt': True, 'word': True, 'excel': True})
        for pid in picked:
            page.evaluate('(id) => DOCAPI.setPack(id)', pid)
            page.evaluate('() => DOCAPI.generate()')
            page.wait_for_function('() => !DOCAPI.state.busy', timeout=120000)
            page.wait_for_timeout(200)
            data = page.evaluate('() => DOCAPI.base64("ppt")')
            if not data:
                print('  pack skip (no ppt):', pid)
                continue
            path = os.path.join(OUT, f'G-pack-{pid}.pptx')
            with open(path, 'wb') as f:
                f.write(base64.b64decode(data['b64']))
            total.append((os.path.basename(path), data['size']))
        print('G', len(picked), 'packs')

        # H. 성적 xlsx → 자료 요약
        reset(page)
        attach(page, os.path.join(FIX, '3학년_성적.xlsx'))
        run(page, '성적 자료로 요약 엑셀과 워드 보고서 만들어줘', {'ppt': False, 'word': True, 'excel': True})
        total += save(page, 'H-data')
        print('H', page.evaluate('() => ({mode: DOCAPI.state.out.excel && DOCAPI.state.out.excel.mode, sheets: DOCAPI.state.out.excel.model.sheets.map(s=>s.name)})'))

        # I. 재무 함수 — 대출 상환·투자안
        reset(page)
        run(page, FINANCE_PROMPT, {'ppt': False, 'word': False, 'excel': True})
        total += save(page, 'I-finance')
        print('I', page.evaluate('() => ({sheets: DOCAPI.state.out.excel.model.sheets.map(s=>s.name), fns: DOCAPI.functions()})'))

        # J. 인사 CSV + 어려운 함수 총동원
        reset(page)
        attach(page, os.path.join(FIX, '인사_근태_2026.csv'))
        run(page, FUNCS_PROMPT, {'ppt': False, 'word': False, 'excel': True})
        total += save(page, 'J-funcs')
        print('J', page.evaluate('() => ({sheets: DOCAPI.state.out.excel.model.sheets.map(s=>s.name), fns: DOCAPI.functions().length, req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary})'))

        # K. 웹 조사 + 두 기업 비교
        reset(page)
        run(page, COMPARE_PROMPT, {'ppt': True, 'word': True, 'excel': True})
        page.wait_for_timeout(1200)
        total += save(page, 'K-compare')
        print('K', page.evaluate('() => ({web: DOCAPI.state.webResult && {items: (DOCAPI.state.webResult.items||[]).length, secs: (DOCAPI.state.webResult.sections||[]).length, cmp: DOCAPI.state.webResult.compare && DOCAPI.state.webResult.compare.rows.length}, req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary, slides: DOCAPI.state.out.ppt && DOCAPI.state.out.ppt.model.sections.length})'))

        # L. 복합 다중 지시 — 목차·톤·조건·차트·서식·함수
        reset(page)
        attach(page, os.path.join(FIX, '고과평가_2026.csv'))
        run(page, COMPLEX_PROMPT, {'ppt': True, 'word': True, 'excel': True})
        total += save(page, 'L-complex')
        print('L', page.evaluate('() => ({req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary, missing: DOCAPI.state.reqs && DOCAPI.state.reqs.items.filter(i=>i.status==="missing").map(i=>i.label), sheets: DOCAPI.state.out.excel.model.sheets.map(s=>s.name), slides: DOCAPI.state.out.ppt.model.sections.length})'))

        b.close()

    print('\nfiles:', len(total))
    for name, size in total:
        print('  ', name, size)
    print('미리보기·파일 장수 불일치:', len(MISMATCH))
    for m in MISMATCH:
        print('  -', m)
    print('console errors:', len(errors))
    for e in errors[:10]:
        print('  ', e)
    return 1 if errors or MISMATCH else 0


if __name__ == '__main__':
    sys.exit(main())
