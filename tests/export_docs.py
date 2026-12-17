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


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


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
    page.wait_for_timeout(400)


def main():
    os.makedirs(OUT, exist_ok=True)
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
            page.wait_for_timeout(250)
            data = page.evaluate('() => DOCAPI.base64("ppt")')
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

        b.close()

    print('\nfiles:', len(total))
    for name, size in total:
        print('  ', name, size)
    print('console errors:', len(errors))
    for e in errors[:10]:
        print('  ', e)
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
