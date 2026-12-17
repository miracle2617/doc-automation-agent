#!/usr/bin/env python3
"""개발용 스모크 테스트 — 새 모듈이 브라우저에서 도는지 빠르게 확인한다."""
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PORT = int(os.environ.get('PORT', 8144))


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


PROMPTS = [
    ('judge', '업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 직원 평가 엑셀 파일 만들어줘', {'ppt': False, 'word': False, 'excel': True}, None),
    ('funcs', '대출 상환 스케줄과 투자안 NPV·IRR, 부서별 다중 조건 집합(SUMIFS·COUNTIFS), VLOOKUP·INDEX-MATCH 조회, 근속일수(DATEDIF)·영업일(NETWORKDAYS), 표준편차(STDEV.S)·백분위(PERCENTILE.INC)까지 모두 들어간 엑셀 만들어줘', {'ppt': False, 'word': False, 'excel': True}, None),
    ('pivot', '지점별·월별 매출 피벗 분석 대시보드 만들어줘', {'ppt': True, 'word': True, 'excel': True}, '지점매출_2026.csv'),
    ('letter', '2026년 반도체 시장 동향과 삼성전자 vs SK하이닉스 비교 보고서 PPT와 워드로 만들어줘', {'ppt': True, 'word': True, 'excel': True}, None),
]


def main():
    serve()
    from playwright.sync_api import sync_playwright
    errors = []
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page(viewport={'width': 1440, 'height': 1000})
        page.on('pageerror', lambda e: errors.append('pageerror: ' + str(e)))
        page.on('console', lambda m: errors.append('console: ' + m.text) if m.type == 'error' else None)
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        only = sys.argv[1] if len(sys.argv) > 1 else ''
        for name, prompt, targets, fixture in PROMPTS:
            if only and only != name:
                continue
            page.evaluate('() => document.querySelector("#reset").click()')
            if fixture:
                page.set_input_files('#file', os.path.join(ROOT, 'tests', 'fixtures', fixture))
                page.wait_for_timeout(1200)
            page.evaluate('(t) => DOCAPI.setPrompt(t)', prompt)
            page.evaluate('(t) => DOCAPI.setTargets(t)', targets)
            page.evaluate('() => DOCAPI.generate()')
            page.wait_for_timeout(400)
            page.wait_for_function('() => !DOCAPI.state.busy', timeout=90000)
            info = page.evaluate('''() => {
              const o = DOCAPI.state.out, r = DOCAPI.state.reqs;
              const x = o.excel && o.excel.model;
              const fs = x ? DOCAPI.state.reqs && DOCAPI.state.reqs.items : null;
              return {
                ppt: o.ppt && o.ppt.model.sections.length,
                word: o.word && o.word.model.sections.length,
                excel: x && x.sheets.map(s => s.name),
                mode: o.excel && o.excel.mode,
                req: r && r.summary,
                missing: r && r.items.filter(i => i.status === 'missing').map(i => i.label + ' / ' + i.evidence),
                notes: r && r.items.filter(i => i.status === 'note').map(i => i.label + ' / ' + i.evidence).slice(0, 6),
                fns: DOCAPI.functions(),
                web: DOCAPI.state.webResult && {
                  items: (DOCAPI.state.webResult.items || []).length,
                  figs: (DOCAPI.state.webResult.figures || []).length,
                  secs: (DOCAPI.state.webResult.sections || []).length,
                  cmp: DOCAPI.state.webResult.compare && DOCAPI.state.webResult.compare.rows.length,
                  targets: (DOCAPI.state.webResult.targets || []).map(t => t.name + ':' + (t.figures || []).length)
                },
                slides: (() => { const d = document.querySelector('#preview'); return d ? d.querySelectorAll('.slide').length : 0; })()
              };
            }''')
            print(name, info)
        b.close()
    print('errors:', len(errors))
    for e in errors[:12]:
        print('  ', e)
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
