#!/usr/bin/env python3
"""생성된 워크북의 수식·캐시값을 그대로 찍어 본다 (개발 확인용)."""
import functools
import http.server
import json
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PORT = int(os.environ.get('PORT', 8155))


class H(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(H, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


PROMPT = ('인사 근태 자료로 부서별 다중 조건 집계(SUMIFS·COUNTIFS·AVERAGEIFS·MAXIFS·MINIFS), '
          '사번 조회(VLOOKUP·INDEX/MATCH·XLOOKUP), 근속일수와 영업일(DATEDIF·NETWORKDAYS·EDATE·EOMONTH), '
          '연봉 표준편차와 백분위(STDEV.S·PERCENTILE.INC·MEDIAN·RANK.EQ), 사번 분리(LEFT·MID·TEXTJOIN), '
          '등급 판정(IFS·SWITCH)까지 들어간 엑셀 만들어줘')


def main():
    serve()
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page(viewport={'width': 1440, 'height': 1000})
        errs = []
        page.on('pageerror', lambda e: errs.append(str(e)))
        page.on('console', lambda m: errs.append(m.text) if m.type == 'error' else None)
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        page.set_input_files('#file', os.path.join(ROOT, 'tests', 'fixtures', '인사_근태_2026.csv'))
        page.wait_for_timeout(1400)
        page.evaluate('(t) => DOCAPI.setPrompt(t)', PROMPT)
        page.evaluate('() => DOCAPI.setTargets({ppt:false,word:false,excel:true})')
        page.evaluate('() => DOCAPI.generate()')
        page.wait_for_function('() => !DOCAPI.state.busy', timeout=90000)
        data = page.evaluate('''() => {
          const b = DOCAPI.state.out.excel && DOCAPI.state.out.excel.model;
          if (!b) return null;
          return { sheets: b.sheets.map(sh => ({
            name: sh.name,
            rows: (sh.blocks||[]).filter(x=>['title','sub','heading','note'].includes(x.t)).map(x=>x.text).slice(0,3),
            formulas: (sh.blocks||[]).filter(x=>x.t==='table').flatMap(tb => (tb.rows||[]).map((r,i)=> r.map((c,ci)=> (c&&c.f&&{c:ci,f:c.f,v:c.v})).filter(Boolean))).slice(0,4)
          })), req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary };
        }''')
        print(json.dumps(data, ensure_ascii=False, indent=1)[:12000])
        print('errors', errs)
        b.close()


if __name__ == '__main__':
    main()
