#!/usr/bin/env python3
"""README·배포용 화면 캡처 — 실제 라이브 사이트(또는 로컬)에서 찍는다.

사용: python3 tests/shots.py [base_url]
기본은 로컬 서버를 띄워 찍는다. URL 을 주면 그 주소(라이브)에서 찍는다.
"""
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'docs', 'screenshots')
PORT = int(os.environ.get('PORT', 8191))


class H(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(H, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


FUNCS = ('대출 상환 스케줄과 투자안 NPV·IRR, 부서별 다중 조건 집계(SUMIFS·COUNTIFS), VLOOKUP·INDEX-MATCH 조회, '
         '근속일수(DATEDIF)·영업일(NETWORKDAYS), 표준편차(STDEV.S)·백분위(PERCENTILE.INC)까지 모두 들어간 엑셀 만들어줘')
COMPARE = '2026년 반도체 시장 동향과 삼성전자 vs SK하이닉스 비교 보고서 PPT와 워드로 만들어줘'
PIVOT = '지점별·월별 매출 피벗 분석 대시보드 만들어줘'


def main():
    os.makedirs(OUT, exist_ok=True)
    local = len(sys.argv) < 2
    if local:
        serve()
        base = f'http://127.0.0.1:{PORT}/'
    else:
        base = sys.argv[1] if sys.argv[1].endswith('/') else sys.argv[1] + '/'
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page(viewport={'width': 1440, 'height': 1000}, device_scale_factor=1.5)
        page.goto(base, wait_until='networkidle')
        page.screenshot(path=os.path.join(OUT, '01-studio.png'), full_page=True)

        # 고급 함수 엑셀 + 요청 완수 점검
        page.fill('#prompt', FUNCS)
        page.evaluate('() => DOCAPI.setTargets({ppt:false,word:false,excel:true})')
        page.click('#go')
        page.wait_for_function('() => !DOCAPI.state.busy && !!DOCAPI.state.out.excel', timeout=120000)
        page.wait_for_timeout(500)
        page.click('#resultTabs .rtab[data-tab="excel"]')
        page.wait_for_timeout(400)
        page.screenshot(path=os.path.join(OUT, '03-excel.png'), full_page=False)
        page.evaluate('() => { const t = document.querySelector(".sheet-tab[data-sheet-index=\\"1\\"]"); }')

        # 비교 보고서 (웹 조사)
        page.fill('#prompt', COMPARE)
        page.evaluate('() => DOCAPI.setTargets({ppt:true,word:true,excel:true})')
        page.click('#go')
        page.wait_for_function('() => !DOCAPI.state.busy && !!DOCAPI.state.out.word', timeout=180000)
        page.wait_for_timeout(600)
        page.click('#resultTabs .rtab[data-tab="word"]')
        page.wait_for_timeout(500)
        page.screenshot(path=os.path.join(OUT, '04-word.png'), full_page=False)
        page.click('#resultTabs .rtab[data-tab="ppt"]')
        page.wait_for_timeout(500)
        page.screenshot(path=os.path.join(OUT, '02-ppt.png'), full_page=False)
        page.screenshot(path=os.path.join(OUT, '07-websearch.png'), full_page=True)

        # 피벗·대시보드
        page.set_input_files('#file', os.path.join(ROOT, 'tests', 'fixtures', '지점매출_2026.csv'))
        page.wait_for_timeout(1200)
        page.fill('#prompt', PIVOT)
        page.evaluate('() => DOCAPI.setTargets({ppt:false,word:false,excel:true})')
        page.click('#go')
        page.wait_for_function('() => !DOCAPI.state.busy && !!DOCAPI.state.out.excel', timeout=120000)
        page.wait_for_timeout(400)
        page.click('#resultTabs .rtab[data-tab="excel"]')
        page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(OUT, '08-pivot.png'), full_page=True)

        # 디자인 팩
        try:
            page.evaluate('() => DOCAPI.setTargets({ppt:true,word:true,excel:true})')
            page.click('#openPacks')
            page.wait_for_timeout(700)
            page.screenshot(path=os.path.join(OUT, '05-design-packs.png'), full_page=False)
            page.click('#closePacks')
        except Exception as exc:
            print('packs shot skipped:', exc)

        # 요청 완수 체크리스트 펼친 모습
        try:
            panel = page.query_selector('#reqPanel')
            if panel:
                page.click('#reqPanel .req-toggle')
                page.wait_for_timeout(300)
                page.screenshot(path=os.path.join(OUT, '09-checklist.png'), full_page=False)
                if os.path.exists(os.path.join(OUT, '08-websearch-sources.png')):
                    os.remove(os.path.join(OUT, '08-websearch-sources.png'))
        except Exception as exc:
            print('checklist shot skipped:', exc)

        # 모바일
        m = b.new_page(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
        m.goto(base, wait_until='networkidle')
        m.fill('#prompt', FUNCS)
        m.wait_for_timeout(300)
        m.click('#go')
        try:
            m.wait_for_function('() => !DOCAPI.state.busy && !!DOCAPI.state.out.excel', timeout=120000)
        except Exception:
            pass
        m.wait_for_timeout(400)
        m.screenshot(path=os.path.join(OUT, '06-mobile.png'), full_page=True)
        b.close()
    print('saved to', OUT)


if __name__ == '__main__':
    main()
