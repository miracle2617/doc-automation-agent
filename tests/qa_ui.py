#!/usr/bin/env python3
"""문서 자동화 — 화면 동작·콘솔 오류·가로 스크롤·스크린샷 점검 (1440 / 390)."""
import functools
import http.server
import os
import socketserver
import sys
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out')
PORT = int(os.environ.get('PORT', 8141))


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def main():
    os.makedirs(OUT, exist_ok=True)
    serve()
    from playwright.sync_api import sync_playwright
    errors, warns = [], []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        page = ctx.new_page()
        page.on('console', lambda m: (errors if m.type == 'error' else warns).append(m.text) if m.type in ('error', 'warning') else None)
        page.on('pageerror', lambda e: errors.append('pageerror: ' + str(e)))
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        page.wait_for_timeout(500)
        page.screenshot(path=os.path.join(OUT, 'ui-01-empty-1440.png'), full_page=True)

        print('initial targets', page.evaluate('() => DOCAPI.state.targets'))
        print('pack', page.evaluate('() => DOCAPI.state.packId'))

        # 프롬프트 입력 → 요청 해석 (엑셀만)
        page.fill('#prompt', '업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 엑셀 파일 만들어줘')
        page.wait_for_timeout(400)
        print('targets excel-only', page.evaluate('() => DOCAPI.state.targets'))
        page.screenshot(path=os.path.join(OUT, 'ui-02-prompt-1440.png'), full_page=True)

        page.click('#go')
        page.wait_for_timeout(2500)
        print('out excel-only', page.evaluate('() => ({ppt: !!DOCAPI.state.out.ppt, word: !!DOCAPI.state.out.word, excel: !!DOCAPI.state.out.excel, tab: DOCAPI.state.tab})'))
        print('errors so far', errors[:5])
        page.screenshot(path=os.path.join(OUT, 'ui-03-result-excel-1440.png'), full_page=True)

        # PPT+워드 요청
        page.fill('#prompt', '4분기 실적 검토 보고서 PPT와 워드 만들어줘')
        page.wait_for_timeout(400)
        print('targets ppt-word', page.evaluate('() => DOCAPI.state.targets'))
        page.click('#go')
        page.wait_for_timeout(3000)
        print('out ppt-word', page.evaluate('() => ({ppt: !!DOCAPI.state.out.ppt, word: !!DOCAPI.state.out.word, excel: !!DOCAPI.state.out.excel})'))
        print('errors so far', errors[:5])

        for tab in ['ppt', 'word', 'excel']:
            if page.eval_on_selector(f'#resultTabs .rtab[data-tab="{tab}"]', 'b => b.disabled'):
                print('skip tab', tab)
                continue
            page.click(f'#resultTabs .rtab[data-tab="{tab}"]')
            page.wait_for_timeout(500)
            page.screenshot(path=os.path.join(OUT, f'ui-04-{tab}-1440.png'), full_page=True)

        # 디자인 팩 모달
        page.click('#openPacks')
        page.wait_for_timeout(800)
        print('packs', page.evaluate('() => document.querySelectorAll("#packGrid .pack-card").length'))
        page.screenshot(path=os.path.join(OUT, 'ui-05-packs-1440.png'), full_page=True)
        page.click('#packGrid .pack-card:nth-child(5)')
        page.click('#applyPack')
        page.wait_for_timeout(300)
        print('pack after', page.evaluate('() => DOCAPI.state.packId'))
        page.click('#go')
        page.wait_for_timeout(2500)
        print('pack applied build', page.evaluate('() => DOCAPI.state.out.ppt ? DOCAPI.state.out.ppt.name : null'))

        # 고급 설정
        page.click('#advBtn')
        page.wait_for_timeout(300)
        page.screenshot(path=os.path.join(OUT, 'ui-06-adv-1440.png'))
        page.click('#closeAdv')

        print('scroll 1440', page.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))

        # 모바일
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2, has_touch=True)
        mp = m.new_page()
        mp.on('console', lambda msg: (errors if msg.type == 'error' else warns).append('mobile: ' + msg.text) if msg.type in ('error', 'warning') else None)
        mp.on('pageerror', lambda e: errors.append('mobile pageerror: ' + str(e)))
        mp.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        mp.wait_for_timeout(400)
        mp.screenshot(path=os.path.join(OUT, 'ui-07-empty-390.png'), full_page=True)
        mp.fill('#prompt', '부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘')
        mp.wait_for_timeout(300)
        mp.click('#go')
        mp.wait_for_timeout(2500)
        print('mobile out', mp.evaluate('() => ({ppt: !!DOCAPI.state.out.ppt, word: !!DOCAPI.state.out.word, excel: !!DOCAPI.state.out.excel})'))
        mp.screenshot(path=os.path.join(OUT, 'ui-08-result-390.png'), full_page=True)
        print('scroll 390', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
        mp.click('#resultTabs .rtab[data-tab="excel"]')
        mp.wait_for_timeout(400)
        mp.screenshot(path=os.path.join(OUT, 'ui-09-excel-390.png'), full_page=True)
        print('scroll 390 excel', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))

        b.close()

    print('\nconsole errors:', len(errors))
    for e in errors[:20]:
        print('  ', e)
    print('console warnings:', len(warns))
    for w in warns[:10]:
        print('  ', w)
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
