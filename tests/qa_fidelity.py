#!/usr/bin/env python3
"""문서 자동화 — 팩 충실도 점검: 고른 디자인 팩의 색이 .pptx 실제 색과 같은가."""
import base64
import functools
import http.server
import os
import re
import socketserver
import sys
import threading
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'fidelity')
FIX = os.path.join(ROOT, 'tests', 'fixtures')
PORT = 8162


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def main():
    os.makedirs(OUT, exist_ok=True)
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    from playwright.sync_api import sync_playwright
    bad = 0
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page()
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')
        page.set_input_files('#file', os.path.join(FIX, '고과평가_2026.csv'))
        page.wait_for_timeout(1200)
        page.evaluate('''() => { DOCAPI.setPrompt('업무 고과 평가에서 70점 이상은 합격, 미만은 불합격 PPT 만들어줘'); DOCAPI.setTargets({ppt:true, word:false, excel:false}); }''')
        packs = page.evaluate('() => ATC.design.list().map(p => ({id:p.id, name:p.name, accent:p.palette.accent, bg:p.palette.bg, ink:p.palette.ink}))')
        sample = packs[:6] + packs[-2:]
        for pk in sample:
            page.evaluate('(id) => DOCAPI.setPack(id)', pk['id'])
            page.evaluate('() => DOCAPI.generate()')
            page.wait_for_timeout(250)
            data = page.evaluate('() => DOCAPI.base64("ppt")')
            path = os.path.join(OUT, pk['id'] + '.pptx')
            with open(path, 'wb') as f:
                f.write(base64.b64decode(data['b64']))
            with zipfile.ZipFile(path) as z:
                slide = z.read('ppt/slides/slide2.xml').decode('utf-8')
                theme = z.read('ppt/theme/theme1.xml').decode('utf-8')
            colors = set(re.findall(r'srgbClr val="([0-9A-Fa-f]{6})"', slide + theme))
            want = {pk['accent'].upper(), pk['bg'].upper()}
            hit = want & {c.upper() for c in colors}
            ok = len(hit) >= 1
            print(f'{"OK " if ok else "!! "} {pk["name"][:28]:30s} accent {pk["accent"]} bg {pk["bg"]} · 파일 색 {len(colors)}종 · 일치 {sorted(hit)}')
            if not ok:
                bad += 1
        b.close()
    print(f'\n팩 충실도 불일치 {bad}건')
    return 0 if bad == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
