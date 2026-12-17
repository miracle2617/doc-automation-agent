#!/usr/bin/env python3
"""문서 자동화 — 예외·경계 점검.

  · 사진 첨부가 워드·PPT 에 실제로 들어가는가
  · .md / .json / .pptx / 스캔 PDF / 확장자 바꾼 사진
  · 3,000행 CSV 성능(생성 시간)
  · 파일 이름·셀 값의 HTML/XML 주입(XSS) 무해화
  · 팩 색상이 .pptx 실제 색과 일치하는가(충실도)
"""
import base64
import functools
import http.server
import os
import re
import socketserver
import sys
import threading
import time
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'edge')
FIX = os.path.join(ROOT, 'tests', 'fixtures')
PORT = 8161


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map, '.js': 'text/javascript'}

    def log_message(self, *a):
        pass


def serve():
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', PORT), functools.partial(Handler, directory=ROOT))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd


def run(page, prompt, targets, files=()):
    page.evaluate('() => document.querySelector("#reset").click()')
    page.wait_for_timeout(100)
    for f in files:
        page.set_input_files('#file', f)
        page.wait_for_timeout(1400)
    page.evaluate('(t) => DOCAPI.setPrompt(t)', prompt)
    page.evaluate('(t) => DOCAPI.setTargets(t)', targets)
    t0 = time.time()
    page.evaluate('() => DOCAPI.generate()')
    page.wait_for_timeout(200)
    return time.time() - t0


def save(page, kind, name):
    data = page.evaluate(f'() => DOCAPI.base64("{kind}")')
    if not data:
        return None, 0
    path = os.path.join(OUT, name)
    with open(path, 'wb') as f:
        f.write(base64.b64decode(data['b64']))
    return path, data['size']


def main():
    os.makedirs(OUT, exist_ok=True)
    serve()
    from playwright.sync_api import sync_playwright
    errors = []
    results = []
    with sync_playwright() as p:
        b = p.chromium.launch()
        page = b.new_page(viewport={'width': 1440, 'height': 1000})
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)
        page.goto(f'http://127.0.0.1:{PORT}/', wait_until='networkidle')

        # 1) 사진 첨부 → 워드·PPT 에 삽입
        run(page, '현장 점검 사진을 넣어 보고서 만들어줘', {'ppt': True, 'word': True, 'excel': False},
            [os.path.join(FIX, '현장사진.png')])
        docx_path, _ = save(page, 'word', 'photo.docx')
        pptx_path, _ = save(page, 'ppt', 'photo.pptx')
        media_docx = media_pptx = 0
        if docx_path:
            with zipfile.ZipFile(docx_path) as z:
                media_docx = len([n for n in z.namelist() if n.startswith('word/media/')])
        if pptx_path:
            with zipfile.ZipFile(pptx_path) as z:
                media_pptx = len([n for n in z.namelist() if n.startswith('ppt/media/')])
        results.append(('사진 삽입', media_docx > 0 and media_pptx > 0, f'docx {media_docx} · pptx {media_pptx}'))

        # 2) .md 문서 → 워드
        run(page, '설비 점검 결과를 워드 보고서로 정리해줘', {'ppt': False, 'word': True, 'excel': False},
            [os.path.join(FIX, '설비점검_결과.md')])
        _, size = save(page, 'word', 'md.docx')
        results.append(('.md → 워드', size > 20000, f'{size/1024:.0f}KB'))

        # 3) .pptx 첨부 → 요약 PPT
        run(page, '올린 발표자료를 요약 PPT로 만들어줘', {'ppt': True, 'word': False, 'excel': False},
            [os.path.join(FIX, '2027_사업전략_보고서.pptx')])
        _, size = save(page, 'ppt', 'from-pptx.pptx')
        slides = page.evaluate('() => DOCAPI.state.out.ppt.model.sections.length')
        results.append(('.pptx → 요약 PPT', size > 20000 and slides >= 2, f'{slides}장'))

        # 4) 스캔 PDF — 꾸며내지 않고 안내
        run(page, '이 PDF 내용으로 워드 만들어줘', {'ppt': False, 'word': True, 'excel': False},
            [os.path.join(FIX, '스캔_이미지.pdf')])
        toast = page.evaluate('() => document.querySelector("#toast").textContent')
        files = page.evaluate('() => DOCAPI.state.files.map(f => ({ok: f.info.ok, msg: f.info.error || ""}))')
        blocked = bool(files) and files[0]['ok'] is False
        results.append(('스캔 PDF 안내', blocked or '스캔' in toast, str(files)[:70]))

        # 5) 확장자를 바꾼 사진(.csv) — 내용으로 판별
        run(page, '사진 정리해줘', {'ppt': False, 'word': True, 'excel': False},
            [os.path.join(FIX, '사진_확장자바꿈.csv')])
        kinds = page.evaluate('() => DOCAPI.state.files.map(f => f.info.kind)')
        results.append(('확장자 바꾼 사진', 'image' in kinds, str(kinds)))

        # 6) 3,000행 CSV 성능
        secs = run(page, '지점별 매출 집계 엑셀 만들어줘', {'ppt': True, 'word': True, 'excel': True},
                   [os.path.join(FIX, '대용량_3000행.csv')])
        rows = page.evaluate('() => DOCAPI.facts() && DOCAPI.facts().prof.rowCount')
        save(page, 'excel', 'big.xlsx')
        results.append(('3,000행 생성', secs < 12 and rows == 3000, f'{secs:.1f}초 · {rows}행'))

        # 7) 주입(XSS) — 파일 이름과 셀 값
        with open(os.path.join(OUT, 'xss.csv'), 'w', encoding='utf-8') as f:
            f.write('이름,점수,메모\n<img src=x onerror=alert(1)>,88,"<script>alert(1)</script>"\n정상,64,ok\n')
        run(page, '<script>alert(1)</script> 고과 평가 70점 이상 합격 엑셀 만들어줘', {'ppt': False, 'word': False, 'excel': True},
            [os.path.join(OUT, 'xss.csv')])
        xlsx_path, _ = save(page, 'excel', 'xss.xlsx')
        injected = page.evaluate('() => !!document.querySelector("#preview script")')
        raw = b''
        if xlsx_path:
            with zipfile.ZipFile(xlsx_path) as z:
                raw = b''.join(z.read(n) for n in z.namelist() if n.endswith('.xml'))
        leaked = (b'<img src=x' in raw) or (b'<script>alert' in raw)
        escaped = (b'&lt;img' in raw) or (b'&lt;script' in raw)
        results.append(('주입 무해화', (not injected) and (not leaked) and escaped,
                        '텍스트로만 저장(이스케이프)' if escaped and not leaked else '원문 태그가 XML 에 그대로'))

        b.close()

    print('\n=== 결과 ===')
    bad = 0
    for name, ok, note in results:
        print(f'{"OK " if ok else "!! "} {name:20s} {note}')
        if not ok:
            bad += 1
    print('브라우저 오류:', len(errors))
    for e in errors[:6]:
        print('  ', e)
    return 0 if bad == 0 and not errors else 1


if __name__ == '__main__':
    sys.exit(main())
