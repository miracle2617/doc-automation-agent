#!/usr/bin/env python3
"""문서 자동화 — 실제 GitHub Pages 라이브 점검.

  https://miracle2617.github.io/doc-automation-agent/ 에서
  · 콘솔 오류 0 · 404 없음 · 1440/390 가로 스크롤 0
  · 실제 생성 파일을 꺼내 XSD 검증까지
"""
import base64
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'live')
FIX = os.path.join(ROOT, 'tests', 'fixtures')
URL = os.environ.get('LIVE_URL', 'https://miracle2617.github.io/doc-automation-agent/')


def main():
    os.makedirs(OUT, exist_ok=True)
    from playwright.sync_api import sync_playwright
    errors, missing = [], []
    live_ok = False
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        page = ctx.new_page()
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)
        page.on('response', lambda r: missing.append((r.status, r.url)) if r.status >= 400 else None)
        page.goto(URL, wait_until='networkidle')
        page.wait_for_timeout(600)
        print('title:', page.title())
        page.screenshot(path=os.path.join(OUT, 'live-01.png'))

        page.set_input_files('#file', os.path.join(FIX, '고과평가_2026.csv'))
        page.wait_for_timeout(1500)
        page.evaluate('''() => { DOCAPI.setPrompt('업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 엑셀 파일 만들어줘 PPT와 워드로도 만들어줘'); DOCAPI.setTargets({ppt:true,word:true,excel:true}); }''')
        page.evaluate('() => DOCAPI.generate()')
        page.wait_for_timeout(700)
        out = page.evaluate('() => ({ppt:!!DOCAPI.state.out.ppt, word:!!DOCAPI.state.out.word, excel:!!DOCAPI.state.out.excel})')
        print('생성:', out)
        page.screenshot(path=os.path.join(OUT, 'live-02-excel.png'))
        page.click('#resultTabs .rtab[data-tab="ppt"]')
        page.wait_for_timeout(600)
        page.screenshot(path=os.path.join(OUT, 'live-03-ppt.png'))

        page.click('#openPacks')
        page.wait_for_timeout(900)
        print('팩 카드:', page.evaluate('() => document.querySelectorAll("#packGrid .pack-card").length'),
              '· 썸네일 정상:', page.evaluate('() => [...document.querySelectorAll(".pack-thumb")].slice(0, 8).every(i => i.complete && i.naturalWidth > 0)'))
        page.screenshot(path=os.path.join(OUT, 'live-04-packs.png'))
        page.keyboard.press('Escape')

        files = []
        for key, ext in (('excel', 'xlsx'), ('word', 'docx'), ('ppt', 'pptx')):
            data = page.evaluate(f'() => DOCAPI.base64("{key}")')
            if not data:
                continue
            path = os.path.join(OUT, 'live.' + ext)
            with open(path, 'wb') as f:
                f.write(base64.b64decode(data['b64']))
            files.append(path)

        print('1440 scroll:', page.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))

        # ---------------------------------------------------- 라이브 웹검색
        page.click('#reset')
        page.evaluate('() => { DOCAPI.setWeb(true); DOCAPI.setPrompt("2026년 반도체 시장 동향과 주요 기업 비교 보고서 PPT와 워드로 만들어줘"); }')
        page.wait_for_timeout(400)
        page.click('#go')
        try:
            page.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.word && DOCAPI.state.out.ppt)',
                                   timeout=90000)
        except Exception as exc:
            errors.append('websearch wait: ' + str(exc)[:120])
        page.wait_for_timeout(600)
        web = page.evaluate('() => { const w = DOCAPI.web() || {}; return {queries: (w.queries||[]).length, '
                            'items: (w.items||[]).length, figures: (w.figures||[]).length, '
                            'providers: (w.providers||[]).map(p => p.label + ":" + p.count), '
                            'headings: DOCAPI.state.out.word ? DOCAPI.state.out.word.model.sections.map(s => s.heading) : []}; }')
        print('라이브 웹검색:', web)
        live_ok = web['queries'] >= 1 and web['items'] >= 2 and any('출처' in h for h in web['headings'])
        page.screenshot(path=os.path.join(OUT, 'live-06-websearch.png'), full_page=True)
        page.click('#resultTabs .rtab[data-tab="ppt"]')
        page.wait_for_timeout(500)
        page.screenshot(path=os.path.join(OUT, 'live-07-websearch-ppt.png'), full_page=True)
        for key, ext in (('ppt', 'pptx'), ('word', 'docx')):
            item = page.evaluate(f'() => DOCAPI.base64("{key}")')
            if not item:
                continue
            path = os.path.join(OUT, 'live-web.' + ext)
            with open(path, 'wb') as f:
                f.write(base64.b64decode(item['b64']))
            files.append(path)

        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.on('console', lambda msg: errors.append('mobile: ' + msg.text) if msg.type == 'error' else None)
        mp.goto(URL, wait_until='networkidle')
        mp.fill('#prompt', '부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘')
        mp.wait_for_timeout(200)
        mp.click('#go')
        mp.wait_for_timeout(2500)
        print('모바일 생성:', mp.evaluate('() => ({ppt:!!DOCAPI.state.out.ppt, excel:!!DOCAPI.state.out.excel})'))
        print('390 scroll:', mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
        mp.screenshot(path=os.path.join(OUT, 'live-05-mobile.png'))
        b.close()

    print('404:', missing[:5])
    print('콘솔 오류:', len(errors))
    for e in errors[:8]:
        print('  ', e)
    print('라이브 웹검색 충족:', live_ok)
    if files:
        qa = subprocess.run([sys.executable, os.path.join(ROOT, 'tests', 'qa_ooxml.py')] + files,
                            capture_output=True, text=True)
        print(qa.stdout.strip().splitlines()[-1])
    return 0 if not errors and not missing and live_ok else 1


if __name__ == '__main__':
    sys.exit(main())
