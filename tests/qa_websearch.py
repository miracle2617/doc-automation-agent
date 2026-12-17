#!/usr/bin/env python3
"""문서 자동화 — 웹검색 연동 점검.

실제 흐름을 그대로 돌린다.
  python3 python/app.py serve  (로컬 검색 서버, /api/search)
  1) 브라우저에서 "웹에서 자료 찾기" 가 기본 켜짐인지
  2) 조사 요청이면 검색어가 만들어지고 공개 API 에서 실제 자료를 받는지
  3) PPT·워드 안에 찾은 내용과 출처가 들어가는지, 엑셀에 "웹 자료" 시트가 붙는지
  4) 생성 파일 XSD 위반 0 · 교차 열기 0 · 상투어 0
  5) /api/search 가 뉴스·위키백과를 실제로 돌려주는지

사용: python3 tests/qa_websearch.py
"""
import base64
import json
import os
import socket
import subprocess
import sys
import time
import urllib.parse
import urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'web')
PORT = int(os.environ.get('PORT', 8177))
BASE = f'http://127.0.0.1:{PORT}/'
PROMPT = '2026년 반도체 시장 동향과 주요 기업 비교 보고서 PPT와 워드로 만들어줘'
PROMPT_XLSX = '2026년 반도체 시장 동향 조사해서 엑셀로 정리해줘'
COMPARE_PROMPT = '2026년 반도체 시장 동향과 삼성전자 vs SK하이닉스 비교 보고서 PPT와 워드로 만들어줘'

FAILS = []


def check(name, ok, detail=''):
    print(('  OK   ' if ok else '  FAIL ') + name + (('  — ' + str(detail)) if detail else ''))
    if not ok:
        FAILS.append(name)


def wait_port(port, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        try:
            with socket.create_connection(('127.0.0.1', port), 0.4):
                return True
        except OSError:
            time.sleep(0.2)
    return False


def api_search(q):
    url = BASE + 'api/search?q=' + urllib.parse.quote(q) + '&lang=ko'
    with urllib.request.urlopen(url, timeout=40) as res:
        return json.loads(res.read().decode('utf-8'))


def main():
    os.makedirs(OUT, exist_ok=True)
    server = subprocess.Popen([sys.executable, os.path.join(ROOT, 'python', 'app.py'), 'serve', '--port', str(PORT)],
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        if not wait_port(PORT):
            print('로컬 서버가 뜨지 않았습니다.')
            return 2

        # ---------------------------------------------------------- /api/search
        print('\n[1] 로컬 검색 API')
        data = api_search('반도체 시장')
        if not any('뉴스' in (i.get('provider') or '') for i in data.get('items') or []):
            time.sleep(2)
            data = api_search('반도체 시장')
        check('/api/search 응답', data.get('ok') is True)
        check('뉴스·백과 결과 3건 이상', len(data.get('items') or []) >= 3, len(data.get('items') or []))
        check('실제 뉴스 결과 포함', any('뉴스' in (i.get('provider') or '') for i in data.get('items') or []))

        # ------------------------------------------------------------- 브라우저
        print('\n[2] 화면 흐름 · 웹검색 포함 문서 생성')
        from playwright.sync_api import sync_playwright
        errors = []
        with sync_playwright() as p:
            b = p.chromium.launch()
            ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
            page = ctx.new_page()
            page.on('pageerror', lambda e: errors.append('pageerror: ' + str(e)))
            page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)
            page.goto(BASE, wait_until='networkidle')
            page.wait_for_timeout(500)

            check('웹검색 토글 기본 켜짐', page.eval_on_selector('#webSearch', 'el => el.checked'))
            page.screenshot(path=os.path.join(OUT, 'ws-01-studio.png'), full_page=True)

            page.fill('#prompt', PROMPT)
            page.wait_for_timeout(400)
            hint = page.text_content('#webHint') or ''
            check('검색어 미리보기 표시', '검색 예정' in hint, hint[:60])

            page.click('#go')
            page.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.word && DOCAPI.state.out.ppt)',
                                   timeout=60000)
            page.wait_for_timeout(600)
            web = page.evaluate('() => { const w = DOCAPI.web() || {}; return {queries: (w.queries||[]).length, '
                                'items: (w.items||[]).length, figures: (w.figures||[]).length, '
                                'stats: (w.stats||[]).length, providers: (w.providers||[]).map(p => p.label + ":" + p.count), '
                                'took: w.tookMs}; }')
            print('    검색:', web)
            check('검색어 1개 이상', web['queries'] >= 1)
            check('웹 자료 3건 이상', web['items'] >= 3, web['items'])
            check('출처 있는 수치 1건 이상', (web['figures'] or 0) + (web['stats'] or 0) >= 1,
                  f"figures={web['figures']} stats={web['stats']}")
            check('2개 이상 경로가 자료를 돌려줌',
                  len([x for x in web['providers'] if not x.endswith(':0')]) >= 2, web['providers'])
            check('진행 상태 표시', '웹 자료' in (page.text_content('#webProgress') or ''))

            page.screenshot(path=os.path.join(OUT, 'ws-02-generated.png'), full_page=True)
            for tab in ('ppt', 'word'):
                page.click(f'#resultTabs .rtab[data-tab="{tab}"]')
                page.wait_for_timeout(400)
                page.screenshot(path=os.path.join(OUT, f'ws-03-{tab}.png'), full_page=True)

            check('미리보기에 출처 카드', page.evaluate('() => !!document.querySelector(".web-src a")'))
            files = {}
            for key, ext in (('ppt', 'pptx'), ('word', 'docx')):
                data64 = page.evaluate(f'() => DOCAPI.base64("{key}")')
                if not data64:
                    check(f'{ext} 생성', False)
                    continue
                path = os.path.join(OUT, 'websearch.' + ext)
                with open(path, 'wb') as f:
                    f.write(base64.b64decode(data64['b64']))
                files[key] = path
                check(f'{ext} 생성', os.path.getsize(path) > 10000, f'{os.path.getsize(path)/1024:.1f} KB')

            # 엑셀 — 웹 자료 시트
            page.fill('#prompt', PROMPT_XLSX)
            page.wait_for_timeout(400)
            page.click('#go')
            page.wait_for_function('() => !DOCAPI.state.busy && !!DOCAPI.state.out.excel', timeout=60000)
            page.wait_for_timeout(400)
            names = page.evaluate('() => DOCAPI.state.out.excel.model.sheets.map(s => s.name)')
            check('엑셀에 "웹 자료" 시트', '웹 자료' in names, names)
            data64 = page.evaluate('() => DOCAPI.base64("excel")')
            if data64:
                path = os.path.join(OUT, 'websearch.xlsx')
                with open(path, 'wb') as f:
                    f.write(base64.b64decode(data64['b64']))
                files['excel'] = path
            page.click('#resultTabs .rtab[data-tab="excel"]')
            page.wait_for_timeout(400)
            page.screenshot(path=os.path.join(OUT, 'ws-04-excel.png'), full_page=True)

            # (2b) 두 대상 비교 — 대상별로 찾아 같은 지표로 짝짓기
            print('\n[2b] 두 대상 비교 보고서')
            page.fill('#prompt', COMPARE_PROMPT)
            page.wait_for_timeout(300)
            page.click('#go')
            page.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.word && DOCAPI.state.out.ppt)',
                                   timeout=90000)
            page.wait_for_timeout(500)
            cmp_info = page.evaluate('''() => { const w = DOCAPI.web() || {};
              return { targets: (w.targets||[]).map(t => t.name + ':' + (t.figures||[]).length),
                       rows: w.compare ? w.compare.rows.length : 0,
                       metrics: w.compare ? w.compare.rows.map(r => r.metric + '=' + r.values.join('|')) : [],
                       sections: (w.sections||[]).length,
                       req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary,
                       missing: DOCAPI.state.reqs ? DOCAPI.state.reqs.items.filter(i => i.status === 'missing').map(i => i.label) : [] }; }''')
            print('    비교:', cmp_info)
            check('두 대상 분리', len(cmp_info['targets']) >= 2, cmp_info['targets'])
            check('대상별 자료 수집', all(int(t.split(':')[1]) >= 2 for t in cmp_info['targets']), cmp_info['targets'])
            check('같은 지표 비교표 1행 이상', cmp_info['rows'] >= 1, cmp_info['metrics'])
            check('소제목별 본문 발췌 3건 이상', cmp_info['sections'] >= 3, cmp_info['sections'])
            check('요청 누락 0건', not cmp_info['missing'], cmp_info['missing'])
            headings = page.evaluate('() => DOCAPI.state.out.word.model.sections.map(s => s.heading)')
            check('워드에 비교 장', any('비교' in h for h in headings), headings)
            page.click('#resultTabs .rtab[data-tab="word"]')
            page.wait_for_timeout(500)
            page.screenshot(path=os.path.join(OUT, 'ws-07-compare.png'), full_page=True)
            page.click('#resultTabs .rtab[data-tab="ppt"]')
            page.wait_for_timeout(300)
            page.screenshot(path=os.path.join(OUT, 'ws-08-compare-ppt.png'), full_page=True)
            pdata = page.evaluate('() => DOCAPI.base64("ppt")')
            if pdata:
                path = os.path.join(OUT, 'compare.pptx')
                with open(path, 'wb') as f:
                    f.write(base64.b64decode(pdata['b64']))
                files['compare'] = path
                check('비교 PPT 생성', os.path.getsize(path) > 20000, f'{os.path.getsize(path)/1024:.1f} KB')

            # (3) 검색 결과 0건 — 수치를 지어내지 않고 안내만
            empty_ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
            ep = empty_ctx.new_page()
            empty_errors = []
            ep.on('pageerror', lambda e: empty_errors.append(str(e)))
            ep.on('console', lambda msg: empty_errors.append(msg.text) if msg.type == 'error' else None)

            def blank(route):
                body = json.dumps({'query': {'search': []}, 'search': [], 'results': [], 'hits': [],
                                   'message': {'items': []}, 'AbstractText': '', 'RelatedTopics': []})
                route.fulfill(status=200, content_type='application/json', body=body)

            ep.route('**/api/search*', blank)
            ep.route('https://ko.wikipedia.org/**', blank)
            ep.route('https://en.wikipedia.org/**', blank)
            ep.route('https://www.wikidata.org/**', blank)
            ep.route('https://api.openalex.org/**', blank)
            ep.route('https://api.crossref.org/**', blank)
            ep.route('https://hn.algolia.com/**', blank)
            ep.route('https://api.worldbank.org/**', blank)
            ep.route('https://api.duckduckgo.com/**', lambda r: r.fulfill(status=200, content_type='text/plain', body=''))
            ep.goto(BASE, wait_until='networkidle')
            ep.fill('#prompt', PROMPT)
            ep.wait_for_timeout(300)
            ep.click('#go')
            ep.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.word)', timeout=60000)
            ep.wait_for_timeout(400)
            zero = ep.evaluate('() => { const w = DOCAPI.web() || {}; return {items: (w.items||[]).length, '
                               'figures: (w.figures||[]).length, stats: (w.stats||[]).length}; }')
            check('결과 0건일 때 자료 없음', zero['items'] == 0 and zero['figures'] == 0, zero)
            note = ep.evaluate('() => DOCAPI.state.out.word.model.sections.map(s => s.heading).join("|")')
            check('실패를 숨기지 않고 안내', '웹 검색 결과' in note, note[-80:])
            check('결과 0건 콘솔 오류 0', not empty_errors, empty_errors[:2])
            ep.screenshot(path=os.path.join(OUT, 'ws-06-empty-result.png'), full_page=True)

            # (4) 토글을 끄면 검색하지 않는다
            ep.evaluate('() => DOCAPI.setWeb(false)')
            ep.fill('#prompt', PROMPT)
            ep.wait_for_timeout(200)
            check('토글 끔 — 안내 문구', '꺼' in (ep.text_content('#webHint') or ''))
            ep.click('#go')
            ep.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.word)', timeout=60000)
            ep.wait_for_timeout(300)
            check('토글 끔 — 웹 자료 없음', ep.evaluate('() => DOCAPI.web() === null'))
            empty_ctx.close()

            # 모바일 — 가로 스크롤 0
            m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
            mp = m.new_page()
            mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
            mp.on('console', lambda msg: errors.append('mobile: ' + msg.text) if msg.type == 'error' else None)
            mp.goto(BASE, wait_until='networkidle')
            mp.fill('#prompt', PROMPT)
            mp.wait_for_timeout(300)
            check('모바일 390 가로 스크롤 없음',
                  mp.evaluate('() => document.documentElement.scrollWidth <= window.innerWidth + 1'),
                  mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
            mp.click('#go')
            try:
                mp.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.ppt || DOCAPI.state.out.word)',
                                     timeout=60000)
            except Exception as exc:
                errors.append('mobile wait: ' + str(exc)[:120])
            mp.wait_for_timeout(300)
            mp.screenshot(path=os.path.join(OUT, 'ws-05-mobile.png'), full_page=True)
            b.close()

        check('콘솔 오류 0', not errors, errors[:3])

        # ------------------------------------------------------------ 파일 검증
        print('\n[3] 생성 파일 검증')
        if files:
            paths = list(files.values())
            r = subprocess.run([sys.executable, os.path.join(ROOT, 'tests', 'qa_ooxml.py')] + paths,
                               capture_output=True, text=True)
            print('    ' + (r.stdout.strip().splitlines()[-1] if r.stdout.strip() else ''))
            check('XSD·ZIP 위반 0', r.returncode == 0, r.stdout.strip().splitlines()[-1:] )

            env = dict(os.environ, QA_DIR=OUT)
            r2 = subprocess.run([sys.executable, os.path.join(ROOT, 'tests', 'qa_open.py')], capture_output=True,
                                text=True, env=env)
            tail = [l for l in r2.stdout.strip().splitlines() if l.strip()][-3:]
            print('    ' + ' / '.join(tail))
            check('교차 열기·상투어 검사', r2.returncode == 0, tail)

            import zipfile
            with zipfile.ZipFile(files['word']) as z:
                xml = ''.join(z.read(n).decode('utf-8', 'replace') for n in z.namelist() if n.endswith('.xml'))
            check('워드에 출처 장', '출처' in xml and 'wikipedia.org' in xml)
            with zipfile.ZipFile(files.get('ppt', files['word'])) as z:
                pxml = ''.join(z.read(n).decode('utf-8', 'replace') for n in z.namelist() if n.endswith('.xml'))
            check('PPT에 찾은 자료 반영', '웹에서 확인한 자료' in pxml or '자료에서 확인한 수치' in pxml)
            check('PPT 출처 주소 표기', 'wikipedia' in pxml or 'doi.org' in pxml or 'news.google' in pxml)
            if 'excel' in files:
                import openpyxl
                wb = openpyxl.load_workbook(files['excel'])
                if '웹 자료' in wb.sheetnames:
                    ws = wb['웹 자료']
                    cells = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
                    check('엑셀 웹 자료 시트에 내용', len(cells) > 8, len(cells))
                else:
                    check('엑셀 웹 자료 시트', False)
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except Exception:
            server.kill()

    print('\n실패:', len(FAILS))
    for f in FAILS:
        print('  -', f)
    return 0 if not FAILS else 1


if __name__ == '__main__':
    sys.exit(main())
