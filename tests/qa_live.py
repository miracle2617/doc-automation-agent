#!/usr/bin/env python3
"""문서 자동화 — 실제 GitHub Pages 라이브 점검.

  https://miracle2617.github.io/doc-automation-agent/ 에서
  · 콘솔 오류 0 · 404 없음 · 1440/390 가로 스크롤 0
  · 요청 완수 점검(누락 0) · 어려운 함수 시트 · 두 대상 비교표
  · 실제 생성 파일을 꺼내 XSD 검증 + 미리보기 장수 대조
"""
import base64
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'live')
FIX = os.path.join(ROOT, 'tests', 'fixtures')
URL = os.environ.get('LIVE_URL', 'https://miracle2617.github.io/doc-automation-agent/')

FAILS = []


def check(name, ok, detail=''):
    print(('  OK   ' if ok else '  FAIL ') + name + (('  — ' + str(detail)) if detail else ''))
    if not ok:
        FAILS.append(name)


def main():
    os.makedirs(OUT, exist_ok=True)
    from playwright.sync_api import sync_playwright
    errors, missing, files = [], [], []
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context(viewport={'width': 1440, 'height': 1000})
        page = ctx.new_page()
        page.on('pageerror', lambda e: errors.append(str(e)))
        page.on('console', lambda m: errors.append(m.text) if m.type == 'error' else None)
        page.on('response', lambda r: missing.append((r.status, r.url)) if r.status >= 400 else None)
        page.goto(URL, wait_until='networkidle')
        page.wait_for_timeout(700)
        print('title:', page.title())
        check('페이지 로드', '문서 자동화' in page.title())
        page.screenshot(path=os.path.join(OUT, 'live-01.png'))

        # ---------------------------------------------- 1) 판정 + 점검 + 3형식
        page.set_input_files('#file', os.path.join(FIX, '고과평가_2026.csv'))
        page.wait_for_timeout(1500)
        page.evaluate('''() => { DOCAPI.setPrompt('업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 엑셀 파일 만들어줘 PPT와 워드로도 만들어줘'); DOCAPI.setTargets({ppt:true,word:true,excel:true}); }''')
        page.evaluate('() => DOCAPI.generate()')
        page.wait_for_function('() => !DOCAPI.state.busy', timeout=120000)
        page.wait_for_timeout(500)
        out = page.evaluate('() => ({ppt:!!DOCAPI.state.out.ppt, word:!!DOCAPI.state.out.word, excel:!!DOCAPI.state.out.excel})')
        print('생성:', out)
        check('3형식 생성', all(out.values()), out)
        req = page.evaluate('() => DOCAPI.state.reqs && {summary: DOCAPI.state.reqs.summary, missing: DOCAPI.state.reqs.missing}')
        print('점검:', req)
        check('요청 완수 점검 표시', bool(req) and '누락' in req['summary'], req)
        check('요청 누락 0', bool(req) and req.get('missing') == 0, req)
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

        for key, ext in (('excel', 'xlsx'), ('word', 'docx'), ('ppt', 'pptx')):
            data = page.evaluate(f'() => DOCAPI.base64("{key}")')
            if not data:
                continue
            path = os.path.join(OUT, 'live.' + ext)
            with open(path, 'wb') as f:
                f.write(base64.b64decode(data['b64']))
            files.append(path)
        if os.path.exists(os.path.join(OUT, 'live.pptx')):
            from pptx import Presentation
            real = len(Presentation(os.path.join(OUT, 'live.pptx')).slides)
            prev = page.evaluate('() => ATC.preview.deck(DOCAPI.state.out.ppt.model, DOCAPI.state.out.ppt.pack).count')
            check('미리보기 장수 = 파일 장수', real == prev, f'{prev} vs {real}')

        print('1440 scroll:', page.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]'))
        check('1440 가로 스크롤 없음', page.evaluate('() => document.documentElement.scrollWidth <= window.innerWidth + 1'))

        # ---------------------------------------------- 2) 어려운 함수 (라이브)
        page.click('#reset')
        page.set_input_files('#file', os.path.join(FIX, '인사_근태_2026.csv'))
        page.wait_for_timeout(1400)
        page.evaluate('''() => { DOCAPI.setPrompt('인사 근태 자료로 부서별 다중 조건 집계(SUMIFS·COUNTIFS·AVERAGEIFS·MAXIFS·MINIFS), 사번 조회(VLOOKUP·INDEX/MATCH·XLOOKUP), 근속일수와 영업일(DATEDIF·NETWORKDAYS), 연봉 표준편차와 백분위(STDEV.S·PERCENTILE.INC), 사번 분리(LEFT·MID·TEXTJOIN), 등급 판정(IFS·SWITCH)까지 들어간 엑셀 만들어줘'); DOCAPI.setTargets({ppt:false,word:false,excel:true}); }''')
        page.evaluate('() => DOCAPI.generate()')
        page.wait_for_function('() => !DOCAPI.state.busy', timeout=120000)
        page.wait_for_timeout(400)
        fn = page.evaluate('() => ({sheets: DOCAPI.state.out.excel.model.sheets.map(s=>s.name), fns: DOCAPI.functions(), req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary})')
        print('고급 함수:', fn)
        want = {'SUMIFS', 'COUNTIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS', 'VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH',
                'XLOOKUP', 'DATEDIF', 'EDATE', 'EOMONTH', 'NETWORKDAYS', 'STDEV.S', 'PERCENTILE.INC', 'MEDIAN',
                'RANK.EQ', 'LEFT', 'MID', 'TEXTJOIN', 'IFS', 'SWITCH'}
        check('어려운 함수 22종 이상', want.issubset(set(fn['fns'])), sorted(want - set(fn['fns'])))
        check('함수 전용 시트', len([s for s in fn['sheets'] if '집계' in s or '조회' in s or '일정' in s or '통계' in s or '텍스트' in s or '논리' in s]) >= 6, fn['sheets'])
        check('고급 함수 요청 누락 0', '누락 0' in (fn['req'] or ''), fn['req'])
        data = page.evaluate('() => DOCAPI.base64("excel")')
        if data:
            path = os.path.join(OUT, 'live-funcs.xlsx')
            with open(path, 'wb') as f:
                f.write(base64.b64decode(data['b64']))
            files.append(path)
        page.screenshot(path=os.path.join(OUT, 'live-08-funcs.png'), full_page=True)

        # ---------------------------------------------- 3) 라이브 웹검색 + 비교
        page.click('#reset')
        page.evaluate('() => { DOCAPI.setWeb(true); DOCAPI.setPrompt("2026년 반도체 시장 동향과 삼성전자 vs SK하이닉스 비교 보고서 PPT와 워드로 만들어줘"); DOCAPI.setTargets({ppt:true,word:true,excel:true}); }')
        page.wait_for_timeout(400)
        page.click('#go')
        try:
            page.wait_for_function('() => !DOCAPI.state.busy && !!(DOCAPI.state.out.word && DOCAPI.state.out.ppt)',
                                   timeout=120000)
        except Exception as exc:
            errors.append('websearch wait: ' + str(exc)[:120])
        page.wait_for_timeout(600)
        web = page.evaluate('() => { const w = DOCAPI.web() || {}; return {queries: (w.queries||[]).length, '
                            'items: (w.items||[]).length, figures: (w.figures||[]).length, '
                            'sections: (w.sections||[]).length, '
                            'compare: w.compare ? w.compare.rows.map(r => r.metric + "=" + r.values.join("|")) : [], '
                            'providers: (w.providers||[]).map(p => p.label + ":" + p.count), '
                            'req: DOCAPI.state.reqs && DOCAPI.state.reqs.summary, '
                            'headings: DOCAPI.state.out.word ? DOCAPI.state.out.word.model.sections.map(s => s.heading) : []}; }')
        print('라이브 웹검색:', web)
        check('검색어·자료 수집', web['queries'] >= 1 and web['items'] >= 2, web)
        check('소제목 발췌 3건 이상', web['sections'] >= 3, web['sections'])
        check('두 대상 비교표', len(web['compare']) >= 1, web['compare'])
        check('출처 장', any('출처' in h for h in web['headings']), web['headings'][-3:])
        check('웹 요청 누락 0', '누락 0' in (web['req'] or ''), web['req'])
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

        # ---------------------------------------------- 4) 모바일
        m = b.new_context(viewport={'width': 390, 'height': 844}, device_scale_factor=2)
        mp = m.new_page()
        mp.on('pageerror', lambda e: errors.append('mobile: ' + str(e)))
        mp.on('console', lambda msg: errors.append('mobile: ' + msg.text) if msg.type == 'error' else None)
        mp.goto(URL, wait_until='networkidle')
        mp.fill('#prompt', '부서별 매출 피벗 테이블과 차트, 대시보드 만들어줘')
        mp.wait_for_timeout(200)
        mp.click('#go')
        try:
            mp.wait_for_function('() => !DOCAPI.state.busy && !!DOCAPI.state.out.excel', timeout=120000)
        except Exception as exc:
            errors.append('mobile wait: ' + str(exc)[:120])
        mp.wait_for_timeout(400)
        print('모바일 생성:', mp.evaluate('() => ({ppt:!!DOCAPI.state.out.ppt, word:!!DOCAPI.state.out.word, excel:!!DOCAPI.state.out.excel})'))
        scroll = mp.evaluate('() => [document.documentElement.scrollWidth, window.innerWidth]')
        print('390 scroll:', scroll)
        check('390 가로 스크롤 없음', scroll[0] <= scroll[1] + 1, scroll)
        mp.screenshot(path=os.path.join(OUT, 'live-05-mobile.png'), full_page=True)
        b.close()

    print('404:', missing[:5])
    check('404 없음', not missing, missing[:3])
    print('콘솔 오류:', len(errors))
    for e in errors[:8]:
        print('  ', e)
    check('콘솔 오류 0', not errors, errors[:2])
    if files:
        qa = subprocess.run([sys.executable, os.path.join(ROOT, 'tests', 'qa_ooxml.py')] + files,
                            capture_output=True, text=True)
        last = qa.stdout.strip().splitlines()[-1] if qa.stdout.strip() else ''
        print('XSD:', last)
        check('라이브 파일 XSD 위반 0', qa.returncode == 0, last)

    print('\n실패:', len(FAILS))
    for f in FAILS:
        print('  -', f)
    return 0 if not FAILS else 1


if __name__ == '__main__':
    sys.exit(main())
