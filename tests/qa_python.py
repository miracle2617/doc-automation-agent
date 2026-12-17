#!/usr/bin/env python3
"""문서 자동화 — Python 엔진 점검 (생성 → XSD · 교차 열기 · 문체).

  python3 tests/qa_python.py
"""
import glob
import json
import os
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'tests', 'out', 'py')
FIX = os.path.join(ROOT, 'tests', 'fixtures')

CASES = [
    ('고과 70점 판정 — 엑셀+PPT+워드', '업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 엑셀 파일 만들어줘 PPT와 워드로도',
     '고과평가_2026.csv'),
    ('PDF → PPT·워드', '올린 보고서 내용으로 PPT와 워드 만들어줘', '경제_전망_보고서.pdf'),
    ('성적 xlsx → 요약', '성적 자료로 요약 엑셀과 워드 만들어줘', '3학년_성적.xlsx'),
    ('자료 없이 기안서', '사무용 비품 구매 기안서 만들어줘', None),
    ('자료 없이 회의록', '12월 주간 운영 회의록 만들어줘', None),
]


def run_case(name, prompt, fixture):
    cmd = [sys.executable, os.path.join(ROOT, 'python', 'app.py'), 'make', '--prompt', prompt, '--out', OUT]
    if fixture:
        cmd += ['--file', os.path.join(FIX, fixture)]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        print(f'[{name}] 실패\n{r.stdout}\n{r.stderr}')
        return []
    files = [l.split()[1] for l in r.stdout.splitlines() if l.strip().startswith(('XLSX', 'DOCX', 'PPTX'))]
    return files


def main():
    os.makedirs(OUT, exist_ok=True)
    produced = []
    for name, prompt, fixture in CASES:
        files = run_case(name, prompt, fixture)
        print(f'{name:26s} → {len(files)}개')
        produced += files
    if not produced:
        print('생성된 파일이 없습니다.')
        return 1

    qa = subprocess.run([sys.executable, os.path.join(ROOT, 'tests', 'qa_ooxml.py')] + produced,
                        capture_output=True, text=True)
    print(qa.stdout[-1200:])
    ok_xsd = qa.returncode == 0

    openqa = subprocess.run([sys.executable, os.path.join(ROOT, 'tests', 'qa_open.py')],
                            capture_output=True, text=True,
                            env={**os.environ, 'QA_DIR': OUT})
    print(openqa.stdout[-800:])
    return 0 if ok_xsd else 1


if __name__ == '__main__':
    sys.exit(main())
