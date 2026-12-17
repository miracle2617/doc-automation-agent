#!/usr/bin/env python3
"""문서 자동화 — 로컬 실행기

  python3 python/app.py make --prompt "..." --file 자료.csv --out out/
  python3 python/app.py serve --port 8080      # GitHub Pages 와 같은 정적 앱을 로컬에서 연다
  python3 python/app.py packs                  # 디자인 60팩 목록

serve 는 저장소 루트를 그대로 서빙하므로 브라우저에서는 http://127.0.0.1:8080/ 이 앱이다.
"""
import argparse
import functools
import http.server
import json
import os
import socketserver
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)


class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                      '.js': 'text/javascript', '.webp': 'image/webp', '.woff2': 'font/woff2'}

    def end_headers(self):
        self.send_header('Cache-Control', 'no-store')
        super().end_headers()

    def log_message(self, fmt, *args):
        sys.stderr.write('  %s\n' % (fmt % args))


def serve(port: int, host: str = '127.0.0.1') -> None:
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer((host, port), functools.partial(Handler, directory=ROOT))
    print(f'문서 자동화 앱 → http://{host}:{port}/  (Ctrl+C 로 종료)')
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print('\n종료합니다.')
    finally:
        httpd.server_close()


def main() -> int:
    ap = argparse.ArgumentParser(description='문서 자동화 로컬 실행기')
    sub = ap.add_subparsers(dest='cmd')

    mk = sub.add_parser('make', help='프롬프트(+자료)로 PPT·워드·엑셀 생성')
    mk.add_argument('--prompt', required=True, help='만들 요청 (한두 문장)')
    mk.add_argument('--file', action='append', default=[], help='자료 파일 (.csv .xlsx .docx .pdf .txt)')
    mk.add_argument('--out', default='out', help='결과 폴더')
    mk.add_argument('--pack', default=None, help='PPT 디자인 팩 id')

    sv = sub.add_parser('serve', help='로컬에서 웹앱 열기')
    sv.add_argument('--port', type=int, default=8080)
    sv.add_argument('--host', default='127.0.0.1')

    sub.add_parser('packs', help='디자인 팩 목록')

    args = ap.parse_args()
    if args.cmd == 'make':
        import doc_engine
        res = doc_engine.make(args.prompt, args.file, args.out, args.pack)
        plan = res['plan']
        print(f"\n요청: {plan['raw']}")
        print(f"제목: {plan['title']} · 종류: {plan['kind']} · 대상: {', '.join(k for k, v in plan['targets'].items() if v)}")
        if plan['judge']:
            j = plan['judge']
            print(f"판정 기준: {j['n']}점 {j['op']} {j['yes']} / 그 외 {j['no']}")
        for kind, path in res['files'].items():
            print(f'  {kind.upper():4s} {path}  ({os.path.getsize(path) / 1024:.1f} KB)')
        if not res['files']:
            print('  만들 문서가 없습니다. --prompt 에 ppt/워드/엑셀 중 하나를 넣어 주세요.')
        return 0
    if args.cmd == 'serve':
        serve(args.port, args.host)
        return 0
    if args.cmd == 'packs':
        import doc_engine
        loaded = doc_engine.load_packs()
        packs = loaded[1] if len(loaded) == 3 else []
        for p in packs:
            print(f"{p.get('id'):44s} {p.get('group',''):10s} {p.get('name','')}")
        print(f'\n{len(packs)}개')
        return 0
    ap.print_help()
    return 1


if __name__ == '__main__':
    sys.exit(main())
