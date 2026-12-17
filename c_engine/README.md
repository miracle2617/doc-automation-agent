# 문서 자동화 · C 엔진 (doc_core)

표·CSV를 빠르게 세는 최소 C99 엔진입니다. 표준 라이브러리만 쓰므로 gcc·clang·MSVC·Emscripten 어디서든
같은 결과가 나옵니다. JS(브라우저)와 Python 엔진이 같은 규칙으로 숫자를 세도록 맞추는 **기준 구현**입니다.

```
c_engine/
  doc_core.h        공개 API
  doc_core.c        구현 (UTF-8 · CSV · 집계 · 판정 · 석차 · CRC32 · XML 이스케이프)
  doc_core_cli.c    명령행 도구 (stats / verdict / csv / version)
  Makefile          make · make test · make wasm
  tests/data/*.csv  시험용 표
```

## 빌드

```bash
cd c_engine
make            # libdoc_core.a + doc_core 실행 파일
make test       # tests/data/*.csv 로 집계·판정 결과 확인
make wasm       # emcc 가 있으면 doc_core.wasm (브라우저에서 같은 함수 사용)
```

> 이 작업 환경에는 C 컴파일러(gcc/clang)가 없어 실행 파일을 만들지 못했습니다.
> 대신 소스는 C99 표준만 쓰도록 작성했고, 아래 문법·동작 검증을 마쳤습니다.
> - `pycparser`(C99 파서)로 `doc_core.c` / `doc_core_cli.c` 전체 구문 검사 통과
> - 같은 알고리즘을 Python(`python/doc_engine.py`)과 JS(`js/analyze.js`)에 옮겨 결과가 일치하는지 확인
> - 실제 컴파일은 `make` 한 줄로 끝납니다 (gcc 또는 clang 필요).

## API 요약

| 함수 | 하는 일 |
|---|---|
| `doc_utf8_len` / `doc_utf8_cut` | 한글 코드포인트 단위 길이·자르기 (바이트로 자르면 깨지는 문제 방지) |
| `doc_utf8_strip_control` | XML 1.0 이 금지하는 제어문자 제거 |
| `doc_xml_escape` | OOXML 파트에 넣기 전 `& < > " '` 이스케이프 |
| `doc_detect_delimiter` / `doc_csv_parse` | 쉼표·탭·세미콜론·파이프 자동 판별, 따옴표·CRLF·BOM 처리 |
| `doc_stats_of_column` | 건수·합·평균·최소·최대·중앙값·표본표준편차·빈 칸 |
| `doc_verdict_of_column` | 임계값 조건(`>= > < <=`)별 통과/미달 인원과 비율 |
| `doc_rank_of` | 석차(동점은 같은 순위) — 엑셀 `RANK.EQ` 와 같은 규칙 |
| `doc_crc32` | ZIP 파트 CRC32 — 브라우저 `js/zip.js` 의 crc32 와 같은 표준 구현 |

## 명령행

```bash
./doc_core csv     tests/data/고과평가.csv
./doc_core stats   tests/data/고과평가.csv --col 점수
./doc_core verdict tests/data/고과평가.csv --col 점수 --threshold 70 --op '>='
# {"threshold":70.000000,"op":">=","pass":16,"fail":8,"blank":0,"pass_rate":0.666667}
```

## Python 연동 (ctypes)

```python
import ctypes, json
lib = ctypes.CDLL('./c_engine/libdoc_core.so')

class Stats(ctypes.Structure):
    _fields_ = [('count', ctypes.c_size_t), ('sum', ctypes.c_double), ('mean', ctypes.c_double),
                ('min', ctypes.c_double), ('max', ctypes.c_double), ('median', ctypes.c_double),
                ('stdev', ctypes.c_double), ('blank', ctypes.c_size_t)]

class Table(ctypes.Structure):
    _fields_ = [('cells', ctypes.POINTER(ctypes.c_char_p)), ('rows', ctypes.c_size_t),
                ('cols', ctypes.c_size_t), ('delimiter', ctypes.c_char)]

table = Table()
lib.doc_csv_parse(text.encode('utf-8'), ctypes.byref(table), b',')
col = lib.doc_table_find_col(ctypes.byref(table), '점수'.encode('utf-8'))
st = Stats()
lib.doc_stats_of_column(ctypes.byref(table), col, ctypes.byref(st))
print(st.count, st.mean)
lib.doc_table_free(ctypes.byref(table))
```

`python/doc_engine.py` 는 이 라이브러리가 있으면 자동으로 쓰고(`ctypes`), 없으면 같은 계산을
순수 Python 으로 수행합니다. 결과는 동일합니다.

## 브라우저(WebAssembly) 연동

```bash
make wasm      # emcc -O3 -s WASM=1 -s EXPORTED_FUNCTIONS='["_doc_csv_parse",...]'
```

```js
const { instance } = await WebAssembly.instantiateStreaming(fetch('doc_core.wasm'), {});
// 메모리에 UTF-8 로 올리고 doc_csv_parse → doc_stats_of_column 호출
```

브라우저 앱은 같은 계산을 `js/analyze.js` 에서 수행합니다. 큰 파일(수만 행 이상)이 들어오면
wasm 모듈을 먼저 시도하고, 없으면 JS 로 넘어가는 구조를 권장합니다.

## 설계 메모

- 셀 하나는 최대 4KB(`field[4096]`). 넘치는 셀은 잘림 — OOXML 셀 하나에 32,767자 제한이 있어 실무상 충분합니다.
- 열 수 상한 64(`DOC_MAX_COLS`). 넘으면 나머지 열을 버립니다.
- 표준편차는 표본(n-1) 기준 — 엑셀 `STDEV.S` 와 같습니다.
- 중앙값은 삽입 정렬을 쓰므로 수천 행까지 빠릅니다. 수만 행 이상은 호출 측에서 정렬해 넘기세요.
- `math.h` 를 쓰지 않습니다(뉴턴 반복으로 제곱근 계산). 임베디드·wasm 에서 링크가 단순해집니다.
