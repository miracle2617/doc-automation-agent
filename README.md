# 문서 자동화 · PPT · 워드 · 엑셀

한 줄 요청과 자료 파일로 **편집 가능한** PowerPoint · Word · Excel 문서를 만드는 웹앱입니다.
서버 없이 브라우저에서 바로 만들고 내려받습니다.

- 라이브: https://miracle2617.github.io/doc-automation-agent/
- 저장소: https://github.com/miracle2617/doc-automation-agent

![문서 자동화](docs/screenshots/01-studio.png)

## 3단계 사용법

1. **무엇을 만들까요** — 하고 싶은 일을 한두 문장으로 적습니다.
   예) `업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 엑셀 파일 만들어줘`
   조사가 필요한 요청(`2026년 반도체 시장 동향과 주요 기업 비교 보고서 PPT와 워드로 만들어줘`)이면
   **웹에서 자료 찾기**(기본 켜짐)가 검색어를 만들어 공개 자료를 찾아 출처와 함께 넣습니다.
2. **자료가 있으면 올려 주세요** (선택) — 엑셀·CSV·PDF·워드·PPT·사진.
   올린 자료의 숫자만 씁니다. 없는 값은 만들지 않습니다.
3. **만들 문서를 고르세요** — PPT · 워드 · 엑셀. PPT 는 디자인 60종에서 고릅니다.

`문서 만들기`를 누르면 오른쪽에 슬라이드·페이지·시트가 그대로 미리 보이고, `내려받기`로 .pptx / .docx / .xlsx 를 받습니다.

## 만들 수 있는 것

### 엑셀 — 수식이 살아 있는 워크북
- 조건 판정: 점수 열을 그대로 두고 `=IF(C5>=70,"합격","불합격")` 열을 더합니다. 점수를 고치면 판정이 다시 계산됩니다.
- 집계: `=COUNTIF` · `=AVERAGE` · `=AVERAGEIF` · `=MAX` · `=MIN` · `=RANK.EQ` · `=COUNTA`, 합격률·비중까지.
- **네이티브 피벗 테이블**(`refreshOnLoad="1"`) — 엑셀에서 열면 원본 기준으로 스스로 새로 고칩니다.
- 대시보드: KPI 카드(`=SUM` · `=INDEX/MATCH`) + 셀 범위와 연결된 **네이티브 차트 6종**(세로막대·막대·선·영역·파이·도넛). 자료에 월/분기 열이 있으면 `추이` 시트에 선·영역 차트를 함께 넣습니다.
- 조건부 서식(합격 초록 / 불합격 빨강, 데이터 막대), 데이터 유효성(점수 0~100, 상태 드롭다운).
- 자료만 있고 조건이 없으면 `요약 · 항목별 집계 · 원본` 워크북을 만듭니다.

### 워드 — 보고서 · 기안서 · 제안서 · 회의록
- 문서 종류에 따라 표지 정보표·요약·목차·본문·표·실행 항목·결재란이 달라집니다.
- 머리글·바닥글 페이지 번호, 네이티브 표, 필요하면 **네이티브 차트**(임베디드 워크북 포함).
- 한국 기업 실무 문체: 행동 주체·기한·수치 중심. "결론적으로 · 종합하면 · 살펴보겠습니다" 같은 상투어를 쓰지 않습니다.

### PPT — 디자인 60종 · 네이티브 표와 차트
- [epoko77-ai/design-diversity](https://github.com/epoko77-ai/design-diversity) `catalog.json` 의 **PPT 60팩 전체**를 내장했습니다
  (카테고리 9종 · 검색 · 색상 스와치 · 표지 썸네일). 고른 팩의 바탕·강조색·서체·표 스타일이
  **미리보기와 .pptx 에 똑같이** 적용됩니다.
- 구성: 표지 → 목차 → 요약(KPI) → 본문(표·차트) → 마무리. 내용에 따라 장 수가 달라집니다.
- 표는 `a:tbl`, 차트는 DrawingML 차트 + 임베디드 워크북 — PowerPoint 에서 바로 고칠 수 있습니다.

### 파일 첨부
`.xlsx .xlsm .csv .tsv(EUC-KR/CP949 자동 판별) .docx .pptx .pdf(글자 레이어) .txt .md .json` + 사진(`.png .jpg .webp .gif .bmp`).
- 표 파일 + 조건 → 원본 열·행을 그대로 두고 판정 열만 더합니다.
- 문서(PDF·DOCX·PPTX) + "PPT로 정리" → 문서의 실제 소제목·문장·수치·표로 슬라이드를 만듭니다.
- 확장자가 틀려도 파일 내용으로 다시 판별하고, 스캔 이미지 PDF 는 꾸며내지 않고 안내합니다.

### 웹 검색 — 찾은 자료만 문서에 넣습니다
① 단계의 **웹에서 자료 찾기**(기본 켜짐)를 두면, 요청에 시장·동향·전망·기업·비교·조사 같은 말이 있을 때
검색어를 만들어 공개 API 에서 자료를 직접 받아 문서에 넣습니다. 생성 중에는 어떤 검색어로 몇 건을 찾았는지,
어느 경로가 몇 건을 돌려줬는지 화면에 그대로 표시합니다.

![웹에서 찾은 수치가 출처와 함께 들어간 PPT 미리보기](docs/screenshots/07-websearch.png)

| 경로 | 무엇을 주는가 | 브라우저(키 없음) | Python `serve` |
|---|---|---|---|
| 위키백과 ko/en | 백과 본문·요약·수치 문장 | O | O |
| Wikidata | 항목 설명, 한국어→영어 표기 | O | — |
| OpenAlex · Crossref | 최근 논문·리포트 제목·연도·DOI | O | O(OpenAlex) |
| Hacker News | 업계 게시물 제목·날짜 | O | — |
| World Bank WDI | GDP·성장률·물가 등 최신 지표 | O | — |
| 구글 뉴스 | 실제 기사 제목·매체·날짜 | X (CORS 차단) | O |
| DuckDuckGo | 즉시답변(있을 때만) | △ | △ |
| OpenAI `web_search_preview` | 심층 웹검색 | 고급 설정에 키를 넣었을 때 | 같음 |

- 들어가는 곳: PPT `배경 · 최근 연구·리포트 · 자료에서 확인한 수치 · 거시 지표 · 출처` 장,
  워드 같은 이름의 장 + `데이터 출처`(원문 URL), 엑셀 `웹 자료` 시트(＋ `요약` 시트).
- **찾은 것만 씁니다.** 검색이 실패하거나 결과가 없으면 수치를 지어내지 않고, 문서에
  "검색 결과를 받지 못했습니다"와 실패한 경로를 남깁니다. 상투어는 쓰지 않습니다.
- 검색어는 요청의 주제만 남겨 만듭니다("2026년 반도체 시장 동향과 주요 기업 비교" → `반도체 시장`, `반도체 시장 2026`, `반도체 시장 동향`).

```bash
python3 python/app.py serve --port 8080
# 같은 서버에서 검색 API 도 열립니다
curl 'http://127.0.0.1:8080/api/search?q=반도체+시장&lang=ko'
```

## 구조

```
index.html · css/ · js/        GitHub Pages 정적 앱 (의존성 0, CDN 0)
  js/pptx.js docx.js xlsx*.js   OOXML 생성기 (표·차트·피벗·조건부서식)
  js/chartkit.js                PPT·Word 공통 네이티브 차트 파트
  js/design-packs.js            60팩 토큰 (MIT 명세)
  js/ingest.js                  파일 읽기 (xlsx·csv·pdf·docx·pptx·사진)
  js/websearch.js               웹 검색 (위키백과·Wikidata·OpenAlex·Crossref·HN·World Bank·OpenAI)
  js/prompt.js                  한 줄 요청 해석 (대상·판정 규칙·피벗 축)
  js/analyze.js                 숫자 계산 (통계·판정·그룹 집계)
  js/compose.js                 문서 모델 (문장·목차·KPI)
  js/sheet.js                   엑셀 모델 (수식·피벗·차트·서식)
  js/preview.js · js/app.js     화면
python/                         CLI · 로컬 서버 · Python 엔진
  doc_engine.py                 같은 규칙의 Python 구현 (openpyxl·python-docx·python-pptx)
  app.py                        make / serve / packs · serve 는 /api/search (구글 뉴스·위키백과·OpenAlex) 포함
c_engine/                       C99 집계 엔진 (UTF-8·CSV·통계·판정·석차·CRC32)
tests/                          QA (XSD · 교차 열기 · 화면 · 내려받기)
```

## 실행

```bash
# 웹앱 (파일을 열어도 되고, 로컬 서버로 열어도 됩니다)
python3 python/app.py serve --port 8080

# 문서 생성 (CLI)
python3 python/app.py make \
  --prompt "업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격" \
  --file tests/fixtures/고과평가_2026.csv --out out/

# C 엔진 (gcc/clang 필요)
cd c_engine && make && make test
```

## 검증

```bash
python3 tests/export_docs.py     # 브라우저에서 8개 시나리오 → 20개 파일
python3 tests/qa_ooxml.py        # ZIP 무결성 + ISO/IEC 29500 XSD + OPC 정합성
python3 tests/qa_open.py         # openpyxl · python-docx · python-pptx 교차 열기 + 문체
python3 tests/qa_ui.py           # 화면 1440 / 390 — 콘솔 오류 0 · 가로 스크롤 0
python3 tests/qa_edge.py         # 사진·스캔PDF·확장자 바꾼 파일·3,000행·주입(XSS)
python3 tests/qa_fidelity.py     # 고른 디자인 팩의 색이 .pptx 실제 색과 같은지
python3 tests/qa_python.py       # Python 엔진 시나리오
python3 tests/qa_websearch.py    # 웹검색 연동 — 검색어·자료 반영·출처·/api/search·XSD·콘솔
python3 tests/qa_live.py         # 라이브(GitHub Pages) 점검 — 생성·404·콘솔 오류·XSD
```

최근 결과 (2026-12-17)
| 점검 | 결과 |
|---|---|
| ISO/IEC 29500 XSD · ZIP · OPC | 20개 파일 **위반 0** |
| 교차 열기 (openpyxl·python-docx·python-pptx) | **실패 0**, 상투어 **0** |
| 화면 (1440 / 390) | 콘솔 오류 **0**, 가로 스크롤 **0** |
| Python 엔진 | 9개 파일 위반 **0** |
| 예외·경계 | 사진 삽입·스캔 PDF 안내·확장자 오판별·3,000행 0.3초·주입 무해화 모두 통과 |
| 팩 충실도 | 8팩 색상 불일치 **0** |
| 라이브 (Pages) | 생성 3종 정상 · 404 **0** · 콘솔 오류 **0** · 생성 파일 XSD 위반 **0** |
| 웹검색 연동 | 검색 3개 경로 이상 응답 · 자료 15~18건 반영 · 출처 18~24곳 · XSD 위반 **0** · 콘솔 오류 **0** |
| 웹검색 실패 시 | 결과 0건이면 수치 없이 안내 문장만 (지어내지 않음) · 문서 생성은 정상 |

브라우저 테스트는 `playwright` 가 필요합니다. 이 환경에서 Chromium 이 `libnspr4` 를 찾지 못하면
`LD_LIBRARY_PATH=/workspace/.libs/usr/lib/x86_64-linux-gnu` 를 붙여 실행하세요.

## 고급 설정 (선택)

- **작성자 · 부서** — 문서 정보표에 들어갑니다. 비워 두면 `—` 로 남습니다.
- **OpenAI API 키** — 넣으면 문장만 다듬습니다. 숫자·단위가 하나라도 바뀌면 그 문장은 버리고 원문을 유지합니다.
  키는 이 브라우저(localStorage)에만 저장되고 서버로 가지 않습니다. 키가 없으면 이 단계를 건너뜁니다.
  (이 저장소를 만든 환경에는 키가 없어 실제 호출은 시험하지 못했고, 키 없이 도는 경로만 검증했습니다.)

## 제한

- 숫자는 올린 자료와 요청에 적힌 값만 씁니다. 자료가 없으면 수치를 만들지 않고 입력 항목으로 남깁니다.
- 브라우저(키 없음) 웹검색은 **CORS 를 허용하는 공개 API 만** 씁니다. 위키백과·Wikidata·OpenAlex·Crossref·
  Hacker News·World Bank 는 되고, 구글 뉴스·네이버 뉴스처럼 CORS 를 막은 곳은 브라우저에서 닿지 않습니다.
  실제 기사(뉴스)까지 넣으려면 `python3 python/app.py serve` 로 열거나 고급 설정에 OpenAI 키를 넣으세요.
  DuckDuckGo 즉시답변은 대부분 빈 응답입니다.
- 검색 결과는 요약·제목·수치 문장 단위로 들어갑니다. 원문 전체를 읽어 요약하지는 않습니다(키 없이 도는 경로 기준).
- OpenAI `web_search_preview` 경로는 이 저장소를 만든 환경에 키가 없어 실제 호출을 시험하지 못했습니다.
  키가 없을 때 도는 공개 API 경로만 검증했습니다.
- 스캔 이미지 PDF(글자 레이어 없음)는 읽지 않고 안내합니다. 사진으로 올리면 문서에 삽입됩니다.
- GitHub Pages 는 저장소 설정에서 한 번 켜야 합니다: Settings → Pages → Source `Deploy from a branch` → `main` / `(root)`.
- 네이티브 피벗·차트는 OOXML 규격으로 직접 만듭니다. 이 환경에 MS Office 가 없어 XSD·openpyxl·
  python-pptx 교차 열기로 검증했으며, 실제 Excel 에서 열 때 피벗은 자동 새로 고침됩니다.
- PPT 서체는 임베드하지 않습니다. 팩이 지정한 서체가 없으면 설치된 근사 서체로 매핑합니다.

## 라이선스

- 앱 코드: MIT
- PPT 디자인 명세·토큰: [epoko77-ai/design-diversity](https://github.com/epoko77-ai/design-diversity) (MIT).
  원자산·상표는 각 출처 라이선스를 따릅니다.
- OOXML 스키마: ISO/IEC 29500 (검증용, `tests/ooxml-schema`).
