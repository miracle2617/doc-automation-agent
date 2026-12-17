# 문서 자동화 · PPT · 워드 · 엑셀

한 줄 요청과 자료 파일로 **편집 가능한** PowerPoint · Word · Excel 문서를 만드는 웹앱입니다.
서버 없이 브라우저에서 바로 만들고 내려받습니다.

- 라이브: https://miracle2617.github.io/doc-automation-agent/
- 저장소: https://github.com/miracle2617/doc-automation-agent

![문서 자동화](docs/screenshots/01-studio.png)

## 3단계 사용법

1. **무엇을 만들까요** — 하고 싶은 일을 한두 문장으로 적습니다.
   예) `업무 고과 평가에서 70점 이상은 합격, 70점 미만은 불합격으로 엑셀 파일 만들어줘`
   조사가 필요한 요청(`2026년 반도체 시장 동향과 삼성전자 vs SK하이닉스 비교 보고서 PPT와 워드로 만들어줘`)이면
   **웹에서 자료 찾기**(기본 켜짐)가 검색어를 만들어 공개 자료를 찾아 출처와 함께 넣습니다.
2. **자료가 있으면 올려 주세요** (선택) — 엑셀·CSV·PDF·워드·PPT·사진.
   올린 자료의 숫자만 씁니다. 없는 값은 만들지 않습니다.
3. **만들 문서를 고르세요** — PPT · 워드 · 엑셀. PPT 는 디자인 60종에서 고릅니다.

`문서 만들기`를 누르면 오른쪽에 **요청 완수 점검**과 슬라이드·페이지·시트가 그대로 나타납니다.

## 요청을 하나도 빠뜨리지 않습니다 — 요청 완수 점검

프롬프트에 적은 지시를 항목으로 하나씩 떼어 내고, 만든 문서의 실제 내용(수식·시트·슬라이드·표·출처)을 보고
반영 여부를 확인합니다. 결과는 세 곳에 같은 내용으로 남습니다.

- 화면: 미리보기 위 **요청 완수 점검** 카드 — `요청 18건 · 반영 18건 · 누락 0건`, 항목별 근거
- 문서: PPT 마지막 장 · 워드 마지막 장 · 엑셀 `요청 반영 점검` 시트
- 로그: 브라우저 콘솔 표(`[요청 완수 체크리스트] …`)와 `window.__DOC_REQUIREMENTS__`

![요청 완수 점검](docs/screenshots/09-checklist.png)

점검 항목은 프롬프트에 실제로 적힌 것만 만듭니다. 예를 들어 이런 지시가 각각 한 항목이 됩니다.

| 프롬프트에 적은 것 | 점검하는 방법 |
|---|---|
| PPT·워드·엑셀 (여러 형식) | 고른 형식이 모두 생성됐는지 |
| 회의록 · 기안서 · 제안서 · 보고서 | 문서 종류별 골격(일시·참석·결정·후속 / 사유·내용·예산·검토) |
| 임원·이사회·공식 / 캐주얼 | 문체 톤 적용 |
| 간단·요약 / 자세·상세 | 본문 장 수 |
| `목차: 개요, 평가 기준, 판정 결과, 부서별 비교, 후속 조치` | **그 제목·순서로 문서를 다시 배치**하고 각 장에 맞는 표·수치를 붙임 |
| `70점 이상 합격, 미만 불합격` | 엑셀에 그 기준의 `=IF(...)` 수식이 있는지 |
| 피벗 · 대시보드 · 드롭다운 · 조건부 서식 | 시트·KPI·유효성·서식 블록 |
| 차트 종류(막대·선·파이·도넛·영역) | 모델의 실제 차트 타입 |
| `SUMIFS`·`VLOOKUP`·`DATEDIF`·`STDEV.S` … | 함수군별 전용 시트와 수식 개수 |
| 시장·동향·비교·조사 | 웹 자료 건수·출처 수·본문 인용 |
| `A vs B` | 대상별 수집 → 같은 지표 비교표 |
| 세련·깔끔·디자인 | 적용한 디자인 팩 이름 |
| 편집 가능 | PPTX 표·차트, DOCX 표·차트, XLSX 수식 개수 |

반영하지 못한 항목은 `누락`으로 표시하고 문서에도 남깁니다(조용히 빠지지 않습니다).

## 만들 수 있는 것

### 엑셀 — 수식이 살아 있는 워크북

**기본 워크북**
- 조건 판정: 점수 열을 그대로 두고 `=IF(C5>=70,"합격","불합격")` 열을 더합니다. 점수를 고치면 판정이 다시 계산됩니다.
- 집계: `=COUNTIF` · `=AVERAGE` · `=AVERAGEIF` · `=MAX` · `=MIN` · `=RANK.EQ` · `=COUNTA`, 합격률·비중까지.
- **네이티브 피벗 테이블**(`refreshOnLoad="1"`) — 엑셀에서 열면 원본 기준으로 스스로 새로 고칩니다.
- 대시보드: KPI 카드(`=SUM` · `=INDEX/MATCH`) + 셀 범위와 연결된 **네이티브 차트**(세로막대·가로막대·선·영역·파이·도넛).
- 조건부 서식(합격 초록 / 불합격 빨강, 데이터 막대), 데이터 유효성(점수 0~100, 상태 드롭다운).

**어려운 함수 — 요청하면 전용 시트를 만듭니다** (자료가 있으면 그 시트의 셀을 직접 가리킵니다)

| 함수군 | 시트 | 들어가는 함수 |
|---|---|---|
| 재무 | `재무 분석` | `PMT` `IPMT` `PPMT` `NPER` `FV` `PV` `NPV` `IRR` + 월별 상환 스케줄 |
| 다중 조건 | `다중 조건 집계` | `SUMIFS` `COUNTIFS` `AVERAGEIFS` `MAXIFS` `MINIFS` (교차 집계 포함) |
| 조회·매칭 | `조회 매칭` | `VLOOKUP` `HLOOKUP` `INDEX`+`MATCH` `XLOOKUP` `IFERROR` |
| 날짜 | `일정 계산` | `DATEDIF`(일·개월) `EDATE` `EOMONTH` `NETWORKDAYS` `WORKDAY` |
| 통계 | `통계 분석` | `STDEV.S` `STDEV.P` `PERCENTILE.INC` `MEDIAN` `RANK.EQ` |
| 텍스트 | `텍스트 가공` | `LEFT` `RIGHT` `MID` `TRIM` `SUBSTITUTE` `TEXTJOIN` |
| 논리 | `논리 등급` | `IFS` `SWITCH` `AND` `OR` `IFERROR` |

- **Excel 에서 `#NAME?` 이 나지 않도록** OOXML 규칙대로 함수 이름을 정규화합니다(`js/xlfn.js`).
  `MAXIFS`·`MINIFS`·`XLOOKUP`·`IFS`·`SWITCH`·`TEXTJOIN`·`STDEV.S`·`PERCENTILE.INC`·`RANK.EQ` 는 파일 안에서
  `_xlfn.` 접두사가 붙고, `SUMIFS`·`VLOOKUP`·`PMT`·`DATEDIF` 처럼 원래 규격에 있는 함수에는 붙지 않습니다.
  접두사 목록은 [MS-XLSX] 2.2.3(Future functions)을 따릅니다.
- 자료가 없으면 **같은 시트에 빈 입력 표**를 두고 수식이 그 표를 가리킵니다. 값을 채우면 바로 계산됩니다.
- 모든 수식은 셀 범위를 가리키므로 원본·입력 값을 고치면 표·차트·KPI 가 함께 바뀝니다.

![엑셀 고급 함수](docs/screenshots/03-excel.png)

### 워드 — 보고서 · 기안서 · 제안서 · 회의록
- 문서 종류에 따라 표지 정보표·요약·목차·본문·표·실행 항목·결재란이 달라집니다.
- 머리글·바닥글 페이지 번호, 네이티브 표, 필요하면 **네이티브 차트**(임베디드 워크북 포함).
- 요청에 목차를 적으면 그 제목·순서로 장을 다시 배치합니다.
- 긴 URL·코드는 보이지 않는 줄바꿈점을 넣어 칸을 뚫지 않게 접습니다.
- 한국 기업 실무 문체: 행동 주체·기한·수치 중심. "결론적으로 · 종합하면 · 살펴보겠습니다" 같은 상투어를 쓰지 않습니다.

### PPT — 디자인 60종 · 네이티브 표와 차트
- [epoko77-ai/design-diversity](https://github.com/epoko77-ai/design-diversity) `catalog.json` 의 **PPT 60팩 전체**를 내장했습니다
  (카테고리 9종 · 검색 · 색상 스와치 · 표지 썸네일). 고른 팩의 바탕·강조색·서체·표 스타일이
  **미리보기와 .pptx 에 똑같이** 적용됩니다.
- 구성: 표지 → 목차 → 요약(KPI) → 본문(표·차트) → 마무리 (+ 첨부 사진, 요청 반영 점검).
- 표는 `a:tbl`, 차트는 DrawingML 차트 + 임베디드 워크북 — PowerPoint 에서 바로 고칠 수 있습니다.
- 표 칸은 열 너비·글자 크기로 들어갈 글자 수를 재서 자릅니다. 긴 문장이 표를 뚫고 나가지 않습니다.
- 슬라이드 장수·쪽 번호는 **미리보기와 파일이 같습니다**(같은 구성 계획을 씁니다).

![PPT](docs/screenshots/02-ppt.png)

### 파일 첨부
`.xlsx .xlsm .csv .tsv(EUC-KR/CP949 자동 판별) .docx .pptx .pdf(글자 레이어) .txt .md .json` + 사진(`.png .jpg .webp .gif .bmp`).
- 표 파일 + 조건 → 원본 열·행을 그대로 두고 판정 열만 더합니다.
- 문서(PDF·DOCX·PPTX) + "PPT로 정리" → 문서의 실제 소제목·문장·수치·표로 슬라이드를 만듭니다.
- 확장자가 틀려도 파일 내용으로 다시 판별하고, 스캔 이미지 PDF 는 꾸며내지 않고 안내합니다.

## 웹 검색 — 찾은 자료만 문서에 넣습니다

① 단계의 **웹에서 자료 찾기**(기본 켜짐)를 두면, 요청에 시장·동향·전망·기업·비교·조사 같은 말이 있을 때
검색어를 만들어 공개 API 에서 자료를 직접 받아 문서에 넣습니다. 생성 중에는 어떤 검색어로 몇 건을 찾았는지,
어느 경로가 몇 건을 돌려줬는지 화면에 그대로 표시합니다.

![웹에서 찾은 자료가 들어간 문서](docs/screenshots/07-websearch.png)

| 경로 | 무엇을 주는가 | 브라우저(키 없음) | Python `serve` |
|---|---|---|---|
| 위키백과 ko/en | **소제목별 본문**·수치 문장 | O | O |
| Wikidata | 매출·영업이익·순이익·시가총액·직원 수·설립·본사 (**구조화 값**, 대상 비교용) | O | — |
| OpenAlex · Crossref | 최근 논문·리포트 제목·연도·DOI | O | O(OpenAlex) |
| Hacker News | 업계 게시물 제목·날짜 | O | — |
| World Bank WDI | GDP·성장률·물가 등 최신 지표 | O | — |
| 구글 뉴스 | 실제 기사 제목·매체·날짜 | X (CORS 차단) | O |
| DuckDuckGo | 즉시답변(있을 때만) | △ | △ |
| OpenAI `web_search_preview` | 심층 웹검색 | 고급 설정에 키를 넣었을 때 | 같음 |

- **본문 심층 발췌**: 위키백과 본문을 소제목(역사·현황·실적·제품·시장 …)으로 나눠 숫자·연도가 있는 문장을
  그대로 옮깁니다. 요약 한 줄이 아니라 `배경` · `항목별 확인 내용` 장이 됩니다.
- **두 대상 비교**: `삼성전자 vs SK하이닉스`처럼 두 대상을 세우면 각각 따로 찾고, 같은 지표로 짝지어 비교표를 만듭니다.
  두 원문에서 모두 확인된 값만 넣고, 확인되지 않은 칸은 `—` 로 둡니다(지어내지 않음).
- 들어가는 곳: PPT `배경 · 항목별 확인 내용 · 최근 연구·리포트 · 자료에서 확인한 수치 · 거시 지표 · 출처` 장,
  워드 같은 이름의 장 + `데이터 출처`(원문 URL), 엑셀 `웹 자료` 시트(＋ `요약` 시트).
- 검색어는 요청의 주제만 남겨 만듭니다("2026년 반도체 시장 동향과 주요 기업 비교" → `반도체 시장`, `반도체 시장 2026`, `반도체 시장 동향`).
  엑셀 함수·피벗·수식만 요청한 경우에는 검색하지 않습니다.

```bash
python3 python/app.py serve --port 8080
# 같은 서버에서 검색 API 도 열립니다
curl 'http://127.0.0.1:8080/api/search?q=반도체+시장&lang=ko'
```

## 구조

```
index.html · css/ · js/        GitHub Pages 정적 앱 (의존성 0, CDN 0)
  js/xlfn.js                    Excel 함수 이름 정규화 (_xlfn. 접두사)
  js/pptx.js docx.js xlsx*.js   OOXML 생성기 (표·차트·피벗·조건부서식)
  js/formula.js                 어려운 함수군 시트 (재무·다중조건·조회·날짜·통계·텍스트·논리)
  js/chartkit.js                PPT·Word 공통 네이티브 차트 파트
  js/design-packs.js            60팩 토큰 (MIT 명세)
  js/ingest.js                  파일 읽기 (xlsx·csv·pdf·docx·pptx·사진)
  js/websearch.js               웹 검색 (위키백과 소제목·Wikidata 구조화 값·OpenAlex·Crossref·HN·World Bank·OpenAI)
  js/prompt.js                  한 줄 요청 해석 (대상·판정 규칙·피벗 축·목차)
  js/requirements.js            요청 → 점검 항목 → 실제 문서 대조 (요청 완수 점검)
  js/analyze.js                 숫자 계산 (통계·판정·그룹 집계)
  js/compose.js                 문서 모델 (문장·목차·KPI·목차 재배치)
  js/sheet.js                   엑셀 모델 (수식·피벗·차트·서식)
  js/preview.js · js/app.js     화면
python/                         CLI · 로컬 서버 · Python 엔진
  doc_engine.py                 같은 규칙의 Python 구현 (openpyxl·python-docx·python-pptx)
  app.py                        make / serve / packs · serve 는 /api/search 포함
c_engine/                       C99 집계 엔진 (UTF-8·CSV·통계·판정·석차·CRC32)
tests/                          QA (XSD · 교차 열기 · 함수 계산 대조 · 화면 · 내려받기)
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
python3 tests/export_docs.py     # 브라우저에서 12개 시나리오 → 28개 파일 (미리보기·파일 장수 대조 포함)
python3 tests/qa_ooxml.py        # ZIP 무결성 + ISO/IEC 29500 XSD + OPC 정합성
python3 tests/qa_functions.py    # 함수 접두사 규칙 · 수식 문법 · formulas 재계산 ↔ 저장값 대조 · 재무 계산 검증
python3 tests/qa_open.py         # openpyxl · python-docx · python-pptx 교차 열기 + 문체
python3 tests/qa_ui.py           # 화면 1440 / 390 — 콘솔 오류 0 · 가로 스크롤 0
python3 tests/qa_edge.py         # 사진·스캔PDF·확장자 바꾼 파일·3,000행·주입(XSS)
python3 tests/qa_fidelity.py     # 고른 디자인 팩의 색이 .pptx 실제 색과 같은지
python3 tests/qa_python.py       # Python 엔진 시나리오
python3 tests/qa_websearch.py    # 웹검색 — 검색어·자료 반영·출처·비교표·/api/search·XSD·콘솔
python3 tests/qa_live.py         # 라이브(GitHub Pages) 점검 — 생성·404·콘솔 오류·XSD
python3 tests/shots.py           # README·배포용 화면 캡처 (docs/screenshots)
```

최근 결과 (2026-12-18)
| 점검 | 결과 |
|---|---|
| ISO/IEC 29500 XSD · ZIP · OPC | 28개 파일 **위반 0** |
| 함수 접두사 · 수식 문법 | 수식 **749개** 접두사 위반 **0** · 괄호·따옴표 오류 **0** |
| 독립 재계산 대조 (`formulas`) | 저장값 ↔ 재계산 **불일치 0** (빈 입력 양식은 양쪽 모두 빈칸) |
| 재무 계산 (PMT·NPER·FV·PV·NPV·IRR) | 값을 넣고 재계산 → Python 독립 계산과 **8/8 일치** |
| 교차 열기 (openpyxl·python-docx·python-pptx) | **실패 0**, 상투어 **0** |
| 미리보기 ↔ .pptx 장수 | **불일치 0** |
| 화면 (1440 / 390) | 콘솔 오류 **0**, 가로 스크롤 **0** |
| 예외·경계 | 사진 삽입·스캔 PDF 안내·확장자 오판별·3,000행 0.2초·주입 무해화 모두 통과 |
| 팩 충실도 | 8팩 색상 불일치 **0** |
| 웹검색 연동 | 검색 3개 경로 이상 응답 · 자료 18건 · 소제목 발췌 10건 · XSD 위반 **0** · 콘솔 오류 **0** |
| 두 대상 비교 | 삼성전자 vs SK하이닉스 — 매출·영업이익·순이익·직원 수·설립·본사 **6개 지표 비교표** |
| 요청 완수 점검 | 복합 지시 18건 **반영 18 · 누락 0** |

브라우저 테스트는 `playwright` 가 필요합니다. 이 환경에서 Chromium 이 `libnspr4` 를 찾지 못하면
`LD_LIBRARY_PATH=/workspace/.libs/usr/lib/x86_64-linux-gnu` 를 붙여 실행하세요.
`qa_functions.py` 의 재계산 대조는 `pip install formulas` 가 필요합니다(없으면 접두사·문법 검사만 하고 건너뜁니다).

## 고급 설정 (선택)

- **작성자 · 부서** — 문서 정보표에 들어갑니다. 비워 두면 `—` 로 남습니다.
- **OpenAI API 키** — 넣으면 문장만 다듬습니다. 숫자·단위가 하나라도 바뀌면 그 문장은 버리고 원문을 유지합니다.
  키는 이 브라우저(localStorage)에만 저장되고 서버로 가지 않습니다. 키가 없으면 이 단계를 건너뜁니다.
- 생성 중 한 형식이 실패해도 나머지 형식은 그대로 만들고, 실패한 형식만 알려 줍니다.

## 제한

- 숫자는 올린 자료와 요청에 적힌 값, 그리고 검색으로 확인한 값만 씁니다. 자료가 없으면 수치를 만들지 않고 입력 항목으로 남깁니다.
- 브라우저(키 없음) 웹검색은 **CORS 를 허용하는 공개 API 만** 씁니다. 위키백과·Wikidata·OpenAlex·Crossref·
  Hacker News·World Bank 는 되고, 구글 뉴스·네이버 뉴스처럼 CORS 를 막은 곳은 브라우저에서 닿지 않습니다.
  실제 기사(뉴스)까지 넣으려면 `python3 python/app.py serve` 로 열거나 고급 설정에 OpenAI 키를 넣으세요.
- 비교표는 두 원문에서 같은 지표가 확인된 경우에만 채워집니다. 확인되지 않으면 `—` 이고, 그 사실을 점검표에 적습니다.
- Wikidata 값은 항목에 입력된 최신값입니다. 기준연도가 있으면 함께 적지만, 원문 공시와 다를 수 있습니다.
- 스캔 이미지 PDF(글자 레이어 없음)는 읽지 않고 안내합니다. 사진으로 올리면 문서에 삽입됩니다.
- GitHub Pages 는 저장소 설정에서 한 번 켜야 합니다: Settings → Pages → Source `Deploy from a branch` → `main` / `(root)`.
- 네이티브 피벗·차트는 OOXML 규격으로 직접 만듭니다. 이 환경에 MS Office 가 없어 XSD·openpyxl·
  python-pptx·`formulas` 재계산으로 검증했으며, 실제 Excel 에서 열 때 피벗은 자동 새로 고침되고
  `fullCalcOnLoad` 로 수식이 다시 계산됩니다.
- PPT 서체는 임베드하지 않습니다. 팩이 지정한 서체가 없으면 설치된 근사 서체로 매핑합니다.
- Python CLI 엔진(`python/doc_engine.py`)은 기본 워크북·문서 경로만 구현합니다.
  어려운 함수군·요청 점검·비교표는 웹앱(js) 쪽 기능입니다.

## 라이선스

- 앱 코드: MIT
- PPT 디자인 명세·토큰: [epoko77-ai/design-diversity](https://github.com/epoko77-ai/design-diversity) (MIT).
  원자산·상표는 각 출처 라이선스를 따릅니다.
- OOXML 스키마: ISO/IEC 29500 (검증용, `tests/ooxml-schema`).
