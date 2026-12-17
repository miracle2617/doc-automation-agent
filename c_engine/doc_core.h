/* ==========================================================================
   문서 자동화 · doc_core.h
   C99 · 표준 라이브러리만 사용 (gcc/clang, MSVC, WebAssembly 공통)
   · UTF-8 안전 문자열 (코드포인트 단위 자르기·세기)
   · CSV/TSV 파서 (따옴표·이중따옴표·CRLF·BOM, 구분자 자동 판별)
   · 숫자 집계: 합·평균·최소·최대·중앙값·표준편차
   · 조건 판정 집계 (>=, >, <, <=) — 합격/불합격 인원
   · 석차 계산 (동점 동일 순위)
   · CRC32 (ZIP 파트 무결성 검사에 같은 값을 쓴다)
   · OOXML 안전 문자열(제어문자 제거 + XML 이스케이프)
   ========================================================================== */
#ifndef DOC_CORE_H
#define DOC_CORE_H

#include <stddef.h>

#ifdef __cplusplus
extern "C" {
#endif

#define DOC_OK 0
#define DOC_ERR_ARG (-1)
#define DOC_ERR_MEM (-2)
#define DOC_ERR_IO (-3)
#define DOC_ERR_FORMAT (-4)
#define DOC_ERR_RANGE (-5)

#define DOC_MAX_COLS 64

typedef struct {
    char  **cells;      /* [rows * cols] 소유권은 표에 있다 */
    size_t  rows;
    size_t  cols;
    char    delimiter;
} doc_table;

typedef struct {
    size_t  count;      /* 숫자로 읽힌 값 개수 */
    double  sum;
    double  mean;
    double  min;
    double  max;
    double  median;
    double  stdev;      /* 표본 표준편차 (n-1) */
    size_t  blank;      /* 빈 칸 수 */
} doc_stats;

typedef struct {
    double  threshold;
    char    op[3];      /* ">=", ">", "<", "<=" */
    size_t  pass;
    size_t  fail;
    size_t  blank;
    double  pass_rate;  /* 0.0 ~ 1.0 */
} doc_verdict;

/* --- UTF-8 ------------------------------------------------------------- */
size_t doc_utf8_len(const char *s);                       /* 코드포인트 수 */
size_t doc_utf8_cut(const char *s, size_t max_cp, char *out, size_t out_cap);
int    doc_utf8_valid(const char *s);
void   doc_utf8_strip_control(char *s);                   /* XML 1.0 금지 문자 제거 */

/* --- 문자열 ------------------------------------------------------------ */
size_t doc_xml_escape(const char *src, char *out, size_t out_cap);
int    doc_trim(char *s);                                 /* 앞뒤 공백 제거 */
int    doc_equals_ci(const char *a, const char *b);
int    doc_contains(const char *haystack, const char *needle);

/* --- CSV --------------------------------------------------------------- */
char    doc_detect_delimiter(const char *text);
int     doc_csv_parse(const char *text, doc_table *out, char delimiter);
void    doc_table_free(doc_table *t);
size_t  doc_table_find_col(const doc_table *t, const char *name);

/* --- 숫자 -------------------------------------------------------------- */
int    doc_parse_number(const char *s, double *out);      /* 1,234 · -3.5 · 12% 허용 */
int    doc_stats_of_column(const doc_table *t, size_t col, doc_stats *out);
int    doc_verdict_of_column(const doc_table *t, size_t col, double threshold,
                             const char *op, doc_verdict *out);
double doc_median(double *values, size_t n);
double doc_stdev(const double *values, size_t n);
size_t doc_rank_of(double value, const double *values, size_t n);   /* 1부터, 동점 동일 */

/* --- CRC32 ------------------------------------------------------------- */
unsigned long doc_crc32(const unsigned char *data, size_t len, unsigned long prev);

/* --- JSON 출력 (앱·CLI 공통) ------------------------------------------- */
int doc_stats_json(const doc_stats *st, char *out, size_t out_cap);
int doc_verdict_json(const doc_verdict *v, char *out, size_t out_cap);

/* --- 엔진 버전 --------------------------------------------------------- */
const char *doc_core_version(void);

#ifdef __cplusplus
}
#endif

#endif /* DOC_CORE_H */
