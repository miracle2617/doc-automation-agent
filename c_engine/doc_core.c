/* ==========================================================================
   문서 자동화 · doc_core.c
   C99 · 표준 라이브러리만 (math 제외: 표준편차는 직접 계산)
   빌드: make            (libdoc_core.a 와 CLI doc_core 생성)
   시험: make test       (tests/data/*.csv 로 집계 결과 확인)
   ========================================================================== */
#include "doc_core.h"

#include <ctype.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

#define DOC_CORE_VERSION "1.0.0"

static double sqrt_approx(double x);

const char *doc_core_version(void) { return DOC_CORE_VERSION; }

/* ---------------------------------------------------------------- UTF-8 */
static int cp_len(unsigned char c)
{
    if (c < 0x80) return 1;
    if ((c & 0xE0) == 0xC0) return 2;
    if ((c & 0xF0) == 0xE0) return 3;
    if ((c & 0xF8) == 0xF0) return 4;
    return 0;
}

size_t doc_utf8_len(const char *s)
{
    size_t n = 0;
    const unsigned char *p = (const unsigned char *)s;
    if (!s) return 0;
    while (*p) {
        int l = cp_len(*p);
        if (l == 0) { p++; n++; continue; }
        p += l;
        n++;
    }
    return n;
}

int doc_utf8_valid(const char *s)
{
    const unsigned char *p = (const unsigned char *)s;
    if (!s) return 0;
    while (*p) {
        int l = cp_len(*p);
        int i;
        if (l == 0) return 0;
        for (i = 1; i < l; i++) {
            if ((p[i] & 0xC0) != 0x80) return 0;
        }
        p += l;
    }
    return 1;
}

size_t doc_utf8_cut(const char *s, size_t max_cp, char *out, size_t out_cap)
{
    size_t used = 0, cps = 0;
    const unsigned char *p = (const unsigned char *)s;
    if (!s || !out || out_cap == 0) return 0;
    while (*p && cps < max_cp) {
        int l = cp_len(*p);
        if (l == 0) l = 1;
        if (used + (size_t)l + 1 > out_cap) break;
        memcpy(out + used, p, (size_t)l);
        used += (size_t)l;
        p += l;
        cps++;
    }
    out[used] = '\0';
    return used;
}

void doc_utf8_strip_control(char *s)
{
    unsigned char *r, *w;
    if (!s) return;
    r = w = (unsigned char *)s;
    while (*r) {
        unsigned char c = *r;
        /* XML 1.0 이 허용하지 않는 제어문자 (탭·개행 제외) */
        if (c < 0x20 && c != 0x09 && c != 0x0A && c != 0x0D) { r++; continue; }
        if (c == 0x7F) { r++; continue; }
        *w++ = *r++;
    }
    *w = '\0';
}

/* ------------------------------------------------------------ 문자열 */
size_t doc_xml_escape(const char *src, char *out, size_t out_cap)
{
    size_t used = 0;
    const char *p;
    if (!src || !out || out_cap == 0) return 0;
    for (p = src; *p; p++) {
        const char *rep = NULL;
        size_t need = 1;
        switch (*p) {
        case '&': rep = "&amp;"; need = 5; break;
        case '<': rep = "&lt;"; need = 4; break;
        case '>': rep = "&gt;"; need = 4; break;
        case '"': rep = "&quot;"; need = 6; break;
        case '\'': rep = "&apos;"; need = 6; break;
        default: break;
        }
        if (used + need + 1 > out_cap) break;
        if (rep) {
            memcpy(out + used, rep, need);
            used += need;
        } else {
            out[used++] = *p;
        }
    }
    out[used] = '\0';
    return used;
}

int doc_trim(char *s)
{
    size_t len, start = 0;
    if (!s) return DOC_ERR_ARG;
    len = strlen(s);
    while (start < len && isspace((unsigned char)s[start])) start++;
    while (len > start && isspace((unsigned char)s[len - 1])) len--;
    if (start) memmove(s, s + start, len - start);
    s[len - start] = '\0';
    return DOC_OK;
}

int doc_equals_ci(const char *a, const char *b)
{
    if (!a || !b) return 0;
    while (*a && *b) {
        if (tolower((unsigned char)*a) != tolower((unsigned char)*b)) return 0;
        a++; b++;
    }
    return *a == '\0' && *b == '\0';
}

int doc_contains(const char *haystack, const char *needle)
{
    if (!haystack || !needle) return 0;
    if (!*needle) return 1;
    return strstr(haystack, needle) != NULL;
}

/* ---------------------------------------------------------------- CSV */
char doc_detect_delimiter(const char *text)
{
    const char cands[4] = { ',', '\t', ';', '|' };
    size_t best = 0;
    char best_d = ',';
    size_t i;
    for (i = 0; i < 4; i++) {
        size_t n = 0;
        const char *p = text;
        while (p && *p && n < 1000) { if (*p == cands[i]) n++; p++; }
        if (n > best) { best = n; best_d = cands[i]; }
    }
    return best_d;
}

static int table_push(doc_table *t, size_t *cap_rows, char **row, size_t ncols)
{
    if (t->rows == *cap_rows) {
        size_t ncap = *cap_rows ? *cap_rows * 2 : 64;
        char **grown = (char **)realloc(t->cells, ncap * t->cols * sizeof(char *));
        if (!grown) return DOC_ERR_MEM;
        t->cells = grown;
        *cap_rows = ncap;
    }
    memcpy(t->cells + t->rows * t->cols, row, ncols * sizeof(char *));
    t->rows++;
    return DOC_OK;
}

int doc_csv_parse(const char *text, doc_table *out, char delimiter)
{
    size_t cap_rows = 0, ci = 0;
    int in_quotes = 0;
    char field[4096];
    size_t flen = 0;
    char *row[DOC_MAX_COLS];
    const char *p;

    if (!text || !out) return DOC_ERR_ARG;
    memset(out, 0, sizeof(*out));
    out->delimiter = delimiter ? delimiter : ',';
    out->cols = 1;
    for (ci = 0; ci < DOC_MAX_COLS; ci++) row[ci] = NULL;

    /* 첫 줄로 열 수를 먼저 센다 (따옴표 고려) */
    {
        size_t cols = 1;
        int q = 0;
        for (p = text; *p && *p != '\n'; p++) {
            if (*p == '"') q = !q;
            else if (*p == out->delimiter && !q) cols++;
        }
        out->cols = cols ? cols : 1;
    }

    ci = 0;
    if ((unsigned char)text[0] == 0xEF && (unsigned char)text[1] == 0xBB && (unsigned char)text[2] == 0xBF) text += 3;

    for (p = text;; p++) {
        char c = *p;
        if (in_quotes) {
            if (c == '"') {
                if (p[1] == '"') { if (flen + 1 < sizeof(field)) field[flen++] = '"'; p++; }
                else in_quotes = 0;
            } else if (c == '\0') {
                /* 따옴표가 닫히지 않은 끝 */
            } else {
                if (flen + 1 < sizeof(field)) field[flen++] = c;
            }
        } else if (c == '"') {
            in_quotes = 1;
        } else if (c == out->delimiter) {
            field[flen] = '\0';
            if (ci < DOC_MAX_COLS) {
                row[ci] = (char *)malloc(flen + 1);
                if (!row[ci]) return DOC_ERR_MEM;
                memcpy(row[ci], field, flen + 1);
                ci++;
            }
            flen = 0;
        } else if (c == '\n' || c == '\0') {
            size_t k;
            field[flen] = '\0';
            if (ci < DOC_MAX_COLS) {
                row[ci] = (char *)malloc(flen + 1);
                if (!row[ci]) return DOC_ERR_MEM;
                memcpy(row[ci], field, flen + 1);
                ci++;
            }
            while (ci < out->cols) {
                row[ci] = (char *)malloc(1);
                if (!row[ci]) return DOC_ERR_MEM;
                row[ci][0] = '\0';
                ci++;
            }
            if (ci > 0) {
                int blank = 1;
                for (k = 0; k < ci; k++) if (row[k] && row[k][0]) { blank = 0; break; }
                if (!blank) {
                    int rc = table_push(out, &cap_rows, row, out->cols);
                    if (rc != DOC_OK) return rc;
                } else {
                    for (k = 0; k < ci; k++) { free(row[k]); row[k] = NULL; }
                }
            }
            ci = 0;
            flen = 0;
            if (c == '\0') break;
        } else if (c != '\r') {
            if (flen + 1 < sizeof(field)) field[flen++] = c;
        }
    }
    return DOC_OK;
}

void doc_table_free(doc_table *t)
{
    size_t i;
    if (!t) return;
    for (i = 0; i < t->rows * t->cols; i++) free(t->cells[i]);
    free(t->cells);
    t->cells = NULL;
    t->rows = t->cols = 0;
}

size_t doc_table_find_col(const doc_table *t, const char *name)
{
    size_t c;
    if (!t || !name) return (size_t)-1;
    for (c = 0; c < t->cols; c++) {
        if (t->rows && t->cells[c] && doc_equals_ci(t->cells[c], name)) return c;
    }
    for (c = 0; c < t->cols; c++) {
        if (t->rows && t->cells[c] && doc_contains(t->cells[c], name)) return c;
    }
    return (size_t)-1;
}

/* --------------------------------------------------------------- 숫자 */
int doc_parse_number(const char *s, double *out)
{
    char buf[128];
    size_t i = 0, j = 0;
    int seen_digit = 0;
    if (!s || !out) return DOC_ERR_ARG;
    while (s[i] && j + 1 < sizeof(buf)) {
        char c = s[i++];
        if (c == ',' || c == ' ' || c == '\t') continue;
        if (c == '%') continue;
        if ((c == '-' || c == '+') && j == 0) { buf[j++] = c; continue; }
        if (c == '.' || isdigit((unsigned char)c)) {
            if (isdigit((unsigned char)c)) seen_digit = 1;
            buf[j++] = c;
            continue;
        }
        break;
    }
    buf[j] = '\0';
    if (!seen_digit) return DOC_ERR_FORMAT;
    *out = strtod(buf, NULL);
    return DOC_OK;
}

double doc_median(double *values, size_t n)
{
    size_t i, j;
    if (!values || n == 0) return 0.0;
    /* 삽입 정렬(수천 행 규모까지) — 큰 표는 호출 측에서 정렬해 넘긴다 */
    for (i = 1; i < n; i++) {
        double key = values[i];
        j = i;
        while (j > 0 && values[j - 1] > key) { values[j] = values[j - 1]; j--; }
        values[j] = key;
    }
    if (n % 2) return values[n / 2];
    return (values[n / 2 - 1] + values[n / 2]) / 2.0;
}

double doc_stdev(const double *values, size_t n)
{
    double mean = 0.0, acc = 0.0;
    size_t i;
    if (!values || n < 2) return 0.0;
    for (i = 0; i < n; i++) mean += values[i];
    mean /= (double)n;
    for (i = 0; i < n; i++) {
        double d = values[i] - mean;
        acc += d * d;
    }
    return sqrt_approx(acc / (double)(n - 1));
}

/* math.h 없이 쓰기 위한 뉴턴 반복 (양수만 다룬다) */
static double sqrt_approx(double x)
{
    double g;
    int i;
    if (x <= 0.0) return 0.0;
    g = x > 1.0 ? x : 1.0;
    for (i = 0; i < 40; i++) g = 0.5 * (g + x / g);
    return g;
}

size_t doc_rank_of(double value, const double *values, size_t n)
{
    size_t i, rank = 1;
    if (!values) return 0;
    for (i = 0; i < n; i++) if (values[i] > value) rank++;
    return rank;
}

int doc_stats_of_column(const doc_table *t, size_t col, doc_stats *out)
{
    size_t r, n = 0, cap;
    double *vals;
    double sum = 0.0;
    if (!t || !out || col >= t->cols) return DOC_ERR_ARG;
    cap = t->rows > 1 ? t->rows - 1 : 0;
    vals = (double *)malloc(sizeof(double) * (cap ? cap : 1));
    if (!vals) return DOC_ERR_MEM;
    memset(out, 0, sizeof(*out));
    for (r = 1; r < t->rows; r++) {
        const char *cell = t->cells[r * t->cols + col];
        double v;
        if (!cell || !*cell) { out->blank++; continue; }
        if (doc_parse_number(cell, &v) != DOC_OK) continue;
        vals[n++] = v;
        sum += v;
    }
    out->count = n;
    out->sum = sum;
    out->mean = n ? sum / (double)n : 0.0;
    if (n) {
        size_t i;
        out->min = out->max = vals[0];
        for (i = 1; i < n; i++) {
            if (vals[i] < out->min) out->min = vals[i];
            if (vals[i] > out->max) out->max = vals[i];
        }
        out->median = doc_median(vals, n);
        out->stdev = doc_stdev(vals, n);
    }
    free(vals);
    return DOC_OK;
}

int doc_verdict_of_column(const doc_table *t, size_t col, double threshold,
                          const char *op, doc_verdict *out)
{
    size_t r;
    if (!t || !out || col >= t->cols) return DOC_ERR_ARG;
    memset(out, 0, sizeof(*out));
    out->threshold = threshold;
    if (!op || !*op) op = ">=";
    snprintf(out->op, sizeof(out->op), "%s", op);
    for (r = 1; r < t->rows; r++) {
        const char *cell = t->cells[r * t->cols + col];
        double v;
        int ok = 0;
        if (!cell || !*cell) { out->blank++; continue; }
        if (doc_parse_number(cell, &v) != DOC_OK) { out->blank++; continue; }
        if (strcmp(op, ">=") == 0) ok = v >= threshold;
        else if (strcmp(op, ">") == 0) ok = v > threshold;
        else if (strcmp(op, "<") == 0) ok = v < threshold;
        else if (strcmp(op, "<=") == 0) ok = v <= threshold;
        if (ok) out->pass++; else out->fail++;
    }
    {
        size_t total = out->pass + out->fail;
        out->pass_rate = total ? (double)out->pass / (double)total : 0.0;
    }
    return DOC_OK;
}

/* -------------------------------------------------------------- CRC32 */
unsigned long doc_crc32(const unsigned char *data, size_t len, unsigned long prev)
{
    unsigned long crc = prev ^ 0xFFFFFFFFUL;
    size_t i;
    int k;
    if (!data) return 0;
    for (i = 0; i < len; i++) {
        crc ^= (unsigned long)data[i];
        for (k = 0; k < 8; k++) {
            if (crc & 1) crc = (crc >> 1) ^ 0xEDB88320UL;
            else crc >>= 1;
        }
    }
    return (crc ^ 0xFFFFFFFFUL) & 0xFFFFFFFFUL;
}

/* --------------------------------------------------------------- JSON */
int doc_stats_json(const doc_stats *st, char *out, size_t out_cap)
{
    size_t used = 0;
    int n;
    if (!st || !out || out_cap < 32) return DOC_ERR_ARG;
    n = snprintf(out, out_cap,
                 "{\"count\":%lu,\"sum\":%.6f,\"mean\":%.6f,\"min\":%.6f,\"max\":%.6f,"
                 "\"median\":%.6f,\"stdev\":%.6f,\"blank\":%lu}",
                 (unsigned long)st->count, st->sum, st->mean, st->min, st->max,
                 st->median, st->stdev, (unsigned long)st->blank);
    if (n < 0 || (size_t)n >= out_cap) return DOC_ERR_RANGE;
    used = (size_t)n;
    out[used] = '\0';
    return DOC_OK;
}

int doc_verdict_json(const doc_verdict *v, char *out, size_t out_cap)
{
    int n;
    if (!v || !out) return DOC_ERR_ARG;
    n = snprintf(out, out_cap,
                 "{\"threshold\":%.6f,\"op\":\"%s\",\"pass\":%lu,\"fail\":%lu,"
                 "\"blank\":%lu,\"pass_rate\":%.6f}",
                 v->threshold, v->op, (unsigned long)v->pass, (unsigned long)v->fail,
                 (unsigned long)v->blank, v->pass_rate);
    if (n < 0 || (size_t)n >= out_cap) return DOC_ERR_RANGE;
    return DOC_OK;
}
