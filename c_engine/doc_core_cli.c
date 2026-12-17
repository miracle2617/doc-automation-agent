/* ==========================================================================
   문서 자동화 · doc_core_cli.c
   표 파일(CSV/TSV)을 읽어 열별 통계와 조건 판정을 JSON 으로 내보낸다.
   앱(JS)과 Python 엔진이 같은 규칙으로 숫자를 세도록 맞추는 기준 구현이다.

   사용
     doc_core stats   파일.csv [--col 점수]
     doc_core verdict 파일.csv --col 점수 --threshold 70 [--op >=]
     doc_core csv     파일.csv          (구분자·행/열 수만 확인)
     doc_core version
   ========================================================================== */
#include "doc_core.h"

#include <stdio.h>
#include <stdlib.h>
#include <string.h>

static char *read_file(const char *path, size_t *len)
{
    FILE *fp = fopen(path, "rb");
    long size;
    char *buf;
    if (!fp) return NULL;
    if (fseek(fp, 0, SEEK_END) != 0) { fclose(fp); return NULL; }
    size = ftell(fp);
    if (size < 0) { fclose(fp); return NULL; }
    rewind(fp);
    buf = (char *)malloc((size_t)size + 1);
    if (!buf) { fclose(fp); return NULL; }
    if (size > 0 && fread(buf, 1, (size_t)size, fp) != (size_t)size) {
        free(buf);
        fclose(fp);
        return NULL;
    }
    buf[size] = '\0';
    fclose(fp);
    if (len) *len = (size_t)size;
    return buf;
}

static void usage(void)
{
    printf("doc_core %s — 문서 자동화 C 엔진\n", doc_core_version());
    printf("  doc_core stats   <file.csv> [--col 이름]\n");
    printf("  doc_core verdict <file.csv> --col 이름 --threshold 70 [--op '>=']\n");
    printf("  doc_core csv     <file.csv>\n");
}

int main(int argc, char **argv)
{
    const char *cmd, *path = NULL, *colname = NULL, *op = ">=";
    double threshold = 0.0;
    int has_threshold = 0;
    int i;
    char *text;
    doc_table table;

    if (argc < 2) { usage(); return 1; }
    cmd = argv[1];
    if (strcmp(cmd, "version") == 0) { printf("%s\n", doc_core_version()); return 0; }

    for (i = 2; i < argc; i++) {
        if (strcmp(argv[i], "--col") == 0 && i + 1 < argc) { colname = argv[++i]; }
        else if (strcmp(argv[i], "--threshold") == 0 && i + 1 < argc) { threshold = atof(argv[++i]); has_threshold = 1; }
        else if (strcmp(argv[i], "--op") == 0 && i + 1 < argc) { op = argv[++i]; }
        else if (!path) { path = argv[i]; }
    }
    if (!path) { usage(); return 1; }

    text = read_file(path, NULL);
    if (!text) { fprintf(stderr, "%s: 파일을 읽지 못했습니다.\n", path); return 2; }

    if (strcmp(cmd, "csv") == 0) {
        char d = doc_detect_delimiter(text);
        int rc = doc_csv_parse(text, &table, d);
        if (rc != DOC_OK) { fprintf(stderr, "CSV 파싱 실패 (%d)\n", rc); free(text); return 3; }
        printf("{\"delimiter\":\"%c\",\"rows\":%lu,\"cols\":%lu}\n",
               table.delimiter, (unsigned long)(table.rows > 0 ? table.rows - 1 : 0), (unsigned long)table.cols);
        doc_table_free(&table);
        free(text);
        return 0;
    }

    {
        char d = doc_detect_delimiter(text);
        int rc = doc_csv_parse(text, &table, d);
        if (rc != DOC_OK) { fprintf(stderr, "CSV 파싱 실패 (%d)\n", rc); free(text); return 3; }
    }

    if (strcmp(cmd, "stats") == 0 || strcmp(cmd, "verdict") == 0) {
        size_t col = colname ? doc_table_find_col(&table, colname) : 1;
        char json[512];
        if (colname && col == (size_t)-1) {
            fprintf(stderr, "'%s' 열을 찾지 못했습니다.\n", colname);
            doc_table_free(&table);
            free(text);
            return 4;
        }
        if (strcmp(cmd, "verdict") == 0) {
            doc_verdict v;
            if (!has_threshold) { fprintf(stderr, "--threshold 가 필요합니다.\n"); doc_table_free(&table); free(text); return 1; }
            doc_verdict_of_column(&table, col, threshold, op, &v);
            doc_verdict_json(&v, json, sizeof(json));
            printf("%s\n", json);
        } else {
            doc_stats st;
            doc_stats_of_column(&table, col, &st);
            doc_stats_json(&st, json, sizeof(json));
            printf("%s\n", json);
        }
        doc_table_free(&table);
        free(text);
        return 0;
    }

    fprintf(stderr, "알 수 없는 명령: %s\n", cmd);
    doc_table_free(&table);
    free(text);
    usage();
    return 1;
}
