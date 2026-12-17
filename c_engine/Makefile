# 문서 자동화 · C 엔진
# make        : libdoc_core.a + doc_core CLI
# make test   : 시험용 CSV 로 집계·판정 확인
# make wasm   : emcc 가 있을 때 WebAssembly 모듈
CC      ?= cc
CFLAGS  ?= -std=c99 -O2 -Wall -Wextra -pedantic
AR      ?= ar
PREFIX  ?= .

LIB     = libdoc_core.a
OBJ     = doc_core.o

all: $(LIB) doc_core

$(OBJ): doc_core.c doc_core.h
	$(CC) $(CFLAGS) -c doc_core.c -o $(OBJ)

$(LIB): $(OBJ)
	$(AR) rcs $(LIB) $(OBJ)

doc_core: doc_core_cli.c $(LIB)
	$(CC) $(CFLAGS) doc_core_cli.c $(LIB) -o doc_core

test: doc_core
	@echo "== csv ==";    ./doc_core csv     tests/data/고과평가.csv
	@echo "== stats ==";  ./doc_core stats   tests/data/고과평가.csv --col 점수
	@echo "== verdict =="; ./doc_core verdict tests/data/고과평가.csv --col 점수 --threshold 70 --op '>='
	@echo "합격 16명 / 불합격 8명 이면 정상입니다."

wasm: doc_core.c
	emcc -O3 -std=c99 -s WASM=1 -s SIDE_MODULE=1 \
	  -s EXPORTED_FUNCTIONS='["_doc_csv_parse","_doc_stats_of_column","_doc_verdict_of_column","_doc_table_free","_malloc","_free"]' \
	  doc_core.c -o doc_core.wasm

clean:
	rm -f $(OBJ) $(LIB) doc_core doc_core.wasm

.PHONY: all test wasm clean
