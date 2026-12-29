<!-- concept: 후보 = 전체 스캔 / 인덱스 탐색 | 비용(LogEst) = 216 대 61 | 선택 = SEARCH … USING INDEX :: 플래너는 후보마다 비용을 로그 눈금으로 어림해 가장 싼 쪽을 고르고, 그 선택이 프로그램의 모양을 정합니다. -->
# 9주차 · 쿼리 플래너와 비용 모델

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `src/where.c`의 `sqlite3WhereBegin`·`whereLoopAddAll`·`whereLoopAddBtree`·`wherePathSolver`, `src/whereInt.h`의 `WhereTerm`·`WhereLoop`, `src/util.c`의 `sqlite3LogEst`·`sqlite3LogEstAdd`, `src/build.c`의 `sqlite3DefaultRowEst`, `src/wherecode.c`

## 학습 목표

- 플래너가 WHERE 절을 항으로 나누고 후보 루프를 만들어 비용으로 고르는 흐름을 설명한다.
- LogEst 값을 계산하고 전체 스캔과 인덱스 탐색의 비용을 비교한다.
- `EXPLAIN QUERY PLAN`의 `SCAN`, `SEARCH`, `COVERING INDEX`를 프로그램 모양과 연결한다.

## 이론 1교시 · 후보를 만들고 고른다

6주의 코드 생성은 전체 스캔만 냈다. 실제로는 같은 결과를 내는 방법이 여럿이다. 테이블을 처음부터 끝까지 읽을 수도, 인덱스에서 조건에 맞는 항목만 찾아 테이블로 건너갈 수도 있다. 조인이면 어느 테이블을 바깥 루프에 둘지도 정해야 한다. `where.c`가 이 선택을 맡는다. 가능한 순서를 모두 따져 보는 것은 테이블이 늘면 감당할 수 없으므로 플래너는 **추정** 비용으로 충분히 좋은 계획을 고른다. 데이터베이스체제 과목의 질의 최적화와 같은 문제다.

`sqlite3WhereBegin`의 흐름은 이렇다. 먼저 WHERE 식을 `AND`로 이어진 항(`WhereTerm`)들로 나눈다. 다음으로 `whereLoopAddAll`이 테이블마다 후보 `WhereLoop`를 만든다. 테이블 하나에 대해 `whereLoopAddBtree`가 "전체 스캔"과 "쓸 수 있는 인덱스마다 하나씩"을 후보로 올린다. `WhereLoop`에는 준비 비용 `rSetup`, 실행 비용 `rRun`, 나올 행 수 `nOut`이 적힌다. 마지막으로 `wherePathSolver`가 후보들을 이어 가장 싼 경로를 고르고, `wherecode.c`가 고른 루프의 명령어를 낸다. 예시 쿼리처럼 rowid 등치 하나뿐인 단순한 경우는 `whereShortCut`이 후보 탐색을 건너뛴다.

결과는 프로그램의 모양으로 나타난다. 전체 스캔이면 `Rewind … Next` 루프가, 인덱스 탐색이면 인덱스 커서에 대한 `SeekGE … IdxGT … DeferredSeek … Next`가 나온다. `EXPLAIN QUERY PLAN`은 같은 선택을 한 줄로 요약한다. `sample.db`에서 `SCAN u`는 전체 스캔이다. `SEARCH … USING INDEX`는 인덱스 탐색이고, `SEARCH t USING COVERING INDEX i1 (b=?)`의 `COVERING`은 필요한 컬럼이 모두 인덱스에 있어 테이블로 건너가지 않는다는 뜻, `USING INTEGER PRIMARY KEY (rowid=?)`는 테이블 B-Tree 자체를 rowid로 탐색한다는 뜻이다.

## 이론 2교시 · LogEst와 비용 식

비용과 행 수는 `LogEst`라는 16비트 정수로 적는다. 값 x를 10·log₂(x)로 어림한 것이다. 2배가 +10, 10배가 약 +33이다. 로그 눈금이므로 곱셈이 덧셈이 되고, 아주 큰 수도 작은 정수에 들어간다. `sqlite3LogEst(1048576)`은 200, `sqlite3LogEst(10)`은 33이다. 두 양을 더할 때는 `sqlite3LogEstAdd`가 차이에 따른 보정값 표를 쓴다. 같은 값 둘을 더하면 +10이다.

통계가 없을 때의 기본 가정은 소스에 박혀 있다. 테이블의 행 수는 `nRowLogEst = 200`(약 백만 행)이고, `sqlite3DefaultRowEst`는 인덱스 첫 컬럼의 등치 조건에 맞는 행을 LogEst 33(10행)으로 본다. `ANALYZE`를 돌리면 `sqlite_stat1` 테이블에 실제 통계가 저장돼 이 값을 대신한다.

`whereLoopAddBtree`에서 핵심 식만 뽑으면 다음과 같다. 전체 스캔은 `rRun = rSize + 16`이다. `rSize`는 테이블 행 수의 LogEst이고, +16(약 3배)은 추정이 틀렸을 때 인덱스 쪽이 최악의 경우에 더 안전하므로 전체 스캔에 얹는 벌점이라고 주석이 설명한다. 인덱스 등치 탐색은 세 부분의 합이다. 키를 한 번 찾는 비용(`rLogSize`), 인덱스에서 `nOut`개 항목을 차례로 읽는 비용(`nOut + 1 + 15×szIdxRow/szTabRow`), 그리고 커버링 인덱스가 아니면 행마다 테이블을 다시 탐색하는 비용(`nOut + 16`)이다. 합은 `sqlite3LogEstAdd`로 구한다. 통계가 낡았거나 컬럼끼리 상관이 있으면 추정이 빗나가 느린 계획이 골라질 수 있다.

## 판서 예제

1. LogEst: 1 → 0, 2 → 10, 10 → 33, 20 → 43, 1000 → 99, 1048576 → 200. 10과 10의 합(20)은 `sqlite3LogEstAdd(33, 33)` = 43이다.
2. 약 백만 행(rSize=200)의 전체 스캔 비용은 200+16 = 216이다.
3. 같은 테이블에서 키 하나에 10행(nOut=33)이 걸리는 인덱스 탐색: 인덱스 읽기 33+1+9 = 43, 키 탐색 43과 합쳐 53, 테이블 재탐색 33+16 = 49와 합쳐 61이다. 커버링 인덱스면 53에서 끝난다. 61 < 216이므로 인덱스를 고른다.
4. 키 값이 둘뿐이어서 절반(nOut=190)이 걸려도 인덱스 213 < 전체 스캔 216으로 인덱스가 이긴다. 모든 행이 같은 키(nOut=200)이면 223 > 216으로 전체 스캔이 이긴다.

[← 8주차](../week08/session1_theory.md) · [강의계획서](../README.md) · [10주차 →](../week10/session1_theory.md)
