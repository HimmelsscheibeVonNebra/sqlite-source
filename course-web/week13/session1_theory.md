<!-- concept: SQL = generate_series(1,10,3) | 실행 = VFilter → xFilter, xNext … | 결과 = 1, 4, 7, 10 (메서드 15회) :: 가상 테이블은 B-Tree 커서 대신 모듈의 메서드 표를 불러 행을 만들어 냅니다. -->
# 13주차 · 확장: 가상 테이블, FTS5, JSON

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `sqlite3.h`의 `sqlite3_module`, `src/vtab.c`의 `sqlite3_create_module`, `src/vdbe.c`의 `OP_VOpen`·`OP_VFilter`·`OP_VColumn`·`OP_VNext`, `ext/misc/series.c`의 `seriesConnect`·`seriesBestIndex`·`seriesFilter`·`seriesNext`·`seriesEof`·`seriesColumn`, `ext/fts5/`, `src/json.c`

## 학습 목표

- `sqlite3_module`의 메서드를 B-Tree 커서 연산과 짝지어 설명한다.
- `xBestIndex`가 플래너와 주고받는 정보(쓸 수 있는 제약, `idxNum`, 추정 비용)를 설명한다.
- 가상 테이블 스캔의 프로그램을 따라가며 메서드 호출 순서와 횟수를 센다.

## 이론 1교시 · 테이블을 인터페이스로

세상의 데이터가 모두 SQLite 페이지에 들어 있지는 않다. 수열, CSV 파일, 전문 검색 색인, JSON 문서의 원소 같은 것을 테이블처럼 질의하고 싶을 때 쓰는 확장점이 **가상 테이블**이다. 12주의 VFS가 맨 아래의 플러그인이라면 가상 테이블은 플래너와 VDBE 사이에 끼는 중간의 플러그인이다.

구현자는 `sqlite3_module` 구조체에 함수 포인터를 채워 `sqlite3_create_module`로 등록한다. 읽기에 쓰는 메서드는 B-Tree 커서 연산과 나란히 놓인다.

| 모듈 메서드 | 하는 일 | 일반 테이블의 대응 |
|---|---|---|
| `xConnect` / `xCreate` | 테이블 객체를 만들고 컬럼을 선언한다 | 스키마 로드 |
| `xBestIndex` | 플래너에게 접근 방법과 비용을 알린다 | `whereLoopAddBtree` |
| `xOpen` / `xClose` | 커서를 만들고 없앤다 | `OP_OpenRead` |
| `xFilter` | 조건에 맞는 첫 행으로 간다 | `OP_Rewind`, `OP_SeekGE` |
| `xNext` / `xEof` | 다음 행으로 가고 끝인지 알린다 | `OP_Next` |
| `xColumn` / `xRowid` | 현재 행의 값을 준다 | `OP_Column`, `OP_Rowid` |

VDBE 쪽에서는 `OP_VOpen`, `OP_VFilter`, `OP_VColumn`, `OP_VNext`가 이 메서드들을 부른다. 프로그램의 뼈대는 6주의 스캔 루프와 같고 명령어만 `V`가 붙은 것으로 바뀐다. 커서는 이제 페이지를 가리키지 않고 모듈이 정한 구조체일 뿐이다.

## 이론 2교시 · `series.c`로 읽는 협상과 실행

가장 짧은 교재가 `ext/misc/series.c`의 `generate_series`다. `seriesConnect`는 `CREATE TABLE x(value,start hidden,stop hidden,step hidden)`을 선언한다. 숨은 컬럼 셋은 테이블 값 함수의 인수 자리다. `generate_series(1,10,3)`은 `start=1 AND stop=10 AND step=3`이라는 제약과 같다.

플래너는 `xBestIndex`를 불러 **협상**한다. 어떤 컬럼에 어떤 제약이 쓸 수 있는 상태인지 넘겨주면, 모듈은 받아들일 제약을 `xFilter`의 몇 번째 인수로 받을지 표시하고, 선택한 계획을 정수 `idxNum`에 적고, 추정 비용과 행 수를 채워 돌려준다. `seriesBestIndex`는 start, stop, step 제약을 비트 1, 2, 4로 적는다. start와 stop이 모두 있으면 추정 행 수를 1000으로, 한쪽 끝이 없으면 2147483647로 적어 플래너가 그 계획을 피하게 한다. start가 없으면 오류를 낸다. 조인에서는 제약의 조합을 바꿔 가며 `xBestIndex`가 여러 번 불리고, 플래너는 돌려받은 비용을 9주의 `WhereLoop`에 넣어 다른 후보와 비교한다.

실행 때 `OP_VFilter`는 레지스터에 실린 `idxNum`과 인수들을 `xFilter`에 넘긴다. `seriesFilter`는 `idxNum`의 비트를 보고 인수를 start, stop, step으로 풀어 커서를 첫 값에 둔다. 이어서 `xEof`, `xColumn`, `xNext`가 반복된다.

큰 확장도 같은 틀이다. FTS5(`ext/fts5/`)는 전문 검색 색인을 가상 테이블로 내놓고, 색인 자체는 일반 테이블 몇 개에 저장한다. JSON 함수들은 `src/json.c`에 내장돼 있는데, `json_extract` 같은 스칼라 함수는 8주의 함수 표로, `json_each`는 가상 테이블로 등록된다. 이로써 확장점 셋이 모였다. 함수 표(8주), VFS(12주), 가상 테이블(13주). 셋 다 본체를 고치지 않고 함수 포인터 표를 등록하는 방식이다.

## 판서 예제

1. `SELECT value FROM generate_series(1,10,3)`의 프로그램은 14줄이다. 초기화 구간에서 `Integer 7 1`이 `idxNum` 7(비트 1+2+4)을 r[1]에, `Integer 3 2`가 인수 개수 3을 r[2]에 싣고, 인수 1, 10, 3은 r[3..5]에 있다.
2. `VFilter 0 11 1`이 `xFilter`와 `xEof`를 부른다. 루프는 `VColumn 0 0 6`, `ResultRow 6 1`, `VNext 0 8`이다.
3. 결과는 1, 4, 7, 10 네 행이다. 메서드는 `xOpen` 1, `xFilter` 1, `xEof` 5, `xNext` 4, `xColumn` 4로 모두 15번 불린다. `xEof`가 행 수보다 하나 많은 것은 끝을 확인하는 마지막 호출 때문이다.
4. `xBestIndex`: 제약이 start·stop·step이면 `idxNum` 7에 비용 1, start·stop이면 `idxNum` 3에 비용 2이고 둘 다 추정 행 수는 1000이다.

[← 12주차](../week12/session1_theory.md) · [강의계획서](../README.md) · [14주차 →](../week14/session1_theory.md)
