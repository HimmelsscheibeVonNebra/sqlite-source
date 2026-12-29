# SQLite 소스 분석

## 교재와 구성

교재는 SQLite 3.54.1(태그 `version-3.54.1`)의 소스 트리 자체다. `src/`의 C 파일과 머리 주석, `src/btreeInt.h`의 파일 포맷 설명, `src/wal.c`·`src/os_unix.c`의 설계 주석, 그리고 공식 문서(구조, 파일 포맷, 테스트)를 읽는다. 파일 이름과 함수 이름은 모두 이 버전 기준이며 줄 번호는 쓰지 않는다.

15주는 하나의 이야기다. 예시 쿼리 `SELECT b FROM t WHERE a = 2` 한 줄이 여덟 계층을 지나 디스크의 바이트가 되고 돌아오는 길을 따라간다. 1~3주에 읽는 방법과 지도, 전체 경로를 잡고, 4~8주에 위에서 아래로(토크나이저 → 파서 → 코드 생성 → VDBE) 내려가며 SQL 텍스트가 바이트코드가 되는 과정을 본다. 9~12주에는 방향을 바꿔 플래너, B-Tree, Pager, VFS에서 디스크의 사정이 위 계층의 결정을 어떻게 만드는지 본다. 13~15주는 확장점과 테스트, 종합이다.

실습은 브라우저에서 실행되는 파이썬 모형으로 한다. 토크나이저, 파서, 바이트코드 인터프리터, varint와 레코드, B-Tree 페이지, 저널과 WAL, 잠금, 페이지 캐시를 수십 줄의 모형으로 만들어 추적하고, 가능한 곳에서는 실제 SQLite 3.54.1의 `EXPLAIN` 출력이나 `data/sample.db`의 바이트와 대조한다. 포털의 컴파일러, 파일 구조, 데이터베이스체제 과목과 내용이 이어진다.

## 강의계획

- 선수 지식 — C 언어(포인터, 구조체, 함수 포인터), SQL 기초, 자료구조(트리, 해시)
- 수업 구성 — 15주, 주당 이론 2시간과 실습 2시간
- 학습 목표 — SQL 한 문장이 토큰, 트리, 바이트코드, 페이지, 파일 입출력으로 바뀌는 경로를 소스의 함수 이름으로 추적하고, 파일 포맷과 트랜잭션 동작을 바이트와 단계 수준에서 설명하며, 같은 읽기 방법을 다른 코드베이스에 적용한다.
- 평가 초안 — 주차 실습 40%, 중간고사(8주, 1~7주와 함수 호출 경로) 25%, 기말 평가(전 주차, 경로 추적·EXPLAIN 읽기·확장점 설계) 35%

| 주차 | 주제 | 범위 | 이론 | 실습·평가 |
|---|---|---|---|---|
| 1 | [코드 읽기 방법론, SQLite 개요, 빌드](week01/session1_theory.md) · [실습](week01/session2_lab.md) | 저장소 전체, `main.mk`, `tool/` | 읽기의 네 단계, 원본과 생성물, 빌드 파이프라인 | 고친 파일에서 다시 만들어지는 목표를 의존 관계로 계산한다 |
| 2 | [코드베이스 지도: 공개 API와 8계층](week02/session1_theory.md) · [실습](week02/session2_lab.md) | `sqlite3.h`, `sqliteInt.h`, `main.c`, `util.c` | API 수명주기, 여덟 계층, 내부 헤더와 공용 유틸리티 | varint를 인코딩·해독하고 길이 경계를 확인한다 |
| 3 | [쿼리 하나의 일생](week03/session1_theory.md) · [실습](week03/session2_lab.md) | `shell.c.in`, `prepare.c`, `vdbeapi.c`, `vdbeaux.c` | prepare와 step의 호출 경로, 셀과 레코드 포맷 | `sample.db`의 리프 셀 바이트에서 레코드를 해독한다 |
| 4 | [토크나이저](week04/session1_theory.md) · [실습](week04/session2_lab.md) | `tokenize.c`, `mkkeywordhash.c`, ★`keywordhash.h` | 문자 분류표와 switch, 키워드 완전 해시 | SQL 한 문장을 토큰으로 자르고 종류를 판정한다 |
| 5 | [파서와 Lemon](week05/session1_theory.md) · [실습](week05/session2_lab.md) | `parse.y`, ★`parse.c`, `lemon.c`, `lempar.c` | LALR(1), 규칙과 동작, `Select`·`Expr` 트리 | 재귀 하강 파서로 SELECT 문의 트리를 만든다 |
| 6 | [코드 생성: 이름 해석과 표현식](week06/session1_theory.md) · [실습](week06/session2_lab.md) | `build.c`, `resolve.c`, `select.c`, `expr.c` | 스키마 로드, 이름 해석, 식의 코드화와 레이블 | 트리에서 명령어를 발행해 실제 EXPLAIN 출력과 비교한다 |
| 7 | [VDBE: 바이트코드 가상머신](week07/session1_theory.md) · [실습](week07/session2_lab.md) | `vdbe.c`, `vdbe.h`, `vdbeInt.h`, ★`opcodes.h` | 레지스터 머신, 명령어와 커서, 실행 루프 | 바이트코드 프로그램을 실행하며 명령어를 추적한다 |
| 8 | [중간 정리와 첫 변경: SQL 함수 추가](week08/session1_theory.md) · [실습](week08/session2_lab.md) | 4~7주 복습, `func.c`, `callback.c` | 네 번의 변환 복습, 함수 표와 호출 경로 | 함수 등록·찾기 규칙을 모형으로 확인한다 · 중간고사 |
| 9 | [쿼리 플래너와 비용 모델](week09/session1_theory.md) · [실습](week09/session2_lab.md) | `where.c`, `whereInt.h`, `util.c`의 LogEst | 후보 루프, LogEst, 비용 식, EXPLAIN QUERY PLAN | 전체 스캔과 인덱스 탐색의 비용을 비교한다 |
| 10 | [B-Tree와 파일 포맷](week10/session1_theory.md) · [실습](week10/session2_lab.md) | `btree.c`, `btreeInt.h` | 파일 헤더, 페이지 구조, 탐색과 분할 | 리프 페이지에 셀을 넣고 분할을 추적한다 |
| 11 | [Pager, 저널, WAL, 트랜잭션](week11/session1_theory.md) · [실습](week11/session2_lab.md) | `pager.c`, `wal.c`, `pcache.c`, `pcache1.c` | 읽기·쓰기·커밋 경로, 롤백 저널, WAL과 체크포인트 | 크래시 시점별 복구 결과와 읽기 스냅샷을 확인한다 |
| 12 | [OS 인터페이스와 VFS](week12/session1_theory.md) · [실습](week12/session2_lab.md) | `os.c`, `os_unix.c`, `os.h`, `vfstrace.c` | 함수 포인터 표 두 개, 다섯 잠금 상태, shim | 바이트 영역 잠금으로 다섯 상태의 전이를 추적한다 |
| 13 | [확장: 가상 테이블, FTS5, JSON](week13/session1_theory.md) · [실습](week13/session2_lab.md) | `vtab.c`, `series.c`, `ext/fts5/`, `json.c` | `sqlite3_module`, xBestIndex 협상, OP_V* 실행 | generate_series를 메서드 표로 구현해 호출을 센다 |
| 14 | [코드는 역사다: 테스트 전략과 커밋 읽기](week14/session1_theory.md) · [실습](week14/session2_lab.md) | `test/select1.test`, `sqliteInt.h`, `btree.c`, `vacuum.c` | 테스트 하네스, 불변식, 프리리스트와 VACUUM, 역추적 | 무작위 연산과 불변식 검사로 프리리스트 회계를 검증한다 |
| 15 | [종합: 세 번의 변경, 그리고 다른 코드베이스](week15/session1_theory.md) · [실습](week15/session2_lab.md) | 전 주차 복습, `pcache.c`, `pcache1.c` | 쿼리의 일생 완성판, 확장점의 공통 구조, 방법의 이식 | 문장이 페이지 요청과 파일 입출력이 되는 수를 센다 · 기말 평가 |

## 기말 평가

전 주차를 범위로 한다. 예시 쿼리와 비슷한 문장 하나에 대해 계층별 함수 이름으로 경로를 적는 문제, 주어진 `EXPLAIN` 출력을 읽고 결과와 실행 명령어 수를 구하는 문제, 작은 기능을 어느 확장점(함수 표, VFS, 가상 테이블)에 어떻게 더할지 설계하는 문제로 이루어진다. 보고서형으로 치를 때는 15주 실습의 "다른 코드베이스 네 단계 계획"을 확장해 제출한다.
