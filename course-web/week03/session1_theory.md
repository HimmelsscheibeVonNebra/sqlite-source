<!-- concept: 쿼리 = SELECT b FROM t WHERE a=2 | 리프 셀 = 08 02 03 00 17 'world' | 결과 = b = 'world' :: 텍스트로 시작한 쿼리는 계층을 내려가 리프 셀의 레코드에 닿고, 거기서 꺼낸 값이 결과 행으로 올라옵니다. -->
# 3주차 · 쿼리 하나의 일생

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `src/shell.c.in`의 `shell_exec`, `src/prepare.c`의 `sqlite3_prepare_v2`·`sqlite3LockAndPrepare`·`sqlite3Prepare`, `src/vdbeapi.c`의 `sqlite3_step`, `src/vdbe.c`의 `sqlite3VdbeExec`(문턱까지), `src/vdbeaux.c`의 serial type 주석

## 학습 목표

- 예시 쿼리 `SELECT b FROM t WHERE a = 2`가 지나는 단계를 텍스트 → 토큰 → 트리 → 바이트코드 → 커서 → 페이지 → 파일 순서로 설명한다.
- prepare와 step의 호출 스택을 함수 이름으로 적는다.
- 테이블 리프 셀의 바이트를 페이로드 길이, rowid, 레코드로 나누어 해독한다.

## 이론 1교시 · 컴파일하고 실행한다

15주 동안 쓰는 예시 쿼리는 `SELECT b FROM t WHERE a = 2`이고, 테이블은 `data/sample.db`의 `CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT)`다. SQLite는 SQL을 바로 실행하지 않고 먼저 바이트코드로 **컴파일**한 뒤 그것을 **실행**한다. 쉘은 특별한 존재가 아니라 공개 API의 사용자다. `shell_exec`가 `sqlite3_prepare_v2`와 `sqlite3_step`을 부른다.

컴파일 쪽 호출은 `sqlite3_prepare_v2` → `sqlite3LockAndPrepare` → `sqlite3Prepare` → `sqlite3RunParser`로 내려간다. `sqlite3Prepare`는 `Parse` 객체를 준비하고 스키마가 메모리에 없으면 읽어 들인다. `sqlite3RunParser`는 토크나이저에서 토큰을 하나씩 받아 파서에 넣고, 파서의 규칙에 붙은 동작이 코드 생성기를 불러 명령어를 발행한다. 문장이 끝나면 `sqlite3FinishCoding`이 프로그램을 마무리한다. 산출물은 `sqlite3_stmt`, 곧 VDBE 프로그램이다.

실행 쪽은 `sqlite3_step` → `sqlite3VdbeExec`다. `EXPLAIN`으로 본 예시 쿼리의 프로그램은 명령어 아홉 개다.

```
0 Init  1 OpenRead  2 Integer  3 SeekRowid  4 Column  5 ResultRow  6 Halt  7 Transaction  8 Goto
```

`OpenRead`가 테이블 t의 루트 페이지(2번)에 커서를 열고, `SeekRowid`가 rowid 2인 행으로 커서를 옮기고, `Column`이 그 행의 컬럼 값을 레지스터에 싣고, `ResultRow`에서 `sqlite3_step`이 `SQLITE_ROW`로 돌아온다. 이 추적 경로가 4~12주의 목차다. 4~8주는 위에서 아래로, 9~12주는 아래에서 위로 같은 길을 다시 걷는다.

## 이론 2교시 · 여정의 끝: 셀과 레코드

커서가 가리키는 곳은 B-Tree 리프 페이지 안의 **셀**이다. 테이블 리프 셀은 varint 두 개로 시작한다. 첫째는 페이로드의 바이트 수, 둘째는 rowid다. 그 뒤에 페이로드, 곧 **레코드**가 온다.

레코드는 헤더와 본문으로 나뉜다. 헤더는 헤더 자신의 길이를 적은 varint로 시작하고, 이어서 컬럼마다 serial type을 varint로 적는다. 본문에는 값들이 같은 순서로 붙는다. `src/vdbeaux.c` 주석의 표는 다음과 같다.

| serial type | 본문 바이트 수 | 뜻 |
|---|---|---|
| 0 | 0 | NULL |
| 1, 2, 3, 4, 5, 6 | 1, 2, 3, 4, 6, 8 | 부호 있는 정수(빅엔디언) |
| 7 | 8 | IEEE 부동소수점 |
| 8, 9 | 0 | 정수 상수 0, 1 |
| N≥12 짝수 | (N−12)/2 | BLOB |
| N≥13 홀수 | (N−13)/2 | 텍스트 |

10과 11은 예약돼 있다. 값 0과 1은 본문을 쓰지 않고 type만으로 표현한다. `INTEGER PRIMARY KEY` 컬럼은 rowid의 별칭이므로 레코드에는 NULL(type 0)로 적히고, 값은 셀의 rowid에서 읽는다. `OP_Column`이 이 해독을 맡고, 값을 실제로 꺼내는 함수가 `sqlite3VdbeSerialGet`이다.

## 판서 예제

1. `sample.db` 2번 페이지에서 rowid 2의 셀은 `08 02 03 00 17 77 6f 72 6c 64`다. 페이로드 길이 8, rowid 2, 나머지 8바이트가 레코드다.
2. 레코드 `03 00 17 77 6f 72 6c 64`에서 헤더 길이는 3이고 serial type은 0과 23(`0x17`)이다. 23은 홀수이므로 텍스트이고 길이는 (23−13)/2=5다. 본문 5바이트가 `world`다.
3. rowid 3의 셀은 페이로드 길이가 10이고 serial type이 27이다. (27−13)/2=7이므로 7글자 `dbeaver`다.
4. 값 `(NULL, 300, 1, 'ab')`를 레코드로 만들면 `05 00 02 09 11 01 2c 61 62`다. 300은 2바이트 정수(type 2), 1은 type 9로 본문이 없고, `'ab'`는 13+2×2=17(`0x11`)이다.

[← 2주차](../week02/session1_theory.md) · [강의계획서](../README.md) · [4주차 →](../week04/session1_theory.md)
