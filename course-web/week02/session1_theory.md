<!-- concept: 정수 값 = 300 | 7비트씩 끊기 = 0000010 0101100 | varint = 0x82 0x2C (2바이트) :: 값을 7비트씩 끊고 마지막 바이트만 최상위 비트를 0으로 두면 여러 계층이 함께 쓰는 varint가 됩니다. -->
# 2주차 · 코드베이스 지도: 공개 API와 8계층

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `sqlite3.h`(공개 API 선언), `src/sqliteInt.h`(내부 선언), `src/main.c`의 `sqlite3_open_v2`·`openDatabase`, `src/util.c`의 varint 함수

## 학습 목표

- 공개 API의 수명주기(open → prepare → step → column → finalize → close)를 호출 순서로 설명한다.
- 여덟 계층과 각 계층의 대표 파일을 짝짓는다.
- 여러 계층이 공유하는 내부 유틸리티의 예로 varint를 인코딩하고 해독한다.

## 이론 1교시 · 바깥의 계약 `sqlite3.h`

`sqlite3.h` 한 파일이 SQLite와 바깥세상 사이의 계약이다. 사용 코드는 `sqlite3`(연결), `sqlite3_stmt`(준비된 문장), `sqlite3_value`, `sqlite3_context` 같은 타입을 포인터로만 다루고 내부를 보지 못한다. 구조체 정의를 숨겨 두었기 때문에 내부 구조가 바뀌어도 사용 코드는 그대로 돈다.

핵심 흐름은 여섯 단계다. `sqlite3_open_v2`로 연결을 열고, `sqlite3_prepare_v2`로 SQL 텍스트를 준비된 문장으로 컴파일하고, `sqlite3_step`을 반복해 한 행씩 받는다. `sqlite3_step`은 행이 있으면 `SQLITE_ROW`(100), 끝나면 `SQLITE_DONE`(101)을 돌려준다. 행이 있는 동안 `sqlite3_column_text` 같은 함수로 값을 읽고, `sqlite3_finalize`로 문장을 없애고 `sqlite3_close`로 연결을 닫는다. `sqlite3_exec`는 이 과정을 한 번에 감싼 편의 함수다.

| 계층 | 대표 파일 |
|---|---|
| ① Interface | `main.c`, `legacy.c`, `vdbeapi.c` |
| ② Tokenizer | `tokenize.c`, ★`keywordhash.h` |
| ③ Parser | `parse.y`, ★`parse.c` |
| ④ Code Generator | `build.c`, `resolve.c`, `expr.c`, `select.c`, `where.c` |
| ⑤ VDBE | `vdbe.c`, `vdbeaux.c`, `vdbemem.c` |
| ⑥ B-Tree | `btree.c`, `btreeInt.h` |
| ⑦ Pager | `pager.c`, `wal.c`, `pcache.c`, `pcache1.c` |
| ⑧ OS Interface | `os.c`, `os_unix.c`, `os_win.c` |

위 계층은 아래 계층을 부르지만 아래 계층은 위를 모른다. `sqlite3_open_v2`가 부르는 `openDatabase`만 따라가도 연결 객체 할당, VFS 선택, B-Tree 열기, 내장 함수 등록이 차례로 나온다. 열기만 해도 여러 계층을 지난다.

## 이론 2교시 · 안쪽의 계약 `sqliteInt.h`와 공용 유틸리티

`sqliteInt.h`는 모든 계층이 포함하는 내부 헤더다. 연결을 나타내는 `struct sqlite3`, 컴파일 중 상태를 담는 `Parse`, 스키마를 담는 `Table`과 `Index`, 구문 트리를 이루는 `Expr`과 `Select`가 여기에 선언돼 있다. `Vdbe`의 정의는 `vdbeInt.h`에 있다. 읽을 때는 필드를 모두 외우지 말고 "이 구조체를 누가 만들고 누가 읽는가"를 먼저 본다. `ALWAYS()`·`NEVER()`·`testcase()` 같은 매크로도 여기에 있으며 14주에 다시 다룬다.

공용 유틸리티의 예가 varint다. `src/util.c`의 `sqlite3PutVarint`와 `sqlite3GetVarint`는 64비트 정수를 1~9바이트로 적는다. `btreeInt.h` 머리 주석의 규칙은 이렇다. 앞의 8바이트까지는 바이트마다 하위 7비트만 값으로 쓰고, 최상위 비트가 1이면 다음 바이트가 이어진다. 높은 자리가 먼저 온다. 9번째 바이트에 이르면 8비트를 모두 값으로 쓴다. 그래서 9바이트로 64비트 전체를 담는다. 작은 수는 1바이트로 끝나므로 rowid나 길이처럼 대개 작은 값을 싸게 적을 수 있다. varint는 B-Tree 셀의 머리(⑥)와 레코드의 머리(⑤)에서 함께 쓰이며 3주와 10주에 다시 나온다.

## 판서 예제

1. 127은 7비트에 들어가므로 `7f` 한 바이트다. 128은 `81 00` 두 바이트다. 첫 바이트의 하위 7비트 1과 둘째 바이트의 7비트 0을 이으면 1×128+0=128이다.
2. 300은 이진수로 `10 0101100`이다. 7비트씩 끊으면 `0000010`과 `0101100`이고, 앞 바이트에 계속 비트를 붙여 `82 2c`가 된다.
3. `81 91 d1 ac 78`은 `0x12345678`(305419896)이다. `btreeInt.h` 주석의 예와 같다.
4. 2^56−1은 8바이트 `ff ff ff ff ff ff ff 7f`이고, 2^56은 9바이트 `80 c0 80 80 80 80 80 80 00`이다. 2^64−1은 `ff`가 아홉 개다.

[← 1주차](../week01/session1_theory.md) · [강의계획서](../README.md) · [3주차 →](../week03/session1_theory.md)
