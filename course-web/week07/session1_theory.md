<!-- concept: 프로그램 = Init … SeekRowid, Column | 실행 = switch(pOp->opcode) 9단계 | 결과 = r[2]='world', SQLITE_ROW :: VDBE는 명령어를 하나씩 꺼내 switch의 해당 case를 실행하고 레지스터와 커서를 바꿉니다. -->
# 7주차 · VDBE: 바이트코드 가상머신

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `src/vdbe.c`의 `sqlite3VdbeExec`와 `OP_Init`·`OP_Transaction`·`OP_OpenRead`·`OP_Integer`·`OP_SeekRowid`·`OP_Column`·`OP_ResultRow`·`OP_Next`·`OP_Halt` case, `src/vdbe.h`의 `VdbeOp`, `src/vdbeInt.h`의 `Mem`·`VdbeCursor`, ★`opcodes.h`

## 학습 목표

- `VdbeOp`의 opcode와 P1~P5, 레지스터(`Mem`), 커서의 역할을 구별한다.
- 예시 쿼리의 프로그램을 명령어 단위로 실행하며 pc와 레지스터의 변화를 추적한다.
- `SQLITE_ROW`로 나갔다가 다음 `sqlite3_step`에서 이어 실행되는 구조를 설명한다.

## 이론 1교시 · 레지스터 머신의 부품

SQLite가 SQL을 바로 해석하지 않고 바이트코드를 거치는 까닭은 컴파일과 실행을 나누기 위해서다. 준비된 문장은 값만 바꿔 여러 번 실행할 수 있고, `EXPLAIN`으로 계획을 눈으로 볼 수 있다. VDBE는 **레지스터 기반** 가상머신이다. 스택에 넣고 빼는 대신 번호가 붙은 레지스터에 값을 싣는다.

프로그램은 `VdbeOp`의 배열이다. 명령어 하나는 `opcode`와 정수 피연산자 `p1`, `p2`, `p3`, 포인터나 문자열을 담는 `p4`, 플래그 `p5`로 이루어진다. 각 피연산자의 뜻은 명령어마다 다르지만 관례가 있다. 점프하는 명령어의 목적지는 P2다. 레지스터 하나는 `Mem` 구조체이고 `MEM_Null`, `MEM_Int`, `MEM_Real`, `MEM_Str`, `MEM_Blob` 같은 플래그가 지금 담긴 값의 종류를 말해 준다. 커서(`VdbeCursor`)는 B-Tree의 한 위치를 가리키며, VDBE가 아래 계층으로 내려가는 유일한 문이다.

opcode 번호는 `opcodes.h`에 있다. 이 파일은 `tool/mkopcodeh.tcl`이 `vdbe.c`의 `case OP_...:` 줄과 그 위의 주석을 읽어 만드는 생성물이다. 그래서 명령어를 추가하려면 `vdbe.c`에 case를 쓰면 된다. `EXPLAIN` 출력의 주석(`r[2]= cursor 0 column 1` 같은)도 case 위 주석의 `Synopsis:` 줄에서 온다.

## 이론 2교시 · `sqlite3VdbeExec`의 큰 switch

`sqlite3VdbeExec`의 뼈대는 반복문 하나와 `switch( pOp->opcode )`다. case 하나가 명령어 하나다. 기본은 다음 명령어로 넘어가고, 점프 명령어만 `pOp`를 P2 위치로 옮긴다. 예시 쿼리에 나오는 명령어의 뜻은 이렇다.

| 명령어 | 하는 일 |
|---|---|
| `Init 0 P2` | P2로 뛴다. 초기화 구간이 프로그램 끝에 있기 때문이다 |
| `Transaction` | 읽기(또는 쓰기) 트랜잭션을 시작하고 스키마 쿠키를 확인한다 |
| `Goto 0 P2` | P2로 뛴다 |
| `OpenRead P1 P2` | 루트 페이지가 P2인 B-Tree에 읽기 커서 P1을 연다 |
| `Integer P1 P2` | r[P2] = P1 |
| `SeekRowid P1 P2 P3` | 커서 P1을 rowid가 r[P3]인 행으로 옮긴다. 없으면 P2로 |
| `Column P1 P2 P3` | r[P3] = 커서 P1이 가리키는 행의 P2번 컬럼 |
| `ResultRow P1 P2` | r[P1]부터 P2개를 결과 행으로 내놓는다 |
| `Rewind P1 P2` / `Next P1 P2` | 첫 행으로(비었으면 P2로) / 다음 행이 있으면 P2로 |
| `Ne P1 P2 P3` | r[P3] ≠ r[P1]이면 P2로 |
| `Halt` | 실행을 끝낸다 |

`ResultRow`에서 `sqlite3VdbeExec`는 현재 위치를 저장하고 `SQLITE_ROW`를 돌려준다. 사용 코드는 `sqlite3_column_text` 등으로 결과 레지스터를 읽는다. 다음 `sqlite3_step`은 저장한 위치의 다음 명령어부터 이어 실행한다. `Halt`에 닿으면 `SQLITE_DONE`이다. `sqlite3_reset`은 프로그램을 처음 상태로 되돌려 다시 실행할 수 있게 하고, `sqlite3_finalize`는 `sqlite3VdbeFinalize`를 거쳐 문장을 없앤다.

## 판서 예제

1. `SELECT b FROM t WHERE a = 2`는 주소 0 → 7 → 8 → 1 → 2 → 3 → 4 → 5 → 6 순서로 9개 명령어를 실행한다. 5단계 `Integer` 뒤 r[1]=2, 7단계 `Column` 뒤 r[2]='world'다.
2. 같은 프로그램에서 찾는 값을 9로 바꾸면 `SeekRowid`가 6번 `Halt`로 뛰어 7개 명령어만 실행하고 행이 없다.
3. `SELECT name FROM u WHERE tid = 2`(전체 스캔)는 18개 명령어를 실행한다. 세 행에 대해 `Column`, `Ne`가 한 번씩 돌고, 둘째 행에서만 `Ne`가 뛰지 않아 `Column 0 1 3`과 `ResultRow`가 실행된다.
4. 행이 3개인 테이블에서 한 행을 얻는 데 `SeekRowid` 경로는 `Column`을 1번, 스캔 경로는 4번 실행한다. 어느 경로의 프로그램을 만들지는 9주의 플래너가 정한다.

[← 6주차](../week06/session1_theory.md) · [강의계획서](../README.md) · [8주차 →](../week08/session1_theory.md)
