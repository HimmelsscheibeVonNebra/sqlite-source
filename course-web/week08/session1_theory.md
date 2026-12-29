<!-- concept: 호출 = max(3, abs(-9), length(s)) | 찾기 = 이름 + 인수 개수 → FuncDef | 실행 = OP_Function → 9 :: 함수 호출은 해석 단계에서 이름과 인수 개수로 FuncDef를 고르고 실행 단계에서 OP_Function이 구현을 부릅니다. -->
# 8주차 · 중간 정리와 첫 변경: SQL 함수 추가

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — 4~7주 복습; `src/func.c`의 `aBuiltinFunc[]`·`FUNCTION()` 매크로·`absFunc`, `src/callback.c`의 `sqlite3FindFunction`·`matchQuality`, `src/resolve.c`의 함수 해석, `src/main.c`의 `sqlite3_create_function_v2`, `src/vdbe.c`의 `OP_Function`

## 학습 목표

- 텍스트 → 토큰 → 트리 → 명령어 → 실행의 네 번의 변환을 예시 쿼리로 다시 설명한다.
- 함수 호출 하나가 파서, 이름 해석, 코드 생성, 실행의 네 계층에서 각각 무엇이 되는지 추적한다.
- 이름과 인수 개수로 `FuncDef`가 골라지는 규칙을 적용한다.

## 이론 1교시 · 네 번의 변환 다시 보기

4~7주를 한 줄로 줄이면 이렇다. `tokenize.c`가 28글자를 토큰 9개로 자르고, `parse.y`의 규칙이 토큰을 `Select` 트리로 묶고, `resolve.c`와 `expr.c`가 이름에 번호를 붙여 명령어를 발행하고, `vdbe.c`가 그 명령어 9개를 실행한다. 계층마다 입력과 출력의 **모양**이 다르다. 문자열, (종류, 위치, 길이), 구조체의 트리, (opcode, P1, P2, P3)의 배열, 그리고 레지스터의 값이다.

확인 문제를 세 개 풀어 본다. 첫째, `TK_SELECT`라는 번호는 어느 파일에서 정해지는가. 답은 `parse.y`에서 lemon이 만드는 `parse.h`다. 둘째, `SELECT nosuch FROM t`는 어느 단계에서 거절되는가. 파서가 아니라 이름 해석이다. 셋째, `EXPLAIN` 출력에서 `Integer`가 `Transaction` 뒤에 있는데 왜 먼저 실행된 것처럼 동작하는가. `Init`이 프로그램 끝의 초기화 구간으로 먼저 뛰고 `Goto`로 돌아오기 때문이다.

중간고사 범위는 1~7주와 오늘의 함수 호출 경로다. 문제 형식은 경로 추적(함수 이름으로 호출 순서 적기)과 `EXPLAIN` 출력 읽기다.

## 이론 2교시 · 확장점: 함수 표

이 구조가 열어 둔 가장 쉬운 **확장점**이 SQL 함수다. 내장 함수는 `src/func.c`의 `aBuiltinFunc[]` 배열에 `FUNCTION(abs, 1, 0, 0, absFunc)` 같은 매크로 한 줄로 등록돼 있다. 한 줄이 `FuncDef` 구조체 하나가 된다. 핵심 필드는 이름, 인수 개수 `nArg`, 구현 함수 포인터다. 구현 함수는 `(sqlite3_context*, int argc, sqlite3_value **argv)`를 받고 `sqlite3_result_int64`나 `sqlite3_result_text` 같은 함수로 결과를 돌려준다.

`SELECT upper(b) FROM t WHERE a = 2`를 따라가면 네 계층을 다시 지난다. 파서는 함수 호출을 `TK_FUNCTION` 노드로 만든다. 이름 해석 단계에서 `sqlite3FindFunction`이 이름과 인수 개수로 `FuncDef`를 찾는다. 후보마다 `matchQuality`가 점수를 매긴다. `nArg`가 정확히 같으면 높은 점수, 개수 무관으로 등록된 함수면 낮은 점수, 맞지 않으면 0이다. 내장 표에서는 −3(1개 이상)과 −4(2개 이상)라는 특수한 `nArg`도 쓴다. 이름은 있는데 개수가 안 맞으면 `wrong number of arguments to function abs()`, 이름 자체가 없으면 `no such function` 오류다. 코드 생성 단계는 인수를 레지스터에 싣고 `OP_Function`을 낸다. `EXPLAIN`으로 보면 `Function 0 3 2 upper(1)`처럼 P4에 함수가 적혀 있다. 실행 단계에서 `OP_Function`이 구현을 부른다.

사용자가 `sqlite3_create_function_v2`로 등록한 함수도 같은 `FuncDef`가 되어 같은 경로를 탄다. `sqlite3FindFunction`은 연결에 등록된 함수를 먼저 보고, 맞는 것이 없을 때 내장 표를 본다. 변경 3호는 `func.c`에 `helloFunc`와 `FUNCTION(hello, ...)` 한 줄을 더하는 것이다. 토크나이저와 문법은 건드리지 않는다. `max`는 인수가 하나면 집계 함수, 둘 이상이면 스칼라 함수인데, 이 구별도 `nArg`가 다른 두 등록으로 이루어진다. 4~8주가 위에서 아래로 내려온 길이었다면 9주부터는 방향을 바꿔 아래 계층의 사정을 본다.

## 판서 예제

1. `abs`는 `nArg=1`로 등록돼 있다. `abs(x)`는 점수 4로 찾아지고, `abs(1, 2)`는 `wrong number of arguments to function abs()`가 된다.
2. `max(3, 9, 6)`은 `nArg=-3`인 스칼라 `max`가 점수 1로 골라진다. `max(x)`는 `nArg=1`인 집계 함수가 점수 4로 이긴다. `max()`는 맞는 것이 없다.
3. `upper(hello('world'))`는 안쪽부터 실행되어 `hello`가 `'world'`를, `upper`가 `'WORLD'`를 돌려준다.
4. `max(3, abs(-9), length('sqlite'))`는 인수가 9와 6으로 먼저 계산된 뒤 `max(3, 9, 6)` = 9가 된다.

[← 7주차](../week07/session1_theory.md) · [강의계획서](../README.md) · [9주차 →](../week09/session1_theory.md)
