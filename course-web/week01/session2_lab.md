# 1주차 실습 · 코드 읽기 방법론, SQLite 개요, 빌드

실습 2시간 · [이론 교안](session1_theory.md)

## 따라 하기 · 30분

`main.mk`에서 `parse.c:`, `parse.h:`, `keywordhash.h:`, `opcodes.h:` 규칙을 찾아 각 목표의 입력을 종이에 적는다. 그다음 위의 실행 버튼으로 `lab.py`를 돌려 전체 빌드 순서와 "고친 파일 → 다시 만들어지는 목표" 표를 확인한다. `lab.py`는 make의 동작을 줄인 모형이다. 시간 도장 대신 "고친 파일에 기대는 목표는 모두 낡았다"는 규칙만 쓴다.

```sh
python3 lab.py
```

## 개인 과제 · 70분

1. 표를 찍는 목록에 `src/shell.c.in`, `tool/lempar.c`, `tool/mkopcodeh.tcl`을 추가해 실행하고, 다시 만들어지는 목표의 수와 순서를 기록한다. 실행 전에 손으로 먼저 예상한다.
2. `RULES`에 `opcodes.c`(입력: `opcodes.h`)를 추가하고 `sqlite3.c`의 입력에도 넣는다. `src/parse.y`를 고쳤을 때 목표가 몇 개로 늘어나는지 기록하고, 그에 맞게 둘째 `assert`의 기대 목록을 고친다.
3. `RULES`의 `sqlite3.c` 입력에서 `keywordhash.h`를 지우면 어떤 `assert`가 실패하는지, 그리고 실제 빌드에서 이런 누락이 어떤 문제를 일으킬지 두 문장으로 적는다.

## 풀이와 정리 · 20분

`src/shell.c.in`을 고치면 `sqlite3` 하나만, `tool/lempar.c`를 고치면 `parse.c`, `parse.h`, `opcodes.h`, `sqlite3.c`, `sqlite3`의 다섯 목표가, `tool/mkopcodeh.tcl`을 고치면 `opcodes.h`, `sqlite3.c`, `sqlite3`의 세 목표가 다시 만들어진다. 기본 출력의 `tool/lemon.c` 줄은 여섯 목표다. `opcodes.c`를 추가하면 `src/parse.y`의 결과는 여섯 목표가 된다. `keywordhash.h` 의존을 지우면 `tool/mkkeywordhash.c`를 고쳐도 `sqlite3.c`가 다시 만들어지지 않아 셋째 `assert`가 실패한다. 실제 빌드라면 키워드 표를 고쳤는데도 옛 표가 든 바이너리가 남는다.

## 제출물

과제 1~3의 예상과 실행 결과를 나란히 적은 표, 그리고 `main.mk`에서 찾은 규칙 네 줄을 제출한다.

[강의계획서](../README.md)
