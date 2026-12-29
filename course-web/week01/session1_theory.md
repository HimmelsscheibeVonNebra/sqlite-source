<!-- concept: 고친 원본 = src/parse.y | 생성 도구 = lemon → parse.c, parse.h | 다시 빌드 = 목표 5개가 새로 만들어짐 :: 원본을 고치면 생성 도구가 생성물을 다시 만들고, 그 생성물에 기대는 목표가 차례로 다시 빌드됩니다. -->
# 1주차 · 코드 읽기 방법론, SQLite 개요, 빌드

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — 저장소 전체의 디렉터리 구성(`src/`, `ext/`, `tool/`, `test/`, `doc/`), `main.mk`의 생성 규칙, `tool/lemon.c`·`tool/mkkeywordhash.c`의 머리 주석

## 학습 목표

- 큰 코드베이스를 지도 → 진입점 → 계층 → 변경의 네 단계로 읽는 방법을 설명한다.
- SQLite 소스 트리에서 사람이 쓴 원본과 빌드 때 만들어지는 생성물을 구별한다.
- 원본 파일 하나를 고쳤을 때 다시 만들어지는 목표를 의존 관계에서 계산한다.

## 이론 1교시 · 큰 코드를 읽는 네 단계

이 과목은 SQLite 3.54.1(태그 `version-3.54.1`)의 소스를 15주 동안 한 바퀴 읽는다. 큰 코드는 첫 파일의 첫 줄부터 읽지 않는다. 먼저 **지도**를 그린다. 디렉터리와 파일, 규모를 보고 전체 모양을 잡는다. 다음으로 **진입점**을 찾는다. 코드는 누군가 부르는 곳에서 시작하므로 `main()`과 공개 API가 출발점이다. 세 번째로 **계층**을 나눈다. SQLite는 인터페이스, 토크나이저, 파서, 코드 생성기, VDBE, B-Tree, Pager, OS 인터페이스의 여덟 계층이 파일 단위로 뚜렷하게 나뉘어 있다. 마지막으로 작은 **변경**을 해 본다. 고쳐서 예상대로 움직이면 이해한 것이다.

SQLite가 읽기 교재로 알맞은 이유는 네 가지다. C 한 언어로 쓰였고, 외부 라이브러리에 기대지 않으며, 구조와 파일 포맷을 설명하는 공식 문서가 있고, 테스트가 방대하다. 수업 자료의 실측값으로 `src/`는 150개 파일에 약 22만 3천 줄이고 `test/`에는 `.test` 파일이 1,199개 있다. 원본 저장소는 Fossil로 관리되며 수업에서는 GitHub 미러의 분리 소스 트리를 쓴다.

모든 파일을 같은 깊이로 읽지는 않는다. `vdbe.c`나 `btree.c`는 정독하고, `os_win.c`처럼 지금 쓰지 않는 플랫폼 코드는 훑는다. 읽기 전에 "prepare는 뮤텍스를 잡을 것이다" 같은 가설을 세우고 코드에서 확인하는 습관을 들인다. SQLite의 파일 머리 주석은 그 자체가 설계 문서이므로 주석부터 읽는다.

## 이론 2교시 · 원본과 생성물, 빌드 파이프라인

SQLite 소스의 일부는 사람이 쓰지 않고 빌드 때 만들어진다. 이 과목에서는 생성물에 ★ 표시를 붙인다.

| 생성 도구 | 입력 | 생성물(★) |
|---|---|---|
| `lemon` (`tool/lemon.c`를 컴파일) | `src/parse.y`, 틀 파일 `tool/lempar.c` | `parse.c`, `parse.h` |
| `mkkeywordhash` (`tool/mkkeywordhash.c`) | 도구 안의 키워드 표 | `keywordhash.h` |
| `tool/mkopcodeh.tcl` | `parse.h`, `src/vdbe.c` | `opcodes.h` |
| `tool/mksqlite3c.tcl` | 소스 전체 | `sqlite3.c` (amalgamation) |

수업 자료의 실측값으로 `parse.y`는 2,173줄이고 거기서 나온 `parse.c`는 6,338줄, 모든 소스를 이어 붙인 `sqlite3.c`는 271,131줄이다. 규칙은 하나다. **생성물은 손으로 고치지 않는다.** 고쳐도 다음 빌드에서 원본으로부터 다시 만들어져 사라진다. 고칠 곳은 `parse.y`나 도구의 표 같은 원본이다. 4주와 5주의 변경 시연이 이 원리를 쓴다.

수업용 바이너리는 `./configure && make`로 만들고 `./sqlite3 --version`이 `3.54.1`을 찍는지 확인한다. 디버그 빌드에서는 `SQLITE_DEBUG`(assert 활성화)와 `SQLITE_ENABLE_EXPLAIN_COMMENTS`(EXPLAIN 출력에 주석)를 켠다. 탐색에는 `git grep`과 ctags 같은 도구를 쓰되, 도구는 "이 함수를 누가 부르는가" 같은 질문에 답하는 보조 수단이다.

## 판서 예제

1. `src/parse.y`를 고치면 `parse.c`, `parse.h`, `opcodes.h`, `sqlite3.c`, `sqlite3`의 다섯 목표가 이 순서로 다시 만들어진다. `opcodes.h`가 끼는 이유는 `mkopcodeh.tcl`이 `parse.h`의 토큰 번호를 읽기 때문이다.
2. `tool/mkkeywordhash.c`를 고치면 `mkkeywordhash`, `keywordhash.h`, `sqlite3.c`, `sqlite3`의 네 목표가 다시 만들어진다. 파서 쪽 생성물은 그대로다.
3. `src/tokenize.c`만 고치면 생성 도구는 돌지 않고 `sqlite3.c`와 `sqlite3` 두 목표만 다시 만들어진다.
4. `parse.c`를 손으로 고친 뒤 `parse.y`를 고쳐 빌드하면 `parse.c`는 lemon이 만든 내용으로 돌아간다.

[강의계획서](../README.md) · [2주차 →](../week02/session1_theory.md)
