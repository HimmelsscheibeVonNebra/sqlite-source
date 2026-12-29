<!-- concept: 입력 = SELECT b FROM t WHERE a=2; | 처리 = aiClass[] 분류 + switch | 토큰 = 16개(공백 7), 파서로 9개 :: 문자 하나를 분류표로 종류로 바꾸고 switch의 갈래에서 토큰의 길이와 종류를 정합니다. -->
# 4주차 · 토크나이저

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `src/tokenize.c`의 `aiClass[]`, `CC_*` 상수, `sqlite3GetToken`, `sqlite3RunParser`; `tool/mkkeywordhash.c`와 ★`keywordhash.h`의 `keywordCode`; ★`parse.h`의 `TK_*` 상수

## 학습 목표

- `sqlite3GetToken`이 문자 분류표와 switch로 토큰의 길이와 종류를 정하는 과정을 추적한다.
- 식별자와 키워드가 갈리는 지점과 완전 해시의 역할을 설명한다.
- 토크나이저가 넘기는 토큰과 `sqlite3RunParser`가 걸러 내는 토큰을 구별한다.

## 이론 1교시 · 분류표 하나와 switch 하나

토크나이저는 문자열을 **토큰**으로 자른다. 뜻은 따지지 않는다. `SELECT`가 올 자리인지, `t`라는 테이블이 있는지는 모른다. 컴파일러 과목에서 배우는 어휘 분석기와 역할이 같다. 다만 SQLite의 토크나이저는 생성기를 쓰지 않고 손으로 쓴 함수 하나다.

`sqlite3GetToken(z, &tokenType)`은 `z`가 가리키는 곳에서 시작하는 토큰 하나의 **길이**를 돌려주고 종류를 `tokenType`에 적는다. 글자를 복사하지 않는다. 토큰을 나타내는 `Token` 구조체도 시작 포인터 `z`와 길이 `n`뿐이며, 주석이 밝히듯 NUL로 끝나지 않는다. 원문 SQL 문자열을 그대로 가리키므로 할당이 없다.

첫 글자는 256칸짜리 표 `aiClass[]`로 종류가 정해진다. `CC_SPACE`, `CC_DIGIT`, `CC_QUOTE`, `CC_MINUS`, `CC_LT`, `CC_EQ`, `CC_KYWD`(영문자와 `_`) 등이다. 이어서 `switch( aiClass[*z] )`의 갈래가 나머지를 처리한다. 공백 갈래는 공백이 끝날 때까지 읽어 `TK_SPACE`를, `-` 갈래는 뒤에 `-`가 또 오면 줄 끝까지를 주석으로, `<` 갈래는 다음 글자에 따라 `TK_LE`·`TK_NE`·`TK_LT`를, 따옴표 갈래는 닫는 따옴표까지를 `TK_STRING`으로 돌려준다. 따옴표 안의 `''`는 따옴표 한 글자다. 닫히지 않으면 `TK_ILLEGAL`이다. 비교를 줄줄이 늘어놓지 않고 표를 한 번 조회하는 것이 빠르기의 비결이다.

## 이론 2교시 · 키워드와 완전 해시, 파서로 넘기기

영문자로 시작하는 토큰은 일단 끝까지 읽은 뒤 키워드인지 묻는다. 이 판정을 `keywordhash.h`의 `keywordCode`가 맡는다. `keywordhash.h`는 `tool/mkkeywordhash.c`가 만든 생성물이다. 키워드 집합은 빌드 때 이미 정해져 있으므로 충돌을 미리 정리한 해시 표를 만들어 둘 수 있다. 3.54.1의 `SQLITE_N_KEYWORD`는 147이다. 키워드가 아니면 `TK_ID`다. `selects`처럼 키워드로 시작하는 더 긴 단어도 통째로 읽은 뒤 판정하므로 `TK_ID`가 된다.

`TK_*` 번호는 토크나이저가 정하지 않는다. `parse.y`의 토큰 선언에서 lemon이 `parse.h`를 만들 때 정해진다. 그래서 키워드를 하나 추가하는 변경 1호는 `tool/mkkeywordhash.c`의 표에 한 줄을 더하는 일이고, 문법이 그 토큰을 받지 않는 한 "토큰은 되는데 문법 오류"가 난다. 문법을 고치는 일은 5주의 몫이다.

토큰을 파서에 넣는 반복문은 `sqlite3RunParser`에 있다. `sqlite3GetToken`을 부르고, 공백과 주석 토큰은 버리고, `TK_ILLEGAL`이면 `unrecognized token` 오류를 내고, 나머지를 파서에 넘긴다. 많은 키워드는 문법에서 식별자 자리에 오면 `ID`로 대체되도록 `parse.y`의 `%fallback`에 올라 있어서 SQLite에는 엄격한 예약어가 적다.

## 판서 예제

1. `SELECT b FROM t WHERE a = 2;`는 28글자다. `sqlite3GetToken`을 16번 부르면 끝난다. 그중 7개가 `TK_SPACE`이고 파서에는 9개가 넘어간다.
2. 위치 0에서 길이 6의 `TK_SELECT`, 위치 16에서 길이 5의 `TK_WHERE`, 위치 24에서 길이 1의 `TK_EQ`, 위치 27에서 `TK_SEMI`가 나온다.
3. `a<>'it''s' -- 끝`은 `TK_ID`, `TK_NE`, `TK_STRING`(`'it''s'`, 길이 7) 세 토큰이고, 그 뒤에 공백 하나와 주석 하나가 따로 나온다.
4. `'열린`처럼 닫는 따옴표가 없으면 `TK_ILLEGAL`이다. `!`도 뒤에 `=`가 없으면 `TK_ILLEGAL`이다.

[← 3주차](../week03/session1_theory.md) · [강의계획서](../README.md) · [5주차 →](../week05/session1_theory.md)
