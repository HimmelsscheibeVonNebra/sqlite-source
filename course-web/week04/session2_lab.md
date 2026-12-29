# 4주차 실습 · 토크나이저

실습 2시간 · [이론 교안](session1_theory.md)

## 따라 하기 · 30분

`SELECT b FROM t WHERE a = 2;`를 종이에서 토큰으로 자르고 위치와 길이를 적는다. 위의 실행 버튼으로 `lab.py`를 돌려 표와 대조한다. `lab.py`는 `sqlite3GetToken`을 줄인 모형이다. 키워드는 8개만 알고, 실수·16진수·BLOB 리터럴·바인드 변수·`"`·`` ` ``·`[ ]` 인용은 다루지 않는다. 키워드 판정도 해시 대신 파이썬 집합을 쓴다.

```sh
python3 lab.py
```

## 개인 과제 · 70분

1. `SQL`을 `select b from t where a<=10 and b<>'x'`로 바꾸고 토큰 수(공백 포함, 제외)를 기록한다. 마지막 `assert` 두 줄과 PASS 줄의 숫자는 새 문장에 맞게 고친다.
2. `KEYWORDS`에 `LIMIT`를 추가한 뒤 `tokenize("select b from t limit 1")`의 종류 목록을 기록한다. 추가 전후에 `limit` 토큰의 종류가 어떻게 달라지는지 적는다. 이것이 변경 1호의 모형이다.
3. `get_token`에 `CC_DOT`과 실수 갈래를 넣어 `3.14`가 `TK_FLOAT` 한 토큰이 되게 고치고, `3.`과 `.5`를 어떻게 처리할지 정해 `assert`로 적는다.

## 풀이와 정리 · 20분

과제 1의 문장은 38글자이고 공백 포함 19개, 공백을 빼면 12개 토큰이다(`TK_SELECT TK_ID TK_FROM TK_ID TK_WHERE TK_ID TK_LE TK_INTEGER TK_AND TK_ID TK_NE TK_STRING`). `LIMIT`를 추가하기 전에는 `limit`가 `TK_ID`이고 추가한 뒤에는 `TK_LIMIT`다. 토크나이저는 어느 쪽이든 오류를 내지 않는다. 그 토큰을 받는 문법 규칙이 있는지는 파서가 판단한다. 실제 SQLite는 `3.`과 `.5`를 모두 실수로 읽는다.

## 제출물

손으로 자른 토큰 표, 과제 1·2의 실행 결과, 과제 3에서 고친 `get_token` 갈래와 `assert`를 제출한다.

[강의계획서](../README.md)
