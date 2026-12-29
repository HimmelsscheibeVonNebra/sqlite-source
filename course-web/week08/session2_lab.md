# 8주차 실습 · 중간 정리와 첫 변경: SQL 함수 추가

실습 2시간 · [이론 교안](session1_theory.md)

## 따라 하기 · 30분

`src/func.c`에서 `FUNCTION(abs`와 `FUNCTION(max`가 있는 줄을, `src/callback.c`에서 `matchQuality`를 찾아 읽는다. 위의 실행 버튼으로 `lab.py`를 돌려 "이름·인수 개수 → 고른 FuncDef" 표와 호출 추적을 확인한다. `lab.py`는 `sqlite3FindFunction`을 줄인 모형이다. 텍스트 인코딩에 따른 가산점과 해시 표를 생략했고, 집계 함수는 등록만 되어 있고 실행하지 않는다. `hello`의 동작은 변경 3호 시연의 기대 출력(`hello('world')` → `world`)을 따랐다.

```sh
python3 lab.py
```

## 개인 과제 · 70분

1. `BUILTIN`에 `("coalesce", -4, ...)`를 추가한다. 구현은 NULL이 아닌 첫 인수를 돌려준다. `coalesce(None, 5)`와 `coalesce(5)`의 결과(또는 오류)를 기록한다.
2. `create_function("max", -1, ...)`로 개수 무관인 사용자 `max`를 등록한 뒤 `find_function("max", 1)`과 `find_function("max", 3)`이 무엇을 고르는지, 점수는 몇인지 기록한다.
3. 중간고사 대비: `SELECT upper(b) FROM t WHERE a = 2`가 지나는 함수를 `sqlite3_prepare_v2`부터 `OP_Function`까지 계층별로 한 줄씩 적는다(토크나이저, 파서, 해석, 코드 생성, 실행).

## 풀이와 정리 · 20분

`coalesce(None, 5)`는 5다. `coalesce(5)`는 `nArg=-4`가 인수 2개 이상을 요구하므로 `wrong number of arguments to function coalesce()`다. 실제 `func.c`에서도 `coalesce`의 `nArg`는 −4다. 과제 2에서 사용자 표를 먼저 보기 때문에 두 경우 모두 사용자 `max`가 점수 1로 골라진다. 모형에서는 인수 하나짜리 집계 `max`까지 가려진다. 과제 3의 뼈대는 `sqlite3GetToken` → `parse.y`의 함수 호출 규칙(`TK_FUNCTION` 노드) → `sqlite3ResolveExprNames`와 `sqlite3FindFunction` → `sqlite3ExprCode`가 내는 `OP_Function` → `sqlite3VdbeExec`의 `OP_Function` case다.

## 제출물

과제 1·2의 실행 결과와 과제 3의 경로 다섯 줄을 제출한다.

[강의계획서](../README.md)
