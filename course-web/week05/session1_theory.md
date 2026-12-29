<!-- concept: 토큰 = ID a, EQ, INTEGER 2 | 규칙 = expr → expr EQ expr | 트리 = EQ(ID a, INTEGER 2) :: 파서는 토큰 열이 문법 규칙에 맞는지 확인하면서 규칙마다 붙은 동작으로 트리 노드를 만듭니다. -->
# 5주차 · 파서와 Lemon

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `src/parse.y`의 선언부와 `cmd`·`select`·`expr` 규칙, ★`parse.c`, `tool/lemon.c`, `tool/lempar.c`, `doc/lemon.html`

## 학습 목표

- `parse.y`의 규칙 하나를 "문법 + 그 규칙에서 실행할 C 코드"로 읽는다.
- 예시 쿼리의 `Select` 트리를 그리고 연산자 우선순위가 트리 모양을 어떻게 정하는지 설명한다.
- 문법 오류와 의미 오류가 서로 다른 단계에서 나온다는 것을 예로 구별한다.

## 이론 1교시 · `parse.y`는 문법과 동작의 묶음이다

파서는 토큰 열이 문법에 맞는지 확인하고 구조를 만든다. SQLite는 파서를 손으로 쓰지 않고 `parse.y`에서 생성한다. 생성기는 SQLite가 직접 유지하는 **Lemon**이고, LALR(1) 방식의 표 구동 파서를 만든다. LALR(1) 파서는 토큰을 스택에 쌓다가(shift) 스택 윗부분이 어떤 규칙의 오른쪽과 맞으면 그 규칙의 왼쪽 기호로 바꾼다(reduce). 무엇을 할지는 현재 상태와 다음 토큰 하나로 표에서 찾는다. 원리는 컴파일러 과목에서 다루는 LR 구문 분석과 같다.

`parse.y`의 앞부분은 선언이다. `%token_prefix TK_`는 토큰 이름 앞에 `TK_`를 붙이게 하고, `%extra_context {Parse *pParse}`는 모든 동작에서 `pParse`를 쓸 수 있게 한다. `%name sqlite3Parser`가 생성되는 함수들의 이름 머리를 정한다. 우선순위는 낮은 것부터 적는다.

```
%left OR.
%left AND.
%right NOT.
%left IS MATCH LIKE_KW BETWEEN IN ISNULL NOTNULL NE EQ.
%left GT LE LT GE.
...
%left PLUS MINUS.
%left STAR SLASH REM.
```

규칙에는 중괄호로 C 코드가 붙는다. `expr(A) ::= expr(A) EQ|NE(OP) expr(Y). {A=sqlite3PExpr(pParse,@OP,A,Y);}`는 "식 = 식 이면 `sqlite3PExpr`로 이항 노드를 만든다"는 뜻이다. reduce가 일어날 때 이 코드가 실행된다. 생성된 `parse.c`의 뼈대는 `tool/lempar.c`에서 오고, 그 안의 `yy_shift`와 `yy_reduce`가 위의 두 동작이다.

## 이론 2교시 · 트리와 그 한계

파서가 만드는 자료구조는 `sqliteInt.h`의 `Expr`, `ExprList`, `SrcList`, `Select`다. `Expr`은 연산 종류 `op`와 자식 `pLeft`·`pRight`를 가진다. `Select`는 결과 컬럼 목록 `pEList`, FROM 절 `pSrc`, WHERE 식 `pWhere`를 가진다. 예시 쿼리의 트리는 다음과 같다.

```
Select
├─ pEList: [ ID b ]
├─ pSrc:   [ t ]
└─ pWhere: EQ ─┬─ ID a
               └─ INTEGER 2
```

이 트리의 `a`와 `b`는 아직 글자일 뿐이다. 파서는 `t`라는 테이블이 있는지, `b`가 그 컬럼인지 모른다. 그래서 `SELECT nosuch FROM t`는 문법으로는 통과하고 `no such column` 오류는 6주의 이름 해석 단계에서 난다. 반대로 `SELECT b FROM t WHERE a = 2 2`는 파서가 `near "2": syntax error`로 거절한다.

SQLite는 프로그램 전체의 트리를 다 만든 뒤 코드 생성을 시작하지 않는다. `cmd ::= select(X).` 규칙의 동작이 `sqlite3Select`를 불러 그 자리에서 명령어를 발행한다. 문장 하나의 트리는 완성되지만 파싱과 코드 생성이 같은 호출 흐름 안에서 이어진다. 변경 2호는 `parse.y`에 규칙 한 줄을 더해 4주에 추가한 키워드를 문법이 받게 하는 일이고, 빌드하면 `parse.c`가 다시 생성된다.

## 판서 예제

1. `SELECT b FROM t WHERE a = 2`의 `pWhere`는 `EQ(ID a, INTEGER 2)`, 노드 3개다.
2. `a = 2 OR b = 'x' AND a + 1 > 3`의 루트는 `OR`다. `AND`가 `OR`보다 우선순위가 높아 오른쪽 가지 `AND(EQ(b,'x'), GT(PLUS(a,1), 3))`가 먼저 묶인다. 노드는 모두 13개다.
3. 같은 식에 괄호를 쳐 `(a = 2 OR b = 'x') AND a > 3`으로 쓰면 루트가 `AND`로 바뀐다. 괄호는 트리에 노드로 남지 않고 모양만 바꾼다.
4. 실습 모형에 `SELECT b t WHERE a = 2`를 넣으면 `near "t": syntax error`가 난다.

[← 4주차](../week04/session1_theory.md) · [강의계획서](../README.md) · [6주차 →](../week06/session1_theory.md)
