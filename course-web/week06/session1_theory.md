<!-- concept: 트리 = EQ(ID tid, INTEGER 2) | 해석 = ID tid → 커서 0, 컬럼 2 | 명령어 = Column 0 2 1 / Ne 2 7 1 :: 이름이 커서와 컬럼 번호로 바뀐 뒤, 식 트리는 레지스터에 값을 싣고 비교해 뛰는 명령어로 번역됩니다. -->
# 6주차 · 코드 생성: 이름 해석과 표현식

이론 2시간 · [실습 교안](session2_lab.md)

**범위** — `src/build.c`의 `sqlite3StartTable`·`sqlite3EndTable`·`sqlite3FinishCoding`, `src/resolve.c`의 `sqlite3ResolveExprNames`·`resolveExprStep`·`lookupName`, `src/select.c`의 `sqlite3Select`·`sqlite3SelectPrep`, `src/expr.c`의 `sqlite3ExprCode`·`sqlite3ExprIfFalse`, `src/vdbeaux.c`의 `sqlite3VdbeAddOp3`

## 학습 목표

- 이름 해석이 `TK_ID` 노드를 `TK_COLUMN`(커서 번호, 컬럼 번호)으로 바꾸는 과정을 설명한다.
- 식 트리 하나가 어떤 레지스터와 명령어로 번역되는지 추적한다.
- 레이블로 적어 둔 점프 목적지가 나중에 주소로 바뀌는 이유를 설명한다.

## 이론 1교시 · 이름이 의미가 되는 순간

5주의 트리에서 `tid`는 글자였다. 뜻을 붙이려면 스키마가 필요하다. SQLite의 스키마는 데이터베이스 안의 `sqlite_schema` 테이블에 `CREATE` 문장의 텍스트로 저장돼 있다. 연결이 스키마를 처음 쓸 때 그 텍스트를 다시 파싱해 메모리에 `Table`, `Column`, `Index` 구조체를 만든다. 이때도 `sqlite3StartTable`과 `sqlite3EndTable`이 불린다. 스키마 로드는 곧 재파싱이다.

`sqlite3Select`는 먼저 `sqlite3SelectPrep`을 부른다. 여기서 `*`가 실제 컬럼 목록으로 펼쳐지고(`selectExpander`) 이름이 해석된다. `sqlite3ResolveExprNames`가 식 트리를 걸으며 노드마다 `resolveExprStep`을 부르고, 식별자 노드에서는 `lookupName`이 FROM 절의 테이블들에서 같은 이름의 컬럼을 찾는다. 찾으면 노드의 `op`를 `TK_COLUMN`으로 바꾸고 `iTable`에 커서 번호, `iColumn`에 컬럼 번호를 적는다. rowid의 별칭인 `INTEGER PRIMARY KEY` 컬럼은 `iColumn`이 −1이다. 못 찾으면 `no such column` 오류다. 이 순간부터 트리는 "어느 커서의 몇 번째 컬럼"이라는 뜻을 가진다.

## 이론 2교시 · 식을 명령어로

코드 생성기의 출력 수단은 `sqlite3VdbeAddOp3(v, op, p1, p2, p3)` 계열 함수다. 부를 때마다 프로그램 끝에 명령어 하나가 붙고 그 주소가 반환된다. `sqlite3ExprCode`는 식의 값을 지정한 레지스터에 싣는 코드를 낸다. 노드 종류에 따른 switch로, `TK_INTEGER`면 `OP_Integer`, `TK_COLUMN`이면 `OP_Column`(rowid면 `OP_Rowid`), `TK_PLUS`면 양쪽을 각각 코드화한 뒤 `OP_Add`를 낸다.

WHERE 조건은 값이 아니라 **분기**가 필요하다. `sqlite3ExprIfFalse(pParse, pExpr, dest, ...)`는 "조건이 거짓이면 `dest`로 뛰어라"를 코드화한다. `a = 2`가 거짓이면 뛰어야 하므로 `OP_Eq`가 아니라 반대인 `OP_Ne`가 나온다. `AND`는 양쪽에 같은 목적지로 `sqlite3ExprIfFalse`를 한 번씩 부르면 된다. 왼쪽이 거짓이면 오른쪽은 실행되지 않으므로 단락 평가가 점프만으로 구현된다.

뛰어갈 주소는 코드를 낼 때 아직 모른다. 루프의 끝이 어디인지는 루프 본문을 다 낸 뒤에야 정해진다. 그래서 `sqlite3VdbeMakeLabel`로 레이블을 받아 P2에 적어 두고, 위치가 정해지면 `sqlite3VdbeResolveLabel`로 묶는다. 루프 안에서 변하지 않는 상수는 한 번만 싣도록 프로그램 끝의 초기화 구간으로 밀려난다. `EXPLAIN` 출력에서 `Integer`가 `Transaction` 뒤에 있는 이유다. `sample.db`의 `SELECT name FROM u WHERE tid = 2`는 다음 프로그램이 된다.

```
0 Init 0 9 0        4 Ne 2 7 1          8 Halt
1 OpenRead 0 3 0    5 Column 0 1 3      9 Transaction 0 0 3
2 Rewind 0 8 0      6 ResultRow 3 1 0  10 Integer 2 2 0
3 Column 0 2 1      7 Next 0 3 0       11 Goto 0 1 0
```

## 판서 예제

1. 테이블 `u(id INTEGER PRIMARY KEY, name, tid)`에서 `tid`는 `COLUMN(커서 0, 컬럼 2)`, `name`은 `COLUMN(0, 1)`, `id`는 `COLUMN(0, −1)`로 해석된다.
2. `tid = 2`는 `Column 0 2 1`(r[1]=tid)과 `Ne 2 7 1`(r[1]≠r[2]이면 7번으로)이 된다. 상수 2는 10번 `Integer 2 2 0`에서 r[2]에 한 번만 실린다.
3. `SELECT id, name FROM u WHERE tid = 2 AND name <> 'x'`는 명령어 16개다. 두 조건이 `Ne 2 10 1`과 `Eq 3 10 1`로 같은 목적지(10번 `Next`)를 쓰고, 결과는 `Rowid 0 4`와 `Column 0 1 5`로 r[4], r[5]에 실린다. 레지스터는 5개를 쓴다.
4. `nosuch = 1`을 해석하면 `no such column: nosuch` 오류가 난다. 명령어는 하나도 나오지 않는다.

[← 5주차](../week05/session1_theory.md) · [강의계획서](../README.md) · [7주차 →](../week07/session1_theory.md)
