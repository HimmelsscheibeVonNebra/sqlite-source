# SQLite 소스 분석 강의 — 슬라이드 제작 설계서

2026-11-08 · Cortana

## 공통 설계

15주 × 60장, 실습 없이 설명과 교수자 시연만으로 SQLite 소스 전체를 한 바퀴 도는 강의입니다. 모든 슬라이드는 아래 7가지 유형 중 하나로 만들고, 코드는 한 버전으로 고정합니다.

### 전제

| 항목 | 결정 |
| --- | --- |
| 교재 소스 | GitHub 미러 `sqlite/sqlite`의 분리 소스 트리 (`src/`, `ext/`, `tool/`). amalgamation `sqlite3.c`는 2주차에 "생성물"로만 소개 |
| 버전 고정 | 학기 시작 시점의 최신 릴리스 태그 하나 (예: `version-3.50.x`). 모든 슬라이드의 파일·함수명은 이 태그 기준. 태그는 1주차 슬라이드와 제작 메모에 명시 |
| 수업 시간 | 2시간 기준 60장 (설명 45장 + 시연 10장 + 정리 5장). 75분 수업이면 40장으로 축약 |
| 빌드 환경 | Linux, `./configure && make` (Tcl 필요), 디버그 옵션 `-DSQLITE_DEBUG -DSQLITE_ENABLE_EXPLAIN_COMMENTS -O0 -g`. 시연 터미널은 미리 빌드 완료 상태로 시작 |
| 코드 탐색 도구 | clangd + `compile_commands.json`(bear로 생성) 또는 ctags/cscope. 슬라이드에는 도구 화면을 넣지 않고 코드 발췌만 넣음 |
| 언어 | 한국어 설명, 코드·식별자·공식 문서 인용은 영어 원문 |

### 슬라이드 7유형

| 유형 | 용도 | 레이아웃 규칙 | 주당 비중 |
| --- | --- | --- | --- |
| T1 제목·로드맵 | 주차 시작, "지난주 → 이번주" 위치 표시 | 8계층 다이어그램에 이번주 계층 강조 | 2장 |
| T2 개념 | 용어·원리 설명 (텍스트 + 작은 그림) | 한 장에 개념 하나, 본문 3줄 이내 | 15장 |
| T3 코드 발췌 | 실제 소스 한 토막 | 파일명:함수명 헤더, 최대 15줄, 핵심 3줄 하이라이트, 아래에 한 줄 해설 | 20장 |
| T4 구조 다이어그램 | 자료구조·계층·호출 관계 | 상자와 화살표, 라벨은 실제 식별자 | 8장 |
| T5 추적 | 호출 경로를 단계별로 따라감 | 왼쪽 호출 스택, 오른쪽 현재 코드 발췌, 단계마다 한 장 | 8장 |
| T6 시연 큐 | 교수자가 터미널로 넘어가기 직전 | 시연 목표 · 명령 · 기대 출력 · 돌아와서 할 질문 | 2\~4장 |
| T7 정리 | 주차 마무리 | 핵심 3문장, 다음 주 연결, 읽어볼 파일 | 3장 |

### 코드 슬라이드(T3) 규칙

- 헤더는 `src/tokenize.c : sqlite3GetToken()` 형식. 라인 번호는 넣지 않는다(버전 바뀌면 틀어짐). 대신 함수명으로 찾게 한다.
- 15줄을 넘으면 두 장으로 나누거나 `...`로 생략한다. 생략 부분은 해설 줄에 "생략: 에러 처리"처럼 적는다.
- 매크로·`#ifdef`는 수업 버전의 기본 설정 기준으로 한 갈래만 보여주고, 다른 갈래가 있음을 각주로만 표시한다.
- 하이라이트는 슬라이드당 하나의 색, 최대 3줄. 두 가지를 비교할 때만 두 번째 색을 쓴다.
- 원본 주석은 지우지 않는다. SQLite 주석은 설명의 절반을 대신한다.

### 주차 공통 구조 (60장)

1. 로드맵 (T1, 2장): 8계층 그림에서 오늘 위치, 지난주 마지막 질문 회수
2. 왜 이 계층이 필요한가 (T2, 5장): 이 계층이 없으면 생기는 문제
3. 자료구조 먼저 (T4+T3, 10장): 이 계층의 핵심 struct 2\~3개
4. 진입점부터 추적 (T5+T3, 20장): 대표 함수 하나를 끝까지
5. 변형·예외 (T2+T3, 10장): 최적화, 에러 경로, 설정 플래그
6. 시연 (T6, 2\~4장 + 터미널 10\~15분)
7. 정리 (T7, 3장): 핵심 3문장, 다음 주 예고, 읽어볼 파일 3개

4번 "진입점부터 추적"이 매주의 중심입니다. 자료구조를 먼저 보여주고 함수를 따라가면 학생이 포인터 체이닝을 머리로 그릴 수 있습니다.

## 1\~3주: 들어가기 — 방법론, 지도, 쿼리 하나의 일생

세 주는 "코드를 어떻게 읽는가"를 SQLite 위에서 보여주는 주입니다. 3주차 추적 경로가 이후 12주의 목차가 됩니다.

### 1주 — 코드 읽기 방법론, SQLite 개요, 빌드

핵심 메시지: 큰 코드는 앞에서부터 읽는 게 아니라 지도 → 진입점 → 계층 순으로 읽는다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 과목 소개, 15주 로드맵, 평가 |
| 3\~10 | T2 | 코드 읽기 4단계(지도·진입점·계층·변경), "읽기"와 "훑기"의 차이, 가설 세우고 확인하기, 주석·테스트·커밋을 문서로 읽기 |
| 11\~18 | T2 | 왜 SQLite인가: 단일 언어, 의존성 없음, 공식 문서(arch, fileformat, testing), 코드보다 많은 테스트, "세상에서 가장 많이 배포된 소프트웨어" |
| 19\~28 | T4+T2 | 저장소 구조: `src/`(핵심), `ext/`(FTS5·JSON·R-tree·misc), `tool/`(lemon, mkkeywordhash, mksqlite3c), `test/`(Tcl 테스트), `doc/` |
| 29\~38 | T2+T3 | 빌드 파이프라인: `configure` → `Makefile` → lemon이 `parse.y`를 `parse.c`로 → `mkkeywordhash`가 `keywordhash.h` 생성 → `mksqlite3c.tcl`이 amalgamation 생성. "생성된 파일은 손대지 않는다" 원칙 |
| 39\~46 | T2 | 디버그 빌드 옵션 설명: `SQLITE_DEBUG`(assert 켜기), `SQLITE_ENABLE_EXPLAIN_COMMENTS`, `-O0 -g`. 시연에서 쓸 바이너리가 이것 |
| 47\~52 | T2 | 탐색 도구 개념만: 정의로 점프, 참조 찾기, 호출 계층. 도구 사용법은 유인물로 배포 |
| 53\~56 | T6 | 시연: 클론 → configure → make → `./sqlite3 :memory:` → `.version`, `.help` |
| 57\~60 | T7 | 정리, 다음 주(지도 그리기), 읽어볼 것: arch.html |

시연 큐시트: 빌드는 수업 전 완료, 화면에서는 `make` 마지막 몇 줄만 다시 돌림. 생성된 `parse.c`, `keywordhash.h`, `sqlite3.c`의 크기를 `wc -l`로 보여줌.

제작 메모: 이 주만 코드 발췌이 적고 개념 슬라이드가 많다. 저장소 구조는 트리 다이어그램 한 장 + 디렉터리별 한 장.

### 2주 — 코드베이스 지도: 공개 API와 8계층

핵심 메시지: `sqlite3.h` 한 파일이 바깥세상과의 계약이고, `sqliteInt.h` 한 파일이 안쪽 세상의 계약이다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~12 | T2+T3 | `sqlite3.h`: 불투명 타입 4개(`sqlite3`, `sqlite3_stmt`, `sqlite3_value`, `sqlite3_context`), 핵심 API 8개(`open_v2`, `prepare_v2`, `step`, `column_*`, `bind_*`, `finalize`, `exec`, `close`). 발췌: `sqlite3_prepare_v2` 선언과 그 주석 |
| 13\~22 | T3+T4 | `sqliteInt.h`: `struct sqlite3`(연결 = 데이터베이스 배열 `aDb[]` + 함수 해시 + 플래그), `struct Vdbe`, `struct Parse`, `Table`, `Index`, `Expr`, `Select`. 각 struct는 필드 5개 이내만 보여주고 "나머지는 해당 주차에서" |
| 23\~30 | T4 | 8계층 아키텍처 다이어그램(이 문서 부록의 그림)과 계층 ↔ 파일 대응표. Interface(`main.c`, `legacy.c`, `vdbeapi.c`) · Tokenizer(`tokenize.c`) · Parser(`parse.y`) · Code Generator(`build.c`, `select.c`, `expr.c`, `where.c`, `resolve.c`, `insert.c`, `update.c`, `delete.c`) · VDBE(`vdbe.c`, `vdbeaux.c`, `vdbemem.c`) · B-Tree(`btree.c`) · Pager(`pager.c`, `wal.c`) · OS(`os_unix.c`, `os_win.c`) |
| 31\~40 | T5+T3 | `main.c`: `sqlite3_open_v2` → `openDatabase`. 연결 객체 할당, VFS 선택(`sqlite3_vfs_find`), `sqlite3BtreeOpen`으로 main DB 열기, `sqlite3RegisterPerConnectionBuiltinFunctions`. "열기만 해도 8계층 중 4개를 지나간다" |
| 41\~48 | T2+T3 | 코드 규모 감각: 파일별 줄 수 상위 10개, 매크로 스타일(`SQLITE_PRIVATE`, `UNUSED_PARAMETER`, `ALWAYS/NEVER`, `testcase()`), 메모리 할당 규약(`sqlite3DbMallocZero`) |
| 49\~54 | T2 | amalgamation: 왜 한 파일로 합치나(컴파일러 최적화, 배포), `mksqlite3c.tcl`이 하는 일, 수업에서 쓰지 않는 이유 |
| 55\~57 | T6 | 시연: `cflow` 또는 clangd로 `sqlite3_open_v2` 호출 그래프 2단계까지 |
| 58\~60 | T7 | 정리. 다음 주: "이제 지도가 있으니 길을 하나 걷는다" |

제작 메모: 8계층 다이어그램은 이 주에 만들어 15주 내내 T1에 재사용. 계층별 색을 정해 두고 이후 모든 다이어그램에서 같은 색을 어긴다.

### 3주 — 쿼리 하나의 일생

핵심 메시지: `SELECT` 한 줄은 텍스트 → 토큰 → 트리 → 바이트코드 → 커서 이동 → 페이지 읽기 → 파일 I/O로 내려간다. 이 주의 추적 경로가 남은 12주의 목차다.

예시 쿼리(15주 내내 고정): `CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT); INSERT ...; SELECT b FROM t WHERE a = 2;`

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~8 | T2+T4 | 전체 경로 한 장 그림: shell → prepare → step → column → finalize. "컴파일하고 실행한다"는 프레임 |
| 9\~16 | T5+T3 | `shell.c`: `main` → `process_input` → `runOneSqlLine` → `shell_exec`. 쉘은 그저 API 사용자일 뿐임을 강조 |
| 17\~28 | T5+T3 | `prepare.c`: `sqlite3_prepare_v2` → `sqlite3LockAndPrepare`(뮤텍스, 재시도 루프) → `sqlite3Prepare`(`Parse` 객체 초기화, 스키마 로드) → `sqlite3RunParser`(토크나이저+파서 루프) → 파서 액션이 `sqlite3Select` 호출 → `sqlite3FinishCoding` → `Vdbe` 완성. 한 단계 한 장 |
| 29\~38 | T5+T3 | `vdbeapi.c`: `sqlite3_step` → `sqlite3Step` → `sqlite3VdbeExec`(`vdbe.c`의 거대한 switch). `SQLITE_ROW`로 나왔다가 다시 들어가는 구조, `sqlite3_column_text`가 `Mem`을 읽는 것, `sqlite3_finalize` → `sqlite3VdbeFinalize` |
| 39\~46 | T3+T2 | `EXPLAIN SELECT b FROM t WHERE a = 2` 출력 한 줄씩: `Init`, `OpenRead`, `SeekRowid`, `Column`, `ResultRow`, `Halt`, `Transaction`, `Goto`. "이 표가 7주차의 교재" |
| 47\~52 | T2+T4 | 경로의 아래쪽 미리보기: `OP_SeekRowid`가 `sqlite3BtreeTableMoveto`를 부르고, 그게 `sqlite3PagerGet`을, 그게 `unixRead`를 부른다. 함수명만 나열, 설명은 10\~12주로 |
| 53\~56 | T6 | 시연: gdb로 `sqlite3_prepare_v2`, `sqlite3RunParser`, `sqlite3VdbeExec`, `sqlite3BtreeTableMoveto`, `unixRead`에 브레이크포인트, `bt`로 스택 보여주고 `continue` |
| 57\~60 | T7 | 정리. 다음 주부터 위에서 아래로 한 칸씩 |

시연 큐시트: gdb 명령은 스크립트 파일(`week03.gdb`)로 준비해 `gdb -x`로 실행. 브레이크포인트 5개에서 각각 `bt 8`만 보여줌. 스택 깊이가 계층 깊이와 같다는 걸 눈으로 확인시키는 게 목적.

제작 메모: 17\~38장 추적 슬라이드는 왼쪽에 호출 스택(현재 함수 강조), 오른쪽에 코드 발췌을 두는 T5 레이아웃을 여기서 처음 확립한다. 이후 모든 추적 슬라이드가 같은 틀을 쓴다.

## 4\~8주: 위에서 아래로 — SQL 텍스트가 바이트코드가 되기까지

다섯 주는 `sqlite3_prepare_v2` 안쪽을 표시다. 매주의 입력은 지난주의 출력(텍스트 → 토큰 → 트리 → 명령어 배열 → 실행)이므로, 각 주의 로드맵에 "지난주가 넘겨준 것"을 한 장으로 반드시 넣는다.

### 4주 — 토크나이저

핵심 메시지: 토크나이저는 문자 분류표 하나와 switch 하나로 끝난다. 키워드 판별은 생성된 완전 해시가 맡는다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵, 지난주 마지막 `EXPLAIN` 표 다시 보기 |
| 3\~8 | T2 | 토크나이저가 하는 일, 하지 않는 일(문법 판단 없음), `Token {z, n}` 구조체가 복사 없이 원문을 가리킨다는 점 |
| 9\~22 | T3+T5 | `tokenize.c`: 문자 분류표 `aiClass[]`와 `CC_*` 상수, `sqlite3GetToken()`의 switch를 갈래별로(공백, 연산자, 문자열 리터럴, 숫자, 식별자/키워드). `TK_*` 토큰 상수가 `parse.h`에서 오는 것 |
| 23\~32 | T3+T2 | 키워드 해시: `tool/mkkeywordhash.c`가 `keywordhash.h`의 `keywordCode()`를 생성. 완전 해시의 아이디어, `aKWHash`, `aKWOffset`, `zKWText` 테이블 세 개. "코드가 코드를 만든다" 두 번째 사례 |
| 33\~42 | T5+T3 | `sqlite3RunParser()`: 토큰을 하나씩 뽑아 `sqlite3Parser()`에 넘기는 루프, 공백·주석 건너뛰기, `TK_ILLEGAL` 처리, 세미콜론에서 멈추는 이유 |
| 43\~50 | T2+T3 | 변형: 키워드 폴백(`sqlite3ParserFallback`, 키워드를 식별자로 쓰는 이유), 따옴표 4종류, 유니코드 식별자 |
| 51\~56 | T6 | 시연 (변경 1호): `mkkeywordhash.c`의 키워드 테이블에 한 줄 추가 → `make` → 새 키워드가 `TK_*`로 인식되어 문법 에러 메시지가 바뀜 |
| 57\~60 | T7 | 정리. 다음 주: 토큰을 받은 파서는 무엇을 하나 |

시연 큐시트: diff는 미리 준비(부록 시연 1). 키워드를 추가해도 문법이 없으니 "토큰은 되지만 파싱은 안 된다"는 걸 보여주는 게 포인트. 다음 주 문법 추가 시연의 설정.

### 5주 — 파서와 Lemon

핵심 메시지: `parse.y`는 문법이 아니라 "문법 + 각 규칙에서 할 C 코드"다. 파서는 트리를 만들 뿐 의미는 모른다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~10 | T2 | LALR(1) 파서를 5장으로: shift/reduce, 상태 테이블, 왜 손으로 안 쓰고 생성기를 쓰나. yacc 대신 Lemon을 만든 이유(재진입, 토큰 소유권, 에러 복구) |
| 11\~22 | T3 | `parse.y` 읽기: `%token_prefix TK_`, `%extra_context {Parse *pParse}`, `%type`, `%destructor`, 우선순위 선언. 규칙 발췌 4개: `cmd ::= select`, `select ::= ...`, \`expr(A) ::= expr(X) PLUS |
| 23\~30 | T3+T4 | 파싱 결과의 자료구조: `Expr`(연산자 `op`, 좌우 자식, `u.zToken`), `ExprList`, `SrcList`, `Select`(`pEList`, `pSrc`, `pWhere`, `pOrderBy`). 예시 쿼리의 트리를 그림으로 |
| 31\~40 | T3+T2 | 생성된 `parse.c` 들여다보기: `yy_action[]`, `yy_shift()`, `yy_reduce()`, `sqlite3Parser()`의 메인 루프. "읽을 수는 있지만 고치지 않는다". `tool/lemon.c`는 구조만(파일 읽기 → 상태 계산 → 테이블 출력), `lempar.c` 템플릿 |
| 41\~48 | T2 | 변형: 문법 에러 메시지가 만들어지는 곳(`parse.y`의 `%syntax_error`), `Parse` 객체가 파싱 중 코드 생성기와 공유되는 이유 — SQLite는 AST를 다 만들고 코드를 만드는 게 아니라 아우따로 만든다 |
| 49\~56 | T6 | 시연 (변경 2호): 지난주 추가한 키워드를 쓰는 규칙 한 줄을 `parse.y`에 추가(기존 연산자의 별칭 형태) → lemon 재생성 → 새 문법이 통과하는 것 확인 |
| 57\~60 | T7 | 정리 |

시연 큐시트: 규칙은 반드시 기존 액션을 재사용하는 형태로(예: 새 키워드를 `TK_PLUS`와 같은 연산자로 취급). 새 의미를 만드는 건 코드 생성기까지 건드려야 하므로 하지 않는다. Lemon 재생성 시 충돌(conflict) 메시지가 나오면 그것도 교재.

### 6주 — 코드 생성: 이름 해석과 표현식

핵심 메시지: 트리의 이름이 테이블·컬럼 번호로 바뀜 때 비로소 "의미"가 생기고, 그 다음은 레지스터에 값을 올리는 명령어를 뿌리는 일이다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵, 지난주의 `Select` 트리 그림 |
| 3\~10 | T2+T3 | 스키마는 어디 있나: `sqlite_schema` 테이블, `build.c`의 `sqlite3StartTable`/`sqlite3EndTable`, 스키마 로드는 CREATE문을 다시 파싱해서 한다는 사실(`prepare.c`의 `sqlite3InitCallback`). `Table`, `Column`, `Index` 구조체 |
| 11\~20 | T5+T3 | `resolve.c`: `sqlite3ResolveExprNames` → `resolveExprStep` → `lookupName`. 식별자 `b`가 테이블 커서 번호 + 컬럼 번호로 바뀜고 `Expr.op`이 `TK_ID`에서 `TK_COLUMN`으로 바뀜는 순간 |
| 21\~30 | T5+T3 | `select.c`: `sqlite3Select` 전반부 — `sqlite3SelectPrep`(확장·해석), `*` 펼치기(`selectExpander`), 서브쿼리 평탄화는 이름만 |
| 31\~42 | T5+T3 | `expr.c`: `sqlite3ExprCode` → `sqlite3ExprCodeTarget`의 switch(`TK_INTEGER`, `TK_COLUMN`, `TK_PLUS`, `TK_EQ`). 예시 `a = 2`가 `OP_Integer` + `OP_Column` + `OP_Eq`가 되는 과정. 조건 분기는 `sqlite3ExprIfFalse` |
| 43\~50 | T3+T2 | 명령어를 실제로 뿌리는 함수: `vdbeaux.c`의 `sqlite3VdbeAddOp3`, 레이블(`sqlite3VdbeMakeLabel`/`ResolveLabel`)로 앞으로 점프하는 방법, 레지스터 할당(`sqlite3GetTempReg`, `pParse->nMem`). `sqlite3FinishCoding`이 `OP_Init`과 `OP_Transaction`을 마지막에 끼워넣는 것 |
| 51\~56 | T6 | 시연: `EXPLAIN`으로 `a = 2` 부분 명령어만 따로 보기, `a + 1 = 3`으로 바꾸면 명령어가 어떻게 늘어나는지 나란히 비교 |
| 57\~60 | T7 | 정리. 다음 주: 이 명령어를 누가 실행하나 |

제작 메모: 이 주가 가장 추상적이다. 매 코드 슬라이드 아래에 "이 함수가 예시 쿼리에서 만드는 명령어"를 한 줄 박아 구체성을 유지한다.

### 7주 — VDBE: 바이트코드 가상머신

핵심 메시지: VDBE는 레지스터 기반 가상머신이고, `sqlite3VdbeExec`은 "명령어 하나 = case 하나"인 큰 switch다. 커서는 B-Tree로 내려가는 유일한 문이다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~8 | T2 | 왜 바이트코드인가(트리 보행 대비 장점, prepare 한 번 step 여러 번), 레지스터 머신 vs 스택 머신 |
| 9\~18 | T3+T4 | 자료구조: `Vdbe`(`aOp[]`, `aMem[]`, `apCsr[]`, `pc`), `VdbeOp`(`opcode`, `p1`\~`p5`, `p4`의 union), `Mem`(`flags`: `MEM_Int`/`MEM_Real`/`MEM_Str`/`MEM_Null`, 값 union), `VdbeCursor`. `opcodes.h`가 `mkopcodeh.tcl`로 생성된다는 점(생성물 3호) |
| 19\~36 | T5+T3 | `vdbe.c`: `sqlite3VdbeExec`의 루프 골격(페치 → switch → `pc` 증가), 그 다음 예시 쿼리의 명령어를 순서대로: `OP_Init`, `OP_Transaction`, `OP_OpenRead`, `OP_Integer`, `OP_SeekRowid`, `OP_Column`, `OP_ResultRow`, `OP_Halt`. case 하나에 한 장, 15줄 이내로 자른 발췌 |
| 37\~44 | T3+T2 | `OP_ResultRow`에서 `SQLITE_ROW`를 반환하고 다음 `sqlite3_step`에서 같은 `pc`로 돌아오는 구조(코루틴처럼 동작). `sqlite3_column_*`이 `pResultRow`의 `Mem`을 읽고 필요하면 형 변환(`vdbemem.c`) |
| 45\~50 | T2+T3 | 변형: `OP_Next` 루프(전체 스캔), `SQLITE_ENABLE_EXPLAIN_COMMENTS`가 주석을 붙이는 원리, `sqlite3VdbeReset`과 재실행 |
| 51\~56 | T6 | 시연: `EXPLAIN` 출력을 화면에 두고 gdb로 `sqlite3VdbeExec`에서 `pOp->opcode`를 한 명령어씩 `next`로 진행, `p->aMem[1]`의 내용 변화를 `print` |
| 57\~60 | T7 | 정리. "위에서 아래로" 끝, 다음 주 중간 정리 |

시연 큐시트: `-O0` 빌드가 아니면 switch가 컴퓨티드 goto로 바뀌어 `next`가 트이지 않는다. gdb 스크립트에 `display pOp->opcode`와 `display p->aMem[1].u.i`를 미리 넣어 둔다.

### 8주 — 중간 정리와 첫 변경: SQL 함수 추가

핵심 메시지: 4\~7주를 한 그림으로 다시 보고, 이 구조가 실제로 "확장점"을 어디 열어 두었는지를 함수 추가로 확인한다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~16 | T4+T2 | 4\~7주 종합: 예시 쿼리 한 줄이 토큰 배열 → `Select` 트리 → 명령어 8개 → 실행 흐름으로 변하는 과정을 네 단 그림 한 장 + 단계별 한 장씩. 중간고사 범위 안내 |
| 17\~26 | T3+T2 | `func.c`: `sqlite3RegisterBuiltinFunctions`, `aBuiltinFunc[]` 테이블과 `FUNCTION()` 매크로, `FuncDef` 구조체. 예시로 `absFunc`(인자 타입별 switch, `sqlite3_result_int`/`_double`/`_error`) |
| 27\~34 | T5+T3 | 호출 경로: 파서가 `TK_FUNCTION` Expr 생성 → `resolve.c`가 `sqlite3FindFunction`으로 해시에서 찾음 → `expr.c`가 `OP_Function`/`OP_PureFunc` 발행 → `vdbe.c`가 `xSFunc` 포인터 호출. 4\~7주의 계층을 한 번 더 훑는 식 |
| 35\~42 | T2+T3 | 사용자 함수 API `sqlite3_create_function_v2`가 같은 해시에 넣는다는 점, 집계 함수(`xStep`/`xFinal`)와 윈도우 함수는 개념만 |
| 43\~54 | T6 | 시연 (변경 3호): `func.c`에 `helloFunc` 8줄 + `FUNCTION(hello, 1, 0, 0, helloFunc)` 한 줄 → `make` → `SELECT hello('world');`. 그 다음 인자 개수를 틀리게 호출해 에러가 어디서 나오는지 추적 |
| 55\~60 | T7 | 정리. 다음 주부터 "아래에서 위로" |

제작 메모: 이 주는 시연 비중이 크다(12장 + 터미널 20분). diff는 부록 시연 3. 함수 추가가 세 변경 중 가장 쉬운 이유 — 테이블 한 줄만 만지면 나머지 계층이 모두 그대로다 — 를 확장점 설계의 예로 강조한다.

## 9\~12주: 아래에서 위로 — 디스크에서 플래너까지

9주는 상하 계층이 만나는 지점(플래너는 B-Tree의 비용을 알아야 명령어를 고른다), 10\~12주는 파일에서 커서까지 올라오는 순서다. 이 구간은 변경 시연이 적고 관찰 시연(hexdump, 크래시, I/O 로그)이 많다.

### 9주 — 쿼리 플래너와 비용 모델

핵심 메시지: `where.c`는 "어떤 인덱스로 어떤 순서로 테이블을 훑을까"를 비용 추정으로 고르고, 그 결정이 명령어 배열의 모양을 정한다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵. 6주에서 건너뛴 `sqlite3WhereBegin` 호출 위치 다시 보기 |
| 3\~10 | T2 | 플래너가 푸는 문제: 테이블 순서(조인), 인덱스 선택, 등호·범위 제약. 추정 비용이 정확할 필요는 없고 순서만 맞으면 된다는 점 |
| 11\~20 | T3+T4 | 자료구조: `WhereInfo`, `WhereClause`/`WhereTerm`(WHERE절을 AND 단위로 쪼걠 것), `WhereLoop`(한 테이블을 읽는 한 가지 방법 + 비용), `WherePath`. `LogEst`(10·log2 정수 표현)와 그 산술 |
| 21\~34 | T5+T3 | `sqlite3WhereBegin` → `sqlite3WhereSplit`(항 분리) → `whereLoopAddAll` → `whereLoopAddBtree`(각 인덱스마다 후보 루프 생성, 비용 계산) → `wherePathSolver`(후보 조합 중 최소 비용 경로) → 루프 코드 생성(`wherecode.c`). 예시 쿼리는 `whereShortCut`(rowid 등호 빠른 경로)으로 빠진다는 것을 먼저 보여주고, 일반 경로는 두 번째 쿼리(`WHERE b = 'x'`)로 |
| 35\~42 | T3+T2 | 통계: `ANALYZE`가 만드는 `sqlite_stat1`, 그게 없을 때 쓰는 기본 추정치, `analyze.c`는 이름만. 플래너가 틀리는 전형적 상황 |
| 43\~50 | T3+T2 | `EXPLAIN QUERY PLAN` 읽기: `SCAN`, `SEARCH ... USING INDEX`, `USING INTEGER PRIMARY KEY`, `USING COVERING INDEX`. 출력이 만들어지는 곳(`sqlite3WhereExplainOneScan`) |
| 51\~56 | T6 | 시연: 같은 쿼리를 인덱스 없을 때 / `CREATE INDEX` 후 / `ANALYZE` 후 세 번 `EXPLAIN QUERY PLAN`으로. `.eqp full`로 명령어까지 변하는 것 확인 |
| 57\~60 | T7 | 정리. 다음 주: "커서가 열고 닫는 그 것"의 정체 |

제작 메모: 이 주만 표가 많다(후보 루프 표, 비용 비교 표). `LogEst` 아이디어는 한 장 따로: 곡세기 표현으로 곱셈이 덧셈이 되고 정수 하나에 들어간다.

### 10주 — B-Tree와 파일 포맷

핵심 메시지: 파일은 고정 크기 페이지의 배열이고, 페이지는 셀의 배열이고, 테이블과 인덱스는 모두 같은 B-Tree 코드로 다룬다. 포맷 문서와 `btree.c`를 나란히 놓으면 서로를 설명한다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~14 | T2+T4 | 파일 포맷(fileformat2.html 기반): 100바이트 헤더(매직 문자열, 페이지 크기, 변경 카운터, 프리리스트), 페이지 4종(테이블 리프 0x0D, 테이블 내부 0x05, 인덱스 리프 0x0A, 인덱스 내부 0x02), 페이지 헤더 8/12바이트, 셀 포인터 배열이 앞에서 셀 본체가 뒤에서 자라는 구조, varint, 레코드 포맷(헤더 길이 + serial type 배열 + 값), 오버플로 페이지. 그림 4장 + 설명 8장 |
| 15\~24 | T3+T4 | 자료구조: `BtShared`(파일 하나당 하나, 연결 간 공유), `Btree`(연결당), `MemPage`(디코딩된 페이지: `aData`, `nCell`, `leaf`, `intKey`, `aCellIdx`), `BtCursor`(현재 페이지 + 셀 인덱스 + 부모 스택 `apPage[]`). `btreeInt.h`의 긴 주석이 교재 |
| 25\~38 | T5+T3 | 읽기 경로: `sqlite3BtreeCursor` → `sqlite3BtreeTableMoveto`(`moveToRoot` → 셀 포인터 배열 이진 탐색 → `moveToChild` 반복 → 리프 도착) → `sqlite3BtreePayload`로 레코드 읽기 → 7주 `OP_Column`이 그 레코드를 해석. `sqlite3BtreeNext`가 페이지 경계를 넘는 방법 |
| 39\~48 | T5+T3 | 쓰기 경로: `sqlite3BtreeInsert` → `insertCell` → 공간 부족 시 `balance()` → `balance_nonroot`(형제 페이지 3개 재분배, "이 함수는 읽는 데 하루가 걸린다"는 정직한 안내). 프리리스트 운영(`allocateBtreePage`/`freePage2`) |
| 49\~54 | T6 | 시연: 예시 테이블 파일을 `hexdump -C`로 열어 헤더 → 페이지 1의 `sqlite_schema` 셀 → 페이지 2의 셀 포인터 → 레코드 안의 문자열까지 바이트 단위로 짚기. 헥스 위에 주석을 달은 슬라이드 3장을 미리 만들어 둔다 |
| 55\~60 | T7 | 정리. 다음 주: "페이지를 누가 읽어다 주나" |

제작 메모: 1페이지짜리 테이블만 시연한다. 페이지가 나뉘는 사례는 슬라이드 그림으로만. `balance_nonroot`는 발췌하지 않고 단계 그림으로만 설명.

### 11주 — Pager, 저널, WAL, 트랜잭션

핵심 메시지: ACID의 A와 D는 전부 이 계층에 있다. "쓰기 전에 예전 내용을 다른 곳에 적어 둔다"는 한 문장이 저널이고, "새 내용을 다른 곳에 적고 나중에 옳긴다"가 WAL이다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~10 | T2 | Pager가 B-Tree에 약속하는 것: 페이지 번호로 달라면 메모리의 버퍼를 준다, 쓰겠다고 미리 말하면 커밋 또는 롤백을 보장한다. 락 상태 5단계(NONE → SHARED → RESERVED → PENDING → EXCLUSIVE) 다이어그램 |
| 11\~18 | T3+T4 | 자료구조: `Pager`(상태 머신 `eState`, 저널 파일 핸들, 페이지 캠시 포인터), `PgHdr`(페이지 버퍼 + 더티 플래그), 페이지 캠시(`pcache.c` 인터페이스와 `pcache1.c` 기본 구현)는 구조만 |
| 19\~28 | T5+T3 | 읽기: `sqlite3PagerGet` → `getPageNormal` → 캠시 적중 확인 → `readDbPage` → `sqlite3OsRead`. 3주 gdb 스택의 한 가운데 토막을 드디어 설명 |
| 29\~40 | T5+T3 | 쓰기와 커밋(롤백 저널 모드): `sqlite3PagerWrite` → `pager_write`(원본 페이지를 저널에 먼저 기록) → `sqlite3PagerCommitPhaseOne`(저널 sync → DB 페이지 쓰기 → DB sync) → `CommitPhaseTwo`(저널 삭제). 크래시가 각 단계 사이에 나면 무슨 일이 일어나는지 표 한 장. 핫 저널 판별과 `pager_playback` |
| 41\~50 | T2+T3 | WAL: `wal.c`의 프레임 포맷(24바이트 헤더 + 페이지), wal-index(`-shm`, 해시 테이블로 "이 페이지의 최신 프레임은 어디"), `sqlite3WalFindFrame`, 읽기 트랜잭션이 `mxFrame`을 스냅샷으로 잡는 방식, 체크포인트. 롤백 저널과의 비교표(동시성, fsync 횟수, 파일 수) |
| 51\~56 | T6 | 시연: `BEGIN; INSERT ...;` 후 다른 터미널에서 `ls`로 `-journal` 파일 확인 → 쉘 프로세스 `kill -9` → 다시 열면 핫 저널 재생으로 롤백. `PRAGMA journal_mode=WAL`로 바꾸고 같은 걸 반복해 `-wal`, `-shm` 파일 보기 |
| 57\~60 | T7 | 정리. 다음 주: `sqlite3OsRead`의 끝 |

제작 메모: 크래시 시연은 두 터미널을 나란히 놓는 화면 배치가 필요하다. 크래시 시점별 결과 표는 시연 전에 슬라이드로 먼저 예고하고 시연으로 확인시킨다.

### 12주 — OS 인터페이스와 VFS

핵심 메시지: SQLite가 어디서나 돌아가는 이유는 OS 의존 코드가 함수 포인터 테이블 두 개 뒤에 숨어 있기 때문이다. 그 테이블을 갈아끼우면 코드를 건드리지 않고 동작을 바꾼다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~12 | T3+T4 | `sqlite3.h`의 `sqlite3_vfs`(파일 열기·삭제·존재 확인·난수·시간)와 `sqlite3_io_methods`(열린 파일 하나에 대한 읽기·쓰기·sync·락·shm). 두 구조체의 필드를 전부 표로. `iVersion`으로 후방 호환을 유지하는 방식 |
| 13\~20 | T5+T3 | `os.c`: `sqlite3OsRead`가 `pFile->pMethods->xRead`를 부르는 한 줄 래퍼들. `sqlite3_vfs_register`와 기본 VFS 연결 리스트, `sqlite3_vfs_find` |
| 21\~36 | T3+T2 | `os_unix.c`: `unixOpen`(플래그 변환, `open(2)`), `unixRead`(`pread` 또는 `lseek+read`, 짧은 읽기를 0으로 채우는 이유), `unixSync`(`fsync`/`fdatasync`, 디렉터리 sync), `unixLock`(POSIX advisory lock이 프로세스 단위라 생기는 문제와 그걸 우회하는 `unixInodeInfo` — 이 파일의 유명한 주석을 그대로 인용), 라이트리적 락 바이트 위치 |
| 37\~44 | T2+T3 | VFS shim 패턴: VFS가 다른 VFS를 감싸는 구조. `ext/misc/vfstrace.c`를 교재로 — 모든 메서드를 로그 찍고 원래 VFS로 넘기는 구조, `vfstrace_register` |
| 45\~50 | T2 | 다른 VFS들 한 장씩: `os_win.c`, 인미모리 VFS(`memdb.c`), 테스트용 장애 주입 VFS(`test_vfs.c`). "VFS가 있어서 크래시 테스트가 가능하다" |
| 51\~56 | T6 | 시연 (변경 4호, 삽입형): `-DSQLITE_ENABLE_VFSTRACE`로 쉘 빌드 후 `-vfstrace` 옵션으로 예시 쿼리 실행 → `xOpen`, `xLock`, `xRead(offset=0, n=100)`, `xRead(offset=..., n=4096)`, `xUnlock` 로그가 3주 gdb 스택의 바닥과 일치함을 확인. `COMMIT` 한 번에 `xSync`가 몇 번 나오는지 세기 |
| 57\~60 | T7 | 정리. "아래에서 위로" 끝, 다음 주부터 엽으로 |

제작 메모: 12주 시연은 3주 gdb 시연의 짝이다. 3주에서 위에서 내려다본 스택을 이번엔 바닥에서 올려다본다는 걸 슬라이드 한 장에 나란히 놓는다.

## 13\~15주: 엽으로, 그리고 종합

확장 메커니즘, 테스트와 역사, 종합. 13주는 "계층을 뚜려버리지 않고 옆에서 끼어드는 방법", 14주는 "코드 바깥에 있는 정보", 15주는 방법론의 일반화다.

### 13주 — 확장: 가상 테이블, FTS5, JSON

핵심 메시지: 가상 테이블은 B-Tree 대신 "커서처럼 생긴 함수 포인터 테이블"을 플래너와 VDBE에 끼우는 것이다. 12주 VFS가 아래쪽 플러그인이면 이건 중간쪽 플러그인.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~12 | T3+T4 | `sqlite3_module`의 메서드 표: `xCreate`/`xConnect`(스키마 선언), `xBestIndex`(플래너와의 협상), `xOpen`/`xFilter`/`xNext`/`xEof`/`xColumn`/`xRowid`(커서), `xUpdate`(쓰기). 10주 `BtCursor` 연산과 한 줄씩 대응시킨 표 |
| 13\~24 | T5+T3 | 호출 경로: `sqlite3_create_module` → `CREATE VIRTUAL TABLE`이 `vtab.c`의 `sqlite3VtabCallCreate` → 9주 플래너가 `whereLoopAddVirtual`에서 `xBestIndex`를 부르는 지점 → VDBE의 `OP_VOpen`, `OP_VFilter`, `OP_VColumn`, `OP_VNext`가 7주의 `OP_OpenRead`/`OP_Column`/`OP_Next` 자리에 들어가는 것. 예제는 `ext/misc/series.c`(`generate_series`, 300줄 이내라 전체를 보여줄 수 있음) |
| 25\~32 | T2+T3 | `xBestIndex` 협상의 세부: `sqlite3_index_info`의 제약 배열, 어떤 제약을 받을지 표시하고 비용을 돌려주는 역할. `series.c`의 `seriesBestIndex`가 `start`/`stop` 제약을 골라내는 코드 |
| 33\~40 | T2+T4 | FTS5: `ext/fts5/` 구조만(토크나이저, 역색인 저장 구조를 일반 테이블 여러 개에 쌓는 방식, `MATCH` 연산자가 `xBestIndex`로 넘어가는 것). "FTS5도 결국 가상 테이블" |
| 41\~46 | T2+T3 | JSON: `src/json.c`가 내장된 이유, 8주 함수 추가와 같은 메커니즘으로 `json_extract` 등이 등록되는 것, `json_each`는 가상 테이블인 것. 로드 가능 확장(`sqlite3_load_extension`, `.load`)은 한 장 |
| 47\~54 | T6 | 시연: `SELECT value FROM generate_series(1, 10, 3)`를 `EXPLAIN QUERY PLAN`과 `EXPLAIN`으로 보고, gdb로 `seriesBestIndex`와 `seriesFilter`에 멈춰 제약이 어떻게 넘어오는지 확인 |
| 55\~60 | T7 | 정리. 다음 주: 코드 바깥 |

제작 메모: `series.c`는 리포지토리 안에서 가장 좋은 "전체를 읽을 수 있는 파일"이다. 코드 슬라이드를 이 파일에 집중하고 FTS5는 그림으로만.

### 14주 — 코드는 역사다: 테스트 전략과 커밋 읽기

핵심 메시지: 코드 한 줄이 왜 그렇게 생겼는지는 코드가 아니라 테스트와 커밋 메시지가 말해 준다. SQLite는 테스트가 코드보다 수백 배 많은 프로젝트다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵 |
| 3\~14 | T2 | testing.html 기반: 테스트 하네스 3종(Tcl 테스트 `test/*.test`, TH3(비공개), SQL Logic Test), 100% MC/DC 분기 커버리지가 무엇을 의미하는지, 퍼징(`fuzzcheck`), 비정상 상황 테스트(OOM, I/O 에러 주입 — 12주 `test_vfs.c`와 연결), 항공기 소프트웨어 기준(DO-178B)에서 온 문화 |
| 15\~22 | T3 | 코드 안의 테스트 장치: `assert()`, `ALWAYS()`/`NEVER()`(커버리지 측정을 위한 매크로), `testcase()`(경계값 실행 확인), `SQLITE_DEBUG`에서만 켜지는 검증 함수(`sqlite3VdbeAssertMayAbort`, `assertCellInfo`). 1\~12주 발췌에서 말없이 지나간 이 매크로들을 여기서 회수 |
| 23\~30 | T3+T2 | Tcl 테스트 파일 한 개 읽기(예: `test/select1.test`의 앞 30줄): `do_execsql_test` 형식, 테스트 이름 규약, `make test`가 돌리는 것. "테스트는 사양서다" |
| 31\~44 | T5+T3 | 버그 수정 커밋 역추적: 수업 버전의 릴리스 노트에서 버그 수정 한 개를 골라(제작 시 선택, 9주 플래너 또는 10주 B-Tree 영역 우선) → 포럼/티켓의 재현 SQL → 커밋 메시지 → diff(보통 몇 줄) → 같이 추가된 테스트 케이스. "수정은 3줄, 테스트는 30줄" 패턴 |
| 45\~50 | T2 | 역사 읽는 도구: Fossil이 원본이고 GitHub은 미러라는 점, `git log -S '함수명'`으로 함수의 탄생 찾기, `git blame`을 "누가" 아니라 "언제 왜"로 읽기. 공개 도메인 선언과 "기여 불받음" 정책이 코드 스타일에 미치는 영향 |
| 51\~56 | T6 | 시연: 선택한 버그의 재현 SQL을 수정 전 커밋으로 빌드한 바이너리에서 실행(잘못된 결과) → 수정 후 바이너리에서 실행(올바른 결과) → diff 화면 |
| 57\~60 | T7 | 정리. 다음 주 종합 |

제작 메모: 버그 사례는 버전 고정 시점에 고른다. 수정 전·후 바이너리 두 개를 미리 빌드해 두어야 시연이 1분 안에 끝난다.

### 15주 — 종합: 세 번의 변경, 그리고 다른 코드베이스

핵심 메시지: SQLite를 배운 게 아니라 SQLite로 코드 읽는 법을 배웠다. 같은 4단계를 다른 프로젝트에 그대로 적용할 수 있다.

| 장 | 유형 | 내용 |
| --- | --- | --- |
| 1\~2 | T1 | 로드맵: 8계층 그림에 15주가 모두 찼햘링 상태 |
| 3\~16 | T4+T2 | 3주의 "쿼리 하나의 일생"을 다시, 이번엔 단계마다 해당 주차의 핵심 함수와 자료구조를 붙여서. 3주 슬라이드와 같은 그림에 라벨만 늘어난 형태로 "이제 이 그림의 모든 단어를 안다" |
| 17\~30 | T6+T3 | 세 변경을 한 흐름으로 재시연: 키워드(4주) → 함수(8주) → VFS(12주). 각각 "어느 계층의 어떤 확장점을 썼나" 한 장씩, 세 diff를 나란히 놓은 한 장. 확장점 설계의 공통점: 테이블 등록, 함수 포인터, 생성기 |
| 31\~42 | T2 | 방법론 일반화: 1주의 4단계를 다른 코드베이스에 적용하는 스케치 — Lua(같은 구조: 파서 → 바이트코드 → VM), Redis(이벤트 루프 → 명령 테이블 → 자료구조), 리눅스 커널 한 서브시스템. 각각 "지도는 어디, 진입점은 무엇, 쉬운 변경은 무엇"만 |
| 43\~50 | T2 | SQLite에서 가져갈 설계 교훈: 계층 사이의 좋은 인터페이스(Pager ↔ B-Tree, VFS), 생성된 코드, 바이트코드로 컴파일/실행 분리, 테스트가 사양서 |
| 51\~56 | T2 | 기말 안내(시험 또는 보고서), 이후 읽을거리: `src/` 중 수업에서 안 다룬 파일 목록(`trigger.c`, `alter.c`, `window.c`, `pcache1.c`, `mutex_*.c`)과 각각 한 줄 소개 |
| 57\~60 | T7 | 마무리 |

제작 메모: 새 코드 발췌은 거의 없고 이전 주 슬라이드를 재사용한다. 17\~30장은 4·8·12주의 T6 슬라이드를 그대로 가져와 한 흐름으로 묶은 것.

## 부록: 시연 준비물, 다이어그램, 제작 체크리스트

### 시연 diff 준비 목록

모든 변경 시연은 패치 파일을 미리 만들어 `git apply`로 적용한다. 수업 중 타이핑은 하지 않는다.

| 번호 | 주 | 파일 | 변경 내용 | 검증 명령 | 미리 확인할 것 |
| --- | --- | --- | --- | --- | --- |
| 1 | 4 | `tool/mkkeywordhash.c` | 키워드 테이블에 항목 1개 추가 | `make` 후 새 키워드를 식에 넣어 에러 메시지 변화 확인 | `TK_*` 토큰이 `parse.h`에 없으면 빌드 실패 — 기존 토큰에 매핑하는 형태로 |
| 2 | 5 | `src/parse.y` | 1번 키워드를 기존 연산자의 별칭으로 받는 규칙 1개 | lemon 재생성 후 충돌 0개, 새 문법 실행 | 우선순위 선언 누락 시 conflict |
| 3 | 8 | `src/func.c` | `helloFunc` + `FUNCTION()` 항목 | `SELECT hello('world');` | 인자 개수 불일치 에러 경로도 미리 캡처 |
| 4 | 12 | (변경 없음) | `-DSQLITE_ENABLE_VFSTRACE` 빌드 | `./sqlite3 -vfstrace test.db` | 로그 양이 많으므로 `grep xRead` 필터 준비 |
| 5 | 14 | 선택한 버그 수정 커밋 | 수정 전·후 바이너리 2개 | 재현 SQL | 버전 고정 시점에 커밋 선택, 바이너리 빌드 |

변경 없는 관찰 시연(1·2·3·6·7·9·10·11·13주)은 gdb 스크립트 또는 쉘 스크립트 한 파일씩(`weekNN.gdb`, `weekNN.sh`)으로 준비한다.

### 다이어그램 목록

한 번 만들어 여러 주에 재사용하는 그림. 계층 색은 아래 기준 그림에서 정해 고정한다.

| 그림 | 처음 나오는 주 | 재사용 주 | 내용 |
| --- | --- | --- | --- |
| 8계층 아키텍처 | 2 | 매주 T1 | 계층 ↔ 파일 ↔ 주차 (아래 기준 그림) |
| 쿼리 하나의 일생 | 3 | 8, 15 | shell → prepare → step → finalize 호출 사슬, 15주에 라벨 추가 |
| 예시 쿼리의 `Select` 트리 | 5 | 6 | `Select`→`ExprList`/`SrcList`/`Expr` |
| 명령어 8개 실행 흐름 | 7 | 8, 13 | `EXPLAIN` 출력을 박스와 화살표로, 13주는 `OP_V*`로 치환한 판 |
| 페이지 내부 구조 | 10 | 11 | 헤더 · 셀 포인터 배열 · 빈 공간 · 셀 본체 |
| 락 상태 5단계 | 11 | 12 | NONE→SHARED→RESERVED→PENDING→EXCLUSIVE |
| 커밋 단계별 크래시 결과 | 11 | — | 저널 모드와 WAL 나란히 |
| VFS 함수 포인터 테이블 | 12 | 13 | `sqlite3_vfs` → `sqlite3_io_methods`, 13주는 `sqlite3_module`과 나란히 |

**8계층 아키텍처 — 계층별 파일과 담당 주차** (SQL 한 줄은 8개 계층을 위에서 아래로 지난다)

| 계층 | 파일 | 담당 주차 |
| --- | --- | --- |
| Interface | main.c · legacy.c · vdbeapi.c · shell.c | 2~3주 |
| Tokenizer | tokenize.c · keywordhash.h (mkkeywordhash가 생성) | 4주 |
| Parser | parse.y → parse.c (Lemon이 생성) · tool/lemon.c | 5주 |
| Code Generator | build.c · resolve.c · expr.c · select.c · where.c · func.c · vtab.c | 6 · 8 · 9 · 13주 |
| VDBE (가상머신) | vdbe.c · vdbeaux.c · vdbemem.c · opcodes.h (mkopcodeh가 생성) | 7주 |
| B-Tree | btree.c · btreeInt.h · 파일 포맷 문서 | 10주 |
| Pager | pager.c · wal.c · pcache.c · pcache1.c | 11주 |
| OS Interface (VFS) | os.c · os_unix.c · ext/misc/vfstrace.c | 12주 |

기준 그림. 매주 T1 슬라이드는 이 그림에서 해당 주 계층 하나만 강조한 판이다. 4\~8주는 위에서 아래로, 9\~12주는 아래에서 위로 진행하고 1·14·15주는 특정 계층에 속하지 않는다.

### 제작 체크리스트

- [ ] 버전 태그 확정, 디버그 빌드 완료, `compile_commands.json` 생성
- [ ] 8계층 기준 그림과 계층 색 확정 (다른 모든 그림이 이 색을 따름)
- [ ] 예시 쿼리와 테스트 DB 파일(`test.db`) 확정, 10주 hexdump용으로 1페이지 크기 유지
- [ ] T3 코드 슬라이드 템플릿(헤더 · 15줄 · 해설 줄) 확정
- [ ] T5 추적 슬라이드 템플릿(왼쪽 스택 · 오른쪽 코드) 확정
- [ ] 시연 패치 5개와 gdb/쉘 스크립트 9개 작성, 각각 깨끗한 트리에서 1회 리허설
- [ ] 14주 버그 사례 선정, 수정 전·후 바이너리 빌드
- [ ] 주차별 덱 제작: 방법론 주(1·2·3) → 상위 계층(4\~8) → 하위 계층(9\~12) → 나머지 순서로
- [ ] 매 덱의 코드 발췌이 고정 버전과 일치하는지 함수명 기준으로 확인
