// week15_sqlite_3.54.1.pptx — 15주: 종합 — 세 번의 변경, 그리고 다른 코드베이스 (60장)
// 재사용 위주의 주: 3~14주 슬라이드·그림을 회수해 라벨 확장판으로 완성.
// 실측: EXPLAIN 재실측(10행), 남은 src/ 파일 wc, vfstrace.c 1,211줄 — version-3.54.1 upstream 트리.
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "15주 — 종합: 세 번의 변경, 그리고 다른 코드베이스";
const T = 65, WK = "15주/15";
const SQLQ = "SELECT b FROM t WHERE a = 2;";

// 로컬 헬퍼 — 항상 새 옵션 객체를 만든다 (재사용 금지 규칙)
function chip(s, x, y, w, txt, fill, color, h = 0.36, fs = 10.5, mono = false) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.05, fill: { color: fill } });
  s.addText(txt, { x, y, w, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color, margin: 0 });
}
function lbox(s, x, y, w, h, txt, sub, ly) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: ly.c }, shadow: shadow() });
  s.addText(txt, { x: x + 0.18, y: y + 0.08, w: w - 0.36, h: 0.42, fontFace: MONO, fontSize: 13, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
  if (sub) s.addText(sub, { x: x + 0.18, y: y + 0.5, w: w - 0.36, h: 0.34, fontFace: F, fontSize: 11, color: ly.darkTx ? "3E3208" : "EAF2FB", margin: 0 });
}

// ---------- S1 표지 (dark) — 마지막 주
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.9, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.55, w: 2.3, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("15주차 · 마지막", { x: MAR, y: 1.55, w: 2.3, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("종합 —\n세 번의 변경, 그리고 다른 코드베이스", { x: MAR, y: 2.28, w: 11.6, h: 1.85, fontFace: F, fontSize: 37, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.1 });
  s.addText("SQLite를 배운 게 아니라, SQLite로 코드 읽는 법을 배웠다", { x: MAR, y: 4.3, w: 11.2, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 선정 버그 사례 · 역추적 절차(노트→티켓→커밋→diff→테스트)", { x: MAR, y: 4.87, w: 10.5, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.75, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("15 / 15 완주", { x: 8.1, y: 5.92, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 24, bold: true, color: C.accent, margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.4, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("마지막 주 연출: 15/15 완주. 오늘은 새 파일이 하나도 없다 — 회수와 일반화만.");
}

// ---------- S2 로드맵 (dark) — 만렙 판
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 만렙: 전부 회수한다", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 15, {
    note: "담당 계층: 전체(종합) ○ — 8계층 그림에 15주 전부가 찬 상태(기준 그림 1호 최종판)",
    agenda: ["일生 재생", "세 변경", "확장점", "Lua·Redis·커널", "교훈·남은 파일", "기말·마무리"],
    inherit: "지난주 인수인계: 선정 버그 사례, 역추적 절차 — 오늘 '강의 전체'의 증거로 확장",
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.7, y: 1.14, w: 2.08, h: 0.42, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("만렙 15/15 · Ⅳ 끝", { x: 10.7, y: 1.14, w: 2.08, h: 0.42, align: "center", valign: "middle", fontFace: F, fontSize: 12, bold: true, color: C.white, margin: 0 });
  s.addNotes("모든 주차 칩이 '지나온 길'. 15주 칩 주황색 — 오늘 지나면 만렙.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "SQLite로 배운 게 아니라 SQLite로 코드 읽는 법을 배웠다 — 같은 4단계가 어디에나 있다", beats: [["일生 재방문","같은 그림, 이제 모든 단어를 안다"],["세 변경","키워드·문법·함수·VFS — 확장점 4종"],["일반화","Lua·Redis·커널도 같은 문제"],["교훈","계약·생성기·바이트코드·테스트"],["끝","다음에 읽을 코드는 각자의 몫"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 쿼리 하나의 일生, 다시 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 4, title: '쿼리 하나의 일生, 다시', bridge: '15주의 여정이 닿았다', q: '첫날의 그 그림은 이제 어떻게 보이나?', n: 4, total: T, weekLabel: WK });
}

// ---------- S3 쿼리 하나의 일生 — 라벨 확장판 (기준 그림 2호 완성형)
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · 3주 그림 재생", type: "T4+T2", title: `3주의 그림으로 돌아가기 — "${SQLQ}"`, n: 5, total: T, weekLabel: WK });
  s.addText("3주에는 이름만 붙였다 — 오늘은 11개 라벨 전부를 우리가 읽은 본문으로 채운다", { x: MAR, y: 1.24, w: 12.33, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  const stages = [
    ["shell_exec()", "shell.c.in:3878 — 셸은 API 사용자", 0, "3주"],
    ["sqlite3_prepare_v2 → LockAndPrepare", "prepare.c:857·875 — 뮤텍스와 재시도", 0, "2·3주"],
    ["sqlite3GetToken()", "tokenize.c — 문자 → 토큰", 1, "3·4주"],
    ["keywordCode()", "keywordhash.h — mkkeywordhash 생성", 1, "4주"],
    ["sqlite3RunParser → sqlite3Parser()", "tokenize.c:600 · parse.c(Lemon 생성)", 2, "3·5주"],
    ["lookupName()", "resolve.c:278 — TK_ID→TK_COLUMN", 3, "6주"],
    ["sqlite3ExprCode → sqlite3VdbeAddOp3", "expr.c · wherecode.c:1769 — aOp[] 적재", 3, "6·7주"],
    ["sqlite3VdbeExec()", "vdbe.c — switch로 opcode 실행", 4, "3·7주"],
    ["sqlite3BtreeTableMoveto()", "btree.c:5837 — rowid 2 셀로 하강", 5, "3·10주"],
    ["sqlite3PagerGet()", "pager.c:5788 — 페이지 캐시·저널", 6, "3·11주"],
    ["unixRead()", "os_unix.c:3512 — xRead(offset, n)", 7, "3·12주"],
  ];
  stages.forEach((st, i) => {
    const ly = LAYERS[st[2]], y = 1.62 + i * 0.472;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.41, rectRadius: 0.05, fill: { color: ly.c } });
    s.addText(String(i + 1).padStart(2, "0"), { x: MAR + 0.12, y, w: 0.5, h: 0.41, valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(st[0], { x: MAR + 0.66, y, w: 4.5, h: 0.41, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(st[1], { x: MAR + 5.2, y, w: 4.9, h: 0.41, valign: "middle", fontFace: MONO, fontSize: 9.5, color: ly.darkTx ? "3E3208" : "EAF2FB", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.13, y: y + 0.045, w: 1.5, h: 0.32, rectRadius: 0.05, fill: { color: "FFFFFF" } });
    s.addText(st[3], { x: 11.13, y: y + 0.045, w: 1.5, h: 0.32, align: "center", valign: "middle", fontFace: F, fontSize: 9.5, bold: true, color: C.primDeep, margin: 0 });
  });
  s.addNotes("기준 그림 2호 완성형 — 3주 판은 단계 이름 9개, 오늘 판은 함수·파일·주차 라벨 11개. 이후 11장이 한 줄씩 재생.");
}

// ---------- S4 shell 단계 (t5 재생)
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ① 셸 — 3주 10장 재생", type: "T4+T2", title: "shell 단계 — shell_exec, 셸은 특별하지 않다", n: 6, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["runOneSqlLine", "shell_exec", "sqlite3_prepare_v2", "…step·column…", "sqlite3_finalize"],
    cur: 1,
    header: "src/shell.c.in : shell_exec 3878행 · v3.54.1",
    lines: [
      "static int shell_exec(",
      "  ShellState *pArg, const char *zSql, char **pzErrMsg",
      "){",
      "  sqlite3_stmt *pStmt = NULL;",
      "  ...",
      "  while( zSql && zSql[0] && (SQLITE_OK==rc) ){   /* 3923행 */",
      "    rc = sqlite3_prepare_v2(db, zSql, -1, &pStmt, &zLeftover);",
      "    ...  /* step → SQLITE_ROW마다 column_*로 출력 */",
      "    rc2 = sqlite3_finalize(pStmt);",
      "  }",
      "}",
    ],
    hl: [5, 6],
    note: "2주 API 8개를 그대로 부르는 사용자 — 3주의 결론이 15주에도 유효하다",
  });
  s.addNotes("3주 10장 발췌 재생. 줄 번호(3878·3923)는 v3.54.1 실측 그대로.");
}

// ---------- S5 prepare 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ② prepare — 3주 13장 재생", type: "T4+T2", title: "prepare 단계 — LockAndPrepare·RunParser", n: 7, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_prepare_v2", "sqlite3LockAndPrepare", "sqlite3Prepare", "sqlite3RunParser"],
    cur: 1,
    header: "src/prepare.c : sqlite3LockAndPrepare 875행 · v3.54.1",
    lines: [
      "  sqlite3_mutex_enter(db->mutex);",
      "  sqlite3BtreeEnterAll(db);",
      "  do{   /* 스키마가 바뀌면 다시 컴파일 — 재시도 루프 */",
      "    rc = sqlite3Prepare(db, zSql, nBytes, prepFlags,",
      "                        pOld, ppStmt, pzTail);",
      "    if( rc==SQLITE_OK || db->mallocFailed ) break;",
      "    cnt++;",
      "  }while( (rc==SQLITE_ERROR_RETRY &&",
      "           ALWAYS(cnt<=SQLITE_MAX_PREPARE_RETRY)) ... );",
      "",
      "// sqlite3Prepare 안: RunParser 호출 → 토큰→트리→aOp[]",
    ],
    hl: [2, 3],
    note: "밖(보호막: 뮤텍스·재시도)과 안(컴파일: RunParser)의 2중 구조 — 3주 프레임 그대로",
  });
  s.addNotes("ALWAYS() 회수(2주 매크로). 재시도 사유는 스키마 변경 — 14주 버그 사례와 같은 세계.");
}

// ---------- S6 토큰 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ③ 토큰 — 3·4주 재생", type: "T4+T2", title: "토큰 단계 — sqlite3GetToken·keywordCode", n: 8, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken", "keywordCode"],
    cur: 1,
    header: "src/tokenize.c : 550행 · keywordhash.h(생성물) · v3.54.1",
    lines: [
      "      *tokenType = TK_ID;",
      "      return keywordCode((char*)z, i, tokenType);",
      "",
      "/* keywordhash.h — tool/mkkeywordhash.c가 생성 (4주) */",
      "/* 완전 해시: 해시 1회 → 슬롯 1개 → 길이·글자 비교 */",
      "/* 키워드 147종 / 표 크기 127 — 빌드 타임 탐색 완료 */",
      "/* 키워드가 아니면 *pType = TK_ID 그대로 귀환 */",
      "",
      "// SELECT·FROM·WHERE·b·t·2 — 전부 이 한 문으로 입장",
    ],
    hl: [1],
    note: "예시 쿼리의 모든 낱말이 GetToken을 지났다 — b와 t는 '키워드 후보였다가 식별자로 귀환'",
  });
  s.addNotes("4주 완전 해시 복습: aKWHash·aKWOffset·zKWText 3종 표. 148→147은 옵션 빌드 제외(4주 61장).");
}

// ---------- S7 파서 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ④ 파서 — 3·5주 재생", type: "T4+T2", title: "파서 단계 — parse.y 액션이 Select 트리를 만든다", n: 9, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3Parser (parse.c)", "sqlite3Select"],
    cur: 1,
    header: "src/parse.y : cmd ::= select(X) 액션 (525행) · v3.54.1",
    lines: [
      "cmd ::= select(X).  {",
      "  SelectDest dest = {SRT_Output, 0, 0, 0, 0, 0, 0};",
      "  if( (pParse->db->mDbFlags & DBFLAG_EncodingFixed)!=0",
      "   || sqlite3ReadSchema(pParse)==SQLITE_OK",
      "  ){",
      "    sqlite3Select(pParse, X, &dest);",
      "    ...",
      "  }",
      "}",
      "",
      "// Lemon이 {액션}을 parse.c에 그대로 찍는다 (5주)",
    ],
    hl: [5],
    note: "트리(Select) 완성 직후 같은 액션에서 코드생성으로 — 파싱과 생성이 한 사무실(Parse)에서",
  });
  s.addNotes("parse.y 525행 실측. 5주 핵심: parse.y는 문법+액션 — 이 액션이 6주 코드생성의 문.");
}

// ---------- S8 이름 해석 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ⑤ 이름 해석 — 6주 재생", type: "T4+T2", title: "이름 해석 단계 — lookupName: TK_ID→TK_COLUMN", n: 10, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ResolveSelectNames", "lookupName"],
    cur: 2,
    header: "src/resolve.c : lookupName 278행 · v3.54.1",
    lines: [
      "static int lookupName(",
      "  Parse *pParse,     /* The parsing context */",
      "  const char *zDb,   /* database name, or NULL */",
      "  const char *zTab,  /* table name, or NULL */",
      "  const Expr *pRight,/* Name of the column */",
      "  NameContext *pNC,  /* name resolution context */",
      "  Expr *pExpr        /* Make this EXPR node point... */",
      "){",
      "  ... aCol[] 대조 → iTable·iColumn 기입",
      "  ... op를 TK_ID에서 TK_COLUMN으로 (6주)",
      "}",
    ],
    hl: [6, 8],
    note: "'b'가 테이블 t의 1번 컬럼임이 이 순간 결정 — 트리의 미해결 노드가 닫힌다",
  });
  s.addNotes("5주 파서는 의미를 몰랐다 — 이름의 의미는 resolve.c에서. a=2의 a도 같은 경로(rowid 특권은 10주).");
}

// ---------- S9 코드 생성 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ⑥ 코드 생성 — 6·7주 재생", type: "T4+T2", title: "코드 생성 단계 — sqlite3ExprCode → AddOp3", n: 11, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ExprCode", "sqlite3VdbeAddOp3"],
    cur: 2,
    header: "src/wherecode.c : 1769행 외 · v3.54.1",
    lines: [
      "/* WHERE a=2 → 한 번 점프 (rowid 탐색) */",
      "sqlite3VdbeAddOp3(v, OP_SeekRowid, iCur,",
      "                  addrNxt, iRowidReg);      /* 1769행 */",
      "",
      "/* SELECT b → 커서에서 레지스터로 (구조) */",
      "sqlite3VdbeAddOp3(v, OP_Column, iCur, 1, regOut);",
      "",
      "/* 상수 2 → r[1] (구조) */",
      "sqlite3VdbeAddOp2(v, OP_Integer, 2, regRowid);",
    ],
    hl: [1],
    note: "트리가 aOp[] 배열로 전환 — 다음 장 EXPLAIN의 한 줄이 여기서 한 줄씩 나온다",
  });
  s.addNotes("SeekRowid 인용은 1769행 실측. OP_Column·OP_Integer 두 줄은 (구조) 표기 — 제너레이터 모양 요약.");
}

// ---------- S10 실행 단계 — EXPLAIN 재실측 전체 표
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ⑦ 실행 — 7주 재생", type: "T4+T2", title: "실행 단계 — sqlite3VdbeExec, EXPLAIN 재실측", n: 12, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["addr", "opcode", "p1", "p2", "p3", "p4", "comment"],
    colW: [0.85, 2.25, 0.7, 0.7, 0.7, 2.1, 5.03],
    fs: 11, rowH: 0.4, hlRow: 4,
    rows: [
      ["0", "Init", "0", "8", "0", "", "Start at 8"],
      ["1", "OpenRead", "0", "2", "0", "2", "root=2 iDb=0; t"],
      ["2", "Explain", "2", "0", "33", "", "SEARCH t USING INTEGER PRIMARY KEY (rowid=?)"],
      ["3", "Integer", "2", "1", "0", "", "r[1]=2"],
      ["4", "SeekRowid", "0", "7", "1", "", "intkey=r[1]"],
      ["5", "Column", "0", "1", "2", "", "r[2]= cursor 0 column 1"],
      ["6", "ResultRow", "2", "1", "0", "", "output=r[2]"],
      ["7", "Halt", "0", "0", "0", "", ""],
      ["8", "Transaction", "0", "0", "1", "0", "usesStmtJournal=0"],
      ["9", "Goto", "0", "1", "0", "", ""],
    ],
  });
  band(p, s, "재실측(3.54.1): 10행 — 3주 정독판 9개 + 계획 안내 Explain · 실행 순서 0→8→9→1→…→7", { y: 6.2 });
  s.addNotes("EXPLAIN 원본 그대로(디버그 셸이라 comment 표시). SeekRowid 행 강조 — vdbe.c:5632 case와 1:1.");
}

// ---------- S11 B-Tree 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ⑧ B-Tree — 10주 재생", type: "T4+T2", title: "B-Tree 단계 — sqlite3BtreeTableMoveto·레코드", n: 13, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3VdbeExec (OP_SeekRowid)", "sqlite3BtreeTableMoveto", "…셀 탐색"],
    cur: 1,
    header: "src/btree.c : sqlite3BtreeTableMoveto 5837행 · v3.54.1",
    lines: [
      "int sqlite3BtreeTableMoveto(",
      "  BtCursor *pCur,  /* The cursor to be moved */",
      "  i64 intKey,      /* The table key (=rowid) */",
      "  int biasRight,",
      "  int *pRes        /* Write search results here */",
      "){",
      "  ... 루트(페이지 2)부터 내려가며 셀 비교",
      "  ... a=2 → rowid 2 셀 → 커서 고정",
      "  ... 셀 본체 = 헤더 + b 본문 (10주 포맷)",
      "}",
    ],
    hl: [0, 2],
    note: "rowid 2 = INTEGER PRIMARY KEY의 특권 — 트리 한 번 하강으로 레코드 도달 (10주)",
  });
  s.addNotes("호출 접점은 vdbe.c:5632(OP_SeekRowid case)에서 5685행. 인덱스가 없어도 rowid 열쇠로 O(log n).");
}

// ---------- S12 Pager 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ⑨ Pager — 11주 재생", type: "T4+T2", title: "Pager 단계 — sqlite3PagerGet·커밋 파이프라인", n: 14, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3BtreeTableMoveto", "…getAndInitPage", "sqlite3PagerGet"],
    cur: 2,
    header: "src/pager.c : sqlite3PagerGet 5788행 · v3.54.1",
    lines: [
      "int sqlite3PagerGet(",
      "  Pager *pPager,   /* 페이지 캐시+저널 총괄 */",
      "  Pgno pgno,       /* Page number to fetch */",
      "  DbPage **ppPage, /* OUT: 페이지 버퍼 */",
      "  int flags        /* PAGER_GET_XXX flags */",
      "){",
      "  ... 캐시 hit면 즉시 반환",
      "  ... miss면 xRead(페이지 1개) → 캐시 적재",
      "}",
      "",
      "// 쓰기였다면: 선저널→sync→쓰기→sync→삭제 (11주)",
    ],
    hl: [2, 9],
    note: "읽기 한 장의 뒷면에 트랜잭션 기계가 있다 — 커밋 파이프라인은 11주 기준 그림",
  });
  s.addNotes("xGet 함수 포인터로 SQLITEPagerGet이 위임(pager.c 원문 회수). SELECT는 읽기 트랜잭션만(S10 Transaction p2=0).");
}

// ---------- S13 VFS 단계
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · ⑩ VFS — 12주 재생", type: "T4+T2", title: "VFS 단계 — unixRead: xRead(offset, n)", n: 15, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerGet", "pcache1Fetch …캐시 미스", "unixRead"],
    cur: 2,
    header: "src/os_unix.c : unixRead 3512행 · v3.54.1",
    lines: [
      "static int unixRead(",
      "  sqlite3_file *id,      /* sqlite3_file * */",
      "  void *pBuf,",
      "  int amt,               /* n 바이트 */",
      "  sqlite3_int64 offset   /* 파일 오프셋 */",
      "){",
      "  ... pread 계열로 amt 바이트 읽기",
      "  ... 짧게 읽히면 0으로 채움(파일 확장 대비)",
      "}",
    ],
    hl: [3, 4],
    note: "xRead(offset, n) — 12주 vfstrace가 훔쳐본 바로 그 호출 (30장에서 3줄 재생)",
  });
  s.addNotes("여기가 8계층의 바닥 — 더 아래는 OS 커널. offset·n은 페이지 번호×4096로 계산됨(10주 연결).");
}

// ---------- S14 전체 라벨판 — 3주 판과 나란히
{
  const s = p.addSlide();
  frame(p, s, { block: "쿼리 하나의 일生 · 완성", type: "T4+T2", title: "\"이제 이 그림의 모든 단어를 안다\"", n: 16, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.62, w: 5.35, h: 4.9, fill: C.tint2, title: "3주 판 — 이름 9개 (예고 포함)", tY: 1.82, ts: 14.5 });
  const w3 = ["shell_exec", "prepare_v2", "step / column", "finalize", "— 아래는 '예고'였다 —", "SeekRowid", "Moveto", "PagerGet", "unixRead"];
  w3.forEach((t, i) => s.addText(t, { x: MAR + 0.3, y: 2.42 + i * 0.42, w: 4.8, h: 0.36, fontFace: MONO, fontSize: 12, bold: i === 4, color: i === 4 ? C.accentText : (i < 4 ? C.text : C.muted), margin: 0 }));
  card(p, s, { x: 6.1, y: 1.62, w: 6.73, h: 4.9, fill: C.tint, title: "15주 판 — 라벨 11개, 전부 '본문'", tY: 1.82, ts: 14.5 });
  const w15 = [
    ["shell_exec", 0], ["LockAndPrepare", 0], ["GetToken", 1], ["keywordCode", 1],
    ["RunParser→Parser", 2], ["lookupName", 3], ["ExprCode→AddOp3", 3], ["VdbeExec", 4],
    ["BtreeTableMoveto", 5], ["PagerGet", 6], ["unixRead", 7],
  ];
  w15.forEach((t, i) => {
    const ly = LAYERS[t[1]];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.4, y: 2.42 + i * 0.375, w: 4.1, h: 0.31, rectRadius: 0.04, fill: { color: ly.c } });
    s.addText(t[0], { x: 6.55, y: 2.42 + i * 0.375, w: 3.9, h: 0.31, valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(ly.wk.split("·")[0], { x: 10.6, y: 2.42 + i * 0.375, w: 1.9, h: 0.31, valign: "middle", fontFace: F, fontSize: 9.5, bold: true, color: C.primDeep, margin: 0 });
  });
  band(p, s, "기준 그림 2호 완성 — 같은 그림, 다른 어휘력: 예고였던 4개도 이제 본문이다", { y: 6.62 });
  s.addNotes("좌: 3주 S59의 이름 판. 우: 오늘 3장의 라벨 판. 15주치 색이 전부 등장하는 유일한 슬라이드.");
}

// ---------- S15 함수 카드 ① 위 계층 (4~8주)
{
  const s = p.addSlide();
  frame(p, s, { block: "함수 카드 ① — 위 계층", type: "T3", title: "위 계층 카드 — 단계 × 함수 × 구조체 × 파일 (4~8주)", n: 17, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["주", "계층", "핵심 함수", "구조체", "파일"],
    colW: [0.95, 2.5, 3.6, 2.28, 3.0],
    fs: 12, rowH: 0.72,
    rows: [
      ["4주", "② Tokenizer", "sqlite3GetToken · keywordCode", "Token {z,n}", "tokenize.c · keywordhash.h"],
      ["5주", "③ Parser", "sqlite3RunParser · 파서 액션", "Parse · Select · Expr", "parse.y → parse.c"],
      ["6주", "④ CodeGen", "lookupName · sqlite3ExprCode", "Table · Column", "resolve.c · expr.c · build.c"],
      ["7주", "⑤ VDBE", "sqlite3VdbeExec (case OP_*)", "Vdbe · Mem · 커서", "vdbe.c · opcodes.h(생성)"],
      ["8주", "④ 함수 확장", "helloFunc · FUNCTION() 등록", "FuncDef", "func.c"],
    ],
  });
  band(p, s, "⑤행의 opcodes.h는 생성물 — 44장 생성물 총결에서 다시", { y: 6.15 });
  s.addNotes("5행 전부 강의에서 직접 발죽한 함수들 — 함수명으로 소스에서 grep하면 그 주차로 돌아간다.");
}

// ---------- S16 함수 카드 ② 아래 계층 (9~12주)
{
  const s = p.addSlide();
  frame(p, s, { block: "함수 카드 ② — 아래 계층", type: "T3", title: "아래 계층 카드 — 플래너부터 VFS까지 (9~12주)", n: 18, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["주", "계층", "핵심 함수", "구조체", "파일"],
    colW: [0.95, 2.5, 3.6, 2.28, 3.0],
    fs: 12, rowH: 0.72,
    rows: [
      ["9주", "④ 플래너", "whereLoopAdd · 비용(LogEst)", "WhereLoop · Index", "where.c · wherecode.c"],
      ["10주", "⑥ B-Tree", "Moveto · balance(balances)", "BtCursor · BtShared", "btree.c (11,658줄 최대)"],
      ["11주", "⑦ Pager", "PagerGet · 커밋 파이프라인", "Pager · PgHdr", "pager.c · wal.c"],
      ["12주", "⑧ VFS", "unixRead 등 io_methods", "sqlite3_vfs · sqlite3_io_methods", "os_unix.c · vfstrace.c"],
    ],
  });
  band(p, s, "9주 플래너는 '⑤→⑥ 사이의 비용 계산' — 우리 쿼리는 rowid로 비교 없이 즉답", { y: 5.6 });
  s.addNotes("13주 vtab(sqlite3_module)은 47장 확장점 총표에서 합류. 줄 수는 2주 실측.");
}

// ---------- D2 섹션: 세 번의 변경, 한 흐름으로 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 4, title: "세 번의 변경, 한 흐름으로", bridge: "그림의 모든 단어를 안다", q: "확장점 4종의 공통점은 무엇인가?", n: 19, total: T, weekLabel: WK });
}

// ---------- S17 세 변경 개관
{
  const s = p.addSlide();
  frame(p, s, { block: "세 번의 변경 — 총집", type: "T6+T3", title: "세 변경 개관 — 고친 곳 3곳, 관찰 1곳", n: 20, total: T, weekLabel: WK });
  const ch = [
    ["변경 1 · 키워드", "tool/mkkeywordhash.c", "+1줄 — 표에 1행", "4주", LAYERS[1]],
    ["변경 2 · 문법", "src/parse.y", "+1줄 — 선택지 1개", "5주", LAYERS[2]],
    ["변경 3 · 함수", "src/func.c", "+9줄 — 본체 8+등록 1", "8주", LAYERS[3]],
    ["변경 4 · 관찰", "vfstrace 빌드", "0줄 — 감싸기(shim)", "12주", LAYERS[7]],
  ];
  ch.forEach((c, i) => {
    const x = MAR + i * 3.12, y = 1.7;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 2.9, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: c[4].c, width: 1.5 }, shadow: shadow() });
    s.addText(c[0], { x: x + 0.2, y: y + 0.2, w: 2.55, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: y + 0.72, w: 2.55, h: 0.35, fontFace: MONO, fontSize: 11, bold: true, color: C.text, margin: 0 });
    s.addText(c[2], { x: x + 0.2, y: y + 1.3, w: 2.55, h: 0.8, fontFace: F, fontSize: 13, bold: true, color: c[4].darkTx ? "6B5206" : c[4].c, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.2, y: y + 2.25, w: 1.1, h: 0.38, rectRadius: 0.05, fill: { color: c[4].c } });
    s.addText(c[3], { x: x + 0.2, y: y + 2.25, w: 1.1, h: 0.38, align: "center", valign: "middle", fontFace: F, fontSize: 11, bold: true, color: c[4].darkTx ? "241D04" : "FFFFFF", margin: 0 });
  });
  rows3(p, s, [
    { lead: "세 번은 '고침' — 키워드·문법·함수, 모두 표·규칙·등록이라는 데이터", desc: "코드 경로는 한 줄도 새로 안 만들었다" },
    { lead: "네 번째는 '관찰' — 소스 0줄, 빌드 플래그 하나로 보는 능력 확장", desc: "18~25장이 네 diff를 차례로 재생한다" },
  ], { y: 4.95, rowH: 0.85 });
  s.addNotes("확장점 비교 그림(8·12주)의 재생 판. 다음 8장은 각 diff → 교훈 쌍.");
}

// ---------- S18 변경 1 키워드 diff 재생
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 1 — 4주 48장 재생", type: "T6+T3", title: "변경 1: 키워드 diff — mkkeywordhash 1줄", n: 21, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 3.0, size: 12.5,
    lines: [
      "$ git apply patches/week04-keyword.patch",
      "$ git diff --stat",
      " tool/mkkeywordhash.c | 1 +",
      "",
      "  static Keyword aKeywordTable[] = {",
      "    { \"ABORT\",      \"TK_ABORT\",   CONFLICT|TRIGGER, 0 },",
      "+   { \"PANGYO\",     \"TK_EXPLAIN\", ALWAYS,           0 },",
      "    { \"ACTION\",     \"TK_ACTION\",  FKEY,             0 },",
      "    ...",
    ],
  });
  rows3(p, s, [
    { lead: "\"토큰은 되지만 파싱은 안 된다\"", desc: "적용 전 unrecognized token → 적용 후 near \"PANGYO\": syntax error — 에러 문장이 바뀌는 것 자체가 인식의 증거" },
    { lead: "기존 토큰(TK_EXPLAIN) 재사용", desc: "TK_ 번호가 밀리지 않게 — 4주의 신중한 선택 (부록 시연 1)" },
  ], { y: 4.95, rowH: 0.85 });
  s.addNotes("실패가 포인트였던 시연: 토크나이저(인식)와 파서(수용)의 경계를 에러 메시지로 증명.");
}

// ---------- S19 변경 1 교훈
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 1 — 교훈", type: "T2", title: "변경 1 교훈 — 원본을 고치면 생성기가 일한다", n: 22, total: T, weekLabel: WK });
  const st = [["mkkeywordhash.c", "사람이 쓴 키워드 표 +1행 — 원본만 손대고"], ["keywordhash.h", "make가 생성기 재실행 → 완전 해시 재계산(표 127)"], ["tokenize.o", "의존 선언(main.mk 1358행)이 재컴파일까지 연쇄"]];
  st.forEach((t, i) => {
    const x = MAR + i * 3.12, y = 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 0.85, rectRadius: 0.07, fill: { color: C.tint }, shadow: shadow() });
    s.addText(t[0], { x: x + 0.18, y, w: 2.6, h: 0.85, valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.14, y: y + 0.92, w: 2.7, h: 0.75, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
    if (i < 2) arrow(p, s, x + 2.97, y + 0.42, x + 3.1, y + 0.42, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "생성물을 직접 고치지 않는다", desc: "keywordhash.h가 아니라 mkkeywordhash.c — 1·2주 원칙의 실연 (다음 장의 문법도 같은 규칙)" },
  ], { y: 4.35, rowH: 0.9 });
  band(p, s, "확장점의 형태: '데이터 표 1행' — 코드 경로는 그대로", { y: 5.6 });
  s.addNotes("make 연쇄는 4주 49장(생성 규칙 main.mk 1487행) 재생. 생성기가 세계를 다시 계산한다.");
}

// ---------- S20 변경 2 문법 diff 재생
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 2 — 5주 52장 재생", type: "T6+T3", title: "변경 2: 문법 diff — parse.y 규칙 1줄", n: 23, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.7, size: 12.5,
    lines: [
      "$ git apply patches/0002-keyword-grammar.patch",
      "$ git diff --stat && git diff src/parse.y | head -6",
      " src/parse.y | 2 +-",
      "-expr(A) ::= expr(A) PLUS|MINUS(OP) expr(Y).        /* 1361행 */",
      "+expr(A) ::= expr(A) PLUS|MINUS|MYKW(OP) expr(Y).",
      "                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}",
    ],
  });
  card(p, s, { x: MAR, y: 4.65, w: 12.33, h: 1.05, fill: C.tint, title: "4주 키워드의 완성 — PANGYO가 MYKW 자리에 들어가면 그제야 쿼리가 실행된다", tY: 4.9, ts: 14.5 });
  band(p, s, "기존 규칙의 선택지에 이름 하나 — 액션 재사용, 우선순위(%left PLUS MINUS)도 그대로 상속", { y: 5.95 });
  s.addNotes("변경 1과 2가 한 쌍: 인식(4주) → 수용(5주). MYKW는 자리표시자 표기라는 점 5주와 동일.");
}

// ---------- S21 변경 2 교훈
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 2 — 교훈", type: "T2", title: "변경 2 교훈 — 규칙+액션, 생성기가 충돌을 검사한다", n: 24, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "문법과 액션은 한 몸", desc: "parse.y의 {액션}이 그 자리에서 돌 C 코드 — 문서이자 프로그램 (5주)" },
    { lead: "lemon이 검사한다", desc: "재생성 시 침묵 = 통과 — 우선순위 누락 패치에서는 충돌 보고를 직접 목격(5주 38장)" },
    { lead: "여전히 1줄", desc: "선택지 나열에 이름 추가 — 액션·우선순위는 상속, 새 경로 없음" },
  ], { rowH: 1.25 });
  band(p, s, "문법 추가의 안전장치가 '기계'에 있다 — 손으로 parse.c를 고치는 세계와의 차이", { y: 5.75 });
  s.addNotes("생성기 확장의 일반론: 입력(규칙)만 바꾸면 검증·생성은 도구 몫 — 44장 생성물 총결로 연결.");
}

// ---------- S22 변경 3 함수 diff 재생
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 3 — 8주 43·44장 재생", type: "T6+T3", title: "변경 3: 함수 diff — func.c 8+1줄", n: 25, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 3.15, size: 12.5,
    lines: [
      "$ git apply patches/week08-hello.patch",
      "$ git diff --stat",
      " src/func.c | 9 +",
      "",
      "+static void helloFunc(sqlite3_context *context, int argc,",
      "+                      sqlite3_value **argv){",
      "+  const unsigned char *zArg = sqlite3_value_text(argv[0]);",
      "+  ... sqlite3_snprintf(zBuf, \"hello, %s\", zArg); ...",
      "+}",
      "+    FUNCTION(hello,              1, 0, 0, helloFunc        ),",
    ],
  });
  rows3(p, s, [
    { lead: "absFunc의 복제품", desc: "서명(xSFunc 계약) 동일 — 인자 얻기 → 결과 돌려주기 (8주 23~25장)" },
  ], { y: 5.1, rowH: 0.85 });
  band(p, s, "본체 8줄 + 등록 1줄 — 세 변경 중 '유일하게 새 C 함수'가 등장하는 diff", { y: 6.15 });
  s.addNotes("29장에서 이 시연을 30초 재생. 인자 에러 캡처(wrong number of arguments)까지 8주에 준비됨.");
}

// ---------- S23 변경 3 교훈
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 3 — 교훈", type: "T2", title: "변경 3 교훈 — 등록 테이블, 나머지 계층은 무료", n: 26, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "등록 = 데이터 1행", desc: "FUNCTION() 매크로가 FuncDef{name, nArg=1, xSFunc} 초기화 — 리스트에 행 하나" },
    { lead: "어느 계층도 hello를 모른다", desc: "토크나이저(TK_FUNCTION 그대로)·파서·플래너·VDBE — 수정 0줄" },
    { lead: "실행기는 포인터만 부른다", desc: "(*pCtx->pFunc->xSFunc)(…) — 그 포인터가 absFunc인지 helloFunc인지 알 방법도 없다" },
  ], { rowH: 1.2 });
  band(p, s, "가장 쉬운 변경이 가장 깊은 교훈 — 확장은 '새 경로'가 아니라 '새 데이터'", { y: 5.7 });
  s.addNotes("8주 30장 논리의 회수. 등록 테이블 패턴은 Redis(37장)·Lua(34장)에서 재발견된다.");
}

// ---------- S24 변경 4 VFS 빌드 재생
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 4 — 12주 재생", type: "T6+T3", title: "변경 4: VFS 빌드 재생 — 플래그 하나, 소스 0줄", n: 27, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.4, size: 12.5,
    lines: [
      "$ make clean && make \\",
      "    SQLITE_CFLAGS=-DSQLITE_ENABLE_VFSTRACE   # (구조)",
      "$ ./sqlite3 -vfstrace test.db 'SELECT b FROM t WHERE a=2;' | head",
      "unix.xOpen(name=test.db) ...",
      "unix.xLock(test.db,SHARED) ...",
    ],
  });
  rows3(p, s, [
    { lead: "소스 변경 0줄", desc: "ext/misc/vfstrace.c(1,211줄 실측)가 이미 트리 안에 — 셸이 -vfstrace 옵션으로 등록" },
    { lead: "로그 형식은 원문 실측", desc: "\"%s.xRead(%s,n=%d,ofst=%lld)\" — vfstrace.c:400행의 printf 서식 그대로" },
  ], { y: 4.35, rowH: 0.9 });
  band(p, s, "패치가 아니라 빌드 — 부록 시연 4호, 되돌리기도 빌드 한 번", { y: 6.3 });
  s.addNotes("빌드 명령은 (구조) 표기 — 플래그명·셸 옵션·로그 서식만 원문 기준. 상세 로그는 30장.");
}

// ---------- S25 변경 4 교훈
{
  const s = p.addSlide();
  frame(p, s, { block: "변경 4 — 교훈", type: "T2", title: "변경 4 교훈 — 감싸기(shim): 관찰도 확장이다", n: 28, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "모든 메서드: 로그 → 원본 위임", desc: "vfstraceRead도 결국 p->pReal->pMethods->xRead(...) 호출 — 인터페이스를 감싸서 끼워 든다" },
    { lead: "동작 변경 0줄로 '보이는' SQLite", desc: "디버깅·수업 교재(12주 로그 해석 과제)의 기반 — 관찰 가능성도 설계" },
    { lead: "같은 아이디어의 친척들", desc: "test_vfs(장애 주입, 14주 연결) · memdb(:memory:의 실체) — 인터페이스가 있으면 감쌀 수 있다" },
  ], { rowH: 1.2 });
  band(p, s, "13주 vtab(sqlite3_module)과 함께 — 인터페이스 '뒤'에 서는 자리가 곧 확장점", { y: 5.7 });
  s.addNotes("shim 개념은 40장 공통 패턴(함수 포인터)의 한 갈래. 12주 41~45장 재생 요약.");
}

// ---------- S26 세 diff 나란히 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "세 번의 변경 — 비교판", type: "T4", title: "세 diff 나란히 — 1줄 · 1줄 · 9줄 · 0줄", n: 29, total: T, weekLabel: WK });
  const d = [
    ["+1줄", "키워드", "mkkeywordhash.c", "표에 1행 → 생성기", "4주"],
    ["+1줄", "문법", "parse.y", "선택지 1개 → lemon", "5주"],
    ["+9줄", "함수", "func.c", "본체 8 + 등록 1", "8주"],
    ["0줄", "관찰", "vfstrace 빌드", "감싸기 — 플래그만", "12주"],
  ];
  d.forEach((c, i) => {
    const x = MAR + i * 3.12, y = 1.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 3.4, rectRadius: 0.08, fill: { color: i === 3 ? C.accentSoft : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(c[0], { x: x + 0.2, y: y + 0.18, w: 2.55, h: 0.9, fontFace: F, fontSize: 40, bold: true, color: i === 3 ? C.accentText : C.prim, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: y + 1.18, w: 2.55, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.text, margin: 0 });
    s.addText(c[2], { x: x + 0.2, y: y + 1.66, w: 2.55, h: 0.35, fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(c[3], { x: x + 0.2, y: y + 2.12, w: 2.55, h: 0.65, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
    chip(s, x + 0.2, y + 2.85, 1.0, c[4], C.prim, C.white);
  });
  band(p, s, "코드량이 아니라 '자리'가 난이도다 — 넷 중 셋은 표·규칙·등록이라는 데이터였다 (기준 그림)", { y: 5.5 });
  s.addNotes("한 장 비교판 — 26~28장이 세 장으로 이어지는 요약. 0줄 강조(주황 배경)는 '관찰'의 차별화.");
}

// ---------- S27 확장점의 공통점
{
  const s = p.addSlide();
  frame(p, s, { block: "세 번의 변경 — 패턴", type: "T2", title: "확장점의 공통점 — 3패턴으로 수렴한다", n: 30, total: T, weekLabel: WK });
  const pt = [
    ["테이블 등록", "FUNCTION(hello,…) · aKeywordTable[] · redisCommandTable", "이름→구현 대응을 데이터로", "8주·4주·(Redis)"],
    ["함수 포인터", "xSFunc · xRead · sqlite3_module", "호출자는 구현을 모른다", "8·12·13주"],
    ["생성기 입력", "parse.y → lemon · 키워드표 → mkkeywordhash", "검증·생성은 도구 몫", "4·5주"],
  ];
  pt.forEach((t, i) => {
    const y = 1.72 + i * 1.32;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.14, rectRadius: 0.08, fill: { color: i === 0 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.28, y: y + 0.12, w: 0.8, h: 0.85, fontFace: F, fontSize: 30, bold: true, color: C.primMid, margin: 0 });
    s.addText(t[0], { x: MAR + 1.2, y: y + 0.12, w: 2.9, h: 0.5, fontFace: F, fontSize: 16.5, bold: true, color: C.text, margin: 0 });
    s.addText(t[2], { x: MAR + 1.2, y: y + 0.62, w: 3.6, h: 0.4, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
    s.addText(t[1], { x: MAR + 5.0, y, w: 5.6, h: 1.14, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    chip(s, MAR + 10.75, y + 0.38, 1.35, t[3], C.prim, C.white, 0.36, 9.5);
  });
  band(p, s, "패턴 3개가 18~25장의 네 변경 전부를 설명한다 — 외운 것이 아니라 재발견하는 중", { y: 5.85 });
  s.addNotes("redisCommandTable은 35~37장 예고. 이 3패턴이 '다른 코드베이스' 스케치의 렌즈가 된다.");
}

// ---------- S28 계층을 안 뚫었다 (지도)
{
  const s = p.addSlide();
  frame(p, s, { block: "세 번의 변경 — 지도", type: "T4", title: "계층을 안 뚫었다 — 변경 4종은 '옆'이거나 '아래'였다", n: 31, total: T, weekLabel: WK });
  layerStack(p, s, { x: 3.7, y0: 2.02, lw: 7.5, compact: true, sql: false, hl: [99] });
  const co = [
    ["변경 1 · 키워드", "tool/mkkeywordhash.c — ②의 '생성기' 옆", 1],
    ["변경 2 · 문법", "src/parse.y — ③의 '원본' 옆", 2],
    ["변경 3 · 함수", "func.c 등록 리스트 — ④ '안'의 데이터", 3],
    ["변경 4 · 관찰", "vfstrace — ⑧와 같은 계약을 감싼 '아래'", 7],
  ];
  co.forEach((c, i) => {
    const y = 1.95 + i * 1.22, ly = LAYERS[c[2]];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 2.95, h: 1.05, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: ly.c, width: 1.5 } });
    s.addText([
      { text: c[0], options: { fontFace: F, fontSize: 12.5, bold: true, color: C.primDeep, breakLine: true } },
      { text: c[1], options: { fontFace: F, fontSize: 9.5, color: C.muted } },
    ], { x: MAR + 0.15, y, w: 2.65, h: 1.05, valign: "middle", margin: 0 });
    const lyY = 2.02 + c[2] * 0.535 + 0.24;
    arrow(p, s, 3.48, y + 0.52, 3.66, lyY, { color: ly.c, width: 2 });
  });
  s.addNotes("단방향 원칙(2주 31장)의 실증: 어떤 변경도 계층 경계를 넘는 수정을 요구하지 않았다.");
}

// ---------- S29 시연 재생 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 재생 ①", type: "T6", title: "재생 ① — SELECT hello('world'); (30초)", n: 32, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 1.6, size: 13,
    lines: [
      "$ ./build/sqlite3 :memory: \"SELECT hello('world');\"",
      "hello, world",
    ],
  });
  rows3(p, s, [
    { lead: "지나온 길", desc: "GetToken(TK_FUNCTION) → 파서(Expr) → FuncDef 해시 조회 → sqlite3VdbeExec → (*xSFunc)(…)" },
    { lead: "회수 질문", desc: "이 한 줄이 어느 계층 몇 개를 지나는가? — 답은 등록 1줄이 나머지 전부를 무료로 만든 것" },
  ], { y: 3.6, rowH: 1.0 });
  band(p, s, "8주 패치는 오늘도 트리에 보관 중 — patches/week08-hello.patch (부록 시연 3)", { y: 5.85 });
  s.addNotes("30초 컷: 적용된 트리에서 한 줄 실행만. 실패 없는 시연이 이 시연의 미학(8주).");
}

// ---------- S30 시연 재생 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 재생 ②", type: "T6", title: "재생 ② — vfstrace 로그 3줄 (30초)", n: 33, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.15, size: 12.5,
    lines: [
      "$ ./sqlite3 -vfstrace test.db 'SELECT b FROM t WHERE a=2;' 2>&1 | head",
      "unix.xOpen(name=test.db)                    — 12주 시연 재생",
      "unix.xLock(test.db,SHARED)",
      "unix.xRead(test.db,n=100,ofst=0)            — 1페이지(헤더)",
      "unix.xRead(test.db,n=4096,ofst=4096)        — 2페이지(root=2)",
    ],
  });
  rows3(p, s, [
    { lead: "xRead 4096 = 한 페이지", desc: "10주 파일 포맷과 정확히 일치 — 페이지 크기·root=2가 로그에 그대로 보인다" },
    { lead: "형식은 원문 실측", desc: "vfstrace.c:400행 printf 서식 — 로그 줄은 (예시), 서식과 페이지 산술은 실측" },
  ], { y: 4.15, rowH: 0.95 });
  band(p, s, "3장 그림의 바닥 unixRead이 로그로 눈에 보인다 — 관찰 확장의 실감", { y: 6.15 });
  s.addNotes("30초 컷: grep xRead 하나. 12주 시연 ②~④의 압축 재생.");
}

// ---------- D3 섹션: 다른 코드베이스로 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 4, title: '다른 코드베이스로', bridge: '확장의 문법을 정리했다', q: '이 방법론은 다른 프로젝트에서도 되나?', n: 34, total: T, weekLabel: WK });
}

// ---------- S31 방법론 일반화 선언
{
  const s = p.addSlide();
  frame(p, s, { block: "일반화 — 선언", type: "T2", title: "방법론 일반화 — 1주 4단계는 SQLite가 아니다", n: 35, total: T, weekLabel: WK });
  const steps = [["지도", "저장소·디렉터리·생성물 구분"], ["진입점", "main·API·명령 하나"], ["계층", "모듈 경계·계약·색"], ["변경", "가장 쉬운 확장 한 번"]];
  steps.forEach((st, i) => {
    const x = MAR + i * 3.12, y = 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 1.7, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
    s.addText(`${i + 1} ${st[0]}`, { x: x + 0.2, y: y + 0.22, w: 2.55, h: 0.5, fontFace: F, fontSize: 19, bold: true, color: C.white, margin: 0 });
    s.addText(st[1], { x: x + 0.2, y: y + 0.82, w: 2.55, h: 0.7, fontFace: F, fontSize: 12, color: "C9DCEC", margin: 0 });
    if (i < 3) arrow(p, s, x + 2.97, y + 0.85, x + 3.1, y + 0.85, { width: 2.5 });
  });
  s.addText("이 4단계를 아는 코드베이스에 그대로 적용한다 — 다음 3연의 스케치:", { x: MAR, y: 3.85, w: 12.33, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.text, margin: 0 });
  const sk = [["Lua", "스크립트 언어 VM", "소스→바이트코드→VM"], ["Redis", "서버·명령 테이블", "루프→명령→자료구조"], ["Linux 커널", "VFS 서브시스템", "syscall→추상화→드라이버"]];
  sk.forEach((k, i) => {
    const x = MAR + i * 3.12, y = 4.45;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 1.5, rectRadius: 0.08, fill: { color: C.tint }, shadow: shadow() });
    s.addText(k[0], { x: x + 0.2, y: y + 0.16, w: 2.55, h: 0.45, fontFace: F, fontSize: 17, bold: true, color: C.primDeep, margin: 0 });
    s.addText(k[1], { x: x + 0.2, y: y + 0.66, w: 2.55, h: 0.35, fontFace: F, fontSize: 12, color: C.text, margin: 0 });
    s.addText(k[2], { x: x + 0.2, y: y + 1.05, w: 2.55, h: 0.32, fontFace: MONO, fontSize: 9.5, color: C.muted, margin: 0 });
  });
  band(p, s, "스케치는 '개념 구조 그림' — 외부 코드 발취 없이, 강의 예고의 성격으로", { y: 6.25 });
  s.addNotes("31~40장이 방법론 일반화 파트. 발취 금지 원칙 재확인 — 그림은 진입점·테이블·계층 매핑만.");
}

// ---------- S32 스케치 ① Lua 구조
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ① Lua", type: "T4", title: "스케치 ① Lua — 파서 → 바이트코드 → VM", n: 36, total: T, weekLabel: WK });
  s.addText("Lua", { x: 0.7, y: 1.62, w: 4.4, h: 0.32, align: "center", fontFace: F, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  s.addText("SQLite", { x: 7.9, y: 1.62, w: 4.4, h: 0.32, align: "center", fontFace: F, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  const pairs = [
    [["llex·lparser", "어휘 분석·파싱", C.tint], ["② Tokenizer ③ Parser", "tokenize.c · parse.y", LAYERS[2]]],
    [["lcode", "바이트코드 생성", C.tint], ["④ Code Generator", "expr.c · select.c", LAYERS[3]]],
    [["luaV_execute", "가상머신 실행", C.tint], ["⑤ VDBE", "vdbe.c — sqlite3VdbeExec", LAYERS[4]]],
  ];
  pairs.forEach((pr, i) => {
    const y = 2.05 + i * 1.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y, w: 4.4, h: 0.95, rectRadius: 0.07, fill: { color: pr[0][2] }, line: { color: C.line, width: 1 } });
    s.addText(pr[0][0], { x: 0.9, y: y + 0.1, w: 4.0, h: 0.42, fontFace: MONO, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
    s.addText(pr[0][1], { x: 0.9, y: y + 0.54, w: 4.0, h: 0.32, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.9, y, w: 4.4, h: 0.95, rectRadius: 0.07, fill: { color: pr[1][2].c } });
    s.addText(pr[1][0], { x: 8.1, y: y + 0.1, w: 4.0, h: 0.42, fontFace: MONO, fontSize: 13, bold: true, color: pr[1][2].darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(pr[1][1], { x: 8.1, y: y + 0.54, w: 4.0, h: 0.32, fontFace: MONO, fontSize: 10, color: pr[1][2].darkTx ? "3E3208" : "EAF2FB", margin: 0 });
    arrow(p, s, 5.15, y + 0.48, 7.85, y + 0.48, { width: 2 });
  });
  s.addText("← 등가 매핑 →", { x: 5.3, y: 1.62, w: 2.45, h: 0.32, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  band(p, s, "SQLite의 8계층 중 ②~⑤가 하나의 언어 처리기다 — Lua가 그 무늬의 가장 작은 예다", { y: 5.85 });
  s.addNotes("개념 구조 그림(외부 발취 없음). Lua 파일명·함수명은 널리 알려진 구조 — 다음 장 지도로 검증 과제.");
}

// ---------- S33 Lua 지도
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ① Lua", type: "T2", title: "Lua 지도 — lapi·lparser·lvm으로 가는 질문 4개", n: 37, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["질문", "Lua의 답", "SQLite에서 만난 곳"],
    colW: [3.4, 4.6, 4.33],
    fs: 12.5, rowH: 0.62,
    rows: [
      ["입력은 어디서?", "lua_load — 청크 컴파일", "sqlite3_prepare_v2 (3주)"],
      ["상태는 누가?", "lua_State (불투명)", "sqlite3·Parse 핸들 (2주)"],
      ["확장은 어디?", "C 함수 등록 (다음 장)", "FUNCTION() 등록 테이블 (8주)"],
      ["실행은 누가?", "luaV_execute — VM 루프", "sqlite3VdbeExec (7주)"],
    ],
  });
  band(p, s, "지도·진입점 찾기 실습 — 과제: 저장소에서 이 4개 답을 직접 grep로 확인", { y: 5.3 });
  s.addNotes("실습 과제 슬라이드: lua는 소스가 작아(수만 줄) 정독 부담이 적음 — 방법론 4단계 훈련용 최적.");
}

// ---------- S34 Lua 쉬운 변경
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ① Lua", type: "T2", title: "Lua 쉬운 변경 — C 함수 등록, 8주와 같은 모양", n: 38, total: T, weekLabel: WK });
  const f = [["C 함수", "xSFunc 서명과 같은 계약", C.tint], ["등록", "lua_pushcfunction → 표에 진입", C.tint2], ["호출", "스크립트에서 이름으로 — VM은 포인터만", C.tint]];
  f.forEach((b, i) => {
    const x = 1.2 + i * 3.8, y = 2.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.3, h: 1.3, rectRadius: 0.08, fill: { color: b[2] }, shadow: shadow() });
    s.addText(b[0], { x: x + 0.2, y: y + 0.16, w: 2.9, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
    s.addText(b[1], { x: x + 0.2, y: y + 0.66, w: 2.9, h: 0.55, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.32, y + 0.65, x + 3.78, y + 0.65, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "FUNCTION(hello,…)의 Lua 판", desc: "이름·함수 포인터를 등록 테이블에 넣으면 나머지(파싱·실행)는 무료 — 23장 교훈의 재발견" },
    { lead: "과제", desc: "func.c 9줄의 경험을 그대로 옮겨 'hello' C 함수를 Lua에 등록해 보기" },
  ], { y: 3.8, rowH: 0.95 });
  band(p, s, "확장점 패턴 3종(27장) 중 '테이블 등록' — 어느 코드베이스에서든 첫 후보", { y: 5.95 });
  s.addNotes("API 이름 수준의 개념 소개(코드 발취 아님). 58장 '다음에 읽을 코드' 후보로 추천.");
}

// ---------- S35 스케치 ② Redis 구조
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ② Redis", type: "T4", title: "스케치 ② Redis — 이벤트 루프 → 명령 테이블 → 자료구조", n: 39, total: T, weekLabel: WK });
  const f = [["main", "서버 기동·설정"], ["aeMain", "이벤트 루프 (epoll)"], ["processCommand", "명령 파싱·조회"], ["명령 테이블", "이름→func 포인터"], ["addReply", "응답 버퍼→소켓"]];
  const bw = 2.28, gap2 = 0.2, y0 = 2.0;
  f.forEach((b, i) => {
    const x = MAR + i * (bw + gap2);
    const hot = i === 3;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: 1.25, rectRadius: 0.08, fill: { color: hot ? C.accent : C.tint }, shadow: shadow() });
    s.addText(b[0], { x: x + 0.14, y: y0 + 0.16, w: bw - 0.28, h: 0.45, fontFace: MONO, fontSize: 13, bold: true, color: hot ? C.white : C.primDeep, margin: 0 });
    s.addText(b[1], { x: x + 0.14, y: y0 + 0.66, w: bw - 0.28, h: 0.5, fontFace: F, fontSize: 10.5, color: hot ? "FFE9C8" : C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.01, y0 + 0.62, x + bw + gap2 - 0.01, y0 + 0.62, { width: 2 });
  });
  rows3(p, s, [
    { lead: "이벤트 루프 = shell의 while", desc: "입력을 받아 한 줄씩 처리한다 — process_input과 같은 자리" },
    { lead: "명령 테이블 = FUNCTION() 등록", desc: "이름·인자 수·플래그·함수 포인터 — get/set도 테이블의 한 행" },
    { lead: "자료구조 = 하부 계층", desc: "문자열(sds)·해시(dict)·리스트 — B-Tree·Pager에 대응하는 '밑'" },
  ], { y: 3.55, rowH: 0.88 });
  band(p, s, "구조 3층(루프·테이블·자료구조) — 확장점은 한눈에 명령 테이블 (37장)", { y: 6.3 });
  s.addNotes("개념 구조 그림. Redis의 '단일 스레드 이벤트 루프'는 sqlite3_step의 직렬 실행과 닮은 지점.");
}

// ---------- S36 Redis 진입점
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ② Redis", type: "T2", title: "Redis 진입점 — main → aeMain → processCommand", n: 40, total: T, weekLabel: WK });
  const e = [["main()", "설정·초기화 — 서버 구조체"], ["aeMain()", "이벤트 루프 — 멈추지 않는 while"], ["processCommand()", "명령 실행 — 테이블 조회 지점"]];
  e.forEach((b, i) => {
    const y = 1.75 + i * 1.35;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.6, y, w: 4.6, h: 1.05, rectRadius: 0.08, fill: { color: i === 2 ? C.accent : C.prim }, shadow: shadow() });
    s.addText(b[0], { x: 1.85, y: y + 0.12, w: 4.1, h: 0.45, fontFace: MONO, fontSize: 15, bold: true, color: C.white, margin: 0 });
    s.addText(b[1], { x: 1.85, y: y + 0.58, w: 4.1, h: 0.36, fontFace: F, fontSize: 11.5, color: i === 2 ? "FFE9C8" : "C9DCEC", margin: 0 });
    if (i < 2) arrow(p, s, 3.9, y + 1.07, 3.9, y + 1.33, { width: 2.5 });
  });
  card(p, s, { x: 6.9, y: 1.75, w: 5.93, h: 1.55, fill: C.tint, title: "SELECT는 어디에 해당?", body: "명령 조회+실행이 한 몸 — prepare와 step이\n합쳐진 모양 (컴파일 분리 없음 = 인터프리터형)", tY: 1.95, ts: 14 });
  card(p, s, { x: 6.9, y: 3.55, w: 5.93, h: 1.55, fill: C.tint2, title: "찾는 법은 3주와 동일", body: "진입점에서 스택을 따라 내려가면\n테이블이 먼저 나타난다 — gdb 없이 코드만으로", tY: 3.75, ts: 14 });
  band(p, s, "코드베이스마다 '진입점의 문'은 다르지만 찾는 질문은 같다 — 어디서 입력을 받나", { y: 5.6 });
  s.addNotes("3주 T5 템플릿의 이식: 스택 추적 관점. Redis는 실행 파일 하나(main)라 진입점이 더 쉬움.");
}

// ---------- S37 Redis 쉬운 변경
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ② Redis", type: "T2", title: "Redis 쉬운 변경 — 명령 테이블, 등록 패턴 재발견", n: 41, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 6.0, h: 3.1, fill: C.tint, title: "SQLite — func.c (8주)", ts: 16, tY: 1.98 });
  s.addText("FUNCTION(hello, 1, 0, 0, helloFunc)\n\n이름 · 인자 수 · 플래그 · 함수 포인터\n→ 초기화 리스트 1행", { x: MAR + 0.3, y: 2.55, w: 5.4, h: 1.7, fontFace: MONO, fontSize: 12, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  card(p, s, { x: 6.8, y: 1.75, w: 6.03, h: 3.1, fill: C.tint2, title: "Redis — 명령 테이블", ts: 16, tY: 1.98 });
  s.addText("{ \"get\", getCommand, ... , 플래그 }\n\n이름 · 함수 포인터 · 인자 규칙·플래그\n→ 테이블 1행 (구조 요약)", { x: 7.1, y: 2.55, w: 5.5, h: 1.7, fontFace: MONO, fontSize: 12, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  rows3(p, s, [
    { lead: "같은 모양, 다른 서버", desc: "SQL 함수 추가 vs 명령 추가 — 둘 다 '테이블에 행'이고 나머지 계층은 무료 (23장)" },
  ], { y: 5.15, rowH: 0.9 });
  band(p, s, "한 번 배운 확장 패턴은 이식 가능하다 — 이것이 일반화의 증거 1호", { y: 6.2 });
  s.addNotes("Redis 표 항목은 (구조 요약) — 발취 아님. Lua(34장)·Redis·커널(39장)까지 등록 패턴 3연.");
}

// ---------- S38 스케치 ③ 리눅스 커널
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ③ 리눅스 커널", type: "T4", title: "스케치 ③ 리눅스 커널 — 서브시스템 하나: VFS", n: 42, total: T, weekLabel: WK });
  s.addText("리눅스 커널", { x: 0.7, y: 1.62, w: 4.9, h: 0.32, align: "center", fontFace: F, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  s.addText("SQLite", { x: 7.2, y: 1.62, w: 4.9, h: 0.32, align: "center", fontFace: F, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  const rows = [
    [["시스템 콜 read/write", "응용이 부르는 문", C.tint], ["① Interface (API)", "sqlite3_step · exec", LAYERS[0]]],
    [["VFS 추상화", "file_operations 함수 포인터", C.tint], ["⑧ sqlite3_vfs·io_methods", "xRead·xLock·xSync", LAYERS[7]]],
    [["ext4·xfs·tmpfs", "같은 계약의 여러 구현", C.tint], ["unix·win·memdb", "VFS 등록 3+구현", LAYERS[7]]],
  ];
  rows.forEach((pr, i) => {
    const y = 2.05 + i * 1.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y, w: 4.9, h: 0.95, rectRadius: 0.07, fill: { color: pr[0][2] }, line: { color: C.line, width: 1 } });
    s.addText(pr[0][0], { x: 0.9, y: y + 0.1, w: 4.5, h: 0.42, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(pr[0][1], { x: 0.9, y: y + 0.54, w: 4.5, h: 0.32, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.2, y, w: 4.9, h: 0.95, rectRadius: 0.07, fill: { color: pr[1][2].c } });
    s.addText(pr[1][0], { x: 7.4, y: y + 0.1, w: 4.5, h: 0.42, fontFace: MONO, fontSize: 12, bold: true, color: pr[1][2].darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(pr[1][1], { x: 7.4, y: y + 0.54, w: 4.5, h: 0.32, fontFace: MONO, fontSize: 10, color: pr[1][2].darkTx ? "3E3208" : "EAF2FB", margin: 0 });
    arrow(p, s, 5.65, y + 0.48, 7.15, y + 0.48, { width: 2 });
  });
  s.addText("← 같은 무늬 →", { x: 5.6, y: 1.62, w: 1.6, h: 0.32, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  band(p, s, "커널 전체가 아니라 서브시스템 하나부터 — 지도 전략은 SQLite와 동일", { y: 5.85 });
  s.addNotes("커널은 규모가 다르지만 전략은 동일: 익숙한 단어(VFS)가 있는 곳부터. 발취 없음.");
}

// ---------- S39 커널 지도
{
  const s = p.addSlide();
  frame(p, s, { block: "스케치 ③ 리눅스 커널", type: "T2", title: "커널 지도 — 'VFS'라는 단어를 우리는 이미 안다", n: 43, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["커널의 개념", "역할", "SQLite에서 만난 곳"],
    colW: [3.3, 4.4, 4.63],
    fs: 12.5, rowH: 0.62,
    rows: [
      ["file_operations", "열린 파일의 메서드 표", "sqlite3_io_methods (12주 기준 그림 7호)"],
      ["register_filesystem", "파일시스템 등록", "sqlite3_vfs_register — 이름으로 등록"],
      ["mount", "계약을 실제 구현에 연결", "open에서 vfs_find로 연결 (2주 35장)"],
      ["페이지 캐시", "읽기·쓰기의 공통층", "pcache·pcache1 (11주·52장)"],
    ],
  });
  band(p, s, "익숙한 단어와 마주치는 곳에서 지도가 시작된다 — '이미 아는 것'이 나침반", { y: 5.3 });
  s.addNotes("file_operations ↔ io_methods 대응은 12주 두 표(기준 그림 7호)의 연장. 커널 VFS가 어원의 뿌리.");
}

// ---------- S40 공통 패턴 3사례 비교 표
{
  const s = p.addSlide();
  frame(p, s, { block: "일반화 — 정리", type: "T2", title: "공통 패턴 — 진입점·등록 테이블·계층은 어디에나", n: 44, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["프로젝트", "진입점", "등록 테이블", "계층 구조"],
    colW: [2.4, 3.4, 3.6, 2.93],
    fs: 12, rowH: 0.68,
    rows: [
      ["SQLite", "prepare_v2 · shell_exec", "FUNCTION() · 키워드 표 · sqlite3_vfs", "8계층 (기준 그림)"],
      ["Lua", "lua_load → VM", "C 함수 등록", "파서→코드→VM"],
      ["Redis", "main → aeMain", "명령 테이블", "루프→명령→자료구조"],
      ["Linux 커널", "시스템 콜", "file_operations·register", "서브시스템별 계층"],
    ],
  });
  band(p, s, "이 표 자체가 방법론 — 새 코드베이스에서 이 세 칸부터 채워 보라 (다음 장 체크리스트)", { y: 5.35 });
  s.addNotes("40장이 일반화 파트의 결론. 셋 다 '확장점을 읽는 자가 코드를 읽는다'(57장 ③문장)의 사례.");
}

// ---------- S41 코드 읽기 시작 체크리스트 10문항
{
  const s = p.addSlide();
  frame(p, s, { block: "일반화 — 체크리스트", type: "T2", title: "코드 읽기 시작 체크리스트 — 10문항", n: 45, total: T, weekLabel: WK });
  const items = [
    "저장소를 클론하고 릴리스 태그를 고정했는가",
    "직접 빌드해서 바이너리를 만져봤는가",
    "최상위 디렉터리 지도(용도별)를 그렸는가",
    "공개/내부 헤더 두 개를 찾았는가",
    "진입점 하나(main·API·명령)를 정했는가",
    "호출 스택을 도구로 확인했는가",
    "모듈 경계를 계층 그림·색으로 남겼는가",
    "생성되는 코드가 있는지 확인했는가",
    "확장점(등록 표·함수 포인터)을 찾았는가",
    "가장 쉬운 변경을 실제로 해봤는가",
  ];
  items.forEach((t, i) => {
    const col = i < 5 ? 0 : 1, row = i % 5;
    const x = MAR + col * 6.3, y = 1.7 + row * 0.9;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 0.56, h: 0.56, rectRadius: 0.08, fill: { color: C.tint }, line: { color: C.primMid, width: 1.25 } });
    s.addText(String(i + 1), { x, y, w: 0.56, h: 0.56, align: "center", valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t, { x: x + 0.74, y: y + 0.02, w: 5.3, h: 0.62, valign: "middle", fontFace: F, fontSize: 12.5, color: C.text, margin: 0 });
  });
  band(p, s, "1~10은 강의 15주의 순서 그대로 — 여러분의 다음 저장소에서도 같은 순서", { y: 6.3 });
  s.addNotes("각 항목은 강의에서 실제로 한 일: 태그 고정(1주)·빌드(1주)·지도(2주)·스택(3주)…변경(4주).");
}

// ---------- S42 SQLite로 배운 것 목록
{
  const s = p.addSlide();
  frame(p, s, { block: "일반화 — 회수", type: "T2", title: "\"SQLite로 배운 것\" 목록 — 셋으로 정리", n: 46, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.72, w: 3.95, h: 3.6, fill: C.tint, title: "구조", ts: 20, tY: 1.95 });
  s.addText("8계층 아키텍처\n기준 그림 1~8호\n구조체 어휘(필드 5개씩)\nEXPLAIN = 프로그램 덤프", { x: MAR + 0.25, y: 2.6, w: 3.45, h: 2.4, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.35 });
  card(p, s, { x: 4.69, y: 1.72, w: 3.95, h: 3.6, fill: C.tint2, title: "방법론", ts: 20, tY: 1.95 });
  s.addText("지도 → 진입점 → 계층 → 변경\n추적 = T5 템플릿(스택+발죽)\n생성물 아닌 원본 읽기", { x: 4.94, y: 2.6, w: 3.45, h: 2.4, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.35 });
  card(p, s, { x: 8.88, y: 1.72, w: 3.95, h: 3.6, fill: C.accentSoft, title: "확장점", ts: 20, tY: 1.95 });
  s.addText("4종 + shim: 함수·문법·키워드·vtab·VFS\n3패턴: 표·포인터·생성기\n변경 4종 시연(1·1·9·0줄)", { x: 9.13, y: 2.6, w: 3.45, h: 2.4, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.35 });
  band(p, s, "구조는 SQLite의 것이고, 방법론과 확장점 눈은 여러분의 것 — 이것이 오늘의 주장", { y: 5.65 });
  s.addNotes("55장 요약 그림의 텍스트 판. 43~49장이 '설계 교훈' 5종으로 이어짐.");
}

// ---------- D4 섹션: 설계 교훈과 마무리 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 4, title: "설계 교훈과 마무리", bridge: "방법론이 일반화됐다", q: "SQLite가 남긴 설계의 유산은 무엇인가?", n: 47, total: T, weekLabel: WK });
}

// ---------- S43 설계 교훈 ① 좋은 인터페이스
{
  const s = p.addSlide();
  frame(p, s, { block: "설계 교훈 ①", type: "T2", title: "교훈 ① 좋은 인터페이스 — 계약이 계층을 만든다", n: 48, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["계약", "부르는 쪽이 믿는 것", "지키는 쪽이 보장하는 것"],
    colW: [3.3, 4.3, 4.73],
    fs: 12.5, rowH: 0.78,
    rows: [
      ["응용 → sqlite3.h", "핸들·반환 코드의 안정성", "30년 상위 호환 — 내부 전부 은닉"],
      ["B-Tree → Pager", "\"페이지 pgno를 달라\"", "캐시·저널·크래시 복구 — B-Tree가 모르는 책무"],
      ["Pager → VFS", "xRead·xWrite·xLock·xSync 등", "OS별 구현 교체 가능(unix·win) — 13 메서드"],
    ],
  });
  band(p, s, "하향식 계약: 위는 아래의 '할 일 목록'만 안다 — 단방향 호출(2주 31장)의 뿌리", { y: 5.0 });
  s.addNotes("각 계약은 10·11·12주에서 직접 읽은 경계. 좋은 인터페이스 = 믿을 것을 최소화.");
}

// ---------- S44 설계 교훈 ② 생성된 코드
{
  const s = p.addSlide();
  frame(p, s, { block: "설계 교훈 ②", type: "T2", title: "교훈 ② 생성된 코드 — 생성물 3호 총결", n: 49, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["생성물", "생성기", "원본(사람이 고침)", "만난 주"],
    colW: [3.4, 3.1, 3.6, 2.23],
    fs: 12.5, rowH: 0.66,
    rows: [
      ["parse.c (파서)", "lemon (tool/lemon.c)", "src/parse.y", "5주"],
      ["keywordhash.h", "mkkeywordhash", "tool/mkkeywordhash.c 표", "4주"],
      ["opcodes.h", "mkopcodeh (테이블 자동 추출)", "vdbe.c의 case OP_*", "7주"],
    ],
  });
  rows3(p, s, [
    { lead: "읽을 때는 생성물, 고칠 때는 원본", desc: "parse.c로 '실행 모양'을 보고, 규칙은 parse.y에서 — 2주 53장 원칙의 3회 실연" },
    { lead: "왜 생성기인가", desc: "완전 해시·파서 테이블은 손으로 쓰거나 유지할 수 없다 — 검증(충돌 0)도 도구 몫" },
  ], { y: 4.55, rowH: 0.8 });
  band(p, s, "'코드가 코드를 만든다' — 1주 스카우트, 4·5주 본무대, 오늘 총결", { y: 6.3 });
  s.addNotes("변경 1·2가 바로 이 원칙의 실연이었다 — 교훈 5종 중 유일하게 '도구' 이야기.");
}

// ---------- S45 설계 교훈 ③ 바이트코드
{
  const s = p.addSlide();
  frame(p, s, { block: "설계 교훈 ③", type: "T2", title: "교훈 ③ 바이트코드 — 컴파일/실행 분리", n: 50, total: T, weekLabel: WK });
  const bw = 2.9, y0 = 1.95, bh = 1.5;
  const f = [["SQL 텍스트", C.tint2], ["aOp[] 바이트코드", C.prim], ["결과 행", C.tint2]];
  f.forEach((b, i) => {
    const x = 1.3 + i * (bw + 1.3);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.08, fill: { color: b[1] }, shadow: shadow() });
    s.addText(b[0], { x, y: y0, w: bw, h: bh, align: "center", valign: "middle", fontFace: i === 1 ? MONO : F, fontSize: 15, bold: true, color: i === 1 ? C.white : C.primDeep, margin: 0 });
    if (i < 2) arrow(p, s, x + bw + 0.05, y0 + bh / 2, x + bw + 1.25, y0 + bh / 2, { width: 3 });
  });
  s.addText("prepare 1번", { x: 4.25, y: y0 + 0.18, w: 1.2, h: 0.3, align: "center", fontFace: F, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  s.addText("step N번", { x: 8.45, y: y0 + 0.18, w: 1.2, h: 0.3, align: "center", fontFace: F, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  rows3(p, s, [
    { lead: "얻는 것 3가지", desc: "재컴파일 회피(bind) · 안전(문자열 조립 없음) · 관찰(EXPLAIN — 3주 교재, 10장 재실측)" },
    { lead: "같은 무늬의 친척", desc: "Lua 바이트코드(lcode)·Java JVM — SQLite가 유일한 발명이 아니다(32장)" },
  ], { y: 4.05, rowH: 0.95 });
  band(p, s, "prepare/step의 간격이 곧 '프로그램'이다 — 2주 API의 설계가 여기서 완결", { y: 6.05 });
  s.addNotes("7주 EXPLAIN·8주 bind의 회수. 프로그램 덤프가 곧 문서가 되는 구조.");
}

// ---------- S46 설계 교훈 ④ 테스트가 사양서
{
  const s = p.addSlide();
  frame(p, s, { block: "설계 교훈 ④", type: "T2", title: "교훈 ④ 테스트가 사양서 — 14주 회상", n: 51, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "하네스 3종", desc: "Tcl(수백만 줄)·TH3(MC/DC 커버리지, 항공 인증)·SLT(다른 DB와 결과 비교) — 14주" },
    { lead: "문서 부재의 보완이 아니라 선택", desc: "'실행되는 사양' — 릴리스 노트·티켓·커밋이 사양의 현장 (14주 역추적 절차)" },
    { lead: "코드 안의 테스트 문법", desc: "ALWAYS/NEVER·testcase() — 2주 매크로가 14주에서 커버리지 계기판으로 회수" },
  ], { rowH: 1.25 });
  band(p, s, "\"어떻게 아는가\"에 대한 답이 테스트 — 읽는 사람도 테스트에서 행동 규격을 읽는다", { y: 5.75 });
  s.addNotes("14주 내용 요약 회수: 선정 버그의 재현 SQL도 테스트 세계의 산물.");
}

// ---------- S47 확장점 4종 총표 (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "확장점 — 총표", type: "T4", title: "확장점 4종 + shim 총표 — 난이도·계층·재빌드", n: 52, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["확장점", "고치는 곳", "계층", "소스", "재빌드/재생성", "난이도"],
    colW: [2.15, 3.15, 1.7, 1.45, 2.48, 1.4],
    fs: 11.5, rowH: 0.62,
    rows: [
      ["사용자 함수", "func.c FUNCTION()", "④ CodeGen", "9줄 (8주)", "make", "하"],
      ["키워드", "mkkeywordhash.c 표", "② 옆(생성기)", "1줄 (4주)", "생성기→make", "하"],
      ["문법", "parse.y 규칙", "③ 원본", "1줄 (5주)", "lemon→make", "중"],
      ["가상 테이블", "sqlite3_module 구현", "④·⑤ (13주)", "수십 줄", "make+등록", "상"],
      ["VFS (+shim)", "sqlite3_vfs 구현/감싸기", "⑧ (12주)", "0줄·vfstrace 1,211줄", "configure+make", "중"],
    ],
  });
  band(p, s, "13주 표의 완성판 — 함수·문법·vtab·VFS(+shim), 키워드까지 5행 (기준 표)", { y: 5.65 });
  s.addNotes("vtab은 13주 sqlite3_module ↔ BtCursor 대응(기준 표)에서 완성. 난이도는 강의 체감 기준.");
}

// ---------- S48 설계 교훈 ⑤ 주석·네이밍 문화
{
  const s = p.addSlide();
  frame(p, s, { block: "설계 교훈 ⑤", type: "T2", title: "교훈 ⑤ 주석·네이밍 문화 — 주석이 절반을 설명", n: 53, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "헤더 주석 = 계약서", desc: "sqlite3.h 14,447줄(2주 실측) — 선언마다 동작 규약, 문서 사이트와 1:1" },
    { lead: "네이밍이 지도다", desc: "sqlite3Xxx 공개/내부 구분 · BtreeTableMoveto(주체+동작) · 파일명=계층(btree.c·pager.c)" },
    { lead: "발죽 가능한 코드", desc: "주석 덕분에 '주변 5줄'만 읽어도 자리를 안다 — 15주 내내 발죽으로 버틴 이유" },
  ], { rowH: 1.25 });
  band(p, s, "읽기 쉬운 코드는 문서가 아니라 관습 — 1주 첫인상의 정체", { y: 5.75 });
  s.addNotes("1주 '이건 다르다' 감각의 회수. 주석 비중이 큰 대형 C 프로젝트의 공통 문화.");
}

// ---------- S49 규모와 단순함의 공존
{
  const s = p.addSlide();
  frame(p, s, { block: "회고", type: "T2", title: "규모와 단순함의 공존 — \"가장 많이 배포된\"", n: 54, total: T, weekLabel: WK });
  s.addText("\"세상에서 가장 많이 배포된\n코드베이스 중 하나\"", { x: MAR, y: 1.8, w: 7.4, h: 1.9, fontFace: F, fontSize: 33, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(p, s, [
    { lead: "271,131줄이 파일 2개", desc: "amalgamation 배포(2주 실측) — 의존성 0, 빌드 시스템과의 전쟁 없음" },
    { lead: "거대하되 단순하게", desc: "포인터·루프·switch — 특별한 언어·프레임워크 없이 8계층을 유지" },
  ], { x: 0.5, y: 3.95, w: 7.4, rowH: 0.9 });
  card(p, s, { x: 8.3, y: 1.85, w: 4.53, h: 3.1, fill: C.tint, title: "우리가 본 증거", ts: 16, tY: 2.1 });
  s.addText("btree.c 11,658줄도 장(章)으로 읽히고\n600줄 tokenize.c는 정독이 된다\n— 규모가 아니라 구조가 읽기를 결정", { x: 8.55, y: 2.75, w: 4.05, h: 1.9, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.3 });
  band(p, s, "단순함은 결과가 아니라 설계 — 15주의 결론을 한 문장으로", { y: 5.95 });
  s.addNotes("회고 톤 슬라이드. 2주 Top 10 표·4주 tokenize.c 정독 과제의 회수.");
}

// ---------- S50 가져갈 5가지
{
  const s = p.addSlide();
  frame(p, s, { block: "회고 — 요약", type: "T2", title: "가져갈 5가지 — 43~49장 한 장 요약", n: 55, total: T, weekLabel: WK });
  const five = [
    ["계약이 계층을 만든다", "좋은 인터페이스는 믿을 것을 최소화한다 (43장)"],
    ["생성된 코드는 읽어도 고치지 않는다", "원본 → 생성기 → 생성물의 방향 (44장)"],
    ["컴파일/실행 분리는 관찰을 준다", "prepare 1번·step N번·EXPLAIN (45장)"],
    ["테스트가 사양서다", "하네스 3종·커버리지 계기판 (46장)"],
    ["주석·네이밍·단순함이 문화다", "규모가 아니라 구조가 읽기를 결정 (48·49장)"],
  ];
  five.forEach((f, i) => {
    const y = 1.68 + i * 0.98;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.84, rectRadius: 0.07, fill: { color: i % 2 ? C.tint2 : C.tint }, line: { color: C.line, width: 1 } });
    s.addText(String(i + 1), { x: MAR + 0.25, y: y + 0.08, w: 0.7, h: 0.68, fontFace: F, fontSize: 26, bold: true, color: C.primMid, margin: 0 });
    s.addText(f[0], { x: MAR + 1.1, y, w: 6.4, h: 0.84, valign: "middle", fontFace: F, fontSize: 15.5, bold: true, color: C.text, margin: 0 });
    s.addText(f[1], { x: MAR + 7.6, y, w: 4.5, h: 0.84, valign: "middle", fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  s.addNotes("기말 범위의 뼈대이기도 한 5문장 — 57장 3문장으로 다시 압축된다.");
}

// ---------- S51 기말 안내
{
  const s = p.addSlide();
  frame(p, s, { block: "기말 안내", type: "T2", title: "기말 — 시험 또는 보고서", n: 56, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.72, w: 6.0, h: 2.1, fill: C.tint, title: "범위", body: "1~14주 · 기준 그림 8호 중심\n(8계층·일生·EXPLAIN·확장점 총표)", tY: 1.95, ts: 16 });
  card(p, s, { x: 6.8, y: 1.72, w: 6.03, h: 2.1, fill: C.tint, title: "형식 A — 시험", body: "코드 인용 정확성: 함수명·파일·계층\n발죽 해석·EXPLAIN 읽기", tY: 1.95, ts: 16 });
  card(p, s, { x: MAR, y: 4.05, w: 6.0, h: 2.1, fill: C.tint2, title: "형식 B — 보고서", body: "다른 코드베이스 지도+확장점 1건\n(41장 체크리스트 10문항 순서 준수)", tY: 4.28, ts: 16 });
  card(p, s, { x: 6.8, y: 4.05, w: 6.03, h: 2.1, fill: C.tint2, title: "일정·평가", body: "시험 주차: 발표 예정 · 제출 마감 동일\n평가: 실측 습관(버전·함수명 명시) 가점", tY: 4.28, ts: 16 });
  s.addNotes("형식 A/B 선택. 보고서는 31~41장 방법론 그대로 — Lua·Redis·커널 외 자유 주제.");
}

// ---------- S52 남은 src/ 파일
{
  const s = p.addSlide();
  frame(p, s, { block: "남은 src/", type: "T2", title: "남은 src/ 파일 — 각 한 줄씩 (wc 실측)", n: 57, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["파일", "줄 수", "한 줄 소개"],
    colW: [2.6, 1.5, 8.23],
    fs: 12, rowH: 0.62,
    rows: [
      ["trigger.c", "1,581", "CREATE TRIGGER — 5주 규칙이 실행기에 거는 훅 (파서 액션의 또 다른 손님)"],
      ["alter.c", "3,118", "ALTER TABLE — 대부분이 '기존 테이블을 다시 짓는' 재생성 코드"],
      ["window.c", "3,118", "윈도우 함수 — SELECT 코드생성(6주)의 확장판 파트너"],
      ["pcache1.c", "1,287", "페이지 캐시 실구현 — 11주 pcache.c 인터페이스의 밑"],
      ["mutex_*.c 4파일", "1,400", "공용 mutex.c + noop/unix/w32 — '한 계약·여러 구현'의 축소판"],
    ],
  });
  band(p, s, "이 다섯도 이제 '지도→진입점→계층→변경'으로 열 수 있다 — version-3.54.1 wc 실측", { y: 5.6 });
  s.addNotes("실측: trigger 1,581 / alter 3,118 / window 3,118 / pcache1 1,287 / mutex 383+215+413+389=1,400.");
}

// ---------- S53 안 다룬 ext/ 지도
{
  const s = p.addSlide();
  frame(p, s, { block: "남은 ext/", type: "T2", title: "안 다룬 ext/ 지도 — 확장의 서브우주", n: 58, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["디렉터리", "한 줄 소개"],
    colW: [2.6, 9.73],
    fs: 12, rowH: 0.56,
    rows: [
      ["fts3/ · fts5/", "전문 검색 — 13주에 fts5 맛보기 (역색인이라는 또 하나의 계층)"],
      ["rtree/", "공간 인덱스 R-Tree — 특수 자료구조를 가진 가상 테이블"],
      ["session/", "변경 세트(changeset) — 두 DB의 차이를 뽑아 동기화"],
      ["misc/ (63파일)", "소형 확장 모음 — vfstrace(12주)·csv·json 등 (우리가 만든 것들과 같은 크기)"],
      ["recover/ · rbu/", "손상 DB 복구 · 대량 업데이트 — '읽는 법'을 아는 자의 다음 놀이터"],
      ["wasm/ · jni/ · vec1/ · intck/", "웹·자바·벡터·무결점 검사 — 인터페이스가 있으면 어디든 붙는다"],
    ],
  });
  band(p, s, "ext/의 모든 것이 47장 확장점 표의 어느 행에 속한다 — 새 디렉터리도 표로 읽힌다", { y: 5.8 });
  s.addNotes("misc 63파일 실측(ls). ext가 곧 '확장점 실습장' — 12주 vfstrace가 그 증거.");
}

// ---------- S54 이후 읽을거리
{
  const s = p.addSlide();
  frame(p, s, { block: "이후 읽을거리", type: "T2", title: "이후 읽을거리 — 문서·포럼·저장소·로그", n: 59, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "문서 3종", desc: "파일 포맷 문서(10주)·아키텍처 개요(2주)·VFS 문서(12주) — sqlite.org 원문" },
    { lead: "포럼·Fossil", desc: "사용자 포럼의 설계 토론 — 저장소는 Git 미러 아닌 Fossil, 타임라인으로 읽는다" },
    { lead: "커밋 로그", desc: "릴리스 노트(3.54.x)가 14주 역추적의 출발점이었던 것처럼 — 커밋 하나가 최고의 읽을거리" },
  ], { rowH: 1.25 });
  band(p, s, "버전을 고정하고 읽는 습관(1주)까지가 강의 범위 — 그 다음은 여러분의 태그", { y: 5.75 });
  s.addNotes("문서 URL이 아니라 '읽는 순서'를 준다: 포맷 문서 ↔ 10주 발죽을 겹쳐 읽기.");
}

// ---------- S55 강의 전체 요약 그림 (최종)
{
  const s = p.addSlide();
  frame(p, s, { block: "전체 요약 — 기준 그림 최종", type: "T4", title: "강의 전체 요약 — 4단계 · 8계층 · 4변경 + 15주", n: 60, total: T, weekLabel: WK });
  layerStack(p, s, { x: 4.75, y0: 2.02, lw: 6.33, compact: true }); // lw 축소: 칩 우측 4.75+6.33+1.75=12.83 — 우측 경계에 정렬
  const cards55 = [
    ["방법론 4단계", "지도 → 진입점 → 계층 → 변경", "1주 제시 · 15주 실증"],
    ["기준 그림 8호", "8계층(1)·일生(2)·Select(3)·명령8(4)\n포맷(5)·락(6)·VFS 2표(7)·만렙(8)", "2주 확립 · 오늘 반납"],
    ["변경 4종", "키워드 1 · 문법 1 · 함수 9 · VFS 0줄", "4·5·8·12주 시연"],
  ];
  cards55.forEach((c, i) => {
    const y = 1.9 + i * 1.62;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 3.9, h: 1.45, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(c[0], { x: MAR + 0.2, y: y + 0.1, w: 3.5, h: 0.4, fontFace: F, fontSize: 14.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(c[1], { x: MAR + 0.2, y: y + 0.52, w: 3.55, h: 0.62, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
    s.addText(c[2], { x: MAR + 0.2, y: y + 1.12, w: 3.5, h: 0.3, fontFace: F, fontSize: 9.5, bold: true, color: C.accentText, margin: 0 });
  });
  s.addNotes("기준 그림 최종판: 만렙 스택 + 좌측 3카드(방법론·그림 8호·변경 4종) — 강의 전체의 압축.");
}

// ---------- S56 감사·질의
{
  const s = p.addSlide();
  frame(p, s, { block: "마무리", type: "T2", title: "감사합니다 — 마지막 질문 시간", n: 61, total: T, weekLabel: WK });
  s.addText("감사합니다", { x: MAR, y: 1.9, w: 12.33, h: 1.1, fontFace: F, fontSize: 44, bold: true, color: C.prim, margin: 0 });
  const qs = [
    ["구조 중 가장 놀란 것은?", "2주 표지의 투표 질문을 15주째로 회수"],
    ["아직 못 풀린 질문은?", "버그 티켓처럼 '기록'으로 남겨두는 습관"],
    ["다음에 읽고 싶은 코드는?", "다음 장 — 각자 한 파일 선언"],
  ];
  qs.forEach((q, i) => {
    const x = MAR + i * 4.18, y = 3.4;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.95, h: 1.7, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(q[0], { x: x + 0.2, y: y + 0.18, w: 3.55, h: 0.7, fontFace: F, fontSize: 14.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(q[1], { x: x + 0.2, y: y + 0.98, w: 3.55, h: 0.6, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  });
  band(p, s, "질문은 언제나 '파일:함수'로 시작한다 — 그 습관이 이 강의의 유산", { y: 5.6 });
  s.addNotes("투표·질문 수집. 57장 3문장 발표 전 분위기 전환 슬라이드.");
}

// ---------- S57 핵심 3문장 (강의 전체)
{
  const s = p.addSlide();
  frame(p, s, { block: "마무리", type: "T7", title: "강의 전체 핵심 3문장", n: 62, total: T, weekLabel: WK });
  const stmts = [
    ["지도 → 진입점 → 계층 → 변경", "읽는 순서가 이해의 순서다 — 15주가 그 증명 (1·2·3주 + 시연 4종)"],
    ["계약이 계층을 만든다", "위는 아래를 모른 채 부른다 — sqlite3.h·Pager·VFS의 하향식 계약 (43장)"],
    ["확장점을 읽는 자가 코드를 읽는다", "표·함수 포인터·생성기 — 3패턴이면 어느 코드베이스든 연다 (27·40장)"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 2 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.72, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 매주 T7의 3문장을 통합한 최종판.");
}

// ---------- S58 다음에 읽을 코드는?
{
  const s = p.addSlide();
  frame(p, s, { block: "마무리 — 선언", type: "T7", title: "\"다음에 읽을 코드는?\" — 각자 한 파일 선언", n: 63, total: T, weekLabel: WK });
  const fld = [["프로젝트", "Lua · Redis · 커널 · 또는 자유"], ["진입점(예상)", "main? API? 명령?"], ["예상 확장점", "등록 표? 함수 포인터? 생성기?"], ["왜 그것인가", "한 문장"]];
  fld.forEach((f, i) => {
    const y = 1.72 + i * 0.78;
    s.addText(f[0], { x: MAR, y: y + 0.05, w: 2.6, h: 0.5, fontFace: F, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.3, y, w: 9.53, h: 0.6, rectRadius: 0.06, fill: { color: C.tint2 }, line: { color: C.primMid, width: 1, dashType: "dash" } });
    s.addText(f[1], { x: 3.5, y, w: 9.1, h: 0.6, valign: "middle", fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  card(p, s, { x: MAR, y: 5.05, w: 12.33, h: 1.1, fill: C.accentSoft, title: "발표 1분: 프로젝트·진입점·확장점 예상만 — '정답'이 아니라 '예상'을 선언한다", tY: 5.3, ts: 14.5 });
  s.addNotes("기말 보고서(형식 B) 주제 선점 자리이기도 함. 예상이 빗나가도 그것이 학습 — 3주 예고가 15주에 다 맞았다.");
}

// ---------- S59 참고자료 총목록
{
  const s = p.addSlide();
  frame(p, s, { block: "마무리 — 자료", type: "T7", title: "참고자료 총목록 — 소스·문서·스크립트", n: 64, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["분류", "항목"],
    colW: [2.6, 9.73],
    fs: 12, rowH: 0.62,
    rows: [
      ["소스", "SQLite version-3.54.1 (upstream 분리 트리 · 디버그 빌드) — 모든 발죽 줄 번호의 근거"],
      ["문서", "sqlite.org: 파일 포맷 · 아키텍처 개요 · VFS · 구문 다이어그램"],
      ["스크립트", "week01.sh · week02.sh · week03.gdb · week06.sh · week07.gdb · week09~14.sh (부록 B 10종)"],
      ["패치", "patches/: week04-keyword · 0002-keyword-grammar · week08-hello (재시연 대장)"],
      ["강의 산출", "덱 15종 · 기준 그림 8호 · 확장점 총표(47장) · 체크리스트(41장)"],
    ],
  });
  band(p, s, "모든 자료의 버전 표기는 3.54.1 — 학기 갱신 절차는 계획서 부록 D", { y: 5.5 });
  s.addNotes("버전 고정 원칙의 마지막 확인. 패치·스크립트는 깨끗한 트리에서 1회 리허설 권장.");
}

// ---------- S60 마지막 슬라이드 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "마무리", type: "T7", title: "이 한 줄로 끝낸다", n: 65, total: T, weekLabel: WK });
  s.addText(SQLQ, { x: MAR, y: 2.2, w: 12.33, h: 0.9, align: "center", fontFace: MONO, fontSize: 30, bold: true, color: C.white, margin: 0 });
  s.addText("이 한 줄을 15주 읽었다", { x: MAR, y: 3.3, w: 12.33, h: 0.6, align: "center", fontFace: F, fontSize: 20, bold: true, color: C.accent, margin: 0 });
  s.addText("셸에서 토큰·규칙·이름·코드 → 바이트코드 10줄 → 페이지 2장 → xRead 한 번", { x: MAR, y: 4.05, w: 12.33, h: 0.4, align: "center", fontFace: F, fontSize: 13.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.3, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("15 / 15 완주 — 수고했습니다", { x: 8.1, y: 5.47, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 19, bold: true, color: C.accent, margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.95, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("표지와 같은 쿼리로 닫는다 — 3장 그림의 모든 라벨이 이 한 줄 안에. 질의는 56장에서 계속.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week15_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 60 slides"));
