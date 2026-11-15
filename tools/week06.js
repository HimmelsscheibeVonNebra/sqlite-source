// week06_sqlite_3.54.1.pptx — 6주: 코드 생성: 이름 해석과 표현식 (66장)
// 발췌·EXPLAIN·오류 메시지는 전부 version-3.54.1 실측 (upstream/ 트리 + build/sqlite3 EXPLAIN COMMENTS 빌드)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "6주 — 코드 생성: 이름 해석과 표현식";
const T = 73, WK = "6주/15";
const CG = LAYERS[3].c; // ④ Code Generator 고유색

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, type: "T1", n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("6주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("코드 생성 —\n이름 해석과 표현식", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("트리의 이름이 테이블·컬럼 번호로 바뀔 때 비로소 \"의미\"가 생기고, 그 다음은 레지스터에 값을 올리는 명령어를 뿌리는 일이다", { x: MAR, y: 4.45, w: 11.6, h: 0.45, fontFace: F, fontSize: 16, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 파서·Lemon — Select 트리 · 오늘 계층: ④ Code Generator (build·resolve·select·expr·vdbeaux)", { x: MAR, y: 5.02, w: 10.5, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("가장 추상적인 주 — 매 발취 아래 '이 함수가 예시 쿼리에서 만드는 명령어' 한 줄로 구체성 유지.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 트리가 명령어가 되는 주", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 6, {
    note: "6/15주 · Ⅱ 위→아래로(3/5) · ④ CodeGen ● — 오늘의 산출물: EXPLAIN 확정판, 모든 줄의 출처를 안다",
    agenda: ["스키마", "이름 해석", "SELECT 준비", "코드 생성", "시연·정리"],
    inherit: "지난주가 넘겨준 것: Select 트리 그림 (5주) · 이번 주가 넘길 것: EXPLAIN 명령어 8개 확정판 (7주의 교재)",
  });
  s.addNotes("지난주 Select 트리가 오늘의 입력. 6주 칩 주황색. 다음 주 VDBE가 이번 주 산출물을 실행.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "이름이 번호가 되고 트리가 명령어가 되는 곳 — 의미가 태어나는 계층", beats: [["스키마의 실체","CREATE 문의 재파싱이라는 설계"],["lookupName","TK_ID → TK_COLUMN — 좌표가 새겨진다"],["ExprCode","트리 재귀 → 레지스터와 opcode"],["EXPLAIN 비교","a=2 vs a+1=3 — 명령어가 늘어난다"],["다음 주","이 명령어를 누가 실행하나 — VDBE"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 스키마의 실체 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: "스키마의 실체", bridge: "Select 트리를 넘겨받았다", q: "테이블·컬럼의 정보는 어디 저장되나?", n: 4, total: T, weekLabel: WK });
}

// ---------- S3 스키마는 어디 있나
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 대상", type: "T2", title: "스키마는 어디 있나 — sqlite_schema 테이블", n: 5, total: T, weekLabel: WK });
  s.addText("스키마도\n행이다.", { x: MAR, y: 1.8, w: 4.6, h: 2.0, fontFace: F, fontSize: 40, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  s.addText("CREATE TABLE의 결과는 특수 파일이 아니라\n평범한 테이블의 평범한 한 행", { x: MAR + 0.05, y: 3.95, w: 4.9, h: 0.8, fontFace: F, fontSize: 13.5, color: C.muted, margin: 0 });
  term(p, s, {
    x: 5.7, y: 1.8, w: 7.13, h: 2.1, size: 11.5,
    lines: [
      "sqlite> SELECT type,name,tbl_name,rootpage,sql",
      "   ...> FROM sqlite_schema;",
      "table|t|t|2|CREATE TABLE t(a INTEGER PRIMARY KEY,",
      "  b TEXT, c REAL)",
    ],
  });
  rows3(p, s, [
    { lead: "테이블 목록 = SELECT 하나", desc: ".tables · .schema 셸 명령도 결국 이 테이블을 읽는다" },
    { lead: "rootpage = 2", desc: "테이블 본체가 사는 B-Tree 루트 페이지 번호 — 10주에 만난다" },
  ], { x: 5.7, y: 4.15, w: 7.13, rowH: 0.95 });
  band(p, s, "\"스키마를 읽는다\" = \"sqlite_schema를 SELECT한다\" — 오늘 1부의 출발점", { y: 6.15 });
  s.addNotes("실측: wk6.db의 sqlite_schema 행 그대로. rootpage=2는 EXPLAIN OpenRead p2=2와 동일한 값.");
}

// ---------- S4 sqlite_schema 행 구조
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 대상", type: "T2", title: "sqlite_schema 행 구조 — 컬럼 5개", n: 6, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["컬럼", "실측 값 (t 테이블)", "의미"],
    colW: [2.3, 4.83, 5.2],
    rows: [
      ["type", "table", "table · index · trigger · view"],
      ["name", "t", "객체 이름"],
      ["tbl_name", "t", "속한 테이블 (인덱스·트리거가 여기 붙는다)"],
      ["rootpage", "2", "B-Tree 루트 페이지 번호"],
      ["sql", "CREATE TABLE t(a INTEGER PRIM…", "CREATE문 원문 그대로"],
    ],
    rowH: 0.6, fs: 12.5,
  });
  band(p, s, "마지막 sql 컬럼이 핵심 — 원문을 통째로 저장했다가 다시 파싱한다 (다음 장들)", { y: 6.0 });
  s.addNotes("5행 = prepare.c sqlite3InitCallback의 argv[0]~argv[4]와 정확히 1:1.");
}

// ---------- S5 StartTable / EndTable
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 생성", type: "T3", title: "build.c — CREATE가 스키마 행을 기록한다", n: 7, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 6.0, h: 2.15, size: 10.5,
    header: "src/build.c : sqlite3StartTable(1266행) · v3.54.1",
    lines: [
      "void sqlite3StartTable(",
      "  Parse *pParse,  /* Parser context */",
      "  Token *pName1,  /* 이름 앞부분 */",
      "  Token *pName2,  /* 이름 뒷부분 */",
      "  int isTemp, int isView,",
      "  int isVirtual, int noErr",
      "){",
      "  Table *pTable;   /* pParse->pNewTable */",
    ],
    hl: [0],
  });
  codePanel(p, s, {
    x: 6.8, y: 1.62, w: 6.03, h: 2.15, size: 10.5,
    header: "src/build.c : sqlite3EndTable(2717행) · v3.54.1",
    lines: [
      "void sqlite3EndTable(",
      "  Parse *pParse,",
      "  Token *pCons,   /* 마지막 컬럼 뒤 ',' */",
      "  Token *pEnd,    /* 옵션 앞 ')' */",
      "  u32 tabOpts,    /* 테이블 옵션 */",
      "  Select *pSelect /* AS SELECT용 */",
      "){",
      "  Table *p = pParse->pNewTable;",
    ],
    hl: [0],
  });
  codePanel(p, s, {
    y: 4.2, h: 1.3, size: 11.5,
    header: "src/build.c : sqlite3EndTable 내부(2983행) — 스키마 행 기록 · v3.54.1",
    lines: [
      "sqlite3NestedParse(pParse,",
      "  \"UPDATE %Q.\" LEGACY_SCHEMA_TABLE",
      "  \" SET type='%s', name=%Q, tbl_name=%Q, rootpage=#%d, sql=%Q\"",
      "   ... /* → sqlite_schema 행 5컬럼 전부 채움 */);",
    ],
    hl: [2],
    note: "StartTable = Table 구조체 조립 시작, EndTable = 마지막에 스키마 행으로 INSERT(UPDATE) — 예시 쿼리가 만드는 명령어: 없음(CREATE의 이야기)",
    noteY: 5.62,
  });
  band(p, s, "CREATE TABLE 한 번 = Table 객체 하나 + sqlite_schema 행 하나 (2주 18장 회상 완결)", { y: 6.15 });
  s.addNotes("실측: 1266/2717/2983행. UPDATE인 이유 - 먼저 빈 슬롯을 잡아 두고 채운다(주석 2978행).");
}

// ---------- S6 스키마 로드 = CREATE 재파싱
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 로드", type: "T2", title: "스키마 로드 = CREATE 재파싱 — sqlite3InitCallback", n: 8, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.75, size: 12,
    header: "src/prepare.c : sqlite3InitCallback(96행) · v3.54.1",
    lines: [
      "int sqlite3InitCallback(void *pInit, int argc,",
      "                        char **argv, char **NotUsed){",
      "  ...",
      "  /* argv[0]=type argv[1]=name argv[2]=tbl_name",
      "     argv[3]=rootpage argv[4]=SQL text */",
      "  if( argv[3]==0 ){",
      "    corruptSchema(pData, argv, 0);",
      "  }else if( argv[4]  &&  'c'==argv[4][0] ... ){",
      "    /* CREATE문을 파서에게 다시 — 단 VDBE 코드 없음 */",
      "    TESTONLY(rcp = ) sqlite3Prepare(db, argv[4], -1, 0, 0,",
      "                                   &pStmt, &zEnd);",
      "  }",
      "}",
    ],
    hl: [9],
    note: "저장된 CREATE문을 다시 파싱해 Table·Index 객체를 복원한다 — 예시 쿼리가 만드는 명령어: 없음 (재파싱 모드는 코드 생성 금지)",
  });
  card(p, s, { x: MAR, y: 5.05, w: 6.0, h: 1.25, fill: C.tint, title: "db->init.busy = 1", body: "이 깃발이 있으면 파서가 구조체만 만들고 명령어는 안 뿌린다", tY: 5.25, ts: 14.5 });
  card(p, s, { x: 6.8, y: 5.05, w: 6.03, h: 1.25, fill: C.tint2, title: "호출 경로 (394행 실측)", body: "sqlite3_exec(db, zSql, sqlite3InitCallback, …)", tY: 5.25, ts: 14.5 });
  s.addNotes("96행 서명·147행 sqlite3Prepare 호출 실측. argv 구조는 89~93행 주석 그대로.");
}

// ---------- S7 재파싱 설계 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 로드", type: "T4", title: "재파싱 설계 — 파일을 열자마자 파서가 또 돈다", n: 9, total: T, weekLabel: WK });
  const box = (x, y, w, h, txt, fill, mono, fs) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: fill }, shadow: shadow() });
    s.addText(txt, { x: x + 0.1, y, w: w - 0.2, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color: fill === C.prim ? C.white : C.primDeep, margin: 0 });
  };
  box(0.7, 2.0, 2.6, 1.5, "DB 파일\nsqlite_schema 행\n(type…sql)", C.tint2, false, 12.5);
  box(4.1, 2.0, 2.6, 1.5, "sqlite3InitCallback\n행마다 1회", C.tint, true, 12);
  box(7.5, 2.0, 2.6, 1.5, "파서 재호출\n(sqlite3Prepare)", C.tint, true, 12);
  box(10.6, 2.0, 2.2, 1.5, "Table·Index\n객체 복원", C.prim, false, 12.5);
  arrow(p, s, 3.35, 2.75, 4.06, 2.75, { width: 2.5 });
  arrow(p, s, 6.75, 2.75, 7.46, 2.75, { width: 2.5 });
  arrow(p, s, 10.15, 2.75, 10.56, 2.75, { width: 2.5 });
  s.addText("5번 반복 (행 수만큼)", { x: 4.0, y: 1.62, w: 2.8, h: 0.3, align: "center", fontFace: F, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  card(p, s, { x: MAR, y: 4.15, w: 12.33, h: 1.3, fill: C.accentSoft, title: "3주 회상 — prepare 스택 맨 아래에서 봤던 이 단계", body: "sqlite3Prepare → sqlite3Init(db) → (재파싱) → 본격 prepare — '스키마가 이미 메모리에 있던' 이유", tY: 4.35, ts: 15 });
  band(p, s, "스키마 로드는 prepare의 준비 단계였다 — 같은 파서가 두 역할(문 실행 / 구조 복원)을 한다", { y: 6.0 });
  s.addNotes("신규 다이어그램 1호. 3주 추적에서 스킵했던 sqlite3Init의 정체.");
}

// ---------- S8 재파싱 설계의 이유
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 로드", type: "T2", title: "왜 재파싱인가 — 직렬화 코드가 필요 없다", n: 10, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "포맷이 단순해진다", desc: "디스크에는 텍스트(CREATE문)만 — 구조체를 바이트로 옮기는 코드가 아예 없다" },
    { lead: "하위 호환이 공짜", desc: "구조체가 바뀌어도 디스크 형식은 그대로 — 옛 DB 파일이 항상 열린다" },
    { lead: "진실은 한 곳에", desc: "sql 컬럼이 곧 원본 — .schema가 곧 백업이고 백업이 곧 문서다" },
  ], { rowH: 1.3 });
  band(p, s, "대가: 연결당 한 번의 파싱 비용 — 다음 장의 캐시가 이를 흡수한다", { y: 5.75 });
  s.addNotes("설계 트레이드오프 슬라이드 — 30년 하위 호환의 비결.");
}

// ---------- S9 Table / Column / Index
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 객체", type: "T3", title: "재파싱의 산물 — Table · Column · Index (2주 회상)", n: 11, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["구조체", "필드 (5개 이내)", "오늘의 역할"],
    colW: [2.1, 6.23, 4.0],
    rows: [
      ["Table", "zName · aCol[] · pIndex · tnum", "이름 해석의 검색 대상"],
      ["Column", "zName · affExpr … (aCol의 원소)", "zName이 lookupName과 비교된다"],
      ["Index", "zName · aiColumn · pTable", "9주 플래너의 재료 (오늘은 대기)"],
    ],
    rowH: 0.62, fs: 12.5,
  });
  band(p, s, "t 테이블 복원 결과: Table{zName:\"t\", aCol:[a,b,c], tnum:2} — 다음 파트부터 이 객체를 검색한다", { y: 6.0 });
  s.addNotes("구조체 정의는 sqliteInt.h (2주 18·19장 발췌와 동일 원문).");
}

// ---------- S10 스키마 캐시와 무효화
{
  const s = p.addSlide();
  frame(p, s, { block: "스키마 · 로드", type: "T2", title: "스키마 캐시와 무효화 — 연결당 1회, DDL 시 갱신", n: 12, total: T, weekLabel: WK });
  const steps = [["최초 접근", "sqlite3Init\n재파싱 1회"], ["캐시", "db->aDb[0].pSchema\nTable 해시 상주"], ["DDL 실행", "스키마 변경"], ["무효화", "cookie 증가 →\n다음 prepare 재로드"]];
  const bw = 2.78, y0 = 1.85, bh = 1.7;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + 0.44);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: i === 1 ? C.prim : C.tint }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.2, y: y0 + 0.18, w: bw - 0.4, h: 0.45, fontFace: F, fontSize: 17, bold: true, color: i === 1 ? C.white : C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.2, y: y0 + 0.72, w: bw - 0.4, h: 0.85, fontFace: MONO, fontSize: 11, color: i === 1 ? "C9DCEC" : C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 3) arrow(p, s, x + bw + 0.05, y0 + bh / 2, x + bw + 0.39, y0 + bh / 2, { width: 2.5 });
  });
  codePanel(p, s, {
    y: 4.0, h: 1.0, size: 13,
    header: "src/build.c : sqlite3EndTable 내부(2996행) · v3.54.1",
    lines: [
      "sqlite3ChangeCookie(pParse, iDb);   /* DDL 후 schema_cookie 증가 */",
    ],
    hl: [0],
    note: "실측 EXPLAIN의 Transaction p3=1이 바로 이 cookie — 값이 틀리면 스키마를 다시 읽는다 (7주 확인)",
    noteY: 5.24,
  });
  band(p, s, "같은 연결에서 같은 테이블을 두 번 파싱하지 않는다 — 비용은 딱 1회", { y: 6.1 });
  s.addNotes("cookie 무효화: 실측 A/B EXPLAIN의 Transaction p3(=1)와 연결.");
}

// ---------- D2 섹션: 이름 해석 — resolve.c (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "이름 해석 — resolve.c", bridge: "스키마 저장소를 봤다", q: "트리 속 문자 'b'는 언제 컬럼 번호가 되나?", n: 13, total: T, weekLabel: WK });
}

// ---------- S11 이름 해석이란
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석", type: "T2", title: "이름 해석이란 — TK_ID → TK_COLUMN", n: 14, total: T, weekLabel: WK });
  s.addText("TK_ID  →  TK_COLUMN", { x: MAR, y: 1.85, w: 12.33, h: 0.9, align: "center", fontFace: MONO, fontSize: 40, bold: true, color: C.prim, margin: 0 });
  card(p, s, { x: MAR, y: 3.1, w: 5.7, h: 1.7, fill: C.tint2, title: "해석 전 — 문자", body: "Expr{ op: TK_ID,\n        u.zToken: \"a\" }\n이름일 뿐, 무엇을 가리키는지 모른다", tY: 3.3, ts: 14 });
  card(p, s, { x: 6.63, y: 3.1, w: 6.2, h: 1.7, fill: C.tint, title: "해석 후 — 좌표", body: "Expr{ op: TK_COLUMN,\n        iTable: 커서번호,\n        iColumn: -1 (rowid) }", tY: 3.3, ts: 14 });
  arrow(p, s, 6.28, 3.95, 6.55, 3.95, { width: 3 });
  band(p, s, "문자가 번호가 되는 순간 — 5주 파서가 만든 트리가 여기서 처음 \"실행 가능\"해진다", { y: 5.6 });
  s.addNotes("6주의 중심 문장. 예시 쿼리의 a와 b가 모두 이 과정을 밟는다.");
}

// ---------- S12 sqlite3ResolveExprNames 진입 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · resolve.c", type: "T5", title: "해석의 入口 — sqlite3ResolveExprNames", n: 15, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3SelectPrep", "sqlite3ResolveSelectNames", "sqlite3ResolveExprNames"],
    cur: 2,
    header: "src/resolve.c : sqlite3ResolveExprNames(2196행) · v3.54.1",
    lines: [
      "int sqlite3ResolveExprNames(",
      "  NameContext *pNC,   /* Namespace */",
      "  Expr *pExpr         /* The expression */",
      "){",
      "  Walker w;",
      "  ...",
      "  w.xExprCallback = resolveExprStep;",
      "  w.xSelectCallback = resolveSelectStep;",
      "  w.u.pNC = pNC;",
      "  ...",
      "  sqlite3WalkExprNN(&w, pExpr);  /* 트리 순회 */",
      "  return pNC->nNcErr>0 || w.pParse->nErr>0;",
      "}",
    ],
    hl: [6, 10],
    note: "Walker에 resolveExprStep을 달아 트리를 한 번 훑는다 — 이 함수가 예시 쿼리에서 만드는 명령어: 없음 (트리를 고치는 단계)",
  });
  s.addNotes("2196행 서명·2207행 콜백 등록·2218행 순회 실측. Walker 재사용은 5주 selectExpander와 동일 패턴.");
}

// ---------- S13 NameContext (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · resolve.c", type: "T3", title: "NameContext — 해석 문맥: 어떤 테이블이 보이는가", n: 16, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.4, h: 3.4, size: 11.5,
    header: "src/sqliteInt.h : struct NameContext(3538행) · v3.54.1",
    lines: [
      "struct NameContext {",
      "  Parse *pParse;     /* The parser */",
      "  SrcList *pSrcList; /* 보이는 테이블들(FROM) */",
      "  union {",
      "    ExprList *pEList;  /* 결과 별칭 */",
      "    ...",
      "  } uNC;",
      "  NameContext *pNext; /* 바깥 문맥으로 링크 */",
      "  int nRef;           /* 여기서 해석된 이름 수 */",
      "  int nNcErr;         /* 해석 오류 수 */",
      "  int ncFlags;        /* NC_* 플래그 */",
      "};",
    ],
    hl: [2, 7],
  });
  const nx = 8.25, nw = 4.58;
  s.addText("중첩 문맥 — pNext 체인", { x: nx, y: 1.62, w: nw, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  [["내부 SELECT의 NC", C.tint], ["바깥 SELECT의 NC", C.tint2], ["최외곽 NC → NULL", C.tint2]].forEach((t, i) => {
    const y = 2.0 + i * 1.05;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: nx, y, w: nw, h: 0.8, rectRadius: 0.06, fill: { color: t[1] }, line: { color: C.primMid, width: 1 } });
    s.addText(t[0], { x: nx + 0.2, y, w: nw - 1.3, h: 0.8, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    if (i < 2) {
      arrow(p, s, nx + nw - 0.65, y + 0.83, nx + nw - 0.65, y + 1.02, { width: 2 });
      s.addText("pNext", { x: nx + nw - 1.5, y: y + 0.82, w: 0.85, h: 0.24, align: "right", fontFace: MONO, fontSize: 9.5, bold: true, color: C.accentText, margin: 0 });
    }
  });
  s.addText("안→밖 순서로 검색 — 서브쿼리가 바깥 컬럼을 못 찾으면 한 단식 바깥으로", { x: nx, y: 5.12, w: nw, h: 0.6, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  band(p, s, "\"어떤 이름이 유효한가\"는 트리가 아니라 문맥이 결정한다 — 새 구조체 ➕", { y: 6.0 });
  s.addNotes("3538행 원문 발췌. 중첩 규칙은 3526-3531행 주석 내용.");
}

// ---------- S14 resolveExprStep (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · resolve.c", type: "T5", title: "resolveExprStep — op별 해석 지도", n: 17, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3ResolveExprNames", "resolveExprStep"],
    cur: 1,
    header: "src/resolve.c : resolveExprStep(995행) · v3.54.1",
    lines: [
      "static int resolveExprStep(Walker *pWalker,",
      "                           Expr *pExpr){",
      "  ...",
      "  switch( pExpr->op ){",
      "    case TK_ROW:      /* rowid 특수규칙 */",
      "      pExpr->op = TK_COLUMN;",
      "      ...",
      "    case TK_ID:       /* 여기가 오늘의 길 */",
      "    case TK_DOT:      /* a.b / x.a.b */",
      "      ...",
      "      return lookupName(pParse, zDb, zTable,",
      "                         pRight, pNC, pExpr);",
      "    case TK_FUNCTION: /* 함수 검색·등록 */",
      "      ...",
    ],
    hl: [10, 11],
    note: "식별자(TK_ID·TK_DOT)만 lookupName으로 간다 — 예시 쿼리에서 만드는 명령어: 없음 (a·b가 이 case를 밟는다)",
  });
  s.addNotes("1013행 switch, 1111행 TK_ID case, 1146행 return lookupName 실측.");
}

// ---------- S15 lookupName (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · resolve.c", type: "T5", title: "lookupName — 네임스페이스(SrcList)에서 식별자 검색", n: 18, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3SelectPrep", "sqlite3ResolveSelectNames", "sqlite3ResolveExprNames", "resolveExprStep", "lookupName"],
    cur: 4,
    header: "src/resolve.c : lookupName(278행) · v3.54.1",
    lines: [
      "static int lookupName(Parse *pParse, const char *zDb,",
      "    const char *zTab, const Expr *pRight,",
      "    NameContext *pNC, Expr *pExpr){",
      "  int cnt = 0;",
      "  int eNewExprOp = TK_COLUMN;",
      "  ... /* SrcList 각 항목 × 컬럼 전부 비교 */",
      "        cnt++;",
      "        pExpr->iColumn = j==pTab->iPKey ? -1 : (i16)j;",
      "  ...",
      "  if( pMatch ){",
      "    pExpr->iTable = pMatch->iCursor;",
      "    pExpr->y.pTab = pMatch->pSTab;",
      "  }",
      "  ... /* cnt!=1이면 오류(16장) */",
      "  pExpr->op = eNewExprOp;",
      "}",
    ],
    hl: [7, 10, 15],
    note: "문자(zToken)를 좌표(iTable·iColumn)로 바꾸는 세 줄 — 예시 쿼리에서 만드는 명령어: 없음 (아직 트리)",
  });
  s.addNotes("466행 iColumn, 506행 iTable, 835행 op 확정 — 세 실측 라인이 하이라이트.");
}

// ---------- S16 모호한 이름
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 오류", type: "T2", title: "모호한 이름 — cnt!=1 에러 경로", n: 19, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.62, h: 1.0, size: 12,
    lines: [
      "$ sqlite3 wk6.db \"SELECT a FROM t, t;\"",
      "Parse error: ambiguous column name: a",
    ],
  });
  codePanel(p, s, {
    y: 2.95, h: 1.9, size: 12.5,
    header: "src/resolve.c : lookupName(761행~) · v3.54.1",
    lines: [
      "if( cnt!=1 ){",
      "  ...",
      "  zErr = cnt==0 ? \"no such column\"",
      "                : \"ambiguous column name\";",
      "  if( zTab ){",
      "    sqlite3ErrorMsg(pParse, \"%s: %s.%s\",",
      "                    zErr, zTab, zCol);",
      "  }",
      "}",
    ],
    hl: [3, 6],
  });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.15, fill: C.tint2, title: "cnt == 0", body: "no such column — 철자·스키마 확인 필요", tY: 5.43, ts: 14 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.15, fill: C.tint, title: "cnt >= 2", body: "ambiguous — 어느 테이블의 a인지 지정 필요 (t1.a)", tY: 5.43, ts: 14 });
  s.addNotes("오류 메시지 실측(셸 출력). 785행 삼항 연산자가 두 메시지를 갈라낸다.");
}

// ---------- S17 a는 rowid 별칭
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 특별 규칙", type: "T2", title: "a는 rowid 별칭 — INTEGER PRIMARY KEY의 특별 규칙", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.7, size: 13,
    header: "src/resolve.c : lookupName(463~466행) · v3.54.1",
    lines: [
      "cnt++;",
      "pMatch = pItem;",
      "/* Substitute the rowid (column -1) for the",
      "** INTEGER PRIMARY KEY */",
      "pExpr->iColumn = j==pTab->iPKey ? -1 : (i16)j;",
    ],
    hl: [4],
  });
  tbl(p, s, {
    head: ["쿼리의 컬럼", "aCol 순번", "해석 후 iColumn", "의미"],
    colW: [3.0, 2.4, 3.13, 3.8],
    rows: [
      ["a  (INTEGER PRIMARY KEY)", "0", "-1", "rowid와 동일 — 특별 취급"],
      ["b", "1", "1", "일반 컬럼"],
      ["c", "2", "2", "일반 컬럼"],
    ],
    rowH: 0.55, fs: 12.5, hlRow: 0, y: 3.6,
  });
  band(p, s, "이 규칙 때문에 a=2는 rowid=2 탐색으로 바뀐다 — 실측 EXPLAIN의 SeekRowid가 그 결과 (31장)", { y: 6.0 });
  s.addNotes("t는 a INTEGER PRIMARY KEY — 465행 주석 원문. iPKey==iCol이면 -1.");
}

// ---------- S18 iTable · iColumn 부여
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 결과", type: "T3", title: "iTable · iColumn — Expr에 새기는 좌표", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.0, h: 2.5, size: 12.5,
    header: "src/resolve.c : lookupName(505~508행) · v3.54.1",
    lines: [
      "if( pMatch ){",
      "  pExpr->iTable = pMatch->iCursor;",
      "  assert( ExprUseYTab(pExpr) );",
      "  pExpr->y.pTab = pMatch->pSTab;",
      "  ...",
      "}",
      "/* 835행 */",
      "pExpr->op = eNewExprOp;  /* TK_COLUMN */",
    ],
    hl: [1, 7],
  });
  const dx = 7.9, dw = 4.93;
  const cells = [["Expr \"a\"", "iTable = 커서번호", "iColumn = -1 (rowid)", C.accentSoft], ["Expr \"b\"", "iTable = 커서번호", "iColumn = 1", C.tint]];
  cells.forEach((c, i) => {
    const y = 1.75 + i * 1.25;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: dx, y, w: dw, h: 1.1, rectRadius: 0.07, fill: { color: c[3] }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText([
      { text: c[0] + "  →  TK_COLUMN", options: { fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, breakLine: true } },
      { text: c[1] + " · " + c[2], options: { fontFace: MONO, fontSize: 11, color: C.muted } },
    ], { x: dx + 0.25, y, w: dw - 0.5, h: 1.1, valign: "middle", margin: 0 });
  });
  s.addText("커서번호는 selectExpander가 미리 배정(25장) — 해석은 그 번호를 가져다 쓴다", { x: dx, y: 4.35, w: dw, h: 0.6, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  band(p, s, "커서 번호(어느 테이블) + 컬럼 번호(어느 열) — 이 좌표가 7주 커서 apCsr[]와 만난다", { y: 5.75 });
  s.addNotes("506행 iTable=pMatch->iCursor 실측. 좌표 개념 — OP_Column의 p1·p2와 1:1.");
}

// ---------- S19 SELECT 절별 해석 순서 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 순서", type: "T5", title: "SELECT 절별 해석 순서 — 규칙의 순서", n: 22, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3SelectPrep", "sqlite3ResolveSelectNames", "resolveSelectStep"],
    cur: 2,
    header: "src/resolve.c : resolveSelectStep(1889행) · v3.54.1",
    lines: [
      "static int resolveSelectStep(Walker *pWalker,",
      "                             Select *p){",
      "  ...",
      "  /* ① FROM 속 서브쿼리 먼저 */",
      "  sqlite3ResolveSelectNames(pParse,",
      "        pItem->u4.pSubq->pSelect, pOuterNC);",
      "  /* ② 결과 목록(pEList) */",
      "  sNC.pSrcList = p->pSrc;",
      "  sNC.pNext = pOuterNC;",
      "  sqlite3ResolveExprListNames(&sNC, p->pEList);",
      "  /* ③ WHERE — 별칭 참조를 위해 늦게 */",
      "  sNC.uNC.pEList = p->pEList;",
      "  sqlite3ResolveExprNames(&sNC, p->pWhere);",
    ],
    hl: [8, 12],
    note: "실측 순서는 FROM(서브쿼리) → 결과 목록 → WHERE — WHERE가 결과 별칭을 쓸 수 있으려면 목록이 먼저 (계획의 FROM→WHERE→목록에서 교정)",
  });
  s.addNotes("1972행 ①, 2001행 ②, 2026/2036행 ③ — 원문 라인. 별칭 확장 규칙(2017행 주석)이 순서의 이유.");
}

// ---------- S20 해석 전/후 트리 대조 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 대조", type: "T4", title: "해석 전/후 — a = 2 트리 대조 (5주 그림 재생)", n: 23, total: T, weekLabel: WK });
  const node = (x, y, w, h, l1, l2, hot) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: hot ? C.accentSoft : C.tint }, line: { color: hot ? C.accent : C.line, width: hot ? 2 : 1 }, shadow: shadow() });
    s.addText([
      { text: l1, options: { fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, breakLine: !!l2 } },
      { text: l2, options: { fontFace: MONO, fontSize: 10, color: C.muted } },
    ], { x: x + 0.08, y, w: w - 0.16, h, align: "center", valign: "middle", margin: 0 });
  };
  s.addText("해석 전 (5주 산출물)", { x: 0.7, y: 1.55, w: 4.5, h: 0.3, align: "center", fontFace: F, fontSize: 13, bold: true, color: C.muted, margin: 0 });
  node(1.9, 2.05, 2.1, 0.75, "TK_EQ", "= (a, 2)", false);
  node(0.7, 3.5, 1.9, 0.85, "TK_ID", 'zToken: "a"', true);
  node(3.2, 3.5, 1.9, 0.85, "TK_INTEGER", "u.iValue: 2", false);
  arrow(p, s, 2.3, 2.82, 1.75, 3.46, { width: 1.75 });
  arrow(p, s, 3.6, 2.82, 4.1, 3.46, { width: 1.75 });
  s.addText("해석 후 (오늘의 산출물)", { x: 7.5, y: 1.55, w: 5.0, h: 0.3, align: "center", fontFace: F, fontSize: 13, bold: true, color: C.muted, margin: 0 });
  node(8.6, 2.05, 2.3, 0.75, "TK_EQ", "= (a, 2)", false);
  node(7.3, 3.5, 2.6, 0.85, "TK_COLUMN", "iTable:0  iColumn:-1", true);
  node(10.3, 3.5, 2.0, 0.85, "TK_INTEGER", "u.iValue: 2", false);
  arrow(p, s, 9.1, 2.82, 8.6, 3.46, { width: 1.75 });
  arrow(p, s, 10.4, 2.82, 11.2, 3.46, { width: 1.75 });
  arrow(p, s, 5.55, 3.9, 6.55, 3.9, { width: 3, color: C.accent });
  s.addText("lookupName", { x: 5.35, y: 3.5, w: 1.5, h: 0.3, align: "center", fontFace: MONO, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "바뀐 것은 왼쪽 잎 하나 — zToken이 사라지고 좌표가 새겨진다 (주황 노드)", { y: 5.6 });
  s.addNotes("5주 Select 트리 그림의 좌우 대조판. iTable=0은 최종 커서 번호.");
}

// ---------- S21 해석 전/후 큰 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 대조", type: "T4", title: "해석 전/후 큰 그림 — Select 전체에 바뀐 필드 ➕", n: 24, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.2, y: 1.6, w: 3.0, h: 0.75, rectRadius: 0.07, fill: { color: C.prim }, shadow: shadow() });
  s.addText("Select  (sqlite3SelectPrep 대상)", { x: 5.2, y: 1.6, w: 3.0, h: 0.75, align: "center", valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: C.white, margin: 0 });
  const kids = [
    [0.7, "pEList", "b: TK_ID → TK_COLUMN", "iColumn=1", true],
    [4.4, "pSrc", "t — 변화 없음", "커서 0 배정만", false],
    [8.3, "pWhere", "a=2 — a가 교체", "a: iColumn=-1", true],
  ];
  kids.forEach((k) => {
    const x = k[0];
    arrow(p, s, 6.7, 2.38, x + 1.6, 2.9, { width: 1.75, color: C.primMid });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.95, w: 3.4, h: 0.95, rectRadius: 0.07, fill: { color: k[4] ? C.accentSoft : C.tint2 }, line: { color: k[4] ? C.accent : C.line, width: k[4] ? 1.75 : 1 } });
    s.addText([
      { text: k[1], options: { fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, breakLine: true } },
      { text: k[2] + "  ·  " + k[3], options: { fontFace: MONO, fontSize: 10, color: C.muted } },
    ], { x: x + 0.15, y: 2.95, w: 3.1, h: 0.95, align: "center", valign: "middle", margin: 0 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.3, y: 4.35, w: 1.65, h: 0.8, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
  s.addText("TK_COLUMN\niColumn=-1", { x: 8.3, y: 4.35, w: 1.65, h: 0.8, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.15, y: 4.35, w: 1.55, h: 0.8, rectRadius: 0.06, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  s.addText("TK_INTEGER\n2", { x: 10.15, y: 4.35, w: 1.55, h: 0.8, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: C.muted, margin: 0 });
  arrow(p, s, 9.6, 3.93, 9.15, 4.31, { width: 1.5, color: C.primMid });
  arrow(p, s, 10.4, 3.93, 10.9, 4.31, { width: 1.5, color: C.primMid });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 4.35, w: 1.9, h: 0.36, rectRadius: 0.05, fill: { color: C.accent } });
  s.addText("주황 = 해석으로 바뀐 곳", { x: MAR, y: 4.35, w: 1.9, h: 0.36, align: "center", valign: "middle", fontFace: F, fontSize: 9.5, bold: true, color: C.white, margin: 0 });
  band(p, s, "SELECT b FROM t WHERE a=2 — 바뀐 필드는 딱 두 곳: pEList의 b, pWhere의 a ➕", { y: 5.75 });
  s.addNotes("전체 트리 관점 확대판(신규 자산). pSrc는 검색 대상일 뿐 바뀌지 않는다.");
}

// ---------- S22 의미가 생기는 순간
{
  const s = p.addSlide();
  frame(p, s, { block: "이름 해석 · 정리", type: "T2", title: "\"의미가 생기는 순간\"", n: 25, total: T, weekLabel: WK });
  s.addText("이 시점부터\n트리는 실행 가능한\n형태를 향해 간다.", { x: MAR, y: 1.9, w: 8.2, h: 2.6, fontFace: F, fontSize: 38, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  card(p, s, { x: 9.0, y: 1.9, w: 3.83, h: 1.35, fill: C.tint2, title: "그 전에는", body: "\"a\"가 무엇인지 아무도 모른다 — 토큰일 뿐", tY: 2.08, ts: 13.5 });
  card(p, s, { x: 9.0, y: 3.4, w: 3.83, h: 1.35, fill: C.tint, title: "지금부터는", body: "a = \"커서 0의 rowid\" — 물건을 집을 손이 있다", tY: 3.58, ts: 13.5 });
  rows3(p, s, [
    { lead: "남은 일은 기계적이다", desc: "트리를 순회하며 좌표를 명령어로 옮기기 — 2부·3부의 내용" },
    { lead: "같은 원리가 어디에나", desc: "인덱스 이름·함수 이름·별칭 — 전부 같은 해석기(resolver)를 지난다" },
  ], { y: 4.85, rowH: 0.9 });
  s.addNotes("파트 1 마무리 선언 슬라이드 — 다음은 SELECT 준비.");
}

// ---------- D3 섹션: SELECT의 준비 — select.c (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "SELECT의 준비 — select.c", bridge: "이름에 좌표가 붙었다", q: "SELECT 전체는 어떤 순서로 다듬어지나?", n: 26, total: T, weekLabel: WK });
}

// ---------- S23 sqlite3Select 개관 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · select.c", type: "T5", title: "sqlite3Select 개관 — 입구가 무엇을 부르는가", n: 27, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3Select"],
    cur: 2,
    header: "src/select.c : sqlite3Select(7741행) · v3.54.1",
    lines: [
      "int sqlite3Select(",
      "  Parse *pParse,     /* The parser context */",
      "  Select *p,         /* The SELECT statement */",
      "  SelectDest *pDest  /* 쿼리 결과를 보낼 곳 */",
      "){",
      "  Vdbe *v;           /* 만들고 있는 VM */",
      "  ...",
      "  v = sqlite3GetVdbe(pParse);  /* VM이 없으면 생성 */",
      "  ...",
      "  /* 훑기 목록(개관):",
      "     SelectPrep(확장·해석) → 집계 판단",
      "     → 코드 생성(WhereBegin·ExprCode·ResultRow) */",
    ],
    hl: [7],
    note: "이 문의 모든 명령어가 이 함수 안에서 뿌려진다 — 예시 쿼리가 만드는 명령어: EXPLAIN 11줄 전부 (49장)",
  });
  s.addNotes("7741행 서명·7766행 GetVdbe 실측. 훑기 목록은 개관(함수명은 실재).");
}

// ---------- S24 sqlite3SelectPrep (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · select.c", type: "T5", title: "sqlite3SelectPrep — 확장(*)·해석 준비 3단계", n: 28, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3Select", "sqlite3SelectPrep"],
    cur: 2,
    header: "src/select.c : sqlite3SelectPrep(6580행) · v3.54.1",
    lines: [
      "void sqlite3SelectPrep(",
      "  Parse *pParse, Select *p,",
      "  NameContext *pOuterNC",
      "){",
      "  ...",
      "  sqlite3SelectExpand(pParse, p);   /* ① 펼치기 */",
      "  if( pParse->nErr ) return;",
      "  sqlite3ResolveSelectNames(pParse, p,",
      "                            pOuterNC); /* ② 해석 */",
      "  if( pParse->nErr ) return;",
      "  sqlite3SelectAddTypeInfo(pParse, p);",
      "}",
    ],
    hl: [5, 8],
    note: "① 펼치기(25장) → ② 이름 해석(12~19장) → ③ 타입 정보 — 오늘 목차 그대로 · 만드는 명령어: 없음",
  });
  s.addNotes("6589/6591/6593행 원문 순서. 각 단계 사이 에러 조기 탈출.");
}

// ---------- S25 selectExpander (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · select.c", type: "T5", title: "selectExpander — `*` 펼치기와 커서 배정", n: 29, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3SelectExpand", "selectExpander"],
    cur: 2,
    header: "src/select.c : selectExpander(6082행) · v3.54.1",
    lines: [
      "static int selectExpander(Walker *pWalker,",
      "                          Select *p){",
      "  p->selFlags |= SF_Expanded;",
      "  ...",
      "  /* FROM 항목에 커서 번호 배정 */",
      "  sqlite3SrcListAssignCursors(pParse, pTabList);",
      "  /* FROM의 테이블 찾기·서브쿼리 임시 Table */",
      "  for(i=0; i<pTabList->nSrc; i++){ ... }",
      "  ...",
      "  /* pEList의 \"*\"을 컬럼 목록으로 펼친다 */",
      "  ...  pNew = sqlite3ExprListAppend(pParse,",
      "                pNew, a[k].pExpr);",
      "  p->pEList = pNew;",
      "}",
    ],
    hl: [5, 10],
    note: "`*`는 이순간 a,b,c 컬럼 목록이 된다 — 만드는 명령어: 없음 (트리 확장), 커서 배정이 iTable의 원천",
  });
  s.addNotes("6093행 SF_Expanded, 6121행 AssignCursors, 펼치기는 ExprListAppend 루프(6255행 근방) 실측.");
}

// ---------- S26 펼치기 후 트리 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · select.c", type: "T4", title: "펼치기 후 — 예시 쿼리의 pEList 확정", n: 30, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.9, y: 2.0, w: 4.6, h: 1.0, rectRadius: 0.07, fill: { color: C.prim }, shadow: shadow() });
  s.addText("pEList = [ Expr(TK_COLUMN, \"b\") ]", { x: 0.9, y: 2.0, w: 4.6, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.white, margin: 0 });
  s.addText("SELECT b FROM t WHERE a=2 — 별표 없음 → 이미 확정된 목록 그대로", { x: 0.9, y: 3.2, w: 4.6, h: 0.6, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  codePanel(p, s, {
    x: 6.0, y: 1.62, w: 6.83, h: 2.35, size: 10.5,
    header: "실측 EXPLAIN — SELECT * FROM t (대조) · v3.54.1",
    lines: [
      "4    Rowid          0     1     0    r[1]=t.rowid",
      "5    Column         0     1     2    r[2]= cursor 0 column 1",
      "6    Column         0     2     3    r[3]= cursor 0 column 2",
      "8    ResultRow      1     3     0    output=r[1..3]",
    ],
    hl: [3],
    note: "* 였다면 컬럼 3개로 펼쳐져 ResultRow가 r[1..3] — 만드는 명령어: Rowid·Column×2·ResultRow",
    noteY: 4.15,
  });
  band(p, s, "b 하나 = 컬럼 하나 — 펼치기 결과가 곧 ResultRow의 폭 (p2=1)", { y: 5.6 });
  s.addNotes("실측: SELECT * FROM t의 EXPLAIN 4줄 발췌. b만 고른 우리 쿼리는 ResultRow 2 1.");
}

// ---------- S27 서브쿼리 평탄화
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · 최적화", type: "T2", title: "서브쿼리 평탄화 — 이름만 소개 (SELECT 속 SELECT 합치기)", n: 31, total: T, weekLabel: WK });
  s.addText("SELECT b FROM (SELECT …)  →  SELECT 한 개로", { x: MAR, y: 1.85, w: 12.33, h: 0.6, align: "center", fontFace: MONO, fontSize: 19, bold: true, color: C.primDeep, margin: 0 });
  rows3(p, s, [
    { lead: "flattenSubquery (select.c 4383행)", desc: "FROM의 서브쿼리를 바깥 SELECT에 흡수 — 루프 두 개를 하나로" },
    { lead: "오늘은 이름만", desc: "조건이 까다롭다(주석만 규칭 수십 조건) — 결과만 기억: 트리가 더 낮아진다" },
  ], { y: 2.85, rowH: 1.1 });
  band(p, s, "해석 전에 트리 모양부터 다듬는다 — 확장(펼치기)과 해석 사이의 최적화 계층", { y: 5.45 });
  s.addNotes("4383행 flattenSubquery 서명 실측. 심화는 9주 플래너와 함께.");
}

// ---------- S28 집계 판단
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · 최적화", type: "T2", title: "집계 판단 — aggregate 흐름 이름만 (8주 연결)", n: 32, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "isAgg · SF_Aggregate", desc: "count(*)·sum(…)이 있으면 SELECT의 코드 생성 경로가 달라진다" },
    { lead: "AggInfo", body: "", desc: "누산기(accumulator) 레지스터 묶음 — xStep·xFinal 호출이 8주 주제" },
    { lead: "예시 쿼리는 비집계", desc: "a=2는 순수 필터 — 오늘 경로만 밟는다 (집계 EXPLAIN은 8주)" },
  ], { rowH: 1.2 });
  band(p, s, "집계 = \"상태를 가진 표현식\" — 일반 표현식 코드 생성의 확장판", { y: 5.5 });
  s.addNotes("개념 이름만(계획 지시). select.c의 sNC.ncFlags & NC_HasAgg 판단 근거.");
}

// ---------- S29 SELECT 처리 순서 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · 순서", type: "T4", title: "SELECT 처리 순서 — 논리적 파이프라인", n: 33, total: T, weekLabel: WK });
  const stages = [["FROM", "t 열기"], ["WHERE", "a=2 필터"], ["GROUP BY", "(없음)"], ["HAVING", "(없음)"], ["결과 목록", "b 뽑기"], ["ORDER BY", "(없음)"]];
  const bw = 1.86, gap = 0.13, y0 = 2.15, fh = 1.25;
  stages.forEach((st, i) => {
    const x = MAR + i * (bw + gap);
    const on = i === 0 || i === 1 || i === 4;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.08, fill: { color: on ? CG : C.tint2 }, shadow: on ? shadow() : undefined });
    s.addText(st[0], { x: x + 0.08, y: y0 + 0.14, w: bw - 0.16, h: 0.4, align: "center", fontFace: F, fontSize: 13.5, bold: true, color: on ? C.white : C.muted, margin: 0 });
    s.addText(st[1], { x: x + 0.08, y: y0 + 0.6, w: bw - 0.16, h: 0.5, align: "center", fontFace: F, fontSize: 11, color: on ? "DDEBEA" : C.muted, margin: 0 });
    if (i < 5) arrow(p, s, x + bw + 0.005, y0 + fh / 2, x + bw + gap - 0.005, y0 + fh / 2, { width: 1.75 });
  });
  card(p, s, { x: MAR, y: 4.05, w: 6.0, h: 1.35, fill: C.tint, title: "SQL 문장 순서 ≠ 처리 순서", body: "문장은 SELECT…FROM…WHERE — 처리는 FROM부터", tY: 4.25, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.05, w: 6.03, h: 1.35, fill: C.tint2, title: "예시 쿼리가 통과하는 문 3개", body: "FROM → WHERE → 결과 목록 — 나머지는 건너뛴다", tY: 4.25, ts: 14.5 });
  band(p, s, "이 순서가 코드 생성 순서이기도 하다 — 아래에서 위로 뿌린다", { y: 5.75 });
  s.addNotes("논리 순서 파이프라인(기준 그림 후보). 색은 ④ CodeGen 고유색.");
}

// ---------- S30 예시 쿼리가 할 일 목록
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · 마무리", type: "T2", title: "예시 쿼리가 할 일 목록 — 아직 명령어는 없다", n: 34, total: T, weekLabel: WK });
  const items = [["①", "t 열기", "파일에서 루트 페이지 2의 테이블"], ["②", "a=2 필터", "각 행의 a(rowid)를 2와 비교"], ["③", "b 뽑기", "통과한 행의 b를 결과로 반환"]];
  items.forEach((it, i) => {
    const y = 1.8 + i * 1.3;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.1, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(it[0], { x: MAR + 0.35, y: y + 0.12, w: 0.8, h: 0.85, fontFace: F, fontSize: 30, bold: true, color: C.primMid, margin: 0 });
    s.addText(it[1], { x: MAR + 1.4, y: y + 0.14, w: 3.4, h: 0.5, fontFace: F, fontSize: 19, bold: true, color: C.text, margin: 0 });
    s.addText(it[2], { x: MAR + 1.4, y: y + 0.62, w: 9.5, h: 0.4, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.0, y: y + 0.35, w: 1.1, h: 0.42, rectRadius: 0.05, fill: { color: C.tint } });
    s.addText("ops ?", { x: 11.0, y: y + 0.35, w: 1.1, h: 0.42, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: C.primDeep, margin: 0 });
  });
  band(p, s, "해야 할 일은 정해졌다 — 이제 일의 단위를 명령어로 바꾼다 (파트 3: 코드 생성)", { y: 5.95 });
  s.addNotes("파트 2 마무리. ops ? 칩이 다음 파트에서 채워진다.");
}

// ---------- S31 where는 오늘 안 간다
{
  const s = p.addSlide();
  frame(p, s, { block: "SELECT 준비 · 경계", type: "T2", title: "where는 오늘 안 간다 — sqlite3WhereBegin은 9주", n: 35, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y: 1.75, w: 6.5, h: 1.0, rectRadius: 0.08, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("sqlite3WhereBegin(pParse, pTabList, pWhere, …)", { x: 3.4, y: 1.75, w: 6.5, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
  card(p, s, { x: MAR, y: 3.1, w: 6.0, h: 1.5, fill: C.tint, title: "a=2 (실측)", body: "Integer + SeekRowid 2줄 — rowid 규칙(17장)이 플래너에서 탐색으로 승격", tY: 3.3, ts: 13.5 });
  card(p, s, { x: 6.8, y: 3.1, w: 6.03, h: 1.5, fill: C.tint2, title: "a+1=3 (실측)", body: "Rowid + Add + Ne + 루프(Rewind·Next) — 일반 비교 필터", tY: 3.3, ts: 13.5 });
  rows3(p, s, [
    { lead: "오늘의 경계", desc: "WHERE 절의 \"어떻게 찾을지\" 선택(인덱스·순서·비용)은 9주 — 오늘은 표현식 하나가 명령어가 되는 원리" },
  ], { y: 4.75, rowH: 0.9 });
  band(p, s, "두 EXPLAIN의 차이가 곧 where.c의 존재 이유 — 56~57장에서 나란히 본다", { y: 6.0 });
  s.addNotes("경계 표지판. 실측 두 케이스가 9주 예고의 증거.");
}

// ---------- D4 섹션: 표현식 → 명령어 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: '표현식 → 명령어', bridge: '트리가 선언에서 실행 가능으로 넘어온다', q: 'Expr 노드 하나는 몇 개의 opcode가 되나?', n: 36, total: T, weekLabel: WK });
}

// ---------- S32 코드 생성이란
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · expr.c", type: "T2", title: "코드 생성이란 — 트리 순회하며 명령어 뿌리기", n: 37, total: T, weekLabel: WK });
  s.addText("레지스터 머신을\n조립한다.", { x: MAR, y: 1.85, w: 7.5, h: 1.9, fontFace: F, fontSize: 40, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  rows3(p, s, [
    { lead: "입력은 트리, 출력은 배열", desc: "Expr 노드 하나 → OP_ 명령어 한 줄 이상 — aOp[] 뒤에 붙인다" },
    { lead: "값은 레지스터로", desc: "모든 중간값이 번호 붙은 슬롯(r1, r2, …)을 지난다 — 변수 이름은 없다" },
    { lead: "순서는 트리의 아래부터", desc: "잎(상수·컬럼)을 먼저 계산해 두고 가지가 그것을 소비" },
  ], { y: 3.8, rowH: 0.82 });
  band(p, s, "\"뿌린다\"가 정확한 동사 — 코드 생성은 배열의 끝에 계속 쓰기만 한다", { y: 6.45 });
  s.addNotes("파트 3 개관 선언.");
}

// ---------- D5 섹션: 레지스터·라벨·FinishCoding (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: "레지스터·라벨·FinishCoding", bridge: "명령어 뿌리기의 원리를 봤다", q: "앞으로 점프하는 명령은 누가 마무리하나?", n: 38, total: T, weekLabel: WK });
}

// ---------- S33 레지스터 모델 그림 (T4, 신규 자산)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 레지스터", type: "T4", title: "레지스터 모델 — pParse->nMem 배열 ➕ (신규 그림)", n: 39, total: T, weekLabel: WK });
  s.addText("pParse->nMem ( = 5 )  —  번호만 있는 변수들", { x: MAR, y: 1.7, w: 12.33, h: 0.35, align: "center", fontFace: MONO, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
  const regs = [
    ["r1", "a+1 결과", "Add가 씀", C.tint],
    ["r2", "t.rowid (임시)", "쓰고 반납", C.accentSoft],
    ["r3", "1 (상수)", "맨 끝에 채움", C.tint],
    ["r4", "3 (상수)", "맨 끝에 채움", C.tint],
    ["r5", "b (결과)", "ResultRow", C.prim],
  ];
  regs.forEach((r, i) => {
    const x = 0.86 + i * 2.35;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.25, w: 2.2, h: 1.75, rectRadius: 0.07, fill: { color: r[3] }, line: { color: r[3] === C.prim ? C.prim : C.line, width: 1 }, shadow: shadow() });
    s.addText(r[0], { x, y: 2.4, w: 2.2, h: 0.5, align: "center", fontFace: MONO, fontSize: 20, bold: true, color: r[3] === C.prim ? C.white : C.primDeep, margin: 0 });
    s.addText(r[1], { x: x + 0.1, y: 2.95, w: 2.0, h: 0.4, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: r[3] === C.prim ? "DDEBEA" : C.text, margin: 0 });
    s.addText(r[2], { x: x + 0.1, y: 3.38, w: 2.0, h: 0.35, align: "center", fontFace: F, fontSize: 10.5, color: r[3] === C.prim ? "AFC9DB" : C.muted, margin: 0 });
  });
  s.addText("a+1=3 실측(EXPLAIN B) 레지스터 사용표", { x: MAR, y: 4.25, w: 12.33, h: 0.3, align: "center", fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 4.7, w: 3.95, h: 1.15, fill: C.tint2, title: "이름이 없다", body: "r3이라는 이름뿐 — 타입도 없다(값이 결정)", tY: 4.88, ts: 13.5 });
  card(p, s, { x: 4.69, y: 4.7, w: 3.95, h: 1.15, fill: C.tint2, title: "수명이 다르다", body: "임시(r2)는 반납, 상수는 영구, 결과는 step까지", tY: 4.88, ts: 13.5 });
  card(p, s, { x: 8.88, y: 4.7, w: 3.95, h: 1.15, fill: C.tint, title: "총수 = nMem", body: "이 값이 Vdbe.nMem이고 7주 aMem[]의 크기", tY: 4.88, ts: 13.5 });
  band(p, s, "번호 · 값 · 수명 — 레지스터의 3요소 (47장에서 총수 확정)", { y: 6.15 });
  s.addNotes("신규 다이어그램 2호. r1..r5 역할은 EXPLAIN B 실측에서 그대로 읽은 것.");
}

// ---------- S34 sqlite3ExprCode 진입 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · expr.c", type: "T5", title: "sqlite3ExprCode 진입 — target 레지스터 인자 ➕", n: 40, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ExprCode", "sqlite3ExprCodeTarget"],
    cur: 1,
    header: "src/expr.c : sqlite3ExprCode(6023행) · v3.54.1",
    lines: [
      "void sqlite3ExprCode(Parse *pParse, Expr *pExpr,",
      "                     int target){",
      "  int inReg;",
      "  ...",
      "  assert( target>0 && target<=pParse->nMem );",
      "  inReg = sqlite3ExprCodeTarget(pParse, pExpr,",
      "                                target);",
      "  if( inReg!=target ){",
      "    ...",
      "    op = OP_SCopy;",
      "    sqlite3VdbeAddOp2(pParse->pVdbe, op,",
      "                      inReg, target);",
      "  }",
      "}",
    ],
    hl: [4, 5],
    note: "\"이 식의 값을 rN에 놓아라\" — target이 함수의 두번째 축 · 예시 명령어: SCopy inReg,target (r[5]←…)",
  });
  s.addNotes("6023행 서명·6027행 assert·6030행 위임·6042행 SCopy 실측. target 개념 ➕(계획).");
}

// ---------- S35 ExprCodeTarget switch 지도 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · expr.c", type: "T5", title: "sqlite3ExprCodeTarget — switch 지도", n: 41, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3ExprCode", "sqlite3ExprCodeTarget"],
    cur: 1,
    header: "src/expr.c : sqlite3ExprCodeTarget(5064행) · v3.54.1",
    lines: [
      "int sqlite3ExprCodeTarget(Parse *pParse,",
      "                          Expr *pExpr, int target){",
      "  Vdbe *v = pParse->pVdbe;",
      "  int inReg = target;",
      "  ...",
      "  assert( target>0 && target<=pParse->nMem );",
      "  switch( op ){",
      "    case TK_AGG_COLUMN: ...  /* 8주 */",
      "    case TK_COLUMN:     ...  /* 38장 */",
      "    case TK_INTEGER:    ...  /* 37장 */",
      "    case TK_EQ:         ...  /* 40장 */",
      "    case TK_PLUS:       ...  /* 39장 */",
      "    ...  /* case가 수십 개 */",
      "  }",
      "}",
    ],
    hl: [6],
    note: "op 하나당 명령어 뿌리기 하나 — 예시 쿼리가 만드는 명령어: Rowid · Add · Ne · Column · Integer",
  });
  s.addNotes("5090행 switch 실측. 7주 VdbeExec의 switch와 짝 — 만드는 쪽/실행하는 쪽.");
}

// ---------- S36 재귀 구조 그림 (T4, 신규 자산)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · expr.c", type: "T4", title: "재귀 구조 — 코드 생성은 트리 모양 그대로 ➕ (신규 그림)", n: 42, total: T, weekLabel: WK });
  const node = (x, y, w, h, t1, t2, hot) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: hot ? C.accentSoft : C.tint }, line: { color: hot ? C.accent : C.line, width: hot ? 1.75 : 1 } });
    s.addText([
      { text: t1, options: { fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, breakLine: !!t2 } },
      { text: t2, options: { fontFace: MONO, fontSize: 9.5, color: C.muted } },
    ], { x: x + 0.06, y, w: w - 0.12, h, align: "center", valign: "middle", margin: 0 });
  };
  node(0.8, 1.75, 2.5, 0.8, "TK_EQ", "= (  , 3)");
  node(0.8, 3.05, 2.5, 0.8, "TK_PLUS", "a + 1", true);
  node(0.8, 4.35, 2.5, 0.8, "TK_COLUMN a / TK_INTEGER 1", "잎들", false);
  arrow(p, s, 2.05, 2.57, 2.05, 3.03, { width: 1.75 });
  arrow(p, s, 2.05, 3.87, 2.05, 4.33, { width: 1.75 });
  const ops = [
    ["5    Add            3     2     1", "r[1]=r[3]+r[2]"],
    ["7    Ne             4    11     1", "r[1]≠r[4]면 goto 11"],
    ["4    Rowid          0     2     0", "r[2]=t.rowid"],
  ];
  ops.forEach((o, i) => {
    const y = 1.75 + i * 1.05;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.6, y, w: 4.6, h: 0.85, rectRadius: 0.06, fill: { color: C.codeBg }, shadow: shadow() });
    s.addText([
      { text: o[0], options: { fontFace: MONO, fontSize: 10.5, bold: true, color: C.codeHl, breakLine: true } },
      { text: o[1], options: { fontFace: MONO, fontSize: 9.5, color: C.codeTx } },
    ], { x: 5.8, y, w: 4.2, h: 0.85, valign: "middle", margin: 0 });
  });
  arrow(p, s, 3.35, 3.45, 5.55, 2.17, { width: 1.75, color: C.accent });
  arrow(p, s, 3.35, 2.15, 5.55, 2.8, { width: 1.75, color: C.primMid });
  arrow(p, s, 3.35, 4.75, 5.55, 3.35, { width: 1.75, color: C.primMid });
  card(p, s, { x: 10.5, y: 1.75, w: 2.35, h: 2.9, fill: C.tint2, title: "트리 = 재귀", body: "잎을 먼저 계산 →\n가지가 소비 →\n뿌리가 판정", tY: 1.95, ts: 13, bs: 11.5 });
  band(p, s, "가지 노드는 자식의 결과 레지스터 번호만 받는다 — 트리 깊이 = 호출 깊이", { y: 5.75 });
  s.addNotes("신규 다이어그램 3호. ops는 EXPLAIN B 실측 줄.");
}

// ---------- S37 TK_INTEGER → OP_Integer (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · case", type: "T5", title: "TK_INTEGER → OP_Integer — 상수를 레지스터에", n: 43, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3FinishCoding", "sqlite3ExprCode", "sqlite3ExprCodeTarget"],
    cur: 2,
    header: "src/expr.c : sqlite3ExprCodeTarget(5223행) · v3.54.1",
    lines: [
      "case TK_INTEGER: {",
      "  codeInteger(pParse, pExpr, 0, target);",
      "  return target;",
      "}",
      "case TK_TRUEFALSE: {",
      "  sqlite3VdbeAddOp2(v, OP_Integer,",
      "     sqlite3ExprTruthValue(pExpr), target);",
      "  return target;",
      "}",
      "",
      "/* 실측 EXPLAIN (a+1=3, 맨 뒤 상수 블록) */",
      "15   Integer        1     3     0    r[3]=1",
      "16   Integer        3     4     0    r[4]=3",
    ],
    hl: [11, 12],
    note: "이 함수가 예시 쿼리에서 만드는 명령어: Integer 1 3 · Integer 3 4 — p2가 레지스터 번호",
  });
  s.addNotes("5223행 codeInteger 위임 실측. 상수가 왜 프로그램 맨 뒤(15·16번지)에 있는지는 48·51장.");
}

// ---------- S38 TK_COLUMN → OP_Column (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · case", type: "T5", title: "TK_COLUMN → OP_Column — 커서에서 레지스터로", n: 44, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ExprCode", "sqlite3ExprCodeTarget"],
    cur: 2,
    header: "src/expr.c : sqlite3ExprCodeTarget(5136행) · v3.54.1",
    lines: [
      "case TK_COLUMN: {",
      "  int iTab = pExpr->iTable;",
      "  ...  /* 특수 경로 몇 갈래 */",
      "  assert( pExpr->y.pTab!=0 );",
      "  iReg = sqlite3ExprCodeGetColumn(pParse,",
      "           pExpr->y.pTab,   /* 어느 테이블 */",
      "           pExpr->iColumn,  /* 어느 컬럼 */",
      "           iTab,            /* 어느 커서 */",
      "           target, 0);",
      "  return iReg;",
      "}",
      "/* 실측 */ 9  Column  0  1  5   r[5]=cursor 0 column 1",
    ],
    hl: [4, 13],
    note: "이 함수가 예시 쿼리에서 만드는 명령어: Column 0 1 5 — p1=커서 p2=컬럼 p3=레지스터(좌표의 실현)",
  });
  s.addNotes("5136행 case·5218행 ExprCodeGetColumn 위임 실측. 18장 좌표가 그대로 p1·p2로.");
}

// ---------- S39 TK_PLUS → OP_Add (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · case", type: "T5", title: "TK_PLUS → OP_Add — 좌우 재귀 + 더하기", n: 45, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "sqlite3ExprIfFalse", "sqlite3ExprCodeTarget"],
    cur: 2,
    header: "src/expr.c : sqlite3ExprCodeTarget(5348행) · v3.54.1",
    lines: [
      "case TK_PLUS:   /* − * / % & | << >> || 동일 */",
      "  assert( TK_PLUS==OP_Add );",
      "  ...",
      "  r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft,",
      "                           &regFree1);",
      "  r2 = sqlite3ExprCodeTemp(pParse, pExpr->pRight,",
      "                           &regFree2);",
      "  sqlite3VdbeAddOp3(v, op, r2, r1, target);",
      "  /* 실측 */ 4  Rowid  0  2  0   r[2]=t.rowid",
      "            5  Add    3  2  1   r[1]=r[3]+r[2]",
      "            6  ReleaseReg 2 …   r[2] 반납",
    ],
    hl: [7, 8],
    note: "좌우를 임시 레지스터에 재귀 계산 → 한 줄로 합친다 — 만드는 명령어: Rowid · Add · ReleaseReg",
  });
  s.addNotes("5359행 assert(TK_PLUS==OP_Add)·5376행 AddOp3 실측. TK_와 OP_ 번호가 같다는 설계.");
}

// ---------- S40 TK_EQ → OP_Eq + 점프 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · case", type: "T5", title: "TK_EQ → OP_Eq — 값 문맥의 비교 (분기와 세트)", n: 46, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ExprCodeTarget"],
    cur: 1,
    header: "src/expr.c : sqlite3ExprCodeTarget(5305행) · v3.54.1",
    lines: [
      "case TK_EQ: {",
      "  ...",
      "  r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft,",
      "                           &regFree1);",
      "  r2 = sqlite3ExprCodeTemp(pParse, pExpr->pRight,",
      "                           &regFree2);",
      "  sqlite3VdbeAddOp2(v, OP_Integer, 1, inReg);",
      "  codeCompare(pParse, pLeft, pExpr->pRight,",
      "      op, r1, r2, sqlite3VdbeCurrentAddr(v)+2,",
      "      p5, ...);",
      "  ...  /* 거짓이면 0 또는 NULL */",
      "}",
    ],
    hl: [6, 7],
    note: "값이 필요한 곳(예: SELECT a=2)의 Eq — 1을 놓고 비교로 뒤집는다 · WHERE 문맥은 다음 두 장",
  });
  s.addNotes("5318행 OP_Integer 1·5319행 codeCompare 실측. 값 문맥 vs 점프 문맥의 갈림길.");
}

// ---------- S41 점프 라벨 그림 (T4, 신규 자산)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 점프", type: "T4", title: "점프 라벨 — 앞으로 점프하는 명령어 ➕ (신규 그림)", n: 47, total: T, weekLabel: WK });
  const rows = [
    ["4", "Rowid          0     2     0", ""],
    ["5", "Add            3     2     1", ""],
    ["6", "ReleaseReg     2     1     0", ""],
    ["7", "Ne             4    11     1", "← 여기서 점프"],
    ["8", "ReleaseReg     1     1     0", ""],
    ["9", "Column         0     1     5", ""],
    ["10", "ResultRow      5     1     0", ""],
    ["11", "Next           0     4     0", "← 목적지"],
  ];
  rows.forEach((r, i) => {
    const y = 1.7 + i * 0.47;
    const hot = i === 3 || i === 7;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.2, y, w: 5.3, h: 0.4, rectRadius: 0.04, fill: { color: hot ? C.accentSoft : C.tint2 }, line: { color: hot ? C.accent : C.line, width: hot ? 1.5 : 0.75 } });
    s.addText([
      { text: r[0].padStart(3) + "  " + r[1], options: { fontFace: MONO, fontSize: 10.5, bold: hot, color: hot ? C.accentText : C.text } },
    ], { x: 1.4, y, w: 5.0, h: 0.4, valign: "middle", margin: 0 });
    if (r[2]) s.addText(r[2], { x: 6.6, y, w: 1.9, h: 0.4, valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  });
  s.addShape(p.shapes.LINE, { x: 7.0, y: 3.9, w: 1.1, h: 0, line: { color: C.accent, width: 2.5, endArrowType: "triangle" } });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 3.9, w: 0, h: -1.93, line: { color: C.accent, width: 2.5 } });
  s.addShape(p.shapes.LINE, { x: 7.0, y: 1.97, w: 1.1, h: 0, line: { color: C.accent, width: 2.5, beginArrowType: "triangle" } });
  card(p, s, { x: 8.6, y: 2.3, w: 4.23, h: 1.7, fill: C.tint, title: "전방 점프의 문제", body: "Ne를 쓰는 시점엔 11번지가\n아직 존재하지 않는다 — 목적지를 나중에 채운다 (45장)", tY: 2.5, ts: 13.5 });
  card(p, s, { x: 8.6, y: 4.25, w: 4.23, h: 1.35, fill: C.tint2, title: "실측", body: "a+1=3의 EXPLAIN 7번 줄 — p2=11", tY: 4.43, ts: 13.5 });
  band(p, s, "비교 명령어는 반드시 점프와 세트 — 실행 흐름을 바꾸는 유일한 수단", { y: 6.15 });
  s.addNotes("신규 다이어그램 4호. EXPLAIN B의 4~11번지 실측 라인.");
}

// ---------- S42 sqlite3ExprIfFalse (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 점프", type: "T5", title: "sqlite3ExprIfFalse — WHERE의 심장", n: 48, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "sqlite3ExprIfFalse"],
    cur: 1,
    header: "src/expr.c : sqlite3ExprIfFalse(6405행) · v3.54.1",
    lines: [
      "void sqlite3ExprIfFalse(Parse *pParse, Expr *pExpr,",
      "                        int dest, int jumpIfNull){",
      "  ...",
      "  /* pExpr->op  ↔  op  (뒤집기 규칙) */",
      "  /*   TK_NE → OP_Eq   TK_EQ → OP_Ne */",
      "  /*   TK_GT → OP_Le   TK_LT → OP_Ge */",
      "  op = ((pExpr->op+(TK_ISNULL&1))^1)-(TK_ISNULL&1);",
      "  ...",
      "  case TK_EQ: {",
      "    r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft,",
      "                             &regFree1);",
      "    r2 = sqlite3ExprCodeTemp(pParse, pExpr->pRight,",
      "                             &regFree2);",
      "    codeCompare(pParse, ..., op, r1, r2, dest, ...);",
    ],
    hl: [6, 14],
    note: "\"거짓이면 dest로 점프\" — Eq가 Ne로 뒤집힌다 · 예시 명령어: Ne 4 11 1 (r1≠r4면 11로)",
  });
  s.addNotes("6435행 뒤집기 산식·6424행 TK_EQ→OP_Ne 주석·6326행 codeCompare(dest) 실측.");
}

// ---------- S43 a=2 전체 조합 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 조합", type: "T4", title: "a=2 전체 조합 — 기준 그림", n: 49, total: T, weekLabel: WK });
  const node = (x, y, w, h, t) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
    s.addText(t, { x: x + 0.05, y, w: w - 0.1, h, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: C.primDeep, margin: 0 });
  };
  node(1.0, 1.7, 2.4, 0.7, "TK_EQ  (a = 2)");
  node(1.0, 2.85, 2.4, 0.7, "TK_COLUMN a");
  node(1.0, 4.0, 2.4, 0.7, "TK_INTEGER 2");
  arrow(p, s, 2.2, 2.42, 2.2, 2.83, { width: 1.5 });
  arrow(p, s, 2.2, 3.57, 2.2, 3.98, { width: 1.5 });
  const ops = [["Integer  2  r[n]", "상수"], ["Column/Rowid  r[m]", "a의 값"], ["Ne(뒤집힘) → jump L", "비교+점프"]];
  ops.forEach((o, i) => {
    const y = 1.7 + i * 1.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.4, y, w: 3.9, h: 0.95, rectRadius: 0.06, fill: { color: i === 2 ? C.accentSoft : C.tint }, line: { color: i === 2 ? C.accent : C.line, width: 1 } });
    s.addText([
      { text: o[0], options: { fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, breakLine: true } },
      { text: o[1], options: { fontFace: F, fontSize: 10.5, color: C.muted } },
    ], { x: 5.6, y, w: 3.5, h: 0.95, valign: "middle", margin: 0 });
    if (i < 2) arrow(p, s, 5.4 + 1.95, y + 0.97, 5.4 + 1.95, y + 1.13, { width: 1.75 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.1, y: 2.85, w: 1.9, h: 0.95, rectRadius: 0.06, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("L:\n다음 행으로", { x: 10.1, y: 2.85, w: 1.9, h: 0.95, align: "center", valign: "middle", fontFace: F, fontSize: 11, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 9.33, 3.32, 10.06, 3.32, { width: 2, color: C.accent });
  s.addText("점프", { x: 9.2, y: 3.0, w: 1.0, h: 0.28, align: "center", fontFace: F, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "트리 3노드 → 명령어 3개 + 라벨 1개 — 실측에서는 a+1=3의 4~7번지가 정확히 이 모양 (56장)", { y: 6.15 });
  s.addNotes("기준 그림(일반형). a=2만 있으면 rowid 탐색으로 승격되어 SeekRowid 2줄이 됨 — 31장 원리.");
}

// ---------- S44 sqlite3VdbeAddOp3 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · vdbeaux.c", type: "T3", title: "sqlite3VdbeAddOp3 — 명령어 배열에 쓰기", n: 50, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.9, size: 13,
    header: "src/vdbeaux.c : sqlite3VdbeAddOp3(274행) · v3.54.1",
    lines: [
      "int sqlite3VdbeAddOp3(Vdbe *p, int op,",
      "                      int p1, int p2, int p3){",
      "  int i;",
      "  VdbeOp *pOp;",
      "  i = p->nOp;",
      "  ...",
      "  p->nOp++;",
      "  pOp = &p->aOp[i];",
      "  pOp->opcode = (u8)op;",
      "  pOp->p1 = p1;  pOp->p2 = p2;  pOp->p3 = p3;",
      "  pOp->p4.p = 0;  pOp->p4type = P4_NOTUSED;",
      "  return i;   /* 명령어 주소(=EXPLAIN의 addr) */",
      "}",
    ],
    hl: [8, 9],
    note: "EXPLAIN의 한 줄이 여기서 태어난다 — 반환값 i가 곧 점프의 목적지 주소",
  });
  card(p, s, { x: MAR, y: 5.15, w: 6.0, h: 1.5, fill: C.tint2, title: "AddOp0·AddOp1·AddOp2", body: "전부 AddOp3의 짧은 위임 — 하나만 기억하면 된다", tY: 5.3, ts: 13.5 });
  card(p, s, { x: 6.8, y: 5.15, w: 6.03, h: 1.5, fill: C.tint, title: "p->aOp[i]", body: "코드 생성 내내 배열 끝에만 붙인다 — 32장 \"뿌린다\"", tY: 5.3, ts: 13.5 });
  s.addNotes("274~294행 실측. nOp 증가 → aOp[i] 채우기 → 주소 반환.");
}

// ---------- S45 MakeLabel / ResolveLabel (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · vdbeaux.c", type: "T3", title: "MakeLabel / ResolveLabel — 만들고, 나중에 채운다 ➕", n: 51, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.65, size: 12.5,
    header: "src/vdbeaux.c : sqlite3VdbeMakeLabel(618행) / sqlite3VdbeResolveLabel(645행) · v3.54.1",
    lines: [
      "int sqlite3VdbeMakeLabel(Parse *pParse){",
      "  return --pParse->nLabel;   /* 음수 = 아직 미확정 */",
      "}",
      "",
      "void sqlite3VdbeResolveLabel(Vdbe *v, int x){",
      "  Parse *p = v->pParse;",
      "  int j = ADDR(x);",
      "  ...",
      "  assert( p->aLabel[j]==(-1) );  /* 1회만 */",
      "  p->aLabel[j] = v->nOp;  /* 다음 명령어 주소로 */",
      "}",
    ],
    hl: [1, 9],
    note: "전방 점프 해결: 라벨 번호(음수) → 나중에 주소로 치환 — 41장 그림의 순서",
  });
  const steps = [["Ne 4 → L(미확정)", C.tint], ["…명령어 계속 추가…", C.tint2], ["MakeLabel L 반환", C.tint2], ["ResolveLabel: L → 11", C.accentSoft]];
  steps.forEach((st, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.65, w: 2.95, h: 0.85, rectRadius: 0.07, fill: { color: st[1] }, line: { color: C.line, width: 1 } });
    s.addText(st[0], { x: x + 0.1, y: 4.65, w: 2.75, h: 0.85, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    if (i < 3) arrow(p, s, x + 2.97, 5.07, x + 3.1, 5.07, { width: 2 });
  });
  band(p, s, "EXPLAIN에는 이미 주소(11)로 보인다 — 덤프 전에 전부 치환됐기 때문", { y: 6.15 });
  s.addNotes("618·645행 실측. 라벨은 Parse 소유 — VM이 아니라 해석기의 상태.");
}

// ---------- S46 sqlite3GetTempReg (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 레지스터", type: "T3", title: "sqlite3GetTempReg — 임시 레지스터 수명: 쓰고 반납", n: 52, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.75, size: 12.5,
    header: "src/expr.c : sqlite3GetTempReg(7719행) · v3.54.1",
    lines: [
      "int sqlite3GetTempReg(Parse *pParse){",
      "  if( pParse->nTempReg==0 ){",
      "    return ++pParse->nMem;   /* 새로 발급 */",
      "  }",
      "  return pParse->aTempReg[--pParse->nTempReg];",
      "}                                    /* 재사용 */",
      "",
      "void sqlite3ReleaseTempReg(Parse *pParse, int iReg){",
      "  ...",
      "  pParse->aTempReg[pParse->nTempReg++] = iReg;",
      "}",
    ],
    hl: [2, 9],
    note: "예시 쿼리에서 만드는 명령어: ReleaseReg 2 1 — r[2](t.rowid)는 Add 직후 반납된다",
  });
  card(p, s, { x: MAR, y: 5.05, w: 6.0, h: 1.15, fill: C.tint2, title: "왜 반납하나", body: "레지스터는 유한한 자원 — 깎을수록 nMem이 작아진다", tY: 5.23, ts: 13.5 });
  card(p, s, { x: 6.8, y: 5.05, w: 6.03, h: 1.15, fill: C.tint, title: "aTempReg 스택", body: "Last-in-first-out — 쓰던 번호를 다음 임시값이 재사용", tY: 5.23, ts: 13.5 });
  s.addNotes("7719행. 계획에는 vdbeaux.c로 예상했으나 실제 정의는 expr.c — 보고 항목.");
}

// ---------- S47 nMem 확정
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 레지스터", type: "T2", title: "nMem 확정 — prepared statement의 레지스터 총수", n: 53, total: T, weekLabel: WK });
  s.addText("5", { x: MAR, y: 1.8, w: 2.2, h: 1.5, fontFace: F, fontSize: 88, bold: true, color: C.prim, margin: 0 });
  s.addText("개 — a+1=3이 필요로 한 레지스터 총수 (실측 EXPLAIN의 최대 r 번호)", { x: MAR + 1.85, y: 2.55, w: 5.6, h: 0.75, fontFace: F, fontSize: 14, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "컴파일 내내 하나씩 늘고", desc: "GetTempReg의 ++pParse->nMem — 필요한 만큼만" },
    { lead: "끝나면 Vdbe.nMem으로", desc: "이 값이 7주 aMem[1..nMem]의 크기 — 문장마다 다르다" },
    { lead: "a=2는 2개면 충분", desc: "r[1]=2, r[2]=b — 쿼리 모양이 레지스터 수를 결정 (실측)" },
  ], { x: 7.0, y: 1.85, w: 5.83, rowH: 1.25 });
  band(p, s, "\"번호만 있는 변수\"의 총수까지 컴파일 시간에 확정된다 — 실행기는 할당만 한다", { y: 5.9 });
  s.addNotes("실측: A는 r2까지, B는 r5까지. 2주 Vdbe.nMem 필드와 연결.");
}

// ---------- S48 sqlite3FinishCoding (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 마무리", type: "T3", title: "sqlite3FinishCoding — 끝에서 앞머리를 완성한다", n: 54, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.0, size: 12,
    header: "src/build.c : sqlite3FinishCoding(142행) · v3.54.1",
    lines: [
      "void sqlite3FinishCoding(Parse *pParse){",
      "  ...",
      "  sqlite3VdbeAddOp0(v, OP_Halt);  /* 끝에 Halt */",
      "",
      "  assert( sqlite3VdbeGetOp(v,0)->opcode==OP_Init );",
      "  sqlite3VdbeJumpHere(v, 0);  /* Init이 여기로 점프 */",
      "",
      "  sqlite3VdbeAddOp4Int(v, OP_Transaction, iDb,",
      "     DbMaskTest(pParse->writeMask,iDb),",
      "     pSchema->schema_cookie,      /* p3 = cookie */",
      "     pSchema->iGeneration);",
      "  ... /* 상수 표현식도 여기서 (pConstExpr) */",
      "}",
    ],
    hl: [2, 5, 7],
    note: "맨 뒤에 Transaction·상수 블록을 붙이고 Init(0번지)을 그쪽으로 돌린다 — 3주 \"왜 8번지?\"의 답",
  });
  card(p, s, { x: MAR, y: 5.2, w: 12.33, h: 1.05, fill: C.accentSoft, title: "실측 대조 (a+1=3): Halt(12) 뒤에 Transaction(13)·TableLock(14)·Integer(15·16)·Goto(17) — 전부 이 함수가 붙인 줄", tY: 5.42, ts: 13 });
  s.addNotes("정의는 build.c(계획의 vdbeaux.c 가정에서 교정). 194행 Halt·203행 JumpHere·211행 Transaction 실측.");
}

// ---------- S49 6주가 만든 EXPLAIN (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 완성", type: "T4", title: "6주가 만든 EXPLAIN — 이제 모든 줄의 출처를 안다", n: 55, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.6, h: 4.35, size: 10,
    header: "실측 EXPLAIN — SELECT b FROM t WHERE a=2 · v3.54.1 (EXPLAIN COMMENTS 빌드)",
    lines: [
      "0     Init           0     8     0        Start at 8",
      "1     OpenRead       0     2     0     2  root=2 iDb=0; t",
      "2     Explain        2     0     33    SEARCH t USING INTEGER…",
      "3     Integer        2     1     0        r[1]=2",
      "4     SeekRowid      0     7     1        intkey=r[1]",
      "5     Column         0     1     2        r[2]= cursor 0 column 1",
      "6     ResultRow      2     1     0        output=r[2]",
      "7     Halt           0     0     0",
      "8     Transaction    0     0     1     0  usesStmtJournal=0",
      "9     TableLock      0     2     0     t  iDb=0 root=2 write=0",
      "10    Goto           0     1     0",
    ],
    hl: [3, 4, 5],
  });
  const srcs = [
    ["Init · Transaction · Goto · Halt", "build.c FinishCoding"],
    ["OpenRead · TableLock", "select.c / build.c (열기·잠금)"],
    ["Integer (r[1]=2)", "expr.c TK_INTEGER (37장)"],
    ["SeekRowid", "where.c rowid 규칙 (31장 · 9주)"],
    ["Column (r[2]=b)", "expr.c TK_COLUMN (38장)"],
    ["ResultRow", "select.c 결과 출력"],
    ["Explain", "where.c 계획 문자열"],
  ];
  srcs.forEach((sr, i) => {
    const y = 1.72 + i * 0.61;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.5, y, w: 4.33, h: 0.52, rectRadius: 0.05, fill: { color: i === 2 || i === 4 ? C.accentSoft : C.tint2 }, line: { color: C.line, width: 0.75 } });
    s.addText([
      { text: sr[0], options: { fontFace: MONO, fontSize: 9.5, bold: true, color: C.primDeep, breakLine: true } },
      { text: sr[1], options: { fontFace: F, fontSize: 8.5, color: C.muted } },
    ], { x: 8.66, y, w: 4.05, h: 0.52, valign: "middle", margin: 0 });
  });
  band(p, s, "3주의 신비로운 표가 이제 전부 \"내가 만든 줄\" — 7주는 이 줄을 한 줄씩 실행한다", { y: 6.15 });
  s.addNotes("기준 그림 확장판(하이라이트 = 오늘 직접 다룬 생성기). 표 전체는 실측 출력.");
}

// ---------- S50 prepared statement 캐시
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 결론", type: "T2", title: "prepared statement 캐시 — 같은 SQL은 다시 컴파일하지 않는다", n: 56, total: T, weekLabel: WK });
  const steps = [["1회", "prepare — 트리→명령어\n(오늘의 전 과정)", true], ["N회", "bind — 값만 교체\n(3주 bind 개념)", false], ["N회", "step — 실행·재실행\n(7주 재진입)", false]];
  const bw = 3.7, y0 = 1.95, bh = 2.0;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + 0.62);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: st[2] ? C.prim : C.tint }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.25, y: y0 + 0.22, w: bw - 0.5, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: st[2] ? "FFC46B" : C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.25, y: y0 + 0.85, w: bw - 0.5, h: 1.0, fontFace: F, fontSize: 13, color: st[2] ? "DDEBEA" : C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 2) arrow(p, s, x + bw + 0.08, y0 + bh / 2, x + bw + 0.54, y0 + bh / 2, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "aOp[]는 그대로", desc: "컴파일 결과는 문장이 살아있는 동안 유지 — 재실행은 레지스터만 리셋(7주 43장)" },
  ], { y: 4.35, rowH: 0.85 });
  band(p, s, "비싼 준비를 1번, 싼 실행을 N번 — 2주 API 라이프사이클의 코드 생성 근거", { y: 5.75 });
  s.addNotes("개념만(계획 지시). 세부 캐시 정책은 7주·15주.");
}

// ---------- S51 변형: 상수 접기
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 변형", type: "T2", title: "변형 ① 상수 접기 — 컴파일 타임 계산", n: 57, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.0, size: 13,
    header: "src/expr.c : sqlite3ExprIsConstant(2683행) · v3.54.1",
    lines: [
      "int sqlite3ExprIsConstant(Parse *pParse, Expr *p){",
      "  return exprIsConst(pParse, p, 1);",
      "}",
    ],
    hl: [1],
  });
  codePanel(p, s, {
    y: 3.0, h: 1.75, size: 11,
    header: "실측 EXPLAIN(a+1=3) 맨 뒤 — 루프 밖으로 뽑힌 상수 · v3.54.1",
    lines: [
      "13    Transaction    0     0     1     0   usesStmtJournal=0",
      "15    Integer        1     3     0         r[3]=1",
      "16    Integer        3     4     0         r[4]=3",
      "17    Goto           0     1     0         (루프로 복귀)",
    ],
    hl: [1, 2],
    note: "1과 3은 행마다 안 바뀐다 — 루프 시작 전 딱 한 번 계산되도록 FinishCoding이 옮겼다 (48장)",
    noteY: 4.95,
  });
  card(p, s, { x: MAR, y: 5.45, w: 12.33, h: 0.95, fill: C.tint2, title: "같은 원리의 확장: 상수 하위식 전체(예: a+1=3의 1과 3)를 pConstExpr 목록에 담아 문장 머리에서 계산", tY: 5.62, ts: 12.5 });
  s.addNotes("실측: 15·16번지 Integer. pConstExpr 코딩 루프는 FinishCoding(build.c 244행~).");
}

// ---------- S52 변형: 커버링 인덱스 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 변형", type: "T2", title: "변형 ② 커버링 인덱스 예고 — Column은 커서에 따라 달라진다", n: 58, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.15, size: 12.5,
    header: "src/resolve.c : lookupName(827~833행) · v3.54.1",
    lines: [
      "if( pMatch ){",
      "  if( pExpr->iColumn>=0 ){",
      "    pMatch->colUsed |= sqlite3ExprColUsed(pExpr);",
      "  }else{",
      "    pMatch->fg.rowidUsed = 1;",
      "  }",
      "}",
    ],
    hl: [2],
    note: "이름 해석이 사용 컬럼 비트맵을 남긴다 — 예시 쿼리: b(그리고 a=rowid) 사용 표시",
  });
  card(p, s, { x: MAR, y: 4.5, w: 6.0, h: 1.35, fill: C.tint, title: "이 비트맵의 용도", body: "인덱스가 모든 필요 컬럼을 덮으면 테이블 커서 자체를 안 연다", tY: 4.7, ts: 13.5 });
  card(p, s, { x: 6.8, y: 4.5, w: 6.03, h: 1.35, fill: C.tint2, title: "9주에서 회수", body: "OpenRead의 대상이 테이블이냐 인덱스냐 — 여기서 이미 결정될 수 있다", tY: 4.7, ts: 13.5 });
  band(p, s, "해석이 남기는 부수 정보 — OP_Column의 p1이 커서 0이 아닐 수 있는 이유", { y: 6.05 });
  s.addNotes("827~833행 실측. covering index 판단 재료 — 9주 복선.");
}

// ---------- S53 코드생성 요약 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 생성 · 정리", type: "T4", title: "코드 생성 요약 — 트리 → 레지스터 → ops (기준 그림)", n: 59, total: T, weekLabel: WK });
  const cols = [
    ["① 트리", "Expr(해석 완료)\niTable · iColumn 좌표", "resolve.c", C.tint],
    ["② 레지스터", "r1..r5 — GetTempReg\n값의 임시 집", "expr.c", C.tint],
    ["③ ops", "AddOp3가 aOp[]에\n한 줄씩 추가", "vdbeaux.c", C.prim],
  ];
  cols.forEach((c, i) => {
    const x = 0.9 + i * 4.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 3.55, h: 2.3, rectRadius: 0.09, fill: { color: c[3] }, shadow: shadow() });
    s.addText(c[0], { x: x + 0.25, y: 2.32, w: 3.05, h: 0.5, fontFace: F, fontSize: 19, bold: true, color: c[3] === C.prim ? C.white : C.primDeep, margin: 0 });
    s.addText(c[1], { x: x + 0.25, y: 2.95, w: 3.05, h: 0.85, fontFace: F, fontSize: 12.5, color: c[3] === C.prim ? "DDEBEA" : C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    s.addText(c[2], { x: x + 0.25, y: 3.85, w: 3.05, h: 0.4, fontFace: MONO, fontSize: 11, bold: true, color: c[3] === C.prim ? "AFC9DB" : C.primDeep, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.58, 3.25, x + 4.12, 3.25, { width: 3 });
  });
  rows3(p, s, [
    { lead: "세 요소가 만나는 한 줄", desc: "Column 0 1 5 = 커서(트리 좌표) → 레지스터(r5) → 배열의 한 칸(aOp[9])" },
  ], { y: 4.75, rowH: 0.85 });
  band(p, s, "문장이 아니라 그림으로 기억하라 — 7주는 이 배열을 위에서부터 한 칸씩 실행한다", { y: 6.0 });
  s.addNotes("기준 그림(계획). Column 0 1 5는 실측 줄.");
}

// ---------- S54 6주 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T2", title: "6주 요약 — 입력(트리) → 출력(명령어 배열)", n: 60, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["단계", "핵심 파일", "하는 일"],
    colW: [3.4, 3.53, 5.4],
    rows: [
      ["스키마 복원", "build.c · prepare.c", "CREATE 재파싱으로 Table 객체 복원"],
      ["이름 해석", "resolve.c", "TK_ID → TK_COLUMN (iTable·iColumn 좌표)"],
      ["SELECT 준비", "select.c", "* 펼치기 · 커서 배정 · 해석 호출"],
      ["표현식 코드 생성", "expr.c", "Expr 노드 → 레지스터 + OP_ 명령어"],
      ["명령어 배열", "vdbeaux.c", "aOp[] 추가 · 라벨 · 최종 조립"],
    ],
    rowH: 0.58, fs: 12.5,
  });
  band(p, s, "입력: 5주의 Select 트리 → 출력: EXPLAIN으로 보이는 명령어 배열 — 다음 주의 입력", { y: 6.0 });
  s.addNotes("파일 4개 + 스키마(보너스). 줄 수 실측: select 9,127 / expr 7,848 / build 5,892 / resolve 2,367 / vdbeaux 5,771.");
}

// ---------- D6 섹션: 실증 — EXPLAIN 나란히 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "실증 — EXPLAIN 나란히", bridge: "코드 생성 전 과정을 그렸다", q: "식 하나 바꾸면 명령어가 얼마나 늘어나나?", n: 61, total: T, weekLabel: WK });
}

// ---------- S55 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 — 표현식 하나가 명령어로 늘어나는 것을 눈으로", n: 62, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: WHERE a=2 → WHERE a+1=3 한 단어 변경이 EXPLAIN을 얼마나 바꾸는가", ts: 16, tY: 1.95 });
  card(p, s, { x: MAR, y: 2.95, w: 6.0, h: 1.75, fill: C.tint2, title: "흐름", body: "① EXPLAIN a=2 — 11줄\n② a+1=3 — 18줄, 나란히\n③ 레지스터 번호 따라가기", tY: 3.15, ts: 15 });
  card(p, s, { x: 6.8, y: 2.95, w: 6.03, h: 1.75, fill: C.tint2, title: "준비", body: "upstream/build/sqlite3 (EXPLAIN COMMENTS 빌드)\n스크립트: week06.sh — 두 출력 + diff", tY: 3.15, ts: 15 });
  band(p, s, "관찰은 EXPLAIN뿐 — gdb는 없다 (이 주의 추적 도구는 컴파일러 자신)", { y: 5.05 });
  s.addNotes("가장 추상적인 주라 시연도 출력물 중심. 56~58장 순서.");
}

// ---------- S56 시연 ① (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ① — EXPLAIN SELECT b FROM t WHERE a=2", n: 63, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.62, h: 0.85, size: 12,
    lines: [
      "$ sqlite3 wk6.db \"EXPLAIN SELECT b FROM t WHERE a=2;\"",
    ],
  });
  codePanel(p, s, {
    y: 2.75, h: 3.15, size: 10.5,
    header: "실측 출력 · v3.54.1 — a=2 부분 = 주황 2줄",
    lines: [
      "addr  opcode         p1    p2    p3",
      "0     Init           0     8     0     Start at 8",
      "1     OpenRead       0     2     0     root=2 iDb=0; t",
      "2     Explain        2     0     33    SEARCH t … (rowid=?)",
      "3     Integer        2     1     0     r[1]=2",
      "4     SeekRowid      0     7     1     intkey=r[1]",
      "5     Column         0     1     2     r[2]= cursor 0 column 1",
      "6     ResultRow      2     1     0     output=r[2]",
      "7     Halt           0     0     0",
      "8     Transaction    0     0     1     usesStmtJournal=0",
      "9     TableLock      0     2     0     iDb=0 root=2 write=0",
      "10    Goto           0     1     0",
    ],
    hl: [4, 5],
    note: "a=2가 Integer 1줄 + SeekRowid 1줄뿐 — 17장 rowid 규칙 + 31장 where.c의 승격 결과",
    noteY: 6.02,
  });
  s.addNotes("실측 출력 그대로(컬럼 폭만 정리). 하이라이트 두 줄이 오늘 배운 3·4번지.");
}

// ---------- S57 시연 ② 나란히 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ② — a+1=3으로 변경: 명령어가 늘어난 EXPLAIN 나란히", n: 64, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.9, w: 6.0, h: 3.6, size: 9,
    header: "a=2 (11줄) — 본문 1~10번지",
    lines: [
      "1   OpenRead     0   2   0",
      "2   Explain      2   0   33",
      "3   Integer      2   1   0",
      "4   SeekRowid    0   7   1",
      "5   Column       0   1   2",
      "6   ResultRow    2   1   0",
      "7   Halt         0   0   0",
      "8   Transaction  0   0   1",
      "9   TableLock    0   2   0",
      "10  Goto         0   1   0",
    ],
    hl: [3],
  });
  codePanel(p, s, {
    x: 6.8, y: 1.9, w: 6.03, h: 3.6, size: 9,
    header: "a+1=3 (18줄) — 본문 1~12번지",
    lines: [
      "1   OpenRead     0   2   0",
      "2   Explain      2   0   216",
      "3   Rewind       0   12   0",
      "4   Rowid        0   2   0",
      "5   Add          3   2   1",
      "6   ReleaseReg   2   1   0",
      "7   Ne           4   11  1",
      "8   ReleaseReg   1   1   0",
      "9   Column       0   1   5",
      "10  ResultRow    5   1   0",
      "11  Next         0   4   0",
      "12  Halt         0   0   0",
    ],
    hl: [4, 5, 6],
  });
  card(p, s, { x: MAR, y: 5.75, w: 12.33, h: 0.95, fill: C.accentSoft, title: "차이: SeekRowid(한 번 찾아가기) → Rewind·Next(전체 스캔 루프) + Rowid·Add·Ne(식 계산)", tY: 5.92, ts: 13.5 });
  s.addNotes("diff 관점: 3~11번지가 통째로 바뀐다. +7줄. 두 출력 모두 실측.");
}

// ---------- S58 시연 ③ 레지스터 따라가기 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ③ — 레지스터 번호 따라가기 (p2·p3 컬럼 해석)", n: 65, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["레지스터", "역할", "채우는 명령어 (실측)", "수명"],
    colW: [1.9, 3.0, 4.83, 2.6],
    rows: [
      ["r1", "a+1의 결과", "5  Add       3  2  1", "행마다 (ReleaseReg)"],
      ["r2", "t.rowid (임시)", "4  Rowid     0  2  0", "Add 직후 반납"],
      ["r3", "상수 1", "15 Integer   1  3  0", "문장 시작에 1회"],
      ["r4", "상수 3", "16 Integer   3  4  0", "문장 시작에 1회"],
      ["r5", "결과 b", "9  Column    0  1  5", "step까지 유지"],
    ],
    rowH: 0.56, fs: 12,
  });
  band(p, s, "읽는 법: p3(또는 p2)가 레지스터 번호 — EXPLAIN만 보고 값의 흐름을 그릴 수 있다", { y: 6.0 });
  s.addNotes("EXPLAIN B 실측 라인 전부. 33장 그림의 근거 표.");
}

// ---------- S59 회수 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "돌아와서 — 점프의 목적지는 누가 채웠나", n: 66, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.2, fill: C.tint, title: "질문: \"7  Ne 4 11 1\" — 이 11은 언제, 누가 정했나? (41장 그림 회상)", ts: 16, tY: 1.98 });
  rows3(p, s, [
    { lead: "코드 생성 시점", desc: "Ne를 쓸 때 목적지는 라벨(음수)뿐 — 11번지는 아직 없다" },
    { lead: "ResolveLabel", desc: "Next 직전에 와서야 aLabel[j] = nOp — 그 값이 11" },
    { lead: "EXPLAIN에는 이미 주소", desc: "덤프 전에 전부 치환 — 우리가 보는 것은 '완성 후'" },
  ], { y: 3.15, rowH: 0.98 });
  band(p, s, "전방 점프 = 빈칸 채우기 문제 — 이 패턴이 모든 루프·분기의 뼈대", { y: 6.1 });
  s.addNotes("회수 질문은 계획의 'OP_Eq 다음 줄'을 실측(OP_Ne)에 맞게 조정한 것.");
}

// ---------- S60 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 67, total: T, weekLabel: WK });
  const stmts = [
    ["스키마 = 재파싱", "디스크엔 CREATE문 텍스트만 — 열 때 파서가 다시 돌아 객체를 만든다"],
    ["lookupName에서 의미가 생긴다", "TK_ID가 iTable·iColumn 좌표로 — 문자가 번호가 되는 순간"],
    ["명령어는 뿌려지는 것", "Expr 코드 생성 = 트리 순회 + AddOp3 — EXPLAIN의 모든 줄의 출처"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 계획 지시 그대로.");
}

// ---------- S61 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 이 명령어를 누가 실행하나: VDBE", n: 68, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "aOp[]의 첫 손님", desc: "sqlite3VdbeExec — 페치 → switch → pc 증가, 명령어 하나 = case 하나" },
    { lead: "오늘 산출물이 교재", desc: "EXPLAIN 확정판 표를 옆에 두고 한 줄씩 실행 — \"표 = 목차\"" },
    { lead: "커서의 실체", desc: "18장 좌표(iTable)가 apCsr[]와 만난다 — B-Tree로 내려가는 문" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.25, w: 12.33, h: 1.0, fill: C.accentSoft, title: "미리 해볼 것: 이번 주 EXPLAIN(56장)을 다시 뽑아 각 줄에 실행 결과 상상해 보기", tY: 5.5, ts: 15 });
  s.addNotes("7주 예고 — 큰 switch의 바다.");
}

// ---------- S62 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 69, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "resolve.c : lookupName", desc: "오늘 발취(278~867행)를 소스에서 다시 — case 하나씩" },
    { lead: "expr.c : sqlite3ExprCodeTarget", desc: "switch의 case 수를 세어 보기 — 오늘 본 4개의 이웃들" },
    { lead: "vdbeaux.c : sqlite3VdbeAddOp3", desc: "44장 발췽 주변의 AddOp4·ChangeP5까지 — 뿌리기 도구 모음" },
  ], { rowH: 1.15 });
  band(p, s, "셋 모두 \"함수명으로 찾아가기\" 훈련 — 라인 번호는 버려도 함수명은 남는다", { y: 5.6 });
  s.addNotes("정독 3택. 2주 발췽 헤더(파일:함수) 규칙의 실습.");
}

// ---------- S63 구체성 장치 안내 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "구체성 장치 — 매 발취 아래 \"만드는 명령어\" 한 줄", n: 70, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 12.33, h: 1.3, fill: C.tint, title: "오늘의 원칙: 어떤 추상 이야기든 마지막 줄은 예시 쿼리의 EXPLAIN 한 줄로 끝낸다", ts: 16, tY: 2.0 });
  rows3(p, s, [
    { lead: "해석 단계는 \"없음\"", desc: "트리를 고칠 뿐 — 없음도 정확한 정보다" },
    { lead: "생성 단계는 실측 줄", desc: "codeInteger → Integer 1 3 · ExprIfFalse → Ne 4 11 1" },
    { lead: "7주에도 적용", desc: "실행 한 줄마다 \"이 case가 6주 어느 발취에서 왔나\" — 같은 장치의 연속", ts: 13 },
  ], { y: 3.25, rowH: 0.95 });
  band(p, s, "추상 주를 이긴 방법 — 모든 페이지가 같은 쿼리를 가리킨다", { y: 6.45 });
  s.addNotes("강의 설계 메타 슬라이드(계획 63장).");
}

// ---------- S64 정독 과제 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — EXPLAIN 출력에 주석 달아오기", n: 71, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.3, size: 12,
    header: "과제 양식 — 각 줄 오른쪽에 생성 함수 이름 달기",
    lines: [
      "3   Integer   2  1  0   ; ← ______________",
      "4   SeekRowid 0  7  1   ; ← ______________",
      "5   Column    0  1  2   ; ← ______________",
      "6   ResultRow 2  1  0   ; ← ______________",
      "8   Transaction 0 0 1   ; ← ______________",
    ],
    hl: [0],
    note: "빈칸 5개 — 49장 우측 목록을 덮고 해보기 (정답은 다음 주 첫 장에)",
  });
  card(p, s, { x: MAR, y: 4.4, w: 12.33, h: 1.1, fill: C.tint2, title: "조건: EXPLAIN COMMENTS 빌드의 셸에서 직접 뽑은 출력에 달 것 — 15주 \"코드 읽기 악보\"의 첫 연습", tY: 4.65, ts: 14 });
  s.addNotes("과제 출력은 56장과 동일 명령으로 얻는다.");
}

// ---------- S65 질의 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 — 가장 어려웠던 지점", n: 72, total: T, weekLabel: WK });
  s.addText("오늘 어디가\n가장 막혔나?", { x: MAR, y: 1.9, w: 6.5, h: 1.9, fontFace: F, fontSize: 36, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  const chips = [["스키마 재파싱", "왜 파서를 또?"], ["TK→OP 대응", "같은 번호라는 뜻"], ["라벨·전방 점프", "빈칸 채우기"], ["레지스터 수명", "r2 반납 시점"]];
  chips.forEach((c, i) => {
    const x = 7.0 + (i % 2) * 2.95, y = 1.9 + Math.floor(i / 2) * 1.45;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.8, h: 1.25, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText([
      { text: c[0], options: { fontFace: F, fontSize: 13.5, bold: true, color: C.primDeep, breakLine: true } },
      { text: c[1], options: { fontFace: F, fontSize: 11, color: C.muted } },
    ], { x: x + 0.2, y, w: 2.4, h: 1.25, valign: "middle", margin: 0 });
  });
  rows3(p, s, [
    { lead: "결과 용도", desc: "7주 도입부 배분 조정 — 어려웠던 곳을 먼저 복습하고 VDBE로 내려간다" },
  ], { y: 4.7, rowH: 0.85 });
  band(p, s, "7주 도입부 재료 — 칩 하나라도 표시하기", { y: 5.95 });
  s.addNotes("파이 차트 대신 칩 투표로 대체.");
}

// ---------- S66 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "트리가 명령어가 되었다 — 이제 실행한다", n: 73, total: T, weekLabel: WK });
  s.addText("다음 주: VDBE — switch의 바다", { x: MAR, y: 1.9, w: 10.5, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 명령어 하나 = case 하나 (sqlite3VdbeExec)\n· 레지스터 r[1..nMem]의 실체 — aMem[]\n· EXPLAIN 확정판이 그대로 교재", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: VDBE 바이트코드 가상머신", { x: MAR, y: 4.3, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("6 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("7주 표지 예고 — switch의 바다. 오늘 산출물(EXPLAIN 확정판) 전달.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week06_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 66 slides"));
