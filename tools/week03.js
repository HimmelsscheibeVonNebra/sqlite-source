// week03_sqlite_3.54.1.pptx — 3주: 쿼리 하나의 일生 (68장)
// 발죽·줄번호·EXPLAIN 표는 전부 version-3.54.1 실측 (upstream/ 트리)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "3주 — 쿼리 하나의 일生";
const T = 75, WK = "3주/15";

// EXPLAIN 실출력 (upstream/build/sqlite3 디버그 셸 · :memory: · EXPLAIN COMMENTS 켜짐)
const XP = [
  "addr  opcode        p1  p2  p3  p4                   p5  comment",
  "----  ------------  --  --  --  -------------------  --  ---------------",
  "0     Init          0   8   0                              0  Start at 8",
  "1     OpenRead      0   2   0   2                          0  root=2 iDb=0; t",
  "2     Explain       2   0   33  SEARCH t USING ...         0",
  "3     Integer       2   1   0                              0  r[1]=2",
  "4     SeekRowid     0   7   1                              0  intkey=r[1]",
  "5     Column        0   1   2                              0  r[2]= cursor 0 column 1",
  "6     ResultRow     2   1   0                              0  output=r[2]",
  "7     Halt          0   0   0                              0",
  "8     Transaction   0   0   1   0                          1  usesStmtJournal=0",
  "9     Goto          0   1   0                              0",
];
// EXPLAIN 정독 공통 레이아웃: 실출력 표(현재 줄 강조) + 해설 카드 2장
function explainSlide(n, addr, title, block, leftT, leftB, rightT, rightB, notes) {
  const s = p.addSlide();
  frame(p, s, { block, type: "T3+T2", title, n, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.30, size: 12,
    header: "upstream/build/sqlite3 : EXPLAIN SELECT b FROM t WHERE a=2; · 실출력",
    lines: XP, hl: [addr + 2],
  });
  card(p, s, { x: MAR, y: 5.08, w: 6.0, h: 1.72, fill: C.tint, title: leftT, body: leftB, tY: 5.28, ts: 14.5, bs: 12 });
  card(p, s, { x: 6.8, y: 5.08, w: 6.03, h: 1.72, fill: C.tint2, title: rightT, body: rightB, tY: 5.28, ts: 14.5, bs: 12 });
  s.addNotes(notes);
}

// 세로 호출 그래프 박스 (개관 슬라이드용)
function vbox(p, s, x, y, w, h, name, sub, fill, dark) {
  const light = fill === C.tint || fill === C.tint2 || fill === C.bg || fill === "FFFFFF";
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: fill }, shadow: shadow() });
  s.addText([
    { text: name, options: { fontFace: MONO, fontSize: 13.5, bold: true, color: dark ? "241D04" : light ? C.primDeep : C.white, breakLine: true } },
    { text: sub, options: { fontFace: MONO, fontSize: 10, color: dark ? "3E3208" : light ? C.muted : "D8E7F4" } },
  ], { x: x + 0.2, y, w: w - 0.4, h, valign: "middle", margin: 0 });
}

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("3주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("쿼리 하나의 일生 —\nSELECT에서 파일 I/O까지", { x: MAR, y: 2.35, w: 11.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("텍스트 → 토큰 → 트리 → 바이트코드 → 커서 이동 → 페이지 읽기 → 파일 I/O", { x: MAR, y: 4.45, w: 11.6, h: 0.45, fontFace: F, fontSize: 16, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 8계층 지도 완성 — 기준 그림 · 구조체 · API 8개", { x: MAR, y: 5.02, w: 9, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addText("SELECT b FROM t WHERE a = 2;", { x: MAR, y: 5.5, w: 8, h: 0.4, fontFace: MONO, fontSize: 15, bold: true, color: C.codeHl, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("이 주의 추적 경로가 남은 12주의 목차다. 예시 쿼리는 15주 고정.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 길을 하나 걷는다", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 3, {
    note: "경로가 8계층을 관통 — 깊이 파지 않고 흐름만 · 산출물: EXPLAIN 명령어 표(7주의 교재) + 함수 이름 5개",
    agenda: ["추적", "전체 경로", "쉘", "prepare", "step", "EXPLAIN", "시연·정리"],
    inherit: "지난주가 넘겨준 것: 8계층 기준 그림·구조체 이름 · 이번 주가 넘길 것: EXPLAIN 표, 아래쪽 함수 이름 5개",
  });
  s.addNotes("3주 칩 주황색. Interface(●) 담당 + 전 계층 경과(◐). 오늘의 방식=추적.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "SELECT 한 줄이 파일 바이트가 되기까지 — 오늘 하루로 남은 12주치 지도를 얻는다", beats: [["한 줄의 일生","shell → prepare → step → column → finalize"],["prepare 뚫기","4단 사다리와 Parse 객체"],["step과 EXPLAIN","거대한 switch와 10줄의 교재"],["gdb로 증명","브레이크포인트 5개 — 스택=계층"],["다음 주","위에서 아래로 한 칸 — 토크나이저"]], n: 3, total: T, weekLabel: WK });
}

// ---------- S3 추적(trace)이란 — T5 템플릿 첫 공개
{
  const s = p.addSlide();
  frame(p, s, { block: "방법 · 추적", type: "T2", title: "추적(trace)이란 — T5 템플릿 첫 공개", n: 4, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_step", "sqlite3Step", "sqlite3VdbeExec"],
    cur: 1,
    header: "src/vdbeapi.c : sqlite3Step · v3.54.1",
    lines: [
      "static int sqlite3Step(Vdbe *p){",
      "  sqlite3 *db;",
      "  int rc;",
      "",
      "  assert(p);",
      "  db = p->db;",
      "  if( p->eVdbeState!=VDBE_RUN_STATE ){",
      "    restart_step:",
      "    if( p->eVdbeState==VDBE_READY_STATE ){",
      "      ...",
    ],
    hl: [5],
    note: "예시 — 실제 25장에서 다시 만나는 지점",
  });
  const specs = [["좌: 호출 스택", "현재 함수 = 파랑 강조"], ["우: 코드 발죽", "≤15줄 · 하이라이트 ≤3줄"], ["하단: 메모", "한 줄 통찰 + 파일:함수 헤더"]];
  specs.forEach((sp, i) => {
    const x = MAR + i * 4.16;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 6.28, w: 3.98, h: 0.56, rectRadius: 0.06, fill: { color: C.tint } });
    s.addText([
      { text: sp[0] + "  ", options: { fontFace: F, fontSize: 11.5, bold: true, color: C.primDeep } },
      { text: sp[1], options: { fontFace: F, fontSize: 11, color: C.muted } },
    ], { x: x + 0.15, y: 6.28, w: 3.72, h: 0.56, valign: "middle", margin: 0 });
  });
  s.addNotes("T5 규격을 이 주에 확립 — 이후 14주의 모든 추적 슬라이드가 이 틀을 쓴다.");
}

// ---------- S4 전체 경로 한 장 그림 (기준 그림 2호)
{
  const s = p.addSlide();
  frame(p, s, { block: "전체 경로", type: "T2+T4", title: "전체 경로 한 장 — shell → prepare → step → column → finalize", n: 5, total: T, weekLabel: WK });
  s.addText("SQL 텍스트", { x: MAR, y: 1.62, w: 12.33, h: 0.3, align: "center", fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  arrow(p, s, 6.665, 1.94, 6.665, 2.24, { width: 2 });
  const flow = [
    ["셸", "main → process_input", "shell.c.in", "입력 한 줄"],
    ["prepare", "sqlite3_prepare_v2", "prepare.c", "SQL → 바이트코드"],
    ["step", "sqlite3_step", "vdbeapi.c", "한 행 실행"],
    ["column", "sqlite3_column_text", "vdbeapi.c", "결과 읽기"],
    ["finalize", "sqlite3_finalize", "vdbeapi.c", "문장 해제"],
  ];
  const bw = 2.3, gap = 0.28, y0 = 2.28, fh = 1.5;
  flow.forEach((f2, i) => {
    const x = MAR + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.09, fill: { color: i === 1 ? C.prim : C.tint }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.15, y: y0 + 0.12, w: bw - 0.3, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: i === 1 ? C.white : C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.15, y: y0 + 0.56, w: bw - 0.3, h: 0.36, fontFace: MONO, fontSize: 10.5, bold: true, color: i === 1 ? "C9DCEC" : C.text, margin: 0 });
    s.addText(f2[2] + " · " + f2[3], { x: x + 0.15, y: y0 + 0.98, w: bw - 0.3, h: 0.42, fontFace: MONO, fontSize: 9.5, color: i === 1 ? "AFC6DA" : C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.02, y0 + fh / 2, x + bw + gap - 0.02, y0 + fh / 2, { width: 2.5 });
  });
  arrow(p, s, 6.665, 3.82, 6.665, 4.12, { width: 2 });
  const under = ["② 토크나이저", "③ 파서", "④ 코드 생성", "⑤ VDBE", "⑥ B-Tree", "⑦ Pager", "⑧ VFS"];
  under.forEach((u, i) => {
    const x = MAR + 0.3 + i * 1.71;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.16, w: 1.56, h: 0.44, rectRadius: 0.05, fill: { color: LAYERS[i + 1].c } });
    s.addText(u, { x, y: 4.16, w: 1.56, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: "FFFFFF", margin: 0 });
    if (i < 6) arrow(p, s, x + 1.56 + 0.01, 4.38, x + 1.71 - 0.01, 4.38, { width: 1.5 });
  });
  s.addText("prepare 안쪽(②~④) · step 아래쪽(⑤~⑧) — 위 5상자는 전부 ① Interface", { x: MAR, y: 4.78, w: 12.33, h: 0.3, align: "center", fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.35, y: 1.42, w: 1.42, h: 0.44, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("기준 그림 2호", { x: 11.15, y: 1.42, w: 1.62, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: C.white, margin: 0 });
  card(p, s, { x: MAR, y: 5.35, w: 12.33, h: 1.1, fill: C.accentSoft, title: "이 그림이 15주의 나침반 — 8주·15주에 라벨을 달고 돌아온다", tY: 5.55, ts: 15 });
  s.addNotes("기준 그림 2호 확정. 2주 S63 예고 그림의 완성판.");
}

// ---------- S5 "컴파일하고 실행한다"
{
  const s = p.addSlide();
  frame(p, s, { block: "전체 경로", type: "T2", title: "\"컴파일하고 실행한다\" — SQLite를 언어처럼 보는 프레임", n: 6, total: T, weekLabel: WK });
  const st = [
    ["SQL 텍스트", "\"SELECT b FROM t WHERE a=2\"", C.tint2],
    ["prepare = 컴파일", "sqlite3_prepare_v2 → Vdbe aOp[10]", C.tint],
    ["step = 실행", "sqlite3VdbeExec → 결과 행", C.tint],
    ["b = \"two\"", "sqlite3_column_text", C.accentSoft],
  ];
  const bw = 2.78, y0 = 2.0, bh = 1.9;
  st.forEach((t, i) => {
    const x = MAR + i * (bw + 0.44);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: t[2] }, shadow: shadow() });
    s.addText(t[0], { x: x + 0.2, y: y0 + 0.22, w: bw - 0.4, h: 0.5, fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.2, y: y0 + 0.8, w: bw - 0.4, h: 0.8, fontFace: MONO, fontSize: 11, color: C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 3) arrow(p, s, x + bw + 0.05, y0 + bh / 2, x + bw + 0.39, y0 + bh / 2, { width: 3 });
  });
  rows3(p, s, [
    { lead: "SQL은 프로그래밍 언어다", desc: "텍스트 → 중간 코드(바이트코드) → 가상머신 실행 — Java·Python과 같은 구조" },
    { lead: "컴파일/실행 분리의 이득", desc: "prepare 1번 → step N번 · bind 재사용 (2주 10장 회상)" },
  ], { y: 4.3, rowH: 0.92 });
  band(p, s, "prepare가 끝난 순간 이미 답의 \"설계도\"는 완성 — step은 설계도를 읽을 뿐", { y: 6.3 });
  s.addNotes("오늘 전체의 프레임이 되는 문장. 6주(코드 생성)·7주(VDBE)의 사전 선언.");
}

// ---------- S6 예시 쿼리 고정 선언
{
  const s = p.addSlide();
  frame(p, s, { block: "전체 경로", type: "T2", title: "예시 쿼리 고정 — 15주 내내 이 쿼리", n: 7, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 1.75, size: 13.5,
    lines: [
      "sqlite> CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);",
      "sqlite> INSERT INTO t VALUES(1,'one'),(2,'two'),(3,'six');",
      "sqlite> SELECT b FROM t WHERE a = 2;",
      "two",
    ],
  });
  card(p, s, { x: MAR, y: 3.85, w: 6.0, h: 1.85, fill: C.tint, title: "왜 이 쿼리인가 ① — 단순", body: "테이블 1개 · 조건 1개 · 컬럼 1개\n그러나 8계층 전부를 지난다", tY: 4.05, ts: 15 });
  card(p, s, { x: 6.8, y: 3.85, w: 6.03, h: 1.85, fill: C.tint2, title: "왜 이 쿼리인가 ② — rowid", body: "INTEGER PRIMARY KEY = rowid 별칭\nWHERE a=2 → B-Tree 한 번 점프 (OP_SeekRowid)", tY: 4.05, ts: 15 });
  band(p, s, "같은 문장을 15주 동안 다른 층에서 다시 본다 — 오늘은 흐름만", { y: 6.0 });
  s.addNotes("쿼리 고정 선언. b 컬럼이 1번 컬럼(a는 0번=)이라는 점은 37장 Column에서.");
}

// ---------- D1 섹션: ① 셸 — SQL이 들어오는 문 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: "① 셸 — SQL이 들어오는 문", bridge: "예시 쿼리 한 줄을 정했다", q: "이 한 줄은 어디로 어떻게 들어가나?", n: 8, total: T, weekLabel: WK });
}

// ---------- S7 쉘 개관 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "① 셸 — SQL이 들어오는 문", type: "T5", title: "쉘 개관 — shell.c는 그저 API 사용자", n: 9, total: T, weekLabel: WK });
  const chain = [
    ["main()", "src/shell.c.in : 14161행"],
    ["process_input()", "13612행 — 입력 루프"],
    ["runOneSqlLine()", "13472행 — SQL 한 줄"],
    ["shell_exec()", "3878행 — 실행 위임"],
  ];
  chain.forEach((c2, i) => {
    const y = 1.75 + i * 1.08;
    vbox(p, s, 0.8, y, 5.0, 0.78, c2[0], c2[1], i === 3 ? C.prim : C.tint, false);
    if (i < 3) arrow(p, s, 3.3, y + 0.8, 3.3, y + 1.06, { width: 2.5 });
  });
  card(p, s, { x: 6.4, y: 1.75, w: 6.43, h: 1.7, fill: C.tint, title: "15,069줄의 앱 — 라이브러리가 아니다", body: "shell.c.in은 sqlite3.h만 아는 통상의 응용\n(빌드가 build/shell.c로 합성)", tY: 1.95, ts: 15 });
  card(p, s, { x: 6.4, y: 3.65, w: 6.43, h: 1.7, fill: C.tint2, title: "그래서 좋은 교재", body: "셀이 API를 쓰는 모습 = 우리가 쓰는 모습\n경계(=sqlite3.h)가 슬라이드에 그대로 보인다", tY: 3.85, ts: 15 });
  band(p, s, "아래 4단 함수가 오늘 추적의 첫 구간 (8~10장)", { y: 6.3 });
  s.addNotes("shell.c.in 실측 15,069줄. 쉘부터 시작하는 이유: 관점이 같기 때문.");
}

// ---------- S8 main → process_input (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "① 셸 — SQL이 들어오는 문", type: "T5+T3", title: "main → process_input — 입력 루프로 넘긴다", n: 10, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["main", "process_input"],
    cur: 1,
    header: "src/shell.c.in : main 14840-14855행 · v3.54.1",
    lines: [
      "      data.in = 0;",
      "      open_db(&data, 0);",
      "      rc = process_input(&data, \"<stdin>\");",
      "      if( zHistory ){",
      "        shell_stifle_history(2000);",
      "        ...",
      "    }else{",
      "      data.in = stdin;",
      "      rc = process_input(&data, \"<stdin>\");",
      "    }",
    ],
    hl: [2, 8],
    note: "main(14161행)의 마지막 임무 — 연결을 열고(open_db) 표준입력을 process_input에 넘기면 끝",
  });
  s.addNotes("대화형/파이프 두 경로 모두 process_input으로 수렴 (14846·14854행).");
}

// ---------- S9 runOneSqlLine (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "① 셸 — SQL이 들어오는 문", type: "T5+T3", title: "runOneSqlLine — 한 줄 단위 처리", n: 11, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["process_input", "runOneSqlLine", "shell_exec"],
    cur: 1,
    header: "src/shell.c.in : runOneSqlLine 13472행 · v3.54.1",
    lines: [
      "static int runOneSqlLine(",
      "  ShellState *p, char *zSql,",
      "  const char *zFilename, int startline",
      "){",
      "  int rc;",
      "  char *zErrMsg = 0;",
      "  open_db(p, 0);",
      "  ...",
      "  BEGIN_TIMER(p);",
      "  rc = shell_exec(p, zSql, &zErrMsg);",
      "  END_TIMER(p);",
    ],
    hl: [9],
    note: "에러 분류도 이 경계를 따른다 — \"in prepare, \"=Parse error, \"stepping, \"=Runtime error (13498행)",
  });
  s.addNotes("process_input이 세미콜론까지 모은 한 문장을 넘겨받는다(13702·13723행). 쉘조차 컴파일/실행을 구분해 에러를 말한다.");
}

// ---------- S10 shell_exec (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "① 셸 — SQL이 들어오는 문", type: "T5+T3", title: "shell_exec — 쉘 안에 배운 API가 그대로", n: 12, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["runOneSqlLine", "shell_exec", "sqlite3_prepare_v2", "…step/column…", "sqlite3_finalize"],
    cur: 1,
    header: "src/shell.c.in : shell_exec 3878행 · v3.54.1",
    lines: [
      "while( zSql && zSql[0] && (SQLITE_OK == rc) ){",
      "  rc = sqlite3_prepare_v2(db, zSql, -1,",
      "                          &pStmt, &zLeftover);",
      "  ...",
      "  rc = sqlite3_format_query_result(",   // 3957행
      "                    pStmt, &spec, pzErrMsg);",
      "  ...",
      "  rc2 = sqlite3_finalize(pStmt);",
      "  if( rc==SQLITE_OK ){ zSql = zLeftover; ... }",
      "}",
      "/* 전통 루프 — tableColumnList 4079행 */",
      "while( sqlite3_step(pStmt)==SQLITE_ROW ){",
      "  ... sqlite3_column_text(pStmt, 1); ...",
    ],
    hl: [1, 7, 12],
    note: "prepare → 실행(3.54.1은 format_query_result가 step/column 루프 담당, ext/qrf/qrf.c:2029) → finalize → zLeftover로 다음 문장",
  });
  s.addNotes("2주 API 8개 카드의 실전 모습. 여러 문장 처리는 zLeftover 전진으로.");
}

// ---------- S11 쉘의 교훈
{
  const s = p.addSlide();
  frame(p, s, { block: "① 셸 — SQL이 들어오는 문", type: "T2", title: "쉘의 교훈 — API 사용자 관점이 먼저", n: 13, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "shell.c.in 15,069줄 = 하나의 앱", desc: "우리가 짜는 프로그램과 같은 시점 — #include \"sqlite3.h\"가 전부인 경계" },
    { lead: "경계의 계약은 sqlite3.h", desc: "쉘은 내부 구조체를 모른다 — 불투명 타입 원칙의 산 증인 (2주 4장)" },
    { lead: "따라서 추적도 두 단계", desc: "쉘 안(지금) → sqlite3_prepare_v2 호출로 경계 넘기기(다음 구간) — 오늘의 구간 4개 중 1개 완료" },
  ], { rowH: 1.3 });
  band(p, s, "라이브러리와 앱의 경계를 코드로 보는 것 — 이것이 셸부터 시작한 이유", { y: 5.75 });
  s.addNotes("구간 마무리. 12장부터 경계 안쪽(prepare.c).");
}

// ---------- D2 섹션: ② prepare — SQL이 코드가 되는 곳 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "② prepare — SQL이 코드가 되는 곳", bridge: "쉘이 API를 호출하는 걸 봤다", q: "문자열이 바이트코드로 변하는 순간은?", n: 14, total: T, weekLabel: WK });
}

// ---------- S12 prepare 개관 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5", title: "prepare 개관 — 4단 호출 그래프", n: 15, total: T, weekLabel: WK });
  const chain = [
    ["sqlite3_prepare_v2()", "src/prepare.c : 958행 — 공개 API"],
    ["sqlite3LockAndPrepare()", "857행 — 뮤텍스·재시도"],
    ["sqlite3Prepare()", "703행 — 컴파일 실무"],
    ["sqlite3RunParser()", "src/tokenize.c : 600행 — 루프"],
  ];
  chain.forEach((c2, i) => {
    const y = 1.75 + i * 1.08;
    vbox(p, s, 0.8, y, 5.0, 0.78, c2[0], c2[1], i === 2 ? C.prim : C.tint, false);
    if (i < 3) arrow(p, s, 3.3, y + 0.8, 3.3, y + 1.06, { width: 2.5 });
  });
  card(p, s, { x: 6.4, y: 1.75, w: 6.43, h: 1.7, fill: C.tint, title: "밖(LockAndPrepare)", body: "잠금·스레드 안전·스키마 경합 재시도\n— 보호막 역할", tY: 1.95, ts: 15 });
  card(p, s, { x: 6.4, y: 3.65, w: 6.43, h: 1.7, fill: C.tint2, title: "안(sqlite3Prepare)", body: "Parse 객체 스키마 로드 → RunParser\n— 실제 컴파일", tY: 3.85, ts: 15 });
  band(p, s, "이 4단 사다리를 다음 장들에서 한 단계씩 내려간다 — prepare_v2는 prepare_v3의 플래그 0 특수형");
  s.addNotes("prepare_v2는 prepare_v3의 0플래그 특수형(966행 주석) — 그래프 4단을 13~21장에서 하나씩.");
}

// ---------- S13 prepare_v2 → LockAndPrepare (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "sqlite3_prepare_v2 → sqlite3LockAndPrepare — 재시도의 이유", n: 16, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_prepare_v2", "sqlite3LockAndPrepare", "sqlite3Prepare"],
    cur: 1,
    header: "src/prepare.c : sqlite3LockAndPrepare 875-886행 · v3.54.1",
    lines: [
      "sqlite3_mutex_enter(db->mutex);",
      "sqlite3BtreeEnterAll(db);",
      "do{",
      "  rc = sqlite3Prepare(db, zSql, nBytes,",
      "              prepFlags, pOld, ppStmt, pzTail);",
      "  if( rc==SQLITE_OK || db->mallocFailed ) break;",
      "  cnt++;",
      "}while( (rc==SQLITE_ERROR_RETRY",
      "      && ALWAYS(cnt<=SQLITE_MAX_PREPARE_RETRY))",
      "   || (rc==SQLITE_SCHEMA",
      "      && (sqlite3ResetOneSchema(db,-1), cnt)==1) );",
    ],
    hl: [8, 10, 11],
    note: "다른 연결이 스키마를 바꿨으면(SQLITE_SCHEMA) 스키마를 다시 읽고 단 한 번 재시도 — SQLITE_MAX_PREPARE_RETRY=25 (697행)",
  });
  s.addNotes("뮤텍스(875행)와 Btree 잠금(876행) 후 do-루프. v2의 SAVESQL 플래그가 이 재시도를 가능하게 함(971행).");
}

// ---------- S14 sqlite3Prepare ① (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "sqlite3Prepare ① — Parse 객체 초기화", n: 17, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3LockAndPrepare", "sqlite3Prepare", "sqlite3RunParser"],
    cur: 1,
    header: "src/prepare.c : sqlite3Prepare 711-718행 · v3.54.1",
    lines: [
      "Parse sParse;             /* Parsing context */",
      "/* sqlite3ParseObjectInit — inlined */",
      "memset(PARSE_HDR(&sParse), 0, PARSE_HDR_SZ);",
      "memset(PARSE_TAIL(&sParse), 0, PARSE_TAIL_SZ);",
      "sParse.pOuterParse = db->pParse;",
      "db->pParse = &sParse;",
      "sParse.db = db;",
      "if( pReprepare ){",
      "  sParse.pReprepare = pReprepare;",
      "  ...",
    ],
    hl: [4, 5, 6],
    note: "2주 17장 struct Parse의 탄생 — 스택 객체를 연결의 pParse 체인에 걸고 파싱·코드생성이 공유",
  });
  s.addNotes("PARSE_HDR/TAIL 분할 memset은 lookaside 최적화 — 5주에서 재회. 중첩 파싱(트리거)은 pOuterParse 체인.");
}

// ---------- S15 sqlite3Prepare ② 스키마 로드 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "sqlite3Prepare ② — 스키마 로드 개념", n: 18, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3ReadSchema", "sqlite3Init", "sqlite3InitOne"],
    cur: 3,
    header: "src/prepare.c : sqlite3ReadSchema 491-495행 · v3.54.1",
    lines: [
      "int sqlite3ReadSchema(Parse *pParse){",
      "  int rc = SQLITE_OK;",
      "  sqlite3 *db = pParse->db;",
      "  ...",
      "  if( !db->init.busy ){",
      "    rc = sqlite3Init(db, &pParse->zErrMsg);",
      "    if( rc!=SQLITE_OK ){",
      "      pParse->rc = rc;",
      "      pParse->nErr++;",
      "    }",
      "  }",
    ],
    hl: [5],
    note: "\"t가 뭐지?\"에 답하려면 sqlite_schema 읽기가 먼저 — sqlite3InitOne(213행)이 그 일, 본무대는 6주",
  });
  s.addNotes("컴파일 전제조건: 스키마 파싱(재파싱). 6주가 이 하단을 자세히 연다 — 오늘은 이름만.");
}

// ---------- S16 sqlite3RunParser 개관 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "sqlite3RunParser 개관 — 토크나이저와 파서를 잇는 루프", n: 19, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3GetToken", "sqlite3Parser"],
    cur: 1,
    header: "src/tokenize.c : sqlite3RunParser 600행 · v3.54.1 (구조)",
    lines: [
      "int sqlite3RunParser(Parse *pParse, const char *zSql){",
      "  ...",
      "  while( 1 ){",
      "    n = sqlite3GetToken((u8*)zSql, &tokenType);",
      "    /* 공백·주석 스킵, TK_ILLEGAL 검사 */",
      "    sqlite3Parser(pEngine, tokenType,",
      "                  pParse->sLastToken);",
      "    zSql += n;",
      "  }",
      "  ...",
    ],
    hl: [2, 3, 5],
    note: "GetToken(정의 273행)은 토큰 하나 → Parser(Lemon 생성)에 넘김 — 4주·5주가 이 루프의 양쪽 절반",
  });
  s.addNotes("tokenize.c에 RunParser가 사는 이유: 두 지점(파서·스키마 재파싱)에서 같은 루프 재사용.");
}

// ---------- S17 RunParser 루프 내부 ① (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "RunParser 루프 내부 ① — 한 바퀴 = 토큰 하나", n: 20, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken", "sqlite3Parser"],
    cur: 2,
    header: "src/tokenize.c : 645-647행 · 725-729행 · v3.54.1",
    lines: [
      "while( 1 ){",
      "  n = sqlite3GetToken((u8*)zSql, &tokenType);",
      "  mxSqlLen -= n;",
      "  ...",
      "  pParse->sLastToken.z = zSql;",
      "  pParse->sLastToken.n = (u32)n;",
      "  sqlite3Parser(pEngine, tokenType,",
      "                pParse->sLastToken);",
      "  lastTokenParsed = tokenType;",
      "  zSql += n;",
      "  if( pParse->rc!=SQLITE_OK ) break;",
      "}",
    ],
    hl: [1, 6, 7],
    note: "뽑고(GetToken) → 넘기고(Parser) → 전진하고(zSql += n) — 이 세 줄이 4~5주 내내 돌아가는 엔진",
  });
  s.addNotes("sLastToken에 토큰 위치·길이 저장 — 파서 액션이 이름 해석에 쓴다. mxSqlLen은 길이 상한 검사.");
}

// ---------- S18 RunParser 루프 내부 ② (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "RunParser 루프 내부 ② — 건너뛰기와 중단", n: 21, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 0,
    header: "src/tokenize.c : 668-671행 · 700-709행 · v3.54.1",
    lines: [
      "if( tokenType==TK_SPACE ){",
      "  zSql += n;",
      "  continue;",
      "}",
      "/* 주석도 같은 방식 (700-702행) */",
      "}else if( tokenType==TK_COMMENT",
      "       && (db->init.busy || ...) ){",
      "  zSql += n;",
      "  continue;",
      "}else if( tokenType!=TK_QNUMBER ){",
      "  Token x;",
      "  sqlite3ErrorMsg(pParse,",
      "      \"unrecognized token: \\\"%T\\\"\", &x);",
    ],
    hl: [0, 9, 12],
    note: "공백·주석은 토큰으로 세지 않고 건너뛴다 — 못 알아본 토큰은 즉시 중단. 토큰 규칙 표는 4주 교재",
  });
  s.addNotes("TK_QNUMBER(:name 등)는 4주. unrecognized token 에러 문구 실측.");
}

// ---------- S19 파서 액션 → sqlite3Select (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "파서 액션 → sqlite3Select — 규칙이 C 함수를 부른다", n: 22, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Parser", "sqlite3Select"],
    cur: 1,
    header: "src/parse.y:520 → build/parse.c : case 84 · v3.54.1",
    lines: [
      "case 84: /* cmd ::= select */",
      "{",
      "  SelectDest dest = {SRT_Output, ...};",
      "  if( (pParse->db->mDbFlags",
      "       & DBFLAG_EncodingFixed)!=0",
      "   || sqlite3ReadSchema(pParse)==SQLITE_OK",
      "  ){",
      "    sqlite3Select(pParse,",
      "              yymsp[0].minor.yy555, &dest);",
      "  }",
      "  sqlite3SelectDelete(pParse->db, ...);",
      "}",
    ],
    hl: [7, 8],
    note: "Lemon이 parse.y의 {액션}을 C 코드로 찍어낸 곳 — 트리(Select*)가 만들어진 뒤 코드생성 sqlite3Select로 (본체 5·6주)",
  });
  s.addNotes("yy_destructor 클린업까지 한 쌍. parse.c는 생성물 — 원본은 parse.y(2주 53장 원칙).");
}

// ---------- S20 트리에서 코드로 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "트리에서 코드로 — 코드생성 호출 지점", n: 23, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ResolveSelectNames", "…ExprCode…"],
    cur: 1,
    header: "src/select.c : 6591행 · 705행 · v3.54.1",
    lines: [
      "/* 6591행 — 이름 해석 (resolve.c 세계) */",
      "sqlite3ResolveSelectNames(pParse, p, pOuterNC);",
      "if( pParse->nErr ) return;",
      "",
      "/* 705행 — 표현식 코드 생성 (expr.c 세계) */",
      "sqlite3ExprCodeExprList(pParse,",
      "        pSelect->pEList,",
      "        pInfo->regResult,",
      "        0, pInfo->ecelFlags);",
      "",
      "/* b도 레지스터 하나 — OP_Column r[2] */",
    ],
    hl: [1, 5],
    note: "이름(b)이 어느 컬럼인지 결정(resolve) → 레지스터에 싣는 명령 생성(expr) — 파일 단위가 곧 담당(6주 예고)",
  });
  s.addNotes("SELECT b의 b → cursor 0 column 1 (EXPLAIN 5행)로 확정되는 과정. 6주가 WHERE a=2의 a도 같은 길로.");
}

// ---------- S21 sqlite3FinishCoding (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "sqlite3FinishCoding — 마지막에 끼워 넣는다", n: 24, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3FinishCoding"],
    cur: 1,
    header: "src/build.c : sqlite3FinishCoding 194-216행 · v3.54.1",
    lines: [
      "sqlite3VdbeAddOp0(v, OP_Halt);",
      "",
      "/* OP_Init은 첫 줄에 미리 (vdbeaux.c:45) */",
      "/* sqlite3VdbeAddOp2(p, OP_Init, 0, 1); */",
      "",
      "assert( pParse->nErr>0",
      "     || sqlite3VdbeGetOp(v, 0)->opcode==OP_Init );",
      "sqlite3VdbeJumpHere(v, 0);",
      "sqlite3VdbeAddOp4Int(v,",
      "   OP_Transaction,  iDb,",
      "   DbMaskTest(pParse->writeMask,iDb),",
      "   pSchema->schema_cookie, ...);",
    ],
    hl: [0, 7, 8],
    note: "OP_Init(0번)의 점프 곳을 지금 이어 붙인다 — 그래서 EXPLAIN 8행 Transaction이 맨 뒤에 생긴다",
  });
  s.addNotes("JumpHere(v,0)이 Init의 p2를 뒤늦게 패치 — 'Init이 8을 가리키는' 이유의 답장 슬라이드.");
}

// ---------- S22 Vdbe 완성 — aOp 덤프 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T5+T3", title: "Vdbe 완성 — aOp 배열이 곧 프로그램", n: 25, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.4, y: 1.66, w: 4.5, h: 0.72, rectRadius: 0.07, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("sqlite3_stmt *pStmt  =  struct Vdbe", { x: 4.4, y: 1.66, w: 4.5, h: 0.72, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 6.65, 2.41, 6.65, 2.72, { width: 2.5 });
  const ops = ["Init", "OpenRead", "Explain", "Integer", "SeekRowid", "Column", "ResultRow", "Halt", "Transaction", "Goto"];
  ops.forEach((op, i) => {
    const x = 0.72 + (i % 5) * 2.4, y = 2.76 + Math.floor(i / 5) * 1.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.26, h: 0.84, rectRadius: 0.06, fill: { color: i === 4 ? C.accent : LAYERS[4].c }, shadow: shadow() });
    s.addText([
      { text: `aOp[${i}]`, options: { fontFace: MONO, fontSize: 9.5, color: i === 4 ? "5C3A00" : "3E3208", breakLine: true } },
      { text: op, options: { fontFace: MONO, fontSize: 13.5, bold: true, color: i === 4 ? "241D04" : "241D04" } },
    ], { x: x + 0.16, y, w: 1.98, h: 0.84, valign: "middle", margin: 0 });
    if (i % 5 < 4) arrow(p, s, x + 2.27, y + 0.42, x + 2.39, y + 0.42, { width: 1.5 });
  });
  card(p, s, { x: MAR, y: 5.05, w: 6.0, h: 1.4, fill: C.tint, title: "덤프가 곧 EXPLAIN", body: "이 배열을 실행 대신 출력한 것이 다음 구간의 표", tY: 5.25, ts: 15 });
  card(p, s, { x: 6.8, y: 5.05, w: 6.03, h: 1.4, fill: C.tint2, title: "2주 16장 회상", body: "Vdbe의 aOp[]·nMem — stmt 핸들의 실체", tY: 5.25, ts: 15 });
  s.addNotes("10개 명령 = 예시 쿼리의 전부. SeekRowid 강조(오늘의 심장).");
}

// ---------- S23 변환 3단 요약 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "② prepare — SQL이 코드가 되는 곳", type: "T2", title: "변환 3단 요약 — 토큰 → 트리 → 명령어", n: 26, total: T, weekLabel: WK });
  const st = [
    ["토큰 배열", "TK_SELECT TK_ID(b) TK_FROM\nTK_ID(t) TK_WHERE …", "tokenize.c · 4주"],
    ["Select 트리", "Select{ pEList · pSrc · pWhere }\nExpr(TK_EQ) 두 개", "parse.y · 5주"],
    ["명령어 배열", "aOp[10] — Init … Goto\n+ 레지스터 r[1] r[2]", "build.c · 6주"],
  ];
  const bw = 3.7, y0 = 1.95, bh = 2.9;
  st.forEach((t, i) => {
    const x = MAR + i * (bw + 0.62);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: i === 2 ? C.tint : C.tint2 }, shadow: shadow() });
    s.addText(t[0], { x: x + 0.25, y: y0 + 0.25, w: bw - 0.5, h: 0.5, fontFace: F, fontSize: 19, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.25, y: y0 + 0.9, w: bw - 0.5, h: 1.2, fontFace: MONO, fontSize: 12, color: C.text, margin: 0, lineSpacingMultiple: 1.2 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.25, y: y0 + 2.25, w: bw - 0.5, h: 0.42, rectRadius: 0.05, fill: { color: C.bg }, line: { color: C.primMid, width: 1 } });
    s.addText(t[2], { x: x + 0.25, y: y0 + 2.25, w: bw - 0.5, h: 0.42, align: "center", valign: "middle", fontFace: F, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    if (i < 2) arrow(p, s, x + bw + 0.08, y0 + bh / 2, x + bw + 0.54, y0 + bh / 2, { width: 3 });
  });
  band(p, s, "기준 그림 — 앞으로 3주(④)·2주(⑤)·2주(⑥)가 각 칸을 채운다", { y: 5.35 });
  s.addNotes("prepare 구간 총정리. 각 화살표가 곧 강의 한 단위.");
}

// ---------- D3 섹션: ③ step — 바이트코드가 달린다 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "③ step — 바이트코드가 달린다", bridge: "prepare가 Vdbe를 남겼다", q: "그 명령어들은 누가 어떻게 실행하나?", n: 27, total: T, weekLabel: WK });
}

// ---------- S24 step 개관 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T5", title: "step 개관 — vdbeapi.c 3단 호출 그래프", n: 28, total: T, weekLabel: WK });
  const chain = [
    ["sqlite3_step()", "src/vdbeapi.c : 980행 — 공개 API"],
    ["sqlite3Step()", "838행 — 상태 머신 (static)"],
    ["sqlite3VdbeExec()", "src/vdbe.c : 903행 — 가상머신"],
  ];
  chain.forEach((c2, i) => {
    const y = 1.9 + i * 1.25;
    vbox(p, s, 0.8, y, 5.0, 0.85, c2[0], c2[1], i === 2 ? LAYERS[4].c : C.tint, i === 2);
    if (i < 2) arrow(p, s, 3.3, y + 0.87, 3.3, y + 1.23, { width: 2.5 });
  });
  card(p, s, { x: 6.4, y: 1.9, w: 6.43, h: 1.75, fill: C.tint, title: "prepare와 같은 이중 구조", body: "step(래퍼: 뮤텍스·재준비)\n→ Step(상태 판정) → VdbeExec(실행)", tY: 2.1, ts: 15 });
  card(p, s, { x: 6.4, y: 3.85, w: 6.43, h: 1.55, fill: C.tint2, title: "VdbeExec은 ⑤ VDBE 계층", body: "vdbeapi.c(①)에서 vdbe.c(⑤)로 계층이 넘어가는 지점 — 호출 930행", tY: 4.05, ts: 15 });
  band(p, s, "컴파일된 aOp[10]을 이제 실행한다 — 25~29장", { y: 6.3 });
  s.addNotes("색 주의: 아래 박스만 VDBE 노랑 — Interface→VDBE 경계가 함수 하나다.");
}

// ---------- S25 sqlite3_step → sqlite3Step (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T5+T3", title: "sqlite3_step → sqlite3Step — 래퍼·뮤텍스·재준비", n: 29, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_step", "sqlite3Step", "sqlite3VdbeExec"],
    cur: 0,
    header: "src/vdbeapi.c : sqlite3_step 980-996행 · v3.54.1",
    lines: [
      "int sqlite3_step(sqlite3_stmt *pStmt){",
      "  int rc = SQLITE_OK;",
      "  Vdbe *v = (Vdbe*)pStmt;",
      "  ...",
      "  db = v->db;",
      "  sqlite3_mutex_enter(db->mutex);",
      "  while( (rc = sqlite3Step(v))==SQLITE_SCHEMA",
      "         && cnt++ < SQLITE_MAX_SCHEMA_RETRY ){",
      "    int savedPc = v->pc;",
      "    rc = sqlite3Reprepare(v);",
      "    ...",
      "  }",
    ],
    hl: [5, 6, 9],
    note: "실행 중에도 스키마는 바뀔 수 있다 — SQLITE_SCHEMA면 다시 컴파일(reprepare)해 재시작, 최대 50번 (vdbeInt.h:26)",
  });
  s.addNotes("prepare(13장)와 완전히 평행 구조 — 뮤텍스 + 재시도. 강의 전체에서 가장 자주 재등장하는 패턴.");
}

// ---------- S26 sqlite3VdbeExec 진입 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T5+T3", title: "sqlite3VdbeExec 진입 — 거대한 switch 첫 모습", n: 30, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Step", "sqlite3VdbeExec"],
    cur: 1,
    header: "src/vdbe.c : sqlite3VdbeExec 903행 · switch 1071행 · v3.54.1",
    lines: [
      "int sqlite3VdbeExec(",
      "  Vdbe *p                    /* The VDBE */",
      "){",
      "  Op *aOp = p->aOp;   /* Copy of p->aOp */",
      "  Op *pOp = aOp;      /* Current operation */",
      "  ...",
      "    switch( pOp->opcode ){",
      "",
      "/* 원문 주석 (1073행): \"What follows is a */",
      "/* massive switch statement where each case */",
      "/* implements a separate instruction ...\" */",
    ],
    hl: [6],
    note: "vdbe.c 9,573줄 중 sqlite3VdbeExec가 903~9293행 = 8,391줄 — switch의 case 하나가 명령어 하나 (7주)",
  });
  s.addNotes("실측 크기 강조. aOp 포인터 복사부터 시작 — 다음 주 토크나이저보다 이 함수가 더 크다.");
}

// ---------- S27 SQLITE_ROW / SQLITE_DONE
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T2", title: "SQLITE_ROW / SQLITE_DONE — 나왔다가 다시 들어간다", n: 31, total: T, weekLabel: WK });
  const bx = [
    ["sqlite3_step()", C.tint, "행 하나 실행"],
    ["sqlite3_column_text()", C.tint, "결과 읽기 (ROW일 때만)"],
  ];
  bx.forEach((b, i) => {
    const x = 1.3 + i * 4.6;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.5, w: 3.9, h: 1.3, rectRadius: 0.09, fill: { color: b[1] }, shadow: shadow() });
    s.addText([
      { text: b[0], options: { fontFace: MONO, fontSize: 15, bold: true, color: C.primDeep, breakLine: true } },
      { text: b[2], options: { fontFace: F, fontSize: 12, color: C.muted } },
    ], { x: x + 0.25, y: 2.5, w: 3.4, h: 1.3, valign: "middle", margin: 0 });
    if (i === 0) arrow(p, s, x + 3.92, 3.15, x + 4.58, 3.15, { width: 2.5 });
  });
  s.addShape(p.shapes.LINE, { x: 3.25, y: 2.1, w: 4.6, h: 0, line: { color: C.accent, width: 2.25, beginArrowType: "triangle", endArrowType: "triangle", dashType: "dash" } });
  s.addText("SQLITE_ROW → 읽고 → step …  결과가 남은 만큼 반복", { x: 2.7, y: 1.68, w: 5.7, h: 0.32, align: "center", fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 10.5, 3.85, 10.5, 4.45, { width: 2.5, color: C.accent });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.6, y: 4.5, w: 3.9, h: 1.15, rectRadius: 0.08, fill: { color: C.accentSoft } });
  s.addText([
    { text: "SQLITE_DONE", options: { fontFace: MONO, fontSize: 14, bold: true, color: C.accentText, breakLine: true } },
    { text: "더 없음 → finalize로", options: { fontFace: F, fontSize: 12, color: C.text } },
  ], { x: 8.85, y: 4.5, w: 3.4, h: 1.15, valign: "middle", margin: 0 });
  card(p, s, { x: MAR, y: 4.5, w: 6.0, h: 1.7, fill: C.tint2, title: "왜 이 모양인가", body: "가상머신은 한 행마다 멈춘다 —\n호출자가 사이사이 다른 일을 할 수 있게", tY: 4.7, ts: 15 });
  band(p, s, "예시 쿼리는 행 1개 — ROW 1번, 다음 step은 DONE (커서가 곧바로 소진)", { y: 6.35 });
  s.addNotes("2주 9장 회상. 행 여러 개일 때의 루프 모양.");
}

// ---------- S28 sqlite3_column_text (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T5+T3", title: "sqlite3_column_text — Mem을 읽는다", n: 32, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_step", "sqlite3_column_text", "columnMem"],
    cur: 1,
    header: "src/vdbeapi.c : sqlite3_column_text 1483행 · v3.54.1",
    lines: [
      "const unsigned char *sqlite3_column_text(",
      "  sqlite3_stmt *pStmt, int i",
      "){",
      "  const unsigned char *val =",
      "    sqlite3_value_text( columnMem(pStmt,i) );",
      "  columnMallocFailure(pStmt);",
      "  return val;",
      "}",
      "/* columnMem (1393행): 결과 행 레지스터 */",
      "/*   pOut = &pVm->pResultRow[i];   */",
    ],
    hl: [4, 9],
    note: "OP_ResultRow가 지정한 레지스터(Mem)에서 값을 꺼내 TEXT로 변환 — Mem의 내부 구조와 형 변환은 7주",
  });
  s.addNotes("columnMem은 인덱스 검사(SQLITE_RANGE)까지 담당. pResultRow = EXPLAIN 6행 output=r[2]의 r[2].");
}

// ---------- S29 sqlite3_finalize (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T5+T3", title: "sqlite3_finalize — 자원 정리 경로", n: 33, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_column_text", "sqlite3_finalize", "sqlite3VdbeReset", "sqlite3VdbeDelete"],
    cur: 1,
    header: "src/vdbeapi.c : sqlite3_finalize 105행 · v3.54.1",
    lines: [
      "int sqlite3_finalize(sqlite3_stmt *pStmt){",
      "  int rc;",
      "  if( pStmt==0 ){",
      "    rc = SQLITE_OK;   /* NULL은 무해 */",
      "  }else{",
      "    Vdbe *v = (Vdbe*)pStmt;",
      "    sqlite3_mutex_enter(db->mutex);",
      "    rc = sqlite3VdbeReset(v);",
      "    sqlite3VdbeDelete(v);",
      "    rc = sqlite3ApiExit(db, rc);",
      "    sqlite3LeaveMutexAndCloseZombie(db);",
      "  }",
    ],
    hl: [7, 8],
    note: "정지(reset) → 삭제(delete) — legacy.c가 부르는 sqlite3VdbeFinalize(vdbeaux.c:3692행)도 같은 두 걸음",
  });
  s.addNotes("close 전 마지막 stmt까지 닫으면 연결도 정리(CloseZombie) — 2주 소유권 모델의 실행 순간.");
}

// ---------- S30 지금까지 스택 누적 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "③ step — 바이트코드가 달린다", type: "T2", title: "지금까지의 스택 누적 — 7~29장 한 장에", n: 34, total: T, weekLabel: WK });
  const col1 = ["main", "process_input", "runOneSqlLine", "shell_exec", "sqlite3_prepare_v2", "sqlite3LockAndPrepare", "sqlite3Prepare", "sqlite3RunParser"];
  const col2 = ["sqlite3_step", "sqlite3Step", "sqlite3VdbeExec", "sqlite3_column_text", "sqlite3_finalize"];
  s.addText("컴파일 스택 (7~23장)", { x: 0.9, y: 1.52, w: 4.6, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  col1.forEach((fn, i) => {
    const y = 1.85 + i * 0.55;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.9, y, w: 4.6, h: 0.47, rectRadius: 0.05, fill: { color: i < 4 ? C.tint : C.primMid } });
    s.addText(fn, { x: 1.1, y, w: 4.2, h: 0.47, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: i >= 4, color: i < 4 ? C.primDeep : C.white, margin: 0 });
    if (i < 7) s.addShape(p.shapes.LINE, { x: 2.2, y: y + 0.48, w: 0, h: 0.06, line: { color: C.primMid, width: 1.5 } });
  });
  s.addText("실행 스택 (24~29장)", { x: 7.5, y: 1.52, w: 4.6, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  col2.forEach((fn, i) => {
    const y = 2.3 + i * 0.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.5, y, w: 4.9, h: 0.58, rectRadius: 0.05, fill: { color: i === 2 ? LAYERS[4].c : C.tint }, shadow: i === 2 ? shadow() : undefined });
    s.addText(fn, { x: 7.7, y, w: 4.5, h: 0.58, valign: "middle", fontFace: MONO, fontSize: 12.5, bold: i === 2, color: i === 2 ? "241D04" : C.primDeep, margin: 0 });
    if (i < 4) s.addShape(p.shapes.LINE, { x: 9.0, y: y + 0.59, w: 0, h: 0.11, line: { color: C.primMid, width: 1.5 } });
  });
  arrow(p, s, 5.55, 3.0, 7.45, 3.0, { color: C.accent, width: 2.5 });
  s.addText("같은 shell_exec에서 갈라진다", { x: 5.0, y: 2.6, w: 3.0, h: 0.3, align: "center", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "왼쪽은 prepare가, 오른쪽은 step이 쌓은 스택 — 두 갈래 모두 shell_exec에서 시작", { y: 6.35 });
  s.addNotes("시연(49~53장)에서 이 그림이 곧 bt 화면이 된다.");
}

// ---------- D4 섹션: ④ EXPLAIN — 교재를 뽑는 스위치 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: "④ EXPLAIN — 교재를 뽑는 스위치", bridge: "실행 흐름을 머리로 그렸다", q: "그 흐름을 눈으로 볼 수는 없을까?", n: 35, total: T, weekLabel: WK });
}

// ---------- S31 EXPLAIN 키워드가 하는 일
{
  const s = p.addSlide();
  frame(p, s, { block: "④ EXPLAIN — 교재를 뽑는 스위치", type: "T2", title: "EXPLAIN 키워드가 하는 일", n: 36, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 1.5, size: 13,
    lines: [
      "sqlite> CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);",
      "sqlite> EXPLAIN SELECT b FROM t WHERE a=2;",
      "addr  opcode        p1  p2  p3  p4  p5  comment",
      "0     Init          0   8   0   ...",
    ],
  });
  codePanel(p, s, {
    y: 3.5, h: 1.6, size: 12.5,
    header: "src/parse.y : 173-174행 · v3.54.1",
    lines: [
      "explain ::= EXPLAIN.",
      "  { if( pParse->pReprepare==0 ) pParse->explain = 1; }",
      "explain ::= EXPLAIN QUERY PLAN.",
      "  { if( pParse->pReprepare==0 ) pParse->explain = 2; }",
    ],
    hl: [1],
    note: "pParse.explain 플래그 — 컴파일은 그대로 돌고, 출력만 프로그램 실행 대신 aOp 덤프로 바뀐다",
  });
  band(p, s, "실행 대신 덤프 — 미래의 모든 수업(7·8·15주) 교재를 뽑는 스위치", { y: 5.75 });
  s.addNotes("explain=1이 EXPLAIN, =2가 EQP. 디버그 셸이라 comment 열까지 보임(SQLITE_DEBUG).");
}

// ---------- S32~40 EXPLAIN 정독 ①~⑨
explainSlide(37, 0, "EXPLAIN 정독 ① Init — 시작 점프", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "프로그램 카운터를 p2(=8)로 점프해\n시작 위치를 잡는다. P4는 trace용\nSQL 주석 자리",
  "읽는 법", "p2=8 → 8번 줄(Transaction)부터\n시작한다는 뜻. case OP_Init은\nvdbe.c:9224행",
  "Init 0 8 — \"Start at 8\". 점프 곳은 FinishCoding이 마지막에 패치(21장 회상).");
explainSlide(38, 8, "EXPLAIN 정독 ② Transaction — 트랜잭션 시작", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "읽기 트랜잭션 시작 + 스키마 쿠키\n검사(p3). p1=0 → main DB",
  "읽는 법", "p2=0 → 읽기 전용(쓰기면 1)\np5=1 · usesStmtJournal=0\ncase는 vdbe.c:4257행",
  "SELECT 하나에도 트랜잭션이 있다 — 일관된 읽기의 전제. 상세는 11주.");
explainSlide(39, 1, "EXPLAIN 정독 ③ OpenRead — 커서 열기", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "테이블 t에 읽기 커서(0번)를 연다\np2=2 → t의 루트 페이지 번호",
  "읽는 법", "p4=2 → 컬럼 2개(a,b)\n\"root=2 iDb=0; t\"\ncase는 vdbe.c:4541행",
  "페이지 번호 2가 처음 등장 — 파일 세계(10주)와 만나는 창. :memory:에서도 번호는 할당됨.");
explainSlide(40, 3, "EXPLAIN 정독 ④ Integer — 상수를 레지스터에", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "값 2(p1)를 레지스터 1번(p2)에\n싣는다 — WHERE a=2의 '2'",
  "읽는 법", "p2가 레지스터 번호\ncomment \"r[1]=2\"가 곧 해석\ncase는 vdbe.c (Integer)",
  "r[1]이라는 표기 — 레지스터 배열 aMem[]의 1번 방이라는 뜻 (7주).");
explainSlide(41, 4, "EXPLAIN 정독 ⑤ SeekRowid — 예시 쿼리의 심장", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "rowid=r[1](=2)인 행으로 커서를\n한 번에 이동 — INTEGER PRIMARY\nKEY의 특권",
  "읽는 법", "p2=7 → 못 찾으면 7번(Halt) 점프\ncase는 vdbe.c:5632행\n→ sqlite3BtreeTableMoveto(5685행)",
  "테이블 전체 스캔이 아닌 한 번 점프 — 43장 미리보기의 출발점.");
explainSlide(42, 5, "EXPLAIN 정독 ⑥ Column — 컬럼 값 꺼내기", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "커서 0번(p1)의 1번 컬럼(=b) 값을\n레지스터 2번(p3)에 꺼낸다",
  "읽는 법", "a는 0번 컬럼이자 rowid —\nb가 1번. comment\n\"r[2]= cursor 0 column 1\"",
  "SELECT 목록의 b가 r[2]로 — 28장 columnMem이 읽던 바로 그 방.");
explainSlide(43, 6, "EXPLAIN 정독 ⑦ ResultRow — 한 행 반환", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "r[2]부터 p2(=1)개 = 결과 행 1개를\n반환하고 step은 SQLITE_ROW",
  "읽는 법", "p1=시작 레지스터, p2=개수\n\"output=r[2]\"\ncase는 vdbe.c:1807행",
  "step/column 루프(27장)의 반환 지점 — 여기서 멈춰 있다가 다음 step.");
explainSlide(44, 7, "EXPLAIN 정독 ⑧ Halt — 프로그램 종료", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "가상머신 정지 — 커서 닫고\n레지스터 풀고 다음 step은\nSQLITE_DONE",
  "읽는 법", "인자 없는 순수한 종료\n(에러 코드를 싣는 변형도 있음)\ncase는 vdbe.c:1350행",
  "FinishCoding이 맨 먼저 심은 종료 코드(21장) — 못 찾았을 때 SeekRowid가 점프해 오는 곳이기도.");
explainSlide(45, 9, "EXPLAIN 정독 ⑨ Goto — 실행 흐름의 접착", "④ EXPLAIN — 교재를 뽑는 스위치",
  "하는 일", "p2(=1)로 무조건 점프 — 준비 코드\n(8·9번) 뒤 본체(1~7번)로 이어붙임",
  "읽는 법", "실행 순서: 0 Init → 8 Transaction\n→ 9 Goto → 1 OpenRead → …\n→ 7 Halt",
  "addr 순서 ≠ 실행 순서 — 점프 명령이 두 덩어리를 한 프로그램으로 접착.");

// ---------- S41 EXPLAIN 표 읽는 법
{
  const s = p.addSlide();
  frame(p, s, { block: "④ EXPLAIN — 교재를 뽑는 스위치", type: "T2", title: "EXPLAIN 표 읽는 법 — 컬럼 8개의 의미", n: 46, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["컬럼", "의미", "예시(실측)"],
    colW: [2.3, 6.23, 3.8],
    rows: [
      ["addr", "명령어 배열 aOp의 인덱스 = 줄 번호", "0, 1, 2, … 9"],
      ["opcode", "명령어 이름 — vdbe.c의 case와 1:1", "Init, SeekRowid, …"],
      ["p1", "피연산자 ① 주로 커서 번호·값", "OpenRead p1=0 (커서 0번)"],
      ["p2", "피연산자 ② 점프 곳·레지스터·페이지", "SeekRowid p2=7 (점프 곳)"],
      ["p3", "피연산자 ③ 레지스터·쿠키", "Column p3=2 (→ r[2])"],
      ["p4", "문자열·부가 정보", "root=2, SEARCH t USING …"],
      ["p5", "플래그 (예: statement journal 사용)", "Transaction p5=1"],
      ["comment", "사람용 해석 (디버그 빌드)", "r[1]=2, output=r[2]"],
    ],
    rowH: 0.5, fs: 12,
  });
  band(p, s, "읽는 순서: opcode가 무엇 → p1~p3이 어디를 향하나 → comment로 확인", { y: 6.35 });
  s.addNotes("p계열 의미는 명령어마다 다름 — vdbe.c 각 case 주석이 정의부 (opcodes.h도 참고).");
}

// ---------- S42 이 표가 7주차의 교재
{
  const s = p.addSlide();
  frame(p, s, { block: "④ EXPLAIN — 교재를 뽑는 스위치", type: "T2", title: "\"이 표가 7주차의 교재\" — 각 줄이 case 하나", n: 47, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["EXPLAIN 줄", "vdbe.c 의 case", "위치(실측)"],
    colW: [3.9, 4.43, 4.0],
    rows: [
      ["Init", "case OP_Init:", "vdbe.c : 9224행"],
      ["Transaction", "case OP_Transaction:", "vdbe.c : 4257행"],
      ["OpenRead", "case OP_OpenRead:", "vdbe.c : 4541행"],
      ["ResultRow", "case OP_ResultRow:", "vdbe.c : 1807행"],
      ["Halt", "case OP_Halt:", "vdbe.c : 1350행"],
      ["SeekRowid", "case OP_SeekRowid:", "vdbe.c : 5632행"],
      ["Explain", "case OP_Explain:", "vdbe.c — 6·9주 재회"],
    ],
    rowH: 0.5, fs: 12.5, hlRow: 5,
  });
  band(p, s, "표의 한 줄 = switch의 한 case — 7주에 이 표를 들고 vdbe.c로 들어간다", { y: 6.35 });
  s.addNotes("EXPLAIN 표는 3·7·8·15주 공유 자산 — 원본 표를 복제해 재등장시킨다(제작 메모).");
}

// ---------- D5 섹션: ⑤ 아래쪽 미리보기 — 파일까지 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: "⑤ 아래쪽 미리보기 — 파일까지", bridge: "EXPLAIN 표를 손에 넣었다", q: "그 아래 파일까지 이어지는 줄은 무엇인가?", n: 48, total: T, weekLabel: WK });
}

// ---------- S43 아래쪽 미리보기 (T4 기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "⑤ 아래쪽 미리보기", type: "T4", title: "아래쪽 미리보기 — SeekRowid에서 파일까지", n: 49, total: T, weekLabel: WK });
  const chain = [
    ["OP_SeekRowid", "vdbe.c : 5632행", LAYERS[4]],
    ["sqlite3BtreeTableMoveto()", "vdbe.c:5685 → btree.c · 10주", LAYERS[5]],
    ["sqlite3PagerGet()", "pager.c : 5788행 · 11주", LAYERS[6]],
    ["unixRead()", "os_unix.c : 3512행 · 12주", LAYERS[7]],
  ];
  chain.forEach((c2, i) => {
    const y = 1.8 + i * 1.15;
    vbox(p, s, 0.7, y, 5.3, 0.88, c2[0], c2[1], c2[2].c, c2[2].darkTx);
    if (i < 3) arrow(p, s, 3.35, y + 0.9, 3.35, y + 1.13, { width: 2.5 });
  });
  layerStack(p, s, { x: 6.5, y0: 1.85, lw: 4.85, lh: 0.44, compact: true, hl: [4, 5, 6, 7] });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.9, y: 1.3, w: 1.86, h: 0.44, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("기준 그림 — 함수명만", { x: 10.9, y: 1.3, w: 1.86, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10, bold: true, color: C.white, margin: 0 });
  band(p, s, "오늘은 이름 4개와 순서만 — 각 함수의 내부는 10·11·12주가 각자 한 달씩", { y: 6.48 });
  s.addNotes("4함수 전부 실측 위치. 이 그림이 시연 ④·⑤ 브레이크포인트의 근거.");
}

// ---------- S44 왜 미리보기로 끝내나
{
  const s = p.addSlide();
  frame(p, s, { block: "⑤ 아래쪽 미리보기", type: "T2", title: "왜 미리보기로 끝내나 — 오늘은 이름과 순서만", n: 50, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "한꺼번에 이해하면 아무것도 남지 않는다", desc: "B-Tree·Pager·VFS는 각각 한 달짜리 주제 — 10~12주가 차례로 연다" },
    { lead: "이름과 순서는 오늘 확보", desc: "SeekRowid → Moveto → PagerGet → unixRead — 이 4개만的外워도 아래 절반의 지도가 생긴다" },
    { lead: "나머지 12주도 같은 방식", desc: "매주 '이름과 순서'를 먼저, 그다음 내용 — 방법론 4단계의 확장" },
  ], { rowH: 1.3 });
  band(p, s, "오늘의 목표는 지도 완성이지 정복이 아니다 — 남은 12주가 이 이름들을 하나씩 채운다");
  s.addNotes("기대 수준의 명시 — 65장과 짝.");
}

// ---------- S45 PagerGet의 한 줄 역할
{
  const s = p.addSlide();
  frame(p, s, { block: "⑤ 아래쪽 미리보기", type: "T2", title: "sqlite3PagerGet — 페이지 번호로 달라면 버퍼를 준다", n: 51, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.1, size: 13,
    header: "src/pager.c : sqlite3PagerGet 5788행 · v3.54.1",
    lines: [
      "int sqlite3PagerGet(",
      "  Pager *pPager,      /* The pager open on the db file */",
      "  Pgno pgno,          /* Page number to fetch */",
      "  DbPage **ppPage,    /* Write a pointer to the page here */",
      "  int flags           /* PAGER_GET_XXX flags */",
      "){",
    ],
    hl: [2, 3],
    note: "\"페이지 번호로 달라면 메모리 버퍼를 준다\" — 캐시에 있면 그걸, 없으면 파일에서 (11주)",
  });
  card(p, s, { x: MAR, y: 4.55, w: 6.0, h: 1.6, fill: C.tint, title: "왜 필요한가", body: "B-Tree는 페이지 단위로만 생각 —\n파일 offset은 모른다", tY: 4.75, ts: 15 });
  card(p, s, { x: 6.8, y: 4.55, w: 6.03, h: 1.6, fill: C.tint2, title: "캐시가 핵심", body: "같은 페이지를 두 번 안 읽는다 —\n자세한 계층 구조는 11주", tY: 4.75, ts: 15 });
  s.addNotes("정의 서명만 실측 인용 — 내부(xGet 등)는 11주.");
}

// ---------- S46 unixRead의 한 줄 역할
{
  const s = p.addSlide();
  frame(p, s, { block: "⑤ 아래쪽 미리보기", type: "T2", title: "unixRead — offset·크기로 파일을 읽는다", n: 52, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.2, size: 13,
    header: "src/os_unix.c : unixRead 3512행 · v3.54.1",
    lines: [
      "static int unixRead(",
      "  sqlite3_file *id,",
      "  void *pBuf,",
      "  int amt,",
      "  sqlite3_int64 offset",
      "){",
      "  unixFile *pFile = (unixFile*)id;",
      "  int got;",
    ],
    hl: [3, 4],
    note: "\"offset·크기로 파일을 읽는다\" — 실제 읽기는 pread 계열 (12주)",
  });
  card(p, s, { x: MAR, y: 4.65, w: 6.0, h: 1.5, fill: C.tint, title: "VFS 메서드 xRead", body: "unixRead = 유닉스 구현체 —\nVFS 인터페이스의 한 슬롯", tY: 4.85, ts: 15 });
  card(p, s, { x: 6.8, y: 4.65, w: 6.03, h: 1.5, fill: C.tint2, title: "스택 최하단", body: "여기밖에 파일을 아는 곳이 없다 —\n계층 8층의 지하", tY: 4.85, ts: 15 });
  s.addNotes("인자 (pBuf, amt, offset)가 전부 — 파일 I/O의 최소 어휘.");
}

// ---------- S47 스택 깊이 = 계층 깊이
{
  const s = p.addSlide();
  frame(p, s, { block: "⑤ 아래쪽 미리보기", type: "T2", title: "스택 깊이 = 계층 깊이 — 오늘 시연의 명제", n: 53, total: T, weekLabel: WK });
  s.addText("호출 스택의 층이\n곧 아키텍처의 층이다.", { x: MAR, y: 1.8, w: 7.2, h: 1.9, fontFace: F, fontSize: 36, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  const bps = ["sqlite3_prepare_v2", "sqlite3RunParser", "sqlite3VdbeExec", "sqlite3BtreeTableMoveto", "unixRead"];
  s.addText("확인 방법 — 브레이크포인트 5개 + bt 8", { x: MAR, y: 4.0, w: 7, h: 0.35, fontFace: F, fontSize: 14, bold: true, color: C.text, margin: 0 });
  bps.forEach((b, i) => {
    const x = MAR + (i % 3) * 2.5, y = 4.45 + Math.floor(i / 3) * 0.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.32, h: 0.6, rectRadius: 0.06, fill: { color: C.tint } });
    s.addText(`bp ${i + 1}  ${b}`, { x: x + 0.12, y, w: 2.14, h: 0.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: C.primDeep, margin: 0 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.3, y: 1.8, w: 4.53, h: 3.9, rectRadius: 0.08, fill: { color: C.accentSoft }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("명제가 뜻하는 것", { x: 8.55, y: 2.02, w: 4.0, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: C.accentText, margin: 0 });
  s.addText("main(① Interface)에서\nunixRead(⑧ VFS)까지\n스택 한 줄로 내려간다\n\n계층은 평면이 아니라\n세로로 쌓인 코드다", { x: 8.55, y: 2.6, w: 4.0, h: 2.9, fontFace: F, fontSize: 14.5, color: C.text, margin: 0, lineSpacingMultiple: 1.25 });
  band(p, s, "다음 5장(49~53장)에서 gdb로 눈으로 확인한다", { y: 6.15 });
  s.addNotes("오늘의 결론 문장 미리 배치 — 시연 후 54장에서 회수.");
}

// ---------- D6 섹션: 실증 — 스택이 계층이다 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "실증 — 스택이 계층이다", bridge: "아래쪽 이름 4개까지 확보했다", q: "가설(스택 깊이=계층 깊이)을 증명해보자", n: 54, total: T, weekLabel: WK });
}

// ---------- S48 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 — gdb", type: "T6", title: "시연 안내 — 스택이 계층을 관통하는 순간", n: 55, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.3, size: 13,
    lines: [
      "$ gdb -x week03.gdb --args ./build/sqlite3 demo.db",
      "(gdb)   # 스크립트: bp 5개 → bt 8 → continue 자동 반복",
    ],
  });
  card(p, s, { x: MAR, y: 3.4, w: 6.0, h: 1.7, fill: C.tint, title: "목표", body: "브레이크포인트 5개에서 각각 bt 8 —\n스택 프레임 이름이 8계층과 만나는지", tY: 3.6, ts: 15 });
  card(p, s, { x: 6.8, y: 3.4, w: 6.03, h: 1.7, fill: C.tint2, title: "준비물", body: "week03.gdb (63장 배포) ·\n1주 -O0 -g 빌드의 build/sqlite3", tY: 3.6, ts: 15 });
  band(p, s, "각 지점에서 보는 것은 이름뿐 — step하지 않는다(7주부터)", { y: 5.45 });
  s.addNotes("gdb -x로 스크립트 실행 — 큐시트대로 5회 bt 8 + continue.");
}

// ---------- S49~53 시연 ①~⑤ (T6)
function demoSlide(n, no, fn, loc, btLines, hlIdx, msg, notes) {
  const s = p.addSlide();
  frame(p, s, { block: "시연 — gdb", type: "T6", title: `시연 ${no} — bp ${fn}`, n, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.02, size: 13,
    lines: [
      `(gdb) break ${fn}`,
      "(gdb) continue",
    ],
  });
  codePanel(p, s, {
    y: 3.05, h: 3.1, size: 12,
    header: `예상 bt 8 — ${loc} (구조만, 이름은 실측 호출사슬)`,
    lines: btLines, hl: hlIdx,
    note: msg,
    noteY: 6.28,
  });
  s.addNotes(notes);
}
demoSlide(56, "①", "sqlite3_prepare_v2", "prepare.c : 958행", [
  "#0  sqlite3_prepare_v2",
  "#1  shell_exec",
  "#2  runOneSqlLine",
  "#3  process_input",
  "#4  main",
], [0, 1], "경계를 넘는 첫 순간 — 위는 전부 shell.c.in(① Interface)", "bt 실제 출력과 8장·10장 발죽 비교.");
demoSlide(57, "②", "sqlite3RunParser", "tokenize.c : 600행", [
  "#0  sqlite3RunParser",
  "#1  sqlite3Prepare",
  "#2  sqlite3LockAndPrepare",
  "#3  sqlite3_prepare_v2",
  "#4  shell_exec",
  "#5  runOneSqlLine",
  "#6  process_input",
  "#7  main",
], [0], "prepare 4단이 그대로 한 스택에 — 12장 그래프와 동일한가?", "bt 8이 정확히 이 그림. 토크나이저·파서가 '파일'로는 보여도 계층으론 prepare 안.");
demoSlide(58, "③", "sqlite3VdbeExec", "vdbe.c : 903행", [
  "#0  sqlite3VdbeExec",
  "#1  sqlite3Step",
  "#2  sqlite3_step",
  "#3  qrf 출력기 (ext/qrf/qrf.c)",
  "#4  shell_exec",
  "#5  runOneSqlLine",
  "#6  process_input",
  "#7  main",
], [0], "step 3단 + 셸의 출력기(3.54.1 신규) — ⑤ VDBE 계층 진입", "qrf.c:2029의 step 호출이 스택에도 보임 — 셸 내부 구조 변화의 실측 사례.");
demoSlide(59, "④", "sqlite3BtreeTableMoveto", "btree.c (OP_SeekRowid → vdbe.c:5685)", [
  "#0  sqlite3BtreeTableMoveto",
  "#1  sqlite3VdbeExec   ← OP_SeekRowid",
  "#2  sqlite3Step",
  "#3  sqlite3_step",
  "#4  ... (셸 출력 경로)",
  "#5  shell_exec",
  "#6  ...",
  "#7  main",
], [0, 1], "EXPLAIN 4행 SeekRowid의 실체 — ⑥ B-Tree 계층 진입 (10주)", "case OP_SeekRowid(5632행)에서 5685행 호출 — 표와 코드가 만나는 지점.");
demoSlide(60, "⑤", "unixRead", "os_unix.c : 3512행", [
  "#0  unixRead",
  "#1  ... (pager 내부 — 11주)",
  "#2  sqlite3PagerGet",
  "#3  ... (btree 내부 — 10주)",
  "#4  sqlite3BtreeTableMoveto",
  "#5  sqlite3VdbeExec",
  "#6  ... (step·셸 경로)",
  "#7  main",
], [0, 7], "스택이 8계층을 관통하는 순간 — ⑧ VFS에서 ① Interface가 보인다", "중간 프레임은 이름만: getPageNormal 등 — 11주에 채워진다. #7 main과 #0 unixRead의 거리가 오늘의 결론.");

// ---------- S54 회수 ① (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 — 회수", type: "T6", title: "회수 ① — 다섯 스택을 나란히 놓고", n: 61, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["bp (함수)", "정의 파일", "계층"],
    colW: [5.1, 4.43, 2.8],
    rows: [
      ["sqlite3_prepare_v2", "prepare.c", "① Interface"],
      ["sqlite3RunParser", "tokenize.c", "②③ 안쪽 루프"],
      ["sqlite3VdbeExec", "vdbe.c", "⑤ VDBE"],
      ["sqlite3BtreeTableMoveto", "btree.c", "⑥ B-Tree"],
      ["unixRead", "os_unix.c", "⑧ VFS"],
    ],
    rowH: 0.56, fs: 12.5,
  });
  band(p, s, "질문: 계층 = 파일 = 디렉터리 — 다섯 경우 모두 일치했나? 예외는 어디서 왔나?", { y: 5.9 });
  s.addNotes("④ Pager(pager.c)는 bp에 없었다 — Moveto 안쪽에서 지나감(55장으로 연결).");
}

// ---------- S55 회수 ② (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 — 회수", type: "T6", title: "회수 ② — 스택에 안 보이는 계층은?", n: 62, total: T, weekLabel: WK });
  layerStack(p, s, { y0: 1.75, hl: [0, 4, 5, 6, 7], sql: false });
  card(p, s, { x: MAR, y: 6.1, w: 12.33, h: 0.82, fill: C.accentSoft, title: "② Tokenizer · ③ Parser · ④ CodeGen — 독립 프레임이 없다: sqlite3RunParser 하나의 루프 안(·인라인)으로 사라진다", tY: 6.27, ts: 12.5 });
  s.addNotes("bp RunParser에서 4·5·6주 파일들이 스택에 안 보이는 이유 — Lemon 파서 인라인(getToken)·코드생성은 파서 액션 직행.");
}

// ---------- S56 T5 템플릿 확립 선언
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 — 템플릿", type: "T2", title: "T5 템플릿 확립 — 앞으로 14주의 추적 표준", n: 63, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "좌: 호출 스택", desc: "밖→안 순서 · 현재 함수 파랑 강조 — 오늘 8~29장이 22장 연속 사용" },
    { lead: "우: 코드 발죽", desc: "헤더 = 파일 : 함수 · v3.54.1 — 최대 15줄, 하이라이트 최대 3줄" },
    { lead: "하단: 한 줄 메모", desc: "그 장의 통찰 한 문장 — 발죽은 원문 그대로만 (지어내지 않는다)" },
  ], { rowH: 1.3 });
  band(p, s, "4주부터는 이 틀에 새 함수만 갈아끼운다 — 틀 자체는 더 안 배운다", { y: 5.75 });
  s.addNotes("규격 재공개. 독자가 틀을 알므로 이후 추적 슬라이드 해석 부담이 줄어든다.");
}

// ---------- S57 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 64, total: T, weekLabel: WK });
  const stmts = [
    ["prepare = 컴파일", "SQL 텍스트 → aOp[10] 바이트코드 — prepare_v2·LockAndPrepare·Prepare·RunParser"],
    ["step = 재진입 실행", "한 행씩 SQLITE_ROW/DONE — step·Step·VdbeExec, 스키마가 바뀌면 다시 컴파일"],
    ["스택 깊이 = 계층 깊이", "main → … → unixRead — bt 한 장에 아키텍처 전체가 세로로 선다"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 2 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 각각 13장·25장·47장이 근거 슬라이드.");
}

// ---------- S58 경로 암기 카드 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "경로 암기 카드 — 함수 이름 7개", n: 65, total: T, weekLabel: WK });
  const names = [
    ["prepare_v2", "prepare.c : 958행"],
    ["LockAndPrepare", "prepare.c : 857행"],
    ["sqlite3Prepare", "prepare.c : 703행"],
    ["RunParser", "tokenize.c : 600행"],
    ["VdbeExec", "vdbe.c : 903행"],
    ["column_text", "vdbeapi.c : 1483행"],
    ["finalize", "vdbeapi.c : 105행"],
  ];
  names.forEach((nm, i) => {
    const x = MAR + (i % 4) * 3.12, y = 1.85 + Math.floor(i / 4) * 1.85;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 1.6, rectRadius: 0.08, fill: { color: i === 4 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: x + 0.2, y: y + 0.14, w: 0.6, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.primMid, margin: 0 });
    s.addText(nm[0], { x: x + 0.2, y: y + 0.62, w: 2.55, h: 0.42, fontFace: MONO, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(nm[1], { x: x + 0.2, y: y + 1.08, w: 2.55, h: 0.32, fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
    if (i < 6 && i % 4 < 3) arrow(p, s, x + 2.96, y + 0.8, x + 3.11, y + 0.8, { width: 1.75 });
  });
  band(p, s, "prepare~finalize 7단계 — 다음 주 시연 전 퀴즈 범위", { y: 5.75 });
  s.addNotes("순서까지 외우기 — 카드 순서 = 호출 순서. 4번→5번 사이가 코드 생성(6주).");
}

// ---------- S59 전체 경로 그림 재생 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "전체 경로 재생 — 4장 그림에 이름을 채운 판", n: 66, total: T, weekLabel: WK });
  const flow = [
    ["셀", "main → process_input →\nrunOneSqlLine → shell_exec", "shell.c.in"],
    ["prepare", "prepare_v2 → LockAndPrepare\n→ Prepare → RunParser", "prepare.c · tokenize.c"],
    ["step", "step → Step → VdbeExec\n(aOp[10] 해석)", "vdbeapi.c · vdbe.c"],
    ["column", "column_text → columnMem\n→ r[2] 반환", "vdbeapi.c"],
    ["finalize", "finalize → VdbeReset\n→ VdbeDelete", "vdbeapi.c · vdbeaux.c"],
  ];
  const bw = 2.3, gap = 0.28, y0 = 1.95, fh = 2.35;
  flow.forEach((f2, i) => {
    const x = MAR + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.09, fill: { color: i === 1 ? C.prim : C.tint }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.15, y: y0 + 0.14, w: bw - 0.3, h: 0.4, fontFace: F, fontSize: 15.5, bold: true, color: i === 1 ? C.white : C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.15, y: y0 + 0.6, w: bw - 0.3, h: 1.15, fontFace: MONO, fontSize: 9.5, bold: true, color: i === 1 ? "C9DCEC" : C.text, margin: 0, lineSpacingMultiple: 1.15 });
    s.addText(f2[2], { x: x + 0.15, y: y0 + 1.85, w: bw - 0.3, h: 0.42, fontFace: MONO, fontSize: 9, color: i === 1 ? "AFC6DA" : C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.02, y0 + fh / 2, x + bw + gap - 0.02, y0 + fh / 2, { width: 2.5 });
  });
  card(p, s, { x: MAR, y: 4.7, w: 12.33, h: 1.05, fill: C.accentSoft, title: "아래쪽 예고도 함께: SeekRowid → BtreeTableMoveto → PagerGet → unixRead (43장)", tY: 4.95, ts: 15 });
  s.addNotes("4장 기준 그림 2호의 '이름 채운 판' — 시험 직전 요약으로 쓰는 그림.");
}

// ---------- S60 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 토크나이저: 텍스트가 토큰이 되는 순간", n: 67, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "위에서 아래로 한 칸", desc: "오늘 루프의 왼쪽 절반 — sqlite3GetToken(tokenize.c:273행)의 내부" },
    { lead: "궁금증 목록", desc: "공백·주석은 왜 토큰이 아닌가 · TK_ILLEGAL 판정 · keywordhash.h는 어디서 왔나" },
    { lead: "교재", desc: "오늘 17~18장 발죽을 다시 펴고 시작 — 같은 코드, 깊이만 다르게" },
  ], { rowH: 1.2 });
  band(p, s, "\"지난주 지도 → 오늘 경로 → 다음주 첫 계층\" — 같은 쿼리가 계속 내려간다", { y: 5.7 });
  s.addNotes("4주 예고. 예습: 오늘 17~18장 재독 5분.");
}

// ---------- S61 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — prepare.c · vdbeapi.c · shell.c", n: 68, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "src/prepare.c", desc: "958→857→703→800행 — 오늘 발죽 8장을 함수명으로 찾아가며 한 바퀴" },
    { lead: "src/vdbeapi.c", desc: "980·838·105·1483행 — step/column/finalize 최소 경로만" },
    { lead: "src/shell.c.in", desc: "main→process_input→runOneSqlLine 흐름(14161→14846행) — 15,069줄 중 딱 이 등굣길" },
  ], { rowH: 1.2 });
  band(p, s, "전부 \"함수명으로 찾기\" — 발죽 헤더(파일:함수)가 곧 색인", { y: 5.7 });
  s.addNotes("3파일 모두 오늘 등장인물만 — 라인 번호 의존 금지(2주 원칙).");
}

// ---------- S62 4~12주 예고 지도 (T1/T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 예고", type: "T1/T7", title: "오늘 경로 = 남은 12주 목차 — 9칸 지도", n: 69, total: T, weekLabel: WK });
  const cells = [
    ["셸·API", "오늘 완료", null, "완료"],
    ["prepare", "오늘 통과", null, "완료"],
    ["② 토크나이저", "4주", LAYERS[1], "다음 주"],
    ["③ 파서·Lemon", "5주", LAYERS[2], ""],
    ["④ 코드 생성", "6주", LAYERS[3], ""],
    ["⑤ VDBE", "7주", LAYERS[4], ""],
    ["⑥ B-Tree·포맷", "10주", LAYERS[5], ""],
    ["⑦ Pager·WAL", "11주", LAYERS[6], ""],
    ["⑧ VFS", "12주", LAYERS[7], ""],
  ];
  cells.forEach((c2, i) => {
    const x = MAR + (i % 3) * 4.16, y = 1.7 + Math.floor(i / 3) * 1.5;
    const fill = c2[2] ? c2[2].c : C.tint;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.98, h: 1.44, rectRadius: 0.08, fill: { color: fill }, shadow: shadow() });
    const dark = c2[2] ? !c2[2].darkTx : false;
    s.addText([
      { text: c2[0], options: { fontFace: F, fontSize: 15, bold: true, color: c2[2] ? (c2[2].darkTx ? "241D04" : "FFFFFF") : C.primDeep, breakLine: true } },
      { text: c2[1] + (c2[3] ? "  · " + c2[3] : ""), options: { fontFace: F, fontSize: 11.5, color: c2[2] ? (c2[2].darkTx ? "4A3B0A" : "EAF2FB") : C.muted } },
    ], { x: x + 0.25, y, w: 3.5, h: 1.44, valign: "middle", margin: 0 });
  });
  band(p, s, "매주 한 칸 — 오늘 지나간 길이 그대로 강의 편성이다", { y: 6.32 });
  s.addNotes("9칸 지도(기준 그림). 8·9·13~15주는 이 세로줄의 종합·변주.");
}

// ---------- S63 시연 스크립트 배포 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "시연 스크립트 배포 — week03.gdb", n: 70, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 3.6, size: 12.5,
    lines: [
      "# week03.gdb — 3주 시연: 스택 깊이 = 계층 깊이",
      "set pagination off",
      "break sqlite3_prepare_v2",
      "break sqlite3RunParser",
      "break sqlite3VdbeExec",
      "break sqlite3BtreeTableMoveto",
      "break unixRead",
      "commands",
      "  bt 8",
      "  continue",
      "end",
      "run",
    ],
  });
  card(p, s, { x: MAR, y: 5.55, w: 12.33, h: 1.0, fill: C.tint, title: "집에서 재현: gdb -x week03.gdb --args ./build/sqlite3 demo.db — 1주 -O0 -g 빌드 필수", tY: 5.8, ts: 15 });
  s.addNotes("학생 배포용 스크립트 전문. display 설정은 7주에 추가된다(큐시트).");
}

// ---------- S64 정리 퀴즈 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정리 퀴즈 — 다음 주 연결", n: 71, total: T, weekLabel: WK });
  s.addText("Q. OP_SeekRowid는\n어떤 함수를 부를까?", { x: MAR, y: 1.85, w: 9.5, h: 1.9, fontFace: F, fontSize: 38, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  rows3(p, s, [
    { lead: "힌트 ①", desc: "EXPLAIN 4행 — 커서 0번을 rowid=2로 옮기는 명령" },
    { lead: "힌트 ②", desc: "오늘 43장 미리보기 그림의 두 번째 상자" },
  ], { y: 4.0, rowH: 0.95 });
  card(p, s, { x: 8.7, y: 1.85, w: 4.13, h: 2.6, fill: C.accentSoft, title: "정답은 10주", body: "sqlite3BtreeTableMoveto\n(vdbe.c:5685행)\n— 어떻게 찾는지가\n10주의 내용", tY: 2.05, ts: 14.5 });
  band(p, s, "이런 문제가 매주 한 개 — 오늘 배운 이름으로 풀린다", { y: 6.1 });
  s.addNotes("구두 퀴즈. '어디로 갈지'는 오늘 답, '어떻게'가 각 주차의 몫.");
}

// ---------- S65 기대 수준 안내 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "기대 수준 안내 — 이름과 순서가 오늘의 목표", n: 72, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "오늘: 이름과 순서", desc: "함수 7개 + 아래 4개 · 호출 방향 — 지금 100%면 성공" },
    { lead: "이해는 4주부터", desc: "GetToken 내부 → 파서 규칙 → 코드 생성 — 한 칸씩 깊이" },
    { lead: "안 외워도 되는 것", desc: "p1~p5 세부 의미·뮤텍스 규칙·qrf 내부 — 필요한 주차에 다시" },
  ], { rowH: 1.3 });
  band(p, s, "이미 아키텍처를 한 번 통과했다 — 다음 주부터는 통로가 아니라 방을 연다");
  s.addNotes("44장과 짝. 학습 부담 조정 슬라이드.");
}

// ---------- S66 목차 재강조 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "이번 주가 남은 12주의 목차다", n: 73, total: T, weekLabel: WK });
  const seq = [["prepare", "prepare.c"], ["토크나이저", "4주"], ["파서", "5주"], ["코드생성", "6주"], ["VDBE", "7주"], ["B-Tree", "10주"], ["Pager", "11주"], ["VFS", "12주"]];
  seq.forEach((q, i) => {
    const x = MAR + i * 1.55;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.3, w: 1.42, h: 1.15, rectRadius: 0.07, fill: { color: i === 0 ? C.prim : (LAYERS[Math.min(i, 7)].c) }, shadow: shadow() });
    s.addText([
      { text: q[0], options: { fontFace: F, fontSize: 11.5, bold: true, color: i === 0 ? C.white : "FFFFFF", breakLine: true } },
      { text: q[1], options: { fontFace: MONO, fontSize: 9, color: i === 0 ? "C9DCEC" : "F2F6FB" } },
    ], { x: x + 0.1, y: 2.3, w: 1.22, h: 1.15, align: "center", valign: "middle", margin: 0 });
    if (i < 7) arrow(p, s, x + 1.43, 2.87, x + 1.54, 2.87, { width: 1.5 });
  });
  s.addText("오늘 걷는 순서 = 앞으로 배치하는 순서", { x: MAR, y: 1.8, w: 12.33, h: 0.35, align: "center", fontFace: F, fontSize: 14, bold: true, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 4.1, w: 12.33, h: 1.6, fill: C.tint, title: "62장의 9칸 지도를 축소한 판 — 강의 안내장의 목차와 같은 그림", tY: 4.35, ts: 15 });
  band(p, s, "\"목차를 먼저 걷고, 방을 나중에 연다\" — 15주 강의 설계의 핵심", { y: 6.1 });
  s.addNotes("62장 축소 재생. 강의 realign 시 이 장으로 요약.");
}

// ---------- S67 질의 시간 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 시간 — 추적 속도 조정", n: 74, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 12.33, h: 1.15, fill: C.tint, title: "어디가 제일 빨랐나? — 다음 주 속도를 여기서 맞춘다", ts: 17, tY: 2.0 });
  rows3(p, s, [
    { lead: "셀 구간 (7~11장)", desc: "API 사용자 관점 — 이미 아는 내용과 겹쳤나?" },
    { lead: "prepare 구간 (12~23장)", desc: "처음 보는 이름이 가장 많은 구간 — 여기서 느리면 정상" },
    { lead: "step·EXPLAIN 구간 (24~42장)", desc: "표가 있어 상대적으로 읽기 쉬웠을 것 — 7주의 예습 효과" },
  ], { y: 3.2, rowH: 1.0 });
  band(p, s, "익명 투표: 가장 어두웠던 구간 1개 — 다음 주 첫 10분에 재설명", { y: 6.35 });
  s.addNotes("속도 피드백 수집 — 4주 도입부 재료.");
}

// ---------- S68 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T1/T7", title: "길을 걸었다 — 이제 방을 연다", n: 75, total: T, weekLabel: WK });
  s.addText("다음 주 — 토크나이저: 텍스트가 토큰이 되는 순간", { x: MAR, y: 1.9, w: 11, h: 0.45, fontFace: F, fontSize: 19, bold: true, color: C.white, margin: 0 });
  s.addText("· 함수 이름 7개 — 암기 카드(58장) 범위\n· EXPLAIN 표 — 손으로 한 번 다시 그려보기\n· week03.gdb — 집에서 bt 8 재현", { x: MAR, y: 2.55, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("3 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("다음 주 표지 예고로 마무리 — 오늘의 산출물 2개(EXPLAIN 표·함수 5개)는 다음 주부터 자산.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week03_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 68 slides"));
