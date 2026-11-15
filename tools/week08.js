// week08_sqlite_3.54.1.pptx — 8주: 중간 정리와 첫 변경: SQL 함수 추가 (62장)
// 발죽·숫자는 전부 version-3.54.1 실측 (upstream/ 트리, 읽기전용)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "8주 — 중간 정리와 첫 변경: SQL 함수 추가";
const T = 68, WK = "8주/15";

// 공통 미니 박스 헬퍼 (이 파일 안에서만)
function box(p, s, x, y, w, h, txt, fill, { mono = true, fs = 12.5, tc = null, bold = true } = {}) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: fill }, shadow: shadow() });
  s.addText(txt, { x, y, w, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold, color: tc ? tc : (fill === C.prim || fill === C.primDeep ? C.white : C.primDeep), margin: 0 });
}
function lab(p, s, x, y, t, { w = 1.6, align = "center", fs = 10, color = C.accentText, mono = true } = {}) {
  s.addText(t, { x, y, w, h: 0.28, align, fontFace: mono ? MONO : F, fontSize: fs, bold: true, color, margin: 0 });
}

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("8주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("중간 정리와 첫 변경 —\nSQL 함수 추가", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("4~7주를 한 그림으로 다시 보고,  이 구조가 열어 둔 확장점을 함수 추가로 확인한다", { x: MAR, y: 4.45, w: 11.2, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: VDBE — opcode 완전 대응 그림 · 오늘의 시연: 변경 3호 hello()", { x: MAR, y: 5.02, w: 10, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("Ⅱ구간(위→아래) 마지막 주. 시연 비중이 크다 — 변경 3호 hello() 등록부터 호출·에러까지.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 통합과 확장", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 8, {
    note: "Ⅱ 위→아래로(끝) — 8/15주 · 담당 계층 ④ CodeGen(func.c) ● + ⑤ ◐ · 시연 12장 + 터미널 20분(변경 3호)",
    agenda: ["4~7주 통합", "중간고사", "확장점", "등록부", "호출 경로", "시연 3호", "정리·전환"],
    inherit: "지난주가 넘겨준 것: opcode 완전 대응 그림 · 이번 주가 넘길 것: 4~7주 통합 그림, 중간고사 범위",
  });
  s.addNotes("8주 칩 주황색. Ⅱ구간의 마지막 — 다음 주부터 방향이 반전된다.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "배운 파이프라인에 함수 하나를 끼워 넣는다 — 가장 쉬운 변경이 확장점을 증명한다", beats: [["한 그림으로","4~7주 = 토큰→트리→명령어→실행"],["등록부","aBuiltinFunc[]와 FUNCTION() 매크로"],["호출 경로","TK_FUNCTION이 xSFunc까지 오는 4계층"],["시연 3호","hello() 9줄 — 계층은 그대로"],["반전","다음 주부터 아래에서 위로"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 4~7주, 한 그림으로 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 5, title: '4~7주, 한 그림으로', bridge: 'VDBE까지 위 계층이 끝났다', q: '지금까지의 여정을 한 장으로 되짚으면?', n: 4, total: T, weekLabel: WK });
}

// ---------- S3 3주의 그림으로 시작 (T4+T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 4~7주", type: "T2", title: "3주의 그림으로 시작 — 쿼리 하나의 일生 재생", n: 5, total: T, weekLabel: WK });
  box(p, s, 2.6, 1.5, 8.1, 0.62, "SELECT b FROM t WHERE a = 2;", C.primDeep, { fs: 14 });
  s.addText("SQL 텍스트 한 줄 (15주 고정 예시)", { x: 2.6, y: 1.18, w: 8.1, h: 0.28, align: "center", fontFace: F, fontSize: 10.5, bold: true, color: C.muted, margin: 0 });
  const api = [["open_v2", "연결", "2주"], ["prepare_v2", "컴파일", "3주"], ["step", "한 줄", "3주"], ["column", "읽기", "3주"], ["finalize", "해제", "3주"]];
  const bw = 2.1, gap = 0.28, y0 = 2.42;
  api.forEach((a, i) => {
    const x = MAR + 0.55 + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: 0.92, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(a[0], { x: x + 0.08, y: y0 + 0.1, w: bw - 0.16, h: 0.36, align: "center", fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(`${a[1]} · ${a[2]}`, { x: x + 0.08, y: y0 + 0.5, w: bw - 0.16, h: 0.32, align: "center", fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.03, y0 + 0.46, x + bw + gap - 0.03, y0 + 0.46, { width: 2 });
  });
  arrow(p, s, 4.3, 3.44, 4.3, 3.78, { width: 2.5 });
  s.addText("prepare 안쪽에서 벌어지는 4단 변환 (4~7주)", { x: 4.5, y: 3.44, w: 7.3, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.accentText, margin: 0 });
  const stg = [["① 토큰 배열", "4주"], ["② Select·Expr 트리", "5주"], ["③ 이름 해석", "6주"], ["④ 명령어 생성", "6주"], ["⑤ 실행", "7주"]];
  stg.forEach((t, i) => {
    const x = MAR + 0.55 + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.82, w: bw, h: 0.7, rectRadius: 0.07, fill: { color: C.tint } });
    s.addText(t[0], { x: x + 0.06, y: 3.82, w: bw - 0.12, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.06, y: 4.24, w: bw - 0.12, h: 0.24, align: "center", fontFace: F, fontSize: 9.5, color: C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.03, 4.17, x + bw + gap - 0.03, 4.17, { width: 1.75, color: C.primMid });
  });
  rows3(p, s, [
    { lead: "3주에 걸어본 길을 이제 문법·구조로 다시 읽는다", desc: "4~8장: 단계별 한 장씩 — 9장에서 네 단계를 한 그림으로 합친다" },
    { lead: "오늘의 질문은 단 하나", desc: "이 파이프라인은 새 함수 hello()에게도 그대로 열려 있는가" },
  ], { y: 4.95, rowH: 0.82 });
  band(p, s, "재생 → 통합 → 확장 — 오늘의 3막 구성", { y: 6.6 });
  s.addNotes("3주 기준 그림 2호의 라벨 확장판. 4단계 칩 색은 각 주차 계층색과 같은 맥락.");
}

// ---------- S4 단계 ① 토큰 배열 (4주)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 단계별 재생", type: "T4", title: "단계 ① 토큰 배열 — 문자열이 토큰으로 (4주)", n: 6, total: T, weekLabel: WK });
  s.addText("SELECT b FROM t WHERE a = 2 ;", { x: MAR, y: 1.62, w: 8.0, h: 0.4, fontFace: MONO, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  const toks = [["SELECT", "TK_SELECT"], ["b", "TK_ID"], ["FROM", "TK_FROM"], ["t", "TK_ID"], ["WHERE", "TK_WHERE"], ["a", "TK_ID"], ["=", "TK_EQ"], ["2", "TK_INTEGER"]];
  const tw = 1.32, tg = 0.12, y0 = 2.2;
  toks.forEach((t, i) => {
    const x = MAR + i * (tw + tg);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: tw, h: 0.88, rectRadius: 0.06, fill: { color: i % 2 ? C.tint2 : C.tint }, line: { color: C.line, width: 1 } });
    s.addText(t[0], { x, y: y0 + 0.08, w: tw, h: 0.4, align: "center", fontFace: MONO, fontSize: 12, bold: true, color: C.text, margin: 0 });
    s.addText(t[1], { x, y: y0 + 0.5, w: tw, h: 0.3, align: "center", fontFace: MONO, fontSize: 9, color: C.prim, margin: 0 });
  });
  arrow(p, s, 0.5, 2.02, 0.5, 2.16, { width: 1.5 });
  card(p, s, { x: MAR, y: 3.45, w: 6.0, h: 1.5, fill: C.tint, title: "sqlite3GetToken (tokenize.c)", body: "문자 분류 CC_* → 토큰 종류·길이 반환\n키워드는 keywordhash.h 완전 해시로 식별", tY: 3.65, ts: 14.5 });
  card(p, s, { x: 6.8, y: 3.45, w: 6.03, h: 1.5, fill: C.tint2, title: "산출물 — Token 배열", body: "z(시작 포인터) · n(길이) · type(TK_*)\n파서(Lemon)에 하나씩 공급", tY: 3.65, ts: 14.5 });
  rows3(p, s, [
    { lead: "4주의 교훈", desc: "토큰은 '분류'일 뿐 의미가 없다 — hello도 이 단계에선 TK_ID 하나 (변경 1호와 비교)" },
  ], { y: 5.2, rowH: 0.8 });
  band(p, s, "8계층 중 ② Tokenizer — 600줄짜리, 정독 가능한 첫 파일", { y: 6.15 });
  s.addNotes("토큰 칩 8개: SELECT·b·FROM·t·WHERE·a·=·2. hello('world')도 파서에 도착하기 전까지는 그저 ID 토큰.");
}

// ---------- S5 단계 ② Select 트리 (5주)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 단계별 재생", type: "T4", title: "단계 ② Select 트리 — 토큰이 나무로 (5주)", n: 7, total: T, weekLabel: WK });
  box(p, s, 4.7, 1.62, 3.9, 0.66, "Select", C.primDeep, { mono: false, fs: 15 });
  const leaf = (x, y, t, w = 2.6) => box(p, s, x, y, w, 0.56, t, C.tint, { fs: 11 });
  leaf(0.7, 2.6, "pEList: Expr(TK_COLUMN b)");
  leaf(3.75, 2.6, "pSrc: SrcList t");
  leaf(6.8, 2.6, "pWhere: Expr(TK_EQ)", 3.0);
  arrow(p, s, 5.4, 2.28, 2.0, 2.56, { width: 1.75 });
  arrow(p, s, 6.0, 2.28, 5.05, 2.56, { width: 1.75 });
  arrow(p, s, 6.9, 2.28, 8.3, 2.56, { width: 1.75 });
  leaf(6.0, 3.55, "Expr(TK_COLUMN a)  iTable·iColumn", 3.6);
  leaf(9.8, 3.55, "Expr(TK_INTEGER 2)", 2.8);
  arrow(p, s, 7.6, 3.16, 7.8, 3.51, { width: 1.75 });
  arrow(p, s, 8.8, 3.16, 11.2, 3.51, { width: 1.75 });
  card(p, s, { x: MAR, y: 4.45, w: 6.0, h: 1.5, fill: C.tint2, title: "parse.y → parse.c (Lemon 생성)", body: "규칙 하나하나가 C 함수 호출\n식(expr) 규칙이 Expr 노드를 찍어낸다", tY: 4.65, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.45, w: 6.03, h: 1.5, fill: C.tint, title: "hello('world')도 같은 규칙", body: "idj(X) LP exprlist(Y) RP →\nExpr(TK_FUNCTION, u.zToken=\"hello\") — 27장", tY: 4.65, ts: 14.5 });
  band(p, s, "8계층 중 ③ Parser — 트리는 '문법'의 모양 그대로", { y: 6.2 });
  s.addNotes("5주 기준 트리의 축소판. 함수 호출도 결국 Expr 노드 하나 — 이 사실이 오늘의 출발점.");
}

// ---------- S6 단계 ③ 이름 해석 (6주)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 단계별 재생", type: "T4", title: "단계 ③ 이름 해석 — 이름이 좌표로 (6주)", n: 8, total: T, weekLabel: WK });
  box(p, s, 0.6, 1.75, 3.1, 0.8, "Expr(TK_ID \"a\")", C.tint, { fs: 12.5 });
  arrow(p, s, 3.7, 2.15, 4.35, 2.15, { width: 2.25 });
  box(p, s, 4.4, 1.75, 3.3, 0.8, "lookupName (resolve.c)", C.primDeep, { fs: 12 });
  arrow(p, s, 7.7, 2.15, 8.35, 2.15, { width: 2.25 });
  box(p, s, 8.4, 1.75, 4.4, 0.8, "aDb[0].pSchema → Table \"t\"", C.tint, { fs: 11.5 });
  codePanel(p, s, {
    y: 3.05, h: 1.9, size: 13,
    header: "해석 결과 — Expr에 새기는 좌표 (개념 발취)",
    lines: [
      "pExpr->op      = TK_COLUMN;   /* 이름이 칼럼임을 확정 */",
      "pExpr->iTable  = 커서 번호;    /* 어느 테이블의 */",
      "pExpr->iColumn = 칼럼 번호;    /* 몇 번째 칼럼인지 */",
    ],
    hl: [1, 2],
    note: "코드 생성기는 이제 이름을 다시 찾지 않는다 — 좌표만 따라간다",
  });
  rows3(p, s, [
    { lead: "함수 이름도 이 단계에서 확정", desc: "TK_FUNCTION Expr → sqlite3FindFunction → FuncDef 포인터 (28장에서 직접)" },
  ], { y: 5.35, rowH: 0.8 });
  band(p, s, "8계층 중 ④의 전반부 — resolve.c, 준비 단계에서 끝나는 일", { y: 6.25 });
  s.addNotes("6주 resolve 회상. 이 단계에서 'no such function'/'wrong number of arguments'가 결정된다 — 26장.");
}

// ---------- S7 단계 ④ 명령어 생성 (6주)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 단계별 재생", type: "T4", title: "단계 ④ 명령어 생성 — 트리가 배열로 (6주)", n: 9, total: T, weekLabel: WK });
  box(p, s, 0.6, 1.8, 3.4, 0.85, "Select·Expr 트리", C.tint, { fs: 13 });
  arrow(p, s, 4.0, 2.22, 4.65, 2.22, { width: 2.5 });
  box(p, s, 4.7, 1.8, 3.6, 0.85, "sqlite3VdbeAddOp3(v, …)", C.primDeep, { fs: 11.5 });
  arrow(p, s, 8.3, 2.22, 8.95, 2.22, { width: 2.5 });
  box(p, s, 9.0, 1.8, 3.7, 0.85, "Vdbe.aOp[] — 명령어 배열", C.tint, { fs: 11.5 });
  const ops = [["3 Integer r[1]=2"], ["4 SeekRowid r[1]"], ["5 Column r[2]=b"], ["6 ResultRow r[2]"]];
  ops.forEach((o, i) => {
    const x = 1.3 + i * 2.85;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.15, w: 2.65, h: 0.62, rectRadius: 0.06, fill: { color: C.codeBg } });
    s.addText(o[0], { x: x + 0.12, y: 3.15, w: 2.45, h: 0.62, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.codeHl, margin: 0 });
  });
  s.addText("점프 명령어의 p2는 '라벨' — 나중에 주소로 다시 풀린다 (sqlite3VdbeResolveLabel)", { x: 1.3, y: 3.95, w: 11.0, h: 0.32, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 4.55, w: 6.0, h: 1.45, fill: C.tint2, title: "만들어지는 순서는 트리 순회 순서", body: "sqlite3Select → WhereBegin →\nExprCodeTarget … 후필(FinishCoding)", tY: 4.75, ts: 14 });
  card(p, s, { x: 6.8, y: 4.55, w: 6.03, h: 1.45, fill: C.tint, title: "함수 호출도 AddOp로", body: "OP_Function 한 개 + 인자 레지스터 —\n29장에서 sqlite3VdbeAddFunctionCall", tY: 4.75, ts: 14 });
  band(p, s, "8계층 중 ④의 후반부 — build.c·select.c·expr.c·where.c가 공동 작업", { y: 6.25 });
  s.addNotes("aOp 슬롯 4개는 8장 EXPLAIN 표의 addr 3~6과 같은 줄들.");
}

// ---------- S8 단계 ⑤ 실행 (7주) — EXPLAIN 실측 표
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 단계별 재생", type: "T3", title: "단계 ⑤ 실행 — EXPLAIN 표 재생 (7주 교재)", n: 10, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.62, colW: [0.9, 2.0, 0.7, 0.7, 0.7, 2.2, 5.13], fs: 10, rowH: 0.335,
    head: ["addr", "opcode", "p1", "p2", "p3", "p4", "comment"],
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
      ["9", "TableLock", "0", "2", "0", "t", "iDb=0 root=2 write=0"],
      ["10", "Goto", "0", "1", "0", "", ""],
    ],
    hlRow: 4,
  });
  s.addText("실측 재실행: upstream/build/sqlite3 wk08.db \"EXPLAIN SELECT b FROM t WHERE a=2;\" — 3주 EXPLAIN 표와 동일 (EXPLAIN COMMENTS 빌드)", { x: MAR, y: 6.05, w: 12.33, h: 0.3, fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
  band(p, s, "한 줄이 case 하나 — vdbe.c의 switch와 1:1 대응이 7주의 학습법이었다", { y: 6.45 });
  s.addNotes("오늘 아침 재실행한 실측 출력 그대로 11줄. SeekRowid 행 강조 — 3주와 같은 하이라이트.");
}

// ---------- S9 4단 변환 통합 그림 (T4 기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리", type: "T4", title: "4단 변환 통합 그림 — 남은 7주의 뼈대", n: 11, total: T, weekLabel: WK });
  const cols = [
    ["SQL 텍스트", "SELECT b FROM t\nWHERE a = 2;", "—", "입력"],
    ["① 토큰 배열", "SELECT · b · FROM · t\nWHERE · a · = · 2", "sqlite3GetToken\ntokenize.c", "② Tokenizer"],
    ["② 트리", "Select(pEList·pSrc·pWhere)\nExpr(TK_EQ · TK_FUNCTION)", "sqlite3RunParser\nparse.y → parse.c", "③ Parser"],
    ["③ 명령어 배열", "aOp[] 11줄\nInteger→SeekRowid→…", "AddOp3 · resolve\nexpr.c · select.c", "④ CodeGen"],
    ["④ 실행", "커서 · 레지스터 aMem[]\n파일 한 조각", "sqlite3VdbeExec\nvdbe.c", "⑤ VDBE"],
  ];
  const bw = 2.25, gap = 0.27, y0 = 1.35, bh = 3.6;
  cols.forEach((c2, i) => {
    const x = MAR + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: i === 4 ? C.tint : C.tint2 }, line: { color: i === 0 ? C.line : LAYERS[i].c, width: i === 0 ? 1 : 1.75 }, shadow: shadow() });
    s.addText(c2[0], { x: x + 0.14, y: y0 + 0.14, w: bw - 0.28, h: 0.4, fontFace: F, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(c2[1], { x: x + 0.14, y: y0 + 0.62, w: bw - 0.28, h: 1.3, fontFace: MONO, fontSize: 9.5, color: C.text, margin: 0, lineSpacingMultiple: 1.2 });
    s.addText(c2[2], { x: x + 0.14, y: y0 + 2.05, w: bw - 0.28, h: 0.8, fontFace: MONO, fontSize: 9.5, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.2 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.14, y: y0 + bh - 0.66, w: bw - 0.28, h: 0.44, rectRadius: 0.05, fill: { color: i === 0 ? C.tint : LAYERS[i].c } });
    s.addText(c2[3], { x: x + 0.14, y: y0 + bh - 0.66, w: bw - 0.28, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: i === 0 ? C.primDeep : (LAYERS[i].darkTx ? "241D04" : "FFFFFF"), margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.02, y0 + bh / 2, x + bw + gap - 0.02, y0 + bh / 2, { width: 3 });
  });
  rows3(p, s, [
    { lead: "이 한 장이 기준 그림", desc: "9주·15주에 라벨만 바꿔 재등장 — 중간고사 단골" },
    { lead: "오늘의 확장점은 어느 칸인가", desc: "② Expr → ③ OP_Function → ④ xSFunc — 칸은 새로 만들지 않는다" },
  ], { y: 5.15, rowH: 0.85 });
  s.addText("텍스트 → 토큰 → 트리 → 명령어 → 실행: 앞 4단은 준비, 마지막 1단이 실행", { x: MAR, y: 6.8, w: 12.33, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  s.addNotes("제작 메모: '통합 그림(9장)은 15주의 뼈대' — 각 칸 하단 칩은 계층명·주차 색과 동일.");
}

// ---------- S10 함수 카드 ① (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 카드", type: "T3", title: "함수 카드 ① — 위 계층: 단계 × 함수 × 파일", n: 12, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.75, colW: [2.6, 5.13, 3.3, 1.3], fs: 12, rowH: 0.62,
    head: ["단계", "핵심 함수", "파일", "주차"],
    rows: [
      ["접수·컴파일", "sqlite3_prepare_v2 → sqlite3Prepare", "prepare.c", "3주"],
      ["① 토큰화", "sqlite3GetToken", "tokenize.c · keywordhash.h", "4주"],
      ["② 파싱", "sqlite3RunParser · sqlite3ExprFunction", "parse.c (parse.y → Lemon)", "5주"],
      ["③ 이름 해석", "lookupName · sqlite3ResolveExprNames", "resolve.c", "6주"],
      ["④ 코드 생성", "sqlite3VdbeAddOp3 · sqlite3ExprCodeTarget", "build.c · expr.c · select.c", "6주"],
      ["⑤ 실행", "sqlite3VdbeExec", "vdbe.c", "7주"],
    ],
  });
  band(p, s, "6행 전부 이번 범위(중간고사 1~7주) — 아래 계층은 다음 장에서 예고", { y: 6.0 });
  s.addNotes("중간고사 범위의 '함수 이름 세계' 한 장. 호출 경로 그리기 문제의 채점 기준표.");
}

// ---------- S11 함수 카드 ② (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 카드", type: "T3", title: "함수 카드 ② — 아래 계층 예고 포함 15주판", n: 13, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.68, colW: [3.1, 5.03, 2.9, 1.3], fs: 11.5, rowH: 0.48,
    head: ["계층 · 주제", "진입 함수", "파일", "주차"],
    rows: [
      ["①~⑤ 위 계층", "(10장의 6행)", "—", "2~8주"],
      ["④ 플래너", "sqlite3WhereBegin", "where.c · wherecode.c", "9주"],
      ["⑥ B-Tree", "sqlite3BtreeTableMoveto", "btree.c", "10주"],
      ["⑦ Pager", "sqlite3PagerGet", "pager.c · wal.c", "11주"],
      ["⑧ VFS", "unixRead (xRead)", "os_unix.c", "12주"],
      ["엽: vtab·FTS5·JSON", "sqlite3VtabCreate / fts5 / json", "vtab.c · fts5.c · json.c", "13주"],
      ["엽: 테스트·커밋", "speedtest1 · mksqlite3c.tcl", "test/ · tool/", "14주"],
      ["종합", "(4단 변환 그림 완주)", "—", "15주"],
    ],
  });
  band(p, s, "아래 3행의 함수명은 '이름만' — 9주부터 하나씩 주인공이 된다", { y: 6.15 });
  s.addNotes("15주 전체 지도판. 오늘 시점에서 이름만 외운다 — 방법론 4단계의 '지도'.");
}

// ---------- S12 자료구조 카드 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 카드", type: "T3", title: "자료구조 카드 — 4~7주의 6가지 어휘", n: 14, total: T, weekLabel: WK });
  const ds = [
    ["Token", "z · n · type(TK_*)", "tokenize.c", "4주"],
    ["Expr", "op(TK_*) · pLeft·pRight · u", "sqliteInt.h", "5주"],
    ["Select", "pEList · pSrc · pWhere · op", "sqliteInt.h", "5주"],
    ["Vdbe", "aOp[] · aMem[] · apCsr[] · pc", "vdbeInt.h", "7주"],
    ["VdbeOp", "opcode · p1~p3 · p4 · p5", "vdbeInt.h", "6·7주"],
    ["Mem", "u(공용체) · flags · enc", "vdbeInt.h", "7주"],
  ];
  ds.forEach((d, i) => {
    const x = MAR + (i % 3) * 4.19, y = 1.78 + Math.floor(i / 3) * 1.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.98, h: 1.75, rectRadius: 0.08, fill: { color: i % 2 ? C.tint2 : C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(d[0], { x: x + 0.22, y: y + 0.16, w: 2.6, h: 0.42, fontFace: MONO, fontSize: 15.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(d[3], { x: x + 2.9, y: y + 0.2, w: 0.9, h: 0.34, align: "right", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
    s.addText(d[1], { x: x + 0.22, y: y + 0.68, w: 3.55, h: 0.62, fontFace: MONO, fontSize: 10.5, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
    s.addText(d[2], { x: x + 0.22, y: y + 1.36, w: 3.55, h: 0.3, fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
  });
  band(p, s, "필드 5개 규칙으로 매주 조금씩 — 지금은 이 6개 이름이 전부", { y: 5.95 });
  s.addNotes("2주 구조체 6종과 다른 세트(파이프라인 중심). FuncDef는 21장에서 7번째로 추가된다.");
}

// ---------- S13 중간고사 범위 안내 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 중간고사", type: "T2", title: "중간고사 범위 안내 — 1~7주", n: 15, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "범위: 1주부터 7주까지", desc: "방법론·빌드 · 지도(8계층·API) · 쿼리 하나의 일生 · 토크나이저 · 파서·Lemon · 코드 생성 · VDBE" },
    { lead: "오늘(8주) 내용은 가점·이해 보조", desc: "통합 그림(9장)과 함수 카드(10~12장)는 범위를 정리하는 도구로 쓴다" },
    { lead: "문제 유형 예시 3가지", desc: "EXPLAIN 표 읽기 · 호출 경로 그리기 · 발죽 코드에서 빈칸 찾기 (구조체 필드 쓰기 아님)" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.35, w: 12.33, h: 1.0, fill: C.accentSoft, title: "시험 도구: A4 1장 자유 형식 요약지 허용 — 직접 쓴 카드가 최고의 학습", tY: 5.6, ts: 15 });
  s.addNotes("범위 확정 발표. 8주 자체는 출제 범위가 아니라는 점 명확히.");
}

// ---------- S14 중간고사 준비 전략 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리 · 중간고사", type: "T2", title: "준비 전략 — 실전형 3가지", n: 16, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "EXPLAIN 읽기 훈련", desc: "8장 표를 소리 내어 읽기: 'addr 4, SeekRowid, 커서 0, 인티저 키 r[1]로 이동' — 줄줄 읽히면 준비 끝" },
    { lead: "호출 경로 그리기", desc: "31장 그림을 빈 종이에 재현 — sqlite3RunParser → resolve → AddOp → VdbeExec 순서가 살아 있으면 통과" },
    { lead: "자료구조 카드 암기", desc: "12장의 6가지 + FuncDef 필드 5개(21장) — 이름과 하는 일만, 타입까지는 필요 없음" },
  ], { rowH: 1.15 });
  band(p, s, "세 전략 전부 '오늘 아침에 만든 자료'로 수행 가능 — 이것이 중간 정리 주인 이유", { y: 5.6 });
  s.addNotes("전략 3종 모두 오늘 덱의 자산으로 실행되도록 설계됨.");
}

// ---------- S15 남은 7주 지도 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "중간 정리", type: "T2", title: "남은 7주 지도 — Ⅲ 아래에서 위로, Ⅳ 엽과 종합", n: 17, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 6.0, h: 3.3, fill: C.tint, title: "Ⅲ 아래에서 위로 (9~12주)", ts: 16, tY: 1.95 });
  [["9주", "쿼리 플래너와 비용 모델 — where.c"], ["10주", "B-Tree와 파일 포맷 — btree.c"], ["11주", "Pager·WAL — pager.c"], ["12주", "VFS — os_unix.c"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, breakLine: true } },
      { text: r[1], options: { fontFace: F, fontSize: 11.5, color: C.muted } },
    ], { x: MAR + 0.3, y: 2.55 + i * 0.6, w: 5.5, h: 0.6, margin: 0 });
  });
  card(p, s, { x: 6.8, y: 1.75, w: 6.03, h: 3.3, fill: C.tint2, title: "Ⅳ 엽과 종합 (13~15주)", ts: 16, tY: 1.95 });
  [["13주", "vtab·FTS5·JSON — 확장점 3종"], ["14주", "테스트 철학·커밋 만들기"], ["15주", "종합 — 4단 그림 완주·일반화"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, breakLine: true } },
      { text: r[1], options: { fontFace: F, fontSize: 11.5, color: C.muted } },
    ], { x: 7.1, y: 2.55 + i * 0.6, w: 5.5, h: 0.6, margin: 0 });
  });
  s.addText("파일에서 시작해 플래너까지 올라온다 — 55~56장에서 왜 반전인지", { x: MAR, y: 5.3, w: 12.33, h: 0.32, fontFace: F, fontSize: 12.5, color: C.primDeep, margin: 0 });
  band(p, s, "오늘로 Ⅱ 완주 — 절반 지점에서 방향만 바꿀 뿐 같은 코드베이스", { y: 5.9 });
  s.addNotes("15주 로드맵의 2페이지. 강조: Ⅲ은 '왜 반전' 동기부터 (56장).");
}

// ---------- S16 오늘의 질문 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "오늘의 주제 · 확장점", type: "T2", title: "오늘의 질문", n: 18, total: T, weekLabel: WK });
  s.addText("\"이 구조는\n어디까지 열려 있나?\"", { x: MAR, y: 1.85, w: 9, h: 2.0, fontFace: F, fontSize: 40, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(p, s, [
    { lead: "abs()는 되는데 hello()는 안 된다", desc: "SELECT hello('world'); → Parse error: no such function: hello (오늘 아침 실측)" },
    { lead: "그런데 그 자리는 이미 뚫려 있다", desc: "등록부는 테이블이고, 호출 경로는 포인터로 연다 — 18장부터 확인" },
    { lead: "확장점 탐색의 순서", desc: "등록(어디에) → 해석(누가 찾나) → 실행(누가 부르나) → 변경(몇 줄인가)" },
  ], { y: 3.95, rowH: 0.85 });
  band(p, s, "1~7주가 배운 파이프라인 위에서 답한다 — 외우지 말고 구조로", { y: 6.55 });
  s.addNotes("실측 에러 메시지로 시작: stock 빌드에서 no such function: hello 확인됨.");
}

// ---------- S17 확장점이란 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "오늘의 주제 · 확장점", type: "T2", title: "확장점이란 — 코드 수정 없이 끼워 넣는 자리", n: 19, total: T, weekLabel: WK });
  const ext = [
    ["SQL 함수", "func.c 등록부 ·\ncreate_function", "오늘"],
    ["VFS", "os_unix.c 교체·추가\nsqlite3_vfs_register", "12주"],
    ["가상 테이블", "vtab.c 모듈\nsqlite3_create_module", "13주"],
    ["동적 적재", "load_extension\n공유 라이브러리", "13주"],
  ];
  ext.forEach((e, i) => {
    const x = MAR + i * 3.12, y = 1.85;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 2.0, rectRadius: 0.08, fill: { color: i === 0 ? C.tint : C.tint2 }, line: { color: i === 0 ? C.accent : C.line, width: i === 0 ? 2 : 1 }, shadow: shadow() });
    s.addText(e[0], { x: x + 0.2, y: y + 0.18, w: 2.55, h: 0.42, fontFace: F, fontSize: 15.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(e[1], { x: x + 0.2, y: y + 0.72, w: 2.55, h: 0.8, fontFace: MONO, fontSize: 10.5, color: C.text, margin: 0, lineSpacingMultiple: 1.2 });
    s.addText(e[2], { x: x + 0.2, y: y + 1.55, w: 2.55, h: 0.32, fontFace: F, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  });
  rows3(p, s, [
    { lead: "공통 패턴", desc: "등록(테이블/해시) + 계약(콜백 서명) + 호출 지점(이미 있는 파이프라인) — 오늘 함수로 원형 학습" },
  ], { y: 4.2, rowH: 0.8 });
  band(p, s, "4종 중 가장 얕고 자주 쓰는 것이 SQL 함수 — 첫 번째 문을 연다", { y: 5.2 });
  s.addNotes("확장점 4종 예고. 나머지 3종은 이름만 — 12·13주에서 각각 본무대.");
}

// ---------- S18 sqlite3RegisterBuiltinFunctions (T3+T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록부 · func.c", type: "T3", title: "sqlite3RegisterBuiltinFunctions — 등록 시점", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.15, size: 12.5,
    header: "src/func.c : 3368-3369행 · v3.54.1",
    lines: [
      "void sqlite3RegisterBuiltinFunctions(void){",
      "  static FuncDef aBuiltinFunc[] = {",
      "    ...  /* 등록 매크로 118행 — 19장 */",
      "  };",
      "  sqlite3InsertBuiltinFuncs(aBuiltinFunc,",
      "                            ArraySize(aBuiltinFunc));",
      "}",
    ],
    hl: [1, 4],
    note: "호출 시점은 sqlite3_initialize() — main.c:284행 (한 번만, 전역 테이블에)",
  });
  card(p, s, { x: MAR, y: 4.55, w: 6.0, h: 1.45, fill: C.tint, title: "2주 회상: openDatabase", body: "연결마다 sqlite3RegisterPerConnection\nBuiltinFunctions(main.c:3678) — 별개의 짝", tY: 4.75, ts: 13.5 });
  card(p, s, { x: 6.8, y: 4.55, w: 6.03, h: 1.45, fill: C.tint2, title: "두 개의 등록부", body: "전역 sqlite3BuiltinFunctions (내장, 읽기전용)\n+ 연결 db->aFunc (사용자 함수가 사는 곳)", tY: 4.75, ts: 13.5 });
  band(p, s, "abs·date·like…가 '원래 되는' 이유: 프로그램 시작 시 이 표가 이미 차 있다", { y: 6.2 });
  s.addNotes("main.c:284(전역)와 main.c:3678(연결별) 두 호출의 구분 — 22장 해시 그림의 두 지도.");
}

// ---------- S19 aBuiltinFunc[] 테이블 발취 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록부 · func.c", type: "T3", title: "aBuiltinFunc[] — 내장 함수 등록부 발취", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 3.55, size: 12,
    header: "src/func.c : aBuiltinFunc[] · v3.54.1 (3380행~ 발취)",
    lines: [
      "static FuncDef aBuiltinFunc[] = {",
      "/***** Regular functions *****/",
      "    FUNCTION(soundex,       1, 0, 0, soundexFunc      ),",
      "    SFUNCTION(load_extension, 1, 0, 0, loadExt        ),",
      "    DFUNCTION(sqlite_compileoption_used, 1, 0, 0, ... ),",
      "    FUNCTION(ltrim,         1, 1, 0, trimFunc         ),",
      "    FUNCTION(min,          -3, 0, 1, minmaxFunc       ),",
      "    FUNCTION(instr,         2, 0, 0, instrFunc        ),",
      "    FUNCTION(printf,       -1, 0, 0, printfFunc       ),",
      "    FUNCTION(abs,           1, 0, 0, absFunc          ),",
      "    FUNCTION(round,         1, 0, 0, roundFunc        ),",
      "    VFUNCTION(random,       0, 0, 0, randomFunc       ),",
      "    FUNCTION(substr,        2, 0, 0, substrFunc       ),",
      "  };",
    ],
    hl: [8],
    note: "줄 하나 = 함수 하나 — 코드가 아니라 '데이터'의 나열 (118행 실측)",
  });
  band(p, s, "매크로 접두사의 뜻: (없음)=결정적 · V=비결정적 · D=느긋한 변경 · S=직접 호출만", { y: 5.9 });
  s.addNotes("abs 행 강조 — 시연 ②에서 바로 아래에 hello 행이 추가된다. 118행은 등록 매크로 grep 실측.");
}

// ---------- S20 FUNCTION() 매크로 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록부 · func.c", type: "T3", title: "FUNCTION() 매크로 — 테이블 한 줄의 정체", n: 22, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.9, size: 12,
    header: "src/sqliteInt.h : 2169-2171행 · v3.54.1",
    lines: [
      "#define FUNCTION(zName, nArg, iArg, bNC, xFunc) \\",
      "  {nArg, SQLITE_FUNC_BUILTIN|\\",
      "   SQLITE_FUNC_CONSTANT|SQLITE_UTF8|(bNC*SQLITE_FUNC_NEEDCOLL), \\",
      "   SQLITE_INT_TO_PTR(iArg), 0, xFunc, 0, 0, 0, #zName, {0} }",
    ],
    hl: [3],
    note: "전개 결과는 FuncDef 초기화 리스트 — 매크로가 서명과 플래그를 강제한다",
  });
  const map = [["nArg", "인자 수 (-1=가변)"], ["flags", "BUILTIN|CONSTANT|UTF8…"], ["iArg", "pUserData로 저장"], ["xFunc", "xSFunc 슬롯으로"], ["#zName", "문자열 리터럴 \"abs\""]];
  map.forEach((m, i) => {
    const x = MAR + i * 2.5, y = 4.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.32, h: 1.0, rectRadius: 0.07, fill: { color: C.tint } });
    s.addText(m[0], { x: x + 0.12, y: y + 0.1, w: 2.1, h: 0.36, align: "center", fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(m[1], { x: x + 0.12, y: y + 0.48, w: 2.1, h: 0.44, align: "center", fontFace: F, fontSize: 9.5, color: C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + 2.33, y + 0.5, x + 2.5, y + 0.5, { width: 1.5 });
  });
  s.addText("FUNCTION(abs, 1, 0, 0, absFunc)  →  FuncDef 1개", { x: MAR, y: 5.45, w: 12.33, h: 0.35, align: "center", fontFace: MONO, fontSize: 13.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "시연 ②의 diff 한 줄이 만드는 것도 똑같은 초기화 리스트 — 21장에서 구조체 실물", { y: 6.0 });
  s.addNotes("5인자 서명 실측: zName, nArg, iArg, bNC, xFunc. bNC=NEEDCOLL 플래그(min/max 등).");
}

// ---------- S21 FuncDef 구조체 (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록부 · 자료구조", type: "T3", title: "FuncDef — 함수 하나의 명세 (필드 5개)", n: 23, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.6, size: 12,
    header: "src/sqliteInt.h : struct FuncDef · v3.54.1 (2007행~ 발취)",
    lines: [
      "struct FuncDef {",
      "  i16 nArg;          /* 인자 수. -1 = 무제한 */",
      "  u32 funcFlags;     /* SQLITE_FUNC_* 조합 */",
      "  void *pUserData;   /* 사용자 데이터 */",
      "  FuncDef *pNext;    /* 같은 이름, 다른 인자 수 */",
      "  void (*xSFunc)(sqlite3_context*,int,",
      "                 sqlite3_value**);  /* 함수|집계step */",
      "  void (*xFinalize)(sqlite3_context*);",
      "  ...  /* xValue · xInverse — 윈도우 */",
      "  const char *zName; /* SQL 함수 이름 */",
      "  union { FuncDef *pHash;     /* 해시 체인 */",
      "          FuncDestructor *pDestructor; } u;",
      "};",
    ],
    hl: [1, 2, 5, 9],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: C.tint, title: "오늘 볼 필드 5개", body: "nArg · funcFlags · xSFunc\nzName · u.pHash\n— hello가 채울 칸도 이 5개", tY: 1.9, ts: 14 });
  card(p, s, { x: 8.45, y: 3.55, w: 4.38, h: 1.75, fill: C.tint2, title: "xSFunc가 확장점 자체", body: "함수 포인터 1개 — 등록부의 어떤 행이든\n같은 서명으로 꽂힌다 (23장 absFunc)", tY: 3.75, ts: 14 });
  band(p, s, "스칼라는 xSFunc만, 집계는 xStep(xSFunc)+xFinalize — 다음 구조체가 곧 호출 계약", { y: 5.6 });
  s.addNotes("주석은 원문 뜻 유지 번역. xSFunc 서명이 곧 시연 ①의 helloFunc 서명.");
}

// ---------- S22 함수 해시 체인 그림 (T4 ➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록부 · 조회", type: "T4", title: "함수 해시 — 이름 23칸에서 찾기 (➕)", n: 24, total: T, weekLabel: WK });
  s.addText("SQLITE_FUNC_HASH(C,L) = ((C)+(L)) % 23   —  C=첫 글자(소문자 코드), L=이름 길이", { x: MAR, y: 1.62, w: 12.33, h: 0.32, fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
  s.addText("src/sqliteInt.h:1666-1670 · FuncDefHash a[23]", { x: MAR, y: 1.94, w: 8, h: 0.28, fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
  const slots = [["a[7]", null], ["a[8]", "abs(97+3) → strftime(115+8) → unistr(117+6)"], ["a[9]", null]];
  slots.forEach((sl, i) => {
    const y = 2.4 + i * 0.98;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 1.1, h: 0.7, rectRadius: 0.06, fill: { color: sl[1] ? C.primDeep : C.tint2 }, line: sl[1] ? undefined : { color: C.line, width: 1 } });
    s.addText(sl[0], { x: MAR, y, w: 1.1, h: 0.7, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: sl[1] ? C.white : C.muted, margin: 0 });
    if (sl[1]) {
      const names = ["abs(100)", "strftime(123)", "unistr(123)"];
      names.forEach((n, j) => {
        const x = 1.85 + j * 2.62;
        s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y + 0.06, w: 2.4, h: 0.58, rectRadius: 0.06, fill: { color: j === 0 ? C.tint : C.tint2 }, line: { color: C.primMid, width: 1 } });
        s.addText(n, { x: x + 0.08, y: y + 0.06, w: 2.25, h: 0.58, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: j === 0, color: C.primDeep, margin: 0 });
        if (j < 2) arrow(p, s, x + 2.41, y + 0.35, x + 2.62, y + 0.35, { width: 1.75 });
      });
      s.addText("u.pHash 체인 — 서로 다른 이름이 같은 칸에", { x: 9.75, y: y + 0.18, w: 3.1, h: 0.5, fontFace: F, fontSize: 10, color: C.muted, margin: 0 });
    } else {
      s.addText("…", { x: 1.85, y: y + 0.18, w: 1, h: 0.4, fontFace: MONO, fontSize: 14, color: C.line, margin: 0 });
    }
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.35, w: 5.9, h: 0.66, rectRadius: 0.06, fill: { color: C.accentSoft } });
  s.addText("round(1) ─pNext→ round(2)  같은 이름·다른 인자 수", { x: MAR + 0.15, y: 5.35, w: 5.6, h: 0.66, valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  card(p, s, { x: 6.8, y: 5.3, w: 6.03, h: 1.3, fill: C.tint, title: "sqlite3FindFunction (callback.c:403)", body: "① 연결 db->aFunc ② 내장 a[h] 체인\n③ matchQuality 점수로 최적 인자 수 선택", tY: 5.5, ts: 13.5 });
  band(p, s, "슬롯 8의 세 함수는 (첫글자+길이)%23 실측 — hello(h+5=109)는 17번 슬롯으로", { y: 6.75 });
  s.addNotes("체인 2종 구분이 핵심: u.pHash(다른 이름, 같은 칸) vs pNext(같은 이름, 다른 인자 수). 슬롯8 산술은 SQLITE_FUNC_HASH 정의로 직접 계산한 실측.");
}

// ---------- D2 섹션: 함수 등록부 — func.c (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 5, title: "함수 등록부 — func.c", bridge: "확장점이 궁금해졌다", q: "abs()는 언제 어디에 등록되나?", n: 25, total: T, weekLabel: WK });
}

// ---------- S23 absFunc 발취 ① (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "함수 본체", type: "T5", title: "absFunc ① — 인자는 sqlite3_value로", n: 26, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3VdbeExec", "case OP_Function", "absFunc"],
    cur: 2,
    header: "src/func.c : absFunc · v3.54.1",
    lines: [
      "static void absFunc(sqlite3_context *context,",
      "                    int argc, sqlite3_value **argv){",
      "  assert( argc==1 );",
      "  UNUSED_PARAMETER(argc);",
      "  switch( sqlite3_value_type(argv[0]) ){",
      "    ...  /* 24장: 타입별 세 갈래 */",
      "  }",
      "}",
    ],
    hl: [4],
  });
  card(p, s, { x: MAR, y: 5.35, w: 6.0, h: 1.2, fill: C.tint2, title: "2주 회수: 불투명 타입의 실체", body: "value = Mem · context = 문맥 구조체", tY: 5.4, ts: 13, bs: 12 });
  card(p, s, { x: 6.8, y: 5.35, w: 6.03, h: 1.2, fill: C.tint, title: "argc는 이미 보증됨", body: "nArg=1 등록 — resolve가 1개만 통과", tY: 5.4, ts: 13, bs: 12 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 6.7, w: 0.1, h: 0.34, rectRadius: 0.02, fill: { color: C.accent } });
  s.addText("반환값이 없다(void) — 결과는 context로, 인자는 argv[]로: xSFunc 계약의 전부", { x: MAR + 0.22, y: 6.68, w: 12.0, h: 0.36, fontFace: F, fontSize: 13, color: C.text, margin: 0 });
  s.addNotes("helloFunc(시연 ①)가 그대로 베끼는 서명. 인자 검사를 본체가 안 하는 이유는 오른쪽 카드.");
}

// ---------- S24 absFunc 발취 ② (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "함수 본체", type: "T5", title: "absFunc ② — 인자 타입별 switch", n: 27, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3VdbeExec", "case OP_Function", "absFunc"],
    cur: 2,
    header: "src/func.c : absFunc 몸통 · v3.54.1 (198행~)",
    lines: [
      "    case SQLITE_INTEGER: {",
      "      i64 iVal = sqlite3_value_int64(argv[0]);",
      "      if( iVal==SMALLEST_INT64 ){",
      "        sqlite3_result_error(context, \"integer overflow\", -1);",
      "        return;",
      "      }",
      "      if( iVal<0 ) iVal = -iVal;",
      "      sqlite3_result_int64(context, iVal);",
      "      break; }",
      "    case SQLITE_NULL:",
      "      sqlite3_result_null(context); break;",
      "    default: /* TEXT·BLOB → 수치 변환 */",
      "      double r = sqlite3_value_double(argv[0]);",
      "      ...",
    ],
    hl: [1, 3],
    note: "SMALLEST_INT64(-2^63)의 절댓값은 표현 불가 — 문서 규약 R-31676-45509가 코드로 산다",
  });
  card(p, s, { x: MAR, y: 5.2, w: 12.33, h: 1.05, fill: C.accentSoft, title: "타입 3분지: INTEGER / NULL / 그 외 —  abs('abc') = 0.0, abs(NULL) = NULL (원문 주석 R-01992-00519)", tY: 5.42, ts: 14 });
  s.addNotes("if(iVal<0) iVal=-iVal 형태로 압축(원문과 동일 의미). IMP: R- 주석이 스펙 문서와 1:1.");
}

// ---------- S25 sqlite3_result_* (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "함수 본체", type: "T3", title: "sqlite3_result_* — 결과는 레지스터로", n: 28, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.95, size: 12.5,
    header: "src/vdbe.c : case OP_Function · v3.54.1 (9040행~, 9063행)",
    lines: [
      "pOut = &aMem[pOp->p3];        /* 결과 레지스터 */",
      "if( pCtx->pOut != pOut ){",
      "  pCtx->pOut = pOut;  pCtx->argv[i] = &aMem[pOp->p2+i];",
      "}",
      "(*pCtx->pFunc->xSFunc)(pCtx, pCtx->argc, pCtx->argv);",
    ],
    hl: [0, 4],
    note: "context->pOut가 곧 aMem[p3] — result_int64(…)는 그 Mem에 쓰는 일",
  });
  const flow = [["absFunc", "sqlite3_result_int64(context, iVal)"], ["context->pOut", "= &aMem[pOp->p3]  (r[2])"], ["ResultRow", "output=r[2] — 다음 행으로 전달"]];
  flow.forEach((f2, i) => {
    const x = MAR + i * 4.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.15, w: 3.9, h: 0.95, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.15, y: 4.27, w: 3.6, h: 0.35, fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.15, y: 4.62, w: 3.6, h: 0.35, fontFace: MONO, fontSize: 9.5, color: C.muted, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.92, 4.62, x + 4.15, 4.62, { width: 2 });
  });
  band(p, s, "return이 아니라 '출력 슬롯에 쓰기' — C 함수가 실행기와 나누는 유일한 통로", { y: 5.5 });
  s.addNotes("8장 EXPLAIN의 Function 1 3 2 abs(1) r[2]=func(r[3])와 정확히 대응 — p2=3(인자), p3=2(결과).");
}

// ---------- S26 인자 불일치 에러 경로 ➕ (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "함수 본체 · 에러", type: "T5", title: "인자 불일치 — wrong number of arguments (➕)", n: 29, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3ResolveExprNames", "sqlite3FindFunction"],
    cur: 2,
    header: "src/resolve.c : 1169-1174행 · v3.54.1",
    lines: [
      "pDef = sqlite3FindFunction(db, zId, n, enc, 0);",
      "if( pDef==0 ){",
      "  pDef = sqlite3FindFunction(db, zId, -2, enc, 0);",
      "  if( pDef==0 ){ no_such_func = 1; }",
      "  else         { wrong_num_args = 1; }",
      "}",
      "/* 1323행 */",
      "sqlite3ErrorMsg(pParse,",
      "  \"wrong number of arguments to function %#T()\");",
    ],
    hl: [2, 4],
    note: "nArg=-2 재시도가 '이름은 있지만 인자 수가 틀렸다'를 가려낸다 — matchQuality 실측",
  });
  term(p, s, {
    y: 6.3, h: 0.6, size: 10,
    lines: [
      "$ ./build/sqlite3 :memory: \"SELECT abs();\"",
      "Parse error: wrong number of arguments to function abs()",
    ],
  });
  s.addNotes("실측: stock 빌드에서 abs() 에러 메시지 그대로. 시연 ⑤에서 hello()로 재현.");
}

// ---------- D3 섹션: 호출 경로 — 4계층 재훑기 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 5, title: "호출 경로 — 4계층 재훑기", bridge: "등록 테이블을 봤다", q: "SELECT abs(-3)은 어떤 길로 xSFunc에 닿나?", n: 30, total: T, weekLabel: WK });
}

// ---------- S27 호출 경로 ① 파서 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "호출 경로 · 4계층", type: "T5", title: "호출 경로 ① 파서 — TK_FUNCTION Expr 생성", n: 31, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_prepare_v2", "sqlite3RunParser", "sqlite3ExprFunction"],
    cur: 2,
    header: "src/parse.y : 1239-1241행 · v3.54.1",
    lines: [
      "expr(A) ::= idj(X) LP distinct(D) exprlist(Y) RP. {",
      "  A = sqlite3ExprFunction(pParse, Y, &X, D);",
      "}",
      "",
      "// idj = ID|STRING 토큰 (함수명 위치)",
      "// hello('world') →",
      "//   Expr(op=TK_FUNCTION, u.zToken=\"hello\",",
      "//        x.pList=[Expr('world')])",
    ],
    hl: [1],
    note: "문법은 함수를 특별 취급하지 않는다 — 이름은 그냥 idj 토큰, 괄호·인자 목록이 구조를 만든다",
  });
  s.addNotes("5주 parse.y 회상. abs든 hello든 같은 규칙 한 줄 — 32장 주장의 근거 1/4.");
}

// ---------- S28 호출 경로 ② resolve (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "호출 경로 · 4계층", type: "T5", title: "호출 경로 ② resolve — 해시에서 FuncDef 찾기", n: 32, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3ResolveExprNames", "sqlite3FindFunction"],
    cur: 2,
    header: "src/resolve.c : 1169행 · v3.54.1",
    lines: [
      "zId = pExpr->u.zToken;   /* \"abs\" */",
      "n   = pList ? pList->nExpr : 0;",
      "pDef = sqlite3FindFunction(pParse->db,",
      "         zId, n, enc, 0);",
      "",
      "/* 22장의 두 해시를 순서대로: */",
      "/*   db->aFunc(사용자) → aBuiltinFunc(내장) */",
      "/*   is_agg = pDef->xFinalize!=0 → 집계 판정 */",
    ],
    hl: [2, 3],
    note: "이 단계에서 FuncDef 포인터가 Expr에 붙는다 — 실행기는 다시 찾지 않는다",
  });
  s.addNotes("26장과 같은 발죽이지만 초점은 '찾는 쪽' — 에러가 아니라 연결. hello도 똑같이 찾아진다(등록되어 있다면).");
}

// ---------- S29 호출 경로 ③ expr.c (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "호출 경로 · 4계층", type: "T5", title: "호출 경로 ③ 코드 생성 — OP_Function 발행", n: 33, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3ExprCodeTarget", "sqlite3VdbeAddFunctionCall"],
    cur: 2,
    header: "src/expr.c : 5580행 / src/vdbeaux.c : 454행 · v3.54.1",
    lines: [
      "/* expr.c — 인자를 먼저 레지스터 r1..에 */",
      "sqlite3ExprCodeExprList(pParse, pFarg, r1, 0, 0);",
      "sqlite3VdbeAddFunctionCall(pParse, constMask,",
      "    r1, target, nFarg, pDef, pExpr->op2);",
      "",
      "/* vdbeaux.c — P4에 호출 문맥을 심는다 */",
      "pCtx->pFunc = (FuncDef*)pFunc;  pCtx->argc = nArg;",
      "addr = sqlite3VdbeAddOp4(v,",
      "    eCallCtx ? OP_PureFunc : OP_Function,",
      "    p1, p2, p3, (char*)pCtx, P4_FUNCCTX);",
    ],
    hl: [2, 3, 9],
    note: "함수 포인터를 opcode의 P4에 미리 심는다 — 실행 순간의 조회 비용 0 (38장: PureFunc)",
  });
  s.addNotes("두 파일 협업: expr.c가 인자·레지스터, vdbeaux.c가 명령어 조립. pExpr->op2는 38장의 복선.");
}

// ---------- S30 호출 경로 ④ vdbe.c (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "호출 경로 · 4계층", type: "T5", title: "호출 경로 ④ 실행 — xSFunc 포인터 호출", n: 34, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_step", "sqlite3VdbeExec", "case OP_Function", "(*xSFunc)"],
    cur: 3,
    header: "src/vdbe.c : case OP_Function · v3.54.1 (9028행~)",
    lines: [
      "case OP_PureFunc:  case OP_Function: {",
      "  pCtx = pOp->p4.pCtx;      /* 미리 심어둔 문맥 */",
      "  pOut = &aMem[pOp->p3];    /* 결과 레지스터 */",
      "  ...",
      "  MemSetTypeFlag(pOut, MEM_Null);",
      "  assert( pCtx->isError==0 );",
      "  (*pCtx->pFunc->xSFunc)(pCtx, pCtx->argc,",
      "                          pCtx->argv);",
      "  if( pCtx->isError ){ ... goto abort_due_to_error; }",
      "  break;",
      "}",
    ],
    hl: [6, 7],
    note: "4주간 걸어온 파이프라인의 끝 — 결국 C 함수 포인터 호출 한 줄 (IMP: R-24505-23230)",
  });
  s.addNotes("7주 switch 복습 + 새 시점: p4.pCtx에 FuncDef가 이미 있었다는 사실.");
}

// ---------- S31 4계층 재훑기 그림 (T4 기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "호출 경로 · 종합", type: "T4", title: "4계층 재훑기 — 함수 하나가 지나는 길 (기준 그림)", n: 35, total: T, weekLabel: WK });
  const cols = [
    ["③ 파서", "parse.y : 1239", "Expr(TK_FUNCTION)\nu.zToken=\"hello\"", LAYERS[2].c, LAYERS[2].darkTx],
    ["③ resolve", "resolve.c : 1169", "sqlite3FindFunction\n→ FuncDef 포인터", LAYERS[2].c, LAYERS[2].darkTx],
    ["④ codegen", "expr.c : 5580", "sqlite3VdbeAddFunctionCall\n→ OP_Function 발행", LAYERS[3].c, LAYERS[3].darkTx],
    ["⑤ VDBE", "vdbe.c : 9028", "case OP_Function\n(*xSFunc)(…) 호출", LAYERS[4].c, LAYERS[4].darkTx],
  ];
  const bw = 2.85, gap = 0.24, y0 = 2.0, bh = 2.6;
  cols.forEach((c2, i) => {
    const x = MAR + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: c2[3] }, shadow: shadow() });
    s.addText(c2[0], { x: x + 0.18, y: y0 + 0.16, w: bw - 0.36, h: 0.44, fontFace: F, fontSize: 15, bold: true, color: c2[4] ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(c2[1], { x: x + 0.18, y: y0 + 0.64, w: bw - 0.36, h: 0.32, fontFace: MONO, fontSize: 10, color: c2[4] ? "3E3208" : "EAF2FB", margin: 0 });
    s.addText(c2[2], { x: x + 0.18, y: y0 + 1.1, w: bw - 0.36, h: 1.3, fontFace: MONO, fontSize: 10.5, bold: true, color: c2[4] ? "241D04" : "FFFFFF", margin: 0, lineSpacingMultiple: 1.25 });
    if (i < 3) arrow(p, s, x + bw + 0.01, y0 + bh / 2, x + bw + gap - 0.01, y0 + bh / 2, { width: 3 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 4.9, w: 2.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("SELECT hello('world');", { x: MAR, y: 4.9, w: 2.5, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 3.05, 5.15, 4.05, 5.15, { width: 2 });
  arrow(p, s, 3.05, 5.15, 7.14, 5.15, { width: 1.25, color: C.primMid });
  arrow(p, s, 3.05, 5.15, 10.23, 5.15, { width: 1.25, color: C.primMid });
  s.addText("SQL 한 줄이 4개 계층을 그대로 통과 — 계층 색은 2주 기준 그림과 동일", { x: 3.3, y: 5.42, w: 9.4, h: 0.3, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  band(p, s, "8·13·15주 재사용 자산 — vtab(13주)도 같은 뼈대로 확장된다", { y: 6.1 });
  s.addNotes("제작 메모 지침: 31장 그림은 재사용 자산 — 함수명·파일 라벨만 바꿔 재등장.");
}

// ---------- S32 같은 경로가 우리 함수에도 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "호출 경로 · 종합", type: "T2", title: "\"같은 경로가 우리 함수에도\"", n: 36, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "파서는 이름을 가리지 않는다", desc: "hello든 abs든 idj 토큰 하나 → TK_FUNCTION Expr 하나 — 규칙이 같다 (27장)" },
    { lead: "resolve는 해시만 본다", desc: "등록부에 있으면 FuncDef를 돌려준다 — 내장/사용자 구분 없음, 우선순위만 존재 (28장)" },
    { lead: "실행기는 포인터만 부른다", desc: "(*pCtx->pFunc->xSFunc)(…) — 그 포인터가 absFunc인지 helloFunc인지 알 방법도 없다 (30장)" },
  ], { rowH: 1.18 });
  card(p, s, { x: MAR, y: 5.3, w: 12.33, h: 1.05, fill: C.accentSoft, title: "확장점의 의미: 4개 계층 중 고친 것 0개 — 등록부에 데이터 1행이면 파이프라인 전체가 '무료'", tY: 5.55, ts: 15.5 });
  s.addNotes("오늘의 핵심 논리 장. 시연 회수(49장)에서 이 문장으로 돌아온다.");
}

// ---------- S33 sqlite3_create_function_v2 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API", type: "T3", title: "sqlite3_create_function_v2 — 같은 해시에 insert", n: 37, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.6, size: 12.5,
    header: "build/sqlite3.h : 5851행 · v3.54.1",
    lines: [
      "SQLITE_API int sqlite3_create_function_v2(",
      "  sqlite3 *db,",
      "  const char *zFunctionName,",
      "  int nArg, int eTextRep, void *pApp,",
      "  void (*xFunc)(sqlite3_context*,int,sqlite3_value**),",
      "  void (*xStep)(sqlite3_context*,int,sqlite3_value**),",
      "  void (*xFinal)(sqlite3_context*),",
      "  void(*xDestroy)(void*)",
      ");",
    ],
    hl: [0],
    note: "xFunc==0이고 xStep!=0이면 집계 — FuncDef 필드와 1:1 대응되는 서명",
  });
  card(p, s, { x: MAR, y: 4.7, w: 6.0, h: 1.35, fill: C.tint, title: "설치 경로 (main.c:2052~)", body: "sqlite3FindFunction(db, …, createFlag=1)\n→ 없으면 새 FuncDef를 db->aFunc에 insert", tY: 4.9, ts: 13.5 });
  card(p, s, { x: 6.8, y: 4.7, w: 6.03, h: 1.35, fill: C.tint2, title: "재빌드 없는 등록", body: "앱 코드에서 이 API를 부르면 끝 —\nhelloFunc를 func.c에 심는 대신 이 길도 있었다", tY: 4.9, ts: 13.5 });
  band(p, s, "시연 3호는 이 API 대신 등록 테이블을 고친다 — '내장 함수처럼' 영구히 들어가는 길", { y: 6.25 });
  s.addNotes("50장(회수 ②)과 짝: create_function vs func.c 수정 vs load_extension 3길 비교.");
}

// ---------- D4 섹션: 사용자 함수 API (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 5, title: "사용자 함수 API", bridge: "내장 함수의 길을 알았다", q: "우리 함수도 같은 해시에 들어갈 수 있나?", n: 38, total: T, weekLabel: WK });
}

// ---------- S34 집계 함수 개념 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API · 변형", type: "T2", title: "집계 함수 — xStep N번, xFinal 1번", n: 39, total: T, weekLabel: WK });
  const rows = [["행 1", "xStep(sum, 1)"], ["행 2", "xStep(sum, 2)"], ["행 3", "xStep(sum, 3)"], ["끝", "xFinal → 6"]];
  rows.forEach((r, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 2.9, h: 0.9, rectRadius: 0.07, fill: { color: i === 3 ? C.accentSoft : C.tint }, line: { color: C.line, width: 1 } });
    s.addText(r[0], { x: x + 0.15, y: 1.95, w: 2.6, h: 0.32, fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
    s.addText(r[1], { x: x + 0.15, y: 2.28, w: 2.6, h: 0.36, fontFace: MONO, fontSize: 11.5, bold: true, color: i === 3 ? C.accentText : C.primDeep, margin: 0 });
    if (i < 3) arrow(p, s, x + 2.92, 2.3, x + 3.12, 2.3, { width: 2 });
  });
  codePanel(p, s, {
    y: 3.1, h: 1.5, size: 12,
    header: "src/func.c : 3469-3472행 · v3.54.1",
    lines: [
      "WAGGREGATE(sum,   1,0,0, sumStep,  sumFinalize, ...),",
      "WAGGREGATE(total, 1,0,0, sumStep, totalFinalize, ...),",
      "WAGGREGATE(avg,   1,0,0, sumStep,  avgFinalize, ...),",
      "WAGGREGATE(count, 0,0,0, countStep, ... ),",
    ],
    hl: [0],
    note: "등록부 한글이 다르지 않다 — xSFunc 자리에 step, xFinalize 자리에 final",
  });
  rows3(p, s, [
    { lead: "abs와 다른 이유: 상태", desc: "줄 사이에 값을 쌓아야 한다 — Vdbe가 레지스터에 중간 상태를 보관한다 (is_agg 판정: xFinalize!=0)" },
  ], { y: 4.95, rowH: 0.8 });
  band(p, s, "같은 FuncDef, 같은 OP 경로 — AggStep/AggFinal opcode가 step/final을 부른다", { y: 5.95 });
  s.addNotes("WAGGREGATE 실측 4행. 윈도우 함수는 여기에 xValue/xInverse만 더한 것(다음 장).");
}

// ---------- S35 윈도우 함수 개념 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API · 변형", type: "T2", title: "윈도우 함수 — 이름만 (범위 밖 안내)", n: 40, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 12.33, h: 1.5, fill: C.tint, title: "오늘 약속: 이름과 자리만", body: "집계에 xValue(현재 값)·xInverse(행 빼기) 두 콜백이 더해진 형태 — FuncDef 필드로는 이미 다 보았다", tY: 2.0, ts: 15 });
  const wf = [["xStep", "프레임에 행 추가"], ["xInverse", "프레임에서 행 제거"], ["xValue", "현재 창 값 읽기"], ["xFinal", "프레임 닫기"]];
  wf.forEach((w, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.6, w: 2.9, h: 1.0, rectRadius: 0.07, fill: { color: i === 1 || i === 2 ? C.accentSoft : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(w[0], { x: x + 0.15, y: 3.7, w: 2.6, h: 0.4, fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
    s.addText(w[1] + (i === 1 || i === 2 ? " — 윈도우 전용" : ""), { x: x + 0.15, y: 4.12, w: 2.6, h: 0.34, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  rows3(p, s, [
    { lead: "등록 API", desc: "sqlite3_create_window_function (sqlite3.h:5863행) — 내장은 WAGGREGATE 매크로가 xValue·xInverse까지 초기화" },
  ], { y: 4.95, rowH: 0.8 });
  band(p, s, "상세는 강의 범위 밖 — \"집계 + 2개 콜백\" 한 줄로 정리하고 진행", { y: 5.95 });
  s.addNotes("WAGGREGATE 시그니처에 xValue/xInverse 슬롯이 이미 보였다는 것(34장)만 취하고 넘어간다.");
}

// ---------- S36 인자 개수 규약 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API · 규약", type: "T2", title: "인자 개수 규약 — FuncDef.nArg의 음수", n: 41, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.75, colW: [3.0, 3.6, 5.73], fs: 12.5, rowH: 0.56,
    head: ["nArg 값", "실측 예 (func.c)", "의미"],
    rows: [
      ["0 이상", "abs(1) · instr(2) · fpdecode(3)", "정확히 그 개수만 허용"],
      ["-1", "printf · format · quote", "임의 개수 (0개 포함)"],
      ["-3", "min · max", "1개 이상"],
      ["-4", "coalesce · iif · concat", "2개 이상"],
      ["동명 반복", "round(1), round(2) · trim(1), trim(2)", "별도 FuncDef 2행 — pNext 체인(22장)"],
    ],
  });
  card(p, s, { x: MAR, y: 5.35, w: 12.33, h: 1.0, fill: C.tint2, title: "matchQuality 점수제 (callback.c:299): 정확 일치 4점 > 가변 1점, 인코딩 일치 +2 — '제일 맞는' 행이 이긴다", tY: 5.58, ts: 13.5 });
  s.addNotes("전부 func.c 등록부 실측. -2는 내부 전용(26장의 '이름만 존재 확인' 재시도).");
}

// ---------- S37 인코딩 variants (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API · 규약", type: "T2", title: "인코딩 variants — 같은 함수, 여러 서명", n: 42, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "funcFlags의 인코딩 비트", desc: "SQLITE_UTF8 · SQLITE_UTF16LE · SQLITE_UTF16BE — FuncDef마다 선호 인코딩을 기록" },
    { lead: "SQLITE_ANY(=0) 등록", desc: "인코딩 무관 등록 시 FuncDef가 3개(UTF8/16LE/16BE) 생성 — sqliteInt.h:2028 주석" },
    { lead: "16비트용 API", desc: "sqlite3_create_function16 — 함수명을 UTF-16으로 건네는 쌍둥이 (sqlite3.h:5841)" },
  ], { rowH: 1.15 });
  band(p, s, "이름도 해시지만 인코딩도 점수 — 내장은 전부 UTF8 우선으로 등록된다(19장)", { y: 5.6 });
  s.addNotes("이름만 소개. matchQuality의 +2/+1 보너스가 이 비트를 소비(36장).");
}

// ---------- S38 OP_PureFunc vs OP_Function (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API · 심화", type: "T3", title: "OP_PureFunc vs OP_Function — 결정적 함수 감시", n: 43, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.1, size: 12,
    header: "src/vdbeaux.c : 479행 / src/vdbe.c : 9017행 주석 · v3.54.1",
    lines: [
      "addr = sqlite3VdbeAddOp4(v,",
      "    eCallCtx ? OP_PureFunc : OP_Function, ...);",
      "",
      "/* vdbe.c OP_PureFunc 주석: */",
      "** This opcode works exactly like OP_Function.",
      "** The only difference is in its name.",
    ],
    hl: [1],
    note: "동작은 동일 — 차이는 '부르는 자리': 결정적이어야만 하는 문맥에 PureFunc",
  });
  card(p, s, { x: MAR, y: 4.42, w: 6.0, h: 1.5, fill: C.tint, title: "감시 장치 sqlite3NotPureFunc", body: "vdbeaux.c:5595 — date('now')류가 PureFunc으로\n호출됐는지 opcode를 되돌아보고 에러", tY: 4.62, ts: 13.5 });
  card(p, s, { x: 6.8, y: 4.42, w: 6.03, h: 1.5, fill: C.accentSoft, title: "실측 에러 (오늘 아침)", body: "CREATE TABLE t(x, y AS(datetime('now')))\n→ non-deterministic use of datetime() in a generated column", tY: 4.62, ts: 12.5 });
  band(p, s, "PureFunc 자리 = 인덱스 식 · CHECK · 생성 컬럼 (NC_SelfRef, resolve.c:1249)", { y: 6.05 });
  s.addNotes("실행 중 자기 opcode를 검사하는 드문 설계 — 생성 컬럼 INSERT로 실측 재현.");
}

// ---------- S39 순수성 플래그 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "사용자 함수 API · 심화", type: "T2", title: "SQLITE_DETERMINISTIC — 순수성의 약속과 대가", n: 44, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "약속: 같은 인자 → 같은 결과", desc: "create_function의 eTextRep 인자에 OR로 붙이는 플래그 — 내장은 FUNCTION 매크로가 자동 부여(20장 CONSTANT)" },
    { lead: "대가 1: 인덱스 식 사용 허용", desc: "인덱스·CHECK·생성 컬럼에 쓸 수 있는 자격 — 38장의 감시가 이 약속을 지킨다" },
    { lead: "대가 2: 한 번만 실행", desc: "sqlite3ExprCodeRunJustOnce — 상수 인자 호출은 factoring되어 재실행 없음 (expr.c:5479)" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.35, w: 12.33, h: 1.0, fill: C.tint2, title: "random()에 이 플래그가 없는 이유 — VFUNCTION 매크로(19장)는 CONSTANT를 빼고 등록한다", tY: 5.58, ts: 14 });
  s.addNotes("반대 사례로 기억: VFUNCTION/DFUNCTION은 플래그 구성이 다르다.");
}

// ---------- S40 확장점 요약 표 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 확장점", type: "T2", title: "확장점 요약 — 함수 종류 × 등록 × 호출", n: 45, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.75, colW: [2.5, 3.6, 3.5, 2.73], fs: 12, rowH: 0.62,
    head: ["종류", "등록 방법", "호출 opcode", "결정성"],
    rows: [
      ["스칼라", "FUNCTION / create_function_v2", "OP_Function", "대부분 CONSTANT"],
      ["집계", "AGGREGATE / create_function(xStep)", "OP_AggStep → AggFinal", "선택"],
      ["윈도우", "WAGGREGATE / create_window_function", "AggStep·AggInv·AggValue", "선택"],
      ["내장(우리 것)", "aBuiltinFunc[] 표에 1행", "위와 동일", "매크로가 부여"],
    ],
    hlRow: 3,
  });
  band(p, s, "마지막 행이 시연 3호 — 아무리 '내장'이라도 등록 경로는 데이터 1행일 뿐", { y: 4.95 });
  s.addNotes("40장 요약표. 마지막 행 강조 — 다음 장의 논리적 근거.");
}

// ---------- S41 테이블 한 줄이면 된다 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 확장점", type: "T2", title: "\"테이블 한 줄이면 된다\" — 구조적 이유", n: 46, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "등록은 데이터지 코드가 아니다", desc: "switch-case 분기가 아니라 FuncDef 초기화 리스트 — 새 함수는 '행 추가'로 끝 (19~20장)" },
    { lead: "호출은 포인터로 균일하다", desc: "abs·hello·sum 전부 (*xSFunc)(…) 한 서명 — 실행기가 종류를 알 필요가 없다 (30장)" },
    { lead: "세 변경 중 가장 얕다", desc: "변경 1호(키워드): 생성기 재실행 · 2호(문법): 파서 재생성 · 3호(함수): make 한 번 — 의존성 제로" },
  ], { rowH: 1.18 });
  card(p, s, { x: MAR, y: 5.3, w: 12.33, h: 1.05, fill: C.accentSoft, title: "좋은 확장점의 조건 3개가 전부 성립: 데이터 등록 · 균일 계약 · 기존 파이프라인 재사용", tY: 5.55, ts: 15.5 });
  s.addNotes("시연 직전 마지막 이론 장 — 51장 시연 요약에서 같은 3개로 회수.");
}

// ---------- D5 섹션: 실증 — 변경 3호 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 5, title: "실증 — 변경 3호", bridge: "확장의 원리를 전부 봤다", q: "hello('world')를 9줄로 세상에 내보내자", n: 47, total: T, weekLabel: WK });
}

// ---------- S42 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 안내 — 변경 3호: hello() 함수 추가", n: 48, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: SELECT hello('world'); 가 동작하는 것을 등록부터 호출·에러까지 전 경로로 확인", ts: 16, tY: 1.95 });
  card(p, s, { x: MAR, y: 2.95, w: 6.0, h: 1.75, fill: C.tint2, title: "diff 2개 (부록 시연 3)", body: "① helloFunc 본체 8줄 (func.c)\n② FUNCTION(hello,1,0,0,helloFunc) 1줄\n총 9줄 — 세 변경 중 최소", tY: 3.15, ts: 14 });
  card(p, s, { x: 6.8, y: 2.95, w: 6.03, h: 1.75, fill: C.tint2, title: "확인 3단계", body: "③ make 재빌드(약 30초)\n④ SELECT hello('world') 성공\n⑤ SELECT hello() 인자 에러 (26장 경로)", tY: 3.15, ts: 14 });
  rows3(p, s, [
    { lead: "diff는 미리 준비된 패치로", desc: "터미널 20분 — 실패 없이 진행하는 것이 이 시연의 미학" },
  ], { y: 4.95, rowH: 0.75 });
  band(p, s, "관전 포인트: \"우리가 몇 개 계층을 고쳤나?\" — 49장에서 답한다", { y: 5.85 });
  s.addNotes("시연 큐시트: diff는 부록 시연 3 패치 사용. 인자 에러 캡처 미리 준비.");
}

// ---------- S43 시연 ① (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 ① — diff: helloFunc 본체 8줄", n: 49, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 3.0, size: 12.5,
    lines: [
      "$ git diff src/func.c | head -14",
      "@@ Implementation of the instr() function. @@",
      "+static void helloFunc(sqlite3_context *context, int argc,",
      "+                      sqlite3_value **argv){",
      "+  const unsigned char *zArg = sqlite3_value_text(argv[0]);",
      "+  char zBuf[64];",
      "+  assert( argc==1 );",
      "+  UNUSED_PARAMETER(argc);",
      "+  sqlite3_snprintf(sizeof(zBuf), zBuf, \"hello, %s\", zArg);",
      "+  sqlite3_result_text(context, zBuf, -1, SQLITE_TRANSIENT);",
      "+}",
    ],
  });
  rows3(p, s, [
    { lead: "absFunc의 복제품", desc: "서명(xSFunc 계약) 동일 · 인자 얻기 → 결과 돌려주기 구조 동일 — 23~25장 그대로" },
    { lead: "gcc-13 -fsyntax-only 검증 완료", desc: "v3.54.1 헤더 기준 컴파일 통과(제작 시 실측) — 시현 중 컴파일 에러 없음" },
  ], { y: 5.0, rowH: 0.82 });
  s.addNotes("8줄 추가가 전부 — assert/UNUSED는 absFunc 관용구 그대로. SQLITE_TRANSIENT: 결과를 안전하게 복사.");
}

// ---------- S44 시연 ② (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 ② — diff: 등록 테이블 1줄", n: 50, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.1, size: 13,
    lines: [
      "$ git diff src/func.c | tail -6",
      "     FUNCTION(abs,                1, 0, 0, absFunc          ),",
      "+    FUNCTION(hello,              1, 0, 0, helloFunc        ),",
      "     FUNCTION(fpdecode,           3, 0, 0, fpdecodeFunc     ),",
    ],
  });
  rows3(p, s, [
    { lead: "두 번째 diff의 정체", desc: "초기화 리스트 1행 추가 — 20장 매크로가 FuncDef(nArg=1, xSFunc=helloFunc, zName=\"hello\")로 전개" },
    { lead: "정렬·해시는 신경 쓰지 않는다", desc: "INSERT 시 SQLITE_FUNC_HASH('h',5)=(104+5)%23=17번 슬롯에 저절로 — 22장 산술" },
  ], { y: 4.1, rowH: 0.95 });
  band(p, s, "이것이 '테이블 한 줄' — 이후 make·SELECT 어디에도 hello라는 이름을 추가로 코딩하지 않는다", { y: 6.1 });
  s.addNotes("abs 바로 아래에 배치(실측 패치와 동일 위치). hello 해시 17번 슬롯은 실측 산술.");
}

// ---------- S45 시연 ③ make (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 ③ — make 재빌드 (약 30초)", n: 51, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.35, size: 12.5,
    lines: [
      "$ make",
      "gcc ... -c src/func.c -o func.o      # 변경 파일만",
      "gcc ... sqlite3.o func.o ... -o build/sqlite3",
      "$ # 30초 미만 — 종속성 그래프가 재컴파일 대상을 골라준다",
    ],
  });
  card(p, s, { x: MAR, y: 4.35, w: 6.0, h: 1.5, fill: C.tint, title: "왜 이리 짧은가", body: "Makefile 종속성 — func.c가 변하면\nfunc.o·링크만 다시 (1주 빌드 회상)", tY: 4.55, ts: 14 });
  card(p, s, { x: 6.8, y: 4.35, w: 6.03, h: 1.5, fill: C.tint2, title: "amalgamation이었다면", body: "sqlite3.c 전체 재컴파일 — 수 분\n분리 트리로 수업하는 실용적 이유 (2주)", tY: 4.55, ts: 14 });
  band(p, s, "변경 → 재빌드 → 확인: 소스 수정 루프의 짧은 주기가 확장점 실험을 부담 없게 만든다", { y: 6.1 });
  s.addNotes("터미널 20분 구간 — 재빌드 시간 자체가 강의 포인트.");
}

// ---------- S46 시연 ④ 성공 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 ④ — SELECT hello('world') 성공", n: 52, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.1, size: 13.5,
    lines: [
      "$ ./build/sqlite3 :memory:",
      "sqlite> SELECT hello('world');",
      "hello, world",
      "sqlite> SELECT hello('SQLite 3.54.1');",
      "hello, SQLite 3.54.1",
    ],
  });
  rows3(p, s, [
    { lead: "방금 지나간 길", desc: "파서(idj 규칙) → resolve(17번 슬롯에서 FuncDef 발견) → codegen(OP_Function) → VDBE(xSFunc) — 31장" },
    { lead: "abs와 다른 점은 하나도 없다", desc: "EXPLAIN 상 Function 1 3 2 hello(1) — p4에 helloFunc 문맥이 심어진 명령어 한 줄" },
  ], { y: 4.1, rowH: 0.95 });
  band(p, s, "\"그런데 그 자리는 이미 뚫려 있다\"(16장) — 실증 완료", { y: 6.1 });
  s.addNotes("성공 화면. EXPLAIN SELECT hello('world'); 도 한 번 보여주면 베스트(46장 노트).");
}

// ---------- S47 시연 ⑤ 인자 에러 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 ⑤ — SELECT hello() 인자 에러", n: 53, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.7, size: 13.5,
    lines: [
      "sqlite> SELECT hello();",
      "Parse error: wrong number of arguments to function hello()",
    ],
  });
  rows3(p, s, [
    { lead: "26장 경로의 실물", desc: "FindFunction(n=0) 실패 → nArg=-2 재시도에서 이름 발견 → wrong_num_args=1 → sqlite3ErrorMsg" },
    { lead: "nArg=1이 검사했다", desc: "등록 테이블 그 한 행이 곧 인자 규약 — 본체의 assert(argc==1)는 2차 방어선" },
    { lead: "에러 시점 주목", desc: "실행 전, 준비(prepare) 단계 — 바이트코드가 만들어지기도 전에 거절된다" },
  ], { y: 3.65, rowH: 0.92 });
  band(p, s, "에러 메시지 형식은 abs() 실측(26장)과 동일 — 우리 함수가 '시민'이 된 증거", { y: 6.45 });
  s.addNotes("실패도 확장점 안에 있다 — 에러 경로까지 공유한다는 것이 포인트.");
}

// ---------- S48 시연 ⑥ 에러 경로 추적 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 3호", type: "T6", title: "시연 ⑥ — 에러 경로를 gdb로 눈으로", n: 54, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.35, size: 12.5,
    lines: [
      "$ gdb --args ./build/sqlite3 :memory: \"SELECT hello();\"",
      "(gdb) break sqlite3FindFunction",
      "(gdb) run",
      "(gdb) bt 5",
      "#0  sqlite3FindFunction  callback.c:403",
      "#1  resolveExprCallNamed  resolve.c:1169   ← nArg=0 실패 지점",
      "#1  resolve.c:1171                          ← nArg=-2 재시도",
    ],
  });
  card(p, s, { x: MAR, y: 4.35, w: 6.0, h: 1.5, fill: C.tint, title: "왜 EXPLAIN이 아니라 gdb인가", body: "준비 단계 에러 — Vdbe가 완성되지 않으니\n덤프할 바이트코드 자체가 없다", tY: 4.55, ts: 13.5 });
  card(p, s, { x: 6.8, y: 4.35, w: 6.03, h: 1.5, fill: C.tint2, title: "관찰 지점 1개", body: "sqlite3FindFunction 호출 2회 연속\n(같은 이름, nArg 0 → -2) — 26장 발취 재현", tY: 4.55, ts: 13.5 });
  band(p, s, "3주 gdb 숙련을 중간 고사 직전에 한 번 더 — 도구는 8계층 어디서나 통한다", { y: 6.1 });
  s.addNotes("bt 축약본(구조 예시) — 실제 출력은 시연 당일 화면으로. resolveExprCallNamed는 3.54 이름.");
}

// ---------- S49 회수 ① (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 회수", type: "T6", title: "돌아와서 ① — 몇 개 계층을 고쳤나?", n: 55, total: T, weekLabel: WK });
  const lit = [3];
  LAYERS.forEach((ly, i) => {
    const y = 1.75 + i * 0.55;
    const on = lit.includes(i);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.0, y, w: 7.3, h: 0.46, rectRadius: 0.05, fill: { color: on ? ly.c : C.tint }, line: on ? undefined : { color: C.line, width: 1 } });
    s.addText(`${i + 1} ${ly.n}`, { x: 1.25, y, w: 6.8, h: 0.46, valign: "middle", fontFace: F, fontSize: 13, bold: on, color: on ? (ly.darkTx ? "241D04" : "FFFFFF") : C.muted, margin: 0 });
  });
  s.addText("④ CodeGen에 속한 func.c 하나 — 그마저 '계층 로직'이 아니라 등록 데이터 9줄", { x: 1.0, y: 6.25, w: 7.6, h: 0.32, fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  card(p, s, { x: 8.8, y: 1.85, w: 4.03, h: 2.2, fill: C.accentSoft, title: "정답: 0개", body: "고친 파일 1개(func.c)\n고친 계층 0개\ndiff 9줄 (본체 8 + 표 1)", tY: 2.08, ts: 20 });
  card(p, s, { x: 8.8, y: 4.25, w: 4.03, h: 1.75, fill: C.tint2, title: "32장 명재확인", body: "등록만 하면 나머지는 무료 —\n파서·resolve·vdbe는 무수정", tY: 4.48, ts: 14 });
  s.addNotes("시연 직후 카타르시스 장. 8계층 그림에서 '고친 계층 0'을 세는 의례.");
}

// ---------- S50 회수 ② load_extension (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 회수", type: "T6", title: "돌아와서 ② — 재빌드 없는 길도 있다", n: 56, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.62, colW: [3.3, 3.3, 3.0, 2.73], fs: 11.5, rowH: 0.6,
    head: ["길", "빌드", "함께 사는 곳", "언제"],
    rows: [
      ["변경 3호 (오늘)", "재빌드 O", "func.c — 내장처럼 영구", "강의·실험"],
      ["create_function_v2", "없음", "앱 코드 — 연결마다", "실무 기본"],
      ["load_extension", "없음", "공유 라이브러리 hello.so", "13주 본무대"],
    ],
    hlRow: 0,
  });
  codePanel(p, s, {
    y: 4.4, h: 1.15, size: 12,
    header: "src/func.c : 3392-3393행 · v3.54.1 — 재빌드 없는 길도 '등록부'가 문을 연다",
    lines: [
      "SFUNCTION(load_extension, 1, 0, 0, loadExt),",
      "SFUNCTION(load_extension, 2, 0, 0, loadExt),",
    ],
    hl: [0],
  });
  band(p, s, "세 길 모두 22장의 같은 해시로 들어간다 — 확장점은 하나, 진입로가 셋", { y: 5.65 });
  s.addNotes("13주 예고: load_extension을 직접 다룬다. 오늘은 표의 첫 행이 답.");
}

// ---------- S51 시연 요약 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 회수", type: "T6", title: "시연 요약 — 세 변경 중 Best인 이유", n: 57, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "1호 키워드(4주): 생성기를 다시 돌려야", desc: "mkkeywordhash → keywordhash.h 재생성 — 토큰만 인식, 파싱은 실패" },
    { lead: "2호 문법(5주): 파서를 다시 만들어야", desc: "parse.y 수정 → Lemon 재실행 — 생성물(원본 아님) 규약 위에서 작업" },
    { lead: "3호 함수(오늘): 테이블 1행", desc: "생성기 없음·계층 무수정·diff 9줄 — 확장점 설계의 교과서" },
  ], { rowH: 1.18 });
  card(p, s, { x: MAR, y: 5.3, w: 12.33, h: 1.05, fill: C.accentSoft, title: "\"가장 쉬운 변경\"은 운이 아니라 설계 — 등록부·계약·파이프라인 3박자가 맞아서 쉽다", tY: 5.55, ts: 15.5 });
  s.addNotes("41장 조건 3개와 동일 구조로 회수 — 이것이 시연의 결론.");
}

// ---------- S52 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 58, total: T, weekLabel: WK });
  const stmts = [
    ["내장 함수는 등록 테이블의 데이터다", "aBuiltinFunc[] 118행 — FUNCTION() 매크로가 FuncDef로 전개 (19~20장)"],
    ["hello도 abs도 같은 파이프라인을 지난다", "파서 → resolve(해시) → OP_Function → xSFunc — 4계층 무수정 (31장)"],
    ["함수 추가는 테이블 한 줄 변경이다", "본체 8줄 + 등록 1줄, make 30초 — 세 변경 중 최소 (43~44장)"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 2주·7주와 같은 형식.");
}

// ---------- S53 중간고사 안내 재확인 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 중간고사", type: "T7", title: "중간고사 안내 재확인", n: 59, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.85, w: 3.95, h: 2.7, fill: C.tint, title: "일정", ts: 22, tY: 2.1 });
  s.addText("차주 강의 전 90분\n(9주 내용은 범위 밖)", { x: MAR + 0.25, y: 3.0, w: 3.45, h: 1.1, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  card(p, s, { x: 4.69, y: 1.85, w: 3.95, h: 2.7, fill: C.tint, title: "범위", ts: 22, tY: 2.1 });
  s.addText("1~7주 (8주는 도구로만)\nEXPLAIN 표·호출 경로·\n자료구조 카드 6+1종", { x: 4.94, y: 3.0, w: 3.45, h: 1.3, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  card(p, s, { x: 8.88, y: 1.85, w: 3.95, h: 2.7, fill: C.tint, title: "유형", ts: 22, tY: 2.1 });
  s.addText("EXPLAIN 읽기 2문\n경로 그리기 1문\n코드 빈칸 1문 + 서술", { x: 9.13, y: 3.0, w: 3.45, h: 1.3, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  band(p, s, "13장(범위) · 14장(전략)과 셋이 한 세트 — 요약지 A4 1장 허용", { y: 4.95 });
  s.addNotes("일정·범위·유형 3카드 — 강의일 기준으로 날짜 확정 발표.");
}

// ---------- S54 위에서 아래로 종결 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 전환", type: "T4", title: "\"위에서 아래로\" 종결 — 4~8주 통합 그림", n: 60, total: T, weekLabel: WK });
  layerStack(p, s, { y0: 2.05, compact: true, hl: [0, 1, 2, 3, 4] });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.35, y: 1.4, w: 1.42, h: 0.44, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("Ⅱ 완주", { x: 11.35, y: 1.4, w: 1.42, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 12, bold: true, color: C.white, margin: 0 });
  band(p, s, "5개 계층 점등(①~⑤) — 오늘 func.c가 ④의 마지막 조각, 아래 3개(⑥⑦⑧)는 반대 방향에서", { y: 6.45 });
  s.addNotes("2주 기준 그림의 Ⅱ 완주판 — 55장에서 화살표가 뒤집힌다.");
}

// ---------- S55 방향 전환 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 전환", type: "T7", title: "다음 주부터 — 아래에서 위로", n: 61, total: T, weekLabel: WK });
  const up = [["⑧ VFS", "unixRead — 12주"], ["⑦ Pager", "sqlite3PagerGet — 11주"], ["⑥ B-Tree", "페이지·셀 탐색 — 10주"]];
  up.forEach((u, i) => {
    const y = 4.85 - i * 1.35;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y, w: 3.6, h: 1.0, rectRadius: 0.08, fill: { color: LAYERS[7 - i].c }, shadow: shadow() });
    s.addText(u[0], { x: 3.4, y: y + 0.12, w: 3.6, h: 0.45, align: "center", fontFace: F, fontSize: 15.5, bold: true, color: i === 2 ? "FFFFFF" : (LAYERS[7 - i].darkTx ? "241D04" : "FFFFFF"), margin: 0 });
    s.addText(u[1], { x: 3.4, y: y + 0.58, w: 3.6, h: 0.32, align: "center", fontFace: MONO, fontSize: 10, color: i === 2 ? "EAF2FB" : (LAYERS[7 - i].darkTx ? "3E3208" : "EAF2FB"), margin: 0 });
    if (i < 2) arrow(p, s, 5.2, y - 0.02, 5.2, y - 0.33, { width: 3 });
  });
  arrow(p, s, 7.05, 5.35, 8.3, 5.35, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.35, y: 4.65, w: 4.1, h: 1.4, rectRadius: 0.08, fill: { color: LAYERS[3].c }, shadow: shadow() });
  s.addText("④ 플래너 (9주)", { x: 8.35, y: 4.8, w: 4.1, h: 0.45, align: "center", fontFace: F, fontSize: 15.5, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("where.c — 비용을 알아야\n명령어를 고른다", { x: 8.35, y: 5.28, w: 4.1, h: 0.68, align: "center", fontFace: F, fontSize: 11.5, color: "EAF2FB", margin: 0 });
  s.addText("읽는 방향의 반전: 파일에서 올라와 ④에서 합류", { x: 3.4, y: 1.3, w: 9.0, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  s.addText("9~12주는 아래 3계층을 거꾸로 올라 읽는다 — 왜?", { x: 3.4, y: 1.75, w: 9.0, h: 0.35, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  band(p, s, "같은 그림, 반대 화살표 — 다음 장에서 동기", { y: 6.2 });
  s.addNotes("반전 그림: 아래 3개 박스 + 9주 플래너로 올라가는 화살표. 색은 기준 그림 그대로.");
}

// ---------- S56 왜 반전인가 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 전환", type: "T7", title: "왜 반전인가 — 플래너는 B-Tree의 비용을 알아야", n: 62, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "9주 where.c의 질문", desc: "\"인덱스로 찾을까, 처음부터 훑을까?\" — 답이 aOp[]의 모양을 바꾼다 (7장 재연결)" },
    { lead: "비용의 원료는 아래에 있다", desc: "한 페이지 읽기의 값(디스크 I/O), B-Tree 깊이, 인덱스 셀 수 — ⑥⑦⑧를 모르면 추정 불가" },
    { lead: "그래서 거꾸로 올라간다", desc: "10주 B-Tree → 11주 Pager → 12주 VFS — 13주째 비로소 where.c가 완성된 그림을 얻는다" },
  ], { rowH: 1.18 });
  card(p, s, { x: MAR, y: 5.3, w: 12.33, h: 1.05, fill: C.accentSoft, title: "9주 첫 장 예고: 6주에서 비워둔 sqlite3WhereBegin 호출 자리를 다시 연다", tY: 5.55, ts: 15 });
  s.addNotes("동기 부여 장 — '아는 것'과 '결정하는 것'의 방향이 반대라는 논리.");
}

// ---------- S57 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 과제", type: "T7", title: "읽어볼 것 — func.c 전체, vdbeapi.c", n: 63, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "func.c 전체 (3,575줄 실측)", desc: "지금까지 배운 어휘로 정독 가능한 가장 큰 파일 — 등록부 19장부터 시작해 absFunc·minmax·printf를 찾아가며" },
    { lead: "vdbeapi.c (2,746줄 실측)", desc: "value/result API의 실제 구현 — 23~25장 계약의 반대편을 읽는다" },
    { lead: "읽기 순서 추천", desc: "① 19장 표의 낯익은 이름의 본체 찾기 ② 22장 해시 산술 직접 확인 ③ 34장 집계 하나 정독" },
  ], { rowH: 1.15 });
  band(p, s, "세 독 모두 '등록부를 지도 삼아' — 코드 전체가 아니라 경로 읽기", { y: 5.6 });
  s.addNotes("func.c 3,575줄 / vdbeapi.c 2,746줄 — wc -l 실측.");
}

// ---------- S58 정독 과제 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 과제", type: "T7", title: "정독 과제 — 나만의 함수 하나 추가해오기", n: 64, total: T, weekLabel: WK });
  const steps = [["① 본체", "helloFunc를 복제해\n이름·동작 변경 (8줄)"], ["② 등록", "FUNCTION(내함수, n, 0, 0, …)\n한 줄 추가"], ["③ 빌드", "make — 30초"], ["④ 확인", "SELECT로 성공·\n인자 에러 재현"], ["⑤ 보관", "git diff > myfunc.patch\n15주 재시연용"]];
  const bw = 2.32, gap = 0.18, y0 = 1.85, bh = 2.3;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: i === 0 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.16, y: y0 + 0.16, w: bw - 0.32, h: 0.42, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.16, y: y0 + 0.68, w: bw - 0.32, h: 1.45, fontFace: MONO, fontSize: 9.5, color: C.text, margin: 0, lineSpacingMultiple: 1.25 });
    if (i < 4) arrow(p, s, x + bw + 0.01, y0 + bh / 2, x + bw + gap - 0.01, y0 + bh / 2, { width: 2 });
  });
  card(p, s, { x: MAR, y: 4.55, w: 12.33, h: 1.05, fill: C.accentSoft, title: "재현 실습 — 시연 3호를 내 손으로: 아이디어 예) reverse(s) · sign(x) · shout(s)", tY: 4.8, ts: 15 });
  band(p, s, "다음 주 초 5분: 패치 1개 뽑아서 돌려보기 (4주 변경 1호와 같은 형식)", { y: 5.9 });
  s.addNotes("과제 채점은 '패치 파일 + 실행 캡처'. gcc 검증 팁(43장) 유인물에 포함.");
}

// ---------- S59 질의 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 — 4~7주 중 가장 헷갈리는 주", n: 65, total: T, weekLabel: WK });
  const votes = [["4주", "토크나이저", "CC_* 분류·완전 해시"], ["5주", "파서·Lemon", "규칙→액션·트리 구조"], ["6주", "코드 생성", "resolve·AddOp·레지스터"], ["7주", "VDBE", "opcode·커서·aMem"]];
  votes.forEach((v, i) => {
    const x = MAR + i * 3.12, y = 1.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 2.3, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: LAYERS[i + 1].c, width: 1.75 }, shadow: shadow() });
    s.addText(v[0], { x: x + 0.2, y: y + 0.22, w: 2.55, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: LAYERS[i + 1].c, margin: 0 });
    s.addText(v[1], { x: x + 0.2, y: y + 0.8, w: 2.55, h: 0.42, fontFace: F, fontSize: 15, bold: true, color: C.text, margin: 0 });
    s.addText(v[2], { x: x + 0.2, y: y + 1.3, w: 2.55, h: 0.7, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.2 });
  });
  s.addText("손 들기 투표 → 상위 1~2주를 중간고사 직전 보충 자료로", { x: MAR, y: 4.65, w: 12.33, h: 0.35, align: "center", fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  band(p, s, "9주 도입 재료로도 사용 — 헷갈리는 지점이 곧 반전 학습의 출발점", { y: 5.35 });
  s.addNotes("투표 결과는 다음 주 표지 직전 5분 복습에 반영.");
}

// ---------- S60 보충: 사용자 정의 정렬 (T2 ➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "보충", type: "T2", title: "보충: 사용자 정의 정렬 — collation도 같은 패턴 (➕)", n: 66, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "이름만: sqlite3_create_collation", desc: "정렬 비교 콜백(xCollSeq)을 이름으로 등록 — BINARY·NOCASE·RTRIM이 내장 3종" },
    { lead: "2주 회상: db->pDfltColl", desc: "openDatabase가 기본 정렬(BINARY)을 심었다 — 연결마다 사는 등록부라는 점까지 함수와 동일" },
    { lead: "차이는 호출 위치뿐", desc: "함수는 OP_Function이, collation은 정렬·인덱스 비교 지점이 부른다 — 등록(해시)+계약(콜백) 구조는 공유" },
  ], { rowH: 1.15 });
  band(p, s, "\"확장점 문법\" 하나를 오늘 배웠다 — VFS(12주)·vtab(13주)도 같은 문장으로 읽힌다", { y: 5.6 });
  s.addNotes("이름만 소개 규칙 준수 — create_collation은 sqlite3.h:6696행 참조.");
}

// ---------- S61 보충: 내장 함수 목록 훑기 (T2 ➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "보충", type: "T2", title: "보충: func.c에 뭐가 들어있나 — 낯익은 이름들 (➕)", n: 67, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, colW: [3.4, 2.6, 6.33], fs: 11.5, rowH: 0.5,
    head: ["분류", "대표 이름 (실측 등록부)", "비고"],
    rows: [
      ["수치·문자", "abs · round · sign · upper · lower · hex · unhex · replace · trim · substr · instr · concat · format/printf", "FUNCTION 계열"],
      ["조건·널", "coalesce · ifnull · iif · nullif · quote · unistr", "INLINE_FUNC 포함"],
      ["난수·정보", "random · randomblob · sqlite_version · last_insert_rowid · changes · total_changes", "VFUNCTION/DFUNCTION"],
      ["집계", "min · max · sum · total · avg · count · group_concat", "WAGGREGATE — 34장"],
      ["날짜·JSON·like", "date · time · datetime · strftime · json_* · like · glob", "date.c · json.c · like는 LIKEFUNC"],
    ],
  });
  s.addText("등록 매크로 118행(func.c 실측) + sqlite3WindowFunctions·RegisterDateTimeFunctions·RegisterJsonFunctions가 같은 표에 합류 (3554~3557행)", { x: MAR, y: 5.25, w: 12.33, h: 0.55, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  band(p, s, "shell에서 .schema 없이 만나던 이름들의 주소지가 전부 이 표 — 57장 정독의 지도", { y: 5.88 });
  s.addNotes("칼럼 2는 func.c 등록부 실측 발취. date/json은 타 파일에서 같은 해시로 들어온다는 점이 마지막 포인트.");
}

// ---------- S62 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "위에서 아래로, 끝 — 이제 아래에서 위로", n: 68, total: T, weekLabel: WK });
  s.addText("오늘 남은 질문: 나만의 함수, 무엇을 만들 것인가?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 등록부 118행 — 함수는 데이터다\n· 같은 파이프라인 — 4계층 무수정\n· diff 9줄 + make 30초 — 확장점의 Best", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: 쿼리 플래너와 비용 모델", { x: MAR, y: 4.3, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("8 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("9주 표지 예고 — where.c와 반전. 과제 패치 파일 리마인드로 마감.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week08_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 62 slides"));
