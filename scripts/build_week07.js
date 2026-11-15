// week07 deck — SQLite 소스 분석 강의 7주차 (72장) — VDBE: 바이트코드 가상머신
// 데이터: deck-data.json (3.54.1 실측), 발췌: sqlite/ 3.54.1 체크아웃 (읽기 전용)
// 실측 노트:
//  - 8개 opcode(OP_Init/Transaction/OpenRead/Integer/SeekRowid/Column/ResultRow/Halt)는
//    3.54.1 src/vdbe.c에서 전부 인라인 case로 확인(헬퍼 분리 없음) — T7 버전 노트 참조
//  - opcode 수 191 (grep -c '^#define OP_' opcodes.h, 루트 생성물 239줄)
//  - COMPUTED_GOTO 관련 심볼은 3.54.1 전체 0건 (3.44.0에서 제거)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "7주 — VDBE: 바이트코드 가상머신";

const lib = makeLib(p, { week: 7, foot: "SQLite 소스 분석 · 7주 — VDBE", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const RR = p.shapes.ROUNDED_RECTANGLE, LN = p.shapes.LINE;

// 로컬 헬퍼 ----------------------------------------------------------------
function mono(s, txt, x, y, w, h, o) { // 단일 문자열 모노 텍스트
  o = o || {};
  s.addText(txt, { x: x, y: y, w: w, h: h, fontSize: o.fs || 12.5, fontFace: MONO,
    color: o.color || C.txt, bold: !!o.bold, align: o.align || "left",
    valign: o.valign || "top", margin: 0, lineSpacingMultiple: 1.14 });
}
function lbl(s, txt, x, y, w, h, o) { // 단일 문자열 한글 텍스트
  o = o || {};
  s.addText(txt, { x: x, y: y, w: w, h: h, fontSize: o.fs || 12.5, fontFace: KR,
    color: o.color || C.txt, bold: !!o.bold, align: o.align || "left",
    valign: o.valign || "top", margin: 0, lineSpacingMultiple: 1.12 });
}
function chip(s, x, y, w, h, txt, o) { // 작은 라운드 칩 + 중앙 텍스트
  o = o || {};
  s.addShape(RR, { x: x, y: y, w: w, h: h, rectRadius: 0.05,
    fill: { color: o.fill || C.tint }, line: { color: o.line || C.lineC, width: o.lw || 0.7 } });
  s.addText(txt, { x: x + 0.06, y: y, w: w - 0.12, h: h, fontSize: o.fs || 12, fontFace: o.mono ? MONO : KR,
    color: o.color || C.txt, bold: !!o.bold, align: "center", valign: "middle", margin: 0 });
}
function hline(s, x1, y1, x2, y2, o) { // 두 점 잇는 선 (화살표 옵션)
  o = o || {};
  s.addShape(LN, { x: Math.min(x1, x2), y: Math.min(y1, y2),
    w: Math.abs(x2 - x1), h: Math.abs(y2 - y1),
    line: { color: o.c || C.mut, width: o.wd || 1.3,
      dashType: o.dash ? "dash" : "solid",
      endArrowType: o.noArrow ? "none" : "triangle" } });
}
// 좌측/우측으로 나갔다가 세로로 내려와 목표에 진입하는 팔꿈치 점프선
function elbow(s, x1, y1, x2, y2, midX, o) {
  o = o || {};
  const c = o.c || C.acc, wd = o.wd || 1.7, dt = o.dash ? "dash" : "solid";
  hline(s, x1, y1, midX, y1, { c: c, wd: wd, dash: o.dash, noArrow: true });
  s.addShape(LN, { x: midX, y: Math.min(y1, y2), w: 0, h: Math.abs(y2 - y1),
    line: { color: c, width: wd, dashType: dt } });
  const lft = x2 < midX;
  s.addShape(LN, { x: lft ? x2 : midX, y: y2, w: Math.abs(x2 - midX), h: 0,
    line: { color: c, width: wd, dashType: dt,
      beginArrowType: lft ? "triangle" : "none",
      endArrowType: lft ? "none" : "triangle" } });
}
// T5 추적 표준 레이아웃(높이 지정판) — lib.trace와 같은 모양에 o.h 파라미터 추가
// (lib.trace는 코드 카드 h가 3.6 고정 — 발췌 줄 수에 따라 여기서만 조절)
function trace2(s, o) {
  const sx = M, sw = 3.0, cw = W - 2 * M - sw - 0.4, h = o.h || 4.45;
  s.addText("호출 스택", { x: sx, y: 1.5, w: sw, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const n = o.stack.length, fh = 0.52, fg = 0.14, sy0 = 1.9;
  o.stack.forEach(function (f, i) {
    const y = sy0 + i * (fh + fg);
    const cur = f[2] === "cur";
    s.addShape(RR, { x: sx, y: y, w: sw, h: fh, rectRadius: 0.05, fill: { color: cur ? C.acc : (i % 2 ? C.tint2 : C.tint) }, line: { color: cur ? C.acc : C.lineC, width: cur ? 1.2 : 0.6 } });
    s.addText(f[0], { x: sx + 0.14, y: y + 0.03, w: sw - 0.28, h: 0.26, fontSize: 11.5, bold: true, fontFace: MONO, color: cur ? "FFFFFF" : C.txt, margin: 0 });
    s.addText(f[1], { x: sx + 0.14, y: y + 0.28, w: sw - 0.28, h: 0.22, fontSize: 9.5, fontFace: MONO, color: cur ? "FFF6E8" : C.mut, margin: 0 });
    if (i < n - 1) lib.arrowD(s, sx + 0.35, y + fh + 0.005, fg - 0.02);
  });
  lib.codeCard(s, { x: sx + sw + 0.4, y: 1.5, w: cw, h: h, file: o.file, lines: o.lines, caption: o.caption, fs: o.fs || 13 });
  if (o.step) {
    s.addShape(RR, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText("단계 " + o.step, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  }
}

// EXPLAIN 실측(3.54.1, 주석 포함 빌드) — 예시 쿼리 SELECT b FROM t WHERE a = 2
const EXPLAIN_MAIN = [
  ["addr opcode      p1 p2 p3 p4  p5 comment", 2],
  ["0    Init        0  7  0       0  Start at 7", 1],
  ["1    OpenRead    0  2  0  2    0  root=2 iDb=0; t", 1],
  ["2    Integer     2  1  0       0  r[1]=2", 1],
  ["3    SeekRowid   0  6  1       0  intkey=r[1]", 1],
  ["4    Column      0  1  2       0  r[2]= cursor 0 column 1", 1],
  ["5    ResultRow   2  1  0       0  output=r[2]", 1],
  ["6    Halt        0  0  0       0", 1],
  ["7    Transaction 0  0  1  0    1  usesStmtJournal=0", 1],
  ["8    Goto        0  1  0       0", 1]
];

// ============================================================ 1. T1 로드맵 (1~4)
(function () { // 1 — 다크 제목
  const s = lib.newSlide(true);
  lib.chrome(s, { dark: true });
  s.addText("SQLite 소스 분석 — 15주 코스 · P2 위에서 아래로", { x: M, y: 1.55, w: 9, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("VDBE —\n명령어를 실행하는 머신", { x: M, y: 2.05, w: 9.6, h: 1.95, fontSize: 46, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.05, margin: 0 });
  s.addText("7주 — 바이트코드 가상머신 · 지난주까지가 \"프로그램을 만드는\" 계층이었다면, 오늘은 그것을 돌린다", { x: M, y: 4.15, w: 10.6, h: 0.7, fontSize: 16, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(RR, { x: M, y: 5.05, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 5.05, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/vdbe.c · src/vdbeaux.c · src/vdbemem.c · ★opcodes.h(생성물)", { x: M, y: 5.9, w: 10.5, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("07", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("오늘의 한 문장: VDBE는 레지스터 기반 가상머신이고 sqlite3VdbeExec은 명령어 하나=case 하나인 큰 switch다. 6주 EXPLAIN 표가 오늘의 교재.");
})();

(function () { // 2 — 그림 A
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 7주", type: "T1 로드맵" });
  lib.diagramA(s, 7);
  lib.noteChip(s, M, 6.5, 11.0, "7주 = P2(위→아래)의 마지막 본계층 ⑤ — 다음 주 8주는 중간 정리와 첫 확장(함수 추가)");
  s.addNotes("지나온 주(1~6)는 진하게, 오늘 7주만 주황. P2가 다음 주로 끝난다는 점을 짚는다.");
})();

(function () { // 3 — 그림 B
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "8계층에서의 위치 — ⑤ VDBE", type: "T1 로드맵" });
  lib.diagramB(s, [4], "파일·함수명은 3.54.1 기준 — ⑤ VDBE: vdbe.c(실행기) vdbeaux.c(조립·정리) vdbemem.c(Mem) ★opcodes.h(생성물)");
  s.addNotes("⑤는 ④가 만든 명령 배열을 소비하고, 아래(⑥ B-Tree)로는 커서로만 내려간다. ★opcodes.h는 mkopcodeh.tcl이 vdbe.c를 스캔해 만든다.");
})();

(function () { // 4 — 지난주가 넘겨준 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 표의 한 줄이 case 하나", type: "T1 로드맵" });
  // 좌: 6주 a=2 코드화 회상
  lib.card(s, M, 1.5, 5.7, 3.9, C.tint2, C.lineC);
  lbl(s, "6주 — a = 2의 코드화 (회상)", M + 0.25, 1.68, 5.2, 0.32, { fs: 13.5, bold: true, color: C.pri });
  chip(s, M + 0.7, 2.14, 4.3, 0.5, "Expr  { TK_EQ,  a,  2 }", { mono: true, fs: 12.5, fill: "FFFFFF" });
  lib.arrowD(s, M + 2.85, 2.7, 0.32);
  mono(s, "sqlite3ExprCodeTarget() — src/expr.c", M + 0.7, 3.1, 4.3, 0.3, { fs: 12, color: C.mut, align: "center" });
  chip(s, M + 0.35, 3.5, 2.45, 0.46, "OP_Integer  r[1]=2", { mono: true, fs: 11.5 });
  chip(s, M + 2.95, 3.5, 2.45, 0.46, "OP_SeekRowid  0 6 1", { mono: true, fs: 11.5 });
  lbl(s, "a=2의 Eq 점프 대신 rowid 직행으로 바뀐 결정(9주 where.c)도 결국 이 배열의 모양", M + 0.25, 4.14, 5.2, 0.9, { fs: 12, color: C.mut });
  // 우: EXPLAIN 표
  lib.termCard(s, { x: 6.55, y: 1.5, w: 6.18, h: 3.9, title: "EXPLAIN SELECT b FROM t WHERE a = 2;  (3.54.1 실측)", fs: 12.5, lines: EXPLAIN_MAIN });
  lib.weekTrack(s, 7, "7주차 — P2 위에서 아래로(4~8주), 계층 ⑤ VDBE");
  s.addNotes("EXPLAIN 9줄 = vdbe.c의 case 9개. 오늘 강의는 이 표를 위에서(Init)부터 실행 순서대로 여는 것. addr 순서와 실행 순서가 다름에 주목시킨다.");
})();

// ============================================================ 2. 왜 VDBE인가 (5~14)
(function () { // 5 — 왜 바이트코드 ①
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "개념", title: "왜 바이트코드인가 ① — 트리 해석과 비교", type: "T2 개념" });
  lib.card(s, M, 1.55, 5.95, 4.35, C.tint2, C.lineC);
  lbl(s, "트리를 매번 해석하는 방식", M + 0.3, 1.75, 5.3, 0.35, { fs: 15, bold: true });
  lib.bullets(s, [
    "행마다 Select/Expr 트리를 다시 순회",
    "이름 해석·타입 판단이 매 실행마다 반복",
    "최적화 = 트리 노드를 실행 중에 계속 검사"
  ], M + 0.3, 2.3, 5.35, 3.3, { fs: 14, gap: 12 });
  lib.card(s, 6.85, 1.55, 5.9, 4.35, C.tint, C.pri);
  lbl(s, "바이트코드로 컴파일하는 방식 (SQLite)", 7.15, 1.75, 5.3, 0.35, { fs: 15, bold: true, color: C.pri });
  lib.bullets(s, [
    "prepare 1회 — 명령 배열 aOp[]로 확정",
    "step n회 — 배열을 순서대로만 실행",
    "명령어 재배치·삭제로 최적화 자유(9주)",
    "디버깅 도구가 \"프로그램 listing\"으로 쉬워짐"
  ], 7.15, 2.3, 5.3, 3.4, { fs: 14, gap: 10 });
  lib.noteChip(s, M, 6.2, 12.13, "SQL을 VM 프로그램으로 완전히 번역한 뒤 실행 — 3주 EXPLAIN 표가 곧 그 프로그램의 listing이었다");
  s.addNotes("같은 질의를 반복 실행할 때 해석 비용이 사라진다. 컴파일(prepare)과 실행(step)의 분리는 3주 API 수명주기와 동일한 그림.");
})();

(function () { // 6 — 왜 바이트코드 ②
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "개념", title: "왜 바이트코드인가 ② — prepare/step 분리의 실체", type: "T2 개념" });
  chip(s, M, 2.0, 2.5, 1.1, "SQL 텍스트\n\"SELECT b FROM t\nWHERE a = 2\"", { fs: 11.5, mono: false, fill: C.tint2 });
  lib.arrowR(s, 3.2, 2.55, 0.75);
  mono(s, "prepare", 3.13, 2.22, 0.84, 0.3, { fs: 10.5, color: C.mut, align: "center" });
  chip(s, 4.05, 1.9, 4.0, 1.3, "Vdbe 객체 — prepare ②③④·4~6주\naOp[9] · aMem[nMem] · apCsr[nCursor] · pc", { fs: 12, fill: C.tint, line: C.pri, bold: true });
  lib.arrowR(s, 8.15, 2.55, 0.75);
  mono(s, "step", 8.13, 2.22, 0.84, 0.3, { fs: 10.5, color: C.mut, align: "center" });
  chip(s, 9.0, 2.0, 3.1, 1.1, "sqlite3VdbeExec() ⑤ 오늘\nswitch(pOp->opcode)", { fs: 12, mono: true });
  hline(s, 10.55, 3.15, 10.55, 3.85, { c: C.acc, wd: 1.6 });
  chip(s, 8.7, 3.9, 3.7, 0.95, "SQLITE_ROW × n 행\n→ SQLITE_DONE", { fs: 12.5, fill: "FFFFFF" });
  hline(s, 6.05, 3.85, 6.05, 4.45, { c: C.mut, wd: 1.2, dash: true });
  lbl(s, "다음 step — 같은 프로그램, 저장된 pc부터 재개(28장)", 4.1, 4.5, 5.9, 0.35, { fs: 12, color: C.mut, align: "center" });
  lib.bullets(s, [
    "프로그램(객체)을 저장했다가 반복 실행 — 이것이 prepared statement의 정체",
    "트리 인터프리터였다면 \"문장 객체\"는 트리였을 것 — SQLite는 명령 배열이다"
  ], M, 5.25, 12.1, 1.4, { fs: 14, gap: 8 });
  s.addNotes("prepare가 만든 Vdbe가 그대로 sqlite3_stmt. step 호출마다 VdbeExec이 실행되며, 행 단위로 반환 후 재진입한다.");
})();

(function () { // 7 — 레지스터 머신 vs 스택 머신
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "개념", title: "레지스터 머신 vs 스택 머신 — VDBE는 레지스터", type: "T2 개념" });
  // 좌: 스택 머신
  lib.card(s, M, 1.5, 5.95, 4.55, C.tint2, C.lineC);
  lbl(s, "스택 머신 — JVM · CPython 계열", M + 0.28, 1.66, 5.4, 0.34, { fs: 14.5, bold: true });
  mono(s, "PUSH 2        ; 피연산자 적재\nPUSH col(b)   ; 피연산자 적재\nADD           ; pop 2개 → push 1개\nSTORE r1      ; pop → 저장", M + 0.28, 2.12, 3.3, 1.5, { fs: 12.5 });
  chip(s, 4.35, 2.3, 1.9, 0.4, "| 2 |   ← 스택", { mono: true, fs: 11, fill: "FFFFFF" });
  chip(s, 4.35, 2.78, 1.9, 0.4, "| b |", { mono: true, fs: 11, fill: "FFFFFF" });
  lib.bullets(s, [
    "피연산자를 주고받는 명령(push/pop)이 매연산 추가",
    "명령이 짧지만 개수가 많아진다"
  ], M + 0.28, 3.85, 5.35, 1.9, { fs: 13.5, gap: 8 });
  // 우: 레지스터 머신
  lib.card(s, 6.85, 1.5, 5.9, 4.55, C.tint, C.pri);
  lbl(s, "레지스터 머신 — SQLite VDBE", 7.13, 1.66, 5.3, 0.34, { fs: 14.5, bold: true, color: C.pri });
  mono(s, "Rowid   0 3 0    r[3]=t.rowid\nColumn  0 1 4    r[4]= cursor 0 column 1\nAdd     4 3 2    r[2]=r[4]+r[3]", 7.13, 2.12, 5.3, 1.05, { fs: 12.5 });
  chip(s, 7.13, 3.3, 1.55, 0.42, "r[2]=3", { mono: true, fs: 11.5, fill: "FFFFFF" });
  chip(s, 8.78, 3.3, 1.55, 0.42, "r[3]=1", { mono: true, fs: 11.5, fill: "FFFFFF" });
  chip(s, 10.43, 3.3, 1.75, 0.42, "r[4]='hello'", { mono: true, fs: 10.5, fill: "FFFFFF" });
  lib.bullets(s, [
    "피연산자가 즉시값 p1~p5 — push/pop 명령 불필요",
    "같은 연산의 명령 수가 적다 (실측: EXPLAIN a+b → 3개)",
    "EXPLAIN의 r[...] 주석이 레지스터 연산을 그대로 보여준다"
  ], 7.13, 3.9, 5.35, 1.9, { fs: 13.5, gap: 7 });
  lib.noteChip(s, M, 6.25, 12.13, "레지스터는 번호 하나(aMem 인덱스) — 6주 \"스택 없는 머신\"의 정체가 이것");
  s.addNotes("Lua VM도 레지스터 머신(15주 이식 사례). 우측 3줄은 SELECT a+b FROM t EXPLAIN 실측 발췌.");
})();

(function () { // 8 — Vdbe 객체 단면도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "구조", title: "Vdbe 객체 단면도 — 프로그램·레지스터·커서·pc", type: "T4 구조" });
  lib.card(s, M, 1.5, 8.35, 5.15, C.tint2, C.lineC);
  lbl(s, "struct Vdbe  (src/vdbeInt.h) — sqlite3_stmt*의 정체", M + 0.28, 1.66, 7.6, 0.34, { fs: 14, bold: true, color: C.pri, mono: false });
  // db
  chip(s, M + 0.3, 2.14, 1.15, 0.44, "db", { mono: true, fs: 12.5, fill: "FFFFFF" });
  lbl(s, "소유한 연결 — 2주 struct sqlite3", M + 1.6, 2.2, 5.5, 0.34, { fs: 12, color: C.mut });
  hline(s, M + 0.3, 2.78, M + 8.05, 2.78, { noArrow: true, c: C.lineC, wd: 1 });
  // aOp
  mono(s, "aOp[nOp]", M + 0.3, 2.92, 1.7, 0.3, { fs: 12.5, bold: true });
  lbl(s, "프로그램 — 명령 배열 (예시: 9개)", M + 2.1, 2.92, 5.5, 0.3, { fs: 12, color: C.mut });
  const ops = ["0 Init", "7 Trans", "8 Goto", "1 OpenRead", "2 Integer", "3 SeekRowid", "4 Column", "5 ResultRow", "6 Halt"];
  ops.forEach(function (t, i) {
    chip(s, M + 0.3 + i * 0.84, 3.3, 0.78, 0.4, t, { mono: true, fs: 8.5, fill: "FFFFFF" });
  });
  // aMem
  mono(s, "aMem[nMem]", M + 0.3, 3.92, 2.0, 0.3, { fs: 12.5, bold: true });
  lbl(s, "레지스터 — Mem 셀 배열", M + 2.35, 3.92, 5.0, 0.3, { fs: 12, color: C.mut });
  chip(s, M + 0.3, 4.28, 1.7, 0.42, "r[1] = 2", { mono: true, fs: 11.5, fill: "FFFFFF" });
  chip(s, M + 2.1, 4.28, 1.9, 0.42, "r[2] = 'world'", { mono: true, fs: 11.5, fill: "FFFFFF" });
  // apCsr
  mono(s, "apCsr[nCursor]", M + 0.3, 4.88, 2.3, 0.3, { fs: 12.5, bold: true });
  lbl(s, "커서 슬롯 — VdbeCursor*", M + 2.7, 4.88, 5.0, 0.3, { fs: 12, color: C.mut });
  chip(s, M + 0.3, 5.24, 2.5, 0.42, "0: t (root 2)", { mono: true, fs: 11.5, fill: "FFFFFF" });
  chip(s, M + 2.9, 5.24, 1.5, 0.42, "1: (닫힘)", { mono: true, fs: 11.5, fill: "FFFFFF" });
  // pc
  chip(s, M + 0.3, 5.84, 0.85, 0.44, "pc", { mono: true, fs: 12.5, fill: "FFFFFF" });
  lbl(s, "다음에 실행할 명령 번호 — ResultRow 직후엔 6", M + 1.3, 5.9, 6.2, 0.34, { fs: 12, color: C.mut });
  // 우측 주석
  lib.bullets(s, [
    "prepare(②~④, 6주)가 aOp·aMem 크기·커서 슬롯 수를 정한다",
    "sqlite3VdbeExec(⑤, 오늘)이 pc를 움직이며 소비한다",
    "sqlite3_stmt*는 사실 이 구조체 포인터 — 불투명 타입의 실체(2주)"
  ], 9.25, 2.0, 3.5, 3.6, { fs: 13, gap: 12 });
  lbl(s, "파일·필드명은 3.54.1 기준", 9.25, 6.25, 3.5, 0.3, { fs: 11.5, color: C.mut });
  s.addNotes("aOp/aMem/apCsr/pc 네 가지가 오늘의 등장인물 전부. 8주에 OP_Function 표시가 추가된 판으로 재사용할 그림.");
})();

(function () { // 9 — struct VdbeOp
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "struct VdbeOp — 명령어 하나의 모양", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.55, file: "src/vdbe.h : struct VdbeOp", fs: 13, lines: [
    ["struct VdbeOp {", 0],
    ["  u8 opcode;          /* What operation to perform */", 1],
    ["  signed char p4type; /* One of the P4_xxx constants for p4 */", 0],
    ["  u16 p5;             /* Fifth parameter is an unsigned 16-bit int */", 0],
    ["  int p1;             /* First operand */", 0],
    ["  int p2;             /* Second parameter (often the jump dest) */", 1],
    ["  int p3;             /* The third parameter */", 0],
    ["  union p4union {     /* fourth parameter */", 1],
    ["    int i;                 /* Integer value if p4type==P4_INT32 */", 0],
    ["    void *p;               /* Generic pointer */", 0],
    ["    char *z;               /* Pointer to data for string types */", 0],
    ["    FuncDef *pFunc;        /* Used when p4type is P4_FUNCDEF */", 0],
    ["    ...                    /* KeyInfo, VTable, SubProgram, Table ... */", 2],
    ["  } p4;", 0],
    ["};  /* + zComment(EXPLAIN 주석·조건부), nExec/nCycle(SCANSTATUS) */", 2]
  ], caption: "EXPLAIN의 addr/opcode/p1~p5/p4 열이 필드와 1:1 — 발췌는 선언 그대로" });
  lib.bullets(s, [
    "opcode 1바이트 + 즉시값 p1~p5 — 191종(14장)",
    "p2는 점프 명령에서 목적지 addr",
    "p4만 타입이 가변(p4type 판별) — 다음 장"
  ], 9.25, 1.9, 3.5, 3.2, { fs: 13, gap: 12 });
  s.addNotes("명령 하나가 구조체 하나. EXPLAIN 열 이름과 필드 이름이 같음을 화면에서 대조시킨다.");
})();

(function () { // 10 — p4의 union
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "p4의 union — 같은 필드가 값이기도 포인터이기도", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 7.0, h: 4.55, file: "src/vdbe.h : union p4union", fs: 12.5, lines: [
    ["union p4union {     /* fourth parameter */", 0],
    ["  int i;                 /* Integer if p4type==P4_INT32 */", 0],
    ["  char *z;               /* string data (char array) */", 0],
    ["  FuncDef *pFunc;        /* Used when p4type is P4_FUNCDEF */", 1],
    ["  sqlite3_context *pCtx; /* Used when p4type is P4_FUNCCTX */", 0],
    ["  CollSeq *pColl;        /* Used when p4type is P4_COLLSEQ */", 0],
    ["  KeyInfo *pKeyInfo;     /* Used when p4type is P4_KEYINFO */", 0],
    ["  VTable *pVtab;         /* Used when p4type is P4_VTAB */", 0],
    ["  SubProgram *pProgram;  /* P4_SUBPROGRAM (trigger) */", 0],
    ["  Table *pTab;           /* Used when p4type is P4_TABLE */", 0],
    ["  Index *pIdx;           /* Used when p4type is P4_INDEX */", 0],
    ["} p4;", 0]
  ], caption: "p4type이 판별자인 태그드 유니온 — C에서 흔한 패턴" });
  lib.termCard(s, { x: 7.85, y: 1.5, w: 4.88, h: 3.15, title: "EXPLAIN p4 열 실측 (3.54.1)", fs: 12, lines: [
    ["OpenRead   p4=2       P4_INT32 (열 개수)", 1],
    ["AggStep    sum(1)     P4_FUNCDEF", 1],
    ["Insert     t          P4_TABLE", 1],
    ["MakeRecord DB         affinity 문자열", 1],
    ["Column     (없음)     P4_NOTUSED", 2]
  ] });
  lib.noteChip(s, 7.85, 4.85, 4.88, "8주 OP_Function의 xSFunc가 바로 p4.pFunc — 41장 심화에서 미리 본다");
  s.addNotes("VDBE가 함수·테이블·인덱스 객체를 직접 들고 다니는 통로가 p4. 8주 함수 추가 시연의 EXPLAIN 관찰 포인트.");
})();

(function () { // 11 — struct Mem
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "struct Mem — 동적 타입 셀이 곧 레지스터", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.55, file: "src/vdbeInt.h : struct sqlite3_value (== Mem)", fs: 13, lines: [
    ["/* vdbe.h */ typedef struct sqlite3_value Mem;", 2],
    ["struct sqlite3_value {", 0],
    ["  union MemValue {", 1],
    ["    double r;    /* Real value used when MEM_Real is set in flags */", 0],
    ["    i64 i;       /* Integer value used when MEM_Int is set in flags */", 0],
    ["    ...", 2],
    ["  } u;", 0],
    ["  char *z;      /* String or BLOB value */", 1],
    ["  int n;        /* Number of characters in string value */", 0],
    ["  u16 flags;    /* Some combination of MEM_Null, MEM_Str, MEM_Dyn... */", 1],
    ["  u8  enc;      /* SQLITE_UTF8, SQLITE_UTF16BE, SQLITE_UTF16LE */", 0],
    ["  ...           /* db, zMalloc, xDel 등 소유권·할당 멤버 */", 2],
    ["};", 0]
  ], caption: "flags가 지금의 타입, u/z가 값 — Mem 하나가 SQL 값 전체를 표현한다" });
  lib.bullets(s, [
    "aMem[]의 한 칸 = Mem 하나 = 레지스터 하나",
    "sqlite3_value*와 같은 구조체 — API가 그대로 노출",
    "인코딩(enc)까지 셀 안에 — UTF-16 변환은 필요할 때(66장)"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("SQL의 동적 타입이 구조체에 그대로 드러난다. column_text(29장)가 이 셀을 문자열로 바꿔 돌려준다.");
})();

(function () { // 12 — MEM_* 플래그 표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "MEM_* 플래그 — 값의 타입은 비트 조합", type: "T3 코드" });
  const rows = [
    ["MEM_Null", "0x0001", "SQL NULL", "(값 없음)"],
    ["MEM_Str", "0x0002", "문자열", "z, n"],
    ["MEM_Int", "0x0004", "정수", "u.i"],
    ["MEM_Real", "0x0008", "실수", "u.r"],
    ["MEM_Blob", "0x0010", "바이트열", "z, n"],
    ["MEM_IntReal", "0x0020", "정수로 저장된 실수", "u.i"]
  ];
  chip(s, M, 1.55, 2.3, 0.42, "플래그", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 2.38, 1.55, 1.1, 0.42, "값", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 3.56, 1.55, 2.2, 0.42, "의미", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 5.84, 1.55, 1.6, 0.42, "값의 위치", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  rows.forEach(function (r, i) {
    const y = 2.05 + i * 0.52;
    mono(s, r[0], M, y, 2.3, 0.42, { fs: 12.5, bold: true, valign: "middle" });
    mono(s, r[1], M + 2.38, y, 1.1, 0.42, { fs: 12.5, color: C.mut, valign: "middle" });
    lbl(s, r[2], M + 3.56, y, 2.2, 0.42, { fs: 12.5, valign: "middle" });
    mono(s, r[3], M + 5.84, y, 1.6, 0.42, { fs: 12, color: C.mut, valign: "middle" });
  });
  lib.card(s, 8.2, 1.55, 4.53, 2.5, C.tint2, C.lineC);
  lbl(s, "조합 규칙 (vdbeInt.h 주석)", 8.45, 1.7, 4.0, 0.32, { fs: 13, bold: true, color: C.pri });
  lib.bullets(s, [
    "MEM_Str는 MEM_Int·MEM_Real와 공존 — 값 + 문자열 캐시",
    "MEM_Str ↔ MEM_Blob·MEM_Null은 상호 배타",
    "없는 표현은 읽을 때 즉석 생성(vdbemem.c)"
  ], 8.45, 2.12, 4.1, 1.85, { fs: 12.5, gap: 6 });
  lib.card(s, 8.2, 4.25, 4.53, 2.0, C.tint2, C.lineC);
  lbl(s, "보조 비트", 8.45, 4.4, 4.0, 0.32, { fs: 13, bold: true, color: C.pri });
  mono(s, "MEM_Term    z가 NUL 종료\nMEM_Dyn/Static/Ephem  z 소유권\nMEM_FromBind  bind에서 온 값\nMEM_Zero     blob 뒤 0 패딩", 8.45, 4.8, 4.1, 1.4, { fs: 11.5, color: C.mut });
  s.addNotes("flags 비트 = SQL 타입 + 저장/소유권 정보. 하나의 값이 여러 표현을 동시에 갖는 점이 형변환(30장)의 핵심.");
})();

(function () { // 13 — struct VdbeCursor
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "struct VdbeCursor — B-Tree로 가는 문", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.55, file: "src/vdbeInt.h : struct VdbeCursor", fs: 12.5, lines: [
    ["struct VdbeCursor {", 0],
    ["  u8 eCurType;       /* One of the CURTYPE_* values */", 0],
    ["  i8 iDb;            /* Index of cursor database in db->aDb[] */", 0],
    ["  u8 nullRow;        /* True if pointing to a row with no data */", 0],
    ["  u8 isTable;        /* True for rowid tables. False for indexes */", 1],
    ["  ...", 2],
    ["  union {", 0],
    ["    BtCursor *pCursor;      /* CURTYPE_BTREE: Btree cursor */", 1],
    ["    sqlite3_vtab_cursor *pVCur; /* CURTYPE_VTAB: Vtab cursor */", 0],
    ["    VdbeSorter *pSorter;    /* CURTYPE_SORTER: Sorter object */", 0],
    ["  } uc;", 0],
    ["  ...", 2],
    ["  Pgno pgnoRoot;     /* Root page of the open btree cursor */", 1],
    ["  u32 payloadSize;   /* Total number of bytes in the record */", 0],
    ["  const u8 *aRow;    /* Data for current row, if all on one page */", 0],
    ["};  /* + aType[]: 레코드 헤더 해독 캐시 (OP_Column이 사용) */", 2]
  ], caption: "커서 = 테이블/인덱스 1개 + 현재 위치 — uc.pCursor가 ⑥ B-Tree 문(10주)" });
  lib.bullets(s, [
    "커서 종류 4가지가 한 구조체로 — B-Tree·vtab·sorter·pseudo",
    "CURTYPE_VTAB은 13주 가상테이블의 자리",
    "OP_Column의 디코드 캐시(aType/aOffset)도 커서 안에"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("VDBE가 아래 계층을 만나는 유일한 창. 10주 BtCursor, 13주 vtab 커서로 이 구조체가 계속 재등장한다.");
})();

(function () { // 14 — ★opcodes.h 실측
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "★opcodes.h — 번호는 만들어지는 것", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.15, h: 3.35, title: "루트 opcodes.h (빌드 생성물) — 머리와 발췌", fs: 12, lines: [
    ["/* Automatically generated.  Do not edit */", 2],
    ["/* See the tool/mkopcodeh.tcl script for details */", 2],
    ["#define OP_Savepoint       0", 1],
    ["#define OP_Transaction     2", 1],
    ["#define OP_Init            8 /* jump0, synopsis: Start at P2 */", 1],
    ["#define OP_SeekRowid      29 /* jump0, synopsis: intkey=r[P3] */", 0],
    ["#define OP_Integer        72 /* synopsis: r[P2]=P1 */", 0],
    ["#define OP_Column         95 /* r[P3]=PX cursor P1 column P2 */", 0],
    ["#define OP_OpenRead      113 /* synopsis: root=P2 iDb=P3 */", 0]
  ] });
  lib.card(s, 8.0, 1.5, 4.73, 3.35, C.tint, C.pri);
  s.addText("191", { x: 8.2, y: 1.7, w: 4.3, h: 1.5, fontSize: 76, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  mono(s, "$ grep -c '^#define OP_' opcodes.h\n191", 8.25, 3.35, 4.3, 0.62, { fs: 12, color: C.mut });
  lbl(s, "opcode 수 (3.54.1 실측) — 번호 0~190 · 파일 239줄", 8.25, 4.05, 4.3, 0.6, { fs: 12, color: C.mut });
  chip(s, M, 5.1, 3.9, 0.5, "vdbe.c의 \"case OP_\" 라인 스캔", { fs: 12, mono: true });
  lib.arrowR(s, 4.6, 5.35, 0.7);
  chip(s, 5.4, 5.1, 2.7, 0.5, "tool/mkopcodeh.tcl", { fs: 12, mono: true });
  lib.arrowR(s, 8.2, 5.35, 0.7);
  chip(s, 9.0, 5.1, 3.7, 0.5, "★opcodes.h (번호 부여)", { fs: 12, mono: true, fill: C.accSoft, line: C.acc });
  lib.noteChip(s, M, 5.95, 12.13, "\"생성물은 손대지 않는다\"(1주) — case 순서는 무의미하고 점프 계열이 번호 앞쪽에 모인다(SQLITE_MX_JUMP_OPCODE=65)");
  s.addNotes("191은 이 덱 제작 시 실측한 값. opcode를 추가하려면 vdbe.c에 case를 추가하고 다시 생성해야 한다(69장 예비).");
})();

// ============================================================ 3. 추적 (15~28)
(function () { // 15 — sqlite3VdbeExec 루프 골격
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "sqlite3VdbeExec — 디스패처의 전부", type: "T5 추적" });
  lib.trace(s, {
    stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["case OP_*", "vdbe.c — switch 안"]
    ],
    file: "src/vdbe.c : sqlite3VdbeExec() 루프 골격",
    lines: [
      ["int sqlite3VdbeExec(", 0],
      ["  Vdbe *p                    /* The VDBE */", 0],
      ["){", 0],
      ["  Op *aOp = p->aOp;   /* Copy of p->aOp */", 1],
      ["  Op *pOp = aOp;      /* Current operation */", 0],
      ["  ...", 2],
      ["  Mem *aMem = p->aMem;   /* Copy of p->aMem */", 0],
      ["  /*** INSERT STACK UNION HERE ***/", 2],
      ["  for(pOp=&aOp[p->pc]; 1; pOp++){", 1],
      ["    /* Errors are detected by individual opcodes, ... */", 0],
      ["    switch( pOp->opcode ){", 1],
      ["      /* 이 아래 case 하나하나가 명령어 하나다 */", 2]
    ],
    fs: 12.5,
    caption: "골격이 전부 — aOp/aMem을 지역변수로 두고, pc에서 시작해 pOp++로 진행"
  });
  s.addNotes("루프 몸통에 특별한 게 없다: fetch(pOp=&aOp[pc]) → switch → pOp++. 점프 case만 pOp를 바꾼다. vdbe.c 약 9,300줄의 대부분이 이 switch의 case들.");
})();

(function () { // 16 — 컴퓨티드 goto 이야기 (버전 노트)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "컴퓨티드 goto 이야기 — 그리고 -O0 경고", type: "T5 추적" });
  lib.codeCard(s, { x: M, y: 1.5, w: 6.7, h: 3.5, file: "src/vdbe.c : 디스패처와 점프 (3.54.1)", fs: 12.5, lines: [
    ["  for(pOp=&aOp[p->pc]; 1; pOp++){", 0],
    ["    ...", 2],
    ["    switch( pOp->opcode ){   /* 순수 C switch */", 1],
    ["      case OP_Init: ...", 0],
    ["    }", 0],
    ["  }", 0],
    ["  /* 점프는 이렇게 구현된다: */", 2],
    ["jump_to_p2:", 0],
    ["  pOp = &aOp[pOp->p2 - 1];", 1],
    ["  goto check_for_interrupt;", 0]
  ], caption: "3.54.1의 디스패처는 언제나 순수 switch다" });
  lib.termCard(s, { x: 7.55, y: 1.5, w: 5.18, h: 1.85, title: "버전 실측", fs: 12.5, lines: [
    ["$ grep -rn 'COMPUTED_GOTO' src/ tool/ | wc -l", 0],
    ["0", 1],
    ["(SQLITE_OMIT_COMPUTED_GOTO 매크로도 부재)", 2]
  ] });
  lib.card(s, 7.55, 3.55, 5.18, 2.6, C.tint2, C.lineC);
  lbl(s, "옛이야기 → 현재", 7.8, 3.7, 4.6, 0.32, { fs: 13, bold: true, color: C.pri });
  lib.bullets(s, [
    "과거: case들을 레이블 주소 테이블로 바꾸는 computed goto 디스패치가 있었다",
    "3.44.0(2023-11)에서 제거 — 이후 항상 switch",
    "그래서 지금은 gdb next가 case마다 멈춘다(53장)"
  ], 7.8, 4.1, 4.7, 1.95, { fs: 12.5, gap: 6 });
  lib.noteChip(s, M, 6.3, 12.13, "-O0 경고는 여전히 필수 — 최적화 빌드는 switch 통합·인라인으로 next가 case를 건너뛴다 (시연 50장)");
  s.addNotes("구버전 교재/문서에서 SQLITE_OMIT_COMPUTED_GOTO를 언급하면 3.44.0 제거를 알려준다. -O0은 computed goto 때문이 아니라 최적화-간섭 때문에 여전히 필요.");
})();

(function () { // 17 — 실행 흐름 예고
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "실행 흐름 예고 — 텍스트 순서 ≠ 실행 순서", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.6, h: 4.35, title: "EXPLAIN (addr 순) + 실행 순서 배지", fs: 12.5, lines: [
    ["addr opcode        p1 p2 p3   실행 순서", 2],
    ["0    Init          0  7  0    (1)  p2=7로 점프", 1],
    ["7    Transaction   0  0  1    (2)  트랜잭션 시작", 1],
    ["8    Goto          0  1  0    ->   본문(pc1)으로", 0],
    ["1    OpenRead      0  2  0    (3)  커서 0 = root 2", 1],
    ["2    Integer       2  1  0    (4)  r[1] = 2", 1],
    ["3    SeekRowid     0  6  1    (5)  rowid=r[1] 탐색", 1],
    ["4    Column        0  1  2    (6)  r[2] = b 열", 1],
    ["5    ResultRow     2  1  0    (7)  산출 행 = r[2]", 1],
    ["6    Halt          0  0  0    (8)  종료·자동 커밋", 1]
  ] });
  lib.bullets(s, [
    "머리(Init·Transaction·Goto)가 프로그램 앞뒤로 감싼다 — 6주 FinishCoding의 결과",
    "본문은 OpenRead부터 Halt까지 addr 1~6",
    "다음 8장에서 case 하나씩, 실행 순서대로"
  ], 8.5, 1.9, 4.2, 3.6, { fs: 13.5, gap: 12 });
  s.addNotes("Init이 7로 점프, Transaction 뒤 Goto가 1로 되돌린다. 26장 대형 그림의 요약판.");
})();

(function () { // 18 — ① OP_Init
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "① OP_Init — 프로그램 진입 점프", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 8", stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["case OP_Init", "vdbe.c — switch"]
    ],
    file: "src/vdbe.c : case OP_Init",
    lines: [
      ["case OP_Init: {          /* jump0 */", 0],
      ["  int i;", 0],
      ["  /* If the P4 argument is not NULL, then it must be", 0],
      ["  ** an SQL comment string. */", 0],
      ["  assert( pOp->p4.z==0 || strncmp(pOp->p4.z, \"-\" \"- \", 3)==0 );", 0],
      ["", 0],
      ["  /* OP_Init is always instruction 0 */", 0],
      ["  assert( pOp==p->aOp || pOp->opcode==OP_Trace );", 1],
      ["  ...   /* SQLITE_TRACE_STMT 트레이스 콜백 (생략) */", 2],
      ["  assert( pOp->p2>0 );", 0],
      ["  ...   /* OP_Once 리셋(47장 심화) 후 */", 2],
      ["  goto jump_to_p2;   /* p2(=7)로: 진짜 시작으로 점프 */", 1]
    ],
    fs: 12.5,
    caption: "0번 명령 — 트레이스 알림 후 p2가 가리키는 곳에서 프로그램이 시작된다"
  });
  s.addNotes("p4.z는 '-- SQL 주석' 문자열. 실행 카운터(aCounter)도 여기서 올라간다. jump_to_p2는 pOp=&aOp[p2-1].");
})();

(function () { // 19 — ② OP_Transaction
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "② OP_Transaction — 트랜잭션 시작", type: "T5 추적" });
  trace2(s, {
    h: 3.9,
    step: "2 / 8", stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["sqlite3BtreeBeginTrans()", "btree.c — ⑥ 계층"]
    ],
    file: "src/vdbe.c : case OP_Transaction",
    lines: [
      ["case OP_Transaction: {", 0],
      ["  Btree *pBt;", 0],
      ["  int iMeta = 0;", 0],
      ["", 0],
      ["  assert( p->bIsReader );", 0],
      ["  assert( p->readOnly==0 || pOp->p2==0 );", 1],
      ["  assert( pOp->p2>=0 && pOp->p2<=2 );", 0],
      ["  ...   /* query_only 검사 등 (생략) */", 2],
      ["  pDb = &db->aDb[pOp->p1];", 0],
      ["  pBt = pDb->pBt;", 0],
      ["  if( pBt ){", 0],
      ["    rc = sqlite3BtreeBeginTrans(pBt, pOp->p2, &iMeta);", 1]
    ],
    fs: 12.5,
    caption: "p2 = 쓰기 여부 — 예시 SELECT는 p2=0(읽기). ⑦ Pager·저널은 11주"
  });
  s.addNotes("EXPLAIN의 Transaction 0 0 1에서 두 번째 0이 읽기 트랜잭션. ⑥ B-Tree 계층 첫 호출 — 커서와 함께 아래 계층 접촉의 시작.");
})();

(function () { // 20 — ③ OP_OpenRead
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "③ OP_OpenRead — 커서 슬롯에 B-Tree 커서", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 8", stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["sqlite3BtreeCursor()", "btree.c — ⑥ 계층"]
    ],
    file: "src/vdbe.c : case OP_OpenRead",
    lines: [
      ["case OP_OpenRead:            /* ncycle */", 0],
      ["case OP_OpenWrite:", 0],
      ["  ...   /* 읽기 전용 검사 (생략) */", 2],
      ["  p2 = (u32)pOp->p2;      /* 루트 페이지 번호! */", 1],
      ["  iDb = pOp->p3;", 0],
      ["  pDb = &db->aDb[iDb];", 0],
      ["  ...", 2],
      ["  pCur = allocateCursor(p, pOp->p1, nField, CURTYPE_BTREE);", 1],
      ["  pCur->pgnoRoot = p2;", 0],
      ["  rc = sqlite3BtreeCursor(pX, p2, wrFlag, pKeyInfo,", 0],
      ["                          pCur->uc.pCursor);", 1],
      ["  pCur->isTable = pOp->p4type!=P4_KEYINFO;", 0]
    ],
    fs: 12.5,
    caption: "apCsr[p1] 슬롯에 커서 배치 — 예시: 커서 0, root=2(EXPLAIN 주석으로 확인)"
  });
  s.addNotes("p2=루트 페이지(10주 파일 단면도의 페이지 2), p4=열 개수(P4_INT32). 인덱스면 p4가 KeyInfo가 되고 isTable=0.");
})();

(function () { // 21 — ④ OP_Integer
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "④ OP_Integer — 가장 단순한 case", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 8", stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["out2Prerelease()", "vdbe.c — 헬퍼"]
    ],
    file: "src/vdbe.c : case OP_Integer (전체)",
    lines: [
      ["case OP_Integer: {         /* out2 */", 0],
      ["  pOut = out2Prerelease(p, pOp);", 0],
      ["  pOut->u.i = pOp->p1;", 1],
      ["  break;", 0],
      ["}", 0],
      ["", 0],
      ["/* EXPLAIN:  Integer  2  1  0      r[1]=2", 2],
      ["              p1=2 → aMem[p2=1].u.i 에 저장 */", 2]
    ],
    fs: 12.5,
    caption: "다섯 줄 — p1 상수를 레지스터 p2에 올린다. 이것이 시연에서 aMem[1].u.i=2가 되는 순간"
  });
  s.addNotes("out2Prerelease는 p2 레지스터(Mem)를 초기화하고 pOut으로 돌려주는 헬퍼 — out2 속성 명령의 공통 전처리. gdb display p->aMem[1].u.i의 값이 2로 바뀌는 지점.");
})();

(function () { // 22 — ⑤ OP_SeekRowid
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "⑤ OP_SeekRowid — rowid로 B-Tree 직행", type: "T5 추적" });
  lib.trace(s, {
    step: "5 / 8", stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["sqlite3BtreeTableMoveto()", "btree.c — ⑥ 계층"]
    ],
    file: "src/vdbe.c : case OP_SeekRowid",
    lines: [
      ["case OP_SeekRowid: {   /* jump0, in3, ncycle */", 0],
      ["  pIn3 = &aMem[pOp->p3];   /* r[1] = 2 */", 0],
      ["  ...   /* 정수 아니면 변환, 안 되면 점프 (생략) */", 2],
      ["  /* Fall through into OP_NotExists */", 0],
      ["  /* no break */ deliberate_fall_through", 2],
      ["case OP_NotExists:     /* jump, in3, ncycle */", 0],
      ["  iKey = pIn3->u.i;", 1],
      ["notExistsWithKey:", 0],
      ["  pC = p->apCsr[pOp->p1];", 0],
      ["  rc = sqlite3BtreeTableMoveto(pCrsr, iKey, 0, &res);", 1],
      ["  pC->cacheStatus = CACHE_STALE;", 0],
      ["  if( res!=0 ){ ... goto jump_to_p2; }  /* 없으면 (8)로 */", 1]
    ],
    fs: 12.5,
    caption: "r[1]=2를 intkey로 ⑥ B-Tree 탐색 — 10주에서 이 함수 안으로. fall-through 표기는 3.19+ 관용구"
  });
  s.addNotes("예시 쿼리의 심장. 못 찾으면 p2=6(Halt)로 점프해 빈 결과로 종료. sqlite3BtreeTableMoveto는 구 MoveTo 개명 계열(10주 버전 노트).");
})();

(function () { // 23 — ⑥ OP_Column
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "⑥ OP_Column — 레코드 디코드 → Mem", type: "T5 추적" });
  lib.trace(s, {
    step: "6 / 8", stack: [
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["sqlite3BtreePayloadSize()", "btree.c — ⑥ 계층"]
    ],
    file: "src/vdbe.c : case OP_Column (골격)",
    lines: [
      ["case OP_Column: {            /* ncycle */", 0],
      ["  Mem *pDest;  /* Where to write the extracted value */", 0],
      ["  ...", 2],
      ["  pC = p->apCsr[pOp->p1];", 1],
      ["  p2 = (u32)pOp->p2;", 0],
      ["  if( pC->cacheStatus!=p->cacheCtr ){  /*OPTIM-IF-FALSE*/", 0],
      ["    ...", 2],
      ["    pC->payloadSize = sqlite3BtreePayloadSize(pCrsr);", 1],
      ["    ...   /* 헤더의 serial type 배열 해독 → aOffset[] */", 2],
      ["  }", 0],
      ["  ...", 2],
      ["  pDest = &aMem[pOp->p3];   /* r[2] = 'world' 완성 */", 1]
    ],
    fs: 12.5,
    caption: "커서가 가리키는 레코드(10주 포맷)에서 p2번 열을 꺼내 aMem[p3]에 — r[2]='world'"
  });
  s.addNotes("레코드 = 헤더(serial type 배열) + 값 본문. 해독 결과는 커서 안 aType/aOffset에 캐시된다(같은 행의 다른 열 읽기는 반복 해독 없음). 시연에서 r[2].z가 'world'가 되는 지점.");
})();

(function () { // 24 — ⑦ OP_ResultRow
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "⑦ OP_ResultRow — 산출 행 등록 후 복귀", type: "T5 추적" });
  lib.trace(s, {
    step: "7 / 8", stack: [
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["case OP_ResultRow", "vdbe.c — switch"],
      ["(SQLITE_ROW 반환)", "vdbeapi.c로 복귀"]
    ],
    file: "src/vdbe.c : case OP_ResultRow",
    lines: [
      ["case OP_ResultRow: {", 0],
      ["  assert( p->nResColumn==pOp->p2 );", 0],
      ["  assert( pOp->p1>0 || CORRUPT_DB );", 0],
      ["  ...", 2],
      ["  p->cacheCtr = (p->cacheCtr + 2)|1;  /* 커서 캐시 무효화 */", 0],
      ["  p->pResultRow = &aMem[pOp->p1];", 1],
      ["  ...", 2],
      ["  p->pc = (int)(pOp - aOp) + 1;", 1],
      ["  rc = SQLITE_ROW;", 1],
      ["  goto vdbe_return;    /* 호출자에게 양보 */", 0],
      ["}", 0]
    ],
    fs: 12.5,
    caption: "pResultRow = r[2..] — pc를 다음 명령(=6)으로 저장하고 SQLITE_ROW로 복귀"
  });
  s.addNotes("행 하나를 만나면 VM이 멈춘다: 어디서 나왔는지(pc), 무엇을 줄지(pResultRow) 저장. 27~28장의 코루틴 구조가 여기서 나온다.");
})();

(function () { // 25 — ⑧ OP_Halt
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "⑧ OP_Halt — 종료와 자동 커밋", type: "T5 추적" });
  lib.trace(s, {
    step: "8 / 8", stack: [
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c"],
      ["sqlite3VdbeExec()", "vdbe.c", "cur"],
      ["sqlite3VdbeHalt()", "vdbeaux.c"],
      ["(SQLITE_DONE 반환)", "vdbeapi.c로 복귀"]
    ],
    file: "src/vdbe.c : case OP_Halt",
    lines: [
      ["case OP_Halt: {", 0],
      ["  ...", 2],
      ["  p->rc = pOp->p1;", 0],
      ["  p->errorAction = (u8)pOp->p2;", 0],
      ["  if( p->rc ){", 0],
      ["    ...   /* NOT NULL/UNIQUE/CHECK/FK 위반 메시지(P5) */", 2],
      ["  }", 0],
      ["  rc = sqlite3VdbeHalt(p);   /* 커서 정리 + 커밋 */", 1],
      ["  assert( rc==SQLITE_BUSY || rc==SQLITE_OK", 0],
      ["       || rc==SQLITE_ERROR );", 0],
      ["  rc = p->rc ? SQLITE_ERROR : SQLITE_DONE;", 1],
      ["  goto vdbe_return;", 0]
    ],
    fs: 12.5,
    caption: "정상 종료 = SQLITE_DONE — 자동 커밋 모드면 트랜잭션도 여기서 끝난다"
  });
  s.addNotes("p1=결과 코드(INSERT 충돌 시 1555=SQLITE_CONSTRAINT 계열), p2=errorAction. sqlite3VdbeHalt는 커서 닫기·자동 커밋·HALT 상태 전이를 모은 정리 관문.");
})();

(function () { // 26 — 대형 그림: 명령어 8개 실행 흐름도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "구조", title: "명령어 8개 실행 흐름도 — 예시 쿼리의 완전한 한 바퀴", type: "T4 구조" });
  const nodes = [
    ["Init", "pc=0", "1"],
    ["Transaction", "pc=7", "2"],
    ["Goto", "pc=8", ""],
    ["OpenRead", "pc=1", "3"],
    ["Integer", "pc=2", "4"],
    ["SeekRowid", "pc=3", "5"],
    ["Column", "pc=4", "6"],
    ["ResultRow", "pc=5", "7"],
    ["Halt", "pc=6", "8"]
  ];
  const nx = 1.45, nw = 3.15, nh = 0.42, gap = 0.135, y0 = 1.42;
  nodes.forEach(function (n, i) {
    const y = y0 + i * (nh + gap);
    const isGoto = n[0] === "Goto";
    s.addShape(RR, { x: nx, y: y, w: nw, h: nh, rectRadius: 0.05,
      fill: { color: isGoto ? C.tint2 : C.tint }, line: { color: isGoto ? C.lmut : C.pri, width: 0.9, dashType: isGoto ? "dash" : "solid" } });
    s.addText((n[2] ? "(" + n[2] + ")  " : "      ") + n[0] + "    " + n[1],
      { x: nx + 0.08, y: y, w: nw - 0.16, h: nh, fontSize: 12.5, bold: !isGoto, fontFace: MONO, color: isGoto ? C.mut : C.txt, valign: "middle", margin: 0 });
    if (i < nodes.length - 1) lib.arrowD(s, nx + nw / 2, y + nh + 0.005, gap - 0.015);
  });
  // Init의 점프 곡선(좌측 팔꿈치): Init → Transaction
  elbow(s, nx - 0.02, y0 + nh / 2, nx - 0.02, y0 + (nh + gap) + nh / 2, nx - 0.75, { c: C.acc, wd: 1.8 });
  lbl(s, "p2=7", nx - 1.02, y0 + 0.28, 0.9, 0.3, { fs: 11, color: C.acc, bold: true, align: "center" });
  // SeekRowid 조건 점프(우측 점선): → Halt
  const ySeek = y0 + 5 * (nh + gap) + nh / 2, yHalt = y0 + 8 * (nh + gap) + nh / 2;
  elbow(s, nx + nw + 0.02, ySeek, nx + nw + 0.02, yHalt, nx + nw + 0.72, { c: "9E4A4A", wd: 1.4, dash: true });
  lbl(s, "rowid 없으면\np2=6 (Halt)", nx + nw + 0.85, ySeek + 0.5, 1.35, 0.6, { fs: 10.5, color: "9E4A4A", align: "center" });
  // 우측 주석 열
  const notes = [
    ["(1) 진입 — 트레이스 후 p2=7로 점프", y0 - 0.02],
    ["(2) ⑥ B-Tree에 트랜잭션 시작(읽기)", y0 + 1 * (nh + gap) - 0.02],
    ["(3) apCsr[0] ← root 페이지 2", y0 + 3 * (nh + gap) - 0.02],
    ["(4) aMem[1] = 2", y0 + 4 * (nh + gap) - 0.02],
    ["(5) ⑥ sqlite3BtreeTableMoveto(iKey=2)", y0 + 5 * (nh + gap) - 0.02],
    ["(6) 레코드 디코드 → aMem[2]='world'", y0 + 6 * (nh + gap) - 0.02],
    ["(7) pc=6 저장 · SQLITE_ROW로 복귀", y0 + 7 * (nh + gap) - 0.02],
    ["(8) sqlite3VdbeHalt → SQLITE_DONE", y0 + 8 * (nh + gap) - 0.02]
  ];
  notes.forEach(function (n) {
    chip(s, 6.9, n[1], 3.3, 0.42, n[0], { fs: 11, fill: "FFFFFF" });
  });
  // SQLITE_ROW 사이클
  chip(s, 10.45, y0 + 7 * (nh + gap) - 0.02, 2.28, 1.0, "다음 step:\n같은 pc=6에서\n재개(28장)", { fs: 11, fill: C.accSoft, line: C.acc, color: "7A4A05" });
  hline(s, 10.2, y0 + 7 * (nh + gap) + 0.19, 10.45, y0 + 7 * (nh + gap) + 0.19, { c: C.acc, wd: 1.4 });
  lbl(s, "실선 = 순차 진행(pOp++)   굵은 주황 = 점프(p2)   점선 = 조건 점프   점선 상자 = 우회(Goto)", M, 6.55, 12.13, 0.32, { fs: 11.5, color: C.mut });
  s.addNotes("3주 EXPLAIN 표와 1:1. 이 그림은 8주 종합판·13주 OP_V* 치환판(OP_OpenRead→OP_VOpen 등)의 원본 — 파일·함수명은 3.54.1 기준.");
})();

(function () { // 27 — SQLITE_ROW로 나오기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "SQLITE_ROW로 나오기 — 복귀 경로", type: "T5 추적" });
  lib.trace(s, {
    stack: [
      ["main()", "shell.c"],
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c", "cur"],
      ["sqlite3VdbeExec()", "vdbe.c — SQLITE_ROW 반환"]
    ],
    file: "src/vdbeapi.c : sqlite3Step()",
    lines: [
      ["static int sqlite3Step(Vdbe *p){", 0],
      ["#ifndef SQLITE_OMIT_EXPLAIN", 0],
      ["  if( p->explain ){", 0],
      ["    rc = sqlite3VdbeList(p);   /* EXPLAIN은 실행 대신 listing */", 2],
      ["  }else", 0],
      ["#endif", 0],
      ["  {", 0],
      ["    rc = sqlite3VdbeExec(p);", 1],
      ["  }", 0],
      ["", 0],
      ["  if( rc==SQLITE_ROW ){", 1],
      ["    ...   /* errCode 전이 등 */", 2]
    ],
    fs: 12.5,
    caption: "VdbeExec가 SQLITE_ROW로 return — 24장의 goto vdbe_return이 여기로 온다"
  });
  s.addNotes("step 한 번 = VdbeExec 한 번. 행을 만나면 VM이 스스로 멈추고 반환한다. p->explain(EXPLAIN 모드)일 때는 sqlite3VdbeList로 갈라진다(45장 심화).");
})();

(function () { // 28 — 다시 들어오기 (코루틴)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "다시 들어오기 — 같은 pc로 복귀(코루틴처럼)", type: "T5 추적" });
  lib.trace(s, {
    stack: [
      ["main()", "shell.c"],
      ["shell_exec()", "shell.c"],
      ["sqlite3_step()", "vdbeapi.c"],
      ["sqlite3Step()", "vdbeapi.c", "cur"],
      ["sqlite3VdbeExec()", "vdbe.c — aOp[p->pc]부터 재개"]
    ],
    file: "src/vdbeapi.c : sqlite3Step() — 재진입 분기",
    lines: [
      ["static int sqlite3Step(Vdbe *p){", 0],
      ["  ...", 2],
      ["  if( p->eVdbeState!=VDBE_RUN_STATE ){", 0],
      ["    if( p->eVdbeState==VDBE_READY_STATE ){", 0],
      ["      ...   /* 최초 실행 준비 (생략) */", 2],
      ["      p->pc = 0;                 /* 첫 실행만 */", 1],
      ["      p->eVdbeState = VDBE_RUN_STATE;", 0],
      ["    }else{", 0],
      ["      ...   /* HALT면 자동 reset 후 재시작(3.7.0+) */", 2],
      ["    }", 0],
      ["  }", 0],
      ["  rc = sqlite3VdbeExec(p);   /* aOp[p->pc]부터! */", 1]
    ],
    fs: 12.5,
    caption: "RUN 상태 재진입은 pc를 건드리지 않는다 — 문 하나가 여러 step으로 이어지는 구조"
  });
  s.addNotes("설계서 표현 그대로 코루틴: 실행 상태가 Vdbe 안에 살아 있어 호출자가 원할 때마다 다음 행까지 진행한다. 42장 OP_Yield가 VM 안의 같은 아이디어.");
})();

// ============================================================ 4. 산출·정리 (29~31)
(function () { // 29 — sqlite3_column_text
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "산출", title: "sqlite3_column_text — 산출 Mem을 문자열로", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.6, file: "src/vdbeapi.c : columnMem() / sqlite3_column_text()", fs: 12.5, lines: [
    ["static Mem *columnMem(sqlite3_stmt *pStmt, int i){", 0],
    ["  Vdbe *pVm;", 0],
    ["  Mem *pOut;", 0],
    ["  pVm = (Vdbe *)pStmt;", 0],
    ["  if( pVm->pResultRow!=0 && i<pVm->nResColumn && i>=0 ){", 0],
    ["    pOut = &pVm->pResultRow[i];", 1],
    ["  }else{", 0],
    ["    sqlite3Error(pVm->db, SQLITE_RANGE);", 0],
    ["    pOut = (Mem*)columnNullValue();", 0],
    ["  }", 0],
    ["  return pOut;", 0],
    ["}", 0],
    ["const unsigned char *sqlite3_column_text(sqlite3_stmt *pStmt,int i){", 0],
    ["  const unsigned char *val = sqlite3_value_text( columnMem(pStmt,i) );", 1],
    ["  columnMallocFailure(pStmt);", 0],
    ["  return val;", 0]
  ], caption: "24장의 pResultRow에서 i번째 Mem — value_text가 필요시 형변환(다음 장)" });
  lib.bullets(s, [
    "pResultRow가 ResultRow case의 흔적",
    "범위 밖 열이면 NULL + SQLITE_RANGE",
    "변환 중 malloc 실패까지 검사하는 규약"
  ], 9.25, 1.9, 3.5, 3.3, { fs: 13, gap: 12 });
  s.addNotes("column_* API는 전부 같은 모양: columnMem으로 Mem을 얻고 value_*로 꺼낸다. 3주에서 지나간 함수의 정체가 오늘 밝혀진다.");
})();

(function () { // 30 — 형 변환 규칙
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "산출", title: "형 변환 규칙 — Mem은 여러 표현을 한 몸에", type: "T3 코드" });
  const rows = [
    ["column_text()", "MEM_Str", "없으면 stringify — 정수 2 → \"2\", UTF-8 포인터 반환"],
    ["column_blob()", "MEM_Blob", "z/n을 그대로 — 문자열과 저장소가 같다"],
    ["column_int/int64()", "MEM_Int", "Real은 절사, Str은 숫자 접두 파싱"],
    ["column_double()", "MEM_Real", "Int는 손실 없이 승격"],
    ["column_count/type()", "—", "이름·타입은 aColName·flags에서"]
  ];
  chip(s, M, 1.55, 2.75, 0.42, "API (vdbeapi.c)", { fs: 12, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 2.83, 1.55, 1.6, 0.42, "요청", { fs: 12, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 4.51, 1.55, 4.78, 0.42, "없는 표현일 때 (vdbemem.c)", { fs: 12, bold: true, fill: C.pri, color: "FFFFFF" });
  rows.forEach(function (r, i) {
    const y = 2.07 + i * 0.62;
    mono(s, r[0], M, y, 2.75, 0.52, { fs: 12, valign: "middle" });
    mono(s, r[1], M + 2.83, y, 1.6, 0.52, { fs: 12, color: C.mut, valign: "middle" });
    lbl(s, r[2], M + 4.51, y, 4.78, 0.52, { fs: 12, valign: "middle" });
  });
  lib.card(s, 10.0, 1.55, 2.73, 3.35, C.tint2, C.lineC);
  lbl(s, "왜 가능한가", 10.22, 1.72, 2.3, 0.32, { fs: 13, bold: true, color: C.pri });
  lib.bullets(s, [
    "Mem이 타입 비트를 여러 개 동시 보유",
    "부족한 표현을 그 자리에서 생성해 캐시",
    "변환은 vdbemem.c가 전담"
  ], 10.22, 2.12, 2.35, 2.6, { fs: 12, gap: 8 });
  lib.noteChip(s, M, 5.3, 9.4, "같은 셀을 column_int로도 column_text로도 읽을 수 있다 — SQL 동적 타입의 C 구현");
  s.addNotes("Mem 다중 표현(12장)이 곧 형변환 규칙이다. UTF-16 변환(column_text16)은 enc 비트와 함께 66장 예비.");
})();

(function () { // 31 — finalize
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "sqlite3_finalize — reset 후 폐기", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 3.6, file: "src/vdbeaux.c : sqlite3VdbeFinalize()", fs: 12.5, lines: [
    ["int sqlite3VdbeFinalize(Vdbe *p){", 0],
    ["  int rc = SQLITE_OK;", 0],
    ["  assert( VDBE_RUN_STATE>VDBE_READY_STATE );", 2],
    ["  assert( VDBE_HALT_STATE>VDBE_READY_STATE );", 2],
    ["  assert( VDBE_INIT_STATE<VDBE_READY_STATE );", 2],
    ["  if( p->eVdbeState>=VDBE_READY_STATE ){", 0],
    ["    rc = sqlite3VdbeReset(p);", 1],
    ["    assert( (rc & p->db->errMask)==rc );", 0],
    ["  }", 0],
    ["  sqlite3VdbeDelete(p);", 1],
    ["  return rc;", 0],
    ["}", 0]
  ], caption: "상태 머신: INIT → READY → RUN → HALT — finalize는 reset을 거쳐 delete" });
  lib.bullets(s, [
    "정리 순서: 열린 커서 닫기 → 레지스터(aMem) 해제 → 오류 코드 전이",
    "reset은 \"다시 쓸 수 있게\"(35장) — delete는 프로그램·문 객체까지 폐기",
    "aOp 프로그램은 reset 후에도 남아 있다 — 문 재사용의 비밀"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 11 });
  s.addNotes("eVdbeState 4상태가 Vdbe의 수명주기. 2주 API 수명주기(prepare→step→finalize)의 내부 구현이 이 상태 전이다.");
})();

// ============================================================ 5. 변형 (32~37)
(function () { // 32 — 변형① OP_Next 루프
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "변형 ① 전체 스캔 — OP_Next로 되돌아오는 루프", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.5, w: 6.15, h: 3.35, title: "EXPLAIN SELECT b FROM t;  (3.54.1 실측)", fs: 12, lines: [
    ["addr opcode      p1 p2 p3", 2],
    ["0    Init        0  7  0", 1],
    ["1    OpenRead    0  2  0    root=2", 1],
    ["2    Rewind      0  6  0    첫 행으로", 1],
    ["3      Column    0  1  1    r[1]=b", 1],
    ["4      ResultRow 1  1  0    output=r[1]", 1],
    ["5    Next        0  3  0    다음 행 → pc3", 1],
    ["6    Halt        0  0  0", 1],
    ["7    Transaction 0  0  1", 0],
    ["8    Goto        0  1  0", 0]
  ] });
  // 루프 그림
  chip(s, 7.3, 1.6, 2.3, 0.48, "Rewind (pc2)", { mono: true, fs: 11.5 });
  lib.arrowD(s, 8.45, 2.12, 0.24);
  chip(s, 7.3, 2.4, 2.3, 0.48, "Column (pc3)", { mono: true, fs: 11.5 });
  lib.arrowD(s, 8.45, 2.92, 0.24);
  chip(s, 7.3, 3.2, 2.3, 0.48, "ResultRow (pc4)", { mono: true, fs: 11.5 });
  lib.arrowD(s, 8.45, 3.72, 0.24);
  chip(s, 7.3, 4.0, 2.3, 0.48, "Next (pc5)", { mono: true, fs: 11.5, fill: C.accSoft, line: C.acc });
  elbow(s, 9.62, 4.24, 9.62, 2.64, 10.35, { c: C.acc, wd: 1.8 });
  lbl(s, "행이 있으면 p2=3으로\n(루프 머리로 복귀)", 10.5, 3.1, 1.7, 0.65, { fs: 11, color: C.acc, bold: true });
  hline(s, 7.28, 4.48, 6.9, 5.15, { c: "9E4A4A", wd: 1.4, dash: true });
  chip(s, 6.0, 5.15, 1.9, 0.46, "Halt (pc6)", { mono: true, fs: 11.5 });
  lbl(s, "행이 없으면(DONE) 탈출", 7.95, 4.98, 2.6, 0.6, { fs: 11, color: "9E4A4A" });
  lib.noteChip(s, M, 5.95, 12.13, "SeekRowid 직행(예시 쿼리)과 전체 스캔의 차이는 결국 이 루프의 유무 — 9주 플래너가 고른다");
  s.addNotes("들여쓰기(3~4가 한 칸 안쪽)가 EXPLAIN 출력에서 루프를 보여준다. 다음 장에서 Next case를 연다.");
})();

(function () { // 33 — OP_Next case
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "OP_Next case — 루프의 바닥", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.6, file: "src/vdbe.c : case OP_Next", fs: 12.5, lines: [
    ["case OP_Next:          /* jump, ncycle */", 0],
    ["  assert( pOp->p1>=0 && pOp->p1<p->nCursor );", 0],
    ["  ...", 2],
    ["  pC = p->apCsr[pOp->p1];", 0],
    ["  rc = sqlite3BtreeNext(pC->uc.pCursor, pOp->p3);", 1],
    ["", 0],
    ["next_tail:", 0],
    ["  pC->cacheStatus = CACHE_STALE;", 0],
    ["  if( rc==SQLITE_OK ){", 0],
    ["    pC->nullRow = 0;", 0],
    ["    goto jump_to_p2_and_check_for_interrupt;", 1],
    ["  }", 0],
    ["  if( rc!=SQLITE_DONE ) goto abort_due_to_error;", 0],
    ["  rc = SQLITE_OK;", 0],
    ["  pC->nullRow = 1;", 0],
    ["  goto check_for_interrupt;    /* 루프 탈출 */", 1]
  ], caption: "다음 행이 있으면 p2(루프 머리)로 점프, 없으면 그냥 흘러 내려감 — 13주 OP_VNext도 같은 패턴" });
  lib.bullets(s, [
    "이 명령이 하는 일: 커서를 다음 행으로 — 루프의 바닥",
    "p1 = 커서 번호 · p2 = 루프 머리(있을 때 점프)",
    "p3 = skip-ahead 힌트 · p5 = 풀스캔 카운터",
    "루프 탈출은 점프 아닌 직진 — Next가 흘러 내려간다"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("p3은 skip-ahead 힌트, p5는 카운터(SQLITE_STMTSTATUS_FULLSCAN_STEP). 인터럽트 검사를 루프 바닥에 모은 이유는 61~62장.");
})();

(function () { // 34 — 변형② EXPLAIN 주석의 비밀
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "변형 ② EXPLAIN 주석의 비밀", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.5, w: 6.6, h: 2.5, file: "src/vdbe.h : struct VdbeOp (조건부 멤버)", fs: 12.5, lines: [
    ["#ifdef SQLITE_ENABLE_EXPLAIN_COMMENTS", 1],
    ["  char *zComment;   /* Comment to improve readability */", 1],
    ["#endif", 1],
    ["", 0],
    ["/* vdbeaux.c: displayP4()가 p4를 사람 문자열로 */", 2],
    ["/* EXPLAIN 출력의 p4·comment 열이 여기서 만들어진다 */", 2]
  ], caption: "1주 디버그 빌드 옵션(42장)의 회수 — 우리 빌드는 주석 켜짐" });
  lib.termCard(s, { x: M, y: 4.7, w: 6.6, h: 2.0, title: "같은 쿼리, 주석 없는 빌드라면", fs: 12, lines: [
    ["2    Integer     2  1  0       0", 1],
    ["3    SeekRowid   0  6  1       0", 1],
    ["(comment 열이 비어 있다 — synopsis는 남음)", 2]
  ] });
  lib.bullets(s, [
    "명령어에 사람용 메모(zComment)를 달아 두면 EXPLAIN이 인쇄",
    "synopsis(r[1]=2 등)는 opcodes.h의 각주에서 온다(14장)",
    "p4 표시(displayP4)는 값·함수·테이블을 문자열로"
  ], 7.6, 1.9, 5.1, 3.2, { fs: 13.5, gap: 12 });
  s.addNotes("1주 42장 SQLITE_ENABLE_EXPLAIN_COMMENTS의 작동 원리. 디버깅의 첫 도구가 EXPLAIN인 이유.");
})();

(function () { // 35 — 변형③ Reset과 재실행
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "변형 ③ Reset과 재실행 — 문은 한 번 컴파일한다", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.6, file: "src/vdbeaux.c : sqlite3VdbeReset()", fs: 12.5, lines: [
    ["int sqlite3VdbeReset(Vdbe *p){", 0],
    ["  ...", 2],
    ["  if( p->eVdbeState==VDBE_RUN_STATE ) sqlite3VdbeHalt(p);", 0],
    ["", 0],
    ["  /* If the VDBE has been run even partially, then transfer the", 0],
    ["  ** error code and error message ... */", 0],
    ["  if( p->pc>=0 ){", 0],
    ["    vdbeInvokeSqllog(p);", 0],
    ["    if( db->pErr || p->zErrMsg ){", 0],
    ["      sqlite3VdbeTransferError(p);", 0],
    ["    }else{", 0],
    ["      db->errCode = p->rc;", 0],
    ["    }", 0],
    ["  }", 0],
    ["  ...   /* 레지스터 해제 후 MEM_Undefined 확인(SQLITE_DEBUG) */", 2],
    ["  p->pResultRow = 0;", 1]
  ], caption: "HALT로 정리 → 오류 전이 → 레지스터 초기화 — aOp 프로그램과 bind 값(aVar)은 그대로" });
  lib.bullets(s, [
    "재실행 = reset 후 step — pc만 0으로",
    "bind 값은 aVar[]에 남아 OP_Variable이 다시 읽는다(43장)",
    "컴파일 비용이 사라진다 — prepared statement의 성능 근거"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 11 });
  s.addNotes("주석 그대로 RUN/HALT → READY 상태 복귀. 28장 재진입과 짝: reset은 '처음부터', 재진입은 'pc부터'.");
})();

(function () { // 36 — 커서는 아래로 가는 유일한 문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "커서는 아래로 가는 유일한 문", type: "T2 개념" });
  lib.diagramB(s, [4, 5], "⑤ → ⑥ 강조: VDBE가 B-Tree를 부르는 경로는 전부 커서 연산이다 (TableMoveto / BtreeNext / Payload / Cursor)");
  s.addNotes("예시 쿼리의 아래 방향 호출 3개가 모두 커서를 경유: OpenRead→BtreeCursor, SeekRowid→TableMoveto, Column→PayloadSize. 10주 BtCursor의 예고.");
})();

(function () { // 37 — 오늘의 물품
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "오늘의 물품 — 8주로 넘기는 것", type: "T2 정리" });
  lib.card(s, M, 1.6, 3.9, 3.5, C.tint, C.pri);
  lbl(s, "실행 결과", M + 0.25, 1.85, 3.4, 0.34, { fs: 15, bold: true, color: C.pri });
  mono(s, "SQLITE_ROW + 행(Mem들)\nSQLITE_DONE", M + 0.25, 2.7, 3.4, 0.9, { fs: 14 });
  lbl(s, "산출 행의 실체 = aMem의 연속된 칸(pResultRow)", M + 0.25, 3.85, 3.4, 1.0, { fs: 13, color: C.mut });
  lib.card(s, 4.72, 1.6, 3.9, 3.5, C.tint, C.pri);
  lbl(s, "열어 본 커서와 상태", 4.97, 1.85, 3.4, 0.34, { fs: 15, bold: true, color: C.pri });
  mono(s, "apCsr[0]: t(root 2)\npc, cacheCtr, aCounter", 4.97, 2.7, 3.4, 0.9, { fs: 14 });
  lbl(s, "10주에서 이 커서의 아래(B-Tree)를 연다", 4.97, 3.85, 3.4, 1.0, { fs: 13, color: C.mut });
  lib.card(s, 8.84, 1.6, 3.89, 3.5, C.accSoft, C.acc);
  lbl(s, "8주 예고 — 확장점", 9.09, 1.85, 3.4, 0.34, { fs: 15, bold: true, color: "7A4A05" });
  mono(s, "p4.pFunc → xSFunc()\nOP_Function / OP_PureFunc", 9.09, 2.7, 3.4, 0.9, { fs: 14 });
  lbl(s, "함수 추가 시연이 오늘 본 구조 위에 얹힌다", 9.09, 3.85, 3.4, 1.0, { fs: 13, color: "7A4A05" });
  lib.weekTrack(s, 7, "7주 완료 — 다음 주 8주: 중간 정리 + 첫 실전 확장(SQL 함수 추가)");
  s.addNotes("매주 '물품' 슬라이드: 오늘 만든 것을 명시적으로 다음 주에 넘긴다. p4 union(10장)이 8주의 복선.");
})();

// ============================================================ 6. 심화 (38~48)
(function () { // 38 — 심화 지도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "예비·심화 지도 — 오늘 본 8개를 넘어서", type: "T2 심화" });
  const items = [
    ["집계 루프", "OP_AggStep", "39~40장"],
    ["함수 미리보기", "OP_Function", "41장"],
    ["코루틴", "OP_Yield", "42장"],
    ["bind와 변수", "OP_Variable", "43장"],
    ["INSERT의 재료", "MakeRecord·Insert", "44장"],
    ["EXPLAIN의 정체", "sqlite3VdbeList", "45장"],
    ["서브프로그램", "VdbeFrame", "46장"],
    ["재실행 지원", "OP_Once", "47장"]
  ];
  items.forEach(function (it, i) {
    const x = M + (i % 4) * 3.12, y = 1.7 + Math.floor(i / 4) * 1.75;
    lib.card(s, x, y, 2.92, 1.55, C.tint2, C.lineC);
    lbl(s, it[0], x + 0.18, y + 0.14, 2.6, 0.34, { fs: 13.5, bold: true });
    mono(s, it[1], x + 0.18, y + 0.55, 2.6, 0.34, { fs: 12, color: C.pri, bold: true });
    lbl(s, it[2], x + 0.18, y + 1.0, 2.6, 0.3, { fs: 11.5, color: C.mut });
  });
  lib.noteChip(s, M, 5.5, 12.13, "모두 오늘의 도구(aOp/aMem/apCsr/pc)로 읽힌다 — 시간이 없으면 39~41장만");
  s.addNotes("75분 반은 39~41(집계·함수)만 다루고 나머지는 읽을거리로.");
})();

(function () { // 39 — 심화① 집계 루프 실측
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ① 집계 루프 — sum(a)의 실측", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.3, h: 3.6, title: "EXPLAIN SELECT sum(a) FROM t;  (3.54.1 실측)", fs: 12, lines: [
    ["1    Null        0  1  2       r[1..2]=NULL (누산기 초기화)", 1],
    ["2    OpenRead    0  2  0  0", 1],
    ["3    Rewind      0  7  0", 0],
    ["4      Rowid      0  3  0       r[3]=t.rowid", 1],
    ["5      AggStep    0  3  2  sum(1)", 1],
    ["6    Next        0  4  0", 1],
    ["7    AggFinal    2  1  0  sum(1)", 1],
    ["8    Copy        2  4  0       r[4]=r[2]", 0],
    ["9    ResultRow   4  1  0", 0],
    ["(0 Init / 10 Halt / 11 Transaction / 12 Goto 생략)", 2]
  ] });
  lib.bullets(s, [
    "스캔 루프(Next) 안에서 AggStep이 행마다 누적",
    "루프 탈출 후 AggFinal 1회 — xStep×n + xFinal 패턴(8주)",
    "count(*)는 루프 없이 OP_Count 한 방 — 최적화 사례"
  ], 8.15, 1.9, 4.55, 3.3, { fs: 13.5, gap: 12 });
  s.addNotes("sum의 p4에 sum(1) — FuncDef(내장) 표시. 집계기/파이널라이저 구분이 함수 확장(8주)과 직접 연결.");
})();

(function () { // 40 — 심화① OP_AggStep
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "OP_AggStep — 첫 실행에 자신을 갱신하는 명령", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.6, file: "src/vdbe.c : case OP_AggStep", fs: 12.5, lines: [
    ["case OP_AggStep: {", 0],
    ["  sqlite3_context *pCtx;", 0],
    ["  ...", 2],
    ["  assert( pOp->p4type==P4_FUNCDEF );", 0],
    ["  n = pOp->p5;", 0],
    ["  /* Allocate space for (a) the context object and ... */", 0],
    ["  nAlloc = ROUND8P( SZ_CONTEXT(n) );", 0],
    ["  pCtx = sqlite3DbMallocRawNN(db, nAlloc + sizeof(Mem));", 0],
    ["  if( pCtx==0 ) goto no_mem;", 0],
    ["  ...", 2],
    ["  pCtx->pFunc = pOp->p4.pFunc;", 1],
    ["  pOp->p4type = P4_FUNCCTX;      /* p4를 컨텍스트로 교체 */", 1],
    ["  pOp->p4.pCtx = pCtx;", 0],
    ["  pOp->opcode = OP_AggStep1;     /* 다음부턴 초기화 생략 */", 1],
    ["  /* no break */ deliberate_fall_through", 2]
  ], caption: "명령어가 실행 중에 자기 opcode를 바꾼다 — 재실행 시 Reset이 원래대로 되돌린다" });
  s.addNotes("p4가 FUNCDEF에서 FUNCCTX로 승격. 프로그램(aOp)이 읽기 전용이 아니라는 흥미로운 사례 — 단, reset 시 Restore되는 규약이 있다.");
})();

(function () { // 41 — 심화② OP_Function
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ② OP_Function — 8주 hello()의 도착지", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.6, file: "src/vdbe.c : case OP_Function / OP_PureFunc", fs: 12.5, lines: [
    ["case OP_PureFunc:              /* group */", 0],
    ["case OP_Function: {            /* group */", 0],
    ["  sqlite3_context *pCtx;", 0],
    ["", 0],
    ["  assert( pOp->p4type==P4_FUNCCTX );", 0],
    ["  pCtx = pOp->p4.pCtx;", 0],
    ["  pOut = &aMem[pOp->p3];", 0],
    ["  if( pCtx->pOut != pOut ){", 0],
    ["    ...   /* argv를 aMem[p2..]에 다시 묶기 (생략) */", 2],
    ["  }", 0],
    ["  memAboutToChange(p, pOut);", 0],
    ["  MemSetTypeFlag(pOut, MEM_Null);", 0],
    ["  assert( pCtx->isError==0 );", 0],
    ["  (*pCtx->pFunc->xSFunc)(pCtx, pCtx->argc, pCtx->argv);", 1],
    ["  ...   /* 오류면 vdbe_error로 (생략) */", 2]
  ], caption: "p4.pFunc->xSFunc — 등록된 함수 테이블(func.c)이 여기서 호출된다" });
  lib.bullets(s, [
    "이 명령이 하는 일: p4의 함수 포인터 호출",
    "인자는 aMem[p2..]에, 결과는 aMem[p3]에 — 전부 레지스터",
    "p4.pCtx(sqlite3_context)가 호출 규약의 중심",
    "xSFunc 한 줄이 8주 hello() 시연의 도착지"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("8주의 hello('world')가 도착하는 곳. 인자도 레지스터(aMem[p2..]), 결과도 레지스터(aMem[p3]) — 레지스터 머신의 일관성.");
})();

(function () { // 42 — 심화③ 코루틴 OP_Yield
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ③ OP_Yield — VM 안의 코루틴", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 3.4, file: "src/vdbe.c : case OP_Yield (전체)", fs: 13, lines: [
    ["case OP_Yield: {            /* in1, jump0 */", 0],
    ["  int pcDest;", 0],
    ["  pIn1 = &aMem[pOp->p1];", 0],
    ["  assert( VdbeMemDynamic(pIn1)==0 );", 0],
    ["  pIn1->flags = MEM_Int;", 0],
    ["  pcDest = (int)pIn1->u.i;", 1],
    ["  pIn1->u.i = (int)(pOp - aOp);", 1],
    ["  REGISTER_TRACE(pOp->p1, pIn1);", 0],
    ["  pOp = &aOp[pcDest];", 1],
    ["  break;", 0],
    ["}", 0]
  ], caption: "레지스터에 돌아올 주소를 맡기고 점프 — 상대방도 Yield로 되돌아온다" });
  lib.bullets(s, [
    "FROM 절 서브쿼리가 이 코루틴으로 구현된다",
    "짝: OP_Gosub / OP_Return — 전통적 서브루틴 호출",
    "step의 재진입(28장)과 같은 아이디어의 VM 내부판"
  ], 9.25, 1.9, 3.5, 3.3, { fs: 13, gap: 12 });
  s.addNotes("pcDest와 현재 pc를 레지스터로 교환(swap)하는 두 줄이 핵심. 병렬성 없이 협력적으로 번갈아 실행하는 구조.");
})();

(function () { // 43 — 심화④ OP_Variable
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ④ OP_Variable — bind 값이 레지스터로", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.6, file: "src/vdbe.c : case OP_Variable", fs: 12.5, lines: [
    ["case OP_Variable: {            /* out2 */", 0],
    ["  Mem *pVar;       /* Value being transferred */", 0],
    ["", 0],
    ["  assert( pOp->p1>0 && pOp->p1<=p->nVar );", 0],
    ["  pVar = &p->aVar[pOp->p1 - 1];", 1],
    ["  if( sqlite3VdbeMemTooBig(pVar) ){", 0],
    ["    goto too_big;", 0],
    ["  }", 0],
    ["  pOut = &aMem[pOp->p2];", 0],
    ["  if( VdbeMemDynamic(pOut) ) sqlite3VdbeMemSetNull(pOut);", 0],
    ["  memcpy(pOut, pVar, MEMCELLSIZE);", 1],
    ["  pOut->flags &= ~(MEM_Dyn|MEM_Ephem);", 0],
    ["  pOut->flags |= MEM_Static|MEM_FromBind;", 0],
    ["  UPDATE_MAX_BLOBSIZE(pOut);", 0],
    ["  break;", 0],
    ["}", 0]
  ], caption: "SELECT ... WHERE a = ? — bind된 값이 aVar[]에서 aMem[p2]로 복사된다" });
  lib.bullets(s, [
    "이 명령이 하는 일: bind 값을 레지스터로 적재",
    "aVar[]는 Vdbe 소유 — reset 후에도 값이 남는다(35장)",
    "Mem을 통째로 memcpy하고 소유권 비트만 다시 단다",
    "MEM_FromBind 플래그가 12장 보조 비트의 회수"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("bind 값은 reset 후에도 살아있다(35장) — aVar가 Vdbe 소유이기 때문. MEM_FromBind 비트가 12장 표의 회수.");
})();

(function () { // 44 — 심화⑤ INSERT
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ⑤ INSERT — 값을 레코드로 짜 넣는 흐름", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.3, h: 4.1, title: "EXPLAIN INSERT INTO t VALUES (3, 'x');  (실측 요약)", fs: 12, lines: [
    ["1  OpenWrite   0  2  0  2      root=2 (쓰기 커서!)", 1],
    ["3  String8     0  3  0  x      r[3]='x'", 1],
    ["4  Integer     3  1  0         r[1]=3", 1],
    ["5  NotNull     1  7  0         rowid 명시 검사", 1],
    ["6  NewRowid    0  1  0         (자동 rowid일 때)", 0],
    ["9  NotExists   0  11 1         rowid 중복 검사", 0],
    ["10 Halt      1555 2  0  t.a    UNIQUE 실패 시", 0],
    ["11 MakeRecord  2  2  4  DB     r[4]=mkrec(r[2..3])", 1],
    ["12 Insert     0  4  1  t       intkey=r[1] data=r[4]", 1],
    ["14 Transaction 0  1  1         쓰기(p2=1)", 1]
  ] });
  lib.bullets(s, [
    "값을 레지스터에 올리고 → MakeRecord로 직렬화 → Insert",
    "MakeRecord가 만드는 레코드 포맷이 10주 파일 포맷 수업의 실체",
    "Transaction p2=1(쓰기) — 예시 SELECT와 비교"
  ], 8.15, 1.9, 4.55, 3.5, { fs: 13.5, gap: 11 });
  s.addNotes("읽기와 쓰기가 같은 레지스터 문법으로 이어진다. Halt p1=1555는 SQLITE_CONSTRAINT 계열(25장 p1 설명 회수).");
})();

(function () { // 45 — 심화⑥ EXPLAIN의 정체
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ⑥ EXPLAIN의 정체 — 실행 아닌 나열", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.1, file: "src/vdbeaux.c : sqlite3VdbeList() 머리 주석", fs: 12.5, lines: [
    ["/*", 0],
    ["** Give a listing of the program in the virtual machine.", 0],
    ["**", 0],
    ["** The interface is the same as sqlite3VdbeExec().  But instead of", 1],
    ["** running the code, it invokes the callback once for each", 1],
    ["** instruction.  This feature is used to implement \"EXPLAIN\".", 1],
    ["**", 0],
    ["** When p->explain==1, each instruction is listed.  When", 0],
    ["** p->explain==2, only OP_Explain instructions are listed and", 0],
    ["** these are shown in a different format ... EXPLAIN QUERY PLAN.", 0],
    ["*/", 0],
    ["int sqlite3VdbeList(", 0],
    ["  Vdbe *p                   /* The VDBE */", 0],
    ["){", 0]
  ], caption: "EXPLAIN도 하나의 step 루프 — 명령마다 행 하나를 반환하는 특수 실행기" });
  lib.bullets(s, [
    "실행 대신 나열 — 명령 하나당 행 하나를 반환",
    "그래서 EXPLAIN 출력이 표(열 = VdbeOp 필드)다",
    "explain==2면 OP_Explain만 — EXPLAIN QUERY PLAN",
    "27장 sqlite3Step의 explain 분기가 여기로 온다"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("EXPLAIN 출력이 표 형태인 이유: VdbeList가 명령 하나를 ResultRow 하나로 돌려주기 때문. 27장 explain 분기의 행선지.");
})();

(function () { // 46 — 심화⑦ VdbeFrame
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ⑦ VdbeFrame — 트리거·서브프로그램 스택", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.1, file: "src/vdbe.c : case OP_Halt — 프레임 복귀 갈래", fs: 12.5, lines: [
    ["case OP_Halt: {", 0],
    ["  if( p->pFrame && pOp->p1==SQLITE_OK ){", 1],
    ["    /* Halt the sub-program. Return control to the parent frame. */", 0],
    ["    pFrame = p->pFrame;", 0],
    ["    p->pFrame = pFrame->pParent;", 0],
    ["    p->nFrame--;", 0],
    ["    sqlite3VdbeSetChanges(db, p->nChange);", 0],
    ["    pcx = sqlite3VdbeFrameRestore(pFrame);", 1],
    ["    aOp = p->aOp;", 0],
    ["    aMem = p->aMem;", 0],
    ["    pOp = &aOp[pcx];", 1],
    ["    break;      /* Halt가 서브프로그램의 끝이면 계속 실행 */", 0],
    ["  }", 0]
  ], caption: "OP_Program이 프레임을 push, Halt가 pop — 트리거는 문 안의 문(별도 aOp/aMem)" });
  lib.bullets(s, [
    "이 갈래가 하는 일: 서브프로그램 종료 → 부모로 복귀",
    "서브프로그램은 자신의 aOp/aMem — FrameRestore가 원복",
    "호출 스택을 C 재귀 대신 프로그래머가 직접 관리",
    "트리거 하나가 '문 안의 문'이 되는 구조"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("호출 스택을 프로그래머가 직접 관리하는 사례. 44장 INSERT에 트리거가 붙으면 이 프레임이 추가된다.");
})();

(function () { // 47 — 심화⑧ OP_Once
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ⑧ OP_Once와 재실행 — Init의 숨은 일", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 3.8, file: "src/vdbe.c : case OP_Init — 꼬리(Once 리셋)", fs: 12.5, lines: [
    ["  /* case OP_Init 꼬리: */", 2],
    ["  assert( pOp->p2>0 );", 0],
    ["  if( pOp->p1>=sqlite3GlobalConfig.iOnceResetThreshold ){", 0],
    ["    if( pOp->opcode==OP_Trace ) break;", 0],
    ["    for(i=1; i<p->nOp; i++){", 0],
    ["      if( p->aOp[i].opcode==OP_Once ) p->aOp[i].p1 = 0;", 1],
    ["    }", 0],
    ["    pOp->p1 = 0;", 0],
    ["  }", 0],
    ["  pOp->p1++;", 0],
    ["  p->aCounter[SQLITE_STMTSTATUS_RUN]++;", 0],
    ["  goto jump_to_p2;", 0]
  ], caption: "OP_Once(CASE WHEN 등)의 '한 번만'은 실행 횟수에 의존 — 재실행 감지마다 리셋된다" });
  lib.bullets(s, [
    "이 꼬리가 하는 일: 재실행 감지 시 OP_Once 리셋",
    "p1이 실행 횟수 카운터 — Init 스스로 증가·비교",
    "임계값 iOnceResetThreshold 도달 시 전체 스캔",
    "18장에서 생략했던 Init의 다른 직무"
  ], 9.25, 1.9, 3.5, 3.4, { fs: 13, gap: 12 });
  s.addNotes("18장에서 생략했던 Init의 다른 직무. p1이 실행 횟수 카운터 역할 — 문이 몇 번 돌았는지 Init 자신이 기억한다.");
})();

(function () { // 48 — 심화 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 정리 — 모든 SQL이 이 switch 안에", type: "T2 심화" });
  lib.card(s, M, 1.7, 5.9, 3.9, C.tint, C.pri);
  s.addText("9 + α", { x: M + 0.3, y: 1.95, w: 5.2, h: 1.3, fontSize: 64, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "오늘 여덟 case + Next·AggStep·Function·Yield·Variable",
    "나머지도 전부 같은 문법: p1~p5 즉시값 + 레지스터 + 커서",
    "191개 opcode = 이 switch의 case 191개"
  ], M + 0.3, 3.35, 5.3, 2.0, { fs: 13.5, gap: 9 });
  lib.bullets(s, [
    "집계 = AggStep 루프 + AggFinal",
    "함수 = p4.pFunc의 xSFunc 호출",
    "코루틴 = Yield의 pc 교환",
    "bind = aVar에서 aMem으로 복사",
    "쓰기 = MakeRecord 직렬화 후 Insert"
  ], 6.9, 1.9, 5.85, 3.6, { fs: 13.5, gap: 9 });
  s.addNotes("새로운 SQL 기능을 배우는 일 = 새 opcode 몇 개의 p1~p5 해석법을 배우는 일이라는 관점으로 마무리.");
})();

// ============================================================ 7. 시연 T6 (49~56)
(function () { // 49 — 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 목표 — gdb로 한 명령어씩, aMem의 변화를", type: "T6 시연" });
  lib.card(s, M, 1.7, 3.9, 3.7, C.tint2, C.lineC);
  lbl(s, "관찰 1", M + 0.25, 1.9, 3.3, 0.34, { fs: 14, bold: true, color: C.pri });
  lbl(s, "8개 opcode가 case 단위로 지나가는 것 — display pOp->opcode", M + 0.25, 2.35, 3.35, 1.2, { fs: 13 });
  lib.card(s, 4.72, 1.7, 3.9, 3.7, C.tint2, C.lineC);
  lbl(s, "관찰 2", 4.97, 1.9, 3.3, 0.34, { fs: 14, bold: true, color: C.pri });
  lbl(s, "레지스터 값의 변화 — Integer 뒤 r1=2, Column 뒤 r2='world'", 4.97, 2.35, 3.35, 1.4, { fs: 13 });
  lib.card(s, 8.84, 1.7, 3.89, 3.7, C.tint2, C.lineC);
  lbl(s, "관찰 3", 9.09, 1.9, 3.3, 0.34, { fs: 14, bold: true, color: C.pri });
  lbl(s, "커서 객체 — apCsr[0]의 루트 페이지(=2) 확인", 9.09, 2.35, 3.35, 1.2, { fs: 13 });
  lib.noteChip(s, M, 5.7, 12.13, "도구는 오늘 배운 구조 그대로: pOp(명령), aMem(레지스터), apCsr(커서), pc — 예산 약 3분, 늦으면 Integer·SeekRowid·ResultRow 3개만");
  s.addNotes("시연 목표 슬라이드. gdb 화면과 26장 실행 흐름도를 나란히 띄우면 효과가 크다.");
})();

(function () { // 50 — 준비 (week07.gdb)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "준비 — week07.gdb 스크립트", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.3, h: 3.3, title: "week07.gdb — SQLite 3.54.1 (version-3.54.1)", fs: 12.5, lines: [
    ["# week07.gdb — SQLite 3.54.1 (version-3.54.1)", 2],
    ["break sqlite3VdbeExec", 0],
    ["display pOp->opcode", 0],
    ["display p->aMem[1].u.i", 0],
    ["run :memory: < demo07.sql", 0]
  ] });
  lib.termCard(s, { x: 8.15, y: 1.5, w: 4.58, h: 3.3, title: "demo07.sql", fs: 12.5, lines: [
    ["CREATE TABLE t(a INTEGER PRIMARY KEY,", 1],
    ["  b TEXT);", 1],
    ["INSERT INTO t VALUES (1,'hello'),", 1],
    ["  (2,'world');", 1],
    ["SELECT b FROM t WHERE a = 2;", 1]
  ] });
  lib.noteChip(s, M, 5.1, 12.13, "필수: -O0 -g 빌드여야 한다 — 최적화 빌드는 switch 통합·인라인으로 next가 case를 건너뛴다 (16장 버전 노트)");
  lbl(s, "break는 모든 문에 걸린다 — CREATE, INSERT를 continue로 지나 SELECT 문(세 번째 정지)에서 관찰을 시작한다", M, 5.75, 12.13, 0.6, { fs: 12.5, color: C.mut });
  s.addNotes("-O0 필수 경고를 반드시 구두로 반복한다. 1주 43장 디버그 빌드 옵션의 회수. 준비 슬라이드이므로 터미널로 넘어가기 전 30초.");
})();

(function () { // 51 — 명령
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "명령 — next로 8개 opcode 통과", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.5, w: 6.6, h: 3.5, title: "gdb 세션", fs: 12.5, lines: [
    ["(gdb) continue        # SELECT의 VdbeExec에서 정지", 0],
    ["(gdb) next            # OP_Init", 0],
    ["(gdb) next            # OP_Transaction", 0],
    ["(gdb) next            # ... 반복", 0],
    ["(gdb) p (char*)p->aMem[2].z   # Column 뒤", 0],
    ["(gdb) p p->pc         # ResultRow 뒤 → 6", 0],
    ["(gdb) p p->apCsr[0]->pgnoRoot # 루트 페이지", 0]
  ] });
  lib.card(s, 7.5, 1.5, 5.23, 3.5, C.tint2, C.lineC);
  lbl(s, "display에 뜨는 opcode 번호 (★opcodes.h)", 7.75, 1.68, 4.7, 0.32, { fs: 13, bold: true, color: C.pri });
  mono(s, "8   Init        2   Transaction\n113 OpenRead    72  Integer\n29  SeekRowid   95  Column\n85  ResultRow   71  Halt", 7.75, 2.15, 4.7, 1.7, { fs: 13 });
  lbl(s, "번호는 14장 실측 판과 대조 — jump 계열이 앞쪽 번호인 것도 보인다", 7.75, 4.1, 4.7, 0.6, { fs: 12, color: C.mut });
  lib.noteChip(s, M, 5.3, 12.13, "next가 switch의 case마다 멈추는 것 자체가 관찰 1 — 16장(3.54.1은 항상 순수 switch)과 잇는다");
  s.addNotes("명령 슬라이드. 시연 순서: Init→Transaction→OpenRead→Integer(여기서 display의 r1 확인)→SeekRowid→Column(r2 확인)→ResultRow(pc 확인)→Halt.");
})();

(function () { // 52 — 기대 출력
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "기대 출력 — 레지스터가 채워지는 순간", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.6, h: 4.5, title: "예상 화면 (요약)", fs: 12.5, lines: [
    ["(Integer 통과 직후)", 2],
    ["1: pOp->opcode = 72", 1],
    ["2: p->aMem[1].u.i = 2", 1],
    ["", 0],
    ["(Column 통과 직후)", 2],
    ["(gdb) p (char*)p->aMem[2].z", 0],
    ["$1 = 0x... \"world\"", 1],
    ["", 0],
    ["(ResultRow 통과 직후)", 2],
    ["(gdb) p p->pc", 0],
    ["$2 = 6", 1],
    ["(gdb) p p->apCsr[0]->pgnoRoot", 0],
    ["$3 = 2", 1]
  ] });
  lib.bullets(s, [
    "r1=2는 case 4장(21장)에서, 'world'는 6장(23장)에서",
    "pc=6 저장이 SQLITE_ROW 복귀의 약속(24장)",
    "pgnoRoot=2는 OpenRead p2의 흔적(20장)"
  ], 8.45, 1.9, 4.3, 3.4, { fs: 13, gap: 12 });
  s.addNotes("기대 출력을 슬라이드에 미리 띄우고 터미널과 대조. 실패 대비 화면은 71장.");
})();

(function () { // 53 — 관찰①
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "관찰 ① — switch가 케이스별로 멈춘다", type: "T6 시연" });
  lib.bullets(s, [
    "next 한 번 = 명령어(대략) 하나 — 거대한 switch가 -O0에서 그대로 살아 있다",
    "최적화 빌드였다면: 점프 테이블 통합·공통 코드 인라인으로 한 번에 여러 case가 지나감",
    "3.54.1은 computed goto가 없어졌다(16장) — 옛 교재의 \"goto 테이블\" 설명과 달라진 점"
  ], M, 1.95, 12.1, 2.8, { fs: 16.5, gap: 30 });
  lib.card(s, M, 4.6, 12.13, 0.95, C.tint2, C.lineC);
  lbl(s, "1주 43장의 약속을 지금 확인했다 — 디버그 빌드 3종(SQLITE_DEBUG · EXPLAIN 주석 · -O0 -g)이 각각 오늘 어떤 역할이었나?", M + 0.3, 4.6, 11.5, 0.95, { fs: 14.5, color: C.pri, bold: true, valign: "middle" });
  s.addNotes("관찰 정리 슬라이드. EXPLAIN 주석(34장), -O0(오늘), SQLITE_DEBUG(assert·REGISTER_TRACE) 세 가지가 다 등장한 주다.");
})();

(function () { // 54 — 관찰②
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "관찰 ② — 커서 객체 안을 열어본다", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.0, h: 2.9, title: "gdb", fs: 12.5, lines: [
    ["(gdb) p p->nMem", 0],
    ["$4 = 3", 1],
    ["(gdb) p p->apCsr[0]->pgnoRoot", 0],
    ["$5 = 2", 1],
    ["(gdb) p p->apCsr[0]->isTable", 0],
    ["$6 = 1 '\\001'", 1]
  ] });
  lib.bullets(s, [
    "nMem — 이 프로그램의 레지스터 개수",
    "pgnoRoot=2 — OpenRead p2가 여기 저장됐다(20장)",
    "isTable=1 — rowid 테이블 커서(13장)",
    "계획서의 apCsr[2]가 아니라 apCsr[0]인 이유: 이 프로그램의 커서 번호는 0(실측)"
  ], 7.9, 1.85, 4.85, 3.4, { fs: 12.5, gap: 9 });
  lib.noteChip(s, M, 5.3, 12.13, "struct VdbeCursor의 필드를 13장 슬라이드와 실시간 대조 — 구조체 슬라이드가 디버거에서 사는 순간");
  s.addNotes("필드 이름을 슬라이드 13(단면도)과 대조시킨다. 커서 번호가 버전·쿼리에 따라 다름을 알려주는 실측 노트.");
})();

(function () { // 55 — 돌아와서 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "돌아와서 물을 질문", type: "T6 시연" });
  const qs = [
    ["Q1", "레지스터 1번(r[1])에 2가 들어간 정확한 순간은?", "OP_Integer case의 pOut->u.i = pOp->p1 한 줄 (21장)"],
    ["Q2", "ResultRow 다음에 VM은 어디서 멈췄나?", "pc=6에 저장된 채 return — 다음 step는 Halt부터 (24·28장)"],
    ["Q3", "aMem[2]의 'world'는 누가 썼나?", "OP_Column — 레코드 헤더를 해독해 pDest에 (23장)"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.7 + i * 1.55;
    lib.card(s, M, y, 12.13, 1.35, C.tint2, C.lineC);
    chip(s, M + 0.25, y + 0.42, 0.85, 0.5, q[0], { fs: 14, bold: true, fill: C.acc, color: "FFFFFF" });
    lbl(s, q[1], M + 1.4, y + 0.16, 10.5, 0.55, { fs: 14.5, bold: true });
    lbl(s, q[2], M + 1.4, y + 0.72, 10.5, 0.5, { fs: 12.5, color: C.mut });
  });
  s.addNotes("정답 괄호는 발표자용 — 학생에게 먼저 답하게 한다. 세 질문 모두 오늘의 핵심 명령 하나씩과 대응.");
})();

(function () { // 56 — 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 정리 — 위에서 아래로의 완주", type: "T6 시연" });
  lib.bullets(s, [
    "4주 텍스트 → 5주 트리 → 6주 명령 배열 → 오늘 실행 — P2의 네 계층을 한 쿼리로 통과했다",
    "디버거에서 본 것도 수업과 같은 어휘: pOp, aMem, apCsr, pc",
    "다음 주(8주)는 숨고르기 + 첫 실전 확장: SQL 함수 hello() 추가"
  ], M, 1.9, 12.1, 2.6, { fs: 15.5, gap: 16 });
  lib.card(s, M, 4.75, 12.13, 0.85, C.tint, C.pri);
  lbl(s, "\"EXPLAIN 표의 한 줄 한 줄이 case 하나\" — 오늘 이 문장을 gdb로 확인했다", M + 0.35, 4.75, 11.4, 0.85, { fs: 15.5, bold: true, color: C.pri, valign: "middle" });
  s.addNotes("4장의 문장을 회수하며 닫는다. 8주 예고: func.c의 등록 테이블과 오늘 본 p4.pFunc가 만난다.");
})();

// ============================================================ 8. 정리 T7 (57~60)
(function () { // 57 — 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const items = [
    ["1", "VDBE는 레지스터 기반 바이트코드 VM — aOp(프로그램)·aMem(레지스터)·apCsr(커서)·pc"],
    ["2", "명령어 하나 = sqlite3VdbeExec의 case 하나 — 디스패처는 for+switch가 전부"],
    ["3", "커서가 아래 계층(⑥ B-Tree)으로 가는 유일한 문 — 10주는 이 문 안으로 들어간다"]
  ];
  items.forEach(function (it, i) {
    const y = 1.75 + i * 1.5;
    lib.card(s, M, y, 12.13, 1.3, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    chip(s, M + 0.28, y + 0.36, 0.6, 0.58, it[0], { fs: 17, bold: true, fill: C.pri, color: "FFFFFF" });
    lbl(s, it[1], M + 1.2, y + 0.3, 10.7, 0.75, { fs: 15.5, bold: true, valign: "middle" });
  });
  s.addNotes("시험 후보 3문장. 각 문장이 오늘의 어느 슬라이드에서 나왔는지 짚어준다(8·15·36장).");
})();

(function () { // 58 — 다음 주 예고
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — 8주: 중간 정리와 첫 확장", type: "T7 정리" });
  lib.weekTrack(s, 8, "8주 — 중간 정리 + 첫 실전 확장: SQL 함수 추가");
  lib.bullets(s, [
    "4~7주를 한 그림(4단 변신)으로 다시 본다 — 중간고사 범위 안내",
    "변경 시연 3호: SELECT hello('world')가 동작하도록 func.c에 8줄",
    "오늘의 복선 회수: p4 union의 FuncDef(10장)와 OP_Function case(41장)"
  ], M, 2.0, 12.1, 2.4, { fs: 15, gap: 14 });
  lib.termCard(s, { x: 3.0, y: 4.4, w: 7.33, h: 1.35, title: "8주 시연 기대 출력", fs: 12.5, lines: [
    ["sqlite> SELECT hello('world');", 0],
    ["world", 1]
  ] });
  s.addNotes("weekTrack을 8로 먼저 보여준다. hello()는 사용자 함수 등록이 아니라 내장 함수 추가(변경 시연 3호) — C API 등록은 25장에서.");
})();

(function () { // 59 — 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것", type: "T7 정리" });
  const items = [
    ["src/vdbe.c", "루프 골격(15장) + 오늘 본 case 5개 다시 읽기 — 첫 주말에 전체는 비추천(약 9,300줄)"],
    ["src/vdbemem.c", "훑기 — Mem의 생성·변환·해제 규약(29~30장의 실제 구현)"],
    ["★opcodes.h (루트)", "생성물 훑기 — synopsis 주석으로 opcode 이름·역할 외우기 (191개)"]
  ];
  items.forEach(function (it, i) {
    const y = 1.75 + i * 1.42;
    lib.card(s, M, y, 12.13, 1.22, C.tint2, C.lineC);
    mono(s, it[0], M + 0.3, y + 0.14, 3.4, 0.42, { fs: 14, bold: true, color: C.pri });
    lbl(s, it[1], M + 3.9, y + 0.14, 8.0, 0.95, { fs: 13 });
  });
  s.addNotes("opcodes.h는 루트의 빌드 생성물. 파일 머리의 \"Automatically generated. Do not edit\"을 직접 보게 한다.");
})();

(function () { // 60 — 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1 실측 기록", type: "T7 정리" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.6, h: 2.6, title: "case / 헬퍼 분리 확인 (grep 실측)", fs: 12, lines: [
    ["case OP_Init        9224   case OP_Halt       1350", 1],
    ["case OP_Integer     1428   case OP_ResultRow  1807", 1],
    ["case OP_Column      3047   case OP_Transaction 4257", 1],
    ["case OP_OpenRead    4541   case OP_SeekRowid  5632", 1],
    ["case OP_Next        6662   → 전부 vdbe.c에 case 존재", 1]
  ] });
  lib.termCard(s, { x: M, y: 4.3, w: 7.6, h: 1.5, title: "opcode 수 실측", fs: 12, lines: [
    ["$ grep -c '^#define OP_' opcodes.h", 0],
    ["191        (루트 opcodes.h, 239줄, 번호 0~190)", 1]
  ] });
  lib.bullets(s, [
    "8개 opcode 모두 인라인 case — 헬퍼 분리 없음(라인은 3.54.1 실측)",
    "컴퓨티드 goto는 3.44.0에서 제거 — 관련 매크로 전체 0건(16장)",
    "EXPLAIN 출력·opcode 번호는 이 빌드에서 캡처한 값 그대로"
  ], 8.45, 1.85, 4.3, 3.9, { fs: 12.5, gap: 10 });
  s.addNotes("계획서 '버전 노트' 슬라이드: 발췌 전 검증 결과를 그대로 공개한다. 다음 학기 갱신 시 같은 grep부터 다시 하면 된다.");
})();

// ============================================================ 9. 심화 (61~62)
(function () { // 61 — 인터럽트·progress
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ⑨ 인터럽트와 진행 콜백", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 3.6, file: "src/vdbe.c : check_for_interrupt", fs: 12.5, lines: [
    ["check_for_interrupt:", 1],
    ["  if( AtomicLoad(&db->u1.isInterrupted) ) goto abort_due_to_interrupt;", 1],
    ["#ifndef SQLITE_OMIT_PROGRESS_CALLBACK", 0],
    ["  /* Call the progress callback if it is configured and the", 0],
    ["  ** required number of VDBE ops have been executed ... */", 0],
    ["  while( nVmStep>=nProgressLimit && db->xProgress!=0 ){", 0],
    ["    ...   /* xProgress()가 0이 아니면 SQLITE_ABORT로 중단 */", 2],
    ["  }", 0],
    ["#endif", 0]
  ], caption: "sqlite3_interrupt()·sqlite3_progress_handler()가 만나는 지점 — vdbeapi.c가 깃발만 올린다" });
  lib.bullets(s, [
    "긴 쿼리를 UI에서 취소하는 공식 방법",
    "검사 시점은 '루프의 바닥'(Next 등) — 다음 장 이유",
    "abort_due_to_interrupt는 SQLITE_INTERRUPT로 정리"
  ], 9.25, 1.9, 3.5, 3.3, { fs: 13, gap: 11 });
  s.addNotes("계획서 61~70 예비 주제 중 vdbeapi.c 인터럽트. 취소가 즉시가 아니라 다음 검사 지점까지 최대 한 루프 늦는 이유를 설명.");
})();

(function () { // 62 — 왜 루프 바닥에서만 검사하나
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "심화", title: "심화 ⑩ 왜 모든 case마다 검사하지 않나", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.35, h: 4.3, file: "src/vdbe.c : vdbe.c 1138~1147 원문 주석", fs: 12.5, lines: [
    ["  /* Opcodes that are used as the bottom of a loop (OP_Next, OP_Prev,", 0],
    ["  ** OP_VNext, or OP_SorterNext) all jump here upon", 0],
    ["  ** completion.  Check to see if sqlite3_interrupt() has been called", 0],
    ["  ** or if the progress callback needs to be invoked.", 0],
    ["  **", 0],
    ["  ** This code uses unstructured \"goto\" statements and does not", 1],
    ["  ** look clean. But that is not due to sloppy coding habits.", 1],
    ["  ** The code is written this way for performance, to avoid", 1],
    ["  ** having to run the interrupt and progress checks on every", 0],
    ["  ** opcode. This helps sqlite3_step() to run about 1.5%", 1],
    ["  ** faster according to \"valgrind --tool=cachegrind\" */", 0],
    ["check_for_interrupt:", 0]
  ], caption: "설계 근거가 주석에 있다 — 매 opcode 검사 회피로 약 1.5% 빠름(cachegrind 측정 인용)" });
  s.addNotes("'지저분한 goto'의 이유를 코드 스스로 말해주는 사례 — 1주 '주석은 문서다'의 회수. 원문 그대로 인용.");
})();

// ============================================================ 10. 예비·심화 (63~70)
(function () { // 63 — 예비: 같은 문 1000번
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ① 같은 문을 1000번 실행하면?", type: "T2 예비" });
  lib.bullets(s, [
    "컴파일(prepare)은 처음 한 번 — 1000번은 step만",
    "reset(35장)은 pc·레지스터 정리뿐 — aOp 재생성 없음",
    "bind 값 교체로 같은 프로그램에 다른 인자(43장 aVar)",
    "스키마가 바뀌면? → SQLITE_SCHEMA로 재컴파일(3주 재시도 루프 회수)"
  ], M, 1.9, 12.1, 2.8, { fs: 15, gap: 14 });
  lib.noteChip(s, M, 5.0, 12.13, "실측으로 확인하는 방법: aCounter[SQLITE_STMTSTATUS_RUN]이 Init에서 증가(47장) — gdb로 1000 확인 가능");
  s.addNotes("prepared statement 성능의 원리를 오늘 배운 구조로 답하는 예비 문답.");
})();

(function () { // 64 — 예비: 다른 VM 비교
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ② 다른 VM과 비교하면", type: "T2 예비" });
  const rows = [
    ["SQLite VDBE", "레지스터", "p1~p5 즉시값 + Mem 셀"],
    ["Lua VM", "레지스터", "함수마다 고정 레지스터 윈도우"],
    ["JVM", "스택", "바이트코드 스택 머신 + JIT"],
    ["CPython 3.11+", "스택(+적응형)", "specializing interpreter로 진화"]
  ];
  chip(s, M, 1.6, 2.6, 0.42, "VM", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 2.68, 1.6, 2.2, 0.42, "방식", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  chip(s, M + 4.96, 1.6, 4.4, 0.42, "비고", { fs: 12.5, bold: true, fill: C.pri, color: "FFFFFF" });
  rows.forEach(function (r, i) {
    const y = 2.12 + i * 0.62;
    mono(s, r[0], M, y, 2.6, 0.52, { fs: 12.5, valign: "middle", bold: i === 0 });
    lbl(s, r[1], M + 2.68, y, 2.2, 0.52, { fs: 12.5, valign: "middle" });
    lbl(s, r[2], M + 4.96, y, 4.4, 0.52, { fs: 12.5, valign: "middle", color: C.mut });
  });
  lib.noteChip(s, M, 4.85, 12.13, "레지스터 방식은 디스패치 횟수가 줄어 짧은 프로그램에 유리 — 15주 '다른 코드베이스로 이식'의 빌드업");
  s.addNotes("15주 사례 ① Lua와 직접 연결. CPython의 적응형 인터프리터는 스택 머신의 단점을 다른 방식으로 푼 사례.");
})();

(function () { // 65 — 예비: 커서는 왜 배열인가
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ③ 커서는 왜 배열(apCsr[])인가", type: "T2 예비" });
  lib.bullets(s, [
    "한 문이 여러 테이블을 동시에 본다 — JOIN: 테이블마다 커서",
    "인덱스 + 테이블 커서 쌍(DeferredSeek)도 흔한 조합",
    "셀프조인 t AS x, t AS y — 같은 root, 커서 2개",
    "커서 번호는 코드 생성기가 배정(6주 iTable) — 예시 쿼리는 0번 하나"
  ], M, 1.9, 12.1, 2.9, { fs: 15, gap: 14 });
  lib.termCard(s, { x: 2.4, y: 5.0, w: 8.5, h: 1.35, title: "확인 질문", fs: 12.5, lines: [
    ["SELECT * FROM t AS x JOIN t AS y — EXPLAIN에서 OpenRead 몇 개?", 0],
    ["(직접 캡처해 보면 2개 — 커서 0, 1)", 2]
  ] });
  s.addNotes("6주 lookupName이 Expr.iTable에 적어 둔 커서 번호의 용도가 여기서 완성된다.");
})();

(function () { // 66 — 예비: enc와 UTF-16
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ④ Mem의 enc — UTF-16 API가 오면", type: "T2 예비" });
  lib.bullets(s, [
    "Mem.enc는 이 문자열의 인코딩(UTF-8/16BE/16LE)",
    "column_text16 호출 시점에 변환 — 원본은 그대로(캐시 전략)",
    "변환 실패(malloc)가 29장 columnMallocFailure 검사의 이유",
    "데이터베이스 인코딩은 연결마다 고정(PRAGMA encoding)"
  ], M, 1.9, 12.1, 2.9, { fs: 15, gap: 14 });
  lib.noteChip(s, M, 5.1, 12.13, "12장 표의 enc 필드 회수 — \"필요할 때 변환\"이 VDBE 전반의 캐시 철학(OP_Column의 aType 캐시와 같은 설계)");
  s.addNotes("SQLITE_UTF16 라이브러리 소비자(Windows 등)를 위한 지원. 강의 DB는 UTF-8 기본.");
})();

(function () { // 67 — 예비: Halt의 errorAction
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ⑤ OP_Halt의 p2 — errorAction 4종", type: "T2 예비" });
  const rows = [
    ["OE_None 0", "롤백 없음 — 무동작"],
    ["OE_Fail", "롤백 안 함 — 오류 반환, 트랜잭션 유지"],
    ["OE_Rollback", "현재 트랜잭션 롤백 후 오류"],
    ["OE_Abort", "문장 단위 되돌리기(문 저널) 후 오류 — UNIQUE 위반 기본"],
    ["OE_Ignore", "롤백 없이 문장 조용히 중단(트리거용)"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.7 + i * 0.72;
    chip(s, M, y, 2.5, 0.56, r[0], { mono: true, fs: 12.5, fill: "FFFFFF" });
    lbl(s, r[1], M + 2.75, y, 9.3, 0.56, { fs: 14, valign: "middle" });
  });
  lib.noteChip(s, M, 5.55, 12.13, "같은 Halt라도 p2에 따라 커밋·롤백이 갈린다 — 11주 저널과 만나는 지점 중 하나");
  s.addNotes("25장 p2=errorAction의 상세. ON CONFLICT 절이 이 값을 골라 코드 생성기가 심는다.");
})();

(function () { // 68 — 예비: 프로그램 크기 실측
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ⑥ 예시 프로그램의 실측 크기", type: "T2 예비" });
  lib.termCard(s, { x: M, y: 1.5, w: 7.4, h: 2.5, title: "SELECT b FROM t WHERE a = 2 (실측)", fs: 12.5, lines: [
    ["명령 9개   (addr 0~8: 본문 6 + 머리 3)", 1],
    ["레지스터 2개 (r[1]=2, r[2]='world')", 1],
    ["커서 1개   (apCsr[0], root 2)", 1],
    ["gdb: p p->nOp → 9 / p p->nMem → 3 (0번 셀 포함)", 0]
  ] });
  lib.bullets(s, [
    "aMem[0]은 사용하지 않는 예약 칸 — 번호가 1부터",
    "명령 9개 중 실제 '일'은 4개(OpenRead·SeekRowid·Column·ResultRow)",
    "머리 3개(Init·Transaction·Goto)는 FinishCoding이 끼워 넣은 것(6주)"
  ], M, 4.3, 12.1, 2.1, { fs: 14, gap: 10 });
  s.addNotes("nMem=3인 이유(0번 예약)는 gdb로 확인해 볼 수 있는 좋은 예비 실험. 54장 관찰과 이어진다.");
})();

(function () { // 69 — 예비: 새 opcode를 추가한다면
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ⑦ 만약 새 opcode를 추가한다면", type: "T2 예비" });
  const steps = [
    ["1", "src/vdbe.c에 case OP_Mine 추가 (주석 형식 준수)"],
    ["2", "make — mkopcodeh.tcl이 ★opcodes.h를 다시 생성"],
    ["3", "코드 생성기(vdbeaux.c AddOp 계열)에서 발행"],
    ["4", "★opcodes.h/c는 절대 손으로 고치지 않는다 — 1주 원칙"]
  ];
  steps.forEach(function (t, i) {
    const y = 1.75 + i * 1.05;
    chip(s, M, y, 0.7, 0.62, t[0], { fs: 16, bold: true, fill: C.pri, color: "FFFFFF" });
    lbl(s, t[1], M + 1.0, y, 11.0, 0.62, { fs: 14.5, valign: "middle" });
    if (i < steps.length - 1) lib.arrowD(s, M + 0.35, y + 0.64, 0.38);
  });
  lib.noteChip(s, M, 6.05, 12.13, "case 머리의 주석(jump, out2...)이 속성 비트(OPFLG_*)로 기계번역된다(14장) — 서식이 곧 계약");
  s.addNotes("1주 '생성물은 손대지 않는다' 원칙의 심화 판. 실제로 하지는 않는다 — 원리 확인용.");
})();

(function () { // 70 — 예비: vdbe.c 읽는 법
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 ⑧ vdbe.c 읽기 지도 — case 순서는 무의미", type: "T2 예비" });
  lib.bullets(s, [
    "case 배치 순서에 의미 없음 — mkopcodeh.tcl이 스캔만 한다(번호는 재부여)",
    "찾는 법: opcode 이름 → opcodes.h에서 번호 → vdbe.c에서 case 검색",
    "\"Opcode:\"로 시작하는 블록 주석이 공식 문서 원본(opcode.html의 소스)",
    "이름으로 찾는 습관이 버전 업때도 살아남는다 — 계획서 원칙 그대로"
  ], M, 1.9, 12.1, 2.9, { fs: 15, gap: 14 });
  lib.termCard(s, { x: 2.6, y: 5.0, w: 8.13, h: 1.3, title: "grep 한 줄 요령", fs: 12.5, lines: [
    ["$ git grep -n 'case OP_SeekRowid' -- src/vdbe.c", 0]
  ] });
  s.addNotes("파일이 커서(약 9,300줄) 전용 탐색 전략이 필요하다는 메시지. 번호가 버전마다 다시 매겨지므로 이름 기준 탐색이 유일한 안전한 방법.");
})();

// ============================================================ 11. 다크 예비 (71~72)
(function () { // 71 — 다크 예비: gdb 실패 대안
  const s = lib.newSlide(true);
  lib.chrome(s, { dark: true, kicker: "예비", title: "예비 — 시연 실패 대안 화면", type: "예비" });
  lib.bullets(s, [
    "gdb 미설치/터미널 문제 시: 미리 캡처해 둔 세션 녹화로 대체 (52장 기대 출력)",
    "break에 안 걸리면: 빌드 확인 -O0 -g (./sqlite3 --version 출력 대조)",
    "display 값이 이상하면: 3번째 정지(SELECT 문)인지 먼저 확인 — CREATE/INSERT도 VdbeExec을 지난다",
    "네트워크/기기 전환 시: 이 덱의 26장 실행 흐름도만으로 동일 강의 가능"
  ], M, 1.9, 12.1, 3.4, { fs: 14.5, gap: 12, color: "E7EEF6" });
  s.addShape(RR, { x: M, y: 5.5, w: 6.7, h: 0.9, rectRadius: 0.06, fill: { color: C.inkCard }, line: { color: C.acc, width: 1 } });
  s.addText("백업 자산: week07.gdb · demo07.sql · 캡처 3종 (terminal-*.txt)", { x: M + 0.25, y: 5.5, w: 6.2, h: 0.9, fontSize: 12.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addNotes("실패 대비 화면. 실제 캡처 파일은 시연 전날 재생성한다.");
})();

(function () { // 72 — 다크 예비: 과제 안내
  const s = lib.newSlide(true);
  lib.chrome(s, { dark: true, kicker: "예비", title: "예비 — 과제 안내", type: "예비" });
  const tasks = [
    ["과제 7-A", "EXPLAIN 3개 독해: WHERE b='x' / ORDER BY a / a+b — 명령마다 하는 일 한 줄씩"],
    ["과제 7-B", "SELECT b FROM t를 step 두 번 호출했을 때 pc의 흐름을 28장 구조로 서술"],
    ["예습(8주)", "src/func.c의 FUNCTION 매크로 훑어오기 — hello() 시연의 재료"]
  ];
  tasks.forEach(function (t, i) {
    const y = 1.8 + i * 1.35;
    s.addShape(RR, { x: M, y: y, w: 12.13, h: 1.15, rectRadius: 0.055, fill: { color: C.inkCard }, line: { color: C.inkSoft, width: 0.8 } });
    s.addText(t[0], { x: M + 0.3, y: y + 0.12, w: 2.2, h: 0.9, fontSize: 15, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 2.6, y: y + 0.12, w: 9.2, h: 0.9, fontSize: 13.5, fontFace: KR, color: "E7EEF6", valign: "middle", margin: 0 });
  });
  s.addText("제출: 다음 주 수업 전까지 — EXPLAIN 캡처(3.54.1 빌드)와 함께", { x: M, y: 6.0, w: 11, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addNotes("시간이 남을 때만 공개. 7-A는 9주 플래너 예습과도 겹치는 좋은 연습이다.");
})();

// ============================================================================
if (lib.pageNo() !== 72) throw new Error("slide count mismatch: " + lib.pageNo());
p.writeFile({ fileName: "../decks/week07.pptx" }).then(function () {
  console.log("week07 ok —", lib.pageNo(), "slides");
});
