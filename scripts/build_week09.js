// week09 deck — SQLite 소스 분석 강의 9주차 (72장)
// 쿼리 플래너와 비용 모델 — src/where.c (+ whereexpr.c / wherecode.c)
// 실측: /tmp/w9.db (10만 행), EQP/EXPLAIN 출력은 SQLite 3.54.1 빌드 그대로
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");
const D = require("./deck-data.json");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "9주 — 쿼리 플래너와 비용 모델";

const lib = makeLib(p, { week: 9, foot: "SQLite 소스 분석 · 9주 — 쿼리 플래너와 비용 모델", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const L4 = "3E9455", L6 = "B5873C"; // ④ Code Gen / ⑥ B-Tree 계층색

// ── 로컬 헬퍼 ──────────────────────────────────────────────
// 표 헤더 + 행 (수동 테이블)
function tbl(s, x, y, w, colW, head, rows, opt) {
  opt = opt || {};
  const hh = opt.hh || 0.4, rh = opt.rh || 0.52, fs = opt.fs || 12;
  let cx = x;
  head.forEach(function (t, i) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: cx, y: y, w: colW[i], h: hh, rectRadius: 0.03, fill: { color: C.pri } });
    s.addText(t, { x: cx + 0.06, y: y, w: colW[i] - 0.12, h: hh, fontSize: fs, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
    cx += colW[i];
  });
  rows.forEach(function (r, ri) {
    const ry = y + hh + 0.04 + ri * (rh + 0.04);
    let rx = x;
    const win = opt.winRow === ri;
    r.forEach(function (cell, ci) {
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: rx, y: ry, w: colW[ci], h: rh, rectRadius: 0.03, fill: { color: win ? C.accSoft : (ri % 2 ? C.tint2 : C.tint) }, line: { color: win ? C.acc : C.lineC, width: win ? 1 : 0.5 } });
      const isMono = opt.monoCols && opt.monoCols.indexOf(ci) >= 0;
      s.addText(cell, { x: rx + 0.07, y: ry, w: colW[ci] - 0.14, h: rh, fontSize: fs, fontFace: isMono ? MONO : KR, color: win && ci === 0 ? "9A5B08" : C.txt, valign: "middle", margin: 0, bold: !!(opt.boldCol0 && ci === 0) });
      rx += colW[ci];
    }
    );
  });
}
// 라벨 칩
function chip(s, x, y, w, h, text, fill, line, color, fs) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: fill }, line: { color: line, width: 1 } });
  s.addText(text, { x: x + 0.08, y: y, w: w - 0.16, h: h, fontSize: fs || 12, bold: true, fontFace: KR, color: color, valign: "middle", align: "center", margin: 0 });
}

// ============================================================ 1. T1 로드맵 (1~4)
(function () { // 1. 다크 제목
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "SQLite 소스 분석 — 15주 코스 · P3 아래에서 위로", dark: true });
  s.addText("9주 — 방향이 바뀌는 지점", { x: M, y: 1.66, w: 9, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("쿼리 플래너와\n비용 모델", { x: M, y: 2.1, w: 9.2, h: 1.95, fontSize: 47, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("같은 SQL, 다른 프로그램 — 비용 추정으로 길을 고르는 계층", { x: M, y: 4.14, w: 10.5, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.82, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.82, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/where.c · src/whereInt.h · src/wherecode.c (+ src/whereexpr.c)", { x: M, y: 5.66, w: 10.5, h: 0.36, fontSize: 12.5, fontFace: MONO, color: C.lmut, margin: 0 });
  s.addText("09", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("9주는 P2(위→아래)가 끝나고 P3(아래→위)가 시작되는 전환 주. 6주에 남겨둔 질문(a=2 직행은 누가 결정했나)을 이 덱에서 답한다.");
})();

(function () { // 2. 그림 A — 방향 전환 지점
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 9주, 방향이 바뀐다 (↓ → ↑)", type: "T1 로드맵" });
  lib.diagramA(s, 9);
  // P2↓ (lib가 그린 것, x=11.9) 옆에 P3↑ 오버레이 — 같은 간격 안에서 반대 방향
  s.addShape(p.shapes.LINE, { x: 12.3, y: 3.4, w: 0, h: 0.85, line: { color: C.acc, width: 2.2, beginArrowType: "triangle" } });
  chip(s, 8.55, 3.3, 2.7, 0.5, "9주 ▣ — 전환점", C.accSoft, C.acc, "9A5B08", 12.5);
  lib.noteChip(s, M, 6.42, 11.5, "지금까지(4~8주)는 위 계층이 아래 계층을 \"만들었다\" — 9주부터는 아래의 사정(⑥의 탐색 비용)이 위의 결정(④의 계획)을 만든다.");
  s.addNotes("그림 A의 9주 상자만 주황. P2→P3 경계임을 화살표 방향으로 강조. 10~12주는 같은 방향(↑)으로 진행.");
})();

(function () { // 3. 그림 B — ④↔⑥ 양방향
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "계층 지도 — ④ 플래너 ↔ ⑥ B-Tree", type: "T1 로드맵" });
  lib.diagramB(s, [3, 5], "★ = 빌드 시 생성 파일. 오늘의 무대는 ④의 where.c — 단, 비용의 실체는 ⑥에 있다.");
  // ④↔⑥ 양방향 화살표 오버레이 (④ y≈3.47, ⑥ y≈4.54)
  s.addShape(p.shapes.LINE, { x: 11.62, y: 3.7, w: 0, h: 1.08, line: { color: C.acc, width: 2.4, beginArrowType: "triangle", endArrowType: "triangle" } });
  s.addText("④ ↔ ⑥\n플래너는 B-Tree의\n비용을 알아야 한다", { x: 11.06, y: 4.95, w: 2.2, h: 1.35, fontSize: 11.5, bold: true, fontFace: KR, color: C.pri, margin: 0, lineSpacingMultiple: 1.15 });
  s.addNotes("8주까지의 그림 B는 \"위에서 아래로\" 화살표 하나였다. 오늘은 ④↔⑥ 양방향 — 플래너는 인덱스(⑥ B-Tree)의 구조와 행 수를 알아야 비용을 계산할 수 있다.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 6주에 남긴 질문", type: "T1 로드맵" });
  card2(s, M, 1.7, 6.9, 2.35, C.tint, C.lineC);
  s.addText("6주 56장의 질문", { x: M + 0.3, y: 1.92, w: 6.3, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("\"SELECT b FROM t WHERE a=2 를 rowid 직행\n(OP_SeekRowid 한 방)으로 쓴 건 누가 결정했나?\"", { x: M + 0.3, y: 2.32, w: 6.3, h: 1.0, fontSize: 16.5, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("— 당시 결론: \"6주에서 결정된 것 아님, 9주에서 답한다\"", { x: M + 0.3, y: 3.42, w: 6.3, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  card2(s, 7.85, 1.7, 4.88, 2.35, C.accSoft, C.acc);
  s.addText("오늘의 답 (미리보기)", { x: 8.13, y: 1.92, w: 4.3, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("④ 코드 생성 안의 where.c\n— 쿼리 플래너가 비용으로 골랐다", { x: 8.13, y: 2.32, w: 4.35, h: 0.95, fontSize: 15, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("함수 이름: whereShortCut()", { x: 8.13, y: 3.42, w: 4.3, h: 0.35, fontSize: 12.5, fontFace: MONO, color: "9A5B08", margin: 0 });
  const goals = [
    ["1", "플래너가 푸는 문제", "조인 순서 · 인덱스 선택 · 제약 이용"],
    ["2", "자료구조와 언어", "WhereLoop/WherePath · LogEst 비용"],
    ["3", "계획 읽는 법", "EXPLAIN QUERY PLAN 4어휘 · 실측 시연"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15;
    card2(s, x, 4.35, 3.95, 1.15, C.tint2, C.lineC);
    s.addText(g[0], { x: x + 0.22, y: 4.35, w: 0.5, h: 1.15, fontSize: 24, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(g[1], { x: x + 0.78, y: 4.5, w: 3.05, h: 0.35, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.78, y: 4.88, w: 3.05, h: 0.5, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  lib.weekTrack(s, 9, "9주차 — P3 아래→위 시작(9~12주), 계층 ④where.c ▣ ↔ ⑥비용");
  s.addNotes("6주 56장 질문 회수가 이번 덱의 서사 축. whereShortCut 이름만 먼저 던지고 23장에서 정식 발췌.");
})();

function card2(s, x, y, w, h, fill, line) { // lib.card와 동일(모듈 스코프 편의)
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.055, fill: { color: fill }, line: { color: line, width: 0.75 }, shadow: lib.sh() });
}

// ============================================================ 2. T2 왜 (5~14)
(function () { // 5. 플래너가 푸는 문제 3가지
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 필요한가", title: "플래너가 푸는 문제 3가지 — 조합은 폭발한다", type: "T2 개념" });
  const rows = [
    ["① 테이블 순서", "조인에서 어떤 테이블을 바깥 루프에?", "테이블 N개 → 순서 N! 가지 (10개면 362만)"],
    ["② 인덱스 선택", "각 테이블을 어떤 인덱스로 읽을까?", "테이블마다 후보 0개~수십 개 (자동 인덱스 포함)"],
    ["③ 제약 이용", "WHERE 항을 인덱스에 몇 개 흡수할까?", "등식 n개 · 범위 · IN · OR — 흡수할수록 nOut 감소"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.85 + i * 1.38;
    card2(s, M, y, 11.4, 1.18, i === 2 ? C.tint : C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 2.5, h: 1.18, fontSize: 16, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.95, y: y + 0.16, w: 3.75, h: 0.9, fontSize: 13.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 6.85, y: y, w: 4.3, h: 1.18, fontSize: 13, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.noteChip(s, M, 6.1, 11.4, "세 문제를 동시에 고르면 경우의 수가 곱해진다 — 완전 탐색은 불가능, 그래서 \"후보 생성 + 비용 비교\" (다음 장).");
  s.addNotes("문제 정의 슬라이드. N! 강조는 10개 테이블 = 362만 순서. 조인 순서·인덱스·제약의 3축.");
})();

(function () { // 6. NP-완전의 현실
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 필요한가", title: "최적 조인 순서는 NP-완전 — 그래서 \"충분히 좋은\" 계획", type: "T2 개념" });
  lib.bullets(s, [
    "테이블 64개(비트마스크 한도)까지 허용 — 64!은 우주가 끝나도 못 센다",
    "SQLite의 전략: 후보(WhereLoop)를 만들고 → 비용(LogEst)으로 겨루게 하고 → 동적 계획법으로 조합",
    "후보 조합 수에도 하드웨어 상한을 둔다 — 탐색이 무한히 늘어나는 것을 막는 안전판"
  ], M, 1.9, 5.55, 2.9, { fs: 14.5, gap: 12 });
  lib.codeCard(s, {
    x: 6.45, y: 1.8, w: 6.28, h: 2.85, file: "src/whereInt.h : 탐색량 상한", lines: [
      ["/* The WhereLoopBuilder.iPlanLimit is used to limit the", 0],
      ["** number of index+constraint combinations */", 0],
      ["#ifndef SQLITE_QUERY_PLANNER_LIMIT", 0],
      ["# define SQLITE_QUERY_PLANNER_LIMIT 20000", 1],
      ["#endif", 0],
      ["#ifndef SQLITE_QUERY_PLANNER_LIMIT_INCR", 0],
      ["# define SQLITE_QUERY_PLANNER_LIMIT_INCR 1000", 0],
      ["#endif", 1]
    ], caption: "조합 상한 20000 — \"최선\"이 아니라 \"충분히 좋은 것\"을 표준으로 삼는 철학."
  });
  lib.noteChip(s, M, 5.15, 11.4, "플래너가 느리면 그것도 버그 — 20000 상한은 prepare 시간 폭주를 막는 장치 (40장 심화).");
})();

(function () { // 7. 추정이면 충분하다
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 필요한가", title: "비용은 \"추정\"이다 — 순서만 맞으면 된다", type: "T2 개념" });
  s.addText("정확한 비용은 실행 전에 알 수 없다.\n그래서 플래너는 순위가 바뀌지 않을 만큼만 정확하면 된다.", { x: M, y: 1.8, w: 12.1, h: 1.25, fontSize: 21, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.2, margin: 0 });
  const cards = [
    ["단위 없음", "비용(LogEst)은 밀리초·바이트가 아니라 상댓값 — 경로끼리만 비교"],
    ["통계는 근사", "sqlite_stat1은 표본 평균 — 열 간 상관까지는 모른다 (29장)"],
    ["틀려도 정확성은 안 틀린다", "나쁜 계획은 느릴 뿐, 결과는 같다 — 최적화와 정확성의 분리"]
  ];
  cards.forEach(function (c, i) {
    const x = M + i * 4.15;
    card2(s, x, 3.5, 3.95, 2.5, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.28, y: 3.78, w: 3.4, h: 0.65, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.28, y: 4.5, w: 3.4, h: 1.3, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
})();

(function () { // 8. 같은 SQL, 전혀 다른 opcode 배열 (실측 2판)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 필요한가", title: "같은 SQL이 전혀 다른 프로그램이 된다 — 인덱스 전후", type: "T2 개념" });
  s.addText("SELECT a FROM t WHERE b='x50000';   -- 10만 행, 유일하게 바뀐 것은 인덱스 하나", { x: M, y: 1.52, w: 12.1, h: 0.35, fontSize: 13.5, fontFace: MONO, color: C.pri, margin: 0 });
  lib.codeCard(s, {
    x: M, y: 2.0, w: 6.1, h: 3.85, fs: 12, file: "EXPLAIN — 인덱스 없음 (실측)", lines: [
      ["0   Init       0 9", 0],
      ["1   OpenRead   0 2      ; t", 0],
      ["2   Rewind     0 8", 1],
      ["3   Column     0 1 1", 0],
      ["4   Ne         2 7 1    ; b != 'x50000'", 1],
      ["5   Rowid      0 3", 0],
      ["6   ResultRow  3 1", 0],
      ["7   Next       0 3      ; 루프 복귀", 1],
      ["8   Halt", 0],
      ["9   Transaction / Goto / String8 ...", 2],
      ["→ 풀스캔 + 필터, 12 opcode", 2]
    ]
  });
  lib.codeCard(s, {
    x: 6.95, y: 2.0, w: 5.78, h: 3.85, fs: 12, file: "EXPLAIN — CREATE INDEX i1 ON t(b); 후 (실측)", lines: [
      ["0   Init       0 9", 0],
      ["1   OpenRead   1 364    ; i1 (root=364)", 0],
      ["2   String8    0 1      ; 'x50000'", 0],
      ["3   SeekGE     1 8 1", 1],
      ["4   IdxGT      1 8 1", 1],
      ["5   IdxRowid   1 2      ; rowid = a", 0],
      ["6   ResultRow  2 1", 0],
      ["7   Next       1 4", 0],
      ["8   Halt", 0],
      ["9   Transaction / Goto ...", 2],
      ["→ 인덱스 직행, 11 opcode", 2]
    ]
  });
  lib.noteChip(s, M, 6.1, 11.4, "Rewind+Next의 \"모든 행\" 루프가 SeekGE의 \"거기부터\" 루프로 바뀌었다 — 이 결정을 오늘 추적한다.");
  s.addNotes("실측: /tmp/w9.db. 좌 = w9x.db(인덱스 없음), 우 = w9.db(i1 생성 후). addr 열은 opcode 주소(출력의 일부).");
})();

(function () { // 9. struct WhereInfo
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "WhereInfo — 플래닝 결과 전체를 담는 반환값", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 7.3, h: 3.5, file: "src/whereInt.h : struct WhereInfo", lines: [
      ["/* An instance of this object holds the complete state", 0],
      ["** of the query planner. */", 0],
      ["struct WhereInfo {", 0],
      ["  SrcList *pTabList;   /* List of tables in the join */", 0],
      ["  u8 nLevel;           /* Number of nested loop */", 1],
      ["  WhereLoop *pLoops;   /* List of all WhereLoop objects */", 0],
      ["  WhereClause sWC;     /* Decomposition of the WHERE clause */", 0],
      ["  WhereLevel a[FLEXARRAY];  /* each nest loop in WHERE */", 1],
      ["};", 0]
    ], caption: "필드 5개 이내 규칙 — 나머지(iBreak, nRowOut ...)는 whereInt.h에서."
  });
  lib.bullets(s, [
    "sqlite3WhereBegin()의 반환값이자 플래너의 \"결정서\"",
    "a[] 레벨마다 선택된 WhereLoop가 기록된다",
    "select.c는 이 객체를 받아 루프 코드를 마무리 발행",
    "sWC 안에 쪼개진 WHERE 항(Term)들이 산다"
  ], 8.25, 1.95, 4.5, 3.0, { fs: 14, gap: 10 });
  lib.noteChip(s, M, 5.6, 7.3, "6주 그림 재게시 — sqlite3Select가 where.c를 부르는 이 통로가 WhereInfo다.");
})();

(function () { // 10. WhereClause / WhereTerm
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "WhereClause / WhereTerm — Expr 트리의 \"AND 평면 뷰\"", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 5.95, h: 3.2, file: "src/whereInt.h : struct WhereTerm", lines: [
      ["/* X <op> <expr> 형태의 서브식 하나 */", 2],
      ["struct WhereTerm {", 0],
      ["  Expr *pExpr;       /* this term */", 0],
      ["  u16 eOperator;     /* A WO_xx value */", 1],
      ["  int leftCursor;    /* Cursor of X */", 0],
      ["  int iParent;       /* Disable pWC->a[iParent] */", 0],
      ["  Bitmask prereqAll; /* Bitmask of tables */", 0],
      ["};", 0]
    ]
  });
  lib.codeCard(s, {
    x: 6.8, y: 1.75, w: 5.95, h: 3.2, file: "src/whereInt.h : struct WhereClause", lines: [
      ["/* container for one or more WhereTerms */", 2],
      ["struct WhereClause {", 0],
      ["  WhereInfo *pWInfo;  /* processing context */", 0],
      ["  u8 op;              /* Split operator. TK_AND or TK_OR */", 1],
      ["  int nTerm;          /* Number of terms */", 0],
      ["  WhereTerm *a;       /* Each a[] is a term */", 1],
      ["};", 0]
    ]
  });
  lib.bullets(s, [
    "a=2 AND b='x' → Term 2개 — AND 단위로 쪼갠 배열 (트리가 아니라 평면)",
    "eOperator는 WO_EQ·WO_IN·WO_LT … 비트마스크 — 여러 연산자를 한 번에 검색",
    "leftCursor + u.x.leftColumn = 6주 해석 결과(커서·열 번호)의 재활용"
  ], M, 5.15, 12.1, 1.6, { fs: 14, gap: 8 });
  s.addNotes("6주 Expr 트리의 다른 뷰임을 강조. iParent는 OR 최적화에서 항을 비활성화할 때 쓰는 연결고리.");
})();

(function () { // 11. struct WhereLoop
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "WhereLoop — \"한 테이블을 읽는 한 가지 방법\" 후보 카드", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 7.3, h: 3.3, file: "src/whereInt.h : struct WhereLoop", lines: [
      ["/* an algorithm for evaluating one term of a join */", 2],
      ["struct WhereLoop {", 0],
      ["  Bitmask prereq;   /* loops that must run first */", 0],
      ["  LogEst rSetup;    /* One-time setup cost */", 1],
      ["  LogEst rRun;      /* Cost of running each loop */", 1],
      ["  LogEst nOut;      /* Estimated number of output rows */", 1],
      ["  ... u.btree.nEq   /* equality constraints 수 */", 0],
      ["};", 0]
    ], caption: "비용 3종(rSetup/rRun/nOut)이 전부 LogEst — 13~14장."
  });
  const cand = [["풀스캔", "nEq=0 · Rewind+Next"], ["IPK 등호", "nEq=1 · SeekRowid"], ["i1(b) 등호", "nEq=1 · SeekGE"]];
  cand.forEach(function (c, i) {
    const x = 8.25, y = 1.85 + i * 1.12;
    card2(s, x, y, 4.5, 0.95, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.25, y: y + 0.12, w: 4.0, h: 0.35, fontSize: 14.5, bold: true, fontFace: KR, color: i === 2 ? "9A5B08" : C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.25, y: y + 0.5, w: 4.0, h: 0.32, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("테이블 t의 후보 카드 3장 (예)", { x: 8.25, y: 5.25, w: 4.5, h: 0.3, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  lib.noteChip(s, M, 5.55, 7.3, "같은 테이블에 카드가 여러 장 — 카드 한 장이 곧 EXPLAIN QUERY PLAN의 한 줄.");
})();

(function () { // 12. [그림 1] 후보 → 경로 개념도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "후보(WhereLoop)들이 경로(WherePath)로 조합된다", type: "T4 구조" });
  s.addText("후보 WhereLoop — 테이블 t (예: WHERE b='x')", { x: 0.85, y: 1.62, w: 5.2, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const loops = [
    ["L1  풀스캔 (IPK 가짜 인덱스)", "rSetup 0 · rRun 182 · nOut 166", 0],
    ["L2  i1(b) 등호 nEq=1", "rSetup 0 · rRun ~20 · nOut 0*", 1],
    ["L3  자동 인덱스 (후보될 때만)", "rSetup N·logN · rRun ~40", 0]
  ];
  loops.forEach(function (L, i) {
    const y = 2.05 + i * 1.12;
    card2(s, 0.85, y, 4.55, 1.0, L[2] ? C.accSoft : C.tint2, L[2] ? C.acc : C.lineC);
    s.addText(L[0], { x: 1.08, y: y + 0.13, w: 4.1, h: 0.35, fontSize: 13.5, bold: true, fontFace: MONO, color: L[2] ? "9A5B08" : C.txt, margin: 0 });
    s.addText(L[1], { x: 1.08, y: y + 0.52, w: 4.1, h: 0.32, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
  });
  lib.arrowR(s, 5.55, 3.35, 1.05);
  s.addText("경로 WherePath\n(길이 1)", { x: 5.42, y: 2.75, w: 1.4, h: 0.6, fontSize: 11.5, bold: true, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  card2(s, 6.75, 2.05, 5.9, 1.0, C.accSoft, C.acc);
  s.addText("승자 경로  P = [L2]  — 총비용 rCost 최소", { x: 7.0, y: 2.18, w: 5.5, h: 0.35, fontSize: 14, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("aLoop[] = [L2] · nRow=0* · rCost ≈ 20", { x: 7.0, y: 2.56, w: 5.5, h: 0.32, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
  card2(s, 6.75, 3.27, 5.9, 0.78, C.tint2, C.lineC);
  s.addText("탈락  [L1] — 총비용 182 로 큼 (가지치기)", { x: 7.0, y: 3.27, w: 5.5, h: 0.78, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  card2(s, 6.75, 4.21, 5.9, 0.78, C.tint2, C.lineC);
  s.addText("탈락  [L3] — setup 비용 회수 불가로 제외", { x: 7.0, y: 4.21, w: 5.5, h: 0.78, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  card2(s, 0.85, 5.42, 11.8, 0.9, C.tint, C.lineC);
  s.addText("테이블이 2개(t, u)면? 경로는 순서까지 포함 — (t→u) vs (u→t). 솔버는 경로 \"길이\"를 1씩 늘려가며 각 단계 최상 mxChoice개만 살린다(동적 계획법, 20장).", { x: 1.1, y: 5.42, w: 11.3, h: 0.9, fontSize: 12.5, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  s.addText("* 수치는 소스의 TUNING 상수와 실측 sqlite_stat1(100000 1)로 유도한 값", { x: 0.85, y: 6.48, w: 11.5, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이 주의 대표 개념도 1/2. WhereLoop=노드, WherePath=그래프를 지나는 경로라는 whereInt.h 주석 비유를 그대로 시각화.");
})();

(function () { // 13. LogEst
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "LogEst — 모든 비용은 10·log₂ 의 16비트 정수", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 7.3, h: 3.9, file: "src/sqliteInt.h : LogEst", lines: [
      ["/* Estimated quantities ... are stored as 16-bit", 0],
      ["** logarithms.  For quantity X, the value stored", 0],
      ["** is 10*log2(X). */", 1],
      ["** Examples:", 0],
      ["**      1 -> 0              20 -> 43", 0],
      ["**      2 -> 10            100 -> 66", 0],
      ["**     10 -> 33           1024 -> 100", 1],
      ["**   10000 -> 132        1000000 -> 199", 0],
      ["typedef INT16_TYPE LogEst;", 1]
    ], caption: "\"LogEst\" = Logarithmic Estimate — 100000행은 166 (실측 stat1과 일치)."
  });
  const conv = [["1", "0"], ["2", "10"], ["10", "33"], ["100", "66"], ["1000", "99"], ["100000", "166"]];
  conv.forEach(function (v, i) {
    const y = 1.85 + i * 0.62;
    card2(s, 8.3, y, 2.0, 0.5, C.tint2, C.lineC);
    s.addText(v[0] + "행", { x: 8.3, y: y, w: 2.0, h: 0.5, align: "center", valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, margin: 0 });
    card2(s, 10.4, y, 2.0, 0.5, i === 5 ? C.accSoft : C.tint, i === 5 ? C.acc : C.lineC);
    s.addText(v[1], { x: 10.4, y: y, w: 2.0, h: 0.5, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: MONO, color: i === 5 ? "9A5B08" : C.pri, margin: 0 });
    if (i < 5) lib.arrowD(s, 10.15, y + 0.5, 0.1);
  });
  s.addText("행 수 → LogEst", { x: 8.3, y: 5.62, w: 4.1, h: 0.3, fontSize: 12, fontFace: KR, color: C.mut, align: "center", margin: 0 });
})();

(function () { // 14. [그림 2] LogEst 로그자
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "왜 로그인가 — 곱셈이 덧셈이 되는 \"곡선자\"", type: "T2 개념" });
  const x0 = 1.15, x1 = 12.15, yb = 3.05;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 - 0.25, y: yb, w: x1 - x0 + 0.5, h: 0.55, rectRadius: 0.04, fill: { color: C.tint }, line: { color: C.lineC, width: 0.8 } });
  const ticks = [[0, "1"], [10, "2"], [20, "4"], [30, "8"], [40, "16"], [50, "32"], [60, "64"], [70, "128"], [80, "256"], [90, "512"], [100, "1024"]];
  ticks.forEach(function (t) {
    const tx = x0 + (t[0] / 100) * (x1 - x0);
    s.addShape(p.shapes.LINE, { x: tx, y: yb - 0.14, w: 0, h: 0.14, line: { color: C.pri, width: 1.2 } });
    s.addText(t[1], { x: tx - 0.42, y: yb - 0.62, w: 0.84, h: 0.3, align: "center", fontSize: 11.5, fontFace: MONO, color: C.txt, margin: 0 });
    s.addShape(p.shapes.LINE, { x: tx, y: yb + 0.55, w: 0, h: 0.14, line: { color: C.pri, width: 1.2 } });
    s.addText(String(t[0]), { x: tx - 0.42, y: yb + 0.7, w: 0.84, h: 0.3, align: "center", fontSize: 11.5, fontFace: MONO, color: C.pri, margin: 0 });
  });
  s.addText("행 수 (곱셈의 세계)", { x: x0 - 0.2, y: yb - 1.05, w: 4.5, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("LogEst (덧셈의 세계)", { x: x0 - 0.2, y: yb + 1.05, w: 4.5, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  // 예시: 2 x 8 = 16  <->  10 + 30 = 40
  const pos10 = x0 + 0.10 * (x1 - x0), pos30 = x0 + 0.30 * (x1 - x0), pos40 = x0 + 0.40 * (x1 - x0);
  [[pos10, C.acc], [pos30, C.acc], [pos40, "2F7D4F"]].forEach(function (d) {
    s.addShape(p.shapes.OVAL, { x: d[0] - 0.07, y: yb + 0.2, w: 0.14, h: 0.14, fill: { color: d[1] }, line: { color: d[1], width: 0 } });
  });
  s.addText("2 × 8 = 16   ⇔   10 + 30 = 40     (등식 제약 1개 = 10행 감축 = −33)", { x: M, y: 4.55, w: 12.1, h: 0.4, align: "center", fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "곡선자(로그자)와 같은 원리 — 자를 밀어 덧셈하면 실제로는 곱셈이 된다",
    "INT16 하나로 1e-986 ~ 1e986 까지 — 오버플로 걱정 없는 비용 산술",
    "비용 합산(rSetup + rRun + 정렬)도, 감축(−33)도 전부 덧셈 한 번"
  ], M, 5.15, 12.1, 1.55, { fs: 14, gap: 8 });
  s.addNotes("그림 2/2 — 곡선자 비유. 위 눈금(행 수)은 불균등, 아래 눈금(LogEst)은 균등 — 로그자의 정의 그 자체.");
})();

// ============================================================ 3. T5 추적 (15~24)
(function () { // 15. sqlite3WhereBegin 진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "sqlite3WhereBegin — select.c가 부르는 관문", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 6", fs: 12,
    stack: [["sqlite3Select()", "select.c"], ["sqlite3WhereBegin()", "where.c", "cur"]],
    file: "src/where.c : sqlite3WhereBegin()",
    lines: [
      ["WhereInfo *sqlite3WhereBegin(", 0],
      ["  Parse *pParse,       /* The parser context */", 0],
      ["  SrcList *pTabList,   /* FROM clause: all tables */", 0],
      ["  Expr *pWhere,        /* The WHERE clause */", 1],
      ["  ExprList *pOrderBy,  /* An ORDER BY ... or NULL */", 0],
      ["  ... u16 wctrlFlags, int iAuxArg ){", 0],
      ["  WhereLoopBuilder sWLB;   /* The WhereLoop builder */", 1],
      ["  memset(&sWLB, 0, sizeof(sWLB));", 0],
      ["  testcase( pTabList->nSrc==BMS );", 0],
      ["  if( pTabList->nSrc>BMS ){", 0],
      ["    sqlite3ErrorMsg(pParse, \"at most %d tables in a join\", BMS);", 0],
      ["  }", 0]
    ],
    caption: "6주 스택 재소환 — 파서 트리 완성 직후, select.c가 WHERE 일 처리를 여기 위탁한다."
  });
  s.addNotes("추적 6단계의 문. 반환값이 WhereInfo(9장). BMS=64 비트마스크 → 조인 테이블 64개 한도.");
})();

(function () { // 16. 1 sqlite3WhereSplit
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "① sqlite3WhereSplit — WHERE를 AND 단위 Term으로", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 6",
    stack: [["sqlite3Select()", "select.c"], ["sqlite3WhereBegin()", "where.c"], ["sqlite3WhereSplit()", "whereexpr.c", "cur"]],
    file: "src/whereexpr.c : sqlite3WhereSplit()",
    lines: [
      ["void sqlite3WhereSplit(WhereClause *pWC, Expr *pExpr, u8 op){", 0],
      ["  Expr *pE2 = sqlite3ExprSkipCollateAndLikely(pExpr);", 0],
      ["  pWC->op = op;", 0],
      ["  if( pE2->op!=op ){", 0],
      ["    whereClauseInsert(pWC, pExpr, 0);", 1],
      ["  }else{", 0],
      ["    sqlite3WhereSplit(pWC, pE2->pLeft, op);", 1],
      ["    sqlite3WhereSplit(pWC, pE2->pRight, op);", 1],
      ["  }", 0],
      ["}", 0]
    ],
    caption: "호출부 where.c:6950 — sqlite3WhereSplit(&pWInfo->sWC, pWhere, TK_AND). assert 2줄 생략."
  });
  lib.noteChip(s, M, 6.05, 11.5, "버전 노트 — 3.54.1에서 이 함수는 whereexpr.c에 있다(과거 where.c). 발췌는 항상 grep으로 실제 파일을 확인한다.");
  s.addNotes("AND 트리를 재귀로 내려가 잎을 Term으로 등록. OR일 때도 같은 함수를 TK_OR로 재사용(whereexpr.c:722).");
})();

(function () { // 17. 2 whereLoopAddAll
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "② whereLoopAddAll — 테이블마다 후보 루프 수집", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 6",
    stack: [["sqlite3Select()", "select.c"], ["sqlite3WhereBegin()", "where.c"], ["whereLoopAddAll()", "where.c", "cur"]],
    file: "src/where.c : whereLoopAddAll()",
    lines: [
      ["static int whereLoopAddAll(WhereLoopBuilder *pBuilder){", 0],
      ["  SrcItem *pEnd = &pTabList->a[pWInfo->nLevel];", 0],
      ["  pBuilder->iPlanLimit = SQLITE_QUERY_PLANNER_LIMIT;", 1],
      ["  for(iTab=0, pItem=pTabList->a; pItem<pEnd; iTab++, pItem++){", 1],
      ["    pNew->iTab = iTab;", 0],
      ["    pNew->maskSelf = sqlite3WhereGetMask(...);", 0],
      ["    ...   /* 이 테이블의 후보 수집 — 다음 장 */", 2],
      ["  }", 0],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "FROM 절 왼쪽→오른쪽 순회. CROSS/OUTER JOIN은 재배치 금지 비트마스크를 심는다(37장)."
  });
  s.addNotes("iPlanLimit 20000에서 출발해 테이블마다 +1000(6장 상수). 실제 후보 생성은 다음 단계 AddBtree.");
})();

(function () { // 18. 3 whereLoopAddBtree 전반
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "③ whereLoopAddBtree 전반 — 인덱스마다 후보 카드", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 6",
    stack: [["sqlite3WhereBegin()", "where.c"], ["whereLoopAddAll()", "where.c"], ["whereLoopAddBtree()", "where.c", "cur"]],
    file: "src/where.c : whereLoopAddBtree()",
    lines: [
      ["static int whereLoopAddBtree(", 0],
      ["    WhereLoopBuilder *pBuilder, Bitmask mPrereq ){", 0],
      ["  Index sPk;    /* A fake index object for the primary key */", 1],
      ["  ...", 2],
      ["  /* Create a fake Index object in local variable sPk to", 0],
      ["  ** represent the rowid primary key index. */", 0],
      ["  memset(&sPk, 0, sizeof(Index));", 0],
      ["  sPk.nKeyCol = 1;   sPk.idxType = SQLITE_IDXTYPE_IPK;", 1],
      ["  aiRowEstPk[0] = pTab->nRowLogEst;", 0],
      ["  sPk.pNext = pFirst;   /* 실제 인덱스들을 뒤에 연결 */", 0],
      ["  pProbe = &sPk;", 0]
    ],
    caption: "rowid 테이블엔 항상 \"가짜 IPK 인덱스\"가 후보 0번 — 그래서 풀스캔도 후보 경쟁의 하나다."
  });
  s.addNotes("sPk 스택 변수 = 진짜 Index 객체 흉내(메모리 없는 가짜 인덱스). 이 리스트를 따라 whereLoopAddBtreeIndex가 각 후보 비용을 계산한다.");
})();

(function () { // 19. 4 whereLoopAddBtree 후반 + 후보 루프 표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "④ whereLoopAddBtree 후반 — 비용 상수와 후보 루프 표", type: "T5 추적" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 6.55, h: 2.6, file: "src/where.c : whereLoopAddBtree() — 스캔 비용",
    lines: [
      ["if( pProbe->idxType==SQLITE_IDXTYPE_IPK ){", 0],
      ["  pNew->wsFlags = WHERE_IPK;", 0],
      ["  /* Full table scan */", 0],
      ["  /* TUNING: Cost of full table scan is 3.0*N.  The 3.0", 0],
      ["  ** factor ... discourages the use of full table scans */", 0],
      ["  pNew->rRun = rSize + 16;", 1],
      ["}", 0]
    ], caption: "×3.0 = LogEst +16 — 스캔에 벌점. STAT4 있으면 −2 완화."
  });
  tbl(s, 7.4, 1.7, 5.3, [2.15, 1.05, 1.05, 1.05],
    ["후보 WhereLoop (t)", "rSetup", "rRun", "nOut"],
    [["풀스캔 (IPK)", "0", "182", "166"],
     ["i1(b=?) 등호 · 통계 有", "0", "~20", "0"],
     ["i1(b=?) 등호 · 통계 無", "0", "~20", "133"]],
    { winRow: 1, monoCols: [1, 2, 3], fs: 11.5, rh: 0.5 });
  s.addText("유도 근거 — rSize=166(10만 행) · 스캔 +16(3.0×) · 통계 없는 등식 −33(10행 감축) · 통계 有 nOut=0(stat1 \"100000 1\")", { x: 7.4, y: 3.95, w: 5.3, h: 0.95, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  lib.noteChip(s, M, 4.65, 11.5, "이 주의 표 1/3 — 후보 루프 표. 같은 테이블의 후보들이 LogEst 3개(rSetup/rRun/nOut)로 겨룬다.");
  s.addNotes("TUNING 주석의 3.0이 LogEst 덧셈(+16)으로 구현돼 있음을 보여주는 대표 장면. 수치는 공식에서 유도.");
})();

(function () { // 20. 5 wherePathSolver + 비용 비교 표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "⑤ wherePathSolver — 동적 계획법으로 최소 비용 경로", type: "T5 추적" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 6.55, h: 2.95, fs: 12.5, file: "src/where.c : wherePathSolver()",
    lines: [
      ["static int wherePathSolver(WhereInfo *pWInfo,", 0],
      ["                           LogEst nRowEst){", 0],
      ["  int mxChoice;  /* max simultaneous paths */", 0],
      ["  /* TUNING: mxChoice ... paths to preserve", 0],
      ["  **  at each step:  nLoop 1->1, 2->5, 3+->12/18 */", 0],
      ["  if( nLoop<=1 ){ mxChoice = 1; }", 1],
      ["  else if( nLoop==2 ){ mxChoice = 5; }", 1],
      ["  ...  /* 길이 1 최상 → 길이 2 최상 → 확장 */", 2],
      ["}", 0]
    ], caption: "N-최적 경로만 유지하며 길이를 늘린다 — whereInt.h의 \"solver\" 주석 그대로."
  });
  tbl(s, 7.4, 1.7, 5.3, [2.0, 0.85, 0.85, 0.8, 0.8],
    ["경로 (WHERE a=2, 10만 행)", "rSetup", "rRun", "nOut", "판정"],
    [["IPK 직행 (rowid=?)", "0", "33", "0", "승"],
     ["풀스캔 (가짜 IPK)", "0", "182", "166", "패"]],
    { winRow: 0, monoCols: [1, 2, 3], fs: 11.5, rh: 0.55 });
  s.addText("이 주의 표 2/3 — 비용 비교 표. 단위 없음: 상대 비교만이 의미를 가진다.", { x: 7.4, y: 3.55, w: 5.3, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  lib.noteChip(s, M, 4.8, 11.5, "실제로 a=2는 이 경쟁조차 거치지 않는다 — 다음 장 직전, whereShortCut 지름길이 먼저 당첨을 확정한다(23장).");
  s.addNotes("solver는 ORDER BY 반영해 두 번 호출(0으로 한 번, nRowEst로 한 번 — where.c:7115~7119).");
})();

(function () { // 21. 6 루프 코드 생성
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "⑥ 루프 코드 생성 — 결정된 경로가 opcode가 된다", type: "T5 추적" });
  lib.trace(s, {
    step: "6 / 6",
    stack: [["sqlite3WhereBegin()", "where.c"], ["WhereCodeOneLoopStart()", "wherecode.c", "cur"]],
    file: "src/wherecode.c : sqlite3WhereCodeOneLoopStart()",
    lines: [
      ["/* where.c:7490 — 결정된 레벨마다 호출 */", 2],
      ["notReady = sqlite3WhereCodeOneLoopStart(", 2],
      ["    pParse, v, pWInfo, ii, pLevel, notReady);", 2],
      ["", 0],
      ["/* 등식 rowid → 직행 */", 2],
      ["sqlite3VdbeAddOp3(v, OP_SeekRowid,", 1],
      ["                    iCur, addrNxt, iRowidReg);", 1],
      ["/* 스캔 → 루프 */", 2],
      ["sqlite3VdbeAddOp2(v, bRev ? OP_Last : OP_Rewind,", 1],
      ["                    iCur, pLevel->addrHalt);", 1]
    ],
    caption: "플래너의 결정(wsFlags)이 그대로 opcode 갈래를 고른다 — 6주 코드 생성과 여기서 만난다."
  });
  s.addNotes("발췌는 설명 주석 3줄 포함(원문에 없는 요약 줄은 뮤트 처리). 실제 발췌 지점: wherecode.c:1769(SeekRowid), 1841(Rewind). wherecode.c는 루프 코드 생성 전담 파일 — 3.54.1 분리 구조.");
})();

(function () { // 22. 추적 6단계 정리 (대표 그림)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "6단계 정리 — WhereBegin에서 opcode까지", type: "T4 구조" });
  const steps = [
    ["1", "sqlite3WhereBegin", "where.c", "관문·WhereInfo 생성"],
    ["2", "sqlite3WhereSplit", "whereexpr.c", "AND → Term 배열"],
    ["3", "whereLoopAddAll", "where.c", "테이블별 후보 수집"],
    ["4", "whereLoopAddBtree", "where.c", "인덱스마다 비용"],
    ["5", "wherePathSolver", "where.c", "경로 조합·최소 비용"],
    ["6", "CodeOneLoopStart", "wherecode.c", "경로 → opcode"]
  ];
  const bw = 1.86, gap = 0.185, x0 = M + 0.05, y0 = 2.35;
  steps.forEach(function (st, i) {
    const x = x0 + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y0, w: bw, h: 1.75, rectRadius: 0.06, fill: { color: i === 5 ? "EFF6F0" : C.tint }, line: { color: i === 5 ? "2F7D4F" : C.lineC, width: i === 5 ? 1.4 : 0.8 }, shadow: lib.sh() });
    s.addText(st[0], { x: x + 0.12, y: y0 + 0.1, w: 0.5, h: 0.42, fontSize: 19, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[1], { x: x + 0.1, y: y0 + 0.58, w: bw - 0.2, h: 0.55, fontSize: 10.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.1, y: y0 + 1.13, w: bw - 0.2, h: 0.3, fontSize: 9.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(st[3], { x: x + 0.1, y: y0 + 1.4, w: bw - 0.2, h: 0.32, fontSize: 9.5, fontFace: KR, color: C.pri, margin: 0 });
    if (i < 5) s.addShape(p.shapes.LINE, { x: x + bw + 0.015, y: y0 + 0.85, w: gap - 0.03, h: 0, line: { color: C.acc, width: 1.6, endArrowType: "triangle" } });
  });
  s.addShape(p.shapes.LINE, { x: x0 + bw / 2, y: 1.98, w: 5 * (bw + gap), h: 0, line: { color: "2F7D4F", width: 1.4, dashType: "dash" } });
  s.addShape(p.shapes.LINE, { x: x0 + bw / 2, y: 2.02, w: 0, h: 0.3, line: { color: "2F7D4F", width: 1.4, endArrowType: "triangle" } });
  s.addShape(p.shapes.LINE, { x: x0 + 5 * (bw + gap) + bw / 2, y: 2.02, w: 0, h: 0.3, line: { color: "2F7D4F", width: 1.4, endArrowType: "triangle" } });
  s.addText("whereShortCut 지름길 — 단일 테이블 + rowid 등식이면 1에서 곧장 6으로 (23장)", { x: M, y: 1.62, w: 12.1, h: 0.32, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: "2F7D4F", margin: 0 });
  card2(s, M, 4.55, 11.5, 1.5, C.tint2, C.lineC);
  s.addText("입력 Expr 트리(5주) → Term 배열 → WhereLoop 후보 → WherePath 경로 → aOp[] 명령 배열(7주).\n플래너는 4~7주가 만든 세계의 \"한가운데\"에서 일한다 — 위의 산출물을 다시 위의 언어로 번역.", { x: M + 0.3, y: 4.55, w: 10.9, h: 1.5, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("이 주의 대표 그림. 2·6단계의 실제 파일(whereexpr.c/wherecode.c)이 다른 색 배경 — 54장 버전 노트로 연결.");
})();

(function () { // 23. whereShortCut
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "예시 쿼리의 빠른 경로 — whereShortCut", type: "T5 추적" });
  lib.trace(s, {
    step: "지름길",
    stack: [["sqlite3WhereBegin()", "where.c"], ["whereShortCut()", "where.c", "cur"]],
    file: "src/where.c : whereShortCut()",
    lines: [
      ["/* sqlite3WhereBegin() 안에서 — where.c:7089 */", 2],
      ["if( nTabList!=1 || whereShortCut(&sWLB)==0 ){", 1],
      ["  rc = whereLoopAddAll(&sWLB);  /* 실패 시만 후보 경쟁 */", 0],
      ["}", 0],
      ["/* whereShortCut() 안에서 */", 2],
      ["  pLoop->wsFlags =", 0],
      ["      WHERE_COLUMN_EQ|WHERE_IPK|WHERE_ONEROW;", 1],
      ["  pLoop->u.btree.nEq = 1;", 0],
      ["  /* TUNING: Cost of a rowid lookup is 10 */", 0],
      ["  pLoop->rRun = 33;  /* 33==sqlite3LogEst(10) */", 1]
    ],
    caption: "SELECT b FROM t WHERE a=2 — 테이블 1개 + rowid 등식 → 비용 계산 없이 즉시 확정."
  });
  s.addNotes("6주 56장 질문의 정답 장면. UNIQUE 인덱스 전체 등식도 같은 지름길(rRun=39). IPK는 rowid=?) 실측으로 확인(30장).");
})();

(function () { // 24. 직행 vs 스캔 흐름 그림
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — WHERE가 계획이 되기까지", title: "두 프로그램의 실행 흐름 — 직행 9개 vs 스캔 12개", type: "T4 구조" });
  function opCol(x, title, ops, hl) {
    s.addText(title, { x: x, y: 1.55, w: 4.9, h: 0.34, align: "center", fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    const bw = 3.9, bh = 0.345, gap = 0.055, x0 = x + 0.5;
    ops.forEach(function (op, i) {
      const y = 1.98 + i * (bh + gap);
      const on = hl.indexOf(op.split(" ")[0]) >= 0;
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0, y: y, w: bw, h: bh, rectRadius: 0.03, fill: { color: on ? C.accSoft : C.tint2 }, line: { color: on ? C.acc : C.lineC, width: on ? 1.1 : 0.6 } });
      s.addText(op, { x: x0 + 0.15, y: y, w: bw - 0.3, h: bh, fontSize: 11.5, fontFace: MONO, color: on ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
      if (i < ops.length - 1) s.addShape(p.shapes.LINE, { x: x0 + bw / 2, y: y + bh, w: 0, h: gap, line: { color: C.mut, width: 1, endArrowType: "triangle" } });
    });
    return x0;
  }
  opCol(M + 0.1, "WHERE a=2 — IPK 직행 (실측)", ["Init 0 7", "OpenRead 0 2  (t)", "Integer 2 1", "SeekRowid 0 6 1", "Column 0 1 2", "ResultRow 2 1", "Halt", "Transaction", "Goto 0 1"], ["SeekRowid"]);
  opCol(7.15, "WHERE b='x' — 인덱스 없음 스캔 (실측)", ["Init 0 9", "OpenRead 0 2  (t)", "Rewind 0 8", "Column 0 1 1", "Ne 2 7 1", "Rowid 0 3", "ResultRow 3 1", "Next 0 3", "Halt", "Transaction", "String8 'x'", "Goto 0 1"], ["Rewind", "Next"]);
  // 스캔 루프 복귀 호(Next → Column): 오른쪽으로 나갔다가 위로, 화살촉이 Column으로
  const bx0 = 7.65, bx1 = 11.55, yNext = 1.98 + 7 * 0.4 + 0.17, yCol = 1.98 + 3 * 0.4 + 0.17, xo = 11.85;
  s.addShape(p.shapes.LINE, { x: bx1, y: yNext, w: xo - bx1, h: 0, line: { color: C.acc, width: 1.6 } });
  s.addShape(p.shapes.LINE, { x: xo, y: yCol, w: 0, h: yNext - yCol, line: { color: C.acc, width: 1.6 } });
  s.addShape(p.shapes.LINE, { x: bx1 + 0.05, y: yCol, w: xo - bx1 - 0.05, h: 0, line: { color: C.acc, width: 1.6, beginArrowType: "triangle" } });
  s.addText("주황 호 = Next → Column 루프 (10만 회)", { x: 8.9, y: 6.74, w: 3.9, h: 0.3, align: "right", fontSize: 11, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  s.addNotes("실측 EXPLAIN(8장)의 세로 판. 좌: SeekRowid 한 번에 리프 도착. 우: Rewind~Next 루프가 행 수만큼 반복 — 비용 차이의 본질.");
})();

// ============================================================ 4. 변형·예외 (25~34)
(function () { // 25. 두 번째 쿼리 도입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "두 번째 쿼리 — 인덱스 없는 열은 선택의 여지가 없다", type: "T5 추적" });
  lib.trace(s, {
    step: "후보 1개",
    stack: [["sqlite3WhereBegin()", "where.c"], ["whereLoopAddAll()", "where.c"], ["whereLoopAddBtree()", "where.c", "cur"]],
    file: "src/where.c : whereLoopAddBtree() — sPk 하나뿐",
    lines: [
      ["/* SELECT a FROM t WHERE b='x'  (b에는 인덱스 없음) */", 2],
      ["", 0],
      ["pFirst = pSrc->pSTab->pIndex;   /* 실제 인덱스: 없음 */", 0],
      ["if( pSrc->fg.notIndexed==0 ){", 0],
      ["  sPk.pNext = pFirst;           /* sPk 뒤에도 없음 */", 1],
      ["}", 0],
      ["pProbe = &sPk;   /* 후보 = 가짜 IPK(=풀스캔) 하나 */", 1],
      ["", 0],
      ["→ EQP 실측:  `--SCAN t", 1]
    ],
    caption: "b='x'는 그 어떤 인덱스에도 흡수 불가 — Term은 남아 필터(Ne)로만 쓰인다(24장 오른쪽)."
  });
  lib.termCard(s, { x: 8.0, y: 5.62, w: 4.7, h: 1.32, title: "실측 — 인덱스 없는 b", fs: 12, lines: [
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT a FROM t WHERE b='x';", 0],
    ["`--SCAN t", 1]
  ]});
  s.addNotes("후보가 하나뿐인 경우 — 플래너의 자유는 인덱스가 있어야 존재한다는 반면교사. CREATE INDEX가 오르는 순간(45장) 3종 변신이 시작.");
})();

(function () { // 26. sqlite_stat1
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "sqlite_stat1 — ANALYZE가 남기는 통계 표", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.6, h: 2.6, title: "실측 — /tmp/w9.db (10만 행)", fs: 13, lines: [
    ["sqlite> ANALYZE;", 0],
    ["sqlite> SELECT * FROM sqlite_stat1;", 0],
    ["t|i1|100000 1", 1],
    ["", 1],
    ["-- 해독: t.i1은 100000행, 키 값마다 평균 1행", 2]
  ]});
  lib.bullets(s, [
    "형식: 테이블 | 인덱스 | \"행 수 선택도1 선택도2 ...\"",
    "생산자는 analyze.c(ANALYZE 문) — 소비자가 where.c",
    "통계가 있으면 nOut이 추측(−33)에서 실측(LogEst 0)으로"
  ], 7.6, 1.95, 5.15, 2.4, { fs: 14, gap: 9 });
  lib.codeCard(s, {
    x: M, y: 4.7, w: 6.6, h: 1.75, fs: 12.5, file: "src/where.c : 통계 반영 지점(이름)",
    lines: [
      ["whereEqualScanEst()   /* 등식의 nOut을 stat으로 */", 1],
      ["whereRangeScanEst()  /* 범위의 nOut을 stat으로 */", 0]
    ], caption: "둘 다 SQLITE_ENABLE_STAT4 빌드에서는 더 정밀(samples)해진다 — 기본 빌드는 stat1."
  });
  s.addNotes("실측값 100000 1 — 100000행(LogEst 166), i1 키당 1행(LogEst 0). 27장 대비: 통계 없으면 기본 추정치로 돌아간다.");
})();

(function () { // 27. 기본 추정치 상수
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "통계가 없을 때 — 하드코딩된 기본 추정치", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 6.7, h: 2.9, file: "src/build.c : sqlite3DefaultRowEst()", lines: [
      ["/* Fill aiRowEst[] with default information -", 0],
      ["** to be used when we have not run ANALYZE. */", 0],
      ["void sqlite3DefaultRowEst(Index *pIdx){", 0],
      ["            /*        10,  9,  8,  7,  6 */", 0],
      ["  static const LogEst aVal[] = {", 0],
      ["      33, 32, 30, 28, 26", 1],
      ["  };", 0],
      ["  ...  /* aiRowEst[0]: 모르면 guess 1 million */", 2],
      ["}", 0]
    ], caption: "등식 1개 = 10행 감축(−33), 2번째 −32, 3번째 −30 ... — 세대를 거듭할수록 덜 줄어든다."
  });
  lib.codeCard(s, {
    x: 7.55, y: 1.75, w: 5.15, h: 2.9, fs: 12, file: "src/where.c : 소비하는 곳", lines: [
      ["/* 등식 n개 = aiRowLogEst 차만큼 감축 */", 2],
      ["pNew->nOut +=", 0],
      ["  (pProbe->aiRowLogEst[nEq]", 1],
      ["   - pProbe->aiRowLogEst[nEq-1]);", 1],
      ["", 0],
      ["/* IS NULL은 등식보다 2배 많게 */", 2],
      ["pNew->nOut += 10;", 0]
    ], caption: "기본값 정의는 build.c, 소비는 where.c — 파일 2개가 짝을 이룬다."
  });
  lib.noteChip(s, M, 5.0, 11.5, "통계 없는 테이블은 \"100만 행\"으로 추측된다 — 작은 테이블을 스캔하지 않는 이유이자, 큰 테이블에서 계획이 틀리는 원인(29장).");
  s.addNotes("과제의 10행 감축 상수. where.c 안에 있지 않고 build.c에 있음 — grep으로 짝을 찾아 보여주는 것이 포인트.");
})();

(function () { // 28. analyze.c는 이름만
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "analyze.c는 오늘 이름만 — 우리는 소비자 관점", type: "T2 개념" });
  const flow = [["ANALYZE;", "사용자 명령", "t / i1 표본 스캔"], ["sqlite_stat1", "통계 저장", "\"100000 1\" 한 행"], ["where.c", "비용 계산에 반영", "nOut 추측 → 실측"]];
  flow.forEach(function (f, i) {
    const x = M + i * 4.15;
    card2(s, x, 2.0, 3.95, 2.15, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(f[0], { x: x + 0.28, y: 2.3, w: 3.4, h: 0.5, fontSize: 17, bold: true, fontFace: MONO, color: i === 2 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(f[1], { x: x + 0.28, y: 2.92, w: 3.4, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(f[2], { x: x + 0.28, y: 3.3, w: 3.4, h: 0.6, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 2) lib.arrowR(s, x + 3.97, 3.05, 0.16);
  });
  lib.bullets(s, [
    "생산자(analyze.c, 2012줄)는 15주 읽을거리 — 샘플링과 stat4 기록이 본체",
    "오늘의 촛점: 이 한 행이 플래너의 nOut을 어떻게 바꾸는가",
    "ANALYZE는 자동이 아니다 — 사용자가 실행한 만큼만 신선하다"
  ], M, 4.6, 12.1, 1.7, { fs: 14.5, gap: 9 });
})();

(function () { // 29. 플래너가 틀리는 전형
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "플래너가 틀리는 전형 3가지 — 언제나 추정의 한계", type: "T2 개념" });
  tbl(s, M, 1.9, 12.1, [2.3, 4.6, 5.2],
    ["사례", "무슨 일이", "처방"],
    [["통계 낡음", "ANALYZE 후 100만 행 INSERT — 10만 행 시절 계획 사용", "대량 적재 뒤 ANALYZE 재실행"],
     ["상관 열", "b='x' AND c='x' — 독립 가정으로 nOut 과소평가", "인덱스 (b,c) 복합열 · stat4"],
     ["범위 과대평가", "b LIKE 'v99%' 의 선택도를 모름 — 등식처럼 취급", "범위 열 앞쪽 배치 · 실측 비교"]],
    { fs: 12.5, rh: 0.95, boldCol0: true });
  lib.noteChip(s, M, 5.6, 12.1, "공통 원리 — 플래너는 \"평균\"으로 결정한다. 내 데이터가 평균이 아니면 계획도 평균이 아니다.");
})();

(function () { // 30. EQP 어휘 표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "EXPLAIN QUERY PLAN 어휘 4종 — 3.54.1 실측", type: "T3 코드" });
  tbl(s, M, 1.85, 12.1, [4.7, 4.1, 3.3],
    ["EQP 출력 (실측 그대로)", "의미", "결정 코드"],
    [["`--SCAN t", "전체 스캔 + 필터 루프", "isSearch=0"],
     ["`--SEARCH t USING INDEX i1 (b=?)", "인덱스 탐색 + 테이블 조회", "INDEX %s"],
     ["`--SEARCH t USING COVERING INDEX i1 (b=?)", "인덱스만으로 완결(테이블 미개)", "COVERING INDEX"],
     ["`--SEARCH t USING INTEGER PRIMARY KEY (rowid=?)", "rowid 직행 — whereShortCut", "INTEGER PRIMARY KEY"]],
    { fs: 11.5, rh: 0.85, monoCols: [0], winRow: 3 });
  lib.noteChip(s, M, 6.0, 12.1, "이 주의 표 3/3. 네 문장 전부 이 수업의 /tmp/w9.db에서 실측한 출력이다 — 43장 시연의 답안지.");
  s.addNotes("48장 시연에서 이 표와 터미널을 1:1 대조한다. 범위 검색이면 (rowid>? AND rowid<?) 형태로 확장.");
})();

(function () { // 31. EQP 출력의 출처
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "EQP 문장은 누가 만드나 — 문자열 조립의 현장", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 7.4, h: 3.6, file: "src/wherecode.c : sqlite3WhereExplainOneScan()", lines: [
      ["isSearch = (flags&(WHERE_BTM_LIMIT|WHERE_TOP_LIMIT))!=0", 1],
      ["        || ((flags&WHERE_VIRTUALTABLE)==0", 0],
      ["           && (pLoop->u.btree.nEq>0))", 0],
      ["        || (wctrlFlags&(WHERE_ORDERBY_MIN|WHERE_ORDERBY_MAX));", 0],
      ["", 0],
      ["sqlite3_str_appendf(&str, \"%s %S%s\",", 0],
      ["   isSearch ? \"SEARCH\" : \"SCAN\",", 1],
      ["   pItem, ...);", 0],
      ["...", 2],
      ["sqlite3_str_appendf(&str, \" USING INTEGER PRIMARY KEY", 0],
      ["                            (rowid=%c?)\", cRangeOp);", 0]
    ], caption: "SCAN/SEARCH의 갈림은 이 3줄 — nEq(흡수한 등식 수)가 0이면 SCAN."
  });
  lib.bullets(s, [
    "OP_Explain opcode 하나에 이 문자열이 p4로 실린다",
    "호출부: where.c:7486 — 루프 코드 직전",
    "3.54.1에서 함수는 wherecode.c 소속(버전 노트 54장)"
  ], 8.35, 1.95, 4.4, 2.6, { fs: 13.5, gap: 10 });
  lib.noteChip(s, M, 5.85, 7.4, "EXPLAIN QUERY PLAN = 이 OP_Explain의 문자열을 출력하는 모드 (explain==2).");
})();

(function () { // 32. EQP와 EXPLAIN의 관계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "EQP는 요약, EXPLAIN은 전체 listing", type: "T2 개념" });
  lib.bullets(s, [
    "EXPLAIN QUERY PLAN — 계획 1~3줄: \"어떻게 훑을지\"",
    "EXPLAIN — opcode 전체: \"만들어진 프로그램\"",
    "느린 쿼리 처방 순서는 항상 EQP부터 (63장)",
    ".eqp full — 쉘 명령 하나로 둘 다 한 화면에"
  ], M, 1.95, 5.4, 3.2, { fs: 15, gap: 12 });
  lib.termCard(s, { x: 6.35, y: 1.8, w: 6.35, h: 4.0, title: "실측 — .eqp full (3.54.1)", fs: 12, lines: [
    ["sqlite> .eqp full", 0],
    ["sqlite> SELECT a FROM t WHERE b='x50000';", 0],
    ["QUERY PLAN", 1],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1],
    ["addr  opcode         p1    p2    p3", 1],
      ["----  -------------  ----  ----  ----", 1],
    ["0     Init           0     10    0", 1],
    ["1     OpenRead       1     364   0  k(2,,)", 1],
    ["2     Explain        2     0     42  SEARCH t ...", 2],
    ["...   (opcode 이어짐 — 11장 8판 참조)", 2]
  ]});
  s.addNotes("실측 포인트: addr 2의 OP_Explain p4에 EQP 문자열이 그대로 들어있다 — 요약이 프로그램의 일부로 컴파일된다.");
})();

(function () { // 33. COVERING INDEX
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 · 예외", title: "COVERING INDEX — 질의가 테이블을 열지 않는 마법", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.7, h: 2.5, title: "실측 — 같은 WHERE, 다른 SELECT", fs: 12.5, lines: [
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT a FROM t WHERE b='x';   -- a=rowid", 0],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1],
    ["sqlite> ... SELECT c FROM t WHERE b='x';  -- c=추가 열", 0],
    ["`--SEARCH t USING INDEX i1 (b=?)", 1]
  ]});
  lib.bullets(s, [
    "모든 인덱스 리프에는 rowid가 들어 있다 — i1(b)만으로 b와 a(=rowid)까지 커버",
    "추가 열 c가 필요한 순간 테이블 조회가 다시 필요 → COVERING이 사라진다",
    "커버링 = 커서 하나로 끝 — 10주 인덱스 셀 포맷에서 그 구조를 본다"
  ], 7.7, 1.95, 5.0, 2.6, { fs: 13.5, gap: 10 });
  lib.noteChip(s, M, 4.65, 11.5, "시연 45장의 결과가 \"INDEX\"가 아니라 \"COVERING INDEX\"로 나온 이유 — a가 INTEGER PRIMARY KEY(rowid)라서.");
  s.addNotes("45장 예상 출력의 미묘한 차이를 미리 해부. 두 실측 모두 /tmp/w9.db(열 c 추가 후)에서.");
})();

(function () { // 34. 방향 전환의 의미
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리로 가는 길", title: "방향 전환의 의미 — 아래의 사정이 위의 결정을 만든다", type: "T2 개념" });
  card2(s, M, 1.85, 5.6, 2.6, C.tint2, C.lineC);
  s.addText("4~8주 (P2)", { x: M + 0.3, y: 2.1, w: 5.0, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("위가 아래를 만든다", { x: M + 0.3, y: 2.5, w: 5.0, h: 0.45, fontSize: 19, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("SQL → 토큰 → 트리 → opcode → 실행\n명령을 내리는 방향", { x: M + 0.3, y: 3.05, w: 5.0, h: 0.95, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  lib.arrowR(s, 6.35, 3.15, 0.6);
  card2(s, 7.1, 1.85, 5.6, 2.6, C.accSoft, C.acc);
  s.addText("9주~ (P3)", { x: 7.4, y: 2.1, w: 5.0, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("아래의 사정이 위의 결정을", { x: 7.4, y: 2.5, w: 5.0, h: 0.45, fontSize: 19, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("행 수 · 인덱스 구조 · 페이지 비용이\nopcode의 모양을 바꾼다", { x: 7.4, y: 3.05, w: 5.0, h: 0.95, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  s.addText("9주의 \"비용\"은 아직 숫자일 뿐 — 그 실체(페이지 몇 장, 트리 몇 층)는 10주 B-Tree에서 만난다.\n플래너가 세던 \"셀의 수\"가 디스크의 무엇인지가 다음 주의 질문이다.", { x: M, y: 4.85, w: 12.1, h: 1.1, fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.3, margin: 0 });
})();

// ============================================================ 5. 예비·심화 1 (35~42)
(function () { // 35. OR 처리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — OR 절도 Term으로 쪼개 후보가 된다", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.6, h: 2.2, title: "실측 — OR 질의", fs: 12.5, lines: [
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT a FROM t", 0],
    ["   ...> WHERE b='x1' OR b='x99999';", 0],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1]
  ]});
  lib.codeCard(s, {
    x: 7.55, y: 1.8, w: 5.15, h: 2.2, fs: 12, file: "src/whereexpr.c : OR 분해", lines: [
      ["sqlite3WhereSplit(pOrWc, pExpr, TK_OR);", 1],
      ["/* OR 항마다 다시 AND로 쪼개 */", 2],
      ["sqlite3WhereSplit(pAndWC,", 0],
      ["   pOrTerm->pExpr, TK_AND);", 0]
    ], caption: "같은 Split 함수가 TK_AND와 TK_OR 양쪽에 재사용된다."
  });
  lib.bullets(s, [
    "같은 인덱스의 OR은 한 번의 범위 탐색으로 병합될 수 있다",
    "서로 다른 인덱스면 멀티-인덱스 OR(WHERE_MULTI_OR) 경로가 후보로",
    "IN(...)도 같은 Term 체계로 흡수 — 어휘가 달라질 뿐 구조는 같다"
  ], M, 4.35, 12.1, 1.7, { fs: 14, gap: 9 });
})();

(function () { // 36. 자동 인덱스
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 자동 인덱스: 플래너가 인덱스를 \"만들어\" 쓴다", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.6, h: 2.3, title: "실측 — 조인에 인덱스가 없을 때", fs: 12, lines: [
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT * FROM t JOIN u ON t.b = u.ref;", 0],
    ["|--SCAN t", 1],
    ["|--BLOOM FILTER ON u (ref=?)", 1],
    ["`--SEARCH u USING AUTOMATIC COVERING INDEX (ref=?)", 1]
  ]});
  lib.codeCard(s, {
    x: 7.55, y: 1.8, w: 5.15, h: 2.3, fs: 12, file: "src/where.c : 자동 인덱스 비용", lines: [
      ["/* TUNING: one-time cost ... X*N*log2(N) */", 0],
      ["pNew->rSetup = rLogSize + rSize;", 1],
      ["pNew->rSetup += 28;   /* X=7 (LogEst=28) */", 0],
      ["/* TUNING: Each index lookup yields 20 rows */", 0],
      ["pNew->nOut = 43;   /* 43==sqlite3LogEst(20) */", 1]
    ], caption: "1회 만드는 비용(rSetup) vs 매번 찾는 비용(rRun) — 회수되면 승."
  });
  lib.noteChip(s, M, 4.5, 11.5, "AUTOMATIC ... INDEX를 EQP에서 보면 플래너가 그 자리에서 인덱스를 만들었다는 뜻 — 39장에서 이 기능을 꺼 본다.");
})();

(function () { // 37. CROSS JOIN으로 순서 고정
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — CROSS JOIN은 \"내 순서를 지켜달라\"는 힌트", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.6, h: 2.75, title: "실측 — 같은 조인, 두 표기", fs: 12.5, lines: [
    ["-- 일반 JOIN: 플래너가 순서 선택", 2],
    ["|--SCAN t      `--SEARCH u USING AUTOMATIC ...", 1],
    ["", 1],
    ["-- CROSS JOIN: 순서 고정(u 먼저)", 2],
    ["|--SCAN u", 1],
    ["`--SCAN t", 1]
  ]});
  lib.codeCard(s, {
    x: 7.55, y: 1.8, w: 5.15, h: 2.75, fs: 12, file: "src/where.c : whereLoopAddAll()", lines: [
      ["/* Add prerequisites to prevent reordering", 0],
      ["** of FROM clause terms across CROSS joins", 0],
      ["** and outer joins. */", 0],
      ["if( pItem->fg.jointype &", 0],
      ["        (JT_OUTER|JT_CROSS|JT_LTORJ) ){", 1],
      ["  ...  /* 재배치 금지 비트마스크 설정 */", 2],
      ["}", 0]
    ], caption: "LEFT JOIN도 같은 규칙 — 순서를 바꾸면 결과가 틀어지기 때문."
  });
  lib.noteChip(s, M, 4.9, 11.5, "힌트 문법이 없는 SQLite에서 CROSS JOIN이 사실상의 조인 순서 힌트다 — 공식 문서(optoverview.html) 권장 기법.");
})();

(function () { // 38. BLOOM FILTER
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — BLOOM FILTER: 조인 안쪽의 문지기", type: "T2 개념" });
  s.addText("36장 실측의 두 번째 줄 — 조인 키가 있을 만한지만 아주 싸게 묻는다", { x: M, y: 1.7, w: 12.1, h: 0.4, fontSize: 16.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const steps = [["바깥 루프 행", "t.b 값 확보"], ["블룸 필터 조회", "비트 배열 검사 — 확실히 없으면 스킵"], ["있을 때만", "u의 인덱스/테이블 탐색"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15;
    card2(s, x, 2.4, 3.95, 1.9, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.28, y: 2.68, w: 3.4, h: 0.42, fontSize: 15.5, bold: true, fontFace: KR, color: i === 1 ? "9A5B08" : C.txt, margin: 0 });
    s.addText(st[1], { x: x + 0.28, y: 3.18, w: 3.4, h: 0.85, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
    if (i < 2) lib.arrowR(s, x + 3.97, 3.35, 0.16);
  });
  lib.bullets(s, [
    "거짓 양성은 있어도 거짓 음성은 없다 — \"없다\"고 하면 진짜 없다",
    "코드와 EQP 문자열은 wherecode.c — sqlite3WhereExplainBloomFilter() (3.54.1, :280)",
    "비용이 아니라 실제 루프에서 걸러내는 장치 — 플래너와 실행기의 협업"
  ], M, 4.7, 12.1, 1.7, { fs: 14, gap: 9 });
})();

(function () { // 39. automatic_index 끄기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — PRAGMA automatic_index=OFF 실측", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.9, h: 2.3, title: "실측 — 자동 인덱스 비활성화", fs: 12.5, lines: [
    ["sqlite> PRAGMA automatic_index=OFF;", 0],
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT * FROM t JOIN u ON t.b=u.ref;", 0],
    ["|--SCAN u", 1],
    ["`--SCAN t", 1]
  ]});
  lib.bullets(s, [
    "AUTOMATIC COVERING INDEX가 사라지고 이중 스캔 — 10만×10만의 재앙",
    "PRAGMA 한 줄로 플래너 행동을 통제할 수 있다",
    "SQ_ 계열 최적화 스위치: .testctrl opt로 더 많은 것을 끌 수 있다(57장)"
  ], 7.85, 1.95, 4.85, 2.4, { fs: 13.5, gap: 9 });
  lib.noteChip(s, M, 4.5, 11.5, "\"인덱스가 없어도 조인은 된다(정확성) — 느릴 뿐(성능)\"을 스위치 하나로 증명하는 실험.");
})();

(function () { // 40. QUERY_PLANNER_LIMIT 심화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 후보 폭주를 막는 iPlanLimit의 구조", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.75, w: 6.9, h: 3.15, fs: 12, file: "src/where.c : 상한 소진 지점", lines: [
      ["/* whereLoopAddAll — 테이블마다 상한 증가 */", 2],
      ["pBuilder->iPlanLimit += ", 0],
      ["    SQLITE_QUERY_PLANNER_LIMIT_INCR;   /* +1000 */", 1],
      ["", 0],
      ["/* 후보 생성 루프 안 */", 2],
      ["if( pBuilder->iPlanLimit-- < 0 ){", 0],
      ["  WHERETRACE(0xffffffff,", 0],
      ["    (\"=== query planner search limit reached ===\"));", 1],
      ["  break;   /* 더 이상 후보를 만들지 않는다 */", 0],
      ["}", 0]
    ], caption: "기본 20000에서 테이블마다 +1000 — 모든 테이블이 최소한의 후보는 내밀 수 있게."
  });
  lib.bullets(s, [
    "병리적 질의(수십 테이블 × 인덱스 다수)의 prepare 폭주 방지",
    "상한에 닿으면 WHERETRACE로 기록 — 41장의 디버그 빌드에서 보인다",
    "빌드 시간 상수: -DSQLITE_QUERY_PLANNER_LIMIT=... 로 바꿀 수 있다"
  ], 7.85, 1.95, 4.85, 2.6, { fs: 13.5, gap: 9 });
})();

(function () { // 41. WHERETRACE
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — WHERETRACE: 디버그 빌드의 플래너 X-레이", type: "T2 개념" });
  lib.codeCard(s, {
    x: M, y: 1.8, w: 6.9, h: 2.5, fs: 12.5, file: "src/where.c : 추적 매크로 사용례", lines: [
      ["WHERETRACE(0x002, (\"---- begin solver.", 0],
      ["   (nRowEst=%d, nQueryLoop=%d)\\n\",", 0],
      ["   nRowEst, pParse->nQueryLoop));", 0],
      ["", 0],
      ["/* 준비: SQLITE_DEBUG 빌드 + */", 2],
      ["/*   .testctrl wheretrace 0xff ... */", 2]
    ], caption: "수업 빌드(일반)에는 없는 경로 — 소스 읽기의 지도로만 활용."
  });
  lib.bullets(s, [
    "솔버 진입·후보 하나하나·경로 비교 전부 덤프 가능",
    "우리는 대신 .eqp full + sqlite_stat1 + EXPLAIN 3종으로 관찰한다",
    "14주 디버그 빌드 이야기와 다시 만난다"
  ], 7.85, 1.95, 4.85, 2.4, { fs: 13.5, gap: 9 });
})();

(function () { // 42. likelihood/likely
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — likely()/likelihood(): 사용자가 주는 사전 정보", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.8, w: 6.9, h: 2.5, fs: 12.5, file: "src/whereInt.h : struct WhereTerm", lines: [
      ["struct WhereTerm {", 0],
      ["  Expr *pExpr;       /* the subexpression */", 0],
      ["  LogEst truthProb;  /* Probability of truth */", 1],
      ["  ...", 2],
      ["};", 0],
      ["/* 예: WHERE b='x' AND likely(c='y') */", 2]
    ], caption: "truthProb — 통계가 말 못 하는 열의 선택도를 SQL 작성자가 알려주는 통로."
  });
  lib.bullets(s, [
    "likelihood(expr, 0.9) → nOut 조정에 반영 (where.c:3006 TUNING 블록)",
    "likely()/unlikely()는 0.9375 / 0.0625의 축약 표기",
    "플래너에 \"힌트\"를 주는 몇 안 되는 공식 수단 — CROSS JOIN과 함께"
  ], 7.85, 1.95, 4.85, 2.4, { fs: 13.5, gap: 9 });
})();

// ============================================================ 6. T6 시연 (43~50)
(function () { // 43. 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 목표 — 같은 쿼리의 3단계 변신", type: "T6 시연" });
  s.addText("SELECT a FROM t WHERE b='x50000';", { x: M, y: 1.75, w: 12.1, h: 0.5, fontSize: 20, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  const st = [
    ["단계 1", "인덱스 없음", "`--SCAN t", "10만 행 전부 훑는다"],
    ["단계 2", "CREATE INDEX i1", "`--SEARCH ... COVERING INDEX", "커서가 i1로 갈아탄다"],
    ["단계 3", "ANALYZE", "sqlite_stat1 = 100000 1", "추측이 실측이 된다"]
  ];
  st.forEach(function (t, i) {
    const y = 2.5 + i * 1.28;
    card2(s, M, y, 11.4, 1.08, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(t[0], { x: M + 0.3, y: y, w: 1.1, h: 1.08, fontSize: 15, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 1.5, y: y, w: 2.6, h: 1.08, fontSize: 14.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(t[2], { x: M + 4.2, y: y, w: 4.6, h: 1.08, fontSize: 12.5, fontFace: MONO, color: "9A5B08", valign: "middle", margin: 0 });
    s.addText(t[3], { x: M + 8.9, y: y, w: 2.4, h: 1.08, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.noteChip(s, M, 6.35, 11.4, "10만 행 INSERT는 미리 만들어 둔 /tmp/w9.db로 — 수업 중 생성 금지 (WITH RECURSIVE 생성은 쉘 히스토리 참조).");
  s.addNotes("큐시트: db는 사전 생성. 각 단계 사이에 30장 어휘 표로 되돌아와 어떤 어휘인지 확인.");
})();

(function () { // 44. 명령 1
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "명령 ① — 인덱스 없는 상태의 계획", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.3, h: 2.9, title: "실측 기대 출력 — 3.54.1", fs: 13.5, lines: [
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT a FROM t WHERE b='x50000';", 0],
    ["QUERY PLAN", 1],
    ["`--SCAN t", 1],
    ["", 1],
    ["-- 10만 행을 Rewind~Next로 전부 훑고(24장)", 2],
    ["-- Ne 필터로 99999행을 버린다", 2]
  ]});
  lib.bullets(s, [
    "SCAN = 후보가 풀스캔 하나뿐 (25장)",
    "정확하지만 느린 계획 — 플래너의 잘못이 아니다",
    "관찰 포인트: QUERY PLAN 들여쓰기(--)"
  ], 8.3, 2.0, 4.4, 2.5, { fs: 14, gap: 10 });
  s.addNotes("w9x.db(인덱스 없는 판) 또는 DROP INDEX 직후 상태로 재현. 출력은 슬라이드와 1:1 대조.");
})();

(function () { // 45. 명령 2
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "명령 ② — CREATE INDEX i1 ON t(b); 후 재실행", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.3, h: 2.9, title: "실측 기대 출력 — 3.54.1", fs: 13.5, lines: [
    ["sqlite> CREATE INDEX i1 ON t(b);", 0],
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT a FROM t WHERE b='x50000';", 0],
    ["QUERY PLAN", 1],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1],
    ["", 1],
    ["-- 커버링인 이유: a가 rowid라 i1에 이미 있다(33장)", 2]
  ]});
  lib.bullets(s, [
    "새 후보(i1 등호)가 풀스캔을 이겼다 — 순식간",
    "아직 통계는 없음: nOut은 기본 추정치(−33)",
    "OPEN하는 커서가 t에서 i1로 바뀐다"
  ], 8.3, 2.0, 4.4, 2.5, { fs: 14, gap: 10 });
  s.addNotes("예상과 달리 \"INDEX\"가 아니라 \"COVERING INDEX\"로 나오는 것이 오히려 교재 — 33장에서 미리 해부했다.");
})();

(function () { // 46. 명령 3
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "명령 ③ — ANALYZE: 통계를 끌어들인다", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.3, h: 3.1, title: "실측 기대 출력 — 3.54.1", fs: 13, lines: [
    ["sqlite> ANALYZE;", 0],
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT a FROM t WHERE b='x50000';", 0],
    ["QUERY PLAN", 1],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1],
    ["", 1],
    ["sqlite> SELECT * FROM sqlite_stat1;", 0],
    ["t|i1|100000 1", 1]
  ]});
  lib.bullets(s, [
    "계획 문장은 그대로 — 플래너 내부의 숫자가 바뀌었다",
    "nOut: 기본 −33(약 10행) → 실측 1행(LogEst 0)",
    "테이블 크기 166(10만)도 이제 플래너가 안다"
  ], 8.3, 2.0, 4.4, 2.6, { fs: 14, gap: 10 });
  s.addNotes("변화가 '눈에 안 보이는' 것이 포인트 — 내부 추정치의 변화를 sqlite_stat1 행으로 증명한다.");
})();

(function () { // 47. 기대 출력 종합
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "기대 출력 종합 — 3단계 변신 한눈에 (30장 표와 대조)", type: "T6 시연" });
  tbl(s, M, 1.9, 12.1, [1.7, 5.6, 4.8],
    ["단계", "EQP 출력 (실측)", "플래너 내부"],
    [["1 인덱스 無", "`--SCAN t", "후보 1개(가짜 IPK) rRun=182"],
     ["2 인덱스 有", "`--SEARCH t USING COVERING INDEX i1 (b=?)", "i1 등호 승리 · nOut=133(기본 −33)"],
     ["3 ANALYZE", "`--SEARCH t USING COVERING INDEX i1 (b=?)", "nOut=0 — stat1 \"100000 1\""]],
    { fs: 12, rh: 0.85, monoCols: [1], winRow: 2 });
  lib.noteChip(s, M, 5.35, 12.1, "추가 실측 — SELECT b FROM t WHERE a=2; → `--SEARCH t USING INTEGER PRIMARY KEY (rowid=?) — whereShortCut의 직행(23장)을 눈으로.");
  s.addNotes("마지막 줄이 6주 질문의 최종 답인 셈. 터미널에서 a=2 계획을 반드시 한 번 더 보여줄 것.");
})();

(function () { // 48. 관찰 .eqp full
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "관찰 — .eqp full: opcode 수까지 변한다 (24장 실사판)", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.6, h: 3.5, title: "실측 — .eqp full (인덱스 有)", fs: 12, lines: [
    ["sqlite> .eqp full", 0],
    ["sqlite> SELECT a FROM t WHERE b='x50000';", 0],
    ["QUERY PLAN", 1],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1],
    ["addr  opcode         p1    p2    p3    p4", 1],
    ["----  -------------  ----  ----  ----  -------", 1],
    ["0     Init           0     10    0", 1],
    ["1     OpenRead       1     364   0     k(2,,)", 1],
    ["2     Explain        2     0     42    SEARCH t USING ...", 2],
    ["...   SeekGE / IdxGT / IdxRowid ...", 2]
  ]});
  lib.bullets(s, [
    "OpenRead p2=364 — i1의 루트 페이지 번호(10주 예고)",
    "addr 2 OP_Explain의 p4 = EQP 문장 그 자체(31장)",
    "8장 좌/우 프로그램을 자리 바꿔 다시 대조"
  ], 8.6, 2.0, 4.15, 2.9, { fs: 13, gap: 10 });
  s.addNotes("루트 페이지 번호 364는 db마다 다를 수 있음 — '내 화면의 숫자와 슬라이드의 364가 같다'로 확인. 생성 순서에 따라 달라지는 값임을 알려준다.");
})();

(function () { // 49. 돌아와서 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 2가지", type: "T6 시연" });
  const qs = [
    ["Q1", "플래너는 누가 부르는가?", "select.c의 sqlite3Select → sqlite3WhereBegin (15장 스택)\n— prepare 시점, 실행 이전"],
    ["Q2", "비용(LogEst 33, 182)의 단위는?", "없다 — 상대 비교만을 위한 무차원 숫자 (7장)\n— 밀리초로 바꾸려면 실행해 봐야 한다"]
  ];
  qs.forEach(function (q, i) {
    const y = 2.0 + i * 1.95;
    card2(s, M, y, 11.4, 1.7, C.tint2, C.lineC);
    s.addText(q[0], { x: M + 0.35, y: y, w: 0.9, h: 1.7, fontSize: 30, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.45, y: y + 0.28, w: 9.6, h: 0.5, fontSize: 18, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.45, y: y + 0.85, w: 9.6, h: 0.7, fontSize: 13.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addNotes("정답은 회색으로 슬라이드에 포함 — 질문 먼저, 5초 후 공개하는 리듬.");
})();

(function () { // 50. 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 정리 — 같은 SQL, 다른 프로그램", type: "T6 시연" });
  s.addText("SQL은 그대로였다.\n바뀐 것은 스키마(인덱스·통계) — 그리고 opcode 배열.", { x: M, y: 1.9, w: 12.1, h: 1.35, fontSize: 24, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.2, margin: 0 });
  lib.bullets(s, [
    "인덱스 하나가 Rewind/Next 루프를 SeekGE로 바꿨다",
    "ANALYZE 한 줄이 플래너의 숫자를 추측에서 실측으로",
    "prepare 시점의 결정 — 같은 문장을 다시 prepare하면 다시 플래닝",
    "이것이 \"쿼리 플래너\"라는 계층이 존재하는 이유 전부다"
  ], M, 3.5, 12.1, 2.3, { fs: 15.5, gap: 11 });
})();

// ============================================================ 7. T7 정리 (51~54)
(function () { // 51. 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const ks = [
    ["1", "후보와 비용", "테이블마다 WhereLoop 후보를 만들고, LogEst 비용으로 경로(WherePath)를 고른다"],
    ["2", "LogEst", "모든 비용은 10·log₂ 정수 — 곱셈이 덧셈이 되고 오버플로가 사라진다"],
    ["3", "결정이 opcode 모양", "플래너의 선택이 SeekRowid/SeekGE/Rewind 갈래를 정한다 — 같은 SQL, 다른 프로그램"]
  ];
  ks.forEach(function (k, i) {
    const y = 1.95 + i * 1.5;
    card2(s, M, y, 12.1, 1.28, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(k[0], { x: M + 0.35, y: y, w: 0.85, h: 1.28, fontSize: 34, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(k[1], { x: M + 1.4, y: y, w: 2.6, h: 1.28, fontSize: 17, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(k[2], { x: M + 4.15, y: y, w: 7.7, h: 1.28, fontSize: 14.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
})();

(function () { // 52. 다음 주 예고
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — ⑥ B-Tree: 비용의 실체를 내려가 본다", type: "T7 정리" });
  s.addText("10주 — B-Tree와 파일 포맷", { x: M, y: 2.0, w: 12.1, h: 0.6, fontSize: 27, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "플래너가 세던 \"셀의 수\"의 실체 — 페이지와 셀 포맷",
    "OP_SeekRowid가 부른 sqlite3BtreeTableMoveto의 내부 (7주 회수)",
    "INTEGER PRIMARY KEY = rowid의 정체 — whereShortCut의 뿌리",
    "hexdump로 파일 바이트를 직접 짚어 본다"
  ], M, 2.85, 12.1, 2.4, { fs: 15.5, gap: 11 });
  lib.noteChip(s, M, 5.5, 12.1, "9주(\"얼마나 드는가\")와 10주(\"무엇으로 드는가\") — P3의 두 축이 맞붙는 지점.");
})();

(function () { // 53. 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것 — 플래너의 산문은 따로 있다", type: "T7 정리" });
  const items = [
    ["doc/optoverview.html", "쿼리 플래너 개관 — 이 주 전체의 산문 판. where.c보다 먼저", "권장 1순위"],
    ["src/whereInt.h", "구조체 주석이 곧 설계 문서 — WhereLoop/WherePath 주석 필독", "주말에 가능"],
    ["src/where.c", "7900줄. 머리 주석부터 — 함수 단위로 목차만 훑기 (54장 지도 이용)", "참조용"]
  ];
  items.forEach(function (t, i) {
    const y = 1.95 + i * 1.42;
    card2(s, M, y, 12.1, 1.2, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(t[0], { x: M + 0.35, y: y + 0.15, w: 4.3, h: 0.5, fontSize: 15, bold: true, fontFace: MONO, color: i === 0 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(t[2], { x: M + 0.35, y: y + 0.68, w: 4.3, h: 0.35, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(t[1], { x: M + 4.9, y: y, w: 6.9, h: 1.2, fontSize: 13.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
})();

(function () { // 54. 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — where.c 함수명 grep 확인 결과 (3.54.1)", type: "T7 정리" });
  tbl(s, M, 1.78, 12.1, [4.3, 4.4, 3.4],
    ["함수 (grep -n)", "3.54.1 위치", "비고"],
    [["sqlite3WhereBegin", "src/where.c:6838", "관문 — 예정대로"],
     ["sqlite3WhereSplit", "src/whereexpr.c:1635", "where.c 아님 — 분리됨"],
     ["whereLoopAddAll", "src/where.c:4941", "예정대로"],
     ["whereLoopAddBtree", "src/where.c:4007", "예정대로"],
     ["wherePathSolver", "src/where.c:5846", "예정대로"],
     ["whereShortCut", "src/where.c:6362", "예정대로"],
     ["sqlite3WhereExplainOneScan", "src/wherecode.c:245", "where.c 아님 — 분리됨"],
     ["sqlite3WhereCodeOneLoopStart", "src/wherecode.c:1523", "루프 코드 생성"]],
    { fs: 11.5, rh: 0.45, monoCols: [0, 1] });
  s.addText("where.c는 whereexpr.c(Term 처리)·wherecode.c(코드 생성)와 3파일로 분리 — 내부 리팩터링이 잦은 파일이므로 발췌 전 grep은 필수. 과거 버전의 \"500줄 머리 주석\" 설명은 이제 doc/optoverview.html이 담당한다.", { x: M, y: 6.42, w: 12.1, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("이 표 자체가 다음 학기 갱신 절차의 체크리스트 원본. 라인 번호는 grep 시점 기준이므로 고정하지 않는다(함수명 기준 원칙).");
})();

// ============================================================ 8. 예비·심화 2 (55~70)
(function () { // 55. LogEst 연습
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — LogEst 손계산 연습 (시험 대비)", type: "T2 개념" });
  tbl(s, M, 1.9, 12.1, [6.2, 2.6, 3.3],
    ["문제", "정답", "근거"],
    [["100,000행의 LogEst?", "166", "10·log₂(10⁵) = 166"],
     ["등식 1개 감축량 (통계 없음)?", "−33 (10행)", "build.c aVal[0]=33"],
     ["stat1 \"100000 50000\"의 50000?", "156", "10·log₂(5×10⁴)"]],
    { fs: 13, rh: 0.8, monoCols: [1] });
  lib.noteChip(s, M, 5.0, 12.1, "계산기 없이 하는 법: 2^10≈10^3 → 10배 = 약 +33, 2배 = +10. 10만 = 1000×100 → 99+66... 정확히는 166.");
  s.addNotes("두 번째 문제의 −33이 19장 후보 표에 그대로 쓰였음을 회수.");
})();

(function () { // 56. skip-scan
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — skip-scan: 선행 열 없이 뒷 열로 검색", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.8, w: 6.9, h: 2.8, fs: 12, file: "src/where.c : skip-scan 조건", lines: [
      ["assert( 42==sqlite3LogEst(18) );", 0],
      ["if( saved_nEq==saved_nSkip", 0],
      [" && pProbe->hasStat1!=0", 0],
      [" && pProbe->aiRowLogEst[saved_nEq+1]", 0],
      ["      >= 42  /* TUNING: Minimum for skip-scan */", 1],
      ["){", 0],
      ["  pNew->u.btree.nSkip++;   /* 건너뛸 열 표시 */", 0],
      ["  ...", 2],
      ["}", 0]
    ], caption: "선행 열 값이 18종류 이하(42)일 때만 — 값 종류가 적으면 통째로 훑는 게 이득."
  });
  lib.bullets(s, [
    "인덱스 (a,b)에서 WHERE b=? — a의 값 개수를 곱해 탐색",
    "조건: stat1/stat4 필요 + 선행 열 선택도 낮음",
    "1.375배의 보수적 벌점(+5)이 붙는다 — 채택이 신중하다"
  ], 7.85, 1.95, 4.85, 2.5, { fs: 13.5, gap: 9 });
})();

(function () { // 57. star-schema
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 별 스키마 휴리스틱 (2024년 신규)", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.8, w: 6.9, h: 3.0, fs: 12, file: "src/where.c : 5634 주석", lines: [
      ["/* If pWInfo describes a star-query, then the cost", 0],
      ["** for SCANs of dimension WhereLoops is increased", 0],
      ["** to be slightly larger than the cost of a SCAN in", 0],
      ["** the fact table. ... This heuristic helps keep", 0],
      ["** fact tables in outer loops. */", 1],
      ["", 0],
      ["/* HISTORICAL NOTES: first added 2024-05-09 ...", 2],
      ["** regression reports (2024-12 ~ 2025-01) ... */", 2]
    ], caption: "성능 회귀 보고 후 2025년에 다듬어진 — 코드에 남은 최신 역사."
  });
  lib.bullets(s, [
    "star 스키마: 팩트(대량) + 디멘전(소량) 조인",
    "팩트를 바깥 루프에 두면 전체가 싸진다는 경험칙",
    "코드의 HISTORICAL NOTES가 14주 \"커밋 읽기\"의 예습"
  ], 7.85, 1.95, 4.85, 2.6, { fs: 13.5, gap: 9 });
})();

(function () { // 58. INDEXED BY 실측
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — INDEXED BY / NOT INDEXED: 강제와 금지", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.9, h: 2.4, title: "실측", fs: 12.5, lines: [
    ["-- 특정 인덱스 강제", 2],
    ["sqlite> ... FROM t INDEXED BY i1 WHERE b='x';", 0],
    ["`--SEARCH t USING COVERING INDEX i1 (b=?)", 1],
    ["-- 인덱스 전면 금지", 2],
    ["sqlite> ... FROM t NOT INDEXED WHERE b='x';", 0],
    ["`--SCAN t", 1]
  ]});
  lib.bullets(s, [
    "whereShortCut·AddBtree 모두 isIndexedBy/notIndexed를 먼저 검사(18장)",
    "강제한 인덱스로는 계획을 못 만들면 에러 — 안전장치",
    "PRAGMA automatic_index(39장)와 함께 플래너 통제 3형제"
  ], 7.85, 1.95, 4.85, 2.5, { fs: 13.5, gap: 9 });
})();

(function () { // 59. WITHOUT ROWID
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — WITHOUT ROWID 테이블의 플래너", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.9, h: 2.2, title: "실측", fs: 12.5, lines: [
    ["sqlite> CREATE TABLE w(k TEXT PRIMARY KEY, v INT)", 0],
    ["   ...> WITHOUT ROWID;", 0],
    ["sqlite> EXPLAIN QUERY PLAN", 0],
    ["   ...> SELECT v FROM w WHERE k='abc';", 0],
    ["`--SEARCH w USING PRIMARY KEY (k=?)", 1]
  ]});
  lib.bullets(s, [
    "rowid가 없는 테이블 — 테이블 자체가 인덱스 B-Tree(10주)",
    "AddBtree에서 pProbe = pTab->pIndex로 곧장 (18장 분기)",
    "\"USING PRIMARY KEY\"는 이 테이블형의 전용 어휘"
  ], 7.85, 1.95, 4.85, 2.5, { fs: 13.5, gap: 9 });
})();

(function () { // 60. scanstatus
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — sqlite3_stmt_scanstatus: 실행 후 실측 통계", type: "T2 개념" });
  lib.bullets(s, [
    "EQP는 \"계획\" — 실행 뒤 \"실제로 몇 행을 지났나\"는 별도 API",
    "SQLITE_ENABLE_STMT_SCANSTATUS 빌드에서 루프별 카운트 노출",
    "whereInt.h의 addrVisit 필드가 이 빌드에서만 존재(#ifdef) — 9장 발췌에 없던 이유",
    "계획(추정)과 실행(실측)을 나란히 놓고 플래너를 \"채점\"하는 도구"
  ], M, 2.0, 12.1, 2.6, { fs: 15, gap: 12 });
  lib.noteChip(s, M, 4.9, 12.1, "14주 디버그/계측 빌드에서 다시 — 오늘은 \"이런 관찰 도구가 있다\"는 지도만.");
})();

(function () { // 61. NGE 역사
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 플래너의 세대사: NGE(2013~14)가 남긴 것", type: "T2 개념" });
  const gens = [
    ["1세대 (~2013)", "간단한 휴리스틱 — 깊이 우선, 조인 순서 제한", "테이블 수가 늘면 계획 품질 급락"],
    ["NGE (3.8.x)", "Next-Generation: 후보/경로 분리 + 동적 계획법", "지금의 WhereLoop/WherePath/mxChoice"],
    ["현재 (3.5x)", "별 스키마·블룸·자동 인덱스 정밀화", "57장 HISTORICAL NOTES가 그 흔적"]
  ];
  gens.forEach(function (g, i) {
    const y = 1.9 + i * 1.35;
    card2(s, M, y, 11.4, 1.15, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(g[0], { x: M + 0.3, y: y, w: 2.5, h: 1.15, fontSize: 14.5, bold: true, fontFace: KR, color: i === 1 ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(g[1], { x: M + 3.0, y: y, w: 4.7, h: 1.15, fontSize: 13.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(g[2], { x: M + 7.85, y: y, w: 3.3, h: 1.15, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("우리가 읽은 wherePathSolver의 \"N-최적 경로 유지\"가 바로 NGE의 핵심 아이디어.", { x: M, y: 6.05, w: 11.4, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
})();

(function () { // 62. 다른 DB 플래너 비교
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 다른 DB의 플래너와 견주면", type: "T2 개념" });
  tbl(s, M, 1.9, 12.1, [2.2, 3.4, 3.3, 3.2],
    ["엔진", "방식", "통계", "특징"],
    [["SQLite", "비용 기반(후보/경로)", "sqlite_stat1/4 — 파일 안 표", "임베디드 규모, 20000 상한"],
     ["PostgreSQL", "비용 기반", "pg_statistic — 시스템 카탈로그", "계획 캐시·hint 없음이 전통"],
     ["MySQL (8.x)", "비용 기반(구버전 규칙형)", "information_schema", "hint 문법 풍부(STRAIGHT_JOIN...)"]],
    { fs: 12, rh: 0.95, boldCol0: true });
  lib.noteChip(s, M, 5.5, 12.1, "공통 결론 — \"어떤 인덱스로 어떤 순서로\"를 정하는 계층은 모든 SQL 엔진에 있다. 우리는 그 가장 작은 완전체를 읽었다.");
})();

(function () { // 63. 느린 쿼리 처방 순서
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 느린 쿼리 처방 순서: 항상 EQP부터", type: "T2 개념" });
  const flow = [
    ["1", "EXPLAIN QUERY PLAN", "SCAN이면 인덱스 후보를 의심"],
    ["2", ".eqp full / EXPLAIN", "opcode에서 루프와 커서 확인"],
    ["3", "sqlite_stat1 점검", "낡았으면 ANALYZE 재실행"],
    ["4", "스키마/힌트 조정", "인덱스 추가 · CROSS JOIN · likely()"]
  ];
  flow.forEach(function (f, i) {
    const x = M + i * 3.02;
    card2(s, x, 2.3, 2.85, 2.5, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(f[0], { x: x + 0.25, y: 2.55, w: 1, h: 0.6, fontSize: 26, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(f[1], { x: x + 0.25, y: 3.2, w: 2.35, h: 0.65, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(f[2], { x: x + 0.25, y: 3.9, w: 2.35, h: 0.75, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) lib.arrowR(s, x + 2.87, 3.55, 0.13);
  });
  lib.noteChip(s, M, 5.3, 12.1, "오늘 배운 4어휘(30장)를 처방에 그대로 쓴다 — 이것이 EQP를 먼저 배우는 이유.");
})();

(function () { // 64. 용어 사전
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 이 주의 용어 사전", type: "T2 개념" });
  tbl(s, M, 1.9, 12.1, [2.6, 4.4, 5.1],
    ["용어", "대응 구조/값", "한 줄 정의"],
    [["후보 (loop)", "WhereLoop", "한 테이블을 읽는 한 가지 방법 + 비용"],
     ["경로 (path)", "WherePath", "후보들을 조인 순서로 잇는 완성 계획"],
     ["비용", "rSetup / rRun (LogEst)", "준비 1회 비용 / 반복 1회 비용"],
     ["출력 행 수", "nOut (LogEst)", "이 루프가 뱉을 것으로 예상되는 행"],
     ["선택도", "stat1 \"100000 1\"의 1", "키 값 하나에 몇 행이 붙는가"]],
    { fs: 12.5, rh: 0.72, boldCol0: true, monoCols: [1] });
})();

(function () { // 65. 시험 예상 문제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 시험 대비 예상 문제 (9주 범위)", type: "T2 개념" });
  const qs = [
    ["Q1", "SCAN과 SEARCH를 가르는 코드는?", "wherecode.c의 isSearch 3조건 — nEq>0이면 SEARCH (31장)"],
    ["Q2", "LogEst 166은 몇 행인가?", "약 100,000행 — 10·log₂ 기준 (13장 환산표)"],
    ["Q3", "whereShortCut이 개입하는 조건 2가지?", "FROM 테이블 1개 + rowid(또는 UNIQUE 전체) 등식 (23장)"]
  ];
  qs.forEach(function (q, i) {
    const y = 2.0 + i * 1.5;
    card2(s, M, y, 12.1, 1.3, C.tint2, C.lineC);
    s.addText(q[0], { x: M + 0.32, y: y, w: 0.8, h: 1.3, fontSize: 22, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.3, y: y + 0.16, w: 10.5, h: 0.5, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.3, y: y + 0.7, w: 10.5, h: 0.45, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

(function () { // 66. 과제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "과제 — 내 쿼리의 EQP 3종 변신 인증", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.85, w: 7.0, h: 2.9, title: "절차 (w9.db를 써도 좋고 자유 주제도 좋다)", fs: 12.5, lines: [
    ["1) 내 쿼리의 EQP 캡처 (인덱스 전)", 0],
    ["2) 인덱스 1개 추가 → EQP 재캡처", 0],
    ["3) ANALYZE → sqlite_stat1 + EQP 캡처", 0],
    ["4) 세 장을 나란히 붙이고 30장 어휘로 설명", 0],
    ["", 1],
    ["제출: 스크린샷 + 설명 5줄 (10주 1주차 초)", 2]
  ]});
  lib.bullets(s, [
    "채점 포인트: 어휘의 정확성(SCAN/SEARCH/COVERING)",
    "커버링 여부가 바뀌는 케이스는 가점",
    "계획이 바뀌지 않으면 그 \"이유\"를 쓰는 것도 정답"
  ], 7.95, 2.0, 4.75, 2.6, { fs: 13.5, gap: 9 });
})();

(function () { // 67. 10주 미리보기 확장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 10주와 만나는 지점 미리보기", type: "T2 개념" });
  const pts = [
    ["OpenRead p2=364", "커서가 여는 \"루트 페이지\"의 정체 — 페이지 단면도"],
    ["인덱스 리프의 rowid", "COVERING INDEX가 되는 물리적 이유 — 셀 포맷"],
    ["IPK = rowid", "whereShortCut 직행의 뿌리 — 테이블 리프 셀엔 키가 없다"],
    ["szIdxRow=3", "18장 sPk의 \"interior rows are very small\"의 의미"]
  ];
  pts.forEach(function (t, i) {
    const y = 1.9 + i * 1.12;
    card2(s, M, y, 11.4, 0.95, i % 2 ? C.tint2 : C.tint, C.lineC);
    s.addText(t[0], { x: M + 0.3, y: y, w: 3.3, h: 0.95, fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 3.8, y: y, w: 7.3, h: 0.95, fontSize: 13.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addNotes("9주에서 던진 숫자들이 10주 파일 포맷에서 하나씩 회수된다는 예고편.");
})();

(function () { // 68. sqlite3LogEst 구현
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — sqlite3LogEst(): 로그를 계산하지 않는 로그 함수", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.8, w: 6.9, h: 3.85, fs: 12, file: "src/util.c : sqlite3LogEst()", lines: [
      ["LogEst sqlite3LogEst(u64 x){", 0],
      ["  static LogEst a[] = { 0, 2, 3, 5, 6, 7, 8, 9 };", 1],
      ["  LogEst y = 40;", 0],
      ["  if( x<8 ){", 0],
      ["    if( x<2 ) return 0;", 0],
      ["    while( x<8 ){ y -= 10; x <<= 1; }", 0],
      ["  }else{", 0],
      ["    while( x>255 ){ y += 40; x >>= 4; }", 1],
      ["    while( x>15 ){  y += 10; x >>= 1; }", 1],
      ["  }", 0],
      ["  return a[x&7] + y - 10;", 0],
      ["}", 0]
    ], caption: "log2를 시프트와 8항 조회표로 — 부동소수점 없이, 어디서든 돌아가는 C."
  });
  lib.bullets(s, [
    "GCC 5.4+면 __builtin_clzll 한 방 (같은 함수 안 #if)",
    "SQLite의 미학: 이식성 우선, 의존성 0",
    "역방향 sqlite3LogEstToInt()도 같은 파일에"
  ], 7.85, 2.0, 4.85, 2.4, { fs: 13.5, gap: 10 });
})();

(function () { // 69. 이 주의 숫자들
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 이 주의 숫자들 (한 장 요약 카드)", type: "T7 정리" });
  tbl(s, M, 1.9, 12.1, [2.9, 2.2, 7.0],
    ["숫자", "의미", "출처"],
    [["166", "10만 행의 LogEst", "실측 sqlite_stat1 + 10·log₂ 규칙"],
     ["−33", "등식 1개 기본 감축(10행)", "build.c sqlite3DefaultRowEst aVal[0]"],
     ["+16", "풀스캔 벌점 ×3.0", "where.c \"Cost of full table scan is 3.0*N\""],
     ["33 / 39", "rowid / UNIQUE 등식 탐색 비용", "whereShortCut TUNING (10행 / 15행)"],
     ["43", "자동 인덱스 조회당 20행 가정", "whereLoopAddBtree TUNING"],
     ["20000", "후보 조합 상한", "SQLITE_QUERY_PLANNER_LIMIT (whereInt.h)"]],
    { fs: 12.5, rh: 0.68, monoCols: [0, 1] });
  s.addNotes("시험 직전 복습 카드. 모든 숫자는 이 덱의 발췌/실측에서 나왔다.");
})();

(function () { // 70. FAQ
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 자주 나오는 질문 (FAQ)", type: "T2 개념" });
  lib.bullets(s, [
    "\"플래너는 언제 도나?\" — prepare 때 1번. 같은 문장 재사용하면 그 계획을 다시 쓴다",
    "\"스키마가 바뀌면?\" — 재컴파일(3주 재시도 루프) → 재플래닝",
    "\"ANALYZE는 자동?\" — 아니다. 대량 적제 뒤엔 직접 실행해야 신선하다",
    "\"힌트를 주고 싶다\" — INDEXED BY / CROSS JOIN / likely() (37·42·58장)",
    "\"플래너를 껐다 켤 수 있나?\" — 부분적으로: PRAGMA automatic_index, .testctrl opt",
    "\"SQLite 계획 캐시?\" — 문장 캐시가 같은 SQL의 재플래닝을 건너뛴다"
  ], M, 1.95, 12.1, 4.3, { fs: 14.5, gap: 10 });
})();

(function () { // 71. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — 필요 시 삽입", type: "예비", dark: true });
  s.addText("이 장 이후는 예비 —\n시연 실패 시 43~48장 캡처로 대체한다", { x: M, y: 2.6, w: 10.5, h: 1.5, fontSize: 25, bold: true, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.15, margin: 0 });
})();

(function () { // 72. 예비 종료 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("9주 완료 — 다음 주 \"⑥ B-Tree — 비용의 실체\"", { x: M, y: 2.9, w: 11.5, h: 0.9, fontSize: 29, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.9, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week09.pptx" }).then(function () {
  console.log("written: decks/week09.pptx, slides =", lib.pageNo());
});
