// week09_sqlite_3.54.1.pptx — 9주: 쿼리 플래너와 비용 모델 (64장)
// 발죽·숫자는 전부 version-3.54.1 실측 (upstream/ 빌드 트리 + build/sqlite3 :memory: 측정)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "9주 — 쿼리 플래너와 비용 모델";
const T = 71, WK = "9주/15";

// 예시 쿼리 2종 (실측 공통 설정: t 10,000행, b는 'a'~'j' 각 1,000행)
// Q1: SELECT b FROM t WHERE a=2   → whereShortCut → SeekRowid (rRun=33)
// Q2: SELECT b FROM t WHERE b='x' → 후보 3종 → 커버링 인덱스 (rRun 56→115)

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("9주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("쿼리 플래너와\n비용 모델 — where.c", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("\"어떤 인덱스로, 어떤 순서로 훑을까\" — 비용 추정이 곧 명령어 배열의 모양을 정한다", { x: MAR, y: 4.45, w: 11.4, h: 0.45, fontFace: F, fontSize: 16, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 4~7주 통합 · 방향 전환의 동기 · 함수 확장", { x: MAR, y: 5.02, w: 9, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("9주 — 6주에서 건너뛴 sqlite3WhereBegin의 빈칸을 채우는 주. 예시 쿼리 ② b='x'로 인덱스 경로를 학습한다.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 플래너, 비용을 계산하다", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 9, {
    note: "Ⅲ 아래→위(1/4) · 6주에서 비워둔 sqlite3WhereBegin 호출 위치를 오늘 다시 연다 · 산출물: 후보 루프 표 + EQP 읽는 법",
    agenda: ["문제", "구조체", "LogEst", "추적", "코드·EQP", "시연", "정리"],
    inherit: "지난주가 넘긴 것: 4~7주 통합 그림·방향 전환 동기 · 이번 주가 넘길 것: OP_OpenRead / 인덱스 탐색 opcode의 '이유' (10주 B-Tree)",
  });
  s.addNotes("9주 칩 주황색. ④ CodeGen(where.c)이 이번 주 ●. 7주 EXPLAIN의 SeekGE가 오늘 왜 나오는지 설명된다.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "같은 쿼리, 다른 운명 — 명령어 배열의 모양을 결정하는 것은 비용 계산이다", beats: [["문제","순서·인덱스·제약 — 플래너의 3결정"],["LogEst","곱셈이 덧셈이 되는 16비트"],["두 갈래","whereShortCut과 일반 경로 탐색"],["통계","sqlite_stat1 — 플래너의 식량"],["다음 주","커서가 여닫는 것의 정체 — B-Tree"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 플래너가 푸는 문제 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: "플래너가 푸는 문제", bridge: "위 계층이 끝나고 방향을 돌았다", q: "같은 SQL이 왜 다른 속도를 내나?", n: 4, total: T, weekLabel: WK });
}

// ---------- S3 플래너가 푸는 문제
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "플래너가 푸는 문제 — 세 가지 결정", n: 5, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "결정 ① 테이블 순서", desc: "조인에서 어느 테이블을 바깥 루프에 놓을까 — N개면 순열만큼 경우의 수" },
    { lead: "결정 ② 인덱스 선택", desc: "각 테이블을 어떤 인덱스로 읽을까 — full scan vs index vs covering" },
    { lead: "결정 ③ 제약 활용", desc: "WHERE의 등식·범위 항을 인덱스 몇 칸에 얹을까 — 나머지는 필터로" },
  ], { rowH: 1.35 });
  band(p, s, "이 세 결정이 sqlite3WhereBegin 안에서 전부 이뤄진다 — 그리고 그 결과가 OP 배열이 된다");
  s.addNotes("3결정 프레임 — 뒤의 구조체·함수가 전부 이 세 결정에 대응.");
}

// ---------- S4 조인의 경우의 수
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "조인의 경우의 수 — 테이블 4개면 이미 24가지", n: 6, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["테이블 수", "순열 N!", "실감 나는 비유"],
    colW: [3.0, 3.33, 6.0],
    rows: [
      ["2", "2", "순서만 바꾼 두 쿼리"],
      ["3", "6", "아직 손으로 셈 가능"],
      ["4", "24", "조인 하나의 후보 수"],
      ["6", "720", "전수 조사 시작이 무리"],
      ["8", "40,320", "브루트 포시스 불가"],
      ["10", "3,628,800", "DBMS가 못 쓰는 이유"],
    ],
    rowH: 0.52, fs: 13,
    hlRow: 2,
  });
  s.addText("version-3.54.1 · Bitmask 64비트 제한: \"at most 64 tables in a join\" (where.c 6889행 실측)", { x: MAR, y: 6.15, w: 12.33, h: 0.3, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  band(p, s, "그래서 전수 조사가 아니라 '후보 만들고 비용으로 가리는' 구조 — 오늘의 주제", { y: 6.55 });
  s.addNotes("순열 표는 수학 상식, 64 테이블 제한은 where.c 실측 인용.");
}

// ---------- S5 조인 순서 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T4", title: "조인 순서 그림 — 바깥/안쪽을 바꾸면 비용이 달라진다", n: 7, total: T, weekLabel: WK });
  const lane = (x0, title, outer, inner, cost, good) => {
    s.addText(title, { x: x0, y: 1.62, w: 5.8, h: 0.32, align: "center", fontFace: F, fontSize: 13.5, bold: true, color: good ? C.accentText : C.muted, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 + 0.35, y: 2.05, w: 5.1, h: 0.8, rectRadius: 0.07, fill: { color: good ? C.prim : C.tint }, shadow: shadow() });
    s.addText(outer, { x: x0 + 0.35, y: 2.05, w: 5.1, h: 0.8, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: good ? C.white : C.primDeep, margin: 0 });
    arrow(p, s, x0 + 2.9, 2.9, x0 + 2.9, 3.3, { width: 2.5 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 + 0.35, y: 3.35, w: 5.1, h: 0.8, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(inner, { x: x0 + 0.35, y: 3.35, w: 5.1, h: 0.8, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
    s.addText(cost, { x: x0, y: 4.35, w: 5.8, h: 0.34, align: "center", fontFace: F, fontSize: 12.5, bold: true, color: good ? C.accentText : C.muted, margin: 0 });
  };
  lane(MAR, "계획 A — 작은 테이블이 바깥", "바깥: big (10,000행 전부 훑음)", "안쪽: small (rowid 조회 10,000회)", "바깥 비용 × 10,000회의 안쪽 조회", false);
  lane(7.0, "계획 B — 인덱스가 있는 쪽이 안쪽", "바깥: small (100행)", "안쪽: big 인덱스 조회 100회", "바깥 비용 × 100회의 안쪽 조회", true);
  band(p, s, "같은 SQL, 다른 중첩 루프 — 플래너는 이 둘을 WherePath 두 개로 만들어 비교한다", { y: 5.4 });
  s.addNotes("2테이블 예: 순서 2가지. 안쪽 루프 횟수 = 바깥 출력 행 수라는 직관이 핵심.");
}

// ---------- S6 등식·범위 제약
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "등식·범위 제약 — WHERE의 각 항이 인덱스의 재료", n: 8, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["WHERE 항의 종류", "예", "인덱스 활용", "WhereLoop 반영"],
    colW: [3.1, 3.6, 2.9, 2.73],
    rows: [
      ["등식 (equality)", "b = 'x'", "인덱스 첫 칸 정확히", "u.btree.nEq += 1"],
      ["범위 (range)", "a > 5 AND a < 9", "상한·하한 경계 탐색", "nTop / nBtm"],
      ["IN 목록", "b IN ('x','y')", "등식의 반복", "nInMul"],
      ["나머지", "b LIKE '%x%'", "인덱스 못 씀 → 행 필터", "nOut 감소 추정만"],
    ],
    rowH: 0.6, fs: 12.5,
    hlRow: 0,
  });
  band(p, s, "b='x' 하나로 오늘 내내 공부한다 — 등식 한 칸이 만드는 차이 (216 → 56)", { y: 5.6 });
  s.addNotes("필드 이름(nEq/nTop/nBtm)은 whereInt.h 실측. LIKE '%..%'은 인덱스 불가 — 규칙적 사실.");
}

// ---------- S7 비용 추정의 철학
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "비용 추정의 철학 — 정확할 필요가 없다", n: 9, total: T, weekLabel: WK });
  s.addText("순서만 맞으면 된다.", { x: MAR, y: 1.85, w: 9, h: 1.1, fontFace: F, fontSize: 40, bold: true, color: C.prim, margin: 0 });
  rows3(p, s, [
    { lead: "비용은 상대 비교", desc: "후보들끼리의 대소만 맞으면 절대값은 대강 — 그래서 16비트 로그(LogEst)로도 충분" },
    { lead: "\"grainy\"해도 괜찮다", desc: "\"16과 17은 둘 다 LogEst 40\" — 원문 주석의 문장 (sqliteInt.h 916행 실측)" },
    { lead: "틀리면 느릴 뿐", desc: "결과는 항상 같다 — 플래너의 잘못은 성능 문제지 정답 문제가 아니다" },
  ], { y: 3.35, rowH: 1.05 });
  band(p, s, "추정이 틀려도 답은 옳다 — 이 안전성이 '대충 계산'을 허용한다", { y: 6.55 });
  s.addNotes("철학 슬라이드 — LogEst 정밀도 낮음이 결함이 아닌 이유.");
}

// ---------- S8 나쁜 계획의 대가
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "나쁜 계획의 대가 — 인덱스 없으면 전체 스캔", n: 10, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.5, size: 12.5,
    header: "실측 · EXPLAIN SELECT b FROM t WHERE b='x' — 인덱스 없을 때 (v3.54.1)",
    lines: [
      "3   Rewind      0  10  0        첫 행으로",
      "4     Column    0   1  1        r[1] = b",
      "5     Ne        2   9  1        r[1] != 'x' 이면 건너뛰기",
      "7     Column    0   1  3",
      "8     ResultRow 2   1  0        출력",
      "9   Next        0   4  0        다음 행 (10,000행 전부)",
    ],
    hl: [0, 5],
    note: "7주 Next 루프의 실체 — 10,000행을 한 줄씩 다 꺼내서 확인한다 (실측 rRun=216)",
  });
  card(p, s, { x: MAR, y: 5.05, w: 6.0, h: 1.4, fill: C.tint2, title: "b에 인덱스가 있다면", body: "SeekGE 한 번에 'x' 구간 시작으로 점프 — 1,000행만 만진다", tY: 5.25, ts: 15 });
  card(p, s, { x: 6.8, y: 5.05, w: 6.03, h: 1.4, fill: C.tint2, title: "플래너의 존재 이유", body: "이 차이를 미리(실행 전에) 아는 것 — 코드 생성 시점의 결정", tY: 5.25, ts: 15 });
  s.addNotes("EXPLAIN 실측 발죽 (Rewind/Ne/Next). 7주 VDBE 루프 회상.");
}

// ---------- S9 좋은 계획 = 좋은 명령어
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "좋은 계획 = 좋은 명령어 — 결정이 OP 배열을 바꾼다", n: 11, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["같은 쿼리: SELECT b FROM t WHERE b='x'", "인덱스 없음 (실측)", "idx(b) 있음 (실측)"],
    colW: [5.13, 3.6, 3.6],
    rows: [
      ["EQP", "SCAN t", "SEARCH t USING COVERING INDEX idx (b=?)"],
      ["탐색 opcode", "Rewind → Ne → Next", "SeekGE → IdxGT → Next"],
      ["여는 커서", "t 1개 (root=2)", "idx 1개 (root=25) — 테이블은 안 엶"],
      ["추정 rRun (LogEst)", "216", "56"],
    ],
    rowH: 0.62, fs: 12,
    hlRow: 3,
  });
  band(p, s, "플래너의 선택이 곧 OP_OpenRead의 대상과 루프의 모양 — 7주 EXPLAIN 표의 '이유'가 여기 있다", { y: 5.55 });
  s.addNotes("전부 이번 실측. 계획이 달라지면 opcode 배열 자체가 달라짐 — 39장 그림으로 요약.");
}

// ---------- S10 예시 쿼리 2종
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너의 문제", type: "T2", title: "예시 쿼리 2종 — 이번 주의 주인공", n: 12, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.5, size: 13,
    lines: [
      "sqlite> CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);",
      "sqlite> INSERT ... 10,000행  -- b는 'a'~'j' 각 1,000행",
      "sqlite> CREATE INDEX idx ON t(b);",
    ],
  });
  card(p, s, { x: MAR, y: 3.5, w: 6.0, h: 1.75, fill: C.tint, title: "Q1 — SELECT b FROM t WHERE a=2", body: "rowid 등호 한 개\n→ whereShortCut 빠른 경로 (31장)\n→ OP_SeekRowid, rRun=33", tY: 3.72, ts: 15 });
  card(p, s, { x: 6.8, y: 3.5, w: 6.03, h: 1.75, fill: C.accentSoft, title: "Q2 — SELECT b FROM t WHERE b='x'", body: "일반 컬럼 등식\n→ 후보 3종 비교 (23~24장)\n→ OP_SeekGE/IdxGT, rRun 56→115", tY: 3.72, ts: 15 });
  band(p, s, "같은 테이블, 같은 WHERE 모양 — 등식이 걸린 컬럼이 rowid냐 아니냐가 갈린다", { y: 5.6 });
  s.addNotes("실측 데이터 구성 고지: b 값 10종 × 1,000행. Q2가 본류, Q1은 지름길 사례.");
}

// ---------- S11 이번 주 지도 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "이번 주 지도", type: "T4", title: "이번 주 지도 — WHERE에서 OP 배열까지 4단계", n: 13, total: T, weekLabel: WK });
  const st = [
    ["분해", "sqlite3WhereSplit", "WHERE → WhereTerm", C.tint],
    ["후보", "whereLoopAddBtree", "테이블×인덱스 → WhereLoop + 비용", C.tint],
    ["선정", "wherePathSolver", "WhereLoop 조합 → WherePath (최소 비용)", C.accentSoft],
    ["생성", "wherecode.c", "WherePath → OP 배열 (SeekGE/SeekRowid…)", C.tint],
  ];
  const bw = 2.78, y0 = 2.15, bh = 2.3;
  st.forEach((t, i) => {
    const x = MAR + i * (bw + 0.44);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: t[3] }, shadow: shadow() });
    s.addText(`${i + 1} ${t[0]}`, { x: x + 0.2, y: y0 + 0.2, w: bw - 0.4, h: 0.45, fontFace: F, fontSize: 18, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.2, y: y0 + 0.75, w: bw - 0.4, h: 0.4, fontFace: MONO, fontSize: 12.5, bold: true, color: C.text, margin: 0 });
    s.addText(t[2], { x: x + 0.2, y: y0 + 1.2, w: bw - 0.4, h: 0.95, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 3) arrow(p, s, x + bw + 0.05, y0 + bh / 2, x + bw + 0.39, y0 + bh / 2, { width: 3 });
  });
  band(p, s, "기준 그림 — 25~40장의 추적이 이 네 칸을 순서대로 밟는다", { y: 5.15 });
  s.addNotes("기준 그림 1호. 구조체(WhereTerm/WhereLoop/WherePath)는 각 칸의 산출물.");
}

// ---------- D2 섹션: 자료구조 — Loop·Path·Term (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "자료구조 — Loop·Path·Term", bridge: "문제의 정의를 봤다", q: "후보와 비용은 무엇에 담기나?", n: 14, total: T, weekLabel: WK });
}

// ---------- S12 WhereInfo
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · whereInt.h", type: "T3", title: "WhereInfo — 플래너의 결과 컨테이너", n: 15, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.0, size: 12.5,
    header: "src/whereInt.h : struct WhereInfo · v3.54.1 (앞부분)",
    lines: [
      "struct WhereInfo {",
      "  Parse *pParse;      /* Parsing and code gen context */",
      "  SrcList *pTabList;  /* List of tables in the join */",
      "  int iContinue;      /* Jump here to continue */",
      "  int iBreak;         /* Jump here to break out */",
      "  u8 nLevel;          /* Number of nested loop */",
      "  WhereLoop *pLoops;  /* List of all WhereLoop objects */",
      "  WhereClause sWC;    /* Decomposition of the WHERE */",
      "  WhereLevel a[FLEXARRAY]; /* each nest loop */",
      "};",
    ],
    hl: [1, 5, 8],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: C.tint, title: "오늘 볼 필드 5개", body: "pTabList · iContinue/iBreak\nnLevel · pLoops · a[]", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.55, w: 4.38, h: 1.5, fill: C.tint2, title: "반환값의 정체", body: "sqlite3WhereBegin이 돌려주는 객체", tY: 3.73, ts: 14.5 });
  band(p, s, "a[]는 중첩 루프의 층(level) 하나하나 — 결정된 계획이 여기 담겨 wherecode.c로 간다", { y: 5.3 });
  s.addNotes("필드 5개 규칙. iContinue/iBreak는 7주 루프 점프 주소의 원천.");
}

// ---------- S13 WhereClause / WhereTerm
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · whereInt.h", type: "T3", title: "WhereClause / WhereTerm — WHERE를 AND 단위로 쪼갠 것", n: 16, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 2.9, size: 12.5,
    header: "src/whereInt.h : 두 구조체 · v3.54.1",
    lines: [
      "struct WhereClause {",
      "  u8 op;          /* Split operator: TK_AND or TK_OR */",
      "  int nTerm;      /* Number of terms */",
      "  WhereClause *pOuter;  /* Outer conjunction */",
      "  WhereTerm *a;   /* Each a[] is one term */",
      "};",
      "",
      "struct WhereTerm {  /* 다음 장 */ };",
    ],
    hl: [1, 2, 4],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: C.tint, title: "b='x'라면", body: "WHERE 항 1개 →\nnTerm=1, a[0]가 b='x' 항", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.55, w: 4.38, h: 1.5, fill: C.tint2, title: "pOuter의 용도", body: "OR 하위 절이 상위 절을 가리킴", tY: 3.73, ts: 14.5 });
  band(p, s, "a AND (b OR c) AND d → 분해는 sqlite3WhereSplit이 재귀로 (26장)", { y: 5.2 });
  s.addNotes("WhereClause는 컨테이너, WhereTerm이 항 하나. OR은 별도 WhereClause.");
}

// ---------- S14 WhereTerm 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · whereInt.h", type: "T3", title: "WhereTerm 발죽 — WHERE 항 하나의 명세서", n: 17, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.75, size: 12.5,
    header: "src/whereInt.h : struct WhereTerm · v3.54.1 (앞부분)",
    lines: [
      "struct WhereTerm {",
      "  Expr *pExpr;      /* The subexpression of this term */",
      "  u16 wtFlags;      /* TERM_xxx bit flags */",
      "  u16 eOperator;    /* A WO_xx value describing <op> */",
      "  u8 nChild;        /* Number of children ... */",
      "  int leftCursor;   /* Cursor of X in \"X <op> <expr>\" */",
      "  ...",
      "};",
    ],
    hl: [1, 3, 5],
    note: "b='x' 하나가 이 구조체 하나로 — 커서 번호와 연산자(WO_EQ)까지 달려 나온다",
  });
  card(p, s, { x: MAR, y: 5.0, w: 6.0, h: 1.4, fill: C.tint, title: "eOperator = WO_EQ", body: "등식 비트마스크 — 인덱스 칸과 매칭되는지 빠르게 검사", tY: 5.2, ts: 15 });
  card(p, s, { x: 6.8, y: 5.0, w: 6.03, h: 1.4, fill: C.tint2, title: "leftCursor / leftColumn", body: "\"X <op> <expr>\"의 X가 어느 커서의 몇 번 컬럼인지", tY: 5.2, ts: 15 });
  s.addNotes("필드 5개: pExpr, wtFlags, eOperator, nChild, leftCursor. u 공용체에 leftColumn.");
}

// ---------- S15 WhereLoop
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · whereInt.h", type: "T3", title: "WhereLoop — 한 테이블을 읽는 한 가지 방법", n: 18, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 2.9, size: 12.5,
    header: "src/whereInt.h : struct WhereLoop · v3.54.1 (앞부분)",
    lines: [
      "struct WhereLoop {",
      "  Bitmask prereq;   /* Other loops that must run first */",
      "  LogEst rSetup;    /* One-time setup cost */",
      "  LogEst rRun;      /* Cost of running each loop */",
      "  LogEst nOut;      /* Estimated number of output rows */",
      "  struct {",
      "    u16 nEq;        /* Number of equality constraints */",
      "    Index *pIndex;  /* Index used, or NULL */",
      "  } u;              /* ... btree branch */",
      "};",
    ],
    hl: [2, 3, 6],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: C.tint, title: "원문의 정의", body: "\"an algorithm for evaluating\none term of a join\" (115행)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.55, w: 4.38, h: 1.5, fill: C.tint2, title: "테이블당 여러 개", body: "스캔용·인덱스별로 각각 생성", tY: 3.73, ts: 14.5 });
  band(p, s, "\"한 테이블을 이렇게 읽으면 비용이 이만큼\" — 후보 하나하나가 WhereLoop 하나", { y: 5.2 });
  s.addNotes("u 공용체는 btree/vtab 두 갈래 — 오늘은 btree만. rSetup은 자동 인덱스 등에 사용.");
}

// ---------- S16 rRun · nOut
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · whereInt.h", type: "T3", title: "rRun · nOut — 비용 두 필드가 전부다", n: 19, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["필드", "뜻", "이번 주 실측 값 (LogEst)"],
    colW: [2.6, 4.9, 4.83],
    rows: [
      ["rRun", "그 루프를 돌리는 실행 비용", "스캔 216 / 커버링 56 / rowid 33"],
      ["nOut", "그 루프가 뱉는 출력 행 추정", "b='x': 99 (1,000행) / a=2: 0 (1행)"],
      ["rSetup", "일회형 준비 비용", "자동 인덱스 등 특수 경우만 0보다 큼"],
    ],
    rowH: 0.62, fs: 13,
  });
  band(p, s, "전부 LogEst — 18장에서 이 숫자들의 문법을 배운다", { y: 4.55 });
  card(p, s, { x: MAR, y: 5.15, w: 12.33, h: 1.0, fill: C.accentSoft, title: "실측 출처: EXPLAIN의 Explain opcode p3 = rRun (wherecode.c 262행) — 플래너가 정한 비용이 그대로 새겨진다", tY: 5.4, ts: 14 });
  s.addNotes("핵심 발견: OP_Explain p3가 rRun. 41장에서 손계산으로 일치시킨다.");
}

// ---------- S17 WherePath
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · whereInt.h", type: "T3", title: "WherePath — 루프의 배열, 조인 순서 후보", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 2.5, size: 12.5,
    header: "src/whereInt.h : struct WherePath · v3.54.1",
    lines: [
      "struct WherePath {",
      "  LogEst nRow;      /* Rows generated by this path */",
      "  LogEst rCost;     /* Total cost of this path */",
      "  i8 isOrdered;     /* ORDER BY terms satisfied */",
      "  WhereLoop **aLoop; /* Array of WhereLoop objects */",
      "};",
    ],
    hl: [2, 4],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: C.tint, title: "그래프의 경로", body: "WhereLoop을 그래프 노드로 보면\nWherePath는 그 그래프를 지나는 한 경로", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.55, w: 4.38, h: 1.5, fill: C.tint2, title: "rCost = 루프 비용의 합성", body: "aLoop[]의 rRun·nOut를 순서대로 누적", tY: 3.73, ts: 14.5 });
  band(p, s, "테이블 1개 쿼리는 aLoop가 1칸 — 그래도 같은 구조로 승자를 고른다", { y: 5.25 });
  s.addNotes("원문 주석(196~211행)의 그래프 비유 인용 — 34장 DP의 재료.");
}

// ---------- D3 섹션: 비용 모델 — LogEst (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "비용 모델 — LogEst", bridge: "후보의 그릇을 봤다", q: "행 수를 어떻게 정수 하나로 다루나?", n: 21, total: T, weekLabel: WK });
}

// ---------- S18 LogEst
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · LogEst", type: "T2", title: "LogEst — 곱셈이 덧셈이 되는 16비트", n: 22, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.9, size: 12.5,
    header: "src/sqliteInt.h : 911-934행 · v3.54.1",
    lines: [
      "** Estimated quantities ... are stored as 16-bit",
      "** logarithms.  For quantity X, the value stored",
      "** is 10*log2(X).",
      "** \"LogEst\" is short for \"Logarithmic Estimate\".",
      "** Examples:",
      "**      1 -> 0        10 -> 33       1024 -> 100",
      "**      2 -> 10      100 -> 66      10000 -> 132",
      "**      4 -> 20     1000 -> 99   1048576 -> 200",
      "typedef INT16_TYPE LogEst;",
    ],
    hl: [2, 8],
    note: "행 수 백만 개도 정수 하나 — int16 범위로 우주급 크기까지 (약 1.0e986)",
  });
  band(p, s, "\"10·log₂(X)\" — 비용 필드(rRun·nOut·rCost)는 전부 이 표기", { y: 5.15 });
  s.addNotes("원문 예시 표 그대로 발죽. 1048576=2^20 → 200은 통계 없을 때 기본 행수(44장).");
}

// ---------- S19 LogEst 산술 표
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · LogEst", type: "T2", title: "LogEst 산술 — 곱하기/나누기 대응 표", n: 23, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["일반 산술", "LogEst 세계", "예 (실측 값)"],
    colW: [3.9, 4.43, 4.0],
    rows: [
      ["X × 10 (10배)", "+33", "행수 132 → 등식 후 99"],
      ["X ÷ 10 (1/10)", "-33", "b='x' 선택도 1/10"],
      ["X × 2 (2배)", "+10", "IS NULL 추정 2배 (nOut+10)"],
      ["X × Y", "logX + logY", "안쪽 반복 = 바깥 nOut × 루프 비용"],
      ["X + Y (행 합산)", "LogEstAdd(X,Y)", "LogEstAdd(49,43)=56 — 실측 커버링 비용"],
    ],
    rowH: 0.6, fs: 12.5,
    hlRow: 4,
  });
  band(p, s, "조인 비용은 '안쪽 비용 × 바깥 출력 행' — 로그 세계에서는 덧셈 한 번으로 끝", { y: 5.65 });
  s.addNotes("LogEstAdd는 두 행수의 합을 로그 채로 계산 (util.c 조회 테이블). 56 실측 정체가 바로 이 덧셈.");
}

// ---------- S20 WHERETRACE
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · 도구", type: "T2", title: "WHERETRACE — 플래너 내부를 출력하는 스위치", n: 24, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.4, size: 12.5,
    header: "src/sqliteInt.h : 1200-1207행 · v3.54.1",
    lines: [
      "extern u32 sqlite3WhereTrace;",
      "#if defined(SQLITE_DEBUG) \\",
      "    && (defined(SQLITE_TEST)",
      "        || defined(SQLITE_ENABLE_WHERETRACE))",
      "# define WHERETRACE(K,X) \\",
      "    if(sqlite3WhereTrace&(K)) sqlite3DebugPrintf X",
      "#else",
      "# define WHERETRACE(K,X)",
      "#endif",
    ],
    hl: [4, 5],
    note: "디버그 빌드에서만 사는 매크로 — 후보·비용·솔버 단계를 stderr로 쏟아낸다",
  });
  card(p, s, { x: MAR, y: 4.7, w: 6.0, h: 1.35, fill: C.tint2, title: "비트 마스크 K", body: "0x0002 솔버 · 0x0004 비용 · 0x0008 루프 삽입 (주석 실측)", tY: 4.9, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.7, w: 6.03, h: 1.35, fill: C.tint2, title: "수업 빌드에는 없음", body: "배포 빌드는 빈 매크로 — 1주 빌드 플래그와 연결", tY: 4.9, ts: 14.5 });
  s.addNotes("알고만 가는 도구 — where.c의 WHERETRACE 호출문이 곳곳에 보인다.");
}

// ---------- S21 nEq · nSkip
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · 필드", type: "T2", title: "nEq · nSkip — 인덱스를 몇 칸이나 쓰는가", n: 25, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["필드", "의미", "b='x'에서의 값"],
    colW: [2.9, 5.43, 4.0],
    rows: [
      ["u.btree.nEq", "인덱스 앞쪽 몇 컬럼이 등식으로 고정됐나", "1 (b 한 칸)"],
      ["u.btree.nTop/nBtm", "범위의 상한/하한 벡터 크기", "0 (등식만 있음)"],
      ["nSkip", "앞쪽 칸을 건너뛰는 skip-scan 칸 수", "0"],
    ],
    rowH: 0.62, fs: 13,
    hlRow: 0,
  });
  band(p, s, "WHERE b='x' AND c>5 AND d='z' 라면 idx(b,c,d)에서 nEq=2(nEq d 포함), c는 범위 칸 — 칸마다 비용이 달라진다", { y: 4.6 });
  card(p, s, { x: MAR, y: 5.3, w: 12.33, h: 1.0, fill: C.tint, title: "a=2도 nEq=1 — 다만 인덱스가 가짜 rowid 인덱스(sPk)라는 차이 (31장)", tY: 5.55, ts: 14 });
  s.addNotes("nEq가 EQP의 (b=?) 괄호 내용과 직결 — 발췌 컬럼 표기와 1:1.");
}

// ---------- S22 prereq 마스크
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · 필드", type: "T2", title: "prereq 마스크 — 쓸 수 있는 루프의 조건", n: 26, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.9, size: 12.5,
    header: "src/whereInt.h : 270-272행 · v3.54.1",
    lines: [
      "** The number of terms in a join is limited by the",
      "** number of bits in prereqRight and prereqAll.",
      "** The default is 64 bits, hence SQLite is only",
      "** able to process joins with 64 or fewer tables.",
    ],
    hl: [3],
    note: "테이블마다 비트 하나 — prereq는 \"이 루프보다 먼저 돌아야 할 테이블들의 비트 집합\"",
  });
  card(p, s, { x: MAR, y: 4.15, w: 6.0, h: 1.5, fill: C.tint2, title: "왜 필요한가", body: "t2.b = t1.a 질의는 t1이 값을 채우기 전엔 못 돈다 — 의존성을 비트로 검사", tY: 4.35, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.15, w: 6.03, h: 1.5, fill: C.tint2, title: "Bitmask = u64", body: "64비트 → 조인 테이블 상한 64 — 4장 'at most 64'의 근거", tY: 4.35, ts: 14.5 });
  s.addNotes("maskSelf(자기 비트)와 prereq(선행 비트) 짝 — wherePathSolver가 경로 validity 검사에 사용.");
}

// ---------- S23 후보 루프 표
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · 실전", type: "T2", title: "후보 루프 표 — b='x' 쿼리의 후보 3개", n: 27, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["후보", "읽는 방법", "EQP 키워드", "rRun 실측*"],
    colW: [3.3, 4.2, 3.33, 1.5],
    rows: [
      ["① 전체 스캔", "rowid 순서로 테이블 전부 (가짜 인덱스 sPk)", "SCAN t", "216"],
      ["② 인덱스 + 테이블 seek", "idx로 찾고 행마다 테이블 조회", "SEARCH ... USING INDEX idx", "62"],
      ["③ 커버링 인덱스", "idx 안에서 b까지 다 (테이블 미개방)", "SEARCH ... USING COVERING INDEX idx", "56"],
    ],
    rowH: 0.72, fs: 12,
    hlRow: 2,
  });
  s.addText("* 통계 없는 상태 기준 · ②는 t2(a,b,c)+idx2(b)로 실측 — t의 idx(b)는 a=rowid가 인덱스 안에 있어 항상 커버링", { x: MAR, y: 4.6, w: 12.33, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  band(p, s, "WHERE 하나에 후보 셋 — 플래너는 이 표를 직접 그려본다 (whereLoopAddBtree)", { y: 5.15 });
  card(p, s, { x: MAR, y: 5.85, w: 12.33, h: 0.85, fill: C.accentSoft, title: "LogEst 환산: 216 ≈ 약 290만 / 62 ≈ 77 / 56 ≈ 68 — 숫자는 비교용 척도", tY: 6.05, ts: 13.5 });
  s.addNotes("전부 Explain p3 실측. 후보 개념 = WhereLoop 인스턴스. 커버링 판정 조건은 53장.");
}

// ---------- S24 비용 비교 표
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · 실전", type: "T2", title: "비용 비교 표 — LogEst 시뮬레이션으로 승자 고르기", n: 28, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["후보", "계산 (TUNING 공식 · where.c)", "통계 없음", "ANALYZE 후"],
    colW: [2.9, 5.43, 2.0, 2.0],
    rows: [
      ["① 스캔", "rRun = rSize + 16 (스캔 상수)", "200+16 = 216", "132+16 = 148"],
      ["② 인덱스+seek", "rRun = 탐색비용 + LogEstAdd(탐색, nOut+16)", "≈ 62", "≈ 124"],
      ["③ 커버링", "rRun = LogEstAdd(estLog(rSize), nOut+16)", "LogEstAdd(43,49) = 56", "99+16 = 115"],
    ],
    rowH: 0.66, fs: 12,
    hlRow: 2,
  });
  band(p, s, "승자: ③ — 통계가 없든(56 < 216) 있든(115 < 148) 커버링 — 순서가 안 바뀌면 계획도 안 바뀐다", { y: 4.55 });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.35, fill: C.tint, title: "왜 ANALYZE 후 비용이 오르나", body: "기본값은 '값당 10행' (낙관) → 실측 '값당 1,000행' 반영", tY: 5.45, ts: 14 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.35, fill: C.tint2, title: "숫자의 출처", body: "전부 Explain p3 실측 — 계산식은 where.c 발죽 (30장)", tY: 5.45, ts: 14 });
  s.addNotes("이 표가 오늘의 하이라이트 — 손계산 상세는 41장. 56 = LogEstAdd(43,49) 유도 포함.");
}

// ---------- D4 섹션: 추적 — WhereBegin 안에서 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: "추적 — WhereBegin 안에서", bridge: "비용의 언어를 익혔다", q: "후보들은 누가 모으고 누가 고르나?", n: 29, total: T, weekLabel: WK });
}

// ---------- S25 sqlite3WhereBegin 진입
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · sqlite3WhereBegin", type: "T5", title: "sqlite3WhereBegin 진입 — 6주의 빈칸을 채운다", n: 30, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Select", "sqlite3WhereBegin"],
    cur: 1,
    header: "src/where.c : sqlite3WhereBegin · v3.54.1",
    lines: [
      "WhereInfo *sqlite3WhereBegin(",
      "  Parse *pParse,       /* The parser context */",
      "  SrcList *pTabList,   /* FROM: all tables to scan */",
      "  Expr *pWhere,        /* The WHERE clause */",
      "  ExprList *pOrderBy,  /* ORDER BY / GROUP BY, or NULL */",
      "  ExprList *pResultSet,/* Req'd for DISTINCT */",
      "  Select *pSelect,     /* The entire SELECT */",
      "  u16 wctrlFlags,      /* WHERE_* flags */",
      "  int iAuxArg",
      "){",
    ],
    hl: [0],
    note: "6주 select.c에서 '나중에' 했던 이 호출 — WHERE 해석과 루프 코드 생성의 시작점 (인자 9개)",
  });
  s.addNotes("6주 코드 생성 파이프라인에서 where.c로 들어가는 문. wctrlFlags는 호출자의 요청 비트.");
}

// ---------- S26 sqlite3WhereSplit
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · sqlite3WhereBegin", type: "T5", title: "sqlite3WhereSplit — WHERE를 AND로 쪼갠다", n: 31, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "sqlite3WhereSplit"],
    cur: 1,
    header: "src/whereexpr.c : sqlite3WhereSplit · v3.54.1",
    lines: [
      "void sqlite3WhereSplit(WhereClause *pWC,",
      "                       Expr *pExpr, u8 op){",
      "  Expr *pE2 = sqlite3ExprSkipCollateAndLikely(",
      "                                   pExpr);",
      "  pWC->op = op;",
      "  if( pE2==0 ) return;",
      "  if( pE2->op!=op ){",
      "    whereClauseInsert(pWC, pExpr, 0);",
      "  }else{",
      "    sqlite3WhereSplit(pWC, pE2->pLeft,  op);",
      "    sqlite3WhereSplit(pWC, pE2->pRight, op);",
      "  }",
      "}",
    ],
    hl: [7, 9, 10],
    note: "연산자가 op(=TK_AND)이면 왼쪽·오른쪽으로 재귀, 아니면 항 하나로 등록 — 트리 그대로 12줄",
  });
  s.addNotes("whereexpr.c에 산다는 점(파일 분리) 주의. OR 처리 때도 같은 함수가 TK_OR로 재사용됨.");
}

// ---------- S27 제약→인덱스 연결
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · sqlite3WhereBegin", type: "T5", title: "제약→인덱스 연결 — 항을 인덱스 칸에 끼우기", n: 32, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "whereShortCut", "whereScanInit"],
    cur: 2,
    header: "src/where.c : whereScanInit 사용부 · v3.54.1",
    lines: [
      "/* 커서 iCur, 컬럼 leftColumn, 연산자 opMask로",
      "   WhereTerm을 찾는 이터레이터 */",
      "pTerm = whereScanInit(&scan, pWC, iCur,",
      "                      -1, WO_EQ|WO_IS, 0);",
      "while( pTerm && pTerm->prereqRight )",
      "  pTerm = whereScanNext(&scan);   /* 상수항만 */",
      "",
      "// b='x' 라면:",
      "//   iCur = t의 커서, 컬럼 = b",
      "//   eOperator & WO_EQ 성립 → aLTerm[0]에 배치",
    ],
    hl: [2, 3],
    note: "WhereTerm.leftCursor/leftColumn을 인덱스 aiColumn[]과 맞춰보는 장치 — nEq가 한 칸씩 늘어난다",
  });
  s.addNotes("whereScanInit 인용부는 whereShortCut 내부 실측. 제약-인덱스 매칭의 실체.");
}

// ---------- S28 whereLoopAddAll
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 후보 수집", type: "T5", title: "whereLoopAddAll — 후보 수집 루프 개관", n: 33, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "whereLoopAddAll", "whereLoopAddBtree"],
    cur: 1,
    header: "src/where.c : whereLoopAddAll · v3.54.1",
    lines: [
      "static int whereLoopAddAll(",
      "                    WhereLoopBuilder *pBuilder){",
      "  ...",
      "  /* Loop over the tables in the join,",
      "  ** from left to right */",
      "  pBuilder->iPlanLimit",
      "      = SQLITE_QUERY_PLANNER_LIMIT;   /* 20000 */",
      "  for(iTab=0, pItem=pTabList->a;",
      "      pItem<pEnd; iTab++, pItem++){",
      "    pNew->iTab = iTab;",
      "    pBuilder->iPlanLimit",
      "        += SQLITE_QUERY_PLANNER_LIMIT_INCR; /* 1000 */",
      "    ...   /* 이 테이블의 후보 전부 생성 */",
      "  }",
      "}",
    ],
    hl: [8, 9],
    note: "테이블마다 (인덱스 수 × 제약 조합)개의 WhereLoop 생성 — 폭주 방지 한도 20000+1000/테이블",
  });
  s.addNotes("왼쪽→오른쪽 순회. iPlanLimit 상수는 whereInt.h 455-460행 실측 — 병적 쿼리 방어.");
}

// ---------- S29 whereLoopAddBtree ①
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 후보 수집", type: "T5", title: "whereLoopAddBtree ① — 각 인덱스마다 후보 루프 생성", n: 34, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["whereLoopAddAll", "whereLoopAddBtree", "whereLoopAddBtreeIndex"],
    cur: 1,
    header: "src/where.c : whereLoopAddBtree · v3.54.1",
    lines: [
      "static int whereLoopAddBtree(",
      "        WhereLoopBuilder *pBuilder, Bitmask mPrereq){",
      "  Index *pProbe;  /* An index we are evaluating */",
      "  Index sPk;      /* A FAKE index for the primary key */",
      "  ...",
      "  if( pSrc->fg.isIndexedBy ){",
      "    pProbe = pSrc->u2.pIBIndex;  /* INDEXED BY */",
      "  }else if( !HasRowid(pTab) ){",
      "    pProbe = pTab->pIndex;       /* WITHOUT ROWID */",
      "  }else{",
      "    /* fake Index sPk = rowid 인덱스를 만들고",
      "    ** 실제 인덱스들을 뒤에 연결 */",
      "  }",
    ],
    hl: [3, 11],
    note: "rowid 테이블엔 '가짜 rowid 인덱스'부터 — 전체 스캔 후보도 인덱스 문법으로 통일",
  });
  s.addNotes("sPk 트릭이 백미 — 스캔조차 인덱스 순회로 모델링. a=2가 rowid 인덱스의 nEq=1이 되는 이유.");
}

// ---------- S30 whereLoopAddBtree ② 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 후보 수집", type: "T3", title: "whereLoopAddBtree ② — 비용 계산 발죽", n: 35, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.9, size: 12.5,
    header: "src/where.c : whereLoopAddBtreeIndex 비용부 · v3.54.1",
    lines: [
      "rCostIdx = pNew->nOut + 16;              /* rowid/IPK */",
      "rCostIdx = pNew->nOut + 1",
      "         + (15*pProbe->szIdxRow)/pSrc->pSTab->szTabRow;",
      "rCostIdx = sqlite3LogEstAdd(rLogSize, rCostIdx);",
      "",
      "pNew->rRun = rCostIdx;",
      "if( (pNew->wsFlags & (WHERE_IDX_ONLY|WHERE_IPK",
      "                      |WHERE_EXPRIDX))==0 ){",
      "  pNew->rRun = sqlite3LogEstAdd(pNew->rRun,",
      "                                pNew->nOut + 16);",
      "}",
    ],
    hl: [3, 9],
    note: "탐색 1회 + nOut 스텝 + (테이블 참조가 필요하면) 행마다 seek — 24장 표의 공식이 바로 이것",
  });
  band(p, s, "\"Cost of full table scan is 3.0*N\" — 스캔은 rSize+16 (TUNING 주석 실측)", { y: 5.15 });
  s.addNotes("WHERE_IDX_ONLY 비트가 커버링 여부 — 53장 판정과 직결. szIdxRow/szTabRow는 행 폭 추정.");
}

// ---------- S31 whereShortCut
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 지름길", type: "T5", title: "whereShortCut — rowid 등호의 무료 회전문", n: 36, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "whereShortCut"],
    cur: 1,
    header: "src/where.c : whereShortCut · v3.54.1",
    lines: [
      "static int whereShortCut(WhereLoopBuilder *pBuilder){",
      "  ...",
      "  pTerm = whereScanInit(&scan, pWC, iCur, -1,",
      "                        WO_EQ|WO_IS, 0);",
      "  while( pTerm && pTerm->prereqRight )",
      "    pTerm = whereScanNext(&scan);",
      "  if( pTerm ){",
      "    pLoop->wsFlags = WHERE_COLUMN_EQ|WHERE_IPK",
      "                   |WHERE_ONEROW;",
      "    pLoop->u.btree.nEq = 1;",
      "    /* TUNING: Cost of a rowid lookup is 10 */",
      "    pLoop->rRun = 33;  /* 33==sqlite3LogEst(10) */",
      "  }",
    ],
    hl: [8, 11, 12],
    note: "a=2가 여기로 간다 — 솔버도 안 타고 비용 고정 33 (실측 Explain p3 = 33과 정확히 일치)",
  });
  s.addNotes("Q1의 실측 비용 33의 출처가 이 한 줄. WHERE_ONEROW = 최대 1행 보장.");
}

// ---------- S32 whereShortCut 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 지름길", type: "T4", title: "whereShortCut 그림 — 일반 경로를 건너뛴다", n: 37, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.8, w: 4.3, h: 1.0, rectRadius: 0.08, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("sqlite3WhereBegin", { x: MAR, y: 1.8, w: 4.3, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 14, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 6.9, 2.3, 8.3, 2.3, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.4, y: 1.8, w: 4.4, h: 1.0, rectRadius: 0.08, fill: { color: C.accent }, shadow: shadow() });
  s.addText("whereShortCut 즉시 확정", { x: 8.4, y: 1.8, w: 4.4, h: 1.0, align: "center", valign: "middle", fontFace: F, fontSize: 14, bold: true, color: C.white, margin: 0 });
  s.addText("→ 루프 1개 확정 · rRun=33 · 코드 생성으로 직행", { x: 8.4, y: 2.9, w: 4.4, h: 0.32, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  const steps = ["whereLoopAddAll 후보 수집", "wherePathSolver 조합 탐색", "경로 선정"];
  steps.forEach((t, i) => {
    const x = MAR + i * 4.35;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.6, w: 3.9, h: 0.72, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
    s.addText(t, { x, y: 3.6, w: 3.9, h: 0.72, align: "center", valign: "middle", fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  });
  s.addShape(p.shapes.LINE, { x: 1.4, y: 3.3, w: 9.9, h: 0.82, line: { color: "D2372F", width: 2.5, dashType: "dash" } });
  s.addText("이 경로 전부 스킵 — \"운이 좋으면 무료\"", { x: MAR, y: 4.5, w: 7.5, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: "D2372F", margin: 0 });
  card(p, s, { x: MAR, y: 5.15, w: 12.33, h: 1.0, fill: C.tint, title: "조건: 테이블 1개(nTabList==1) + rowid(또는 UNIQUE 인덱스 전칸) 등식 — 6446행 \"whereShortCut() used\" 실측", tY: 5.4, ts: 13.5 });
  s.addNotes("호출부 7089행: nTabList!=1 || whereShortCut()==0 이면 일반 경로. WHERETRACE 메시지 원문 확인.");
}

// ---------- S33 wherePathSolver
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 선정", type: "T5", title: "wherePathSolver — 최소 비용 경로 탐색", n: 38, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "whereLoopAddAll", "wherePathSolver"],
    cur: 2,
    header: "src/where.c : wherePathSolver · v3.54.1",
    lines: [
      "static int wherePathSolver(WhereInfo *pWInfo,",
      "                           LogEst nRowEst){",
      "  int mxChoice;  /* Max paths tracked at once */",
      "  int nLoop;     /* Number of terms in the join */",
      "  ...",
      "  nLoop = pWInfo->nLevel;",
      "  /* TUNING: mxChoice — paths kept at each step:",
      "  **    nLoop     mxChoice",
      "  **    -----     --------",
      "  **      1          1       // most common",
      "  **      2          5",
      "  **      3+      12 or 18   // computeMxChoice()",
      "  */",
      "  if( nLoop<=1 ){ mxChoice = 1; }",
      "  else if( nLoop==2 ){ mxChoice = 5; }",
    ],
    hl: [6, 13],
    note: "우리 쿼리는 테이블 1개 → nLoop=1, mxChoice=1 — 후보 중 최소 1개를 고르면 끝",
  });
  s.addNotes("mxChoice 절반(절전). 테이블 3개 이상은 computeMxChoice가 12/18 결정.");
}

// ---------- S34 wherePathSolver 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 선정", type: "T3", title: "wherePathSolver 발죽 — 동적계획 스러운 채움", n: 39, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.3, size: 12.5,
    header: "src/whereInt.h : 207-211행 (WherePath 주석) · v3.54.1",
    lines: [
      "** The \"solver\" works by creating the N best",
      "** WherePath objects of length 1.  Then using",
      "** those as a basis to compute the N best",
      "** WherePath objects of length 2.  And so forth",
      "** until the length of WherePaths equals the",
      "** number of nodes in the FROM clause.",
    ],
    hl: [0, 3],
    note: "길이 1 최적 N개 → 그 위에 길이 2 최적 N개 → … — 전형적인 동적계획법 채움",
  });
  tbl(p, s, {
    head: ["채움 단계", "만들어지는 것", "b='x' 쿼리에서는"],
    colW: [3.4, 4.93, 4.0],
    rows: [
      ["길이 1", "테이블 1개짜리 경로 N개", "후보 3종 (216 / 62 / 56)"],
      ["길이 2", "2테이블 경로 N개", "— (테이블이 1개뿐)"],
      ["길이 k", "k테이블 경로 N개", "—"],
      ["종료", "최저 rCost 경로 = 계획", "56짜리 커버링 루프"],
    ],
    rowH: 0.52, fs: 12.5,
    y: 4.4,
    hlRow: 3,
  });
  s.addNotes("DP 표 — 4장의 순열 폭발을 N-best 보관으로 잘라낸다. N=mxChoice.");
}

// ---------- S35 최소 비용 경로 선택 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 선정", type: "T4", title: "최소 비용 경로 선택 — 후보 표의 승자", n: 40, total: T, weekLabel: WK });
  const rows = [
    ["스캔 (sPk)", "216", false],
    ["인덱스+seek", "62", false],
    ["커버링 idx", "56", true],
  ];
  rows.forEach((r, i) => {
    const y = 1.9 + i * 1.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.0, y, w: 6.4, h: 0.95, rectRadius: 0.07, fill: { color: r[2] ? C.accentSoft : C.tint2 }, line: r[2] ? { color: C.accent, width: 2 } : { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(r[0], { x: 1.3, y, w: 3.4, h: 0.95, valign: "middle", fontFace: MONO, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
    s.addText(`rRun = ${r[1]}`, { x: 4.9, y, w: 2.2, h: 0.95, valign: "middle", fontFace: MONO, fontSize: 16, bold: true, color: r[2] ? C.accentText : C.muted, margin: 0 });
    if (r[2]) s.addText("승자", { x: 7.6, y, w: 1.2, h: 0.95, valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.accentText, margin: 0 });
  });
  arrow(p, s, 9.3, 2.85, 10.2, 2.85, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.3, y: 2.25, w: 2.5, h: 1.2, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
  s.addText([
    { text: "WherePath", options: { fontFace: MONO, fontSize: 14, bold: true, color: C.white, breakLine: true } },
    { text: "aLoop[0] = 커버링", options: { fontFace: MONO, fontSize: 10.5, color: "C9DCEC" } },
  ], { x: 10.3, y: 2.25, w: 2.5, h: 1.2, align: "center", valign: "middle", margin: 0 });
  band(p, s, "비용 최소 후보가 aLoop[0]에 앉는다 — 여기부터는 코드 생성(36장)만 남는다", { y: 5.6 });
  s.addNotes("기준 그림 2호 — 솔버 결과의 스냅샷. pWInfo->a[0].pWLoop가 이 루프를 가리킴.");
}

// ---------- S36 루프 코드 생성
{
  const s = p.addSlide();
  frame(p, s, { block: "결정 → 코드", type: "T5", title: "루프 코드 생성 — wherecode.c에서 OP로", n: 41, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "sqlite3WhereCodeOneLoopStart"],
    cur: 1,
    header: "src/wherecode.c : sqlite3WhereExplainOneScan · v3.54.1",
    lines: [
      "ret = sqlite3VdbeAddOp3(",
      "    v, OP_Explain, addr,",
      "    pParse->addrExplain,",
      "    pLevel->pWLoop->rRun);  /* p3 = 비용! */",
      "",
      "// 결정된 루프마다:",
      "//   OP_OpenRead  (인덱스/테이블 커서)",
      "//   OP_SeekGE / OP_SeekRowid  (탐색)",
      "//   OP_IdxGT / OP_Next  (루프)",
      "//   OP_Column / OP_ResultRow  (출력)",
    ],
    hl: [0, 3],
    note: "결정이 명령어가 되는 곳 — 그리고 Explain opcode의 p3에 rRun이 그대로 새겨진다",
  });
  s.addNotes("where.c(선정)와 wherecode.c(생성)의 분업. p3 발견이 오늘 실측의 열쇠.");
}

// ---------- S37 인덱스 탐색 opcode
{
  const s = p.addSlide();
  frame(p, s, { block: "결정 → 코드", type: "T3", title: "인덱스 탐색 opcode — b='x'의 EXPLAIN 실측", n: 42, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 3.0, size: 12.5,
    header: "실측 · EXPLAIN SELECT b FROM t WHERE b='x' — idx(b) 후 · v3.54.1",
    lines: [
      "1  OpenRead    1  25  0   k(2,,)   root=25; idx",
      "2  Explain     2   0  56   SEARCH t USING COVERING INDEX idx (b=?)",
      "3  String8     0   1  0   x        r[1]='x'",
      "4  SeekGE      1   9  1   1        key=r[1]  -- 'x' 이상으로 점프",
      "5    IdxGT     1   9  1   1        key=r[1]  -- 'x' 초과면 탈출",
      "6    Column    1   0  2            r[2]=b",
      "7    ResultRow 2   1  0            출력",
      "8  Next        1   5  1            다음 인덱스 항",
    ],
    hl: [3, 4],
    note: "SeekGE(시작점) + IdxGT(경계) 쌍이 등식 탐색의 전부 — 비커버링이면 여기에 DeferredSeek가 끼인다",
  });
  card(p, s, { x: MAR, y: 5.1, w: 6.0, h: 1.35, fill: C.tint2, title: "비커버링 실측 (t2)", body: "OP_DeferredSeek — \"Move 0 to 1.rowid if needed\"", tY: 5.3, ts: 14 });
  card(p, s, { x: 6.8, y: 5.1, w: 6.03, h: 1.35, fill: C.tint2, title: "7주 빈칸 해소", body: "OP_OpenRead p2=25(=idx 루트) — '왜 25번 페이지인가'의 답", tY: 5.3, ts: 14 });
  s.addNotes("37장 실측 확정 완료 — SeekGE/IdxGT/Next (+DeferredSeek). a=2는 SeekRowid 한 방(52장).");
}

// ---------- S38 EQP 전후 비교
{
  const s = p.addSlide();
  frame(p, s, { block: "결정 → 코드", type: "T4", title: "EQP 전후 비교 — 인덱스 하나가 루프를 바꾼다", n: 43, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.9, w: 6.0, h: 2.9, size: 11.5,
    header: "인덱스 없을 때 (실측)",
    lines: [
      "EQP:  SCAN t",
      "",
      "Rewind      0  10    첫 행으로",
      "  Column    0   1    b 읽기",
      "  Ne        2   9    'x'인지 비교",
      "  Column    0   1",
      "  ResultRow 2   1    출력",
      "Next        0   4    10,000행 반복",
      "",
      "Explain p3 = 216",
    ],
    hl: [3, 7],
  });
  codePanel(p, s, {
    x: 6.8, y: 1.9, w: 6.03, h: 2.9, size: 11.5,
    header: "idx(b) 생성 후 (실측)",
    lines: [
      "EQP:  SEARCH t USING COVERING",
      "      INDEX idx (b=?)",
      "",
      "SeekGE      1   9    'x' 구간 시작",
      "  IdxGT     1   9    'x' 초과면 끝",
      "  Column    1   0    idx 안의 b",
      "  ResultRow 2   1    출력",
      "Next        1   5    1,000항 반복",
      "",
      "Explain p3 = 56",
    ],
    hl: [3, 4],
  });
  band(p, s, "비교 opcode(Ne)가 사라지고 탐색(SeekGE)이 생겼다 — 계획 차이 = opcode 차이 (기준 그림)", { y: 5.35 });
  s.addNotes("기준 그림 3호. 두 패널 모두 오늘 실측 발죽 — 시연(55~58장)과 같은 내용, 슬라이드 먼저.");
}

// ---------- S39 플래너→Vdbe 모양 결정 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "결정 → 코드", type: "T4", title: "플래너 → Vdbe — 결정이 OP 배열을 정한다", n: 44, total: T, weekLabel: WK });
  const flow = [
    ["WHERE b='x'", "SQL 텍스트", C.tint],
    ["WhereTerm", "분해된 항", C.tint],
    ["WhereLoop 3종", "후보 + 비용", C.tint],
    ["WherePath", "승자 (rRun 56)", C.accentSoft],
    ["OP 배열", "SeekGE·IdxGT·Next", C.prim],
  ];
  const bw = 2.25, gap2 = 0.22, y0 = 2.3, fh = 1.5;
  flow.forEach((f, i) => {
    const x = MAR + i * (bw + gap2);
    const last = i === 4;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.08, fill: { color: f[2] }, shadow: shadow() });
    s.addText(f[0], { x: x + 0.1, y: y0 + 0.2, w: bw - 0.2, h: 0.5, align: "center", fontFace: last ? MONO : F, fontSize: last ? 11.5 : 14, bold: true, color: last ? C.white : C.primDeep, margin: 0 });
    s.addText(f[1], { x: x + 0.1, y: y0 + 0.78, w: bw - 0.2, h: 0.5, align: "center", fontFace: F, fontSize: 11, color: last ? "C9DCEC" : C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.01, y0 + fh / 2, x + bw + gap2 - 0.01, y0 + fh / 2, { width: 2.5 });
  });
  card(p, s, { x: MAR, y: 4.55, w: 6.0, h: 1.4, fill: C.tint2, title: "7주와의 접점", body: "aOp[]의 내용이 여기서 채워진다 — 실행기는 그저 배열을 돌릴 뿐", tY: 4.75, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.55, w: 6.03, h: 1.4, fill: C.tint2, title: "10주에 넘길 것", body: "SeekGE가 찾아 들어가는 root=25 페이지의 정체 — B-Tree", tY: 4.75, ts: 14.5 });
  s.addNotes("한 장 요약 그림. 계획 수학(비용)과 기계(OP)를 잇는 다리.");
}

// ---------- S40 추적 요약 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "결정 → 코드", type: "T4", title: "추적 요약 — 두 쿼리, 두 줄 그림", n: 45, total: T, weekLabel: WK });
  s.addText("Q1 · a=2 — 지름길", { x: MAR, y: 1.75, w: 4, h: 0.32, fontFace: F, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
  const q1 = ["WhereBegin", "whereShortCut", "SeekRowid 코드"];
  q1.forEach((t, i) => {
    const x = 0.7 + i * 4.1;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.15, w: 3.6, h: 0.7, rectRadius: 0.07, fill: { color: i === 1 ? C.accentSoft : C.tint }, line: i === 1 ? { color: C.accent, width: 1.5 } : undefined });
    s.addText(t, { x, y: 2.15, w: 3.6, h: 0.7, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.62, 2.5, x + 4.08, 2.5, { width: 2 });
  });
  s.addText("rRun 33 고정 · 솔버 미사용", { x: 0.7, y: 2.95, w: 6, h: 0.3, fontFace: F, fontSize: 11.5, color: C.accentText, margin: 0 });
  s.addText("Q2 · b='x' — 정규 경로", { x: MAR, y: 3.75, w: 4, h: 0.32, fontFace: F, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
  const q2 = ["WhereBegin", "LoopAddAll", "PathSolver", "wherecode.c"];
  q2.forEach((t, i) => {
    const x = 0.7 + i * 3.05;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.15, w: 2.65, h: 0.7, rectRadius: 0.07, fill: { color: i === 2 ? C.accentSoft : C.tint }, line: i === 2 ? { color: C.accent, width: 1.5 } : undefined });
    s.addText(t, { x, y: 4.15, w: 2.65, h: 0.7, align: "center", valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
    if (i < 3) arrow(p, s, x + 2.67, 4.5, x + 3.03, 4.5, { width: 2 });
  });
  s.addText("후보 3종 → 56 승리 → SeekGE/IdxGT 코드", { x: 0.7, y: 4.95, w: 7, h: 0.3, fontFace: F, fontSize: 11.5, color: C.accentText, margin: 0 });
  band(p, s, "같은 WhereBegin, 두 개의 세계 — 등식이 rowid냐 일반 컬럼이냐의 차이", { y: 5.7 });
  s.addNotes("두 줄 요약 — 다음 분량(42장~)은 통계 이야기로 넘어감.");
}

// ---------- S41 두 번째 쿼리 비용 계산 실례
{
  const s = p.addSlide();
  frame(p, s, { block: "비용 모델 · 손계산", type: "T5", title: "b='x'의 LogEst 비용 — 손으로 계산해 보기", n: 46, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["whereLoopAddBtreeIndex", "sqlite3LogEstAdd"],
    cur: 1,
    stackTitle: "비용 파이프라인",
    header: "계산 과정 — ANALYZE 후 (stat1: 10000 1000)",
    lines: [
      "테이블 행수      10,000  →  LogEst 132",
      "b 값당 평균 행    1,000  →  LogEst  99   (nOut)",
      "커버링 탐색비용  = nOut + 16",
      "                 = 99 + 16 = 115        (rRun)",
      "",
      "Explain p3 실측 = 115  ✓ 일치",
      "",
      "/* 통계 없을 땐: rSize=200(2^20 기본), nOut=33(값당 10행)",
      "   rCostIdx = 33+16 = 49;",
      "   rRun = LogEstAdd(estLog(200)=43, 49) = 56 */",
    ],
    hl: [2, 3, 5],
    note: "공식 3줄로 EXPLAIN의 숫자를 재현할 수 있다 — 추정이지만 '코드로 적힌' 추정이다",
  });
  s.addNotes("오늘의 백미: 56과 115 모두 실측 Explain p3와 정확히 일치. estLog(N)=LogEst(N)-33.");
}

// ---------- D5 섹션: 통계 — ANALYZE와 stat1 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: "통계 — ANALYZE와 stat1", bridge: "탐색의 원리를 봤다", q: "추정의 재료는 어디서 오나?", n: 47, total: T, weekLabel: WK });
}

// ---------- S42 ANALYZE가 만드는 것
{
  const s = p.addSlide();
  frame(p, s, { block: "통계 · ANALYZE", type: "T2", title: "ANALYZE가 만드는 것 — sqlite_stat1 한 장", n: 48, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.5, size: 13,
    header: "src/analyze.c : 20행 · v3.54.1",
    lines: [
      "CREATE TABLE sqlite_stat1(tbl, idx, stat);",
    ],
    hl: [0],
    note: "스키마에 새 테이블 하나 — ANALYZE가 실행되는 순간 만들어진다",
  });
  term(p, s, {
    y: 3.75, h: 0.95, size: 12.5,
    lines: [
      "sqlite> ANALYZE;",
      "sqlite> SELECT * FROM sqlite_stat1;",
      "t|idx|10000 1000",
    ],
  });
  band(p, s, "저 한 행이 플래너의 식량 — 행 수와 선택도가 문자열 하나에 들어 있다", { y: 4.85 });
  card(p, s, { x: MAR, y: 5.55, w: 12.33, h: 1.0, fill: C.accentSoft, title: "실측 환경: t 10,000행 · b 값 10종('a'~'j') 각 1,000행 — 바로 다음 장에서 해부", tY: 5.8, ts: 14 });
  s.addNotes("stat1 스키마는 analyze.c 헤더 주석 실측. 47장에서 직접 보는 팁.");
}

// ---------- S43 stat1 행 의미
{
  const s = p.addSlide();
  frame(p, s, { block: "통계 · ANALYZE", type: "T2", title: "stat1 행 의미 — \"10000 1000\" 해부", n: 49, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.4, size: 12.5,
    header: "src/analyze.c : 41-55행 · v3.54.1",
    lines: [
      "** The first integer ... is the number of rows",
      "** in the index.",
      "** The second integer is the average number of",
      "** rows in the index that have the same value",
      "** in the first column of the index.",
      "** The N-th integer (for N>1) is the average",
      "** ... for the first N-1 columns.",
    ],
    hl: [3, 4],
    note: "첫 수 = 인덱스 행 수(10,000) · 둘째 수 = 첫 컬럼 값당 평균 행(1,000)",
  });
  card(p, s, { x: MAR, y: 4.55, w: 6.0, h: 1.4, fill: C.tint, title: "b='x'에 대입하면", body: "nOut = 1,000행 = LogEst 99 — 41장 계산의 재료", tY: 4.75, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.55, w: 6.03, h: 1.4, fill: C.tint2, title: "UNIQUE 인덱스라면", body: "마지막 정수가 1 — \"값당 1행\" 보장 (원문 주석)", tY: 4.75, ts: 14.5 });
  s.addNotes("다열 인덱스는 칸수+1개의 정수. 'unordered' 키워드도 뒤에 붙을 수 있음(원문).");
}

// ---------- S44 통계 없을 때 기본 추정치
{
  const s = p.addSlide();
  frame(p, s, { block: "통계 · ANALYZE", type: "T2", title: "통계 없을 때의 기본 추정치 — 규칙 기반", n: 50, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.7, size: 12.5,
    header: "src/build.c : 1374행 · v3.54.1",
    lines: [
      "pTable->nRowLogEst = 200;",
      "assert( 200==sqlite3LogEst(1048576) );",
    ],
    hl: [0],
    note: "테이블 행수 기본값 = 2^20 = 1,048,576행 — ANALYZE 전엔 무조건 백만 행으로 가정",
  });
  tbl(p, s, {
    head: ["항목", "기본 규칙 (실측)", "LogEst"],
    colW: [4.3, 5.53, 2.5],
    rows: [
      ["테이블 행수", "1,048,568행 가정 → 2^20 (build.c)", "200"],
      ["인덱스 값당 행 (1칸)", "10행 (sqlite3DefaultRowEst)", "33"],
      ["2~5칸째 값당 행", "10, 9, 8, 7행 (static aVal[])", "33·32·30·28"],
      ["6칸째 이후", "5행", "23"],
    ],
    rowH: 0.55, fs: 12.5,
    y: 4.1,
  });
  s.addNotes("DefaultRowEst 표는 build.c 4633-4664행 실측. 스캔 비용 216의 뿌리가 200.");
}

// ---------- S45 analyze.c는 이름만
{
  const s = p.addSlide();
  frame(p, s, { block: "통계 · ANALYZE", type: "T2", title: "analyze.c는 이름만 — 수집기 자체는 범위 밖", n: 51, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "오늘의 경계", desc: "ANALYZE가 무엇을 쓰는지(stat1)는 학습 — 어떻게 수집하는지는 생략" },
    { lead: "왜 생략 가능한가", desc: "수집은 쿼리 실행 전一次性 작업 — 플래너는 결과 테이블만 읽는다" },
    { lead: "관심 있으면", desc: "analyze.c 상단 주석이 완결한 명세 — stat4 샘플링까지 (정독 코스)" },
  ], { rowH: 1.15 });
  band(p, s, "플래너 입장에서 ANALYZE는 'stat1을 채우는 명령' — 이상으로도 충분하다", { y: 5.5 });
  s.addNotes("경계선 슬라이드 — analyze.c 내부(sqlite3AnalysisLoad 등)는 다루지 않음을 명시.");
}

// ---------- S46 플래너가 틀리는 전형 상황
{
  const s = p.addSlide();
  frame(p, s, { block: "통계 · ANALYZE", type: "T2", title: "플래너가 틀리는 전형 상황", n: 52, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "낡은 통계", desc: "ANALYZE 후 데이터가 바뀌면 stat1은 과거 — 100배 커진 테이블을 1,000행으로 알고 계획" },
    { lead: "상관 없는 WHERE", desc: "b='x' AND c='x'가 실제로 항상 같이 나오면 두 값당-10배 추정은 지나치게 낙관" },
    { lead: "ORDER BY까지 보고", desc: "정렬이 싼 경로를 위해 탐색 비용이 살짝 비싼 인덱스를 고르기도 — isOrdered 필드의 역할" },
  ], { rowH: 1.2 });
  band(p, s, "그래서 EXPLAIN QUERY PLAN을 읽을 줄 알아야 한다 — 48장부터가 그 훈련", { y: 5.55 });
  s.addNotes("결과는 항상 옳고 성능만 느려짐(7장) 재확인. STAT4가 상관 문제 완화.");
}

// ---------- S47 stat1 직접 보기 팁
{
  const s = p.addSlide();
  frame(p, s, { block: "통계 · ANALYZE", type: "T2", title: "stat1 직접 보기 — 시연 예고", n: 53, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.5, size: 13,
    lines: [
      "sqlite> ANALYZE;",
      "sqlite> SELECT * FROM sqlite_stat1;",
      "t|idx|10000 1000",
    ],
  });
  card(p, s, { x: MAR, y: 3.6, w: 6.0, h: 1.6, fill: C.tint, title: "읽는 법 10초", body: "첫 수 = 규모 · 둘째 수 = 첫 칸 선택도\n(값당 몇 행인지)", tY: 3.8, ts: 14.5 });
  card(p, s, { x: 6.8, y: 3.6, w: 6.03, h: 1.6, fill: C.tint2, title: "주의", body: "읽기 전용 테이블 — 직접 UPDATE로 실험도 가능\n(플래너가 곧 반영)", tY: 3.8, ts: 14.5 });
  band(p, s, "내 DB의 stat1을 열어보는 것만으로 플래너가 무엇을 아는지 보인다 — 시연 ③에서 확인", { y: 5.6 });
  s.addNotes("shell에서 바로 재현 가능. stat1 수정 실험은 심화 과제로 언급.");
}

// ---------- D6 섹션: EQP로 읽는 결정 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "EQP로 읽는 결정", bridge: "재료까지 확보했다", q: "플래너의 결정을 밖에서 어떻게 보나?", n: 54, total: T, weekLabel: WK });
}

// ---------- S48 EXPLAIN QUERY PLAN 입문
{
  const s = p.addSlide();
  frame(p, s, { block: "EQP 실습", type: "T2", title: "EXPLAIN QUERY PLAN 입문 — 요약 계획만", n: 55, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.1, size: 12.5,
    lines: [
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE b='x';",
      "QUERY PLAN",
      "`--SEARCH t USING COVERING INDEX idx (b=?)",
      "",
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE a=2;",
      "QUERY PLAN",
      "`--SEARCH t USING INTEGER PRIMARY KEY (rowid=?)",
    ],
  });
  card(p, s, { x: MAR, y: 4.1, w: 6.0, h: 1.5, fill: C.tint, title: "EXPLAIN (7주)", body: "opcode 전체 — 기계의 눈\naddr/p1/p2/p3/p4까지", tY: 4.3, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.1, w: 6.03, h: 1.5, fill: C.tint, title: "EXPLAIN QUERY PLAN", body: "사람의 눈 — 테이블당 한 줄\n\"어떻게 훑을지\"만", tY: 4.3, ts: 14.5 });
  band(p, s, "EQP의 한 줄이 OP_Explain 하나와 대응 (50장) — 실측 출력 그대로", { y: 5.75 });
  s.addNotes("EQP 출력은 OP_Explain의 p4 텍스트 — 36장 연결. 두 쿼리 모두 오늘 실측.");
}

// ---------- S49 EQP 키워드 사전 표
{
  const s = p.addSlide();
  frame(p, s, { block: "EQP 실습", type: "T2", title: "EQP 키워드 사전 — 4가지 문장", n: 56, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["키워드", "뜻", "오늘 실측 예"],
    colW: [4.6, 4.03, 3.7],
    rows: [
      ["SCAN 테이블", "전체를 순서대로 전부", "SCAN t (인덱스 없을 때)"],
      ["SEARCH … USING INDEX", "인덱스 탐색 + 테이블 참조", "SEARCH t2 USING INDEX idx2 (b=?)"],
      ["SEARCH … USING COVERING INDEX", "인덱스만으로 완결 (테이블 미개방)", "SEARCH t USING COVERING INDEX idx (b=?)"],
      ["SEARCH … USING INTEGER PRIMARY KEY", "rowid 직접 탐색 (최대 1행)", "SEARCH t USING INTEGER PRIMARY KEY (rowid=?)"],
    ],
    rowH: 0.72, fs: 12,
    hlRow: 2,
  });
  band(p, s, "SCAN이 나오면 '왜 인덱스를 안 썼지?'가 첫 질문 — 다음 장에서 문자열의 출처까지", { y: 5.6 });
  s.addNotes("4키워드 전부 오늘 실측 인용. SCAN ~COVERING INDEX~ 처럼 괄호 안 컬럼 목록이 nEq 표시.");
}

// ---------- S50 sqlite3WhereExplainOneScan
{
  const s = p.addSlide();
  frame(p, s, { block: "EQP 실습", type: "T3", title: "sqlite3WhereExplainOneScan — 문자열이 만들어지는 곳", n: 57, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.75, size: 12.5,
    header: "src/wherecode.c : sqlite3WhereExplainOneScan · v3.54.1",
    lines: [
      "int sqlite3WhereExplainOneScan(",
      "  Parse *pParse, SrcList *pTabList,",
      "  WhereLevel *pLevel, u16 wctrlFlags",
      "){",
      "  ...",
      "  ret = sqlite3VdbeAddOp3(",
      "      v, OP_Explain, addr,",
      "      pParse->addrExplain,",
      "      pLevel->pWLoop->rRun);",
      "  sqlite3WhereAddExplainText(pParse, addr,",
      "              pTabList, pLevel, wctrlFlags);",
      "}",
    ],
    hl: [5, 8],
    note: "OP_Explain 하나 = EQP 한 줄 — p3에 rRun, p4에 \"SEARCH t USING …\" 문자열",
  });
  band(p, s, "EQP는 후처리가 아니라 코드 생성의 일부 — 계획이 문자열로 새겨질 뿐", { y: 5.05 });
  s.addNotes("AddExplainText가 SCAN/SEARCH/USING … 문장을 조립 — wherecode.c 실측.");
}

// ---------- S51 EQP 읽기 실습
{
  const s = p.addSlide();
  frame(p, s, { block: "EQP 실습", type: "T2", title: "EQP 읽기 실습 — 예시 2쿼리, 각각 어느 판인가", n: 58, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.9, size: 12.5,
    lines: [
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE b='x';",
      "`--SEARCH t USING COVERING INDEX idx (b=?)",
      "",
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE a=2;",
      "`--SEARCH t USING INTEGER PRIMARY KEY (rowid=?)",
      "",
      "-- 둘 다 'x' 자리가 ? — 바인딩 값과 무관하게 같은 계획",
    ],
  });
  rows3(p, s, [
    { lead: "b='x'의 판정", desc: "필요 컬럼이 b뿐 → 인덱스 안에 다 있음 → COVERING 판정" },
    { lead: "a=2의 판정", desc: "rowid 등식 → INTEGER PRIMARY KEY 탐색, 최대 1행" },
  ], { y: 3.95, rowH: 0.95 });
  band(p, s, "한 줄만 읽어도 '루프가 몇 개, 어떤 순서, 무엇으로 훑는지'가 보인다", { y: 6.0 });
  s.addNotes("(b=?) 물음표 표기는 파라미터 바인딩과 동일 문법 — 값이 아니라 계획만 표현.");
}

// ---------- S52 USING INTEGER PRIMARY KEY 판
{
  const s = p.addSlide();
  frame(p, s, { block: "EQP 실습", type: "T2", title: "USING INTEGER PRIMARY KEY 판 — a=2의 EQP", n: 59, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.5, size: 12,
    header: "실측 · EXPLAIN SELECT b FROM t WHERE a=2 (idx 있고 난 뒤에도 동일) · v3.54.1",
    lines: [
      "1  OpenRead    0   2  0   2      root=2; t",
      "2  Explain     2   0  33   SEARCH t USING INTEGER PRIMARY KEY (rowid=?)",
      "3  Integer     2   1  0          r[1]=2",
      "4  SeekRowid   0   7  1          intkey=r[1]",
      "5  Column      0   1  2          r[2]=b",
      "6  ResultRow   2   1  0          출력",
    ],
    hl: [3, 4],
    note: "SeekRowid 한 방 — 루프조차 없다 (WHERE_ONEROW). Explain p3=33 == whereShortCut의 고정 비용",
  });
  card(p, s, { x: MAR, y: 4.6, w: 6.0, h: 1.4, fill: C.tint, title: "왜 인덱스 idx를 안 쓰나", body: "idx(b)는 b용 — a(rowid) 탐색에 쓸 이유가 없다", tY: 4.8, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.6, w: 6.03, h: 1.4, fill: C.tint2, title: "ANALYZE와 무관", body: "rowid 등식 비용은 통계 없이도 상수 10 (TUNING)", tY: 4.8, ts: 14.5 });
  s.addNotes("31장 whereShortCut과 짝 — 실측 33이 곧 LogEst(10). idx 생성 후에도 계획 불변 확인.");
}

// ---------- S53 USING COVERING INDEX 판
{
  const s = p.addSlide();
  frame(p, s, { block: "EQP 실습", type: "T2", title: "USING COVERING INDEX 판 — 테이블을 안 열어도 될 때", n: 60, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.3, size: 12.5,
    header: "src/where.c : whereShortCut 내 판정부 (동일 조건 사용) · v3.54.1",
    lines: [
      "if( pIdx->isCovering",
      " || (pItem->colUsed & pIdx->colNotIdxed)==0 ){",
      "  pLoop->wsFlags |= WHERE_IDX_ONLY;",
      "}",
    ],
    hl: [1],
    note: "쿼리가 쓰는 컬럼 비트(colUsed)가 인덱스 밖 컬럼(colNotIdxed)과 겹치지 않으면 커버링",
  });
  card(p, s, { x: MAR, y: 4.65, w: 6.0, h: 1.5, fill: C.tint, title: "t(a INTEGER PK, b TEXT) + idx(b)", body: "SELECT b → b는 idx에, a(=rowid)는 idx에 내장\n→ 항상 커버링", tY: 4.85, ts: 14 });
  card(p, s, { x: 6.8, y: 4.65, w: 6.03, h: 1.5, fill: C.tint2, title: "t2(a, b, c) + idx2(b)라면", body: "SELECT * → c가 idx 밖 → 커버링 아님\n→ DeferredSeek로 테이블 참조 (실측)", tY: 4.85, ts: 14 });
  s.addNotes("판정 코드는 where.c 6422-6425행 실측. t의 idx가 항상 커버링인 이유를 구조로 설명.");
}

// ---------- S54 시연 안내
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 — 같은 쿼리, 3단계 EQP 변화", n: 61, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: SELECT b FROM t WHERE b='x' 를 ① 인덱스 없이 ② CREATE INDEX 후 ③ ANALYZE 후 — 세 번 실행하고 EQP가 바뀌는 걸 눈으로", tY: 1.95, ts: 15.5 });
  card(p, s, { x: MAR, y: 2.95, w: 6.0, h: 1.75, fill: C.tint2, title: "준비", body: "upstream/build/sqlite3 :memory:\nweek09.sh — CREATE·INSERT·INDEX·ANALYZE·EQP 연속", tY: 3.15, ts: 14.5 });
  card(p, s, { x: 6.8, y: 2.95, w: 6.03, h: 1.75, fill: C.tint2, title: "관찰 포인트", body: "SCAN → SEARCH…COVERING 변화\nANALYZE 후 stat1 등장과 비용 변화 (56→115)", tY: 3.15, ts: 14.5 });
  band(p, s, "돌아와서 할 질문: \"플래너의 결정이 곧 EXPLAIN이라는 걸 무엇으로 확인했나?\"", { y: 5.05 });
  s.addNotes("시연 데이터는 슬라이드 실측과 동일 구성(10,000행, b 10종) — 결과가 같아야 정상.");
}

// ---------- S55 시연 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ① — 인덱스 없을 때: SCAN t", n: 62, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.7, size: 12.5,
    lines: [
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE b='x';",
      "QUERY PLAN",
      "`--SCAN t",
    ],
  });
  rows3(p, s, [
    { lead: "읽는 법", desc: "SCAN = 전부 훑음 — WHERE가 탐색에 안 쓰였다는 뜻 (b엔 인덱스가 없으니 당연)" },
    { lead: "비용 확인", desc: "EXPLAIN의 Explain p3 = 216 — 기본 행수 2^20(200) + 스캔 상수 16" },
  ], { y: 3.75, rowH: 1.0 });
  band(p, s, "\"a=2는 왜 SCAN이 아닐까?\" — 자연스럽게 다음 단계 동기", { y: 5.9 });
  s.addNotes("실측 출력 그대로. 216의 의미는 41/44장에서 이미 학습.");
}

// ---------- S56 시연 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ② — CREATE INDEX 후: SEARCH USING COVERING INDEX", n: 63, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.9, size: 12.5,
    lines: [
      "sqlite> CREATE INDEX idx ON t(b);",
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE b='x';",
      "QUERY PLAN",
      "`--SEARCH t USING COVERING INDEX idx (b=?)",
    ],
  });
  rows3(p, s, [
    { lead: "무엇이 바뀌었나", desc: "SCAN → SEARCH — 후보에 idx(b)가 생겨 비교에서 이겼다 (56 < 216)" },
    { lead: "(b=?)의 뜻", desc: "인덱스 첫 칸 b가 등식으로 고정 — WhereLoop.u.btree.nEq = 1" },
  ], { y: 3.9, rowH: 1.0 });
  band(p, s, "DDL 한 줄이 계획을 바꾼다 — 스키마가 곧 플래너의 선택지", { y: 6.0 });
  s.addNotes("실측 그대로. 커버링 판정 이유는 53장에서 이미 학습.");
}

// ---------- S57 시연 ③
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ③ — ANALYZE 후: 통계 반영 확인", n: 64, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.15, size: 12.5,
    lines: [
      "sqlite> ANALYZE;",
      "sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE b='x';",
      "QUERY PLAN",
      "`--SEARCH t USING COVERING INDEX idx (b=?)   -- 계획 동일",
      "sqlite> SELECT * FROM sqlite_stat1;",
      "t|idx|10000 1000",
    ],
  });
  rows3(p, s, [
    { lead: "EQP 문장은 그대로", desc: "승자가 안 바뀜 — 115 < 148이므로 커버링 유지 (24장 표)" },
    { lead: "달라진 것은 숫자", desc: "Explain p3: 56 → 115 — 실제 선택도(값당 1,000행)가 반영된 비용" },
  ], { y: 4.15, rowH: 0.95 });
  band(p, s, "계획 텍스트만 보면 변화가 없다 — 비용까지 봐야 통계의 효과가 보인다", { y: 6.1 });
  s.addNotes("\"ANALYZE 했는데 왜 EQP가 안 바뀌지?\"라는 오해를 푸는 장 — p3로 증명.");
}

// ---------- S58 시연 ④
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ④ — .eqp full: opcode까지 변한다", n: 65, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 3.3, size: 11.5,
    lines: [
      "sqlite> .eqp full",
      "sqlite> SELECT b FROM t WHERE b='x';",
      "QUERY PLAN",
      "`--SEARCH t USING COVERING INDEX idx (b=?)",
      "addr  opcode        p1  p2  p3",
      "----  ------------  --  --  ---",
      "0     Init          0  10   0",
      "1     OpenRead      1  25   0    root=25; idx",
      "2     Explain       2   0  115    SEARCH t USING ...",
      "3     String8       0   1   0    r[1]='x'",
      "4     SeekGE        1   9   1    key=r[1]",
      "5     IdxGT         1   9   1    key=r[1]",
    ],
  });
  band(p, s, "계획(한 줄)과 기계(opcode)가 한 화면에 — 7주 EXPLAIN과 9주 플래너가 여기서 만난다", { y: 5.25 });
  s.addNotes(".eqp full 실측 출력 발죽. p3=115까지 그대로 보이는 것이 포인트.");
}

// ---------- S59 회수
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 회수", type: "T6", title: "돌아와서 — 플래너의 결정이 곧 EXPLAIN", n: 66, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 12.33, h: 1.2, fill: C.tint, title: "질문: EQP 문장·Explain p3·SeekGE — 셋 중 플래너가 직접 만든 것은 무엇 무엇인가?", tY: 2.0, ts: 16.5 });
  rows3(p, s, [
    { lead: "EQP 문장", desc: "플래너 산출물의 요약 번역 — wherecode.c가 문자열로 (50장)" },
    { lead: "Explain p3 = rRun", desc: "플래너가 계산한 비용 그 자체 — 후보 비용과 손계산이 일치했다 (41장)" },
    { lead: "SeekGE", desc: "비용이 아니라 명령 — 선정된 WhereLoop를 코드로 찍은 결과 (36장)" },
  ], { y: 3.3, rowH: 1.0 });
  band(p, s, "셋 전부 플래너의 산출물 — EXPLAIN은 플래너의 속마음을 읽는 창", { y: 6.45 });
  s.addNotes("정답: 셋 다. 60장 핵심 3문장으로 이어진다.");
}

// ---------- S60 핵심 3문장
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 67, total: T, weekLabel: WK });
  const stmts = [
    ["후보를 만든다", "whereLoopAddAll — 테이블×인덱스×제약마다 WhereLoop (b='x'는 3종)"],
    ["LogEst로 가린다", "10·log₂ 정수로 비용·행수 비교 — wherePathSolver가 최소 경로 선정"],
    ["결정 = OP 배열", "선정된 루프가 SeekGE/SeekRowid로 코드화 — EQP 문장과 p3에 새겨짐"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 11장 기준 그림의 순서 그대로.");
}

// ---------- S61 다음 주 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 커서가 열고 닫는 그 것의 정체", n: 68, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "OP_OpenRead의 p2=25", desc: "인덱스 idx의 '루트 페이지' — 오늘 남긴 질문의 답이 B-Tree에 있다" },
    { lead: "10주: B-Tree와 파일 포맷", desc: "SeekGE가 딛는 페이지의 구조 — 고정 크기 페이지·셀·내부/리프 노드" },
    { lead: "교재", desc: "fileformat2.html + btreeInt.h — 문서와 코드가 짝을 이룬다" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.25, w: 12.33, h: 1.0, fill: C.accentSoft, title: "오늘 넘긴 것: OP_OpenRead / SeekGE가 찾아가는 곳 — 다음 주 그 파일을 hexdump로 연다", tY: 5.5, ts: 14.5 });
  s.addNotes("2장 roadmap의 '넘길 것' 회수 — 다음 주 예고와 정확히 대응.");
}

// ---------- S62 읽어볼 것
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 69, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "where.c : sqlite3WhereBegin 주석", desc: "6838행부터의 머리 주석 + 호출부 7089행(whereShortCut 조건) — 오늘 발죽의 원문" },
    { lead: "whereInt.h", desc: "다섯 구조체의 주석 전문 — 특히 WherePath의 그래프 비유(199~211행)" },
    { lead: "sqliteInt.h : LogEst 절", desc: "911~936행 — 예시 표를 손으로 검산해 보기" },
  ], { rowH: 1.15 });
  band(p, s, "세 독 모두 '함수·구조체 이름으로 찾아가기' 훈련 — 라인 번호가 아니라 이름으로", { y: 5.6 });
  s.addNotes("발죽 헤더(파일:함수) 재방문 원칙 유지.");
}

// ---------- S63 정독 과제
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — 내 쿼리 3개의 EQP 읽어오기", n: 70, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 12.33, h: 1.1, fill: C.tint, title: "과제: 내가 자주 쓰는 SELECT 3개에 EXPLAIN QUERY PLAN을 붙여 해석해 오기", tY: 2.05, ts: 16 });
  rows3(p, s, [
    { lead: "체크리스트 ①", desc: "SCAN이면 — 왜 인덱스 후보가 없거나 졌는지 (후보·비용 관점)" },
    { lead: "체크리스트 ②", desc: "SEARCH면 — (컬럼=?)의 칸 수와 nEq 대응, COVERING 여부" },
    { lead: "체크리스트 ③", desc: "심화 — EXPLAIN으로 Explain p3(rRun)까지 읽고 ANALYZE 전후 비교" },
  ], { y: 3.25, rowH: 0.95 });
  band(p, s, "다음 주 도입부에서 2~3명 발표 — 내 쿼리가 곧 10주 B-Tree의 예제가 된다", { y: 6.2 });
  s.addNotes("과제 산출물이 다음 주 예제 풀 — 강의 연결 장치.");
}

// ---------- S64 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "계획은 비용에서 나온다", n: 71, total: T, weekLabel: WK });
  s.addText("질의: 오늘 가장 놀란 숫자는?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 216 → 56 — 인덱스 한 줄의 비용 효과\n· LogEstAdd(43,49) = 56 — 손계산과 기계의 일치\n· stat1 한 행이 플래너의 식량", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: B-Tree와 파일 포맷", { x: MAR, y: 4.3, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("hexdump의 시간이 온다", { x: MAR, y: 4.72, w: 9, h: 0.38, fontFace: F, fontSize: 13.5, color: C.primMid, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("9 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("10주 표지 예고 — hexdump. 오늘의 숫자 투표로 마감.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week09_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 64 slides"));
