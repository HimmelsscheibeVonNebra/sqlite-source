// week07_sqlite_3.54.1.pptx — 7주: VDBE: 바이트코드 가상머신 (70장)
// 발췌·EXPLAIN·숫자는 전부 version-3.54.1 실측 (upstream/ 트리 + build/sqlite3 EXPLAIN COMMENTS 빌드)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "7주 — VDBE: 바이트코드 가상머신";
const T = 76, WK = "7주/15";
const VD = LAYERS[4]; // ⑤ VDBE 계층
const VDC = VD.c;     // C99A0A
const VTX = "241D04", VTX2 = "4A3B0A", VTX3 = "3E3208"; // VDBE색 위 글자

// 실측 EXPLAIN (build/sqlite3 :memory: · EXPLAIN COMMENTS 빌드)
const EXPLAIN_Q = [
  "addr  opcode         p1    p2    p3             comment",
  "0     Init           0     8     0              Start at 8",
  "1     OpenRead       0     2     0              root=2 iDb=0; t",
  "2     Explain        2     0     33             SEARCH t USING INTEGER…",
  "3     Integer        2     1     0              r[1]=2",
  "4     SeekRowid      0     7     1              intkey=r[1]",
  "5     Column         0     1     2              r[2]= cursor 0 column 1",
  "6     ResultRow      2     1     0              output=r[2]",
  "7     Halt           0     0     0",
  "8     Transaction    0     0     1              usesStmtJournal=0",
  "9     Goto           0     1     0",
];
const EXPLAIN_S = [
  "addr  opcode         p1    p2    p3             comment",
  "0     Init           0     8     0              Start at 8",
  "1     OpenRead       0     2     0              root=2 iDb=0; t",
  "2     Explain        2     0     216            SCAN t",
  "3     Rewind         0     7     0",
  "4       Column       0     1     1              r[1]= cursor 0 column 1",
  "5       ResultRow    1     1     0              output=r[1]",
  "6     Next           0     4     0",
  "7     Halt           0     0     0",
  "8     Transaction    0     0     1              usesStmtJournal=0",
  "9     Goto           0     1     0",
];

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, type: "T1", n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("7주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("VDBE —\n바이트코드 가상머신", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("VDBE는 레지스터 기반 가상머신이고 sqlite3VdbeExec은 \"명령어 하나 = case 하나\"인 큰 switch다 — 커서는 B-Tree로 내려가는 유일한 문", { x: MAR, y: 4.45, w: 11.6, h: 0.65, fontFace: F, fontSize: 16, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 코드 생성 — EXPLAIN 8개 확정판 · 오늘 계층: ⑤ VDBE (vdbe.c · vdbeaux.c · vdbemem.c)", { x: MAR, y: 5.12, w: 10.5, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("3주 EXPLAIN 표가 오늘의 교재 — 매 장마다 그 표의 줄과 vdbe.c case를 1:1로 잇는 게 이번 주 전체 설계.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 명령어를 실행하는 주", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 7, {
    note: "7/15주 · Ⅱ 위→아래로(4/5) · ⑤ VDBE ● — 3주의 EXPLAIN 표가 오늘의 교재, 매 case마다 대응",
    agenda: ["동기·구조체", "실행 루프", "opcode 9종", "재진입·column", "스캔·reset", "시연", "정리·보충"],
    inherit: "지난주가 넘겨준 것: EXPLAIN 8개 확정판 (6주 49장) · 이번 주가 넘길 것: opcode↔case 완전 대응판 (8주·15주 재사용)",
  });
  s.addNotes("지난주 EXPLAIN 확정판이 오늘 교재. 7주 칩 주황색. 완전 대응판(30장)이 8·15주에 재사용되는 기준 그림.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "prepare가 남긴 10개의 명령 — 거대한 switch가 한 줄씩 실행하는 곳", beats: [["왜 VM","prepare 1번, step N번의 구조적 이득"],["Vdbe 해부","aOp·aMem·apCsr·pc — 레지스터 머신"],["opcode 9종","Init에서 Goto까지, case=한 줄"],["재진입","ResultRow → SQLITE_ROW → 다시 step"],["전환점","'위→아래' 끝 — 다음 주 첫 변경"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 왜 바이트코드인가 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 5, title: '왜 바이트코드인가', bridge: 'EXPLAIN 10줄의 출처를 다 안다', q: '굳이 VM을 두어야 하는 이유는?', n: 4, total: T, weekLabel: WK });
}

// ---------- S3 왜 바이트코드인가
{
  const s = p.addSlide();
  frame(p, s, { block: "동기", type: "T2", title: "왜 트리를 버리고 명령어 배열인가", n: 5, total: T, weekLabel: WK });
  s.addText("실행기가\n트리를 모른다.", { x: MAR, y: 1.85, w: 4.6, h: 2.0, fontFace: F, fontSize: 38, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  s.addText("Select 트리(5주)는 코드 생성(6주)까지만 필요 —\n실행기는 명령어 배열만 보고 달린다", { x: MAR + 0.05, y: 3.95, w: 4.6, h: 0.8, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "순차 실행 — 페치가 곧 해석", desc: "aOp[pc] 하나 꺼내 switch — 트리 보행의 재귀·스택 관리 비용이 없다" },
    { lead: "직렬화 가능 — 프로그램이 데이터", desc: "명령어 배열은 그대로 저장·검사(EXPLAIN)·재실행 가능한 데이터다" },
    { lead: "계층 경계가 선명", desc: "6주 CodeGen이 쓰기만 하고 7주 VDBE는 읽기만 한다 — 단방향 원칙(2주)의 실례" },
  ], { x: 5.5, y: 1.8, w: 7.3, rowH: 1.35 });
  band(p, s, "\"컴파일\"과 \"실행\"의 분리 — SQLite가 데이터베이스인데 동시기 컴파일러처럼 생긴 이유", { y: 6.1 });
  s.addNotes("핵심 메시지 첫 문장의 근거. EXPLAIN이 가능한 것 자체가 직렬화 가능성의 증거.");
}

// ---------- S4 prepare 1번, step N번
{
  const s = p.addSlide();
  frame(p, s, { block: "동기", type: "T2", title: "prepare 1번, step N번 — 실행기 분리의 배당", n: 6, total: T, weekLabel: WK });
  const flow = [["prepare_v2", "컴파일 1회", C.tint], ["bind_*", "값 교체", C.tint2], ["step", "한 행", VDC], ["column_*", "읽기", VDC], ["step", "다음 행", VDC], ["…", "", C.tint2]];
  const bw = 1.9, gap2 = 0.16, y0 = 2.0;
  flow.forEach((f2, i) => {
    const x = MAR + i * (bw + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: 1.0, rectRadius: 0.08, fill: { color: f2[2] }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.06, y: y0 + 0.16, w: bw - 0.12, h: 0.4, align: "center", fontFace: MONO, fontSize: 12.5, bold: true, color: f2[2] === VDC ? VTX : C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.06, y: y0 + 0.58, w: bw - 0.12, h: 0.32, align: "center", fontFace: F, fontSize: 11, color: f2[2] === VDC ? VTX2 : C.muted, margin: 0 });
    if (i < 5) arrow(p, s, x + bw + 0.01, y0 + 0.5, x + bw + gap2 - 0.01, y0 + 0.5, { width: 1.75 });
  });
  s.addShape(p.shapes.LINE, { x: MAR + 2 * (bw + gap2) + bw / 2, y: y0 - 0.34, w: 3 * (bw + gap2), h: 0, line: { color: C.accent, width: 2, beginArrowType: "triangle", endArrowType: "triangle", dashType: "dash" } });
  s.addText("step ↔ column 반복 — 재컴파일 없음", { x: 6.4, y: y0 - 0.66, w: 6.2, h: 0.3, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  rows3(p, s, [
    { lead: "재실행이 싸다", desc: "트리 재생성·이름 해석·코드 생성 전부 생략 — bind 값만 바꿔 step (2주 10장 회상)" },
    { lead: "코루틴성 구조 예고", desc: "step이 SQLITE_ROW를 반환하고 같은 pc로 복귀 — 31~32장에서 그림으로" },
  ], { y: 3.55, rowH: 1.1 });
  band(p, s, "prepared statement의 경제학 — 비싼 일은 1번, 싼 일은 N번", { y: 5.95 });
  s.addNotes("2주 bind 장의 회수이자 31장의 복선. 실행 위치 기억 = Vdbe.pc 저장이 핵심 장치.");
}

// ---------- S5 레지스터 vs 스택 머신
{
  const s = p.addSlide();
  frame(p, s, { block: "동기", type: "T2", title: "레지스터 머신 vs 스택 머신 — VDBE의 선택", n: 7, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["구분", "스택 머신", "레지스터 머신 (VDBE)"],
    colW: [2.9, 4.6, 4.83],
    rows: [
      ["피연산자 지정", "암묵 — 스택 꼭대기", "명시 — r[P1]·r[P2] 번호"],
      ["명령어 수", "많다 (push/pop 반복)", "적다 — 한 명령어가 인자 3개"],
      ["값 재사용", "어렵다 (다시 push)", "레지스터 번호로 자유롭게"],
      ["최적화", "스택 순서 제약", "레지스터 배정이 곧 최적화"],
      ["대표 사례", "JVM · CPython · wasm", "SQLite VDBE · Lua 5 · Dalvik"],
    ],
    rowH: 0.62, fs: 12.5, hlRow: 4,
  });
  band(p, s, "EXPLAIN의 r[1]·r[2]가 곧 레지스터 번호 — 6주 AddOp3의 p1~p3가 이 번호를 정했다", { y: 6.15 });
  s.addNotes("비교 표. p1~p3가 레지스터/커서 번호인 이유를 뒤 장들이 채움.");
}

// ---------- S6 다른 가상머신과의 비교
{
  const s = p.addSlide();
  frame(p, s, { block: "동기", type: "T2", title: "같은 문제, 비슷한 답 — JVM · Lua VM · VDBE", n: 8, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["가상머신", "방식", "공통점"],
    colW: [3.3, 2.9, 6.13],
    rows: [
      ["JVM (Java)", "스택 머신", "컴파일/실행 분리 · bytecode 검사기"],
      ["Lua 5 VM", "레지스터 머신", "명령어 수 절감 — VDBE와 같은 선택"],
      ["SQLite VDBE", "레지스터 머신", "aOp[] 프로그램 + aMem[] 레지스터 + 커서"],
      ["CPython 3.11+", "스택 (+적응형)", "dis 모듈 = EXPLAIN 포지션"],
    ],
    rowH: 0.6, fs: 12.5, hlRow: 2,
  });
  band(p, s, "\"SQL을 컴파일해 가상머신으로 실행\" — SQLite가 내린 설계는 업계 표준 해법 (일반화는 15주)", { y: 6.15 });
  s.addNotes("참고 슬라이드 — 심화는 15주. Lua의 레지스터 전환 논문(Pereira·Levy) 언급.");
}

// ---------- S7 커서 추상화
{
  const s = p.addSlide();
  frame(p, s, { block: "동기", type: "T2", title: "커서 — VDBE에서 B-Tree로 가는 유일한 문", n: 9, total: T, weekLabel: WK });
  const bx = 0.9, bw = 3.1;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: 2.0, w: bw, h: 1.05, rectRadius: 0.08, fill: { color: VDC }, shadow: shadow() });
  s.addText("⑤ VDBE", { x: bx, y: 2.0, w: bw, h: 1.05, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: VTX, margin: 0 });
  arrow(p, s, bx + bw + 0.02, 2.52, bx + bw + 1.28, 2.52, { width: 2.5 });
  s.addText("apCsr[]", { x: bx + bw + 0.1, y: 2.16, w: 1.2, h: 0.3, align: "center", fontFace: MONO, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx + bw + 1.35, y: 2.0, w: bw, h: 1.05, rectRadius: 0.08, fill: { color: LAYERS[5].c }, shadow: shadow() });
  s.addText("⑥ B-Tree", { x: bx + bw + 1.35, y: 2.0, w: bw, h: 1.05, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  rows3(p, s, [
    { lead: "모든 데이터 접근은 커서 경유", desc: "테이블 읽기·인덱스 탐색·정렬 — OP_* 는 커서 번호로 B-Tree를 부른다" },
    { lead: "커서 = 테이블 핸들 + 현재 위치", desc: "VdbeCursor 하나가 \"어느 테이블의 어느 행\"인지 들고 있다 (15장)" },
    { lead: "아래 계층 교체에도 문은 그대로", desc: "VFS를 갈아끼워도(12주) VDBE가 다시 컴파일될 이유가 없다" },
  ], { y: 3.4, rowH: 1.0 });
  band(p, s, "EXPLAIN의 p1=0 (SeekRowid 0 7 1) — 커서 0번이 곧 이 문의 번호표", { y: 6.35 });
  s.addNotes("핵심 메시지 세 번째 문장. 16장에서 apCsr 배열 그림, 10주에서 BtCursor 내부.");
}

// ---------- S8 opcode 수 감각
{
  const s = p.addSlide();
  frame(p, s, { block: "동기", type: "T2", title: "opcode 수 감각 — 191개, 그러나 자주 쓰는 건 20개", n: 10, total: T, weekLabel: WK });
  s.addText("191", { x: MAR, y: 1.75, w: 5.0, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("개 — OP_ 상수 전체 (build/opcodes.h 실측)", { x: MAR + 0.05, y: 3.1, w: 5.2, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  s.addText("vdbe.c의 case OP_ 줄은 198개 — 일부 명령어가 case를 공유한다", { x: MAR + 0.05, y: 3.5, w: 5.2, h: 0.6, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "오늘 9개면 예시 쿼리 전체", desc: "Init·Transaction·OpenRead·Integer·SeekRowid·Column·ResultRow·Halt·Goto — EXPLAIN 10줄의 전부" },
    { lead: "20개 미만이 상용", desc: "나머지는 인덱스·트리거·vtab·윈도우 같은 특수 경로 (각 주차에)" },
    { lead: "번호는 빌드할 때 결정", desc: "mkopcodeh.tcl이 순서를 매긴다 — 상수 값에 의존하면 안 된다 (18장)" },
  ], { x: 5.9, y: 1.8, w: 6.9, rowH: 1.35 });
  band(p, s, "전체를 외우는 게 아니라 추적에 필요한 최소 집합을 아는 것 — 필드 5개 규칙의 opcode판", { y: 6.15 });
  s.addNotes("191/198 실측: opcodes.h의 #define OP_ 수 / vdbe.c의 case OP_ 줄 수. 61장 카드 20장과 연결.");
}

// ---------- D2 섹션: Vdbe 해부 — 명령어·메모리·커서 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 5, title: 'Vdbe 해부 — 명령어·메모리·커서', bridge: 'VM의 존재 이유를 인정했다', q: '실행기의 상태는 무엇으로 보관되나?', n: 11, total: T, weekLabel: WK });
}

// ---------- S9 Vdbe 구조체 전체 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T4", title: "struct Vdbe 전체 그림 — vm 하나의 4가지 (기준 그림)", n: 12, total: T, weekLabel: WK });
  // 외곽 Vdbe 박스 (내부 배열들만)
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 1.55, w: 5.9, h: 4.35, rectRadius: 0.1, fill: { color: C.tint2 }, line: { color: VDC, width: 2 } });
  s.addText("struct Vdbe  (vdbeInt.h:458)", { x: 1.0, y: 1.68, w: 3.6, h: 0.34, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  s.addText("pc = 5", { x: 4.7, y: 1.68, w: 1.6, h: 0.34, align: "right", fontFace: MONO, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  // aOp 배열 (7칸, 2줄 라벨)
  s.addText("aOp[] — 프로그램 (VdbeOp 배열)", { x: 1.0, y: 2.1, w: 4.5, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  const ops = [["0", "Init"], ["1", "OpenRead"], ["2", "Explain"], ["3", "Integer"], ["4", "SeekRowid"], ["5", "Column"], ["6", "ResultRow"]];
  ops.forEach((o, i) => {
    const x = 1.0 + i * 0.78;
    const cur = i === 5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.46, w: 0.72, h: 0.66, rectRadius: 0.05, fill: { color: cur ? C.accent : C.bg }, line: { color: cur ? C.accent : C.line, width: cur ? 1.5 : 1 } });
    s.addText([
      { text: o[0], options: { color: cur ? C.white : C.muted, breakLine: true } },
      { text: o[1], options: { color: cur ? C.white : C.primDeep, bold: true } },
    ], { x, y: 2.46, w: 0.72, h: 0.66, align: "center", valign: "middle", fontFace: MONO, fontSize: 7.5, margin: 0 });
  });
  arrow(p, s, 1.0 + 5 * 0.78 + 0.36, 2.2, 1.0 + 5 * 0.78 + 0.36, 2.42, { color: C.accent, width: 2.5 });
  // aMem
  s.addText("aMem[] — 레지스터 (Mem 배열)", { x: 1.0, y: 3.32, w: 4.5, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  ["r[1] = 2", "r[2] = 'x'"].forEach((r, i) => {
    const x = 1.0 + i * 1.6;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.68, w: 1.5, h: 0.6, rectRadius: 0.05, fill: { color: C.bg }, line: { color: C.line, width: 1 } });
    s.addText(r, { x, y: 3.68, w: 1.5, h: 0.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, color: C.primDeep, margin: 0 });
  });
  s.addText("← 커서 0에서 뽑은 b값", { x: 4.25, y: 3.82, w: 2.1, h: 0.3, fontFace: F, fontSize: 10, color: C.accentText, margin: 0 });
  // apCsr
  s.addText("apCsr[] — 커서 슬롯", { x: 1.0, y: 4.5, w: 4.5, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.0, y: 4.86, w: 1.5, h: 0.6, rectRadius: 0.05, fill: { color: C.bg }, line: { color: C.line, width: 1 } });
  s.addText("csr[0] t", { x: 1.0, y: 4.86, w: 1.5, h: 0.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, color: C.primDeep, margin: 0 });
  arrow(p, s, 2.56, 5.16, 3.06, 5.16, { width: 2 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.12, y: 4.8, w: 2.6, h: 0.72, rectRadius: 0.06, fill: { color: LAYERS[5].c } });
  s.addText("⑥ BtCursor (root=2)", { x: 3.12, y: 4.8, w: 2.6, h: 0.72, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: C.white, margin: 0 });
  // 오른쪽 관계 카드
  card(p, s, { x: 7.0, y: 1.7, w: 5.83, h: 1.75, fill: C.tint, title: "읽는 방향", body: "pc → aOp[pc] → switch → 실행 →\np1~p3가 aMem[]·apCsr[] 슬롯을 가리킨다", tY: 1.9, ts: 15 });
  card(p, s, { x: 7.0, y: 3.6, w: 5.83, h: 1.75, fill: C.accentSoft, title: "예시 — pc=5 실행 순간", body: "Column 0 1 2 : 커서 0의 행에서 1번 열을\n뽑아 r[2]에 — 다음 ResultRow가 이 값을 출력", tY: 3.8, ts: 15 });
  card(p, s, { x: 7.0, y: 5.5, w: 5.83, h: 1.3, fill: C.tint2, title: "이 그림이 7주 전체의 지도", body: "10~17장이 네 요소를 하나씩 확대", tY: 5.7, ts: 15 });
  s.addText("aOp (코드) · aMem (데이터) · apCsr (아래 계층) · pc (위치) — vm의 4요소", { x: 0.7, y: 6.1, w: 6.0, h: 0.55, fontFace: F, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  s.addNotes("기준 그림 5호. 10·13·15장에서 각 배열 확대. pc=5는 Column 실행 직전 상태.");
}

// ---------- S10 aOp — VdbeOp 배열
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T3", title: "aOp[] — 명령어 배열의 실체", n: 13, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.6, size: 12,
    header: "src/vdbeInt.h : struct Vdbe (일부) · v3.54.1",
    lines: [
      "  Op *aOp;          /* Space to hold the VM's program */",
      "  int nOp;          /* Number of instructions */",
      "  int nOpAlloc;     /* Slots allocated for aOp[] */",
      "",
      "  /* 6주: sqlite3VdbeAddOp3가 이 배열에",
      "     한 칸씩 붙여 넣었다 */",
    ],
    hl: [0, 1],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "EXPLAIN addr = 배열 인덱스", body: "0 Init · 1 OpenRead … — EXPLAIN은\naOp[]를 줄마다 출력한 것", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.tint2, title: "p2 = 점프 목적지", body: "Goto 0 1 의 1, Next 0 4 의 4 —\n전부 aOp 인덱스", tY: 3.7, ts: 14.5 });
  rows3(p, s, [
    { lead: "쓰기(6주)와 읽기(7주)의 분담", desc: "AddOp3 → aOp[nOp++] · VdbeExec → aOp[pc] — 같은 배열, 반대 방향" },
  ], { y: 4.65, rowH: 0.9 });
  band(p, s, "\"프로그램이 자료구조\" — 실행기는 배열을 순회하기만 한다", { y: 5.75 });
  s.addNotes("6주 AddOp3와 정확히 맞물림. nOpAlloc은 재할당 없이 append하기 위한 여유분.");
}

// ---------- S11 VdbeOp 구조체
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T3", title: "struct VdbeOp — 명령어 한 줄의 해부", n: 14, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.4, size: 12,
    header: "src/vdbe.h : struct VdbeOp · v3.54.1",
    lines: [
      "struct VdbeOp {",
      "  u8 opcode;          /* What operation to perform */",
      "  signed char p4type; /* One of the P4_xxx constants */",
      "  u16 p5;             /* Fifth parameter (unsigned) */",
      "  int p1;             /* First operand */",
      "  int p2;             /* Second (often jump dest) */",
      "  int p3;             /* The third parameter */",
      "  union p4union { ... } p4;",
      "};",
    ],
    hl: [0, 1, 4, 5],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "opcode + 피연산자 5개", body: "EXPLAIN의 opcode·p1·p2·p3·p4·p5\n컬럼과 1:1", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.accentSoft, title: "p2의 이중생활", body: "점프 명령어(Goto·SeekRowid·Next)에서는\n목적지 주소 — OPFLG_JUMP 마킹", tY: 3.7, ts: 14.5 });
  band(p, s, "EXPLAIN 한 줄 = VdbeOp 한 개 — 6주가 만들고 7주가 소비하는 단위 (30장)", { y: 5.5 });
  s.addNotes("정의는 vdbe.h:55 (typedef Op는 vdbeInt.h:46) — 계획의 vdbeInt.h 가정을 교정한 위치.");
}

// ---------- S12 p4 union 종류 표
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T2", title: "p4 union — 명령어마다 다른 종류의 인자", n: 15, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["p4type", "p4의 타입", "쓰는 예"],
    colW: [3.1, 4.5, 4.73],
    rows: [
      ["P4_INT32 (-3)", "int i", "OpenRead의 컬럼 수"],
      ["P4_STATIC (-1)", "char *z (정적 문자열)", "Init의 trace 문자열"],
      ["P4_DYNAMIC (-7)", "char *z (해제 필요)", "OP_String8 등"],
      ["P4_KEYINFO (-9)", "KeyInfo *", "인덱스 커서의 정렬 규칙"],
      ["P4_FUNCDEF (-8)", "FuncDef *", "OP_Function의 대상 (8주)"],
      ["P4_TABLE (-5)", "Table *", "OP_OpenRead의 스키마"],
      ["P4_VTAB (-12)", "sqlite3_vtab *", "OP_VFilter (13주)"],
    ],
    rowH: 0.5, fs: 12,
  });
  band(p, s, "p1~p3는 int 3개로 고정, p4만 타입 가변 — \"고정 레이아웃 + 한 개의 구멍\"이라는 절충", { y: 6.3 });
  s.addNotes("P4_* 상수는 src/vdbe.h:137~156 실측. p4type이 메모리 해제 책임(P4_DYNAMIC)도 결정.");
}

// ---------- S13 Mem 구조체
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T3", title: "struct Mem — \"타입이 있는 슬롯\"", n: 16, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.3, size: 12,
    header: "src/vdbeInt.h : struct sqlite3_value (= Mem) · v3.54.1",
    lines: [
      "struct sqlite3_value {",
      "  union MemValue {",
      "    double r;    /* MEM_Real */",
      "    i64 i;       /* MEM_Int  */",
      "    ...",
      "  } u;",
      "  char *z;            /* String or BLOB value */",
      "  int n;              /* length */",
      "  u16 flags;          /* MEM_Null, MEM_Str, ... */",
      "  u8  enc;            /* UTF8 / UTF16BE / UTF16LE */",
      "  ...",
      "};",
    ],
    hl: [0, 6, 8],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "Mem = sqlite3_value", body: "typedef가 src/vdbe.h:33 — 내부 이름과\n공개 이름이 같은 대상", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.accentSoft, title: "값 + 현재 표현", body: "정수 2도 필요하면 '2'로 — 표현 캐시가\n형 변환(34장)을 싸게 만든다", tY: 3.7, ts: 14.5 });
  band(p, s, "C에는 variant 타입이 없다 — flags + union으로 직접 만든 것이 레지스터 한 칸", { y: 5.45 });
  s.addNotes("정의는 vdbeInt.h:232. 8주 sqlite3_value 인자가 바로 이 구조체.");
}

// ---------- S14 MEM_* flags 표
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T2", title: "MEM_* flags — 값의 종류를 가리는 비트", n: 17, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["플래그", "값", "의미"],
    colW: [2.9, 1.9, 7.53],
    rows: [
      ["MEM_Undefined", "0x0000", "정의 안 됨 — reset 직후"],
      ["MEM_Null", "0x0001", "NULL"],
      ["MEM_Str", "0x0002", "문자열 (z·n 사용)"],
      ["MEM_Int", "0x0004", "정수 (u.i 사용)"],
      ["MEM_Real", "0x0008", "실수 (u.r 사용)"],
      ["MEM_Blob", "0x0010", "BLOB"],
      ["MEM_IntReal", "0x0020", "정수 저장 + 실수형 문자열화"],
      ["MEM_TypeMask", "0x0dbf", "타입 비트만 추리는 마스크"],
    ],
    rowH: 0.48, fs: 12,
  });
  band(p, s, "3주 column_* 반환 타입이 갈리던 지점의 근원 — 기억 장치가 이 비트부터 (시연 ④에서 판독)", { y: 6.3 });
  s.addNotes("src/vdbeInt.h:309~334 실측. MEM_TypeMask 0x0dbf는 소유·편의 비트를 걷어내고 타입만 남긴다.");
}

// ---------- S15 VdbeCursor
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T3", title: "struct VdbeCursor — 테이블 핸들 + 현재 위치", n: 18, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.15, size: 11.5,
    header: "src/vdbeInt.h : struct VdbeCursor · v3.54.1 (앞부분)",
    lines: [
      "struct VdbeCursor {",
      "  u8 eCurType;         /* CURTYPE_BTREE/SORTER/… */",
      "  i8 iDb;              /* cursor database in aDb[] */",
      "  u8 nullRow;          /* row with no data */",
      "  u8 deferredMoveto;   /* BtreeMoveto() needed */",
      "  u8 isTable;          /* True for rowid tables */",
      "  ...",
      "  union {",
      "    BtCursor *pCursor;       /* CURTYPE_BTREE */",
      "    sqlite3_vtab_cursor *pVCur; /* CURTYPE_VTAB */",
      "    VdbeSorter *pSorter;     /* CURTYPE_SORTER */",
      "  } uc;",
    ],
    hl: [0, 5, 8],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "isTable=1 → rowid 탐색", body: "SeekRowid가 확인하는 플래그 —\n예시 쿼리의 커서 0", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.tint2, title: "uc.pCursor가 곧 문", body: "아래 계층(⑥) 핸들 — 7장 그림의\n실체", tY: 3.7, ts: 14.5 });
  band(p, s, "커서가 \"위치\"를 기억하기에 Next 하나로 다음 행 — 위치 상태가 없으면 스캔 루프가 없다", { y: 5.3 });
  s.addNotes("구조체 시작 79행 발취. cacheStatus·aRow 등 컬럼 캐시 필드는 26장에서 언급.");
}

// ---------- S16 apCsr와 커서 번호
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T4", title: "apCsr[] 와 커서 번호 — 6주 iTable이 도착한 곳", n: 19, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 6.3, h: 2.8, size: 11.5,
    header: "실측 EXPLAIN의 커서 번호 · v3.54.1",
    lines: [
      "1  OpenRead    0  2  0    ← 커서 0 생성",
      "4  SeekRowid   0  7  1    ← 커서 0 사용",
      "5  Column      0  1  2    ← 커서 0 → r[2]",
      "",
      "// p1 = apCsr 배열 인덱스",
      "// 6주 lookupName의 iTable이",
      "//   이 번호로 변환되어 넘어왔다",
    ],
    hl: [0, 1, 2],
  });
  s.addText("apCsr[] (Vdbe.apCsr · nCursor칸)", { x: 7.1, y: 1.7, w: 5.5, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  [0, 1, 2].forEach((i) => {
    const x = 7.1 + i * 1.9;
    const used = i === 0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 1.75, h: 0.7, rectRadius: 0.05, fill: { color: used ? C.accent : C.tint2 }, line: { color: used ? C.accent : C.line, width: 1 } });
    s.addText(`csr[${i}]`, { x, y: 2.1, w: 1.75, h: 0.7, align: "center", valign: "middle", fontFace: MONO, fontSize: 12, bold: used, color: used ? C.white : C.muted, margin: 0 });
  });
  arrow(p, s, 7.1 + 0.87, 2.85, 7.1 + 0.87, 3.35, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.1, y: 3.4, w: 5.55, h: 1.1, rectRadius: 0.07, fill: { color: LAYERS[5].c }, shadow: shadow() });
  s.addText("VdbeCursor (uc.pCursor → BtCursor)", { x: 7.1, y: 3.4, w: 5.55, h: 1.1, align: "center", valign: "middle", fontFace: F, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
  rows3(p, s, [
    { lead: "번호는 코드 생성이 배정", desc: "OpenRead p1=0 → 이후 Column·SeekRowid가 0을 참조 — 컴파일 시점에 고정" },
    { lead: "커서 수 = nCursor", desc: "테이블·인덱스·서브쿼리마다 번호 하나 — 2주 Parse.nCursor의 실체" },
  ], { y: 4.4, rowH: 0.88 });
  band(p, s, "EXPLAIN을 읽을 때 \"p1이 커서면 어떤 테이블인가\"부터 묻는다 — 플래너 독해(9주)의 기계적 절차", { y: 6.5 });
  s.addNotes("6주 iTable/iColumn 회수 그림. 커서 번호 대응 표(9주)의 기초.");
}

// ---------- S17 pc와 메인 루프
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T4", title: "pc와 메인 루프 — 페치 → 해석 → 진행", n: 20, total: T, weekLabel: WK });
  const steps = [
    ["① 페치", "pOp = &aOp[p->pc]", "다음 명령어 한 개"],
    ["② 해석", "switch( pOp->opcode )", "case 하나가 실행"],
    ["③ 진행", "pOp++ (또는 점프 p2)", "다음 칸으로 — 단순 전진"],
  ];
  steps.forEach((st, i) => {
    const x = MAR + i * 4.25;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.0, w: 3.85, h: 1.75, rectRadius: 0.09, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.25, y: 2.18, w: 3.35, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.25, y: 2.62, w: 3.35, h: 0.4, fontFace: MONO, fontSize: 11.5, bold: true, color: C.text, margin: 0 });
    s.addText(st[2], { x: x + 0.25, y: 3.05, w: 3.35, h: 0.4, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.87, 2.87, x + 4.23, 2.87, { width: 2.5 });
  });
  arrow(p, s, MAR + 2 * 4.25 + 1.925, 3.78, MAR + 1.925, 3.78, { color: C.accent, width: 2.25 });
  s.addText("점프 (Goto·Next·SeekRowid miss) — pOp = &aOp[p2]", { x: 3.4, y: 3.86, w: 6.6, h: 0.32, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  rows3(p, s, [
    { lead: "pc는 Vdbe의 필드", desc: "int pc (vdbeInt.h:466) — step이 끊겨도 여기 저장되어 재개 (31장)" },
    { lead: "반복문은 for 하나", desc: "for(pOp=&aOp[p->pc]; 1; pOp++) — vdbe.c:988, 탈출은 goto vdbe_return" },
  ], { y: 4.35, rowH: 0.95 });
  band(p, s, "CPU의 fetch-decode-execute를 C switch로 흉내 낸 것 — \"가상\"머신의 문자 그대로 의미", { y: 6.25 });
  s.addNotes("3단 순환 그림. 점프 화살표가 곧 29장 OP_Goto·36장 스캔 루프의 원리.");
}

// ---------- S18 opcodes.h는 생성물 3호
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체", type: "T2", title: "opcodes.h — 생성물 3호 (mkopcodeh.tcl)", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.75, size: 11.5,
    header: "tool/mkopcodeh.tcl : 주석 · v3.54.1 (332줄)",
    lines: [
      "# Read the vdbe.c source file and extract",
      "# information about all OP_ opcodes.",
      "# ... lines of the form:",
      "#       case OP_aaaa:  /* same as TK_bbbbb */",
      "#",
      "# By making TK_ADD==OP_ADD and",
      "# TK_DIVIDE==OP_Divide, code to translate",
      "# from one to the other is avoided.",
    ],
    hl: [3, 5, 6],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "입력 vdbe.c → 출력 2개", body: "opcodes.h (OP_ 상수 191개) ·\nopcodes.c (이름 문자열 배열)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.accentSoft, title: "TK_==OP_ 절약", body: "파서의 토큰 번호를 코드 생성이 그대로\n재사용 — 전환 코드 0줄", tY: 3.7, ts: 14.5 });
  rows3(p, s, [
    { lead: "1주 생성물 목록 회상", desc: "parse.c (Lemon) · keywordhash.h에 이어 3호 — 손대는 곳은 vdbe.c 원문뿐" },
  ], { y: 4.65, rowH: 0.9 });
  band(p, s, "\"case OP_ 로 시작하는 줄\"이 곧 명세 — 실행기와 명세가 같은 파일에 산다", { y: 5.75 });
  s.addNotes("mkopcodeh.tcl 332줄 실측. OPFLG_INITIALIZER(opcodes.h:207)로 점프/입출력 플래그 표도 생성.");
}

// ---------- D3 섹션: 실행 — opcode 9종 정독 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 5, title: "실행 — opcode 9종 정독", bridge: "구조체가 준비됐다", q: "예시 쿼리의 명령 한 줄은 무슨 일을 하남?", n: 22, total: T, weekLabel: WK });
}

// ---------- S19 sqlite3VdbeExec 루프 골격 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "실행기", type: "T5", title: "sqlite3VdbeExec — 페치 → switch → 진행 골격", n: 23, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_step", "sqlite3VdbeExec", "switch — 8,400줄"],
    cur: 1,
    header: "src/vdbe.c : sqlite3VdbeExec 903행 · v3.54.1",
    lines: [
      "int sqlite3VdbeExec(",
      "  Vdbe *p                    /* The VDBE */",
      "){",
      "  Op *aOp = p->aOp;   /* Copy of p->aOp */",
      "  Op *pOp = aOp;      /* Current operation */",
      "  Mem *aMem = p->aMem;",
      "  ...",
      "  for(pOp=&aOp[p->pc]; 1; pOp++){  /* 988행 */",
      "    ...",
      "    switch( pOp->opcode ){        /* 1071행 */",
      "      /* 이어서 case 198개 — 9,200행까지 */",
    ],
    hl: [7, 9],
    note: "지역 복사(aOp·aMem)로 필드 접근을 지역변수 접근으로 — 루프 속도를 위한 관용구",
  });
  s.addNotes("골격 발취: 구조체 복사(903행), for 루프(988행), switch(1071행). switch 몸체는 1071~9516행.");
}

// ---------- S20 computed goto 경고
{
  const s = p.addSlide();
  frame(p, s, { block: "실행기", type: "T2", title: "시연 전 경고 — 스위치는 점프 테이블이 된다", n: 24, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.15,
    lines: [
      "$ ../configure CFLAGS=\"-O0 -g\" && make sqlite3    # 시연 빌드",
    ],
  });
  rows3(p, s, [
    { lead: "-O0이 아니면", desc: "컴파일러가 switch를 점프 테이블(사실상 computed goto)로 바꾼다 — gdb next가 case 하나를 밟지 않고 통째로 넘어간다" },
    { lead: "그래도 소스는 그대로", desc: "우리가 읽는 vdbe.c의 case 구조는 빌드 옵션과 무관 — 디버거 관찰 문제일 뿐" },
    { lead: "1주 빌드 원칙 회수", desc: "읽기용 빌드(-O0 -g · SQLITE_DEBUG)와 측정용 빌드를 구분해 온 이유" },
  ], { y: 3.15, rowH: 1.0 });
  band(p, s, "49장 시연의 전제가 이 슬라이드 — 출력이 안 따라오면 먼저 여기를 점검", { y: 6.45 });
  s.addNotes("큐시트 원문: -O0 빌드가 아니면 switch가 컴퓨티드 goto로 바뀌어 next가 트인다.");
}

// ---------- S21 OP_Init
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_Init — 0번지, 시작 주소 점프", n: 25, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.1, size: 11.5,
    header: "src/vdbe.c : OP_Init · v3.54.1 (9224행)",
    lines: [
      "case OP_Init: {          /* jump0 */",
      "  /* OP_Init is always instruction 0 */",
      "  assert( pOp==p->aOp || pOp->opcode==OP_Trace );",
      "  ...            /* trace 콜백 처리 (생략) */",
      "",
      "  goto jump_to_p2;        /* 9292행 — p2로 점프 */",
      "}",
      "",
      "/* EXPLAIN: 0  Init  0  8  0   Start at 8 */",
    ],
    hl: [0, 5],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "왜 8로 점프하나", body: "0~7은 본문, 8~9는 트랜잭션 프롤로그 —\n본문 앞에 준비 구간을 둔 구조", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.tint2, title: "jump0 표시의 의미", body: "case 라인 주석의 jump0 — 점프 플래그\n(OPFLG_JUMP) 마킹", tY: 3.7, ts: 14.5 });
  band(p, s, "\"Init 0 8\" — 실행 첫 순간에 벌어지는 일은 준비 구간으로의 점프뿐", { y: 5.3 });
  s.addNotes("9224행 발취. 트레이스 콜백은 SQLITE_TRACE_STMT용 — p4에 SQL 주석 문자열.");
}

// ---------- S22 OP_Transaction
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_Transaction — 왜 두 번째(8번지) 명령어인가", n: 26, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.4, size: 11.5,
    header: "src/vdbe.c : OP_Transaction · v3.54.1 (4257행)",
    lines: [
      "case OP_Transaction: {",
      "  Btree *pBt;",
      "  Db *pDb;",
      "  int iMeta = 0;",
      "  assert( pOp->p2>=0 && pOp->p2<=2 );",
      "  pDb = &db->aDb[pOp->p1];",
      "  pBt = pDb->pBt;",
      "  if( pBt ){",
      "    rc = sqlite3BtreeBeginTrans(pBt, pOp->p2, &iMeta);",
      "    ...",
    ],
    hl: [7, 8],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "p1=어느 DB, p2=쓰기 여부", body: "8 Transaction 0 0 1 → main DB 읽기\n트랜잭션 — usesStmtJournal=0", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.accentSoft, title: "프롤로그에 있는 이유", body: "본문보다 먼저 실행돼야 하니 Init이 8로\n점프 — 읽기도 잠금·스냅숏이 필요하다 (11주)", tY: 3.7, ts: 14 });
  band(p, s, "쿼리 하나 = 트랜잭션 하나 — SELECT조차 예외가 아니다", { y: 5.5 });
  s.addNotes("4257행 발취. sqlite3BtreeBeginTrans는 ⑥→⑦로 내려가는 첫 관문(10~11주).");
}

// ---------- S23 OP_OpenRead
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_OpenRead — 커서에 루트 페이지를 연결", n: 27, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.4, size: 11.5,
    header: "src/vdbe.c : OP_OpenRead · v3.54.1 (4541행)",
    lines: [
      "case OP_OpenRead:            /* ncycle */",
      "case OP_OpenWrite:",
      "  ...",
      "  p2 = (u32)pOp->p2;      /* 루트 페이지 번호 */",
      "  iDb = pOp->p3;",
      "  ...",
      "  pCur = allocateCursor(p, pOp->p1,",
      "             nField, CURTYPE_BTREE);  /* 4599행 */",
      "  ...               /* sqlite3BtreeCursor로 연결 */",
    ],
    hl: [3, 6, 7],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "p2 = 2 의 정체", body: "sqlite_schema.rootpage (6주 3장) —\n테이블 t의 B-Tree 루트", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.tint2, title: "10주 예고", body: "루트 페이지 번호만 있으면 B-Tree가 파일\n어디든 찾아간다 — \"번호가 곧 주소\"", tY: 3.7, ts: 14.5 });
  band(p, s, "컴파일 시점(6주)에 페이지 번호가 명령어에 박혔다 — 실행기는 스키마 검색을 하지 않는다", { y: 5.5 });
  s.addNotes("4541행 발취. allocateCursor가 apCsr[p1] 슬롯을 만든다(16장 회수).");
}

// ---------- S24 OP_Integer
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_Integer — 상수를 레지스터에 올린다", n: 28, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 1.95, size: 12,
    header: "src/vdbe.c : OP_Integer · v3.54.1 (1428행)",
    lines: [
      "case OP_Integer: {         /* out2 */",
      "  pOut = out2Prerelease(p, pOp);",
      "  pOut->u.i = pOp->p1;",
      "  break;",
      "}",
      "",
      "/* EXPLAIN: 3  Integer  2  1  0   r[1]=2 */",
    ],
    hl: [0, 2],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.95, fill: C.tint, title: "out2 = p2가 목적지", body: "쓰기 대상 레지스터를 미리 검사·\n해제하는 매크로 경로", tY: 1.9, ts: 14.5 });
  rows3(p, s, [
    { lead: "4줄짜리 case", desc: "switch의 바다에서 가장 짧은 축 — 난이도가 아니라 일의 크기가 줄 수를 정한다" },
    { lead: "6주 회상", desc: "expr.c TK_INTEGER가 만들던 바로 그 줄 — AddOp3(OP_Integer, 2, 1, 0)" },
  ], { y: 3.95, rowH: 0.85 });
  band(p, s, "\"r[1]=2\" — EXPLAIN 주석 한 줄이 명령어 전부를 요약한다", { y: 5.85 });
  s.addNotes("가장 짧은 case. out2Prerelease는 Mem 슬롯 재사용 준비(이전 값 해제).");
}

// ---------- S25 OP_SeekRowid
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_SeekRowid — 예시 쿼리의 심장", n: 29, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.4, size: 11.5,
    header: "src/vdbe.c : OP_SeekRowid · v3.54.1 (5632행)",
    lines: [
      "case OP_SeekRowid: {     /* jump0, in3, ncycle */",
      "  VdbeCursor *pC;  BtCursor *pCrsr;",
      "  i64 iKey;",
      "  pIn3 = &aMem[pOp->p3];   /* r[1] = 2 */",
      "  ...",
      "  pC = p->apCsr[pOp->p1];  /* 커서 0 */",
      "  pCrsr = pC->uc.pCursor;",
      "  rc = sqlite3BtreeTableMoveto(pCrsr, iKey, 0, &res);",
      "  if( res ) goto jump_to_p2;  /* 없으면 7(Halt) */",
    ],
    hl: [3, 6, 7],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.accentSoft, title: "in3 = p3가 입력", body: "r[1]을 읽어 rowid=2로 이동 —\n레지스터→커서 협업", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.tint, title: "10주 예고", body: "sqlite3BtreeTableMoveto 안의 페이지 하강·\n이진탐색 — 48장 질문의 답", tY: 3.7, ts: 14.5 });
  band(p, s, "WHERE a=2 → Integer 1줄 + SeekRowid 1줄 — 6주 rowid 승격 규칙의 실행판", { y: 5.5 });
  s.addNotes("5632행 발취. miss 시 p2(=7 Halt) 점프가 jump0의 의미 — 결과 0행으로 종료.");
}

// ---------- S26 OP_Column
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_Column — 레코드에서 레지스터로", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.7, size: 11.5,
    header: "src/vdbe.c : OP_Column · v3.54.1 (3047행)",
    lines: [
      "case OP_Column: {            /* ncycle */",
      "  u32 p2;            /* column number to retrieve */",
      "  VdbeCursor *pC;    /* The VDBE cursor */",
      "  BtCursor *pCrsr;   /* The B-Tree cursor */",
      "  Mem *pDest;        /* Where to write the value */",
      "  u32 t;             /* type code from record header */",
      "  ...                /* 헤더 해석 → pDest 적재 */",
    ],
    hl: [0, 5],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "p1=커서, p2=컬럼 번호", body: "5 Column 0 1 2 → 커서 0의 1번(b) 열을\nr[2]로", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.accentSoft, title: "10주 예고 — serial type", body: "헤더의 t(타입 코드)가 MEM_* 비트로 변환되는\n규칙 — 파일 포맷의 시작", tY: 3.7, ts: 14.5 });
  band(p, s, "\"커서가 가리키는 행\"을 \"타입 있는 값(Mem)\"으로 — 직렬화 역방향의 유일한 관문", { y: 5.5 });
  s.addNotes("3047행 발취, 선언부만. aType/aOffset 커서 캐시로 재해석을 피한다.");
}

// ---------- S27 OP_ResultRow
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_ResultRow — 결과 레지스터 범위 지정", n: 31, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.9, size: 11.5,
    header: "src/vdbe.c : OP_ResultRow · v3.54.1 (1807행)",
    lines: [
      "case OP_ResultRow: {",
      "  assert( p->nResColumn==pOp->p2 );",
      "  p->cacheCtr = (p->cacheCtr + 2)|1;",
      "  p->pResultRow = &aMem[pOp->p1];",
      "  ...",
      "  p->pc = (int)(pOp - aOp) + 1;",
      "  rc = SQLITE_ROW;",
      "  goto vdbe_return;",
      "}",
    ],
    hl: [3, 5, 6],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "p1=시작, p2=개수", body: "6 ResultRow 2 1 0 → r[2] 한 칸이\n이번 행", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.accentSoft, title: "값을 복사하지 않는다", body: "pResultRow = 포인터 저장 — 행 전체가\naMem에 이미 살아 있다", tY: 3.7, ts: 14.5 });
  band(p, s, "결과를 만드는 게 아니라 결과가 있는 곳을 가리킨다 — 31장(반환)·33장(column_*)이 이어받는다", { y: 5.5 });
  s.addNotes("1807행 발취. pc 저장 + vdbe_return이 재진입 구조(32장)의 전부.");
}

// ---------- S28 OP_Halt
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_Halt — 에러 코드 P1과 마무리", n: 32, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.7, size: 11.5,
    header: "src/vdbe.c : OP_Halt · v3.54.1 (1350행)",
    lines: [
      "case OP_Halt: {",
      "  VdbeFrame *pFrame;",
      "  ...              /* 서브프로그램(트리거) 복귀 처리 */",
      "  p->rc = pOp->p1;              /* 반환 코드 */",
      "  p->errorAction = (u8)pOp->p2; /* OE_Abort 등 */",
      "  ...",
      "  goto vdbe_return;             /* 루프 탈출 */",
      "}",
    ],
    hl: [3, 4, 6],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "7 Halt 0 0 0", body: "p1=0 → SQLITE_OK — 정상 종료,\n사실상 SQLITE_DONE", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.accentSoft, title: "auto commit 트리거", body: "루프 탈출 후 sqlite3VdbeHalt가 커밋/롤백\n결정 — 44장·11주", tY: 3.7, ts: 14.5 });
  band(p, s, "Halt의 p1이 곧 step의 반환값 — 에러 전파 경로(45장)의 시작점", { y: 5.45 });
  s.addNotes("1350행 발취. VdbeFrame 복귀 처리는 트리거 서브프로그램(OP_Program)용 — 13주.");
}

// ---------- S29 OP_Goto
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종", type: "T3", title: "OP_Goto — 무조건 점프, 루프의 부품", n: 33, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.6, size: 11.5,
    header: "src/vdbe.c : OP_Goto · v3.54.1 (1120행)",
    lines: [
      "case OP_Goto: {             /* jump */",
      "  ...               /* 디버그 전용 ReleaseReg 처리 */",
      "",
      "jump_to_p2_and_check_for_interrupt:",
      "  pOp = &aOp[pOp->p2 - 1];  /* 다음 pOp++ 감안 -1 */",
      "",
      "  /* OP_Next·OP_Prev도 이 라벨로 온다 — 루프 하단 */",
    ],
    hl: [0, 4],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "9 Goto 0 1", body: "프롤로그 끝에서 본문 1번지로 —\nInit과 짝", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.tint2, title: "-1의 이유", body: "for문이 pOp++로 마친다 — 점프 목적지에서\n1을 미리 뺀다 (42장 pc=-1과 같은 원리)", tY: 3.7, ts: 14.5 });
  band(p, s, "점프 3종(Goto·Next·SeekRowid miss)이 전부 이 한 줄로 흘러간다 — 루프·분기의 공동 부품", { y: 5.45 });
  s.addNotes("1120행 발취 + 공용 라벨(1135행). 인터럽트·진행 콜백 검사도 여기 모인다.");
}

// ---------- S30 EXPLAIN 표와 case 완전 대응 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "opcode 9종 · 완결", type: "T4", title: "EXPLAIN 각 줄 ↔ case 라인 — 완전 대응판 (기준 그림)", n: 34, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["addr", "opcode", "vdbe.c case (실측)", "하는 일"],
    colW: [0.9, 2.4, 2.9, 6.13],
    rows: [
      ["0", "Init", "9224행", "p2(8)로 점프 — 프롤로그로"],
      ["1", "OpenRead", "4541행", "커서 0 ← 루트 페이지 2"],
      ["2", "Explain", "— (계획 문자열)", "EQP용 주석 — 실행 아님"],
      ["3", "Integer", "1428행", "r[1] = 2"],
      ["4", "SeekRowid", "5632행", "커서 0 → rowid 2 (miss면 p2)"],
      ["5", "Column", "3047행", "r[2] = 커서 0의 b값"],
      ["6", "ResultRow", "1807행", "출력 = r[2], SQLITE_ROW"],
      ["7", "Halt", "1350행", "종료 — 트랜잭션 마무리"],
      ["8", "Transaction", "4257행", "main DB 읽기 트랜잭션 시작"],
      ["9", "Goto", "1120행", "1번지(본문)로 점프"],
    ],
    rowH: 0.42, fs: 11.5, y: 1.68,
  });
  band(p, s, "한 줄도 남김없이 case로 — 8주 통합 그림·15주 재생에 쓰는 기준 표", { y: 6.35 });
  s.addNotes("3주 표의 완전 대응판. 실행 순서는 0→8→9→1→3→4→5→6 (67장 퀴즈).");
}

// ---------- D4 섹션: 재진입과 재실행 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 5, title: '재진입과 재실행', bridge: '10줄의 실행을 끝냈다', q: '한 행 반환 후 어떻게 이어서 달리나?', n: 35, total: T, weekLabel: WK });
}

// ---------- S31 OP_ResultRow → SQLITE_ROW
{
  const s = p.addSlide();
  frame(p, s, { block: "재진입", type: "T5", title: "OP_ResultRow → SQLITE_ROW — 반환하고 같은 pc로", n: 36, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_step", "sqlite3VdbeExec", "vdbe_return"],
    cur: 2,
    header: "src/vdbe.c : OP_ResultRow 1833행 / vdbe_return 9518행 · v3.54.1",
    lines: [
      "  p->pc = (int)(pOp - aOp) + 1; /* 재개 지점 저장 */",
      "  rc = SQLITE_ROW;",
      "  goto vdbe_return;",
      "        ...",
      "vdbe_return:",
      "  ...              /* trace·listing 정리 */",
      "  return rc;       /* 9518행 — 프레임 반환 */",
    ],
    hl: [0, 1, 6],
    note: "return이지만 p->pc(=7)와 aMem은 Vdbe에 살아 있다 — 다음 step은 7번지 Halt부터",
    size: 12,
  });
  s.addNotes("코루틴처럼 동작: 지역변수는 사라지고 상태는 구조체에. yield = return SQLITE_ROW.");
}

// ---------- S32 재진입 구조
{
  const s = p.addSlide();
  frame(p, s, { block: "재진입", type: "T5", title: "재진입 — 다음 step이 이어서 실행된다", n: 37, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 6.6, h: 2.7, size: 11.5,
    header: "2번의 step 호출 — 같은 Vdbe, 다른 출발점",
    lines: [
      "step ①  pc 0 → Init → 8 Transaction → 9 Goto",
      "        → 1 OpenRead → 3 Integer → 4 SeekRowid",
      "        → 5 Column → 6 ResultRow   ← SQLITE_ROW",
      "        (pc=7 저장 후 return)",
      "",
      "step ②  pc 7 → Halt               ← SQLITE_DONE",
    ],
    hl: [2, 5],
  });
  card(p, s, { x: 7.35, y: 1.7, w: 5.48, h: 1.65, fill: C.tint, title: "보존되는 것", body: "aOp(프로그램) · aMem(레지스터) ·\napCsr(커서 위치) · pc", tY: 1.9, ts: 14 });
  card(p, s, { x: 7.35, y: 3.5, w: 5.48, h: 1.7, fill: C.tint2, title: "사라지는 것", body: "sqlite3VdbeExec의 지역변수(aOp·aMem\n복사본) — 재진입 시 다시 복사", tY: 3.7, ts: 14 });
  band(p, s, "상태가 스택이 아니라 힙(Vdbe)에 — 그래서 반환을 여러 번 할 수 있다", { y: 5.45 });
  s.addNotes("핵심 통찰: 지역/힙 분리가 재진입을 가능케 함. 41~42장 reset과 짝.");
}

// ---------- S33 sqlite3_column_*
{
  const s = p.addSlide();
  frame(p, s, { block: "재진입", type: "T5", title: "sqlite3_column_* — 결과 Mem을 읽는 창구", n: 38, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_column_text", "columnMem", "sqlite3_value_text"],
    cur: 1,
    header: "src/vdbeapi.c : columnMem 1393행 · v3.54.1",
    lines: [
      "static Mem *columnMem(sqlite3_stmt *pStmt, int i){",
      "  Vdbe *pVm = (Vdbe *)pStmt;  /* stmt = Vdbe */",
      "  ...",
      "  if( pVm->pResultRow!=0 && i<pVm->nResColumn",
      "   && i>=0 ){",
      "    pOut = &pVm->pResultRow[i]; /* 27장 포인터 */",
      "  }else{",
      "    sqlite3Error(pVm->db, SQLITE_RANGE);",
      "  }",
    ],
    hl: [1, 5],
    note: "column_int(1473행) · column_double(1468행) · column_text(1483행) — 전부 columnMem + 형 변환(vdbemem.c)",
    size: 12,
  });
  s.addNotes("column_*는 상태를 바꾸지 않고 읽기만 — 반환 포인터는 다음 step 전까지만 유효(2주 9장).");
}

// ---------- S34 vdbemem.c 형 변환
{
  const s = p.addSlide();
  frame(p, s, { block: "재진입", type: "T3", title: "vdbemem.c — 요청 타입별 변환 규칙", n: 39, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["함수 (vdbemem.c)", "행", "하는 일"],
    colW: [4.7, 1.1, 6.53],
    rows: [
      ["sqlite3ValueText", "1565", "Mem → 텍스트 (인코딩 지정)"],
      ["valueToText", "1522", "변환 코어 — Stringify 호출"],
      ["sqlite3VdbeMemStringify", "471", "값 → 문자열 표현 생성"],
      ["sqlite3VdbeMemIntegerify", "834", "값 → 정수 (반올림)"],
      ["sqlite3VdbeMemRealify", "849", "값 → 실수"],
      ["sqlite3VdbeMemNumerify", "893", "값 → 수치 (정수 우선)"],
      ["sqlite3ValueFromExpr", "1978", "Expr → Mem (바인딩·디폴트)"],
    ],
    rowH: 0.52, fs: 12,
  });
  band(p, s, "column_text가 int 저장 Mem을 만나면 그때 '2'를 만든다 — 표현 캐시 덕에 1회 비용 (13장)", { y: 6.2 });
  s.addNotes("행 번호 실측. applyNumericAffinity(vdbe.c:354)도 이 일족 — SeekRowid가 문자열을 정수로.");
}

// ---------- S35 OP_Next 루프(전체 스캔)
{
  const s = p.addSlide();
  frame(p, s, { block: "스캔", type: "T3", title: "WHERE가 없으면 — Rewind/Next의 전체 스캔", n: 40, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.4, h: 4.5, size: 10,
    header: "실측 EXPLAIN — SELECT b FROM t · v3.54.1 (EXPLAIN COMMENTS 빌드)",
    lines: EXPLAIN_S,
    hl: [3, 6, 7],
  });
  card(p, s, { x: 8.15, y: 1.62, w: 4.68, h: 1.65, fill: C.tint, title: "사라진 것", body: "Integer·SeekRowid — 찾을 키가 없다", tY: 1.82, ts: 14 });
  card(p, s, { x: 8.15, y: 3.4, w: 4.68, h: 1.65, fill: C.accentSoft, title: "새로 온 것", body: "Rewind(6524행) · Next(6662행) —\n처음으로, 다음으로", tY: 3.6, ts: 14 });
  card(p, s, { x: 8.15, y: 5.18, w: 4.68, h: 1.6, fill: C.tint2, title: "들여쓰기의 의미", body: "4~5번지 들여쓰기 = 루프 몸통\n(EXPLAIN COMMENTS 표기)", tY: 5.38, ts: 14 });
  s.addNotes("실측 출력 그대로(컬럼 폭 정리). Explain p3=216은 EQP용 상수 — 신경 쓰지 않아도 된다.");
}

// ---------- S36 스캔 루프 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "스캔", type: "T4", title: "스캔 루프 — Rewind에서 Next까지 (기준 그림)", n: 41, total: T, weekLabel: WK });
  const bxL = 1.6, bxR = 7.4, bw2 = 3.6, bh = 0.8, vs = 1.12;
  const L = [["8 Transaction → 9 Goto", "프롤로그 — 트랜잭션 시작", C.tint, 0], ["1 OpenRead", "커서 0 준비 (root=2)", C.tint, 1], ["3 Rewind", "첫 행으로 — 비었으면 7로", VDC, 2]];
  L.forEach((nd, i) => {
    const y = 1.8 + i * vs;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bxL, y, w: bw2, h: bh, rectRadius: 0.07, fill: { color: nd[2] }, shadow: shadow() });
    s.addText(nd[0], { x: bxL + 0.18, y: y + 0.08, w: bw2 - 0.36, h: 0.36, fontFace: MONO, fontSize: 12.5, bold: true, color: nd[2] === VDC ? VTX : C.primDeep, margin: 0 });
    s.addText(nd[1], { x: bxL + 0.18, y: y + 0.44, w: bw2 - 0.36, h: 0.3, fontFace: F, fontSize: 10.5, color: nd[2] === VDC ? VTX2 : C.muted, margin: 0 });
    if (i < 2) arrow(p, s, bxL + bw2 / 2, y + bh + 0.01, bxL + bw2 / 2, y + vs - 0.01, { width: 2 });
  });
  const R = [["4 Column", "r[1] = 커서 0의 b값", VDC, 3], ["5 ResultRow", "출력 — SQLITE_ROW", VDC, 4], ["6 Next", "다음 행 — 있으면 4로", VDC, 5]];
  R.forEach((nd, i) => {
    const y = 1.8 + i * vs;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bxR, y, w: bw2, h: bh, rectRadius: 0.07, fill: { color: nd[2] }, shadow: shadow() });
    s.addText(nd[0], { x: bxR + 0.18, y: y + 0.08, w: bw2 - 0.36, h: 0.36, fontFace: MONO, fontSize: 12.5, bold: true, color: VTX, margin: 0 });
    s.addText(nd[1], { x: bxR + 0.18, y: y + 0.44, w: bw2 - 0.36, h: 0.3, fontFace: F, fontSize: 10.5, color: VTX2, margin: 0 });
    if (i < 2) arrow(p, s, bxR + bw2 / 2, y + bh + 0.01, bxR + bw2 / 2, y + vs - 0.01, { width: 2 });
  });
  // Rewind → Column
  arrow(p, s, bxL + bw2 + 0.02, 1.8 + 2 * vs + bh / 2, bxR - 0.02, 1.8 + bh / 2, { width: 2 });
  // Next → Column 되돌이 (오른쪽 바깥)
  s.addShape(p.shapes.LINE, { x: bxR + bw2 + 0.06, y: 1.8 + 2 * vs + bh / 2, w: 0.3, h: 0, line: { color: C.accent, width: 2.25 } });
  arrow(p, s, bxR + bw2 + 0.36, 1.8 + 2 * vs + bh / 2, bxR + bw2 + 0.36, 1.8 + bh / 2, { color: C.accent, width: 2.25 });
  s.addText("Next → 4 (루프)", { x: bxR + bw2 - 0.55, y: 1.8 + vs + bh + 0.02, w: 1.9, h: 0.28, fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  // Next → Halt
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.5, y: 5.35, w: 3.6, h: 0.8, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("7 Halt", { x: 4.68, y: 5.43, w: 3.24, h: 0.36, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  s.addText("SQLITE_DONE — 행이 끝나면", { x: 4.68, y: 5.79, w: 3.24, h: 0.3, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  arrow(p, s, bxR + 0.9, 1.8 + 2 * vs + bh + 0.01, 6.6, 5.33, { width: 2 });
  band(p, s, "Rewind → { Column → ResultRow → Next } — 예비 루프 카드 1장으로 모든 스캔을 읽는다", { y: 6.4 });
  s.addNotes("기준 그림 6호 — 9주 플래너가 이 뼈대에 인덱스 경로를 끼워 넣는다. 실행 순서 8→9→1→3→{4,5,6} 반복→7.");
}

// ---------- S37 OP_Function 미리보기
{
  const s = p.addSlide();
  frame(p, s, { block: "예고", type: "T2", title: "OP_Function 미리보기 — 8주의 첫 손님", n: 42, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.5, size: 11.5,
    header: "src/vdbe.c : OP_Function · v3.54.1 (9028행)",
    lines: [
      "case OP_Function: {            /* group */",
      "  sqlite3_context *pCtx;",
      "  assert( pOp->p4type==P4_FUNCCTX );",
      "  pCtx = pOp->p4.pCtx;  /* 8주: 우리 함수가 여기 */",
      "  ...",
      "  pOut = &aMem[pOp->p3];   /* 결과 레지스터 */",
    ],
    hl: [2, 3],
  });
  rows3(p, s, [
    { lead: "인자도 레지스터", desc: "argv[i] = &aMem[p2+i] — 함수 호출조차 레지스터 머신 문법 안에서" },
    { lead: "p4 표의 회수", desc: "12장 P4_FUNCDEF/P4_FUNCCTX 행이 여기 사용된다" },
  ], { y: 4.45, rowH: 0.9 });
  band(p, s, "다음 주는 이 case 하나에 hello()를 심는다 — 오늘 배운 구조가 곧 확장점", { y: 6.4 });
  s.addNotes("9028행 발취 6줄. 8주 확장의 접착면 미리보기.");
}

// ---------- S38 OP_VFilter 미리보기
{
  const s = p.addSlide();
  frame(p, s, { block: "예고", type: "T2", title: "OP_VFilter 미리보기 — 13주 가상 테이블", n: 43, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.15, size: 11.5,
    header: "src/vdbe.c : OP_VFilter · v3.54.1 (8671행)",
    lines: [
      "case OP_VFilter: {   /* jump, ncycle */",
      "  int nArg;",
      "  const sqlite3_module *pModule;  /* vtab 메서드 */",
      "  sqlite3_vtab_cursor *pVCur;",
      "  ...    /* xBestIndex가 고른 iQuery로 xFilter 호출 */",
    ],
    hl: [0, 2],
  });
  rows3(p, s, [
    { lead: "같은 문, 다른 지도", desc: "VdbeCursor.uc가 pCursor 대신 pVCur — 15장 union의 또 한 얼굴" },
  ], { y: 4.2, rowH: 0.95 });
  band(p, s, "OP_Function(8주)·OP_VFilter(13주) — 오늘의 문법이 확장 주차의 전부를 결정한다", { y: 5.5 });
  s.addNotes("8671행 발취. FTS5 쿼리도 결국 이 case를 지난다는 것이 13주 화두.");
}

// ---------- S39 커서 종류 표
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · 보충", type: "T2", title: "커서 4종 — 같은 슬롯, 다른 타입", n: 44, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["eCurType", "uc 멤버", "쓰임 (만나는 주)"],
    colW: [3.2, 3.9, 5.23],
    rows: [
      ["CURTYPE_BTREE (0)", "BtCursor *pCursor", "테이블·인덱스 (오늘·10주)"],
      ["CURTYPE_SORTER (1)", "VdbeSorter *pSorter", "ORDER BY 정렬 (9주)"],
      ["CURTYPE_VTAB (2)", "sqlite3_vtab_cursor *pVCur", "가상 테이블 (13주)"],
      ["CURTYPE_PSEUDO (3)", "BtCursor * (레지스터 1행)", "서브쿼리·계산 행"],
    ],
    rowH: 0.62, fs: 12.5, hlRow: 0,
  });
  band(p, s, "union 하나로 4종 커서 — EXPLAIN의 OpenEphemeral·SorterOpen이 이 슬롯을 다르게 채울 뿐", { y: 6.2 });
  s.addNotes("vdbeInt.h:69~72 CURTYPE_ 상수 실측. 38장과 한 쌍.");
}

// ---------- S40 EXPLAIN COMMENTS의 원리
{
  const s = p.addSlide();
  frame(p, s, { block: "구조체 · 보충", type: "T2", title: "EXPLAIN COMMENTS — 주석은 어디서 왔나", n: 45, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "컴파일 옵션", desc: "SQLITE_ENABLE_EXPLAIN_COMMENTS 빌드에서만 p4 옆 comment 컬럼이 산다 — 우리 build/sqlite3는 활성" },
    { lead: "보관장소", desc: "VdbeOp.zComment 필드 (11장 #ifdef 블록) — vdbeaux.c의 displayP4가 P4를 읽어 문장화" },
    { lead: "그래서 무엇이 좋은가", desc: "\"intkey=r[1]\"·\"r[1]=2\" — 주석이 곧 명령어 의미 요약, 오늘 9종 발취의 해설은 이 기능 덕분" },
  ], { rowH: 1.3 });
  term(p, s, {
    y: 5.35, h: 0.85,
    lines: [
      "$ ./build/sqlite3 :memory: \"CREATE TABLE t(a INTEGER PRIMARY KEY,b TEXT); EXPLAIN SELECT b FROM t WHERE a=2;\"",
    ],
    size: 10,
  });
  s.addNotes("배포 빌드에는 없는 컬럼 — 생성물이 빌드 설정에 따라 달라지는 예(1주 원칙).");
}

// ---------- S41 sqlite3VdbeReset
{
  const s = p.addSlide();
  frame(p, s, { block: "reset", type: "T3", title: "sqlite3VdbeReset — 실행 상태를 되돌린다", n: 46, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 3.4, size: 11.5,
    header: "src/vdbeaux.c : sqlite3VdbeReset 3601행 · v3.54.1",
    lines: [
      "int sqlite3VdbeReset(Vdbe *p){",
      "  sqlite3 *db = p->db;",
      "  /* 완주 못 했으면 여기서 정지 처리 */",
      "  if( p->eVdbeState==VDBE_RUN_STATE )",
      "    sqlite3VdbeHalt(p);",
      "  /* 에러 코드·메시지를 연결으로 이관 */",
      "  if( p->pc>=0 ){",
      "    vdbeInvokeSqllog(p);",
      "    if( db->pErr || p->zErrMsg )",
      "      sqlite3VdbeTransferError(p);",
    ],
    hl: [3, 4, 9],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "호출 시점 2곳", body: "sqlite3_reset · sqlite3_finalize —\n사용자 정리 API 속으로", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.tint2, title: "하는 일 3가지", body: "①미완 실행 정지 ②에러 이관\n③zErrMsg 해제 · pResultRow=0", tY: 3.7, ts: 14.5 });
  band(p, s, "반환값 return p->rc & db->errMask — 마지막 실행의 결과 코드가 그대로 나간다", { y: 5.5 });
  s.addNotes("3601행 발취. reset은 '끝내기', rewind(다음 장)는 '다시 시작' — 분담 주의.");
}

// ---------- S42 재실행과 reset
{
  const s = p.addSlide();
  frame(p, s, { block: "reset", type: "T2", title: "재실행 — rewind가 프로그램을 되감는다", n: 47, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.4, size: 11.5,
    header: "src/vdbeaux.c : sqlite3VdbeRewind 2608행 · v3.54.1",
    lines: [
      "void sqlite3VdbeRewind(Vdbe *p){",
      "  ...                     /* 1차 reset (커서·메모리 회수) */",
      "  p->eVdbeState = VDBE_READY_STATE;",
      "  p->pc = -1;             /* 다음 step에서 0부터! */",
      "  p->rc = SQLITE_OK;",
      "  ...",
    ],
    hl: [2, 3],
  });
  rows3(p, s, [
    { lead: "reset은 rewind를 부른다", desc: "sqlite3_reset → (리소스 회수) → Rewind — 해제와 준비가 한 세트" },
  ], { y: 4.75, rowH: 0.9 });
  band(p, s, "pc = -1 이 곧 \"처음부터\" — 0이 아닌 이유는 for문의 pOp++ 감안 (29장 -1과 같은 원리)", { y: 6.15 });
  s.addNotes("2608행 발췌. bind 값을 새로 넣고 step하면 Init부터 재실행.");
}

// ---------- S43 aMem 리셋
{
  const s = p.addSlide();
  frame(p, s, { block: "reset", type: "T2", title: "리셋의 경계 — aMem은 초기화, aOp는 보존", n: 48, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.15, size: 11.5,
    header: "src/vdbeaux.c : sqlite3VdbeReset 내부(디버그 단언) · v3.54.1",
    lines: [
      "  /* Execute assert() statements to ensure that",
      "  ** Vdbe.apCsr[] and Vdbe.aMem[] arrays have",
      "  ** already been cleaned up.  */",
      "  if( p->apCsr ) for(i=0; i<p->nCursor; i++)",
      "    assert( p->apCsr[i]==0 );",
      "  if( p->aMem )",
      "    for(i=0; i<p->nMem; i++)",
      "      assert( p->aMem[i].flags==MEM_Undefined );",
    ],
    hl: [4, 5, 6],
    note: "리셋 뒤 커서는 NULL, 레지스터는 MEM_Undefined(0x0000) — 단언이 계약을 문서화한다",
  });
  card(p, s, { x: MAR, y: 4.5, w: 6.0, h: 1.65, fill: C.tint, title: "지워지는 것", body: "aMem 값·flags · apCsr 핸들 · pc —\n실행의 흔적", tY: 4.7, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.5, w: 6.03, h: 1.65, fill: C.accentSoft, title: "남는 것", body: "aOp[] 프로그램 전체 — 컴파일 결과는\n실행·리셋에 무관", tY: 4.7, ts: 14.5 });
  s.addNotes("MEM_Undefined = 0x0000 (14장 표 첫 행) 회수. 프로그램/데이터 분리의 리셋판.");
}

// ---------- S44 OP_Halt와 트랜잭션 종료
{
  const s = p.addSlide();
  frame(p, s, { block: "reset", type: "T2", title: "Halt 이후 — 커밋/롤백은 sqlite3VdbeHalt에서", n: 49, total: T, weekLabel: WK });
  const steps = [["OP_Halt", "p->rc·errorAction 저장", VDC], ["vdbe_return", "sqlite3VdbeExec 반환", C.tint], ["sqlite3VdbeHalt", "vdbeaux.c:3330 — 자동커밋 판정", C.tint], ["Pager", "커밋·롤백 실행 (11주)", LAYERS[6].c]];
  steps.forEach((st, i) => {
    const y = 1.8 + i * 1.05;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.0, y, w: 6.4, h: 0.88, rectRadius: 0.07, fill: { color: st[2] }, shadow: shadow() });
    s.addText(st[0], { x: 2.25, y: y + 0.1, w: 3.4, h: 0.36, fontFace: MONO, fontSize: 13, bold: true, color: st[2] === VDC ? VTX : (st[2] === C.tint ? C.primDeep : C.white), margin: 0 });
    s.addText(st[1], { x: 2.25, y: y + 0.48, w: 5.9, h: 0.32, fontFace: F, fontSize: 11, color: st[2] === VDC ? VTX2 : (st[2] === C.tint ? C.muted : "EAF2FB"), margin: 0 });
    if (i < 3) arrow(p, s, 5.2, y + 0.9, 5.2, y + 1.05, { width: 2 });
  });
  card(p, s, { x: 9.15, y: 1.8, w: 3.68, h: 2.0, fill: C.tint2, title: "auto commit", body: "errorAction(OE_Abort·\nOE_Rollback·OE_FK…)가\n되돌림 규칙을 정한다", tY: 2.0, ts: 13.5 });
  band(p, s, "VDBE가 트랜잭션을 여닫는다(22장·28장) — 상태 머신의 시작과 끝이 모두 opcode였다", { y: 6.15 });
  s.addNotes("11주 연결 고리. vdbeHalt는 커서 닫기(closeAllCursors, 2853행)도 겸한다.");
}

// ---------- S45 에러 전파
{
  const s = p.addSlide();
  frame(p, s, { block: "reset", type: "T2", title: "에러 전파 — Halt P1부터 셸 메시지까지", n: 50, total: T, weekLabel: WK });
  const chain = [
    ["OP_Halt p1", "SQLITE_CONSTRAINT 등", VDC],
    ["p->rc", "Vdbe에 보관", C.tint],
    ["step 반환", "같은 코드 반환", C.tint],
    ["db->errCode", "연결에 이관 (VdbeReset)", C.tint],
    ["sqlite3_errmsg", "zErrMsg 문자열", C.tint],
    ["셸 출력", "Runtime error: …", C.tint2],
  ];
  chain.forEach((cn, i) => {
    const x = MAR + (i % 3) * 4.2, y = 1.85 + Math.floor(i / 3) * 1.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.85, h: 1.7, rectRadius: 0.08, fill: { color: cn[2] }, shadow: shadow() });
    s.addText(cn[0], { x: x + 0.2, y: y + 0.22, w: 3.45, h: 0.45, fontFace: MONO, fontSize: 13, bold: true, color: cn[2] === VDC ? VTX : C.primDeep, margin: 0 });
    s.addText(cn[1], { x: x + 0.2, y: y + 0.75, w: 3.45, h: 0.7, fontFace: F, fontSize: 11.5, color: cn[2] === VDC ? VTX2 : C.muted, margin: 0 });
  });
  band(p, s, "숫자 하나가 여섯 번 자리를 옮겨 화면의 문장이 된다 — 전 과정이 오늘 본 구조체 필드들", { y: 5.95 });
  s.addNotes("계획의 'Halt P1 → step 반환 → 셸 메시지'를 실측 경로로 확정. 41장 이관·45장 errmsg 연결.");
}

// ---------- S46 vdbeapi와의 인터페이스 정리
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T4", title: "vdbeapi.c — 공개 API가 Vdbe를 만지는 지도", n: 51, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["공개 API", "타고 들어가는 경로", "쓰는 Vdbe 필드"],
    colW: [3.4, 5.13, 3.8],
    rows: [
      ["sqlite3_step", "→ sqlite3VdbeExec", "pc·aOp·aMem·apCsr"],
      ["sqlite3_column_*", "→ columnMem → pResultRow[i]", "pResultRow·nResColumn"],
      ["sqlite3_bind_*", "→ 바인딩 공간 (aVar)", "aVar·nVar"],
      ["sqlite3_reset", "→ VdbeReset → VdbeRewind", "pc·aMem·apCsr"],
      ["sqlite3_finalize", "→ VdbeReset + VdbeDelete", "전부 (해제)"],
    ],
    rowH: 0.62, fs: 12,
  });
  band(p, s, "2주 API 8개 중 5개가 vdbeapi.c의 이 다섯 줄로 수렴 — prepared stmt의 전부", { y: 6.15 });
  s.addNotes("왼쪽 공개 세계, 오른쪽 오늘의 구조체. 69~70장 보충과 연결.");
}

// ---------- S47 완주 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T4", title: "\"위에서 아래로\" 완주 — 4~7주 한 그림", n: 52, total: T, weekLabel: WK });
  const steps = [
    ["SQL 텍스트", "SELECT b FROM t\nWHERE a=2", "입력", C.tint2],
    ["토큰 (4주)", "SELECT·ID·…\nsqlite3GetToken", "tokenize.c", LAYERS[1].c],
    ["Select 트리 (5주)", "Expr(TK_EQ) 등\nparse.y · Lemon", "parse.c", LAYERS[2].c],
    ["명령어 (6주)", "AddOp3 → aOp[]\n10줄", "vdbeaux.c·expr.c", LAYERS[3].c],
    ["실행 (7주)", "sqlite3VdbeExec\n→ r[2] 출력", "vdbe.c", VDC],
  ];
  const bw2 = 2.34, gap2 = 0.16, y0 = 2.0;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw2 + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw2, h: 2.3, rectRadius: 0.09, fill: { color: st[3] }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.14, y: y0 + 0.16, w: bw2 - 0.28, h: 0.62, fontFace: F, fontSize: 12.5, bold: true, color: st[3] === C.tint2 ? C.primDeep : (st[3] === VDC ? VTX : C.white), margin: 0 });
    s.addText(st[1], { x: x + 0.14, y: y0 + 0.84, w: bw2 - 0.28, h: 0.85, fontFace: MONO, fontSize: 9.5, color: st[3] === C.tint2 ? C.muted : (st[3] === VDC ? VTX3 : "EAF2FB"), margin: 0 });
    s.addText(st[2], { x: x + 0.14, y: y0 + 1.8, w: bw2 - 0.28, h: 0.32, fontFace: MONO, fontSize: 9, bold: true, color: st[3] === C.tint2 ? C.primMid : (st[3] === VDC ? VTX2 : "FFE3B0"), margin: 0 });
    if (i < 4) arrow(p, s, x + bw2 + 0.01, y0 + 1.15, x + bw2 + gap2 - 0.01, y0 + 1.15, { width: 2.25 });
  });
  rows3(p, s, [
    { lead: "각 단계의 산출물이 다음 주차의 입력", desc: "토큰→트리→명령어→행 — 오늘로 이 변환의 마지막 칸이 채워졌다" },
  ], { y: 4.65, rowH: 0.9 });
  band(p, s, "다음 주(8주)는 이 그림 전체를 한 장으로 되돌려준다 — 중간 정리의 재료", { y: 5.9 });
  s.addNotes("기준 그림 7호(통합판) — 8주 3장·15주에서 라벨 확대 재생.");
}

// ---------- S48 지금까지 못 한 질문
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T2", title: "\"SeekRowid 안에서는?\" — 남은 질문 목록", n: 53, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "SeekRowid 안에서", desc: "sqlite3BtreeTableMoveto의 페이지 하강·이진탐색 — 10주" },
    { lead: "트랜잭션은 언제 디스크로", desc: "sqlite3BtreeBeginTrans·커밋 저널 — 11주" },
    { lead: "왜 하필 rowid 경로인가", desc: "플래너의 비용 선택 — 9주 (오늘은 \"규칙\"이었다)" },
  ], { rowH: 1.15 });
  band(p, s, "위→아래로 내려온 질문 3개가 9~12주의 목차 — 다음 주 중간 정리에서 전체 지도 재생", { y: 5.5 });
  s.addNotes("열린 질문을 명시적으로 남기는 장치 — 25·22장 예고의 질문 형식 전환.");
}

// ---------- D5 섹션: 실증 — gdb 한 걸음씩 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 5, title: "실증 — gdb 한 걸음씩", bridge: "재진입 구조를 이해했다", q: "pc와 레지스터를 눈으로 보이게 하자", n: 54, total: T, weekLabel: WK });
}

// ---------- S49 시연 안내
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 안내 — week07.gdb로 vm 속으로", n: 55, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.5, size: 12,
    lines: [
      "$ gdb --quiet --command=week07.gdb ./build/sqlite3",
      "  (week07.gdb 내용 — 사전 세팅)",
      "  break sqlite3VdbeExec",
      "  run :memory: \"SELECT b FROM t WHERE a=2;\"",
      "  display pOp->opcode",
      "  display p->aMem[1].u.i",
    ],
  });
  card(p, s, { x: MAR, y: 4.5, w: 6.0, h: 1.65, fill: C.accentSoft, title: "전제 1 — -O0 빌드", body: "20장 — switch가 점프 테이블이면\nnext가 안 보인다", tY: 4.7, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.5, w: 6.03, h: 1.65, fill: C.tint2, title: "전제 2 — EXPLAIN 상시 대조", body: "한쪽 화면에 10줄 표 — 표시와\naddr을 맞춰 가며", tY: 4.7, ts: 14.5 });
  band(p, s, "목표: \"EXPLAIN 한 줄 = case 하나\"를 손으로 확인한다", { y: 6.35 });
  s.addNotes("gdb는 스크립트 파일로 완결(비대화) — 화면엔 구조만(1주 50장 원칙).");
}

// ---------- S50 시연 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ① — display pOp->opcode, 한 명령씩 next", n: 56, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.9, size: 12,
    lines: [
      "(gdb) display pOp->opcode",
      "1: pOp->opcode = 125        # OP_Init",
      "(gdb) next",
      "1: pOp->opcode = 118        # OP_Transaction (8번지)",
      "(gdb) next",
      "1: pOp->opcode = 90         # OP_Goto (9번지)",
    ],
  });
  rows3(p, s, [
    { lead: "숫자는 빌드마다 다르다", desc: "OP_ 번호는 mkopcodeh.tcl이 정한다 — display가 이름 대신 숫자를 찍는 이유 (18장)" },
    { lead: "이름으로 확인", desc: "printf \"%s\", sqlite3OpcodeName(pOp->opcode) — opcodes.c의 이름 배열" },
  ], { y: 4.85, rowH: 0.95 });
  s.addNotes("출력 값은 예시(빌드에 따라 상이) — 구조만 실제. 숫자가 아니라 이름으로 기록.");
}

// ---------- S51 시연 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ② — Init→OpenRead 구간, EXPLAIN과 병행", n: 57, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.7, size: 12,
    lines: [
      "(gdb) next                  # Init: p2=8 점프 확인",
      "1: pOp->opcode = ...        # → 8 Transaction",
      "(gdb) next",
      "1: pOp->opcode = ...        # 9 Goto → 1 OpenRead",
      "(gdb) print pOp->p2",
      "$3 = 2                      # 루트 페이지 2 (23장)",
    ],
  });
  rows3(p, s, [
    { lead: "관찰 포인트", desc: "실행 순서가 addr 순(0,1,2..)이 아니다 — 0→8→9→1→3→… (Init의 점프 덕분)" },
    { lead: "EXPLAIN 표와 맞추기", desc: "화면 왼쪽 표에 현재 addr 표시 — 이것이 오늘 시연의 성취 물증" },
  ], { y: 4.65, rowH: 0.95 });
  s.addNotes("실행 순서 역전 관찰이 하이라이트 — 30장 대응 표의 살아 있는 증명.");
}

// ---------- S52 시연 ③
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ③ — print p->aMem[1], 레지스터 관찰", n: 58, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.7, size: 12,
    lines: [
      "(gdb) print p->aMem[1]",
      "$4 = {u = {i = 2}, z = 0x0, n = 0,",
      "      flags = 4, enc = 1 '...', ...}",
      "(gdb) print p->aMem[2].flags   # Column 직후",
      "$5 = 516                       # 0x0204 = Str|Term",
    ],
  });
  rows3(p, s, [
    { lead: "r[1]의 정체", desc: "u.i=2, flags=4(MEM_Int) — OP_Integer가 남긴 흔적 그대로 (24장)" },
    { lead: "r[2]는 문자열", desc: "b TEXT 컬럼 — MEM_Str 계열 비트 — 다음 장에서 판독" },
  ], { y: 4.65, rowH: 0.95 });
  s.addNotes("flags=4는 MEM_Int=0x0004 실측 의미. 516=0x204는 Str(0x2)|Term(0x200).");
}

// ---------- S53 시연 ④
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ④ — Mem flags 판독 (14장 표 활용)", n: 59, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.5, size: 12,
    header: "flags 판독 훈련 — 16진수로 읽기",
    lines: [
      "flags = 4       →  0x0004  MEM_Int         r[1]=2",
      "flags = 516     →  0x0204  MEM_Int|MEM_Term",
      "flags = 0x0002  →  MEM_Str                r[2]",
      "flags = 0x0001  →  MEM_Null",
      "flags = 0       →  MEM_Undefined (reset 직후)",
    ],
    hl: [0, 1],
  });
  rows3(p, s, [
    { lead: "왜 10진수로 나오나", desc: "gdb 기본 출력이 10진수 — p/x 로 16진 전환하면 표와 바로 대조" },
    { lead: "겹쳐 있는 비트", desc: "값 종류(Str·Int·Null)와 소유(Dyn·Ephem)·편의(Term) 비트가 한 int에 공존 (13장)" },
  ], { y: 4.5, rowH: 0.95 });
  s.addNotes("MEM_IntReal 0x20·TypeMask 0x0dbf까지 익히면 10주 serial type 해석 준비 끝.");
}

// ---------- S54 시연 ⑤
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ⑤ — next vs step, 함수 안으로 안 들어가기", n: 60, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.3, size: 12,
    lines: [
      "(gdb) next    # OP_SeekRowid 라인 통과",
      "              # → sqlite3BtreeTableMoveto 내부는 건너뜀",
      "(gdb) step    # 들어가고 싶으면 step",
      "              # → ⑥ B-Tree 세계 (10주에 개장)",
    ],
  });
  rows3(p, s, [
    { lead: "오늘은 next 중심", desc: "①~⑤계층의 이야기 — 아래 계층은 문(pCursor) 앞에서 멈춘다 (7장)" },
    { lead: "step을 누르는 순간", desc: "10주의 브레이크포인트 sqlite3BtreeTableMoveto — 오늘 25장에서 본 그 호출" },
  ], { y: 4.3, rowH: 0.95 });
  band(p, s, "관찰 범위를 아는 것도 실력 — 계층 경계가 디버거 조작 규칙이 된다", { y: 6.25 });
  s.addNotes("next/step 대비로 계층 개념을 손으로 체감 — 10주 예고 마무리.");
}

// ---------- S55 회수
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "돌아와서 — 표와 case가 전부 일치했나", n: 61, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 12.33, h: 1.35, fill: C.tint, title: "질문: EXPLAIN 10줄 중 gdb로 직접 밟은 줄은? 놓친 줄이 있다면 어디?", tY: 2.0, ts: 17 });
  rows3(p, s, [
    { lead: "일치한 것", desc: "Init·Transaction·Goto·OpenRead·Integer·SeekRowid·Column·ResultRow·Halt — 실행 순서까지" },
    { lead: "밟기 어려웠던 것", desc: "Explain(2번지) — 실행 아닌 계획 문자열, EQP 출력용 (30장 표의 빈칸)" },
    { lead: "결론", desc: "\"EXPLAIN 한 줄 = case 하나\" — 오늘의 명제가 관찰로 확정" },
  ], { y: 3.45, rowH: 1.0 });
  s.addNotes("회수 질문. Explain case는 EQP 전용 — 40장과 연결.");
}

// ---------- S56 핵심 3문장
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 62, total: T, weekLabel: WK });
  const stmts = [
    ["레지스터 머신이다", "aOp(프로그램) · aMem(레지스터) · 번호(r[1])로 피연산자 지정"],
    ["큰 switch 하나다", "sqlite3VdbeExec — 명령어 하나 = case 하나, case 198개"],
    ["커서가 유일한 문이다", "apCsr[] → BtCursor — VDBE 아래로 가는 길은 이것뿐"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 표지의 핵심 메시지와 동일 문장.");
}

// ---------- S57 Vdbe 요약 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "한 장 요약 — 구조체 · 루프 · 재진입", n: 63, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 3.95, h: 3.3, fill: C.tint, title: "구조체", ts: 18, tY: 2.05 });
  s.addText("Vdbe\naOp[] 프로그램\naMem[] 레지스터\napCsr[] 커서\npc 위치", { x: MAR + 0.28, y: 2.75, w: 3.4, h: 2.2, fontFace: F, fontSize: 13, color: C.muted, margin: 0, lineSpacingMultiple: 1.35 });
  card(p, s, { x: 4.69, y: 1.8, w: 3.95, h: 3.3, fill: C.tint, title: "루프", ts: 18, tY: 2.05 });
  s.addText("for(pOp=&aOp[pc];\n    1; pOp++)\nswitch(pOp->opcode)\n점프는 &aOp[p2-1]", { x: 4.97, y: 2.75, w: 3.4, h: 2.2, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.35 });
  card(p, s, { x: 8.88, y: 1.8, w: 3.95, h: 3.3, fill: C.tint, title: "재진입", ts: 18, tY: 2.05 });
  s.addText("ResultRow → SQLITE_ROW\np->pc 저장 후 return\n다음 step은 pc부터\nreset: rewind pc=-1", { x: 9.16, y: 2.75, w: 3.4, h: 2.2, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.35 });
  band(p, s, "9장 그림 · 19장 골격 · 32장 타임라인의 3패널 압축 — 다음 주 통합판의 부품", { y: 5.55 });
  s.addNotes("요약 그림. 세 패널 = 오늘 덱의 3개 블록(구조체/실행기/재진입·reset).");
}

// ---------- S58 다음 주 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 중간 정리 + 첫 확장: 함수 추가", n: 64, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "완주 그림 재생", desc: "4~7주 통합판(47장)을 한 장으로 — 중간고사 범위(1~7주)의 지도" },
    { lead: "첫 변경 — hello() 함수", desc: "OP_Function case(37장)에 우리 함수 심기 — 등록만 하면 경로는 무료" },
    { lead: "Ⅱ구간의 마지막 주", desc: "위→아래로 끝 — 9주부터는 아래→위로 (66장)" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.3, w: 12.33, h: 1.05, fill: C.accentSoft, title: "미리 해볼 것: SELECT abs(-1); 과 SELECT hello(); — 두 결과를 비교해 오기", tY: 5.55, ts: 15 });
  s.addNotes("8주 예고. 두 번째 항목이 확장점 시연(6주 37장 예고의 회수).");
}

// ---------- S59 읽어볼 것
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 65, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "vdbe.c — 골격과 case 8개", desc: "903행 서두 · 988행 for · 1071행 switch + 오늘 본 case 9개를 직접 찾아가기" },
    { lead: "vdbeaux.c — AddOp3·Reset", desc: "6주가 쓰고 7주가 읽는 배열의 반대쪽 — 2662행 MakeReady" },
    { lead: "vdbemem.c — 형 변환", desc: "34장 표의 함수 7개 중 sqlite3ValueText부터 — 8주 sqlite3_value 직전 예습" },
  ], { rowH: 1.15 });
  band(p, s, "세 파일 모두 \"함수명으로 찾아가기\" — vdbe.c는 통독 금지, 발취 재방문", { y: 5.6 });
  s.addNotes("대형 파일 읽기 전략(2주 42장)의 반복 적용.");
}

// ---------- S60 정독 과제
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — 스캔 쿼리 EXPLAIN에 다이어그램", n: 66, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 0.85,
    lines: [
      "$ sqlite3 wk7.db \"EXPLAIN SELECT b,c FROM t WHERE b>'x' ORDER BY c;\"",
    ],
  });
  rows3(p, s, [
    { lead: "과제", desc: "출력의 모든 줄을 36장 뼈대(Rewind→…→Next) 위에 배치한 다이어그램으로" },
    { lead: "검산", desc: "SorterOpen·OrderBy 등 낯선 opcode가 어느 커서 종류(39장)를 쓰는지 표시" },
    { lead: "다음 주 첫 5분", desc: "두 명 발표 — 8주 중간 정리의 워밍업" },
  ], { y: 2.85, rowH: 1.05 });
  band(p, s, "EXPLAIN을 \"읽는\" 것에서 \"그리는\" 것으로 — 9주 플래너 독해의 직전 단계", { y: 6.15 });
  s.addNotes("새 opcode가 나와도 커서/레지스터/점프 3축으로 무너지지 않는지가 채점 기준.");
}

// ---------- S61 명령어 카드 배포
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "명령어 카드 20장 배포 — 상용 opcode", n: 67, total: T, weekLabel: WK });
  const cards20 = [
    "Init", "Transaction", "OpenRead/Write", "Close", "Integer",
    "Int64", "String8", "Null", "Goto", "IfNotZero",
    "SeekRowid", "NotExists", "Column", "MakeRecord", "ResultRow",
    "Halt", "Rewind", "Last", "Next/Prev", "Function",
  ];
  const today = ["Init", "Transaction", "OpenRead/Write", "Integer", "SeekRowid", "Column", "ResultRow", "Halt", "Goto", "Rewind", "Next/Prev"];
  cards20.forEach((op, i) => {
    const x = MAR + (i % 5) * 2.52, y = 1.75 + Math.floor(i / 5) * 1.02;
    const hot = today.includes(op);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.35, h: 0.88, rectRadius: 0.07, fill: { color: hot ? C.accentSoft : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(op, { x: x + 0.1, y, w: 2.15, h: 0.88, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: hot, color: hot ? C.accentText : C.primDeep, margin: 0 });
  });
  s.addText("주황 배경 11종 = 오늘 다룬 것 (9종 + 스캔의 Rewind·Next)", { x: MAR, y: 5.85, w: 7, h: 0.3, fontFace: F, fontSize: 11.5, color: C.accentText, margin: 0 });
  band(p, s, "191개 중 20장 — 카드 뒷면은 case 라인 번호와 인자 규칙 (인쇄 배포)", { y: 6.25 });
  s.addNotes("새 자산: 명령어 카드 20장. 8주 Function 카드 확장, 10주 B-Tree 카드와 짝.");
}

// ---------- S62 중간고사 범위 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "중간고사 범위 — 1~7주", n: 68, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["구간", "주차", "핵심 산출물"],
    colW: [3.0, 3.3, 6.03],
    rows: [
      ["Ⅰ 들어가기", "1~3주", "빌드 방법 · 8계층 그림 · 쿼리 일生 추적"],
      ["Ⅱ 위→아래 (상)", "4~5주", "토큰 → Select 트리"],
      ["Ⅱ 위→아래 (하)", "6~7주", "EXPLAIN 확정판 → opcode↔case 대응판"],
    ],
    rowH: 0.72, fs: 13,
  });
  card(p, s, { x: MAR, y: 4.85, w: 12.33, h: 1.1, fill: C.accentSoft, title: "유형 예고: EXPLAIN 읽기 · 호출 경로 그리기 · 구조체 필드 역할 — 다음 주 2장에서 세부 안내", tY: 5.1, ts: 15 });
  s.addNotes("8주 13~14장(준비 전략)과 직결 — 오늘은 범위 확정만.");
}

// ---------- S63 질의
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 — switch의 바다, 첫인상", n: 69, total: T, weekLabel: WK });
  s.addText("9,573줄 중\n약 8,400줄이\nswitch 안에.", { x: MAR, y: 1.85, w: 5.4, h: 2.6, fontFace: F, fontSize: 36, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("vdbe.c 실측 — 1071행 switch부터 9516행까지", { x: MAR + 0.05, y: 4.55, w: 5.4, h: 0.35, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "공포인가, 절제인가", desc: "거대하지만 모든 case가 같은 문법(레지스터·커서·점프) — 통일성이 크기를 이긴다" },
    { lead: "읽기 전략의 재확인", desc: "통독 대신 \"필요한 case만\" — 오늘 9개가 그 증명" },
  ], { x: 6.2, y: 1.9, w: 6.6, rowH: 1.3 });
  band(p, s, "다음 주 이 그림 전체를 한 장으로 되돌려본다 — 그때 다시 이 질문으로", { y: 5.9 });
  s.addNotes("switch 몸체 규모는 실측(1071~9516행) 계산. 9,573줄은 2주 실측과 동일.");
}

// ---------- S64 시연 스크립트 배포
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "week07.gdb 공개 — 스크립트 전문", n: 70, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 4.3, size: 11.5,
    lines: [
      "# week07.gdb — VDBE 시연 사전 세팅",
      "set pagination off",
      "set confirm off",
      "break sqlite3VdbeExec",
      "run :memory: \"CREATE TABLE t(a INTEGER PRIMARY KEY,b TEXT);",
      "    INSERT INTO t VALUES(2,'x'); SELECT b FROM t WHERE a=2;\"",
      "display pOp->opcode",
      "display p->aMem[1].u.i",
      "display p->pc",
      "# 진행: next — 49~54장 순서대로",
    ],
  });
  s.addNotes("배포물. gdb -x week07.gdb 로 재현 — 비대화 실행 규칙 준수.");
}

// ---------- S65 8계층 점검
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "8계층 점검 — 위 5계층 완주", n: 71, total: T, weekLabel: WK });
  layerStack(p, s, { y0: 2.0, hl: [0, 1, 2, 3, 4] });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.35, y: 1.42, w: 1.42, h: 0.44, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("⑤ 완주", { x: 11.35, y: 1.42, w: 1.42, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 12, bold: true, color: C.white, margin: 0 });
  s.addNotes("①~⑤ 점등 — 9주부터 아래(⑥~⑧)부터 올라온다. 2주 확정 색 규칙 그대로.");
}

// ---------- S66 다음 주가 전환점
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주가 전환점 — 위→아래 끝, 아래→위 시작", n: 72, total: T, weekLabel: WK });
  s.addShape(p.shapes.LINE, { x: 2.0, y: 3.6, w: 4.4, h: 0, line: { color: VDC, width: 4, endArrowType: "triangle" } });
  s.addText("Ⅱ 위→아래 (4~8주)\nSQL → 바이트코드", { x: 2.0, y: 2.35, w: 4.4, h: 1.0, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 7.0, y: 3.6, w: 4.4, h: 0, line: { color: LAYERS[5].c, width: 4, beginArrowType: "triangle" } });
  s.addText("Ⅲ 아래→위 (9~12주)\n디스크 → 쿼리 결과", { x: 7.0, y: 2.35, w: 4.4, h: 1.0, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.OVAL, { x: 6.28, y: 3.34, w: 0.52, h: 0.52, fill: { color: C.accent }, line: { color: C.white, width: 2 } });
  rows3(p, s, [
    { lead: "관점이 뒤집힌다", desc: "파일 포맷·페이지·저널에서 올라와 다시 EXPLAIN을 만난다 — 같은 코드, 반대 방향 읽기" },
    { lead: "오늘이 곧 밑천", desc: "커서 문(7장)·serial type 예고(26장)·트랜잭션(22·44장)이 9~11주의 입구" },
  ], { y: 4.25, rowH: 1.0 });
  band(p, s, "양방향을 다 읽어야 EXPLAIN의 모든 줄이 닫힌다 — 15주의 약속", { y: 6.3 });
  s.addNotes("전환점 그림 — 화살표 방향만 다른 같은 계층. 8주는 완주·확장, 9주부터 하향 재시작.");
}

// ---------- S67 요약 퀴즈
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "요약 퀴즈 — 실행 순서대로 배열하라", n: 73, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.0, size: 12.5,
    lines: [
      "$ sqlite3 :memory: \"EXPLAIN SELECT b FROM t WHERE a=2;\"",
      "# 섞인 카드를 실행 순서대로 배열하시오",
    ],
  });
  const shuffled = ["Halt", "Init", "Column", "Transaction", "Goto", "Integer", "OpenRead", "ResultRow", "SeekRowid"];
  shuffled.forEach((op, i) => {
    const x = MAR + (i % 5) * 2.52, y = 2.95 + Math.floor(i / 5) * 1.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.35, h: 0.84, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(op, { x, y, w: 2.35, h: 0.84, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  });
  card(p, s, { x: MAR, y: 5.15, w: 12.33, h: 1.1, fill: C.accentSoft, title: "정답 힌트: Init의 p2부터 읽어라 — addr 순이 아니라 실행 순서(0→8→9→1→3→4→5→6→7)", tY: 5.4, ts: 14.5 });
  s.addNotes("30장 대응판·51장 관찰의 종합 퀴즈. 카드 인쇄 버전으로도 사용.");
}

// ---------- S68 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "명령어는 실행됐다 — 이제 통합과 확장", n: 74, total: T, weekLabel: WK });
  s.addText("다음 주: 중간 정리 + 첫 변경 — SQL 함수 추가", { x: MAR, y: 1.9, w: 10.5, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· EXPLAIN 10줄, 전부 case로 닿았다 (30장 대응판)\n· 재진입 구조 — pc·aMem이 힙에 산다\n· 다음 주: OP_Function에 hello() 심기", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: 중간 정리와 첫 변경", { x: MAR, y: 4.3, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("7 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("8주 표지 예고 — 중간 정리·함수 추가. 오늘 산출물(opcode↔case 대응판) 전달.");
}

// ---------- S69 보충: sqlite3_stmt와 Vdbe
{
  const s = p.addSlide();
  frame(p, s, { block: "보충", type: "T2", title: "보충 — sqlite3_stmt의 실체는 Vdbe다", n: 75, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.9, size: 11.5,
    header: "src/vdbeInt.h : struct Vdbe 주석 455행 · v3.54.1",
    lines: [
      "/**",
      "** The \"sqlite3_stmt\" structure pointer that is",
      "** returned by sqlite3_prepare() is really a pointer",
      "** to an instance of this structure.",
      "**/",
      "struct Vdbe {",
      "  sqlite3 *db;   /* The database connection */",
    ],
    hl: [1, 2, 3],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.tint, title: "2주 4장 회수", body: "불투명 타입 4개 중 stmt의 정체 —\n오늘 밝혀졌다", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.75, fill: C.tint2, title: "캐스트 한 줄", body: "columnMem의 (Vdbe*)pStmt (33장) —\n타입 체계 밖의 내부 합의", tY: 3.7, ts: 14.5 });
  band(p, s, "prepare가 반환한 핸들은 곧 vm — \"stmt를 step한다\"는 \"vm을 한 칸 진행한다\"", { y: 5.45 });
  s.addNotes("vdbeInt.h:455 주석 원문 인용. value=Mem(13장)과 같은 이중 이름 구조.");
}

// ---------- S70 보충: prepared statement의 경계 (dark 마무리 + 버전 배지)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "보충", type: "T2", title: "보충 — prepared statement의 경계", n: 76, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.3, h: 2.8, size: 11.5,
    header: "sqlite3.h : close 규약 주석 (326행) · v3.54.1",
    lines: [
      "** Ideally, applications should finalize all",
      "** prepared statements ... prior to attempting",
      "** to close the object.",
      "** ^If the database connection is associated",
      "** with unfinalized prepared statements ...",
      "** then sqlite3_close() will leave the database",
      "** connection open and return [SQLITE_BUSY].",
    ],
    hl: [5, 6],
  });
  card(p, s, { x: 8.05, y: 1.7, w: 4.78, h: 1.65, fill: C.darkPanel, title: "소유권", body: "stmt는 연결의 소유물 — finalize가\n먼저 (2주 47장)", tY: 1.9, ts: 14.5, titleColor: C.white, bodyColor: C.onDarkMut });
  card(p, s, { x: 8.05, y: 3.5, w: 4.78, h: 1.65, fill: C.darkPanel, title: "스레드", body: "stmt는 한 번에 한 스레드 —\n연결 뮤텍스가 지키는 계약", tY: 3.7, ts: 14.5, titleColor: C.white, bodyColor: C.onDarkMut });
  s.addText("다음 주 — 중간 정리와 첫 변경: SQL 함수 추가", { x: MAR, y: 5.3, w: 8, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.55, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.72, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.18, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("70장 다크 마무리 — 문서 인용으로 소유권·스레드 규약 정리, 버전 배지로 덱 종결.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week07_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 70 slides"));
