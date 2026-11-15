// week15 deck — SQLite 소스 분석 강의 15주차 (72장)
// 15주 — 종합: 세 번의 변경, 그리고 다른 코드베이스 (전체 완주 · 재사용 중심)
// 새 코드 발췌 없음(재사용 덱). 함수명은 3.54.1 git grep으로 존재 확인:
//   sqlite3GetToken·sqlite3RunParser·keywordCode·sqlite3Select·sqlite3ExprCode·sqlite3WhereBegin
//   sqlite3VdbeExec·sqlite3BtreeTableMoveto·sqlite3PagerGet·unixRead·helloFunc(DOKDO/week04·week08 패치 재인용)
// 안 다룬 파일 5종 ls src/ 존재 확인: trigger.c(1581)·alter.c(3118)·window.c(3118)·pcache1.c(1287)·mutex_*.c(4종)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "15주 — 종합: 세 번의 변경, 그리고 다른 코드베이스";

const lib = makeLib(p, { week: 15, foot: "SQLite 소스 분석 · 15주 — 종합", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh, bu = lib.bu;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;
const LAYERS = lib.LAYERS;

// ============================================================ 공통 헬퍼 (이 덱 전용)
// [그림 C] 쿼리 하나의 일생 — 7단계 파이프라인 (판: full=전체 라벨 / comp=3판 비교용 축소)
// stage = [이름, 계층index(0-7), 주차라벨, 함수라벨[]]
const STAGES = [
  ["텍스트\n(SQL 문장)", 0, "3주", ["shell_exec()", "sqlite3_prepare_v2()", "sqlite3_step()"]],
  ["토큰 배열", 1, "4주", ["sqlite3GetToken()", "keywordCode()", "sqlite3RunParser()"]],
  ["Select·Expr\n트리", 2, "5주", ["parse.y 규칙", "sqlite3Select()", "lemon → ★parse.c"]],
  ["VDBE\n바이트코드", 4, "6·9주", ["sqlite3ExprCode()", "sqlite3WhereBegin()", "sqlite3VdbeAddOp3()"]],
  ["커서 이동", 5, "7·10주", ["sqlite3VdbeExec()", "OP_SeekRowid", "sqlite3Btree", "TableMoveto()"]],
  ["페이지 버퍼", 6, "11주", ["sqlite3PagerGet()", "getPageNormal()", "pcache 적중"]],
  ["pread(2)", 7, "12주", ["unixRead()", "xRead", "pMethods"]]
];
function figC(s, o) {
  // o = { y0, bw, bh, labelMode:"all"|"none"|"half", chip:true, mono:라벨폰트 }
  const y0 = o.y0, bw = o.bw, bh = o.bh, n = 7;
  const gap = (W - 2 * M - n * bw) / (n - 1);
  const lfs = o.lfs || 9;
  STAGES.forEach(function (st, i) {
    const x = M + i * (bw + gap), cx = x + bw / 2, L = LAYERS[st[1]];
    const muted = o.labelMode === "half" && i >= 5;      // 8주 판: 마지막 2칸 아직
    if (o.chip) {
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + bw / 2 - 0.42, y: y0, w: 0.84, h: 0.3, rectRadius: 0.05, fill: { color: C.ink } });
      s.addText(st[2], { x: x + bw / 2 - 0.42, y: y0, w: 0.84, h: 0.3, align: "center", valign: "middle", fontSize: 10.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    }
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y0 + 0.4, w: bw, h: bh, rectRadius: 0.05, fill: { color: muted ? C.tint2 : L[3], transparency: muted ? 0 : 84 }, line: { color: muted ? C.lineC : L[3], width: 1.1 } });
    s.addText(st[0], { x: x + 0.03, y: y0 + 0.4, w: bw - 0.06, h: bh, align: "center", valign: "middle", fontSize: o.bfs || 13, bold: true, fontFace: KR, color: muted ? C.mut : C.txt, lineSpacingMultiple: 1.02, margin: 0 });
    if (i < n - 1) arrowR(s, x + bw + 0.02, y0 + 0.4 + bh / 2, gap - 0.05);
    if (o.labelMode === "all") {
      const items = st[3].map(function (t) { return { text: t, options: { breakLine: true, color: C.mut } }; });
      s.addText(items, { x: cx - bw / 2 - gap / 2 + 0.02, y: y0 + 0.4 + bh + 0.08, w: bw + gap - 0.04, h: 1.0, align: "center", fontSize: lfs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.12, margin: 0 });
    } else if (o.labelMode === "half" && i < 5) {
      const items = st[3].slice(0, 2).map(function (t) { return { text: t, options: { breakLine: true, color: C.mut } }; });
      s.addText(items, { x: cx - bw / 2 - gap / 2 + 0.02, y: y0 + 0.4 + bh + 0.08, w: bw + gap - 0.04, h: 0.7, align: "center", fontSize: lfs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.12, margin: 0 });
    }
  });
}

// 미니 8계층 스택 — hl: 강조(뚫은) 계층 index 배열
function miniStack(s, x, y, w, hl, fs) {
  const rh = 0.295, gy = 0.048;
  LAYERS.forEach(function (L, i) {
    const on = hl.indexOf(i) >= 0, yy = y + i * (rh + gy);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: yy, w: w, h: rh, rectRadius: 0.035, fill: { color: on ? C.accSoft : C.tint2 }, line: { color: on ? C.acc : C.lineC, width: on ? 1.2 : 0.6 } });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.05, y: yy + 0.05, w: 0.2, h: 0.2, rectRadius: 0.02, fill: { color: on ? C.acc : L[3] } });
    s.addText(String(i + 1), { x: x + 0.05, y: yy + 0.05, w: 0.2, h: 0.2, align: "center", valign: "middle", fontSize: 8, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(L[0], { x: x + 0.32, y: yy, w: w - 1.5, h: rh, fontSize: fs || 10.5, bold: on, fontFace: KR, color: on ? "7A4A05" : C.mut, valign: "middle", margin: 0 });
    s.addText(on ? "▣ 여기" : "", { x: x + w - 1.15, y: yy, w: 1.1, h: rh, align: "right", fontSize: 9.5, bold: true, fontFace: KR, color: on ? C.acc : C.mut, valign: "middle", margin: 0 });
  });
}

// 3열 카드 (지도·진입점·쉬운 변경 / 일반 카드)
function triCards(s, its, y, h) {
  its.forEach(function (it, i) {
    const x = M + i * 4.1525, w = 3.95;
    card(s, x, y, w, h, it[3] ? C.accSoft : C.tint2, it[3] ? C.acc : C.lineC);
    s.addText(it[0], { x: x + 0.24, y: y + 0.16, w: w - 0.48, h: 0.34, fontSize: 12.5, bold: true, fontFace: KR, color: it[3] ? C.acc : C.pri, charSpacing: 1.5, margin: 0 });
    s.addText(it[1], { x: x + 0.24, y: y + 0.55, w: w - 0.48, h: 0.5, fontSize: 15.5, bold: true, fontFace: it[4] ? MONO : KR, color: C.txt, margin: 0 });
    s.addText(it[2], { x: x + 0.24, y: y + 1.12, w: w - 0.48, h: h - 1.3, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, valign: "top", margin: 0 });
  });
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 제목 (다크 · 마지막 덱)
  const s = newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스 · 마지막 덱", { x: M, y: 1.66, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("종합 — 세 번의 변경,\n그리고 다른 코드베이스", { x: M, y: 2.08, w: 10.6, h: 1.95, fontSize: 44, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.05, margin: 0 });
  s.addText("15주 — 이제 이 그림의 모든 단어를 안다 · ①~⑧ 전체 완주", { x: M, y: 4.12, w: 9.4, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("재사용 슬라이드 중심 — [그림 C] 완성판 · 확장점 3종 종합 · 방법론 일반화(Lua·Redis·커널)    |    시연: 4·8·12주 재시연", { x: M, y: 5.70, w: 11.9, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("15", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("마지막 덱. 오늘의 성격: 새 코드 발췌 없음 — 15주 자산을 다시 배치하는 종합. 세 축: 쿼리 일생 완성판(그림 C 전 라벨) / 세 변경 재시연과 확장점 공통점 / 방법론의 다른 코드베이스 이식.");
})();

(function () { // 2. 그림 A — 완주
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 완주", type: "T1 로드맵" });
  diagramA(s, 15);
  noteChip(s, M, 6.42, 11.4, "P1 들어가기(1~3) → P2 위에서 아래로(4~8) → P3 아래에서 위로(9~12) → P4 엽과 종합(13~15) — 네 페이즈가 전부 닫히는 유일한 주.");
  s.addNotes("1주의 □ 하나가 드디어 15개. 9주의 방향 전환(↓→↑), 13주의 '계층 옆' 전환도 이 그림에서 짚어 주기. 61장에서 같은 그림이 회고판으로 재등장.");
})();

(function () { // 3. 그림 B — 전체 (완주 점검)
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "8계층 완주 — 각 계층의 담당 주 점검", type: "T1 로드맵" });
  diagramB(s, [], "① Interface 2~3주 · ② Tokenizer 4주 · ③ Parser 5주 · ④ Code Gen 6·8·9·13주 · ⑤ VDBE 7주 · ⑥ B-Tree 10주 · ⑦ Pager 11주 · ⑧ VFS 12주 — 오른쪽 주차 번호가 곧 이 수업의 목차였다.");
  s.addNotes("완주판은 강조 없는 판 — 계층 전부를 같은 눈높이로. 각 계층을 '누가 위·아래인지'와 함께 한 바퀴 복창. 55장에서 전 계층 강조판(색 채움)으로 다시 등장한다고 예고.");
})();

(function () { // 4. 오늘의 목표 + weekTrack
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "오늘의 목표 3가지 — 종합의 날", type: "T1 로드맵" });
  const goals = [
    ["01", "전체 복습", "쿼리 하나의 일생 [그림 C]\n완성판 — 3주의 무라벨 판이\n전 라벨 판으로 완성"],
    ["02", "확장점 3종의 공통점", "키워드(4주) → 함수(8주) →\nVFS(12주) 세 변경 재시연 —\n테이블·포인터·생성기"],
    ["03", "방법론의 이식", "지도→진입점→계층→변경을\nLua · Redis · 리눅스 커널에\n적용해 본다"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.75, h = 3.3;
    card(s, x, y, w, h, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.85, fontSize: 46, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.2, w: w - 0.56, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.72, w: w - 0.5, h: 1.4, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  weekTrack(s, 15, "15주차 — P4 완결: 엽과 종합. 15개 주차 전부 완주.");
  s.addNotes("목표 선언. 마지막 30분은 기말 안내(51장)와 읽을거리(52~53장). 지난주(14주)가 넘겨준 것: '코드+테스트+커밋이 하나의 유닛' — 오늘 그 관점으로 전체를 다시 본다.");
})();

// ============================================================ 쿼리 일생 완성판 (5~13)
(function () { // 5. [그림 C] 완성판
  const s = newSlide();
  chrome(s, { kicker: "종합 · 복습", title: "[그림 C] 쿼리 하나의 일생 — 완성판 (전체 라벨)", type: "T4 구조" });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y: 1.42, w: 6.53, h: 0.46, rectRadius: 0.05, fill: { color: C.ink } });
  s.addText("SELECT b FROM t WHERE a = 2;   (예시 쿼리 — 15주 고정)", { x: 3.4, y: 1.42, w: 6.53, h: 0.46, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  figC(s, { y0: 2.06, bw: 1.5, bh: 1.06, labelMode: "all", chip: true, bfs: 13, lfs: 9 });
  noteChip(s, M, 5.62, 12.13, "박스 색 = 그 주의 무대가 된 계층색 · 아래 라벨 = 그 주의 핵심 함수. 3주에는 이 그림을 라벨 없이 받았다.");
  s.addText("파일·함수명은 3.54.1 기준", { x: M, y: 6.55, w: 11.6, h: 0.32, align: "right", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이 덱의 첫 산출물. 8개 함수(sqlite3GetToken·parse.y·sqlite3ExprCode·sqlite3WhereBegin·sqlite3VdbeExec·sqlite3BtreeTableMoveto·sqlite3PagerGet·unixRead)가 각 자리에서 다 등장. 6·9주가 바이트코드 칸에 함께 있는 이유(해석·발행 6주, 비용 선택 9주) 설명.");
})();

(function () { // 6. 같은 그림 3판 비교
  const s = newSlide();
  chrome(s, { kicker: "종합 · 복습", title: "같은 그림 3판 — 3주 / 8주 / 15주: 성장의 기록", type: "T4 구조" });
  const rows = [
    ["3주", "라벨 없는 판", "흐름만 배포 — 함수 이름 전부 ?", , C.tint2],
    ["8주", "절반 라벨", "4·5·6·7주 함수 — 아래 2칸은 미개척", "half", C.tint2],
    ["15주", "전체 라벨", "10·11·12주 채움 — 오늘 완성", "all", C.accSoft]
  ];
  rows.forEach(function (r, ri) {
    const y = 1.6 + ri * 1.78;
    card(s, M, y, 1.32, 1.5, r[4], ri === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M, y: y + 0.14, w: 1.32, h: 0.5, align: "center", fontSize: 20, bold: true, fontFace: KR, color: ri === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(r[1], { x: M, y: y + 0.68, w: 1.32, h: 0.34, align: "center", fontSize: 11, fontFace: KR, color: C.txt, margin: 0 });
    // 축소 파이프라인: 오른쪽 영역에 재그리기 (figC 대신 직접 — 라벨 없음)
    const x0 = 2.1, bw = 1.06, n = 7, gap = (12.73 - x0 - n * bw) / (n - 1);
    const halfWeeks = ["3주", "4주", "5주", "6주", "7주"]; // 8주 판 스냅샷
    STAGES.forEach(function (st, i) {
      const x = x0 + i * (bw + gap), L = LAYERS[st[1]];
      const muted = r[3] === "half" && i >= 5;
      const open = r[3] !== "all" && r[3] !== "half"; // 3주 판: 전부 연하게
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y + 0.28, w: bw, h: 0.62, rectRadius: 0.04, fill: { color: open ? C.tint2 : L[3], transparency: muted || open ? 0 : 84 }, line: { color: muted || open ? C.lineC : L[3], width: 1 } });
      s.addText(st[0].replace("\n", " "), { x: x + 0.02, y: y + 0.28, w: bw - 0.04, h: 0.62, align: "center", valign: "middle", fontSize: 9, bold: true, fontFace: KR, color: muted || open ? C.mut : C.txt, margin: 0 });
      if (i < n - 1) arrowR(s, x + bw + 0.01, y + 0.59, gap - 0.03);
      const wk = r[3] === "all" ? st[2] : (r[3] === "half" ? halfWeeks[i] : "?");
      s.addText(muted || open ? "?" : wk, { x: x - 0.12, y: y + 0.94, w: bw + 0.24, h: 0.26, align: "center", fontSize: 8.5, fontFace: MONO, color: muted || open ? C.lmut : C.mut, margin: 0 });
    });
    s.addText(r[2], { x: M + 1.52, y: y + 1.28, w: 10.6, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("같은 그림 3판: 3주(무라벨 배포판) → 8주(4~7주 절반) → 15주(전체). '성장의 기록' — 새 그림이 아니라 같은 그림이 라벨을 얻어 완성되었음이 포인트. 부록 다이어그램 재사용표의 C 항목 완결.");
})();

(function () { // 7. 복습 ① 텍스트→토큰 (4주)
  const s = newSlide();
  chrome(s, { kicker: "복습 ① · 4주", title: "텍스트 → 토큰 — 문자를 (종류, 길이)로 자른다", type: "T2 개념" });
  s.addText("SELECT b FROM t WHERE a = 2 ;", { x: M, y: 1.5, w: 12.13, h: 0.4, align: "center", fontSize: 16, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
  const toks = [["SELECT", "TK_SELECT"], ["b", "TK_ID"], ["FROM", "TK_FROM"], ["t", "TK_ID"], ["WHERE", "TK_WHERE"], ["a", "TK_ID"], ["=", "TK_EQ"], ["2", "TK_INTEGER"], [";", "TK_SEMI"]];
  const tw = 1.24, tg = 0.115, x0 = (W - 2 * M - 9 * tw - 8 * tg) / 2 + M;
  toks.forEach(function (t, i) {
    const x = x0 + i * (tw + tg), kw = t[1].indexOf("SELECT") >= 0 || (t[1] !== "TK_ID" && t[1] !== "TK_INTEGER" && t[1] !== "TK_EQ" && t[1] !== "TK_SEMI");
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 2.05, w: tw, h: 0.66, rectRadius: 0.05, fill: { color: kw ? C.accSoft : C.tint }, line: { color: kw ? C.acc : C.lineC, width: 0.8 } });
    s.addText(t[0], { x: x, y: 2.08, w: tw, h: 0.36, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(t[1], { x: x, y: 2.42, w: tw, h: 0.26, align: "center", fontSize: 9, fontFace: MONO, color: C.mut, margin: 0 });
  });
  const fns = [
    ["sqlite3GetToken()", "문자 분류표 aiClass[256] + switch — 반환은 토큰 종류와 길이뿐"],
    ["keywordCode()", "★keywordhash.h — 생성된 완전 해시, 키워드 148개 충돌 0"],
    ["sqlite3RunParser()", "토큰 하나 → 파서 하나 — 파서가 토큰을 당겨온다(pull)"]
  ];
  fns.forEach(function (f, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 3.15, w, 1.9, C.tint2, C.lineC);
    s.addText(f[0], { x: x + 0.22, y: 3.32, w: w - 0.44, h: 0.36, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(f[1], { x: x + 0.22, y: 3.74, w: w - 0.44, h: 1.15, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.35, 12.13, "토크나이저는 문법을 모른다 — 'SELECT가 명령인지 열 이름인지'는 파서(5주)의 일. 토큰은 원문 포인터+길이(복사 0).");
  s.addNotes("질문형 회수: 'b와 t는 왜 같은 TK_ID인가', '='은 왜 2문자 최대 매칭의 1문자 갈래인가. 주황 칩=키워드(완전 해시 판별), 회색 칩=분류표+switch만으로 결정.");
})();

(function () { // 8. 복습 ② 토큰→트리 (5주)
  const s = newSlide();
  chrome(s, { kicker: "복습 ② · 5주", title: "토큰 → 트리 — parse.y의 액션이 노드를 만든다", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.55, w: 5.9, h: 2.1, file: "src/parse.y : 이항 연산자 규칙 (3.54.1 그대로)", fs: 12,
    lines: [
      ["expr(A) ::= expr(A) EQ|NE(OP) expr(Y).", 1],
      ["              {A=sqlite3PExpr(pParse,@OP,A,Y);}", 1],
      ["%left IS MATCH LIKE_KW BETWEEN IN ISNULL NOTNULL NE EQ.", 2]
    ],
    caption: "a = 2 는 이 한 줄로 Expr(TK_EQ) 노드가 된다 — 우선순위는 %left 선언이 결정."
  });
  bullets(s, [
    "파서는 트리만 만든다 — 't가 무슨 테이블인지'는 모른다(6주 해석의 동기)",
    "parse.y --(lemon)--> ★parse.c — 생성물은 읽되 손대지 않는다",
    "%extra_context {Parse *} — 액션 코드가 쓰는 컴파일 상태 운반"
  ], M, 4.25, 5.9, 2.2, { fs: 13, gap: 8 });
  // Select 트리 (5주 완성판 재사용)
  const tx = 7.0, tw2 = 5.73;
  s.addText("예시 쿼리의 Select 트리 (5주판 재사용)", { x: tx, y: 1.55, w: tw2, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  function nbox(x, y, w, h, t1, t2, fill, ln) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: fill || C.tint2 }, line: { color: ln || C.lineC, width: 1 } });
    s.addText(t1, { x: x, y: y + 0.03, w: w, h: 0.3, align: "center", fontSize: 12, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    if (t2) s.addText(t2, { x: x, y: y + 0.32, w: w, h: 0.26, align: "center", fontSize: 9.5, fontFace: MONO, color: C.mut, margin: 0 });
  }
  nbox(tx + 2.0, 1.95, 1.7, 0.6, "Select", "select.c의 재료", C.tint, C.pri);
  nbox(tx, 3.0, 1.6, 0.62, "pEList", "[ b ]");
  nbox(tx + 1.95, 3.0, 1.6, 0.62, "pSrc", "[ t ]");
  nbox(tx + 3.9, 3.0, 1.83, 0.62, "pWhere", "TK_EQ", C.accSoft, C.acc);
  nbox(tx + 3.55, 4.15, 1.1, 0.55, "a", "TK_ID");
  nbox(tx + 4.85, 4.15, 1.1, 0.55, "2", "TK_INTEGER");
  [[tx + 0.8, 2.55, 2.05, 0.45], [tx + 2.75, 2.55, 0.1, 0.45], [tx + 2.85, 2.55, 1.97, 0.45]].forEach(function (l) {
    s.addShape(p.shapes.LINE, { x: l[0], y: l[1], w: l[2], h: l[3], line: { color: C.mut, width: 1.1 } });
  });
  s.addShape(p.shapes.LINE, { x: tx + 4.1, y: 3.62, w: 0.72, h: 0.53, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: tx + 4.82, y: 3.62, w: 0.58, h: 0.53, line: { color: C.mut, width: 1.1 } });
  s.addText("트리에 없는 것: 테이블 t의 정체, b가 몇 번 열인지 — 이름뿐(6주에서 번호가 된다)", { x: tx, y: 4.9, w: tw2, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("왼쪽: 3.54.1 parse.y에서 확인한 규칙 그대로(EQ|NE 통합 규칙). 오른쪽: 5주 완성판 Select 트리 — 6주 해석판·15주 완성판이 같은 골격. lemon shift/reduce 이야기는 30초만.");
})();

(function () { // 9. 복습 ③ 트리→명령어 (6·9주)
  const s = newSlide();
  chrome(s, { kicker: "복습 ③ · 6·9주", title: "트리 → 명령어 — 해석 → 비용 → 발행 3단", type: "T2 개념" });
  const steps = [
    ["1 해석 (6주)", "이름 → 번호", "sqlite3ResolveExprNames()\n→ lookupName()\na: TK_ID → TK_COLUMN\niTable·iColumn 기록"],
    ["2 비용 (9주)", "같은 SQL, 다른 프로그램", "sqlite3WhereBegin()\n→ whereLoopAddBtree()\n→ wherePathSolver()\na=2는 rowid 직행 확정"],
    ["3 발행 (6주)", "트리 → 명령어 뿌리기", "sqlite3ExprCode() — 재귀\n→ sqlite3VdbeAddOp3()\nOP_Integer 2 · OP_Column\n· OP_Eq 조립"]
  ];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.75, w, 3.35, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.24, y: 1.95, w: w - 0.48, h: 0.36, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: 2.34, w: w - 0.48, h: 0.36, fontSize: 12.5, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: 2.8, w: w - 0.44, h: 2.15, fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.25, valign: "top", margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.02, 3.4, 0.14);
  });
  noteChip(s, M, 5.4, 12.13, "이 순서가 6주(해석·발행)와 9주(비용)로 쪼개 진 이유 — 결정(비용)은 번호(해석)를 알아야 하고, 발행은 결정이 나와야 한다.");
  s.addNotes("a=2 하나가 OP_Integer+OP_Column+OP_Eq 3개로 환원되는 그림(6주 대표 그림) 회수. 9주 whereShortCut: rowid 등식은 후보 경쟁 없이 직행 — 예시 쿼리의 SeekRowid 1개가 그 결과.");
})();

(function () { // 10. 복습 ④ 실행 (7주)
  const s = newSlide();
  chrome(s, { kicker: "복습 ④ · 7주", title: "명령어 → 실행 — sqlite3VdbeExec의 case 8개", type: "T2 개념" });
  const ops = [
    ["Init", "p4 레이블로 진입 점프 — 프로그램의 첫 명령"],
    ["Transaction", "트랜잭션 시작 — p2는 쓰기 여부 (⑦ Pager 호출)"],
    ["OpenRead", "커서 슬롯 apCsr[p1] — p2 = 루트 페이지 번호!"],
    ["Integer", "상수 2를 레지스터 aMem[p2]에 — 가장 짧은 case"],
    ["SeekRowid", "rowid 2로 커서 직행 — sqlite3BtreeTableMoveto 호출"],
    ["Column", "레코드에서 b열 디코드 → Mem (10주 serial type)"],
    ["ResultRow", "r[aMem]을 산출 행으로 — SQLITE_ROW 반환 준비"],
    ["Halt", "종료 + 자동 커밋 — 다음 step는 pc를 기억했다 재개"]
  ];
  ops.forEach(function (o, i) {
    const y = 1.62 + i * 0.585;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 2.5, h: 0.5, rectRadius: 0.04, fill: { color: i === 4 ? C.accSoft : C.tint }, line: { color: i === 4 ? C.acc : C.lineC, width: 0.7 } });
    s.addText(o[0], { x: M + 0.15, y: y, w: 2.3, h: 0.5, fontSize: 13, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 2.62, y: y, w: 7.0, h: 0.5, rectRadius: 0.04, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.6 } });
    s.addText(o[1], { x: M + 2.78, y: y, w: 6.75, h: 0.5, fontSize: 12, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(String(i + 1), { x: 10.35, y: y, w: 0.5, h: 0.5, align: "center", valign: "middle", fontSize: 12, bold: true, fontFace: KR, color: C.lmut, margin: 0 });
  });
  card(s, 10.95, 1.62, 1.78, 4.6, C.ink, C.inkSoft);
  s.addText("명령어\n= case", { x: 10.95, y: 2.2, w: 1.78, h: 1.0, align: "center", fontSize: 15, bold: true, fontFace: KR, color: C.codeHl, lineSpacingMultiple: 1.1, margin: 0 });
  s.addText("한 번 step\n= 행 하나\npc 보존", { x: 10.95, y: 3.5, w: 1.78, h: 1.6, align: "center", fontSize: 12, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.3, margin: 0 });
  noteChip(s, M, 6.42, 12.13, "이 표 = EXPLAIN 출력 = ⑤ VDBE의 프로그램 listing — 3주에 '읽는 법만' 배웠던 표를 이제 case 수준으로 안다.");
  s.addNotes("7주 실행 흐름도의 표 버전. gdb display로 r1=2, r2='world'가 찍히던 장면 회상. -O0 빌드에서 switch가 케이스별로 멈춘 이유(1주 옵션)도 한 마디.");
})();

(function () { // 11. 복습 ⑤ 아래 3계층 (10~12주)
  const s = newSlide();
  chrome(s, { kicker: "복습 ⑤ · 10~12주", title: "아래 3계층 — 커서 · 버퍼 · read(2)", type: "T2 개념" });
  const its = [
    ["10주 · ⑥ B-Tree", "sqlite3BtreeTableMoveto()", "루트 적재 → 셀 포인터 배열 이진 탐색 → 리프 도착\n파일 = 페이지 배열, 페이지 = 셀 배열 (첫 바이트가 판별자)\nINTEGER PRIMARY KEY = rowid — 값은 셀 헤더의 varint"],
    ["11주 · ⑦ Pager", "sqlite3PagerGet()", "캐시 적중/미스 — 미스면 readDbPage()로 I/O\n저널: 쓰기 전에 옛 내용 복사 / WAL: 새 내용 따로 적립\nACID의 A와 D가 사는 곳 — 크래시 위치가 결과를 정함"],
    ["12주 · ⑧ VFS", "unixRead()", "pread(2) 중심 — 짧은 읽기는 0으로 채운다(계약)\nsqlite3_vfs → sqlite3_io_methods 함수 포인터 2단 테이블\n테이블을 갈아끼우면 어디서나 돌아간다"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.75, w, 3.9, C.tint2, C.lineC);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.22, y: 1.93, w: w - 0.44, h: 0.34, rectRadius: 0.04, fill: { color: LAYERS[i === 0 ? 5 : i === 1 ? 6 : 7][3] } });
    s.addText(it[0], { x: x + 0.22, y: 1.93, w: w - 0.44, h: 0.34, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: 2.4, w: w - 0.44, h: 0.36, fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(it[2], { x: x + 0.22, y: 2.86, w: w - 0.42, h: 2.6, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.28, valign: "top", margin: 0 });
  });
  noteChip(s, M, 5.9, 12.13, "hexdump(10주) · kill -9 저널 재생(11주) · vfstrace 로그(12주) — 아래로 내려갈수록 시연이 '눈으로 보는' 것이 많아졌다.");
  s.addNotes("계층색 스트립이 각 카드 머리에 — ⑥ 금 · ⑦ 주황 · ⑧ 적. 세 시연의 기억을 한 줄씩 회수. Pager↔B-Tree 약속 2개는 46장(교훈 ①)에서 다시.");
})();

(function () { // 12. 스택 전체 복원 — 3주 gdb 스택에 15주치 라벨
  const s = newSlide();
  chrome(s, { kicker: "종합 · 복습", title: "3주 gdb 스택 복원 — 프레임마다 담당 주가 있다", type: "T4 구조" });
  const frames = [
    ["#0", "unixRead()", "os_unix.c", 12, 7],
    ["#1", "sqlite3OsRead()", "os.c", 12, 7],
    ["#2", "readDbPage()", "pager.c", 11, 6],
    ["#3", "getPageNormal()", "pager.c", 11, 6],
    ["#4", "sqlite3PagerGet()", "pager.c", 11, 6],
    ["#5", "getAndInitPage()", "btree.c", 10, 5],
    ["#6", "moveToRoot()", "btree.c", 10, 5],
    ["#7", "sqlite3BtreeTableMoveto()", "btree.c", 10, 5],
    ["#8", "sqlite3VdbeExec()", "vdbe.c", 7, 4],
    ["#9", "sqlite3Step()", "vdbeapi.c", 3, 0],
    ["#10", "sqlite3_step()", "vdbeapi.c", 3, 0],
    ["#11", "shell_exec()", "shell.c", 3, 0],
    ["#12", "main()", "shell.c", 3, 0]
  ];
  const fh = 0.345, fg = 0.028;
  frames.forEach(function (f, i) {
    const y = 1.5 + i * (fh + fg);
    const L = LAYERS[f[4]];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 7.3, h: fh, rectRadius: 0.035, fill: { color: i % 2 ? C.tint2 : C.tint }, line: { color: C.lineC, width: 0.5 } });
    s.addText(f[0], { x: M + 0.08, y: y, w: 0.5, h: fh, fontSize: 10, fontFace: MONO, color: C.lmut, valign: "middle", margin: 0 });
    s.addText(f[1], { x: M + 0.6, y: y, w: 3.6, h: fh, fontSize: 11.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(f[2], { x: M + 4.3, y: y, w: 1.7, h: fh, fontSize: 10, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 6.15, y: y + 0.035, w: 1.0, h: 0.27, rectRadius: 0.03, fill: { color: L[3] } });
    s.addText(f[3] + "주", { x: M + 6.15, y: y + 0.035, w: 1.0, h: 0.27, align: "center", valign: "middle", fontSize: 9.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  });
  card(s, 8.3, 1.5, 4.43, 4.9, C.tint, C.lineC);
  s.addText("읽는 법", { x: 8.52, y: 1.66, w: 3.9, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "스택 깊이 = 계층 깊이 — 3주 가설의 완성형",
    "프레임 색 = 계층색 — 한 프레임이 한 주의 무대",
    "③④(⑤로 내려가는 길)는 스택에 잠깐만 — 완성 후 사라진다",
    "위에서 본 뷰(3주) = 아래에서 본 뷰(12주 vfstrace) = 이 표"
  ], 8.52, 2.06, 4.05, 2.6, { fs: 12.5, gap: 7 });
  s.addText("⑧ 2 · ⑦ 3 · ⑥ 3 · ⑤ 1 · ① 4프레임", { x: 8.52, y: 5.3, w: 4.05, h: 0.3, fontSize: 11.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("unixRead 바닥에서 gdb bt 13 — 명령: week03.gdb 브레이크 5곳과 동일 경로", { x: M, y: 6.5, w: 11.6, h: 0.32, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이 덱의 둘째 산출물 — 3주 '스택 깊이=계층 깊이' 그림의 완성판. #8 위쪽은 prepare가 끝나면 사라지고 step 스택만 남는다는 점(prepare/step 분리 회수)도 언급. 함수명은 전부 3.54.1 git grep 확인(readDbPage·getPageNormal·getAndInitPage·moveToRoot 등).");
})();

(function () { // 13. 이제 이 그림의 모든 단어를 안다 — 이식 가능한 지식
  const s = newSlide();
  chrome(s, { kicker: "종합 · 복습", title: "\"이제 이 그림의 모든 단어를 안다\"", type: "T2 개념" });
  card(s, M, 1.7, 5.4, 4.5, C.ink, C.inkSoft);
  s.addText("1학기 초에는\n이 문장이\n무슨 말인지도\n못 했다.", { x: M + 0.35, y: 2.1, w: 4.7, h: 2.2, fontSize: 20, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.35, margin: 0 });
  s.addText("[그림 C]의 8개 함수 · [그림 B]의 8계층 ·\nEXPLAIN의 8개 명령어 — 전부 이제 내 것", { x: M + 0.35, y: 4.6, w: 4.7, h: 1.2, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.3, margin: 0 });
  const its = [
    ["읽는 순서", "지도 → 진입점 → 계층 → 변경 — 어떤 코드베이스에도 같은 순서로 들어간다"],
    ["던지는 질문", "\"누가 부르나\" \"무엇을 모르나\" \"어디서 바뀌나\" — 3주가 준 질문 템플릿"],
    ["읽기/훑기 구분", "vdbe.c는 정독, os_win.c는 훑기 — 전부 정독하려다 실패하는 대신"]
  ];
  its.forEach(function (it, i) {
    const y = 1.7 + i * 1.58;
    card(s, 6.3, y, 6.43, 1.42, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(it[0], { x: 6.56, y: y + 0.16, w: 5.9, h: 0.36, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(it[1], { x: 6.56, y: y + 0.58, w: 5.95, h: 0.75, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 6.45, 12.13, "함수 목록·자료구조 목록은 이식되지 않는다 — 이식되는 것은 순서와 질문이다. (다음 구간: 이 증명)");
  s.addNotes("13장 메시지 슬라이드. 왼쪽 인용은 계획서 1장 제목의 회수. 오른쪽 3종이 32~45장(일반화)의 재료 — '암기가 아니라 방법이 자산'이라는 다리 역할.");
})();

// ============================================================ 세 변경 재시연 (14~31)
(function () { // 14. 재시연 개관
  const s = newSlide();
  chrome(s, { kicker: "시연 · 재시연", title: "세 번의 변경을 한 흐름으로 — 재시연 개관", type: "T6 시연" });
  const steps = [
    ["변경 1 · 4주", "키워드", "DOKDO 1줄 → 토큰은 되는데\n문법은 안 된다", "확장점: 생성기"],
    ["변경 2 · 8주", "함수", "hello() 10줄 → SQL에\n새 동사가 생긴다", "확장점: 등록 테이블"],
    ["변경 3 · 12주", "VFS", "vfstrace 빌드 → 모든 I/O가\n로그로 쏟아진다", "확장점: 함수 포인터"]
  ];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.8, h = 3.1;
    card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    if (i === 2) s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.055, fill: { color: C.accSoft }, line: { color: C.acc, width: 1.75 } });
    s.addText(st[0], { x: x + 0.26, y: y + 0.2, w: w - 0.52, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.acc, charSpacing: 1, margin: 0 });
    s.addText(st[1], { x: x + 0.26, y: y + 0.56, w: w - 0.52, h: 0.6, fontSize: 26, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.26, y: y + 1.3, w: w - 0.5, h: 1.0, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.26, y: y + 2.5, w: w - 0.52, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(st[3], { x: x + 0.26, y: y + 2.5, w: w - 0.52, h: 0.4, align: "center", valign: "middle", fontSize: 12, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.02, 3.35, 0.14);
  });
  noteChip(s, M, 5.3, 12.13, "새 시연 없음 — 4·8·12주 T6 슬라이드 재구성 + 3분 하이라이트 녹화(계획서 큐시트). 오늘의 산출물은 '세 diff 나란히'(24장).");
  s.addNotes("개관: 세 변경을 '확장점의 종류'라는 같은 잣대로 다시 본다. 각 변경 3장씩(소개→결과→확장점 해부) → 나란히 1장 → 공통점 3장. 어려우면 소개 장만 짚고 24장으로 점프 가능.");
})();

(function () { // 15. 변경 1 소개 — 키워드 (4주)
  const s = newSlide();
  chrome(s, { kicker: "재시연 1/3 · 4주", title: "변경 1 — 키워드: \"토큰은 되는데 문법은 안 된다\"", type: "T6 시연" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.6, h: 2.6, file: "week04-kw.patch — tool/mkkeywordhash.c (+1줄)", fs: 12,
    lines: [
      ["   static const Keyword aKeywordTable[] = {", 0],
      ["     { \"EXPLAIN\",           \"TK_EXPLAIN\",      EXPLAIN,          1      },", 0],
      ["+  { \"DOKDO\",            \"TK_EXPLAIN\",      EXPLAIN,          1      },", 1],
      ["     { \"QUERY\",             \"TK_QUERY\",        0,                1      },", 0],
      ["   ...", 2]
    ],
    caption: "항목 = {이름, TK_토큰, 빌드 마스크, 우선순위} — 기존 토큰에 매핑하는 형태(부록 시연 1)."
  });
  termCard(s, {
    x: M, y: 4.75, w: 7.6, h: 1.7, title: "terminal — 4주 T6 재생", fs: 12,
    lines: [
      ["$ git apply week04-kw.patch && make", 0],
      ["  ... mkkeywordhash 재가동 → ★keywordhash.h 재생성 ...", 2],
      ["$ ./sqlite3 :memory:   →   DOKDO;", 0]
    ]
  });
  bullets(s, [
    "목표: 키워드 1개가 토큰 세계에 들어오는 것과, 문법이 안 따라오는 것을 분리해 보인다",
    "diff는 1줄 — 원본은 .c 도구, 생성물 ★은 재생성된다 (\"생성물은 손대지 않는다\", 1주)",
    "재빌드 범위가 작다 — 파이프라인이 도구만 다시 돌린다"
  ], 8.5, 1.8, 4.23, 4.4, { fs: 13, gap: 9 });
  s.addNotes("4주 T6의 재구성 판 1. 패치 내용은 4주 덱과 동일(DOKDO→TK_EXPLAIN 매핑). 오른쪽 불릿이 오늘의 관점: '무엇이 재생성되는가'.");
})();

(function () { // 16. 변경 1 결과
  const s = newSlide();
  chrome(s, { kicker: "재시연 1/3 · 4주", title: "변경 1 결과 — 에러 메시지가 이동한다", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 6.0, h: 2.2, title: "패치 전 — DOKDO는 식별자(TK_ID)", fs: 12,
    lines: [
      ["sqlite> DOKDO;", 0],
      ["Parse error: near \"DOKDO\": syntax error", 1],
      ["  DOKDO;", 2]
    ]
  });
  termCard(s, {
    x: 6.75, y: 1.6, w: 5.98, h: 2.2, title: "패치 후 — DOKDO는 TK_EXPLAIN", fs: 12,
    lines: [
      ["sqlite> DOKDO;", 0],
      ["Parse error: incomplete input", 1],
      ["  ;          ← 에러 지점이 이동", 2]
    ]
  });
  const obs = [
    ["관찰 ①", "near \"DOKDO\" → near \";\" — 파서가 'EXPLAIN 뒤에 문장이 와야 하는데'라고 본다"],
    ["관찰 ②", "기존 쿼리 전부 정상 — 회귀 0. 계층 ②만 바뀌었다"],
    ["관찰 ③", "git diff src/parse.h — ★생성물의 TK_ 목록도 함께 변한다"]
  ];
  obs.forEach(function (o, i) {
    const y = 4.15 + i * 0.83;
    card(s, M, y, 12.13, 0.72, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(o[0], { x: M + 0.22, y: y, w: 1.3, h: 0.72, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(o[1], { x: M + 1.6, y: y, w: 10.3, h: 0.72, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  });
  s.addNotes("4주 덱 56~58장의 재구성. '문법이 안 된다'의 의미: 토큰(TK_EXPLAIN)과 문법 규칙(parse.y)은 다른 세계 — 5주에서 문법 1줄을 추가해 완성했던 기억과 잇는다.");
})();

(function () { // 17. 변경 1 확장점 해부 — 생성기
  const s = newSlide();
  chrome(s, { kicker: "재시연 1/3 · 4주", title: "확장점 해부 — 생성기: 표를 기계가 다시 짠다", type: "T2 개념" });
  miniStack(s, M, 1.7, 3.6, [1], 10.5);
  const pipe = [
    ["tool/mkkeywordhash.c", "키워드 표 원본 (+1줄)"],
    ["mkkeywordhash 실행", "make가 도구를 다시 돌린다"],
    ["★keywordhash.h", "완전 해시 표 재생성"],
    ["src/tokenize.c", "#include — 컴파일만 다시"]
  ];
  pipe.forEach(function (b, i) {
    const y = 1.7 + i * 1.22;
    card(s, 4.7, y, 4.6, 1.0, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(b[0], { x: 4.92, y: y + 0.12, w: 4.2, h: 0.34, fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(b[1], { x: 4.92, y: y + 0.5, w: 4.2, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) arrowD(s, 7.0, y + 1.01, 0.2);
  });
  bullets(s, [
    "뚫는 곳: ② Tokenizer 안 — 다른 7개 계층은 이 변경을 모른다",
    "왜 생성기인가: 키워드 148개 해시를 손으로 유지할 수 없다",
    "규율: ★ 생성물을 고치면 다음 빌드에서 사라진다 — 원본을 고친다"
  ], 9.6, 1.9, 3.15, 4.4, { fs: 12.5, gap: 9 });
  s.addNotes("변경 1의 확장점 종류 = 생성기. 1주 [그림 D] 파이프라인이 15주에 와서 '확장점'으로 재해석되는 장면. lemon(parse.y→parse.c)도 같은 종류(5주 변경 시연).");
})();

(function () { // 18. 변경 2 소개 — 함수 (8주)
  const s = newSlide();
  chrome(s, { kicker: "재시연 2/3 · 8주", title: "변경 2 — 함수: hello(), 가장 쉬운 확장", type: "T6 시연" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.6, h: 3.15, file: "week08-hello.patch — src/func.c (+10줄)", fs: 12,
    lines: [
      ["+static void helloFunc(sqlite3_context *context, int argc, sqlite3_value **argv){", 1],
      ["+  const char *z = (const char*)sqlite3_value_text(argv[0]);", 0],
      ["+  UNUSED_PARAMETER(argc);", 0],
      ["+  sqlite3_result_text(context, z, -1, SQLITE_TRANSIENT);", 0],
      ["+}", 0],
      ["     FUNCTION(abs,                1, 0, 0, absFunc          ),", 0],
      ["+    FUNCTION(hello,              1, 0, 0, helloFunc        ),", 1]
    ],
    caption: "구현 8줄 + 등록 1줄(+빈줄) = 10줄 — absFunc의 축소판. 시그니처 3인자 계약 그대로."
  });
  termCard(s, {
    x: M, y: 5.3, w: 7.6, h: 1.35, title: "terminal — 8주 T6 재생", fs: 12,
    lines: [
      ["$ git apply week08-hello.patch && make", 0],
      ["sqlite> SELECT hello('world');", 0],
      ["world", 1]
    ]
  });
  bullets(s, [
    "목표: SQL에 새 '동사'를 하나 심는다 — 의미 확장",
    "4·5주가 어휘·통사 확장이었다면 이것은 의미 확장의 완결",
    "파서를 고쳤나? 안 고쳤다 — 식별자 + ( 면 함수 노드(5주)"
  ], 8.5, 1.8, 4.23, 4.4, { fs: 13, gap: 9 });
  s.addNotes("8주 T6 재구성 판 1. 함수는 return이 아니라 result — Mem 셀에 쓴다(7주 aMem 회수). 오른쪽 불릿: '파서를 고치지 않았다'가 20장(등록 테이블)으로 이어진다.");
})();

(function () { // 19. 변경 2 결과
  const s = newSlide();
  chrome(s, { kicker: "재시연 2/3 · 8주", title: "변경 2 결과 — func.c 한 파일의 10줄", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 6.0, h: 2.6, title: "에러도 계약대로", fs: 12,
    lines: [
      ["sqlite> SELECT hello();", 0],
      ["Parse error: wrong number of arguments", 1],
      ["  to function hello()", 1],
      ["(등록 시 적은 인자수 1의 검사 — FuncDef)", 2]
    ]
  });
  termCard(s, {
    x: 6.75, y: 1.6, w: 5.98, h: 2.6, title: "EXPLAIN — p4에 helloFunc", fs: 12,
    lines: [
      ["sqlite> EXPLAIN SELECT hello('world');", 0],
      ["8  PureFunc  0  1  r[1]=hello(r[2])", 1],
      ["(r[2]='world' 인자 → xSFunc 호출)", 2]
    ]
  });
  const obs = [
    ["관찰 ①", "EXPLAIN의 p4에 helloFunc 포인터 — 7주 p4 union의 실사용 목격"],
    ["관찰 ②", "git diff --stat — func.c 1개 파일. 파서·VDBE·B-Tree 재빌드 없음"],
    ["관찰 ③", "집계(xStep×n→xFinal)·윈도우 함수도 같은 구조로 등록된다"]
  ];
  obs.forEach(function (o, i) {
    const y = 4.55 + i * 0.72;
    card(s, M, y, 12.13, 0.62, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(o[0], { x: M + 0.22, y: y, w: 1.3, h: 0.62, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(o[1], { x: M + 1.6, y: y, w: 10.3, h: 0.62, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  });
  s.addNotes("8주 덱 시연의 클라이맥스(diff --stat로 1파일) 재구성. 관찰 ①의 p4는 7주 10장 예고의 회수 — '같은 필드가 함수 포인터이기도' 하다.");
})();

(function () { // 20. 변경 2 확장점 해부 — 등록 테이블
  const s = newSlide();
  chrome(s, { kicker: "재시연 2/3 · 8주", title: "확장점 해부 — 등록 테이블: 함수는 데이터다", type: "T2 개념" });
  miniStack(s, M, 1.7, 3.6, [3], 10.5);
  const rows2 = [
    ["FUNCTION(abs,   1, 0, 0, absFunc  ),", "이름 · 인자수 · 플래그 · 구현 포인터"],
    ["FUNCTION(hello, 1, 0, 0, helloFunc),", "새 함수 = 테이블의 새 행 1줄"],
    ["해시 체인(FuncDef)에 연결", "같은 이름(길이)끼리 — resolve.c가 조회"]
  ];
  rows2.forEach(function (r, i) {
    const y = 1.75 + i * 1.18;
    card(s, 4.7, y, 4.9, 1.0, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(r[0], { x: 4.92, y: y + 0.12, w: 4.5, h: 0.34, fontSize: 11.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[1], { x: 4.92, y: y + 0.5, w: 4.5, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  card(s, 4.7, 5.35, 4.9, 0.95, C.tint, C.lineC);
  s.addText("sqlite3_create_function() — 사용자 함수도 같은 해시에 등록: 내장과 C API의 동등성", { x: 4.92, y: 5.35, w: 4.5, h: 0.95, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, valign: "middle", margin: 0 });
  bullets(s, [
    "뚫는 곳: ④ func.c의 함수 테이블 — 나머지 계층은 '함수'를 코드가 아니라 데이터로 본다",
    "호출 경로 4계층 관통: 파서(TK_FUNCTION) → 해석(FindFunction) → 코드화(OP_Function) → 실행(xSFunc)",
    "확장이 계층을 깨지 않는 이유: 4개 계층 전부 테이블 행을 '소비'하기만 한다"
  ], 9.9, 1.9, 2.85, 4.6, { fs: 12.5, gap: 10 });
  s.addNotes("변경 2의 확장점 종류 = 등록 테이블. 8주 23장 '함수 호출 전체 경로' 그림의 재해석 — 경로가 관통하지만 '변경'은 한 점에만 있음. Redis 명령 테이블과 동형(38장 예고).");
})();

(function () { // 21. 변경 3 소개 — VFS (12주)
  const s = newSlide();
  chrome(s, { kicker: "재시연 3/3 · 12주", title: "변경 3 — VFS: 소스 0줄, 로그가 쏟아진다", type: "T6 시연" });
  miniStack(s, M, 1.7, 3.6, [7], 10.5);
  termCard(s, {
    x: 4.7, y: 1.7, w: 5.3, h: 2.9, title: "terminal — 12주 T6 재생 (vfstrace 빌드)", fs: 12,
    lines: [
      ["$ ./sqlite3-vfs /tmp/w10.db", 0],
      ["vfstrace: xOpen(/tmp/w10.db)", 1],
      ["vfstrace: xRead(0, 100)   ← 헤더!", 1],
      ["vfstrace: xRead(4096, 4096)  ← 페이지!", 1],
      ["sqlite> SELECT b FROM t WHERE a=2;", 0],
      ["world", 1]
    ]
  });
  card(s, 4.7, 4.8, 5.3, 1.35, C.tint, C.lineC);
  s.addText("빌드 플래그형 변경 — ext/misc/vfstrace.c 포함 빌드. 소스 수정 0줄, 등록은 vfstrace_register() 한 줄 호출.", { x: 4.92, y: 4.8, w: 4.9, h: 1.35, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, valign: "middle", margin: 0 });
  bullets(s, [
    "목표: 3주 스택의 바닥(unixRead)을 로그로 실증",
    "확장점: 함수 포인터 — sqlite3_vfs / sqlite3_io_methods 2단 테이블",
    "shim: 원본 VFS를 감싸서 끼워 넣는다 — 로그·암호화·장애 주입이 전부 같은 패턴"
  ], 10.35, 1.9, 2.4, 4.4, { fs: 12, gap: 10 });
  s.addNotes("12주 T6 재구성 판 1(12주 덱 제작 전이므로 계획서 큐시트 기준). xRead(0,100)=헤더 100바이트, xRead(4096,4096)=페이지 크기 실증 — 10주 hexdump와 1:1 대응.");
})();

(function () { // 22. 변경 3 결과
  const s = newSlide();
  chrome(s, { kicker: "재시연 3/3 · 12주", title: "변경 3 결과 — 로그가 곧 스택의 목격담", type: "T6 시연" });
  const obs = [
    ["관찰 ①", "xRead(0, 100) — 헤더 100바이트 정확히. xRead(4096, 4096) — 페이지 크기 4,096 실증", "10주 hexdump의 첫 두 지목 지점과 동일"],
    ["관찰 ②", "COMMIT 한 번의 xSync 횟수 세기 — 저널 모드 vs WAL의 fsync 차이가 눈으로", "grep -c xSync — 11주 34장 예고의 회수"],
    ["관찰 ③", "로그 순서 = 3주 gdb 스택 순서(역방향) — 위 뷰와 아래 뷰가 만난다", "12장 복원 스택과 1:1 대조"]
  ];
  obs.forEach(function (o, i) {
    const y = 1.7 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(o[0], { x: M + 0.25, y: y + 0.12, w: 1.4, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(o[1], { x: M + 1.75, y: y + 0.13, w: 10.15, h: 0.68, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(o[2], { x: M + 1.75, y: y + 0.95, w: 10.15, h: 0.4, fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 6.6, 12.13, "grep xRead 등 필터 준비(계획서 큐시트) — 로그 양이 많을 때 '무엇을 세나'가 먼저다.");
  s.addNotes("12주 덱의 클라이맥스(3주 스택 캡처와 나란히) 재구성. 관찰 ③은 이 덱 12장(스택 복원)과 직결 — 로그를 스택에 역산해서 올려붙이는 연습을 현장에서.");
})();

(function () { // 23. 변경 3 확장점 해부 — 함수 포인터
  const s = newSlide();
  chrome(s, { kicker: "재시연 3/3 · 12주", title: "확장점 해부 — 함수 포인터: 행동을 값으로", type: "T2 개념" });
  miniStack(s, M, 1.7, 3.6, [7], 10.5);
  const two = [
    ["sqlite3_vfs", "시스템 단위 — xOpen · xDelete · xAccess · xRandomness · xCurrentTime"],
    ["sqlite3_io_methods", "열린 파일 단위 — xRead · xWrite · xSync · xLock · xSectorSize"],
    ["sqlite3OsRead() — os.c", "pFile->pMethods->xRead(...) 한 줄 — ⑧ 계층 전부가 이 패턴"]
  ];
  two.forEach(function (r, i) {
    const y = 1.72 + i * 1.2;
    card(s, 4.7, y, 5.0, 1.04, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: 4.92, y: y + 0.1, w: 4.6, h: 0.34, fontSize: 13, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[1], { x: 4.92, y: y + 0.47, w: 4.6, h: 0.52, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < 2) arrowD(s, 7.2, y + 1.05, 0.14);
  });
  card(s, 4.7, 5.4, 5.0, 0.9, C.tint, C.lineC);
  s.addText("shim = 테이블을 감싼 테이블 — vfstrace(로그) · test_vfs(장애 주입) · 암호화가 전부 같은 모양", { x: 4.92, y: 5.4, w: 4.6, h: 0.9, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, valign: "middle", margin: 0 });
  bullets(s, [
    "뚫는 곳: ⑧의 교체 지점 — os_unix.c와 os_win.c가 같은 테이블을 다르게 채운다",
    "13주 vtab(sqlite3_module)도 같은 패턴 — 중간 계층의 플러그인",
    "iVersion 후방 호환: 테이블 끝에 메서드 추가 — C의 진화 패턴"
  ], 10.0, 1.9, 2.75, 4.5, { fs: 12, gap: 10 });
  s.addNotes("변경 3의 확장점 종류 = 함수 포인터. 12주 2단 테이블 그림의 재해석. 오른쪽 불릿 ②가 29장(4종 지도)으로, 26장(공통점 ②)으로 이어진다.");
})();

(function () { // 24. 세 diff 나란히 (새 그림 ②)
  const s = newSlide();
  chrome(s, { kicker: "종합", title: "세 diff 나란히 — 각 변경이 뚫은 계층은 하나", type: "T4 구조" });
  const cols = [
    ["변경 1 · 키워드 · 4주", [1], ["tool/mkkeywordhash.c +1줄", "→ ★keywordhash.h 재생성", "diff 규모: 원본 1줄"]],
    ["변경 2 · 함수 · 8주", [3], ["src/func.c +10줄", "helloFunc 8 + FUNCTION 1", "diff 규모: 한 파일 10줄"]],
    ["변경 3 · VFS · 12주", [7], ["소스 수정 0줄", "vfstrace 포함 빌드 + 등록", "diff 규모: 빌드 플래그"]]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * 4.1525, w = 3.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.5, w: w, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(c[0], { x: x, y: 1.5, w: w, h: 0.4, align: "center", valign: "middle", fontSize: 12.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    miniStack(s, x, 2.02, w, c[1], 10);
    card(s, x, 5.05, w, 1.06, C.tint2, C.lineC);
    const items = c[2].map(function (t, k) { return { text: t, options: { breakLine: true, color: k === 2 ? C.acc : C.txt, bold: k === 2 } }; });
    s.addText(items, { x: x + 0.18, y: 5.13, w: w - 0.36, h: 0.92, fontSize: 11, fontFace: MONO, lineSpacingMultiple: 1.18, valign: "top", margin: 0 });
  });
  noteChip(s, M, 6.35, 12.13, "공통점: 세 변경 모두 계층 하나 안에서 끝 — 위·아래 계층은 재빌드도 없이 그대로. 확장점이 계층 무결성을 지킨다.");
  s.addNotes("이 덱의 셋째 산출물(계획서 18장). 1줄 / 10줄 / 0줄 대비가 포인트 — '쉬운 변경'의 크기가 곧 확장점의 품질. 미니 스택의 주황 칸이 각 변경이 뚫은 계층.");
})();

(function () { // 25. 공통점 ① 등록 테이블
  const s = newSlide();
  chrome(s, { kicker: "확장점 설계의 공통점 ①", title: "등록 — 새 항목은 데이터 한 줄", type: "T2 개념" });
  const rows3 = [
    ["FUNCTION(hello, 1, 0, 0, helloFunc)", "src/func.c — SQL 함수", "8주 변경 2"],
    ["{ \"DOKDO\", \"TK_EXPLAIN\", ... }", "mkkeywordhash.c — 키워드", "4주 변경 1"],
    ["redisCommandTable 항목 1행", "server.c — Redis 명령 (38장)", "다른 코드베이스에서도"]
  ];
  rows3.forEach(function (r, i) {
    const y = 1.75 + i * 1.05;
    card(s, M, y, 12.13, 0.92, i === 2 ? C.tint : C.tint2, i === 2 ? C.lineC : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 5.6, h: 0.92, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 6.1, y: y, w: 3.9, h: 0.92, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 10.1, y: y, w: 1.85, h: 0.92, align: "right", fontSize: 11.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
  });
  bullets(s, [
    "나머지 계층은 '새 항목'을 코드가 아니라 데이터(테이블 행)로 소비한다 — 무지가 설계",
    "항목 추가 비용이 O(1줄) — 빌드·테스트 회귀 범위도 그 행의 계층으로 한정된다",
    "인자 수 검사·플래그 같은 계약도 테이블 칸에 들어 있다 — 데이터가 곧 규칙"
  ], M, 5.05, 12.13, 1.7, { fs: 13.5, gap: 8 });
  s.addNotes("공통점 3종의 첫째. '무지가 설계' — 소비 계층이 새 항목의 존재를 코드로 알 필요가 없다는 점을 강조. Redis 예고는 38장에서 실제로 회수.");
})();

(function () { // 26. 공통점 ② 함수 포인터
  const s = newSlide();
  chrome(s, { kicker: "확장점 설계의 공통점 ②", title: "함수 포인터 — 행동을 값으로", type: "T2 개념" });
  const rows4 = [
    ["sqlite3_io_methods", "xRead · xSync · xLock — VFS 교체(12주)"],
    ["sqlite3_module", "xBestIndex · xFilter · xNext — 가상 테이블(13주)"],
    ["FuncDef.xSFunc", "helloFunc도 포인터 하나 — SQL 함수(8주)"],
    ["VdbeOp.p4 (union)", "opcode마다 다른 행동을 실어 나르는 칸(7주)"]
  ];
  rows4.forEach(function (r, i) {
    const y = 1.72 + i * 0.98;
    card(s, M, y, 7.4, 0.85, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 3.3, h: 0.85, fontSize: 13, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.65, y: y, w: 3.6, h: 0.85, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  card(s, 8.35, 1.72, 4.38, 3.79, C.ink, C.inkSoft);
  s.addText("\"행동을 값으로 만들면\n교체·조합·로깅이\n모두 데이터 조작이 된다.\"", { x: 8.62, y: 2.1, w: 3.85, h: 1.9, fontSize: 15.5, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.35, margin: 0 });
  s.addText("vfstrace로 감싸고 · test_vfs로 장애를 넣고 ·\n커널 모듈로 파일시스템을 갈아끼운다 (40장)", { x: 8.62, y: 4.25, w: 3.85, h: 1.1, fontSize: 11.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.25, margin: 0 });
  noteChip(s, M, 5.75, 7.4, "C 언어의 인터페이스 문법 — 상속·다형성의 C적 구현이 전부 이 패턴.");
  s.addNotes("공통점 둘째. 4개 사례가 전부 '구조체 안의 함수 포인터'. 12주 shim·13주 vtab이 같은 종류였음을 한 장으로 합친다. 커널 file_operations(39~40장)이 이 패턴의 원조.");
})();

(function () { // 27. 공통점 ③ 생성기
  const s = newSlide();
  chrome(s, { kicker: "확장점 설계의 공통점 ③", title: "생성기 — 반복과 표 크기의 코드는 기계에게", type: "T2 개념" });
  const gens = [
    ["lemon (tool/lemon.c)", "parse.y 2,173줄", "★parse.c 6,338줄", "LALR(1) 상태 표"],
    ["mkkeywordhash", "키워드 표 원본", "★keywordhash.h 482줄", "완전 해시 표"],
    ["mkopcodeh.tcl", "vdbe.c case 문", "★opcodes.h 239줄", "opcode 번호"]
  ];
  gens.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.75, w, 2.9, C.tint2, C.lineC);
    s.addText(g[0], { x: x + 0.22, y: 1.95, w: w - 0.44, h: 0.36, fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.22, y: 2.44, w: w - 0.44, h: 0.32, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    arrowD(s, x + 0.45, 2.8, 0.3);
    s.addText(g[2], { x: x + 0.22, y: 3.2, w: w - 0.44, h: 0.32, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(g[3], { x: x + 0.22, y: 3.58, w: w - 0.44, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "공통 규율: ★ 생성물은 손대지 않는다 — 고치면 다음 빌드에서 사라진다 (1주 원칙)",
    "손 표가 불가능한 크기(상태 표 6,338줄·해시 충돌 0)를 기계가 보증한다",
    "확장은 원본(.y · 키워드 표 · case문)에서 — 4주 변경 1이 정확히 이 길"
  ], M, 4.95, 12.13, 1.8, { fs: 13.5, gap: 8 });
  s.addNotes("공통점 셋째. 줄 수는 deck-data.json 기준(parse.y 2173·parse.c 6338·keywordhash.h 482·opcodes.h 239). mksqlite3c.tcl(amalgamation 271,131줄)은 언급만 — 2주의 회수.");
})();

(function () { // 28. 좋은 확장점의 조건
  const s = newSlide();
  chrome(s, { kicker: "확장점 설계", title: "좋은 확장점의 조건 — 8주 메시지의 일반화", type: "T2 개념" });
  const conds = [
    ["① 계층 무결성 유지", "확장이 계층을 깨지 않는다 — 세 변경 모두 다른 계층 재빌드 0 (24장)"],
    ["② 테스트 가능", "관찰·주입이 쉽다 — vfstrace로 보고 test_vfs로 망가뜨린다 (12·14주)"],
    ["③ 실수가 에러로", "잘못된 인자 수는 런타임 크래시가 아니라 Parse error (19장)"],
    ["④ 계약이 명시적", "인자수·플래그·iVersion — 테이블 칸과 버전 필드가 계약서 (8·12주)"]
  ];
  conds.forEach(function (c, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.26, y: y + 0.2, w: 5.4, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.26, y: y + 0.72, w: 5.45, h: 1.05, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 6.2, 12.13, "역방향 질문: 여러분이 설계한 확장점이 이 4조건을 못 지키면 — 그것은 확장점이 아니라 분기문이다.");
  s.addNotes("8주 '확장점=계층 무결성 유지'의 일반화 4조건. 설계 과제(기말 ③) 채점 기준에도 그대로 쓴다고 예고 — 51장과 연결.");
})();

(function () { // 29. 13주 회수 — 확장점 4종 지도
  const s = newSlide();
  chrome(s, { kicker: "확장점 설계", title: "13주까지 합치면 4종 — 함수 · VFS · vtab · 키워드", type: "T4 구조" });
  const cols2 = [
    ["함수 · 8주", [3], "④ 안의 등록 테이블\nFUNCTION(hello,...)"],
    ["VFS · 12주", [7], "⑧ 교체 — 함수 포인터\nsqlite3_io_methods"],
    ["vtab · 13주", [3, 4], "④⑤ 사이 삽입\nsqlite3_module + OP_V*"],
    ["키워드 · 4주", [1], "② 생성기\nmkkeywordhash"]
  ];
  cols2.forEach(function (c, i) {
    const x = M + i * 3.1, w = 2.9;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.5, w: w, h: 0.38, rectRadius: 0.05, fill: { color: C.pri } });
    s.addText(c[0], { x: x, y: 1.5, w: w, h: 0.38, align: "center", valign: "middle", fontSize: 12, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    miniStack(s, x, 2.0, w, c[1], 9.5);
    card(s, x, 5.05, w, 1.06, C.tint2, C.lineC);
    s.addText(c[2], { x: x + 0.14, y: 5.13, w: w - 0.28, h: 0.92, fontSize: 10.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, valign: "top", margin: 0 });
  });
  noteChip(s, M, 6.35, 12.13, "13주 지도의 완성판(부록 재사용표) — 넷 다 '행동/항목을 데이터로' 두고 계층은 그대로. series.c ~300줄이 넷의 실습 교재였다.");
  s.addNotes("계획서 13주 32장(확장점 3종 지도)의 15주 완성 — vtab을 포함한 4종. 세 재시연은 이 중 3종이고 vtab은 후속 과제(57장)로 이어진다.");
})();

(function () { // 30. 확장점 찾는 법
  const s = newSlide();
  chrome(s, { kicker: "확장점 설계", title: "확장점 찾는 법 — 코드베이스에 던지는 질문 3개", type: "T2 개념" });
  const qs = [
    ["Q1", "새 항목을 추가하려면 몇 개 파일이 바뀌나?", "1개(또는 0개)면 확장점 — SQL 함수는 func.c만, VFS는 소스 0줄. 5개 파일이 걸리면 아직 '분기문' 단계다."],
    ["Q2", "행동이 데이터로 저장되어 있나?", "함수 포인터 테이블·등록 배열·생성 원본 표를 git grep으로 찾는다 — FUNCTION( · xRead · aKeywordTable 같은 표지어."],
    ["Q3", "그 파일이 생성물(★)인가?", "parse.c·keywordhash.h·opcodes.h — 생성물을 고치면 사라진다. 원본(.y · 도구 .c)로 거슬러 올라가라."]
  ];
  qs.forEach(function (q, i) {
    const y = 1.72 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.25, y: y + 0.12, w: 0.9, h: 0.62, fontSize: 26, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, margin: 0 });
    s.addText(q[1], { x: M + 1.15, y: y + 0.14, w: 10.7, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.15, y: y + 0.6, w: 10.7, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  s.addNotes("실전 매뉴얼 — 다른 코드베이스 첫날(43장 체크리스트)의 핵심 질문. Q2의 표지어 grep은 실제로 해 보이면 좋다: git grep 'FUNCTION(' src/func.c.");
})();

(function () { // 31. 재시연 정리
  const s = newSlide();
  chrome(s, { kicker: "재시연 정리", title: "확장점 = 코드베이스의 뼈대", type: "T6 시연" });
  bullets(s, [
    "세 변경의 크기: 1줄 · 10줄 · 0줄 — 각각 계층 하나, 회귀 0",
    "세 종류: 등록 테이블 · 함수 포인터 · 생성기 — 13주 vtab까지 4종",
    "확장점을 찾았다 = 뼈대를 찾았다 — 어디가 단단하고 어디가 비었는지가 보인다"
  ], M, 1.8, 12.13, 2.3, { fs: 15, gap: 10 });
  card(s, M, 4.35, 12.13, 1.95, C.ink, C.inkSoft);
  s.addText("\"확장점을 찾는 날이, 그 코드베이스에서 더 이상 길을 잃지 않는 날이다.\"\n다음 질문: 이 방법이 SQLite에만 통하나? — 방법론 일반화로 간다.", { x: M + 0.32, y: 4.35, w: 11.5, h: 1.95, fontSize: 14.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.35, margin: 0 });
  s.addNotes("재시연 구간 마무리. 32장부터 '이식' — 4단계를 SQLite 바깥 3곳에 적용. 시연 시간 절약 시 14→24장으로 점프해도 이 메시지는 살린다.");
})();

// ============================================================ 방법론 일반화 (32~45)
(function () { // 32. 일반화 개관 — 4단계
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "1주의 4단계 — 다른 코드베이스로 가져간다", type: "T2 개념" });
  const steps4 = [
    ["지도", "디렉터리·규모·문서로\n전체 형태부터", "SQLite: arch.html + src/ 트리"],
    ["진입점", "main()과 공개 API —\n코드는 호출당해야 시작", "SQLite: sqlite3.h · shell.c"],
    ["계층", "의존성 방향이\n단방향인지 확인", "SQLite: 8계층 · sqliteInt.h"],
    ["변경", "이해의 증명 —\n쉬운 변경 하나", "SQLite: 함수·VFS·키워드"]
  ];
  steps4.forEach(function (st, i) {
    const x = M + i * 3.1, w = 2.9, y = 1.85, h = 3.15;
    card(s, x, y, w, h, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: x + 0.24, y: y + 0.18, w: 1.2, h: 0.75, fontSize: 40, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[0], { x: x + 0.24, y: y + 1.0, w: w - 0.48, h: 0.44, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 1.52, w: w - 0.44, h: 0.85, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 2.45, w: w - 0.44, h: 0.6, fontSize: 10.5, fontFace: MONO, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
    if (i < 3) arrowR(s, x + w + 0.03, 3.4, 0.13);
  });
  noteChip(s, M, 5.4, 12.13, "이식 대상 3곳: Lua(같은 구조) · Redis(다른 구조, 같은 방법) · 리눅스 커널 한 서브시스템(VFS의 원조).");
  s.addNotes("일반화 개관. '4단계는 SQLite가 아니라 여러분 것' — 각 사례는 지도·진입점·쉬운 변경 3가지만 스케치(계층은 사례마다 다르게 드러난다).");
})();

(function () { // 33. 4단계와 15주 대응
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "되짚기 — 15주는 4단계를 어떻게 밟았나", type: "T2 개념" });
  const map = [
    ["지도", "1~2주", "저장소 트리 · sqlite3.h/sqliteInt.h 계약 · 8계층 [그림 B]"],
    ["진입점", "3주", "shell.c main → prepare → step — 쿼리 일생 [그림 C]이 곧 진입점 순회"],
    ["계층", "4~12주", "한 계층씩 위→아래→위로 2번 — 매주 '지난주가 넘겨준 것'으로 연결"],
    ["변경", "4·8·12주(+5)", "키워드·함수·VFS(+문법) — 이해의 증명이자 오늘의 재시연 재료"]
  ];
  map.forEach(function (m, i) {
    const y = 1.72 + i * 1.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 1.8, h: 1.06, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(m[0], { x: M, y: y, w: 1.8, h: 1.06, align: "center", valign: "middle", fontSize: 16, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.6, y: y + 0.1, w: 1.5, h: 0.42, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.8 } });
    s.addText(m[1], { x: 2.6, y: y + 0.1, w: 1.5, h: 0.42, align: "center", valign: "middle", fontSize: 12, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.28, y: y, w: 8.45, h: 1.06, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.7 } });
    s.addText(m[2], { x: 4.52, y: y, w: 8.05, h: 1.06, fontSize: 13, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.18, margin: 0 });
    if (i < 3) arrowD(s, 1.48, y + 1.08, 0.12);
  });
  noteChip(s, M, 6.5, 12.13, "4단계가 순서라는 뜻은 아니다 — 매주 안에서도 지도→진입점→계층→변경이 반복됐다(1주 17장).");
  s.addNotes("15주 전체를 4단계로 조망하는 회수 슬라이드. '매주의 뼈대(로드맵→왜→자료구조→추적→변형→시연→정리)도 같은 반복'임을 짚으면 1주 17장 회수 완료.");
})();

(function () { // 34. 4단계 적용표 (새 그림 ③)
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "4단계 적용표 — 지도 · 진입점 · 쉬운 변경", type: "T4 구조" });
  const heads = ["", "지도는 어디", "진입점은 무엇", "쉬운 변경은 무엇"];
  const widths = [1.9, 3.75, 3.2, 3.28];
  heads.forEach(function (h, i) {
    const x = M + [0, 1.98, 5.81, 9.09][i];
    if (i > 0) {
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.5, w: widths[i] - 0.08, h: 0.42, rectRadius: 0.04, fill: { color: C.pri } });
      s.addText(h, { x: x, y: 1.5, w: widths[i] - 0.08, h: 0.42, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    }
  });
  const trows = [
    ["SQLite", "doc/arch.html + src/ 8계층 트리 (2주)", "sqlite3_prepare_v2 → step (sqlite3.h)", "SQL 함수 추가 — func.c 테이블 1줄 (8주)", 1],
    ["Lua", "lua/src 20여 파일 — lua.h가 공개 계약", "lua_pcall — 스크립트를 VM에 올린다", "라이브러리 함수 — luaL_Reg 테이블 1행", 0],
    ["Redis", "src/ — server.c · ae.c · t_*.c 자료구조", "processCommand — 이벤트 루프가 부른다", "신규 커맨드 — redisCommandTable 1행", 0],
    ["리눅스 커널", "서브시스템 하나만: fs/ (VFS가 원조)", "syscall — sys_read → vfs_read", "모듈 .ko — file_operations 채워 등록", 0]
  ];
  trows.forEach(function (r, ri) {
    const y = 2.02 + ri * 1.1;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 1.9, h: 1.03, rectRadius: 0.05, fill: { color: ri === 0 ? C.accSoft : C.tint }, line: { color: ri === 0 ? C.acc : C.lineC, width: 0.8 } });
    s.addText(r[0], { x: M, y: y, w: 1.9, h: 1.03, align: "center", valign: "middle", fontSize: 14, bold: true, fontFace: KR, color: ri === 0 ? "7A4A05" : C.txt, margin: 0 });
    [1, 2, 3].forEach(function (ci) {
      const x = M + [0, 1.98, 5.81, 9.09][ci];
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: widths[ci] - 0.08, h: 1.03, rectRadius: 0.04, fill: { color: ri % 2 ? C.tint2 : C.tint }, line: { color: C.lineC, width: 0.6 } });
      s.addText(r[ci], { x: x + 0.14, y: y, w: widths[ci] - 0.36, h: 1.03, fontSize: 11.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    });
  });
  noteChip(s, M, 6.55, 12.13, "형식은 설계서 그대로 — 세 열만 채우면 어떤 코드베이스든 '오늘 뭘 읽을지'가 정해진다. 36·38·40장에서 한 행씩 전개.");
  s.addNotes("이 덱의 넷째 산출물(계획서 27장 표). 1행은 이 수업의 복습이고 나머지 3행이 앞으로 전개할 스케치. '쉬운 변경' 열이 전부 등록 테이블형이라는 점 — 25장 공통점의 근거.");
})();

(function () { // 35. Lua 개관
  const s = newSlide();
  chrome(s, { kicker: "일반화 사례 ① · Lua", title: "Lua — 같은 구조: 파서 → 바이트코드 → VM", type: "T2 개념" });
  const both = [
    ["① 파서", "luaY_parser + llex.c", "sqlite3RunParser + sqlite3GetToken"],
    ["② 코드 생성", "lcode.c — luaK_code 계열", "expr.c/select.c + sqlite3VdbeAddOp3"],
    ["③ 가상머신", "lvm.c — luaV_execute", "vdbe.c — sqlite3VdbeExec"]
  ];
  both.forEach(function (r, i) {
    const y = 1.72 + i * 1.28;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 2.1, h: 1.12, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(r[0], { x: M, y: y, w: 2.1, h: 1.12, align: "center", valign: "middle", fontSize: 15, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    card(s, 2.9, y, 4.85, 1.12, C.tint2, C.lineC);
    s.addText(r[1], { x: 3.12, y: y, w: 4.45, h: 1.12, fontSize: 13, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    card(s, 7.95, y, 4.78, 1.12, C.tint2, C.lineC);
    s.addText(r[2], { x: 8.17, y: y, w: 4.4, h: 1.12, fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText("=", { x: 7.6, y: y, w: 0.35, h: 1.12, align: "center", valign: "middle", fontSize: 18, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  });
  noteChip(s, M, 5.75, 12.13, "SQL 문장과 Lua 스크립트가 같은 3단을 지난다 — SQLite에서 배운 prepare/step 분리가 lua_load/lua_pcall로 대응.");
  s.addNotes("Lua는 '컴파일형' 대표 — SQLite와 동형이라 이식이 가장 쉬운 사례. 레지스터 머신이라는 점까지 같다(스택 머신인 JVM/CPython과 대비).");
})();

(function () { // 36. Lua 3열
  const s = newSlide();
  chrome(s, { kicker: "일반화 사례 ① · Lua", title: "Lua 읽기 — 지도 · 진입점 · 쉬운 변경", type: "T2 개념" });
  triCards(s, [
    ["지도는 어디", "lua/src — 20여 파일", "공개 계약 lua.h 하나,\n내부는 l*.c로 시작하는 파일들\n(lparser·lcode·lvm·lstring...)"],
    ["진입점은 무엇", "lua_pcall()", "스크립트 덩치를 VM에 올려\n실행하는 공개 API —\nlua_load(컴파일)와 분리"],
    ["쉬운 변경은 무엇", "라이브러리 함수", "lmathlib 등 luaL_Reg 배열에\n이름+함수포인터 1행 —\n8주 hello()와 동형", 1]
  ], 1.8, 3.5);
  noteChip(s, M, 5.6, 12.13, "적용표 2행 전개 — Lua의 luaL_Reg가 Functionality 테이블(FUNCTION 매크로)과 같은 자리라는 것이 오늘의 요점.");
  s.addNotes("3열 전개 1/3. 시간 절약판: 표(34장)의 Lua 행만 짚고 이 장은 '동형' 메시지에 집중. Lua 소스는 강의 저장소에 없음 — 구조 스케치로만(새 발췌 없음 원칙).");
})();

(function () { // 37. Redis 개관
  const s = newSlide();
  chrome(s, { kicker: "일반화 사례 ② · Redis", title: "Redis — 이벤트 루프 → 명령 테이블 → 자료구조", type: "T2 개념" });
  const flow = [
    ["ae.c", "이벤트 루프 aeMain — 소켓·타이머를 감지"],
    ["server.c", "processCommand — 명령을 찾아 실행"],
    ["redisCommandTable", "이름·인자수·플래그·구현 포인터의 표"],
    ["t_*.c", "자료구조 구현 — t_string·t_hash·t_zset..."]
  ];
  flow.forEach(function (f, i) {
    const y = 1.72 + i * 1.18;
    card(s, M, y, 5.2, 1.0, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(f[0], { x: M + 0.22, y: y + 0.1, w: 4.7, h: 0.36, fontSize: 14, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(f[1], { x: M + 0.22, y: y + 0.5, w: 4.7, h: 0.42, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) arrowD(s, M + 0.5, y + 1.01, 0.15);
  });
  card(s, 6.3, 1.72, 6.43, 2.6, C.tint2, C.lineC);
  s.addText("SQLite와 다른 점", { x: 6.55, y: 1.9, w: 5.9, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "바이트코드가 없다 — SQL prepare 대신 명령을 즉시 해석·실행",
    "'컴파일/실행 분리' 대신 '요청/응답' — 분리의 축이 다를 뿐",
    "그래도 확장점은 등록 테이블 — 구조가 달라 방법은 같다"
  ], 6.55, 2.32, 6.0, 1.9, { fs: 12.5, gap: 7 });
  card(s, 6.3, 4.5, 6.43, 1.8, C.ink, C.inkSoft);
  s.addText("\"계층이 다르게 생겼어도\n'누가 누구를 부르나'를 그리면\n지도는 나온다.\"", { x: 6.58, y: 4.62, w: 5.9, h: 1.6, fontSize: 14.5, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.32, valign: "middle", margin: 0 });
  s.addNotes("Redis는 '구조가 달라도 방법이 같다'는 사례. SQLite의 세로 계층(파이프라인) 대신 Redis는 루프+테이블+자료구조 — 그림을 다르게 그려야 하지만 그리는 행위는 같다.");
})();

(function () { // 38. Redis 3열
  const s = newSlide();
  chrome(s, { kicker: "일반화 사례 ② · Redis", title: "Redis 읽기 — 지도 · 진입점 · 쉬운 변경", type: "T2 개념" });
  triCards(s, [
    ["지도는 어디", "src/ — 파일 접두사가 지도", "server.c(루프·명령) · ae.c(이벤트)\nt_*.c(자료구조) — 접두사만 알아도\n탐색 범위가 좁혀진다"],
    ["진입점은 무엇", "processCommand()", "aeMain 루프가 읽은 명령을\n여기로 넘긴다 — main()보다\n'일이 벌어지는 곳'이 진입점"],
    ["쉬운 변경은 무엇", "신규 커맨드", "redisCommandTable에 1행 +\n구현 함수 — 8주 hello()와\n동형(DOUBLECOMMAND 실험)", 1]
  ], 1.8, 3.5);
  noteChip(s, M, 5.6, 12.13, "적용표 3행 전개 — '쉬운 변경 먼저'로 가면 첫 주에 이미 server.c의 뼈대를 다 훑게 된다.");
  s.addNotes("3열 전개 2/3. Redis의 명령 테이블은 이름·arity·플래그·proc — FUNCTION 매크로의 칸과 하나씩 대응됨을 짚는다(66장 심화에서 필드 비교).");
})();

(function () { // 39. 커널 개관
  const s = newSlide();
  chrome(s, { kicker: "일반화 사례 ③ · 리눅스 커널", title: "리눅스 커널 VFS — SQLite ⑧의 원조", type: "T2 개념" });
  const two2 = [
    ["커널 file_operations", "open · read · write · release — 함수 포인터 테이블"],
    ["SQLite sqlite3_io_methods", "xOpen · xRead · xWrite · xClose — 12주 2단 테이블"]
  ];
  two2.forEach(function (r, i) {
    const x = M + i * 6.2, w = 5.93;
    card(s, x, 1.75, w, 1.5, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(r[0], { x: x + 0.24, y: 1.95, w: w - 0.48, h: 0.4, fontSize: 14.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[1], { x: x + 0.24, y: 2.44, w: w - 0.48, h: 0.65, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("≈  같은 설계 — \"테이블을 채워 등록하면 커널이 호출한다\"", { x: M, y: 3.42, w: 12.13, h: 0.4, align: "center", fontSize: 14.5, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  bullets(s, [
    "ext4·xfs·btrfs·tmpfs가 전부 같은 파일 연산 테이블을 다르게 채운다 — os_unix.c와 os_win.c의 관계와 동일",
    "'VFS'라는 이름 자체를 SQLite가 빌려 썼다 — 12주 계층 ⑧의 이름이 여기서 왔다",
    "읽기 경로도 동형: sys_read → vfs_read → f_op->read ↔ sqlite3OsRead → pMethods->xRead → unixRead"
  ], M, 4.05, 12.13, 2.3, { fs: 13.5, gap: 9 });
  s.addNotes("원조 사례 — 커널 VFS. 'Linux VFS가 함수 포인터 테이블로 여러 파일시스템을 품는 구조'를 SQLite가 2000년대부터 인용한 설계. f_op->read와 pMethods->xRead 나란히 쓰는 게 포인트.");
})();

(function () { // 40. 커널 3열
  const s = newSlide();
  chrome(s, { kicker: "일반화 사례 ③ · 리눅스 커널", title: "커널 서브시스템 읽기 — 지도 · 진입점 · 쉬운 변경", type: "T2 개념" });
  triCards(s, [
    ["지도는 어디", "서브시스템 하나: fs/", "커널 전체(3천만 줄)는 못 읽는다\n— fs/나 mm/ 하나로 경계 짓기.\n그 안에서 VFS(공통)와 각 fs로 층"],
    ["진입점은 무엇", "syscall", "sys_read → vfs_read →\nf_op->read — 공개 API가 아니라\n시스템콜이 호출당하는 문"],
    ["쉬운 변경은 무엇", "모듈(.ko)", "file_operations를 채운 최소\n모듈 — 커널 재컴파일 없이 등록,\n재부팅 없이 삽입/제거", 1]
  ], 1.8, 3.5);
  noteChip(s, M, 5.6, 12.13, "적용표 4행 전개 — 모듈이 '쉬운 변경'인 구조적 이유: 등록이 데이터(테이블)이기 때문. 12주 VFS 시연과 완전 동형.");
  s.addNotes("3열 전개 3/3. 커널은 '지도' 단계에서 서브시스템으로 경계 짓는 훈련이 핵심 — 44장(이식 안 되는 것)의 예고이기도 하다.");
})();

(function () { // 41. 쉬운 변경 먼저의 위력
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "\"쉬운 변경 먼저\" — 확장점을 찾으면 뼈대를 찾은 것", type: "T2 개념" });
  const ev = [
    ["4주", "키워드 1줄", "② Tokenizer + 생성기 파이프라인 전체를 1주차에 확인"],
    ["8주", "hello() 10줄", "④ 코드 생성 → ⑤ 실행까지 4계층 관통 경로를 확보"],
    ["12주", "vfstrace 0줄", "⑧ VFS + ⑦ Pager의 I/O 지도를 로그로 일괄 채췄다"]
  ];
  ev.forEach(function (e, i) {
    const y = 1.75 + i * 1.15;
    card(s, M, y, 12.13, 1.0, C.tint2, C.lineC);
    s.addText(e[0], { x: M + 0.25, y: y, w: 1.0, h: 1.0, align: "center", valign: "middle", fontSize: 16, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(e[1], { x: M + 1.4, y: y, w: 2.9, h: 1.0, fontSize: 15, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(e[2], { x: M + 4.5, y: y, w: 7.4, h: 1.0, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.18, margin: 0 });
  });
  card(s, M, 5.35, 12.13, 1.35, C.ink, C.inkSoft);
  s.addText("역순 설계의 유혹: 처음부터 전부 이해하고 변경하려면 15주가 아니라 15개월 — 이 수업은 매번 변경 먼저, 이해는 그 뒤를 따라왔다.", { x: M + 0.3, y: 5.35, w: 11.55, h: 1.35, fontSize: 13.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("계획서 28장. 각 변경이 '줄 수는 작지만 확인해 준 지도의 크기' — 오른쪽 열. 첫날 체크리스트(43장)의 날짜 4일째가 이것.");
})();

(function () { // 42. 대응표
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "부품 대응표 — SQLite에서 배운 것이 실제 이름들", type: "T4 구조" });
  const heads2 = ["역할", "SQLite", "Lua", "Redis", "커널"];
  const colx = [M, 2.8, 5.35, 7.9, 10.45], colw = 2.1;
  heads2.forEach(function (h, i) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: colx[i], y: 1.5, w: i === 0 ? 2.05 : colw - 0.1, h: 0.4, rectRadius: 0.04, fill: { color: i === 0 ? C.ink : C.pri } });
    s.addText(h, { x: colx[i], y: 1.5, w: i === 0 ? 2.05 : colw - 0.1, h: 0.4, align: "center", valign: "middle", fontSize: 12.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  });
  const rows5 = [
    ["공개 계약", "sqlite3.h", "lua.h", "RESP 프로토콜", "syscall 표"],
    ["컴파일러", "expr.c·parse.y", "lparser.c·lcode.c", "(없음 — 즉시)", "(없음 — 즉시)"],
    ["가상머신", "sqlite3VdbeExec", "luaV_execute", "(없음)", "(없음)"],
    ["등록 테이블", "FuncDef·FUNCTION", "luaL_Reg", "redisCommandTable", "file_operations"],
    ["교체 단위", "VFS 등록", "빌드 옵션", "모듈(loadmodule)", "모듈(.ko)"]
  ];
  rows5.forEach(function (r, ri) {
    const y = 2.0 + ri * 0.9;
    r.forEach(function (c, ci) {
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: colx[ci], y: y, w: ci === 0 ? 2.05 : colw - 0.1, h: 0.82, rectRadius: 0.04, fill: { color: ci === 0 ? C.tint : (ri % 2 ? C.tint2 : C.tint) }, line: { color: C.lineC, width: 0.6 } });
      s.addText(c, { x: colx[ci] + 0.08, y: y, w: (ci === 0 ? 2.05 : colw - 0.1) - 0.16, h: 0.82, align: ci === 0 ? "left" : "center", valign: "middle", fontSize: 11, bold: ci === 0, fontFace: ci === 0 ? KR : MONO, color: ci === 0 ? C.txt : (r[ci].indexOf("없음") >= 0 ? C.lmut : C.txt), margin: 0 });
    });
  });
  noteChip(s, M, 6.56, 12.13, "\"없음\"도 정보 — 컴파일/실행 분리(교훈 ③)를 하는 코드베이스와 안 하는 코드베이스의 갈림길이 이 표에 보인다.");
  s.addNotes("5행 5열 대응표. 등록 테이블 행이 전부 채워져 있는 것 — 어떤 코드베이스든 '행동을 데이터로' 두는 자리가 있다는 뜻. 교훈 ③(48장)과 연결.");
})();

(function () { // 43. 첫날 체크리스트
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "다른 코드베이스 첫날 — 실전 체크리스트", type: "T2 개념" });
  const days = [
    ["Day 1", "지도", "README·디렉터리·파일 수·공개 헤더 찾기 — 무엇이 원본이고 무엇이 생성물인지(★ 표시 습관)"],
    ["Day 2", "진입점", "main()과 공개 API에서 호출 그래프 2단까지 — cflow·clangd·git grep"],
    ["Day 3", "계층/구조", "include 방향으로 의존성 화살표 그리기 — 단방향이면 계층, 아니면 컴포넌트 지도로"],
    ["Day 4~", "쉬운 변경", "등록 테이블·함수 포인터·생성 원본을 grep — Q1~Q3(30장)을 던져 후보 목록 만들기"]
  ];
  days.forEach(function (d, i) {
    const y = 1.72 + i * 1.2;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 1.5, h: 1.05, rectRadius: 0.05, fill: { color: i === 3 ? C.accSoft : C.tint }, line: { color: i === 3 ? C.acc : C.lineC, width: 0.8 } });
    s.addText(d[0], { x: M, y: y + 0.12, w: 1.5, h: 0.45, align: "center", fontSize: 15, bold: true, fontFace: MONO, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(d[1], { x: M, y: y + 0.55, w: 1.5, h: 0.4, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.3, y: y, w: 10.43, h: 1.05, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.6 } });
    s.addText(d[2], { x: 2.55, y: y, w: 10.0, h: 1.05, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.18, margin: 0 });
  });
  noteChip(s, M, 6.6, 12.13, "도구는 보조다(1주) — 체크리스트의 주어는 언제나 질문. 이 4일이 이 수업 15주의 축소판이다.");
  s.addNotes("실전 매뉴얼 — 졸업 후 첫 회사 코드에서 쓸 한 장. '이 수업 15주의 축소판'이라는 문구로 귀결. Day 4의 Q1~Q3은 30장 회수.");
})();

(function () { // 44. 이식할 수 없는 것
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "정직한 안내 — 이식되지 않는 것들", type: "T2 개념" });
  const no = [
    ["8계층의 선명함", "26만 줄에 계층 문서(arch.html)가 딸린 코드는 드물다 — SQLite가 특히 읽기 좋은 사례였다(1주 '왜 SQLite인가' 회수)"],
    ["무기여·공개도메인 문화", "기여를 받지 않아 코드 스타일이 균질 — 대부분 프로젝트는 여러 손이 섞여 '역사 읽기(14주)'가 더 중요"],
    ["단일 언어·외부 의존 0", "C 하나로 전부 짠 선택 — 현대 프로젝트는 polyglot이 기본값이다"]
  ];
  no.forEach(function (n, i) {
    const y = 1.75 + i * 1.58;
    card(s, M, y, 12.13, 1.42, C.tint2, C.lineC);
    s.addText(n[0], { x: M + 0.28, y: y + 0.16, w: 11.5, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(n[1], { x: M + 0.28, y: y + 0.62, w: 11.55, h: 0.72, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 6.55, 12.13, "그래서 방법은 '이식'되고 조건은 '번역'된다 — 계층이 흐리면 컴포넌트 지도로, 역사가 많으면 커밋 읽기 비중을 높인다.");
  s.addNotes("과장 없는 마무리를 위한 균형 슬라이드(계획서 정신). SQLite가 예외적으로 읽기 좋았다는 인정 — 그래서 교재로 선택했다는 1주 결론 회수.");
})();

(function () { // 45. 일반화 정리
  const s = newSlide();
  chrome(s, { kicker: "방법론 일반화", title: "일반화 정리 — 4단계는 이식 가능하다", type: "T2 개념" });
  card(s, M, 1.8, 12.13, 2.1, C.ink, C.inkSoft);
  s.addText("\"SQLite를 배운 게 아니라,\nSQLite로 코드 읽는 법을 배웠다.\"", { x: M + 0.35, y: 1.8, w: 11.45, h: 2.1, align: "center", valign: "middle", fontSize: 21, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.35, margin: 0 });
  bullets(s, [
    "지도 → 진입점 → 계층 → 변경: Lua·Redis·커널 어느 표(34장)에도 같은 3열이 채워졌다",
    "확장점 3종(등록·포인터·생성기): 코드베이스를 가리지 않는 부품 표(42장)",
    "남는 도구: 질문 3개(30장) + 첫날 체크리스트(43장) — 월요일 아침에 바로 쓴다"
  ], M, 4.25, 12.13, 2.2, { fs: 14, gap: 9 });
  s.addNotes("일반화 구간의 결론 슬라이드 — 60장 핵심 3문장의 ①번 미리 제시. 다음 구간은 설계 교훈 5종: '방법'이 아니라 SQLite가 보여준 '설계'의 회수.");
})();

// ============================================================ 설계 교훈 5종 + 기말 (46~53)
(function () { // 46. 교훈 ① 인터페이스
  const s = newSlide();
  chrome(s, { kicker: "설계 교훈 ①", title: "계층 사이 좋은 인터페이스 — 약속이 짧다", type: "T2 개념" });
  card(s, M, 1.7, 5.95, 3.0, C.tint2, C.lineC);
  s.addText("Pager ↔ B-Tree (11주)", { x: M + 0.24, y: 1.88, w: 5.4, h: 0.36, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "약속 1: \"페이지 번호를 주면 메모리 버퍼를 준다\" — B-Tree는 파일을 모른다",
    "약속 2: \"쓰겠다고 미리 말하면 커밋 또는 롤백을 보장한다\"",
    "두 문장으로 ACID의 절반이 한정된다"
  ], M + 0.24, 2.34, 5.5, 2.2, { fs: 12.5, gap: 7 });
  card(s, 6.78, 1.7, 5.95, 3.0, C.tint2, C.lineC);
  s.addText("VFS ↔ OS (12주)", { x: 7.02, y: 1.88, w: 5.4, h: 0.36, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "표 2개: sqlite3_vfs(시스템) + sqlite3_io_methods(열린 파일)",
    "iVersion으로 뒤에 메서드 추가 — 계약을 깨지 않고 진화",
    "짧은 계약 = 교체 가능성 — shim·테스트·이식이 전부 여기서"
  ], 7.02, 2.34, 5.5, 2.2, { fs: 12.5, gap: 7 });
  noteChip(s, M, 5.0, 12.13, "공통점: 인터페이스가 문장 몇 개(또는 표 2개)로 요약된다 — '각 계층은 바로 아래만 안다'(2주)의 실현.");
  s.addNotes("교훈 5종의 첫째. 근거 주차: 11주 Pager 약속 2개, 12주 VFS 표 2개, 2주 단방향 의존. 학생 과제에서도 '인터페이스를 몇 문장으로 요약 가능한가'가 설계 품질의 척도.");
})();

(function () { // 47. 교훈 ② 생성된 코드
  const s = newSlide();
  chrome(s, { kicker: "설계 교훈 ②", title: "생성된 코드 — 반복은 기계에게, 규율은 사람에게", type: "T2 개념" });
  const gens2 = [
    ["lemon", "parse.y 2,173줄 → ★parse.c 6,338줄", "상태 표를 손으로? 불가능"],
    ["mkkeywordhash", "키워드 표 → ★keywordhash.h 482줄", "완전 해시 충돌 0을 기계가"],
    ["mkopcodeh.tcl", "vdbe.c case → ★opcodes.h 239줄", "번호 관리 오류 원천 차단"],
    ["mksqlite3c.tcl", "src/* → ★sqlite3.c 271,131줄", "배포용 amalgamation (2주)"]
  ];
  gens2.forEach(function (g, i) {
    const y = 1.7 + i * 0.98;
    card(s, M, y, 12.13, 0.86, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(g[0], { x: M + 0.25, y: y, w: 2.9, h: 0.86, fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(g[1], { x: M + 3.3, y: y, w: 5.4, h: 0.86, fontSize: 12, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(g[2], { x: M + 8.85, y: y, w: 3.1, h: 0.86, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.1, margin: 0 });
  });
  bullets(s, [
    "규율: ★ 생성물은 손대지 않는다 — 원본을 고치고 다시 생성한다 (1주, 4·5주 시연의 원리)",
    "'코드가 코드를 만든다'는 1주 [그림 D]의 파이프라인 — 열여섯 주 뒤 확장점(생성기)의 정체였다"
  ], M, 5.75, 12.13, 1.1, { fs: 13, gap: 7 });
  s.addNotes("교훈 둘째. 근거: 1주 그림 D, 4주 keywordhash, 5주 lemon, 7주 opcodes.h, 2주 amalgamation. 줄 수는 deck-data.json.");
})();

(function () { // 48. 교훈 ③ 컴파일/실행 분리
  const s = newSlide();
  chrome(s, { kicker: "설계 교훈 ③", title: "컴파일/실행 분리 — 바이트코드를 사이에 두다", type: "T2 개념" });
  const flow2 = [["prepare", "SQL 텍스트 → Vdbe 프로그램 (3·4~6·9주)"], ["보관", "명령 배열 aOp — 재컴파일 없이 재실행 (7주)"], ["step", "sqlite3VdbeExec — pc를 기억하고 행마다 복귀 (7주)"]];
  flow2.forEach(function (f, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.0, C.tint2, C.lineC);
    s.addText(f[0], { x: x + 0.24, y: 2.0, w: w - 0.48, h: 0.5, fontSize: 19, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(f[1], { x: x + 0.24, y: 2.6, w: w - 0.46, h: 1.05, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.02, 2.8, 0.14);
  });
  bullets(s, [
    "같은 문장 n회 실행 = 컴파일 1회 — 바인딩만 바꿔 끼운다 (sqlite3_bind, 2주)",
    "플래너의 산출물도 이 프로그램 — '같은 SQL, 다른 프로그램'(9주)이 분리 덕분",
    "JVM·CPython·Lua VM이 같은 구도 — SQLite는 그 원형을 SQL 세계에 옮긴 사례 (35장)"
  ], M, 4.15, 12.13, 2.2, { fs: 14, gap: 9 });
  s.addNotes("교훈 셋째. 근거: 3주 prepare/step, 7주 Vdbe 재사용·Reset, 9주 플래너. 42장 대응표의 '가상머신' 행과 연결 — 분리를 안 하는 코드베이스(Redis)와의 갈림길.");
})();

(function () { // 49. 교훈 ④ 테스트가 사양서
  const s = newSlide();
  chrome(s, { kicker: "설계 교훈 ④", title: "테스트가 사양서 — 문서보다 엄격한 기대값", type: "T2 개념" });
  const t4 = [
    ["MC/DC 100%", "분기 커버리지의 강한 정의 — 항공 표준 문화, TH3가 달성 (14주)"],
    ["fuzz", "fuzzcheck·OSS-Fuzz — 생성 SQL로 크래시 탐색 (14주)"],
    ["이상 주입", "OOM: 모든 할당 실패 시뮬레이션 / I/O: test_vfs로 에러 주입 (12주 회수)"],
    ["코드 안의 장치", "assert · ALWAYS/NEVER · testcase() — 1~12주 발췌에 이미 다 있었다 (14주 회수)"]
  ];
  t4.forEach(function (t, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.1;
    card(s, x, y, 5.93, 1.9, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(t[0], { x: x + 0.26, y: y + 0.2, w: 5.4, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[1], { x: x + 0.26, y: y + 0.72, w: 5.45, h: 1.05, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 6.2, 12.13, "코드 + 테스트 + 커밋 메시지가 하나의 유닛(14주) — 테스트가 아키텍처를 지키고, 문화가 테스트를 지킨다.");
  s.addNotes("교훈 넷째. 근거: 14주 전체 + 12주 test_vfs 회수. '수정 3줄, 테스트 30줄' 패턴도 회수 — 기말 과제 채점에서 테스트 동반 여부를 본다고 예고.");
})();

(function () { // 50. 교훈 ⑤ 단일 언어·단일 파일
  const s = newSlide();
  chrome(s, { kicker: "설계 교훈 ⑤", title: "단일 언어 · 단일 파일 — 배포가 설계를 이끌었다", type: "T2 개념" });
  const c1 = [
    ["단일 언어 C", "외부 의존성 0 — 빌드가 어디서나 같다 (1주 조건 4가지)"],
    ["단일 파일", "sqlite3.c 하나 + sqlite3.h 하나 — amalgamation (2주)"],
    ["휴대성", "휴대폰·브라우저·항공기 — 세상에서 가장 많이 배포된 소프트웨어 (1주)"]
  ];
  c1.forEach(function (c, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.55, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.26, y: 2.02, w: w - 0.52, h: 0.46, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.26, y: 2.6, w: w - 0.5, h: 1.55, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  });
  card(s, M, 4.7, 12.13, 1.6, C.ink, C.inkSoft);
  s.addText("\"배포 단순성이 설계 결정의 축이었다 — 계층·생성기·테스트 전부가 '어디에나 끼워 넣을 것'이라는 목표에서 나왔다.\"", { x: M + 0.32, y: 4.7, w: 11.5, h: 1.6, fontSize: 14.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.32, margin: 0 });
  s.addNotes("교훈 다섯째(마지막). 근거: 1주 조건 4가지·세상 배포 사실, 2주 amalgamation. '배포가 설계를 이끈 사례' — 교훈 5종은 전부 이 문장으로 수렴한다고 정리.");
})();

(function () { // 51. 기말 안내
  const s = newSlide();
  chrome(s, { kicker: "기말 안내", title: "기말 — 범위 전 주차, 세 가지 형식", type: "T2 개념" });
  const ex = [
    ["경로 추적", "\"이 SQL이 어디를 지나는가\" — [그림 C]/[그림 B]를 문장으로 복원 (3~12주)"],
    ["EXPLAIN 읽기", "주어진 EXPLAIN 표에서 플래너의 결정과 실행 순서를 읽기 (7·9주)"],
    ["확장점 설계", "\"새 기능 X를 어디에 어떻게 넣겠는가\" — 28장 4조건이 채점 기준 (8·12·13주)"]
  ];
  ex.forEach(function (e, i) {
    const y = 1.75 + i * 1.28;
    card(s, M, y, 12.13, 1.12, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.25, y: y, w: 0.8, h: 1.12, fontSize: 30, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(e[0], { x: M + 1.15, y: y, w: 2.6, h: 1.12, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(e[1], { x: M + 3.9, y: y, w: 8.05, h: 1.12, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.18, margin: 0 });
  });
  card(s, M, 5.75, 12.13, 0.95, C.tint, C.lineC);
  s.addText("범위: 1~15주 전체 · 버전은 3.54.1 고정(배지와 동일) · 보고서형 선택자는 56장(발표)·57~58장(vtab 과제) 참조", { x: M + 0.26, y: 5.75, w: 11.6, h: 0.95, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  s.addNotes("계획서 34장. 중간고사(8주)와 같은 3형식이지만 범위가 전 주차로 확장. 답 예시에 쓸 그림이 오늘 5장·12장·24장 — 시험 직전 복습 덱으로 이 덱을 안내.");
})();

(function () { // 52. 안 다룬 파일 5개
  const s = newSlide();
  chrome(s, { kicker: "이후 읽을거리", title: "안 다룬 파일 5개 — src/에 그대로 있다 (ls 확인)", type: "T2 개념" });
  const files = [
    ["trigger.c", "1,581줄", "트리거의 코드 생성 — CREATE TRIGGER가 만드는 VDBE 프로그램 (5·6주 지식으로 바로 읽힌다)"],
    ["alter.c", "3,118줄", "ALTER TABLE 구현 — '테이블 이름 바꾸기'가 왜 어려운지를 보여 주는 파일 (스키마 = CREATE 문의 재파싱, 6주)"],
    ["window.c", "3,118줄", "윈도우 함수 — OVER() 절의 실행기 (8주 함수 등록 + 7주 실행 루프의 조합)"],
    ["pcache1.c", "1,287줄", "기본 페이지 캐시 구현 — pcache.c 인터페이스의 기본값 (11주)"],
    ["mutex_*.c", "4종", "뮤텍스 백엔드 — noop·unix·win·공통: VFS와 같은 '백엔드 교체' 패턴 (12주)"]
  ];
  files.forEach(function (f, i) {
    const y = 1.62 + i * 0.99;
    card(s, M, y, 12.13, 0.87, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(f[0], { x: M + 0.24, y: y, w: 2.1, h: 0.87, fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(f[1], { x: M + 2.45, y: y, w: 1.25, h: 0.87, fontSize: 12, bold: true, fontFace: MONO, color: C.acc, valign: "middle", margin: 0 });
    s.addText(f[2], { x: M + 3.85, y: y, w: 8.1, h: 0.87, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.12, margin: 0 });
  });
  noteChip(s, M, 6.6, 12.13, "다섯 모두 15주 안에 나온 지식의 조합으로 읽히는 크기 — 이것이 '과제로 남긴다'의 의미.");
  s.addNotes("줄 수는 3.54.1 실측(wc -l): trigger 1581·alter 3118·window 3118·pcache1 1287·mutex 4종(383+413+215+389). mutex가 VFS와 동형(백엔드 교체)임이 마지막 회수 포인트.");
})();

(function () { // 53. 계속 읽는 법 — 릴리스 노트
  const s = newSlide();
  chrome(s, { kicker: "이후 읽을거리", title: "계속 읽는 법 — 릴리스 노트가 이제 읽힌다", type: "T2 개념" });
  termCard(s, {
    x: M, y: 1.65, w: 7.3, h: 2.5, title: "릴리스 노트 읽기 (sqlite.org/changes.html)", fs: 12,
    lines: [
      ["3.55.0 (예시 — 미래)", 2],
      ["1. ALTER TABLE ... 개선  → alter.c! (52장)", 0],
      ["2. 플래너가 ... 최적화  → where.c (9주)", 0],
      ["3. 새 함수 ... 추가     → func.c 테이블 (8주)", 0],
      ["→ 항목마다 파일·계층·주차가 보인다", 1]
    ]
  });
  bullets(s, [
    "노트 항목 = 계층 지도 — 각 줄을 [그림 B]의 어느 칸인지 배치하며 읽는다",
    "diff가 읽힌다: 함수명 기준 git log -S · git show (14주 도구)",
    "교육적 가치 순서: 버그 수정 > 플래너 변경 > 새 기능"
  ], 8.15, 1.9, 4.58, 3.2, { fs: 12.5, gap: 9 });
  card(s, M, 4.45, 7.3, 1.85, C.tint, C.lineC);
  s.addText("버전 노트(교재)", { x: M + 0.24, y: 4.6, w: 3, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("다음 태그(3.55+)가 나와도 이 교재는 3.54.1 고정 — 새 학기 갱신 절차는 63장 체크리스트대로: 새 태그 → 발췌 재검증 → 배지 문자열 교체.", { x: M + 0.24, y: 4.94, w: 6.85, h: 1.25, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("계획서 36장. '이제 diff가 읽힌다'가 핵심 문장 — 15주 전에 이 페이지는 그냥 영어 목록이었다. 터미널 카드는 형식 예시(가상), 실제 노트는 sqlite.org에서.");
})();

(function () { // 54. 참여하지 않는 프로젝트에서 배우기
  const s = newSlide();
  chrome(s, { kicker: "이후 읽을거리", title: "참여하지 않는 프로젝트에서 배우기", type: "T2 개념" });
  const pts = [
    ["무기여(no contribution)", "기여를 받지 않는 대신 티켓·포럼·체크인이 전부 공개 — 읽기 전용으로 참여한다 (14주)"],
    ["공개 도메인", "저작권 포기 — 라이선스 걱정 없이 복사·수정·재배포 (1주)"],
    ["읽기 전용 참여의 모델", "질문(포럼) → 재현 → 커밋 읽기로 이어지는 경로 — 기여 PR 없이도 '기여자'처럼 학습"]
  ];
  pts.forEach(function (t, i) {
    const y = 1.78 + i * 1.6;
    card(s, M, y, 12.13, 1.44, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(t[0], { x: M + 0.28, y: y + 0.18, w: 11.5, h: 0.42, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[1], { x: M + 0.28, y: y + 0.66, w: 11.55, h: 0.7, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addNotes("계획서 37장. 학생들이 회사·오픈소스에서 'PR 없이 배우는' 태도의 정당성 부여. 14주 저자 익명화 문화와 연결.");
})();

(function () { // 55. 마지막 그림 — diagramB 전체 강조
  const s = newSlide();
  chrome(s, { kicker: "마지막 그림", title: "[그림 B] 완주판 — 전 계층 강조", type: "T4 구조" });
  diagramB(s, [0, 1, 2, 3, 4, 5, 6, 7], "\"SQLite를 배운 게 아니라 SQLite로 배웠다.\"");
  s.addNotes("3장의 무채색 판과 같은 그림의 채움판(완주) — ①~⑧ 전부 강조. 계획서 38장. 발표자: 완주 연출로 각 계층을 짚으며 15주를 마무리한다.");
})();

// ============================================================ 예비·심화 (56~59) + T7 (60~63)
(function () { // 56. 학생 발표 슬롯
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "학생 발표 슬롯 — 보고서형 기말 발표 가이드", type: "T2 개념" });
  const topics = [
    ["trigger.c 읽기", "CREATE TRIGGER가 만드는 VDBE 프로그램 해부 — EXPLAIN로 증명"],
    ["window.c 읽기", "OVER()의 실행 모델 — 집계(8주)와 서브루틴(7주 OP_Yield)의 만남"],
    ["확장점 비교 보고서", "다른 프로젝트의 등록 테이블 하나를 골라 SQLite와 나란히"],
    ["성능 실험", "ANALYZE·인덱스·페이지 크기 변화에 따른 EQP/실행시간 변화"]
  ];
  topics.forEach(function (t, i) {
    const x = M + (i % 2) * 6.2, y = 1.75 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 5.93, 1.6, C.tint2, C.lineC);
    s.addText(t[0], { x: x + 0.26, y: y + 0.18, w: 5.4, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(t[1], { x: x + 0.26, y: y + 0.64, w: 5.45, h: 0.85, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.5, 12.13, "발표 양식(5분): 문제 한 문장 → 경로([그림 C] 어디) → 근거 코드 1곳 → 시연 1개 — 이 덱의 슬라이드 문법 그대로.");
  s.addNotes("보고서형 기말 선택자용. 채점 기준: 경로 설명의 정확성·근거 코드 실존(3.54.1 grep)·시연 재현 가능성. 70장 양식 안내와 연결.");
})();

(function () { // 57. 후속 과제 — vtab 직접 구현 ①
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "후속 과제 — 가상 테이블 직접 구현 ① 골격", type: "T2 개념" });
  const steps5 = [
    ["1", "sqlite3_module 채우기", "xCreate·xConnect·xBestIndex·xOpen·xFilter·xNext·xColumn·xRowid — series.c를 본뜬다"],
    ["2", "sqlite3_create_module()", "모듈명 + 메서드 테이블 등록 — 12주 vfs_register와 같은 패턴"],
    ["3", "CREATE VIRTUAL TABLE", "xConnect가 선언하는 스키마 문자열 — CREATE TABLE 문법 그대로"],
    ["4", "xBestIndex 협상", "제약 배열 aConstraint에서 받을 것 argvIndex로 표시·estCost 반환"],
    ["5", "OP_V* 실행", "VOpen·VFilter·VColumn·VNext — 7주 실행 흐름도의 치환판 (13주)"]
  ];
  steps5.forEach(function (st, i) {
    const y = 1.62 + i * 0.99;
    card(s, M, y, 12.13, 0.87, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.2, y: y, w: 0.55, h: 0.87, align: "center", valign: "middle", fontSize: 22, bold: true, fontFace: KR, color: i === 0 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: M + 0.9, y: y, w: 3.3, h: 0.87, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(st[2], { x: M + 4.4, y: y, w: 7.55, h: 0.87, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.12, margin: 0 });
  });
  s.addNotes("후속 과제 상세 1/2 — 구현 골격 5단계. 예시 주제: CSV 읽기 vtab, 시계열 생성 vtab(시작·끝·단계), 로그 파일 vtab. 교재는 ext/misc/series.c(~300줄) 단 하나.");
})();

(function () { // 58. 후속 과제 — vtab 직접 구현 ②
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "후속 과제 — 가상 테이블 직접 구현 ② 평가와 팁", type: "T2 개념" });
  card(s, M, 1.7, 5.95, 3.4, C.tint2, C.lineC);
  s.addText("평가 기준", { x: M + 0.24, y: 1.88, w: 5.4, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "동작: SELECT·WHERE 제약 흡수까지 (xBestIndex가 제약을 받으면 SEARCH, 아니면 SCAN)",
    "설명: 협상 결과를 EQP 출력으로 해설 — 9주 어휘로",
    "품질: 확장점 4조건(28장) 자가 점검표 제출"
  ], M + 0.24, 2.32, 5.5, 2.6, { fs: 12.5, gap: 8 });
  card(s, 6.78, 1.7, 5.95, 3.4, C.tint2, C.lineC);
  s.addText("막히는 지점 (선배들의 지도)", { x: 7.02, y: 1.88, w: 5.4, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "xBestIndex: usable=0 제약은 절대 받지 않는다 — 정확성 문제",
    "xFilter: argv 순서 = argvIndex 번호 순 — 협상과 실행의 계약",
    "디버깅: EXPLAIN에서 OP_V* 목격 → gdb break xFilter (13주 큐시트 재사용)"
  ], 7.02, 2.32, 5.5, 2.6, { fs: 12.5, gap: 8 });
  card(s, M, 5.35, 12.13, 1.0, C.tint, C.lineC);
  s.addText("제출물: 보고서(모듈 표 + 호출 경로 설명 + 스크린샷) + 소스 diff — 발췌 규칙은 이 수업 슬라이드와 동일(3.54.1, 함수명 기준)", { x: M + 0.26, y: 5.35, w: 11.6, h: 1.0, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("후속 과제 상세 2/2. '막히는 지점'은 SQLite 포럼에 반복 등장하는 질문 top3. 심화 방향: xUpdate로 쓰기 가능 vtab, eponymous 테이블.");
})();

(function () { // 59. Q&A 카탈로그
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "남은 시간 Q&A — 오늘로 답할 수 있는 질문들", type: "T2 개념" });
  const qs2 = [
    ["SQLite는 왜 서버가 없나?", "① Interface의 설계 선택 — 프로세스 내 라이브러리, 파일이 곧 통신 (1·2주)"],
    ["WAL은 언제 좋나?", "읽기-쓰기 공존이 필요할 때 — 저널과의 fsync·동시성 비교표 (11주 33장)"],
    ["인덱스를 왜 남발하면 안 되나?", "인덱스도 B-Tree — 파일이 커지고 쓰기마다 balance (9·10주)"],
    ["대량 INSERT는 어떻게 빠르게?", "트랜잭션으로 묶기·저널 모드·page_size — 전부 ⑦ 계층의 결정 (11주)"],
    ["JSON·FTS5는 어디에 있나?", "src/json.c(내장 함수)와 ext/fts5/(vtab 기반) — 둘 다 이미 배운 확장점 (8·13주)"],
    ["다음에 뭘 읽으면 되나?", "52장의 5개 파일 → 릴리스 노트(53장) → vtab 과제(57장) 순서 추천"]
  ];
  qs2.forEach(function (q, i) {
    const y = 1.6 + i * 0.86;
    card(s, M, y, 12.13, 0.76, i % 2 ? C.tint2 : C.tint, C.lineC);
    s.addText(q[0], { x: M + 0.24, y: y, w: 4.55, h: 0.76, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 4.95, y: y, w: 7.0, h: 0.76, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("남는 시간 유도용 — 각 답에 '몇 주로 답되는지'를 붙여 두었다. 72장(다크)이 같은 목적의 종료판.");
})();

(function () { // 60. T7 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장 — 15주의 결론", type: "T7 정리" });
  const its6 = [
    ["4단계는 이식 가능하다", "지도 → 진입점 → 계층 → 변경 — Lua·Redis·커널 어디서든 같은 질문 (32~45장)"],
    ["확장점 = 뼈대", "등록 테이블·함수 포인터·생성기 — 찾는 날이 길을 잃지 않는 날 (14~31장)"],
    ["테스트 · 역사도 소스다", "기대값이 사양이고 커밋이 이유의 기록 — 코드만 읽으면 절반만 읽은 것 (14주)"]
  ];
  its6.forEach(function (it, i) {
    const y = 1.72 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.3, y: y + 0.18, w: 1.0, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: i === 0 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.5, y: y + 0.22, w: 10.4, h: 0.46, fontSize: 19, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.5, y: y + 0.74, w: 10.4, h: 0.6, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("\"SQLite를 배운 게 아니라 SQLite로 배웠다.\"", { x: M, y: 6.6, w: 12.13, h: 0.4, align: "center", fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addNotes("계획서 53장의 3문장 그대로 + 마지막 인용(45장에서 처음, 55장 그림과 함께 제시).");
})();

(function () { // 61. 15주 회고 — 그림 A 완주 연출
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "15주 회고 — 1주의 빈 상자가 15개가 되기까지", type: "T7 정리" });
  diagramA(s, 15);
  noteChip(s, M, 6.42, 11.4, "P1 우리가 어디쯤인지 알았고 · P2 텍스트가 명령어가 되었고 · P3 디스크에서 플래너까지 올라왔고 · P4 옆과 바깥까지 열었다.");
  s.addNotes("완주 연출: 발표 모드에서 이 장을 띄우고 1주 → 15주 상자를 손가락으로 짚으며 지나간다(계획서 '애니메이션 1→15'의 정적 구현). 각 페이즈 한 문장은 noteChip에.");
})();

(function () { // 62. 최종 읽을거리
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 최종 목록", type: "T7 정리" });
  const reading = [
    ["코드", "안 다룬 파일 5종", "trigger.c · alter.c · window.c · pcache1.c · mutex_*.c (52장) — 15주 지식의 조합으로 읽는 크기"],
    ["문서", "arch.html · testing.html 재독", "1주·14주에 읽은 두 문서를 이제 '아는 문장'으로 다시 — fileformat2.html까지 3종"],
    ["확장", "ext/misc/series.c 전체", "vtab 과제(57장)의 교재 — ~300줄, 전체를 읽을 수 있는 유일한 규모 (13주)"]
  ];
  reading.forEach(function (r, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 3.3, C.tint2, C.lineC);
    s.addText(r[0], { x: x + 0.26, y: 2.0, w: 1.6, h: 0.34, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(r[1], { x: x + 0.26, y: 2.4, w: w - 0.52, h: 0.8, fontSize: 16, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.05, margin: 0 });
    s.addText(r[2], { x: x + 0.26, y: 3.3, w: w - 0.52, h: 1.6, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 5.5, 11.5, "읽기 순서: 짧은 trigger.c → series.c → window.c → 문서 재독. 버전은 전부 3.54.1(태그 version-3.54.1) 고정.");
  s.addNotes("계획서 55장. 읽기 순서 카드는 '정독→실습→정독→재독' 리듬. 기말 후 2주 안에 trigger.c와 series.c를 먼저 권장.");
})();

(function () { // 63. 버전 노트 최종
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트(최종) — 교재는 3.54.1로 닫는다", type: "T7 정리" });
  card(s, M, 1.6, 12.13, 1.9, C.tint, C.lineC);
  s.addText("전 덱 배지 최종 점검 (제작 기록)", { x: M + 0.26, y: 1.74, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const vitems = [
    { text: "푸터: SQLite 3.54.1 · N주차/15 · 장/72 — 15개 덱 전부 동일 형식", options: { breakLine: true, color: C.txt } },
    { text: "발췌 헤더: \"SQLite 3.54.1 — src/파일.c : 함수()\" — 라인 번호 없음(이름 기준 규칙)", options: { breakLine: true, color: C.txt } },
    { text: "이 덱 발췌: parse.y 규칙 1건(8장)·week04/08 패치 재인용 — 전부 3.54.1 git grep 확인", options: { breakLine: true, color: C.txt } }
  ];
  s.addText(vitems, { x: M + 0.26, y: 2.1, w: 11.6, h: 1.3, fontSize: 12.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.35, margin: 0 });
  s.addText("다음 학기 갱신 절차 (부록 2 체크리스트)", { x: M, y: 3.8, w: 8, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "새 태그 checkout → 발췌 함수명 일괄 grep(부록 2 목록) → EXPLAIN·EQP 재캡처",
    "deck-data.json의 version 교체 → lib이 배지를 다시 생성 (스크립트는 무수정)",
    "키워드 수·opcode 수·줄 수 통계 재실측 — 슬라이드 수치와 대조"
  ], M, 4.2, 12.13, 1.9, { fs: 13, gap: 8 });
  s.addNotes("계획서 56장 + 부록 2의 실행 서술. '교재는 학기마다 언어가 아니라 버전이 바뀌는 교과서' — 갱신 절차가 곧 이 수업의 재현실험.");
})();

// ============================================================ 심화 (64~68) + 예비 (69~70)
(function () { // 64. 심화 — 다른 DB 엔진
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 다른 DB 엔진에 같은 질문: PostgreSQL", type: "T2 개념" });
  const pg = [
    ["지도는 어디", "src/backend/ — parser/ planner/ executor/ 디렉터리가 곧 계층"],
    ["진입점은 무엇", "exec_simple_query — SQL 하나의 시작 (postgres 서버 프로세스 안)"],
    ["쉬운 변경은 무엇", "새 SQL 함수 — CREATE FUNCTION으로 등록 (C 코드 함수 확장)"]
  ];
  pg.forEach(function (r, i) {
    const y = 1.75 + i * 1.25;
    card(s, M, y, 7.4, 1.1, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.24, y: y, w: 2.4, h: 1.1, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.75, y: y, w: 4.5, h: 1.1, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  });
  bullets(s, [
    "같은 3열이 채워진다 — SQLite에서 훈련한 질문이 그대로 작동",
    "대응: parser/↔②③ · planner/↔9주 where.c · executor/↔⑤ VDBE",
    "차이: 서버 프로세스·프로세스 모델 — ① Interface가 완전히 다른 모양"
  ], 8.25, 1.95, 4.48, 3.6, { fs: 12.5, gap: 9 });
  noteChip(s, M, 5.75, 7.4, "과제 응용: 다른 DB 엔진 한 곳의 3열 표 채워 오기 — 34장 표의 5행째로.");
  s.addNotes("같은 질문 다른 엔진 — PostgreSQL은 '디렉터리=계층'이 더 선명한 케이스. MySQL(8.0 optimizer)도 같은 방식으로 접근 가능하다고 언급.");
})();

(function () { // 65. 심화 — Lua 더 깊이
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — Lua 더 깊이: 파일 단위 대응", type: "T4 구조" });
  const rowsL = [
    ["llex.c", "lexer — 토큰화", "tokenize.c (4주)"],
    ["lparser.c", "파서 — 구문 트리", "parse.y + ★parse.c (5주)"],
    ["lcode.c", "코드 생성 — 바이트코드", "expr.c·select.c + vdbeaux.c (6주)"],
    ["lvm.c", "가상머신 — luaV_execute", "vdbe.c — sqlite3VdbeExec (7주)"],
    ["lapi.c", "공개 API — lua_pcall 등", "main.c·vdbeapi.c (① Interface)"]
  ];
  rowsL.forEach(function (r, i) {
    const y = 1.7 + i * 0.96;
    card(s, M, y, 12.13, 0.87, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 2.2, h: 0.87, fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.6, y: y, w: 4.3, h: 0.87, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 7.1, y: y, w: 4.85, h: 0.87, fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
  });
  noteChip(s, M, 6.55, 12.13, "35장의 3단 대응을 파일 단위로 — Lua를 열어 볼 학생을 위한 지도. 왼쪽 파일명이 오른쪽 '주차'로 번역된다.");
  s.addNotes("Lua 실제 파일명(llex·lparser·lcode·lvm·lapi·lobject 등) — 저장소 밖 지식이지만 안정적인 공개 구조. luaK_code↔sqlite3VdbeAddOp3 대응이 백미.");
})();

(function () { // 66. 심화 — Redis 더 깊이
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — Redis 더 깊이: 명령 테이블의 구조", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.65, w: 7.5, h: 2.3, file: "redisCommandTable 항목 (구조 스케치 — 발췌 아님)", fs: 12,
    lines: [
      ["{ \"get\", 2, \"read-only fast\", 0, NULL, getCommand ... },", 1],
      ["{ \"set\", -3, \"write deny-oom\", 0, NULL, setCommand ... },", 0],
      ["이름 · 인자수(-1=가변) · 플래그 · 구현 포인터", 2]
    ],
    caption: " FUNCTION(name, nArg, flags, xFunc) 매크로와 칸 하나하나 대응 — 8주 func.c 표와 동형."
  });
  bullets(s, [
    "인자수 검사도 테이블이: get은 2(명령+키), set은 -3(가변) — hello()의 \"wrong number\"와 같은 자리",
    "processCommand가 표를 조회해 proc을 호출 — OP_Function의 xSFunc 호출과 같은 그림",
    "플래그(write·read-only)는 트랜잭션·복제 정책의 재료 — 계약이 테이블 칸에 산다 (28장 ④조건)"
  ], 8.35, 1.95, 4.38, 4.0, { fs: 12.5, gap: 10 });
  noteChip(s, M, 6.2, 12.13, "동형 판정 — Redis 명령 표를 읽을 줄 안다면, SQLite의 함수 등록·인자 검사·플래그는 이미 아는 것이다. 방법론 이식의 실감.");
  s.addNotes("Redis 명령 테이블 필드(이름·arity·플래그·proc) — SQLite FUNCTION 매크로와 1:1. '구조 스케치 — 발췌 아님' 표기로 새 발췌 규칙 준수.");
})();

(function () { // 67. 심화 — 커널 VFS 더 깊이
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 커널 VFS 더 깊이: file_operations", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.65, w: 7.5, h: 2.3, file: "struct file_operations (필드 스케치 — 발췌 아님)", fs: 12,
    lines: [
      ["struct file_operations {", 0],
      ["  int (*open)   (struct inode *, struct file *);", 1],
      ["  ssize_t (*read)  (struct file *, char *, size_t, loff_t *);", 1],
      ["  int (*release)(struct inode *, struct file *);", 0],
      ["};", 0]
    ],
    caption: "sqlite3_io_methods(xOpen·xRead·xClose)와 같은 모양 — 시그니처만 커널식."
  });
  bullets(s, [
    "읽기 경로: sys_read → vfs_read → file->f_op->read(...) — 이중 포인터까지 동일",
    "ext4의 ext4_file_ops, tmpfs의 shmem 파일 연산 — 테이블을 다르게 채운 '백엔드'",
    "모듈(.ko)은 이 표를 채워 등록 — 커널 본체를 재컴파일하지 않는다"
  ], 8.35, 1.95, 4.38, 4.0, { fs: 12.5, gap: 10 });
  noteChip(s, M, 6.2, 12.13, "12주 sqlite3_io_methods가 이 표의 축소판 — VFS shim·vtab·file_operations까지, 함수 포인터 테이블은 어디서나 같은 문법이다.");
  s.addNotes("39~40장의 심화. 실제 커널 헤더는 include/linux/fs.h — 읽어볼 거리로. lua/redis/커널 3장(65~67)은 전부 '구조 스케치' 표기로 새 발췌 규칙 준수.");
})();

(function () { // 68. 심화 — 확장점 설계 연습
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 여러분의 프로젝트에 확장점 설계하기", type: "T2 개념" });
  const steps6 = [
    ["1 변하는 것 찾기", "새로 자주 생기는 것이 무엇인가 — 함수? 커맨드? 파일시스템? 플러그인?"],
    ["2 인터페이스 좁히기", "계약을 문장 2개(또는 표 1개)로 쓸 수 있게 — Pager의 약속 2개처럼 (46장)"],
    ["3 등록 방식 선택", "테이블 행(데이터) vs 함수 포인터(행동) vs 생성기(표) — 25~27장 기준"],
    ["4 테스트 봅 달기", "관찰 shim·주입 지점부터 먼저 — vfstrace/test_vfs가 본보기 (28장 ②조건)"]
  ];
  steps6.forEach(function (st, i) {
    const x = M + (i % 2) * 6.2, y = 1.78 + Math.floor(i / 2) * 2.16;
    card(s, x, y, 5.93, 1.96, C.tint2, C.lineC);
    s.addText(st[0], { x: x + 0.26, y: y + 0.2, w: 5.4, h: 0.42, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.26, y: y + 0.7, w: 5.45, h: 1.15, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 6.25, 12.13, "역순 경고: 테스트 봅(4)을 먼저 만들면 나머지 설계가 저절로 좁혀진다 — SQLite가 test_vfs를 먼저 품은 이유.");
  s.addNotes("기말 '확장점 설계' 형식의 연습 문제로도 사용 가능. 학생 자신의 코드에 4단계 적용해 오게 하면 토론 시간이 된다.");
})();

(function () { // 69. 예비 — 빠른 복습 퀴즈
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 빠른 복습 퀴즈 8제 (정답은 각 줄 오른쪽)", type: "T2 개념" });
  const quiz = [
    ["a = 2 는 opcode 몇 개로?", "Integer·Column·Eq 3개 (6주)"],
    ["SELECT b FROM t의 t는 트리에서?", "SrcList의 항목 — 트리엔 이름만 (5주)"],
    ["EXPLAIN의 OpenRead p2는?", "루트 페이지 번호 (7주)"],
    ["페이지 크기는 헤더 어디에?", "오프셋 16~17 (10 00 = 4,096) (10주)"],
    ["핫 저널은 언제 재생되나?", "재오픈 시 저널 존재+유효하면 (11주)"],
    ["unixRead의 짧은 읽기는?", "0으로 채운다 — 에러 아님 (12주)"],
    ["hello()의 구현 포인터는 어디에?", "OP_Function의 p4 (8주)"],
    ["generate_series는 디스크를 쓰나?", "안 쓴다 — 커서는 구조체 (13주)"]
  ];
  quiz.forEach(function (q, i) {
    const x = M + (i % 2) * 6.2, y = 1.62 + Math.floor(i / 2) * 1.28;
    card(s, x, y, 5.93, 1.14, C.tint2, C.lineC);
    s.addText("Q" + (i + 1), { x: x + 0.2, y: y + 0.12, w: 0.7, h: 0.4, fontSize: 14, bold: true, fontFace: MONO, color: C.acc, margin: 0 });
    s.addText(q[0], { x: x + 0.95, y: y + 0.14, w: 4.75, h: 0.44, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[1], { x: x + 0.2, y: y + 0.64, w: 5.55, h: 0.4, fontSize: 11.5, fontFace: KR, color: C.pri, margin: 0 });
  });
  s.addNotes("시간이 남을 때 질문-10초-정답 진행. 전부 이 덱 앞부분(5~13장)과 직결 — 기말 '경로 추적' 형식의 워밍업.");
})();

(function () { // 70. 예비 — 기말 보고서 양식
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 기말 보고서 양식 안내", type: "T2 개념" });
  const fmt = [
    ["표지·개요", "제목 · 대상(파일/확장점) · 버전 배지 \"SQLite 3.54.1 · version-3.54.1\" 한 줄"],
    ["경로 설명", "[그림 C]/[그림 B] 스타일 다이어그램 1개 — 이 덱의 그림 문법 재사용"],
    ["발췌", "함수명 기준, 헤더 \"SQLite 3.54.1 — src/파일.c : 함수()\" — 15줄 이내 규칙 그대로"],
    ["실험·시연", "EXPLAIN/EQP/gdb/로그 캡처 — 재현 명령줄 필수 (큐시트 형식)"],
    ["결론", "핵심 3문장 + 열리는 질문 1개 — T7 형식 그대로"]
  ];
  fmt.forEach(function (f, i) {
    const y = 1.66 + i * 1.02;
    card(s, M, y, 12.13, 0.9, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(f[0], { x: M + 0.25, y: y, w: 2.5, h: 0.9, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(f[1], { x: M + 2.9, y: y, w: 9.05, h: 0.9, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addNotes("보고서 양식 = 이 수업의 슬라이드 문법 그대로 — '형식을 이미 15주 연습했다'는 안내. 채점 루브릭은 56·58장과 동일 맥락.");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 재시연 대안
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "재시연이 여의치 않을 때 — 슬라이드가 곧 기록", type: "예비" });
  const its7 = [
    ["녹화 하이라이트가 없으면", "15·18·21장(소개) + 16·19·22장(결과)이 diff·기대 출력을 전부 담고 있다 — 순서대로 넘기며 낭독"],
    ["터미널 사고(폰트·인코딩)", "19장 diff --stat과 22장 xSync 카운트는 슬라이드 수치로 대체 가능"],
    ["시간 부족", "변경 2(hello)만 재생 — 가장 짧고 완결(10줄 → 결과 → 확장점)"],
    ["질문 폭주", "24장(세 diff 나란히)으로 점프 — 대부분 질문이 이 한 장으로 수렴"]
  ];
  its7.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, C.inkCard, C.inkSoft);
    s.addText(it[0], { x: x + 0.22, y: y + 0.16, w: 5.5, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: y + 0.56, w: 5.55, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  s.addNotes("다크 예비 1 — 이 덱은 시연이 없는 구성이라 실패 요소 자체가 적다. 슬라이드=실험 기록 원칙이 그대로 구원자.");
})();

(function () { // 72. 다크 예비 — 종료
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 15주를 닫으며", type: "예비" });
  s.addText("SQLite를 배운 게 아니라, SQLite로 배웠다.", { x: M, y: 1.9, w: 12.13, h: 0.7, align: "center", fontSize: 24, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("다음에 만날 코드베이스에서 던질 첫 질문", { x: M, y: 3.0, w: 12.13, h: 0.4, align: "center", fontSize: 14, fontFace: KR, color: C.codeHl, margin: 0 });
  const qs3 = [
    "\"지도부터 — 디렉터리가 무엇을 말하나?\"",
    "\"진입점은 — 누가 이 코드를 부르나?\"",
    "\"확장점은 — 새 항목이 데이터 한 줄인가?\""
  ];
  qs3.forEach(function (q, i) {
    const y = 3.6 + i * 0.86;
    card(s, 2.6, y, 8.13, 0.72, C.inkCard, C.inkSoft);
    s.addText(q, { x: 2.6, y: y, w: 8.13, h: 0.72, align: "center", valign: "middle", fontSize: 14.5, fontFace: KR, color: C.lmut, margin: 0 });
  });
  s.addText("감사합니다 — 질문은 지금, 그리고 포럼에서도.", { x: M, y: 6.45, w: 12.13, h: 0.36, align: "center", fontSize: 13, fontFace: KR, color: C.lmut, margin: 0 });
  s.addNotes("다크 예비 2 — 종료 연출. 첫 질문 3개는 4단계+확장점의 압축. 남은 시간 Q&A(59장과 연결).");
})();

p.writeFile({ fileName: "../decks/week15.pptx" }).then(function () {
  console.log("week15 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
