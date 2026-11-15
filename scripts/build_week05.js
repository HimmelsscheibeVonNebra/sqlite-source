// week05 deck — SQLite 소스 분석 강의 5주차 (72장)
// 5주 — 파서와 Lemon (계층 ③ Parser)
// 발췌: SQLite 3.54.1 src/parse.y · ★parse.c(빌드 루트 생성물) · tool/lemon.c · tool/lempar.c · src/sqliteInt.h
// 실측: YYNSTATE 600 / YYNRULE 412 / YYNTOKEN 187 / yy_action 2,377항목 / parse.c 6,338줄
// /tmp/w05lemon에서 lemon 시연 검증: explain ::= DOKDO → conflict 0, 무우선순위 이항 규칙 → "50 parsing conflicts."
// 버전 노트: 3.54.1 실측 — expr(A) ::= expr(A) PLUS|MINUS(OP) expr(Y). / expr(A) ::= idj(X). / yy_reduce 반환형 YYACTIONTYPE / %extra_context
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "5주 — 파서와 Lemon";

const lib = makeLib(p, { week: 5, foot: "SQLite 소스 분석 · 5주 — 파서와 Lemon", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;

// ③ Parser 계층색 (deck-lib LAYERS[2])
const P3 = "27958C";
// 트리 노드 카드: 대형 그림(24장)·총판(20장)용
function nodeBox(s, x, y, w, h, title, sub, fill, tcol) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: fill || C.tint2 }, line: { color: P3, width: 1.1 }, shadow: sh() });
  s.addText(title, { x: x + 0.08, y: y + 0.05, w: w - 0.16, h: 0.3, align: "center", fontSize: 13, bold: true, fontFace: MONO, color: tcol || C.txt, margin: 0 });
  if (sub) s.addText(sub, { x: x + 0.08, y: y + 0.34, w: w - 0.16, h: h - 0.4, align: "center", fontSize: 11.5, fontFace: KR, color: tcol ? "F0F7F5" : C.mut, valign: "top", lineSpacingMultiple: 1.05, margin: 0 });
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 제목 (다크)
  const s = newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스", { x: M, y: 1.66, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("파서와 Lemon —\n토큰에서 트리로", { x: M, y: 2.08, w: 9.6, h: 1.95, fontSize: 48, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("5주 — 계층 ③ Parser · P2 위에서 아래로 둘째 칸", { x: M, y: 4.12, w: 9.4, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/parse.y · ★parse.c(생성물) · tool/lemon.c · tool/lempar.c    |    시연: 문법 규칙 1줄 추가(변경 2호)", { x: M, y: 5.70, w: 11.9, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("5", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("5주차 — 계층 ③ Parser. 지난주 토큰 배열이 오늘 트리가 된다. 핵심 메시지: parse.y는 문법이 아니라 '문법+각 규칙에서 실행할 C 코드'다. 파서는 트리를 만들 뿐 의미를 모른다.");
})();

(function () { // 2. 그림 A
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 5주", type: "T1 로드맵" });
  diagramA(s, 5);
  noteChip(s, M, 6.42, 9.6, "P2 위→아래 둘째 계층 — 지난주 ② 토크나이저가 잘라 준 토큰이 오늘 트리가 된다. 다음은 ④ 코드 생성(6주).");
  s.addNotes("P1(1~3주) 완료, P2(4~8주) 진행 중. 5주 상자만 ▣. 4→5→6주가 '토큰→트리→명령어'로 한 호흡임을 강조.");
})();

(function () { // 3. 그림 B
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "계층 ③ Parser — parse.y가 lemon을 거쳐 ★parse.c로", type: "T1 로드맵" });
  diagramB(s, [2], "★ = 빌드 시 생성 파일. src/parse.y —(tool/lemon.c)→ ★parse.c + parse.h(TK_ 상수) — 1주 그림 D의 lemon 갈래가 오늘 본무대.");
  s.addNotes("③ 칸의 parse.y는 사람이 쓰는 문법 원본, ★parse.c는 lemon이 만든 생성물(빌드 루트에 6,338줄). 위(② tokenize.c)는 토큰을 주고, 아래(④ select.c 등)는 트리를 받는다.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 토큰 배열과 '아직 안 되는 것'", type: "T1 로드맵" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 1.8, file: "src/tokenize.c : sqlite3RunParser() (4주 발췌)", fs: 12,
    lines: [
      ["      sqlite3Parser(pEngine, tokenType, pParse->sLastToken);", 1]
    ],
    caption: "4주 루프의 마지막 한 줄 — 토큰 하나를 만들어 파서에게 밀어 준다. 오늘 이 한 줄 안으로 들어간다."
  });
  card(s, 8.5, 1.5, 4.23, 1.8, C.tint, C.lineC);
  s.addText("4주 시연(변경 1호) 회수", { x: 8.72, y: 1.62, w: 3.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("키워드 DOKDO를 추가했더니 —\n토큰은 인식됐지만(TK_EXPLAIN 별칭)\n'자기 문법'은 없었다 → 오늘의 시연 예고", { x: 8.72, y: 1.94, w: 3.9, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  bullets(s, [
    "4주 산출물: 토큰 열 (종류 TK_*, 원문 포인터, 길이) — 복사 없이 원문 버퍼를 가리킨다",
    "'토큰은 되는데 문법은 안 된다'를 에러 메시지 이동으로 봤다 — 오늘 문법을 채운다",
    "TK_ 상수의 고향이 ★parse.h(lemon 생성)라는 사실도 오늘 설명한다",
    "오늘의 목표 3가지: ① parse.y 읽는 법 ② ★parse.c의 정체 ③ 문법 1줄 추가 시연(변경 2호)"
  ], M, 3.85, 12.1, 2.1, { fs: 14.5, gap: 8 });
  weekTrack(s, 5, "5주차 — P2 위에서 아래로(4~8주), 계층 ③ Parser");
  s.addNotes("인계 장: 토큰 배열(4주 산출) + 변경 1호의 남은 숙제. 'DOKDO는 문법이 없다'가 오늘 시연(변경 2호)의 떡밥.");
})();

// ============================================================ LALR 개념 (5~10)
(function () { // 5. 파서가 하는 일
  const s = newSlide();
  chrome(s, { kicker: "개념", title: "파서가 하는 일 — 토큰 열을 트리로", type: "T2 개념" });
  const its = [
    ["한다", ["토큰의 '나열 규칙'(문법)이 맞는지 판정", "맞으면 규칙마다 트리 조각을 조립", "규칙이 확정되는 순간 C 액션 코드 실행"], C.accSoft, C.acc],
    ["안 한다", ["테이블 t가 무슨 테이블인지 모른다", "b가 몇 번 열인지 모른다", "=의 비교 대상 타입도 모른다 — 이름만 다룬다"], C.tint2, C.lineC]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 6.2;
    card(s, x, 1.8, 5.93, 2.75, it[2], it[3]);
    s.addText("파서가 " + it[0], { x: x + 0.25, y: 1.98, w: 5.4, h: 0.4, fontSize: 17, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    bullets(s, it[1], x + 0.25, 2.5, 5.45, 1.9, { fs: 13.5, gap: 7 });
  });
  noteChip(s, M, 4.85, 12.13, "'의미'는 6주(이름 해석)의 일 — 오늘 만든 트리는 이름뿐인 트리다. 이 구분이 이번 주와 다음 주의 경계선.");
  bullets(s, [
    "입력: SELECT(KW) ID(b) KW(FROM) ID(t) KW(WHERE) ID(a) OP(=) INT(2) — 4주 토크나이저의 출력",
    "출력: Select 트리 — pEList(b) / pSrc(t) / pWhere(a=2) (24장에서 완성판)"
  ], M, 5.45, 12.1, 1.2, { fs: 13.5, gap: 6 });
  s.addNotes("메시지 1개: 파서=통사 구조만, 의미 없음. 오른쪽 '안 한다' 목록이 25장(트리에 없는 것)·6주의 동기.");
})();

(function () { // 6. LALR 개념 ① bottom-up
  const s = newSlide();
  chrome(s, { kicker: "LALR(1) 개념 ①", title: "바닥에서부터 쌓아 올려 줄인다 — bottom-up", type: "T2 개념" });
  const steps = [
    ["입력 토큰", "SELECT b FROM t WHERE a = 2 ;", "그대로 두고"],
    ["규칙 적용", "oneselect ::= SELECT ... where_opt(Y) ...", "뒤에서부터 접어서"],
    ["비단말 축소", "where_opt → expr → term → idj → ID", "큰 덩어리로"],
    ["시작 기호", "cmd ::= select — 문장 하나 완성", "reduce의 종착역"]
  ];
  steps.forEach(function (st, i) {
    const x = M + i * 3.08, w = 2.88;
    card(s, x, 1.85, w, 2.5, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.16, y: 2.0, w: w - 0.32, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: i === 3 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.16, y: 2.4, w: w - 0.32, h: 1.1, fontSize: 12, fontFace: MONO, color: C.txt, valign: "top", lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(st[2], { x: x + 0.16, y: 3.85, w: w - 0.32, h: 0.34, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) arrowR(s, x + w + 0.01, 3.0, 0.18);
  });
  bullets(s, [
    "top-down(재귀 하강)이 위에서 규칙을 펼치면, bottom-up은 입력을 스택에 쌓아 규칙 우변 완성 시 줄인다(reduce)",
    "'LALR(1)' = Look-Ahead LR(1) — 다음 토큰 딱 1개만 보고 shift/reduce를 결정 (47장 심화)",
    "SQLite는 Lemon이 만들어 준 bottom-up LALR(1) 파서를 쓴다 — 손으로 쓴 재귀 하강 파서가 아니다"
  ], M, 4.7, 12.1, 1.8, { fs: 14, gap: 8 });
  s.addNotes("개념 1/3장. 'reduce=규칙으로 줄이기' 동사를 이 장에서 심는다. 다음 장에서 a=2로 실연.");
})();

(function () { // 7. LALR 개념 ② shift/reduce 그림
  const s = newSlide();
  chrome(s, { kicker: "LALR(1) 개념 ②", title: "shift / reduce — 예시 쿼리의 a = 2로 시연", type: "T4 구조" });
  const panels = [
    ["① 입력 시작", ["(스택 비어 있음)"], "입력:  a = 2 ;", "shift"],
    ["② 토큰 적재", ["ID(a)"], "입력:  = 2 ;", "shift"],
    ["③ 연산자 적재", ["ID(a)", "EQ"], "입력:  2 ;", "shift"],
    ["④ 우변 완성", ["ID(a)", "EQ", "INT(2)"], "", "reduce!"],
    ["⑤ 리프 축소", ["expr", "EQ", "expr"], "expr ::= idj", "reduce!"],
    ["⑥ 이항 완성", ["expr(TK_EQ)"], "expr ::= expr EQ expr", "트리 완성"]
  ];
  panels.forEach(function (pn, i) {
    const x = M + i * 2.045, w = 1.93, y = 1.72;
    card(s, x, y, w, 3.3, (i === 4 || i === 5) ? C.accSoft : C.tint2, (i === 4 || i === 5) ? C.acc : C.lineC);
    s.addText(pn[0], { x: x + 0.07, y: y + 0.08, w: w - 0.14, h: 0.3, align: "center", fontSize: 11, bold: true, fontFace: KR, color: (i === 4 || i === 5) ? "7A4A05" : C.pri, margin: 0 });
    pn[1].forEach(function (chip, k) {
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.18, y: y + 0.5 + (pn[1].length - k) * 0.4, w: w - 0.36, h: 0.34, rectRadius: 0.04, fill: { color: i === 5 ? P3 : C.bg }, line: { color: P3, width: 1 } });
      s.addText(chip, { x: x + 0.18, y: y + 0.5 + (pn[1].length - k) * 0.4, w: w - 0.36, h: 0.34, align: "center", valign: "middle", fontSize: 10.5, bold: true, fontFace: MONO, color: i === 5 ? "FFFFFF" : C.txt, margin: 0 });
    });
    if (pn[2]) s.addText(pn[2], { x: x + 0.07, y: y + 2.3, w: w - 0.14, h: 0.5, align: "center", fontSize: 10.5, fontFace: MONO, color: C.mut, valign: "top", margin: 0 });
    s.addText(pn[3], { x: x + 0.07, y: y + 2.85, w: w - 0.14, h: 0.34, align: "center", fontSize: 11.5, bold: true, fontFace: KR, color: (i >= 3) ? C.acc : C.txt, margin: 0 });
    if (i < 5) arrowR(s, x + w + 0.005, y + 1.6, 0.11);
  });
  bullets(s, [
    "shift = 입력 토큰 하나를 스택에 쌓기 / reduce = 스택 위가 어떤 규칙의 우변과 같아지면 그 조각을 좌변(비단말) 하나로 교체",
    "⑤→⑥의 두 번 reduce가 일어나는 동안 액션 코드가 실행되어 Expr 노드가 만들어진다(18~19장) — 그림 속 idj가 19장 규칙 ④다",
    "단순한 a = 2에도 규칙이 3개 개입 — 문법 전체는 규칙 412개(3.54.1 실측)"
  ], M, 5.25, 12.1, 1.5, { fs: 13, gap: 6 });
  s.addNotes("이 덱의 개념 그림 ①. 스택 칩이 위로 쌓이고 reduce마다 색이 바뀐다. ⑥의 expr(TK_EQ)이 곧 24장 트리의 pWhere 루트.");
})();

(function () { // 8. LALR 개념 ③ 상태 테이블
  const s = newSlide();
  chrome(s, { kicker: "LALR(1) 개념 ③", title: "파서의 본체는 표 — (상태, 입력) → 동작", type: "T2 개념" });
  const widths = [1.7, 2.3, 2.4, 3.4], x0 = M + 0.2;
  s.addText("상태", { x: x0, y: 1.62, w: widths[0], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("다음 토큰", { x: x0 + 1.78, y: 1.62, w: widths[1], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("동작", { x: x0 + 4.16, y: 1.62, w: widths[2], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("의미", { x: x0 + 8.19, y: 1.62, w: widths[3], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const rows = [
    [["0", 0, 13, 1, MONO, C.acc], ["SELECT", 0, 12.5, 0, MONO], ["shift 2", 0, 12.5, 0, MONO], ["상태 0에서 SELECT를 보면 2번 상태로 이동", 1, 12.5], 1],
    [["2", 0, 13, 0, MONO], ["ID", 0, 12.5, 0, MONO], ["shift 60", 0, 12.5, 0, MONO], ["TK_ID=60 — 토큰 번호가 곧 상태 번호와 만난다", 1, 12.5], 0],
    [["7", 0, 13, 0, MONO], ["EQ", 0, 12.5, 0, MONO], ["reduce 84", 0, 12.5, 0, MONO], ["규칙 84번(cmd ::= select)으로 줄인다", 1, 12.5], 0],
    [["…", 0, 13, 0, MONO], ["…", 0, 12.5, 0, MONO], ["…", 0, 12.5, 0, MONO], ["이 표가 yy_action[] 2,377항목 — 손으로 만들 수 없다", 1, 12.5], 1]
  ];
  rows.forEach(function (r, i) {
    const y = 1.98 + i * 0.62;
    r.slice(0, 4).forEach(function (c, j) {
      const x = x0 + [0, 1.78, 4.16, 8.19][j];
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: widths[j] - 0.08, h: 0.56, rectRadius: 0.04, fill: { color: r[4] ? C.accSoft : (i % 2 ? C.tint2 : C.tint) }, line: { color: r[4] ? C.acc : C.lineC, width: r[4] ? 1 : 0.6 } });
      s.addText(c[0], { x: x + 0.08, y: y, w: widths[j] - 0.24, h: 0.56, align: j > 2 ? "left" : "center", valign: "middle", fontSize: c[2], bold: !!c[3], fontFace: c[4] || KR, color: c[5] || C.txt, margin: 0 });
    });
  });
  card(s, M, 4.75, 12.13, 1.35, C.tint, C.lineC);
  s.addText("3.54.1 ★parse.c 실측 (deck-data·parse.c grep)", { x: M + 0.24, y: 4.88, w: 6.0, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "YYNSTATE 600 (상태 수) · YYNRULE 412 (규칙 수) · YYNTOKEN 187 (토큰 수)", options: { breakLine: true, color: C.txt } },
    { text: "yy_action[] 2,377항목 · parse.c 총 6,338줄 — 이 숫자들이 26장에서 실물로 등장", options: { breakLine: true, color: C.mut } }
  ], { x: M + 0.24, y: 5.2, w: 11.6, h: 0.8, fontSize: 13, fontFace: KR, valign: "top", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("표 위 3행은 '개념 예시'(값은 parse.out에서 따온 그림), 아래 카드가 실측. 파서=표 라는 통찰이 26장(yy_action[])과 30장(lemon이 표를 계산)의 준비.");
})();

(function () { // 9. 왜 생성기를 쓰나
  const s = newSlide();
  chrome(s, { kicker: "개념", title: "왜 파서 생성기를 쓰나 — 크기와 정확성", type: "T2 개념" });
  const ys = [1.8, 3.35, 4.9];
  const its = [
    ["크기", "규칙 412개 × 상태 600개짜리 표를 손으로? — 작성도 어렵지만 수정이 불가능하다"],
    ["정확성", "모든 (상태, 토큰) 조합에 동작이 정확히 하나 — 검증은 기계가 (lemon이 conflict 검사)"],
    ["유지보수", "문법을 바꾸면 표를 다시 계산 — 시연에서 규칙 1줄이 표 전체를 재생성한다(41장~)"]
  ];
  its.forEach(function (it, i) {
    card(s, M, ys[i], 12.13, 1.45, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.28, y: ys[i] + 0.12, w: 2.4, h: 0.5, fontSize: 17, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: M + 2.6, y: ys[i] + 0.14, w: 9.3, h: 1.15, fontSize: 14, fontFace: KR, color: C.txt, valign: "top", lineSpacingMultiple: 1.25, margin: 0 });
  });
  noteChip(s, M, 6.5, 12.13, "yacc(1975)가 내린 결론과 같다 — SQLite는 2000년대에도 같은 결론: 문법은 데이터(파일)로, 파서는 코드(생성물)로.");
  s.addNotes("'생성된 파일은 손대지 않는다'(1주) 원칙의 이유가 여기 있다: 표는 계산 결과다. 변경은 언제나 원본 parse.y에서.");
})();

(function () { // 10. yacc가 아니라 Lemon인 이유
  const s = newSlide();
  chrome(s, { kicker: "개념", title: "yacc/bison이 아니라 Lemon인 이유", type: "T2 개념" });
  const its = [
    ["재진입 가능", "전역 변수 없음 — 파서 상태는 구조체 안. %extra_context로 문맥만 전달(13장)", "③"],
    ["토큰 소유권", "%destructor — 에러 시 스택에 남은 트리 조각을 문법이 정한 방식으로 해지(14장)", "④"],
    ["에러 제어", "%syntax_error / %stack_overflow — 'near ...: syntax error'의 출처를 문법 파일이 쥔다(33장)", "⑤"],
    ["lempar.c 템플릿", "엔진(템플릿)과 데이터(계산된 표)의 분리 — parse.c가 읽을 수 있는 이유(31장)", "⑥"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(it[0], { x: x + 0.24, y: y + 0.14, w: 5.4, h: 0.36, fontSize: 15.5, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: x + 0.24, y: y + 0.56, w: 5.5, h: 1.25, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  });
  bullets(s, [
    "D. R. Hipp가 SQLite용으로 직접 만든 LALR(1) 생성기 — tool/lemon.c 단일 파일 6,074줄(3.54.1 실측)",
    "'요구사항이 도구를 만들었다' — 범용 파서 생성기로는 못 지킨 규약들이 SQLite의 설계 원칙이었다"
  ], M, 6.05, 12.1, 1.0, { fs: 13.5, gap: 6 });
  s.addNotes("Lemon 소개: 공개 도메인, C 특화, 토큰당 한 번 콜백(pull 아닌 push 아님 — 4주 pull 구조와 대조). 4개 이유가 각각 이 덱의 뒤 슬라이드로 연결됨.");
})();

// ============================================================ parse.y (11~19)
(function () { // 11. parse.y 첫 모습
  const s = newSlide();
  chrome(s, { kicker: "문법 파일", title: "parse.y 첫 모습 — .y가 곧 소스이자 문서", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 4.75, file: "src/parse.y : 파일 머리 (%include)", fs: 11.5,
    lines: [
      ["%include {", 0],
      ["/*", 0],
      ["** 2001-09-15", 0],
      ["** The author disclaims copyright to this source code.", 2],
      ["**", 0],
      ["*************************************************************************", 2],
      ["** This file contains SQLite's SQL parser.", 1],
      ["**", 0],
      ["** The canonical source code to this file (\"parse.y\") is a Lemon grammar", 0],
      ["** file that specifies the input grammar and actions to take while parsing.", 0],
      ["** ... Lemon to generate a C-language implementation of a parser ...", 2],
      ["** Edits should be made to the original parse.y sources.", 1],
      ["*/", 0],
      ["}", 0]
    ],
    caption: "해설: 머리 주석이 스스로 말한다 — \"원본은 parse.y, 고칠 곳도 parse.y\". 생성물이 아닌 유일한 파서 소스."
  });
  bullets(s, [
    "2,173줄(3.54.1 실측) — 절반 이상이 주석과 액션 코드",
    "구조 3등분: 선언부(%지시문) → 규칙부(11~19장) → %include의 C 도우미 함수",
    "C 주석·blessing까지 그대로 parse.c로 복사된다 — 문서가 코드를 따라간다",
    "1주 그림 D 회수: parse.y —lemon→ ★parse.c"
  ], 8.75, 1.8, 3.95, 4.3, { fs: 13, gap: 8 });
  s.addNotes("첫 T3. 헤더 발췌 14줄(일부 축약 — 축약 줄은 뮤트 처리). 'Edits should be made to the original parse.y sources'가 오늘 시연(변경 2호)의 허가서.");
})();

(function () { // 12. %token_prefix TK_
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 선언", title: "%token_prefix TK_ — 토큰 상수가 parse.h로 나가는 통로", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 3.15, file: "src/parse.y : 선언부", fs: 12.5,
    lines: [
      ["// All token codes are small integers with #defines that begin", 0],
      ["// with \"TK_\"", 0],
      ["%token_prefix TK_", 1],
      ["", 0],
      ["// The type of the data attached to each token is Token.  This is", 0],
      ["// also the default type for non-terminals.", 0],
      ["//", 0],
      ["%token_type {Token}", 1],
      ["%default_type {Token}", 0]
    ],
    caption: "해설: 토큰마다 붙는 값은 4주 struct Token {z, n} — 원문 포인터+길이 그대로."
  });
  codeCard(s, {
    x: 8.3, y: 1.5, w: 4.43, h: 3.15, file: "★parse.h : 생성물 발췌", fs: 12,
    lines: [
      ["#define TK_EXPLAIN    2", 0],
      ["#define TK_BEGIN      5", 1],
      ["...", 2],
      ["#define TK_ID        60", 0],
      ["#define TK_INTEGER  156", 0],
      ["#define TK_ILLEGAL  186", 2]
    ],
    caption: "TK_ 상수 187종 — lemon이 문법에서 뽑아 번호를 매긴다(4주 회수)."
  });
  bullets(s, [
    "토크나이저(tokenize.c)는 keywordhash.h와 이 parse.h의 TK_ 번호를 공유 — 두 생성물이 악수하는 지점",
    "parse.h는 parse.y가 바뀔 때마다 재생성 — 시연 48장에서 TK_ 하나가 늘어 전체가 밀리는 것을 본다"
  ], M, 5.05, 12.1, 1.4, { fs: 13.5, gap: 7 });
  s.addNotes("4주 19장(TK_*의 고향)의 완성. 번호는 'lemon이 처음 본 순서' — 시연에서 이 성질이 폭탄이 된다(48장).");
})();

(function () { // 13. %extra_context
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 선언", title: "%extra_context — 파서가 액션에서 쓰는 문맥", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 3.6, file: "src/parse.y : 선언부(스택 설정 직후)", fs: 12,
    lines: [
      ["// Setup for the parser stack", 0],
      ["%stack_size        50      // Initial stack size", 0],
      ["%stack_size_limit  parserStackSizeLimit", 2],
      ["%realloc           parserStackRealloc", 2],
      ["%free              parserStackFree", 2],
      ["", 0],
      ["// An extra argument to the constructor for the parser, which is", 0],
      ["// available to all actions.", 0],
      ["%extra_context {Parse *pParse}", 1]
    ],
    caption: "버전 노트: 구문법 %extra_argument에서 개명 — 3.54.1에서는 %extra_context 사용(grep 확인)."
  });
  codeCard(s, {
    x: 8.75, y: 1.5, w: 3.98, h: 3.6, file: "src/sqliteInt.h : struct Parse (2주 재회)", fs: 11.5,
    lines: [
      ["struct Parse {", 0],
      ["  sqlite3 *db;   /* main db */", 0],
      ["  Vdbe *pVdbe;   /* engine */", 1],
      ["  int nErr;      /* errors */", 0],
      ["  ...            /* 필드 다수 */", 2],
      ["};", 0]
    ],
    caption: "파싱·코드 생성 상태가 함께 산다 — 35장 병행 설계의 근거."
  });
  bullets(s, [
    "모든 액션 코드가 pParse를 통해 연결·에러·Vdbe에 접근 — 전역 변수 0개, 재진입 가능(10장)",
    "★parse.c의 모든 yy_* 함수가 sqlite3ParserCTX_FETCH/PSTORE 한 쌍으로 이 문맥을 주고받는다"
  ], M, 5.5, 12.1, 1.3, { fs: 13.5, gap: 7 });
  s.addNotes("T7 56장 버전 노트의 본체. %extra_argument(구)를 아는 학생용 각주도 준비. struct Parse는 필드 4개+생략(2주 규약).");
})();

(function () { // 14. %type / %destructor
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 선언", title: "%type / %destructor — 비단말의 타입과 파괴자", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 12.13, h: 3.55, file: "src/parse.y : select·expr 계열 선언", fs: 12.5,
    lines: [
      ["%type select {Select*}", 0],
      ["%destructor select {sqlite3SelectDelete(pParse->db, $$);}", 1],
      ["%type selectnowith {Select*}", 0],
      ["%destructor selectnowith {sqlite3SelectDelete(pParse->db, $$);}", 0],
      ["%type oneselect {Select*}", 0],
      ["%destructor oneselect {sqlite3SelectDelete(pParse->db, $$);}", 0],
      ["", 0],
      ["%type expr {Expr*}", 0],
      ["%destructor expr {sqlite3ExprDelete(pParse->db, $$);}", 1],
      ["%type term {Expr*}", 0],
      ["%destructor term {sqlite3ExprDelete(pParse->db, $$);}", 0]
    ],
    caption: "해설: select 계열은 Select*, expr은 Expr* — 파서 스택의 슬롯이 곧 C 포인터. $$ = 그 비단말의 값."
  });
  bullets(s, [
    "%type: 비단말마다 붙는 C 타입 — 규칙의 라벨(A, X, Y)이 이 타입 값들을 주고받는다(17~19장)",
    "%destructor: 파싱이 실패해 스택에 남은 조각을 해지하는 법 — 메모리 회수 규약(34장에서 실행 시점)",
    "yacc에는 없는 Lemon 고유 기능 — 10장 '토큰 소유권'의 실체"
  ], M, 5.3, 12.1, 1.5, { fs: 14, gap: 7 });
  s.addNotes("선언부 마지막 장. $$ 문법(yacc와 동일) 소개. 파괴자는 '에러가 나도 누수가 없다'의 비결 — 33~34장과 시연 실패 사례에서 회수.");
})();

(function () { // 15. 우선순위 선언
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 선언", title: "우선순위 선언 — 1+2*3이 트리로 되는 이유", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.5, file: "src/parse.y : 우선순위 (위에서 아래로 강해짐)", fs: 12,
    lines: [
      ["%left OR.", 0],
      ["%left AND.", 0],
      ["%right NOT.", 2],
      ["%left IS MATCH LIKE_KW BETWEEN IN ISNULL NOTNULL NE EQ.", 0],
      ["%left GT LE LT GE.", 2],
      ["%right ESCAPE.", 2],
      ["%left BITAND BITOR LSHIFT RSHIFT.", 2],
      ["%left PLUS MINUS.", 1],
      ["%left STAR SLASH REM.", 1],
      ["%left CONCAT PTR.", 2],
      ["%left COLLATE.", 2],
      ["%right BITNOT.", 2],
      ["%nonassoc ON.", 2]
    ],
    caption: "해설: 같은 줄 = 같은 우선순위, 아래 줄일수록 강하다. left/right = 결합 방향."
  });
  card(s, 8.15, 1.5, 4.58, 2.6, C.tint2, P3);
  s.addText("1 + 2 * 3 의 트리", { x: 8.35, y: 1.62, w: 4.2, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "        PLUS", options: { breakLine: true, color: C.txt, bold: true } },
    { text: "       /    \\", options: { breakLine: true, color: C.mut } },
    { text: "      1     STAR", options: { breakLine: true, color: C.txt } },
    { text: "           /    \\", options: { breakLine: true, color: C.mut } },
    { text: "          2      3", options: { breakLine: true, color: C.txt } }
  ], { x: 8.35, y: 2.0, w: 4.2, h: 1.9, fontSize: 14, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.2, margin: 0 });
  bullets(s, [
    "STAR가 PLUS보다 아래 줄 → 강하다 → 2*3을 먼저 reduce",
    "우선순위가 없다면 이항 규칙마다 중첩 표현식 규칙 폭발 — 13줄로 끝난다",
    "7장 ⑤의 'reduce 시점'을 이 표가 결정한다"
  ], 8.15, 4.3, 4.58, 1.9, { fs: 12.5, gap: 6 });
  s.addNotes("연산자 규칙이 하나뿐인(18장) 대신 우선순위 13줄로 트리 모양을 제어 — 문법 크기 압축 장치. 시연 52장(conflict 유도)에서 '우선순위 없는 새 이항 연산자'가 충돌 50개를 낸다(실측).");
})();

(function () { // 16. 규칙 발췌 ① cmd ::= select
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 규칙 ①", title: "규칙 ① cmd ::= select — 문장의 끝에서 무슨 일이 나나", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 12.13, h: 3.7, file: "src/parse.y : 규칙", fs: 12.5,
    lines: [
      ["cmd ::= select(X).  {", 0],
      ["  SelectDest dest = {SRT_Output, 0, 0, 0, 0, 0, 0};", 0],
      ["  if( (pParse->db->mDbFlags & DBFLAG_EncodingFixed)!=0", 0],
      ["   || sqlite3ReadSchema(pParse)==SQLITE_OK", 0],
      ["  ){", 0],
      ["    sqlite3Select(pParse, X, &dest);", 1],
      ["  }", 0],
      ["  sqlite3SelectDelete(pParse->db, X);", 0],
      ["}", 0]
    ],
    caption: "해설: X 라벨 = reduce 직전까지 조립된 Select 트리. 액션이 곧바로 코드 생성을 호출한다 — 35장 병행 설계의 물증 1호."
  });
  bullets(s, [
    "SELECT 문이 끝나는 순간(규칙 우변 완성 = 7장 reduce) 액션 코드가 실행된다",
    "sqlite3Select()는 6주의 오케스트레이터 — 오늘은 '부른다'는 사실만",
    "트리(X)는 쓰고 나서 바로 해제 — 전체 AST를 들고 있지 않는다(37장)"
  ], M, 5.45, 12.1, 1.4, { fs: 14, gap: 7 });
  s.addNotes("4개 규칙 발췌 중 ①. 하이라이트 1줄(sqlite3Select 호출). '파서가 코드 생성기를 부른다'가 오늘의 두 번째 큰 메시지(33~37장)의 첫 증거.");
})();

(function () { // 17. 규칙 발췌 ② oneselect
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 규칙 ②", title: "규칙 ② oneselect ::= SELECT ... — SELECT의 해부도", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 8.1, h: 3.35, file: "src/parse.y : 규칙", fs: 12,
    lines: [
      ["oneselect(A) ::= SELECT distinct(D) selcollist(W) from(X)", 0],
      ["                 groupby_opt(P) having_opt(Q)", 0],
      ["                 orderby_opt(Z) limit_opt(L). {", 0],
      ["  A = sqlite3SelectNew(pParse,W,X,Y,P,Q,Z,D,L);", 1],
      ["}", 0]
    ],
    caption: "해설(전실측): 실제 규칙은 where_opt(Y)까지 첫 줄에 — 카드 폭에 맞춰 줄만 나눴다. 액션 한 줄이 Select 노드를 만든다."
  });
  const pairs = [["distinct(D)", "DISTINCT"], ["selcollist(W)", "b — 결과 목록"], ["from(X)", "t — FROM"], ["where_opt(Y)", "a=2 — WHERE"], ["groupby/having(P,Q)", "(없음)"], ["orderby/limit(Z,L)", "(없음)"]];
  card(s, 8.9, 1.5, 3.83, 3.35, C.tint, C.lineC);
  s.addText("9개 인자 ↔ SELECT 절", { x: 9.1, y: 1.62, w: 3.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  pairs.forEach(function (pr, i) {
    s.addText(pr[0], { x: 9.1, y: 1.98 + i * 0.44, w: 2.1, h: 0.4, fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(pr[1], { x: 11.15, y: 1.98 + i * 0.44, w: 1.5, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "없는 절도 규칙에 등장 — where_opt ::= . (빈 우변)처럼 '없음'을 reduce하는 규칙이 짝으로 존재한다",
    "문법의 선택적 절 = _opt 비단말 — 23장 struct Select의 필드와 1:1"
  ], M, 5.5, 12.1, 1.2, { fs: 13.5, gap: 7 });
  s.addNotes("규칙 ②. 첫 줄 71자를 폭에 맞게 3줄로 분할(원문 텍스트 유지, 줄바꿈만). sqlite3SelectNew 9인자가 23장 struct Select 필드와 정확히 대응 — 다음 장 연결.");
})();

(function () { // 18. 규칙 발췌 ③ expr PLUS
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 규칙 ③", title: "규칙 ③ expr ::= expr PLUS expr — 이항 연산의 공장", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 12.13, h: 3.4, file: "src/parse.y : 규칙", fs: 12.5,
    lines: [
      ["expr(A) ::= expr(A) OR(OP) expr(Y).     {A=sqlite3PExpr(pParse,@OP,A,Y);}", 0],
      ["expr(A) ::= expr(A) LT|GT|GE|LE(OP) expr(Y).", 2],
      ["                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}", 0],
      ["expr(A) ::= expr(A) PLUS|MINUS(OP) expr(Y).", 1],
      ["                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}", 1],
      ["expr(A) ::= expr(A) STAR|SLASH|REM(OP) expr(Y).", 2],
      ["                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}", 0]
    ],
    caption: "버전 노트: 계획서의 expr(X) PLUS expr(Y) 3항 표기가 아니라 3.54.1 실측은 'PLUS|MINUS(OP)' 다중 종결기호 축약 — 동작은 동일."
  });
  bullets(s, [
    "A=좌변 라벨, OP=연산자 토큰 라벨 — @OP는 그 토큰의 TK_ 값(15장 우선순위 순서 그대로)",
    "sqlite3PExpr(pParse, op, pLeft, pRight)가 Expr 노드 하나 생성 — 좌우 자식에 서브트리를 붙인다",
    "같은 액션 코드가 7개 규칙(OR/LT..GE/PLUS·MINUS/STAR..REM/…)에서 재사용 — 7장 ⑥ 그림의 TK_EQ도 이 틀",
    "a = 2의 reduce 순간 이 액션이 Expr(TK_EQ) 노드를 만든다 — 29장 parse.c에서 재회"
  ], M, 5.15, 12.1, 1.7, { fs: 13, gap: 6 });
  s.addNotes("규칙 ③. 버전 노트 필수(실측과 계획서 표기 차). yytestcase 사례로 29장 case 202과 이어진다.");
})();

(function () { // 19. 규칙 발췌 ④ expr ::= idj
  const s = newSlide();
  chrome(s, { kicker: "문법 파일 · 규칙 ④", title: "규칙 ④ expr ::= ID — 리프 Expr의 탄생", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 3.3, file: "src/parse.y : 선언부+규칙 (발췌)", fs: 12,
    lines: [
      ["// (선언부 — 토큰 클래스)", 2],
      ["%token_class idj  ID|INDEXED|JOIN_KW.", 1],
      ["", 0],
      ["... (약 850줄 — 다른 규칙들) ...", 2],
      ["", 0],
      ["expr(A) ::= term(A).", 0],
      ["expr(A) ::= LP expr(X) RP. {A = X;}", 0],
      ["expr(A) ::= idj(X).   {A=tokenExpr(pParse,TK_ID,X);", 1],
      ["                        /*A-overwrites-X*/}", 1]
    ],
    caption: "버전 노트: 'expr ::= ID'가 3.54.1에서는 idj 클래스(ID|INDEXED|JOIN_KW)로 확장 — 실측 텍스트."
  });
  codeCard(s, {
    x: 8.4, y: 1.5, w: 4.33, h: 3.3, file: "src/parse.y : %include 도우미", fs: 11.5,
    lines: [
      ["  /* Construct a new Expr object", 0],
      ["  ** from a single token */", 0],
      ["  static Expr *tokenExpr(", 0],
      ["      Parse *pParse, int op, Token t){", 0],
      ["    Expr *p = sqlite3DbMallocRawNN(", 0],
      ["        pParse->db, sizeof(Expr)+t.n+1);", 0],
      ["    if( p ){", 0],
      ["      p->op = (u8)op;", 1]
    ],
    caption: "Expr 1개 + 토큰 문자열을 한 덩어리로 — 복사 없는 설계."
  });
  bullets(s, [
    "식별자 b·a가 이 규칙으로 Expr(op=TK_ID) 리프가 된다 — 6주에서 이 노드가 TK_COLUMN으로 해석된다",
    "함수 호출·괄호·리터럴도 같은 자리의 형제 규칙들 — expr 비단말이 식의 전 우주"
  ], M, 5.45, 12.1, 1.2, { fs: 13.5, gap: 7 });
  s.addNotes("규칙 ④. tokenExpr은 parse.y의 %include 안에 정의된 static 도우미 — 문법 파일 안에 진짜 C 함수가 산다(.y=소스). 줄 분할 표시(긴 줄은 카드 폭에 맞춰 분할).");
})();

// ============================================================ 자료구조 (20~25)
(function () { // 20. 자료구조 총판
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "파싱 결과 자료구조 총판 — 문법과 구조가 1:1", type: "T4 구조" });
  nodeBox(s, 4.86, 1.62, 3.6, 1.0, "Select", "op=0 (단일 SELECT)\nselect 계열 규칙의 산물", P3, "FFFFFF");
  arrowD(s, 2.6, 2.62, 0.5); arrowD(s, 6.66, 2.62, 0.5); arrowD(s, 10.7, 2.62, 0.5);
  nodeBox(s, M, 3.12, 3.9, 1.35, "ExprList — pEList", "결과 목록 (SELECT b)\nnExpr=1, a[0].pExpr → Expr\nORDER BY·GROUP BY도 이 구조");
  nodeBox(s, 4.86, 3.12, 3.6, 1.35, "SrcList — pSrc", "FROM 절 (FROM t)\nnSrc=1, a[0] = SrcItem\n테이블·서브쿼리·조인 플래그");
  nodeBox(s, 8.73, 3.12, 4.0, 1.35, "Expr — pWhere", "WHERE 절 (a = 2)\nop=TK_EQ, 좌우 자식\n모든 식이 이 노드 하나로");
  bullets(s, [
    "%type 선언(14장)이 곧 이 그림: select {Select*}, expr {Expr*} — 비단말 이름 ↔ 구조체 이름이 일치한다",
    "배열 2종(ExprList·SrcList)은 '가변 배열 + 헤더' 모양 — 노드(Expr)는 트리",
    "다음 3장(21~23)에서 각 구조체를 sqliteInt.h 원문으로 연다"
  ], M, 4.85, 12.1, 1.5, { fs: 13.5, gap: 7 });
  s.addNotes("총판 → 개별 struct 순서. 'SELECT의 문법이 그대로 필드' 메시지의 예고판. 24장에서 같은 그림에 예시 쿼리 값을 채운다.");
})();

(function () { // 21. struct Expr
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct Expr — 모든 식이 이 노드 하나", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 4.0, file: "src/sqliteInt.h : struct Expr", fs: 12,
    lines: [
      ["struct Expr {", 0],
      ["  u8 op;                 /* Operation performed by this node */", 1],
      ["  char affExpr;          /* affinity, or RAISE type */", 0],
      ["  u32 flags;             /* Various flags.  EP_* See below */", 0],
      ["  union {", 0],
      ["    char *zToken;        /* Token value. Zero terminated.. */", 1],
      ["    int iValue;          /* integer if EP_IntValue */", 0],
      ["  } u;", 0],
      ["  Expr *pLeft;           /* Left subnode */", 1],
      ["  Expr *pRight;          /* Right subnode */", 0],
      ["  ...                   /* x.pList/pSelect, iTable, iColumn.. */", 2],
      ["};", 0]
    ],
    caption: "해설: 필드 5개(빈 줄 제외)+생략 — EP_TokenOnly/EP_Reduced 플래그로 뒤 필드를 잘라 쓰는 최적화도 있다."
  });
  card(s, 8.75, 1.5, 3.98, 4.3, C.tint, C.lineC);
  s.addText("a = 2의 Expr 3총사", { x: 8.95, y: 1.64, w: 3.6, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  [["TK_EQ", "op — zToken 없음\npLeft=a, pRight=2"], ["TK_ID", "u.zToken = \"a\", \"b\"\nEP_Leaf 리프"], ["TK_INTEGER", "u.zToken = \"2\" (또는\nEP_IntValue로 iValue)"]].forEach(function (e, i) {
    card(s, 8.95, 2.06 + i * 1.22, 3.58, 1.08, C.tint2, P3);
    s.addText(e[0], { x: 9.12, y: 2.14 + i * 1.22, w: 3.2, h: 0.3, fontSize: 13, bold: true, fontFace: MONO, color: P3, margin: 0 });
    s.addText(e[1], { x: 9.12, y: 2.44 + i * 1.22, w: 3.3, h: 0.62, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  bullets(s, [
    "op가 곧 4주의 TK_* — 파서(오늘)가 쓰는 값과 실행기(7주)가 읽는 값이 같은 상수 공간",
    "리프·이항·함수·서브쿼리가 전부 이 구조체 — u 공용체와 x 공용체로 갈라진다"
  ], M, 5.95, 12.1, 1.0, { fs: 13.5, gap: 6 });
  s.addNotes("하이라이트 3줄(op/zToken/pLeft). 오른쪽 카드가 24장 트리의 값 미리보기. 2주 'struct 읽는 법 규약'(필드 5개 이내)의 실전 적용.");
})();

(function () { // 22. ExprList / SrcList
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "ExprList / SrcList — SELECT 목록과 FROM", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 3.9, file: "src/sqliteInt.h : struct ExprList", fs: 12,
    lines: [
      ["struct ExprList {", 0],
      ["  int nExpr;             /* Number of expressions */", 0],
      ["  int nAlloc;            /* Number of a[] slots allocated */", 0],
      ["  struct ExprList_item { /* For each expression */", 0],
      ["    Expr *pExpr;         /* The parse tree for this expr */", 1],
      ["    char *zEName;        /* Token: AS 별칭 (원문 주석) */", 0],
      ["    ...                  /* sortFlags, iOrderByCol 등 */", 2],
      ["  } a[FLEXARRAY];", 0],
      ["};", 0]
    ],
    caption: "해설: 가변 배열 — 헤더(nExpr) + 항목 배열. FLEXARRAY = 마지막 멤버가 늘어나는 C 관용구."
  });
  codeCard(s, {
    x: 8.05, y: 1.5, w: 4.68, h: 3.9, file: "src/sqliteInt.h : struct SrcList", fs: 12,
    lines: [
      ["struct SrcList {", 0],
      ["  int nSrc;       /* tables in FROM */", 0],
      ["  u32 nAlloc;     /* a[] allocated */", 0],
      ["  SrcItem a[FLEXARRAY];", 1],
      ["};", 0],
      ["", 0],
      ["// SrcItem: zName(=\"t\"), jointype,", 2],
      ["//  pSelect(서브쿼리) 등 — 10·13주", 2]
    ],
    caption: "FROM t → nSrc=1, a[0].zName=\"t\" — 아직 Table*는 없다(6주)."
  });
  bullets(s, [
    "SELECT 목록·ORDER BY·GROUP BY가 모두 ExprList — 문법의 '목록'이 곧 이 배열",
    "SrcList는 조인의 자리 — joinop(58장 심화)가 a[] 항목의 플래그를 채운다",
    "둘 다 'struct 하나 + malloc된 배열' 모양 — SZ_EXPRLIST(N) 매크로가 크기를 계산"
  ], M, 6.0, 12.1, 1.3, { fs: 13.5, gap: 6 });
  s.addNotes("두 구조체 나란히. zEName 줄의 한글 요약은 '원문 주석' 표기 — 원문은 영어(Token associated with this expression). SrcItem 상세는 6·10주로 이월.");
})();

(function () { // 23. struct Select
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct Select — SELECT의 문법이 그대로 필드", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 12.13, h: 4.0, file: "src/sqliteInt.h : struct Select", fs: 12.5,
    lines: [
      ["struct Select {", 0],
      ["  u8 op;                 /* One of: TK_UNION TK_ALL TK_INTERSECT TK_EXCEPT */", 0],
      ["  LogEst nSelectRow;     /* Estimated number of result rows */", 2],
      ["  u32 selFlags;          /* Various SF_* values */", 2],
      ["  ExprList *pEList;      /* The fields of the result */", 1],
      ["  SrcList *pSrc;         /* The FROM clause */", 1],
      ["  Expr *pWhere;          /* The WHERE clause */", 1],
      ["  ExprList *pGroupBy;    /* The GROUP BY clause */", 2],
      ["  ...  /* pHaving, pOrderBy, pLimit, pPrior(UNION 사슬), pWith */", 2],
      ["};", 0]
    ],
    caption: "해설: 17장 규칙 ②의 인자(W,X,Y,P,Q,Z,D,L)가 그대로 필드로 — 문법 파일과 구조체가 같은 모양."
  });
  bullets(s, [
    "op: 단일 SELECT는 0 — UNION/INTERSECT/EXCEPT면 그 TK_ 값 (60장 심화)",
    "pPrior/pNext: compound select를 사슬로 잇는 포인터 — selectnowith 규칙이 만든다",
    "6주에서 이 트리의 이름(pSrc의 t, pEList의 b)이 번호로 바뀐다 — 오늘은 이름뿐"
  ], M, 5.95, 12.1, 1.2, { fs: 13.5, gap: 6 });
  s.addNotes("하이라이트 3줄(pEList/pSrc/pWhere) — 예시 쿼리가 쓰는 필드만. '문법=구조' 대응이 이 덱의 관통 주제 중 하나.");
})();

(function () { // 24. 대형 그림 — 예시 쿼리 Select 트리
  const s = newSlide();
  chrome(s, { kicker: "자료구조 · 대형 그림", title: "예시 쿼리의 Select 트리 — SELECT b FROM t WHERE a=2", type: "T4 구조" });
  nodeBox(s, 4.86, 1.42, 3.6, 0.95, "Select", "op=0 · selFlags=0 · pEList/pSrc/pWhere", P3, "FFFFFF");
  const kids = [
    [M, 3.7, "pEList", "ExprList\nnExpr=1 · nAlloc=1"],
    [4.86, 3.7, "pSrc", "SrcList\nnSrc=1 · a[0].zName=\"t\""],
    [8.83, 3.7, "pWhere", "Expr\nop=TK_EQ · flags에 EP 없음"]
  ];
  kids.forEach(function (k) {
    arrowD(s, k[0] + 0.55, 2.37, 0.68);
    s.addText(k[2], { x: k[0] + 0.12, y: 2.62, w: 1.2, h: 0.3, fontSize: 12.5, bold: true, fontFace: MONO, color: P3, margin: 0 });
    nodeBox(s, k[0], 3.12, k[0] === 4.86 ? 3.6 : 3.9, 1.0, k[2].split(" ")[0] === "pEList" ? "ExprList" : (k[2] === "pSrc" ? "SrcList" : "Expr"), k[3], undefined, undefined);
  });
  // 손자 노드
  arrowD(s, 2.5, 4.12, 0.5);
  nodeBox(s, M, 4.62, 3.9, 0.95, "Expr (a[0].pExpr)", "op=TK_ID · u.zToken=\"b\"\nEP_Leaf — 19장 규칙 ④의 산물", C.accSoft, undefined);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.86, y: 4.62, w: 3.6, h: 0.95, rectRadius: 0.05, fill: { color: C.tint }, line: { color: C.lineC, width: 0.8 } });
  s.addText("SrcItem a[0]", { x: 5.02, y: 4.7, w: 3.3, h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
  s.addText("zName=\"t\" — Table*·커서 번호는 아직 없음(6주)", { x: 5.02, y: 5.0, w: 3.3, h: 0.5, align: "center", fontSize: 11.5, fontFace: KR, color: C.mut, valign: "top", margin: 0 });
  arrowD(s, 9.6, 4.12, 0.5); arrowD(s, 11.6, 4.12, 0.5);
  s.addText("pLeft", { x: 9.0, y: 4.18, w: 1.0, h: 0.28, fontSize: 11.5, bold: true, fontFace: MONO, color: P3, margin: 0 });
  s.addText("pRight", { x: 11.15, y: 4.18, w: 1.1, h: 0.28, fontSize: 11.5, bold: true, fontFace: MONO, color: P3, margin: 0 });
  nodeBox(s, 8.83, 4.62, 1.9, 0.95, "Expr", "op=TK_ID\nzToken=\"a\"", C.accSoft, undefined);
  nodeBox(s, 10.93, 4.62, 1.9, 0.95, "Expr", "op=TK_INTEGER\nzToken=\"2\"", C.accSoft, undefined);
  s.addText("트리 노드 7개 — 18장 규칙 ③(TK_EQ)과 19장 규칙 ④(TK_ID 리프 3개)로 조립. 값은 3.54.1 파서가 만드는 실제 모양.", { x: M, y: 5.75, w: 12.13, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  noteChip(s, M, 6.2, 12.13, "재사용 자산: 6주(해석 전후 비교 — a→TK_COLUMN)·15주(종합)에서 이 그림을 다시 쓴다 · 필드·값은 3.54.1 기준");
  s.addNotes("이 덱의 대표 그림. 6·15주 재사용 각주 필수(계획서 지시). 강조: 지금은 이름뿐 — t가 뭔지, b가 몇 번 열인지 트리에 없다(다음 장).");
})();

(function () { // 25. 트리에 없는 것
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "트리에 없는 것 — 의미는 아직 어디에도 없다", type: "T2 개념" });
  const its = [
    ["t가 무슨 테이블인가", "SrcItem에 zName=\"t\" 문자열만 — Table 구조체 포인터는 6주에 생긴다"],
    ["b는 몇 번 열인가", "Expr(op=TK_ID, zToken=\"b\") — 커서 번호·컬럼 인덱스(iTable/iColumn)는 6주에"],
    ["a = 2는 어떻게 비교?", "TK_EQ 노드일 뿐 — rowid 직행(OP_SeekRowid) 결정은 9주 플래너"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.35;
    card(s, M, y, 12.13, 1.2, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.28, y: y + 0.1, w: 4.6, h: 1.0, fontSize: 15.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(it[1], { x: M + 5.0, y: y + 0.1, w: 6.9, h: 1.0, fontSize: 13.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.95, 12.13, "파서는 통사만, 의미는 이름 해석(6주)의 일 — 이 경계가 '토큰→트리→명령어' 3단계의 두 번째 고비.");
  s.addNotes("메시지: 트리=이름뿐. 6주 1장(지난주가 넘겨준 것)에서 이 그림이 재등장하며 이름→번호가 일어난다.");
})();

// ============================================================ ★parse.c (26~32)
(function () { // 26. ★parse.c 첫 모습
  const s = newSlide();
  chrome(s, { kicker: "생성물", title: "★parse.c 첫 모습 — 고백: 사람이 쓴 파일이 아니다", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 8.0, h: 3.8, file: "★parse.c (빌드 루트 생성물) : yy_action[]", fs: 12,
    lines: [
      ["static const YYACTIONTYPE yy_action[] = {", 1],
      [" /*     0 */   134,  131,  238,  290,  290, 1353,  593, 1332,", 0],
      [" /*    10 */   593, 1315,  593,    7,  593, 1353,  590,  593,", 0],
      [" /*    20 */  1566,  134,  131,  238, 1318,  541,  478,  477,", 0],
      [" /*    30 */    84, 1005,  303,   84,   84,   51,   51,   63,", 0],
      [" ...   (실제는 한 줄에 10항목, 총 2,377항목 — 실측)   ...", 2],
      ["};", 0]
    ],
    caption: "해설: 8장 개념표의 실물 — 상태×토큰 → 동작 번호. 줄은 카드 폭에 맞춰 절반으로 분할(원본은 10항목/줄)."
  });
  const stats = [["6,338", "★parse.c 총 줄 수"], ["2,377", "yy_action[] 항목"], ["600", "상태 (YYNSTATE)"], ["412", "규칙 (YYNRULE)"], ["187", "토큰 (YYNTOKEN)"]];
  stats.forEach(function (st, i) {
    const y = 1.5 + i * 0.78;
    card(s, 8.85, y, 3.88, 0.68, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(st[0], { x: 9.05, y: y, w: 1.5, h: 0.68, fontSize: 19, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(st[1], { x: 10.6, y: y, w: 2.1, h: 0.68, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  });
  bullets(s, [
    "읽을 수 있다(주석이 친절) — 그러나 고치지 않는다: 원본 parse.y를 고치고 다시 생성(1주 원칙)",
    "파일 머리의 안내 주석도 lempar.c 템플릿에서 온 것(31장)"
  ], M, 5.55, 8.0, 1.2, { fs: 13.5, gap: 6 });
  s.addNotes("★parse.c는 빌드 루트에 생성(src/에는 없음 — 4주 64장과 같은 경로 노트). 숫자 5개 전부 실측. '읽기는 하되 수정 금지' 자세 확립.");
})();

(function () { // 27. sqlite3Parser() 메인 루프 (T5)
  const s = newSlide();
  chrome(s, { kicker: "추적", title: "sqlite3Parser() — 3주 스택의 그 미지의 함수", type: "T5 추적" });
  trace(s, {
    step: "1 / 3",
    stack: [["main()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c"], ["sqlite3Parser()", "★parse.c", "cur"]],
    file: "★parse.c : sqlite3Parser()",
    lines: [
      ["void sqlite3Parser(", 0],
      ["  void *yyp,                   /* The parser */", 0],
      ["  int yymajor,                 /* major token code */", 0],
      ["  sqlite3ParserTOKENTYPE yyminor  /* value for token */", 0],
      ["  sqlite3ParserARG_PDECL        /* %extra_argument */", 2],
      ["){", 0],
      ["  ...", 2],
      ["  while(1){ /* Exit by \"break\" */", 1],
      ["    yyact = yy_find_shift_action(", 0],
      ["            (YYCODETYPE)yymajor, yyact);", 1]
    ],
    caption: "4주 루프가 토큰 하나씩 이 함수를 호출 — 상태 번호로 표를 조회해 동작을 정한다."
  });
  s.addNotes("T5 1/3: 호출 스택 6프레임(3주 prepare 스택 + 4주 RunParser + ★parse.c). while(1)이 곧 8장 표 조회 루프. 인자 주석의 %extra_argument 흔적(13장 개명 노트).");
})();

(function () { // 28. yy_shift (T5)
  const s = newSlide();
  chrome(s, { kicker: "추적", title: "yy_shift() — 스택에 토큰을 쌓는다 (7장 ①~③)", type: "T5 추적" });
  trace(s, {
    step: "2 / 3",
    stack: [["main()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c"], ["sqlite3Parser()", "★parse.c"], ["yy_shift()", "★parse.c", "cur"]],
    file: "★parse.c : yy_shift()",
    lines: [
      ["static void yy_shift(", 0],
      ["  yyParser *yypParser,   /* The parser to be shifted */", 0],
      ["  YYACTIONTYPE yyNewState, /* new state to shift in */", 0],
      ["  YYCODETYPE yyMajor,   /* major token to shift in */", 0],
      ["  sqlite3ParserTOKENTYPE yyMinor /* minor token */", 2],
      ["){", 0],
      ["  yyStackEntry *yytos;", 0],
      ["  yypParser->yytos++;", 0],
      ["  ...   /* 스택 확장(yyGrowStack) 생략 */", 2],
      ["  yytos->stateno = yyNewState;", 1],
      ["  yytos->major = yyMajor;", 1],
      ["  yytos->minor.yy0 = yyMinor;", 1]
    ],
    caption: "yytos = 스택 꼭대기 — 상태 번호·토큰 종류·토큰 값(Token)의 3종 세트를 push. 7장 그림의 'shift'."
  });
  s.addNotes("T5 2/3: 7장 개념 그림 ①~③이 이 함수. yyminor.yy0 = struct Token(4주 인계가 파서 스택에 그대로 올라가는 물증). 하이라이트 3줄(저장부).");
})();

(function () { // 29. yy_reduce (T5)
  const s = newSlide();
  chrome(s, { kicker: "추적", title: "yy_reduce() — switch 안에 parse.y의 액션이 산다", type: "T5 추적" });
  trace(s, {
    step: "3 / 3",
    stack: [["main()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c"], ["sqlite3Parser()", "★parse.c"], ["yy_reduce()", "★parse.c", "cur"]],
    file: "★parse.c : yy_reduce() + case 202",
    lines: [
      ["static YYACTIONTYPE yy_reduce(", 0],
      ["  yyParser *yypParser,", 0],
      ["  unsigned int yyruleno,  /* rule number */", 0],
      ["  ...   /* lookahead 인자 2개 — 원문 참조 */", 2],
      ["){", 0],
      ["  switch( yyruleno ){", 0],
      ["    ...", 2],
      ["    case 202: /* expr ::= expr PLUS|MINUS expr */", 1],
      ["    (사실 위 줄에 yytestcase(yyruleno==202) 병기)", 2],
      ["#line 1355 \"parse.y\"", 0],
      ["{yymsp[-2].minor.yy454=sqlite3PExpr(pParse,yymsp[-1].major,", 1],
      ["  yymsp[-2].minor.yy454,yymsp[0].minor.yy454);}", 1]
    ],
    caption: "18장 규칙 ③ 액션 = case 202 — #line이 parse.y 원문 줄을 가리킨다. yymsp[n] = 스택 n칸 아래.",
    fs: 11.5
  });
  s.addNotes("T5 3/3: 규칙 번호 202 = 18장 PLUS|MINUS 규칙. 버전 노트: 반환형이 YYACTIONTYPE(3.54.1 실측 — 구버전 void). yy_destructor 호출(34장)도 이 함수 안. 액션 마지막 줄은 폭 분할.");
})();

(function () { // 30. tool/lemon.c의 구조
  const s = newSlide();
  chrome(s, { kicker: "생성 도구", title: "tool/lemon.c — 문법을 표로 바꾸는 3단계", type: "T2 개념" });
  const stages = [
    ["① 문법 파일 읽기", "parse.y 파싱 — 규칙·%지시어·액션 코드 수집", "Parse() 계열"],
    ["② 상태 기계 계산", "FindStates → FindLinks → FindActions → CompressTables", "LR(0) 상태 → LALR(1) 표"],
    ["③ 코드 출력", "ReportTable — lempar.c 템플릿에 표를 채워 parse.c 생성", "+ ReportHeader → parse.h"]
  ];
  stages.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.4, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.22, y: 1.96, w: w - 0.44, h: 0.38, fontSize: 15, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.22, y: 2.4, w: w - 0.44, h: 0.95, fontSize: 12.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(st[2], { x: x + 0.22, y: 3.66, w: w - 0.44, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.01, 2.95, 0.2);
  });
  codeCard(s, {
    x: M, y: 4.4, w: 12.13, h: 2.15, file: "tool/lemon.c : main() (발췌 — 3단계 파이프라인)", fs: 12,
    lines: [
      ["    FindRulePrecedences(&lem);   FindFirstSets(&lem);", 0],
      ["    FindStates(&lem);  FindLinks(&lem);  FindFollowSets(&lem);", 0],
      ["    FindActions(&lem);           /* Compute the action tables */", 1],
      ["    CompressTables(&lem);        /* Compress the action tables */", 1],
      ["    ReportTable(&lem, mhflag, sqlFlag);   /* Generate the parser */", 1]
    ],
    caption: "해설: 주석은 원문. 6,074줄(3.54.1 실측)의 main이 결국 이 순서 — 8장 숫자 600/412/2,377을 계산하는 곳."
  });
  s.addNotes("3단계 다이어그램+main 실측 발췌. ②가 LALR의 핵심(상태·충돌 계산) — 시연에서 lemon이 재실행되는 일이 바로 이 계산의 재수행. 하이라이트 3줄.");
})();

(function () { // 31. tool/lempar.c
  const s = newSlide();
  chrome(s, { kicker: "생성 도구", title: "tool/lempar.c — 파서 엔진의 빈 껍데기 템플릿", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 12.13, h: 2.7, file: "tool/lempar.c : 머리 주석 (원문)", fs: 12,
    lines: [
      ["** Driver template for the LEMON parser generator.", 1],
      ["**", 0],
      ["** The \"lemon\" program processes an LALR(1) input grammar file, then uses", 0],
      ["** this template to construct a parser.  The \"lemon\" program inserts text", 0],
      ["** at each \"%%\" line.  Also, any \"P-a-r-s-e\" identifier prefix ... is", 0],
      ["** changed into the value of the %name directive ... Otherwise, the content", 0],
      ["** of this template is copied straight through into the generated parser.", 1]
    ],
    caption: "해설: 엔진(템플릿)과 데이터(표)의 분리 — ★parse.c는 lempar.c(1,097줄)를 복사하고 %% 자리에 표를 박는다."
  });
  card(s, M, 4.5, 12.13, 1.55, C.tint, C.lineC);
  s.addText("★parse.c = lempar.c + 계산된 데이터", { x: M + 0.24, y: 4.62, w: 8.0, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "lempar.c의 yy_shift/yy_reduce/sqlite3Parser(이름은 %name sqlite3Parser로 치환)가 27~29장에서 본 그 함수들", options: { breakLine: true, color: C.txt } },
    { text: "%% 삽입 자리: yy_action[]·yy_lookahead[]·yyRuleName[]·case 202 같은 액션 블록 — 30장 3단계의 산출물", options: { breakLine: true, color: C.mut } }
  ], { x: M + 0.24, y: 4.98, w: 11.6, h: 1.0, fontSize: 13, fontFace: KR, valign: "top", lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("%name sqlite3Parser 지시가 parse.y에 있었다(11장 발췌 뒤쪽) — 함수 이름조차 문법 파일이 정한다.", { x: M, y: 6.2, w: 12.1, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("parse.c 분해도: 템플릿+데이터. P-a-r-s-e 하이픈 트릭은 치환 방지(원문 그대로 인용). 27~29장 함수의 출처가 여기.");
})();

(function () { // 32. 생성 파이프라인 회수 [그림 D]
  const s = newSlide();
  chrome(s, { kicker: "생성 도구", title: "생성 파이프라인 회수 — 1주 그림 D의 lemon 갈래", type: "T4 구조" });
  const boxes = [
    ["tool/lemon.c", "6,074줄 생성기 소스", 1.55, 1.7, "27958C"],
    ["tool/lempar.c", "엔진 템플릿 (의존)", 1.55, 3.1, "27958C"],
    ["src/parse.y", "문법 원본 — 사람이 고친다", 1.55, 4.5, "044A64"],
    ["lemon 실행파일", "cc로 lemon.c 컴파일", 5.6, 1.7, "27958C"],
    ["★parse.c", "6,338줄 — 표+엔진+액션", 9.4, 2.6, "B26135"],
    ["★parse.h", "TK_ 상수 187종", 9.4, 4.2, "B26135"]
  ];
  boxes.forEach(function (b) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: b[2], y: b[3], w: 3.3, h: 1.0, rectRadius: 0.06, fill: { color: b[4], transparency: b[4] === "B26135" ? 0 : 12 }, line: { color: "FFFFFF", width: 0.8 }, shadow: sh() });
    s.addText(b[0], { x: b[2] + 0.15, y: b[3] + 0.1, w: 3.0, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
    s.addText(b[1], { x: b[2] + 0.15, y: b[3] + 0.52, w: 3.0, h: 0.4, fontSize: 11.5, fontFace: KR, color: "F0F6F4", margin: 0 });
  });
  arrowR(s, 4.9, 2.2, 0.65); arrowR(s, 8.95, 2.75, 0.4);
  arrowR(s, 4.9, 3.6, 4.45);
  arrowD(s, 3.2, 2.72, 0.35); arrowD(s, 3.2, 4.12, 0.35);
  s.addText("컴파일", { x: 4.95, y: 1.86, w: 0.7, h: 0.28, fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("lemon -S parse.y  (main.mk:1474 실측)", { x: 5.3, y: 3.72, w: 4.2, h: 0.3, fontSize: 11.5, fontFace: MONO, color: C.acc, bold: true, margin: 0 });
  codeCard(s, {
    x: M, y: 5.75, w: 12.13, h: 1.15, file: "main.mk : parse.c 타깃 (의존성)", fs: 12,
    lines: [
      ["parse.c:  $(TOP)/src/parse.y lemon$(B.exe)", 1],
      ["        ./lemon$(B.exe) $(OPT_FEATURE_FLAGS) $(OPTS) -S parse.y", 0]
    ],
    caption: null
  });
  s.addNotes("그림 D 재소환(★표기 유지). 의존성 2줄이 시연 44장의 전부: parse.y가 바뀌면 make가 lemon을 다시 돌린다. parse.h도 이 타깃에서 나온다.");
})();

// ============================================================ 변형·병행·에러 (33~40)
(function () { // 33. %syntax_error
  const s = newSlide();
  chrome(s, { kicker: "변형 ① · 에러", title: "%syntax_error — \"near ...: syntax error\"의 출처", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 3.15, file: "src/parse.y : 선언부", fs: 12,
    lines: [
      ["// This code runs whenever there is a syntax error", 0],
      ["//", 0],
      ["%syntax_error {", 0],
      ["  UNUSED_PARAMETER(yymajor);", 2],
      ["  if( TOKEN.z[0] ){", 0],
      ["    parserSyntaxError(pParse, &TOKEN);", 1],
      ["  }else{", 0],
      ["    sqlite3ErrorMsg(pParse, \"incomplete input\");", 0],
      ["  }", 0],
      ["}", 0]
    ],
    caption: "해설: TOKEN = 에러 지점의 토큰(4주 struct Token) — 원문 조각이 에러 메시지에 박힌다."
  });
  termCard(s, {
    x: 8.45, y: 1.5, w: 4.28, h: 3.15, title: "terminal — 3.54.1 실측", fs: 11.5,
    lines: [
      ["sqlite> SELECT FROM t;", 0],
      ["Parse error: near \"FROM\":", 1],
      ["  syntax error", 1],
      ["         ^--- error here", 2],
      ["", 2],
      ["sqlite> SELECT b FROM", 0],
      ["Parse error: incomplete input", 1]
    ]
  });
  bullets(s, [
    "'near \"FROM\"' — %syntax_error가 TOKEN.z로 만드는 문구. 캐럿 위치는 쉘이 zTail로 계산",
    "입력이 끝났으면 TOKEN.z가 비어 'incomplete input' — 두 갈래가 다 이 액션 안에서",
    "파서는 여기서 멈추지 않고 청소한다 — 다음 장 %destructor"
  ], M, 4.9, 12.1, 1.5, { fs: 13.5, gap: 7 });
  s.addNotes("변형 ①: 에러 메시지의 출처. 우측 터미널은 ./sqlite3 :memory: 실측 출력(2026-11-08 캡처). 4주 '에러 지점 이동' 시연의 이면이 바로 이 코드.");
})();

(function () { // 34. 에러 시 파서의 청소
  const s = newSlide();
  chrome(s, { kicker: "변형 ① · 에러", title: "에러 시 파서의 청소 — %destructor가 부르는 손님들", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 3.6, file: "★parse.c : yy_destructor() (생성물)", fs: 12,
    lines: [
      ["static void yy_destructor(", 0],
      ["  yyParser *yypParser,    /* The parser */", 0],
      ["  YYCODETYPE yymajor,     /* Type code for object */", 0],
      ["  YYMINORTYPE *yypminor   /* The object to be destroyed */", 0],
      ["){", 0],
      ["  sqlite3ParserARG_FETCH", 2],
      ["  sqlite3ParserCTX_FETCH", 2],
      ["  switch( yymajor ){", 1],
      ["    /* Here is inserted the actions which take place when a", 0],
      ["    ** terminal or non-terminal is destroyed.  This can happen", 0],
      ["    ** ... during error processing ...  */", 2]
    ],
    caption: "해설: switch 안에 %destructor 코드가 종류별로 삽입 — expr이면 sqlite3ExprDelete, select면 sqlite3SelectDelete."
  });
  bullets(s, [
    "파싱 실패 → 스택에 남은 비단말마다 yy_destructor → 14장 선언의 해지 함수 실행",
    "반쯤 지은 트리 조각(Expr 서브트리·Select 등)이 전부 회수 — '에러가 나도 누수 없음'",
    "YYNOERRORRECOVERY(에러 복구 안 함)라 청소 후 곧바로 종료 — 63장 심화",
    "정상 종료·finalize에서도 같은 경로 — 파괴자는 문법이 정한 메모리 규약(10장 Lemon 이유 ②)"
  ], 8.05, 1.8, 4.68, 3.5, { fs: 12.5, gap: 7 });
  noteChip(s, M, 5.75, 12.13, "사람이 짠 파서에서는 잊기 쉬운 경로 — 문법 파일이 선언적으로 해결한다는 게 Lemon의 판매 포인트.");
  s.addNotes("34장: 14장 %destructor의 실행 시점. yy_destructor는 lempar.c 템플릿의 함수(31장 회수). 하이라이트 1줄(switch).");
})();

(function () { // 35. 변형 ② 병행 설계 선언
  const s = newSlide();
  chrome(s, { kicker: "변형 ② · 설계", title: "AST를 다 만들고 코드 생성? — 아니다, 병행이다", type: "T2 개념" });
  const two = [
    ["교과서 설계", "텍스트 → 전체 AST → 트리 완성 후 코드 생성(2-pass)\n많은 컴파일러의 표준", C.tint2, C.lineC, C.pri],
    ["SQLite 설계", "reduce가 확정시키는 조각부터 즉시 코드 생성(1-pass)\n16장 cmd::=select 액션이 곧 sqlite3Select() 호출", C.accSoft, C.acc, "7A4A05"]
  ];
  two.forEach(function (t, i) {
    const x = M + i * 6.2;
    card(s, x, 1.8, 5.93, 2.3, t[2], t[3]);
    s.addText(t[0], { x: x + 0.24, y: 1.96, w: 5.4, h: 0.38, fontSize: 16, bold: true, fontFace: KR, color: t[4], margin: 0 });
    s.addText(t[1], { x: x + 0.24, y: 2.42, w: 5.45, h: 1.5, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  });
  bullets(s, [
    "물증 ①: 규칙 ① 액션이 sqlite3Select() 호출(16장) — 트리 완성과 동시에 코드 생성 개시",
    "물증 ②: 같은 액션이 sqlite3SelectDelete()로 트리를 바로 해제 — 전체 AST를 들고 있지 않다",
    "2주 struct Parse의 정체: 파싱 상태와 코드 생성 상태(pVdbe 등)가 한 객체 — 두 세계를 잇는 다리",
    "CREATE TABLE·INSERT의 트리 조각은 reduce 즉시 스키마·명령어로 소비된다(6주 상세)"
  ], M, 4.4, 12.1, 2.0, { fs: 14, gap: 8 });
  s.addNotes("변형 ② 선언 장. 16장 코드를 다시 보여줄 필요 없이 '물증 ①②'로 회수. 다음 장 다이어그램으로 시각화.");
})();

(function () { // 36. 병행 설계 다이어그램
  const s = newSlide();
  chrome(s, { kicker: "변형 ② · 설계", title: "병행 설계 — reduce 시점이 곧 코드 생성 기회", type: "T4 구조" });
  const flow = [
    ["토큰", "sqlite3GetToken\n(tokenize.c)", "2E7CA6"],
    ["shift / reduce", "sqlite3Parser\n(★parse.c)", "27958C"],
    ["액션 코드", "parse.y의 { ... }\n노드 조립 + 즉시 소비", "3E9455"],
    ["명령어 발행", "sqlite3VdbeAddOp* ...\nParse.pVdbe로", "83963F"]
  ];
  flow.forEach(function (f, i) {
    const x = M + i * 3.08, w = 2.88;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.9, w: w, h: 1.7, rectRadius: 0.06, fill: { color: f[2], transparency: 12 }, line: { color: f[2], width: 1.2 }, shadow: sh() });
    s.addText(f[0], { x: x + 0.12, y: 2.05, w: w - 0.24, h: 0.4, align: "center", fontSize: 14.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(f[1], { x: x + 0.12, y: 2.5, w: w - 0.24, h: 0.95, align: "center", fontSize: 11.5, fontFace: MONO, color: "F0F6F4", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 3) arrowR(s, x + w + 0.01, 2.72, 0.18);
  });
  card(s, M, 3.95, 12.13, 1.5, C.tint, C.lineC);
  s.addText("위치: 3주 prepare 스택 안 — 병행의 무대", { x: M + 0.24, y: 4.07, w: 8.0, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "sqlite3Prepare → sqlite3RunParser → sqlite3Parser — 이 스택 안에서 트리 조립(⑤ 없이)과 코드 발행이 번갈아 일어난다", options: { breakLine: true, color: C.txt } },
    { text: "cmd::=select 액션(16장)의 sqlite3Select가 6주 오케스트레이터 — WHERE의 OP_Eq 등이 이미 이때 발행된다", options: { breakLine: true, color: C.mut } }
  ], { x: M + 0.24, y: 4.42, w: 11.6, h: 0.95, fontSize: 12.5, fontFace: KR, valign: "top", lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("SELECT 트리는 예외적으로 끝까지 남는다(명령 생성이 마지막에 소비) — CREATE·INSERT는 즉시 소비. 대가: 파서와 코드 생성기의 결합(37장).", { x: M, y: 5.65, w: 12.1, h: 0.6, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  s.addNotes("병행 다이어그램: 4단 수평 화살표(계층색 사용 — ②③④⑤ 순서 색). 'prepare 스택 안' 위치 표시가 계획서 지시사항. 3주 스택 그림과 대응.");
})();

(function () { // 37. 왜 병행인가
  const s = newSlide();
  chrome(s, { kicker: "변형 ② · 설계", title: "왜 병행인가 — 잃은 것과 얻은 것", type: "T2 개념" });
  const its = [
    ["얻은 것 ① 메모리", "전체 AST를 온존할 필요가 없다 — 조립→소비→해제 순환(16장 SelectDelete). 수십 줄 CREATE도 최대 트리는 작다"],
    ["얻은 것 ② 오류 조기 보고", "문장 앞부분의 오류를 파싱 완료 전에 이미 보고 — 쉘 반응성"],
    ["잃은 것 결합", "파서(parse.y)가 코드 생성 API를 직접 호출 — 문법과 생성기가 한 파일에 공생. 독립적 재사용은 포기"],
    ["잃은 것 순서 민감성", "'언제 reduce 되느냐'가 코드 생성 순서에 영향 — 심화 주제(CTE 최적화 등)의 복잡성 원천"]
  ];
  its.forEach(function (it, i) {
    const gain = i < 2;
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, gain ? C.tint2 : C.accSoft, gain ? C.lineC : C.acc);
    s.addText(it[0], { x: x + 0.24, y: y + 0.13, w: 5.4, h: 0.36, fontSize: 14.5, bold: true, fontFace: KR, color: gain ? C.pri : "7A4A05", margin: 0 });
    s.addText(it[1], { x: x + 0.24, y: y + 0.55, w: 5.5, h: 1.3, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addNotes("절충 장치로서의 병행 설계 — '대가: 파서와 코드 생성 결합'(계획서 문구)을 잃은 것 2개로 구체화. 6주가 이 설계의 수혜자.");
})();

(function () { // 38. 충돌이란
  const s = newSlide();
  chrome(s, { kicker: "변형 · 문법 관리", title: "충돌(conflict) — 표가 결정되지 않는 상황", type: "T2 개념" });
  const its = [
    ["shift / reduce", "같은 (상태, 토큰)에서 shift와 reduce 둘 다 가능 — 대표 원인: 우선순위 누락(15장)", "if x then y ... 같은 매달린 else가 고전 사례"],
    ["reduce / reduce", "같은 우변을 두 규칙이 모두 덮음 — 문법 자체가 모호하다는 신호", "거의 항상 설계 오류 — 즉시 수정"]
  ];
  its.forEach(function (it, i) {
    const y = 1.8 + i * 1.75;
    card(s, M, y, 12.13, 1.55, i === 0 ? C.tint2 : C.accSoft, i === 0 ? C.lineC : C.acc);
    s.addText(it[0], { x: M + 0.26, y: y + 0.12, w: 3.4, h: 0.4, fontSize: 15.5, bold: true, fontFace: MONO, color: i === 0 ? C.pri : "7A4A05", margin: 0 });
    s.addText(it[1], { x: M + 3.8, y: y + 0.1, w: 4.6, h: 1.35, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(it[2], { x: M + 8.55, y: y + 0.1, w: 3.4, h: 1.35, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  });
  card(s, M, 5.35, 12.13, 1.15, C.codeBg, "22344B");
  s.addText([
    { text: "lemon은 계산 단계(30장 ②)에서 충돌을 세서 보고한다:", options: { breakLine: true, color: C.codeTx } },
    { text: "  50 parsing conflicts.   ← 52장 시연에서 실측 목격 (우선순위 없는 이항 규칙 1줄로 유도)", options: { breakLine: true, color: C.codeHl, bold: true } }
  ], { x: M + 0.26, y: 5.5, w: 11.6, h: 0.85, fontSize: 13, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("충돌 개념 — 시연 45장(conflict 0)·52장(conflict 유도)의 준비. '50 parsing conflicts.'는 /tmp/w05lemon 실측 메시지. lemon은 충돌이 있어도 파서를 만들되(기본 shift 선택) 경고.");
})();

(function () { // 39. 오늘의 물품
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "오늘의 물품 — 6주가 받을 것", type: "T2 정리" });
  const flow = [["텍스트", "4주 이전"], ["토큰 배열", "4주 산출"], ["Select 트리", "오늘 완성 ▣"], ["VDBE 명령어", "6주(일부는 오늘 이미)"], ["실행", "7주"]];
  flow.forEach(function (f, i) {
    const x = M + i * 2.45, w = 2.3, cur = i === 2;
    card(s, x, 1.9, w, 1.5, cur ? C.accSoft : C.tint2, cur ? C.acc : C.lineC);
    s.addText(f[0], { x: x + 0.1, y: 2.08, w: w - 0.2, h: 0.7, align: "center", fontSize: 14, bold: true, fontFace: KR, color: cur ? "7A4A05" : C.txt, margin: 0 });
    s.addText(f[1], { x: x + 0.1, y: 2.75, w: w - 0.2, h: 0.5, align: "center", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 4) arrowR(s, x + w + 0.01, 2.6, 0.13);
  });
  bullets(s, [
    "6주 입력 ①: 완성 Select 트리(24장 그림) — 이름이 아직 텍스트인 상태",
    "6주 입력 ②: 이미 발행된 일부 Vdbe 명령어 — 병행 설계(35~37장) 때문에 파싱 중에도 쌓인다",
    "3주 그림 C의 5주 칸이 채워졌다: parse.y 규칙 → Select 트리 → (6주) sqlite3ExprCode",
    "교훈: '토큰→트리'는 문법 파일 1개가 책임진다 — 계층 ③의 단일 책임"
  ], M, 3.85, 12.1, 1.9, { fs: 14, gap: 8 });
  s.addNotes("물품 장: 그림 C 축소판(5칸)로 6주 연결. '일부 명령어가 이미 발행됐다'는 36장의 결론.");
})();

(function () { // 40. 주간 정리 그림
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "한 장 정리 — 문법 파일에서 트리까지", type: "T4 정리" });
  const boxes = [
    ["src/parse.y", "문법 + C 액션\n(사람이 고친다)", 1.55, 1.9],
    ["tool/lemon.c", "3단계 계산\n(상태 600·규칙 412)", 5.0, 1.9],
    ["★parse.c/.h", "표 + 엔진 + 액션\n(재생성물)", 8.45, 1.9]
  ];
  boxes.forEach(function (b, i) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: b[2], y: b[3], w: 3.3, h: 1.35, rectRadius: 0.06, fill: { color: P3, transparency: i === 2 ? 0 : 14 }, line: { color: "FFFFFF", width: 0.8 }, shadow: sh() });
    s.addText(b[0], { x: b[2] + 0.15, y: b[3] + 0.1, w: 3.0, h: 0.4, fontSize: 14.5, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
    s.addText(b[1], { x: b[2] + 0.15, y: b[3] + 0.52, w: 3.0, h: 0.75, fontSize: 11.5, fontFace: KR, color: "F0F6F4", lineSpacingMultiple: 1.12, margin: 0 });
    if (i < 2) arrowR(s, b[2] + 3.31, 2.55, 0.13);
  });
  arrowD(s, 10.1, 3.27, 0.55);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.55, y: 3.85, w: 6.18, h: 1.0, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: P3, width: 1.1 }, shadow: sh() });
  s.addText("실행: sqlite3RunParser → sqlite3Parser — shift/yy_reduce로 규칙 적용", { x: 6.75, y: 3.85, w: 5.8, h: 0.5, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  s.addText("액션 코드가 노드 조립 → Select 트리(24장) + 즉시 명령어 발행", { x: 6.75, y: 4.3, w: 5.8, h: 0.5, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  s.addShape(p.shapes.LINE, { x: 3.95, y: 4.85, w: 2.55, h: 0, line: { color: C.mut, width: 1.4, beginArrowType: "triangle" } });
  nodeBox(s, M, 4.35, 3.3, 1.0, "Select 트리", "SELECT b FROM t WHERE a=2\n→ 6주 입력", C.accSoft, undefined);
  bullets(s, [
    "읽기 순서 권장: parse.y 선언부 → 규칙 4개 → (용기 있으면) ★parse.c의 sqlite3Parser 루프",
    "변경 순서 권장(시연 예고): parse.y 고친다 → make가 lemon 재실행 → conflict 0 확인 → 통과"
  ], M, 5.65, 12.1, 1.1, { fs: 13.5, gap: 6 });
  s.addNotes("주간 종합 그림(계획서 '파서 주간 정리 그림'). 위 3박스=만들기(빌드 시), 아래 2박스=실행(런타임) — 두 시간축을 한 장에.");
})();

// ============================================================ T6 시연 변경 2호 (41~52)
(function () { // 41. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호", title: "시연 목표 — 문법 규칙 1줄로 4주의 빈칸을 채운다", type: "T6 시연" });
  const goals = [
    ["01", "4주 상태 회수", "DOKDO는 토큰으로 인식되지만\n'자기 문법'이 없다 — 재현 확인"],
    ["02", "parse.y +1 규칙", "기존 EXPLAIN 규칙의 복제(액션 재사용)\n→ make가 lemon을 자동 재실행"],
    ["03", "conflict 0 · 통과", "lemon 경고 없음 확인 +\nDOKDO SELECT ... 파싱 성공"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.85, h = 3.0;
    card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.85, fontSize: 46, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.2, w: w - 0.56, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.68, w: w - 0.5, h: 1.1, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.35, 12.13, "장비: ../sqlite(3.54.1, 4주 패치 전 상태에서 시작) + week05-grammar.patch. 패치는 4주 week04-kw.patch 위에 순서대로 적용.");
  s.addNotes("시연 목표 선언(터미널 15~20분). 큐시트: 42 전제 → 43 diff → 44 명령 → 45 lemon 로그 → 46 통과 → 47~49 관찰 → 50 질문 → 51 정리. 여유 시 52장 conflict 유도.");
})();

(function () { // 42. 전제 회수 — 4주가 남긴 상태
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 전제", title: "출발점 — 4주 패치가 해준 것과 안 해준 것", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 6.35, h: 3.0, title: "4주 week04-kw.patch 상태 (기대 출력)", fs: 11.5,
    lines: [
      ["$ git apply week04-kw.patch && make", 0],
      ["$ ./sqlite3 :memory:", 0],
      ["sqlite> DOKDO SELECT 1;", 0],
      ["... (EXPLAIN 목록 — TK_EXPLAIN 별칭)", 2],
      ["sqlite> dokdo;", 0],
      ["Parse error: near \"dokdo\": syntax error", 1],
      ["      ← 키워드로 인식되어 식별자 못 됨", 2]
    ]
  });
  bullets(s, [
    "4주가 한 일: keywordhash 표 +1줄 — DOKDO→TK_EXPLAIN 매핑",
    "못 한 일: DOKDO만의 문법 규칙 — EXPLAIN의 문법을 '얻어타기'만 한다",
    "오늘의 패치 2조각: ① parse.y에 DOKDO 규칙 1줄(신규 종결기호) ② 키워드 매핑을 TK_DOKDO로 전환(1줄 수정)",
    "결과 예고: DOKDO가 parse.h에 자기 번호(TK_DOKDO)를 갖는 진짜 토큰이 된다"
  ], 7.15, 1.7, 5.58, 3.0, { fs: 13, gap: 7 });
  noteChip(s, M, 4.75, 12.13, "왜 2개 파일인가: 새 종결기호는 문법(parse.y)에서 태어나고, 토크나이저(keywordhash)가 그 번호를 알아야 입구와 본체가 만난다.");
  s.addNotes("큐시트: 4주 상태를 먼저 재현해 '얻어타기'임을 확인. 규칙 추가의 필요성을 학생이 말하게 유도. 43장 diff로 넘어감.");
})();

(function () { // 43. diff 소개
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · diff", title: "diff 소개 — parse.y에 딱 1줄 (+짝 1줄)", type: "T6 시연" });
  codeCard(s, {
    x: M, y: 1.55, w: 8.1, h: 3.5, file: "week05-grammar.patch (git diff 형식)", fs: 12,
    lines: [
      ["--- a/src/parse.y", 2],
      ["+++ b/src/parse.y", 2],
      [" @@ -174,6 +174,7 @@", 0],
      [" explain ::= EXPLAIN.              { if( pParse->pReprepare==0 )", 0],
      ["                                   pParse->explain = 1; }", 0],
      [" explain ::= EXPLAIN QUERY PLAN.   { ... pParse->explain = 2; }", 2],
      ["+explain ::= DOKDO.                { if( pParse->pReprepare==0 )", 1],
      ["+                                   pParse->explain = 1; }", 1],
      ["", 0],
      ["--- a/tool/mkkeywordhash.c   (4주 줄을 수정)", 2],
      ["-  { \"DOKDO\",   \"TK_EXPLAIN\",   EXPLAIN,  1  },", 0],
      ["+  { \"DOKDO\",   \"TK_DOKDO\",     EXPLAIN,  1  },", 1]
    ],
    caption: "해설: 액션은 EXPLAIN 규칙을 그대로 복제(기존 연산자 취급) — 새 '의미'는 만들지 않는다(50장 질문 ②)."
  });
  bullets(s, [
    "규칙 1줄이면 lemon이 TK_DOKDO를 parse.h에 새로 생성 — 4주에 막혔던 길이 뚫린다",
    "삽입 위치는 explain 규칙 옆 — 사람을 위한 배치(lemon은 순서 무관)",
    "'기존 액션 재사용' 원칙(부록 시연 2): 충돌도 없고 동작도 보장된다"
  ], 8.95, 1.75, 3.78, 3.2, { fs: 12.5, gap: 7 });
  noteChip(s, M, 5.55, 12.13, "규칙은 반드시 기존 액션 재사용형 — 새 키워드를 기존 연산자처럼 취급한다(계획서 큐시트 원칙).");
  s.addNotes("diff 카드: 긴 규칙 줄은 폭 분할. 하이라이트 3줄(+규칙 2, +매핑 1). '왜 explain=1과 같은 액션인가' 질문 여지.");
})();

(function () { // 44. 명령
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 명령", title: "명령 — apply → make, lemon이 자동으로 재실행된다", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.9, h: 4.3, title: "week05 시연 스크립트 (3.54.1 검증 로그)", fs: 12,
    lines: [
      ["$ git apply week05-grammar.patch", 0],
      ["$ make sqlite3", 0],
      ["./lemon -DSQLITE_ENABLE_FTS5 ... -S parse.y   ← ① lemon 재실행", 1],
      ["./mkkeywordhash > keywordhash.h               ← ② 해시 재생성", 1],
      ["cc ... -c parse.c ...                          ← ③ 재컴파일", 1],
      ["cc ... -o sqlite3 shell.c sqlite3.c", 1],
      ["$", 2],
      ["$ ./sqlite3 --version", 0],
      ["3.54.1 2026-10-16 14:45:20 ...                ← 버전 불변 확인", 1]
    ]
  });
  bullets(s, [
    "관찰 포인트 ①: make가 lemon을 먼저 돌린다 — 32장 main.mk 의존성(parse.y 갱신 → parse.c 재생성)",
    "관찰 포인트 ②: 'parse.y → lemon → ★parse.c' 순서가 로그에 그대로 — 1주 그림 D의 실사판",
    "실패 대비: 45~47장 기대 출력 슬라이드로 대체, 녹화 준비(71장)"
  ], 8.75, 1.75, 3.98, 3.0, { fs: 12.5, gap: 7 });
  noteChip(s, M, 6.05, 12.13, "타이핑은 make와 쿼리뿐 — 패치 적용·기대 출력은 전부 슬라이드에 선행 배포(큐시트 원칙).");
  s.addNotes("큐시트: make 출력의 ①②③을 손가락으로 짚기. 4주와 비교 — 그때는 lemon이 안 돌았다(4주 55장 관찰 1). 오늘은 parse.y를 건드렸으므로 lemon 재실행 = 계층 ③의 문.");
})();

(function () { // 45. 기대 출력 ① — lemon 로그 conflict 0
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 기대 출력 1/2", title: "기대 출력① — lemon 로그: 경고가 없다 (conflict 0)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.4, h: 3.6, title: "lemon 실행 — 정상(충돌 0)", fs: 12.5,
    lines: [
      ["$ ./lemon -S parse.y     (make가 자동 실행)", 0],
      ["$", 2],
      ["(출력 없음 = 경고 없음 = conflict 0)", 1],
      ["", 2],
      ["$ ls -la parse.c parse.h", 0],
      ["-rw-rw-r-- ... 268734 parse.c   ← 재생성됨", 1],
      ["-rw-rw-r-- ...   8602 parse.h   ← 재생성됨", 1]
    ]
  });
  card(s, 8.15, 1.55, 4.58, 3.6, C.tint, C.lineC);
  s.addText("/tmp 검증 로그 (제작 실측)", { x: 8.35, y: 1.68, w: 4.2, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "동일 패치로 lemon 단독 실행 — 종료 코드 0, 충돌 경고 0건 확인",
    "parse.c 6,338→6,369줄(+31), parse.h 186→187개 TK_ 정의",
    "대조: 충돌이 있으면 'N parsing conflicts.' 즉시 인쇄(52장)"
  ], 8.35, 2.05, 4.2, 3.0, { fs: 12.5, gap: 7 });
  bullets(s, [
    "'침묵이 성공' — lemon은 충돌·오류가 있을 때만 말한다(30장 ②단계의 검증 기능)",
    "y.output(상태 리포트)도 갱신 — 600개 상태 전체를 들여다볼 수 있다(67장 심화)"
  ], M, 5.45, 12.1, 1.0, { fs: 13.5, gap: 6 });
  s.addNotes("기대 출력 1/2. 우측 카드는 제작 단계 /tmp/w05lemon 실측(2026-11-08). 큐시트: 터미널에서 lemon 줄 다시 스크롤해 보여주고 '경고 0건'을 소리 내어 확인.");
})();

(function () { // 46. 기대 출력② — 새 문법 통과
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 기대 출력 2/2", title: "기대 출력② — DOKDO SELECT가 파싱된다", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.55, title: "패치 후 — 새 문법 통과 + 회귀 없음", fs: 11.5,
    lines: [
      ["$ ./sqlite3 :memory:", 0],
      ["sqlite> CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 0],
      ["sqlite> INSERT INTO t VALUES (1,'hello'),(2,'world');", 0],
      ["sqlite> DOKDO SELECT b FROM t WHERE a = 2;", 0],
      ["addr  opcode         p1    p2    p3", 1],
      ["0     Init           0     7     0", 1],
      ["1     OpenRead       0     2     0", 1],
      ["2     Integer        2     1     0", 1],
      ["3     SeekRowid      0     6     1", 1],
      ["...   (3주 EXPLAIN 표와 동일 구성)", 2],
      ["sqlite> SELECT b FROM t WHERE a = 2;", 0],
      ["world                              ← 회귀 없음", 1]
    ]
  });
  bullets(s, [
    "DOKDO가 explain 규칙을 타니 출력은 EXPLAIN 목록 — 액션 복제의 필연(pParse->explain=1)",
    "4주의 near \";\" 에러는 사라지고 문장이 통과 — '토큰→문법' 2단계 완성",
    "EXPLAIN QUERY PLAN DOKDO SELECT ... 도 시험 삼아 볼 것(46장 큐: 작동 안 함 — 그 문법은 없다)",
    "마지막 줄 world: 기존 문법 회귀 없음 — 계층 ③만 바뀌었다"
  ], 8.05, 1.7, 4.68, 4.2, { fs: 12.5, gap: 7 });
  noteChip(s, M, 6.2, 12.13, "EXPLAIN 표 형태는 3주 30장과 동일 — 6·7주 지식이면 방금 무슨 명령어가 발행됐는지 다 읽을 수 있다.");
  s.addNotes("기대 출력 2/2(클라이맥스). EXPLAIN 8줄은 3.54.1 실측(2026-11-08 :memory: 캡처) — opcode p1~p3만 재구성. DOKDO=EXPLAIN 동작이 '의미 확장이 아님'을 보여주는 교훈적 결과.");
})();

(function () { // 47. 관찰① — ★parse.c 재생성
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 관찰 1/3", title: "관찰① — ★parse.c의 재탄생 (git diff --stat)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.4, h: 3.6, title: "git diff --stat — 생성물의 변화", fs: 12,
    lines: [
      ["$ git diff --stat", 0],
      [" src/parse.y             |    3 +-", 1],
      [" tool/mkkeywordhash.c    |    2 +-", 0],
      [" parse.c                 | 8175 ++++++++++-----------", 1],
      [" parse.h                 |  187 ++++++++++--------", 1],
      [" keywordhash.h           |  4xx ++-- ...", 2],
      [" 5 files changed — 원본 2파일, 생성물 3파일", 2]
    ]
  });
  bullets(s, [
    "규칙 1줄에 parse.c 8,175줄 표시 변화(/tmp 실측) — 재번호 캐스케이드, '생성물이 다시 태어난다'의 실체",
    "총 줄수는 6,338→6,369(+31) — 대부분은 같은 내용의 새 번호",
    "git status로 생성물 추적 — ★파일은 커밋 대상이 아니라는 운영 원칙(1주)의 실습",
    "원본(src/parse.y 3줄)이 작을수록 위력 체감 — 라이브러리 없이 문법만"
  ], 8.15, 1.75, 4.58, 3.4, { fs: 12.5, gap: 7 });
  bullets(s, [
    "'손대지 않는다'의 이유를 이제 숫자로 안다: 다음 빌드에서 이 8,175줄이 통째로 다시 계산된다",
    "diff를 눈으로 보는 것 자체가 '코드가 코드를 만든다' 2번째 사례(1번: 4주 keywordhash)"
  ], M, 5.45, 12.1, 1.0, { fs: 13.5, gap: 6 });
  s.addNotes("관찰 1/3. 8,175는 diff 좌우 라인 합계 실측. --stat 표기는 개행 폭에 맞춘 재구성(안내문 '2줄 수정 + 생성물 3종'이 핵심).");
})();

(function () { // 48. 관찰② — parse.h 변화
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 관찰 2/3", title: "관찰② — parse.h: TK_DOKDO 탄생과 전체 +1 이동", type: "T6 시연" });
  codeCard(s, {
    x: M, y: 1.55, w: 7.6, h: 3.6, file: "git diff parse.h (발췌 — 실측)", fs: 12,
    lines: [
      [" #define TK_EXPLAIN                    2", 0],
      ["+#define TK_DOKDO                      5", 1],
      ["-#define TK_BEGIN                      5", 2],
      ["+#define TK_BEGIN                      6", 1],
      [" #define TK_TRANSACTION                7", 0],
      [" ...", 2],
      ["-#define TK_ILLEGAL                  186", 2],
      ["+#define TK_ILLEGAL                  187", 0]
    ],
    caption: "해설: TK_EXPLAIN=2는 안 움직이고, 5번 자리에 TK_DOKDO가 끼어들며 이후 전원 +1 — lemon은 '처음 본 순서'대로 번호를 매긴다."
  });
  bullets(s, [
    "4주 58장의 예고('parse.h는 lemon이 다시 만든다')의 실물 현장",
    "TK_ 번호가 곧 yy_action[]의 인덱스 세계 — 하나 밀리면 표 전체 재계산(47장 8,175줄의 원인)",
    "keywordhash.h의 DOKDO 매핑도 TK_DOKDO=5로 재계산 — 입구(토크나이저)와 본체(파서)가 다시 일치",
    " 호환성 각주: TK_ 번호는 빌드마다 달라질 수 있는 내부값 — 외부 공개 아님(sqlite3.h에 없음)"
  ], 8.35, 1.75, 4.38, 3.5, { fs: 12.5, gap: 7 });
  noteChip(s, M, 5.8, 12.13, "새 토큰 하나의 '출생신고'가 헤더 전체의 재편 — 생성물의 세계에서는 삽입 순서가 곧 번호다.");
  s.addNotes("관찰 2/3. diff 발췌는 /tmp 실측 그대로(위치만 재배치). 12장(parse.h 통로)과 4주 19장 회수. 큐시트: grep TK_DOKDO parse.h를 터미널에서 직접.");
})();

(function () { // 49. 관찰③ — 재빌드 범위·회귀
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 관찰 3/3", title: "관찰③ — 재빌드 범위와 회귀 없음", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 6.5, h: 3.3, title: "회귀 체크 (기대 출력)", fs: 12,
    lines: [
      ["sqlite> SELECT b FROM t WHERE a = 2;", 0],
      ["world", 1],
      ["sqlite> SELECT 1 + 2 * 3;", 0],
      ["7", 1],
      ["sqlite> CREATE TABLE t2(x);   -- 무사", 0],
      ["sqlite> .schema               -- 무사", 0],
      ["(기존 문법 전체 — 변화 없음)", 2]
    ]
  });
  const rows = [
    ["변한 파일", "src/parse.y(+3) · tool/mkkeywordhash.c(2)"],
    ["재생성 ★", "parse.c · parse.h · keywordhash.h"],
    ["안 변한 계층", "②토크나이저 로직 · ④~⑧ 전부"],
    ["소요", "make 1분 이내 (lemon 초 단위)"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.55 + i * 0.85;
    card(s, 7.3, y, 5.43, 0.72, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: 7.5, y: y, w: 1.7, h: 0.72, fontSize: 12.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: 9.2, y: y, w: 3.4, h: 0.72, fontSize: 12, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  });
  bullets(s, [
    "계층 ③의 원본만 고쳤는데 계층 ③ 전용 생성물만 재생성 — 4주와 같은 원리, 범위는 살짝 크다(표 재계산)",
    "당연한 결론: 문법은 parse.y 하나 — 'SQL을 추가하고 싶으면 어디를 고치나'에 대한 정답"
  ], M, 5.1, 12.1, 1.1, { fs: 13.5, gap: 6 });
  s.addNotes("관찰 3/3. 4주 60장 '계층 하나만 바꾸면 아래는 그대로'의 ③ 버전. tokenize.c 로직은 한 줄도 안 변했다는 점 강조.");
})();

(function () { // 50. 돌아와서 질문
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호", title: "돌아와서 — 물을 질문 3개", type: "T6 시연" });
  const qs = [
    ["Q1", "왜 충돌이 하나도 없나?", "기존 EXPLAIN 규칙의 복제이고 종결기호가 다르다 — 두 규칙이 같은 상태에서 경쟁할 일이 없다. 우선순위 개입도 없다(52장 대조)"],
    ["Q2", "새 '의미'를 만들려면?", "코드 생성기를 고쳐야 한다 — 우리는 안 한다. 정석은 8주의 함수 등록(테이블 1줄) — 계층을 안 뚫는 확장점"],
    ["Q3", "TK_ 번호가 전부 밀렸는데 괜찮나?", "TK_는 빌드 내부 값 — parse.h·parse.c·keywordhash.h가 항상 같은 빌드에서 함께 재생성되므로 일관성 유지"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.7 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.25, y: y + 0.12, w: 0.9, h: 0.62, fontSize: 26, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, margin: 0 });
    s.addText(q[1], { x: M + 1.15, y: y + 0.14, w: 10.6, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.15, y: y + 0.58, w: 10.7, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  s.addNotes("정답은 카드에 미리 — 질문 → 10초 → 가리키며 확인. Q2가 다음 주(⑥해석 없이는 의미 없음)·8주(확장점)로 가는 다리.");
})();

(function () { // 51. 시연 정리
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호", title: "시연 정리 — 어휘·통사 확장, 의미는 다음 기회", type: "T6 시연" });
  const steps = [["키워드 추가", "4주 · 변경 1호", "mkkeywordhash.c +1줄\n→ 토큰 인식(어휘)"], ["문법 추가", "오늘 · 변경 2호", "parse.y +1규칙\n→ 파싱 통과(통사)"], ["의미 추가", "8주 · 변경 3호", "func.c 함수 등록\n→ 계층 무결 유지"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.85, w, 2.5, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.24, y: 2.0, w: w - 0.48, h: 0.4, fontSize: 16.5, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: 2.44, w: w - 0.48, h: 0.32, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: 2.85, w: w - 0.48, h: 1.3, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.01, 3.0, 0.2);
  });
  card(s, M, 4.6, 12.13, 1.7, C.ink, C.inkSoft);
  s.addText("\"문법 1줄이 표 8,175줄을 다시 썼다\" — 계층 ③은 문법 파일 하나가 문이다.\n생성기(lemon)·생성물(parse.c)·원본(parse.y)의 3자 관계를 오늘 손으로 확인했다.\n다음 확장(의미)은 계층을 뚫지 않는 등록 테이블에서 — 8주.", { x: M + 0.32, y: 4.6, w: 11.5, h: 1.7, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("시연 마무리 — 3단 계단(어휘→통사→의미) 정리. 15주 재시연(변경 1·2·3호 나란히)의 중간 조각. 71장은 실패 대비.");
})();

(function () { // 52. (보너스) conflict 유도
  const s = newSlide();
  chrome(s, { kicker: "시연 · 변경 2호 · 보너스", title: "실패도 보여준다 — 우선순위 없는 이항 규칙 (별도 패치)", type: "T6 시연" });
  codeCard(s, {
    x: M, y: 1.55, w: 7.4, h: 2.2, file: "week05-conflict.patch (파일명만 다른 실험 패치)", fs: 12,
    lines: [
      ["+expr(A) ::= expr(A) DOKDO expr(Y).", 1],
      ["+              {A=sqlite3PExpr(pParse,TK_PLUS,A,Y);}", 1]
    ],
    caption: "해설: 15장 %left 표에 DOKDO가 없다 — PLUS처럼 취급하고 싶어도 파서는 모른다."
  });
  termCard(s, {
    x: M, y: 4.2, w: 7.4, h: 2.5, title: "lemon 출력 — /tmp 실측 (2026-11-08)", fs: 13,
    lines: [
      ["$ ./lemon -S parse.y", 0],
      ["50 parsing conflicts.", 1],
      ["", 2],
      ["$ grep 'Parsing conflict' parse.out | head -3", 0],
      ["  NOT reduce  205  ** Parsing conflict **", 1],
      ["  OR  reduce  205  ** Parsing conflict **", 1]
    ]
  });
  bullets(s, [
    "새 이항 연산자는 %left/%right 한 줄이 짝 — 15장 표의 존재 이유를 실패로 체감",
    "conflict 메시지를 읽는 법: 어떤 상태에서 어떤 토큰이 reduce 205와 싸우는지 지목",
    "이 경고를 무시하고 빌드하면 lemon이 임의로 shift 선택 — 문법 작성자의 책임",
    "되돌리기: git checkout src/parse.y && make — 생성물도 원복(1분 미만)"
  ], 8.05, 1.75, 4.68, 4.6, { fs: 12.5, gap: 8 });
  s.addNotes("보너스(여유 시 3분): conflict 유도 — 50개는 모든 이항 연산자와의 경쟁 때문(/tmp 실측). 계획서 시연 ⑤에 해당. 원복 절차까지 큐시트에.");
})();

// ============================================================ T7 정리 (53~56)
(function () { // 53. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [
    ["parse.y = 문법 + C 액션", "규칙이 reduce될 때 실행할 코드까지 문법 파일 안에 — .y가 곧 소스(11~19장)"],
    ["파서는 트리만 만든다", "의미(t가 뭔지, b가 몇 번 열)는 모른다 — 이름 해석은 6주(20~25장)"],
    ["파싱과 코드 생성은 병행", "reduce 시점마다 노드 조립+명령어 발행 — Parse 객체가 다리(33~37장)"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.6;
    card(s, M, y, 12.13, 1.42, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.3, y: y + 0.18, w: 1.0, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.5, y: y + 0.18, w: 10.3, h: 0.45, fontSize: 18, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.5, y: y + 0.72, w: 10.3, h: 0.5, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("3문장 모두 슬라이드 번호로 회수 가능하게 각주. 중간고사 범위(1~7주)의 5주 파트는 이 3문장+시연 2호.");
})();

(function () { // 54. 다음 주 예고
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "다음 주 예고 — ④ 이름 해석과 표현식: 의미가 생기는 순간", type: "T7 정리" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.4, h: 2.6, file: "6주 예고 — 24장 트리의 운명", fs: 12,
    lines: [
      ["(오늘)  Expr op=TK_ID   u.zToken=\"a\"", 0],
      ["(6주)   Expr op=TK_COLUMN  iTable=2 iColumn=0", 1],
      ["", 0],
      ["/* src/resolve.c — lookupName()이 기록 */", 2]
    ],
    caption: "이름이 죽고 번호가 산다 — 같은 트리 그림의 해석 후 판이 6주 17장."
  });
  bullets(s, [
    "스키마 = sqlite_schema 테이블 — CREATE 문이 그대로 행으로 저장, 다시 파싱된다",
    "lookupName: SrcList 후보와 대조 → 모호성 검사 → 커서 번호·컬럼 인덱스 기록",
    "그 다음: sqlite3ExprCode가 트리를 OP_Integer·OP_Column·OP_Eq로 환산(3주 EXPLAIN의 출처)",
    "읽을 준비: 오늘 만든 트리 그림(24장)을 6주 1장에서 다시 본다"
  ], 8.2, 1.8, 4.53, 3.2, { fs: 12.5, gap: 8 });
  noteChip(s, M, 4.55, 12.13, "예시 쿼리의 a=2가 OP_SeekRowid 1번으로 끝나는 이유도 6주+9주에 걸쳐 완성 — 오늘의 트리가 그 이야기의 주인공.");
  s.addNotes("다음 주 예고: 24장 그림 재사용 예고(해석 전후 비교판). 학생에게 '트리에서 바뀔 필드 맞혀보기' 숙제로 던지기 좋음.");
})();

(function () { // 55. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 3가지", type: "T7 정리" });
  const its = [
    ["src/parse.y", "선언부(~350줄) + 규칙 20개", "읽는 법: %지시어는 무시하고 규칙과 액션만 추적 — SELECT·INSERT·CREATE 각 1개씩"],
    ["tool/lemon.c", "머리 주석 + main() 파이프라인", "3단계 함수 이름(30장)을 따라가기만 — 6,074줄 전체 독서는 권하지 않음"],
    ["★parse.c", "열어보기만 — sqlite3Parser 루프", "27~29장 발췌 위치를 직접 찾아가 보기. 고치기 금지(원본은 parse.y)"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.5;
    card(s, M, y, 12.13, 1.32, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.28, y: y + 0.12, w: 3.2, h: 0.42, fontSize: 16, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: M + 3.6, y: y + 0.14, w: 3.3, h: 1.0, fontSize: 13, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(it[2], { x: M + 7.05, y: y + 0.12, w: 4.85, h: 1.05, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.18, margin: 0 });
  });
  s.addText("주말 과제(예비 69장): parse.y에서 '액션이 있는 규칙' 5개를 찾아 각 액션이 무슨 구조체를 만드는지 적어 올 것.", { x: M, y: 6.35, w: 12.1, h: 0.4, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("읽기 순서 존중: parse.y(원본) → lemon.c(도구) → parse.c(생성물은 견학). 12장·31장·27장이 각 파일의 안내판.");
})();

(function () { // 56. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1에서의 확인 기록", type: "T7 정리" });
  const rows = [
    ["%extra_context", "구문법 %extra_argument에서 개명 — 3.54.1 parse.y에서 %extra_context 사용 확인(grep). parse.c에만 ARG_PDECL 주석 흔적", true],
    ["규칙 ③ 표기", "계획서의 expr(X) PLUS expr(Y)가 아니라 3.54.1 실측 expr(A) PLUS|MINUS(OP) expr(Y) — 다중 종결기호 축약(18장)", false],
    ["규칙 ④ 표기", "expr ::= ID → 실측 expr(A) ::= idj(X) — %token_class idj = ID|INDEXED|JOIN_KW(19장)", false],
    ["yy_reduce 반환형", "static YYACTIONTYPE yy_reduce(...) — void 아님(29장, 구버전과 상이 가능)", false],
    ["실측 수치", "YYNSTATE 600 · YYNRULE 412 · YYNTOKEN 187 · yy_action 2,377항목 · parse.c 6,338줄(26장)", false],
    ["★parse.c 위치", "빌드가 저장소 루트에 생성 — src/에는 없음(4주 64장 keywordhash와 같은 경로 노트)", false]
  ];
  rows.forEach(function (r, i) {
    const y = 1.62 + i * 0.85;
    card(s, M, y, 12.13, 0.73, r[2] ? C.accSoft : C.tint2, r[2] ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 2.6, h: 0.73, fontSize: 13, bold: true, fontFace: MONO, color: r[2] ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.95, y: y, w: 9.0, h: 0.73, fontSize: 12, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("버전 노트(계획서 지시): %extra_context 확인이 첫 항. 발췌 4규칙 모두 3.54.1 원문 텍스트로 교체한 대체 식별자 기록. 다음 학기 갱신 시 이 장부터 재검증.");
})();

// ============================================================ 예비 · 심화 (57~70)
(function () { // 57. 심화 — %token_class
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — %token_class 3종 — 키워드 폴백과 손잡은 문법 장치", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 12.13, h: 2.5, file: "src/parse.y : 선언부 (원문)", fs: 13,
    lines: [
      ["%token_class id   ID|INDEXED.", 1],
      ["%token_class ids  ID|STRING.", 0],
      ["%token_class idj  ID|INDEXED|JOIN_KW.", 1],
      ["", 0],
      ["nm(A) ::= idj(A).        // 이름: 인덱스 키워드·조인 키워드도 이름이 될 수 있다", 0],
      ["nm(A) ::= STRING(A).     // 따옴표 문자열도 이름(\"t\" — 4주 따옴표 4종 회수)", 0]
    ],
    caption: "해설: 우측 2줄 해설은 원문 주석 요약(원문은 영어 없음 — 규칙만 있음). 클래스가 '예약어 아님' 전략의 문법 쪽 절반."
  });
  bullets(s, [
    "4주 폴백(sqlite3ParserFallback → TK_ID 강등)이 토크나이저 쪽 절반이라면 %token_class는 문법 쪽 절반",
    "JOIN_KW·INDEXED가 idj에 들어 있어 'FROM indexed' 같은 이름도 규칙 폭발 없이 수용",
    "정리: SQLite에 예약어가 거의 없는 이유 = 폴백(4주) + 토큰 클래스(오늘) + STRING 이름 허용"
  ], M, 4.35, 12.1, 1.6, { fs: 13.5, gap: 7 });
  s.addNotes("심화 1: 19장 버전 노트의 심화판. 계획서 '예약어가 거의 없는 이유'(4주 33장)를 5주 문법으로 완성.");
})();

(function () { // 58. 심화 — JOIN 문법
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — FROM 절과 JOIN 문법 훑기", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 12.13, h: 3.9, file: "src/parse.y : seltablist (발췌 — 원문)", fs: 11.5,
    lines: [
      ["// \"seltablist\" is a \"Select Table List\" - the content of the FROM clause", 0],
      ["// in a SELECT statement.  \"stl_prefix\" is a prefix of this list.", 0],
      ["//", 0],
      ["stl_prefix(A) ::= seltablist(A) joinop(Y).", 0],
      ["   if( ALWAYS(A && A->nSrc>0) ) A->a[A->nSrc-1].fg.jointype = (u8)Y;", 1],
      ["stl_prefix(A) ::= .                           {A = 0;}", 0],
      ["seltablist(A) ::= stl_prefix(A) nm(Y) dbnm(D) as(Z) on_using(N). {", 0],
      ["  A = sqlite3SrcListAppendFromTerm(pParse,A,&Y,&D,&Z,0,&N);", 0],
      ["}", 0],
      ["seltablist(A) ::= stl_prefix(A) nm(Y) dbnm(D) LP exprlist(E) RP as(Z) ... {  // 테이블 값 함수", 2]
    ],
    caption: "해설: 좌재귀(seltablist → stl_prefix → seltablist)로 목록을 자라게 하는 표준 패턴 — LALR이 좌재귀를 잘 처리한다(하강 파서는 못 쓴다)."
  });
  bullets(s, [
    "joinop ::= COMMA|JOIN / JOIN_KW JOIN 등(326~334쪽)이 조인 종류를 비트(JT_LEFT|JT_OUTER...)로 누적",
    "긴 규칙 줄(테이블 값 함수)은 카드 폭 초과로 요약 — 원문은 parse.y 769줄", 
    "13주 generate_series(1,10)가 바로 저 LP exprlist RP 자리"
  ], M, 5.95, 12.1, 1.0, { fs: 12.5, gap: 5 });
  s.addNotes("심화 2: JOIN 문법 훑기(계획서 39~52 예비 목록). 좌재귀 강조 — 6장 bottom-up 선택의 실질 이유 하나. 하이라이트 1줄(jointype 기록).");
})();

(function () { // 59. 심화 — CTE
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — WITH(CTE) 문법 — 스키마 재파싱의 사촌", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 12.13, h: 2.7, file: "src/parse.y : with 절 (원문)", fs: 12.5,
    lines: [
      ["with ::= .", 0],
      ["%ifndef SQLITE_OMIT_CTE", 2],
      ["with ::= WITH wqlist(W).              { sqlite3WithPush(pParse, W, 1); }", 1],
      ["with ::= WITH RECURSIVE wqlist(W).    { sqlite3WithPush(pParse, W, 1); }", 1],
      ["%endif  SQLITE_OMIT_CTE", 2]
    ],
    caption: "해설: 빈 우변(with ::= .)이 'WITH 없음' — 17장 _opt 패턴의 원형. %ifndef는 3.54.1 기본 빌드 갈래(포함)."
  });
  bullets(s, [
    "wqlist: 이름 AS (select) 의 목록 — 재귀 CTE면 RECURSIVE 한 단어가 플래그 차이",
    "CTE도 SELECT 트리에 매달림(pWith 필드 — 23장) — 6주 서브쿼리 평탄화의 재료",
    "10주 대량 INSERT 시연(9주)에 쓴 WITH RECURSIVE gen.sql이 바로 이 규칙",
    "컴파일 갈래(%ifndef) — 기본 빌드 포함, SQLITE_OMIT_CTE 빌드에서는 제외(1주 매크로 규칙)"
  ], M, 4.55, 12.1, 1.6, { fs: 13.5, gap: 7 });
  s.addNotes("심화 3: CTE 훑기. with ::= . (빈 규칙) 강조 — '없음도 reduce다'. 9주 gen.sql 회수로 실용 연결.");
})();

(function () { // 60. 심화 — VALUES · compound
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — VALUES와 UNION — compound select의 사슬", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 7.4, h: 2.9, file: "src/parse.y : VALUES (원문)", fs: 12.5,
    lines: [
      ["values(A) ::= VALUES LP nexprlist(X) RP. {", 0],
      ["  A = sqlite3SelectNew(pParse,X,0,0,0,0,0,SF_Values,0);", 1],
      ["}", 0],
      ["", 0],
      ["// Multiple row VALUES clause.", 2]
    ],
    caption: "해설: FROM도 WHERE도 없는 Select — SF_Values 플래그만으로 'VALUES라는 SELECT'가 성립."
  });
  codeCard(s, {
    x: 8.15, y: 1.55, w: 4.58, h: 2.9, file: "src/parse.y : multiselect_op (원문)", fs: 11.5,
    lines: [
      ["multiselect_op(A) ::= UNION(OP).", 0],
      ["          {A = @OP; /*A-overwrites-OP*/}", 0],
      ["multiselect_op(A) ::= UNION ALL.", 0],
      ["          {A = TK_ALL;}", 1],
      ["multiselect_op(A) ::=", 0],
      ["    EXCEPT|INTERSECT(OP).  {A = @OP;}", 0]
    ],
    caption: "selectnowith ::= selectnowith multiselect_op oneselect — 좌재귀 사슬."
  });
  bullets(s, [
    "SELECT 1 도 사실 oneselect — 문법 관점에서 '모든 것은 SELECT'(3주 프레임 회수)",
    "UNION 사슬이 pPrior/pNext(23장) 링크로 — 실행기는 7주 코루틴(OP_Subroutine)으로 소비"
  ], M, 4.75, 12.1, 1.0, { fs: 13.5, gap: 6 });
  s.addNotes("심화 4: VALUES·compound. 'VALUES=SELECT의 특수형' 통찰. 좌재귀 사슬이 58장 패턴 재사용임을 지적.");
})();

(function () { // 61. 심화 — GLR은 왜 안 쓰나
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — GLR은 왜 안 쓰나 — 결정성의 대가", type: "T2 개념" });
  const rows = [
    ["LALR(1) (채택)", "다음 토큰 1개로 항상 하나의 동작 — 스택 1개, 예측 가능한 시간·메모리"],
    ["GLR (불채택)", "모호하면 스택을 여러 개 병렬 유지 — 모호한 문법도 파싱 가능(변종 파서·자연어 처리)"],
    ["SQLite의 판단", "SQL 문법은 모호하지 않게 설계 가능(우선순위 13줄로) — 병렬 스택의 복잡성·비용을 들 이유가 없다"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.8 + i * 1.5;
    card(s, M, y, 12.13, 1.32, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.26, y: y + 0.1, w: 2.9, h: 1.1, fontSize: 14.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.3, y: y + 0.1, w: 8.6, h: 1.1, fontSize: 13, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("여론: bison도 GLR 모드가 있지만 SQLite처럼 '문법 자체를 결정적으로 유지'하는 쪽이 유지보수에 이긴다 — 52장 conflict 경고가 그 규율의 감시자.", { x: M, y: 6.4, w: 12.1, h: 0.5, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("심화 5: 계획서 예비 주제 'GLR은 왜 안 쓰나'. 15장·38장과 연결 — 결정성이 표(26장)를 가능하게 한다.");
})();

(function () { // 62. 심화 — 에러 복구
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — SQLite는 에러 복구를 껐다 — YYNOERRORRECOVERY", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 12.13, h: 2.4, file: "src/parse.y : %include (원문)", fs: 12.5,
    lines: [
      ["/*", 0],
      ["** Disable all error recovery processing in the parser push-down", 0],
      ["** automaton.", 0],
      ["*/", 0],
      ["#define YYNOERRORRECOVERY 1", 1]
    ],
    caption: "해설: 일반 파서는 error 토큰으로 복구해 파싱을 계속하지만, SQLite는 한 문장 단위로 물러난다 — prepare는 어차피 문장 하나."
  });
  bullets(s, [
    "전략: 문장 하나 실패 → 즉시 %syntax_error → %destructor 청소(34장) → 종료",
    "쉘은 다음 줄로 넘어가 재시도(prepare 단위 격리) — 회복 대신 재시작이 더 단순·검증 쉬움",
    "스택 오버플로도 별도 액션: %stack_overflow → \"Recursion limit\" 에러(64장)"
  ], M, 4.25, 12.1, 1.4, { fs: 13.5, gap: 7 });
  s.addNotes("심화 6: 계획서 예비 '에러 복구 토큰'. yacc error 토큰과 대비. '재시작이 복구보다 낫다'는 C 규약스러운 판단.");
})();

(function () { // 63. 심화 — 파서 스택
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 파서 스택: 50에서 시작해 자라는 스택", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 12.13, h: 3.0, file: "src/parse.y : 선언부 (원문)", fs: 12.5,
    lines: [
      ["// Setup for the parser stack", 0],
      ["%stack_size        50                        // Initial stack size", 1],
      ["%stack_size_limit  parserStackSizeLimit      // Function returning max stack size", 0],
      ["%realloc           parserStackRealloc        // realloc() for the stack", 0],
      ["%free              parserStackFree           // free() for the stack", 0]
    ],
    caption: "해설: 13장에서 스쳐 간 4줄의 의미 — 초기 50칸, 부족하면 yyGrowStack이 재할당, 상한은 함수가 정한다."
  });
  bullets(s, [
    "깊은 중첩 (((((1))))) — 스택이 자라며 소화, 상한 도달 시 %stack_overflow → \"Recursion limit\"",
    "yyParser 구조체 안 yystk0[50] 초기 공간 — 짧은 쿼리는 malloc 0회(임베디드 배려)",
    "7장 그림의 스택 칩 = yyStackEntry {stateno, major, minor} — 28장 push의 실체"
  ], M, 4.8, 12.1, 1.5, { fs: 13.5, gap: 7 });
  s.addNotes("심화 7: 스택 4줄 완전 해설. 62장 %stack_overflow와 짝. 실험 아이디어: 괄호 1,000개 — SQLITE_MAX_EXPR_DEPTH와 비교.");
})();

(function () { // 64. 심화 — 재진입성
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 재진입 파서 — 전역 변수 0개의 설계", type: "T2 개념" });
  const rows = [
    ["yacc의 역사적 문제", "yylval·yyerrflag 같은 전역 상태 — 두 파서가 한 프로세스에서 공존 불가(많은 프로젝트의 골칫거리)"],
    ["Lemon의 답", "모든 상태가 yyParser 구조체 안 + 문맥은 %extra_context(Parse*) — 인스턴스 몇 개든 동시 생성"],
    ["SQLite의 수혜", "한 연결에 파서 여러 개(스키마 재파싱 중 사용자 쿼리 파싱)·멀티스레드 각 연결 독립 — 10장 이유 ①의 실체"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.8 + i * 1.5;
    card(s, M, y, 12.13, 1.32, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.26, y: y + 0.1, w: 3.2, h: 1.1, fontSize: 14, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.6, y: y + 0.1, w: 8.3, h: 1.1, fontSize: 13, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("확인 실험(터미널 여유 시): 파서 트레이스 — PRAGMA parser_trace=ON(SQLITE_DEBUG 빌드)이 sqlite3ParserTrace를 켠다(27장 코드의 yyTraceFILE).", { x: M, y: 6.4, w: 12.1, h: 0.5, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("심화 8: 재진입성 심화. 6주 스키마 재파싱(파서 안의 파서)이 실제 수혜 사례 — prepare 안에서 sqlite3InitCallback이 파서를 재귀 사용.");
})();

(function () { // 65. 심화 — parse.out 리포트
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — parse.out — 상태 600개의 지도", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.55, w: 12.13, h: 3.3, file: "parse.out (lemon 리포트) : State 0 (실측 발췌)", fs: 12,
    lines: [
      ["State 0:", 0],
      ["          cmd ::= * ANALYZE", 0],
      ["          with ::= * WITH RECURSIVE wqlist", 2],
      ["         ...", 2],
      ["                       SEMI shift-reduce 352    ecmd ::= SEMI", 0],
      ["                     EXPLAIN shift        468", 1],
      ["                      BEGIN shift        302", 0],
      ["                    CREATE shift-reduce 14     createkw ::= CREATE", 2],
      ["                      select shift-reduce 84     cmd ::= select", 1]
    ],
    caption: "해설: 각 상태가 '여기까지 읽은 문법 위치(*) + 다음 토큰별 동작' — 8장 표의 원천. * 위치 = 점(dot)."
  });
  bullets(s, [
    "lemon이 -S 옵션으로 생성(30장 ReportOutput) — 빌드 루트 parse.out",
    "읽는 법: shift N = N번 상태로, reduce R = R번 규칙으로, ** Parsing conflict ** 표시도 여기(52장)",
    "규칙 번호는 29장 case 202와 동일 번호 공간 — parse.out이 parse.c의 주석 달린 판"
  ], M, 5.3, 12.1, 1.3, { fs: 13.5, gap: 7 });
  s.addNotes("심화 9: parse.out 읽기. 전 줄 /tmp/w05lemon parse.out State 0 실측(공백 정렬만 재구성). 학생용 '파서 현미경' — 8장 개념표와 29장 case 번호가 여기서 만난다.");
})();

(function () { // 66. 심화 — 생성물 원칙 회수
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 'parse.c를 고치면?' — 생성물 원칙 최종 점검", type: "T2 개념" });
  const steps = [["직접 수정", "★parse.c를 손으로 고친다", "→ 다음 빌드에서 lemon이 덮어쓴다 — 수정 소멸"], ["make", "parse.y가 바뀌지 않았다면", "→ lemon 재실행 없음 — parse.c 그대로(4주 관찰 1)"], ["올바른 경로", "원본 parse.y 고친다 → make", "→ lemon 재생성 → conflict 검증 → 통과(오늘 시연)"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.85, w, 2.4, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.22, y: 2.0, w: w - 0.44, h: 0.38, fontSize: 15, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.22, y: 2.45, w: w - 0.44, h: 0.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(st[2], { x: x + 0.22, y: 3.3, w: w - 0.44, h: 0.8, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  bullets(s, [
    "git이 있어 안심할 수도 없다: 실수로 커밋하면 다음 사람의 빌드가 어긋난다 — ★은 .gitignore의 친구",
    "이 수업의 원칙(1주 40장)을 이제 세 번째 확인: 4주 keywordhash · 오늘 parse.c · 7주 opcodes.h 예고"
  ], M, 4.6, 12.1, 1.1, { fs: 13.5, gap: 7 });
  s.addNotes("심화 10: 생성물 원칙 최종 점검 — 1주 그림 D 재소환(32장)과 짝. '고치면 소멸' 3박자 실험 제안(과제 연계).");
})();

(function () { // 67. 예비 — parse.y 규모 실측
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — parse.y는 얼마나 큰가 (3.54.1 실측)", type: "T2 개념" });
  const stats = [
    ["2,173", "parse.y 총 줄 수", "주석·%include 도우미 포함"],
    ["412", "규칙 수 (YYNRULE)", "빈 우변 규칙 포함"],
    ["349", "액션 있는 규칙", "YYNRULE_WITH_ACTION 실측"],
    ["600", "상태 수 (YYNSTATE)", "lemon이 계산"],
    ["187", "토큰 수 (YYNTOKEN)", "parse.h TK_ 187종"],
    ["2,377", "yy_action 항목", "압축 후 표 크기"]
  ];
  stats.forEach(function (st, i) {
    const x = M + (i % 3) * 4.15, y = 1.85 + Math.floor(i / 3) * 1.75;
    card(s, x, y, 3.95, 1.55, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.22, y: y + 0.1, w: 3.5, h: 0.6, fontSize: 30, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.22, y: y + 0.72, w: 3.5, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.22, y: y + 1.06, w: 3.5, h: 0.4, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("예비: 규모 감각(계획서 'parse.y 규칙 수 감각'). 전부 grep 실측 — 2,173줄로 6,338줄 parse.c가 나온다(약 3배). '문법이 표보다 작다'가 요지.");
})();

(function () { // 68. 예비 — 다른 DB와 비교
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 다른 DB의 파서는? (질문 대응용)", type: "T2 개념" });
  const rows = [
    ["PostgreSQL", "bison(yacc계) 생성 — gram.y 약 2만 줄 규모, 문법+액션 구조는 SQLite와 동일한 발상"],
    ["MySQL", "재귀 하강 파서를 손으로(8.0대에 sql_yacc 병행 이력) — '생성기 vs 손파서'의 대표 대비"],
    ["SQLite", "lemon 자작 — 토큰 소유권·재진입 등 '요구사항이 도구를 만든' 사례(10장)"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.8 + i * 1.5;
    card(s, M, y, 12.13, 1.32, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.26, y: y + 0.1, w: 2.6, h: 1.1, fontSize: 14.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.0, y: y + 0.1, w: 8.9, h: 1.1, fontSize: 13, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("공통 결론: SQL처럼 크고 안정적인 문법은 '문법 파일+생성기'가 이긴다 — 65년 yacc 이래의 표준 처방.", { x: M, y: 6.4, w: 12.1, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("예비: '다른 DB는?' 질문 대응. 상세 수치는 버전 따라 변동 — '구조의 동일성'만 전달(수치는 예비 장이라 정확도 완화, 강의 중 부연).");
})();

(function () { // 69. 예비 — 과제
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 과제: parse.y에서 규칙 5개 찾기", type: "T2 개념" });
  card(s, M, 1.8, 12.13, 3.0, C.tint, C.lineC);
  s.addText("주말 정독 과제 (제출: 다음 주 수업 전)", { x: M + 0.26, y: 1.96, w: 8, h: 0.36, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "src/parse.y에서 '액션 코드가 있는 규칙' 5개를 골라: 규칙 텍스트 + 그 액션이 만드는 구조체(또는 호출)를 1줄씩 적을 것",
    "예시(오늘 본 것): cmd ::= select → sqlite3Select() 호출 / expr ::= idj → tokenExpr() → Expr",
    "가이드: SELECT·INSERT·CREATE TABLE 각 1개 + 자유 2개 — grep '::=' 로 시작점 탐색",
    "심화 선택: 고른 규칙 하나가 ★parse.c의 case 번호로 가는 줄까지 찾으면 가산(29장 방법)"
  ], M + 0.26, 2.42, 11.6, 2.2, { fs: 13.5, gap: 8 });
  noteChip(s, M, 5.1, 12.13, "채점 포인트는 '액션↔구조체 대응' — 문법을 데이터 설계 관점에서 다시 보는 훈련(23장 메시지의 내면화).");
  s.addNotes("예비: 정독 과제 상세. 55장 읽을거리와 연동. 29장 #line 지시자가 case 찾기 힌트.");
})();

(function () { // 70. 예비 — 8주 예고
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — '의미' 확장의 정석: 8주 함수 추가 미리보기", type: "T2 개념" });
  const steps = [["오늘", "문법 1줄", "DOKDO가 문법을 얻었다 —\n하지만 새 연산·새 함수가 아니다"], ["8주", "등록 1줄", "func.c 테이블에 hello() 추가 —\nhello('x')가 진짜 새 의미로"], ["15주", "3 diff 나란히", "키워드(4)·함수(8)·VFS(12) —\n확장점 3종의 계층 지도"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.85, w, 2.6, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.22, y: 2.0, w: w - 0.44, h: 0.34, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(st[1], { x: x + 0.22, y: 2.36, w: w - 0.44, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[2], { x: x + 0.22, y: 2.86, w: w - 0.44, h: 1.4, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.01, 3.1, 0.2);
  });
  bullets(s, [
    "오늘의 결론 복습: 파서 확장(문법)과 의미 확장(등록)은 다른 차원 — 계층을 뚫지 않는 쪽이 8주",
    "hello('world')가 4개 계층(②③④⑤)을 관통하는 경로는 8주 19~23장에서 추적"
  ], M, 4.75, 12.1, 1.1, { fs: 13.5, gap: 7 });
  s.addNotes("예비 마지막: 8주 예고로 수업 마무리 준비. 50장 Q2의 확장.");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 시연 실패 대안
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "시연 여의치 않을 때 — 캡처 화면으로", type: "예비" });
  const its = [
    ["패치 적용 거부(git apply)", "4주 패치 미적용이 원인 — 42장 순서대로 week04-kw.patch 먼저. 그래도 안 되면 git checkout src tool 후 재적용"],
    ["make이 lemon을 안 돌린다", "캐시 의심: rm parse.c parse.h 후 make — 의존성 강제 재평가(32장 규칙이 다시 계산)"],
    ["conflict 경고가 뜬다", "그 자체를 교재로: 52장 리포트 읽기로 전환 — 의도된 실패 판과 같은 절차"],
    ["시간 부족", "45(lemon 로그) + 46(통과)만 슬라이드로 낭독 — 47~49는 결과 요약 카드로 대체"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, C.inkCard, C.inkSoft);
    s.addText(it[0], { x: x + 0.22, y: y + 0.16, w: 5.5, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: y + 0.56, w: 5.55, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  s.addNotes("다크 예비 1 — 패치 적용 실패 대비(계획서 71~72 지정: '패치 적용 실패 대비 화면'). 원복 명령 git checkout -- src/parse.y tool/mkkeywordhash.c 도 언급.");
})();

(function () { // 72. 다크 예비 — 예비 종료
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 남은 시간 질문 받기", type: "예비" });
  s.addText("오늘 배운 것으로 이미 답할 수 있는 질문들", { x: M, y: 1.8, w: 9, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  const qs = [
    "SELECT 문법은 왜 저렇게 길까? — oneselect 규칙(17장)이 SELECT의 모든 절을 한 번에 — 선택 절은 _opt 비단말로",
    "파서를 손으로 쓰면 안 되나? — 600상태짜리 표를 손으로 유지할 수 없다(9장), 하강 파서는 좌재귀 금지(58장)",
    "문법에 버그가 나면? — 테스트가 잡는다: fuzzcheck가 변종 SQL로 파서를 두들긴다(14주)",
    "SQLite에 다른 문법(예: RETURNING)은 어떻게 들어오나? — parse.y에 규칙 추가 = 오늘 시연과 같은 길(릴리스 노트로 확인)"
  ];
  qs.forEach(function (q, i) {
    const y = 2.4 + i * 0.98;
    card(s, M, y, 12.13, 0.84, C.inkCard, C.inkSoft);
    s.addText(q, { x: M + 0.28, y: y, w: 11.6, h: 0.84, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.12, margin: 0 });
  });
  s.addNotes("다크 예비 2 — 남는 시간 Q&A 유도용. 각 질문 뒤 괄호가 오늘 몇 장으로 답되는지. RETURNING은 3.54.1 parse.y에 실제 존재(1108~1109줄 upsert) — 실례로 소개.");
})();

p.writeFile({ fileName: "../decks/week05.pptx" }).then(function () {
  console.log("week05 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
