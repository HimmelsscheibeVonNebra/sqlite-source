// week05_sqlite_3.54.1.pptx — 5주: 파서와 Lemon (62장)
// 발죽·숫자는 전부 version-3.54.1 실측 (upstream/ 트리: src/parse.y, build/parse.c, tool/lemon.c, tool/lempar.c, src/sqliteInt.h, main.mk)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "5주 — 파서와 Lemon";
const T = 69, WK = "5주/15";
const PC = LAYERS[2].c; // Parser 계층색 0D9488

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("5주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("파서와 Lemon —\n문법이 코드를 낳는 자리", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("parse.y 는 문법이 아니라 \"문법 + 각 규칙에서 할 C 코드\"다 — 파서는 트리를 만들 뿐 의미는 모른다", { x: MAR, y: 4.45, w: 11.5, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 토크나이저 · TK_ 상수 · 변경 1호 패치(토큰은 되지만 파싱은 안 됨)", { x: MAR, y: 5.02, w: 9.5, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("핵심 메시지: parse.y = 문법 + 액션. 담당 계층 ③ Parser ● (②◐ ④◐). 지난주 실패를 오늘 채운다.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 파서와 Lemon", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 5, {
    note: "Ⅲ ③ Parser ● (② 토크나이저 ◐ · ④ 코드 생성 ◐) — 지난주 실패(새 키워드 = syntax error)를 오늘 '문법 1줄'로 채운다",
    agenda: ["문법 기초", "parse.y", "트리", "parse.c", "Lemon 도구", "시연 2호", "정리"],
    inherit: "지난주 인계: 토큰 배열 · TK_ 상수 · 변경 1호 패치 → 오늘 마침표 · 오늘의 인계: 예시 쿼리의 Select 트리 그림(기준 그림 3호)",
  });
  s.addNotes("5/15주 · Ⅱ 위→아래(2/5). 4주 키워드가 오늘 문법을 얻는다. 29장 트리 그림은 6주에 재사용.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "문법이 C 코드를 낳는 순간 — 파서는 트리만 만들 뿐, 의미는 아직 모른다", beats: [["왜 생성기","LALR(1)과 Lemon 선택의 이유"],["parse.y","문법+액션 코드의 이중성"],["Select 트리","예시 쿼리가 노드 7개짜리 나무로"],["시연 2호","규칙 1줄 → 지난주 키워드가 문법이 된다"],["다음 주","트리의 이름을 번호로 — 코드 생성"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 왜 파서 생성기인가 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: '왜 파서 생성기인가', bridge: '토큰 배열만 손에 넣은 상태다', q: '토큰의 나열을 어떻게 구조로 만드나?', n: 4, total: T, weekLabel: WK });
}

// ---------- S3 왜 파서를 손으로 안 쓰나 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "왜 파서를 손으로 안 쓰나", n: 5, total: T, weekLabel: WK });
  s.addText("412", { x: MAR, y: 1.7, w: 4.4, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("개의 규칙 — version-3.54.1 실측", { x: MAR + 0.05, y: 3.05, w: 4.4, h: 0.38, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  s.addText("build/parse.c #define YYNRULE (412) · YYNSTATE (600)", { x: MAR + 0.05, y: 3.43, w: 4.8, h: 0.3, fontFace: MONO, fontSize: 10.5, color: C.primMid, margin: 0 });
  rows3(p, s, [
    { lead: "조합의 폭발", desc: "SELECT 하나에도 WITH·합성·윈도우까지 — if-else 사다리로는 412개 규칙의 조합을 다룰 수 없다" },
    { lead: "유지보수", desc: "문법은 25년간 계속 자란다(parse.y 첫 머리글 2001-09-15) — 손 파서는 고칠 때마다 전체 재검증" },
    { lead: "생성기가 답", desc: "문법과 액션을 적으면 표를 기계가 계산 — 사람은 규칙만 읽는다" },
  ], { x: 5.5, y: 1.72, w: 7.35, rowH: 1.28 });
  band(p, s, "\"문법을 데이터로\" — 파서의 본체는 코드가 아니라 표다 (6장)", { y: 5.75 });
  s.addNotes("412규칙/600상태 실측. parse.y %include 축복문 날짜 2001-09-15도 실측.");
}

// ---------- S4 문법 기초 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "문법 기초 — 종결기호와 비종결기호", n: 6, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.35, size: 13,
    header: "src/parse.y : 규칙 · v3.54.1",
    lines: [
      "cmd ::= select(X).                  /* 520행 */",
      "select(A) ::= selectnowith(A).      /* 614행 */",
      "selectnowith(A) ::= oneselect(A).   /* 621행 */",
      "expr(A) ::= term(A).                /* 1182행 */",
      "term(A) ::= STRING(X).              /* 1200행 */",
    ],
    hl: [4],
    note: "왼쪽(비종결기호) ::= 오른쪽(종결기호·비종결기호 혼합) — 규칙을 따라 내려가면 결국 토큰만 남는다",
  });
  card(p, s, { x: MAR, y: 4.75, w: 6.0, h: 1.7, fill: C.tint, title: "종결기호 = 토큰", body: "SELECT · STRING · PLUS … 대문자\n4주의 TK_ 상수 187종이 정확히 이것 (parse.c YYNTOKEN)", tY: 4.95, ts: 15 });
  card(p, s, { x: 6.8, y: 4.75, w: 6.03, h: 1.7, fill: C.tint2, title: "비종결기호 = 규칙의 이름", body: "cmd · select · expr · term … 소문자\n규칙이 reduce되면 이 이름의 값(A)이 만들어진다", tY: 4.95, ts: 15 });
  s.addNotes("4주 TK_가 종결기호라는 점이 오늘의 접점. 라인 번호는 전부 실측.");
}

// ---------- S5 shift / reduce (T2, 3컷 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "shift / reduce — 쌓고, 줄인다", n: 7, total: T, weekLabel: WK });
  const cuts = [
    { t: "컷 1 · shift", fill: C.tint, lines: ["스택     [ 1 ]", "입력     + 2 …", "", "표가 말했다:", "  \"INTEGER 이면 push\"", "  → 토큰 1을 스택으로"] },
    { t: "컷 2 · shift 후 reduce", fill: C.tint, lines: ["스택     [ 1  PLUS  2 ]", "규칙     term ::= INTEGER", "", "표가 말했다:", "  \"스택 위가 규칙과 같으면", "  줄여라\" → 2가 term(2)로"] },
    { t: "컷 3 · reduce + 액션", fill: C.accentSoft, lines: ["스택     [ expr  PLUS  expr ]", "규칙     expr ::= expr PLUS expr", "", "액션 코드 실행:", "  Expr(TK_PLUS) 노드 조립", "  좌우를 pLeft·pRight로 — 트리 완성"] },
  ];
  cuts.forEach((cut, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.72, w: 3.95, h: 3.5, rectRadius: 0.08, fill: { color: cut.fill }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(cut.t, { x: x + 0.22, y: 1.9, w: 3.5, h: 0.4, fontFace: F, fontSize: 15.5, bold: true, color: C.primDeep, margin: 0 });
    const runs = [];
    cut.lines.forEach((ln) => runs.push({ text: ln.length ? ln : " ", options: { color: C.text, bold: ln.startsWith("액션") || ln.startsWith("표가"), breakLine: true } }));
    s.addText(runs, { x: x + 0.22, y: 2.42, w: 3.55, h: 2.7, fontFace: MONO, fontSize: 11.5, valign: "top", margin: 0, lineSpacingMultiple: 1.16 });
    if (i < 2) arrow(p, s, x + 3.97, 3.47, x + 4.19, 3.47, { width: 2.5 });
  });
  band(p, s, "동작은 이 두 개뿐 — 6,338줄 parse.c도 결국 이 표를 돌리는 드라이버다 (33장)", { y: 5.55 });
  s.addNotes("1+2로 3컷 애니메이션. 컷3의 액션이 곧 트리 조립 — 18~20장에서 실측 발죽으로 재회.");
}

// ---------- S6 상태 테이블 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "상태 테이블 — LR 파서의 본체는 표", n: 8, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7,
    head: ["상태 \\ 토큰", "INTEGER", "PLUS", "SEMI  ;", "$ 끝"],
    colW: [3.2, 2.28, 2.28, 2.28, 2.29],
    rows: [
      ["0 (시작)", "s3", "—", "—", "—"],
      ["3", "r(term ::= INTEGER)", "—", "—", "—"],
      ["…", "…", "s104", "r(cmd ::= select)", "accept"],
    ],
    rowH: 0.5, fs: 12.5,
  });
  s.addText("예시 구조 — 실제 표는 build/parse.c 의 yy_action[] 2,379칸 (YY_ACTTAB_COUNT 실측, 33장)", { x: MAR, y: 4.4, w: 12.33, h: 0.32, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 4.85, w: 6.0, h: 1.6, fill: C.tint, title: "s = shift", body: "그 토큰을 스택에 쌓고 상태로 이동\n번호는 새 상태 번호(0~599)", tY: 5.05, ts: 15 });
  card(p, s, { x: 6.8, y: 4.85, w: 6.03, h: 1.6, fill: C.tint2, title: "r = reduce", body: "그 규칙으로 스택을 줄이고 액션 실행\n번호는 규칙 번호(0~411)", tY: 5.05, ts: 15 });
  s.addText("\"상태×입력 → 동작\" — 파서를 표 하나로 데이터화한 것이 LR 구문분석", { x: MAR, y: 6.55, w: 12.33, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  s.addNotes("표 값은 구조 예시임을 명시. 상태 600·규칙 412·칸 2,379은 실측.");
}

// ---------- S7 LALR(1) (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "LALR(1) — lookahead 하나로 결정", n: 9, total: T, weekLabel: WK });
  const gens = [
    ["LR(0)", "다음 토큰 안 봄", "표는 작지만 충돌투성이", C.tint2],
    ["SLR(1)", "FOLLOW 집합으로 판단", "그래도 남는 충돌", C.tint2],
    ["LR(1)", "상태마다 정밀 lookahead", "정확하지만 상태 수 폭발", C.tint2],
    ["LALR(1)", "LR(1)의 같은 코어 상태 병합", "정확성 대부분 + 표 크기 절충", C.accentSoft],
  ];
  gens.forEach((g, i) => {
    const x = MAR + (i % 2) * 6.3, y = 1.75 + Math.floor(i / 2) * 1.85;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 6.03, h: 1.65, rectRadius: 0.08, fill: { color: g[3] }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(g[0], { x: x + 0.25, y: y + 0.18, w: 2.6, h: 0.45, fontFace: MONO, fontSize: 17, bold: true, color: C.primDeep, margin: 0 });
    s.addText(g[1], { x: x + 0.25, y: y + 0.68, w: 5.5, h: 0.4, fontFace: F, fontSize: 13.5, bold: true, color: C.text, margin: 0 });
    s.addText(g[2], { x: x + 0.25, y: y + 1.1, w: 5.5, h: 0.4, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  });
  band(p, s, "SQLite 실측: 412개 규칙 → 상태 600개 — lookahead 1개로 SQL 문법 전체가 들어간다 (47장)", { y: 5.75 });
  s.addNotes("LALR = Look-Ahead LR. yacc와 같은 계열 — 다음 장이 왜 Lemon인지.");
}

// ---------- S8 충돌(conflict) (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "충돌(conflict) — 표의 한 칸에 동작 두 개", n: 10, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "shift/reduce 충돌", desc: "같은 칸에 shift와 reduce가 동시에 당첨 — 대표 원인: 이항+단항 연산자, if-else 같은 매달린 문법" },
    { lead: "reduce/reduce 충돌", desc: "서로 다른 두 규칙이 같은 칸에서 reduce 주장 — 보통 문법 자체가 중복 정의된 신호" },
    { lead: "해결 수단", desc: "우선순위·결합성 선언(15장 실측)으로 shift/reduce는 기계적 해결 — reduce/reduce는 설계를 고쳐야" },
  ], { rowH: 1.05 });
  codePanel(p, s, {
    y: 5.3, h: 1.35, size: 12,
    header: "lemon 경고 메시지 (구조) — tool/lemon.c 1905행 · parse.out",
    lines: [
      "4 parsing conflicts.                                  /* stderr — nconflict>0일 때만 */",
      "   reduce       104    ** Parsing conflict **         /* parse.out 상세 보고 */",
    ],
    hl: [0],
  });
  s.addNotes("lemon.c:1905 '%d parsing conflicts.' 실측. 상세는 parse.out 파일 — 38장에서 읽는 법.");
}

// ---------- S9 yacc 대신 Lemon (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "yacc 대신 Lemon — 요구사항이 도구를 만들었다", n: 11, total: T, weekLabel: WK });
  const feats = [
    ["재진입성", "%extra_context", "전역변수 없이 문맥 전달 —\n스레드마다 파서를 돌려도 안전 (13장)", C.tint],
    ["토큰 소유권", "%destructor", "파싱 중 에러가 나도 스택의\n트리 조각을 전부 회수 — 누수 0 (14장)", C.tint],
    ["에러 복구", "yyerrcnt = 3", "에러 후 토큰 3개 성공이면\n다시 정상 파싱 — 다음 문장 실행 (43장)", C.tint],
  ];
  feats.forEach((ft, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.8, w: 3.95, h: 3.15, rectRadius: 0.08, fill: { color: ft[3] }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(ft[0], { x: x + 0.25, y: 2.02, w: 3.45, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.primDeep, margin: 0 });
    s.addText(ft[1], { x: x + 0.25, y: 2.6, w: 3.45, h: 0.4, fontFace: MONO, fontSize: 14, bold: true, color: C.accentText, margin: 0 });
    s.addText(ft[2], { x: x + 0.25, y: 3.12, w: 3.45, h: 1.6, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.2 });
  });
  band(p, s, "세 기능 전부 SQLite의 실제 요구사항 — libc 없는 세계·임베디드에서 살아남는 조건 (작성자 직접 제작)", { y: 5.45 });
  s.addNotes("lemon은 범용 LALR 생성기(tool/lemon.c 6,074줄). yyerrcnt=3은 parse.c:6271 실측.");
}

// ---------- S10 요약 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 기초 이론", type: "T2", title: "이론 파트 요약 — 한 문장", n: 12, total: T, weekLabel: WK });
  s.addText("\"문법 + 액션 코드를 주면\n기계가 표를 뽑아준다\"", { x: MAR, y: 1.85, w: 9.5, h: 1.9, fontFace: F, fontSize: 36, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.15 });
  const trio = [
    ["parse.y", "문법 + 액션 (사람이 쓴다)", C.tint],
    ["lemon", "표 계산 (tool/lemon.c)", C.tint],
    ["parse.c", "표 + 드라이버 (생성물)", C.accentSoft],
  ];
  trio.forEach((t, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.15, w: 3.95, h: 1.5, rectRadius: 0.08, fill: { color: t[2] }, shadow: shadow() });
    s.addText(t[0], { x: x + 0.25, y: 4.35, w: 3.45, h: 0.45, fontFace: MONO, fontSize: 17, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.25, y: 4.88, w: 3.45, h: 0.4, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.97, 4.9, x + 4.19, 4.9, { width: 2.5 });
  });
  band(p, s, "이 3형제를 지금부터 실측 발죽으로 만난다 — 11장부터 parse.y 안으로", { y: 6.0 });
  s.addNotes("이론 10장 마무리. 11~20장 parse.y, 23~31장 트리, 33~41장 생성물.");
}

// ---------- D2 섹션: parse.y 읽기 — 문법+액션 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "parse.y 읽기 — 문법+액션", bridge: "생성기를 쓰기로 했다", q: "입력 파일 parse.y에는 무엇이 적히나?", n: 13, total: T, weekLabel: WK });
}

// ---------- S11 parse.y 개관 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "parse.y 개관 — 소스이자 문서", n: 14, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 4.6, size: 12,
    header: "src/parse.y : 머리부터 · v3.54.1 (2,173줄)",
    lines: [
      "%include {              /* 1행 — 생성물 머리에 복사되는 C */",
      "  ...(축복문 주석)...",
      "}                       /* 23행 */",
      "%stack_size        50   /* 25행 */",
      "%token_prefix TK_       /* 31행 */",
      "%token_type {Token}     /* 36행 */",
      "%extra_context {Parse *pParse}   /* 41행 */",
      "%syntax_error { ... }   /* 45행 */",
      "%name sqlite3Parser     /* 59행 */",
      "",
      "// ———— 여기부터 규칙부 ————",
      "input ::= cmdlist.      /* 166행 — 첫 규칙 */",
      "cmd ::= select(X).      /* 520행 */",
      "term(A) ::= STRING(X).  /* 1200행 */",
    ],
    hl: [10, 11],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "선언부 (1~165행)", body: "lemon 지시어들 — 오늘 12~15장이\n하나씩", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.4, w: 4.38, h: 1.6, fill: C.tint, title: "규칙부 (166~2173행)", body: "문법 ::= 과 { 액션 C 코드 }의 반복", tY: 3.6, ts: 14.5 });
  card(p, s, { x: 8.45, y: 5.1, w: 4.38, h: 1.6, fill: C.accentSoft, title: "%include 액션 블록 6곳", body: "537·1143·1253·1391·1667·2161행\n헬퍼 C 함수들이 문법 사이에 산다", tY: 5.3, ts: 14.5 });
  s.addNotes("parse.y는 문법이자 문서 — 규칙 순서가 SQL 문법의 목차. %include 라인 6곳 실측.");
}

// ---------- S12 %token_prefix (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "%token_prefix TK_ — 4주 토크나이저와의 접점", n: 15, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.5, size: 13,
    header: "src/parse.y : 29~37행 · v3.54.1",
    lines: [
      "// All token codes are small integers with #defines",
      "// that begin with \"TK_\"",
      "%token_prefix TK_",
      "",
      "// The type of the data attached to each token is Token.",
      "%token_type {Token}",
      "%default_type {Token}",
    ],
    hl: [2],
    note: "문법의 종결기호가 전부 TK_SELECT·TK_PLUS 코드로 번역된다",
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 4.85, w: 5.5, h: 0.85, rectRadius: 0.07, fill: { color: LAYERS[1].c }, shadow: shadow() });
  s.addText("tokenize.c : sqlite3GetToken()", { x: MAR, y: 4.85, w: 5.5, h: 0.85, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.33, y: 4.85, w: 5.5, h: 0.85, rectRadius: 0.07, fill: { color: PC }, shadow: shadow() });
  s.addText("build/parse.h : #define TK_* 187종", { x: 7.33, y: 4.85, w: 5.5, h: 0.85, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 6.15, 5.27, 7.31, 5.27, { width: 2.5 });
  s.addText("같은 상수", { x: 5.9, y: 4.95, w: 1.55, h: 0.3, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "생성기가 뽑은 parse.h를 tokenize.c가 include — 두 계층이 이름으로 계약한다 (TK_INTEGER=156 실측)", { y: 6.1 });
  s.addNotes("4주 keywordhash와의 접점 완성. TK_INTEGER=156은 build/parse.h 실측.");
}

// ---------- S13 %extra_context (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "%extra_context — 전역 상태 없는 재진입", n: 16, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.3, size: 13,
    header: "src/parse.y : 38~41행 · v3.54.1",
    lines: [
      "// An extra argument to the constructor for the parser,",
      "// which is available to all actions.",
      "%extra_context {Parse *pParse}",
    ],
    hl: [2],
  });
  codePanel(p, s, {
    y: 3.35, h: 2.1, size: 12,
    header: "build/parse.c : yy_reduce 서명 (3804행~) — 41행 선언의 반영 · v3.54.1",
    lines: [
      "static YYACTIONTYPE yy_reduce(",
      "  yyParser *yypParser,         /* The parser */",
      "  unsigned int yyruleno,       /* Number of the rule by which to reduce */",
      "  int yyLookahead,             /* Lookahead token, or YYNOCODE if none */",
      "  sqlite3ParserTOKENTYPE yyLookaheadToken",
      "  sqlite3ParserCTX_PDECL                   /* %extra_context */",
      "){",
    ],
    hl: [5],
    note: "모든 액션이 pParse를 자연스럽게 보는 구조 — static 전역이 하나도 없다",
  });
  band(p, s, "문법 파일의 지시어 한 줄이 생성물 수천 줄의 구조를 결정한다 — 재진입의 비결", { y: 6.05 });
  s.addNotes("parse.c:3804-3810 실측 발죽. pParse는 파싱+코드생성 공유 사무실(2주 17장).");
}

// ---------- S14 %type / %destructor (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "%type과 %destructor — 심볼에 타입과 장례식", n: 17, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.75, size: 12.5,
    header: "src/parse.y : %type / %destructor 선언 · v3.54.1",
    lines: [
      "%type select {Select*}                                      /* 530행 */",
      "%destructor select {sqlite3SelectDelete(pParse->db, $$);}",
      "%type expr {Expr*}                                          /* 1138행 */",
      "%destructor expr {sqlite3ExprDelete(pParse->db, $$);}",
      "%type selcollist {ExprList*}",
      "%destructor selcollist {sqlite3ExprListDelete(pParse->db, $$);}",
      "%type seltablist {SrcList*}",
      "%destructor seltablist {sqlite3SrcListDelete(pParse->db, $$);}",
    ],
    hl: [3],
    note: "$$ = 규칙 왼쪽 심볼의 값 — 에러로 버릴 때 이 함수를 불러 회수한다",
  });
  card(p, s, { x: MAR, y: 4.85, w: 6.0, h: 1.6, fill: C.tint, title: "%type 95개 (grep 실측)", body: "심볼별 값 타입 — expr은 Expr*, select는 Select*\n액션에서 A·X·Y 라벨로 주고받는다", tY: 5.05, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.85, w: 6.03, h: 1.6, fill: C.tint2, title: "%destructor 54개 (grep 실측)", body: "파싱 도중 에러가 나면 스택 위 조각들이 전부 회수 —\n\"에러가 나도 누수 없음\"의 근거 (46장)", tY: 5.05, ts: 14.5 });
  s.addNotes("95/54는 grep -c 실측. $$ 문법은 lemon 고유 표기.");
}

// ---------- S15 우선순위와 결합성 (T2, ➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T2", title: "우선순위와 결합성 — 1+2*3의 비밀", n: 18, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.65, size: 12.5,
    header: "src/parse.y : 309~321행 · v3.54.1",
    lines: [
      "%left OR.",
      "%left AND.",
      "%right NOT.",
      "%left IS MATCH LIKE_KW BETWEEN IN ISNULL NOTNULL NE EQ.",
      "%left GT LE LT GE.",
      "%right ESCAPE.",
      "%left BITAND BITOR LSHIFT RSHIFT.",
      "%left PLUS MINUS.",
      "%left STAR SLASH REM.",
      "%left CONCAT PTR.",
      "%left COLLATE.",
      "%right BITNOT.",
      "%nonassoc ON.",
    ],
    hl: [7, 8],
  });
  band(p, s, "아래 줄일수록 강하다 — PLUS보다 STAR가 아래: 1+2*3이 \"(1+2)*3\"으로 reduce되지 않는 이유", { y: 5.55 });
  s.addText("➕ 확장: 곱셈용 규칙을 따로 만들지 않는다 — 우선순위 13줄이 규칙 폭발을 막는다 (expr 규칙은 한 쌍으로 충분, 18장)", { x: MAR, y: 6.3, w: 12.33, h: 0.5, fontFace: F, fontSize: 12.5, color: C.accentText, margin: 0 });
  s.addNotes("➕표시 계획 반영: 규칙 폭발 방지 관점 강조. %nonassoc = 결합 금지.");
}

// ---------- S16 규칙 발죽 ① cmd ::= select (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "규칙 발죽 ① — cmd ::= select: 문장의 시작", n: 19, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.85, size: 12.5,
    header: "src/parse.y : 규칙 · v3.54.1 (166~177행, 520행)",
    lines: [
      "input ::= cmdlist.                                  /* 166행 */",
      "cmdlist ::= cmdlist ecmd.",
      "ecmd ::= cmdx SEMI.",
      "cmdx ::= cmd.    { sqlite3FinishCoding(pParse); }   /* 177행 */",
      "        ...",
      "cmd ::= select(X).  {                               /* 520행 */",
      "  SelectDest dest = {SRT_Output, 0, 0, 0, 0, 0, 0};",
      "  if( (pParse->db->mDbFlags & DBFLAG_EncodingFixed)!=0",
      "   || sqlite3ReadSchema(pParse)==SQLITE_OK",
      "  ){",
      "    sqlite3Select(pParse, X, &dest);    /* 코드 생성기 호출! */",
      "  }",
      "  sqlite3SelectDelete(pParse->db, X);   /* 트리 회수 */",
      "}",
    ],
    hl: [3, 10],
    note: "input→cmdlist→ecmd→cmdx→cmd — 5단 사다리를 내려와 cmd가 실제 문장, SEMI(;)가 문장의 끝",
  });
  band(p, s, "여기서 트리(X)를 만들지 않는다 — 이미 만들어진 트리를 코드 생성기에 넘기고 바로 지운다 (40장)", { y: 6.15 });
  s.addNotes("5단 사다리와 X 라벨 주목. sqlite3FinishCoding = 점진 코드생성의 마침표(44장).");
}

// ---------- S17 규칙 발죽 ② select ::= (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "규칙 발죽 ② — select ::= …: SELECT의 뼈대", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.9, size: 12,
    header: "src/parse.y : 규칙 · v3.54.1 (609~654행)",
    lines: [
      "select(A) ::= WITH wqlist(W) selectnowith(X).   /* 609행 */",
      "                 {A = attachWithToSelect(pParse,X,W);}",
      "select(A) ::= selectnowith(A). {                /* 614행 */",
      "  Select *p = A;",
      "  if( p ){ parserDoubleLinkSelect(pParse, p); }",
      "}",
      "selectnowith(A) ::= oneselect(A).               /* 621행 */",
      "selectnowith(A) ::= selectnowith(A) multiselect_op(Y) oneselect(Z).",
      "                 { /* UNION·EXCEPT·INTERSECT 합성 */ }",
      "oneselect(A) ::= SELECT distinct(D) selcollist(W) from(X) where_opt(Y)",
      "                 groupby_opt(P) having_opt(Q)",
      "                 orderby_opt(Z) limit_opt(L). {  /* 651행 */",
      "  A = sqlite3SelectNew(pParse,W,X,Y,P,Q,Z,D,L);",
      "}",
    ],
    hl: [9, 12],
    note: "oneselect 하나가 SELECT 절 8개(selcollist·from·where·groupby·having·orderby·limit·distinct)를 싹 모은다",
  });
  band(p, s, "SQL 절 순서 = 규칙 기호 순서 — 문법을 읽으면 SELECT 문법서가 그대로 보인다", { y: 6.2 });
  s.addNotes("핵심 규칙 651행. 각 *_opt가 비면 0을 돌려주는 별도 규칙(예: where_opt, 1008행).");
}

// ---------- S18 규칙 발죽 ③ expr PLUS (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "규칙 발죽 ③ — expr ::= expr PLUS expr: 노드 조립", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 4.0, size: 11.5,
    header: "src/parse.y : 규칙 · v3.54.1 (1355~1367행)",
    lines: [
      "expr(A) ::= expr(A) AND expr(Y).        {A=sqlite3ExprAnd(pParse,A,Y);}",
      "expr(A) ::= expr(A) OR(OP) expr(Y).     {A=sqlite3PExpr(pParse,@OP,A,Y);}",
      "expr(A) ::= expr(A) LT|GT|GE|LE(OP) expr(Y).",
      "                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}",
      "expr(A) ::= expr(A) EQ|NE(OP) expr(Y).  {A=sqlite3PExpr(pParse,@OP,A,Y);}",
      "expr(A) ::= expr(A) BITAND|BITOR|LSHIFT|RSHIFT(OP) expr(Y).",
      "                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}",
      "expr(A) ::= expr(A) PLUS|MINUS(OP) expr(Y).      /* 1361행 */",
      "                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}",
      "expr(A) ::= expr(A) STAR|SLASH|REM(OP) expr(Y).",
      "                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}",
      "expr(A) ::= expr(A) CONCAT(OP) expr(Y). {A=sqlite3PExpr(pParse,@OP,A,Y);}",
    ],
    hl: [6, 7],
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 1.85, fill: C.tint, title: "라벨 (A) (X) (Y)", body: "심볼마다 붙는 이름 — reduce 순간\n액션에서 값을 주고받는 창구\n@OP는 그 토큰의 TK_ 코드", tY: 1.82, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.62, w: 4.38, h: 2.0, fill: C.accentSoft, title: "A-overwrites 관용구", body: "3.54.1은 좌측 재사용 형태:\nexpr(A) ::= expr(A) PLUS expr(Y)\n왼쪽 A 슬롯에 결과를 되돌려 쓴다\n— 스택 메모리 절약 트릭", tY: 3.82, ts: 14.5 });
  band(p, s, "sqlite3PExpr(db, op, pLeft, pRight) — 이 한 호출이 Expr 노드 하나를 만든다 (23장)", { y: 6.0 });
  s.addNotes("계획의 expr(X) PLUS expr(Y) 형태가 3.54.1에선 A-재사용+다중 선택(|) 형태 — 실측 원문 그대로 발죽.");
}

// ---------- S19 규칙 발죽 ④ 리프 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "규칙 발죽 ④ — 리프: ID / INTEGER / STRING", n: 22, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 4.2, size: 12,
    header: "src/parse.y : 규칙 · v3.54.1 (334행, 1182~1209행)",
    lines: [
      "expr(A) ::= term(A).                              /* 1182행 */",
      "expr(A) ::= LP expr(X) RP. {A = X;}",
      "expr(A) ::= idj(X). {A=tokenExpr(pParse,TK_ID,X);}  /* 1183행 */",
      "%token_class idj  ID|INDEXED|JOIN_KW.            /* 334행 */",
      "term(A) ::= NULL|FLOAT|BLOB(X). {A=tokenExpr(pParse,@X,X);}",
      "term(A) ::= STRING(X).          {A=tokenExpr(pParse,@X,X);}",
      "term(A) ::= INTEGER(X). {                          /* 1201행 */",
      "  int iValue;",
      "  if( sqlite3GetInt32(X.z, &iValue)==0 ){",
      "    A = sqlite3ExprAlloc(pParse->db, TK_INTEGER, &X, 0);",
      "  }else{",
      "    A = sqlite3ExprInt32(pParse->db, iValue);",
      "  }",
      "  ...",
      "}",
    ],
    hl: [2, 9],
    note: "트리의 잎 — INTEGER는 32비트에 들면 값(iValue)으로, 아니면 문자열(zToken)로: 같은 노드에 두 방식 (24장)",
  });
  s.addNotes("idj = ID|INDEXED|JOIN_KW 토큰 클래스(334행). @X = 그 토큰의 TK 코드 재사용.");
}

// ---------- S20 액션 코드 = C (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T3", title: "액션 코드는 C다 — 여기서 트리가 만들어진다", n: 23, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 4.15, size: 12,
    header: "src/parse.y : %include 액션 블록 (1143행~) · v3.54.1",
    lines: [
      "/* Construct a new Expr object from a single token */",
      "static Expr *tokenExpr(Parse *pParse, int op, Token t){",
      "  Expr *p = sqlite3DbMallocRawNN(pParse->db,",
      "                                 sizeof(Expr)+t.n+1);",
      "  if( p ){",
      "    p->op = (u8)op;          /* 노드 종류 = TK_ 코드 */",
      "    p->flags = EP_Leaf;",
      "    p->pLeft = p->pRight = 0;",
      "    p->u.zToken = (char*)&p[1];  /* 토큰 문자열을 노드 뒤에 */",
      "    memcpy(p->u.zToken, t.z, t.n);",
      "    p->u.zToken[t.n] = 0;",
      "    ...",
      "  }",
      "  return p;",
      "}",
    ],
    hl: [5, 8],
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 1.95, fill: C.tint, title: "reduce 순간에 실행", body: "{ } 안의 C는 yy_reduce의\ncase 문으로 전개된다 (34장)\n— 파싱과 트리 조립이 동시에", tY: 1.82, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.72, w: 4.38, h: 2.05, fill: C.tint2, title: "sizeof(Expr)+t.n+1", body: "노드와 토큰 문자열을\n한 덩어리로 할당 — malloc 횟수\n절약, 캐시 지역성 (2주 47장)", tY: 3.92, ts: 14.5 });
  s.addNotes("tokenExpr 전체는 1143행 %include 블록에. 주석 일부는 요약 번역 표기.");
}

// ---------- D3 섹션: 트리의 자료구조 — Expr·Select (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: '트리의 자료구조 — Expr·Select', bridge: '규칙이 액션을 낳는 걸 봤다', q: '액션의 산물인 트리는 무엇으로 되어 있나?', n: 24, total: T, weekLabel: WK });
}

// ---------- S21 파서는 트리만 만든다 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리", type: "T2", title: "파서는 트리만 만든다 — 의미는 모른다", n: 25, total: T, weekLabel: WK });
  s.addText("Expr(TK_ID, \"b\")", { x: MAR, y: 1.8, w: 6.2, h: 0.5, fontFace: MONO, fontSize: 20, bold: true, color: C.primDeep, margin: 0 });
  rows3(p, s, [
    { lead: "아는 것", desc: "철자 \"b\"가 TK_ID 종결기호였다는 것 — 트리 노드 하나를 만들어 u.zToken에 복사" },
    { lead: "모르는 것", desc: "\"b\"가 테이블 t의 컬럼인지, 별칭인지, 함수인지 — iTable=0 · iColumn=0인 채로 남는다" },
    { lead: "그래서 다음 주가 있다", desc: "이름 해석(lookupName)이 숫자를 채우고 명령어를 뿌린다 — 6주 코드 생성의 먹잇감" },
  ], { x: 6.8, y: 1.85, w: 6.03, rowH: 1.35 });
  band(p, s, "\"SELECT b FROM t\"의 b가 컬럼임을 아는 순간은 파서가 아니라 코드 생성기의 순간이다", { y: 6.15 });
  s.addNotes("30장 확대 그림에서 iTable/iColumn=0 확인. 6주에 같은 그림이 해석 후로 바뀐다.");
}

// ---------- S22 parse.y 규칙 수 감각 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.y", type: "T2", title: "규칙 수 감각 — 실측 숫자 8개", n: 26, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7,
    head: ["항목", "실측값", "출처"],
    colW: [4.2, 2.9, 5.23],
    rows: [
      ["parse.y 전체", "2,173줄", "wc -l src/parse.y"],
      ["규칙 수", "412", "parse.c #define YYNRULE"],
      ["파서 상태 수", "600", "parse.c #define YYNSTATE"],
      ["토큰(종결기호) 수", "187", "parse.c #define YYNTOKEN"],
      ["동작 표 칸 수", "2,379", "parse.c #define YY_ACTTAB_COUNT"],
      ["액션 있는 규칙", "348", "parse.c #define YYNRULE_WITH_ACTION"],
      ["%type / %destructor", "95 / 54", "grep -c 실측"],
      ["생성물 parse.c", "6,338줄", "wc -l build/parse.c"],
    ],
    rowH: 0.47, fs: 12,
  });
  band(p, s, "2,173줄의 문법이 6,338줄의 표로 — 사람이 읽을 파일은 항상 parse.y 쪽이다", { y: 6.1 });
  s.addNotes("전부 version-3.54.1 빌드 트리 실측. parse.y가 문서로 읽히는 이유.");
}

// ---------- S23 Expr 구조체 (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리 구조체", type: "T3+T4", title: "struct Expr — 트리의 노드 하나", n: 27, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 3.35, size: 12,
    header: "src/sqliteInt.h : struct Expr (3071행~) · v3.54.1",
    lines: [
      "struct Expr {",
      "  u8 op;                 /* Operation performed by this node */",
      "  char affExpr;          /* affinity, or RAISE type */",
      "  u8 op2;                /* secondary opcode uses */",
      "  u32 flags;             /* Various flags.  EP_* */",
      "  union {",
      "    char *zToken;          /* Token value. Zero terminated */",
      "    int iValue;            /* if EP_IntValue */",
      "  } u;",
      "  Expr *pLeft;           /* Left subnode */",
      "  Expr *pRight;          /* Right subnode */",
      "  ...",
      "};",
    ],
    hl: [1, 9, 10],
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 1.6, fill: C.tint, title: "op = TK_*", body: "TK_PLUS · TK_EQ · TK_ID …\n노드의 종류가 곧 연산", tY: 1.82, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.37, w: 4.38, h: 1.6, fill: C.tint2, title: "좌우 자식 포인터", body: "pLeft · pRight — 이 두 개로\n어떤 이항식이든 트리가 된다", tY: 3.57, ts: 14.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.4, y: 5.3, w: 2.5, h: 0.68, rectRadius: 0.07, fill: { color: PC }, shadow: shadow() });
  s.addText("Expr  op=TK_PLUS", { x: 5.4, y: 5.3, w: 2.5, h: 0.68, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.9, y: 6.2, w: 2.3, h: 0.62, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
  s.addText("pLeft: Expr(1)", { x: 2.9, y: 6.2, w: 2.3, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.1, y: 6.2, w: 2.3, h: 0.62, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
  s.addText("pRight: Expr(2)", { x: 8.1, y: 6.2, w: 2.3, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  arrow(p, s, 5.9, 6.0, 4.6, 6.18, { width: 2 });
  arrow(p, s, 7.4, 6.0, 8.7, 6.18, { width: 2 });
  s.addNotes("2주 20장 약속 이행 — op/pLeft/pRight/u 공용체 확장. 하단 미니 트리가 T4 요소.");
}

// ---------- S24 Expr의 u 공용체 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리 구조체", type: "T3", title: "Expr의 공용체 3개 — 하나의 구조체, 여러 인생", n: 28, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 3.9, size: 11.5,
    header: "src/sqliteInt.h : struct Expr — 공용체 부분 · v3.54.1",
    lines: [
      "  union {                   /* u */",
      "    char *zToken;           /* Token value. Zero terminated */",
      "    int iValue;             /* Non-negative integer if EP_IntValue */",
      "  } u;",
      "  union {                   /* x */",
      "    ExprList *pList;        /* op = IN, EXISTS, SELECT, CASE, */",
      "    Select *pSelect;        /*   FUNCTION, BETWEEN */",
      "  } x;",
      "  union {                   /* y */",
      "    Table *pTab;            /* TK_COLUMN: Table containing column */",
      "    Window *pWin;           /* EP_WinFunc: Window/Filter defn */",
      "    int nReg;               /* TK_NULLS: Number of registers */",
      "    struct { int iAddr; int regReturn; } sub;",
      "  } y;",
    ],
    hl: [1, 4, 9],
    note: "같은 struct Expr가 리터럴(u)·함수 호출(x)·컬럼 참조(y)를 모두 표현한다",
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 1.6, fill: C.tint, title: "왜 공용체인가", body: "노드마다 필요한 정보가 다르다 —\n노드 종류(op)별로 한 조각만 쓴다", tY: 1.82, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.32, w: 4.38, h: 1.6, fill: C.tint2, title: "트릭: EP_TokenOnly", body: "flags에 따라 하위 필드 자체를\n할당하지 않는다 — 토큰 전용 노드는\nu까지만 존재", tY: 3.52, ts: 14.5 });
  band(p, s, "\"문법 하나에 구조체 하나\"가 아니다 — Expr 하나가 표현식 전부를 흡수한다", { y: 6.15 });
  s.addNotes("u/zToken·x/pList·y/pTab. EP_TokenOnly·EP_Reduced 절약 트릭(3130행대 주석).");
}

// ---------- S25 ExprList (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리 구조체", type: "T3+T4", title: "struct ExprList — 결과 목록과 ORDER BY", n: 29, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 3.5, size: 12,
    header: "src/sqliteInt.h : struct ExprList (3271행~) · v3.54.1",
    lines: [
      "struct ExprList {",
      "  int nExpr;             /* Number of expressions on the list */",
      "  int nAlloc;            /* Number of a[] slots allocated */",
      "  struct ExprList_item {",
      "    Expr *pExpr;            /* The parse tree for this expression */",
      "    char *zEName;           /* Token associated with this expression */",
      "    struct { u8 sortFlags;   /* KEYINFO_ORDER_* flags */",
      "      unsigned eEName :2;    /* Meaning of zEName */",
      "      ...",
      "    } fg;",
      "  } a[FLEXARRAY];        /* One slot for each expression */",
      "};",
    ],
    hl: [4, 5],
    note: "Expr의 배열이 아니라 Expr 포인터의 배열 — 목록 자체는 얕은 껍데기",
  });
  s.addText("SELECT b, a+1, 42", { x: 8.45, y: 1.75, w: 4.4, h: 0.4, fontFace: MONO, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.45, y: 2.3, w: 4.38, h: 0.72, rectRadius: 0.06, fill: { color: PC }, shadow: shadow() });
  s.addText("ExprList  nExpr=3", { x: 8.45, y: 2.3, w: 4.38, h: 0.72, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.white, margin: 0 });
  ["a[0] b", "a[1] a+1", "a[2] 42"].forEach((t, i) => {
    const y = 3.24 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.75, y, w: 3.78, h: 0.62, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
    s.addText(t + "  → Expr", { x: 8.95, y, w: 3.4, h: 0.62, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
    arrow(p, s, 10.64, 3.04, 10.64, y + 0.01, { width: 1.5, color: C.primMid });
  });
  band(p, s, "SELECT 절 · ORDER BY · GROUP BY가 전부 이 리스트 — zEName이 \"AS 별명\" 자리", { y: 6.05 });
  s.addNotes("FLEXARRAY 가변 배열. sortFlags는 ORDER BY 방향 — 9주 정렬의 씨앗.");
}

// ---------- S26 SrcList (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리 구조체", type: "T3+T4", title: "struct SrcList — FROM 절의 모든 것", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 3.6, size: 12,
    header: "src/sqliteInt.h : struct SrcList (3457행~) · struct SrcItem (3393행~) · v3.54.1",
    lines: [
      "struct SrcList {",
      "  int nSrc;             /* Number of tables or subqueries in FROM */",
      "  u32 nAlloc;           /* Number of entries allocated in a[] */",
      "  SrcItem a[FLEXARRAY]; /* One entry for each identifier */",
      "};",
      "",
      "struct SrcItem {",
      "  char *zName;      /* Name of the table */",
      "  char *zAlias;     /* The \"B\" part of a \"A AS B\" phrase */",
      "  Table *pSTab;     /* Table object for zName */",
      "  ...               /* jointype 비트플래그 · 인덱스 힌트 등 */",
      "};",
    ],
    hl: [3, 8],
    note: "테이블 하나도 이 리스트로 — FROM이 없으면 nSrc=0인 빈 리스트",
  });
  s.addText("FROM t AS x JOIN v ON …", { x: 8.45, y: 1.75, w: 4.4, h: 0.4, fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.45, y: 2.3, w: 4.38, h: 0.72, rectRadius: 0.06, fill: { color: PC }, shadow: shadow() });
  s.addText("SrcList  nSrc=2", { x: 8.45, y: 2.3, w: 4.38, h: 0.72, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.6, y: 3.3, w: 4.08, h: 0.95, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
  s.addText("a[0]: zName=\"t\" zAlias=\"x\"\n     jointype=JT_INNER", { x: 8.8, y: 3.38, w: 3.7, h: 0.8, fontFace: MONO, fontSize: 10.5, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.6, y: 4.45, w: 4.08, h: 0.95, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
  s.addText("a[1]: zName=\"v\"\n     jointype=JT_INNER · pOn=…", { x: 8.8, y: 4.53, w: 3.7, h: 0.8, fontFace: MONO, fontSize: 10.5, bold: true, color: C.primDeep, margin: 0 });
  arrow(p, s, 10.64, 3.04, 10.64, 3.28, { width: 1.5, color: C.primMid });
  band(p, s, "JOIN·서브쿼리·테이블 함수까지 전부 SrcItem — 조인 정보가 이미 트리에 있다 (9주)", { y: 6.1 });
  s.addNotes("SrcItem가 이름·별명·조인 플래그·Table 포인터까지. pSTab 채워지는 건 6주.");
}

// ---------- S27 Select (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리 구조체", type: "T3+T4", title: "struct Select — SELECT 문 하나", n: 31, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 4.35, size: 11.5,
    header: "src/sqliteInt.h : struct Select (3629행~) · v3.54.1",
    lines: [
      "struct Select {",
      "  u8 op;                 /* One of: TK_UNION TK_ALL TK_INTERSECT ... */",
      "  LogEst nSelectRow;     /* Estimated number of result rows */",
      "  u32 selFlags;          /* Various SF_* values */",
      "  int iLimit, iOffset;   /* Memory registers holding LIMIT counters */",
      "  u32 selId;             /* Unique identifier number */",
      "  ExprList *pEList;      /* The fields of the result */",
      "  SrcList *pSrc;         /* The FROM clause */",
      "  Expr *pWhere;          /* The WHERE clause */",
      "  ExprList *pGroupBy;    /* The GROUP BY clause */",
      "  Expr *pHaving;         /* The HAVING clause */",
      "  ExprList *pOrderBy;    /* The ORDER BY clause */",
      "  Select *pPrior;        /* Prior select in a compound statement */",
      "  ...",
      "};",
    ],
    hl: [6, 7, 8],
    note: "SELECT의 각 절이 포인터 필드 하나씩 — 비면 0 (2주 '필드 5개' 약속의 확장)",
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 1.75, fill: C.tint, title: "오늘 볼 5개", body: "pEList(결과) · pSrc(FROM)\npWhere(조건) · pOrderBy(정렬)\n+ op(합성 연산)", tY: 1.82, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.52, w: 4.38, h: 1.6, fill: C.tint2, title: "규칙 ↔ 필드 대응", body: "oneselect의 selcollist·from·\nwhere_opt가 그대로 필드로 — 17장 회수", tY: 3.72, ts: 14.5 });
  card(p, s, { x: 8.45, y: 5.27, w: 4.38, h: 1.6, fill: C.accentSoft, title: "iLimit=iOffset=0", body: "LIMIT 없음 — 레지스터 번호는\n생성기가 배정", tY: 5.45, ts: 13.5 });
  s.addNotes("3.54.1에는 selId·iLimit/iOffset도 있다(실측). 17장 규칙과 필드 1:1 대응 강조.");
}

// ---------- S28 Select 남은 필드 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리 구조체", type: "T2", title: "Select의 남은 필드 — 스친만 남긴다", n: 32, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "pGroupBy · pHaving", desc: "집계 — 6주 SELECT 코드 생성에서 만난다" },
    { lead: "pLimit · pWith · pWin", desc: "LIMIT 절 · CTE(WITH) · 윈도우 함수 — 각자 등장 주차에" },
    { lead: "pPrior · pNext", desc: "UNION 합성의 이중 연결 — compound select의 뼈대" },
  ], { rowH: 1.25 });
  band(p, s, "\"스친만\" 규칙 — 오늘의 어휘는 pEList·pSrc·pWhere (+Expr 4필드) 로 압축", { y: 5.6 });
  s.addNotes("2주 '필드 5개' 원칙의 반복. 각 필드는 담당 주차에 재등장.");
}

// ---------- S29 예시 쿼리의 Select 트리 (T4, 기준 그림 3호)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리", type: "T4", title: "SELECT b FROM t WHERE a=2 — 트리 완성", n: 33, total: T, weekLabel: WK });
  s.addText("SELECT b FROM t WHERE a = 2;", { x: 2.0, y: 1.28, w: 9.33, h: 0.36, align: "center", fontFace: MONO, fontSize: 14.5, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.87, y: 1.78, w: 3.6, h: 1.28, rectRadius: 0.08, fill: { color: PC }, shadow: shadow() });
  s.addText("Select", { x: 5.1, y: 1.94, w: 3.2, h: 0.42, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("pEList · pSrc · pWhere\npOrderBy = 0 · op = 0", { x: 5.1, y: 2.38, w: 3.2, h: 0.6, fontFace: MONO, fontSize: 10.5, color: "D8F0EC", margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.55, y: 3.62, w: 2.95, h: 1.1, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("ExprList", { x: 0.75, y: 3.72, w: 2.6, h: 0.36, fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  s.addText("nExpr=1 · a[0]", { x: 0.75, y: 4.1, w: 2.6, h: 0.32, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.7, y: 3.62, w: 2.95, h: 1.1, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("SrcList", { x: 4.9, y: 3.72, w: 2.6, h: 0.36, fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
  s.addText("nSrc=1 · a[0]", { x: 4.9, y: 4.1, w: 2.6, h: 0.32, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.85, y: 3.62, w: 3.95, h: 1.1, rectRadius: 0.07, fill: { color: C.accentSoft }, line: { color: C.accent, width: 1.5 }, shadow: shadow() });
  s.addText("Expr  op=TK_EQ", { x: 9.05, y: 3.72, w: 3.6, h: 0.36, fontFace: MONO, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  s.addText("pLeft · pRight (30장 확대)", { x: 9.05, y: 4.1, w: 3.6, h: 0.32, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  arrow(p, s, 5.2, 3.08, 2.0, 3.6, { width: 2 });
  s.addText("pEList", { x: 2.7, y: 3.14, w: 1.0, h: 0.28, fontFace: MONO, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 6.67, 3.08, 6.17, 3.6, { width: 2 });
  s.addText("pSrc", { x: 6.45, y: 3.14, w: 0.9, h: 0.28, fontFace: MONO, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 8.15, 3.08, 10.8, 3.6, { width: 2 });
  s.addText("pWhere", { x: 9.0, y: 3.14, w: 1.1, h: 0.28, fontFace: MONO, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.55, y: 5.32, w: 2.95, h: 1.1, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  s.addText("Expr  op=TK_ID", { x: 0.75, y: 5.42, w: 2.6, h: 0.36, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  s.addText("u.zToken=\"b\"", { x: 0.75, y: 5.8, w: 2.6, h: 0.32, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.7, y: 5.32, w: 2.95, h: 1.1, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  s.addText("SrcItem a[0]", { x: 4.9, y: 5.42, w: 2.6, h: 0.36, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  s.addText("zName=\"t\" · pSTab=0", { x: 4.9, y: 5.8, w: 2.6, h: 0.32, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.2, y: 5.32, w: 2.3, h: 1.1, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  s.addText("Expr  op=TK_ID", { x: 8.38, y: 5.42, w: 2.0, h: 0.36, fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  s.addText("u.zToken=\"a\"\niTable=0 iColumn=0", { x: 8.38, y: 5.78, w: 2.0, h: 0.6, fontFace: MONO, fontSize: 9.5, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.72, y: 5.32, w: 2.11, h: 1.1, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  s.addText("Expr TK_INTEGER", { x: 10.88, y: 5.42, w: 1.85, h: 0.36, fontFace: MONO, fontSize: 11, bold: true, color: C.primDeep, margin: 0 });
  s.addText("u.zToken=\"2\"", { x: 10.88, y: 5.8, w: 1.85, h: 0.32, fontFace: MONO, fontSize: 9.5, color: C.muted, margin: 0 });
  arrow(p, s, 2.0, 4.74, 2.0, 5.3, { width: 2 });
  s.addText("a[0].pExpr", { x: 2.1, y: 4.86, w: 1.6, h: 0.28, fontFace: MONO, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 6.17, 4.74, 6.17, 5.3, { width: 2 });
  s.addText("a[0]", { x: 6.27, y: 4.86, w: 0.9, h: 0.28, fontFace: MONO, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 9.9, 4.74, 9.35, 5.3, { width: 2 });
  s.addText("pLeft", { x: 8.6, y: 4.86, w: 0.9, h: 0.28, fontFace: MONO, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 11.8, 4.74, 11.78, 5.3, { width: 2 });
  s.addText("pRight", { x: 11.9, y: 4.86, w: 1.0, h: 0.28, fontFace: MONO, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
  s.addText("화살표는 전부 실제 필드 이름 — 기준 그림 3호 (6주에 '해석 후'로 다시 등장)", { x: MAR, y: 6.58, w: 12.33, h: 0.3, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  s.addNotes("기준 그림 3호. b·t·a는 아직 문자일 뿐(iTable=0). 58장에서 축소 재생.");
}

// ---------- S30 트리 확대 WHERE a=2 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리", type: "T4", title: "확대 — WHERE a=2: Expr(TK_EQ) 하나", n: 34, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.57, y: 1.75, w: 4.2, h: 1.55, rectRadius: 0.08, fill: { color: C.accentSoft }, line: { color: C.accent, width: 1.5 }, shadow: shadow() });
  s.addText("Expr  op=TK_EQ", { x: 4.82, y: 1.92, w: 3.7, h: 0.42, fontFace: MONO, fontSize: 15, bold: true, color: C.accentText, margin: 0 });
  s.addText("u.zToken = 0 (없음) · pLeft ↓ · pRight ↓\nreduce: expr(A) ::= expr(A) EQ|NE(OP) expr(Y)", { x: 4.82, y: 2.38, w: 3.8, h: 0.8, fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.0, y: 4.05, w: 3.6, h: 1.8, rectRadius: 0.08, fill: { color: C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("Expr  op=TK_ID", { x: 1.25, y: 4.22, w: 3.1, h: 0.4, fontFace: MONO, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
  s.addText("u.zToken = \"a\"\niTable = 0 · iColumn = 0\n(아직 어느 컬럼인지 모름)", { x: 1.25, y: 4.66, w: 3.2, h: 1.05, fontFace: MONO, fontSize: 11, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.73, y: 4.05, w: 3.6, h: 1.8, rectRadius: 0.08, fill: { color: C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("Expr  op=TK_INTEGER", { x: 8.98, y: 4.22, w: 3.2, h: 0.4, fontFace: MONO, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
  s.addText("u.zToken = \"2\"\n(32비트면 u.iValue=2 로)\n리터럴 — 해석이 필요 없다", { x: 8.98, y: 4.66, w: 3.2, h: 1.05, fontFace: MONO, fontSize: 11, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  arrow(p, s, 5.3, 3.32, 2.8, 4.03, { width: 2.5 });
  s.addText("pLeft", { x: 3.55, y: 3.5, w: 1.0, h: 0.3, fontFace: MONO, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 8.05, 3.32, 10.5, 4.03, { width: 2.5 });
  s.addText("pRight", { x: 9.0, y: 3.5, w: 1.1, h: 0.3, fontFace: MONO, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "\"a\"의 iTable·iColumn은 아직 0 — 6주 lookupName이 커서 번호와 컬럼 번호를 채운다", { y: 6.2 });
  s.addNotes("29장 WHERE 부분 확대. 6주에 같은 그림이 숫자가 채워진 판으로 재생(제작 메모).");
}

// ---------- S31 노드 수 세기 (T2, ➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 트리", type: "T2", title: "노드 수 세기 — 7개", n: 35, total: T, weekLabel: WK });
  s.addText("7", { x: MAR, y: 1.7, w: 2.2, h: 1.5, fontFace: F, fontSize: 84, bold: true, color: C.prim, margin: 0 });
  s.addText("개 — 예시 쿼리 트리 전체", { x: MAR + 0.05, y: 3.2, w: 4.5, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "구성", desc: "Select 1 + ExprList 1 + SrcList 1 + Expr 4 (b·=·a·2) — SrcItem는 SrcList 안의 배열" },
    { lead: "왜 세는가", desc: "\"작아서 전부 읽을 수 있다\" — 15주 내내 쓸 기준 쿼리니 만족히 알아두면 된다" },
    { lead: "➕ 직접 확인", desc: "트리 종류는 4가지뿐 — gdb로 pEList부터 한 칸씩 내려가 보는 과제 (61장)" },
  ], { x: 4.9, y: 1.75, w: 7.95, rowH: 1.35 });
  band(p, s, "대형 쿼리도 결국 이 노드 종류의 반복 — 종류는 오늘 전부 배웠다", { y: 6.1 });
  s.addNotes("➕확장: gdb 탐색은 과제로. 노드 종류 = Expr·ExprList·SrcList·Select 4가지뿐.");
}

// ---------- D4 섹션: 생성물 parse.c와 lemon.c (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: "생성물 parse.c와 lemon.c", bridge: "트리(Select)의 모습을 알았다", q: "parse.c 안에서 실제로 무슨 일이 나는가?", n: 36, total: T, weekLabel: WK });
}

// ---------- S32 읽을 수는 있지만 고치지 않는다 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.c", type: "T2", title: "\"읽을 수는 있지만 고치지 않는다\"", n: 37, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "parse.c는 생성물", desc: "6,338줄 전부 기계 계산 — 손대면 재생성 순간 사라진다 (1주 원칙)" },
    { lead: "고칠 곳은 언제나 parse.y", desc: "문법은 .y에서, 드라이버는 lempar.c에서 — parse.c 안에 우리 코드는 없다" },
    { lead: "그럼 왜 읽나", desc: "디버깅용 지식 — 충돌 보고(38장)와 액션 전개(34장)를 이해하면 문법 설계 실수가 보인다" },
  ], { rowH: 1.25 });
  band(p, s, "이제부터 33~41장은 parse.c를 '여는' 것이지 '정독하는' 것이 아니다", { y: 5.6 });
  s.addNotes("32~41장 전환 슬라이드. 읽기 목적 = 생성 메커니즘 이해.");
}

// ---------- S33 yy_action[] (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.c", type: "T3", title: "yy_action[] — 상태×입력 표의 실체", n: 38, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 3.6, size: 11.5,
    header: "build/parse.c : yy_action[] (707행~) · v3.54.1",
    lines: [
      "static const YYACTIONTYPE yy_action[] = {",
      " /*     0 */   134,  131,  238,  290,  290, 1353,  593, 1332,",
      " /*    10 */   593, 1315,  593,    7,  593, 1353,  590,  593,",
      " /*    20 */  1566,  134,  131,  238, 1318,  541,  478,  477,",
      " /*    30 */    84,   84, 1005,  303,   84,   84,   51,   51,",
      " /*    40 */    84,   84,  498,  141,  142,   93,  442, 1254,",
      "      ...        /* 총 2,379칸 — YY_ACTTAB_COUNT */",
      "};",
    ],
    hl: [1],
    note: "5장의 개념 표가 이 배열이다 — lemon이 계산해 숫자로 심어 놓음",
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 1.6, fill: C.tint, title: "0 ~ 599", body: "이동(shift) — 목적지 상태 번호", tY: 1.82, ts: 14 });
  card(p, s, { x: 8.45, y: 3.32, w: 4.38, h: 1.6, fill: C.tint2, title: "1282 ~ 1693", body: "환원(reduce) — 1282를 빼면 규칙 번호", tY: 3.52, ts: 14 });
  card(p, s, { x: 8.45, y: 5.02, w: 4.38, h: 1.6, fill: C.accentSoft, title: "1279 / 1280", body: "에러 / accept — 두 특별 동작", tY: 5.22, ts: 14 });
  s.addText("범위 근거: parse.c #define YYNSTATE 600 · YY_MIN_REDUCE 1282 · YY_MAX_REDUCE 1693 (실측)", { x: MAR, y: 6.68, w: 12.33, h: 0.24, fontFace: F, fontSize: 10, color: C.muted, margin: 0 });
  s.addNotes("숫자 범위 규칙(#define 610~621행) 실측. 867~1278은 shift+reduce 결합 동작.");
}

// ---------- S34 yy_shift / yy_reduce (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.c", type: "T3", title: "yy_shift() / yy_reduce() — 이동과 환원", n: 39, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 4.35, size: 11.5,
    header: "build/parse.c : 2925행 / 3804행 · v3.54.1",
    lines: [
      "static void yy_shift(                    /* 2925행 */",
      "  yyParser *yypParser, YYACTIONTYPE yyNewState,",
      "  YYCODETYPE yyMajor, sqlite3ParserTOKENTYPE yyMinor",
      "){",
      "  yyStackEntry *yytos;",
      "  yypParser->yytos++;          /* 스택 push */",
      "  ...",
      "}",
      "static YYACTIONTYPE yy_reduce(           /* 3804행 */",
      "  yyParser *yypParser, unsigned int yyruleno, ...",
      "){",
      "  switch( yyruleno ){         /* 규칙 번호 → case */",
      "    /* parse.y의 {액션}이 case 0~411로 전개 */",
      "  }",
      "}",
    ],
    hl: [5, 11],
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 2.1, fill: C.tint, title: "yy_shift = push", body: "토큰과 새 상태를 스택에 쌓는다\n스택 부족 시 yyGrowStack로 확장\n(초기 50칸 — parse.y %stack_size)", tY: 1.82, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.87, w: 4.38, h: 2.1, fill: C.tint2, title: "yy_reduce = case 전개", body: "규칙 번호별 switch — 5장 그림의\n'줄이기' + 액션 실행이 여기\n트리 조립이 일어나는 현장", tY: 4.07, ts: 14.5 });
  s.addNotes("shift는 10줄짜리 단순 push, reduce는 2,300줄짜리 거대 switch(액션 전개). 대비가 포인트.");
}

// ---------- S35 sqlite3Parser() 메인 루프 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · parse.c", type: "T3", title: "sqlite3Parser() — 3주가 부르던 바로 그 함수", n: 40, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.9, size: 11.5,
    header: "build/parse.c : sqlite3Parser (6120행~) · v3.54.1",
    lines: [
      "void sqlite3Parser(void *yyp, int yymajor,",
      "                   sqlite3ParserTOKENTYPE yyminor){",
      "  while(1){ /* Exit by \"break\" */",
      "    yyact = yy_find_shift_action((YYCODETYPE)yymajor,yyact);",
      "    if( yyact >= YY_MIN_REDUCE ){           /* 환원 */",
      "      unsigned int yyruleno = yyact - YY_MIN_REDUCE;",
      "      yyact = yy_reduce(yypParser,yyruleno,",
      "                        yymajor,yyminor ...);",
      "    }else if( yyact <= YY_MAX_SHIFTREDUCE ){ /* 이동 */",
      "      yy_shift(yypParser,yyact,(YYCODETYPE)yymajor,yyminor);",
      "      break;              /* 토큰 하나 소비 — 다음 호출 대기 */",
      "    }else if( yyact==YY_ACCEPT_ACTION ){ ...; return; }",
      "    else{ /* YY_ERROR_ACTION — 42장 에러 경로 */ }",
      "  }",
      "}",
    ],
    hl: [3, 9],
    note: "호출자: sqlite3RunParser (tokenize.c 600행) — 토큰 1개를 얻을 때마다 한 번 호출 (tokenize.c 713행)",
  });
  band(p, s, "토큰 1개씩 밀어 넣는(push) 방식 — 파서가 토크나이저를 당기는(pull) 게 아니라 그 반대", { y: 6.2 });
  s.addNotes("3주 RunParser 추적의 본체. while(1) 안 4갈래(reduce/shift/accept/error) 구조 암기.");
}

// ---------- S36 lemon.c 구조만 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · Lemon 도구", type: "T2", title: "tool/lemon.c — 구조만 본다 (6,074줄)", n: 41, total: T, weekLabel: WK });
  const stages = [
    { t: "① 파일 읽기", fn: "Parse(&lem)", d: "parse.y를 읽어 규칙·심볼\n목록으로 — 3082행", ln: "lemon.c:1809 호출" },
    { t: "② 상태 계산", fn: "FindStates → FindActions", d: "LR 상태·lookahead·동작표\n계산하고 압축·재정렬", ln: "1852~1878행" },
    { t: "③ 표 출력", fn: "ReportTable()", d: "lempar.c 틀에 표를 끼워\nparse.c·parse.h 생성 — 4422행", ln: "1885행" },
  ];
  stages.forEach((st, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 3.95, h: 2.9, rectRadius: 0.08, fill: { color: i === 2 ? C.accentSoft : C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(st.t, { x: x + 0.25, y: 2.05, w: 3.45, h: 0.42, fontFace: F, fontSize: 16.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(st.fn, { x: x + 0.25, y: 2.52, w: 3.45, h: 0.38, fontFace: MONO, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
    s.addText(st.d, { x: x + 0.25, y: 2.98, w: 3.45, h: 1.1, fontFace: F, fontSize: 12, color: C.muted, margin: 0, lineSpacingMultiple: 1.18 });
    s.addText(st.ln, { x: x + 0.25, y: 4.3, w: 3.45, h: 0.3, fontFace: MONO, fontSize: 10.5, color: C.primMid, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.97, 3.3, x + 4.19, 3.3, { width: 3 });
  });
  codePanel(p, s, {
    y: 5.15, h: 1.3, size: 11.5,
    header: "tool/lemon.c : main() 안 계산 파이프라인 (1841행~) · v3.54.1",
    lines: [
      "FindRulePrecedences(&lem); FindFirstSets(&lem); FindStates(&lem);",
      "FindLinks(&lem); FindFollowSets(&lem); FindActions(&lem);",
      "CompressTables(&lem); ResortStates(&lem); ReportTable(&lem, ...);",
    ],
    hl: [2],
  });
  s.addNotes("lemon.c도 정독 대상 아님 — 3단 구조와 함수 이름만. 전부 main() 실측 라인.");
}

// ---------- S37 lempar.c 템플릿 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · Lemon 도구", type: "T2", title: "tool/lempar.c — parse.c의 원형(템플릿)", n: 42, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.2, size: 12,
    header: "tool/lempar.c : 12~16행 머리 주석 · v3.54.1",
    lines: [
      "** Driver template for the LEMON parser generator.",
      "**",
      "** The \"lemon\" program processes an LALR(1) input grammar file,",
      "** then uses this template to construct a parser.  The \"lemon\"",
      "** program inserts text at each \"%%\" line.",
    ],
    hl: [2, 3],
    note: "%% 표시 자리에 계산된 표를 끼워 넣고 Parse 접두사를 %name(sqlite3Parser)으로 바꾼다",
  });
  const eq = [
    { t: "lempar.c\n1,097줄", d: "드라이버 틀\n(while 루프·스택)", fill: C.tint },
    { t: "+ 표", d: "yy_action 등\n2,379칸+보조표", fill: C.tint },
    { t: "+ %include 액션", d: "parse.y의 C 블록\n(tokenExpr 등)", fill: C.tint },
    { t: "= parse.c\n6,338줄", d: "생성물 — git에 없음\n빌드 시 만들어짐", fill: C.accentSoft },
  ];
  eq.forEach((b, i) => {
    const x = MAR + i * 3.13;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.3, w: 2.95, h: 1.8, rectRadius: 0.08, fill: { color: b.fill }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(b.t, { x: x + 0.2, y: 4.46, w: 2.55, h: 0.68, fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, margin: 0, lineSpacingMultiple: 1.05 });
    s.addText(b.d, { x: x + 0.2, y: 5.24, w: 2.55, h: 0.8, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  });
  band(p, s, "생성물 분해 그림 — 36장 3단계와 이 등식이 이번 주 이해의 열쇠 (제작 메모)", { y: 6.25 });
  s.addNotes("lempar.c 머리 주석 실측 인용. parse.c = 틀+표+액션 분해 등식.");
}

// ---------- S38 충돌 보고 읽기 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · Lemon 도구", type: "T2", title: "충돌 보고 읽는 법 — 시연 2호에서 목격 예정", n: 43, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.35, size: 12,
    header: "충돌 시 lemon 출력 (구조 예시) — tool/lemon.c 1905행 · build/parse.out",
    lines: [
      "$ ./lemon -S parse.y",
      "3 parsing conflicts.              /* stderr — 1905행 실측 형식 */",
      "$ grep -n 'Parsing conflict' parse.out | head -2",
      "555:   shift  104   ** Parsing conflict **   /* 상태 번호는 예시 */",
      "555:   reduce 212   ** Parsing conflict **",
    ],
    hl: [1, 3],
    note: "parse.out은 상태별 상세 보고서 — 어떤 상태·어떤 두 동작이 싸웠는지",
  });
  card(p, s, { x: MAR, y: 4.6, w: 6.0, h: 1.6, fill: C.tint, title: "충돌이 있으면", body: "lemon 종료 코드 1 (1909행)\n— make가 실패한다, 조용히 넘어가지 않음", tY: 4.8, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.6, w: 6.03, h: 1.6, fill: C.tint2, title: "우선순위로 해결", body: "shift/reduce는 %left·%right가 판정(15장)\nreduce/reduce는 문법을 다시 설계해야", tY: 4.8, ts: 14.5 });
  band(p, s, "55장 시연 ⑤에서 우선순위 누락 패치로 이 보고를 직접 만들어 본다", { y: 6.3 });
  s.addNotes("메시지 형식은 lemon.c:1905/3512/3516행 실측, 상태 번호는 구조 예시임을 표기.");
}

// ---------- S39 재생성 방법 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · Lemon 도구", type: "T2", title: "재생성 방법 — make가 parse.c를 다시 만들 때", n: 44, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.9, size: 12.5,
    header: "main.mk : 1468~1474행 · v3.54.1",
    lines: [
      "# Rules to build parse.c and parse.h - the outputs of lemon.",
      "parse.h:        parse.c",
      "parse.c:        $(TOP)/src/parse.y lemon$(B.exe)",
      "        ./lemon$(B.exe) $(OPT_FEATURE_FLAGS) $(OPTS) -S parse.y",
    ],
    hl: [2, 3],
    note: "의존성 2개: parse.y 와 lemon 바이너리 — 둘 중 하나가 바뀌면 재생성",
  });
  card(p, s, { x: MAR, y: 4.0, w: 6.0, h: 1.6, fill: C.tint, title: "git 트리에 parse.c는 없다", body: "버전 관리 대상은 parse.y뿐\nbuild/parse.c는 빌드 산출물 (2주 회상)", tY: 4.2, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.0, w: 6.03, h: 1.6, fill: C.tint2, title: "시연 2호의 절차", body: "parse.y 수정 → make → lemon 재실행\n→ 새 parse.c로 재빌드 (53장)", tY: 4.2, ts: 14.5 });
  band(p, s, "생성물 재생성 경험 자체가 이번 주 시연 목표다 — 62장 기록으로 남긴다", { y: 6.05 });
  s.addNotes("main.mk 규칙 실측. 명령줄은 Makefile 원문 그대로.");
}

// ---------- S40 액션에서 코드생성으로 (T3+T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 연결", type: "T3+T2", title: "액션이 코드 생성기를 부른다 — 6주로 가는 다리", n: 45, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 2.9, size: 12,
    header: "src/parse.y : 520행 액션 (16장 재인용) · v3.54.1",
    lines: [
      "cmd ::= select(X).  {",
      "  SelectDest dest = {SRT_Output, 0, 0, 0, 0, 0, 0};",
      "  if( ... sqlite3ReadSchema(pParse)==SQLITE_OK ){",
      "    sqlite3Select(pParse, X, &dest);",
      "  }",
      "  sqlite3SelectDelete(pParse->db, X);",
      "}",
    ],
    hl: [3],
    note: "reduce가 끝난 트리 X를 들고 sqlite3Select()로 — 정의는 select.c (6주 본무대)",
  });
  const flow = [["cmd ::= select", C.tint], ["트리 X 완성", C.tint], ["sqlite3Select()", PC], ["Vdbe 명령어", LAYERS[4].c]];
  flow.forEach((f, i) => {
    const x = MAR + i * 3.13;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.95, w: 2.95, h: 1.15, rectRadius: 0.08, fill: { color: f[1] }, shadow: shadow() });
    s.addText(f[0], { x: x + 0.1, y: 4.95, w: 2.75, h: 1.15, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: f[1] === C.tint ? C.primDeep : C.white, margin: 0 });
    if (i < 3) arrow(p, s, x + 2.97, 5.52, x + 3.11, 5.52, { width: 2.5 });
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 2.9, fill: C.tint2, title: "왜 reduce 안에서 부르나", tY: 1.82, ts: 14 });
  s.addText("파싱이 끝날 때까지 기다리지\n않는다 — 문장 단위로 즉시\n코드 생성 (44~45장)\n\nsqlite3Select는 select.c의 심장\n— 다음 주 내용", { x: 8.67, y: 2.42, w: 3.94, h: 1.9, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  band(p, s, "parse.y의 { } 는 문법과 코드생성의 접착면 — 6주 첫 장에서 이 호출을 따라 들어간다", { y: 6.3 });
  s.addNotes("16장 발죽 재인용. 파서→코드생성 계층 경계를 액션이 넘는다.");
}

// ---------- S41 파서 주간 정리 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 정리", type: "T4", title: "파서 주간 한 장 그림 — 문법에서 트리까지", n: 46, total: T, weekLabel: WK });
  const steps = [
    { t: "parse.y", d: "문법 + 액션 C\n2,173줄 · 사람이 쓴다", fill: C.tint },
    { t: "lemon", d: "상태·동작 계산\n3단계 (36장)", fill: C.tint },
    { t: "parse.c", d: "표 + 드라이버\n6,338줄 · 생성물", fill: C.accentSoft },
    { t: "reduce 액션", d: "yy_reduce의 case\nsqlite3PExpr 등", fill: C.tint },
    { t: "Expr·Select\n트리", d: "노드 7개 (29장)\n— 의미는 아직 0", fill: PC },
  ];
  steps.forEach((st, i) => {
    const x = MAR + i * 2.49;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.3, w: 2.36, h: 2.15, rectRadius: 0.09, fill: { color: st.fill }, shadow: shadow() });
    s.addText(st.t, { x: x + 0.16, y: 2.48, w: 2.05, h: 0.66, fontFace: MONO, fontSize: 13, bold: true, color: st.fill === PC ? C.white : C.primDeep, margin: 0, lineSpacingMultiple: 1.0 });
    s.addText(st.d, { x: x + 0.16, y: 3.2, w: 2.05, h: 1.1, fontFace: F, fontSize: 11, color: st.fill === PC ? "D8F0EC" : C.muted, margin: 0, lineSpacingMultiple: 1.18 });
    if (i < 4) arrow(p, s, x + 2.38, 3.37, x + 2.47, 3.37, { width: 2.5 });
  });
  s.addText("→ 다음 주: 이 트리가 sqlite3Select로 들어가 이름이 번호로, 트리가 명령어로 바뀐다", { x: MAR, y: 4.95, w: 12.33, h: 0.38, align: "center", fontFace: F, fontSize: 13.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "기준 그림: parse.y → lemon → parse.c → 액션 → 트리 — 5주 전체가 이 화살표 하나", { y: 5.85 });
  s.addNotes("주간 요약 다이어그램. 각 상자 아래 번호는 해당 슬라이드 참조.");
}

// ---------- D5 섹션: 에러와 공유 객체 Parse (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: '에러와 공유 객체 Parse', bridge: '생성물까지 열어봤다', q: '문법이 틀리면 무슨 일이 나나?', n: 47, total: T, weekLabel: WK });
}

// ---------- S42 %syntax_error (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T3", title: "%syntax_error — 에러 메시지가 태어나는 곳", n: 48, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.3, size: 12.5,
    header: "src/parse.y : 45~53행 · v3.54.1",
    lines: [
      "%syntax_error {",
      "  UNUSED_PARAMETER(yymajor);  /* Silence some compiler warnings */",
      "  if( TOKEN.z[0] ){",
      "    parserSyntaxError(pParse, &TOKEN);",
      "  }else{",
      "    sqlite3ErrorMsg(pParse, \"incomplete input\");",
      "  }",
      "}",
    ],
    hl: [3, 5],
    note: "TOKEN = 문제를 일으킨 바로 그 토큰 — \"near ...: syntax error\"의 '...'가 여기서 온다",
  });
  term(p, s, {
    y: 4.5, h: 1.35, size: 13,
    lines: [
      "sqlite> SELECT 1 + ;",
      "Parse error: near \";\": syntax error",
      "sqlite> SELECT 1 +",
      "Parse error: incomplete input",
    ],
  });
  band(p, s, "빈 토큰이면 \"incomplete input\" — 문장이 덜 끝난 것과 문법 틀린 것을 구분한다", { y: 6.15 });
  s.addNotes("셸 메시지 두 종류가 한 블록에서 갈림 — 4주 '에러 메시지 진화'의 끝.");
}

// ---------- S43 에러 후에도 계속 읽기 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T2", title: "에러 후에도 계속 읽는다 — 회복의 3-토큰 규칙", n: 49, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.4, size: 12,
    header: "build/parse.c : 에러 복구 경로 (6268행~, 요약) · v3.54.1",
    lines: [
      "yy_shift(yypParser,yyact,YYERRORSYMBOL,yyminor); /* 6268행 */",
      "      ...   /* 스택을 되감아 error 심볼을 받는 상태로 */",
      "yypParser->yyerrcnt = 3;        /* 6271행 — 3개 토큰 유예 */",
      "      ...   /* 이후 토큰 3개가 무사히 shift되면 재개 */",
    ],
    hl: [2],
    note: "에러 토큰을 문법의 일부처럼 shift — 회복 문법이 문법 파일에 없어도 lempar.c가 표준 동작",
  });
  card(p, s, { x: MAR, y: 4.6, w: 6.0, h: 1.6, fill: C.tint, title: "셸 경험과 연결", body: "한 줄이 틀려도 다음 줄이 실행된다 —\n스크립트 전체가 한 번에 죽지 않는 이유", tY: 4.8, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.6, w: 6.03, h: 1.6, fill: C.tint2, title: "왜 3개인가", body: "너무 짧으면 같은 자리에서 연속 에러 —\nyyerrcnt가 이를 막는다 (errorhit)", tY: 4.8, ts: 14.5 });
  band(p, s, "에러 복구도 생성기가 제공하는 기능 — parse.y는 회복 규칙을 적지 않는다", { y: 6.3 });
  s.addNotes("yyerrcnt=3은 parse.c 6271행 실측. YYERRORSYMBOL shift 6268행.");
}

// ---------- S44 Parse가 파싱·코드생성을 공유 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T2", title: "Parse — 파싱과 코드생성의 공유 사무실", n: 50, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.62, w: 7.7, h: 2.9, size: 12,
    header: "src/sqliteInt.h : struct Parse (2주 17장 재인용) · v3.54.1",
    lines: [
      "struct Parse {",
      "  sqlite3 *db;       /* The main database structure */",
      "  char *zErrMsg;     /* An error message */",
      "  Vdbe *pVdbe;       /* An engine for executing bytecode */",
      "  ...",
      "};",
      "",
      "/* parse.y 177행 — 문장의 끝에서 */",
      "cmdx ::= cmd.    { sqlite3FinishCoding(pParse); }",
    ],
    hl: [7, 8],
    note: "zErrMsg는 파싱의 상처, pVdbe는 코드생성의 산출물 — 하나의 구조체가 두 역할",
  });
  card(p, s, { x: 8.45, y: 1.62, w: 4.38, h: 2.9, fill: C.accentSoft, title: "AST를 다 만들고 코드 생성?", tY: 1.82, ts: 14 });
  s.addText("아니다 — SELECT 문장이 reduce되는\n순간 바로 sqlite3Select로 명령어 생성\n(40장), 문장 끝(SEMI)에서\nFinishCoding으로 마감\n\n'파싱하면서 명령어를 따로 만든다'", { x: 8.67, y: 2.42, w: 3.94, h: 1.95, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  band(p, s, "그래서 Parse의 목숨은 prepare 동안뿐 — stmt가 완성되면 잊힌다 (2주 17장)", { y: 5.6 });
  s.addNotes("2주 예고 회수. 파싱=트리 완성 후 코드생성이라는 통념과 다른 SQLite 설계.");
}

// ---------- S45 왜 그런 설계인가 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T2", title: "왜 그런 설계인가 — 점진 코드 생성", n: 51, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "메모리 절약", desc: "SELECT 문장 트리를 코드로 바로 바꾸고 지운다(16장 delete) — 전체 AST를 들고 있을 필요가 없다" },
    { lead: "중첩 파싱과도 어울림", desc: "스키마 읽기·트리거는 파서가 파서를 부른다(pParse->nested) — 문장 단위 처리가 자연스럽다" },
    { lead: "트리거 조립", desc: "트리거 몸통은 코드 생성 시점에 다시 파싱되어 붙는다 — 점진 방식이라 가능한 기술" },
  ], { rowH: 1.25 });
  band(p, s, "SQLite 특유의 절충 — 일반적인 '파서→AST→코드gen' 파이프라인과 다름을 아는 게 오늘의 수확", { y: 5.6 });
  s.addNotes("nested 파싱은 struct Parse.nested 필드(2주). 트리거 재파싱은 6주에서 확인.");
}

// ---------- S46 %destructor와 메모리 회수 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T3", title: "%destructor — 에러가 나도 누수 없음", n: 52, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.75, size: 12,
    header: "src/parse.y : 1139행 · build/parse.c : 2701행 · v3.54.1",
    lines: [
      "%destructor expr {sqlite3ExprDelete(pParse->db, $$);}   /* 1139행 */",
      "%destructor selcollist {sqlite3ExprListDelete(pParse->db, $$);}",
      "",
      "/* 생성물 parse.c — 스택 팝 경로 */",
      "static void yy_pop_parser_stack(...){",
      "  ...",
      "  if( yytos->major>=YY_MIN_DSTRCTR ){      /* 2701행 */",
      "    yy_destructor(pParser, yytos->major, &yytos->minor);",
      "  }",
      "}",
    ],
    hl: [0, 7],
    note: "에러로 스택을 되감을 때 이미 만든 Expr*·Select* 조각들이 전부 함수 호출로 회수된다",
  });
  card(p, s, { x: MAR, y: 4.95, w: 6.0, h: 1.6, fill: C.tint, title: "YY_MIN_DSTRCTR 206", body: "206~319 심볼에만 파괴자가 있다 —\nToken 같은 소유권 없는 값은 제외", tY: 5.15, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.95, w: 6.03, h: 1.6, fill: C.tint2, title: "9장의 약속 회수", body: "yacc 세계의 고질적 누수 문제를\nLemon이 지시어 하나로 해결 — 도구 선택의 이유", tY: 5.15, ts: 14.5 });
  s.addNotes("206/319는 parse.c #define 실측. yacc 대비 우위의 실제 코드.");
}

// ---------- S47 LALR(1)의 실제 의미 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T2", title: "LALR(1)의 실제 의미 — lookahead 하나의 한계와 성공", n: 53, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "의미", desc: "다음 토큰 '하나'만 보고 shift/reduce를 결정 — 그 이상의 배움은 없다" },
    { lead: "한계", desc: "본질적으로 모호한 문법은 못 쓴다 — 사전 지식이 필요한 파싱(C의 typedef)과는 다른 세계" },
    { lead: "성공", desc: "SQL 문법 전체(412규칙)가 lookahead 1 + 우선순위 13줄로 들어맞았다 — 설계가 문법을 이긴다" },
  ], { rowH: 1.25 });
  band(p, s, "\"충분히 좋은\" 도구의 교과서 — 이론적 완벽함(LR(1))보다 실용(표 크기)을 택했다", { y: 5.6 });
  s.addNotes("7장 회수 + 실측 숫자 재강조. SQL이 LALR(1)에 맞게 설계된 언어임.");
}

// ---------- S48 토크나이저와의 인터페이스 회고 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 에러와 설계", type: "T2", title: "토크나이저와의 인터페이스 회고 — 폴백과 TK_", n: 54, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.4, size: 12,
    header: "src/parse.y : %fallback (272행~) · v3.54.1",
    lines: [
      "%fallback ID",
      "  ABORT ACTION AFTER ANALYZE ASC ATTACH BEFORE BEGIN BY CASCADE CAST",
      "  COLUMNKW CONFLICT DATABASE DEFERRED DESC DETACH DO ... (축약)",
      "  NULLS FIRST LAST",
      "%ifdef SQLITE_OMIT_COMPOUND_SELECT",
      "  EXCEPT INTERSECT UNION",
      "%endif SQLITE_OMIT_COMPOUND_SELECT",
    ],
    hl: [0],
    note: "키워드가 자리에 맞지 않으면 ID(식별자)로 폴백 — 테이블 이름이 action이어도 되는 이유",
  });
  card(p, s, { x: MAR, y: 4.6, w: 6.0, h: 1.6, fill: C.tint, title: "sqlite3ParserFallback()", body: "이 표의 생성물 함수 — parse.c 6330행\n4주 40장의 그 함수와 정확히 같은 것", tY: 4.8, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.6, w: 6.03, h: 1.6, fill: C.tint2, title: "계약의 전모", body: "TK_ 상수(parse.h) + 토큰 공급(tokenize.c)\n+ 폴백 표(parse.c) — 두 계층의 3개 접점", tY: 4.8, ts: 14.5 });
  band(p, s, "4주 마무리와 연결 — 키워드가 \"가끔 식별자\"인 이유를 이제 문법 쪽에서 설명할 수 있다", { y: 6.3 });
  s.addNotes("폴백 목록 첫 줄 원문·나머지 축약 표기. 4주와 완전히 맞물리는 슬라이드.");
}

// ---------- S49 이번 주 요약 표 (T2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파서 · 정리", type: "T2", title: "이번 주 요약 — 하나의 표", n: 55, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.75,
    head: ["축", "내용", "실측 근거"],
    colW: [2.8, 5.6, 3.93],
    rows: [
      ["입력", "토큰 스트림 (TK_ 코드)", "187종 — YYNTOKEN"],
      ["출력", "Expr·Select 트리", "예시 쿼리 노드 7개 (29장)"],
      ["도구", "lemon: 문법+액션 → 표", "parse.y 2,173 → parse.c 6,338줄"],
      ["본체", "상태×입력 동작 표", "yy_action 2,379칸 · 상태 600"],
      ["변경점", "문법은 parse.y 1줄", "시연 2호 (50~56장)"],
      ["다음 주", "트리 → 바이트코드", "sqlite3Select (520행 액션)"],
    ],
    rowH: 0.58, fs: 12.5,
  });
  band(p, s, "\"토큰 → 트리 × 도구(lemon) × 변경점(parse.y)\" — 다음 주는 이 트리가 코드가 되는 주", { y: 6.15 });
  s.addNotes("요약 표 슬라이드. 각 행이 오늘의 한 덩어리씩.");
}

// ---------- D6 섹션: 실증 — 변경 2호 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "실증 — 변경 2호", bridge: "파서의 해부가 끝났다", q: "지난주 키워드에 문법을 입혀보자", n: 56, total: T, weekLabel: WK });
}

// ---------- S50 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "시연 안내 — 변경 2호: 문법 1줄", n: 57, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: 지난주 추가한 키워드(변경 1호)에 문법 1줄 부여 — 토큰은 되던 것이 이제 파싱까지 된다", ts: 16 });
  term(p, s, {
    y: 3.0, h: 2.5, size: 12.5,
    lines: [
      "$ ls patches/                     # 준비물",
      "0002-keyword-grammar.patch        # parse.y 1줄 — 기존 연산자 별칭",
      "0003-keyword-noprec.patch         # 우선순위 누락 — 충돌 유도용",
      "$ git apply patches/0002-keyword-grammar.patch && make",
    ],
  });
  card(p, s, { x: MAR, y: 5.75, w: 6.0, h: 0.95, fill: C.tint2, title: "원칙: 기존 액션 재사용 — 새 의미를 만들지 않는다", ts: 13.5 });
  card(p, s, { x: 6.8, y: 5.75, w: 6.03, h: 0.95, fill: C.tint2, title: "MYKW = 4주 시연 키워드 자리(예시 표기)", ts: 13.5 });
  s.addNotes("시연 큐시트 원칙: 기존 액션 재사용 형태만. MYKW는 자리표시자임을 분명히.");
}

// ---------- S51 시연 ① 지난주 실패 재현 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "시연 ① — 지난주 실패를 다시 본다", n: 58, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.0, size: 13,
    lines: [
      "sqlite> SELECT 1 MYKW 2;          # 4주 빌드: 토큰은 인식됨",
      "Parse error: near \"MYKW\": syntax error",
      "",
      "# 토크나이저는 TK_MYKW를 돌려줬다 — 그러나 parse.y에 규칙이 없다",
    ],
  });
  rows3(p, s, [
    { lead: "실패의 단계", desc: "4주: 문자→토큰 성공 · 문법 대기(빈칸) — 오늘 그 빈칸을 채운다" },
    { lead: "에러의 출발점", desc: "yy_action[상태][MYKW] 칸이 YY_ERROR_ACTION — %syntax_error가 메시지를 만든다 (42장)" },
  ], { y: 4.0, rowH: 1.1 });
  s.addNotes("4주 시연의 에러 메시지 그대로 재현하는 것부터 — 대비 효과.");
}

// ---------- S52 시연 ② git apply (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "시연 ② — diff 적용: parse.y에 1줄", n: 59, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.85, size: 12.5,
    lines: [
      "$ git apply patches/0002-keyword-grammar.patch",
      "$ git diff --stat && git diff src/parse.y | head -6",
      " src/parse.y | 2 +-",
      "-expr(A) ::= expr(A) PLUS|MINUS(OP) expr(Y).        /* 1361행 */",
      "+expr(A) ::= expr(A) PLUS|MINUS|MYKW(OP) expr(Y).",
      "                                        {A=sqlite3PExpr(pParse,@OP,A,Y);}",
    ],
  });
  card(p, s, { x: MAR, y: 4.85, w: 12.33, h: 1.15, fill: C.tint, title: "기존 규칙의 선택지에 이름 하나 추가 — 액션 재사용, 우선순위(%left PLUS MINUS)도 그대로 상속", ts: 14.5 });
  band(p, s, "18장에서 발죽한 바로 그 라인 — 규칙 발죽 슬라이드와 diff가 일치하는지 보여준다", { y: 6.3 });
  s.addNotes("diff 대상 = 1361행. 관객이 슬라이드 18장과 대조하게 유도.");
}

// ---------- S53 시연 ③ lemon 재생성 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "시연 ③ — 재생성: 침묵이 성공", n: 60, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.5, size: 12.5,
    lines: [
      "$ rm build/parse.c && make          # main.mk 규칙 발동 (39장)",
      "./lemon ... -S parse.y",
      "$ echo $?",
      "0",
      "# 출력 없음 = 충돌 0개 — 충돌이면 \"N parsing conflicts.\" + 종료코드 1",
    ],
  });
  rows3(p, s, [
    { lead: "재생성 확인", desc: "새 parse.c·parse.h — MYKW 때문에 표의 칸들이 밀려 재계산됐다 (상태·번호 재배치)" },
    { lead: "재빌드", desc: "parse.o부터 다시 — make가 의존성을 따라 증분 빌드한다" },
  ], { y: 4.5, rowH: 1.0 });
  s.addNotes("lemon 성공은 조용함. 충돌 메시지 형식은 38장 인용.");
}

// ---------- S54 시연 ④ 통과 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "시연 ④ — 새 문법 통과: 4주 실패가 성공으로", n: 61, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.9, size: 13,
    lines: [
      "sqlite> SELECT 1 MYKW 2;           -- MYKW = PLUS 별칭",
      "3",
    ],
  });
  card(p, s, { x: MAR, y: 3.95, w: 6.0, h: 1.7, fill: C.tint, title: "트리 안에서는", body: "Expr(TK_PLUS)가 만들어진다 — op 코드가\n별칭 원본(TK_PLUS)으로 정규화됨 (@OP)", tY: 4.15, ts: 14.5 });
  card(p, s, { x: 6.8, y: 3.95, w: 6.03, h: 1.7, fill: C.tint2, title: "의미는 그대로", body: "코드 생성기는 변화를 모른다 — 문법만\n추가됐으므로 결과도 똑같이 1+2", tY: 4.15, ts: 14.5 });
  band(p, s, "\"토큰(4주) → 문법(5주) → 의미는 기존 것 재사용\" — 계층을 나눠 바꾸는 힘", { y: 6.1 });
  s.addNotes("@OP가 별칭 토큰을 원본 TK 코드로 넣어줌(18장). 결과 3 = 1+2.");
}

// ---------- S55 시연 ⑤ 충돌 유도 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "시연 ⑤ — 일부러 실패: 우선순위 누락 충돌", n: 62, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.85, size: 12.5,
    lines: [
      "$ git apply patches/0003-keyword-noprec.patch   # 별도 패치",
      "# 독립 규칙 + 우선순위 태그 없음:",
      "#   expr(A) ::= MYKW(B) expr(X).        /* [BITNOT] 누락 */",
      "$ ./lemon -S parse.y",
      "1 parsing conflicts.               # lemon.c:1905 — 원하는 실패",
    ],
  });
  rows3(p, s, [
    { lead: "왜 충돌이 나나", desc: "expr MYKW expr 뒤에 연산자가 오면 shift할지 reduce할지 표가 못 정한다 — 우선순위 정보가 없어서" },
    { lead: "교훈", desc: "새 문법은 기존 우선순위 체계(15장)에 어디 서는지 반드시 선언해야 한다" },
  ], { y: 4.75, rowH: 1.0 });
  s.addNotes("이 충돌 보고도 교재(38장) — 계획 큐시트대로 55장으로 편입. 이후 git checkout . 으로 되돌림.");
}

// ---------- S56 시연 회수 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 변경 2호", type: "T6", title: "돌아와서 — 3단 계단", n: 63, total: T, weekLabel: WK });
  const stairs = [
    { t: "토큰", d: "문자 → TK_ 코드\n변경 1호 (4주)", wk: "4주", y: 4.35, fill: LAYERS[1].c },
    { t: "문법", d: "토큰 → 트리\n변경 2호 (오늘)", wk: "5주", y: 2.95, fill: PC },
    { t: "의미", d: "트리 → 바이트코드\n이름 해석·명령어", wk: "6주", y: 1.55, fill: LAYERS[3].c },
  ];
  stairs.forEach((st, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: st.y, w: 3.95, h: 1.85, rectRadius: 0.09, fill: { color: st.fill }, shadow: shadow() });
    s.addText(st.t, { x: x + 0.25, y: st.y + 0.18, w: 3.45, h: 0.5, fontFace: F, fontSize: 19, bold: true, color: C.white, margin: 0 });
    s.addText(st.d, { x: x + 0.25, y: st.y + 0.75, w: 3.45, h: 0.7, fontFace: F, fontSize: 12.5, color: "EAF6F3", margin: 0, lineSpacingMultiple: 1.15 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 2.85, y: st.y - 0.34, w: 1.1, h: 0.34, rectRadius: 0.05, fill: { color: C.darkPanel } });
    s.addText(st.wk, { x: x + 2.85, y: st.y - 0.34, w: 1.1, h: 0.34, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: C.white, margin: 0 });
    if (i < 2) arrow(p, s, x + 3.97, st.y + 1.5, x + 4.41, stairs[i + 1].y + 1.5, { width: 2 });
  });
  band(p, s, "\"토큰 → 문법 → 아직 의미 없음\" — 코드 생성은 다음 주: 같은 셸에서 SELECT b FROM t WHERE a=2 로 계속", { y: 6.3 });
  s.addNotes("3단 계단 그림. 오늘은 2단째 완성. 예시 쿼리가 6주의 출발점.");
}

// ---------- S57 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 64, total: T, weekLabel: WK });
  const stmts = [
    ["parse.y는 문법이 아니라 문법+액션", "규칙마다 {C 코드} — 트리가 reduce 현장에서 조립된다 (520·1201행)"],
    ["생성기가 표를 만든다", "lemon이 상태 600개·칸 2,379개를 계산해 parse.c로 — 사람은 parse.y만"],
    ["파서는 트리만, 의미는 6주", "iTable=0·iColumn=0 — \"b\"가 컬럼임을 아는 건 코드 생성기다"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 각 문장에 실측 근거 번호 포함.");
}

// ---------- S58 트리 완성 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "트리 완성 — 다음 주의 입력", n: 65, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.0, y: 1.7, w: 3.35, h: 1.1, rectRadius: 0.08, fill: { color: PC }, shadow: shadow() });
  s.addText("Select", { x: 5.2, y: 1.82, w: 2.9, h: 0.4, fontFace: F, fontSize: 14.5, bold: true, color: C.white, margin: 0 });
  s.addText("pEList · pSrc · pWhere", { x: 5.2, y: 2.24, w: 2.9, h: 0.3, fontFace: MONO, fontSize: 10, color: "D8F0EC", margin: 0 });
  const subs = [
    { x: 0.7, t: "ExprList", d: "a[0].pExpr → TK_ID \"b\"" },
    { x: 4.95, t: "SrcList", d: "a[0].zName=\"t\" · pSTab=0" },
    { x: 9.1, t: "Expr TK_EQ", d: "pLeft \"a\" · pRight \"2\"" },
  ];
  subs.forEach((b) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: b.x, y: 3.55, w: 3.5, h: 1.15, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(b.t, { x: b.x + 0.2, y: 3.67, w: 3.1, h: 0.4, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(b.d, { x: b.x + 0.2, y: 4.1, w: 3.1, h: 0.35, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  arrow(p, s, 5.4, 2.82, 2.45, 3.53, { width: 2 });
  arrow(p, s, 6.67, 2.82, 6.7, 3.53, { width: 2 });
  arrow(p, s, 7.95, 2.82, 10.85, 3.53, { width: 2 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.9, y: 1.45, w: 1.85, h: 0.42, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("기준 그림 3호", { x: 10.9, y: 1.45, w: 1.85, h: 0.42, align: "center", valign: "middle", fontFace: F, fontSize: 11, bold: true, color: C.white, margin: 0 });
  card(p, s, { x: MAR, y: 5.1, w: 12.33, h: 1.7, fill: C.accentSoft, title: "다음 주 이 그림에 일어나는 일: \"b\"·\"a\"가 컬럼 번호로(iColumn), \"t\"가 커서 번호로(iTable), 그리고 Expr마다 OP_ 명령어가 붙는다", tY: 5.4, ts: 15 });
  s.addNotes("29장 축소 재생. 6주에 '해석 전/후' 비교판으로 재사용(제작 메모).");
}

// ---------- S59 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 코드 생성: 이름 해석과 표현식", n: 66, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "이름이 번호로", desc: "lookupName — \"b\"가 컬럼 1번, \"t\"가 커서 0번: iTable·iColumn이 0에서 실제 번호로" },
    { lead: "트리가 명령어로", desc: "sqlite3Select가 29장 트리를 걸으며 OP_ 명령어를 뿌린다 — VDBE(7주)의 사전 작업장" },
    { lead: "parse.y와의 이어짐", desc: "520행 액션의 sqlite3Select가 곧 입구 — 오늘 본 다리(40장)를 건너는 주" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.35, w: 12.33, h: 0.95, fill: C.tint, title: "미리 해볼 것: .schema t 로 테이블 확인 후 EXPLAIN SELECT b FROM t WHERE a=2 를 쳐보기", ts: 14.5 });
  s.addNotes("6주 예고. EXPLAIN 출력은 아직 해석 못해도 됨 — 7주 교재.");
}

// ---------- S60 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 67, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "src/parse.y 훑기", desc: "선언부(1~165행) → SELECT(520~654행) → expr(1138~1600행) 순서로 — 라인 번호는 오늘 슬라이드 참조" },
    { lead: "build/parse.c는 금지", desc: "열어보기만 — yy_action(707행)과 sqlite3Parser(6120행) 위치 확인 후 닫는다" },
    { lead: "tool/lemon.c 구조만", desc: "main(1741행)의 3단계 호출 순서까지만 — 정독 아님 (36장)" },
  ], { rowH: 1.2 });
  band(p, s, "세 독 모두 '생성물은 구조만, 원본은 정독' 원칙의 반복 — 1주 규칙 회수", { y: 5.55 });
  s.addNotes("과제 방향: parse.y 정독, parse.c 구경, lemon.c 목차.");
}

// ---------- S61 정독 과제 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — parse.y에서 규칙 5개 찾아오기", n: 68, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.8,
    head: ["찾을 규칙", "힌트", "확인 포인트"],
    colW: [5.2, 2.6, 4.53],
    rows: [
      ["cmd ::= select(X)", "520행 근처", "액션이 sqlite3Select를 부르는지"],
      ["oneselect ::= SELECT …", "651행 근처", "SELECT 절 8개 기호 순서"],
      ["where_opt ::= WHERE expr(X)", "1008행 근처", "빈 규칙이 0을 주는 짝"],
      ["expr ::= expr PLUS|MINUS expr", "1361행 근처", "A-overwrites와 @OP"],
      ["term ::= INTEGER(X)", "1201행 근처", "GetInt32 갈림길"],
    ],
    rowH: 0.62, fs: 12.5,
  });
  band(p, s, "5개 전부 오늘 발죽한 라인 — 직접 찾아가며 확인하는 것이 과제", { y: 6.1 });
  s.addNotes("5개 전부 오늘 발죽한 라인 — 직접 찾아가는 맛이 목적.");
}

// ---------- S62 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "마무리 — 생성물 목록 갱신", n: 69, total: T, weekLabel: WK });
  s.addText("오늘 당신의 목록에 추가된 것", { x: MAR, y: 1.85, w: 10, h: 0.45, fontFace: F, fontSize: 19, bold: true, color: C.white, margin: 0 });
  s.addText("· parse.c — 직접 재생성해 본 첫 생성물 (lemon 경험)\n· Select 트리 그림 3호 — 6주의 입력\n· 변경 2호 패치 보관 — 15주 세 번째 변경의 재료", { x: MAR, y: 2.45, w: 10.5, h: 1.5, fontFace: F, fontSize: 14.5, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.35 });
  s.addText("질의: 문법을 이렇게 쉽게 확장할 수 있다면, 여러분이 추가하고 싶은 문법은?", { x: MAR, y: 4.25, w: 10.5, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.1, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.27, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.73, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("SQLite 소스 분석 — 다음 주: 코드 생성", { x: MAR, y: 4.85, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("5 / 15주", { x: 8.1, y: 6.1, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("생성물 목록 갱신이 마지막 장의 임무(계획). 62장 완료.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week05_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 62 slides"));
