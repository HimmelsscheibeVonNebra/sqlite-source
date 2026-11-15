// week04_sqlite_3.54.1.pptx — 4주: 토크나이저 (62장)
// 발죽·숫자는 전부 version-3.54.1 실측 (upstream/ 분리 트리 + 3.54.1 셸 실행 출력)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "4주 — 토크나이저";
const T = 69, WK = "4주/15";
const TK_COLOR = LAYERS[1].c; // ② Tokenizer 색 (0EA5E9)

// 로컬 헬퍼: 위·아래 두 줄 모노 칩
function chip(p, s, x, y, w, h, top, bottom, opts = {}) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: opts.fill || C.tint }, line: opts.lineC ? { color: opts.lineC, width: 1.25 } : undefined, shadow: opts.shadow ? shadow() : undefined });
  s.addText([
    { text: top, options: { fontFace: MONO, fontSize: opts.ts || 11.5, bold: true, color: opts.topC || C.primDeep, breakLine: true } },
    { text: bottom, options: { fontFace: MONO, fontSize: opts.bs || 9, color: opts.botC || C.muted } },
  ], { x: x + 0.06, y, w: w - 0.12, h, align: "center", valign: "middle", margin: 0 });
}

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, type: "T1", n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("4주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("토크나이저 —\n문자를 토큰으로", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("문자 분류표 하나와 switch 하나로 끝난다 — 키워드 판별은 생성된 완전 해시가 맡는다", { x: MAR, y: 4.45, w: 11.6, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 쿼리 하나의 일生 · EXPLAIN 표      오늘: 그 표가 나오기까지의 첫 단계", { x: MAR, y: 5.02, w: 11, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("첫 '한 계층 정복' 주 — 4~14주 계층 주차의 템플릿이 되는 주차다.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — ② 토크나이저", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 4, {
    note: "3주가 관통한 8계층 중 오늘은 ② 하나만 끝까지 · 산출물: 토큰 배열(Token{z,n})과 TK_ 상수 체계",
    agenda: ["임무·Token", "분류표", "5갈래", "키워드 해시", "RunParser", "변형·시연", "정리"],
    inherit: "지난주 받음: EXPLAIN 표 · 전체 경로 그림  →  오늘 넘김: 토큰 배열 · TK_ 상수 체계 (5주 파서의 재료) · 변경 1호 패치",
  });
  s.addNotes("4주 칩 주황색. 지난주 EXPLAIN 표가 오늘의 출발점 — 3장에서 바로 재생한다.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "문자열이 번호가 되는 첫 관문 — 분류표 하나와 switch 하나, 나머지는 생성된 해시가 한다", beats: [["토큰이란","복사 없이 원문을 가리키는 {z,n}"],["5갈래 switch","공백·연산자·문자열·숫자·식별자"],["완전 해시","키워드 147개 — 빌드 타임 탐색의 산물"],["시연 1호","키워드 1줄 추가 → 에러 메시지 변화"],["다음 주","토큰을 받은 파서 — Lemon"]], n: 3, total: T, weekLabel: WK });
}

// ---------- S3 지난주가 넘겨준 것 — EXPLAIN 표 재생
{
  const s = p.addSlide();
  frame(p, s, { block: "현재 위치", type: "T2", title: "지난주가 넘겨준 것 — EXPLAIN 표", n: 4, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 3.15, size: 12,
    header: "shell : EXPLAIN SELECT b FROM t WHERE a=2; · v3.54.1 실측 출력",
    lines: [
      "addr  opcode         p1  p2  p4   comment",
      "0     Init           0   7        Start at 7",
      "1     OpenRead       0   2   2    root=2 iDb=0; t",
      "2     Integer        2   1        r[1]=2",
      "3     SeekRowid      0   6   1    intkey=r[1]",
      "4     Column         0   1   2    r[2]=cursor 0 column 1",
      "5     ResultRow      2   1        output=r[2]",
      "6     Halt           0   0",
      "7     Transaction    0   0   0    usesStmtJournal=0",
      "8     Goto           0   1",
    ],
    hl: [2, 3],
    note: "3주의 산출물 — 오늘은 이 명령 9줄이 나오기까지의 첫 단계, 텍스트 → 토큰을 본다",
  });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.6, fill: C.tint, title: "표는 결과다", body: "토크나이저가 내놓은 토큰 배열에서 시작해 5~6주에 걸쳐 완성된다", tY: 5.43, ts: 15 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.6, fill: C.tint2, title: "오늘의 도착점", body: "SELECT b FROM t WHERE a=2 → TK_ 토큰 9개 (4장)", tY: 5.43, ts: 15 });
  s.addNotes("셸 실측 출력 그대로. OpenRead/SeekRowid는 7·10주, Integer 레지스터는 6주 복선.");
}

// ---------- D1 섹션: 토크나이저의 임무 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: "토크나이저의 임무", bridge: "3주 EXPLAIN 표를 다시 봤다", q: "SQL 텍스트는 어디서부터 기계의 것이 되나?", n: 5, total: T, weekLabel: WK });
}

// ---------- S4 토크나이저의 임무
{
  const s = p.addSlide();
  frame(p, s, { block: "임무", type: "T2", title: "토크나이저의 임무 — 문자열을 토큰 배열로", n: 6, total: T, weekLabel: WK });
  s.addText("SQL 입력:  SELECT b FROM t WHERE a = 2 ;", { x: MAR, y: 1.62, w: 12.33, h: 0.4, align: "center", fontFace: MONO, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  const toks = [
    ["SELECT", "TK_SELECT"], ["b", "TK_ID"], ["FROM", "TK_FROM"], ["t", "TK_ID"],
    ["WHERE", "TK_WHERE"], ["a", "TK_ID"], ["=", "TK_EQ"], ["2", "TK_INTEGER"], [";", "TK_SEMI"],
  ];
  toks.forEach((t, i) => {
    chip(p, s, MAR + i * 1.37, 2.25, 1.26, 0.78, t[0], t[1], { fill: i % 2 ? C.tint2 : C.tint, ts: 12, bs: 9.5 });
  });
  arrow(p, s, 6.665, 3.15, 6.665, 3.55, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.9, y: 3.6, w: 7.5, h: 0.62, rectRadius: 0.07, fill: { color: TK_COLOR }, shadow: shadow() });
  s.addText("Token { z, n } + TK_ 상수 — 9개", { x: 2.9, y: 3.6, w: 7.5, h: 0.62, align: "center", valign: "middle", fontFace: F, fontSize: 14.5, bold: true, color: C.white, margin: 0 });
  rows3(p, s, [
    { lead: "자르기", desc: "연속된 바이트열을 토큰 경계로 자른다 — 길이를 직접 계산해 돌려준다" },
    { lead: "이름붙이기", desc: "잘린 조각에 TK_ 정수 하나를 붙인다 — 186종 (parse.h 실측)" },
    { lead: "복사하지 않는다", desc: "원문을 가리키는 포인터와 길이뿐 — 6장에서 확인" },
  ], { y: 4.3, rowH: 0.98 });
  s.addNotes("임무 = 자르기 + 이름붙이기. 토큰 9개 순서는 실제 GetToken 호출 순서와 동일.");
}

// ---------- S5 하지 않는 일
{
  const s = p.addSlide();
  frame(p, s, { block: "임무", type: "T2", title: "하지 않는 일 — 문법 판단은 파서의 몫", n: 7, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.55, size: 13,
    header: "src/tokenize.c : 파일 머리 주석 · v3.54.1",
    lines: [
      "** This file contains C code that splits an SQL input string up into",
      "** individual tokens and sends those tokens one-by-one over to the",
      "** parser for analysis.",
    ],
    hl: [2],
    note: "splits … and sends over to the parser — 파일 첫머리 주석이 역할 분리를 선언한다",
  });
  card(p, s, { x: MAR, y: 3.95, w: 6.0, h: 1.9, fill: C.tint, title: "토크나이저가 아는 것", body: "\"FROM은 키워드다\"\n\"'abc'는 문자열이다\"\n\"||는 한 토큰이다\"", tY: 4.15, ts: 15 });
  card(p, s, { x: 6.8, y: 3.95, w: 6.03, h: 1.9, fill: C.tint2, title: "파서가 아는 것", body: "\"FROM 뒤에는 테이블이 온다\"\n\"WHERE 절은 식이다\"\n\"토큰의 순서와 구조\"", tY: 4.15, ts: 15 });
  band(p, s, "역할 분리가 곧 파일 분리 — tokenize.c와 parse.y(5주)의 경계선", { y: 6.1 });
  s.addNotes("개념 경계를 코드 경계로 확인시키는 장. 5주 도입의 기준점.");
}

// ---------- S6 Token {z, n}
{
  const s = p.addSlide();
  frame(p, s, { block: "임무", type: "T3", title: "struct Token — 복사 없이 원문을 가리킨다", n: 8, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.05, size: 13.5,
    header: "src/sqliteInt.h : struct Token (2919행) · v3.54.1",
    lines: [
      "** Very often, the \"z\" points to some place in the",
      "** middle of the Parse.zSql text.",
      "struct Token {",
      "  const char *z;   /* Text of the token.  Not NULL-terminated! */",
      "  unsigned int n;  /* Number of characters in this token */",
      "};",
    ],
    hl: [3, 4],
    note: "구조체 전체가 필드 2개 — 널 종결이 없어서 길이 n이 함께 필요하다",
  });
  rows3(p, s, [
    { lead: "왜 복사를 안 하나 ① 속도", desc: "토큰마다 malloc/복사가 없다 — 포인터 2개짜리 구조체를 값처럼 넘긴다" },
    { lead: "왜 복사를 안 하나 ② 목숨", desc: "원문 zSql이 prepare 동안 살아 있으니 가리키기만 하면 된다 — 토큰은 짧은 목숨" },
    { lead: "대가", desc: "원문이 사라지면 토큰도 무효 — 주석의 \"out of scope\" 경고가 그 뜻" },
  ], { y: 4.2, rowH: 0.95 });
  s.addNotes("2주 '필드 5개부터' 원칙의 최소 사례 — 딱 2개. pParse->sLastToken가 이 타입(35장).");
}

// ---------- S7 토큰 종류 전체 표 (➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "임무", type: "T2", title: "TK_ 상수 186종 — 네 그룹으로 정리", n: 9, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["그룹", "대표 상수 (parse.h 실측)", "번호 영역", "어디서 만드나"],
    colW: [2.6, 5.13, 1.9, 2.7],
    rows: [
      ["연산자·구두점", "TK_SEMI(1) · TK_EQ · TK_LE · TK_CONCAT · TK_LP …", "1~59", "분류표 갈래 ②"],
      ["키워드", "TK_SELECT · TK_FROM · TK_ID(60) … 147종", "60~182", "갈래 ⑤ → 완전 해시"],
      ["리터럴", "TK_STRING(118) · TK_FLOAT(154) · TK_BLOB(155) · TK_INTEGER(156) · TK_VARIABLE(157)", "—", "갈래 ③④ + 매개변수"],
      ["특수 4종", "TK_QNUMBER(183) · TK_SPACE(184) · TK_COMMENT(185) · TK_ILLEGAL(186)", "맨 끝", "각 갈래 — 루프에서 걸러짐"],
    ],
    rowH: 0.72, fs: 12,
    hlRow: 3,
  });
  band(p, s, "번호는 parse.h가 정해준다 — 파서 문법의 종결기호 번호와 같은 체계 (62장)", { y: 5.6 });
  s.addNotes("parse.h 186행 = 상수 186개 실측. 특수 4종이 번호 끝에 붙는 이유: 파서로 갈 수 없어 번호 공간 맨 끝에 배치.");
}

// ---------- S8 입력 버퍼 관례
{
  const s = p.addSlide();
  frame(p, s, { block: "임무", type: "T2", title: "입력 버퍼 관례 — zSql 포인터를 전진시키는 계약", n: 10, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.85, size: 13,
    header: "src/tokenize.c : sqlite3RunParser 루프 내 · v3.54.1",
    lines: [
      "n = sqlite3GetToken((u8*)zSql, &tokenType);",
      "/* ... 토큰 소비 ... */",
      "zSql += n;      /* 호출자가 포인터를 전진한다 */",
    ],
    hl: [2],
    note: "반환값 = 토큰 길이(바이트) — 토크나이저는 포인터를 절대 안 움직인다",
  });
  s.addText("S", { x: MAR, y: 4.15, w: 0.55, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 20, bold: true, color: C.accentText, margin: 0, fill: { color: C.accentSoft } });
  s.addText("E", { x: 1.15, y: 4.15, w: 0.55, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 20, bold: true, color: C.accentText, margin: 0, fill: { color: C.accentSoft } });
  s.addText("LECT b FROM t WHERE a = 2 ;", { x: 1.75, y: 4.15, w: 7.4, h: 0.55, valign: "middle", fontFace: MONO, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  arrow(p, s, 0.62, 4.87, 2.6, 4.87, { width: 1.75 });
  s.addText("z: 첫 호출은 SELECT의 S → 다음 호출은 b → … 토큰 하나마다 n바이트 전진", { x: MAR, y: 5.05, w: 9.4, h: 0.35, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  card(p, s, { x: 10.1, y: 3.95, w: 2.73, h: 1.6, fill: C.tint2, title: "무상태", body: "토크나이저에 내부 상태가 없다 — 위치는 오직 호출자의 zSql", tY: 4.13, ts: 13, bs: 11 });
  band(p, s, "계약 3조: 입력은 널 종결 문자열 · 반환은 길이와 종류 · 전진은 호출자 몫", { y: 5.85 });
  s.addNotes("GetToken 시그니처의 const unsigned char *z와 짝이 되는 관례 — 함수가 입력을 바꾸지 않는다.");
}

// ---------- S9 sqlite3GetToken 개관
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · sqlite3GetToken", type: "T5", title: "sqlite3GetToken 개관 — switch 하나, 갈래 5종", n: 11, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "i64 sqlite3GetToken(const unsigned char *z,",
      "                    int *tokenType){",
      "  switch( aiClass[*z] ){  /* 첫 글자 분류 */",
      "    case CC_SPACE:   ... return i;",
      "    case CC_MINUS:   /* -  --  -> */",
      "    case CC_QUOTE:   /* '  \"  ` */",
      "    case CC_DIGIT:   /* 0-9  . */",
      "    case CC_KYWD0:   /* 키워드 후보 */",
      "    ...               /* case 31종 */",
      "  }",
      "}",
    ],
    hl: [2],
  });
  band(p, s, "갈래 ①공백·주석 ②연산자 ③문자열 ④숫자 ⑤식별자 — 11~21장에서 하나씩 밟는다", { y: 5.75 });
  s.addNotes("RunParser가 유일한 호출자(스택 확인). switch의 재료 aiClass는 다음 장.");
}

// ---------- S10 aiClass[]와 CC_*
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 문자 분류표", type: "T3", title: "aiClass[]와 CC_* — 문자마다 분류 번호 하나", n: 12, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.66, w: 5.35, h: 3.1, size: 11.5,
    header: "src/tokenize.c : CC_ 정의 (29행~) · v3.54.1",
    lines: [
      "#define CC_KYWD0      1  /* 첫 글자가 키워드 */",
      "#define CC_KYWD       2  /* 알파벳·'_' */",
      "#define CC_DIGIT      3  /* 숫자 */",
      "#define CC_SPACE      7  /* 공백 */",
      "#define CC_QUOTE      8  /* '\"', '\\'', '`' */",
      "#define CC_QUOTE2     9  /* '[' */",
      "#define CC_SEMI      19  /* ';' */",
      "#define CC_ID        27  /* 유니코드 식별자 */",
      "#define CC_ILLEGAL   28  /* 쓸 수 없는 글자 */",
      "#define CC_NUL       29  /* 0x00 */",
      "/* 총 31종 (CC_X=0 ~ CC_BOM=30) */",
    ],
    hl: [0, 8, 9],
  });
  codePanel(p, s, {
    x: 6.1, y: 1.66, w: 6.73, h: 3.1, size: 10.5,
    header: "src/tokenize.c : aiClass[] ASCII 영역 · v3.54.1",
    lines: [
      "/*        x0  x1  x2  x3  x4  x5  x6  x7 */",
      "/* 2x */   7, 15,  8,  5,  4, 22, 24,  8,",
      "/* 3x */   3,  3,  3,  3,  3,  3,  5, 19,",
      "/* 4x */   5,  1,  1,  1,  1,  1,  1,  1,",
      "/* 8x */  27, 27, 27, 27, 27, 27, 27, 27,",
      "",
      "/* ' '→CC_SPACE  '!'→CC_BANG  '\"'→CC_QUOTE",
      "   '$'→CC_DOLLAR  '0'~'9'→CC_DIGIT",
      "   ';'→CC_SEMI  0x80+→전부 CC_ID */",
    ],
    hl: [1, 3, 4],
  });
  band(p, s, "왜 표인가 — \"The lookup table is much faster\" (tokenize.c 주석 실측)", { y: 5.0 });
  s.addText("switch(문자)는 컴파일러가 이진 탐색으로 만들지만 switch(1~30 분류번호)는 점프 테이블 한 번에 — 그래서 분류 번호를 작은 연속 정수로 맞춰둔다", { x: MAR, y: 5.75, w: 12.33, h: 0.75, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  s.addNotes("aiClass[256]: 발췌는 2x/3x/4x/8x 행. 4x 행 전부 1(키워드 첫 글자) = 대문자 A~Z. 원문 주석 23~27행 인용.");
}

// ---------- D2 섹션: sqlite3GetToken — switch의 5갈래 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "sqlite3GetToken — switch의 5갈래", bridge: "토큰의 정의({z,n})를 알았다", q: "한 글자를 만나면 어느 갈래로 가나?", n: 13, total: T, weekLabel: WK });
}

// ---------- S11 갈래 ① 공백
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ① 공백 — CC_SPACE", n: 14, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_SPACE: {",
      "  testcase( z[0]==' ' );",
      "  testcase( z[0]=='\\t' );",
      "  for(i=1; sqlite3Isspace(z[i]); i++){}",
      "  *tokenType = TK_SPACE;",
      "  return i;",
      "}",
    ],
    hl: [3],
    note: "공백 덩어리 하나 = 토큰 하나(TK_SPACE) — 버리는 결정은 루프(34장)가, 경계 검증은 testcase가 담당",
  });
  s.addNotes("testcase는 ' ', '\\t', '\\n', '\\f', '\\r' 다섯 경계를 커버리지로 못 박는다 — 14주 복선.");
}

// ---------- S12 갈래 ① 주석
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ① 주석 — '--' 한 줄과 /* */", n: 15, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_MINUS: {",
      "  if( z[1]=='-' ){            /* -- 주석 */",
      "    for(i=2; (c=z[i])!=0 && c!='\\n'; i++){}",
      "    *tokenType = TK_COMMENT;",
      "    return i;",
      "  }",
      "",
      "case CC_SLASH: {",
      "  if( z[1]!='*' || z[2]==0 ){",
      "    *tokenType = TK_SLASH;  return 1;",
      "  }",
      "  for(i=3,c=z[2]; (c!='*'||z[i]!='/')&&(c=z[i])!=0; i++){}",
    ],
    hl: [1, 2, 11],
    note: "주석도 토큰 후보였다가 TK_COMMENT로 나와서 버려진다 — /**/는 닫는 */까지, 중첩 없음",
  });
  s.addNotes("'-'와 '/'는 연산자 case 안에 산다 — 주석은 lookahead 부산물. '->' '->>'도 CC_MINUS 안(포인터 접근).");
}

// ---------- S13 갈래 ② 연산자 1글자
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ② 연산자(1글자) — 분류표 한 번으로 끝", n: 16, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_LP: {",
      "  *tokenType = TK_LP;",
      "  return 1;",
      "}",
      "case CC_RP: {",
      "  *tokenType = TK_RP;",
      "  return 1;",
      "}",
      "/* 같은 골격: CC_SEMI CC_PLUS CC_STAR",
      "   CC_PERCENT CC_COMMA CC_AND CC_TILDA */",
    ],
    hl: [1],
    note: "길이 1·종류 결정·반환 세 줄이 전부 — ( ) ; + * % , & ~ 12종이 같은 골격, 상태도 조건도 없다",
  });
  s.addNotes("가장 단순한 갈래 — '토크나이저는 큰 switch' 주장의 근거 슬라이드. 22장 정리 표의 핵심 열.");
}

// ---------- S14 갈래 ② 연산자 2글자
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ② 연산자(2글자) — lookahead 1", n: 17, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_LT: {",
      "  if( (c=z[1])=='=' ){",
      "    *tokenType = TK_LE;     return 2;  /* <= */",
      "  }else if( c=='>' ){",
      "    *tokenType = TK_NE;     return 2;  /* <> */",
      "  }else if( c=='<' ){",
      "    *tokenType = TK_LSHIFT; return 2;  /* << */",
      "  }else{",
      "    *tokenType = TK_LT;     return 1;  /* <  */",
      "  }",
      "}",
    ],
    hl: [1, 3, 5],
    note: "다음 글자 하나(z[1])만 보고 1·2글자 확정 — >= >> == != || 도 같은 패턴 (CC_GT·CC_EQ·CC_BANG·CC_PIPE)",
  });
  s.addNotes("lookahead는 최대 1글자. CC_BANG은 z[1]이 '='이 아니면 TK_ILLEGAL — '!' 홀로는 SQL에 없음.");
}

// ---------- S15 갈래 ③ 문자열 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ③ 문자열 리터럴 ① — 시작과 종결", n: 18, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_QUOTE: {",
      "  int delim = z[0];",
      "  testcase( delim=='`' );",
      "  testcase( delim=='\\'' );",
      "  testcase( delim=='\"' );",
      "  for(i=1; (c=z[i])!=0; i++){",
      "    if( c==delim ){",
      "      if( z[i+1]==delim ){ i++; }",
      "      else{ break; }",
      "    }",
      "  }",
    ],
    hl: [1, 6, 7],
    note: "구분자 = 첫 글자 하나 — 같은 글자가 다시 나오면 종결, 0(널)을 만나면 끝까지 간 것 (미종결)",
  });
  s.addNotes("' \" ` 세 따옴표가 한 case(CC_QUOTE)에 — 종결·이스케이프 규칙이 동일해서 하나의 루프로 충분. [ ]만 별도(41장).");
}

// ---------- S16 갈래 ③ 문자열 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ③ 문자열 리터럴 ② — '' 이스케이프와 미종결", n: 19, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "  if( c=='\\'' ){",
      "    *tokenType = TK_STRING;   return i+1;",
      "  }else if( c!=0 ){",
      "    *tokenType = TK_ID;       return i+1;",
      "  }else{",
      "    *tokenType = TK_ILLEGAL;  return i;",
      "  }",
      "}",
    ],
    hl: [0, 2, 4],
  });
  const ex = [
    ["'it''s'", "'' → ' 하나, 7바이트 TK_STRING", true],
    ["\"it\"\"s\"", "같은 규칙 — 식별자(TK_ID)", false],
    ["SELECT 'abc", "미종결 → unrecognized token: \"'abc\" (셸 실측)", true],
  ];
  ex.forEach((e, i) => {
    const x = MAR + i * 4.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 5.45, w: 4.0, h: 1.0, rectRadius: 0.07, fill: { color: e[2] ? C.tint : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText([
      { text: e[0], options: { fontFace: MONO, fontSize: 13, bold: true, color: C.primDeep, breakLine: true } },
      { text: e[1], options: { fontFace: F, fontSize: 11, color: C.muted } },
    ], { x: x + 0.2, y: 5.45, w: 3.65, h: 1.0, valign: "middle", margin: 0 });
  });
  s.addNotes("작은따옴표로 닫혔으면 TK_STRING, 큰따옴표·백틱이면 TK_ID, 못 닫았으면 TK_ILLEGAL. 백슬래시 이스케이프는 없다 — SQL 표준은 '' doubling.");
}

// ---------- S17 갈래 ④ 숫자 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ④ 숫자 ① — 정수 판별", n: 20, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_DIGIT: {",
      "  *tokenType = TK_INTEGER;",
      "  for(i=0; 1; i++){",
      "    if( sqlite3Isdigit(z[i])==0 ){",
      "      if( z[i]==SQLITE_DIGIT_SEPARATOR ){",
      "        *tokenType = TK_QNUMBER;  /* 1_000 */",
      "      }else{",
      "        break;",
      "      }",
      "    }",
      "  }",
    ],
    hl: [1, 4],
    note: "숫자가 아닌 글자가 나올 때까지 전진 — 기본 TK_INTEGER, 자릿수 구분자(_)가 끼면 TK_QNUMBER로 정정",
  });
  s.addNotes("기본값→정정 패턴: 먼저 놓고 조건에서 바꾼다. TK_QNUMBER은 parse.h 183번 — 특수 4종의 하나(7장 회수).");
}

// ---------- S18 갈래 ④ 숫자 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ④ 숫자 ② — 실수·hex·이상한 접미", n: 21, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "if( z[0]=='0' && (z[1]=='x'||z[1]=='X')",
      "    && sqlite3Isxdigit(z[2]) ){ /* 16진수 */",
      "  for(i=3; sqlite3Isxdigit(z[i]); i++){}",
      "}",
      "if( z[i]=='.' ){",
      "  *tokenType = TK_FLOAT;    /* 3.14 */",
      "}",
      "if( (z[i]=='e'||z[i]=='E') && /* 지수 */ ... ){",
      "  *tokenType = TK_FLOAT;    /* 1e9 */",
      "}",
      "while( IdChar(z[i]) ){",
      "  *tokenType = TK_ILLEGAL;  i++; /* 123abc */",
      "}",
    ],
    hl: [4, 8, 9],
  });
  term(p, s, { y: 5.5, h: 1.05, size: 11.5, lines: ["$ sqlite3 test.db \"SELECT 123abc;\"", "unrecognized token: \"123abc\"      ← 셸 실측 (3.54.1)"] });
  s.addNotes("'123은 정수인가 실수인가' '0x1F를 받나' — 전부 파서가 아니라 토크나이저의 결정. '.' 시작(.5)은 CC_DOT에서 deliberate_fall_through로 CC_DIGIT로 떨어진다.");
}

// ---------- S19 갈래 ⑤ 식별자 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ⑤ 식별자 ① — 나머지 글자를 붙여 자른다", n: 22, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_KYWD:",
      "case CC_ID: {",
      "  i = 1;",
      "  break;        /* switch 탈출 → 공통 꼬리로 */",
      "}",
      "  ...",
      "}  /* switch 끝 */",
      "",
      "while( IdChar(z[i]) ){ i++; }",
      "*tokenType = TK_ID;",
      "return i;",
    ],
    hl: [7, 8],
    note: "IdChar = 알파벳·'_'·'$'·0x80 이상 — 첫 글자만 분류표, 두 번째부터는 공통 꼬리 루프가 자른다",
  });
  s.addNotes("IdChar는 sqlite3CtypeMap 비트마스크(&0x46) — '$' 허용은 티켓 #1066, 문서화되지 않음(원문 주석 152~156행).");
}

// ---------- S20 갈래 ⑤ 식별자 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "갈래 ⑤ 식별자 ② — 키워드 후보만 별도 케이스", n: 23, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken", "keywordCode"],
    cur: 2,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_KYWD0: {",
      "  if( aiClass[z[1]]>CC_KYWD ){ i = 1; break; }",
      "  for(i=2; aiClass[z[i]]<=CC_KYWD; i++){}",
      "  if( IdChar(z[i]) ){",
      "    i++; break;  /* 키워드+이어진 글자 → ID */",
      "  }",
      "  *tokenType = TK_ID;",
      "  return keywordCode((char*)z, i, tokenType);",
      "}",
    ],
    hl: [7],
    note: "낱말이 키워드 문자로만 됐다면 keywordCode()에게 — SELECTx는 여기서 식별자로 빠진다",
  });
  s.addNotes("CC_KYWD0(1)=대문자 등 키워드 첫 글자, CC_KYWD(2)=x·z·_ 등 — 분류표 2단계(4x/5x 행). 다음 블록(완전 해시)으로 연결.");
}

// ---------- S21 TK_ILLEGAL
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 5갈래", type: "T5", title: "TK_ILLEGAL — 분류 실패의 처리", n: 24, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_NUL: {",
      "  *tokenType = TK_ILLEGAL;",
      "  return 0;     /* 길이 0 = 여기가 입력의 끝 */",
      "}",
      "default: {",
      "  *tokenType = TK_ILLEGAL;",
      "  return 1;     /* 분류 불가 글자 1바이트 */",
      "}",
    ],
    hl: [1, 2, 5],
  });
  term(p, s, {
    y: 5.45, h: 1.35, size: 11.5,
    lines: [
      "$ sqlite3 test.db \"SELECT $;\"",
      "unrecognized token: \"$\"        ← 셸 실측 (3.54.1)",
      "$ sqlite3 test.db \"SELECT 'abc\"",
      "unrecognized token: \"'abc\"      ← 미종결 문자열도 TK_ILLEGAL",
    ],
  });
  s.addNotes("에러 위치의 별도 계산이 없다 — 루프의 zSql 포인터가 이미 위치다. 메시지 조립은 36장.");
}

// ---------- S22 갈래 정리 표
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · 정리", type: "T2", title: "갈래 정리 — 5갈래 × 입력 × 반환 토큰", n: 25, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["갈래", "CC_ 클래스", "입력 예", "반환 토큰"],
    colW: [2.3, 3.9, 3.43, 2.7],
    rows: [
      ["① 공백·주석", "CC_SPACE · CC_MINUS/CC_SLASH", "' ' -- /* */", "TK_SPACE · TK_COMMENT"],
      ["② 연산자", "CC_LP … CC_TILDA (16종)", "( ) ; + * <= <> != ||", "TK_LP · TK_LE · TK_NE …"],
      ["③ 문자열", "CC_QUOTE · CC_QUOTE2", "'it''s'  \"nb\"  [col]  `tb`", "TK_STRING · TK_ID"],
      ["④ 숫자", "CC_DOT · CC_DIGIT · CC_X", "42  3.14  1e9  0x1F  x'AB'", "TK_INTEGER · TK_FLOAT · TK_BLOB"],
      ["⑤ 식별자", "CC_KYWD0 · CC_KYWD · CC_ID", "b  t2  _x  FROM", "TK_ID 또는 키워드 147종"],
    ],
    rowH: 0.62, fs: 12,
  });
  band(p, s, "조건 분기는 switch( aiClass[*z] ) 단 한 곳 — 상태 기계가 아니라 상태 없는 큰 switch다", { y: 5.85 });
  s.addNotes("5주 파서(LALR 상태 기계)와의 대비를 예고하는 표. 모든 case가 return 또는 break→공통 꼬리.");
}

// ---------- D3 섹션: 완전 해시 — 키워드 147개 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "완전 해시 — 키워드 147개", bridge: "식별자 갈래가 키워드를 가렸다", q: "키워드 판별은 왜 이렇게 빠른가?", n: 26, total: T, weekLabel: WK });
}

// ---------- S23 왜 키워드는 해시인가
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T2", title: "왜 키워드는 해시인가 — 식별자마다 던지는 질문", n: 27, total: T, weekLabel: WK });
  s.addText("모든 식별자가\n키워드 후보다.", { x: MAR, y: 1.8, w: 6.4, h: 1.9, fontFace: F, fontSize: 38, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  rows3(p, s, [
    { lead: "질문이 너무 잦다", desc: "칼럼명·테이블명·별칭 — 식별자 토큰마다 \"147개 키워드 중 하나인가\"" },
    { lead: "문자열 비교는 비싸다", desc: "147단어와 순차 비교하면 토크나이저가 곧 병목 — 한 번에 좁혀야 한다" },
    { lead: "집합이 고정이다", desc: "키워드 목록은 빌드 타임에 완전히 결정 — 런타임에 늘지 않는다" },
  ], { x: 7.0, y: 1.85, w: 5.85, rowH: 1.45 });
  band(p, s, "고정 집합 + 잦은 조회 = 완전 해시의 교과서적 조건 — 다음 장", { y: 6.0 });
  s.addNotes("mkkeywordhash.c 머리 주석: \"might be implemented more directly using a hand-written hash table\" — 크기와 속도 둘 다가 동기.");
}

// ---------- S24 완전 해시 아이디어
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T2", title: "완전 해시 — 충돌 없는 최소 테이블을 미리 찾아둔다", n: 28, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.15, size: 13,
    header: "build/keywordhash.h : keywordCode() 해시식 · v3.54.1",
    lines: [
      "i = ((charMap(z[0])*4) ^ (charMap(z[n-1])*3) ^ n*1) % 127;",
    ],
    hl: [0],
    note: "첫 글자 · 끝 글자 · 길이 — 세 값만으로 127 칸 중 한 칸을 고른다",
  });
  const slotY = 3.6, sw = 0.55;
  s.addText("aKWHash[127] 슬롯 (첫 15칸 도식)", { x: MAR, y: slotY - 0.34, w: 6, h: 0.28, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  const filled = [0, 1, 2, 3, 4, 5, 8], vals = [84, 92, 134, 82, 105, 29, 94];
  for (let i = 0; i < 15; i++) {
    const fi = filled.indexOf(i);
    s.addShape(p.shapes.RECTANGLE, { x: MAR + i * (sw + 0.04), y: slotY, w: sw, h: 0.55, fill: { color: fi >= 0 ? TK_COLOR : C.tint }, line: { color: C.line, width: 0.75 } });
    if (fi >= 0) s.addText(String(vals[fi]), { x: MAR + i * (sw + 0.04), y: slotY, w: sw, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, bold: true, color: C.white, margin: 0 });
  }
  s.addText("빈칸은 0 — 값은 키워드 번호(1~147). 칸마다 단어가 겹치지 않도록 생성기가 계수(127)와 가중치(4·3·1)를 빌드 타임에 미리 탐색했다", { x: MAR, y: slotY + 0.68, w: 8.9, h: 0.55, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  card(p, s, { x: 9.75, y: 3.28, w: 3.08, h: 1.6, fill: C.accentSoft, title: "Hash score: 231", body: "생성물 머리의 탐색 결과 기록 — 생성 1회 비용으로 실행마다 조회가 싸진다", tY: 3.48, ts: 15 });
  band(p, s, "완전 해시 = 빌드 타임 탐색 1회 ↔ 런타임 조회 최소 — 다음 장부터 생성물을 열어본다", { y: 5.35 });
  s.addNotes("231·127·147 모두 생성물 헤더 실측. 완전 해시 탐색은 사람이 손으로 못 하는 이유(31장).");
}

// ---------- S25 mkkeywordhash.c 읽기
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T3", title: "mkkeywordhash.c — 입력은 사람이 쓴 키워드 표", n: 29, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 3.0, size: 12,
    header: "tool/mkkeywordhash.c : aKeywordTable[] (177행~) · v3.54.1",
    lines: [
      "static Keyword aKeywordTable[] = {",
      "  { \"ABORT\",     \"TK_ABORT\",  CONFLICT|TRIGGER, 0 },",
      "  { \"ACTION\",    \"TK_ACTION\", FKEY,             0 },",
      "  { \"ADD\",       \"TK_ADD\",    ALTER,            1 },",
      "  { \"ALL\",       \"TK_ALL\",    ALWAYS,           0 },",
      "  ...",
      "  { \"SELECT\",    \"TK_SELECT\", ALWAYS,           10 },",
      "  ...",
      "  { \"WHERE\",     \"TK_WHERE\",  ALWAYS,           10 },",
      "};  /* 항목 148개 (grep 실측) */",
    ],
    hl: [1, 6, 8],
    note: "1주 덱 33장에서 인용했던 바로 그 표 — 오늘 시연(47장)이 +1줄하는 곳도 여기다",
  });
  card(p, s, { x: MAR, y: 5.22, w: 6.0, h: 1.6, fill: C.tint2, title: "네 열의 뜻", body: "이름 · TK_ 토큰 · 빌드 옵션 mask · 해시 사슬 우선순위(priority)", tY: 5.38, ts: 14.5 });
  card(p, s, { x: 6.8, y: 5.22, w: 6.03, h: 1.6, fill: C.tint2, title: "priority 10은?", body: "자주 쓰는 SELECT·WHERE를 충돌 사슬 앞쪽에 두는 배치 — 27장", tY: 5.38, ts: 14.5 });
  s.addNotes("ABORT 행 원문 그대로 — 1주 인용 사실 재확인. mask는 옵션 빌드에서 키워드 제외(61장 148→147).");
}

// ---------- S26 keywordCode() 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T3", title: "keywordCode() — 생성된 판별 함수", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 3.0, size: 12.5,
    header: "build/keywordhash.h : keywordCode() · v3.54.1 (생성물)",
    lines: [
      "static i64 keywordCode(const char *z, i64 n, int *pType){",
      "  i = ((charMap(z[0])*4) ^ (charMap(z[n-1])*3) ^ n*1) % 127;",
      "  for(i=(int)aKWHash[i]; i>0; i=aKWNext[i]){",
      "    if( aKWLen[i]!=n ) continue;",
      "    zKW = &zKWText[aKWOffset[i]];",
      "    if( (z[0]&~0x20)!=zKW[0] ) continue;",
      "    ... /* 앞두 글자 선검사 후 나머지 비교 */",
      "    *pType = aKWCode[i];   /* TK_SELECT 등 */",
      "    break;",
      "  }",
      "  return n;   /* 키워드 아니면 *pType는 TK_ID 그대로 */",
      "}",
    ],
    hl: [1, 2, 7],
    note: "해시 1회 → 슬롯 1개 → 길이·글자 비교 — 키워드가 아니면 아무 일 없이 식별자로 귀환",
  });
  card(p, s, { x: MAR, y: 5.22, w: 6.0, h: 1.6, fill: C.tint, title: "사람이 쓴 코드가 아니다", body: "함수 뒤에 testcase(i==1) … (i==147) 나열이 이어진다 — 기계의 서명", tY: 5.38, ts: 14.5 });
  card(p, s, { x: 6.8, y: 5.22, w: 6.03, h: 1.6, fill: C.tint2, title: "charMap()", body: "대소문자 통일 변환 — tokenize.c가 제공하고 해시가 사용 (30장)", tY: 5.38, ts: 14.5 });
  s.addNotes("aKWNext 사슬은 완전 해시의 예비 안전장치 — 실측 표에도 충돌 몇 개가 남는다(스코어 231).");
}

// ---------- S27 aKWHash
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T3", title: "aKWHash — 해시값에서 키워드 번호로 가는 색인", n: 31, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.2, size: 12.5,
    header: "build/keywordhash.h : aKWHash · v3.54.1 (생성물)",
    lines: [
      "/* aKWHash[i] is the hash value for the i-th keyword */",
      "static const unsigned char aKWHash[127] = {",
      "    84,  92, 134,  82, 105,  29,   0,   0,",
      "    94,   0,  85,  72,   0,  53,  35,  86,",
      "    15,   0,  42,  97,  54,  89, 135,  19,",
      "    ...",
      "};",
    ],
    hl: [2],
    note: "값 = 키워드 번호(1~147), 0 = 빈 슬롯 — 해시값이 곧 배열 인덱스인 완전 함수 구성",
  });
  rows3(p, s, [
    { lead: "크기 127의 뜻", desc: "해시 %127 — 키워드 147개보다 작은 표로도 배치가 가능하도록 생성기가 계수를 골랐다" },
    { lead: "충돌이 남으면", desc: "aKWNext[] 사슬로 이어 찾는다 — 남은 충돌은 몇 개뿐 (priority가 사슬 순서를 정한다)" },
  ], { y: 4.55, rowH: 0.95 });
  band(p, s, "발취 앞 두 행은 원문 수치 그대로 — 3행째부터 생략", { y: 6.35 });
  s.addNotes("25장 priority 설명의 회수: SELECT·WHERE(10)이 사슬 앞. aKWNext 발취는 keywordCode(26장) 참조.");
}

// ---------- S28 aKWOffset
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T3", title: "aKWOffset — 압축 텍스트의 몇 번째 글자부터", n: 32, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.0, size: 12.5,
    header: "build/keywordhash.h : aKWOffset · v3.54.1 (생성물)",
    lines: [
      "static const unsigned short int aKWOffset[148] = {0,",
      "     0,   2,   2,   8,   9,  14,  16,  20,  23,",
      "    25,  25,  29,  33,  36,  41,  46,  48,  53,",
      "    ...",
      "};",
    ],
    hl: [1],
    note: "1번=0, 2번=2, 3번=2 — REINDEX·INDEXED·INDEX가 한 문자열 안의 같은 지점을 가리킨다",
  });
  s.addText("REINDEXED…", { x: MAR, y: 4.3, w: 8, h: 0.45, fontFace: MONO, fontSize: 19, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: MAR, y: 4.77, w: 12.33, h: 0.06, fill: { color: C.primMid } });
  ["offset 0", "offset 2", "offset 8", "offset 9"].forEach((o, i) => {
    const ly = i % 2 === 0 ? 4.88 : 5.12;
    s.addText(o, { x: MAR + [0, 0.81, 1.74, 1.9][i], y: ly, w: 0.85, h: 0.28, fontFace: MONO, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  });
  card(p, s, { x: MAR, y: 5.46, w: 6.0, h: 1.4, fill: C.tint2, title: "INDEX의 저장소는 없다", body: "\"REINDEX\" 안의 I-N-D-E-X 위치(2)를 가리킬 뿐 — 단어당 저장이 아니다", tY: 5.64, ts: 14 });
  card(p, s, { x: 6.8, y: 5.46, w: 6.03, h: 1.4, fill: C.tint2, title: "누가 위치를 찾나", body: "mkkeywordhash.c 445행 \"Look for short keywords embedded in longer keywords\" — 빌드 타임 전수 탐색", tY: 5.64, ts: 14 });
  s.addNotes("unsigned short = 2바이트 오프셋(667바이트면 충분). [148]은 0번 더미 + 147 키워드.");
}

// ---------- S29 zKWText
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T3", title: "zKWText — 모든 키워드를 한 문자열에", n: 33, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.85, size: 12,
    header: "build/keywordhash.h : zKWText · v3.54.1 (생성물)",
    lines: [
      "/* zKWText[] encodes 1007 bytes of keyword text in 667 bytes */",
      "static const char zKWText[666] = {",
      "  'R','E','I','N','D','E','X','E','D','E','S','C',",
      "  'A','P','E','A','C','H','E','C','K','E','Y','B',",
      "  'E','F','O','R','E','I','G','N','O','R','E','G',",
      "  ...",
      "};",
      "/* REINDEXED ESCAPE ACHECKEY BEFOREIGNOREGEXPLAIN... */",
    ],
    hl: [0, 2],
    note: "147개 키워드 원문 1007바이트를 겹침 저장 한 방에 666바이트로 — 340바이트 절약",
  });
  rows3(p, s, [
    { lead: "공간 절약 트릭", desc: "단어를 따로 저장하지 않고 긴 단어 속에 짧은 단어가 겹쳐 들어가게 배치 (INDEX ⊂ REINDEX)" },
    { lead: "왜 굳이", desc: "생성물 머리 주석: 임베디드의 제한된 메모리 — \"size of the code is substantially reduced\"" },
  ], { y: 4.95, rowH: 0.9 });
  s.addNotes("1007→667·zKWText[666] 헤더 실측. R-E-I-N-D-E-X-E-D… 첫 36글자 발취 원문 그대로.");
}

// ---------- S30 대소문자 무시
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T2", title: "대소문자 무시 — 키워드는 통일 변환 뒤에 계산한다", n: 34, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.15, size: 12.5,
    header: "src/tokenize.c : charMap() + keywordhash.h : 비교 · v3.54.1",
    lines: [
      "/* tokenize.c */",
      "# define charMap(X) sqlite3UpperToLower[(unsigned char)X]",
      "/* keywordhash.h — 해시와 비교 모두 변환 후 */",
      "i = ((charMap(z[0])*4) ^ (charMap(z[n-1])*3) ^ n) % 127;",
      "if( (z[0]&~0x20)!=zKW[0] ) continue;  /* 대소문자 무시 */",
      "while( j<n && (z[j]&~0x20)==zKW[j] ){ j++; }",
    ],
    hl: [1, 5],
    note: "&~0x20 = 대문자 비트를 끈 비교 — SeLeCt도 SELECT로 보인다 (zKWText는 전부 대문자)",
  });
  ["SeLeCt", "select", "SELECT"].forEach((t, i) => {
    chip(p, s, MAR + i * 2.2, 4.45, 2.0, 0.72, t, "→ TK_SELECT", { fill: C.tint, ts: 13, bs: 10 });
    if (i < 2) arrow(p, s, MAR + i * 2.2 + 2.02, 4.81, MAR + (i + 1) * 2.2 - 0.02, 4.81, { width: 1.5 });
  });
  band(p, s, "식별자 원문은 그대로 — 대소문자를 무시하는 건 키워드 판별뿐, Token{z,n}은 원문을 가리킨다", { y: 5.6 });
  s.addNotes("charMap은 EBCDIC에서는 별도 변환 — 분류표와 같은 이중 세계(원문 #ifdef).");
}

// ---------- S31 "코드가 코드를 만든다" 2호
{
  const s = p.addSlide();
  frame(p, s, { block: "키워드 해시", type: "T2", title: "\"코드가 코드를 만든다\" 2호 — 생성기 관점 정리", n: 35, total: T, weekLabel: WK });
  const gens = [
    ["1호 lemon (1주 소개)", "parse.y (문법)", "parse.c · parse.h (5주)"],
    ["2호 mkkeywordhash (오늘)", "aKeywordTable[] (표 148행)", "keywordhash.h (482행)"],
  ];
  gens.forEach((g, i) => {
    const y = 1.8 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 2.9, h: 1.2, rectRadius: 0.08, fill: { color: C.accentSoft } });
    s.addText(g[0], { x: MAR + 0.2, y, w: 2.5, h: 1.2, valign: "middle", fontFace: F, fontSize: 14, bold: true, color: C.accentText, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.0, y: y + 0.15, w: 3.4, h: 0.9, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(g[1], { x: 4.15, y: y + 0.15, w: 3.1, h: 0.9, valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
    arrow(p, s, 7.45, y + 0.6, 8.35, y + 0.6, { width: 2.5 });
    s.addText("생성", { x: 7.35, y: y + 0.18, w: 1.0, h: 0.3, align: "center", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.4, y: y + 0.15, w: 4.43, h: 0.9, rectRadius: 0.07, fill: { color: C.prim }, shadow: shadow() });
    s.addText(g[2], { x: 8.55, y: y + 0.15, w: 4.15, h: 0.9, valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: C.white, margin: 0 });
  });
  rows3(p, s, [
    { lead: "공통 패턴", desc: "입력은 사람이 쓴 선언(문법·표) — 출력은 사람이 쓸 수 없는 기계 코드(완전 해시·상태 테이블)" },
    { lead: "수정은 항상 원본에서", desc: "keywordhash.h를 고치지 않고 mkkeywordhash.c를 고친다 — 시연 1호(47장)가 보여줄 것" },
  ], { y: 4.95, rowH: 0.85 });
  s.addNotes("1주 5장 '생성물 구분'의 두 번째 실례. git 트리에는 parse.c·keywordhash.h가 없다(2주 53장).");
}

// ---------- D4 섹션: RunParser — 파서에게 토큰을 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: 'RunParser — 파서에게 토큰을', bridge: '완전 해시의 비밀을 봤다', q: '누가 이 토큰을 소비하나?', n: 36, total: T, weekLabel: WK });
}

// ---------- S32 sqlite3RunParser 개관
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "sqlite3RunParser 개관 — 토크나이저의 유일한 손님", n: 37, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.2, y: 1.75, w: 2.6, h: 0.8, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.line, width: 1 } });
  s.addText("zSql (남은 입력)", { x: 1.2, y: 1.75, w: 2.6, h: 0.8, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  const bx = 4.6, bw = 3.9, bh = 1.05;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: 1.62, w: bw, h: bh, rectRadius: 0.08, fill: { color: TK_COLOR }, shadow: shadow() });
  s.addText("sqlite3GetToken(zSql, &t)", { x: bx, y: 1.62, w: bw, h: bh, align: "center", valign: "middle", fontFace: MONO, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 3.83, 2.15, 4.57, 2.15, { width: 2 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.3, y: 1.62, w: 3.53, h: bh, rectRadius: 0.08, fill: { color: LAYERS[2].c }, shadow: shadow() });
  s.addText("sqlite3Parser(...)", { x: 9.3, y: 1.62, w: 3.53, h: bh, align: "center", valign: "middle", fontFace: MONO, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
  const gates = [["TK_SPACE · TK_COMMENT", "스킵 → continue"], ["TK_ILLEGAL", "에러 → break"], ["그 외 토큰", "파서로 전달"]];
  gates.forEach((g, i) => {
    const y = 3.1 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.6, y, w: 3.9, h: 0.64, rectRadius: 0.06, fill: { color: i === 2 ? C.tint : C.tint2 }, line: { color: i === 2 ? TK_COLOR : C.line, width: i === 2 ? 1.5 : 1 } });
    s.addText(g[0], { x: 4.75, y, w: 2.3, h: 0.64, valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(g[1], { x: 7.0, y, w: 1.45, h: 0.64, valign: "middle", align: "right", fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  arrow(p, s, 6.55, 2.7, 6.55, 3.06, { width: 2 });
  arrow(p, s, 8.53, 2.15, 9.27, 2.15, { width: 2 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.2, y: 3.1, w: 2.6, h: 2.2, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  s.addText([
    { text: "while( 1 ) {", options: { fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, breakLine: true } },
    { text: "토큰 뽑기", options: { fontFace: F, fontSize: 11.5, color: C.muted, breakLine: true } },
    { text: "분류·전달", options: { fontFace: F, fontSize: 11.5, color: C.muted, breakLine: true } },
    { text: "zSql += n", options: { fontFace: MONO, fontSize: 11.5, color: C.primDeep, breakLine: true } },
    { text: "}", options: { fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep } },
  ], { x: 1.4, y: 3.28, w: 2.2, h: 1.9, margin: 0 });
  card(p, s, { x: 9.3, y: 3.55, w: 3.53, h: 1.75, fill: C.tint, title: "유일한 손님", body: "GetToken를 부르는 곳은 RunParser뿐 — 토크나이저는 파서의 부속품", tY: 3.75, ts: 14 });
  band(p, s, "33~38장이 이 루프를 6장에 걸쳐 밟는다 — 토큰 하나의 일生", { y: 5.85 });
  s.addNotes("개관 지도. 스킵·에러·전달 3갈래가 루프의 전부 — 다음 장 골격 발취와 1:1 대응.");
}

// ---------- S33 루프 골격 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "루프 골격 — 뽑아서, 전달하고, 전진한다", n: 38, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3RunParser() · v3.54.1",
    lines: [
      "while( 1 ){",
      "  n = sqlite3GetToken((u8*)zSql, &tokenType);",
      "  mxSqlLen -= n;",
      "  if( mxSqlLen<0 ){ ... SQLITE_TOOBIG ... }",
      "  /* 공백·주석·EOF·에러 갈래 (34~38장) */",
      "  pParse->sLastToken.z = zSql;",
      "  pParse->sLastToken.n = (u32)n;",
      "  sqlite3Parser(pEngine, tokenType, pParse->sLastToken);",
      "  lastTokenParsed = tokenType;",
      "  zSql += n;",
      "  if( pParse->rc!=SQLITE_OK ) break;",
      "}",
    ],
    hl: [1, 7, 9],
    note: "한 바퀴 = 토큰 하나 — 뽑기(GetToken) → 전달(Parser) → 전진(zSql += n)",
  });
  s.addNotes("mxSqlLen=SQLITE_LIMIT_SQL_LENGTH 가드도 루프 안(646행). sLastToken는 35장에서 다시.");
}

// ---------- S34 공백·주석 스킵
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "공백·주석 스킵 — 루프의 continue 두 개", n: 39, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3RunParser() · v3.54.1",
    lines: [
      "if( tokenType==TK_SPACE ){",
      "  zSql += n;",
      "  continue;",
      "}",
      "/* ... EOF·WINDOW 갈래 ... */",
      "}else if( tokenType==TK_COMMENT",
      "       && (db->init.busy",
      "           || (db->flags & SQLITE_Comments)!=0)",
      "){",
      "  zSql += n;   /* 주석 버리기 (기본) */",
      "  continue;",
      "}",
    ],
    hl: [0, 5, 10],
    note: "버리는 결정은 토크나이저가 아니라 루프 — 주석 보존 옵션을 켜면 이 갈래만 건너뛴다",
  });
  s.addNotes("정책(버릴지)과 메커니즘(만들기)의 분리. SQLITE_Comments=SQLITE_DBCONFIG_ENABLE_COMMENTS(기본 켬). 스키마 재파싱 중엔 무조건 버림.");
}

// ---------- S35 파서에 토큰 전달
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "파서에 토큰 전달 — 호출 규약 세 개", n: 40, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3GetToken", "sqlite3Parser"],
    cur: 3,
    header: "src/tokenize.c + build/parse.h · v3.54.1",
    lines: [
      "pParse->sLastToken.z = zSql;",
      "pParse->sLastToken.n = (u32)n;",
      "sqlite3Parser(pEngine, tokenType, pParse->sLastToken);",
      "",
      "/* parse.h : void sqlite3Parser(",
      "     void*, int, Token, ...);   반환값 없음 */",
      "",
      "lastTokenParsed = tokenType;  /* 38장 EOF 판정용 */",
    ],
    hl: [2],
    note: "인자 3개 = 종류(정수) + 토큰(z,n) — 반환값은 없고 성패는 pParse->rc에 남는다",
  });
  s.addNotes("pEngine = lemon이 만든 LALR(1) 상태 기계 1개 — 5주 본무대, 오늘은 검은 상자. sLastToken가 struct Token(6장)의 실사용 예.");
}

// ---------- S36 TK_ILLEGAL → 에러 메시지 조립
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "TK_ILLEGAL — \"unrecognized token\"이 조립되는 곳", n: 41, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3GetToken", "sqlite3ErrorMsg"],
    cur: 3,
    header: "src/tokenize.c : sqlite3RunParser() · v3.54.1",
    lines: [
      "}else if( tokenType!=TK_QNUMBER ){",
      "  Token x;",
      "  x.z = zSql;",
      "  x.n = (u32)n;",
      "  sqlite3ErrorMsg(pParse,",
      "      \"unrecognized token: \\\"%T\\\"\", &x);",
      "  break;",
      "}",
    ],
    hl: [4, 5],
  });
  term(p, s, {
    y: 5.5, h: 1.3, size: 11.5,
    lines: [
      "$ sqlite3 test.db \"SELECT $;\"",
      "unrecognized token: \"$\"        ← 3.54.1 셸 실측",
      "$ sqlite3 test.db \"SELECT 'abc\"",
      "unrecognized token: \"'abc\"      ← 21장 사례가 여기서 만들어진다",
    ],
  });
  s.addNotes("%T 포맷이 Token{z,n}을 원문 그대로 찍는다 — 위치 계산은 이미 zSql이 알고 있음. break 직후 39장 에러 경로로.");
}

// ---------- S37 세미콜론에서 멈추는 이유
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "세미콜론에서 멈추는 이유 — 한 번 prepare = 한 문장", n: 42, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3FinishCoding"],
    cur: 2,
    header: "parse.y : 173행 + build.c : 275행 · v3.54.1",
    lines: [
      "/* parse.y */",
      "cmdx ::= cmd.  { sqlite3FinishCoding(pParse); }",
      "",
      "/* build.c : sqlite3FinishCoding */",
      "  sqlite3VdbeMakeReady(v, pParse);",
      "  pParse->rc = SQLITE_DONE;   /* 문장 완성! */",
      "",
      "/* tokenize.c 루프 — 곧바로 탈출 */",
      "  if( pParse->rc!=SQLITE_OK ) break;",
    ],
    hl: [6, 9],
    note: "문장이 완결되는 순간 rc=SQLITE_DONE → 루프 탈출 → zSql은 다음 문장 시작을 가리킨다",
  });
  band(p, s, "남은 입력은 *pzTail로 쉘에 돌아가고(exec·.read의 이중 루프) 다시 prepare된다 — RunParser 자체는 세미콜론에서 안 멈춘다", { y: 6.2 });
  s.addNotes("'문장 완결' 시점의 rc 갱신이 루프를 멈춘다 — 이 차이가 시험 포인트. prepare.c 812행 *pzTail = sParse.zTail.");
}

// ---------- S38 EOF 처리와 루프 탈출
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T5", title: "EOF 처리 — 입력 끝에서 가짜 세미콜론 두 개", n: 43, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3Prepare", "sqlite3RunParser", "sqlite3GetToken"],
    cur: 1,
    header: "src/tokenize.c : sqlite3RunParser() · v3.54.1",
    lines: [
      "if( zSql[0]==0 ){",
      "  /* 끝에서 TK_SEMI와 0을 순서대로 보낸다 */",
      "  if( lastTokenParsed==TK_SEMI ){",
      "    tokenType = 0;      /* 정말 끝 — 파서 종료 */",
      "  }else if( lastTokenParsed==0 ){",
      "    break;",
      "  }else{",
      "    tokenType = TK_SEMI; /* 자동 세미콜론 */",
      "  }",
      "  n = 0;",
      "}",
    ],
    hl: [2, 6, 8],
    note: "'SELECT 1'처럼 세미콜론 없는 입력도 문장이 되는 이유 — 끝에서 TK_SEMI를 한 번 더 보낸다",
  });
  s.addNotes("lastTokenParsed = 직전 토큰 하나만 기억하는 루프의 유일한 상태. 원문 주석: \"call the parser two more times with tokens TK_SEMI and 0\".");
}

// ---------- S39 루프 탈출 후 pParse 상태
{
  const s = p.addSlide();
  frame(p, s, { block: "추적 · RunParser", type: "T2", title: "루프 탈출 후 — 성패는 파싱 객체에 남는다", n: 44, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["pParse 필드", "값", "누가 읽나"],
    colW: [3.4, 4.93, 4.0],
    rows: [
      ["rc", "SQLITE_DONE(성공) · 오류 코드", "prepare → API 반환값"],
      ["nErr", "에러 개수 (RunParser 반환값)", "호출자"],
      ["zErrMsg", "\"near ...: syntax error\" 등", "sqlite3_errmsg 체인"],
      ["zTail", "마지막 읽은 위치 = 다음 문장 시작", "prepare *pzTail → 쉘"],
      ["sLastToken", "마지막 토큰 {z,n}", "5주 파서 규칙 코드"],
    ],
    rowH: 0.56, fs: 12,
    hlRow: 3,
  });
  codePanel(p, s, {
    y: 5.5, h: 0.95, size: 12,
    header: "src/tokenize.c : 루프 탈출 직후 · v3.54.1",
    lines: [
      "pParse->zTail = zSql;   /* 남은 입력의 시작 */",
      "return nErr;",
    ],
    hl: [0],
  });
  s.addNotes("Parse는 2주 17장 '공유 사무실' — 이 필드들이 오늘 채워진 셈. zTail은 37장 계약의 실체.");
}

// ---------- D5 섹션: 변형 — 폴백과 따옴표 4종 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: "변형 — 폴백과 따옴표 4종", bridge: "주 루프까지 읽었다", q: "예약어를 식별자로 쓰는 비결은?", n: 45, total: T, weekLabel: WK });
}

// ---------- S40 키워드 폴백
{
  const s = p.addSlide();
  frame(p, s, { block: "변형", type: "T2", title: "키워드 폴백 — 키워드를 식별자로 쓸 수 있는 이유", n: 46, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.3, size: 12.5,
    header: "src/parse.y : 272행 %fallback · v3.54.1",
    lines: [
      "%fallback ID",
      "  ABORT ACTION AFTER ANALYZE ASC ATTACH",
      "  BEFORE BEGIN BY CASCADE CAST COLUMNKW",
      "  ...",
      "  ROLLBACK SAVEPOINT TEMP TRIGGER VACUUM",
      "  VIEW VIRTUAL WITH WITHOUT",
    ],
    hl: [0],
    note: "이 목록의 키워드는 문법이 안 맞으면 ID(식별자)로 재해석 — 칼럼명 begin, 테이블명 temp가 가능",
  });
  codePanel(p, s, {
    y: 4.95, h: 1.5, size: 12,
    header: "build/parse.c : yyFallback + sqlite3ParserFallback (6330행) · v3.54.1",
    lines: [
      "static const YYCODETYPE yyFallback[] = {",
      "   60,  /*    EXPLAIN => ID */",
      "   60,  /*      BEGIN => ID */",
      "int sqlite3ParserFallback(int iToken){ return yyFallback[iToken]; }",
    ],
    hl: [1, 2],
  });
  s.addNotes("선언(parse.y) → lemon 생성(yyFallback 표) → tokenize.c의 getToken()도 참조(원문 208행) — 3사 연쇄(62장).");
}

// ---------- S41 따옴표 4종 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "변형", type: "T2", title: "따옴표 4종 — ' \" [ ` 의 쓰임", n: 47, total: T, weekLabel: WK });
  const qs = [
    ["'", "문자열 리터럴", "TK_STRING", "'it''s'", "SQL 표준"],
    ["\"", "따옴표 식별자", "TK_ID", "\"order\"", "SQL 표준"],
    ["[ ]", "괄호 식별자", "TK_ID", "[order]", "MS SQL 호환"],
    ["`", "백틱 식별자", "TK_ID", "`order`", "MySQL 호환"],
  ];
  qs.forEach((q, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.8, w: 2.95, h: 2.5, rectRadius: 0.08, fill: { color: i === 0 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(q[0], { x: x + 0.2, y: 1.98, w: 2.55, h: 0.55, fontFace: MONO, fontSize: 26, bold: true, color: C.primDeep, margin: 0 });
    s.addText(q[1], { x: x + 0.2, y: 2.6, w: 2.55, h: 0.35, fontFace: F, fontSize: 13.5, bold: true, color: C.text, margin: 0 });
    s.addText(q[2], { x: x + 0.2, y: 3.0, w: 2.55, h: 0.32, fontFace: MONO, fontSize: 12, bold: true, color: i === 0 ? C.accentText : C.primDeep, margin: 0 });
    s.addText(q[3], { x: x + 0.2, y: 3.38, w: 2.55, h: 0.32, fontFace: MONO, fontSize: 12, color: C.muted, margin: 0 });
    s.addText(q[4], { x: x + 0.2, y: 3.76, w: 2.55, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  });
  band(p, s, "코드에서는 2갈래뿐 — CC_QUOTE(' \")` 3종)·CC_QUOTE2([) 1종, 결과도 TK_STRING 아니면 TK_ID", { y: 4.75 });
  rows3(p, s, [
    { lead: "왜 4종이나", desc: "다른 엔진의 SQL을 그대로 실행시키기 위한 호환성 — 문법이 아니라 토크나이저가 흡수한다" },
  ], { y: 5.55, rowH: 0.85 });
  s.addNotes("order는 키워드지만 \"order\"·[order]는 식별자 — 40장 폴백과 함께 '키워드를 이름으로' 쓰는 두 경로.");
}

// ---------- S42 따옴표 4종 ② 대조표 (➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "변형", type: "T2", title: "따옴표 4종 대조표", n: 48, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["기호", "이스케이프", "표준 호환", "예시", "결과 토큰"],
    colW: [1.7, 3.0, 2.9, 2.83, 1.9],
    rows: [
      ["'…'", "'' 두 번 반복", "SQL 표준", "'it''s'", "TK_STRING"],
      ["\"…\"", "\"\" 두 번 반복", "SQL 표준", "\"it\"\"s\"", "TK_ID"],
      ["[…]", "없음 — ] 즉시 종결", "비표준 (MS SQL)", "[order]", "TK_ID"],
      ["`…`", "`` 두 번 반복", "비표준 (MySQL)", "`it``s`", "TK_ID"],
    ],
    rowH: 0.62, fs: 12,
  });
  band(p, s, "CC_QUOTE 루프가 ' \" ` 세 종의 이스케이프를 동일 처리 — [ ]만 CC_QUOTE2로, ]를 만나면 즉시 종결(원문 499행)", { y: 5.6 });
  s.addNotes("대조표 ➕. \"\"·`` 이스케이프는 표준 ' ' 규칙과 동일 — [ ]만 예외(탈출 없음).");
}

// ---------- S43 매개변수 토큰
{
  const s = p.addSlide();
  frame(p, s, { block: "변형", type: "T2", title: "매개변수 토큰 — ? $ @ : 네 가지 접두", n: 49, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.5, size: 12.5,
    header: "src/tokenize.c : sqlite3GetToken() · v3.54.1",
    lines: [
      "case CC_VARNUM: {          /* '?' */",
      "  *tokenType = TK_VARIABLE;",
      "  for(i=1; sqlite3Isdigit(z[i]); i++){}",
      "  return i;                /* ? ?1 ?123 */",
      "}",
      "case CC_DOLLAR:",
      "case CC_VARALPHA: {        /* '$' '@' ':' '#' */",
      "  *tokenType = TK_VARIABLE;  /* $v @v :v */",
    ],
    hl: [1, 6, 7],
    note: "네 접두 전부 TK_VARIABLE 하나로 — 번호 매김은 파싱 중 pParse->nVar/pVList가 담당",
  });
  card(p, s, { x: MAR, y: 4.8, w: 6.0, h: 1.62, fill: C.tint, title: "2주 bind와의 연결", body: "prepare가 ? 개수를 세고 자리를 기억 → bind_*(1, 값)이 채운다", tY: 4.98, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.8, w: 6.03, h: 1.62, fill: C.tint2, title: "이름 없으면 즉시 실패", body: "$·@·: 뒤에 글자가 없으면 TK_ILLEGAL — \"$;\" 실측 에러(21장)", tY: 4.98, ts: 14.5 });
  s.addNotes("TCL 변수 $(...)·:: 지원 흔적이 원문에 ifdef로 남아 있음(SQLITE_OMIT_TCL_VARIABLE).");
}

// ---------- S44 유니코드 식별자
{
  const s = p.addSlide();
  frame(p, s, { block: "변형", type: "T2", title: "유니코드 식별자 — ASCII 밖은 전부 식별자 글자", n: 50, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.5, size: 12.5,
    header: "src/tokenize.c : IdChar + aiClass · v3.54.1",
    lines: [
      "#define IdChar(C)  ((sqlite3CtypeMap[(unsigned char)C]&0x46)!=0)",
      "",
      "/* aiClass ASCII 표 0x80 이상 — 전부 27 */",
      "/* 8x */  27, 27, 27, 27, 27, 27, 27, 27,",
      "/* 9x */  27, 27, 27, 27, 27, 27, 27, 27,",
      "/* ... Fx 행까지 동일 — 27 = CC_ID */",
      "",
      "/* 원문 주석: high-order bit set 문자는",
      "   모두 식별자에 쓸 수 있다 */",
    ],
    hl: [0, 3, 8],
    note: "UTF-8 바이트(0x80+)라면 무엇이든 식별자로 — 정규화·유효성 검사는 하지 않는다",
  });
  rows3(p, s, [
    { lead: "설계의 절약", desc: "코드포인트 해석 없이 첫 바이트 분류만으로 결정 — 유니코드 지식이 토크나이저에 없다" },
    { lead: "대소문자 규칙은 더 아래", desc: "ASCII 범위만 비교(30장 charMap) — 유니코드 폴딩은 8주 함수의 몫" },
  ], { y: 4.75, rowH: 0.9 });
  s.addNotes("SELECT 값 FROM t; 도 동작한다. '$'가 식별자 중간에 허용되는 것도 IdChar(티켓 #1066, 비문서화).");
}

// ---------- S45 변형 정리 표
{
  const s = p.addSlide();
  frame(p, s, { block: "변형", type: "T2", title: "변형 정리 — 예외 4종, 주인은 각각 다르다", n: 51, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["변형", "규칙의 주인", "코드에서의 실현"],
    colW: [3.1, 3.9, 5.33],
    rows: [
      ["키워드 폴백", "parse.y (문법)", "%fallback ID → yyFallback 테이블 (40장)"],
      ["따옴표 4종", "tokenize.c (분류표)", "CC_QUOTE · CC_QUOTE2 두 case (41~42장)"],
      ["매개변수 4접두", "tokenize.c (분류표)", "CC_VARNUM · CC_DOLLAR · CC_VARALPHA (43장)"],
      ["유니코드 식별자", "aiClass[] 표", "0x80 이상 전부 CC_ID=27 (44장)"],
    ],
    rowH: 0.66, fs: 12.5,
  });
  band(p, s, "공통점 — switch 본체는 변하지 않고 표와 문법 선언이 흡수한다 (13주 확장점 총표 예고)", { y: 5.4 });
  s.addNotes("4변형이 전부 '선언으로 흡수' — 시연 1호(키워드 추가)도 같은 정신: 표 1줄.");
}

// ---------- S46 토크나이저는 몇 줄인가
{
  const s = p.addSlide();
  frame(p, s, { block: "규모", type: "T2", title: "토크나이저는 899줄 — 정독 가능한 첫 파일", n: 52, total: T, weekLabel: WK });
  s.addText("899", { x: MAR, y: 1.7, w: 4.6, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("줄 — src/tokenize.c 전체 (version-3.54.1 실측)", { x: MAR + 0.05, y: 3.05, w: 5.4, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  s.addText("계획 메모의 '600줄' 감각 → 실측 899줄 — 여전히 가장 작은 축", { x: MAR + 0.05, y: 3.43, w: 5.4, h: 0.32, fontFace: F, fontSize: 11, color: C.primMid, margin: 0 });
  rows3(p, s, [
    { lead: "몸통은 GetToken 약 290줄", desc: "switch 31케이스가 전부 — 9~21장에서 이미 절반을 읽었다" },
    { lead: "RunParser 약 175줄", desc: "32~38장의 루프 — 나머지 절반" },
    { lead: "비교감각", desc: "생성물 parse.c 6,338줄 · btree.c 11,658줄(2주 실측) — 원본이 작고 생성물이 크다" },
  ], { x: 6.35, y: 1.8, w: 5.5, rowH: 1.4 });
  band(p, s, "오늘 배운 지도만 있으면 하루에 다 읽는다 — 정독 과제로 배당 (57장)", { y: 6.0 });
  s.addNotes("899=wc 실측. 구성: 분류표 ~170줄 + GetToken 273~566행 + RunParser 566~740행 + normalize 등.");
}

// ---------- D6 섹션: 실증 — 변경 1호 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "실증 — 변경 1호", bridge: "토크나이저 전체를 읽었다", q: "토큰만 되고 파싱은 안 되는 걸 보여주자", n: 53, total: T, weekLabel: WK });
}

// ---------- S47 시연 안내 (변경 1호)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 안내 — 변경 1호: 키워드 추가", n: 54, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.15, size: 13,
    lines: [
      "$ git apply patches/week04-keyword.patch",
      "$ make",
      "목표   키워드 1개(PANGYO) 추가 → 토큰 인식 확인",
      "기대   'near \"PANGYO\"' 에러가 다른 문장으로 바뀐다",
      "질문   다시 만들어져야 할 파일은 무엇일까?",
    ],
  });
  card(p, s, { x: MAR, y: 4.1, w: 6.0, h: 1.62, fill: C.tint, title: "diff는 미리 준비", body: "부록 시연 1 패치 — 수업 중 타이핑 없음(1주 원칙)", tY: 4.28, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.1, w: 6.03, h: 1.62, fill: C.tint2, title: "빌드 안전 조건", body: "새 키워드는 기존 토큰(TK_EXPLAIN)에 매핑 — 문법 수정 없이 빌드 유지", tY: 4.28, ts: 14.5 });
  band(p, s, "실패가 포인트인 시연이다 — 돌아와서 52장 회수까지", { y: 5.95 });
  s.addNotes("25장 표에 +1줄. PANGYO→TK_EXPLAIN 선택 이유: 토큰만 생기고 문법은 그대로 — '토큰 되지만 파싱 안 됨'을 보여주기 위함.");
}

// ---------- S48 시연 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ① — git apply: 표에 1줄", n: 55, total: T, weekLabel: WK });
  term(p, s, { y: 1.7, h: 1.15, size: 13, lines: ["$ git apply patches/week04-keyword.patch", "$ git diff --stat", " tool/mkkeywordhash.c | 1 +"] });
  codePanel(p, s, {
    y: 3.2, h: 2.5, size: 12.5,
    header: "patches/week04-keyword.patch (diff) — 적용 결과",
    lines: [
      "  static Keyword aKeywordTable[] = {",
      "    { \"ABORT\",      \"TK_ABORT\",   CONFLICT|TRIGGER, 0 },",
      "+   { \"PANGYO\",     \"TK_EXPLAIN\", ALWAYS,           0 },",
      "    { \"ACTION\",     \"TK_ACTION\",  FKEY,             0 },",
      "    ...",
    ],
    hl: [2],
    note: "25장의 표 그대로에 1행 — 이름 · 토큰 · mask(ALWAYS) · priority(0)",
  });
  s.addNotes("화면은 git diff — 슬라이드엔 도구 화면 없음(3주 원칙), diff 내용만.");
}

// ---------- S49 시연 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ② — make: keywordhash.h 재생성", n: 56, total: T, weekLabel: WK });
  term(p, s, { y: 1.7, h: 1.15, size: 13, lines: ["$ make", "./mkkeywordhash > keywordhash.h"] });
  codePanel(p, s, {
    y: 3.2, h: 2.3, size: 12.5,
    header: "main.mk : 생성 규칙 (1487행) + 의존 (1358행) · v3.54.1",
    lines: [
      "keywordhash.h: mkkeywordhash$(B.exe)",
      "\t./mkkeywordhash$(B.exe) > $@",
      "",
      "tokenize.o: $(TOP)/src/tokenize.c keywordhash.h ...",
    ],
    hl: [1, 3],
    note: "도구가 재실행되고 생성물이 다시 쓰인다 — tokenize.o까지 재컴파일 (의존 선언이 이미 알고 있다)",
  });
  band(p, s, "47장 질문의 답 — 재생성 1개(keywordhash.h) · 재컴파일 다수, 소스 수정은 mkkeywordhash.c뿐", { y: 6.15 });
  s.addNotes("main.mk 발취 실측. 생성물이 아니라 원본을 고쳤다 — 2주 53장 원칙의 실연.");
}

// ---------- S50 시연 ③
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ③ — 에러 메시지가 달라진다", n: 57, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.6, size: 12.5,
    lines: [
      "$ ./sqlite3 test.db \"PANGYO;\"",
      "Parse error: near \"PANGYO\": syntax error",
      "                ^--- error here",
      "",
      "$ ./sqlite3 test.db \"PANGYO;\"        # 패치 후 (예상)",
      "Parse error: incomplete input",
    ],
  });
  rows3(p, s, [
    { lead: "'근처' 토큰이 달라졌다", desc: "before: 인식 불가 토큰 PANGYO → after: 토큰으로 인식되어 끝에서 문장 미완결 — 메시지 변화 = 토큰 인식의 증거" },
    { lead: "전 단계는 실측", desc: "패치 전 메시지와 ^ 위치 표시는 3.54.1 셸 실측 — after는 시연 당일 확인" },
  ], { y: 4.65, rowH: 1.0 });
  s.addNotes("'near'가 가리키는 토큰이 파서 에러 보고의 단위 — 토크나이저 결과가 에러 문장에 그대로 드러난다.");
}

// ---------- S51 시연 ④
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ④ — 토큰은 되지만, 파싱은 안 된다", n: 58, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.6, size: 12.5,
    lines: [
      "$ ./sqlite3 test.db \"SELECT PANGYO;\"   # 패치 전 (실측)",
      "no such column: PANGYO",
      "",
      "$ ./sqlite3 test.db \"SELECT PANGYO;\"   # 패치 후 (예상)",
      "near \"PANGYO\": syntax error",
    ],
  });
  card(p, s, { x: MAR, y: 4.65, w: 6.0, h: 1.62, fill: C.tint, title: "뒤로 간 것처럼 보이는 에러", body: "식별자였을 땐 문법이 통과(칼럼 조회 실패) — 키워드가 되자 문법이 그 자리를 모른다", tY: 4.83, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.65, w: 6.03, h: 1.62, fill: C.tint2, title: "오늘 시연의 결론", body: "토크나이저(인식)와 파서(수용)는 다른 층 — 문법 추가는 5주 변경 2호", tY: 4.83, ts: 14.5 });
  s.addNotes("패치 전 'no such column'은 파싱이 성공했다는 뜻 — 오히려 syntax error가 '키워드가 됨'의 증거.");
}

// ---------- S52 회수
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "회수 — 오늘의 실패가 5주의 재료", n: 59, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "지금 남은 것", desc: "PANGYO는 TK_EXPLAIN 토큰 — 문법 어디에도 그 자리가 없다 (syntax error)" },
    { lead: "5주 변경 2호", desc: "parse.y에 규칙 1개 추가 → 같은 SQL이 실행된다 — 4주 실패가 5주 완성의 대조실험" },
    { lead: "패치는 보관", desc: "patches/week04-keyword.patch — 15주 재시연 대장(부록 B) 등록, 되돌리기는 git checkout" },
  ], { y: 1.8, rowH: 1.3 });
  band(p, s, "강의 설계 메모: 시연은 실패를 보여주기 위해 실패한다 — 성공 시연보다 계층 경계가 선명해진다", { y: 5.95 });
  s.addNotes("58장에서 기록 절차. 5주 첫 장에서 이 슬라이드를 다시 띄운다(예고).");
}

// ---------- S53 핵심 3문장
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 60, total: T, weekLabel: WK });
  const stmts = [
    ["분류표 하나, switch 하나", "aiClass 31종 분류 → 첫 글자로 갈래 5종 — 상태 없음, lookahead 최대 1"],
    ["키워드는 완전 해시", "mkkeywordhash가 만든 keywordhash.h — 해시 1회·길이·대소문자 비교로 147종 판정"],
    ["토크나이저의 주인은 파서", "RunParser 루프가 뽑아 전달하고, 버림도 종결도 루프가 결정한다"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 각각 22장·24~29장·32~38장 대응.");
}

// ---------- S54 토크나이저 요약 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "토크나이저 요약 그림 — 문자에서 파서까지", n: 61, total: T, weekLabel: WK });
  s.addText("SELECT b FROM t WHERE a=2 ;", { x: MAR, y: 1.62, w: 12.33, h: 0.35, align: "center", fontFace: MONO, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
  const stages = [
    ["'S'", "입력 첫 글자", "aiClass['S'] → 1", C.tint],
    ["CC_KYWD0 (1)", "분류 번호", "switch 갈래 ⑤", C.tint],
    ["TK_SELECT", "토큰 종류", "keywordCode() 판정", C.tint],
    ["Token{z,n}", "토큰 한 개", "sLastToken", C.tint],
    ["sqlite3Parser()", "파서로 전달", "RunParser 루프", LAYERS[2].c],
  ];
  stages.forEach((st, i) => {
    const x = MAR + i * 2.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 2.3, h: 1.55, rectRadius: 0.08, fill: { color: st[3] }, shadow: shadow() });
    const dark = st[3] === LAYERS[2].c;
    s.addText(st[0], { x: x + 0.12, y: 2.28, w: 2.06, h: 0.5, align: "center", fontFace: MONO, fontSize: 13.5, bold: true, color: dark ? C.white : C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.12, y: 2.82, w: 2.06, h: 0.35, align: "center", fontFace: F, fontSize: 12, bold: dark, color: dark ? "EAF2FB" : C.text, margin: 0 });
    s.addText(st[2], { x: x + 0.12, y: 3.2, w: 2.06, h: 0.32, align: "center", fontFace: MONO, fontSize: 10, color: dark ? "EAF2FB" : C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + 2.32, 2.87, x + 2.48, 2.87, { width: 2.25 });
  });
  rows3(p, s, [
    { lead: "기준 그림 9호", desc: "문자 → CC_* → TK_* → 파서 — 5~6주 트리·명령어 그림의 첫 칸으로 재사용" },
    { lead: "2·3주 그림과의 연결", desc: "8계층 기준 그림의 ② 칸 확대판 — 색은 계층색 그대로" },
  ], { y: 4.15, rowH: 0.95 });
  band(p, s, "한 토큰의 경로가 전부다 — 나머지 146개도 같은 길을 반복한다", { y: 6.3 });
  s.addNotes("부록 A '토크나이저 요약 그림' 등록판. 발표·시험 요약에 이 한 장.");
}

// ---------- S55 다음 주 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 파서와 Lemon", n: 62, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "토큰을 받은 파서", desc: "TK_ 정수를 문법 규칙에 대입 — Expr·Select 트리(2주 구조체)를 만든다" },
    { lead: "parse.y는 문법+코드", desc: "규칙마다 붙은 { } 안의 C 코드 — 문법과 코드 생성이 한 파일" },
    { lead: "변경 2호 예고", desc: "parse.y에 PANGYO 문법 추가 — 오늘의 syntax error가 실행 결과로 바뀐다" },
  ], { y: 1.8, rowH: 1.25 });
  band(p, s, "준비물: 오늘의 패치 파일 + 5분 퀴즈 대비 tokenize.c 정독 (57장)", { y: 5.9 });
  s.addNotes("폴백(40장)·TK_ 번호(62장)가 5주에서 회수된다.");
}

// ---------- S56 읽어볼 것
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 63, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "src/tokenize.c 전체", desc: "첫 정독 과제 — 오늘의 지도(9·32장)를 옆에 두고 처음부터 끝까지" },
    { lead: "tool/mkkeywordhash.c", desc: "25장의 표가 26~29장의 배열로 변하는 과정 — 445행 'embedded' 탐색" },
    { lead: "build/keywordhash.h (생성물)", desc: "27~29장 발취의 앞뒤를 직접 펼쳐보기 — 생성물을 읽는 연습의 특례" },
  ], { y: 1.8, rowH: 1.2 });
  band(p, s, "읽기 순서: tokenize.c → keywordhash.h 대조 → mkkeywordhash.c — 발취 헤더(파일:함수)로 찾아가기", { y: 5.75 });
  s.addNotes("3종 모두 오늘 발취로 만난 곳 — '다시 읽기'가 목적인 과제.");
}

// ---------- S57 정독 과제 안내
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — tokenize.c 899줄, 다음 주 초 5분 퀴즈", n: 64, total: T, weekLabel: WK });
  band(p, s, "과제: tokenize.c를 처음부터 끝까지 — 주석까지 (예상 소요 2시간)", { y: 1.8 });
  rows3(p, s, [
    { lead: "퀴즈 예상 문제 ①", desc: "'|' 하나와 '||' 둘의 반환 토큰과 길이는? (CC_PIPE, 14장 패턴)" },
    { lead: "퀴즈 예상 문제 ②", desc: "'0x1F'와 '1e9'는 각각 무슨 TK_로 분류되고 몇 바이트인가? (18장)" },
    { lead: "퀴즈 예상 문제 ③", desc: "입력 끝에서 파서는 몇 번 더 호출되며 어떤 토큰을 받나? (38장)" },
  ], { y: 2.75, rowH: 1.05 });
  band(p, s, "정독 팁 — 21장의 default/CC_NUL 케이스와 22장 정리 표를 체크리스트로", { y: 6.15 });
  s.addNotes("퀴즈 3문제 모두 오늘 슬라이드에 답 있음 — 복습 겸 과제 검증.");
}

// ---------- S58 변경 1호 기록
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "변경 1호 기록 — 패치는 자산이다", n: 65, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["항목", "내용"],
    colW: [3.4, 8.93],
    rows: [
      ["패치 파일", "patches/week04-keyword.patch (tool/mkkeywordhash.c +1행)"],
      ["내용", "PANGYO → TK_EXPLAIN 매핑 (기존 토큰 재사용 — 빌드 안전)"],
      ["검증", "에러 메시지 변화: near \"PANGYO\" → incomplete input / syntax error"],
      ["되돌리기", "git checkout tool/mkkeywordhash.c && make (재생성)"],
      ["재시연", "5주(문법 추가 대조) · 15주(변경 3종 총정리)"],
    ],
    rowH: 0.6, fs: 12.5,
    hlRow: 4,
  });
  band(p, s, "부록 B 시연 대장의 1번 슬롯 — 15주까지 살아 있는 기록", { y: 5.6 });
  s.addNotes("부록 B 표 형식 그대로. 패치 원문은 48장 diff.");
}

// ---------- S59 질의
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 — 가장 놀란 분류 규칙은?", n: 66, total: T, weekLabel: WK });
  s.addText("가장 놀란\n분류 규칙은?", { x: MAR, y: 1.85, w: 7.5, h: 2.0, fontFace: F, fontSize: 40, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  rows3(p, s, [
    { lead: "후보 ① 이스케이프", desc: "백슬래시가 아니라 '' 두 번 — 'It''s' (16장)" },
    { lead: "후보 ② 유니코드", desc: "0x80 이상은 뭐든 식별자 — 분류표 27로 뭉개기 (44장)" },
    { lead: "후보 ③ 주석도 토큰", desc: "만들고 나서 버린다 — 정책과 메커니즘의 분리 (12·34장)" },
  ], { x: 8.0, y: 1.8, w: 4.85, rowH: 1.5 });
  band(p, s, "투표로 뽑힌 규칙은 5주 도입에 인용한다", { y: 5.95 });
  s.addNotes("2주 마무리와 같은 투표 패턴. 답변은 5주 표지 전 슬라이드에 반영.");
}

// ---------- S60 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "② 토크나이저 완료 — 다음은 파서", n: 67, total: T, weekLabel: WK });
  s.addText("분류표 · switch · 완전 해시", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 상태 없는 큰 switch — 첫 글자 분류번호 하나로 갈래 5종\n· 키워드 147종은 생성된 완전 해시가 한 번에\n· 뽑고 전달하고 전진한다 — 루프의 주인은 파서", { x: MAR, y: 2.55, w: 10.5, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("다음 주: 파서와 Lemon — parse.y가 문법과 C 코드를 함께 연다", { x: MAR, y: 4.3, w: 9.5, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("5주 표지 예고 — ③ Parser ● 로 이동", { x: MAR, y: 4.75, w: 9.5, h: 0.35, fontFace: F, fontSize: 12.5, color: C.primMid, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.55, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.72, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.18, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("4 / 15주", { x: 8.1, y: 6.5, w: 4.7, h: 0.34, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("마무리 다크 — 투표(59장) 결과를 언급하며 5주 예고로 닫는다.");
}

// ---------- S61 보충: 키워드 수 세기 (➕)
{
  const s = p.addSlide();
  frame(p, s, { block: "보충", type: "T2", title: "보충 — 지금 키워드는 몇 개인가, 세는 법", n: 68, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.3, size: 12.5,
    lines: [
      "$ grep -n SQLITE_N_KEYWORD build/keywordhash.h",
      "471:#define SQLITE_N_KEYWORD 147",
      "$ grep -c '^  { \"' tool/mkkeywordhash.c",
      "148",
      "$ grep -c '^#define TK_' build/parse.h",
      "186",
    ],
  });
  rows3(p, s, [
    { lead: "왜 148 → 147인가", desc: "표 항목 148개 중 mask 조건(옵션 off)으로 1개가 생성물에서 빠진다 — 배열도 [148]에 0번 더미" },
    { lead: "공식 API도 있다", desc: "sqlite3_keyword_count() · sqlite3_keyword_name() — C 인터페이스가 147을 그대로 돌려준다" },
    { lead: "TK_ 186개와 혼동 주의", desc: "키워드 147은 토큰 종류 186의 부분집합 — 나머지는 연산자·리터럴·특수 (7장)" },
  ], { y: 4.15, rowH: 0.95 });
  s.addNotes("전부 실측 grep 결과. 버전이 오르면 이 숫자부터 다시 확인(부록 D 절차).");
}

// ---------- S62 보충: TK_ 상수는 파생물 (➕, dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "보충", type: "T2", title: "보충 — TK_ 상수는 파생물이다", n: 69, total: T, weekLabel: WK });
  const bx = (x, y, w, h, txt, fill, mono = true, fs = 12, tc = C.white) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: fill }, shadow: shadow() });
    s.addText(txt, { x: x + 0.12, y, w: w - 0.24, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color: tc, margin: 0 });
  };
  bx(MAR, 1.7, 3.0, 0.85, "src/parse.y", C.darkPanel, true, 13, C.primMid);
  bx(MAR, 3.1, 3.0, 0.85, "tool/mkkeywordhash.c", C.darkPanel, true, 11, C.primMid);
  bx(5.0, 2.35, 2.6, 0.85, "tool/lemon.c", C.darkPanel, true, 13, C.primMid);
  bx(5.0, 3.7, 2.6, 0.85, "mkkeywordhash 실행", C.darkPanel, false, 10.5, C.primMid);
  bx(8.9, 1.7, 3.2, 0.85, "build/parse.c + parse.h", C.prim, true, 12);
  bx(8.9, 3.1, 3.2, 0.85, "build/keywordhash.h", C.prim, true, 12);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.5, w: 12.33, h: 0.85, rectRadius: 0.07, fill: { color: TK_COLOR }, shadow: shadow() });
  s.addText("src/tokenize.c — 두 생성물을 소비한다 (keywordhash.h는 150행에서 include)", { x: MAR, y: 5.5, w: 12.33, h: 0.85, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 3.53, 2.12, 4.98, 2.77, { width: 2 });
  arrow(p, s, 3.53, 3.52, 4.98, 4.12, { width: 2 });
  arrow(p, s, 7.62, 2.77, 8.88, 2.12, { width: 2 });
  arrow(p, s, 7.62, 4.12, 8.88, 3.52, { width: 2 });
  arrow(p, s, 10.5, 3.97, 10.5, 5.48, { width: 2 });
  arrow(p, s, 12.45, 2.57, 12.45, 5.48, { width: 1.75 });
  s.addText("TK_ 186개 — 번호도 문법이 정한다 (TK_ILLEGAL=186이 끝)", { x: 8.9, y: 2.6, w: 3.2, h: 0.42, align: "center", fontFace: F, fontSize: 10, color: C.onDarkMut, margin: 0 });
  s.addText("완전 해시 배열 4종 (26~29장)", { x: 8.9, y: 4.0, w: 3.2, h: 0.38, align: "center", fontFace: F, fontSize: 10, color: C.onDarkMut, margin: 0 });
  s.addText("\"코드가 코드를 만든다\"의 3자 관계 — parse.y가 바뀌면 TK_ 번호가 밀린다(시연이 기존 토큰을 재사용한 이유)", { x: MAR, y: 6.5, w: 8.2, h: 0.32, fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1", { x: 9.3, y: 6.5, w: 3.5, h: 0.32, align: "right", fontFace: F, fontSize: 11, bold: true, color: C.accent, margin: 0 });
  s.addNotes("마지막 장도 다크로 맺는다. git 트리에 parse.c·parse.h·keywordhash.h는 없다 — 전부 빌드 생성물(2주 53장).");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week04_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 62 slides"));
