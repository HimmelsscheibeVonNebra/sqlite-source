// week04 deck — SQLite 소스 분석 강의 4주차 "토크나이저" (72장)
// 데이터: deck-data.json (3.54.1 실측) + 발췌 전부 3.54.1 원문 grep 검증
// 변경 시연 1호(DOKDO 키워드) 출력은 /tmp/w04scratch 빌드로 실증 캡처
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "4주 — 토크나이저: 문자에서 토큰으로";

const lib = makeLib(p, { week: 4, foot: "SQLite 소스 분석 · 4주 — 토크나이저", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO, D = lib.D;
const sh = lib.sh;

// 이 덱 고정 색 (토큰 종류 색 — 4주 내 일관)
const TK_KW = "2E7CA6";   // 키워드 (② Tokenizer 계층색)
const TK_ID = "3E9455";   // 식별자
const TK_OP = "B26135";   // 연산자
const TK_NUM = "9E4A4A";  // 숫자 리터럴
const TK_PUNCT = "5B6B7C";// ; , ( ) 등

// ============================================================ 1. T1 로드맵 (1~4)
(function () { // 1. 다크 제목
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "SQLite 소스 분석 — 15주 코스 · P2 위에서 아래로", title: "", type: "T1 로드맵", dark: true });
  s.addText("② Tokenizer", { x: M, y: 1.62, w: 8, h: 0.4, fontSize: 14, fontFace: MONO, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("토크나이저 —\n문자에서 토큰으로", { x: M, y: 2.04, w: 9.6, h: 1.95, fontSize: 45, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("src/tokenize.c · tool/mkkeywordhash.c · ★keywordhash.h — 변경 시연 1호", { x: M, y: 4.1, w: 10.5, h: 0.42, fontSize: 16, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.78, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.78, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("문자 분류표 하나와 switch 하나 — 키워드는 생성된 완전 해시가 판별한다", { x: M, y: 5.66, w: 11.2, h: 0.36, fontSize: 13, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("04", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("P2(위→아래) 첫 시간. 오늘의 세 축: aiClass 분류표, sqlite3GetToken switch, keywordCode 완전 해시. 마지막에 변경 시연 1호(키워드 추가)가 있다고 예고.");
})();

(function () { // 2. 그림 A — 순서, P2 시작
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — P2가 시작된다", type: "T1 로드맵" });
  lib.diagramA(s, 4);
  lib.noteChip(s, M, 6.42, 10.9, "▼ P2 시작(4~8주): SQL 텍스트가 계층 ②→⑤로 내려간다. 오늘은 그 첫 칸 ② Tokenizer — P1(1~3주)이 완성한 지도 위에서 출발.");
  s.addNotes("3주까지가 '지도와 헬기 투어', 4주부터 엔진룸 한 칸씩. 방향 화살표(↓)를 손으로 짚으며 설명.");
})();

(function () { // 3. 그림 B — ② 강조
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "계층 지도 — 오늘은 ② Tokenizer", type: "T1 로드맵" });
  lib.diagramB(s, [1], "★ = 빌드 시 생성 파일. 오늘의 ★keywordhash.h는 make가 저장소 루트에 생성하고 tokenize.c가 #include한다.");
  s.addNotes("② 칸의 tokenize.c는 짧다(899줄). 짧은 만큼 끝까지 다 읽는 것이 이번 주 목표. ★keywordhash.h는 1주 E단계(그림 D)에서 본 파이프라인의 실제 산출물.");
})();

(function () { // 4. 지난주가 넘겨준 것 + 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 오늘의 재료", type: "T1 로드맵" });
  lib.codeCard(s, { x: M, y: 1.5, w: 7.75, h: 4.15, fs: 11.5, file: "EXPLAIN SELECT b FROM t WHERE a = 2;  (3주 캡처 재게시)", lines: [
    ["addr  opcode         p1    p2    p3   p4  p5 comment", 2],
    ["----  -------------  ----  ----  ---- --- --  --------", 2],
    ["0     Init           0     7     0            Start at 7", 0],
    ["1     OpenRead       0     2     0    2       root=2; t", 0],
    ["2     Integer        2     1     0            r[1]=2", 1],
    ["3     SeekRowid      0     6     1            intkey=r[1]", 1],
    ["4     Column         0     1     2            r[2]=cursor0 col1", 0],
    ["5     ResultRow      2     1     0            output=r[2]", 0],
    ["6     Halt           0     0     0", 0],
    ["7     Transaction    0     0     0    0   1   usesStmtJournal=0", 0],
    ["8     Goto           0     1     0", 0]
  ], caption: "하이라이트 2행의 '2'(Integer)와 'b'(Column) — 이 재료(토큰)를 오늘 만든다." });
  const goals = [["01", "분류표와 switch", "aiClass[] + CC_* +\nsqlite3GetToken()을\n끝까지 읽는다"],
                 ["02", "완전 해시", "mkkeywordhash가\n★keywordhash.h를\n만드는 원리"],
                 ["03", "변경 시연 1호", "키워드 1줄 추가 →\n에러 메시지가\n바뀌는 것을 본다"]];
  goals.forEach(function (g, i) {
    const y = 1.5 + i * 1.44, x = 8.6, w = 4.13, h = 1.3;
    lib.card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.2, y: y, w: 0.85, h: h, fontSize: 26, bold: true, fontFace: MONO, color: i === 2 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(g[1], { x: x + 1.05, y: y + 0.14, w: w - 1.2, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 1.05, y: y + 0.52, w: w - 1.2, h: 0.75, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  lib.weekTrack(s, 4, "4주차 — P2 위에서 아래로(4~8주), 계층 ② Tokenizer");
  s.addNotes("3주 EXPLAIN 표에서 Integer 2 / Column b 두 행만 짚고 '이 숫자와 이름이 어디서 왔나'가 오늘의 질문. 목표 3개 중 시연(03)이 수업 끝의 하이라이트.");
})();

// ============================================================ 2. 왜 / 개념 (5~12)
(function () { // 5. 하는 일
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "토크나이저", title: "토크나이저가 하는 일 — 자르고 이름 붙이기", type: "T2 개념" });
  s.addText("문자열을 (종류, 시작 포인터, 길이)\n튜플의 열로 자른다", { x: M, y: 1.7, w: 7.8, h: 1.6, fontSize: 26, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.08, margin: 0 });
  lib.bullets(s, [
    "문법 판단은 없다 — 오직 '여기서 여기까지가 한 덩어리'만 결정",
    "종류는 TK_* 정수 하나(SELECT는 TK_SELECT, 'hello'는 TK_STRING)",
    "덩어리는 복사가 아니라 원문 안의 위치(포인터+길이)로 표현",
    "SQL 텍스트 전부를 한 번에 바꾸지 않고 파서가 당길 때마다 한 토큰"
  ], M, 3.55, 7.5, 2.6, { fs: 14.5 });
  const chips = [["TK_SELECT", "SELECT", TK_KW], ["TK_ID", "b", TK_ID], ["TK_EQ", "=", TK_OP], ["TK_INTEGER", "2", TK_NUM]];
  chips.forEach(function (c, i) {
    const y = 1.7 + i * 1.02;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.55, y: y, w: 4.15, h: 0.86, rectRadius: 0.06, fill: { color: c[2], transparency: 88 }, line: { color: c[2], width: 1.1 } });
    s.addText(c[0], { x: 8.8, y: y + 0.08, w: 2.4, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: c[2], margin: 0 });
    s.addText("종류", { x: 8.8, y: y + 0.48, w: 2.4, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
    s.addText('"' + c[1] + '"', { x: 11.05, y: y, w: 1.55, h: 0.86, fontSize: 17, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  });
  s.addText("토큰의 3요소 — 종류(TK_*) · 시작(z) · 길이(n)", { x: 8.55, y: 5.85, w: 4.2, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 6. 하지 않는 일
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "토크나이저", title: "하지 않는 일 — \"SELECT가 명령인지 열 이름인지 모른다\"", type: "T2 개념" });
  const rows = [["토크 하나의 경계와 종류", "토크나이저 (②)", "sqlite3GetToken()", true],
                ["토큰 열이 문법에 맞는지, 어떤 규칙인지", "파서 (③, 5주)", "sqlite3Parser() ★parse.c", false],
                ["이름이 어떤 테이블·열·함수인지", "코드 생성 (④, 6주)", "lookupName() resolve.c", false]];
  rows.forEach(function (r, i) {
    const y = 1.85 + i * 1.28;
    lib.card(s, M, y, 11.4, 1.1, r[3] ? C.accSoft : C.tint2, r[3] ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 5.6, h: 1.1, fontSize: 14.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 6.0, y: y, w: 2.4, h: 1.1, fontSize: 13, fontFace: KR, color: r[3] ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 8.3, y: y, w: 3.0, h: 1.1, fontSize: 12, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("그래서 'SELECT라는 열 이름'도 토크나이저는 태연하게 TK_SELECT로 자른다 — 그 뒤의 사정(폴백)은 31장에서.", { x: M, y: 5.9, w: 11.6, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이 구분이 5주 예고의 떡밥: 열 이름 SELECT가 안 되는 이유는 토크나이저가 아니라 파서가 문법 규칙에서 SELECT를 명령으로만 쓰기 때문.");
})();

(function () { // 7. Token {z, n}
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "Token 구조체 — 포인터와 길이, 단 두 필드", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.6, h: 2.6, fs: 13.5, file: "src/sqliteInt.h : struct Token", lines: [
    ["struct Token {", 0],
    ["  const char *z;     /* Text of the token.", 1],
    ["                      Not NULL-terminated! */", 1],
    ["  unsigned int n;    /* Number of characters in this token */", 1],
    ["};", 0]
  ], caption: "해설: NUL 종결 없음 — 원문 버퍼의 슬라이스(slice)일 뿐이다." });
  lib.bullets(s, [
    "내부 계약 sqliteInt.h에 산 존재 — 모든 계층이 이 2필드로 토큰을 주고받는다",
    "z가 가리키는 곳은 SQL 원문 그 자체 — 토큰을 위해 새 메모리를 쓰지 않는다",
    "C 문자열 함수(strlen, strcmp)를 바로 못 쓴다 — 대신 n을 함께 전달"
  ], M, 4.75, 7.4, 1.75, { fs: 14 });
  lib.card(s, 8.5, 1.6, 4.23, 4.55, C.tint, C.lineC);
  s.addText("왜 NUL 종결이 없나", { x: 8.78, y: 1.88, w: 3.7, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("'don''t' 같은 토큰 안에는\n작은따옴표가 살아 있고,\n토큰 뒤에는 공백이나 ;이 올\n뿐 NUL이 없다.\n\n길이를 모르면 경계를 잃는다 —\nn이 곧 경계다.", { x: 8.78, y: 2.4, w: 3.7, h: 3.5, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 8. 복사하지 않는 설계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "설계", title: "복사하지 않는 설계 — 원문 버퍼를 모두가 공유", type: "T2 개념" });
  // 원문 버퍼 바
  const bx = M, by = 1.85, bw = 11.55, bh = 0.75;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: by, w: bw, h: bh, rectRadius: 0.06, fill: { color: C.ink }, shadow: sh() });
  s.addText("S E L E C T   b   F R O M   t   W H E R E   a   =   2   ;", { x: bx + 0.25, y: by, w: bw - 0.5, h: bh, fontSize: 19, bold: true, fontFace: MONO, color: C.codeTx, valign: "middle", margin: 0 });
  s.addText("SQL 원문 1개 (prepare에 전달된 버퍼)", { x: bx, y: by + 0.83, w: 6, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  // 토큰 칩 3개 (원문을 가리키는 슬라이스)
  const toks = [["Token { z→'SELECT', n=6 }", TK_KW, 2.1], ["Token { z→'b', n=1 }", TK_ID, 5.15], ["Token { z→'2', n=1 }", TK_NUM, 8.2]];
  toks.forEach(function (t) {
    const x = t[2], y = 3.3;
    s.addShape(p.shapes.LINE, { x: x + 1.4, y: by + bh, w: 0, h: y - by - bh, line: { color: t[1], width: 1.5, endArrowType: "triangle" } });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: 2.85, h: 0.62, rectRadius: 0.05, fill: { color: t[1], transparency: 86 }, line: { color: t[1], width: 1.1 } });
    s.addText(t[0], { x: x + 0.12, y: y, w: 2.65, h: 0.62, fontSize: 11.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  });
  lib.bullets(s, [
    "토큰 수만큼의 할당·복사가 없다 — 수천 토큰 문장에서도 원문은 1부",
    "파서(5주)도, 코드 생성(6주)도 같은 원문을 가리킨 채 일한다",
    "Expr로 값이 옮겨갈 때(dequote) 비로소 첫 복사가 일어난다"
  ], M, 4.35, 11.5, 1.8, { fs: 14.5 });
  s.addNotes("준비물 1부를 여러 주차가 공유하는 구조 — 15주 종합 때 '왜 SQLite 파서가 가벼운가'의 답 중 하나로 회수된다.");
})();

(function () { // 9. 토큰화 흐름도 (T4, 직접 제작)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "전체 흐름", title: "예시 쿼리 앞부분 — 토큰 경계를 그려보면", type: "T4 다이어그램" });
  const str = "SELECT b FROM t WHERE a = 2;";
  const cw = 0.415, x0 = 0.95, cy = 1.95;
  // 글자 상자: 공백은 연하게, 나머지 진하게
  for (let i = 0; i < str.length; i++) {
    const ch = str[i], x = x0 + i * cw;
    const isSp = ch === " ";
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: cy, w: cw - 0.03, h: 0.55, rectRadius: 0.03, fill: { color: isSp ? C.tint2 : C.tint }, line: { color: isSp ? C.lineC : "B9CADB", width: 0.6 } });
    s.addText(ch, { x: x, y: cy, w: cw - 0.03, h: 0.55, align: "center", valign: "middle", fontSize: 16, bold: !isSp, fontFace: MONO, color: isSp ? C.lmut : C.ink, margin: 0 });
  }
  // 토큰 커버 박스 + 라벨
  const toks = [[0, 6, "SELECT", "TK_SELECT", TK_KW], [7, 1, "b", "TK_ID", TK_ID], [9, 4, "FROM", "TK_FROM", TK_KW], [14, 1, "t", "TK_ID", TK_ID], [16, 5, "WHERE", "TK_WHERE", TK_KW], [22, 1, "a", "TK_ID", TK_ID], [24, 1, "=", "TK_EQ", TK_OP], [26, 1, "2", "TK_INTEGER", TK_NUM], [27, 1, ";", "TK_SEMI", TK_PUNCT]];
  // 토큰 라벨: 좁은 칩은 폭 1.0 라벨을 두 줄(y 3.3 / 3.63)로 교차 배치해 서로 겹치지 않게 한다
  let lastR1 = -9, lastR2 = -9;
  toks.forEach(function (t) {
    const x = x0 + t[0] * cw, w = t[1] * cw - 0.03, y = 2.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.5, rectRadius: 0.05, fill: { color: t[4], transparency: 18 }, line: { color: t[4], width: 1.2 } });
    s.addText("z,n", { x: x, y: y, w: w, h: 0.5, align: "center", valign: "middle", fontSize: 10.5, fontFace: MONO, color: "FFFFFF", margin: 0 });
    const lw = 1.3 + (w > 0.5 ? w - 0.5 : -0.3);
    let lx = Math.min(Math.max(x - 0.45, M), W - M - lw);
    let ly = 3.3;
    if (lx < lastR1 + 0.1) {          // 윗줄의 라벨과 겹치면 아랫줄로
      ly = 3.63;
      if (lx < lastR2 + 0.1) lx = lastR2 + 0.1;
      lastR2 = lx + lw;
    } else lastR1 = lx + lw;
    s.addText(t[3], { x: lx, y: ly, w: lw, h: 0.3, align: "center", fontSize: 10.5, bold: true, fontFace: MONO, color: t[4], margin: 0 });
  });
  s.addText("공백 6칸도 토큰이다 — TK_SPACE로 잘린 뒤 파서 루프에서 버려진다(28장). 주석은 TK_COMMENT로 같은 길을 간다.", { x: M, y: 4.0, w: 11.6, h: 0.3, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  // 3단계 수평 파이프라인
  const steps = [["입력", "SQL 원문 (char 버퍼)", "sqlite3Prepare가\n넘겨받은 zSql", C.ink],
                 ["① 첫 바이트 분류", "aiClass[c] — O(1) 조회", "31개 CC_* 클래스 중\n하나로 갈래 확정", TK_KW],
                 ["② 덩어리 확정", "case 본문 루프", "닫는 따옴표/숫자 끝/\n식별자 문자열 탐색", TK_KW],
                 ["③ 이름 붙이기", "TK_* 반환 (+ keywordCode)", "식별자는 완전 해시에\n물어본다(23장)", TK_KW]];
  steps.forEach(function (st, i) {
    const x = M + i * 3.02, w = 2.78, y = 4.35, h = 2.0;
    lib.card(s, x, y, w, h, i === 0 ? C.tint2 : C.tint, C.lineC);
    s.addText(st[0], { x: x + 0.2, y: y + 0.16, w: w - 0.4, h: 0.36, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.2, y: y + 0.56, w: w - 0.4, h: 0.4, fontSize: 11.5, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.2, y: y + 1.02, w: w - 0.4, h: 0.9, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 3) lib.arrowR(s, x + w + 0.02, y + 1.0, 0.2);
  });
  s.addNotes("경계 표시: SELECT|b|FROM|t|WHERE|a|=|2|; 9개 토큰 + 공백 6개. 각 토큰이 (z,n,TK_*) 3요소로 표현됨을 몸으로 보여준다. 아래 4단 파이프라인이 오늘 강의 전체의 목차.");
})();

(function () { // 10. aiClass[]
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "aiClass[] — 256바이트 조회표가 곧 분류기", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 8.0, h: 2.95, fs: 12, file: "src/tokenize.c : aiClass", lines: [
    ["static const unsigned char aiClass[] = {", 0],
    ["#ifdef SQLITE_ASCII", 2],
    ["/*         x0  x1  x2  x3  x4  x5  x6  x7  x8  x9  xa  xb  xc  xd  xe  xf */", 2],
    ["/* 0x */   29, 28, 28, 28, 28, 28, 28, 28, 28,  7,  7, 28,  7,  7, 28, 28,", 0],
    ["/* 2x */    7, 15,  8,  5,  4, 22, 24,  8, 17, 18, 21, 20, 23, 11, 26, 16,", 1],
    ["/* 4x */    5,  1,  1,  1,  1,  1,  1,  1,  1,  1,  1,  1,  1,  1,  1,  1,", 1],
    ["/* 8x */   27, 27, 27, 27, 27, 27, 27, 27, 27, 27, 27, 27, 27, 27, 27, 27,", 0],
    ["...        /* 9x~Fx 행도 전부 27 (CC_ID) — EBCDIC 판은 생략 */", 2],
    ["};", 0]
  ], caption: "해설: 값 = CC_* 상수 번호. 0x2A('*')→21=CC_STAR, 0x41('A')→1=CC_KYWD0." });
  lib.card(s, 8.9, 1.5, 3.83, 2.95, C.tint, C.lineC);
  s.addText("읽는 법", { x: 9.15, y: 1.72, w: 3.3, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("아스키 코드 → 클래스\n일대일 대응표.\n\n2x 행 = 문장부호의 세계\n(! \" # $ % & ' ( ) * + , - . /)\n4x 행 = 전부 1 = 키워드 첫 글자\n8x~ 행 = 전부 27 = 유니코드 식별자", { x: 9.15, y: 2.14, w: 3.35, h: 2.2, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  lib.bullets(s, [
    "if-else 사슬이 아니라 배열 인덱스 한 번 — 첫 바이트로 갈래가 즉시 결정된다",
    "0x00(29=CC_NUL), 0xEF 끝(30=CC_BOM)처지 특수 위치까지 표가 커버한다",
    "switch(aiClass[*z])의 case 라벨이 곧 이 표의 값들 — 표와 코드가 1:1로 맞물린다"
  ], M, 4.7, 11.5, 1.7, { fs: 14 });
})();

(function () { // 11. CC_* 상수
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "CC_* 상수 — 31개 문자 클래스", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 12.13, h: 2.75, fs: 12, file: "src/tokenize.c : CC_* defines (발췌)", lines: [
    ["#define CC_KYWD0      1    /* First letter of a keyword */", 1],
    ["#define CC_KYWD       2    /* Alphabetics or '_'.  Usable in a keyword */", 0],
    ["#define CC_DIGIT      3    /* Digits */", 0],
    ["#define CC_QUOTE      8    /* '\"', '\\'', or '`'.  String literals, quoted ids */", 1],
    ["#define CC_QUOTE2     9    /* '['.   [...] style quoted ids */", 0],
    ["#define CC_ID        27    /* unicode characters usable in IDs */", 0],
    ["#define CC_ILLEGAL   28    /* Illegal character */", 1],
    ["#define CC_NUL       29    /* 0x00 */", 2],
    ["#define CC_BOM       30    /* UTF8 BOM */", 2]
  ], caption: "해설: 0~30번 — CC_X(0, 'x'/BLOB)부터 CC_BOM(30)까지. 주석은 원문 그대로." });
  const grp = [["글자 계열", "CC_KYWD0 · CC_KYWD · CC_ID", TK_KW], ["묶음 기호", "CC_QUOTE(' \" `) · CC_QUOTE2([)", TK_ID], ["숫자·점", "CC_DIGIT · CC_DOT", TK_NUM], ["연산자", "CC_LT CC_GT CC_EQ CC_BANG CC_PIPE CC_MINUS …", TK_OP], ["공백·끝", "CC_SPACE · CC_NUL · CC_BOM", TK_PUNCT], ["거부", "CC_ILLEGAL — switch default와 함께 TK_ILLEGAL로", "9E4A4A"]];
  grp.forEach(function (g, i) {
    const x = M + (i % 3) * 4.02, y = 4.8 + Math.floor(i / 3) * 1.18, w = 3.84;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 1.02, rectRadius: 0.05, fill: { color: g[2], transparency: 90 }, line: { color: g[2], width: 0.9 } });
    s.addText(g[0], { x: x + 0.18, y: y + 0.1, w: w - 0.36, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: g[2], margin: 0 });
    s.addText(g[1], { x: x + 0.18, y: y + 0.44, w: w - 0.32, h: 0.52, fontSize: 10.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("CC_X(0)이 눈에 띈다 — 'x' 또는 'X'로 시작하는 토큰(x'...' BLOB 리터럴)을 위해 별도 클래스. 39장 심화에서 다시.");
})();

(function () { // 12. 조회표의 힘
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "설계", title: "조회표의 힘 — 분류가 O(1)인 이유", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.55, w: 7.7, h: 3.1, fs: 11.5, file: "src/tokenize.c : 머리 주석(21~27행)", lines: [
    ["/* Character classes for tokenizing", 0],
    ["**", 0],
    ["** In the sqlite3GetToken() function, a switch() on aiClass[c]", 0],
    ["** is implemented using a lookup table, whereas a switch()", 0],
    ["** directly on c uses a binary search.  The lookup table is", 1],
    ["** much faster.  To maximize speed, and to ensure that a", 0],
    ["** lookup table is used, all of the classes need to be small", 0],
    ["** integers and all of them need to be used within the switch.", 0],
    ["*/", 0]
  ], caption: "해설: 값(문자)으로 switch하면 컴파일러가 이진 탐색으로 만든다 — 클래스로 바꾸면 조회표가 된다." });
  const cmp = [["if-else 사슬", "평균 N번 비교", "✗"], ["switch(c) 값 직접", "이진 탐색 logN", "△"], ["switch(aiClass[c])", "조회표 1번 — O(1)", "✓"]];
  cmp.forEach(function (c, i) {
    const y = 1.55 + i * 0.95;
    const good = i === 2;
    lib.card(s, 8.6, y, 4.13, 0.8, good ? C.accSoft : C.tint2, good ? C.acc : C.lineC);
    s.addText(c[2], { x: 8.75, y: y, w: 0.55, h: 0.8, fontSize: 17, bold: true, fontFace: MONO, color: good ? C.acc : C.mut, valign: "middle", margin: 0 });
    s.addText(c[0], { x: 9.35, y: y + 0.1, w: 3.3, h: 0.34, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(c[1], { x: 9.35, y: y + 0.44, w: 3.3, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  lib.bullets(s, [
    "'작은 연속 정수 + 전부 case에 등장'이라는 두 조건을 코드 스스로 주석으로 못박았다",
    "전처리 1회(표 만들기)로 매 토큰 매 글자의 비교를 희생 없이 만든다",
    "SQLite 속도 문화의 전형 — 화려한 알고리즘이 아니라 자료구조 선택"
  ], M, 5.2, 11.5, 1.45, { fs: 14.5 });
})();

// ============================================================ 3. 추적: sqlite3GetToken 갈래 (13~18)
(function () { // 13. 개관
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "sqlite3GetToken() 개관 — 갈래의 원천", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 6",
    stack: [["main()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c"], ["sqlite3GetToken()", "tokenize.c", "cur"]],
    file: "src/tokenize.c : sqlite3GetToken()",
    lines: [
      ["i64 sqlite3GetToken(const unsigned char *z, int *tokenType){", 1],
      ["  switch( aiClass[*z] ){  /* Switch on the character-class of the", 1],
      ["                          ** first byte of the token. ... */", 0],
      ["    case CC_SPACE:   { ... }   /* 갈래 ① — 14장 */", 2],
      ["    case CC_LT:      { ... }   /* 갈래 ② — 15장 */", 2],
      ["    case CC_QUOTE:   { ... }   /* 갈래 ③ — 16장 */", 2],
      ["    case CC_DIGIT:   { ... }   /* 갈래 ④ — 17장 */", 2],
      ["    case CC_KYWD0:   { ... }   /* 갈래 ⑤ — 18장 */", 2],
      ["  }", 0],
      ["  while( IdChar(z[i]) ){ i++; }   /* 공통 탈출: 식별자 끝까지 */", 0],
      ["  *tokenType = TK_ID;  return i;  /* 반환값 = 토큰 길이(바이트) */", 0]
    ],
    caption: "해설: 첫 바이트의 aiClass 값으로 switch → case마다 토큰 종류와 길이 확정. (3.54.1 시그니처 — 반환형 i64)",
    fs: 12.5
    });
  s.addNotes("3주 prepare 스택의 맨 안쪽 프레임. 파서가 토큰을 '당긴다'(pull)는 점을 다시 확인. 반환형이 i64인 것은 3.54.1 실제 시그니처(46장 심화).");
})();

(function () { // 14. 갈래① 공백
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 갈래 1/5", title: "갈래 ① 공백 — 잘라서 TK_SPACE로 반환", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 6",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_SPACE:", "tokenize.c"]],
    file: "src/tokenize.c : sqlite3GetToken() — CC_SPACE",
    lines: [
      ["    case CC_SPACE: {", 0],
      ["      testcase( z[0]==' ' );", 0],
      ["      testcase( z[0]=='\\t' );", 0],
      ["      testcase( z[0]=='\\n' );", 0],
      ["      testcase( z[0]=='\\f' );", 0],
      ["      testcase( z[0]=='\\r' );", 0],
      ["      for(i=1; sqlite3Isspace(z[i]); i++){}", 1],
      ["      *tokenType = TK_SPACE;", 1],
      ["      return i;", 1],
      ["    }", 0]
    ],
    caption: "해설: 공백 덩어리 전체가 토큰 1개. 버리는 결정은 파서 루프(28장)가 내린다."
    });
  lib.noteChip(s, M, 5.95, 11.2, "testcase() 5연타 — '다섯 종류의 공백이 각자 이 코드를 지나갔다'를 커버리지로 증명하는 장치(1주 미스터리 회수, 14주 본격).");
})();

(function () { // 15. 갈래② 연산자
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 갈래 2/5", title: "갈래 ② 연산자 — 최대한 길게 물기", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 6",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_EQ: / case CC_LT:", "tokenize.c"]],
    file: "src/tokenize.c : sqlite3GetToken() — CC_LT",
    lines: [
      ["    case CC_LT: {              /* '<' 하나가 네 갈래로 */", 0],
      ["      if( (c=z[1])=='=' ){", 0],
      ["        *tokenType = TK_LE;      return 2;   /* <= */", 1],
      ["      }else if( c=='>' ){", 0],
      ["        *tokenType = TK_NE;      return 2;   /* <> */", 1],
      ["      }else if( c=='<' ){", 0],
      ["        *tokenType = TK_LSHIFT;  return 2;   /* << */", 0],
      ["      }else{", 0],
      ["        *tokenType = TK_LT;      return 1;   /* <  */", 1],
      ["      }", 0],
      ["    }   /* CC_EQ은 return 1+(z[1]=='=') 딱 한 줄 */", 2]
    ],
    caption: "해설: 최대 매칭(maximal munch) — '=='를 '=' 두 개로 자르지 않는다. '!'는 CC_BANG에서 z[1]!='='면 곧바로 TK_ILLEGAL.",
    fs: 12.5
    });
  s.addNotes("'a==b'와 'a=b'가 다른 토큰 2개(TK_EQ 2바이트 vs 1바이트)가 됨을 강조. != 만 알아보는 CC_BANG의 존재도 언급.");
})();

(function () { // 16. 갈래③ 문자열
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 갈래 3/5", title: "갈래③ 문자열 리터럴 — '' 이스케이프", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 6",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_QUOTE:", "tokenize.c"]],
    file: "src/tokenize.c : sqlite3GetToken() — CC_QUOTE",
    lines: [
      ["    case CC_QUOTE: {", 0],
      ["      int delim = z[0];   /* ' \" ` — 구분자 3종 */", 1],
      ["      for(i=1; (c=z[i])!=0; i++){   /* testcase 3줄 생략 */", 2],
      ["        if( c==delim ){", 0],
      ["          if( z[i+1]==delim ){ i++; }  /* '' 이스케이프 */", 1],
      ["          else{ break; }", 0],
      ["        }", 0],
      ["      }", 0],
      ["      if( c=='\\'' ){ *tokenType = TK_STRING;  return i+1; }", 0],
      ["      else if( c!=0 ){ *tokenType = TK_ID;      return i+1; }", 0],
      ["      else           { *tokenType = TK_ILLEGAL; return i;   }", 1],
      ["    }   /* 닫는 따옴표를 못 찾으면(c==0) 불법 — 아래 터미널 */", 2]
    ],
    caption: "해설: 구분자 3종(' \" `)이 한 case에서 — 결과는 z[0]이 무엇이냐에 따라 문자열/식별자/불법으로 갈림.",
    fs: 12.5
    });
  lib.termCard(s, { x: M, y: 6.0, w: 10.6, h: 0.85, title: "미닫힘 확인 (3.54.1 실행)", fs: 12.5, lines: [
    ["sqlite> SELECT 'abc      →  Parse error: unrecognized token: \"'abc\"", 0]
  ]});
})();

(function () { // 17. 갈래④ 숫자
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 갈래 4/5", title: "갈래④ 숫자 — 형식 확정은 미룬다", type: "T5 추적" });
  lib.trace(s, {
    step: "5 / 6",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_DOT: / case CC_DIGIT:", "tokenize.c"]],
    file: "src/tokenize.c : sqlite3GetToken() — CC_DOT→CC_DIGIT",
    lines: [
      ["    case CC_DOT: {", 0],
      ["      if( !sqlite3Isdigit(z[1]) ){", 0],
      ["        *tokenType = TK_DOT;  return 1;   /* 그냥 점 */", 0],
      ["      }  /* 다음 글자가 숫자(.5)면 아래로 떨어진다 */", 0],
      ["      /* no break */ deliberate_fall_through", 2],
      ["    case CC_DIGIT: {       /* testcase 7줄 생략 */", 0],
      ["      *tokenType = TK_INTEGER;", 1],
      ["      ...  /* 0x 헥스·소수·지수 → TK_FLOAT, '_' → TK_QNUMBER */", 2],
      ["      while( IdChar(z[i]) ){   /* 숫자 뒤에 글자가 붙으면 */", 0],
      ["        *tokenType = TK_ILLEGAL;  i++;   /* 123abc → 불법 */", 1],
      ["      }    return i;", 0]
    ],
    caption: "해설: 정수/실수/헥스를 '구분'만 한다 — 값 해석(오버플로, 광역 int)은 코드 생성(6주)의 몫.",
    fs: 12.5
    });
  lib.termCard(s, { x: M, y: 6.05, w: 10.6, h: 0.85, title: "숫자 토큰 실동작 (3.54.1)", fs: 12.5, lines: [
    ["sqlite> SELECT 0x10, 1.5e2, 1_000;   →   16|150.0|1000", 0]
  ]});
})();

(function () { // 18. 갈래⑤ 식별자/키워드
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 갈래 5/5", title: "갈래⑤ 식별자/키워드 — 모은 뒤 해시에 물읍니다", type: "T5 추적" });
  lib.trace(s, {
    step: "6 / 6",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_KYWD0:", "tokenize.c"], ["keywordCode()", "★keywordhash.h"]],
    file: "src/tokenize.c : sqlite3GetToken() — CC_KYWD0",
    lines: [
      ["    case CC_KYWD0: {", 0],
      ["      if( aiClass[z[1]]>CC_KYWD ){ i = 1;  break; }   /* 한 글자 식별자 */", 0],
      ["      for(i=2; aiClass[z[i]]<=CC_KYWD; i++){}          /* 글자 수집 */", 1],
      ["      if( IdChar(z[i]) ){", 0],
      ["        /* 키워드 문자로 시작했어도 뒤에 식별자 문자가 붙으면 식별자 */", 0],
      ["        i++;", 0],
      ["        break;", 0],
      ["      }", 0],
      ["      *tokenType = TK_ID;", 0],
      ["      return keywordCode((char*)z, i, tokenType);      /* ★ 완전 해시 */", 1],
      ["    }   /* break로 빠지면 공통 꼬리로 TK_ID 확정 */", 2]
    ],
    caption: "해설: SELECTX는 키워드가 아니라 식별자 — '키워드 접두사 + 식별자 문자' 판정이 이 case 안에 있다.",
    fs: 12.5
    });
  s.addNotes("keywordCode는 생성물 ★keywordhash.h의 static 함수 — 토크나이저 소스가 아니라 빌드가 집어넣는다. 다음 절(19~26)에서 이 해시를 해부한다.");
})();

// ============================================================ 4. TK_*와 생성 파이프라인 (19~26)
(function () { // 19. TK_*의 고향
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "생성 파이프라인", title: "TK_* 상수의 고향 — ★parse.h", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.55, w: 6.4, h: 3.1, fs: 12.5, file: "parse.h : TK_ 번호 (lemon이 생성, 186줄 전체)", lines: [
    ["#define TK_SEMI                             1", 1],
    ["#define TK_EXPLAIN                          2", 0],
    ["#define TK_QUERY                            3", 0],
    ["#define TK_PLAN                             4", 0],
    ["#define TK_BEGIN                            5", 0],
    ["#define TK_TRANSACTION                      6", 0],
    ["#define TK_DEFERRED                         7", 0],
    ["#define TK_IMMEDIATE                        8", 0],
    ["...", 2],
    ["#define TK_ILLEGAL                        186", 1]
  ], caption: "해설: 번호는 lemon이 매긴다 — parse.y의 문맥(문법 규칙 순서)이 번호를 결정한다." });
  lib.bullets(s, [
    "parse.y의 %token 선언 → lemon → ★parse.h — '코드가 코드를 만든다' 1주 회수",
    "토크나이저(②)와 파서(③)가 만나는 계약 = 이 번호표 하나",
    "TK_ILLEGAL=186, TK_SPACE=184 — 문법에 없는 '특수 토큰'은 번호가 뒤쪽에 몰려 있다",
    "같은 이유로 parse.h는 빌드 시 생성되는 ★ 파일 — 손대지 않는다(1주 원칙)"
  ], 7.35, 1.7, 5.35, 3.2, { fs: 14 });
  s.addNotes("TK_ 목록은 곧 어휘 목록 — 5주 parse.y %token_prefix TK_ 선언에서 다시 등장. sqlite3GetToken이 반환하는 정수의 정체가 이 번호들.");
})();

(function () { // 20. 물품 전달
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "전체 흐름", title: "토큰은 어디로 가나 — 복사 0의 물품 흐름", type: "T4 다이어그램" });
  const y0 = 1.85;
  // 원문 버퍼
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y0, w: 3.5, h: 0.8, rectRadius: 0.06, fill: { color: C.ink }, shadow: sh() });
  s.addText("SQL 원문 버퍼\nSELECT b FROM t ...", { x: M + 0.2, y: y0, w: 3.1, h: 0.8, fontSize: 12, fontFace: MONO, color: C.codeTx, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  // Token
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.15, y: y0, w: 3.0, h: 0.8, rectRadius: 0.06, fill: { color: TK_KW, transparency: 14 }, shadow: sh() });
  s.addText("Token { z, n }", { x: 5.35, y: y0, w: 2.7, h: 0.8, fontSize: 14, bold: true, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  // Expr
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.3, y: y0, w: 3.4, h: 0.8, rectRadius: 0.06, fill: { color: "27958C", transparency: 14 }, shadow: sh() });
  s.addText("Expr { op, u.zToken }", { x: 9.5, y: y0, w: 3.1, h: 0.8, fontSize: 13, bold: true, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  lib.arrowR(s, 4.15, y0 + 0.4, 0.95);
  lib.arrowR(s, 8.2, y0 + 0.4, 1.05);
  s.addText("sqlite3GetToken()\n원문 슬라이스 (복사 0)", { x: M, y: y0 + 0.95, w: 3.5, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, align: "center", lineSpacingMultiple: 1.1, margin: 0 });
  s.addText("파서 액션 (5주)\n트리 노드로 합체", { x: 4.85, y: y0 + 0.95, w: 3.6, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, align: "center", lineSpacingMultiple: 1.1, margin: 0 });
  s.addText("zToken = dequote된\n복사본 (첫 복사 지점)", { x: 9.3, y: y0 + 0.95, w: 3.4, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, align: "center", lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "①→②: 토크나이저는 원문을 가리키는 Token만 만든다 — malloc 없음",
    "②→③: 파서가 규칙을 reduce하며 Expr 노드에 값을 옮긴다 — 여기서 dequote·복사",
    "'b'라는 이름은 트리에 복사되지만, 그 뿌리는 항상 원문 버퍼 한 곳"
  ], M, 4.0, 11.5, 1.9, { fs: 14.5 });
  lib.noteChip(s, M, 5.95, 11.3, "층이 내려갈수록 복사가 늘어난다 — 토크나이저(0번) → 파서(dequote) → 실행기(Mem 값 복사, 7주).");
})();

(function () { // 21. 코드가 코드를 만든다 2번째 사례
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "생성 파이프라인", title: "\"코드가 코드를 만든다\" 2번째 사례 — 그림 D 재소환", type: "T2 개념" });
  const boxes = [["tool/mkkeywordhash.c", "722줄 · 키워드 표 원본", "33527A"], ["mkkeywordhash", "cc로 컴파일한 생성기", "33527A"], ["★keywordhash.h", "482줄 · keywordCode()", TK_KW], ["src/tokenize.c", '#include "keywordhash.h"', TK_KW]];
  boxes.forEach(function (b, i) {
    const x = M + i * 3.02, y = 2.0, w = 2.78, h = 1.35;
    lib.card(s, x, y, w, h, i >= 2 ? C.tint : C.tint2, i >= 2 ? "B9CADB" : C.lineC);
    s.addText(b[0], { x: x + 0.16, y: y + 0.14, w: w - 0.3, h: 0.4, fontSize: 11.5, bold: true, fontFace: MONO, color: b[2], margin: 0 });
    s.addText(b[1], { x: x + 0.16, y: y + 0.62, w: w - 0.3, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 3) lib.arrowR(s, x + w + 0.02, y + 0.67, 0.2);
  });
  s.addText("1주 그림 D의 mkkeywordhash 갈래 — 오늘 이 안을 연다. lemon(parse.y→★parse.c)과 같은 층의 생성기다.", { x: M, y: 3.6, w: 11.5, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  lib.bullets(s, [
    "왜 생성기인가 — 키워드 148개의 해시 표를 손으로 유지할 수 없다(개수가 릴리스마다 바뀐다)",
    "원본은 데이터(표)뿐 — 알고리즘(탐색·출력)은 722줄짜리 도구가 고정",
    "★keywordhash.h는 빌드 디렉터리 루트에 생긴다 — src/에 있던 없던 내용은 동일(경로 노트: 64장)"
  ], M, 4.25, 11.5, 1.9, { fs: 14.5 });
})();

(function () { // 22. mkkeywordhash.c 구조
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "완전 해시", title: "tool/mkkeywordhash.c — 키워드 표의 원본", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.55, w: 7.9, h: 3.3, fs: 12, file: "tool/mkkeywordhash.c : aKeywordTable (발췌)", lines: [
    ["static Keyword aKeywordTable[] = {", 0],
    ["  { \"ABORT\",            \"TK_ABORT\",        CONFLICT|TRIGGER, 0      },", 0],
    ["  { \"CURRENT_TIMESTAMP\",\"TK_CTIME_KW\",     ALWAYS,           1      },", 1],
    ["  { \"DISTINCT\",         \"TK_DISTINCT\",     ALWAYS,           5      },", 0],
    ["  { \"DOKDO\",            \"TK_EXPLAIN\",      EXPLAIN,          1      },", 1],
    ["  { \"DROP\",             \"TK_DROP\",         ALWAYS,           1      },", 0],
    ["  { \"TEMP\",             \"TK_TEMP\",         ALWAYS,           1      },", 0],
    ["  { \"WITHIN\",           \"TK_WITHIN\",       ORDERSET,         1      },", 1],
    ["  ...                                        /* 3.54.1: 총 148항목 */", 2],
    ["};", 0],
    ["static int nKeyword = (sizeof(aKeywordTable)/sizeof(aKeywordTable[0]));", 0]
  ], caption: "해설: 항목 = {이름, TK_토큰, 빌드 마스크, 우선순위}. DOKDO 1줄이 오늘의 시연 패치다(54장)." });
  lib.bullets(s, [
    "이름 → 어떤 TK_로 나갈지 — 토크나이저의 어휘가 이 표 하나로 결정된다",
    "마스크(EXPLAIN, WINDOWFUNC, ORDERSET...) — 빌드 옵션별로 다른 키워드 집합 생성",
    "우선순위(마지막 열) — 해시 충돌 체인에서 자주 쓰는 키워드를 먼저 비교(25장)"
  ], 8.7, 1.75, 4.0, 3.1, { fs: 13.5 });
  lib.noteChip(s, M, 5.2, 11.3, "표의 순서는 알파벳 — 생성기가 어차피 다시 정렬한다. 사람은 '찾기 쉽게', 기계는 '해시에 맞게' 재배치.");
})();

(function () { // 23. keywordCode()
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "완전 해시", title: "keywordCode() — 생성된 판별기의 전부", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 12.13, h: 4.35, fs: 12.5, file: "★keywordhash.h : keywordCode() (빌드 생성물 — 3.54.1 기본 빌드 482줄)", lines: [
    ["static i64 keywordCode(const char *z, i64 n, int *pType){", 0],
    ["  i64 i, j;", 0],
    ["  const char *zKW;", 0],
    ["  assert( n>=2 );", 1],
    ["  i = ((charMap(z[0])*4) ^ (charMap(z[n-1])*3) ^ n*1) % 127;", 1],
    ["  for(i=(int)aKWHash[i]; i>0; i=aKWNext[i]){", 0],
    ["    if( aKWLen[i]!=n ) continue;", 0],
    ["    zKW = &zKWText[aKWOffset[i]];   /* 압축된 키워드 문자열로 꺼냄 */", 0],
    ["    ...                              /* 첫 2글자 + 나머지 대소문자 무관 비교 */", 2],
    ["    if( j<n ) continue;", 0],
    ["    *pType = aKWCode[i];            /* TK_SELECT 등으로 확정 */", 1],
    ["    break;", 0],
    ["  }", 0],
    ["  return n;                          /* 못 찾으면 *pType는 TK_ID 그대로 */", 0],
    ["}", 0]
  ], caption: "해설: 해시 1번 + 대부분 비교 1회. n>=2 — 한 글자 식별자(b, t, a)는 해시조차 돌리지 않는다." });
  s.addNotes("여기가 오늘의 핵심 발췌. charMap은 소문자 변환(48장), 127은 버킷 수. aKWNext가 충돌 체인 — '완전 해시'라도 짧은 체인은 남는다(25장에서 정직하게 설명).");
})();

(function () { // 24. 완전 해시 개념도 (T4 직접 제작)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "완전 해시", title: "완전 해시의 3중 구조 — aKWHash · aKWOffset · zKWText", type: "T4 다이어그램" });
  // 1행: 입력 → 해시식 → 버킷
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 1.5, w: 1.9, h: 0.62, rectRadius: 0.05, fill: { color: C.ink }, shadow: sh() });
  s.addText('"INSERT"  n=6', { x: M, y: 1.5, w: 1.9, h: 0.62, align: "center", valign: "middle", fontSize: 14, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  lib.arrowR(s, M + 1.98, 1.81, 0.3);
  lib.card(s, 2.95, 1.5, 6.2, 0.62, C.tint, C.lineC);
  s.addText("(charMap(z[0])×4) ^ (charMap(z[5])×3) ^ 6 = 254", { x: 3.15, y: 1.5, w: 5.9, h: 0.62, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  lib.arrowR(s, 9.2, 1.81, 0.3);
  lib.card(s, 9.6, 1.5, 3.13, 0.62, C.accSoft, C.acc);
  s.addText("254 % 127 = 0  → 버킷 0", { x: 9.8, y: 1.5, w: 2.75, h: 0.62, fontSize: 13.5, bold: true, fontFace: MONO, color: "7A4A05", valign: "middle", margin: 0 });
  // 2행: aKWHash 버킷 띠
  s.addText("aKWHash[127] — 버킷 → 키워드 번호 (실제 배열 앞쪽 12칸)", { x: M, y: 2.35, w: 11, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const hv = [84, 92, 134, 82, 105, 29, 0, 0, 94, 0, 85, 72];
  hv.forEach(function (v, i) {
    const x = M + i * 0.98, on = i === 0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 2.72, w: 0.9, h: 0.78, rectRadius: 0.04, fill: { color: on ? C.acc : C.tint2 }, line: { color: on ? C.acc : C.lineC, width: on ? 1.4 : 0.7 } });
    s.addText(String(i), { x: x, y: 2.76, w: 0.9, h: 0.28, align: "center", fontSize: 10, fontFace: MONO, color: on ? "7A4A05" : C.mut, margin: 0 });
    s.addText(v === 0 ? "-" : String(v), { x: x, y: 3.04, w: 0.9, h: 0.4, align: "center", fontSize: 13, bold: on, fontFace: MONO, color: on ? "7A4A05" : C.txt, margin: 0 });
  });
  s.addText("0인 칸 = 빈 버킷.  aKWNext[84]=0 — 84번 뒤 충돌 없음, 비교 1회로 끝.  (검증: INSERT는 1비교 키워드)", { x: M, y: 3.6, w: 11.8, h: 0.3, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  // 3행: 84번 카드 + zKWText
  lib.card(s, M, 4.05, 3.55, 2.5, C.tint, C.lineC);
  s.addText("84번 키워드 카드", { x: M + 0.2, y: 4.22, w: 3.1, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("aKWLen[84]    = 6\naKWOffset[84] = 335\naKWCode[84]   = TK_INSERT", { x: M + 0.2, y: 4.62, w: 3.15, h: 1.15, fontSize: 12.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addText("길이 먼저 → 짧은 체인", { x: M + 0.2, y: 5.9, w: 3.1, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  lib.arrowR(s, 4.25, 5.3, 0.35);
  // zKWText 바
  s.addText("zKWText[666] — 압축된 키워드 문자열 (1007바이트 → 667바이트, 주석 기준)", { x: 4.75, y: 4.05, w: 8.0, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const zy = 4.45, zx = 4.75, zw = 7.95;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: zx, y: zy, w: zw, h: 0.6, rectRadius: 0.05, fill: { color: C.ink }, shadow: sh() });
  s.addText("… COLLATE JO", { x: zx + 0.2, y: zy, w: 2.9, h: 0.6, fontSize: 12.5, fontFace: MONO, color: C.codeMut, valign: "middle", margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: zx + 3.15, y: zy + 0.06, w: 1.55, h: 0.48, rectRadius: 0.04, fill: { color: C.acc } });
  s.addText("INSERT", { x: zx + 3.15, y: zy + 0.06, w: 1.55, h: 0.48, align: "center", valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  s.addText("MATCH … (나머지 325바이트)", { x: zx + 4.8, y: zy, w: 3.0, h: 0.6, fontSize: 12.5, fontFace: MONO, color: C.codeMut, valign: "middle", margin: 0 });
  s.addText("aKWOffset[84]=335 — 한 점을 가리켜 6글자만 꺼내 비교 (키워드全文 저장 안 함).", { x: 4.75, y: 5.15, w: 8.0, h: 0.32, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("묘기: TEMP와 TEMPORARY는 오프셋 90을 공유 — 접두사 겹치기로 1007→667바이트. 배열 5종(aKWHash·aKWNext·aKWLen·aKWOffset·aKWCode)이 이 표를 완성한다.", { x: 4.75, y: 5.55, w: 8.0, h: 0.95, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("전 과정 손계산 검증: (105×4)^(116×3)^6=254, 254%127=0, aKWHash[0]=84, zKWText[335..340]='INSERT'. 생성물 주석의 'Hash table decoded' 목록과 대조 가능.");
})();

(function () { // 25. 왜 완전 해시인가
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "완전 해시", title: "왜 (준)완전 해시인가 — 충돌을 런타임이 아니라 빌드 시간에", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.55, w: 7.0, h: 3.05, fs: 11, file: "tool/mkkeywordhash.c : 해시 크기 탐색 (발췌)", lines: [
    ["  /* Figure out how big to make the hash table in order to minimize the", 0],
    ["  ** number of collisions */", 0],
    ["  bestSize = nKeyword;", 0],
    ["  bestCount = nKeyword*nKeyword;", 0],
    ["  for(i=nKeyword/2; i<=2*nKeyword; i++){", 1],
    ["    ...                              /* 크기 i별 충돌 수 계산 */", 2],
    ["    if( count<bestCount ){", 0],
    ["      bestCount = count;  bestSize = i;", 1],
    ["    }", 0],
    ["  }", 0]
  ], caption: "해설: 버킷 수를 n/2~2n까지 시험해 충돌 합계(bestCount)가 최소인 크기를 고른다 — 3.54.1: 127칸, score 231." });
  lib.bullets(s, [
    "엄밀히는 '충돌 최소화' 해시 — 남는 충돌은 aKWNext 체인으로, 체인 순서는 우선순위(AND·FROM=10 먼저)로",
    "효과: 자주 쓰는 키워드는 대부분 비교 1번 — strcmp 몇십 번 짜리 손 해시보다 빠르고 짧다",
    "생성물 주석의 자랑 — \"코드 크기가 크게 줄어든다... 임베디드에 중요\" (mkkeywordhash.c zHdr)",
    "키워드가 늘면? 표에 1줄 추가하고 make — 다음 크기·체인을 기계가 다시 계산 (시연 1호의 원리)"
  ], 7.85, 1.75, 4.85, 4.3, { fs: 13.5 });
})();

(function () { // 26. 키워드 통계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "완전 해시", title: "생성물 통계 — 키워드는 몇 개인가", type: "T2 개념" });
  const stats = [["148", "aKeywordTable 항목 (lib.D 실측)", "tool/mkkeywordhash.c 표의 줄 수", true],
                 ["147", "SQLITE_N_KEYWORD", "기본 빌드에 실제 컴파일 — WITHIN은 ORDERSET 마스크로 제외", false],
                 ["17", "최장 키워드 글자 수", "CURRENT_TIMESTAMP", false],
                 ["127", "aKWHash 버킷 수", "충돌 점수(score) 231", false],
                 ["666", "zKWText 바이트", "1007바이트 키워드 원문을 압축", false],
                 ["482", "★keywordhash.h 줄 수", "mkkeywordhash.c 722줄가 만들어냄", false]];
  stats.forEach(function (t, i) {
    const x = M + (i % 3) * 4.02, y = 1.7 + Math.floor(i / 3) * 1.72, w = 3.84, h = 1.55;
    lib.card(s, x, y, w, h, t[3] ? C.accSoft : C.tint2, t[3] ? C.acc : C.lineC);
    s.addText(t[0], { x: x + 0.2, y: y + 0.1, w: 1.5, h: 0.75, fontSize: 34, bold: true, fontFace: MONO, color: t[3] ? C.acc : C.pri, margin: 0 });
    s.addText(t[1], { x: x + 0.2, y: y + 0.86, w: w - 0.4, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: x + 0.2, y: y + 1.18, w: w - 0.4, h: 0.34, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("148 vs 147 — 계획서·deck-data는 표 항목(148), C API sqlite3_keyword_count()는 147. 둘 다 정답, 기준이 다를 뿐.", { x: M, y: 5.35, w: 11.6, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("릴리스마다 키워드 수는 변한다 — 그래서 손 표가 아니라 생성기가 필요하다.", { x: M, y: 5.78, w: 11.6, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

// ============================================================ 5. RunParser 루프 (27~30)
(function () { // 27. RunParser 루프
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "sqlite3RunParser() — get 한 번, 파서 한 스텝", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 4",
    stack: [["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3Prepare()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c", "cur"], ["sqlite3GetToken()", "tokenize.c"]],
    file: "src/tokenize.c : sqlite3RunParser() — 메인 루프",
    lines: [
      ["while( 1 ){", 0],
      ["  n = sqlite3GetToken((u8*)zSql, &tokenType);", 1],
      ["  mxSqlLen -= n;                      /* SQL 길이 제한 감시 */", 0],
      ["  if( tokenType==TK_SPACE ){ zSql += n; continue; }", 0],
      ["  pParse->sLastToken.z = zSql;", 1],
      ["  pParse->sLastToken.n = (u32)n;", 0],
      ["  sqlite3Parser(pEngine, tokenType, pParse->sLastToken);", 1],
      ["  lastTokenParsed = tokenType;", 0],
      ["  zSql += n;", 0],
      ["  if( pParse->rc!=SQLITE_OK ) break;", 0],
      ["}", 0]
    ],
    caption: "해설: 루프 1회 = 토큰 1개. 잘라서(sLastToken에) 파서에 밀어 넣고 전진 — push가 아니라 이 루프가 짝을 짓는다.",
    fs: 12.5
    });
  s.addNotes("3주 18장에서 본 함수의 속살. sqlite3Parser는 ★parse.c의 LALR 엔진(5주 본체). 오늘은 저 호출 한 줄까지만.");
})();

(function () { // 28. 공백·주석 건너뛰기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "공백·주석 건너뛰기 — 루프 안의 두 continue", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 4",
    stack: [["sqlite3RunParser()", "tokenize.c", "cur"], ["sqlite3GetToken()", "tokenize.c"], ["sqlite3Parser()", "★parse.c"]],
    file: "src/tokenize.c : sqlite3RunParser() — TK_SPACE / TK_COMMENT",
    lines: [
      ["      if( tokenType==TK_SPACE ){", 1],
      ["        zSql += n;  continue;      /* ① 공백: 지나침 */", 1],
      ["      }", 0],
      ["      ...", 2],
      ["      }else if( tokenType==TK_COMMENT", 0],
      ["             && (db->init.busy || (db->flags & SQLITE_Comments)!=0)", 0],
      ["      ){", 0],
      ["        /* Ignore SQL comments if either (1) we are reparsing the schema or", 0],
      ["        ** (2) SQLITE_DBCONFIG_ENABLE_COMMENTS is turned on (the default). */", 0],
      ["        zSql += n;  continue;      /* ② 주석: 무시 */", 0],
      ["      }", 0]
    ],
    caption: "해설: 주석은 CC_MINUS('--')·CC_SLASH('/*') case에서 TK_COMMENT로 잘려 온다(42장). db->init.busy는 스키마 재파싱(6주).",
    fs: 12.5
    });
  s.addNotes("주석 '무시'가 DBCONFIG에 달려 있다는 사실이 흥미 포인트 — ENABLE_COMMENTS(기본 on)일 때 토큰을 버린다. sqlite3.h의 문서 문구도 소개.");
})();

(function () { // 29. TK_ILLEGAL 처리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "TK_ILLEGAL — 에러 메시지가 조립되는 곳", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 4",
    stack: [["sqlite3RunParser()", "tokenize.c", "cur"], ["sqlite3GetToken()", "tokenize.c", "TK_ILLEGAL 반환"], ["sqlite3ErrorMsg()", "util.c"]],
    file: "src/tokenize.c : sqlite3RunParser() — unrecognized token",
    lines: [
      ["      }else if( tokenType!=TK_QNUMBER ){", 0],
      ["        Token x;", 0],
      ["        x.z = zSql;", 1],
      ["        x.n = (u32)n;", 0],
      ["        sqlite3ErrorMsg(pParse, \"unrecognized token: \\\"%T\\\"\", &x);", 1],
      ["        break;                      /* 루프 탈출 = 파싱 중단 */", 1],
      ["      }", 0]
    ],
    caption: "해설: 형식 문자열 %T가 Token{z,n}을 받아 원문 조각을 그대로 찍는다 — 2주 에러 규약(rc+errMsg)의 파서 판.",
    fs: 13
    });
  lib.termCard(s, { x: M, y: 5.65, w: 10.6, h: 1.35, title: "TK_ILLEGAL이 나오는 세 갈래 (3.54.1 실행)", fs: 12.5, lines: [
    ["sqlite> SELECT $;        →  unrecognized token: \"$\"     (CC_DOLLAR, 이름 없음)", 0],
    ["sqlite> SELECT 1 ! 2;    →  unrecognized token: \"!\"      (CC_BANG, != 아님)", 0],
    ["sqlite> SELECT 'abc      →  unrecognized token: \"'abc\"   (CC_QUOTE, 안 닫힘)", 0]
  ]});
  s.addNotes("어떤 문자가 불법인지는 aiClass와 각 case의 else 갈래가 정한다 — RunParser는 메시지만 조립. TK_QNUMBER 예외는 40장.");
})();

(function () { // 30. 세미콜론에서 멈추는 이유
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적", title: "입력의 끝에서 일어나는 일 — 가상 TK_SEMI 1개", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 4",
    stack: [["sqlite3Prepare()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c", "cur"], ["sqlite3Parser()", "★parse.c"]],
    file: "src/tokenize.c : sqlite3RunParser() — end of input",
    lines: [
      ["      if( zSql[0]==0 ){", 0],
      ["        /* Upon reaching the end of input, call the parser two more times", 0],
      ["        ** with tokens TK_SEMI and 0, in that order. */", 0],
      ["        if( lastTokenParsed==TK_SEMI ){", 0],
      ["          tokenType = 0;        /* 두 번째 0: 파서 종료 토큰 */", 1],
      ["        }else if( lastTokenParsed==0 ){", 0],
      ["          break;", 0],
      ["        }else{", 0],
      ["          tokenType = TK_SEMI;  /* 첫 번째: 가상 세미콜론 */", 1],
      ["        }", 0],
      ["      }   /* 이길 n=0 — 길이 없는 가상 토큰 */", 2]
    ],
    caption: "해설: ; 없이 끝난 문장도 가상 TK_SEMI로 닫아준다. 남은 SQL은 pParse->zTail에 — prepare의 pzTail이 그것."
    });
  lib.bullets(s, [
    "한 번 prepare = 한 문장 — ';' 다음부터는 zTail로 돌려준다(3주 prepare 인터페이스 회수)",
    "마지막 토큰 0은 lemon 엔진의 '입력 끝' 신호 — $ 기호와 같은 역할(5주)"
  ], M, 5.9, 11.4, 0.95, { fs: 13.5 });
})();

// ============================================================ 6. 변형 (31~36)
(function () { // 31. 변형① 폴백 개념
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 ①", title: "키워드 폴백 — 예약어가 아니라 '가능하면 키워드'", type: "T2 개념" });
  s.addText("토크나이저는 KEY를 TK_KEY로 잘라준다.\n파사가 \"여기선 식별자로 써야겠다\"고 격하한다.", { x: M, y: 1.7, w: 8.2, h: 1.5, fontSize: 26, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
  const flow = [["토크나이저", "'KEY' → TK_KEY", TK_KW], ["파서 테이블", "yyFallback[TK_KEY] = TK_ID", "27958C"], ["결과", "열 이름으로 사용 가능", TK_ID]];
  flow.forEach(function (f, i) {
    const x = M + i * 4.0, y = 3.55, w = 3.7, h = 1.25;
    lib.card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(f[0], { x: x + 0.2, y: y + 0.14, w: w - 0.4, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: f[2], margin: 0 });
    s.addText(f[1], { x: x + 0.2, y: y + 0.52, w: w - 0.4, h: 0.6, fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    if (i < 2) lib.arrowR(s, x + w + 0.05, y + 0.62, 0.2);
  });
  lib.bullets(s, [
    "대부분의 DB는 예약어(reserved word)를 문법에 묶는다 — SQLite는 토큰은 키워드로, 취급은 문맥으로",
    "그래서 CREATE TABLE t(key, value, type)이 그냥 된다 — 호환성·이식성의 비결",
    "단, 폴백 목록에 없는 SELECT·FROM·ORDER는 진짜 예약어 — 33장에서 실험"
  ], M, 5.05, 11.5, 1.75, { fs: 14 });
})();

(function () { // 32. 폴백 코드
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 ①", title: "폴백 코드 — parse.y 선언이 ★parse.c 표가 된다", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 6.1, h: 3.5, fs: 11.5, file: "src/parse.y : %fallback 선언 (발췌)", lines: [
    ["%fallback ID", 1],
    ["  ABORT ACTION AFTER ANALYZE ASC ATTACH BEFORE", 0],
    ["  BEGIN BY CASCADE CAST COLUMNKW ...", 0],
    ["  IGNORE IMMEDIATE INITIALLY INSTEAD LIKE_KW ...", 0],
    ["  ROLLBACK SAVEPOINT TEMP TRIGGER VACUUM VIEW", 0],
    ["  VIRTUAL WITH WITHOUT NULLS FIRST LAST", 0],
    ["  ...", 2],
    ["  MATERIALIZED", 0],
    ["  REINDEX RENAME CTIME_KW IF", 0],
    ["  .", 1]
  ], caption: "해설: '.'으로 끝나는 선언 — '이 토큰들은 필요하면 ID로 격하'라는 문법 작성자의 뜻." });
  lib.codeCard(s, { x: 6.95, y: 1.5, w: 5.78, h: 3.5, fs: 11.5, file: "★parse.c : yyFallback[] + sqlite3ParserFallback()", lines: [
    ["static const YYCODETYPE yyFallback[] = {", 0],
    ["    0,  /*          $ => nothing */", 0],
    ["    0,  /*       SEMI => nothing */", 0],
    ["   60,  /*    EXPLAIN => ID */", 1],
    ["   60,  /*      QUERY => ID */", 0],
    ["   60,  /*       PLAN => ID */", 0],
    ["   60,  /*      BEGIN => ID */", 0],
    ["    ...", 2],
    ["int sqlite3ParserFallback(int iToken){", 0],
    ["  ...  return yyFallback[iToken];", 1],
    ["}", 0]
  ], caption: "해설: 60 = TK_ID — lemon이 %fallback을 표로 구운다(격하 판정)." });
  lib.noteChip(s, M, 5.7, 11.3, "토크나이저도 이 표를 쓴다 — getToken()이 sqlite3ParserFallback(t)==TK_ID을 검사(WINDOW/OVER 판별, 44장). 폴백은 ②와 ③가 공유하는 정책이다.");
})();

(function () { // 33. 왜 예약어가 거의 없나
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 ①", title: "실험 — 예약어가 거의 없는 SQLite", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.55, w: 7.0, h: 3.15, title: "3.54.1 실행 (폴백 되는 것 / 안 되는 것)", fs: 12.5, lines: [
    ["sqlite> CREATE TABLE t3(key TEXT, value TEXT,", 0],
    ["   ...>   \"order\" INT);            →  OK (key·value는 폴백)", 1],
    ["sqlite> SELECT key, value FROM t3   →  k|v  정상", 1],
    ["sqlite> CREATE TABLE t4(order INT);", 0],
    ["Parse error: near \"order\": syntax error", 1],
    ["        →  ORDER는 폴백 목록에 없다 = 진짜 예약어", 2]
  ]});
  lib.bullets(s, [
    "폴백 목록 = 100여 개 — 대부분의 '아는 척하는 단어'가 열·테이블 이름으로 살아난다",
    "안 되는 것: SELECT FROM WHERE ORDER GROUP TABLE ... 문장 뼈대 토큰",
    "다른 DB에서 'key' 때문에 고치던 쿼리가 SQLite에서 그냥 돌아가는 경험의 원리"
  ], 7.85, 1.75, 4.85, 3.0, { fs: 13.5 });
  lib.noteChip(s, M, 5.0, 11.3, "크로스체크: 큰따옴표 \"order\"는 토크나이저가 아예 TK_ID로 자른다(따옴표 4종, 다음 장) — 폴백과 겹치는 안전망 2층.");
})();

(function () { // 34. 따옴표 4종
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 ②", title: "따옴표 4종 — 문자열 1종 + 식별자 3종", type: "T2 개념" });
  const rows = [["'...'", "문자열 리터럴", "TK_STRING", "'' 로 이스케이프 — 'don''t'", TK_NUM],
                ['"..."', "식별자 (표준)", "TK_ID", "\"\" 로 이스케이프 — DQS 함정(67장)", TK_ID],
                ["`...`", "식별자 (MySQL 호환)", "TK_ID", "`` 로 이스케이프", TK_ID],
                ["[...]", "식별자 (MSSQL 호환)", "TK_ID", "이스케이프 없음 — ] 가 오면 끝", TK_ID]];
  rows.forEach(function (r, i) {
    const y = 1.6 + i * 0.98;
    lib.card(s, M, y, 11.4, 0.84, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 1.15, h: 0.84, fontSize: 17, bold: true, fontFace: MONO, color: r[4], valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 1.55, y: y, w: 2.75, h: 0.84, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 4.4, y: y, w: 1.7, h: 0.84, fontSize: 13, fontFace: MONO, color: r[4], valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 6.2, y: y, w: 5.0, h: 0.84, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.termCard(s, { x: M, y: 5.62, w: 11.4, h: 1.15, title: "4종 모두 실동작 (3.54.1)", fs: 12.5, lines: [
    ["sqlite> SELECT 'it''s', \"b\", `b`, [b] FROM t;   →   it's|...   (식별자 3종은 같은 열 b)", 0],
    ["+ 5번째: x'...' BLOB 리터럴은 따옴표가 아니라 CC_X(0) 클래스에서 시작 (39장)", 2]
  ]});
  s.addNotes("표준 SQL은 '...'와 \"...\"만 — SQLite가 `와 [를 추가한 이유는 타 DB 마이그레이션. 코드상 구분자가 z[0] 하나뿐인 것도 포인트.");
})();

(function () { // 35. 백틱·대괄호 처리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 ②", title: "백틱·대괄호 — case 두 개가 전부", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.5, w: 7.7, h: 2.85, fs: 12.5, file: "src/tokenize.c : sqlite3GetToken() — CC_QUOTE / CC_QUOTE2", lines: [
    ["    case CC_QUOTE: {      /* ' \" ` — 세 종이 한 case */", 0],
    ["      int delim = z[0];   /* 구분자 = 첫 글자 하나 */", 1],
    ["      ...                 /* 닫는 구분자 탐색 (16장) */", 2],
    ["    }", 0],
    ["    case CC_QUOTE2: {     /* [ ... ] — MSSQL 스타일 */", 0],
    ["      for(i=1, c=z[0]; c!=']' && (c=z[i])!=0; i++){}", 1],
    ["      *tokenType = c==']' ? TK_ID : TK_ILLEGAL;", 1],
    ["      return i;", 0],
    ["    }", 0]
  ], caption: "해설: [...]는 이스케이프가 없다 — ']'가 처음 오는 곳에서 끝. `...`는 CC_QUOTE 공용 로직(delim='`')을 빌려 쓴다." });
  lib.bullets(s, [
    "aiClass에서 ` 와 [ 는 서로 다른 클래스(8 CC_QUOTE / 9 CC_QUOTE2) — ] 는 아예 CC_ILLEGAL",
    "닫힘 실패 판정이 서로 다르다: `...`는 c==0(문자열 끝), [...]는 c!=']'",
    "MySQL·MSSQL에서 덤프한 .sql 파일이 그대로 돌아가는 이유 — 호환은 토크나이저에서 먼저 시작"
  ], 8.55, 1.7, 4.15, 3.3, { fs: 13.5 });
})();

(function () { // 36. 유니코드 식별자
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형 ③", title: "유니코드 식별자 — 첫 바이트 하나로 판정", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.5, w: 7.35, h: 2.35, fs: 12.5, file: "src/tokenize.c : aiClass 8x행 + IdChar", lines: [
    ["/* 8x */   27, 27, 27, ...   /* 0x80~0xFF 전부 CC_ID */", 1],
    ["...", 2],
    ["#define IdChar(C)  ((sqlite3CtypeMap[(unsigned char)C]&0x46)!=0)", 0],
    ["...", 2],
    ["/* Make the IdChar function accessible from ctime.c and alter.c */", 0],
    ["int sqlite3IsIdChar(u8 c){ return IdChar(c); }", 1]
  ], caption: "해설: UTF-8 멀티바이트의 첫 바이트(0x80+)면 무조건 식별자 문자 — 시퀀스 정합성은 검사하지 않는다." });
  lib.termCard(s, { x: M, y: 4.5, w: 7.35, h: 1.6, title: "한글 식별자 실동작 (3.54.1)", fs: 12.5, lines: [
    ["sqlite> CREATE TABLE 한글테이블(열하나 TEXT);", 0],
    ["sqlite> INSERT INTO 한글테이블 VALUES('가');", 0],
    ["sqlite> SELECT 열하나 FROM 한글테이블;   →   가", 1]
  ]});
  lib.bullets(s, [
    "키워드 판별(charMap)은 ASCII 대소문자만 — 한글은 전부 TK_ID",
    "UTF-16 API(prepare16)는 먼저 UTF-8로 변환한 뒤 이 토크나이저로 (2주 API 회수)",
    "잘못된 UTF-8도 '식별자'로 통과 — 검증은 별도 확장이 담당, 토크나이저는 관대하다"
  ], 8.2, 1.7, 4.5, 3.4, { fs: 13.5 });
})();

// ============================================================ 7. 마무리 개념 (37~38)
(function () { // 37. 어디서 호출되나
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "위치 확인", title: "토크나이저는 누가 부르나 — 파서가 당긴다", type: "T2 개념" });
  lib.trace(s, {
    step: "호출 지점",
    stack: [["main()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c", "cur"], ["sqlite3GetToken()", "tokenize.c"]],
    file: "src/tokenize.c : sqlite3RunParser() — 루프의 두 축",
    lines: [
      ["  n = sqlite3GetToken((u8*)zSql, &tokenType);   /* ② 당김 */", 1],
      ["  ...", 2],
      ["  sqlite3Parser(pEngine, tokenType, pParse->sLastToken); /* ③ 전달 */", 1],
      ["  ...", 2],
      ["/* 토크나이저를 부르는 곳은 sqlite3RunParser 안 이 루프뿐 */", 2]
    ],
    caption: "해설: 전면에 나오는 함수가 아니다 — 항상 RunParser 루프의 안쪽 한 줄로만 존재.",
    fs: 12.5
    });
  lib.bullets(s, [
    "호출자는 사실상 2곳: prepare의 RunParser, 그리고 스키마 로드 시의 재파싱(6주 sqlite3InitCallback)",
    "미리 전체를 토큰 배열로 만들지 않는다 — '토큰 배열'은 개념적 표현, 실체는 한 토큰씩 생성-소비",
    "이 당김(pull) 구조 덕분에 첫 에러 토큰에서 즉시 멈출 수 있다"
  ], M, 5.7, 11.4, 1.2, { fs: 14 });
})();

(function () { // 38. 오늘의 물품
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "오늘의 물품 — [그림 C]의 4주 칸이 채워졌다", type: "T2 개념" });
  const stages = [["텍스트", "SQL 원문", "3주 준비물", C.ink], ["토큰", "Token {z,n,TK_*}", "sqlite3GetToken\nkeywordCode", TK_KW], ["트리", "Select / Expr", "5주", "D5D5D5"], ["바이트코드", "OP_Integer 2 ...", "6·9주", "D5D5D5"], ["실행", "커서·행", "7주", "D5D5D5"]];
  stages.forEach(function (st, i) {
    const x = M + i * 2.42, y = 1.95, w = 2.2, h = 1.95;
    const on = i === 1;
    lib.card(s, x, y, w, h, on ? C.tint : C.tint2, on ? TK_KW : C.lineC);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.14, y: y + 0.14, w: 0.9, h: 0.3, rectRadius: 0.04, fill: { color: on ? TK_KW : C.lineC } });
    s.addText(i + 1 + "주", { x: x + 0.14, y: y + 0.14, w: 0.9, h: 0.3, align: "center", valign: "middle", fontSize: 10.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(st[0], { x: x + 0.14, y: y + 0.52, w: w - 0.28, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: on ? TK_KW : C.mut, margin: 0 });
    s.addText(st[1], { x: x + 0.14, y: y + 0.96, w: w - 0.28, h: 0.4, fontSize: 11.5, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.14, y: y + 1.36, w: w - 0.28, h: 0.55, fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < 4) lib.arrowR(s, x + w + 0.02, y + 0.97, 0.18);
  });
  lib.bullets(s, [
    "5주 파서는 오늘의 Token{z,n,TK_*}을 소비한다 — 인터페이스가 이미 확정됐다",
    "keywordCode가 붙인 TK_SELECT 번호는 parse.h 전체에서 단 하나의 진리",
    "'토큰 배열'은 사람의 머릿속 표현 — 실제로는 (토큰, 파서 스텝)의 인터리브"
  ], M, 4.35, 11.5, 1.8, { fs: 14.5 });
  lib.noteChip(s, M, 6.2, 11.3, "다음 주 목표: 이 Token을 받아 Select 트리를 조립하는 ③ Parser + 문법 생성기 Lemon.");
})();

// ============================================================ 8. 예비·심화 추적 (39~52)
(function () { // 39. CC_X BLOB
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — x'...' BLOB 리터럴과 CC_X 클래스", type: "T5 추적" });
  lib.trace(s, {
    step: "심화 A",
    stack: [["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_X:", "tokenize.c"], ["→ TK_BLOB", "★parse.h #155"]],
    file: "src/tokenize.c : sqlite3GetToken() — CC_X",
    lines: [
      ["    case CC_X: {              /* 'x' 또는 'X'로 시작 */", 0],
      ["#ifndef SQLITE_OMIT_BLOB_LITERAL", 0],
      ["      if( z[1]=='\\'' ){", 1],
      ["        *tokenType = TK_BLOB;", 0],
      ["        for(i=2; sqlite3Isxdigit(z[i]); i++){}", 0],
      ["        if( z[i]!='\\'' || i%2 ){      /* 홀수 자리수 */", 0],
      ["          *tokenType = TK_ILLEGAL;", 1],
      ["          while( z[i] && z[i]!='\\'' ){ i++; }", 0],
      ["        }", 0],
      ["        if( z[i] ) i++;  return i;", 0],
      ["#endif  /* BLOB 아니면 식별자로 fall through — testcase 생략 */", 2]
    ],
    caption: "해설: SQL 키워드에 x로 시작하는 것이 없어서 가능한 전용 클래스. hex 2자리 쌍 검사도 토크나이저가 한다.",
    fs: 12.5
    });
  lib.termCard(s, { x: M, y: 5.95, w: 10.6, h: 1.0, title: "실동작", fs: 12.5, lines: [
    ["sqlite> SELECT x'6869';   →   hi     (0x68='h', 0x69='i')", 0]
  ]});
})();

(function () { // 40. 숫자 하위 규칙
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 숫자 리터럴의 하위 규칙 3가지", type: "T2 개념" });
  const rows = [["0x1A", "헥스 정수", "z[1]=='x' && Isxdigit(z[2]) → TK_INTEGER", "16진"],
                ["1.5e2 / .5", "소수·지수", "z[i]=='.' → TK_FLOAT, e/E 다음 숫자 → TK_FLOAT", "10진 부동"],
                ["1_000", " digit separator", "SQLITE_DIGIT_SEPARATOR '_' → TK_QNUMBER(#183)", "삽입 구분자"]];
  rows.forEach(function (r, i) {
    const y = 1.7 + i * 1.15;
    lib.card(s, M, y, 11.4, 1.0, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 1.85, h: 1.0, fontSize: 15, bold: true, fontFace: MONO, color: TK_NUM, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.2, y: y, w: 1.95, h: 1.0, fontSize: 13, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 4.25, y: y, w: 5.1, h: 1.0, fontSize: 11.5, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 9.5, y: y, w: 1.8, h: 1.0, fontSize: 12, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
  });
  lib.termCard(s, { x: M, y: 5.3, w: 11.4, h: 1.2, title: "3.54.1 실행", fs: 12.5, lines: [
    ["sqlite> SELECT 0x10, 1.5e2, 1_000;   →   16|150.0|1000", 0],
    ["-- TK_QNUMBER(183)는 토큰 종류 중 가장 늦게 추가된 부류 — 런타임 판별(runge) 없이 상수로", 2]
  ]});
  s.addNotes("TK_QNUMBER의 존재 이유: 1_000은 _ 위치 정보를 코드 생성까지 살려야 해서 별도 토큰. 세부는 SQLITE_DIGIT_SEPARATOR 매크로로 grep.");
})();

(function () { // 41. 대소문자 규칙
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 키워드는 대소문자 무관, 식별자는 구분", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.55, w: 7.6, h: 2.5, fs: 12.5, file: "★keywordhash.h : keywordCode() 비교부", lines: [
    ["    if( (z[0]&~0x20)!=zKW[0] ) continue;", 1],
    ["    if( (z[1]&~0x20)!=zKW[1] ) continue;", 1],
    ["    j = 2;", 0],
    ["    while( j<n && (z[j]&~0x20)==zKW[j] ){ j++; }", 1],
    ["    if( j<n ) continue;", 0]
  ], caption: "해설: &~0x20 — ASCII 5번 비트를 지워 대소문자를 같은 값으로. tolower 호출 없이 1연산 비교." });
  lib.termCard(s, { x: M, y: 4.75, w: 7.6, h: 1.5, title: "3.54.1 실행", fs: 12.5, lines: [
    ["sqlite> sElEcT 1+1;          →  2        (키워드 무관)", 0],
    ["sqlite> SELECT 1 WHERE t=1 AND T=2;  →  no such column: T  (식별자 구분)", 0]
  ]});
  lib.bullets(s, [
    "zKWText에는 대문자만 저장 — 입력을 대문자 쪽으로 접어 비교",
    "식별자는 원문 그대로 유지 — 'Value'와 'VALUE'는 다른 열",
    "한글 등 non-ASCII는 이 비교에 들어오지도 않는다(해시는 n>=2 + charMap ASCII)"
  ], 8.5, 1.75, 4.2, 3.4, { fs: 13.5 });
})();

(function () { // 42. 주석 2종 case
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 주석 2종은 연산자 case에 숨어 있다", type: "T5 추적" });
  lib.trace(s, {
    step: "심화 B",
    stack: [["sqlite3GetToken()", "tokenize.c", "cur"], ["case CC_MINUS: / CC_SLASH:", "tokenize.c"], ["→ TK_COMMENT (185)"]],
    file: "src/tokenize.c : sqlite3GetToken() — 주석 갈래",
    lines: [
      ["    case CC_MINUS: {", 0],
      ["      if( z[1]=='-' ){            /* -- 한 줄 주석 */", 1],
      ["        for(i=2; (c=z[i])!=0 && c!='\\n'; i++){}", 0],
      ["        *tokenType = TK_COMMENT;", 1],
      ["        return i;", 0],
      ["      }    /* '->' 갈래와 TK_MINUS return는 생략 */", 2],
      ["    case CC_SLASH: {", 0],
      ["      if( z[1]!='*' || z[2]==0 ){ *tokenType = TK_SLASH; return 1; }", 0],
      ["      for(i=3, c=z[2]; (c!='*'||z[i]!='/') && (c=z[i])!=0; i++){}", 1],
      ["      if( c ) i++;", 0],
      ["      *tokenType = TK_COMMENT;  return i;   /* 블록 주석 */", 0]
    ],
    caption: "해설: '--'는 빼기 case에서, '/*'는 나눗셈 case에서 — 주석 전용 클래스는 없다.",
    fs: 12.5
    });
  s.addNotes("'-'와 '/'가 각각 주석 검사를 먼저 하는 구조 — 최대 매칭의 또 다른 사례. 주석을 버리는 곳은 RunParser(28장).");
})();

(function () { // 43. 변수 토큰
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — ? · $ · @ · : · # 변수 토큰", type: "T5 추적" });
  lib.trace(s, {
    step: "심화 C",
    stack: [["sqlite3GetToken()", "tokenize.c", "cur"], ["CC_VARNUM · DOLLAR · VARALPHA", "tokenize.c"], ["→ TK_VARIABLE"]],
    file: "src/tokenize.c : sqlite3GetToken() — 변수 갈래",
    lines: [
      ["    case CC_VARNUM: {        /* '?' — 번호 매긴 변수 */", 0],
      ["      *tokenType = TK_VARIABLE;", 1],
      ["      for(i=1; sqlite3Isdigit(z[i]); i++){}   /* ?3 */", 0],
      ["      return i;  }", 0],
      ["    case CC_DOLLAR:          /* '$' — Tcl 스타일 */", 0],
      ["    case CC_VARALPHA: {      /* '@' ':' '#' */", 0],
      ["      i64 n = 0;", 0],
      ["      *tokenType = TK_VARIABLE;", 1],
      ["      for(i=1; (c=z[i])!=0; i++){ ... }", 0],
      ["        /* IdChar이면 n++, '('는 Tcl 배열 $a(b) 처리 — 생략 */", 2],
      ["      if( n==0 ) *tokenType = TK_ILLEGAL;   /* '$' 홀몸 → 29장 */", 1]
    ],
    caption: "해설: 바인딩 변수의 종류(이름/번호)까지 토크나이저가 구분 — pParse->nVar 카운트로 이어진다(prepare 단계).",
    fs: 12.5
    });
  s.addNotes("SELECT $; 가 unrecognized token이 되는 이유가 바로 n==0 검사. 3주 prepare의 bind 인터페이스와 연결.");
})();

(function () { // 44. WINDOW/OVER/FILTER
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 폴백으로도 안 되는 모호함: WINDOW·OVER·FILTER", type: "T2 개념" });
  s.addText("SELECT sum(x) OVER ...", { x: M, y: 1.6, w: 6.5, h: 0.5, fontSize: 21, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("여기서 OVER는 창함수 키워드일까, sum(x)의 별칭일까?", { x: M, y: 2.15, w: 6.8, h: 0.4, fontSize: 15, fontFace: KR, color: C.txt, margin: 0 });
  lib.codeCard(s, { x: M, y: 2.7, w: 6.8, h: 2.45, fs: 11.5, file: "src/tokenize.c : analyzeOverKeyword()", lines: [
    ["static int analyzeOverKeyword(const unsigned char *z, int lastToken){", 0],
    ["  if( lastToken==TK_RP ){         /* 직전 토큰이 ')'라면 */", 1],
    ["    int t = getToken(&z);", 0],
    ["    if( t==TK_LP || t==TK_ID ) return TK_OVER;   /* 키워드 확정 */", 1],
    ["  }", 0],
    ["  return TK_ID;                   /* 아니면 별칭 */", 1],
    ["}", 0]
  ], caption: "해설: 앞뒤 토큰을 미리 보고 판정 — %fallback 방식이 쓰이지 않는 특별 3인방." });
  lib.bullets(s, [
    "토크나이저가 미리 보기(lookahead)를 하는 유일한 곳 — getToken()이 공백 건너 다음 토큰을 뽑아 본다",
    "파일 머리 주석이 이유를 설명: 폴백에 맡기면 OVER가 항상 별칭이 되어 창함수를 못 쓴다",
    "필요하면 sqlite3ParserFallback(t)==TK_ID 검사로 '폴백 가능 토큰'까지 가려낸다 — 폴백 표의 두 번째 소비자"
  ], 7.75, 1.75, 4.9, 4.2, { fs: 13.5 });
})();

(function () { // 45. sLastToken·lastTokenParsed
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 루프가 들고 다니는 상태 2개", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.55, w: 7.6, h: 2.2, fs: 12.5, file: "src/tokenize.c : sqlite3RunParser() — 상태", lines: [
    ["  int lastTokenParsed = -1;   /* 직전 토큰 종류 */", 1],
    ["  ...", 2],
    ["  pParse->sLastToken.z = zSql;      /* 파서에 전달할 토큰 */", 1],
    ["  pParse->sLastToken.n = (u32)n;", 0],
    ["  sqlite3Parser(pEngine, tokenType, pParse->sLastToken);", 0]
  ], caption: "해설: sLastToken은 Parse 구조체 안 — 토크나이저도 파서의 Parse를 빌려 쓴다(2주 struct 회수)." });
  lib.bullets(s, [
    "lastTokenParsed — OVER 판별(44장)과 입력 끝 처리(30장)의 재료",
    "sLastToken — 파서 액션 코드가 방금 받은 토큰 원문을 참조할 통로",
    "토크나이저 자체는 무상태 — 상태는 모두 호출자(RunParser)와 Parse 객체에"
  ], M, 4.05, 7.4, 1.9, { fs: 14 });
  lib.card(s, 8.5, 1.55, 4.23, 4.4, C.tint, C.lineC);
  s.addText("무상태의 의미", { x: 8.78, y: 1.82, w: 3.7, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("sqlite3GetToken은 정적 상태·전역 변수 없이\n(z, *tokenType)만으로 순수하게 작동한다.\n\n같은 입력은 언제나 같은 토큰 —\n스레드 안전·중첩 파싱(스키마 로드 중\n재파싱)이 저절로 성립한다.", { x: 8.78, y: 2.3, w: 3.72, h: 3.5, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 46. i64 반환형
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 반환형이 i64인 이유", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.6, h: 1.2, fs: 13, file: "src/tokenize.c : 3.54.1 실제 시그니처", lines: [
    ["i64 sqlite3GetToken(const unsigned char *z, int *tokenType){", 1]
  ], caption: "해설: 구교재·구문서에 int로 소개된 경우와 다름 — 3.54.1에서는 i64(64비트)." });
  lib.codeCard(s, { x: M, y: 3.35, w: 7.6, h: 1.55, fs: 13, file: "src/tokenize.c : sqlite3RunParser() — 수신 쪽", lines: [
    ["  i64 n = 0;         /* Length of the next token */", 1],
    ["  i64 mxSqlLen;      /* Max length of an SQL string */", 0],
    ["  n = sqlite3GetToken((u8*)zSql, &tokenType);", 0]
  ], caption: "해설: 루프의 n·mxSqlLen도 i64 — 아주 긴 SQL/토큰에서 32비트 오버플로를 원천 차단." });
  lib.bullets(s, [
    "기본 SQL 길이 제한 10억 바이트(SQLITE_MAX_SQL_LENGTH)는 int 안에 들어가지만, 빌드 설정으로 더 키울 수 있다",
    "문자열 리터럴 토큰 하나가 곧 SQL 전체 길이와 같아질 수 있다 — 길이 체계 전체를 64비트로",
    "강의 자료 인용 시 시그니처 복사가 아니라 '이름으로 찾아' 확인하라는 1주 원칙의 좋은 사례"
  ], M, 5.45, 7.4, 1.5, { fs: 13.5 });
  lib.card(s, 8.5, 1.6, 4.23, 5.0, C.accSoft, C.acc);
  s.addText("버전 노트 미리보기", { x: 8.78, y: 1.88, w: 3.7, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("3.54.1 확인 결과:\n· aiClass·CC_*·sqlite3GetToken·\n  sqlite3RunParser 모두 존재\n· 반환형 int→i64 확장\n· keywordCode도 (z, i64 n, *pType)\n· TK_QNUMBER 등 신규 토큰\n\n64장(버전 노트)에서 최종 정리.", { x: 8.78, y: 2.36, w: 3.72, h: 4.0, fontSize: 12.5, fontFace: KR, color: "5C3A06", lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 47. ASCII vs EBCDIC
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — #ifdef SQLITE_ASCII / SQLITE_EBCDIC 두 개의 세계", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.6, h: 2.6, fs: 12, file: "src/tokenize.c : aiClass 이중 정의 (구조)", lines: [
    ["static const unsigned char aiClass[] = {", 0],
    ["#ifdef SQLITE_ASCII", 1],
    ["/* 0x */   29, 28, ...   /* 우리가 읽는 판 */", 0],
    ["#endif", 0],
    ["#ifdef SQLITE_EBCDIC", 2],
    ["/* 0x */   29, 28, ...   /* IBM 메인프레임 판 */", 2],
    ["#endif", 0],
    ["};", 0]
  ], caption: "해설: 같은 함수가 인코딩별로 다른 표를 쓴다 — 3.54.1 기본 빌드는 항상 ASCII 판." });
  lib.bullets(s, [
    "EBCDIC 판의 알파벳은 0x81~0xA9 등 전혀 다른 위치 — 표가 다르면 CC 번호 세계도 그대로",
    "charMap(X) 매크로도 둘로 갈림: ASCII는 sqlite3UpperToLower, EBCDIC은 ebcdicToAscii 표",
    "이식성 전략: 논리(switch 구조)는 하나, 데이터(표)는 인코딩마다 — 12주 VFS와 같은 철학"
  ], M, 4.8, 7.4, 1.65, { fs: 14 });
  lib.card(s, 8.5, 1.6, 4.23, 4.85, C.tint, C.lineC);
  s.addText("읽는 판 고르기", { x: 8.78, y: 1.87, w: 3.7, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("grep -n EBCDIC src/tokenize.c\n→ 우리 빌드에 컴파일되지 않는\n   갈래는 전부 #ifdef 너머로\n   밀려 있다 (기본 갈래만 읽는\n   T3 규칙, 계획서 1절)", { x: 8.78, y: 2.35, w: 3.72, h: 3.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 48. charMap
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — charMap과 sqlite3UpperToLower", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.7, h: 2.4, fs: 12.5, file: "src/tokenize.c : charMap 정의", lines: [
    ["/* Used by keywordhash.h */", 1],
    ["#ifdef SQLITE_ASCII", 0],
    ["# define charMap(X) sqlite3UpperToLower[(unsigned char)X]", 1],
    ["#endif", 0],
    ["...", 2]
  ], caption: "해설: 주석 한 줄이 계약 — keywordhash.h(생성물)가 tokenize.c의 이 매크로에 의존한다." });
  lib.bullets(s, [
    "sqlite3UpperToLower는 util.c의 256바이트 조회표 — tolower() 라이브러리 호출 회피",
    "해시식 (charMap(z[0])*4)^(charMap(z[n-1])*3)^n — 첫 글자·끝 글자·길이만 섞는다",
    "왜 끝 글자? SELECT/SET처럼 앞 글자만 같은 짧은 형제들을 흩어 놓기 위한 설계",
    "생성 도구(mkkeywordhash)와 생성물 사용처(tokenize.c)가 매크로 하나로 악수 — 두 파일을 함께 읽어야 하는 이유"
  ], M, 4.6, 7.5, 1.95, { fs: 13 });
  lib.card(s, 8.6, 1.6, 4.13, 4.95, C.tint, C.lineC);
  s.addText("해시식 분해", { x: 8.85, y: 1.85, w: 3.6, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("z[0] 소문자 ×4\nz[n-1] 소문자 ×3\nn ×1\n→ XOR → % 127\n\n곱셈 계수(4·3·1)도 도구가\n탐색으로 정한 값 — 사람의\n손금이 아니라 기계의 선택.", { x: 8.85, y: 2.33, w: 3.6, h: 3.9, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.35, margin: 0 });
})();

(function () { // 49. 무상태·재진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 동시에 두 번 파싱해도 안전한 구조", type: "T2 개념" });
  const items = [["const 정적 데이터만", "aiClass·zKWText·aKWHash — 전부 static const, 쓰기 없음"], ["상태는 호출자에", "진행 위치 zSql·lastTokenParsed는 RunParser의 지역/Parse 필드"], ["Parse 1개 = 파싱 1건", "동시 파싱 = Parse 여러 개 — 서로 오염 없음"], ["중첩도 안전", "스키마 로드 중 CREATE 재파싱(6주): pParentParse로 바깥 파싱 보존"]];
  items.forEach(function (it, i) {
    const x = M + (i % 2) * 5.95, y = 1.75 + Math.floor(i / 2) * 1.75, w = 5.75, h = 1.55;
    lib.card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(it[0], { x: x + 0.24, y: y + 0.16, w: w - 0.48, h: 0.4, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(it[1], { x: x + 0.24, y: y + 0.62, w: w - 0.48, h: 0.8, fontSize: 12.5, fontFace: MONO, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  lib.noteChip(s, M, 5.5, 11.4, "C 코드 읽기의 체크리스트: '이 함수가 어떤 전역을 건드리나?' — tokenize.c의 답이 '없음'이라는 것이 오늘의 숙제였다.");
})();

(function () { // 50. mask 시스템
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 빌드 옵션별로 다른 키워드 집합 (mask)", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.8, h: 3.45, fs: 12, file: "tool/mkkeywordhash.c : 마스크 정의 (발췌)", lines: [
    ["#ifdef SQLITE_OMIT_TRIGGER", 0],
    ["#  define TRIGGER    0", 1],
    ["#else", 0],
    ["#  define TRIGGER    0x00002000", 0],
    ["#endif", 0],
    ["...", 2],
    ["#ifdef SQLITE_ENABLE_ORDERED_SET_AGGREGATES", 0],
    ["#  define ORDERSET   0x00800000   /* WITHIN이 살아나는 조건 */", 1],
    ["#else", 0],
    ["#  define ORDERSET   0", 1],
    ["#endif", 0]
  ], caption: "해설: mask==0이면 그 키워드는 생성물에서 빠진다 — 같은 도구, 다른 SQLite." });
  lib.bullets(s, [
    "OMIT_* / ENABLE_* 빌드 플래그가 키워드 목록까지 좌우 — 임베디드 축소 빌드의 관문",
    "3.54.1 기본: 표 148항목 → 컴파일 147(WITHIN 제외) — 26장 숫자의 출처",
    "'키워드 개수'는 단일 숫자가 아니다 — 어떤 빌드냐에 따라 답이 달라진다는 것이 교훈"
  ], 8.35, 1.8, 4.35, 3.3, { fs: 13.5 });
})();

(function () { // 51. 해시식 심화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 완전 해시 vs 보통 해시, 코드로 비교", type: "T2 개념" });
  const rows = [["보통 해시 (해시 체인)", "문자열 전체에 해시 → 체인 따라 strcmp", "체인 길이만큼 strcmp — 키워드마다 편차"], ["gperf류 완전 해시", "키워드 집합을 보고 함수를 생성 — 충돌 0", "생성이 어렵고 키가 바뀌면 재생성"], ["SQLite 방식 (준완전)", "첫글자^끝글자^길이 + 크기 탐색 + 우선순위 체인", "비교 1~2회, 코드는 표 몇 장으로 축소"]];
  rows.forEach(function (r, i) {
    const y = 1.75 + i * 1.28, hl = i === 2;
    lib.card(s, M, y, 11.4, 1.1, hl ? C.accSoft : C.tint2, hl ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.28, y: y, w: 2.9, h: 1.1, fontSize: 13.5, bold: true, fontFace: KR, color: hl ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.3, y: y, w: 4.5, h: 1.1, fontSize: 12, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 7.9, y: y, w: 3.3, h: 1.1, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.bullets(s, [
    "엄밀한 '완전 해시'보다 한 발 느슨하지만 — 우선순위(자주 쓰는 키워드 먼저)로 실질 속도를 확보",
    "검증 방법: 생성물 주석의 'Hash table decoded' 목록과 bucket 0=INSERT 식으로 대조(24장 손계산)"
  ], M, 5.75, 11.4, 0.95, { fs: 13.5 });
})();

(function () { // 52. 3단 구조 요약
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 원본·도구·생성물 3단 구조 총정리", type: "T4 다이어그램" });
  const cols = [["원본 (데이터)", "tool/mkkeywordhash.c\naKeywordTable 148항목", "사람이 고친다 — 오늘 시연의 +1줄도 여기", "33527A"],
                ["도구 (알고리즘)", "같은 파일의 main()\n크기 탐색·정렬·압축·출력", "잘 바뀌지 않는다 — 키가 늘어도 손댈 필요 없음", "27958C"],
                ["생성물 (코드)", "★keywordhash.h 482줄\n배열 5종 + keywordCode()", "make가 다시 만든다 — 절대 직접 편집 금지", TK_KW]];
  cols.forEach(function (c, i) {
    const x = M + i * 4.0, y = 1.8, w = 3.8, h = 3.0;
    lib.card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.22, y: y + 0.18, w: w - 0.44, h: 0.4, fontSize: 14.5, bold: true, fontFace: KR, color: c[3], margin: 0 });
    s.addText(c[1], { x: x + 0.22, y: y + 0.66, w: w - 0.44, h: 0.85, fontSize: 11.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(c[2], { x: x + 0.22, y: y + 1.62, w: w - 0.44, h: 1.2, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
    if (i < 2) lib.arrowR(s, x + w + 0.03, y + 1.5, 0.14);
  });
  lib.noteChip(s, M, 5.15, 11.4, "같은 3단이 parse.y→lemon→★parse.c(5주), vdbe.c→mkopcodeh.tcl→★opcodes.h(7주)로 두 번 더 등장 — 이 수업의 떠받침 구조.");
  s.addText("기억 낙점: '키워드 하나 추가'의 올바른 경로는 도구가 아니라 '원본 표'이다.", { x: M, y: 5.85, w: 11.4, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

// ============================================================ 9. 시연 T6 — 변경 1호 (53~60)
(function () { // 53. 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호", title: "시연 목표 — 키워드 1줄로 계층을 흔든다", type: "T6 시연" });
  s.addText("mkkeywordhash.c 표에 1줄을 넣으면\n\"토큰은 되는데 문법은 안 된다\"를 눈으로 증명한다", { x: M, y: 1.7, w: 11.9, h: 1.6, fontSize: 27, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  const steps = [["①", "원본 +1줄", "tool/mkkeywordhash.c\n표에 DOKDO 추가"], ["②", "make 재생성", "mkkeywordhash 재가동 →\n★keywordhash.h 재탄생"], ["③", "에러 메시지 변화", "near \"DOKDO\" →\nnear \";\" 로 이동"], ["④", "회귀 확인", "기존 쿼리 전부 무사 —\n계층 ②만 바뀌었다"]];
  steps.forEach(function (st, i) {
    const x = M + i * 3.02, w = 2.82, y = 3.6, h = 2.05;
    lib.card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.22, y: y + 0.18, w: 0.8, h: 0.5, fontSize: 22, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[1], { x: x + 0.22, y: y + 0.74, w: w - 0.44, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.22, y: y + 1.2, w: w - 0.44, h: 0.8, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("터미널 15분 · 패치는 week04-kw.patch로 준비 — 수업 중 타이핑은 make와 쿼리뿐.", { x: M, y: 5.95, w: 11.5, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("큐시트: 변경 1호의 포인트는 '토큰은 되지만 문법은 안 된다'. DOKDO가 TK_EXPLAIN 토큰으로 인식되어 에러 메시지가 바뀌는 것에서 끝내고, 진짜 새 문법은 parse.y가 필요하다고 5주를 예고한다. 모든 출력은 3.54.1 스크래치 빌드로 사전 검증 완료.");
})();

(function () { // 54. diff 소개
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호 · diff", title: "diff 소개 — 표에 딱 1줄", type: "T6 시연" });
  lib.codeCard(s, { x: M, y: 1.6, w: 8.1, h: 3.2, fs: 12, file: "week04-kw.patch (git diff 형식)", lines: [
    ["--- a/tool/mkkeywordhash.c", 2],
    ["+++ b/tool/mkkeywordhash.c", 2],
    [" @@ ... aKeywordTable[] ...", 0],
    ["   { \"DISTINCT\",         \"TK_DISTINCT\",     ALWAYS,           5      },", 0],
    ["+  { \"DOKDO\",            \"TK_EXPLAIN\",      EXPLAIN,          1      },", 1],
    ["   { \"DO\",               \"TK_DO\",           UPSERT,           2      },", 0],
    ["   { \"DROP\",             \"TK_DROP\",         ALWAYS,           1      },", 0]
  ], caption: "해설: 알파벳 순서(DISTINCT와 DO 사이)에 삽입 — 순서는 실질 무관(생성기가 재정렬)하지만 사람을 위한 관습." });
  lib.bullets(s, [
    "기존 토큰 TK_EXPLAIN에 매핑 — 새 TK_ 정의는 parse.h 재생성까지 타야 해서 빌드가 깨진다(부록 시연 1 원칙)",
    "EXPLAIN 마스크·우선순위 1도 원본 표의 관습 그대로",
    "'DOKDO'는 식별자로도 흔하지 않은 5글자 — 회귀 위험 최소"
  ], 8.95, 1.8, 3.75, 3.0, { fs: 13.5 });
  lib.noteChip(s, M, 5.15, 11.3, "무엇을 기대하나: DOKDO가 토크나이저에게 '단어'로 인식되어, 문장이 시작되지 않는 자리의 에러 지점이 움직인다.");
})();

(function () { // 55. 명령
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호 · 명령", title: "명령 — apply → make → 재빌드 범위 관찰", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.55, w: 7.9, h: 4.35, title: "week04 시연 스크립트 (3.54.1 검증 로그)", fs: 12, lines: [
    ["$ git apply week04-kw.patch", 0],
    ["$ make sqlite3", 0],
    ["./mkkeywordhash > keywordhash.h        ← ① 생성기 재가동", 1],
    ["rm -rf tsrc / mkdir tsrc / cp ...      ← ② 소스 재복사", 1],
    ["./jimsh tool/mksqlite3c.tcl ...        ← ③ sqlite3.c 재조립", 1],
    ["cc ... -o sqlite3 shell.c sqlite3.c    ← ④ 재컴파일", 1],
    ["$", 2],
    ["$ ./sqlite3 --version", 0],
    ["3.54.1 2026-10-16 14:45:20 ...         ← 버전 불변 확인", 1]
  ]});
  lib.bullets(s, [
    "관찰 1 — lemon은 재실행되지 않는다: parse.c·parse.h 재생성 없음(58장)",
    "관찰 2 — 재빌드 범위가 짧다: 도구 1개 + 헤더 1개 + 재컴파일",
    "실패 대비: 56·57장 기대 출력 슬라이드로 대체, 녹화 준비"
  ], 8.75, 1.75, 3.95, 3.0, { fs: 13 });
  s.addNotes("큐시트: make 출력에서 4개 단계를 손가락으로 짚는다. 특히 'lemon 재실행 없음'이 계층 분리의 물증. configure 직후 첫 make는 전체 빌드이므로 수업 전에 1회 완료해 둔다.");
})();

(function () { // 56. 기대 출력 ①
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호 · 기대 출력 1/2", title: "기대 출력① — 에러 메시지가 움직였다", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.55, w: 6.1, h: 2.75, title: "패치 전 — DOKDO는 식별자(TK_ID)", fs: 12, lines: [
    ["sqlite> DOKDO;", 0],
    ["Parse error: near \"DOKDO\": syntax error", 1],
    ["  DOKDO;", 2],
    ["  ^--- error here", 2]
  ]});
  lib.termCard(s, { x: 7.0, y: 1.55, w: 5.73, h: 2.75, title: "패치 후 — DOKDO는 TK_EXPLAIN", fs: 12, lines: [
    ["sqlite> DOKDO;", 0],
    ["Parse error: near \";\": syntax error", 1],
    ["  DOKDO;", 2],
    ["       ^--- error here   ← 지점 이동!", 1]
  ]});
  lib.bullets(s, [
    "메시지가 near \"DOKDO\" → near \";\" — 파서가 이제 'EXPLAIN 뒤에 문장이 와야 하는데 ;이 왔다'고 본다",
    "교차 확인: 순정 EXPLAIN; 도 똑같이 near \";\" — DOKDO가 EXPLAIN과 같은 토큰이라는 물증",
    "즉 '토큰은 되었다' — 그러나 DOKDO만의 문법 규칙은 없다(질문 59장, 5주 예고)"
  ], M, 4.55, 11.5, 1.9, { fs: 14 });
  s.addNotes("큐시트: 이 장이 변경 1호의 클라이맥스. '토큰은 되지만 문법은 안 된다'를 에러 지점 이동으로 증명한다. EXPLAIN;와 나란히 찍어 같음을 보여주면 완벽.");
})();

(function () { // 57. 기대 출력 ②
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호 · 기대 출력 2/2", title: "기대 출력② — 회귀 없음 + 뜻밖의 선물", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.55, w: 6.35, h: 3.1, title: "기존 쿼리 무사 + 키워드로 동작", fs: 11.5, lines: [
    ["sqlite> CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 0],
    ["sqlite> INSERT INTO t VALUES (2,'world');", 0],
    ["sqlite> SELECT b FROM t WHERE a = 2;    →   world", 1],
    ["sqlite> DOKDO SELECT b FROM t WHERE a = 2;", 0],
    ["addr  opcode          p1    p2    p3", 1],
    ["0     Init            0     7     0", 1],
    ["1     OpenRead        0     2     0", 1],
    ["...   (EXPLAIN 목록 — 3주 표와 동일)", 2]
  ]});
  lib.termCard(s, { x: 7.25, y: 1.55, w: 5.48, h: 3.1, title: "뜻밖의 선물 — 폴백이 지켜준다", fs: 12, lines: [
    ["sqlite> SELECT 1 AS dokdo;    →   1", 1],
    ["", 2],
    ["-- TK_EXPLAIN은 폴백 목록에 있어", 2],
    ["   식별자로도 계속 쓸 수 있다 (31~33장)", 2]
  ]});
  lib.bullets(s, [
    "DOKDO SELECT ...가 진짜 EXPLAIN처럼 동작 — 토큰이 기존 TK_EXPLAIN에 연결됐기 때문",
    "SELECT 1 AS dokdo도 여전히 성공 — 폴백이 '새 키워드가 옛 식별자를 잡아먹는 사고'를 막는다",
    "요약: 어휘(토큰) 확장은 1줄, 문법 확장은 parse.y 1규칙(5주 시연 2호), 의미 확장은 8주 함수"
  ], M, 4.85, 11.5, 1.7, { fs: 14 });
  s.addNotes("큐시트: 회귀 확인은 예시 쿼리 3줄 재실행으로. DOKDO SELECT의 EXPLAIN 출력은 관객 반응용 — '토큰은 되고, 남의 문법을 빌려 쓴다'로 마무리.");
})();

(function () { // 58. 관찰 — 생성물 직시
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호 · 관찰", title: "관찰 — ★keywordhash.h가 다시 태어났다", type: "T6 시연" });
  const rows = [["총 줄 수", "482줄", "484줄", "+2 (DOKDO 3곳: aKWCode·testcase·해시 주석)"], ["zKWText", "666바이트", "670바이트", "+4 — 'DOKDO' 문자열 편입"], ["버킷", "127칸 · score 231", "127칸 · score 239", "크기 유지, 충돌 점수만 미세 상승"], ["SQLITE_N_KEYWORD", "147", "148", "DOKDO가 148번째 키워드로"]];
  s.addText("★keywordhash.h", { x: M, y: 1.5, w: 3.2, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("패치 전", { x: 4.3, y: 1.5, w: 1.9, h: 0.4, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("패치 후", { x: 6.3, y: 1.5, w: 1.9, h: 0.4, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("의미", { x: 8.25, y: 1.5, w: 4.2, h: 0.4, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  rows.forEach(function (r, i) {
    const y = 1.95 + i * 0.82;
    lib.card(s, M, y, 11.4, 0.7, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 3.3, h: 0.7, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: 4.3, y: y, w: 1.9, h: 0.7, fontSize: 12, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[2], { x: 6.3, y: y, w: 1.9, h: 0.7, fontSize: 12, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[3], { x: 8.25, y: y, w: 4.55, h: 0.7, fontSize: 11, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.noteChip(s, M, 5.4, 11.4, "그리고 parse.c(6,338줄)·parse.h(186줄)은 한 글자도 안 변했다 — lemon이 안 돌았다. 토크나이저 계층만 재생성, 파서 계층 무사 = 계층 분리의 물증.");
  s.addText("참고: 계획서에는 parse.h diff를 예고했지만 이 패치 구성(기존 토큰 매핑)에서는 parse.h가 변하지 않는다 — 오히려 계층 분리를 더 잘 보여준다.", { x: M, y: 6.0, w: 11.5, h: 0.55, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("큐시트: git status에서 M tool/mkkeywordhash.c 하나(+생성물)만 보이는 것도 보여줄 것. wc -l keywordhash.h 482→484 대조.");
})();

(function () { // 59. 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호", title: "돌아와서 — 물을 질문 3개", type: "T6 시연" });
  const qs = [["Q1", "DOKDO만의 새 문법은 왜 안 되나?", "문법은 parse.y의 규칙에 산다 — 파서(③)를 안 고쳤기 때문. 5주 시연 2호에서 규칙 1줄로 해결한다."],
              ["Q2", "keywordhash.h는 누가 다시 만들었나?", "make가 mkkeywordhash를 재실행 — 1주 그림 D 파이프라인이 살아 움직인 것 (55장 로그 ①번 줄)."],
              ["Q3", "SELECT 1 AS dokdo는 왜 아직 되나?", "TK_EXPLAIN이 폴백 목록에 있어 식별자로 격하 가능 — 31~33장 폴백의 실습 판."]];
  qs.forEach(function (q, i) {
    const y = 1.9 + i * 1.5;
    lib.card(s, M, y, 11.4, 1.3, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 0.95, h: 1.3, fontSize: 25, bold: true, fontFace: MONO, color: i === 0 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.35, y: y + 0.17, w: 10.0, h: 0.45, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.35, y: y + 0.68, w: 9.9, h: 0.5, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("Q1이 5주 연결 고리: '어휘 확장(오늘) ≠ 문법 확장(5주) ≠ 의미 확장(8주)' 3단 구분을 다시 한 번 구두로.");
})();

(function () { // 60. 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 변경 1호", title: "시연 정리 — 계층 하나만 바꿨는데", type: "T6 시연" });
  s.addText("원본 1줄 → 생성물 2줄 증가 →\n에러 메시지가 이동하고 기존 세계는 무사했다", { x: M, y: 1.75, w: 9.9, h: 1.5, fontSize: 26, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
  lib.bullets(s, [
    "변경의 경로: 도구 소스(원본) → make → ★생성물 → 토크나이저 동작 — '생성물은 손대지 않는다'의 실천",
    "아래 계층(③ 파서)과 위 계층(① 셸)은 재컴파일되지도 않았다 — 좋은 계층의 정의",
    "남은 갈증 '내 키워드로 문장을 만들고 싶다'가 정확히 다음 주 동기부여가 된다"
  ], M, 3.5, 9.7, 1.9, { fs: 15 });
  lib.card(s, 10.05, 1.85, 2.7, 3.3, C.ink, C.ink);
  s.addText("변경 1호", { x: 10.3, y: 2.1, w: 2.2, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("4주 토크나이저\n\n이어서\n5주 파서(+규칙)\n8주 함수\n12주 VFS", { x: 10.3, y: 2.62, w: 2.25, h: 2.4, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.35, margin: 0 });
})();

// ============================================================ 10. 정리 T7 (61~64)
(function () { // 61. 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [["①", "토크나이저는 분류표와 switch가 전부", "aiClass[] 256바이트 → CC_* 갈래 → sqlite3GetToken 한 함수 (899줄 파일)"],
               ["②", "키워드 판별은 생성된 해시가 맡는다", "mkkeywordhash.c 표 148항목 → ★keywordhash.h — 비교 1~2회, zKWText 압축"],
               ["③", "토큰은 원문 포인터와 길이", "Token{z, n} — 복사 0, NUL 종결 없음. 첫 복사는 파서의 dequote에서"]];
  its.forEach(function (it, i) {
    const y = 1.85 + i * 1.5;
    lib.card(s, M, y, 11.4, 1.3, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.3, y: y, w: 0.95, h: 1.3, fontSize: 30, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(it[1], { x: M + 1.35, y: y + 0.17, w: 9.9, h: 0.45, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[2], { x: M + 1.35, y: y + 0.68, w: 9.9, h: 0.5, fontSize: 12.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addNotes("시험 후보: 'SELECT b FROM t의 토큰 9개를 종류까지 나열하시오' — 오늘 9장 그림이 정답지.");
})();

(function () { // 62. 다음 주 예고
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — ③ 파서와 Lemon", type: "T7 정리" });
  s.addText("토큰을 받아 트리를 만든다\n+ 문법 생성기 Lemon", { x: M, y: 1.8, w: 10.5, h: 1.55, fontSize: 32, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  const nx = [["parse.y", "문법 + 각 규칙의 C 액션이\n한 파일에 사는 독특한 형태"], ["★parse.c", "lemon이 구운 LALR 테이블\n6,338줄의 생성물"], ["변경 2호", "지난주 키워드를 받는\n문법 규칙 1줄 추가"]];
  nx.forEach(function (n, i) {
    const x = M + i * 4.0, y = 3.6, w = 3.8, h = 1.9;
    lib.card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(n[0], { x: x + 0.22, y: y + 0.2, w: w - 0.44, h: 0.42, fontSize: 15.5, bold: true, fontFace: MONO, color: i === 2 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(n[1], { x: x + 0.22, y: y + 0.72, w: w - 0.44, h: 1.05, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("오늘의 DOKDO가 문법을 얻는 날 — 시연 1호와 2호가 한 줄로 이어진다.", { x: M, y: 5.85, w: 11.4, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 63. 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것 — 주말 과제", type: "T7 정리" });
  const files = [["src/tokenize.c", "899줄 (실측)", "오늘 배운 순서대로 처음부터 끝까지 — 발췌 없이 읽을 수 있는 몇 안 되는 핵심 파일"],
                 ["tool/mkkeywordhash.c", "722줄", "main()의 탐색 루프(25장)를 직접 따라가 볼 것 — zKWText 압축 알고리즘 도전과제"],
                 ["★keywordhash.h", "482줄 (빌드 생성물)", "배열 5종의 값을 24장 손계산과 대조 — INSERT(버킷 0) 검증은 이미 했다"]];
  files.forEach(function (f, i) {
    const y = 1.85 + i * 1.5;
    lib.card(s, M, y, 11.4, 1.3, C.tint2, C.lineC);
    s.addText(f[0], { x: M + 0.3, y: y + 0.16, w: 4.6, h: 0.5, fontSize: 15.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(f[1], { x: M + 0.3, y: y + 0.75, w: 4.6, h: 0.4, fontSize: 12, fontFace: MONO, color: C.acc, margin: 0 });
    s.addText(f[2], { x: M + 5.1, y: y, w: 6.05, h: 1.3, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("덤: sqlite.org/lang.html의 'Reserved Keywords' 절 — 폴백 이야기(31~33장)의 공식 판.", { x: M, y: 6.35, w: 11.4, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 64. 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — tokenize.c 3.54.1 구조 확인 결과", type: "T7 정리" });
  lib.card(s, M, 1.5, 11.4, 3.3, C.tint, C.lineC);
  const checks = [["aiClass[]", "존재 (61행~, ASCII/EBCDIC 이중 정의 유지)"],
                  ["CC_* 상수", "존재 — 0 CC_X ~ 30 CC_BOM, 31종"],
                  ["sqlite3GetToken()", "존재 — 시그니처 i64 반환 (구 교재 int와 상이)"],
                  ["sqlite3RunParser()", "존재 — TK_ILLEGAL은 'unrecognized token' 메시지로"],
                  ["keywordCode()", "★keywordhash.h — (char*, i64 n, int*)형"],
                  ["키워드 수", "표 148항목 / 기본 빌드 SQLITE_N_KEYWORD 147 (WITHIN 제외)"]];
  s.addText("grep -n \"aiClass\\|CC_\\|sqlite3GetToken\\|sqlite3RunParser\" src/tokenize.c — 전부 현존, 발췌는 실제 구조 그대로", { x: M + 0.25, y: 1.66, w: 10.9, h: 0.4, fontSize: 11.5, fontFace: MONO, color: C.pri, margin: 0 });
  checks.forEach(function (c, i) {
    const y = 2.12 + i * 0.44;
    s.addText(c[0], { x: M + 0.25, y: y, w: 3.1, h: 0.4, fontSize: 12, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(c[1], { x: M + 3.45, y: y, w: 7.7, h: 0.4, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.bullets(s, [
    "생성물 위치: keywordhash.h·parse.c·parse.h는 저장소 루트에 생성(make) — src/ 아님, 슬라이드 표기는 이를 따름",
    "계획서 대비 정정 2건: ① parse.h diff는 이 패치에서 발생하지 않음(58장) ② 키워드 수 148/147 병기(26장)",
    "TK_QNUMBER(183)·deliberate_fall_through 등은 3.54.1 기본 빌드에 실제 포함된 것만 발췌"
  ], M, 5.05, 11.4, 1.7, { fs: 13 });
})();

// ============================================================ 11. 예비·심화 (65~70)
(function () { // 65. 식별자 최대 길이
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 식별자 길이와 SQL 길이 제한", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.6, h: 2.45, fs: 12.5, file: "src/tokenize.c : sqlite3RunParser() — 길이 감시", lines: [
    ["  mxSqlLen = db->aLimit[SQLITE_LIMIT_SQL_LENGTH];", 1],
    ["  ...", 2],
    ["    n = sqlite3GetToken((u8*)zSql, &tokenType);", 0],
    ["    mxSqlLen -= n;", 1],
    ["    if( mxSqlLen<0 ){", 0],
    ["      pParse->rc = SQLITE_TOOBIG;  pParse->nErr++;  break;", 0],
    ["    }", 0]
  ], caption: "해설: 식별자 길이 제한은 없다 — 토큰이든 뭐든 SQL 전체 길이(기본 10억 바이트)로만 제한한다." });
  lib.bullets(s, [
    "토큰 1개가 SQL 전체와 같아도 허용 — 극단적으로 긴 문자열 리터럴이 그 사례",
    "aLimit는 2주 sqlite3 구조체의 배열 — PRAGMA limit / sqlite3_limit()로 조정",
    "TOOBIG 판정도 파서 루프 안 — 토크나이저는 자르기만, 정책은 RunParser가"
  ], M, 4.65, 7.4, 1.75, { fs: 14 });
  lib.card(s, 8.5, 1.6, 4.23, 4.4, C.tint, C.lineC);
  s.addText("SQLITE_MAX_SQL_LENGTH", { x: 8.75, y: 1.85, w: 3.75, h: 0.4, fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("기본값 1,000,000,000 바이트\n(src/sqliteLimit.h)\n\n연결·컴파일 시점 상한 —\n런타임은 늘릴 수만 없고\n줄이는 것만 가능 (2주)\n\n10억 = i64 시그니처가\n필요해지는 세계 (46장)", { x: 8.75, y: 2.32, w: 3.75, h: 3.5, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 66. NUL 문자 처리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — NUL 문자(0x00)와의 약속", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.6, w: 7.6, h: 1.85, fs: 12.5, file: "src/tokenize.c : sqlite3GetToken() — CC_NUL", lines: [
    ["    case CC_NUL: {", 0],
    ["      *tokenType = TK_ILLEGAL;", 1],
    ["      return 0;             /* 길이 0 = '더 없음' 신호 */", 1],
    ["    }", 0]
  ], caption: "해설: aiClass[0]=29(CC_NUL). 길이 0을 반환하면 루프의 zSql[0]==0 갈래(30장)와 만난다." });
  lib.bullets(s, [
    "토크나이저의 모든 탐색 루프가 c!=0 조건으로 종료 — C 문자열 관습을 그대로 계약으로",
    "따라서 SQL 중간의 NUL은 '끝'으로 해석 — 문자열 리터럴 안에도 NUL을 넣을 수 없다",
    "BLOB(x'00...')은 예외 — 16진 표기라 텍스트에 0x00이 직접 등장하지 않는다",
    "길이를 아는 API(prepare의 nByte)로 넘겨도 내부 관습은 동일 — 경계는 언제나 zSql[0]==0"
  ], M, 3.7, 7.4, 2.6, { fs: 14 });
  lib.card(s, 8.5, 1.6, 4.23, 4.6, C.tint, C.lineC);
  s.addText("질문 대비", { x: 8.78, y: 1.88, w: 3.7, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("\"문자열에 \\0을 저장하려면?\"\n→ char(0) 함수 또는 blob,\n   x'00' 리터럴로.\n\n\"CC_NUL이 TK_ILLEGAL인데\n왜 unrecognized 메시지가\n안 뜨나?\"\n→ 길이 0 + zSql[0]==0이\n먼저 만나는 갈래가\n'정상 종료'이기 때문.", { x: 8.78, y: 2.35, w: 3.72, h: 3.7, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 67. DQS
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 큰따옴표 문자열(DQS)의 유혹과 차단", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.6, w: 7.6, h: 2.15, title: "이 빌드에서 \"...\"는 문자열이 아니다 (3.54.1 실행)", fs: 12, lines: [
    ["sqlite> SELECT \"b\" FROM t;", 0],
    ["Parse error: no such column: \"b\"", 1],
    ["  - should this be a string literal in single-quotes?", 1],
    ["        → 큰따옴표는 식별자 — 친절한 안내 메시지까지", 2]
  ]});
  lib.bullets(s, [
    "표준 SQL: \"...\"는 식별자, '...'만 문자열 — 그런데 MySQL 관습이 세상을 오염시켰다",
    "SQLite의 옛 기본: 없는 열이면 문자열로 격하(DQS on) — 지금은 권장 off",
    "이 수업 빌드: -DSQLITE_DQS=0 — 55장 make 로그의 cc 행에서 확인 가능",
    "교훈: 따옴표 4종(34장)의 의미는 시대에 따라 조정되어 왔다 — 토크나이저도 산 역사의 일부"
  ], M, 4.0, 7.4, 2.4, { fs: 14 });
  lib.card(s, 8.5, 1.6, 4.23, 4.6, C.accSoft, C.acc);
  s.addText("왜 위험한가", { x: 8.78, y: 1.88, w: 3.7, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("SELECT \"typo\" FROM t;\n\n열이 있으면 조용히 통과,\n없으면 문자열 'typo'가 되어\n결과가 틀려도 에러가 안\n난다 — 버그가 숨는다.\n\nDQS off가 주는 확실성:\n식별자와 문자열의 경계를\n토크나이저가 지켜준다.", { x: 8.78, y: 2.35, w: 3.72, h: 3.7, fontSize: 12.5, fontFace: KR, color: "5C3A06", lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 68. 이스케이프 규칙표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 따옴표 안의 따옴표, 4종 규칙표", type: "T2 개념" });
  const rows = [["'don''t'", "'' → '", "문자열 안 작은따옴표", true], ['"a""b"', '"" → "', "식별자 안 큰따옴표", false], ["`a``b`", "`` → `", "백틱 안 백틱 (MySQL 규칙)", false], ["[a]b]", "] 가 첫 등장에서 종료", "대괄호는 이스케이프 없음", false]];
  rows.forEach(function (r, i) {
    const y = 1.7 + i * 1.02;
    lib.card(s, M, y, 11.4, 0.88, r[3] ? C.accSoft : C.tint2, r[3] ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.28, y: y, w: 2.5, h: 0.88, fontSize: 15, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.0, y: y, w: 3.1, h: 0.88, fontSize: 12.5, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 6.3, y: y, w: 4.9, h: 0.88, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.noteChip(s, M, 5.95, 11.4, "코드상 근거: CC_QUOTE case의 if( z[i+1]==delim ) i++;  한 줄이 '' \"\" `` 세 종을 다 처리 — [...]만 별도 case.");
})();

(function () { // 69. Q&A
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "질의응답", type: "T2 개념" });
  s.addText("Q&A", { x: M, y: 2.1, w: 6, h: 1.7, fontSize: 88, bold: true, fontFace: KR, color: C.tint, margin: 0 });
  lib.bullets(s, [
    "예상 질문 1 — \"왜 손으로 쓴 해시를 안 쓰나?\" → 148 키워드의 충돌 없는 손 해시는 매 릴리스 다시 짜야 한다 — 생성기가 정답(21장)",
    "예상 질문 2 — \"다른 DB의 토크나이저와 다른 점은?\" → re2c/lex 자동 생성이 일반적 — SQLite는 손으로 쓴 300줄 + 생성 해시로 충분했다",
    "예상 질문 3 — \"토크나이저를 바꾸면 FTS 토크나이저도 바뀌나?\" → 다른 세계! FTS5 토크나이저는 색인용(13주), 오늘의 것은 SQL 파싱용",
    "남는 시간: 42장(주석 case)·43장(변수 토큰)을 라이브 grep으로 다시 짚기"
  ], M, 3.95, 11.5, 2.3, { fs: 14.5 });
})();

(function () { // 70. 예비 — 5주 미리보기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 다음 주 읽기 미리보기 (시간 남을 때)", type: "T2 개념" });
  lib.bullets(s, [
    "src/parse.y 머리 60줄 — %include·%token_prefix TK_·%extra_context 선언만 훑어오기",
    "오늘의 폴백(31~33장)이 parse.y의 %fallback이라는 선언 하나였다는 것만 기억하면 충분",
    "용어 답사: LALR(1)·shift/reduce·reduce — 사전 지식 없이 도착해도 된다 (5주 2~10장에서 처음부터)"
  ], M, 2.0, 11.4, 2.0, { fs: 15.5, gap: 12 });
  lib.card(s, M, 4.3, 11.4, 1.35, C.tint, C.lineC);
  s.addText("주말 과제(63장)와 합치면 30분 남짓 — tokenize.c는 899줄이니 오늘 배운 지도만 들고 가면 첫 정독이 가능하다", { x: M + 0.3, y: 4.3, w: 10.8, h: 1.35, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 71. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — 패치 적용 실패 대비", type: "예비", dark: true });
  const st = [["1", "56·57장 기대 출력 슬라이드로 대체", "before/after 출력은 전부 캡처 완료"],
              ["2", "녹화 영상 재생 (1분)", "apply → make → DOKDO; → DOKDO SELECT"],
              ["3", "git checkout tool/mkkeywordhash.c && make sqlite3", "원복 절차도 함께 시연 — 안전장치 교육"]];
  st.forEach(function (t, i) {
    const y = 2.15 + i * 1.3;
    lib.card(s, M, y, 11.4, 1.1, C.inkCard, C.inkSoft);
    s.addText(t[0], { x: M + 0.3, y: y, w: 0.7, h: 1.1, fontSize: 24, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 1.2, y: y + 0.16, w: 9.9, h: 0.45, fontSize: 14.5, bold: true, fontFace: t[2].indexOf("git") === 0 ? MONO : KR, color: "FFFFFF", margin: 0 });
    s.addText(t[2], { x: M + 1.2, y: y + 0.64, w: 9.9, h: 0.4, fontSize: 12, fontFace: KR, color: C.lmut, margin: 0 });
  });
})();

(function () { // 72. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("4주 완료 — 다음 주 \"③ 파서와 Lemon: 토큰을 받아 트리를 만든다\"", { x: M, y: 2.9, w: 11.6, h: 0.9, fontSize: 28, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.95, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("오늘의 한 줄 — 토크나이저는 문자를 자르고, 완전 해시가 이름을 붙인다.", { x: M, y: 4.75, w: 11, h: 0.4, fontSize: 13.5, fontFace: KR, color: C.lmut, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week04.pptx" }).then(function () {
  console.log("written: decks/week04.pptx, slides =", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH: expected 72, got " + lib.pageNo()); process.exit(1); }
});
