// week08 deck — SQLite 소스 분석 강의 8주차 (72장)
// 8주 — 중간 정리와 첫 변경: SQL 함수 추가
// 발췌 전부 SQLite 3.54.1 (version-3.54.1) 실소스 grep 검증 완료
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "8주 — 중간 정리와 첫 변경: SQL 함수 추가";

const lib = makeLib(p, { week: 8, foot: "SQLite 소스 분석 · 8주 — 중간 정리와 첫 확장", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;

// 로컬 헬퍼 — lib에 없는 것만 (그림자는 lib.sh 팩토리 사용)
function chip(s, x, y, w, h, text, fillC, lineC, txC, fs, bold, mono) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: fillC }, line: { color: lineC || fillC, width: 0.8 }, shadow: lib.sh() });
  s.addText(text, { x: x + 0.06, y: y, w: w - 0.12, h: h, align: "center", valign: "middle", fontSize: fs || 12.5, bold: !!bold, fontFace: mono ? MONO : KR, color: txC || C.txt, margin: 0 });
}
function layerBar(s, x, y, w, h, idx, label) {
  const L = lib.LAYERS[idx];
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: L[3], transparency: 14 }, line: { color: L[3], width: 1.4 }, shadow: lib.sh() });
  s.addText(String(idx + 1) + " " + L[0], { x: x + 0.18, y: y, w: 2.6, h: h, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText(label, { x: x + 2.9, y: y, w: w - 3.1, h: h, fontSize: 11, fontFace: MONO, color: "F2F7FB", valign: "middle", margin: 0 });
}
// 세로 실행 흐름(7주 대표 그림 재구성판): items=[[op, note]], 점프 곡선(Init→Goto)
function vflow(s, x, y, w, items, fs) {
  const ih = 0.42, gap = 0.075;
  items.forEach(function (it, i) {
    const yy = y + i * (ih + gap);
    const hot = it[2] === 1;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: yy, w: w, h: ih, rectRadius: 0.04, fill: { color: hot ? "EAF3EC" : C.tint2 }, line: { color: hot ? C.ok : C.lineC, width: hot ? 1.2 : 0.7 } });
    s.addText(it[0], { x: x + 0.14, y: yy, w: w * 0.5, h: ih, fontSize: fs || 12, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    if (it[1]) s.addText(it[1], { x: x + w * 0.52, y: yy, w: w * 0.46, h: ih, fontSize: 10.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  return y + items.length * (ih + gap);
}
function weekBadge(s, x, y, txt) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: 1.06, h: 0.34, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.9 } });
  s.addText(txt, { x: x, y: y, w: 1.06, h: 0.34, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 다크 제목
  const s = lib.newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스 · P2 완주 주", { x: M, y: 1.66, w: 9, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("중간 정리 —\n그리고 첫 확장", { x: M, y: 2.08, w: 9.6, h: 1.95, fontSize: 47, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("8주 — 4~7주를 한 그림으로 다시 보고, SQL 함수를 소스에 추가한다", { x: M, y: 4.14, w: 10.2, h: 0.44, fontSize: 17, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.82, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.82, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("변경 시연 3호 — hello() 함수 9줄    |    시연 비중 최대 · 터미널 20분", { x: M, y: 5.72, w: 10.5, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("08", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("P2(위→아래) 완주 주. 오늘 순서: ① 종합 4단 그림(5~10) ② 중간고사 범위(11) ③ 함수 등록부·absFunc(12~18) ④ 호출 경로 4단계 추적(19~24) ⑤ 시연 3호(43~51).");
})();

(function () { // 2. 그림 A — 8주 ▣, P2 완주
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "순서 — P2 \"위→아래\" 완주", type: "T1 로드맵" });
  lib.diagramA(s, 8);
  chip(s, 10.72, 3.30, 1.62, 0.36, "P2 완주 ▣", C.acc, C.acc, "FFFFFF", 12.5, true);
  lib.noteChip(s, M, 6.42, 9.3, "4~8주 = P2. 8주로 다섯 칸을 전부 지났다 — 다음 주 9주에서 화살표 방향이 바뀐다(↓ → ↑).");
  s.addNotes("그림 A: 1~7주 ■(지나옴), 8주 ▣(오늘). P2의 마지막 본 계층은 7주 VDBE였고, 오늘은 ④의 확장점에서 P2를 매듭는다.");
})();

(function () { // 3. 그림 B — ②③④⑤ 경로 전체 강조
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "계층 — 오늘은 ②→⑤ 경로 전체가 무대", type: "T1 로드맵" });
  lib.diagramB(s, [1, 2, 3, 4], "오늘은 계층 하나가 아니라 함수 하나가 지나는 ②→⑤ 경로 전체를 다시 지난다 · ★ = 생성 파일 · 파일·함수명은 3.54.1 기준");
  s.addNotes("그림 B: ② Tokenizer ③ Parser ④ Code Gen(func.c 포함) ⑤ VDBE 동시 강조. 함수 호출은 이 네 계층을 관통 — 23장 그림에서 시각화.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 실행 흐름도", type: "T1 로드맵" });
  s.addText("7주의 마지막 그림: 예시 쿼리의 명령어 8개가\nsqlite3VdbeExec의 큰 switch를 지나가는 흐름", { x: 7.0, y: 1.62, w: 5.7, h: 0.95, fontSize: 16.5, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.15, margin: 0 });
  const endY = vflow(s, M, 1.62, 5.6, [
    ["Init", "p4 레이블로 점프"],
    ["Transaction", "트랜잭션 시작"],
    ["OpenRead", "커서 열기 — p2=루트 페이지"],
    ["Integer", "r1 = 2"],
    ["SeekRowid", "rowid=2로 직행"],
    ["Column", "b 열 디코드 → r2"],
    ["ResultRow", "산출 행 확정"],
    ["Halt", "자동 커밋·종료"]
  ]);
  s.addText("명령어 하나 = case 하나 — 이제 이 그림의 모든 칸을 한 번씩 지났다", { x: M, y: endY + 0.1, w: 5.9, h: 0.55, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "오늘은 여기에 명령어 하나를 추가한다 — OP_Function",
    "그 명령어가 부르는 것이 함수 등록부의 xSFunc — 오늘의 주인공",
    "4·5·6·7주가 만든 길 위에서, 확장이 어디 열려 있는지 확인"
  ], 7.0, 2.75, 5.65, 2.4, { fs: 14 });
  lib.weekTrack(s, 8, "8주차 — P2 위→아래 완주(4~8주) · ④ 함수 확장점");
  s.addNotes("회수 질문(7주 55장): ResultRow 후 어디서 멈췄나 → pc 보존 후 sqlite3_step 복귀. 오늘 10장에서 다시 확인 문제로.");
})();

// ============================================================ 종합 4단 그림 (5~11)
(function () { // 5. 4단 변신 한 장 (대형)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리", title: "4단 변신 한 장 — 텍스트가 실행 흐름이 되기까지", type: "T4 구조" });
  const stages = [
    ["① SQL 텍스트", "3주 시작", "\"SELECT b FROM t\nWHERE a = 2;\"", null],
    ["② 토큰 배열", "4주", "SELECT b FROM t\nWHERE a = 2\n→ TK_* 8개·Token{z,n}", "sqlite3GetToken\nkeywordCode"],
    ["③ Select 트리", "5주", "Select\n├ pEList: b\n├ pSrc: t\n└ pWhere: EQ(a,2)", "parse.y 규칙\nsqlite3ExprFunction"],
    ["④ 명령어 8개", "6주", "Init·Transaction\nOpenRead·Integer\nSeekRowid·Column\nResultRow·Halt", "lookupName\nsqlite3ExprCode\nsqlite3VdbeAddOp3"],
    ["⑤ 실행 흐름", "7주", "pc 0→7 순회\nr1=2 → r2='world'\nSQLITE_ROW", "sqlite3VdbeExec\nOP_SeekRowid·\nOP_Column"]
  ];
  const w = 2.25, gap = 0.22;
  stages.forEach(function (st, i) {
    const x = M + i * (w + gap);
    lib.card(s, x, 2.02, w, 3.42, i === 0 ? C.tint : C.tint2, C.lineC);
    weekBadge(s, x + 0.12, 2.14, st[1]);
    s.addText(st[0], { x: x + 0.12, y: 2.56, w: w - 0.24, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(st[2], { x: x + 0.14, y: 2.98, w: w - 0.28, h: 1.55, fontSize: 11.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.12, margin: 0 });
    if (st[3]) s.addText(st[3], { x: x + 0.14, y: 4.62, w: w - 0.28, h: 0.72, fontSize: 10.5, fontFace: MONO, color: "9A5B08", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 4) lib.arrowR(s, x + w + 0.015, 3.7, gap - 0.03);
  });
  s.addText("같은 쿼리가 5주에 걸쳐 다섯 개의 모습으로 변했다 — 매주의 출력이 다음 주의 입력이었다", { x: M, y: 5.62, w: 12.1, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.txt, align: "center", margin: 0 });
  s.addText("그림 C 3판 중 오늘 판 — 3주(라벨 없음) → 8주(4~7주 라벨, 오늘) → 15주(전체 라벨). 갈색 = 이번 단계를 만든 함수(3.54.1).", { x: M, y: 6.18, w: 12.1, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("15주 그림 C 완성판의 중간 단계. 함수명 라벨은 3.54.1 grep 검증: sqlite3GetToken/keywordCode(4주), parse.y·sqlite3ExprFunction(5주), lookupName·sqlite3ExprCode·sqlite3VdbeAddOp3(6주), sqlite3VdbeExec(7주).");
})();

(function () { // 6. 단계 ① 텍스트→토큰 (4주 회수)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리 · 단계 1/4", title: "① 텍스트 → 토큰 (4주 회수)", type: "T4 구조" });
  const toks = [["SELECT", "TK_SELECT"], ["b", "TK_ID"], ["FROM", "TK_FROM"], ["t", "TK_ID"], ["WHERE", "TK_FROM2"], ["a", "TK_ID"], ["=", "TK_EQ"], ["2", "TK_INTEGER"]];
  toks[4][1] = "TK_WHERE";
  let tx = M;
  toks.forEach(function (t) {
    const w = 0.52 + t[0].length * 0.13;
    chip(s, tx, 1.95, w, 0.52, t[0], "FFFFFF", "2E7CA6", C.txt, 13.5, true, true);
    // 라벨 박스는 칩보다 넓게 중앙 정렬(TK_INTEGER 등 긴 라벨의 단어 중간 wrap 방지)
    const lw = Math.max(w, t[1].length * 0.095 + 0.1);
    s.addText(t[1], { x: tx + (w - lw) / 2, y: 2.5, w: lw, h: 0.3, align: "center", fontSize: 10.5, fontFace: MONO, color: "2E7CA6", margin: 0 });
    tx += w + 0.28;
  });
  lib.arrowD(s, 6.6, 1.6, 0.3);
  const cards = [
    ["Token {z, n}", "복사 없이 원문 버퍼를 가리키는 포인터+길이 — 파서·코드생성이 원문을 공유", "src/sqliteInt.h"],
    ["aiClass[256]", "256바이트 조회표가 곧 분류기 — O(1), if-else 사슬 아님", "src/tokenize.c"],
    ["keywordCode()", "★keywordhash.h — 생성된 완전 해시, 충돌 0·런타임 비교 1번", "★src/keywordhash.h"]
  ];
  cards.forEach(function (cd, i) {
    const x = M + i * 4.15, w = 3.95;
    lib.card(s, x, 3.15, w, 2.25, C.tint2, C.lineC);
    s.addText(cd[0], { x: x + 0.24, y: 3.38, w: w - 0.48, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(cd[1], { x: x + 0.24, y: 3.86, w: w - 0.48, h: 1.0, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(cd[2], { x: x + 0.24, y: 4.92, w: w - 0.48, h: 0.3, fontSize: 10.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("변경 시연 1호도 여기 있었다 — 키워드를 추가하면 토큰은 되지만 문법은 안 됐다. 문법은 다음 단계의 것", { x: M, y: 5.75, w: 12.1, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("토큰 8개: SELECT(TK_SELECT), b/a/t(TK_ID), FROM/WHERE(키워드), =(TK_EQ), 2(TK_INTEGER). 4주 대표 그림을 본 스크립트에서 재구성.");
})();

(function () { // 7. 단계 ② 토큰→트리 (5주 회수)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리 · 단계 2/4", title: "② 토큰 → Select 트리 (5주 회수)", type: "T4 구조" });
  // root
  chip(s, 5.4, 1.85, 2.5, 0.55, "Select", C.pri, C.pri, "FFFFFF", 15, true, true);
  // root → children 커넥터 (수직-수평-수직)
  s.addShape(p.shapes.LINE, { x: 6.65, y: 2.40, w: 0, h: 0.25, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 3.4, y: 2.65, w: 6.5, h: 0, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 3.4, y: 2.65, w: 0, h: 0.25, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 6.65, y: 2.65, w: 0, h: 0.25, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 9.9, y: 2.65, w: 0, h: 0.25, line: { color: C.mut, width: 1 } });
  // children
  chip(s, 2.3, 2.9, 2.2, 0.72, "pEList : ExprList", "27958C", "27958C", "FFFFFF", 12.5, true);
  chip(s, 5.55, 2.9, 2.2, 0.72, "pSrc : SrcList", "27958C", "27958C", "FFFFFF", 12.5, true);
  chip(s, 8.8, 2.9, 2.2, 0.72, "pWhere : Expr(EQ)", "27958C", "27958C", "FFFFFF", 12.5, true);
  s.addText("[ b ]", { x: 2.3, y: 3.66, w: 2.2, h: 0.32, align: "center", fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("[ t (a INTEGER PK, b TEXT) ]", { x: 5.05, y: 3.66, w: 3.2, h: 0.32, align: "center", fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
  // EQ → 자식 커넥터
  s.addShape(p.shapes.LINE, { x: 9.9, y: 3.62, w: 0, h: 0.21, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 9.0, y: 3.83, w: 1.8, h: 0, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 9.0, y: 3.83, w: 0, h: 0.21, line: { color: C.mut, width: 1 } });
  s.addShape(p.shapes.LINE, { x: 10.8, y: 3.83, w: 0, h: 0.21, line: { color: C.mut, width: 1 } });
  chip(s, 8.35, 4.04, 1.3, 0.52, "a (TK_ID)", "FFFFFF", "27958C", C.txt, 12, false, true);
  chip(s, 10.15, 4.04, 1.3, 0.52, "2 (TK_INT)", "FFFFFF", "27958C", C.txt, 12, false, true);
  lib.card(s, M, 4.95, 12.13, 1.05, C.accSoft, C.acc);
  s.addText("트리에 없는 것 — t가 무슨 테이블인지, b가 몇 번 열인지, =를 무엇과 비교할지. 이름뿐인 트리가 6주에서 번호를 얻는다. 함수 호출 hello('world')도 똑같이 TK_FUNCTION Expr 노드로 여기서 태어난다(19장).", { x: M + 0.3, y: 4.95, w: 11.5, h: 1.05, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("5주 Select 트리 재구성: pEList/pSrc/pWhere. parse.y 규칙이 액션에서 노드 생성 — SELECT 목록·FROM·WHERE가 그대로 필드.");
})();

(function () { // 8. 단계 ③ 트리→명령어 (6주 회수)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리 · 단계 3/4", title: "③ 트리 → 명령어 (6주 회수)", type: "T4 구조" });
  s.addText("해석 전(이름) → 해석 후(번호)", { x: M, y: 1.62, w: 5.9, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const pairs = [["a  (TK_ID)", "TK_COLUMN  iTable=2, iColumn=0"], ["b  (TK_ID)", "TK_COLUMN  iTable=2, iColumn=1"], ["2  (TK_INTEGER)", "그대로 — 상수는 즉시 레지스터로"], ["=  (TK_EQ)", "OP_Eq + 레이블(짝으로 2-pass)"]];
  pairs.forEach(function (pr, i) {
    const y = 2.1 + i * 0.78;
    chip(s, M, y, 2.1, 0.6, pr[0], "FFFFFF", "3E9455", C.txt, 11.5, false, true);
    lib.arrowR(s, M + 2.16, y + 0.3, 0.34);
    chip(s, M + 2.58, y, 3.35, 0.6, pr[1], "EAF3EC", "3E9455", "1E293B", 11.5, false, true);
  });
  s.addText("lookupName() — 이름이 죽고 번호가 산다 (resolve.c)", { x: M, y: 5.35, w: 6.0, h: 0.35, fontSize: 12.5, fontFace: MONO, color: C.mut, margin: 0 });
  lib.codeCard(s, { x: 7.15, y: 1.75, w: 5.55, h: 3.35, file: "src/expr.c : a = 2의 코드화", fs: 12, lines: [
    ["case TK_INTEGER:", 0],
    ["  OP_Integer  2, r1     /* 상수 → 레지스터 */", 1],
    ["case TK_COLUMN:", 0],
    ["  OP_Column   2, 0, r2  /* 해석 결과가 p1/p2 */", 1],
    ["case TK_EQ:", 0],
    ["  (좌우 재귀 코드화 후)", 2],
    ["  OP_Eq  r1, r2, lbl    /* 참/거짓 점프 */", 1]
  ], caption: "sqlite3ExprCodeTarget의 큰 switch — 트리의 모든 노드는 명령어 몇 개로 환원된다." });
  s.addText("결과: 3주 EXPLAIN 표의 한 줄 한 줄 — 6주가 발행, 7주가 소비", { x: 7.15, y: 5.5, w: 5.5, h: 0.55, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  s.addNotes("6주 대표 그림(해석 전후 비교 + a=2 코드화) 재구성. 하이라이트 3줄은 ④ 계층색 규칙 준수.");
})();

(function () { // 9. 단계 ④ 명령어→실행 (7주 회수)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리 · 단계 4/4", title: "④ 명령어 → 실행 (7주 회수)", type: "T4 구조" });
  const endY = vflow(s, 1.1, 1.7, 5.4, [
    ["Init", "→ 7 Goto", 0],
    ["Transaction", "⑦Pager 접촉(11주)"],
    ["OpenRead", "커서 = ⑥B-Tree의 문(10주)"],
    ["Integer", "r1 = 2", 0],
    ["SeekRowid", "sqlite3BtreeTableMoveto"],
    ["Column", "레코드 디코드 → r2"],
    ["ResultRow", "pc 보존 후 SQLITE_ROW", 0],
    ["Halt", "자동 커밋"]
  ]);
  s.addShape(p.shapes.LINE, { x: 6.75, y: 1.91, w: 0, h: 0.21, line: { color: C.acc, width: 1.6 } });
  lib.codeCard(s, { x: 7.15, y: 1.75, w: 5.55, h: 3.15, file: "src/vdbe.c : sqlite3VdbeExec()", fs: 12, lines: [
    ["for(;;){", 0],
    ["  pOp = &aOp[pc];", 1],
    ["  switch( pOp->opcode ){", 1],
    ["    case OP_Integer: ...", 0],
    ["    case OP_SeekRowid: ...", 0],
    ["    case OP_ResultRow: ...", 0],
    ["  }  /* 명령어 하나 = case 하나 */", 0],
    ["}", 0]
  ], caption: "커서(OP_SeekRowid)가 아래 계층으로 내려가는 유일한 문이었다." });
  const obs = [["r1", "Integer 후 2"], ["r2", "Column 후 'world'"], ["pc", "ResultRow 후 보존"]];
  obs.forEach(function (o, i) {
    chip(s, 7.15 + i * 1.9, 5.25, 1.75, 0.85, o[0] + "\n" + o[1], C.tint, C.lineC, C.pri, 11.5, true);
  });
  s.addText("4주 시연의 교훈과 같은 구조 — 계층은 각자의 일만 한다. 오늘은 이 그림에 새 case(OP_Function)를 끼운다", { x: M, y: 6.32, w: 12.1, h: 0.38, fontSize: 13, bold: true, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("7주 실행 흐름도(세로+점프 곡선) 재구성판. r1/r2/pc은 7주 gdb 시연에서 직접 봤던 값.");
})();

(function () { // 10. 잊었나 확인 3문제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리", title: "잊었나 확인 3문제 — 정답은 다음 장", type: "T2 개념" });
  const qs = [["Q1", "`a = 2`가 opcode 몇 개로 코드화되는가?", "6주 — 해석과 발행"],
              ["Q2", "`b`의 iColumn은 몇 번인가? (t(a INTEGER PRIMARY KEY, b TEXT))", "6주 — lookupName"],
              ["Q3", "ResultRow 실행 직후 vm은 어디서 멈추는가?", "7주 — pc 보존"]];
  qs.forEach(function (q, i) {
    const y = 2.0 + i * 1.4;
    lib.card(s, M, y, 12.13, 1.2, C.tint2, C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 1.0, h: 1.2, fontSize: 26, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.4, y: y + 0.14, w: 8.6, h: 0.55, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.4, y: y + 0.72, w: 8.6, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("30초씩 묻고 넘어간다 — 중간고사 기출 스타일 그대로", { x: M, y: 6.35, w: 12.1, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, align: "center", margin: 0 });
})();

(function () { // 11. 정답 + 중간고사 범위
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "중간 정리", title: "정답 — 그리고 중간고사 범위", type: "T2 개념" });
  const ans = [["Q1", "3개", "OP_Integer(2→r1) + OP_Column(b→r2) + OP_Eq(점프) — 8장 오른쪽과 동일"],
               ["Q2", "1번", "a가 INTEGER PRIMARY KEY=rowid(iColumn=0은 rowid), b는 그다음 열 = 1"],
               ["Q3", "pc 유지 + step 복귀", "sqlite3_step가 SQLITE_ROW 반환 — 다음 step은 같은 pc에서 재개"]];
  ans.forEach(function (a, i) {
    const y = 1.9 + i * 1.02;
    lib.card(s, M, y, 12.13, 0.88, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(a[0], { x: M + 0.28, y: y, w: 0.8, h: 0.88, fontSize: 18, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(a[1], { x: M + 1.15, y: y, w: 2.9, h: 0.88, fontSize: 16, bold: true, fontFace: KR, color: i === 1 ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    s.addText(a[2], { x: M + 4.2, y: y, w: 7.7, h: 0.88, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.1, margin: 0 });
  });
  lib.card(s, M, 5.15, 12.13, 1.35, C.ink, C.ink);
  s.addText("중간고사 범위 — 1~7주 전체 + 오늘의 함수 호출 경로", { x: M + 0.35, y: 5.32, w: 11.4, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("기출 스타일: ① 경로 추적 (\"이 SQL이 어느 함수들을 지나는가\") ② EXPLAIN 표 읽기 ③ 확장점 설명 (오늘 배우는 것)", { x: M + 0.35, y: 5.78, w: 11.4, h: 0.55, fontSize: 13, fontFace: KR, color: C.codeTx, margin: 0 });
  s.addNotes("Q2 보충: 3.54.1에서 INTEGER PRIMARY KEY 열은 iColumn=-1이 아니라 0? — 실제 규약은 rowid 참조가 TK_ rowid 특별값. 시험에서는 'b는 0-based 두 번째 열 = iColumn 1'로 답하게 됨. 수업 중 6주 슬라이드와 용어 통일.");
})();

// ============================================================ 함수 등록부·absFunc (12~18)
(function () { // 12. 확장점이란
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장", title: "확장점이란 — 계층을 안 뚫고 끼어드는 자리", type: "T2 개념" });
  s.addText("새 기능을 넣는데 기존 계층들은 그 사실을 모른다", { x: M, y: 1.7, w: 11.5, h: 0.5, fontSize: 21, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const kinds = [["① 등록 테이블", "새 항목은 데이터 한 줄", "오늘 — func.c의 aBuiltinFunc[]", "SELECT hello('world')"],
                 ["② 함수 포인터", "행동을 값으로", "12주 VFS · 13주 vtab", "pMethods->xRead()"],
                 ["③ 생성기", "반복은 기계에게", "4주 keywordhash · 5주 lemon", "★keywordhash.h"]];
  kinds.forEach(function (k, i) {
    const x = M + i * 4.15, w = 3.95;
    lib.card(s, x, 2.5, w, 2.75, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(k[0], { x: x + 0.25, y: 2.75, w: w - 0.5, h: 0.42, fontSize: 16, bold: true, fontFace: KR, color: i === 0 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(k[1], { x: x + 0.25, y: 3.25, w: w - 0.5, h: 0.4, fontSize: 13, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(k[2], { x: x + 0.25, y: 3.7, w: w - 0.5, h: 0.65, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
    s.addText(k[3], { x: x + 0.25, y: 4.5, w: w - 0.5, h: 0.4, fontSize: 12, fontFace: MONO, color: i === 0 ? "9A5B08" : C.pri, margin: 0 });
  });
  lib.noteChip(s, M, 5.65, 12.13, "15주의 3대 주제 예고 — 세 확장점의 공통점은 \"계층 무결성 유지\". 오늘 그 첫째를 직접 만진다.");
  s.addNotes("확장점 3종 = 15주 종합의 중심. 오늘 ①번. ②는 12주(vfs shim), 13주(vtab). ③은 4·5주가 이미 했다.");
})();

(function () { // 13. 내장 함수 테이블
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 자료구조", title: "내장 함수 등록부 — 함수 목록이 데이터다", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 4.6, file: "src/func.c : sqlite3RegisterBuiltinFunctions()", fs: 12.5, lines: [
    ["void sqlite3RegisterBuiltinFunctions(void){", 0],
    ["  /*", 2],
    ["  ** The following array holds FuncDef structures for all of the", 2],
    ["  ** functions defined in this file.", 2],
    ["  */", 2],
    ["  static FuncDef aBuiltinFunc[] = {", 0],
    ["    FUNCTION(ltrim,              1, 1, 0, trimFunc         ),", 0],
    ["    FUNCTION(min,               -3, 0, 1, minmaxFunc       ),", 0],
    ["    FUNCTION(max,               -3, 1, 1, minmaxFunc       ),", 0],
    ["    FUNCTION(abs,                1, 0, 0, absFunc          ),", 1],
    ["    FUNCTION(round,              1, 0, 0, roundFunc        ),", 0],
    ["    ...", 2],
    ["  };", 0],
    ["  sqlite3InsertBuiltinFuncs(aBuiltinFunc, ArraySize(aBuiltinFunc));", 1],
    ["}", 0]
  ], caption: "3.54.1: 등록 행 118개(기본 빌드 갈래) — 이름·인자수·플래그·구현 포인터가 한 줄. 중간 행 생략." });
  lib.bullets(s, [
    "한 줄 = 함수 하나: 이름, 인자 수, 플래그, 구현 함수 포인터",
    "배열은 sqlite3_initialize() 시점(main.c:284)에 전역 해시로 — 이후 읽기 전용",
    "\"가장 자주 쓰는 함수를 마지막에\" — 원본 주석의 배열 설계 의도"
  ], 8.45, 1.9, 4.3, 2.9, { fs: 13.5 });
  chip(s, 8.45, 5.0, 4.25, 0.85, "abs( -3 ) → 3\n이 줄 하나가 전부다", C.accSoft, C.acc, "7A4A05", 12.5, true);
  s.addNotes("버전 노트: 함수명·행 구성 3.54.1 grep 검증. 등록 배열 이름은 aBuiltinFunc[]이며 sqlite3RegisterBuiltinFunctions() 내부의 static 배열(3.54.1 구조).");
})();

(function () { // 14. FUNCTION 매크로 — 실제 체계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 자료구조", title: "FUNCTION() 매크로 — 3.54.1의 실제 체계", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 2.5, file: "src/sqliteInt.h : FUNCTION 매크로 정의", fs: 12, lines: [
    ["#define FUNCTION(zName, nArg, iArg, bNC, xFunc) \\", 0],
    ["  {nArg, SQLITE_FUNC_BUILTIN|\\", 0],
    ["   SQLITE_FUNC_CONSTANT|SQLITE_UTF8|(bNC*SQLITE_FUNC_NEEDCOLL), \\", 0],
    ["   SQLITE_INT_TO_PTR(iArg), 0, xFunc, 0, 0, 0, #zName, {0} }", 1]
  ], caption: "매크로 정의는 func.c가 아니라 sqliteInt.h(2169~2222)에 있다 — FuncDef 초기화 목록을 만든다." });
  const fam = [["FUNCTION", "일반 스칼라 함수 (abs, round, upper ...)"],
               ["VFUNCTION", "비결정적 — random(), changes() 등"],
               ["SFUNCTION", "직접 호출 전용 — load_extension()"],
               ["DFUNCTION", "결과가 수시로 변함 — sqlite_version()"],
               ["INLINE_FUNC", "트리에서 바로 처리 — coalesce, likely"],
               ["LIKEFUNC", "LIKE/GLOB 전용 — likeFunc 고정"],
               ["WAGGREGATE", "집계+윈도우 — sum, count (5인자)"]];
  fam.forEach(function (f, i) {
    // 칩 스택 압축(1.72~5.68) — 노트 스트립·볼드 라인과 0.15인치씩 분리
    const y = 1.72 + i * 0.58;
    chip(s, 8.45, y, 1.95, 0.48, f[0], i === 0 ? "3E9455" : C.tint, i === 0 ? "3E9455" : C.lineC, i === 0 ? "FFFFFF" : C.pri, 11.5, true, true);
    s.addText(f[1], { x: 10.5, y: y, w: 2.25, h: 0.48, fontSize: 10.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.noteChip(s, M, 5.83, 12.13, "1주 계획은 단일 FUNCTION()으로 가정 — 실제 3.54.1은 용도별 8종 이상 계열. 발췌·패치는 실제 형태 기준(버전 노트 56장).");
  s.addText("xFunc 자리가 곧 FuncDef.xSFunc 필드 — 하이라이트 줄. 인자 5개: 이름 · 인자수 · iArg · NEEDCOLL 여부 · 구현 포인터", { x: M, y: 6.4, w: 12.1, h: 0.55, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  s.addNotes("버전 노트: grep -n \"FUNCTION(\" src/func.c 결과 FUNCTION/VFUNCTION/SFUNCTION/DFUNCTION/INLINE_FUNC/TEST_FUNC/LIKEFUNC/WAGGREGATE/PURE_DATE/MFUNCTION/JFUNCTION 전부 확인. 계획서 8주 제작 메모의 예상(매크로 정리 있음)이 맞았음.");
})();

(function () { // 15. struct FuncDef
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 자료구조", title: "struct FuncDef — 함수가 아니라 데이터", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.75, h: 4.3, file: "src/sqliteInt.h : struct FuncDef", fs: 12, lines: [
    ["struct FuncDef {", 0],
    ["  i16 nArg;            /* Number of arguments.  -1 means unlimited */", 0],
    ["  u32 funcFlags;       /* Some combination of SQLITE_FUNC_* */", 0],
    ["  void *pUserData;     /* User data parameter */", 0],
    ["  FuncDef *pNext;      /* Next function with same name */", 1],
    ["  void (*xSFunc)(sqlite3_context*,int,sqlite3_value**);", 1],
    ["  void (*xFinalize)(sqlite3_context*);   /* Agg finalizer */", 0],
    ["  const char *zName;   /* SQL name of the function. */", 1],
    ["  union {", 0],
    ["    FuncDef *pHash;  /* Next with a different name but the same hash */", 0],
    ["  } u;", 0],
    ["};", 0]
  ], caption: "xValue·xInverse(윈도우용) 필드 생략 — 28장 참조. 주석은 원문 그대로." });
  const chains = [["u.pHash", "이름 해시 체인 — 다른 이름, 같은 버킷", "sqlite3BuiltinFunctions.a[h]"],
                  ["pNext", "같은 이름, 다른 인자 수 — ltrim(1)↔ltrim(2)", "같은 zName끼리 연결"],
                  ["xSFunc", "구현 함수 포인터 — 스칼라면 그대로, 집계면 xStep 역할", "vdbe.c가 부른다"]];
  chains.forEach(function (cd, i) {
    const y = 1.9 + i * 1.42;
    lib.card(s, 8.6, y, 4.1, 1.25, C.tint2, C.lineC);
    s.addText(cd[0], { x: 8.85, y: y + 0.12, w: 3.6, h: 0.35, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(cd[1], { x: 8.85, y: y + 0.48, w: 3.65, h: 0.45, fontSize: 11.5, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(cd[2], { x: 8.85, y: y + 0.92, w: 3.65, h: 0.28, fontSize: 10, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addNotes("해시 두 겹: u.pHash(이름 해시 버킷 체인) + pNext(동일 이름·다른 인자 수). 등록은 sqlite3InsertBuiltinFuncs(callback.c)가 체인을 만든다.");
})();

(function () { // 16. absFunc 전반
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 대표 함수", title: "absFunc() 전반 — 인자 타입별 switch", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.75, h: 4.8, file: "src/func.c : absFunc()", fs: 11.5, lines: [
    ["/* Implementation of the abs() function. */", 2],
    ["static void absFunc(", 0],
    ["  sqlite3_context *context, int argc, sqlite3_value **argv){", 0],
    ["  assert( argc==1 );", 0],
    ["  UNUSED_PARAMETER(argc);", 0],
    ["  switch( sqlite3_value_type(argv[0]) ){", 1],
    ["    case SQLITE_INTEGER: {", 0],
    ["      i64 iVal = sqlite3_value_int64(argv[0]);", 0],
    ["      if( iVal<0 ){", 0],
    ["        if( iVal==SMALLEST_INT64 ){", 0],
    ["          sqlite3_result_error(context, \"integer overflow\", -1);", 1],
    ["          return;", 0],
    ["        }", 0],
    ["        iVal = -iVal;", 0],
    ["      }", 0],
    ["      sqlite3_result_int64(context, iVal);", 1],
    ["      break;", 0]
  ], caption: "먼저 묻고(value_type) 그에 맞게 읽는다(value_int64) — SQL의 동적 타입이 C에서 이렇게 보인다." });
  lib.bullets(s, [
    "시그니처가 곧 계약 — 모든 스칼라 함수가 이 3인자형",
    "SMALLEST_INT64(-2^63)는 절대값이 없다 — 오버플로 에러",
    "오류도 result API로 반환: result_error"
  ], 8.6, 1.95, 4.1, 2.6, { fs: 13.5 });
  chip(s, 8.6, 4.75, 4.1, 0.95, "abs(-3) → 3\nabs(-9223372036854775808) → 오류", C.tint, C.lineC, C.pri, 12, true, true);
  s.addNotes("발췌 func.c:198~ (3.54.1). assert(argc==1)은 등록부의 nArg=1과 짝 — 등록이 틀리면 여기서 잡힌다.");
})();

(function () { // 17. absFunc 후반
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 대표 함수", title: "absFunc() 후반 — 결과 돌려주기 3종", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.75, h: 4.1, file: "src/func.c : absFunc() — 계속", fs: 12.5, lines: [
    ["    case SQLITE_NULL: {", 0],
    ["      /* IMP: R-37434-19929 Abs(X) returns NULL if X is NULL. */", 2],
    ["      sqlite3_result_null(context);", 1],
    ["      break;", 0],
    ["    }", 0],
    ["    default: {", 0],
    ["      /* ... 문자열/블롭은 0.0으로 (R-01992-00519, 주석 축약) */", 2],
    ["      double rVal = sqlite3_value_double(argv[0]);", 0],
    ["      if( rVal<0 ) rVal = -rVal;", 0],
    ["      sqlite3_result_double(context, rVal);", 1],
    ["      break;", 0],
    ["    }", 0],
    ["  }", 0],
    ["}", 0]
  ], caption: "결과 반환이 3갈래 — NULL 그대로 / 정수 / 실수. 주석 일부 축약(원문은 5줄)." });
  const res = [["sqlite3_result_int64", "정수 결과 — aMem 셀에 쓴다"],
               ["sqlite3_result_null", "NULL 결과"],
               ["sqlite3_result_double", "실수 결과"],
               ["sqlite3_result_error", "에러 — 실행 중단 경로로"]];
  res.forEach(function (r, i) {
    const y = 1.9 + i * 0.92;
    chip(s, 8.6, y, 4.1, 0.75, r[0], i === 3 ? C.accSoft : C.tint, i === 3 ? C.acc : C.lineC, i === 3 ? "7A4A05" : C.pri, 12, true, true);
    s.addText(r[1], { x: 8.7, y: y + 0.44, w: 3.9, h: 0.28, fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("3.54.1 실측: SELECT abs('-3.5') → 3.5 · abs('abc') → 0.0 — default 갈래가 설명해 준다", { x: M, y: 6.37, w: 12.1, h: 0.38, fontSize: 13, bold: true, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("실측 확인: ./sqlite3 :memory: \"SELECT abs(-3), abs('-3.5'), abs('abc');\" → 3|3.5|0.0. 시연에서도 보여줄 것.");
})();

(function () { // 18. result_* API의 의미
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 개념", title: "함수는 return이 아니라 result다", type: "T2 개념" });
  s.addText("구현 함수는 값을 반환하지 않는다 (void) —\n산출 레지스터 Mem 셀에 직접 쓴다", { x: M, y: 1.8, w: 9.5, h: 1.35, fontSize: 26, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  // 그림: xSFunc → context.pOut(aMem r2)
  chip(s, 1.5, 3.6, 3.3, 0.9, "absFunc(ctx, 1, argv)", "3E9455", "3E9455", "FFFFFF", 12.5, true, true);
  lib.arrowR(s, 4.9, 4.05, 0.9);
  chip(s, 5.95, 3.6, 3.0, 0.9, "ctx->pOut", C.tint, C.lineC, C.pri, 13, true, true);
  lib.arrowR(s, 9.05, 4.05, 0.9);
  chip(s, 10.1, 3.6, 2.5, 0.9, "aMem[r2]\nEXPLAIN의 p3", "83963F", "83963F", "FFFFFF", 12, true, true);
  lib.bullets(s, [
    "7주 회수: EXPLAIN의 r[2]=func(r[3]) — p3 레지스터가 곧 result의 도착지",
    "context(argc)는 호출 정보를 담은 그릇 — 함수 자신은 상태 없이 순수하게 (62장 심화)",
    "이 계약 하나로 내장 함수·사용자 함수·확장(.so)이 전부 같은 방식으로 동작"
  ], M, 5.0, 11.6, 1.7, { fs: 14.5 });
  s.addNotes("핵심 연결: 7주 p4/aMem 지식과 result API가 만나는 지점. p3가 결과 레지스터.");
})();

// ============================================================ T5 호출 경로 4단계 (19~24)
(function () { // 19. 호출 경로 ① 파서
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 호출 경로 1/4", title: "① 파서 — hello('x')가 TK_FUNCTION이 되는 순간", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 4",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3Parser()", "★parse.c"], ["yy_reduce()", "★parse.c"], ["sqlite3ExprFunction()", "expr.c", "cur"]],
    file: "src/parse.y : 함수 호출 규칙 → src/expr.c : sqlite3ExprFunction()",
    lines: [
      ["/* src/parse.y — 함수 호출 규칙 (3.54.1은 비단말이 idj) */", 2],
      ["expr(A) ::= idj(X) LP distinct(D) exprlist(Y) RP. {", 0],
      ["  A = sqlite3ExprFunction(pParse, Y, &X, D);", 1],
      ["}", 0],
      ["", 0],
      ["/* src/expr.c : sqlite3ExprFunction() */", 2],
      ["  pNew = sqlite3ExprAlloc(db, TK_FUNCTION, pToken, 1);", 1],
      ["  pNew->x.pList = pList;   /* 인자 목록 붙이기 */", 0]
    ],
    caption: "식별자 + ( ... ) 조합이면 무조건 함수 노드 — 새 함수를 추가해도 파서는 고칠 필요가 없는 이유."
  });
  s.addNotes("버전 노트: 3.54.1 parse.y의 비단말은 idj(구버전 id). 트리엔 이름만字符串 zToken으로 저장 — 존재 검사는 다음 단계.");
})();

(function () { // 20. 호출 경로 ② 해석
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 호출 경로 2/4", title: "② 해석 — 해시에서 FuncDef를 찾는다", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 4",
    stack: [["sqlite3Prepare()", "prepare.c"], ["sqlite3ResolveExprNames()", "resolve.c"], ["resolveExprStep()", "resolve.c", "cur"], ["sqlite3FindFunction()", "callback.c"]],
    file: "src/resolve.c : resolveExprStep() — case TK_FUNCTION",
    lines: [
      ["  case TK_FUNCTION: {", 0],
      ["    ...", 2],
      ["    pDef = sqlite3FindFunction(pParse->db, zId, n, enc, 0);", 1],
      ["    if( pDef==0 ){", 0],
      ["      pDef = sqlite3FindFunction(pParse->db, zId, -2, enc, 0);", 1],
      ["      if( pDef==0 ){", 0],
      ["        no_such_func = 1;", 0],
      ["      }else{", 0],
      ["        wrong_num_args = 1;", 0],
      ["      }", 0],
      ["    }", 0]
    ],
    caption: "n(인자 수)으로 먼저 검색 → 실패 시 -2(아무 개수)로 재시도. 이 갈래가 시연 ②의 에러 출처."
  });
  s.addNotes("sqlite3FindFunction 본체는 callback.c:403 — 사용자 함수 해시(db->aFunc) 먼저, 없으면 내장 해시(sqlite3BuiltinFunctions). matchQuality 채점은 37장.");
})();

(function () { // 21. 호출 경로 ③ 코드화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 호출 경로 3/4", title: "③ 코드화 — OP_Function 발행, p4에 FuncDef", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 4",
    stack: [["sqlite3Select()", "select.c"], ["sqlite3ExprCodeTarget()", "expr.c", "cur"], ["sqlite3VdbeAddFunctionCall()", "vdbeaux.c"], ["sqlite3VdbeAddOp4()", "vdbeaux.c"]],
    file: "src/expr.c → src/vdbeaux.c : OP_Function 발행",
    lines: [
      ["/* expr.c : case TK_FUNCTION — 인자를 레지스터에 올린 뒤 */", 2],
      ["  sqlite3VdbeAddFunctionCall(pParse, constMask, r1, target,", 0],
      ["                             nFarg, pDef, pExpr->op2);", 0],
      ["", 0],
      ["/* vdbeaux.c : sqlite3VdbeAddFunctionCall() */", 2],
      ["  pCtx->pFunc = (FuncDef*)pFunc;", 1],
      ["  addr = sqlite3VdbeAddOp4(v, eCallCtx ? OP_PureFunc : OP_Function,", 1],
      ["                           p1, p2, p3, (char*)pCtx, P4_FUNCCTX);", 0]
    ],
    caption: "7주 p4 union의 실제 주인공 — P4_FUNCCTX: FuncDef 포인터를 실은 sqlite3_context가 p4로 올라간다."
  });
  s.addNotes("OP_Function vs OP_PureFunc 갈래: eCallCtx(호출 문맥)가 있으면 PureFunc — 인덱스/체크조건 등 결정적 문맥. 31장 심화.");
})();

(function () { // 22. 호출 경로 ④ 실행
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 호출 경로 4/4", title: "④ 실행 — xSFunc 호출, 한 줄로 끝", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 4",
    stack: [["sqlite3_step()", "vdbeapi.c"], ["sqlite3VdbeExec()", "vdbe.c", "cur"], ["case OP_Function", "vdbe.c"], ["absFunc() 등", "func.c"]],
    file: "src/vdbe.c : sqlite3VdbeExec() — case OP_Function",
    lines: [
      ["case OP_PureFunc:              /* group */", 0],
      ["case OP_Function: {            /* group */", 0],
      ["  ...", 2],
      ["  assert( pOp->p4type==P4_FUNCCTX );", 1],
      ["  pCtx = pOp->p4.pCtx;", 0],
      ["  ...", 2],
      ["  MemSetTypeFlag(pOut, MEM_Null);", 0],
      ["  (*pCtx->pFunc->xSFunc)(pCtx, pCtx->argc, pCtx->argv);", 1],
      ["  if( pCtx->isError ){", 0],
      ["    sqlite3VdbeError(p, \"%s\", sqlite3_value_text(pOut));", 0],
      ["    rc = pCtx->isError;", 0]
    ],
    caption: "3.54.1 확인: 별도 헬퍼로 분리되지 않고 case 안에 인라인 — 함수 포인터 호출 단 한 줄이 4계층 여행의 끝."
  });
  s.addNotes("버전 노트: grep \"case OP_Function\" src/vdbe.c → 9027~9028행, 인라인 유지 확인(7주 제작 메모의 '헬퍼 분리 가능성' 미발생). isError는 result_error가 세운 플래그(16장 연결).");
})();

(function () { // 23. 함수 호출 관통 경로 다이어그램
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 종합", title: "함수 호출은 ②→⑤를 가로지른다", type: "T4 구조" });
  const bars = [
    [1, "tokenize.c — 식별자+ 괄호 토큰", "① TK_FUNCTION Expr"],
    [2, "parse.y → expr.c — 트리 노드 생성", ""],
    [3, "resolve.c → callback.c — FuncDef 탐색", "② sqlite3FindFunction()"],
    [4, "expr.c → vdbeaux.c — OP_Function 발행", "③ p4 = P4_FUNCCTX"],
    [5, "vdbe.c — case OP_Function", "④ xSFunc() 호출"]
  ];
  const y0 = 1.95, bh = 0.78, gp = 0.44;
  s.addShape(p.shapes.LINE, { x: 7.12, y: y0 + bh / 2, w: 0, h: 4 * (bh + gp) - gp, line: { color: C.acc, width: 2.6, endArrowType: "triangle" } });
  const st = [["①", "파서", "TK_FUNCTION Expr 노드", "parse.y · expr.c"],
              ["②", "해석", "sqlite3FindFunction → FuncDef", "resolve.c · callback.c"],
              ["③", "코드화", "OP_Function / OP_PureFunc", "expr.c · vdbeaux.c"],
              ["④", "실행", "pCtx->pFunc->xSFunc(...)", "vdbe.c · func.c"]];
  bars.forEach(function (b, i) {
    // 계층 바는 ②~⑤ 4개 (idx 1..4)
  });
  const layerIdx = [1, 2, 3, 4];
  layerIdx.forEach(function (li, i) {
    const y = y0 + i * (bh + gp);
    layerBar(s, 0.9, y, 5.9, bh, li, lib.LAYERS[li][1].split(" ")[0], null);
    const stn = st[i];
    s.addShape(p.shapes.LINE, { x: 6.8, y: y + bh / 2, w: 0.3, h: 0, line: { color: C.acc, width: 1.4 } });
    lib.card(s, 7.35, y, 5.35, bh, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(stn[0] + " " + stn[1], { x: 7.55, y: y + 0.08, w: 1.55, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: i === 3 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(stn[2], { x: 9.05, y: y + 0.08, w: 3.55, h: 0.34, fontSize: 11.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(stn[3], { x: 9.05, y: y + 0.44, w: 3.55, h: 0.28, fontSize: 10, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("SELECT hello('world');", { x: 0.9, y: 6.54, w: 4.2, h: 0.35, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("각주: 파일·함수명은 3.54.1 기준 — 이 그림은 15주 종합에서 재사용된다", { x: 5.2, y: 6.55, w: 7.5, h: 0.32, fontSize: 11.5, fontFace: KR, color: C.mut, align: "right", margin: 0 });
  s.addNotes("8주 신규 그림(부록1 재사용표: 15주 재사용). 계층 4개를 세로로 관통하는 앰버 화살표가 이 덱의 시각 자산.");
})();

(function () { // 24. 4개 계층 재방문 완료
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 종합", title: "4개 계층 재방문 완료 — 확장점은 계층 전체를 관통", type: "T2 개념" });
  const cells = [["② 파서", "이름을 트리에", "TK_FUNCTION", "고친 것: 없음"],
                 ["③ 해석", "이름 → FuncDef", "sqlite3FindFunction", "고친 것: 없음"],
                 ["④ 코드화", "트리 → OP_Function", "p4 = P4_FUNCCTX", "고친 것: 없음"],
                 ["⑤ 실행", "xSFunc 호출", "case OP_Function", "고친 것: 없음"]];
  cells.forEach(function (cd, i) {
    const x = M + i * 3.08, w = 2.9;
    lib.card(s, x, 2.0, w, 2.9, C.tint2, C.lineC);
    s.addText(cd[0], { x: x + 0.2, y: 2.22, w: w - 0.4, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(cd[1], { x: x + 0.2, y: 2.7, w: w - 0.4, h: 0.4, fontSize: 12, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(cd[2], { x: x + 0.2, y: 3.2, w: w - 0.4, h: 0.65, fontSize: 11.5, fontFace: MONO, color: "9A5B08", lineSpacingMultiple: 1.1, margin: 0 });
    chip(s, x + 0.2, 4.15, w - 0.4, 0.5, cd[3], "EAF3EC", C.ok, "1E293B", 11.5, true);
  });
  s.addText("새 함수 hello()는 이 네 계층 어디도 고치지 않는다 — 데이터(등록 행)만 추가했다", { x: M, y: 5.3, w: 12.1, h: 0.45, fontSize: 17, bold: true, fontFace: KR, color: C.txt, align: "center", margin: 0 });
  s.addText("이것이 \"확장점 = 계층 무결성 유지\"의 뜻 — 15주의 3대 확장점이 전부 이 구조", { x: M, y: 5.85, w: 12.1, h: 0.4, fontSize: 13.5, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("23장 그림의 결론을 언어로. 초록 칩 4개가 시연 3호의 클라이맥스(49장 git diff --stat)와 대응.");
})();

// ============================================================ 사용자 함수·개념 (25~29)
(function () { // 25. sqlite3_create_function_v2
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 공개 API", title: "같은 해시에 등록되는 사용자 함수", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.4, h: 3.3, file: "sqlite3.h : sqlite3_create_function_v2()", fs: 12.5, lines: [
    ["SQLITE_API int sqlite3_create_function_v2(", 0],
    ["  sqlite3 *db,", 0],
    ["  const char *zFunctionName,", 0],
    ["  int nArg,", 0],
    ["  int eTextRep,", 0],
    ["  void *pApp,", 0],
    ["  void (*xFunc)(sqlite3_context*,int,sqlite3_value**),", 1],
    ["  void (*xStep)(sqlite3_context*,int,sqlite3_value**),", 0],
    ["  void (*xFinal)(sqlite3_context*),", 0],
    ["  void(*xDestroy)(void*)", 0],
    [");", 0]
  ], caption: "xStep/xFinal을 주면 집계 함수 — 시그니처가 FuncDef.xSFunc/xFinalize와 1:1." });
  lib.bullets(s, [
    "애플리케이션 함수가 db->aFunc 해시에 FuncDef로 등록된다",
    "sqlite3FindFunction은 사용자 해시를 먼저 본다(20장)",
    "sqlite3.h 자체는 빌드 시 ★생성 — src/sqlite.h.in + VERSION"
  ], 8.25, 1.95, 4.45, 2.6, { fs: 13.5 });
  lib.noteChip(s, M, 5.35, 12.13, "선언 하나가 15주의 절반을 요약한다 — 행동을 값(함수 포인터)으로 등록하는 SQLite의 방식.");
  s.addNotes("선언 위치: 생성된 sqlite3.h 5,851행 (원본 src/sqlite.h.in). v2의 차이는 xDestroy(소멸자) — 42장 예비에서 v1/v2/16 비교.");
})();

(function () { // 26. 내장과 사용자 함수의 동등성
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 개념", title: "내장 함수와 사용자 함수는 같은 구조다", type: "T2 개념" });
  chip(s, 1.0, 2.1, 4.6, 1.0, "func.c : aBuiltinFunc[]\n(내장 — 정적 초기화)", "3E9455", "3E9455", "FFFFFF", 13, true);
  chip(s, 1.0, 3.9, 4.6, 1.0, "sqlite3_create_function_v2()\n(사용자 — 런타임 등록)", "33527A", "33527A", "FFFFFF", 13, true);
  lib.arrowR(s, 5.7, 2.6, 1.0);
  lib.arrowR(s, 5.7, 4.4, 1.0);
  chip(s, 6.85, 2.9, 4.3, 1.5, "FuncDef 해시\n(같은 구조 · 같은 탐색)", C.accSoft, C.acc, "7A4A05", 14, true);
  lib.arrowR(s, 11.25, 3.65, 0.75);
  chip(s, 12.05, 3.25, 0.95, 0.8, "SQL", C.ink, C.ink, "FFFFFF", 13, true);
  lib.bullets(s, [
    "내장은 빌드 시점의 static 배열, 사용자는 prepare 전의 API 호출 — 차이는 등록 시점뿐",
    "해석·코드화·실행 경로는 완전히 동일 — 19~22장 경로가 둘 다에 그대로 적용",
    "시연 3호(func.c 등록)와 C API 등록 중 어느 쪽이든 \"확장\"이다"
  ], M, 5.3, 12.1, 1.4, { fs: 14 });
  s.addNotes("설계의 일관성: 13장(내장 등록)과 25장(C API)이 같은 FuncDef로 수렴. 15주 load_extension 비교(57장)로 이어짐.");
})();

(function () { // 27. 집계 함수 개념
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 변형", title: "집계 함수 — xStep × n → xFinal 1", type: "T2 개념" });
  const rows = [["SELECT sum(b) FROM t;", "sumStep(행1) → sumStep(행2) → ... → sumFinalize()"]];
  s.addText("SELECT sum(b) FROM t;", { x: M, y: 1.85, w: 7.0, h: 0.5, fontSize: 19, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  const steps = [["sumStep", "r=1"], ["sumStep", "r=2"], ["sumStep", "r=n…"], ["sumFinalize", "결과 1개"]];
  steps.forEach(function (st, i) {
    // 4박스가 코드카드(x 7.7) 왼쪽에 끝나도록 압축 — 마지막 박스 6.00~7.64
    const x = M + i * 1.8;
    chip(s, x, 2.7, 1.64, 0.95, st[0] + "\n" + st[1], i === 3 ? C.accSoft : C.tint, i === 3 ? C.acc : C.lineC, i === 3 ? "7A4A05" : C.pri, 12.5, true, true);
    if (i < 3) lib.arrowR(s, x + 1.66, 3.17, 0.13);
  });
  lib.codeCard(s, { x: 7.7, y: 2.0, w: 5.0, h: 2.4, file: "src/func.c : 등록 행 (3.54.1)", fs: 11.5, lines: [
    ["WAGGREGATE(sum,   1,0,0, sumStep,", 0],
    ["    sumFinalize, sumFinalize, sumInverse, 0),", 0],
    ["WAGGREGATE(total, 1,0,0, sumStep,", 0],
    ["    totalFinalize, totalFinalize, sumInverse, 0),", 0],
    ["WAGGREGATE(avg,   1,0,0, sumStep,", 0],
    ["    avgFinalize, avgFinalize, sumInverse, 0),", 0]
  ], caption: "xStep·xFinal·xValue·xInverse 4포인터 — xFunc와 같은 자리." });
  lib.bullets(s, [
    "FuncDef 하나가 집계 여부를 스스로 말한다 — xFinalize!=0이면 집계(resolve.c 20장)",
    "상태는 함수가 아니라 context가 보관 (pMem — 62장 심화)",
    "윈도우 함수는 여기에 xValue/xInverse만 더한 것 (다음 장)"
  ], M, 4.15, 6.9, 2.1, { fs: 13.5 });
  s.addNotes("발췌 없이 개념만 — 계획서 지시. 등록 행만 실제 3.54.1 grep 결과로 제시.");
})();

(function () { // 28. 윈도우 함수 개념
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 변형", title: "윈도우 함수 — 이름만 (15주 읽을거리)", type: "T2 개념" });
  s.addText("sum() OVER (ORDER BY a)", { x: M, y: 1.9, w: 8.5, h: 0.55, fontSize: 22, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "집계 + \"프레임\" — 행 그룹이 아니라 창(window)을 움직이며 계산",
    "WAGGREGATE의 xValue(중간값 관찰)·xInverse(되돌리기)가 윈도우용 확장",
    "내부적으로 코루틴 + OP_Yield 구조 — 7주 OP_Subroutine의 사촌 (이름만)",
    "등록은 sqlite3WindowFunctions() — row_number, rank, dense_rank ..."
  ], M, 2.8, 11.5, 2.4, { fs: 15 });
  lib.noteChip(s, M, 5.5, 12.13, "오늘 다루지 않는다 — 자세한 것은 src/window.c (15주 읽을거리 목록).");
  s.addNotes("이름만 언급하고 넘어가는 것이 계획서 지시. window.c는 15주 '안 다룬 파일' 목록에 등재.");
})();

(function () { // 29. 인자 개수 검사
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "첫 확장 · 변형", title: "인자 개수 검사 — 에러는 어디서 나나", type: "T2 개념" });
  const rows = [["-1", "아무 개수 (0개 이상)", "printf, replace, quote", "FUNCTION"],
                ["-2", "탐색 전용 센티널 — 등록에 안 씀", "FindFunction의 재시도 호출", "callback.c"],
                ["-3", "1개 이상 (내장 전용)", "min, max, coalesce", "INLINE_FUNC"],
                ["-4", "2개 이상 (내장 전용)", "concat, group_concat", "WAGGREGATE"],
                ["1, 2, 3", "정확히 그 개수", "abs(1), ltrim(1)·ltrim(2), like(2)·like(3)", "전 계열"]];
  rows.forEach(function (r, i) {
    const y = 1.9 + i * 0.86;
    lib.card(s, M, y, 12.13, 0.72, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 1.15, h: 0.72, fontSize: 16, bold: true, fontFace: MONO, color: i === 1 ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 1.5, y: y, w: 3.6, h: 0.72, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 5.2, y: y, w: 4.7, h: 0.72, fontSize: 11.5, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 10.0, y: y, w: 1.9, h: 0.72, align: "right", fontSize: 11, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("시연 ② 예고 — SELECT hello(); 는 prepare 단계(②해석)에서 \"wrong number of arguments\"로 거부된다", { x: M, y: 6.35, w: 12.1, h: 0.38, fontSize: 13.5, bold: true, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("nArg 값 사전은 matchQuality 주석(callback.c:299)과 FuncDef.nArg 주석 기준 — 3.54.1 확인. 47장 시연과 직결.");
})();

// ============================================================ 예비·심화 1 (30~42)
(function () { // 30. 심화 — SQLITE_FUNC_* 플래그
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — funcFlags 비트, 함수의 성격서", type: "T2 개념" });
  const fl = [["SQLITE_FUNC_CONSTANT", "결정적 — 같은 인자면 같은 결과. 인덱스식·생성열에 사용 가능", "abs, upper"],
              ["SQLITE_FUNC_BUILTIN", "내장 함수 표시 — 사용자 등록 함수에는 없음", "전 계열"],
              ["SQLITE_FUNC_NEEDCOLL", "문자열 정렬 규칙(collation)이 필요", "min, max"],
              ["SQLITE_FUNC_LIKE", "LIKE 최적화 후보 (34~35장)", "like, glob"],
              ["SQLITE_FUNC_INLINE", "트리 단계에서 바로 치환 — opcode 발행 안 됨", "coalesce, likely"]];
  fl.forEach(function (f, i) {
    const y = 1.85 + i * 0.92;
    lib.card(s, M, y, 12.13, 0.78, C.tint2, C.lineC);
    s.addText(f[0], { x: M + 0.25, y: y, w: 3.6, h: 0.78, fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(f[1], { x: M + 4.0, y: y, w: 5.6, h: 0.78, fontSize: 12, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(f[2], { x: M + 9.75, y: y, w: 2.2, h: 0.78, align: "right", fontSize: 11, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("deterministic(=CONSTANT) 플래그가 3.25+ sqlite3_create_function의 그 플래그와 같은 비트다", { x: M, y: 6.5, w: 12.1, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, align: "center", margin: 0 });
})();

(function () { // 31. 심화 — OP_PureFunc vs OP_Function
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — OP_Function vs OP_PureFunc", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.4, h: 3.7, file: "src/vdbeaux.c : sqlite3VdbeAddFunctionCall()", fs: 12, lines: [
    ["/* Add an OP_Function or OP_PureFunc opcode.", 2],
    ["** eCallCtx ... 0 means a general function call.", 2],
    ["** NC_IsCheck means called by a check constraint,", 2],
    ["** NC_IdxExpr means called as part of an index expression. */", 2],
    ["int sqlite3VdbeAddFunctionCall(", 0],
    ["  ...", 2],
    ["  addr = sqlite3VdbeAddOp4(v, eCallCtx ? OP_PureFunc : OP_Function,", 1],
    ["                           p1, p2, p3, (char*)pCtx, P4_FUNCCTX);", 0],
    ["  sqlite3VdbeChangeP5(v, eCallCtx & NC_SelfRef);", 0]
  ], caption: "호출 문맥이 까다로운 곳(인덱스식·체크조건·생성열)은 PureFunc로 발행 — 비결정 함수면 실행 중 에러." });
  lib.bullets(s, [
    "OP_PureFunc에서 호출된 함수는 스스로 \"결정적임\"을 확인해야 한다",
    "random()을 인덱스식에 쓰면 → 실행 시점에 거부 (vdbeaux.c의 검증)",
    "결정성 검사 3종은 sqlite3ResolveNotValid (resolve.c)"
  ], 8.25, 1.95, 4.45, 2.8, { fs: 13.5 });
  s.addNotes("vdbeaux.c:445 주석 발췌(3.54.1). eCallCtx는 Expr.op2에서 온다(21장 연결).");
})();

(function () { // 32. 심화 — result_* 패밀리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — result_* 패밀리 전체", type: "T2 개념" });
  const res = [["result_int64 / result_int", "정수"], ["result_double", "실수"], ["result_null", "NULL"], ["result_text / result_text64", "문자열 (SQLITE_TRANSIENT/STATIC)"], ["result_blob", "블롭"], ["result_value", "sqlite3_value 통째로"], ["result_error / result_error_code", "에러 (17장 result_error와 동일 경로)"], ["result_subtype", "하위형 표시 (JSON 등)"], ["result_zeroblob64", "0 블롭"]];
  res.forEach(function (r, i) {
    const col = i % 2, row = Math.floor(i / 2);
    const x = M + col * 6.2, y = 1.9 + row * 0.92;
    lib.card(s, x, y, 5.95, 0.78, C.tint2, C.lineC);
    s.addText(r[0], { x: x + 0.22, y: y + 0.06, w: 5.5, h: 0.38, fontSize: 12, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: x + 0.22, y: y + 0.42, w: 5.5, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("전부 sqlite3.h에 공개 — 사용자 함수가 내장 함수와 같은 도구를 쓴다는 증거", { x: M, y: 6.45, w: 12.1, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, align: "center", margin: 0 });
})();

(function () { // 33. 심화 — value_* 읽기 API
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — value_* 읽기 API와 묻고 읽기 패턴", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.4, h: 2.5, file: "src/func.c : absFunc()의 묻고 읽기", fs: 12.5, lines: [
    ["switch( sqlite3_value_type(argv[0]) ){   /* 묻고 */", 1],
    ["  case SQLITE_INTEGER:", 0],
    ["    i64 iVal = sqlite3_value_int64(argv[0]);  /* 읽는다 */", 1],
    ["  case SQLITE_NULL:", 0],
    ["  default:", 0],
    ["    double rVal = sqlite3_value_double(argv[0]); /* 읽는다 */", 1]
  ], caption: "타입을 먼저 물어보고 그에 맞는 접근자로 — 잘못 읽으면 암묵 변환(0/0.0)이 조용히 일어난다." });
  const vs = [["value_type", "타입 코드 반환"], ["value_int64 / value_int", "정수로 (변환 시 0)"], ["value_double", "실수로"], ["value_text", "UTF-8 텍스트로"], ["value_blob / value_bytes", "블롭·길이"], ["value_subtype / value_pointer", "하위형·포인터"]];
  vs.forEach(function (v, i) {
    const y = 1.75 + i * 0.68;
    chip(s, 8.25, y, 4.45, 0.56, v[0] + " — " + v[1], C.tint, C.lineC, C.pri, 11, true, true);
  });
  s.addText("값의 실체는 Mem 셀(7주 struct Mem) — 접근자는 그 셀을 안전하게 꺼내는 창", { x: M, y: 4.55, w: 7.4, h: 0.4, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("absFunc이 이미 보여준 패턴의 일반화. argv[i]는 aMem 레지스터를 가리키는 포인터(22장 pCtx->argv).");
})();

(function () { // 34. 심화 — LIKEFUNC 등록부
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — LIKE 최적화 사례 ①: 특별한 등록", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 3.6, file: "src/func.c : LIKEFUNC 등록 (기본 빌드 갈래)", fs: 12, lines: [
    ["    LIKEFUNC(glob, 2, &globInfo, SQLITE_FUNC_LIKE|SQLITE_FUNC_CASE),", 1],
    ["#ifdef SQLITE_CASE_SENSITIVE_LIKE", 2],
    ["    LIKEFUNC(like, 2, &likeInfoAlt, SQLITE_FUNC_LIKE|SQLITE_FUNC_CASE),", 2],
    ["#else", 2],
    ["    LIKEFUNC(like, 2, &likeInfoNorm, SQLITE_FUNC_LIKE),", 1],
    ["    LIKEFUNC(like, 3, &likeInfoNorm, SQLITE_FUNC_LIKE),", 0],
    ["#endif", 2],
    ["", 0],
    ["/* src/sqliteInt.h */", 2],
    ["#define LIKEFUNC(zName, nArg, arg, flags) \\", 0],
    ["  {nArg, SQLITE_FUNC_BUILTIN|SQLITE_FUNC_CONSTANT|SQLITE_UTF8|flags, \\", 0],
    ["   (void *)arg, 0, likeFunc, 0, 0, 0, #zName, {0} }", 0]
  ], caption: "구현 likeFunc은 고정, pUserData(&likeInfoNorm)에 대소문자 규칙 — 플래그가 아니라 데이터로 차이를 싣는다." });
  lib.bullets(s, [
    "LIKEFUNC는 구현 함수를 인자로 받지 않는다 — likeFunc으로 못박는다",
    "대소문자 무시/구분은 빌드 플래그가 갈래 (#ifdef — 규칙: 기본 빌드 갈래만)",
    "SQLITE_FUNC_CASE·LIKE 플래그는 다음 장 최적화의 재료"
  ], 8.45, 1.95, 4.3, 2.9, { fs: 13 });
  s.addNotes("3.54.1 기본 빌드: CASE_SENSITIVE_LIKE 미정의 → likeInfoNorm 갈래. 발췌에 양쪽 다 표시(매크로 규칙: 갈래는 표시하되 기본만 강조).");
})();

(function () { // 35. 심화 — isLikeOrGlob
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — LIKE 최적화 사례 ②: 범위 스캔으로 바뀐다", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 3.9, file: "src/whereexpr.c : isLikeOrGlob() 사용부", fs: 12, lines: [
    ["/* RHS가 와일드카드로 시작하지 않는 문자열 리터럴이면", 2],
    ["** 최적화 가능 — 원본 주석 요지 */", 2],
    ["  else if( pExpr->op==TK_FUNCTION", 0],
    ["   && pWC->op==TK_AND", 0],
    ["   && isLikeOrGlob(pParse, pExpr, &pStr1, &isComplete, &noCase)", 1],
    ["  ){", 0],
    ["    Expr *pLeft;       /* LHS of LIKE/GLOB operator */", 0],
    ["    Expr *pStr2;       /* Copy of pStr1 - RHS of LIKE/GLOB operator */", 0],
    ["    ...  /* x >= 'abc' AND x < 'abd' 제약 2개로 변환 */", 2]
  ], caption: "WHERE name LIKE 'ab%' → 범위 제약 2개로 — 함수 호출이 사라지고 인덱스 탐색이 된다." });
  lib.bullets(s, [
    "likeFunc 호출을 없애는 것이 함수 최적화의 최종 형태",
    "등록부의 SQLITE_FUNC_LIKE 플래그가 이 최적화의 자격증",
    "9주 플래너의 첫 사례가 될 것 — 오늘 예고만"
  ], 8.45, 1.95, 4.3, 2.7, { fs: 13.5 });
  s.addNotes("whereexpr.c:1413(사용부)·178(정의) 3.54.1 확인. 변환 본체는 likeOptVerbose화 불필요 — 개념 전달에 충분.");
})();

(function () { // 36. 심화 — 인코딩 3종
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 같은 함수가 인코딩마다 셋까지 있다", type: "T2 개념" });
  const enc = [["SQLITE_UTF8", "기본 — 내장 함수는 전부 이 플래그"], ["SQLITE_UTF16LE", "리틀 엔디언 UTF-16"], ["SQLITE_UTF16BE", "빅 엔디언 UTF-16"]];
  enc.forEach(function (e, i) {
    const x = M + i * 4.15;
    lib.card(s, x, 1.95, 3.95, 1.5, C.tint2, C.lineC);
    s.addText(e[0], { x: x + 0.25, y: 2.15, w: 3.45, h: 0.4, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(e[1], { x: x + 0.25, y: 2.6, w: 3.45, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  lib.bullets(s, [
    "create_function을 인코딩 3종으로 부르면 FuncDef가 최대 3개 — 같은 zName, pNext로 연결",
    "matchQuality는 인코딩 일치에 보너스 점수 (다음 장)",
    "내장 함수는 UTF8 단일 — 실행 시점 변환(vdbe.c encoding)으로 대응"
  ], M, 3.85, 11.6, 1.8, { fs: 14.5 });
  s.addNotes("UTF-16 데이터베이스( Windows 전통)를 위한 구조. db->enc과 함수 인코딩이 다르면 점수만 깎일 뿐 동작은 한다.");
})();

(function () { // 37. 심화 — matchQuality
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — matchQuality: 후보 채점 규칙", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 4.0, file: "src/callback.c : matchQuality()", fs: 12, lines: [
    ["  /* Wrong number of arguments means \"no match\" */", 2],
    ["  if( p->nArg!=nArg ){", 0],
    ["    if( nArg==(-2) ) return p->xSFunc==0 ? 0 : FUNC_PERFECT_MATCH;", 1],
    ["    if( p->nArg>=0 ) return 0;", 0],
    ["  }", 0],
    ["  ...", 2],
    ["  /* Give a better score to a function with a specific number of", 2],
    ["** arguments than to function that accepts any number. */", 2],
    ["  if( p->nArg==nArg ){", 0],
    ["    match = 4;", 1],
    ["  }else{", 0],
    ["    match = 1;", 0],
    ["  }", 0]
  ], caption: "정확히 일치 4점 · 가변 인자 1점 · 인코딩 일치 보너스 — 해시 체인에서 최고 득점자가 FuncDef." });
  lib.bullets(s, [
    "ltrim(1)/ltrim(2)가 동시에 등록된 이유 — 정확 일치가 가변보다 빠르다",
    "-2 탐색은 \"그 이름 자체가 존재하나\" (20장의 재시도)",
    "완전 일치(FUNC_PERFECT_MATCH)가 아니면 createFlag 시 새 항목 생성"
  ], 8.45, 1.95, 4.3, 2.9, { fs: 13 });
  s.addNotes("callback.c:299 발췌(3.54.1). 두 번째 하이라이트 블록의 주석 2줄은 원문(한 줄 넘김 표기).");
})();

(function () { // 38. 심화 — min/max의 -3
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — min/max: 함수인데 문법처럼", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 3.15, file: "src/func.c : min/max 등록 (3.54.1)", fs: 12.5, lines: [
    ["    FUNCTION(min,               -3, 0, 1, minmaxFunc       ),", 1],
    ["#ifdef SQLITE_OMIT_WINDOWFUNC", 2],
    ["    ...", 2],
    ["#else", 2],
    ["    WAGGREGATE(min, 1, 0, 1, minmaxStep, minMaxFinalize, minMaxValue, 0,", 1],
    ["               SQLITE_FUNC_MINMAX ),", 0],
    ["    WAGGREGATE(max, 1, 1, 1, minmaxStep, minMaxFinalize, minMaxValue, 0,", 0],
    ["               SQLITE_FUNC_MINMAX|SQLITE_FUNC_ANYORDER ),", 0],
    ["#endif", 2]
  ], caption: "스칼라 min(-3: 1개 이상)과 집계 min(WAGGREGATE)이 동시 등록 — 문맥이 고른다." });
  lib.bullets(s, [
    "min(1,2,3)은 스칼라 — 인자 여럿",
    "SELECT min(a)는 집계 — 행마다 xStep",
    "하나의 이름, 두 개의 FuncDef — 20장 탐색이 문맥별 최적을 고름"
  ], 8.45, 1.95, 4.3, 2.4, { fs: 13.5 });
  s.addNotes("등록 행은 3.54.1 grep 결과 그대로(3415~3421행 부근, 조건 갈래 표시). minmaxFunc와 minmaxStep의 이중생활.");
})();

(function () { // 39. 심화 — sum 확장 관점
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — sum/total/avg가 같은 xStep을 쓰는 이유", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.7, w: 11.9, h: 1.9, file: "src/func.c : sum 가족 등록 (3.54.1)", fs: 12, lines: [
    ["    WAGGREGATE(sum,   1,0,0, sumStep, sumFinalize, sumFinalize, sumInverse, 0),", 0],
    ["    WAGGREGATE(total, 1,0,0, sumStep,totalFinalize,totalFinalize,sumInverse, 0),", 0],
    ["    WAGGREGATE(avg,   1,0,0, sumStep, avgFinalize, avgFinalize, sumInverse, 0),", 0]
  ], caption: "더하기는 공통(sumStep) — 마무리(Finalize)가 sum/total/avg를 가른다. xInverse는 윈도우용 되감기." });
  lib.bullets(s, [
    "누적은 같고 보고가 다르다 — sum은 정수 유지, total은 항상 실수, avg는 나눗셈",
    "윈도우 프레임이 앞으로 당겨지면 xInverse로 누적을 되돌린다",
    "\"함수 = 데이터\" 관점: 세 함수의 차이가 등록 행 3줄에 다 들어 있다"
  ], M, 4.7, 11.6, 1.9, { fs: 14.5 });
  s.addNotes("27장 개념의 실재 확인. 등록 행은 grep 결과 그대로(3469~3471행).");
})();

(function () { // 40. 심화 — 날짜 함수군 PURE_DATE
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — func.c 말미: 등록은 파일별로 흩어져 있다", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.6, h: 3.0, file: "src/func.c : sqlite3RegisterBuiltinFunctions() 말미", fs: 12, lines: [
    ["  };", 0],
    ["#ifndef SQLITE_OMIT_ALTERTABLE", 2],
    ["  sqlite3AlterFunctions();", 0],
    ["#endif", 2],
    ["  sqlite3WindowFunctions();", 1],
    ["  sqlite3RegisterDateTimeFunctions();", 1],
    ["  sqlite3RegisterJsonFunctions();", 1],
    ["  sqlite3InsertBuiltinFuncs(aBuiltinFunc, ArraySize(aBuiltinFunc));", 0]
  ], caption: "date/time(date.c)·JSON(json.c)·윈도우(window.c)·ALTER(build.c)는 각자의 파일에서 자기 등록부를 채운다." });
  lib.bullets(s, [
    "date()·time()은 PURE_DATE 매크로로 date.c에 등록 — \"결정적이지만 현재시각 의존\"",
    "13주 회수 예고: json_extract도 같은 메커니즘(json.c의 함수 테이블)",
    "등록부가 여러 파일로 흩어져 있어도 해시는 하나 — 탐색은 변함없다"
  ], 8.45, 1.95, 4.3, 2.8, { fs: 13 });
  s.addNotes("말미 4줄 호출은 3.54.1 grep 확인(3552~3557행). 13주 JSON 슬라이드(29장)와 연결.");
})();

(function () { // 41. 심화 — 등록 행 통계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 등록부의 규모 (3.54.1 실측)", type: "T2 개념" });
  const stats = [["118", "aBuiltinFunc[] 등록 행", "기본 빌드 갈래 기준 — #ifdef 포함"],
                 ["~30", "date/time·JSON·윈도우 등 별도 등록", "각 파일의 자체 테이블"],
                 ["8+", "FUNCTION 계열 매크로 수", "sqliteInt.h에 정의"]];
  stats.forEach(function (st, i) {
    const x = M + i * 4.15;
    lib.card(s, x, 1.95, 3.95, 2.7, C.tint2, C.lineC);
    s.addText(st[0], { x: x + 0.25, y: 2.15, w: 3.45, h: 0.95, fontSize: 44, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.25, y: 3.2, w: 3.45, h: 0.7, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
    s.addText(st[2], { x: x + 0.25, y: 3.95, w: 3.45, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("SELECT hello('world')를 위해 우리가 고친 것: 이 118행 짜리 표에 1행 — 그리고 빌드", { x: M, y: 5.1, w: 12.1, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.txt, align: "center", margin: 0 });
  s.addText("grep -c로 누구나 재검증 가능 — 버전이 바뀌면 이 숫자부터 흔들린다 (56장 버전 노트)", { x: M, y: 5.6, w: 12.1, h: 0.38, fontSize: 12.5, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("118 = sed -n '3379,3553p' src/func.c | grep -cE 등록 매크로 행(기본 갈래 포함). 제작 실측값.");
})();

(function () { // 42. 심화 — create_function 3형제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — create_function 3형제", type: "T2 개념" });
  const rows = [["sqlite3_create_function", "v1 (2001~)", "xFunc·xStep·xFinal — 소멸자 없음"],
                ["sqlite3_create_function_v2", "v2", "+ xDestroy 소멸자 — 오늘 25장 발췌"],
                ["sqlite3_create_function_v3", "3.44+", "+ 인자별 플래그(bDeterministic 등 개별 지정)"]];
  rows.forEach(function (r, i) {
    const y = 1.95 + i * 1.15;
    lib.card(s, M, y, 12.13, 0.95, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 5.3, h: 0.95, fontSize: 14.5, bold: true, fontFace: MONO, color: i === 1 ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 5.8, y: y, w: 1.6, h: 0.95, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 7.5, y: y, w: 4.3, h: 0.95, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addText("전부 같은 내부 경로(sqlite3CreateFunc)로 수렴 — 버전이 늘어도 확장점은 그대로", { x: M, y: 5.6, w: 12.1, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, align: "center", margin: 0 });
  s.addNotes("API 진화가 \"인자 추가\"로만 일어남 — 하위호환 20년의 실례. 발췌는 v2만(25장).");
})();

// ============================================================ T6 시연 (43~51)
(function () { // 43. 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 목표 — 변경 3호: hello() 함수 추가", type: "T6 시연" });
  s.addText("func.c 10줄로 SQL에 새 동사를 하나 심는다", { x: M, y: 1.75, w: 11.5, h: 0.6, fontSize: 26, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const steps = [["①", "diff 10줄", "helloFunc 8줄 +\nFUNCTION(hello,...) 1줄 + 빈줄"], ["②", "git apply → make", "★sqlite3.c 재생성 포함\n파이프라인 실동작"], ["③", "SELECT hello('world')", "성공·에러·EXPLAIN\n3종 화면 확인"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95, y = 2.7, h = 2.15;
    lib.card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(st[0], { x: x + 0.24, y: y + 0.18, w: 0.8, h: 0.55, fontSize: 24, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 0.78, w: w - 0.48, h: 0.42, fontSize: 14, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 1.26, w: w - 0.48, h: 0.75, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  lib.noteChip(s, M, 5.3, 12.13, "터미널 20분 — 이 수업에서 가장 긴 시연. 4·5주의 키워드·문법 확장에 이어 \"의미 확장\"의 완결.");
  s.addText("패치 파일: week08-hello.patch (머리 주석에 버전 기록 · 강의 저장소 scripts/)", { x: M, y: 5.9, w: 12.1, h: 0.35, fontSize: 12, fontFace: MONO, color: C.mut, align: "center", margin: 0 });
  s.addNotes("큐시트: 패치는 사전 검증 완료(/tmp 트리에서 make·실행 확인). 실패 대비 67장. make 도는 1~2분 동안 46장으로 장면 예고.");
})();

(function () { // 44. diff 소개
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · diff", title: "diff 소개 — func.c 10줄", type: "T6 시연" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.7, h: 4.3, file: "week08-hello.patch — src/func.c (+10줄)", fs: 12, lines: [
    ["+/*", 0],
    ["+** Implementation of the hello() function.  (week08 lecture demo)", 0],
    ["+*/", 0],
    ["+static void helloFunc(sqlite3_context *context, int argc, sqlite3_value **argv){", 1],
    ["+  const char *z = (const char*)sqlite3_value_text(argv[0]);", 0],
    ["+  UNUSED_PARAMETER(argc);", 0],
    ["+  sqlite3_result_text(context, z, -1, SQLITE_TRANSIENT);", 0],
    ["+}", 0],
    ["+", 0],
    ["     FUNCTION(abs,                1, 0, 0, absFunc          ),", 0],
    ["+    FUNCTION(hello,              1, 0, 0, helloFunc        ),", 1]
  ], caption: "구현 8줄(주석 포함) + 빈 줄 + 등록 1줄 = 10줄. absFunc(16장)의 축소판이다." });
  lib.bullets(s, [
    "시그니처는 absFunc과 동일 — 3인자 계약(18장)",
    "등록 행은 abs 바로 아래 — 13장 표의 1행",
    "SQLITE_TRANSIENT: SQLite이 내부 복사 — 안전 선택"
  ], 8.55, 1.95, 4.2, 2.7, { fs: 13.5 });
  s.addNotes("큐시트: diff를 먼저 화면(본 슬라이드)에서 읽고 터미널로. 하이라이트 2줄 = 실제 패치의 핵심.");
})();

(function () { // 45. 명령
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령", title: "git apply → make — 파이프라인이 다시 돈다", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 4.3, title: "week08-demo.sh (3.54.1 빌드 로그 재생)", fs: 12.5, lines: [
    ["$ git apply week08-hello.patch", 0],
    ["$ make", 0],
    ["cp -f src/func.c src/expr.c ... tsrc/", 1],
    ["./jimsh tool/mksqlite3c.tcl --linemacros=0", 1],
    ["cc ... -DSQLITE_ENABLE_EXPLAIN_COMMENTS ... \\   -c sqlite3.c", 1],
    ["cc ... -o sqlite3 shell.c sqlite3.c ...", 1],
    ["$ ./sqlite3 --version", 0],
    ["3.54.1 2026-10-16 14:45:20 ...", 1]
  ]});
  lib.bullets(s, [
    "관찰 1 — func.c만 고쳤는데 ★sqlite3.c가 통째로 재생성 (mksqlite3c.tcl)",
    "관찰 2 — 재컴파일은 1회: amalgamation 한 방울이 곧 엔진 전부",
    "버전 문자열은 여전히 3.54.1 — SOURCE ID만 조용히 바뀐다"
  ], 8.25, 1.95, 4.45, 2.9, { fs: 13 });
  s.addNotes("큐시트: make 1~2분 — 그동안 46장 진행. 로그의 mksqlite3c.tcl 줄이 1주 그림 D의 실동작. 복사해 온 트리에서는 configure 재실행 필요(절대경로) — 강의실 트리는 무관.");
})();

(function () { // 46. 기대 출력 ①
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 기대 출력 1/3", title: "성공 — SELECT hello('world');", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 3.0, title: "./sqlite3 :memory:", fs: 14, lines: [
    ["sqlite> SELECT hello('world');", 0],
    ["world", 1],
    ["sqlite> SELECT hello('안녕');", 0],
    ["안녕", 1],
    ["sqlite> SELECT abs(-3), hello(abs(-3));", 0],
    ["3|3", 1]
  ]});
  lib.bullets(s, [
    "파서·해석기·VDBE는 그대로 — 19~22장 경로가 우리 함수를 몰라도 데려다준다",
    "다른 함수 안에 중첩도 자유 — 트리의 일반 노드일 뿐",
    "hello(NULL) → NULL (value_text의 NULL 전파)"
  ], 8.25, 1.95, 4.45, 2.7, { fs: 13.5 });
  s.addNotes("큐시트: 실측 완료(/tmp 트리). hello(NULL)→빈 출력도 보여주면 좋다. result_text에 z=NULL을 주면 NULL 결과.");
})();

(function () { // 47. 기대 출력 ②
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 기대 출력 2/3", title: "에러 경로 — 인자 개수 틀린 호출", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 2.6, title: "./sqlite3 :memory:", fs: 13, lines: [
    ["sqlite> SELECT hello();", 0],
    ["Parse error: wrong number of arguments", 1],
    ["  to function hello()", 1],
    ["  SELECT hello();", 1],
    ["         ^--- error here", 2]
  ]});
  lib.codeCard(s, { x: M, y: 4.55, w: 7.4, h: 1.9, file: "src/resolve.c : 에러의 출처 (20장 회수)", fs: 12, lines: [
    ["pDef = sqlite3FindFunction(pParse->db, zId, -2, enc, 0);", 1],
    ["if( pDef==0 ) no_such_func = 1;", 0],
    ["else          wrong_num_args = 1;", 1],
    ["... sqlite3ErrorMsg(pParse,\"wrong number of arguments to function %#T()\", ...)", 0]
  ], caption: "에러는 실행(⑤)이 아니라 prepare(②해석)에서 — 등록부의 nArg=1 검사." });
  lib.bullets(s, [
    "-2 재시도: 이름은 존재 → 인자 수 불일치로 판정 (29장)",
    "등록부가 곧 명세 — 표에 1이라 적었으니 1개만 받는다",
    "no_such_func과 wrong_num_args의 갈래가 여기서 갈린다"
  ], 8.25, 1.95, 4.45, 2.8, { fs: 13.5 });
  s.addNotes("큐시트: 실측 문구 그대로('wrong number of arguments to function hello()'). 실행 전 3.54.1 순정 바이너리의 'no such function: hello'와 비교하면 교육적 — 시간 되면 먼저 순정으로 보여주기.");
})();

(function () { // 48. 관찰 ① EXPLAIN
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 관찰 1/2", title: "EXPLAIN — p4에 우리 함수가 보인다", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.7, h: 4.0, title: ".explain on / EXPLAIN SELECT hello('world');", fs: 12, lines: [
    ["addr  opcode         p1    p2    p3    p4", 2],
    ["----  -------------  ----  ----  ----  -------------", 2],
    ["0     Init           0     7     0", 1],
    ["1     Once           0     4     0", 1],
    ["2     String8        0     3     0     world", 1],
    ["3     Function       1     3     2     hello(1)", 0],
    ["4     Copy           2     1     0", 1],
    ["5     ResultRow      1     1     0", 1],
    ["6     Halt           0     0     0", 1],
    ["7     Goto           0     1     0", 1]
  ]});
  lib.bullets(s, [
    "p4 칸의 hello(1) — FuncDef의 zName과 nArg (21장 P4_FUNCCTX)",
    "abs(-3)의 EXPLAIN과 나란히 보면 p4가 abs(1)로 — 완전히 같은 자리",
    "인자 'world'는 String8으로 r3에 먼저 올라간다 (②에서 ③으로)"
  ], 8.55, 1.95, 4.2, 2.8, { fs: 13 });
  s.addNotes("큐시트: 3.54.1 EXPLAIN 실캡처. Function p1=1(상수 인자 마스크), p2=3(첫 인자 레지스터), p3=2(결과). 7주 p4 union의 화답.");
})();

(function () { // 49. 관찰 ② git diff --stat
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 관찰 2/2", title: "클라이맥스 — git diff --stat", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.75, w: 7.4, h: 2.5, title: "변경 지점 검증", fs: 14, lines: [
    ["$ git diff --stat", 0],
    [" src/func.c | 10 ++++++++++", 1],
    [" 1 file changed, 10 insertions(+)", 1],
    ["$ git status --porcelain | grep -v '^??'", 0],
    [" M src/func.c", 1]
  ]});
  s.addText("parse.y · tokenize.c · vdbe.c ·\nkeywordhash.h — 어느 하나도 바뀌지 않았다", { x: M, y: 4.6, w: 7.4, h: 1.1, fontSize: 19, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.15, margin: 0 });
  lib.bullets(s, [
    "★sqlite3.c도 git에는 없다 — 생성물은 추적 대상이 아님(1주 원칙)",
    "변경 = 등록 행 1 + 구현 8 — 계층 4개 무변경(24장의 초록 칸)",
    "이것이 확장점의 정의, 변경 시연 3호의 결론"
  ], 8.25, 1.95, 4.45, 2.9, { fs: 13.5 });
  s.addNotes("큐시트: 실측 — ' src/func.c | 10 ++++++++++' 정확히 일치. 강의에서 가장 길게 멈추는 장면으로.");
})();

(function () { // 50. 돌아와서 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 2개", type: "T6 시연" });
  const qs = [["Q1", "왜 8줄로 끝나나?", "함수 = 데이터(테이블 행) + 포인터 — 새 동사가 아니라 새 명사항. 계층은 이미 그 명사를 다루는 법을 안다"],
              ["Q2", "파서를 고쳤나?", "안 고쳤다 — 식별자 다음에 ( 가 오면 무조건 TK_FUNCTION(19장). 새 키워드·새 문법이 필요 없었다"]];
  qs.forEach(function (q, i) {
    const y = 2.0 + i * 1.85;
    lib.card(s, M, y, 12.13, 1.6, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 1.0, h: 1.6, fontSize: 26, bold: true, fontFace: MONO, color: i === 1 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.4, y: y + 0.22, w: 10.2, h: 0.5, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.4, y: y + 0.78, w: 10.4, h: 0.7, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("4주(키워드)·5주(문법)·8주(함수) — 세 확장이 각각 어느 계층에 끼었는지가 중간고사 단골", { x: M, y: 6.0, w: 12.1, h: 0.38, fontSize: 13, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("예상 추가 질문: \"hello()를 DROP 할 수 있나?\" → 내장은 못 한다(정적 배열), 사용자 함수는 create_function(db,...,NULL)로 제거.");
})();

(function () { // 51. 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 정리 — 테이블 등록형 확장", type: "T6 시연" });
  s.addText("변경 10줄, 재빌드 1분,\nSQL은 새 함수를 알아봤다", { x: M, y: 1.85, w: 9.8, h: 1.5, fontSize: 28, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "확장점 3종 중 첫째(등록 테이블)를 직접 확인 — 12주 VFS, 13주 vtab이 남았다",
    "에러 경로도 등록부가 결정했다 — 잘 설계된 확장점은 에러도 공짜",
    "원본만 고치고 생성물은 make에게 — 1주 원칙의 재확인"
  ], M, 3.6, 9.6, 1.9, { fs: 15 });
  lib.card(s, 10.05, 1.9, 2.7, 3.2, C.ink, C.ink);
  s.addText("다음 시연", { x: 10.3, y: 2.1, w: 2.2, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("12주 변경 4호 —\nVFS 함수 포인터\n테이블 교체\n(빌드 플래그형)", { x: 10.3, y: 2.65, w: 2.25, h: 2.2, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("변경 시연 3호 완결. 15주에 이 장면이 재상영된다(15주 16장).");
})();

// ============================================================ T7 정리 (52~56)
(function () { // 52. P2 종결 선언
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "P2 종결 — 다음 주부터 방향이 바뀐다", type: "T6 정리" });
  lib.diagramA(s, 8);
  s.addShape(p.shapes.LINE, { x: 1.15, y: 3.35, w: 10.55, h: 1.3, flipH: true, line: { color: C.acc, width: 2.4, endArrowType: "triangle" } });
  s.addText("9주: ↓ 끝, ↑ 시작", { x: 5.45, y: 3.62, w: 2.6, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  lib.noteChip(s, M, 6.42, 9.6, "그림 A의 전환 지점 — 위→아래(4~8주, SQL이 구조를 만들 때)가 끝나고 아래→위(9~12주, 구조가 비용을 말할 때)가 시작.");
  s.addNotes("P1(1~3주) + P2(4~8주) 완주. 9주는 ④where.c와 ⑥B-Tree가 만나는 주 — 오늘 23장 관통 화살표의 수직 버전이 나온다.");
})();

(function () { // 53. 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const ks = [["1", "함수는 데이터다 — aBuiltinFunc[]의 행 하나, FuncDef 구조체 하나"],
              ["2", "호출은 4계층 관통이다 — 파서 TK_FUNCTION → FindFunction → OP_Function → xSFunc"],
              ["3", "확장점은 계층 무결성을 유지한다 — func.c 10줄, 다른 계층 0줄"]];
  ks.forEach(function (k, i) {
    const y = 1.95 + i * 1.5;
    s.addText(k[0], { x: M, y: y, w: 0.85, h: 1.2, fontSize: 46, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(k[1], { x: M + 1.05, y: y + 0.08, w: 10.8, h: 1.05, fontSize: 18.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 2) s.addShape(p.shapes.LINE, { x: M + 1.05, y: y + 1.32, w: 10.8, h: 0, line: { color: C.lineC, width: 0.75 } });
  });
})();

(function () { // 54. 다음 주 예고 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — 방향이 바뀐다", type: "T7 정리", dark: true });
  s.addText("9주 — 쿼리 플래너:\n위와 아래가 만난다", { x: M, y: 1.9, w: 9.2, h: 1.6, fontSize: 36, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.08, margin: 0 });
  s.addText("6주에 남겨둔 질문의 답 — \"a=2를 rowid 직행으로 쓴 건 누가 정했나\".\nwhere.c가 후보와 비용으로 경로를 고르고, 그 결정이 opcode 배열의 모양이 된다.", { x: M, y: 3.75, w: 10.2, h: 1.0, fontSize: 15.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.3, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 5.0, w: 6.3, h: 0.62, rectRadius: 0.06, fill: { color: C.inkCard }, line: { color: C.acc, width: 1 } });
  s.addText("EXPLAIN QUERY PLAN — 같은 SQL, 다른 프로그램", { x: M + 0.25, y: 5.0, w: 5.9, h: 0.62, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
  s.addText("09", { x: 9.4, y: 1.3, w: 3.3, h: 4.0, fontSize: 200, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("방향 전환 주제 예고: P3는 ⑧→④로 올라온다. 오늘 OP_SeekRowid가 부른 sqlite3BtreeTableMoveto가 10주 본무대.");
})();

(function () { // 55. 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것 — 다음 주까지", type: "T7 정리" });
  const rs = [["src/func.c", "absFunc · aBuiltinFunc 표 직접 보기 — 오늘 발췌 전부 재확인", "필수"],
              ["src/sqlite3.h", "create_function_v2 선언부 + result_*/value_* 섹션 훑기", "권장"],
              ["week08-hello.patch", "직접 apply → make → 실습 (강의 저장소 scripts/)", "실습"]];
  rs.forEach(function (r, i) {
    const y = 1.95 + i * 1.3;
    lib.card(s, M, y, 12.13, 1.1, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y + 0.12, w: 6.5, h: 0.45, fontSize: 15, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 0.3, y: y + 0.6, w: 8.5, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 10.35, y: y + 0.33, w: 1.15, h: 0.44, rectRadius: 0.05, fill: { color: i === 0 ? C.accSoft : C.tint } });
    s.addText(r[2], { x: M + 10.35, y: y + 0.33, w: 1.15, h: 0.44, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: i === 0 ? "9A5B08" : C.pri, margin: 0 });
  });
  s.addNotes("func.c는 3,900여 줄 — absFunc·등록 표 주변만으로 충분. 패치 실습이 사실상의 과제(65장 예비 참조).");
})();

(function () { // 56. 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1 등록 매크로 체계 확인", type: "T7 정리" });
  s.addText("계획서의 예고대로 FUNCTION 계열이 정리된 체계 — 발췌·패치 전부 실제 형태", { x: M, y: 1.72, w: 11.8, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  lib.termCard(s, { x: M, y: 2.3, w: 7.4, h: 2.75, title: "제작 검증 명령 (slide-plan 부록 2)", fs: 12, lines: [
    ["$ git checkout version-3.54.1", 0],
    ["$ grep -n \"FUNCTION(\" src/func.c | head", 0],
    ["3382:  TEST_FUNC(implies_nonnull_row, 2, ...)", 1],
    ["3389:  FUNCTION(soundex, 1, 0, 0, soundexFunc),", 1],
    ["3431:  FUNCTION(abs, 1, 0, 0, absFunc),", 1],
    ["$ grep -n \"define FUNCTION\" src/sqliteInt.h", 0],
    ["2169: #define FUNCTION(zName, nArg, iArg, bNC, xFunc) \\", 1]
  ]});
  lib.bullets(s, [
    "매크로 정의는 sqliteInt.h 2169~2222 — func.c가 아니다(14장)",
    "계열: FUNCTION·V·S·D·INLINE_FUNC·TEST_FUNC·LIKEFUNC·WAGGREGATE 등",
    "파서 규칙의 비단말은 idj(구버전 id) — 3.54.1 문법 개정",
    "OP_Function case는 인라인 유지(헬퍼 미분리) — vdbe.c 9027행 확인"
  ], 8.25, 2.35, 4.45, 3.2, { fs: 12.5 });
  s.addNotes("제작 중 전 건 grep·빌드로 검증: helloFunc 패치 /tmp 트리에서 make + SELECT hello('world') 성공 확인. 라인 번호는 3.54.1 기준(표기 규칙상 슬라이드 본문 발췌에는 라인 번호 없음).");
})();

// ============================================================ 예비·심화 2 (57~70)
(function () { // 57. load_extension과의 차이
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — load_extension과의 차이 (13주 예고)", type: "T2 개념" });
  const rows = [["오늘 hello()", "func.c 소스 수정", "빌드 시점", "엔진 재빌드", "내장 — 언제나 있음"],
                ["C API 등록", "sqlite3_create_function_v2", "앱 초기화", "불필요", "그 프로세스의 연결에만"],
                ["load_extension", "별도 .so 파일", "런타임(.load)", "최초 1회", "SFUNCTION load_extension()이 통로"]];
  rows.forEach(function (r, i) {
    const y = 1.95 + i * 1.28;
    lib.card(s, M, y, 12.13, 1.08, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 2.5, h: 1.08, fontSize: 13.5, bold: true, fontFace: KR, color: i === 0 ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.95, y: y, w: 3.9, h: 1.08, fontSize: 12, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 6.95, y: y, w: 1.8, h: 1.08, fontSize: 12, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 8.8, y: y, w: 1.5, h: 1.08, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[4], { x: M + 10.3, y: y, w: 1.7, h: 1.08, fontSize: 10.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("셋 다 같은 FuncDef 해시로 등록된다 — 차이는 \"언제, 누가\"뿐 (26장 동등성)", { x: M, y: 6.0, w: 12.1, h: 0.38, fontSize: 13, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("13주 31장(load_extension 한 장)의 밑밥. SFUNCTION = SQLITE_FUNC_DIRECT|UNSAFE — 서브 트리거·뷰에서 호출 금지.");
})();

(function () { // 58. 내장 함수 목록 ① 문자열
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "내장 함수 훑기 ① — 문자열 (등록 행 그대로)", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.8, h: 4.35, file: "src/func.c : aBuiltinFunc[] 중 문자열군", fs: 12, lines: [
    ["    FUNCTION(ltrim,              1, 1, 0, trimFunc         ),", 0],
    ["    FUNCTION(rtrim,              2, 1, 0, trimFunc         ),", 0],
    ["    FUNCTION(trim,               1, 3, 0, trimFunc         ),", 0],
    ["    FUNCTION(instr,              2, 0, 0, instrFunc        ),", 0],
    ["    FUNCTION(printf,            -1, 0, 0, printfFunc       ),", 0],
    ["    FUNCTION(format,            -1, 0, 0, printfFunc       ),", 0],
    ["    FUNCTION(upper,              1, 0, 0, upperFunc        ),", 0],
    ["    FUNCTION(lower,              1, 0, 0, lowerFunc        ),", 0],
    ["    FUNCTION(hex,                1, 0, 0, hexFunc          ),", 0],
    ["    FUNCTION(replace,            3, 0, 0, replaceFunc      ),", 0],
    ["    FUNCTION(substr,             2, 0, 0, substrFunc       ),", 0],
    ["    FUNCTION(quote,              1, 0, 0, quoteFunc        ),", 0]
  ], caption: "읽는 법: 인자 수·iArg(동작 변형)·bNC·구현 함수 — printf/format이 한 구현을 공유." });
  lib.bullets(s, [
    "trim 가족: iArg 1/2/3이 방향을 뜻한다 — 같은 trimFunc의 세 얼굴",
    "printf ↔ format: 별명 등록 (같은 xFunc 두 행)",
    "bNC=1(NEEDCOLL)은 min/max뿐 — 정렬 규칙이 필요한 함수들"
  ], 8.65, 1.95, 4.1, 2.7, { fs: 13 });
  s.addNotes("등록 행은 3.54.1 grep 그대로(3409~3458행 부분 발췌). iArg의 의미는 함수마다 다름 — 등록부가 문서 역할.");
})();

(function () { // 59. 내장 함수 목록 ② 수학·집계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "내장 함수 훑기 ② — 수학·집계", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.8, h: 4.15, file: "src/func.c : 수학·집계 등록", fs: 12, lines: [
    ["    FUNCTION(abs,                1, 0, 0, absFunc          ),", 1],
    ["    FUNCTION(round,              1, 0, 0, roundFunc        ),", 0],
    ["    FUNCTION(round,              2, 0, 0, roundFunc        ),", 0],
    ["    FUNCTION(min,               -3, 0, 1, minmaxFunc       ),", 0],
    ["    FUNCTION(max,               -3, 1, 1, minmaxFunc       ),", 0],
    ["    FUNCTION(zeroblob,           1, 0, 0, zeroblobFunc     ),", 0],
    ["    ...", 2],
    ["    WAGGREGATE(sum,   1,0,0, sumStep, sumFinalize, sumFinalize,", 0],
    ["               sumInverse, 0),", 0],
    ["    WAGGREGATE(count, 0,0,0, countStep, countFinalize, countFinalize,", 0],
    ["        countInverse, SQLITE_FUNC_COUNT|SQLITE_FUNC_ANYORDER ),", 0]
  ], caption: "round(1)·round(2) = 자릿수 옵션. 집계는 WAGGREGATE의 4포인터가 전부를 말한다." });
  lib.bullets(s, [
    "round 두 행 — 같은 구현, 인자 수로 다른 함수 취급(채점 4점)",
    "수학 함수(sqrt 등)는 SQLITE_ENABLE_MATH_FUNCTIONS 갈래",
    "count의 플래그 2개 — ANYORDER는 ORDER BY 무시 최적화 단서"
  ], 8.65, 1.95, 4.1, 2.7, { fs: 13 });
  s.addNotes("우리 빌드는 MATH_FUNCTIONS 활성화(configure 기본) — sqrt()도 사용 가능. 등록 행 grep 실측.");
})();

(function () { // 60. 내장 함수 목록 ③ 날짜·기타
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "내장 함수 훑기 ③ — 날짜·기타는 파일 밖에", type: "T2 개념" });
  const cells = [["date() time() datetime()", "src/date.c", "PURE_DATE 매크로 — '결정적이지만 now 의존'"],
                 ["json() json_extract() ...", "src/json.c", "JFUNCTION 매크로 — JSON 전용 플래그 체계"],
                 ["row_number() rank() ...", "src/window.c", "sqlite3WindowFunctions() 등록"],
                 ["sqlite_rename_*()", "src/build.c", "sqlite3AlterFunctions() — ALTER 내부용(INTERNAL)"]];
  cells.forEach(function (cd, i) {
    const y = 1.95 + i * 1.08;
    lib.card(s, M, y, 12.13, 0.9, C.tint2, C.lineC);
    s.addText(cd[0], { x: M + 0.28, y: y, w: 4.6, h: 0.9, fontSize: 13, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(cd[1], { x: M + 5.05, y: y, w: 2.2, h: 0.9, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(cd[2], { x: M + 7.35, y: y, w: 4.5, h: 0.9, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("func.c의 표가 전부가 아니다 — 등록 시점만 다른 같은 원리 (40장 말미 호출부 회수)", { x: M, y: 6.35, w: 12.1, h: 0.38, fontSize: 13, fontFace: KR, color: C.mut, align: "center", margin: 0 });
  s.addNotes("13주 JSON·date.c 심화로 연결. PURE_DATE의 SQLITE_FUNC_SLOCHNG — 초 단위로만 바뀜 표시.");
})();

(function () { // 61. 심화 — CONSTANT와 인덱스
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 결정적 함수만 인덱스에 들어갈 수 있다", type: "T2 개념" });
  s.addText("CREATE INDEX i1 ON t(abs(b));  -- 된다\nCREATE INDEX i2 ON t(random());  -- 안 된다", { x: M, y: 1.9, w: 8.2, h: 1.3, fontSize: 17, bold: true, fontFace: MONO, color: C.pri, lineSpacingMultiple: 1.25, margin: 0 });
  lib.bullets(s, [
    "SQLITE_FUNC_CONSTANT(=deterministic)만 인덱스식·생성열·체크조건에 허용",
    "random()은 VFUNCTION — 플래그 자체에 결정성이 없다",
    "판정 시점은 해석(②) — sqlite3ResolveNotValid가 \"non-deterministic functions\" 에러",
    "함수의 성격이 등록부의 비트 하나로 결정 — 플래그의 실무적 효과"
  ], M, 3.5, 11.5, 2.3, { fs: 14.5 });
  s.addNotes("resolve.c 1240행 부근의 주석: \"Curiously, they can be used in a CHECK constraint\" — SQLServer/MySQL/PostgreSQL과 같은 결정. 시험 단골 아님, 심화.");
})();

(function () { // 62. 심화 — sqlite3_context 정체
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — context의 정체: 호출 1회분의 그릇", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.7, h: 4.0, file: "src/vdbeInt.h : struct sqlite3_context", fs: 12, lines: [
    ["struct sqlite3_context {", 0],
    ["  Mem *pOut;              /* The return value is stored here */", 1],
    ["  FuncDef *pFunc;         /* Pointer to function information */", 1],
    ["  Mem *pMem;              /* Memory cell used to store aggregate context */", 0],
    ["  Vdbe *pVdbe;            /* The VM that owns this context */", 0],
    ["  int iOp;                /* Instruction number of OP_Function */", 0],
    ["  int isError;            /* Error code returned by the function. */", 0],
    ["  u16 argc;               /* Number of arguments */", 0],
    ["  sqlite3_value *argv[FLEXARRAY]; /* Argument set */", 1],
    ["};", 0]
  ], caption: "21장의 P4_FUNCCTX가 바로 이 구조체 — 인자·결과·오류·소유 VDBE가 한 묶음. (skipFlag·enc 생략)" });
  lib.bullets(s, [
    "pOut = 결과 레지스터 — result_*가 쓰는 곳 (18장)",
    "argv = aMem 슬라이스 — value_*가 읽는 곳 (33장)",
    "pMem = 집계 상태 — sumStep의 누적값 (27장)",
    "isError = result_error가 세우고 22장 case가 검사"
  ], 8.55, 1.95, 4.2, 3.0, { fs: 12.5 });
  s.addNotes("지금까지 나온 context 관련 슬라이드(18·21·22·27·33)가 전부 이 구조체의 필드 하나씩이었다는 정리.");
})();

(function () { // 63. 심화 — P4 FUNCCTX 회수
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 7주 struct VdbeOp.p4의 union, 8주에 답이 나왔다", type: "T2 개념" });
  lib.codeCard(s, { x: M, y: 1.75, w: 7.7, h: 2.5, file: "src/vdbeInt.h : VdbeOp의 p4 (7주 회수)", fs: 12, lines: [
    ["  union {", 0],
    ["    int addr;               /* OP_Jump: destination */", 0],
    ["    char *z;                /* OP_String8: literal */", 0],
    ["    FuncDef *pFunc;         /* OP_Function? 아니다 — */", 2],
    ["    sqlite3_context *pCtx;  /* P4_FUNCCTX로 온다 (21장) */", 1],
    ["    CollSeq *pColl;         /* OP_CollSeq */", 0],
    ["  } p4;", 0]
  ], caption: "7주에는 \"함수 포인터이기도 하다\"고만 했다 — 정확히는 sqlite3_context를 가리킨다." });
  lib.bullets(s, [
    "EXPLAIN의 p4칸 hello(1)은 이 context→pFunc→zName을 인쇄한 것",
    "p4type이 구분자 — P4_FUNCCTX / P4_COLLSEQ / P4_STATIC ...",
    "5종의 p4가 opcode마다 다른 의미 — 7주 9장 struct VdbeOp 완결"
  ], 8.55, 1.95, 4.2, 2.7, { fs: 13 });
  s.addNotes("발췌는 이해를 위해 축약 정리한 형태(실제 union은 더 많은 멤버, 주석 일부 의역) — 본 슬라이드는 개념 회수용임을 강조. 정확한 정의는 vdbeInt.h 직접 열기.");
})();

(function () { // 64. 심화 — nArg 특수값
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — nArg 특수값의 원문 주석", type: "T3 코드" });
  lib.codeCard(s, { x: M, y: 1.7, w: 7.7, h: 3.7, file: "src/callback.c : matchQuality() 주석 (3.54.1)", fs: 12, lines: [
    ["  assert( p->nArg>=(-4) && p->nArg!=(-2) );", 0],
    ["  assert( nArg>=(-2) );", 0],
    ["  /* Wrong number of arguments means \"no match\" */", 2],
    ["  if( p->nArg!=nArg ){", 0],
    ["    if( nArg==(-2) ) return p->xSFunc==0 ? 0 : FUNC_PERFECT_MATCH;", 1],
    ["    if( p->nArg>=0 ) return 0;", 0],
    ["    /* Special p->nArg values available to built-in functions only:", 2],
    ["    **    -3     1 or more arguments required", 2],
    ["    **    -4     2 or more arguments required", 2],
    ["    */", 2],
    ["  }", 0]
  ], caption: "-2는 등록부에 못 온다(assert가 금지) — 탐색 전용. -3/-4는 내장 전용 약속." });
  lib.bullets(s, [
    "-1은 \"아무 개수\" — 헤더 주석(15장)과 이곳이 양대 출처",
    "-3/-4는 3.25경에 min/concat 등에서 도입",
    "사용자 함수는 -1 아니면 양수만 지정 가능"
  ], 8.55, 1.95, 4.2, 2.5, { fs: 13 });
  s.addNotes("29장 표의 근거 원문. assert까지 포함 — SQLite의 '검증 가능한 불변식' 문화(14주 예고).");
})();

(function () { // 65. 예비 — 과제 reverse()
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "과제 — reverse() 함수 직접 추가", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.2, h: 2.45, title: "목표 화면", fs: 13, lines: [
    ["$ ./sqlite3 :memory:", 0],
    ["sqlite> SELECT reverse('hello');", 0],
    ["olleh", 1],
    ["sqlite> SELECT reverse(hello('abc'));", 0],
    ["cba", 1]
  ]});
  lib.bullets(s, [
    "helloFunc를 복사해 문자열 뒤집기 — result_text 그대로 사용",
    "등록 행 1줄 추가 후 make — 10분 이내 예상",
    "제출: diff + 실행 캡처 (2주차 첫 5분에서 2~3명 시연)"
  ], 8.1, 2.0, 4.6, 2.6, { fs: 13.5 });
  s.addNotes("힌트: strlen으로 뒤에서부터 버퍼에 채우기. 도전자는 NULL/블롭 처리까지. 참고: 실제 SQLite에는 내장 reverse가 없다(확인).");
})();

(function () { // 66. 예비 — 중간고사 대비
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 중간고사 대비 가이드", type: "T2 개념" });
  const parts = [["경로 추적", "\"SELECT ... 가 어느 함수를 지나는가\" — 19~22장 4단계가 템플릿", "40%"],
                 ["EXPLAIN 읽기", "3주 표 + 오늘 Function 줄 — p1~p4의 의미 설명", "30%"],
                 ["확장점 설명", "hello()가 왜 10줄인가 — 등록·탐색·발행·실행 각 1문장씩", "30%"]];
  parts.forEach(function (pt, i) {
    const y = 1.95 + i * 1.25;
    lib.card(s, M, y, 12.13, 1.05, C.tint2, C.lineC);
    s.addText(pt[0], { x: M + 0.3, y: y + 0.12, w: 3.0, h: 0.45, fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(pt[1], { x: M + 0.3, y: y + 0.58, w: 8.6, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(pt[2], { x: M + 10.5, y: y, w: 1.35, h: 1.05, align: "right", fontSize: 20, bold: true, fontFace: MONO, color: C.acc, valign: "middle", margin: 0 });
  });
  s.addText("범위: 1~7주 + 오늘(함수 경로) — 9주 이후는 기말. 배점은 예고이며 확정 아님", { x: M, y: 5.85, w: 12.1, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, align: "center", margin: 0 });
})();

(function () { // 67. 예비 — 시연 실패 대안
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 시연 실패 시 진행 순서", type: "T6 시연" });
  const st = [["1", "46·47·48장 기대 출력 슬라이드로 대체", "성공·에러·EXPLAIN 3종은 이미 캡처되어 있음"],
              ["2", "녹화 로그 재생 (make 90초 + 실행 30초)", "제작 검증 트리에서 미리 촬영"],
              ["3", "패치 리뷰만으로 마무리 → 65장 과제로 이관", "diff 해부(44장)가 본질 — 학생이 직접"]];
  st.forEach(function (t, i) {
    const y = 1.95 + i * 1.35;
    lib.card(s, M, y, 12.13, 1.15, C.tint2, C.lineC);
    s.addText(t[0], { x: M + 0.3, y: y, w: 0.7, h: 1.15, fontSize: 26, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 1.2, y: y + 0.18, w: 10.5, h: 0.45, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: M + 1.2, y: y + 0.66, w: 10.5, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("제작 시 /tmp 트리에서 전 과정(make·SELECT hello('world')·hello() 에러·EXPLAIN·git diff --stat) 성공 확인 — 캡처 원본 확보됨.");
})();

(function () { // 68. Q&A
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "질의응답", type: "T2 개념" });
  s.addText("Q&A", { x: M, y: 2.2, w: 6, h: 1.7, fontSize: 88, bold: true, fontFace: KR, color: C.tint, margin: 0 });
  lib.bullets(s, [
    "예상 1 — \"hello()를 삭제하려면?\" → 내장은 정적 배열이라 못 지운다(소스 복원), 사용자 함수는 NULL 등록으로 제거",
    "예상 2 — \"왜 이름이 대소문자 무시?\" → 등록 시 sqlite3UpperToLower로 정규화(callback.c) — HELLO()도 동작",
    "예상 3 — \"가장 쉬운 다음 확장은?\" → 65장 과제(reverse) 또는 date() 포맷 변경"
  ], M, 4.1, 11.6, 2.1, { fs: 14 });
})();

(function () { // 69. 세 확장 비교
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 세 번의 확장을 나란히: 4·5·8주", type: "T4 구조" });
  const cols = [["4주 — 키워드", "tool/mkkeywordhash.c +1줄", "★keywordhash.h 재생성", "토큰까지만 — 문법 안 됨"],
                ["5주 — 문법", "src/parse.y +1규칙", "lemon 재실행 → ★parse.c", "파싱은 됨 — 의미는 안 됨"],
                ["8주 — 함수", "src/func.c +10줄", "make (재빌드만)", "의미까지 완성 — SELECT가 진짜 동작"]];
  cols.forEach(function (cd, i) {
    const x = M + i * 4.15, w = 3.95;
    lib.card(s, x, 1.95, w, 3.6, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(cd[0], { x: x + 0.25, y: 2.2, w: w - 0.5, h: 0.45, fontSize: 16, bold: true, fontFace: KR, color: i === 2 ? "9A4A08" : C.pri, margin: 0 });
    s.addText(cd[1], { x: x + 0.25, y: 2.78, w: w - 0.5, h: 0.45, fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(cd[2], { x: x + 0.25, y: 3.3, w: w - 0.5, h: 0.45, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
    chip(s, x + 0.25, 3.95, w - 0.5, 0.95, cd[3], i === 2 ? "FFFFFF" : C.tint, i === 2 ? C.acc : C.lineC, i === 2 ? "7A4A05" : C.pri, 11.5, true);
  });
  s.addText("어휘 → 통사 → 의미: 언어의 3층이 확장 3호였다 — 12주(동작 교체)·13주(테이블 교체)가 남았다", { x: M, y: 5.85, w: 12.1, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, align: "center", margin: 0 });
  s.addNotes("15주 18장(세 diff 나란히)의 예고판. 각 열의 마지막 칸이 '그 확장의 한계'를 말한다.");
})();

(function () { // 70. 예비 — 다음 주 읽기 미리보기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 다음 주 읽기: where.c 머리 주석", type: "T2 개념" });
  lib.bullets(s, [
    "src/where.c의 머리 주석은 500줄가량의 논문 — SQLite 최장의 주석 블록",
    "핵심 질문이 머리에 적혀 있다: \"주어진 WHERE 제약으로 어떤 인덱스·순서로 읽을까\"",
    "오늘 본 WHERE a=2의 OP_SeekRowid 직행도 이 파일의 결정이었다는 것만 기억하고 오면 충분",
    "doc/optoverview.html (한글 아님) — 읽을 사람만"
  ], M, 2.0, 11.4, 2.4, { fs: 15, gap: 12 });
  lib.card(s, M, 4.7, 11.4, 1.3, C.tint, C.lineC);
  s.addText("9주 첫 5분 예고: 같은 SELECT가 인덱스 하나로 3가지 계획을 만드는 시연 —\n오늘의 EXPLAIN 표가 다르게 인쇄되는 순간을 보게 된다", { x: M + 0.3, y: 4.7, w: 10.8, h: 1.3, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 71. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — 필요 시 삽입", type: "예비", dark: true });
  s.addText("이 장 이후는 예비 —\n수업 진행에 따라 건너뛴다", { x: M, y: 2.6, w: 9.5, h: 1.5, fontSize: 26, bold: true, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.15, margin: 0 });
})();

(function () { // 72. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("8주 완료 — 다음 주 \"⑨ 플래너: 위와 아래가 만난다\"", { x: M, y: 2.9, w: 11.3, h: 0.9, fontSize: 28, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.9, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week08.pptx" }).then(function () {
  console.log("written: decks/week08.pptx, slides =", lib.pageNo());
});
