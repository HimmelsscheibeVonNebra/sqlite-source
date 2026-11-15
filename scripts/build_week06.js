// week06 deck — SQLite 소스 분석 강의 6주차 (72장)
// 코드 생성: 이름 해석과 표현식 — src/build.c resolve.c select.c expr.c vdbeaux.c
// 코드 하이라이트: 6주부터 ④ Code Gen 계층색(초록 계열)으로 통일 (slide-plan.md 6주 큐시트)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "6주 — 코드 생성: 이름 해석과 표현식";

const lib = makeLib(p, { week: 6, foot: "SQLite 소스 분석 · 6주 — 코드 생성: 이름 해석과 표현식", total: 72 });
const W = lib.W, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const HL4 = "7CDD9C"; // ④ Code Gen 계층색(3E9455)의 발췌용 밝은 톤 — 어두운 코드 배경 위 가독

// codeCardL4: codeCard와 동일하되 하이라이트(mode 1)가 ④ 계층색
function codeL4(s, o) {
  const x = o.x, y = o.y, w = o.w, h = o.h, fs = o.fs || 13;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: lib.sh() });
  s.addText("SQLite 3.54.1 — " + o.file, { x: x + 0.22, y: y + 0.14, w: w - 0.44, h: 0.3, fontSize: 11, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x + 0.22, y: y + 0.5, w: w - 0.44, h: 0, line: { color: "22344B", width: 0.75 } });
  const items = o.lines.map(function (L) {
    return { text: L[0], options: { breakLine: true, color: L[1] === 1 ? HL4 : (L[1] === 2 ? C.codeMut : C.codeTx) } };
  });
  s.addText(items, { x: x + 0.22, y: y + 0.6, w: w - 0.4, h: h - 0.75, fontSize: fs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.12, margin: 0 });
  if (o.caption) s.addText(o.caption, { x: x + 0.02, y: y + h + 0.08, w: w, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
}
// 명령어 칩: "이 함수가 예시 쿼리에서 만드는 명령어" (매 코드 슬라이드 하단 — 설계서 원칙)
function cmdChip(s, x, y, w, text) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.44, rectRadius: 0.05, fill: { color: "EAF7EF" }, line: { color: "3E9455", width: 0.9 } });
  s.addText("→ 예시 쿼리가 만드는 명령어:  " + text, { x: x + 0.16, y: y, w: w - 0.3, h: 0.44, fontSize: 12, bold: true, fontFace: MONO, color: "1E5B33", valign: "middle", margin: 0 });
}
// 예시 Select 트리 (해석 전/후 공용). resolved=false: TK_ID 리프, true: TK_COLUMN 리프
function selectTree(s, ox, oy, resolved, small) {
  const bw = small ? 1.42 : 1.62, bh = small ? 0.46 : 0.5;
  const leafH = small ? 0.62 : 0.72;
  const fsT = small ? 10.5 : 11.5;
  const k = small ? 0.78 : 1; // 수평 오프셋 축척 — 두 트리를 나란히 놓을 때(small) 압축
  const g4 = "3E9455";
  function box(x, y, w, h, txt, sub, fill, line, tc, sc) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: fill }, line: { color: line, width: 1 } });
    s.addText(txt, { x: x + 0.04, y: y + 0.03, w: w - 0.08, h: 0.26, align: "center", fontSize: fsT, bold: true, fontFace: MONO, color: tc, margin: 0 });
    if (sub) s.addText(sub, { x: x + 0.04, y: y + 0.27, w: w - 0.08, h: h - 0.3, align: "center", fontSize: fsT - 1.5, fontFace: MONO, color: sc, margin: 0 });
  }
  const c1 = ox + bw / 2, c2 = ox + 2.15 * k + bw / 2, c3 = ox + 4.3 * k + bw / 2; // row2 각 박스 중심
  const cx = (c1 + c3) / 2 - (bw + 0.5) / 2;
  box(cx, oy, bw + 0.5, bh, "Select", "select.c", C.ink, C.ink, "FFFFFF", C.lmut);
  // row2
  const y2 = oy + bh + 0.46;
  box(ox, y2, bw, bh, "pEList", "SELECT 목록", C.tint, C.lineC, C.txt, C.mut);
  box(ox + 2.15 * k, y2, bw, bh, "pSrc", "FROM t", C.tint, C.lineC, C.txt, C.mut);
  box(ox + 4.3 * k, y2, bw, bh, "pWhere", "TK_EQ", C.tint, C.lineC, C.txt, C.mut);
  // lines row1->row2
  s.addShape(p.shapes.LINE, { x: cx + (bw + 0.5) / 2, y: oy + bh, w: 0, h: 0.22, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: c1, y: oy + bh + 0.22, w: c3 - c1, h: 0, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: c1, y: oy + bh + 0.22, w: 0, h: 0.24, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: c2, y: oy + bh + 0.22, w: 0, h: 0.24, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: c3, y: oy + bh + 0.22, w: 0, h: 0.24, line: { color: C.mut, width: 1.1 } });
  // row3 leaves
  const y3 = y2 + bh + 0.42;
  const la = ox + 3.35 * k + bw / 2, l2 = ox + 5.0 * k + bw / 2; // a·2 리프 중심
  if (!resolved) {
    box(c1 - bw / 2, y3, bw, leafH, "b", 'op=TK_ID\nu.zToken="b"', C.tint2, C.lineC, C.txt, C.mut);
    box(la - bw / 2, y3, bw, leafH, "a", 'op=TK_ID\nu.zToken="a"', C.tint2, C.lineC, C.txt, C.mut);
  } else {
    box(c1 - bw / 2, y3, bw, leafH, "b", "op=TK_COLUMN\niTable=0 iCol=1", "EAF7EF", g4, "1E5B33", "1E5B33");
    box(la - bw / 2, y3, bw, leafH, "a", "op=TK_COLUMN\niCol=-1 (rowid)", "EAF7EF", g4, "1E5B33", "1E5B33");
  }
  box(l2 - bw / 2, y3, bw, leafH, "2", "op=TK_INTEGER\nu.iValue=2", C.tint2, C.lineC, C.txt, C.mut);
  // connectors row2->row3: pEList→b, pWhere→(a,2) 분기
  s.addShape(p.shapes.LINE, { x: c1, y: y2 + bh, w: 0, h: 0.42, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: c3, y: y2 + bh, w: 0, h: 0.2, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: la, y: y2 + bh + 0.2, w: l2 - la, h: 0, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: la, y: y2 + bh + 0.2, w: 0, h: 0.22, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: l2, y: y2 + bh + 0.2, w: 0, h: 0.22, line: { color: C.mut, width: 1.1 } });
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 제목 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { dark: true });
  s.addText("SQLite 소스 분석 — 15주 코스 · P2 위에서 아래로", { x: M, y: 1.45, w: 9, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("코드 생성 ①\n이름이 의미가 되는 순간", { x: M, y: 1.92, w: 9.6, h: 2.0, fontSize: 44, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.06, margin: 0 });
  s.addText("6주 — 이름 해석(resolve)과 표현식 코드화 · 트리의 이름이 번호로, 번호가 명령어로", { x: M, y: 4.05, w: 10.5, h: 0.44, fontSize: 17, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.78, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.78, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/build.c · src/resolve.c · src/select.c · src/expr.c · src/vdbeaux.c", { x: M, y: 5.62, w: 10.5, h: 0.36, fontSize: 12.5, fontFace: MONO, color: C.lmut, margin: 0 });
  s.addText("06", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("4~8주 P2 구간. 5주 파서가 Select/Expr 트리를 만들었고, 오늘 그 트리에 '의미'를 부여한 뒤 VDBE 명령어로 뿌린다.");
})();

(function () { // 2. 그림 A — 순서
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 6주", type: "T1 로드맵" });
  lib.diagramA(s, 6);
  lib.noteChip(s, M, 6.42, 11.3, "P2 위→아래 4~8주의 한가운데 — 지난주 ③ 파서가 트리를 만들었고, 오늘 ④가 그 트리를 바이트코드로 바꾼다.");
})();

(function () { // 3. 그림 B — 계층
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "8계층 — 오늘 ④ Code Generator (전반)", type: "T1 로드맵" });
  lib.diagramB(s, [3]);
  lib.noteChip(s, M, 6.62, 11.3, "④의 where.c는 오늘 다루지 않는다 — 9주 플래너의 본무대(별색 처리). 오늘 범위: resolve.c · select.c · expr.c · build.c");
  s.addNotes("6·8·9·13주가 모두 ④ 계층. 이 그림의 초록 계층색이 이번 주 코드 발췌 하이라이트 색이기도 하다.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 이름뿐인 Select 트리", type: "T1 로드맵" });
  selectTree(s, 0.75, 1.62, false, true);
  lib.bullets(s, [
    "5주 파서의 산출물 — Select / Expr 트리, 모양은 완성",
    "그런데 'b'가 몇 번 열인지, 't'가 무엇인지 트리는 모른다 — 이름(u.zToken)뿐",
    "오늘: 이 이름들을 번호로 바꾸고(해석), 번호를 명령어로 뿌린다(코드화)"
  ], 8.05, 1.9, 4.6, 2.8, { fs: 14, gap: 10 });
  lib.weekTrack(s, 6, "6주차 — P2 위에서 아래로(4~8주), 계층 ④ Code Generator");
})();

// ============================================================ T2 왜 (5~12)
(function () { // 5. 이름의 세 계층
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 필요한가", title: "이름의 세 계층 — 각자 번호로 간다", type: "T2 개념" });
  const rows = [
    ["테이블 이름", "\"t\"", "SrcList 항목에 커서 번호", "t → iCursor = 0", "selectExpander (오늘)"],
    ["열 이름", "\"a\" · \"b\"", "Expr에 커서+컬럼 번호", "b → iTable=0, iColumn=1", "lookupName (오늘)"],
    ["함수 이름", "\"abs(...)\"", "FuncDef 구조체 포인터", "abs → FuncDef*", "8주에서"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.8 + i * 1.32;
    lib.card(s, M, y, 11.4, 1.12, i === 1 ? "EAF7EF" : C.tint2, i === 1 ? "3E9455" : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 2.1, h: 1.12, fontSize: 15, bold: true, fontFace: KR, color: i === 1 ? "1E5B33" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.5, y: y, w: 1.9, h: 1.12, fontSize: 13, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 4.5, y: y, w: 3.4, h: 1.12, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 7.9, y: y, w: 2.1, h: 1.12, fontSize: 12, fontFace: MONO, color: i === 1 ? "1E5B33" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[4], { x: M + 10.15, y: y, w: 1.15, h: 1.12, fontSize: 10.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("규칙: 실행 시간(runtime)에는 문자열 비교가 없다 — 이름은 전부 컴파일(prepare) 중에 번호·포인터로 환원된다.", { x: M, y: 5.95, w: 11.6, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 6. 스키마는 어디 있나
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 필요한가", title: "해석의 재료 — 스키마는 어디 있나", type: "T2 개념" });
  s.addText("sqlite_schema", { x: M, y: 1.7, w: 6.5, h: 0.8, fontSize: 40, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "모든 테이블·인덱스·트리거·뷰의 정의가 'CREATE 문 텍스트 그대로' 행으로 저장된다",
    "DB 파일의 페이지 1에 산다 — 10주 hexdump에서 직접 본다",
    "CREATE TABLE t(...) 한 줄이 곧 스키마 한 행: type='table', name='t', rootpage=2, sql='CREATE...'"
  ], M, 2.75, 6.6, 2.2, { fs: 14.5, gap: 9 });
  lib.termCard(s, { x: 7.5, y: 1.8, w: 5.2, h: 2.5, title: "여러분도 읽을 수 있다", fs: 12.5, lines: [
    ["sqlite> .schema t", 0],
    ["CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 1],
    ["-- 이 문자열이 sqlite_schema.sql 열", 2]
  ]});
  lib.noteChip(s, M, 5.5, 11.3, "그래서 '스키마를 읽는다' = 'CREATE 문을 다시 파싱한다' — 다음 장에서 코드로 확인.");
})();

(function () { // 7. T3 스키마 로드 = 재파싱
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "스키마 로드", title: "스키마 로드 = CREATE 문 재파싱", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 4.4, fs: 12.5, file: "src/prepare.c : sqlite3InitCallback()",
    lines: [
      ["int sqlite3InitCallback(void *pInit, int argc, char **argv, char **NotUsed){", 0],
      ["  /* argv[0]=type  argv[1]=name  argv[3]=rootpage  argv[4]=SQL text */", 2],
      ["  ...", 2],
      ["  }else if( argv[4]", 0],
      ["         && 'c'==sqlite3UpperToLower[(unsigned char)argv[4][0]]", 0],
      ["         && 'r'==sqlite3UpperToLower[(unsigned char)argv[4][1]] ){", 0],
      ["    /* Call the parser to process a CREATE TABLE, INDEX or VIEW.", 0],
      ["    ** But because db->init.busy is set to 1, no VDBE code is generated", 1],
      ["    ** or executed.  All the parser does is build the internal data", 1],
      ["    ** structures that describe the table, index, or view. */", 0],
      ["    ...", 2],
      ["    TESTONLY(rcp = ) sqlite3Prepare(db, argv[4], -1, 0, 0, &pStmt, &zEnd);", 1],
      ["    sqlite3_finalize(pStmt);", 0]
    ]
  });
  lib.bullets(s, [
    "sqlite_schema 행마다 호출되는 콜백 — argv[4]가 CREATE 문",
    "다시 sqlite3Prepare! 스키마 로드는 '파서 재기동'이다",
    "'C','R'로 시작하는 문장만 허용 — 다른 SQL은 원천 차단"
  ], 9.2, 1.7, 3.55, 3.2, { fs: 13, gap: 9 });
  cmdChip(s, M, 6.05, 8.3, "없음 — db->init.busy=1 동안 코드 생성 금지 (Table/Index 구조체만 만듦)");
})();

(function () { // 8. T4 스키마 로드 흐름도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "스키마 로드", title: "스키마 로드 흐름 — 최초 접근에서 등록까지", type: "T4 다이어그램" });
  const steps = [
    ["① 최초 접근", "스키마 아직 없음\n(db->init.busy 판별)", "prepare.c"],
    ["② sqlite_schema\nSELECT", "5개 열을 행으로 읽음\n(페이지 1)", "prepare.c"],
    ["③ InitCallback", "행마다 호출\nargv[4]=CREATE 문", "prepare.c"],
    ["④ 재파싱", "sqlite3Prepare()\nStartTable/EndTable", "build.c"],
    ["⑤ 등록 완료", "Table·Index가\nSchema 해시에", "build.c"]
  ];
  steps.forEach(function (st, i) {
    const x = M + i * 2.46, w = 2.28, y = 2.15, h = 1.9;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: i === 3 ? "EAF7EF" : C.tint2 }, line: { color: i === 3 ? "3E9455" : C.lineC, width: i === 3 ? 1.2 : 0.7 }, shadow: lib.sh() });
    s.addText(st[0], { x: x + 0.12, y: y + 0.12, w: w - 0.24, h: 0.62, fontSize: 12.5, bold: true, fontFace: KR, color: i === 3 ? "1E5B33" : C.txt, margin: 0 });
    s.addText(st[1], { x: x + 0.12, y: y + 0.78, w: w - 0.24, h: 0.75, fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText(st[2], { x: x + 0.12, y: y + 1.55, w: w - 0.24, h: 0.28, fontSize: 10, fontFace: MONO, color: C.pri, margin: 0 });
    if (i < 4) lib.arrowR(s, x + w + 0.01, y + 0.95, 0.17);
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.75, w: 11.4, h: 0.78, rectRadius: 0.05, fill: { color: C.tint }, line: { color: C.lineC, width: 0.8 } });
  s.addText("요점 — 3주 prepare에서 본 '스키마가 없으면 로드'의 정체가 이 루프. 로드가 끝나면 해석(lookupName)이 쓸 Table·Index가 메모리에 있다.", { x: M + 0.25, y: 4.75, w: 10.9, h: 0.78, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
  s.addText("함수명·파일명은 3.54.1 기준", { x: 8.9, y: 5.72, w: 3.1, h: 0.3, align: "right", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 9. T3 StartTable / EndTable
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "스키마 로드", title: "CREATE TABLE이 만드는 두 기둥 (훑기)", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.6, fs: 12.5, file: "src/build.c : sqlite3StartTable() / sqlite3EndTable()",
    lines: [
      ["/* Begin constructing a new table ... (원주석 요지) */", 2],
      ["void sqlite3StartTable(", 0],
      ["  Parse *pParse, Token *pName1, Token *pName2,", 0],
      ["  int isTemp, int isView, int isVirtual, int noErr", 0],
      ["){  /* → Table 할당, pParse->pNewTable 에 걸기 */", 1],
      ["", 0],
      ["/* ... called to report the final \")\" (원주석 요지) */", 2],
      ["void sqlite3EndTable(", 0],
      ["  Parse *pParse, Token *pCons, Token *pEnd, u32 tabOpts, Select *pSelect", 0],
      ["){  /* → Schema 해시 등록 + sqlite_schema INSERT 코드 발행 */", 1]
    ]
  });
  lib.bullets(s, [
    "CREATE TABLE도 파서 액션 → build.c 함수들",
    "StartTable=여는 괄호까지, EndTable=닫는 괄호에서 마감",
    "스키마 로드 중에도 이 두 함수가 재사용된다"
  ], 9.2, 1.7, 3.55, 3.0, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.6, 8.3, "(CREATE TABLE 실행 시) OP_CreateBtree·OP_SetCookie 등 — 오늘 예시 SELECT에는 등장 안 함");
})();

(function () { // 10. T3 struct Table / Column
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "struct Column / struct Table — 필드 5개씩", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 4.35, fs: 12.5, file: "src/sqliteInt.h : struct Column / struct Table",
    lines: [
      ["struct Column {", 0],
      ["  char *zCnName;        /* Name of this column */", 0],
      ["  unsigned notNull :4;  /* An OE_ code for NOT NULL */", 0],
      ["  char affinity;        /* SQLITE_AFF_... value */", 1],
      ["  u16 colFlags;         /* COLFLAG_ defines */", 0],
      ["};  /* ... eCType, szEst 등 생략 */", 2],
      ["", 0],
      ["struct Table {", 0],
      ["  char *zName;         /* Name of the table or view */", 0],
      ["  Column *aCol;        /* Information about each column */", 1],
      ["  Index *pIndex;       /* List of SQL indexes on this table */", 0],
      ["  Pgno tnum;           /* Root BTree page for this table */", 1],
      ["  i16 iPKey;           /* aCol[iPKey] as the rowid, if not neg. */", 1],
      ["};  /* ... nCol·pTrigger, pSchema 등 생략 */", 2]
    ]
  });
  lib.bullets(s, [
    "aCol[nCol] — 열 배열이 곧 테이블의 전부",
    "tnum=2 — 예시 t의 루트 페이지 (EXPLAIN OpenRead p2=2!)",
    "iPKey — INTEGER PRIMARY KEY 열 번호. a는 iPKey=0"
  ], 9.2, 1.7, 3.55, 3.2, { fs: 13, gap: 9 });
  cmdChip(s, M, 6.0, 8.3, "직접 만드는 명령어는 없음 — lookupName·ExprCodeTarget이 읽는 '재료'");
})();

(function () { // 11. T3 struct Index
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "자료구조", title: "struct Index — 인덱스는 별도 객체", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.4, fs: 12.5, file: "src/sqliteInt.h : struct Index",
    lines: [
      ["struct Index {", 0],
      ["  char *zName;             /* Name of this index */", 0],
      ["  i16 *aiColumn;           /* Which columns are used by this index */", 1],
      ["  Table *pTable;           /* The SQL table being indexed */", 1],
      ["  Pgno tnum;               /* DB Page containing root of this index */", 0],
      ["  u16 nKeyCol;             /* Number of columns forming the key */", 0],
      ["};  /* ... pNext·azColl, aSortOrder 등 생략 */", 2]
    ]
  });
  lib.bullets(s, [
    "예시 t에는 인덱스가 없다 — 그래서 오늘 EXPLAIN에 인덱스 명령어가 없다",
    "9주 플래너가 이 구조체를 '후보 카드'로 소비한다",
    "PRIMARY KEY 암묵 인덱스: IPK는 인덱스 없이 rowid로 처리(10주)"
  ], 9.2, 1.7, 3.55, 3.0, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.4, 8.3, "예시 쿼리와 무관(인덱스 0개) — CREATE INDEX가 만들면 OP_OpenRead 대상이 하나 더 늘어난다");
})();

(function () { // 12. T2 해석이란
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "해석 (resolve)", title: "해석이란 — 파서와 코드 발행 사이의 다리", type: "T2 개념" });
  const flow = [
    ["파서 (5주)", "트리 조립\n이름은 문자열", "parse.y", C.tint2, C.lineC],
    ["해석 (오늘)", "이름 → 번호\n모호성·타입 검사", "resolve.c", "EAF7EF", "3E9455"],
    ["코드 발행 (오늘 후반)", "번호 → 명령어\n레지스터·레이블", "expr.c select.c", C.tint2, C.lineC]
  ];
  flow.forEach(function (f, i) {
    const x = M + i * 4.15, w = 3.95, y = 2.0, h = 2.9;
    lib.card(s, x, y, w, h, f[3], f[4]);
    s.addText(f[0], { x: x + 0.26, y: y + 0.26, w: w - 0.52, h: 0.5, fontSize: 17, bold: true, fontFace: KR, color: i === 1 ? "1E5B33" : C.txt, margin: 0 });
    s.addText(f[1], { x: x + 0.26, y: y + 0.92, w: w - 0.52, h: 0.9, fontSize: 14, fontFace: KR, color: i === 1 ? "1E5B33" : C.mut, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(f[2], { x: x + 0.26, y: y + 2.1, w: w - 0.52, h: 0.4, fontSize: 13, fontFace: MONO, color: C.pri, margin: 0 });
    if (i < 2) lib.arrowR(s, x + w + 0.03, y + 1.45, 0.14);
  });
  s.addText("정의: Expr/SrcList의 모든 이름(테이블·열·별칭)을 커서 번호와 컬럼 인덱스로 바꾸고, 없는 이름·모호한 이름은 이 시점에 에러로 확정하는 단계.", { x: M, y: 5.35, w: 11.6, h: 0.7, fontSize: 14, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
})();

// ============================================================ T5 추적 — 해석 (13~18)
(function () { // 13. T5 sqlite3ResolveExprNames 진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 해석", title: "sqlite3ResolveExprNames 진입 — walk 콜백", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 4",
    stack: [
      ["sqlite3Prepare()", "prepare.c"],
      ["sqlite3RunParser()", "tokenize.c"],
      ["sqlite3Select()", "select.c"],
      ["sqlite3SelectPrep()", "select.c"],
      ["sqlite3ResolveSelectNames()", "resolve.c"],
      ["sqlite3ResolveExprNames()", "resolve.c", "cur"]
    ],
    file: "src/resolve.c : sqlite3ResolveExprNames()",
    fs: 12.5,
    lines: [
      ["int sqlite3ResolveExprNames(NameContext *pNC, Expr *pExpr){", 0],
      ["  int savedHasAgg;", 0],
      ["  Walker w;", 0],
      ["  ...", 2],
      ["  w.pParse = pNC->pParse;", 0],
      ["  w.xExprCallback = resolveExprStep;      /* 트리 노드마다 호출 */", 1],
      ["  w.xSelectCallback = (pNC->ncFlags & NC_NoSelect)", 0],
      ["                    ? 0 : resolveSelectStep;", 0],
      ["  w.u.pNC = pNC;   /* 이름 후보 = FROM의 SrcList를 담은 문맥 */", 1],
      ["  ...", 2],
      ["  sqlite3WalkExprNN(&w, pExpr);   /* 트리 순회 개시 */", 1],
      ["  return pNC->nNcErr>0 || w.pParse->nErr>0;", 0],
      ["}", 0]
    ],
    caption: "→ 예시 쿼리: WHERE의 TK_EQ 트리를 순회 — 이 함수 자체는 명령어를 안 만든다(해석 전용)"
  });
})();

(function () { // 14. T5 resolveExprStep의 switch
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 해석", title: "resolveExprStep의 switch — TK_ID 케이스", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 4",
    stack: [
      ["sqlite3ResolveExprNames()", "resolve.c"],
      ["sqlite3WalkExprNN()", "walk.c"],
      ["resolveExprStep()", "resolve.c", "cur"],
      ["lookupName()", "resolve.c"]
    ],
    file: "src/resolve.c : resolveExprStep() — case TK_ID / TK_DOT",
    fs: 12,
    lines: [
      ["    /* A column name:  ID  or  ID.ID  ... (원주석 요지) */", 2],
      ["    case TK_ID:", 0],
      ["    case TK_DOT: {", 0],
      ["      ...", 2],
      ["      if( pExpr->op==TK_ID ){", 0],
      ["        zDb = 0;  zTable = 0;   /* 단독 이름: b, a */", 0],
      ["        pRight = pExpr;", 0],
      ["      }else{   /* t.b — 점 뒤의 이름을 골라낸다 */", 2],
      ["        ...", 2],
      ["      }", 0],
      ["      return lookupName(pParse, zDb, zTable, pRight, pNC, pExpr);", 1],
      ["    }", 0]
    ],
    caption: "→ 예시 쿼리의 a·b 두 리프가 이 케이스로 들어와 lookupName으로 넘어간다 (명령어 아직 없음)"
  });
})();

(function () { // 15. T5 lookupName ① 후보 수집
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 해석", title: "lookupName ① — 후보 수집과 모호성 검사", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 4",
    stack: [
      ["resolveExprStep()", "resolve.c"],
      ["lookupName()", "resolve.c", "cur"],
      ["(SrcList 순회)", "내부 루프"]
    ],
    file: "src/resolve.c : lookupName() — 후보 수집 루프",
    fs: 12,
    lines: [
      ["  /* Start at the inner-most context ... (원주석 요지) */", 2],
      ["  assert( pNC && cnt==0 );", 0],
      ["  do{", 0],
      ["    SrcList *pSrcList = pNC->pSrcList;", 0],
      ["    if( pSrcList ){", 0],
      ["      for(i=0, pItem=pSrcList->a; i<pSrcList->nSrc; i++, pItem++){", 1],
      ["        pTab = pItem->pSTab;          /* 후보 테이블 */", 0],
      ["        ...  /* 모든 열 이름과 zCol 대조, 모호성 검사 */", 2],
      ["          cnt++;              /* 일치 개수 카운트 */", 1],
      ["          pMatch = pItem;     /* 마지막 일치 항목 기억 */", 1],
      ["      ...", 2]
    ],
    caption: "→ 예시: FROM 테이블 1개, 열 a·b 각 1곳 — cnt=1로 통과 (명령어 없음)"
  });
})();

(function () { // 16. T5 lookupName ② 번호 부여
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 해석", title: "lookupName ② — iTable·iColumn 기록", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 4",
    stack: [
      ["lookupName()", "resolve.c", "cur"],
      ["(일치 항목 확정)", "cnt==1"]
    ],
    file: "src/resolve.c : lookupName() — 번호 부여",
    fs: 12.5,
    lines: [
      ["          /* Substitute the rowid (column -1) for the PRIMARY KEY */", 2],
      ["          pExpr->iColumn = j==pTab->iPKey ? -1 : (i16)j;", 1],
      ["      ...", 2],
      ["      if( pMatch ){", 0],
      ["        pExpr->iTable = pMatch->iCursor;   /* 커서 번호 */", 1],
      ["        pExpr->y.pTab = pMatch->pSTab;     /* 테이블 포인터 */", 0],
      ["        pSchema = pExpr->y.pTab->pSchema;", 0],
      ["      }", 0],
      ["    ...", 2],
      ["  pExpr->op = eNewExprOp;    /* eNewExprOp = TK_COLUMN (다음 장) */", 1],
      ["  zErr = cnt==0 ? \"no such column\" : \"ambiguous column name\";", 0]
    ],
    caption: "→ 예시: b는 iColumn=1, a는 iPKey라 iColumn=-1(rowid 별칭) — 이 번호들이 곧 OP_Column의 p2"
  });
})();

(function () { // 17. T4 해석 전후 트리 비교 (대형 그림 ①)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "해석의 결과", title: "해석 전후 — 같은 트리, 다른 리프 (대형 그림 ①)", type: "T4 다이어그램" });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 1.5, w: 5.9, h: 0.44, rectRadius: 0.05, fill: { color: C.tint } });
  s.addText("해석 전 — 5주 파서 산출물 (이름뿐)", { x: M + 0.15, y: 1.5, w: 5.6, h: 0.44, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.85, y: 1.5, w: 5.9, h: 0.44, rectRadius: 0.05, fill: { color: "EAF7EF" } });
  s.addText("해석 후 — lookupName이 지나간 트리 (번호)", { x: 7.0, y: 1.5, w: 5.6, h: 0.44, fontSize: 13.5, bold: true, fontFace: KR, color: "1E5B33", valign: "middle", margin: 0 });
  selectTree(s, M + 0.1, 2.25, false, true);
  selectTree(s, 6.7, 2.25, true, true);
  lib.noteChip(s, M, 6.35, 11.4, "iTable=0은 커서 번호 — 실측 EXPLAIN의 OpenRead p1=0과 같은 수. iColumn=-1은 rowid 별칭(IPK) — 그래서 a는 OP_Rowid로 읽힌다.");
  s.addNotes("같은 트리를 두 판 나란히. 리프만 바뀐다: TK_ID+문자열 → TK_COLUMN+번호. u.zToken은 더 이상 쓰이지 않는다.");
})();

(function () { // 18. T3 TK_ID → TK_COLUMN
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "해석의 결과", title: "TK_ID → TK_COLUMN — 이름이 죽고 번호가 산다", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.6, w: 8.3, h: 3.9, fs: 13, file: "src/resolve.c : lookupName() — op 전환",
    lines: [
      ["static int lookupName(", 0],
      ["  ...", 2],
      ["){", 0],
      ["  int eNewExprOp = TK_COLUMN;   /* New value for pExpr->op on success */", 1],
      ["  ...", 2],
      ["  /* Initialize the node to no-match */", 0],
      ["  pExpr->iTable = -1;", 0],
      ["  ...", 2],
      ["  /* (성공적으로 일치를 찾은 뒤 함수 맨 끝에서) */", 2],
      ["  pExpr->op = eNewExprOp;      /* TK_ID → TK_COLUMN 전환 순간 */", 1],
      ["lookupname_end:", 0],
      ["  if( cnt==1 ){ ... /* 권한 검사 후 WRC_Prune 반환 */", 0]
    ]
  });
  lib.bullets(s, [
    "op 하나가 바뀌면 코드 생성기(후반)는 이름을 볼 일이 없다",
    "TK_COLUMN은 '해석 완료'라는 표식이기도 하다",
    "실패 시 op는 그대로 — 에러 메시지 확정"
  ], 9.2, 1.75, 3.55, 2.9, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.75, 8.3, "명령어 없음 — case TK_COLUMN(28장)이 이 결과를 소비");
})();

(function () { // 19. T2 여기서 드는 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "해석의 결과", title: "\"번호는 실행 전에 정해지는데, 테이블이 바뀌면?\"", type: "T2 개념" });
  s.addText("커서 0번, 1번 열 — 이 번호는\nprepare 시점의 스키마 기준이다", { x: M, y: 1.75, w: 8.2, h: 1.35, fontSize: 27, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "중간에 다른 연결이 테이블을 바꾸면(GRID 열 추가) 번호가 어긋날 수 있다",
    "SQLite의 답: 스키마 세대(iGeneration)·쿠키로 변경 감지 → 문을 다시 컴파일",
    "3주 sqlite3LockAndPrepare의 재시도 루프(rc==SQLITE_SCHEMA)가 바로 이 안전장치였다"
  ], M, 3.3, 8.0, 1.9, { fs: 15 });
  lib.card(s, 9.05, 1.85, 3.65, 3.3, C.ink, C.ink);
  s.addText("회수", { x: 9.33, y: 2.1, w: 3.1, h: 0.5, fontSize: 20, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("3주에 보고만 한\n재시도 루프의 이유가\n오늘 완성된다 —\n번호의 유효기간 =\n스키마 세대", { x: 9.33, y: 2.7, w: 3.1, h: 2.2, fontSize: 13, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

// ============================================================ T5 select.c (20~24)
(function () { // 20. T5 sqlite3Select 개관
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — select.c", title: "sqlite3Select 개관 — 1,000줄+ 오케스트레이터", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 3",
    stack: [
      ["sqlite3RunParser()", "tokenize.c"],
      ["(파서 액션)", "★parse.c"],
      ["sqlite3Select()", "select.c", "cur"],
      ["sqlite3SelectPrep()", "select.c"]
    ],
    file: "src/select.c : sqlite3Select() — 전반부",
    fs: 12.5,
    lines: [
      ["int sqlite3Select(", 0],
      ["  Parse *pParse,         /* The parser context */", 0],
      ["  Select *p,             /* The SELECT statement being coded */", 0],
      ["  SelectDest *pDest      /* What to do with the query results */", 0],
      ["){", 0],
      ["  WhereInfo *pWInfo;     /* Return from sqlite3WhereBegin() */", 0],
      ["  Vdbe *v;               /* The virtual machine under construction */", 1],
      ["  ExprList *pEList = 0;  /* List of columns to extract */", 0],
      ["  SrcList *pTabList;     /* List of tables to select from */", 0],
      ["  Expr *pWhere;          /* The WHERE clause. May be NULL */", 0],
      ["  v = sqlite3GetVdbe(pParse);   /* VDBE 프로그램 확보(OP_Init부터) */", 1],
      ["  sqlite3SelectPrep(pParse, p, 0);   /* 해석 위임 */", 0]
    ],
    caption: "→ 예시 쿼리가 받을 첫 명령어: OP_OpenRead(0,2) — 그러나 그 전에 해석이 먼저다"
  });
})();

(function () { // 21. T5 sqlite3SelectPrep
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — select.c", title: "sqlite3SelectPrep — 확장과 해석의 호출 지점", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 3",
    stack: [
      ["sqlite3Select()", "select.c"],
      ["sqlite3SelectPrep()", "select.c", "cur"],
      ["sqlite3SelectExpand()", "select.c"],
      ["sqlite3ResolveSelectNames()", "resolve.c"]
    ],
    file: "src/select.c : sqlite3SelectPrep()",
    fs: 13,
    lines: [
      ["void sqlite3SelectPrep(", 0],
      ["  Parse *pParse, Select *p, NameContext *pOuterNC", 0],
      ["){", 0],
      ["  ...", 2],
      ["  sqlite3SelectExpand(pParse, p);      /* ① * 펼치기(다음 장) */", 1],
      ["  if( pParse->nErr ) return;", 0],
      ["  sqlite3ResolveSelectNames(pParse, p, pOuterNC);  /* ② 해석 */", 1],
      ["  if( pParse->nErr ) return;", 0],
      ["  sqlite3SelectAddTypeInfo(pParse, p); /* ③ 칼럼 타입 확정 */", 0],
      ["}", 0]
    ],
    caption: "→ 예시 쿼리: * 없음(①통과) → ②에서 a·b가 번호로 → 이후 본체가 OP_OpenRead 등을 발행"
  });
})();

(function () { // 22. T5 selectExpander
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — select.c", title: "selectExpander — \"*\"를 열 목록으로 펼치기", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 3",
    stack: [
      ["sqlite3SelectPrep()", "select.c"],
      ["sqlite3SelectExpand()", "select.c"],
      ["selectExpander()", "select.c", "cur"],
      ["(walk 순회)", "walk.c"]
    ],
    file: "src/select.c : selectExpander()",
    fs: 12,
    lines: [
      ["** \"Expanding\" means to do the following:", 2],
      ["**   (1)  Assign VDBE cursor numbers to every FROM element", 2],
      ["**   (4)  Scan pEList looking for \"*\" / TABLE.* — expand each", 2],
      ["static int selectExpander(Walker *pWalker, Select *p){", 0],
      ["  ...", 2],
      ["  /* For every \"*\" in the column list, insert the names of", 0],
      ["  ** all columns in all tables. (원주석) */", 0],
      ["  for(k=0; k<pEList->nExpr; k++){", 0],
      ["    pE = pEList->a[k].pExpr;", 0],
      ["    if( pE->op==TK_ASTERISK ) break;   /* * 발견 */", 1],
      ["    if( pE->op==TK_DOT && pE->pRight->op==TK_ASTERISK ) break;", 1],
      ["  }", 0]
    ],
    caption: "→ 예시: SELECT b — * 없음. SELECT * 였다면 a,b 두 리프로 펼쳐진 뒤 해석된다"
  });
})();

(function () { // 23. T2 서브쿼리 평탄화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "서브쿼리 평탄화 — 이름만 (발췌 없음)", type: "T2 개념" });
  s.addText("SELECT ... FROM (SELECT ...)", { x: M, y: 1.75, w: 9.5, h: 0.6, fontSize: 26, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "FROM 안의 SELECT가 조건을 만족하면 상위 SELECT로 '흡수'된다 — 두 루프가 하나로",
    "조건(일부): 서브쿼리에 LIMIT/집계 없음, 상위가 단순 열 참조 등 — sqlite3FlattenSubquery()",
    "결과: 평탄화된 쪽이 더 적은 명령어 — 같은 의미, 다른 프로그램",
    "이 '모양 바꾸기' 전통이 9주 플래너(비용 기반 선택)로 이어진다"
  ], M, 2.75, 8.2, 2.6, { fs: 15, gap: 10 });
  lib.card(s, 9.15, 1.9, 3.55, 3.1, C.tint, C.lineC);
  s.addText("오늘 범위 밖", { x: 9.43, y: 2.15, w: 3.0, h: 0.45, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("평탄화 조건 판정은\n수십 조건의 조합 —\nselect.c에서 가장\n리팩터링이 잦은 곳.\n함수명으로만 기억하라", { x: 9.43, y: 2.7, w: 3.0, h: 2.0, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 24. T2 이 시점의 트리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "변형", title: "이 시점의 트리 — 실행 가능한 모양 완성", type: "T2 개념" });
  selectTree(s, 0.75, 1.8, true, true);
  lib.bullets(s, [
    "모든 이름이 번호로 환원 — TK_COLUMN(iTable·iColumn)",
    "*도 펼쳐지고, 서브쿼리도 (되면) 흡수됐다",
    "이제 남은 일은 '순회하며 명령어 뿌리기' — 코드 발행 단계",
    "3주 EXPLAIN의 9줄이 바로 이 트리의 번역물이다"
  ], 8.05, 2.0, 4.6, 2.9, { fs: 14.5, gap: 10 });
  lib.noteChip(s, M, 6.15, 11.4, "여기서부터 시점 이동: '트리를 어떻게 고치나' → '트리를 어떻게 명령어로 쓰나'");
})();

// ============================================================ T2/T5 코드 발행 (25~33)
(function () { // 25. T2 코드 생성기의 언어
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 발행", title: "코드 생성기의 언어 — 레지스터 기반 OP 명령어", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.55, w: 7.15, h: 4.35, title: "EXPLAIN SELECT b FROM t WHERE a = 2;  (3.54.1 실측, 9개)", fs: 12, lines: [
    ["addr  opcode         p1  p2  p3", 2],
    ["0     Init           0   7   0", 0],
    ["1     OpenRead       0   2   0", 0],
    ["2     Integer        2   1   0", 1],
    ["3     SeekRowid      0   6   1", 1],
    ["4     Column         0   1   2", 1],
    ["5     ResultRow      2   1   0", 0],
    ["6     Halt           0   0   0", 0],
    ["7     Transaction    0   0   1", 0],
    ["8     Goto           0   1   0", 0]
  ]});
  lib.bullets(s, [
    "레지스터 머신 — 피연산자 r1, r2는 번호일 뿐 (스택 없음)",
    "p1~p3 즉시값: 커서 번호·레지스터 번호·점프 주소",
    "3주에 통째로 봤던 이 표 — 오늘 이 한 줄 한 줄이 어디서 나오는지 본다"
  ], 8.1, 1.75, 4.6, 3.2, { fs: 14, gap: 10 });
  s.addText("하이라이트 3줄(Integer·SeekRowid·Column)이 오늘 후반의 추적 대상이다.", { x: M, y: 6.1, w: 11.4, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 26. T5 sqlite3ExprCode 진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 코드 발행", title: "sqlite3ExprCode 진입 — 큰 switch", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 6",
    stack: [
      ["sqlite3Select()", "select.c"],
      ["(WHERE 코드화)", "wherecode.c"],
      ["sqlite3ExprIfFalse()", "expr.c"],
      ["sqlite3ExprCode()", "expr.c", "cur"],
      ["sqlite3ExprCodeTarget()", "expr.c"]
    ],
    file: "src/expr.c : sqlite3ExprCode() → sqlite3ExprCodeTarget()",
    fs: 12.5,
    lines: [
      ["void sqlite3ExprCode(Parse *pParse, Expr *pExpr, int target){", 0],
      ["  ...", 2],
      ["  inReg = sqlite3ExprCodeTarget(pParse, pExpr, target);", 1],
      ["  if( inReg!=target ){", 0],
      ["    ...  sqlite3VdbeAddOp2(v, op, inReg, target);  /* 복사 */", 0],
      ["  }", 0],
      ["}", 0],
      ["", 0],
      ["int sqlite3ExprCodeTarget(Parse *pParse, Expr *pExpr, int target){", 0],
      ["  Vdbe *v = pParse->pVdbe;  /* The VM under construction */", 0],
      ["  op = pExpr->op;", 0],
      ["  switch( op ){  /* 노드 종류 = case 하나 — 이후 3장 */", 1]
    ],
    caption: "→ 예시 쿼리가 만드는 명령어: 이 switch가 r1=2(OP_Integer)과 r2=b(OP_Column)를 낸다"
  });
})();

(function () { // 27. T5 case TK_INTEGER
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 코드 발행", title: "case TK_INTEGER — 상수는 즉시 레지스터로", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 6",
    stack: [
      ["sqlite3ExprCodeTarget()", "expr.c", "cur"],
      ["case TK_INTEGER", "expr.c"],
      ["codeInteger()", "expr.c"]
    ],
    file: "src/expr.c : sqlite3ExprCodeTarget() — case TK_INTEGER",
    fs: 13,
    lines: [
      ["    case TK_INTEGER: {", 0],
      ["      codeInteger(pParse, pExpr, 0, target);", 1],
      ["      return target;", 0],
      ["    }", 0],
      ["", 0],
      ["/* codeInteger(): 값이 int 범위면 */", 2],
      ["static void codeInteger(Parse *pParse, Expr *pExpr, int negFlag, int iMem){", 0],
      ["  ...", 2],
      ["    sqlite3VdbeAddOp2(v, OP_Integer, value, iMem);", 1],
      ["  ...", 2],
      ["}", 0]
    ],
    caption: "→ 예시 쿼리: 리프 2가 이 길로 — OP_Integer 2 r1  (실측 EXPLAIN 2행)"
  });
})();

(function () { // 28. T5 case TK_COLUMN
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 코드 발행", title: "case TK_COLUMN — 해석 결과가 p1·p2로", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 6",
    stack: [
      ["sqlite3ExprCodeTarget()", "expr.c", "cur"],
      ["case TK_COLUMN", "expr.c"],
      ["sqlite3ExprCodeGetColumn()", "expr.c"]
    ],
    file: "src/expr.c : case TK_COLUMN → sqlite3ExprCodeGetColumnOfTable()",
    fs: 12,
    lines: [
      ["    case TK_COLUMN: {", 0],
      ["      int iTab = pExpr->iTable;      /* 해석이 부여한 커서 번호 */", 1],
      ["      iReg = sqlite3ExprCodeGetColumn(pParse, pExpr->y.pTab,", 0],
      ["                               pExpr->iColumn, iTab, target, ...);", 1],
      ["      return iReg;", 0],
      ["    }", 0],
      ["", 0],
      ["/* GetColumnOfTable(): 최종 발행 */", 2],
      ["  if( iCol<0 || iCol==pTab->iPKey ){", 0],
      ["    sqlite3VdbeAddOp2(v, OP_Rowid, iTabCur, regOut);", 1],
      ["  }else{", 0],
      ["    ...  sqlite3VdbeAddOp3(v, OP_Column, iTabCur, x, regOut);", 0],
      ["  }", 0]
    ],
    caption: "→ 예시: b는 OP_Column 0 1 r2 · a(iColumn=-1)는 OP_Rowid 0 r_a — EXPLAIN 4행·3행(a+1=3판)"
  });
})();

(function () { // 29. T5 case TK_EQ
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 코드 발행", title: "case TK_EQ — 좌우 재귀 후 비교 하나", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 6",
    stack: [
      ["sqlite3ExprCodeTarget()", "expr.c", "cur"],
      ["case TK_EQ", "expr.c"],
      ["좌: TK_COLUMN / 우: TK_INTEGER", "재귀 호출"]
    ],
    file: "src/expr.c : sqlite3ExprCodeTarget() — case TK_EQ",
    fs: 12,
    lines: [
      ["    case TK_LT: ... case TK_EQ: {   /* 비교 6종 공통 */", 2],
      ["      ...", 2],
      ["        r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft,  &regFree1);", 1],
      ["        r2 = sqlite3ExprCodeTemp(pParse, pExpr->pRight, &regFree2);", 1],
      ["        sqlite3VdbeAddOp2(v, OP_Integer, 1, inReg);", 0],
      ["        codeCompare(pParse, pLeft, pRight, op, r1, r2,", 0],
      ["            sqlite3VdbeCurrentAddr(v)+2, p5, ...);", 0],
      ["        /* codeCompare → OP_Eq/OP_Ne/OP_Lt ... 발행 */", 2],
      ["        sqlite3VdbeAddOp3(v, OP_ZeroOrNull, r1, inReg, r2);", 0],
      ["      }", 0],
      ["      break;", 0]
    ],
    caption: "→ 직진 번역이었다면 OP_Eq r_a, r1 — 실측에서는 where.c가 SeekRowid 1개로 합침(9주, 56장)"
  });
})();

(function () { // 30. T4 a = 2의 코드화 (대형 그림 ②)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 발행", title: "\"a = 2\"의 코드화 — 트리에서 명령어 3단 (대형 그림 ②)", type: "T4 다이어그램" });
  // 좌: 트리
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 1.62, w: 3.3, h: 0.5, rectRadius: 0.05, fill: { color: C.ink } });
  s.addText("pWhere : TK_EQ", { x: M, y: 1.62, w: 3.3, h: 0.5, align: "center", valign: "middle", fontSize: 14, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 0.15, y: 2.62, w: 1.45, h: 0.62, rectRadius: 0.05, fill: { color: "EAF7EF" }, line: { color: "3E9455", width: 1 } });
  s.addText("a\nTK_COLUMN iCol=-1", { x: M + 0.15, y: 2.66, w: 1.45, h: 0.56, align: "center", fontSize: 10, fontFace: MONO, color: "1E5B33", margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 1.75, y: 2.62, w: 1.45, h: 0.62, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.8 } });
  s.addText("2\nTK_INTEGER", { x: M + 1.75, y: 2.66, w: 1.45, h: 0.56, align: "center", fontSize: 10, fontFace: MONO, color: C.txt, margin: 0 });
  s.addShape(p.shapes.LINE, { x: M + 1.65, y: 2.12, w: -0.8, h: 0.5, line: { color: C.mut, width: 1.1 } });
  s.addShape(p.shapes.LINE, { x: M + 1.65, y: 2.12, w: 0.8, h: 0.5, line: { color: C.mut, width: 1.1 } });
  s.addText("해석을 마친 트리\n(17장 오른쪽 판)", { x: M, y: 3.4, w: 3.3, h: 0.55, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  // 우: 3단
  const steps = [
    ["1", "case TK_INTEGER", "OP_Integer  2, r1", "리프 2 → 상수 적재", "27장"],
    ["2", "case TK_COLUMN", "OP_Rowid  0, r_a", "a는 iColumn=-1 → rowid", "28장"],
    ["3", "sqlite3ExprIfFalse", "OP_Ne  r_a, r1 → L", "거짓이면 점프(다음 행)", "32장"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.62 + i * 1.32;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.55, y: y, w: 7.45, h: 1.12, rectRadius: 0.05, fill: { color: i === 2 ? "EAF7EF" : C.tint2 }, line: { color: i === 2 ? "3E9455" : C.lineC, width: i === 2 ? 1.1 : 0.7 }, shadow: lib.sh() });
    s.addText(st[0], { x: 4.75, y: y, w: 0.6, h: 1.12, fontSize: 26, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(st[1], { x: 5.45, y: y + 0.14, w: 2.6, h: 0.4, fontSize: 13, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[3], { x: 5.45, y: y + 0.58, w: 2.9, h: 0.4, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.25, y: y + 0.26, w: 2.85, h: 0.6, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(st[2], { x: 8.4, y: y + 0.26, w: 2.6, h: 0.6, fontSize: 12.5, bold: true, fontFace: MONO, color: HL4, valign: "middle", margin: 0 });
    s.addText(st[4], { x: 11.2, y: y + 0.26, w: 0.72, h: 0.6, fontSize: 11, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    if (i < 2) lib.arrowD(s, 8.05, y + 1.12, 0.2);
  });
  lib.noteChip(s, M, 5.75, 11.4, "실측 EXPLAIN(50장)에는 OP_Ne가 없다 — where.c가 'rowid=2'로 바로 OP_SeekRowid 1개로 합쳤다. 그 결정은 9주의 본무대.");
  s.addNotes("대표 그림: 직진 번역 3단. 트리의 모든 노드는 명령어 몇 개로 환산된다는 55장 메시지의 근거.");
})();

(function () { // 31. T5 TK_PLUS 비교
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 코드 발행", title: "TK_PLUS — 같은 이항 패턴의 확인", type: "T5 추적" });
  lib.trace(s, {
    step: "5 / 6",
    stack: [
      ["sqlite3ExprIfFalse()", "expr.c"],
      ["sqlite3ExprCodeTemp()", "expr.c"],
      ["sqlite3ExprCodeTarget()", "expr.c", "cur"],
      ["case TK_PLUS", "expr.c"]
    ],
    file: "src/expr.c : sqlite3ExprCodeTarget() — case TK_PLUS",
    fs: 12.5,
    lines: [
      ["    case TK_PLUS:", 0],
      ["    case TK_STAR:  case TK_MINUS:  case TK_REM:", 2],
      ["    case TK_BITAND: ... case TK_CONCAT: {", 2],
      ["      int addrIsNull;", 0],
      ["      assert( TK_PLUS==OP_Add );   testcase( op==TK_PLUS );", 1],
      ["      ...", 2],
      ["      r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft,  &regFree1);", 0],
      ["      r2 = sqlite3ExprCodeTemp(pParse, pExpr->pRight, &regFree2);", 0],
      ["      sqlite3VdbeAddOp3(v, op, r2, r1, target);   /* op==OP_Add */", 1],
      ["      ...", 2],
      ["      break;", 0],
      ["    }", 0]
    ],
    caption: "→ 예시(a+1=3): OP_Rowid(a) + OP_Integer(1) 선행 후 OP_Add r3 r2 r1 — 실측 3·4행"
  });
})();

(function () { // 32. T5 sqlite3ExprIfFalse
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 — 코드 발행", title: "sqlite3ExprIfFalse — 진릿값이 점프로", type: "T5 추적" });
  lib.trace(s, {
    step: "6 / 6",
    stack: [
      ["sqlite3Select()", "select.c"],
      ["sqlite3WhereBegin()", "where.c"],
      ["sqlite3ExprIfFalse()", "expr.c", "cur"],
      ["case TK_EQ", "expr.c"]
    ],
    file: "src/expr.c : sqlite3ExprIfFalse()",
    fs: 12,
    lines: [
      ["void sqlite3ExprIfFalse(Parse *pParse, Expr *pExpr,int dest,int jumpIfNull){", 0],
      ["  /*  pExpr->op=TK_EQ 이면  op=OP_Ne  (비교를 뒤집는다) */", 2],
      ["  op = ((pExpr->op+(TK_ISNULL&1))^1)-(TK_ISNULL&1);", 1],
      ["  ...", 2],
      ["    case TK_NE:", 0],
      ["    case TK_EQ: {", 0],
      ["      ...", 2],
      ["      r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft,  &regFree1);", 0],
      ["      r2 = sqlite3ExprCodeTemp(pParse, pExpr->pRight, &regFree2);", 0],
      ["      codeCompare(pParse, ..., op, r1, r2, dest, jumpIfNull, ...);", 1],
      ["      /* → OP_Ne r1, r2 → dest : 거짓(또는 NULL)이면 점프 */", 1]
    ],
    caption: "→ 예시(a+1=3): OP_Ne 4 8 1 — 실측 5행. WHERE 참거짓이 아니라 '점프 여부'로 번역된다"
  });
})();

(function () { // 33. T2 단락 평가
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 발행", title: "단락 평가 — AND/OR가 점프 하나로", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.6, w: 7.0, h: 3.15, title: "WHERE a=2 AND b='x'  — 개념 도식", fs: 12.5, lines: [
    ["OP_Ne  r_a, r2  → L_end   (a=2 거짓 → b 검사 생략)", 1],
    ["OP_Column ... OP_Ne r_b, r'x' → L_end", 0],
    ["  ... 본문 (ResultRow) ...", 0],
    ["L_end:  OP_Next ...", 0],
    ["-- OR는 반대 방향 두 점프로 같은 기법", 2]
  ]});
  lib.bullets(s, [
    "exprCodeTargetAndOr() — AND/OR는 값 계산이 아니라 제어흐름 번역",
    "왼쪽만으로 결정되면 오른쪽 서브트리의 명령어 자체를 건너뛴다",
    "트리 → 점프 그래프: 코드 생성기의 정수(精髓)"
  ], 8.0, 1.8, 4.7, 2.7, { fs: 14, gap: 10 });
  s.addText("예시 쿼리에는 AND/OR가 없다 — 시연 때 a=2 OR b='x'로 직접 확인 가능(예비 66장).", { x: M, y: 5.15, w: 11.4, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

// ============================================================ T3 발행 기반 (34~38)
(function () { // 34. T3 sqlite3VdbeAddOp3
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "발행 기반", title: "sqlite3VdbeAddOp3 — 명령어 1개 추가", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 4.35, fs: 12.5, file: "src/vdbeaux.c : sqlite3VdbeAddOp3()",
    lines: [
      ["int sqlite3VdbeAddOp3(Vdbe *p, int op, int p1, int p2, int p3){", 0],
      ["  int i;", 0],
      ["  VdbeOp *pOp;", 0],
      ["", 0],
      ["  i = p->nOp;", 0],
      ["  if( p->nOpAlloc<=i ){", 0],
      ["    return growOp3(p, op, p1, p2, p3);   /* aOp[] 배열 확장 */", 0],
      ["  }", 0],
      ["  p->nOp++;", 0],
      ["  pOp = &p->aOp[i];", 0],
      ["  pOp->opcode = (u8)op;      /* 명령어 종류 */", 1],
      ["  pOp->p1 = p1;  pOp->p2 = p2;   /* 피연산자 2개 */", 1],
      ["  pOp->p3 = p3;  pOp->p4.p = 0;  pOp->p4type = P4_NOTUSED;", 0],
      ["  return i;                  /* = 이 명령어의 주소 */", 1],
      ["}", 0]
    ]
  });
  lib.bullets(s, [
    "AddOp0/1/2/4는 전부 이 함수의 래퍼 — 발행 API의 심장",
    "반환값 i가 곧 점프 목적지 주소 (EXPLAIN addr 열)",
    "7주가 이 배열 aOp[]를 실행한다"
  ], 9.2, 1.7, 3.55, 3.2, { fs: 13, gap: 9 });
  cmdChip(s, M, 6.2, 8.3, "예시 9개 명령어 전부 — 예: AddOp2(OP_Integer,2,r1)");
})();

(function () { // 35. T3 레이블 시스템
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "발행 기반", title: "레이블 시스템 — 앞을 가리키는 점프의 2-pass", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.9, fs: 12.5, file: "src/vdbeaux.c : sqlite3VdbeMakeLabel() / sqlite3VdbeResolveLabel()",
    lines: [
      ["/*   Parse.aLabel[x]  Stores the address the x-th label resolves */", 2],
      ["int sqlite3VdbeMakeLabel(Parse *pParse){", 0],
      ["  return --pParse->nLabel;     /* 새 레이블 번호(음수) 발급 */", 1],
      ["}", 0],
      ["", 0],
      ["/* Resolve label \"x\" to be the address of the next instruction */", 2],
      ["void sqlite3VdbeResolveLabel(Vdbe *v, int x){", 0],
      ["  Parse *p = v->pParse;   int j = ADDR(x);", 0],
      ["  ...", 2],
      ["  }else{", 0],
      ["    assert( p->aLabel[j]==(-1) ); /* Labels resolved once */", 0],
      ["    p->aLabel[j] = v->nOp;        /* 다음 명령어 주소로 확정 */", 1],
      ["  }", 0],
      ["}", 0]
    ]
  });
  lib.bullets(s, [
    "점프는 '아직 없는 주소'로 먼저 발행된다",
    "AddOp2(OP_Ne,...) → MakeLabel → ... → ResolveLabel 순서",
    "마무리 때 aOp[]의 점프 피연산자에 주소를 역으로 채운다"
  ], 9.2, 1.7, 3.55, 3.2, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.75, 8.3, "OP_Ne·OP_Next의 점프 p2 — 시연 질문 ②의 답이 여기 있다");
})();

(function () { // 36. T3 레지스터 할당
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "발행 기반", title: "레지스터 할당 — GetTempReg과 pParse->nMem", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.6, fs: 12.5, file: "src/expr.c : sqlite3GetTempReg() / sqlite3GetTempRange()",
    lines: [
      ["/* Allocate a single new register ... */", 2],
      ["int sqlite3GetTempReg(Parse *pParse){", 0],
      ["  if( pParse->nTempReg==0 ){", 0],
      ["    return ++pParse->nMem;      /* 새 번호 발급 — 딱 이 한 줄 */", 1],
      ["  }", 0],
      ["  return pParse->aTempReg[--pParse->nTempReg];  /* 재활용 풀 */", 0],
      ["}", 0],
      ["", 0],
      ["int sqlite3GetTempRange(Parse *pParse, int nReg){", 0],
      ["  ...  i = pParse->nMem+1;  pParse->nMem += nReg;  /* 연속 n개 */", 0],
      ["]... /* ReleaseTempReg는 풀에 반납 — 문장 끝에 전부 회수 */", 2]
    ],
    caption: null
  });
  lib.bullets(s, [
    "스택 없는 머신 — 레지스터는 Parse.nMem이 세는 번호 하나",
    "임시 레지스터는 쓰고 바로 반납(풀링) — 번호 재사용",
    "실측 a+1=3의 r1~r5가 바로 이 번호들"
  ], 9.2, 1.7, 3.55, 3.0, { fs: 13, gap: 9 });
  lib.noteChip(s, M, 5.55, 8.3, "위치 주의: GetTempReg은 vdbeaux.c가 아니라 expr.c에 있다 (3.54.1 grep 실측) — 60장 버전 노트");
  cmdChip(s, M, 6.15, 8.3, "r1(OP_Integer), r2(OP_Rowid)… — 예시의 레지스터 번호가 이 함수에서 나온다");
})();

(function () { // 37. T3 sqlite3FinishCoding
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "발행 기반", title: "sqlite3FinishCoding — 머리와 꼬리를 부착", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 4.15, fs: 12, file: "src/build.c : sqlite3FinishCoding()",
    lines: [
      ["/* ... puts the finishing touches on the VDBE program (원주석) */", 2],
      ["void sqlite3FinishCoding(Parse *pParse){", 0],
      ["  ...", 2],
      ["  if( v ){", 0],
      ["    sqlite3VdbeAddOp0(v, OP_Halt);            /* 꼬리: 정지+커밋 */", 1],
      ["    /* OP_Init 은 이미 0번 주소에 있었다 (sqlite3VdbeCreate가 넣음) */", 2],
      ["    assert( pParse->nErr>0 || sqlite3VdbeGetOp(v,0)->opcode==OP_Init );", 0],
      ["    sqlite3VdbeJumpHere(v, 0);                /* OP_Init의 점프 확정 */", 1],
      ["    ...", 2],
      ["    sqlite3VdbeAddOp4Int(v,", 0],
      ["      OP_Transaction,                    /* Opcode */", 1],
      ["      iDb, DbMaskTest(pParse->writeMask,iDb),", 0],
      ["      pSchema->schema_cookie, pSchema->iGeneration);", 0],
      ["    ...", 2],
      ["  }", 0]
    ]
  });
  lib.bullets(s, [
    "3주의 미스터리 회수: Init·Transaction이 '마지막에' 생기는 이유",
    "OP_Transaction p3=스키마 쿠키 — 19장 재컴파일 질문의 실체",
    "문장 뒤집기: 몸통 먼저, 프롤로그는 나중에"
  ], 9.2, 1.7, 3.55, 3.2, { fs: 13, gap: 9 });
  cmdChip(s, M, 6.0, 8.3, "예시의 addr 0(Init→7), 7(Transaction), 8(Goto→1) — 전부 이 함수가 붙인다");
})();

(function () { // 38. T4 명령어 발행 지도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "발행 기반", title: "명령어 발행 지도 — ④가 쓰고 ⑤가 읽는다", type: "T4 다이어그램" });
  const cols = [
    ["④ 코드 생성기 (무엇을)", "select.c · expr.c\nresolve.c · build.c\nwhere.c(9주)", "'이 트리 노드는\n어떤 명령어인가'"],
    ["발행 API (어떻게)", "vdbeaux.c : AddOp3\nMakeLabel / ResolveLabel\nGetTempReg(expr.c)", "aOp[]에 한 칸씩\n피연산자까지 채워 넣기"],
    ["⑤ 산출물 (결과)", "Vdbe.aOp[] · aMem[]\napCsr[] (7주)\nnMem만큼 레지스터", "EXPLAIN이 인쇄하는\n그 프로그램"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.95, h = 3.3;
    lib.card(s, x, y, w, h, i === 1 ? C.ink : C.tint2, i === 1 ? C.ink : C.lineC);
    s.addText(c[0], { x: x + 0.24, y: y + 0.22, w: w - 0.48, h: 0.6, fontSize: 14.5, bold: true, fontFace: KR, color: i === 1 ? C.codeHl : C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.24, y: y + 0.95, w: w - 0.48, h: 1.3, fontSize: 12, fontFace: MONO, color: i === 1 ? C.codeTx : C.pri, lineSpacingMultiple: 1.25, margin: 0 });
    s.addText(c[2], { x: x + 0.24, y: y + 2.35, w: w - 0.48, h: 0.8, fontSize: 12, fontFace: KR, color: i === 1 ? C.lmut : C.mut, lineSpacingMultiple: 1.2, margin: 0 });
    if (i < 2) lib.arrowR(s, x + w + 0.03, y + 1.6, 0.14);
  });
  s.addText("발행 API는 ④→⑤의 단방향 문 — 7주 VDBE는 이 배열을 실행만 한다 (계층 규칙 2주 회수).", { x: M, y: 5.6, w: 11.5, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("함수명·파일명은 3.54.1 기준", { x: 9.0, y: 6.05, w: 3.0, h: 0.3, align: "right", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
})();

// ============================================================ 예비·심화 (39~48)
(function () { // 39. 심화 ORDER BY
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — ORDER BY의 코드화 (실측)", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.55, w: 7.15, h: 4.2, title: "EXPLAIN SELECT b FROM t ORDER BY b;  (실측 17행 중 핵심)", fs: 12, lines: [
    ["1     SorterOpen     1   3   0    k(1,B)", 1],
    ["3     Rewind        0   8   0", 0],
    ["4       Column      0   1   1", 0],
    ["5       MakeRecord  1   1   3", 0],
    ["6       SorterInsert 1   3   1", 1],
    ["7     Next         0   4   0", 0],
    ["8     OpenPseudo   2   4   3", 0],
    ["9     SorterSort   1   14  0", 1],
    ["10      SorterData ...  Column ... ResultRow", 0],
    ["13    SorterNext   1   10  0", 0]
  ]});
  lib.bullets(s, [
    "정렬 = 2단 루프: 수집(SorterInsert) → 재생(SorterSort)",
    "Sorter* 명령어군 — 7주에 case로 다시 만난다",
    "커서 2(OpenPseudo)는 '정렬된 가짜 테이블'"
  ], 8.1, 1.75, 4.6, 3.0, { fs: 13.5, gap: 9 });
  cmdChip(s, M, 6.0, 7.15, "Sorter* 4종 — pushOntoSorter가 뿌린다");
})();

(function () { // 40. 심화 LIMIT
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — LIMIT의 코드화 (실측)", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.55, w: 7.15, h: 3.4, title: "EXPLAIN SELECT b FROM t LIMIT 1;  (실측)", fs: 12, lines: [
    ["1     Integer      1   1   0    r[1]=1; LIMIT counter", 1],
    ["3     Rewind       0   8   0", 0],
    ["4       Column     0   1   2", 0],
    ["5       ResultRow  2   1   0", 0],
    ["6       DecrJumpZero 1  8   0   if (--r[1])==0 goto 8", 1],
    ["7     Next        0   4   0", 0]
  ]});
  lib.bullets(s, [
    "LIMIT 카운터 = 레지스터 하나(r1) + 감소 점프 한 명령어",
    "DecrJumpZero — '감소시키고 0이면 점프'의 복합 명령",
    "작은 기능일수록 명령어 1~2개로 떨어지는 규칙"
  ], 8.1, 1.75, 4.6, 2.6, { fs: 13.5, gap: 9 });
  cmdChip(s, M, 5.3, 7.15, "OP_Integer(카운터 초기화) + OP_DecrJumpZero — 32장 점프 패턴의 변주");
})();

(function () { // 41. 심화 IS NULL
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — IS NULL은 점프 3개의 조립품", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.3, fs: 12.5, file: "src/expr.c : sqlite3ExprCodeTarget() — case TK_ISNULL / TK_NOTNULL",
    lines: [
      ["    case TK_ISNULL:", 0],
      ["    case TK_NOTNULL: {", 0],
      ["      ...", 2],
      ["      sqlite3VdbeAddOp2(v, OP_Integer, 1, target);", 0],
      ["      r1 = sqlite3ExprCodeTemp(pParse, pExpr->pLeft, &regFree1);", 0],
      ["      addr = sqlite3VdbeAddOp1(v, op, r1);", 1],
      ["      sqlite3VdbeAddOp2(v, OP_Integer, 0, target);", 0],
      ["      sqlite3VdbeJumpHere(v, addr);      /* 점프 목적지 확정 */", 1],
      ["      break;", 0],
      ["    }", 0]
    ]
  });
  lib.bullets(s, [
    "참(1) 적재 → 검사 점프 → 거짓(0) 적재 — 3장의 조립",
    "JumpHere = ResolveLabel의 즉석 버전",
    "불리언이 곧 정수 1/0임을 코드가 보여준다"
  ], 9.2, 1.7, 3.55, 2.9, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.3, 8.3, "OP_Integer 1 / OP_IsNull→ / OP_Integer 0 — 점프가 값을 '선택'한다");
})();

(function () { // 42. 심화 CASE WHEN
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — CASE WHEN은 레이블의 직렬 (실측)", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.6, w: 7.3, h: 3.3, title: "EXPLAIN SELECT CASE WHEN a>1 THEN b ELSE 'x' END FROM t;", fs: 11.5, lines: [
    ["3     Rowid        0   2   0    r[2]=t.rowid", 0],
    ["4     Le           3   7   2    if r[2]<=r[3] goto 7", 1],
    ["5     Column       0   1   1    r[1]= cursor 0 column 1", 0],
    ["6     Goto         0   8   0", 1],
    ["7     String8      0   1   0    r[1]='x'", 0],
    ["8     ResultRow    1   1   0", 0],
    ["-- THEN 가지와 ELSE 가지가 같은 r1에 쓴다", 2]
  ]});
  lib.bullets(s, [
    "WHEN마다 비교 점프 + 결과 적재, 마지막 ELSE가 기본값",
    "모든 가지가 '같은 target 레지스터'에 쓴다 — 점프가 값 선택",
    "가장 트리다운 구조가 가장 점프다운 번역이 된다"
  ], 8.25, 1.8, 4.45, 2.8, { fs: 13.5, gap: 9 });
})();

(function () { // 43. 심화 ROWID 별칭
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — iColumn = -1, rowid 별칭의 정체", type: "T2 개념" });
  s.addText("a = 2  →  SeekRowid, Rowid", { x: M, y: 1.7, w: 9.5, h: 0.65, fontSize: 28, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "INTEGER PRIMARY KEY 열은 실제 열로 저장되지 않는다 — rowid의 별칭",
    "그래서 lookupName: iColumn = j==pTab->iPKey ? -1 : j (16장)",
    "그래서 ExprCodeTarget: iCol<0이면 OP_Column 대신 OP_Rowid (28장)",
    "B-Tree 리프 셀에서 a의 값은 '키'가 아니라 '값'으로 저장 (10주)"
  ], M, 2.6, 8.0, 2.5, { fs: 14.5, gap: 9 });
  lib.card(s, 9.0, 1.9, 3.7, 3.2, "EAF7EF", "3E9455");
  s.addText("하나의 사실이\n4개 주차를 관통한다", { x: 9.28, y: 2.2, w: 3.2, h: 1.2, fontSize: 16, bold: true, fontFace: KR, color: "1E5B33", lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("6주 해석·코드화\n9주 whereShortCut\n10주 셀 포맷", { x: 9.28, y: 3.5, w: 3.2, h: 1.3, fontSize: 13.5, fontFace: MONO, color: "1E5B33", lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 44. 심화 모호성 에러
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 실패 경로: no such column / ambiguous", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.15, fs: 12.5, file: "src/resolve.c : lookupName() — 에러 확정",
    lines: [
      ["    zErr = cnt==0 ? \"no such column\" : \"ambiguous column name\";", 1],
      ["    if( zDb ){", 0],
      ["      sqlite3ErrorMsg(pParse, \"%s: %s.%s.%s\", zErr, zDb, zTab, zCol);", 0],
      ["    }else if( cnt==0 && ExprHasProperty(pRight,EP_DblQuoted) ){", 0],
      ["      sqlite3ErrorMsg(pParse, \"%s: \\\"%s\\\" - should this be a\"", 0],
      ["                    \" string literal in single-quotes?\", zErr, zCol);", 0],
      ["    }else{", 0],
      ["      sqlite3ErrorMsg(pParse, \"%s: %s\", zErr, zCol);", 0],
      ["    }", 0],
      ["    return WRC_Abort;", 0]
    ]
  });
  lib.bullets(s, [
    "cnt=0 → no such column, cnt>1 → ambiguous",
    "쌍따옴표 실수(\"x\") 전용 안내까지 — 친절한 에러의 사례",
    "해석 단계 에러는 명령어 0개 — VDBE는 아예 안 생김"
  ], 9.2, 1.7, 3.55, 2.7, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.15, 8.3, "없음 — 에러는 코드 생성 이전에 차단된다 (이것이 해석이 앞서는 이유)");
})();

(function () { // 45. 심화 SELECT 별칭
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — SELECT 목록 별칭을 WHERE에서 쓰면", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.0, h: 2.35, title: "비표준 확장의 실체", fs: 12.5, lines: [
    ["SELECT a+b AS x FROM t WHERE x<10;", 1],
    ["-- 표준 SQL: 에러. SQLite: 허용(하위호환 유지)", 0],
    ["-- 단 매번 sqlite3_log()에 경고를 남긴다", 2]
  ]});
  lib.bullets(s, [
    "lookupName이 cnt==0일 때 SELECT 목록의 별칭(zAs)을 마지막으로 뒤진다",
    "찾으면 그 Expr 트리로 '통째로 치환' — 복사가 아니라 대체",
    "\"goofy extension\"이라는 원문 주석 — 저자 스스로의 경고"
  ], M, 4.3, 7.0, 1.9, { fs: 14, gap: 8 });
  lib.card(s, 8.0, 1.85, 4.7, 3.5, C.tint, C.lineC);
  s.addText("왜 이런 확장이\n위험한가", { x: 8.28, y: 2.1, w: 4.1, h: 0.85, fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.15, margin: 0 });
  s.addText("x는 '행마다 계산되는 식'이지\n저장된 열이 아니다 —\nWHERE 시점 평가 순서를\n프로그래머가 착각하기 쉽다.\n표준이 금지하는 이유.", { x: 8.28, y: 3.05, w: 4.1, h: 2.0, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 46. 심화 재컴파일
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 문은 언제 다시 컴파일되나", type: "T2 개념" });
  const flow = [
    ["문 실행 중", "다른 연결이\n스키마 변경", "OP_Transaction p3의\n쿠키와 불일치 발견"],
    ["SQLITE_SCHEMA\n반환", "sqlite3_step이\n에러 코드 전달", "LockAndPrepare의\n재시도 루프가 접수"],
    ["재해석·재발행", "lookupName부터\n전부 다시", "같은 SQL, 새 번호 —\n보통 수 밀리초"]
  ];
  flow.forEach(function (row, i) {
    row.forEach(function (cell, j) {
      if (j === 0) {
        const x = M + i * 4.0, y = 2.3, w = 3.5, h = 1.9;
        s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: i === 2 ? "EAF7EF" : C.tint2 }, line: { color: i === 2 ? "3E9455" : C.lineC, width: i === 2 ? 1.1 : 0.7 }, shadow: lib.sh() });
        s.addText(cell, { x: x + 0.18, y: y + 0.16, w: w - 0.36, h: 0.5, fontSize: 13.5, bold: true, fontFace: KR, color: i === 2 ? "1E5B33" : C.txt, margin: 0 });
        s.addText(row[1], { x: x + 0.18, y: y + 0.75, w: w - 0.36, h: 0.5, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
        s.addText(row[2], { x: x + 0.18, y: y + 1.28, w: w - 0.36, h: 0.55, fontSize: 11, fontFace: MONO, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
        if (i < 2) lib.arrowR(s, x + w + 0.03, y + 0.95, 0.42);
      }
    });
  });
  s.addText("prepare_v2 사용자는 이 루프를 못 본다 — 라이브러리가 알아서 재준비한다(3주 안내 회수).", { x: M, y: 4.75, w: 11.5, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 47. 예비 FAQ 1
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — \"왜 IR을 만들고 최적화 안 하냐\" (FAQ)", type: "T2 개념" });
  s.addText("Q. 다른 엔진처럼 AST → IR →\n최적화 → 코드 순으로 가면 안 되나?", { x: M, y: 1.8, w: 9.6, h: 1.3, fontSize: 24, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
  lib.bullets(s, [
    "SQLite는 '파싱 중 코드 생성 병행'(5주) — Parse 객체가 그 다리",
    "대가: 최적화 단계가 없어 보이지만 — 사실 오늘 그 자리에서 일어났다",
    "where.c가 매 문장마다 비용을 계산해 명령어 모양을 결정 (9주)",
    "설계 선택: 임베디드 지연 최소화 — prepare가 빨라야 한다"
  ], M, 3.35, 8.2, 2.3, { fs: 14.5, gap: 9 });
  lib.card(s, 9.2, 1.9, 3.5, 3.3, C.ink, C.ink);
  s.addText("논쟁거리", { x: 9.48, y: 2.15, w: 3.0, h: 0.45, fontSize: 16, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("최근 버전의 SQLite도\n일부 '재작성 패스'를\n도입 중 — 세대별\n차이를 버전 노트로\n확인하는 습관", { x: 9.48, y: 2.7, w: 3.0, h: 2.2, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 48. 예비 FAQ 2
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — \"레지스터는 몇 개까지?\" (FAQ)", type: "T2 개념" });
  s.addText("제한 없음 — 필요한 만큼", { x: M, y: 1.75, w: 9.0, h: 0.9, fontSize: 34, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "레지스터 = aMem[] 배열의 인덱스 — pParse->nMem이 최대치를 기억 (36장)",
    "물리 레지스터가 아니라 메모리 셀 — '레지스터 머신'은 명령어 형식의 이름",
    "임시 레지스터는 풀링으로 재사용 — 긴 식도 번호 몇 개로 충분",
    "시연 질문 ①의 예비 답: Vdbe.aMem이 문장당 할당, nMem개"
  ], M, 3.0, 8.1, 2.4, { fs: 15, gap: 10 });
  lib.termCard(s, { x: 9.1, y: 1.9, w: 3.6, h: 2.6, title: "눈으로 확인", fs: 12, lines: [
    ["sqlite> SELECT 1,2,3,4,5;", 0],
    ["-- ResultRow r1..r5", 1],
    ["-- 시연 때 같이 세어본다", 2]
  ]});
})();

// ============================================================ T6 시연 (49~55)
(function () { // 49. 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 목표 — a=2를 해부하고 식을 바꿔 본다", type: "T6 시연" });
  s.addText("EXPLAIN으로 오늘의 3단(Integer·Rowid·비교점프)을\n눈으로 짚고, WHERE를 a+1=3으로 바꿔 비교한다", { x: M, y: 1.75, w: 10.5, h: 1.5, fontSize: 25, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.15, margin: 0 });
  const steps = [["①", "EXPLAIN a=2", "9개 명령어 — 3행 지목"], ["②", "EXPLAIN a+1=3", "14개 — 나란히 비교"], ["③", ".eqp on + 실행", "계획과 결과 연결"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95, y = 3.55, h = 1.9;
    lib.card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(st[0], { x: x + 0.24, y: y + 0.2, w: 0.8, h: 0.55, fontSize: 24, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 0.82, w: w - 0.48, h: 0.42, fontSize: 14.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 1.28, w: w - 0.48, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("터미널 15분 · 캡처는 슬라이드에 내장(3.54.1 실측) — 현장은 대조 확인용", { x: M, y: 5.75, w: 11, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("큐시트: 예시 테이블은 CREATE/INSERT 3줄 미리 실행. EXPLAIN 캡처 2종은 슬라이드 50·51에 있음 — 터미널 실패 시 그대로 진행.");
})();

(function () { // 50. T6 명령①
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령 1/3", title: "EXPLAIN a=2 — 오늘의 3행을 지목한다", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.55, w: 7.6, h: 4.3, title: "sqlite> EXPLAIN SELECT b FROM t WHERE a = 2;   (3.54.1 실측)", fs: 12, lines: [
    ["addr  opcode         p1  p2  p3", 2],
    ["0     Init           0   7   0", 0],
    ["1     OpenRead       0   2   0     root=2; t", 0],
    ["2     Integer        2   1   0     r[1]=2", 1],
    ["3     SeekRowid      0   6   1     intkey=r[1]", 1],
    ["4     Column         0   1   2     r[2]=col 1", 1],
    ["5     ResultRow      2   1   0", 0],
    ["6     Halt           0   0   0", 0],
    ["7     Transaction    0   0   1", 0],
    ["8     Goto           0   1   0", 0]
  ]});
  lib.bullets(s, [
    "Integer — 27장 case TK_INTEGER 그대로",
    "Column — 28장 case TK_COLUMN (b=iColumn 1)",
    "SeekRowid — where.c가 a=2를 rowid 직행으로 합친 흔적(9주 예고)",
    "Init·Transaction·Goto — FinishCoding이 붙인 머리(37장)"
  ], 8.55, 1.75, 4.15, 3.4, { fs: 13, gap: 8 });
  s.addNotes("지목 동작: 하이라이트 3행을 손으로 짚으며 각각 27·28·30장 함수로 되돌아가 설명. EQP는 53장에서.");
})();

(function () { // 51. T6 명령② 나란히
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령 2/3", title: "a=2 vs a+1=3 — 나란히 비교", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.5, w: 5.75, h: 4.55, title: "WHERE a = 2   (9개)", fs: 10.5, lines: [
    ["0  Init        0  7  0", 0],
    ["1  OpenRead    0  2  0", 0],
    ["2  Integer     2  1  0", 1],
    ["3  SeekRowid   0  6  1", 1],
    ["4  Column      0  1  2", 1],
    ["5  ResultRow   2  1  0", 0],
    ["6  Halt        0  0  0", 0],
    ["7  Transaction 0  0  1", 0],
    ["8  Goto        0  1  0", 0]
  ]});
  lib.termCard(s, { x: 6.55, y: 1.5, w: 6.15, h: 4.55, title: "WHERE a + 1 = 3   (14개)", fs: 10.5, lines: [
    ["0  Init        0  10 0", 0],
    ["1  OpenRead    0  2  0", 0],
    ["2  Rewind      0  9  0", 1],
    ["3    Rowid      0  2  0", 1],
    ["4    Add        3  2  1", 1],
    ["5    Ne         4  8  1", 1],
    ["6    Column     0  1  5", 0],
    ["7    ResultRow  5  1  0", 0],
    ["8  Next        0  3  0", 1],
    ["9  Halt        0  0  0", 0],
    ["10 Transaction 0  0  1", 0],
    ["11 Integer     1  3  0", 0],
    ["12 Integer     3  4  0", 0],
    ["13 Goto        0  1  0", 0]
  ]});
  s.addText("차이 한 줄: 이항식은 루프(Rewind..Next) 안에서 매 행 Add·Ne — 같은 결과 'world'를 5개 명령어 더 써서 얻는다.", { x: M, y: 6.2, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("a+1=3 지목: Rowid=case TK_COLUMN(43장 별칭), Add=TK_PLUS(31장), Ne=IfFalse(32장), 상수 1·3은 Init쪽(11·12)으로 끌어올림 — 상수 접기 관찰 포인트.");
})();

(function () { // 52. T6 기대 출력
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "기대 출력 요약 — 무엇이 늘고 무엇이 바뀌나", type: "T6 시연" });
  const rows = [
    ["명령어 수", "9개", "14개 (+5)", "이항식 = 루프 3형제(Rewind·Next) 추가"],
    ["탐색 방법", "SeekRowid 1번", "Rewind+Next 전체 스캔", "플래너가 rowid 단축을 못 씀(9주)"],
    ["산술", "없음", "OP_Add r[1]=r[3]+r[2]", "31장 case TK_PLUS 실물"],
    ["비교", "없음(OP_Eq도 없음)", "OP_Ne 4 8 1", "32장 IfFalse — TK_EQ를 뒤집어 Ne"],
    ["상수", "r[1]=2 한 개", "1·3이 addr 11·12로 이동", "상수 접기 — 실행 1회로 끝냄"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.7 + i * 0.86;
    lib.card(s, M, y, 11.4, 0.72, i % 2 ? C.tint2 : "FFFFFF", C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 1.7, h: 0.72, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.0, y: y, w: 2.6, h: 0.72, fontSize: 12, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 4.7, y: y, w: 2.9, h: 0.72, fontSize: 12, bold: true, fontFace: MONO, color: "1E5B33", valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 7.7, y: y, w: 3.5, h: 0.72, fontSize: 11, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("27~29·31·32장의 발췌가 오른쪽 열에서 전부 실물로 등장 — 슬라이드와 터미널 대조로 마무리.", { x: M, y: 6.15, w: 11.5, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("네트워크/터미널 실패 대비: 이 표와 50·51장 캡처만으로 시연 목표 달성. 실측 날짜 2026-11-08, 3.54.1.");
})();

(function () { // 53. T6 명령③ .eqp
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령 3/3", title: "명령 ③ — .eqp on : 계획과 실행을 한 화면에", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.6, w: 7.6, h: 4.1, title: "sqlite> .eqp on   (3.54.1 실측)", fs: 12, lines: [
    ["sqlite> .eqp on", 0],
    ["sqlite> SELECT b FROM t WHERE a = 2;", 0],
    ["--QUERY PLAN--", 2],
    ["`--SEARCH t USING INTEGER PRIMARY KEY (rowid=?)", 1],
    ["world", 1],
    ["sqlite> SELECT b FROM t WHERE a + 1 = 3;", 0],
    ["--QUERY PLAN--", 2],
    ["`--SCAN t", 1],
    ["world", 1]
  ]});
  lib.bullets(s, [
    "EQP는 '요약' — SEARCH/SCAN 두 단어로 오늘 차이를 압축",
    "SEARCH ... INTEGER PRIMARY KEY = rowid 직행의 공식 명칭",
    "SCAN = 전체 훑기 — 9주에 이 두 단어의 결정 과정을 읽는다",
    "두 쿼리의 결과가 같은 'world'임도 확인 — 의미 동일, 비용 상이"
  ], 8.55, 1.8, 4.15, 3.2, { fs: 13, gap: 8 });
  s.addNotes("마무리 동작: 같은 결과, 다른 프로그램 — '같은 SQL, 다른 명령어 배열'이 9주 주제의 예고편임을 말해준다.");
})();

(function () { // 54. T6 돌아와서 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문", type: "T6 시연" });
  const qs = [
    ["Q1", "레지스터는 몇 개까지 쓸 수 있나?", "제한 없음 — nMem이 필요한 만큼. 임시 레지스터는 풀링 재사용 (36장·48장)"],
    ["Q2", "점프 대상은 왜 나중에 정해지나?", "앞으로 점프는 아직 없는 주소를 가리킨다 — MakeLabel 발급, ResolveLabel 확정, FinishCoding에서 일괄 채움 (35·37장)"],
    ["Q3", "a=2에 OP_Eq는 왜 없나?", "where.c가 'rowid=2'로 바로 SeekRowid로 합쳤다 — 비교 자체가 사라진 것. 9주 본무대 (56장)"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.9 + i * 1.45;
    lib.card(s, M, y, 11.4, 1.25, i === 2 ? "EAF7EF" : C.tint2, i === 2 ? "3E9455" : C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 0.9, h: 1.25, fontSize: 24, bold: true, fontFace: MONO, color: i === 2 ? "3E9455" : C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.3, y: y + 0.16, w: 9.8, h: 0.5, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.3, y: y + 0.66, w: 9.9, h: 0.5, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("Q2가 이 주의 구조적 핵심 — 2-pass 링커를 미니로 겪는다. Q3은 9주 첫 슬라이드로 이어질 '지난주가 넘겨준 것' 후보.");
})();

(function () { // 55. T6 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 정리 — 트리의 모든 노드는 명령어 몇 개", type: "T6 시연" });
  s.addText("\"트리의 모든 노드는 명령어 몇 개로 환산된다\"", { x: M, y: 1.85, w: 10.5, h: 0.85, fontSize: 29, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "리프(상수·열)는 각각 1개 — OP_Integer·OP_Column/Rowid",
    "이항 노드는 자식 2개의 결과 + 자기 명령어 1개 — OP_Add·OP_Ne",
    "WHERE는 값이 아니라 점프로 — 조각들이 레이블로 엮인다",
    "식 하나를 바꿨을 뿐인데 프로그램 모양 전체가 바뀌었다(9개→14개)"
  ], M, 3.0, 9.2, 2.2, { fs: 15, gap: 10 });
  lib.card(s, 10.05, 1.95, 2.65, 3.2, C.ink, C.ink);
  s.addText("직접 해보기", { x: 10.3, y: 2.2, w: 2.2, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("WHERE b='world'\nWHERE a>0\n각각 EXPLAIN하고\n오늘 발췌로 설명해 보라\n— 차주 과제 후보", { x: 10.3, y: 2.7, w: 2.25, h: 2.2, fontSize: 11.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 56. T2 WHERE 절의 남은 문제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "연결", title: "남은 문제 — 같은 WHERE, 두 개의 프로그램", type: "T2 개념" });
  s.addText("\"a=2를 rowid 직행으로 쓸까, 전체 스캔으로 쓸까\"\n— 이 결정은 누가 언제 했나?", { x: M, y: 1.8, w: 10.5, h: 1.3, fontSize: 25, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
  lib.bullets(s, [
    "표면적 답: '아직 안 정했다, 9주에 한다' — 그런데 오늘 이미 증거를 봤다",
    "a=2 → SeekRowid 1번 vs a+1=3 → Rewind..Next 루프: 결정이 이미 명령어 모양에 새겨 있다",
    "즉 결정은 코드 생성 '안에서' 일어난다 — sqlite3Select가 부르는 sqlite3WhereBegin(where.c)",
    "9주는 그 안으로 들어가 후보·비용·선택을 읽는 주차다"
  ], M, 3.35, 9.3, 2.3, { fs: 14.5, gap: 9 });
  lib.noteChip(s, M, 5.95, 10.3, "9주 4번 장 '지난주가 넘겨준 것'의 재료 — 오늘 EXPLAIN 2종 캡처가 곧 그 답이다.");
})();

// ============================================================ T7 정리 (57~60)
(function () { // 57. 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const ks = [
    ["1", "해석은 이름을 번호로 바꾼다 — lookupName이 iTable·iColumn을 기록하고 TK_ID를 TK_COLUMN으로 바꾼다"],
    ["2", "코드 생성은 트리를 명령어로 뿌린다 — 리프는 1개, 이항은 재귀+1개, WHERE는 점프로"],
    ["3", "레지스터와 레이블이 코드 생성기의 하드웨어다 — nMem 번호와 2-pass 주소 확정"]
  ];
  ks.forEach(function (k, i) {
    const y = 1.95 + i * 1.5;
    s.addText(k[0], { x: M, y: y, w: 0.85, h: 1.2, fontSize: 46, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(k[1], { x: M + 1.05, y: y + 0.08, w: 10.6, h: 1.05, fontSize: 18, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 2) s.addShape(p.shapes.LINE, { x: M + 1.05, y: y + 1.32, w: 10.6, h: 0, line: { color: C.lineC, width: 0.75 } });
  });
})();

(function () { // 58. 다음 주 예고 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — ⑤ VDBE", type: "T7 정리", dark: true });
  s.addText("7주 — 이 명령어를\n누가 실행하나", { x: M, y: 1.9, w: 9, h: 1.6, fontSize: 36, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.08, margin: 0 });
  s.addText("오늘 만든 9줄짜리 프로그램의 한 줄 한 줄이\nsqlite3VdbeExec의 case 하나다.", { x: M, y: 3.7, w: 9.4, h: 0.95, fontSize: 16, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.3, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.95, w: 5.9, h: 0.62, rectRadius: 0.06, fill: { color: C.inkCard }, line: { color: C.acc, width: 1 } });
  s.addText("gdb로 OP 한 개씩 aMem의 변화를 본다", { x: M + 0.25, y: 4.95, w: 5.5, h: 0.62, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
  s.addText("07", { x: 9.4, y: 1.3, w: 3.3, h: 4.0, fontSize: 200, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("P2의 마지막 본계층. 7주 준비물: -O0 빌드(1주 카드)와 week07.gdb.");
})();

(function () { // 59. 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것 — 다음 주까지", type: "T7 정리" });
  const rs = [
    ["src/resolve.c", "lookupName() 하나만 — 오늘 15·16장 코드를 옆에 두고", "필수"],
    ["src/expr.c", "sqlite3ExprCodeTarget()의 switch — case 5개만 골라", "필수"],
    ["src/vdbeaux.c", "sqlite3VdbeAddOp3() 25줄 — 발행 API의 전부", "권장"]
  ];
  rs.forEach(function (r, i) {
    const y = 1.95 + i * 1.3;
    lib.card(s, M, y, 11.4, 1.1, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y + 0.12, w: 6.5, h: 0.45, fontSize: 15, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 0.3, y: y + 0.6, w: 8.5, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 9.9, y: y + 0.33, w: 1.15, h: 0.44, rectRadius: 0.05, fill: { color: i < 2 ? C.accSoft : C.tint } });
    s.addText(r[2], { x: M + 9.9, y: y + 0.33, w: 1.15, h: 0.44, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: i < 2 ? "9A5B08" : C.pri, margin: 0 });
  });
})();

(function () { // 60. 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — 이 덱의 발췌와 함수 위치", type: "T7 정리" });
  s.addText("모든 발췌·출력은 SQLite 3.54.1에서 grep·실행으로 확인 (함수명 기준 발췌 원칙)", { x: M, y: 1.75, w: 11.5, h: 0.4, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  lib.termCard(s, { x: M, y: 2.35, w: 7.3, h: 2.75, title: "제작 검증 (grep 결과)", fs: 12, lines: [
    ["$ git grep -n \"static int lookupName(\" src/resolve.c", 0],
    ["resolve.c:278", 1],
    ["$ git grep -n \"resolveExprStep\\|selectExpander\" src/*.c", 0],
    ["resolve.c:995  select.c:6082", 1],
    ["$ ./sqlite3 :memory: 'EXPLAIN ...'  → 9행/14행 캡처", 0]
  ]});
  lib.bullets(s, [
    "주의 1 — select.c 내부 함수(selectExpander 등)는 버전마다 위치·구조가 이동할 수 있어 함수 단위로 발췌",
    "주의 2 — GetTempReg은 expr.c(7719), FinishCoding은 build.c(142)에 있음: 계획서 가정(vdbeaux.c)과 다른 실측 위치, 헤더에 실제 파일명으로 표기",
    "EXPLAIN 출력(9·14개)은 3.54.1 실측 — opcode 순서는 버전에 따라 미세 변동 가능"
  ], 8.15, 2.35, 4.55, 3.1, { fs: 12.5, gap: 8 });
})();

// ============================================================ 예비·심화 (61~72)
(function () { // 61. 심화 ON CONFLICT 해석
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — ON CONFLICT의 excluded.* 도 해석된다", type: "T3 코드" });
  codeL4(s, {
    x: M, y: 1.55, w: 8.3, h: 3.3, fs: 12, file: "src/resolve.c : lookupName() — upsert/trigger 참조",
    lines: [
      ["    /* ... a new.* or old.* trigger reference. (원주석 요지) */", 2],
      ["    if( cnt==0 && zTab ){", 0],
      ["      ...", 2],
      ["      if( sqlite3StrICmp(zTab, \"excluded\")==0 ){", 0],
      ["        ...", 2],
      ["        pExpr->iColumn = (i16)iCol;", 0],
      ["        eNewExprOp = TK_TRIGGER;      /* 특별한 op로 전환 */", 1],
      ["        ...", 2],
      ["      }", 0],
      ["    }", 0]
    ]
  });
  lib.bullets(s, [
    "INSERT ... ON CONFLICT의 excluded.col — 특수 커서(EXCLUDED_TABLE_NUMBER)",
    "트리거의 new./old.도 동일 경로",
    "해석 결과가 항상 TK_COLUMN은 아니다 — TK_TRIGGER·TK_REGISTER도"
  ], 9.2, 1.7, 3.55, 2.9, { fs: 13, gap: 9 });
  cmdChip(s, M, 5.3, 8.3, "OP_Rowid/OP_Column 대신 레지스터 참조 — upsert 코드가 직접 값을 넣어둔 셀");
})();

(function () { // 62. 심화 커서 번호 배분
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 커서 번호는 누가 언제 나눠주나", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.0, h: 2.5, title: "커서 번호 = 문장 전체의 자원", fs: 12.5, lines: [
    ["SELECT * FROM t JOIN t2 ON t.a=t2.a;", 0],
    ["-- t → 커서 0, t2 → 커서 1", 1],
    ["-- iTable은 '이 문장 안에서의 번호'", 0],
    ["-- 다른 문장의 0번과는 무관", 2]
  ]});
  lib.bullets(s, [
    "selectExpander의 임무 (1) — 'FROM 모든 항목에 VDBE 커서 번호 할당' (22장)",
    "번호는 Parse.nTab에서 발급, 문장이 끝나면 회수",
    "EXPLAIN의 OpenRead p1과 lookupName의 iTable이 만나는 지점"
  ], M, 4.45, 7.0, 1.8, { fs: 13.5, gap: 8 });
  lib.card(s, 8.0, 1.85, 4.7, 3.5, C.tint, C.lineC);
  s.addText("왜 미리 번호를?", { x: 8.28, y: 2.12, w: 4.1, h: 0.5, fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText(" Expr.iTable이 번호를\n 품고 있어야 코드 생성이\n 커서를 열고(OpenRead p1)\n 읽는(Column p1) 명령어를\n 즉시 쓸 수 있다 —\n해석과 발행의 접점", { x: 8.28, y: 2.7, w: 4.1, h: 2.4, fontSize: 12.5, fontFace: MONO, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 63. 심화 상수 접기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — a+1=3에서 상수 1·3이 끝으로 간 이유", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.3, h: 2.6, title: "실측 다시 보기 (51장 오른쪽)", fs: 12, lines: [
    ["2   Rewind   0  9  0      ← 루프 시작", 0],
    ["4   Add      3  2  1      ← r[3](=1)을 루프 밖에서", 1],
    ["11  Integer  1  3  0      ← 여기! 실행 1회", 1],
    ["12  Integer  3  4  0", 1]
  ]});
  lib.bullets(s, [
    "상수 인자는 루프 밖(Init 구간)으로 끌어올려진다 — 상수 접기·인자 분리",
    "SELECT 목록의 상수 표현식도 같은 원리로 한 번만 계산",
    "'코드 생성기가 최적화를 안 한다'(47장)의 반례 — 작은 최적화는 이미 있다"
  ], M, 4.5, 7.3, 1.7, { fs: 13.5, gap: 8 });
  lib.card(s, 8.3, 1.85, 4.4, 3.5, "EAF7EF", "3E9455");
  s.addText("관찰 과제", { x: 8.58, y: 2.12, w: 3.8, h: 0.45, fontSize: 15, bold: true, fontFace: KR, color: "1E5B33", margin: 0 });
  s.addText("WHERE a+0=2 처럼 0을 더하면?\nEXPLAIN해서 Add가\n사라지는지 확인 —\n대수적 화결(algebraic\nsimplification) 탐정놀이", { x: 8.58, y: 2.65, w: 3.8, h: 2.4, fontSize: 12.5, fontFace: KR, color: "1E5B33", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 64. 심화 OP_Ne vs OP_Eq
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — TK_EQ가 OP_Ne로 나오는 이유", type: "T2 개념" });
  s.addText("WHERE a+1=3  →  OP_Ne 4 8 1", { x: M, y: 1.75, w: 9.5, h: 0.7, fontSize: 28, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "WHERE는 '참을 계산'하는 게 아니라 '거짓일 때 건너뛸' 프로그램을 짠다",
    "ExprIfFalse: a=2가 거짓 ↔ a≠2가 참 — 비교 연산자를 뒤집는 것이 자연스럽다",
    "op = ((pExpr->op+(TK_ISNULL&1))^1)-(TK_ISNULL&1); — TK_/OP_ 상수 배열의 산술 대응을 이용 (32장)",
    "그래서 29장의 OP_Eq(값 계산용)와 32장의 OP_Ne(점프용)가 갈라진다"
  ], M, 2.75, 8.2, 2.5, { fs: 14.5, gap: 10 });
  lib.card(s, 9.25, 1.9, 3.45, 3.3, C.ink, C.ink);
  s.addText("같은 식, 두 얼굴", { x: 9.52, y: 2.15, w: 2.95, h: 0.45, fontSize: 14.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("SELECT a=2 ...\n→ 값(1/0) 계산: OP_Eq\nWHERE a=2 ...\n→ 흐름 제어: OP_Ne+점프", { x: 9.52, y: 2.7, w: 2.95, h: 2.2, fontSize: 12, fontFace: MONO, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 65. 심화 CREATE TABLE의 코드화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — CREATE TABLE도 같은 기계를 지난다", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.3, h: 2.9, title: "EXPLAIN CREATE TABLE t2(x);  개념 요약 (3.54.1)", fs: 12, lines: [
    ["0  Init ...", 0],
    ["..  CreateBtree   0  2  1   ← 새 루트 페이지 확보", 1],
    ["..  SetCookie ... / OpenWrite 2 1  ← sqlite_schema에", 1],
    ["..  MakeRecord / Insert ...  ← 'CREATE 문 그대로' 행 삽입", 1],
    ["..  Halt  (자동 커밋)", 0]
  ]});
  lib.bullets(s, [
    "StartTable/EndTable(9장)의 뒷모습 — VDBE 프로그램을 발행한다",
    "스키마 = sqlite_schema의 행 — 7장 재파싱과 정확히 대칭",
    "DDL도 DML도 같은 가상머신: SQLite 설계의 일관성"
  ], M, 4.8, 7.3, 1.5, { fs: 13.5, gap: 7 });
})();

(function () { // 66. 예비 퀴즈
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 3문제 퀴즈 (질문 대응용)", type: "T2 개념" });
  const qs = [
    ["문제 1", "SELECT a OR b FROM t; 의 OR는 값 계산인가 점프인가?", "값 계산(결과 열) — 점프는 WHERE일 때만. 33장과 대조"],
    ["문제 2", "WHERE a=2에서 a의 iColumn은?", "-1 — INTEGER PRIMARY KEY라 rowid 별칭 (16장·43장)"],
    ["문제 3", "EXPLAIN의 addr 7·8(Transaction·Goto)을 누가 넣었나?", "sqlite3FinishCoding — 몸통이 다 끝난 뒤 (37장)"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.9 + i * 1.45;
    lib.card(s, M, y, 11.4, 1.25, C.tint2, C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 1.4, h: 1.25, fontSize: 15, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.75, y: y + 0.16, w: 9.4, h: 0.5, fontSize: 14.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText("→ " + q[2], { x: M + 1.75, y: y + 0.66, w: 9.4, h: 0.45, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

(function () { // 67. 예비 그림 C 위치
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 쿼리 일생 지도에서 오늘의 위치", type: "T4 다이어그램" });
  const chain = [
    ["텍스트", "4주", C.tint2],
    ["토큰", "4주", C.tint2],
    ["Select/Expr 트리", "5주", C.tint2],
    ["이름 해석·코드화", "6주 ▣", "EAF7EF"],
    ["VDBE 바이트코드", "6주→", "EAF7EF"],
    ["커서 이동", "7·9주", C.tint2],
    ["페이지 버퍼", "10·11주", C.tint2],
    ["pread(2)", "12주", C.tint2]
  ];
  chain.forEach(function (c, i) {
    const x = M + i * 1.545, w = 1.44, y = 2.6, h = 1.5;
    const hot = i === 3 || i === 4;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: c[2] }, line: { color: hot ? "3E9455" : C.lineC, width: hot ? 1.2 : 0.7 }, shadow: lib.sh() });
    s.addText(c[0], { x: x + 0.06, y: y + 0.18, w: w - 0.12, h: 0.8, align: "center", fontSize: 11.5, bold: true, fontFace: KR, color: hot ? "1E5B33" : C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.04, y: y + 1.12, w: w - 0.08, h: 0.3, align: "center", fontSize: 10, fontFace: KR, color: hot ? "1E5B33" : C.mut, margin: 0 });
    if (i < 7) lib.arrowR(s, x + w + 0.005, y + 0.75, 0.14);
  });
  lib.bullets(s, [
    "3주가 약속한 대로 매주 한 칸씩 — 오늘로 트리→바이트코드 구간이 완성",
    "'VDBE 바이트코드' 칸의 두 함수(sqlite3ExprCode·sqlite3VdbeAddOp3)가 오늘 주인공",
    "다음 칸 '커서 이동'의 OP_SeekRowid가 9주에서 다시 등장한다"
  ], M, 4.6, 11.4, 1.6, { fs: 14, gap: 8 });
})();

(function () { // 68. 예비 시연 실패 대안
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비", title: "예비 — 터미널 실패 시 진행 순서", type: "T6 시연" });
  const st = [
    ["1", "50·51장 실측 캡처로 대체", "EXPLAIN 9·14행 전부 슬라이드에 내장됨"],
    ["2", "52장 비교표로 질문 3개 진행", "명령어 수·탐색 방법·상수 이동 — 캡처만으로 답 가능"],
    ["3", "53장 EQP 캡처로 마무리", "SEARCH/SCAN 두 단어만으로 9주 예고 완결"]
  ];
  st.forEach(function (t, i) {
    const y = 1.95 + i * 1.35;
    lib.card(s, M, y, 11.4, 1.15, C.tint2, C.lineC);
    s.addText(t[0], { x: M + 0.3, y: y, w: 0.7, h: 1.15, fontSize: 26, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 1.2, y: y + 0.18, w: 9.8, h: 0.45, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: M + 1.2, y: y + 0.66, w: 9.8, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

(function () { // 69. 예비 과제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 차주 과제 후보: EXPLAIN 리딩", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.2, h: 3.0, title: "직접 해볼 것 (각자 노트북)", fs: 12.5, lines: [
    ["sqlite> EXPLAIN SELECT a+1 FROM t WHERE b='world';", 0],
    ["-- ① Rowid 대신 Column가 나오는가", 1],
    ["-- ② String8이 어느 addr에 있는가(상수 접기)", 1],
    ["-- ③ Ne가 Eq로 바뀌는 지점을 찾아라", 1]
  ]});
  lib.bullets(s, [
    "오늘 발췌 5개(27·28·29·31·32장)로 전부 설명 가능해야 한다",
    "제출물: EXPLAIN 출력 + 각 줄의 '낸 함수' 주석",
    "7주 초반에 3명 발표 — VDBE 예습이 된다"
  ], 8.1, 2.0, 4.6, 2.4, { fs: 13.5, gap: 9 });
})();

(function () { // 70. 예비 Q&A
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "질의응답", type: "T2 개념" });
  s.addText("Q&A", { x: M, y: 2.3, w: 6, h: 1.7, fontSize: 88, bold: true, fontFace: KR, color: C.tint, margin: 0 });
  lib.bullets(s, [
    "예상 1 — \"ORDER BY는 인덱스로 안 하나?\" → 된다(9주) — 오늘 실측은 인덱스가 없어 Sorter*",
    "예상 2 — \"prepared statement 재사용이 왜 빠른가?\" → 오늘 컴파일이 통째로 skip (7주 step과 연결)",
    "예상 3 — \"Expr 트리는 발행 후 버려지나?\" → 대부분 그렇다 — 남는 것은 번호뿐 (해석의 산물)"
  ], M, 4.2, 11.4, 2.0, { fs: 14.5 });
})();

(function () { // 71. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — 필요 시 삽입", type: "예비", dark: true });
  s.addText("이 장 이후는 예비 —\n수업 진행에 따라 건너뛴다", { x: M, y: 2.6, w: 9.5, h: 1.5, fontSize: 26, bold: true, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.15, margin: 0 });
})();

(function () { // 72. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("6주 완료 — 다음 주 \"⑤ VDBE — 명령어를 실행하는 머신\"", { x: M, y: 2.9, w: 11, h: 0.9, fontSize: 28, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.9, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week06.pptx" }).then(function () {
  console.log("written: decks/week06.pptx, slides =", lib.pageNo());
});
