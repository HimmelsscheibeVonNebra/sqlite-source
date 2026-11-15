// week02 deck — SQLite 소스 분석 강의 2주차 "코드베이스 지도: 공개 API와 8계층" (72장)
// 데이터: deck-data.json + 3.54.1 체크아웃 실측 발췌 (치환 목록은 56장 버전 노트)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "2주 — 코드베이스 지도: 공개 API와 8계층";

const lib = makeLib(p, { week: 2, foot: "SQLite 소스 분석 · 2주 — 공개 API와 8계층", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh;
const P = p.shapes.ROUNDED_RECTANGLE;
const LAY = lib.LAYERS; // 8계층 팔레트 (deck-lib 확정판)
const IFACE = LAY[0][3]; // ① Interface 계층색

// ============================================================ 1~4. T1 로드맵
(function () { // 1. 다크 제목
  const s = lib.newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스 · P1 들어가기 2/3", { x: M, y: 1.72, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("코드베이스 지도:\n공개 API와 8계층", { x: M, y: 2.14, w: 9.4, h: 1.9, fontSize: 46, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("2주 — sqlite3.h(외부 계약) · sqliteInt.h(내부 계약) · 8계층 정식 지도", { x: M, y: 4.14, w: 9.6, h: 0.44, fontSize: 17, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(P, { x: M, y: 4.82, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.82, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("오늘의 한 문장 — sqlite3.h가 바깥세상과의 계약, sqliteInt.h가 안쪽 세상의 계약", { x: M, y: 5.72, w: 10.4, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("02", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addText("SQLite 소스 분석 · 2주 — 공개 API와 8계층", { x: M, y: 7.08, w: 6.4, h: 0.28, fontSize: 9.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("SQLite 3.54.1 · 2주차/15 · 1/72", { x: W - M - 5.4, y: 7.08, w: 5.4, h: 0.28, align: "right", fontSize: 9.5, fontFace: MONO, color: C.lmut, margin: 0 });
  s.addNotes("버전 배지를 다시 크게: 지난주 첫 등장 배지가 이번 주부터 모든 발췌 헤더에 붙는다. 오늘 목표는 '지도 완성'.");
})();

(function () { // 2. 그림 A — 2주 ▣
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "순서 — P1 들어가기, 두 번째 걸음", type: "T1 로드맵" });
  lib.diagramA(s, 2);
  lib.noteChip(s, M, 6.42, 9.6, "지난주(방법론·빌드) ■ 다음주(쿼리 일생)가 P1의 나머지 — P1이 끝나면 4~12주가 이 지도 위를 지나간다.");
  s.addNotes("2주 상자만 주황. 3주가 끝나면 P1 완료. 오늘 만드는 8계층 지도가 4~12주 내내 오늘 위치를 표시하는 기준 판이 된다.");
})();

(function () { // 3. 그림 B — ① Interface 강조 + ★4종
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "계층 — 오늘은 ① Interface와 전체 지도", type: "T1 로드맵" });
  lib.diagramB(s, [0], "★ = 빌드 시 생성 — ② keywordhash.h ③ parse.c ⑤ opcodes.h (+루트 sqlite3.c).");
  s.addText("내부 계약 — src/sqliteInt.h\n모든 계층이 함께 쓰는\n내부 헤더 (오늘 15장~)", { x: 0.58, y: 2.9, w: 1.08, h: 2.3, fontSize: 9.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("① Interface만 강조(주황 화살표는 위→아래 방향 안내). 오늘 발췌 대부분이 ① 소속 파일(main.c)과 두 계약 헤더에서 나온다.");
})();

(function () { // 4. 지난주 질문 회수 + 오늘 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주 질문 회수 — 그리고 오늘의 목표", type: "T1 로드맵" });
  card2(s, M, 1.62, 12.13, 1.5, C.tint2, C.lineC);
  s.addText("지난주 질문 ①  \"parse.c는 누가 만들었나?\"", { x: M + 0.3, y: 1.78, w: 11.5, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("답 — lemon이 src/parse.y에서 만들었다(빌드 시연으로 봄). 오늘 24~26장의 계층↔파일 대응표가 이 답을 지도로 완성한다.", { x: M + 0.3, y: 2.26, w: 11.5, h: 0.4, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  const goals = [
    ["01", "외부 계약 읽기", "sqlite3.h — 불투명 타입과\n핵심 API 8개의 생김새"],
    ["02", "내부 계약 읽기", "sqliteInt.h — 대표 struct\n6총사의 이름과 위치"],
    ["03", "지도 완성", "계층 ↔ 파일 ↔ 주차 대응,\nopen 추적으로 지도 검증"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 3.4, h = 2.2;
    card2(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(g[0], { x: x + 0.26, y: y + 0.18, w: 1.6, h: 0.6, fontSize: 30, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.26, y: y + 0.86, w: w - 0.52, h: 0.42, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.26, y: y + 1.34, w: w - 0.5, h: 0.75, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  lib.weekTrack(s, 2, "2주차 — P1 들어가기(2/3) · 계층 ① Interface (②~⑧은 연하게)");
})();

function card2(s, x, y, w, h, fill, line) { lib.card(s, x, y, w, h, fill, line); }

// ============================================================ 5~14. T2 왜 — 공개 계약
(function () { // 5. 계약서로서의 헤더
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "계약서로서의 헤더", type: "T2 개념" });
  s.addText("API의 안정성은\n문서가 아니라\n인터페이스가 지킨다", { x: M, y: 1.7, w: 6.6, h: 2.2, fontSize: 33, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "2000년부터 공개 API는 사실상 그대로 — 상위 호환이 20년 넘게 유지",
    "앱은 헤더에 적힌 선언만 알고 링크한다 — 내부 구조를 몰라도 함께 배포 가능",
    "계약(헤더)과 이행(구현)이 분리 — 이것이 3.54.1로 버전을 올려도 앱이 도는 이유"
  ], M, 4.15, 6.8, 1.9, { fs: 14.5 });
  card2(s, 8.1, 1.75, 4.6, 4.1, C.tint, C.lineC);
  s.addText("계약의 3요소", { x: 8.4, y: 2.0, w: 4.0, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("① 이름과 시그니처\n② 소유권 규약(누가 만들고\n    누가 해제하나)\n③ 오류 반환 규약(rc + errmsg)\n— 오늘 11·12·43장에서 셋 다 확인", { x: 8.4, y: 2.5, w: 4.05, h: 2.9, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.35, margin: 0 });
})();

(function () { // 6. sqlite3.h의 위치와 크기 (3.54.1 실측 구조)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "sqlite3.h의 위치와 크기 — 3.54.1 실측", type: "T2 개념" });
  card2(s, M, 1.7, 5.75, 3.5, C.tint2, C.lineC);
  s.addText("원본 — src/sqlite.h.in", { x: M + 0.28, y: 1.94, w: 5.15, h: 0.42, fontSize: 15.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("11,467줄", { x: M + 0.28, y: 2.44, w: 5.15, h: 0.85, fontSize: 44, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("git에 있는 진짜 원본 — 템플릿 포함.\nCAPI3REF 문서 블록 216개 (실측)", { x: M + 0.28, y: 3.42, w: 5.15, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 6.5, y: 2.45, w: 0.85, h: 0, line: { color: C.acc, width: 1.6, endArrowType: "triangle" } });
  s.addText("mksqlite3h.tcl\n(226줄)", { x: 6.37, y: 2.68, w: 1.16, h: 0.55, align: "center", fontSize: 8.5, fontFace: MONO, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  card2(s, 7.55, 1.7, 5.18, 3.5, C.accSoft, C.acc);
  s.addText("공개 헤더 — ★루트 sqlite3.h", { x: 7.83, y: 1.94, w: 4.75, h: 0.42, fontSize: 15.5, bold: true, fontFace: MONO, color: "9A5B08", margin: 0 });
  s.addText("14,447줄", { x: 7.83, y: 2.44, w: 4.75, h: 0.85, fontSize: 44, bold: true, fontFace: MONO, color: "9A5B08", margin: 0 });
  s.addText("빌드가 만드는 배포용 헤더 —\n앱이 include하는 파일.\nSQLITE_API·버전 문자열 확정", { x: 7.83, y: 3.42, w: 4.7, h: 1.0, fontSize: 12.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.25, margin: 0 });
  lib.bullets(s, [
    "이 안에 \"SQLite 사용법\" 전부 — 함수·상수·확장 인터페이스까지 한 파일",
    "주석이 절반 — 문서(216개 CAPI3REF 블록)와 선언이 함께 산다",
    "3.54.1에서는 원본이 src/sqlite.h.in — 계획서의 src/sqlite3.h 치환(56장 버전 노트)"
  ], M, 5.45, 11.9, 1.35, { fs: 13.5, gap: 5 });
  s.addNotes("실측 강조: 14,447줄은 wc -l sqlite3.h 결과. 원본/생성물 구분이 1주 ★규약의 연장 — 공개 헤더조차 원본과 생성물로 나뉜다.");
})();

(function () { // 7. 불투명 타입 4개
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "불투명(opaque) 타입 4개 — 핸들만 공개", type: "T4 다이어그램" });
  const types = [
    ["sqlite3", "연결 핸들", "open이 만들고 close가 해제\n모든 API의 첫 인자", "main.c가 정의"],
    ["sqlite3_stmt", "문(statement) 핸들", "prepare가 만들고 finalize가 해제\nSQL 하나의 컴파일 결과", "vdbeInt.h Vdbe"],
    ["sqlite3_value", "값 셀", "함수 인자·컬럼 값을 담는 박스\nprotected/unprotected 구분", "vdbeInt.h Mem"],
    ["sqlite3_context", "함수 컨텍스트", "사용자 정의 함수의 첫 인자\nresult_* 계열의 대상", "func.c/sqliteInt.h"]
  ];
  types.forEach(function (t, i) {
    const x = M + (i % 2) * 6.15, y = 1.75 + Math.floor(i / 2) * 2.35, w = 5.95, h = 2.15;
    card2(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(t[0], { x: x + 0.28, y: y + 0.16, w: 4.4, h: 0.46, fontSize: 19, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(t[1], { x: x + 0.28, y: y + 0.68, w: 4.6, h: 0.4, fontSize: 14.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: x + 0.28, y: y + 1.12, w: 4.7, h: 0.65, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
    s.addShape(P, { x: x + w - 1.5, y: y + 0.18, w: 1.28, h: 0.34, rectRadius: 0.05, fill: { color: C.tint } });
    s.addText(t[3], { x: x + w - 1.5, y: y + 0.18, w: 1.28, h: 0.34, align: "center", valign: "middle", fontSize: 8.5, fontFace: MONO, color: C.pri, margin: 0 });
  });
  s.addText("선언은 전부 typedef 한 줄뿐 — 구조체 내용은 sqlite3.h 어디에도 없다. 실체는 src/ 안 struct(sqlite3, Vdbe, Mem, ...)이고 그 정의를 아는 건 내부뿐.", { x: M, y: 6.3, w: 12.0, h: 0.6, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
})();

(function () { // 8. T3 sqlite3_stmt 선언
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "sqlite3_stmt — \"OPS 객체\" 문서 인용", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 8.15, h: 4.35, fs: 12.5, file: "src/sqlite.h.in : typedef struct sqlite3_stmt",
    lines: [
      ["/*", 2],
      ["** CAPI3REF: Prepared Statement Object", 0],
      ["**", 2],
      ["** An instance of this object represents a single SQL statement", 0],
      ["** that has been compiled into binary form and is ready to be", 0],
      ["** evaluated.", 0],
      ["**", 2],
      ["** Think of each SQL statement as a separate computer program.", 1],
      ["** The original SQL text is source code.  A prepared statement", 1],
      ["** object is the compiled object code.  All SQL must be converted", 1],
      ["** into a prepared statement before it can be run.", 0],
      ["*/", 2],
      ["typedef struct sqlite3_stmt sqlite3_stmt;", 1]
    ],
    caption: "해설: SQL 문장 = 프로그램, SQL 텍스트 = 소스 코드, stmt = 목적 코드 — 3주 prepare/step 분리의 공식 근거."
  });
  lib.bullets(s, [
    "주석이 곧 설계 문서 — 헤더 안에서 왜 이 객체가 존재하는지 말해준다",
    "생애 주기도 주석에: prepare로 만들고 step으로 돌리고 finalize로 파괴",
    "정의는 불투명 — 다음 장이 그 이유"
  ], 9.05, 1.85, 3.7, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 9. 왜 불투명인가
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "왜 불투명인가 — 캡슐화의 C 언어적 구현", type: "T2 개념" });
  s.addText("구조를 숨기면\n계약이 작아진다", { x: M, y: 1.75, w: 6.4, h: 1.6, fontSize: 32, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.08, margin: 0 });
  lib.bullets(s, [
    "호출자는 포인터만 든다 — sizeof도, 필드 접근도 불가능",
    "내부 구조를 버전마다 자유롭게 바꿀 수 있다(ABI 안정의 비밀)",
    "필드 직접 수정이라는 오용 경로 자체가 사라진다",
    "C++의 private이 없는 C에서 같은 효과를 내는 표준 기법"
  ], M, 3.55, 6.7, 2.6, { fs: 15 });
  card2(s, 7.7, 1.85, 5.0, 4.0, C.tint, C.lineC);
  s.addText("댓가", { x: 8.0, y: 2.1, w: 4.4, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("무엇이 들었는지 보려면\n반드시 API를 거쳐야 한다\n(sqlite3_db_filename,\n sqlite3_stmt_readonly ...)\n— 그래서 조회 API가 많다", { x: 8.0, y: 2.6, w: 4.4, h: 2.9, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.35, margin: 0 });
})();

(function () { // 10. 핵심 API 8개
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "핵심 API 8개 — 쓰는 순서대로", type: "T4 다이어그램" });
  const apis = [
    ["sqlite3_\nopen_v2", "main.c"],
    ["sqlite3_\nprepare_v2", "prepare.c"],
    ["sqlite3_\nbind_*", "vdbeapi.c"],
    ["sqlite3_\nstep", "vdbeapi.c"],
    ["sqlite3_\ncolumn_*", "vdbeapi.c"],
    ["sqlite3_\nfinalize", "vdbeapi.c"],
    ["sqlite3_\nclose_v2", "main.c"]
  ];
  const bw = 1.5, gap = 0.19, x0 = M + (12.13 - (7 * bw + 6 * gap)) / 2, y = 2.15, bh = 1.5;
  apis.forEach(function (a, i) {
    const x = x0 + i * (bw + gap);
    s.addShape(P, { x: x, y: y, w: bw, h: bh, rectRadius: 0.06, fill: { color: IFACE }, shadow: sh() });
    s.addText(a[0], { x: x + 0.06, y: y + 0.14, w: bw - 0.12, h: 0.85, align: "center", fontSize: 12, bold: true, fontFace: MONO, color: "FFFFFF", lineSpacingMultiple: 1.05, margin: 0 });
    s.addText(a[1], { x: x + 0.04, y: y + bh - 0.4, w: bw - 0.08, h: 0.3, align: "center", fontSize: 9.5, fontFace: MONO, color: "D8E6F2", margin: 0 });
    if (i !== 3 && i !== 4 && i < 6) lib.arrowR(s, x + bw + 0.01, y + bh / 2, gap - 0.03);
  });
  // step <-> column 되돌아가기 화살표 (아래 경로)
  const sx = x0 + 4 * (bw + gap), cx = x0 + 3 * (bw + gap);
  s.addShape(p.shapes.LINE, { x: cx + bw / 2, y: y + bh + 0.08, w: sx + bw / 2 - (cx + bw / 2), h: 0, line: { color: C.acc, width: 1.5, beginArrowType: "triangle" } });
  s.addText("다음 행 — step으로 되돌아간다 (× n)", { x: cx + 0.3, y: y + bh + 0.16, w: 3.4, h: 0.32, fontSize: 11, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  card2(s, M, 4.55, 5.9, 1.5, C.tint2, C.lineC);
  s.addText("+ sqlite3_exec  (legacy.c)", { x: M + 0.28, y: 4.72, w: 5.3, h: 0.4, fontSize: 14.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("prepare/step/finalize를 한 번에 묶은 구식 인터페이스 — 13장에서", { x: M + 0.28, y: 5.16, w: 5.35, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  card2(s, 6.85, 4.55, 5.9, 1.5, C.accSoft, C.acc);
  s.addText("8개 중 6개가 stmt 하나의 생애를 담당", { x: 7.13, y: 4.72, w: 5.4, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("open/close는 연결의 생애, prepare~finalize는 문의 생애 — 두 쌍은 독립 (12장)", { x: 7.13, y: 5.16, w: 5.35, h: 0.6, fontSize: 12, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("전부 ① Interface 계층 색 — API 표면은 한 계층이며 구현은 아래로 내려간다.", { x: M, y: 6.35, w: 11.9, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("bind는 값 대입, step은 한 행 실행, column은 행의 값 꺼내기. step↔column 루프를 강조 — 3주에서 실제로 밟는다.");
})();

(function () { // 11. T3 prepare_v2 선언
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "sqlite3_prepare_v2 — 선언과 계약 주석", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 8.15, h: 4.5, fs: 12.5, file: "src/sqlite.h.in : sqlite3_prepare_v2()",
    lines: [
      ["** <li>", 2],
      ["** ^When an error occurs, [sqlite3_step()] will return one of", 0],
      ["** the detailed [error codes] ... With the \"v2\" prepare", 0],
      ["** interfaces, the underlying reason is returned immediately.", 1],
      ["** </li>", 2],
      ["*/", 2],
      ["int sqlite3_prepare_v2(", 0],
      ["  sqlite3 *db,            /* Database handle */", 0],
      ["  const char *zSql,       /* SQL statement, UTF-8 encoded */", 0],
      ["  int nByte,              /* Maximum length of zSql in bytes. */", 0],
      ["  sqlite3_stmt **ppStmt,  /* OUT: Statement handle */", 1],
      ["  const char **pzTail     /* OUT: Pointer to unused portion */", 1],
      [");", 0]
    ],
    caption: "해설: v2의 계약 — 오류 이유가 즉시 상세 코드로 돌아온다(구 prepare는 재호출 필요). ppStmt/pzTail이 OUT 인자."
  });
  lib.bullets(s, [
    "입력 db/zSql/nByte · 출력 ppStmt/pzTail — 방향이 주석에 다 적혀 있다",
    "pzTail: 여러 문장을 ; 단위로 잘라 반복 prepare하는 통로",
    "v2/v3 차이는 prepFlags 하나 — 새 코드는 항상 v2 이상"
  ], 9.05, 1.85, 3.7, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 12. API 수명주기 (직접 shapes)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "API 수명주기와 소유권 — 두 쌍의 짝", type: "T2 개념" });
  const y = 2.0, bh = 0.95;
  function box(x, w, name, sub, fill, tcol, scol) {
    s.addShape(P, { x: x, y: y, w: w, h: bh, rectRadius: 0.06, fill: { color: fill }, line: { color: fill, width: 0 }, shadow: sh() });
    s.addText(name, { x: x + 0.03, y: y + 0.12, w: w - 0.06, h: 0.42, align: "center", fontSize: 12, bold: true, fontFace: MONO, color: tcol, margin: 0 });
    s.addText(sub, { x: x + 0.03, y: y + 0.55, w: w - 0.06, h: 0.3, align: "center", fontSize: 9.5, fontFace: KR, color: scol, margin: 0 });
  }
  box(M, 1.8, "sqlite3_open_v2", "연결 생성 · SQLITE_OK", C.pri, "FFFFFF", "CFE2EE");
  lib.arrowR(s, 2.47, y + bh / 2, 0.3);
  box(2.84, 2.05, "sqlite3_prepare_v2", "문 컴파일 · stmt", "33527A", "FFFFFF", "D5DDEF");
  lib.arrowR(s, 4.96, y + bh / 2, 0.3);
  // step<->column 루프 패널 (캡션은 패널 밖 아래에 배치)
  s.addShape(P, { x: 5.33, y: y - 0.22, w: 2.9, h: 2.2, rectRadius: 0.07, fill: { color: C.accSoft }, line: { color: C.acc, width: 1.1, dashType: "dash" } });
  s.addShape(P, { x: 5.49, y: y - 0.06, w: 2.58, h: 0.68, rectRadius: 0.05, fill: { color: C.acc }, shadow: sh() });
  s.addText("sqlite3_step", { x: 5.54, y: y + 0.01, w: 2.48, h: 0.36, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  s.addText("한 행 실행", { x: 5.54, y: y + 0.37, w: 2.48, h: 0.24, align: "center", fontSize: 9, fontFace: KR, color: "FFF0D8", margin: 0 });
  s.addShape(p.shapes.LINE, { x: 6.08, y: y + 0.7, w: 0, h: 0.42, line: { color: C.acc, width: 1.4, endArrowType: "triangle" } });
  s.addShape(p.shapes.LINE, { x: 7.48, y: y + 0.7, w: 0, h: 0.42, line: { color: C.acc, width: 1.4, beginArrowType: "triangle" } });
  s.addShape(P, { x: 5.49, y: y + 1.18, w: 2.58, h: 0.68, rectRadius: 0.05, fill: { color: C.acc }, shadow: sh() });
  s.addText("sqlite3_column_*", { x: 5.54, y: y + 1.25, w: 2.48, h: 0.36, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  s.addText("행의 값 꺼내기", { x: 5.54, y: y + 1.61, w: 2.48, h: 0.24, align: "center", fontSize: 9, fontFace: KR, color: "FFF0D8", margin: 0 });
  s.addText("× n행 (bind 후 재실행)", { x: 5.13, y: 4.03, w: 3.3, h: 0.28, align: "center", fontSize: 10.5, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  lib.arrowR(s, 8.3, y + bh / 2, 0.3);
  box(8.67, 1.86, "sqlite3_finalize", "문 해제", "33527A", "FFFFFF", "D5DDEF");
  lib.arrowR(s, 10.6, y + bh / 2, 0.26);
  box(10.87, 1.86, "sqlite3_close_v2", "연결 해제", C.pri, "FFFFFF", "CFE2EE");
  // 소유권 카드 2장
  card2(s, M, 4.35, 5.9, 1.9, C.tint2, C.lineC);
  s.addText("소유권 규약 ① — 연결", { x: M + 0.28, y: 4.55, w: 5.3, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("open이 만든 것은 반드시 close로.\n열린 stmt가 남아 있으면 close_v2는\n해제를 나중으로 미룬다(정상 설계).", { x: M + 0.28, y: 5.02, w: 5.35, h: 1.1, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
  card2(s, 6.85, 4.35, 5.9, 1.9, C.accSoft, C.acc);
  s.addText("소유권 규약 ② — 문", { x: 7.13, y: 4.55, w: 5.3, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("prepare가 만든 stmt는 finalize 필수.\nstmt는 연결보다 먼저 죽는다 —\n\"자식이 부모보다 오래 못 산다\".", { x: 7.13, y: 5.02, w: 5.35, h: 1.1, fontSize: 12.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.3, margin: 0 });
  s.addText("규칙: 누가 만들었는지가 해제 주인을 정한다 — 헤더 주석이 매번 이 규약을 반복한다.", { x: M, y: 6.5, w: 11.9, h: 0.35, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("12장은 이 덱에서 직접 만든 그림: open→prepare→(step↔column)×n→finalize→close. 두 쌍의 짝(부모-자식)을 강조.");
})();

(function () { // 13. exec는 왜 있는가
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "sqlite3_exec는 왜 남아 있나 — legacy.c", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.6, h: 3.3, fs: 12.5, file: "src/legacy.c : sqlite3_exec()",
    lines: [
      ["/* Execute SQL code.  Return one of the SQLITE_ success/failure", 2],
      ["** codes.  Also write an error message into memory obtained from", 2],
      ["** malloc() and make *pzErrMsg point to that message. */", 2],
      ["int sqlite3_exec(", 0],
      ["  sqlite3 *db,                /* The database on which the SQL executes */", 0],
      ["  const char *zSql,           /* The SQL to be executed */", 0],
      ["  sqlite3_callback xCallback, /* Invoke this callback routine */", 1],
      ["  void *pArg,                 /* First argument to xCallback() */", 0],
      ["  char **pzErrMsg             /* Write error messages here */", 0],
      ["){", 0]
    ],
    caption: "해설: 파일 이름 자체가 '구식' — 콜백 방식은 2000년대 초 인터페이스."
  });
  lib.bullets(s, [
    "파일 legacy.c — 이름으로 배치를 알려주는 사례",
    "내부는 prepare/step 반복문 (3주 쉘의 shell_exec가 이 패밀리)",
    "남는 이유: 수백만 줄 기존 코드 — 계약은 지운 적이 없다",
    "새 코드는 prepare 계열 — 재사용·바인딩·오류 정확성"
  ], 8.5, 1.85, 4.25, 3.5, { fs: 13, gap: 8 });
  s.addText("교훈: 공개 API에서 '없어도 되는 것'은 사라지지 않는다 — 하위 호환이 계약의 본질.", { x: M, y: 5.35, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 14. sqlite3.h 나머지 지도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "공개 계약 · sqlite3.h", title: "sqlite3.h 나머지 지도 — 섹션별 목차", type: "T2 개념" });
  const secs = [
    ["기본 실행", "open/prepare/step/\nbind/column/finalize", "오늘 10~12장", 1],
    ["확장 등록", "create_function ·\ncreate_module (vtab)", "8주 · 13주", 0],
    ["VFS/VFS", "sqlite3_vfs ·\nsqlite3_io_methods", "12주", 0],
    ["상수·코드", "SQLITE_OK · SQLITE_ROW ·\nSQLITE_OPEN_* 플래그", "매주 등장", 0],
    ["상태·진단", "errmsg · errcode ·\ndb_status · stmt_status", "3주 오류 경로", 0],
    ["부가 유틸", "backup · blob_io ·\nprogress · authorize", "13~14주 주변", 0]
  ];
  secs.forEach(function (sec, i) {
    const x = M + (i % 3) * 4.15, y = 1.8 + Math.floor(i / 3) * 2.15, w = 3.95, h = 1.95;
    card2(s, x, y, w, h, sec[3] ? C.accSoft : C.tint2, sec[3] ? C.acc : C.lineC);
    s.addText(sec[0], { x: x + 0.24, y: y + 0.16, w: w - 0.48, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: sec[3] ? "9A5B08" : C.pri, margin: 0 });
    s.addText(sec[1], { x: x + 0.24, y: y + 0.64, w: w - 0.46, h: 0.7, fontSize: 11.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(sec[2], { x: x + 0.24, y: y + 1.44, w: w - 0.48, h: 0.35, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("216개 CAPI3REF 블록 전부가 같은 형식(요약-매개변수-반환-예외^표기) — 하나 읽는 법을 알면 전부 읽힌다.", { x: M, y: 6.3, w: 12.0, h: 0.4, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

// ============================================================ 15~23. 내부 계약 + struct
(function () { // 15. 안쪽 세상의 계약
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "안쪽 세상의 계약 — src/sqliteInt.h", type: "T2 개념" });
  s.addText("6,034줄", { x: M, y: 1.65, w: 6.0, h: 1.2, fontSize: 62, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("— 모든 src/*.c가 include하는 내부 공용 헤더 (3.54.1 실측)", { x: M, y: 2.9, w: 6.6, h: 0.4, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  lib.bullets(s, [
    "내부 struct(sqlite3·Parse·Expr...)·매크로·내부 프로토타입의 집합소",
    "src의 어떤 파일도 서로를 직접 include하지 않고 이 헤더로 만난다",
    "공개 계약(sqlite3.h)을 포함한 뒤 내부 전용 확장 — 두 계약의 위계"
  ], M, 3.5, 6.6, 2.0, { fs: 14.5 });
  card2(s, 7.55, 1.75, 5.15, 4.3, C.tint, C.lineC);
  s.addText("왜 헤더 하나인가", { x: 7.85, y: 2.0, w: 4.6, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("① 계층끼리 서로의 타입을\n    자유롭게 쓰게 한다\n② include 순서 문제를 없앤다\n③ amalgamation 조립이 쉬워진다\n\n대가 — 컴파일 하나에 전체가 보인다\n(변경이 전 파일 재컴파일)", { x: 7.85, y: 2.5, w: 4.6, h: 3.3, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.35, margin: 0 });
  s.addText("암기할 대상이 아니다 — struct를 만나는 족족 이 헤더로 돌아온다(오늘만 6회).", { x: M, y: 6.35, w: 11.9, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 16. 내부 대표 struct 6총사
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "내부 대표 struct 6총사 — 오늘은 이름과 위치", type: "T4 다이어그램" });
  const sts = [
    ["struct sqlite3", "연결 하나의 전부", "sqliteInt.h", "17장 · 오늘", LAY[0][3]],
    ["struct Vdbe", "문 하나 = 가상머신", "vdbeInt.h", "19장 · 7주 본체", LAY[4][3]],
    ["struct Parse", "컴파일 중 상태", "sqliteInt.h", "20장 · 5주 재회", LAY[2][3]],
    ["struct Table / Index", "스키마 객체", "sqliteInt.h", "21장 · 6주", LAY[3][3]],
    ["struct Expr", "표현식 트리 노드", "sqliteInt.h", "22장 · 5주", LAY[3][3]],
    ["struct Select", "SELECT 문의 트리 뿌리", "sqliteInt.h", "22장 · 5주", LAY[3][3]]
  ];
  sts.forEach(function (st, i) {
    const x = M + (i % 3) * 4.15, y = 1.8 + Math.floor(i / 3) * 2.25, w = 3.95, h = 2.05;
    card2(s, x, y, w, h, C.tint2, C.lineC);
    s.addShape(P, { x: x + 0.2, y: y + 0.2, w: 0.34, h: 0.34, rectRadius: 0.03, fill: { color: st[4] } });
    s.addText(st[0], { x: x + 0.64, y: y + 0.16, w: w - 0.8, h: 0.44, fontSize: 14.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 0.72, w: w - 0.48, h: 0.4, fontSize: 13, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 1.2, w: 2.4, h: 0.34, fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(st[3], { x: x + 0.24, y: y + 1.56, w: w - 0.48, h: 0.34, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("6총사 = sqlite3.h의 불투명 4타입 뒤에 있는 실체들 — 대응: sqlite3↔sqlite3, stmt↔Vdbe, value↔Mem(7주), context↔FuncDef 시절(8주).", { x: M, y: 6.3, w: 12.1, h: 0.4, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
})();

(function () { // 17. struct sqlite3 골격
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "struct sqlite3 골격 — 연결의 전부", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 3.8, fs: 13, file: "src/sqliteInt.h : struct sqlite3 (발췌)",
    lines: [
      ["struct sqlite3 {", 0],
      ["  sqlite3_vfs *pVfs;      /* OS Interface */", 0],
      ["  struct Vdbe *pVdbe;     /* List of active virtual machines */", 0],
      ["  sqlite3_mutex *mutex;   /* Connection mutex */", 0],
      ["  Db *aDb;                /* All backends */", 1],
      ["  int nDb;                /* Number of backends in use */", 1],
      ["  /* ... errCode·flags·autoCommit 등 이하 생략", 2],
      ["      — 해당 주차에서 다시 (43장 등) */", 2],
      ["};", 0]
    ],
    caption: "해설: '필드 5개 이내' 규칙(23장) 첫 적용 — 하이라이트 aDb/nDb가 다음 장의 'DB 배열'."
  });
  lib.bullets(s, [
    "pVfs — 연결이 잡은 ⑧ OS 인터페이스(31장에서 채워짐)",
    "pVdbe — 이 연결이 현재 가진 문(statement) 목록",
    "aDb[] — 연결 하나가 DB 여러 개를 담는 배열(18장)",
    "errCode 등 오류 필드는 43장 발췌에서"
  ], 8.6, 1.85, 4.15, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 18. 연결 하나 = DB 배열
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "연결 하나 = DB 배열 — aDb[0] main, aDb[1] temp", type: "T4 다이어그램" });
  s.addShape(P, { x: M, y: 1.8, w: 3.4, h: 3.4, rectRadius: 0.07, fill: { color: LAY[0][3] }, shadow: sh() });
  s.addText("sqlite3 (연결)", { x: M, y: 1.98, w: 3.4, h: 0.4, align: "center", fontSize: 15, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  s.addText("db->aDb  (Db 구조체 배열)\ndb->nDb = 현재 개수", { x: M + 0.2, y: 4.15, w: 3.0, h: 0.8, align: "center", fontSize: 11.5, fontFace: MONO, color: "D5DDEF", lineSpacingMultiple: 1.2, margin: 0 });
  lib.arrowR(s, 4.12, 3.5, 0.45);
  const dbs = [["aDb[0]", "\"main\"", "파일 DB · 스키마\naDbStatic[2] 안 첫 자리", LAY[5][3]],
               ["aDb[1]", "\"temp\"", "임시 객체 — 파일 or 메모리\n(safety_level OFF, 실측)", LAY[6][3]],
               ["aDb[2..]", "ATTACH된 DB", "sqlite3Attach()가 배열을 늘린다\n(attach.c : 461)", C.acc]];
  dbs.forEach(function (d, i) {
    const y = 1.85 + i * 1.25;
    card2(s, 4.75, y, 4.4, 1.08, C.tint2, C.lineC);
    s.addShape(P, { x: 4.95, y: y + 0.18, w: 0.95, h: 0.4, rectRadius: 0.05, fill: { color: d[3] } });
    s.addText(d[0], { x: 4.95, y: y + 0.18, w: 0.95, h: 0.4, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
    s.addText(d[1], { x: 6.0, y: y + 0.18, w: 3.0, h: 0.4, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(d[2], { x: 4.95, y: y + 0.6, w: 4.1, h: 0.42, fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  lib.bullets(s, [
    "zDbSName 문자열이 곧 이름 — openDatabase가 \"main\"/\"temp\"로 적는다(32장)",
    "예비 57장: ATTACH의 실제 코드"
  ], 9.45, 2.0, 3.3, 2.4, { fs: 12.5, gap: 8 });
  s.addText("왜 배열인가 — 하나의 SQL이 여러 DB를 건드릴 수 있어서(조인·트리거). 인덱스 iDb가 전 코드에서 따라다닌다.", { x: M, y: 5.85, w: 11.9, h: 0.6, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
})();

(function () { // 19. struct Vdbe
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "struct Vdbe 골격 — 문 하나의 몸", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 3.8, fs: 13, file: "src/vdbeInt.h : struct Vdbe (발췌)",
    lines: [
      ["struct Vdbe {", 0],
      ["  sqlite3 *db;      /* The database connection ... */", 0],
      ["  int pc;           /* The program counter */", 1],
      ["  Mem *aMem;        /* The memory locations */", 1],
      ["  VdbeCursor **apCsr; /* One element per open cursor */", 0],
      ["  Op *aOp;          /* Space to hold the program */", 1],
      ["  /* ... pParse·nOp 등 이하는 7주 본체에서 */", 2],
      ["};", 0]
    ],
    caption: "해설: aOp=프로그램, aMem=레지스터, apCsr=커서, pc=실행 위치 — 오늘은 이 네 단어만."
  });
  lib.bullets(s, [
    "불투명 타입 sqlite3_stmt의 실체가 바로 이 구조체",
    "aOp[] 하나가 EXPLAIN 표 한 줄(3주 미리보기)",
    "pc 하나가 step↔step 재개를 가능하게 한다(코루틴처럼)",
    "선언만 — 실행기 해부는 7주"
  ], 8.6, 1.85, 4.15, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 20. struct Parse
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "struct Parse 골격 — 컴파일 중 상태", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 3.8, fs: 13, file: "src/sqliteInt.h : struct Parse (발췌)",
    lines: [
      ["struct Parse {", 0],
      ["  sqlite3 *db;   /* The main database structure */", 0],
      ["  Vdbe *pVdbe;   /* An engine for executing bytecode */", 0],
      ["  u8 nested;     /* Number of nested calls to the ... */", 1],
      ["  int nErr;      /* Number of errors seen */", 0],
      ["  int nMem;      /* Number of memory cells used so far */", 0],
      ["  /* ... zErrMsg·레이블 계좌 등 이하 생략 — 5주 */", 2],
      ["};", 0]
    ],
    caption: "해설: 파서와 코드 생성기가 같은 객체를 공유 — '파싱하면서 명령어를 뿌린다'의 근거(5주)."
  });
  lib.bullets(s, [
    "pVdbe를 품고 있다 — 트리를 만들며 곧장 aOp로 쓴다",
    "nMem/nTab — 레지스터·커서 번호를 붙여주는 계좌",
    "수명은 prepare 동안만 — stmt와 다르다",
    "5주 %extra_context가 넘겨 주는 바로 그 객체"
  ], 8.6, 1.85, 4.15, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 21. Table / Index
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "struct Table / struct Index — 스키마 객체", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 6.0, h: 3.9, fs: 12.5, file: "src/sqliteInt.h : struct Table (발췌)",
    lines: [
      ["struct Table {", 0],
      ["  char *zName;   /* Name of the table or view */", 0],
      ["  Column *aCol;  /* Information about each column */", 0],
      ["  Index *pIndex; /* List of SQL indexes ... */", 0],
      ["  Pgno tnum;     /* Root BTree page for this ... */", 1],
      ["  i16 iPKey;     /* aCol[iPKey] = rowid, if >= 0 */", 1],
      ["  /* ... nCol·tabFlags 등 이하 생략 — 6주에서 */", 2],
      ["};", 0]
    ],
    caption: "해설: tnum=루트 페이지(10주), iPKey=INTEGER PRIMARY KEY 특별 대우의 근거."
  });
  lib.codeCard(s, {
    x: 6.85, y: 1.7, w: 5.88, h: 3.9, fs: 12.5, file: "src/sqliteInt.h : struct Index (발췌)",
    lines: [
      ["struct Index {", 0],
      ["  char *zName;   /* Name of this index */", 0],
      ["  i16 *aiColumn; /* Which columns are used */", 0],
      ["  Table *pTable; /* The SQL table being indexed */", 1],
      ["  Pgno tnum;     /* DB Page containing root */", 0],
      ["  u16 nKeyCol;   /* key를 이루는 열 수 */", 0],
      ["  /* ... aiRowLogEst 등 — 9주 ANALYZE에서 */", 2],
      ["};", 0]
    ],
    caption: "해설: 인덱스는 테이블과 별개 객체 — 9주 플래너의 재료."
  });
  s.addText("둘 다 CREATE 문이 파싱되어 만들어진다 — \"스키마는 SQL 그 자체\"(6주 상세).", { x: M, y: 6.15, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 22. Expr / Select
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "struct Expr / struct Select — 파서 트리 노드", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 6.0, h: 3.7, fs: 12.5, file: "src/sqliteInt.h : struct Expr (발췌)",
    lines: [
      ["struct Expr {", 0],
      ["  u8 op;           /* Operation performed by node */", 1],
      ["  union {", 0],
      ["    char *zToken;  /* Token value, dequoted */", 0],
      ["    int iValue;    /* if EP_IntValue */", 0],
      ["  } u;", 0],
      ["  Expr *pLeft;     /* Left subnode */", 0],
      ["  Expr *pRight;    /* Right subnode */", 0],
      ["  int iTable;      /* TK_COLUMN: cursor number */", 0],
      ["  /* ... iColumn 등 이하 생략 — 5·6주에서 */", 2],
      ["};", 0]
    ],
    caption: "해설: op가 TK_* — 토크나이저의 상수가 트리 노드 이름으로 재등장(4주)."
  });
  lib.codeCard(s, {
    x: 6.85, y: 1.7, w: 5.88, h: 3.7, fs: 12.5, file: "src/sqliteInt.h : struct Select (발췌)",
    lines: [
      ["struct Select {", 0],
      ["  ExprList *pEList;  /* The fields of the result */", 0],
      ["  SrcList *pSrc;     /* The FROM clause */", 0],
      ["  Expr *pWhere;      /* The WHERE clause */", 1],
      ["  ExprList *pOrderBy; /* The ORDER BY clause */", 0],
      ["  Select *pPrior;  /* Prior select in compound */", 0],
      ["  /* ... pGroupBy·pHaving·pLimit 등 이하 생략 */", 2],
      ["};", 0]
    ],
    caption: "해설: SELECT 문법 절이 필드로 그대로 — 문법과 자료구조의 1:1."
  });
  s.addText("오늘은 \"이름과 위치\"만 — 5주에 예시 쿼리의 트리 전체를 그린다.", { x: M, y: 6.25, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 23. 읽는 법 규약
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "내부 계약 · sqliteInt.h", title: "struct 읽는 법 규약 — 이 수업의 약속", type: "T2 개념" });
  card2(s, M, 1.8, 6.0, 3.6, C.accSoft, C.acc);
  s.addText("규칙 3가지", { x: M + 0.3, y: 2.02, w: 5.4, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("① 필드는 5개 이내만 발췌한다\n② 나머지는 담당 주차에 연다\n③ 발췌 헤더는 항상\n    \"파일 : struct 이름\"\n— 15~22장이 전부 이 규칙의 적용", { x: M + 0.3, y: 2.52, w: 5.4, h: 2.7, fontSize: 14, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.4, margin: 0 });
  lib.bullets(s, [
    "왜 5개 — struct 하나가 100필드 시대, 전부는 교재가 아니다",
    "왜 규칙 — 매주 같은 형식이면 여러분도 코드로 검증 가능",
    "검증 명령: git grep -n \"struct sqlite3 {\" src/sqliteInt.h"
  ], 7.0, 2.0, 5.7, 2.9, { fs: 14, gap: 10 });
  s.addText("struct는 회원 명부가 아니라 활동상 — 필드보다 \"누가 이 필드를 쓰나\"(추적)가 이해의 문이다. 다음 절부터 추적.", { x: M, y: 5.85, w: 12.0, h: 0.6, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
})();

// ============================================================ 24~28. 8계층 정식판
(function () { // 24. 정식판
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도", title: "8계층 아키텍처 — 정식 판 (계층색 확정)", type: "T4 다이어그램" });
  lib.diagramB(s, []);
  lib.noteChip(s, M, 6.62, 11.6, "공고 — 이 8색이 13개 덱의 모든 다이어그램·코드 하이라이트 기준색이다. 계층↔파일 대응은 다음 2장 표.");
  s.addNotes("1주차 미리보기 판과 같은 그림이지만 이제 전 계층을 '우리가 곧 갈 곳'으로 공고. 여기서 색이 확정되므로 강조 없는 판.");
})();

(function () { // 25. 대응표 (상)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도", title: "계층 ↔ 파일 대응표 (상) — ①~④", type: "T4 다이어그램" });
  const rows = [
    ["①", "Interface", "main.c legacy.c vdbeapi.c shell.c  (+prepare.c)", "2~3주"],
    ["②", "Tokenizer", "tokenize.c  ★keywordhash.h", "4주"],
    ["③", "Parser", "parse.y  ★parse.c · tool/lemon.c", "5주"],
    ["④", "Code Generator", "build.c resolve.c expr.c select.c where.c func.c vtab.c", "6·8·9·13주"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.85 + i * 1.05;
    card2(s, M, y, 12.1, 0.9, i % 2 ? C.tint2 : "FFFFFF", C.lineC);
    s.addShape(P, { x: M + 0.12, y: y + 0.26, w: 0.38, h: 0.38, rectRadius: 0.04, fill: { color: LAY[i][3] } });
    s.addText(r[0], { x: M + 0.12, y: y + 0.26, w: 0.38, h: 0.38, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(r[1], { x: M + 0.66, y: y, w: 2.5, h: 0.9, fontSize: 15, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 3.3, y: y, w: 6.9, h: 0.9, fontSize: 12.5, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 10.3, y: y, w: 1.7, h: 0.9, align: "right", fontSize: 13, bold: true, fontFace: KR, color: LAY[i][3], valign: "middle", margin: 0 });
  });
  s.addText("★ = 빌드 생성물 — parse.c·keywordhash.h의 산실은 1주 그림 D. 파서(③)는 문법 원본 parse.y가 진짜 소스.", { x: M, y: 6.25, w: 11.9, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("지난주 질문의 완성 — parse.c는 ③ 계층의 생성물, lemon이라는 도구가 만들었다.", { x: M, y: 6.62, w: 11.9, h: 0.35, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 26. 대응표 (하)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도", title: "계층 ↔ 파일 대응표 (하) — ⑤~⑧ + ★", type: "T4 다이어그램" });
  const rows = [
    ["⑤", "VDBE", "vdbe.c vdbeaux.c vdbemem.c  ★opcodes.h", "7주"],
    ["⑥", "B-Tree", "btree.c btreeInt.h  (+ doc/fileformat2.html)", "10주"],
    ["⑦", "Pager", "pager.c wal.c pcache.c pcache1.c", "11주"],
    ["⑧", "OS Interface", "os.c os_unix.c os_win.c", "12주"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.85 + i * 0.98, L = LAY[i + 4];
    card2(s, M, y, 12.1, 0.84, i % 2 ? C.tint2 : "FFFFFF", C.lineC);
    s.addShape(P, { x: M + 0.12, y: y + 0.23, w: 0.38, h: 0.38, rectRadius: 0.04, fill: { color: L[3] } });
    s.addText(r[0], { x: M + 0.12, y: y + 0.23, w: 0.38, h: 0.38, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(r[1], { x: M + 0.66, y: y, w: 2.5, h: 0.84, fontSize: 15, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 3.3, y: y, w: 6.9, h: 0.84, fontSize: 12.5, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(r[3], { x: M + 10.3, y: y, w: 1.7, h: 0.84, align: "right", fontSize: 13, bold: true, fontFace: KR, color: L[3], valign: "middle", margin: 0 });
  });
  card2(s, M, 5.85, 12.1, 1.0, C.accSoft, C.acc);
  s.addText("★ 생성물 4종의 자리 — ★keywordhash.h(②) ★parse.c(③) ★opcodes.h(⑤) ★sqlite3.c(전체 조립, 루트).\n3.54.1에서는 공개 헤더도 원본 src/sqlite.h.in → ★루트 sqlite3.h 2단계(6장, 버전 노트).", { x: M + 0.28, y: 5.85, w: 11.6, h: 1.0, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 27. 왜 이렇게 쌓았나
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도", title: "왜 이렇게 쌓았나 — 의존성은 단방향", type: "T2 개념" });
  const steps = LAY.map(function (L, i) {
    return [String(i + 1), L[0], L[3]];
  });
  const bw2 = 1.32, gap2 = 0.13, x0 = M + (12.13 - (8 * bw2 + 7 * gap2)) / 2;
  steps.forEach(function (st, i) {
    const x = x0 + i * (bw2 + gap2), y = 2.0;
    s.addShape(P, { x: x, y: y, w: bw2, h: 0.85, rectRadius: 0.05, fill: { color: st[2], transparency: 25 }, line: { color: st[2], width: 1 } });
    s.addText(st[0] + " " + st[1], { x: x + 0.04, y: y, w: bw2 - 0.08, h: 0.85, align: "center", valign: "middle", fontSize: 10.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    if (i < 7) lib.arrowR(s, x + bw2 + 0.005, y + 0.42, gap2 - 0.01);
  });
  s.addText("화살표가 아래로만 — \"각 계층은 바로 아래 계층만 안다\"", { x: M, y: 3.1, w: 11.9, h: 0.4, align: "center", fontSize: 15, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  lib.bullets(s, [
    "④ 코드 생성기는 ⑤ VDBE의 명령어를 발행하지만 ⑥의 페이지를 직접 읽지 않는다",
    "⑤는 ⑥ 커서를 통해서만 파일 세계에 닿는다 — ⑦⑧은 ⑤에게 보이지 않는다",
    "바꿔 낄 수 있다 — VFS를 다른 테이블로 갈아끼워도 위 계층은 재컴파일 없이 동작(12주)",
    "테스트도 계층별로 가능해진다 — 아래 계층을 가짜로 갈아끼우는 시연(11·14주)"
  ], M, 3.75, 12.0, 2.3, { fs: 14.5, gap: 9 });
  s.addText("이 단방향 규칙 하나가 \"22만 줄을 15주에 읽는\" 근거 — 층 하나씩, 각 층의 어휘만 배우면 된다.", { x: M, y: 6.3, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
})();

(function () { // 28. 아래 계층은 위를 모른다
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도", title: "아래 계층은 위를 모른다 — 좋은 계층화의 정의", type: "T2 개념" });
  s.addText("\"VFS는 SQL의 존재를 모른다.\"", { x: M, y: 1.75, w: 10.5, h: 0.8, fontSize: 30, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const rows = [
    ["os.c / os_unix.c (⑧)", "아는 것: 파일 경로·오프셋·바이트", "모르는 것: SQL, 페이지, 트랜잭션"],
    ["btree.c (⑥)", "아는 것: 페이지 번호·셀·커서", "모르는 것: SELECT, 인덱스 선택"],
    ["vdbe.c (⑤)", "아는 것: 명령어·레지스터·커서", "모르는 것: 텍스트가 어떤 문법이었는지"]
  ];
  rows.forEach(function (r, i) {
    const y = 2.85 + i * 1.05;
    card2(s, M, y, 12.1, 0.9, i % 2 ? C.tint2 : "FFFFFF", C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 3.3, h: 0.9, fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.75, y: y, w: 4.3, h: 0.9, fontSize: 12.5, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 8.15, y: y, w: 3.8, h: 0.9, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("질문 도구: \"이 함수는 몇 계층의 단어를 쓰고 있나?\" — 단어만 보면 파일의 층이 보인다. 역방향 include가 나오면 설계 예외를 의심.", { x: M, y: 6.2, w: 12.0, h: 0.6, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
})();

// ============================================================ 29~36. T5 추적 openDatabase
(function () { // 29. 추적 개시
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open", title: "추적 개시 — sqlite3_open_v2는 얇은 포장지", type: "T5 추적" });
  lib.trace(s, {
    step: "0 / 4",
    stack: [["sqlite3_open_v2()", "main.c", "cur"], ["openDatabase()", "main.c"]],
    file: "src/main.c : sqlite3_open_v2()",
    lines: [
      ["int sqlite3_open_v2(", 0],
      ["  const char *filename,   /* Database filename (UTF-8) */", 0],
      ["  sqlite3 **ppDb,         /* OUT: SQLite db handle */", 0],
      ["  int flags,              /* Flags */", 0],
      ["  const char *zVfs        /* Name of VFS module to use */", 0],
      ["){", 0],
      ["  return openDatabase(filename, ppDb,", 1],
      ["             (unsigned int)flags, zVfs);", 1],
      ["}", 0]
    ],
    caption: "해설: 공개 API는 단순 위임 — 진짜 일은 static 함수 openDatabase가. 앞으로 4단계."
  });
  s.addNotes("T5 첫 장. 래퍼→실체 구조는 SQLite API의 일반 패턴(prepare_v2도 마찬가지, 3주). flags는 6장·64장 예비에서.");
})();

(function () { // 30. openDatabase 1 — 할당
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open 1/4", title: "openDatabase 1단계 — 연결 객체 할당", type: "T5 추적" });
  lib.trace(s, {
    step: "1 / 4",
    stack: [["sqlite3_open_v2()", "main.c"], ["openDatabase()", "main.c", "cur"], ["sqlite3MallocZero()", "malloc.c"]],
    file: "src/main.c : openDatabase() — 할당",
    lines: [
      ["  /* Allocate the sqlite data structure */", 2],
      ["  db = sqlite3MallocZero( sizeof(sqlite3) );", 1],
      ["  if( db==0 ) goto opendb_out;   /* OOM 공통 출구 */", 0],
      ["  /* ... 뮤텍스 결정 갈래 10줄 생략 (예비 59장) ... */", 2],
      ["  sqlite3_mutex_enter(db->mutex);", 0],
      ["  db->errMask = (flags & SQLITE_OPEN_EXRESCODE)!=0", 0],
      ["                ? 0xffffffff : 0xff;", 0],
      ["  db->nDb = 2;", 1],
      ["  db->eOpenState = SQLITE_STATE_BUSY;", 0],
      ["  db->aDb = db->aDbStatic;   /* aDb[0], aDb[1] 자리 */", 1],
      ["  /* ... 기본 플래그 30여 줄 생략 ... */", 2]
    ],
    caption: "해설: sizeof(sqlite3) 통째로 0 초기화 — nDb=2, aDbStatic[2]가 main/temp 두 자리(18장)."
  });
  s.addNotes("goto opendb_out = 함수 끝의 일괄 정리 지점. '할당 즉시 0으로'가 SQLite 스타일 — 42장 규약과 연결.");
})();

(function () { // 31. openDatabase 2 — VFS 선택
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open 2/4", title: "openDatabase 2단계 — VFS 선택 (⑧ 첫 접촉)", type: "T5 추적" });
  lib.trace(s, {
    step: "2 / 4",
    stack: [["sqlite3_open_v2()", "main.c"], ["openDatabase()", "main.c", "cur"], ["sqlite3ParseUri()", "main.c"], ["sqlite3_vfs_find()", "os.c · ⑧"]],
    file: "src/main.c : openDatabase() → sqlite3ParseUri()",
    lines: [
      ["  rc = sqlite3ParseUri(zVfs, zFilename, &flags, &db->pVfs,", 1],
      ["                       &zOpen, &zErrMsg);", 1],
      ["  if( rc!=SQLITE_OK ){ ... goto opendb_out; }", 0],
      ["  assert( db->pVfs!=0 );", 1],
      ["", 0],
      ["  /* sqlite3ParseUri() 안에서 (main.c : 3351 발췌): */", 2],
      ["  *ppVfs = sqlite3_vfs_find(zVfs);", 1],
      ["  if( *ppVfs==0 ){", 0],
      ["    *pzErrMsg = sqlite3_mprintf(\"no such vfs: %s\", zVfs);", 0],
      ["    rc = SQLITE_ERROR;", 0],
      ["  }", 0]
    ],
    caption: "해설: 파일명·URI 해석이 VFS 지정까지 겸한다 — db->pVfs가 ⑧ 계층과의 접점(12주 본체)."
  });
  s.addNotes("zVfs가 NULL이면 기본 VFS(unix). 'no such vfs' 오류 문자열이 이 안에서 만들어진다 — 43장 에러 규약 사례.");
})();

(function () { // 32. openDatabase 3 — B-tree 열기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open 3/4", title: "openDatabase 3단계 — B-tree 열기 (⑥ 접촉)", type: "T5 추적" });
  lib.trace(s, {
    step: "3 / 4",
    stack: [["sqlite3_open_v2()", "main.c"], ["openDatabase()", "main.c", "cur"], ["sqlite3BtreeOpen()", "btree.c · ⑥"]],
    file: "src/main.c : openDatabase() — backend",
    lines: [
      ["  /* Open the backend database driver */", 2],
      ["  rc = sqlite3BtreeOpen(db->pVfs, zOpen, db, &db->aDb[0].pBt,", 1],
      ["                       0, flags | SQLITE_OPEN_MAIN_DB);", 1],
      ["  if( rc!=SQLITE_OK ){ sqlite3Error(db, rc); goto opendb_out; }", 0],
      ["  sqlite3BtreeEnter(db->aDb[0].pBt);", 0],
      ["  db->aDb[0].pSchema = sqlite3SchemaGet(db, db->aDb[0].pBt);", 0],
      ["  sqlite3BtreeLeave(db->aDb[0].pBt);", 0],
      ["  db->aDb[1].pSchema = sqlite3SchemaGet(db, 0);  /* temp */", 1],
      ["", 0],
      ["  db->aDb[0].zDbSName = \"main\";", 1],
      ["  db->aDb[1].zDbSName = \"temp\";", 0]
    ],
    caption: "해설: 파일을 '여는' 순간 — 이때 읽는 것은 없고 페이지 세계의 문만 (10주에서 파일 헤더를 읽는다)."
  });
  s.addNotes("aDb[0].pBt = main DB의 B-tree 핸들. 스키마 로드는 미룬다 — 첫 쿼리 때(3주 prepare). zDbSName이 18장 이름표.");
})();

(function () { // 33. openDatabase 4 — 내장 함수
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open 4/4", title: "openDatabase 4단계 — 내장 함수 등록 (④ 접촉)", type: "T5 추적" });
  lib.trace(s, {
    step: "4 / 4",
    stack: [["sqlite3_open_v2()", "main.c"], ["openDatabase()", "main.c", "cur"], ["RegisterPerConnection()", "func.c · ④ 등록"]],
    file: "src/main.c : openDatabase() → src/func.c : 2350",
    lines: [
      ["  /* Register all built-in functions, but do not attempt to", 2],
      ["  ** read the database schema yet. */", 2],
      ["  sqlite3Error(db, SQLITE_OK);", 0],
      ["  sqlite3RegisterPerConnectionBuiltinFunctions(db);", 1],
      ["  rc = sqlite3_errcode(db);", 0],
      ["", 0],
      ["  /* func.c : 2350 — 본체는 뜻밖에 짧다: */", 2],
      ["  void sqlite3RegisterPerConnectionBuiltinFunctions(sqlite3 *db){", 0],
      ["    int rc = sqlite3_overload_function(db, \"MATCH\", 2);", 1],
      ["    assert( rc==SQLITE_NOMEM || rc==SQLITE_OK );", 0],
      ["  }", 0]
    ],
    caption: "해설: 대부분의 내장 함수는 전역 단계(예비 60장)에 이미 등록 — 연결 단위는 MATCH뿐."
  });
  s.addNotes("놀란 지점으로 수업: '내장 함수 등록'인데 3줄. 함수 대부분의 등록처는 sqlite3_initialize — 60장 심화에서 회수. 8주 func.c와 연결.");
})();

(function () { // 34. 열기만 했는데 계층 4개
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open 정리", title: "열기만 했는데 계층 4개 — open도 준비된 여행", type: "T4 다이어그램" });
  lib.diagramB(s, [0, 3, 5, 7], "경로: ① open_v2/openDatabase → ⑧ vfs_find → ⑥ BtreeOpen → ④ 함수 등록.");
  s.addNotes("①에서 세 계층으로 내려간 뒤 ①으로 복귀. SQL 파싱(②③)은 아직 — open은 문법을 모른 채 겨우 준비만 한다(51장 질문 ①의 근거).");
})();

(function () { // 35. 호출 스택 읽는 법
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 도구", title: "호출 스택 읽는 법 — T5 표준 레이아웃 규격", type: "T2 개념" });
  card2(s, M, 1.8, 3.6, 4.1, C.accSoft, C.acc);
  s.addText("좌 30% — 호출 스택", { x: M + 0.25, y: 2.0, w: 3.1, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("위 = 부르는 쪽, 아래 = 일하는 쪽\n주황 박스 = 지금 보는 함수\n박스 아래 작은 글씨 = 파일", { x: M + 0.25, y: 2.5, w: 3.15, h: 1.5, fontSize: 12.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.3, margin: 0 });
  s.addText("스택 = 계층의 세로 표현\n(3주 명제: 스택 깊이 =\n계층 깊이)", { x: M + 0.25, y: 4.2, w: 3.15, h: 1.3, fontSize: 12.5, bold: true, fontFace: KR, color: "9A5B08", lineSpacingMultiple: 1.3, margin: 0 });
  card2(s, 4.55, 1.8, 8.15, 4.1, C.tint2, C.lineC);
  s.addText("우 60% — 코드 발췌 (codeCard)", { x: 4.85, y: 2.0, w: 7.5, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  lib.bullets(s, [
    "헤더: \"SQLite 3.54.1 — 파일 : 함수()\" — 라인 번호 없음(버전 흔들림 방지)",
    "하이라이트 한 색 ≤ 3줄, 원본 주석 유지, 생략은 '...'로 표시",
    "하단 오른쪽: 단계 n/m 칩",
    "발췌 아래 '해설:' 한 줄 — 이 수업의 고정 형식"
  ], 4.85, 2.5, 7.4, 2.0, { fs: 13.5, gap: 8 });
  lib.codeCard(s, {
    x: 4.85, y: 4.62, w: 7.55, h: 1.16, fs: 11, file: "src/main.c : openDatabase()  ← 형식 예시",
    lines: [
      ["  sqlite3_mutex_enter(db->mutex);   /* 하이라이트 예 */", 1],
      ["  ...                               /* 생략 표시 */", 2]
    ],
    caption: ""
  });
  s.addText("이 틀은 3주에서 확립되어 이후 매주 쓰인다 — 오늘 5장(29~33장)이 예고판.", { x: M, y: 6.2, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 36. 스택 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · open 정리", title: "지금까지의 스택 — 프레임 6개, 계층 4개", type: "T5 추적" });
  const frames = [
    ["sqlite3_open_v2()", "main.c", "①"],
    ["openDatabase()", "main.c", "①"],
    ["sqlite3ParseUri()", "main.c", "①"],
    ["sqlite3_vfs_find()", "os.c", "⑧"],
    ["sqlite3BtreeOpen()", "btree.c", "⑥"],
    ["sqlite3RegisterPerConnection...", "func.c", "④"]
  ];
  frames.forEach(function (f, i) {
    const y = 1.75 + i * 0.76;
    s.addShape(P, { x: M, y: y, w: 6.7, h: 0.62, rectRadius: 0.05, fill: { color: i % 2 ? C.tint2 : C.tint }, line: { color: C.lineC, width: 0.6 } });
    s.addText(f[0], { x: M + 0.2, y: y + 0.03, w: 4.9, h: 0.3, fontSize: 12, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(f[1], { x: M + 0.2, y: y + 0.33, w: 4.9, h: 0.25, fontSize: 9.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addShape(P, { x: M + 5.55, y: y + 0.14, w: 0.9, h: 0.34, rectRadius: 0.04, fill: { color: LAY[["①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧"].indexOf(f[2])][3] } });
    s.addText(f[2] + " 계층", { x: M + 5.55, y: y + 0.14, w: 0.9, h: 0.34, align: "center", valign: "middle", fontSize: 10, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    if (i < 5) lib.arrowD(s, M + 0.42, y + 0.625, 0.13);
  });
  card2(s, 7.7, 1.85, 5.0, 4.3, C.tint, C.lineC);
  s.addText("읽는 요령", { x: 8.0, y: 2.08, w: 4.4, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("① 아래로 갈수록 '아는 것이 적어진다'\n\n② 4·5번째 프레임은 형제 —\n    openDatabase가 순서대로 호출\n\n③ 아직 ② 토크나이저·③ 파서 프레임\n    없음 — open은 SQL을 모른다", { x: 8.0, y: 2.58, w: 4.4, h: 3.3, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
  s.addText("이 세로 막대를 기억하라 — 3주에 gdb bt로 완전히 똑같은 모양을 화면에서 본다.", { x: M, y: 6.4, w: 11.9, h: 0.35, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
})();

// ============================================================ 37~46. 규모·규약·amalgamation
(function () { // 37. 코드 규모 감각
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도 · 규모", title: "코드 규모 감각 — src/*.c 줄 수 TOP10 (실측)", type: "T2 개념" });
  const rows = [
    ["src/btree.c", 11658, "⑥ B-Tree · 10주", LAY[5][3]],
    ["src/test1.c", 9691, "테스트 글루 (test*.c 47개 중 최대)", C.mut],
    ["src/vdbe.c", 9573, "⑤ VDBE 실행기 · 7주", LAY[4][3]],
    ["src/select.c", 9127, "④ SELECT 오케스트레이터 · 6주", LAY[3][3]],
    ["src/os_unix.c", 8589, "⑧ unix VFS · 12주", LAY[7][3]],
    ["src/where.c", 7913, "④ 플래너 · 9주", LAY[3][3]],
    ["src/pager.c", 7910, "⑦ Pager · 11주", LAY[6][3]],
    ["src/expr.c", 7848, "④ 표현식 코드화 · 6주", LAY[3][3]],
    ["src/json.c", 5914, "④ 내장 JSON 함수 · 8주", LAY[3][3]],
    ["src/build.c", 5892, "④ 스키마 구축 · 6주", LAY[3][3]]
  ];
  rows.forEach(function (r, i) {
    const y = 1.78 + i * 0.452;
    s.addShape(P, { x: M, y: y, w: 12.1, h: 0.4, rectRadius: 0.03, fill: { color: i % 2 ? C.tint2 : "FFFFFF" }, line: { color: C.lineC, width: 0.4 } });
    s.addText(r[0], { x: M + 0.18, y: y, w: 2.35, h: 0.4, fontSize: 11.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    const bl = 3.0 * r[1] / 11658;
    s.addShape(P, { x: M + 2.65, y: y + 0.09, w: bl, h: 0.22, rectRadius: 0.02, fill: { color: r[3] } });
    s.addText(String(r[1]).replace(/\B(?=(\d{3})+(?!\d))/g, ","), { x: M + 5.8, y: y, w: 1.15, h: 0.4, fontSize: 11.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", align: "right", margin: 0 });
    s.addText(r[2], { x: M + 7.25, y: y, w: 4.7, h: 0.4, fontSize: 10.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("wc -l src/*.c | sort -rn | head — src/*.c 합계 209,026줄. 색 = 담당 계층. test*.c는 테스트 하네스용 — '핵심 TOP'에서 빼면 btree·vdbe·select가 삼두마차.", { x: M, y: 6.4, w: 12.1, h: 0.5, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  s.addNotes("실측값 그대로. 만 줄 문턱이 btree.c 하나 — 읽기 전략(부분 독해)이 왜 필요한지 숫자로 확인.");
})();

(function () { // 38. SQLITE_PRIVATE
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 관용구", title: "SQLITE_PRIVATE — amalgamation을 위한 은닉", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 3.9, fs: 12.5, file: "루트 ★sqlite3.c 머리 + tool/mksqlite3c.tcl",
    lines: [
      ["/* ★sqlite3.c (amalgamation) 머리 — 조립 시 삽입 */", 2],
      ["#ifndef SQLITE_PRIVATE", 0],
      ["# define SQLITE_PRIVATE static", 1],
      ["#endif", 0],
      ["", 0],
      ["/* 그 아래로 내부 함수 2,584곳에 붙는다: */", 2],
      ["SQLITE_PRIVATE void sqlite3HashInit(Hash*);", 0],
      ["", 0],
      ["# tool/mksqlite3c.tcl : 294~336 — 붙이는 쪽은 tcl", 2],
      ["  # Add the SQLITE_PRIVATE or SQLITE_API keyword ...", 0],
      ["  puts $out \"SQLITE_PRIVATE $line\"", 1]
    ],
    caption: "해설: 3.54.1 분리 트리의 src/*.c에는 이 접두가 없다 — 조립할 때 tcl이 붙여 static으로 숨긴다."
  });
  lib.bullets(s, [
    "왜 static — sqlite3.c 한 파일 안에서 내부 심볼끼리 충돌·외부 노출 방지",
    "분리 트리에서는 no-op — 우리는 이 매크로를 만나지 않는다",
    "과거 버전과 방향이 반대(소스에 있던 것을 생성 시 주입) — 56장 버전 노트"
  ], 8.6, 1.85, 4.15, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 39. UNUSED_PARAMETER
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 관용구", title: "UNUSED_PARAMETER 계열 — 경고 회피 관용구", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 3.7, fs: 13, file: "src/sqliteInt.h : UNUSED_PARAMETER",
    lines: [
      ["#define UNUSED_PARAMETER(x) (void)(x)", 1],
      ["#define UNUSED_PARAMETER2(x,y) UNUSED_PARAMETER(x),UNUSED_PARAMETER(y)", 0],
      ["", 0],
      ["/* 실제 사용 — src/main.c : 1265 (발췌) */", 2],
      ["#else", 0],
      ["  UNUSED_PARAMETER(db);   /* 이 갈래에서만 안 쓰이는 인자 */", 1],
      ["#endif", 0]
    ],
    caption: "해설: (void)로 캐스트해 '미사용'을 컴파일러에게 알린다 — 빌드 옵션 갈래에서 자주 등장."
  });
  lib.bullets(s, [
    "왜 필요 — SQLITE_OMIT_* 갈래마다 쓰는 인자가 달라진다",
    "이름을 NotUsed로 짓는 것도 같은 목적의 문화",
    "여러분의 #ifdef 실험에서도 곧 필요해진다"
  ], 8.6, 1.85, 4.15, 3.3, { fs: 13, gap: 8 });
})();

(function () { // 40. ALWAYS / NEVER
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 관용구", title: "ALWAYS / NEVER — 검증 가능한 불변식 표기", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 4.0, fs: 12.5, file: "src/sqliteInt.h : ALWAYS() / NEVER()",
    lines: [
      ["#if defined(SQLITE_OMIT_AUXILIARY_SAFETY_CHECKS)", 2],
      ["# define ALWAYS(X)      (1)", 0],
      ["# define NEVER(X)       (0)", 0],
      ["#elif !defined(NDEBUG)", 0],
      ["# define ALWAYS(X)      ((X)?1:(assert(0),0))", 1],
      ["# define NEVER(X)       ((X)?(assert(0),1):0)", 1],
      ["#else", 0],
      ["# define ALWAYS(X)      (X)", 0],
      ["# define NEVER(X)       (X)", 0],
      ["#endif", 0],
      ["", 0],
      ["/* 사용예 — src/pager.c : 3140 */  if( NEVER(pPg==0) ) return;", 2]
    ],
    caption: "해설: '절대 오지 않는다'는 주장을 코드로 — 디버그 빌드에서 틀리면 즉시 assert 크래시."
  });
  lib.bullets(s, [
    "방어 코드가 '죽은 코드'로 집계되지 않게 하는 장치",
    "정식 취급은 14주 — 커버리지(MC/DC) 측정과 짝",
    "발췌 곳곳에서 이미 봤다 — 앞으로 밑줄 치면서 읽자"
  ], 8.6, 1.85, 4.15, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 41. testcase()
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 관용구", title: "testcase() — 코드 안의 테스트", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 4.15, fs: 12.5, file: "src/sqliteInt.h : testcase() + src/main.c 사용예",
    lines: [
      ["#if defined(SQLITE_MUTATION_TEST)", 2],
      ["# define testcase(X)", 0],
      ["#elif defined(SQLITE_COVERAGE_TEST) || defined(SQLITE_DEBUG)", 0],
      ["# define testcase(X)  if( X ){ sqlite3CoverageCounter +=", 1],
      ["                            (unsigned)__LINE__; }", 1],
      ["#else", 0],
      ["# define testcase(X)", 0],
      ["#endif", 0],
      ["", 0],
      ["/* 우리가 방금 지나온 곳 — openDatabase 안: */", 2],
      ["  testcase( (1<<(flags&7))==0x02 ); /* READONLY */", 1],
      ["  testcase( (1<<(flags&7))==0x40 ); /* RW|CREATE */", 0]
    ],
    caption: "해설: \"이 경계값이 실행됐음\"을 세는 매크로 — 30~31장 발췌에 이미 숨어 있었다."
  });
  lib.bullets(s, [
    "비트 플래그 조합·경계값이 실제로 돌았는지 기록",
    "릴리스 빌드에서는 0비용 — 사라지는 매크로",
    "테스트가 코드 안까지 들어와 있는 문화(14주)"
  ], 8.6, 1.85, 4.15, 3.6, { fs: 13, gap: 8 });
})();

(function () { // 42. sqlite3DbMallocZero
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 관용구", title: "메모리 규약 — sqlite3DbMallocZero", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.7, h: 3.7, fs: 13, file: "src/malloc.c : sqlite3DbMallocZero()",
    lines: [
      ["/* Allocate and zero memory.  If the allocation fails, make", 2],
      ["** the mallocFailed flag in the connection pointer. */", 2],
      ["void *sqlite3DbMallocZero(sqlite3 *db, u64 n){", 1],
      ["  void *p;", 0],
      ["  testcase( db==0 );", 0],
      ["  p = sqlite3DbMallocRaw(db, n);", 0],
      ["  if( p ) memset(p, 0, (size_t)n);", 1],
      ["  return p;", 0],
      ["}", 0]
    ],
    caption: "해설: 할당+0초기화+실패 기록을 한 번에 — 30장 db 할당이 바로 이 규약의 사용례."
  });
  lib.bullets(s, [
    "\"누가 free하나\"의 답 — db가 소유, 연결 종료·OOM 시 일괄 회수",
    "mallocFailed 플래그로 OOM을 예외 대신 상태로 전파",
    "lookaside 소형 풀 우선(예비 61장) — 이유는 7주 Mem"
  ], 8.6, 1.85, 4.15, 3.4, { fs: 13, gap: 8 });
})();

(function () { // 43. 에러 규약
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "코드 관용구", title: "에러 규약 — 예외 없는 C 스타일", type: "T2 개념" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 6.6, h: 2.9, fs: 12.5, file: "src/sqliteInt.h : struct sqlite3 — 오류 필드",
    lines: [
      ["  int errCode;       /* Most recent error code (SQLITE_*) */", 1],
      ["  int errByteOffset; /* Byte offset of error in SQL statement */", 0],
      ["  int errMask;       /* & result codes before returning */", 0],
      ["  int iSysErrno;     /* Errno from last system error */", 0]
    ],
    caption: "해설: 오류 상태도 연결의 필드 — 조회는 sqlite3_errcode()/errmsg()."
  });
  lib.bullets(s, [
    "반환은 언제나 rc(SQLITE_OK/ROW/ERROR...) — throw 없음",
    "상세 사유는 db->errCode + errmsg, 위치는 errByteOffset",
    "errMask — 확장 코드(EXRESCODE) on/off(예비 62장)",
    "openDatabase의 goto opendb_out = 공통 출구로 모으는 패턴"
  ], 7.5, 1.85, 5.2, 3.0, { fs: 13.5, gap: 9 });
  s.addText("규칙: 실패해도 연결은 살아 있다 — 다음 호출에서 errmsg으로 이유를 물을 수 있다(11장 v2 계약과 같은 철학).", { x: M, y: 5.0, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("참고: errByteOffset는 sqlite3_error_offset API(3.38+)의 보관소 — 버전 노트(56장) 참조.", { x: M, y: 5.45, w: 11.9, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 44. amalgamation이란
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도 · 배포 형태", title: "amalgamation — 같은 원본, 다른 세상 (다시 보기)", type: "T4 다이어그램" });
  card2(s, M, 1.9, 3.7, 3.3, C.tint2, C.lineC);
  s.addText("분리 트리 (우리)", { x: M + 0.25, y: 2.1, w: 3.2, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("src/ 125개 .c + 헤더\n+ tool/ + test/\n= 교재이자 개발 현장", { x: M + 0.25, y: 2.6, w: 3.25, h: 1.6, fontSize: 12.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.35, margin: 0 });
  s.addShape(P, { x: 4.85, y: 3.1, w: 1.3, h: 0.95, rectRadius: 0.06, fill: { color: C.ink }, shadow: sh() });
  s.addText("mksqlite3c.tcl\n조립", { x: 4.85, y: 3.1, w: 1.3, h: 0.95, align: "center", valign: "middle", fontSize: 11, fontFace: MONO, color: C.codeHl, lineSpacingMultiple: 1.15, margin: 0 });
  lib.arrowR(s, 4.42, 3.55, 0.38);
  lib.arrowR(s, 6.2, 3.55, 0.38);
  card2(s, 6.7, 1.9, 6.0, 3.3, C.accSoft, C.acc);
  s.addText("★sqlite3.c + ★sqlite3.h (배포)", { x: 7.0, y: 2.1, w: 5.4, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("파일 2개 · 271,131줄 — 세상의 SQLite 대부분이 이 형태\n장점: 배포 단순 · 전체 최적화(단일 번역 단위)\n단점: 사람이 읽기엔 부적합 — 인덱스·기호 추적이 어렵다", { x: 7.0, y: 2.6, w: 5.35, h: 2.3, fontSize: 12.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.35, margin: 0 });
  lib.bullets(s, [
    "1주 그림 D의 마지막 칸이 곧 이 장 — 도구 동작은 다음 장",
    "같은 원본에서 두 세상 — 우리는 왼쪽으로 공부한다(46장)"
  ], M, 5.5, 11.9, 1.0, { fs: 13.5, gap: 6 });
})();

(function () { // 45. mksqlite3c.tcl의 동작
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도 · 배포 형태", title: "mksqlite3c.tcl의 동작 — 텍스트로 이어 붙이기", type: "T2 개념" });
  const rows = [
    ["① 의존 순서 확정", "선언이 쓰이기 전에 나오도록 src/*.c 순서를 정렬"],
    ["② #include 텍스트 치환", "전처리기가 아니라 tcl이 파일 내용으로 대체"],
    ["③ SQLITE_PRIVATE 주입", "내부 함수 앞에 static 붙임 — 38장에서 봄"],
    ["④ 헤더·꼬리 부착", "sqlite3.h(★)를 포함하고 구성 요소가 찍힌다"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.85 + i * 0.98;
    card2(s, M, y, 12.1, 0.84, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.28, y: y, w: 3.1, h: 0.84, fontSize: 14, bold: true, fontFace: KR, color: i === 2 ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.6, y: y, w: 8.2, h: 0.84, fontSize: 13, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("이 스크립트 자체가 증거 — '배포 단순성'이 설계를 이끈 사례(15주 교훈 ⑤로 회수).", { x: M, y: 5.9, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("Tcl이 필요한 이유를 1주에서 봤다 — 빌드 도구 2종이 tcl 스크립트다.", { x: M, y: 6.3, w: 11.9, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 46. 분리 트리인 이유
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "지도 · 배포 형태", title: "이 수업이 분리 트리인 이유", type: "T2 개념" });
  const cols = [
    ["읽기", "파일 = 주제 — 파일명만으로 계층·담당 주차를 안다", "271,131줄 파일엔 목차가 없다"],
    ["탐색", "git grep 'func(' src/xxx.c — 기호가 파일로 국한", "단일 파일은 grep가 전부 30만 줄"],
    ["디버깅", "gdb가 파일·줄 단위로 말한다 — 3주 bt의 가독성", "break tokenize.c:389 같은 주소가 없다"],
    ["빌드", "고친 파일만 재컴파일 — 4·5주 시연의 속도", "한 줄 고치면 27만 줄 재컴파일"]
  ];
  cols.forEach(function (c2, i) {
    const x = M + (i % 2) * 6.15, y = 1.85 + Math.floor(i / 2) * 2.15, w = 5.95, h = 1.95;
    card2(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(c2[0], { x: x + 0.26, y: y + 0.16, w: 2.0, h: 0.42, fontSize: 16, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(c2[1], { x: x + 0.26, y: y + 0.66, w: w - 0.52, h: 0.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(c2[2], { x: x + 0.26, y: y + 1.38, w: w - 0.52, h: 0.45, fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("선언 — 강의·발췌·추적·시연 전부 분리 트리 기준. amalgamation은 이번 주처럼 '무엇인지'만.", { x: M, y: 6.25, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

// ============================================================ 47~52. T6 시연
(function () { // 47. 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 목표 — open이 닿는 계층을 눈으로", type: "T6 시연" });
  s.addText("호출 그래프 한 장이\n오늘의 지도를 검증한다", { x: M, y: 1.8, w: 9.5, h: 1.5, fontSize: 30, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  const steps = [["①", "open_v2에서 2단계까지", "openDatabase 아래 함수들"], ["②", "vfs_find 경로 찾기", "같은 그래프/grep에서 ⑧ 지점"], ["③", "34장 그림과 대조", "①·⑧·⑥·④ 네 계층 확인"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95, y = 3.6, h = 1.95;
    card2(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(st[0], { x: x + 0.24, y: y + 0.2, w: 0.8, h: 0.55, fontSize: 24, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 0.82, w: w - 0.48, h: 0.42, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 1.28, w: w - 0.48, h: 0.4, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("터미널 15분 · 명령은 준비된 스크립트 · 실패 대비 녹화 백업 — 49장 기대 출력으로 대체 진행.", { x: M, y: 5.85, w: 11.9, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("큐시트: cflow 미설치 시 clangd 호출 계층 녹화 화면 사용. openDatabase 아래 함수 3개(openDatabase→ParseUri/BtreeOpen/Register...)를 33장과 대조하는 것이 클라이맥스.");
})();

(function () { // 48. 시연 명령
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령 1/2", title: "시연 명령 — cflow 호출 그래프", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 3.3, title: "week02.sh", fs: 13, lines: [
    ["$ git -C sqlite checkout version-3.54.1   # 배지 확인", 0],
    ["$ cd sqlite", 0],
    ["$ cflow -m 2 src/main.c > /tmp/main.cflow", 0],
    ["$ grep -A 6 '^openDatabase' /tmp/main.cflow", 0],
    ["(또는 편집기 clangd: openDatabase →", 2],
    [" Call Hierarchy — Outgoing Calls)", 2]
  ]});
  lib.bullets(s, [
    "cflow: C 소스에서 호출 트리를 뽑는 도구 — 설치는 유인물",
    "-m 2: 호출 깊이 2단계까지만 (전체는 수만 줄)",
    "clangd 화면은 녹화 백업 — 마우스 동작은 환경마다 달라서"
  ], 8.25, 1.9, 4.45, 3.0, { fs: 13.5 });
  s.addText("주의 — 도구가 아니라 질문이 먼저: \"open은 어디까지 닿나?\" 그 답을 얻는 최단 경로일 뿐.", { x: M, y: 5.35, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("큐시트: cflow 미설치 터미널 대비 clangd 녹화 전환 원칙. grep 파이프로 openDatabase 토막만 자른다.");
})();

(function () { // 49. 기대 출력
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령 2/2", title: "기대 출력 — openDatabase의 호출 트리 (예시)", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 4.2, title: "cflow 출력 형식 — 예시 (실제 화면은 미리 캡처)", fs: 13, lines: [
    ["openDatabase() <int static> (src/main.c:3388)", 1],
    ["  sqlite3MallocZero()", 0],
    ["  sqlite3MutexAlloc()", 0],
    ["  sqlite3ParseUri()", 0],
    ["    sqlite3_vfs_find()", 1],
    ["  sqlite3BtreeOpen()", 0],
    ["  sqlite3SchemaGet()", 0],
    ["  sqlite3RegisterPerConnectionBuiltinFunctions()", 0],
    ["  setupLookaside()", 0],
    ["(예시 — cflow 미설치 환경은 녹화 화면 사용)", 2]
  ]});
  lib.bullets(s, [
    "들여쓰기 = 호출 깊이 — 36장 스택의 가로판",
    "vfs_find 한 칸 아래로 — ⑧ 닿는 순간(다음 장)",
    "출력 전체는 수천 줄 — grep으로 토막을 뽑는 습관"
  ], 8.25, 1.9, 4.45, 3.2, { fs: 13.5 });
  s.addNotes("출력 형식은 예시 명시. 실제 캡처 화면이 우선. 들여쓰기와 36장 스택 프레임의 1:1 대응을 짚어주면 끝.");
})();

(function () { // 50. 두 번째 관찰
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 관찰 2", title: "두 번째 관찰 — sqlite3_vfs_find 경로 (실측)", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 2.9, title: "grep으로 닿는 지점 보기 — 3.54.1 실측", fs: 13, lines: [
    ["$ grep -n \"vfs_find\" src/main.c", 0],
    ["3351:  *ppVfs = sqlite3_vfs_find(zVfs);", 1],
    ["4198:  pVfs = sqlite3_vfs_find(0);", 1],
    ["$ grep -rn \"sqlite3_vfs_find(const\" src/*.c", 0],
    ["src/os.c:362:sqlite3_vfs *sqlite3_vfs_find(...)", 1]
  ]});
  lib.bullets(s, [
    "3351 — 우리의 경로: ParseUri 안, open이 부른 ⑧ 접점",
    "4198 — sqlite3_sleep의 기본 VFS 조회(전역 기본)",
    "정의는 os.c:362 — ⑧ 계층의 실제 파일",
    "그래프가 없어도 grep 두 번이면 같은 답 — 도구는 보조"
  ], 8.25, 1.9, 4.45, 3.4, { fs: 13 });
  s.addText("관찰 포인트 — 같은 함수가 '연결의 VFS'와 '전역 기본 VFS' 두 문맥에서 쓰인다.", { x: M, y: 5.35, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("이 슬라이드의 grep 출력은 실측 그대로 — 터미널에서 재현해 대조. 라인 번호가 다르면 그 자체가 버전 교육 소재.");
})();

(function () { // 51. 돌아와서 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 2개", type: "T6 시연" });
  const qs = [["Q1", "open은 SQL을 파싱하는가?", "안 한다 — 그래프에 RunParser/토크나이저가 없다. 파싱은 prepare(3주)"],
              ["Q2", "open은 계층 몇 개를 지났나?", "①⑧⑥④ 네 개 — 34장 그림과 정확히 일치(②③⑤⑦은 대기)"]];
  qs.forEach(function (q, i) {
    const y = 2.0 + i * 1.7;
    card2(s, M, y, 11.4, 1.45, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 0.9, h: 1.45, fontSize: 26, bold: true, fontFace: MONO, color: i === 1 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.3, y: y + 0.22, w: 9.8, h: 0.5, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.3, y: y + 0.78, w: 9.8, h: 0.5, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("Q2의 보너스 — \"왜 ⑤⑦은 안 지났나?\" → 데이터를 안 읽었으니까. 첫 읽기는 step(3주) — 예고로 이어진다.", { x: M, y: 5.85, w: 11.9, h: 0.4, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 52. 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 정리 — 지도 → 진입점 → 이제 길 하나", type: "T6 시연" });
  s.addText("1주(지도) → 오늘(지도 완성·진입점)\n→ 다음 주는 길 하나를 끝까지 걷는다", { x: M, y: 1.85, w: 10.5, h: 1.5, fontSize: 27, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
  lib.bullets(s, [
    "호출 그래프는 지도의 '검증 도구' — 눈에 보이는 계층=그래프의 들여쓰기",
    "open_v2 하나로 4계층 — 나머지 계층은 쿼리가 각성시킨다",
    "여러분의 첫 과제: 같은 grep을 돌려 3351/4198을 직접 볼 것(과제, 69장)"
  ], M, 3.6, 9.6, 1.9, { fs: 15 });
  card2(s, 10.05, 1.9, 2.7, 3.2, C.ink, C.ink);
  s.addText("T6 4항목", { x: 10.3, y: 2.1, w: 2.2, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("목표 · 명령\n기대 출력 · 질문\n— 오늘도 이 넉 장이\n전부였다", { x: 10.3, y: 2.65, w: 2.25, h: 2.2, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

// ============================================================ 53~56. T7 정리
(function () { // 53. 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const ks = [["1", "sqlite3.h가 바깥세상과의 계약 — 불투명 핸들 4개와 API의 소유권 규약"],
              ["2", "sqliteInt.h가 안쪽 세상의 계약 — struct 6총사가 전부 여기 산다"],
              ["3", "8계층은 단방향으로 쌓였다 — open 하나로 ①⑧⑥④ 네 계층을 지났다"]];
  ks.forEach(function (k, i) {
    const y = 2.0 + i * 1.55;
    s.addText(k[0], { x: M, y: y, w: 0.85, h: 1.2, fontSize: 46, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(k[1], { x: M + 1.05, y: y + 0.08, w: 10.6, h: 1.05, fontSize: 18.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 2) s.addShape(p.shapes.LINE, { x: M + 1.05, y: y + 1.35, w: 10.6, h: 0, line: { color: C.lineC, width: 0.75 } });
  });
})();

(function () { // 54. 다음 주 예고 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — 길을 하나 걷는다", type: "T7 정리", dark: true });
  s.addText("3주 — 쿼리 하나의 일생", { x: M, y: 1.9, w: 9.6, h: 0.95, fontSize: 40, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SELECT b FROM t WHERE a = 2; 한 줄이 텍스트→토큰→트리→바이트코드→커서→페이지→파일로 내려가고,\n그 추적 경로가 남은 12주의 목차가 된다.", { x: M, y: 3.05, w: 10.2, h: 0.95, fontSize: 16, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.35, margin: 0 });
  s.addShape(P, { x: M, y: 4.35, w: 6.4, h: 0.62, rectRadius: 0.06, fill: { color: C.inkCard }, line: { color: C.acc, width: 1 } });
  s.addText("지도가 있으니 길이 보인다 — 예시 쿼리 3줄 공표", { x: M + 0.25, y: 4.35, w: 6.0, h: 0.62, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
  s.addText("03", { x: 9.4, y: 1.3, w: 3.3, h: 4.0, fontSize: 200, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("3주 T1은 오늘 그림 A에서 3주 ▣ 판. 예시 쿼리는 3주 4장에서 공표 — 미리보기는 70장(예비).");
})();

(function () { // 55. 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것 — 다음 주까지", type: "T7 정리" });
  const rs = [["src/sqlite.h.in (처음 500줄)", "공개 헤더 원본의 섹션 주석 — 계약 문서 읽는 법", "필수"],
              ["src/main.c : openDatabase()", "오늘 29~33장의 본체 — 한 번 직접 스크롤", "필수"],
              ["sqlite.org/arch.html", "8계층 원문 — 24장 다이어그램의 출처 (영어)", "권장"]];
  rs.forEach(function (r, i) {
    const y = 1.95 + i * 1.3;
    card2(s, M, y, 11.4, 1.1, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y + 0.12, w: 7.5, h: 0.45, fontSize: 14.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 0.3, y: y + 0.6, w: 8.5, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(P, { x: M + 9.9, y: y + 0.33, w: 1.15, h: 0.44, rectRadius: 0.05, fill: { color: i === 2 ? C.tint : C.accSoft } });
    s.addText(r[2], { x: M + 9.9, y: y + 0.33, w: 1.15, h: 0.44, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: i === 2 ? C.pri : "9A5B08", margin: 0 });
  });
  s.addText("주 — 계획서 표기 \"src/sqlite3.h\"는 3.54.1에서 원본 src/sqlite.h.in으로 읽는다(56장).", { x: M, y: 5.95, w: 11.9, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 56. 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — 이 덱의 치환과 재검증", type: "T7 정리" });
  s.addText("SQLite 3.54.1 (version-3.54.1) 실측 — 계획서 식별자 대체 3건", { x: M, y: 1.7, w: 11.5, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  const subs = [
    ["src/sqlite3.h", "원본은 src/sqlite.h.in 11,467줄 + 생성 루트 ★sqlite3.h 14,447줄 (mksqlite3h.tcl)"],
    ["SQLITE_PRIVATE 접두", "3.54.1 분리 트리 src/*.c에는 없음 — mksqlite3c.tcl이 조립 시 주입(38장)"],
    ["sqlite3.h ~13,000줄", "실측 14,447줄 — 원본 기준 11,467줄 (6장)"]
  ];
  subs.forEach(function (r, i) {
    const y = 2.25 + i * 0.92;
    card2(s, M, y, 12.1, 0.8, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 3.4, h: 0.8, fontSize: 12.5, bold: true, fontFace: MONO, color: i === 0 ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.85, y: y, w: 8.0, h: 0.8, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.termCard(s, { x: M, y: 5.1, w: 7.3, h: 1.6, title: "제작 검증 명령 (전 발췌 3.54.1 확인)", fs: 12, lines: [
    ["$ git grep -n \"struct sqlite3 {\" src/sqliteInt.h", 0],
    ["$ grep -n \"int sqlite3_prepare_v2(\" src/sqlite.h.in", 0],
    ["$ wc -l sqlite3.h src/sqliteInt.h   # 14447 / 6034", 1]
  ]});
  s.addText("struct 필드 순서·발췌 10건 전부 3.54.1에서 재확인 완료 — 릴리스 노트: sqlite.org/releaselog/3_54_1.html", { x: 8.15, y: 5.3, w: 4.55, h: 1.3, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("치환 3건은 강의 중에도 한 번 언급 — 학생이 다른 버전을 열었을 때 혼란을 막는 교육 포인트.");
})();

// ============================================================ 57~70. 예비 · 심화
(function () { // 57. ATTACH와 aDb[]
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — ATTACH가 aDb[]를 늘린다", type: "T2 개념" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 3.3, fs: 12.5, file: "src/attach.c : sqlite3Attach() (발췌)",
    lines: [
      ["void sqlite3Attach(", 0],
      ["    Parse *pParse, Expr *p, Expr *pDbname, Expr *pKey){", 0],
      ["  static const FuncDef attach_func = {", 0],
      ["    3,                /* nArg */", 0],
      ["    /* ... funcFlags·포인터 필드 4줄 생략 ... */", 2],
      ["    attachFunc,       /* xSFunc */", 1],
      ["    \"sqlite_attach\",  /* zName */", 1],
      ["    {0}", 0],
      ["  };", 0],
      ["  codeAttach(pParse, SQLITE_ATTACH, &attach_func,", 0],
      ["              p, p, pDbname, pKey);", 0]
    ],
    caption: "해설: ATTACH가 내장 함수(sqlite_attach)로 구현 — attachFunc(attach.c:219)가 sqlite3BtreeOpen으로 aDb[]를 늘린다."
  });
  lib.bullets(s, [
    "ATTACH 'file.db' AS aux → db->nDb가 2에서 3으로",
    "aDbStatic[2]가 먼저 차면 힙으로 재할당",
    "DETACH는 반대로 줄인다 — 배열 관리가 전부"
  ], 8.35, 1.85, 4.35, 2.5, { fs: 13, gap: 8 });
  s.addText("질문 대비 — \"한 연결에 DB 몇 개까지?\" SQLITE_MAX_ATTACHED 기본 10 (sqliteLimit.h).", { x: M, y: 5.52, w: 11.9, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("발췌는 attach.c:461 서두 요지 — 정확한 내부 라인은 강의 전 재확인 권장(버전 노트 참조).");
})();

(function () { // 58. temp DB
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — aDb[1] temp의 정체", type: "T2 개념" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 2.4, fs: 12.5, file: "src/main.c : openDatabase() — temp 설정 (발췌)",
    lines: [
      ["  db->aDb[0].zDbSName = \"main\";", 0],
      ["  db->aDb[0].safety_level = SQLITE_DEFAULT_SYNCHRONOUS+1;", 0],
      ["  db->aDb[1].zDbSName = \"temp\";", 1],
      ["  db->aDb[1].safety_level = PAGER_SYNCHRONOUS_OFF;", 1]
    ],
    caption: "해설: temp는 내구성이 필요 없어 fsync를 끈다 — \"임시\"의 의미가 코드에."
  });
  lib.bullets(s, [
    "CREATE TEMP TABLE은 temp 스키마에 — 연결이 죽으면 소멸",
    "PRAGMA temp_store=1(파일)/2(메모리)로 저장 매체 선택",
    "temp 파일은 연결 종료 시 삭제 플래그로 열림(12주 VFS)"
  ], 8.35, 1.85, 4.35, 2.5, { fs: 13, gap: 8 });
  s.addText("safety_level 차이가 11주(저널·sync) 예고 — \"왜 temp가 빠른가\"의 답.", { x: M, y: 4.65, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 59. mutex 초기화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — open의 뮤텍스 갈래", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 3.4, fs: 12.5, file: "src/main.c : openDatabase() — 뮤텍스 (발췌)",
    lines: [
      ["  if( sqlite3GlobalConfig.bCoreMutex==0 ){", 0],
      ["    isThreadsafe = 0;", 0],
      ["  }else if( flags & SQLITE_OPEN_NOMUTEX ){", 0],
      ["    isThreadsafe = 0;      /* 멀티스레드 모드 */", 1],
      ["  }else if( flags & SQLITE_OPEN_FULLMUTEX ){", 0],
      ["    isThreadsafe = 1;      /* 직렬화 모드 */", 1],
      ["  }else{", 0],
      ["    isThreadsafe = sqlite3GlobalConfig.bFullMutex;", 0],
      ["  }", 0],
      ["  db->mutex = sqlite3MutexAlloc(SQLITE_MUTEX_RECURSIVE);", 1]
    ],
    caption: "해설: 스레드 모드(NOMUTEX/FULLMUTEX)가 open 시점에 확정 — 2주 가설 \"prepare는 뮤텍스를 잡는다\"의 뿌리."
  });
  lib.bullets(s, [
    "플래그 3갈래 + 전역 설정 기본값",
    "RECURSIVE인 이유 — API 안에서 같은 연경 재진입 가능",
    "실제 잡는 장면은 3주 LockAndPrepare"
  ], 8.35, 1.85, 4.35, 2.6, { fs: 13, gap: 8 });
})();

(function () { // 60. 전역 단계
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 연결보다 먼저: 전역 단계", type: "T2 개념" });
  const flow = [["main() / 첫 API", "SQLITE_OMIT_AUTOINIT 꺼져 있으면\n모든 API가 먼저 호출"], ["sqlite3_initialize()", "main.c:360 — 1회 보장(원자적)\n전역 뮤텍스·내장 함수 대부분 등록"], ["sqlite3_config()", "main.c:443 — initialize 전에만\n변경 가능한 전역 설정"]];
  flow.forEach(function (f, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.95, h = 2.6;
    card2(s, x, y, w, h, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(f[0], { x: x + 0.24, y: y + 0.2, w: w - 0.48, h: 0.5, fontSize: 14, bold: true, fontFace: MONO, color: i === 1 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(f[1], { x: x + 0.24, y: y + 0.85, w: w - 0.48, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.3, margin: 0 });
    if (i < 2) lib.arrowR(s, x + w + 0.03, y + 1.3, 0.14);
  });
  lib.bullets(s, [
    "그래서 33장의 등록이 3줄 — 대부분은 이미 전역에 등록돼 있었다",
    "openDatabase도 첫 줄에서 sqlite3_initialize() 호출(30장 각주)"
  ], M, 5.0, 11.9, 1.0, { fs: 13.5, gap: 6 });
})();

(function () { // 61. lookaside
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — lookaside: 연결 단위 소형 풀", type: "T2 개념" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 2.2, fs: 12.5, file: "src/main.c : openDatabase() 마무리 (발췌)",
    lines: [
      ["  /* Enable the lookaside-malloc subsystem */", 2],
      ["  setupLookaside(db, 0, sqlite3GlobalConfig.szLookaside,", 1],
      ["                     sqlite3GlobalConfig.nLookaside);", 1]
    ],
    caption: "해설: openDatabase의 마지막 숨은 단계 — main.c:789 setupLookaside()."
  });
  lib.bullets(s, [
    "작고 잦은 할당(Expr 노드 등)을 malloc 대신 연결 전용 풀에서",
    "기본 100슬롯×500바이트 수준(버전·설정 따라 변동)",
    "42장 DbMallocRaw가 먼저 여기를 본다 — 7주 Mem과 직결"
  ], 8.35, 1.85, 4.35, 2.4, { fs: 13, gap: 8 });
  s.addText("SQLITE_CONFIG_LOOKASIDE·db_config(db, SQLITE_DBCONFIG_LOOKASIDE ...)로 조정 — 진짜 값은 여러분 grep 과제.", { x: M, y: 4.45, w: 11.9, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 62. errMask
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — errMask와 확장 결과 코드", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 2.4, fs: 12.5, file: "src/main.c : openDatabase() — errMask (발췌)",
    lines: [
      ["  db->errMask = (flags & SQLITE_OPEN_EXRESCODE)!=0", 1],
      ["                ? 0xffffffff : 0xff;", 1],
      ["", 0],
      ["  /* 반환 직전: rc &= db->errMask — 기본은 하위 8비트만 */", 2]
    ],
    caption: "해설: 기본 동작은 기본 코드(SQLITE_ERROR), EXRESCODE 열면 상세 코드가 그대로 새어 나간다."
  });
  lib.bullets(s, [
    "기본/상세 코드 2단 설계 — 호환성과 정확성의 타협",
    "v2 prepare의 \"즉시 상세 오류\"(11장)와 같은 축",
    "구식 앱이 상세 코드를 못 받게 하는 안전장치"
  ], 8.35, 1.85, 4.35, 2.4, { fs: 13, gap: 8 });
  s.addText("43장 에러 규약의 마지막 조각 — open 시점에 플래그 하나로 결정된다.", { x: M, y: 4.55, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 63. collation 등록
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — open이 등록하는 정렬 규칙 5개", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 3.0, fs: 12.5, file: "src/main.c : openDatabase() — collation (발췌)",
    lines: [
      ["  createCollation(db, sqlite3StrBINARY, SQLITE_UTF8, 0,", 0],
      ["                  sqlite3BinaryCompare, 0);", 0],
      ["  createCollation(db, sqlite3StrBINARY, SQLITE_UTF16BE, 0,", 0],
      ["                  sqlite3BinaryCompare, 0);", 0],
      ["  /* (UTF-16LE BINARY도 이어서) */", 2],
      ["  createCollation(db, \"NOCASE\", SQLITE_UTF8, 0,", 1],
      ["                  nocaseCollatingFunc, 0);", 1],
      ["  createCollation(db, \"RTRIM\", SQLITE_UTF8, 0,", 0],
      ["                  rtrimCollFunc, 0);", 0]
    ],
    caption: "해설: 직전 주석에 EVIDENCE-OF(R-52786-44878) — 표준 문서 구절이 코드 옆에 붙어 있다."
  });
  lib.bullets(s, [
    "BINARY(인코딩별 3개)+NOCASE+RTRIM — open 직후 5건",
    "사용자 정의 collation도 같은 해시에 등록",
    "ORDER BY의 동작이 여기서 이미 결정"
  ], 8.35, 1.85, 4.35, 2.6, { fs: 13, gap: 8 });
})();

(function () { // 64. URI 해석
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 파일명 해석: URI와 ?vfs=", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 2.8, fs: 12.5, file: "src/main.c : sqlite3ParseUri() (발췌)",
    lines: [
      ["  /* URI 형식: file:data.db?mode=ro&vfs=unix-dotfile */", 2],
      ["  ...", 2],
      ["  *ppVfs = sqlite3_vfs_find(zVfs);", 1],
      ["  if( *ppVfs==0 ){", 0],
      ["    *pzErrMsg = sqlite3_mprintf(\"no such vfs: %s\", zVfs);", 1],
      ["    rc = SQLITE_ERROR;", 0],
      ["  }", 0]
    ],
    caption: "해설: zVfs 인자가 없어도 URI 안에서 지정할 수 있다 — open_v2의 4번째 인자는 생략 가능."
  });
  lib.bullets(s, [
    "file: URI — mode=ro, cache=shared, vfs=... 키",
    "SQLITE_OPEN_URI 플래그(or 설정)로 활성화",
    "잘못된 vfs 이름이 43장 오류 메시지로 나오는 경로"
  ], 8.35, 1.85, 4.35, 2.4, { fs: 13, gap: 8 });
})();

(function () { // 65. open16
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — UTF-16 문턱: sqlite3_open16", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 3.0, fs: 12.5, file: "src/main.c : sqlite3_open16() (발췌)",
    lines: [
      ["int sqlite3_open16(const void *zFilename, sqlite3 **ppDb){", 0],
      ["  ...", 2],
      ["  sqlite3ValueSetStr(pVal, -1, zFilename,", 0],
      ["                     SQLITE_UTF16NATIVE, SQLITE_STATIC);", 0],
      ["  zFilename8 = sqlite3ValueText(pVal, SQLITE_UTF8);", 1],
      ["  rc = openDatabase(zFilename8, ppDb,", 1],
      ["          SQLITE_OPEN_READWRITE | SQLITE_OPEN_CREATE, 0);", 0]
    ],
    caption: "해설: 문턱에서 UTF-16→UTF-8 변환 후 동일한 openDatabase — 헤더 주석 \"내부는 전부 UTF-8\"의 증거(11장)."
  });
  lib.bullets(s, [
    "UTF-16 API는 변환 래퍼 — 파서도 UTF-8만(4주)",
    "16 계열 prepare도 같은 패턴",
    "인코딩 관련 필드: db->enc(6장 struct 발췌 바깥)"
  ], 8.35, 1.85, 4.35, 2.6, { fs: 13, gap: 8 });
})();

(function () { // 66. eOpenState
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — eOpenState: 연결의 상태 기계", type: "T3 코드" });
  lib.codeCard(s, {
    x: M, y: 1.7, w: 7.5, h: 3.2, fs: 12.5, file: "src/sqliteInt.h : SQLITE_STATE_* (발췌)",
    lines: [
      ["#define SQLITE_STATE_OPEN     0x76  /* Database is open */", 0],
      ["#define SQLITE_STATE_CLOSED   0xce  /* Database is closed */", 0],
      ["#define SQLITE_STATE_SICK     0xba  /* Error, awaiting close */", 0],
      ["#define SQLITE_STATE_BUSY     0x6d  /* currently in use */", 1],
      ["#define SQLITE_STATE_ZOMBIE   0xa7  /* Close w/ last stmt */", 1],
      ["", 0],
      ["/* openDatabase: db->eOpenState = SQLITE_STATE_BUSY; (30장) */", 2]
    ],
    caption: "해설: 값이 0,1이 아니라 매직 바이트 — 초기화 안 된/덮어 쓴 메모리 감지용."
  });
  lib.bullets(s, [
    "OPEN→BUSY→CLOSED/ZOMBIE 전이 — 오용(API 순서 위반) 탐지",
    "ZOMBIE: close_v2가 stmt가 남아 죽기를 미룬 상태(12장)",
    "디버거에서 db->eOpenState 한 줄로 상황 파악"
  ], 8.35, 1.85, 4.35, 2.8, { fs: 13, gap: 8 });
})();

(function () { // 67. grep 대안
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 도구 없이 호출자 찾기 (grep)", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 3.3, title: "cflow 대체 — 3.54.1 실측", fs: 13, lines: [
    ["$ grep -n \"openDatabase\" src/main.c", 0],
    ["3388:static int openDatabase(          # 정의", 1],
    ["3757:  return openDatabase(...);      # sqlite3_open", 1],
    ["3766:  return openDatabase(...);      # sqlite3_open_v2", 1],
    ["3794:    rc = openDatabase(...);      # sqlite3_open16", 1]
  ]});
  lib.bullets(s, [
    "정의 1 + 호출 3 = open 계열 API가 전부 이 함수로 모인다",
    "호출자 찾기는 grep, 피호출자 찾기는 본문 읽기 — 그게 cflow의 전부",
    "clangd는 이 두 질문을 클릭으로 — 유인물 가이드"
  ], 8.25, 1.9, 4.45, 3.0, { fs: 13 });
  s.addText("이 출력도 실측 — 네트워크·도구 없는 강의실에서 언제든 재현 가능한 백업이다.", { x: M, y: 5.35, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 68. Q&A
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "질의응답", type: "T2 개념" });
  s.addText("Q&A", { x: M, y: 2.2, w: 6, h: 1.7, fontSize: 88, bold: true, fontFace: KR, color: C.tint, margin: 0 });
  lib.bullets(s, [
    "예상 ① \"stmt를 finalize 안 하면?\" — 누수, close_v2가 ZOMBIE로 떠안음(66장)",
    "예상 ② \"왜 API 이름에 v2가?\" — 구버전 호환 유지 원칙, v3도 이미 있음(11장)",
    "예상 ③ \"8계층은 문서상 분류인가?\" — 아니다, 파일 의존 구조가 만든 실제 층(27장)"
  ], M, 4.1, 11.9, 2.0, { fs: 14.5 });
})();

(function () { // 69. 과제
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "과제 1 — API 하나의 주석 완독 (다음 주까지)", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.8, w: 7.2, h: 3.1, title: "이 명령으로 시작", fs: 13, lines: [
    ["$ grep -n \"CAPI3REF\" src/sqlite.h.in | head", 0],
    ["$ grep -n \"int sqlite3_step(\" src/sqlite.h.in", 0],
    ["(선택) $ grep -n \"vfs_find\" src/main.c   # 50장 재현", 0]
  ]});
  lib.bullets(s, [
    "sqlite3_step 또는 sqlite3_bind_text의 주석 블록 끝까지 읽기",
    "요지 3줄 + \"계약의 3요소\"(5장) 관점 메모 제출",
    "grep 실측값(3351/4198)을 직접 눈으로 보고 오기"
  ], 8.1, 2.0, 4.6, 2.6, { fs: 13.5 });
  s.addText("채점 기준 — 주석이 말하는 소유권/오류 규약을 인용했는가 (기능 요약이 아님).", { x: M, y: 5.2, w: 11.9, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 70. 다음 주 미리보기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "예비 — 다음 주 예고 미리보기 (시간 남을 때)", type: "T2 개념" });
  lib.bullets(s, [
    "3주 첫 장에 공표할 예시 쿼리 3줄 — CREATE TABLE t / INSERT / SELECT b FROM t WHERE a=2",
    "이 한 줄이 8계층을 통과하는 그림 C의 첫 등장(라벨 없는 판)",
    "미리 볼 파일: src/shell.c의 main() — 쉘도 API 사용자일 뿐(3주 9장)"
  ], M, 2.0, 11.9, 2.2, { fs: 15, gap: 12 });
  card2(s, M, 4.5, 11.9, 1.35, C.tint, C.lineC);
  s.addText("오늘 지도 위에 놓아 볼 질문 — \"SELECT 한 줄은 open이 지나간 길을 어디까지 다시 지날까?\"\n(답은 3주 내내 천천히)", { x: M + 0.3, y: 4.5, w: 11.3, h: 1.35, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 71. 예비 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — 필요 시 삽입", type: "예비", dark: true });
  s.addText("이 장 이후는 예비 —\n수업 진행에 따라 건너뛴다", { x: M, y: 2.6, w: 9.5, h: 1.5, fontSize: 26, bold: true, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.15, margin: 0 });
  s.addText("심화 후보: ATTACH(57) · 뮤텍스(59) · 전역 단계(60) · lookaside(61)", { x: M, y: 4.3, w: 10.5, h: 0.4, fontSize: 13, fontFace: KR, color: C.codeHl, margin: 0 });
})();

(function () { // 72. 종료 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("2주 완료 — 다음 주 \"쿼리 하나의 일생\"", { x: M, y: 2.9, w: 11, h: 0.9, fontSize: 30, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.9, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week02.pptx" }).then(function () {
  console.log("written: decks/week02.pptx, slides =", lib.pageNo());
  if (lib.pageNo() !== 72) throw new Error("slide count != 72");
});
