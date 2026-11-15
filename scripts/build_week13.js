// week13 deck — SQLite 소스 분석 강의 13주차 (72장)
// 13주 — 확장: 가상 테이블, FTS5, JSON (④↔⑤ 중간 확장점)
// 발췌: SQLite 3.54.1 src/vtab.c · src/where.c · src/vdbe.c · ext/misc/series.c · src/json.c (grep 존재 확인 완료)
// 실측: ./sqlite3 :memory: EQP·EXPLAIN·gdb — series.c 955줄(계획서 가정 ~300줄과 다름 → 핵심 함수별 발췌)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "13주 — 확장: 가상 테이블, FTS5, JSON";

const lib = makeLib(p, { week: 13, foot: "SQLite 소스 분석 · 13주 — 확장: 가상 테이블", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh, bu = lib.bu;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;

// T5 추적 표준 레이아웃(높이 지정판) — deck-lib trace와 같은 모양, 코드 카드 h 조절 가능
function trace2(s, o) {
  const sx = M, sw = 3.0, cw = W - 2 * M - sw - 0.4, h = o.h || 4.45;
  s.addText("호출 스택", { x: sx, y: 1.5, w: sw, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const n = o.stack.length, fh = 0.52, fg = 0.14, sy0 = 1.9;
  o.stack.forEach(function (f, i) {
    const y = sy0 + i * (fh + fg);
    const cur = f[2] === "cur";
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: sx, y: y, w: sw, h: fh, rectRadius: 0.05, fill: { color: cur ? C.acc : (i % 2 ? C.tint2 : C.tint) }, line: { color: cur ? C.acc : C.lineC, width: cur ? 1.2 : 0.6 } });
    s.addText(f[0], { x: sx + 0.14, y: y + 0.03, w: sw - 0.28, h: 0.26, fontSize: 11.5, bold: true, fontFace: MONO, color: cur ? "FFFFFF" : C.txt, margin: 0 });
    s.addText(f[1], { x: sx + 0.14, y: y + 0.28, w: sw - 0.28, h: 0.22, fontSize: 9.5, fontFace: MONO, color: cur ? "FFF6E8" : C.mut, margin: 0 });
    if (i < n - 1) arrowD(s, sx + 0.35, y + fh + 0.005, fg - 0.02);
  });
  codeCard(s, { x: sx + sw + 0.4, y: 1.5, w: cw, h: h, file: o.file, lines: o.lines, caption: o.caption, fs: o.fs || 13 });
  if (o.step) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText("단계 " + o.step, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  }
}

// 표 행 헬퍼
function tableRow(s, y, cells, widths, x0, hCell, hl) {
  let x = x0;
  cells.forEach(function (c, i) {
    const w = widths[i];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: hCell, rectRadius: 0.04, fill: { color: hl ? C.accSoft : (yIdx() ? C.tint2 : C.tint) }, line: { color: hl ? C.acc : C.lineC, width: hl ? 1 : 0.6 } });
    s.addText(c[0], { x: x + 0.1, y: y, w: w - 0.2, h: hCell, align: c[1] ? "left" : "center", valign: "middle", fontSize: c[2] || 12.5, bold: !!c[3], fontFace: c[4] || KR, color: c[5] || C.txt, margin: 0 });
    x += w + 0.08;
  });
}
let _ri = 0;
function yIdx() { _ri = 1 - _ri; return _ri; }

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 제목 (다크)
  const s = newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스", { x: M, y: 1.66, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("확장: 가상 테이블,\nFTS5, JSON", { x: M, y: 2.08, w: 9.6, h: 1.95, fontSize: 46, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("13주 — 중간 계층의 플러그인 · ④↔⑤ 확장점 · P4 시작", { x: M, y: 4.12, w: 9.6, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/vtab.c · src/sqlite3.h(sqlite3_module) · ext/misc/series.c · ext/fts5 · src/json.c    |    시연: generate_series EQP·EXPLAIN·gdb 해부", { x: M, y: 5.70, w: 12.0, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("13", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("13주차 — P4(엽과 종합) 첫 주. 12주까지 8계층을 위→아래→아래→위로 완주했고, 이제 계층 '옆/사이'의 확장점. 핵심 문장: B-Tree 대신 커서처럼 생긴 함수 포인터 테이블을 끼운다.");
})();

(function () { // 2. 그림 A
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 13주, P4 시작", type: "T1 로드맵" });
  diagramA(s, 13);
  noteChip(s, M, 6.42, 9.6, "P3(9~12주, 아래→위) 완주 직후 — 13주부터는 계층 안이 아니라 계층 '사이/옆'을 연다. 다음은 14주 테스트·역사.");
  s.addNotes("방향 전환 2회째: 9주에서 ↓→↑, 이번 주엔 ↑→엽(옆). A그림에서 13주 상자 강조 확인.");
})();

(function () { // 3. 그림 B — ④↔⑤ 확장점
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "계층 ④↔⑤ 사이 — 가상 테이블이 끼이는 자리", type: "T1 로드맵" });
  diagramB(s, [3, 4], "④(where.c·vtab.c 플래너) ↔ ⑤(vdbe.c 실행기) 사이 — 12주 ⑧ VFS가 '아래쪽(디스크 문)' 플러그인이면 vtab은 '중간(테이블 문)' 플러그인. 파일·함수명은 3.54.1 기준.");
  s.addNotes("diagramB 4(Code Gen)+5(VDBE) 강조. 12주와 나란히: VFS는 최하단 교체, vtab은 테이블 공급자 교체. 플래너(9주 where.c)가 xBestIndex로 협상하고 VDBE(7주)가 OP_V*로 실행한다는 두 지점을 미리 예고.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 같은 아이디어가 이번엔 중간에", type: "T1 로드맵" });
  codeCard(s, {
    x: M, y: 1.5, w: 8.2, h: 1.95, file: "src/os.c : sqlite3OsRead() — 12주 발췌", fs: 13.5,
    lines: [
      ["int sqlite3OsRead(", 0],
      ["    sqlite3_file *id, void *pBuf, int amt, i64 offset){", 0],
      ["  return id->pMethods->xRead(id, pBuf, amt, offset);", 1],
      ["}", 0]
    ],
    caption: "12주: OS 코드를 감춘 2단 함수 포인터 테이블 — 테이블을 갈아끼우면 동작이 바뀌었다."
  });
  card(s, 8.5, 1.5, 4.23, 1.55, C.tint, C.lineC);
  s.addText("오늘의 확장", { x: 8.72, y: 1.62, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("sqlite3_module — 커서처럼 생긴\n메서드 테이블로 테이블 자체를 교체", { x: 8.72, y: 1.94, w: 3.85, h: 1.0, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  bullets(s, [
    "12주 VFS: 아래쪽 플러그인 — 파일 한 개의 읽고 쓰기 방식을 교체 (pread의 세계)",
    "13주 vtab: 중간쪽 플러그인 — '테이블'이라는 개념 자체를 함수 포인터로 교체 (SQL의 세계)",
    "둘 다 같은 문법: 구조체에 함수 포인터를 채워 등록 → 코어는 그 테이블만 부른다",
    "오늘의 목표 3가지: sqlite3_module 구조 읽기 / 등록→협상→실행 경로 추적 / generate_series 실측 해부"
  ], M, 3.7, 12.1, 2.2, { fs: 14.5, gap: 9 });
  weekTrack(s, 13, "13주차 — P4 엽과 종합(13~15주) 시작, ④↔⑤ 가상 테이블 확장점");
  s.addNotes("12주 2단 테이블(sqlite3_vfs→io_methods) 회수에서 출발. '같은 설계 어법이 계층 위치만 바꿔 재등장'이 이번 학기의 반복 주제(15주 종합 예고).");
})();

// ============================================================ 개념·자료구조 (5~16)
(function () { // 5. 문제
  const s = newSlide();
  chrome(s, { kicker: "왜 가상 테이블인가", title: "문제 — 세상의 모든 데이터가 페이지는 아니다", type: "T2 개념" });
  const its = [
    ["네트워크 건너의 데이터", "다른 DB·Redis·웹 API — SQL의 WHERE·JOIN·ORDER BY를 쓰고 싶다"],
    ["계산되는 데이터", "1~10의 수열, 달력, 달력의 근무일 — 저장하지 않고 '만들어' 내는 행"],
    ["파일 속의 데이터", "CSV·로그 — SQLite 파일로 복사하지 않고 그 자리에서 질의"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.35, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText("0" + (i + 1), { x: x + 0.26, y: 2.0, w: 1.4, h: 0.7, fontSize: 38, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: x + 0.26, y: 2.74, w: w - 0.52, h: 0.4, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: 3.18, w: w - 0.52, h: 0.9, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  card(s, M, 4.5, 12.13, 1.75, C.tint, C.lineC);
  s.addText("이것들을 위해 코어를 고칠 수는 없다", { x: M + 0.25, y: 4.66, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("각자의 데이터마다 SQL 엔진을 새로 만드는 것은 어리석다 — 이미 훌륭한 파서(5주)·플래너(9주)·실행기(7주)가 있다.\n필요한 것은 '테이블처럼 보이는 것'을 공급하는 규격 하나뿐이다.", { x: M + 0.25, y: 5.0, w: 11.6, h: 1.1, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("공감 유도: WHERE value>5를 쓰고 싶은데 수열을 테이블로 만들어 INSERT하는 짓을 누가 하나? — generate_series가 곧 답. 8주 함수 확장이 '식'을 열어준 것이라면 오늘은 '테이블'을 연다.");
})();

(function () { // 6. 해법
  const s = newSlide();
  chrome(s, { kicker: "왜 가상 테이블인가", title: "해법 — 테이블을 인터페이스로 추상화", type: "T2 개념" });
  bullets(s, [
    "관찰: 플래너와 VDBE가 테이블에 요구하는 것은 생각보다 적다 — '커서를 열고, 위치를 잡고, 열 값을 주고, 다음 행으로 가라'",
    "그 5개 동작을 함수 포인터 5개로 규격화하면 나머지 전부(SQL 파싱·조인·정렬·집계)는 코어가 그대로 일한다",
    "일반 테이블: 그 규격의 'B-Tree 구현판' — OP_OpenRead·OP_Column이 btree.c를 부르던 것(7주·10주)",
    "가상 테이블: 같은 규격의 '임의 구현판' — 무엇을 반환하든 코어는 커서 연산으로만 다룬다"
  ], M, 1.7, 12.1, 2.9, { fs: 14.5, gap: 10 });
  card(s, M, 3.95, 12.13, 1.45, C.ink, C.inkSoft);
  s.addText("\"테이블은 B-Tree다\"가 아니라 \"테이블은 인터페이스다, B-Tree는 그 첫 번째 구현이다.\"\n— 10주 15장(테이블·인덱스 동일 엔진)의 논리를 한 걸음 더 미는 것이 이번 주의 큰 그림.", { x: M + 0.32, y: 3.95, w: 11.5, h: 1.45, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.28, margin: 0 });
  noteChip(s, M, 5.85, 12.13, "그 규격의 실체는 다음 장 — sqlite3_module의 메서드 표가 곧 테이블의 설계도다.");
  s.addNotes("이 문장이 오늘의 핵심 메시지. 7주 OP_Column이 BtCursor를 몰랐듯(pVtab 커서도 모른다) — VDBE는 커서 '규격'만 안다. 인터페이스 좁음이 확장성의 원천(10주 15장 노트 회수).");
})();

(function () { // 7. sqlite3_module 메서드 표
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "sqlite3_module — 교체 가능한 테이블의 설계도", type: "T4 구조" });
  const groups = [
    ["스키마", "xCreate · xConnect", "테이블 만들기/연결 — 열 구성을 CREATE TABLE 문으로 '선언'", "sqlite3_declare_vtab"],
    ["협상", "xBestIndex", "플래너와 계획 협상 — 제약 흡수·비용 반환 (9주 where.c 상대)", "sqlite3_index_info"],
    ["커서 수명", "xOpen · xClose", "커서 구조체 할당/해제 — 구현자 마음대로", "sqlite3_vtab_cursor"],
    ["커서 연산", "xFilter · xNext · xEof · xColumn · xRowid", "위치 잡기·진행·끝·열 값·rowid — 스캔의 5동작", "OP_V* 명령어"],
    ["쓰기·트랜잭션", "xUpdate · xBegin · xSync · xCommit · xRollback", "INSERT/UPDATE/DELETE와 2단계 커밋 (11주 회수)", "OP_VUpdate"],
    ["그 외", "xFindFunction · xRename · xSavepoint… · xShadowName · xIntegrity", "함수 오버로드·이름 변경·세이브포인트·보호·무결성", "iVersion 1~4 단위 확장"]
  ];
  groups.forEach(function (g, i) {
    const y = 1.52 + i * 0.78;
    card(s, M, y, 12.13, 0.7, i === 1 || i === 3 ? C.accSoft : C.tint2, i === 1 || i === 3 ? C.acc : C.lineC);
    s.addText(g[0], { x: M + 0.2, y: y, w: 1.85, h: 0.7, valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: i === 1 || i === 3 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(g[1], { x: M + 1.85, y: y, w: 4.4, h: 0.7, valign: "middle", fontSize: 12, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(g[2], { x: M + 6.35, y: y, w: 3.15, h: 0.7, valign: "middle", fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(g[3], { x: M + 9.65, y: y, w: 2.35, h: 0.7, valign: "middle", fontSize: 10.5, fontFace: MONO, color: C.pri, margin: 0 });
  });
  s.addText("src/sqlite3.h : struct sqlite3_module — 필드 전부가 함수 포인터(첫 필드 iVersion 제외). 12주 sqlite3_vfs와 같은 '동작을 값으로' 패턴.", { x: M, y: 6.32, w: 12.1, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("강조 2그룹: xBestIndex(협상)와 커서 연산 5종(실행) — 이 덱의 T5가 정확히 이 둘을 따라간다. xCreate/xConnect 분리 이유는 34장(eponymous).");
})();

(function () { // 8. BtCursor 1:1 대응표
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "10주의 커서 연산을 함수로 — 1:1 대응표", type: "T4 구조" });
  const widths = [2.7, 2.7, 2.9, 3.6], x0 = M;
  s.addText("가상 테이블 메서드", { x: x0, y: 1.5, w: widths[0], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("B-Tree 연산 (10주)", { x: x0 + 2.78, y: 1.5, w: widths[1], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("VDBE 명령어 (7주)", { x: x0 + 5.56, y: 1.5, w: widths[2], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("하는 일", { x: x0 + 8.54, y: 1.5, w: widths[3], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  const rows = [
    [["xOpen / xClose", 0, 12.5, 1, MONO, C.acc], ["sqlite3BtreeCursor()", 0, 12, 0, MONO], ["OP_VOpen / OP_OpenRead", 0, 12, 0, MONO], ["커서 만들기 — 대상은 BtCursor 구조체냐 vtab 커서냐", 1, 12.5], 1],
    [["xFilter", 0, 12.5, 0, MONO], ["sqlite3BtreeTableMoveto()", 0, 12, 0, MONO], ["OP_VFilter / OP_SeekRowid", 0, 12, 0, MONO], ["시작 위치 — 제약을 인자로 받아 자리 잡기", 1, 12.5], 0],
    [["xColumn", 0, 12.5, 0, MONO], ["sqlite3BtreePayload()", 0, 12, 0, MONO], ["OP_VColumn / OP_Column", 0, 12, 0, MONO], ["현재 행의 열 값 — 레코드 디코드냐 콜백이냐", 1, 12.5], 0],
    [["xNext / xEof", 0, 12.5, 0, MONO], ["sqlite3BtreeNext()", 0, 12, 0, MONO], ["OP_VNext / OP_Next", 0, 12, 0, MONO], ["다음 행 — ix++냐 함수 호출이냐", 1, 12.5], 0],
    [["xRowid", 0, 12.5, 0, MONO], ["(셀의 rowid 필드)", 0, 12, 0, MONO], ["OP_VRowid / OP_Rowid", 0, 12, 0, MONO], ["행 식별자 — B-Tree는 키 그 자체", 1, 12.5], 0],
    [["xBestIndex", 0, 12.5, 1, MONO, C.acc], ["인덱스 비용 계산", 0, 12, 0, MONO], ["(where.c 9주)", 0, 12, 0, MONO], ["탐색 방법 협상 — B-Tree는 비용을 계산, vtab은 '답한다'", 1, 12.5], 1]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.66, r.slice(0, 4), widths, x0, 0.6, r[4]);
  });
  noteChip(s, M, 5.95, 12.13, "같은 자리, 다른 구현 — ⑤ VDBE 입장에서는 완전히 똑같은 스캔 루프. 아래(⑦⑧)를 전혀 안 거쳐도 SQL 전체가 돌아간다는 것이 13주의 마법.");
  s.addNotes("10주 학습의 '재투자': Moveto·BtreeNext·Payload를 다시 보여주고 좌변에 대응시킨다. 차이점은 xBestIndex — B-Tree는 코어가 비용을 계산(9주 whereLoopAddBtree)하지만 vtab은 구현자가 비용을 '보고'한다.");
})();

(function () { // 9. sqlite3_vtab / sqlite3_vtab_cursor
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "구현자가 상속받는 두 구조체", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 3.55, file: "src/sqlite3.h : sqlite3_vtab · sqlite3_vtab_cursor", fs: 12.5,
    lines: [
      ["struct sqlite3_vtab {", 0],
      ["  const sqlite3_module *pModule;  /* module for this vtab */", 1],
      ["  int nRef;                       /* Number of open cursors */", 0],
      ["  char *zErrMsg;                  /* Error message */", 0],
      ["  /* implementations add additional fields */", 2],
      ["};", 0],
      [" ", 2],
      ["struct sqlite3_vtab_cursor {", 0],
      ["  sqlite3_vtab *pVtab;      /* Virtual table of this cursor */", 1],
      ["  /* implementations add additional fields */", 2],
      ["};", 0]
    ],
    caption: "\"기본 클래스를 첫 필드로\" — C 언어의 상속 관용구. 주석은 sqlite3.h 원문 발췌(축약)."
  });
  bullets(s, [
    "pModule: 이 테이블의 메서드 표 — 12주 pMethods와 정확히 같은 역할",
    "zErrMsg: 구현자가 sqlite3_mprintf() 문자열을 넣으면 코어가 가져가 소유권 이전 (vtab 에러 전달 규약)",
    "상속 예: series_cursor — base 아래에 iBase·iTerm·iValue 등을 붙인다 (17장)",
    "nRef: 열린 커서 수 — 테이블 해제 타이밍 판정 (62장 심화)"
  ], 8.25, 1.7, 4.48, 4.4, { fs: 13, gap: 8 });
  s.addNotes("불투명 타입(2주)과 대비: vtab은 '구현자가 보는' 반쪽 공개 구조체. 첫 필드 강제가 아니라 관례라는 점(cast 안전성)도 코멘트.");
})();

(function () { // 10. T5 ① 등록
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "① 등록 — sqlite3_create_module()", type: "T5 추적" });
  trace2(s, {
    step: "1 / 4",
    stack: [
      ["main() → 셸 초기화", "shell.c — 내장 확장 등록"],
      ["sqlite3_series_init()", "ext/misc/series.c"],
      ["sqlite3_create_module()", "vtab.c — 공개 API"],
      ["createModule()", "vtab.c (static)", "cur"],
      ["sqlite3VtabCreateModule()", "callback.c — aModule 해시"]
    ],
    file: "src/vtab.c : createModule()",
    fs: 12.5,
    lines: [
      ["static int createModule(", 0],
      ["  sqlite3 *db,                    /* Database in which module is registered */", 0],
      ["  const char *zName,              /* Name assigned to this module */", 0],
      ["  const sqlite3_module *pModule,  /* The definition of the module */", 0],
      ["  void *pAux,                     /* Context pointer for xCreate/xConnect */", 0],
      ["  void (*xDestroy)(void *)        /* Module destructor function */", 0],
      ["){", 0],
      ["  int rc = SQLITE_OK;", 0],
      ["  sqlite3_mutex_enter(db->mutex);          /* 2주 뮤텍스, 또 네가 */", 1],
      ["  (void)sqlite3VtabCreateModule(db, zName, pModule, pAux, xDestroy);", 1],
      ["  rc = sqlite3ApiExit(db, rc);", 0],
      ["  if( rc!=SQLITE_OK && xDestroy ) xDestroy(pAux);", 0],
      ["  sqlite3_mutex_leave(db->mutex);", 0],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "등록 = 연결의 aModule 해시에 이름→메서드 표 한 건. 12주 sqlite3_vfs_register와 같은 패턴."
  });
  s.addNotes("시작부터 회수: 뮤텍스(2주 가설), 해시 등록(8주 함수 해시와 동일 구조). series.c는 셸 빌드에 포함되어 있어 매 셸 시작 때 이 경로가 실제로 돈다(실측: gdb가 shell.c 안의 series 함수를 찾음).");
})();

(function () { // 11. T5 ② CREATE VIRTUAL TABLE
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "② CREATE VIRTUAL TABLE — sqlite3VtabCallCreate()", type: "T5 추적" });
  trace2(s, {
    step: "2 / 4",
    stack: [
      ["sqlite3VdbeExec()", "vdbe.c"],
      ["case OP_VCreate", "vdbe.c — CREATE VIRTUAL TABLE"],
      ["sqlite3VtabCallCreate()", "vtab.c", "cur"],
      ["vtabCallConstructor()", "vtab.c (static)"],
      ["xCreate / xConnect", "모듈 구현 (seriesConnect 등)"]
    ],
    file: "src/vtab.c : sqlite3VtabCallCreate()",
    fs: 12,
    lines: [
      ["int sqlite3VtabCallCreate(sqlite3 *db, int iDb, const char *zTab, char **pzErr){", 0],
      ["  ...", 2],
      ["  pTab = sqlite3FindTable(db, zTab, db->aDb[iDb].zDbSName);", 0],
      ["  /* Locate the required virtual table module */", 2],
      ["  zMod = pTab->u.vtab.azArg[0];      /* USING 다음의 모듈 이름 */", 1],
      ["  pMod = (Module*)sqlite3HashFind(&db->aModule, zMod);", 1],
      ["  if( pMod==0 || pMod->pModule->xCreate==0 || pMod->pModule->xDestroy==0 ){", 0],
      ["    *pzErr = sqlite3MPrintf(db, \"no such module: %s\", zMod);", 0],
      ["    rc = SQLITE_ERROR;", 0],
      ["  }else{", 0],
      ["    rc = vtabCallConstructor(db, pTab, pMod, pMod->pModule->xCreate, pzErr);", 1],
      ["  }", 0],
      ["  ...", 2],
      ["}", 0],
      ["/* 생성자 안: rc = xConstruct(db, pMod->pAux,", 2],
      ["   nArg, azArg, &pVTable->pVtab, &zErr); */", 2]
    ],
    caption: "등록된 모듈을 해시에서 찾아 생성자 호출 — 스키마는 모듈이 sqlite3_declare_vtab()으로 '선언'한다."
  });
  s.addNotes("CREATE VIRTUAL TABLE 문은 OP_VCreate 한 줄로 컴파일된다(61장). 'no such module' 에러의 정확한 출처도 이 함수 — fts5 미포함 빌드에서 직접 목격한 에러(실측). 스키마 선언은 19장 seriesConnect에서 실물 제시.");
})();

(function () { // 12. T5 ③ 플래너의 협상
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "③ 플래너의 협상 — whereLoopAddVirtual()", type: "T5 추적" });
  trace2(s, {
    step: "3 / 4",
    stack: [
      ["sqlite3Select()", "select.c — 6주"],
      ["sqlite3WhereBegin()", "where.c — 9주"],
      ["whereLoopAddAll()", "where.c — 테이블별 후보"],
      ["whereLoopAddVirtual()", "where.c", "cur"],
      ["whereLoopAddVirtualOne()", "where.c — xBestIndex 호출"]
    ],
    file: "src/where.c : whereLoopAddVirtual()",
    fs: 12,
    lines: [
      ["static int whereLoopAddVirtual(", 0],
      ["  WhereLoopBuilder *pBuilder,  /* WHERE clause information */", 0],
      ["  Bitmask mPrereq,             /* Tables that must be scanned before */", 0],
      ["  Bitmask mUnusable            /* Tables that must be scanned after */", 0],
      ["){", 0],
      ["  ...", 2],
      ["  sqlite3_index_info *p;       /* Object to pass to xBestIndex() */", 1],
      ["  ...", 2],
      ["  p = allocateIndexInfo(pWInfo, pWC, mUnusable, pSrc, &mNoOmit);", 1],
      ["  ...", 2],
      ["  /* First call xBestIndex() with all constraints usable. */", 0],
      ["  rc = whereLoopAddVirtualOne(", 0],
      ["      pBuilder, mPrereq, ALLBITS, 0, p, mNoOmit, &bIn, &bRetry", 1],
      ["  );", 0],
      ["  ...   /* 안 되면 usable 조합을 바꿔 여러 번 재협상 (36장) */", 2],
      ["}", 0]
    ],
    caption: "9주 whereLoopAddBtree의 vtab 판 — 후보 루프를 만들되 비용 계산을 xBestIndex에게 '묻는다'."
  });
  s.addNotes("9주 회수: btree 판에서는 인덱스마다 비용을 코어가 계산(LogEst). vtab 판에서는 코어가 제약 배열을 채워 물어보고 구현자가 estimatedCost로 답한다. 협상의 실체는 22~24장과 36장.");
})();

(function () { // 13. T4 ④ OP_V* 치환 실행흐름도
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "④ 실행 — 7주 흐름도의 OP_V* 치환판", type: "T4 구조" });
  const left = [
    ["Init", "시작 주소", 0],
    ["Transaction", "읽기 트랜잭션", 0],
    ["OpenRead", "커서 = BtCursor (p2=루트 2)", 0],
    ["Integer 2", "rowid 값 적재", 0],
    ["SeekRowid", "TableMoveto — 위치", 0],
    ["Column", "Payload 디코드 → r[]", 0],
    ["ResultRow", "산출 행", 0],
    ["Next", "BtreeNext — 루프 복귀", 0],
    ["Halt", "종료", 0]
  ];
  const right = [
    ["Init", "같은 시작", 0],
    ["Transaction", "같은 트랜잭션", 0],
    ["VOpen", "커서 = 구조체 (xOpen)", 1],
    ["Integer 1·10·3", "start·stop·step → r[]", 0],
    ["VFilter", "xFilter(idxNum=0x7, argv)", 1],
    ["VColumn", "xColumn(0) → r[]", 1],
    ["ResultRow", "같은 산출 행", 0],
    ["VNext", "xNext+xEof — 루프 복귀", 1],
    ["Halt", "같은 종료", 0]
  ];
  const y0 = 1.52, bh = 0.48, gp = 0.075;
  s.addText("7주 — 테이블 t (B-Tree)", { x: 0.72, y: y0 - 0.34, w: 4.2, h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("13주 — generate_series (vtab)", { x: 8.42, y: y0 - 0.34, w: 4.2, h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  for (let i = 0; i < 9; i++) {
    const y = y0 + i * (bh + gp);
    // left
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.72, y: y, w: 4.2, h: bh, rectRadius: 0.05, fill: { color: left[i][2] ? C.accSoft : C.tint2 }, line: { color: C.lineC, width: 0.7 } });
    s.addText(left[i][0], { x: 0.86, y: y, w: 1.5, h: bh, valign: "middle", fontSize: 12, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(left[i][1], { x: 2.45, y: y, w: 2.4, h: bh, valign: "middle", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
    // right
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.42, y: y, w: 4.2, h: bh, rectRadius: 0.05, fill: { color: right[i][2] ? C.accSoft : C.tint2 }, line: { color: right[i][2] ? C.acc : C.lineC, width: right[i][2] ? 1.1 : 0.7 } });
    s.addText(right[i][0], { x: 8.56, y: y, w: 1.5, h: bh, valign: "middle", fontSize: 12, bold: true, fontFace: MONO, color: right[i][2] ? "7A4A05" : C.txt, margin: 0 });
    s.addText(right[i][1], { x: 10.15, y: y, w: 2.4, h: bh, valign: "middle", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 8) { arrowD(s, 1.55, y + bh, gp - 0.015); arrowD(s, 9.25, y + bh, gp - 0.015); }
    if (i === 7) { // loop back arrows
      s.addShape(p.shapes.LINE, { x: 4.5, y: y + bh / 2, w: 0.35, h: 0, line: { color: C.mut, width: 1.2, beginArrowType: "triangle" } });
      s.addShape(p.shapes.LINE, { x: 12.2, y: y + bh / 2, w: 0.35, h: 0, line: { color: C.acc, width: 1.2, beginArrowType: "triangle" } });
    }
  }
  const pairs = [[2, "OpenRead ↔ VOpen", "커서를 무엇으로 만드나"], [4, "SeekRowid ↔ VFilter", "시작 위치를 어떻게 정하나"], [5, "Column ↔ VColumn", "열 값을 누가 채우나"], [7, "Next ↔ VNext", "다음 행은 누가 찾아오나"]];
  pairs.forEach(function (pr, k) {
    const y = y0 + pr[0] * (bh + gp);
    s.addShape(p.shapes.LINE, { x: 5.05, y: y + bh / 2, w: 3.24, h: 0, line: { color: C.acc, width: 1.3, beginArrowType: "triangle", endArrowType: "triangle" } });
    s.addText(pr[1], { x: 5.08, y: y - 0.04, w: 3.18, h: 0.26, align: "center", fontSize: 10.5, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
    s.addText(pr[2], { x: 5.08, y: y + 0.24, w: 3.18, h: 0.24, align: "center", fontSize: 9.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("이 덱의 시각 자산 1: 7주 실행 흐름도(세로)의 치환판. 네 쌍의 대응 화살표가 8장 표의 그림판. 실측 EXPLAIN(44장)과 1:1 대조 — Integer 1·10·3이 argv, VFilter의 r[1]=7이 idxNum이라는 것까지 슬라이드에 담았다.");
})();

(function () { // 14. T5 OP_VFilter
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "OP_VFilter — xFilter 호출과 제약 전달", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["sqlite3VdbeExec()", "vdbe.c — 7주 그 스위치"],
      ["case OP_VFilter", "vdbe.c", "cur"],
      ["pModule->xFilter()", "→ 모듈 (seriesFilter)"],
      ["pModule->xEof()", "빈 결과 판정"]
    ],
    file: "src/vdbe.c : OP_VFilter",
    fs: 12,
    lines: [
      ["case OP_VFilter: {   /* jump, ncycle */", 0],
      ["  ...", 2],
      ["  /* Grab the index number and argc parameters */", 0],
      ["  nArg = (int)pArgc->u.i;      /* r[P3+1] = argc */", 1],
      ["  iQuery = (int)pQuery->u.i;   /* r[P3]   = idxNum */", 1],
      [" ", 2],
      ["  /* Invoke the xFilter method */", 0],
      ["  for(i=0; i<nArg; i++) apArg[i] = &pArgc[i+1];", 0],
      ["  rc = pModule->xFilter(pVCur, iQuery, pOp->p4.z, nArg, apArg);", 1],
      ["  sqlite3VtabImportErrmsg(p, pVtab);", 0],
      ["  if( rc ) goto abort_due_to_error;", 0],
      ["  res = pModule->xEof(pVCur);", 0],
      ["  ...", 2],
      ["  if( res ) goto jump_to_p2;    /* 결과 0행이면 P2로 점프 */", 0],
      ["}", 0]
    ],
    caption: "xBestIndex가 정한 idxNum과 argv를 레지스터에서 꺼내 그대로 전달 — 7주 레지스터 머신이 협상 결과를 '실행'하는 순간."
  });
  s.addNotes("실측 EXPLAIN과 연결: Integer 7→r[1](idxNum), Integer 3→r[2](argc), r[3..5]=1,10,3(argv). 협상(준비 시간)과 실행(런타임)이 레지스터를 사이에 두고 만나는 구조 — prepared statement 재실행 시 협상은 스킵되고 이 명령어만 재생된다.");
})();

(function () { // 15. T5 OP_VColumn / OP_VNext
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "OP_VColumn · OP_VNext — 7주 case와 나란히", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["case OP_VColumn", "vdbe.c — r[P3]=vcolumn(P2)"],
      ["pModule->xColumn()", "→ 모듈 (seriesColumn)"],
      ["case OP_VNext", "vdbe.c — 루프 복귀"],
      ["pModule->xNext() + xEof()", "→ 모듈 (seriesNext/Eof)"]
    ],
    file: "src/vdbe.c : OP_VColumn + OP_VNext",
    fs: 12,
    lines: [
      ["case OP_VColumn: {           /* ncycle */", 0],
      ["  ...", 2],
      ["  sContext.pOut = pDest;      /* 결과는 Mem 셀에 — 8주 result_* 규약 */", 0],
      ["  rc = pModule->xColumn(pCur->uc.pVCur, &sContext, pOp->p2);", 1],
      ["  sqlite3VtabImportErrmsg(p, pVtab);", 0],
      ["  ...", 2],
      ["}", 0],
      [" ", 2],
      ["case OP_VNext: {   /* jump, ncycle */", 0],
      ["  ...", 2],
      ["  rc = pModule->xNext(pCur->uc.pVCur);", 1],
      ["  res = pModule->xEof(pCur->uc.pVCur);", 0],
      ["  ...", 2],
      ["  if( !res ){", 0],
      ["    goto jump_to_p2_and_check_for_interrupt;", 0],
      ["  }", 0]
    ],
    caption: "xColumn은 8주 result_* API로 값을 쓰고, VNext는 데이터가 있으면 P2로 되돌아간다 — OP_Next 구조(7주 33장)와 동일한 루프 골격."
  });
  s.addNotes("xColumn의 결과 전달이 함수 반환값이 아니라 sqlite3_context라는 점이 8주 absFunc과 완전히 동일 — vtab과 함수 확장이 만나는 지점. VNext의 점프 방향(OP_Next와 동일)을 짚어 7주 루프 그림과 포개 보기.");
})();

(function () { // 16. 커서는 이제 구조체뿐
  const s = newSlide();
  chrome(s, { kicker: "추적 — 등록에서 실행까지", title: "커서는 이제 구조체뿐 — 계층 무결성의 승리", type: "T2 개념" });
  const rows2 = [
    ["일반 테이블 t", "VdbeCursor → BtCursor → MemPage → Pager → pread", "⑦⑧ 계층을 모두 지난다"],
    ["가상 테이블 generate_series", "VdbeCursor → sqlite3_vtab_cursor (구조체 하나)", "⑦⑧은 아예 모른다 — 디스크 I/O 0"]
  ];
  rows2.forEach(function (r, i) {
    const y = 1.75 + i * 1.5;
    card(s, M, y, 12.13, 1.32, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y + 0.12, w: 3.6, h: 1.05, valign: "middle", fontSize: 14.5, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 4.0, y: y + 0.12, w: 5.3, h: 1.05, valign: "middle", fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[2], { x: M + 9.4, y: y + 0.12, w: 2.5, h: 1.05, valign: "middle", fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "⑤ VDBE는 커서 '규격'(열기·이동·값·다음)만 안다 — 그 규격의 아래가 B-Tree인지 구조체인지 묻지 않는다",
    "덕분에 WHERE·ORDER BY·JOIN·집계 같은 SQL의 나머지 전부가 vtab에도 공짜로 적용된다",
    "12주 메시지의 대구: VFS는 '아래를' 갈아끼웠고, vtab은 '테이블 공급자를' 갈아끼운다 — 코어는 둘 다 그대로"
  ], M, 4.95, 12.1, 1.7, { fs: 14, gap: 8 });
  s.addNotes("이 주의 첫 번째 결론 장. 커서 추상화가 계층 무결성을 유지하면서도 세계를 교체한다 — '플래너·VDBE의 낙성적 승리'(49장 시연 정리 문구)의 근거.");
})();

// ============================================================ series.c 교재 (17~24)
(function () { // 17. 교재 소개
  const s = newSlide();
  chrome(s, { kicker: "교재 — ext/misc/series.c", title: "읽을 수 있는 규모의 vtab — generate_series", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 3.6, file: "ext/misc/series.c : series_cursor", fs: 12.5,
    lines: [
      ["struct series_cursor {", 0],
      ["  sqlite3_vtab_cursor base;  /* Base class - must be first */", 1],
      ["  sqlite3_int64 iBase;       /* Starting value to actually use */", 0],
      ["  sqlite3_int64 iTerm;       /* Terminal value to actually use */", 0],
      ["  sqlite3_uint64 iStep;      /* The step size */", 0],
      ["  sqlite3_int64 iValue;      /* Current value */", 1],
      ["  /* ... iOBase·iOTerm·iOStep(원본 값)·bDesc·bDone 생략 */", 2],
      ["};", 0]
    ],
    caption: "9장 상속 관용구의 실물 — base 아래 필요한 필드만 붙인다. '커서 = 현재 값 하나'가 전부."
  });
  card(s, 8.25, 1.5, 4.48, 3.6, C.accSoft, C.acc);
  s.addText("버전 노트 (먼저 밝힌다)", { x: 8.47, y: 1.66, w: 4.0, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  bullets(s, [
    "계획서 가정: ~300줄 — '전체를 읽는' 교재",
    "3.54.1 실측: 955줄 (wc -l)",
    "이유: 2024-08 value 열 제약 협상 기능 추가",
    "대체 학습법: 핵심 함수 6개만 발췌로 읽는다 (18~23장)",
    "정직한 안내: 함수 단위로는 여전히 최소 규모 vtab"
  ], 8.47, 2.04, 4.05, 3.0, { fs: 12.5, gap: 7 });
  termCard(s, {
    x: M, y: 5.56, w: 7.4, h: 1.15, title: "terminal — 실측: 이 셸 빌드에 포함되어 있다", fs: 12.5,
    lines: [
      ["$ ./sqlite3 :memory: \"SELECT value FROM generate_series(1,10,3);\"", 0],
      ["1  4  7  10", 1]
    ]
  });
  s.addNotes("버전 노트를 17장에서 먼저: 955줄 사실과 '왜 커졌나'(value 제약 협상 추가). 발췌 전략 변경을 학생에게 공지하는 정직함이 이 덱의 태도(10주 33장 계승). 생성된 shell.c에 인라인 포함됨(main.mk)도 언급.");
})();

(function () { // 18. seriesModule
  const s = newSlide();
  chrome(s, { kicker: "교재 — ext/misc/series.c", title: "series.c ① 모듈 정의 — 7장 표의 실체", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 4.75, file: "ext/misc/series.c : seriesModule", fs: 12,
    lines: [
      ["static sqlite3_module seriesModule = {", 0],
      ["  0,                         /* iVersion */", 0],
      ["  0,                         /* xCreate */", 1],
      ["  seriesConnect,             /* xConnect */", 0],
      ["  seriesBestIndex,           /* xBestIndex */", 1],
      ["  seriesDisconnect,          /* xDisconnect */", 0],
      ["  0,                         /* xDestroy */", 1],
      ["  seriesOpen,                /* xOpen - open a cursor */", 0],
      ["  seriesClose,               /* xClose - close a cursor */", 0],
      ["  seriesFilter,              /* xFilter */", 0],
      ["  seriesNext,                /* xNext - advance a cursor */", 0],
      ["  seriesEof,                 /* xEof - check for end of scan */", 0],
      ["  seriesColumn,              /* xColumn - read data */", 0],
      ["  seriesRowid,               /* xRowid - read data */", 0],
      ["  0,                         /* xUpdate */", 0],
      ["  ...   /* 이하 트랜잭션·savepoint 등 전부 0 (39장) */", 2],
      ["};", 0]
    ],
    caption: "함수 이름을 채우거나 0을 넣는다 — '구현 여부'조차 데이터다. 주석은 원문."
  });
  codeCard(s, {
    x: 8.25, y: 1.5, w: 4.48, h: 3.0, file: "ext/misc/series.c : sqlite3_series_init()", fs: 11.5,
    lines: [
      ["int sqlite3_series_init(", 0],
      ["  sqlite3 *db, char **pzErrMsg,", 0],
      ["  const sqlite3_api_routines *pApi", 0],
      ["){", 0],
      ["  SQLITE_EXTENSION_INIT2(pApi);", 0],
      ["  ...", 2],
      ["  rc = sqlite3_create_module(", 1],
      ["  db, \"generate_series\", &seriesModule, 0);", 1],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "10장 등록 경로의 실제 호출자."
  });
  s.addNotes("xCreate=0의 의미는 34장(eponymous): CREATE VIRTUAL TABLE로 못 만들고 항상 즉시 사용 가능. 0은 NULL 포인터 — 호출 전에 vtab.c가 검사했다(11장 if문).");
})();

(function () { // 19. seriesConnect
  const s = newSlide();
  chrome(s, { kicker: "교재 — ext/misc/series.c", title: "series.c ② seriesConnect — 스키마는 선언한다", type: "T3 코드" });
  trace2(s, {
    step: "2 / 4",
    stack: [
      ["sqlite3VtabCallCreate()", "vtab.c — 11장"],
      ["vtabCallConstructor()", "vtab.c (static)"],
      ["seriesConnect()", "ext/misc/series.c", "cur"],
      ["sqlite3_declare_vtab()", "vtab.c — 파서 재사용"]
    ],
    file: "ext/misc/series.c : seriesConnect()",
    fs: 12,
    lines: [
      ["static int seriesConnect(", 0],
      ["  sqlite3 *db, void *pUnused,", 0],
      ["  int argcUnused, const char *const*argvUnused,", 0],
      ["  sqlite3_vtab **ppVtab, char **pzErrUnused", 0],
      ["){", 0],
      ["  int rc;", 0],
      ["  ...", 2],
      ["  rc = sqlite3_declare_vtab(db,", 1],
      ["     \"CREATE TABLE x(value,start hidden,stop hidden,step hidden)\");", 1],
      ["  if( rc==SQLITE_OK ){", 0],
      ["    pNew = *ppVtab = sqlite3_malloc64( sizeof(*pNew) );", 0],
      ["    if( pNew==0 ) return SQLITE_NOMEM;", 0],
      ["    sqlite3_vtab_config(db, SQLITE_VTAB_INNOCUOUS);", 0],
      ["  }", 0],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "열 구성을 CREATE TABLE 문 '문자열'로 건넨다 — 6주 스키마 재파싱과 같은 파서로 해석된다(58장)."
  });
  s.addNotes("HIDDEN 열이 핵심: SELECT *에는 안 보이지만 제약 대상은 된다 — 테이블 값 함수의 문법적 기반(35장·64장). INNOCUOUS: 안전한(부수효과 없는) vtab 표시 — 스키마 변경 트리거 내부에서도 허용.");
})();

(function () { // 20. seriesFilter
  const s = newSlide();
  chrome(s, { kicker: "교재 — ext/misc/series.c", title: "series.c ③ seriesFilter — 협상 결과로 커서 초기화", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 4.55, file: "ext/misc/series.c : seriesFilter()", fs: 12,
    lines: [
      ["static int seriesFilter(", 0],
      ["  sqlite3_vtab_cursor *pVtabCursor, int idxNum,", 0],
      ["  const char *idxStrUnused, int argc, sqlite3_value **argv", 0],
      ["){", 0],
      ["  series_cursor *pCur = (series_cursor *)pVtabCursor;", 0],
      ["  ...", 2],
      ["  /* Capture the three HIDDEN parameters + defaults */", 0],
      ["  if( idxNum & 0x01 ){", 0],
      ["    pCur->iOBase = sqlite3_value_int64(argv[iArg++]);", 1],
      ["  }    /* else: iOBase = 0 — start 기본값 */", 0],
      ["  if( idxNum & 0x02 ){", 0],
      ["    pCur->iOTerm = sqlite3_value_int64(argv[iArg++]);", 1],
      ["  }    /* else: iOTerm = 0xffffffff — stop 기본값 */", 0],
      ["  if( idxNum & 0x04 ){   /* step도 같은 패턴 */", 0],
      ["    ...   /* 0이면 1로 — 0나누기 방지 */", 2],
      ["  }", 0]
    ],
    caption: "idxNum 비트를 훑어 argv를 순서대로 소비 — 협상(23장)과 실행이 만나는 지점. 이어 범위 좁히기·정렬 반전이 약 200줄."
  });
  card(s, 8.25, 1.5, 4.48, 4.55, C.tint, C.lineC);
  s.addText("idxNum 비트마스크 (주석 원문)", { x: 8.47, y: 1.66, w: 4.0, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "0x0001  start=VALUE", options: { breakLine: true, color: C.txt } },
    { text: "0x0002  stop=VALUE", options: { breakLine: true, color: C.txt } },
    { text: "0x0004  step=VALUE", options: { breakLine: true, color: C.txt } },
    { text: "0x0008/0x0010  desc/asc 정렬", options: { breakLine: true, color: C.mut } },
    { text: "0x0020/0x0040  LIMIT/OFFSET", options: { breakLine: true, color: C.mut } },
    { text: "0x0080  value=VALUE", options: { breakLine: true, color: C.txt } },
    { text: "0x0100/0x0200  value>= / value>", options: { breakLine: true, color: C.txt } },
    { text: "0x1000/0x2000  value<= / value<", options: { breakLine: true, color: C.txt } }
  ], { x: 8.47, y: 2.04, w: 4.05, h: 2.6, fontSize: 12, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.35, margin: 0 });
  s.addText("EQP의 'INDEX 0x7:'가 곧 이 값 — 실측 대조는 43장.", { x: 8.47, y: 4.85, w: 4.05, h: 1.0, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("955줄의 대부분이 이 함수와 BestIndex에 있다 — 범위 좁히기(value 제약), 오름/내림 반전, LIMIT/OFFSET. 발췌는 HIDDEN 인자 캡처 부분(핵심)만. argv[iArg++] 소비 순서 = 협상에서 매긴 argvIndex 순서(67장).");
})();

(function () { // 21. seriesNext/Eof/Column
  const s = newSlide();
  chrome(s, { kicker: "교재 — ext/misc/series.c", title: "series.c ④ Next · Eof · Column — 각각 짧다", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 6.15, h: 4.55, file: "ext/misc/series.c : seriesNext() + seriesEof()", fs: 12,
    lines: [
      ["static int seriesNext(sqlite3_vtab_cursor *cur){", 0],
      ["  series_cursor *pCur = (series_cursor*)cur;", 0],
      ["  if( pCur->iValue==pCur->iTerm ){", 1],
      ["    pCur->bDone = 1;", 1],
      ["  }else if( pCur->bDesc ){", 0],
      ["    pCur->iValue = sub64(pCur->iValue, pCur->iStep);", 0],
      ["  }else{", 0],
      ["    pCur->iValue = add64(pCur->iValue, pCur->iStep);", 1],
      ["  }", 0],
      ["  return SQLITE_OK;", 0],
      ["}", 0],
      [" ", 2],
      ["static int seriesEof(sqlite3_vtab_cursor *cur){", 0],
      ["  series_cursor *pCur = (series_cursor*)cur;", 0],
      ["  return pCur->bDone;", 0],
      ["}", 0]
    ],
    caption: "다음 값 = 산술 한 줄. bDone 플래그가 곧 EOF."
  });
  codeCard(s, {
    x: 7.0, y: 1.5, w: 5.73, h: 4.55, file: "ext/misc/series.c : seriesColumn()", fs: 12,
    lines: [
      ["static int seriesColumn(", 0],
      ["  sqlite3_vtab_cursor *cur,", 0],
      ["  sqlite3_context *ctx,", 0],
      ["  int i", 0],
      ["){", 0],
      ["  series_cursor *pCur = (series_cursor*)cur;", 0],
      ["  sqlite3_int64 x = 0;", 0],
      ["  switch( i ){", 0],
      ["    case SERIES_COLUMN_START:  x = pCur->iOBase;", 0],
      ["    case SERIES_COLUMN_STOP:   x = pCur->iOTerm;", 0],
      ["    case SERIES_COLUMN_STEP:   x = pCur->iOStep;", 0],
      ["    default:                   x = pCur->iValue;", 1],
      ["  }", 0],
      ["  sqlite3_result_int64(ctx, x);", 1],
      ["  return SQLITE_OK;", 0],
      ["}   /* 각 case에 break; 있음 — 원문 그대로, 폭 생략 */", 2]
    ],
    caption: "열 번호로 필드 하나 반환 — 8주 result API와 동일한 규약(15장)."
  });
  s.addNotes("xColumn의 시그니처가 sqlite3_context라는 점 강조 — SQL 함수(8주)와 vtab 열 값이 같은 결과 전달 메커니즘을 씀. seriesRowid는 *pRowid = pCur->iValue 한 줄(rowid=value).");
})();

(function () { // 22. xBestIndex 협상의 구조
  const s = newSlide();
  chrome(s, { kicker: "협상 — xBestIndex", title: "xBestIndex 협상 — sqlite3_index_info의 입출력", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 4.55, file: "src/sqlite3.h : struct sqlite3_index_info (발췌)", fs: 12,
    lines: [
      ["struct sqlite3_index_info {", 0],
      ["  /* Inputs */", 0],
      ["  int nConstraint;           /* Number of entries in aConstraint */", 0],
      ["  struct sqlite3_index_constraint {", 0],
      ["     int iColumn;              /* Column constrained.  -1 for ROWID */", 1],
      ["     unsigned char op;         /* Constraint operator */", 1],
      ["     unsigned char usable;     /* True if this constraint is usable */", 1],
      ["  } *aConstraint;            /* Table of WHERE clause constraints */", 0],
      ["  /* Outputs */", 0],
      ["  struct sqlite3_index_constraint_usage {", 0],
      ["    int argvIndex;           /* if >0, part of argv to xFilter */", 1],
      ["    unsigned char omit;      /* Do not code a test for this */", 0],
      ["  } *aConstraintUsage;", 0],
      ["  double estimatedCost;      /* Estimated cost of using this index */", 0],
      ["  ...   /* estimatedRows(3.8.2+)·idxFlags(3.9.0+)·colUsed */", 2],
      ["};", 0]
    ],
    caption: "입력: WHERE의 (열, 연산자, 사용가능) 배열 / 출력: argv 배정·비용 — 구조체 하나가 왕복 우편이다."
  });
  bullets(s, [
    "코어가 채우는 것: WHERE 절을 column OP expr 꼴로 정리한 제약 배열 (op는 SQLITE_INDEX_CONSTRAINT_EQ=2 등)",
    "구현자가 채우는 것: 어떤 제약을 xFilter의 argv로 받을지(배정), 그리고 그 계획의 비용",
    "9주 대비: B-Tree는 코어가 비용을 '계산'했다 — vtab은 코어가 '묻고' 구현자가 '답한다'",
    "usable 비트: 조인 순서상 아직 못 쓰는 제약 — 조합을 바꿔 여러 번 협상(36장)"
  ], 8.25, 1.7, 4.48, 4.4, { fs: 12.5, gap: 8 });
  s.addNotes("double estimatedCost — LogEst(9주)가 아니라 그냥 double이라는 점도 볼거리(코어가 LogEst로 환산). iVersion별 뒤에 붙는 필드(estimatedRows 등)는 39장 iVersion 진화와 연결.");
})();

(function () { // 23. seriesBestIndex
  const s = newSlide();
  chrome(s, { kicker: "협상 — xBestIndex", title: "seriesBestIndex — start/stop 제약을 골라내는 코드", type: "T3 코드" });
  trace2(s, {
    step: "3 / 4",
    stack: [
      ["whereLoopAddVirtual()", "where.c — 12장"],
      ["whereLoopAddVirtualOne()", "where.c"],
      ["vtabBestIndex()", "vtab.c"],
      ["seriesBestIndex()", "ext/misc/series.c", "cur"]
    ],
    file: "ext/misc/series.c : seriesBestIndex()",
    fs: 12,
    lines: [
      ["  for(i=0; i<pIdxInfo->nConstraint; i++, pConstraint++){", 0],
      ["    iCol = pConstraint->iColumn - SERIES_COLUMN_START;", 0],
      ["    iMask = 1 << iCol;", 0],
      ["    if( pConstraint->usable==0 ){", 0],
      ["      unusableMask |= iMask;  continue;", 0],
      ["    }else if( op==SQLITE_INDEX_CONSTRAINT_EQ ){", 0],
      ["      idxNum |= iMask;          /* start/stop/step 등장 기록 */", 1],
      ["      aIdx[iCol] = i;", 0],
      ["    }", 0],
      ["  }", 0],
      ["  for(i=0; i<7; i++){", 0],
      ["    if( (j = aIdx[i])>=0 ){", 0],
      ["      pIdxInfo->aConstraintUsage[j].argvIndex = ++nArg;", 1],
      ["    }", 0],
      ["  }", 0],
      ["  ...   /* 비용 보고·idxNum 반환 — 비용 갈래는 60장 발췌 */", 2]
    ],
    caption: "제약 선택 → argvIndex 배정(=xFilter의 argv 순서) → 비용 보고·idxNum 반환(60장)."
  });
  s.addNotes("하이라이트 2줄: idxNum|=iMask, argvIndex=++nArg. 비용 갈래(estimatedCost=2·estimatedRows=2147483647)는 60장 발췌로 — 0x03 검사가 곧 EQP 0x7/0x3/0x21 구별의 원천(43장 실측과 직결). 첫 인자 없으면 SQLITE_ERROR로 거절 — 47장 실측 에러 문구의 출처(bStartSeen).");
})();

(function () { // 24. 협상이 실패하면
  const s = newSlide();
  chrome(s, { kicker: "협상 — xBestIndex", title: "협상이 실패해도 결과는 맞는다 — 안전한 설계", type: "T2 개념" });
  const rows3 = [
    ["SQLITE_OK 반환", "그 계획으로 진행 — argv에 제약 값을 실어 xFilter 호출", C.tint2, C.lineC],
    ["SQLITE_CONSTRAINT 반환", "이 조합은 불가능 — 코어는 조용히 다른 조합으로 재협상", C.tint2, C.lineC],
    ["아무 제약도 안 흡수", "전체 스캔 + 코어가 WHERE를 바이트코드로 재검사 — 느릴 뿐 틀리지 않다", C.accSoft, C.acc]
  ];
  rows3.forEach(function (r, i) {
    const y = 1.7 + i * 1.15;
    card(s, M, y, 12.13, 1.0, r[2], r[3]);
    s.addText(r[0], { x: M + 0.25, y: y, w: 3.3, h: 1.0, valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 3.7, y: y, w: 8.2, h: 1.0, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.txt, margin: 0 });
  });
  bullets(s, [
    "omit=0이면 코어가 같은 제약을 한 번 더 검사한다 — 구현이 '아직 안 믿어져도' 정확성은 코어가 보증",
    "estimatedCost/Rows가 터무니없으면(2147483647) 플래너는 다른 조인 순서를 찾는다 — 협상의 실패가 아닌 신호",
    "요약: xBestIndex는 '최적화 참여권'이지 '정확성 책임'이 아니다 — 이 분리가 100줄짜리 vtab을 가능하게 한다"
  ], M, 5.3, 12.1, 1.4, { fs: 13.5, gap: 7 });
  s.addNotes("핵심 통찰 장: 정확성(코어)과 속도(구현)의 책임 분리. 12장 whereLoopAddVirtualOne의 SQLITE_CONSTRAINT 처리(조용히 return OK)와 66장(%s.xBestIndex malfunction 감시)로 이어진다.");
})();

// ============================================================ FTS5·JSON·load_extension·확장점 지도 (25~32)
(function () { // 25. FTS5 구조 개요
  const s = newSlide();
  chrome(s, { kicker: "FTS5", title: "FTS5 구조 개요 — 그림으로만 (설계서 원칙)", type: "T4 구조" });
  card(s, 2.7, 1.5, 7.9, 0.62, C.accSoft, C.acc);
  s.addText("SELECT rowid FROM ft WHERE ft MATCH 'hello';   — 전문 검색", { x: 2.9, y: 1.5, w: 7.5, h: 0.62, align: "center", valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
  arrowD(s, 6.65, 2.12, 0.3);
  card(s, 2.7, 2.42, 7.9, 0.72, C.ink, C.inkSoft);
  s.addText("fts5 가상 테이블 (sqlite3_module) — MATCH 제약을 xBestIndex로 흡수", { x: 2.9, y: 2.42, w: 7.5, h: 0.72, align: "center", valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addShape(p.shapes.LINE, { x: 6.65, y: 3.14, w: 0, h: 0.26, line: { color: C.mut, width: 1.2, endArrowType: "triangle" } });
  // 좌: 토크나이저 / 우: 저장
  card(s, M, 3.4, 5.5, 1.95, C.tint2, C.lineC);
  s.addText("토크나이저", { x: M + 0.22, y: 3.54, w: 5.0, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "fts5_expr.c · fts5_tokenize.c",
    "unicode61·porter — 문서를 토큰으로",
    "4주 sqlite3GetToken의 형제 (SQL이 아닌 텍스트용)"
  ], M + 0.22, 3.9, 5.05, 1.35, { fs: 12, gap: 5 });
  card(s, 6.9, 3.4, 5.83, 1.95, C.tint2, C.lineC);
  s.addText("역색인 = 일반 테이블 군 (shadow tables)", { x: 7.12, y: 3.54, w: 5.4, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "%_content(원문) · %_data · %_idx(역색인)",
    "%_docsize · %_config — CREATE VIRTUAL TABLE 때 생성",
    "전부 10주 B-Tree 위의 보통 테이블 — 특수 포맷 없음"
  ], 7.12, 3.9, 5.4, 1.35, { fs: 12, gap: 5 });
  noteChip(s, M, 5.6, 12.13, "실측 노트: 이 수업 셸 빌드엔 fts5 미포함(fts3/fts4는 포함) — fts5는 -DSQLITE_ENABLE_FTS5 빌드 필요. 오늘은 구조 그림 3장으로만(계획서 원칙).");
  s.addNotes("그림만 3장 중 1. 핵심: 전문 검색 엔진 전체가 'vtab + 보통 테이블 군'으로 조립됨 — 새 저장 포맷을 만들지 않았다. 미포함 빌드 사실은 CREATE VIRTUAL TABLE ... USING fts5 → 'no such module: fts5' 실측(11장 에러와 같은 코드 경로).");
})();

(function () { // 26. FTS5도 결국 가상 테이블
  const s = newSlide();
  chrome(s, { kicker: "FTS5", title: "FTS5도 결국 가상 테이블 — MATCH의 행방", type: "T2 개념" });
  const steps = [
    ["WHERE ft MATCH 'hello'", "SQL 파서는 MATCH를 그냥 연산자 토큰으로 — 5주"],
    ["resolve/where 처리", "MATCH 왼쪽이 vtab 열이면 특수 제약으로 — where.c"],
    ["aConstraint[]에 op=64", "SQLITE_INDEX_CONSTRAINT_MATCH — 22장 제약 배열에 등장"],
    ["fts5 xBestIndex", "MATCH 제약을 흡수해 역색인 탐색 계획 반환 — argv로 검색어 전달"],
    ["OP_VFilter → xFilter", "xFilter가 %_idx 테이블 질의로 rowid 목록 획득 — 일반 vtab과 동일 경로"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.55 + i * 0.82;
    card(s, M, y, 12.13, 0.7, i === 3 || i === 4 ? C.accSoft : C.tint2, i === 3 || i === 4 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.18, y: y, w: 0.5, h: 0.7, align: "center", valign: "middle", fontSize: 15, bold: true, fontFace: KR, color: i >= 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[0], { x: M + 0.8, y: y, w: 3.9, h: 0.7, valign: "middle", fontSize: 13, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[1], { x: M + 4.85, y: y, w: 7.1, h: 0.7, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 4) arrowD(s, M + 0.42, y + 0.7, 0.12);
  });
  s.addText("12장 경로(플래너 협상 → OP_V*)가 fts5에서도 그대로 돈다 — 새 실행 경로는 하나도 없다.", { x: M, y: 5.78, w: 12.1, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("그림 3장 중 2(경로 판). MATCH op=64는 sqlite3.h SQLITE_INDEX_CONSTRAINT_MATCH. 'MATCH가 xBestIndex로 넘어가는 경로' — 계획서 26장 표현 그대로. 사용자 정의 함수 오버로드(xFindFunction)는 38장.");
})();

(function () { // 27. FTS5 테이블군
  const s = newSlide();
  chrome(s, { kicker: "FTS5", title: "FTS5 테이블군 — 색인 저장을 표준 부품으로 조립", type: "T2 개념" });
  const widths = [2.5, 3.1, 6.3], x0 = M;
  s.addText("shadow 테이블", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("역할", { x: x0 + 2.58, y: 1.5, w: widths[1], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("비고", { x: x0 + 5.76, y: 1.5, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  const rows = [
    [["ft_content", 0, 12.5, 1, MONO, C.acc], ["원문 저장 (content= 옵션으로 생략 가능)", 1, 12.5], ["외부 테이블을 원본으로 쓰는 external content 모드도 있음", 1, 12.5], 1],
    [["ft_data", 0, 12.5, 0, MONO], ["세그먼트·사전 등 FTS5 내부 포맷", 1, 12.5], ["BLOB로 저장 — 그 BLOB도 10주 레코드 포맷의 한 값", 1, 12.5], 0],
    [["ft_idx", 0, 12.5, 0, MONO], ["역색인(토큰 → rowid 집합)", 1, 12.5], ["MATCH 질의가 xFilter 안에서 SELECT로 읽는 대상", 1, 12.5], 0],
    [["ft_docsize", 0, 12.5, 0, MONO], ["문서별 토큰 수 (bm25 랭킹용)", 1, 12.5], ["rank 함수가 읽는 통계", 1, 12.5], 0],
    [["ft_config", 0, 12.5, 0, MONO], ["설정 키-값 (토크나이저 등)", 1, 12.5], ["CREATE VIRTUAL TABLE 인자가 여기 저장", 1, 12.5], 0]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.72, r.slice(0, 3), widths, x0, 0.64, r[3]);
  });
  card(s, M, 5.55, 12.13, 1.1, C.ink, C.inkSoft);
  s.addText("\"FTS5는 새로운 저장 엔진이 아니라, 가상 테이블 인터페이스 + 일반 테이블 5개의 조립품이다.\"\n그래서 .schema ft 하나로 전체 구조가 다 보인다 — 특수 파일 포맷은 없다.", { x: M + 0.32, y: 5.55, w: 11.5, h: 1.1, fontSize: 13.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("그림 3장 중 3. shadow table이라는 이름은 xShadowName(57장)과 연결 — 일반 사용자의 실수 방지 보호장치. contentless/external content 변형은 이름만 소개.");
})();

(function () { // 28. JSON 내장 이유
  const s = newSlide();
  chrome(s, { kicker: "JSON", title: "src/json.c가 내장된 이유 — 8주 메커니즘의 재등장", type: "T2 개념" });
  bullets(s, [
    "JSON은 '사실상' 타입이 된 시대 — 모바일·설정·API 응답 — SQL 안에서 바로 다루는 것이 요구사항이 됐다",
    "해법은 두 가지였고 둘 다 이미 아는 것이다: ① SQL 함수 등록(8주) ② 테이블 값 함수(오늘)",
    "src/json.c — 5,914줄(실측). 전부가 func.c와 같은 등록 테이블 + vtab 규격의 결합",
    "8주와 완전히 같은 자리: aFuncDef 해시에 JFUNCTION 항목 — 파서·플래너는 json을 '그냥 함수'로 안다"
  ], M, 1.7, 12.1, 2.6, { fs: 14.5, gap: 10 });
  termCard(s, {
    x: M, y: 4.5, w: 7.5, h: 1.9, title: "terminal — 실측 (빌드에 포함)", fs: 12.5,
    lines: [
      ["sqlite> SELECT json_extract('{\"a\":[1,2,3]}', '$.a[1]');", 0],
      ["2", 1],
      ["sqlite> SELECT key, value FROM json_each('{\"a\":1,\"b\":[2,3]}');", 0],
      ["a|1", 1],
      ["b|[2,3]", 1]
    ]
  });
  card(s, 8.3, 4.5, 4.43, 1.9, C.tint, C.lineC);
  s.addText("함수인 것과 테이블인 것", { x: 8.52, y: 4.64, w: 4.0, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("json_extract·json_array … = 8주 함수\njson_each·json_tree … = 13주 vtab\n같은 파일 안의 두 확장점 — 다음 2장", { x: 8.52, y: 4.98, w: 4.05, h: 1.35, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("5,914줄은 wc -l 실측(계획서와 일치). 킥: '새 파일이 늘었다'가 아니라 '확장점 2종을 다 쓰는 파일'이라는 관점. JSONB(3.45+) 저장포맷 언급은 이름만.");
})();

(function () { // 29. json_extract 등록부
  const s = newSlide();
  chrome(s, { kicker: "JSON", title: "json_extract 등록부 — 8주 FUNCTION 매크로 회수", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 4.1, file: "src/json.c : sqlite3RegisterJsonFunctions()", fs: 12,
    lines: [
      ["void sqlite3RegisterJsonFunctions(void){", 0],
      ["  static FuncDef aJsonFunc[] = {", 0],
      ["    /*     Number of arguments ---, ...  Flags       */", 2],
      ["    JFUNCTION(json_extract,      -1,1,1, 0,0,0,", 1],
      ["               jsonExtractFunc),", 1],
      ["    JFUNCTION(->,                 2,1,1, 0,0,JSON_JSON,", 0],
      ["               jsonExtractFunc),", 0],
      ["    JFUNCTION(->>,                2,1,0, 0,0,JSON_SQL,", 0],
      ["               jsonExtractFunc),", 0],
      ["    ...", 2],
      ["  };", 0],
      ["  ...   /* 8주와 같은 해시 등록 — 사용자 함수와 동등 */", 2],
      ["}", 0]
    ],
    caption: "함수 목록이 데이터 — 8주 func.c aBuiltinFunc와 동일한 설계. -> 와 ->> 도 같은 구현 포인터."
  });
  bullets(s, [
    "JFUNCTION 매크로 = FUNCTION 계열의 json판(인자수·플래그·구현 포인터)",
    "-> / ->> 도 테이블의 한 행 — 새 연산자를 만들지 않고 등록으로 해결",
    "연 쇄 규칙: 열이 JSON이면 ->> 로 SQL 값 추출 — 파서는 무엇도 몰랐다",
    "집계: json_group_array/object — xStep×n+xFinal (8주 집계 규약 그대로)"
  ], 8.25, 1.7, 4.48, 3.9, { fs: 12.5, gap: 8 });
  s.addNotes("8주 13장(aBuiltinFunc)·14장(FUNCTION 매크로)의 직접 회수 — 학생이 '이거 봤는데?'라고 말하게 하는 장. 줄바꿈은 원문 정렬 유지(폭 때문에 2줄로).");
})();

(function () { // 30. json_each는 가상 테이블
  const s = newSlide();
  chrome(s, { kicker: "JSON", title: "json_each는 가상 테이블 — series.c와 같은 종류", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 2.6, file: "src/json.c : jsonEachModule", fs: 12,
    lines: [
      ["static sqlite3_module jsonEachModule = {", 0],
      ["  0,                    /* iVersion */", 0],
      ["  0,                    /* xCreate */", 1],
      ["  jsonEachConnect,      /* xConnect */", 0],
      ["  jsonEachBestIndex,    /* xBestIndex */", 0],
      ["  ...                   /* 이하 슬롯 생략 */", 2],
      ["  jsonEachFilter, jsonEachNext, jsonEachEof,", 0],
      ["};   /* 18장 seriesModule과 같은 모양 */", 2]
    ],
    caption: "xCreate=0 — eponymous(34장). 커서 연산 슬롯도 같은 자리."
  });
  codeCard(s, {
    x: M, y: 4.65, w: 7.4, h: 1.9, file: "src/json.c : sqlite3JsonVtabRegister() — 지연 등록", fs: 12,
    lines: [
      ["Module *sqlite3JsonVtabRegister(sqlite3 *db, const char *zName){", 0],
      ["  static const char *azModule[] = {", 1],
      ["    \"json_each\", \"json_tree\", \"jsonb_each\", \"jsonb_tree\"", 1],
      ["  };", 0],
      ["  ...   /* 최초 사용 시점에 등록 — 지연 초기화 */", 2]
    ],
    caption: "4개 이름이 같은 모듈을 공유 — PRAGMA module_list 실측은 63장."
  });
  bullets(s, [
    "FROM json_each('[1,2]') — 배열을 행의 집합으로: 테이블 값 함수",
    "인자 '$.a' 같은 경로도 HIDDEN 열 제약으로 전달 — series와 같은 원리(35장)",
    "실측: PRAGMA module_list에는 없다가 최초 SELECT 후 등장 — 지연 등록",
    "json_tree는 재귀 버전 — 같은 커서 코드에 bRecursive 플래그"
  ], 8.25, 1.7, 4.48, 3.9, { fs: 12.5, gap: 8 });
  s.addNotes("시그니처 진화의 산 증거: jsonEachModule의 xFindMethod 자리가 0(생략)... 실제 구조체는 25슬롯 전부 나열됨 — 발췌는 대표 슬롯만. 지연 등록 실측은 63장 module_list에서 재확인.");
})();

(function () { // 31. 로드 가능 확장
  const s = newSlide();
  chrome(s, { kicker: "로드 확장", title: "sqlite3_load_extension — 같은 확장점, 다른 등록 시점", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 2.7, file: "src/loadext.c : sqlite3_load_extension() — 핵심 3줄", fs: 12.5,
    lines: [
      ["  zEntry = zProc ? zProc : \"sqlite3_extension_init\";", 1],
      ["  ...", 2],
      ["  handle = sqlite3OsDlOpen(pVfs, zFile);      /* ⑧ VFS 경유 */", 1],
      ["  ...", 2],
      ["  xInit = (sqlite3_loadext_entry)", 0],
      ["            sqlite3OsDlSym(pVfs, handle, zEntry);", 1],
      ["  ...", 2],
      ["  rc = xInit(db, &zErrmsg, &sqlite3Apis);     /* 여기가 진입점 */", 0]
    ],
    caption: "dlopen→dlsym→호출 — 확장의 init이 create_module/create_function을 '직접' 부른다(18장 sqlite3_series_init 참조)."
  });
  bullets(s, [
    "내장(series·json)과 .load 확장의 차이는 '등록 시점'뿐 — 등록되면 코어는 동일하게 취급",
    "규약: 진입점 이름 sqlite3_확장명_init — 못 찾으면 sqlite3_extension_init 대체 탐색",
    "SQLITE_EXTENSION_INIT2(pApi) — 확장 안에서 API 테이블 경유 호출 (정적 링크와 양립)",
    "보안: 기본 OFF — SQL에서 켜려면 enable_load_extension 필요 (22장 INNOCUOUS와 같은 맥락)"
  ], 8.25, 1.7, 4.48, 4.4, { fs: 12.5, gap: 8 });
  card(s, M, 4.92, 7.4, 1.58, C.tint, C.lineC);
  s.addText(".load 한 줄이면 세계가 하나씩 붙는다", { x: M + 0.22, y: 5.06, w: 6.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText(".load ./csv\nCREATE VIRTUAL TABLE temp.t USING csv(filename='data.csv');\n— 55장에서 csv 확장을 같은 문법으로 직접 읽는다.", { x: M + 0.22, y: 5.4, w: 6.9, h: 1.0, fontSize: 12.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("dlopen이 ⑧ VFS(sqlite3OsDlOpen)를 지난다는 디테일 — 12주 래퍼 가족이 여기도 있다. loadext.c의 대체 진입점 탐색(이름 유도)은 원문 주석 참조.");
})();

(function () { // 32. 확장점 3종 지도
  const s = newSlide();
  chrome(s, { kicker: "확장점 지도", title: "확장점 3종 나란히 — 함수 · VFS · 가상 테이블", type: "T4 구조" });
  const cols = [
    ["SQL 함수", "8주", "func.c aBuiltinFunc", "④ 계층 안 — 식 평가 지점", "sqlite3_create_function", "새 '계산' 추가", C.tint2, C.lineC],
    ["VFS", "12주", "sqlite3_vfs · io_methods", "⑧ 최하단 — 디스크의 문", "sqlite3_vfs_register", "새 '저장소' 추가", C.tint2, C.lineC],
    ["가상 테이블", "13주", "sqlite3_module", "④↔⑤ 사이 — 테이블의 문", "sqlite3_create_module", "새 '테이블' 추가", C.accSoft, C.acc]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.55, w, 4.1, c[6], c[7]);
    s.addText(c[1], { x: x + 0.24, y: 1.72, w: 2, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(c[0], { x: x + 0.24, y: 2.06, w: w - 0.48, h: 0.42, fontSize: 17.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(c[2], { x: x + 0.24, y: 2.56, w: w - 0.48, h: 0.34, fontSize: 11.5, fontFace: MONO, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[3], { x: x + 0.24, y: 2.94, w: w - 0.48, h: 0.56, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(c[4], { x: x + 0.24, y: 3.56, w: w - 0.48, h: 0.3, fontSize: 11.5, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(c[5], { x: x + 0.24, y: 3.92, w: w - 0.48, h: 0.36, fontSize: 13, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
  });
  card(s, M, 5.85, 12.13, 0.95, C.ink, C.inkSoft);
  s.addText("공통점 3가지: 등록은 데이터 한 줄(테이블) / 행동은 함수 포인터(값) / 코어의 계층 구조는 그대로 — 이 지도는 15주 종합의 중심 그림이 된다.", { x: M + 0.32, y: 5.85, w: 11.5, h: 0.95, fontSize: 13.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addNotes("15주 18장(세 diff 나란히)의 초안 판. 4주 키워드(생성기 확장)까지 합치면 15주에서 4종 — 오늘은 3종 확정. 각 카드 하단 '새 OO 추가' 문장이 확장점의 정의를 말로 풀은 것.");
})();

// ============================================================ 예비·심화 1 (33~40)
(function () { // 33. xUpdate
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — xUpdate: 쓰기 가능 가상 테이블", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 3.3, file: "src/sqlite3.h : xUpdate 슬롯 + src/vdbe.c : OP_VUpdate 주석", fs: 12,
    lines: [
      ["  int (*xUpdate)(sqlite3 *, int, sqlite3_value **,", 1],
      ["                  sqlite3_int64 *);", 1],
      [" ", 2],
      ["/* OP_VUpdate 주석 발췌 — argv 배열의 의미 */", 2],
      ["/* The argv[0] element ... is the rowid of a row to delete.", 0],
      ["** If argv[0] is NULL then no deletion occurs.", 0],
      ["** The argv[1] element is the rowid of the new row.", 0],
      ["** This can be NULL to have the virtual table select", 0],
      ["** the new rowid for itself.", 0],
      ["** The subsequent elements ... are the values of columns", 0],
      ["** in the new row. */", 0]
    ],
    caption: "INSERT·UPDATE·DELETE가 전부 이 한 메서드 — argv[0]/argv[1]/나머지 규약으로 구분."
  });
  bullets(s, [
    "xUpdate가 있어야 INSERT/UPDATE/DELETE 허용 — series·json_each는 0이라 읽기 전용",
    "UPDATE = argv[0](삭제 rowid) + argv[1..](새 행) 한 번의 호출",
    "트랜잭션 참여: xBegin·xSync·xCommit·xRollback (40장) — 11주 2단계 커밋의 vtab판",
    "대표 사례: fts5 — INSERT 문이 색인 5개 shadow 테이블로 번역된다 (27장)"
  ], 8.25, 1.7, 4.48, 4.0, { fs: 12.5, gap: 8 });
  s.addNotes("argv[0]=NULL이면 순수 INSERT, argv[1..]=NULL(P2==1)이면 순수 DELETE — OP_VUpdate 주석 원문. '쓰기 vtab = 삭제+삽입의 조합'이라는 극단적 단순화가 볼거리.");
})();

(function () { // 34. eponymous
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — eponymous 가상 테이블: CREATE 없이 쓰는 비밀", type: "T2 개념" });
  bullets(s, [
    "generate_series를 CREATE VIRTUAL TABLE 없이 FROM에 쓸 수 있는 이유?",
    "xCreate=0이면 'CREATE 불가' 대신 코어가 자동으로 연결한다 — sqlite3VtabEponymousTableInit (vtab.c)",
    "첫 사용 시점에 xConnect를 불러 Table 슬롯을 만든다 — 그래서 모든 연결·모든 DB에서 즉시 사용 가능",
    "CREATE가 필요한 vtab(dbstat 등 일부)과 대비 — '인스턴스가 하나뿐인' 테이블"
  ], M, 1.7, 12.1, 2.4, { fs: 14.5, gap: 9 });
  codeCard(s, {
    x: M, y: 4.25, w: 7.4, h: 2.15, file: "ext/misc/series.c : 머리 주석 발췌", fs: 12,
    lines: [
      ["** The generate_series virtual table implementation leaves the", 0],
      ["** xCreate method set to NULL.  This means that it is not", 1],
      ["** possible to do a CREATE VIRTUAL TABLE command with", 1],
      ["** \"generate_series\" as the USING argument.  Instead, there", 0],
      ["** is a single generate_series virtual table that is always", 0],
      ["** available without having to be created first.", 0]
    ],
    caption: "문서가 필요 없다 — 설계 의도가 파일 머리 주석에 있다 (1주 '주석은 문서다' 회수)."
  });
  card(s, 8.25, 4.25, 4.48, 2.15, C.tint, C.lineC);
  s.addText("반대 패턴", { x: 8.47, y: 4.4, w: 4.0, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("csv·fts5는 xCreate가 있다 —\nUSING csv(filename=...)처럼\n인스턴스마다 인자를 준다.\njson_each도 eponymous다(30장).", { x: 8.47, y: 4.74, w: 4.05, h: 1.4, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("11장 'no such module'와 짝: fts5는 등록 자체가 안 됨(다른 에러), eponymous는 등록됐지만 CREATE 불가. sqlite3VtabEponymousTableInit(vtab.c:1261) 이름 제시.");
})();

(function () { // 35. generate_series 인자 규칙
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — generate_series 인자 규칙: 함수인 척하는 테이블", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 2.6, file: "ext/misc/series.c : 머리 주석 발췌", fs: 12,
    lines: [
      ["** Function arguments in queries against this virtual table are", 0],
      ["** translated into equality constraints against successive", 0],
      ["** hidden columns.  In other words, the following pairs of", 0],
      ["** queries are equivalent to each other:", 0],
      ["**", 0],
      ["**    SELECT * FROM generate_series(0,100,5);", 1],
      ["**    SELECT * FROM generate_series WHERE start=0 AND stop=100", 1],
      ["**      AND step=5;", 1]
    ],
    caption: "FROM 절의 괄호 인자 = HIDDEN 열 등가제약 — 파서가 테이블 이름 뒤 괄호를 허용하는 것뿐."
  });
  bullets(s, [
    "generate_series(1,10,3) ≡ generate_series WHERE start=1 AND stop=10 AND step=3",
    "그래서 23장 협상이 그대로 작동한다 — 인자는 WHERE 제약과 같은 aConstraint 항목",
    "역방향도 성립: WHERE value BETWEEN 4 AND 8만으로 start/stop을 대신할 수 있다(실측 47장)",
    "이 관습이 모든 테이블 값 함수(json_each·dbstat·dbgen 모듈 등)의 표준 설계"
  ], 8.25, 1.7, 4.48, 3.5, { fs: 12.5, gap: 8 });
  card(s, M, 4.68, 7.4, 1.55, C.tint, C.lineC);
  s.addText("왜 이런 설계인가", { x: M + 0.22, y: 4.83, w: 6.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("새 문법(함수 호출 in FROM)을 파서에 추가하지 않고, 이미 존재하는 제약 협상 파이프라인을 재사용한다 — 확장점 설계의 반복되는 지혜: '새 규칙'이 아니라 '기존 규칙의 새 표기'.", { x: M + 0.22, y: 5.17, w: 6.9, h: 0.95, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("9주 EQP 어휘와 연결: WHERE start=1로 쓴 쿼리도 똑같이 0x7로 협상된다(실측으로 확인 가능 — 시연 47장 변형).");
})();

(function () { // 36. whereLoopAddVirtualOne
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 협상은 한 번이 아니다: whereLoopAddVirtualOne", type: "T3 코드" });
  trace2(s, {
    stack: [
      ["whereLoopAddVirtual()", "where.c — 12장"],
      ["whereLoopAddVirtualOne()", "where.c", "cur"],
      ["vtabBestIndex()", "vtab.c — 호출 래퍼"],
      ["xBestIndex()", "모듈 구현"]
    ],
    file: "src/where.c : whereLoopAddVirtualOne()",
    fs: 12,
    lines: [
      ["  for(i=0; i<nConstraint; i++, pIdxCons++){  /* usable 마스크 설정 */", 0],
      ["    WhereTerm *pTerm = termFromWhereClause(pWC, pIdxCons->iTermOffset);", 0],
      ["    pIdxCons->usable = 0;", 0],
      ["    if( (pTerm->prereqRight & mUsable)==pTerm->prereqRight", 1],
      ["     && (pTerm->eOperator & mExclude)==0", 0],
      ["     && (pbRetryLimit || !isLimitTerm(pTerm))", 0],
      ["    ){", 0],
      ["      pIdxCons->usable = 1;", 1],
      ["    }", 0],
      ["  }", 0],
      ["  ...", 2],
      ["  rc = vtabBestIndex(pParse, pSrc->pSTab, pIdxInfo);  /* xBestIndex */", 1],
      ["  if( rc==SQLITE_CONSTRAINT ){", 0],
      ["    /* that combination is unusable — no entries in the loop table */", 2],
      ["    return SQLITE_OK;      /* 조용히 다음 조합으로 */", 0],
      ["  }", 0]
    ],
    caption: "12장의 '여러 번 재협상' 실체 — usable 마스크를 바꿔가며 xBestIndex를 반복 호출하는 루프."
  });
  s.addNotes("12장 bRetry·IN 제외·전부 비활성화 등 시나리오가 전부 이 함수 재호출. WHERETRACE(0x800) 로그로 협상 과정을 눈으로 볼 수 있다는 것도 소개(SQLITE_DEBUG 빌드).");
})();

(function () { // 37. omit 플래그
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — omit 플래그: 제약 검사를 맡기는 최적화", type: "T2 개념" });
  bullets(s, [
    "기본 동작: vtab이 제약을 흡수해도 코어는 WHERE를 바이트코드로 '한 번 더' 검사한다 — 안전하지만 두 배 일",
    "aConstraintUsage[].omit=1: \"이 제약은 내가 완전히 처리했다\"는 구현자의 선언 — 코어는 검사 코드를 생략",
    "문서의 경고(원문 의역): omit은 힌트다 — 코어는 여전히 검사할 수도 있다. 역으로 omit=1이라 검사를 '보장하지' 않으므로 거짓말하면 결과가 틀어진다",
    "series.c: SQLITE_SERIES_CONSTRAINT_VERIFY(테스트용)가 0이므로 사실상 전부 omit — start=1을 xFilter가 이미 반영했으므로 재검사 불필요"
  ], M, 1.7, 12.1, 2.9, { fs: 14.5, gap: 10 });
  card(s, M, 4.85, 12.13, 1.5, C.tint, C.lineC);
  s.addText("23장 발췌의 마지막 미스터리", { x: M + 0.25, y: 5.0, w: 5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("pIdxInfo->aConstraintUsage[j].omit = !SQLITE_SERIES_CONSTRAINT_VERIFY || i>=3;\n— 평소엔 우변이 참(=1)이므로 전부 omit: LIMIT/OFFSET(i>=3)은 검증 대상에서도 빠짐없이 맡긴다는 뜻.", { x: M + 0.25, y: 5.34, w: 11.6, h: 0.9, fontSize: 12.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("24장(정확성 책임은 코어)의 반대 방향 최적화 — '구현을 믿으면' 검사를 지운다. 실무 vtab 디버깅에서 omit=true 오설정이 '결과가 가끔 틀림'의 1순위 원인이라는 경험칙.");
})();

(function () { // 38. xFindFunction
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — xFindFunction: 함수를 vtab에 오버로드하기", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 2.15, file: "src/sqlite3.h : xFindFunction 슬롯", fs: 12.5,
    lines: [
      ["  int (*xFindFunction)(sqlite3_vtab *pVtab, int nArg,", 1],
      ["                       const char *zName,", 0],
      ["                       void (**pxFunc)(sqlite3_context*,", 0],
      ["                                    int,sqlite3_value**),", 0],
      ["                       void **ppArg);", 0]
    ],
    caption: "이 테이블을 대상으로 한 쿼리의 함수 호출을 가로채 다른 구현을 돌려준다."
  });
  bullets(s, [
    "대표 사례: fts5 — highlight()·snippet()·bm25()가 fts5 테이블에서만 존재",
    "같은 이름의 일반 함수가 있으면 우선순위 규칙에 따라 충돌 처리 (vtab판이 이길 수도)",
    "LIKE 오버로드(8주 SQLIF_LIKE_OPT)와 짝 — 함수 선택도 확장점이라는 이야기",
    "op 코드 150 이상(SQLITE_INDEX_CONSTRAINT_FUNCTION)과 연결 — 함수를 '제약'으로 신고"
  ], 8.25, 1.7, 4.48, 3.6, { fs: 12.5, gap: 8 });
  card(s, M, 4.15, 7.4, 1.95, C.tint, C.lineC);
  s.addText("왜 필요한가", { x: M + 0.22, y: 4.3, w: 6.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("snippet('hello')은 fts5 문맥을 떠나면 무의미하다 — 문맥 의존 함수를 전역 함수 테이블에 등록하는 대신, 테이블에 붙여 둔다.\n모듈이 자기 전용 함수를 '테이블과 함께' 설치/제거하는 셈.", { x: M + 0.22, y: 4.64, w: 6.9, h: 1.35, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("MATCH(26장)와 함께 보는 fts5의 두 관문. 실습 제안: sqlite3_overload_function 공개 API로 전역 목록에 이름을 올리고 실제 구현은 xFindFunction이 제공하는 2단 구조.");
})();

(function () { // 39. iVersion 진화
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — iVersion: 구조체 끝에서 자라는 C의 진화 패턴", type: "T2 개념" });
  const rows4 = [
    ["v1", "xCreate … xRename까지 18개", "1999~ — 오늘의 기본 6그룹(7장)"],
    ["v2", "+ xSavepoint · xRelease · xRollbackTo", "세이브포인트 지원 vtab"],
    ["v3", "+ xShadowName", "shadow 테이블 보호 (57장)"],
    ["v4", "+ xIntegrity", "PRAGMA integrity_check 참여 (59장)"]
  ];
  rows4.forEach(function (r, i) {
    const y = 1.7 + i * 0.92;
    card(s, M, y, 7.4, 0.8, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.2, y: y, w: 0.7, h: 0.8, align: "center", valign: "middle", fontSize: 15, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 1.0, y: y, w: 3.6, h: 0.8, valign: "middle", fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[2], { x: M + 4.7, y: y, w: 2.6, h: 0.8, valign: "middle", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  codeCard(s, {
    x: 8.25, y: 1.7, w: 4.48, h: 2.5, file: "src/sqlite3.h : struct sqlite3_module — 구분 주석", fs: 11.5,
    lines: [
      ["  /* Methods above: version 1 only.", 0],
      ["  ** Below: version 2 and greater. */", 1],
      ["  int (*xSavepoint)(sqlite3_vtab*, int);", 0],
      ["  ...", 2],
      ["  /* Methods above: versions 1 and 2.", 0],
      ["  ** Below: version 3 and greater. */", 0],
      ["  int (*xShadowName)(const char*);", 0]
    ],
    caption: "주석 자체가 버전 경계 문서."
  });
  bullets(s, [
    "12주 VFS iVersion과 같은 기법 — 끝에만 붙이면 구 버전 모듈도 그대로 등록된다",
    "호출 규칙: 코어는 pModule->iVersion을 보고 뒤쪽 메서드 사용 여부 결정",
    "20년 상호호환의 비결이 구조체 배열 끝의 \"덧붙이기\" — C ABI 진화의 교과서적 사례"
  ], 8.25, 4.78, 4.48, 1.75, { fs: 12, gap: 6 });
  s.addNotes("시그니처 변경이 아니라 '끝에 추가'로 20년을 버틴 설계 — 2주 API 안정성 이야기의 구조체 판. series는 iVersion=0(=1) — xIntegrity 비어 있음에도 OP_VCheck로 호출 안 됨.");
})();

(function () { // 40. 트랜잭션 메서드
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — xBegin·xSync·xCommit·xRollback, vtab 2단계 커밋", type: "T2 개념" });
  const chain = ["xBegin", "쓰기들 (xUpdate×n)", "xSync", "xCommit", "완료"];
  const bw2 = 2.15, gap = 0.2;
  chain.forEach(function (c, i) {
    const x = M + i * (bw2 + gap), y = 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: bw2, h: 1.0, rectRadius: 0.05, fill: { color: i === 1 ? C.accSoft : C.tint2 }, line: { color: i === 1 ? C.acc : C.lineC, width: i === 1 ? 1.2 : 0.7 } });
    s.addText(c, { x: x + 0.06, y: y, w: bw2 - 0.12, h: 1.0, align: "center", valign: "middle", fontSize: 12.5, bold: i === 1, fontFace: MONO, color: i === 1 ? "7A4A05" : C.txt, margin: 0 });
    if (i < chain.length - 1) arrowR(s, x + bw2 + 0.02, y + 0.45, gap - 0.04);
  });
  s.addShape(p.shapes.LINE, { x: M + 3 * (bw2 + gap) + bw2 / 2, y: 2.75, w: 0, h: 0.42, line: { color: "9E4A4A", width: 1.4, endArrowType: "triangle" } });
  s.addText("실패/롤백 시 → xRollback(전부 되돌림)", { x: M + 3 * (bw2 + gap) - 1.4, y: 3.2, w: 5.0, h: 0.3, fontSize: 12, fontFace: KR, color: "9E4A4A", margin: 0 });
  bullets(s, [
    "11주 CommitPhaseOne/Two의 vtab판 — DB 페이지의 sync 순서와 vtab 상태 변경이 한 트랜잭션으로 결합",
    "예: fts5 INSERT — shadow 테이블 쓰기는 일반 SQL, fts5 내부 세그먼트 상태는 xSync 시점 확정",
    "aVTrans[] 배열(vtab.c growVTrans)이 트랜잭션 참여 vtab을 추적 — 등록 시 미리 확보(11장)",
    "읽기 전용 vtab(series)은 전부 0 — 트랜잭션에도 낄 수 있다는 것이 옵션의 의미"
  ], M, 3.75, 12.1, 2.5, { fs: 14, gap: 9 });
  s.addNotes("11주 회수: sync가 '안전의 순서'였다 — vtab도 같은 순서를 따른다. 2단계 커밋이 분산 트랜잭션의 표준 기법임을 한 줄로 언급(외부 DB를 감싼 vtab이 진짜 분산 커밋을 하는 셈).");
})();

// ============================================================ T6 시연 (41~49)
(function () { // 41. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 목표 — generate_series를 계획·실행 양쪽에서 해부", type: "T6 시연" });
  const goals = [
    ["01", "계획 보기", "EXPLAIN QUERY PLAN의\n0x7 비트마스크를 손으로 해독"],
    ["02", "실행 보기", "EXPLAIN 바이트코드에서\nVOpen·VFilter·VColumn·VNext 목격"],
    ["03", "협상 엿보기", "gdb로 seriesBestIndex와\nseriesFilter의 인자를 직접 관찰"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.85, h = 3.0;
    card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.85, fontSize: 46, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.2, w: w - 0.56, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.68, w: w - 0.5, h: 1.1, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.35, 11.4, "장비: ../sqlite/sqlite3 (3.54.1, series 포함 빌드 — 실측 완료). 모든 출력은 슬라이드에 실측값으로 미리 박아 두었다(네트워크 무관).");
  s.addNotes("실측 완료 덱: 42~47장 출력은 전부 3.54.1 실측. 시연 순서: EQP(42-43) → EXPLAIN(44) → gdb(45-46) → 관찰(47).");
})();

(function () { // 42. 명령 ①
  const s = newSlide();
  chrome(s, { kicker: "시연 — 계획", title: "명령 ① — EXPLAIN QUERY PLAN으로 협상 결과 보기", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.5, h: 2.75, title: "terminal — ./sqlite3 :memory:", fs: 12.5,
    lines: [
      ["$ ./sqlite3 :memory:", 0],
      ["sqlite> .eqp on", 0],
      ["sqlite> EXPLAIN QUERY PLAN", 0],
      ["   ... SELECT value FROM generate_series(1,10,3);", 0],
      ["QUERY PLAN", 1],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x7:", 1],
      ["sqlite> SELECT value FROM generate_series(1,10,3);", 0],
      ["1  4  7  10", 1]
    ]
  });
  bullets(s, [
    "EQP는 9주의 첫 관문 — vtab에서는 'INDEX 0x7'이 협상 결과 idxNum의 16진수 표시",
    "SCAN: 전체를 훑는다는 뜻 — start/stop이 곧 범위라 series에선 SCAN이 곧 최적",
    "9주 어휘 대비: SEARCH ... USING INDEX 대신 VIRTUAL TABLE INDEX n:m 표기",
    "m 자리(idxStr)는 series가 안 쓰므로 빈 값 — 22장 idxStr 필드의 실물"
  ], 8.35, 1.75, 4.38, 3.6, { fs: 13, gap: 8 });
  noteChip(s, M, 5.05, 7.5, "실측 출력 — 슬라이드가 곧 기대값. 터미널과 1:1 대조한다.");
  s.addNotes("EQP 한 줄에 협상의 결과(어떤 제약을 흡수했는가)가 압축되어 있다 — 다음 장에서 비트를 해독.");
})();

(function () { // 43. 기대 출력 ①
  const s = newSlide();
  chrome(s, { kicker: "시연 — 계획", title: "기대 출력 ① — 0x7 비트마스크 해독 (실측)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.3, h: 3.0, title: "terminal — 실측 5종 (3.54.1)", fs: 11.5,
    lines: [
      ["sqlite> EXPLAIN QUERY PLAN SELECT value FROM generate_series(1,10,3);", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x7:", 1],
      ["sqlite> ... generate_series(1,20,2) WHERE value>5;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x207:", 1],
      ["sqlite> ... generate_series(1,10) ORDER BY value DESC;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0xb:", 1],
      ["sqlite> ... generate_series(0) LIMIT 5;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x21:", 1],
      ["sqlite> ... generate_series WHERE value BETWEEN 4 AND 8;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x1100:", 1]
    ]
  });
  const dec = [
    ["0x7", "0x1|0x2|0x4", "start·stop·step — 표준 호출"],
    ["0x207", "+0x200", "value> 제약까지 흡수"],
    ["0xb", "0x8|0x3", "내림차순 + start·stop"],
    ["0x21", "0x20|0x1", "LIMIT 5도 협상 대상"],
    ["0x1100", "0x1000|0x100", "value<=·>= 만으로 범위 구성"]
  ];
  dec.forEach(function (d, i) {
    const y = 1.55 + i * 0.62;
    card(s, 8.15, y, 4.58, 0.54, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(d[0], { x: 8.3, y: y, w: 0.85, h: 0.54, valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(d[1], { x: 9.2, y: y, w: 1.5, h: 0.54, valign: "middle", fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(d[2], { x: 10.75, y: y, w: 1.95, h: 0.54, valign: "middle", fontSize: 10.5, fontFace: KR, color: C.txt, margin: 0 });
  });
  card(s, M, 4.75, 7.3, 1.7, C.tint, C.lineC);
  s.addText("해독 규칙 = 20장 idxNum 비트표 그대로", { x: M + 0.22, y: 4.9, w: 6.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("EQP의 한 줄이 seriesBestIndex의 반환값을 인쇄하고 있는 것 — 이 한 장으로 '협상은 준비 시점에 끝났다'를 확인한다. 0x1100에서 start/stop 없이 value 범위만으로 시리즈를 만든 것도 주목(35장).", { x: M + 0.22, y: 5.24, w: 6.85, h: 1.1, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("5종 전부 실측. 0x1100 = estimatedRows 2147483647 경로는 아니고(둘 다 value 흡수로 범위 확정) — 플래너가 value>=·<= 를 start/stop 대신 사용한 사례(머리 주석 2024-08-22 업데이트 기능).");
})();

(function () { // 44. 명령 ② EXPLAIN
  const s = newSlide();
  chrome(s, { kicker: "시연 — 실행", title: "명령 ② — EXPLAIN: OP_V* 바이트코드 목격 (실측)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.9, h: 4.9, title: "terminal — EXPLAIN SELECT value FROM generate_series(1,10,3);", fs: 11.5,
    lines: [
      ["addr  opcode         p1    p2    p3    p4             p5", 2],
      ["----  -------------  ----  ----  ----  -------------  --", 2],
      ["0     Init           0     12    0                    0", 1],
      ["1     VOpen          0     0     0     vtab:5C0BD4EF51F8 0", 1],
      ["2     Integer        1     3     0                    0", 1],
      ["3     Integer        10    4     0                    0", 1],
      ["4     Integer        3     5     0                    0", 1],
      ["5     Integer        7     1     0                    0", 1],
      ["6     Integer        3     2     0                    0", 1],
      ["7     VFilter        0     11    1                    0", 1],
      ["8     VColumn        0     0     6                    0", 1],
      ["9     ResultRow      6     1     0                    0", 1],
      ["10    VNext          0     8     0                    0", 1],
      ["11    Halt           0     0     0                    0", 1],
      ["12    Transaction    0     0     0     0              1", 1],
      ["13    Goto           0     1     0                    0", 1]
    ]
  });
  bullets(s, [
    "r[3..5] = 1,10,3 — argv (start·stop·step)",
    "r[1] = 7 — idxNum(0x7), r[2] = 3 — argc",
    "VFilter p2=11: 결과 0행이면 Halt로",
    "VNext p2=8: 루프 복귀 주소 — 13장 그림과 1:1",
    "3주 EXPLAIN 표(예시 쿼리)와 나란히: 같은 Init·Transaction·ResultRow·Halt 골격"
  ], 8.6, 1.7, 4.13, 4.2, { fs: 12, gap: 7 });
  noteChip(s, 8.6, 6.0, 4.13, "prepare가 끝난 뒤 이 배열은 고정 — 재실행 시 협상 없이 재생.");
  s.addNotes("실측 그대로(p4의 vtab 포인터 주소는 빌드·실행마다 다름 — 그 점도 언급거리). 3주·7주 EXPLAIN과 골격이 같다는 것이 13장 치환판의 실증.");
})();

(function () { // 45. 명령 ③ gdb 큐시트
  const s = newSlide();
  chrome(s, { kicker: "시연 — 협상", title: "명령 ③ — gdb: seriesBestIndex와 seriesFilter에서 멈추기", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.3, title: "week13.gdb — 머리에 버전 주석 (규칙)", fs: 12,
    lines: [
      ["# week13.gdb — SQLite 3.54.1 (version-3.54.1)", 2],
      ["set pagination off", 0],
      ["break seriesBestIndex", 0],
      ["break seriesFilter", 0],
      ["run :memory: \"SELECT value FROM generate_series(1,10,3);\"", 0],
      ["# --- seriesBestIndex에서 ---", 2],
      ["p pIdxInfo->nConstraint", 0],
      ["p pIdxInfo->aConstraint[0]", 0],
      ["continue", 0],
      ["# --- seriesFilter에서 ---", 0],
      ["p idxNum", 0],
      ["p argc", 0],
      ["p sqlite3_value_int64(argv[0])", 0],
      ["p sqlite3_value_int64(argv[1])", 0],
      ["p sqlite3_value_int64(argv[2])", 0]
    ]
  });
  bullets(s, [
    "실행: gdb -batch -x week13.gdb ./sqlite3 — 2개 브레이크포인트만",
    "준비물: -g 빌드(수업 바이너리 그대로 — debug_info 확인됨)",
    "주의: gdb가 멈춘 파일을 shell.c로 보고한다 — series.c가 셸 빌드에서 생성 shell.c 안에 인라인되기 때문(955줄 노트와 연결)",
    "이 것으로 '인자가 WHERE 제약 → argv로 흘러간다'를 데이터로 확인"
  ], 8.15, 1.7, 4.58, 4.1, { fs: 12.5, gap: 8 });
  s.addNotes("실측 성공한 큐시트 그대로. -batch면 스크립트가 끝까지 진행. 첫 인자 없는 쿼리로 바꾸면 seriesBestIndex가 SQLITE_ERROR를 반환하며 zErrMsg를 싣는 것도 관찰 가능(47장 에러 문구).");
})();

(function () { // 46. 기대 출력 ②
  const s = newSlide();
  chrome(s, { kicker: "시연 — 협상", title: "기대 출력 ② — gdb 실측: 제약 3건, argv = 1,10,3", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.55, title: "terminal — gdb -batch -x week13.gdb ./sqlite3 (실측)", fs: 12,
    lines: [
      ["Breakpoint 1, seriesBestIndex (pVTab=0x..., pIdxInfo=0x...)", 1],
      ["    at shell.c:8831", 2],
      ["$1 = 3                       # nConstraint", 1],
      ["$2 = {iColumn = 1, op = 2, usable = 1,", 1],
      ["      iTermOffset = 0}", 1],
      ["Breakpoint 2, seriesFilter (pVtabCursor=0x..., idxNum=7,", 1],
      ["    idxStrUnused=0x0, argc=3, argv=0x...) at shell.c:8542", 2],
      ["$3 = 7                       # idxNum = 0x7", 1],
      ["$4 = 3                       # argc", 1],
      ["$5 = 1                       # argv[0] start", 1],
      ["$6 = 10                      # argv[1] stop", 1],
      ["$7 = 3                       # argv[2] step", 1],
      ["1  4  7  10", 0],
      ["[Inferior 1 exited normally]", 2]
    ]
  });
  const ann = [
    ["aConstraint[0]", "iColumn=1(start) · op=2(EQ) — 22장 (열,연산자,usable)의 실물"],
    ["idxNum=7", "seriesBestIndex가 채운 반환값 — EQP 0x7과 동일 숫자"],
    ["argv 1·10·3", "23장 argvIndex 배정 순서 그대로 — 괄호 인자가 여기 도착"]
  ];
  ann.forEach(function (a, i) {
    const y = 1.55 + i * 1.35;
    card(s, 8.15, y, 4.58, 1.2, C.tint2, C.lineC);
    s.addText(a[0], { x: 8.35, y: y + 0.1, w: 4.2, h: 0.32, fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(a[1], { x: 8.35, y: y + 0.44, w: 4.2, h: 0.7, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addNotes("전부 실측값. at shell.c:8831이 헷갈리지 않게 사전 설명(45장) — 'series.c를 편집해도 다시 빌드하면 shell.c로 들어간다'는 생성물 원칙(1주)의 사례로도 쓸 수 있음.");
})();

(function () { // 47. 관찰
  const s = newSlide();
  chrome(s, { kicker: "시연 — 협상", title: "관찰 — WHERE를 추가하면 협상이 달라진다 (실측)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.3, h: 2.6, title: "terminal — 실측", fs: 12,
    lines: [
      ["sqlite> EXPLAIN QUERY PLAN SELECT value", 0],
      ["   ... FROM generate_series(1,20,2) WHERE value>5;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x207:", 1],
      [" ", 2],
      ["sqlite> EXPLAIN QUERY PLAN SELECT value", 0],
      ["   ... FROM generate_series WHERE value BETWEEN 4 AND 8;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x1100:", 1]
    ]
  });
  card(s, M, 4.35, 7.3, 2.1, C.accSoft, C.acc);
  s.addText("읽는 법", { x: M + 0.22, y: 4.5, w: 6.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("0x207 = 0x200(value>)를 흡수 — xFilter가 iMin=6부터 시작하도록 범위 좁힘(20장 뒷부분의 그 코드). 0x1100은 start/stop 없이 value>=·<=만으로 시리즈 구성 — 2024-08에 추가된 협상 기능(955줄의 원인).", { x: M + 0.22, y: 4.84, w: 6.85, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  bullets(s, [
    "같은 SELECT라도 WHERE 한 조각이 idxNum 비트를 바꾼다 — 협상 결과가 곧 실행 계획",
    "플래너 입장: estimatedCost가 흡수 안 된 제약만큼 커진다 — 9주 비용 모델이 vtab에도 적용",
    "질문 던지기: value>5를 흡수하면 결과에서 5 이하는 안 나온다 — omit(37장)을 안 켰는데 왜 안전한가?"
  ], 8.15, 1.75, 4.58, 4.2, { fs: 12.5, gap: 8 });
  s.addNotes("마지막 질문의 답: series는 omit을 켰다(37장) — 흡수한 제약의 재검사를 생략. 대신 xFilter가 범위를 정확히 좁혔으므로 결과 동일. estimatedCost는 start·stop 있으면 2로 동일 — 비용 차이는 estimatedRows에 반영되는 설계.");
})();

(function () { // 48. 돌아와서 질문
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 3개", type: "T6 시연" });
  const qs = [
    ["Q1", "series는 디스크를 쓰나, 읽나?", "전혀 — B-Tree·Pager·VFS(⑦⑧)를 한 번도 안 지난다.\n커서는 값 3개 든 구조체(17장). OP_V* 만으로 스캔 완료."],
    ["Q2", "B-Tree 대신 무엇이 '커서'인가?", "sqlite3_vtab_cursor를 상속한 series_cursor — 열기·이동·값·다음\n규격만 맞으면 무엇이든 커서다(16장, 8장 대응표)."],
    ["Q3", "왜 1,4,7,10이 그 순서로 나왔나?", "VFilter가 iBase=1로 시작해 VNext마다 +3, iValue==iTerm(10)에서\nbDone — seriesNext 5줄(21장)이 전부다."]
  ];
  qs.forEach(function (q, i) {
    const y = 1.7 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.25, y: y + 0.12, w: 0.9, h: 0.62, fontSize: 26, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, margin: 0 });
    s.addText(q[1], { x: M + 1.15, y: y + 0.14, w: 10.6, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.15, y: y + 0.58, w: 10.7, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  s.addNotes("Q3까지 풀면 오늘 추적의 완주: SQL 괄호 인자 → WHERE 제약 → xBestIndex 협상 → idxNum/argv → xFilter → seriesNext 루프 → ResultRow.");
})();

(function () { // 49. 시연 정리
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 정리 — 플래너·VDBE의 낙성적 승리", type: "T6 시연" });
  bullets(s, [
    "본 것: EQP 한 줄(협상 결과) + EXPLAIN 14줄(치환된 바이트코드) + gdb 2 정지점(제약·인자의 실물)",
    "co어는 단 한 줄도 series를 모른다 — 아는 것은 sqlite3_module이라는 규격뿐",
    "덕분에 파싱·계획·조인·정렬·집계의 전부가 계산되는 테이블에 공짜로 적용되었다"
  ], M, 1.75, 12.1, 2.3, { fs: 15, gap: 10 });
  card(s, M, 4.35, 12.13, 1.9, C.ink, C.inkSoft);
  s.addText("\"955줄의 series.c로 SQL 전체를 얻었다.\"\n다음 두 단계는 응용의 세계 — FTS5(전문 검색 엔진)와 JSON(함수+vtab 결합)이 같은 규격 위에 서 있는 것을 25~32장에서 봤다.", { x: M + 0.32, y: 4.35, w: 11.5, h: 1.9, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("'낙성적 승리': 코어가 확장을 위해 단 한 줄도 특별 취급하지 않았는데 전체가 동작함 — 16장 메시지의 시연판 마무리.");
})();

// ============================================================ T7 정리 (50~53)
(function () { // 50. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [
    ["가상 테이블 = 테이블 인터페이스의 대체 구현", "sqlite3_module의 커서 5동작(xFilter·xNext·xEof·xColumn·xRowid) — BtCursor와 1:1 (8장)"],
    ["xBestIndex = 준비 시점의 비용 협상", "제약 배열을 받아 argv 배정·estimatedCost로 답한다 — 실패해도 정확성은 코어가 보증 (22~24장)"],
    ["FTS5·JSON도 같은 메커니즘", "새 저장 엔진이 아니라 vtab+일반 테이블의 조립 — 함수(8주)·VFS(12주)와 나란히 3대 확장점 (32장)"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.6;
    card(s, M, y, 12.13, 1.42, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.3, y: y + 0.18, w: 1.0, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.5, y: y + 0.2, w: 10.4, h: 0.46, fontSize: 18.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.5, y: y + 0.72, w: 10.4, h: 0.6, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("계획서의 3문장 그대로 + 각 근거 슬라이드 번호. 실측 근거(EQP 0x7·gdb argv)를 한 마디씩 붙여 복습.");
})();

(function () { // 51. 다음 주 예고
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "다음 주 예고 — 14주: 코드는 역사다", type: "T7 정리" });
  card(s, M, 1.7, 12.13, 1.65, C.tint, C.lineC);
  s.addText("오늘 남은 질문", { x: M + 0.26, y: 1.86, w: 4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("\"955줄이 된 이유가 주석에 있었다(2024-08 업데이트) — 그럼 그 날짜의 커밋은 무슨 말을 할까?\"\n코드가 '왜' 이렇게 생겼는지는 코드가 아니라 테스트와 커밋이 말해 준다.", { x: M + 0.26, y: 2.2, w: 11.6, h: 1.05, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  bullets(s, [
    "14주 예고: testing.html — 코드보다 수백 배 많은 테스트, MC/DC 100%의 의미",
    "변경 시연 5호: 버그 수정 커밋 전후 바이너리 2개로 같은 SQL 비교",
    "오늘의 연결고리: EVIDENCE-OF·testcase()가 이미 우리 발췌에 계속 나왔다(10주 34장)",
    "series.c의 2024-08-22 주석도 커밋 읽기 후보 — '주석 → 티켓 → diff'를 직접 열어 본다"
  ], M, 3.7, 12.1, 2.2, { fs: 14.5, gap: 9 });
  s.addNotes("13주 코드 읽기가 끝나고 14주는 '코드 바깥' — P4 둘째 주 예고. series.c 주석의 날짜를 다음 주 재료로 예약.");
})();

(function () { // 52. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 3가지", type: "T7 정리" });
  const its = [
    ["ext/misc/series.c", "핵심 함수 6개만이라도 처음부터 끝까지\n(첫 주말 과제로 적격 — 955줄 노트 참고)", "코드"],
    ["src/vtab.c", "1,395줄 — 등록·생성·에ponymous·트랜잭션\n오늘의 T5 전체가 이 파일 안에", "코드"],
    ["sqlite3.h vtab 섹션", "sqlite3_module·index_info 주석 = 규격 문서\n구현자 관점 API 문서의 원본", "헤더"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 3.3, C.tint2, C.lineC);
    s.addText(it[2], { x: x + 0.26, y: 2.0, w: 1.6, h: 0.34, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(it[0], { x: x + 0.26, y: 2.4, w: w - 0.52, h: 0.8, fontSize: 16.5, bold: true, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.05, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: 3.3, w: w - 0.52, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 5.5, 11.5, "읽기 순서: series.c(18~23장 발췌의 나머지) → vtab.c(오늘 스택 순서대로) → sqlite3.h 주석. ext/misc 60여 파일이 vtab 독해 훈련장.");
  s.addNotes("vtab.c 1,395줄·series.c 955줄 — 전부 실측 줄수 표기(버전 노트와 일치).");
})();

(function () { // 53. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1에서의 확인 기록", type: "T7 정리" });
  card(s, M, 1.55, 12.13, 2.9, C.accSoft, C.acc);
  s.addText("계획서 가정과 다른 점 (이 덱의 중요 노트)", { x: M + 0.26, y: 1.7, w: 8, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText([
    { text: "ext/misc/series.c — 계획서 가정 ~300줄, 3.54.1 실측 955줄 (wc -l)", options: { breakLine: true, color: "7A4A05", bold: true } },
    { text: "원인: 2024-08-22 value 열 제약 협상 기능 추가(머리 주석에 날짜와 서술 있음)", options: { breakLine: true, color: C.txt } },
    { text: "대응: 전체 발췌 대신 핵심 함수 6개 발췌(17~23장) + 교재 노트로 사실 공지", options: { breakLine: true, color: C.txt } },
    { text: "fts5는 이 셸 빌드에 미포함(fts3/fts4는 포함) — SQLITE_ENABLE_FTS5 빌드 필요, 구조는 그림으로만", options: { breakLine: true, color: C.txt } },
    { text: "generate_series는 셸 빌드에 포함 — EQP·EXPLAIN·gdb 전부 3.54.1 실측(42~47장)", options: { breakLine: true, color: C.txt } }
  ], { x: M + 0.26, y: 2.06, w: 11.6, h: 2.3, fontSize: 13, fontFace: KR, valign: "top", lineSpacingMultiple: 1.35, margin: 0 });
  card(s, M, 4.7, 12.13, 1.75, C.tint, C.lineC);
  s.addText("함수명 확인 (git grep — 이 덱 제작 시점)", { x: M + 0.26, y: 4.85, w: 8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "vtab.c: createModule · sqlite3VtabCallCreate/Connect/Destroy · vtabCallConstructor · sqlite3VtabEponymousTableInit", options: { breakLine: true, color: C.txt } },
    { text: "where.c: whereLoopAddVirtual / whereLoopAddVirtualOne · vdbe.c: OP_VOpen/VFilter/VColumn/VNext/VUpdate — 전부 3.54.1 존재", options: { breakLine: true, color: C.txt } },
    { text: "series.c: seriesModule · seriesConnect · seriesBestIndex · seriesFilter · seriesNext/Eof/Column — gdb로도 확인(shell.c에 인라인)", options: { breakLine: true, color: C.txt } }
  ], { x: M + 0.26, y: 5.19, w: 11.6, h: 1.2, fontSize: 11.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.32, margin: 0 });
  s.addNotes("버전 노트의 약속: 계획서와 다른 사실을 슬라이드에 남긴다. 다음 학기 갱신 시 955줄 재측정 + value 협상 기능 변화 추적.");
})();

// ============================================================ 예비·심화 2 (54~70)
(function () { // 54. csv 확장
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — csv 확장: 파일이 곧 테이블", type: "T2 개념" });
  termCard(s, {
    x: M, y: 1.55, w: 7.3, h: 2.5, title: "terminal — .load로 세계 붙이기 (이 빌드엔 미포함)", fs: 12,
    lines: [
      ["$ ./sqlite3 :memory:", 0],
      ["sqlite> .load ./csv", 0],
      ["sqlite> CREATE VIRTUAL TABLE temp.t", 0],
      ["   ... USING csv(filename='data.csv', header=yes);", 0],
      ["sqlite> SELECT name FROM temp.t WHERE age>30;", 0],
      ["-- CSV 파일을 한 줄도 안 옮기고 SQL 질의", 1]
    ]
  });
  bullets(s, [
    "ext/misc/csv.c — 982줄(실측): 파일·스키마·헤더 옵션까지 전부 vtab 규격으로",
    "xConnect에서 첫 줄을 읽어 열 구성 declare — 스키마도 데이터가 정한다",
    "로드 가능 확장(31장)의 대표 사례 — 등록 시점만 다를 뿐 series와 동일한 메커니즘",
    "실무 가치: 100GB CSV를 DB화하지 않고 질의 — 필요한 행만 파싱(xFilter·xNext)"
  ], 8.15, 1.75, 4.58, 3.6, { fs: 12.5, gap: 8 });
  card(s, M, 4.35, 7.3, 2.1, C.tint, C.lineC);
  s.addText("읽기 순서 추천", { x: M + 0.22, y: 4.5, w: 6.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("series.c 다음으로 읽기 좋은 크기. 관찰 포인트: ① csvtabConnect의 스키마 결정 ② CsvReader(작은 파일 리더 — 커서가 아님) ③ rowid는 줄 번호. ", { x: M + 0.22, y: 4.84, w: 6.85, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("csv.c는 셸 빌드에 없음(.load 필요) — 실측 불가 항목은 '준비물' 노트로 정직하게. 시간 있으면 ext/misc 빌드 실연도 가능(make 시 지정).");
})();

(function () { // 55. csv.c 발췌
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — csv.c의 모듈 선언부: 익숙한 모양", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 3.9, file: "ext/misc/csv.c : 메서드 선언 + CsvTable", fs: 12,
    lines: [
      ["static int csvtabCreate(sqlite3*, void*, int, const char*const*,", 0],
      ["                           sqlite3_vtab**,char**);", 0],
      ["static int csvtabConnect(sqlite3*, void*, int, const char*const*,", 1],
      ["                           sqlite3_vtab**,char**);", 1],
      ["static int csvtabBestIndex(sqlite3_vtab*,sqlite3_index_info*);", 0],
      ["static int csvtabFilter(sqlite3_vtab_cursor*, int idxNum,", 0],
      ["                    const char *idxStr, int argc,", 0],
      ["                    sqlite3_value **argv);", 0],
      ["static int csvtabNext(sqlite3_vtab_cursor*);", 0],
      ["static int csvtabEof(sqlite3_vtab_cursor*);", 0],
      ["static int csvtabColumn(sqlite3_vtab_cursor*,sqlite3_context*,int);", 0],
      ["static int csvtabRowid(sqlite3_vtab_cursor*,sqlite3_int64*);", 0],
      ["typedef struct CsvTable { ... } CsvTable;", 2]
    ],
    caption: "series와 같은 관습: 모듈명 접두(csvtab*) + Create/Connect 분리(CREATE 필요형)."
  });
  bullets(s, [
    "xCreate와 xConnect가 다른 함수다 — csv는 CREATE VIRTUAL TABLE으로 인스턴스를 만드는 유형(34장 반대 패턴)",
    "xBestIndex·xFilter 시그니처가 series와 글자 하나 차이 없음 — 규격의 힘",
    "차이는 생성자 안: filename= 인자를 파싱해 파일을 열고 첫 줄로 스키마 결정",
    "비교 학습: series(계산) ↔ csv(파일) — 같은 인터페이스, 다른 세계"
  ], 8.15, 1.7, 4.58, 3.9, { fs: 12.5, gap: 8 });
  s.addNotes("955줄 series + 982줄 csv — 둘 다 '읽을 수 있는' vtab으로 학습 세트. 발췌는 선언부만(구현은 학생 과제 영역).");
})();

(function () { // 56. 실세계 vtab 사례
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 실세계의 가상 테이블: 어디까지 확장되나", type: "T2 개념" });
  const its = [
    ["SQLite 자체 안에서", "dbstat(페이지 단면·10주 예고했던 것)·sqlite_stmt·dbpage·bytecode·tables_used — 코어 진단 도구 대부분이 vtab"],
    ["다른 저장소를 감싸기", "Redis·Ignite·LDAP·S3 — 원격 질의를 SQL WHERE로 (제약을 API 파라미터로 번역하는 xBestIndex)"],
    ["데이터 과학", "CSV·Parquet·Pandas 교환 — 스키마 온디맨드, 대용량 파일의 부분 판독"],
    ["운영·보안", "로그 파일 vtab(시간 범위 = xFilter 제약)·프로세스·시스템 상태 테이블 — ps를 SQL로"]
  ];
  its.forEach(function (it, i) {
    const y = 1.7 + i * 1.18;
    card(s, M, y, 12.13, 1.04, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.25, y: y, w: 2.9, h: 1.04, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: M + 3.3, y: y, w: 8.6, h: 1.04, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  });
  card(s, M, 6.4, 12.13, 0.55, C.tint, C.lineC);
  s.addText("공통 패턴: '외부 질의 언어'를 갖지 못한 시스템에 SQL이라는 보편 인터페이스를 씌운다 — 확장점의 경제학.", { x: M + 0.25, y: 6.4, w: 11.6, h: 0.55, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  s.addNotes("모듈 목록 실측(63장)과 연결 — 이미 이 빌드에 15개. WHERE value>5를 Redis 쿼리로 번역하는 예가 xBestIndex 협상의 실무 의미.");
})();

(function () { // 57. 섀도 테이블 xShadowName
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — xShadowName: fts5의 하위 테이블 보호", type: "T2 개념" });
  bullets(s, [
    "문제: fts5 ft의 %_content·%_idx는 '내부 부품'인데 사용자에게는 보통 테이블로 보인다 — 직접 DELETE하면 색인이 어긋난다",
    "해법: xShadowName(\"ft_content\")이 참을 돌려주면 코어가 보호 — SQLITE_DBCONFIG_DEFENSIVE 모드에서 직접 쓰기 차단",
    "iVersion 3(v3.26+)에서 추가 — fts5의 실수 방지가 동기 (39장 표의 v3 행)",
    "일반 테이블과 vtab의 '소유권' 경계를 긋는 메서드 — shadow라는 이름도 fts5에서 왔다"
  ], M, 1.7, 12.1, 2.9, { fs: 14.5, gap: 10 });
  card(s, M, 4.85, 12.13, 1.5, C.tint, C.lineC);
  s.addText("관찰 포인트", { x: M + 0.25, y: 5.0, w: 4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("sqlite3_declare_vtab과 쌍: fts5의 xConnect가 shadow 테이블들을 CREATE TABLE로 만들어 둔다 — .schema ft 출력에서 %_ 테이블 5개를 직접 볼 수 있다(fts5 빌드에서).", { x: M + 0.25, y: 5.34, w: 11.6, h: 0.9, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("27장 테이블군의 안전장치 이야기. DEFENSIVE 모드는 14주 테스트·안정성 문화와도 연결. series엔 shadow가 없으니 xShadowName=0.");
})();

(function () { // 58. declare_vtab
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — sqlite3_declare_vtab: 스키마는 파서에게 맡긴다", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 3.35, file: "src/vtab.c : sqlite3_declare_vtab()", fs: 12,
    lines: [
      ["int sqlite3_declare_vtab(sqlite3 *db, const char *zCreateTable){", 0],
      ["  VtabCtx *pCtx;", 0],
      ["  int rc = SQLITE_OK;", 0],
      ["  Table *pTab;", 0],
      ["  Parse sParse;", 0],
      ["  ...", 2],
      ["  static const u8 aKeyword[] = { TK_CREATE, TK_TABLE, 0 };", 1],
      ["  ...", 2],
      ["  /* 이어서: 새 Parse 객체로 zCreateTable을 파싱 —", 2],
      ["     5주 파서가 vtab 스키마를 읽는다 */", 2]
    ],
    caption: "CREATE TABLE '문자열'을 실제 파서에 먹인다 — 스키마 정의 문법이 두 벌 존재하지 않게 하는 설계."
  });
  bullets(s, [
    "6주 회수: sqlite_schema의 CREATE문도 재파싱했다 — vtab 스키마도 같은 파이프라인",
    "HIDDEN 열 문법이 declare 전용 확장 — 파서가 이 문맥에서만 받아들인다",
    "얻는 것: 열 타입·충돌 해결·collation 추론을 코어가 그대로 처리",
    "Parse 객체 하나 더(6주 구조체 재회) — 임시 파싱을 위한 경량 컨텍스트"
  ], 8.15, 1.7, 4.58, 3.5, { fs: 12.5, gap: 8 });
  s.addNotes("19장 연결 코드의 이면. '규격의 재사용이 극한까지 간 사례 — 스키마조차 함수 호출 하나로 파서 재활용'.");
})();

(function () { // 59. xIntegrity
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — xIntegrity: vtab도 무결성 검사에 참여 (v4)", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 2.15, file: "src/sqlite3.h : xIntegrity 슬롯", fs: 12,
    lines: [
      ["  /* ... Those below are for version 4 and greater. */", 2],
      ["  int (*xIntegrity)(sqlite3_vtab *pVTab, const char *zSchema,", 1],
      ["                    const char *zTabName, int mFlags,", 0],
      ["                    char **pzErr);", 0]
    ],
    caption: "PRAGMA integrity_check이 vtab에게도 '자기 점검'을 요청한다 — 에러는 문자열로 보고."
  });
  bullets(s, [
    "10주 integrity_check은 B-Tree 불변식 검사였다 — vtab은 각자의 불변식을 스스로 검사",
    "예: fts5 — 색인(%_idx)과 원문(%_content)의 일치 검증",
    "OP_VCheck(vdbe.c)가 호출 매개 — p4에 Table 포인터",
    "시점: PRAGMA quick_check에서도 참여 — vtab 사용자가 '신뢰'의 근거를 얻는 통로"
  ], 8.15, 1.7, 4.58, 3.5, { fs: 12.5, gap: 8 });
  card(s, M, 4.15, 7.3, 2.25, C.tint, C.lineC);
  s.addText("계보 정리", { x: M + 0.22, y: 4.3, w: 6.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("v1 커서 → v2 세이브포인트 → v3 shadow 보호 → v4 무결성 — 25년에 걸쳐 '테이블 규격'이 요구를 흡수해 온 흔적(39장).\niVersion 4는 3.44(2023) 추가 — 우리 버전 3.54.1의 seriesModule은 아직 iVersion 0, fts5는 xIntegrity를 구현한다.", { x: M + 0.22, y: 4.64, w: 6.85, h: 1.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("OP_VCheck이 vdbe.c에 실제 존재(grep 확인). '무결성도 확장점' — 14주 테스트 문화로 이어지는 다리.");
})();

(function () { // 60. 협상 실패의 대가
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 협상 실패의 대가: 21억 행의 경고", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 2.5, file: "ext/misc/series.c : seriesBestIndex() — 비용 갈래", fs: 12,
    lines: [
      ["  if( (idxNum & 0x03)==0x03 ){   /* start·stop 둘 다 있으면 */", 0],
      ["    pIdxInfo->estimatedCost = (double)(2 - ((idxNum&4)!=0));", 1],
      ["    pIdxInfo->estimatedRows = 1000;", 0],
      ["  ...", 2],
      ["  }else{                          /* 한쪽 없으면 벌금 */", 0],
      ["    pIdxInfo->estimatedRows = 2147483647;", 1],
      ["  }", 0]
    ],
    caption: "양쪽 경계가 있으면 비용 소수 — 없으면 2^31−1 행 보고: '이 조합은 피해라'는 협상 언어. (23장 발췌의 비용 갈래 부분)"
  });
  bullets(s, [
    "비용은 장식이 아니라 플래너의 의사결정 입력 — 9주 wherePathSolver가 이 숫자를 비교한다",
    "조인 순서에도 영향: series를 먼저 풀면 무한 수열 — 머리 주석의 'join을 잘 순서짓도록' 유도",
    "실측 재현: SELECT ... FROM generate_series(1) LIMIT 5 → 0x21(start+LIMIT)로 회피하는지 보기",
    "교훈: vtab 성능은 구현의 '보고 정직성'에 달렸다 — 과장 보고는 플래너를 속이는 일"
  ], 8.15, 1.7, 4.58, 3.8, { fs: 12.5, gap: 8 });
  s.addNotes("2147483647 = INT_MAX. LogEst 아닌 double/rows 필드 설계(22장)와 연결. generate_series(1)만 주면 start=1뿐 — LIMIT와 함께면 0x21로 협상(43장 실측).");
})();

(function () { // 61. OP_VCreate/VDestroy/VBegin
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 나머지 V* 명령어: VCreate · VDestroy · VBegin", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.75, file: "src/vdbe.c : OP_VCreate · OP_VDestroy · OP_VBegin", fs: 12,
    lines: [
      ["case OP_VCreate: {", 0],
      ["  const char *zTab;  /* Name of the virtual table */", 0],
      ["  zTab = (const char*)sqlite3_value_text(&sMem);", 0],
      ["  if( zTab ){", 0],
      ["    rc = sqlite3VtabCallCreate(db, pOp->p1, zTab, &p->zErrMsg);", 1],
      ["  }", 0],
      ["}", 0],
      [" ", 2],
      ["case OP_VDestroy: {", 0],
      ["  db->nVDestroy++;", 0],
      ["  rc = sqlite3VtabCallDestroy(db, pOp->p1, pOp->p4.z);", 1],
      ["  db->nVDestroy--;", 0],
      ["}", 0],
      [" ", 2],
      ["case OP_VBegin: {", 0],
      ["  rc = sqlite3VtabBegin(db, pOp->p4.pVtab);", 1],
      ["}", 0]
    ],
    caption: "DDL·트랜잭션도 전부 모듈 메서드 위임 — VDBE의 vtab 대응은 이 3개+실행 4개가 전부."
  });
  bullets(s, [
    "VCreate: CREATE VIRTUAL TABLE의 실행 — 11장 스택의 실제 출발점",
    "VDestroy: DROP — nVDestroy 카운터로 스키마 재로드 충돌 방지",
    "VBegin: 명시적 BEGIN 전에 vtab 트랜잭션 열기(40장)",
    "이 밖에 VRename·VUpdate·VCheck·VInitIn — ★opcodes.h의 V* 전부가 모듈 호출 래퍼"
  ], 8.15, 1.7, 4.58, 4.4, { fs: 12.5, gap: 8 });
  s.addNotes("'VDBE는 vtab을 7~8개 명령어로 다룬다'는 정리. 각 case는 대부분 3~8줄 — 모든 무거운 일이 모듈에 있다(계층 분업의 실례).");
})();

(function () { // 62. nRef 커서 동시성
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 테이블과 커서의 생명주기: nRef와 해제 규칙", type: "T2 개념" });
  bullets(s, [
    "sqlite3_vtab.nRef — 열린 커서 수 카운터: OP_VOpen에서 ++, xClose 시 -- (vdbe.c 실측 발췌 8556~8567행)",
    "커서를 다 닫기 전엔 테이블 해제 불가 — VTable 래퍼(vtab.c)가 연결 단위로 참조 추적",
    "aVTrans[] — 트랜잭션 참여 vtab 목록(40장), 커밋/롤백 때 일괄 xCommit/xRollback",
    "스키마 변경·연결 종료 시: sqlite3VtabDisconnect/Unlink — '누가 지우나'의 답이 2주 메모리 규약과 동일 구조"
  ], M, 1.7, 12.1, 2.9, { fs: 14.5, gap: 10 });
  card(s, M, 4.85, 12.13, 1.5, C.tint, C.lineC);
  s.addText("왜 코어가 세는가", { x: M + 0.25, y: 5.0, w: 4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("구현자는 커서 할당(xOpen)·해제(xClose)만 담당 — 테이블 인스턴스의 생명주기는 코어가 관리한다.\n책임 분할: '커서는 너의 것, 테이블은 나의 것' — 이 경계 덕분에 구현자가 참조 카운트를 직접 다루지 않는다.", { x: M + 0.25, y: 5.34, w: 11.6, h: 0.9, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("9장 nRef 필드의 회수. sqlite3VtabLock/Unlock이 실제 카운터 — vdbe.c OP_VOpen 발췌의 pVtab->nRef++ 행(8567)을 언급.");
})();

(function () { // 63. PRAGMA module_list
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — PRAGMA module_list: 이 연결의 모든 vtab", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.3, h: 4.6, title: "terminal — 실측 (기본 빌드, 15개)", fs: 12.5,
    lines: [
      ["sqlite> PRAGMA module_list;", 0],
      ["fsdir", 1],
      ["generate_series        ← 오늘의 주인공", 1],
      ["bytecode", 1],
      ["dbstat                 ← 10주 예고했던 그것", 1],
      ["tables_used", 1],
      ["sqlite_stmt", 1],
      ["sqlite_dbpage          ← 페이지 통째로 (11주)", 1],
      ["rtree_i32", 1],
      ["fts4aux", 1],
      ["fts3", 1],
      ["zipfile", 1],
      ["fts4", 1],
      ["completion", 1],
      ["rtree", 1],
      ["fts3tokenize", 1]
    ]
  });
  bullets(s, [
    "vtab 확장의 대부분은 이미 코어 안에 — dbstat·sqlite_stmt처럼 코어 자기 진단도 vtab으로 만들었다",
    "실측 디테일: json_each는 목록에 없다 → SELECT 1 FROM json_each(...) 후엔 등장 — 지연 등록(30장)",
    "fts5가 없는 것 확인 — -DSQLITE_ENABLE_FTS5 필요(버전 노트)",
    "관련 PRAGMA: table_info로 vtab 열 구성(HIDDEN 포함) 확인 가능"
  ], 8.15, 1.75, 4.58, 4.1, { fs: 12.5, gap: 8 });
  s.addNotes("전부 실측(15개). '확장이 남의 이야기가 아니라 코어 곳곳에' — 이 관점이 15주 종합으로 이어짐. 표시 주석은 실측 후 단 해설.");
})();

(function () { // 64. 테이블 값 함수의 원리
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 테이블 값 함수: FROM 절의 함수 호출 문법", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 2.7, file: "ext/misc/series.c : 등가 쿼리 주석 (재회, 요약)", fs: 12,
    lines: [
      ["**    SELECT * FROM generate_series(0,100,5);", 1],
      ["**    SELECT * FROM generate_series", 1],
      ["**       WHERE start=0 AND stop=100 AND step=5;", 1],
      [" ", 2],
      ["/* 뒤에서 일어나는 일:", 2],
      ["   1. 파서: 테이블 이름 뒤 괄호 → 인자 목록으로 수용", 2],
      ["   2. resolve: 각 인자를 HIDDEN 열의 '=' 제약으로 변환", 2],
      ["   3. 나머지: 일반 WHERE 제약과 똑같이 협상·실행 */", 2]
    ],
    caption: "새 문법이 아니라 '제약의 다른 표기' — 35장의 메커니즘을 3단계로."
  });
  bullets(s, [
    "이 규약을 따르면 어떤 vtab이든 함수처럼 보인다 — json_each(json,path)·dbstat·rtree ...",
    "반대로 인자 없이 쓰려면 기본값 협상이 필요 — series는 start 없으면 에러(실측)",
    "LATERAL·unnest 같은 타 DB의 테이블 값 함수와 같은 개념 — SQL:2023 표준도 채택",
    "설계 요약: '함수의 인자 문법 + 테이블의 스캔 의미'를 HIDDEN 열이 접착"
  ], 8.15, 1.7, 4.58, 3.6, { fs: 12.5, gap: 8 });
  card(s, M, 4.78, 7.3, 1.72, C.tint, C.lineC);
  s.addText("에러도 협상의 일부 (실측)", { x: M + 0.22, y: 4.93, w: 6.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("SELECT value FROM generate_series LIMIT 3;\n→ Parse error: first argument to \"generate_series()\" missing or unusable\n— seriesBestIndex가 zErrMsg에 싣고 SQLITE_ERROR 반환(23장 bStartSeen).", { x: M + 0.22, y: 5.27, w: 6.85, h: 1.15, fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("에러 문구 실측(47장 백스토리). '파서 에러처럼 보이지만 준비 단계의 협상 에러' — 오류 메시지로 단계를 역추적하는 연습.");
})();

(function () { // 65. ext/misc 지도
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — ext/misc 60여 개: vtab 독해 훈련장", type: "T2 개념" });
  const cats = [
    ["읽기 쉬운 vtab", "series.c (955) · csv.c (982)\nregexp.c · totype.c", "이번 주 학습 세트"],
    ["코어 진단", "dbdump.c · dbinfo.c\nintck.c · spellfix.c", "관리 도구의 실체"],
    ["유틸리티 함수", "base64.c · compress.c\nuuid.c · percentile.c", "8주 함수 확장의 연장"],
    ["VFS·shim", "appendvfs.c · cksumvfs.c\nvfstrace.c (12주)", "확장점 3종의 교차지대"]
  ];
  cats.forEach(function (c, i) {
    const x = M + (i % 2) * 6.2, y = 1.7 + Math.floor(i / 2) * 1.5;
    card(s, x, y, 5.93, 1.32, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.22, y: y + 0.1, w: 5.5, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.22, y: y + 0.46, w: 3.6, h: 0.76, fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(c[2], { x: x + 3.9, y: y + 0.46, w: 1.9, h: 0.76, fontSize: 11, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  bullets(s, [
    "ext/misc = 확장점 3종(함수·VFS·vtab)의 예제 창고 — 파일 하나가 대개 한 가지 생각을 보여준다",
    "읽는 법은 오늘과 동일: 모듈 구조체 → Connect(스키마) → BestIndex(협상) → Filter/Next(커서)",
    "과제·심화 탐색 출발점으로 — 다음 주말에 series.c 완독, 그다음 csv.c 권장"
  ], M, 4.9, 12.1, 1.6, { fs: 14, gap: 8 });
  s.addNotes("60개 실측(ls ext/misc/*.c | wc -l). 파일별 줄수 표기도 실측. 학생별로 하나 골라 발표하는 미니 과제로 연결 가능.");
})();

(function () { // 66. xBestIndex 오작동 감시
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — \"%s.xBestIndex malfunction\": 코어의 방어", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.0, file: "src/where.c : whereLoopAddVirtualOne() — 검증 구간", fs: 12,
    lines: [
      ["  for(i=0; i<nConstraint; i++, pIdxCons++){", 0],
      ["    if( (iTerm = pUsage[i].argvIndex - 1)>=0 ){", 0],
      ["      int j = pIdxCons->iTermOffset;", 0],
      ["      if( iTerm>=nConstraint", 0],
      ["       || j<0", 0],
      ["       || (pTerm = termFromWhereClause(pWC, j))==0", 0],
      ["       || pNew->aLTerm[iTerm]!=0", 0],
      ["       || pIdxCons->usable==0", 1],
      ["      ){", 0],
      ["        sqlite3ErrorMsg(pParse,", 1],
      ["            \"%s.xBestIndex malfunction\",pSrc->pSTab->zName);", 1],
      ["        freeIdxStr(pIdxInfo);", 0],
      ["        return SQLITE_ERROR;", 0],
      ["      }", 0]
    ],
    caption: "구현자의 답변도 무조건 믿지 않는다 — argvIndex 중복·범위·미사용 제약 사용을 전수 검사."
  });
  bullets(s, [
    "믿지만 검사한다: argvIndex가 겹치거나 unusable 제약을 argv로 달라하면 즉시 에러",
    "10주 '부패에도 버퍼 오버플로 없음'과 같은 철학 — 확장 경계에서의 방어 코드",
    "실무 교훈: vtab 개발 중 이 메시지를 만나면 협상 반환값 규약 위반부터 의심",
    "ALWAYS/NEVER·assert와 함께 '계약의 강제' 계열 — 14주 커버리지 이야기의 예고편"
  ], 8.15, 1.7, 4.58, 3.8, { fs: 12.5, gap: 8 });
  s.addNotes("24장(정확성은 코어)의 다른 절반 — 코어는 결과 정확성을 보장하고, 동시에 이상한 협상 답변은 거부한다. 인접: omitMask 처리와 mNoOmit.");
})();

(function () { // 67. argv 순서 규약
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — argv 순서의 계약: argvIndex가 곧 소비 순서", type: "T2 개념" });
  const steps = [
    ["seriesBestIndex", "aConstraintUsage[j].argvIndex = ++nArg", "1번·2번·3번… 순서대로 번호 부여"],
    ["코어 (OP_VFilter)", "r[P3+2..] = 제약 값들을 argvIndex 순으로", "레지스터에 차례로 적재"],
    ["seriesFilter", "iArg=0; ... argv[iArg++]로 순서대로 소비", "idxNum 비트 순서와 무관 — argvIndex 순서가 법"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.7 + i * 1.3;
    card(s, M, y, 12.13, 1.15, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.25, y: y + 0.1, w: 2.6, h: 0.9, valign: "middle", fontSize: 13, bold: true, fontFace: MONO, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: M + 3.0, y: y + 0.1, w: 5.3, h: 0.9, valign: "middle", fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[2], { x: M + 8.45, y: y + 0.1, w: 3.4, h: 0.9, valign: "middle", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "실측으로 증명: gdb에서 argv[0]=1, argv[1]=10, argv[2]=3 (46장) — 괄호 인자 순서 그대로",
    "이 계약이 지켜지면 xFilter는 어떤 제약 조합이 와도 '몇 번째 인자가 무엇인지' idxNum 비트로만 알 수 있다",
    "문서의 계약 문장(의역): argvIndex>0인 제약만 argv로 오고, 그 순서는 argvIndex 오름차순 — 20장·23장·46장이 한 줄로 연결"
  ], M, 5.65, 12.1, 1.2, { fs: 13, gap: 7 });
  s.addNotes("오늘 발췌 3곳(BestIndex 배정·VFilter 꺼내기·Filter 소비)이 순서 계약으로 수미상관 — '강의가 아니라 소스가 말해주는 것'의 좋은 예.");
})();

(function () { // 68. 예비 — ORDER BY DESC 협상 실험
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 실험: ORDER BY value DESC의 협상 (실측)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 7.4, h: 3.3, title: "terminal — 실측", fs: 12.5,
    lines: [
      ["sqlite> EXPLAIN QUERY PLAN SELECT value", 0],
      ["   ... FROM generate_series(1,10) ORDER BY value DESC;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0xb:", 1],
      [" ", 2],
      ["sqlite> EXPLAIN QUERY PLAN SELECT value", 0],
      ["   ... FROM generate_series(1,10) ORDER BY value;", 0],
      ["`--SCAN generate_series VIRTUAL TABLE INDEX 0x13:", 1],
      [" ", 2],
      ["-- 정렬 노드(Sorter)가 사라졌는지 EXPLAIN으로 확인하기", 2]
    ]
  });
  bullets(s, [
    "0xb = 0x8(desc) | 0x3(start·stop) — 내림차순 비트가 협상에 참여",
    "23장 발췌: aOrderBy[0].desc를 보고 idxNum에 0x8/0x10 설정 + orderByConsumed=1",
    "orderByConsumed: '정렬은 내가 한다' — 코어가 Sorter 노드를 만들지 않는다 (9주 정렬 최적화의 vtab판)",
    "확장: GROUP BY value도 되나? — 안 됨(orderBy만 계약) — 문서 계약의 경계 읽기"
  ], 8.25, 1.8, 4.48, 3.6, { fs: 12.5, gap: 8 });
  s.addNotes("0x13 = 0x10(asc)|0x3 실측(asc 명시 시). orderByConsumed 후 EXPLAIN에서 Sorter 부재 확인까지가 미니 실험. 시간 3분 코스.");
})();

(function () { // 69. 예비 — 15주 종합 예고
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 15주 종합 예고: 세 번의 변경과 오늘의 자리", type: "T2 개념" });
  const rows5 = [
    ["4주", "키워드 1개", "생성기(★keywordhash.h)", "mkkeywordhash 재실행"],
    ["8주", "SQL 함수 1개", "등록 테이블(func.c)", "hello() 8줄"],
    ["12주", "VFS shim", "함수 포인터 2단(vfstrace)", "I/O 로그"],
    ["13주(안)", "vtab 1개", "sqlite3_module(series 변형)", "다음 학기 후보 — 과제로"]
  ];
  rows5.forEach(function (r, i) {
    const y = 1.7 + i * 0.95;
    card(s, M, y, 12.13, 0.82, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 1.1, h: 0.82, align: "center", valign: "middle", fontSize: 14, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 1.5, y: y, w: 2.6, h: 0.82, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(r[2], { x: M + 4.3, y: y, w: 4.3, h: 0.82, valign: "middle", fontSize: 12.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(r[3], { x: M + 8.75, y: y, w: 3.1, h: 0.82, valign: "middle", fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "15주는 이 표로 시작한다 — 세 diff가 '뚫은' 계층 위치를 나란히 놓고 확장점 설계의 공통점 3가지를 뽑는다",
    "오늘의 32장 지도가 그 종합판의 초안 — 사본 한 장 갖고 가기"
  ], M, 5.65, 12.1, 1.1, { fs: 13.5, gap: 7 });
  s.addNotes("13주차가 종합의 재료를 완성시키는 마지막 주라는 위치 정리. 4번째 변경(vtab 추가)은 15주 심화 과제 후보로만.");
})();

(function () { // 70. 예비 — 과제 안내
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 과제: series.c 읽고 나만의 vtab 스케치", type: "T2 개념" });
  const steps = [
    ["1", "series.c 핵심 함수 6개에 한 줄씩 주석 달기 — 18~23장 발췌가 목차 (완독 955줄은 보너스)"],
    ["2", "EQP 실험 5종: 인자·WHERE·ORDER BY·LIMIT를 바꿔 idxNum을 예측하고 실측과 대조 (43장 서식)"],
    ["3", "(보너스) generate_squares(밑, 지수) vtab 스케치 — 모듈 구조체와 Connect·BestIndex·Filter만 의사코드"],
    ["4", "(탐구) value BETWEEN 협상(0x1100)이 머리 주석의 어떤 문단과 대응하는지 서술 — 14주 커밋 읽기 예습"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.75 + i * 1.08;
    card(s, M, y, 12.13, 0.94, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.25, y: y, w: 0.7, h: 0.94, align: "center", valign: "middle", fontSize: 26, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: M + 1.15, y: y, w: 10.8, h: 0.94, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 6.25, 11.5, "제출: 텍스트 PDF 1~2장. 채점 기준 = idxNum 예측의 정확성과 협상 메커니즘 서술 — 오늘 20~24장·43장의 복습이 전부.");
  s.addNotes("과제도 실측 기반: 2번은 43장과 똑같은 서식. 4번은 14주(커밋 읽기)로 가는 다리 — 주석 날짜 2024-08-22 추적.");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 시연 실패 대안
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "시연 여의치 않을 때 — 슬라이드가 곧 실측 기록", type: "예비" });
  const its = [
    ["터미널이 안 보이면", "42~44장 출력은 3.54.1 실측 그대로 — 슬라이드 넘기며 같은 해부 진행"],
    ["gdb 진입 실패", "45~46장에 큐시트와 출력 전부 — '무엇을 봤을 것인가'로 강의 진행"],
    ["fts5 데모 요청", "이 빌드엔 미포함(버전 노트) — 25~27장 그림 + 'no such module: fts5' 에러 실측으로 설명"],
    ["시간 부족", "EQP(42~43) + EXPLAIN(44)만 — gdb(45~47)는 다음 주 초반 5분으로 이월"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, C.inkCard, C.inkSoft);
    s.addText(it[0], { x: x + 0.22, y: y + 0.16, w: 5.5, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: y + 0.56, w: 5.55, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  s.addNotes("다크 예비 1 — 전 시연이 로컬·실측 기반이라 실패 확률은 낮음. '슬라이드=실험 기록' 원칙이 이 덱의 구원자(10주와 동일).");
})();

(function () { // 72. 다크 예비 — 예비 종료
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 남은 시간 질문 받기", type: "예비" });
  s.addText("오늘 배운 것으로 이미 답할 수 있는 질문들", { x: M, y: 1.8, w: 9, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  const qs = [
    "vtab은 왜 트리거처럼 스키마에 저장되나? — CREATE VIRTUAL TABLE 문이 sqlite_schema에 행으로(6주·11장)",
    "generate_series에 인덱스를 못 거는 이유는? — B-Tree가 없으니 탐색 방법 자체를 xBestIndex로 협상(8장·22장)",
    "JSON 열에 인덱스를 걸 수 있나? — json_each(...)->yielding 함수 인덱스·표현식 인덱스로 — 15주 읽을거리",
    "vtab 결과는 어디에 캐시되나? — 안 됨: 매 스캔이 xFilter부터 — 커서는 상태를 안 갖는다(17장)",
    "PRAGMA로 vtab을 볼 수 있나? — module_list·table_info — 63장 실측"
  ];
  qs.forEach(function (q, i) {
    const y = 2.4 + i * 0.82;
    card(s, M, y, 12.13, 0.7, C.inkCard, C.inkSoft);
    s.addText(q, { x: M + 0.28, y: y, w: 11.6, h: 0.7, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("다크 예비 2 — Q&A 유도용. 각 질문에 오늘 몇 장으로 답되는지 슬라이드 번호를 붙여 두었다.");
})();

p.writeFile({ fileName: "../decks/week13.pptx" }).then(function () {
  console.log("week13 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
