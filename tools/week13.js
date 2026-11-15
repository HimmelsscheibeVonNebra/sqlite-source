// week13_sqlite_3.54.1.pptx — 13주: 확장 — 가상 테이블, FTS5, JSON (66장)
// 발죽·줄번호·출력은 전부 version-3.54.1 실측 (upstream/ 읽기전용 트리 + build/sqlite3 실행)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "13주 — 확장: 가상 테이블, FTS5, JSON";
const T = 73, WK = "13주/15";

// VT 팔레트: ④ CodeGen 녹색 계열 + vtab 확장 강조
const VT = {
  green: "16A34A", deep: "0B5A2A", mid: "7FC79E", pale: "DFF2E6",
  accent: C.accent, hi: "FFC46B",
};

// 그림용 작은 박스 (항상 새 옵션 객체)
function gbox(s, { x, y, w, h, txt, sub, fill, mono = true, fs = 12, tc, bold = true }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: fill }, shadow: shadow() });
  const runs = [{ text: txt, options: { fontFace: mono ? MONO : F, fontSize: fs, bold, color: tc || C.primDeep, breakLine: !!sub } }];
  if (sub) runs.push({ text: sub, options: { fontFace: F, fontSize: fs - 3.5, color: tc || C.muted } });
  s.addText(runs, { x, y, w, h, align: "center", valign: "middle", margin: 0.03 });
}

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("13주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("확장 —\n가상 테이블, FTS5, JSON", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("B-Tree 대신 \"커서처럼 생긴 함수 포인터 테이블\"을 플래너와 VDBE에 끼운다 — 중간쪽 플러그인", { x: MAR, y: 4.45, w: 11.6, h: 0.45, fontFace: F, fontSize: 16.5, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: VFS — 아래쪽 플러그인 · 오늘: 계층을 뚫지 않고 옆으로", { x: MAR, y: 5.02, w: 9, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("핵심 메시지: vtab은 B-Tree를 다른 구현으로 갈아끼우는 중간쪽 플러그인. 12주 VFS와 짝.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 엽으로: 옆으로 끼어드는 법", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 13, {
    note: "교재: ext/misc/series.c (955줄) — 리포지토리에서 가장 좋은 \"전체 읽기\" 교재 · 산출물: module↔BtCursor 대응 표, OP_V* 치환판, 확장점 4종 총표",
    agenda: ["module", "등록·생성", "협상", "OP_V*", "series.c", "FTS5·JSON", "시연·정리"],
    inherit: "지난주가 넘겨준 것: shim 패턴, 함수 포인터 테이블 사고법 (12주 VFS 함수 포인터 2표) → 오늘 module에 그대로 적용",
  });
  s.addNotes("13/15주 · Ⅳ 엽과 종합(1/3). 지난주 사고법이 오늘 그대로 쓰인다는 점을 먼저.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "B-Tree 자리에 커서를 끼우면 무엇이든 테이블이 된다 — 계층을 뚫지 않고 옆으로 확장한다", beats: [["계약","sqlite3_module — 커서처럼 생긴 함수 포인터"],["호출 경로","xBestIndex 협상과 OP_V*"],["series.c","955줄 완독 — 가장 작은 전체"],["생태계","FTS5도 vtab, json_each도 vtab"],["다음 주","코드 바깥 — 테스트와 커밋"]], n: 3, total: T, weekLabel: WK });
}

// ---------- S3 가상 테이블이란 (T4 기준 그림: 대체 다이어그램)
{
  const s = p.addSlide();
  frame(p, s, { block: "개념 · 가상 테이블", type: "T4", title: "가상 테이블이란 — B-Tree 자리에 끼우는 또 하나의 커서", n: 4, total: T, weekLabel: WK });
  gbox(s, { x: 1.2, y: 1.72, w: 3.4, h: 0.6, txt: "일반 테이블", fill: C.tint, mono: false, fs: 13.5 });
  s.addText("⑦ VDBE — OP_OpenRead / OP_Column / OP_Next", { x: 4.9, y: 1.78, w: 7.5, h: 0.5, fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
  gbox(s, { x: 1.2, y: 2.5, w: 3.4, h: 0.72, txt: "BtCursor", sub: "btree.c 커서", fill: "E0731D", tc: "FFFFFF" });
  s.addText("↕", { x: 1.2, y: 3.28, w: 3.4, h: 0.4, align: "center", fontFace: F, fontSize: 18, bold: true, color: C.muted, margin: 0 });
  gbox(s, { x: 1.2, y: 3.66, w: 3.4, h: 0.72, txt: "B-Tree 페이지", sub: "10주 교재", fill: "E0731D", tc: "FFFFFF" });
  s.addShape(p.shapes.LINE, { x: 4.85, y: 2.1, w: 0, h: 2.2, line: { color: C.line, width: 1.25 } });
  gbox(s, { x: 5.15, y: 2.5, w: 3.4, h: 0.72, txt: "sqlite3_vtab_cursor", sub: "모듈이 만든 커서", fill: VT.green, tc: "FFFFFF" });
  s.addText("↕", { x: 5.15, y: 3.28, w: 3.4, h: 0.4, align: "center", fontFace: F, fontSize: 18, bold: true, color: C.muted, margin: 0 });
  gbox(s, { x: 5.15, y: 3.66, w: 3.4, h: 0.72, txt: "임의의 저장", sub: "계산·CSV·메모리·원격…", fill: VT.green, tc: "FFFFFF" });
  arrow(p, s, 8.62, 2.86, 9.25, 2.86, { width: 2.5 });
  gbox(s, { x: 9.3, y: 2.5, w: 3.5, h: 1.88, txt: "가상 테이블", sub: "VDBE가 같은 방식으로\n대화하는 또 하나의 상대\n(계약은 sqlite3_module)", fill: C.accentSoft, mono: false, fs: 14 });
  band(p, s, "SELECT ... FROM t 는 t가 일반 테이블인지 가상 테이블인지 몰라도 된다 — ⑤ VDBE가 OP_V*로 갈아끼울 뿐", { y: 5.75 });
  s.addNotes("기준 그림(대체 다이어그램). 왼쪽 7주·10주의 세계, 오른쪽 오늘의 세계. 색: B-Tree 주황 vs vtab 녹색.");
}

// ---------- D1 섹션: module 계약 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: "module 계약", bridge: "아래 플러그인(VFS)을 봤다", q: "중간에 끼어드는 플러그인은 어떻게 생겼나?", n: 5, total: T, weekLabel: WK });
}

// ---------- S4 sqlite3_module 메서드 표 (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · sqlite3.h", type: "T3", title: "sqlite3_module — 메서드 24개, 순서 그대로", n: 6, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.6, colW: [4.9, 5.1, 2.33], fs: 12, rowH: 0.31,
    head: ["메서드 (선언 순서 그대로)", "하는 일", "버전"],
    rows: [
      ["xCreate / xConnect", "스키마 선언 — CREATE TABLE 문 반환", "v1"],
      ["xBestIndex", "플래너와 협상 — 제약·비용·정렬", "v1"],
      ["xDisconnect / xDestroy", "연결 해제 / 테이블 파괴", "v1"],
      ["xOpen / xClose", "커서 생성 / 해제", "v1"],
      ["xFilter", "커서 초기화 — 제약 값들을 인자로", "v1"],
      ["xNext / xEof", "한 행 전진 / 끝 판정", "v1"],
      ["xColumn / xRowid", "현재 행의 컬럼 / rowid 반환", "v1"],
      ["xUpdate", "쓰기 — INSERT·UPDATE·DELETE 전부", "v1"],
      ["xBegin·xSync·xCommit·xRollback", "트랜잭션 2단계 커밋", "v1"],
      ["xFindFunction", "함수 오버로드 — LIKE·REGEXP 재정의", "v1"],
      ["xRename", "테이블 이름 변경", "v1"],
      ["xSavepoint·xRelease·xRollbackTo", "세이브포인트", "v2"],
      ["xShadowName", "shadow table 이름 공개", "v3"],
      ["xIntegrity", "PRAGMA integrity_check 협업", "v4"],
    ],
    hlRow: 1,
  });
  s.addText("첫 필드는 iVersion (int) — 채운 버전까지만 코어가 호출한다 · sqlite3.h 7,739행 실측", { x: MAR, y: 6.55, w: 12.33, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("기준 표. v1이 19개(읽기+쓰기+트랜잭션), v2~v4가 5개 추가. 오늘 시연 교재 series.c는 대부분 0(비활성).");
}

// ---------- S5 xCreate / xConnect
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · sqlite3.h", type: "T2", title: "xCreate / xConnect — 스키마를 동적으로 선언한다", n: 7, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 1.28, size: 12.5,
    header: "sqlite3.h : sqlite3_module 발췌 · v3.54.1",
    lines: [
      "int (*xCreate)(sqlite3*, void *pAux, int argc, const char *const*argv,",
      "               sqlite3_vtab **ppVTab, char**);",
      "int (*xConnect)(sqlite3*, void *pAux, int argc, const char *const*argv,",
      "               sqlite3_vtab **ppVTab, char**);",
    ],
    hl: [0, 2],
    note: "시그니처가 완전히 같다 — 다른 점은 호출 시점과 shadow table 생성 여부뿐",
  });
  card(p, s, { x: MAR, y: 4.1, w: 6.0, h: 1.9, fill: C.tint, title: "xCreate — CREATE VIRTUAL TABLE", body: "테이블을 만들 때 1회\nshadow table(FTS5의 %_data 등)도\n이때 만든다", tY: 4.3, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.1, w: 6.03, h: 1.9, fill: C.tint2, title: "xConnect — 스키마 로드·쿼리마다", body: "기존 테이블에 연결할 때\n재접속마다 불리고, 저장소는\n건드리지 않는다", tY: 4.3, ts: 14.5 });
  band(p, s, "둘이 같으면 eponymous 전용 테이블이 된다 — series.c가 정확히 이 경우 (xCreate=0)", { y: 6.2 });
  s.addNotes("차이 한 줄: CREATE 시점의 저장소 생성. 시그니처 동일성이 34장 eponymous 판정 근거.");
}

// ---------- S6 xBestIndex 개념
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · sqlite3.h", type: "T2", title: "xBestIndex — 플래너와의 협상 (9주 연결)", n: 8, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "왜 협상인가", desc: "가상 테이블 안을 코어가 들여다볼 수 없다 — 비용·인덱스를 모듈만 안다" },
    { lead: "9주 회상", desc: "whereLoopAddBtree가 Index 후보를 돌며 비용을 계산했다면, vtab은 그 계산을 xBestIndex에게 위임한다" },
    { lead: "결과", desc: "쓸 제약(argvIndex)·버릴 제약·예상 비용·정렬 가능 여부를 돌려준다 — 서류 양식이 sqlite3_index_info" },
  ], { rowH: 1.18 });
  band(p, s, "코어의 인덱스 후보 = 모듈의 협상 응답 — 같은 WhereLoop 표에 들어가 경쟁한다", { y: 5.6 });
  s.addNotes("18장 whereLoopAddVirtual에서 이 협상의 실제 호출 지점을 본다.");
}

// ---------- S7 커서 메서드 흐름 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · sqlite3.h", type: "T4", title: "커서 메서드 흐름 — xOpen → xFilter → (xNext ↔ xEof) → xColumn", n: 9, total: T, weekLabel: WK });
  gbox(s, { x: MAR, y: 2.05, w: 2.35, h: 0.95, txt: "xOpen", sub: "커서 생성", fill: C.tint });
  gbox(s, { x: 3.25, y: 2.05, w: 2.35, h: 0.95, txt: "xFilter", sub: "첫 행으로 초기화\n(제약 값 = 인자)", fill: VT.green, tc: "FFFFFF" });
  gbox(s, { x: 6.05, y: 2.05, w: 2.35, h: 0.95, txt: "xColumn / xRowid", sub: "현재 행 반환", fill: VT.green, tc: "FFFFFF" });
  gbox(s, { x: 9.0, y: 2.05, w: 2.35, h: 0.95, txt: "xClose", sub: "커서 해제", fill: C.tint });
  arrow(p, s, 2.85, 2.52, 3.25, 2.52, { width: 2.25 });
  arrow(p, s, 5.6, 2.52, 6.05, 2.52, { width: 2.25 });
  arrow(p, s, 8.4, 2.52, 9.0, 2.52, { width: 2.25 });
  gbox(s, { x: 6.05, y: 3.9, w: 2.35, h: 0.8, txt: "xNext", sub: "한 행 전진", fill: VT.deep, tc: "FFFFFF" });
  s.addShape(p.shapes.LINE, { x: 8.75, y: 2.62, w: 0.95, h: 1.35, line: { color: C.accent, width: 2, endArrowType: "triangle" }, flipV: true });
  gbox(s, { x: 9.35, y: 3.9, w: 2.35, h: 0.8, txt: "xEof", sub: "끝났나?", fill: VT.deep, tc: "FFFFFF" });
  s.addShape(p.shapes.LINE, { x: 8.42, y: 4.3, w: 0.91, h: 0, line: { color: VT.mid, width: 2, beginArrowType: "triangle", endArrowType: "triangle", dashType: "dash" } });
  s.addShape(p.shapes.LINE, { x: 7.22, y: 2.62, w: 0, h: 1.72, line: { color: VT.mid, width: 2, beginArrowType: "triangle", endArrowType: "triangle", dashType: "dash" } });
  s.addText("VFilter 후 루프 — vdbe.c OP_VNext가 xNext→xEof 순서로 부른 뒤 참이면 P2로 점프", { x: MAR, y: 5.0, w: 12.33, h: 0.32, align: "center", fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "7주 step 루프의 커서 삼형제(Next/Column/Reset)와 같은 모양 — 통화 상대가 module일 뿐", { y: 5.7 });
  s.addNotes("기준 그림 2호. OP_VFilter(23장)가 이 그림의 어디에 해당하는지 계속 묻는다.");
}

// ---------- S8 xUpdate
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · sqlite3.h", type: "T2", title: "xUpdate — 읽기에 더해 쓰기가 필요한 것", n: 10, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 0.95, size: 12.5,
    header: "sqlite3.h : sqlite3_module 발췌 · v3.54.1",
    lines: [
      "int (*xUpdate)(sqlite3_vtab *, int, sqlite3_value **, sqlite3_int64 *);",
    ],
    hl: [0],
    note: "INSERT·UPDATE·DELETE가 전부 이 메서드 하나 — argv에 rowid와 값이 들어온다",
  });
  rows3(p, s, [
    { lead: "읽기 대비 추가되는 것", desc: "트랜잭션 4인방(xBegin·xSync·xCommit·xRollback) + 세이브포인트 3인방이 함께 요구된다" },
    { lead: "xUpdate=0이면?", desc: "읽기 전용 가상 테이블 — series·json_each가 그렇다 (\"cannot modify ... because it is read-only\")" },
  ], { y: 3.85, rowH: 1.0 });
  band(p, s, "쓰기 가능 vtab = 트랜잭션 계약까지 이행 — 오늘 교재는 읽기만으로 단순화", { y: 6.1 });
  s.addNotes("쓰기 vtab은 2단계 커밋까지 계약이 커진다. FTS5가 완성형 사례.");
}

// ---------- S9 module ↔ BtCursor 대응 표 (기준 표, 백미)
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · 비교", type: "T4", title: "module ↔ BtCursor — 커서 연산 한 줄씩 대응", n: 11, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, colW: [4.6, 3.9, 3.83], fs: 12.5, rowH: 0.5,
    head: ["B-Tree 커서 (10주)", "가상 테이블", "비고"],
    rows: [
      ["sqlite3BtreeCursor(0)", "xOpen", "커서 생성"],
      ["sqlite3BtreeTableMoveto", "xFilter", "시작 위치 — 제약 값 인자"],
      ["sqlite3BtreeNext", "xNext", "한 행 전진"],
      ["커서 상태(eState)", "xEof", "끝 판정 — 함수로 분리"],
      ["sqlite3BtreePayload", "xColumn", "현재 행의 값"],
      ["BtCursor.keyInfo 순서", "orderByConsumed", "정렬 약속"],
      ["—  (인덱스 후보)", "xBestIndex", "플래너 협상 (9주)"],
    ],
  });
  s.addText("대응이 맞는 이유: OP_Column/OP_Next가 부르던 함수를 OP_VColumn/OP_VNext가 다른 이름으로 부를 뿐 — 계층 구조는 그대로", { x: MAR, y: 5.85, w: 12.33, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  band(p, s, "10주 학습이 한 표로 재활용된다 — 이 주의 백미 · 기준 표", { y: 6.3 });
  s.addNotes("기준 표. 10주 apPage[]/aiCellId[] 그림의 vtab 판. 15주 종합에서 재등장.");
}

// ---------- S10 sqlite3_vtab / sqlite3_vtab_cursor (반쪽 구조체)
{
  const s = p.addSlide();
  frame(p, s, { block: "계약 · sqlite3.h", type: "T3", title: "sqlite3_vtab / sqlite3_vtab_cursor — 구현체가 받는 반쪽", n: 12, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.0, size: 13,
    header: "sqlite3.h : 8,065행 · 8,089행 · v3.54.1",
    lines: [
      "struct sqlite3_vtab {",
      "  const sqlite3_module *pModule;  /* The module for this virtual table */",
      "  int nRef;                       /* Number of open cursors */",
      "  char *zErrMsg;                  /* Error message from sqlite3_mprintf() */",
      "};",
      "struct sqlite3_vtab_cursor {",
      "  sqlite3_vtab *pVtab;      /* Virtual table of this cursor */",
      "};",
    ],
    hl: [1, 6],
    note: "구현체는 이걸 첫 멤버로 넣어 확장한다 — \"반쪽 구조체\" 상속 관례",
  });
  card(p, s, { x: MAR, y: 4.6, w: 6.0, h: 1.55, fill: C.tint2, title: "12주 사고법 재사용", body: "io_methods가 FILE*를 감쌌듯이\nmodule이 vtab을 감싼다 — 방향만 반대", tY: 4.8, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.6, w: 6.03, h: 1.55, fill: C.tint2, title: "26장에서 만날 실례", body: "series_cursor { base; iValue; ... }\n— base가 바로 이 반쪽", tY: 4.8, ts: 14.5 });
  s.addNotes("nRef(열린 커서 수)·zErrMsg(모듈→코어 에러 채널)까지 주목.");
}

// ---------- S11 sqlite3_create_module (등록 시점)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록 · vtab.c", type: "T3", title: "sqlite3_create_module — 등록은 8주 함수와 같은 패턴", n: 13, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.62, size: 12.5,
    header: "src/vtab.c : sqlite3_create_module · v3.54.1",
    lines: [
      "int sqlite3_create_module(",
      "  sqlite3 *db, const char *zName,",
      "  const sqlite3_module *pModule, void *pAux",
      "){",
      "  return createModule(db, zName, pModule, pAux, 0);",
      "}",
      "// createModule → sqlite3VtabCreateModule →",
      "//   sqlite3HashInsert(&db->aModule, zName, pMod)",
    ],
    hl: [7],
    note: "연결의 aModule 해시에 이름→module으로 저장 — 8주 aFunc 함수 해시와 같은 그림",
  });
  rows3(p, s, [
    { lead: "등록 시점은 밖", desc: "확장 진입점(sqlite3_series_init 등)이 prepare 전에 등록 — 스키마보다 먼저" },
  ], { y: 4.9, rowH: 0.85 });
  s.addNotes("aModule 해시 = 함수 해시의 vtab판. 52장 .load와 연결.");
}

// ---------- S12 요약: 중간쪽 플러그인
{
  const s = p.addSlide();
  frame(p, s, { block: "개념 · 정리", type: "T2", title: "요약 — VFS는 아래쪽, vtab은 중간쪽 플러그인", n: 14, total: T, weekLabel: WK });
  const rows = [
    [7, "⑧ VFS", "unixRead", "아래쪽 — 최하단 파일 I/O 교체"],
    [6, "⑦ Pager", "pager_write", "—"],
    [5, "⑥ B-Tree", "btreeOps", "여기를 통째로 건너뛴다"],
    [4, "⑤ VDBE", "OP_V*", "중간쪽 — 여기서 갈아탄다"],
    [3, "④ CodeGen", "vtab.c", "협상 참여"],
  ];
  rows.forEach((r, i) => {
    const y = 1.72 + i * 0.74, ly = LAYERS[r[0]], dim = i === 1 || i === 2;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 7.6, h: 0.62, rectRadius: 0.06, fill: { color: dim ? C.tint : ly.c } });
    s.addText(r[1], { x: MAR + 0.25, y, w: 2.3, h: 0.62, valign: "middle", fontFace: F, fontSize: 14, bold: true, color: dim ? C.muted : (ly.darkTx ? "241D04" : "FFFFFF"), margin: 0 });
    s.addText(r[2], { x: MAR + 2.6, y, w: 2.2, h: 0.62, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: dim ? C.muted : (ly.darkTx ? "241D04" : "FFFFFF"), margin: 0 });
    s.addText(r[3], { x: MAR + 4.9, y, w: 2.7, h: 0.62, valign: "middle", fontFace: F, fontSize: 10.5, color: dim ? C.muted : (ly.darkTx ? "3E3208" : "EAF2FB"), margin: 0 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.6, y: 1.72, w: 4.2, h: 0.62, rectRadius: 0.06, fill: { color: VT.deep } });
  s.addText("VFS: 아래쪽 플러그인 (12주)", { x: 8.75, y: 1.72, w: 3.9, h: 0.62, valign: "middle", fontFace: F, fontSize: 12.5, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.6, y: 2.46, w: 4.2, h: 0.62, rectRadius: 0.06, fill: { color: VT.green } });
  s.addText("vtab: 중간쪽 플러그인 (13주)", { x: 8.75, y: 2.46, w: 3.9, h: 0.62, valign: "middle", fontFace: F, fontSize: 12.5, bold: true, color: C.white, margin: 0 });
  card(p, s, { x: 8.6, y: 3.3, w: 4.2, h: 2.0, fill: C.accentSoft, title: "뚫지 않고 옆으로", body: "계층 호출 규칙(2주)은 그대로\n살아있고, ⑤가 부르는 함수만\n갈라진다 — 안전한 확장", tY: 3.5, ts: 14 });
  band(p, s, "같은 함수 포인터 사고법이 위(8주 함수)·아래(12주 VFS)·옆(13주 vtab)를 잇는다", { y: 5.85 });
  s.addNotes("계획 핵심 메시지 슬라이드. ⑥ B-Tree를 '건너뛴다'는 점을 강조.");
}

// ---------- D2 섹션: 호출 경로 — 플래너와 VDBE로 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: '호출 경로 — 플래너와 VDBE로', bridge: '계약서를 읽었다', q: '누가 언제 이 메서드들을 부르나?', n: 15, total: T, weekLabel: WK });
}

// ---------- S13 호출 경로 개관 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "경로 개관", type: "T5", title: "호출 경로 개관 — CREATE부터 실행까지", n: 16, total: T, weekLabel: WK });
  const steps = [
    ["CREATE VIRTUAL TABLE", "파서 — 14장", C.tint, C.primDeep],
    ["sqlite3VtabCallCreate", "vtab.c — 15장", VT.green, "FFFFFF"],
    ["xCreate/xConnect", "모듈 — 16장", VT.deep, "FFFFFF"],
    ["whereLoopAddVirtual", "where.c — 18장", VT.green, "FFFFFF"],
    ["xBestIndex", "모듈 — 19~20장", VT.deep, "FFFFFF"],
    ["OP_VOpen·VFilter·VNext", "vdbe.c — 23~24장", "C99A0A", "241D04"],
    ["xOpen·xFilter·xNext·xColumn", "모듈 — 25장~", VT.deep, "FFFFFF"],
  ];
  steps.forEach((st, i) => {
    const x = MAR + (i % 4) * 3.14, y = 1.9 + Math.floor(i / 4) * 1.62;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 1.15, rectRadius: 0.08, fill: { color: st[2] }, shadow: shadow() });
    s.addText([
      { text: st[0], options: { fontFace: MONO, fontSize: 11, bold: true, color: st[3], breakLine: true } },
      { text: st[1], options: { fontFace: F, fontSize: 10, color: st[3] } },
    ], { x: x + 0.12, y, w: 2.71, h: 1.15, align: "center", valign: "middle", margin: 0 });
    if (i % 4 < 3 && i < 6) arrow(p, s, x + 2.96, y + 0.57, x + 3.13, y + 0.57, { width: 1.75 });
  });
  arrow(p, s, MAR + 3.2, 3.05, MAR + 0.15, 4.5, { color: C.primMid, width: 1.75 });
  band(p, s, "④(vtab.c)가 모듈을 부르고, ⑨플래너가 협상하고, ⑤VDBE가 반복 호출한다 — 기준 그림", { y: 5.55 });
  s.addNotes("기준 그림. 이 그림의 각 박스가 앞으로 15~32장의 목차.");
}

// ---------- S14 CREATE VIRTUAL TABLE 파싱
{
  const s = p.addSlide();
  frame(p, s, { block: "등록 경로", type: "T5", title: "① 파싱 — 일반 CREATE와 같은 길", n: 17, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 1.62, size: 13,
    header: "SQL — 우리 빌드에서는? (build/sqlite3 · v3.54.1)",
    lines: [
      "sqlite> CREATE VIRTUAL TABLE t USING echo(...);",
      "Error: no such module: echo",
      "",
      "-- 파서는 USING 절만 문법으로 알고 모듈은 모른다",
      "-- 호출은 sqlite3EndTable → sqlite3VtabCallCreate (15장)",
    ],
    hl: [1],
    note: "에러 메시지가 증거 — 파싱은 됐고 모듈 등록만 없었다",
  });
  rows3(p, s, [
    { lead: "파서가 특별히 아는 것", desc: "USING module_name(arg...) 구문뿐 — 나머지는 일반 CREATE TABLE 파이프라인 그대로" },
    { lead: "5주 회상", desc: "parse.y의 create_table_stmt에 ifnotexists(VIRTUAL) 단어 추가 — 문법 확장은 최소" },
  ], { y: 4.05, rowH: 1.0 });
  s.addNotes("실측 에러로 '파서는 모른다'를 보여준다. xCreate는 스키마 저장 후 실행 단계에서.");
}

// ---------- S15 sqlite3VtabCallCreate
{
  const s = p.addSlide();
  frame(p, s, { block: "등록 경로", type: "T5", title: "② vtab.c: sqlite3VtabCallCreate — 모듈 찾아 생성 위임", n: 18, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3EndTable", "sqlite3VtabCallCreate", "vtabCallConstructor", "xCreate (모듈)"],
    cur: 1,
    header: "src/vtab.c : sqlite3VtabCallCreate · v3.54.1",
    lines: [
      "pTab = sqlite3FindTable(db, zTab, db->aDb[iDb].zDbSName);",
      "zMod = pTab->u.vtab.azArg[0];",
      "pMod = (Module*)sqlite3HashFind(&db->aModule, zMod);",
      "if( pMod==0 || pMod->pModule->xCreate==0",
      "              || pMod->pModule->xDestroy==0 ){",
      "  *pzErr = sqlite3MPrintf(db, \"no such module: %s\", zMod);",
      "}else{",
      "  rc = vtabCallConstructor(db, pTab, pMod,",
      "         pMod->pModule->xCreate, pzErr);",
      "}",
    ],
    hl: [2, 8, 9],
    note: "azArg[0] = USING 뒤의 모듈 이름 — aModule 해시 조회가 전부, 특별한 건 없다",
  });
  s.addNotes("699행 CallConnect와 774행 CallCreate가 쌍둥이. VDBE(OP_VCreate)가 이 함수를 부른다.");
}

// ---------- S16 xConnect 호출 + declare_vtab 규약
{
  const s = p.addSlide();
  frame(p, s, { block: "등록 경로", type: "T5", title: "③ xConnect — CREATE TABLE 문을 돌려주는 규약", n: 19, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3VtabCallConnect", "vtabCallConstructor", "xConnect (모듈)", "sqlite3_declare_vtab"],
    cur: 2,
    header: "src/vtab.c : sqlite3_declare_vtab 발췌 · v3.54.1",
    lines: [
      "int sqlite3_declare_vtab(sqlite3 *db, const char *zCreateTable){",
      "  /* Verify that the first two keywords ... really are",
      "  ** \"CREATE\" and \"TABLE\". */",
      "  ...",
      "  sParse.eParseMode = PARSE_MODE_DECLARE_VTAB;",
      "  ...",
      "}",
      "// 모듈은 \"CREATE TABLE x(컬럼...)\" 문자열을",
      "// 돌려준다 — 코어가 이를 파싱해 스키마 등록",
    ],
    hl: [4],
    note: "스키마가 문자열로 오간다 — 모듈과 코어의 계약도 SQL 문장 하나",
  });
  s.addNotes("모듈→코어 방향 통신이 SQL 문자열이라는 점이 백미. 27장 seriesConnect 실측과 연결.");
}

// ---------- S17 shadow table
{
  const s = p.addSlide();
  frame(p, s, { block: "등록 경로", type: "T2", title: "shadow table — 실제 저장은 일반 테이블로", n: 20, total: T, weekLabel: WK });
  gbox(s, { x: 1.4, y: 2.1, w: 4.2, h: 1.05, txt: "CREATE VIRTUAL TABLE ft USING fts5(body)", sub: "사용자가 보는 표면", fill: VT.green, tc: "FFFFFF", fs: 12 });
  arrow(p, s, 3.5, 3.18, 3.5, 3.72, { width: 2.5 });
  gbox(s, { x: 1.4, y: 3.75, w: 4.2, h: 0.62, txt: "ft_data", sub: "역색인", fill: C.tint, fs: 12 });
  gbox(s, { x: 1.4, y: 4.45, w: 4.2, h: 0.62, txt: "ft_content", sub: "본문", fill: C.tint, fs: 12 });
  gbox(s, { x: 1.4, y: 5.15, w: 4.2, h: 0.62, txt: "ft_docsize · ft_config", sub: "메타", fill: C.tint, fs: 12 });
  card(p, s, { x: 6.3, y: 2.1, w: 6.5, h: 2.15, fill: C.tint2, title: "이름 규칙 (실측: ext/fts5/fts5_storage.c)", body: "azStmt[]의 SQL 문자열들이 %Q.'%q_content' ·\n'%q_docsize' · '%q_config' 테이블을 읽고 쓴다 —\nFTS5 내부가 평범한 SQL을 날리는 고객", tY: 2.3, ts: 13.5, bs: 12 });
  card(p, s, { x: 6.3, y: 4.45, w: 6.5, h: 1.32, fill: C.tint2, title: "42장 예고", body: "CREATE 직후 sqlite_schema를 조회하면 이 테이블들이 보인다 — 시리즈는 shadow 없이 계산만", tY: 4.65, ts: 13.5, bs: 12 });
  s.addNotes("FTS5는 vtab 읽기 + shadow 쓰기의 조합. xShadowName(v3)이 이 이름들을 코어에 공개.");
}

// ---------- S18 whereLoopAddVirtual
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너", type: "T5", title: "④ whereLoopAddVirtual — 9주 whereLoopAddBtree의 쌍둥이", n: 21, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3WhereBegin", "whereLoopAddAll", "whereLoopAddVirtual", "whereLoopAddVirtualOne", "vtabBestIndex"],
    cur: 2,
    header: "src/where.c : whereLoopAddVirtual · v3.54.1",
    lines: [
      "p = allocateIndexInfo(pWInfo, pWC, mUnusable, pSrc, &mNoOmit);",
      "pNew->wsFlags = WHERE_VIRTUALTABLE;",
      "",
      "/* First call xBestIndex() with all constraints usable. */",
      "rc = whereLoopAddVirtualOne(",
      "        pBuilder, mPrereq, ALLBITS, 0, p, mNoOmit, &bIn, &bRetry);",
      "if( rc==SQLITE_OK && ((mBest = (pNew->prereq & ~mPrereq))!=0 || bIn) ){",
      "  /* 여러 조합으로 xBestIndex를 반복 호출해 후보 확보 */",
      "}",
    ],
    hl: [0, 1, 5],
    note: "btree가 Index 후보를 돌아보던 자리에서 vtab은 xBestIndex를 여러 번 불러본다",
  });
  s.addNotes("9주 whereLoopAddBtree와 나란히 두면 같은 골격. 여기가 ④ 계층의 vtab.c·where.c 협업.");
}

// ---------- S19 xBestIndex 호출 지점
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너", type: "T5", title: "⑤ vtabBestIndex — 기본값을 채우고 모듈에게 묻는다", n: 22, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["whereLoopAddVirtualOne", "vtabBestIndex", "pModule->xBestIndex"],
    cur: 2,
    header: "src/where.c : whereLoopAddVirtualOne 앞부분 · v3.54.1",
    lines: [
      "pIdxInfo->idxNum = 0;",
      "pIdxInfo->orderByConsumed = 0;",
      "pIdxInfo->estimatedCost = SQLITE_BIG_DBL / (double)2;",
      "pIdxInfo->estimatedRows = 25;",
      "pIdxInfo->idxFlags = 0;",
      "",
      "/* Invoke the virtual table xBestIndex() method */",
      "rc = vtabBestIndex(pParse, pSrc->pSTab, pIdxInfo);",
      "if( rc==SQLITE_CONSTRAINT ) ... /* 이 조합은 버린다 */",
    ],
    hl: [2, 3, 7],
    note: "기본 비용 = 무진장 비쌈 + 25행 — 모듈이 답하지 않으면 못 쓰는 계획 취급",
  });
  s.addNotes("rc = pVtab->pModule->xBestIndex(pVtab, p); 한 줄이 협상의 전부 (vtabBestIndex 1,677행).");
}

// ---------- S20 xBestIndex 협상 규약 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너", type: "T2", title: "➕ xBestIndex 협상 규약 — 받고, 답하고, 거절도 한다", n: 23, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.6, colW: [3.4, 4.6, 4.33], fs: 12.5, rowH: 0.6,
    head: ["방향", "항목", "의미"],
    rows: [
      ["받는다 (Input)", "aConstraint[] — WHERE 제약들", "column OP expr — op는 SQLITE_INDEX_CONSTRAINT_*"],
      ["받는다 (Input)", "aOrderBy[] — ORDER BY", "정렬 요구"],
      ["답한다 (Output)", "aConstraintUsage[].argvIndex", "이 제약 값을 xFilter 몇 번째 인자로"],
      ["답한다 (Output)", "estimatedCost · estimatedRows", "이 계획의 예상 비용·행 수"],
      ["답한다 (Output)", "orderByConsumed", "정렬도 모듈이 해주겠다는 약속"],
      ["거절 (반환값)", "SQLITE_CONSTRAINT", "이 조합은 불가능 — 플래너가 다른 조합 시도"],
      ["에러 (반환값)", "SQLITE_ERROR + zErrMsg", "쿼리 전체 실패 — 55장 시연 ⑤에서 실측"],
    ],
    hlRow: 6,
  });
  s.addText("여러 번 호출될 수 있다 — usable 플래그 조합을 바꿔가며 (18장)", { x: MAR, y: 6.7, w: 12.33, h: 0.28, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("➕ 협상 규약 전체를 한 표에. 55장에서 '거절' 에러를 직접 만들어본다.");
}

// ---------- S21 sqlite3_index_info 필드 표
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너", type: "T3", title: "sqlite3_index_info — 협상의 서류 양식", n: 24, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, colW: [4.5, 1.5, 3.6, 2.73], fs: 12, rowH: 0.485,
    head: ["필드", "구분", "내용", "추가 버전"],
    rows: [
      ["nConstraint / aConstraint[]", "입력", "WHERE 제약 (iColumn·op·usable)", "처음"],
      ["nOrderBy / aOrderBy[]", "입력", "ORDER BY (iColumn·desc)", "처음"],
      ["aConstraintUsage[]", "출력", "argvIndex · omit", "처음"],
      ["idxNum / idxStr", "출력", "계획 식별자 — xFilter에 그대로 전달", "처음"],
      ["orderByConsumed", "출력", "정렬 완료 약속", "처음"],
      ["estimatedCost", "출력", "예상 비용 (double)", "처음"],
      ["estimatedRows", "출력", "예상 행 수", "3.8.2"],
      ["idxFlags", "출력", "SQLITE_INDEX_SCAN_* 플래그", "3.9.0"],
      ["colUsed", "입력", "사용할 컬럼 비트마스크", "3.10.0"],
    ],
    hlRow: 2,
  });
  s.addText("sqlite3.h 7,885행 실측 · 버전별 추가 필드가 구조체 끝에 붙는 이유 — 호환성", { x: MAR, y: 6.7, w: 12.33, h: 0.28, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("iVersion과 같은 원리: 뒤에만 붙이면 앞 필드 오프셋이 안 변한다.");
}

// ---------- S22 EstimatedCost / EstimatedRows
{
  const s = p.addSlide();
  frame(p, s, { block: "플래너", type: "T2", title: "모듈이 돌려주는 답 — estimatedCost / estimatedRows", n: 25, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "cost N = 선형 스캔 N행 값", desc: "cost log(N) = 유니크 인덱스 이진탐색 값 — sqlite3.h 주석의 저울 (7,846행)" },
    { lead: "series의 실제 답", desc: "start·stop 둘 다 있으면 cost 2(step까지 있으면 1)·1,000행 / 한쪽 없으면 2,147,483,647행 — '가격을 폭랍게'" },
    { lead: "플래너는 이 숫자로 경쟁", desc: "일반 테이블 인덱스 후보와 같은 WhereLoop 표에 들어가 정렬된다 (9주)" },
  ], { rowH: 1.15 });
  band(p, s, "모듈이 거짓 보고하면? — 틀린 계획일 뿐 결과는 옳다. 계약은 성능이지 정확성이 아니다", { y: 5.55 });
  s.addNotes("seriesBestIndex의 cost 2/1 실측은 28~29장. '정확성은 코어가 검사'가 다음 무대.");
}

// ---------- S23 OP_V* opcode 지도
{
  const s = p.addSlide();
  frame(p, s, { block: "실행 · VDBE", type: "T4", title: "OP_V* opcode 지도 — 7주 명령어의 vtab판", n: 26, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, colW: [2.6, 2.7, 3.9, 3.13], fs: 12.5, rowH: 0.52,
    head: ["OP_V*", "7주 대응", "부르는 모듈 메서드", "하는 일"],
    rows: [
      ["OP_VOpen", "OP_OpenRead", "xOpen", "커서 열기 — vdbe.c 8,534행"],
      ["OP_VFilter", "OP_SeekRowid", "xFilter → xEof", "제약 값 전달·첫 행으로"],
      ["OP_VColumn", "OP_Column", "xColumn", "컬럼 값을 레지스터로"],
      ["OP_VNext", "OP_Next", "xNext → xEof", "전진 — 데이터 있으면 P2 점프"],
      ["OP_VUpdate", "OP_Insert 등", "xUpdate", "쓰기 전용 (series는 미사용)"],
    ],
    hlRow: 1,
  });
  s.addText("전부 \"pModule = pVtab->pModule; rc = pModule->x???()\" 같은 2줄 — vdbe.c 실측 발췽", { x: MAR, y: 4.9, w: 12.33, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  codePanel(p, s, {
    y: 5.6, h: 1.3, size: 12,
    header: "src/vdbe.c : OP_VOpen · v3.54.1",
    lines: [
      "pModule = pVtab->pModule;",
      "rc = pModule->xOpen(pVtab, &pVCur);        /* OP_VOpen */",
      "rc = pModule->xFilter(pVCur, iQuery, pOp->p4.z, nArg, apArg);  /* OP_VFilter */",
    ],
    hl: [1, 2],
  });
  s.addNotes("opcode 5종과 7주 대응. 발죽 3줄 전부 실측 — 다음 장(24장)은 이 명령어들의 실제 나열.");
}

// ---------- S24 7주 실행 흐름과 나란히 (기준 그림 치환판)
{
  const s = p.addSlide();
  frame(p, s, { block: "실행 · VDBE", type: "T4", title: "나란히 보기 — 같은 파이프라인, opcode만 치환", n: 27, total: T, weekLabel: WK });
  s.addText("7주 — 일반 테이블 (SELECT b FROM t WHERE a=2)", { x: MAR, y: 1.7, w: 12.33, h: 0.32, fontFace: F, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
  const wk7 = [["OpenRead", "btree cursor"], ["SeekRowid", "moveto"], ["Column", "payload"], ["Next", "next"], ["Halt", ""]];
  wk7.forEach((op, i) => {
    const x = MAR + i * 2.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.12, w: 2.32, h: 0.85, rectRadius: 0.07, fill: { color: "E0731D" }, shadow: shadow() });
    s.addText([
      { text: op[0], options: { fontFace: MONO, fontSize: 12.5, bold: true, color: "FFFFFF", breakLine: !!op[1] } },
      { text: op[1], options: { fontFace: MONO, fontSize: 9.5, color: "FCE9D8" } },
    ], { x, y: 2.12, w: 2.32, h: 0.85, align: "center", valign: "middle", margin: 0 });
    if (i < 4) arrow(p, s, x + 2.33, 2.54, x + 2.5, 2.54, { width: 1.5 });
  });
  s.addText("오늘 — 가상 테이블 (SELECT value FROM generate_series(1,10,3))  · EXPLAIN 실측", { x: MAR, y: 3.35, w: 12.33, h: 0.32, fontFace: F, fontSize: 13.5, bold: true, color: VT.deep, margin: 0 });
  const wk13 = [["VOpen", "xOpen"], ["VFilter", "xFilter+xEof"], ["VColumn", "xColumn"], ["ResultRow", ""], ["VNext", "xNext→xEof"]];
  wk13.forEach((op, i) => {
    const x = MAR + i * 2.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.77, w: 2.32, h: 0.85, rectRadius: 0.07, fill: { color: i === 4 ? VT.deep : VT.green }, shadow: shadow() });
    s.addText([
      { text: op[0], options: { fontFace: MONO, fontSize: 12.5, bold: true, color: "FFFFFF", breakLine: !!op[1] } },
      { text: op[1], options: { fontFace: MONO, fontSize: 9.5, color: "E2F5E9" } },
    ], { x, y: 3.77, w: 2.32, h: 0.85, align: "center", valign: "middle", margin: 0 });
    if (i < 4) arrow(p, s, x + 2.33, 4.19, x + 2.5, 4.19, { width: 1.5 });
  });
  card(p, s, { x: MAR, y: 4.95, w: 6.0, h: 1.25, fill: C.tint, title: "같은 것", body: "Init→루프→Halt 구조, 레지스터, ResultRow — 파이프라인 동일", tY: 5.15, ts: 14 });
  card(p, s, { x: 6.8, y: 4.95, w: 6.03, h: 1.25, fill: C.accentSoft, title: "다른 것", body: "제약 값이 Integer로 레지스터에 실리고 VFilter가 묶어 전달", tY: 5.15, ts: 14 });
  band(p, s, "7주 그림의 색만 바꾼 치환판 — 기준 그림", { y: 6.4 });
  s.addNotes("EXPLAIN 실측(10~11행)을 그대로 도식화. 아래 실행 흐름이 54장 시연 ①.");
}

// ---------- D3 섹션: series.c 완독 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "series.c 완독", bridge: "경로를 확인했다", q: "가장 작은 완전한 구현은 어떻게 생겼나?", n: 28, total: T, weekLabel: WK });
}

// ---------- S25 series.c 소개
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T2", title: "ext/misc/series.c — 오늘의 주교재", n: 29, total: T, weekLabel: WK });
  s.addText("955", { x: MAR, y: 1.75, w: 5.6, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: VT.green, margin: 0 });
  s.addText("줄 — wc -l 실측 (주석 포함)", { x: MAR + 0.05, y: 3.1, w: 5.6, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  s.addText("계획서 가정 \"300줄 이내\" → 실측 955줄로 교정 — 그래도 모듈 사상 가장 작은 축", { x: MAR + 0.05, y: 3.5, w: 5.6, h: 0.5, fontFace: F, fontSize: 11, color: C.primMid, margin: 0 });
  rows3(p, s, [
    { lead: "왜 이 파일인가", desc: "module 전체를 한 앉음에 읽을 수 있다 — BestIndex·Filter·Next·Column 전부 눈에 보인다" },
    { lead: "비교: FTS5", desc: "fts5_main.c 3,904 + fts5_index.c 9,590줄 — series의 16배, 개념만 짚는 이유" },
  ], { x: 6.55, y: 1.8, w: 6.3, rowH: 1.35 });
  band(p, s, "정독 과제(64장): 이 파일에 직접 주석 달아오기 — 14주 커밋 읽기 전 훈련", { y: 5.0 });
  s.addNotes("955줄 실측. 계획의 300줄 가정 교정 표기. FTS5 규모 실측과 대비.");
}

// ---------- S26 series_vtab / series_cursor
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "series_cursor — module의 반쪽을 물린 구현체", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.5, size: 12.5,
    header: "ext/misc/series.c : series_cursor · v3.54.1",
    lines: [
      "struct series_cursor {",
      "  sqlite3_vtab_cursor base;  /* Base class - must be first */",
      "  sqlite3_int64 iOBase;      /* Original starting value (\"start\") */",
      "  sqlite3_int64 iOTerm;      /* Original terminal value (\"stop\") */",
      "  sqlite3_int64 iOStep;      /* Original step value */",
      "  sqlite3_int64 iBase;       /* Starting value to actually use */",
      "  sqlite3_int64 iTerm;       /* Terminal value to actually use */",
      "  sqlite3_uint64 iStep;      /* The step size */",
      "  sqlite3_int64 iValue;      /* Current value */",
      "  u8 bDesc;                  /* iStep is really negative */",
      "  u8 bDone;                  /* True if stepped past last element */",
      "};",
    ],
    hl: [1, 8, 10],
    note: "base가 first member — 10장의 반쪽 구조체 관례 그대로 (series.c 167행 실측)",
  });
  card(p, s, { x: MAR, y: 4.75, w: 6.0, h: 1.3, fill: C.tint2, title: "커서의 전부", body: "현재 값 하나(iValue)와 끝 플래그(bDone) — 페이지도 버퍼도 없다", tY: 4.95, ts: 14 });
  card(p, s, { x: 6.8, y: 4.75, w: 6.03, h: 1.3, fill: C.tint2, title: "iO* vs i*", body: "원래 인자값과 실제 사용값이 다를 수 있다 — value>=4 AND value<=7 조인 경우 (주석 실측)", tY: 4.95, ts: 14 });
  s.addNotes("bDone=xEof의 재료, iValue=xColumn·xRowid의 재료 — 다음 슬라이드들과 낱낱이 대응.");
}

// ---------- S27 seriesConnect 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "seriesConnect — 스키마 선언 발죽", n: 31, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.35, size: 12.5,
    header: "ext/misc/series.c : seriesConnect · v3.54.1",
    lines: [
      "static int seriesConnect(",
      "  sqlite3 *db, void *pUnused,",
      "  int argcUnused, const char *const*argvUnused,",
      "  sqlite3_vtab **ppVtab, char **pzErrUnused",
      "){",
      "  rc = sqlite3_declare_vtab(db,",
      "     \"CREATE TABLE x(value,start hidden,stop hidden,step hidden)\");",
      "  if( rc==SQLITE_OK ){",
      "    pNew = *ppVtab = sqlite3_malloc64( sizeof(*pNew) );",
      "    memset(pNew, 0, sizeof(*pNew));",
      "    sqlite3_vtab_config(db, SQLITE_VTAB_INNOCUOUS);",
      "  }",
      "  return rc;",
      "}",
    ],
    hl: [6],
    note: "컬럼 4개 — value(start=1, stop=2, step=3) + rowid(-1), 뒤 3개는 HIDDEN 매개변수",
  });
  card(p, s, { x: MAR, y: 4.7, w: 12.33, h: 0.95, fill: C.tint, title: "16장 규약의 실물 — CREATE TABLE 문 한 줄이 스키마 계약 전부", tY: 4.95, ts: 15 });
  s.addNotes("컬럼 번호 매크로 SERIES_COLUMN_VALUE 0 ... STEP 3 (229~233행). hidden이 40장·34장의 열쇠.");
}

// ---------- S28 seriesBestIndex ①
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "seriesBestIndex ① — 제약 골라내기 발죽", n: 32, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.9, size: 12.5,
    header: "ext/misc/series.c : seriesBestIndex · v3.54.1",
    lines: [
      "pConstraint = pIdxInfo->aConstraint;",
      "for(i=0; i<pIdxInfo->nConstraint; i++, pConstraint++){",
      "  int op = pConstraint->op;",
      "  ...",
      "  iCol = pConstraint->iColumn - SERIES_COLUMN_START;",
      "  iMask = 1 << iCol;",
      "  if( pConstraint->usable==0 ){",
      "    unusableMask |=  iMask;",
      "    continue;",
      "  }else if( op==SQLITE_INDEX_CONSTRAINT_EQ ){",
      "    idxNum |= iMask;",
      "    aIdx[iCol] = i;",
      "  }",
      "}",
    ],
    hl: [0, 5, 10, 11],
    note: "iColumn이 start(1)·stop(2)·step(3)이고 op가 EQ면 idxNum 비트에 기록 — 21장 입력 표의 소비 코드",
  });
  band(p, s, "value 컬럼 제약(0x80~0x2000)도 같은 루프에서 골라낸다 — 다음 장에서 응답", { y: 5.0 });
  s.addNotes("730행 함수 시작. aIdx[7]에 제약 인덱스를 모은 뒤 다음 장에서 argvIndex로 바꾼다.");
}

// ---------- S29 seriesBestIndex ② ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "➕ seriesBestIndex ② — argvIndex 지정과 기본 비용", n: 33, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.9, size: 12.5,
    header: "ext/misc/series.c : seriesBestIndex 이어서 · v3.54.1",
    lines: [
      "for(i=0; i<7; i++){",
      "  if( (j = aIdx[i])>=0 ){",
      "    pIdxInfo->aConstraintUsage[j].argvIndex = ++nArg;",
      "    pIdxInfo->aConstraintUsage[j].omit = 1;",
      "  }",
      "}",
      "if( !bStartSeen ){",
      "  pVTab->zErrMsg = sqlite3_mprintf(",
      "      \"first argument to \\\"generate_series()\\\" missing or unusable\");",
      "  return SQLITE_ERROR;",
      "}",
      "if( (idxNum & 0x03)==0x03 ){",
      "  pIdxInfo->estimatedCost = (double)(2 - ((idxNum&4)!=0));",
      "  pIdxInfo->estimatedRows = 1000;",
      "}else{ pIdxInfo->estimatedRows = 2147483647; }",
    ],
    hl: [2, 11, 12],
    note: "argvIndex는 받은 순서(1,2,3...) — start·stop·step이면 cost 2, step까지 3개면 cost 1",
  });
  band(p, s, "첫 인자(start) 없으면 협상 자체를 에러로 끝낸다 — 55장 시연 ⑤의 그 에러", { y: 5.0 });
  s.addNotes("omit=1: 모듈이 다 처리했으니 코어는 재검사 안 해도 됨(힌트). 실측 에러 메시지 그대로.");
}

// ---------- S30 seriesFilter
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "seriesFilter — 협상 결과로 커서 초기화 발죽", n: 34, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.9, size: 12.5,
    header: "ext/misc/series.c : seriesFilter · v3.54.1",
    lines: [
      "static int seriesFilter(",
      "  sqlite3_vtab_cursor *pVtabCursor,",
      "  int idxNum, const char *idxStrUnused,",
      "  int argc, sqlite3_value **argv",
      "){",
      "  ...",
      "  if( idxNum & 0x01 ){",
      "    pCur->iOBase = sqlite3_value_int64(argv[iArg++]);",
      "  }else{ pCur->iOBase = 0; }",
      "  if( idxNum & 0x02 ){",
      "    pCur->iOTerm = sqlite3_value_int64(argv[iArg++]);",
      "  }else{ pCur->iOTerm = 0xffffffff; }",
      "  if( idxNum & 0x04 ){",
      "    pCur->iOStep = sqlite3_value_int64(argv[iArg++]);",
      "    if( pCur->iOStep==0 ) pCur->iOStep = 1;",
      "  }else{ pCur->iOStep = 1; }",
    ],
    hl: [6, 7, 9, 10, 12],
    note: "idxNum 비트 → argv 순서 — 협상(29장)에서 정한 약속의 수신 코드",
  });
  band(p, s, "비트가 켜져 있을 때만 argv에서 값을 꺼낸다 — 인자 순서가 계획에 묶여 있다", { y: 5.0 });
  s.addNotes("0xffffffff는 CLANG 하위호환 기본 stop. iArg++ 순서가 start→stop→step임을 눈으로.");
}

// ---------- S31 seriesNext / seriesEof
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "seriesNext / seriesEof — 값 하나 전진과 끝 판정", n: 35, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.85, size: 12.5,
    header: "ext/misc/series.c : seriesNext · seriesEof · v3.54.1",
    lines: [
      "static int seriesNext(sqlite3_vtab_cursor *cur){",
      "  series_cursor *pCur = (series_cursor*)cur;",
      "  if( pCur->iValue==pCur->iTerm ){",
      "    pCur->bDone = 1;",
      "  }else if( pCur->bDesc ){",
      "    pCur->iValue = sub64(pCur->iValue, pCur->iStep);",
      "  }else{",
      "    pCur->iValue = add64(pCur->iValue, pCur->iStep);",
      "  }",
      "  return SQLITE_OK;",
      "}",
      "static int seriesEof(sqlite3_vtab_cursor *cur){",
      "  return ((series_cursor*)cur)->bDone;",
      "}",
    ],
    hl: [2, 3, 12],
    note: "EOF는 '한 발 더 가서 bDone 세팅' — OP_VNext가 xNext→xEof 순서로 부르는 이유 (23장)",
  });
  band(p, s, "add64/sub64 — 부호 없는 64비트 연산으로 iStep=+2^63 같은 극단값까지 (185~203행)", { y: 5.55 });
  s.addNotes("7주 OP_Next의 '마지막 행에서 한 번 더' 관행과 같은 맥락.");
}

// ---------- S32 seriesColumn / seriesRowid
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · series.c", type: "T3", title: "seriesColumn / seriesRowid — 값 반환 발죽", n: 36, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.35, size: 12.5,
    header: "ext/misc/series.c : seriesColumn · seriesRowid · v3.54.1",
    lines: [
      "static int seriesColumn(",
      "  sqlite3_vtab_cursor *cur, sqlite3_context *ctx, int i",
      "){",
      "  series_cursor *pCur = (series_cursor*)cur;",
      "  sqlite3_int64 x = 0;",
      "  switch( i ){",
      "    case SERIES_COLUMN_START:  x = pCur->iOBase;  break;",
      "    case SERIES_COLUMN_STOP:   x = pCur->iOTerm;  break;",
      "    case SERIES_COLUMN_STEP:   x = pCur->iOStep;  break;",
      "    default:                   x = pCur->iValue;  break;",
      "  }",
      "  sqlite3_result_int64(ctx, x);",
      "  return SQLITE_OK;",
      "}",
    ],
    hl: [6, 9, 11],
    note: "ctx는 sqlite3_result_* 출력용 — 8주 사용자 함수와 같은 통로로 VDBE 레지스터에 적는다",
  });
  card(p, s, { x: MAR, y: 4.55, w: 6.0, h: 1.3, fill: C.tint2, title: "seriesRowid", body: "*pRowid = pCur->iValue — rowid=value (327행 3줄)", tY: 4.75, ts: 14 });
  card(p, s, { x: 6.8, y: 4.55, w: 6.03, h: 1.3, fill: C.tint2, title: "8주 회상", body: "sqlite3_context 재등장 — 확장점끼리 부품을 공유한다", tY: 4.75, ts: 14 });
  s.addNotes("OP_VColumn의 sContext.pOut=pDest와 정확히 맞물림.");
}

// ---------- S33 generate_series(1,10,3) 결과 표
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · 실행", type: "T2", title: "generate_series(1,10,3) — 무엇이 반환되는가", n: 37, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.95, size: 14,
    lines: [
      "$ build/sqlite3 :memory: \\",
      "    \"SELECT value FROM generate_series(1,10,3);\"",
      "1",
      "4",
      "7",
      "10",
    ],
  });
  card(p, s, { x: MAR, y: 4.0, w: 6.0, h: 1.75, fill: C.tint, title: "1, 4, 7, 10", body: "iBase=1 → +3씩 → iTerm=10에서 bDone\n0행째 1 ... 3행째 10 — 딱 4행", tY: 4.2, ts: 15 });
  card(p, s, { x: 6.8, y: 4.0, w: 6.03, h: 1.75, fill: C.tint2, title: "저장된 행이 아니다", body: "어떤 페이지 읽기도 없다 —\nVFilter 1회 + VNext 3회 + VColumn 4회로 계산", tY: 4.2, ts: 15 });
  band(p, s, "셸 출력 실측 — 10주 test.db 대신 오늘은 :memory:와 순수 계산", { y: 6.0 });
  s.addNotes("실출력. 행 4개 = ceil((10-1+3)/3) 계산과 일치함을 구두로.");
}

// ---------- S34 eponymous 가상 테이블 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "주교재 · 개념", type: "T2", title: "➕ eponymous 가상 테이블 — 테이블 없이 함수처럼", n: 38, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.72, colW: [4.1, 4.5, 3.73], fs: 12, rowH: 0.56,
    head: ["구분", "일반 vtab", "eponymous"],
    rows: [
      ["만들기", "CREATE VIRTUAL TABLE 필요", "모듈 등록만으로 즉시 사용"],
      ["예", "USING fts5 로 만든 테이블", "generate_series · json_each"],
      ["xCreate", "별도 구현 (shadow 생성)", "0 또는 xConnect와 동일"],
      ["이름", "사용자가 지정", "모듈 이름 자체"],
    ],
    hlRow: 3,
  });
  card(p, s, { x: MAR, y: 4.55, w: 12.33, h: 1.25, fill: C.accentSoft, title: "판정 규칙 (vtab.c 1,261행 실측)", body: "xCreate==0 이거나 xCreate==xConnect 이면 eponymous — sqlite3VtabEponymousTableInit이 Table 객체를 자동으로 만든다", tY: 4.78, ts: 15, bs: 12.5 });
  band(p, s, "FROM 절의 함수 = 테이블 값 함수 — 모듈 하나가 곧 테이블 하나", { y: 6.05 });
  s.addNotes("seriesModule의 xCreate=0이 근거. 51장 json_each 재발견과 연결.");
}

// ---------- D4 섹션: xBestIndex 협상의 세부 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: "xBestIndex 협상의 세부", bridge: "완성품을 읽었다", q: "제약을 받을지 비용을 어떻게 주고받나?", n: 39, total: T, weekLabel: WK });
}

// ---------- S35 aConstraintUsage.argvIndex
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 실습", type: "T3", title: "aConstraintUsage.argvIndex — \"몇 번째 인자로 줄까\"", n: 40, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.72, colW: [4.7, 2.4, 2.6, 2.63], fs: 12, rowH: 0.52,
    head: ["WHERE 제약 (series)", "aConstraint#", "argvIndex", "xFilter의 argv"],
    rows: [
      ["start = 1", "0", "1", "argv[0]=1"],
      ["stop = 10", "1", "2", "argv[1]=10"],
      ["step = 3", "2", "3", "argv[2]=3"],
      ["(value >= 4)", "…", "…", "value 계열은 뒤에"],
    ],
    hlRow: 3,
  });
  card(p, s, { x: MAR, y: 4.35, w: 6.0, h: 1.6, fill: C.tint, title: "순서가 곧 계약", body: "argvIndex는 모듈이 정한다 —\n받는 쪽(xFilter)과 주는 쪽(VFilter)이\n이 번호표로 만난다", tY: 4.55, ts: 14 });
  card(p, s, { x: 6.8, y: 4.35, w: 6.03, h: 1.6, fill: C.tint2, title: "omit=1이면", body: "코어는 그 제약을 바이트코드로\n재검사하지 않는다(힌트) —\n결과가 틀리면 모듔 책임", tY: 4.55, ts: 14 });
  band(p, s, "SQL의 WHERE 순서와 무관 — 모듈이 정한 번호표 순서로 전달된다", { y: 6.15 });
  s.addNotes("29장 argvIndex=++nArg와 30장 argv[iArg++]이 번호표 양쪽 끝.");
}

// ---------- S36 orderByConsumed
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 실습", type: "T2", title: "orderByConsumed — \"정렬도 내가 한다\"", n: 41, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.3, size: 12.5,
    lines: [
      "$ build/sqlite3 :memory: \"EXPLAIN QUERY PLAN \\",
      "    SELECT value FROM generate_series(1,4) ORDER BY value DESC;\"",
      "QUERY PLAN",
      "`--SCAN generate_series VIRTUAL TABLE INDEX 0xb:",
      "$ build/sqlite3 :memory: \"SELECT value FROM generate_series(1,4)",
      "    ORDER BY value DESC;\"",
      "4 / 3 / 2 / 1   ← Sorter 없이 역방향 출력",
    ],
    hl: [],
  });
  card(p, s, { x: MAR, y: 4.3, w: 6.0, h: 1.6, fill: C.tint, title: "series의 답", body: "ORDER BY value(첫 컬럼)면\n0x08(desc)/0x10(asc) 비트 +\norderByConsumed=1 (878~885행)", tY: 4.5, ts: 14 });
  card(p, s, { x: 6.8, y: 4.3, w: 6.03, h: 1.6, fill: C.tint2, title: "계획에 보인다", body: "EQP에 Sorter 단계가 없다 —\n모듈이 약속을 이행했음", tY: 4.5, ts: 14 });
  band(p, s, "정렬도 협상 항목 중 하나 — iStep<0이면 bDesc로 역방향 순회 (26장 iOStep)", { y: 6.1 });
  s.addNotes("0xb = 0x08|0x03 실측. omit·orderByConsumed 모두 '믿어주는' 힌트 계약.");
}

// ---------- S37 미사용 제약의 운명
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 실습", type: "T2", title: "받지 않은 제약은 — where.c가 별도 필터를 만든다", n: 42, total: T, weekLabel: WK });
  gbox(s, { x: MAR, y: 2.05, w: 3.6, h: 0.95, txt: "WHERE 절", sub: "모든 제약", fill: C.tint });
  arrow(p, s, 4.15, 2.52, 4.7, 2.52, { width: 2.25 });
  gbox(s, { x: 4.75, y: 1.7, w: 3.9, h: 0.75, txt: "xBestIndex가 받은 것", sub: "→ xFilter 인자", fill: VT.green, tc: "FFFFFF", fs: 11.5 });
  gbox(s, { x: 4.75, y: 2.6, w: 3.9, h: 0.75, txt: "안 받은 것", sub: "→ VDBE 필터 명령", fill: C.accentSoft, fs: 11.5 });
  arrow(p, s, 8.7, 1.97, 9.25, 1.97, { width: 1.75 });
  arrow(p, s, 8.7, 2.87, 9.25, 2.87, { width: 1.75 });
  gbox(s, { x: 9.3, y: 1.7, w: 3.5, h: 0.75, txt: "xFilter", sub: "모듈이 좁힌 범위", fill: VT.deep, tc: "FFFFFF", fs: 11.5 });
  gbox(s, { x: 9.3, y: 2.6, w: 3.5, h: 0.75, txt: "IfPos / Le 등", sub: "코어가 행마다 검사", fill: "C99A0A", tc: "241D04", fs: 11.5 });
  rows3(p, s, [
    { lead: "omit=false가 기본", desc: "안전 우선 — 모듈이 처리했어도 코어가 다시 검사하는 비용을 감수 (주석 실측: \"always be checked separately in byte code\")" },
    { lead: "정확성은 코어가 지킨다", desc: "모듈의 협상 답은 성능 힌트 — 결과 정확성의 최종 방어선은 바이트코드 필터" },
  ], { y: 3.7, rowH: 1.05 });
  band(p, s, "협상 = 비용 최적화, 필터 = 정확성 보증 — 역할 분리가 계약의 핵심", { y: 6.15 });
  s.addNotes("sqlite3.h 7,827~7,835행 주석 인용. 38장 그림의 왼쪽·오른쪽 분기.");
}

// ---------- S38 협상 결과→명령어 영향 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 실습", type: "T4", title: "제약 사용 여부에 따라 VFilter 조합이 달라진다 — 실측 2계획", n: 43, total: T, weekLabel: WK });
  s.addText("A — WHERE value>=4 AND value<=7 : 모듈이 받음", { x: MAR, y: 1.7, w: 12.33, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: VT.deep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 2.06, w: 12.33, h: 1.5, rectRadius: 0.07, fill: { color: VT.pale } });
  const opsA = ["Integer 1·10·3·4·7", "Integer 4359  r1", "VFilter (idxNum 0x1107)", "VColumn", "VNext"];
  opsA.forEach((t, i) => {
    const x = 0.75 + i * 2.42;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.32, w: 2.28, h: 0.95, rectRadius: 0.06, fill: { color: i === 2 ? VT.green : C.bg }, line: { color: VT.mid, width: 1 } });
    s.addText(t, { x, y: 2.32, w: 2.28, h: 0.95, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, bold: i === 2, color: i === 2 ? "FFFFFF" : C.primDeep, margin: 0 });
    if (i < 4) arrow(p, s, x + 2.29, 2.79, x + 2.41, 2.79, { width: 1.5 });
  });
  s.addText("검사 코드 없음 — 행이 곧 결과", { x: MAR, y: 3.62, w: 12.33, h: 0.28, fontFace: F, fontSize: 11, color: VT.deep, margin: 0 });
  s.addText("B — WHERE value%2=0 : 모듈이 못 받는 연산자", { x: MAR, y: 4.15, w: 12.33, h: 0.3, fontFace: F, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 4.51, w: 12.33, h: 1.5, rectRadius: 0.07, fill: { color: C.accentSoft } });
  const opsB = ["Integer 0·4294967295·1", "VFilter (idxNum 0x1)", "VColumn", "IfPos/And… value%2=0", "ResultRow"];
  opsB.forEach((t, i) => {
    const x = 0.75 + i * 2.42;
    const isCk = i === 3;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.77, w: 2.28, h: 0.95, rectRadius: 0.06, fill: { color: isCk ? C.accent : C.bg }, line: { color: C.accent, width: 1 } });
    s.addText(t, { x, y: 4.77, w: 2.28, h: 0.95, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, bold: isCk, color: isCk ? "FFFFFF" : C.primDeep, margin: 0 });
    if (i < 4) arrow(p, s, x + 2.29, 5.24, x + 2.41, 5.24, { width: 1.5 });
  });
  s.addText("코어의 필터가 행마다 검사", { x: MAR, y: 6.07, w: 12.33, h: 0.28, fontFace: F, fontSize: 11, color: C.accentText, margin: 0 });
  band(p, s, "같은 테이블, 같은 opcode — 협상 결과만으로 명령어 구성이 갈린다", { y: 6.42 });
  s.addNotes("A는 54장 실측 그대로(0x1107). B는 개념 도식(%는 aConstraint에 못 옴). 기준 그림.");
}

// ---------- S39 협상 시뮬레이션
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 실습", type: "T2", title: "협상 시뮬레이션 — generate_series(2,8) WHERE stop<=8", n: 44, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.72, colW: [4.6, 2.3, 2.7, 2.73], fs: 12, rowH: 0.54,
    head: ["제약", "iColumn", "모듈의 선택", "결과"],
    rows: [
      ["start = 2 (함수 인자)", "1", "받음 — argvIndex=1", "idxNum |= 0x01"],
      ["stop = 8 (함수 인자)", "2", "받음 — argvIndex=2", "idxNum |= 0x02"],
      ["stop <= 8 (WHERE)", "2", "LE는 안 받음(EQ만)", "코어가 재검사"],
    ],
    hlRow: 2,
  });
  term(p, s, {
    y: 4.15, h: 1.35, size: 12.5,
    lines: [
      "$ build/sqlite3 :memory: \"EXPLAIN QUERY PLAN \\",
      "    SELECT * FROM generate_series(2,8) WHERE stop<=8;\"",
      "QUERY PLAN",
      "`--SCAN generate_series VIRTUAL TABLE INDEX 0x3:",
    ],
  });
  band(p, s, "실측 0x3 = start|stop — 함수 인자만 협상에 들어왔다 (hidden → 인자, 40장)", { y: 5.85 });
  s.addNotes("실측 EQP. LE 제약은 value 계열이 아니면 series가 안 받고 코어 필터로.");
}

// ---------- S40 HIDDEN 컬럼 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 실습", type: "T2", title: "➕ HIDDEN 컬럼 — 매개변수 전용 컬럼", n: 45, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 0.98, size: 12.5,
    header: "ext/misc/series.c : seriesConnect · v3.54.1",
    lines: [
      "\"CREATE TABLE x(value,start hidden,stop hidden,step hidden)\"",
    ],
    hl: [0],
    note: "SELECT * 에도 안 나오고, WHERE start=2 처럼만 쓰인다",
  });
  tbl(p, s, {
    y: 3.25, colW: [5.2, 3.6, 3.53], fs: 12, rowH: 0.56,
    head: ["표기", "쿼리에서의 모습", "역할"],
    rows: [
      ["generate_series(1,10,3)", "FROM 절 함수", "start=1, stop=10, step=3 제약으로 변환"],
      ["WHERE start=2", "일반 WHERE 제약", "xBestIndex의 EQ 제약과 같은 것"],
      ["SELECT start FROM …", "물론 읽을 수도", "seriesColumn이 iOBase 반환 (27장 규약)"],
    ],
    hlRow: 0,
  });
  band(p, s, "테이블 값 함수의 비결 — 인자가 WHERE 제약으로 흘러 협상에 들어간다", { y: 5.6 });
  s.addNotes("문법-의존적 트릭이 아니라 협상-의존적 설계. vtab.c 660행대 HIDDEN 파싱도 참고.");
}

// ---------- S41 계약 요약
{
  const s = p.addSlide();
  frame(p, s, { block: "협상 · 정리", type: "T2", title: "플러그인이 지켜야 할 약속 — 계약 요약", n: 46, total: T, weekLabel: WK });
  const items = [
    ["스키마", "xConnect/xCreate가 CREATE TABLE 문으로 선언"],
    ["협상", "xBestIndex는 받은 argvIndex 순서를 xFilter가 그대로 소비"],
    ["커서", "base 멤버가 첫 번째 — xEof/xColumn은 언제든 호출 가능"],
    ["정확성", "omit·orderByConsumed은 힌트 — 어기면 결과 오류는 모듈 책임"],
    ["에러", "zErrMsg에 적고 SQLITE_ERROR — 코어가 사용자에게 전달"],
  ];
  items.forEach((it, i) => {
    const y = 1.75 + i * 0.92;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.8, rectRadius: 0.07, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(it[0], { x: MAR + 0.3, y, w: 1.7, h: 0.8, valign: "middle", fontFace: F, fontSize: 15, bold: true, color: VT.deep, margin: 0 });
    s.addText(it[1], { x: MAR + 2.15, y, w: 9.9, h: 0.8, valign: "middle", fontFace: F, fontSize: 13.5, color: C.text, margin: 0 });
  });
  band(p, s, "전부 sqlite3.h 주석에 적혀 있다 — 계약 문서로서의 헤더 (2주)", { y: 6.5 });
  s.addNotes("60장 회수 질문(코어는 series가 함수인지 모른다)의 재료.");
}

// ---------- D5 섹션: 생태계 — FTS5·JSON (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: '생태계 — FTS5·JSON', bridge: '협상까지 마스터했다', q: '이 패턴이 실무에서 어디 쓰이나?', n: 47, total: T, weekLabel: WK });
}

// ---------- S42 FTS5 개관
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "FTS5 개관 — 가상 테이블 + 역색인", n: 48, total: T, weekLabel: WK });
  gbox(s, { x: MAR, y: 2.0, w: 3.3, h: 0.8, txt: "INSERT 'hello world'", sub: "사용자 SQL", fill: C.tint, fs: 12 });
  arrow(p, s, 3.85, 2.4, 4.45, 2.4, { width: 2.25 });
  gbox(s, { x: 4.5, y: 1.78, w: 3.6, h: 1.25, txt: "fts5 vtab", sub: "xUpdate → tokenize →\nshadow 테이블 INSERT", fill: VT.green, tc: "FFFFFF", fs: 12.5 });
  arrow(p, s, 8.15, 2.4, 8.75, 2.4, { width: 2.25 });
  gbox(s, { x: 8.8, y: 1.78, w: 4.0, h: 1.25, txt: "ft_data (역색인)", sub: "단어 → rowid 목록", fill: VT.deep, tc: "FFFFFF", fs: 12.5 });
  gbox(s, { x: 4.5, y: 3.6, w: 3.6, h: 1.1, txt: "MATCH 'hello'", sub: "xBestIndex 제약으로 전달", fill: C.accentSoft, fs: 12 });
  arrow(p, s, 8.15, 4.15, 8.75, 4.15, { width: 2.25 });
  gbox(s, { x: 8.8, y: 3.6, w: 4.0, h: 1.1, txt: "역색인 조회", sub: "rowid 집합 → xFilter/xNext", fill: VT.deep, tc: "FFFFFF", fs: 12 });
  s.addText("등록 실측: ext/fts5/fts5_main.c 3,818행 — sqlite3_create_module_v2(db, \"fts5\", &fts5Mod, …)", { x: MAR, y: 5.05, w: 12.33, h: 0.3, fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  band(p, s, "우리 빌드엔 없다(실측: no such module: fts5) — 소스만으로 개념 세계를 본다", { y: 5.75 });
  s.addNotes("series에서 배운 구조가 그대로: vtab+shadow+MATCH 제약. 빌드 미포함 실측 명시.");
}

// ---------- S43 FTS5 구성 표
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "FTS5 구성 — shadow table 4종", n: 49, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.72, colW: [3.3, 5.2, 3.83], fs: 12.5, rowH: 0.6,
    head: ["테이블", "내용", " 근거 (실측)"],
    rows: [
      ["ft_data", "역색인 B-Tree — 단어→rowid", "fts5_index.c"],
      ["ft_content", "원문 행 (content= 옵션으로 생략 가능)", "fts5_storage.c azStmt"],
      ["ft_docsize", "행별 토큰 수 — snippet·rank용", "fts5_storage.c azStmt"],
      ["ft_config", "토크나이저 등 설정 key/value", "fts5_storage.c azStmt"],
    ],
    hlRow: 0,
  });
  codePanel(p, s, {
    y: 5.1, h: 1.15, size: 12,
    header: "ext/fts5/fts5_storage.c : azStmt[] · v3.54.1",
    lines: [
      "\"INSERT INTO %Q.'%q_content' VALUES(%s)\",   /* INSERT_CONTENT */",
      "\"REPLACE INTO %Q.'%q_docsize' VALUES(?,?%s)\",/* REPLACE_DOCSIZE */",
      "\"REPLACE INTO %Q.'%q_config' VALUES(?,?)\",   /* REPLACE_CONFIG */",
    ],
    hl: [0],
    note: "CREATE 후 sqlite_schema 조회로 확인 가능 — FTS5 빌드에서 직접 해볼 것 (과제)",
  });
  s.addNotes("이름은 fts5_storage.c SQL 문자열에서 실측. 우리 빌드는 fts5 없음 — 읽기 실측으로 대체.");
}

// ---------- S44 토크나이저
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "토크나이저 — unicode61, 4주와 같은 원리", n: 50, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 1.3, size: 12.5,
    header: "문자열 → 토큰 (개념) — ext/fts5/fts5_tokenize.c",
    lines: [
      "\"Hello, world!\"  →  [\"hello\"] [\"world\"]",
      "",
      "// 구두점 제거·소문자화·분음표 유니코드 정규화",
    ],
    hl: [0],
    note: "fts5_tokenize.c 175행부터 unicode61, 542행부터 porter 스테머 — 실측 위치",
  });
  rows3(p, s, [
    { lead: "4주 회상", desc: "tokenizer가 SQL 토큰을 자르던 것과 같은 일 — 대상이 문서일 뿐" },
    { lead: "unicode61 기본", desc: "유니코드 6.1 분류 기준 — 한국어는 조합형 처리 주의 ( porter는 영어 전용 )" },
  ], { y: 4.0, rowH: 1.0 });
  band(p, s, "역색인의 단위 = 토크나이저의 출력 — FTS5 튜닝의 첫 단추", { y: 6.1 });
  s.addNotes("이름·개념만. 실제 코드는 fts5_tokenize.c (unicode61 175행 실측).");
}

// ---------- S45 MATCH 연산자 경로
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "MATCH 연산자 — 구문이 협상 제약으로 흐른다", n: 51, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 1.62, size: 12.5,
    header: "sqlite3.h : 7,969행 · v3.54.1",
    lines: [
      "#define SQLITE_INDEX_CONSTRAINT_MATCH      64",
      "",
      "-- SELECT * FROM ft WHERE ft MATCH 'hello'",
      "--   → aConstraint[]: iColumn=테이블(열 아님), op=64",
      "--   → fts5BestIndex가 argvIndex를 지정",
    ],
    hl: [0],
    note: "MATCH는 op 64번 — 일반 테이블엔 없는 연산자가 협상 표에는 있다",
  });
  rows3(p, s, [
    { lead: "series 대비", desc: "EQ(2)·LE(8)만 받던 series와 달리 fts5는 64번(MATCH)을 받아 역색인 조회로 연결" },
    { lead: "LIKE·REGEXP도", desc: "op 65·66·67 — xFindFunction으로 모듈이 재정의할 수도 있다 (module 4행 표)" },
  ], { y: 4.0, rowH: 1.0 });
  s.addNotes("협상 언어가 SQL 연산자보다 넓다 — 21장 op 매크로 원문 근거.");
}

// ---------- S46 rank
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "rank — 보조 함수, 8주 등록 메커니즘 재사용", n: 52, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 1.15, size: 12.5,
    header: "ext/fts5/fts5_main.c : Fts5Cursor · v3.54.1",
    lines: [
      "/* \"rank\" function. Populated on demand from vtab.xColumn(). */",
      "char *zRank;                    /* Custom rank function */",
    ],
    hl: [1],
    note: "ORDER BY rank — xColumn 시점에 계산되어 채워지는 특수 컬럼·함수",
  });
  rows3(p, s, [
    { lead: "두 얼굴", desc: "컬럼처럼(SELECT rank)도, 함수처럼(rank('bm25'))도 — fts5FindFunction이 처리" },
    { lead: "8주 회상", desc: "사용자 정의 함수 등록(aFunc 해시)과 같은 부품 — fts5_aux.c가 bm25 등 제공" },
  ], { y: 3.55, rowH: 1.0 });
  band(p, s, "vtab 계층 위에 함수 계층이 또 얹히는 예 — 확장점의 조합", { y: 5.75 });
  s.addNotes("fts5_aux.c의 보조 함수들(bm25·highlight·snippet) — 이름만 짚고 넘어감.");
}

// ---------- S47 FTS5도 결국 가상 테이블
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "\"FTS5도 결국 가상 테이블\" — 계층이 그대로 재사용된다", n: 53, total: T, weekLabel: WK });
  const rows = [
    ["xBestIndex", "MATCH(op 64)를 받아 역색인 계획", VT.green],
    ["xFilter", "역색인에서 rowid 집합 얻기", VT.green],
    ["xNext·xColumn", "집합 순회·본문 반환", VT.green],
    ["xUpdate", "토크나이즈 → shadow INSERT", VT.green],
    ["shadow 테이블", "일반 B-Tree 테이블 4종 (17장)", "E0731D"],
  ];
  rows.forEach((r, i) => {
    const y = 1.8 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 7.4, h: 0.66, rectRadius: 0.06, fill: { color: r[2] }, shadow: shadow() });
    s.addText(r[0], { x: MAR + 0.25, y, w: 2.6, h: 0.66, valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: "FFFFFF", margin: 0 });
    s.addText(r[1], { x: MAR + 3.0, y, w: 4.3, h: 0.66, valign: "middle", fontFace: F, fontSize: 11.5, color: r[2] === "E0731D" ? "FCE9D8" : "E2F5E9", margin: 0 });
  });
  card(p, s, { x: 8.3, y: 1.8, w: 4.5, h: 3.1, fill: C.tint, title: "새 계층이 아니라", body: "series에서 배운 계약에\n'역색인'이라는 알맹이와\n'shadow 쓰기'만 추가 —\n학습 순서가 왜 series 먼저인지", tY: 2.05, ts: 15, bs: 13 });
  band(p, s, "대규모 확장(fts5_index.c 9,590줄)도 24슬롯 짜리 module 안에 산다", { y: 5.7 });
  s.addNotes("오늘 장의 성격 요약: 개념만 — 실제 읽기는 15주/과제.");
}

// ---------- S48 FTS5 용어 표 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "FTS5", type: "T2", title: "➕ FTS5 최소 용어 표", n: 54, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.72, colW: [3.1, 5.6, 3.63], fs: 12.5, rowH: 0.6,
    head: ["용어", "뜻", "사는 곳"],
    rows: [
      ["token", "토크나이저 출력 단위", "fts5_tokenize.c"],
      ["inverted index", "단어→rowid 목록 (역색인)", "ft_data (fts5_index.c)"],
      ["snippet", "검색어 주변 요약 조각", "fts5_aux.c"],
      ["bm25", "문서 유사도 랭킹 함수", "fts5_aux.c"],
      ["porter", "영어 어간 추출 스테머", "fts5_tokenize.c 542행"],
    ],
    hlRow: 1,
  });
  band(p, s, "이 다섯 단어면 FTS5 문서를 읽을 수 있다 — 더는 외우지 않는다", { y: 5.4 });
  s.addNotes("➕ 용어 슬라이드. 문서 링크는 63장 읽어볼 것에.");
}

// ---------- S49 src/json.c
{
  const s = p.addSlide();
  frame(p, s, { block: "JSON", type: "T2", title: "src/json.c — JSON이 core에 내장된 이유", n: 55, total: T, weekLabel: WK });
  s.addText("5,914", { x: MAR, y: 1.75, w: 5.6, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: VT.green, margin: 0 });
  s.addText("줄 — src/ 안의 json.c (wc -l 실측)", { x: MAR + 0.05, y: 3.1, w: 5.6, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "2주 Top 10의 9위", desc: "외부 확장이 아니라 코어 — 빌드 없이 json_extract를 바로 쓰는 이유" },
    { lead: "의존성 관리", desc: "애플리케이션마다 JSON 파서를 따로 두지 않는다 — SQLite 하나면 충분" },
    { lead: "사용량", desc: "실측: pragma_function_list에 json_* 함수 20여 개 (json·json_array·json_extract … jsonb_ 계열까지)" },
  ], { x: 6.55, y: 1.8, w: 6.3, rowH: 1.15 });
  band(p, s, "\"코드 한 줄 안 쓰고 데이터를 SQL로\" — 내장 확장의 대표 사례", { y: 5.6 });
  s.addNotes("5914줄·함수 목록 실측. 2주 41장 Top 10 표 회수.");
}

// ---------- S50 json_extract 등록
{
  const s = p.addSlide();
  frame(p, s, { block: "JSON", type: "T3", title: "json_extract 등록 — 8주와 같은 메커니즘", n: 56, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.68, h: 2.15, size: 12.5,
    header: "src/json.c : aBuiltinFunc 테이블 · v3.54.1",
    lines: [
      "static const FuncDef aBuiltinFunc[] = {",
      "  JFUNCTION(json,             -1,0,0, 0,0,0,          jsonFunc),",
      "  JFUNCTION(json_extract,     -1,1,1, 0,0,0,          jsonExtractFunc),",
      "  JFUNCTION(json_insert,      -1,1,0, 0,0,0,          jsonInsertFunc),",
      "  ...",
      "  JFUNCTION(->,                2,1,1, 0,0,JSON_JSON,  jsonExtractFunc),",
      "  JFUNCTION(->>,               2,1,0, 0,0,JSON_SQL,   jsonExtractFunc),",
      "};",
    ],
    hl: [2, 5, 6],
    note: "8주 hello()가 들어갔던 FuncDef 배열의 json판 — ->·->> 연산자도 함수로 산다",
  });
  band(p, s, "확장점 3종(함수·vtab·VFS) 중 '함수'의 json.c 실례 — 61장 총표의 한 칸", { y: 4.4 });
  s.addNotes("JFUNCTION 매크로가 FuncDef를 만든다. 8주 aFunc 해시 등록 경로 동일.");
}

// ---------- S51 json_each
{
  const s = p.addSlide();
  frame(p, s, { block: "JSON", type: "T2", title: "json_each — 테이블 값 함수의 재발견", n: 57, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.7, size: 13,
    lines: [
      "$ build/sqlite3 :memory: \\",
      "    \"SELECT key,value FROM json_each('[10,20,30]');\"",
      "0|10",
      "1|20",
      "2|30",
    ],
  });
  codePanel(p, s, {
    y: 3.75, h: 1.3, size: 12,
    header: "src/json.c : jsonEachConnect · v3.54.1",
    lines: [
      "sqlite3_declare_vtab(db,",
      "   \"CREATE TABLE x(key,value,type,atom,id,parent,fullkey,path,",
      "                    json HIDDEN,root HIDDEN)\");",
    ],
    hl: [2],
    note: "jsonEachModule — xCreate=0의 eponymous vtab, json HIDDEN이 인자 (series와 같은 설계)",
  });
  band(p, s, "series에서 배운 패턴이 코어 안에서도 도는 것 — 오늘 장의 재확인", { y: 5.55 });
  s.addNotes("실측 출력+declare 실측. jsonEachBestIndex가 json=argvIndex1, root=2 지정(5641행).");
}

// ---------- S52 load_extension / .load
{
  const s = p.addSlide();
  frame(p, s, { block: "JSON · 확장", type: "T2", title: "sqlite3_load_extension / .load — 재빌드 없는 플러그인", n: 58, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.3, size: 12.5,
    lines: [
      "sqlite> .load ./series.so",
      "sqlite> SELECT value FROM generate_series(1,3);   -- 8주 회상",
      "",
      "// 진입점: sqlite3_series_init → sqlite3_create_module",
    ],
  });
  rows3(p, s, [
    { lead: "8주 회상", desc: "재빌드 vs .load 비교 — 오늘은 그 .load가 module을 싣는 경로였음이 드러난다" },
    { lead: "진입점 규약", desc: "sqlite3.h 7,595행 주석: 먼저 sqlite3_extension_init, 없으면 sqlite3_X_init 시도 — X=파일명" },
    { lead: "보안", desc: "SQLITE_DBCONFIG_ENABLE_LOAD_EXTENSION — SQL load_extension()과 C API의 스위치가 따로" },
  ], { y: 3.2, rowH: 1.0 });
  band(p, s, "series.c 정상 가동 = .load 한 줄이면 충분 — 교재를 직접 굴려보는 법", { y: 6.35 });
  s.addNotes("주석 실측(7595행). 과제: 시리즈를 직접 .so로 빌드해 .load 해보기(선택).");
}

// ---------- D6 섹션: 실증 — 협상 현장 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "실증 — 협상 현장", bridge: "생태계까지 봤다", q: "generate_series의 협상을 gdb로 훔쳐보자", n: 59, total: T, weekLabel: WK });
}

// ---------- S53 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 안내 — series의 협상과 실행을 동시에", n: 60, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: EQP로 계획(협상 결과)을, gdb로 협상 현장(제약 배열)을 같이 본다", ts: 16, tY: 1.95 });
  card(p, s, { x: MAR, y: 2.95, w: 6.0, h: 1.75, fill: C.tint2, title: "흐름 5단계", body: "① EQP ② EXPLAIN ③ bp seriesBestIndex\n④ bp seriesFilter ⑤ 제약 바꿔보기", tY: 3.15, ts: 15 });
  card(p, s, { x: 6.8, y: 2.95, w: 6.03, h: 1.75, fill: C.tint2, title: "준비", body: "upstream/build/sqlite3 (우리 빌드)\ngdb — week13.gdb 큐시트", tY: 3.15, ts: 15 });
  band(p, s, "돌아와서 할 질문: \"플래너·VDBE는 series가 함수라는 걸 아는가?\" — 59장", { y: 5.05 });
  s.addNotes("gdb 명령은 큐시트(계획서) 참조. 슬라이드는 결과 구조만.");
}

// ---------- S54 시연 ① EQP (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 1/5", type: "T6", title: "시연 ① — EQP: 계획 한 줄에 협상 결과가", n: 61, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.75, size: 13,
    lines: [
      "$ build/sqlite3 :memory: \\",
      "    \"EXPLAIN QUERY PLAN SELECT value FROM generate_series(1,10,3);\"",
      "QUERY PLAN",
      "`--SCAN generate_series VIRTUAL TABLE INDEX 0x7:",
    ],
  });
  card(p, s, { x: MAR, y: 3.8, w: 6.0, h: 1.7, fill: C.tint, title: "0x7 해독", body: "0x01 start · 0x02 stop · 0x04 step\n세 제약을 다 받았다 — 29장 비트 그대로", tY: 4.0, ts: 15 });
  card(p, s, { x: 6.8, y: 3.8, w: 6.03, h: 1.7, fill: C.tint2, title: "9주 대비", body: "일반 테이블: SEARCH t USING INDEX...\nvtab: INDEX 0xNN — 모듈이 정한 idxNum", tY: 4.0, ts: 15 });
  band(p, s, "실출력 — idxNum이 협상의 서명이다", { y: 5.85 });
  s.addNotes("실측 출력 그대로. 시연 후 36장(0xb)·39장(0x3)과 비교.");
}

// ---------- S55 시연 ② EXPLAIN (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 2/5", type: "T6", title: "시연 ② — EXPLAIN: OP_V* 4형제 확인", n: 62, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 4.0, size: 11,
    lines: [
      "$ build/sqlite3 :memory: \"EXPLAIN SELECT value FROM generate_series(1,10,3);\"",
      "addr  opcode         p1    p2    p3    p4             p5  comment",
      "----  -------------  ----  ----  ----  -------------  --  -------",
      "0     Init           0     13    0                    0   Start at 13",
      "1     VOpen          0     0     0     vtab:5F7C...   0",
      "3     Integer        1     3     0                    0   r[3]=1",
      "4     Integer        10    4     0                    0   r[4]=10",
      "5     Integer        3     5     0                    0   r[5]=3",
      "6     Integer        7     1     0                    0   r[1]=7",
      "7     Integer        3     2     0                    0   r[2]=3",
      "8     VFilter        0     12    1                    0   iplan=r[1] zplan=''",
      "9       VColumn        0     0     6                  0   r[6]=vcolumn(0)",
      "10      ResultRow      6     1     0                  0   output=r[6]",
      "11    VNext          0     9     0                    0",
      "12    Halt           0     0     0                    0",
    ],
  });
  s.addText("r[1]=7 (idxNum 0x7) · r[2]=3 (인자 수) — 23장 지도 그대로 · 실측", { x: MAR, y: 5.85, w: 12.33, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  s.addNotes("실측 출력(일부 행 축약). Integer 1·10·3이 곧 xFilter의 argv.");
}

// ---------- S56 시연 ③ gdb seriesBestIndex (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 3/5", type: "T6", title: "시연 ③ — gdb: seriesBestIndex에 브레이크", n: 63, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.5, size: 12.5,
    lines: [
      "$ gdb --args build/sqlite3 :memory: \\",
      "    \"SELECT value FROM generate_series(1,10,3)\"",
      "(gdb) break seriesBestIndex   # ext/misc/series.c:730",
      "(gdb) run",
    ],
  });
  codePanel(p, s, {
    y: 3.55, h: 2.15, size: 12,
    header: "관찰 지점 (구조) — 28장 코드와 대조",
    lines: [
      "p *pIdxInfo                     # nConstraint, nOrderBy",
      "p pIdxInfo->aConstraint[0]      # iColumn=1, op=2(EQ), usable=1",
      "p pIdxInfo->aConstraint[1]      # iColumn=2, op=2(EQ)",
      "p pIdxInfo->aConstraint[2]      # iColumn=3, op=2(EQ)",
      "finish 후:",
      "p pIdxInfo->idxNum              # = 0x7",
    ],
    hl: [1, 5],
    note: "21장 서류 양식이 실제로 어떻게 차 있는지 — 도구 화면은 시연에서만",
  });
  s.addNotes("경로·줄번호 실측(730행). 관찰식은 구조 예시 — 당일 출력로 검증.");
}

// ---------- S57 시연 ④ gdb seriesFilter (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 4/5", type: "T6", title: "시연 ④ — gdb: seriesFilter에 넘어온 값", n: 64, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.3, size: 12.5,
    lines: [
      "(gdb) break seriesFilter        # ext/misc/series.c:440",
      "(gdb) continue",
    ],
  });
  codePanel(p, s, {
    y: 3.3, h: 2.15, size: 12,
    header: "관찰 지점 (구조) — 30장 발죽과 대조",
    lines: [
      "p idxNum                        # = 7  (0x7)",
      "p argc                          # = 3",
      "p sqlite3_value_int64(argv[0])  # = 1   start",
      "p sqlite3_value_int64(argv[1])  # = 10  stop",
      "p sqlite3_value_int64(argv[2])  # = 3   step",
    ],
    hl: [2, 3, 4],
    note: "VFilter가 레지스터(55장 Integer들)에서 모아 전달한 값 — 통화 성립",
  });
  s.addNotes("idxNum→비트, argv→값. 440행 실측. 시연 ⑤로 이어짐.");
}

// ---------- S58 시연 ⑤ 제약 바꿔보기 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 5/5", type: "T6", title: "시연 ⑤ — 제약을 바꾸면 받는 제약이 달라진다", n: 65, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.5, size: 12,
    lines: [
      "$ build/sqlite3 :memory: \"EXPLAIN QUERY PLAN \\",
      "    SELECT value FROM generate_series(1,10,3) WHERE value<=7 AND value>=4;\"",
      "QUERY PLAN",
      "`--SCAN generate_series VIRTUAL TABLE INDEX 0x1107:",
      "",
      "$ build/sqlite3 :memory: \"SELECT value FROM generate_series LIMIT 5;\"",
      "Parse error ...: first argument to \"generate_series()\" missing or unusable",
    ],
  });
  card(p, s, { x: MAR, y: 4.45, w: 6.0, h: 1.55, fill: C.tint, title: "0x1107", body: "value>=4(0x100)까지 모듈이 받음 —\nEQP와 gdb의 idxNum이 일치", tY: 4.65, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.45, w: 6.03, h: 1.55, fill: C.accentSoft, title: "start 없음 → 협상 거부", body: "29장 bStartSeen 에러가 실제로 —\n협상은 이렇게 실패한다", tY: 4.65, ts: 14.5 });
  band(p, s, "실출력 2건 — 같은 모듈, 다른 협상", { y: 6.25 });
  s.addNotes("0x1107과 에러 메시지 모두 실측. 시연 마무리.");
}

// ---------- S59 회수 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 회수", type: "T6", title: "회수 — \"플래너·VDBE는 series가 함수라는 걸 아는가?\"", n: 66, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "모른다", desc: "코어가 아는 건 module 24슬롯 계약과 협상 서류(index_info)뿐 — 함수도 계산기도 아니다" },
    { lead: "계약만 안다", desc: "xBestIndex의 답(idxNum 0x7)을 믿고 VFilter·VNext·VColumn을 부를 뿐" },
    { lead: "그래서 확장이 안전하다", desc: "module을 바꿔도 코어는 한 줄도 안 바뀐다 — 12주 VFS와 동일한 논리 (2주 단방향 원칙)" },
  ], { rowH: 1.18 });
  band(p, s, "\"구현을 숨기고 계약을 드러낸다\" — 인터페이스 설계의 일반형", { y: 5.6 });
  s.addNotes("오늘의 철학적 회수. 15주 종합(방법론 일반화)의 복선.");
}

// ---------- S60 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 67, total: T, weekLabel: WK });
  const stmts = [
    ["module은 커서 계약", "sqlite3_module 24슬롯 = B-Tree 커서 연산의 함수 포인터판 — ⑤가 부를 이름들"],
    ["xBestIndex는 협상", "제약을 받고(argvIndex) 비용을 답한다 — 코어의 비용 모델을 모듈에게 위임"],
    ["같은 파이프라인", "OpenRead/Column/Next가 VOpen/VColumn/VNext로 치환될 뿐 — 계층은 그대로"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: VT.mid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장.");
}

// ---------- S61 확장점 비교 표 (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T4", title: "확장점 4종 총표 — 함수·문법·vtab·VFS", n: 68, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, colW: [2.1, 3.0, 2.5, 2.2, 2.53], fs: 11.5, rowH: 0.62,
    head: ["확장점", "등록", "계층 위치", "교재", "난이도"],
    rows: [
      ["사용자 함수", "sqlite3_create_function", "①→⑤ (8주 hello)", "func.c", "쉬움"],
      ["vtab 모듈", "sqlite3_create_module", "④⑤⑥ 대체 (13주)", "ext/misc/series.c", "중간"],
      ["JSON 내장 함수", "JFUNCTION 테이블 (코어)", "①→⑤ (오늘)", "src/json.c", "읽기만"],
      ["VFS", "sqlite3_vfs_register", "⑧ 최하단 (12주)", "os_unix.c·vfstrace.c", "중간"],
    ],
    hlRow: 1,
  });
  band(p, s, "등록 함수 시그니처가 전부 \"이름 + 함수 포인터 덩어리\" — 하나를 배우면 셋은 공짜", { y: 4.75 });
  rows3(p, s, [
    { lead: "순서의 이유", desc: "8주(함수) → 12주(VFS) → 13주(vtab): 콜백 1개 → 구조체 1개 → 구조체+커서+협상 — 복잡도 계단식" },
  ], { y: 5.4, rowH: 0.85 });
  s.addNotes("기준 표(계획: 확장점 4종 총표). 15주 종합의 재료.");
}

// ---------- S62 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 코드는 역사다: 테스트와 커밋 읽기", n: 69, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "계층 밖으로", desc: "테스트가 코드보다 수백 배 — Tcl 하네스·TH3·SLT의 세계" },
    { lead: "버그 하나 해부", desc: "재현 SQL → 티켓 → 커밋 → diff → 테스트 추가까지 한 사이클 (version-3.54.1 기준 선정)" },
    { lead: "오늘과의 연결", desc: "series.c 주석 달기 과제가 커밋 읽기 훈련이었다 — 다음 주는 진짜 역사를 읽는다" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.25, w: 12.33, h: 1.0, fill: C.accentSoft, title: "준비물: git log의 읽는 법만 생각해오기 — 도구는 수업에서", tY: 5.5, ts: 15 });
  s.addNotes("14주 예고. 버그 사례는 제작 시점에 14주에서 확정.");
}

// ---------- S63 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — series.c를 두 번 읽는 주간", n: 70, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "ext/misc/series.c 전체", desc: "955줄 완독 — 오늘 발죽 6장(27~32장)을 연결해 읽으면 1시간" },
    { lead: "src/vtab.c", desc: "1,395줄 — sqlite3VtabCallCreate/CallConnect 주변만 정독, 나머지 훑기" },
    { lead: "가상 테이블 문서 + FTS5 문서", desc: "sqlite.org/vtab.html · fts5.html — 오늘 용어(48장)로 무장하고" },
  ], { rowH: 1.15 });
  band(p, s, "ext/misc/ 디렉터리 훑어보기 과제 — 다른 교재 후보(closure·csv·fileio)도 vtab이다", { y: 5.6 });
  s.addNotes("vtab.c 1,395줄 실측. ext/misc 다른 파일들이 같은 패턴임을 확인시킨다.");
}

// ---------- S64 정독 과제 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — series.c에 주석 달아오기", n: 71, total: T, weekLabel: WK });
  const t = [
    ["1", "seriesConnect — declare_vtab의 hidden 3총사", "왜 hidden인가 한 문장"],
    ["2", "seriesBestIndex — idxNum 비트 설계", "0x01/0x02/0x04 외 5비트 이상"],
    ["3", "seriesFilter — argv 소비 순서", "argvIndex와 어떻게 짝짓나"],
    ["4", "seriesNext/Eof — bDone 세팅 시점", "왜 '한 발 더 가서' 끝인가"],
    ["5", "module 배열 — 0으로 남은 슬롯들", "쓰기·트랜잭션 슬롯의 의미"],
  ];
  t.forEach((r, i) => {
    const y = 1.75 + i * 0.92;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.8, rectRadius: 0.07, fill: { color: i % 2 ? C.tint2 : C.tint }, line: { color: C.line, width: 1 } });
    s.addText(r[0], { x: MAR + 0.25, y, w: 0.6, h: 0.8, valign: "middle", fontFace: F, fontSize: 20, bold: true, color: VT.mid, margin: 0 });
    s.addText(r[1], { x: MAR + 1.0, y: y + 0.08, w: 10.9, h: 0.38, fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(r[2], { x: MAR + 1.0, y: y + 0.44, w: 10.9, h: 0.32, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  s.addNotes("5곳 체크포인트 — 다음 주 초반 5분 발표 재료.");
}

// ---------- S65 질의 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 — 무엇을 가상 테이블로 만들고 싶은가", n: 72, total: T, weekLabel: WK });
  s.addText("당신의 데이터는\n어디에 살고 있습니까?", { x: MAR, y: 1.9, w: 9.5, h: 2.0, fontFace: F, fontSize: 40, bold: true, color: VT.deep, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(p, s, [
    { lead: "SQL 안으로 초대하기", desc: "CSV 파일·시스템 로그·원격 API·계산 자체 — FROM 절에 앉히는 순간 WHERE·JOIN·집계가 공짜" },
    { lead: "오늘의 기준", desc: "읽기만이라면 series.c 한 벌(955줄)이면 충분 — 협상·커서·반환이 전부 들어있다" },
    { lead: "ext/misc는 아이디어 샘플", desc: "csv·fileio·zipfile … 전부 같은 뼈대 — 하나 고르면 다음 주 과제 후보" },
  ], { y: 4.05, rowH: 0.9 });
  s.addNotes("토론 슬라이드 — 다음 주 재료로 수집.");
}

// ---------- S66 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "계층을 뚫지 않고 옆으로 — 확장의 시간을 마치며", n: 73, total: T, weekLabel: WK });
  s.addText("질의: 이 구조 중 가장 놀란 것은?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 스키마가 CREATE TABLE 문자열로 오간다\n· idxNum 0x7 한 줄이 협상의 서명\n· FTS5도 json_each도 결국 같은 module", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: 코드는 역사다 — 테스트와 커밋 읽기", { x: MAR, y: 4.3, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("13 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("14주 표지 예고 — 계층 밖: 문서·테스트·역사.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week13_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 66 slides"));
