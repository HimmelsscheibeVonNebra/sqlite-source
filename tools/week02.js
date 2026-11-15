// week02_sqlite_3.54.1.pptx — 2주: 코드베이스 지도: 공개 API와 8계층 (64장)
// 발죽·숫자는 전부 version-3.54.1 실측 (upstream/ 빌드 트리)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "2주 — 코드베이스 지도: 공개 API와 8계층";
const T = 73, WK = "2주/15";

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("2주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("코드베이스 지도 —\n공개 API와 8계층", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("sqlite3.h 가 바깥세상과의 계약,  sqliteInt.h 가 안쪽 세상의 계약이다", { x: MAR, y: 4.45, w: 11, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 방법론 4단계 · 빌드 · 생성물 구분", { x: MAR, y: 5.02, w: 9, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${WK}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("지도 주간 — 오늘 안에 기준 그림(8계층)이 확정된다.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 지도 그리기", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 2, {
    note: "3주의 추적 경로가 4~15주의 목차다 · 오늘의 산출물: 8계층 기준 그림(색 확정)과 구조체 지도",
    agenda: ["계약·API", "구조체", "8계층", "open 추적", "규모·스타일", "amalgamation", "시연·정리"],
    inherit: "지난주 질문 회수: \"내 노트북 sqlite3는 다른 버전인데?\" → 고정 태그 + 함수명 기준 (1주 56장)",
  });
  s.addNotes("지난주 남은 질문으로 시작. 2주 칩이 주황색.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "계약서 두 장이 코드베이스 전체를 지배한다 — 바깥(sqlite3.h)과 안(sqliteInt.h), 그리고 8층의 지도", beats: [["지도는 어디 있나","API · 내부 구조체 · 계층 — 3요소가 없다"],["두 계약서","공개 API 8개 · 구조체 6종 · 포인터 지도"],["open을 끝까지","openDatabase 5단계 — 4개 계층 관통"],["도구로 확인","clangd · cflow가 같은 그래프를 그린다"],["다음 주","길을 하나 걷는다 — 쿼리 하나의 일生"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 바깥 계약 — sqlite3.h (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 8, title: "바깥 계약 — sqlite3.h", bridge: "강의를 시작하는 지도가 없는 상태다", q: "사용자와의 약속은 어디에 적혀 있나?", n: 4, total: T, weekLabel: WK });
}

// ---------- S3 sqlite3.h (stat + rows)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T2", title: "sqlite3.h — 바깥세상과의 계약", n: 5, total: T, weekLabel: WK });
  s.addText("14,447", { x: MAR, y: 1.75, w: 5.6, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("줄 — 공개 헤더 하나가 API 전부", { x: MAR + 0.05, y: 3.1, w: 5.6, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  s.addText("version-3.54.1 실측 · src/sqlite.h.in에서 생성", { x: MAR + 0.05, y: 3.48, w: 5.6, h: 0.32, fontFace: F, fontSize: 11, color: C.primMid, margin: 0 });
  rows3(p, s, [
    { lead: "사용자에게 보이는 전부", desc: "응용 프로그램은 이 헤더만 include — 구현은 물론 파일 이름도 모른다" },
    { lead: "계약서로서의 헤더", desc: "모든 선언에 동작 주석 — 문서 사이트와 1:1 대응" },
  ], { x: 6.55, y: 1.8, w: 6.3, rowH: 1.35 });
  band(p, s, "헤더가 곧 API 문서 — 읽는 법부터 배운다");
  s.addNotes("14,447줄 실측. sqlite.h.in + 확장 헤더 병합으로 생성(1주 생성물 목록 회상).");
}

// ---------- S4 불투명 타입 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T3", title: "불투명 타입 4개 — 포인터만 건네준다", n: 6, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.5, size: 14,
    header: "sqlite3.h : typedef · v3.54.1",
    lines: [
      "typedef struct sqlite3 sqlite3;",
      "typedef struct sqlite3_stmt sqlite3_stmt;",
      "typedef struct sqlite3_value sqlite3_value;",
      "typedef struct sqlite3_context sqlite3_context;",
    ],
    hl: [0, 1],
    note: "구조체 내용은 src/ 안 — 사용자는 \"핸들 포인터\"만 받는다 (캡슐화)",
  });
  card(p, s, { x: MAR, y: 5.0, w: 6.0, h: 1.4, fill: C.tint2, title: "연결 sqlite3 / 문장 stmt", body: "핸들 2종 — 라이프사이클의 주인공", tY: 5.2, ts: 15 });
  card(p, s, { x: 6.8, y: 5.0, w: 6.03, h: 1.4, fill: C.tint2, title: "값 value / 문맥 context", body: "함수 인자용 — 8주 사용자 함수에서 직접 다룬다", tY: 5.2, ts: 15 });
  s.addNotes("typedef 4줄 그대로. 뒤에서 2개는 8주에 실사.");
}

// ---------- S5 핵심 API 8개 (cards)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T2", title: "핵심 API는 8개면 충분하다", n: 7, total: T, weekLabel: WK });
  const apis = [
    ["open_v2", "연결 열기", "main.c"], ["prepare_v2", "SQL 컴파일", "prepare.c"],
    ["bind_*", "값 채우기", "vdbeapi.c"], ["step", "한 줄 실행", "vdbeapi.c"],
    ["column_*", "결과 읽기", "vdbeapi.c"], ["finalize", "문장 해제", "vdbeapi.c"],
    ["exec", "원스톱 실행", "legacy.c"], ["close", "연결 해제", "main.c"],
  ];
  apis.forEach((a, i) => {
    const x = MAR + (i % 4) * 3.12, y = 1.75 + Math.floor(i / 4) * 1.62;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 1.44, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(`sqlite3_${a[0]}()`, { x: x + 0.2, y: y + 0.18, w: 2.55, h: 0.4, fontFace: MONO, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(a[1], { x: x + 0.2, y: y + 0.62, w: 2.55, h: 0.36, fontFace: F, fontSize: 13, color: C.text, margin: 0 });
    s.addText(a[2], { x: x + 0.2, y: y + 1.0, w: 2.55, h: 0.3, fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  band(p, s, "8개의 사용 순서 = 다음 장 라이프사이클 — 정의 파일이 벌써 계층을 알려준다", { y: 5.35 });
  s.addNotes("prepare_v2 강조(다음 주 주인공). 각 카드에 정의 파일 실측 표기.");
}

// ---------- S6 API 라이프사이클 (T4 diagram)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T4", title: "API 라이프사이클 — 열고, 컴파일하고, 실행한다", n: 8, total: T, weekLabel: WK });
  const flow = [
    ["open_v2", "연결"], ["prepare_v2", "컴파일"], ["bind_*", "값 채우기"],
    ["step", "한 줄"], ["column_*", "읽기"], ["finalize", "문장 해제"], ["close", "연결 해제"],
  ];
  const bw = 1.62, gap2 = 0.09, y0 = 2.3, fh = 1.15;
  flow.forEach((f, i) => {
    const x = MAR + i * (bw + gap2);
    const isExec = i === 3 || i === 4;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.08, fill: { color: isExec ? C.prim : C.tint }, shadow: shadow() });
    s.addText(f[0], { x: x + 0.06, y: y0 + 0.14, w: bw - 0.12, h: 0.35, align: "center", fontFace: MONO, fontSize: 11.5, bold: true, color: isExec ? C.white : C.primDeep, margin: 0 });
    s.addText(f[1], { x: x + 0.06, y: y0 + 0.55, w: bw - 0.12, h: 0.35, align: "center", fontFace: F, fontSize: 11.5, color: isExec ? "C9DCEC" : C.muted, margin: 0 });
    if (i < 6) arrow(p, s, x + bw + 0.005, y0 + fh / 2, x + bw + gap2 - 0.005, y0 + fh / 2, { width: 1.75 });
  });
  s.addShape(p.shapes.LINE, { x: MAR + 4 * (bw + gap2) + bw / 2, y: y0 - 0.42, w: MAR + 5 * (bw + gap2) + bw / 2 - (MAR + 4 * (bw + gap2) + bw / 2), h: 0, line: { color: C.accent, width: 2, beginArrowType: "triangle", endArrowType: "triangle", dashType: "dash" } });
  s.addText("step → SQLITE_ROW → column → step … 반복", { x: 7.2, y: 1.52, w: 5.5, h: 0.3, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  card(p, s, { x: MAR, y: 4.1, w: 6.0, h: 1.35, fill: C.tint, title: "prepare = 컴파일", body: "SQL 텍스트 → 바이트코드 — 3주부터 6주까지의 이야기", tY: 4.3, ts: 15 });
  card(p, s, { x: 6.8, y: 4.1, w: 6.03, h: 1.35, fill: C.tint2, title: "step = 실행", body: "한 번에 한 행 — 7주 VDBE의 이야기", tY: 4.3, ts: 15 });
  band(p, s, "이 흐름 자체가 3주 \"쿼리 하나의 일生\"의 뼈대다", { y: 5.85 });
  s.addNotes("기준 그림 후보 — 3주에서 같은 그림이 파일 이름과 함께 확장됨.");
}

// ---------- S7 API 스타일
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T2", title: "API 스타일 — 계약이 코드에 보인다", n: 9, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "반환값은 정수 코드", desc: "SQLITE_OK(0) · SQLITE_ROW · SQLITE_DONE · SQLITE_ERROR… — 성공/실패가 전부 숫자" },
    { lead: "해제는 명시적", desc: "finalize와 close를 직접 부른다 — 가비지 컬렉터 없는 세계의 예의" },
    { lead: "출력은 OUT 포인터", desc: "ppStmt, pzTail — 결과를 받을 곳을 caller가 마련한다" },
  ], { rowH: 1.3 });
  band(p, s, "C API 설계의 교과서 — 30년째 안정적인 이유");
  s.addNotes("스타일 3가지는 이후 모든 발죽에서 계속 확인됨.");
}

// ---------- S8 prepare_v2 발죽 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T3", title: "prepare_v2 — 주석이 계약서다", n: 10, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.9, size: 13,
    header: "sqlite3.h : sqlite3_prepare_v2 선언과 주석 · v3.54.1",
    lines: [
      "** In the \"vX\" interfaces, the prepared statement",
      "** that is returned contains a copy of the original SQL text.",
      "SQLITE_API int sqlite3_prepare_v2(",
      "  sqlite3 *db,            /* Database handle */",
      "  const char *zSql,       /* SQL statement, UTF-8 encoded */",
      "  int nByte,              /* Maximum length of zSql in bytes. */",
      "  sqlite3_stmt **ppStmt,  /* OUT: Statement handle */",
      "  const char **pzTail     /* OUT: Pointer to unused portion */",
      ");",
    ],
    hl: [2],
    note: "매개변수마다 주석, 위에는 수십 줄 동작 규약 — 헤더만 읽어도 스펙이 전부 나온다",
  });
  band(p, s, "\"v2는 원문을 복사해 스키마 변경에 안전하게 재컴파일한다\" — 주석 한 줄의 무게", { y: 5.55 });
  s.addNotes("주석 인용 실측. prepare_v2 정의는 prepare.c — 다음 주 본무대.");
}

// ---------- S9 step/column (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T3", title: "step / column_text — 실행과 읽기", n: 11, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.7, size: 13,
    header: "sqlite3.h · v3.54.1",
    lines: [
      "SQLITE_API int sqlite3_step(sqlite3_stmt*);",
      "SQLITE_API const unsigned char *sqlite3_column_text(sqlite3_stmt*, int iCol);",
    ],
    hl: [0],
    note: "step은 SQLITE_ROW(행 있음) 또는 SQLITE_DONE(끝) — column_*은 ROW일 때만 유효",
  });
  card(p, s, { x: MAR, y: 4.15, w: 6.0, h: 1.4, fill: C.tint, title: "step ↔ column 교대", body: "한 줄 실행 → 읽고 → 다시 step — 3주 추적의 심장", tY: 4.33, ts: 15 });
  card(p, s, { x: 6.8, y: 4.15, w: 6.03, h: 1.4, fill: C.tint2, title: "column_text 반환형 주의", body: "내부 버퍼 포인터 — 다음 step 전까지만 유효", tY: 4.33, ts: 15 });
  s.addNotes("반환형 const unsigned char*의 미묘함까지 주석에 있음.");
}

// ---------- S10 bind_* (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T3", title: "bind_* — 값은 문자열 조립이 아니라 번호로", n: 12, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.35, size: 13,
    header: "sqlite3.h : sqlite3_bind_text · v3.54.1",
    lines: [
      "SQLITE_API int sqlite3_bind_text(sqlite3_stmt*,int,const char*,int,",
      "                                  void(*)(void*));",
    ],
    hl: [0],
  });
  card(p, s, { x: MAR, y: 3.6, w: 6.0, h: 1.9, fill: C.tint2, title: "나쁜 예 — 문자열 조립", body: "\"... WHERE a='\" + 입력 + \"'\"\n인젝션의 온상 · 매번 재컴파일", tY: 3.8, ts: 15 });
  card(p, s, { x: 6.8, y: 3.6, w: 6.03, h: 1.9, fill: C.tint, title: "좋은 예 — 바인딩", body: "prepare 1번 → bind(1, 값) → step\n안전 · 재사용 · 타입 유지", tY: 3.8, ts: 15 });
  band(p, s, "SQL문과 데이터의 분리 — 컴파일/실행 분리(7주)가 주는 구조적 이점", { y: 5.75 });
  s.addNotes("prepare 1번 step N번 이야기의 API 측면.");
}

// ---------- S11 exec와 legacy.c
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T2", title: "sqlite3_exec — 8개 API 위의 편의 래퍼", n: 13, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR + 3.4, y: 1.75, w: 5.5, h: 0.95, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
  s.addText("sqlite3_exec(db, sql, 콜백, …)", { x: MAR + 3.4, y: 1.75, w: 5.5, h: 0.95, align: "center", valign: "middle", fontFace: MONO, fontSize: 14, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 6.15, 2.75, 6.15, 3.25, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR + 2.4, y: 3.3, w: 7.5, h: 1.7, rectRadius: 0.08, fill: { color: C.tint } });
  const inner = ["prepare", "step", "column", "finalize"];
  inner.forEach((f2, i) => {
    const x = MAR + 2.7 + i * 1.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.85, w: 1.62, h: 0.6, rectRadius: 0.06, fill: { color: C.bg }, line: { color: C.primMid, width: 1 } });
    s.addText(f2, { x, y: 3.85, w: 1.62, h: 0.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  });
  s.addText("내부 루프", { x: MAR + 2.65, y: 3.42, w: 3, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.3, fill: C.tint2, title: "legacy.c에 산다", body: "파일 이름부터 \"구식\" — 유지되는 이유는 하위 호환뿐", tY: 5.45, ts: 15 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.3, fill: C.tint2, title: "왜 안 쓰나", body: "콜백 스타일 · bind 불가 — prepared stmt가 더 강하다", tY: 5.45, ts: 15 });
  s.addNotes("exec 디컴파일 그림 — 실제로 prepare/step 루프임을 3주 shell.c에서 재확인.");
}

// ---------- S12 API 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "바깥 계약 · sqlite3.h", type: "T2", title: "API 8개 요약 — 함수 × 정의 파일", n: 14, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["API", "하는 일", "정의 파일 (실측)"],
    colW: [3.9, 4.43, 4.0],
    rows: [
      ["sqlite3_open_v2 / close", "연결 열기 / 닫기", "main.c"],
      ["sqlite3_prepare_v2", "SQL → prepared stmt", "prepare.c"],
      ["sqlite3_bind_*", "파라미터 값 연결", "vdbeapi.c"],
      ["sqlite3_step", "한 행 실행", "vdbeapi.c"],
      ["sqlite3_column_*", "결과 값 읽기", "vdbeapi.c"],
      ["sqlite3_finalize", "문장 해제", "vdbeapi.c"],
      ["sqlite3_exec", "편의 래퍼(구식)", "legacy.c"],
    ],
    rowH: 0.52,
  });
  band(p, s, "정의 파일이 이미 아키텍처 — vdbeapi.c(Interface)와 prepare.c(준비)의 분리", { y: 6.0 });
  s.addNotes("정의 위치는 grep 실측. 표 한 장으로 바깥 계약 마무리.");
}

// ---------- D2 섹션: 안쪽 계약 — sqliteInt.h (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 8, title: "안쪽 계약 — sqliteInt.h", bridge: "바깥 계약(API 8개)을 봤다", q: "그 약속의 이행은 누가 어떻게 보증하나?", n: 15, total: T, weekLabel: WK });
}

// ---------- S13 sqliteInt.h (include 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · sqliteInt.h", type: "T2", title: "sqliteInt.h — 안쪽 세상의 계약", n: 16, total: T, weekLabel: WK });
  const files = ["main.c", "tokenize.c", "select.c", "vdbe.c", "btree.c", "pager.c"];
  files.forEach((f2, i) => {
    const x = 0.7 + i * 2.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.7, w: 1.85, h: 0.55, rectRadius: 0.06, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(f2, { x, y: 1.7, w: 1.85, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
    arrow(p, s, x + 0.92, 2.28, 6.665 + (i % 3 - 1) * 0.5, 2.95, { color: C.primMid, width: 1.25 });
  });
  s.addText("src/의 모든 .c 파일", { x: 0.7, y: 1.38, w: 4, h: 0.28, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y: 2.95, w: 6.5, h: 1.0, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
  s.addText("sqliteInt.h  (6,034줄 실측)", { x: 3.4, y: 2.95, w: 6.5, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 16, bold: true, color: C.white, margin: 0 });
  const deps = ["sqlite3.h (공개)", "os.h (VFS)", "btree.h", "vdbe.h"];
  deps.forEach((d, i) => {
    const x = 2.3 + i * 2.3;
    arrow(p, s, 6.665 - 1.4 + i * 0.93, 3.95, x + 1.05, 4.65, { color: C.primMid, width: 1.25 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.7, w: 2.1, h: 0.55, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.primMid, width: 1 } });
    s.addText(d, { x, y: 4.7, w: 2.1, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: C.primDeep, margin: 0 });
  });
  s.addText("내부 구조체·매크로·프로토타입 전부 — 바깥을 향한 문은 sqlite3.h 하나뿐", { x: 1.3, y: 5.6, w: 10.7, h: 0.35, align: "center", fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  band(p, s, "include 그림 한 장 = 내부 코드의 족보", { y: 6.1 });
  s.addNotes("6,034줄 실측. 모든 내부 파일이 이 헤더를 거쳐 공개 헤더와 만난다.");
}

// ---------- S14 SQLITE_PRIVATE의 진실 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · sqliteInt.h", type: "T3", title: "SQLITE_PRIVATE — amalgamation 세계의 매크로", n: 17, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.5, size: 13,
    header: "tool/mksqlite3c.tcl : 146-147행 · v3.54.1",
    lines: [
      "{#ifndef SQLITE_PRIVATE",
      "# define SQLITE_PRIVATE static",
    ],
    hl: [1],
    note: "분리 트리에는 이 매크로가 없다 — amalgamation을 만들 때 심는다",
  });
  card(p, s, { x: MAR, y: 4.0, w: 6.0, h: 1.5, fill: C.tint, title: "분리 트리 (수업 세계)", body: "내부 함수는 평범한 extern — 파일·기호가 그대로 보인다", tY: 4.2, ts: 15 });
  card(p, s, { x: 6.8, y: 4.0, w: 6.03, h: 1.5, fill: C.tint2, title: "amalgamation (배포 세계)", body: "SQLITE_PRIVATE static — sqlite3.c 밖으로 기호 새는 것을 차단", tY: 4.2, ts: 15 });
  band(p, s, "1주 \"생성물은 원본이 아니다\" 원칙의 실례 — 같은 코드, 다른 세계", { y: 5.75 });
  s.addNotes("계획서 가정을 실측으로 교정한 사례: 매크로의 정의는 mksqlite3c.tcl에 있다.");
}

// ---------- D3 섹션: 구조체 지도 — 필드 5개씩 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 8, title: "구조체 지도 — 필드 5개씩", bridge: "내부 헤더의 존재를 알았다", q: "연결·문장·트리는 어떤 구조체로 사나?", n: 18, total: T, weekLabel: WK });
}

// ---------- S15 struct sqlite3
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct sqlite3 — 연결 하나의 모든 것", n: 19, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.3, size: 12.5,
    header: "src/sqliteInt.h : struct sqlite3 · v3.54.1 (앞부분)",
    lines: [
      "struct sqlite3 {",
      "  sqlite3_vfs *pVfs;        /* OS Interface */",
      "  struct Vdbe *pVdbe;       /* List of active VMs */",
      "  CollSeq *pDfltColl;       /* BINARY collseq */",
      "  sqlite3_mutex *mutex;     /* Connection mutex */",
      "  Db *aDb;                  /* All backends */",
      "  int nDb;                  /* Number of backends */",
      "  u32 mDbFlags;  u64 flags; /* misc flags */",
      "  ...  /* 100여 개 필드 */",
      "};",
    ],
    hl: [0, 1, 5],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "오늘 볼 필드 5개", body: "pVfs · pVdbe · mutex ·\naDb · nDb — 나머지는 각 주차에", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.55, fill: C.tint2, title: "핵심 통찰", body: "연결 = 데이터베이스 배열(aDb)\n+ 뮤텍스 + 각종 상태", tY: 3.65, ts: 14.5 });
  band(p, s, "Db aDb[] — 연결 하나가 여러 DB(main·temp·attach)를 거느린다", { y: 5.4 });
  s.addNotes("필드 5개 규칙 시작. aDb[0]=main DB — 36장 BtreeOpen에서 재회.");
}

// ---------- S16 struct Vdbe
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct Vdbe — prepared statement의 실체", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.0, size: 12.5,
    header: "src/vdbeInt.h : struct Vdbe · v3.54.1 (앞부분)",
    lines: [
      "struct Vdbe {",
      "  sqlite3 *db;        /* The database connection */",
      "  Vdbe **ppVPrev, *pVNext;  /* Linked list of VDBEs */",
      "  Parse *pParse;      /* Parsing context */",
      "  ynVar nVar;         /* Number of entries in aVar[] */",
      "  int nMem;           /* Number of memory locations */",
      "  int nCursor;        /* Number of slots in apCsr[] */",
      "  ...",
      "};",
    ],
    hl: [0, 5, 6],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "7주의 주인공", body: "aOp[] · aMem[] · apCsr[] · pc\n— 실행기의 전부 (그때 확장)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.5, fill: C.accentSoft, title: "sqlite3_stmt = Vdbe", body: "불투명 타입의 정체 — 4장 회수", tY: 3.63, ts: 14.5 });
  band(p, s, "stmt 핸들을 잡은 손 안에는 사실 가상머신이 있다", { y: 5.15 });
  s.addNotes("nMem/nCursor가 6주 레지스터·커서 이야기의 뿌리.");
}

// ---------- S17 struct Parse
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct Parse — 파싱과 코드생성의 공유 사무실", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.0, size: 12.5,
    header: "src/sqliteInt.h : struct Parse · v3.54.1 (앞부분)",
    lines: [
      "struct Parse {",
      "  sqlite3 *db;       /* The main database structure */",
      "  char *zErrMsg;     /* An error message */",
      "  Vdbe *pVdbe;       /* An engine for executing bytecode */",
      "  int rc;            /* Return code from execution */",
      "  LogEst nQueryLoop; /* Est number of query loops */",
      "  u8 nested;         /* Nested parser/codegen calls */",
      "  ...",
      "};",
    ],
    hl: [0, 3],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: C.tint, title: "왜 공유하나", body: "AST를 다 만든 뒤 코드 생성이 아님 —\n파싱하면서 명령어를 따로 만든다 (5주)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.5, fill: C.tint2, title: "nQueryLoop", body: "플래너 비용의 씨앗 — 9주 예고", tY: 3.63, ts: 14.5 });
  band(p, s, "Prepare 안에서만 사는 짧은 목숨 — 다음 주 추적에서 직접 만난다", { y: 5.15 });
  s.addNotes("Parse.pVdbe가 만들고 있던 VM — 3주 prepare 추적과 연결.");
}

// ---------- S18 Table / Column
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct Table — 스키마의 테이블 객체", n: 22, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 2.9, size: 12.5,
    header: "src/sqliteInt.h : struct Table · v3.54.1 (앞부분)",
    lines: [
      "struct Table {",
      "  char *zName;       /* Name of the table or view */",
      "  Column *aCol;      /* Information about each column */",
      "  Index *pIndex;     /* List of SQL indexes */",
      "  char *zColAff;     /* affinity of each column */",
      "  ExprList *pCheck;  /* All CHECK constraints */",
      "  ...",
      "};",
    ],
    hl: [0, 2, 3],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "Column", body: "aCol[]의 원소 — 컬럼명·타입·\nNOT NULL 등 (6주 스키마)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.5, fill: C.tint2, title: "zName", body: "식별자 해석(lookupName)의 목적지", tY: 3.63, ts: 14.5 });
  band(p, s, "CREATE TABLE 한 번 = Table 객체 하나 + sqlite_schema 행 하나 (6주)", { y: 5.1 });
  s.addNotes("pIndex 체인 — 9주 플래너의 재료.");
}

// ---------- S19 Index
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct Index — 인덱스의 메타데이터", n: 23, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 2.9, size: 12.5,
    header: "src/sqliteInt.h : struct Index · v3.54.1 (앞부분)",
    lines: [
      "struct Index {",
      "  char *zName;         /* Name of this index */",
      "  i16 *aiColumn;       /* Which columns are used */",
      "  LogEst *aiRowLogEst; /* ANALYZE: est rows/column */",
      "  Table *pTable;       /* The SQL table being indexed */",
      "  char *zColAff;       /* affinity string */",
      "  ...",
      "};",
    ],
    hl: [2, 3],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "aiRowLogEst", body: "LogEst 통계 — 9주 비용 모델의\n입력값이 이미 구조체에", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.5, fill: C.tint2, title: "pTable", body: "인덱스는 테이블을 가리킨다", tY: 3.63, ts: 14.5 });
  band(p, s, "구조체를 먼저 보면 플래너가 무엇을 읽는지 보인다 — 9주의 복선", { y: 5.1 });
  s.addNotes("LogEst가 여기서 첫 등장 — 9주에서 산술 학습.");
}

// ---------- S20 Expr
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct Expr — 트리의 노드 하나", n: 24, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 2.9, size: 12.5,
    header: "src/sqliteInt.h : struct Expr · v3.54.1 (앞부분)",
    lines: [
      "struct Expr {",
      "  u8 op;          /* Operation performed by this node */",
      "  char affExpr;   /* affinity, or RAISE type */",
      "  u8 op2;         /* secondary opcode uses */",
      "  ...             /* pLeft, pRight, u 공용체 — 5주 */",
      "  ...",
      "};",
    ],
    hl: [0, 1],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "op = TK_*", body: "TK_PLUS · TK_EQ · TK_COLUMN …\n노드의 종류가 곧 연산", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.5, fill: C.tint2, title: "예시 쿼리", body: "a = 2 → Expr(TK_EQ) 두 개", tY: 3.63, ts: 14.5 });
  band(p, s, "다섯 구조체 중 가장 자주 만난다 — 5주 파서가 이 노드를 찍어낸다", { y: 5.1 });
  s.addNotes("pLeft/pRight/u 공용체는 5주 트리 그림에서 확장.");
}

// ---------- S21 Select
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T3", title: "struct Select — SELECT 문 하나", n: 25, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.0, size: 12.5,
    header: "src/sqliteInt.h : struct Select · v3.54.1 (앞부분)",
    lines: [
      "struct Select {",
      "  u8 op;             /* TK_UNION TK_ALL TK_INTERSECT ... */",
      "  LogEst nSelectRow; /* Estimated number of result rows */",
      "  u32 selFlags;      /* Various SF_* values */",
      "  int iLimit, iOffset; /* LIMIT & OFFSET registers */",
      "  u32 selId;         /* Unique identifier */",
      "  ExprList *pEList;  /* The fields of the result */",
      "  ...  /* pSrc, pWhere, pOrderBy ... */",
      "};",
    ],
    hl: [0, 6],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.6, fill: C.tint, title: "pEList · pSrc · pWhere", body: "결과 목록 · FROM · WHERE —\nSELECT의 뼈대 (5주 트리)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.45, w: 4.38, h: 1.5, fill: C.accentSoft, title: "op = TK_UNION…", body: "합집합 쿼리도 같은 구조체 — 설계의 절약", tY: 3.63, ts: 14.5 });
  band(p, s, "다음 주: \"SELECT b FROM t WHERE a=2\"가 바로 이 객체로 태어난다", { y: 5.15 });
  s.addNotes("구조체 6종 종료. 다음 장 포인터로 묶는다.");
}

// ---------- S22 구조체 포인터 관계 지도 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T4", title: "구조체 포인터 관계 지도 — 누가 누구를 가리키나", n: 26, total: T, weekLabel: WK });
  const box = (x, y, w, h, txt, fill, mono = true, fs = 13) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.07, fill: { color: fill }, shadow: shadow() });
    s.addText(txt, { x, y, w, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color: fill === C.prim || fill === C.primDeep ? C.white : C.primDeep, margin: 0 });
  };
  const lab = (x, y, t, w = 1.3) => s.addText(t, { x, y, w, h: 0.3, align: "center", fontFace: MONO, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
  box(1.0, 1.85, 2.5, 0.85, "Parse", C.tint);
  box(1.0, 3.6, 2.5, 0.85, "Vdbe", C.tint);
  box(5.4, 2.7, 2.5, 0.9, "sqlite3 (db)", C.primDeep);
  box(9.3, 1.85, 2.5, 0.85, "Db aDb[]", C.tint);
  box(9.3, 3.6, 2.5, 0.85, "Btree", C.tint);
  box(5.4, 4.9, 2.5, 0.8, "sqlite3_vfs", C.tint2);
  box(9.3, 5.0, 2.5, 0.8, "Table → Index", C.tint2);
  arrow(p, s, 2.25, 2.7, 2.25, 3.6, { width: 2 }); lab(1.75, 3.05, "pVdbe");
  arrow(p, s, 3.5, 4.0, 5.35, 3.35, { width: 2 }); lab(4.15, 3.9, "db");
  arrow(p, s, 3.5, 2.0, 5.35, 2.85, { width: 1.5, color: C.primMid }); lab(4.15, 2.1, "db");
  arrow(p, s, 7.9, 2.85, 9.3, 2.3, { width: 2 }); lab(8.25, 2.3, "aDb[0]");
  arrow(p, s, 10.55, 2.7, 10.55, 3.6, { width: 2 }); lab(10.7, 3.05, "pBt");
  arrow(p, s, 6.65, 3.6, 6.65, 4.9, { width: 2 }); lab(6.8, 3.95, "pVfs");
  arrow(p, s, 7.9, 3.4, 9.3, 5.2, { width: 1.5, color: C.primMid }); lab(8.3, 4.6, "aDb[].pSchema");
  band(p, s, "화살표는 전부 실제 필드 이름 — 이 지도가 3주 추적의 무대", { y: 6.1 });
  s.addNotes("지도 3요소 중 '구조체 지도'. 3주 gdb 스택에서 이 화살표를 밟는다.");
}

// ---------- S23 필드 5개 규칙
{
  const s = p.addSlide();
  frame(p, s, { block: "안쪽 계약 · 구조체", type: "T2", title: "\"필드 5개\" 규칙 — 왜 욕심을 부리지 않나", n: 27, total: T, weekLabel: WK });
  s.addText("구조체는\n필드 5개부터.", { x: MAR, y: 1.85, w: 8, h: 2.0, fontFace: F, fontSize: 42, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(p, s, [
    { lead: "struct sqlite3은 100여 필드", desc: "전부 외우면 아무것도 기억에 남지 않는다" },
    { lead: "해당 주차에 다시 만난다", desc: "Vdbe의 aOp·aMem은 7주, Parse의 nQueryLoop는 9주 — 그때 5개씩" },
    { lead: "이미 5개씩 봤다", desc: "15~21장의 6개 구조체 = 다음 12주의 전체 어휘 목록" },
  ], { y: 3.9, rowH: 0.9 });
  s.addNotes("학습 부담 분산 장치 — 강의 설계의 핵심 원칙 하나.");
}

// ---------- D4 섹션: 8계층 아키텍처 확정 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 8, title: "8계층 아키텍처 확정", bridge: "구조체들이 어떤 층에 사는지 궁금해졌다", q: "이 코드는 몇 층이며 화살표는 어느 방향인가?", n: 28, total: T, weekLabel: WK });
}

// ---------- S24 8계층 기준 그림 완성판 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T4", title: "8계층 아키텍처 — 기준 그림 확정", n: 29, total: T, weekLabel: WK });
  layerStack(p, s, { y0: 2.12 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.35, y: 1.42, w: 1.42, h: 0.44, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("확정판", { x: 11.35, y: 1.42, w: 1.42, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 12, bold: true, color: C.white, margin: 0 });
  s.addNotes("지난주 '첫인상'의 완성판. 15주 내내 이 그림의 강조판이 T1에 등장.");
}

// ---------- S25 확대 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T4", title: "확대 ① — 위 4계층: SQL이 코드가 되는 길", n: 30, total: T, weekLabel: WK });
  const rows = [
    [0, "Interface", "sqlite3_open_v2 · prepare_v2 · step", "문을 열고 SQL을 접수"],
    [1, "Tokenizer", "sqlite3GetToken", "텍스트 → 토큰"],
    [2, "Parser", "sqlite3RunParser (parse.c)", "토큰 → 트리"],
    [3, "Code Generator", "sqlite3Select · lookupName · AddOp3", "트리 → 바이트코드"],
  ];
  rows.forEach((r, i) => {
    const y = 1.7 + i * 1.13, ly = LAYERS[r[0]];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.98, rectRadius: 0.07, fill: { color: ly.c }, shadow: shadow() });
    s.addText(`${i + 1}  ${r[1]}`, { x: MAR + 0.3, y: y + 0.08, w: 3.4, h: 0.5, fontFace: F, fontSize: 16, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(r[3], { x: MAR + 0.3, y: y + 0.52, w: 3.6, h: 0.36, fontFace: F, fontSize: 11.5, color: ly.darkTx ? "3E3208" : "EAF2FB", margin: 0 });
    s.addText(r[2], { x: 4.5, y, w: 6.1, h: 0.98, valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.9, y: y + 0.29, w: 1.6, h: 0.4, rectRadius: 0.05, fill: { color: "FFFFFF" } });
    s.addText(ly.wk, { x: 10.9, y: y + 0.29, w: 1.6, h: 0.4, align: "center", valign: "middle", fontFace: F, fontSize: 11, bold: true, color: C.primDeep, margin: 0 });
  });
  band(p, s, "4~8주 담당 — 다음 주(3주)가 이 4계층을 한 번에 관통한다", { y: 6.35 });
  s.addNotes("대표 함수는 모두 다음 주 등장인물 — 예고 편성.");
}

// ---------- S26 확대 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T4", title: "확대 ② — 아래 4계층: 바이트코드가 파일을 만나는 길", n: 31, total: T, weekLabel: WK });
  const rows = [
    [4, "VDBE", "sqlite3VdbeExec", "바이트코드 실행기"],
    [5, "B-Tree", "sqlite3BtreeTableMoveto", "페이지와 셀 탐색"],
    [6, "Pager", "sqlite3PagerGet", "페이지 캐시·트랜잭션"],
    [7, "OS Interface", "unixRead (xRead)", "실제 파일 I/O"],
  ];
  rows.forEach((r, i) => {
    const y = 1.7 + i * 1.13, ly = LAYERS[r[0]];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.98, rectRadius: 0.07, fill: { color: ly.c }, shadow: shadow() });
    s.addText(`${i + 5}  ${r[1]}`, { x: MAR + 0.3, y: y + 0.08, w: 3.4, h: 0.5, fontFace: F, fontSize: 16, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(r[3], { x: MAR + 0.3, y: y + 0.52, w: 3.6, h: 0.36, fontFace: F, fontSize: 11.5, color: ly.darkTx ? "3E3208" : "EAF2FB", margin: 0 });
    s.addText(r[2], { x: 4.5, y, w: 6.1, h: 0.98, valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.9, y: y + 0.29, w: 1.6, h: 0.4, rectRadius: 0.05, fill: { color: "FFFFFF" } });
    s.addText(ly.wk, { x: 10.9, y: y + 0.29, w: 1.6, h: 0.4, align: "center", valign: "middle", fontFace: F, fontSize: 11, bold: true, color: C.primDeep, margin: 0 });
  });
  band(p, s, "9~12주 담당 — 3주 gdb 스택의 아래쪽 절반", { y: 6.35 });
  s.addNotes("아래 4계층의 대표 함수는 3주 시연 브레이크포인트와 같은 이름.");
}

// ---------- S27 계층↔파일 대응표
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T4", title: "계층 ↔ 파일 대응표 — 시험 범위표", n: 32, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["계층", "핵심 파일", "담당 주차"],
    colW: [3.3, 6.73, 2.3],
    rows: [
      ["① Interface", "main.c · legacy.c · vdbeapi.c · shell.c", "2~3주"],
      ["② Tokenizer", "tokenize.c · keywordhash.h (mkkeywordhash 생성)", "4주"],
      ["③ Parser", "parse.y → parse.c (Lemon 생성) · tool/lemon.c", "5주"],
      ["④ Code Generator", "build.c · resolve.c · select.c · expr.c · where.c · func.c · vtab.c", "6·8·9·13주"],
      ["⑤ VDBE", "vdbe.c · vdbeaux.c · vdbemem.c · opcodes.h (mkopcodeh 생성)", "7주"],
      ["⑥ B-Tree", "btree.c · btreeInt.h · 파일 포맷 문서", "10주"],
      ["⑦ Pager", "pager.c · wal.c · pcache.c · pcache1.c", "11주"],
      ["⑧ OS Interface (VFS)", "os.c · os_unix.c · ext/misc/vfstrace.c", "12주"],
    ],
    rowH: 0.52, fs: 12,
  });
  band(p, s, "표 속 파일이 곧 강의 목차 — 이 표는 매주 T1에 축소 재등장한다", { y: 6.35 });
  s.addNotes("원문 설계서의 대응표 그대로. 인쇄 배포용.");
}

// ---------- S28 진입 함수 표
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T4", title: "계층별 진입 함수 — 이름 8개면 길이 보인다", n: 33, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["계층", "진입 함수", "만나는 주"],
    colW: [3.3, 6.03, 3.0],
    rows: [
      ["① Interface", "sqlite3_open_v2()", "오늘"],
      ["② Tokenizer", "sqlite3GetToken()", "3주 예고 → 4주"],
      ["③ Parser", "sqlite3RunParser()", "3주 예고 → 5주"],
      ["④ Code Generator", "sqlite3Select()", "3주 예고 → 6주"],
      ["⑤ VDBE", "sqlite3VdbeExec()", "3주 예고 → 7주"],
      ["⑥ B-Tree", "sqlite3BtreeTableMoveto()", "3주 예고 → 10주"],
      ["⑦ Pager", "sqlite3PagerGet()", "3주 예고 → 11주"],
      ["⑧ VFS", "unixRead()", "3주 예고 → 12주"],
    ],
    rowH: 0.52, fs: 12,
  });
  band(p, s, "\"3주 예고\" = 다음 주에 이 8개 이름을 스택으로 한 번씩 밟는다", { y: 6.35 });
  s.addNotes("3주 시연의 브레이크포인트 5개가 이 표에서 나옴.");
}

// ---------- S29 색 규칙
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T2", title: "색 규칙 확정 — 앞으로 14주의 공용 언어", n: 34, total: T, weekLabel: WK });
  LAYERS.forEach((ly, i) => {
    const x = MAR + (i % 4) * 3.12, y = 1.75 + Math.floor(i / 4) * 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 1.55, rectRadius: 0.08, fill: { color: ly.c }, shadow: shadow() });
    s.addText(`${i + 1} ${ly.n}`, { x: x + 0.2, y: y + 0.22, w: 2.55, h: 0.45, fontFace: F, fontSize: 15, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", margin: 0 });
    s.addText(ly.wk, { x: x + 0.2, y: y + 0.72, w: 2.55, h: 0.35, fontFace: F, fontSize: 12, bold: true, color: ly.darkTx ? "4A3B0A" : "FFE3B0", margin: 0 });
    s.addText(ly.f.split(" · ")[0], { x: x + 0.2, y: y + 1.08, w: 2.55, h: 0.32, fontFace: MONO, fontSize: 10.5, color: ly.darkTx ? "3E3208" : "EAF2FB", margin: 0 });
  });
  band(p, s, "다이어그램·EXPLAIN 표·코드 하이라이트까지 전부 이 8색 — 계층이 보이면 색이 보인다", { y: 5.55 });
  s.addNotes("디자인 규칙이 아니라 의미 규칙 — 수업 내내 색이 곧 위치.");
}

// ---------- S30 SQL 통과 표시판
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T2", title: "SQL 한 줄이 8계층을 지난다", n: 35, total: T, weekLabel: WK });
  layerStack(p, s, { y0: 2.0, compact: true });
  band(p, s, "위 → 아래 단방향 한 번 — 다음 주에 이 길을 실제로 걷는다", { y: 6.5 });
  s.addNotes("기준 그림의 '통과판'. 컴팩트 버전은 이후 각 주 T1에도 활용.");
}

// ---------- S31 단방향 호출 규칙
{
  const s = p.addSlide();
  frame(p, s, { block: "8계층", type: "T2", title: "호출은 단방향 — 아래 계층은 위를 모른다", n: 36, total: T, weekLabel: WK });
  const bx = 3.2, bw = 3.4;
  [["⑤ VDBE", LAYERS[4]], ["⑥ B-Tree", LAYERS[5]], ["⑦ Pager", LAYERS[6]]].forEach((b, i) => {
    const y = 1.8 + i * 1.35;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y, w: bw, h: 1.0, rectRadius: 0.08, fill: { color: b[1].c }, shadow: shadow() });
    s.addText(b[0], { x: bx, y, w: bw, h: 1.0, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: b[1].darkTx ? "241D04" : "FFFFFF", margin: 0 });
    if (i < 2) arrow(p, s, bx + bw / 2, y + 1.02, bx + bw / 2, y + 1.33, { width: 3 });
  });
  s.addShape(p.shapes.LINE, { x: 8.2, y: 2.0, w: 0, h: 3.4, line: { color: "D2372F", width: 3, beginArrowType: "triangle" } });
  s.addShape(p.shapes.LINE, { x: 7.85, y: 3.45, w: 0.7, h: 0.5, line: { color: "D2372F", width: 3.5 } });
  s.addShape(p.shapes.LINE, { x: 7.85, y: 3.95, w: 0.7, h: -0.5, line: { color: "D2372F", width: 3.5 } });
  s.addText("pager가 vdbe를 부를 방법은 없다\n— 심볼·헤더·개념 전부 아래로만", { x: 8.6, y: 2.9, w: 4.2, h: 1.0, fontFace: F, fontSize: 14, bold: true, color: "D2372F", margin: 0 });
  card(p, s, { x: 8.6, y: 4.3, w: 4.2, h: 1.35, fill: C.tint2, title: "그래서 안전하다", body: "위를 바꿔도 아래는 영향 0 — 계층의 계약", tY: 4.5, ts: 14 });
  band(p, s, "예외는 콜백뿐 (xSFunc·xBestIndex…) — 8주·13주의 확장점", { y: 6.0 });
  s.addNotes("단방향 원칙 + 콜백 예고. include 그림(13장)과 짝.");
}

// ---------- D5 섹션: 첫 추적 — open 하나를 끝까지 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 8, title: "첫 추적 — open 하나를 끝까지", bridge: "지도(색·계층·함수 8개)가 완성됐다", q: "지도 위에서 실제 호출은 어떻게 흐르나?", n: 37, total: T, weekLabel: WK });
}

// ---------- S32 open 추적 개관 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "추적 시작 — open 하나를 끝까지", n: 38, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.4, y: 1.75, w: 4.5, h: 0.9, rectRadius: 0.08, fill: { color: LAYERS[0].c }, shadow: shadow() });
  s.addText("sqlite3_open_v2()", { x: 4.4, y: 1.75, w: 4.5, h: 0.9, align: "center", valign: "middle", fontFace: MONO, fontSize: 15, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 6.65, 2.68, 6.65, 3.15, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.4, y: 3.18, w: 4.5, h: 0.9, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
  s.addText("openDatabase()", { x: 4.4, y: 3.18, w: 4.5, h: 0.9, align: "center", valign: "middle", fontFace: MONO, fontSize: 15, bold: true, color: C.white, margin: 0 });
  const subs = [
    ["sqlite3ParseUri → vfs_find", LAYERS[7], "35장"],
    ["sqlite3BtreeOpen", LAYERS[5], "36장"],
    ["RegisterPerConnection…", LAYERS[3], "37장"],
    ["mutex · collation 등", null, "38장"],
  ];
  subs.forEach((sb, i) => {
    const x = 0.7 + i * 3.05;
    arrow(p, s, 6.65 - (1.5 - i) * 0.9, 4.1, x + 1.32, 4.75, { color: C.primMid, width: 1.5 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.8, w: 2.85, h: 1.0, rectRadius: 0.07, fill: { color: sb[1] ? sb[1].c : C.tint2 } });
    s.addText([
      { text: sb[0], options: { fontFace: MONO, fontSize: 11, bold: true, color: sb[1] ? (sb[1].darkTx ? "241D04" : "FFFFFF") : C.primDeep, breakLine: true } },
      { text: sb[2], options: { fontFace: F, fontSize: 10.5, color: sb[1] ? (sb[1].darkTx ? "3E3208" : "EAF2FB") : C.muted } },
    ], { x: x + 0.15, y: 4.8, w: 2.55, h: 1.0, align: "center", valign: "middle", margin: 0 });
  });
  band(p, s, "T5 규격 첫 실전 — 왼쪽 스택, 오른쪽 발죽. 이 틀이 3~14주의 추적 표준", { y: 6.15 });
  s.addNotes("개관 그래프. 시연(clangd/cflow)으로 이 그림을 확인하는 게 오늘 시연 목표.");
}

// ---------- S33 open_v2 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "① sqlite3_open_v2 — 8줄짜리 문지기", n: 39, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_open_v2", "openDatabase"],
    cur: 0,
    header: "src/main.c : sqlite3_open_v2 · v3.54.1",
    lines: [
      "int sqlite3_open_v2(",
      "  const char *filename,  /* Database filename (UTF-8) */",
      "  sqlite3 **ppDb,        /* OUT: SQLite db handle */",
      "  int flags,             /* Flags */",
      "  const char *zVfs       /* Name of VFS module to use */",
      "){",
      "  return openDatabase(filename, ppDb,",
      "                      (unsigned int)flags, zVfs);",
      "}",
    ],
    hl: [6, 7],
    note: "하는 일이라골 일감을 openDatabase에 넘기는 것 — 공개 문(문자)과 실제 문(구현)의 분리",
  });
  s.addNotes("main.c 3760행 실측. 래퍼 패턴의 전형.");
}

// ---------- S34 openDatabase ① (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "② openDatabase ① — 연결 객체 할당", n: 40, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_open_v2", "openDatabase"],
    cur: 1,
    header: "src/main.c : openDatabase · v3.54.1",
    lines: [
      "static int openDatabase(",
      "  const char *zFilename, sqlite3 **ppDb,",
      "  unsigned int flags, const char *zVfs",
      "){",
      "  sqlite3 *db;   /* handle */",
      "  ...",
      "  /* Allocate the sqlite data structure */",
      "  db = sqlite3MallocZero( sizeof(sqlite3) );",
      "  if( db==0 ) goto opendb_out;",
      "  db->mutex = sqlite3MutexAlloc(SQLITE_MUTEX_RECURSIVE);",
      "  ...",
      "}",
    ],
    hl: [7, 9],
    note: "struct sqlite3가 여기 태어난다 (15장) — 뮤텍스까지 달고 나온다",
  });
  s.addNotes("3450행 할당 실측. 0이면 goto opendb_out — 에러 경로 통일 패턴.");
}

// ---------- S35 VFS 선택 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "③ openDatabase ② — VFS 선택", n: 41, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_open_v2", "openDatabase", "sqlite3ParseUri", "sqlite3_vfs_find"],
    cur: 3,
    header: "src/main.c · v3.54.1",
    lines: [
      "/* openDatabase 안 (3627행) */",
      "rc = sqlite3ParseUri(zVfs, zFilename, &flags,",
      "                     &db->pVfs, &zOpen, &zErrMsg);",
      "",
      "/* sqlite3ParseUri 안 (3351행) */",
      "*ppVfs = sqlite3_vfs_find(zVfs);",
      "assert( db->pVfs!=0 );   /* openDatabase 3635행 */",
    ],
    hl: [5],
    note: "VFS는 이름으로 찾아 연결에 박는다 — 12주에 이 테이블을 갈아끼운다",
  });
  s.addNotes("두 함수를 한 장에 — URI 파싱과 vfs_find의 실제 협업.");
}

// ---------- S36 BtreeOpen (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "④ openDatabase ③ — main DB 열기", n: 42, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_open_v2", "openDatabase", "sqlite3BtreeOpen"],
    cur: 2,
    header: "src/main.c : openDatabase 3643행 · v3.54.1",
    lines: [
      "rc = sqlite3BtreeOpen(db->pVfs, zOpen, db,",
      "                      &db->aDb[0].pBt, 0,",
      "                      flags | SQLITE_OPEN_MAIN_DB);",
      "",
      "// db->aDb[0] = main DB",
      "// struct Db { char *zDbSName; Btree *pBt;",
      "//              Schema *pSchema; ... };",
    ],
    hl: [0, 1, 2],
    note: "aDb[0].pBt — 15장 구조체 지도의 화살표 그대로 (B-Tree 본체는 10주)",
  });
  s.addNotes("Db 구조체도 실측 인용. 22장 관계 지도와 연결.");
}

// ---------- S37 함수 등록 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "⑤ openDatabase ④ — 내장 함수 등록", n: 43, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_open_v2", "openDatabase", "RegisterPerConnection…"],
    cur: 2,
    header: "src/main.c : openDatabase 3678행 · v3.54.1",
    lines: [
      "sqlite3RegisterPerConnectionBuiltinFunctions(db);",
      "",
      "// abs · length · date … 이 순간",
      "//   연결의 함수 해시에 들어간다",
      "// 8주에 우리 hello()가 같은 해시에",
      "//   들어간다 — 이 한 줄이 곧 확장점",
    ],
    hl: [0],
    note: "열자마자 SQL 함수가 사용 가능한 이유 — 8주 함수 추가 시연의 접착면",
  });
  s.addNotes("8주 hello 시연의 뿌리 슬라이드.");
}

// ---------- S38 나머지 훑기 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "⑥ openDatabase ⑤ — 나머지는 훑기로", n: 44, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3_open_v2", "openDatabase"],
    cur: 1,
    header: "openDatabase 나머지 단계 (훑기 목록)",
    lines: [
      "sqlite3HashInit(&db->aFunc)     함수 해시 준비",
      "sqlite3SetDefaultCollation      기본 정렬 규칙",
      "sqlite3AutoLoadExtensions       자동 확장",
      "sqlite3BusyHandler              바쁠 때 콜백",
      "openDatabase 리턴 SQLITE_OK     연결 완료",
    ],
    hl: [4],
    note: "지도가 있으면 \"안 읽을 목록\"도 확실해 진다 — 이것이 훑기다",
  });
  s.addNotes("훑기 목록은 개념 요약(함수명은 실재). 전부 후속 주차에 등장.");
}

// ---------- S39 스택 정리 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적", type: "T5", title: "정리 — 열기만 해도 4계층을 지난다", n: 45, total: T, weekLabel: WK });
  const lit = [0, 3, 5, 7];
  LAYERS.forEach((ly, i) => {
    const y = 1.75 + i * 0.6, on = lit.includes(i);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.0, y, w: 7.3, h: 0.5, rectRadius: 0.05, fill: { color: on ? ly.c : C.tint }, line: on ? undefined : { color: C.line, width: 1 } });
    s.addText(`${i + 1} ${ly.n}`, { x: 1.25, y, w: 6.8, h: 0.5, valign: "middle", fontFace: F, fontSize: 14, bold: on, color: on ? (ly.darkTx ? "241D04" : "FFFFFF") : C.muted, margin: 0 });
  });
  const crossed = [["① Interface", "sqlite3_open_v2 · openDatabase", 0], ["⑧ VFS", "sqlite3_vfs_find", 7], ["⑥ B-Tree", "sqlite3BtreeOpen", 5], ["④ CodeGen", "함수 등록 (8주 접착면)", 3]];
  s.addText("오늘 지나간 4계층", { x: 9.0, y: 1.45, w: 3.8, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  crossed.forEach((c2, i) => {
    const y = 1.85 + i * 1.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.0, y, w: 3.83, h: 1.0, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: LAYERS[c2[2]].c, width: 1.5 } });
    s.addText([
      { text: c2[0], options: { fontFace: F, fontSize: 12.5, bold: true, color: C.primDeep, breakLine: true } },
      { text: c2[1], options: { fontFace: MONO, fontSize: 10.5, color: C.muted } },
    ], { x: 9.2, y, w: 3.5, h: 1.0, valign: "middle", margin: 0 });
  });
  band(p, s, "SQL도 없이 이미 4개 — 나머지 4개는 쿼리가 들어간 다음의 이야기 (3주)", { y: 6.55 });
  s.addNotes("4계층 점등 그림. 우측 카드가 통과 증표.");
}

// ---------- S40 방법론 회수
{
  const s = p.addSlide();
  frame(p, s, { block: "open 추적 · 정리", type: "T2", title: "방법론 회수 — 지도가 있으니 스택이 읽힌다", n: 46, total: T, weekLabel: WK });
  const steps = [["지도", "완료 — 오늘", true], ["진입점", "다음 주", false], ["계층", "4~12주", false], ["변경", "4주부터 시연", false]];
  const bw = 2.78, y0 = 2.2, bh = 2.0;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + 0.44);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: st[2] ? C.prim : C.tint }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.2, y: y0 + 0.25, w: bw - 0.4, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: st[2] ? C.white : C.text, margin: 0 });
    s.addText(st[1], { x: x + 0.2, y: y0 + 0.85, w: bw - 0.4, h: 0.4, fontFace: F, fontSize: 14, bold: true, color: st[2] ? "FFC46B" : C.primDeep, margin: 0 });
    if (i < 3) arrow(p, s, x + bw + 0.05, y0 + bh / 2, x + bw + 0.39, y0 + bh / 2, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "33~38장이 왜 읽혔나", desc: "main.c·btree.c·os.c가 어느 층인지 알았기 때문 — 지도가 없으면 스택은 전화번호부다" },
  ], { y: 4.75, rowH: 0.85 });
  s.addNotes("1주 5장 그림의 회수. 다음 주 진입점 = SELECT 한 줄.");
}

// ---------- D6 섹션: 규모와 스타일 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 8, title: "규모와 스타일", bridge: "open 경로 4계층을 직접 밟았다", q: "나머지 20만 줄은 무엇으로 읽는가?", n: 47, total: T, weekLabel: WK });
}

// ---------- S41 Top 10 (table)
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T2", title: "코드 규모 감각 — src/ 줄 수 Top 10", n: 48, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["파일", "줄 수", "만나는 주"],
    colW: [5.4, 2.6, 4.33],
    rows: [
      ["btree.c", "11,658", "10주"],
      ["test1.c (테스트 하네스)", "9,691", "—"],
      ["vdbe.c", "9,573", "7주"],
      ["select.c", "9,127", "6주"],
      ["os_unix.c", "8,589", "12주"],
      ["where.c", "7,913", "9주"],
      ["pager.c", "7,910", "11주"],
      ["expr.c", "7,848", "6주"],
      ["json.c", "5,914", "13주"],
      ["build.c", "5,892", "6주"],
    ],
    rowH: 0.44, fs: 12.5,
  });
  s.addText("version-3.54.1 실측 · src/*.c 기준", { x: MAR, y: 6.5, w: 5, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("10위권 전부 강의 등장인물 — 큰 파일이 곧 핵심이라는 증거.");
}

// ---------- S42 규모의 의미
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T2", title: "큰 파일이 곧 핵심 — 읽기 전략이 달라진다", n: 49, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "왜 btree.c가 1위인가", desc: "페이지 관리·균형·잠금까지 다 들고 있음 — 10주에 섹션별로 쪼개 읽는다" },
    { lead: "큰 파일은 장(章)으로 읽는다", desc: "섹션 주석이 목차 — 발죽도 섹션 단위로" },
    { lead: "작은 파일은 통째로", desc: "func.c·tokenize.c는 정돈 과제로 소화" },
  ], { rowH: 1.25 });
  band(p, s, "전체가 아니라 '경로'를 읽는다 — 방법론 4단계가 크기를 이기는 법", { y: 5.6 });
  s.addNotes("전략 슬라이드 — 정독/훑기 구분(1주 7장)의 확장.");
}

// ---------- S43 UNUSED_PARAMETER (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T3", title: "UNUSED_PARAMETER — 경고를 달래는 관용구", n: 50, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.4, size: 13,
    header: "src/sqliteInt.h : 1356행 · v3.54.1",
    lines: [
      "#define UNUSED_PARAMETER(x)  (void)(x)",
      "#define UNUSED_PARAMETER2(x,y) UNUSED_PARAMETER(x),UNUSED_PARAMETER(y)",
    ],
    hl: [0],
    note: "인터페이스 고정 때문에 안 쓰는 인자 — 캐스트 한 줄로 침묵시킨다",
  });
  rows3(p, s, [
    { lead: "왜 필요한가", desc: "API 시그니처는 못 바꾸고 경고는 끄고 싶은 경우 — 인터페이스 안정성의 대가" },
  ], { y: 3.9, rowH: 0.85 });
  s.addNotes("첫 매크로 발죽 — 이후 3개는 더 흥미롭다.");
}

// ---------- S44 ALWAYS/NEVER (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T3", title: "ALWAYS / NEVER — 커버리지를 설계하는 매크로", n: 51, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.5, size: 13,
    header: "src/sqliteInt.h : 563-566행 · v3.54.1",
    lines: [
      "/* 출시 빌드 */",
      "# define ALWAYS(X)      (1)",
      "# define NEVER(X)       (0)",
      "/* 디버그 빌드 */",
      "# define ALWAYS(X)      ((X)?1:(assert(0),0))",
      "# define NEVER(X)       ((X)?(assert(0),1):0)",
    ],
    hl: [4, 5],
    note: "출시에선 상수, 디버그에선 단언 — \"절대 일어나지 않는다\"를 검증에 끼워 넣는다",
  });
  card(p, s, { x: MAR, y: 4.75, w: 6.0, h: 1.3, fill: C.tint2, title: "14주에 회수", body: "MC/DC 커버리지 측정의 표적 — 1주 약속 이행", tY: 4.95, ts: 15 });
  card(p, s, { x: 6.8, y: 4.75, w: 6.03, h: 1.3, fill: C.tint2, title: "우리 빌드에선?", body: "SQLITE_DEBUG라 단언 활성 — 켜져 있다", tY: 4.95, ts: 15 });
  s.addNotes("이중 정의가 백미 — 같은 매크로가 두 세계에서 다르게 산다.");
}

// ---------- S45 testcase (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T3", title: "testcase() — 경계가 실행되었음을 증명", n: 52, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.6, size: 13,
    header: "src/sqliteInt.h : 509행 · v3.54.1",
    lines: [
      "# define testcase(X)  if( X ){ sqlite3CoverageCounter",
      "                       += (unsigned)__LINE__; }",
    ],
    hl: [0],
    note: "조건이 참인 경로가 실제 실행됐는지 줄 번호로 기록 — 커버리지 계기판",
  });
  rows3(p, s, [
    { lead: "1주 10장 회수", desc: "where.c에서 봤던 그 한 줄의 정체 — 경계 케이스마다 심어둔다" },
  ], { y: 4.0, rowH: 0.85 });
  s.addNotes("14주 본무대 예고 유지.");
}

// ---------- S46 DbMallocZero (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T3", title: "sqlite3DbMallocZero — 할당도 연결을 통해", n: 53, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.2, size: 13.5,
    header: "src/sqliteInt.h : 4817행 · v3.54.1",
    lines: [
      "void *sqlite3DbMallocZero(sqlite3*, u64);",
    ],
    hl: [0],
    note: "첫 인자가 연결(db) — malloc이 아니라 \"연결에게\" 요청한다",
  });
  card(p, s, { x: MAR, y: 3.5, w: 6.0, h: 1.6, fill: C.tint, title: "0으로 초기화", body: "MallocZero — 새 객체가 곧바로 유효 (NULL 필드 체크 가능)", tY: 3.7, ts: 15 });
  card(p, s, { x: 6.8, y: 3.5, w: 6.03, h: 1.6, fill: C.tint2, title: "왜 db를 거치나", body: "다음 장 — 연결 단위 회수를 위해", tY: 3.7, ts: 15 });
  s.addNotes("46→47 연속 세트.");
}

// ---------- S47 연결 단위 해제
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T2", title: "할당의 규칙 — 연결이 죽으면 전부 돌아간다", n: 54, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.4, y: 1.85, w: 4.5, h: 0.95, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
  s.addText("sqlite3 (db)", { x: 4.4, y: 1.85, w: 4.5, h: 0.95, align: "center", valign: "middle", fontFace: MONO, fontSize: 16, bold: true, color: C.white, margin: 0 });
  ["Table", "Index", "Expr 트리", "Vdbe"].forEach((t, i) => {
    const x = 0.6 + i * 1.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.6, w: 1.8, h: 0.85, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.primMid, width: 1 } });
    s.addText(t, { x, y: 3.6, w: 1.8, h: 0.85, align: "center", valign: "middle", fontFace: F, fontSize: 13, bold: true, color: C.primDeep, margin: 0 });
    arrow(p, s, 6.65, 2.83, x + 0.9, 3.56, { color: C.primMid, width: 1.25 });
  });
  s.addText("…그 외 연결 소유물 전부", { x: 0.6, y: 4.7, w: 7.6, h: 0.32, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  card(p, s, { x: 8.6, y: 3.35, w: 4.23, h: 1.7, fill: C.accentSoft, title: "close(db) 한 번", body: "연결이 꺼지면 소유물 전부 회수 — 부분 해제 실수의 원천 차단", tY: 3.55, ts: 14 });
  band(p, s, "lookaside 풀까지 — 메모리 관리 전략이 곧 API 설계 (0개의 누수)", { y: 5.85 });
  s.addNotes("소유권 모델 — 15장 struct sqlite3의 '상태' 이야기 완결.");
}

// ---------- S48 스타일 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 · 스타일", type: "T2", title: "스타일 요약 — 오늘 본 관용구 4종", n: 55, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["관용구", "뜻", "회수"],
    colW: [4.3, 5.53, 2.5],
    rows: [
      ["UNUSED_PARAMETER(x)", "안 쓰는 인자 침묵", "—"],
      ["ALWAYS / NEVER", "불가능을 단언(디버그)", "14주"],
      ["testcase(X)", "경계 실행 기록", "14주"],
      ["sqlite3DbMallocZero(db,…)", "연결 단위 할당·회수", "각주 계속"],
    ],
    rowH: 0.6,
  });
  band(p, s, "발죽의 각주가 곧 다음 약속 — 강의의 연결 고리", { y: 5.3 });
  s.addNotes("1~12주 각주 마킹 규칙(부록 C) 회수.");
}

// ---------- D7 섹션: amalgamation 두 세계 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 7, of: 8, title: "amalgamation 두 세계", bridge: "원본(분리 트리)의 세계에 익숙해졌다", q: "배포 세계(한 파일 27만 줄)는 왜 존재하나?", n: 56, total: T, weekLabel: WK });
}

// ---------- S49 amalgamation이란
{
  const s = p.addSlide();
  frame(p, s, { block: "amalgamation", type: "T2", title: "amalgamation — src/ 전체를 파일 하나로", n: 57, total: T, weekLabel: WK });
  s.addText("271,131", { x: MAR, y: 1.75, w: 6.4, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("줄 — sqlite3.c 한 파일 (version-3.54.1 실측)", { x: MAR + 0.05, y: 3.1, w: 6.4, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "src/ 150개 파일의 합체", desc: "헤더 병합·중복 제거 — 사람이 읽기 위한 것이 아니다" },
    { lead: "배포의 단위", desc: "sqlite3.c + sqlite3.h 두 파일이면 어디서든 빌드 — 1주 원칙의 세계" },
  ], { x: 7.0, y: 1.85, w: 5.8, rowH: 1.35 });
  band(p, s, "mksqlite3c.tcl(518줄 Tcl)이 이 합체를 수행한다 — 다음 장", { y: 5.0 });
  s.addNotes("1주 34장의 확장. 271,131은 이번에도 실측값.");
}

// ---------- S50 mksqlite3c 동작 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "amalgamation", type: "T2", title: "mksqlite3c.tcl — 합체기계의 4단계", n: 58, total: T, weekLabel: WK });
  const st = [["원본", "src/*.c·.h\n약 150개", C.tint2], ["순서표", "스크립트 안의\n파일 순서 목록", C.tint], ["전처리", "include 제거\n주석·공백 정리", C.tint], ["합체", "SQLITE_PRIVATE static\n심며 결합", C.accentSoft]];
  const bw = 2.78, y0 = 2.1, bh = 2.2;
  st.forEach((t, i) => {
    const x = MAR + i * (bw + 0.44);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: t[2] }, shadow: shadow() });
    s.addText(t[0], { x: x + 0.2, y: y0 + 0.2, w: bw - 0.4, h: 0.45, fontFace: F, fontSize: 18, bold: true, color: C.primDeep, margin: 0 });
    s.addText(t[1], { x: x + 0.2, y: y0 + 0.75, w: bw - 0.4, h: 1.2, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 3) arrow(p, s, x + bw + 0.05, y0 + bh / 2, x + bw + 0.39, y0 + bh / 2, { width: 3 });
  });
  arrow(p, s, 11.5, y0 + bh + 0.05, 11.5, y0 + bh + 0.4, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.6, y: 4.75, w: 3.2, h: 0.9, rectRadius: 0.08, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("sqlite3.c  271,131줄", { x: 9.6, y: 4.75, w: 3.2, h: 0.9, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.white, margin: 0 });
  band(p, s, "14장의 SQLITE_PRIVATE가 3단계에서 심어진다 — 생성기가 세계를 바꾼다", { y: 6.05 });
  s.addNotes("4단계 그림 + 결과물 카드.");
}

// ---------- S51 왜 한 파일인가
{
  const s = p.addSlide();
  frame(p, s, { block: "amalgamation", type: "T2", title: "왜 하나로 합치나 — 실용적 이유 3가지", n: 59, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "컴파일러 최적화 단위", desc: "파일 경계를 넘는 인라인·상수 전파 — 속도가 실제로 빠르다" },
    { lead: "배포의 단순함", desc: "파일 2개 복사면 끝 — 빌드 시스템과의 전쟁이 없다" },
    { lead: "검증의 단일 대상", desc: "TH3 등 하네스가 항상 같은 단일 파일을 시험한다" },
  ], { rowH: 1.25 });
  band(p, s, "\"어떤 환경에서든 같은 코드가 같은 결과를\" — SQLite의 배포 철학", { y: 5.6 });
  s.addNotes("성능·배포·검증 3축.");
}

// ---------- S52 수업에서 안 쓰는 이유
{
  const s = p.addSlide();
  frame(p, s, { block: "amalgamation", type: "T2", title: "그런데 수업은 분리 트리로 — 두 세계 비교", n: 60, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 6.0, h: 3.2, fill: C.tint, title: "분리 트리 (수업)", ts: 17, tY: 2.0 });
  [["파일 경로가 실재한다", "btree.c가 곧 10주 교재"],
   ["파일·함수 단위 편집", "8주 시연 diff가 정확히 보임"],
   ["기호가 그대로 노출", "clangd·gdb가 잘 작동"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.primDeep, breakLine: true } },
      { text: r[1], options: { fontSize: 12, color: C.muted, breakLine: i < 2 } },
    ], { x: MAR + 0.3, y: 2.7 + i * 0.78, w: 5.4, h: 0.78, fontFace: F, margin: 0 });
  });
  card(p, s, { x: 6.8, y: 1.8, w: 6.03, h: 3.2, fill: C.tint2, title: "amalgamation (배포)", ts: 17, tY: 2.0 });
  [["271,131줄 한 파일", "편집기조차 숨찬다"],
   ["위치 정보가 뭉개진다", "발죽 규칙(파일:함수)이 무의미"],
   ["SQLITE_PRIVATE로 은닉", "기호 사라짐 — 14장"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.text, breakLine: true } },
      { text: r[1], options: { fontSize: 12, color: C.muted, breakLine: i < 2 } },
    ], { x: 7.1, y: 2.7 + i * 0.78, w: 5.5, h: 0.78, fontFace: F, margin: 0 });
  });
  band(p, s, "같은 코드 — 읽는 목적이 다르면 세계가 다르다", { y: 5.5 });
  s.addNotes("비교 카드 마무리.");
}

// ---------- S53 분리 트리가 원본
{
  const s = p.addSlide();
  frame(p, s, { block: "amalgamation", type: "T2", title: "분리 트리가 원본이다", n: 61, total: T, weekLabel: WK });
  s.addText("git 트리에는\nparse.c가 없다.", { x: MAR, y: 1.85, w: 9, h: 2.0, fontFace: F, fontSize: 42, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(p, s, [
    { lead: "버전 관리의 대상", desc: "커밋되는 건 parse.y·mkkeywordhash.c — 생성물은 아니다" },
    { lead: "수정도 원본에서", desc: "4주 시연은 mkkeywordhash.c를 고친다 — keywordhash.h가 아니라" },
  ], { y: 4.0, rowH: 0.95 });
  band(p, s, "1주 \"생성된 파일은 손대지 않는다\" — 이제 그 이유를 구조로 안다", { y: 5.95 });
  s.addNotes("1주 36장과 33~38장을 잇는 다리.");
}

// ---------- S54 주간 요약
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T2", title: "지도 완성 — 세 가지", n: 62, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.85, w: 3.95, h: 2.7, fill: C.tint, title: "밖", ts: 24, tY: 2.1 });
  s.addText("sqlite3.h", { x: MAR + 0.25, y: 2.75, w: 3.4, h: 0.4, fontFace: MONO, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  s.addText("불투명 타입 4개\nAPI 8개\n주석 = 계약서", { x: MAR + 0.25, y: 3.3, w: 3.4, h: 1.1, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  card(p, s, { x: 4.69, y: 1.85, w: 3.95, h: 2.7, fill: C.tint, title: "안", ts: 24, tY: 2.1 });
  s.addText("sqliteInt.h", { x: 4.94, y: 2.75, w: 3.4, h: 0.4, fontFace: MONO, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  s.addText("구조체 6종 (필드 5개씩)\n포인터 관계 지도\n할당은 연결 단위", { x: 4.94, y: 3.3, w: 3.4, h: 1.1, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  card(p, s, { x: 8.88, y: 1.85, w: 3.95, h: 2.7, fill: C.tint, title: "계층", ts: 24, tY: 2.1 });
  s.addText("8계층 기준 그림", { x: 9.13, y: 2.75, w: 3.4, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  s.addText("단방향 호출\n색 규칙 8색 확정\n진입 함수 8개", { x: 9.13, y: 3.3, w: 3.4, h: 1.1, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  band(p, s, "이제 진입점이다 — 다음 주, SELECT 한 줄을 이 지도 위에 얹는다", { y: 5.15 });
  s.addNotes("지도 3요소 카드 — 62장에서 재생.");
}

// ---------- D8 섹션: 실증과 마무리 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 8, of: 8, title: "실증과 마무리", bridge: "두 세계의 경계까지 그렸다", q: "오늘의 지도가 실제 그래프와 일치하는가?", n: 63, total: T, weekLabel: WK });
}

// ---------- S55 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 — open 호출 그래프를 눈으로", n: 64, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: 32장 개관 그래프(open_v2 → openDatabase → …)를 도구로 확인한다", ts: 16, tY: 1.95 });
  card(p, s, { x: MAR, y: 2.95, w: 6.0, h: 1.75, fill: C.tint2, title: "흐름", body: "① clangd 호출 계층 뷰\n② cflow 텍스트 출력 — 두 도구, 같은 그래프", tY: 3.15, ts: 15 });
  card(p, s, { x: 6.8, y: 2.95, w: 6.03, h: 1.75, fill: C.tint2, title: "준비", body: "week02.sh · clangd 세팅(1주 유인물)\namalgamation 빌드 1회 — cflow용", tY: 3.15, ts: 15 });
  band(p, s, "돌아와서 할 질문: \"그래프가 32장과 어디서 만나나?\"", { y: 5.05 });
  s.addNotes("두 도구 비교가 포인트 — 도구마다 다르게 보이지만 구조는 하나.");
}

// ---------- S56 시연 ① clangd (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ① — clangd 호출 계층", n: 65, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.15,
    lines: [
      "$ vim src/main.c          # 커서: sqlite3_open_v2 위",
      ":LspCallHierarchy          # clangd — outgoing calls",
    ],
  });
  codePanel(p, s, {
    y: 3.2, h: 2.15, size: 12,
    header: "예상 뷰 (구조) — clangd 호출 계층",
    lines: [
      "sqlite3_open_v2",
      " └─ openDatabase",
      "     ├─ sqlite3ParseUri → sqlite3_vfs_find",
      "     ├─ sqlite3BtreeOpen",
      "     └─ sqlite3RegisterPerConnection…",
    ],
    hl: [1],
    note: "32장 개관과 동일 — 도구 화면은 시연에서만, 슬라이드는 구조만",
  });
  s.addNotes("도구 화면 금지 원칙: 슬라이드엔 구조 트리만.");
}

// ---------- S57 시연 ② cflow (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "시연 ② — cflow 텍스트 대조", n: 66, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.15,
    lines: [
      "$ cflow --main=sqlite3_open_v2 -d2 sqlite3.c   # amalgamation",
    ],
  });
  codePanel(p, s, {
    y: 3.2, h: 2.35, size: 12,
    header: "예상 출력 (구조) — cflow 2단계",
    lines: [
      "sqlite3_open_v2() <main> ()",
      "  openDatabase() {}",
      "    sqlite3ParseUri() {}",
      "      sqlite3_vfs_find() {}",
      "    sqlite3BtreeOpen() {}",
      "    sqlite3RegisterPerConnectionBuiltinFunctions() {}",
    ],
    hl: [1],
    note: "amalgamation이 단일 파일이라 cflow 돌리기 쉽다 — 두 세계(52장)의 화해",
  });
  s.addNotes("cflow 실측은 시연 당일 출력 — 슬라이드는 구조 예시임을 명시.");
}

// ---------- S58 회수 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연", type: "T6", title: "돌아와서 — 그래프와 지도가 일치했나", n: 67, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 12.33, h: 1.35, fill: C.tint, title: "질문: clangd 트리, cflow 텍스트, 32장 그림 — 셋이 같은가? 다른 부분은?", ts: 17, tY: 2.0 });
  rows3(p, s, [
    { lead: "같은 것", desc: "호출 구조 — open_v2 → openDatabase → {ParseUri, BtreeOpen, …}" },
    { lead: "다른 것", desc: "보이는 깊이·순서 — 도구는 각자의 규칙으로 자른다" },
    { lead: "결론", desc: "구조는 코드에 있고, 도구는 창문일 뿐 — 지도(주제)가 먼저다" },
  ], { y: 3.4, rowH: 0.98 });
  s.addNotes("50장 원칙(도구는 슬라이드에 없다)의 논리적 마무리.");
}

// ---------- S59 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 68, total: T, weekLabel: WK });
  const stmts = [
    ["두 개의 계약 헤더", "sqlite3.h(밖) · sqliteInt.h(안) — 나머지는 전부 이 둘의 주석"],
    ["8계층 단방향 + 8색", "기준 그림 확정 — 이 색으로 14주를 읽는다"],
    ["구조체는 필드 5개부터", "6종 어휘 확보 — 나머지 필드는 각 주차에"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장.");
}

// ---------- S60 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 쿼리 하나의 일生", n: 69, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "길을 하나 걷는다", desc: "SELECT b FROM t WHERE a=2 — 예시 쿼리 하나를 파일 I/O까지 추적" },
    { lead: "T5 템플릿의 본무대", desc: "오늘 만든 좌 스택·우 발죽 틀으로 shell → prepare → step → …" },
    { lead: "산출물", desc: "EXPLAIN 명령어 표 — 7주의 교재이자 15주의 나침반" },
  ], { rowH: 1.15 });
  card(p, s, { x: MAR, y: 5.25, w: 12.33, h: 1.0, fill: C.accentSoft, title: "미리 해볼 것: 셸에서 예시 쿼리를 만들어 .schema t 와 .tables 를 쳐보기", tY: 5.5, ts: 15 });
  s.addNotes("예습 5분 컷.");
}

// ---------- S61 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 70, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "sqlite3.h 앞부분", desc: "주석 스타일 감상 — 계약서 읽는 법에 익숙해지기" },
    { lead: "sqliteInt.h", desc: "오늘 본 6구조체 근처만 훑기 — Ctrl+F 로 찾아가기" },
    { lead: "main.c : openDatabase", desc: "33~38장 발죽을 소스에서 다시 만나기" },
  ], { rowH: 1.15 });
  band(p, s, "세 독 모두 '함수명으로 찾기' 훈련 — 라인 번호 없이 읽는 습관", { y: 5.6 });
  s.addNotes("발죽 헤더(파일:함수)로 재방문 — 규칙의 실습.");
}

// ---------- S62 지도 3요소 재생 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "한 장 요약 — 지도 3요소", n: 71, total: T, weekLabel: WK });
  const items = [["밖", "sqlite3.h", "불투명 타입 4 · API 8 · 주석=계약"], ["안", "sqliteInt.h", "구조체 6종(필드 5개씩) · 포인터 지도"], ["계층", "8계층", "기준 그림 · 8색 · 단방향 호출"]];
  items.forEach((it, i) => {
    const y = 1.9 + i * 1.35;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 3.6, h: 1.15, rectRadius: 0.08, fill: { color: i === 2 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(it[0], { x: 0.85, y: y + 0.12, w: 0.85, h: 0.4, fontFace: F, fontSize: 17, bold: true, color: C.primDeep, margin: 0 });
    s.addText(it[1], { x: 1.75, y: y + 0.16, w: 2.35, h: 0.36, fontFace: MONO, fontSize: 12.5, bold: true, color: C.text, margin: 0 });
    s.addText(it[2], { x: 0.85, y: y + 0.55, w: 3.2, h: 0.5, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  layerStack(p, s, { x: 4.9, y0: 1.95, lw: 5.6, lh: 0.44, compact: true });
  band(p, s, "밖 · 안 · 계층 — 이 지도 위를 다음 주부터 달린다", { y: 6.55 });
  s.addNotes("54장의 축약 재생. 좌 카드 + 우 스택.");
}

// ---------- S63 3주 미리보기 (T1/T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리 · 예고", type: "T7", title: "다음 주의 지도 — 쿼리 하나의 일生", n: 72, total: T, weekLabel: WK });
  const path = [["shell", "shell.c"], ["prepare", "prepare.c"], ["step", "vdbeapi.c"], ["column", "vdbeapi.c"], ["finalize", "vdbeapi.c"]];
  const bw = 2.15, gap2 = 0.35, y0 = 2.3;
  path.forEach((f2, i) => {
    const x = MAR + i * (bw + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: 1.35, rectRadius: 0.09, fill: { color: i === 1 ? C.accentSoft : C.tint }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.15, y: y0 + 0.2, w: bw - 0.3, h: 0.45, fontFace: MONO, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.15, y: y0 + 0.72, w: bw - 0.3, h: 0.35, fontFace: MONO, fontSize: 11, color: C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.04, y0 + 0.67, x + bw + gap2 - 0.04, y0 + 0.67, { width: 2.5 });
  });
  s.addText("그 아래로: tokenizer → parser → codegen → vdbe → btree → pager → vfs", { x: MAR, y: 4.1, w: 12.33, h: 0.35, fontFace: F, fontSize: 13, bold: true, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 4.75, w: 12.33, h: 1.15, fill: C.tint, title: "기준 그림 2호 예고 — 이 다이어그램이 8주·15주에 라벨을 달고 돌아온다", tY: 5.0, ts: 15 });
  s.addNotes("다음 주 표지 예고 + 기준 그림 2호 복선.");
}

// ---------- S64 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "지도는 완성 — 이제 걷는다", n: 73, total: T, weekLabel: WK });
  s.addText("질의: 이 구조 중 가장 놀란 것은?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 불투명 타입 — 손에 쥔 건 포인터뿐\n· 필드 5개 규칙\n· amalgamation의 두 세계", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("SQLite 소스 분석 — 다음 주: 쿼리 하나의 일生", { x: MAR, y: 4.3, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("2 / 15주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("투표로 가장 놀란 구조 수집 — 3주 도입 재료.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week02_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 64 slides"));
