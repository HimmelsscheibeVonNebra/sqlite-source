// week14_sqlite_3.54.1.pptx — 14주: 코드는 역사다: 테스트 전략과 커밋 읽기 (62장)
// 발죽·숫자는 전부 version-3.54.1 실측 (upstream/ 트리) · 테스트 규모 수치는 sqlite.org/testing.html 병기
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "14주 — 코드는 역사다: 테스트 전략과 커밋 읽기";
const T = 68, WK = "14주/15";

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("14주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("코드는 역사다 —\n테스트 전략과 커밋 읽기", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("코드 한 줄이 왜 그렇게 생겼는지는 코드가 아니라 테스트와 커밋 메시지가 말해 준다", { x: MAR, y: 4.45, w: 11.2, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: vtab·FTS5·JSON — 확장점 3종 비교  ·  담당 계층: 없음 (코드 바깥) + 전 계층 회수", { x: MAR, y: 5.02, w: 10, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("코드 바깥 주간 — 테스트와 커밋이 '왜'를 안다. 1~13주 각주의 약속을 오늘 전부 회수한다.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 코드 바깥: 문서·테스트·역사", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 14, {
    note: "담당 계층 없음 — 전 계층 회수의 주 · 산출물: 역추적 절차 기준 그림(노트→티켓→커밋→diff→테스트)과 선정 버그 사례",
    agenda: ["규모·하네스", "MC/DC", "검증 매크로", "select1.test", "버그 사례", "역추적", "시연·정리"],
    inherit: "지난주가 넘겨준 것: 확장점 3종 비교 표 · 이번 주가 넘길 것: 선정된 버그 사례(3.54.1 힙 오버플로) — 15주 종합의 재료",
  });
  s.addNotes("14/15 · Ⅳ 엽과 종합. 계층 밖 주간임을 강조 — 코드·테스트·커밋 3면체의 남은 두 면.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "코드는 왜 이 생김새인가 — 답은 코드가 아니라 테스트와 커밋이 갖고 있다", beats: [["전략","Tcl·TH3·SLT — 코드보다 많은 테스트"],["계기판","assert·ALWAYS·testcase의 문화"],["사양서","select1.test 앞 30줄 읽기"],["역추적","노트→티켓→커밋→diff→테스트"],["다음 주","종합 — 세 변경과 일반화"]], n: 3, total: T, weekLabel: WK });
}

// ---------- S3 "테스트가 코드보다 수백 배"
{
  const s = p.addSlide();
  frame(p, s, { block: "규모 감각", type: "T2", title: "\"테스트가 코드보다 수백 배\" — 실측", n: 4, total: T, weekLabel: WK });
  s.addText("489,129", { x: MAR, y: 1.7, w: 5.9, h: 1.3, fontFace: F, fontSize: 64, bold: true, color: C.prim, margin: 0 });
  s.addText("줄 — test/*.test 전체 (version-3.54.1 실측)", { x: MAR + 0.05, y: 2.98, w: 5.9, h: 0.4, fontFace: F, fontSize: 14.5, color: C.muted, margin: 0 });
  s.addText("src/ 223,293줄의 약 2.2배 — 공식 집계(전체 테스트 코드)로는 라이브러리의 590배", { x: MAR + 0.05, y: 3.38, w: 5.9, h: 0.6, fontFace: F, fontSize: 12, color: C.primMid, margin: 0 });
  tbl(p, s, {
    x: 6.8, y: 1.7, w: 6.03, colW: [2.6, 3.43],
    head: ["항목", "수치 (실측)"],
    rows: [
      ["test/*.test 파일", "1,199개"],
      ["테스트 총 줄 수", "489,129줄"],
      ["src/ 핵심 C 코드", "223,293줄 (1주 실측)"],
      ["테스트:코드 (공식)", "590배 · 92,053 KSLOC"],
    ],
    rowH: 0.52, fs: 12,
  });
  s.addText("출처: wc 실측(upstream 트리) · sqlite.org/testing.html", { x: 6.8, y: 4.6, w: 6.03, h: 0.3, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  band(p, s, "코드 1줄을 지키기 위해 수백 줄이 대기 중 — 이 주간은 그 세계를 읽는 법이다", { y: 5.45 });
  s.addNotes("489,129/1,199는 wc 실측값. 590배는 testing.html의 공식 집계(TH3 등 전체 테스트 코드 92,053 KSLOC vs 라이브러리 155.8 KSLOC).");
}

// ---------- D1 섹션: 테스트 전략 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 5, title: '테스트 전략', bridge: '확장까지 다 익혔다', q: '이 코드는 어떻게 믿음을 얻었나?', n: 5, total: T, weekLabel: WK });
}

// ---------- S4 하네스 3종 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 하네스", type: "T4", title: "하네스 3종 — 서로 다른 언어, 하나의 대상", n: 6, total: T, weekLabel: WK });
  const hz = [
    ["Tcl 테스트", "test/*.test 1,199개", "Tcl 스크립트 · 공개", C.prim],
    ["TH3", "50,362 케이스", "C로 작성 · 비공개", LAYERS[4].c],
    ["SLT", "720만 쿼리", "SQL 파일 · 공개", LAYERS[6].c],
  ];
  hz.forEach((h2, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.75, w: 3.9, h: 1.5, rectRadius: 0.08, fill: { color: h2[3] }, shadow: shadow() });
    s.addText(h2[0], { x: x + 0.2, y: 1.9, w: 3.5, h: 0.45, fontFace: F, fontSize: 18, bold: true, color: h2[3] === LAYERS[4].c ? "241D04" : C.white, margin: 0 });
    s.addText(h2[1], { x: x + 0.2, y: 2.36, w: 3.5, h: 0.35, fontFace: MONO, fontSize: 12.5, bold: true, color: h2[3] === LAYERS[4].c ? "3E3208" : "EAF2FB", margin: 0 });
    s.addText(h2[2], { x: x + 0.2, y: 2.72, w: 3.5, h: 0.32, fontFace: F, fontSize: 11.5, color: h2[3] === LAYERS[4].c ? "3E3208" : "D3E2F0", margin: 0 });
    arrow(p, s, x + 1.95, 3.3, x + 1.95, 4.05, { width: 2.5 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y: 4.1, w: 6.5, h: 1.0, rectRadius: 0.08, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("sqlite3.c (amalgamation)", { x: 3.4, y: 4.1, w: 6.5, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("하네스는 전부 이 단일 파일만을 시험한다 — 2주 amalgamation의 검증상 이점", { x: 2.2, y: 5.3, w: 9, h: 0.32, align: "center", fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  band(p, s, "3종은 독립 개발 — 한 하네스의 맹점을 다른 하네스가 cover (testing.html)", { y: 5.85 });
  s.addNotes("기준 그림: Tcl(스크립트·회귀)·TH3(커버리지·임베디드)·SLT(정답 대조). dbsqlfuzz 등 퍼저는 10장에서.");
}

// ---------- S5 Tcl 테스트
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 하네스", type: "T2", title: "Tcl 테스트 — 가장 오래된 하네스", n: 7, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "test/*.test 1,199개 (실측)", desc: "공식 집계 1,390 파일·51,444개 케이스 — 매개변수화까지 돌리면 수백만 번 실행" },
    { lead: "Tcl 인터프리터로 SQL을 조립", desc: "execsql · catch · lsort — 프로그래밍이 되는 테스트 (25장에서 직접 읽는다)" },
    { lead: "make test 로 구동", desc: "tclsh test/testrunner.tcl mdevtest — 29장에서 내부 구조 분해" },
  ], { rowH: 1.28 });
  band(p, s, "공개 스위트의 본체 — 25장부터 이 형식으로 직접 읽는다", { y: 5.75 });
  s.addNotes("1,199는 wc 실측, 51,444는 testing.html 공식 수치(파일 집계 방식 차이 병기).");
}

// ---------- S6 TH3
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 하네스", type: "T2", title: "TH3 — 커버리지를 위해 태어난 비공개 하네스", n: 8, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "MC/DC 100% (핵심 라이브러리)", desc: "분기 커버리지 100%와 함께 — gcov로 측정 (8~9장에서 개념)" },
    { lead: "비공개 · 상용 라이선스", desc: "1,055 KSLOC · 50,362 케이스 — 항공 감사 고객에게 판매, 소스는 비공개" },
    { lead: "임베디드 장비에서 직접 실행", desc: "호스트 없이 타깃 기기에서 — 풀 실행 240만 인스턴스, 릴리스 전 soak 2.48억" },
  ], { rowH: 1.28 });
  band(p, s, "TH3 하나가 \"SQLite는 세계에서 가장 많이 테스트된 소프트웨어\"라는 말의 근거", { y: 5.7 });
  s.addNotes("testing.html 수치. 공개 스위트만으로 100%가 안 나오는 이유 — 도달 불가 경로가 있으면 안 되는 설계.");
}

// ---------- S7 SLT
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 하네스", type: "T2", title: "SLT — 720만 쿼리, 다른 DB와 답을 겨룬다", n: 9, total: T, weekLabel: WK });
  const bx = [
    ["SQL 쿼리 720만 건", "1.12 GB · 공개", C.tint],
    ["SQLite 실행", "결과 집합", C.prim],
    ["타 엔진 실행", "PostgreSQL · MySQL\nSQL Server · Oracle", LAYERS[7].c],
  ];
  bx.forEach((b, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.0, w: 3.9, h: 1.6, rectRadius: 0.08, fill: { color: b[2] }, shadow: shadow() });
    s.addText(b[0], { x: x + 0.2, y: 2.2, w: 3.5, h: 0.5, fontFace: F, fontSize: 16, bold: true, color: i === 0 ? C.primDeep : C.white, margin: 0 });
    s.addText(b[1], { x: x + 0.2, y: 2.75, w: 3.5, h: 0.7, fontFace: F, fontSize: 12.5, color: i === 0 ? C.muted : (i === 2 ? "F0F3F8" : "D3E2F0"), margin: 0, lineSpacingMultiple: 1.1 });
  });
  arrow(p, s, MAR + 3.9 + 0.02, 2.8, MAR + 4.21 - 0.02, 2.8, { width: 2.5 });
  arrow(p, s, MAR + 8.11 + 0.02, 2.8, MAR + 8.42 - 0.02, 2.8, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.6, y: 4.1, w: 4.1, h: 0.9, rectRadius: 0.08, fill: { color: C.accentSoft }, line: { color: C.accent, width: 1.5 } });
  s.addText("결과 일치?", { x: 4.6, y: 4.1, w: 4.1, h: 0.9, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "테스트가 기대값을 손으로 쓰지 않는다 — 다른 구현이 곧 오라클(oracle)이다", { y: 5.5 });
  s.addNotes("SQL Logic Test. 오라클 대조 방식 — 크래시가 아니라 '잘못된 답'을 잡는 데 강함.");
}

// ---------- S8 MC/DC 개념 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "커버리지", type: "T4", title: "MC/DC — 결정 하나를 이루는 조건 각각을 따로 증명", n: 10, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.75, w: 5.2, h: 0.8, rectRadius: 0.07, fill: { color: C.prim }, shadow: shadow() });
  s.addText("if( A && B )  —  결정 하나, 조건 둘", { x: MAR + 0.15, y: 1.75, w: 4.95, h: 0.8, valign: "middle", fontFace: MONO, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
  const rows = [
    ["케이스", "A", "B", "A&&B", "증명"],
    ["1", "T", "T", "T", "참 경로 확보"],
    ["2", "F", "T", "F", "A가 결과를 바꿈"],
    ["3", "T", "F", "F", "B가 결과를 바꿈"],
  ];
  rows.forEach((r, ri) => {
    const y = 2.85 + ri * 0.62;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 5.2, h: 0.52, rectRadius: 0.04, fill: { color: ri === 0 ? C.darkPanel : ri % 2 ? C.tint2 : C.tint } });
    r.forEach((cell, ci) => {
      const cx = [MAR + 0.15, MAR + 1.35, MAR + 1.95, MAR + 2.6, MAR + 3.3][ci];
      const cw = [1.2, 0.55, 0.55, 0.65, 1.75][ci];
      s.addText(cell, { x: cx, y, w: cw, h: 0.52, valign: "middle", fontFace: ci === 0 || ci === 4 ? F : MONO, fontSize: 11.5, bold: ri === 0 || ci === 4, color: ri === 0 ? C.white : ci === 4 ? C.accentText : C.text, margin: 0 });
    });
  });
  card(p, s, { x: 6.3, y: 1.75, w: 6.53, h: 1.62, fill: C.tint2, title: "분기 커버리지라면", body: "if문이 참/거짓 한 번씩이면 충분 — A와 B가 각자 영향 주는지는 모른다", tY: 1.95, ts: 15 });
  card(p, s, { x: 6.3, y: 3.55, w: 6.53, h: 1.62, fill: C.tint, title: "MC/DC — 각 조건의 '독립적 효력' 증명", body: "조건 하나만 뒤집어 결과가 바뀌는 쌍을 조건마다 확보 — 케이스 3개로 둘 다 증명", tY: 3.75, ts: 15 });
  band(p, s, "줄 커버리지 < 분기 커버리지 < MC/DC — TH3의 100%는 이 마지막 척도의 100%", { y: 5.5 });
  s.addNotes("TT·FT·TF 3케이스가 A&&B의 MC/DC 최소 집합. 케이스 수가 조건 수+1로만 늘어나는 게 Modified의 미덕.");
}

// ---------- S9 100%의 의미
{
  const s = p.addSlide();
  frame(p, s, { block: "커버리지", type: "T2", title: "\"100%\"의 의미 — 실행만이 아니라 영향력의 증명", n: 11, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "줄을 밟은 게 아니다", desc: "각 조건이 독립적으로 결과를 바꾸는 순간을 따로 보여야 100% — if( A && B )의 A만으로는 부족" },
    { lead: "도달 불가 코드가 없다는 뜻이기도", desc: "ALWAYS()/NEVER()로 지정한 코드는 실제로 닿지 않는다고 선언 — 19장에서 실측" },
    { lead: "측정은 커버리지 도구가", desc: "gcov 등으로 측정(산정 방법 이름만 오늘은 다룬다) — testcase() 매크로가 표식을 심는다(20장)" },
  ], { rowH: 1.28 });
  band(p, s, "퍼센트가 아니라 증명의 조밀함 — 항공 소프트웨어가 이 척도를 요구하는 이유", { y: 5.7 });
  s.addNotes("산정 방법 상세는 범위 밖 — '조건이 결과를 바꾸는 쌍'이라는 정의만 확실히.");
}

// ---------- S10 fuzzcheck
{
  const s = p.addSlide();
  frame(p, s, { block: "이상 입력", type: "T2", title: "fuzzcheck — 생각지 못한 SQL을 기계가 만든다", n: 12, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "생성 SQL + 변형 입력", desc: "문법에 맞는 임의 SQL을 만들어 실행 — 원시 파일 형식도 함께 변형(dbsqlfuzz)" },
    { lead: "하루 약 10억 변이", desc: "dbsqlfuzz는 libFuzzer 기반 — SQL과 DB 파일을 동시에 뮤테이션 (16코어 기준 약 5억 케이스)" },
    { lead: "역사: AFL(2014~19) · OSS-Fuzz(2016~) · jfuzz(2024)", desc: "JSONB 대상 jfuzz까지 — 퍼징은 상시 운영이지 이벤트가 아니다" },
  ], { rowH: 1.28 });
  band(p, s, "우리는 16장에서 make fuzzcheck 로 직접 돌려본다 — 학생 실습 가능한 유일한 퍼저", { y: 5.7 });
  s.addNotes("crash·오답·무한루프를 노림. Manuel Rigger의 제3자 퍼저가 오답 사례를 다수 발견한 일화도 유명(testing.html).");
}

// ---------- S11 OOM 테스트
{
  const s = p.addSlide();
  frame(p, s, { block: "이상 입력", type: "T2", title: "OOM 테스트 — 모든 할당 실패 지점을 한 번씩", n: 13, total: T, weekLabel: WK });
  const fl = [["N=1", "1번째 malloc 실패"], ["N=2", "2번째 malloc 실패"], ["…", "N을 1씩 올리며 루프"], ["끝", "작업이 완료될 때까지"]];
  fl.forEach((f2, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.0, w: 2.95, h: 1.15, rectRadius: 0.08, fill: { color: i === 3 ? C.accentSoft : C.tint }, line: i === 3 ? { color: C.accent, width: 1.5 } : undefined, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.2, y: 2.14, w: 2.55, h: 0.4, fontFace: MONO, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.2, y: 2.58, w: 2.55, h: 0.4, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
    if (i < 3) arrow(p, s, x + 2.96, 2.57, x + 3.11, 2.57, { width: 2 });
  });
  rows3(p, s, [
    { lead: "실패 주입(injection)의 원리", desc: "malloc이 N번째에 NULL을 반환 — 성공 경로만 세는 테스트로는 못 찾는 에러 복구 경로를 전부 순회" },
    { lead: "두 모드로 두 번", desc: "단일 실패(한 번만 실패)와 연속 실패(이후 전부 실패) — 메모리 부족 상황의 두 얼굴" },
  ], { y: 3.7, rowH: 0.95 });
  band(p, s, "\"부분 성공\"이 없어야 한다 — 실패 직전 상태로 완벽히 되돌아가거나 아예 안 하거나", { y: 5.85 });
  s.addNotes("testing.html: 각 테스트를 2모드로 실행. SQLite가 에러 후에도 계속 쓸 수 있는 이유.");
}

// ---------- S12 I/O 에러 주입
{
  const s = p.addSlide();
  frame(p, s, { block: "이상 입력", type: "T2", title: "I/O 에러 주입 — test_vfs가 N번째 쓰기를 삼킨다", n: 14, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "VFS부터 실패를 심는다", desc: "12주의 test_vfs — 파일 읽기·쓰기가 N번째에 에러를 반환, N을 순회하며 전 지점 순회" },
    { lead: "끝나면 PRAGMA integrity_check", desc: "살아남은 데이터베이스는 무결해야 한다 — 에러 복구가 남긴 상태를 검증" },
    { lead: "OOM과 같은 골격", desc: "11장과 같은 '실패 N번째' 루프 — 대상이 디스크 I/O일 뿐" },
  ], { rowH: 1.22 });
  band(p, s, "12주 \"모든 파일 접근은 VFS를 지난다\"의 테스트 편 — 확장점이 곧 검증 지점", { y: 5.6 });
  s.addNotes("test_vfs 재회. 확장점(12주)이 검증 주입점이 되는 구조적 아름다움 강조.");
}

// ---------- S13 크래시 테스트
{
  const s = p.addSlide();
  frame(p, s, { block: "이상 입력", type: "T2", title: "크래시 테스트 — 쓰다가 전원이 나간다면", n: 15, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "커밋 중간에 프로세스 사망", desc: "자식 프로세스가 저널/WAL 쓰기 도중 죽는다 — 디스크 이미지는 반쯤 쓰인 상태로 남는다" },
    { lead: "저널·WAL × 시점의 매트릭스", desc: "11주 수동 시연(크래시 직전 이미지)을 자동화 — 수백 개 시점 조합을 순회" },
    { lead: "판정 기준은 딱 하나", desc: "트랜잭션은 전부 반영되거나 전부 롤백 — 중간 상태는 없다 (원자성)" },
  ], { rowH: 1.22 });
  band(p, s, "\"전부 아니면 전무\" — 11주 저널 파이프라인이 지켜야 하는 계약의 자동 채점기", { y: 5.6 });
  s.addNotes("TH3판: 메모리 VFS 스냅숏에 임의 손상을 입히는 방식. 합성 실패(OOM+크래시 복구 중)도 시험.");
}

// ---------- S14 DO-178B
{
  const s = p.addSlide();
  frame(p, s, { block: "철학의 뿌리", type: "T2", title: "DO-178B에서 온 문화 — 비행기 소프트웨어 기준", n: 16, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "항공 소프트웨어 인증 표준", desc: "결함이 곧 사고로 이어지는 세계 — MC/DC 같은 구조적 커버리지를 요구" },
    { lead: "SQLite의 고객이 있던 자리", desc: "항공 전자 장비에 들어가는 SQLite — TH3는 이 감사(audit)를 통과하기 위해 태어남" },
    { lead: "테스트 철학에 그대로 스며듦", desc: "100% 커버리지 · 이상 주입 · 크래시 매트릭스 — '증명할 수 있어야 믿는다'는 태도" },
  ], { rowH: 1.22 });
  band(p, s, "웹 앱 테스트가 '버그 찾기'라면 SQLite 테스트는 '성립 증명' — 온도 차이의 원천", { y: 5.6 });
  s.addNotes("DO-178B(현 C): 항공 소프트웨어 인증 지침. testing.html엔 직접 언급 없음 — th3.html·연혁 기반 서술.");
}

// ---------- S15 TH3/SLT 접근성 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "우리의 도구상자", type: "T2", title: "공개·비공개의 경계 — 우리가 쓸 수 있는 것", n: 17, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["하네스", "공개 여부", "우리의 실습"],
    colW: [3.4, 4.0, 4.93],
    rows: [
      ["Tcl 테스트 스위트", "공개 — test/*.test 전부", "읽기(25장) · 실행(29장·57장)"],
      ["SLT", "공개 — 쿼리 세트 배포", "살펴보기(읽을거리 62장)"],
      ["TH3", "비공개 — 상용 라이선스", "결과(100%)만 인용 — 실행 불가"],
      ["fuzzcheck", "공개 — test/fuzzcheck.c", "16장에서 직접 빌드·실행"],
    ],
    rowH: 0.62, fs: 12.5,
  });
  band(p, s, "\"다 검증되어 있다\"는 사실은 공개돼도 쓸 수 있다 — 수업은 그 신뢰의 구조를 읽는 쪽", { y: 5.6 });
  s.addNotes("비공개 하네스의 존재 자체가 설계 신호: 커버리지 측정이 제품처럼 운영된다.");
}

// ---------- S16 fuzzcheck 실행법 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "우리의 도구상자", type: "T2", title: "fuzzcheck 실행법 — 학생 실습 가능", n: 18, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.7,
    lines: [
      "$ make fuzzcheck                 # main.mk:2314 실측 타깃",
      "$ ./fuzzcheck test/fuzzdata1.db  # 기본 퍼징 데이터 4종",
      "$ make fuzztest                  # 기본 일괄 실행 (main.mk:1874)",
    ],
  });
  card(p, s, { x: MAR, y: 3.95, w: 6.0, h: 1.62, fill: C.tint2, title: "왜 fuzzcheck인가", body: "소스(test/fuzzcheck.c)와 데이터(fuzzdata1~4.db)가\n리포지토리 안에 — 빌드만 하면 된다", tY: 4.15, ts: 15 });
  card(p, s, { x: 6.8, y: 3.95, w: 6.03, h: 1.62, fill: C.tint, title: "계획서 교정", body: "계획의 \"make sqlite3fuzz\"는 이 트리에 없음\n→ 실측 타깃 make fuzzcheck 로 확정", tY: 4.15, ts: 15 });
  band(p, s, "문서가 아니라 Makefile을 믿는다 — 1주 \"생성물은 원본이 아니다\"의 명령 편", { y: 5.9 });
  s.addNotes("계획서의 make sqlite3fuzz → 실측 결과 make fuzzcheck(main.mk:2314)로 교정. 실행은 시연 상황에 따라.");
}

// ---------- D2 섹션: 코드 안의 계기판 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 5, title: "코드 안의 계기판", bridge: "테스트의 규모를 봤다", q: "소스 속 검증 매크로들은 정체가 뭔가?", n: 19, total: T, weekLabel: WK });
}

// ---------- S17 assert()와 SQLITE_DEBUG (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T3", title: "assert() 와 SQLITE_DEBUG — 1주 회상", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.5, size: 13,
    header: "src/main.c : openDatabase 3635행 · v3.54.1 (2주 재회)",
    lines: [
      "assert( db->pVfs!=0 );",
      "",
      "/* NDEBUG 미정의(디버그 빌드)에서만 활성 */",
    ],
    hl: [0],
    note: "src 실측 assert( 약 6,670곳 (공식 집계 6,754) — SQLITE_DEBUG 빌드에서만 산다",
  });
  card(p, s, { x: MAR, y: 4.1, w: 6.0, h: 1.62, fill: C.tint2, title: "1주 빌드 회상", body: "우리의 --debug 빌드는 NDEBUG를 안 정의함\n→ 지금 이 순간도 assert는 켜져 있다", tY: 4.3, ts: 15 });
  card(p, s, { x: 6.8, y: 4.1, w: 6.03, h: 1.62, fill: C.tint2, title: "약 3배 느려짐", body: "검증 코드의 실행 비용 — testing.html 실측치\n그래서 출시 빌드는 끈다(23장)", tY: 4.3, ts: 15 });
  s.addNotes("6,670은 src/*.c·*.h grep 실측, 6,754는 공식 수치. NDEBUG와 SQLITE_DEBUG의 관계만 짚고 다음장.");
}

// ---------- S18 assert의 3용도
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T2", title: "assert의 3용도 — 무엇을 믿는 문장인가", n: 21, total: T, weekLabel: WK });
  const uses = [
    ["불변식 (invariant)", "진입 시점에 참이어야 할 것", "assert( pCur!=0 );\n호출자가 약속한 전제조건"],
    ["사후조건 (postcondition)", "나가는 시점에 보장되는 것", "assert( p->nSize==n );\n내가 만든 결과의 자기검증"],
    ["불가능한 경우", "도달하면 설계가 틀렸다는 뜻", "default:\n  assert( 0 );  /* NOT REACHED */"],
  ];
  uses.forEach((u, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 3.9, h: 3.1, rectRadius: 0.09, fill: { color: i === 2 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(u[0], { x: x + 0.25, y: 2.1, w: 3.4, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
    s.addText(u[1], { x: x + 0.25, y: 2.6, w: 3.4, h: 0.6, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
    s.addText(u[2], { x: x + 0.25, y: 3.35, w: 3.4, h: 1.4, fontFace: MONO, fontSize: 11, color: C.text, margin: 0, lineSpacingMultiple: 1.2 });
  });
  band(p, s, "assert 문장을 읽으면 \"저자가 무엇을 약속으로 가정했는지\"가 보인다 — 주석보다 정직한 문서", { y: 5.45 });
  s.addNotes("3용도 구분은 독해 도구. 발죽에서 assert를 만나면 이 셋 중 무엇인지 묻는 습관.");
}

// ---------- S19 ALWAYS/NEVER (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T3", title: "ALWAYS() / NEVER() — 2주 약속 이행", n: 22, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.6, size: 12.5,
    header: "src/sqliteInt.h : 561-570행 · v3.54.1 (실측 3분기)",
    lines: [
      "#if defined(SQLITE_OMIT_AUXILIARY_SAFETY_CHECKS)",
      "# define ALWAYS(X)      (1)                    /* 563행 */",
      "# define NEVER(X)       (0)                    /* 564행 */",
      "#elif !defined(NDEBUG)",
      "# define ALWAYS(X)      ((X)?1:(assert(0),0))  /* 566행 */",
      "# define NEVER(X)       ((X)?(assert(0),1):0)  /* 567행 */",
      "#else",
      "# define ALWAYS(X)      (X)                    /* 569행 */",
      "# define NEVER(X)       (X)",
      "#endif",
    ],
    hl: [4, 5],
    note: "같은 매크로가 세 세계에서 다르게 산다 — 안전검사 생략 빌드는 상수, 디버그는 단언, 출시는 그대로",
  });
  card(p, s, { x: MAR, y: 4.92, w: 6.0, h: 1.6, fill: C.tint2, title: "커버리지 측정의 표적", body: "\"여기는 절대 안 온다\"는 선언 — TH3가 이 지점을 3방향으로 돌려 증명", tY: 5.12, ts: 15 });
  card(p, s, { x: 6.8, y: 4.92, w: 6.03, h: 1.6, fill: C.tint2, title: "2주 44장 재회", body: "당시 \"출시 (1)/(0)\"으로 소개 — 실측은 안전검사 OMIT 빌드의 분기였음을 교정", tY: 5.12, ts: 15 });
  s.addNotes("2주 발죽 주석의 정밀화: (1)/(0)은 SQLITE_OMIT_AUXILIARY_SAFETY_CHECKS 분기. 출시(NDEBUG)에선 (X) 패스스루.");
}

// ---------- S20 testcase() (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T3", title: "testcase() — 경계가 실행됐다는 증거를 남긴다", n: 23, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.8, size: 12.5,
    header: "src/sqliteInt.h : 505-511행 · v3.54.1 (실측)",
    lines: [
      "#elif defined(SQLITE_COVERAGE_TEST) || defined(SQLITE_DEBUG)",
      "# ifndef SQLITE_AMALGAMATION",
      "    extern unsigned int sqlite3CoverageCounter;   /* 507행 */",
      "# endif",
      "# define testcase(X)  if( X ){ sqlite3CoverageCounter",
      "                       += (unsigned)__LINE__; }   /* 509행 */",
    ],
    hl: [4, 5],
    note: "참이면 그 줄 번호를 카운터에 누적 — \"내가 의도한 두 경로를 다 밟았는가\"의 기록 장치",
  });
  rows3(p, s, [
    { lead: "src 내 933곳 (실측) · 공식 집계 1,184용법", desc: "2주 45장의 그 한 줄 — 전부 커버리지 계기판의 센서다" },
    { lead: "어떻게 읽나", desc: "testcase(조건) 옆의 코드는 조건의 참·거짓 양쪽 경로가 다 존재한다는 뜻 — 리터럴의 뜻이 아님" },
  ], { y: 4.0, rowH: 0.95 });
  s.addNotes("sqlite3CoverageCounter 정의는 global.c:330. 미발행 빌드(504·511행)는 no-op — 비용 0(23장).");
}

// ---------- S21 sqlite3VdbeAssertMayAbort (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T3", title: "sqlite3VdbeAssertMayAbort — assert 안에 사는 함수", n: 24, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 3.65, size: 12,
    header: "src/vdbeaux.c : 777행 · v3.54.1 (실측 발죽)",
    lines: [
      "int sqlite3VdbeAssertMayAbort(Vdbe *v, int mayAbort){",
      "  int hasAbort = 0;",
      "  ...",
      "  while( (pOp = opIterNext(&sIter))!=0 ){",
      "    if( opcode==OP_Destroy || opcode==OP_VUpdate",
      "     || opcode==OP_VDestroy || opcode==OP_VCreate",
      "     || opcode==OP_ParseSchema",
      "     || opcode==OP_Function || opcode==OP_PureFunc",
      "     || ((opcode==OP_Halt || opcode==OP_HaltIfNull)",
      "      && ((pOp->p1)!=SQLITE_OK && pOp->p2==OE_Abort))",
      "    ){ hasAbort = 1; }",
      "  ...",
      "",
      "/* 호출부 — src/build.c:170 (실측) */",
      "  || sqlite3VdbeAssertMayAbort(v, pParse->mayAbort));",
    ],
    hl: [14],
    note: "\"이 VM은 mayAbort 플래그대로 정말 ABORT할 수 있는가\" — 생성된 바이트코드를 다시 훑어 컴파일러 자신을 검증",
  });
  s.addNotes("7주 VDBE·6주 build.c와 연결. assert 속 함수 = 디버그 빌드에서만 돌아가는 고가 검증의 예.");
}

// ---------- S22 btree 검증
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T2", title: "btree의 자기 검증 — assertCellInfo · checkTreePage", n: 25, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["함수 (이름만)", "위치 (실측)", "하는 일"],
    colW: [4.0, 3.2, 5.13],
    rows: [
      ["assertCellInfo()", "btree.c:4912", "커서의 셀 정보 재계산·대조 — SQLITE_DEBUG에서만"],
      ["checkTreePage()", "btree.c:10904", "PRAGMA integrity_check의 심장 — 페이지·셀 무결성 순회"],
    ],
    rowH: 0.62, fs: 12.5,
  });
  rows3(p, s, [
    { lead: "10주 자료구조의 안전판", desc: "B-Tree 페이지·셀 규칙을 아는 코드가 곧 그 규칙을 검사하는 코드 — 지식의 이중 사용" },
    { lead: "integrity_check는 출시에도 있음", desc: "assert 계열과 달리 사용자용 PRAGMA — 디버그 전용 검증과 실용 진단의 두 층" },
  ], { y: 3.7, rowH: 0.95 });
  band(p, s, "이름만 소개(발죽은 15주) — 10주 페이지 포맷 지식이 검증 함수의 본체", { y: 5.85 });
  s.addNotes("10주 각주 회수. assertCellInfo는 NDEBUG에서 #define no-op로 사라짐(4919행).");
}

// ---------- S23 디버그 코드는 출시에 없다
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T2", title: "디버그 코드는 출시 빌드에 없다 — 비용 0", n: 26, total: T, weekLabel: WK });
  const fl2 = [["assert(x)", "디버그: 검증", "출시: 소멸"], ["testcase(X)", "디버그: 카운터", "출시: no-op"], ["ALWAYS/NEVER", "디버그: 단언", "출시: (X) 그대로"]];
  fl2.forEach((f2, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.9, w: 3.9, h: 3.15, rectRadius: 0.09, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.25, y: 2.1, w: 3.4, h: 0.5, fontFace: MONO, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.25, y: 2.75, w: 3.4, h: 0.4, fontFace: F, fontSize: 13, bold: true, color: C.text, margin: 0 });
    s.addText(f2[2], { x: x + 0.25, y: 3.2, w: 3.4, h: 0.4, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
    arrow(p, s, x + 1.95, 3.65, x + 1.95, 3.98, { width: 1.75 });
    s.addText("전처리기로 소멸 — 런타임 비용 0 · 바이너리 크기도 0", { x: x + 0.25, y: 4.02, w: 3.4, h: 0.55, fontFace: F, fontSize: 10.5, color: C.accentText, bold: true, margin: 0 });
  });
  band(p, s, "\"검증은 공짜\"가 아니라 \"출시에는 검증이 없다\" — 그래서 디버그 빌드로 개발하는 1주 원칙", { y: 5.55 });
  s.addNotes("NDEBUG/#if 전처리 분기 3종 요약. 우리 수업 빌드가 항상 debug인 이유 회수.");
}

// ---------- S24 매크로 회수 표
{
  const s = p.addSlide();
  frame(p, s, { block: "검증 매크로", type: "T2", title: "1~12주에서 말없이 지나간 매크로 — 전부 회수", n: 27, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["매크로/함수", "첫 만남", "정체 (오늘 확정)"],
    colW: [4.1, 3.0, 5.23],
    rows: [
      ["assert( ... )", "1주 · 빌드", "SQLITE_DEBUG에서만 사는 검증 — 3용도(18장)"],
      ["UNUSED_PARAMETER(x)", "2주 43장", "(void)(x) — 경고 침묵 (회수 완료)"],
      ["ALWAYS() / NEVER()", "2주 44장", "커버리지 선언 매크로 — 19장"],
      ["testcase(X)", "2주 45장", "경로 실행 기록 센서 — 20장"],
      ["TESTONLY(X)", "sqliteInt.h 513행", "검증 지원 코드 감싸기 — 디버그에서만 존재"],
      ["sqlite3VdbeAssertMayAbort", "6주 각주", "assert용 VM 사후검증 함수 — 21장"],
      ["assertCellInfo·checkTreePage", "10주 각주", "B-Tree 무결성 검사 — 22장"],
    ],
    rowH: 0.52, fs: 11.5,
  });
  band(p, s, "각주에 \"→14주\"로 약속했던 빚 전액 상환 — 이제 발죽 어디서나 이 계기판을 읽는다", { y: 6.15 });
  s.addNotes("회상 슬라이드: 각 행이 이번 파트(17~23장)의 대응 장으로 이어진다.");
}

// ---------- D3 섹션: 테스트 파일 읽기 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 5, title: "테스트 파일 읽기", bridge: "계기판을 회수했다", q: "테스트 하나는 어떻게 읽히나?", n: 28, total: T, weekLabel: WK });
}

// ---------- S25 select1.test 앞 30줄 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 파일 읽기", type: "T3", title: "select1.test — 2001년부터 같은 형식", n: 29, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 3.6, size: 12.5,
    header: "test/select1.test · v3.54.1 (앞 30줄 중 발취)",
    lines: [
      "# 2001 September 15",
      "#    May you do good and not evil. ... (blessing 주석)",
      "# This file implements regression tests for SQLite library.",
      "# The focus of this file is testing the SELECT statement.",
      "",
      "set testdir [file dirname $argv0]",
      "source $testdir/tester.tcl",
      "",
      "# Try to select on a non-existant table.",
      "do_test select1-1.1 {",
      "  set v [catch {execsql {SELECT * FROM test1}} msg]",
      "  lappend v $msg",
      "} {1 {no such table: test1}}",
      "",
      "execsql {CREATE TABLE test1(f1 int, f2 int)}",
    ],
    hl: [6, 9],
    note: "1,260줄(실측) 전체가 이 형식의 반복 — 하네스는 tester.tcl 하나, 파일은 그 데이터일 뿐",
  });
  s.addNotes("발취 15줄. do_test는 옛 형식(스크립트 결과 비교) — 다음 장의 do_execsql_test가 현대 형식.");
}

// ---------- S26 do_execsql_test 해부 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 파일 읽기", type: "T3", title: "do_execsql_test 해부 — SQL + 기대 결과", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.9, w: 8.0, h: 3.1, size: 12,
    header: "test/select1.test : 1087행 · v3.54.1 (실측)",
    lines: [
      "do_execsql_test select1-17.1 {",
      "  DROP TABLE IF EXISTS t1;",
      "  CREATE TABLE t1(x);   INSERT INTO t1 VALUES(1);",
      "  CREATE TABLE t2(y,z); INSERT INTO t2 VALUES(2,3);",
      "  CREATE INDEX t2y ON t2(y);",
      "  SELECT * FROM t1,(SELECT * FROM t2 WHERE y=2",
      "                   ORDER BY y,z);",
      "} {1 2 3}",
    ],
    hl: [0, 7],
  });
  const ann = [
    ["① 이름", "select1-17.1 — 파일-케이스-순번 (27장)", C.tint],
    ["② SQL 블록", "준비(DDL·INSERT) + 질의가 한 덩어리", C.tint2],
    ["③ 기대 결과", "{1 2 3} = 행 (1,2,3) 하나라는 뜻", C.accentSoft],
  ];
  ann.forEach((a, i) => {
    const y = 1.9 + i * 1.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.75, y, w: 4.08, h: 0.98, rectRadius: 0.07, fill: { color: a[2] }, line: { color: C.line, width: 1 } });
    s.addText(a[0], { x: 8.95, y: y + 0.08, w: 3.7, h: 0.36, fontFace: F, fontSize: 13.5, bold: true, color: a[2] === C.accentSoft ? C.accentText : C.primDeep, margin: 0 });
    s.addText(a[1], { x: 8.95, y: y + 0.46, w: 3.7, h: 0.46, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
    if (i < 2) arrow(p, s, 10.79, y + 1.0, 10.79, y + 1.11, { width: 1.5 });
  });
  band(p, s, "테스트 스위트 전체에서 do_execsql_test 14,450회 · 719개 파일 (실측) — 사실상 표준 형식", { y: 5.5 });
  s.addNotes("테스트 하나가 곧 미니 시나리오. 기대결과는 공백 구분 리스트 — 셀 단위가 아님(28장).");
}

// ---------- S27 테스트 이름 규약
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 파일 읽기", type: "T2", title: "이름 규약 — select1-17.1 은 주소다", n: 31, total: T, weekLabel: WK });
  const parts = [["select1", "파일"], ["17", "케이스(그룹)"], ["1", "순번"]];
  const xs = [MAR, MAR + 3.3, MAR + 6.6], cols = [C.prim, LAYERS[4].c, LAYERS[6].c];
  parts.forEach((pt, i) => {
    const x = xs[i];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.0, w: 2.9, h: 1.05, rectRadius: 0.08, fill: { color: cols[i] }, shadow: shadow() });
    s.addText(pt[0], { x: x + 0.2, y: 2.1, w: 2.5, h: 0.5, fontFace: MONO, fontSize: 19, bold: true, color: i === 1 ? "241D04" : C.white, margin: 0 });
    s.addText(pt[1], { x: x + 0.2, y: 2.62, w: 2.5, h: 0.32, fontFace: F, fontSize: 12, color: i === 1 ? "3E3208" : "D3E2F0", margin: 0 });
    if (i < 2) s.addText("-", { x: x + 2.9, y: 2.2, w: 0.4, h: 0.5, align: "center", fontFace: MONO, fontSize: 22, bold: true, color: C.muted, margin: 0 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 10.4, y: 2.0, w: 1.93, h: 1.05, rectRadius: 0.08, fill: { color: C.tint }, line: { color: C.primMid, width: 1 } });
  s.addText("· (점) 구분", { x: 10.5, y: 2.1, w: 1.75, h: 0.5, valign: "middle", fontFace: F, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
  rows3(p, s, [
    { lead: "실패 메시지가 곧 주소", desc: "\"select1-17.1 failed\" → 파일·케이스·순번이 다 나온다 — grep 한 번이면 재현 지점 도달" },
    { lead: "파일명 = 주제", desc: "select1·wal·fuzz·auth… 파일 이름이 곧 기능 분류 — 테스트로 함수 학습하기(32장)의 씨앗" },
  ], { y: 3.6, rowH: 1.0 });
  s.addNotes("케이스 17은 파일 안의 응집된 그룹(LIMIT·ORDER BY 주제). 규약은 문서가 아니라 전통.");
}

// ---------- S28 결과 비교 방식
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 파일 읽기", type: "T2", title: "결과 비교 — 리스트로 만들어 한 번에", n: 32, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.75, h: 2.0, size: 12.5,
    header: "test/tester.tcl : do_execsql_test · v3.54.1 (요지)",
    lines: [
      "proc do_execsql_test {args} {",
      "  ... foreach {testname sql result} $args {}",
      "  # 실행 결과를 Tcl 리스트로 만들어 $result 와 비교",
      "  ... do_test $testname [list execsql $sql] $result",
      "}                                        # tester.tcl:941행 (실측)",
    ],
    hl: [3],
    note: "SELECT 결과 행 전체가 하나의 리스트 — {1 2 3} 은 곧 \"행 (1,2,3) 하나\"",
  });
  card(p, s, { x: MAR, y: 4.2, w: 6.0, h: 1.62, fill: C.tint2, title: "순서가 무의미한 쿼리는", body: "결과를 lsort 로 감싸 정렬 후 비교 — 스위트의 관용구\n(자체 정렬 없는 SELECT에 사용)", tY: 4.4, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.2, w: 6.03, h: 1.62, fill: C.tint2, title: "셀 단위 비교가 아니다", body: "텍스트 직렬화 결과 통째로 비교 — 타입·NULL·실수 표기까지\n문자열 그대로 (26장 {1 2 3})", tY: 4.4, ts: 14.5 });
  s.addNotes("do_test(tester.tcl:703)가 비교 최종 도착지. 실수 표기 차이가 간헐적 실패를 만드는 사정도 소개.");
}

// ---------- S29 make test가 하는 일
{
  const s = p.addSlide();
  frame(p, s, { block: "하네스 실행", type: "T2", title: "make test가 하는 일 — 결국 tclsh다", n: 33, total: T, weekLabel: WK });
  const fl3 = [["make test", "main.mk:1944 (실측)", C.prim], ["devtest", "의존 검사 후 위임", C.tint], ["tclsh testrunner.tcl", "mdevtest — 파일 분배·병렬", C.tint], ["test/*.test 1,199개", "각 파일이 tester.tcl 소싱·실행", C.tint]];
  fl3.forEach((f2, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.05, w: 2.95, h: 1.3, rectRadius: 0.08, fill: { color: f2[2] }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.18, y: 2.2, w: 2.6, h: 0.55, fontFace: MONO, fontSize: i === 2 ? 11 : 13, bold: true, color: i === 0 ? C.white : C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.18, y: 2.85, w: 2.6, h: 0.4, fontFace: F, fontSize: 10, color: i === 0 ? "D3E2F0" : C.muted, margin: 0 });
    if (i < 3) arrow(p, s, x + 2.96, 2.7, x + 3.11, 2.7, { width: 2 });
  });
  rows3(p, s, [
    { lead: "마법 없음", desc: "make 가 테스트를 아는 게 아니라 tclsh 에 test/testrunner.tcl 를 돌리는 것 — 3주 \"도구는 창문\" 재회" },
    { lead: "로그는 파일별 요약", desc: "testrunner가 파일 단위로 취합 — 통과/실패 카운트 읽는 법은 다음 장" },
  ], { y: 3.85, rowH: 0.95 });
  band(p, s, "수업에선 make test 금지(수십 분) — 단일 파일만 돌리는 법은 57장 시연 ④", { y: 5.9 });
  s.addNotes("main.mk: test: devtest → tclsh test/testrunner.tcl mdevtest (실측). 57장 testfixture 와 구분.");
}

// ---------- S30 make test 출력 읽기
{
  const s = p.addSlide();
  frame(p, s, { block: "하네스 실행", type: "T2", title: "출력 읽기 — 파일 단위 요약과 실패 지점", n: 34, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.75, h: 2.45, size: 12,
    header: "출력 구조 (예시 — 실화면은 testrunner 버전에 따라 상이)",
    lines: [
      "$ make test",
      "select1.test  ................  Ok",
      "wal.test      ................  Ok",
      "  (1,199개 파일 — 병렬로 진행)",
      "",
      "  auth.test: 3 of 145 tests failed:",
      "    auth-1.24 auth-1.25.1 auth-2.3   ← 이름이 곧 주소 (27장)",
    ],
    hl: [5, 6],
    note: "읽는 순서: 총 파일 수 → 실패 파일 → 테스트 이름 → 소스에서 그 이름 grep (32장)",
  });
  card(p, s, { x: MAR, y: 4.82, w: 6.0, h: 1.6, fill: C.tint2, title: "0 실패가 기본값", body: "체크인 전 devtest를 개발자가 통과시키고 올림 — 실패는 곧 내 빌드 이상 신호", tY: 5.02, ts: 15 });
  card(p, s, { x: 6.8, y: 4.82, w: 6.03, h: 1.6, fill: C.tint2, title: "타임아웃·스킵도 읽힘", body: "SKIP은 환경 조건부(예: 32비트 전용) — 실패와 다른 상태", tY: 5.02, ts: 15 });
  s.addNotes("구조 예시임을 슬라이드에 명시(원칙: 도구 화면 금지, 구조만). 실측 출력은 시연.");
}

// ---------- S31 테스트는 사양서다
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 읽기 전략", type: "T2", title: "\"테스트는 사양서다\" — 문서 부재를 테스트가 메운다", n: 35, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "동작의 정의 위치", desc: "\"어떻게 동작해야 하는가\"가 가장 정확히 쓰인 곳 — 기대 결과가 붙은 SQL 블록 (26장)" },
    { lead: "버그는 테스트로 재현된다", desc: "보고된 버그마다 회귀 테스트 추가 — 릴리스 노트의 수정 = 스위트의 새 케이스 (43장에서 3점 연결)" },
    { lead: "에지 케이스의 목록", desc: "select1-17.x 처럼 LIMIT·ORDER BY의 모퉁이들이 번호로 정리 — 문서가 못 주는 밀도" },
  ], { rowH: 1.28 });
  band(p, s, "SQLite에 사양 문서가 없는 게 아니라 — .test 파일이 사양 문서다", { y: 5.7 });
  s.addNotes("13주 확장점 3종 비교에 이어 '문서=코드 바깥' 관점의 두 번째 축.");
}

// ---------- S32 테스트로 함수 학습하기
{
  const s = p.addSlide();
  frame(p, s, { block: "테스트 읽기 전략", type: "T2", title: "테스트로 함수 학습하기 — 검색이 먼저 가르쳐 준다", n: 36, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.75,
    lines: [
      "$ grep -rln \"sqlite3_deserialize\" test/ | head -3   (실측)",
      "  test/memdb1.test",
      "$ grep -rln \"sqlite3BtreeTableMoveto\" test/ | head -3",
      "  (0개 — 내부 함수는 .test에 이름이 없다)",
    ],
  });
  rows3(p, s, [
    { lead: "공개 API 이름은 통한다", desc: "sqlite3_deserialize → memdb1.test (실측 1파일) — API를 부르는 테스트는 그 API의 사용설명서" },
    { lead: "내부 함수는 SQL로 말한다", desc: "BtreeTableMoveto → 0건 — 테스트는 C가 아니라 SQL·EXPLAIN·PRAGMA의 언어로 쓰였다" },
  ], { y: 4.0, rowH: 0.95 });
  band(p, s, "먼저 grep 해보고 0이면 — 함수의 '행동 키워드'(opcode·PRAGMA)로 다시 검색하는 2단계", { y: 5.9 });
  s.addNotes("실측: deserialize 1파일, 내부 함수 0파일. 0이라는 결과 자체가 '테스트는 SQL로 쓴다'는 증거.");
}

// ---------- D4 섹션: 버그 역추적 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 5, title: '버그 역추적', bridge: '테스트가 사양임을 봤다', q: '한 줄 수정의 탄생은 어떻게 증명되나?', n: 37, total: T, weekLabel: WK });
}

// ---------- S33 오늘의 재료 (선정 후보)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T2", title: "오늘의 재료 — 릴리스 노트에서 버그 하나를 고른다", n: 38, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 12.33, h: 1.62, fill: C.accentSoft, title: "선정 (후보 ①) — 3.54.1 노트: \"Fix a possible heap-buffer overflow on 32-bit builds.\"", body: "32비트 빌드에서 가능한 힙 버퍼 오버플로 — 64비트는 무영향 · 메모리 크기 산술이 어긋나는 계열", tY: 2.02, ts: 15 });
  card(p, s, { x: MAR, y: 3.62, w: 12.33, h: 1.62, fill: C.tint2, title: "대안 (후보 ②) — 3.53.0 노트: \"Fix the WAL-reset database corruption bug.\"", body: "WAL 리셋 시 손상 가능 — 11주 Pager·WAL 계층 사례로 대체 (수업 환경이 32비트가 아닐 때)", tY: 3.84, ts: 15 });
  band(p, s, "둘 다 '노트 한 줄'에서 시작 — 지금부터 이 한 줄을 커밋과 테스트까지 역추적한다", { y: 5.55 });
  s.addNotes("후보 선정: 3.54.1 노트의 명시적 버그 수정이 이것뿐(나머지는 '기타 수정') → ① 메인. 실제 커밋 추적은 명령 예시로 진행(37장~).");
}

// ---------- S34 버그 개요
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T2", title: "버그 개요 — 증상과 영향 범위", n: 39, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["항목", "내용"],
    colW: [3.2, 9.13],
    rows: [
      ["증상", "힙 버퍼 오버플로(경계 밖 쓰기) 가능 — 크래시 또는 메모리 손상으로 이어질 수 있음"],
      ["발생 조건", "32비트 빌드에서만 (64비트 무영향 — 노트 명시)"],
      ["추정 성격", "주소·크기 산술의 32비트 truncation 계열 — 레코드 버퍼/메모리 경계 코드(VDBE·B-Tree 인접)"],
      ["등급", "\"possible\" — 상세 원인은 노트에 없음 → 체크인 코멘트·포럼으로 보강(36장)"],
    ],
    rowH: 0.72, fs: 12.5, hlRow: 2,
  });
  band(p, s, "어떤 계층의 이야기인가 — '경계를 다루는 층'의 버그 (40장에서 지도에 표시)", { y: 5.6 });
  s.addNotes("추정 행은 '추정'으로 명시 — 실제 수정 위치는 diff(39장)에서 확정하는 게 이번 절차의 핵심.");
}

// ---------- S35 재현 SQL (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T3", title: "재현 — 최소화되면 보통 몇 줄 안 된다", n: 40, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.2,
    lines: [
      "$ CC='gcc -m32' ../configure --disable-shared && make sqlite3",
      "$ ./sqlite3 --asan repro.sql     # AddressSanitizer 빌드로 초과 쓰기 검출",
    ],
  });
  codePanel(p, s, {
    y: 3.44, h: 1.59, size: 12,
    header: "repro.sql — 형식 예시 (실제 최소 재현은 체크인·티켓 기준)",
    lines: [
      "CREATE TABLE t(a);",
      "INSERT INTO t VALUES( zeroblob( ... ) );   -- 경계 어긋나는 크기",
      "-- ASan 리포트가 가리키는 지점이 곧 수정 위치 후보",
    ],
    hl: [1],
  });
  band(p, s, "32비트 빌드 + ASan — '특정 조건'을 명령으로 재현하는 것 자체가 문서다", { y: 5.95 });
  s.addNotes("형식 예시임을 명시. 최소 재현은 보통 CREATE+INSERT 수 줄 — 실물은 시연 스크립트 week14.sh.");
}

// ---------- S36 티켓/포럼 읽기
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T2", title: "티켓/포럼 읽기 — 원인 추정의 현장", n: 41, total: T, weekLabel: WK });
  const fl4 = [["릴리스 노트", "\"heap-buffer overflow\"\n한 줄", C.prim], ["체크인 타임라인", "커밋 코멘트에\n맥락·티켓 참조", C.tint], ["포럼 스레드", "보고자·개발자의\n원인 추정 대화", C.tint], ["테스트", "재현 케이스가\n스위트에 추가", C.accentSoft]];
  fl4.forEach((f2, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.05, w: 2.95, h: 1.6, rectRadius: 0.08, fill: { color: f2[2] }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.18, y: 2.2, w: 2.6, h: 0.4, fontFace: F, fontSize: 13, bold: true, color: i === 0 || i === 3 ? C.white : C.primDeep, margin: 0 });
    s.addText(f2[1], { x: x + 0.18, y: 2.66, w: 2.6, h: 0.9, fontFace: F, fontSize: 11, color: i === 0 ? "D3E2F0" : (i === 3 ? "6B4A10" : C.muted), margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 3) arrow(p, s, x + 2.96, 2.85, x + 3.11, 2.85, { width: 2 });
  });
  rows3(p, s, [
    { lead: "SQLite의 티켓은 자유롭지 않다", desc: "버그 추적은 제한적 — 논의는 포럼(sqlite.org/forum)에서, 기록은 체크인 코멘트로 정착하는 문화" },
  ], { y: 4.15, rowH: 0.9 });
  s.addNotes("읽는 순서: 노트→타임라인→포럼→(때로)티켓. tkt-*.test 파일명이 곧 티켓 흔적(32장).");
}

// ---------- S37 커밋 찾기 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T5", title: "커밋 찾기 — git log 로 부모/수정 식별", n: 42, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.2,
    lines: [
      "$ git log --oneline v3.54.0..v3.54.1          # 패치 구간",
      "$ git log --grep='heap-buffer' --oneline      # 노트 문구로",
    ],
  });
  codePanel(p, s, {
    y: 3.44, h: 1.64, size: 12,
    header: "찾아야 할 커밋 2개 (구조 — 해시는 예시)",
    lines: [
      "M  a1b2c3d  Fix a possible heap-buffer overflow ...  ← 수정",
      "P  ^a1b2c3d 의 부모                            ← 버그 있는 시점",
      "# P 시점 체크아웃 → 빌드하면 '수정 전 바이너리' (44장)",
    ],
    hl: [0, 1],
    note: "패치 릴리스는 구간이 짧아 노트 문구가 그대로 grep 되는 경우가 대부분",
  });
  s.addNotes("명령 중심: grep=노트 문구 재사용이 첫 수단. 원본은 Fossil이지만 git 미러로 실습(47장).");
}

// ---------- S38 커밋 메시지 읽기 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T3", title: "커밋 메시지 읽기 — 제목·본문·이름의 관습", n: 43, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.75, h: 2.5, size: 12,
    header: "체크인 코멘트 구조 (형식 — SQLite 관습)",
    lines: [
      "Fix a possible heap-buffer overflow on 32-bit builds.",
      "",
      "  문제 상황 · 원인 (몇 문장)",
      "  보고/발견 경로 (fuzzer·포럼 스레드 참조)",
      "  새 테스트 언급 — \"new test case in ...\"",
      "",
      "by <실명> <이메일>  2026-10-XX  — 모든 체크인에 풀 네임 (관습)",
    ],
    hl: [0, 6],
    note: "제목은 명령문 한 줄, 본문은 원인·경로·테스트 — diff보다 정보 밀도가 높은 경우가 많다",
  });
  card(p, s, { x: MAR, y: 5.1, w: 6.0, h: 1.62, fill: C.tint2, title: "풀 네임 컨벤션", body: "기여자도 실명으로 — 익명 닉네임 문화가 아닌 유지보수 문화", tY: 5.3, ts: 15 });
  card(p, s, { x: 6.8, y: 5.1, w: 6.03, h: 1.62, fill: C.tint2, title: "읽는 순서", body: "제목 → 본문의 '원인' 문장 → 마지막에 diff (39장)", tY: 5.3, ts: 15 });
  s.addNotes("형식 소개 — 실제 메시지는 시연 ③ 화면. \"본문이 곧 회고록\"이 포인트.");
}

// ---------- S39 diff 보기 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T3", title: "diff 보기 — 수정은 보통 몇 줄 안 된다", n: 44, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 0.85,
    lines: [
      "$ git show a1b2c3d          # 또는 git show a1b2c3d -- src/",
    ],
  });
  codePanel(p, s, {
    y: 3.09, h: 1.89, size: 12,
    header: "diff 형식 (구조 예시)",
    lines: [
      "-   if( nByte>0 ) {",
      "+   if( nByte>0 && nByte<=(int)MX ){   /* 32비트 경계 명시 */",
      "    ...",
      " 3 files changed, 8 insertions(+), 2 deletions(-)",
      " src/vdbemem.c | 2 +-   test/xxx.test | 8 +  ...",
    ],
    hl: [0, 1],
    note: "실제 줄 수는 시연 ③에서 — 여기선 '몇 줄 안 되는' 형태만 (42장 패턴)",
  });
  s.addNotes("git show 한 방에 diff+메시지 동시. --stat으로 파일 구성(테스트 포함) 먼저 보는 습관.");
}

// ---------- S40 수정 위치 지도 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T4", title: "수정 위치 지도 — 8계층에 표시한다", n: 45, total: T, weekLabel: WK });
  layerStack(p, s, { y0: 1.85, lw: 8.4, lh: 0.38, gap: 0.05, compact: true, hl: [4, 5], sql: false });
  card(p, s, { x: MAR, y: 5.3, w: 6.0, h: 1.6, fill: C.tint, title: "후보 ① 힙 오버플로", body: "레코드/메모리 경계 — VDBE·B-Tree\n인접(⑤⑥ 점등) · diff로 확정(39장)", tY: 5.5, ts: 14.5 });
  card(p, s, { x: 6.8, y: 5.3, w: 6.03, h: 1.6, fill: C.tint2, title: "후보 ② WAL-reset 이라면", body: "상태 머신 계층 — Pager·WAL(⑦) 점등\n(11주 연결 사례)", tY: 5.5, ts: 14.5 });
  s.addNotes("기준 그림 활용판: 점등은 '후보' 단계 — diff(39장)로 확정 후 다시 본다. 버그 유형=계층 성격(46장).");
}

// ---------- S41 같이 추가된 테스트 (T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T3", title: "같이 추가된 테스트 — 커밋의 두 번째 파일", n: 46, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 0.85,
    lines: [
      "$ git show a1b2c3d --stat          # src/*.c + test/*.test 같이",
    ],
  });
  codePanel(p, s, {
    y: 3.09, h: 1.69, size: 12,
    header: "추가 테스트의 모습 (구조 예시)",
    lines: [
      "do_execsql_test heapovf-1.1 { ...재현 SQL... } {예상 결과}",
      "# 또는 기존 파일에 케이스 1개 추가 — 이름 규약(27장) 그대로",
      "# 이 테스트는 부모(P) 빌드에서는 실패해야 한다 — 시연 ④",
    ],
    hl: [0],
    note: "수정과 테스트가 한 커밋 — 회귀 방지가 관습이 아니라 제도",
  });
  band(p, s, "\"수정 커밋에 테스트 없음\"이면 의심해라 — 릴리스 노트와 테스트의 대응은 다음 장", { y: 5.75 });
  s.addNotes("시연 ④에서 이 테스트가 before(실패)/after(통과)로 보여줄 재료.");
}

// ---------- S42 "수정은 3줄, 테스트는 30줄"
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T2", title: "\"수정은 3줄, 테스트는 30줄\" — 반복되는 패턴", n: 47, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.8, w: 3.4, h: 1.7, rectRadius: 0.08, fill: { color: C.tint }, shadow: shadow() });
  s.addText("수정", { x: MAR + 0.2, y: 1.95, w: 3.0, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  s.addText("~3줄", { x: MAR + 0.2, y: 2.45, w: 3.0, h: 0.7, fontFace: MONO, fontSize: 28, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.3, y: 1.8, w: 3.4, h: 1.7, rectRadius: 0.08, fill: { color: C.accentSoft }, shadow: shadow() });
  s.addText("재현 테스트", { x: 4.5, y: 1.95, w: 3.0, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: C.accentText, margin: 0 });
  s.addText("~30줄", { x: 4.5, y: 2.45, w: 3.0, h: 0.7, fontFace: MONO, fontSize: 28, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 6.0, 3.55, 6.0, 3.95, { width: 2.5 });
  s.addText("재현이 곧 사양 — 테스트가 버그를 정의하고\n수정은 그 정의를 만족시킨다", { x: 8.1, y: 2.25, w: 4.7, h: 1.0, fontFace: F, fontSize: 14.5, bold: true, color: C.text, margin: 0, lineSpacingMultiple: 1.2 });
  rows3(p, s, [
    { lead: "왜 테스트가 더 긴가", desc: "준비(DDL·INSERT)·실행·기대값·주변 케이스 방어까지 — 버그 하나를 둘러싼 맥락 전체" },
    { lead: "비율이 말해주는 것", desc: "이 프로젝트의 진짜 작업은 코드 변경이 아니라 '그 변경이 옳음의 증명' — 3장 규모 감각의 재회" },
  ], { y: 4.15, rowH: 0.95 });
  s.addNotes("39장 diff+41장 테스트의 비율 관찰로 마무리. S3의 590배가 커밋 단위에서도 재현됨.");
}

// ---------- S43 릴리스 노트와의 대응
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T2", title: "노트 한 줄 ↔ 커밋 ↔ 테스트 — 3점 연결", n: 48, total: T, weekLabel: WK });
  const pts = [
    ["릴리스 노트", "\"Fix a possible heap-buffer\noverflow on 32-bit builds.\"", C.prim],
    ["커밋", "git log --grep='heap-buffer'\n→ a1b2c3d (37장)", LAYERS[4].c],
    ["테스트", "heapovf-1.1 — 같은 커밋에\n포함 (41장)", LAYERS[6].c],
  ];
  pts.forEach((pt, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 3.9, h: 1.75, rectRadius: 0.08, fill: { color: pt[2] }, shadow: shadow() });
    s.addText(pt[0], { x: x + 0.22, y: 2.28, w: 3.5, h: 0.42, fontFace: F, fontSize: 16, bold: true, color: i === 1 ? "241D04" : C.white, margin: 0 });
    s.addText(pt[1], { x: x + 0.22, y: 2.78, w: 3.5, h: 0.95, fontFace: MONO, fontSize: 10.5, color: i === 1 ? "3E3208" : "EAF2FB", margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 2) arrow(p, s, x + 3.91, 2.97, x + 4.2, 2.97, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "3점이 다 연결되면 사례 완성", desc: "노트 문구가 커밋 제목에 있고, 커밋에 테스트가 있고, 테스트는 부모 빌드에서 실패한다 — 시연(53장~)의 전부" },
  ], { y: 4.35, rowH: 0.95 });
  band(p, s, "노트를 grep 하면 커밋이 나오고, 커밋을 show 하면 테스트가 나온다 — 3점 왕복이 역추적", { y: 5.75 });
  s.addNotes("이 3점 연결이 역추적 절차(45장 기준 그림)의 한 바퀴. 하나라도 비면 의심.");
}

// ---------- S44 부모 커밋 빌드 준비 (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 3.54.1", type: "T5", title: "부모 커밋 빌드 — 시연 사전 준비물 2개", n: 49, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 2.3,
    lines: [
      "$ git checkout a1b2c3d^ && make sqlite3      # 부모 = 수정 전",
      "$ mv sqlite3 /tmp/wk14/sqlite3-before",
      "$ git checkout a1b2c3d  && make sqlite3      # 수정",
      "$ mv sqlite3 /tmp/wk14/sqlite3-after",
      "$ ls -l /tmp/wk14/sqlite3-{before,after}     # 준비 완료",
    ],
  });
  codePanel(p, s, {
    y: 4.4, h: 1.3, size: 12,
    header: "주의 — 시연 전에 반드시 (큐시트)",
    lines: [
      "바이너리 2개 사전 빌드 필수 — 자리에서 빌드하면 1분을 넘긴다",
      "32비트+ASan 빌드라면 빌드 시간 배로 — 전날 밤에",
    ],
    hl: [0],
  });
  s.addNotes("T5 스타일(명령+검증) 준비 슬라이드. 시연 안내(53장)로 직결.");
}

// ---------- S45 역추적 절차 요약 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 정리", type: "T4", title: "역추적 절차 — 노트에서 테스트까지 5단계", n: 50, total: T, weekLabel: WK });
  const st2 = [
    ["릴리스 노트", "\"한 줄\"", "releaselog/3_54_1"],
    ["티켓·포럼", "맥락", "forum · timeline"],
    ["커밋", "부모 P · 수정 M", "git log --grep"],
    ["diff", "수정 위치 확정", "git show"],
    ["테스트", "재현·회귀", ".test 케이스"],
  ];
  st2.forEach((st, i) => {
    const x = MAR + i * 2.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.3, w: 2.3, h: 1.9, rectRadius: 0.09, fill: { color: i === 4 ? C.accentSoft : C.tint }, line: i === 4 ? { color: C.accent, width: 1.5 } : undefined, shadow: shadow() });
    s.addText(String(i + 1), { x: x + 0.18, y: 2.42, w: 0.8, h: 0.45, fontFace: F, fontSize: 22, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: x + 0.18, y: 2.92, w: 1.95, h: 0.42, fontFace: F, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.18, y: 3.36, w: 1.95, h: 0.32, fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
    s.addText(st[2], { x: x + 0.18, y: 3.7, w: 1.95, h: 0.42, fontFace: MONO, fontSize: 9.5, color: C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + 2.31, 3.25, x + 2.49, 3.25, { width: 2.5 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 4.6, w: 12.33, h: 0.6, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
  s.addText("되돌아가는 화살표도 있다 — 테스트가 실패하면 diff 이해가 틀렸다 : 다시 3단계로", { x: MAR + 0.25, y: 4.6, w: 11.8, h: 0.6, valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  s.addNotes("기준 그림(15주 재사용). 명령은 각 단계 아래 작게 — 그림이 주인공.");
}

// ---------- S46 이 버그가 말하는 계층
{
  const s = p.addSlide();
  frame(p, s, { block: "버그 사례 · 정리", type: "T2", title: "이 버그가 말하는 계층 — 버그 유형과 구조의 관계", n: 51, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "경계 산술 버그 → 계층 하단", desc: "크기·주소를 다루는 VDBE·B-Tree·Pager — 32/64비트 차이가 보이는 곳도 여기 (후보 ①)" },
    { lead: "상태 머신 버그 → Pager·WAL", desc: "\"리셋 시점\" 같은 순서 결함은 상태를 소유한 층에서 — WAL-reset (후보 ②)" },
    { lead: "잘못된 결과 → 플래너", desc: "크래시 없이 조용히 틀리는 게 가장 무서운 부류 — SLT가 노리는 영역 (7장)" },
  ], { rowH: 1.25 });
  band(p, s, "버그의 '향(香)'을 맡으면 계층이 보인다 — 15주 종합의 도구가 된다", { y: 5.75 });
  s.addNotes("범화(汎化) 슬라이드 — 15주 종합에서 '버그 유형→계층 매핑'으로 재등장.");
}

// ---------- D5 섹션: 역사 읽기와 실증 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 5, title: "역사 읽기와 실증", bridge: "역추적 절차를 익혔다", q: "git이 말해주는 '언제 왜'를 듣고 증명하자", n: 52, total: T, weekLabel: WK });
}

// ---------- S47 Fossil이 원본
{
  const s = p.addSlide();
  frame(p, s, { block: "저장소와 역사", type: "T2", title: "Fossil이 원본 — GitHub은 미러다", n: 53, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.6, y: 1.85, w: 6.1, h: 1.5, rectRadius: 0.08, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("Fossil — sqlite.org/src", { x: 3.6, y: 2.0, w: 6.1, h: 0.5, align: "center", fontFace: MONO, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("공식 저장소 · 체크인·티켓·위키가 함께 사는 단일 도구\n— SQLite 팀이 Fossil도 직접 만들어 씀", { x: 3.75, y: 2.52, w: 5.8, h: 0.72, align: "center", fontFace: F, fontSize: 11.5, color: "C9DCEC", margin: 0, lineSpacingMultiple: 1.12 });
  arrow(p, s, 6.65, 3.4, 6.65, 3.85, { width: 2.5 });
  s.addText("동기화 (거의 실시간)", { x: 7.0, y: 3.42, w: 3.2, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.6, y: 3.9, w: 6.1, h: 1.1, rectRadius: 0.08, fill: { color: C.tint }, line: { color: C.primMid, width: 1.5 } });
  s.addText("GitHub — sqlite/sqlite (미러)", { x: 3.6, y: 4.02, w: 6.1, h: 0.45, align: "center", fontFace: MONO, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
  s.addText("읽기 전용 · git 명령으로 역사 탐구 가능 — 수업은 이쪽으로", { x: 3.75, y: 4.48, w: 5.8, h: 0.35, align: "center", fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  card(p, s, { x: MAR, y: 5.2, w: 12.33, h: 1.65, fill: C.tint2, title: "왜 git으로 배우나", body: "Fossil 체크인 ≈ git 커밋(해시 체계는 다름) — git log/blame/-S의 습관이\n다른 프로젝트에도 그대로 이식된다", tY: 5.42, ts: 14.5 });
  s.addNotes("관계 그림: 원본=Fossil(체크인·티켓·위키 통합), 미러=GitHub. 우리 트리는 shallow clone(HEAD=3.54.1).");
}

// ---------- S48 git log -S (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "저장소와 역사", type: "T5", title: "git log -S — 함수의 탄생을 찾는 pickaxe", n: 54, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.2,
    lines: [
      "$ git log -S 'sqlite3VdbeAssertMayAbort' --oneline",
      "$ git log -S 'heap-buffer' --oneline -- src/",
    ],
  });
  codePanel(p, s, {
    y: 3.44, h: 1.64, size: 12,
    header: "-S (pickaxe)의 뜻 (구조)",
    lines: [
      "해당 문자열이 '추가되거나 제거된' 커밋만 출력",
      "  → 함수 정의가 처음 나타난 커밋 = 탄생",
      "  → 사라진 커밋 = 개명/제거 — 리팩터링사까지",
    ],
    hl: [0],
    note: "\"이 함수는 언제 왜 생겼나\" — 코드에 없는 질문에 역사가 답한다",
  });
  s.addNotes("이름 감 잡기: -S'함수명' 한 방으로 첫 커밋의 메시지·당시 테스트까지 동시에.");
}

// ---------- S49 git blame (T5+T3)
{
  const s = p.addSlide();
  frame(p, s, { block: "저장소와 역사", type: "T5", title: "git blame — \"누가\"가 아니라 \"언제 왜\"", n: 55, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 0.85,
    lines: [
      "$ git blame -L 777,790 src/vdbeaux.c     # 21장 그 줄들",
    ],
  });
  codePanel(p, s, {
    y: 3.09, h: 1.64, size: 12,
    header: "출력 형식 (구조 예시)",
    lines: [
      "a1b2c3d (저자 2025-03-04 777) int sqlite3VdbeAssertMayAbort(...){",
      "e4f5a6b (저자 2023-11-20 780)   while( (pOp = opIterNext(&sIter))!=0 ){",
      "  → 그 줄의 커밋으로 이동: git show a1b2c3d   ← 여기서 '왜'를 읽는다",
    ],
    hl: [2],
    note: "blame의 끝은 사람이 아니라 커밋 메시지 — 지적이 아니라 이유 찾기 도구",
  });
  band(p, s, "저자 컬럼은 부수물 — 시점(언제)과 커밋(왜)의 2열로 읽는 습관", { y: 5.6 });
  s.addNotes("-L로 21장 발죽 줄(777~790) 지정. blame→show 체인이 오늘의 핵심 동작.");
}

// ---------- S50 공개 도메인·기여 불받음
{
  const s = p.addSlide();
  frame(p, s, { block: "저장소와 역사", type: "T2", title: "공개 도메인 · 기여 불받음 — 일관성의 원천", n: 56, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "저작권 없는 코드", desc: "누구나 어떤 목적으로나 무료 사용 — 라이선스 헤더조차 없다 (25장 blessing은 저작권 포기 선언)" },
    { lead: "외부 패치를 받지 않는다", desc: "수정은 소수의 코어 팀만 — 스타일·구조가 25년 유지되는 제도적 이유" },
    { lead: "우리 수업에도 그대로", desc: "발죽이 주차마다 같은 관습으로 읽힌 것 — 확장은 API(8주·13주)로, 내부 수정은 팀으로" },
  ], { rowH: 1.25 });
  band(p, s, "\"작은 팀 + 큰 테스트 + 문 문화\" — 코드가 오래 사는 조합의 한 전형", { y: 5.7 });
  s.addNotes("기여 정책은 저장소 README 참조. 25년 일관성=읽기 학습의 최대 수혜.");
}

// ---------- S51 커뮤니티 읽을거리
{
  const s = p.addSlide();
  frame(p, s, { block: "저장소와 역사", type: "T2", title: "커뮤니티 읽을거리 — 강의가 끝난 뒤의 흐름", n: 57, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["채널", "주소", "보는 법"],
    colW: [3.3, 4.6, 4.43],
    rows: [
      ["포럼", "sqlite.org/forum", "버그 보고·설계 논의가 실시간으로"],
      ["릴리스 노트", "sqlite.org/releaselog/…", "분기별 — 오늘 33장의 시작점"],
      ["연간 보고서", "sqlite.org/annualreport.html", "팀의 우선순위와 통계"],
      ["뉴스", "sqlite.org/news.html", "짧은 공지 — 패치 흐름 파악"],
      ["체크인 타임라인", "sqlite.org/src/timeline", "살아있는 역사 — 36장의 현장"],
    ],
    rowH: 0.56, fs: 12,
  });
  band(p, s, "공식 문서 체계가 곧 '소스 바깥의 소스' — 다음 장에서 전체 지도로 정리", { y: 5.7 });
  s.addNotes("지속 학습 경로 — 15주 종합 후에도 붙잡을 손잡이 목록.");
}

// ---------- S52 코드 밖 문서 총목록 표
{
  const s = p.addSlide();
  frame(p, s, { block: "코드 바깥의 소스", type: "T2", title: "코드 밖 문서 총목록 — 강의 주차 매핑", n: 58, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["문서", "다루는 것", "만난 주차"],
    colW: [3.9, 5.13, 3.3],
    rows: [
      ["arch.html", "시스템 아키텍처 개관", "2주 · 3주"],
      ["fileformat2.html", "디스크 파일 포맷 (B-Tree·레코드)", "10주"],
      ["lockingv3.html", "잠금·WAL 운용 모델", "11주"],
      ["testing.html", "테스트 체계 전체", "오늘 (14주)"],
      ["th3.html", "TH3 상품 소개", "오늘 (6장)"],
      ["releaselog/3_54_1.html", "이 버전의 변경·수정", "오늘 (33장~)"],
    ],
    rowH: 0.56, fs: 12, hlRow: 3,
  });
  band(p, s, "코드 8계층 + 문서 6편 = 강의 전체의 재료 창고 — 15주 만렙 그림의 배경", { y: 5.9 });
  s.addNotes("1~13주에서 이미 썼던 문서들의 회수 장. vtab.html·fts5.html(13주)도 같은 체계.");
}

// ---------- S53 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 5", type: "T6", title: "시연 안내 — 수정 전·후 바이너리 2개", n: 59, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.7, w: 12.33, h: 1.05, rectRadius: 0.08, fill: { color: C.tint }, shadow: shadow() });
  s.addText("목표: 44장에서 준비한 두 바이너리로 버그의 before·after를 1분 안에 보여준다", { x: MAR + 0.25, y: 1.7, w: 11.8, h: 1.05, valign: "middle", fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  card(p, s, { x: MAR, y: 3.0, w: 6.0, h: 1.75, fill: C.tint2, title: "흐름 4단계", body: "① before — 잘못된 결과/ASan 리포트\n② after — 올바른 결과\n③ diff — 커밋 그대로\n④ 테스트 1개 통과", tY: 3.2, ts: 15 });
  card(p, s, { x: 6.8, y: 3.0, w: 6.03, h: 1.75, fill: C.tint2, title: "준비물 체크", body: "/tmp/wk14/sqlite3-{before,after} 2개 (44장)\nrepro.sql · 터미널 2창 · 시간 부족 시 ①②만", tY: 3.2, ts: 15 });
  band(p, s, "1분 원칙 — 전부 사전 빌드, 자리에서 빌드하지 않는다", { y: 5.3 });
  s.addNotes("실패 대비: ①+②만 보여도 before/after는 완결. ③④는 시간 여유일 때.");
}

// ---------- S54 시연 ① (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 5", type: "T6", title: "시연 ① — 수정 전 바이너리: 잘못된 결과", n: 60, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 2.2,
    lines: [
      "$ /tmp/wk14/sqlite3-before --asan repro.sql",
      "==1234==ERROR: AddressSanitizer: heap-buffer-overflow ...",
      "WRITE of size N at ... (형식 예시 — 실화면은 시연)",
    ],
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 4.3, w: 12.33, h: 1.0, rectRadius: 0.08, fill: { color: C.accentSoft }, shadow: shadow() });
  s.addText("말할 것: \"이 순간까지 사용자는 아무 잘못 없다 — SQL은 멀쩡하다\"", { x: MAR + 0.25, y: 4.3, w: 11.8, h: 1.0, valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.accentText, margin: 0 });
  s.addNotes("ASan 리포트의 지점이 39장 diff 위치와 일치함을 미리 확인해 둘 것.");
}

// ---------- S55 시연 ② (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 5", type: "T6", title: "시연 ② — 수정 후 바이너리: 올바른 결과", n: 61, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.7,
    lines: [
      "$ /tmp/wk14/sqlite3-after --asan repro.sql",
      "(쿼리 결과 정상 출력 · ASan 침묵)",
    ],
  });
  card(p, s, { x: MAR, y: 3.8, w: 6.0, h: 1.62, fill: C.tint2, title: "같은 SQL, 다른 세계", body: "before/after — 코드 차이는 몇 줄(39장)\n환경(32비트)과 입력(repro.sql)은 동일", tY: 4.0, ts: 15 });
  card(p, s, { x: 6.8, y: 3.8, w: 6.03, h: 1.62, fill: C.tint2, title: "여기서 멈추지 않는다", body: "\"왜 고쳐졌는지\"는 diff가 말해준다 — 다음 장", tY: 4.0, ts: 15 });
  s.addNotes("diff로 넘어가는 다리. 64비트 데모 환경에선 재현 자체가 안 됨을 짚기(34장).");
}

// ---------- S56 시연 ③ (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 5", type: "T6", title: "시연 ③ — diff 화면: 커밋 그대로", n: 62, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 0.85,
    lines: [
      "$ git show a1b2c3d             # 39장 화면의 실물",
    ],
  });
  codePanel(p, s, {
    y: 3.09, h: 1.49, size: 12,
    header: "짚을 3점 (실화면을 보며)",
    lines: [
      "1. 수정 줄 수 — 몇 줄 안 됨 (42장)",
      "2. 같은 커밋의 test/ 파일 — 재현 테스트 (41장)",
      "3. 커밋 메시지의 원인 설명 (38장)",
    ],
    hl: [1],
  });
  s.addNotes("여기까지가 '역사 읽기'의 전 과정 — 마지막은 테스트로 증명.");
}

// ---------- S57 시연 ④ (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 5", type: "T6", title: "시연 ④ — 테스트 케이스 통과 확인", n: 63, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.75, h: 1.9,
    lines: [
      "$ make testfixture                        # main.mk:1855",
      "$ ./testfixture test/<해당>.test          # 파일 1개만 — make test 금지",
      "  ... heapovf-1.1 ... Ok                  (형식 예시)",
    ],
  });
  card(p, s, { x: MAR, y: 4.0, w: 6.0, h: 1.62, fill: C.tint2, title: "보여줄 반전", body: "같은 테스트를 before 빌드로 돌리면 실패\n— 테스트야말로 버그의 존재 증명", tY: 4.2, ts: 15 });
  card(p, s, { x: 6.8, y: 4.0, w: 6.03, h: 1.62, fill: C.tint2, title: "수업 원칙 재회", body: "make test는 수십 분 — 단일 파일로\n좁게 검증하는 법(29장 각주)의 실전", tY: 4.2, ts: 15 });
  s.addNotes("testfixture로 단일 파일 실행이 오늘의 실용 수확. before/after 대조가 클라이맥스.");
}

// ---------- S58 회수 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 5 · 회수", type: "T6", title: "회수 — 이 버그를 잡은 것은 코드가 아니라 테스트였다", n: 64, total: T, weekLabel: WK });
  s.addText("\"이 버그를 잡은 것은\n코드가 아니라 테스트였다\"", { x: MAR, y: 1.9, w: 12.33, h: 1.4, fontFace: F, fontSize: 34, bold: true, color: C.primDeep, margin: 0, lineSpacingMultiple: 1.15 });
  rows3(p, s, [
    { lead: "발견도", desc: "ASan·퍼징·이상 주입 — 10~13장의 세계가 먼저 웃었다" },
    { lead: "정의도", desc: "재현 테스트가 버그를 정의 — 41장" },
    { lead: "증명도", desc: "before 실패·after 통과 — 시연 ④" },
  ], { y: 3.4, rowH: 0.75 });
  band(p, s, "코드는 마지막 3줄일 뿐 — 나머지 30줄은 전부 테스트였다 (42장)", { y: 6.3 });
  s.addNotes("핵심 메시지의 시연 근거판. 3장·42장 콜백으로 마무리.");
}

// ---------- S59 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 65, total: T, weekLabel: WK });
  const stmts = [
    ["테스트는 사양서다", "기대 결과가 붙은 SQL 블록 — 문서가 못 준 밀도로 동작을 정의한다"],
    ["매크로는 계기판이다", "assert·ALWAYS/NEVER·testcase — 디버그 빌드에만 사는 검증의 센서들"],
    ["역사가 이유를 안다", "노트→티켓→커밋→diff→테스트 — \"왜\"는 코드가 아니라 저장소에 있다"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 각각 26장·17~24장·45장의 요약.");
}

// ---------- S60 "코드는 역사다" 요약 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T4", title: "코드는 역사다 — 3면체 요약", n: 66, total: T, weekLabel: WK });
  const faces = [
    ["코드", "what", "src/ 223,293줄\n8계층·구조체·함수", C.prim],
    ["테스트", "how it should be", "test/ 489,129줄 · TH3 · SLT\n기대값 = 사양", LAYERS[4].c],
    ["커밋", "why", "Fossil 체크인·메시지·diff\n\"왜\"의 보관소", LAYERS[6].c],
  ];
  faces.forEach((f2, i) => {
    const x = MAR + i * 4.21;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.95, w: 3.9, h: 2.5, rectRadius: 0.09, fill: { color: f2[3] }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.25, y: 2.15, w: 3.4, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: i === 1 ? "241D04" : C.white, margin: 0 });
    s.addText(f2[1], { x: x + 0.25, y: 2.7, w: 3.4, h: 0.35, fontFace: MONO, fontSize: 12, bold: true, color: i === 1 ? "5C4708" : "FFD9A0", margin: 0 });
    s.addText(f2[2], { x: x + 0.25, y: 3.15, w: 3.4, h: 1.1, fontFace: F, fontSize: 12, color: i === 1 ? "3E3208" : "EAF2FB", margin: 0, lineSpacingMultiple: 1.2 });
  });
  s.addShape(p.shapes.OVAL, { x: 5.5, y: 4.75, w: 2.3, h: 1.0, fill: { color: C.accent }, shadow: shadow() });
  s.addText("1개의 소프트웨어", { x: 5.5, y: 4.75, w: 2.3, h: 1.0, align: "center", valign: "middle", fontFace: F, fontSize: 11.5, bold: true, color: C.white, margin: 0 });
  arrow(p, s, 2.45, 4.5, 6.3, 5.15, { color: C.primMid, width: 1.5 });
  arrow(p, s, 6.65, 4.5, 6.65, 5.15, { color: C.primMid, width: 1.5 });
  arrow(p, s, 10.85, 4.5, 7.0, 5.15, { color: C.primMid, width: 1.5 });
  band(p, s, "한 면만 읽으면 절반 — 코드(1~12주) 위에 테스트와 역사(14주)가 얹혀야 전체다", { y: 6.1 });
  s.addNotes("기준 그림 3면체: what/how/why. 15주 만렙 그림의 재료.");
}

// ---------- S61 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 종합: 세 번의 변경, 그리고 일반화", n: 67, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "세 변경을 재시연", desc: "키워드(4주)·문법(5주)·함수(8주) — 오늘 배운 diff 읽기로 다시 본다" },
    { lead: "8계층 만렙 그림", desc: "15주 전부가 찬 기준 그림 최종판 — 오늘의 3면체가 배경에" },
    { lead: "다른 코드베이스로", desc: "방법론 4단계+역추적 절차는 SQLite가 아니라 '읽는 법' — 이식 편" },
  ], { rowH: 1.15 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.25, w: 12.33, h: 1.0, rectRadius: 0.08, fill: { color: C.accentSoft }, shadow: shadow() });
  s.addText("가져올 것: 오늘의 선정 버그 사례(33~45장) — 다음 주 종합의 재료", { x: MAR + 0.25, y: 5.25, w: 11.8, h: 1.0, valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.accentText, margin: 0 });
  s.addNotes("넘겨줄 것 명시: 선정 버그 사례·역추적 절차(계획 15주 '지난주가 넘겨준 것').");
}

// ---------- S62 읽어볼 것 (dark + 버전 배지)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 68, total: T, weekLabel: WK });
  const rds = [
    ["sqlite.org/testing.html", "오늘 3~16장의 원문 — 수치 전부 여기서"],
    ["test/select1.test", "1,260줄 — 25~28장 형식으로 끝까지 읽어보기"],
    ["releaselog/3_54_1.html + 타임라인", "선정 버그의 노트 한 줄 → 체크인 코멘트까지 직접"],
  ];
  rds.forEach((r, i) => {
    const y = 1.85 + i * 1.1;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 7.3, h: 0.92, rectRadius: 0.07, fill: { color: C.darkPanel }, line: { color: C.darkLine, width: 1 } });
    s.addText(r[0], { x: MAR + 0.25, y: y + 0.08, w: 6.8, h: 0.4, fontFace: MONO, fontSize: 13, bold: true, color: C.primMid, margin: 0 });
    s.addText(r[1], { x: MAR + 0.25, y: y + 0.5, w: 6.8, h: 0.36, fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  });
  s.addText("SQLite 소스 분석 — 다음 주: 종합·일반화", { x: MAR, y: 5.5, w: 7.3, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.3, y: 4.85, w: 4.5, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.3, y: 5.02, w: 4.5, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.3, y: 5.48, w: 4.5, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("14 / 15주", { x: 8.3, y: 5.9, w: 4.5, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("마지막 독서 3편 — 모두 '코드 바깥' 자료로 마무리. 다음 주 예고로 강의 종료.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week14_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 62 slides"));
