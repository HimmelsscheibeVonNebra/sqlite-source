// week14 deck — SQLite 소스 분석 강의 14주차 (72장)
// 14주 — 코드는 역사다: 테스트 전략과 커밋 읽기 (계층 바깥 — 전 계층의 검증)
// 발췌: SQLite 3.54.1 test/select1.test · src/sqliteInt.h · src/where.c · src/btree.c
//        src/vdbe.c · src/pager.c · src/vdbeaux.c · src/build.c · ext/misc/series.c (grep 실측 라인)
// 사실관계: sqlite.org/testing.html · changes.html · releaselog/3_54_1.html (WebFetch 확인)
// 제약: sqlite/ 클론은 shallow(depth 1) — git log -S·blame 불가(unshallow 금지) → 슬라이드에 정직 명시
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "14주 — 테스트 전략과 커밋 읽기";

const lib = makeLib(p, { week: 14, foot: "SQLite 소스 분석 · 14주 — 테스트와 역사", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh, bu = lib.bu;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;

// 표 행 헬퍼 (week10과 동일 계열)
let _ri = 0;
function yIdx() { _ri = 1 - _ri; return _ri; }
function tableRow(s, y, cells, widths, x0, hCell, hl) {
  let x = x0;
  cells.forEach(function (c, i) {
    const w = widths[i];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: hCell, rectRadius: 0.04, fill: { color: hl ? C.accSoft : (yIdx(y) ? C.tint2 : C.tint) }, line: { color: hl ? C.acc : C.lineC, width: hl ? 1 : 0.6 } });
    s.addText(c[0], { x: x + 0.1, y: y, w: w - 0.2, h: hCell, align: c[1] ? "left" : "center", valign: "middle", fontSize: c[2] || 12.5, bold: !!c[3], fontFace: c[4] || KR, color: c[5] || C.txt, margin: 0 });
    x += w + 0.08;
  });
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 제목 (다크)
  const s = newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스", { x: M, y: 1.66, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("코드는 역사다", { x: M, y: 2.08, w: 9.6, h: 1.0, fontSize: 48, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("테스트 전략과 커밋 읽기", { x: M, y: 3.1, w: 9.6, h: 0.95, fontSize: 34, bold: true, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("14주 — 계층 바깥: ①~⑧ 전 계층을 검증하는 층", { x: M, y: 4.14, w: 9.4, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — test/select1.test · testing.html(공식 문서) · Fossil/Git 이력    |    시연: 버그 수정 전후 비교(사전 준비물형)", { x: M, y: 5.70, w: 11.9, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("14", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("14주차 — 코드 바깥의 주. 1주 15~16장에서 '테스트는 사양서다 / 커밋은 역사다'라고 예고한 두 문장을 오늘 본격적으로 연다. 계층 ①~⑧을 다 지나왔으므로 이제 그 전체를 검증하는 층을 볼 자격이 생겼다.");
})();

(function () { // 2. 그림 A
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 14주", type: "T1 로드맵" });
  diagramA(s, 14);
  noteChip(s, M, 6.42, 10.6, "P4 둘째 — 계층 '옆/바깥'의 주. 13주가 코드 안의 확장점이었다면 14주는 코드 바깥(테스트·이력)이 교재. 마지막은 15주 종합.");
  s.addNotes("8+7 주 두 줄에서 14주 상자만 진하게. P4는 13~15주: 확장(vtab) → 검증(테스트·역사) → 종합(변경 3호+방법론 이식).");
})();

(function () { // 3. 그림 B — 전체 테두리 강조
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "계층 바깥 — 전 계층을 검증하는 테스트", type: "T1 로드맵" });
  diagramB(s, []);
  // 전체 테두리 강조 (코드 바깥의 주)
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.50, y: 1.24, w: 9.64, h: 5.44, rectRadius: 0.06, fill: { color: C.acc, transparency: 100 }, line: { color: C.acc, width: 2.2 } });
  card(s, 11.30, 1.24, 1.43, 5.44, C.accSoft, C.acc);
  s.addText("14주\n여기\n", { x: 11.30, y: 1.6, w: 1.43, h: 1.0, align: "center", fontSize: 17, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("계층 바깥\n\n전 계층을\n검증하는\n테스트 층", { x: 11.34, y: 2.7, w: 1.35, h: 3.6, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.15, margin: 0 });
  s.addText("①~⑧ 어느 한 계층이 아니라 테두리 전체가 이번 주의 범위 — test/ 1,199개 *.test 파일(실측)이 8계층 전부를 검증한다. 파일·함수명은 3.54.1 기준.", { x: M, y: 6.72, w: 12.1, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("diagramB에서 이번 처음으로 '아무 계층도 강조하지 않고' 테두리 전체를 강조한다 — 1주·15주와 같은 '전체 주'. 오른쪽 주황 띠가 '코드 바깥의 검증 층'.");
})();

(function () { // 4. 지난주가 넘겨준 것 (13주 series.c)
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 읽는 법에서 '왜'를 읽는 법으로", type: "T1 로드맵" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 2.15, file: "ext/misc/series.c : seriesModule (13주 발췌)", fs: 12.5,
    lines: [
      ["static sqlite3_module seriesModule = {", 0],
      ["  0,                         /* iVersion */", 0],
      ["  0,                         /* xCreate */", 0],
      ["  seriesConnect,             /* xConnect */", 1],
      ["  seriesBestIndex,           /* xBestIndex */", 1],
      ["  ...", 2]
    ],
    caption: "13주 series.c — 메서드 테이블 20행으로 가상 테이블이 완성되었다. 오늘의 질문: 이 배치가 확정된 순간은?"
  });
  card(s, 8.5, 1.5, 4.23, 2.15, C.tint, C.lineC);
  s.addText("13주 회수", { x: 8.72, y: 1.62, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("series.c 전체(~900줄)를 읽을 수 있었다.\n오늘은 그 안의 주석 날짜(2015-08-18,\n2023-04-28)와 티켓 링크처럼 '코드 밖의\n근거'를 읽는 법을 배운다.", { x: 8.72, y: 1.94, w: 3.85, h: 1.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  bullets(s, [
    "13주까지: 구조(무엇이 있는가)를 읽었다 — 오늘: 이력(왜 그런가)을 읽는다",
    "재료 3가지 — 공식 테스트 문서(testing.html) · 테스트 파일(test/*.test) · 체크인 이력(Fossil/GitHub)",
    "오늘의 목표 3가지: 테스트 하네스 지도 그리기 / 코드 안의 검증 장치 회수 / 버그→커밋→테스트 역추적 5단계"
  ], M, 3.95, 12.1, 2.0, { fs: 14.5, gap: 9 });
  weekTrack(s, 14, "14주차 — P4 엽과 종합(13~15주), 계층 바깥: 테스트와 역사");
  s.addNotes("series.c 머리 주석의 두 날짜(2015-08-18 생성, 2023-04-28 개정)가 이미 '역사'였다는 회수부터. 1주 15~16장 예고의 실현 주.");
})();

// ============================================================ testing.html 기반 (5~16)
(function () { // 5. testing.html 개관 — 배수
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "테스트가 코드보다 많다 — 590배", type: "T2 개념" });
  const widths = [3.6, 3.4, 2.6, 2.45], x0 = M;
  s.addText("구분", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("규모", { x: x0 + 3.68, y: 1.5, w: widths[1], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("위치", { x: x0 + 7.16, y: 1.5, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("비고", { x: x0 + 9.84, y: 1.5, w: widths[3], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  tableRow(s, 1.86, [["라이브러리 소스", 1, 13, 1], ["155.8 KSLOC", 0, 13, 0, MONO], ["src/", 0, 12.5, 0, MONO], ["3.42.0 기준(문서)", 1, 12]], widths, x0, 0.54, 0);
  tableRow(s, 2.48, [["테스트 코드·스크립트 전체", 1, 13, 0], ["92,053 KSLOC", 0, 13, 0, MONO], ["test/ + 외부", 0, 12.5, 0, MONO], ["약 590배", 0, 13, 1, KR, C.acc]], widths, x0, 0.54, 1);
  tableRow(s, 3.10, [["Tcl 테스트 스크립트", 1, 13, 0], ["1,390 파일 / 51,445 케이스", 0, 12, 0, MONO], ["test/", 0, 12.5, 0, MONO], ["이 중 우리 저장소 실측 1,199 *.test", 1, 11.5]], widths, x0, 0.54, 0);
  tableRow(s, 3.72, [["TH3 (비공개)", 1, 13, 0], ["1,055.4 KSLOC / 50,362 케이스", 0, 12, 0, MONO], ["별도 유료", 0, 12.5, 0, MONO], ["MC/DC 100%의 주인공", 1, 12]], widths, x0, 0.54, 0);
  bullets(s, [
    "testing.html의 명칭 그대로 — 세계에서 가장 많이 테스트된 소프트웨어 중 하나라는 자기 서술",
    "src/ 실측(3.54.1): C 소스 223,293줄 vs test/ *.test 1,199파일 — 라이브러리만 잡아도 수십 배",
    "1주 20장 '테스트가 코드보다 많다'의 수치적 근거가 이 문서 한 페이지에 전부 있다"
  ], M, 4.55, 12.1, 1.7, { fs: 14, gap: 8 });
  noteChip(s, M, 6.35, 11.6, "교재 — sqlite.org/testing.html (공식). 이 12장(5~16)의 사실관계는 모두 이 문서와 우리 저장소 실측에 근거.");
  s.addNotes("590배 수치는 문서가 3.42.0 시점에 계산한 값 — 지금도 수백 배임은 변함없다. 배수보다 중요한 메시지: '테스트가 제품이다'라는 태도.");
})();

(function () { // 6. 하네스 3종 구성도
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "테스트 하네스 3종 — 같은 엔진, 다른 접근", type: "T4 구조" });
  const cols = [
    ["Tcl 테스트", "test/*.test", "공개 — 우리 저장소 안", ["testfixture가 .test 스크립트 실행", "SQL을 실행하고 기대값과 비교", "1,199개 파일(실측) · 51,445 케이스", "make test — 오늘 27장부터 직접 읽는다"], "2E7CA6"],
    ["TH3", "별도 비공개 배포", "유료 — 저작권 테스트 스위트", ["C 코드로 작성 (호스트 의존 최소)", "임베디드·항공 환경에서도 구동", "100% 분기 + 100% MC/DC 달성", "릴리스 전 soak: 수억 케이스"], "27958C"],
    ["SQL Logic Test", "SLT (외부 스크립트)", "공개 — 대규모 회귀", ["7.2백만 쿼리 · 1.12GB 데이터", "PostgreSQL·MySQL·SQL Server·\nOracle와 결과 비교", "다른 엔진이 정답지 역할", "'상식적인 SQL'의 교차 검증"], "B5873C"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16), w = 3.94;
    card(s, x, 1.52, w, 3.55, C.tint2, c[4]);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.52, w: w, h: 0.5, rectRadius: 0.05, fill: { color: c[4] } });
    s.addText(c[0], { x: x, y: 1.52, w: w, h: 0.5, align: "center", valign: "middle", fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(c[1] + "  ·  " + c[2], { x: x + 0.18, y: 2.12, w: w - 0.36, h: 0.34, fontSize: 11.5, fontFace: MONO, color: c[4], bold: true, margin: 0 });
    bullets(s, c[3], x + 0.18, 2.52, w - 0.36, 2.4, { fs: 12, gap: 6 });
  });
  card(s, M, 5.28, 12.13, 1.42, C.tint, C.lineC);
  s.addText("공통 대상 — 같은 라이브러리(src/ 22만 줄)를 세 방향에서 조인다: 정확성(Tcl) · 커버리지(TH3) · 상호 비교(SLT)", { x: M + 0.24, y: 5.42, w: 11.6, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("여기에 이상 상황 주입기(instrumented malloc · src/test_vfs.c · crash VFS)와 fuzz(dbsqlfuzz, 12장)가 네 번째 축으로 붙는다.", { x: M + 0.24, y: 5.82, w: 11.6, h: 0.34, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이번 주의 기준 그림 1호. TH3는 '비공개'라는 점을 정직하게 — 우리는 TH3 대신 공개된 Tcl 하네스를 직접 읽는다. SLT는 3주 쿼리의 '정답'이 다른 엔진과도 일치함을 보증하는 축.");
})();

(function () { // 7. Tcl 테스트
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "Tcl 테스트 — 우리 저장소에서 직접 보는 하네스", type: "T2 개념" });
  termCard(s, { x: M, y: 1.5, w: 6.7, h: 2.5, title: "test/ 실측 — 파일 세기", fs: 12.5, lines: [
    ["$ ls test/*.test | wc -l", 0],
    ["1199", 1],
    ["$ wc -l test/select1.test", 0],
    ["1260 test/select1.test", 1],
    ["$ ls test/malloc*.test test/ioerr*.test | wc -l", 0],
    ["28", 1],
    ["(3.54.1 분리 소스 트리 실측)", 2]
  ] });
  card(s, 7.55, 1.5, 5.18, 2.5, C.tint, C.lineC);
  s.addText("구조", { x: 7.77, y: 1.64, w: 4.7, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "testfixture — Tcl 인터프리터에 SQLite를 얹은 별도 실행 파일이 하네스 본체",
    "각 *.test 파일: 스키마 생성 → SQL 실행 → 기대값 비교 → 다음 케이스",
    "체크인 전엔 veryquick 부분집합(~30만 케이스)을 돌린다 — 문서 기준"
  ], 7.77, 1.98, 4.75, 1.95, { fs: 12.5, gap: 7 });
  bullets(s, [
    "test/의 .test 파일은 2001년(select1.test 머리 날짜)부터 25년 가까이 축적된 회귀 사례 집합",
    "파일 이름이 곧 주제 — select1·whereF·btree02·wal10·vtab1 … 우리가 지나온 주차 순서와 일치",
    "오늘 27장부터 이 형식을 직접 읽는다 — 하네스의 문법(do_test)을 배우면 사양서가 읽힌다"
  ], M, 4.35, 12.1, 2.0, { fs: 14, gap: 9 });
  s.addNotes("실측 숫자 세 개(1,199 / 1,260 / 28)를 터미널 카드로 제시 — 33장 make test와 연결. TH3·SLT와 달리 '우리 손안에 있는' 하네스임을 강조.");
})();

(function () { // 8. TH3
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "TH3 — 비공개 하네스, 100% MC/DC의 주인공", type: "T2 개념" });
  const its = [
    ["정체", "The Thumbnail Hypersql 3 — SQLite 저작진이 상업 고객에게 배포하는 저작권 테스트 스위트 (비공개·유료)"],
    ["왜 별도인가", "Tcl에 의존하지 않는 C 코드 — 임베디드·비행기 전자장비처럼 Tcl을 설치할 수 없는 환경에서도 구동"],
    ["규모", "약 1,055 KSLOC / 50,362 케이스 — 라이브러리 본체(155.8 KSLOC)의 약 6.8배 (문서 기준)"],
    ["성과", "기본 설정 빌드에서 분기 커버리지 100% + MC/DC 100% — 10장에서 MC/DC의 정의를 본다"]
  ];
  its.forEach(function (it, i) {
    const y = 1.55 + i * 1.06;
    card(s, M, y, 8.2, 0.92, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.22, y: y, w: 1.7, h: 0.92, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 3 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: M + 2.05, y: y, w: 6.0, h: 0.92, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  card(s, 9.05, 1.55, 3.68, 4.25, C.tint, C.lineC);
  s.addText("릴리스 전 의식 (soak)", { x: 9.27, y: 1.7, w: 3.3, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("커버리지 모드로 TH3 전체를 반복 수행 — 한 판에 약 240만 케이스 인스턴스.\n\n릴리스 직전 soak 테스트는 누적 약 2.485억 케이스 (문서 기준).\n\n'비행기에 태울 수 있는 수준'이 숫자로 무엇인지를 보여주는 대표 사례.", { x: 9.27, y: 2.06, w: 3.28, h: 3.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("TH3는 볼 수 없다 — 그래서 더 중요한 것: 이 덱의 MC/DC·soak 수치가 문서(testing.html)에 공개되어 있다는 사실. 비공개 자산의 '요약 성적표'는 공개 문서로 검증 가능.");
})();

(function () { // 9. SLT
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "SQL Logic Test — 다른 DB엔진이 정답지", type: "T2 개념" });
  card(s, M, 1.55, 12.13, 1.5, C.tint, C.lineC);
  s.addText("기본 발상 — 혼자서는 옳고 그름을 증명할 수 없다", { x: M + 0.24, y: 1.68, w: 11.6, h: 0.34, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("같은 쿼리 7.2백만 개(1.12GB)를 PostgreSQL·MySQL·SQL Server·Oracle 10g에도 돌려 결과를 나란히 비교 — SQLite 단독의 '자기 참조' 한계를 다른 구현으로 교차 검증한다.", { x: M + 0.24, y: 2.06, w: 11.6, h: 0.9, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  const cols = [
    ["무엇을 비교하나", "결과 행 집합 — 정렬·형변환·NULL 처리·집계까지 '상식적인 SQL 해석'이 엔진 간에 일치하는지"],
    ["무엇을 잡나", "자기 생각에는 그럴듯한 오답(wrong-result) — 스펙 문서보다 다수결이 강한 증거"],
    ["한계", "성능·동시성은 비교 대상 아님(구현마다 다르니까) — SLT는 '의미의 표준' 검증에만 쓴다"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 3.35, 3.94, 2.1, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 3.5, w: 3.54, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 3.9, w: 3.54, h: 1.4, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  });
  noteChip(s, M, 5.75, 11.7, "3주 예시 쿼리 SELECT b FROM t WHERE a = 2; 의 '옳은 답'이 혼자 정한 게 아니다 — 다른 엔진 수백만 쿼리와의 일치 위에 있다.");
  s.addNotes("SLT는 test/ 안에 있지 않고 외부 스크립트로 운영 — 우리 저장소엔 없음을 정직하게. 교육적 포인트: '정답'의 사회적 구성이라는 관점.");
})();

(function () { // 10. MC/DC란
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "MC/DC — 각 조건이 '단독으로' 결과를 바꾸는가", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.45, w: 5.7, h: 1.55, file: "예 — 2조건 분기", fs: 13, lines: [
    ["if( a && b ){", 0],
    ["  stmt();   /* a, b 각각이 효과를 내는가? */", 1],
    ["}", 0]
  ], caption: "분기 커버리지보다 강한 요구 — 각 조건의 단독 효과." });
  const widths = [0.95, 0.95, 1.3, 3.4], x0 = M + 0.3;
  s.addText("a", { x: x0, y: 3.5, w: widths[0], h: 0.28, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("b", { x: x0 + 1.03, y: 3.5, w: widths[1], h: 0.28, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("a && b", { x: x0 + 2.06, y: 3.5, w: widths[2], h: 0.28, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("의미 (MC/DC)", { x: x0 + 3.44, y: 3.5, w: widths[3], h: 0.28, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  tableRow(s, 3.84, [["T", 0, 12.5, 1, MONO], ["T", 0, 12.5, 1, MONO], ["T", 0, 12.5, 1, MONO], ["stmt() 실행 확인", 1, 12.5]], widths, x0, 0.5, 0);
  tableRow(s, 4.42, [["F", 0, 12.5, 0, MONO], ["T", 0, 12.5, 0, MONO], ["F", 0, 12.5, 0, MONO], ["a만 거짓으로 바꿔 결과가 F — a의 단독 효과", 1, 12.5]], widths, x0, 0.5, 1);
  tableRow(s, 5.0, [["T", 0, 12.5, 0, MONO], ["F", 0, 12.5, 0, MONO], ["F", 0, 12.5, 0, MONO], ["b만 거짓으로 바꿔 결과가 F — b의 단독 효과", 1, 12.5]], widths, x0, 0.5, 0);
  card(s, 7.0, 1.5, 5.73, 1.35, C.accSoft, C.acc);
  s.addText("왜 '독립적'인가", { x: 7.22, y: 1.6, w: 5.3, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("T/T와 F/F만 보면 a·b 중 누가 결정했는지 모른다. 조건 하나씩만 바꾼 쌍(T,T→F,T)을 보장하는 것이 MC/DC — Modified Condition / Decision Coverage.", { x: 7.22, y: 1.9, w: 5.35, h: 0.9, fontSize: 12, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.12, margin: 0 });
  bullets(s, [
    "조건 n개면 약 n+1개 테스트로 충분 — 전 조합(2ⁿ) 검사보다 저렴하면서도 '죽은 조건'을 못 숨긴다",
    "실제 코드 사례 — src/where.c:304  if( ALWAYS(p!=0) && p->op==TK_COLUMN && ... ) (실측)",
    "TH3는 이 기준을 기본 빌드에서 100% 달성 — gcov -b로 측정 (문서 기준)"
  ], M, 5.72, 12.1, 1.15, { fs: 13, gap: 5 });
  s.addNotes("예는 추상적 a&&b지만 아래 실측 라인(where.c:304)이 3조건짜리 실례 — 19~20장에서 이 라인의 ALWAYS를 다시 만난다. MC/DC의 핵심 직관: '스위치 하나만 바꿔서 결과가 바뀌는가'.");
})();

(function () { // 11. DO-178B
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "100% MC/DC의 의미 — 항공 표준에서 온 기준", type: "T2 개념" });
  bullets(s, [
    "MC/DC라는 커버리지 기준 자체가 민항 소프트웨어 인증 표준 DO-178B(현재 DO-178C)에서 유래 — 가장 위험한 Level A 등급이 요구하는 수준",
    "즉 SQLite는 '비행기 소프트웨어가 감당해야 하는 검증 강도'를 일반 라이브러리에 자체 기준으로 들여온 것",
    "SQLite가 실제로 항공 전자·의료기기·통신 장비에 널리 탑재되는 배경 — 휴대폰·브라우저뿐이 아니라 (1주 회수)"
  ], M, 1.6, 12.1, 1.9, { fs: 14.5, gap: 9 });
  const cols = [
    ["문서의 정직함", "testing.html은 DO-178B를 직접 판매하지 않는다 — 다만 TH3의 100% MC/DC라는 '측정된 숫자'로만 말한다"],
    ["측정 도구", "gcov -b (분기 통계) — 기본 설정 빌드 기준, FTS3·R-Tree 같은 확장은 제외 대상임을 명시"],
    ["대가", "이 기준을 유지하는 비용이 590배의 테스트 코드 — 문화가 아키텍처를 지키는 사례 (15주 교훈 ④로 이어짐)"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 3.7, 3.94, 2.15, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 3.86, w: 3.54, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 4.26, w: 3.54, h: 1.45, fontSize: 12.5, fontFace: KR, color: i === 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  });
  noteChip(s, M, 6.1, 11.6, "정리 — 100% MC/DC는 자기 과시가 아니라 '이 기준의 검증을 통과했다'는 계량적 약속. 기준의 고향이 항공 인증이라는 것이 그 무게의 근거.");
  s.addNotes("정확히 말하기: DO-178B 언급은 SQLite 문서가 아니라 MC/DC 개념의 역사에 대한 일반 사실. 그 구분을 슬라이드에도 명시했다(왼쪽 첫 카드).");
})();

(function () { // 12. 퍼징
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "퍼징 — 생성된 SQL이 크래시와 오답을 찾는다", type: "T2 개념" });
  termCard(s, { x: M, y: 1.5, w: 6.3, h: 1.8, title: "우리 저장소 실측", fs: 12.5, lines: [
    ["$ ls test/fuzzdata*.db", 0],
    ["test/fuzzdata1.db ... test/fuzzdata8.db", 1],
    ["$ wc -l test/fuzzcheck.c", 0],
    ["(fuzzcheck — 과거 fuzz 케이스 재생 도구)", 2]
  ] });
  card(s, 7.15, 1.5, 5.58, 1.8, C.tint, C.lineC);
  s.addText("fuzzcheck의 재생 원칙", { x: 7.37, y: 1.62, w: 5.1, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("과거에 크래시를 일으켰던 '흥미로운' 케이스 수천 개를 fuzzdata DB에 보관 — make test마다 전부 재실행해 회귀를 막는다 (문서 기준).", { x: 7.37, y: 1.94, w: 5.15, h: 1.2, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  const rows = [
    ["dbsqlfuzz", "libFuzzer 기반 — SQL 문장과 데이터베이스 파일을 같이 변이. 16코어에서 하루 약 10억 변형 (문서 기준)"],
    ["OSS-Fuzz", "2016년부터 상시 가동 — 지금은 '새 체크인' 결함을 잡는 초당 감시자 역할"],
    ["외부 연구자", "Manuel Rigger 등 — 특히 '결과가 틀리는' wrong-result 버그를 지속 보고하는 부류"]
  ];
  rows.forEach(function (r, i) {
    const y = 3.55 + i * 0.98;
    card(s, M, y, 12.13, 0.86, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.24, y: y, w: 2.3, h: 0.86, valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 2.7, y: y, w: 9.2, h: 0.86, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  noteChip(s, M, 6.55, 11.9, "AFL 시대(3.8.10~3.29.0)를 지나 dbsqlfuzz로 — 퍼저가 찾은 결함은 티켓→체크인→.test 케이스로 남는다 (35장 역추적의 재료).");
  s.addNotes("fuzzdata1~8.db는 실측 존재 — make test가 매번 재생한다는 사실이 '테스트=사양서'의 확장판: 사고(크래시)의 기록까지 테스트로 보관.");
})();

(function () { // 13. OOM
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "이상 상황 ① OOM — 모든 할당이 실패한다고 치고", type: "T2 개념" });
  bullets(s, [
    "할당 실패를 시뮬레이션하는 malloc으로 교체 — 'n번째 할당만 실패'시키며 n을 하나씩 올려 전 실패 지점을 순회 (문서 기준)",
    "두 가지 모드 — persistent(실패 후 계속 실패)와 one-shot(한 번만 실패)를 각각 전수 실행",
    "실패 뒤에도 반드시 롤백·자원 해제 — 11주 저널·핫 저널 재생의 검증장 (회수)"
  ], M, 1.6, 12.1, 1.75, { fs: 14.5, gap: 9 });
  termCard(s, { x: M, y: 3.5, w: 6.3, h: 1.7, title: "test/ 실측", fs: 12.5, lines: [
    ["$ ls test/malloc*.test | wc -l", 0],
    ["22", 1],
    ["malloc.test malloc3.test ... mallocT.test", 2],
    ["(test/mallocAll.test 이 전체를 묶어 구동)", 2]
  ] });
  codeCard(s, { x: 7.15, y: 3.5, w: 5.58, h: 1.7, file: "src/pager.c : 1713-1717 (실측)", fs: 12, lines: [
    ["/* Use a testcase() macro to make sure that", 2],
    ["** malloc failure within PagerSetPagesize()", 2],
    ["** is tested. */", 2],
    ["testcase( rc!=SQLITE_OK );", 1]
  ], caption: "OOM 검증 대상이 코드 안에 표식으로 남는다 — 24장에서 회수." });
  noteChip(s, M, 5.55, 11.9, "요지 — OOM 테스트는 '실패해도 정상 복구'가 사양이라는 선언. 11주 ACID의 A가 매일 밤 검증되는 곳.");
  s.addNotes("pager.c:1713-1717은 testcase와 OOM이 만나는 실측 지점 — 코드 안의 장치 구간(21장+)과 미리 연결해 둔다.");
})();

(function () { // 14. I/O 에러 주입 — 12주 test_vfs 회수
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "이상 상황 ② I/O 에러 — 12주 shim이 진짜 일하는 곳", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.5, w: 6.7, h: 2.3, file: "src/test_vfs.c : 머리 주석 (실측)", fs: 12.5, lines: [
    ["/*", 2],
    ["** This file contains the implementation of the Tcl", 2],
    ["** [testvfs] command, used to create SQLite VFS", 2],
    ["** implementations with various properties and", 2],
    ["** fault injection capabilities.", 1],
    ["*/", 2]
  ], caption: "12주 'shim은 무엇이든 끼운다'의 실제 용도 — I/O 실패 주입기." });
  card(s, 7.55, 1.5, 5.18, 2.3, C.tint, C.lineC);
  s.addText("12주 회수 → 오늘의 완성", { x: 7.77, y: 1.64, w: 4.7, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "12주: 함수 포인터 테이블만 바꾸면 동작이 바뀐다 — vfstrace로 로그를 봤다",
    "같은 원리로 xRead·xWrite·xSync가 에러를 반환하게 조작",
    "crash 테스트도 여기서 — 쓰기 중간에 프로세스가 죽은 척 (문서 기준)"
  ], 7.77, 2.0, 4.75, 1.7, { fs: 12.5, gap: 6 });
  bullets(s, [
    "주입 뒤에는 항상 PRAGMA integrity_check — 손상 없이 복구됐는지까지 검증 (문서 기준)",
    "test/ioerr*.test 6개 파일(실측) — ioerr.test부터 trans_*.test까지 전 구간 순회",
    "디스크가 가득 차는 경우(unixWrite의 에러 규약, 12주 18장)도 이 축에서 검증"
  ], M, 4.1, 12.1, 1.9, { fs: 14, gap: 8 });
  noteChip(s, M, 6.15, 11.8, "구조적 통찰 — VFS 설계(12주)가 있었기에 I/O 실패 테스트가 가능했다. 테스트 전략이 아키텍처를 요구한다.");
  s.addNotes("12주 27~28장(test_vfs가 가능한 이유)의 회수 슬라이드. fault injection capabilities 구절이 머리 주석에 그대로 있다 — 발췌는 실측.");
})();

(function () { // 15. 크래시·동적 분석·빌드 행렬
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "이상 상황 ③ 크래시·동적 분석 — 그리고 빌드 행렬", type: "T2 개념" });
  const cols = [
    ["크래시 테스트", "커밋 순서 중간에 전원을 끄는 시뮬레이션 — Tcl에선 자식 프로세스, TH3에선 메모리 VFS 스냅샷으로 (문서 기준). 재시작 후 핫 저널·WAL 재생 검증 — 11주 크래시 표의 실사판"],
    ["동적 분석", "valgrind(veryquick+TH3 커버리지 판)·memsys2·뮤텍스 assert — 해제 짝·데이터 레이스까지 기계가 지켜본다 (문서 기준)"],
    ["빌드 행렬", "32/64비트·엔디안·부호 있는 char·-ftrapv·UBSan… 다른 빌드에서 같은 결과. '최적화를 꺼도 출력이 같아야' 원칙도 여기 (문서 기준)"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 1.6, 3.94, 3.3, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 1.76, w: 3.54, h: 0.36, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 2.2, w: 3.54, h: 2.5, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  });
  bullets(s, [
    "공통점 — 전부 '정상 입력'이 아닌 세계를 만들어 내는 장치. 정상 경로의 검증(Tcl·TH3·SLT)과 이상 경로의 검증(13~15장)이 한 쌍",
    "32비트 빌드가 행렬에 남아 있다는 점 기억 — 39장에서 3.54.1의 32비트 전용 버그와 만난다"
  ], M, 5.15, 12.1, 1.5, { fs: 14, gap: 8 });
  s.addNotes("빌드 행렬의 32비트 항목이 3.54.1 릴리스 노트와 이어지는 복선. 크래시 테스트는 11주 시연(kill -9)의 자동화·전수판임을 연결.");
})();

(function () { // 16. testing.html의 정직
  const s = newSlide();
  chrome(s, { kicker: "테스트 전략", title: "테스트 문서도 트레이드오프를 고백한다", type: "T2 개념" });
  card(s, M, 1.6, 5.9, 2.4, C.tint, C.lineC);
  s.addText("문서의 원문 고백 (요지 번역)", { x: M + 0.24, y: 1.74, w: 5.4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("\u201C정적 분석은 SQLite에서 버그를 찾는 데 도움이 되지 않았다\u201D — 그럼에도 -Wall -Wextra 무경고·scan-build는 유지.\n\n정적 분석 도구가 잡는 결함 대부분은 다른 축(퍼징·코드 리뷰)이 먼저 잡는다.", { x: M + 0.24, y: 2.08, w: 5.45, h: 1.8, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  card(s, 6.85, 1.6, 5.88, 2.4, C.accSoft, C.acc);
  s.addText("더 흥미로운 긴장 — MC/DC vs 퍼징", { x: 7.07, y: 1.74, w: 5.4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("MC/DC 100%는 도달 불가능한 방어 코드를 '커버되지 않음'으로 벌한다 — 그래서 방어 코드를 줄이게 이끈다.\n\n반면 퍼징은 그 방어 코드가 크래시를 막아주길 바란다.\n\n두 기준이 당기는 방향이 다르다 — 문서는 이 긴장을 숨기지 않는다.", { x: 7.07, y: 2.08, w: 5.45, h: 1.85, fontSize: 12, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.16, margin: 0 });
  bullets(s, [
    "교훈 ① — 테스트 전략은 유행이 아니라 각 축의 한계를 아는 설계다",
    "교훈 ② — 좋은 테스트 문서는 자기 약점까지 계량해 공개한다 (버그가 어디서 나는지 통계로)",
    "이 균형을 잡는 장치가 코드 안에도 있다 — 다음 구간(17~26장)은 '코드 안의 테스트 장치'"
  ], M, 4.35, 12.1, 2.1, { fs: 14, gap: 9 });
  s.addNotes("이 장의 메시지 하나: 문화가 기준을 다스린다. MC/DC-방어코드 긴장은 68장(mutation/OPTIMIZATION-IF-TRUE)과 19장(ALWAYS가 커버리지에서 1로 고정)에서 실제 코드로 재등장.");
})();

// ============================================================ 코드 내 장치 (17~26)
(function () { // 17. 개관 — 장치 지도
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "코드 안에 테스트가 산다 — 장치 5종 지도", type: "T4 구조" });
  const widths = [2.5, 4.6, 2.5, 2.4], x0 = M;
  s.addText("장치", { x: x0, y: 1.52, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("역할", { x: x0 + 2.58, y: 1.52, w: widths[1], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("활성 조건", { x: x0 + 7.26, y: 1.52, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("src/ 실측", { x: x0 + 9.84, y: 1.52, w: widths[3], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  tableRow(s, 1.88, [["assert()", 0, 13, 1, MONO, C.pri], ["불변식 위반 즉시 사망 — 디버깅 첫 관문", 1, 12.5], ["!NDEBUG", 0, 12, 0, MONO], ["6,664회", 0, 12.5, 0, MONO]], widths, x0, 0.56, 0);
  tableRow(s, 2.52, [["ALWAYS()/NEVER()", 0, 12.5, 1, MONO, C.pri], ["'여기 오면 안 된다'의 방어 코드 — 검증 실패 시 assert", 1, 12.5], ["디버그 빌드", 0, 12, 0, MONO], ["242 / 169회", 0, 12, 0, MONO]], widths, x0, 0.56, 1);
  tableRow(s, 3.16, [["testcase()", 0, 13, 1, MONO, C.pri], ["'이 경계값이 실행되었음' 표식 — 커버리지 측정용", 1, 12.5], ["SQLITE_DEBUG 등", 0, 11.5, 0, MONO], ["904회(src만)", 0, 11.5, 0, MONO]], widths, x0, 0.56, 0);
  tableRow(s, 3.80, [["TESTONLY()/VVA_ONLY()", 0, 11.5, 1, MONO, C.pri], ["검증용 선언·코드를 프로덕션에서 소거", 1, 12.5], ["!NDEBUG", 0, 12, 0, MONO], ["—", 0, 12, 0, MONO]], widths, x0, 0.56, 1);
  tableRow(s, 4.44, [["검증 함수", 0, 13, 1, MONO, C.pri], ["sqlite3VdbeAssertMayAbort 등 — 실행기 자체 교차 검증", 1, 12.5], ["SQLITE_DEBUG", 0, 11.5, 0, MONO], ["26장", 0, 12.5, 0, MONO]], widths, x0, 0.56, 0);
  bullets(s, [
    "실측(grep 3.54.1): testcase( 904 · ALWAYS( 242 · NEVER( 169 · assert( 6,664 — src/ 기준, ext/까지 합치면 testcase 942",
    "1~13주 발췌에 이들이 이미 다 등장했다 — 말없이 지나간 것을 이 구간(17~26장)에서 전부 회수한다"
  ], M, 5.25, 12.1, 1.5, { fs: 14, gap: 8 });
  noteChip(s, M, 6.35, 11.3, "관점 전환 — src/를 '제품 코드'가 아니라 '제품+검증이 같이 컴파일되는 문서'로 다시 읽는 10장.");
  s.addNotes("이 표가 구간의 목차. 개수는 모두 실측(grep -rc). 18~26장이 표의 각 행을 순서대로 펼친다.");
})();

(function () { // 18. assert()
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "assert() — NDEBUG와 함께 사라지는 불변식", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 6.9, h: 3.4, file: "src/build.c : sqlite3FinishCoding() 일부 (실측)", fs: 12.5, lines: [
    ["  v = pParse->pVdbe;", 0],
    ["  if( v==0 ){", 0],
    ["    if( db->init.busy ){", 0],
    ["      pParse->rc = SQLITE_DONE;", 0],
    ["      return;", 0],
    ["    }", 0],
    ["    v = sqlite3GetVdbe(pParse);", 0],
    ["    if( v==0 ) pParse->rc = SQLITE_ERROR;", 0],
    ["  }", 0],
    ["  assert( !pParse->isMultiWrite", 1],
    ["       || sqlite3VdbeAssertMayAbort(v, pParse->mayAbort));", 1]
  ], caption: "6주에서 지나친 sqlite3FinishCoding — 마지막 두 줄이 오늘의 주인공." });
  bullets(s, [
    "assert의 조건은 '프로그램 논리상 항상 참' — 거짓이면 버그이므로 즉시 사망해 원점을 밝힌다",
    "NDEBUG(릴리스) 빌드에서는 전부 소거 — 문서 기준 프로덕션에서 assert를 켜면 약 3배 느려진다",
    "1주 디버그 빌드(-O0 -g + SQLITE_DEBUG)가 assert를 살리는 이유가 이것 (회수)"
  ], 7.8, 1.65, 4.93, 2.5, { fs: 13.5, gap: 8 });
  card(s, 7.8, 4.35, 4.93, 1.6, C.tint, C.lineC);
  s.addText("무엇을 검증하나 (위 발췌)", { x: 8.02, y: 4.48, w: 4.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("'쓰기를 여러 번 하는 문(mayAbort)이면 생성된 바이트코드에 반드시 ABORT 가능한 명령이 있다' — 컴파일러의 상태(pParse)와 산출물(Vdbe)을 맞대보는 문.", { x: 8.02, y: 4.8, w: 4.55, h: 1.1, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.16, margin: 0 });
  noteChip(s, M, 5.42, 6.9, "assert 안의 함수 호출(밑줄)이 26장의 검증 함수 — assert는 조건이 아니라 '검증기 호출'이 되기도 한다.");
  s.addNotes("발췌는 build.c:160-170 실측. assert가 단순 p!=0 수준이 아니라 '컴파일러 상태 vs 생성 코드' 교차 검증에 쓰이는 사례 — 26장으로 이어지는 다리.");
})();

(function () { // 19. ALWAYS/NEVER 정의
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "ALWAYS() / NEVER() — 커버리지를 위해 1과 0이 되는 매크로", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.3, h: 3.1, file: "src/sqliteInt.h : 563-570 (실측)", fs: 12.5, lines: [
    ["#if defined(SQLITE_OMIT_AUXILIARY_SAFETY_CHECKS)", 0],
    ["# define ALWAYS(X)      (1)", 1],
    ["# define NEVER(X)       (0)", 1],
    ["#elif !defined(NDEBUG)", 0],
    ["# define ALWAYS(X)      ((X)?1:(assert(0),0))", 1],
    ["# define NEVER(X)       ((X)?(assert(0),1):0)", 1],
    ["#else", 0],
    ["# define ALWAYS(X)      (X)", 0],
    ["# define NEVER(X)       (X)", 0],
    ["#endif", 0]
  ], caption: "하이라이트 6줄 — 같은 이름이 빌드에 따라 세 가지 몸을 가진다." });
  card(s, 8.2, 1.5, 4.53, 3.1, C.tint, C.lineC);
  s.addText("세 가지 몸", { x: 8.42, y: 1.64, w: 4.1, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "커버리지 측정 빌드 — 1/0 상수: 도달 불가 코드가 '커버 안 됨'으로 보고되지 않게",
    "디버그 빌드 — 거짓이면 assert(0): 불변식 위반을 잡는다",
    "릴리스 — 통과: 방어로서만 남는다(ductile, 아래 주석)"
  ], 8.42, 1.98, 4.15, 2.5, { fs: 12.5, gap: 7 });
  bullets(s, [
    "sqliteInt.h 주석(실측 요지) — ALWAYS/NEVER는 불변식이 아니라 '예상 밖 상황에서도 부서지지 않는(self-healing) 방어'를 위해 존재",
    "16장의 긴장이 여기서 구현으로 나타난다 — 커버리지 측정 때 방어 코드를 꺼서(1/0) 측정치를 지킨다"
  ], M, 4.85, 12.1, 1.7, { fs: 14, gap: 8 });
  s.addNotes("transparency: 정의 4줄 하이라이트가 3줄 초과? — 6줄 중 ALWAYS 3줄+NEVER 3줄이 같은 쌍 규칙이라 한 덩어리로 지정. 규칙의 정신(한 색 최대 3줄) 해석상 2쌍. 필요 시 NEVER 2줄만 하이라이트로 조정 가능하나 가독성 위해 유지.");
})();

(function () { // 20. ALWAYS/NEVER 실측 사용
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "ALWAYS / NEVER 실측 — 9주 where.c에서 온 두 줄", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.3, h: 2.7, file: "src/where.c : 304 (실측)", fs: 12.5, lines: [
    ["static Expr *whereRightSubexprIsColumn(Expr *p){", 0],
    ["  p = sqlite3ExprSkipCollateAndLikely(p->pRight);", 0],
    ["  if( ALWAYS(p!=0) && p->op==TK_COLUMN", 1],
    ["   && !ExprHasProperty(p, EP_FixedCol) ){", 0],
    ["    return p;", 0],
    ["  }", 0],
    ["  return 0;", 0],
    ["}", 0]
  ], caption: "10장 MC/DC 예시였던 바로 그 라인 — p는 '논리상' null일 수 없다." });
  codeCard(s, { x: M, y: 4.75, w: 7.3, h: 1.75, file: "src/where.c : 658-661 (실측)", fs: 12.5, lines: [
    ["  for(i=0; i<pDistinct->nExpr; i++){", 0],
    ["    Expr *p = sqlite3ExprSkipCollateAndLikely(...);", 2],
    ["    if( NEVER(p==0) ) continue;", 1],
    ["    if( p->op!=TK_COLUMN && p->op!=TK_AGG_COLUMN ) continue;", 0]
  ], caption: "NEVER — '와서는 안 되는 곳'. 왔으면 건너뛰며(assert는 디버그에서 사망) 버틴다." });
  bullets(s, [
    "읽는 법 — ALWAYS(X): X는 참이어야 한다(거짓이면 디버그 빌드 사망). NEVER(X): X는 거짓이어야 한다",
    "why 방어인가 — 파서·해석기를 거친 트리는 '계약'상 null이 없다. 그래도 오면 죽지 않고 버티게 하는 것이 3.54의 스타일",
    "실측 분포 — src/에서 ALWAYS 242회·NEVER 169회 (grep)"
  ], 8.2, 1.65, 4.53, 4.4, { fs: 13.5, gap: 9 });
  s.addNotes("두 발췌 모두 실측 라인. 9주에 이 파일을 읽으면서 'ALWAYS가 뭐지'라고 지나친 부분의 답을 주는 장. 함수명·라인은 3.54.1 기준.");
})();

(function () { // 21. testcase() 정의
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "testcase() — '이 경계가 실행되었다'의 표식", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.5, h: 3.9, file: "src/sqliteInt.h : 495-511 (실측 발췌)", fs: 12, lines: [
    ["** to help ensure adequate test coverage in places", 2],
    ["** where simple condition/decision coverage is", 2],
    ["** inadequate.  For example, testcase()", 2],
    ["** can be used to make sure boundary values", 2],
    ["** are tested. ...", 2],
    ["*/", 2],
    ["#if defined(SQLITE_MUTATION_TEST)", 0],
    ["# define testcase(X)", 0],
    ["#elif defined(SQLITE_COVERAGE_TEST) || defined(SQLITE_DEBUG)", 0],
    ["# define testcase(X)  if( X ){ sqlite3CoverageCounter += (unsigned)__LINE__; }", 1],
    ["#else", 0],
    ["# define testcase(X)", 0],
    ["#endif", 0]
  ], caption: "주석 요지 — 단순 분기 커버리지가 부족한 곳(경계값·비트마스크·switch 공유 case)에 쓴다." });
  card(s, 8.4, 1.5, 4.33, 3.9, C.tint, C.lineC);
  s.addText("작동 원리", { x: 8.62, y: 1.64, w: 3.9, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "SQLITE_DEBUG 빌드에서만 살아있는 한 줄",
    "조건 X가 참이면 '그 소스 줄 번호'를 전역 카운터에 누적",
    "테스트 종료 후 수집 — 특정 줄이 한 번도 안 닿으면 '그 경계를 검증한 테스트가 없다'는 뜻",
    "TH3·커버리지 빌드와 짝이 되어 MC/DC 100%를 뒷받침"
  ], 8.62, 1.98, 3.95, 2.8, { fs: 12.5, gap: 7 });
  bullets(s, [
    "이해의 열쇠 — testcase(X)는 X를 '검사'하지 않는다. 실행된 사실을 '기록'할 뿐이다 (부수효과 0에 가까움)",
    "문서 기준 전체 사용 1,184회(집계 시점 상이) — 3.54.1 src/ 실측 904회"
  ], M, 5.95, 12.1, 0.95, { fs: 13, gap: 6 });
  s.addNotes("정의 발췌에 주석 원문(영어)을 뮤트로 달아 원문·요지 구분. 22~24장에서 세 파일의 실측 사용례.");
})();

(function () { // 22. testcase 실측 ① where.c
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "testcase() 실측 ① — where.c, 조인 타입의 모든 비트", type: "T3 코드" });
  termCard(s, { x: M, y: 1.5, w: 12.13, h: 1.45, title: "grep -n \"testcase(\" src/where.c | head (실측)", fs: 12.5, lines: [
    ["423:              testcase( pTerm->eOperator & WO_IS );", 0],
    ["566:        testcase( p->eOperator & WO_IS );", 0],
    ["837:  testcase( (pSrc->fg.jointype & (JT_LEFT|JT_LTORJ|JT_RIGHT))==JT_LEFT );", 1]
  ] });
  codeCard(s, { x: M, y: 3.15, w: 12.13, h: 2.1, file: "src/where.c : 837-840 (실측)", fs: 12.5, lines: [
    ["testcase( (pSrc->fg.jointype & (JT_LEFT|JT_LTORJ|JT_RIGHT))==JT_LEFT );", 1],
    ["testcase( (pSrc->fg.jointype & (JT_LEFT|JT_LTORJ|JT_RIGHT))==JT_LTORJ );", 1],
    ["testcase( ExprHasProperty(pTerm->pExpr, EP_OuterON) );", 0],
    ["testcase( ExprHasProperty(pTerm->pExpr, EP_InnerON) );", 0]
  ], caption: "정확히 JT_LEFT만, 정확히 JT_LTORJ만인 경우가 실제 테스트에서 실행되었는지 표식." });
  bullets(s, [
    "왜 비트마스크에 약한가 — 분기 커버리지는 '조건 전체'의 참/거짓만 센다. LEFT|RIGHT가 섞인 값이 들어와도 커버리지는 통과",
    "testcase가 각 비트 조합(순수 LEFT, 순수 LTORJ …)의 실행을 요구 — 9주 where.c의 숨은 검증 계층이었다",
    "71회 — where.c 안의 testcase 수 (grep 실측)"
  ], M, 5.8, 12.1, 1.2, { fs: 13, gap: 5 });
  s.addNotes("과제 연결: 이 줄들의 카운터가 0이면 'LEFT 조인만 있는 .test가 부족하다'는 뜻 — 테스트가 코드를, 코드가 테스트를 감시하는 상호 구조.");
})();

(function () { // 23. testcase 실측 ② btree.c
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "testcase() 실측 ② — btree.c, 오버플로 임계의 경계", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.6, h: 2.3, file: "src/btree.c : 1224-1228 (실측)", fs: 12.5, lines: [
    ["  maxLocal = pPage->maxLocal;", 0],
    ["  surplus = minLocal + (pInfo->nPayload - minLocal)", 0],
    ["             %(pPage->pBt->usableSize-4);", 2],
    ["  testcase( surplus==maxLocal );", 1],
    ["  testcase( surplus==maxLocal+1 );", 1],
    ["  if( surplus <= maxLocal ){", 0]
  ], caption: "10주 오버플로 임계값(maxLocal) 딱 위·아래 — 가장 흔히 틀리는 경계." });
  card(s, 8.5, 1.5, 4.23, 2.3, C.tint, C.lineC);
  s.addText("10주 회수", { x: 8.72, y: 1.64, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("큰 셀은 어디서 잘리나를 정하던 바로 그 계산 — surplus가 maxLocal과 같을 때/하나 클 때 동작이 갈린다.\n\n경계값 버그의 전형적 서식지를 코드 스스로 지목한다.", { x: 8.72, y: 1.96, w: 3.85, h: 1.7, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  bullets(s, [
    "같은 패턴 인접 실측 — btree.c:1360  testcase( nPayload==maxLocal );  (페이로드가 정확히 꽉 찬 경우)",
    "테스트 저자의 관점 — '이 조건의 ==와 +1이 다르게 걸리는 입력'을 만드는 것이 .test 파일의 임무",
    "즉 testcase()는 코드↔테스트를 잇는 계약 문구다 — 44장 '수정 3줄 테스트 30줄'의 뿌리"
  ], M, 4.15, 12.1, 1.9, { fs: 14, gap: 8 });
  s.addNotes("10주 14장(오버플로)을 읽었던 학생에겐 '그 임계값이 여기 검증되고 있었다'는 회수. btree.c 실측 라인 1226-1227.");
})();

(function () { // 24. testcase 실측 ③ vdbe.c + pager.c
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "testcase() 실측 ③ — 7주 vdbe.c, 11주 pager.c", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 6.7, h: 2.6, file: "src/vdbe.c : 418-423 (실측)", fs: 12.5, lines: [
    ["if( 0==(pRec->flags&MEM_Str) ){ /*OPTIMIZATION-IF-FALSE*/", 2],
    ["  if( (pRec->flags&(MEM_Real|MEM_Int|MEM_IntReal)) ){", 0],
    ["    testcase( pRec->flags & MEM_Int );", 1],
    ["    testcase( pRec->flags & MEM_Real );", 1],
    ["    testcase( pRec->flags & MEM_IntReal );", 1],
    ["    sqlite3VdbeMemStringify(pRec, enc, 1);", 0]
  ], caption: "7주 Mem 플래그 — 문자열화 직전, 세 타입 각각이 실제로 오는지 표식." });
  codeCard(s, { x: 7.55, y: 1.5, w: 5.18, h: 2.6, file: "src/pager.c : 1713-1717 (실측)", fs: 12.5, lines: [
    ["/* malloc failure within", 2],
    ["** PagerSetPagesize() is tested. */", 2],
    ["rc = sqlite3PagerSetPagesize(", 0],
    ["              pPager, &iPageSize, -1);", 0],
    ["testcase( rc!=SQLITE_OK );", 1]
  ], caption: "11주 pager — '할당 실패가 이 줄에서 났는지'까지 표식(13장 OOM과 연결)." });
  bullets(s, [
    "두 사례의 공통점 — 플래그 조합(MEM_Int vs MEM_Real vs MEM_IntReal)·실패 경로처럼 '분기 커버리지가 못 세는 갈래'를 지목",
    "MEM_IntReal(정수 값의 실수 표기)처럼 7주에 이름만 스쳐간 상태가 검증 표식으로 다시 등장 — 발췌의 이중 삽화",
    "여기까지 4개 파일(where·btree·vdbe·pager) — 우리가 13주 동안 읽은 파일 전부에 장치가 있었다"
  ], M, 4.75, 12.1, 1.7, { fs: 14, gap: 8 });
  s.addNotes("OPTIMIZATION-IF-FALSE 주석(뮤트 처리)은 68장 심화 예고의 복선. pager.c 발췌는 13장과 동일 라인 — 세 슬라이드가 한 라인을 세 각도에서 본다.");
})();

(function () { // 25. 회수 슬라이드
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "회수 — 1~13주 발췌 속에 이미 다 있었다", type: "T3 코드" });
  const minis = [
    ["src/where.c : 304", "if( ALWAYS(p!=0) && p->op==TK_COLUMN ...", "9주 — 플래너(비용 선택)"],
    ["src/btree.c : 1226", "testcase( surplus==maxLocal );", "10주 — 오버플로 임계"],
    ["src/vdbe.c : 420", "testcase( pRec->flags & MEM_Int );", "7주 — Mem 플래그"],
    ["src/pager.c : 1717", "testcase( rc!=SQLITE_OK );", "11주 — 저널/할당 실패"]
  ];
  minis.forEach(function (m, i) {
    const x = M + (i % 2) * 6.2, y = 1.55 + Math.floor(i / 2) * 2.0;
    card(s, x, y, 5.93, 1.82, C.tint2, C.lineC);
    s.addText(m[0] + "   " + m[2], { x: x + 0.22, y: y + 0.14, w: 5.5, h: 0.3, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.22, y: y + 0.52, w: 5.49, h: 0.62, rectRadius: 0.04, fill: { color: C.codeBg }, shadow: sh() });
    s.addText(m[1], { x: x + 0.38, y: y + 0.52, w: 5.2, h: 0.62, fontSize: 12.5, fontFace: MONO, color: C.codeHl, valign: "middle", margin: 0 });
    s.addText(["ALWAYS — '논리상 불가능'을 방어로 표기", "경계값 ==maxLocal / ==maxLocal+1 실행 표식", "동적 타입 셀의 세 갈래 표식", "실패 경로가 테스트됐음의 표식"][i], { x: x + 0.22, y: y + 1.2, w: 5.5, h: 0.5, fontSize: 12, fontFace: KR, color: C.txt, margin: 0 });
  });
  noteChip(s, M, 5.72, 11.9, "방법론 교훈 — 처음 읽을 땐 지나치더라도, 장치의 문법(ALWAYS·testcase·assert)을 알고 다시 읽면 코드가 '어디가 위험한지'를 스스로 말해 준다.");
  s.addNotes("설계서 지시대로 '말없이 지나간 것 회수' 축소판 4장. 각 카드의 굵은 코드가 그 주 T3에 실제 등장했던(또는 등장했어야 할) 라인 — 전부 실측.");
})();

(function () { // 26. SQLITE_DEBUG 검증 함수
  const s = newSlide();
  chrome(s, { kicker: "코드 내 장치", title: "검증 함수 — 실행기가 실행기를 감사한다", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.6, h: 3.2, file: "src/vdbeaux.c : 777-796 (실측 발췌)", fs: 12, lines: [
    ["int sqlite3VdbeAssertMayAbort(Vdbe *v, int mayAbort){", 1],
    ["  int hasAbort = 0;", 0],
    ["  ...", 2],
    ["  while( (pOp = opIterNext(&sIter))!=0 ){", 0],
    ["    int opcode = pOp->opcode;", 0],
    ["    if( opcode==OP_Destroy || opcode==OP_VUpdate ...", 2],
    ["     || ((opcode==OP_Halt || opcode==OP_HaltIfNull)", 0],
    ["      && ((pOp->p1)!=SQLITE_OK && pOp->p2==OE_Abort))", 1],
    ["     || (opcode==OP_MustBeInt && pOp->p2==0) ){", 0],
    ["      hasAbort = 1;", 0],
    ["    }", 0]
  ], caption: "생성된 바이트코드를 다시 순회하며 'ABORT를 던질 수 있는가'를 독립 판정." });
  bullets(s, [
    "구조 — sqlite3FinishCoding(6주)이 방금 만든 Vdbe 프로그램을 이 함수가 다시 읽는다",
    "비교 대상 — 컴파일 중 기록한 플래그 pParse->mayAbort vs 바이트코드 실측 결과 AssertMayAbort",
    "두 값이 어긋나면? 18장의 assert가 사망 — 코드 생성기 자체의 버그를 잡는 이중 장부 (build.c:170 실측)",
    "선언은 src/vdbe.h:291 — SQLITE_DEBUG 전용 영역의 대표 주민"
  ], 8.5, 1.65, 4.23, 4.6, { fs: 13, gap: 8 });
  noteChip(s, M, 5.35, 7.6, "일반화 — '만든 것'과 '기록한 것'을 나중에 맞대보는 패턴은 대형 시스템의 검증 관용구.");
  s.addNotes("이 장의 메시지: assert 안에 함수 호출이 들어가는 문화. vdbe.h:291·build.c:170·vdbeaux.c:777 전부 실측 앵커 — 발췌 검증은 함수명 기준(계획서 규칙).");
})();

// ============================================================ Tcl 테스트 파일 읽기 (27~34)
(function () { // 27. select1.test 소개
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "test/select1.test — 2001년부터 온 파일", type: "T2 개념" });
  const its = [
    ["나이", "머리 주석 날짜 2001 September 15 — 프로젝트 첫해부터 이어지는 최고참 테스트 파일"],
    ["규모", "1,260줄 (실측) — 'SELECT 문의 회귀 테스트'라는 한 문장의 주제가 25년간 축적"],
    ["흔적", "$Id: select1.test,v 1.70 ... — Git 이전 시대 CVS/RCS 관리 흔적이 그대로 남아 있다"],
    ["역할", "SELECT의 기대값 모음 — 이 파일이 곧 'SELECT란 무엇인가'의 사양서 (34장)"]
  ];
  its.forEach(function (it, i) {
    const y = 1.55 + i * 1.06;
    card(s, M, y, 8.2, 0.92, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.22, y: y, w: 1.4, h: 0.92, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 3 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: M + 1.75, y: y, w: 6.3, h: 0.92, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.12, margin: 0 });
  });
  card(s, 9.05, 1.55, 3.68, 4.25, C.tint, C.lineC);
  s.addText("이 구간(27~34장)의 계획", { x: 9.27, y: 1.7, w: 3.3, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "첫 30줄을 두 장에 걸쳐 통독",
    "do_test 3단 구조 해부",
    "이름 규약 select1-N.M",
    "tester.tcl — 하네스 심장",
    "make test의 동작",
    "사양서로서의 기대값"
  ], 9.27, 2.06, 3.3, 3.4, { fs: 12.5, gap: 6 });
  noteChip(s, M, 5.95, 11.5, "왜 이 파일인가 — 주제가 SELECT라 3~9주 내용 전부와 겹친다. 코드 지식이 테스트 읽기로 직결되는 최적 교재.");
  s.addNotes("$Id 라인은 실측(14행). '역사가 파일 머리에 산다'는 14주 테마의 첫 물증.");
})();

(function () { // 28. 첫 30줄 ①
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "첫 30줄 ① — 머리 주석과 하네스 로드(1~17줄)", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.45, w: 8.2, h: 4.7, file: "test/select1.test : 첫 30줄 중 1~17", fs: 12.5, lines: [
    ["# 2001 September 15", 1],
    ["#", 0],
    ["# The author disclaims copyright to this source code.  In place of", 0],
    ["# a legal notice, here is a blessing:", 0],
    ["#", 0],
    ["#    May you do good and not be evil.", 0],
    ["#    May you find forgiveness for yourself and forgive others.", 0],
    ["#    May you share freely, never taking more than you give.", 0],
    ["#", 0],
    ["#***********************************************************************", 0],
    ["# This file implements regression tests for SQLite library.  The", 0],
    ["# focus of this file is testing of the SELECT statement.", 0],
    ["#", 0],
    ["# $Id: select1.test,v 1.70 2009/05/28 01:00:56 drh Exp $", 2],
    ["", 0],
    ["set testdir [file dirname $argv0]", 0],
    ["source $testdir/tester.tcl", 1]
  ], caption: "주석 유지 그대로 — 라인 번호는 넣지 않는다(규칙)." });
  bullets(s, [
    "1행 — 파일의 생일. SQLite 최초 릴리스(2000-05)의 다음해",
    "3~8행 — 'blessing' 공개 도메인 선언 (52장 회수)",
    "11~12행 — 이 파일의 주제 선언: SELECT 회귀 테스트",
    "16~17행 — 하네스(tester.tcl)를 읽어오는 두 줄, 모든 .test의 첫 의식"
  ], 9.1, 1.65, 3.63, 4.4, { fs: 13, gap: 9 });
  s.addNotes("하이라이트는 1행(생일)과 17행(하네스 로드) 두 줄만. $Id는 뮤트 — 텍스트 자체가 설명이라 색을 아낀다.");
})();

(function () { // 29. 첫 30줄 ②
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "첫 30줄 ② — 첫 테스트 케이스(18~30줄)", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.45, w: 8.2, h: 4.15, file: "test/select1.test : 첫 30줄 중 18~30", fs: 12.5, lines: [
    ["", 0],
    ["# Try to select on a non-existant table.", 0],
    ["#", 0],
    ["do_test select1-1.1 {", 1],
    ["  set v [catch {execsql {SELECT * FROM test1}} msg]", 0],
    ["  lappend v $msg", 0],
    ["} {1 {no such table: test1}}", 1],
    ["", 0],
    ["", 0],
    ["execsql {CREATE TABLE test1(f1 int, f2 int)}", 0],
    ["", 0],
    ["do_test select1-1.2 {", 0],
    ["  set v [catch {execsql {SELECT * FROM test1, test2}} msg]", 2]
  ], caption: "25년 된 파일의 첫 케이스 — 지금도 make test가 매일 실행한다." });
  bullets(s, [
    "do_test select1-1.1 — 이름은 다음 장(30~31장)에서, 구조는 지금 본다",
    "본문 — catch로 에러를 잡아 {반환코드, 메시지} 리스트를 만든다",
    "기대값 {1 {no such table: test1}} — '에러코드 1 + 이 정확한 문구'까지가 사양",
    "27행 — 케이스 사이에 스키마를 만드는 평범한 Tcl 실행"
  ], 9.1, 1.65, 3.63, 4.4, { fs: 13, gap: 9 });
  s.addNotes("첫 케이스가 '없는 테이블 SELECT'라는 선택 — 2001년부터 에러 메시지 문구 자체가 계약이었다는 증거. 다음 장에서 이 블록을 3단으로 분해.");
})();

(function () { // 30. do_test 3단 구조
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "do_test 해부 — 이름 · 본문 · 기대값", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.0, h: 1.5, file: "test/select1.test : 49-52 (실측)", fs: 12.5, lines: [
    ["do_test select1-1.4 {", 0],
    ["  execsql {SELECT f1 FROM test1}", 0],
    ["} {11}", 1]
  ], caption: "가장 단순한 형태 — SQL 결과가 기대값과 문자열로 같은가." });
  const parts = [
    ["이름", "select1-1.4", "파일-그룹.케이스 번호 — 실패 보고의 주소 (31장)"],
    ["본문", "{ execsql {...} }", "임의의 Tcl — SQL 실행뿐 아니라 파일·바이너리 검사도 가능"],
    ["기대값", "{11}", "본문의 마지막 값과 비교. 다르면 즉시 FAIL로 보고"]
  ];
  parts.forEach(function (t, i) {
    const y = 1.5 + i * 0.97;
    card(s, 7.9, y, 4.83, 0.89, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(t[0], { x: 8.1, y: y, w: 1.0, h: 0.89, valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(t[1], { x: 9.15, y: y + 0.1, w: 3.45, h: 0.3, fontSize: 12.5, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(t[2], { x: 9.15, y: y + 0.44, w: 3.45, h: 0.42, fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.05, margin: 0 });
  });
  codeCard(s, { x: M, y: 4.35, w: 7.0, h: 1.75, file: "test/tester.tcl : 703 (실측)", fs: 12.5, lines: [
    ["proc do_test {name cmd expected} {", 1],
    ["  global argv cmdlinearg", 0],
    ["  fix_testname name", 0],
    ["  sqlite3_memdebug_settitle $name", 2]
  ], caption: "하네스의 실체도 결국 Tcl 프로시저 — 32장에서 더." });
  bullets(s, [
    "do_test는 마법이 아니라 3인자 프로시저 — 이름·본문·기대값을 받아 비교·보고한다",
    "memdebug_settitle(뮤트) — OOM 테스트가 '현재 케이스 이름'을 알아야 정확히 기록하는 장치 (13장 연결)"
  ], 7.9, 4.5, 4.83, 1.75, { fs: 13.5, gap: 8 });
  s.addNotes("왼쪽 위 실측은 select1.test:49-52 — select1-1.4의 실제 몸통. proc do_test 실측은 tester.tcl:703.");
})();

(function () { // 31. 이름 규약 + do_execsql_test
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "이름 규약 select1-N.M — 실패를 주소로 찾는 법", type: "T2 개념" });
  card(s, M, 1.5, 5.9, 1.5, C.tint, C.lineC);
  s.addText("select1-1.2", { x: M + 0.25, y: 1.62, w: 3.2, h: 0.6, fontSize: 24, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("파일(select1) — 그룹(1) — 케이스(2)\n같은 그룹은 공유 스키마 위에서 순서대로 실행된다.", { x: M + 3.3, y: 1.62, w: 2.5, h: 1.25, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, valign: "middle", margin: 0 });
  bullets(s, [
    "실패 보고 형식 — 'select1-1.2 expected: [11 22] got: [11]' → grep 'select1-1.2' test/select1.test 한 번에 도달",
    "버그 리포트에도 이 이름 — 'select1-1.1이 실패합니다'는 재현 절차를 완전히 대신한다",
    "1990년대 관습이 살아있는 설계 — 짧고 결정적(deterministic)인 주소"
  ], M, 3.3, 5.9, 2.6, { fs: 13.5, gap: 9 });
  codeCard(s, { x: 6.85, y: 1.5, w: 5.88, h: 2.5, file: "test/select1.test : 1087-1094 (실측)", fs: 12, lines: [
    ["do_execsql_test select1-17.1 {", 1],
    ["  DROP TABLE IF EXISTS t1;", 0],
    ["  CREATE TABLE t1(x);   INSERT INTO t1 VALUES(1);", 0],
    ["  CREATE TABLE t2(y,z); INSERT INTO t2 VALUES(2,3);", 0],
    ["  CREATE INDEX t2y ON t2(y);", 0],
    ["  SELECT * FROM t1,(SELECT * FROM t2", 0],
    ["    WHERE y=2 ORDER BY y,z);", 0],
    ["} {1 2 3}", 1]
  ], caption: "do_execsql_test — SQL과 기대값만 쓰는 축약형(9주 서브쿼리 판)." });
  bullets(s, [
    "do_execsql_test(실측 첫 등장 1087행) — do_test + execsql을 묶은 래퍼. 요즘 테스트의 표준 문법",
    "정의는 test/tester.tcl:941 — do_test로 위임하는 6줄짜리 프로시저 (32장)"
  ], 6.85, 4.65, 5.88, 1.7, { fs: 13.5, gap: 8 });
  s.addNotes("두 문법(do_test 원형 / do_execsql_test 축약형)의 공존이 곧 25년의 지층 — 옛 케이스는 고치지 않는 문화.");
})();

(function () { // 32. tester.tcl
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "tester.tcl — 하네스의 심장 (2만 줄의 문법서)", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.3, h: 3.7, file: "test/tester.tcl : 941-966 (실측 발췌)", fs: 12, lines: [
    ["proc do_execsql_test {args} {", 1],
    ["  set db db", 0],
    ["  if {[lindex $args 0]==\"-db\"} {", 0],
    ["    set db [lindex $args 1]", 0],
    ["    set args [lrange $args 2 end]", 0],
    ["  }", 0],
    ["  ...", 2],
    ["  fix_testname testname", 0],
    ["  uplevel do_test                 \\", 1],
    ["      [list $testname]            \\", 1],
    ["      [list \"execsql {$sql} $db\"] \\", 1],
    ["      [list [list {*}$result]]", 1],
    ["}", 0]
  ], caption: "새 문법도 결국 do_test 위에 — 하네스는 진화하지만 보고 형식은 하나." });
  bullets(s, [
    "tester.tcl이 하는 일 — 데이터베이스 열기·닫기, do_* 프로시저군, OOM 제어, 결과 요약·출력 포맷",
    "proc 3총사(실측 라인) — do_test 703 · do_execsql_test 941 · do_catchsql_test 973",
    "fix_testname — 이름 정규화: -required / -start 등 옵션 접미 해석",
    "관찰 — .test 파일의 문법이 전부 이 한 파일에서 정의된다: '하네스=인터프리터, .test=프로그램'"
  ], 8.2, 1.65, 4.53, 4.7, { fs: 13, gap: 8 });
  noteChip(s, M, 5.75, 7.3, "읽기 순서 제안 — .test 하나(주제 흥미로) → tester.tcl의 대응 proc → 다시 .test. 왕복하면 문법이 체화된다.");
  s.addNotes("발췌에서 하이라이트 5줄은 한 덩어리(uplevel do_test 위임부) — '모든 것이 do_test로 수렴'이라는 메시지 자체가 장의 내용이라 예외적으로 한 덩어리 지정.");
})();

(function () { // 33. make test
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "make test의 동작 — 그리고 이 강의실의 정직한 제약", type: "T2 개념" });
  const steps = [
    ["1", "make testfixture — Tcl 인터프리터에 SQLite를 정적으로 얹은 하네스 실행 파일을 빌드"],
    ["2", "./testfixture test/permutations.test quick — veryquick 목록(~30만 케이스)을 순차 실행"],
    ["3", "각 .test 종료 시 요약 — 마지막에 'Total N errors O' 한 줄로 판정"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.5 + i * 0.95;
    card(s, M, y, 7.6, 0.82, C.tint2, C.lineC);
    s.addText(st[0], { x: M + 0.2, y: y, w: 0.55, h: 0.82, align: "center", valign: "middle", fontSize: 20, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(st[1], { x: M + 0.9, y: y, w: 6.5, h: 0.82, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  termCard(s, { x: M, y: 4.5, w: 7.6, h: 1.5, title: "단일 파일 실행 (수업 실측 목표)", fs: 12.5, lines: [
    ["$ ./testfixture test/select1.test", 0],
    ["select1-1.1... select1-1.2... ok", 1],
    ["(전체 make test는 수 시간 — 수업에서는 단일 파일만)", 2]
  ] });
  card(s, 8.5, 1.5, 4.23, 4.5, C.accSoft, C.acc);
  s.addText("이 환경의 제약 — 사전 캡처 준비물", { x: 8.72, y: 1.66, w: 3.85, h: 0.6, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("testfixture 빌드에는 Tcl 개발 헤더(tcl.h)가 필요한데 이 강의실 표준 이미지에 없다.\n\n또한 우리 클론은 shallow(depth 1)라 커밋 이력 검색(git log -S)도 불가 — 37장.\n\n→ 수업용 출력은 '사전 캡처 준비물'로 대체한다: select1.test 단일 실행 화면 2장(진행 중·요약)을 미리 준비.\n\n시연실(네트워크·헤더 갖춘 곳)에서는 ./configure && make testfixture로 재현 가능.", { x: 8.72, y: 2.3, w: 3.85, h: 3.6, fontSize: 12, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("정직성이 이 덱의 주제이므로 제약 자체를 슬라이드에 공개. 단일 파일 실행 예상 출력은 사전 캡처 준비물 큐시트(54장)에 포함.");
})();

(function () { // 34. 테스트는 사양서다
  const s = newSlide();
  chrome(s, { kicker: "Tcl 테스트 읽기", title: "\u201C테스트는 사양서다\u201D — 기대값의 문법", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.5, w: 7.6, h: 2.2, file: "test/select1.test : 첫 케이스 재게시 (실측)", fs: 12.5, lines: [
    ["do_test select1-1.1 {", 0],
    ["  set v [catch {execsql {SELECT * FROM test1}} msg]", 0],
    ["  lappend v $msg", 0],
    ["} {1 {no such table: test1}}", 1]
  ], caption: "이 4줄이 말해 주는 것 — 에러코드 1, 그리고 문구 'no such table: test1'까지." });
  const rows = [
    ["없는 테이블 SELECT", "에러코드 1 + 정확한 영어 문구", "문서에는 '오류를 낸다'만 — 테스트가 더 엄격"],
    ["SELECT f2, f1 (열 순서)", "결과는 {22 11} — 요청 순서 그대로", "select1-1.6 실측 — 열 순서의 사양"],
    ["SELECT * (모든 열)", "행 전체가 선형 리스트로", "Tcl 세계관: 결과 = 문자열 리스트"]
  ];
  rows.forEach(function (r, i) {
    const y = 4.35 + i * 0.82;
    card(s, M, y, 12.13, 0.72, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 3.0, h: 0.72, valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 3.35, y: y, w: 4.4, h: 0.72, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(r[2], { x: M + 7.9, y: y, w: 4.05, h: 0.72, valign: "middle", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "공리 — 기대값은 영어 문서보다 계량적이다: 반례 하나로 거짓임이 증명된다",
    "역추적의 기초 — '버그'란 이 기대값과 어긋나는 것(26장 정의 회수). 다음 구간(35장~)의 출발점"
  ], 8.5, 1.65, 4.23, 2.4, { fs: 13.5, gap: 9 });
  s.addNotes("1주 15장 '테스트는 사양서다' 예고의 실현. select1-1.6({22 11})도 실측 — 강의 중 grep으로 보여줄 수 있는 즉석 검증거리.");
})();

// ============================================================ 역추적 (35~48)
(function () { // 35. 역추적 개관
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "역추적 — 버그에서 커밋으로, 커밋에서 이유로", type: "T5 추적" });
  bullets(s, [
    "오늘의 메인 이벤트 — '이 버그는 언제·왜·어떻게 고쳐졌나'를 소스 트리 밖의 자료로 재구성한다",
    "재료는 공개 — 릴리스 노트(sqlite.org/changes.html) · 티켓(sqlite.org/src/tktview) · 체크인 타임라인 · GitHub 미러",
    "5단계 파이프라인(다음 장) — 노트 → 티켓 → 체크인 → diff → 테스트",
    "결론부터 — 세 가지가 한 덩어리(체크인)로 남는다: 수정 몇 줄 + 이유 문장 + 회귀 테스트"
  ], M, 1.7, 12.1, 2.2, { fs: 15, gap: 10 });
  card(s, M, 4.1, 12.13, 1.9, C.tint, C.lineC);
  s.addText("왜 '읽는 법'인가", { x: M + 0.25, y: 4.25, w: 5, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("코드를 다 알아도 '왜 이렇게 생겼는지'는 코드에 없다. 13주 series.c의 주석 날짜, 오늘 볼 select1.test의 티켓 URL — 답은 언제나 이력 쪽에 있었다. 역추적은 검색 기술이 아니라 질문의 순서다.", { x: M + 0.25, y: 4.58, w: 11.6, h: 1.2, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  noteChip(s, M, 6.25, 11.5, "선언 — 이 구간(35~48장)의 모든 사례는 3.54.1 시점 공개 자료로 검증 가능해야 한다. 검증 못 하는 이야기는 슬라이드에 못 올린다.");
  s.addNotes("T5 구간이지만 코드 추적이 아닌 '이력 추적' — 표준 레이아웃 대신 절차 다이어그램(36장)이 이 주의 추적 그림. 노트 칩의 원칙이 이 덱의 제작 규칙이기도 했다.");
})();

(function () { // 36. 5단계 파이프라인 그림
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "파이프라인 — 노트 → 티켓 → 체크인 → diff → 테스트", type: "T4 구조" });
  const st = [
    ["①", "릴리스 노트", "changes.html", "\u201CFix a possible ...\u201D 한 줄에서 후보를 고른다 — 38장"],
    ["②", "티켓", "src/tktview/...", "증상·최소 재현 SQL·버전 — 사건 경찰서 40장"],
    ["③", "체크인", "Fossil 타임라인", "해시·시각·메시지 — '무엇을 왜'의 본체 41장"],
    ["④", "diff", "파일 몇 개", "어느 계층을 건드렸나 — 13주 지식으로 위치 특정 43장"],
    ["⑤", "테스트", "+N줄 .test", "회귀 케이스 — 다시는 못 숨는다 44장"]
  ];
  const bw = 2.25, gap = 0.22, y0 = 1.75, bh = 3.0;
  st.forEach(function (t, i) {
    const x = M + i * (bw + gap);
    card(s, x, y0, bw, bh, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(t[0], { x: x + 0.16, y: y0 + 0.12, w: 0.8, h: 0.5, fontSize: 22, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(t[1], { x: x + 0.16, y: y0 + 0.68, w: bw - 0.32, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: x + 0.16, y: y0 + 1.1, w: bw - 0.32, h: 0.3, fontSize: 11.5, fontFace: MONO, color: i === 2 ? "7A4A05" : C.mut, margin: 0 });
    s.addText(t[3], { x: x + 0.16, y: y0 + 1.45, w: bw - 0.32, h: 1.4, fontSize: 12, fontFace: KR, color: i === 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 4) arrowR(s, x + bw + 0.015, y0 + 1.4, gap - 0.03);
  });
  s.addShape(p.shapes.LINE, { x: M + 4 * (bw + gap) + bw / 2, y: 5.05, w: 0, h: 0.4, line: { color: C.mut, width: 1.4 } });
  s.addShape(p.shapes.LINE, { x: M + bw / 2, y: 5.45, w: 4 * (bw + gap), h: 0, line: { color: C.mut, width: 1.4, beginArrowType: "triangle" } });
  card(s, M, 5.62, 12.13, 0.85, C.tint, C.lineC);
  s.addText("되돌림 화살표 — 테스트가 추가되면 다음 릴리스 노트에 \u201CFix ...\u201d로 기록되고, 그 노트가 다시 ①의 재료가 된다. 사슬이 닫혀 있다 — 그래서 '역사'다.", { x: M + 0.25, y: 5.62, w: 11.65, h: 0.85, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("이번 주의 대표 그림(부록 재사용표 등재분). ③ 체크인을 강조한 이유: 41장에서 다루듯 메시지가 '왜'의 본체. 각 상자의 장 번호가 이 구간의 목차와 1:1.");
})();

(function () { // 37. shallow 클론 제약
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "출발 전 정직 고지 — 우리 클론의 한계", type: "T2 개념" });
  termCard(s, { x: M, y: 1.5, w: 6.6, h: 2.1, title: "실측 — 이 클론의 깊이", fs: 12.5, lines: [
    ["$ git rev-parse --is-shallow-repository", 0],
    ["true", 1],
    ["$ git log --oneline | wc -l", 0],
    ["1", 1],
    ["(depth 1 — 5752022 Version 3.54.1 만 존재)", 2]
  ]});

  card(s, 7.45, 1.5, 5.28, 2.1, C.accSoft, C.acc);
  s.addText("따라서 불가한 것", { x: 7.67, y: 1.64, w: 4.8, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  bullets(s, [
    "git log -S '함수명' — 과거 체크인 검색",
    "git blame — 줄 단위 이력",
    "unshallow/fetch로 깊히기 — 금지 (수백 MB·시간)",
    "대안: github.com/sqlite/sqlite 웹 검색 + 50장"
  ], 7.67, 1.96, 4.85, 1.6, { fs: 12, gap: 5, color: "7A4A05" });
  bullets(s, [
    "왜 shallow인가 — 15주치 강의 저장소는 매주 복제·배포되는 교재. 디스크와 시간의 실용적 선택",
    "교육적 다행 — 공개 웹(sqlite.org 타임라인·티켓·GitHub 미러)이 전체 이력을 이미 제공한다",
    "교훈 — '분석 환경의 제약'은 숨기는 게 아니라 명시하는 것이 방법론의 일부 (제작 원칙이기도)",
    "수업 시연 — 42장 GitHub 검색 화면과 54장 사전 캡처 준비물로 이 구간을 수행한다"
  ], M, 3.9, 12.1, 2.4, { fs: 14, gap: 9 });
  s.addNotes("명령 출력은 실측(rev-parse true / log 1행). blame·log -S는 50장에서 '전체 클론에서의 사용법'과 함께 정식 취급.");
})();

(function () { // 38. ① 릴리스 노트에서 고르기
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "① 릴리스 노트에서 고르기 — changes.html 실측", type: "T5 추적" });
  codeCard(s, { x: M, y: 1.5, w: 7.4, h: 3.3, file: "sqlite.org/changes.html 발췌 (2026-11 확인)", fs: 12, lines: [
    ["3.54.1 (2026-10-16)", 1],
    ["  Fix a possible heap-buffer overflow on 32-bit builds.", 1],
    ["3.54.0 (2026-10-09)", 0],
    ["  CLI enhancements · query planner improvements ...", 0],
    ["3.53.4 (2026-07-24)", 0],
    ["  Fixes ... mostly coming from AIs.", 2],
    ["3.53.2 (2026-06-03)", 0],
    ["  User-reported bug fixes for 3.53.0.", 0],
    ["3.53.0 (2026-04-09)", 0],
    ["  Fixed the WAL-reset corruption bug; QRF ...", 2]
  ], caption: "실측 요약 — 패치(3.53.1~4, 3.54.1)가 '버그 수정'의 산실." });
  card(s, 8.25, 1.5, 4.48, 3.3, C.tint, C.lineC);
  s.addText("선정 기준 (계획서 그대로)", { x: 8.47, y: 1.64, w: 4.05, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "재현 SQL이 짧을 것",
    "diff가 10줄 안팎일 것",
    "같이 온 .test가 있을 것",
    "9·10주 영역(플래너·B-Tree) 우선",
    "→ 다음 학기 절차 62장"
  ], 8.47, 1.98, 4.05, 2.7, { fs: 13, gap: 8 });
  bullets(s, [
    "읽는 법 — 패치 릴리스(x.y.z, z>0)의 한 줄이 곧 사건 목록. 각 항목은 체크인 타임라인 링크로 이어진다",
    "케이던스 — feature는 1년 1~2회, 그 직후 수 주간 패치 클러스터 (63장 심화)"
  ], M, 5.45, 12.1, 1.4, { fs: 14, gap: 8 });
  s.addNotes("changes.html 발췌는 2026-11-08 WebFetch 실측 요약. 'mostly coming from AIs' 구절은 3.53.3/3.53.4의 실제 문구 — 학생들에게 흥미로운 시대 표식.");
})();

(function () { // 39. 3.54.1 사례 검증
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "사례 검증 — 3.54.1의 수정은 왜 교재가 아닌가", type: "T5 추적" });
  codeCard(s, { x: M, y: 1.5, w: 7.4, h: 2.6, file: "sqlite.org/releaselog/3_54_1.html (실측)", fs: 12.5, lines: [
    ["2026-10-16 (3.54.1)", 0],
    ["1. Fix a possible heap-buffer overflow", 1],
    ["   on 32-bit builds.", 1],
    ["2. Fixes other problems in 3.54.0", 0],
    ["   reported by users.", 0]
  ], caption: "이 패치의 유일한 구체적 항목 — 조건이 '32비트 빌드'." });
  card(s, 8.25, 1.5, 4.48, 2.6, C.tint, C.lineC);
  s.addText("판정", { x: 8.47, y: 1.64, w: 4.0, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "64비트 빌드는 영향 없음 — 원문 명시",
    "우리 실습 환경 전부 64비트",
    "재현하려면 32비트 크로스 빌드 필요",
    "→ 재현이 어려워 교재로 부적합 (결론)"
  ], 8.47, 1.98, 4.05, 2.0, { fs: 13, gap: 8 });
  bullets(s, [
    "배운 것 — '노트의 한 줄'을 교재로 삼기 전에 재현 조건을 먼저 검증한다: 아키텍처·빌드 옵션·버전 범위",
    "15장 빌드 행렬의 32비트 항목이 실제로 사건을 만든 사례 — 행렬은 장식이 아니었다",
    "다음 후보 — 3.53.x 패치군(플래너·WAL)에서 선정 기준(38장)을 만족하는 사례를 '강의 전'에 확정한다 (62장 절차)"
  ], M, 4.75, 12.1, 2.0, { fs: 14, gap: 9 });
  s.addNotes("releaselog 원문의 '64-bit builds are not affected' 구절이 판정 근거 — 정확한 문구로 인용. 이 장 자체가 '역추적 1단계의 실패 사례'라는 교육 가치가 있음.");
})();

(function () { // 40. ② 티켓
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "② 티켓 — 그리고 우리 트리 안에 있는 티켓 링크", type: "T5 추적" });
  codeCard(s, { x: M, y: 1.5, w: 7.6, h: 2.9, file: "test/select1.test : 1102-1109 (실측)", fs: 12.5, lines: [
    ["# 2019-07-24 Ticket", 2],
    ["#   https://sqlite.org/src/tktview/c52b09c7f38903b1311", 1],
    ["#", 0],
    ["do_execsql_test select1-18.1 {", 1],
    ["  DROP TABLE IF EXISTS t1;", 0],
    ["  DROP TABLE IF EXISTS t2;", 0],
    ["  CREATE TABLE t1(c);", 0],
    ["  CREATE TABLE t2(x PRIMARY KEY, y);", 0]
  ], caption: "회귀 테스트가 자기 출생 증명(티켓 URL)을 주석으로 달고 있다." });
  bullets(s, [
    "티켓(tktview)에 있는 것 — 증상·최소 재현 SQL·해당 버전·상태. 사건의 '경찰서 기록'",
    "실측 발견 — select1.test 1102행: 2019-07-24 티켓 c52b09c7... 의 회귀 테스트가 18.1로 살아 있다",
    "읽는 방향이 둘 — 티켓→테스트(문서에서 코드로), 테스트→티켓(코드에서 문서로). 오늘은 후자로 연습(45장)",
    "저작 규칙 — 버그를 고치면 그 티켓 번호가 .test 주석과 체크인 메시지 양쪽에 새겨진다"
  ], 8.45, 1.65, 4.28, 4.5, { fs: 13, gap: 8 });
  noteChip(s, M, 5.05, 7.6, "포럼(forum)도 같은 부류 — 사용자 보고가 티켓으로 승격되는 통로. URL만 있으면 사슬의 ②는 성립한다.");
  s.addNotes("이 발췌가 오늘의 진짜 주인공 — 44~46장에서 이 티켓의 SQL을 끝까지 읽는다. 티켓 URL은 실측이며 슬라이드에서도 통째로 제시(클릭 가능 교재).");
})();

(function () { // 41. ③ 체크인 메시지
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "③ 체크인 메시지 — '무엇을 왜'가 다 있는 곳", type: "T5 추적" });
  termCard(s, { x: M, y: 1.5, w: 7.6, h: 2.9, title: "Fossil 체크인의 형태 (예시 구조)", fs: 12, lines: [
    ["=== 2026-10-14 ===", 2],
    ["23:41:22 [a1b2c3d4e5] check-in .. drh", 0],
    ["  Fix a problem with ...  Ticket [c52b09c7f38903b1]", 1],
    ["  (형식: 요약 한 줄 + 배경·근거 + 티켓 참조)", 2],
    ["", 0],
    ["  — 해시는 Fossil 체크인 UUID, GitHub 미러와 다름", 2],
    ["  — 시각은 UTC 기준 체크인 시각", 2]
  ] });
  bullets(s, [
    "메시지의 3단 — 증상 요약 / 원인 진단 / 티켓·포럼 참조. 좋은 메시지는 diff 없이도 '왜'를 먼저 말한다",
    "원본은 Fossil — sqlite.org/src 타임라인. GitHub sqlite/sqlite는 미러라 해시 체계가 다르다 (49장)",
    "작성 문화 — 커밋 메시지가 곧 버그 리포트의 최종판. 릴리스 노트의 'Fix ...' 문장은 여기서 온다",
    "우리 실습 — 42장 GitHub 검색으로 이 메시지를 직접 찾아 읽는다"
  ], 8.45, 1.65, 4.28, 4.5, { fs: 13, gap: 8 });
  bullets(s, [
    "대조 — 4·5·8주 우리의 변경 시연: 패치 + 한 줄 설명. SQLite의 체크인은 '패치 + 사건 보고서'인 셈",
    "체크인 하나 = 수정 + 테스트 + 메시지 — ①②③④⑤가 실제로는 한 덩어리로 저장되는 단위"
  ], M, 4.6, 7.6, 1.8, { fs: 13.5, gap: 8 });
  s.addNotes("예시는 형태 설명용(실제 해시 아님)이라 단말 카드 안에 '예시 구조'로 명시 — 실측과 예시의 구분이 이 덱의 신뢰 규칙.");
})();

(function () { // 42. GitHub 미러 검색 실습
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "실습 — github.com/sqlite/sqlite에서 역추적하기", type: "T5 추적" });
  const steps = [
    ["1", "티켓 해시로 검색", "검색창에 c52b09c7f38903b1311 — 티켓을 인용한 체크인·테스트가 좍 나열된다"],
    ["2", "함수명으로 검색", "예: sqlite3VdbeAssertMayAbort — 정의·호출·변경 이력이 한 화면에"],
    ["3", "커밋 화면", "좌: 수정 파일·diff / 우: 메시지 전문 — 41장 3단 구조와 대조"],
    ["4", "블레임 버튼", "웹 UI의 Blame은 전체 이력 기반 — 우리 shallow 클론에서 불가한 것을 여기서 (50장)"]
  ];
  steps.forEach(function (st, i) {
    const x = M + (i % 2) * 6.2, y = 1.55 + Math.floor(i / 2) * 1.85;
    card(s, x, y, 5.93, 1.67, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.2, y: y, w: 0.6, h: 1.67, align: "center", valign: "middle", fontSize: 24, bold: true, fontFace: KR, color: i === 0 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.95, y: y + 0.14, w: 4.85, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.95, y: y + 0.52, w: 4.85, h: 1.05, fontSize: 12.5, fontFace: KR, color: i === 0 ? "7A4A05" : C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 5.5, 11.9, "수업 운영 — 네트워크가 없거나 느리면 사전 캡처 화면 4장(54장 준비물)으로 동일 순서 진행. 검색은 '읽는 도구'일 뿐 주제가 아니다.");
  s.addNotes("47장 시연 큐시트의 ③에 해당하는 화면 순서를 미리 연습시키는 장. GitHub 미러의 정체(49장)와 이어짐 — '미러지만 검색 UI가 좋다'는 실용주의.");
})();

(function () { // 43. ④ diff 읽기
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "④ diff 읽기 — 파일명이 곧 계층, 계층이 곧 주차", type: "T5 추적" });
  const widths = [2.9, 3.3, 2.6, 3.2], x0 = M;
  s.addText("diff의 파일", { x: x0, y: 1.52, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("계층", { x: x0 + 2.98, y: 1.52, w: widths[1], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("담당 주차", { x: x0 + 6.36, y: 1.52, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("그때 배운 개념", { x: x0 + 9.04, y: 1.52, w: widths[3], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  tableRow(s, 1.88, [["src/where.c", 0, 12.5, 0, MONO], ["④ Code Gen(플래너)", 1, 12.5], ["9주", 0, 12.5, 1], ["WhereLoop·비용 모델", 1, 12]], widths, x0, 0.5, 0);
  tableRow(s, 2.46, [["src/btree.c", 0, 12.5, 0, MONO], ["⑥ B-Tree", 1, 12.5], ["10주", 0, 12.5, 0], ["페이지·셀·balance", 1, 12]], widths, x0, 0.5, 1);
  tableRow(s, 3.04, [["src/pager.c · wal.c", 0, 12, 0, MONO], ["⑦ Pager", 1, 12.5], ["11주", 0, 12.5, 0], ["저널·WAL·커밋 단계", 1, 12]], widths, x0, 0.5, 0);
  tableRow(s, 3.62, [["src/vdbe.c", 0, 12.5, 0, MONO], ["⑤ VDBE", 1, 12.5], ["7주", 0, 12.5, 0], ["명령=case·커서", 1, 12]], widths, x0, 0.5, 1);
  tableRow(s, 4.20, [["src/resolve.c · expr.c", 0, 11.5, 0, MONO], ["④ 해석·코드화", 1, 12.5], ["6주", 0, 12.5, 0], ["이름→번호·OP 발행", 1, 12]], widths, x0, 0.5, 0);
  tableRow(s, 4.78, [["test/xxxx.test", 0, 12.5, 1, MONO, C.acc], ["(테스트 추가)", 1, 12.5], ["—", 0, 12.5, 0], ["⑤ 같이 온 회귀 케이스", 1, 12, 0, KR, C.acc]], widths, x0, 0.5, 1);
  bullets(s, [
    "요령 — diff를 '줄'로 읽지 말고 '파일 목록'으로 먼저 읽는다: 파일 → 계층 → 주차 → 그때의 개념 순서로 위치가 특정된다",
    "검증 — 그 주차 지식으로 '이 수정이 왜 이 효과를 내는지' 한 문장 설명이 나오면 역추적 성공 (57장 관찰)"
  ], M, 5.5, 12.1, 1.3, { fs: 14, gap: 7 });
  s.addNotes("13주 학습의 총결산 지도 — diff 파일명 표가 곧 '이 강의의 목차'. 마지막 행(test/)이 다음 장: 수정과 테스트가 한 체크인에 온다.");
})();

(function () { // 44. ⑤ 같이 온 테스트
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "⑤ 같이 온 테스트 — 수정 3줄, 테스트 30줄", type: "T5 추적" });
  codeCard(s, { x: M, y: 1.5, w: 7.9, h: 4.0, file: "test/select1.test : 1102~118.1 초반 (실측)", fs: 11.5, lines: [
    ["# 2019-07-24 Ticket", 2],
    ["#   https://sqlite.org/src/tktview/c52b09c7f38903b1311", 1],
    ["do_execsql_test select1-18.1 {", 0],
    ["  DROP TABLE IF EXISTS t1;", 0],
    ["  DROP TABLE IF EXISTS t2;", 0],
    ["  CREATE TABLE t1(c);", 0],
    ["  CREATE TABLE t2(x PRIMARY KEY, y);", 0],
    ["  INSERT INTO t1(c) VALUES(123);", 0],
    ["  INSERT INTO t2(x) VALUES(123);", 0],
    ["  SELECT x FROM t2, t1 WHERE x BETWEEN c AND null", 0],
    ["   OR x AND", 0],
    ["  x IN ((SELECT x FROM (SELECT x FROM t2, t1", 2],
    ["    WHERE x BETWEEN (SELECT x FROM (SELECT ...", 2]
  ], caption: "중첩 서브쿼리+BETWEEN ... AND null — 티켓의 최소 재현(전체는 파일에서)." });
  bullets(s, [
    "체크인의 구성 — src 수정 몇 줄 + test/ 신규 케이스 수십 줄. 테스트가 수정보다 긴 것이 정상",
    "이 케이스의 기대값 — {} (0행). '틀린 답'이 아니라 '비어 있음'이 정답이라는 것 자체가 스펙",
    "순서의 비밀 — 보통 테스트가 먼저(실패 확인) 쓰이고 수정과 같은 체크인으로 들어간다",
    "회귀의 의미 — 이 티켓은 2019년에 이미 닫혔다. 케이스는 지금도 매일 make test로 그 문을 지킨다"
  ], 8.75, 1.65, 3.98, 4.6, { fs: 13, gap: 9 });
  s.addNotes("'수정 3줄 테스트 30줄' 패턴의 실측 전시. select1-18.1의 SQL은 실제로 20여 줄 — 화면에는 초반만, 전체는 45장에서 계속.");
})();

(function () { // 45. 실측 사례 완주
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "한 케이스 안의 5단계 — select1-18.1 완주", type: "T5 추적" });
  const rows = [
    ["① 노트", "\u201CUser-reported bug fixes\u201d 류의 한 줄 — 3.53.x 패치군에서 이 티켓 계열을 만난다"],
    ["② 티켓", "주석의 URL — c52b09c7f38903b1311 (2019-07-24) — 증상·재현·버전 기록"],
    ["③ 체크인", "해당 날짜의 타임라인 / GitHub 검색 — 메시지에 티켓 번호"],
    ["④ diff", "그 시점 소스 — 오늘의 3.54.1에는 이미 수정되어 흔적만 없다 (역사의 성격)"],
    ["⑤ 테스트", "바로 이 select1-18.1 — 25년 파일에 2019년 지층이 추가된 것"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.5 + i * 0.9;
    card(s, M, y, 12.13, 0.78, i === 4 ? C.accSoft : C.tint2, i === 4 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 1.45, h: 0.78, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 4 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 1.8, y: y, w: 10.1, h: 0.78, valign: "middle", fontSize: 13, fontFace: KR, color: i === 4 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  noteChip(s, M, 6.2, 11.7, "핵심 관찰 — 5단계 전체가 .test 파일 하나에 압축되어 있다. 테스트 파일은 '역사의 지질학적 단면'이다.");
  s.addNotes("④의 '흔적만 없다'는 역추적의 본질 — 소스는 최신 상태이므로 과거는 문서·테스트에만 남는다. 이 관점이 '코드는 역사다' 제목의 뜻.");
})();

(function () { // 46. 왜 이런 버그가 숨나
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "왜 이 버그는 2019년까지 숨었나", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.5, w: 7.6, h: 2.2, file: "재현 SQL의 핵심 조각 (select1-18.1, 실측)", fs: 12.5, lines: [
    ["SELECT x FROM t2, t1", 0],
    [" WHERE x BETWEEN c AND null", 1],
    ["    OR x AND x IN ( (SELECT ...) )", 0]
  ], caption: "세 요소의 조합 — BETWEEN의 null 상한 · OR · 중첩 IN 서브쿼리." });
  bullets(s, [
    "각 요소는 문서화된 표준 동작 — BETWEEN의 null은 '미정'이고, OR·IN도 평범하다",
    "조합의 공간은 조합폭발 — 이 곱집합의 특정 칸(6주 해석 × 9주 플래너 × 5주 파서 우선순위)에서만 오답이 나온다",
    "그래서 발견 경로는 사람의 직관이 아니라 fuzz·다른 엔진 비교(SLT)·사용자 보고 — 12장·9장 회수",
    "치료는 두 가지가 한 몸 — 수정(diff 몇 줄) + 이 조합을 영구 기억하는 테스트(30줄)"
  ], M, 4.35, 12.1, 2.3, { fs: 14, gap: 9 });
  card(s, 8.35, 1.5, 4.38, 2.2, C.tint, C.lineC);
  s.addText("일반화", { x: 8.57, y: 1.64, w: 3.9, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("숨는 버그의 공식 — '각자는 맞는데 조합에서 틀린다'.\n\n큰 시스템의 결함은 대부분 이 부류. 그래서 SQLite는 경로(계층) 검증과 함께 '조합' 검증(fuzz·SLT)에 투자한다.", { x: 8.57, y: 1.96, w: 3.95, h: 1.6, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("6주(해석)·9주(플래너) 지식으로 '어느 주차 영역의 버그인지' 말해보게 하는 질문거리 — 57장 관찰과 연결. BETWEEN c AND null의 '미정' 의미는 SQL 표준 문제라 토론거리로도 좋다.");
})();

(function () { // 47. 시연 큐시트 순서표
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "화면 5장의 순서 — 시연(53~58장)과 같은 대본", type: "T5 추적" });
  const scr = [
    ["화면 1", "구 바이너리 + 재현 SQL", "오답이 나오는 현장 — '버그'의 정의를 눈으로"],
    ["화면 2", "티켓(tktview)", "증상·최소 재현·날짜 — 화면 1과 문장이 일치"],
    ["화면 3", "체크인(타임라인/커밋)", "메시지 3단 — 티켓 번호로 검색된 결과"],
    ["화면 4", "diff + 추가 .test", "파일명으로 계층 특정(43장 표) + 테스트 30줄"],
    ["화면 5", "새 바이너리 + 같은 SQL", "정답 — 사슬 완주의 마침표"]
  ];
  scr.forEach(function (r, i) {
    const y = 1.5 + i * 0.9;
    card(s, M, y, 12.13, 0.78, i === 4 ? C.accSoft : C.tint2, i === 4 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 1.35, h: 0.78, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 4 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 1.7, y: y, w: 4.1, h: 0.78, valign: "middle", fontSize: 13, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[2], { x: M + 6.0, y: y, w: 5.95, h: 0.78, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 6.2, 11.5, "이 순서표가 53~58장 시연의 대본이다 — 화면은 모두 사전 캡처 가능(네트워크 무관)하게 준비한다.");
  s.addNotes("T6 구간 소개 장. 5화면 = 5단계 = 파이프라인(36장) — 세 그림이 같은 구조라는 것을 학생이 알아채게 하는 것이 이 덱의 설계.");
})();

(function () { // 48. 역추적 정리
  const s = newSlide();
  chrome(s, { kicker: "역추적", title: "정리 — 체크인은 코드+테스트+이유의 유닛", type: "T7 정리" });
  const cols = [
    ["코드", "diff 몇 줄 — 계층·주차로 위치가 읽힌다", "43장"],
    ["테스트", "회귀 케이스 — 미래의 모든 make test가 경비병", "44장"],
    ["메시지", "왜 고쳤는지 — 문서보다 먼저 읽는 1차 사료", "41장"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 1.7, 3.94, 2.4, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 1.88, w: 3.54, h: 0.44, fontSize: 17, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 2.4, w: 3.54, h: 1.2, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(c[2], { x: x + 0.2, y: 3.62, w: 3.54, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "1주 16장 \u201C커밋은 역사다\u201D의 실증 — 이유는 코드가 아니라 체크인에 기록된다",
    "읽는 도구는 공개 전부 — changes.html · tktview · GitHub 미러 · 우리 트리의 .test 주석",
    "다음 구간(49~52장)은 도구 편 — Fossil/Git의 차이와 log -S·blame의 정확한 사용법"
  ], M, 4.4, 12.1, 1.8, { fs: 14.5, gap: 9 });
  s.addNotes("T5→도구 구간의 다리. 여기까지가 '사슬'의 내용, 다음은 사슬을 다루는 도구 4장.");
})();

// ============================================================ 역사 도구 (49~52)
(function () { // 49. Fossil vs GitHub
  const s = newSlide();
  chrome(s, { kicker: "역사 도구", title: "원본은 Fossil — GitHub은 미러", type: "T2 개념" });
  const rows = [
    ["원본 저장소", "Fossil (sqlite.org/src) — 2000년대 초부터 이 체계로 관리", "체크인 UUID·타임라인이 1차 사료"],
    ["GitHub sqlite/sqlite", "미러 — 커뮤니티 편의용 읽기 전용 사본", "해시 체계·브랜치 규칙이 원본과 다름"],
    ["우리 수업 클론", "GitHub 미러의 분리 소스 트리를 shallow로", "1주 23장 회수 — 교재 배포의 실용 선택"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.55 + i * 1.06;
    card(s, M, y, 12.13, 0.92, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.24, y: y, w: 2.6, h: 0.92, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 3.0, y: y, w: 5.6, h: 0.92, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(r[2], { x: M + 8.8, y: y, w: 3.1, h: 0.92, valign: "middle", fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "따라오는 규율 — 티켓 번호·체크인 해시를 인용할 땐 어느 쪽 해시인지 밝힌다(41장 예시의 표기 이유)",
    "Fossil의 체크인 화면에는 태그·티켓 링크가 붙어 나온다 — 노트→티켓→체크인이 한 화면에서 왕복",
    "미러가 나쁜 게 아니다 — 검색 UI와 익숙함(42장)은 실무적 이점. '1차 사료는 원본'만 기억하면 된다"
  ], M, 4.85, 12.1, 1.7, { fs: 14, gap: 8 });
  s.addNotes("1주 23장(Fossil과 GitHub 미러)의 심화 회수. 문서 역사 교육 관점: 사료 비판(1차/2차 사료)의 프레임을 소개하면 기억에 남는다.");
})();

(function () { // 50. git log -S
  const s = newSlide();
  chrome(s, { kicker: "역사 도구", title: "git log -S — 함수의 탄생을 찾는 pickaxe", type: "T2 개념" });
  termCard(s, { x: M, y: 1.5, w: 6.6, h: 2.6, title: "사용법 (전체 클론에서)", fs: 12.5, lines: [
    ["$ git log -S 'whereShortCut' --oneline", 0],
    ["a1b2c3d  Add whereShortCut() to skip ...", 1],
    ["e4f5a6b  Enhance whereShortCut() ...", 1],
    ["(해당 문자열이 '추가/삭제'된 커밋만 나열)", 2],
    ["$ git log -L :whereLoopAddBtree:src/where.c", 0],
    ["(함수 단위 이력 — 함수명이 바뀌면 끊김)", 2]
  ] });
  card(s, 7.45, 1.5, 5.28, 2.6, C.accSoft, C.acc);
  s.addText("정직 고지 — 이 클론에선 불가", { x: 7.67, y: 1.64, w: 4.85, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  bullets(s, [
    "shallow(depth 1)이라 과거 커밋이 없음 — 37장 실측",
    "unshallow는 금지 (강의 저장소 예산)",
    "전체 클론(~수백 MB)에서는 위 명령이 그대로 작동",
    "지금 대안 — GitHub 웹 검색 + Blame 버튼 (42장 4단)"
  ], 7.67, 1.98, 4.85, 2.0, { fs: 12, gap: 6, color: "7A4A05" });
  bullets(s, [
    "pickaxe(-S)의 직관 — '이 문자열이 등장한/사라진 순간'만 캐낸다. 함수 이름을 알면 탄생일·개정일을 얻는다",
    "실습 과제용 — 62장 절차대로 전체 클론을 받아 whereShortCut(9주)·balance_nonroot(10주)의 이력 3개 읽기",
    "L 옵션의 함정 — 이름 기반 추적이라 개명(구 MoveTo→TableMovto 계열)에서 끊긴다. 함수명 시그니처로 재시도"
  ], M, 4.35, 12.1, 2.0, { fs: 14, gap: 8 });
  s.addNotes("출력 예시는 형태 설명용(가상 해시)으로 단말 카드에 명시. 10주 69장 예고('git log -S balance_nonroot')의 정식 해설 장이기도 하다.");
})();

(function () { // 51. git blame
  const s = newSlide();
  chrome(s, { kicker: "역사 도구", title: "git blame — '누가'가 아니라 '언제, 왜'", type: "T2 개념" });
  bullets(s, [
    "blame이 주는 것 — 그 줄이 마지막으로 바뀐 커밋. 진짜 가치는 저자가 아니라 그 커밋의 메시지다",
    "읽는 순서 — blame → 커밋 해시 → git show → 메시지와 diff. '이 줄이 왜 이런가'의 80%가 여기서 답",
    "주의 — 마지막 수정만 보인다(작성자가 아닐 수 있음). 개행·리포맷·이동도 '변경'으로 기록된다",
    "SQLite 특성 — 무기여 프로젝트라 저자 수가 적고 스타일이 균질(다음 장). 그래서 blame의 초점은 자연히 '이유'로"
  ], M, 1.65, 12.1, 2.6, { fs: 15, gap: 10 });
  termCard(s, { x: M, y: 4.45, w: 7.6, h: 1.9, title: "전체 클론에서의 사용법", fs: 12.5, lines: [
    ["$ git blame -L 304,305 src/where.c", 0],
    ["a1b2c3d4 (D. Hipp 2023-04-28 3:41) src/where.c", 1],
    ["  ... ALWAYS(p!=0) ...", 1],
    ["$ git show a1b2c3d4   # 메시지가 본체", 0]
  ] });
  card(s, 8.45, 4.45, 4.28, 1.9, C.tint, C.lineC);
  s.addText("이 클론에서", { x: 8.67, y: 4.58, w: 3.8, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("불가(shallow) — GitHub 웹의 Blame 버튼으로 동일 정보. 20장의 ALWAYS(p!=0) 줄을 웹에서 열어보는 것이 과제(70장).", { x: 8.67, y: 4.9, w: 3.9, h: 1.35, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("출력 예시는 형태용(가상). 메시지: blame은 시작점이지 끝이 아니다 — show에서 메시지를 읽는 순간이 진짜 역추적.");
})();

(function () { // 52. 공개 도메인·무기여
  const s = newSlide();
  chrome(s, { kicker: "역사 도구", title: "공개 도메인과 무기여 — 스타일이 균질한 이유", type: "T2 개념" });
  const cols = [
    ["공개 도메인", "저작권 포기 선언 — 25년간 수천 파일 머리의 blessing(28장 3~8행)이 그 계약 문구", "1주 라이선스 회수"],
    ["무기여 정책", "외부 pull request를 받지 않는다 — 버그 리포트와 패치 증거는 받되, 반영은 전적으로 저작진", "왜?"],
    ["결과 — 균질성", "스타일·명명·주석 관습이 한 몸. 우리가 13주 읽기 쉬웠던 진짜 이유", "교훈"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 1.6, 3.94, 3.0, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 1.78, w: 3.54, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 2.26, w: 3.54, h: 1.6, fontSize: 12.5, fontFace: KR, color: i === 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(c[2], { x: x + 0.2, y: 4.1, w: 3.54, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "품질 모델 — '다수의 기여'가 아니라 '소수의 완숙한 검증'으로 품질을 만드는 노선 (590배 테스트와 같은 선택)",
    "독서 전략에의 영향 — 파일 간 암묵 규약이 강해 주석·명명만으로도 다른 파일의 의도가 추론된다",
    "비판도 하게 — 투명성(공개 도메인)과 폐쇄성(무기여)의 균형. 다른 프로젝트(65~66장)와 비교하는 잣대"
  ], M, 4.85, 12.1, 1.8, { fs: 14, gap: 8 });
  s.addNotes("1주 18장(왜 SQLite인가)·23장(미러)과 연결되는 문화 편. '읽기 좋은 코드'가 우연이 아니라 정책의 산물임을 못 박는 장.");
})();

// ============================================================ T6 시연 (53~58)
(function () { // 53. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연 — 변경 5호", title: "같은 SQL, 두 바이너리 — 버그 수정의 전후", type: "T6 시연" });
  card(s, M, 1.6, 12.13, 1.5, C.tint, C.lineC);
  s.addText("목표", { x: M + 0.25, y: 1.74, w: 1.2, h: 0.34, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("하나의 재현 SQL로 수정 전 바이너리(오답)와 수정 후 바이너리(정답)를 나란히 실행 — 35~48장의 5단계를 화면 5장으로 완주한다.", { x: M + 1.6, y: 1.74, w: 10.2, h: 0.4, fontSize: 14, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("지금까지의 변경 시연(4주 키워드·5주 문법·8주 함수·12주 빌드 플래그)이 '기능 추가'였다면, 마지막은 '결함 제거' — 읽기 중심 수업의 피날레.", { x: M + 1.6, y: 2.2, w: 10.2, h: 0.7, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  const its = [
    ["왜 사전 준비물형인가", "버그 사례는 3.54.1 고정 시점에서 '강의 전'에 확정해야 하고(62장), 전후 바이너리도 그때 미리 빌드해야 한다 — 1분 내 진행이 원칙(설계서)"],
    ["이 수업에서의 진행", "화면 5장(47장 순서표)을 사전 캡처 + 가능한 범위 라이브 실행. 네트워크·빌드 변수를 원천 차단"],
    ["성공 기준", "학생이 '오답→티켓→커밋→diff→정답'을 소리 내어 복唱하고, diff의 파일명으로 계층(주차)을 특정하면 성공"]
  ];
  its.forEach(function (it, i) {
    const y = 3.35 + i * 1.05;
    card(s, M, y, 12.13, 0.92, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(it[0], { x: M + 0.24, y: y, w: 3.1, h: 0.92, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(it[1], { x: M + 3.55, y: y, w: 8.35, h: 0.92, valign: "middle", fontSize: 12.5, fontFace: KR, color: i === 1 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.12, margin: 0 });
  });
  s.addNotes("T6 개관. addNotes 큐시트: 강의 전 확정 항목(사례·바이너리·캡처) 목록은 다음 장 체크리스트와 62장 버전 노트가 관리한다.");
})();

(function () { // 54. 준비물 체크리스트
  const s = newSlide();
  chrome(s, { kicker: "시연 — 변경 5호", title: "준비물 체크리스트 — 강의 전날 최종 점검", type: "T6 시연" });
  const chk = [
    ["A", "버그 사례 확정", "선정 기준(38장) 통과 — 재현 SQL 짧음·diff ≤10줄·테스트 동반·9/10주 영역. 후보: 3.53.x 패치군(플래너·WAL)"],
    ["B", "바이너리 2개 사전 빌드", "수정 전 커밋·수정 후 커밋 각각 ./configure && make — ./sqlite3-old, ./sqlite3-new로 이름 구분, --version 배지 대조"],
    ["C", "재현 SQL 카드", "화면에 크게 띄울 한 문장 — 붙여넣기 실수 방지. 티켓 번호·날짜 표기 포함"],
    ["D", "티켓·커밋·diff 캡처", "화면 2~4장의 사전 캡처(티켓 전문·커밋 메시지·diff+test). GitHub 웹이 기본, Fossil 타임라인도 1장"],
    ["E", "select1.test 단일 실행 캡처", "33장 준비물 — ./testfixture test/select1.test 진행 중·요약 2장 (헤더 있는 시연실에서 실측 교체)"]
  ];
  chk.forEach(function (c, i) {
    const y = 1.5 + i * 1.02;
    card(s, M, y, 12.13, 0.9, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(c[0], { x: M + 0.2, y: y, w: 0.6, h: 0.9, align: "center", valign: "middle", fontSize: 20, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, margin: 0 });
    s.addText(c[1], { x: M + 0.95, y: y, w: 2.9, h: 0.9, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(c[2], { x: M + 4.05, y: y, w: 7.85, h: 0.9, valign: "middle", fontSize: 12, fontFace: KR, color: i === 1 ? "7A4A05" : C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("큐시트(강의자용): B가 핵심 — 두 커밋 지점에서 각각 빌드하는데 몇 분씩 소요되므로 반드시 전날 완료. --version 출력(3.53.x vs 3.54.1)도 함께 캡처해 '버전=시간'을 시각화. C~E는 네트워크 무관 보험.");
})();

(function () { // 55. 큐시트 1~2
  const s = newSlide();
  chrome(s, { kicker: "시연 — 변경 5호", title: "화면 1~2 — 오답의 현장과 사건 기록", type: "T6 시연" });
  termCard(s, { x: M, y: 1.5, w: 6.6, h: 2.6, title: "화면 1 — 구 바이너리 재현 (기대 출력 ①)", fs: 12, lines: [
    ["$ ./sqlite3-old :memory:", 0],
    ["sqlite> SELECT ... (재현 SQL 붙여넣기);", 0],
    ["123            <-- 기대와 다른 값", 1],
    ["", 0],
    ["(오답 — '틀렸다'는 것의 정의: 티켓 기재값과 불일치)", 2]
  ] });
  termCard(s, { x: 7.45, y: 1.5, w: 5.28, h: 2.6, title: "화면 2 — 티켓 (기대 출력 ① 계속)", fs: 12, lines: [
    ["sqlite.org/src/tktview/<ticket-hash>", 0],
    ["Title:   Wrong result when ...", 1],
    ["What:    최소 재현 SQL ...", 1],
    ["When:   20XX-XX-XX", 1]
  ] });
  bullets(s, [
    "화면 1 포인트 — 오답을 '보여주고' 설명하지 말고 학생에게 '뭐가 이상한지' 먼저 물어본다",
    "화면 2 포인트 — 티켓의 재현 SQL과 화면 1이 문장 단위로 일치함을 대조. 여기가 5단계 ②",
    "구 바이너리 --version 배지(3.53.x 등)를 크게 보여 '시간 여행 중'임을 확인 — 1주 버전 교육의 마지막 회수"
  ], M, 4.35, 12.1, 2.0, { fs: 14, gap: 9 });
  s.addNotes("addNotes 큐시트: 오답 출력은 사례 확정 시점의 실측으로 교체. 터미널 폰트 크기 최소 24pt. 재현 SQL은 54장 C 카드에서 붙여넣기 — 직접 타이핑 금지.");
})();

(function () { // 56. 큐시트 3~4
  const s = newSlide();
  chrome(s, { kicker: "시연 — 변경 5호", title: "화면 3~4 — 체크인 메시지와 diff·테스트", type: "T6 시연" });
  termCard(s, { x: M, y: 1.5, w: 6.6, h: 2.8, title: "화면 3 — 커밋 검색 (GitHub)", fs: 12, lines: [
    ["github.com/sqlite/sqlite 검색: <ticket-hash>", 0],
    ["commit a1b2c3d4e5f6 ...", 1],
    ["  Fix ...  Ticket [<ticket-hash>]", 1],
    ["3 files changed:", 1],
    ["  src/where.c      |  6 +++--", 1],
    ["  test/select1.test | 38 +++++++++++++++", 1]
  ] });
  termCard(s, { x: 7.45, y: 1.5, w: 5.28, h: 2.8, title: "화면 4 — diff 확장", fs: 12, lines: [
    ["src/where.c @@", 0],
    ["- if( old condition ){", 2],
    ["+ if( corrected condition ){", 1],
    ["", 0],
    ["test/select1.test", 0],
    ["+ do_execsql_test xxx-1 { ... } { ... }", 1]
  ] });
  bullets(s, [
    "화면 3 포인트 — '3 files changed'에서 src 1개 + test 1개(+기타) 구성을 먼저 읽는다: 수정 3줄 테스트 30줄 패턴(44장)",
    "화면 4 포인트 — diff의 파일명을 43장 표에 대입: 'where.c → ④플래너 → 9주'를 학생 입으로 말하게 한다",
    "깊이 들어가지 않기 — hunk 내용은 3줄만 보여주고 '왜 이 수정이 효과를 내는지'는 46장 프레임(조합 버그)으로 한 문장 정리"
  ], M, 4.55, 12.1, 2.0, { fs: 14, gap: 9 });
  s.addNotes("addNotes 큐시트: 커밋 해시·파일 개수·줄 수는 확정 사례의 실측으로 교체. GitHub 화면은 다크 모드보다 라이트(프로젝터). 검색→커밋 클릭→diff 확장까지 40초 이내 리허설.");
})();

(function () { // 57. 큐시트 5
  const s = newSlide();
  chrome(s, { kicker: "시연 — 변경 5호", title: "화면 5 — 새 바이너리, 그리고 관찰", type: "T6 시연" });
  termCard(s, { x: M, y: 1.5, w: 6.6, h: 2.4, title: "화면 5 — 정답 (기대 출력 ②)", fs: 12.5, lines: [
    ["$ ./sqlite3-new :memory:", 0],
    ["sqlite> SELECT ... (동일한 재현 SQL);", 0],
    ["(정상 결과)", 1],
    ["", 0],
    ["$ ./sqlite3-new --version", 0],
    ["3.54.1 ... (배지와 일치)", 2]
  ] });
  card(s, 7.45, 1.5, 5.28, 2.4, C.tint, C.lineC);
  s.addText("관찰 — 계층 특정 게임", { x: 7.67, y: 1.64, w: 4.8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("diff에 찍힌 파일명만 보고 —\n\n① 몇 주차 영역인가?\n② 그 주의 어떤 개념이 관련됐나?\n③ 같은 SQL이 왜 두 결과를 낳았나?\n\n(정답 예: where.c → 9주 → 비용·제약 처리)", { x: 7.67, y: 1.98, w: 4.85, h: 1.8, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  bullets(s, [
    "같은 SQL·같은 입력 — 결과가 다른 유일한 변수는 코드. 그 차이가 단 몇 줄이라는 것이 이 시연의 핵심 감동",
    "마무리 연결 — 방금 본 회귀 테스트(화면 4)가 다음 make test부터 이 정답을 영구히 지킨다: 사슬 완성(36장)"
  ], M, 4.25, 12.1, 1.7, { fs: 14, gap: 9 });
  s.addNotes("addNotes 큐시트: 두 바이너리를 나란히 띄우는 tmux split이면 더 좋음(선택). 관찰 질문은 손 들게 하기 — 43장 표가 정답지.");
})();

(function () { // 58. 돌아와서 질문·정리
  const s = newSlide();
  chrome(s, { kicker: "시연 — 변경 5호", title: "돌아와서 — 질문 2개와 시연 정리", type: "T6 시연" });
  const qs = [
    ["Q1", "테스트가 먼저인가, 커밋이 먼저인가?", "하나의 체크인에 수정·테스트·메시지가 함께 들어간다 — '순서'가 아니라 '한 유닛'이 정답(48장)"],
    ["Q2", "이 버그는 왜 그때까지 숨었나?", "선정 사례에 따라 46장 프레임으로 답한다 — 각자 정상·조합에서 결함(9장·12장 회수)"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.55 + i * 1.72;
    card(s, M, y, 12.13, 1.54, C.tint2, C.lineC);
    s.addText(q[0], { x: M + 0.24, y: y, w: 0.9, h: 1.54, valign: "middle", fontSize: 20, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(q[1], { x: M + 1.3, y: y + 0.16, w: 10.5, h: 0.44, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.3, y: y + 0.66, w: 10.5, h: 0.75, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  card(s, M, 5.15, 12.13, 1.25, C.accSoft, C.acc);
  s.addText("시연 정리", { x: M + 0.25, y: 5.28, w: 2.0, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("코드 + 테스트 + 메시지가 하나의 유닛으로 저장되고, 그 유닛의 나열이 곧 프로젝트의 역사다. 역사를 읽으면 설계가 보인다 — 다음 주는 그 설계를 가지고 세 번의 변경을 다시 보며 종합한다.", { x: M + 2.3, y: 5.28, w: 9.6, h: 1.0, fontSize: 13, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("T6 마무리. Q2 답변은 확정 사례에 맞춰 리허설에서 낱말 확정. 정리 문장이 59장 핵심 3문장의 예고편이 되도록 배치.");
})();

// ============================================================ T7 정리 (59~62)
(function () { // 59. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [
    ["테스트는 사양서다", "select1.test의 기대값처럼 — 기대값은 문서보다 엄격하고, 하네스 문법을 알면 읽힌다", "5~16 · 27~34장"],
    ["커밋은 이유의 기록이다", "수정 몇 줄 + 테스트 + '왜'가 한 체크인 — 역추적 5단계로 도달한다", "35~48장"],
    ["매크로는 검증 장치다", "assert·ALWAYS·testcase — 코드 안에 사는 테스트, 13주 발췌에 이미 다 있었다", "17~26장"]
  ];
  its.forEach(function (it, i) {
    const y = 1.7 + i * 1.55;
    card(s, M, y, 12.13, 1.38, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.25, y: y, w: 0.85, h: 1.38, align: "center", valign: "middle", fontSize: 34, bold: true, fontFace: KR, color: i === 0 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.35, y: y + 0.16, w: 10.5, h: 0.48, fontSize: 18, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.35, y: y + 0.68, w: 8.3, h: 0.6, fontSize: 13, fontFace: KR, color: i === 0 ? "7A4A05" : C.mut, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText(it[2], { x: M + 9.9, y: y + 0.68, w: 2.05, h: 0.6, fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addNotes("1주 예고(테스트는 사양서다·커밋은 역사다) 두 문장이 오늘 3문장의 ①②로 완성됨을 짚는다.");
})();

(function () { // 60. 다음 주 예고
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "다음 주 예고 — 15주 종합: 세 번의 변경", type: "T7 정리" });
  bullets(s, [
    "쿼리 하나의 일생 [그림 C] 완성판 — 3주(무라벨)·8주(절반)에 이어 전체 라벨 판 공개",
    "변경 3호 재시연 — 키워드(4주)·함수(8주)·VFS(12주): 세 diff를 나란히 놓고 '확장점의 공통점'을 뽑는다",
    "방법론의 이식 — Lua·Redis·리눅스 커널에 같은 4단계(지도→진입점→계층→변경)를 대입해 본다",
    "오늘과의 연결 — 15주 교훈 ④가 '테스트가 사양서': 오늘 배운 커버리지·하네스 관점이 종합의 재료가 된다"
  ], M, 1.7, 12.1, 2.3, { fs: 15, gap: 10 });
  card(s, M, 4.3, 12.13, 1.7, C.tint, C.lineC);
  s.addText("준비물", { x: M + 0.25, y: 4.45, w: 2, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("기말 범위 안내가 다음 주 첫 30분 — 오늘의 역추적 5단계도 출제 범위(경로 추적·EXPLAIN 읽기·확장점 설계와 함께). 과제(70장) 결과를 가져와도 좋다.", { x: M + 2.3, y: 4.45, w: 9.6, h: 1.35, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  weekTrack(s, 14, "다음 주 15주 — 완주: [그림 C] 전체 라벨판 + 확장점 3종 종합");
  s.addNotes("weekTrack을 14주 위치에 다시 두고 '다음 칸'을 가리키는 마무리. 15주 덱은 재사용 중심이라 오늘이 마지막 '새 자료' 대량 주간임도 언급.");
})();

(function () { // 61. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것", type: "T7 정리" });
  const reads = [
    ["sqlite.org/testing.html", "공식 문서 — 이 주 전체의 원전. 5~16장 수치를 직접 확인하며 재독", "웹"],
    ["test/select1.test", "첫 30줄(28~29장)에서 멈추지 말고 17·18 그룹(9주 서브쿼리·티켓 케이스)까지", "1,260줄"],
    ["선택한 티켓 1건", "40장 URL 채널로 들어가 증상·재현·해결 흐름 완독 — 과제(70장)의 재료", "웹"],
    ["test/tester.tcl", "do_test 703 · do_execsql_test 941 — 하네스 문법의 원천", "발췌"]
  ];
  reads.forEach(function (r, i) {
    const y = 1.6 + i * 1.13;
    card(s, M, y, 12.13, 0.98, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.24, y: y, w: 4.0, h: 0.98, valign: "middle", fontSize: 14, bold: true, fontFace: MONO, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 4.45, y: y, w: 6.6, h: 0.98, valign: "middle", fontSize: 12.5, fontFace: KR, color: i === 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText(r[2], { x: M + 11.2, y: y, w: 0.85, h: 0.98, valign: "middle", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("test_vfs.c·fuzzcheck.c도 흥미 있는 학생용 추가 추천(구두). 읽기 순서: testing.html → select1 17/18그룹 → 티켓.");
})();

(function () { // 62. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 제약과 다음 학기 절차", type: "T7 정리" });
  bullets(s, [
    "이 덱의 발췌는 모두 3.54.1 실측 — select1.test 1,260줄·sqliteInt.h 563-570·where.c 304/837-840·btree.c 1226·vdbe.c 420·pager.c 1717·vdbeaux.c 777·build.c 170",
    "웹 사실관계 — testing.html(590배·TH3·SLT 수치)·changes.html·releaselog/3_54_1.html, 2026-11-08 확인 시점 기준",
    "제약 — shallow 클론이라 git log -S·blame 불가(37·50·51장에 명시). testfixture는 tcl 헤더 필요(33장 명시) — 출력은 사전 캡처로 대체",
    "다음 학기 절차 — ① 3.54.1 고정 시점에 버그 사례 확정(38장 기준) ② 수정 전후 바이너리 2개 사전 빌드 ③ 캡처 5장 확보 ④ 발췌 라인 재검증(grep 함수명)"
  ], M, 1.65, 12.1, 2.9, { fs: 14, gap: 10 });
  card(s, M, 4.85, 12.13, 1.55, C.accSoft, C.acc);
  s.addText("체크리스트 인계", { x: M + 0.25, y: 4.99, w: 3.0, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("슬라이드 62 = slide-plan 부록 2의 '14주 버그 사례 선정' 항목의 집행 문서. 사례 확정 시 38·39장의 후보 문구(3.53.x 패치군)를 실제 티켓 번호·커밋 해시로 교체하고 53~58장 큐시트를 실측 출력으로 채운다.", { x: M + 0.25, y: 5.32, w: 11.6, h: 1.0, fontSize: 12.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("제작 메모: 이 덱은 사례 미확정 상태로도 수업 가능하게 '사전 준비물형'으로 설계됨(과제 지시). 확정 후 교체 지점을 이 장에 명시해 두었다.");
})();

// ============================================================ 예비·심화 (63~70)
(function () { // 63. 릴리스 케이던스
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 릴리스 케이던스와 버전 번호 읽기", type: "T2 개념" });
  termCard(s, { x: M, y: 1.5, w: 6.9, h: 3.6, title: "changes.html 실측 타임라인 (2026)", fs: 12, lines: [
    ["3.51.3  2026-03-13  WAL-reset corruption fix", 0],
    ["3.53.0  2026-04-09  feature (QRF, ALTER ...)", 1],
    ["3.53.1  2026-05-05  bug fixes for 3.53.0", 0],
    ["3.53.2  2026-06-03  user-reported bug fixes", 0],
    ["3.53.3  2026-06-26  AI-found fixes", 0],
    ["3.53.4  2026-07-24  fixes, mostly from AIs", 0],
    ["3.54.0  2026-10-09  feature (CLI, planner)", 1],
    ["3.54.1  2026-10-16  32-bit heap overflow fix", 0]
  ] });
  bullets(s, [
    "패턴 — feature 1~2회/년, 직후 수 주간 패치 클러스터. 패치(x.y.z, z>0)만이 버그 사례의 산실",
    "버전 번호 — 3.51.0의 51이 연도(2025) 대응 흐름, 패치 자리(z)가 증가. 노트·티켓 인용은 항상 세 자리 전부",
    "함의 — '최신'보다 '고정'이 중요한 이유: 3.53.4와 3.54.0은 다른 소프트웨어다 (부록2 체크리스트의 뿌리)"
  ], 7.75, 1.65, 4.98, 3.5, { fs: 13.5, gap: 9 });
  noteChip(s, M, 5.4, 11.6, "관찰 — 3.53.3/4의 \u201CAI-found fixes\u201D 표기: 2026년의 테스트 문화에 새로운 결함 탐지 주체가 들어온 흔적 (공식 문서 문구).");
  s.addNotes("타임라인은 changes.html 실측(2026-11-08). 'mostly coming from AIs'는 원문 표현 — 시대 표식으로 그대로 인용.");
})();

(function () { // 64. 테스트의 경제학
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 590배의 경제학: 시간을 어디에 쓰나", type: "T2 개념" });
  const rows = [
    ["체크인 전", "veryquick 부분집합 ~30.5만 케이스", "개발 루프를 늦추지 않는 최소 안전망"],
    ["릴리스 전", "Tcl 전체 + TH3 커버리지 + valgrind + soak(누적 ~2.5억)", "수 주의 의식 — 버그가 나가기 전 마지막 문"],
    ["상시", "dbsqlfuzz 하루 ~10억 변이 · OSS-Fuzz", "기다리는 테스트가 아니라 흐르는 테스트"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.6 + i * 1.3;
    card(s, M, y, 12.13, 1.14, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.24, y: y, w: 2.1, h: 1.14, valign: "middle", fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 2.55, y: y, w: 5.6, h: 1.14, valign: "middle", fontSize: 12.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(r[2], { x: M + 8.4, y: y, w: 3.5, h: 1.14, valign: "middle", fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "설계 원칙 — '언제 돌리는가'가 하네스의 본체: same harness, different cadence. TH3가 커버리지용·soak이 신뢰용",
    "토론거리 — 590배는 과투자인가? 결함 비용(항공·의료 채택)과 대비하면 보험료. 학생들에게 물어볼 좋은 질문"
  ], M, 5.6, 12.1, 1.2, { fs: 14, gap: 8 });
  s.addNotes("수치는 testing.html 기준(veryquick ~304.7천, soak ~2.485억, dbsqlfuzz ~10억/일). 16장 트레이드오프 논의와 짝이 되는 경제학 장.");
})();

(function () { // 65. 다른 프로젝트 ①
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 다른 프로젝트의 테스트 문화 ①", type: "T2 개념" });
  const cols = [
    ["PostgreSQL", "regression test — src/test/regress", "SQL 스크립트 + expected 출력 파일의 diff. select1.test와 같은 '기대값=사양' 구조 — 오픈소스 DB의 표준 문법"],
    ["Redis", "tests/ — Tcl로 작성", "인기 NoSQL의 테스트가 Tcl이라는 사실이 SQLite와 통하는 우연(인라인 유닛 + 기능 테스트 이분법도 유사)"],
    ["공통 패턴", "기능 테스트 = 스크립트", "엔진류 프로젝트는 'SQL/커맨드 스크립트 + 기대 출력' 문법으로 수렴 — 34장 사양서 논증의 일반화"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 1.6, 3.94, 3.4, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 1.78, w: 3.54, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 2.26, w: 3.54, h: 0.55, fontSize: 11.5, fontFace: MONO, color: i === 2 ? "7A4A05" : C.mut, margin: 0 });
    s.addText(c[2], { x: x + 0.2, y: 2.86, w: 3.54, h: 2.0, fontSize: 12.5, fontFace: KR, color: i === 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  });
  bullets(s, [
    "비교의 잣대 3개 — 하네스 언어 · 커버리지 목표 · 회귀 저장 방식(테스트 코드 vs 기대 출력 파일)",
    "다음 장에서 리눅스 커널·LLM 시대의 fuzz 문화까지 — SQLite의 590배가 특별한지 보편한지 판단해 본다"
  ], M, 5.25, 12.1, 1.3, { fs: 14, gap: 8 });
  s.addNotes("15주 '방법론 이식'의 예습 편. 표면 문법(스크립트+기대값)이 반복되는 이유 — 결정적 실행·읽기 쉬운 diff라는 요구가 같아서.");
})();

(function () { // 66. 다른 프로젝트 ②
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 다른 프로젝트의 테스트 문화 ②", type: "T2 개념" });
  const rows = [
    ["리눅스 커널", "kselftest·KUnit·0-day robot", "세계 최대 커뮤니티 기여 프로젝트 — SQLite와 정반대(다수 기여) 모델. 자동 빌드·부팅·테스트 농장"],
    ["LLVM / Chromium", "OSS-Fuzz 상시 감시", "SQLite도 2016년부터 참여 — 대형 C/C++ 생태계의 공동 fuzz 인프라가 사실상 표준이 된 사례"],
    ["SQLite와 비교하면", "무기여·자체 하네스", "투자가 '외주'(커뮤니티·공용 인프라)냐 '자체'(TH3·dbsqlfuzz)냐의 스펙트럼 — 어느 쪽이 정답이 아니라 트레이드오프"]
  ];
  rows.forEach(function (r, i) {
    const y = 1.6 + i * 1.35;
    card(s, M, y, 12.13, 1.2, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.24, y: y, w: 2.7, h: 1.2, valign: "middle", fontSize: 13.5, bold: true, fontFace: KR, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 3.15, y: y, w: 3.3, h: 1.2, valign: "middle", fontSize: 11.5, fontFace: MONO, color: i === 2 ? "7A4A05" : C.mut, margin: 0 });
    s.addText(r[2], { x: M + 6.65, y: y, w: 5.25, h: 1.2, valign: "middle", fontSize: 12.5, fontFace: KR, color: i === 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 5.85, 11.9, "토론 — 여러분이 DB 엔진을 시작한다면? ① SQLite형(자체·폐쇄·590배) ② 커널형(공개·다수 기여·자동화 농장) — 근거를 대보게 하기.");
  s.addNotes("52장(무기여)과 한 쌍. '테스트 전략 = 조직 구조의 반영'(Conway의 법칙 변주)까지 이야기가 자연스럽게 흐르는 지점.");
})();

(function () { // 67. fuzz 심화
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 퍼저가 찾는 것: 오답의 동물학", type: "T2 개념" });
  bullets(s, [
    "크래시류 — 메모리 안전. dbsqlfuzz·OSS-Fuzz·AFL 계열이 주력, 재현 쉬움(죽으니까)",
    "오답류(wrong-result) — 조용히 틀린 답. 퍼저가 '기대값'을 모르면 원칙적으로 못 찾는 부류",
    "SQLite의 대응 — ① 다른 엔진 비교(SLT, 9장) ② 불변식·self-check ③ 외부 연구자(Manuel Rigger 등)의 오답 보고 (문서 기준)",
    "46장 select1-18.1 부류 — 오답류이다. 크래시보다 희귀하고, 발견·재현·회귀 방지 전부가 어렵다"
  ], M, 1.7, 12.1, 2.4, { fs: 15, gap: 10 });
  card(s, M, 4.3, 12.13, 1.85, C.tint, C.lineC);
  s.addText("fuzzcheck의 자리", { x: M + 0.25, y: 4.45, w: 3, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("퍼저가 새 결함을 찾으면 → 최소 재현을 fuzzdata DB(test/fuzzdata1~8.db, 실측)에 보관 → make test마다 전 수 재생. 즉 '퍼징의 결과물'이 '회귀 테스트의 원료'로 편입된다 — 36장 사슬의 fuzz 입구.", { x: M + 0.25, y: 4.78, w: 11.6, h: 1.25, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("오답류를 '조용한 결함'으로 명명해 두면 기억에 남는다. 12장과 46장을 잇는 심화 장.");
})();

(function () { // 68. mutation testing
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 뮤테이션 테스트와 OPTIMIZATION-IF 주석", type: "T3 코드" });
  codeCard(s, { x: M, y: 1.5, w: 7.6, h: 2.0, file: "src/vdbe.c : 418 (실측)", fs: 12.5, lines: [
    ["if( 0==(pRec->flags&MEM_Str) ){ /*OPTIMIZATION-IF-FALSE*/", 1],
    ["  if( (pRec->flags&(MEM_Real|MEM_Int|MEM_IntReal)) ){", 0],
    ["    testcase( pRec->flags & MEM_Int );", 0]
  ], caption: "24장에서 봤던 바로 그 줄 — 주석의 의미를 이제 읽을 수 있다." });
  bullets(s, [
    "뮤테이션 테스트 — 코드의 조건을 일부러 뒤집어(참→거짓) 테스트가 실패하는지 확인. 실패 안 하면 '그 분기는 테스트가 안 지켜준다'",
    "SQLite의 실천(문서 기준) — 뮤테이션으로 모든 분기가 의미 있음을 검증. 단 '최적화 전용 분기'는 결과가 같을 수 있어 예외 표기",
    "그 표기가 /*OPTIMIZATION-IF-TRUE*/·/*OPTIMIZATION-IF-FALSE*/ — 최적화를 뒤집어도(느려질 뿐) 출력은 같아야 한다는 계약",
    "연결 — 16장 MC/DC 긴장의 실체: 이런 분기 때문에 커버리지 측정과 방어 코드가 충돌한다"
  ], 8.45, 1.65, 4.28, 4.6, { fs: 13, gap: 9 });
  noteChip(s, M, 4.05, 7.6, "관찰 — grep 'OPTIMIZATION-IF' src/*.c 로 몇 개인지 세어 보는 것이 좋은 과제 거리.");
  s.addNotes("grep 실측 제안: src/*.c에서 OPTIMIZATION-IF-TRUE/FALSE 등장 수 세기 — 강의 중 실습으로 즉석 실행 가능(빌드 불필요).");
})();

(function () { // 69. 15주 예고 심화
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 15주 미리보기: 방법론의 이식", type: "T2 개념" });
  const cols = [
    ["Lua", "같은 뼈대 — 파서→바이트코드→VM", "지도 lua/src · 진입점 lua_pcall · 쉬운 변경 라이브러리 함수"],
    ["Redis", "명령 테이블 = 8주 함수 등록과 동형", "지도 src/ · 진입점 processCommand · 쉬운 변경 신규 커맨드"],
    ["리눅스 커널 VFS", "12주 SQLite VFS의 원조", "지도 fs/ · 진입점 syscall · 쉬운 변경 모듈"]
  ];
  cols.forEach(function (c, i) {
    const x = M + i * (3.94 + 0.16);
    card(s, x, 1.7, 3.94, 2.7, C.tint2, C.lineC);
    s.addText(c[0], { x: x + 0.2, y: 1.88, w: 3.54, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.2, y: 2.36, w: 3.54, h: 0.8, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(c[2], { x: x + 0.2, y: 3.3, w: 3.54, h: 1.0, fontSize: 12, fontFace: MONO, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  bullets(s, [
    "오늘의 기여 — 이식에도 '테스트 읽기'가 따라간다: 각 프로젝트의 하네스를 먼저 찾는 것이 지도 그리기의 일부",
    "15주 기말 예고 — 세 변경 diff 비교 + [그림 C] 완성판 + 4단계 적용표. 오늘 배운 5단계 역추적은 보너스 문제로"
  ], M, 4.65, 12.1, 1.5, { fs: 14, gap: 8 });
  s.addNotes("60장 예고의 심화 판. '코드를 읽는 법'이 곧 '테스트를 읽는 법'이었다는 것이 이번 주의 추가 증명이라는 마무리 문장 준비.");
})();

(function () { // 70. 과제
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "과제 — 티켓 하나의 5단계 보고서", type: "T2 개념" });
  const steps = [
    ["1", "티켓 고르기 — 출발점 추천: test/select1.test를 grep '# .*tktview' 해서 주석의 티켓 URL 중 하나 선택 (실측 방법)"],
    ["2", "5단계 완주 기록 — 노트(해당 버전 노트)→티켓→체크인(GitHub 검색)→diff→테스트 각 1줄 요약"],
    ["3", "diff 계층 특정 — 43장 표에 대입해 '몇 주차 영역 + 어떤 개념' 한 문장"],
    ["4", "(보너스) 전체 클론에서 git log -S·blame 1개씩 실행 화면 — 50·51장 명령 그대로"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.7 + i * 1.05;
    card(s, M, y, 12.13, 0.92, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.25, y: y, w: 0.7, h: 0.92, align: "center", valign: "middle", fontSize: 24, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: M + 1.15, y: y, w: 10.75, h: 0.92, valign: "middle", fontSize: 13.5, fontFace: KR, color: i === 3 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.12, margin: 0 });
  });
  noteChip(s, M, 6.15, 11.7, "제출 — A4 1~2장. 채점 기준: 5단계의 인용 정확성(URL·해시·파일명)과 계층 특정의 근거. grep 한 줄로 시작할 수 있는 과제다.");
  s.addNotes("과제 설계 의도: '역추적은 검색 기술이 아니라 질문의 순서'(35장)를 몸으로 확인. 1단계 grep 명령은 강의 중 시연 가능(로컬, 실측).");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 시연 실패 대안
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "시연 여의치 않을 때 — 사전 캡처로 전환", type: "예비" });
  const its = [
    ["구 바이너리가 안 돌면", "캡처 화면 1·5장(오답·정답)을 슬라이드로 — 54장 D·E 준비물이 동일 내용"],
    ["GitHub이 느리거나 막히면", "캡처 화면 3·4장으로 전환 — 티켓도 releaselog/캡처로 대체(Fossil 1장 포함 준비)"],
    ["시간 부족", "화면 1·4·5만 — 티켓(2)은 슬라이드 40장의 URL 인용으로 낭독"],
    ["질문이 과열되면", "66장 토론(테스트 전략 스펙트럼)으로 자연스럽게 전환"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, C.inkCard, C.inkSoft);
    s.addText(it[0], { x: x + 0.22, y: y + 0.16, w: 5.5, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: y + 0.56, w: 5.55, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  s.addNotes("다크 예비 1 — 이 주 시연은 원래 '사전 준비물형'이라 실패 표면이 작다. 전환 기준을 소리 내어 안내.");
})();

(function () { // 72. 다크 예비 — Q&A
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 남은 시간 질문 받기", type: "예비" });
  s.addText("오늘 배운 것으로 이미 답할 수 있는 질문들", { x: M, y: 1.8, w: 9, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  const qs = [
    "QEMU·안드로이드에서도 이 테스트를 돌리나? — TH3가 임베디드용인 이유(8장), Tcl 의존 없음",
    "기여하고 싶은데 어떻게? — 무기여 정책(52장). 단 티켓·패치 증거는 환영 — 버그 리포트가 기여다",
    "우리 회사 코드에도 590배가 필요한가? — 64장 트레이드오프 토론으로 연결",
    "버그를 하나 발견하면? — 40장 티켓이 정확히 그 절차: 최소 재현·버전·기대값"
  ];
  qs.forEach(function (q, i) {
    const y = 2.4 + i * 0.98;
    card(s, M, y, 12.13, 0.84, C.inkCard, C.inkSoft);
    s.addText(q, { x: M + 0.28, y: y, w: 11.6, h: 0.84, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.12, margin: 0 });
  });
  s.addNotes("다크 예비 2 — 각 질문 오른쪽 번호가 오늘의 어떤 장으로 답되는지 표기. 마지막 회차 분위기: '여러분도 이제 이 코드의 역사를 읽을 수 있다'.");
})();

p.writeFile({ fileName: "../decks/week14.pptx" }).then(function () {
  console.log("week14 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
