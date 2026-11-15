// week10 deck — SQLite 소스 분석 강의 10주차 (72장)
// 10주 — B-Tree와 파일 포맷 (계층 ⑥)
// 발췌: SQLite 3.54.1 src/btree.c · src/btreeInt.h (grep 존재 확인 완료)
// hexdump 실측: /tmp/w10.db (페이지 4096, 2페이지, t 루트=2)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "10주 — B-Tree와 파일 포맷";

const lib = makeLib(p, { week: 10, foot: "SQLite 소스 분석 · 10주 — B-Tree와 파일 포맷", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh, bu = lib.bu;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;

// 실측 hexdump 라인 (/tmp/w10.db — 이 파일 그대로)
const HX = {
  h00: "00000000  53 51 4c 69 74 65 20 66  6f 72 6d 61 74 20 33 00  |SQLite format 3.|",
  h10: "00000010  10 00 01 01 00 40 20 20  00 00 00 02 00 00 00 02  |.....@  ........|",
  h20: "00000020  00 00 00 00 00 00 00 00  00 00 00 01 00 00 00 04  |................|",
  h30: "00000030  00 00 00 00 00 00 00 00  00 00 00 01 00 00 00 00  |................|",
  h50: "00000050  00 00 00 00 00 00 00 00  00 00 00 00 00 00 00 02  |................|",
  h60: "00000060  00 2e 99 b1 0d 00 00 00  01 0f c3 00 0f c3 00 00  |................|",
  fc0: "00000fc0  00 00 00 3b 01 06 17 0f  0f 01 67 74 61 62 6c 65  |...;......gtable|",
  fd0: "00000fd0  74 74 02 43 52 45 41 54  45 20 54 41 42 4c 45 20  |tt.CREATE TABLE |",
  fe0: "00000fe0  74 28 61 20 49 4e 54 45  47 45 52 20 50 52 49 4d  |t(a INTEGER PRIM|",
  ff0: "00000ff0  41 52 59 20 4b 45 59 2c  20 62 20 54 45 58 54 29  |ARY KEY, b TEXT)|",
  x1000: "00001000  0d 00 00 00 02 0f ec 00  0f f6 0f ec 00 00 00 00  |................|",
  x1fe0: "00001fe0  00 00 00 00 00 00 00 00  00 00 00 00 08 02 03 00  |................|",
  x1ff0: "00001ff0  17 77 6f 72 6c 64 08 01  03 00 17 68 65 6c 6c 6f  |.world.....hello|",
  x2000: "00002000"
};

// 헥스 슬라이드용: hexdump 라인 + 밑에 주석 칩 3열
function hexSlide(s, o) {
  termCard(s, { x: M, y: o.y || 1.42, w: W - 2 * M, h: o.hh, title: o.title, fs: 12.5, lines: o.lines });
  const cw = (W - 2 * M - 0.6) / 3;
  o.notes.forEach(function (n, i) {
    const x = M + (i % 3) * (cw + 0.3), y = o.ny + Math.floor(i / 3) * 1.0;
    card(s, x, y, cw, 0.9, C.tint2, C.lineC);
    s.addText(n[0], { x: x + 0.16, y: y + 0.06, w: cw - 0.32, h: 0.28, fontSize: 13, bold: true, fontFace: MONO, color: C.acc, margin: 0 });
    s.addText(n[1], { x: x + 0.16, y: y + 0.34, w: cw - 0.32, h: 0.5, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "top", lineSpacingMultiple: 1.05, margin: 0 });
  });
}

// T5 추적 표준 레이아웃(높이 지정판) — deck-lib trace와 같은 모양, 코드 카드 h 조절 가능
// o.codeW: 우측에 사이드바 카드를 둘 때 코드 카드 폭 축소 (지정 없으면 기본 폭)
function trace2(s, o) {
  const sx = M, sw = 3.0, cw = o.codeW || (W - 2 * M - sw - 0.4), h = o.h || 4.45;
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

// 표 행 헬퍼 (slides 8, 13)
function tableRow(s, y, cells, widths, x0, hCell, hl) {
  let x = x0;
  cells.forEach(function (c, i) {
    const w = widths[i];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: hCell, rectRadius: 0.04, fill: { color: hl ? C.accSoft : (yIdx(y) ? C.tint2 : C.tint) }, line: { color: hl ? C.acc : C.lineC, width: hl ? 1 : 0.6 } });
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
  s.addText("B-Tree와\n파일 포맷", { x: M, y: 2.08, w: 9.2, h: 1.95, fontSize: 48, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("10주 — 디스크 위의 자료구조 · 계층 ⑥", { x: M, y: 4.12, w: 9.4, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/btree.c · src/btreeInt.h · 파일 포맷 명세(fileformat2)    |    시연: hexdump 해부", { x: M, y: 5.70, w: 11.6, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("10", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("10주차 — 계층 ⑥ B-Tree. 9주까지 위에서, 이제 아래에서 둘째 계층. btreeInt.h 머리 주석이 교재라는 점을 첫 장에서 예고.");
})();

(function () { // 2. 그림 A
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 10주", type: "T1 로드맵" });
  diagramA(s, 10);
  noteChip(s, M, 6.42, 9.6, "P3 둘째 계층 — 9주 플래너가 계산한 비용의 실체. 다음은 ⑦ Pager(11주), ⑧ VFS(12주).");
  s.addNotes("9주에서 방향이 바뀌었다는 점 재확인. 10주 상자만 진하게. ⑥은 7주 VDBE가 커서로 매일 호출하던 계층.");
})();

(function () { // 3. 그림 B
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "계층 ⑥ B-Tree — 비용의 실체가 사는 곳", type: "T1 로드맵" });
  diagramB(s, [5], "⑥ btree.c btreeInt.h — 9주 플래너가 셀 수·페이지 수로 추정하던 바로 그 구조. 위(⑤ VDBE)는 커서로, 아래(⑦ Pager)는 페이지 번호로 대화.");
  s.addNotes("⑤가 부르고 ⑦에게 바이트를 요청하는 샌드위치 계층. 함수명·파일명은 3.54.1 기준 각주 확인.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 오늘 그 함수 안으로", type: "T1 로드맵" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 1.75, file: "src/vdbe.c : OP_SeekRowid (7주 발췌)", fs: 12.5,
    lines: [
      ["    rc = sqlite3BtreeTableMoveto(pC->uc.pCursor, (u64)iKey, 0, &res);", 1],
      ["    pC->movetoTarget = iKey;  /* Used by OP_Delete */", 0]
    ],
    caption: "7주 OP_SeekRowid가 부르던 한 줄 — 오늘 이 함수 하나를 끝까지 따라간다."
  });
  card(s, 8.5, 1.5, 4.23, 1.75, C.tint, C.lineC);
  s.addText("9주 회수", { x: 8.72, y: 1.62, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("whereShortCut의 rowid 직행 —\n물리적으로는 페이지 2한 번이면 충분했다", { x: 8.72, y: 1.94, w: 3.85, h: 1.2, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  bullets(s, [
    "7주: OP_SeekRowid → sqlite3BtreeTableMoveto() — 이름만 알고 지나갔다",
    "9주: 플래너는 B-Tree의 셀 수로 비용을 계산했다 — 셀이 무엇인지는 오늘 처음",
    "오늘의 목표 3가지: 파일·페이지 구조 읽기 / 읽기·쓰기 경로 추적 / hexdump 실측 대조"
  ], M, 3.8, 12.1, 2.2, { fs: 14.5, gap: 9 });
  weekTrack(s, 10, "10주차 — P3 아래에서 위로(9~12주), 계층 ⑥ B-Tree");
  s.addNotes("지난 2주가 이 덱의 입구: 7주가 부른 함수, 9주가 센 비용의 실체. 커서가 열고 닫는 것의 정체를 오늘 연다.");
})();

// ============================================================ 포맷 기초 (5~15)
(function () { // 5. 대형 그림 ① 파일 전체 단면도
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "파일 전체 단면도 — 페이지의 배열", type: "T4 구조" });
  const x0 = 1.55, pw = 7.5;
  function pageBox(y, h, title, sub, fills) {
    card(s, x0, y, pw, h, C.tint2, C.lineC);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0, y: y, w: pw, h: 0.36, rectRadius: 0.04, fill: { color: C.pri } });
    s.addText(title, { x: x0 + 0.15, y: y, w: pw - 0.3, h: 0.36, fontSize: 12.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
    if (sub) s.addText(sub, { x: x0 + 0.18, y: y + 0.44, w: pw - 0.36, h: 0.32, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
    return y + h;
  }
  pageBox(1.48, 0.86, "파일 헤더 100바이트 — 페이지 1의 앞부분(0x00~0x63)", "\"SQLite format 3\\0\" · 페이지 크기 4096 · 변경 카운터 · 프리리스트 포인터");
  pageBox(2.46, 1.16, "페이지 1 (0x0000~0x0FFF) — sqlite_schema 루트 · 테이블 리프 0x0D", "셀: CREATE TABLE 문이 그대로 행으로 저장 (6주 스키마 로드의 원본)");
  pageBox(3.74, 1.16, "페이지 2 (0x1000~0x1FFF) — 예시 테이블 t의 루트 · 테이블 리프 0x0D", "셀: (1,'hello'), (2,'world') — 오늘 hexdump의 주인공");
  pageBox(5.02, 0.92, "페이지 3 … — 다른 테이블·인덱스 루트, 오버플로, 프리리스트", "w10.db는 여기까지 없음: 파일 8,192바이트 = 4,096 × 2페이지 (실측)");
  [1.48, 2.46, 3.74, 5.02].forEach(function (y, i) {
    s.addText(["0x0000", "0x0000", "0x1000", "0x2000"][i], { x: 0.52, y: y + 0.06, w: 1.0, h: 0.3, align: "right", fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addShape(p.shapes.LINE, { x: 1.58, y: y + 0.12, w: 0, h: 0.16, line: { color: C.mut, width: 1.2 } });
  });
  s.addText("파일 오프셋", { x: 0.42, y: 6.06, w: 1.2, h: 0.3, align: "center", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
  card(s, 9.35, 1.48, 3.38, 4.46, C.tint, C.lineC);
  s.addText("실측 사실 (w10.db)", { x: 9.58, y: 1.66, w: 3.0, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "파일 = 고정 크기 페이지의 단순 배열",
    "페이지 크기 4,096B (헤더 16~17 = 10 00)",
    "테이블 하나 = B-Tree 하나 = 루트 페이지 번호가 신분",
    "모든 정수는 빅엔디안",
    "첫 페이지는 항상 sqlite_schema의 루트"
  ], 9.58, 2.04, 2.98, 3.8, { fs: 12.5, gap: 7 });
  s.addNotes("11주 재사용 자산 ①. 헤더가 '페이지 1의 일부'라는 점이 첫 함정 — 페이지 1의 페이지 헤더는 0x64부터.");
})();

(function () { // 6. 헤더 100바이트 (실측)
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "헤더 100바이트 — 실측 바이트로 읽기", type: "T3 코드" });
  hexSlide(s, {
    title: "hexdump -C /tmp/w10.db  (0x00~0x5F + 경계)", hh: 2.5, ny: 4.0,
    lines: [
      [HX.h00, 1], [HX.h10, 1], [HX.h20, 0], [HX.h30, 0], ["...", 2], [HX.h50, 0], [HX.h60, 2]
    ],
    notes: [
      ["0x00 (16B)", "매직 문자열 \"SQLite format 3\\0\" — 파일 시그니처"],
      ["0x10~11", "10 00 = 4,096 — 페이지 크기 (2의 거듭제곱, 1이면 65,536)"],
      ["0x18~1B", "00 00 00 02 — 파일 변경 카운터 (쓸 때마다 증가)"],
      ["0x1C~1F", "00 00 00 02 — 데이터베이스 페이지 수 = 2"],
      ["0x20~27", "프리리스트 첫 페이지(0) + 개수(0) — 현재 비어 있음"],
      ["0x28·0x2C", "스키마 쿠키 1 · 스키마 포맷 4 (0x38 = 텍스트 인코딩 1=UTF-8)"],
      ["0x5C~5F", "version-valid-for = 2 — 변경 카운터와 같아야 버전번호 신뢰"],
      ["0x60~63", "00 2e 99 b1 = 3,054,001 = 버전번호 3.54.1 — 배지와 일치!"],
      ["0x64", "0d — 페이지 1의 B-Tree 페이지 헤더 시작 (테이블 리프)"]
    ]
  });
  s.addNotes("전부 실측 값. 0x60의 3,054,001 = 3×1,000,000+54×1,000+1 — 푸터 배지 3.54.1과 대조하는 것이 클라이맥스. 필드 표는 fileformat2 문서 §1.1과 btreeInt.h FORMAT DETAILS 주석이 일치함을 보여준다.");
})();

(function () { // 7. 왜 페이지인가
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "왜 \"페이지\"인가 — 고정 크기의 세 가지 이유", type: "T2 개념" });
  const its = [
    ["I/O 단위", "디스크는 4KB 단위로 읽는 게 저렴 — 페이지 하나 = 시스템콜 하나(12주 pread)"],
    ["할당 단위", "빈 공간을 페이지 통째로 관리 — 셀 크기 고민 없이 \"페이지 있다/없다\""],
    ["락·커밋 단위", "동시성 제어와 저널·WAL의 기록 단위도 페이지 (11주)"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.5, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText("0" + (i + 1), { x: x + 0.26, y: 2.0, w: 1.4, h: 0.7, fontSize: 38, bold: true, fontFace: KR, color: i === 0 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: x + 0.26, y: 2.76, w: w - 0.52, h: 0.4, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: 3.2, w: w - 0.52, h: 1.0, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  bullets(s, [
    "크기는 512~65,536 바이트 중 2의 거듭제곱 — 기본 4,096 (w10.db 실측 4096)",
    "페이지가 크면 트리가 얕아지고(13장 이진 탐색 감소) 쓰기가 무거워진다 — 트레이드오프",
    "예약 바이트(오프셋 20, w10.db는 0)만큼 매 페이지 끝을 비운다 — 암호화 확장 등"
  ], M, 4.7, 12.1, 1.8, { fs: 14 });
  s.addNotes("할당 단위가 페이지라서 DELETE해도 파일이 줄지 않는 현상(36장)이 자연스럽게 나온다.");
})();

(function () { // 8. 페이지 4종
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "페이지 4종 — 첫 바이트가 판별자", type: "T4 구조" });
  const widths = [2.5, 2.4, 3.3, 3.6], x0 = M + 0.0;
  s.addText("첫 바이트", { x: x0, y: 1.52, w: widths[0], h: 0.32, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("종류", { x: x0 + 2.58, y: 1.52, w: widths[1], h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("비트 조합 (btreeInt.h)", { x: x0 + 5.16, y: 1.52, w: widths[2], h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("셀 내용", { x: x0 + 8.54, y: 1.52, w: widths[3], h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  tableRow(s, 1.9, [["0x0D (13)", 0, 13, 1, MONO, C.acc], ["테이블 리프", 1, 13, 1], ["INTKEY|LEAFDATA|LEAF", 0, 12, 0, MONO], ["rowid + 레코드 — 행이 여기 산다", 1, 12.5]], widths, x0, 0.56, 1);
  tableRow(s, 2.54, [["0x05 (5)", 0, 13, 0, MONO], ["테이블 내부", 1, 13, 0], ["INTKEY|LEAFDATA", 0, 12, 0, MONO], ["자식 포인터 + rowid 키", 1, 12.5]], widths, x0, 0.56, 0);
  tableRow(s, 3.18, [["0x0A (10)", 0, 13, 0, MONO], ["인덱스 리프", 1, 13, 0], ["ZERODATA|LEAF", 0, 12, 0, MONO], ["키 = 레코드 전체", 1, 12.5]], widths, x0, 0.56, 0);
  tableRow(s, 3.82, [["0x02 (2)", 0, 13, 0, MONO], ["인덱스 내부", 1, 13, 0], ["ZERODATA", 0, 12, 0, MONO], ["자식 포인터 + 키 레코드", 1, 12.5]], widths, x0, 0.56, 0);
  card(s, M, 4.72, 12.13, 1.9, C.tint, C.lineC);
  s.addText("PTF 플래그 (src/btreeInt.h)", { x: M + 0.24, y: 4.86, w: 5.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "#define PTF_INTKEY    0x01    /* 테이블: rowid 키 */", options: { breakLine: true, color: C.txt } },
    { text: "#define PTF_ZERODATA  0x02    /* 인덱스 B-Tree */", options: { breakLine: true, color: C.txt } },
    { text: "#define PTF_LEAFDATA  0x04    /* 리프에만 데이터 */", options: { breakLine: true, color: C.txt } },
    { text: "#define PTF_LEAF      0x08    /* 리프 페이지 */", options: { breakLine: true, color: C.txt } }
  ], { x: M + 0.24, y: 5.2, w: 6.4, h: 1.3, fontSize: 12.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.14, margin: 0 });
  s.addText("실측: w10.db의 페이지 1·2 첫 바이트가 모두 0x0D —\nCREATE TABLE만 있는 DB의 모든 페이지는 테이블 리프.\n다른 값이면 SQLITE_CORRUPT.", { x: 7.3, y: 5.02, w: 4.6, h: 1.4, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("0x0D = 0x01|0x04|0x08. 비트 조합이 곧 판별자. btreeInt.h 256~259행 정의 — 발췌 주석은 원문 의역 아닌 설명 추가(원문은 영어).");
})();

(function () { // 9. 대형 그림 ② 페이지 내부 구조
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "페이지 내부 구조 — 앞과 뒤에서 자라는 페이지", type: "T4 구조" });
  const x0 = 1.5, pw = 7.6, py = 1.62, ph = 4.3;
  card(s, x0, py, pw, ph, C.tint2, C.lineC);
  // 페이지 헤더
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 + 0.12, y: py + 0.12, w: 2.4, h: 0.62, rectRadius: 0.04, fill: { color: C.pri } });
  s.addText("페이지 헤더 8/12B", { x: x0 + 0.12, y: py + 0.12, w: 2.4, h: 0.38, align: "center", fontSize: 12, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("리프 8B · 내부 12B", { x: x0 + 0.12, y: py + 0.44, w: 2.4, h: 0.26, align: "center", fontSize: 10, fontFace: MONO, color: "FFF6E8", margin: 0 });
  // 셀 포인터 배열
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 + 2.64, y: py + 0.12, w: 2.2, h: 0.62, rectRadius: 0.04, fill: { color: "2E7CA6" } });
  s.addText("셀 포인터 배열", { x: x0 + 2.64, y: py + 0.12, w: 2.2, h: 0.38, align: "center", fontSize: 12, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("셀마다 2B · 키 순서 ↓", { x: x0 + 2.64, y: py + 0.44, w: 2.2, h: 0.26, align: "center", fontSize: 10, fontFace: MONO, color: "F0F6FB", margin: 0 });
  // 빈 공간
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 + 4.96, y: py + 0.12, w: 2.5, h: 0.62, rectRadius: 0.04, fill: { color: C.light }, line: { color: C.lineC, width: 0.8 } });
  s.addText("빈 공간 (unallocated)", { x: x0 + 4.96, y: py + 0.12, w: 2.5, h: 0.38, align: "center", fontSize: 11.5, bold: true, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  s.addText("가운데서 줄어듦", { x: x0 + 4.96, y: py + 0.44, w: 2.5, h: 0.26, align: "center", fontSize: 10, fontFace: KR, color: C.mut, margin: 0 });
  arrowD(s, x0 + 1.32, py + 0.86, ph - 1.1);
  s.addText("앞에서부터 자람", { x: x0 - 1.12, y: py + 2.3, w: 1.05, h: 0.9, fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x0 + 5.3, y: py + 4.28, w: 0, h: 0.26, line: { color: C.mut, width: 1.2, beginArrowType: "triangle" } });
  // 셀 본체
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x0 + 0.12, y: py + 2.6, w: pw - 0.24, h: 1.5, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 1.2 } });
  s.addText("셀 본체 (cell content area) — 뒤(페이지 끝)에서부터 앞으로 자람 ↑", { x: x0 + 0.3, y: py + 2.72, w: pw - 0.6, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText([
    { text: "0x0FEC: 08 02 03 00 17 \"world\"   ← 두 번째 삽입 (rowid 2)", options: { breakLine: true, color: C.txt } },
    { text: "0x0FF6: 08 01 03 00 17 \"hello\"   ← 첫 삽입 (rowid 1) — 더 높은 주소", options: { breakLine: true, color: C.txt } },
    { text: "빈 공간 = 콘텐츠 시작(0x0FEC) − 포인터 배열 끝(0x0C) = 4,064B", options: { breakLine: true, color: C.mut } }
  ], { x: x0 + 0.3, y: py + 3.08, w: pw - 0.6, h: 0.95, fontSize: 12.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.2, margin: 0 });
  // 우측 실측 열
  card(s, 9.4, py, 3.33, 4.3, C.tint, C.lineC);
  s.addText("페이지 2 실측 (0x1000~)", { x: 9.62, y: py + 0.14, w: 3.0, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "0x1000: 0D — 리프 테이블",
    "0x1003: 00 02 — 셀 2개",
    "0x1005: 0f ec — 콘텐츠 시작 4,076",
    "0x1008: 포인터 배열 [0FF6, 0FEC] — 키 순서",
    "내부 페이지는 헤더 12B: 끝 4B가 오른쪽 자식 포인터"
  ], 9.62, py + 0.52, 2.95, 3.6, { fs: 12, gap: 7 });
  s.addNotes("11주 재사용 자산 ②. 포인터 배열은 정렬, 본체는 임의 순서 — 두 배열이 따로 논다는 것이 오늘의 핵심 통찰. 삽입 순서대로 본체가 아래에서 위로 쌓인 것을 실측으로 보여준다.");
})();

(function () { // 10. 앞뒤로 자라는 이유
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "왜 앞뒤로 자라는가 — 삽입 비용의 최소화", type: "T2 개념" });
  bullets(s, [
    "셀 삽입 = ① 본체를 페이지 끝에 붙이고 ② 포인터 배열에 2바이트 끼워 넣는 것 — 끝났다",
    "가운데 빈 공간이 양쪽에서 갉아 먹힌다 — 기존 셀을 움직일 일이 없다",
    "본체 순서는 무작각(삽입 순서) — 탐색은 포인터 배열이 담당하므로 무관"
  ], M, 1.7, 12.1, 1.8, { fs: 15 });
  const cy = 3.9, cw = 3.9;
  [["삽입 전", ["0FF6 | 0FEC", "…빈…", "world@0FEC · hello@0FF6"], 0],
   ["insertCell(rowid 3)", ["0FF6 | 0FEC | 0FDA", "…빈(2B+10B 줄음)…", "새 셀@0FDA · memmove 2B"], 1],
   ["포인터 삽입 비용", ["memmove(pIns+2, pIns, 2*(nCell-i))", "put2byte(pIns, idx)", "본체는 뒤에 append"], 0]
  ].forEach(function (c, i) {
    const x = M + i * (cw + 0.22);
    card(s, x, cy, cw, 2.3, c[3] ? C.accSoft : C.tint2, c[3] ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.2, y: cy + 0.14, w: cw - 0.4, h: 0.34, fontSize: 14, bold: true, fontFace: KR, color: c[3] ? "7A4A05" : C.pri, margin: 0 });
    s.addText([
      { text: c[1][0], options: { breakLine: true, color: C.txt } },
      { text: c[1][1], options: { breakLine: true, color: C.mut } },
      { text: c[1][2], options: { breakLine: true, color: C.txt } }
    ], { x: x + 0.2, y: cy + 0.56, w: cw - 0.4, h: 1.6, fontSize: 12.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.3, margin: 0 });
    if (i < 2) arrowR(s, x + cw + 0.01, cy + 1.1, 0.2);
  });
  s.addNotes("insertCell(30장)의 memmove·put2byte가 이 그림의 코드 버전. 대량 INSERT가 페이지 재배치 없이 가능한 이유.");
})();

(function () { // 11. varint
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "varint — 1~9바이트 가변 정수", type: "T3 코드" });
  card(s, M, 1.52, 6.6, 2.1, C.tint, C.lineC);
  s.addText("인코딩 규칙 (fileformat2 문서)", { x: M + 0.24, y: 1.66, w: 6.1, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "각 바이트 상위 1비트 = \"뒤가 더 있다\", 하위 7비트가 본문",
    "빅엔디안 7비트 조각 — 9바째는 8비트 전부 사용(64비트 완성)",
    "64비트 2의 보수 전체 표현 — 작은 양수가 짧다 (부호 확장)"
  ], M + 0.24, 2.0, 6.1, 1.5, { fs: 12.5, gap: 6 });
  card(s, 7.4, 1.52, 5.33, 2.1, C.codeBg, "22344B");
  s.addText([
    { text: "0x01        → 1        (rowid 1)", options: { breakLine: true, color: C.codeHl } },
    { text: "0x02        → 2        (rowid 2)", options: { breakLine: true, color: C.codeHl } },
    { text: "0x08        → 8        (payload 길이)", options: { breakLine: true, color: C.codeTx } },
    { text: "0x3b        → 59       (schema 셀 payload)", options: { breakLine: true, color: C.codeTx } },
    { text: "0x82 0x00   → (2<<7)|0 = 256", options: { breakLine: true, color: C.codeTx } }
  ], { x: 7.62, y: 1.72, w: 5.0, h: 1.75, fontSize: 12.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.25, margin: 0 });
  hexSlide(s, {
    title: "실측 — 페이지 2의 셀 헤더(0x1FEC~)", y: 3.85, hh: 1.35, ny: 5.45,
    lines: [[HX.x1fe0, 0], [HX.x1ff0, 1]],
    notes: [
      ["0x1FEC: 08", "varint 8 = 페이로드 길이 8바이트"],
      ["0x1FED: 02", "varint 2 = rowid 2 (키)"],
      ["0x1FF6: 08 01", "두 번째 셀: payload 8 + rowid 1"],
      ["코드", "sqlite3GetVarint / putVarint — src/util.c"]
    ]
  });
  s.addNotes("계획서의 '2 = 0x82 0x00' 규칙: 첫 바이트 0x82의 하위 7비트가 2라는 뜻으로 풀어 설명 — 실측 rowid 2는 단일 바이트 0x02로 저장됨을 대조.");
})();

(function () { // 12. 레코드 포맷
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "레코드 포맷 — 7주 OP_Column이 디코드하던 것", type: "T4 구조" });
  const y0 = 1.75, x0 = M, boxes = [
    ["헤더 길이\nvarint", "03", 1.7, "B5873C"],
    ["serial type\n배열", "00  17", 2.4, "2E7CA6"],
    ["값 본체\n(열 순서대로)", "\"hello\"", 3.2, "3E9455"]
  ];
  let bx = x0;
  boxes.forEach(function (b, i) {
    card(s, bx, y0, b[2], 1.55, C.tint2, b[3]);
    s.addText(b[0], { x: bx + 0.12, y: y0 + 0.12, w: b[2] - 0.24, h: 0.7, align: "center", fontSize: 12, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.05, margin: 0 });
    s.addText(b[1], { x: bx + 0.08, y: y0 + 0.88, w: b[2] - 0.16, h: 0.5, align: "center", fontSize: 17, bold: true, fontFace: MONO, color: b[3], margin: 0 });
    if (i < 2) arrowR(s, bx + b[2] + 0.03, y0 + 0.75, 0.28);
    bx += b[2] + 0.34;
  });
  card(s, M, 3.6, 5.9, 1.0, C.accSoft, C.acc);
  s.addText("실측 레코드(rowid 1):  03 | 00 17 | h e l l o", { x: M + 0.2, y: 3.6, w: 5.5, h: 1.0, fontSize: 14.5, bold: true, fontFace: MONO, color: "7A4A05", valign: "middle", margin: 0 });
  bullets(s, [
    "헤더 길이 varint는 자기 자신을 포함한 크기 (여기 3바이트)",
    "serial type 배열은 열 개수만큼 — 00 = a열(NULL! 37장에서 회수), 17 = b열(TEXT 5바이트)",
    "값은 열 순서 그대로 나열 — 오프셋은 앞 serial type들의 크기 합산으로 계산",
    "OP_Column은 ① 헤더 파싱 ② 오프셋 계산 ③ 값 복사 — 7주에 미스터리였던 aRow의 정체"
  ], M, 4.85, 12.1, 1.9, { fs: 13.5, gap: 7 });
  s.addNotes("w10.db의 a열 serial type이 0(NULL)인 이유가 다음 구간(37장 INTEGER PRIMARY KEY)의 떡밥. record = sqlite3VdbeRecordUnpack이 만들던 Mem 배열의 원본.");
})();

(function () { // 13. serial type 표
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "serial type 표 — 값 하나의 형식 명세", type: "T3 코드" });
  const widths = [1.9, 1.5, 3.5, 4.9], x0 = M;
  s.addText("serial type", { x: x0, y: 1.5, w: widths[0], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("크기", { x: x0 + 1.98, y: 1.5, w: widths[1], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("의미", { x: x0 + 3.56, y: 1.5, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("실측 등장", { x: x0 + 7.14, y: 1.5, w: widths[3], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  _ri = 0;
  const rows = [
    [["0", 0, 13, 1, MONO], ["0B", 0, 12, 0, MONO], ["NULL", 1, 12.5], ["a열(IPK) — 값은 rowid에 있음", 1, 12.5], 1],
    [["1~6", 0, 13, 0, MONO], ["1·2·3·4·6·8", 0, 11.5, 0, MONO], ["부호 있는 정수 (비트 폭 순)", 1, 12.5], ["sqlite_schema rootpage = 01", 1, 12.5], 0],
    [["7", 0, 13, 0, MONO], ["8B", 0, 12, 0, MONO], ["IEEE 754 배정도 부동소수", 1, 12.5], ["—", 1, 12.5], 0],
    [["8 / 9", 0, 13, 0, MONO], ["0B", 0, 12, 0, MONO], ["상수 0 / 1 (스키마 포맷 4+)", 1, 12.5], ["—", 1, 12.5], 0],
    [["≥12 짝수", 0, 13, 0, MONO], ["(n−12)/2", 0, 12, 0, MONO], ["BLOB", 1, 12.5], ["—", 1, 12.5], 0],
    [["≥13 홀수", 0, 13, 1, MONO], ["(n−13)/2", 0, 12, 0, MONO], ["TEXT (인코딩은 헤더 0x38)", 1, 12.5], ["17(=23) → 5B \"hello\"/\"world\", 0f(=15) → 1B \"t\"", 1, 12.5], 1]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.62, r.slice(0, 4), widths, x0, 0.56, r[4]);
  });
  noteChip(s, M, 5.85, 11.4, "정수 6종 폭 + 8/9 단축형 + TEXT/BLOB 산식 — \"동적 타입 DB\"의 디스크 표현이 이 표 하나로 끝난다.");
  s.addNotes("0x17=23 계산을 자리에서 시켜 보기: (23-13)/2 = 5바이트. 0x0f=15 → 1바이트 \"t\"도 대조.");
})();

(function () { // 14. 오버플로 페이지
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "오버플로 페이지 — 큰 셀은 다음 페이지로", type: "T2 개념" });
  const y0 = 2.0;
  card(s, M, y0, 3.4, 1.5, C.accSoft, C.acc);
  s.addText("셀(페이지 안)", { x: M + 0.15, y: y0 + 0.1, w: 3.1, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("로컬 페이로드\n(maxLocal/maxLeaf 이하)", { x: M + 0.15, y: y0 + 0.48, w: 3.1, h: 0.9, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  arrowR(s, 4.12, y0 + 0.72, 0.5);
  card(s, 4.72, y0, 2.6, 1.5, C.tint2, C.lineC);
  s.addText("오버플로 #1", { x: 4.9, y: y0 + 0.1, w: 2.3, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("처음 4B = 다음 오버플로\n+ 데이터 (usable−4)B", { x: 4.9, y: y0 + 0.48, w: 2.3, h: 0.9, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  arrowR(s, 7.44, y0 + 0.72, 0.5);
  card(s, 8.04, y0, 2.6, 1.5, C.tint2, C.lineC);
  s.addText("오버플로 #2", { x: 8.22, y: y0 + 0.1, w: 2.3, h: 0.34, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("…체인의 끝(다음=0)", { x: 8.22, y: y0 + 0.48, w: 2.3, h: 0.9, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  bullets(s, [
    "임계값은 BtShared가 페이지 크기에서 계산해 둔다 — btree.c: maxLeaf = usableSize − 35 등",
    "테이블 리프가 가장 관대(maxLeaf) — 행 데이터는 리프에 몰아 주는 설계(15장)",
    "w10.db는 오버플로 0건 — 레코드가 8바이트라 전부 로컬 (실측)",
    "읽기: accessPayload()가 체인을 따라가며 복사 (26장) — ⑦ Pager에게 페이지 추가 요청"
  ], M, 4.0, 12.1, 2.2, { fs: 14 });
  s.addNotes("PUT 큰 blob 하나 = 리프 셀 + 오버플로 체인. 페이지 4096 기준 값은 62장 심화에서 계산.");
})();

(function () { // 15. 테이블 vs 인덱스 B-Tree
  const s = newSlide();
  chrome(s, { kicker: "파일 포맷", title: "테이블 vs 인덱스 — 하나의 엔진, 다른 셀", type: "T2 개념" });
  const cw = 5.9;
  card(s, M, 1.6, cw, 3.4, C.accSoft, C.acc);
  s.addText("테이블 B-Tree (0x0D/0x05)", { x: M + 0.22, y: 1.76, w: 5.4, h: 0.36, fontSize: 15, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  bullets(s, [
    "키 = rowid (정수) — varint 하나",
    "값(레코드)은 리프에만 저장 (LEAFDATA)",
    "내부 페이지는 (자식 포인터, rowid)만",
    "예: t — 오늘의 실측 대상"
  ], M + 0.22, 2.2, cw - 0.44, 2.6, { fs: 12.5, gap: 6 });
  card(s, 6.83, 1.6, cw, 3.4, C.tint2, C.lineC);
  s.addText("인덱스 B-Tree (0x0A/0x02)", { x: 7.05, y: 1.76, w: 5.4, h: 0.36, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "키 = 레코드 전체 (여러 열 + rowid)",
    "모든 페이지가 키를 보관 (ZERODATA)",
    "정렬 규칙은 collation — KeyInfo로 전달",
    "예: CREATE INDEX i1 ON t(b) (9주 시연)"
  ], 7.05, 2.2, cw - 0.44, 2.6, { fs: 12.5, gap: 6 });
  card(s, M, 5.35, 12.13, 1.25, C.ink, C.inkSoft);
  s.addText("차이는 셀 내용뿐 — 내부 노드 갈래짓기·분할·프리리스트 엔진은 btree.c 하나가 다 한다.\n커서의 pKeyInfo가 NULL이면 테이블, 아니면 인덱스 — 이것이 갈림길 전부다.", { x: M + 0.3, y: 5.35, w: 11.5, h: 1.25, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("핵심 메시지 장. 13주 가상 테이블이 'B-Tree 대체'가 가능했던 이유도 결국 이 인터페이스 좁음.");
})();

// ============================================================ 자료구조 (16~20)
(function () { // 16. struct BtShared
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct BtShared — 파일당 하나의 실체", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 3.1, file: "src/btreeInt.h : struct BtShared", fs: 12.5,
    lines: [
      ["struct BtShared {", 0],
      ["  Pager *pPager;        /* The page cache */", 1],
      ["  sqlite3 *db;          /* Database connection */", 0],
      ["  MemPage *pPage1;      /* First page of the database */", 1],
      ["  u16 maxLocal;         /* Maximum local payload (non-LEAFDATA) */", 0],
      ["  u32 pageSize;         /* Total number of bytes on a page */", 1],
      ["  /* ... minLocal·maxLeaf·minLeaf·usableSize·nPage·pCursor", 2],
      ["      등 이하 생략 — 임계값들을 여기 미리 계산해 둔다 */", 2],
      ["};", 0]
    ],
    caption: "파일 하나에 1개 — 페이지 크기·오버플로 임계값의 고향."
  });
  noteChip(s, M, 5.15, 7.9, "생략한 maxLeaf·minLeaf — 오버플로 판정 임계값(14장). usableSize = 페이지에서 예약 영역 뺀 크기, nPage = 헤더 28~31의 산 캐시.");
  bullets(s, [
    "pPager: ⑦ 계층으로 가는 유일한 문 (11주가 이 포인터를 연다)",
    "pPage1: 헤더 100바이트의 산 캐시 — 프리리스트 정보도 여기서",
    "max/min{Local,Leaf}: 오버플로 판정 임계값 (14장)",
    "읽기 전용 연결은 여러 개가 하나의 BtShared를 공유한다"
  ], 8.75, 1.7, 3.98, 4.4, { fs: 13, gap: 8 });
  s.addNotes("구조체 필드는 5개 이내 규칙 — 원문 주석 그대로. 나머지(락·auto-vacuum)는 해당 주제에서.");
})();

(function () { // 17. struct Btree
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct Btree — 연결당 하나의 핸들", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.0, h: 2.9, file: "src/btreeInt.h : struct Btree", fs: 12.5,
    lines: [
      ["struct Btree {", 0],
      ["  sqlite3 *db;       /* Owning connection */", 0],
      ["  BtShared *pBt;     /* Sharable content */", 1],
      ["  u8 inTrans;        /* TRANS_NONE / READ / WRITE */", 0],
      ["  u8 sharable;       /* True if we can share pBt */", 0],
      ["  u8 locked;         /* True if db has pBt locked */", 0],
      ["  /* ... 이하 생략 — 연결별 핸들 나머지 */", 2],
      ["};", 0]
    ],
    caption: "연결 1 : BtShared 1..N — 핸들은 가볍게, 실체는 공유."
  });
  const gx = 8.0;
  card(s, gx, 1.5, 4.73, 2.9, C.tint, C.lineC);
  s.addText("1 : N 관계", { x: gx + 0.2, y: 1.62, w: 4.3, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  card(s, gx + 0.3, 2.02, 1.9, 0.52, C.tint2, C.lineC);
  s.addText("Btree (연결A)", { x: gx + 0.3, y: 2.02, w: 1.9, h: 0.52, align: "center", valign: "middle", fontSize: 11.5, fontFace: KR, color: C.txt, margin: 0 });
  card(s, gx + 0.3, 2.72, 1.9, 0.52, C.tint2, C.lineC);
  s.addText("Btree (연결B)", { x: gx + 0.3, y: 2.72, w: 1.9, h: 0.52, align: "center", valign: "middle", fontSize: 11.5, fontFace: KR, color: C.txt, margin: 0 });
  card(s, gx + 2.6, 2.35, 1.85, 0.62, C.accSoft, C.acc);
  s.addText("BtShared 1개", { x: gx + 2.6, y: 2.35, w: 1.85, h: 0.62, align: "center", valign: "middle", fontSize: 12, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addShape(p.shapes.LINE, { x: gx + 2.2, y: 2.28, w: 0.4, h: 0.1, line: { color: C.mut, width: 1.2, endArrowType: "triangle" } });
  s.addShape(p.shapes.LINE, { x: gx + 2.2, y: 2.72, w: 0.4, h: 0.26, line: { color: C.mut, width: 1.2, beginArrowType: "triangle" } });
  s.addText("같은 파일을 읽는 연결이 둘이면 — 커서 목록·페이지 크기는 한 곳에", { x: gx + 0.3, y: 3.46, w: 4.2, h: 0.8, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  bullets(s, [
    "Btree는 \"이 연결의 이 파일\" 핸들 — inTrans(트랜잭션 상태)는 연결마다 별개",
    "2주 aDb[]의 각 슬롯이 이 Btree를 가리켰다 (main·temp·ATTACH)",
    "sharable이면 진입 시 BtShared.mutex를 잡고 나온다 — 필드 접근 규약이 주석 전체"
  ], M, 4.7, 12.1, 1.8, { fs: 13.5 });
  s.addNotes("필드 5개 이내 규칙. shared-cache는 예비(62장)에서 조금 더 — 기본 빌드에서도 구조는 존재.");
})();

(function () { // 18. struct MemPage
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct MemPage — 페이지 하나의 디코드 결과", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 3.1, file: "src/btreeInt.h : struct MemPage", fs: 12.5,
    lines: [
      ["struct MemPage {", 0],
      ["  u8 intKey;           /* True for table b-trees */", 1],
      ["  u8 leaf;             /* True if a leaf page */", 1],
      ["  u16 nCell;           /* Number of cells on this page */", 0],
      ["  u8 *aData;           /* Disk image of the page data */", 1],
      ["  u8 *aCellIdx;        /* The cell index area */", 0],
      ["  /* ... isInit·hdrOffset·cellOffset·xParseCell", 2],
      ["      등 이하 생략 — hdrOffset는 페이지 1만 100 */", 2],
      ["};", 0]
    ],
    caption: "디스크 이미지(aData) + 디코드된 값 — \"페이지 = 구조체 하나\""
  });
  noteChip(s, M, 5.15, 7.9, "xParseCell — 셀 해석 함수까지 멤버: 테이블/인덱스 셀 형식 차이를 함수 포인터로 흡수(12주 VFS 패턴의 사전 예고).");
  bullets(s, [
    "aData가 ⑦ Pager가 준 버퍼를 가리킨다 — 11주의 첫 장면",
    "hdrOffset 100: 페이지 1만 헤더가 밀려 있다 (5장 단면도 회수)",
    "intKey로 테이블/인덱스 갈림 — 첫 바이트 플래그의 구조체 판",
    "xParseCell: 셀 해석 함수까지 멤버 — 테이블/인덱스 셀 형식 차이를 함수 포인터로 흡수"
  ], 8.75, 1.7, 3.98, 4.5, { fs: 13, gap: 8 });
  s.addNotes("필드 5개 이내 규칙. nCell·cellOffset가 곧 9장 그림의 헤더 필드들. xParseCell은 12주 VFS 함수 포인터 패턴의 사전 예고.");
})();

(function () { // 19. struct BtCursor
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct BtCursor — 트리를 걷는 발의 기록", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.3, h: 3.0, file: "src/btreeInt.h : struct BtCursor", fs: 12.5,
    lines: [
      ["struct BtCursor {", 0],
      ["  u8 eState;           /* One of the CURSOR_XXX constants */", 0],
      ["  Pgno pgnoRoot;       /* The root page of this tree */", 1],
      ["  i8 iPage;            /* Index of current page in apPage */", 1],
      ["  MemPage *pPage;      /* Current page */", 1],
      ["  MemPage *apPage[BTCURSOR_MAX_DEPTH];  /* Parents */", 0],
      ["  /* ... pBtree·ix·aiIdx 등 이하 생략", 2],
      ["      — 갈림길 인덱스까지 스택에 함께 기록 */", 2],
      ["};", 0]
    ],
    caption: "현재 페이지(pPage) + 내려온 길(apPage[]) — 커서는 스택을 든다"
  });
  const tx = 8.35, tw = 4.38;
  card(s, tx, 1.5, tw, 4.4, C.tint, C.lineC);
  s.addText("커서가 트리에서 걷는 모습", { x: tx + 0.2, y: 1.64, w: tw - 0.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  card(s, tx + 1.2, 2.06, 2.0, 0.5, C.tint2, C.lineC);
  s.addText("루트 (iPage=0)", { x: tx + 1.2, y: 2.06, w: 2.0, h: 0.5, align: "center", valign: "middle", fontSize: 11, fontFace: KR, color: C.txt, margin: 0 });
  arrowD(s, tx + 2.2, 2.56, 0.3);
  card(s, tx + 0.5, 2.9, 2.0, 0.5, C.tint2, C.lineC);
  s.addText("내부 (iPage=1)", { x: tx + 0.5, y: 2.9, w: 2.0, h: 0.5, align: "center", valign: "middle", fontSize: 11, fontFace: KR, color: C.txt, margin: 0 });
  card(s, tx + 2.7, 2.9, 1.5, 0.5, C.light, C.lineC);
  s.addText("apPage[0]", { x: tx + 2.7, y: 2.9, w: 1.5, h: 0.5, align: "center", valign: "middle", fontSize: 10.5, fontFace: MONO, color: C.mut, margin: 0 });
  arrowD(s, tx + 1.5, 3.4, 0.3);
  card(s, tx + 0.2, 3.74, 2.3, 0.56, C.accSoft, C.acc);
  s.addText("리프 (iPage=2) ★ix", { x: tx + 0.2, y: 3.74, w: 2.3, h: 0.56, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  card(s, tx + 2.6, 3.74, 1.6, 0.56, C.light, C.lineC);
  s.addText("apPage[1]", { x: tx + 2.6, y: 3.74, w: 1.6, h: 0.56, align: "center", valign: "middle", fontSize: 10.5, fontFace: MONO, color: C.mut, margin: 0 });
  s.addText("올라갈 때는 스택에서 pop(moveToParent) — 갈림길 인덱스 aiIdx도 함께", { x: tx + 0.2, y: 4.5, w: tw - 0.4, h: 0.9, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("7주 VdbeCursor가 품고 있던 BtCursor 실체. BTCURSOR_MAX_DEPTH=20 — 68장 심화(10억 행 깊이 4)와 연결.");
})();

(function () { // 20. btreeInt.h의 긴 주석
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "btreeInt.h의 머리 주석 — 사실상 교과서", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 4.15, file: "src/btreeInt.h : 머리 주석", fs: 12.5,
    lines: [
      ["** The author disclaims copyright to this source code.  In place of", 0],
      ["** a legal notice, here is a blessing:", 0],
      ["**", 0],
      ["**    May you do good and not evil.", 1],
      ["**    May you find forgiveness for yourself and forgive others.", 1],
      ["**    May you share freely, never taking more than you give.", 1],
      ["**", 0],
      ["*************************************************************************", 2],
      ["** This file implements an external (disk-based) database using BTrees.", 0],
      ["** For a detailed discussion of BTrees, refer to", 0],
      ["**", 0],
      ["**     Donald E. Knuth, THE ART OF COMPUTER PROGRAMMING, Volume 3:", 1],
      ["**     \"Sorting And Searching\", pages 473-480. Addison-Wesley", 1],
      ["**     Publishing Company, Reading, Massachusetts.", 1]
    ],
    caption: "1주 14장 \"주석은 문서다\"에서 약속한 그 주석 — 오늘 정식 소개"
  });
  bullets(s, [
    "blessing: SQLite 모든 파일 머리의 저작권 선언 대체 축복문 (공개 도메인)",
    "Knuth TAOCP 3권 §6.2.4 B-Trees — 구현의 학술적 뿌리를 파일 머리에 박아 둠",
    "이어지는 FORMAT DETAILS 절: 헤더 100B·페이지 구조·varint를 코드 없이 먼저 서술 — 오늘 5~14장의 내용과 1:1",
    "주석이 먼저고 코드가 따라온 파일 — 문서와 코드가 서로를 설명한다(52장)"
  ], 8.75, 1.7, 3.98, 4.3, { fs: 13, gap: 8 });
  s.addNotes("1주에서 봤던 축복문이 여기 다시. '페이지 N개 엔트리 + N+1 서브페이지 포인터' 도식도 주석 안에 있다는 것까지 짚어 주기.");
})();

// ============================================================ 읽기 경로 T5 (21~28)
(function () { // 21. 읽기 ① sqlite3BtreeCursor
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ① 커서 열기 sqlite3BtreeCursor()", type: "T5 추적" });
  trace2(s, {
    step: "1 / 6",
    stack: [
      ["sqlite3VdbeExec()", "vdbe.c — 7주"],
      ["case OP_OpenRead", "vdbe.c — p2=루트 페이지"],
      ["sqlite3BtreeCursor()", "btree.c", "cur"],
      ["btreeCursor()", "btree.c (static)"]
    ],
    file: "src/btree.c : sqlite3BtreeCursor()",
    fs: 12.5,
    lines: [
      ["int sqlite3BtreeCursor(", 0],
      ["  Btree *p,                    /* The btree */", 0],
      ["  Pgno iTable,                 /* Root page of table to open */", 1],
      ["  int wrFlag,                  /* 1 to write. 0 read-only */", 0],
      ["  struct KeyInfo *pKeyInfo,    /* First arg to xCompare() */", 1],
      ["  BtCursor *pCur               /* Write new cursor here */", 0],
      ["){", 0],
      ["  if( p->sharable ){", 0],
      ["    return btreeCursorWithLock(p, iTable, wrFlag, pKeyInfo, pCur);", 0],
      ["  }else{", 0],
      ["    return btreeCursor(p, iTable, wrFlag, pKeyInfo, pCur);", 0],
      ["  }", 0],
      ["}", 0]
    ],
    caption: "루트 페이지 번호와 pKeyInfo 유무 — 커서의 신분 두 가지를 여기서 정한다."
  });
  s.addNotes("7주 OpenRead의 p2가 곧 iTable. 아직 디스크 I/O 없음 — 커서는 게으르다. 실제 읽기는 Moveto에서.");
})();

(function () { // 22. 읽기 ② moveToRoot
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ② 루트 적재 moveToRoot()", type: "T5 추적" });
  trace2(s, {
    step: "2 / 6",
    stack: [
      ["sqlite3BtreeTableMoveto()", "btree.c"],
      ["moveToRoot()", "btree.c (static)", "cur"],
      ["getAndInitPage()", "→ ⑦ Pager (11주)"]
    ],
    file: "src/btree.c : moveToRoot()",
    fs: 12.5,
    lines: [
      ["static int moveToRoot(BtCursor *pCur){", 0],
      ["  MemPage *pRoot;", 0],
      ["  ...", 2],
      ["    rc = getAndInitPage(pCur->pBt, pCur->pgnoRoot, &pCur->pPage,", 1],
      ["                        pCur->curPagerFlags);", 1],
      ["    if( rc!=SQLITE_OK ){", 0],
      ["      pCur->eState = CURSOR_INVALID;", 0],
      ["      return rc;", 0],
      ["    }", 0],
      ["    pCur->iPage = 0;", 0],
      ["    pCur->curIntKey = pCur->pPage->intKey;", 0],
      ["  }", 0],
      ["  pRoot = pCur->pPage;", 0],
      ["  pCur->ix = 0;", 0]
    ],
    caption: "예시 t의 루트 = 페이지 2 — 실측 sqlite_schema 셀의 rootpage 0x02가 이 숫자다."
  });
  s.addNotes("getAndInitPage가 ⑦ Pager 호출 — 여기서 스택이 11주로 이어진다. 파일에서 읽는 첫 페이지가 루트.");
})();

(function () { // 23. 읽기 ③ 이진 탐색
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ③ 셀 배열 이진 탐색", type: "T5 추적" });
  trace2(s, {
    step: "3 / 6",
    stack: [
      ["sqlite3BtreeTableMoveto()", "btree.c", "cur"],
      ["for(;;) 페이지 루프", "btree.c"],
      ["findCellPastPtr()", "셀 위치 계산"]
    ],
    file: "src/btree.c : sqlite3BtreeTableMoveto() — 내부",
    fs: 12,
    lines: [
      ["  for(;;){", 0],
      ["    int lwr, upr, idx, c;", 0],
      ["    MemPage *pPage = pCur->pPage;", 0],
      ["    lwr = 0;", 0],
      ["    upr = pPage->nCell-1;", 0],
      ["    idx = upr>>1;", 0],
      ["    for(;;){", 0],
      ["      i64 nCellKey;", 0],
      ["      pCell = findCellPastPtr(pPage, idx);", 1],
      ["      nCellKey = sqlite3VarintValue(pCell);   /* 셀 키 = rowid */", 1],
      ["      if( nCellKey<intKey ){", 0],
      ["        lwr = idx+1;", 0],
      ["      }else if( nCellKey>intKey ){", 0],
      ["        upr = idx-1;", 0],
      ["      }", 0],
      ["      idx = (lwr+upr)>>1;  /* idx = (lwr+upr)/2; */", 2]
    ],
    caption: "Knuth가 말한 O(log n) 탐색의 실체 — 포인터 배열 위의 표준 이진 탐색."
  });
  s.addNotes("w10.db 페이지 2는 셀 2개 — 한 번 비교로 끝. 수백 셀 페이지에서 log2(400)≈9회. biasRight는 마지막 셀 편향 최적화.");
})();

(function () { // 24. 읽기 ④ moveToChild
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ④ 내부 노드면 하강 moveToChild()", type: "T5 추적" });
  trace2(s, {
    step: "4 / 6",
    stack: [
      ["sqlite3BtreeTableMoveto()", "btree.c"],
      ["moveToChild()", "btree.c (static)", "cur"],
      ["getAndInitPage()", "→ ⑦ Pager (11주)"]
    ],
    file: "src/btree.c : moveToChild()",
    fs: 12.5,
    lines: [
      ["static int moveToChild(BtCursor *pCur, u32 newPgno){", 0],
      ["  ...", 2],
      ["  if( pCur->iPage>=(BTCURSOR_MAX_DEPTH-1) ){", 1],
      ["    return SQLITE_CORRUPT_BKPT;      /* 깊이 20 초과 = 부패 */", 1],
      ["  }", 0],
      ["  pCur->aiIdx[pCur->iPage] = pCur->ix;   /* 부모 정보 push */", 1],
      ["  pCur->apPage[pCur->iPage] = pCur->pPage;", 0],
      ["  pCur->ix = 0;", 0],
      ["  pCur->iPage++;", 0],
      ["  rc = getAndInitPage(pCur->pBt, newPgno, &pCur->pPage,", 0],
      ["                      pCur->curPagerFlags);", 0],
      ["  ...", 2],
      ["}", 0]
    ],
    caption: "하강할 때마다 부모를 스택에 push — 19장 그림의 실제 3줄."
  });
  s.addNotes("w10.db는 깊이 1이라 이 함수를 안 탄다 — 내부 페이지가 없으므로. 안전장치 두 개(깊이 20, 빈 페이지)가 파일 부패 대비.");
})();

(function () { // 25. 읽기 ⑤ 리프 도착
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ⑤ 리프 도착 — 셀 판정 결과", type: "T5 추적" });
  trace2(s, {
    step: "5 / 6",
    stack: [
      ["sqlite3BtreeTableMoveto()", "btree.c", "cur"],
      ["리프 pPage->leaf==1", "btree.c"],
      ["*pRes 전달", "→ OP_SeekRowid로 복귀"]
    ],
    file: "src/btree.c : sqlite3BtreeTableMoveto() — 발견/미발견",
    fs: 12,
    lines: [
      ["      }else{   /* 키를 찾은 경우 */", 0],
      ["        assert( nCellKey==intKey );", 0],
      ["        pCur->ix = (u16)idx;", 0],
      ["        if( !pPage->leaf ){", 0],
      ["          lwr = idx;", 0],
      ["          goto moveto_table_next_layer;   /* 한 층 더 */", 0],
      ["        }else{", 1],
      ["          pCur->curFlags |= BTCF_ValidNKey;", 0],
      ["          pCur->info.nKey = nCellKey;", 0],
      ["          *pRes = 0;      /* 정확히 여기! */", 1],
      ["          return SQLITE_OK;", 0],
      ["        }", 0],
      ["      }", 0],
      ["      ...", 2],
      ["    if( pPage->leaf ){  /* 못 찾으면 인접 위치 */", 0],
      ["      pCur->ix = (u16)idx;  *pRes = c;    /* -1 또는 +1 */", 0]
    ],
    caption: "*pRes: 0=정확히 일치, −1=키보다 앞, +1=뒤 — VDBE의 다음 명령이 이 값으로 갈린다."
  });
  s.addNotes("SELECT b FROM t WHERE a=2에서 *pRes=0 → OP_SeekRowid 통과 → OP_Column으로. 스키마 트리 탐색(6주 재파싱)도 같은 이 코드를 썼다.");
})();

(function () { // 26. 읽기 ⑥ sqlite3BtreePayload
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ⑥ 페이로드 반출 sqlite3BtreePayload()", type: "T5 추적" });
  trace2(s, {
    step: "6 / 6",
    stack: [
      ["case OP_Column", "vdbe.c — 7주"],
      ["sqlite3VdbeRecordUnpack()", "vdbe.c — 레코드 해석"],
      ["sqlite3BtreePayload()", "btree.c", "cur"],
      ["accessPayload()", "btree.c (static)"]
    ],
    file: "src/btree.c : sqlite3BtreePayload()",
    fs: 12.5,
    lines: [
      ["/*", 2],
      ["** Read part of the payload for the row at which that cursor pCur", 2],
      ["** is currently pointing.  \"amt\" bytes will be transferred into", 2],
      ["** pBuf[].  The transfer begins at \"offset\".", 2],
      ["*/", 2],
      ["int sqlite3BtreePayload(BtCursor *pCur, u32 offset, u32 amt, void *pBuf){", 0],
      ["  assert( cursorHoldsMutex(pCur) );", 0],
      ["  assert( pCur->eState==CURSOR_VALID );", 1],
      ["  assert( pCur->iPage>=0 && pCur->pPage );", 0],
      ["  return accessPayload(pCur, offset, amt, (unsigned char*)pBuf, 0);", 1],
      ["}", 0]
    ],
    caption: "7주 OP_Column의 aRow 버퍼가 이 반환값에서 왔다 — 오버플로 셀이면 체인을 따라간다."
  });
  s.addNotes("trace()의 6단계 완주. 읽기 6단계 다이어그램(다음 장)으로 정리하고 쓰기로 넘어간다.");
})();

(function () { // 27. 읽기 경로 다이어그램
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 경로 6단계 — 7주 그림과 11주를 잇는 다리", type: "T4 구조" });
  const steps = [
    ["sqlite3BtreeCursor()", "커서 생성 — 루트 배정 (21장)", 0],
    ["sqlite3BtreeTableMoveto()", "OP_SeekRowid 진입 (22장)", 0],
    ["moveToRoot()", "루트 적재 — ⑦에 요청 (22장)", 0],
    ["이진 탐색", "포인터 배열에서 rowid 비교 (23장)", 1],
    ["moveToChild()", "내부 노드면 하강 (24장)", 0],
    ["리프 판정 *pRes", "0/−1/+1 — 위치 확정 (25장)", 0],
    ["sqlite3BtreePayload()", "레코드 바이트 반출 (26장)", 0],
    ["OP_Column 복귀", "serial type → Mem (7주)", 0]
  ];
  const bx = 1.5, bw = 6.9, bh = 0.54, gap = 0.09;
  steps.forEach(function (st, i) {
    const y = 1.5 + i * (bh + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: y, w: bw, h: bh, rectRadius: 0.05, fill: { color: st[2] ? C.accSoft : C.tint2 }, line: { color: st[2] ? C.acc : C.lineC, width: st[2] ? 1.2 : 0.7 } });
    s.addText(String(i + 1), { x: bx + 0.14, y: y, w: 0.4, h: bh, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: st[2] ? C.acc : C.pri, margin: 0 });
    s.addText(st[0], { x: bx + 0.62, y: y, w: 3.1, h: bh, valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[1], { x: bx + 3.78, y: y, w: bw - 3.95, h: bh, valign: "middle", fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
    if (i < steps.length - 1) arrowD(s, bx + 3.9, y + bh, gap);
  });
  card(s, 8.9, 1.5, 3.83, 2.6, C.tint, C.lineC);
  s.addText("위쪽 연결 — 7주", { x: 9.1, y: 1.66, w: 3.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("OP_SeekRowid · OP_Column이\n이 경로의 출입구 — 실행 흐름도의\n아래쪽 절반이 드디어 채워진다", { x: 9.1, y: 2.0, w: 3.5, h: 1.9, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  card(s, 8.9, 4.3, 3.83, 2.6, C.tint, C.lineC);
  s.addText("아래쪽 연결 — 11주", { x: 9.1, y: 4.46, w: 3.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("getAndInitPage()가 부르는\nsqlite3PagerGet() — 페이지 버퍼의\n주인공을 다음 주에 만난다", { x: 9.1, y: 4.8, w: 3.5, h: 1.9, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("T5의 총정리 — 세로 다이어그램. 12주 스택 완성 그림의 가운데 토막. 이 그림은 11주 오프닝에 다시 등장.");
})();

(function () { // 28. sqlite3BtreeNext
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "sqlite3BtreeNext — 페이지 경계 넘기기", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["case OP_Next", "vdbe.c — 7주"],
      ["sqlite3BtreeNext()", "btree.c", "cur"],
      ["btreeNext()", "btree.c — 느린 길"]
    ],
    file: "src/btree.c : sqlite3BtreeNext() + btreeNext()",
    fs: 12,
    lines: [
      ["int sqlite3BtreeNext(BtCursor *pCur, int flags){", 0],
      ["  UNUSED_PARAMETER( flags ); /* Used in COMDB2 but not native SQLite */", 2],
      ["  ...", 2],
      ["  pPage = pCur->pPage;", 0],
      ["  if( (++pCur->ix)>=pPage->nCell ){   /* 페이지 소진 */", 1],
      ["    pCur->ix--;", 0],
      ["    return btreeNext(pCur);           /* 느린 길로 */", 0],
      ["  }", 0],
      ["  if( pPage->leaf ){", 0],
      ["    return SQLITE_OK;                 /* 빠른 길: 인덱스 +1 */", 1],
      ["  }else{", 0],
      ["    return moveToLeftmost(pCur);", 0],
      ["  }", 0],
      ["}", 0],
      ["/* btreeNext(): 부모로 올라갔다(moveToParent) 다음 자식으로 하강 */", 2]
    ],
    caption: "9할은 ix++ 한 줄 — 경계에서만 부모 왕복. 전체 스캔(OP_Next 루프)의 엔진."
  });
  s.addNotes("7주 OP_Next case가 부르던 함수. w10.db 2셀: hello→world는 ix 0→1. 페이지 끝에서 moveToParent→형제 하강 경로가 btreeNext 본체.");
})();

// ============================================================ 쓰기 경로 (29~37)
(function () { // 29. 쓰기 ① sqlite3BtreeInsert
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "쓰기 ① 삽입 관문 sqlite3BtreeInsert()", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["case OP_Insert", "vdbe.c — 7주"],
      ["sqlite3BtreeInsert()", "btree.c", "cur"],
      ["insertCell() / balance()", "btree.c — 아래로"]
    ],
    file: "src/btree.c : sqlite3BtreeInsert()",
    fs: 12,
    lines: [
      ["int sqlite3BtreeInsert(", 0],
      ["  BtCursor *pCur,            /* Insert data into the table of this cursor */", 0],
      ["  const BtreePayload *pX,    /* Content of the row to be inserted */", 1],
      ["  int flags,                 /* True if this is likely an append */", 0],
      ["  int seekResult             /* Result of prior IndexMoveto() call */", 0],
      ["){", 0],
      ["  int rc;", 0],
      ["  int loc = seekResult;      /* -1: before desired location  +1: after */", 0],
      ["  ...", 2],
      ["  if( pCur->eState>=CURSOR_REQUIRESEEK ){", 0],
      ["    rc = moveToRoot(pCur);", 0],
      ["    if( rc && rc!=SQLITE_EMPTY ) return rc;", 0],
      ["  }", 0],
      ["  ...", 2],
      ["  /* 이어서: 위치 확정 → 셀 조립 → insertCell → 필요시 balance */", 2]
    ],
    caption: "7주 OP_Insert/OP_Delete와 1:1 대응하는 쓰기 관문 — 셀 조립은 VDBE가 다 해 두고 넘긴다."
  });
  s.addNotes("BtreePayload 구조체가 완성된 레코드 바이트를 이미 들고 온다 — 직렬화는 VDBE 계층(vdbeaux.c sqlite3VdbeRecordSerialize)에서. 계층 나누기의 좋은 예.");
})();

(function () { // 30. 쓰기 ② insertCell
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "쓰기 ② insertCell — 포인터 등록과 본체 배치", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["sqlite3BtreeInsert()", "btree.c"],
      ["insertCell()", "btree.c (static)", "cur"],
      ["allocateSpace()", "btree.c (static)"]
    ],
    file: "src/btree.c : insertCell()",
    fs: 12,
    lines: [
      ["  }else{   /* 공간이 충분한 일반 경로 */", 0],
      ["    int rc = sqlite3PagerWrite(pPage->pDbPage);", 1],
      ["    ...", 2],
      ["    data = pPage->aData;", 0],
      ["    rc = allocateSpace(pPage, sz, &idx);", 1],
      ["    ...", 2],
      ["    pPage->nFree -= (u16)(2 + sz);", 0],
      ["    memcpy(&data[idx+4], pCell+4, sz-4);   /* 셀 본체 배치 */", 1],
      ["    put4byte(&data[idx], iChild);", 0],
      ["    pIns = pPage->aCellIdx + i*2;", 0],
      ["    memmove(pIns+2, pIns, 2*(pPage->nCell - i));", 0],
      ["    put2byte(pIns, idx);                    /* 포인터 등록 */", 0],
      ["    pPage->nCell++;", 0],
      ["    if( (++data[pPage->hdrOffset+4])==0 )", 2],
      ["      data[pPage->hdrOffset+3]++;  /* nCell 갱신 */", 2]
    ],
    caption: "10장 그림의 코드 버전 — 본체는 뒤에(allocateSpace), 포인터는 앞에 2바이트 끼워 넣기(memmove)."
  });
  s.addNotes("첫 갈래(오버플로 셀)는 페이지가 꽉 찼을 때 apOvfl[] 임시 보관 후 balance로 넘김 — 다음 장. sqlite3PagerWrite가 저널 시작 신호(11주).");
})();

(function () { // 31. 공간이 부족하면
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "공간이 부족하면 — 페이지 분할과 트리의 성장", type: "T2 개념" });
  const chain = ["셀 삽입 시도", "nFree 부족 / 오버플로 셀", "balance() 호출", "형제 재분배·분할", "부모에 divider 삽입", "루트까지 전파 → 깊이 +1"];
  const bw2 = 1.85, gap = 0.14;
  chain.forEach(function (c, i) {
    const x = M + i * (bw2 + gap), y = 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: bw2, h: 1.3, rectRadius: 0.05, fill: { color: i >= 2 ? C.accSoft : C.tint2 }, line: { color: i >= 2 ? C.acc : C.lineC, width: i >= 2 ? 1.2 : 0.7 } });
    s.addText(c, { x: x + 0.08, y: y + 0.08, w: bw2 - 0.16, h: 1.14, align: "center", valign: "middle", fontSize: 12, bold: i >= 2, fontFace: KR, color: i >= 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < chain.length - 1) arrowR(s, x + bw2 + 0.01, y + 0.62, gap - 0.02);
  });
  bullets(s, [
    "B-Tree가 존재하는 이유: 어느 페이지든 딱 두 조각으로 갈라 부모에 매단다 — 전체 재배치 없음",
    "분할은 위로 전파된다 — 루트가 갈라지면 깊이가 1 늘고, 3단계 트리가 4단계가 된다",
    "10억 행도 깊이 4~5 — 유지되는 것은 \"어느 페이지든 최소 채움 비율\" (balance가 보장)",
    "반대(DELETE)는 페이지가 거의 비면 형제와 병합 — 같은 balance()가 양방향 담당"
  ], M, 3.55, 12.1, 2.8, { fs: 14, gap: 9 });
  s.addNotes("INSERT 폭주 실험: 2셀→수백 셀 되면 페이지 2가 갈라지고 내부 페이지 0x05가 태어난다 — 예비(66장) 실험 안내.");
})();

(function () { // 32. balance() 개념 — 그림 3판
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "balance() 개념 — 형제 셋의 재분배", type: "T4 구조" });
  function panel(x, title, boxes, hl) {
    card(s, x, 1.72, 3.95, 3.4, C.tint2, C.lineC);
    s.addText(title, { x: x + 0.18, y: 1.86, w: 3.6, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    boxes.forEach(function (b, i) {
      const by = 2.3 + i * 0.92;
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.35 + (b[1] || 0), y: by, w: b[2] || 3.2, h: 0.7, rectRadius: 0.04, fill: { color: b[3] || C.tint }, line: { color: b[4] || C.lineC, width: 0.8 } });
      s.addText(b[0], { x: x + 0.42 + (b[1] || 0), y: by, w: (b[2] || 3.2) - 0.14, h: 0.7, valign: "middle", fontSize: 11, fontFace: KR, color: b[5] || C.txt, margin: 0 });
    });
  }
  panel(M, "① 포화된 페이지", [
    ["부모(내부)  [ptr|5|ptr|9|ptr]", 0, 3.2, C.light],
    ["왼쪽 리프: 셀 5개 — 꽉 참", 0, 3.2, C.accSoft, C.acc, "7A4A05"],
    ["새 셀 (7) 들어올 자리 없음", 0, 3.2, C.tint]
  ]);
  panel(4.69, "② 형제와 재분배/분할", [
    ["부모: divider 7 승격", 0, 3.2, C.light],
    ["왼쪽: 셀 5이하", 0, 1.5, C.tint],
    ["오른쪽(신규): 7 이상 셀", 1.62, 1.54, C.accSoft, C.acc, "7A4A05"]
  ], 1);
  panel(9.38, "③ 부모로 전파", [
    ["부모에도 divider 삽입", 0, 3.2, C.accSoft, C.acc, "7A4A05"],
    ["부모가 또 포화면? → 재귀", 0, 3.2, C.tint],
    ["루트 분할 = 트리 깊이 +1", 0, 3.2, C.tint]
  ]);
  // 연결선은 패널 다음에 그린다 — 패널 카드가 화살촉을 덮지 않게 (양쪽 동일 스타일)
  arrowR(s, M + 4.0, 3.3, 0.18);
  arrowR(s, 8.69, 3.3, 0.18);
  noteChip(s, M, 5.5, 12.13, "balance()는 형제 3개(좌·현·우)를 한꺼번에 — 'nFree×3 ≤ usableSize×2'면 재분배가 불필요하다.");
  s.addNotes("발췌 대신 그림(설계서 원칙). 'nFree 2/3' 조건은 balance() 머리의 실제 조건문 인용. 예비 66장에서 실측 분할 실험.");
})();

(function () { // 33. balance_nonroot는 그림으로만
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "balance_nonroot — 정직한 안내: 오늘은 그림으로만", type: "T2 개념" });
  card(s, M, 1.7, 12.13, 1.5, C.ink, C.inkSoft);
  s.addText("\"이 함수는 읽는 데 하루가 걸린다.\"\n— 오늘은 위 3판 그림으로 만족하고, 함수 이름과 위치만 가져간다.", { x: M + 0.35, y: 1.7, w: 11.4, h: 1.5, fontSize: 17, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
  const items = [
    ["balance()", "btree.c — 진입점. 루트면 balance_deeper, 아니면 balance_nonroot"],
    ["balance_deeper()", "루트가 포화 — 자식을 새로 만들어 깊이 +1"],
    ["balance_nonroot()", "실제 재분배 본체 — 형제 3계층 셀 재배치. 가장 긴 함수"],
    ["balance_siblings()", "인접 형제까지 한꺼번에 (3.54의 구조)"]
  ];
  items.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 3.5 + Math.floor(i / 2) * 1.25;
    card(s, x, y, 5.93, 1.1, C.tint2, C.lineC);
    s.addText(it[0], { x: x + 0.2, y: y + 0.1, w: 5.5, h: 0.34, fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(it[1], { x: x + 0.2, y: y + 0.46, w: 5.55, h: 0.56, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.12, margin: 0 });
  });
  s.addText("왜 어려운가: 부모·형제·오버플로 셀·프리리스트 회수·ptrmap(autovacuum)까지 한 트랜잭션 안에서 원자적으로 — 읽는 순서 추천: 그림 → assert 조건 → EVIDENCE-OF 주석 → 14주 커밋 읽기로 실제 사례", { x: M, y: 6.1, w: 12.1, h: 0.75, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  s.addNotes("학생에게 거짓말하지 않는 장 — '안 들어간다'가 아니라 '그림으로 간다'. 14주 역추적 후보로 balance 커밋을 언급.");
})();

(function () { // 34. 프리리스트 ① allocateBtreePage
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "프리리스트 ① allocateBtreePage — 재사용 우선", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["sqlite3BtreeInsert()", "btree.c"],
      ["balance()", "btree.c — 32장 그림"],
      ["allocateBtreePage()", "btree.c (static)", "cur"]
    ],
    file: "src/btree.c : allocateBtreePage()",
    fs: 12,
    lines: [
      ["static int allocateBtreePage(", 0],
      ["  BtShared *pBt,         /* The btree */", 0],
      ["  MemPage **ppPage,      /* Store pointer to the allocated page here */", 0],
      ["  Pgno *pPgno,           /* Store the page number here */", 0],
      ["  ...", 2],
      ["){", 0],
      ["  /* EVIDENCE-OF: R-21003-45125 The 4-byte big-endian integer at offset 36", 2],
      ["  ** stores the total number of pages on the freelist. */", 2],
      ["  n = get4byte(&pPage1->aData[36]);", 1],
      ["  if( n>0 ){", 0],
      ["    /* There are pages on the freelist.  Reuse one of those pages. */", 1],
      ["  }else{", 0],
      ["    /* There are no pages on the freelist, so append a new page to the", 1],
      ["    ** database image. */", 0],
      ["    rc = sqlite3PagerWrite(pBt->pPage1->pDbPage);", 0],
      ["    ...   pBt->nPage++;   /* 파일이 한 페이지 자람 */", 1]
    ],
    caption: "빈 페이지 있으면 재사용, 없으면 파일 끝에 추가 — EVIDENCE-OF 주석이 헤더 오프셋 36을 문서와 묶는다."
  });
  s.addNotes("EVIDENCE-OF = 테스트가 이 코드로 문서 조항을 증명한다는 표기(14주 회수). w10.db: 프리리스트 0 → CREATE TABLE 때 페이지 2가 끝에 append됨.");
})();

(function () { // 35. 프리리스트 ② freePage2
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "프리리스트 ② freePage2 — 삭제 페이지의 체인", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["sqlite3BtreeDelete()", "btree.c"],
      ["clearCell()", "btree.c — 오버플로 회수"],
      ["freePage2()", "btree.c (static)", "cur"]
    ],
    file: "src/btree.c : freePage2()",
    fs: 12,
    codeW: 5.85,
    lines: [
      ["static int freePage2(BtShared *pBt,", 0],
      ["    MemPage *pMemPage, Pgno iPage){", 0],
      ["  ...", 2],
      ["  /* Increment the free page count on pPage1 */", 2],
      ["  rc = sqlite3PagerWrite(pPage1->pDbPage);", 0],
      ["  nFree = get4byte(&pPage1->aData[36]);", 1],
      ["  put4byte(&pPage1->aData[36], nFree+1);", 1],
      ["  ...", 2],
      ["  if( nFree!=0 ){", 0],
      ["    iTrunk = get4byte(&pPage1->aData[32]);", 1],
      ["    ...", 2],
      ["    nLeaf = get4byte(&pTrunk->aData[4]);", 0],
      ["    /* 자리 남으면 리프 추가, 아니면 새 트렁크 */", 2],
      ["    ...", 2],
      ["  }", 0],
      ["}", 0]
    ],
    caption: "헤더 32=첫 트렁크, 36=총 개수 — 삭제된 페이지는 잊히지 않고 목록에 들어간다."
  });
  card(s, 10.0, 1.5, 2.73, 4.5, C.tint, C.lineC);
  s.addText("트렁크-리프 구조", { x: 10.18, y: 1.64, w: 2.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("헤더 32 → [트렁크]\n  +0: 다음 트렁크(4B)\n  +4: 리프 수 k(4B)\n  +8: 리프 페이지 번호 k개\n리프 페이지는 내용 무시 —\n번호만 체인에 등록", { x: 10.18, y: 1.98, w: 2.42, h: 2.6, fontSize: 11.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("왜 2단계? — 첫 페이지 하나로 수백만 빈 페이지를 추적", { x: 10.18, y: 4.7, w: 2.42, h: 1.1, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("34장의 대칭 — 할당은 이 목록에서 꺼내 간다. 트렁크 구조는 fileformat2 §Freelist 그림과 동일.");
})();

(function () { // 36. 파일 크기는 언제 크나
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "DELETE해도 파일이 안 줄어드는 이유", type: "T2 개념" });
  bullets(s, [
    "커진다: 프리리스트가 비었을 때 allocateBtreePage가 파일 끝에 append — nPage++ (34장)",
    "줄지 않는다: DELETE는 페이지를 프리리스트로 돌릴 뿐, 파일 크기(nPage)는 그대로",
    "할당과 해제가 만나면? — 재사용이 우선, 파일은 최고점을 유지 (전체 고수위선)",
    "DB 파일이 이상하게 크다면: 오래된 freelist — VACUUM이 새 파일로 재구성해 돌려준다"
  ], M, 1.7, 12.1, 2.6, { fs: 14.5, gap: 9 });
  card(s, M, 4.5, 12.13, 1.75, C.tint, C.lineC);
  s.addText("실측 대조", { x: M + 0.25, y: 4.66, w: 3, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("w10.db = 8,192바이트 = 4,096 × 2.  CREATE로 2페이지, 이후 아무 DELETE를 해도 파일은 8,192 그대로 — 페이지 2가 프리리스트로 갈 뿐이다. (PRAGMA freelist_count로 확인 가능)", { x: M + 0.25, y: 5.0, w: 11.6, h: 1.1, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("실무 FAQ의 답을 코드로 주는 장. autovacuum(41장)·VACUUM 언급. 11주에서 커밋 때 파일 크기 확정(truncate) 이야기가 이어짐.");
})();

(function () { // 37. INTEGER PRIMARY KEY의 정체
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기 경로", title: "INTEGER PRIMARY KEY = rowid — 두 빚의 청산", type: "T2 개념" });
  hexSlide(s, {
    title: "실측 — 페이지 2의 두 셀 (복습)", hh: 1.62, ny: 4.32,
    lines: [[HX.x1fe0, 0], [HX.x1ff0, 1]],
    notes: [
      ["00 = a열 serial type", "IPK 열은 레코드에 NULL로 저장 — 값 자체는 셀의 rowid 필드가 곧 값"],
      ["08 02 / 08 01", "payload 8 + rowid 2 / rowid 1 — a열 값은 이 varint가 진짜"],
      ["6주 회수", "Table.iPKey — 파서가 IPK 열 번호를 기억해 두던 필드"],
      ["9주 회수", "whereShortCut의 rowid 직행 — 키가 곧 값이라 B-Tree 탐색 한 번이면 끝"],
      ["OP_Column", "iColumn==iPKey면 rowid를 반환 — NULL을 값으로 바꿔 주는 지점"],
      ["따라서", "IPK 테이블은 인덱스 없이도 a=2를 O(log n)에 찾는다"]
    ]
  });
  s.addText("IPK 없는 테이블의 레코드는 모든 열의 값을 다 저장 — 오직 INTEGER PRIMARY KEY만 이 축복을 받는다 (43장 WITHOUT ROWID는 또 다른 길)", { x: M, y: 6.5, w: 12.1, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이 덱의 회수 서사 완결: 6주 iPKey → 9주 whereShortCut → 오늘 실측 NULL. serial type 0이 'IPK의 흔적'임을 눈으로 보여주는 게 하이라이트.");
})();

// ============================================================ 예비·심화 1 (38~44)
(function () { // 38. 인덱스 셀 비교
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 인덱스 탐색: 비교 함수가 데이터다", type: "T2 개념" });
  trace2(s, {
    stack: [
      ["OP_SeekGE 등", "vdbe.c — 인덱스 커서"],
      ["sqlite3BtreeIndexMoveto()", "btree.c", "cur"],
      ["xRecordCompare()", "vdbeaux.c — 비교 콜백"]
    ],
    file: "src/btree.c : sqlite3BtreeIndexMoveto() 인접",
    fs: 12,
    lines: [
      ["/* btreeMoveto(): 커서 종류에 따라 갈림 — 테이블/인덱스 */", 2],
      ["  if( pCur->pKeyInfo==0 ){", 0],
      ["    rc = sqlite3BtreeTableMoveto(...);   /* 정수 키 비교 */", 0],
      ["  }else{", 0],
      ["    UnpackedRecord r;", 0],
      ["    ...", 2],
      ["    rc = sqlite3BtreeIndexMoveto(pCur, pIdxKey, pRes);", 1],
      ["  }", 0],
      ["/* 인덱스 셀 = 레코드 전체 — 비교는 xRecordCompare 콜백에 위임 */", 2],
      ["/* collation(BINARY/NOCASE...)은 KeyInfo에 실려 커서와 함께 온다 */", 2]
    ],
    caption: "테이블은 정수 비교 한 줄, 인덱스는 레코드 비교 콜백 — 8장 'pKeyInfo 갈림길'의 실행 버전."
  });
  s.addNotes("pKeyInfo NULL 판정이 진짜 갈림. UnpackedRecord = 열 단위 비교를 위해 미리 푼 레코드(7주). collation 공유로 대소문자 무시 인덱스도 같은 엔진.");
})();

(function () { // 39. 인덱스 셀 포맷
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 인덱스 페이지의 셀 포맷 (0x0A/0x02)", type: "T4 구조" });
  const y0 = 1.8;
  s.addText("테이블 리프 (0x0D)", { x: M, y: y0, w: 3, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  card(s, M, y0 + 0.38, 5.9, 0.8, C.tint2, C.lineC);
  s.addText("payload길이 | rowid | 레코드(헤더+값)", { x: M + 0.2, y: y0 + 0.38, w: 5.5, h: 0.8, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  s.addText("인덱스 리프 (0x0A)", { x: 6.85, y: y0, w: 3.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  card(s, 6.85, y0 + 0.38, 5.88, 0.8, C.accSoft, C.acc);
  s.addText("payload길이 | 레코드 전체 (키 = 값)", { x: 7.05, y: y0 + 0.38, w: 5.5, h: 0.8, fontSize: 12.5, bold: true, fontFace: MONO, color: "7A4A05", valign: "middle", margin: 0 });
  s.addText("인덱스 내부 (0x02)", { x: M, y: y0 + 1.6, w: 3.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  card(s, M, y0 + 1.98, 5.9, 0.8, C.tint2, C.lineC);
  s.addText("자식ptr(4B) | payload길이 | 키 레코드", { x: M + 0.2, y: y0 + 1.98, w: 5.5, h: 0.8, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  s.addText("테이블 내부 (0x05)", { x: 6.85, y: y0 + 1.6, w: 3.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  card(s, 6.85, y0 + 1.98, 5.88, 0.8, C.tint2, C.lineC);
  s.addText("자식ptr(4B) | rowid 키 (varint)", { x: 7.05, y: y0 + 1.98, w: 5.5, h: 0.8, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  bullets(s, [
    "내부 페이지 헤더는 12바이트 — 끝 4바이트가 '가장 오른쪽 자식' (셀에 못 든 마지막 포인터)",
    "인덱스 셀의 레코드 맨 뒤에는 (대개) rowid도 열처럼 붙는다 — uniqueness·행 식별용",
    "COVERING INDEX(9주)가 커서 하나로 끝나는 이유: 값이 키 안에 이미 있다"
  ], M, 4.75, 12.1, 1.9, { fs: 13.5 });
  s.addNotes("39·40장이 계획서의 '인덱스 셀' 심화 2장. 오른쪽 자식 포인터는 moveToRoot의 빈 루트 하강(subpage = aData[hdrOffset+8])에서 이미 봄.");
})();

(function () { // 40. 트리 깊이와 팬아웃 — 40장 내부 페이지 확인
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 내부 페이지가 생기는 순간 (실측 예고)", type: "T2 개념" });
  bullets(s, [
    "w10.db는 모든 페이지가 리프(0x0D) — 테이블당 행이 페이지 하나에 다 들어가서",
    "행이 늘면: 리프 분할 → 첫 내부 페이지(0x05) 탄생 → 루트는 내부가 되고 깊이 2",
    "내부 페이지 셀은 (자식 포인터 4B + rowid)뿐 — 아주 작아서 팬아웃이 크다"
  ], M, 1.7, 12.1, 1.9, { fs: 14.5, gap: 8 });
  card(s, M, 3.85, 12.13, 2.4, C.tint, C.lineC);
  s.addText("팬아웃 계산 (페이지 4,096B, rowid 1~2바이트)", { x: M + 0.25, y: 4.0, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "내부 셀 ≈ 4 + 2 + 2(ptr) = 8바이트 → 페이지당 약 400~500 갈래", options: { breakLine: true, color: C.txt } },
    { text: "깊이 2 = 리프 400페이지 ≈ 40만 행 ·  깊이 3 ≈ 1.6억 행 ·  깊이 4 = 10억 행 이상", options: { breakLine: true, color: C.txt } },
    { text: "BTCURSOR_MAX_DEPTH = 20 — 커서 스택의 안전 상한 (btreeInt.h)", options: { breakLine: true, color: C.mut } }
  ], { x: M + 0.25, y: 4.38, w: 11.6, h: 1.7, fontSize: 13.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.35, margin: 0 });
  s.addNotes("9주 'B-Tree가 얕다'가 왜 비용 계산의 기본 전제였는지의 숫자. 예비 66장 대량 INSERT로 내부 페이지 실측.");
})();

(function () { // 41. autovacuum
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — autovacuum: 프리리스트를 파일 앞으로 모으기", type: "T2 개념" });
  bullets(s, [
    "일반 모드: 빈 페이지는 제자리의 freelist — 파일 크기 유지 (36장)",
    "autovacuum(VACUUM의 자동판): 마지막 페이지부터 앞으로 당겨 오며 파일을 줄인다",
    "필요한 것 — '이 페이지가 누구를 가리키나' 지도: 포인터 맵(ptrmap) 페이지",
    "ptrmap은 주기적으로 끼워 넣은 특수 페이지 — 페이지 번호→소유자 변환표"
  ], M, 1.7, 12.1, 2.4, { fs: 14.5, gap: 9 });
  card(s, M, 4.35, 12.13, 1.9, C.tint, C.lineC);
  s.addText("코드의 흔적 (이미 본 곳들)", { x: M + 0.25, y: 4.5, w: 5, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("BtShared.autoVacuum/incrVacuum 필드 · allocateBtreePage의 BTALLOC_EXACT(근처 페이지 탐색) · freePage2의 ptrmapPut(PTRMAP_FREEPAGE 기록) · insertCell의 ptrmapPutOvflPtr — 오늘 발췌 곳곳의 #ifndef SQLITE_OMIT_AUTOVACUUM이 바로 이 기능.", { x: M + 0.25, y: 4.84, w: 11.6, h: 1.3, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("PRAGMA auto_vacuum = FULL|INCREMENTAL. ptrmap 페이지 첫 바이트는 4종과 다른 특수 페이지 — 58장 총정리 표에 포함.");
})();

(function () { // 42. integrity_check
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — integrity_check: 포맷의 검증기를 읽는 법", type: "T2 개념" });
  bullets(s, [
    "sqlite3BtreeIntegrityCheck() — 11주 크래시 시연의 판정 도구, 실체는 btree.c",
    "검증 내용 = 오늘 배운 불변식 전부: 페이지 첫 바이트 합법성·셀 키 정렬·마지막 셀과 첫 셀의 연결·깊이 균형·프리리스트 무결성",
    "커서로 트리를 순회하며 불변식 위반을 문자열로 모은다 — 'ok'는 위반이 0개라는 뜻"
  ], M, 1.7, 12.1, 2.1, { fs: 14.5, gap: 9 });
  card(s, M, 4.1, 12.13, 2.2, C.tint, C.lineC);
  s.addText("읽는 요령", { x: M + 0.25, y: 4.25, w: 3, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "구간 1: checkTreePage() — 페이지 하나의 셀 순서·오버플로 체인 점검", options: { breakLine: true, color: C.txt } },
    { text: "구간 2: 참조 카운트 대조 — 살아 있는 페이지의 합 = nPage − freelist − ptrmap", options: { breakLine: true, color: C.txt } },
    { text: "함수가 길다? — 32장과 같은 처방: 검증 항목 목록부터 (주석이 항목별로 붙어 있다)", options: { breakLine: true, color: C.mut } }
  ], { x: M + 0.25, y: 4.6, w: 11.6, h: 1.55, fontSize: 13, fontFace: KR, valign: "top", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("PRAGMA integrity_check는 11주 시연에서 계속 쓸 예고. '불변식' 언어로 포맷을 다시 한번 정리하는 효과.");
})();

(function () { // 43. WITHOUT ROWID
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — WITHOUT ROWID: 인덱스 B-Tree에 사는 테이블", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.55, w: 6.7, h: 2.0, file: "예비 지식 — 두 번째 테이블 종류", fs: 12.5,
    lines: [
      ["CREATE TABLE t2(", 0],
      ["  a TEXT PRIMARY KEY,   /* rowid 아님! */", 1],
      ["  b TEXT", 0],
      [") WITHOUT ROWID;", 1],
      ["-- 키 = (a, b) 레코드 전체 — 인덱스 B-Tree로 저장", 2]
    ],
    caption: "셀 = 인덱스 셀 포맷(0x0A/0x02) — 값이 키 안에"
  });
  bullets(s, [
    "큰 blob이나 긴 키 테이블에서 공간·성능 이득 (중복 rowid 저장 제거)",
    "문법만 보면 예외 — 저장 관점에서는 '인덱스에 행을 통째로'가 전부",
    "15장 메시지의 재확인: 테이블과 인덱스의 경계는 포맷에서 단 한 비트(0x01)"
  ], 7.55, 1.75, 5.18, 3.3, { fs: 13.5, gap: 9 });
  card(s, M, 4.1, 6.7, 2.3, C.tint, C.lineC);
  s.addText("IPK와 비교", { x: M + 0.22, y: 4.25, w: 3, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("IPK 테이블: 테이블 B-Tree + 정수 키 (37장)\nWITHOUT ROWID: 인덱스 B-Tree + 복합 키\n둘 다 \"키에 값을 숨겨\" 공간을 아낀다 —\n빅데이터 튜닝의 기본기", { x: M + 0.22, y: 4.59, w: 6.2, h: 1.7, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("fileformat2 문서가 두 테이블 종류를 나란히 서술. rowid 테이블이 기본인 이유(정수 키의 단순함)까지 질문 유도.");
})();

(function () { // 44. freelist 조각모음
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 페이지 안쪽의 빈 공간: freeblock과 조각", type: "T2 개념" });
  bullets(s, [
    "페이지 안에서 셀을 지우면 freeblock 체인이 생긴다 — 페이지 헤더 +1: 첫 freeblock 오프셋",
    "freeblock끼리 인접하면 합쳐지지만, 셀 사이에 흩어지면 조각 파편이 쌓인다",
    "nFree(전체 빈 바이트)는 충분한데 연속 공간이 없어 insert가 실패할 수 있다",
    "그때 btreeComputeFreeSpace() — 조각을 합쳐 정확한 가용 공간을 다시 계산"
  ], M, 1.7, 12.1, 2.4, { fs: 14.5, gap: 9 });
  card(s, M, 4.35, 12.13, 1.9, C.tint, C.lineC);
  s.addText("실측 — w10.db 페이지 2", { x: M + 0.25, y: 4.5, w: 6, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("헤더 0x1001 = 00 00: 첫 freeblock 없음 · 0x1007 = 00: 파편 0바이트 — 방금 만든 파일이라 무결. DELETE를 반복한 뒤 같은 바이트를 다시 보면 0이 아닌 값이 자라난다 (과제 힌트).", { x: M + 0.25, y: 4.84, w: 11.6, h: 1.25, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("PRAGMA secure_delete(overwrite)도 이 영역 — BTS_SECURE_DELETE 플래그. 과제: DELETE 후 hexdump로 freeblock 관찰.");
})();

// ============================================================ T6 시연 (45~52)
(function () { // 45. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 목표 — 파일을 바이트 단위로 짚어 본다", type: "T6 시연" });
  const goals = [
    ["01", "헤더 지목", "매직·페이지 크기·버전번호를\nhexdump에서 10초 안에 찾기"],
    ["02", "스키마 목격", "CREATE TABLE 문자열이\n페이지 1에 그대로 있는 것 보기"],
    ["03", "행까지 추적", "셀 포인터 → varint → serial type →\n'hello'/'world' 경로 완주"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.85, h = 3.0;
    card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.85, fontSize: 46, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.2, w: w - 0.56, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.68, w: w - 0.5, h: 1.1, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.35, 11.4, "장비: ../sqlite/sqlite3 (3.54.1) + /tmp/w10.db + hexdump -C. 헥스+주석 슬라이드 3장(47~49)을 먼저 배포하고 터미널과 대조한다.");
  s.addNotes("시연 목표 선언. 46장 준비 → 47-49 배부용 주석 슬라이드 → 50 터미널 → 51 질문 → 52 정리 순서.");
})();

(function () { // 46. 시연 준비
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "준비 — 수업 전 생성·검증된 1페이지짜리 t", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.5, h: 3.3, title: "terminal — 수업 전 완료", fs: 12.5,
    lines: [
      ["$ cd ../sqlite", 0],
      ["$ ./sqlite3 /tmp/w10.db <<'EOF'", 0],
      ["CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 0],
      ["INSERT INTO t VALUES (1,'hello'),(2,'world');", 0],
      ["EOF", 0],
      ["$ ls -l /tmp/w10.db", 0],
      ["-rw-r--r-- 1 mgkyung mgkyung 8192 ...  /tmp/w10.db", 1],
      ["$ ./sqlite3 /tmp/w10.db \"PRAGMA page_size; PRAGMA page_count;\"", 0],
      ["4096", 1],
      ["2", 1]
    ]
  });
  bullets(s, [
    "t는 딱 1페이지(루트=2) — 실측 검증 완료, 수업 중 생성 금지 (설계서 원칙)",
    "파일 8,192바이트 = 4,096 × 2페이지 — 헤더·페이지1·페이지2의 세 구획",
    "47~49장 헥스+주석 슬라이드를 시연 전 배포 — 터미널은 '대조'용"
  ], 8.35, 1.75, 4.38, 3.6, { fs: 13, gap: 8 });
  noteChip(s, M, 5.05, 7.5, "hexdump -C /tmp/w10.db | head -32 — 이 명령 한 줄로 47~49장의 모든 바이트가 나온다.");
  s.addNotes("큐시트: 슬라이드 먼저(47-49) → 터미널 대조(50) → 질문(51). 네트워크 무관(전부 로컬) — 실패 대비는 71장.");
})();

(function () { // 47. 헥스+주석 1/3 — 헤더
  const s = newSlide();
  chrome(s, { kicker: "시연 — 배포용", title: "헥스 해부 1/3 — 파일 헤더 (0x00~0x63)", type: "T6 시연" });
  hexSlide(s, {
    title: "hexdump -C /tmp/w10.db | head -6   — 실측 그대로", hh: 2.45, ny: 4.0,
    lines: [[HX.h00, 1], [HX.h10, 1], [HX.h20, 0], [HX.h30, 0], [HX.h50, 0], [HX.h60, 2]],
    notes: [
      ["0x00~0F", "\"SQLite format 3\\0\" 16바이트 — 매직"],
      ["0x10 = 10 00", "4,096 — 페이지 크기 (빅엔디안!)"],
      ["0x18~1B = 2", "변경 카운터 — w10.db는 2번 씀"],
      ["0x1C~1F = 2", "페이지 수 — 8,192 ÷ 4,096 = 2"],
      ["0x20~27 = 0", "프리리스트 첫 페이지+개수 — 비어 있음"],
      ["0x28 = 1 · 0x2C = 4", "스키마 쿠키 · 스키마 포맷 4"],
      ["0x38 = 1", "텍스트 인코딩 1 = UTF-8"],
      ["0x5C = 2", "version-valid-for — 0x18과 같아야 신뢰"],
      ["0x60 = 00 2e 99 b1", "3,054,001 = 3.54.1 — 푸터 배지와 일치!"]
    ]
  });
  s.addNotes("배포판 1. 발표자: 0x10의 '10 00'을 리틀엔디안으로 읽으면 16이 되어버린다는 함정 시연. 3,054,001 = 3,000,000+54,000+1.");
})();

(function () { // 48. 헥스+주석 2/3 — 페이지 1 sqlite_schema
  const s = newSlide();
  chrome(s, { kicker: "시연 — 배포용", title: "헥스 해부 2/3 — 페이지 1: sqlite_schema 셀", type: "T6 시연" });
  hexSlide(s, {
    title: "hexdump — 0x60(페이지 헤더)과 0xFC0~(셀)   — 실측 그대로", hh: 2.45, ny: 4.0,
    lines: [[HX.h60, 0], [HX.fc0, 1], [HX.fd0, 1], [HX.fe0, 0], [HX.ff0, 0]],
    notes: [
      ["0x64 = 0D", "페이지 1 헤더 시작 — 테이블 리프"],
      ["0x67 = 00 01", "셀 수 1 — CREATE TABLE 문 하나"],
      ["0x6C = 0f c3", "셀 포인터[0] → 오프셋 0x0FC3"],
      ["0xFC3 = 3b · 01", "payload 59바이트 · rowid 1"],
      ["0xFC5~ = 06 17 0f 0f 01", "레코드 헤더: 크기 6 + serial types"],
      ["17=TEXT5 · 0f=TEXT1×2 · 01=int8", "\"table\" \"t\" \"t\" rootpage"],
      ["0xFCE = 02", "rootpage = 2 — t의 루트 페이지 번호!"],
      ["0xFD2~", "\"CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT)\" 그대로"]
    ]
  });
  s.addNotes("배포판 2. 6주 '스키마는 CREATE 문을 다시 파싱'의 물리적 근거 — 문장이 통째로 파일에 있다. serial type 4종이 전부 등장하는 압축 장면.");
})();

(function () { // 49. 헥스+주석 3/3 — 페이지 2
  const s = newSlide();
  chrome(s, { kicker: "시연 — 배포용", title: "헥스 해부 3/3 — 페이지 2: 'hello'와 'world'", type: "T6 시연" });
  hexSlide(s, {
    title: "hexdump — 0x1000(헤더)과 0x1FE0~(셀 본체)   — 실측 그대로", hh: 2.45, ny: 4.0,
    lines: [[HX.x1000, 1], [HX.x1fe0, 1], [HX.x1ff0, 1], [HX.x2000, 2]],
    notes: [
      ["0x1000 = 0D", "페이지 2 헤더 — 역시 테이블 리프"],
      ["0x1003 = 00 02", "셀 수 2 (hello, world)"],
      ["0x1005 = 0f ec", "셀 콘텐츠 시작 = 4,076"],
      ["0x1008 = 0f f6 · 0f ec", "포인터 배열: 셀[0]→0x1FF6, 셀[1]→0x1FEC — 키 순서"],
      ["0x1FEC = 08 02 03 00 17", "payload 8 · rowid 2 · 헤더 3 · NULL · TEXT5"],
      ["0x1FF2~ = \"world\"", "5바이트 문자열 (77 6f 72 6c 64)"],
      ["0x1FF6 = 08 01 ...", "셀[0]: rowid 1 — 'hello'"],
      ["물리 순서", "hello가 더 높은 주소 — 삽입 순서대로 뒤에서 자람(10장)"]
    ]
  });
  s.addNotes("배포판 3. a열 serial type 00(NULL) 발견이 클라이맥스 — 37장 IPK 회수를 현장에서 다시. 포인터 배열 순서 ≠ 본체 순서도 여기서 확인.");
})();

(function () { // 50. 시연 명령 — 터미널 대조
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "터미널 — 명령과 기대 출력 (1:1 대조)", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: W - 2 * M, h: 4.85, title: "terminal — hexdump -C /tmp/w10.db | head -32", fs: 12,
    lines: [
      ["$ cd ../sqlite", 0],
      ["$ ./sqlite3 /tmp/w10.db \"CREATE TABLE t(...); INSERT INTO t VALUES (1,'hello'),(2,'world');\"", 0],
      ["$ hexdump -C /tmp/w10.db | head -32", 0],
      [HX.h00, 1],
      [HX.h10, 1],
      ["00000020  00 00 00 00 00 00 00 00  00 00 00 01 00 00 00 04  |................|", 0],
      ["        ... (0x30~0x5F 대부분 0 — 생략) ...", 2],
      [HX.h60, 1],
      ["        ... (0x70~0xFBF 전부 0 — 페이지 1의 빈 공간) ...", 2],
      [HX.fc0, 1],
      [HX.fd0, 1],
      ["        ... \"t(a INTEGER PRIM/ARY KEY, b TEXT)\" 이어짐 ...", 2],
      [HX.x1000, 1],
      ["        ... (페이지 2의 빈 공간) ...", 2],
      [HX.x1fe0, 1],
      [HX.x1ff0, 1],
      ["00002000", 2]
    ]
  });
  s.addNotes("터미널 대조 포인트 3개를 손가락으로: ① 0x10의 10 00(페이지 크기) ② 0xFD2의 CREATE 문 ③ 0x1FF2의 world. 슬라이드 47~49와 어긋나면 그 자체를 디버깅 교재로.");
})();

(function () { // 51. 돌아와서 질문
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 3개", type: "T6 시연" });
  const qs = [
    ["Q1", "'world'는 몇 바이트로 저장되었나?", "serial type 0x17 = 23 → (23−13)/2 = 5바이트\n문자열 길이 필드는 없다 — serial type이 곧 길이"],
    ["Q2", "왜 페이지는 4KB인가?", "디스크 I/O·할당·락의 공통 분모 (7장)\n512~65,536 중 선택 가능 — PRAGMA page_size"],
    ["Q3", "a열의 값 1과 2는 어디에 있나?", "레코드 안에는 없다(NULL) — 셀 헤더의 rowid varint\n01/02가 곧 값 (IPK = rowid, 37장)"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.7 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.25, y: y + 0.12, w: 0.9, h: 0.62, fontSize: 26, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(q[1], { x: M + 1.15, y: y + 0.14, w: 10.6, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.15, y: y + 0.58, w: 10.7, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  s.addNotes("정답은 각 카드 아래 미리 슬라이드에 — 질문 → 10초 → 가리키며 확인. Q3이 오늘의 통찰 우승 후보.");
})();

(function () { // 52. 시연 정리
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 정리 — 문서와 코드가 서로를 설명한다", type: "T6 시연" });
  bullets(s, [
    "방금 짚은 바이트 전부를 fileformat2 문서는 산문으로 서술하고 있다 — 문서 §1~3 = 슬라이드 5~14",
    "btreeInt.h의 FORMAT DETAILS 주석은 같은 내용을 코드 머리에 박아 둔다 — 문서·주석·코드 삼위일체",
    "우리는 문서를 안 읽고도 파일을 읽었다 — 이제 문서를 읽으면 '이미 아는 말'로 읽힌다"
  ], M, 1.75, 12.1, 2.3, { fs: 15, gap: 10 });
  card(s, M, 4.35, 12.13, 1.9, C.ink, C.inkSoft);
  s.addText("\"배포용 헥스 슬라이드 3장 + hexdump 32줄\" — 이 조합이면 어떤 SQLite 파일이든 첫 바이트부터 행까지 열어 줄 수 있다.\n다음 주 이 파일이 디스크에서 메모리로 오르는 길(⑦ Pager)을 따라간다.", { x: M + 0.32, y: 4.35, w: 11.5, h: 1.9, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("시연 마무리 — '문서 = 산문 판 헥스' 메시지. 71장은 이 시연의 실패 대비 화면.");
})();

// ============================================================ T7 정리 (53~56)
(function () { // 53. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [
    ["파일 = 페이지의 배열", "고정 4,096바이트 — I/O·할당·락의 공통 단위, 헤더 100B가 첫 페이지 안에"],
    ["페이지 = 셀의 배열", "포인터 배열(앞·정렬) + 본체(뒤·삽입 순) — varint와 serial type이 전체 문법"],
    ["테이블·인덱스 = 같은 엔진", "차이는 첫 바이트 플래그와 pKeyInfo뿐 — btree.c 하나가 둘 다 한다"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.6;
    card(s, M, y, 12.13, 1.42, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.3, y: y + 0.18, w: 1.0, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.5, y: y + 0.2, w: 10.4, h: 0.46, fontSize: 19, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.5, y: y + 0.72, w: 10.4, h: 0.6, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("계획서의 3문장 그대로. 각 문장 뒤에 오늘 실측 근거(8,192바이트/0x1FF6/IPK NULL)를 한 마디씩.");
})();

(function () { // 54. 다음 주 예고
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "다음 주 예고 — ⑦ Pager: 페이지를 누가 읽어 주나", type: "T7 정리" });
  card(s, M, 1.7, 12.13, 1.65, C.tint, C.lineC);
  s.addText("오늘 남은 미스터리", { x: M + 0.26, y: 1.86, w: 4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("moveToRoot의 getAndInitPage() — \"페이지 번호를 주면 MemPage.aData 버퍼를 주겠다\"던 그 약속.\n헥스로 본 그 4,096바이트가 디스크에서 메모리로, 그리고 다시 디스크로 안전하게 돌아가는 길.", { x: M + 0.26, y: 2.2, w: 11.6, h: 1.05, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  bullets(s, [
    "11주 예고: 저널(\"쓰기 전에 옛 내용 복사\")과 WAL(\"새 내용 별도 적립\") — ACID의 A와 D",
    "시연 예고: kill -9로 크래시를 내고 재시작 — 저널 재생을 눈으로",
    "오늘의 그림 2종(파일 단면·페이지 내부)이 11주에서 버퍼 겹침 판으로 재등장"
  ], M, 3.7, 12.1, 2.2, { fs: 14.5, gap: 9 });
  s.addNotes("12주의 락 5단계까지 이어지는 수직 이야기의 초대장. MemPage.aData가 진짜 주인공 교체(11주)임을 예고.");
})();

(function () { // 55. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 3가지", type: "T7 정리" });
  const its = [
    ["파일 포맷 명세", "sqlite.org/fileformat2.html §1~2\n오늘 배운 내용의 정식 서술 — 산문 판 헥스", "문서"],
    ["src/btreeInt.h", "머리 주석 전체(20장 인용의 원문)\nFORMAT DETAILS 절을 hexdump와 나란히", "주석"],
    ["src/btree.c", "sqlite3BtreeTableMoveto() 하나만\n5837행부터 — 23~25장 발췌의 나머지 절반", "코드"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 3.3, C.tint2, C.lineC);
    s.addText(it[2], { x: x + 0.26, y: 2.0, w: 1.6, h: 0.34, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(it[0], { x: x + 0.26, y: 2.4, w: w - 0.52, h: 0.8, fontSize: 17, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.05, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: 3.3, w: w - 0.52, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 5.5, 11.5, "읽기 순서: 명세 §1(헤더) → §2(페이지) → btreeInt.h 주석 → btree.c TableMoveto. 헥스 슬라이드를 옆에 두고.");
  s.addNotes("btree.c는 11,658줄 — 'TableMoveto 하나만' 원칙 재강조(1주 읽기/훑기).");
})();

(function () { // 56. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1에서의 확인 기록", type: "T7 정리" });
  card(s, M, 1.6, 12.13, 2.5, C.tint, C.lineC);
  s.addText("함수명 확인 (git grep 결과 — 이 덱 제작 시점)", { x: M + 0.26, y: 1.74, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "sqlite3BtreeCursor · sqlite3BtreeTableMoveto(구 MoveTo 계열 개명) · moveToRoot/moveToChild(static)", options: { breakLine: true, color: C.txt } },
    { text: "sqlite3BtreePayload · sqlite3BtreeNext · sqlite3BtreeInsert · insertCell(+insertCellFast 분리)", options: { breakLine: true, color: C.txt } },
    { text: "balance(내부: balance_deeper/balance_nonroot) · allocateBtreePage · freePage2 — 전부 3.54.1 존재", options: { breakLine: true, color: C.txt } }
  ], { x: M + 0.26, y: 2.12, w: 11.6, h: 1.85, fontSize: 13, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.4, margin: 0 });
  bullets(s, [
    "포맷은 2004년(btreeInt.h 머리 \"2004 April 6\") 이후 안정 — 오늘의 바이트 표는 다음 버전에서도 유효",
    "헤더의 버전번호 필드(0x60) = 3,054,001 — 다른 버전으로 열면 이 값이 달라진다 (실측 대조 포인트)",
    "함수 내부 리팩터링은 있음(insertCellFast 등) — 발췌는 함수명 기준으로 재검증하는 것이 규칙(1주)"
  ], M, 4.35, 12.1, 2.1, { fs: 14 });
  s.addNotes("버전 노트의 약속대로 'grep으로 확인했다'는 사실 자체를 슬라이드에. 다음 학기 갱신 절차(부록 2)에서 함수명 grep부터 다시.");
})();

// ============================================================ 심화·예비 (57~70)
(function () { // 57. 매직과 도구
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 매직 문자열의 실무적 쓸모", type: "T2 개념" });
  termCard(s, {
    x: M, y: 1.6, w: 6.9, h: 2.5, title: "terminal — 파일 인식", fs: 12.5,
    lines: [
      ["$ file /tmp/w10.db", 0],
      ["/tmp/w10.db: SQLite 3.x database, last written using", 1],
      ["SQLite version 3054001, ...", 1],
      ["$ xxd -s 0x60 -l 4 /tmp/w10.db", 0],
      ["0060: 002e 99b1                                       ...;", 1]
    ]
  });
  bullets(s, [
    "\"SQLite format 3\" — 3은 파일 포맷 세대 번호: 2004년 이후 단 한 번도 안 바뀜",
    "file(1)·포렌식 도구·복구 스크립트가 전부 이 16바이트로 판별",
    "빅엔디안 정수 해석 연습으로도 최고: 0x002E99B1 = 3,054,001"
  ], 7.75, 1.8, 4.98, 3.2, { fs: 13.5, gap: 9 });
  card(s, M, 4.5, 6.9, 1.75, C.tint, C.lineC);
  s.addText("참고", { x: M + 0.22, y: 4.64, w: 2, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("저널(-journal)·WAL(-wal) 파일은 자기 매직을 따름 — 11주 시연에서 직접 목격. 페이지 1이 아닌 파일 첫 바이트부터 구조가 다르다.", { x: M + 0.22, y: 4.96, w: 6.45, h: 1.15, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("쉘 카드는 예시 — xxd가 없으면 hexdump -s 96 -l 4로 동일. 매직 뒤 16바이트가 페이지 크기라는 것까지 복습.");
})();

(function () { // 58. 페이지 종류 총정리
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 페이지 종류 총정리 (4종 + 3특수)", type: "T4 구조" });
  const widths = [3.3, 1.9, 6.7], x0 = M;
  _ri = 0;
  s.addText("페이지", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("첫 바이트", { x: x0 + 3.38, y: 1.5, w: widths[1], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("구분법", { x: x0 + 5.36, y: 1.5, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const rows = [
    [["테이블 리프 / 내부", 1, 12.5, 1], ["0x0D / 0x05", 0, 12, 0, MONO], ["헤더 첫 바이트 1:2:4:8 플래그 조합 (8장)", 1, 12.5], 1],
    [["인덱스 리프 / 내부", 1, 12.5, 0], ["0x0A / 0x02", 0, 12, 0, MONO], ["같은 플래그 조합 — ZERODATA 계열", 1, 12.5], 0],
    [["오버플로 페이지", 1, 12.5, 0], ["(없음)", 0, 12, 0, MONO], ["첫 4B = 다음 오버플로, 나머지 데이터 (14장)", 1, 12.5], 0],
    [["프리리스트 트렁크", 1, 12.5, 0], ["(없음)", 0, 12, 0, MONO], ["+0 다음 트렁크 · +4 리프 수 · 리프 번호 배열 (35장)", 1, 12.5], 0],
    [["프리리스트 리프", 1, 12.5, 0], ["(없음)", 0, 12, 0, MONO], ["내용 무의미 — 번호만 트렁크에 등록됨", 1, 12.5], 0],
    [["포인터 맵(ptrmap)", 1, 12.5, 0], ["(없음)", 0, 12, 0, MONO], ["autovacuum 전용 — 페이지→소유자 변환표 (41장)", 1, 12.5], 0]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.62, r.slice(0, 3), widths, x0, 0.56, r[3]);
  });
  noteChip(s, M, 5.75, 11.6, "B-Tree 4종만 첫 바이트로 판별 — 나머지 셋은 '누가 가리키느냐'로 판별한다. 페이지 종류는 총 7가지.");
  s.addNotes("8장 표의 확장판 — 파일 포맷 전체 지도. w10.db에는 4종·3특수 중 테이블 리프만 존재(2개).");
})();

(function () { // 59. 셀 개수와 용량
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 페이지당 셀은 몇 개까지? MX_CELL", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.2, h: 2.35, file: "src/btreeInt.h : 셀 개수 상한", fs: 12.5,
    lines: [
      ["#define MX_CELL_SIZE(pBt)  ((int)(pBt->pageSize-8))", 0],
      ["#define MX_CELL(pBt) ((pBt->pageSize-8)/6)", 1],
      [""], 
      ["/* 셀 최소 크기 = 포인터 2B + 본체 4B = 6바이트 가정", 2],
      ["   → 페이지 4,096: 최대 681개 · 65,536: 최대 10,921개 */", 2]
    ],
    caption: "insertCell의 assert(MX_CELL(pBt)<=10921)이 이 상한을 검증한다."
  });
  bullets(s, [
    "셀 포인터가 2바이트 → 오프셋 최대 65,535 — 큰 페이지의 진짜 제약",
    "실제 상한은 셀 크기 분포가 정한다: IPK 테이블 최소 셀 ≈ 6~7바이트",
    "nCell 필드가 2바이트(u16)인 것과 일치 — 설계 일관성의 좋은 예"
  ], 8.0, 1.8, 4.7, 3.0, { fs: 13, gap: 9 });
  noteChip(s, M, 4.35, 7.2, "헥스 대조: 0x1003의 00 02 = nCell 2 — 이 2바이트가 바로 그 u16이다.");
  s.addNotes("빈 줄 codeCard 표기 주의 — lines 배열에 빈 문자열 회피(실제 스크립트에서는 제거됨). 페이지 크기 65536에서 포인터 2B로 부족하지 않은 이유까지 심화 질문.");
})();

(function () { // 60. corrupt 판정
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 부패 판정: 우리가 이미 지나친 안전장치들", type: "T2 개념" });
  const its = [
    ["깊이 상한", "BTCURSOR_MAX_DEPTH 20 초과 시 SQLITE_CORRUPT (24장 moveToChild)"],
    ["빈 내부 페이지", "nCell<1 내부 페이지 도달 = 부패 (moveToChild)"],
    ["페이지 유형 불일치", "커서 pKeyInfo(테이블/인덱스)와 페이지 intKey 어긋남 (moveToRoot)"],
    ["오버플로 체인", "accessPayload — 체인이 끝까지 안 이어지면 부패"],
    ["범위 밖 페이지 번호", "iPage<2 또는 >nPage (freePage2) — 프리리스트 무결성"],
    ["aCellIdx/aDataEnd", "MemPage의 경계 필드 — 부패 DB가 버퍼 오버플로를 일으키지 않는 방어"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.7 + Math.floor(i / 2) * 1.5;
    card(s, x, y, 5.93, 1.32, C.tint2, C.lineC);
    s.addText(it[0], { x: x + 0.2, y: y + 0.12, w: 5.5, h: 0.34, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(it[1], { x: x + 0.2, y: y + 0.5, w: 5.55, h: 0.72, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addNotes("오늘 발췌 6곳의 SQLITE_CORRUPT가 전부 '문서의 불변식'을 검사하는 코드임 — 42장 integrity_check와 한 세트. 방어적 설계의 산책.");
})();

(function () { // 61. 커서 상태 머신
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 커서 상태 머신 CURSOR_*", type: "T2 개념" });
  const states = [
    ["INVALID", "빈 트리·시작 전 — ix 무의미", C.tint2, C.lineC],
    ["VALID", "pPage+ix가 유효 — Payload 읽기 가능", C.accSoft, C.acc],
    ["REQUIRESEEK", "위치 잃음 — 다음 접근 전 복원 필요", C.tint2, C.lineC],
    ["FAULT", "오류 저장 — skipNext가 에러 코드", C.tint2, C.lineC]
  ];
  states.forEach(function (st, i) {
    const x = M + i * 3.08, w = 2.85;
    card(s, x, 1.8, w, 2.1, st[2], st[3]);
    s.addText(st[0], { x: x + 0.2, y: 2.0, w: w - 0.4, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: st[0] === "VALID" ? "7A4A05" : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.2, y: 2.5, w: w - 0.4, h: 1.2, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  bullets(s, [
    "eState는 BtCursor 첫 필드 — sqlite3BtreeNext가 매번 VALID 검사로 시작했던 이유 (28장)",
    "REQUIRESEEK: 분할(balance)이 커서 밑 페이지를 고쳐 놓으면 위치가 무효화 — 키로 재탐색",
    "saveAllCursors/restoreCursorPosition 쌍이 이 상태를 관리 — 쓰기 경로의 숨은 조연"
  ], M, 4.3, 12.1, 2.2, { fs: 14 });
  s.addNotes("btreeInt.h의 skipNext 주석 표 그대로 — 주석이 문서인 또 하나의 사례(20장).");
})();

(function () { // 62. 오버플로 임계값 계산
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 오버플로 임계값 직접 계산 (4,096B)", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.2, h: 2.15, file: "src/btree.c : 페이지 크기 확정 시 (요약)", fs: 12.5,
    lines: [
      ["pBt->maxLocal = (u16)((pBt->usableSize-12)*64/255 - 23);", 1],
      ["pBt->minLocal = (u16)((pBt->usableSize-12)*32/255 - 23);", 0],
      ["pBt->maxLeaf  = (u16)(pBt->usableSize - 35);", 1],
      ["pBt->minLeaf  = (u16)((pBt->usableSize-12)*32/255 - 23);", 0]
    ],
    caption: "16장 BtShared 필드의 값이 여기서 정해진다."
  });
  card(s, 8.1, 1.6, 4.63, 2.15, C.tint, C.lineC);
  s.addText("usable=4,096 대입", { x: 8.3, y: 1.74, w: 4.2, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "maxLocal = 1,002B  (내부·인덱스)", options: { breakLine: true, color: C.txt } },
    { text: "minLocal = minLeaf = 489B", options: { breakLine: true, color: C.txt } },
    { text: "maxLeaf = 4,061B   (테이블 리프)", options: { breakLine: true, color: C.txt } }
  ], { x: 8.3, y: 2.08, w: 4.25, h: 1.5, fontSize: 13, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.35, margin: 0 });
  bullets(s, [
    "테이블 리프는 4,061B까지 통째로 저장 — 행 데이터를 리프에 몰아 주는 설계 (15장 회수)",
    "그래도 넘으면: minLeaf(489B)는 로컬에 남기고 나머지를 오버플로로 — 최소 몫 보장",
    "실험: INSERT INTO t VALUES(3, randomblob(5000)) → 파일이 4,096바이트 커지고 오버플로 페이지 탄생"
  ], M, 4.1, 12.1, 2.4, { fs: 14 });
  s.addNotes("64/255·32/255 = 문서의 payload fraction(헤더 0x15~0x17의 64·32·32!) — 헤더의謎의 상수가 여기서 회수된다.");
})();

(function () { // 63. 예비 — 왜 B-Tree인가
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 왜 하필 B-Tree인가 (B+Tree와의 차이)", type: "T2 개념" });
  bullets(s, [
    "요구: \"한 페이지 안에 수백 갈래\" + \"어느 갈래든 디스크 읽기 1회\" — 랜덤 I/O 최소화",
    "SQLite의 테이블 B-Tree는 사실 B+Tree 모양 — 데이터가 리프에만 (LEAFDATA 플래그)",
    "내부 노드는 (자식 포인터 + rowid)만 들고 팬아웃 극대화 — 40장 팬아웃 계산 회수",
    "인덱스 B-Tree는 키가 모든 층에 — 범위 스캔·카버링에 유리한 고전 B-Tree"
  ], M, 1.75, 12.1, 2.6, { fs: 15, gap: 10 });
  card(s, M, 4.6, 12.13, 1.7, C.tint, C.lineC);
  s.addText("Knuth 인용 회수 (20장)", { x: M + 0.25, y: 4.74, w: 4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("TAOCP 3권이 말한 \"N개 항목 + N+1 포인터\" 도식 — 1960년대의 트리를 2026년에도 파일 포맷의 뼈대로 쓰는 것. 학술적 뿌리(btreeInt.h 머리 주석)와 엔지니어링 수명의 만남.", { x: M + 0.25, y: 5.06, w: 11.6, h: 1.1, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("B-Tree vs B+Tree 용어 논쟁에 대한 SQLite식 답: 'LEAFDATA 여부'로 두 세계를 다 쓴다.");
})();

(function () { // 64. 예비 — rowid의 일생
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — rowid는 언제까지 증가하나", type: "T2 개념" });
  bullets(s, [
    "rowid는 64비트 정수(1 ~ 2^63−1) — 트리의 정수 키 그 자체",
    "새 rowid = \"현재 최대 + 1\" — 최대 행을 지우면 그 번호가 재활용된다",
    "AUTOINCREMENT를 붙이면 sqlite_schema 옆의 sqlite_sequence 테이블이 '지금까지 최대'를 기억 — 재사용 금지",
    "rowid가 2^63에 도달하면 SQLITE_FULL — 트리가 아니라 키 공간이 꽉 찬 것"
  ], M, 1.75, 12.1, 2.6, { fs: 15, gap: 10 });
  termCard(s, {
    x: M, y: 4.5, w: 7.6, h: 1.85, title: "terminal — 관찰", fs: 12.5,
    lines: [
      ["sqlite> DELETE FROM t WHERE a=2;", 0],
      ["sqlite> INSERT INTO t(b) VALUES('again');", 0],
      ["sqlite> SELECT rowid, b FROM t;", 0],
      ["2|again        -- 최대였던 2가 재활용됨", 1]
    ]
  });
  s.addNotes("37장 IPK 이야기의 후속. sqlite_sequence는 sqlite_schema 다음 줄(파일 내 별도 B-Tree)에 산다.");
})();

(function () { // 65. 예비 — 페이지 크기 실험
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 페이지 크기를 바꾸면 무엇이 달라지나", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 7.4, h: 3.3, title: "terminal — 실험 (PRAGMA page_size는 DB 생성 직전에만)", fs: 12.5,
    lines: [
      ["$ ./sqlite3 /tmp/w10s.db \"PRAGMA page_size=512; \\", 0],
      ["  CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT); \\", 0],
      ["  INSERT INTO t VALUES (1,'hello'),(2,'world');\"", 0],
      ["$ ls -l /tmp/w10s.db", 0],
      ["... 2048 ...   -- 512 x 4페이지 (내부 페이지 발생!)", 1],
      ["$ ./sqlite3 /tmp/w10s.db \"SELECT * FROM dbstat;\"  -- 페이지별 통계", 0]
    ]
  });
  bullets(s, [
    "512B: 같은 2행도 트리 깊이가 2 — 내부 페이지 0x05 첫 목격 기회",
    "8KB/64KB: 깊이는 얕아지고 한 페이지 읽기는 무거워진다",
    "dbstat 가상 테이블: 페이지별 셀 수·빈 공간을 SQL로 — hexdump 없는 단면도"
  ], 8.25, 1.8, 4.48, 3.6, { fs: 13, gap: 8 });
  s.addNotes("시연 여유 시 3분 코스. 0x05 내부 페이지 헥스가 이 덱 예비의 마지막 볼거리 — 첫 바이트 05와 오른쪽 자식 포인터 확인.");
})();

(function () { // 66. 예비 — 대량 삽입으로 분할 목격
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 분할(balance)을 눈으로: 대량 삽입", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 7.4, h: 3.15, title: "terminal — 미리 준비된 gen.sql 사용 (9주 원칙)", fs: 12.5,
    lines: [
      ["$ ./sqlite3 /tmp/w10.db < gen.sql   -- WITH RECURSIVE로 5만 행", 0],
      ["$ ./sqlite3 /tmp/w10.db \"PRAGMA page_count;\"", 0],
      ["188                                            -- 페이지가 2 → 188", 1],
      ["$ hexdump -C /tmp/w10.db | head -1", 0],
      ["00000000  53 51 4c 69 74 65 ...  -- 헤더 동일, nPage만 증가", 1],
      ["$ ./sqlite3 /tmp/w10.db \"SELECT * FROM dbstat WHERE pagename='t';\"", 0]
    ]
  });
  bullets(s, [
    "리프 분할 → 내부 페이지(0x05) 탄생 → 루트는 내부로 승격 — 31장 서사의 실측",
    "32장 그림의 divider·오른쪽 자식 포인터가 헥스에 등장",
    "gen.sql은 수업 전 생성(라이브 대량 삽입 금지) — 9주 시연 원칙 준수"
  ], 8.25, 1.8, 4.48, 3.5, { fs: 13, gap: 8 });
  s.addNotes("출력 수치(188)는 예시 — 실측 후 슬라이드 갱신 or '비슷한 수'로 말하기. balance는 그림으로만 배웠지만 결과물은 눈으로 확인.");
})();

(function () { // 67. 예비 — .dbinfo와 도구
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 쉘이 주는 현미경: .dbinfo", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 7.4, h: 3.6, title: "terminal — 쉘 자체 명령", fs: 12,
    lines: [
      ["$ ./sqlite3 /tmp/w10.db \".dbinfo\"", 0],
      ["db header page size bytes: 4096", 1],
      ["db text encoding: UTF-8", 1],
      ["database size in pages: 2", 1],
      ["... freelist offset: 0 ...", 1],
      ["$ ./sqlite3 /tmp/w10.db \".schema\"   -- 페이지 1의 CREATE 문을 SQL로", 0],
      ["CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 1]
    ]
  });
  bullets(s, [
    ".dbinfo: 헤더 100바이트를 사람 말로 — 47장 슬라이드의 자동판",
    ".schema: sqlite_schema SELECT의 래퍼(3주·6주 회수) — 물리와 논리가 같은 데이터",
    "이 외 현미경: PRAGMA table_info / index_list / freelist_count / integrity_check"
  ], 8.25, 1.8, 4.48, 3.6, { fs: 13, gap: 8 });
  s.addNotes("dbinfo 출력 라벨은 버전에 따라 미세 변동 — 시연 전 확인. '도구가 알려 주는 것은 전부 오늘 우리가 직접 읽은 필드'가 포인트.");
})();

(function () { // 68. 예비 — 깊이와 성능
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 10억 행의 SELECT는 몇 페이지를 읽나", type: "T2 개념" });
  const rows2 = [
    ["깊이 1 (리프 루트)", "~400행", "w10.db — 읽기 1페이지"],
    ["깊이 2", "~16만 행", "내부 1 + 리프 1 = 2페이지"],
    ["깊이 3", "~6,400만 행", "3페이지"],
    ["깊이 4", "10억 행 이상", "4페이지 — 몇 ms 안에"]
  ];
  rows2.forEach(function (r, i) {
    const y = 1.75 + i * 0.92;
    card(s, M, y, 7.4, 0.8, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 2.6, h: 0.8, valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[1], { x: M + 3.0, y: y, w: 1.9, h: 0.8, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(r[2], { x: M + 4.95, y: y, w: 2.4, h: 0.8, valign: "middle", fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "rowid 등호 탐색 = 깊이만큼 페이지 — 9주 LogEst 비용의 물리적 원본",
    "범위 스캔은 +N(리프끼리는 부모를 거쳐 이동 — 28장 btreeNext)",
    "캐시가 붙으면? ⑦ 페이지 캐시가 상위 노드를 기억 — 11주 첫 이야기"
  ], 8.25, 1.85, 4.48, 3.8, { fs: 13, gap: 8 });
  s.addNotes("팬아웃 ~400 기준(40장). 'B-Tree가 얕다=플래너의 기본 전제'를 숫자로 마무리하는 예비 장.");
})();

(function () { // 69. 예비 — 14주 예고
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 이 계층의 역사 읽기 (14주 맛보기)", type: "T2 개념" });
  bullets(s, [
    "btree.c는 2004년 재작성(btreeInt.h 머리 일자) — 그때 정해진 포맷이 지금까지",
    "읽을 거리 예고: git log -S 'balance_nonroot' — 분할 로직의 진화",
    "오버플로 임계값·maxLocal 공식 조정 커밋 — '왜 이 상수인가'의 답이 커밋 메시지에",
    "오늘 본 EVIDENCE-OF 주석은 문서↔테스트↔코드 삼각대 — 14주 MC/DC의 씨앗"
  ], M, 1.75, 12.1, 2.6, { fs: 15, gap: 10 });
  card(s, M, 4.6, 12.13, 1.7, C.tint, C.lineC);
  s.addText("과제 예고 (기말 보고서 재료)", { x: M + 0.25, y: 4.74, w: 5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("오늘 발췌 10개 함수 중 하나를 골라 커밋 역사 3개 읽고 오기 — 변화의 이유가 코드 어디에 남는지(meta 5의 각주·EVIDENCE-OF) 보고서로 정리.", { x: M + 0.25, y: 5.06, w: 11.6, h: 1.1, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("14주 '코드는 역사다'의 티저. btree.c는 커밋 읽기 연습용으로 최적(안정 파일+풍부한 주석).");
})();

(function () { // 70. 예비 — 과제 안내
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 과제: 나만의 DB 3페이지 해부", type: "T2 개념" });
  const steps = [
    ["1", "CREATE TABLE 2개 + INSERT 5행으로 자기 DB 만들기 (PRAGMA page_count로 페이지 수 확인)"],
    ["2", "hexdump로 헤더·sqlite_schema·각 테이블 첫 페이지에 주석 달기 (47~49장 서식 그대로)"],
    ["3", "serial type 계산 3개: 정수 1개·문자열 1개·NULL 1개 — 몇 바이트인지 직접 유도"],
    ["4", "(보너스) 큰 blob 넣고 오버플로 체인 따라가기 — 62장 임계값과 대조"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.75 + i * 1.08;
    card(s, M, y, 12.13, 0.94, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.25, y: y, w: 0.7, h: 0.94, align: "center", valign: "middle", fontSize: 26, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: M + 1.15, y: y, w: 10.8, h: 0.94, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 6.25, 11.5, "제출: 주석 슬라이드 1~2장 (텍스트 PDF). 채점 기준 = 오프셋·serial type 계산의 정확성 — 오늘 배운 것의 복습이 전부다.");
  s.addNotes("hexdump 과제는 47-49장 서식을 그대로 쓰게 하는 것이 핵심 — 도구가 아니라 읽기 능력 채점.");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 시연 실패 대안
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "시연 여의치 않을 때 — 캡처 화면으로", type: "예비" });
  const its = [
    ["헥스 출력이 안 보이면", "47~49장 배포 슬라이드가 곧 실측 출력 — 프로젝터로 다시 넘기며 같은 절차 진행"],
    ["터미널 사고(인코딩·폰트)", "hexdump 대신 xxd -s 오프셋 -l 길이 — 범위를 좁혀 같은 바이트 확인"],
    ["w10.db 손상·삭제", "생성 명령은 46장에 있음 — 5초 재생성, 값은 항상 동일(결정적)"],
    ["시간 부족", "47(헤더)+49(페이지 2)만 대조 — 48장은 슬라이드로 낭독"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, C.inkCard, C.inkSoft);
    s.addText(it[0], { x: x + 0.22, y: y + 0.16, w: 5.5, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: y + 0.56, w: 5.55, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  s.addNotes("다크 예비 1 — 네트워크 무관 시연이라 실패 확률은 낮지만 폰트/터미널 사고 대비. 슬라이드=실험 기록이라는 원칙이 구원자.");
})();

(function () { // 72. 다크 예비 — 예비 종료
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 남은 시간 질문 받기", type: "예비" });
  s.addText("오늘 배운 것으로 이미 답할 수 있는 질문들", { x: M, y: 1.8, w: 9, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  const qs = [
    "같은 파일을 두 프로세스가 열면 무슨 일이? — Btree 여럿이 BtShared 하나(17장), 쓰기는 11주 락",
    "VARCHAR(10)은 10바이트를 예약하나? — 아니오, serial type이 길이에 맞춰 1~n바이트(13장)",
    "인덱스를 왜 남발하면 안 되나? — 인덱스도 B-Tree(파일이 커지고 쓰기마다 balance) — 15장",
    "JSON 문서도 페이지로 저장되나? — 예, TEXT로 레코드에 — 13주에서 JSON 확장"
  ];
  qs.forEach(function (q, i) {
    const y = 2.4 + i * 0.98;
    card(s, M, y, 12.13, 0.84, C.inkCard, C.inkSoft);
    s.addText(q, { x: M + 0.28, y: y, w: 11.6, h: 0.84, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.12, margin: 0 });
  });
  s.addNotes("다크 예비 2 — 남는 시간 Q&A 유도용. 각 질문 오른쪽에 오늘 몇 장으로 답되는지 표기.");
})();

p.writeFile({ fileName: "../decks/week10.pptx" }).then(function () {
  console.log("week10 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
