// week01 deck — SQLite 소스 분석 강의 1주차 (72장)
// 데이터: deck-data.json (SQLite 3.54.1 실측값)
const pptxgen = require("pptxgenjs");
const D = require("./deck-data.json");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "1주 — 코드 읽기 방법론, SQLite 개요, 빌드";

const W = 13.33, H = 7.5, M = 0.6;
const C = {
  ink: "0B2239",      // deep petrol navy (dark bg)
  inkCard: "132C47",  // card on dark
  inkSoft: "1B3A5C",  // ghost elements on dark
  bg: "FFFFFF",
  pri: "044A64",      // sqlite teal-blue
  acc: "D97706",      // amber accent
  accSoft: "F6E3C6",  // amber tint
  txt: "1E293B",
  mut: "5B6B7C",
  light: "F1F5F9",
  lmut: "9DB0C3",
  tint: "EDF3F7",     // primary tint card
  tint2: "F7FAFC",
  lineC: "D9E2EA",
  codeBg: "0F1B2D",
  codeTx: "E7EEF6",
  codeMut: "8CA1B7",
  codeHl: "F5B04C",
  ok: "2F7D4F"
};
const KR = "Malgun Gothic", MONO = "Courier New";
const FOOT_L = "SQLite 소스 분석 · 1주 — 방법론과 빌드";
const VER = "SQLite " + D.version;

// 8-layer palette (fixed for all 15 weeks)
const LAYERS = [
  ["Interface", "main.c · legacy.c · vdbeapi.c · shell.c", "2~3주", "33527A"],
  ["Tokenizer", "tokenize.c  ★keywordhash.h", "4주", "2E7CA6"],
  ["Parser", "parse.y ★parse.c · tool/lemon.c", "5주", "27958C"],
  ["Code Generator", "build.c resolve.c expr.c select.c where.c func.c vtab.c", "6·8·9·13주", "3E9455"],
  ["VDBE", "vdbe.c vdbeaux.c vdbemem.c  ★opcodes.h", "7주", "83963F"],
  ["B-Tree", "btree.c btreeInt.h", "10주", "B5873C"],
  ["Pager", "pager.c wal.c pcache.c pcache1.c", "11주", "B26135"],
  ["OS Interface", "os.c os_unix.c os_win.c", "12주", "9E4A4A"]
];

const sh = () => ({ type: "outer", color: "1E293B", blur: 7, offset: 2, angle: 60, opacity: 0.14 });
const bu = () => ({ code: "2022", indent: 12 });

let pageNo = 0;
function newSlide(dark) {
  const s = p.addSlide();
  pageNo++;
  if (dark) s.background = { color: C.ink };
  else s.background = { color: C.bg };
  return s;
}
function chrome(s, o) {
  // o: {kicker, title, type, dark}
  const dark = !!o.dark;
  const kc = dark ? C.lmut : C.mut, tc = dark ? "FFFFFF" : C.txt;
  if (o.kicker) s.addText(o.kicker, { x: M, y: 0.30, w: 8.5, h: 0.32, fontSize: 11, fontFace: KR, color: kc, margin: 0, charSpacing: 1 });
  if (o.type) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: W - M - 1.02, y: 0.28, w: 1.02, h: 0.30, rectRadius: 0.05, fill: { color: dark ? C.inkCard : C.tint }, line: { color: dark ? C.inkSoft : C.lineC, width: 0.75 } });
    s.addText(o.type, { x: W - M - 1.02, y: 0.28, w: 1.02, h: 0.30, align: "center", fontSize: 10, fontFace: MONO, color: dark ? C.lmut : C.pri, margin: 0 });
  }
  if (o.title) s.addText(o.title, { x: M, y: 0.60, w: W - 2 * M - 1.1, h: 0.66, fontSize: 26, bold: true, fontFace: KR, color: tc, margin: 0 });
  // footer (badge rule: every slide)
  s.addText(FOOT_L, { x: M, y: 7.08, w: 6.4, h: 0.28, fontSize: 9.5, fontFace: KR, color: dark ? C.lmut : C.mut, margin: 0 });
  s.addText(VER + " · 1주차/15 · " + pageNo + "/72", { x: W - M - 5.4, y: 7.08, w: 5.4, h: 0.28, align: "right", fontSize: 9.5, fontFace: MONO, color: dark ? C.lmut : C.mut, margin: 0 });
}
function card(s, x, y, w, h, fill, line) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.055, fill: { color: fill }, line: line ? { color: line, width: 0.75 } : { color: fill, width: 0 }, shadow: sh() });
}
function codeCard(s, o) {
  // o: {x,y,w,h,file,lines[[text,mode]],caption,fs}  mode: 0 normal,1 hl,2 muted
  const x = o.x, y = o.y, w = o.w, h = o.h, fs = o.fs || 13;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
  s.addText("SQLite " + D.version + " — " + o.file, { x: x + 0.22, y: y + 0.14, w: w - 0.44, h: 0.3, fontSize: 11, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x + 0.22, y: y + 0.5, w: w - 0.44, h: 0, line: { color: "22344B", width: 0.75 } });
  const items = o.lines.map(function (L, i) {
    return { text: L[0], options: { breakLine: true, color: L[1] === 1 ? C.codeHl : (L[1] === 2 ? C.codeMut : C.codeTx) } };
  });
  s.addText(items, { x: x + 0.22, y: y + 0.6, w: w - 0.4, h: h - 0.75, fontSize: fs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.12, margin: 0 });
  if (o.caption) s.addText(o.caption, { x: x + 0.02, y: y + h + 0.08, w: w, h: 0.34, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
}
function termCard(s, o) {
  // terminal-style: lines of [text, mode] mode 0 cmd($ amber),1 output,2 muted
  const x = o.x, y = o.y, w = o.w, h = o.h;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: C.ink }, line: { color: C.inkSoft, width: 0.75 }, shadow: sh() });
  s.addText(o.title || "terminal", { x: x + 0.22, y: y + 0.13, w: w - 0.44, h: 0.28, fontSize: 10.5, fontFace: MONO, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x + 0.22, y: y + 0.47, w: w - 0.44, h: 0, line: { color: C.inkSoft, width: 0.75 } });
  const items = o.lines.map(function (L) {
    if (L[1] === 0) return { text: L[0], options: { breakLine: true, color: C.codeHl, bold: true } };
    if (L[1] === 2) return { text: L[0], options: { breakLine: true, color: C.lmut } };
    return { text: L[0], options: { breakLine: true, color: C.codeTx } };
  });
  s.addText(items, { x: x + 0.22, y: y + 0.58, w: w - 0.44, h: h - 0.72, fontSize: o.fs || 13, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.16, margin: 0 });
}
function weekTrack(s, cur, y) {
  // 15 squares, current filled amber — "오늘의 위치" indicator
  const bw = 0.5, gap = 0.115, total = 15 * bw + 14 * gap;
  const x0 = (W - total) / 2;
  for (let i = 1; i <= 15; i++) {
    const x = x0 + (i - 1) * (bw + gap);
    const isCur = i === cur;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, {
      x: x, y: y, w: bw, h: 0.5, rectRadius: 0.05,
      fill: { color: isCur ? C.acc : C.tint2 },
      line: { color: isCur ? C.acc : C.lineC, width: 0.9 }
    });
    s.addText(String(i), { x: x, y: y, w: bw, h: 0.5, align: "center", valign: "middle", fontSize: 13, bold: isCur, fontFace: KR, color: isCur ? "FFFFFF" : C.mut, margin: 0 });
  }
  s.addText("1주차 — P1 들어가기 (방법론·지도·쿼리 일생)", { x: (W - 6) / 2, y: y + 0.58, w: 6, h: 0.3, align: "center", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
}
function bullets(s, items, x, y, w, h, o) {
  o = o || {};
  const arr = items.map(function (t) { return { text: t, options: { bullet: bu(), breakLine: true } }; });
  s.addText(arr, { x: x, y: y, w: w, h: h, fontSize: o.fs || 14.5, fontFace: KR, color: o.color || C.txt, valign: "top", paraSpaceAfter: o.gap == null ? 8 : o.gap, lineSpacingMultiple: 1.12, margin: 0 });
}
function arrowR(s, x, y, len) {
  s.addShape(p.shapes.LINE, { x: x, y: y, w: len, h: 0, line: { color: C.mut, width: 1.4, endArrowType: "triangle" } });
}
function arrowD(s, x, y, len) {
  s.addShape(p.shapes.LINE, { x: x, y: y, w: 0, h: len, line: { color: C.mut, width: 1.4, endArrowType: "triangle" } });
}
function noteChip(s, x, y, w, text) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.42, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.75 } });
  s.addText(text, { x: x + 0.15, y: y, w: w - 0.3, h: 0.42, fontSize: 12, fontFace: KR, color: "7A4A05", valign: "middle", margin: 0 });
}

// ============================================================ 1. T1 로드맵 (1~4)
(function () {
  const s = newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스", { x: M, y: 1.72, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("SQLite 소스 전체를\n한 바퀴", { x: M, y: 2.14, w: 9.2, h: 1.9, fontSize: 47, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("1주 — 코드 읽기 방법론 · SQLite 개요 · 빌드", { x: M, y: 4.14, w: 9, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  // version badge (first appearance)
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.82, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.82, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("평가 — 중간고사 · 기말고사 · 과제    |    실습 없음: 설명 + 교수자 시연", { x: M, y: 5.72, w: 10, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  // ghost oversized numeral (signature motif)
  s.addText("01", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addText(FOOT_L, { x: M, y: 7.08, w: 6.4, h: 0.28, fontSize: 9.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText(VER + " · 1주차/15 · 1/72", { x: W - M - 5.4, y: 7.08, w: 5.4, h: 0.28, align: "right", fontSize: 9.5, fontFace: MONO, color: C.lmut, margin: 0 });
  s.addNotes("첫 슬라이드에서 버전 배지를 크게 보여주고 시작한다. 이 배지가 15주 내내 모든 슬라이드 푸터에 붙는다.");
})();

(function () { // 2. 그림 A — 15주 진행 순서
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 네 개의 페이즈", type: "T1 로드맵" });
  const WL = ["방법론·빌드", "API·8계층", "쿼리 일생", "토크나이저", "파서·Lemon", "코드 생성", "VDBE", "정리·함수", "플래너", "B-Tree 포맷", "Pager·WAL", "VFS", "확장 vtab", "테스트·역사", "종합"];
  function phaseRow(y, weeks, label, sub) {
    const n = weeks.length, bw = 1.34, gap = 0.135, x0 = M;
    s.addText(label, { x: x0, y: y, w: 6.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(sub, { x: x0 + 4.2, y: y, w: 7.5, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
    weeks.forEach(function (wn) {
      const i = wn[0], x = x0 + (weeks.indexOf(wn)) * (bw + gap);
      const isCur = i === 1;
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y + 0.38, w: bw, h: 1.18, rectRadius: 0.05, fill: { color: isCur ? C.acc : C.tint2 }, line: { color: isCur ? C.acc : C.lineC, width: isCur ? 1.2 : 0.8 } });
      s.addText(String(i) + "주", { x: x, y: y + 0.46, w: bw, h: 0.34, align: "center", fontSize: 14, bold: true, fontFace: KR, color: isCur ? "FFFFFF" : C.txt, margin: 0 });
      s.addText(WL[i - 1], { x: x + 0.04, y: y + 0.82, w: bw - 0.08, h: 0.66, align: "center", fontSize: 9.5, fontFace: KR, color: isCur ? "FFF6E8" : C.mut, valign: "top", margin: 0 });
    });
    return x0 + n * (bw + gap);
  }
  phaseRow(1.62, [[1], [2], [3], [4], [5], [6], [7], [8]], "P1~P2", "들어가기(1~3) → 위에서 아래로(4~8)");
  phaseRow(4.42, [[9], [10], [11], [12], [13], [14], [15]], "P3~P4", "아래에서 위로(9~12) → 엽과 종합(13~15)");
  arrowD(s, 11.9, 3.4, 0.85);
  noteChip(s, M, 6.42, 8.6, "진행 규칙 — 4~8주는 계층 ①→⑤로 내려가고, 9~12주는 ⑧→④로 올라온다. 매주 이 그림에서 오늘 위치를 표시한다.");
  s.addNotes("오늘은 1주 상자 하나만 채색. 3주의 추적 경로가 4~12주의 목차가 됨을 강조.");
})();

(function () { // 3. 그림 B — 8계층 아키텍처
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "수업 지도 — 8계층 아키텍처와 계층색", type: "T1 로드맵" });
  const bx = 1.72, bw = 9.2, rh = 0.47, gy = 0.065, y0 = 1.86;
  // public contract bar
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: 1.42, w: bw, h: 0.36, rectRadius: 0.05, fill: { color: C.pri } });
  s.addText("공개 계약 — src/sqlite3.h  (바깥세상과의 인터페이스, 2주)", { x: bx + 0.2, y: 1.42, w: bw - 0.4, h: 0.36, fontSize: 11.5, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
  LAYERS.forEach(function (L, i) {
    const y = y0 + i * (rh + gy);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: y, w: bw, h: rh, rectRadius: 0.04, fill: { color: L[3], transparency: 86 }, line: { color: L[3], width: 0.9 } });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx + 0.09, y: y + 0.075, w: 0.32, h: 0.32, rectRadius: 0.03, fill: { color: L[3] } });
    s.addText(String(i + 1), { x: bx + 0.09, y: y + 0.075, w: 0.32, h: 0.32, align: "center", valign: "middle", fontSize: 11, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(L[0], { x: bx + 0.5, y: y, w: 2.05, h: rh, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(L[1], { x: bx + 2.6, y: y, w: 5.1, h: rh, fontSize: 10.5, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
    s.addText(L[2], { x: bx + 7.75, y: y, w: bw - 7.95, h: rh, align: "right", fontSize: 11, fontFace: KR, color: L[3], bold: true, valign: "middle", margin: 0 });
  });
  const yEnd = y0 + 8 * (rh + gy);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: yEnd + 0.02, w: bw, h: 0.36, rectRadius: 0.05, fill: { color: C.tint }, line: { color: C.lineC, width: 0.8 } });
  s.addText("파일 — 고정 크기 페이지 I/O (read/pread, 12주)", { x: bx + 0.2, y: yEnd + 0.02, w: bw - 0.4, h: 0.36, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  s.addText("SQL 한 줄은 8개 계층을\n위에서 아래로 지난다", { x: 11.15, y: 2.4, w: 1.9, h: 1.2, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 11.0, y: 1.9, w: 0, h: 4.6, line: { color: C.acc, width: 1.6, endArrowType: "triangle" } });
  s.addText("내부 계약 — src/sqliteInt.h\n(모든 계층이 함께 쓰는 내부 헤더, 2주)", { x: 0.6, y: 2.9, w: 1.05, h: 2.2, fontSize: 9.5, fontFace: KR, color: C.mut, margin: 0 });
  noteChip(s, M, 6.52, 10.6, "★ = 빌드 시 생성되는 파일(parse.c, keywordhash.h, opcodes.h — 오늘 E단계에서). 계층색 8종은 이 그림에서 확정, 15주 내내 같은 색을 쓴다.");
})();

(function () { // 4. 오늘의 목표
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "오늘의 목표 3가지", type: "T1 로드맵" });
  const goals = [
    ["01", "코드 읽기 방법론", "큰 코드는 앞줄부터 읽지 않는다\n지도 → 진입점 → 계층 → 변경"],
    ["02", "SQLite 개요", "왜 읽기 좋은 코드베이스인가\n저장소 구조와 8계층 미리보기"],
    ["03", "직접 빌드", "version-3.54.1 체크아웃부터\n./sqlite3 .version 확인까지"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.85, h = 3.1;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.9, fontSize: 50, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.28, w: w - 0.56, h: 0.42, fontSize: 17.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.78, w: w - 0.5, h: 1.1, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("지난주 질문 회수 — 첫 주이므로 없음. 다음 주부터 매주 로드맵에서 직전 주의 마지막 질문을 회수한다.", { x: M, y: 5.5, w: 11.5, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  weekTrack(s, 1, 6.05);
})();

// ============================================================ 2. 방법론 (5~17)
(function () { // 5. 이미 알고 있다
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "여러분은 이미 SQLite를 안다", type: "T2 개념" });
  s.addText("세상에서 가장 많이\n배포된 소프트웨어", { x: M, y: 1.75, w: 7.3, h: 1.85, fontSize: 40, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.05, margin: 0 });
  bullets(s, [
    "거의 모든 스마트폰·브라우저·메신저 안에 들어 있다 — 여러분 주머니 속에 수십 개 인스턴스",
    "서버가 아니라 응용 프로그램 안에 들어가는 임베디드 데이터베이스",
    "이 수업은 그 엔진의 소스 22만 줄을 직접 읽는 과정"
  ], M, 3.95, 7.2, 1.9, { fs: 15 });
  card(s, 8.35, 1.85, 4.35, 3.9, C.tint, C.lineC);
  s.addText("12", { x: 8.65, y: 2.1, w: 3.8, h: 1.1, fontSize: 66, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("년째 개발 중 (2000~)\n하루 수십억 번 실행되는\n공개 도메인 코드", { x: 8.65, y: 3.3, w: 3.8, h: 1.3, fontSize: 14, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  s.addText("출처: sqlite.org — 모든 데이터베이스 엔진을 합친 것보다 많이 쓰인다고 소개", { x: M, y: 6.15, w: 11.5, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 6. 왜 읽기 어려운가
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "그런데 소스는 왜 읽기 어려운가", type: "T2 개념" });
  s.addText(String(D.srcTotalLines).replace(/\B(?=(\d{3})+(?!\d))/g, ","), { x: M, y: 1.6, w: 6.7, h: 1.3, fontSize: 72, bold: true, fontFace: MONO, color: C.acc, margin: 0 });
  s.addText("줄 — src/ 한정 (C 125개 · 전체 파일 150개, 3.54.1 실측)", { x: M, y: 2.95, w: 7, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  card(s, 7.8, 1.7, 4.95, 1.05, C.tint2, C.lineC);
  s.addText("✗  1페이지부터 순서대로 → 1%도 못 가서 포기", { x: 8.0, y: 1.7, w: 4.6, h: 1.05, fontSize: 13.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  card(s, 7.8, 2.95, 4.95, 1.05, C.accSoft, C.acc);
  s.addText("✓  지도 → 진입점 → 계층 → 변경  (오늘 배우는 4단계)", { x: 8.0, y: 2.95, w: 4.6, h: 1.05, fontSize: 13.5, fontFace: KR, color: "7A4A05", valign: "middle", margin: 0 });
  bullets(s, [
    "어떤 파일부터 읽어야 하는지 자체가 정보 — 파일명·규모·주석이 이미 실마리",
    "\"다 읽어야 이해할 수 있다\"는 착각: 필요한 경로만 지나가면 된다",
    "이 수업이 15주 걸치는 이유 — 전체를 한 바퀴 돌며 경로를 익히는 것"
  ], M, 3.75, 11.9, 1.9, { fs: 15 });
})();

(function () { // 7. 방법론 4단계
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "방법론 개요 — 읽기 4단계", type: "T2 개념" });
  const steps = [
    ["01", "지도", "무엇이 어디에 있나\n디렉터리·파일·규모로\n전체 형태 파악"],
    ["02", "진입점", "어디서 시작하나\nmain()과 공개 API\n호출당하는 곳부터"],
    ["03", "계층", "어떻게 쌓였나\n의존성 방향 읽기\n한 계층씩 통과"],
    ["04", "변경", "이해했나?\n가장 작은 수정으로\n증명한다"]
  ];
  steps.forEach(function (st, i) {
    const x = M + i * 3.14, w = 2.86, y = 1.95, h = 2.9;
    card(s, x, y, w, h, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(st[0], { x: x + 0.24, y: y + 0.18, w: 1.4, h: 0.62, fontSize: 34, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 0.92, w: w - 0.48, h: 0.44, fontSize: 18, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 1.44, w: w - 0.44, h: 1.3, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
    if (i < 3) arrowR(s, x + w + 0.02, y + 1.45, 0.24);
  });
  noteChip(s, M, 5.35, 11.3, "이 4단계는 SQLite에만 있는 게 아니라 모든 큰 코드베이스에 적용된다 — 15주가 곧 이 순서의 반복이다 (15주에 Lua·Redis·커널로 일반화).");
})();

(function () { // 8~11. 각 단계 상세 (4장)
  const detail = [
    ["1단계 — 지도", "무엇이 어디에 있나", [
      "디렉터리 구조 · 파일 수 · 줄 수로 전체의 '생김새'부터 잡는다",
      "도구가 아니라 질문이 먼저: 무엇이 핵심이고 무엇이 말초인가",
      "SQLite 지도의 첫 답: src/ 150파일, tool/ 95, test/ 1,199 (오늘 실측)"
    ], "이 수업에서 — 2주차에 지도 완성(API와 8계층)"],
    ["2단계 — 진입점", "어디서 시작하나", [
      "main()과 공개 API — 코드는 호출당하는 곳이 아니면 시작하지 않는다",
      "SQLite의 진입점 2개: sqlite3_open_v2 (라이브러리) / shell의 main (CLI)",
      "진입점을 따라가면 자연스럽게 계층 아래로 내려간다"
    ], "이 수업에서 — 3주차에 쿼리 하나를 진입점부터 바닥까지"],
    ["3단계 — 계층", "어떻게 쌓였나", [
      "좋은 코드베이스는 계층이 보인다 — SQLite는 그중 특히 선명한 사례",
      "8계층, 의존성은 단방향: 위 계층만 아래 계층을 부른다",
      "아래는 위를 모른다 — VFS는 SQL의 존재를 모른다 (12주)"
    ], "이 수업에서 — 4~12주가 8계층을 한 칸씩 통과"],
    ["4단계 — 변경", "이해했다는 증명", [
      "작은 수정 하나가 백 페이지 읽기보다 이해를 증명한다",
      "고를 확장점을 찾는다: 등록 테이블 · 함수 포인터 · 생성기",
      "이 수업의 변경 시연 4회: 키워드(4주) 문법(5주) 함수(8주) VFS(12주)"
    ], "이 수업에서 — 15주에 세 변경을 한 흐름으로 재시연"]
  ];
  detail.forEach(function (d) {
    const s = newSlide();
    chrome(s, { kicker: "코드 읽기 방법론 · 4단계", title: d[0] + " — " + d[1], type: "T2 개념" });
    s.addText(d[0].slice(0, 1), { x: 10.6, y: 1.35, w: 2.2, h: 2.6, fontSize: 150, bold: true, fontFace: KR, color: C.tint, align: "right", margin: 0 });
    bullets(s, d[2], M, 1.95, 9.6, 2.6, { fs: 16 });
    card(s, M, 5.0, 9.6, 0.95, C.tint, C.lineC);
    s.addText(d[3], { x: M + 0.28, y: 5.0, w: 9.1, h: 0.95, fontSize: 14, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
  });
})();

(function () { // 12. 읽기와 훑기
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "\"읽기\"와 \"훑기\" — 정독 대상을 골라라", type: "T2 개념" });
  card(s, M, 1.8, 5.95, 3.9, C.tint2, C.lineC);
  s.addText("정돈 대신 정독 — 계층별 핵심 파일", { x: M + 0.3, y: 2.0, w: 5.3, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "tokenize.c — 토크나이저 전체 (4주)",
    "parse.y — 문법과 액션 (5주)",
    "resolve.c / expr.c — 해석과 코드화 (6주)",
    "vdbe.c — 가상머신 루프 (7주)",
    "btree.c / pager.c — 페이지와 트랜잭션 (10~11주)"
  ], M + 0.3, 2.55, 5.35, 3.0, { fs: 13, gap: 6 });
  card(s, 6.85, 1.8, 5.9, 3.9, C.tint2, C.lineC);
  s.addText("훑기만 — 필요할 때 펼쳐 보는 파일", { x: 7.15, y: 2.0, w: 5.3, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  bullets(s, [
    "os_win.c — 윈도용 VFS (우리는 os_unix.c)",
    "mutex_*.c — 락 추상화 여러 벌",
    "whereexpr.c — WHERE 식 세부 규칙",
    "테스트 스크립트 대부분 — 14주에 읽는 법만",
    "★생성물 parse.c — 구조만 훑어본다 (5주)"
  ], 7.15, 2.55, 5.3, 3.0, { fs: 13, gap: 6 });
  s.addText("한 줄 요약: 무엇을 '읽을지' 정하는 순간 코드베이스의 절반은 이미 정리된다.", { x: M, y: 6.0, w: 11.5, h: 0.35, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 13. 가설
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "가설을 세우고 확인하기", type: "T2 개념" });
  const flow = [["가설", "머릿속 모델을\n문장으로 만든다", "\"prepare은\n뮤텍스를 잡을\n것이다\""],
                ["찾기", "이름으로 검색한다\ngit grep / clangd", "grep mutex\n→ prepare.c"],
                ["판정", "맞으면 구조 확신\n틀리면 모델 수정", "sqlite3LockAndPrepare\n안에서 발견 → 적중"]];
  flow.forEach(function (f, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.9, h = 3.3;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(String(i + 1) + ". " + f[0], { x: x + 0.28, y: y + 0.24, w: w - 0.56, h: 0.44, fontSize: 17, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(f[1], { x: x + 0.28, y: y + 0.78, w: w - 0.56, h: 0.95, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.28, y: y + 1.9, w: w - 0.56, h: 1.1, rectRadius: 0.05, fill: { color: C.ink }, line: { color: C.ink, width: 0 } });
    s.addText(f[2], { x: x + 0.45, y: y + 1.9, w: w - 0.9, h: 1.1, fontSize: 11.5, fontFace: MONO, color: C.codeHl, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 2) arrowR(s, x + w + 0.03, y + 1.65, 0.14);
  });
  noteChip(s, M, 5.6, 11.4, "예시의 결론은 3주차에 눈으로 확인한다 — gdb 스택에서 sqlite3LockAndPrepare가 나타나는 순간. 가설 검증이 없으면 코드 읽기가 낭독이 된다.");
})();

(function () { // 14. 주석은 문서다
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "주석은 문서다 — 파일 머리 주석이 교재", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.7, w: 8.1, h: 3.55, fs: 12.5, file: "src/btreeInt.h : 머리 주석 (발췌)",
    lines: [
      ["/*", 2],
      ["**    May you do good and not evil.", 1],
      ["**    May you find forgiveness for yourself and forgive others.", 1],
      ["**    May you share freely, never taking more than you give.", 1],
      ["*", 2],
      ["*************************************************************************", 2],
      ["** This file implements an external (disk-based) database using BTrees.", 0],
      ["** For a detailed discussion of BTrees, refer to", 0],
      ["**     Donald E. Knuth, THE ART OF COMPUTER PROGRAMMING, Volume 3:", 0],
      ["**     \"Sorting And Searching\", pages 473-480. Addison-Wesley ...", 0]
    ]
  });
  bullets(s, [
    "SQLite의 모든 파일 머리에 이런 설명 주석 — 설계 의도를 저자가 직접 남김",
    "btreeInt.h의 머리 주석은 10주차 B-Tree의 사실상 교재",
    "축복(blessing) 구절은 공개 도메인 선언을 대신하는 SQLite의 서명 (65쪽 라이선스 참고)"
  ], 9.0, 1.8, 3.75, 3.4, { fs: 13, gap: 7 });
  s.addText("원칙: 발췌할 때 주석은 지우지 않는다 — SQLite 주석은 설명의 절반을 대신한다.", { x: M, y: 5.55, w: 11.5, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 15. 테스트는 사양서다
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "테스트는 사양서다", type: "T2 개념" });
  s.addText("1,199", { x: M, y: 1.7, w: 5.4, h: 1.35, fontSize: 80, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("개의 Tcl 테스트 파일 — test/*.test (3.54.1 실측)", { x: M, y: 3.1, w: 6.4, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  bullets(s, [
    "테스트 하나 = 입력 SQL + 기대 출력 — 어떤 문서보다 정확한 동작 정의",
    "궁금한 동작이 있으면 먼저 .test에서 찾아라: 답이 이미 있다",
    "함수 하나가 왜 존재하는지 테스트가 설명해 준다"
  ], M, 3.7, 6.3, 1.9, { fs: 15 });
  card(s, 7.35, 1.8, 5.35, 3.6, C.tint2, C.lineC);
  s.addText("test/select1.test", { x: 7.65, y: 2.05, w: 4.8, h: 0.36, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("do_execsql_test select1-1.1 {\n  SELECT 1+1\n} {2}", { x: 7.65, y: 2.5, w: 4.8, h: 1.0, fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addText("이름 규약 — 파일-케이스.번호\n실패 시 이 이름으로 바로 추적", { x: 7.65, y: 3.65, w: 4.8, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  noteChip(s, M, 6.05, 8.0, "정식 취급은 14주 — 오늘은 \"테스트 디렉터리가 곧 사양서 모음\"이라는 사실만.");
})();

(function () { // 16. 커밋은 역사다
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "커밋은 역사다", type: "T2 개념" });
  s.addText("\"왜 이 코드가\n이렇게 생겼나?\"", { x: M, y: 1.8, w: 7.5, h: 1.7, fontSize: 40, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.06, margin: 0 });
  s.addText("— 그 답은 코드 안에 없다. 테스트와 커밋 메시지에 있다.", { x: M, y: 3.6, w: 8.6, h: 0.42, fontSize: 16, fontFace: KR, color: C.txt, margin: 0 });
  bullets(s, [
    "git log -S '함수명' — 함수가 태어난 커밋을 찾는다",
    "git blame — '누가'가 아니라 '언제 왜'로 읽는다",
    "버그 수정 커밋은 보통 수정 3줄 + 테스트 30줄 — 그 비율이 문화를 말한다"
  ], M, 4.35, 8.3, 1.6, { fs: 14.5 });
  card(s, 9.3, 1.85, 3.4, 3.9, C.ink, C.ink);
  s.addText("14주", { x: 9.6, y: 2.15, w: 2.8, h: 0.7, fontSize: 40, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("테스트 전략과\n커밋 읽기 주간\n— 버그 수정 하나를\n끝까지 역추적한다", { x: 9.6, y: 3.0, w: 2.8, h: 2.0, fontSize: 13.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 17. 매주 반복 구조
  const s = newSlide();
  chrome(s, { kicker: "코드 읽기 방법론", title: "이 수업의 매주 뼈대 — 7단계 반복", type: "T2 개념" });
  const stages = [["로드맵", "오늘 위치\n(다이어그램)"], ["왜", "이 계층이\n없으면?"], ["자료구조", "핵심 struct\n2~3개"], ["추적", "대표 함수\n끝까지"], ["변형", "최적화·에러\n플래그"], ["시연", "터미널\n15~20분"], ["정리", "3문장·\n다음 주 예고"]];
  stages.forEach(function (st, i) {
    const x = M + i * 1.745, w = 1.62, y = 2.1, h = 2.5;
    card(s, x, y, w, h, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: x, y: y + 0.14, w: w, h: 0.5, align: "center", fontSize: 21, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[0], { x: x, y: y + 0.72, w: w, h: 0.4, align: "center", fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[1], { x: x + 0.05, y: y + 1.18, w: w - 0.1, h: 0.9, align: "center", fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("4단계 '추적'이 매주의 중심 — 자료구조를 먼저 보고 함수를 따라가면 포인터 체이닝이 머리에 그려진다.", { x: M, y: 5.05, w: 11.6, h: 0.35, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("슬라이드는 7가지 유형(T1~T7) 중 하나 — 지금 보고 있는 이 슬라이드는 T2. 코드 발췌는 T3, 추적은 T5, 시연 큐는 T6.", { x: M, y: 5.5, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

// ============================================================ 3. SQLite 개요 (18~24)
(function () { // 18. 왜 SQLite인가
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "왜 SQLite인가 — 읽기 좋은 조건 4가지", type: "T2 개념" });
  const conds = [["단일 언어", "C 하나로 작성\nFFI·빌드 시스템 오버헤드 0"], ["의존성 0", "외부 라이브러리 없이\n동작 (zlib 등은 선택)"], ["공식 문서", "구조·파일포맷·테스트\n3종의 깊은 문서"], ["테스트 > 코드", "코드보다 수백 배 많은\n테스트로 동작 보장"]];
  conds.forEach(function (cd, i) {
    const x = M + i * 3.14, w = 2.86, y = 1.95, h = 2.75;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText("0" + String(i + 1), { x: x + 0.24, y: y + 0.2, w: 1.5, h: 0.6, fontSize: 30, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(cd[0], { x: x + 0.24, y: y + 0.92, w: w - 0.48, h: 0.42, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(cd[1], { x: x + 0.24, y: y + 1.42, w: w - 0.44, h: 1.1, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("거기에 하나 더: 코드 스타일이 25년간 한 사람 손으로 다듬어져 균질하다 — 파일을 옮겨도 같은 문체.", { x: M, y: 5.15, w: 11.6, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("이 조건들이 '소스 읽기 교재'로서 SQLite가 첫손에 꼽히는 이유.", { x: M, y: 5.62, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 19. 공식 문서 3종
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "공식 문서 3종 — 수업의 2차 교재", type: "T2 개념" });
  const docs = [["arch.html", "아키텍처", "8계층 구조 설명\n2주차 교재 — 슬라이드 다이어그램의 원본"],
                ["fileformat2.html", "파일 포맷", "페이지·레코드 바이트 규격\n10주차 교재 — hexdump 시연과 1:1 대응"],
                ["testing.html", "테스트 전략", "하네스 3종·MC/DC·퍼징\n14주차 교재 — 문화의 출처"]];
  docs.forEach(function (d, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.95, h = 3.3;
    card(s, x, y, w, h, i === 0 ? C.tint : C.tint2, C.lineC);
    s.addText("sqlite.org/" + d[0], { x: x + 0.28, y: y + 0.26, w: w - 0.56, h: 0.36, fontSize: 13, fontFace: MONO, color: C.pri, bold: true, margin: 0 });
    s.addText(d[1], { x: x + 0.28, y: y + 0.74, w: w - 0.56, h: 0.5, fontSize: 20, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(d[2], { x: x + 0.28, y: y + 1.4, w: w - 0.52, h: 1.5, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  });
  s.addText("읽는 법: 각 주차 첫 슬라이드에 '읽어볼 것'으로 지목 — 문서는 해당 주차가 끝나면 더 잘 읽힌다.", { x: M, y: 5.55, w: 11.5, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 20. 테스트가 코드보다 많다
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "테스트가 코드보다 많다", type: "T2 개념" });
  card(s, M, 1.85, 5.9, 3.3, C.tint2, C.lineC);
  s.addText("223,293", { x: M + 0.3, y: 2.15, w: 5.3, h: 1.0, fontSize: 54, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("줄 — src/ 소스 코드 (3.54.1)", { x: M + 0.3, y: 3.3, w: 5.3, h: 0.4, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("125개 .c 파일 + 헤더·문법", { x: M + 0.3, y: 3.72, w: 5.3, h: 0.35, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  card(s, 6.85, 1.85, 5.9, 3.3, C.accSoft, C.acc);
  s.addText("수백 배", { x: 7.15, y: 2.15, w: 5.3, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("테스트 코드 비율 — TH3 등 포함", { x: 7.15, y: 3.3, w: 5.3, h: 0.4, fontSize: 13.5, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("MC/DC 분기 커버리지 100% 달성", { x: 7.15, y: 3.72, w: 5.3, h: 0.35, fontSize: 12, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("TH3는 비공개 유료 하네스, Tcl 테스트 1,199파일은 저장소 안에 — 14주에 전 과정.", { x: M, y: 5.5, w: 11.5, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("출처: sqlite.org/testing.html", { x: M, y: 5.95, w: 8, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 21. 버전 역사
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "버전과 역사 — 2000년부터 3.54.1까지", type: "T2 개념" });
  const y0 = 3.3;
  s.addShape(p.shapes.LINE, { x: M, y: y0, w: W - 2 * M, h: 0, line: { color: C.lineC, width: 2 } });
  const marks = [["2000", "첫 공개", "D. Richard Hipp\n공개 도메인 선언", 0],
                 ["2004", "3.0", "새 파일 포맷·\n타입 저장 도입", 0],
                 ["2010", "3.7", "WAL 도입 —\n동시성 획기적 개선", 0],
                 ["2026.10", "3.54.1", "이 수업의 고정 버전\n(2026-10-16 릴리스)", 1]];
  marks.forEach(function (mk, i) {
    const x = M + 1.15 + i * 3.0;
    s.addShape(p.shapes.OVAL, { x: x - 0.11, y: y0 - 0.11, w: 0.22, h: 0.22, fill: { color: mk[3] ? C.acc : C.pri }, line: { color: "FFFFFF", width: 1.5 } });
    s.addText(mk[0], { x: x - 1.1, y: y0 - 0.75, w: 2.2, h: 0.4, align: "center", fontSize: 15, bold: true, fontFace: MONO, color: mk[3] ? C.acc : C.pri, margin: 0 });
    s.addText(mk[1], { x: x - 1.1, y: y0 + 0.25, w: 2.2, h: 0.38, align: "center", fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(mk[2], { x: x - 1.25, y: y0 + 0.68, w: 2.5, h: 0.85, align: "center", fontSize: 11, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("26년간 매년 2~3회 릴리스 — 3.x 체계 유지, 파일 포맷은 하위 호환", { x: M, y: 5.55, w: 11.5, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.txt, margin: 0 });
  noteChip(s, M, 6.05, 7.4, "우리는 화살표 끝의 3.54.1 하나만 쓴다 — 다음 장에서 고정 선언.");
})();

(function () { // 22. 버전 고정 선언
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "버전 고정 선언 — 이 수업의 계약", type: "T2 개념" });
  s.addText("SQLite 3.54.1", { x: M, y: 1.65, w: 9.5, h: 1.15, fontSize: 60, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  termCard(s, { x: M, y: 3.0, w: 6.4, h: 1.9, title: "버전 고정 체크아웃", fs: 14, lines: [
    ["$ git checkout version-3.54.1", 0],
    ["HEAD is now at 5752022 3.54.1", 1],
    ["$ cat VERSION", 0],
    ["3.54.1", 1]
  ]});
  bullets(s, [
    "슬라이드 · 시연 · 과제 전부 이 태그 기준 — 파일명·함수명·발췌가 일치한다",
    "모든 슬라이드 오른쪽 아래 배지로 확인: SQLite 3.54.1 · N주차/15",
    "버전이 올라도 라인은 흔들려도 함수명은 유지 — 찾을 때는 함수명으로"
  ], 7.35, 1.9, 5.35, 2.9, { fs: 14 });
  noteChip(s, M, 5.35, 11.3, "릴리스 노트: sqlite.org/releaselog/3_54_1.html — 수업 중 궁금한 변경사항은 여기서 확인한다.");
  s.addNotes("이 장이 버전 표기 교육의 핵심. 1주차부터 배지를 눈에 익혀두면 이후 발췌 슬라이드의 기준선이 된다.");
})();

(function () { // 23. Fossil과 GitHub
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "원본은 Fossil, 우리는 GitHub 미러", type: "T2 개념" });
  card(s, M, 1.85, 5.95, 3.5, C.tint2, C.lineC);
  s.addText("Fossil (원본)", { x: M + 0.3, y: 2.1, w: 5.3, h: 0.45, fontSize: 17, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "SQLite 저자가 만든 SCM — 체크인·위키·티켓 통합",
    "fossil-scm.org/sqlite — 역사의 진짜 출처",
    "14주 커밋 읽기에서 원문 인용 시 이쪽"
  ], M + 0.3, 2.7, 5.35, 2.3, { fs: 13, gap: 7 });
  card(s, 6.85, 1.85, 5.9, 3.5, C.accSoft, C.acc);
  s.addText("GitHub 미러 (수업용)", { x: 7.15, y: 2.1, w: 5.3, h: 0.45, fontSize: 17, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  bullets(s, [
    "github.com/sqlite/sqlite — 분리 소스 트리",
    "git log · git grep · clangd 연동이 편하다",
    "우리의 클론·빌드·발췌는 전부 이 미러"
  ], 7.15, 2.7, 5.3, 2.3, { fs: 13, gap: 7 });
  s.addText("미러는 읽기 전용으로 충분하다 — 이 수업은 기여가 아니라 읽기가 목적 (무기여 정책, 65쪽 참고).", { x: M, y: 5.7, w: 11.5, h: 0.35, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 24. amalgamation 예고
  const s = newSlide();
  chrome(s, { kicker: "SQLite 개요", title: "amalgamation — sqlite3.c는 '생성물'이다", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.75, w: 7.3, h: 2.0, fs: 13, file: "배포 형태 비교", lines: [
    ["분리 트리 (우리):  src/*.c + ext/ + tool/  ← 이 수업의 교재", 1],
    ["amalgamation:      sqlite3.c 1개 파일 (271,131줄) + sqlite3.h", 0],
    ["→ mksqlite3c.tcl이 분리 트리에서 '만들어 내는' 결과물", 2]
  ]});
  bullets(s, [
    "왜 하나로 합치나 — 배포 단순(파일 2개), 컴파일러 전체 최적화",
    "그래서 세상의 SQLite 대부분은 sqlite3.c로 빌드된다",
    "읽기·디버깅에는 부적합 — 이 수업은 분리 트리를 읽는다"
  ], M, 4.1, 7.1, 1.8, { fs: 14.5 });
  card(s, 8.25, 1.75, 4.45, 3.5, C.tint, C.lineC);
  s.addText("2주차", { x: 8.55, y: 2.0, w: 3.8, h: 0.6, fontSize: 30, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("mksqlite3c.tcl이\nsrc/ 150개 파일을\n어떻게 한 파일로\n이어 붙이는지 구경\n— '생성물 1호'", { x: 8.55, y: 2.75, w: 3.8, h: 2.2, fontSize: 14, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

// ============================================================ 4. 저장소 구조 (25~32)
(function () { // 25. 트리 지도
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "저장소 트리 지도 — 3.54.1 실측", type: "T4 다이어그램" });
  const rx = 5.0, ry = 1.7;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: rx, y: ry, w: 3.3, h: 0.62, rectRadius: 0.06, fill: { color: C.ink }, shadow: sh() });
  s.addText("sqlite/  (version-3.54.1)", { x: rx, y: ry, w: 3.3, h: 0.62, align: "center", valign: "middle", fontSize: 14, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  const dirs = [["src/", "핵심 C 소스 125파일\n(22.3만 줄) — 8계층", "33527A"],
                ["ext/", "확장 15모듈\nfts5·rtree·misc…", "2E7CA6"],
                ["tool/", "빌드 도구 95파일\nlemon·mkkeywordhash", "B5873C"],
                ["test/", "Tcl 테스트\n1,199개 *.test", "27958C"],
                ["doc/", "내부 설계 메모\npager-invariants.txt 등", "9E4A4A"]];
  dirs.forEach(function (d, i) {
    const x = M + i * 2.47, y = 3.35, w = 2.3, h = 1.9;
    arrowD(s, x + w / 2, ry + 0.62, y - ry - 0.62);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: d[2], transparency: 88 }, line: { color: d[2], width: 1 }, shadow: sh() });
    s.addText(d[0], { x: x + 0.18, y: y + 0.14, w: w - 0.36, h: 0.4, fontSize: 16, bold: true, fontFace: MONO, color: d[2], margin: 0 });
    s.addText(d[1], { x: x + 0.18, y: y + 0.62, w: w - 0.32, h: 1.1, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("+ Makefile.in · configure · VERSION(=\"3.54.1\") · README 등 루트 파일", { x: M, y: 5.65, w: 11.5, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  noteChip(s, M, 6.1, 9.6, "첫 질문 드리기: 이 중 오늘 시연에서 직접 눈으로 볼 디렉터리는? → tool/과 루트의 생성물 (빌드 시연)");
})();

(function () { // 26. src/ 핵심 파일 (계층색)
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "src/ 핵심 파일 — 색은 담당 계층", type: "T2 개념" });
  const rows = [["main.c legacy.c vdbeapi.c", "① 인터페이스 · open/step", LAYERS[0][3]],
                ["tokenize.c", "② 토크나이저 · 문자→토큰", LAYERS[1][3]],
                ["parse.y", "③ 문법 (lemon이 parse.c로 생성)", LAYERS[2][3]],
                ["build.c resolve.c expr.c select.c where.c", "④ 코드 생성 · 이름해석·명령어 발행", LAYERS[3][3]],
                ["vdbe.c vdbeaux.c vdbemem.c", "⑤ 가상머신 · 실행", LAYERS[4][3]],
                ["btree.c btreeInt.h", "⑥ B-Tree · 페이지", LAYERS[5][3]],
                ["pager.c wal.c pcache.c", "⑦ Pager · 트랜잭션", LAYERS[6][3]],
                ["os.c os_unix.c", "⑧ OS 인터페이스 · VFS", LAYERS[7][3]]];
  rows.forEach(function (r, i) {
    const y = 1.62 + i * 0.545;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 11.4, h: 0.47, rectRadius: 0.04, fill: { color: i % 2 ? C.tint2 : "FFFFFF" }, line: { color: C.lineC, width: 0.5 } });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 0.08, y: y + 0.07, w: 0.33, h: 0.33, rectRadius: 0.03, fill: { color: r[2] } });
    s.addText(r[0], { x: M + 0.55, y: y, w: 6.3, h: 0.47, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 7.0, y: y, w: 4.3, h: 0.47, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("전체 src/ 파일 수 125개 — 위 20여 개가 수업에서 직접 다룬다. 정식 지도는 2주차.", { x: M, y: 6.15, w: 11.5, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 27. ext/
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "ext/ — 표준 확장 15모듈", type: "T2 개념" });
  const mods = [["fts5", "전문 검색 vtab", 1], ["fts3", "구형 전문 검색", 0], ["rtree", "공간 인덱스(R-Tree)", 0],
                ["misc", "소형 확장 모음(series.c 등)", 1], ["icu", "유니코드 정렬", 0], ["session", "변경 세트 동기화", 0],
                ["rbu", "대용량 업데이트", 0], ["recover", "손상 DB 복구", 0], ["expert", "인덱스 추천", 0],
                ["intck", "무결성 검사", 0], ["wasm", "WebAssembly 바인딩", 0], ["jni", "Java 바인딩", 0],
                ["qrf", "쿼리 결과 포맷터", 0], ["vec1", "벡터 검색", 0], ["+ 기타", "README.md 등", 0]];
  mods.forEach(function (m, i) {
    const col = i % 5, row = Math.floor(i / 5);
    const x = M + col * 2.47, y = 1.85 + row * 1.28, w = 2.3, h = 1.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: m[2] ? C.accSoft : C.tint2 }, line: { color: m[2] ? C.acc : C.lineC, width: m[2] ? 1 : 0.6 } });
    s.addText(m[0], { x: x + 0.16, y: y + 0.12, w: w - 0.32, h: 0.36, fontSize: 14, bold: true, fontFace: MONO, color: m[2] ? "9A5B08" : C.pri, margin: 0 });
    s.addText(m[1], { x: x + 0.16, y: y + 0.5, w: w - 0.3, h: 0.55, fontSize: 10.5, fontFace: KR, color: m[2] ? "7A4A05" : C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addText("주황색 2개가 수업에서 직접 다룬다 — misc/series.c는 13주차 교재(전체를 읽을 수 있는 유일한 규모).", { x: M, y: 5.85, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 28. tool/
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "tool/ — '코드가 코드를 만드는' 도구들", type: "T2 개념" });
  const tools = [["lemon", "LALR(1) 파서 생성기", "parse.y → ★parse.c", "5주"],
                 ["mkkeywordhash", "완전 해시 생성기", "키워드 표 → ★keywordhash.h", "4주"],
                 ["mksqlite3c.tcl", "amalgamation 조립", "src/* → ★sqlite3.c", "2주"],
                 ["mkopcodeh.tcl", "opcode 번호 부여", "→ ★opcodes.h", "7주"]];
  tools.forEach(function (t, i) {
    const x = M + (i % 2) * 6.1, y = 1.9 + Math.floor(i / 2) * 1.95, w = 5.9, h = 1.75;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(t[0], { x: x + 0.28, y: y + 0.2, w: 4.0, h: 0.4, fontSize: 15.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(t[2], { x: x + 0.28, y: y + 0.68, w: 4.2, h: 0.4, fontSize: 12.5, fontFace: MONO, color: C.acc, margin: 0 });
    s.addText(t[1], { x: x + 0.28, y: y + 1.14, w: 4.4, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + w - 1.0, y: y + 0.22, w: 0.75, h: 0.36, rectRadius: 0.05, fill: { color: C.tint } });
    s.addText(t[3], { x: x + w - 1.0, y: y + 0.22, w: 0.75, h: 0.36, align: "center", valign: "middle", fontSize: 11, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  });
  s.addText("tool/ 전체 95파일 — 이 4개가 빌드의 뼈대. 각 도구의 산출물은 해당 주차에 직접 연다.", { x: M, y: 5.85, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 29. test/
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "test/ — 1,199개의 사양서", type: "T2 개념" });
  s.addText("1,199", { x: M, y: 1.75, w: 5.6, h: 1.3, fontSize: 76, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("개 — test/*.test 파일 수 (3.54.1)", { x: M, y: 3.12, w: 6, h: 0.36, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  termCard(s, { x: M, y: 3.75, w: 6.2, h: 1.55, title: "실행 방법 (14주에 직접)", fs: 13, lines: [
    ["$ make test", 0],
    ["select1-1.1... Ok", 1],
    ["(수만 케이스 수행 — 몇 분 소요)", 2]
  ]});
  bullets(s, [
    "Tcl 스크립트 형식 — SQL과 기대 결과의 쌍",
    "테스트 이름 규약: 파일-케이스.번호",
    "궁금한 동작은 문서보다 .test가 빠르다"
  ], 7.3, 1.95, 5.35, 2.2, { fs: 14.5 });
  card(s, 7.3, 4.35, 5.35, 1.05, C.tint, C.lineC);
  s.addText("14주 — select1.test 첫 30줄 읽고,\n버그 수정 커밋의 테스트까지 역추적", { x: 7.55, y: 4.35, w: 4.9, h: 1.05, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
})();

(function () { // 30. doc/
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "doc/ 등 나머지 — 훑기 대상", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.75, w: 6.6, h: 2.7, fs: 12.5, file: "doc/ 일부 (3.54.1)", lines: [
    ["pager-invariants.txt   Pager가 지키는 불변식", 1],
    ["vfs-shm.txt           WAL 공유메모리 설계", 0],
    ["lemon.html            lemon 사용 문서", 0],
    ["json-enhancements.md  JSON 확천 계획", 0],
    ["compile-for-unix.md   빌드 안내", 2]
  ]});
  bullets(s, [
    "설계 노트가 문서로 남아 있다 — 읽고 싶을 때 찾아 읽는 곳",
    "루트의 VERSION 파일(=\"3.54.1\")은 시연에서 확인에 쓴다",
    "README.md — 저장소 안내, 첫 과제 읽을거리"
  ], 7.5, 1.95, 5.2, 2.3, { fs: 14 });
  s.addText("공식 사이트 문서(arch.html 등)는 저장소 밖 sqlite.org에 — 19장 3종이 그것.", { x: M, y: 5.35, w: 11.5, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 31. 소스 vs 생성물
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "무엇이 '소스'이고 무엇이 '생성물'인가", type: "T4 다이어그램" });
  card(s, M, 1.8, 5.95, 3.9, C.tint2, C.lineC);
  s.addText("손으로 쓴 원본", { x: M + 0.3, y: 2.0, w: 5.3, h: 0.42, fontSize: 16, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  bullets(s, [
    "src/*.c · src/*.h — 8계층 구현",
    "src/parse.y — 문법 원본 (2,173줄)",
    "tool/lemon.c · mkkeywordhash.c — 생성기",
    "→ 우리가 고치고 읽는 대상"
  ], M + 0.3, 2.55, 5.35, 2.2, { fs: 13, gap: 6 });
  card(s, 6.85, 1.8, 5.9, 3.9, C.accSoft, C.acc);
  s.addText("★ 빌드 시 생성되는 파일", { x: 7.15, y: 2.0, w: 5.3, h: 0.42, fontSize: 16, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  bullets(s, [
    "★parse.c 6,338줄 ← parse.y 2,173줄",
    "★keywordhash.h 482줄 ← 키워드 표 148개",
    "★opcodes.h 239줄 · ★sqlite3.c 271,131줄",
    "→ git에 없다, make가 만든다 (전 줄 수 실측)"
  ], 7.15, 2.55, 5.3, 2.2, { fs: 13, gap: 6 });
  s.addText("구분이 왜 중요한가 — 생성물을 고치면 다음 빌드에서 사라진다. 다음 장 규약, 40장 원칙.", { x: M, y: 5.95, w: 11.5, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 32. ★ 규약
  const s = newSlide();
  chrome(s, { kicker: "저장소 구조", title: "★ 표시 규약 — 이 수업의 약속", type: "T2 개념" });
  s.addText("★", { x: M, y: 1.55, w: 2.2, h: 2.2, fontSize: 120, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  bullets(s, [
    "이 덱의 모든 파일 이름에서 ★ = 'make가 만든 파일'",
    "반대로 ★ 없는 파일은 git에 있는 원본 — 수정 가능 대상",
    "다이어그램에서도 ★ 파일은 생성 위치에 별표를 붙인다"
  ], M + 2.6, 1.95, 9.0, 1.7, { fs: 16 });
  const ex = [["원본", "src/parse.y", "고친다 → lemon 재실행"], ["생성물", "★src/parse.c", "고치면 소멸 — 40장에서 증명"]];
  ex.forEach(function (e, i) {
    const x = M + i * 5.9;
    card(s, x, 4.25, 5.6, 1.3, i ? C.accSoft : C.tint2, i ? C.acc : C.lineC);
    s.addText(e[0] + "   " + e[1], { x: x + 0.26, y: 4.42, w: 5.1, h: 0.4, fontSize: 14, bold: true, fontFace: MONO, color: i ? "9A5B08" : C.pri, margin: 0 });
    s.addText(e[2], { x: x + 0.26, y: 4.86, w: 5.1, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

// ============================================================ 5. 빌드 파이프라인 (33~40)
(function () { // 33. 그림 D
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "빌드 파이프라인 전체 — 그림 D", type: "T4 다이어그램" });
  const rows = [
    ["tool/lemon.c", "lemon", "★parse.c  6,338줄", "← src/parse.y 2,173줄 투입"],
    ["tool/mkkeywordhash.c", "mkkeywordhash", "★keywordhash.h  482줄", "← 키워드 표 148개 내장"],
    ["tool/mkopcodeh.tcl", "tclsh", "★opcodes.h  239줄", "← opcode 목록 산출"],
    ["tool/mksqlite3c.tcl", "tclsh", "★sqlite3.c  271,131줄", "← src/*를 의존순으로 조립"]
  ];
  s.addText("원본 도구", { x: M, y: 1.6, w: 3.3, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("실행", { x: 4.35, y: 1.6, w: 1.6, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("생성물", { x: 6.9, y: 1.6, w: 3.6, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("투입 원본", { x: 10.6, y: 1.6, w: 2.1, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  rows.forEach(function (r, i) {
    const y = 2.0 + i * 0.92;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 3.3, h: 0.74, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.7 } });
    s.addText(r[0], { x: M + 0.2, y: y, w: 3.0, h: 0.74, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    arrowR(s, 4.0, y + 0.37, 0.28);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.35, y: y, w: 1.75, h: 0.74, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(r[1], { x: 4.35, y: y, w: 1.75, h: 0.74, align: "center", valign: "middle", fontSize: 11.5, fontFace: MONO, color: "FFFFFF", margin: 0 });
    arrowR(s, 6.2, y + 0.37, 0.28);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.55, y: y, w: 3.75, h: 0.74, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.9 } });
    s.addText(r[2], { x: 6.75, y: y, w: 3.45, h: 0.74, fontSize: 12.5, bold: true, fontFace: MONO, color: "9A5B08", valign: "middle", margin: 0 });
    s.addText(r[3], { x: 10.5, y: y, w: 2.25, h: 0.74, fontSize: 10.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 5.85, w: 11.6, h: 0.62, rectRadius: 0.05, fill: { color: C.tint } });
  s.addText("마지막 단계 — cc가 ★생성물 + src/*.c를 컴파일 → sqlite3 셸 · libsqlite3 —  오늘 시연에서 이 전체가 1분 만에 일어난다", { x: M + 0.25, y: 5.85, w: 11.1, h: 0.62, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
})();

(function () { // 34. configure
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "configure — 환경을 재고 Makefile을 만든다", type: "T2 개념" });
  termCard(s, { x: M, y: 1.75, w: 6.7, h: 2.9, title: "실제 출력 (3.54.1, 오늘 실측)", fs: 12.5, lines: [
    ["$ ./configure", 0],
    ["checking for... (플랫폼·컴파일러·Tcl 탐지)", 2],
    ["Library feature flags: -DSQLITE_ENABLE_MATH_FUNCTIONS ...", 1],
    ["Created Makefile from Makefile.in", 1],
    ["Created sqlite3.pc from sqlite3.pc.in", 1],
    ["Created sqlite_cfg.h", 1]
  ]});
  bullets(s, [
    "하는 일 3가지: 플랫폼 탐지 → 기능 플래그 확정 → Makefile 생성",
    "Tcl이 필요한 이유 — 생성 도구 2종(mkopcodeh·mksqlite3c)이 Tcl 스크립트",
    "우리는 기본 구성 그대로: 옵션 가지치기는 수업 범위 밖"
  ], 7.6, 1.95, 5.1, 2.5, { fs: 14 });
  s.addText("configure는 소스를 고치지 않는다 — Makefile이라는 '빌드 지도'를 쓸 뿐.", { x: M, y: 5.4, w: 11.5, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 35. Makefile
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "Makefile — 타깃 몇 개만 알면 된다", type: "T2 개념" });
  const tg = [["make", "전체 — 셸+라이브러리까지", 1], ["make sqlite3", "CLI 셸 하나만", 0], ["make test", "Tcl 테스트 전체 (14주)", 0], ["make clean", "생성물·객체 삭제", 0]];
  tg.forEach(function (t, i) {
    const x = M + (i % 2) * 6.1, y = 1.9 + Math.floor(i / 2) * 1.35, w = 5.9, h = 1.15;
    card(s, x, y, w, h, t[2] ? C.accSoft : C.tint2, t[2] ? C.acc : C.lineC);
    s.addText(t[0], { x: x + 0.28, y: y, w: 3.4, h: 1.15, fontSize: 15, bold: true, fontFace: MONO, color: t[2] ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(t[1], { x: x + 3.3, y: y, w: 2.5, h: 1.15, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  bullets(s, [
    "규칙이 이미 그림 D에 있다 — parse.c가 없으면 lemon을 먼저 만들어 실행",
    "의존성 그래프 덕에 'parse.y만 고쳐도' 필요한 것만 재생성된다",
    "5주 시연(문법 추가)이 이 성질로 돌아간다"
  ], M, 4.75, 11.4, 1.5, { fs: 14.5 });
})();

(function () { // 36. T3 lemon
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "lemon — LALR(1) 파서 생성기 (6,074줄)", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.7, w: 8.15, h: 3.35, fs: 13, file: "tool/lemon.c : 머리 주석",
    lines: [
      ["/*", 2],
      ["** This file contains all sources (including headers) to the LEMON", 0],
      ["** LALR(1) parser generator.  The sources have been combined into a", 0],
      ["** single file to make it easy to include LEMON in the source tree", 1],
      ["** and Makefile of another program.", 1],
      ["**", 2],
      ["** The author of this program disclaims copyright.", 2],
      ["*/", 2],
      ["#include <stdio.h>", 0],
      ["#include <stdarg.h>   /* ... 이어서 표준 헤더들 */", 2]
    ],
    caption: "해설: 문법 파일(parse.y)을 받아 C 파서(parse.c)를 뽑는 독립 프로그램 — SQLite 트리에 '살기 위해' 단일 파일로 합쳐졌다고 스스로 설명한다."
  });
  bullets(s, [
    "yacc 대신 자작한 이유: 재진입·토큰 소유권·에러 복구 (5주)",
    "lemon.c 자체도 읽을 만한 규모 — 6,074줄 단일 파일",
    "산출물 ★parse.c는 6,338줄 — 원본 문법 2,173줄의 3배"
  ], 9.05, 1.85, 3.7, 3.2, { fs: 13, gap: 8 });
  s.addNotes("T3 규칙 첫 적용: 헤더에 버전, 라인번호 없음, 원본 주석 유지, 하이라이트 한 색 2줄.");
})();

(function () { // 37. T3 mkkeywordhash
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "mkkeywordhash — 키워드 148개로 완전 해시", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.7, w: 8.15, h: 3.3, fs: 13, file: "tool/mkkeywordhash.c : aKeywordTable[]",
    lines: [
      ["static Keyword aKeywordTable[] = {", 0],
      ["  { \"ABORT\",   \"TK_ABORT\",  CONFLICT|TRIGGER, 0 },", 0],
      ["  { \"ACTION\",  \"TK_ACTION\", FKEY,             0 },", 0],
      ["  { \"ADD\",     \"TK_ADD\",    ALTER,            1 },", 1],
      ["  { \"AFTER\",   \"TK_AFTER\",  TRIGGER,          0 },", 0],
      ["  { \"ALL\",     \"TK_ALL\",    ALWAYS,           0 },", 0],
      ["  { \"AND\",     \"TK_AND\",    ALWAYS,           10 },", 1],
      ["  /* ... 총 148개 키워드 ... */", 2],
      ["};", 0]
    ],
    caption: "해설: 4번째 칸 = 어떤 빌드에서 포함할지, 5번째 칸 = 우선순위(fallback). 이 표가 ★keywordhash.h(482줄)의 keywordCode()로 컴파일된다."
  });
  bullets(s, [
    "실행 파일을 만들어 돌리면 → 생성 시점에 충돌 0인 해시 완성",
    "완전 해시 아이디어의 정체는 4주차에서 — 런타임 비교 1번",
    "\"코드가 코드를 만든다\" 두 번째 사례 (1호는 lemon)"
  ], 9.05, 1.85, 3.7, 3.2, { fs: 13, gap: 8 });
})();

(function () { // 38. mksqlite3c
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "mksqlite3c.tcl — amalgamation 조립기", type: "T2 개념" });
  termCard(s, { x: M, y: 1.75, w: 6.7, h: 2.15, title: "동작 개념 (2주 상세)", fs: 13, lines: [
    ["$ make sqlite3.c", 0],
    ["tclsh tool/mksqlite3c.tcl", 1],
    ["src/ 150파일을 의존 순서로 이어 붙임", 1],
    ["→ sqlite3.c 1개 (271,131줄)", 1]
  ]});
  bullets(s, [
    "#include를 텍스트로 풀어 한 파일로 — 전처리기가 아니라 Tcl 스크립트가",
    "붙이는 순서가 정교하다 — 선언 순서까지 맞춰야 컴파일된다",
    "배포·임베디드 빌드용 — 이 수업에서는 2주에 '구경'만 하고 다시 보지 않는다"
  ], 7.6, 1.95, 5.1, 2.5, { fs: 14 });
  s.addText("같은 원본에서 두 세계가 나온다: 읽는 우리(분리 트리)와 배포되는 세상(sqlite3.c).", { x: M, y: 4.85, w: 11.5, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 39. mkopcodeh
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "mkopcodeh.tcl — ★opcodes.h 239줄", type: "T2 개념" });
  codeCard(s, { x: M, y: 1.75, w: 6.7, h: 2.15, fs: 12.5, file: "src/opcodes.h (생성물 일부 개념)", lines: [
    ["#define OP_Init 1", 1],
    ["#define OP_Transaction 2", 0],
    ["#define OP_Column 87  /* 값은 빌드마다 확정 */", 0],
    ["/* VDBE 명령어 약 190종 — 각각이 switch case 하나 */", 2]
  ], caption: "해설: 번호는 make가 부여 — 그래서 발췌에는 이름만 쓰고 번호는 안 쓴다." });
  bullets(s, [
    "VDBE(가상머신)의 명령어 번호표 — 7주차 교재의 색인",
    "parse.y가 토큰 번호를 lemon에 받듯, vdbe.c는 opcode 번호를 여기서 받는다",
    "생성물 3호 — 이로써 ★ 4종 전부 등장"
  ], 7.6, 1.95, 5.1, 2.5, { fs: 14 });
})();

(function () { // 40. 생성물은 손대지 않는다
  const s = newSlide();
  chrome(s, { kicker: "빌드 파이프라인", title: "원칙 — \"생성된 파일은 손대지 않는다\"", type: "T2 개념" });
  const cy = 2.25, cw = 2.55, chh = 1.62, gap = 0.45;
  const bx = [M, M + cw + gap, M + 2 * (cw + gap)];
  card(s, bx[0], cy, cw, chh, C.tint2, C.lineC);
  s.addText("① 원본을 고친다", { x: bx[0] + 0.16, y: cy + 0.22, w: cw - 0.32, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("parse.y · func.c", { x: bx[0] + 0.16, y: cy + 0.72, w: cw - 0.3, h: 0.6, fontSize: 11.5, fontFace: MONO, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  arrowR(s, bx[0] + cw + 0.06, cy + chh / 2, gap - 0.12);
  card(s, bx[1], cy, cw, chh, C.tint2, C.lineC);
  s.addText("② make 재실행", { x: bx[1] + 0.16, y: cy + 0.22, w: cw - 0.32, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("lemon·mkkeywordhash\n재가동", { x: bx[1] + 0.16, y: cy + 0.72, w: cw - 0.3, h: 0.8, fontSize: 11.5, fontFace: MONO, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  arrowR(s, bx[1] + cw + 0.06, cy + chh / 2, gap - 0.12);
  card(s, bx[2], cy, cw, chh, C.accSoft, C.acc);
  s.addText("③ ★생성물 재생성", { x: bx[2] + 0.16, y: cy + 0.22, w: cw - 0.32, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("네 diff는 유지되지\n않는다", { x: bx[2] + 0.16, y: cy + 0.72, w: cw - 0.3, h: 0.8, fontSize: 11.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.2, margin: 0 });
  card(s, 9.4, 1.75, 3.3, 2.6, C.ink, C.ink);
  s.addText("✗ 반대 길", { x: 9.68, y: 1.98, w: 2.8, h: 0.42, fontSize: 15, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("★parse.c를 직접 고친다\n→ 다음 make에서\n조용히 덮어써진다\n(에러조차 없음)", { x: 9.68, y: 2.5, w: 2.85, h: 1.7, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
  bullets(s, [
    "이 원칙이 4·5주 변경 시연의 안전장치 — 우리는 항상 원본만 고친다",
    "diff 리뷰 시 첫 확인: 고친 파일에 ★가 붙었는가",
    "생성 도구를 고치면 '모든 생성물'이 바뀔 수 있음도 기억"
  ], M, 4.75, 11.4, 1.6, { fs: 14.5 });
})();

// ============================================================ 6. 디버그 빌드 (41~44)
(function () { // 41~43 옵션 3종
  const opts = [
    ["SQLITE_DEBUG", "assert와 내부 검증을 켠다", [
      "assert() · 검증 함수들이 살아난다 — 잘못된 포인터가 조용히 넘어가지 않고 즉시 크래시",
      "학습용으로 최고: 버그가 숨는 최적화·회피로직이 꺼진다",
      "14주에 이 매크로 가족(ALWAYS·testcase)을 정식으로 만난다"
    ]],
    ["SQLITE_ENABLE_EXPLAIN_COMMENTS", "EXPLAIN 출력에 해설 주석", [
      "EXPLAIN이 명령어마다 무엇을 하는지 한 줄씩 붙여준다 — 3주부터 매주 보게 될 표",
      "기본 배포 셸에도 이미 포함되어 있다 (configure 로그에서 확인했음)",
      "작동 원리(명령어의 p4 메모)는 7주차에 개봉"
    ]],
    ["-O0 -g", "최적화 끔 + 디버그 심볼", [
      "왜 -O0: gdb의 next가 switch 문을 그대로 밟아야 7주 시연이 성립한다",
      "-O2면 변수가 사라지고 코드가 뒤섞인다 — 관찰이 아니라 추리가 된다",
      "느린 건 수업에서 아무 문제가 안 된다 — 우리는 속도가 아니라 구조를 본다"
    ]]
  ];
  opts.forEach(function (o) {
    const s = newSlide();
    chrome(s, { kicker: "디버그 빌드", title: "수업 빌드 옵션", type: "T2 개념" });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 1.7, w: 11.3, h: 0.85, rectRadius: 0.06, fill: { color: C.ink }, shadow: sh() });
    s.addText("-D" + o[0], { x: M + 0.3, y: 1.7, w: 10.7, h: 0.85, fontSize: o[0].length > 20 ? 20 : 26, bold: true, fontFace: MONO, color: C.codeHl, valign: "middle", margin: 0 });
    s.addText(o[1], { x: M, y: 2.75, w: 11, h: 0.45, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    bullets(s, o[2], M, 3.4, 11.4, 2.2, { fs: 15 });
  });
})();

(function () { // 44. 최종 빌드 카드
  const s = newSlide();
  chrome(s, { kicker: "디버그 빌드", title: "수업 바이너리 최종 모습 — 유인물 1쪽 요약", type: "T2 개념" });
  termCard(s, { x: M, y: 1.75, w: 7.2, h: 3.6, title: "빌드 카드 (시연에서 그대로 실행)", fs: 13, lines: [
    ["$ git checkout version-3.54.1", 0],
    ["$ CFLAGS=\"-O0 -g -DSQLITE_DEBUG\" \\", 0],
    ["      ./configure && make", 0],
    ["$ ./sqlite3 --version", 0],
    ["3.54.1 2026-10-16 ...", 1],
    ["# EXPLAIN 주석은 기본 포함", 2],
    ["# 빌드 1회 — 이후 15주 내내 재사용", 2]
  ]});
  bullets(s, [
    "이 바이너리로 3주 gdb, 7주 VDBE 추적, 11주 크래시 시연까지 전부 진행",
    "빌드는 수업 전 완료 상태로 시작 — 화면에서는 마지막 몇 줄만 재생",
    "각자 노트북에서 따라 할 수 있는 명령 그대로 (과제 0)"
  ], 8.1, 1.95, 4.6, 2.8, { fs: 14 });
})();

// ============================================================ 7. 탐색 도구 (45~48)
(function () { // 45. 세 가지 질문
  const s = newSlide();
  chrome(s, { kicker: "탐색 도구", title: "탐색 도구가 필요한 순간 — 질문 3개", type: "T2 개념" });
  const qs = [["\"이 타입 정의가 어디?\"", "정의로 점프", "struct Token → sqliteInt.h"],
              ["\"이 함수를 누가 부르지?\"", "참조 찾기", "lookupName의 호출자 → resolve.c"],
              ["\"이 호출은 어디로 흐르나?\"", "호출 계층", "open_v2 아래 2단계 그래프"]];
  qs.forEach(function (q, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.95, h = 3.4;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(q[0], { x: x + 0.26, y: y + 0.3, w: w - 0.52, h: 1.0, fontSize: 15.5, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(q[1], { x: x + 0.26, y: y + 1.5, w: w - 0.52, h: 0.42, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.26, y: y + 2.1, w: w - 0.52, h: 0.9, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(q[2], { x: x + 0.44, y: y + 2.1, w: w - 0.88, h: 0.9, fontSize: 11.5, fontFace: MONO, color: C.codeHl, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("이 세 질문에 답해주는 것이 편집기·ctags·grep — 도구는 다음 3장, 사용법은 유인물로.", { x: M, y: 5.65, w: 11.5, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 46. clangd
  const s = newSlide();
  chrome(s, { kicker: "탐색 도구", title: "clangd + compile_commands.json", type: "T2 개념" });
  termCard(s, { x: M, y: 1.75, w: 6.9, h: 2.4, title: "준비 3줄", fs: 13.5, lines: [
    ["$ bear -- make          # 빌드를 지켜보며 생성", 0],
    ["$ ls compile_commands.json", 0],
    ["→ 편집기(VS Code·vim)에서 자동 사용", 1]
  ]});
  bullets(s, [
    "정의로 점프·참조 찾기·오류 표시 — 프로젝트 규모가 되면 필수",
    "include 경로가 정확해야 정확하게 동작: 그래서 bear로 '진짜 빌드'를 기록",
    "첫 세팅이면 30분 — 상세 절차는 유인물 '도구 가이드' 2쪽"
  ], 7.7, 1.95, 5.0, 2.5, { fs: 14 });
  noteChip(s, M, 5.55, 10.5, "주의 — clangd가 아니어도 수업은 진행된다. 도구는 보조이고 사고는 4단계(7장)로 한다.");
})();

(function () { // 47. ctags/git grep
  const s = newSlide();
  chrome(s, { kicker: "탐색 도구", title: "가벼운 대안 — ctags · cscope · git grep", type: "T2 개념" });
  termCard(s, { x: M, y: 1.75, w: 6.9, h: 2.75, title: "터미널에서 바로 (설치 불필요한 것부터)", fs: 13, lines: [
    ["$ git grep -n \"sqlite3GetToken\"", 0],
    ["src/tokenize.c:389:int sqlite3GetToken(...)", 1],
    ["$ ctags -R && vim -t sqlite3Step", 0],
    ["→ 태그 점프: vim에서 Ctrl-]", 1]
  ]});
  bullets(s, [
    "git grep — 저장소 안 전문 검색, 웬만한 질문에 1초",
    "ctags/cscope — 정의·호부 관계 인덱스, 서버 환경에서도 잘 돈다",
    "cflow — 호출 그래프 (2주 시연에서 사용 예정)"
  ], 7.7, 1.95, 5.0, 2.5, { fs: 14 });
})();

(function () { // 48. 도구는 보조다
  const s = newSlide();
  chrome(s, { kicker: "탐색 도구", title: "도구는 보조다 — 슬라이드에는 코드만", type: "T2 개념" });
  s.addText("왜 이 수업 슬라이드에\n편집기 스크린샷이 없는가", { x: M, y: 1.8, w: 8.5, h: 1.55, fontSize: 32, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.08, margin: 0 });
  bullets(s, [
    "도구 화면은 환경마다 다르다 — 코드와 다이어그램만이 공통 언어",
    "점프와 검색은 손이, 구조 이해는 머리가 — 4단계가 머리의 도구",
    "발췌는 항상 '파일명 : 함수명'으로 제시 — 여러분의 도구로 열어보라"
  ], M, 3.6, 8.3, 1.8, { fs: 15 });
  card(s, 9.35, 1.85, 3.4, 3.55, C.ink, C.ink);
  s.addText("유인물", { x: 9.63, y: 2.1, w: 2.9, h: 0.5, fontSize: 22, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("① 빌드 카드 (44장)\n② 도구 가이드 2쪽\n③ week01 큐시트", { x: 9.63, y: 2.75, w: 2.9, h: 1.6, fontSize: 13.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.35, margin: 0 });
})();

// ============================================================ 8. 시연 (49~55)
(function () { // 49. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 목표 — 내 손으로 3.54.1을 만져본다", type: "T6 시연" });
  s.addText("빌드되는 것을 눈으로 보고,\n생성물의 크기를 손으로 잰다", { x: M, y: 1.75, w: 9.5, h: 1.5, fontSize: 29, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  const steps = [["①", "클론 → 태그 체크아웃", "git checkout version-3.54.1"], ["②", "make 재생 마지막 몇 줄", "빌드는 수업 전 완료"], ["③", "생성물 wc -l · .version", "22만 줄 세계 실감"]];
  steps.forEach(function (st, i) {
    const x = M + i * 4.15, w = 3.95, y = 3.5, h = 1.95;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(st[0], { x: x + 0.24, y: y + 0.2, w: 0.8, h: 0.55, fontSize: 24, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(st[1], { x: x + 0.24, y: y + 0.82, w: w - 0.48, h: 0.42, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(st[2], { x: x + 0.24, y: y + 1.28, w: w - 0.48, h: 0.4, fontSize: 12, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("터미널 15분 · 명령은 스크립트로 준비 — 수업 중 타이핑은 없다.", { x: M, y: 5.75, w: 11, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("큐시트: 빌드는 수업 전 완료. 화면에서는 make 마지막 6~8줄만 재생. .version 출력 3.54.1을 배지와 대조해 보여주는 것이 필수 동작.");
})();

(function () { // 50. 명령①
  const s = newSlide();
  chrome(s, { kicker: "시연 · 명령 1/3", title: "클론 → 버전 고정 → 빌드 재생", type: "T6 시연" });
  termCard(s, { x: M, y: 1.7, w: 7.4, h: 3.5, title: "week01.sh (스크립트 실행)", fs: 13.5, lines: [
    ["$ git clone https://github.com/sqlite/sqlite", 0],
    ["$ cd sqlite && git checkout version-3.54.1", 0],
    ["HEAD is now at 5752022", 1],
    ["$ ./configure && make   # 전 완료, 꼬리만 재생", 0],
    ["cc -DNDEBUG -fPIC -O2 -g ... -o sqlite3 shell.c ...", 1],
    ["rm -f tsrc/parse.y  (중간물 정리)", 1],
    ["$", 2]
  ]});
  bullets(s, [
    "관찰 포인트 1 — 체크아웃 해시 5752022: 태그가 곧 버전",
    "관찰 포인트 2 — make 꼬리에 parse.c·keywordhash.h가 지나간다: 그림 D가 실제로 돈다",
    "실패 대비: 녹화 영상 + 53장 기대 출력"
  ], 8.25, 1.9, 4.45, 3.0, { fs: 13.5 });
})();

(function () { // 51. 명령② wc -l
  const s = newSlide();
  chrome(s, { kicker: "시연 · 명령 2/3", title: "생성물의 크기 — wc -l", type: "T6 시연" });
  termCard(s, { x: M, y: 1.7, w: 7.4, h: 3.3, title: "wc -l (3.54.1 실측값)", fs: 13.5, lines: [
    ["$ wc -l src/parse.y parse.c keywordhash.h sqlite3.c", 0],
    ["   2173 src/parse.y", 1],
    ["   6338 parse.c        ← 사람이 안 썼다", 1],
    ["    482 keywordhash.h  ← 기계가 썼다", 1],
    [" 271131 sqlite3.c      ← src 22만 줄을 한 파일로", 1]
  ]});
  bullets(s, [
    "parse.y 2,173줄이 parse.c 6,338줄로 — 3배 확장은 생성기의 손길",
    "이 숫자들이 슬라이드 33장(그림 D)의 숫자와 같은지 대조",
    "\"손으로 쓴 게 아니다\"를 체감하는 것이 목적"
  ], 8.25, 1.9, 4.45, 3.0, { fs: 13.5 });
  s.addNotes("터미널 값이 슬라이드와 다르면 그 자체가 학습 소재 — 빌드 구성에 따라 생성물 크기가 달라진다.");
})();

(function () { // 52. 명령③ 첫 실행
  const s = newSlide();
  chrome(s, { kicker: "시연 · 명령 3/3", title: "첫 실행 — .version으로 계약 확인", type: "T6 시연" });
  termCard(s, { x: M, y: 1.7, w: 7.4, h: 3.3, title: "첫 부팅", fs: 13.5, lines: [
    ["$ ./sqlite3 :memory:", 0],
    ["sqlite> .version", 0],
    ["3.54.1 2026-10-16 14:45:20 555e07ef...", 1],
    ["sqlite> .help", 0],
    ["(메타 명령 목록 스크롤)", 1],
    ["sqlite> SELECT 1+1;", 0],
    ["2", 1]
  ]});
  bullets(s, [
    ".version 출력 3.54.1 — 슬라이드 배지와 일치하는지 눈으로 (버전 교육의 완결)",
    ":memory: — 파일 없는 메모리 DB, 다음 주까지의 놀이터",
    ".help — 셸은 SQL이 아니라 '메타 명령'도 가진 도구 (3주에 해부)"
  ], 8.25, 1.9, 4.45, 3.2, { fs: 13.5 });
})();

(function () { // 53. 기대 출력
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "기대 출력 — 세 장면 요약 (네트워크 실패 대비)", type: "T6 시연" });
  const outs = [["make 꼬리", "cc ... -o sqlite3\nrm parse.y parse.c ...", "그림 D가 실제로 돌았다"],
                ["wc -l", "2173 / 6338 / 482 / 271131", "생성물 크기 체감"],
                [".version", "3.54.1 2026-10-16", "배지와 일치 확인"]];
  outs.forEach(function (o, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.9, h = 3.2;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(o[0], { x: x + 0.26, y: y + 0.24, w: w - 0.52, h: 0.4, fontSize: 14.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.26, y: y + 0.78, w: w - 0.52, h: 1.35, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText(o[1], { x: x + 0.44, y: y + 0.78, w: w - 0.88, h: 1.35, fontSize: 11.5, fontFace: MONO, color: C.codeHl, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(o[2], { x: x + 0.26, y: y + 2.3, w: w - 0.52, h: 0.7, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("모든 장면은 미리 캡처 — 현장 실패 시 이 장으로 수업을 이어간다.", { x: M, y: 5.5, w: 11, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 54. 질문 3개
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 3개", type: "T6 시연" });
  const qs = [["Q1", "parse.c는 누가 만들었나?", "lemon이 parse.y에서 — 다음 주 지도·5주 실습"],
              ["Q2", "생성물을 고치면 어떻게 되나?", "다음 make에서 덮어써진다 — 40장 원칙"],
              ["Q3", "우리가 쓰는 버전은?", "3.54.1 — 지금 배지를 보고 함께 대답"]];
  qs.forEach(function (q, i) {
    const y = 1.95 + i * 1.45;
    card(s, M, y, 11.4, 1.25, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.3, y: y, w: 0.9, h: 1.25, fontSize: 24, bold: true, fontFace: MONO, color: i === 2 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.3, y: y + 0.16, w: 6.6, h: 0.5, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.3, y: y + 0.68, w: 9.8, h: 0.45, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

(function () { // 55. 시연 정리
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 정리 — 4단계의 '지도'를 밟았다", type: "T6 시연" });
  s.addText("오늘 우리가 한 일 =\n저장소의 생김새를 눈과 손으로 확인", { x: M, y: 1.8, w: 9.8, h: 1.5, fontSize: 28, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  bullets(s, [
    "지도 1단계 완료 — 디렉터리·규모·생성물의 구분을 직접 봤다",
    "진입점은 다음 시간 — 셸과 API에서 시작해 쿼리 하나를 끝까지 (3주)",
    "빌드 파이프라인(그림 D)은 앞으로 매주 등장인물들이 만들어진 곳"
  ], M, 3.55, 9.6, 1.9, { fs: 15 });
  card(s, 10.05, 1.85, 2.7, 3.2, C.ink, C.ink);
  s.addText("T6→T7", { x: 10.3, y: 2.05, w: 2.2, h: 0.4, fontSize: 15, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("시연 큐 슬라이드는\n항상 '목표·명령·\n기대 출력·질문'\n4개 항목", { x: 10.3, y: 2.6, w: 2.25, h: 2.2, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.3, margin: 0 });
})();

// ============================================================ 9. 정리 (56~62)
(function () { // 56. 방법론 되짚기
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "되짚기 1 — 방법론", type: "T7 정리" });
  const its = [["4단계", "지도 → 진입점 → 계층 → 변경", "모든 큰 코드에 적용"],
               ["읽기/훑기", "정독 파일 20개를 먼저 골라라", "나머지는 참조용"],
               ["가설", "문장으로 세우고 코드로 판정", "3주에 첫 대형 검증"]];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.95, h = 2.9;
    card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(it[0], { x: x + 0.26, y: y + 0.28, w: w - 0.52, h: 0.5, fontSize: 20, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: y + 0.95, w: w - 0.52, h: 0.85, fontSize: 14.5, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(it[2], { x: x + 0.26, y: y + 1.95, w: w - 0.52, h: 0.6, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

(function () { // 57. SQLite 요약
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "되짚기 2 — SQLite 개요", type: "T7 정리" });
  bullets(s, [
    "조건 4가지 — 단일 언어 C · 의존성 0 · 공식 문서 3종 · 테스트 > 코드",
    "문서 3종 — arch.html(2주) fileformat2.html(10주) testing.html(14주)",
    "버전 고정 — SQLite 3.54.1 (version-3.54.1, 2026-10-16), 15주 내내 배지 확인"
  ], M, 2.0, 11.4, 2.2, { fs: 16.5, gap: 14 });
  card(s, M, 4.5, 11.4, 1.35, C.tint, C.lineC);
  s.addText("세상에서 가장 많이 배포된 소프트웨어를, 읽기 좋은 상태로 만나고 있다 —\n이것이 이 수업의 재료 선정 이유", { x: M + 0.3, y: 4.5, w: 10.8, h: 1.35, fontSize: 15, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 58. 빌드 요약
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "되짚기 3 — 빌드", type: "T7 정리" });
  const rows = [["src/parse.y 2,173줄", "→ ★parse.c 6,338줄", "lemon"],
                ["키워드 표 148개", "→ ★keywordhash.h 482줄", "mkkeywordhash"],
                ["opcode 목록", "→ ★opcodes.h 239줄", "mkopcodeh.tcl"],
                ["src/ 150파일", "→ ★sqlite3.c 271,131줄", "mksqlite3c.tcl"]];
  rows.forEach(function (r, i) {
    const y = 1.85 + i * 0.82;
    card(s, M, y, 11.4, 0.68, i % 2 ? C.tint2 : "FFFFFF", C.lineC);
    s.addText(r[0], { x: M + 0.25, y: y, w: 3.6, h: 0.68, fontSize: 13.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 4.0, y: y, w: 4.2, h: 0.68, fontSize: 13.5, bold: true, fontFace: MONO, color: "9A5B08", valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 8.4, y: y, w: 2.8, h: 0.68, align: "right", fontSize: 13, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
  });
  s.addText("한 줄 원칙: 원본만 고치고, ★생성물은 make에게 맡긴다.", { x: M, y: 5.5, w: 11, h: 0.35, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 59. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const ks = [["1", "큰 코드는 지도 → 진입점 → 계층 → 변경 순으로 읽는다"],
              ["2", "SQLite는 읽기 좋은 조건을 다 갖춘 코드베이스다 — 문서·테스트·단일 언어"],
              ["3", "원본과 생성물(★)을 구분하라 — 생성물은 손대지 않는다"]];
  ks.forEach(function (k, i) {
    const y = 1.95 + i * 1.5;
    s.addText(k[0], { x: M, y: y, w: 0.85, h: 1.2, fontSize: 46, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(k[1], { x: M + 1.05, y: y + 0.08, w: 10.6, h: 1.05, fontSize: 19, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 2) s.addShape(p.shapes.LINE, { x: M + 1.05, y: y + 1.32, w: 10.6, h: 0, line: { color: C.lineC, width: 0.75 } });
  });
})();

(function () { // 60. 다음 주 예고 (dark)
  const s = newSlide(true);
  chrome(s, { kicker: "정리", title: "다음 주 예고 — 지도를 그린다", type: "T7 정리", dark: true });
  s.addText("2주 — 공개 API와\n8계층 아키텍처", { x: M, y: 1.9, w: 9, h: 1.6, fontSize: 36, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.08, margin: 0 });
  s.addText("sqlite3.h 1만 3천 줄이 바깥세상과의 계약서다.\n거기에 sqliteInt.h가 안쪽 세상의 계약서다.", { x: M, y: 3.7, w: 9.4, h: 0.95, fontSize: 16, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.3, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.95, w: 5.7, h: 0.62, rectRadius: 0.06, fill: { color: C.inkCard }, line: { color: C.acc, width: 1 } });
  s.addText("3주의 추적 경로 = 남은 12주의 목차", { x: M + 0.25, y: 4.95, w: 5.3, h: 0.62, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
  s.addText("02", { x: 9.4, y: 1.3, w: 3.3, h: 4.0, fontSize: 200, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("다음 주 T1은 이번 주 그림 A에서 2주 상자만 채색한 판을 쓴다 — 그림 재사용 규칙의 시작.");
})();

(function () { // 61. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 다음 주까지", type: "T7 정리" });
  const rs = [["sqlite.org/arch.html", "아키텍처 개관 — 2주차 교재 원문, 영어", "필수"],
              ["저장소 README.md", "빌드·기여 안내 — 10분 훑기", "권장"],
              ["유인물 3종", "빌드 카드 · 도구 가이드 · week01 큐시트", "배포"]];
  rs.forEach(function (r, i) {
    const y = 1.95 + i * 1.3;
    card(s, M, y, 11.4, 1.1, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y + 0.12, w: 6.5, h: 0.45, fontSize: 15, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 0.3, y: y + 0.6, w: 8.5, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 9.9, y: y + 0.33, w: 1.15, h: 0.44, rectRadius: 0.05, fill: { color: i === 0 ? C.accSoft : C.tint } });
    s.addText(r[2], { x: M + 9.9, y: y + 0.33, w: 1.15, h: 0.44, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: i === 0 ? "9A5B08" : C.pri, margin: 0 });
  });
})();

(function () { // 62. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 이 덱의 발췌와 수치", type: "T7 정리" });
  s.addText("이 주의 코드 발췌 2건 · 수치 전부 — SQLite 3.54.1 실측", { x: M, y: 1.75, w: 11.5, h: 0.4, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  termCard(s, { x: M, y: 2.35, w: 7.3, h: 2.3, title: "제작 검증 명령 (slide-plan.md 부록 2)", fs: 12.5, lines: [
    ["$ git checkout version-3.54.1", 0],
    ["$ git grep -n \"aKeywordTable\" tool/mkkeywordhash.c", 0],
    ["$ wc -l src/parse.y   # 2173", 1]
  ]});
  bullets(s, [
    "발췌: tool/lemon.c 머리 주석 · mkkeywordhash.c aKeywordTable",
    "수치: src 223,293줄 · 테스트 1,199파일 · 키워드 148개 등 전부 실측",
    "3.55가 나와도 이 덱은 3.54.1 고정 — 갱신 절차는 계획서 부록 2"
  ], 8.15, 2.4, 4.55, 2.6, { fs: 13 });
})();

// ============================================================ 10. 예비·심화 (63~72)
(function () { // 63. 심화: 다른 DB 비교
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 다른 데이터베이스와 비교하면", type: "T2 개념" });
  const rows = [["SQLite", "임베디드", "앱 안에 들어감 · 서버 없음 · 파일 하나가 곧 DB", "읽기 대상"],
                ["MySQL / PostgreSQL", "서버형", "데몬 + 프로토콜 · 네트워크 · 동시 트랜잭션 서버", "참고"],
                ["RocksDB (LevelDB 계열)", "임베디드 KV", "키-값 저장소 · SQL 없음 · LSM 트리", "참고"]];
  rows.forEach(function (r, i) {
    const y = 1.9 + i * 1.32, hl = i === 0;
    card(s, M, y, 11.4, 1.12, hl ? C.accSoft : C.tint2, hl ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 3.3, h: 1.12, fontSize: 15, bold: true, fontFace: KR, color: hl ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 3.7, y: y, w: 1.9, h: 1.12, fontSize: 13, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 5.7, y: y, w: 5.4, h: 1.12, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("질문에 대비: \"왜 PostgreSQL을 안 읽나?\" → 프로토콜·프로세스 모델이 주제라 소스 읽기 입문에는 무겁다.", { x: M, y: 5.9, w: 11.5, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 64. 심화: Fossil
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — Fossil 데모 화면", type: "T2 개념" });
  termCard(s, { x: M, y: 1.75, w: 6.9, h: 2.5, title: "fossil-scm.org/sqlite (14주 본무대)", fs: 13, lines: [
    ["브라우저: 타임라인 — 체크인 흐름", 0],
    ["티켓·위키·포럼이 하나의 시스템에", 1],
    ["git와 다른 점: 체크인 해시 체계", 2]
  ]});
  bullets(s, [
    "SQLite의 모든 결정이 기록된 곳 — 14주에 커밋을 읽는다",
    "현장에서 열어 보여주는 시간이 나면 30초 타임라인 투어",
    "네트워크 없으면 65장(라이선스)으로 넘어간다"
  ], 7.7, 1.95, 5.0, 2.3, { fs: 14 });
})();

(function () { // 65. 심화: 라이선스
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 공개 도메인 라이선스", type: "T2 개념" });
  s.addText("\"The author disclaims copyright.\"", { x: M, y: 1.8, w: 10.5, h: 0.75, fontSize: 26, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  bullets(s, [
    "모든 파일 머리의 저작권 포기 선언 — btreeInt.h에서 직접 봤다(14장)",
    "법적 문구 대신 'blessing(축복)' 구절로 서명하는 전통",
    "수정·재배포·상업 이용에 제약 없음 — 그래서 세상 어디에나 들어갔다",
    "기여는 받지 않는다(무기여 정책) — 코드 스타일 균질성의 비결 (14주)"
  ], M, 2.85, 11.4, 2.4, { fs: 15, gap: 10 });
  s.addText("출처: sqlite.org/copyright.html", { x: M, y: 5.45, w: 8, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 66. 심화: 일상 속 SQLite
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "심화 — 내 기기 속 SQLite 찾기", type: "T2 개념" });
  bullets(s, [
    "스마트폰 — iOS·Android 시스템 서비스와 앱 대부분의 로컬 저장",
    "브라우저 — 방문 기록·폼 데이터 저장",
    "메신저 — 오프라인 메시지 캐시",
    "항공기·자동차 소프트웨어 — DO-178 인증 문화 (14주 연결)"
  ], M, 1.95, 6.9, 2.8, { fs: 15, gap: 11 });
  card(s, 7.85, 1.95, 4.85, 2.8, C.tint, C.lineC);
  s.addText("과제로 이어짐", { x: 8.13, y: 2.2, w: 4.3, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("내 전화기/노트북에서\n확장자 .db / .sqlite 파일을\n3개 찾아와라 — 2주 개학 과제", { x: 8.13, y: 2.7, w: 4.3, h: 1.6, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 67. 예비: 빌드 실패 대안
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 빌드 실패 시 진행 순서", type: "T6 시연" });
  const st = [["1", "53장 기대 출력 슬라이드로 대체", "세 장면은 이미 캡처되어 있음"],
              ["2", "녹화 영상 재생 (1분)", "make + wc -l + .version"],
              ["3", "과제 0으로 미루기", "학생 각자 환경에서 수행 후 제출"]];
  st.forEach(function (t, i) {
    const y = 1.95 + i * 1.35;
    card(s, M, y, 11.4, 1.15, C.tint2, C.lineC);
    s.addText(t[0], { x: M + 0.3, y: y, w: 0.7, h: 1.15, fontSize: 26, bold: true, fontFace: KR, color: C.acc, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 1.2, y: y + 0.18, w: 9.8, h: 0.45, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: M + 1.2, y: y + 0.66, w: 9.8, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
})();

(function () { // 68. Q&A
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "질의응답", type: "T2 개념" });
  s.addText("Q&A", { x: M, y: 2.3, w: 6, h: 1.7, fontSize: 88, bold: true, fontFace: KR, color: C.tint, margin: 0 });
  bullets(s, [
    "예상 질문 1 — \"C를 잘 못하는데 괜찮나?\" → 포인터와 struct만 알면 된다, 매주 자료구조부터",
    "예상 질문 2 — \"시험 범위?\" → 경로 추적·EXPLAIN 읽기·확장점 설명 (8주 안내 예정)",
    "예상 질문 3 — \"따라 해보려면?\" → 과제 0 (다음 장)"
  ], M, 4.2, 11.4, 1.9, { fs: 14.5 });
})();

(function () { // 69. 과제 0
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "과제 0 — 첫 빌드 인증 (다음 주까지)", type: "T2 개념" });
  termCard(s, { x: M, y: 1.8, w: 7.2, h: 3.3, title: "제출물 = 이 화면의 스크린샷", fs: 13.5, lines: [
    ["$ ./sqlite3 --version", 0],
    ["3.54.1 2026-10-16 14:45:20 555e07ef...", 1],
    ["$ cat VERSION", 0],
    ["3.54.1", 1]
  ]});
  bullets(s, [
    "클론 → version-3.54.1 체크아웃 → configure → make",
    "버전이 다르게 나오면 그 스크린샷도 환영 — 2주 첫 5분 토론",
    "도구 세팅(clangd)은 선택 — 유인물 '도구 가이드' 참조"
  ], 8.1, 2.0, 4.6, 2.6, { fs: 13.5 });
})();

(function () { // 70. 예비: 다음 주 읽기 미리보기
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — arch.html 미리보기 (시간 남을 때)", type: "T2 개념" });
  bullets(s, [
    "sqlite.org/arch.html의 첫 그림 — 오늘 본 8계층 다이어그램(3장)과 같은 이야기",
    "읽고 오면 2주차가 두 배로 잘 들어온다 — 대략 15분 분량",
    "용어 미리 답사: tokenizer / parser / code generator / virtual machine / b-tree / pager / vfs"
  ], M, 2.0, 11.4, 2.0, { fs: 15.5, gap: 12 });
  card(s, M, 4.3, 11.4, 1.3, C.tint, C.lineC);
  s.addText("미리 답사한 7단어는 2주차 T1에서 그대로 등장한다 —\n오늘 다이어그램의 계층명과 하나씩 대응해 보라", { x: M + 0.3, y: 4.3, w: 10.8, h: 1.3, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
})();

(function () { // 71. 예비 카드 (dark)
  const s = newSlide(true);
  chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — 필요 시 삽입", type: "예비", dark: true });
  s.addText("이 장 이후는 예비 —\n수업 진행에 따라 건너뛴다", { x: M, y: 2.6, w: 9.5, h: 1.5, fontSize: 26, bold: true, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.15, margin: 0 });
})();

(function () { // 72. 예비 카드 (dark)
  const s = newSlide(true);
  chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("1주 완료 — 다음 주 \"지도를 그린다\"", { x: M, y: 2.9, w: 11, h: 0.9, fontSize: 30, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.9, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week01.pptx" }).then(function () {
  console.log("written: decks/week01.pptx, slides =", pageNo);
});
