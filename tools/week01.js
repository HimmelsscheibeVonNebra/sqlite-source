// week01_sqlite_3.54.1.pptx — SQLite 소스 분석 1주차 덱 (60장)
// 기준: slide-production-plan.md 1주 절 · 실측 데이터: version-3.54.1 빌드
const pptxgen = require("pptxgenjs");
const { section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "1주 — 코드 읽기 방법론, SQLite 개요, 빌드";

// ---------- 디자인 상수 ----------
const W = 13.33, H = 7.5, MAR = 0.5;
const F = "Malgun Gothic", MONO = "Consolas";
const C = {
  dark: "0A2942", darkPanel: "12395B", darkLine: "27557A",
  bg: "FFFFFF", tint: "EEF4F9", tint2: "F7FAFC",
  prim: "0E547E", primDeep: "0A3C5C", primMid: "9FC1D9",
  accent: "E8961E", accentSoft: "FCEDD6", accentText: "9A5B0A",
  text: "1E2A35", muted: "5E718A", line: "D9E4EE",
  codeBg: "0E1F30", codeTx: "D5E3F0", codeMut: "7C93AB", codeHl: "FFC46B",
  white: "FFFFFF", onDarkMut: "AFC6DA",
};
const LAYERS = [
  { n: "Interface", f: "main.c · vdbeapi.c · shell.c", wk: "2~3주", c: "2563EB" },
  { n: "Tokenizer", f: "tokenize.c · keywordhash.h", wk: "4주", c: "0EA5E9" },
  { n: "Parser", f: "parse.y → parse.c · lemon.c", wk: "5주", c: "0D9488" },
  { n: "Code Generator", f: "build.c · select.c · where.c · func.c …", wk: "6·8·9·13주", c: "16A34A" },
  { n: "VDBE", f: "vdbe.c · vdbeaux.c · vdbemem.c", wk: "7주", c: "C99A0A", darkTx: true },
  { n: "B-Tree", f: "btree.c · btreeInt.h", wk: "10주", c: "E0731D" },
  { n: "Pager", f: "pager.c · wal.c · pcache.c", wk: "11주", c: "D2372F" },
  { n: "OS Interface (VFS)", f: "os.c · os_unix.c · vfstrace.c", wk: "12주", c: "6E7F94" },
];
const shadow = () => ({ type: "outer", color: "0A2942", blur: 7, offset: 2, angle: 90, opacity: 0.14 });
const TOTAL = 67;

// ---------- 공통 프레임 ----------
function frame(s, { dark = false, block = "", type = "", title = "", n }) {
  const mut = dark ? C.onDarkMut : C.muted;
  if (block) s.addText(block, { x: MAR, y: 0.26, w: 9, h: 0.3, fontFace: F, fontSize: 10.5, bold: true, color: dark ? C.primMid : C.prim, charSpacing: 2, margin: 0 });
  if (type) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 12.35, y: 0.24, w: 0.48, h: 0.3, rectRadius: 0.05, fill: { color: dark ? C.darkPanel : C.tint } });
    s.addText(type, { x: 12.35, y: 0.24, w: 0.48, h: 0.3, align: "center", valign: "middle", fontFace: F, fontSize: 10, bold: true, color: dark ? C.primMid : C.prim, margin: 0 });
  }
  if (title) s.addText(title, { x: MAR, y: 0.52, w: 11.7, h: 0.66, fontFace: F, fontSize: 26, bold: true, color: dark ? C.white : C.text, margin: 0 });
  s.addText("SQLite 소스 분석 · 3.54.1 · 1주/15", { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: mut, margin: 0 });
  s.addText(`${n} / ${TOTAL}`, { x: 12.0, y: 7.12, w: 0.83, h: 0.26, align: "right", fontFace: F, fontSize: 9, color: mut, margin: 0 });
}

// ---------- 컴포넌트 ----------
function rows3(s, items, { x = MAR, y = 1.7, w = 12.33, rowH = 1.5, dark = false } = {}) {
  items.forEach((it, i) => {
    const yy = y + i * rowH;
    s.addText(String(i + 1).padStart(2, "0"), { x, y: yy, w: 1.0, h: 0.8, fontFace: F, fontSize: 40, bold: true, color: dark ? C.primMid : C.primMid, margin: 0 });
    s.addText(it.lead, { x: x + 1.25, y: yy + 0.02, w: w - 1.3, h: 0.42, fontFace: F, fontSize: 18, bold: true, color: dark ? C.white : C.text, margin: 0 });
    s.addText(it.desc, { x: x + 1.25, y: yy + 0.46, w: w - 1.3, h: 0.6, fontFace: F, fontSize: 13.5, color: dark ? C.onDarkMut : C.muted, margin: 0 });
  });
}
function codePanel(s, { x = MAR, y = 1.62, w = 12.33, h, header, lines, hl = [], size = 13, note }) {
  if (header) s.addText(header, { x: x + 0.06, y: y - 0.34, w: w, h: 0.3, fontFace: MONO, fontSize: 11, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: C.codeBg }, shadow: shadow() });
  const runs = [];
  lines.forEach((ln, i) => runs.push({ text: ln.length ? ln : " ", options: { color: hl.includes(i) ? C.codeHl : C.codeTx, bold: hl.includes(i), breakLine: true } }));
  s.addText(runs, { x: x + 0.25, y: y + 0.12, w: w - 0.5, h: h - 0.24, fontFace: MONO, fontSize: size, valign: "top", margin: 0, lineSpacingMultiple: 1.12 });
  if (note) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y + h + 0.12, w: 0.1, h: 0.34, rectRadius: 0.02, fill: { color: C.accent } });
    s.addText(note, { x: x + 0.22, y: y + h + 0.1, w: w - 0.3, h: 0.4, fontFace: F, fontSize: 13, color: C.text, margin: 0 });
  }
}
function band(s, text, { y = 5.95, x = MAR, w = 12.33, dark = false } = {}) {
  s.addShape(p.shapes.RECTANGLE, { x, y, w, h: 0.58, fill: { color: dark ? C.darkPanel : C.tint } });
  s.addText(text, { x: x + 0.25, y, w: w - 0.5, h: 0.58, valign: "middle", fontFace: F, fontSize: 14, bold: true, color: dark ? C.white : C.primDeep, margin: 0 });
}
function card(s, { x, y, w, h, fill = C.tint2, line = C.line, title, body, titleColor = C.primDeep, bodyColor = C.muted, ts = 15, bs = 12.5, align = "left" }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: line, width: 1 }, shadow: shadow() });
  const cy = title && body ? y + h / 2 - 0.62 : y + (title || body ? h / 2 - 0.3 : 0);
  if (title) s.addText(title, { x: x + 0.22, y: cy, w: w - 0.44, h: 0.5, fontFace: F, fontSize: ts, bold: true, color: titleColor, margin: 0, align });
  if (body) s.addText(body, { x: x + 0.22, y: cy + 0.48, w: w - 0.44, h: 0.8, fontFace: F, fontSize: bs, color: bodyColor, margin: 0, align });
}
function arrow(s, x1, y1, x2, y2, { color = C.primMid, width = 2 } = {}) {
  const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
  const line = { color, width, endArrowType: "triangle" };
  s.addShape(p.shapes.LINE, { x, y, w, h, flipH: x2 < x1, flipV: y2 < y1, line });
}
function term(s, { x = MAR, y, w = 12.33, h, lines, size = 13 }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: C.codeBg }, shadow: shadow() });
  const runs = [];
  lines.forEach((ln) => {
    const isCmd = ln.startsWith("$ ") || ln.startsWith("sqlite> ");
    runs.push({ text: ln.length ? ln : " ", options: { color: isCmd ? C.codeHl : C.codeTx, bold: isCmd, breakLine: true } });
  });
  s.addText(runs, { x: x + 0.25, y: y + 0.14, w: w - 0.5, h: h - 0.28, fontFace: MONO, fontSize: size, valign: "top", margin: 0, lineSpacingMultiple: 1.18 });
}
function tbl(s, { x = MAR, y = 1.75, w = 12.33, colW, head, rows, fs = 13, rowH = 0.52, headFill = C.prim, headColor = "FFFFFF", hlCol = -1, hlFill }) {
  const data = [head.map((t) => ({ text: t, options: { fill: { color: headFill }, color: headColor, bold: true, fontFace: F, fontSize: fs, align: "left", valign: "middle" } }))];
  rows.forEach((r, ri) => data.push(r.map((t, ci) => ({ text: t, options: { fill: { color: ri % 2 ? C.tint2 : C.bg }, color: ci === 0 ? C.primDeep : C.text, bold: ci === 0, fontFace: F, fontSize: fs, align: "left", valign: "middle" } }))));
  s.addTable(data, { x, y, w, colW, border: { pt: 0.75, color: C.line }, rowH });
}

// ================================================================ 슬라이드
// S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  s.addText("SQLite 소스 분석 · 15주 강의", { x: MAR, y: 0.95, w: 9, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("1주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("코드 읽기 방법론,\nSQLite 개요, 빌드", { x: MAR, y: 2.35, w: 10.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("큰 코드는 앞에서부터 읽는 게 아니다 —  지도 · 진입점 · 계층 · 변경", { x: MAR, y: 4.45, w: 10.5, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("주 2시간 · 시연 중심 · 중간/기말 평가", { x: MAR, y: 5.02, w: 9, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("SQLite 소스 분석 · 3.54.1 · 1주/15", { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes("첫 수업. 과목 소개 5분 후 방법론으로. 버전 배지가 오른쪽 아래 — 모든 덱의 표지 규격.");
}

// S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(s, { dark: true, block: "로드맵", type: "T1", title: "15주, 어디로 가는가", n: 2 });
  const phases = [
    { t: "Ⅰ 들어가기", weeks: [["1", "방법론·빌드", true], ["2", "지도: API·8계층", 0], ["3", "쿼리 하나의 일生", 0]] },
    { t: "Ⅱ 위에서 아래로", weeks: [["4", "토크나이저", 0], ["5", "파서·Lemon", 0], ["6", "코드 생성", 0], ["7", "VDBE", 0], ["8", "중간정리·함수", 0]] },
    { t: "Ⅲ 아래에서 위로", weeks: [["9", "플래너", 0], ["10", "B-Tree·포맷", 0], ["11", "Pager·WAL", 0], ["12", "VFS", 0]] },
    { t: "Ⅳ 엽과 종합", weeks: [["13", "vtab·FTS5·JSON", 0], ["14", "테스트·커밋", 0], ["15", "종합·일반화", 0]] },
  ];
  const colW = 2.92, gap = 0.21, x0 = MAR, y0 = 1.62;
  phases.forEach((ph, pi) => {
    const x = x0 + pi * (colW + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: colW, h: 0.5, rectRadius: 0.06, fill: { color: C.darkPanel } });
    s.addText(ph.t, { x: x + 0.15, y: y0, w: colW - 0.3, h: 0.5, valign: "middle", fontFace: F, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
    ph.weeks.forEach((wk, wi) => {
      const yy = y0 + 0.62 + wi * 0.62;
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: yy, w: colW, h: 0.52, rectRadius: 0.05, fill: { color: wk[2] ? C.accent : "1B4670" }, line: wk[2] ? { color: C.accent, width: 1.5 } : undefined });
      s.addText(`${wk[0]}주  ${wk[1]}`, { x: x + 0.15, y: yy, w: colW - 0.3, h: 0.52, valign: "middle", fontFace: F, fontSize: 12, bold: !!wk[2], color: wk[2] ? C.white : C.onDarkMut, margin: 0 });
    });
  });
  s.addText("3주의 추적 경로가 4~15주의 목차가 된다  ·  변경 시연 4호: 키워드(4) 문법(5) 함수(8) VFS(12)", { x: MAR, y: 5.28, w: 12.33, h: 0.35, fontFace: F, fontSize: 13, color: C.onDarkMut, margin: 0 });
  const agenda = ["방법론", "왜 SQLite", "저장소 구조", "빌드 파이프라인", "디버그 빌드", "탐색 도구", "시연·정리"];
  const aw = 1.62, ax = MAR;
  agenda.forEach((a, i) => {
    const x = ax + i * (aw + 0.085);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 5.85, w: aw, h: 0.44, rectRadius: 0.06, fill: { color: i === 0 ? C.accent : C.darkPanel } });
    s.addText(`${i + 1} ${a}`, { x, y: 5.85, w: aw, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: i === 0, color: C.white, margin: 0 });
  });
  s.addText("지난주: —   ·   오늘 만들 것: 디버그 빌드 바이너리 · 생성물 목록", { x: MAR, y: 6.5, w: 12.33, h: 0.3, fontFace: F, fontSize: 11.5, color: C.primMid, margin: 0 });
  s.addNotes("오늘 위치: 1주(주황색). 진행 바가 매주 T1에 재등장하는 규격.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "왜 남의 코드를 읽는가 — 읽는 법을 먼저 배우고, 무대(빌드)를 직접 세운다", beats: [["왜 읽는가","수정·디버깅·적응 — 개발자의 첫 업무는 읽기다"],["4단계 방법론","지도 → 진입점 → 계층 → 변경"],["재료의 자격","단일 C · 문서 3종 · 테스트 · 공개 도메인"],["무대를 세운다","생성물 구분 + 디버그 빌드 + 첫 실행"],["다음 주","지도 그리기 — API와 8계층"]], n: 3, total: TOTAL, weekLabel: "1주/15" });
}

// ---------- D1 섹션: 방법론 — 어떻게 읽을까 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: "방법론 — 어떻게 읽을까", bridge: "강의 소개와 15주 로드맵을 봤다", q: "백만 줄을 어떻게 '읽는다'고 말할 수 있나?", n: 4, total: TOTAL, weekLabel: "1주/15" });
}

// S3 왜 소스를 읽는가
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "왜 소스를 읽는가", n: 5 });
  rows3(s, [
    { lead: "디버깅", desc: "원인이 라이브러리 안에 있을 때, 밖에서만 보는 사람은 끝까지 추적할 수 없다" },
    { lead: "설계 학습", desc: "좋은 인터페이스는 교과서가 아니라 25년 살아남은 코드에 있다" },
    { lead: "새 코드 적응", desc: "개발자의 첫 업무는 새로 쓰는 것이 아니라 남의 코드를 읽는 것이다" },
  ]);
  band(s, "이 강의의 목표: SQLite 전체가 아니라 '읽는 법'을 SQLite로 연습한다");
  s.addNotes("3행 각 1분. 3번째가 학생에게 가장 리얼한 동기.");
}

// S4 백만 줄의 법칙 (stat)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "백만 줄의 법칙 — 전부 읽기는 불가능하다", n: 6 });
  s.addText("223,293", { x: MAR, y: 1.75, w: 6.4, h: 1.35, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("줄 — src/ 전체 (*.c + *.h + *.y)", { x: MAR + 0.05, y: 3.1, w: 6.4, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  s.addText("version-3.54.1 실측", { x: MAR + 0.05, y: 3.48, w: 6.4, h: 0.32, fontFace: F, fontSize: 11, color: C.primMid, margin: 0 });
  card(s, { x: 7.3, y: 1.8, w: 5.5, h: 1.05, fill: C.tint2, title: "271,131줄", body: "amalgamation sqlite3.c 한 파일", ts: 22 });
  card(s, { x: 7.3, y: 3.0, w: 5.5, h: 1.05, fill: C.tint2, title: "하루 1,000줄 → 7개월", body: "그것도 한 번 읋고 끝 — 읽기만", ts: 19 });
  band(s, "첫 번째 기술: 무엇을 안 읽을지 정하는 것", { y: 5.0 });
  s.addNotes("실측 숫자가 곧 설득력. amalgamation 271,131줄도 빌드에서 실측.");
}

// S5 방법론 4단계 (diagram)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "방법론 4단계 — 이 강의의 뼈대", n: 7 });
  const steps = [
    ["지도", "저장소 구조와\n아키텍처 윤곽"],
    ["진입점", "main과 공개 API에서\n안쪽으로 들어가는 길"],
    ["계층", "한 계층을 자료구조부터\n실행까지 끝까지"],
    ["변경", "작은 수정으로\n가설을 검증"],
  ];
  const bw = 2.75, bh = 2.15, gap2 = 0.44, y0 = 1.95;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: i === 0 ? C.prim : C.tint }, line: { color: i === 0 ? C.prim : C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: x + 0.2, y: y0 + 0.16, w: 1, h: 0.55, fontFace: F, fontSize: 30, bold: true, color: i === 0 ? C.primMid : C.primMid, margin: 0 });
    s.addText(st[0], { x: x + 0.2, y: y0 + 0.78, w: bw - 0.4, h: 0.45, fontFace: F, fontSize: 20, bold: true, color: i === 0 ? C.white : C.text, margin: 0 });
    s.addText(st[1], { x: x + 0.2, y: y0 + 1.28, w: bw - 0.4, h: 0.75, fontFace: F, fontSize: 12, color: i === 0 ? C.onDarkMut : C.muted, margin: 0 });
    if (i < 3) arrow(s, x + bw + 0.06, y0 + bh / 2, x + bw + gap2 - 0.06, y0 + bh / 2, { width: 2.5 });
  });
  band(s, "오늘은 ①지도를 만드는 날 — 저장소 · 빌드 · 도구", { y: 4.85 });
  s.addText("각 단계가 어느 주에 실천되는지는 다음 장", { x: MAR, y: 5.6, w: 12.33, h: 0.3, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  s.addNotes("4단계 사각형 = 강의 전체의 뼈대. 15주 내내 이 그림이 재등장한다.");
}

// S6 4단계↔15주 매핑 (table)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "4단계와 15주는 같은 모양이다", n: 8 });
  tbl(s, {
    head: ["단계", "주차", "이 강의에서의 실천"],
    colW: [2.2, 2.6, 7.53],
    rows: [
      ["① 지도", "1~2주", "저장소 구조 · sqlite3.h/sqliteInt.h · 8계층 아키텍처"],
      ["② 진입점", "3주", "SELECT 한 줄을 shell → prepare → step → 파일 I/O까지 추적"],
      ["③ 계층", "4~12주", "토크나이저부터 VFS까지, 한 계층씩 심층 분석"],
      ["④ 변경", "4·5·8·12·14주", "키워드 추가 · 문법 추가 · 함수 추가 · VFS 로그 · 버그 수정"],
    ],
    rowH: 0.72,
  });
  band(s, "강의 목차 = 방법론의 실행 순서 — 우연이 아니라 설계다", { y: 5.3 });
  s.addNotes("이 표 하나로 강의 전체 구조 설명 끝.");
}

// S7 읽기와 훑기 (split)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "읽기와 훑기 — 정독 12개, 나머지는 훑는다", n: 9 });
  card(s, { x: MAR, y: 1.7, w: 6.05, h: 3.6, fill: C.tint });
  s.addText("정독 12개 파일", { x: MAR + 0.25, y: 1.92, w: 5.5, h: 0.4, fontFace: F, fontSize: 17, bold: true, color: C.primDeep, margin: 0 });
  ["shell.c", "prepare.c", "tokenize.c", "parse.y", "select.c", "expr.c", "func.c", "where.c", "vdbe.c", "btree.c", "pager.c", "os_unix.c"].forEach((f, i) => {
    const cx = MAR + 0.25 + (i % 3) * 1.93, cy = 2.55 + Math.floor(i / 3) * 0.6;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: cx, y: cy, w: 1.83, h: 0.48, rectRadius: 0.06, fill: { color: C.bg }, line: { color: C.primMid, width: 1 } });
    s.addText(f, { x: cx, y: cy, w: 1.83, h: 0.48, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  });
  card(s, { x: 6.85, y: 1.7, w: 5.98, h: 3.6, fill: C.tint2 });
  s.addText("훑기 — 나머지 전부", { x: 7.1, y: 1.92, w: 5.5, h: 0.4, fontFace: F, fontSize: 17, bold: true, color: C.primDeep, margin: 0 });
  s.addText([
    { text: "src/ 150개 중 138개", options: { bold: true, color: C.text, breakLine: true } },
    { text: "ext/ · tool/ · test/는 필요할 때", options: { color: C.muted, breakLine: true } },
    { text: "", options: { breakLine: true } },
    { text: "나중에 다시 만난다 — 각 주차의", options: { color: C.muted, breakLine: true } },
    { text: "'읽어볼 파일 3개'가 훑기 지도 역할", options: { color: C.muted } },
  ], { x: 7.1, y: 2.55, w: 5.5, h: 2.6, fontFace: F, fontSize: 14, margin: 0, paraSpaceAfter: 6 });
  band(s, "판단 기준: 핵심 실행 경로 위에 있으면 정독, 아니면 훑기");
  s.addNotes("12개 파일이 매주 '읽어볼 파일'에 그대로 분배됨. 26장에서 다시 색과 함께.");
}

// S8 가설→확인 (cycle)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "가설을 세우고, 도구로 확인한다", n: 10 });
  const nodes = [
    ["코드 훑기", "이름·구조·호입 관찰", MAR + 0.4, 1.95],
    ["가설", "\"이 함수는 아마 ~일 것\"", MAR + 4.2, 1.95],
    ["확인", "clangd · gdb · EXPLAIN", MAR + 4.2, 4.15],
    ["다음 가설", "맞으면 인접 코드로 확장", MAR + 0.4, 4.15],
  ];
  nodes.forEach((nd) => card(s, { x: nd[2], y: nd[3], w: 3.4, h: 1.5, fill: nd[0] === "확인" ? C.accentSoft : C.tint, title: nd[0], body: nd[1], ts: 16 }));
  arrow(s, MAR + 3.85, 2.7, MAR + 4.15, 2.7);
  arrow(s, MAR + 5.9, 3.5, MAR + 5.9, 4.1);
  arrow(s, MAR + 4.15, 4.9, MAR + 3.85, 4.9);
  arrow(s, MAR + 2.1, 4.1, MAR + 2.1, 3.5);
  band(s, "예측하지 않고 지나친 코드는 3일 후 기억에 없다 — 능동적 읽기만 남는다", { y: 6.0 });
  s.addNotes("가설 예: 'OP_SeekRowid는 아마 B-Tree 탐색을 부르겠지' — 3주에 바로 확인.");
}

// S9 주석은 문서다 (code)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "주석은 문서다 — 원본 주석 그대로", n: 11 });
  codePanel(s, {
    y: 1.7, h: 3.1,
    header: "src/btreeInt.h : B-tree 페이지 구조 주석 · v3.54.1",
    lines: [
      "** All of the keys on the page that Ptr(0) points to have values",
      "** less than Key(0).  All of the keys on page Ptr(1) and its",
      "** subpages have values greater than Key(0) and less than Key(1).",
      "** All of the keys on Ptr(N) and its subpages have values",
      "** greater than Key(N-1).  And so forth.",
      "**",
      "** Finding a particular key requires reading O(log(M)) pages from",
      "** the database.",
    ],
    hl: [6, 7],
    note: "btreeInt.h의 긴 주석이 10주차 교재 — 주석이 설명의 절반을 대신한다",
  });
  band(s, "강의 원칙: 발췌에서 원본 주석은 지우지 않는다", { y: 5.6 });
  s.addNotes("주석 밀도가 SQLite의 문화. 10주에 이 주석으로 수업.");
}

// S10 테스트·커밋도 문서다 (code)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 코드 읽기", type: "T2", title: "테스트와 커밋도 문서다", n: 12 });
  codePanel(s, {
    y: 1.7, h: 1.35,
    header: "src/where.c : testcase() · v3.54.1",
    lines: [
      "  testcase( pTerm->eOperator & WO_IS );",
      "  testcase( p->eOperator & WO_IS );",
    ],
    hl: [0],
    note: "testcase() — 이 경계 경로가 실제로 실행되는지 빌드가 검증한다",
  });
  card(s, { x: MAR, y: 4.0, w: 6.0, h: 1.5, fill: C.tint2, title: "코드가 '왜' 그런 모양인가", body: "답이 코드 밖 — 테스트 케이스와 커밋 메시지에 있다", ts: 15 });
  card(s, { x: 6.8, y: 4.0, w: 6.03, h: 1.5, fill: C.accentSoft, title: "14주에 전부 회수", body: "1~12주 발췌에서 말없이 지나간 매크로들을 그때 다시 본다", ts: 15 });
  s.addNotes("testcase 첫 등장. ALWAYS/NEVER는 2주. 회수 약속이 강의의 큰 뼈대.");
}

// ---------- D2 섹션: 재료의 자격 — 왜 SQLite인가 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "재료의 자격 — 왜 SQLite인가", bridge: "읽는 법(4단계)은 정했다", q: "이 코드베이스가 교재로 자격이 있는가?", n: 13, total: TOTAL, weekLabel: "1주/15" });
}

// S11 가장 많이 배포된 (big)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "세상에서 가장 많이 배포된 소프트웨어", n: 14 });
  s.addText("다른 모든 데이터베이스 엔진을\n합친 것보다 많이 쓰인다", { x: MAR, y: 1.85, w: 12.3, h: 1.7, fontFace: F, fontSize: 34, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("— sqlite.org, About SQLite (공식 표현 요지)", { x: MAR, y: 3.6, w: 10, h: 0.35, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  const chips = ["모든 스마트폰", "주요 브라우저 전부", "Windows 자체", "수십억 대의 기기"];
  chips.forEach((c2, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.35, w: 2.95, h: 0.85, rectRadius: 0.08, fill: { color: C.tint } });
    s.addText(c2, { x, y: 4.35, w: 2.95, h: 0.85, align: "center", valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  });
  band(s, "그 코드 전체를 이 강의에서 한 바퀴 돈다", { y: 5.75 });
  s.addNotes("자신감 주는 슬라이드. 배포 수치는 문서 표현을 인용.");
}

// S12 어디서 만나나 (tiles)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "어디서 만나는가 — 이미 주머니 안에 있다", n: 15 });
  const tiles = [
    ["모바일 OS", "iOS · Android 내장"], ["브라우저", "Chrome · Safari · Firefox"],
    ["Windows", "운영체제에 내장"], ["메신저", "대부분의 IM 앱 저장소"],
    ["항공 전자장비", "인증된 비행 소프트웨어"], ["자동차 · TV", "인포테인먼트 시스템"],
    ["IoT · 팩토리", "수백만 대 임베디드"], ["비행기 모드", "네트워크 없이도 도는 DB"],
  ];
  tiles.forEach((t, i) => {
    const x = MAR + (i % 4) * 3.12, y = 1.75 + Math.floor(i / 4) * 1.75;
    card(s, { x, y, w: 2.95, h: 1.55, fill: i === 7 ? C.accentSoft : C.tint2, title: t[0], body: t[1], ts: 15.5, align: "left" });
  });
  band(s, "결론: 여러분은 이미 SQLite를 매일 수십 번 쓰고 있다", { y: 5.55 });
  s.addNotes("타일 8장. 마지막 '비행기 모드'가 기억에 남는 포인트.");
}

// S13 순수 C·의존성 0 (stat)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "순수 C, 외부 의존성 0", n: 16 });
  s.addText("0", { x: MAR, y: 1.6, w: 3.2, h: 2.2, fontFace: F, fontSize: 120, bold: true, color: C.accent, margin: 0 });
  s.addText("외부 라이브러리 의존", { x: MAR + 0.08, y: 3.85, w: 4, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.text, margin: 0 });
  s.addText("표준 C 라이브러리만 사용", { x: MAR + 0.08, y: 4.25, w: 4, h: 0.35, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  rows3(s, [
    { lead: "단일 언어 — ANSI C", desc: "25년 된 컴파일러로도 빌드되는 하위 호환 정책" },
    { lead: "어디서나 크로스컴파일", desc: "토스터부터 메인프레임까지 — 빌드 환경이 곧 이식성" },
    { lead: "읽는 쪽도 컴파일러 하나면 된다", desc: "의존성 지옥이 없으므로 강의 실습 환경이 단순하다" },
  ], { x: 4.3, y: 1.7, w: 8.5, rowH: 1.35 });
  s.addNotes("의존성 0이 교육적으로도 큰 장점 — setup 시간이 0.");
}

// S14 문서 3종이 교재 (table)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "공식 문서 3종이 이 강의의 교재다", n: 17 });
  tbl(s, {
    head: ["문서", "주차", "내용"],
    colW: [3.3, 1.7, 7.33],
    rows: [
      ["arch.html", "2~3주", "아키텍처 개관 — 8계층 그림의 원본"],
      ["lockingv3.html", "11주", "락킹과 저널 · WAL 동작 원리"],
      ["fileformat2.html", "10주", "파일 포맷 — 헤더·페이지·레코드 명세"],
      ["testing.html", "14주", "테스트 전략 — TH3 · MC/DC 문화"],
    ],
    rowH: 0.62,
  });
  band(s, "코드와 문서가 서로를 설명한다 — doc/ 아카이브와 웹 문서가 일치", { y: 5.35 });
  s.addNotes("각 문서가 실제로 쓰이는 주차를 미리 알려주면 학생이 문서를 편하게 봄.");
}

// S15 테스트가 코드보다 많다 (chart)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "테스트가 코드보다 많다", n: 18 });
  s.addChart(p.charts.BAR, [{
    name: "줄 수",
    labels: ["src/ — 핵심 코드", "test/ — 공개 테스트만"],
    values: [223293, 489129],
  }], {
    x: MAR, y: 1.7, w: 8.2, h: 3.6, barDir: "bar",
    chartColors: ["0E547E", "E8961E"], varyColors: true,
    chartArea: { fill: { color: "FFFFFF" } },
    catAxisLabelColor: "1E2A35", catAxisLabelFontFace: F, catAxisLabelFontSize: 13,
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: "1E2A35", dataLabelFontFace: F, dataLabelFontSize: 13, dataLabelFormatCode: "#,##0",
    showLegend: false, showTitle: false,
  });
  card(s, { x: 9.1, y: 1.9, w: 3.73, h: 3.2, fill: C.tint, title: "2.2배", body: "공개 테스트만으로.\n비공개 TH3 · SLT를\n합치면 수백 배", ts: 30 });
  s.addText("version-3.54.1 실측 — src/*.c+*.h+*.y vs test/*.test (1,199개)", { x: MAR, y: 5.55, w: 12.33, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  band(s, "테스트가 사양서인 프로젝트 — 14주에 정독", { y: 6.0 });
  s.addNotes("차트는 실측치. TH3는 비공개라 빠짐을 명시.");
}

// S16 공개 도메인 (big)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "저작권이 없는 코드", n: 19 });
  s.addText("공개 도메인\n(Public Domain)", { x: MAR, y: 1.8, w: 12.3, h: 1.75, fontFace: F, fontSize: 40, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.1 });
  rows3(s, [
    { lead: "사용 무제한 · 무의무", desc: "수정·상업·재배포 모두 허용, 고지 의무조차 없다" },
    { lead: "기여 불받음 정책", desc: "외부 패치를 받지 않는다 — 코드베이스가 제품 단위로 관리된다" },
    { lead: "결과: 25년간 일관된 스타일", desc: "코드 전체가 한 손으로 쓴 것처럼 읽힌다" },
  ], { y: 3.55, rowH: 1.05 });
  s.addNotes("기여 불받음이 이상하게 들리지만 — 일관성의 대가. 14주에 다시.");
}

// S17 읽기 좋은 코드의 조건 (cards)
{
  const s = p.addSlide();
  frame(s, { block: "왜 SQLite인가", type: "T2", title: "읽기 좋은 코드의 조건 — 네 가지를 다 갖췄다", n: 20 });
  const conds = [["단일 언어 C", "의존성 0 · 어디서나 빌드"], ["문서 3종", "아키텍처·포맷·테스트"], ["테스트가 사양", "동작을 코드 밖에서 증명"], ["공개 도메인", "제약 없는 교재"]];
  conds.forEach((cd, i) => {
    const x = MAR + (i % 2) * 6.3, y = 1.75 + Math.floor(i / 2) * 1.6;
    card(s, { x, y, w: 6.03, h: 1.4, fill: C.tint2, title: `${i + 1}  ${cd[0]}`, body: cd[1], ts: 16 });
  });
  band(s, "강의 교재로 최적 — 그래서 15주 동안 전체를 돌 수 있다", { y: 5.3 });
  s.addNotes("11~16장 요약 4카드.");
}

// S18 이번 주 결론 (big)
{
  const s = p.addSlide();
  frame(s, { block: "방법론 · 정리", type: "T2", title: "이번 주의 결론", n: 21 });
  s.addText("지도 없이는\n첫 파일도 열지 않는다.", { x: MAR, y: 1.9, w: 12.3, h: 2.1, fontFace: F, fontSize: 44, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  s.addText("오늘 만들 지도 세 가지", { x: MAR, y: 4.35, w: 5, h: 0.35, fontFace: F, fontSize: 14, bold: true, color: C.text, margin: 0 });
  ["① 저장소 구조", "② 빌드 파이프라인", "③ 탐색 도구"].forEach((t, i) => {
    const x = MAR + i * 4.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.85, w: 3.98, h: 0.8, rectRadius: 0.08, fill: { color: C.tint } });
    s.addText(t, { x, y: 4.85, w: 3.98, h: 0.8, align: "center", valign: "middle", fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  });
  s.addNotes("방법론 블록 마무리. 여기부터 지도 만들기 시작.");
}

// ---------- D3 섹션: 지도 ① — 저장소 구조 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "지도 ① — 저장소 구조", bridge: "SQLite의 자격을 확인했다", q: "디렉터리 하나하나는 왜 존재하는가?", n: 22, total: TOTAL, weekLabel: "1주/15" });
}

// S19 저장소 트리 개관 (tree)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T4", title: "저장소 구조 — 분리 소스 트리", n: 23 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 3.15, w: 2.0, h: 1.0, rectRadius: 0.08, fill: { color: C.prim }, shadow: shadow() });
  s.addText("sqlite/", { x: MAR, y: 3.15, w: 2.0, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 18, bold: true, color: C.white, margin: 0 });
  const dirs = [
    ["src/", "핵심 C 코드 — 8계층의 집", "150파일 · 223,293줄"],
    ["ext/", "확장 — fts5 · rtree · misc", "misc만 60개"],
    ["tool/", "코드 생성기 — lemon 등", "7,646줄"],
    ["test/", "Tcl 테스트", "1,199개 · 489,129줄"],
    ["doc/", "문서 원본 아카이브", "상당수 비공개"],
    ["autoconf/", "배포용 amalgamation 빌드", "sqlite3.c 원천"],
  ];
  dirs.forEach((d, i) => {
    const y = 1.62 + i * 0.87;
    arrow(s, MAR + 2.0, 3.65, 3.35, y + 0.38, { color: C.primMid, width: 1.5 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y, w: 9.4, h: 0.76, rectRadius: 0.06, fill: { color: i === 0 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(d[0], { x: 3.62, y, w: 2.1, h: 0.76, valign: "middle", fontFace: MONO, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
    s.addText(d[1], { x: 5.8, y, w: 4.4, h: 0.76, valign: "middle", fontFace: F, fontSize: 13, color: C.text, margin: 0 });
    s.addText(d[2], { x: 10.3, y, w: 2.35, h: 0.76, align: "right", valign: "middle", fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  s.addNotes("분리 트리가 원본. amalgamation은 이 트리에서 생성되는 배포물(2주).");
}

// S20 src/ (stat+chips)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "src/ — 8계층이 사는 곳", n: 24 });
  s.addText("150", { x: MAR, y: 1.7, w: 2.6, h: 1.15, fontFace: F, fontSize: 64, bold: true, color: C.prim, margin: 0 });
  s.addText("파일", { x: MAR + 2.65, y: 2.42, w: 1.2, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.text, margin: 0 });
  s.addText("223,293", { x: 4.6, y: 1.7, w: 4.6, h: 1.15, fontFace: F, fontSize: 64, bold: true, color: C.accent, margin: 0 });
  s.addText("줄", { x: 9.25, y: 2.42, w: 0.8, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.text, margin: 0 });
  s.addText("대표 파일 — 이 강의에서 만나는 순서", { x: MAR, y: 3.35, w: 8, h: 0.35, fontFace: F, fontSize: 14, bold: true, color: C.text, margin: 0 });
  const files = ["main.c", "shell.c", "tokenize.c", "parse.y", "select.c", "expr.c", "where.c", "vdbe.c", "btree.c", "pager.c", "wal.c", "os_unix.c", "func.c", "prepare.c"];
  files.forEach((f, i) => {
    const x = MAR + (i % 7) * 1.75, y = 3.85 + Math.floor(i / 7) * 0.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 1.63, h: 0.56, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.primMid, width: 1 } });
    s.addText(f, { x, y, w: 1.63, h: 0.56, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  });
  band(s, "정독 12개 + 곁가지 2개 — 나머지는 지나가면서 익숙해진다", { y: 5.65 });
  s.addNotes("파일 칩이 곧 강의 로드맵 미리보기.");
}

// S21 ext/ (rows)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "ext/ — 표준 밖의 확장들", n: 25 });
  rows3(s, [
    { lead: "fts5/", desc: "전문 검색 — 역색인 가상 테이블 (13주에 개념만)" },
    { lead: "rtree/", desc: "공간 인덱스 — R-Tree (범위 밖, 구조 소개만)" },
    { lead: "misc/ — 보물창고 60개", desc: "series.c(13주 교재) · vfstrace.c(12주 시연) · csv·fileio…" },
  ], { rowH: 1.3 });
  card(s, { x: MAR, y: 5.35, w: 12.33, h: 1.0, fill: C.accentSoft, title: "핵심은 src/ — ext/는 배운 계층이 어디서 재활용되는지 보여주는 곳", ts: 15 });
  s.addNotes("misc 60개 중 2개가 강의 주연.");
}

// S22 tool/ (table)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "tool/ — 코드를 만드는 코드", n: 26 });
  tbl(s, {
    head: ["도구", "줄 수", "생성물", "담당 주차"],
    colW: [3.6, 1.6, 4.13, 3.0],
    rows: [
      ["lemon.c", "6,074", "parse.y → parse.c (6,338줄)", "5주"],
      ["mkkeywordhash.c", "722", "keywordhash.h (482줄)", "4주"],
      ["mksqlite3c.tcl", "518", "sqlite3.c (271,131줄)", "2주 · 개념"],
      ["mkopcodeh.tcl", "332", "opcodes.h (239줄)", "7주"],
    ],
    rowH: 0.66,
  });
  band(s, "\"코드가 코드를 만든다\" — 생성물 4종 모두 이 디렉터리 출신", { y: 5.2 });
  s.addText("줄 수는 version-3.54.1 실측", { x: MAR, y: 5.95, w: 6, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("이 표가 35장 생성물 목록과 짝. 4·5주 시연에서 직접 수정함.");
}

// S23 test/ (stat)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "test/ — 테스트는 사양서다", n: 27 });
  s.addText("1,199", { x: MAR, y: 1.75, w: 5.2, h: 1.3, fontFace: F, fontSize: 72, bold: true, color: C.prim, margin: 0 });
  s.addText("개의 .test 파일 (Tcl) — 489,129줄", { x: MAR + 0.05, y: 3.1, w: 6.5, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  card(s, { x: 7.0, y: 1.85, w: 5.83, h: 1.55, fill: C.tint2, title: "이름 = 모듈", body: "select1.test · whereI.test … 파일명만 봐도 주제를 안다", ts: 16 });
  card(s, { x: 7.0, y: 3.55, w: 5.83, h: 1.55, fill: C.accentSoft, title: "14주에 정독", body: "do_execsql_test 형식 한 가지를 읽으면 전부 읽힌다", ts: 16 });
  band(s, "버그 리포트가 테스트 케이스로 끝나는 문화 — 코드와 함께 성장한 사양", { y: 5.55 });
  s.addNotes("14주 예고. select1.test 앞 30줄이 그때 교재.");
}

// S24 doc/와 나머지 (rows)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "doc/와 나머지 — 지도의 가장자리", n: 28 });
  rows3(s, [
    { lead: "doc/ — 문서 원본 아카이브", desc: "상당수는 비공개 — 공개분이 웹 문서와 일치" },
    { lead: "autoconf/ · msvc/ — 배포 빌드", desc: "amalgamation으로 시작하는 사용자용 진입점" },
    { lead: "art/ · contrib/ 등", desc: "로고·기여 스크립트 — 읽을 필요 없음, 알기만" },
  ], { rowH: 1.3 });
  band(s, "읽는 순서는 src/부터 — 나머지는 필요할 때 찾아간다", { y: 5.4 });
  s.addNotes("가장자리는 가장자리일 뿐 — 두려움 제거용.");
}

// S25 디렉터리 요약 (table)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "지도 완성 — 디렉터리 요약", n: 29 });
  tbl(s, {
    head: ["디렉터리", "역할", "담당 주차"],
    colW: [2.6, 6.73, 3.0],
    rows: [
      ["src/", "핵심 C — 토크나이저부터 VFS까지", "1~15주 전체"],
      ["ext/", "확장 — fts5 · rtree · misc", "12 · 13주"],
      ["tool/", "생성기 4종 — lemon · mkkeywordhash …", "1 · 4 · 5주"],
      ["test/", "Tcl 테스트 1,199개", "14주"],
      ["doc/ · 기타", "문서 아카이브 · 배포 지원", "참고"],
    ],
    rowH: 0.62,
  });
  band(s, "이제 길을 아는 상태에서 빌드를 본다", { y: 5.5 });
  s.addNotes("블록 마무리. 다음 블록: 빌드 파이프라인.");
}

// S26 정독 12개 파일 (colored chips)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T4", title: "우리가 정독할 12개 파일 — 색은 계층의 색", n: 30 });
  const picks = [
    ["shell.c", "3주", 0], ["prepare.c", "3주", 0],
    ["tokenize.c", "4주", 1], ["parse.y", "5주", 2],
    ["select.c · expr.c", "6주", 3], ["func.c", "8주", 3],
    ["where.c", "9주", 3], ["vdbe.c", "7주", 4],
    ["btree.c", "10주", 5], ["pager.c · wal.c", "11주", 6],
    ["os_unix.c", "12주", 7], ["series.c", "13주", 3],
  ];
  picks.forEach((pk, i) => {
    const x = MAR + (i % 4) * 3.12, y = 1.72 + Math.floor(i / 4) * 1.06;
    const ly = LAYERS[pk[2]];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 0.88, rectRadius: 0.07, fill: { color: ly.c }, shadow: shadow() });
    s.addText([
      { text: pk[0], options: { fontFace: MONO, fontSize: 13.5, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", breakLine: true } },
      { text: pk[1], options: { fontFace: F, fontSize: 10.5, color: ly.darkTx ? "4A3B0A" : "EAF2FB" } },
    ], { x: x + 0.18, y, w: 2.6, h: 0.88, valign: "middle", margin: 0 });
  });
  s.addText("계층 범례", { x: MAR, y: 5.15, w: 2, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.text, margin: 0 });
  LAYERS.forEach((ly, i) => {
    const x = MAR + (i % 4) * 3.12, y = 5.5 + Math.floor(i / 4) * 0.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 0.26, h: 0.26, rectRadius: 0.03, fill: { color: ly.c } });
    s.addText(`${ly.n} · ${ly.wk}`, { x: x + 0.36, y: y - 0.04, w: 2.7, h: 0.34, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  s.addNotes("계층색 첫 공개 — 이 색이 15주 내내 모든 다이어그램에 재사용된다.");
}

// S27 8계층 첫인상 (stack diagram)
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T4", title: "8계층 아키텍처 — 첫인상", n: 31 });
  s.addText("SQL 한 줄:  SELECT b FROM t WHERE a = 2;", { x: 3.2, y: 1.42, w: 7.2, h: 0.34, align: "center", fontFace: MONO, fontSize: 12.5, bold: true, color: C.primDeep, margin: 0 });
  arrow(s, 6.8, 1.78, 6.8, 2.02, { width: 2 });
  const y0 = 2.08, lh = 0.475, lw = 8.4;
  LAYERS.forEach((ly, i) => {
    const y = y0 + i * (lh + 0.06);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.6, y, w: lw, h: lh, rectRadius: 0.05, fill: { color: ly.c }, shadow: shadow() });
    s.addText([
      { text: `${i + 1} ${ly.n}`, options: { fontFace: F, fontSize: 13.5, bold: true, color: ly.darkTx ? "241D04" : "FFFFFF", breakLine: false } },
    ], { x: 2.85, y, w: 3.3, h: lh, valign: "middle", margin: 0 });
    s.addText(ly.f, { x: 5.7, y, w: 3.7, h: lh, valign: "middle", fontFace: MONO, fontSize: 10, color: ly.darkTx ? "3E3208" : "EAF2FB", margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.25, y: y + 0.055, w: 1.5, h: 0.36, rectRadius: 0.05, fill: { color: C.tint } });
    s.addText(ly.wk, { x: 11.25, y: y + 0.055, w: 1.5, h: 0.36, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: C.primDeep, margin: 0 });
  });
  arrow(s, 6.8, y0 + 8 * (lh + 0.06) - 0.02, 6.8, y0 + 8 * (lh + 0.06) + 0.2, { width: 2 });
  s.addText("파일: test.db (+ -journal / -wal / -shm)", { x: 3.2, y: 6.6, w: 7.2, h: 0.32, align: "center", fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
  s.addText("위 → 아래로 지나간다 · 정식 완성판은 2주", { x: 2.6, y: 6.95, w: 10.2, h: 0.3, align: "center", fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("기준 그림 1호. 매주 T1의 강조판 원본. SQL 입력→파일 출력 방향 강조.");
}

// S28 기준 그림의 운명
{
  const s = p.addSlide();
  frame(s, { block: "저장소 구조", type: "T2", title: "이 그림의 운명 — 매주 돌아온다", n: 32 });
  const y0 = 1.75, lh = 0.44;
  LAYERS.forEach((ly, i) => {
    const y = y0 + i * (lh + 0.07);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR + 0.3, y, w: 5.6, h: lh, rectRadius: 0.05, fill: { color: i === 1 ? ly.c : C.tint }, line: i === 1 ? undefined : { color: C.line, width: 1 } });
    s.addText(`${i + 1} ${ly.n}  ·  ${ly.wk}`, { x: MAR + 0.55, y, w: 5.2, h: lh, valign: "middle", fontFace: F, fontSize: 12, bold: i === 1, color: i === 1 ? (ly.darkTx ? "241D04" : "FFFFFF") : C.muted, margin: 0 });
  });
  s.addText("4주차 로드맵의 모습 (예시)", { x: MAR + 0.3, y: y0 + 8 * (lh + 0.07) + 0.05, w: 5.6, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  card(s, { x: 6.9, y: 1.9, w: 5.93, h: 1.5, fill: C.tint, title: "매주 T1 = 이 그림의 강조판", body: "담당 계층만 원색으로 — 진행 상황이 한눈에", ts: 16 });
  card(s, { x: 6.9, y: 3.6, w: 5.93, h: 1.5, fill: C.tint2, title: "모든 다이어그램이 같은 색", body: "코드 발죽 하이라이트까지 계층색을 따른다", ts: 16 });
  card(s, { x: 6.9, y: 5.3, w: 5.93, h: 1.3, fill: C.accentSoft, title: "지금은 첫인상만", body: "각 계층의 내용은 4주부터 하나씩", ts: 16 });
  s.addNotes("왜 색 규칙이 중요한지 — 15주 연속성의 접착제.");
}

// ---------- D4 섹션: 지도 ② — 빌드 파이프라인 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: "지도 ② — 빌드 파이프라인", bridge: "저장소의 생김새는 봤다", q: "이 트리에서 바이너리는 어떻게 태어나나?", n: 33, total: TOTAL, weekLabel: "1주/15" });
}

// S29 빌드 파이프라인 전체 (diagram)
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T4", title: "빌드 파이프라인 — 도구가 파일을 만들고 파일이 바이너리가 된다", n: 34 });
  s.addText("① 설정", { x: MAR, y: 1.6, w: 2, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.95, w: 2.6, h: 0.85, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.primMid, width: 1 } });
  s.addText("configure", { x: MAR, y: 1.95, w: 2.6, h: 0.85, align: "center", valign: "middle", fontFace: MONO, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  arrow(s, 3.1, 2.37, 3.75, 2.37);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.8, y: 1.95, w: 2.6, h: 0.85, rectRadius: 0.07, fill: { color: C.tint }, line: { color: C.primMid, width: 1 } });
  s.addText("Makefile", { x: 3.8, y: 1.95, w: 2.6, h: 0.85, align: "center", valign: "middle", fontFace: MONO, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
  s.addText("② 생성", { x: 7.0, y: 1.6, w: 2, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  const gens = [["lemon", "parse.y → parse.c"], ["mkkeywordhash", "→ keywordhash.h"], ["mksqlite3c.tcl", "src/ → sqlite3.c"]];
  gens.forEach((g, i) => {
    const x = 7.0 + i * 1.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.95, w: 1.8, h: 0.85, rectRadius: 0.07, fill: { color: C.prim } });
    s.addText([
      { text: g[0], options: { fontFace: MONO, fontSize: 10.5, bold: true, color: "FFFFFF", breakLine: true } },
      { text: g[1], options: { fontFace: MONO, fontSize: 8.5, color: "C9DCEC" } },
    ], { x: x + 0.08, y: 1.95, w: 1.64, h: 0.85, align: "center", valign: "middle", margin: 0 });
  });
  arrow(s, 8.5, 2.85, 8.5, 3.35, { width: 2.5 });
  s.addText("③ 생성물", { x: MAR, y: 3.5, w: 2, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  const outs = [["parse.c", "6,338줄"], ["keywordhash.h", "482줄"], ["opcodes.h", "239줄"], ["sqlite3.c", "271,131줄"]];
  outs.forEach((o, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.85, w: 2.95, h: 0.9, rectRadius: 0.07, fill: { color: C.accentSoft } });
    s.addText([
      { text: o[0], options: { fontFace: MONO, fontSize: 14, bold: true, color: C.accentText, breakLine: true } },
      { text: o[1], options: { fontFace: F, fontSize: 11, color: C.accentText } },
    ], { x, y: 3.85, w: 2.95, h: 0.9, align: "center", valign: "middle", margin: 0 });
  });
  arrow(s, 6.8, 4.8, 6.8, 5.15, { width: 2.5 });
  s.addText("④ 컴파일·링크", { x: MAR, y: 5.2, w: 3, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.2, y: 5.5, w: 3.2, h: 0.95, rectRadius: 0.07, fill: { color: C.primDeep }, shadow: shadow() });
  s.addText("cc → sqlite3 (셸 바이너리)", { x: 5.2, y: 5.5, w: 3.2, h: 0.95, align: "center", valign: "middle", fontFace: F, fontSize: 14, bold: true, color: C.white, margin: 0 });
  s.addText("줄 수 version-3.54.1 실측", { x: 10.4, y: 5.9, w: 2.4, h: 0.3, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  s.addNotes("4단 구조: 설정→생성→생성물→바이너리. 38장에서 같은 그림이 요약판으로 재등장.");
}

// S30 configure (rows+log)
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T2", title: "configure — 환경을 탐색해 Makefile을 만든다", n: 35 });
  rows3(s, [
    { lead: "환경 탐색", desc: "컴파일러 · Tcl · 기능 플래그 — 빌드 환경마다 다른 부분만 가려낸다" },
    { lead: "결과물은 Makefile 하나", desc: "이후 모든 결정은 Makefile 안에서 — 재현 가능한 빌드" },
    { lead: "우리는 CFLAGS만 정하면 된다", desc: "디버그 옵션 4개 (43장) — 나머지는 기본값", },
  ], { rowH: 0.85, y: 1.55 });
  codePanel(s, {
    y: 4.95, h: 1.55, size: 12.5,
    header: "실제 configure 출력 (수업 빌드 환경)",
    lines: [
      "Checking for tclsh9.0...no",
      "Checking for tclsh8.6.../usr/bin/tclsh8.6",
      "Creating Makefile from Makefile.in...",
    ],
    hl: [1],
  });
  s.addNotes("로그 발죽도 실측. Tcl은 lemon·mksqlite3c용.");
}

// S31 T3 Makefile 규칙
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T3", title: "Makefile 규칙 읽기 — 타깃 : 의존성 + 명령", n: 36 });
  codePanel(s, {
    y: 1.7, h: 2.8, size: 13.5,
    header: "main.mk : parse.c · keywordhash.h 규칙 · v3.54.1",
    lines: [
      "parse.c:   $(TOP)/src/parse.y lemon$(B.exe)",
      "    cp $(TOP)/src/parse.y .",
      "    ./lemon$(B.exe) $(OPT_FEATURE_FLAGS) $(OPTS) -S parse.y",
      "",
      "keywordhash.h:   mkkeywordhash$(B.exe)",
      "    ./mkkeywordhash$(B.exe) > $@",
    ],
    hl: [0, 4],
    note: "parse.y가 바뀌면 lemon이 다시 돈다 — '누가 누구를 만드는지'가 파일에 적혀 있다",
  });
  band(s, "생성기가 언제 실행되는지는 사람이 아니라 Makefile이 결정한다", { y: 5.35 });
  s.addNotes("Makefile 문법 30초 교실. 탭은 표시상 4칸.");
}

// S32 T3 lemon
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T3", title: "lemon — 문법 파일이 C 파서가 된다", n: 37 });
  codePanel(s, {
    y: 1.7, h: 2.0, size: 13.5,
    header: "src/parse.y : 최상위 규칙 중 · v3.54.1",
    lines: [
      "cmd ::= select(X).  {",
      "  SelectDest dest = {SRT_Output, 0, 0, 0, 0, 0, 0};",
      "  ...",
      "}",
    ],
    hl: [0],
  });
  card(s, { x: MAR, y: 4.15, w: 6.0, h: 1.55, fill: C.tint, title: "parse.y  2,173줄", body: "문법 + 각 규칙에서 실행될 C 코드", ts: 17 });
  card(s, { x: 6.8, y: 4.15, w: 6.03, h: 1.55, fill: C.accentSoft, title: "parse.c  6,338줄", body: "lemon이 만든 상태 테이블 파서 (생성물)", ts: 17 });
  arrow(s, 6.55, 4.9, 6.78, 4.9, { width: 2.5 });
  s.addNotes("규칙 하나 맛보기 — 본체는 5주. 화살표: 2,173→6,338.");
}

// S33 T3 mkkeywordhash
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T3", title: "mkkeywordhash — 키워드 한 줄이 토큰 하나", n: 38 });
  codePanel(s, {
    y: 1.7, h: 2.15, size: 13.5,
    header: "tool/mkkeywordhash.c : aKeywordTable[] · v3.54.1",
    lines: [
      "static Keyword aKeywordTable[] = {",
      "  { \"ABORT\",   \"TK_ABORT\",  CONFLICT|TRIGGER, 0 },",
      "  { \"ACTION\",  \"TK_ACTION\", FKEY,             0 },",
      "  /* ... 이 표가 keywordhash.h의 완전 해시로 변한다 */",
      "};",
    ],
    hl: [1, 2],
    note: "4주 시연(변경 1호)에서 이 표에 한 줄을 추가한다 — 문법은 없으니 파싱은 안 되지만",
  });
  band(s, "생성물 keywordhash.h(482줄)는 이 표를 기계에 유리한 형태로 재배치한 것", { y: 5.35 });
  s.addNotes("시연 1호 예고 슬라이드. 4주의 발판.");
}

// S34 T3 mksqlite3c
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T3", title: "mksqlite3c.tcl — src/ 전체를 한 파일로", n: 39 });
  codePanel(s, {
    y: 1.7, h: 1.75, size: 12.5,
    header: "main.mk : sqlite3.c 규칙 · v3.54.1",
    lines: [
      "sqlite3.c:  .target_source sqlite3.h $(TOP)/tool/mksqlite3c.tcl ...",
      "    $(B.tclsh) $(TOP)/tool/mksqlite3c.tcl $(AMALGAMATION_GEN_FLAGS) $(EXTRA_SRC)",
    ],
    hl: [1],
  });
  card(s, { x: MAR, y: 3.95, w: 6.0, h: 1.55, fill: C.tint, title: "271,131줄", body: "amalgamation sqlite3.c — 배포 단위", ts: 24 });
  card(s, { x: 6.8, y: 3.95, w: 6.03, h: 1.55, fill: C.tint2, title: "왜 하나로?", body: "컴파일러 최적화 단위 · 의존성 없는 배포", ts: 16 });
  band(s, "수업에서는 분리 트리로 읽는다 — amalgamation은 2주에 '생성물'로 다시", { y: 5.9 });
  s.addNotes("amalgamation 실측 줄 수. 분리 트리 원칙 재확인.");
}

// S35 생성물 목록 표
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T2", title: "생성물 명단 — 트리에 없는 파일들", n: 40 });
  tbl(s, {
    head: ["생성물", "생성기", "줄 수 (실측)", "재생성"],
    colW: [3.4, 3.9, 2.4, 2.63],
    rows: [
      ["parse.c (+parse.h)", "lemon ← parse.y", "6,338", "make"],
      ["keywordhash.h", "mkkeywordhash", "482", "make"],
      ["opcodes.h", "mkopcodeh.tcl", "239", "make"],
      ["sqlite3.c", "mksqlite3c.tcl", "271,131", "make sqlite3.c"],
    ],
    rowH: 0.66,
  });
  band(s, "공통점: git 트리에 없다 — 빌드할 때 태어난다", { y: 5.15 });
  s.addText("version-3.54.1 · build/ 실측", { x: MAR, y: 5.85, w: 5, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("이 표 자체가 '생성물 판별법' — 없는 파일이 생기면 생성물부터 의심.");
}

// S36 원칙 (big)
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T2", title: "빌드의 철칙", n: 41 });
  s.addText("생성된 파일은\n손대지 않는다.", { x: MAR, y: 1.8, w: 12.3, h: 2.0, fontFace: F, fontSize: 44, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(s, [
    { lead: "다음 빌드에서 덮어쓴다", desc: "parse.c를 고쳐도 lemon이 다시 만들면 사라진다" },
    { lead: "원본은 항상 생성기 쪽", desc: "고칠 곳은 parse.y · aKeywordTable[] — 생성물이 아니다" },
  ], { y: 3.95, rowH: 0.95 });
  band(s, "낯선 파일을 보면 먼저 묻는다: \"너 생성물이니?\"", { y: 5.9 });
  s.addNotes("4·5주 시연이 이 원칙의 실연 — 키워드 추가를 mkkeywordhash.c에서 함.");
}

// S37 빌드 출력 읽기 (code)
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T2", title: "make 출력 읽기 — 무엇이 지나가는가", n: 42 });
  codePanel(s, {
    y: 1.7, h: 2.9, size: 12,
    header: "make sqlite3 실제 출력 (수업 빌드 환경)",
    lines: [
      "cc -g -o mkkeywordhash ... tool/mkkeywordhash.c",
      "./mkkeywordhash > keywordhash.h",
      "cc -g -o lemon tool/lemon.c",
      "cp .../src/parse.y .",
      "./lemon ... -S parse.y",
      "tclsh .../tool/mksqlite3c.tcl ...",
      "gcc -o sqlite3 shell.c sqlite3.c ...",
    ],
    hl: [1, 4, 5, 6],
    note: "29장 파이프라인 그림의 각 단계가 로그 한 줄씩 — 그림과 로그가 짝이다",
  });
  band(s, "첫 빌드 1~2분 — 수업 전에 완료해 두고 화면에서는 재생만", { y: 5.55 });
  s.addNotes("로그도 실측에서 추린 것. 29장 그림과 대응시키며 읽기.");
}

// S38 파이프라인 요약 (diagram)
{
  const s = p.addSlide();
  frame(s, { block: "빌드 파이프라인", type: "T4", title: "한 장 요약 — 도구에서 바이너리까지", n: 43 });
  const st = [
    ["도구", "tool/\nlemon · mkkeywordhash\nmksqlite3c.tcl", C.tint, C.primDeep],
    ["생성물", "parse.c · keywordhash.h\nopcodes.h · sqlite3.c", C.accentSoft, C.accentText],
    ["오브젝트", "cc가 번역한 .o\n(중간 산물)", C.tint2, C.text],
    ["바이너리", "sqlite3 셸\n./sqlite3 :memory:", C.primDeep, "FFFFFF"],
  ];
  const bw = 2.78, y0 = 2.1, bh = 2.3;
  st.forEach((t, i) => {
    const x = MAR + i * (bw + 0.44);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: bh, rectRadius: 0.09, fill: { color: t[2] }, shadow: shadow() });
    s.addText(t[0], { x: x + 0.2, y: y0 + 0.2, w: bw - 0.4, h: 0.45, fontFace: F, fontSize: 19, bold: true, color: t[3], margin: 0 });
    s.addText(t[1], { x: x + 0.2, y: y0 + 0.78, w: bw - 0.4, h: 1.3, fontFace: F, fontSize: 12, color: t[3], margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 3) arrow(s, x + bw + 0.05, y0 + bh / 2, x + bw + 0.39, y0 + bh / 2, { width: 3 });
  });
  band(s, "이 흐름을 아는 순간 'make가 뭘 하는지'에 대한 두려움이 사라진다", { y: 5.1 });
  s.addText("빌드 블록 정리 · 다음: 왜 디버그 빌드인가", { x: MAR, y: 5.85, w: 8, h: 0.3, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  s.addNotes("29장의 요약판 — 시험에 나올 그림 1순위.");
}

// ---------- D5 섹션: 관찰 도구 — 디버그 빌드 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: "관찰 도구 — 디버그 빌드", bridge: "빌드의 전 과정을 알았다", q: "코드를 '볼 수 있게' 만드는 빌드는 무엇인가?", n: 44, total: TOTAL, weekLabel: "1주/15" });
}

// S39 왜 디버그 빌드 (compare)
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "왜 디버그 빌드인가 — 최적화는 관찰을 지운다", n: 45 });
  card(s, { x: MAR, y: 1.8, w: 6.0, h: 3.3, fill: C.tint2, title: "-O2 (출시 빌드)", body: "", ts: 17 });
  [["변수가 사라진다", "레지스터에만 존재 — gdb print 불가"],
   ["함수가 인라인된다", "호출 스택이 실제 코드와 어긋남"],
   ["switch가 점프 테이블로", "7주 시연의 next 진행이 불가능"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.text, breakLine: true } },
      { text: r[1], options: { fontSize: 11.5, color: C.muted, breakLine: i < 2 } },
    ], { x: MAR + 0.3, y: 2.5 + i * 0.85, w: 5.5, h: 0.85, fontFace: F, margin: 0 });
  });
  card(s, { x: 6.8, y: 1.8, w: 6.03, h: 3.3, fill: C.tint, title: "-O0 -g (수업 빌드)", body: "", ts: 17 });
  [["변수가 그대로 산다", "print p->aMem[1] 가능"],
   ["호출 스택이 정직하다", "bt가 소스 구조와 일치"],
   ["한 줄씩 실행된다", "3주 gdb · 7주 opcode 추적의 전제"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.primDeep, breakLine: true } },
      { text: r[1], options: { fontSize: 11.5, color: C.muted, breakLine: i < 2 } },
    ], { x: 7.1, y: 2.5 + i * 0.85, w: 5.5, h: 0.85, fontFace: F, margin: 0 });
  });
  band(s, "동작은 같다 — 관찰 가능성이 다를 뿐. 그래서 강의용은 -O0", { y: 5.5 });
  s.addNotes("computed goto 경고는 7주 시연 큐시트에도 명시.");
}

// S40 -O0 -g (rows)
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "-O0 -g — 두 개의 플래그가 하는 일", n: 46 });
  rows3(s, [
    { lead: "-O0", desc: "최적화 끔 — 제어 흐름·변수가 소스 그대로 보존된다" },
    { lead: "-g", desc: "심볼 + 소스 라인 정보 — gdb가 '파일:함수'로 말하게 한다" },
    { lead: "이것이 시연의 전제", desc: "3주 브레이크포인트 5개 · 7주 display p->aMem[1] — 전부 이 빌드에서" },
  ], { rowH: 1.25 });
  band(s, "느리다? — 강의용 바이너리의 속도는 아무래도 좋다", { y: 5.6 });
  s.addNotes("성능 불평 미리 차단.");
}

// S41 SQLITE_DEBUG
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "SQLITE_DEBUG — 코드가 자기 검사를 켠다", n: 47 });
  rows3(s, [
    { lead: "assert()가 살아난다", desc: "출시 빌드에서 꺼져 있던 수천 개의 내부 불변식 검사" },
    { lead: "검증 함수 활성", desc: "sqlite3VdbeAssertMayAbort 등 — 가상머신 무결성 자체 점검" },
    { lead: "14주에 전부 회수", desc: "assert · ALWAYS · NEVER · testcase()가 만드는 '계기판' 문화" },
  ], { rowH: 1.25 });
  card(s, { x: MAR, y: 5.35, w: 12.33, h: 1.0, fill: C.tint, title: "정리: 정의는 3줄, 효과는 강의 전체 — 관찰과 검증을 동시에", ts: 15 });
  s.addNotes("SQLITE_DEBUG가 내부 검증의 마스터 스위치.");
}

// S42 EXPLAIN COMMENTS (code - real output)
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "EXPLAIN COMMENTS — 교재가 되는 출력", n: 48 });
  codePanel(s, {
    y: 1.66, h: 3.5, size: 10.5,
    header: "./sqlite3 :memory: — EXPLAIN SELECT b FROM t WHERE a=2; (수업 빌드 실측)",
    lines: [
      "addr  opcode         p1    p2    p3    p4             p5  comment",
      "----  -------------  ----  ----  ----  -------------  --  ----------------",
      "0     Init           0     8     0                    0   Start at 8",
      "1     OpenRead       0     2     0     2              0   root=2 iDb=0; t",
      "3     Integer        2     1     0                    0   r[1]=2",
      "4     SeekRowid      0     7     1                    0   intkey=r[1]",
      "5     Column         0     1     2                    0   r[2]= cursor 0 column 1",
      "6     ResultRow      2     1     0                    0   output=r[2]",
      "7     Halt           0     0     0                    0",
      "8     Transaction    0     0     1     0              1   usesStmtJournal=0",
      "9     Goto           0     1     0                    0",
    ],
    hl: [5, 6],
    size2: 0,
  });
  band(s, "comment 컬럼이 이 플래그의 산물 — 이 표가 3주·7주의 교재가 된다", { y: 5.5 });
  s.addNotes("실측 출력 그대로(Explain 행 1줄은 간추림). 이 예제가 강의 전체를 관통.");
}

// S43 수업 빌드 플래그 (code)
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "수업 빌드 — 이 명령 그대로 재현된다", n: 49 });
  codePanel(s, {
    y: 1.7, h: 2.5, size: 14,
    header: "학생 실습 명령 (유인물과 동일)",
    lines: [
      "git clone https://github.com/sqlite/sqlite.git",
      "cd sqlite && git checkout version-3.54.1",
      "mkdir build && cd build",
      "../configure CFLAGS=\"-O0 -g -DSQLITE_DEBUG \\",
      "    -DSQLITE_ENABLE_EXPLAIN_COMMENTS\"",
      "make sqlite3",
    ],
    hl: [3, 4, 5],
    note: "요구: Linux · gcc · tclsh · git — 이외 의존성 없음 (약 500MB)",
  });
  band(s, "시험·시연 전부 이 빌드 기준 — 시스템 sqlite3와 무관", { y: 5.3 });
  s.addNotes("실제로 방금 이 명령으로 빌드한 바이너리가 다음 시연 주인공.");
}

// S44 시연 바이너리 사양
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "시연 바이너리 사양 — 무대 위 주인공", n: 50 });
  card(s, { x: MAR, y: 1.8, w: 6.0, h: 1.6, fill: C.tint, title: "SQLite 3.54.1 · debug", body: "version-3.54.1 (2026-10-16) 디버그 빌드", ts: 18 });
  card(s, { x: 6.8, y: 1.8, w: 6.03, h: 1.6, fill: C.tint2, title: "사전 빌드 완료", body: "수업은 빌드가 끝난 상태에서 시작", ts: 18 });
  card(s, { x: MAR, y: 3.6, w: 6.0, h: 1.6, fill: C.tint2, title: "make는 마지막 몇 줄만", body: "화면에서 전체 빌드를 기다리게 하지 않는다", ts: 16 });
  card(s, { x: 6.8, y: 3.6, w: 6.03, h: 1.6, fill: C.accentSoft, title: "첫 명령 = .version", body: "화면 버전 배지와 출력이 일치함을 매주 확인", ts: 16 });
  band(s, "버전 표기 규칙: 표지 배지 · 발죽 헤더 · 푸터 · 터미널이 전부 3.54.1", { y: 5.65 });
  s.addNotes("44장은 강의 운영 규칙 정리.");
}

// S45 디버그 빌드가 바꾸는 것 (table)
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "디버그 빌드가 바꾸는 것 — 관찰 가능성", n: 51 });
  tbl(s, {
    head: ["관찰 항목", "기본 빌드", "수업 디버그 빌드"],
    colW: [4.6, 3.6, 4.13],
    rows: [
      ["변수 값 관찰 (gdb print)", "부분적", "완전"],
      ["한 줄씩 실행 (next)", "틀어짐", "소스 그대로"],
      ["EXPLAIN P4 주석", "없음", "있음"],
      ["assert 내부 검사", "꺼짐", "켜짐"],
      ["SQL 동작 자체", "동일", "동일"],
    ],
    rowH: 0.58,
  });
  band(s, "마지막 행이 핵심 — 빌드는 프로그램을 바꾸지 않는다, 우리를 바꾼다", { y: 5.35 });
  s.addNotes("마지막 행 강조 — 동작 동일.");
}

// S46 환경 대안 (rows+chips)
{
  const s = p.addSlide();
  frame(s, { block: "디버그 빌드", type: "T2", title: "환경 대안 — Linux가 없어도 된다", n: 52 });
  rows3(s, [
    { lead: "WSL2 (Windows)", desc: "가장 무난 — Ubuntu 설치 후 동일 명령" },
    { lead: "Docker", desc: "어디서나 동일 — 유인물에 Dockerfile 제공" },
    { lead: "학과 서버 (SSH)", desc: "노트북 사양 무관 — 빌드만 서버에서" },
  ], { rowH: 1.15 });
  band(s, "공통 요구: Linux · gcc · tclsh · git · 약 500MB — 그 외 아무것도", { y: 5.3 });
  s.addNotes("트러블슈팅 3종. 유인물에 상세.");
}

// ---------- D6 섹션: 탐색 도구와 첫 실행 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "탐색 도구와 첫 실행", bridge: "관찰 가능한 바이너리가 준비됐다", q: "코드를 찾아다니는 발은 무엇인가?", n: 53, total: TOTAL, weekLabel: "1주/15" });
}

// S47 탐색 도구의 3기능 (diagram)
{
  const s = p.addSlide();
  frame(s, { block: "탐색 도구", type: "T2", title: "탐색 도구의 3기능 — 가설 확인의 무기", n: 54 });
  const fns = [
    ["정의로 점프", "\"이 타입의 실체가 어디?\"", "clangd · ctags"],
    ["참조 찾기", "\"이 함수를 누가 부르지?\"", "clangd · cscope"],
    ["호출 계층", "\"여기서 파일까지 어떻게?\"", "clangd · cflow"],
  ];
  fns.forEach((f, i) => {
    const x = MAR + i * 4.22;
    card(s, { x, y: 1.9, w: 3.95, h: 2.6, fill: i === 0 ? C.tint : C.tint2 });
    s.addText(f[0], { x: x + 0.24, y: 2.15, w: 3.5, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.primDeep, margin: 0 });
    s.addText(f[1], { x: x + 0.24, y: 2.85, w: 3.5, h: 0.6, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
    s.addText(f[2], { x: x + 0.24, y: 3.85, w: 3.5, h: 0.4, fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
  });
  band(s, "3기능 = 8장의 '확인' 단계를 기계에게 대행시키는 것", { y: 5.1 });
  s.addNotes("각 기능마다 어떤 질문에 대답하는지로 설명.");
}

// S48 clangd (flow)
{
  const s = p.addSlide();
  frame(s, { block: "탐색 도구", type: "T2", title: "clangd — compile_commands.json이 열쇠", n: 55 });
  const steps = [["bear -- make", "빌드를 지켜보며\n컴파일 명령 기록"], ["compile_commands.json", "파일별 컴파일 옵션\n지도"], ["clangd (LSP)", "에디터에서 정의·참조·\n호출 계층"]];
  steps.forEach((st, i) => {
    const x = MAR + i * 4.22;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.0, w: 3.95, h: 2.2, rectRadius: 0.09, fill: { color: i === 2 ? C.prim : C.tint }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.22, y: 2.2, w: 3.5, h: 0.75, fontFace: MONO, fontSize: 14.5, bold: true, color: i === 2 ? "FFFFFF" : C.primDeep, margin: 0 });
    s.addText(st[1], { x: x + 0.22, y: 3.0, w: 3.5, h: 1.0, fontFace: F, fontSize: 12, color: i === 2 ? "C9DCEC" : C.muted, margin: 0 });
    if (i < 2) arrow(s, x + 3.98, 3.1, x + 4.2, 3.1, { width: 2.5 });
  });
  band(s, "세팅 순서는 유인물 — 3주 gdb와 함께 이번 주 안에 끝낸다", { y: 5.0 });
  s.addNotes("bear 없이도 bear 대안 유인물에 있음.");
}

// S49 ctags/cscope (two cards)
{
  const s = p.addSlide();
  frame(s, { block: "탐색 도구", type: "T2", title: "ctags · cscope — 낮은 임계값의 대안", n: 56 });
  card(s, { x: MAR, y: 1.85, w: 6.0, h: 3.0, fill: C.tint2 });
  s.addText("ctags", { x: MAR + 0.3, y: 2.05, w: 5.4, h: 0.45, fontFace: F, fontSize: 20, bold: true, color: C.primDeep, margin: 0 });
  [["유니버설 태그", "심볼 → 위치 색인 하나"], ["에디터 무관", "vim · less 에서도 점프"], ["10초 세팅", "ctags -R 하나로 생성"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.text, breakLine: true } },
      { text: r[1], options: { fontSize: 12, color: C.muted, breakLine: i < 2 } },
    ], { x: MAR + 0.3, y: 2.6 + i * 0.72, w: 5.4, h: 0.72, fontFace: F, margin: 0 });
  });
  card(s, { x: 6.8, y: 1.85, w: 6.03, h: 3.0, fill: C.tint2 });
  s.addText("cscope", { x: 7.1, y: 2.05, w: 5.5, h: 0.45, fontFace: F, fontSize: 20, bold: true, color: C.primDeep, margin: 0 });
  [["호출 그래프 질의", "\"이 함수를 누가 부르나\" 전용"], ["커널 커뮤니티 표준", "거대 C 프로젝트 검증 도구"], ["2주 시연에서 사용", "cflow와 함께 open 호출 그래프"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.text, breakLine: true } },
      { text: r[1], options: { fontSize: 12, color: C.muted, breakLine: i < 2 } },
    ], { x: 7.1, y: 2.6 + i * 0.72, w: 5.5, h: 0.72, fontFace: F, margin: 0 });
  });
  band(s, "clangd가 안 되면 ctags부터 — 도구는 수단, 질문이 목적", { y: 5.4 });
  s.addNotes("2주 시연에서 cflow가 등장 — 복선.");
}

// S50 도구는 슬라이드에 안 들어간다 (big)
{
  const s = p.addSlide();
  frame(s, { block: "탐색 도구", type: "T2", title: "강의 원칙", n: 57 });
  s.addText("도구 화면은\n슬라이드에 넣지 않는다.", { x: MAR, y: 1.85, w: 12.3, h: 2.0, fontFace: F, fontSize: 44, bold: true, color: C.prim, margin: 0, lineSpacingMultiple: 1.12 });
  rows3(s, [
    { lead: "도구 화면은 재현성이 낮다", desc: "버전·테마마다 달라지는 UI — 6개월 뒤 복습이 안 된다" },
    { lead: "슬라이드는 발췌만", desc: "헤더의 파일:함수 로 직접 찾아가게 한다 — 도구는 각자의 것" },
  ], { y: 3.95, rowH: 0.95 });
  band(s, "도구 세팅 · 사용법 = 유인물과 실습의 몫", { y: 5.85 });
  s.addNotes("왜 강의 슬라이드에 IDE 스크린샷이 없는지 — 원칙 선언.");
}

// S51 유인물 (rows)
{
  const s = p.addSlide();
  frame(s, { block: "탐색 도구", type: "T2", title: "유인물 — 오늘 배포", n: 58 });
  rows3(s, [
    { lead: "① 환경 세팅 가이드", desc: "클론 · 체크아웃 · 디버그 빌드 · WSL/Docker 대안" },
    { lead: "② 도구 세팅", desc: "clangd + bear · ctags · gdb 기본 명령 카드" },
    { lead: "③ 스크립트 모음", desc: "week01.sh — 오늘 시연 전체를 그대로 재현" },
  ], { rowH: 1.25 });
  band(s, "목표: 다음 주까지 52장 체크리스트 전부 통과", { y: 5.6 });
  s.addNotes("weekNN 스크립트 관습도 이때 소개.");
}

// S52 체크리스트
{
  const s = p.addSlide();
  frame(s, { block: "탐색 도구", type: "T2", title: "준비물 체크리스트 — 완료 기준까지", n: 59 });
  const items = [
    ["클론", "git clone sqlite/sqlite 성공"],
    ["버전 고정", "git checkout version-3.54.1"],
    ["디버그 빌드", "make sqlite3 — 오류 0"],
    ["버전 확인", "./sqlite3 :memory: 에서 .version → 3.54.1"],
    ["clangd", "sqlite3.c 에서 정의로 점프 성공"],
  ];
  items.forEach((it, i) => {
    const y = 1.7 + i * 0.86;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 0.55, h: 0.55, rectRadius: 0.08, fill: { color: C.bg }, line: { color: C.prim, width: 1.5 } });
    s.addText([
      { text: it[0], options: { bold: true, fontSize: 15, color: C.text, breakLine: false } },
    ], { x: MAR + 0.85, y: y - 0.02, w: 3.2, h: 0.6, fontFace: F, valign: "middle", margin: 0 });
    s.addText(it[1], { x: 4.3, y: y - 0.02, w: 8.4, h: 0.6, fontFace: MONO, fontSize: 12.5, color: C.muted, valign: "middle", margin: 0 });
    if (i < 4) s.addShape(p.shapes.LINE, { x: MAR, y: y + 0.72, w: 12.33, h: 0, line: { color: C.line, width: 0.75 } });
  });
  band(s, "다섯 개 전부 ✓ 이면 다음 주부터 실습 만실 충전", { y: 6.15 });
  s.addNotes("완료 기준이 구체적인 게 핵심 — '해봤다'가 아니라 '출력을 봤다'.");
}

// S53 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(s, { block: "시연", type: "T6", title: "시연 ①② — 터미널로 갑니다", n: 60 });
  card(s, { x: MAR, y: 1.7, w: 12.33, h: 1.05, fill: C.tint, title: "목표: 빌드 산물을 눈으로 확인 · 버전 일치 확인 · 첫 실행", ts: 16 });
  card(s, { x: MAR, y: 2.95, w: 6.0, h: 1.75, fill: C.tint2, title: "흐름", body: "① 태그 확인 + make 마지막 줄\n② wc -l 생성물 3종\n③ :memory: 셸 + .version + .help", ts: 15 });
  card(s, { x: 6.8, y: 2.95, w: 6.03, h: 1.75, fill: C.tint2, title: "준비", body: "week01.sh (사전 빌드 완료)\n예상 5분 · 실패 시 스크린샷 대비", ts: 15 });
  band(s, "돌아와서 할 질문: \"왜 .version이 첫 명령일까?\"", { y: 5.05 });
  s.addNotes("T6 큐 형식: 목표·흐름·기대·질문. 스크립트 일괄 실행이 원칙.");
}

// S54 시연① (T6)
{
  const s = p.addSlide();
  frame(s, { block: "시연", type: "T6", title: "시연 ① — 빌드의 마지막 장면", n: 61 });
  term(s, {
    y: 1.7, h: 2.5,
    lines: [
      "$ git checkout version-3.54.1",
      "HEAD is now at 555e07ef ...",
      "$ make",
      "... (이미 완료된 빌드 — 마지막 링크만 재생)",
      "gcc -o sqlite3 shell.c sqlite3.c ...",
    ],
  });
  card(s, { x: MAR, y: 4.5, w: 6.0, h: 1.3, fill: C.tint2, title: "기대 출력", body: "링크 완료 후 프롬프트 복귀 — 오류 없음", ts: 14.5 });
  card(s, { x: 6.8, y: 4.5, w: 6.03, h: 1.3, fill: C.accentSoft, title: "질문", body: "\"빌드는 언제 했을까?\" — 정답: 수업 전", ts: 14.5 });
  s.addNotes("화면에서 전체 빌드를 기다리지 않는다 — 원칙의 실연.");
}

// S55 시연② (T6)
{
  const s = p.addSlide();
  frame(s, { block: "시연", type: "T6", title: "시연 ② — 생성물의 크기와 첫 실행", n: 62 });
  term(s, {
    y: 1.66, h: 3.6, size: 12.5,
    lines: [
      "$ wc -l parse.c keywordhash.h sqlite3.c",
      "   6338 parse.c",
      "    482 keywordhash.h",
      " 271131 sqlite3.c",
      "$ ./sqlite3 :memory:",
      "sqlite> .version",
      "3.54.1 2026-10-16 14:45:20 555e07ef...",
      "sqlite> .help",
      "... (도트 명령 목차)",
    ],
  });
  card(s, { x: MAR, y: 5.55, w: 12.33, h: 1.0, fill: C.accentSoft, title: "기대: .version 출력이 슬라이드 버전 배지와 동일한 문자열 — 질문: \"왜 첫 명령일까?\"", ts: 14.5 });
  s.addNotes("버전 표기 규칙의 실천 장면. 출력은 실측.");
}

// S56 회수 (T6)
{
  const s = p.addSlide();
  frame(s, { block: "시연", type: "T6", title: "돌아와서 — 버전이 다르면 어쩌나", n: 63 });
  card(s, { x: MAR, y: 1.75, w: 12.33, h: 1.35, fill: C.tint, title: "질문: \"내 노트북 sqlite3는 3.x.y 다른 버전인데, 괜찮은가?\"", ts: 17 });
  rows3(s, [
    { lead: "강의는 고정 태그 기준", desc: "모든 발취·그림·시연은 version-3.54.1 — 여러분 빌드도 같은 태그" },
    { lead: "슬라이드에 라인 번호가 없는 이유", desc: "함수명으로 찾게 한다 — 버전이 바뀌어도 슬라이드가 안 깨진다" },
    { lead: "시스템 sqlite3와 무관", desc: "우리는 ./sqlite3 (우리 빌드)를 쓴다 — PATH 순서만 주의" },
  ], { y: 3.35, rowH: 1.0 });
  s.addNotes("버전 표기 규칙의 '왜'를 학생 질문으로 정착시킴.");
}

// S57 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 64 });
  const stmts = [
    ["큰 코드는 4단계로 읽는다", "지도 · 진입점 · 계층 · 변경 — 순서가 기술이다"],
    ["생성물을 구분하라", "parse.c · keywordhash.h · opcodes.h · sqlite3.c — 만든 도구를 고친다"],
    ["관찰 가능한 빌드가 기본", "-O0 -g + SQLITE_DEBUG — 코드가 아니라 우리를 위한 빌드"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 0 ? C.tint : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: C.primMid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("3문장 시험 후보.");
}

// S58 4단계와 15주 (T7 recap)
{
  const s = p.addSlide();
  frame(s, { block: "정리", type: "T7", title: "다시 보는 4단계 — 각 단계의 주차", n: 65 });
  const mini = [["지도", "1~2주", "저장소 · API · 8계층"], ["진입점", "3주", "SELECT 한 줄의 일生"], ["계층", "4~12주", "토크나이저 → VFS"], ["변경", "시연 4호", "키워드·문법·함수·VFS"]];
  mini.forEach((m, i) => {
    const x = MAR + i * 3.17;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.0, w: 2.9, h: 2.0, rectRadius: 0.09, fill: { color: i === 0 ? C.prim : C.tint }, shadow: shadow() });
    s.addText(m[0], { x: x + 0.2, y: 2.2, w: 2.5, h: 0.5, fontFace: F, fontSize: 19, bold: true, color: i === 0 ? "FFFFFF" : C.text, margin: 0 });
    s.addText(m[1], { x: x + 0.2, y: 2.78, w: 2.5, h: 0.4, fontFace: F, fontSize: 14, bold: true, color: i === 0 ? "FFC46B" : C.primDeep, margin: 0 });
    s.addText(m[2], { x: x + 0.2, y: 3.22, w: 2.5, h: 0.6, fontFace: F, fontSize: 11.5, color: i === 0 ? "C9DCEC" : C.muted, margin: 0 });
    if (i < 3) arrow(s, x + 2.92, 3.0, x + 3.15, 3.0, { width: 2 });
  });
  band(s, "오늘 우리는 ①지도의 절반을 완성했다 — 나머지 절반은 다음 주", { y: 4.85 });
  s.addText("방법론은 여기서 끝이 아니라 15주 내내 같은 문장으로 반복된다", { x: MAR, y: 5.55, w: 12.33, h: 0.3, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  s.addNotes("5장 요약 + 진행 체크.");
}

// S59 다음 주 예고 (T7)
{
  const s = p.addSlide();
  frame(s, { block: "정리", type: "T7", title: "다음 주 — 지도 그리기: 공개 API와 8계층", n: 66 });
  rows3(s, [
    { lead: "sqlite3.h — 바깥세상과의 계약", desc: "불투명 타입 4개 · 핵심 API 8개 — 사용자에게 보이는 전부" },
    { lead: "sqliteInt.h — 안쪽 계약", desc: "struct sqlite3 · Vdbe · Parse · Table · Expr · Select" },
    { lead: "8계층 기준 그림 완성", desc: "오늘 본 첫인상이 정식판이 된다 — 색 규칙 확정" },
  ], { rowH: 1.15 });
  card(s, { x: MAR, y: 5.25, w: 12.33, h: 1.0, fill: C.accentSoft, title: "미리 해볼 것: sqlite3.h 를 열어 앞부분 100줄 훑어오기", ts: 15 });
  s.addNotes("예습이 가벼워야 다음 주 첫 10분이 편함.");
}

// S60 읽어볼 것 + 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(s, { dark: true, block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 67 });
  rows3(s, [
    { lead: "arch.html", desc: "아키텍처 개관 — 다음 주 교재의 원문 (sqlite.org)" },
    { lead: "저장소 README.md", desc: "빌드·구조 공식 안내 — 오늘 내용의 교차 검증" },
    { lead: "sqlite3.h 앞부분", desc: "주석 달린 공개 API — 예습" },
  ], { y: 1.8, rowH: 1.15, dark: true });
  s.addText("SQLite 소스 분석 — 다음 주: 지도 그리기", { x: MAR, y: 5.35, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: MAR, y: 5.8, w: 9, h: 0.35, fontFace: F, fontSize: 12, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 6.3, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("1 / 15주", { x: 8.1, y: 6.42, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("마무리. 다음 주 표지 예고로 끝.");
}

// ---------- 저장 ----------
p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week01_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 60 slides"));
