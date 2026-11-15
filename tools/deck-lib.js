// deck-lib.js — SQLite 소스 분석 강의 공통 덱 컴포넌트 (week02+ 공용)
// week01.js는 독립 실행 파일로 유지; 이후 주차는 이 라이브러리를 require 한다.
const F = "Malgun Gothic", MONO = "Consolas";
const W = 13.33, H = 7.5, MAR = 0.5;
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

function frame(p, s, { dark = false, block = "", type = "", title = "", n, total, weekLabel }) {
  const mut = dark ? C.onDarkMut : C.muted;
  if (block) s.addText(block, { x: MAR, y: 0.26, w: 9, h: 0.3, fontFace: F, fontSize: 10.5, bold: true, color: dark ? C.primMid : C.prim, charSpacing: 2, margin: 0 });
  if (type) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 12.35, y: 0.24, w: 0.48, h: 0.3, rectRadius: 0.05, fill: { color: dark ? C.darkPanel : C.tint } });
    s.addText(type, { x: 12.35, y: 0.24, w: 0.48, h: 0.3, align: "center", valign: "middle", fontFace: F, fontSize: 10, bold: true, color: dark ? C.primMid : C.prim, margin: 0 });
  }
  if (title) s.addText(title, { x: MAR, y: 0.52, w: 11.7, h: 0.66, fontFace: F, fontSize: 26, bold: true, color: dark ? C.white : C.text, margin: 0 });
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${weekLabel}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: mut, margin: 0 });
  s.addText(`${n} / ${total}`, { x: 12.0, y: 7.12, w: 0.83, h: 0.26, align: "right", fontFace: F, fontSize: 9, color: mut, margin: 0 });
}

function rows3(p, s, items, { x = MAR, y = 1.7, w = 12.33, rowH = 1.5, dark = false } = {}) {
  items.forEach((it, i) => {
    const yy = y + i * rowH;
    s.addText(String(i + 1).padStart(2, "0"), { x, y: yy, w: 1.0, h: 0.8, fontFace: F, fontSize: 40, bold: true, color: C.primMid, margin: 0 });
    s.addText(it.lead, { x: x + 1.25, y: yy + 0.02, w: w - 1.3, h: 0.42, fontFace: F, fontSize: 18, bold: true, color: dark ? C.white : C.text, margin: 0 });
    s.addText(it.desc, { x: x + 1.25, y: yy + 0.46, w: w - 1.3, h: 0.6, fontFace: F, fontSize: 13.5, color: dark ? C.onDarkMut : C.muted, margin: 0 });
  });
}

function codePanel(p, s, { x = MAR, y = 1.62, w = 12.33, h, header, lines, hl = [], size = 13, note, noteY }) {
  if (header) s.addText(header, { x: x + 0.06, y: y - 0.34, w: w, h: 0.3, fontFace: MONO, fontSize: 11, color: C.muted, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: C.codeBg }, shadow: shadow() });
  // 자동 축소: 줄바꿈 감안한 실제 높이가 패널 안에 들어올 때까지 폰트 축소 (하단 넘침 방지)
  const availW = w - 0.5, availH = h - 0.26;
  let fs = size;
  const effLines = (f) => lines.reduce((acc, ln) => acc + Math.max(1, Math.ceil((ln.length * f * 0.62) / 72 / availW)), 0);
  while (fs > 8 && effLines(fs) * fs * 1.12 * 1.28 / 72 > availH) fs -= 0.5;
  const runs = [];
  lines.forEach((ln, i) => runs.push({ text: ln.length ? ln : " ", options: { color: hl.includes(i) ? C.codeHl : C.codeTx, bold: hl.includes(i), breakLine: true } }));
  s.addText(runs, { x: x + 0.25, y: y + 0.13, w: availW, h: availH, fontFace: MONO, fontSize: fs, valign: "top", margin: 0, lineSpacingMultiple: 1.12 });
  if (note) {
    const ny = noteY !== undefined ? noteY : y + h + 0.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: ny, w: 0.1, h: 0.34, rectRadius: 0.02, fill: { color: C.accent } });
    s.addText(note, { x: x + 0.22, y: ny - 0.02, w: w - 0.3, h: 0.4, fontFace: F, fontSize: 13, color: C.text, margin: 0 });
  }
}

function band(p, s, text, { y = 5.95, x = MAR, w = 12.33 } = {}) {
  s.addShape(p.shapes.RECTANGLE, { x, y, w, h: 0.58, fill: { color: C.tint } });
  s.addText(text, { x: x + 0.25, y, w: w - 0.5, h: 0.58, valign: "middle", fontFace: F, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
}

function card(p, s, { x, y, w, h, fill = C.tint2, line = C.line, title, body, titleColor = C.primDeep, bodyColor = C.muted, ts = 15, bs = 12.5, align = "left", tY }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: line, width: 1 }, shadow: shadow() });
  if (title) s.addText(title, { x: x + 0.22, y: tY !== undefined ? tY : y + 0.22, w: w - 0.44, h: 0.5, fontFace: F, fontSize: ts, bold: true, color: titleColor, margin: 0, align });
  if (body) s.addText(body, { x: x + 0.22, y: (tY !== undefined ? tY : y + 0.22) + 0.5, w: w - 0.44, h: 0.8, fontFace: F, fontSize: bs, color: bodyColor, margin: 0, align });
}

// 화살촉은 항상 끝점 (x2,y2)에 — 좌상향 대각선은 flipH/flipV로 방향 유지
function arrow(p, s, x1, y1, x2, y2, { color = C.primMid, width = 2 } = {}) {
  const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
  s.addShape(p.shapes.LINE, { x, y, w, h, flipH: x2 < x1, flipV: y2 < y1, line: { color, width, endArrowType: "triangle" } });
}

function term(p, s, { x = MAR, y, w = 12.33, h, lines, size = 13 }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: C.codeBg }, shadow: shadow() });
  const runs = [];
  lines.forEach((ln) => {
    const isCmd = ln.startsWith("$ ") || ln.startsWith("sqlite> ");
    runs.push({ text: ln.length ? ln : " ", options: { color: isCmd ? C.codeHl : C.codeTx, bold: isCmd, breakLine: true } });
  });
  s.addText(runs, { x: x + 0.25, y: y + 0.14, w: w - 0.5, h: h - 0.28, fontFace: MONO, fontSize: size, valign: "top", margin: 0, lineSpacingMultiple: 1.18 });
}

function tbl(p, s, { x = MAR, y = 1.75, w = 12.33, colW, head, rows, fs = 13, rowH = 0.52, hlRow = -1 }) {
  const data = [head.map((t) => ({ text: t, options: { fill: { color: C.prim }, color: "FFFFFF", bold: true, fontFace: F, fontSize: fs, align: "left", valign: "middle" } }))];
  rows.forEach((r, ri) => data.push(r.map((t, ci) => ({ text: t, options: { fill: { color: ri === hlRow ? C.accentSoft : ri % 2 ? C.tint2 : C.bg }, color: ci === 0 ? C.primDeep : C.text, bold: ci === 0, fontFace: F, fontSize: fs, align: "left", valign: "middle" } }))));
  s.addTable(data, { x, y, w, colW, border: { pt: 0.75, color: C.line }, rowH });
}

// T5 추적 슬라이드: 왼쪽 호출 스택(현재 강조) + 오른쪽 코드 발죽 — 3주에 확립한 템플릿
function t5(p, s, { stack, cur, header, lines, hl = [], note, size = 12.5, stackTitle = "호출 스택" }) {
  const sx = MAR, sw = 3.7, y0 = 1.72, fh = 0.56;
  s.addText(stackTitle, { x: sx, y: y0 - 0.34, w: sw, h: 0.28, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  stack.forEach((fn, i) => {
    const y = y0 + i * (fh + 0.14);
    const isCur = i === cur;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: sx, y, w: sw, h: fh, rectRadius: 0.06, fill: { color: isCur ? LAYERS[0].c : C.tint }, shadow: isCur ? shadow() : undefined });
    s.addText(fn, { x: sx + 0.16, y, w: sw - 0.3, h: fh, valign: "middle", fontFace: MONO, fontSize: isCur ? 12.5 : 11.5, bold: isCur, color: isCur ? "FFFFFF" : C.muted, margin: 0 });
    if (i < stack.length - 1) s.addShape(p.shapes.LINE, { x: sx + 0.45, y: y + fh + 0.02, w: 0, h: 0.1, line: { color: C.primMid, width: 1.5 } });
  });
  const cx = sx + sw + 0.35, cw = W - MAR - cx;
  codePanel(p, s, { x: cx, y: y0, w: cw, h: 3.55, header, lines, hl, size });
  if (note) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.75, w: 0.1, h: 0.34, rectRadius: 0.02, fill: { color: C.accent } });
    s.addText(note, { x: MAR + 0.22, y: 5.73, w: 12.0, h: 0.4, fontFace: F, fontSize: 13.5, color: C.text, margin: 0 });
  }
}

// 8계층 기준 그림 — 매주 T1·필요 곳에 재사용
function layerStack(p, s, { x = 2.6, y0 = 2.08, lw = 8.4, lh = 0.475, gap = 0.06, compact = false, hl = [], sql = true }) {
  if (sql) {
    s.addText("SQL 한 줄:  SELECT b FROM t WHERE a = 2;", { x: 3.2, y: y0 - 0.66, w: 7.2, h: 0.34, align: "center", fontFace: MONO, fontSize: compact ? 11 : 12.5, bold: true, color: C.primDeep, margin: 0 });
    arrow(p, s, x + lw / 2, y0 - 0.3, x + lw / 2, y0 - 0.06, { width: 2 });
  }
  LAYERS.forEach((ly, i) => {
    const y = y0 + i * (lh + gap);
    const dim = hl.length && !hl.includes(i);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: lw, h: lh, rectRadius: 0.05, fill: { color: dim ? C.tint : ly.c }, line: dim ? { color: C.line, width: 1 } : undefined });
    s.addText(`${i + 1} ${ly.n}`, { x: x + 0.25, y, w: 3.3, h: lh, valign: "middle", fontFace: F, fontSize: compact ? 11.5 : 13.5, bold: true, color: dim ? C.muted : (ly.darkTx ? "241D04" : "FFFFFF"), margin: 0 });
    s.addText(ly.f, { x: x + 3.1, y, w: lw - 3.3, h: lh, valign: "middle", fontFace: MONO, fontSize: compact ? 8.5 : 10, color: dim ? C.muted : (ly.darkTx ? "3E3208" : "EAF2FB"), margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + lw + 0.25, y: y + 0.055, w: 1.5, h: 0.36, rectRadius: 0.05, fill: { color: hl.includes(i) ? ly.c : C.tint } });
    s.addText(ly.wk, { x: x + lw + 0.25, y: y + 0.055, w: 1.5, h: 0.36, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: hl.includes(i), color: hl.includes(i) ? (ly.darkTx ? "241D04" : "FFFFFF") : C.primDeep, margin: 0 });
  });
  if (sql) {
    const yb = y0 + 8 * (lh + gap) - 0.02;
    arrow(p, s, x + lw / 2, yb, x + lw / 2, yb + 0.22, { width: 2 });
    s.addText("파일: test.db (+ -journal / -wal / -shm)", { x: 3.2, y: yb + 0.26, w: 7.2, h: 0.32, align: "center", fontFace: MONO, fontSize: compact ? 10.5 : 12, bold: true, color: C.primDeep, margin: 0 });
  }
}

// 15주 4단계 로드맵 (T1-2) — weekNo: 1~15 강조
function roadmap(p, s, weekNo, handoff) {
  const phases = [
    { t: "Ⅰ 들어가기", weeks: [["1", "방법론·빌드"], ["2", "지도: API·8계층"], ["3", "쿼리 하나의 일生"]] },
    { t: "Ⅱ 위에서 아래로", weeks: [["4", "토크나이저"], ["5", "파서·Lemon"], ["6", "코드 생성"], ["7", "VDBE"], ["8", "중간정리·함수"]] },
    { t: "Ⅲ 아래에서 위로", weeks: [["9", "플래너"], ["10", "B-Tree·포맷"], ["11", "Pager·WAL"], ["12", "VFS"]] },
    { t: "Ⅳ 엽과 종합", weeks: [["13", "vtab·FTS5·JSON"], ["14", "테스트·커밋"], ["15", "종합·일반화"]] },
  ];
  const colW = 2.92, gap = 0.21, x0 = MAR, y0 = 1.62;
  phases.forEach((ph, pi) => {
    const x = x0 + pi * (colW + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: colW, h: 0.5, rectRadius: 0.06, fill: { color: C.darkPanel } });
    s.addText(ph.t, { x: x + 0.15, y: y0, w: colW - 0.3, h: 0.5, valign: "middle", fontFace: F, fontSize: 13.5, bold: true, color: C.white, margin: 0 });
    ph.weeks.forEach((wk, wi) => {
      const yy = y0 + 0.62 + wi * 0.62;
      const isCur = parseInt(wk[0]) === weekNo;
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: yy, w: colW, h: 0.52, rectRadius: 0.05, fill: { color: isCur ? C.accent : "1B4670" }, line: isCur ? { color: C.accent, width: 1.5 } : undefined });
      s.addText(`${wk[0]}주  ${wk[1]}`, { x: x + 0.15, y: yy, w: colW - 0.3, h: 0.52, valign: "middle", fontFace: F, fontSize: 12, bold: isCur, color: isCur ? C.white : C.onDarkMut, margin: 0 });
    });
  });
  s.addText(handoff.note, { x: MAR, y: 5.28, w: 12.33, h: 0.35, fontFace: F, fontSize: 13, color: C.onDarkMut, margin: 0 });
  const aw = 1.62;
  handoff.agenda.forEach((a, i) => {
    const x = MAR + i * (aw + 0.085);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 5.85, w: aw, h: 0.44, rectRadius: 0.06, fill: { color: i === 0 ? C.accent : C.darkPanel } });
    s.addText(`${i + 1} ${a}`, { x, y: 5.85, w: aw, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: i === 0, color: C.white, margin: 0 });
  });
  s.addText(handoff.inherit, { x: MAR, y: 6.5, w: 12.33, h: 0.3, fontFace: F, fontSize: 11.5, color: C.primMid, margin: 0 });
}

// 서브 섹션 구분 슬라이드 — 이야기의 장(章) 전환 (다크 배경)
function section(p, s, { idx, of, title, bridge, q, n, total, weekLabel }) {
  s.background = { color: C.dark };
  s.addText(String(idx).padStart(2, "0"), { x: 9.7, y: 1.7, w: 3.3, h: 1.9, align: "right", fontFace: F, fontSize: 110, bold: true, color: C.darkPanel, margin: 0 });
  s.addText(`섹션 ${idx} / ${of}`, { x: MAR, y: 1.55, w: 6, h: 0.38, fontFace: F, fontSize: 14, bold: true, color: C.accent, charSpacing: 2, margin: 0 });
  s.addText(title, { x: MAR, y: 2.05, w: 9.6, h: 1.0, fontFace: F, fontSize: 31, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: MAR, y: 3.3, w: 3.2, h: 0, line: { color: C.accent, width: 2.5 } });
  s.addText(`지난 이야기 ▸ ${bridge}`, { x: MAR, y: 3.58, w: 11.6, h: 0.45, fontFace: F, fontSize: 14.5, color: C.onDarkMut, margin: 0 });
  s.addText(`이번 장의 질문 ▸ ${q}`, { x: MAR, y: 4.18, w: 11.6, h: 0.65, fontFace: F, fontSize: 19, bold: true, color: C.white, margin: 0 });
  for (let i = 0; i < of; i++) {
    s.addShape(p.shapes.OVAL, { x: MAR + i * 0.44, y: 5.7, w: 0.24, h: 0.24, fill: { color: i < idx ? C.accent : "1B4670" } });
  }
  s.addText(`SQLite 소스 분석 · 3.54.1 · ${weekLabel}`, { x: MAR, y: 7.12, w: 5, h: 0.26, fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addText(`${n} / ${total}`, { x: 12.0, y: 7.12, w: 0.83, h: 0.26, align: "right", fontFace: F, fontSize: 9, color: C.onDarkMut, margin: 0 });
  s.addNotes(`섹션 ${idx}/${of} — ${title}. 다리: ${bridge} / 질문: ${q}`);
}

// 오늘의 이야기 — 주차 서사 아치 (로드맵 바로 다음 장, 5박자)
function storyArc(p, s, { logline, beats, n, total, weekLabel }) {
  frame(p, s, { block: "오늘의 이야기", type: "T1", title: "오늘의 이야기 — 다섯 박자", n, total, weekLabel });
  s.addText(logline, { x: MAR, y: 1.55, w: 12.3, h: 0.75, fontFace: F, fontSize: 19, bold: true, color: C.prim, margin: 0 });
  const bw = 2.26, gap = 0.26, y0 = 2.75;
  const tags = ["질문", "단서", "추적", "증명", "예고"];
  beats.forEach((b, i) => {
    const x = MAR + i * (bw + gap);
    s.addShape(p.shapes.OVAL, { x: x + 0.02, y: y0, w: 0.52, h: 0.52, fill: { color: i === 0 ? C.accent : C.prim } });
    s.addText(String(i + 1), { x: x + 0.02, y: y0, w: 0.52, h: 0.52, align: "center", valign: "middle", fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
    s.addText(tags[i], { x: x + 0.68, y: y0 + 0.06, w: bw - 0.7, h: 0.4, fontFace: F, fontSize: 15, bold: true, color: C.primDeep, margin: 0 });
    s.addText(b[0], { x: x + 0.02, y: y0 + 0.72, w: bw - 0.1, h: 0.42, fontFace: F, fontSize: 13.5, bold: true, color: C.text, margin: 0 });
    s.addText(b[1], { x: x + 0.02, y: y0 + 1.18, w: bw - 0.1, h: 1.15, fontFace: F, fontSize: 11, color: C.muted, margin: 0, lineSpacingMultiple: 1.15 });
    if (i < 4) arrow(p, s, x + bw + 0.02, y0 + 0.26, x + bw + gap - 0.02, y0 + 0.26, { width: 2 });
  });
  band(p, s, "이 다섯 박자가 오늘의 목차입니다 — 각 섹션이 한 박자씩 담당합니다", { y: 5.85 });
  s.addNotes(`서사: ${logline}`);
}

module.exports = { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap, section, storyArc };
