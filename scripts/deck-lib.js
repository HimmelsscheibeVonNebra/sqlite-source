// deck-lib.js — SQLite 소스 분석 강의 공통 디자인 시스템 (전 주차 공용)
// 사용법:
//   const makeLib = require("./deck-lib");
//   const lib = makeLib(pres, { week: 7, foot: "SQLite 소스 분석 · 7주 — VDBE", total: 72 });
//   const s = lib.newSlide(); lib.chrome(s, {kicker, title, type}); ...
// 색·폰트·헬퍼는 1주차 덱과 동일. 8계층색(LAYERS)과 버전 배지 규칙이 여기서 확정된다.
const DECKDATA = require("./deck-data.json");

module.exports = function (pres, cfg) {
  cfg.total = cfg.total || 72;
  const W = 13.33, H = 7.5, M = 0.6;
  const C = {
    ink: "0B2239",      // deep petrol navy (dark bg)
    inkCard: "132C47",  // card on dark
    inkSoft: "1B3A5C",  // ghost elements on dark
    bg: "FFFFFF",
    pri: "044A64",      // sqlite teal-blue
    acc: "D97706",      // amber accent
    accSoft: "F6E3C6",
    txt: "1E293B",
    mut: "5B6B7C",
    light: "F1F5F9",
    lmut: "9DB0C3",
    tint: "EDF3F7",
    tint2: "F7FAFC",
    lineC: "D9E2EA",
    codeBg: "0F1B2D",
    codeTx: "E7EEF6",
    codeMut: "8CA1B7",
    codeHl: "F5B04C",
    ok: "2F7D4F"
  };
  const KR = "Malgun Gothic", MONO = "Courier New";
  const VER = "SQLite " + DECKDATA.version;

  // 8-layer palette — 모든 주차·다이어그램이 이 색을 따른다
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
  const WLABELS = ["방법론·빌드", "API·8계층", "쿼리 일생", "토크나이저", "파서·Lemon", "코드 생성", "VDBE", "정리·함수", "플래너", "B-Tree 포맷", "Pager·WAL", "VFS", "확장 vtab", "테스트·역사", "종합"];

  const sh = () => ({ type: "outer", color: "1E293B", blur: 7, offset: 2, angle: 60, opacity: 0.14 });
  const bu = () => ({ code: "2022", indent: 12 });

  let pageNo = 0;
  function newSlide(dark) {
    const s = pres.addSlide();
    pageNo++;
    s.background = { color: dark ? C.ink : C.bg };
    return s;
  }
  // chrome(s, {kicker, title, type, dark}) — 킥커·제목·타입칩·푸터(버전 배지) 자동
  function chrome(s, o) {
    const dark = !!o.dark;
    const kc = dark ? C.lmut : C.mut, tc = dark ? "FFFFFF" : C.txt;
    if (o.kicker) s.addText(o.kicker, { x: M, y: 0.30, w: 8.5, h: 0.32, fontSize: 11, fontFace: KR, color: kc, margin: 0, charSpacing: 1 });
    if (o.type) {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: W - M - 1.02, y: 0.28, w: 1.02, h: 0.30, rectRadius: 0.05, fill: { color: dark ? C.inkCard : C.tint }, line: { color: dark ? C.inkSoft : C.lineC, width: 0.75 } });
      s.addText(o.type, { x: W - M - 1.02, y: 0.28, w: 1.02, h: 0.30, align: "center", fontSize: 10, fontFace: MONO, color: dark ? C.lmut : C.pri, margin: 0 });
    }
    if (o.title) s.addText(o.title, { x: M, y: 0.60, w: W - 2 * M - 1.1, h: 0.66, fontSize: 26, bold: true, fontFace: KR, color: tc, margin: 0 });
    s.addText(cfg.foot, { x: M, y: 7.08, w: 6.4, h: 0.28, fontSize: 9.5, fontFace: KR, color: dark ? C.lmut : C.mut, margin: 0 });
    s.addText(VER + " · " + cfg.week + "주차/15 · " + pageNo + "/" + cfg.total, { x: W - M - 5.4, y: 7.08, w: 5.4, h: 0.28, align: "right", fontSize: 9.5, fontFace: MONO, color: dark ? C.lmut : C.mut, margin: 0 });
  }
  function card(s, x, y, w, h, fill, line) {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.055, fill: { color: fill }, line: line ? { color: line, width: 0.75 } : { color: fill, width: 0 }, shadow: sh() });
  }
  // codeCard: T3 코드 발췌 카드. o={x,y,w,h,file,lines[[text,mode]],caption,fs} mode 0보통/1하이라이트/2뮤트
  function codeCard(s, o) {
    const x = o.x, y = o.y, w = o.w, h = o.h, fs = o.fs || 13;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
    s.addText("SQLite " + DECKDATA.version + " — " + o.file, { x: x + 0.22, y: y + 0.14, w: w - 0.44, h: 0.3, fontSize: 11, fontFace: MONO, color: C.codeHl, margin: 0 });
    s.addShape(pres.shapes.LINE, { x: x + 0.22, y: y + 0.5, w: w - 0.44, h: 0, line: { color: "22344B", width: 0.75 } });
    const items = o.lines.map(function (L) {
      return { text: L[0], options: { breakLine: true, color: L[1] === 1 ? C.codeHl : (L[1] === 2 ? C.codeMut : C.codeTx) } };
    });
    s.addText(items, { x: x + 0.22, y: y + 0.6, w: w - 0.4, h: h - 0.75, fontSize: fs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.12, margin: 0 });
    if (o.caption) s.addText(o.caption, { x: x + 0.02, y: y + h + 0.08, w: w, h: 0.34, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  }
  // termCard: 터미널 카드. lines mode 0 명령($)/1 출력/2 뮤트
  function termCard(s, o) {
    const x = o.x, y = o.y, w = o.w, h = o.h;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: C.ink }, line: { color: C.inkSoft, width: 0.75 }, shadow: sh() });
    s.addText(o.title || "terminal", { x: x + 0.22, y: y + 0.13, w: w - 0.44, h: 0.28, fontSize: 10.5, fontFace: MONO, color: C.lmut, margin: 0 });
    s.addShape(pres.shapes.LINE, { x: x + 0.22, y: y + 0.47, w: w - 0.44, h: 0, line: { color: C.inkSoft, width: 0.75 } });
    const items = o.lines.map(function (L) {
      if (L[1] === 0) return { text: L[0], options: { breakLine: true, color: C.codeHl, bold: true } };
      if (L[1] === 2) return { text: L[0], options: { breakLine: true, color: C.lmut } };
      return { text: L[0], options: { breakLine: true, color: C.codeTx } };
    });
    s.addText(items, { x: x + 0.22, y: y + 0.58, w: w - 0.44, h: h - 0.72, fontSize: o.fs || 13, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.16, margin: 0 });
  }
  function bullets(s, items, x, y, w, h, o) {
    o = o || {};
    const arr = items.map(function (t) { return { text: t, options: { bullet: bu(), breakLine: true } }; });
    s.addText(arr, { x: x, y: y, w: w, h: h, fontSize: o.fs || 14.5, fontFace: KR, color: o.color || C.txt, valign: "top", paraSpaceAfter: o.gap == null ? 8 : o.gap, lineSpacingMultiple: 1.12, margin: 0 });
  }
  function arrowR(s, x, y, len) {
    s.addShape(pres.shapes.LINE, { x: x, y: y, w: len, h: 0, line: { color: C.mut, width: 1.4, endArrowType: "triangle" } });
  }
  function arrowD(s, x, y, len) {
    s.addShape(pres.shapes.LINE, { x: x, y: y, w: 0, h: len, line: { color: C.mut, width: 1.4, endArrowType: "triangle" } });
  }
  function noteChip(s, x, y, w, text) {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.42, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.75 } });
    s.addText(text, { x: x + 0.15, y: y, w: w - 0.3, h: 0.42, fontSize: 12, fontFace: KR, color: "7A4A05", valign: "middle", margin: 0 });
  }
  // 15주 트랙 표시기 (T1용)
  function weekTrack(s, cur, label) {
    const bw = 0.5, gap = 0.115, total = 15 * bw + 14 * gap;
    const x0 = (W - total) / 2;
    for (let i = 1; i <= 15; i++) {
      const x = x0 + (i - 1) * (bw + gap);
      const isCur = i === cur;
      const done = i < cur;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: x, y: 6.05, w: bw, h: 0.5, rectRadius: 0.05,
        fill: { color: isCur ? C.acc : (done ? C.tint : C.tint2) },
        line: { color: isCur ? C.acc : C.lineC, width: isCur ? 0.9 : 0.6 }
      });
      s.addText(String(i), { x: x, y: 6.05, w: bw, h: 0.5, align: "center", valign: "middle", fontSize: 13, bold: isCur, fontFace: KR, color: isCur ? "FFFFFF" : (done ? C.pri : C.mut), margin: 0 });
    }
    if (label) s.addText(label, { x: (W - 7) / 2, y: 6.63, w: 7, h: 0.3, align: "center", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  }
  // 그림 A — 15주 진행 순서 (cur 주 강조)
  function diagramA(s, cur) {
    function phaseRow(y, weeks, label, sub) {
      const bw = 1.34, gap = 0.135, x0 = M;
      s.addText(label, { x: x0, y: y, w: 6.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
      s.addText(sub, { x: x0 + 4.2, y: y, w: 7.5, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
      weeks.forEach(function (i, k) {
        const x = x0 + k * (bw + gap);
        const isCur = i === cur, done = i < cur;
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x, y: y + 0.38, w: bw, h: 1.18, rectRadius: 0.05, fill: { color: isCur ? C.acc : (done ? C.tint : C.tint2) }, line: { color: isCur ? C.acc : C.lineC, width: isCur ? 1.2 : 0.7 } });
        s.addText(String(i) + "주", { x: x, y: y + 0.46, w: bw, h: 0.34, align: "center", fontSize: 14, bold: true, fontFace: KR, color: isCur ? "FFFFFF" : (done ? C.pri : C.txt), margin: 0 });
        s.addText(WLABELS[i - 1], { x: x + 0.04, y: y + 0.82, w: bw - 0.08, h: 0.66, align: "center", fontSize: 9.5, fontFace: KR, color: isCur ? "FFF6E8" : C.mut, valign: "top", margin: 0 });
      });
    }
    phaseRow(1.62, [1, 2, 3, 4, 5, 6, 7, 8], "P1~P2", "들어가기(1~3) → 위에서 아래로(4~8)");
    phaseRow(4.42, [9, 10, 11, 12, 13, 14, 15], "P3~P4", "아래에서 위로(9~12) → 엽과 종합(13~15)");
    arrowD(s, 11.9, 3.4, 0.85);
  }
  // 그림 B — 8계층 아키텍처. hl: 강조할 계층 index 배열(0-base), note: 우하단 각주(선택)
  function diagramB(s, hl, note) {
    hl = hl || [];
    const bx = 1.72, bw = 9.2, rh = 0.47, gy = 0.065, y0 = 1.86;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx, y: 1.42, w: bw, h: 0.36, rectRadius: 0.05, fill: { color: C.pri } });
    s.addText("공개 계약 — src/sqlite3.h  (바깥세상과의 인터페이스, 2주)", { x: bx + 0.2, y: 1.42, w: bw - 0.4, h: 0.36, fontSize: 11.5, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
    LAYERS.forEach(function (L, i) {
      const y = y0 + i * (rh + gy);
      const on = hl.indexOf(i) >= 0;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx, y: y, w: bw, h: rh, rectRadius: 0.04, fill: { color: L[3], transparency: on ? 12 : 88 }, line: { color: L[3], width: on ? 1.6 : 0.9 } });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx + 0.09, y: y + 0.075, w: 0.32, h: 0.32, rectRadius: 0.03, fill: { color: on ? "FFFFFF" : L[3] } });
      s.addText(String(i + 1), { x: bx + 0.09, y: y + 0.075, w: 0.32, h: 0.32, align: "center", valign: "middle", fontSize: 11, bold: true, fontFace: KR, color: on ? L[3] : "FFFFFF", margin: 0 });
      s.addText(L[0], { x: bx + 0.5, y: y, w: 2.05, h: rh, fontSize: 12.5, bold: true, fontFace: KR, color: on ? "FFFFFF" : C.txt, valign: "middle", margin: 0 });
      s.addText(L[1], { x: bx + 2.6, y: y, w: 5.1, h: rh, fontSize: 10.5, fontFace: MONO, color: on ? "FFFFFF" : C.mut, valign: "middle", margin: 0 });
      s.addText(L[2], { x: bx + 7.75, y: y, w: bw - 7.95, h: rh, align: "right", fontSize: 11, fontFace: KR, color: on ? "FFFFFF" : L[3], bold: true, valign: "middle", margin: 0 });
    });
    const yEnd = y0 + 8 * (rh + gy);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx, y: yEnd + 0.02, w: bw, h: 0.36, rectRadius: 0.05, fill: { color: C.tint }, line: { color: C.lineC, width: 0.8 } });
    s.addText("파일 — 고정 크기 페이지 I/O (read/pread, 12주)", { x: bx + 0.2, y: yEnd + 0.02, w: bw - 0.4, h: 0.36, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    if (hl.length) {
      s.addShape(pres.shapes.LINE, { x: 11.0, y: 1.9, w: 0, h: 4.6, line: { color: C.acc, width: 1.6, endArrowType: "triangle" } });
      s.addText("SQL 한 줄은 8계층을\n위에서 아래로 지난다", { x: 11.15, y: 2.4, w: 1.9, h: 1.2, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    }
    if (note) s.addText(note, { x: M, y: 6.55, w: 11.6, h: 0.35, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  }
  // T5 추적 표준 레이아웃: 좌측 호출 스택 + 우측 코드 발췌 + 단계 칩
  // o = { step:"3 / 6", stack:[["main()","shell.c"],["shell_exec()","shell.c","cur"]], file:"src/prepare.c : 함수()",
  //       lines:[[txt,mode]], caption:"...", fs:13 }
  function trace(s, o) {
    const sx = M, sw = 3.0, cw = W - 2 * M - sw - 0.4;
    s.addText("호출 스택", { x: sx, y: 1.5, w: sw, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
    const n = o.stack.length, fh = 0.52, fg = 0.14, sy0 = 1.9;
    o.stack.forEach(function (f, i) {
      const y = sy0 + i * (fh + fg);
      const cur = f[2] === "cur";
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: sx, y: y, w: sw, h: fh, rectRadius: 0.05, fill: { color: cur ? C.acc : (i % 2 ? C.tint2 : C.tint) }, line: { color: cur ? C.acc : C.lineC, width: cur ? 1.2 : 0.6 } });
      s.addText(f[0], { x: sx + 0.14, y: y + 0.03, w: sw - 0.28, h: 0.26, fontSize: 11.5, bold: true, fontFace: MONO, color: cur ? "FFFFFF" : C.txt, margin: 0 });
      s.addText(f[1], { x: sx + 0.14, y: y + 0.28, w: sw - 0.28, h: 0.22, fontSize: 9.5, fontFace: MONO, color: cur ? "FFF6E8" : C.mut, margin: 0 });
      if (i < n - 1) arrowD(s, sx + 0.35, y + fh + 0.005, fg - 0.02);
    });
    const stackH = sy0 + n * (fh + fg) - fg;
    codeCard(s, { x: sx + sw + 0.4, y: 1.5, w: cw, h: Math.max(3.6, stackH - 1.5), file: o.file, lines: o.lines, caption: o.caption, fs: o.fs || 13 });
    if (o.step) {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
      s.addText("단계 " + o.step, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    }
  }
  return {
    W: W, H: H, M: M, C: C, KR: KR, MONO: MONO, VER: VER, D: DECKDATA,
    LAYERS: LAYERS, WLABELS: WLABELS, sh: sh, bu: bu,
    newSlide: newSlide, chrome: chrome, card: card, codeCard: codeCard, termCard: termCard,
    bullets: bullets, arrowR: arrowR, arrowD: arrowD, noteChip: noteChip,
    weekTrack: weekTrack, diagramA: diagramA, diagramB: diagramB, trace: trace,
    pageNo: function () { return pageNo; }
  };
};
