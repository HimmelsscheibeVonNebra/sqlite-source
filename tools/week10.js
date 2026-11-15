// week10_sqlite_3.54.1.pptx — 10주: B-Tree와 파일 포맷 (72장)
// 발죽·줄번호·바이트는 전부 version-3.54.1 실측 (upstream/src + test.db hexdump)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "10주 — B-Tree와 파일 포맷";
const T = 78, WK = "10주/15";

// ⑥ B-Tree 주황 계열 팔레트
const OR = {
  main: "E0731D",  // 테이블 리프 0x0D
  mid: "F0A257",   // 테이블 내부 0x05
  deep: "9A5B0A",  // 인덱스 리프 0x0A
  pale: "FBC98C",  // 인덱스 내부 0x02
  soft: "FCEDD6",  // 텍스트 payload
  hi: "FFC46B",    // 정수 payload
  off: "F3F6FA",   // 의미 없는 바이트
  tx: "4A2E08",    // 밝은 배경 위 글자
};

// 바이트 그리드 한 줄 (bytes: [{b:"3b", c:"E0731D", t:"FFFFFF", ln:true}])
function byteRow(s, { x, y, bytes, cw = 0.5, ch = 0.5, size = 12.5 }) {
  bytes.forEach((b, i) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + i * cw, y, w: cw - 0.06, h: ch, rectRadius: 0.03, fill: { color: b.c }, line: b.ln ? { color: C.line, width: 0.75 } : undefined });
    s.addText(b.b, { x: x + i * cw, y, w: cw - 0.06, h: ch, align: "center", valign: "middle", fontFace: MONO, fontSize: size, bold: true, color: b.t || "FFFFFF", margin: 0 });
  });
}
// 색 범례 칩들
function chips(s, { x, y, items, cw = 3.95, ch = 0.44, gap = 0.06, perRow = 3 }) {
  items.forEach((it, i) => {
    const xx = x + (i % perRow) * (cw + gap), yy = y + Math.floor(i / perRow) * (ch + 0.1);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: xx, y: yy, w: cw, h: ch, rectRadius: 0.05, fill: { color: "FFFFFF" }, line: { color: C.line, width: 1 } });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: xx + 0.08, y: yy + 0.09, w: 0.26, h: 0.26, rectRadius: 0.03, fill: { color: it.c } });
    s.addText(it.t, { x: xx + 0.42, y: yy, w: cw - 0.5, h: ch, valign: "middle", fontFace: F, fontSize: 10.5, color: C.text, margin: 0 });
  });
}
// 작은 박스 (그림용)
function gbox(s, { x, y, w, h, txt, fill, mono = true, fs = 12, tc, dash }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: fill }, line: dash ? { color: C.muted, width: 1, dashType: "dash" } : undefined, shadow: dash ? undefined : shadow() });
  s.addText(txt, { x: x + 0.04, y, w: w - 0.08, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color: tc || (fill === OR.main || fill === OR.deep || fill === C.prim || fill === C.primDeep ? "FFFFFF" : OR.tx), margin: 0 });
}
function glab(s, { x, y, w, txt, c, fs = 10, mono = true, align = "center", bold = true }) {
  s.addText(txt, { x, y, w, h: 0.28, align, fontFace: mono ? MONO : F, fontSize: fs, bold, color: c || C.accentText, margin: 0 });
}

// 실측 hexdump 줄 (test.db — CREATE+INSERT 2행, 8,192바이트 = 4,096 × 2페이지)
const HX = {
  l0: "00000000  53 51 4c 69 74 65 20 66  6f 72 6d 61 74 20 33 00  |SQLite format 3.|",
  l10: "00000010  10 00 01 01 00 40 20 20  00 00 00 02 00 00 00 02  |.....@  ........|",
  l20: "00000020  00 00 00 00 00 00 00 00  00 00 00 01 00 00 00 04  |................|",
  l60: "00000060  00 2e 99 b1 0d 00 00 00  01 0f c3 00 0f c3 00 00  |................|",
  fc0: "00000fc0  00 00 00 3b 01 06 17 0f  0f 01 67 74 61 62 6c 65  |...;......gtable|",
  fd0: "00000fd0  74 74 02 43 52 45 41 54  45 20 54 41 42 4c 45 20  |tt.CREATE TABLE |",
  p1000: "00001000  0d 00 00 00 02 0f ec 00  0f f6 0f ec 00 00 00 00  |................|",
  p1fe0: "00001fe0  00 00 00 00 00 00 00 00  00 00 00 00 08 02 03 00  |................|",
  p1ff0: "00001ff0  17 77 6f 72 6c 64 08 01  03 00 17 68 65 6c 6c 6f  |.world.....hello|",
};

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, type: "T1", n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의 · Ⅲ 아래에서 위로", { x: MAR, y: 0.95, w: 10, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: OR.main } });
  s.addText("10주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("B-Tree와 파일 포맷 —\n페이지 · 셀 · 레코드", { x: MAR, y: 2.35, w: 11.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("파일은 페이지의 배열, 페이지는 셀의 배열 — 테이블과 인덱스는 같은 B-Tree 코드로 다룬다", { x: MAR, y: 4.45, w: 11.6, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 플래너 · EQP 키워드 · 루트 페이지 개념      교재: fileformat2.html + btreeInt.h 주석", { x: MAR, y: 5.02, w: 11, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 파일 헤더에도 새겨 있다 (0x60: 00 2e 99 b1)", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("⑥ B-Tree ● 담당 주간. 오늘 교재는 문서(fileformat2.html)와 소스(btreeInt.h 주석·btree.c) 둘 다.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 아래에서 위로 ②: B-Tree", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 10, {
    note: "⑥ B-Tree ● — 문서(fileformat2.html)와 코드(btree.c·btreeInt.h)가 서로를 설명한다 · 오늘의 산출물: 기준 그림 8종 + hexdump 주석 3장",
    agenda: ["파일·헤더", "페이지·셀", "레코드", "구조체", "읽기 경로", "쓰기·balance", "시연·정리"],
    inherit: "지난주가 넘겨준 것: EQP 키워드 · 루트 페이지 개념  →  이번 주가 넘길 것: OP_SeekRowid/OP_Column의 실체 (7주 OP_OpenRead의 p2=루트 페이지가 여기서 해석)",
  });
  s.addNotes("10/15주, Ⅲ단계 2/4. 7주에 약속한 'OP_OpenRead p2=루트 페이지'를 오늘 파일에서 만난다.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "파일은 페이지의 배열, 페이지는 셀의 배열 — 271,131줄의 정체를 바이트에서 확인한다", beats: [["포맷","100B 헤더와 페이지 4종"],["자료구조","BtShared·Btree·MemPage·BtCursor"],["읽기","moveToRoot에서 리프까지 — 이진 탐색"],["쓰기","insertCell과 balance — 형제 재분배"],["다음 주","페이지를 누가 읽어주나 — Pager"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 파일 포맷 — 문서와 코드가 짝 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 5, title: "파일 포맷 — 문서와 코드가 짝", bridge: "플래너까지 위쪽이 끝났다", q: "디스크의 실체는 무슨 모양인가?", n: 4, total: T, weekLabel: WK });
}

// ---------- S3 파일 = 페이지 배열 (T4 기준그림 1)
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T4", title: "파일 = 고정 크기 페이지의 배열", n: 5, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 1.8, w: 11.93, h: 1.75, rectRadius: 0.08, fill: { color: "FFFFFF" }, line: { color: OR.main, width: 2 }, shadow: shadow() });
  const segs = [
    { w: 3.1, c: OR.main, t: "페이지 1\nsqlite_schema 루트\n(100B 파일 헤더 포함)", tc: "FFFFFF" },
    { w: 3.1, c: OR.mid, t: "페이지 2\n테이블 t (리프 0x0D)", tc: OR.tx },
    { w: 2.6, c: OR.soft, t: "페이지 3 …\n(오버플로·프리리스트)", tc: OR.tx },
    { w: 2.6, c: OR.off, t: "페이지 N\n전부 4,096B로 같은 크기", tc: C.muted, ln: true },
  ];
  let sx = 0.82;
  segs.forEach((g) => {
    s.addShape(p.shapes.RECTANGLE, { x: sx, y: 1.98, w: g.w - 0.12, h: 1.4, fill: { color: g.c }, line: g.ln ? { color: C.line, width: 1 } : undefined });
    s.addText(g.t, { x: sx + 0.05, y: 1.98, w: g.w - 0.22, h: 1.4, align: "center", valign: "middle", fontFace: F, fontSize: 11.5, bold: true, color: g.tc, margin: 0 });
    sx += g.w;
  });
  arrow(p, s, 0.9, 3.75, 0.9, 3.42, { color: OR.main, width: 2 });
  glab(s, { x: 1.05, y: 3.78, w: 7.5, txt: "오프셋 = (페이지 번호 − 1) × 4,096   ·   페이지 번호 0 = 없음", align: "left" });
  card(p, s, { x: 9.35, y: 3.55, w: 3.28, h: 0.92, fill: C.tint, title: "test.db 실측", body: "8,192 B = 4,096 × 2페이지", ts: 12.5, bs: 10.5 });
  rows3(p, s, [
    { lead: "크기는 고정, 내용만 다양", desc: "페이지마다 btree / overflow / freelist / ptrmap 역할이 정해진다 (btreeInt.h 주석 실측)" },
    { lead: "btree.c는 '배열 인덱스'로 파일을 본다", desc: "read()도 fseek도 없다 — 페이지 번호를 넘길 뿐 (11주 Pager가 번역)" },
    { lead: "오늘의 관찰 도구", desc: "hexdump — 4,096바이트가 두 개 이어진 8,192바이트를 직접 본다 (63장 시연)" },
  ], { y: 4.55, rowH: 0.76 });
  s.addNotes("기준 그림 1호. test.db는 CREATE+INSERT 2행만 넣어 정확히 2페이지 — 시연용으로 고정(큐시트).");
}

// ---------- S4 100바이트 헤더 필드 표
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "100바이트 파일 헤더 — 페이지 1 앞부분", n: 6, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["오프셋", "크기", "필드", "test.db 실측값"],
    colW: [1.5, 1.1, 5.83, 3.9],
    rows: [
      ["0", "16", "매직 문자열", "\"SQLite format 3\\0\""],
      ["16", "2", "페이지 크기 (1 = 65536)", "0x1000 = 4,096"],
      ["18 · 19", "1×2", "쓰기 · 읽기 포맷 버전", "1 · 1"],
      ["20", "1", "페이지 끝 예약 바이트", "0"],
      ["21~23", "1×3", "payload 비율 (고정 64·32·32)", "40 20 20"],
      ["24", "4", "파일 변경 카운터", "2"],
      ["28", "4", "DB 크기 (페이지 수)", "2"],
      ["32 · 36", "4×2", "프리리스트 시작 · 개수", "0 · 0"],
      ["40", "4", "스키마 쿠키", "1"],
      ["44", "4", "스키마 포맷 버전", "4"],
      ["56", "4", "텍스트 인코딩 (1=UTF-8)", "1"],
      ["92 · 96", "4×2", "version-valid-for · 버전 번호", "2 · 3,054,001 (=3.54.1)"],
    ],
    fs: 11, rowH: 0.36, y: 1.7,
  });
  s.addText("모든 정수는 빅엔디언 — 필드 목록은 btreeInt.h 주석(50~95행)에 코드로도 적혀 있다", { x: MAR, y: 6.56, w: 12.33, h: 0.28, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  s.addNotes("12필드 전부 실측값. 96번 버전 번호 0x002E99B1=3,054,001이 곧 3.54.1.");
}

// ---------- S5 매직 문자열
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "매직 문자열 — 파일의 첫 16바이트", n: 7, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 0.95, size: 12.5,
    header: "test.db 실측 hexdump — 0번지",
    lines: [HX.l0],
    hl: [0],
  });
  const magic = "53 51 4c 69 74 65 20 66 6f 72 6d 61 74 20 33 00".split(" ");
  byteRow(s, { x: 1.72, y: 2.95, bytes: magic.map((b) => ({ b, c: OR.soft, t: OR.tx })), cw: 0.62, ch: 0.52, size: 13 });
  glab(s, { x: 1.72, y: 3.52, w: 9.86, txt: "S   Q   L   i   t   e  (sp) f   o   r   m   a   t  (sp) 3  \\0", c: C.muted, fs: 11 });
  codePanel(p, s, {
    y: 4.05, h: 1.3, size: 12.5,
    header: "src/btreeInt.h : 249행 · v3.54.1",
    lines: [
      "#ifndef SQLITE_FILE_HEADER /* 123456789 123456 */",
      "#  define SQLITE_FILE_HEADER \"SQLite format 3\"",
      "#endif",
    ],
    hl: [1],
    note: "15글자 + NUL = 정확히 16바이트 — 컴파일 시점에 바꿀 수 있지만 그 순간 남의 파일이 된다",
  });
  s.addNotes("hexdump 첫 줄만 봐도 SQLite 파일인지 판정된다. 매직은 열릴 때 100바이트 헤더와 함께 검사된다.");
}

// ---------- S6 페이지 크기·변경 카운터·스키마 쿠키
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "페이지 크기 · 변경 카운터 · 스키마 쿠키", n: 8, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.5, size: 12.5,
    header: "test.db 실측 hexdump — 0x10·0x20 줄",
    lines: [HX.l10, HX.l20],
    hl: [],
  });
  const cards = [
    ["0x10 : 10 00", "페이지 크기 = 4,096", "512~65536의 2의 거듭제곱 · 최초 쓰기 전까지 변경 가능"],
    ["0x18 : 00 00 00 02", "변경 카운터 = 2", "쓰기 커밋마다 +1 — 다른 연결의 캐시 무효화 신호 (11주)"],
    ["0x1C : 00 00 00 02", "DB 크기 = 2페이지", "파일 크기 8,192B와 정확히 일치 — 실측"],
    ["0x28 : 00 00 00 01", "스키마 쿠키 = 1", "CREATE 한 번 = +1 — 6주 \"스키마 바뀌면 재파싱\"의 판단 재료"],
  ];
  cards.forEach((cd, i) => {
    const x = MAR + (i % 2) * 6.3, y = 3.45 + Math.floor(i / 2) * 1.58;
    card(p, s, { x, y, w: 6.03, h: 1.48, fill: i === 3 ? C.accentSoft : C.tint2, title: `${cd[0]}   ${cd[1]}`, body: cd[2], ts: 14, bs: 11.5 });
  });
  s.addText("그 옆 0x2C: 스키마 포맷 4 · 0x38: 인코딩 1 (UTF-8) — 역시 실측", { x: MAR, y: 6.62, w: 12.3, h: 0.26, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  s.addNotes("카운터 2 = DB 생성 1 + INSERT 커밋 1 (실측). 쿠키·카운터는 11주 트랜잭션에서 재회.");
}

// ---------- S7 프리리스트 구조
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "프리리스트 — 빈 페이지들의 연결 리스트", n: 9, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 1.85, w: 3.2, h: 1.15, txt: "페이지 1 (헤더)\n0x20: 첫 trunk = 0\n0x24: 개수 = 0", fill: OR.main, mono: false, fs: 11.5, tc: "FFFFFF" });
  arrow(p, s, 3.9, 2.42, 4.55, 2.42, { width: 2.5 });
  glab(s, { x: 3.66, y: 2.04, w: 1.2, txt: "trunk" });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.55, y: 1.7, w: 4.6, h: 1.5, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: OR.mid, width: 1.5 } });
  s.addText("trunk 페이지 (빈 페이지 목록)", { x: 4.55, y: 1.4, w: 4.6, h: 0.28, align: "center", fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  [["다음 trunk\n4B", 4.7, 1.0, OR.mid], ["k\n4B", 5.76, 0.8, OR.mid], ["빈 페이지 번호\n×k (4B씩)", 6.62, 2.4, OR.soft]].forEach((g) => {
    s.addShape(p.shapes.RECTANGLE, { x: g[1], y: 1.85, w: g[2], h: 1.2, fill: { color: g[3] } });
    s.addText(g[0], { x: g[1], y: 1.85, w: g[2], h: 1.2, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: OR.tx, margin: 0 });
  });
  arrow(p, s, 9.15, 2.45, 9.8, 2.45, { width: 2.5 });
  [0, 1, 2].forEach((i) => gbox(s, { x: 9.85, y: 1.62 + i * 0.56, w: 2.6, h: 0.46, txt: i === 0 ? "빈 페이지 12" : i === 1 ? "빈 페이지 27" : "… (재사용 대기)", fill: OR.off, fs: 11, tc: C.muted, dash: i === 2 }));
  rows3(p, s, [
    { lead: "삭제의 잔해는 사라지지 않는다", desc: "DELETE로 빈 페이지는 프리리스트로 — 파일 크기는 그대로 (59장 freePage2)" },
    { lead: "재활용 먼저", desc: "새 페이지 필요하면 프리리스트에서 꺼낸 다음, 없어야 파일 끝을 늘린다 (58장)" },
    { lead: "test.db는 0 · 0", desc: "방금 만들어 삭제가 없다 — 시연 DB가 단순한 이유" },
  ], { y: 3.75, rowH: 0.92 });
  s.addNotes("trunk-leaf 2단 구조. 헤더 32·36 필드가 입구 — allocate/free(58·59장)와 짝.");
}

// ---------- S8 페이지 4종 표
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "btree 페이지는 딱 4종 — 플래그 1바이트로 구분", n: 10, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["플래그", "종류", "비트 구성 (btreeInt.h 254~258행 실측)", "셀 내용"],
    colW: [1.7, 2.9, 4.53, 3.2],
    rows: [
      ["0x0D", "테이블 리프", "INTKEY(01) + LEAFDATA(04) + LEAF(08)", "rowid + 레코드"],
      ["0x05", "테이블 내부", "INTKEY(01) + LEAFDATA(04)", "자식 ptr(4B) + rowid"],
      ["0x0A", "인덱스 리프", "ZERODATA(02) + LEAF(08)", "키 레코드"],
      ["0x02", "인덱스 내부", "ZERODATA(02)", "자식 ptr(4B) + 키 레코드"],
    ],
    fs: 12.5, rowH: 0.58, hlRow: 0,
  });
  band(p, s, "test.db 실측: 페이지 1(0x64)도 0x0D, 페이지 2(0x1000)도 0x0D — 스키마도 테이블이고 t도 아직 리프 한 층", { y: 5.4 });
  card(p, s, { x: MAR, y: 6.12, w: 12.33, h: 0.72, fill: C.tint2, title: "테이블 = rowid 순서 정렬 · 인덱스 = 키 레코드 순서 정렬 — 정렬 기준만 다른 같은 기계", ts: 13.5 });
  s.addNotes("PTF_* 4비트는 btreeInt.h 254~258행. 4종이지만 골격은 하나 — 다음 장 그림.");
}

// ---------- S9 4종 구조 그림 (T4 기준그림 2)
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T4", title: "같은 뼈대, 셀만 다르다 — 4종 페이지 구조", n: 11, total: T, weekLabel: WK });
  const kinds = [
    ["0x0D 테이블 리프", OR.main, false, "[rowid+레코드]", "셀 = payload길이 + rowid + 레코드"],
    ["0x05 테이블 내부", OR.mid, true, "[ptr+rowid]", "셀 = 자식ptr + rowid (레코드 없음)"],
    ["0x0A 인덱스 리프", OR.deep, false, "[키 레코드]", "셀 = payload길이 + 키 레코드"],
    ["0x02 인덱스 내부", OR.pale, true, "[ptr+키]", "셀 = 자식ptr + payload길이 + 키"],
  ];
  kinds.forEach((k, i) => {
    const x = 0.55 + i * 3.18, y = 1.65, w = 2.98, h = 3.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: "FFFFFF" }, line: { color: k[1], width: 1.75 }, shadow: shadow() });
    s.addShape(p.shapes.RECTANGLE, { x: x + 0.14, y: y + 0.14, w: w - 0.28, h: 0.5, fill: { color: k[1] } });
    s.addText(k[0] + "  헤더 " + (k[2] ? "12B" : "8B"), { x: x + 0.14, y: y + 0.14, w: w - 0.28, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: k[1] === OR.pale ? OR.tx : "FFFFFF", margin: 0 });
    s.addShape(p.shapes.RECTANGLE, { x: x + 0.14, y: y + 0.72, w: w - 0.28, h: 0.34, fill: { color: OR.off } });
    s.addText("셀 포인터 배열 (2B×n)", { x: x + 0.14, y: y + 0.72, w: w - 0.28, h: 0.34, align: "center", valign: "middle", fontFace: MONO, fontSize: 9, color: C.muted, margin: 0 });
    if (k[2]) {
      s.addShape(p.shapes.RECTANGLE, { x: x + 0.14, y: y + 2.95, w: w - 0.28, h: 0.38, fill: { color: C.prim } });
      s.addText("맨 오른쪽 자식 ptr(4B)", { x: x + 0.14, y: y + 2.95, w: w - 0.28, h: 0.38, align: "center", valign: "middle", fontFace: F, fontSize: 9, bold: true, color: "FFFFFF", margin: 0 });
    }
    [0, 1, 2].forEach((c) => {
      s.addShape(p.shapes.RECTANGLE, { x: x + 0.5, y: y + 2.52 - c * 0.46, w: w - 1.0, h: 0.38, fill: { color: k[1] }, line: { color: "FFFFFF", width: 0.75 } });
      s.addText(c === 0 ? k[3] : c === 1 ? "셀 …" : "셀", { x: x + 0.5, y: y + 2.52 - c * 0.46, w: w - 1.0, h: 0.38, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: k[1] === OR.pale || k[1] === OR.mid ? OR.tx : "FFFFFF", margin: 0 });
    });
    s.addText("셀 본체 (뒤에서 자람)", { x, y: y + h + 0.06, w, h: 0.28, align: "center", fontFace: F, fontSize: 10, bold: true, color: C.accentText, margin: 0 });
    s.addText(k[4], { x, y: y + h + 0.34, w, h: 0.5, align: "center", fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  band(p, s, "뼈대 3단(헤더·포인터 배열·셀 본체) + 내부 전용 오른쪽 자식 — 코드도 이 골격 하나로 4종을 다 읽는다", { y: 6.1 });
  s.addNotes("기준 그림 2호. LEAFDATA: 테이블은 리프에만 레코드 — 내부 셀은 rowid만. 인덱스는 각 층에 키.");
}

// ---------- S10 페이지 헤더 8/12바이트
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "페이지 헤더 — 리프 8바이트 · 내부 12바이트", n: 12, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["오프셋", "크기", "필드", "페이지 1 실측 (0x64)", "페이지 2 실측 (0x1000)"],
    colW: [1.3, 1.0, 4.03, 3.0, 3.0],
    rows: [
      ["0", "1", "플래그 (4종)", "0D", "0D"],
      ["1", "2", "첫 freeblock (없으면 0)", "00 00", "00 00"],
      ["3", "2", "셀 개수", "00 01", "00 02"],
      ["5", "2", "셀 본체 시작 오프셋 (0=65536)", "00 00", "0F EC"],
      ["7", "1", "파편화된 빈 바이트", "00", "00"],
      ["8", "4", "맨 오른쪽 자식 (내부만)", "— (리프)", "— (리프)"],
    ],
    fs: 12, rowH: 0.42, y: 1.62,
  });
  codePanel(p, s, {
    y: 5.05, h: 1.15, size: 12,
    header: "test.db 실측 hexdump — 0x60 줄(페이지1 헤더) · 0x1000 줄(페이지2 헤더)",
    lines: [HX.l60, HX.p1000],
    hl: [],
    note: "페이지 1의 헤더는 100바이트 파일 헤더 뒤(0x64) — MemPage.hdrOffset가 기억하는 값",
  });
  s.addNotes("두 헤더 바이트열 실측 대조. 셀 본체 시작 0x0FEC = 페이지2 마지막 셀(world) 위치.");
}

// ---------- S11 셀 포인터 배열 + 셀 본체 (T4 기준그림 3)
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T4", title: "앞에서 포인터, 뒤에서 셀 — 페이지 2 실측", n: 13, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 1.7, w: 7.4, h: 4.55, rectRadius: 0.08, fill: { color: "FFFFFF" }, line: { color: OR.main, width: 2 }, shadow: shadow() });
  s.addText("페이지 2 (0x1000~0x1FFF, 4,096B)", { x: 0.7, y: 1.78, w: 7.4, h: 0.3, align: "center", fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: 0.9, y: 2.14, w: 7.0, h: 0.44, fill: { color: OR.main } });
  s.addText("페이지 헤더 8B : 0D 00 00 00 02 0F EC 00", { x: 0.9, y: 2.14, w: 7.0, h: 0.44, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: "FFFFFF", margin: 0 });
  [[0, "0F F6"], [1, "0F EC"]].forEach((pt) => {
    s.addShape(p.shapes.RECTANGLE, { x: 0.9 + pt[0] * 1.5, y: 2.68, w: 1.36, h: 0.44, fill: { color: OR.hi } });
    s.addText(pt[1], { x: 0.9 + pt[0] * 1.5, y: 2.68, w: 1.36, h: 0.44, align: "center", valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: OR.tx, margin: 0 });
  });
  s.addText("셀 포인터 배열 @0x1008 (정렬됨)", { x: 2.4, y: 2.68, w: 5.4, h: 0.44, valign: "middle", align: "right", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: 0.9, y: 3.24, w: 4.7, h: 2.75, fill: { color: OR.off }, line: { color: C.line, width: 1, dashType: "dash" } });
  s.addText("빈 공간 (unallocated)\n— 포인터는 아래로, 셀은 위로 자란다", { x: 0.9, y: 3.24, w: 4.7, h: 2.75, align: "center", valign: "middle", fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  arrow(p, s, 1.35, 3.6, 1.35, 5.9, { color: C.primMid, width: 2 });
  glab(s, { x: 1.52, y: 5.62, w: 2.5, txt: "포인터 ↓", c: C.primDeep, mono: false });
  s.addShape(p.shapes.RECTANGLE, { x: 5.7, y: 4.62, w: 2.2, h: 0.52, fill: { color: OR.soft } });
  s.addText("08 01 03 00 17 hello", { x: 5.7, y: 4.62, w: 2.2, h: 0.52, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, bold: true, color: OR.tx, margin: 0 });
  glab(s, { x: 5.7, y: 4.34, w: 2.2, txt: "0x0FF6 (rowid 1)" });
  s.addShape(p.shapes.RECTANGLE, { x: 5.7, y: 5.42, w: 2.2, h: 0.52, fill: { color: OR.soft } });
  s.addText("08 02 03 00 17 world", { x: 5.7, y: 5.42, w: 2.2, h: 0.52, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, bold: true, color: OR.tx, margin: 0 });
  glab(s, { x: 5.7, y: 5.14, w: 2.2, txt: "0x0FEC (rowid 2)" });
  arrow(p, s, 6.7, 3.95, 6.7, 4.6, { width: 2 });
  arrow(p, s, 2.26, 3.14, 5.66, 5.6, { color: OR.deep, width: 2 });
  s.addText("① 먼저 삽입 → 페이지 맨 끝 0x0FF6", { x: 8.35, y: 1.75, w: 4.45, h: 0.35, fontFace: F, fontSize: 12.5, bold: true, color: C.text, margin: 0 });
  s.addText("② 다음 삽입은 그 아래 0x0FEC — 셀 본체는 '뒤에서 앞으로' 자란다 (본체 시작 = 0x0FEC)", { x: 8.35, y: 2.12, w: 4.45, h: 0.75, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  card(p, s, { x: 8.35, y: 3.0, w: 4.45, h: 1.15, fill: C.tint2, title: "포인터 = 정렬된 목록", body: "배열 순서 = rowid 오름차순 → 이진 탐색 가능 (34장)", ts: 13, bs: 11 });
  card(p, s, { x: 8.35, y: 4.3, w: 4.45, h: 1.15, fill: C.tint2, title: "삽입 = memmove 한 번", body: "포인터 2B를 밀고 끼운다 — insertCell (52장)", ts: 13, bs: 11 });
  card(p, s, { x: 8.35, y: 5.6, w: 4.45, h: 1.28, fill: C.accentSoft, title: "freeblock은 본체 안에", body: "삭제된 셀 자리 — 헤더 1번 필드가 첫 블록 가리킴", ts: 13, bs: 11 });
  s.addNotes("기준 그림 3호. 모든 숫자는 실측(hexdump 0x1000·0x1FE0·0x1FF0 줄). world가 hello보다 아래 = 나중 삽입.");
}

// ---------- S12 varint 인코딩
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "varint — 1~9바이트 가변 정수", n: 14, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 4.22, h: 2.36, size: 12.5,
    header: "src/util.c : sqlite3PutVarint 1610행 · v3.54.1",
    lines: [
      "int sqlite3PutVarint(unsigned char *p, u64 v){",
      "  if( v<=0x7f ){",
      "    p[0] = v&0x7f;",
      "    return 1;",
      "  }",
      "  if( v<=0x3fff ){",
      "    p[0] = ((v>>7)&0x7f)|0x80;",
      "    p[1] = v&0x7f;",
      "    return 2;",
      "  }",
      "  return putVarint64(p,v);   /* 최대 9바이트 */",
      "}",
    ],
    hl: [2, 6],
  });
  tbl(p, s, {
    head: ["길이", "값 범위", "규칙", "실측 예 (test.db)"],
    colW: [1.2, 2.6, 4.53, 4.0],
    rows: [
      ["1", "0 ~ 127", "상위 비트 0이면 끝", "59→3B · 1→01 · 2→02 · 103→67"],
      ["2", "128 ~ 16,383", "첫 바이트 최상위 비트=1(계속)", "200→81 48"],
      ["3~8", "≈2^56", "바이트마다 7비트씩", "—"],
      ["9", "2^64까지", "9번째 바이트는 8비트 전부", "—"],
    ],
    fs: 11.5, rowH: 0.42, y: 1.66,
  });
  s.addText("오프셋은 2바이트(u16)에 항상 들어가므로 페이지 안 varint는 값의 크기에만 지배된다", { x: MAR, y: 6.62, w: 12.33, h: 0.26, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  s.addNotes("util.c 1610행 발죽. test.db의 모든 varint(3B·01·02·03·06·17·0F·67)가 1바이트 사례.");
}

// ---------- S13 레코드 포맷 3단 그림 (T4 기준그림 4)
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T4", title: "레코드 = 헤더길이 + serial type 배열 + 값 — hello 실측", n: 15, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.4, y: 1.7, w: 10.5, h: 0.62, rectRadius: 0.06, fill: { color: OR.mid } });
  s.addText("셀:  08 (payload 길이)  01 (rowid)  │  레코드 8바이트 ▼", { x: 1.4, y: 1.7, w: 10.5, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: OR.tx, margin: 0 });
  arrow(p, s, 6.65, 2.36, 6.65, 2.72, { width: 2.5 });
  const groups = [
    { x: 2.2, w: 1.1, c: OR.deep, t: "03", lab: "① 헤더 길이\n(3바이트)" },
    { x: 3.3, w: 2.2, c: C.prim, t: "00      17", lab: "② serial type 배열\na=NULL · b=TEXT(5)" },
    { x: 5.5, w: 0.9, c: OR.off, t: "—", lab: "a 값 0바이트\n(rowid 별칭)" },
    { x: 6.4, w: 4.3, c: OR.soft, t: "68 65 6C 6C 6F", lab: "③ 값 본체\nb = \"hello\"" },
  ];
  groups.forEach((g) => {
    s.addShape(p.shapes.RECTANGLE, { x: g.x, y: 2.85, w: g.w, h: 0.66, fill: { color: g.c } });
    s.addText(g.t, { x: g.x, y: 2.85, w: g.w, h: 0.66, align: "center", valign: "middle", fontFace: MONO, fontSize: 14, bold: true, color: g.c === OR.soft || g.c === OR.off ? OR.tx : "FFFFFF", margin: 0 });
    s.addText(g.lab, { x: g.x - 0.25, y: 3.58, w: g.w + 0.5, h: 0.62, align: "center", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  });
  rows3(p, s, [
    { lead: "헤더가 자신의 길이를 첫 바이트에", desc: "03 → 타입 배열이 여기서 2바이트라는 뜻 — 파서가 한 번에 훑는다" },
    { lead: "타입이 크기를 결정", desc: "00=NULL(0B) · 17=23=(23-13)/2 → TEXT 5B — 값 길이가 헤더에 압축돼 있다" },
    { lead: "INTEGER PRIMARY KEY는 NULL로", desc: "a의 값은 rowid가 곧 값 — 중복 저장하지 않는다 (실측 0바이트)" },
  ], { y: 4.5, rowH: 0.78 });
  s.addNotes("기준 그림 4호. 0x1FF6의 10바이트(08 01 03 00 17 hello)를 3단으로 — 67장에서 다시 확대.");
}

// ---------- S14 serial type 표와 오버플로
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "serial type — 번호가 곧 타입이자 크기", n: 16, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["serial type", "내용", "값 크기"],
    colW: [3.2, 5.53, 3.6],
    rows: [
      ["0", "NULL", "0"],
      ["1 · 2 · 3 · 4", "8·16·24·32비트 정수 (부호 있음)", "1 · 2 · 3 · 4"],
      ["5 · 6", "48·64비트 정수", "6 · 8"],
      ["7", "IEEE 754 실수", "8"],
      ["8 · 9", "상수 0 · 상수 1 (값 본체 없음)", "0 · 0"],
      ["12 이상 짝수", "BLOB", "(N−12)/2"],
      ["13 이상 홀수", "TEXT", "(N−13)/2"],
    ],
    fs: 12, rowH: 0.41, y: 1.65,
  });
  card(p, s, { x: MAR, y: 5.15, w: 6.0, h: 1.6, fill: C.accentSoft, title: "test.db 실측 검증", body: "0x17=23 → (23−13)/2 = 5 → \"hello\"·\"world\"·\"table\"\n0x67=103 → 45 → CREATE TABLE 문\n0x00 → a (rowid 별칭)", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.15, w: 6.03, h: 1.6, fill: C.tint2, title: "크기가 크면?", body: "payload가 로컬 한계를 넘으면 오버플로 페이지로 흘린다\n— 판정 산법 41장 · 체인 그림 42장", ts: 14, bs: 11.5 });
  s.addNotes("번호는 vdbe.c sqlite3VdbeSerialType가 매긴다 — btree는 결과만 저장. 8·9는 0·1 상수 축약.");
}

// ---------- S15 리프/내부 판정 플래그
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T2", title: "헤더 1바이트로 4종 판정 — 플래그 비트", n: 17, total: T, weekLabel: WK });
  const grid = [
    ["", "INTKEY 0x01 (테이블)", "ZERODATA 0x02 (인덱스)"],
    ["LEAF 0x08", "0x0D 리프", "0x0A 리프"],
    ["(내부)", "0x05 내부", "0x02 내부"],
  ];
  grid.forEach((r, ri) => r.forEach((cell, ci) => {
    const x = 0.9 + ci * 3.9, y = 1.46 + ri * 1.08;
    if (ri === 0 || ci === 0) {
      s.addShape(p.shapes.RECTANGLE, { x, y, w: 3.7, h: 0.98, fill: { color: C.tint } });
      s.addText(cell, { x, y, w: 3.7, h: 0.98, align: "center", valign: "middle", fontFace: F, fontSize: 14, bold: true, color: C.primDeep, margin: 0 });
    } else {
      const fill = cell.startsWith("0x0D") ? OR.main : cell.startsWith("0x05") ? OR.mid : cell.startsWith("0x0A") ? OR.deep : OR.pale;
      s.addShape(p.shapes.RECTANGLE, { x, y, w: 3.7, h: 0.98, fill: { color: fill }, shadow: shadow() });
      s.addText(cell + (cell.startsWith("0x0D") ? "  ← test.db 1·2" : ""), { x, y, w: 3.7, h: 0.98, align: "center", valign: "middle", fontFace: F, fontSize: 14, bold: true, color: fill === OR.pale || fill === OR.mid ? OR.tx : "FFFFFF", margin: 0 });
    }
  }));
  codePanel(p, s, {
    y: 5.05, h: 1.2, size: 11.5,
    header: "src/btree.c : btreePageFromDbPage 2068~2107행 · v3.54.1 (발췌)",
    lines: [
      "if( flagByte==(PTF_LEAFDATA|PTF_INTKEY|PTF_LEAF) ){   /* 0x0D */",
      "  pPage->xParseCell = btreeParseCellPtr;",
      "}else if( flagByte==(PTF_ZERODATA|PTF_LEAF) ){       /* 0x0A */",
      "  pPage->xParseCell = btreeParseCellPtrIndex;",
    ],
    hl: [0, 2],
    note: "플래그 1바이트를 읽는 순간 셀 파서 함수(xParseCell)까지 정해진다 — 4종 = 함수 포인터 4개",
  });
  s.addNotes("같은 코드가 4종을 다루는 비결: 페이지마다 xCellSize/xParseCell을 갈아 끼운다(MemPage 필드).");
}

// ---------- S16 테이블 셀 vs 인덱스 셀
{
  const s = p.addSlide();
  frame(p, s, { block: "파일 포맷 · fileformat2.html", type: "T4", title: "셀의 4가지 모양 — 테이블 vs 인덱스", n: 18, total: T, weekLabel: WK });
  const rows = [
    ["테이블 리프 0x0D", [["payload 길이 varint", OR.hi, OR.tx], ["rowid varint", OR.main, "FFFFFF"], ["레코드", OR.soft, OR.tx]], "hello 실측: 08 01 03 00 17 hello"],
    ["테이블 내부 0x05", [["자식 ptr 4B", C.prim, "FFFFFF"], ["rowid varint", OR.main, "FFFFFF"]], "rowid로만 길을 잃는 표지판"],
    ["인덱스 리프 0x0A", [["payload 길이 varint", OR.hi, OR.tx], ["키 레코드", OR.soft, OR.tx]], "키가 곧 전부 (rowid 없음)"],
    ["인덱스 내부 0x02", [["자식 ptr 4B", C.prim, "FFFFFF"], ["payload 길이", OR.hi, OR.tx], ["키 레코드", OR.soft, OR.tx]], "ptr이 앞 — btreeParseCellPtrIndex"],
  ];
  rows.forEach((r, i) => {
    const y = 1.7 + i * 1.13;
    s.addText(r[0], { x: 0.6, y: y + 0.12, w: 2.5, h: 0.4, fontFace: F, fontSize: 13.5, bold: true, color: C.primDeep, margin: 0 });
    let bx = 3.25;
    r[1].forEach((seg) => {
      const w = Math.min(2.9, 1.1 + seg[0].length * 0.088);
      s.addShape(p.shapes.RECTANGLE, { x: bx, y, w, h: 0.62, fill: { color: seg[1] } });
      s.addText(seg[0], { x: bx, y, w, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: seg[2], margin: 0 });
      bx += w + 0.12;
    });
    s.addText(r[2], { x: bx + 0.05, y, w: Math.max(1.2, 12.6 - bx), h: 0.62, valign: "middle", fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  band(p, s, "테이블은 리프에만 레코드(LEAFDATA) · 인덱스는 모든 층에 키 — 그래서 테이블 내부 셀은 짧다", { y: 6.3 });
  s.addNotes("4종 셀 파서 = btree.c 2068~2107의 함수 포인터 4개와 1:1. hello 셀 바이트는 리프 실측.");
}

// ---------- D2 섹션: 자료구조 — 커서의 스택 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 5, title: "자료구조 — 커서의 스택", bridge: "바이트의 규칙을 봤다", q: "그 바이트를 다루는 손은 무엇인가?", n: 19, total: T, weekLabel: WK });
}

// ---------- S17 BtShared vs Btree (T3+T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T3", title: "BtShared vs Btree — 파일 하나, 연결 여럿", n: 20, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 1.8, w: 2.7, h: 0.6, txt: "연결 A (sqlite3)", fill: C.tint, mono: false, fs: 12.5 });
  gbox(s, { x: 0.7, y: 3.3, w: 2.7, h: 0.6, txt: "연결 B (sqlite3)", fill: C.tint, mono: false, fs: 12.5 });
  gbox(s, { x: 4.0, y: 1.8, w: 2.5, h: 0.6, txt: "Btree A", fill: OR.mid, fs: 14 });
  gbox(s, { x: 4.0, y: 3.3, w: 2.5, h: 0.6, txt: "Btree B", fill: OR.mid, fs: 14 });
  arrow(p, s, 3.4, 2.1, 4.0, 2.1, { width: 2 }); glab(s, { x: 3.32, y: 1.82, w: 0.9, txt: "aDb[].pBt" });
  arrow(p, s, 3.4, 3.6, 4.0, 3.6, { width: 2 }); glab(s, { x: 3.32, y: 3.32, w: 0.9, txt: "aDb[].pBt" });
  gbox(s, { x: 7.3, y: 2.42, w: 2.9, h: 0.85, txt: "BtShared\n(파일 test.db 1개)", fill: OR.main, mono: false, fs: 13 });
  arrow(p, s, 6.5, 2.1, 7.3, 2.6, { width: 2.25 }); arrow(p, s, 6.5, 3.6, 7.3, 3.1, { width: 2.25 });
  glab(s, { x: 6.55, y: 2.18, w: 0.8, txt: "pBt" }); glab(s, { x: 6.55, y: 3.22, w: 0.8, txt: "pBt" });
  gbox(s, { x: 10.75, y: 2.42, w: 1.85, h: 0.85, txt: "Pager\n(11주)", fill: "D2372F", mono: false, fs: 12.5 });
  arrow(p, s, 10.2, 2.84, 10.75, 2.84, { width: 2.25 }); glab(s, { x: 10.02, y: 2.5, w: 1.05, txt: "pPager" });
  codePanel(p, s, {
    y: 4.35, h: 1.6, size: 11.5,
    header: "src/btreeInt.h : BtShared 주석 417~421행 · v3.54.1 (발췌)",
    lines: [
      "** A single database file can be in use at the same time by two",
      "** or more database connections. ... each connection has it own",
      "** private Btree object for the file and each of those Btrees",
      "** points to this one BtShared object.",
    ],
    hl: [3],
    note: "공유되는 것(페이지 캐시·뮤텍스)은 BtShared · 연결마다의 상태(트랜잭션)는 Btree",
  });
  s.addNotes("inTrans는 Btree에, mutex·pPager는 BtShared에 — 19·18장에서 확인. 공유 캐시가 아니면 사실상 1:1.");
}

// ---------- S18 BtShared 필드
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T3", title: "struct BtShared — 파일 하나의 모든 것", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.5, size: 12,
    header: "src/btreeInt.h : struct BtShared 425행 · v3.54.1 (발췌)",
    lines: [
      "struct BtShared {",
      "  Pager *pPager;    /* The page cache */",
      "  sqlite3 *db;      /* Database connection using this Btree */",
      "  BtCursor *pCursor;/* A list of all open cursors */",
      "  MemPage *pPage1;  /* First page of the database */",
      "  u16 maxLocal;     /* Max local payload (non-LEAFDATA) */",
      "  u16 minLocal;     /* Min local payload (non-LEAFDATA) */",
      "  u16 maxLeaf;      /* Max local payload (LEAFDATA) */",
      "  u16 minLeaf;      /* Min local payload (LEAFDATA) */",
      "  u32 pageSize;     /* Total number of bytes on a page */",
      "  u32 usableSize;   /* Number of usable bytes each page */",
      "  u32 nPage;        /* Number of pages in the database */",
      "  sqlite3_mutex *mutex; /* Non-recursive mutex */",
      "  ...               /* autoVacuum·pSchema·pTmpSpace 등 */",
      "};",
    ],
    hl: [1, 4, 12],
  });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.55, fill: C.tint, title: "pPage1 — 1번 페이지 상주", body: "파일 헤더(100B)를 읽어야 하므로 항상 메모리에 둔다", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.55, fill: C.tint2, title: "maxLocal 4총사", body: "오버플로 판정의 기준값 — 41장에서 실측 산식", ts: 14, bs: 11.5 });
  s.addNotes("필드 5개 규칙: pPager·pPage1·pageSize·mutex·maxLocal군. 주석은 원문 의미 유지 축약.");
}

// ---------- S19 Btree 필드
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T3", title: "struct Btree — 연결 하나의 뷰", n: 22, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.9, size: 12.5,
    header: "src/btreeInt.h : struct Btree 345행 · v3.54.1 (발췌)",
    lines: [
      "struct Btree {",
      "  sqlite3 *db;   /* The database connection holding this btree */",
      "  BtShared *pBt; /* Sharable content of this btree */",
      "  u8 inTrans;    /* TRANS_NONE, TRANS_READ or TRANS_WRITE */",
      "  u8 sharable;   /* True if we can share pBt with another db */",
      "  u8 locked;     /* True if db currently has pBt locked */",
      "  int wantToLock;/* Nested calls to sqlite3BtreeEnter() */",
      "  Btree *pNext;  /* List of other sharable Btrees */",
      "  ...",
      "};",
    ],
    hl: [1, 2, 3],
  });
  card(p, s, { x: MAR, y: 4.75, w: 6.0, h: 1.55, fill: C.tint, title: "inTrans는 연결마다", body: "같은 파일을 연결 A는 읽기·B는 쓰기로 열 수 있다 — 트랜잭션 상태의 소유가 연결인 이유", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 4.75, w: 6.03, h: 1.55, fill: C.tint2, title: "2주 구조체 지도 회상", body: "db->aDb[0].pBt가 바로 이 Btree — sqlite3BtreeOpen이 만들어 끼운다", ts: 14, bs: 11.5 });
  s.addNotes("TRANS_NONE/READ/WRITE = 0/1/2 — 11주 트랜잭션과 직결.");
}

// ---------- S20 MemPage
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T3", title: "struct MemPage — 디코딩된 페이지", n: 23, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.35, size: 12,
    header: "src/btreeInt.h : struct MemPage 273행 · v3.54.1 (발췌)",
    lines: [
      "struct MemPage {",
      "  u8 isInit;     /* True if previously initialized */",
      "  u8 intKey;     /* True if table b-trees */",
      "  u8 leaf;       /* True if a leaf page */",
      "  u8 hdrOffset;  /* 100 for page 1.  0 otherwise */",
      "  u16 nCell;     /* Number of cells on this page */",
      "  u16 cellOffset;/* Index in aData of first cell ptr */",
      "  int nFree;     /* Number of free bytes on the page */",
      "  BtShared *pBt; /* BtShared this page is part of */",
      "  u8 *aData;     /* Pointer to disk image of the page */",
      "  u8 *aCellIdx;  /* The cell index area */",
      "  u16 (*xCellSize)(MemPage*,u8*);",
      "  void (*xParseCell)(MemPage*,u8*,CellInfo*);",
      "  ...            /* pgno·aiOvfl[4]·apOvfl[4] 등 */",
      "};",
    ],
    hl: [9, 10],
  });
  card(p, s, { x: MAR, y: 5.1, w: 6.0, h: 1.55, fill: C.tint, title: "aData = 원시 바이트", body: "디스크 이미지 그 자체를 가리킨다 — 구조체가 복사가 아니라 해설", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.1, w: 6.03, h: 1.55, fill: C.tint2, title: "함수 포인터 2개", body: "xCellSize·xParseCell — 페이지 종류별 셀 해석기 (15장)", ts: 14, bs: 11.5 });
  s.addNotes("isInit은 MUST BE FIRST — pager가 할당 직후 0으로 지우는 영역이 첫 8바이트라는 주석이 원문.");
}

// ---------- S21 MemPage 레이아웃 대응 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T4", title: "원시 바이트 ↔ MemPage 필드 — 페이지 2 실측", n: 24, total: T, weekLabel: WK });
  s.addText("페이지 2 첫 16바이트 (0x1000~0x100F)", { x: 0.7, y: 1.62, w: 7.5, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  byteRow(s, { x: 0.7, y: 1.98, bytes: [{ b: "0D", c: OR.main }, { b: "00", c: OR.off, t: OR.tx, ln: true }, { b: "00", c: OR.off, t: OR.tx, ln: true }, { b: "00", c: OR.mid }, { b: "02", c: OR.mid }, { b: "0F", c: C.prim }, { b: "EC", c: C.prim }, { b: "00", c: OR.off, t: OR.tx, ln: true }], cw: 0.88, ch: 0.56, size: 14 });
  byteRow(s, { x: 0.7, y: 2.62, bytes: [{ b: "0F", c: OR.deep }, { b: "F6", c: OR.deep }, { b: "0F", c: OR.deep }, { b: "EC", c: OR.deep }, { b: "00", c: OR.off, t: OR.tx, ln: true }, { b: "00", c: OR.off, t: OR.tx, ln: true }, { b: "00", c: OR.off, t: OR.tx, ln: true }, { b: "00", c: OR.off, t: OR.tx, ln: true }], cw: 0.88, ch: 0.56, size: 14 });
  const maps = [
    ["0x0D", "leaf=1 · intKey=1", OR.main, "FFFFFF"],
    ["00 02", "nCell = 2", OR.mid, OR.tx],
    ["0F EC", "본체 시작 = 0x0FEC (nFree 계산 재료)", C.prim, "FFFFFF"],
    ["0F F6 0F EC", "aCellIdx가 가리키는 포인터 배열", OR.deep, "FFFFFF"],
  ];
  maps.forEach((m, i) => {
    const y = 3.62 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y, w: 1.7, h: 0.6, rectRadius: 0.05, fill: { color: m[2] } });
    s.addText(m[0], { x: 0.7, y, w: 1.7, h: 0.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: m[3], margin: 0 });
    arrow(p, s, 2.4, y + 0.3, 3.1, y + 0.3, { width: 1.75 });
    s.addText(m[1], { x: 3.2, y, w: 5.6, h: 0.6, valign: "middle", fontFace: F, fontSize: 13, bold: true, color: C.text, margin: 0 });
  });
  card(p, s, { x: 9.05, y: 1.95, w: 3.75, h: 1.5, fill: C.tint, title: "aData", body: "이 16바이트를 포함해\n4,096B 전체를 가리키는 포인터", ts: 14, bs: 11.5 });
  card(p, s, { x: 9.05, y: 3.6, w: 3.75, h: 1.5, fill: C.tint2, title: "hdrOffset = 0", body: "페이지 1만 100\n(파일 헤더 100B 뒤 = 0x64)", ts: 14, bs: 11.5 });
  card(p, s, { x: 9.05, y: 5.25, w: 3.75, h: 1.5, fill: C.accentSoft, title: "btreeInitPage", body: "이 매핑을 수행하는 함수\n— btree.c 2248행 (실측)", ts: 14, bs: 11.5 });
  s.addNotes("1바이트도 상상이 아님 — 0x1000 줄 실측. hdrOffset=100이 페이지1 헤더가 0x64에 있는 이유.");
}

// ---------- S22 aCellIdx 포인터 산법
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T2", title: "findCell — 포인터 배열에서 셀 위치 계산", n: 25, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.5, size: 12.5,
    header: "src/btree.c : findCell 매크로 1193행 · v3.54.1",
    lines: [
      "#define findCell(P,I) \\",
      "  ((P)->aData + ((P)->maskPage & \\",
      "     get2byteAligned(&(P)->aCellIdx[2*(I)])))",
    ],
    hl: [1],
  });
  const steps = [
    ["aCellIdx[0..1] = 0F F6", "2바이트 정수로 읽는다"],
    ["get2byte = 0x0FF6", "페이지 시작부터의 오프셋"],
    ["aData + 0x0FF6", "4,096B 이미지의 그 위치로"],
    ["= \"08 01 03 00 17 hello\"", "rowid 1 셀 도착 (실측)"],
  ];
  steps.forEach((st, i) => {
    const x = 0.55 + i * 3.12, y = 3.5;
    gbox(s, { x, y, w: 2.8, h: 0.85, txt: st[0], fill: i === 3 ? OR.soft : C.tint, fs: 11, tc: i === 3 ? OR.tx : C.primDeep });
    if (i < 3) arrow(p, s, x + 2.82, y + 0.42, x + 3.1, y + 0.42, { width: 2.25 });
    s.addText(st[1], { x, y: y + 0.92, w: 2.8, h: 0.55, align: "center", fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  });
  card(p, s, { x: MAR, y: 5.2, w: 6.0, h: 1.5, fill: C.tint2, title: "maskPage의 정체", body: "하위 16비트 마스크 — 65,536B 페이지에서 오프셋 wrap 방지", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.2, w: 6.03, h: 1.5, fill: C.tint2, title: "i번째 셀 = 곱셈 한 번", body: "aCellIdx + 2×i — 배열 접근이 O(1)인 이유", ts: 14, bs: 11.5 });
  s.addNotes("11장 그림의 화살표가 이 매크로. findCellPastPtr은 내부 셀(ptr 4B)용 변형(1195행).");
}

// ---------- S23 BtCursor
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T3", title: "struct BtCursor — 위치 + 부모 스택", n: 26, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.5, size: 12,
    header: "src/btreeInt.h : struct BtCursor 531행 · v3.54.1 (발췌)",
    lines: [
      "struct BtCursor {",
      "  u8 eState;     /* One of the CURSOR_XXX constants */",
      "  u8 curIntKey;  /* Value of apPage[0]->intKey */",
      "  u16 ix;        /* Current index for apPage[iPage] */",
      "  Pgno pgnoRoot; /* The root page of this tree */",
      "  i8 iPage;      /* Index of current page in apPage */",
      "  MemPage *pPage;      /* Current page */",
      "  MemPage *apPage[BTCURSOR_MAX_DEPTH-1];",
      "  u16 aiIdx[BTCURSOR_MAX_DEPTH-1];",
      "  CellInfo info; /* A parse of the cell we point at */",
      "  Btree *pBtree; /* The Btree this cursor belongs to */",
      "  ...            /* pKey·aOverflow·pNext 등 */",
      "};",
    ],
    hl: [5, 6, 7],
  });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.55, fill: C.tint, title: "BTCURSOR_MAX_DEPTH = 20", body: "btreeInt.h 497행 실측 — 스택도 배열 20칸이면 충분", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.55, fill: C.tint2, title: "왜 20인가", body: "4,096B 페이지·최소 채움 규칙이면 수십억 행도 깊이 한 자리 — 20은 안전 마진", ts: 14, bs: 11.5 });
  s.addNotes("7주 VDBE의 커서 슬롯(apCsr[]) 원소가 이 구조체를 품고 있다 — eState는 CURSOR_VALID 등 5종.");
}

// ---------- S24 커서 스택 그림 (T4 기준그림 5)
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T4", title: "커서의 현재 위치 = 스택 — apPage[] · aiIdx[]", n: 27, total: T, weekLabel: WK });
  const lv = [
    ["페이지 5 (내부 0x05)", 0.7, 1.75, OR.mid, "apPage[0] · aiIdx[0]=1"],
    ["페이지 9 (내부 0x05)", 2.5, 3.0, OR.mid, "apPage[1] · aiIdx[1]=0"],
    ["페이지 2 (리프 0x0D)", 4.3, 4.25, OR.main, "pPage · ix=0 (iPage=2)"],
  ];
  lv.forEach((l) => {
    gbox(s, { x: l[1], y: l[2], w: 3.4, h: 0.8, txt: l[0], fill: l[3], mono: false, fs: 12.5 });
    glab(s, { x: l[1] - 0.3, y: l[2] + 0.84, w: 4.0, txt: l[4] });
  });
  arrow(p, s, 2.5, 2.35, 4.0, 2.98, { width: 2.5 }); glab(s, { x: 2.95, y: 2.45, w: 1.6, txt: "1번 셀의 ptr" });
  arrow(p, s, 4.4, 3.6, 5.9, 4.23, { width: 2.5 }); glab(s, { x: 4.85, y: 3.7, w: 1.6, txt: "0번 셀의 ptr" });
  s.addShape(p.shapes.LINE, { x: 8.6, y: 1.9, w: 0, h: 3.3, line: { color: OR.deep, width: 2.5, beginArrowType: "triangle", endArrowType: "triangle" } });
  s.addText("내려가면 push\n올라가면 pop", { x: 8.85, y: 3.15, w: 1.6, h: 0.8, fontFace: F, fontSize: 12, bold: true, color: OR.deep, margin: 0 });
  [["apPage[0]", "페이지 5"], ["apPage[1]", "페이지 9"], ["pPage", "페이지 2 (iPage=2)"]].forEach((st, i) => {
    gbox(s, { x: 10.55, y: 1.75 + i * 1.15, w: 2.15, h: 0.95, txt: st[0] + "\n" + st[1], fill: i === 2 ? OR.main : C.tint, mono: true, fs: 10.5, tc: i === 2 ? "FFFFFF" : C.primDeep });
  });
  glab(s, { x: 10.55, y: 5.05, w: 2.15, txt: "BtCursor 내부 (실측 필드)" });
  band(p, s, "\"커서가 어디에 있나\"는 포인터 하나가 아니라 경로 전체 — 그래서 다음 셀로 갈 때 부모를 다시 읽지 않는다", { y: 5.75 });
  s.addNotes("기준 그림 5호. aiIdx는 '부모에서 몇 번 셀을 밟고 내려왔나' — 46장 페이지 경계 이동의 재료.");
}

// ---------- S25 커서 이동 = 스택 push/pop
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T2", title: "내려가면 push, 올라가면 pop — 각 4줄", n: 28, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.0, size: 12.5,
    header: "src/btree.c : moveToChild 5486 · moveToParent 5545 · v3.54.1",
    lines: [
      "/* moveToChild — 자식으로 내려갈 때 (push) */",
      "  pCur->aiIdx[pCur->iPage] = pCur->ix;",
      "  pCur->apPage[pCur->iPage] = pCur->pPage;",
      "  pCur->ix = 0;",
      "  pCur->iPage++;",
      "",
      "/* moveToParent — 부모로 올라갈 때 (pop) */",
      "  pCur->ix = pCur->aiIdx[pCur->iPage-1];",
      "  pCur->pPage = pCur->apPage[--pCur->iPage];",
      "  releasePageNotNull(pLeaf);",
    ],
    hl: [1, 2],
  });
  card(p, s, { x: MAR, y: 4.9, w: 6.0, h: 1.55, fill: C.tint, title: "저장하는 것 단 2개", body: "현재 페이지(apPage)와 몇 번 셀을 밟았는지(aiIdx) — 경로 복원의 전부", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 4.9, w: 6.03, h: 1.55, fill: C.tint2, title: "3주 스택 그림의 실체", body: "gdb에서 봤던 apPage가 자료구조였다 — 추적 2층과 오늘이 만나는 지점", ts: 14, bs: 11.5 });
  s.addNotes("push/pop 대칭. 깊이 20 초과 시 CORRUPT — moveToChild의 BTCURSOR_MAX_DEPTH 검사(5492행).");
}

// ---------- S26 btreeInt.h의 긴 주석
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T2", title: "\"이 주석이 교재\" — 파일 첫머리 1~140행", n: 29, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.15, size: 11.5,
    header: "src/btreeInt.h : 파일 헤더 주석 11~35행 · v3.54.1 (발췌)",
    lines: [
      "** For a detailed discussion of BTrees, refer to",
      "**   Donald E. Knuth, THE ART OF COMPUTER PROGRAMMING,",
      "**   Volume 3: \"Sorting And Searching\", pages 473-480.",
      "** The basic idea is that each page of the file contains N",
      "** database entries and N+1 pointers to subpages.",
      "**   ----------------------------------------------------------------",
      "**   | Ptr(0) | Key(0) | Ptr(1) | Key(1) | ... | Key(N-1) | Ptr(N) |",
      "**   ----------------------------------------------------------------",
      "** Finding a particular key requires reading O(log(M)) pages",
      "** from the disk where M is the number of entries in the tree.",
      "** The payload for an entry and the preceding pointer are",
      "** combined to form a \"Cell\".",
    ],
    hl: [3, 6, 10],
  });
  card(p, s, { x: MAR, y: 5.05, w: 6.0, h: 1.5, fill: C.accentSoft, title: "주석이 먼저다", body: "파일 헤더 필드 표(50~95행)·페이지 3단 구조도 여기 — fileformat2.html과 거의 1:1", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.05, w: 6.03, h: 1.5, fill: C.tint2, title: "읽는 법", body: "개념 정의(Cell·payload)는 주석에서, 실측 숫자는 hexdump에서 — 서로 검증", ts: 14, bs: 11.5 });
  s.addNotes("Knuth TAOCP 3권 인용으로 시작하는 주석 — 4~11장 슬라이드 대부분이 이 140줄의 전개.");
}

// ---------- S27 getAndInitPage
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T3", title: "getAndInitPage — 페이지를 MemPage로 디코딩", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.4, size: 12,
    header: "src/btree.c : getAndInitPage 2409행 · v3.54.1 (발췌)",
    lines: [
      "static int getAndInitPage(",
      "  BtShared *pBt, Pgno pgno,",
      "  MemPage **ppPage, int bReadOnly",
      "){",
      "  ...",
      "  rc = sqlite3PagerGet(pBt->pPager, pgno,",
      "                       (DbPage**)&pDbPage, bReadOnly);",
      "  if( rc ){ *ppPage = 0; return rc; }",
      "  pPage = (MemPage*)sqlite3PagerGetExtra(pDbPage);",
      "  if( pPage->isInit==0 ){",
      "    btreePageFromDbPage(pDbPage, pgno, pBt);",
      "    rc = btreeInitPage(pPage);",
      "  }",
      "  ...",
    ],
    hl: [5, 9],
  });
  card(p, s, { x: MAR, y: 5.15, w: 6.0, h: 1.55, fill: C.tint, title: "버퍼와 해설을 함께", body: "GetData(원시) + GetExtra(MemPage) — 한 페이지에 데이터와 메타가 붙어온다", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.15, w: 6.03, h: 1.55, fill: C.tint2, title: "isInit 캐싱", body: "한 번 해석한 페이지는 재진입 시 btreeInitPage 건너뜀 — 21장 매핑은 1회", ts: 14, bs: 11.5 });
  s.addNotes("모든 페이지 읽기의 관문 — moveToRoot·moveToChild·allocateBtreePage가 다 이 함수를 부른다.");
}

// ---------- S28 페이지 버퍼와 Pager 경계
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T2", title: "btree.c는 파일 I/O를 모른다 — 11주와의 경계", n: 31, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 1.8, w: 5.3, h: 2.5, rectRadius: 0.08, fill: { color: OR.soft }, shadow: shadow() });
  s.addText("⑥ btree.c\nMemPage · 셀 · 커서 · balance\n(오늘)", { x: 0.7, y: 1.8, w: 5.3, h: 2.5, align: "center", valign: "middle", fontFace: F, fontSize: 15, bold: true, color: OR.tx, margin: 0, lineSpacingMultiple: 1.2 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.3, y: 1.8, w: 5.3, h: 2.5, rectRadius: 0.08, fill: { color: "FBE3E2" }, shadow: shadow() });
  s.addText("⑦ pager.c\n버퍼 · 캐시 · 저널 · WAL\n(11주)", { x: 7.3, y: 1.8, w: 5.3, h: 2.5, align: "center", valign: "middle", fontFace: F, fontSize: 15, bold: true, color: "7A1F1B", margin: 0, lineSpacingMultiple: 1.2 });
  s.addShape(p.shapes.LINE, { x: 6.65, y: 1.9, w: 0, h: 2.3, line: { color: C.muted, width: 2, dashType: "dash" } });
  ["sqlite3PagerGet(pPager, pgno, …)", "sqlite3PagerGetData(pDbPage)", "sqlite3PagerGetExtra(pDbPage)"].forEach((t, i) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.4, y: 4.5 + i * 0.62, w: 6.5, h: 0.5, rectRadius: 0.05, fill: { color: "FFFFFF" }, line: { color: C.primMid, width: 1.25 } });
    s.addText(t, { x: 3.4, y: 4.5 + i * 0.62, w: 6.5, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: C.primDeep, margin: 0 });
  });
  arrow(p, s, 11.15, 3.05, 11.95, 3.05, { color: "D2372F", width: 2 });
  s.addText("파일", { x: 11.9, y: 3.25, w: 1.0, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: "D2372F", margin: 0 });
  s.addText("계약 3함수만 건넌다 — 위·아래가 서로를 모르는 2주 원칙(단방향 호출)의 현장", { x: MAR, y: 6.45, w: 12.33, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.muted, margin: 0 });
  s.addNotes("경계선 그림. 27장 발죽의 sqlite3PagerGet이 이 문 — 다음 주 이 문 너머를 연다.");
}

// ---------- S29 자료구조 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "자료구조 · btreeInt.h", type: "T2", title: "자료구조 요약 — 5구조체 전부 btreeInt.h", n: 32, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["구조체", "역할", "실측 위치"],
    colW: [3.0, 6.33, 3.0],
    rows: [
      ["BtShared", "파일 1개의 공유 내용 (캐시·뮤텍스·한계값)", "425행"],
      ["Btree", "연결 1개의 뷰 (pBt·inTrans)", "345행"],
      ["MemPage", "디코딩된 페이지 (aData·nCell·xParseCell)", "273행"],
      ["BtCursor", "탐색 위치 + 부모 스택 (apPage·aiIdx)", "531행"],
      ["CellInfo", "파싱된 셀 한 개 (nKey·nPayload·pPayload)", "btreeInt.h"],
    ],
    fs: 12.5, rowH: 0.55,
  });
  band(p, s, "747줄 헤더 하나가 ⑥계층 전체 어휘 — DbPage·Pager는 건너편(11주) 소속", { y: 5.35 });
  card(p, s, { x: MAR, y: 6.05, w: 12.33, h: 0.72, fill: C.tint2, title: "외울 것 아님 — 3주 지도의 \"구조체 먼저\" 원칙: 지도가 있으면 나머지는 찾아간다", ts: 13.5 });
  s.addNotes("MemPage가 핵 — 나머지는 소유/탐색 보조. CellInfo는 BtCursor.info로도 만난다.");
}

// ---------- D3 섹션: 읽기 경로 — 탐색 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 5, title: "읽기 경로 — 탐색", bridge: "커서가 페이지를 디코딩했다", q: "rowid=2는 어떻게 한 페이지에 닿나?", n: 33, total: T, weekLabel: WK });
}

// ---------- S30 읽기 경로 개관 (T5 기준그림 6)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "읽기 경로 개관 — 커서 4연산과 VDBE opcode", n: 34, total: T, weekLabel: WK });
  s.addText("⑤ VDBE (7주)", { x: 0.7, y: 1.72, w: 3.0, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  s.addText("⑥ B-Tree (오늘)", { x: 0.7, y: 3.62, w: 3.0, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: OR.deep, margin: 0 });
  const lanes = [
    ["OP_OpenRead", "OP_SeekRowid", "OP_Column", "OP_Next"],
    ["sqlite3BtreeCursor\nbtree.c 4799", "sqlite3BtreeTableMoveto\nbtree.c 5837", "sqlite3BtreePayload\nbtree.c 5377", "sqlite3BtreeNext\nbtree.c 6416"],
  ];
  lanes.forEach((lane, li) => {
    lane.forEach((t, i) => {
      const x = 0.5 + i * 3.14, y = li === 0 ? 2.05 : 3.95;
      const isBt = li === 1;
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.84, h: 1.25, rectRadius: 0.08, fill: { color: isBt ? OR.main : "C99A0A" }, shadow: shadow() });
      s.addText(t, { x, y, w: 2.84, h: 1.25, align: "center", valign: "middle", fontFace: MONO, fontSize: isBt ? 11 : 13.5, bold: true, color: "FFFFFF", margin: 0 });
      arrow(p, s, x + 1.42, 3.32, x + 1.42, 3.93, { width: 2 });
    });
  });
  const tips = ["커서 생성\n(루트 페이지 지정)", "rowid로 탐색\n(32~39장)", "레코드 읽기\n(40~44장)", "다음 셀\n(45~47장)"];
  tips.forEach((t, i) => s.addText(t, { x: 0.5 + i * 3.14, y: 5.35, w: 2.84, h: 0.65, align: "center", fontFace: F, fontSize: 11, color: C.muted, margin: 0 }));
  band(p, s, "7주 \"OP_OpenRead의 p2 = 루트 페이지\" 약속의 회수 지점 — 오늘 이 4화살표를 하나씩 연다", { y: 6.15 });
  s.addNotes("기준 그림 6호. 닫기(sqlite3BtreeCloseCursor 4860행)까지 하면 커서 생애 5단계.");
}

// ---------- S31 sqlite3BtreeCursor
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "① sqlite3BtreeCursor — 커서 생성", n: 35, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_OpenRead (vdbe.c 4541)", "sqlite3BtreeCursor", "btreeCursor"],
    cur: 1,
    header: "src/btree.c : sqlite3BtreeCursor 4799행 · v3.54.1",
    lines: [
      "int sqlite3BtreeCursor(",
      "  Btree *p,        /* The btree */",
      "  Pgno iTable,     /* Root page of table to open */",
      "  int wrFlag,      /* 1 to write. 0 read-only */",
      "  struct KeyInfo *pKeyInfo, /* First arg to xCompare() */",
      "  BtCursor *pCur   /* Write new cursor here */",
      "){",
      "  if( p->sharable ){",
      "    return btreeCursorWithLock(p, iTable,",
      "                 wrFlag, pKeyInfo, pCur);",
      "  }else{",
      "    return btreeCursor(p, iTable, wrFlag,",
      "                 pKeyInfo, pCur);",
      "  }",
      "}",
    ],
    hl: [2, 4],
    note: "iTable = 루트 페이지 번호 · pKeyInfo 유무로 테이블/인덱스 커서가 갈린다 — 7주 p2·p4의 실체",
  });
  s.addNotes("7주 OP_OpenRead 설명(vdbe.c 4455행)이 P4=KeyInfo면 인덱스라고 못박은 것과 정확히 대응.");
}

// ---------- S32 moveToRoot 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T3", title: "② moveToRoot — 커서를 루트에 올린다", n: 36, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 3.4, size: 12,
    header: "src/btree.c : moveToRoot 5586행 · v3.54.1 (발췌)",
    lines: [
      "static int moveToRoot(BtCursor *pCur){",
      "  MemPage *pRoot;",
      "  int rc = SQLITE_OK;",
      "  ...",
      "  }else if( pCur->pgnoRoot==0 ){",
      "    pCur->eState = CURSOR_INVALID;",
      "    return SQLITE_EMPTY;",
      "  }else{",
      "    rc = getAndInitPage(pCur->pBt, pCur->pgnoRoot,",
      "                    &pCur->pPage, pCur->curPagerFlags);",
      "    if( rc!=SQLITE_OK ){",
      "      pCur->eState = CURSOR_INVALID;  return rc;",
      "    }",
      "    pCur->iPage = 0;",
      "  }",
    ],
    hl: [8, 9],
  });
  card(p, s, { x: MAR, y: 5.25, w: 6.0, h: 1.55, fill: C.tint, title: "루트 = pgnoRoot", body: "커서 생성 시 받은 루트 페이지 번호 — test.db의 t는 2 (실측)", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.25, w: 6.03, h: 1.55, fill: C.tint2, title: "빈 트리 = SQLITE_EMPTY", body: "pgnoRoot==0 → 상위(OP_SeekRowid)가 *pRes=-1로 받아 처리", ts: 14, bs: 11.5 });
  s.addNotes("빈 루트(셀 0개)도 EMPTY 처리(5893행 부근). iPage=0이 스택 리셋.");
}

// ---------- S33 루트 페이지 번호
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T2", title: "루트 페이지 번호 — sqlite_schema.rootpage", n: 37, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["type", "name", "tbl_name", "rootpage", "sql"],
    colW: [1.8, 1.8, 1.9, 1.6, 5.23],
    rows: [
      ["table", "t", "t", "2", "CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT)"],
    ],
    fs: 12, rowH: 0.5, hlRow: 0,
  });
  s.addText("↑ test.db 페이지 1의 셀을 레코드로 푼 것 — 실측 (rootpage 바이트 0x02는 파일 0x0FD2)", { x: MAR, y: 3.0, w: 12.3, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.accentText, margin: 0 });
  byteRow(s, { x: 2.2, y: 3.5, bytes: [{ b: "3B", c: OR.hi, t: OR.tx }, { b: "01", c: OR.main }, { b: "06", c: OR.deep }, { b: "17", c: C.prim }, { b: "0F", c: C.prim }, { b: "0F", c: C.prim }, { b: "01", c: C.prim }, { b: "67", c: C.prim }, { b: "table", c: OR.soft, t: OR.tx }, { b: "t", c: OR.soft, t: OR.tx }, { b: "t", c: OR.soft, t: OR.tx }, { b: "02", c: "FF5252" }, { b: "sql…", c: OR.soft, t: OR.tx }], cw: 0.78, ch: 0.5, size: 11 });
  glab(s, { x: 9.06, y: 4.04, w: 1.7, txt: "rootpage = 2 ↑", c: "FF5252" });
  rows3(p, s, [
    { lead: "CREATE 때 정해진다", desc: "테이블마다 루트가 할당 — sqlite_schema 행에 적힌 페이지 번호가 곧 주소" },
    { lead: "스키마 트리의 루트는 항상 페이지 1", desc: "open 직후 스키마 읽기가 페이지 1부터 시작하는 이유 (hdrOffset=100)" },
    { lead: "루트 번호는 분할해도 안 바뀐다", desc: "깊이가 늘면 루트 '내용'이 내부 페이지로 재탄생할 뿐 (60장)" },
  ], { y: 4.55, rowH: 0.78 });
  s.addNotes("6주 sqlite_schema 5열 회상. 빨간 02바이트(0x0FD2)가 곧 't는 페이지 2에서 시작'이라는 문장.");
}

// ---------- S34 셀 포인터 이진 탐색
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "③ 셀 포인터 이진 탐색 — 정렬된 셀에서 좁히기", n: 38, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_SeekRowid (vdbe.c 5632)", "sqlite3BtreeTableMoveto", "findCellPastPtr"],
    cur: 1,
    header: "src/btree.c : sqlite3BtreeTableMoveto 5917행 · v3.54.1 (발췌)",
    lines: [
      "    lwr = 0;",
      "    upr = pPage->nCell-1;",
      "    idx = upr>>(1-biasRight);",
      "    for(;;){",
      "      i64 nCellKey;",
      "      pCell = findCellPastPtr(pPage, idx);",
      "      ...  /* 리프면 payload varint 건너뛰기 */",
      "      nCellKey = sqlite3VarintValue(pCell);",
      "      if( nCellKey<intKey ){",
      "        lwr = idx+1;",
      "        if( lwr>upr ){ c = -1; break; }",
      "      }else if( nCellKey>intKey ){",
      "        upr = idx-1;",
      "        if( lwr>upr ){ c = +1; break; }",
      "      }",
    ],
    hl: [5, 7],
    note: "rowid가 intKey보다 작으면 오른쪽 절반, 크면 왼쪽 절반 — 페이지 2(셀 2개)면 비교 1번으로 끝",
  });
  s.addNotes("이진 탐색 본체. idx=(lwr+upr)>>1 갱신은 반복문 끝(5942행). biasRight는 범위 끝 탐색 힌트.");
}

// ---------- S35 비교 함수
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T3", title: "비교 — 테이블은 정수, 인덱스는 레코드", n: 39, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.15, size: 12.5,
    header: "src/btree.c : sqlite3BtreeTableMoveto 5931행 · v3.54.1",
    lines: [
      "nCellKey = sqlite3VarintValue(pCell);  /* rowid 정수 비교 */",
      "assert( pCur->pKeyInfo==0 );          /* 테이블 커서 전제 */",
    ],
    hl: [0],
  });
  codePanel(p, s, {
    y: 3.15, h: 1.15, size: 12.5,
    header: "src/btree.c : sqlite3BtreeIndexMoveto 6068행 · v3.54.1",
    lines: [
      "int sqlite3BtreeIndexMoveto(BtCursor *pCur, UnpackedRecord *pIdxKey,",
      "                            int *pRes);   /* xKeyInfo 비교 함수 사용 */",
    ],
    hl: [0],
  });
  card(p, s, { x: MAR, y: 4.6, w: 6.0, h: 1.55, fill: C.tint, title: "테이블 (intKey)", body: "셀에서 varint 하나 읽으면 끝 — 정렬 기준이 8바이트 정수라서", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 4.6, w: 6.03, h: 1.55, fill: C.tint2, title: "인덱스 (레코드 비교)", body: "키 전체가 레코드 — KeyInfo의 collation으로 열 단위 비교 (5주 BINARY 회상)", ts: 14, bs: 11.5 });
  s.addNotes("같은 이진 탐색 골격에 비교기만 교체 — pKeyInfo가 NULL이면 정수, 있으면 vdbeRecordCompare.");
}

// ---------- S36 moveToChild
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "④ moveToChild — 자식 페이지로 (스택 push)", n: 40, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3BtreeTableMoveto", "moveToChild", "getAndInitPage"],
    cur: 1,
    header: "src/btree.c : moveToChild 5486행 · v3.54.1 (발췌)",
    lines: [
      "static int moveToChild(BtCursor *pCur, u32 newPgno){",
      "  int rc;",
      "  ...",
      "  if( pCur->iPage>=(BTCURSOR_MAX_DEPTH-1) ){",
      "    return SQLITE_CORRUPT_BKPT;  /* 깊이 20 초과 */",
      "  }",
      "  pCur->info.nSize = 0;",
      "  pCur->aiIdx[pCur->iPage] = pCur->ix;",
      "  pCur->apPage[pCur->iPage] = pCur->pPage;",
      "  pCur->ix = 0;",
      "  pCur->iPage++;",
      "  rc = getAndInitPage(pCur->pBt, newPgno,",
      "                  &pCur->pPage, pCur->curPagerFlags);",
      "  ...",
    ],
    hl: [7, 8],
    note: "7~8행이 push — 24장 스택 그림의 실체. 내려간 자식이 비었거나 종류가 다르면 CORRUPT",
  });
  s.addNotes("newPgno는 부모 셀 앞의 4바이트 자식 ptr 또는 맨 오른쪽 자식(헤더 8번).");
}

// ---------- S37 리프 도착 판정
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T2", title: "⑤ 리프 도착 — leaf 플래그에서 탐색 종료", n: 41, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.5, size: 12,
    header: "src/btree.c : sqlite3BtreeTableMoveto 5943~5954행 · v3.54.1 (발췌)",
    lines: [
      "        assert( nCellKey==intKey );",
      "        pCur->ix = (u16)idx;",
      "        if( !pPage->leaf ){",
      "          lwr = idx;",
      "          goto moveto_table_next_layer;  /* 다시 내려감 */",
      "        }else{",
      "          pCur->curFlags |= BTCF_ValidNKey;",
      "          pCur->info.nKey = nCellKey;",
      "          pCur->info.nSize = 0;",
      "          *pRes = 0;",
      "          return SQLITE_OK;   /* 리프 = 탐색 종료 */",
      "        }",
    ],
    hl: [2, 10],
  });
  card(p, s, { x: MAR, y: 4.35, w: 6.0, h: 1.55, fill: C.tint, title: "leaf 판정의 재료", body: "플래그 1바이트 & 0x08 — test.db 페이지 1·2 모두 0x0D(리프)라 한 번에 종료", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 4.35, w: 6.03, h: 1.55, fill: C.tint2, title: "커서가 확보하는 것", body: "ix(셀 위치)·info.nKey(rowid) — 다음 호출에서 재탐색을 건너뛰는 캐시", ts: 14, bs: 11.5 });
  s.addNotes("t는 리프 한 층이라 moveToRoot→이진탐색→종료. 내부였다면 moveToChild로 반복.");
}

// ---------- S38 TableMoveto 전체 흐름 그림 (T4 기준그림 7)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T4", title: "sqlite3BtreeTableMoveto 전체 — 루트에서 리프까지", n: 42, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.55, y: 1.6, w: 4.2, h: 0.62, rectRadius: 0.07, fill: { color: OR.main }, shadow: shadow() });
  s.addText("moveToRoot(pCur)", { x: 4.55, y: 1.6, w: 4.2, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 14, bold: true, color: "FFFFFF", margin: 0 });
  arrow(p, s, 6.65, 2.24, 6.65, 2.6, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.55, y: 2.62, w: 4.2, h: 0.62, rectRadius: 0.07, fill: { color: OR.mid }, shadow: shadow() });
  s.addText("이진 탐색 (lwr/upr) 5917행", { x: 4.55, y: 2.62, w: 4.2, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: OR.tx, margin: 0 });
  arrow(p, s, 6.65, 3.26, 6.65, 3.62, { width: 2.5 });
  s.addShape(p.shapes.RECTANGLE, { x: 4.55, y: 3.64, w: 4.2, h: 0.58, fill: { color: C.accentSoft }, line: { color: C.accent, width: 1.5 } });
  s.addText("leaf?  (flags & 0x08)", { x: 4.55, y: 3.64, w: 4.2, h: 0.58, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 8.77, 3.93, 9.9, 3.93, { width: 2 }); glab(s, { x: 8.72, y: 3.55, w: 1.3, txt: "예" });
  arrow(p, s, 6.65, 4.24, 6.65, 4.6, { width: 2 }); glab(s, { x: 6.82, y: 4.24, w: 1.3, txt: "아니오" });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.55, y: 4.62, w: 4.2, h: 0.62, rectRadius: 0.07, fill: { color: OR.mid }, shadow: shadow() });
  s.addText("moveToChild(chldPg) — push", { x: 4.55, y: 4.62, w: 4.2, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: OR.tx, margin: 0 });
  s.addText("↻ 내려간 자식에서 이진 탐색 반복", { x: 4.75, y: 5.34, w: 4.0, h: 0.3, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.92, y: 3.62, w: 2.85, h: 0.62, rectRadius: 0.07, fill: { color: C.prim }, shadow: shadow() });
  s.addText("ix 확정 · *pRes · 반환", { x: 9.92, y: 3.62, w: 2.85, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 12, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("int sqlite3BtreeTableMoveto(BtCursor*, i64 intKey, int biasRight, int *pRes) — btree.c 5837행", { x: 0.7, y: 5.9, w: 12.0, h: 0.3, fontFace: MONO, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  band(p, s, "3주 gdb 스택 한가운데 있던 이 함수 — OP_SeekRowid가 부르고, 결과는 커서 위치로 돌아간다", { y: 6.3 });
  s.addNotes("기준 그림 7호. 시그니처·줄번호 전부 실측. 39장이 반환 규약.");
}

// ---------- S39 찾음/못 찾음 반환 규약
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "⑤ 반환 규약 — OP_SeekRowid가 받는 것", n: 43, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.35, size: 12,
    header: "src/vdbe.c : OP_SeekRowid 5067행 · v3.54.1 (호출부 실측)",
    lines: [
      "rc = sqlite3BtreeTableMoveto(pC->uc.pCursor,",
      "                             (u64)iKey, 0, &res);",
      "if( rc ) goto abort_due_to_error;",
    ],
    hl: [0],
  });
  const res = [
    ["*pRes = 0", "찾음 — 커서가 그 셀 위 (ix·info.nKey 확정)", C.tint],
    ["*pRes = −1 / +1", "못 찾음 — 커서는 \"삽입될 위치\" (작은 쪽 끝·큰 쪽 끝)", C.tint2],
    ["SQLITE_EMPTY", "빈 트리 — VDBE가 즉시 \"행 없음\" 처리", C.tint2],
  ];
  res.forEach((r, i) => {
    const y = 3.35 + i * 0.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.82, rectRadius: 0.07, fill: { color: r[2] }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(r[0], { x: MAR + 0.3, y, w: 3.2, h: 0.82, valign: "middle", fontFace: MONO, fontSize: 14.5, bold: true, color: C.primDeep, margin: 0 });
    s.addText(r[1], { x: 4.0, y, w: 8.3, h: 0.82, valign: "middle", fontFace: F, fontSize: 13, color: C.text, margin: 0 });
  });
  band(p, s, "\"못 찾음도 위치다\" — +1/−1은 곧바로 OP_Insert의 삽입 위치가 된다 (50장 seekResult)", { y: 6.28 });
  s.addNotes("SeekRowid는 *pRes로 점프 여부 결정. 못 찾은 위치가 곧 삽입 위치 — 읽기와 쓰기가 커서로 이어진다.");
}

// ---------- S40 sqlite3BtreePayload
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "⑥ sqlite3BtreePayload — 레코드 본체 읽기", n: 44, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_Column (vdbe.c 3047)", "sqlite3BtreePayload", "accessPayload"],
    cur: 1,
    header: "src/btree.c : sqlite3BtreePayload 5377행 · v3.54.1",
    lines: [
      "int sqlite3BtreePayload(BtCursor *pCur,",
      "                 u32 offset, u32 amt, void *pBuf){",
      "  assert( cursorHoldsMutex(pCur) );",
      "  assert( pCur->eState==CURSOR_VALID );",
      "  return accessPayload(pCur, offset, amt,",
      "                   (unsigned char*)pBuf, 0);",
      "}",
      "",
      "/* accessPayload(5155)가 오버플로 체인까지",
      "   합쳐서 복사해 준다 */",
    ],
    hl: [0, 4],
    note: "offset·amt = 레코드 안에서 필요한 구간 — OP_Column은 컬럼 하나의 구간만 달라고 한다",
  });
  s.addNotes("7줄 진입 함수 — 실제 일은 accessPayload(5155행). blob_read용 변형(5390행)도 있음.");
}

// ---------- S41 payload 크기와 오버플로 판단
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T2", title: "로컬 한계 — 몇 바이트까지 페이지 안에 두나", n: 45, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.65, size: 12,
    header: "src/btree.c : 3471~3474행 · v3.54.1 (실측)",
    lines: [
      "pBt->maxLocal = (u16)((pBt->usableSize-12)*64/255 - 23);",
      "pBt->minLocal = (u16)((pBt->usableSize-12)*32/255 - 23);",
      "pBt->maxLeaf  = (u16)(pBt->usableSize - 35);",
      "pBt->minLeaf  = (u16)((pBt->usableSize-12)*32/255 - 23);",
    ],
    hl: [2],
  });
  const nums = [
    ["maxLeaf = 4,061", "= 4096 − 35 : 리프 셀 payload의 페이지 내 상한"],
    ["minLeaf = 489", "재분배 후 리프가 가져야 할 최소 (55·56장 기준)"],
    ["maxLocal = 1,002", "내부 페이지용 한계 — 테이블 내부엔 레코드가 없다"],
    ["BT_MAX_LOCAL = 65,501", "절대 상한 상수 — btreeInt.h 503행 (65536 − 35)"],
  ];
  nums.forEach((n, i) => {
    const x = MAR + (i % 2) * 6.3, y = 3.5 + Math.floor(i / 2) * 1.62;
    card(p, s, { x, y, w: 6.03, h: 1.55, fill: i === 0 ? C.accentSoft : C.tint2, title: n[0], body: n[1], ts: 14.5, bs: 11.5 });
  });
  s.addNotes("숫자는 usableSize=4,096 대입값(실측 계산). 12=헤더+포인터 여유, 35=헤더+ovfl ptr 등. hello 8B는 로컬.");
}

// ---------- S42 로컬 셀 vs 오버플로 체인 그림 (T4 기준그림 8)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T4", title: "큰 payload는 페이지를 넘어 — 오버플로 체인", n: 46, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 0.7, y: 1.7, w: 4.6, h: 2.6, rectRadius: 0.08, fill: { color: "FFFFFF" }, line: { color: OR.main, width: 2 }, shadow: shadow() });
  s.addText("리프 페이지", { x: 0.7, y: 1.78, w: 4.6, h: 0.3, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: 0.9, y: 2.14, w: 4.2, h: 0.5, fill: { color: OR.soft } });
  s.addText("로컬 payload (≤ maxLeaf)", { x: 0.9, y: 2.14, w: 4.2, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: OR.tx, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: 0.9, y: 2.74, w: 4.2, h: 0.5, fill: { color: "FF5252" } });
  s.addText("다음 ovfl 페이지 번호 (4B)", { x: 0.9, y: 2.74, w: 4.2, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("셀 나머지 공간 — 다른 셀들", { x: 0.9, y: 3.35, w: 4.2, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, color: C.muted, margin: 0 });
  gbox(s, { x: 5.9, y: 1.7, w: 6.7, h: 1.1, txt: "오버플로 페이지 7\n다음(4B)=12 · 데이터 4,092B", fill: OR.mid, mono: false, fs: 12 });
  gbox(s, { x: 5.9, y: 3.05, w: 6.7, h: 1.1, txt: "오버플로 페이지 12\n다음(4B)=0 · 나머지 데이터 (체인 끝)", fill: OR.off, mono: false, fs: 12, tc: C.muted, dash: true });
  arrow(p, s, 5.3, 2.99, 5.88, 2.25, { color: "FF5252", width: 2.5 });
  arrow(p, s, 9.2, 2.82, 9.2, 3.03, { width: 2.5 });
  s.addText("체인의 끝 = 다음 번호 0 — accessPayload가 끊김 없이 이어 붙인다 (40장)", { x: 0.7, y: 4.55, w: 12.0, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  card(p, s, { x: MAR, y: 5.05, w: 6.0, h: 1.55, fill: C.tint, title: "임계값 산법", body: "K = minLocal + (P − minLocal) % (usable − 4)\nP = payload 크기 — 경계에 걸치면 로컬을 늘려 체인 수 절약", ts: 13.5, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.05, w: 6.03, h: 1.55, fill: C.tint2, title: "test.db는 체인 없음", body: "hello 8B ≪ maxLeaf 4,061 — 오버플로는 큰 TEXT를 넣어야 만난다 (71장 예습)", ts: 13.5, bs: 11.5 });
  s.addNotes("기준 그림 8호. ovfl 페이지 = [4B next][U-4 데이터] — 페이지 종류 'overflow'가 이것 (3장).");
}

// ---------- S43 OP_Column이 레코드를 해석
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T2", title: "OP_Column — b가 aRow를 들여다본다", n: 47, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.35, size: 12,
    header: "src/vdbe.c : OP_Column 3114~3115행 · v3.54.1 (실측)",
    lines: [
      "pC->payloadSize = sqlite3BtreePayloadSize(pCrsr);",
      "pC->aRow = sqlite3BtreePayloadFetch(pCrsr, &pC->szRow);",
    ],
    hl: [1],
  });
  rows3(p, s, [
    { lead: "복사하지 않고 가리킨다", desc: "aRow = 셀 안 레코드 포인터 — 크면 accessPayload로 버퍼 복사 후 진행" },
    { lead: "해석은 serial type로", desc: "헤더의 번호를 읽어 컬럼 위치·타입 결정 — 다음 장 산법" },
    { lead: "7주 약속 이행", desc: "\"컬럼 값은 커서가 가리킨 레코드에서\"라던 설명의 마지막 조각" },
  ], { y: 3.35, rowH: 0.88 });
  band(p, s, "EXPLAIN로 본 OP_Column이 실제로 붙잡는 것 = 0x1FF6의 \"03 00 17 hello\"", { y: 6.1 });
  s.addNotes("OP_Column은 vdbe.c 최대 case 블록(3047행~) — 오늘은 진입 두 줄만. opcode는 7주 표와 동일.");
}

// ---------- S44 컬럼 오프셋 계산
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T2", title: "컬럼 오프셋 — serial type 길이를 누적한다", n: 48, total: T, weekLabel: WK });
  const seg = [
    ["03", "헤더 3B", OR.deep],
    ["00", "a 타입 (0B)", C.prim],
    ["17", "b 타입 (5B)", C.prim],
    ["(a 값 없음)", "offset 3", OR.off],
    ["68 65 6C 6C 6F", "b 값 @ offset 3", OR.soft],
  ];
  let cx = 0.9;
  seg.forEach((g) => {
    const w = 0.7 + g[0].length * 0.105;
    s.addShape(p.shapes.RECTANGLE, { x: cx, y: 1.85, w, h: 0.62, fill: { color: g[2] } });
    s.addText(g[0], { x: cx, y: 1.85, w, h: 0.62, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: g[2] === OR.soft || g[2] === OR.off ? OR.tx : "FFFFFF", margin: 0 });
    s.addText(g[1], { x: cx - 0.35, y: 2.52, w: w + 0.7, h: 0.3, align: "center", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
    cx += w + 0.14;
  });
  rows3(p, s, [
    { lead: "① 헤더를 훑는다", desc: "헤더 길이 varint(03) → 타입 배열 [00, 17] 순서대로 읽기" },
    { lead: "② 목표 직전까지 누적", desc: "b(2번째 열) 직전까지 길이 합 = 0(NULL) — 즉 값은 헤더 끝(=3)에서 시작" },
    { lead: "③ 타입이 읽는 법까지 결정", desc: "17=TEXT 5B → 5바이트 읽어 UTF-8 문자열 완성 — 12·14장 규칙의 소비자" },
  ], { y: 3.35, rowH: 0.92 });
  band(p, s, "\"SELECT b FROM t WHERE a=1\" — a로 셀을 찾고(34장), b를 이 산법으로 꺼낸다", { y: 6.25 });
  s.addNotes("13장 3단 그림과 짝. NULL·8·9 타입은 본체 0B라 오프셋만 지나친다.");
}

// ---------- S45 sqlite3BtreeNext ①
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T5", title: "⑦ sqlite3BtreeNext ① — 같은 페이지 안에서", n: 49, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_Next (vdbe.c)", "sqlite3BtreeNext", "btreeNext"],
    cur: 1,
    header: "src/btree.c : sqlite3BtreeNext 6416행 · v3.54.1",
    lines: [
      "int sqlite3BtreeNext(BtCursor *pCur, int flags){",
      "  MemPage *pPage;",
      "  ...",
      "  pPage = pCur->pPage;",
      "  if( (++pCur->ix)>=pPage->nCell ){",
      "    pCur->ix--;",
      "    return btreeNext(pCur);  /* 경계 → 46장 */",
      "  }",
      "  if( pPage->leaf ){",
      "    return SQLITE_OK;        /* 이게 99%의 경로 */",
      "  }else{",
      "    return moveToLeftmost(pCur);",
      "  }",
      "}",
    ],
    hl: [4, 9],
    note: "ix++ 하나가 다음 행의 전부 — test.db(셀 2개)면 ix 0→1, 다시 Next하면 경계(46장)",
  });
  s.addNotes("흔한 경우의 최적화가 함수 앞쪽에 — SQLite 스타일(핫 패스 우선).");
}

// ---------- S46 sqlite3BtreeNext ② 페이지 경계 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T4", title: "⑦ Next ② — 페이지 경계: pop 후 다음 divider로", n: 50, total: T, weekLabel: WK });
  const pg = (x, y, label, cells) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.6, h: 1.75, rectRadius: 0.07, fill: { color: "FFFFFF" }, line: { color: OR.main, width: 1.75 }, shadow: shadow() });
    s.addText(label, { x, y: y + 0.05, w: 3.6, h: 0.3, align: "center", fontFace: MONO, fontSize: 10.5, bold: true, color: C.muted, margin: 0 });
    cells.forEach((c, i) => {
      s.addShape(p.shapes.RECTANGLE, { x: x + 0.45 + i * 1.4, y: y + 0.5, w: 1.25, h: 0.5, fill: { color: c[1] } });
      s.addText(c[0], { x: x + 0.45 + i * 1.4, y: y + 0.5, w: 1.25, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: c[1] === OR.soft ? OR.tx : "FFFFFF", margin: 0 });
    });
    s.addShape(p.shapes.RECTANGLE, { x: x + 0.45 + cells.length * 1.4, y: y + 0.5, w: 1.25, h: 0.5, fill: { color: OR.off } });
    s.addText("…", { x: x + 0.45 + cells.length * 1.4, y: y + 0.5, w: 1.25, h: 0.5, align: "center", valign: "middle", fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
  };
  pg(0.7, 1.8, "부모 (내부 0x05)", [["rowid 10", OR.mid], ["rowid 20 ◀", OR.main]]);
  pg(4.85, 3.6, "리프 L1 — 커서: 마지막 셀", [["…", OR.off], ["rowid 12 (ix 끝)", OR.soft]]);
  pg(9.0, 3.6, "리프 L2 — 도착: 첫 셀", [["rowid 20", OR.soft], ["…", OR.off]]);
  arrow(p, s, 6.6, 3.55, 4.4, 2.55, { color: OR.deep, width: 2.5 });
  glab(s, { x: 4.55, y: 2.26, w: 2.5, txt: "① moveToParent (pop)" });
  arrow(p, s, 5.15, 2.75, 9.6, 3.56, { color: OR.deep, width: 2.5 });
  glab(s, { x: 6.75, y: 2.26, w: 2.9, txt: "② 부모 ix++ → divider 20" });
  s.addShape(p.shapes.LINE, { x: 10.8, y: 3.32, w: 0, h: 0.24, line: { color: OR.deep, width: 2.5, endArrowType: "triangle" } });
  glab(s, { x: 10.35, y: 3.02, w: 2.3, txt: "③ moveToLeftmost" });
  card(p, s, { x: MAR, y: 5.45, w: 6.0, h: 1.45, fill: C.tint, title: "왜 pop이 필요한가", body: "다음 리프의 번호는 부모 divider가 알고 있다 — 리프끼리는 연결되어 있지 않다", ts: 13.5, bs: 11.5 });
  card(p, s, { x: 6.8, y: 5.45, w: 6.03, h: 1.45, fill: C.tint2, title: "루트에서 넘치면", body: "SQLITE_DONE — 스캔 종료. 비용은 \"깊이\"만큼의 페이지 접근", ts: 13.5, bs: 11.5 });
  s.addNotes("B+트리 변형: 리프에 링크가 없다 — 오름차순 순회가 부모를 거친다. 24장 스택이 여기서 쓰인다.");
}

// ---------- S47 전체 스캔 = Next 루프 그림 (T4)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T4", title: "전체 스캔 = Rewind + Next 루프 — 7주와 연결", n: 51, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 1.9, w: 3.3, h: 0.8, txt: "OP_Rewind\n(첫 셀로 = TableMoveto)", fill: OR.main, mono: false, fs: 12 });
  arrow(p, s, 4.0, 2.3, 4.75, 2.3, { width: 2.5 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 4.75, y: 1.75, w: 4.6, h: 1.35, rectRadius: 0.08, fill: { color: "C99A0A" }, shadow: shadow() });
  s.addText("루프 몸통 (7주 35장)\nOP_Column … → OP_Next", { x: 4.75, y: 1.75, w: 4.6, h: 1.35, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: "FFFFFF", margin: 0 });
  s.addShape(p.shapes.LINE, { x: 7.05, y: 3.12, w: 0, h: 0.75, line: { color: C.primMid, width: 2.25 } });
  s.addShape(p.shapes.LINE, { x: 5.6, y: 3.87, w: 1.45, h: 0, line: { color: C.primMid, width: 2.25 } });
  arrow(p, s, 5.6, 3.87, 5.6, 3.14, { width: 2.25 });
  s.addText("SQLITE_ROW인 한 반복", { x: 7.3, y: 3.35, w: 3.4, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: C.primDeep, margin: 0 });
  arrow(p, s, 9.35, 2.3, 10.1, 2.3, { width: 2.5 });
  gbox(s, { x: 10.1, y: 1.9, w: 2.55, h: 0.8, txt: "SQLITE_DONE\n(스캔 종료)", fill: OR.deep, mono: false, fs: 12 });
  rows3(p, s, [
    { lead: "B-Tree가 내는 것은 위치뿐", desc: "Next는 셀로 커서를 옮긴다 — 값을 만드는 건 언제나 OP_Column" },
    { lead: "7주의 점프가 움직인 함수", desc: "OP_Next의 p2 점프 = 이 루프의 뒤처리 — 이제 그 안이 보인다" },
    { lead: "순서 보장", desc: "같은 페이지 안 포인터 순서 + divider 순회 = rowid 오름차순 (11장)" },
  ], { y: 4.35, rowH: 0.8 });
  s.addNotes("기준 그림 9호(스캔). EQP의 SCAN t가 이 루프 — 9주 키워드가 실체로 닫힌다.");
}

// ---------- S48 읽기 경로 요약
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · btree.c", type: "T2", title: "읽기 요약 — 커서 관점 4연산", n: 52, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["연산", "VDBE opcode (7주)", "btree.c 함수 · 위치 (실측)"],
    colW: [2.4, 4.13, 5.8],
    rows: [
      ["열기", "OP_OpenRead / OP_OpenWrite", "sqlite3BtreeCursor — 4799행"],
      ["탐색", "OP_SeekRowid / SeekGE·IdxGT", "sqlite3BtreeTableMoveto 5837 · IndexMoveto 6068"],
      ["읽기", "OP_Column", "sqlite3BtreePayload 5377 (+PayloadFetch)"],
      ["전진", "OP_Next / OP_Prev", "sqlite3BtreeNext 6416 (Prev 별도)"],
      ["닫기", "OP_Close", "sqlite3BtreeCloseCursor — 4860행"],
    ],
    fs: 12.5, rowH: 0.56,
  });
  band(p, s, "커서 생애 5단계 — opcode와 함수가 1:1 · 위치는 전부 grep 실측", { y: 5.5 });
  card(p, s, { x: MAR, y: 6.1, w: 12.33, h: 0.72, fill: C.accentSoft, title: "읽기는 전부 \"커서가 어디 있느냐\"로 환원된다 — 이제 같은 문장이 쓰기에서 반복된다", ts: 13.5 });
  s.addNotes("OP_Prev는 btreePrevious(6460행대). 여기까지 30~47장 압축.");
}

// ---------- D4 섹션: 쓰기 경로 — 삽입과 균형 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 5, title: "쓰기 경로 — 삽입과 균형", bridge: "읽기의 비밀을 봤다", q: "페이지가 꽉 차면 무슨 일이 나나?", n: 53, total: T, weekLabel: WK });
}

// ---------- S49 쓰기 경로 개관 (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T5", title: "쓰기 경로 개관 — 삽입에서 균형까지", n: 54, total: T, weekLabel: WK });
  const flow = [
    ["OP_Insert", "vdbe.c", "C99A0A"],
    ["sqlite3BtreeInsert\nbtree.c 9441", "커서 위치 전제", OR.main],
    ["insertCell\nbtree.c 7363", "포인터 끼워넣기", OR.main],
    ["공간 부족?", "sz+2 > nFree", C.accentSoft],
    ["balance\nbtree.c 9162", "→ balance_nonroot 8277", OR.mid],
    ["allocateBtreePage\nbtree.c 6546", "새 페이지 확보", OR.mid],
  ];
  flow.forEach((f, i) => {
    const x = 0.55 + (i % 3) * 4.33, y = 1.8 + Math.floor(i / 3) * 2.15;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.6, h: 1.35, rectRadius: 0.08, fill: { color: f[2] }, shadow: shadow() });
    s.addText([
      { text: f[0], options: { fontFace: MONO, fontSize: 12, bold: true, color: f[2] === C.accentSoft ? C.accentText : "FFFFFF", breakLine: true } },
      { text: f[1], options: { fontFace: F, fontSize: 11, color: f[2] === C.accentSoft ? C.accentText : "FFF3E2" } },
    ], { x: x + 0.15, y, w: 3.3, h: 1.35, align: "center", valign: "middle", margin: 0 });
    if (i % 3 < 2) arrow(p, s, x + 3.62, y + 0.67, x + 4.31, y + 0.67, { width: 2.5 });
  });
  s.addShape(p.shapes.LINE, { x: 11.55, y: 3.17, w: 0, h: 0.38, line: { color: C.primMid, width: 2.25 } });
  s.addShape(p.shapes.LINE, { x: 2.35, y: 3.55, w: 9.2, h: 0, line: { color: C.primMid, width: 2.25 } });
  arrow(p, s, 2.35, 3.55, 2.35, 3.91, { width: 2.25 });
  s.addText("공간이 남으면 (test.db의 hello·world) 3칸에서 끝 — 균형은 커지는 순간의 이야기", { x: 0.7, y: 6.15, w: 12.0, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.muted, margin: 0 });
  s.addNotes("기준 그림 10호(쓰기). 3단계: 조립·삽입 → 균형 → (필요시) 할당 — 62장 요약표로 닫는다.");
}

// ---------- S50 sqlite3BtreeInsert 진입
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T5", title: "① sqlite3BtreeInsert — 위치는 이미 커서에", n: 55, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_Insert (vdbe.c)", "sqlite3BtreeInsert", "insertCell"],
    cur: 1,
    header: "src/btree.c : sqlite3BtreeInsert 9441행 · v3.54.1 (발췌)",
    lines: [
      "int sqlite3BtreeInsert(",
      "  BtCursor *pCur,        /* Insert into the table of this cursor */",
      "  const BtreePayload *pX,/* Content of the row to be inserted */",
      "  int flags,             /* True if this is likely an append */",
      "  int seekResult         /* Result of prior IndexMoveto() call */",
      "){",
      "  int rc;",
      "  int loc = seekResult;  /* -1: before  +1: after */",
      "  ...",
      "  /* Save other cursors on this table */",
      "  if( pCur->curFlags & BTCF_Multiple ){",
      "    rc = saveAllCursors(p->pBt, pCur->pgnoRoot, pCur);",
      "    if( rc ) return rc;",
      "  }",
    ],
    hl: [3, 7],
    note: "탐색이 없다 — VDBE가 먼저 Moveto해 둔 커서 위에서 삽입한다 (39장 *pRes가 loc로 재활용)",
  });
  s.addNotes("seekResult = 아까 못 찾은 결과(-1/+1)의 재사용 — 읽기·쓰기가 커서 하나로 이어지는 설계.");
}

// ---------- S51 셀 조립
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T3", title: "② 셀 조립 — varint와 serial type의 동원", n: 56, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.4, size: 12,
    header: "src/btree.h : struct BtreePayload 317행 · v3.54.1 (발췌)",
    lines: [
      "struct BtreePayload {",
      "  const void *pKey;       /* Key content for indexes */",
      "  sqlite3_int64 nKey;     /* Size of pKey for indexes.",
      "                          ** PRIMARY KEY for tables */",
      "  const void *pData;      /* Data for tables. */",
      "  int nData;              /* Size of pData.  0 if none. */",
      "  int nZero;              /* Extra zero data appended */",
      "  ...                     /* aMem[] — 값 배열 지름길 */",
      "};",
    ],
    hl: [1, 2],
  });
  byteRow(s, { x: 1.7, y: 4.45, bytes: [{ b: "08", c: OR.hi, t: OR.tx }, { b: "01", c: OR.main }, { b: "03", c: OR.deep }, { b: "00", c: C.prim }, { b: "17", c: C.prim }, { b: "68 65 6C 6C 6F", c: OR.soft, t: OR.tx }], cw: 1.55, ch: 0.56, size: 12 });
  s.addText("payload길이      rowid     레코드(헤더+값) — INSERT (1,'hello')의 결과, test.db 실측", { x: 1.7, y: 5.08, w: 9.6, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "12장 varint(08·01) + 14장 serial type(00·17) + 13장 레코드 — 파일 포맷 파트가 전부 여기 소비된다", { y: 5.7 });
  s.addNotes("직렬화는 vdbe.c sqlite3VdbeSerialType/PutVarint가 — btree.c는 바이트를 받아 페이지에 놓기만.");
}

// ---------- S52 insertCell
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T5", title: "③ insertCell — 포인터 배열에 끼워 넣기", n: 57, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3BtreeInsert", "insertCell", "allocateSpace"],
    cur: 1,
    header: "src/btree.c : insertCell 7363행 · v3.54.1 (발췌)",
    lines: [
      "static int insertCell(",
      "  MemPage *pPage, int i,   /* i-th cell 자리에 */",
      "  u8 *pCell, int sz, u8 *pTemp, Pgno iChild",
      "){",
      "  ...",
      "  data = pPage->aData;",
      "  rc = allocateSpace(pPage, sz, &idx);",
      "  ...",
      "  memcpy(&data[idx+4], pCell+4, sz-4);",
      "  put4byte(&data[idx], iChild);",
      "  pIns = pPage->aCellIdx + i*2;",
      "  memmove(pIns+2, pIns, 2*(pPage->nCell - i));",
      "  put2byte(pIns, idx);   /* 포인터 끼워넣기 */",
      "  pPage->nCell++;",
    ],
    hl: [11, 12],
    note: "본체는 뒤쪽 빈 공간에, 포인터는 정렬 위치에 memmove로 2바이트 밀어 끼운다 — 11장 그림의 쓰기편",
  });
  s.addNotes("memmove 한 번 = 삽입 비용의 핵. i 위치는 이진 탐색(34장)이 이미 정해준다.");
}

// ---------- S53 공간 부족 판정
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T2", title: "④ 공간 부족 — balance가 개입하는 순간", n: 58, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.9, size: 12,
    header: "src/btree.c : insertCell 7391행 · balance 9175행 · v3.54.1 (실측)",
    lines: [
      "/* insertCell — 못 넣으면 임시 보관 */",
      "if( pPage->nOverflow || sz+2>pPage->nFree ){",
      "  ... pPage->apOvfl[j] = pCell;  /* 오버플로 셀 */",
      "}",
      "",
      "/* balance — 재분배가 필요한가 */",
      "if( pPage->nOverflow==0 &&",
      "    pPage->nFree*3<=(int)pCur->pBt->usableSize*2 ){",
      "  break;   /* 여유 있음 — 균형 유지 불필요 */",
    ],
    hl: [1, 6],
  });
  card(p, s, { x: MAR, y: 3.8, w: 6.0, h: 1.55, fill: C.tint, title: "두 조건", body: "① 셀이 안 들어가거나(nFree 부족) ② 빈 공간이 페이지의 2/3를 넘으면 — 균형 조정", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 3.8, w: 6.03, h: 1.55, fill: C.tint2, title: "apOvfl[4] — 비상 창고", body: "못 넣은 셀은 MemPage의 임시 배열에 — balance가 페이지를 고친 뒤 제자리로", ts: 14, bs: 11.5 });
  band(p, s, "\"일단 받아두고 나중에 정리한다\" — 삽입 경로는 짧게, 균형은 별도 함수로 (다음 3장)", { y: 5.6 });
  s.addNotes("nFree*3 <= usable*2: 2/3 룰 — 최소 채움 불변식 유지. 오버플로 셀은 최대 4개(apOvfl[4]).");
}

// ---------- S54 balance() 개관
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T2", title: "⑤ balance() 개관 — 왜 형제와 재분배인가", n: 59, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.15, size: 12,
    header: "src/btree.c : balance 9162행 · v3.54.1 (구조 발췌)",
    lines: [
      "static int balance(BtCursor *pCur){",
      "  int rc = SQLITE_OK;",
      "  do {",
      "    MemPage *pPage = pCur->pPage;",
      "    if( pPage->nOverflow==0 && /* 균형 OK */ ... ){ break; }",
      "    else if( (iPage = pCur->iPage)==0 ){",
      "      ... balance_deeper(pPage, &pCur->apPage[1]);",
      "    }else{",
      "      ... balance_nonroot( 부모, ... );  /* 55~56장 */",
      "    }",
      "  } while( ... );  /* 부모로 올라가 반복 */",
      "}",
    ],
    hl: [6, 8],
  });
  rows3(p, s, [
    { lead: "B-Tree 불변식", desc: "모든 페이지는 minLocal 이상 — 반쪽짜리 페이지가 쌓이면 깊이가 불균형해진다" },
    { lead: "재분배 단위 = 형제 3개", desc: "앞·대상·뒤 페이지(NB=3, 7552행 실측)를 한 세트로 셀을 고르게 나눈다" },
    { lead: "루트가 넘치면?", desc: "balance_deeper — 깊이를 하나 늘린다 (60장 그림)" },
  ], { y: 4.1, rowH: 0.9 });
  s.addNotes("balance는 do-while로 부모 방향 전파 — 부모에 divider를 끼우며 다시 넘칠 수 있어서.");
}

// ---------- S55 balance_nonroot 그림 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T4", title: "balance_nonroot ① — 형제 3개 재분배", n: 60, total: T, weekLabel: WK });
  s.addText("NB = 3 — btree.c 7552행 실측  ·  apOld[] (재분배 전)", { x: 0.7, y: 1.32, w: 11.9, h: 0.3, align: "center", fontFace: MONO, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  gbox(s, { x: 2.9, y: 1.7, w: 7.5, h: 0.72, txt: "부모 페이지 — divider 셀들 (rowid 25 · 50)", fill: OR.mid, mono: false, fs: 12.5 });
  const olds = [
    ["형제 앞 (25 미만)", 3.6, ["셀", "셀", "셀"]],
    ["대상 페이지 (넘침!)", 5.9, ["셀", "셀", "셀", "셀", "셀"]],
    ["형제 뒤 (50 이상)", 8.2, ["셀", "셀"]],
  ];
  olds.forEach((o) => {
    const x = o[1], isMid = o[0].startsWith("대상");
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.75, w: 1.45, h: 2.3, rectRadius: 0.06, fill: { color: isMid ? OR.main : OR.soft }, line: { color: isMid ? OR.main : C.line, width: 1.5 } });
    o[2].forEach((c, i) => {
      s.addShape(p.shapes.RECTANGLE, { x: x + 0.12, y: 2.9 + i * 0.42, w: 1.21, h: 0.34, fill: { color: "FFFFFF" }, line: { color: isMid ? OR.main : C.line, width: 1 } });
      s.addText(c, { x: x + 0.12, y: 2.9 + i * 0.42, w: 1.21, h: 0.34, align: "center", valign: "middle", fontFace: MONO, fontSize: 9, bold: isMid, color: C.muted, margin: 0 });
    });
    arrow(p, s, x + 0.72, 2.44, x + 0.72, 2.73, { width: 1.5 });
    s.addText(o[0], { x: x - 0.35, y: 5.12, w: 2.15, h: 0.55, align: "center", fontFace: F, fontSize: 10, bold: true, color: isMid ? OR.deep : C.muted, margin: 0 });
  });
  arrow(p, s, 6.65, 5.72, 6.65, 6.05, { width: 3, color: OR.deep });
  s.addText("셀을 전부 꺼내 정렬 → 형제끼리 고르게 (apNew)", { x: 2.4, y: 5.76, w: 4.1, h: 0.3, align: "right", fontFace: F, fontSize: 11.5, bold: true, color: OR.deep, margin: 0 });
  [["앞 (3)", 3.4], ["대상 (3)", 5.3], ["뒤 (2)", 7.2], ["+1 분할", 9.1]].forEach((n, i) => {
    gbox(s, { x: n[1], y: 6.1, w: 1.6, h: 0.62, txt: n[0], fill: i === 3 ? C.tint : OR.mid, mono: false, fs: 11, tc: i === 3 ? C.primDeep : OR.tx });
  });
  s.addNotes("기준 그림 11호. divider(rowid 25·50)도 다시 계산되어 부모에 insertCell — 52장이 재사용된다.");
}

// ---------- S56 balance_nonroot 그림 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T4", title: "balance_nonroot ② — 재분배 불가 시 분할", n: 61, total: T, weekLabel: WK });
  s.addText("Before — 형제 3개가 다 찼다", { x: 0.7, y: 1.62, w: 5.4, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  [0, 1, 2].forEach((i) => {
    const x = 0.8 + i * 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.98, w: 1.55, h: 1.5, rectRadius: 0.06, fill: { color: OR.main } });
    [0, 1, 2, 3].forEach((c) => {
      s.addShape(p.shapes.RECTANGLE, { x: x + 0.12, y: 2.1 + c * 0.33, w: 1.31, h: 0.27, fill: { color: "FFFFFF" } });
      s.addText("셀", { x: x + 0.12, y: 2.1 + c * 0.33, w: 1.31, h: 0.27, align: "center", valign: "middle", fontFace: MONO, fontSize: 8.5, color: C.muted, margin: 0 });
    });
  });
  s.addText("After — 새 페이지 + divider 승진", { x: 7.2, y: 1.62, w: 5.4, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: OR.deep, margin: 0 });
  [0, 1, 2, 3].forEach((i) => {
    const x = 7.3 + i * 1.45;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.98, w: 1.28, h: 1.5, rectRadius: 0.06, fill: { color: i === 3 ? OR.deep : OR.mid } });
    [0, 1, 2].forEach((c) => {
      s.addShape(p.shapes.RECTANGLE, { x: x + 0.1, y: 2.12 + c * 0.36, w: 1.08, h: 0.3, fill: { color: "FFFFFF" } });
      s.addText("셀", { x: x + 0.1, y: 2.12 + c * 0.36, w: 1.08, h: 0.3, align: "center", valign: "middle", fontFace: MONO, fontSize: 8.5, color: C.muted, margin: 0 });
    });
    if (i === 3) s.addText("새 페이지", { x: x - 0.2, y: 3.52, w: 1.7, h: 0.28, align: "center", fontFace: F, fontSize: 10, bold: true, color: OR.deep, margin: 0 });
  });
  arrow(p, s, 6.15, 2.7, 7.05, 2.7, { width: 3, color: OR.deep });
  glab(s, { x: 6.02, y: 2.32, w: 1.15, txt: "분할" });
  gbox(s, { x: 2.6, y: 4.15, w: 8.1, h: 0.66, txt: "부모: divider 셀 1개 승진 (insertCell 재사용)", fill: OR.mid, mono: false, fs: 12 });
  arrow(p, s, 10.55, 3.62, 10.55, 4.13, { color: OR.deep, width: 2 });
  glab(s, { x: 10.7, y: 3.78, w: 1.9, txt: "rowid 75 승진" });
  rows3(p, s, [
    { lead: "새 페이지는 어디서", desc: "allocateBtreePage (58장) — 프리리스트 우선, 없으면 파일 끝 확장" },
    { lead: "부모도 넘치면?", desc: "balance의 do-while이 위로 전파 — 루트까지 (60장)" },
  ], { y: 5.15, rowH: 0.82 });
  s.addNotes("기준 그림 12호. 승진하는 divider는 부모의 이진 탐색 대상 — 트리 전체 정렬 불변.");
}

// ---------- S57 "이 함수는 읽는 데 하루가 걸린다"
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T2", title: "\"이 함수는 읽는 데 하루가 걸린다\"", n: 62, total: T, weekLabel: WK });
  s.addText("8277 ~ 9160행", { x: MAR, y: 1.8, w: 8.5, h: 1.0, fontFace: MONO, fontSize: 44, bold: true, color: OR.main, margin: 0 });
  s.addText("약 880줄짜리 balance_nonroot — btree.c(11,658줄)에서 가장 긴 함수", { x: MAR + 0.05, y: 2.82, w: 9.5, h: 0.4, fontFace: F, fontSize: 15, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "그래서 오늘은 그림으로", desc: "55·56장의 재분배·분할 그림이 이 함수의 줄거리 — 발죽하지 않는다 (약속)" },
    { lead: "주석이 안내판", desc: "함수 앞 25줄 주석이 반환 조건부터 서술 — aOvflSpace는 \"부모용 비상 버퍼(1페이지 크기)\"" },
    { lead: "정직한 안내", desc: "정독은 커버리지 주간(14주)에 — 오늘은 인자·반환·불변식만" },
  ], { y: 3.55, rowH: 0.9 });
  band(p, s, "\"안 읽을 목록\"도 지도의 일부 — 다 읽는 것이 아니라 구조를 아는 것 (2주 방법론)", { y: 6.32 });
  s.addNotes("8277 시작·9162 직전 종료 실측. aOvflSpace 주석: \"big enough to hold one page\".");
}

// ---------- S58 allocateBtreePage
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T5", title: "⑥ allocateBtreePage — 프리리스트에서 회수", n: 63, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["balance_nonroot", "allocateBtreePage", "getAndInitPage"],
    cur: 1,
    header: "src/btree.c : allocateBtreePage 6546행 · v3.54.1 (발췌)",
    lines: [
      "static int allocateBtreePage(",
      "  BtShared *pBt, MemPage **ppPage,",
      "  Pgno *pPgno, Pgno nearby, u8 eMode",
      "){",
      "  ...",
      "  /* EVIDENCE-OF: R-21003-45125 The 4-byte big-endian",
      "  ** integer at offset 36 stores the total number of",
      "  ** pages on the freelist. */",
      "  n = get4byte(&pPage1->aData[36]);",
      "  if( n>=mxPage ){ return SQLITE_CORRUPT_BKPT; }",
      "  if( n>0 ){",
      "    /* There are pages on the freelist.",
      "    ** Reuse one of those pages. */",
    ],
    hl: [8, 10],
    note: "헤더 36번 필드(4장)가 다시 등장 — 프리리스트가 있으면 회수, 없으면 파일 끝에 한 페이지 추가",
  });
  s.addNotes("EVIDENCE-OF 주석 = 문서 규칙 ID와 코드 대응 표시(TH3 검증). nearby·eMode는 autovacuum 힌트(61장).");
}

// ---------- S59 freePage2
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T5", title: "⑦ freePage2 — 삭제 페이지를 프리리스트로", n: 64, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_Delete", "sqlite3BtreeDelete 9873", "freePage2"],
    cur: 2,
    header: "src/btree.c : freePage2 6868행 · v3.54.1 (발췌)",
    lines: [
      "static int freePage2(BtShared *pBt,",
      "                MemPage *pMemPage, Pgno iPage){",
      "  MemPage *pPage1 = pBt->pPage1;",
      "  ...",
      "  if( iPage<2 || iPage>pBt->nPage ){",
      "    return SQLITE_CORRUPT_BKPT;",
      "  }",
      "  ...",
      "  /* Increment the free page count on pPage1 */",
      "  ...  /* trunk 목록에 이어 붙이거나",
      "           새 trunk 생성 */",
      "}",
    ],
    hl: [4, 8],
    note: "지워진 페이지는 디스크에서 사라지지 않고 목록으로 — 반대편(58장)과 정확히 짝",
  });
  s.addNotes("페이지 1은 절대 프리가 될 수 없음(iPage<2 가드). VACUUM이 파일을 다시 쓰는 이유(61장).");
}

// ---------- S60 루트 분할 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T4", title: "루트 분할 — balance_deeper, 깊이 +1", n: 65, total: T, weekLabel: WK });
  s.addText("Before — 루트(리프)가 넘침", { x: 0.7, y: 1.72, w: 5.4, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  gbox(s, { x: 1.7, y: 2.1, w: 3.4, h: 1.5, txt: "페이지 2 (0x0D 리프)\n셀 5개 + 오버플로 셀", fill: OR.main, mono: false, fs: 11.5 });
  s.addText("After — 루트는 내부 페이지로", { x: 7.2, y: 1.72, w: 5.4, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: OR.deep, margin: 0 });
  gbox(s, { x: 7.5, y: 2.0, w: 4.5, h: 0.7, txt: "페이지 2 (0x05 내부로 재탄생)", fill: OR.mid, mono: false, fs: 11.5 });
  gbox(s, { x: 7.0, y: 3.3, w: 2.1, h: 0.85, txt: "새 자식 A\n(내용 이전)", fill: OR.soft, mono: false, fs: 10.5 });
  gbox(s, { x: 10.3, y: 3.3, w: 2.1, h: 0.85, txt: "자식 B\n(분할)", fill: OR.soft, mono: false, fs: 10.5 });
  arrow(p, s, 8.1, 2.72, 8.1, 3.28, { width: 2 });
  arrow(p, s, 11.3, 2.72, 11.3, 3.28, { width: 2 });
  arrow(p, s, 5.15, 2.85, 7.45, 2.35, { width: 3, color: OR.deep });
  glab(s, { x: 5.45, y: 2.92, w: 2.2, txt: "balance_deeper" });
  rows3(p, s, [
    { lead: "루트 번호는 그대로 2", desc: "sqlite_schema.rootpage가 가리키는 번호는 불변 — 내용물이 자식으로 내려간다" },
    { lead: "깊이 증가는 여기서만", desc: "트리가 자라는 방향은 위 — 9081행 balance_deeper (실측)" },
    { lead: "깊이 내리는 쪽도 있다", desc: "balance_shallower — 다 비워지면 루트가 자식에게 양보 (이름만)" },
  ], { y: 4.5, rowH: 0.78 });
  s.addNotes("기준 그림 13호. 커서도 iPage가 늘며 따라감(24장). shallower는 8192행 주석에 언급.");
}

// ---------- S61 autovacuum 차이
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T2", title: "autovacuum — 프리리스트 운영이 달라진다 (이름만)", n: 66, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "기본: 빈 페이지는 제자리에", desc: "freePage2로 목록만 관리 — 파일 크기는 저절로 줄지 않는다" },
    { lead: "VACUUM: 새 파일로 통째 재작성", desc: "빈 페이지를 뺀 채 페이지 번호를 다시 매긴다 — 6주 .dump와 다른 길" },
    { lead: "auto_vacuum = FULL", desc: "커밋 때 빈 페이지를 파일 끝으로 몰아 truncate — ptrmap 페이지(헤더 52번 필드)가 필요해진다" },
  ], { y: 1.85, rowH: 1.05 });
  card(p, s, { x: MAR, y: 5.2, w: 12.33, h: 0.85, fill: C.tint2, title: "오늘의 범위 밖 — allocateBtreePage의 nearby·eMode 인자(58장)가 이 모드의 힌트였다는 것까지만", ts: 14 });
  s.addNotes("개념 3줄만 — ptrmap은 fileformat2.html 별도 섹션. 12주 전에 파일 크기 이야기로 재등장.");
}

// ---------- S62 쓰기 경로 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기 경로 · btree.c", type: "T2", title: "쓰기 요약 — 삽입 · 균형 · 회수 3단계", n: 67, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["단계", "함수 (위치 전부 실측)", "하는 일"],
    colW: [2.2, 5.63, 4.5],
    rows: [
      ["삽입", "sqlite3BtreeInsert 9441 → insertCell 7363", "셀 조립 → 본체 확보 → 포인터 memmove"],
      ["균형·분할", "balance 9162 → balance_nonroot 8277 · balance_deeper 9081", "형제 재분배, 안 되면 분할 + divider 승진"],
      ["할당·회수", "allocateBtreePage 6546 · freePage2 6868", "프리리스트 출납 — 없으면 파일 확장"],
    ],
    fs: 12.5, rowH: 0.72,
  });
  band(p, s, "읽기(48장)와 같은 결론: 전부 \"커서가 있는 페이지\"를 중심으로 돈다", { y: 5.35 });
  card(p, s, { x: MAR, y: 6.0, w: 12.33, h: 0.72, fill: C.accentSoft, title: "test.db는 첫 칸만 밟았다 — INSERT 2행이면 balance 없이 끝 (실측: 페이지 2 = 0x0D 그대로)", ts: 13.5 });
  s.addNotes("3단계 요약표. 크로스체크: test.db 페이지 2는 여전히 리프 = 분할 0회.");
}

// ---------- D5 섹션: 실증 — hexdump로 끝까지 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 5, title: "실증 — hexdump로 끝까지", bridge: "읽기·쓰기 원리를 봤다", q: "우리가 만든 test.db를 바이트로 짚어보자", n: 68, total: T, weekLabel: WK });
}

// ---------- S63 시연 안내 (T6)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump", type: "T6", title: "시연 안내 — test.db를 바이트로 읽는다", n: 69, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.6, size: 12,
    lines: [
      "$ upstream/build/sqlite3 test.db \\",
      "    \"CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);",
      "     INSERT INTO t VALUES(1,'hello'),(2,'world');\"",
      "$ hexdump -C test.db | head -40      # 8,192 B = 4,096 × 2",
    ],
  });
  card(p, s, { x: MAR, y: 3.6, w: 6.0, h: 1.6, fill: C.tint, title: "주석 슬라이드 3장 준비", body: "64장 헤더 · 65장 페이지 1(schema 셀) · 66장 페이지 2(포인터+셀)\n시연 전 예고 · 시연 후 복습(➕ 성격)", ts: 14, bs: 11.5 });
  card(p, s, { x: 6.8, y: 3.6, w: 6.03, h: 1.6, fill: C.tint2, title: "큐시트 원칙", body: "1페이지짜리 테이블만 — 페이지가 나뉘는 사례는 55·56장 그림으로\n(테스트 DB는 1페이지 크기 유지)", ts: 14, bs: 11.5 });
  band(p, s, "보는 순서: 매직 → 페이지 1 셀 → 페이지 2 → hello까지 — 다음 슬라이드 3장의 순서 그대로", { y: 5.6 });
  s.addNotes("강의 전 test.db 재생성(스크립트 week10.sh). hexdump -C 사용. 오늘 덱의 모든 바이트는 이 파일 실측.");
}

// ---------- S64 시연 ① 헤더 (주석 슬라이드 1)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump 1/3", type: "T6", title: "시연 ① — 100바이트 헤더, 첫 두 줄+페이지1", n: 70, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.55, size: 12,
    header: "test.db 실측 hexdump (0x00 · 0x10 · 0x60 줄)",
    lines: [HX.l0, HX.l10, HX.l60],
    hl: [0],
  });
  const notes = [
    ["53 51 4c … 33 00", "매직 \"SQLite format 3\\0\" (16B)", OR.main],
    ["10 00", "페이지 크기 = 0x1000 = 4,096", OR.hi],
    ["00 40 20 20", "예약 0 · 비율 64·32·32", OR.mid],
    ["00 00 00 02 ×2", "변경 카운터 2 · DB 크기 2페이지", C.prim],
    ["00 2e 99 b1", "버전 번호 3,054,001 = 3.54.1", OR.deep],
    ["0d 00 00 00 01", "페이지 1 헤더: 리프 0x0D · 셀 1개", OR.main],
  ];
  notes.forEach((n, i) => {
    const x = MAR + (i % 3) * 4.17, y = 3.5 + Math.floor(i / 3) * 1.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.99, h: 0.85, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.12, y: y + 0.1, w: 1.62, h: 0.3, rectRadius: 0.03, fill: { color: n[2] } });
    s.addText(n[0], { x: x + 0.12, y: y + 0.1, w: 1.62, h: 0.3, align: "center", valign: "middle", fontFace: MONO, fontSize: 8.5, bold: true, color: n[2] === OR.hi || n[2] === OR.mid ? OR.tx : "FFFFFF", margin: 0 });
    s.addText(n[1], { x: x + 0.12, y: y + 0.44, w: 3.75, h: 0.36, fontFace: F, fontSize: 10.5, bold: true, color: C.text, margin: 0 });
  });
  s.addText("0x60 줄 뒤쪽 0f c3 = 셀 포인터[0] — 셀 본체는 0x0FC3 (다음 장)", { x: MAR, y: 5.72, w: 12.3, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "16바이트 매직 · 2바이트 페이지 크기 — 4장 표의 모든 값이 이 두 줄 안에 있다", { y: 6.15 });
  s.addNotes("주석 슬라이드 1/3. 0x64에 페이지1 헤더가 시작하는 것도 강조 (100바이트 뒤).");
}

// ---------- S65 시연 ② 페이지 1 (주석 슬라이드 2)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump 2/3", type: "T6", title: "시연 ② — 페이지 1: sqlite_schema 셀 한 개", n: 71, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 1.55, size: 12,
    header: "test.db 실측 hexdump (0x0FC0 · 0x0FD0 줄 — 페이지 1의 끝)",
    lines: [HX.fc0, HX.fd0],
    hl: [],
  });
  s.addText("셀 본체 (0x0FC3~0x0FFF = 61바이트):", { x: MAR, y: 3.32, w: 6.5, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  byteRow(s, { x: 0.72, y: 3.66, bytes: [{ b: "3B", c: OR.hi, t: OR.tx }, { b: "01", c: OR.main }, { b: "06", c: OR.deep }, { b: "17", c: C.prim }, { b: "0F", c: C.prim }, { b: "0F", c: C.prim }, { b: "01", c: C.prim }, { b: "67", c: C.prim }, { b: "74 61 …", c: OR.soft, t: OR.tx }, { b: "74", c: OR.soft, t: OR.tx }, { b: "74", c: OR.soft, t: OR.tx }, { b: "02", c: "FF5252" }, { b: "43 52 …", c: OR.soft, t: OR.tx }], cw: 0.92, ch: 0.5, size: 9.5 });
  chips(s, {
    x: MAR, y: 4.5, items: [
      { c: OR.hi, t: "3B = payload 59바이트" },
      { c: OR.main, t: "01 = rowid 1 (schema 행)" },
      { c: C.prim, t: "06·17·0F·0F·01·67 = 레코드 헤더 6바이트" },
      { c: OR.soft, t: "\"table\" · \"t\" · \"t\" — type·name·tbl_name" },
      { c: "FF5252", t: "02 = rootpage → 테이블 t는 페이지 2" },
      { c: OR.soft, t: "67=TEXT(45) → CREATE 문이 0x0FD3~0x0FFF까지" },
    ], cw: 3.99, perRow: 3,
  });
  s.addText("페이지 끝(0x0FFF)까지 꽉 찬다 — 셀이 페이지 뒤에서부터 자란 증거 (11장)", { x: MAR, y: 5.9, w: 12.3, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "sqlite_schema도 테이블 — 5열 레코드가 셀 안에 그대로 들어 있다 (33장 표와 동일 데이터)", { y: 6.3 });
  s.addNotes("주석 슬라이드 2/3. 0x0FC3 = 0x0FFF−61. 45바이트 CREATE 문이 ASCII 열에서 보인다.");
}

// ---------- S66 시연 ③ 페이지 2 (주석 슬라이드 3)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump 3/3", type: "T6", title: "시연 ③ — 페이지 2: 포인터 배열과 두 셀", n: 72, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.62, h: 2.2, size: 12,
    header: "test.db 실측 hexdump (0x1000 · 0x1FE0 · 0x1FF0 줄)",
    lines: [HX.p1000, HX.p1fe0, HX.p1ff0],
    hl: [1, 2],
  });
  const anno = [
    ["0x1000 줄", "0D 리프 · 00 02 셀 2개 · 0F EC 본체 시작 · 0F F6 0F EC = 포인터 배열", OR.main, "FFFFFF"],
    ["0x1FE0 줄 끝", "08 02 03 00 17 → world 셀 시작 (0x1FEC)", OR.mid, OR.tx],
    ["0x1FF0 줄", "17=TEXT(5) \"world\" · 08 01 03 00 17 → hello 셀 (0x1FF6)", OR.mid, OR.tx],
  ];
  anno.forEach((a, i) => {
    const y = 4.15 + i * 0.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 1.9, h: 0.58, rectRadius: 0.05, fill: { color: a[2] } });
    s.addText(a[0], { x: MAR, y, w: 1.9, h: 0.58, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: a[3], margin: 0 });
    s.addText(a[1], { x: 2.6, y, w: 10.2, h: 0.58, valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: C.text, margin: 0 });
  });
  band(p, s, "포인터 0F F6(hello) · 0F EC(world) — 두 화살표가 11장 그림의 실측 원본", { y: 6.3 });
  s.addNotes("주석 슬라이드 3/3. hello(0x1FF6)가 world(0x1FEC)보다 뒤 = 먼저 삽입 — 본체가 뒤에서 자람.");
}

// ---------- S67 시연 ④ 문자열까지
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump", type: "T6", title: "시연 ④ — hello 레코드, 바이트 10개 전부", n: 73, total: T, weekLabel: WK });
  s.addText("셀 @0x1FF6 (rowid 1) — 10바이트", { x: MAR, y: 1.66, w: 8, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: C.muted, margin: 0 });
  [["08", OR.hi, OR.tx, "payload 8"], ["01", OR.main, "FFFFFF", "rowid 1"], ["03", OR.deep, "FFFFFF", "hdr 3"], ["00", C.prim, "FFFFFF", "a=NULL"], ["17", C.prim, "FFFFFF", "b=TEXT5"], ["68", OR.soft, OR.tx, "h"], ["65", OR.soft, OR.tx, "e"], ["6C", OR.soft, OR.tx, "l"], ["6C", OR.soft, OR.tx, "l"], ["6F", OR.soft, OR.tx, "o"]].forEach((b, i) => {
    const x = 0.85 + i * 1.16;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.05, w: 1.04, h: 0.75, rectRadius: 0.05, fill: { color: b[1] }, shadow: shadow() });
    s.addText(b[0], { x, y: 2.05, w: 1.04, h: 0.75, align: "center", valign: "middle", fontFace: MONO, fontSize: 19, bold: true, color: b[2], margin: 0 });
    s.addText(b[3], { x: x - 0.1, y: 2.86, w: 1.24, h: 0.28, align: "center", fontFace: F, fontSize: 9.5, bold: true, color: C.accentText, margin: 0 });
  });
  const dec = [
    ["08", "payload 길이 8 = 헤더 3 + 값 5 (varint)"],
    ["01", "rowid = 1 — a INTEGER PRIMARY KEY의 값이 곧 이것"],
    ["03 00 17", "레코드 헤더: 길이 3 · a=NULL(0B) · b=TEXT(5B)"],
    ["68 65 6C 6C 6F", "'hello' — 68=h 65=e 6C=l 6C=l 6F=o"],
  ];
  dec.forEach((d, i) => {
    const y = 3.5 + i * 0.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 2.3, h: 0.58, rectRadius: 0.05, fill: { color: C.codeBg } });
    s.addText(d[0], { x: MAR, y, w: 2.3, h: 0.58, align: "center", valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: C.codeHl, margin: 0 });
    s.addText(d[1], { x: 3.05, y, w: 9.7, h: 0.58, valign: "middle", fontFace: F, fontSize: 13, color: C.text, margin: 0 });
  });
  band(p, s, "SELECT b FROM t WHERE a=1 의 답이 이 10바이트 — 3주 쿼리의 종착역을 드디어 바이트로 본다", { y: 6.32 });
  s.addNotes("아스키 코드 강의가 아니라 '문자열도 그냥 바이트'임을 확인 — b 컬럼 값 68 65 6C 6C 6F 실측.");
}

// ---------- S68 시연 ⑤ 대응 표
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump", type: "T6", title: "시연 ⑤ — 바이트 ↔ 구조 재확인", n: 74, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["바이트 (실측)", "구조 요소", "값"],
    colW: [2.9, 4.43, 5.0],
    rows: [
      ["3B", "payload 길이 varint (셀 헤더)", "59"],
      ["01", "rowid varint (셀 헤더)", "1"],
      ["06", "레코드 헤더 길이 varint", "6"],
      ["17 0F 0F", "serial type: TEXT(5)·TEXT(1)·TEXT(1)", "\"table\" · \"t\" · \"t\""],
      ["01", "serial type: INT8", "rootpage = 2"],
      ["67", "serial type: TEXT(45)", "CREATE TABLE t(…)"],
      ["08 01 03 00 17 …", "t의 셀 (페이지 2) — 같은 규칙", "payload 8 · rowid 1 · hello"],
    ],
    fs: 12, rowH: 0.5,
  });
  band(p, s, "위 6줄 = 페이지 1의 schema 셀 · 마지막 줄 = 페이지 2의 t 셀 — 다른 트리, 같은 규칙", { y: 5.85 });
  s.addNotes("두 셀을 한 표로 — '같은 코드 4종' 메시지의 바이트 버전. 70장 핵심 문장과 연결.");
}

// ---------- S69 회수
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · hexdump", type: "T6", title: "회수 — EXPLAIN의 Column이 이 바이트를 읽는다", n: 75, total: T, weekLabel: WK });
  const flow = [
    ["EXPLAIN", "SELECT b FROM t\nWHERE a=1", "C99A0A", "FFFFFF"],
    ["OP_SeekRowid", "TableMoveto →\n0x1FF6 셀 도착", "C99A0A", "FFFFFF"],
    ["OP_Column", "aRow = 03 00 17 hello\nserial type로 b 꺼냄", OR.main, "FFFFFF"],
  ];
  flow.forEach((f, i) => {
    const x = 0.5 + i * 4.25;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 3.8, h: 1.5, rectRadius: 0.08, fill: { color: f[2] }, shadow: shadow() });
    s.addText([
      { text: f[0], options: { fontFace: MONO, fontSize: 14, bold: true, color: f[3], breakLine: true } },
      { text: f[1], options: { fontFace: MONO, fontSize: 11, color: "FFF3E2" } },
    ], { x: x + 0.1, y: 1.85, w: 3.6, h: 1.5, align: "center", valign: "middle", margin: 0 });
    if (i < 2) arrow(p, s, x + 3.82, 2.6, x + 4.23, 2.6, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "7주의 약속 완결", desc: "OP_OpenRead p2=2(루트) → SeekRowid(a=1) → Column(b) — 세 opcode가 오늘 바이트에 도착" },
    { lead: "EQP도 마찬가지", desc: "지난주 SEARCH t USING INTEGER PRIMARY KEY = 38장 탐색 그림 — 이제 그 아래까지 보인다" },
    { lead: "다음 연결고리", desc: "\"누가 0x1FF6을 메모리로 가져오나\" — 11주 Pager (28장 경계선 너머)" },
  ], { y: 3.8, rowH: 0.92 });
  s.addNotes("회차 잇기: 3주(추적)→7주(opcode)→9주(EQP)→10주(바이트). 다음 파이프는 Pager.");
}

// ---------- S70 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 76, total: T, weekLabel: WK });
  const stmts = [
    ["파일 = 페이지 배열, 페이지 = 셀 배열", "셀 = varint + 레코드(serial type) — test.db 8,192바이트 전부 이 문장으로 해석된다"],
    ["테이블·인덱스 4종이 같은 뼈대, 같은 코드", "플래그 1바이트가 함수 포인터(xParseCell)를 고를 뿐 — 별도 엔진이 없다"],
    ["문서와 코드가 짝", "fileformat2.html ↔ btreeInt.h 주석 ↔ hexdump ↔ btree.c — 넷 중 하나만 봐도 나머지가 검증한다"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? C.accentSoft : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: OR.main, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장 — 매주 3문장이 15주의 요약 노트가 된다.");
}

// ---------- S71 다음 주 예고 + 읽어볼 것 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 예고 · 읽어볼 것", n: 77, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.75, w: 6.0, h: 3.4, fill: C.tint, title: "다음 주 ⑦ Pager — \"페이지를 누가 읽어다 주나\"", ts: 17, tY: 1.98 });
  [["28장의 경계선을 넘는다", "sqlite3PagerGet의 안쪽: 캐시·저널·WAL"],
   ["ACID의 A와 D가 사는 층", "크래시 시연 예고 — 두 터미널 준비"],
   ["오늘의 getAndInitPage가 입구", "btree.c가 문 두드리는 그 함수부터 시작"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.primDeep, breakLine: true } },
      { text: r[1], options: { fontSize: 12, color: C.muted, breakLine: i < 2 } },
    ], { x: MAR + 0.3, y: 2.62 + i * 0.82, w: 5.4, h: 0.82, fontFace: F, margin: 0 });
  });
  card(p, s, { x: 6.8, y: 1.75, w: 6.03, h: 3.4, fill: C.tint2, title: "읽어볼 것 (발죽 헤더로 찾아가기)", ts: 17, tY: 1.98 });
  [["fileformat2.html", "헤더·셀·레코드 표 — 오늘 3~16장과 나란히"],
   ["btreeInt.h 1~140행 주석", "교재라 부른 그 주석 — 한 번 정독"],
   ["btree.c : moveToRoot 5586", "32장 발죽을 소스에서 다시 만나기"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13.5, color: C.primDeep, breakLine: true } },
      { text: r[1], options: { fontSize: 12, color: C.muted, breakLine: i < 2 } },
    ], { x: 7.1, y: 2.62 + i * 0.82, w: 5.5, h: 0.82, fontFace: F, margin: 0 });
  });
  card(p, s, { x: MAR, y: 5.45, w: 12.33, h: 0.95, fill: C.accentSoft, title: "예습(선택): INSERT에 큰 TEXT를 넣어 페이지가 늘어나는 것 관찰 — 3페이지째가 오버플로·분할의 첫 경험", ts: 14 });
  s.addNotes("계획표의 '다음 주 예고'(71행)와 '읽어볼 것'(72행) 두 장을 한 장으로 합침(72장 구성 조정). 예습은 선택.");
}

// ---------- S72 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "바이트까지 내려왔다 — 남은 질문", n: 78, total: T, weekLabel: WK });
  s.addText("질의: 오늘 가장 선명해진 바이트는?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 53 51 4c … — 매직 문자열이 파일의 신분증\n· 0D — 1바이트로 리프·테이블 판정\n· 00 — INTEGER PRIMARY KEY의 NULL (rowid 별칭)\n· 0F F6 — 포인터 배열이 셀을 가리키는 순간", { x: MAR, y: 2.6, w: 10.5, h: 1.8, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: Pager · 저널 · WAL", { x: MAR, y: 4.55, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("\"페이지를 누가 읽어다 주나\" — 28장 경계선의 반대편으로", { x: MAR, y: 4.98, w: 9, h: 0.35, fontFace: F, fontSize: 13, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.55, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.72, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 헤더 0x60 = 00 2e 99 b1", { x: 8.1, y: 6.18, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("10 / 15주", { x: 8.1, y: 6.52, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("투표로 '가장 선명해진 바이트' 수집 — 다음 주 도입 재료. 헤더 버전 바이트로 마감.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week10_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 72 slides"));
