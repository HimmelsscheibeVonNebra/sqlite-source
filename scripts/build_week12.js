// week12 deck — SQLite 소스 분석 강의 12주차 (72장)
// 12주 — OS 인터페이스와 VFS (계층 ⑧) — P3 완주
// 발췌: SQLite 3.54.1 src/sqlite.h.in(:854·:1513) · src/os.c · src/os_unix.c · ext/misc/vfstrace.c
// 앵커 grep 확인 완료 (unixRead:3512 unixSync:3911 unixOpen:6526 unixLock:1866 unixInodeInfo:1323
//   UNIXVFS:8473 robust_open:834 MAX_PATHNAME:180 vfstraceRead:390 vfstrace_register:1138)
// 시연 실측: 기본 빌드 쉘의 -vfstrace (shell.c.in:313 INCLUDE · :14517 register)
//   SELECT 로그 32행 · COMMIT xSync 3회(저널 FULL×2 + DB FULL×1) · xDeviceCharacteristics 0x9000
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "12주 — OS 인터페이스와 VFS";

const lib = makeLib(p, { week: 12, foot: "SQLite 소스 분석 · 12주 — VFS", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh, bu = lib.bu;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;
const VFSC = lib.LAYERS[7][3];   // ⑧ OS Interface 레이어색
const PGC = lib.LAYERS[6][3];    // ⑦ Pager

// 실측 시연 로그 (/tmp — 이 파일 그대로, 3.54.1 기본 빌드 쉘)
const LOG = {
  open3: [
    ["trace.enabled_for(\"unix\")", 1],
    ["trace.xFullPathname(\"w12.db\") -> SQLITE_OK, out=\"/tmp/w12.db\"", 0],
    ["trace.xOpen(w12.db,flags=0x106) -> SQLITE_OK, outFlags=0x106", 1],
    ["trace.xDeviceCharacteristics(w12.db) -> 0x00009000", 0],
    ["trace.xFileControl(w12.db,MMAP_SIZE,0) -> SQLITE_OK, 0", 2],
    ["trace.xRead(w12.db,n=100,ofst=0) -> SQLITE_OK", 1],
    ["trace.xLock(w12.db,SHARED) -> SQLITE_OK", 0]
  ],
  reads: [
    ["trace.xRead(w12.db,n=4096,ofst=0) -> SQLITE_OK", 1],
    ["trace.xRead(w12.db,n=16,ofst=24) -> SQLITE_OK", 1],
    ["trace.xRead(w12.db,n=4096,ofst=4096) -> SQLITE_OK", 1],
    ["hello", 2],
    ["(SELECT 1행 — 로그 총 32행 실측)", 2]
  ],
  sync: [
    ["$ grep xSync /tmp/w12c.log", 0],
    ["trace.xSync(w12c.db-journal,FULL) -> 0", 1],
    ["trace.xSync(w12c.db-journal,FULL) -> 0", 1],
    ["trace.xSync(w12c.db,FULL) -> 0", 1],
    ["$ grep -c xSync /tmp/w12c.log", 0],
    ["3", 1]
  ]
};

// 미니 gdb 스택 카드 (3주 btCard와 같은 모양): rows=[[text,sub,color,hot]]
function btCard(s, x, y, w, h, title, rows, fs) {
  fs = fs || 10.5;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
  s.addText(title, { x: x + 0.16, y: y + 0.09, w: w - 0.32, h: 0.3, fontSize: 10.5, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x + 0.16, y: y + 0.42, w: w - 0.32, h: 0, line: { color: "22344B", width: 0.75 } });
  rows.forEach(function (r, i) {
    const ry = y + 0.52 + i * 0.34;
    s.addText(r[0], { x: x + 0.18, y: ry, w: w * 0.56, h: 0.3, fontSize: fs, fontFace: MONO, color: r[3] ? C.codeHl : C.codeTx, bold: !!r[3], margin: 0 });
    s.addText(r[1], { x: x + 0.18 + w * 0.54, y: ry, w: w * 0.44 - 0.2, h: 0.3, align: "right", fontSize: fs - 1, fontFace: MONO, color: r[2] || C.codeMut, margin: 0 });
  });
}

// T5 추적 표준 레이아웃(높이 지정판) — deck-lib trace와 같은 모양
function trace2(s, o) {
  const sx = M, sw = 3.0, cw = o.codeW || (W - 2 * M - sw - 0.4), hh = o.h || 4.45;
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
  codeCard(s, { x: sx + sw + 0.4, y: 1.5, w: cw, h: hh, file: o.file, lines: o.lines, caption: o.caption, fs: o.fs || 13 });
  if (o.step) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText("단계 " + o.step, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  }
}

// 영어 주석 인용 카드 (원문 그대로) — lines [[text,mode]] fs 기본 12
function quoteCard(s, o) {
  const x = o.x, y = o.y, w = o.w, h = o.h, fs = o.fs || 12;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.06, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
  s.addText("SQLite " + lib.D.version + " — " + o.file + " (주석 원문)", { x: x + 0.22, y: y + 0.14, w: w - 0.44, h: 0.3, fontSize: 11, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x + 0.22, y: y + 0.5, w: w - 0.44, h: 0, line: { color: "22344B", width: 0.75 } });
  const items = o.lines.map(function (L) {
    return { text: L[0], options: { breakLine: true, color: L[1] === 1 ? C.codeHl : (L[1] === 2 ? C.codeMut : C.codeTx) } };
  });
  s.addText(items, { x: x + 0.22, y: y + 0.6, w: w - 0.4, h: h - 0.75, fontSize: fs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.12, margin: 0 });
}

// 필드 그리드 행 (8·9장) — cells [[name,label,hot]]
function fieldCol(s, x, y, w, header, cells, hotIdx) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.42, rectRadius: 0.05, fill: { color: VFSC, transparency: 82 }, line: { color: VFSC, width: 0.9 } });
  s.addText(header, { x: x + 0.14, y: y, w: w - 0.28, h: 0.42, fontSize: 12.5, bold: true, fontFace: KR, color: VFSC, valign: "middle", margin: 0 });
  cells.forEach(function (c, i) {
    const cy = y + 0.52 + i * 0.62;
    const hot = hotIdx && hotIdx.indexOf(i) >= 0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: cy, w: w, h: 0.54, rectRadius: 0.04, fill: { color: hot ? C.accSoft : (i % 2 ? C.tint2 : C.tint) }, line: { color: hot ? C.acc : C.lineC, width: hot ? 1 : 0.6 } });
    s.addText(c[0], { x: x + 0.14, y: cy + 0.04, w: w - 0.28, h: 0.26, fontSize: 12.5, bold: true, fontFace: MONO, color: hot ? "7A4A05" : C.txt, margin: 0 });
    s.addText(c[1], { x: x + 0.14, y: cy + 0.3, w: w - 0.28, h: 0.22, fontSize: 10.5, fontFace: KR, color: hot ? "7A4A05" : C.mut, margin: 0 });
  });
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 제목 (다크)
  const s = newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스", { x: M, y: 1.66, w: 8, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("OS 인터페이스와\nVFS", { x: M, y: 2.08, w: 9.2, h: 1.95, fontSize: 48, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("12주 — 어디서나 돌아가는 비결 · 계층 ⑧ · P3 완주(바닥 도달)", { x: M, y: 4.12, w: 9.4, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/os.c · src/os_unix.c · ext/misc/vfstrace.c · src/sqlite3.h(구조체 2개)    |    시연: vfstrace — 변경 4호", { x: M, y: 5.70, w: 11.9, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("12", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("12주차 — 계층 ⑧. P3(9~12주) 마지막. 3주 스택의 맨 아래 unixRead가 사는 층. 함수 포인터 테이블 2개가 오늘의 주인공.");
})();

(function () { // 2. 그림 A — P3 완주
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘 12주, P3 완주", type: "T1 로드맵" });
  diagramA(s, 12);
  noteChip(s, M, 6.42, 9.6, "P3 마지막 계층 — 바닥에 닿는다. 다음 13주부터는 계층 '옆'의 확장(가상 테이블·FTS5·JSON).");
  s.addNotes("9주부터 아래에서 위로 올라왔다는 점 재확인. 12주 상자 강조 — P3(9~12주) 네 칸이 오늘로 완성.");
})();

(function () { // 3. 그림 B — ⑧ 강조
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "계층 ⑧ OS Interface — 3주 스택의 바닥", type: "T1 로드맵" });
  diagramB(s, [7], "⑧ os.c os_unix.c os_win.c — 위(⑦ Pager)는 페이지 번호로, 아래(파일)는 read/pread·fsync·fcntl로 대화.");
  s.addNotes("3주 gdb 스택의 맨 아래 프레임(unixRead)이 이 계층. ⑧을 여는 순간 더 내려갈 코드가 없다 — 밑은 커널.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 오늘 그 한 줄을 연다", type: "T1 로드맵" });
  codeCard(s, {
    x: M, y: 1.5, w: 8.5, h: 1.8, file: "src/os.c : sqlite3OsRead() (11주 15장 발췌)", fs: 12.5,
    lines: [
      ["int sqlite3OsRead(sqlite3_file *id, void *pBuf, int amt, i64 offset){", 0],
      ["  DO_OS_MALLOC_TEST(id);", 2],
      ["  return id->pMethods->xRead(id, pBuf, amt, offset);", 1],
      ["}", 0]
    ],
    caption: "11주는 여기서 멈췄다 — pMethods->xRead의 정체가 오늘 수업 전체."
  });
  card(s, 9.4, 1.5, 3.33, 1.8, C.tint, C.lineC);
  s.addText("11주가 남긴 질문", { x: 9.62, y: 1.62, w: 3.0, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("pMethods는 무엇이며\nxRead는 결국 어디로\n가는가?", { x: 9.62, y: 1.96, w: 3.0, h: 1.2, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  bullets(s, [
    "10주: 페이지가 파일의 어느 바이트인지 배웠다 — 오늘 그 바이트를 실제로 읽는 층",
    "11주: Pager의 마지막 한 줄이 ⑧에 위임했다 — sqlite3OsRead → xRead → unixRead",
    "오늘의 목표 3가지: 테이블 2개의 구조 읽기 / os_unix.c 핵심 함수 추적 / vfstrace로 실증"
  ], M, 3.85, 12.1, 2.2, { fs: 14.5, gap: 9 });
  weekTrack(s, 12, "12주차 — P3 아래에서 위로(9~12주) 완주, 계층 ⑧ VFS");
  s.addNotes("지난 2주가 이 덱의 입구. 11주 15장 코드를 그대로 다시 보여주고 '이 한 줄을 오늘 연다' 선언. 3주 로드맵의 마지막 미지의 층.");
})();

// ============================================================ 개념 (5~10)
(function () { // 5. 문제 — OS마다 파일 I/O가 다르다
  const s = newSlide();
  chrome(s, { kicker: "개념", title: "문제 — OS마다 파일 I/O가 다르다", type: "T2 개념" });
  const os = [
    ["POSIX (Linux·macOS)", "src/os_unix.c", [
      ["pread(2)     — positioned read", 0],
      ["fcntl(2)     — byte-range lock", 0],
      ["fsync(2)     — flush to disk", 0],
      ["unlink(2)    — delete", 0]
    ]],
    ["Win32 (Windows)", "src/os_win.c", [
      ["ReadFile()        — HANDLE 기반", 0],
      ["LockFileEx()      — lock region", 0],
      ["FlushFileBuffers()", 0],
      ["DeleteFileW()     — UTF-16 경로", 0]
    ]]
  ];
  os.forEach(function (o, i) {
    const x = M + i * 6.2, w = 5.93;
    card(s, x, 1.6, w, 2.95, i === 0 ? C.tint : C.tint2, C.lineC);
    s.addText(o[0], { x: x + 0.24, y: 1.76, w: w - 0.5, h: 0.34, fontSize: 15, bold: true, fontFace: KR, color: i === 0 ? VFSC : C.pri, margin: 0 });
    s.addText(o[1], { x: x + 0.24, y: 2.12, w: w - 0.5, h: 0.28, fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(o[2].map(function (L) { return { text: L[0], options: { breakLine: true, color: C.txt } }; }),
      { x: x + 0.24, y: 2.52, w: w - 0.5, h: 1.9, fontSize: 13, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.3, margin: 0 });
  });
  bullets(s, [
    "같은 '읽기' 하나에 시스템콜 이름·인자·에러 코드가 전부 다르다 — 심지어 락 단위도 다르다",
    "이 차이를 #ifdef로 코어 22만 줄(src/ 실측)에 뿌리면? 모든 파일이 두 배로 비만해지고 테스트 불가",
    "해법: OS별 코드를 코어에서 완전히 떼어내고, 코어는 '인터페이스'만 본다 — 다음 장"
  ], M, 4.9, 12.1, 1.9, { fs: 14.5, gap: 9 });
  s.addNotes("문제 정의 장. 10주와 11주가 '파일'과 '페이지'를 다뤘다면 12주는 그 밑의 시스템콜. #ifdef 대신 무엇을 넣을지 유도.");
})();

(function () { // 6. 해법 — 함수 포인터 테이블
  const s = newSlide();
  chrome(s, { kicker: "개념", title: "해법 — 인터페이스를 데이터로: 함수 포인터 테이블", type: "T2 개념" });
  // 좌측 미니 다이어그램: ⑦ → 테이블 → 구현 3종
  card(s, M, 1.7, 5.6, 1.0, C.tint, C.lineC);
  s.addText("⑦ Pager — sqlite3OsRead(id, ...)", { x: M + 0.2, y: 1.7, w: 5.2, h: 1.0, fontSize: 14, bold: true, fontFace: MONO, color: PGC, valign: "middle", margin: 0 });
  arrowD(s, M + 2.8, 2.74, 0.5);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 0.7, y: 3.3, w: 4.2, h: 1.0, rectRadius: 0.05, fill: { color: C.ink } });
  s.addText("id->pMethods->xRead —\n함수 포인터 테이블", { x: M + 0.7, y: 3.3, w: 4.2, h: 1.0, align: "center", valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  arrowD(s, M + 2.8, 4.34, 0.5);
  const impls = [["unixRead", "os_unix.c"], ["winRead", "os_win.c"], ["memdbRead", "memdb.c"]];
  impls.forEach(function (im, i) {
    const x = M + i * 1.98;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 4.9, w: 1.78, h: 0.8, rectRadius: 0.05, fill: { color: VFSC, transparency: 84 }, line: { color: VFSC, width: 0.9 } });
    s.addText(im[0], { x: x, y: 4.98, w: 1.78, h: 0.3, align: "center", fontSize: 12, bold: true, fontFace: MONO, color: VFSC, margin: 0 });
    s.addText(im[1], { x: x, y: 5.3, w: 1.78, h: 0.26, align: "center", fontSize: 10, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("같은 호출 — 테이블이 어느 구현을 가리키느냐에 따라 대상이 달라진다", { x: M, y: 5.9, w: 5.6, h: 0.55, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  bullets(s, [
    "인터페이스를 데이터(구조체)로 만들면 — 컴파일 시간 결정이 아니라 '등록 시점' 결정이 된다",
    "코어(src/)에는 시스템콜이 한 줄도 없다 — 전부 os_unix.c·os_win.c 안에 갇혀 있다",
    "이 원형은 강의 전체에서 되풀이된다: 8주 함수 등록 → 오늘 VFS → 13주 sqlite3_module → 15주 일반화",
    "\"테이블을 갈아끼우면 코드를 건드리지 않고 동작이 바뀐다\" — 오늘의 핵심 문장"
  ], 6.55, 1.8, 6.18, 4.6, { fs: 14, gap: 10 });
  s.addNotes("13주 예고의 뿌리. '같은 아이디어가 아래쪽(오늘)과 중간(13주)에 각각'이라는 프레임을 여기서 심는다.");
})();

(function () { // 7. 2단 테이블 대형 그림 (T4)
  const s = newSlide();
  chrome(s, { kicker: "구조", title: "함수 포인터 테이블 2단 — vfs와 io_methods", type: "T4 구조" });
  const bx = M, bw = 8.9;
  // ① sqlite3_vfs
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: 1.42, w: bw, h: 1.85, rectRadius: 0.06, fill: { color: VFSC, transparency: 88 }, line: { color: VFSC, width: 1.4 } });
  s.addText("① sqlite3_vfs — 시스템 차원 (파일을 아직 열기 전: 경로·존재·삭제)", { x: bx + 0.2, y: 1.5, w: bw - 0.4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: VFSC, margin: 0 });
  const vfsRow1 = ["xOpen", "xDelete", "xAccess", "xFullPathname", "xRandomness", "xSleep", "xCurrentTime"];
  const vfsRow2 = ["xDlOpen", "xDlError", "xDlSym", "xDlClose", "xGetLastError", "+v2·v3 5개"];
  vfsRow1.forEach(function (m, i) {
    const cw2 = (bw - 0.5 - 6 * 0.12) / 7, x = bx + 0.25 + i * (cw2 + 0.12);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.92, w: cw2, h: 0.42, rectRadius: 0.04, fill: { color: i === 0 ? C.accSoft : C.tint2 }, line: { color: i === 0 ? C.acc : C.lineC, width: i === 0 ? 1.1 : 0.6 } });
    s.addText(m, { x: x, y: 1.92, w: cw2, h: 0.42, align: "center", valign: "middle", fontSize: 9.5, bold: i === 0, fontFace: MONO, color: i === 0 ? "7A4A05" : C.txt, margin: 0 });
  });
  vfsRow2.forEach(function (m, i) {
    const cw2 = (bw - 0.5 - 5 * 0.12) / 6, x = bx + 0.25 + i * (cw2 + 0.12);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 2.46, w: cw2, h: 0.42, rectRadius: 0.04, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.6 } });
    s.addText(m, { x: x, y: 2.46, w: cw2, h: 0.42, align: "center", valign: "middle", fontSize: 9.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  s.addText("메서드 16 + 관리 필드 6 (szOsFile·mxPathname·zName ...) — 실측 8장", { x: bx + 0.2, y: 2.95, w: bw - 0.4, h: 0.28, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  // xOpen 화살표
  arrowD(s, bx + 1.2, 3.3, 0.62);
  s.addText("xOpen() — 파일을 열고 ②를 배정한다", { x: bx + 1.45, y: 3.36, w: 5.5, h: 0.3, fontSize: 12, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  // sqlite3_file
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx + 1.2, y: 3.96, w: 6.5, h: 0.78, rectRadius: 0.05, fill: { color: C.tint }, line: { color: C.pri, width: 1.2 } });
  s.addText("sqlite3_file — 공개 필드는 단 하나", { x: bx + 1.42, y: 4.02, w: 6.1, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("const sqlite3_io_methods *pMethods;", { x: bx + 1.42, y: 4.32, w: 6.1, h: 0.3, fontSize: 12.5, fontFace: MONO, color: C.txt, margin: 0 });
  arrowD(s, bx + 1.2, 4.78, 0.5);
  // ② sqlite3_io_methods
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: 5.32, w: bw, h: 1.62, rectRadius: 0.06, fill: { color: VFSC, transparency: 90 }, line: { color: VFSC, width: 1.4 } });
  s.addText("② sqlite3_io_methods — 열린 파일 차원 (읽기·쓰기·sync·락·shm)", { x: bx + 0.2, y: 5.4, w: bw - 0.4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: VFSC, margin: 0 });
  const ioRow1 = ["xRead", "xWrite", "xTruncate", "xSync", "xFileSize", "xLock", "xUnlock", "xClose"];
  const ioRow2 = ["xCheckReservedLock", "xFileControl", "xSectorSize", "xDeviceChars", "+v2 shm 4개", "+v3 fetch 2개"];
  ioRow1.forEach(function (m, i) {
    const cw2 = (bw - 0.5 - 7 * 0.12) / 8, x = bx + 0.25 + i * (cw2 + 0.12);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 5.8, w: cw2, h: 0.42, rectRadius: 0.04, fill: { color: i === 0 ? C.accSoft : C.tint2 }, line: { color: i === 0 ? C.acc : C.lineC, width: i === 0 ? 1.1 : 0.6 } });
    s.addText(m, { x: x, y: 5.8, w: cw2, h: 0.42, align: "center", valign: "middle", fontSize: 9.5, bold: i === 0, fontFace: MONO, color: i === 0 ? "7A4A05" : C.txt, margin: 0 });
  });
  // xCheckReservedLock(18자)이 한 줄에 들어가도록 칩 폭 개별 배분 (합계 7.8 = bw-0.5-갭 0.6)
  const ioW2 = [1.5, 1.26, 1.26, 1.26, 1.26, 1.26];
  let ox = bx + 0.25;
  ioRow2.forEach(function (m, i) {
    const cw2 = ioW2[i];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: ox, y: 6.32, w: cw2, h: 0.42, rectRadius: 0.04, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.6 } });
    s.addText(m, { x: ox, y: 6.32, w: cw2, h: 0.42, align: "center", valign: "middle", fontSize: 9.5, fontFace: MONO, color: C.mut, margin: 0 });
    ox += cw2 + 0.12;
  });
  // 우측: 13주 예고 패널
  card(s, 9.75, 1.42, 2.98, 3.4, C.tint2, C.lineC);
  s.addText("시리즈 판 1/3", { x: 9.95, y: 1.58, w: 2.6, h: 0.3, fontSize: 12, bold: true, fontFace: KR, color: C.acc, margin: 0 });
  s.addText("이 그림은 3판짜리\n시리즈의 첫 판", { x: 9.95, y: 1.92, w: 2.6, h: 0.7, fontSize: 13, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  s.addText("1판(오늘) — VFS\n아래쪽 플러그인\n\n2판(13주)\nsqlite3_module\n중간 계층 플러그인\n\n3판(15주)\n확장점 3종 완성", { x: 9.95, y: 2.72, w: 2.6, h: 2.0, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  card(s, 9.75, 5.0, 2.98, 1.94, C.accSoft, C.acc);
  s.addText("왜 2단인가", { x: 9.95, y: 5.12, w: 2.6, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("vfs는 '한 시스템에 1개'\nio_methods는 '열린 파일마다 1개'\n— 열고 나면 vfs를 다시 안 본다", { x: 9.95, y: 5.44, w: 2.62, h: 1.4, fontSize: 11.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("오늘의 대형 그림 1/3판. ①은 열기 전(경로 세계), ②는 연 후(파일 서술자 세계). xOpen이 ①과 ②를 잇는 유일한 다리.");
})();

(function () { // 8. sqlite3_vfs 전체 필드
  const s = newSlide();
  chrome(s, { kicker: "구조", title: "sqlite3_vfs 전체 필드 — 관리 6 + 메서드 16", type: "T3 발췌" });
  const cw3 = (W - 2 * M - 0.4) / 3;
  fieldCol(s, M, 1.42, cw3, "관리 필드 6", [
    ["iVersion", "구조체 버전 (현재 3)"],
    ["szOsFile", "하위 파일 객체의 크기"],
    ["mxPathname", "경로 최대 길이"],
    ["pNext", "등록 리스트 다음 링크"],
    ["zName", "이름 — \"unix\" 등"],
    ["pAppData", "구현 전용 데이터"]
  ], [1, 2]);
  fieldCol(s, M + cw3 + 0.2, 1.42, cw3, "메서드 v1 ① (6)", [
    ["xOpen", "파일 열기 — ② 배정"],
    ["xDelete", "파일 삭제"],
    ["xAccess", "존재·권한 검사"],
    ["xFullPathname", "상대 → 절대 경로"],
    ["xDlOpen", "공유 라이브러리 열기"],
    ["xDlError", "로드 오류 문자열"]
  ]);
  fieldCol(s, M + 2 * (cw3 + 0.2), 1.42, cw3, "메서드 v1 ② (6)", [
    ["xDlSym", "심볼 검색"],
    ["xDlClose", "라이브러리 닫기"],
    ["xRandomness", "난수 바이트 채우기"],
    ["xSleep", "마이크로초 대기"],
    ["xCurrentTime", "줄리안 데이 (double)"],
    ["xGetLastError", "마지막 OS 오류"]
  ]);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 5.7, w: W - 2 * M, h: 0.52, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.6 } });
  s.addText("v2: xCurrentTimeInt64      v3: xSetSystemCall · xGetSystemCall · xNextSystemCall      (메서드 합계 16 = 12 + 1 + 3)", { x: M + 0.2, y: 5.7, w: W - 2 * M - 0.4, h: 0.52, fontSize: 12, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  noteChip(s, M, 6.34, W - 2 * M, "szOsFile·mxPathname이 먼저인 이유 — 파일 객체 버퍼·경로 버퍼를 '코어가' 할당한다: malloc(szOsFile), zOut[mxPathname+1]. zName은 vfs_find의 검색 키.");
  s.addNotes("발췌 원문: src/sqlite.h.in:1513. 16 메서드 실측(awk grep). xDl* 4개는 확장 로딩용 — 쉘 .load. xRandomness가 여기 있는 건 8주 PRNG 시드 회수 포인트.");
})();

(function () { // 9. sqlite3_io_methods 전체 필드
  const s = newSlide();
  chrome(s, { kicker: "구조", title: "sqlite3_io_methods 전체 필드 — 메서드 18", type: "T3 발췌" });
  const cw3 = (W - 2 * M - 0.4) / 3;
  fieldCol(s, M, 1.42, cw3, "핵심 I/O 6 (v1)", [
    ["xClose", "닫기 — pMethods=0"],
    ["xRead", "읽기 (amt, ofst)"],
    ["xWrite", "쓰기 (amt, ofst)"],
    ["xTruncate", "크기 자르기"],
    ["xSync", "fsync — 커밋 비용"],
    ["xFileSize", "현재 크기"]
  ], [1, 2, 4]);
  fieldCol(s, M + cw3 + 0.2, 1.42, cw3, "락·정보 6 (v1)", [
    ["xLock / xUnlock", "락 단계 설정·해제"],
    ["xCheckReservedLock", "남의 예약 락 검사"],
    ["xFileControl", "잡담 통로 (FCNTL)"],
    ["xSectorSize", "섹터 크기 (35장)"],
    ["xDeviceCharacteristics", "IOCAP 비트 (38장)"],
    ["", ""]
  ]);
  fieldCol(s, M + 2 * (cw3 + 0.2), 1.42, cw3, "확장 6 (v2·v3)", [
    ["xShmMap", "WAL 공유메모리 매핑"],
    ["xShmLock", "WAL 슬롯 락"],
    ["xShmBarrier / xUnmap", "동기화 장벽 · 해제"],
    ["xFetch", "mmap 포인터 (v3)"],
    ["xUnfetch", "매핑 참조 해제"],
    ["", ""]
  ]);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 5.7, w: W - 2 * M, h: 0.52, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.6 } });
  s.addText("실측 — 메서드 18개 = v1 12 + v2 4 + v3 2 (src/sqlite.h.in:854, grep 계수)", { x: M + 0.2, y: 5.7, w: W - 2 * M - 0.4, h: 0.52, fontSize: 12.5, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
  noteChip(s, M, 6.34, W - 2 * M, "Pager가 '매일' 부르는 것은 xRead·xWrite·xSync 셋뿐 — v2는 WAL 모드에서, v3는 mmap에서만 필요해진다 (10장).");
  s.addNotes("발췌 원본: src/sqlite.h.in:854. 18개 카운트가 이 덱의 실측 숫자(버전 노트 55장과 일치). v2가 WAL(11주)과 짝이고 v3가 mmap과 짝이라는 대응 강조.");
})();

(function () { // 10. iVersion 후방 호환
  const s = newSlide();
  chrome(s, { kicker: "구조", title: "iVersion — 테이블 끝에만 붙인다 (후방 호환)", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 4.15, file: "src/sqlite.h.in : struct sqlite3_io_methods (꼬리)", fs: 12,
    lines: [
      ["  int (*xClose)(sqlite3_file*);", 0],
      ["  ...   /* xRead ... xDeviceCharacteristics */", 2],
      ["  /* Methods above are valid for version 1 */", 1],
      ["  int (*xShmMap)(sqlite3_file*, int iPg, int pgsz, int, void volatile**);", 0],
      ["  ...   /* xShmLock · xShmBarrier · xShmUnmap */", 2],
      ["  /* Methods above are valid for version 2 */", 1],
      ["  int (*xFetch)(sqlite3_file*, sqlite3_int64 iOfst, int iAmt, void **pp);", 0],
      ["  int (*xUnfetch)(sqlite3_file*, sqlite3_int64 iOfst, void *p);", 0],
      ["  /* Methods above are valid for version 3 */", 1],
      ["  /* Additional methods may be added in future releases */", 2]
    ],
    caption: "버전 마커 주석이 구조체 안에 산다 — 문서이자 계약."
  });
  bullets(s, [
    "코어는 iVersion 값을 보고 '그 버전까지의' 포인터만 읽는다 — 넘치는 필드는 건드리지 않는다",
    "그래서 iVersion=1인 옛 VFS 구현(임베디드 등)도 오늘날 코어에 그대로 등록된다",
    "규칙은 단 하나: 새 메서드는 반드시 '끝에' 추가 — 중간 삽입은 메모리 레이아웃을 깨뜨린다",
    "C 생태계의 진화 패턴 표본 — ABI를 유지하며 인터페이스가 자란다"
  ], 8.75, 1.7, 3.98, 4.4, { fs: 13, gap: 9 });
  noteChip(s, M, 6.0, W - 2 * M, "같은 규칙이 sqlite3_vfs에도: v2 마커 = xCurrentTimeInt64 뒤, v3 마커 = xNextSystemCall 뒤 (1513행 구조체에 동일 문구).");
  s.addNotes("구조체 두 개의 버전 마커 주석이 원문 그대로. 13주 sqlite3_module도 iVersion 확장 — 같은 패턴 3연속이라는 점 예고.");
})();

// ============================================================ os.c T5 (11~14)
(function () { // 11. sqlite3OsRead 본체
  const s = newSlide();
  chrome(s, { kicker: "추적 — os.c", title: "sqlite3OsRead — 이중 포인터 한 줄의 정체", type: "T5 추적" });
  trace(s, {
    stack: [
      ["readDbPage()", "pager.c — 11주"],
      ["sqlite3OsRead()", "os.c", "cur"],
      ["id->pMethods->xRead()", "→ ⑧ os_unix.c"],
      ["unixRead()", "os_unix.c : 3512"]
    ],
    file: "src/os.c : sqlite3OsRead()",
    fs: 12.5,
    lines: [
      ["int sqlite3OsRead(sqlite3_file *id, void *pBuf, int amt, i64 offset){", 0],
      ["  DO_OS_MALLOC_TEST(id);", 2],
      ["  return id->pMethods->xRead(id, pBuf, amt, offset);", 1],
      ["}", 0],
      ["", 2],
      ["/* id : 파일 객체 — 자기 메서드 테이블(pMethods)을", 2],
      ["   들고 다닌다. xRead가 어느 함수인지는", 2],
      ["   등록된 VFS가 결정한다 (7장 그림 ②) */", 2]
    ],
    caption: "⑦의 마지막 줄 = ⑧의 첫 관문. 코드는 1줄, 의미는 2단 테이블 전체."
  });
  noteChip(s, M, 6.05, 8.9, "DO_OS_MALLOC_TEST — 테스트 빌드에서 OOM(메모리 부족)을 여기서 흉내 내는 칩 (14주 회수).");
  s.addNotes("11주 15장과 같은 코드, 다른 시점 — 이제 pMethods가 뭔지 안다. 'id가 자기 테이블을 들고 다닌다'가 오늘의 첫 실습 문장.");
})();

(function () { // 12. 래퍼 가족
  const s = newSlide();
  chrome(s, { kicker: "추적 — os.c", title: "래퍼 가족 — ⑧ 계층의 위쪽 절반은 전부 이 패턴", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.5, w: W - 2 * M, h: 4.0, file: "src/os.c : sqlite3OsWrite() · sqlite3OsLock() · sqlite3OsSync()", fs: 12.5,
    lines: [
      ["int sqlite3OsWrite(sqlite3_file *id, const void *pBuf, int amt, i64 offset){", 0],
      ["  DO_OS_MALLOC_TEST(id);", 2],
      ["  return id->pMethods->xWrite(id, pBuf, amt, offset);", 1],
      ["}", 0],
      ["int sqlite3OsLock(sqlite3_file *id, int lockType){", 0],
      ["  DO_OS_MALLOC_TEST(id);", 2],
      ["  assert( lockType>=SQLITE_LOCK_SHARED && lockType<=SQLITE_LOCK_EXCLUSIVE );", 2],
      ["  return id->pMethods->xLock(id, lockType);", 1],
      ["}", 0],
      ["int sqlite3OsSync(sqlite3_file *id, int flags){", 0],
      ["  DO_OS_MALLOC_TEST(id);", 2],
      ["  return flags ? id->pMethods->xSync(id, flags) : SQLITE_OK;", 1],
      ["}", 0]
    ],
    caption: "세 함수 전부 원문 — 12~13행 코드가 io_methods 표의 대응 열 그대로."
  });
  bullets(s, [
    "os.c 전체가 이런 20줄짜리 래퍼의 나열 — 파일 700줄 중 절반이 같은 모양",
    "이 위 계층(⑦ Pager)은 시스템콜을 모른다 — 이 아래(os_unix.c)는 SQLite를 모른다",
    "OsSync의 flags가 0이면 호출조차 안 한다 — 'sync 안 함' 최적화가 래퍼에 이미 있다"
  ], M, 6.04, W - 2 * M, 0.95, { fs: 13.5, gap: 7 });
  s.addNotes("os.c:88~130 원문. '같은 패턴의 반복' 자체가 메시지 — ⑧의 위 절반(래퍼)과 아래 절반(구현) 분리. assert는 계약 문서.");
})();

(function () { // 13. sqlite3_vfs_register
  const s = newSlide();
  chrome(s, { kicker: "추적 — os.c", title: "sqlite3_vfs_register — 전역 연결 리스트에 끼우기", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.7, h: 3.9, file: "src/os.c : sqlite3_vfs_register() : 408", fs: 12.5,
    lines: [
      ["int sqlite3_vfs_register(sqlite3_vfs *pVfs, int makeDflt){", 0],
      ["  sqlite3_mutex_enter(mutex);", 0],
      ["  vfsUnlink(pVfs);              /* 중복 등록이면 일단 뺀다 */", 2],
      ["  if( makeDflt || vfsList==0 ){", 1],
      ["    pVfs->pNext = vfsList;", 0],
      ["    vfsList = pVfs;             /* 머리에 끼운다 = 기본 */", 1],
      ["  }else{", 0],
      ["    pVfs->pNext = vfsList->pNext;", 0],
      ["    vfsList->pNext = pVfs;      /* 둘째 자리 */", 0],
      ["  }", 0],
      ["}   /* 뮤텍스 해제 후 SQLITE_OK 반환 — 생략 발췌 */", 2]
    ],
    caption: "makeDflt=1이면 리스트 머리 — vfs_find(NULL)가 돌려주는 '기본 VFS'가 된다."
  });
  // 우측 리스트 그림
  card(s, 8.55, 1.5, 4.18, 3.9, C.tint2, C.lineC);
  s.addText("vfsList (전역, 단일 연결)", { x: 8.75, y: 1.64, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const nodes = [["\"unix\"", "등록 순서 1 — 기본", true], ["\"unix-excl\"", "둘째", false], ["\"memdb\"", "셋째", false], ["\"trace\"(vfstrace)", "나중에 머리로(26장)", false]];
  nodes.forEach(function (nd, i) {
    const y = 2.05 + i * 0.8;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.85, y: y, w: 2.5, h: 0.62, rectRadius: 0.05, fill: { color: nd[2] ? C.accSoft : C.tint }, line: { color: nd[2] ? C.acc : C.lineC, width: nd[2] ? 1.1 : 0.7 } });
    s.addText(nd[0], { x: 9.0, y: y + 0.04, w: 2.2, h: 0.3, fontSize: 12, bold: true, fontFace: MONO, color: nd[2] ? "7A4A05" : C.txt, margin: 0 });
    s.addText(nd[1], { x: 9.0, y: y + 0.33, w: 2.2, h: 0.24, fontSize: 9.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) arrowD(s, 10.1, y + 0.63, 0.16);
    s.addText("pNext", { x: 11.45, y: y + 0.14, w: 1.2, h: 0.26, fontSize: 9.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 5.94, 7.7, "같은 VFS를 여러 번 등록해도 해롭지 않다 — vfsUnlink가 먼저 빼 주니까 (주석 원문: \"It is harmless to register the same VFS multiple times\").");
  s.addNotes("os.c:408 원문 + 주석. 등록이 곧 설정 — 시연 26장(vfstrace_register가 이 함수 호출)과 44장(쉘 -vfstrace)에서 다시 등장.");
})();

(function () { // 14. sqlite3_vfs_find
  const s = newSlide();
  chrome(s, { kicker: "추적 — os.c", title: "sqlite3_vfs_find — 이름 검색, NULL이면 기본", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.7, h: 3.75, file: "src/os.c : sqlite3_vfs_find() : 362", fs: 12.5,
    lines: [
      ["sqlite3_vfs *sqlite3_vfs_find(const char *zVfs){", 0],
      ["  sqlite3_vfs *pVfs = 0;", 0],
      ["  ...", 2],
      ["  for(pVfs = vfsList; pVfs; pVfs=pVfs->pNext){", 1],
      ["    if( zVfs==0 ) break;", 0],
      ["    if( strcmp(zVfs, pVfs->zName)==0 ) break;", 1],
      ["  }", 0],
      ["  sqlite3_mutex_leave(mutex);", 0],
      ["  return pVfs;", 0],
      ["}", 0]
    ],
    caption: "zVfs==0이면 첫 바퀴에 탈출 = 리스트 머리 = 기본 VFS."
  });
  card(s, 8.55, 1.5, 4.18, 3.75, C.tint, C.lineC);
  s.addText("2주 회수 — VFS 선택", { x: 8.77, y: 1.66, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("openDatabase():\n\n  pVfs = sqlite3_vfs_find(zVfs);\n\n첫 접촉이 바로 이 검색 —\n이름 없이 열면 \"unix\"가\n돌아온다 (2주 31장 예고 회수)", { x: 8.77, y: 2.02, w: 3.75, h: 2.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  bullets(s, [
    "쉘에서 지정하려면: ./sqlite3 file.db 'vfs=unix-excl' (URI) 또는 26장의 -vfstrace",
    "리스트 순회가 전부 — 해시도 트리도 아니다. VFS는 늘 한 자릿수 개수이니 그걸로 충분"
  ], M, 5.55, W - 2 * M, 1.1, { fs: 13.5, gap: 7 });
  s.addNotes("os.c:362 원문. 'NULL=기본' 관습이 리스트 머리 삽입(13장)과 짝이라는 점. vfs= URI 파라미터로 선택 가능 — 시연에서 -vfstrace가 같은 원리로 trace를 기본으로.");
})();

// ============================================================ os_unix 시리즈 (15~23)
(function () { // 15. os_unix.c 지도
  const s = newSlide();
  chrome(s, { kicker: "추적 — os_unix.c", title: "os_unix.c 지도 — 한 파일이 여러 VFS를 품는다", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 3.55, file: "src/os_unix.c : UNIXVFS 매크로 : 8473", fs: 12.5,
    lines: [
      ["  #define UNIXVFS(VFSNAME, FINDER) {                        \\", 0],
      ["    3,                    /* iVersion */                    \\", 0],
      ["    sizeof(unixFile),     /* szOsFile */                    \\", 1],
      ["    MAX_PATHNAME,         /* mxPathname */                  \\", 1],
      ["    0,                    /* pNext */                       \\", 0],
      ["    VFSNAME,              /* zName */                       \\", 0],
      ["    ...", 2],
      ["  }", 0],
      ["", 2],
      ["  static sqlite3_vfs aVfs[] = {", 0],
      ["    UNIXVFS(\"unix\",          posixIoFinder ),", 1],
      ["    UNIXVFS(\"unix-none\",     nolockIoFinder ),", 0]
    ],
    caption: "같은 코드에 이름과 '락 방식 finder'만 바꿔 구조체를 찍어낸다 — 매크로 생성."
  });
  card(s, 8.25, 1.5, 4.48, 3.55, C.tint2, C.lineC);
  s.addText("기본 빌드 aVfs 4종 (실측)", { x: 8.47, y: 1.64, w: 4.1, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: VFSC, margin: 0 });
  const variants = [
    ["unix", "posix 락 — 표준, 기본"],
    ["unix-none", "락 없음 (읽기 전용·임베디드)"],
    ["unix-dotfile", "도트파일 락 (네트워크 FS)"],
    ["unix-excl", "배타적 예약 — WAL 동시성"]
  ];
  variants.forEach(function (v, i) {
    const y = 2.02 + i * 0.74;
    card(s, 8.47, y, 4.05, 0.62, i === 0 ? C.accSoft : C.tint, i === 0 ? C.acc : C.lineC);
    s.addText(v[0], { x: 8.62, y: y + 0.05, w: 3.8, h: 0.28, fontSize: 12.5, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(v[1], { x: 8.62, y: y + 0.33, w: 3.8, h: 0.24, fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "io_methods 표도 IOMETHODS 매크로로 같은 방식 생성 — 락 스타일만 다른 가족 4벌",
    "macOS 빌드(SQLITE_ENABLE_LOCKING_STYLE)에선 unix-flock·unix-afp·unix-nfs·unix-proxy까지 확장"
  ], M, 5.35, W - 2 * M, 1.2, { fs: 13.5, gap: 8 });
  s.addNotes("8473행 매크로 원문. '파일 = VFS 하나'가 아니라 '파일 = VFS 공장'. C의 테이블 생성 관습 — 4주 mkkeywordhash와 같은 계열.");
})();

(function () { // 16. unixOpen
  const s = newSlide();
  chrome(s, { kicker: "추적 — os_unix.c", title: "unixOpen — 플래그 변환 → open(2) → 테이블 배정", type: "T5 추적" });
  trace2(s, {
    stack: [
      ["sqlite3PagerOpen()", "pager.c"],
      ["sqlite3OsOpen()", "os.c 래퍼"],
      ["unixOpen()", "os_unix.c : 6526", "cur"]
    ],
    codeW: 8.73, h: 4.0,
    file: "src/os_unix.c : unixOpen() — 플래그 변환",
    fs: 12.5,
    lines: [
      ["  int eType = flags&0x0FFF00;  /* Type of file to open */", 2],
      ["  ...", 2],
      ["  if( isReadonly )  openFlags |= O_RDONLY;", 0],
      ["  if( isReadWrite ) openFlags |= O_RDWR;", 0],
      ["  if( isCreate )    openFlags |= O_CREAT;", 1],
      ["  if( isExclusive ) openFlags |= (O_EXCL|O_NOFOLLOW);", 0],
      ["  openFlags |= (O_LARGEFILE|O_BINARY|O_NOFOLLOW);", 0],
      ["  ...", 2],
      ["  fd = robust_open(zName, openFlags, openMode);", 1],
      ["  ...", 2],
      ["  rc = fillInUnixFile(pVfs, fd, pFile, zPath, ctrlFlags);", 1],
      ["  /* fillInUnixFile 안에서:  pId->pMethods = pLockingStyle; */", 2]
    ],
    caption: "SQLITE_OPEN_* (코어) → O_* (POSIX) 사전 번역이 xOpen의 절반이다."
  });
  const chips = [
    ["① SQLITE_OPEN_CREATE|READWRITE", "코어의 요청 (flags=0x106 실측)"],
    ["② O_CREAT|O_RDWR — robust_open(2)", "번역 후 시스템콜 (40장)"],
    ["③ pMethods 배정", "sqlite3_file이 io_methods를 얻는 순간"]
  ];
  chips.forEach(function (c, i) {
    const x = M + i * 4.15;
    card(s, x, 6.05, 3.95, 0.95, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(c[0], { x: x + 0.18, y: 6.15, w: 3.6, h: 0.3, fontSize: 12, bold: true, fontFace: MONO, color: i === 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[1], { x: x + 0.18, y: 6.47, w: 3.6, h: 0.42, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 2) arrowR(s, x + 3.97, 6.5, 0.14);
  });
  s.addNotes("6526행. flags=0x106 실측(46장 로그)과 연결 — 0x2|0x4|0x100. fillInUnixFile에서 pMethods가 배정되므로 xOpen 이후에야 xRead 호출 가능.");
})();

(function () { // 17. unixRead — 짧은 읽기 0 채움
  const s = newSlide();
  chrome(s, { kicker: "추적 — os_unix.c", title: "unixRead — 짧은 읽기는 0으로 채운다", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 4.3, file: "src/os_unix.c : unixRead() : 3512", fs: 12.5,
    lines: [
      ["  got = seekAndRead(pFile, offset, pBuf, amt);", 1],
      ["  if( got==amt ){", 0],
      ["    return SQLITE_OK;", 0],
      ["  }else if( got<0 ){", 0],
      ["    ...", 2],
      ["    return SQLITE_IOERR_READ;", 0],
      ["  }else{", 0],
      ["    storeLastErrno(pFile, 0);   /* not a system error */", 0],
      ["    /* Unread parts of the buffer must be zero-filled */", 1],
      ["    memset(&((char*)pBuf)[got], 0, amt-got);", 1],
      ["    return SQLITE_IOERR_SHORT_READ;", 1],
      ["  }", 0],
      ["}", 0]
    ],
    caption: "seekAndRead = pread(2) 중심 (USE_PREAD) — 3463행 도우미."
  });
  quoteCard(s, {
    x: 8.45, y: 1.5, w: 4.28, h: 4.3, fs: 11.5,
    file: "src/sqlite.h.in : 846 (xRead 계약)",
    lines: [
      ["** If xRead() returns SQLITE_IOERR_SHORT_READ", 0],
      ["** it must also fill in the unread portions of", 0],
      ["** the buffer with zeros.  A VFS that fails to", 0],
      ["** zero-fill short reads might seem to work.", 1],
      ["** However, failure to zero-fill short reads", 1],
      ["** will eventually lead to database corruption.", 1],
      ["", 2],
      ["(새 파일 첫 읽기는 늘 짧다 —", 2],
      [" 빈 페이지를 0으로 보장하는 계약)", 2]
    ]
  });
  noteChip(s, M, 6.34, W - 2 * M, "실측 확인: 빈 DB 첫 xRead(n=100,ofst=0)는 SHORT_READ로 시작 — 오늘 시연 46장 로그의 첫 줄과 정확히 대응.");
  s.addNotes("3512행. 0 채움은 친절이 아니라 계약 — 새 파일의 빈 페이지가 '이전 내용'으로 오염되면 그대로 손상. 헤더 주석과 코드가 서로를 증명.");
})();

(function () { // 18. unixWrite
  const s = newSlide();
  chrome(s, { kicker: "추적 — os_unix.c", title: "unixWrite — 부분 쓰기 재시도와 SQLITE_FULL 규약", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.7, h: 4.3, file: "src/os_unix.c : unixWrite() : 3643", fs: 12,
    lines: [
      ["  while( (wrote = seekAndWrite(pFile, offset, pBuf, amt))<amt", 0],
      ["        && wrote>0 ){", 0],
      ["    amt -= wrote;", 0],
      ["    offset += wrote;", 1],
      ["    pBuf = &((char*)pBuf)[wrote];", 0],
      ["  }", 0],
      ["  if( amt>wrote ){", 0],
      ["    if( wrote<0 && pFile->lastErrno!=ENOSPC ){", 0],
      ["      return SQLITE_IOERR_WRITE;  /* lastErrno는 위임자가 */", 0],
      ["    }else{", 0],
      ["      storeLastErrno(pFile, 0); /* not a system error */", 2],
      ["      return SQLITE_FULL;", 1],
      ["    }", 0],
      ["  }", 0],
      ["  return SQLITE_OK;", 0]
    ],
    caption: "write(2)는 다 썼다는 보장이 없다 — 루프가 끝까지 민다."
  });
  bullets(s, [
    "부분 쓰기는 에러가 아니다 — 남은 만큼 이어 쓰는 while 루프가 관용적 처리",
    "디스크 만원(ENOSPC)은 SQLITE_FULL — '지금은 못 쓰는 상황'이지 썩은 게 아니다",
    "나머지 진짜 오류만 SQLITE_IOERR_WRITE — 위 두 취급이 다른 이유: 재시도 가능성",
    "읽기(unixRead)와 정확히 대칭: amt 확인 → 갈래 3개 (OK / 에러 / 특수 규약)"
  ], 8.55, 1.7, 4.18, 4.5, { fs: 13, gap: 9 });
  s.addNotes("3643행. SQLITE_FULL 반환은 5주가 아니라 '상황 보고' — 삭제로 공간이 나면 재시도되는 값. 11주 커밋 실패 경로와 연결.");
})();

(function () { // 19. unixSync
  const s = newSlide();
  chrome(s, { kicker: "추적 — os_unix.c", title: "unixSync — fsync와 디렉터리 sync", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.42, w: 7.5, h: 2.4, file: "src/os_unix.c : unixSync() : 3911", fs: 11,
    lines: [
      ["  int isDataOnly = (flags&SQLITE_SYNC_DATAONLY);", 0],
      ["  int isFullsync = (flags&0x0F)==SQLITE_SYNC_FULL;", 0],
      ["  ...", 2],
      ["  rc = full_fsync(pFile->h, isFullsync, isDataOnly);", 1],
      ["  if( rc ){", 0],
      ["    storeLastErrno(pFile, errno);", 0],
      ["    return unixLogError(SQLITE_IOERR_FSYNC, \"full_fsync\", ...);", 0],
      ["  }", 0]
    ],
    caption: "full_fsync = fsync/fdatasync 선택 래퍼 — \"We do not trust...\" (3740행대 주석)."
  });
  codeCard(s, {
    x: M, y: 4.38, w: 7.5, h: 2.5, file: "src/os_unix.c : unixSync() — 디렉터리 sync 갈래", fs: 10.5,
    lines: [
      ["  if( pFile->ctrlFlags & UNIXFILE_DIRSYNC ){", 1],
      ["    rc = osOpenDirectory(pFile->zPath, &dirfd);", 0],
      ["    if( rc==SQLITE_OK ){", 0],
      ["      full_fsync(dirfd, 0, 0);      /* 디렉터리도 sync */", 1],
      ["      robust_close(pFile, dirfd, __LINE__);", 0],
      ["    }", 0],
      ["    pFile->ctrlFlags &= ~UNIXFILE_DIRSYNC;  /* 일회성 */", 2],
      ["  }", 0],
      ["  /* \"Also fsync the directory containing the file\" — 주석 원문 */", 2]
    ]
  });
  bullets(s, [
    "새 저널·WAL 파일을 만든 직후 1회 — 파일 '내용'과 별개로 '디렉터리 항목'을 디스크에 남긴다",
    "크래시 뒤에도 저널 파일이 존재해야 롤백이 가능 — 11주 A(원자성)의 마지막 조각",
    "fdatasync는 못 믿는다 — 기본 폴백이 fsync (#define fdatasync fsync, 3735행)",
    "11주 회수: \"sync는 디스크 회전까지 기다리는 유일한 순간\" — 그 실체가 이 함수"
  ], 8.35, 1.7, 4.38, 4.9, { fs: 12.5, gap: 8 });
  s.addNotes("3911행. DIRSYNC는 저널/WAL 생성 시 1회(unixOpen의 isNewJrnl) — 왜 일회성 플래그인지. 시연 49장에서 xSync 호출을 직접 센다.");
})();

(function () { // 20. POSIX 락의 함정
  const s = newSlide();
  chrome(s, { kicker: "개념 — 락", title: "POSIX 락의 함정 — 락의 주체가 '파일'이 아니라 '프로세스'", type: "T2 개념" });
  quoteCard(s, {
    x: M, y: 1.5, w: W - 2 * M, h: 2.5, fs: 12,
    file: "src/os_unix.c : 1190",
    lines: [
      ["** POSIX advisory locks are broken by design.  ANSI STD 1003.1 (1996)", 1],
      ["** section 6.5.2.2 lines 483 through 490 specify that when a process", 0],
      ["** sets or clears a lock, that operation overrides any prior locks set", 0],
      ["** by the same process.", 1],
      ["**", 0],
      ["** This means that we cannot use POSIX locks to synchronize file", 0],
      ["** access among competing threads of the same process.  (전문은 21장)", 1]
    ]
  });
  codeCard(s, {
    x: M, y: 4.25, w: 7.2, h: 2.3, file: "src/os_unix.c : 주석 속 시나리오 (원문)", fs: 12,
    lines: [
      ["  int fd1 = open(\"./file1\", O_RDWR|O_CREAT, 0644);", 0],
      ["  int fd2 = open(\"./file2\", O_RDWR|O_CREAT, 0644);", 0],
      ["", 2],
      ["  /* ./file1과 ./file2가 같은 파일(하드·심볼릭 링크)이면?", 2],
      ["     fd1에 exclusive lock → fd2에 exclusive lock", 2],
      ["     → 같은 프로세스니까 '성공해 버린다' — 서로를 못 막는다 */", 2]
    ],
    caption: "\"broken by design\" — 설계부터 이렇다 (표준 자체의 문제)."
  });
  bullets(s, [
    "같은 프로세스의 두 연결(스레드)이 같은 DB를 열면 — 서로의 락을 지워버린다",
    "해결은 다음 장: SQLite가 락 장부를 직접 관리 (unixInodeInfo)"
  ], 8.1, 4.35, 4.63, 2.0, { fs: 13.5, gap: 8 });
  s.addNotes("1190행 절두 인용. 'broken by design'이라는 문장 자체가 유명한 주석. 프로세스 간에는 동작 → 임베디드 1연결 용도로는 문제없다는 맥락도.");
})();

(function () { // 21. unixInodeInfo 주석 인용
  const s = newSlide();
  chrome(s, { kicker: "발췌 — 원문 인용", title: "unixInodeInfo — inode 장부로 우회한다", type: "T3 발췌" });
  quoteCard(s, {
    x: M, y: 1.45, w: W - 2 * M, h: 3.15, fs: 12,
    file: "src/os_unix.c : 1206 — 이어서",
    lines: [
      ["** To work around the problem, SQLite has to manage file locks", 1],
      ["** internally on its own.  Whenever a new database is opened, we have", 0],
      ["** to find the specific inode of the database file (the inode is", 0],
      ["** determined by the st_dev and st_ino fields of the stat structure", 0],
      ["** that fstat() fills in) and check for locks already existing on", 0],
      ["** that inode.  When locks are created or removed, we have to look", 0],
      ["** at our own internal record of the locks to see if another thread", 0],
      ["** has previously set a lock on that same inode.", 0],
      ["** There is one locking structure per inode, so if the same inode is", 2],
      ["** opened twice, both unixFile point to the same one. (요지)", 2]
    ]
  });
  codeCard(s, {
    x: M, y: 4.75, w: 7.2, h: 1.8, file: "src/os_unix.c : struct unixInodeInfo : 1323", fs: 12,
    lines: [
      ["struct unixInodeInfo {", 0],
      ["  struct unixFileId fileId;   /* The lookup key (dev+ino) */", 1],
      ["  int nShared;                /* Number of SHARED locks held */", 0],
      ["  unsigned char eFileLock;    /* One of SHARED_LOCK, ... */", 0],
      ["  ...   /* nRef·pShmNode·pPrev/pNext — 발췌 생략 */", 2]
    ],
    caption: "같은 파일을 두 번 열면 두 unixFile이 이 장부 하나를 공유한다."
  });
  bullets(s, [
    "fstat()의 st_dev+st_ino로 '같은 파일' 식별 — 경로가 아니라 inode",
    "장부가 있으니 같은 프로세스의 두 연결도 서로를 인지한다 — 20장 해결",
    "이 절(주석 포함)이 os_unix.c에서 가장 길게 문서화된 부분 — 설계서 지정 정독 거리"
  ], 8.1, 4.85, 4.63, 1.9, { fs: 12.5, gap: 7 });
  s.addNotes("계획서 지시: 유명한 긴 주석 '원문 인용'. quoteCard의 마지막 줄은 원문 발췌 범위를 줄이기 위한 한국어 요약 표기 — 리허설에서 읽어줄 부분 표시.");
})();

(function () { // 22. 락 바이트 레이아웃
  const s = newSlide();
  chrome(s, { kicker: "구조 — 락", title: "락 바이트 레이아웃 — 파일 1GB 지점의 비밀", type: "T4 구조" });
  // 파일 바이트 막대
  const bx = M, bw = W - 2 * M;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: 1.62, w: bw - 1.9, h: 0.6, rectRadius: 0.04, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.8 } });
  s.addText("데이터 영역 — 페이지 1..N (오프셋 0 ~ 0x3FFFFFFF)", { x: bx + 0.2, y: 1.62, w: bw - 2.4, h: 0.6, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
  const zones = [["PENDING\n1B", "B26135"], ["RESERVED\n1B", "D9635C"], ["SHARED\n510B", "E89A96"]];
  zones.forEach(function (z, i) {
    const x = bx + bw - 1.82 + i * 0.62;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.62, w: 0.54, h: 0.6, rectRadius: 0.03, fill: { color: z[1] }, line: { color: "9E241E", width: 0.8 } });
    s.addText(z[0], { x: x - 0.1, y: 1.62, w: 0.74, h: 0.6, align: "center", valign: "middle", fontSize: 8.5, bold: true, fontFace: MONO, color: "FFFFFF", margin: 0 });
  });
  s.addText("← 1GB 경계 (PENDING_BYTE = 0x40000000)", { x: bx + bw - 5.6, y: 2.28, w: 5.4, h: 0.28, align: "right", fontSize: 11, fontFace: MONO, color: PGC, margin: 0 });
  // 확대 패널 3종
  const det = [
    ["PENDING_BYTE", "0x40000000", "write-lock 시: 새 SHARED 진입 차단 — EXCLUSIVE 직전 경유", zones[0][1]],
    ["RESERVED_BYTE", "+1", "write-lock = 쓰기 예약 — 이때도 읽기는 계속", zones[1][1]],
    ["SHARED_FIRST..+509", "+2 ~ +511", "read-lock 510바이트 — 여러 프로세스가 동시에 가능", zones[2][1]]
  ];
  det.forEach(function (d, i) {
    const x = M + i * 4.15;
    card(s, x, 2.75, 3.95, 1.5, C.tint2, d[3]);
    s.addText(d[0], { x: x + 0.2, y: 2.9, w: 3.55, h: 0.3, fontSize: 13, bold: true, fontFace: MONO, color: "5A2320", margin: 0 });
    s.addText(d[1], { x: x + 0.2, y: 3.22, w: 3.55, h: 0.28, fontSize: 11.5, fontFace: MONO, color: C.mut, margin: 0 });
    s.addText(d[2], { x: x + 0.2, y: 3.5, w: 3.55, h: 0.68, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.12, margin: 0 });
  });
  codeCard(s, {
    x: M, y: 4.5, w: 6.9, h: 1.9, file: "src/os.h : 158 (락 바이트 상수)", fs: 12.5,
    lines: [
      ["# define PENDING_BYTE  sqlite3PendingByte  /* 0x40000000 */", 1],
      ["#define RESERVED_BYTE     (PENDING_BYTE+1)", 0],
      ["#define SHARED_FIRST      (PENDING_BYTE+2)", 0],
      ["#define SHARED_SIZE       510", 1]
    ],
    caption: "5단계(11주)의 물리적 실체 — 같은 파일의 '서로 다른 바이트'를 잠근다."
  });
  card(s, 7.8, 4.5, 4.93, 1.9, C.accSoft, C.acc);
  s.addText("11주 5단계와 대응", { x: 8.0, y: 4.62, w: 4.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("SHARED = SHARED 범위 read-lock\nRESERVED = reserved 1바이트 write-lock\nPENDING = pending 1바이트 write-lock\nEXCLUSIVE = 위 셋 전부 write-lock\n— B-Tree는 이 페이지(PENDING_BYTE_PAGE)를\n  할당에서 빼 둔다 (btreeInt.h:612)", { x: 8.0, y: 4.94, w: 4.35, h: 1.4, fontSize: 11, fontFace: MONO, color: "7A4A05", lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("os.h:158-166 + btreeInt.h:612. 1GB 뒤에 숨긴 이유: 데이터 영역과 안 겹치게 + PENDING_BYTE_PAGE는 아예 할당 제외. 색은 11주 7장 팔레트 재사용.");
})();

(function () { // 23. unixLock
  const s = newSlide();
  chrome(s, { kicker: "추적 — os_unix.c", title: "unixLock — SHARED 획득의 실제 코드", type: "T5 추적" });
  quoteCard(s, {
    x: M, y: 1.45, w: 7.4, h: 1.95, fs: 11.5,
    file: "src/os_unix.c : unixLock() 머리 주석",
    lines: [
      ["** To obtain a SHARED lock, a read-lock is obtained on the", 1],
      ["** 'pending byte'.  If this is successful, 'shared byte range'", 1],
      ["** is read-locked and the lock on the 'pending byte' released.", 1],
      ["** A RESERVED lock is implemented by grabbing a write-lock", 0],
      ["** on the 'reserved byte'.", 0]
    ]
  });
  codeCard(s, {
    x: M, y: 3.6, w: 7.4, h: 2.95, file: "src/os_unix.c : unixLock() : 1866 — SHARED 갈래", fs: 12,
    lines: [
      ["  if( eFileLock==SHARED_LOCK ){", 1],
      ["    /* Now get the read-lock */", 2],
      ["    lock.l_start = SHARED_FIRST;", 1],
      ["    lock.l_len = SHARED_SIZE;", 0],
      ["    if( unixFileLock(pFile, &lock) ){", 0],
      ["      tErrno = errno;", 0],
      ["      rc = sqliteErrorFromPosixError(tErrno, SQLITE_IOERR_LOCK);", 0],
      ["    }", 0],
      ["    lock.l_start = PENDING_BYTE;  /* 임시 락 해제(생략) */", 2]
    ],
    caption: "unixFileLock = fcntl(2) F_SETLK 포장 — assert·pending 해제부는 생략 발췌."
  });
  bullets(s, [
    "주석이 알고리즘 문서 — 코드는 그 번역: SHARED 범위 read-lock이 본체",
    "먼저 pending 1바이트를 잡는 이유: 발생 가능한 경합을 짧게 만들기 위한 준비 동작",
    "실패 시 SQLITE_BUSY가 아니라 IOERR_LOCK — BUSY 판정은 장부(21장)가 앞서 한다",
    "상승만 있고 하강은 unixUnlock — 락 단계는 항상 한 칸씩 (11주 전이 그림 회수)"
  ], 8.25, 1.7, 4.48, 4.9, { fs: 12.5, gap: 8 });
  s.addNotes("1866행. 주석 원문 먼저 → 코드 대응. EXCLUSIVE는 SHARED 범위 전체 write-lock — 왜 그러면 다른 모든 락과 충돌하는지 유도 질문.");
})();

// ============================================================ shim (24~28)
(function () { // 24. shim 패턴
  const s = newSlide();
  chrome(s, { kicker: "개념 — shim", title: "shim 패턴 — VFS가 VFS를 감싼다", type: "T2 개념" });
  const rows = [
    ["SQLite 코어 (⑦ Pager)", "sqlite3OsRead 호출 — 무엇을 부르는지 모른다", C.tint, C.pri],
    ["shim VFS — 예: \"trace\"", "로그를 찍고 원본에게 위임 (vfstrace)", C.accSoft, C.acc],
    ["실제 VFS — \"unix\"", "pread·fsync·fcntl (os_unix.c)", C.tint, VFSC],
    ["커널·디스크", "진짜 I/O", C.tint2, C.mut]
  ];
  rows.forEach(function (r, i) {
    const y = 1.6 + i * 1.06;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 0.9, y: y, w: 6.4, h: 0.86, rectRadius: 0.06, fill: { color: r[2] }, line: { color: r[3], width: 1.1 }, shadow: sh() });
    s.addText(r[0], { x: M + 1.14, y: y + 0.1, w: 6.0, h: 0.34, fontSize: 14, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(r[1], { x: M + 1.14, y: y + 0.46, w: 6.0, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) arrowD(s, M + 4.1, y + 0.87, 0.18);
  });
  s.addText("shim은 io_methods·vfs 표를 '자기 것'으로 다시 배포 — 코어는 차이를 영원히 모른다", { x: M + 0.9, y: 5.95, w: 6.6, h: 0.6, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  bullets(s, [
    "같은 패턴 3인자: 로그(vfstrace — 오늘) · 장애 주입(test_vfs — 14주) · 암호화(seeurl·sqleete 등)",
    "삽입 위치가 '⑧ 내부' — 계층을 하나 더 쌓는 게 아니라 같은 계층에 겹치는 것",
    "비밀은 szOsFile 산술: shim이 원본 크기 + 자기 헤더만큼 늘려 달라고 한다 (26장)",
    "이것이 '테이블만 갈아끼운다'의 완성형 — 다음 3장에서 코드로 확인"
  ], 7.85, 1.8, 4.88, 4.6, { fs: 13, gap: 9 });
  s.addNotes("shim 개념의 핵심: 위임(delegation) + 증폭(가로채서 뭔가 더 함). 데코레이터 패턴의 C 구현체 — 디자인 패턴 용어는 15주에.");
})();

(function () { // 25. vfstrace.c 구조
  const s = newSlide();
  chrome(s, { kicker: "발췌 — vfstrace.c", title: "vfstrace.c — 모든 메서드가 '로그 → 원본 호출'", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 4.35, file: "ext/misc/vfstrace.c : vfstraceRead() : 390", fs: 12,
    lines: [
      ["static int vfstraceRead(", 0],
      ["  sqlite3_file *pFile, void *zBuf, int iAmt, sqlite_int64 iOfst", 2],
      ["){", 0],
      ["  vfstrace_file *p = (vfstrace_file *)pFile;", 0],
      ["  vfstrace_info *pInfo = p->pInfo;", 0],
      ["  int rc;", 0],
      ["  vfstraceOnOff(pInfo, VTR_READ);", 2],
      ["  vfstrace_printf(pInfo, \"%s.xRead(%s,n=%d,ofst=%lld)\",", 1],
      ["                  pInfo->zVfsName, p->zFName, iAmt, iOfst);", 1],
      ["  rc = p->pReal->pMethods->xRead(p->pReal, zBuf, iAmt, iOfst);", 1],
      ["  vfstrace_print_errcode(pInfo, \" -> %s\\n\", rc);", 0],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "이 함수 하나가 shim의 전형 — 로그 2줄 + 원본 위임 1줄 + 결과 로그. (인자 나열은 1줄로 묶음)"
  });
  card(s, 8.45, 1.5, 4.28, 2.5, C.tint2, C.lineC);
  s.addText("vfstrace_file — 감싼 파일", { x: 8.65, y: 1.64, w: 3.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("struct vfstrace_file {\n  sqlite3_file base;    /* 코어가 보는 얼굴 */\n  sqlite3_file *pReal;  /* 원본 파일 */\n  vfstrace_info *pInfo;\n  const char *zFName;\n};", { x: 8.65, y: 1.98, w: 3.95, h: 1.9, fontSize: 11.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  card(s, 8.45, 4.2, 4.28, 1.65, C.accSoft, C.acc);
  s.addText("출력 형식 = 시연 로그", { x: 8.65, y: 4.32, w: 3.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("\"%s.xRead(%s,n=%d,ofst=%lld)\"\n→ trace.xRead(w12.db,n=100,ofst=0)\n— 46장 실측 로그의 서식 그 자체", { x: 8.65, y: 4.64, w: 3.95, h: 1.1, fontSize: 11.5, fontFace: MONO, color: "7A4A05", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("390행 전문. 18개 io_methods + 16 vfs 메서드 전부 이 모양의 함수 30여 개 — 하나를 읽으면 전부 읽은 셈. zFName이 로그의 'w12.db' 부분.");
})();

(function () { // 26. vfstrace_register + 겹침 그림
  const s = newSlide();
  chrome(s, { kicker: "발췌 — vfstrace.c", title: "vfstrace_register — 원본을 찾아 감싸고 등록", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 4.45, file: "ext/misc/vfstrace.c : vfstrace_register() : 1138", fs: 12,
    lines: [
      ["int vfstrace_register(", 0],
      ["   const char *zTraceName, const char *zOldVfsName,", 0],
      ["   int (*xOut)(const char*,void*), void *pOutArg,", 0],
      ["   int makeDefault){", 0],
      ["  ...", 2],
      ["  pRoot = sqlite3_vfs_find(zOldVfsName);", 1],
      ["  if( pRoot==0 ) return SQLITE_NOTFOUND;", 0],
      ["  pNew->szOsFile = pRoot->szOsFile + sizeof(vfstrace_file);", 1],
      ["  pNew->xOpen = vfstraceOpen;", 0],
      ["  pNew->xDelete = vfstraceDelete;", 0],
      ["  ...   /* 나머지 슬롯에도 vfstrace* 함수 배정 */", 2],
      ["  pInfo->pRootVfs = pRoot;", 1],
      ["  ...", 2],
      ["  return sqlite3_vfs_register(pNew, makeDefault);", 1],
      ["}", 0]
    ],
    caption: "find → 복제(메서드만 교체) → register(makeDefault=1이면 머리)."
  });
  // 겹침 다이어그램
  card(s, 8.25, 1.5, 4.48, 3.0, C.tint2, C.lineC);
  s.addText("겹침도 — 등록 후의 vfsList", { x: 8.45, y: 1.62, w: 4.1, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.55, y: 2.05, w: 3.85, h: 0.62, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 1.2 } });
  s.addText("\"trace\" (shim) — 머리 = 기본", { x: 8.7, y: 2.05, w: 3.6, h: 0.62, valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
  arrowD(s, 10.45, 2.68, 0.3);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.05, y: 3.02, w: 3.35, h: 0.62, rectRadius: 0.05, fill: { color: C.tint }, line: { color: VFSC, width: 1.2 } });
  s.addText("\"unix\" (원본) — pRootVfs", { x: 9.2, y: 3.02, w: 3.1, h: 0.62, valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: VFSC, margin: 0 });
  arrowD(s, 10.45, 3.65, 0.3);
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 9.55, y: 3.99, w: 2.85, h: 0.5, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.8 } });
  s.addText("OS 시스템콜", { x: 9.55, y: 3.99, w: 2.85, h: 0.5, align: "center", valign: "middle", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  card(s, 8.25, 4.7, 4.48, 1.25, C.tint, C.lineC);
  s.addText("szOsFile 산술이 비밀", { x: 8.45, y: 4.8, w: 4.1, h: 0.28, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("코어가 할당한 버퍼 앞부분에 shim 헤더(vfstrace_file), 뒤에 원본(unixFile) — 한 malloc에 둘 다 산다", { x: 8.45, y: 5.1, w: 4.12, h: 0.8, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  s.addNotes("1138행. 7장 그림에 이 장이 겹침 판을 더한다(부록 1 'shim 겹침도'). makeDefault=1 → vfsList 머리 → 쉘 -vfstrace가 '아무 지정 없는 열기'를 가로챈다(44장).");
})();

(function () { // 27. 다른 VFS 한 장씩
  const s = newSlide();
  chrome(s, { kicker: "구조 — VFS 전관", title: "다른 VFS 한 장씩 — win·memdb·test_vfs", type: "T2 개념" });
  const vfs = [
    ["src/os_win.c", "Windows", "5,370줄", [
      "winRead → ReadFile(), winLock → LockFileEx()",
      "같은 io_methods 계약 — 코어 입장에선 unix와 구분 불가",
      "경로 UTF-16 전환·드라이브 문자 등 Win32 고유 처리"
    ]],
    ["src/memdb.c", "인메모리 DB", "937줄", [
      "파일 없음 — xRead/xWrite가 malloc 버퍼를 옮긴다",
      ":memory:와 deserialize의 엔진 (sqlite3MemdbInit)",
      "디스크 I/O 0 — 그래도 VFS 계약은 그대로 이행"
    ]],
    ["src/test_vfs.c", "장애 주입", "1,697줄", [
      "테스트 전용 — 실패·지연·재정렬을 시스템콜에 주입",
      "TCL 테스트 스위트가 크래시·OOM 시나리오를 돌리는 법",
      "14주 회수: '정전 시뮬레이션'의 실제 도구"
    ]]
  ];
  vfs.forEach(function (v, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.6, w, 4.5, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(v[0], { x: x + 0.24, y: 1.78, w: w - 0.48, h: 0.32, fontSize: 13.5, bold: true, fontFace: MONO, color: i === 2 ? "7A4A05" : VFSC, margin: 0 });
    s.addText(v[1] + " · " + v[2] + " (실측 wc -l)", { x: x + 0.24, y: 2.12, w: w - 0.48, h: 0.28, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(v[3].map(function (t) { return { text: t, options: { bullet: bu(), breakLine: true } }; }),
      { x: x + 0.24, y: 2.52, w: w - 0.46, h: 3.4, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "top", paraSpaceAfter: 10, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 6.3, W - 2 * M, "공통점 하나: 전부 sqlite3_vfs_register로 등록되고 전부 같은 계약을 이행한다 — 계층이 아니라 '구현 후보군'.");
  s.addNotes("세 VFS의 줄수는 실측(wc -l). memdb가 '파일이 없어도 VFS'라는 사실이 개념 전환 포인트 — VFS는 'I/O 계약'이지 '디스크'가 아니다.");
})();

(function () { // 28. test_vfs가 가능한 이유
  const s = newSlide();
  chrome(s, { kicker: "개념 — 테스트", title: "test_vfs가 가능한 이유 — I/O를 가로챌 수 있으니까", type: "T2 개념" });
  bullets(s, [
    "SQLite의 회귀 테스트 1,199개 파일(deck-data 실측)이 '정전·디스크 满·OOM'을 어떻게 테스트할까?",
    "답: 실제로 디스크를 뽑지 않는다 — test_vfs가 xWrite·xSync·xRead의 실패를 흉내 낸다",
    "가능한 까닭이 오늘의 주제: 모든 I/O가 함수 포인터 뒤에 있으니, 포인터만 갈아끼우면 세계가 바뀐다",
    "같은 원리의 산업 버전: vfstrace(관찰)·test_vfs(파괴)·암호화 shim(보호) — 관찰·파괴·보호 3형제",
    "11주 65장 회수: kill -9는 sync OFF의 위험을 재현 못 했다 — '정전' 재현은 결국 여기 도달한다"
  ], M, 1.7, 12.1, 3.3, { fs: 14.5, gap: 10 });
  card(s, M, 5.3, W - 2 * M, 1.15, C.tint, C.lineC);
  s.addText("프레임 하나로 정리", { x: M + 0.26, y: 5.44, w: 4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("3주 \"코드를 읽는 도구\" → 7주 \"실행을 보는 도구(gdb)\" → 12주 \"세계를 바꾸는 도구(shim)\" — 도구의 사다리가 완성된다 (14주 테스트 전략으로 이어짐)", { x: M + 0.26, y: 5.76, w: 11.6, h: 0.6, fontSize: 13, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("관찰-파괴-보호 3형제 프레임. 14주 예고의 브리지. '테스트하려면 제어할 수 있어야 하고, 제어하려면 간접화되어 있어야 한다'는 소프트웨어 일반론.");
})();

(function () { // 29. 3주 스택 완성 — 클라이맥스
  const s = newSlide();
  chrome(s, { kicker: "종합 — 클라이맥스", title: "3주 스택 완성 — 위에서 본 뷰 · 아래에서 본 뷰", type: "T4 다이어그램" });
  btCard(s, M, 1.55, 5.9, 4.55, "3주 실측 — gdb bt 8 (bp5: unixLock 위)", [
    ["#0  unixRead", "os_unix.c ⑧", VFSC, true],
    ["#1  sqlite3OsRead", "os.c ⑧ 래퍼", VFSC],
    ["#2  readDbPage", "pager.c ⑦", PGC],
    ["#3  getPageNormal", "pager.c ⑦", PGC],
    ["#4  sqlite3PagerGet", "pager.c ⑦", PGC],
    ["#5  getAndInitPage", "btree.c ⑥", lib.LAYERS[5][3]],
    ["#6  moveToRoot", "btree.c ⑥", lib.LAYERS[5][3]],
    ["#7  sqlite3BtreeTableMoveto", "btree.c ⑥", lib.LAYERS[5][3]],
    ["...  (위로 ⑤④③②① — 총 17프레임)", "", C.codeMut]
  ], 10.5);
  btCard(s, 6.83, 1.55, 5.9, 4.55, "오늘 실측 — vfstrace 로그 순서 (SELECT 1행)", [
    ["xOpen(w12.db,flags=0x106)", "열기 16장", VFSC, true],
    ["xDeviceCharacteristics", "IOCAP 38장", VFSC],
    ["xRead(n=100,ofst=0)", "헤더! 46장", PGC],
    ["xLock(SHARED)", "읽기 시작 22장", PGC],
    ["xRead(n=4096,ofst=0)", "페이지 1 47장", PGC],
    ["xRead(n=16,ofst=24)", "변경 카운터", PGC],
    ["xRead(n=4096,ofst=4096)", "페이지 2 47장", lib.LAYERS[5][3]],
    ["...  (총 32행 — grep xRead 4행)", "", C.codeMut]
  ], 10.5);
  card(s, M, 6.3, W - 2 * M, 0.85, C.accSoft, C.acc);
  s.addText("같은 SELECT, 두 창 — 위(gdb)에서는 호출 스택으로, 아래(vfstrace)에서는 VFS 로그로 보인다. xRead(n=4096)가 readDbPage의 실체다.", { x: M + 0.26, y: 6.3, w: 11.6, h: 0.85, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", valign: "middle", margin: 0 });
  s.addNotes("이 덱의 클라이맥스(계획서 지시: 3주 gdb 스택과 나란히). 3주의 마지막 미지 프레임 unixRead가 오늘 로그의 xRead와 1:1. 시연 48장에서 이 그림이 살아 움직인다.");
})();

(function () { // 30. P3 완주 선언
  const s = newSlide();
  chrome(s, { kicker: "종합", title: "P3 완주 — 8계층을 두 번씩 지났다", type: "T2 개념" });
  const wk = [
    ["9주", "④ 플래너", "wherePathSolver — 비용 계산", lib.LAYERS[3][3]],
    ["10주", "⑥ B-Tree", "페이지·셀·hexdump 실측", lib.LAYERS[5][3]],
    ["11주", "⑦ Pager", "저널·WAL — ACID의 관리자", PGC],
    ["12주", "⑧ VFS", "함수 포인터 테이블 2개", VFSC]
  ];
  wk.forEach(function (w, i) {
    const x = M + i * 3.08;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.75, w: 2.88, h: 1.9, rectRadius: 0.06, fill: { color: w[3], transparency: i === 3 ? 10 : 84 }, line: { color: w[3], width: i === 3 ? 1.5 : 0.9 }, shadow: sh() });
    s.addText(w[0], { x: x + 0.2, y: 1.92, w: 2.4, h: 0.34, fontSize: 14, bold: true, fontFace: KR, color: i === 3 ? "FFFFFF" : w[3], margin: 0 });
    s.addText(w[1], { x: x + 0.2, y: 2.3, w: 2.5, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: i === 3 ? "FFFFFF" : C.txt, margin: 0 });
    s.addText(w[2], { x: x + 0.2, y: 2.76, w: 2.5, h: 0.7, fontSize: 11.5, fontFace: KR, color: i === 3 ? "FFF6E8" : C.mut, lineSpacingMultiple: 1.12, margin: 0 });
  });
  bullets(s, [
    "내려갈 때(3~8주)은 SQL 텍스트가 바이트코드가 되는 과정 — 위에서 아래로 한 번",
    "올라갈 때(9~12주)은 디스크 바이트가 결과 행이 되는 과정 — 아래에서 위로 한 번",
    "SELECT 한 줄의 8계층 완주(3주 그림 C)의 모든 칸에 이제 '내가 읽은 함수'가 들어 있다"
  ], M, 4.0, 12.1, 2.0, { fs: 14.5, gap: 9 });
  s.addNotes("P3 완주 선언 장. 남은 13~15주는 계층 '옆'(확장)과 종합 — 다음 주 예고로 자연 연결.");
})();

// ============================================================ 심화·예비 1 (31~42)
(function () { // 31. mmap 읽기 ①
  const s = newSlide();
  chrome(s, { kicker: "심화 — mmap", title: "심화 — mmap 읽기 ① unixRead의 첫 갈래", type: "T5 추적" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 3.7, file: "src/os_unix.c : unixRead() — mmap 갈래", fs: 12,
    lines: [
      ["#if SQLITE_MAX_MMAP_SIZE>0", 0],
      ["  if( offset<pFile->mmapSize ){", 1],
      ["    if( offset+amt <= pFile->mmapSize ){", 0],
      ["      memcpy(pBuf, &((u8 *)(pFile->pMapRegion))[offset], amt);", 1],
      ["      return SQLITE_OK;   /* read(2) 없이 완료 */", 2],
      ["    }else{", 0],
      ["      int nCopy = pFile->mmapSize - offset;", 0],
      ["      memcpy(pBuf, ...);  /* 걸친 만큼 복사 후", 2],
      ["      ...                 /* 나머지는 pread로 */", 2],
      ["    }", 0],
      ["  }", 0],
      ["#endif", 0],
      ["  got = seekAndRead(pFile, offset, pBuf, amt);  /* pread */", 0]
    ],
    caption: "mmapSize가 0이면 이 갈래 전체가 죽은 코드가 된다 — 기본값이 0이다 (33장)."
  });
  bullets(s, [
    "mmap(2): 파일을 프로세스 주소공간에 붙인다 — 읽기가 memcpy가 된다",
    "시스템콜 횟수 감소 + 페이지 캐시 공유 — 그러나 관리 비용과 함정이 있다",
    "걸쳐 읽기(부분 매핑)도 처리 — 갈래가 3개로 늘어나는 이유",
    "기본은 안전한 쪽: DEFAULT_MMAP_SIZE=0 (실측 compile_options)"
  ], 8.45, 1.7, 4.28, 3.9, { fs: 13, gap: 9 });
  s.addNotes("mmap 시리즈 1/3. 17장 발췌에서 mmap 부분만 확대. '기본값이 꺼져 있다'는 사실이 가장 중요 — 왜인지는 33장.");
})();

(function () { // 32. mmap 읽기 ② — xFetch/xUnfetch
  const s = newSlide();
  chrome(s, { kicker: "심화 — mmap", title: "심화 — mmap 읽기 ② xFetch/xUnfetch (v3)", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 4.3, file: "src/os_unix.c : unixFetch() : 5711", fs: 12,
    lines: [
      ["static int unixFetch(sqlite3_file *fd, i64 iOff, int nAmt, void **pp){", 0],
      ["  *pp = 0;", 0],
      ["#if SQLITE_MAX_MMAP_SIZE>0", 0],
      ["  if( pFd->mmapSizeMax>0 ){   /* pFd 선언부 생략 */", 2],
      ["    ...", 2],
      ["    if( pFd->mmapSize >= (iOff+nAmt+nEofBuffer) ){", 1],
      ["      *pp = &((u8 *)pFd->pMapRegion)[iOff];", 0],
      ["      pFd->nFetchOut++;", 0],
      ["    }", 0],
      ["  }", 0],
      ["#endif", 0],
      ["  return SQLITE_OK;", 0],
      ["}", 0]
    ],
    caption: "*pp=0으로 반환해도 된다 — 그럼 코어는 조용히 xRead로 돌아간다 (선택 기능)."
  });
  bullets(s, [
    "io_methods v3(10장)의 정체 — 페이지 버퍼가 매핑을 '직접' 가리키게 하는 인터페이스",
    "복사 0회: pcache가 복사본을 갖는 대신 매핑 주소를 참조",
    "nEofBuffer 256바이트의 정체 — 손상된 파일에서 살짝 overread 해도 안전한 여유",
    "계약의 유연함: 실패해도 에러가 아니다 — '이번엔 못 준다'로 충분"
  ], 8.45, 1.7, 4.28, 4.5, { fs: 13, gap: 9 });
  s.addNotes("mmap 시리즈 2/3. v3 두 메서드가 왜 io_methods 뒤에 붙었는지 — 3.7.x대에 추가된 선택 가속 인터페이스. 256바이트 오버런 버퍼 주석 원문: \"in practice only a few bytes, but 256 is safe, round, number\".");
})();

(function () { // 33. mmap 읽기 ③ — 설정과 기본값
  const s = newSlide();
  chrome(s, { kicker: "심화 — mmap", title: "심화 — mmap 읽기 ③ 켜는 법과 기본값이 0인 이유", type: "T2 개념" });
  termCard(s, {
    x: M, y: 1.6, w: 7.3, h: 2.6, title: "terminal — 실측 (3.54.1 기본 빌드)", fs: 12.5,
    lines: [
      ["$ ./sqlite3 :memory: \"PRAGMA compile_options;\" | grep MMAP", 0],
      ["DEFAULT_MMAP_SIZE=0", 1],
      ["$ ./sqlite3 file.db \"PRAGMA mmap_size(268435456);\"", 0],
      ["$ # 이후 xRead 대신 xFetch가 매핑 주소를 돌려준다", 2]
    ]
  });
  bullets(s, [
    "기본값 0의 이유 ① 안전성 — 매핑 영역 잘림(truncate)은 SIGBUS로 죽는다: 에러 코드 반환이 불가능",
    "기본값 0의 이유 ② 이식성 — mmap의 세부 동작이 OS·파일시스템마다 다르다 (12주의 출발점으로 회귀)",
    "인터페이스 설계의 교훈: 이득이 있는 기능도 '기본 꺼짐 + 선택 켜기'로 제공한다",
    "서버 워크로드(읽기 많음)에서는 켜면 체감이 크다 — 그래서 존재하는 옵션"
  ], 8.15, 1.8, 4.58, 4.4, { fs: 13, gap: 9 });
  noteChip(s, M, 4.5, 7.3, "11주 WAL·오늘 mmap — '설정이 계층을 바꾼다'의 두 사례. 켜는 순간 io_methods의 다른 슬롯(v3)이 살아난다.");
  s.addNotes("mmap 시리즈 3/3 마무리. SIGBUS 문제가 결정적 — '에러를 반환할 수 없는 실패'는 C 인터페이스의 적. compile_options 실측 라인 사용.");
})();

(function () { // 34. sector size ①
  const s = newSlide();
  chrome(s, { kicker: "심화 — 섹터", title: "심화 — sector size ① 원자성의 가정", type: "T2 개념" });
  // 섹터 겹침 그림
  const bx = M, bw2 = 7.0;
  s.addText("DB 파일 — 4096B 섹터(실측 기본) 가정", { x: bx, y: 1.62, w: 7.0, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  for (var i = 0; i < 4; i++) {
    const x = bx + i * 1.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 2.0, w: 1.65, h: 0.55, rectRadius: 0.04, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.7 } });
    s.addText("섹터 " + (i + 1), { x: x, y: 2.0, w: 1.65, h: 0.55, align: "center", valign: "middle", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  }
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx + 0.1, y: 2.72, w: 1.6, h: 0.5, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 1 } });
  s.addText("페이지 쓰기\n(4096B)", { x: bx + 0.1, y: 2.72, w: 1.6, h: 0.5, align: "center", valign: "middle", fontSize: 9.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.0, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx + 1.75, y: 2.72, w: 2.2, h: 0.5, rectRadius: 0.04, fill: { color: "F6DCDA" }, line: { color: "D9635C", width: 1, dashType: "dash" } });
  s.addText("이웃 섹터 침범!", { x: bx + 1.75, y: 2.72, w: 2.2, h: 0.5, align: "center", valign: "middle", fontSize: 11, fontFace: KR, color: "9E241E", margin: 0 });
  bullets(s, [
    "저널의 전제(11주): '한 섹터 안의 쓰기는 모두 일어가나 모두 안 일어가나'",
    "그래서 페이지 크기 = 섹터 크기일 때 원자성 논증이 가장 단순해진다",
    "xSectorSize는 코어가 이 가정을 세우는 근거 — 4KB SSD 시대에 4096 반환이 관례",
    "실제 디스크 섹터와 다를 수 있다 — '약속된 값'이면 그만 (다음 장 코드)"
  ], M, 3.6, 12.1, 2.6, { fs: 14, gap: 9 });
  s.addNotes("섹터 시리즈 1/2. 그림은 '섹터 경계와 쓰기 단위가 어긋나면 원자성 논증이 무너짐' 직관화. 11주 저널 생성 규칙 회수.");
})();

(function () { // 35. sector size ②
  const s = newSlide();
  chrome(s, { kicker: "심화 — 섹터", title: "심화 — sector size ② 코드는 이렇게 짧다", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.5, h: 2.6, file: "src/os_unix.c : unixSectorSize() : 4461", fs: 12.5,
    lines: [
      ["static int unixSectorSize(sqlite3_file *id){", 0],
      ["  unixFile *pFd = (unixFile*)id;", 0],
      ["  setDeviceCharacteristics(pFd);", 2],
      ["  return pFd->sectorSize;", 1],
      ["}", 0]
    ],
    caption: "setDeviceCharacteristics()가 결정 — 못 얻으면 SQLITE_DEFAULT_SECTOR_SIZE(=4096)."
  });
  codeCard(s, {
    x: M, y: 4.72, w: 7.5, h: 1.6, file: "src/os_unix.c : 4373 (setDeviceCharacteristics 내부)", fs: 12,
    lines: [
      ["    pFd->sectorSize = SQLITE_DEFAULT_SECTOR_SIZE;", 1],
      ["    ...   /*ioctl 시도 후에도 모르면 기본값 유지 */", 2]
    ],
    caption: "컴파일 기본값 실측: PRAGMA compile_options → DEFAULT_SECTOR_SIZE=4096."
  });
  bullets(s, [
    "'물어보고, 모르면 약속한다' — ioctl(BLKSSZGET) 성공 시 실측값, 실패 시 4096",
    "io_methods에서 가장 짧은 메서드 후보 — 그러나 11주 원자성 논증의 기반",
    "결과는 캐시(sectorSize 필드) — 매번 ioctl하지 않는다",
    "xDeviceCharacteristics와 세트로 호출된다 (38장)"
  ], 8.35, 1.7, 4.38, 4.6, { fs: 13, gap: 9 });
  s.addNotes("섹터 시리즈 2/2. 짧은 코드지만 '가정을 세우는 함수'라는 위상. 4461행 원문 + 4373행 기본값 대입.");
})();

(function () { // 36. FCNTL ①
  const s = newSlide();
  chrome(s, { kicker: "심화 — file control", title: "심화 — xFileControl ① 잡담 통로와 대표 opcode", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.2, h: 2.35, file: "src/os.c : sqlite3OsFileControl()", fs: 12.5,
    lines: [
      ["int sqlite3OsFileControl(sqlite3_file *id, int op, void *pArg){", 0],
      ["  if( id->pMethods==0 ) return SQLITE_NOTFOUND;", 1],
      ["  ...", 2],
      ["  return id->pMethods->xFileControl(id, op, pArg);", 0],
      ["}", 0]
    ],
    caption: "래퍼도 같은 패턴 — op 정수 하나가 '주제', pArg가 인자 봉투."
  });
  const ops = [
    ["SQLITE_FCNTL_SIZE_HINT", "이 파일 이만큼 커질 예정 — 공간 미리 잡기"],
    ["SQLITE_FCNTL_CHUNK_SIZE", "늘림·줄임을 이 단위로 — 단편화 완화"],
    ["SQLITE_FCNTL_PERSIST_WAL", "닫을 때 -wal을 지울까 (쉘 배치 최적화)"],
    ["SQLITE_FCNTL_MMAP_SIZE", "mmap 상한 — 코어↔VFS 협상 (37장 실측)"],
    ["SQLITE_FCNTL_PRAGMA", "PRAGMA를 VFS가 직접 처리하는 비상구"],
    ["SQLITE_FCNTL_BUSYHANDLER", "바쁠 때 콜백 등록 — VFS가 호출한다"]
  ];
  ops.forEach(function (o, i) {
    const x = M + (i % 2) * 6.2, y = 4.42 + Math.floor(i / 2) * 0.82;
    card(s, x, y, 5.93, 0.7, C.tint2, C.lineC);
    s.addText(o[0], { x: x + 0.18, y: y + 0.07, w: 5.6, h: 0.28, fontSize: 12, bold: true, fontFace: MONO, color: VFSC, margin: 0 });
    s.addText(o[1], { x: x + 0.18, y: y + 0.36, w: 5.6, h: 0.28, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  card(s, 8.0, 1.5, 4.73, 2.35, C.accSoft, C.acc);
  s.addText("왜 io_methods에 있나", { x: 8.2, y: 1.62, w: 4.3, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("자료를 '파일 서술자'에 붙여야 하는 명령들 — 표준 메서드로 만들긴 과한 것들.\nNOTFOUND 반환 = \"이 VFS는 그 주제 모른다\" (37장 실측)", { x: 8.2, y: 1.94, w: 4.35, h: 1.8, fontSize: 12, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("FCNTL 시리즈 1/2. opcode 원본 목록은 sqlite3.h 880~1000행대. PRAGMA 비상구가 재밌는 포인트 — VFS가 pragma를 처리할 수도.");
})();

(function () { // 37. FCNTL ② — 실측
  const s = newSlide();
  chrome(s, { kicker: "심화 — file control", title: "심화 — xFileControl ② 실측 로그로 보는 잡담", type: "T6 관찰" });
  termCard(s, {
    x: M, y: 1.6, w: 7.5, h: 4.3, title: "terminal — vfstrace 실측 발췌", fs: 12,
    lines: [
      ["$ grep xFileControl /tmp/w12.log", 0],
      ["trace.xFileControl(w12.db,MMAP_SIZE,0) -> SQLITE_OK, 0", 1],
      ["trace.xFileControl(w12.db,BUSYHANDLER) -> SQLITE_NOTFOUND", 0],
      ["trace.xFileControl(w12.db,PDB) -> SQLITE_NOTFOUND", 0],
      ["trace.xFileControl(w12.db,HAS_MOVED) -> SQLITE_OK, 0", 0],
      ["", 2],
      ["$ grep -c xFileControl /tmp/w12.log", 0],
      ["7", 1]
    ]
  });
  bullets(s, [
    "MMAP_SIZE 협상 — 코어가 물어보고 VFS가 답한다 (33장과 연결)",
    "NOTFOUND 2건의 의미 — unix VFS는 그 기능 없음, 코어는 조용히 Plan B",
    "HAS_MOVED — 파일이 rename·move 됐나 검사 (저널 파일 찾기에 필요)",
    "SELECT 하나에 잡담 7번 — I/O만큼 잦은 제어 흐름"
  ], 8.35, 1.8, 4.38, 4.3, { fs: 13, gap: 9 });
  noteChip(s, M, 6.15, 7.5, "관찰 포인트: NOTFOUND가 에러가 아니다 — '모른다'고 답하는 것도 정상 응답. 계약의 3값: OK / NOTFOUND / 진짜 오류.");
  s.addNotes("FCNTL 시리즈 2/2 — 실측 로그로 마무리. NOTFOUND가 정상 응답이라는 설계가 인상 포인트. grep -c 7은 실측값.");
})();

(function () { // 38. xDeviceCharacteristics
  const s = newSlide();
  chrome(s, { kicker: "심화 — IOCAP", title: "심화 — xDeviceCharacteristics: 0x9000 해부", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.5, h: 2.9, file: "src/sqlite.h.in : SQLITE_IOCAP 비트 (발췌)", fs: 12.5,
    lines: [
      ["#define SQLITE_IOCAP_ATOMIC      0x00000001", 2],
      ["#define SQLITE_IOCAP_SEQUENTIAL  0x00000400", 2],
      ["#define SQLITE_IOCAP_UNDELETABLE_WHEN_OPEN  0x00000800", 2],
      ["#define SQLITE_IOCAP_POWERSAFE_OVERWRITE    0x00001000", 1],
      ["#define SQLITE_IOCAP_BATCH_ATOMIC  0x00004000", 2],
      ["#define SQLITE_IOCAP_SUBPAGE_READ   0x00008000", 1]
    ],
    caption: "실측 로그의 0x00009000 = 0x1000 | 0x8000 두 비트."
  });
  const bits = [
    ["POWERSAFE_OVERWRITE (0x1000)", "정전 직전 쓰기가 '부분적으로' 남지 않는다고 선언 — 최신 플래시 저장장치의 보증", true],
    ["SUBPAGE_READ (0x8000)", "페이지보다 작은 읽기도 OK — 10주 오버플로·부분 페이지 최적화의 근거", true],
    ["BATCH_ATOMIC (0x4000)", "한 묶음 쓰기가 원자적 — ioctl으로 지원 확인 시 저널을 건너뛰는 대형 최적화", false]
  ];
  bits.forEach(function (b, i) {
    const y = 4.96 + i * 0.72;
    card(s, M, y, 7.5, 0.62, b[2] ? C.accSoft : C.tint2, b[2] ? C.acc : C.lineC);
    s.addText(b[0], { x: M + 0.18, y: y + 0.05, w: 7.1, h: 0.26, fontSize: 12, bold: true, fontFace: MONO, color: b[2] ? "7A4A05" : VFSC, margin: 0 });
    s.addText(b[1], { x: M + 0.18, y: y + 0.32, w: 7.1, h: 0.26, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  card(s, 8.35, 1.5, 4.38, 4.9, C.tint, C.lineC);
  s.addText("VFS가 하는 약속의 언어", { x: 8.55, y: 1.66, w: 4.0, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("코어는 묻는다: \"네 장치는 무엇을 보증하나?\"\nVFS는 비트로 답한다: 0x9000\n\n그러면 코어가 전략을 바꾼다:\n— POWERSAFE_OVERWRITE면 저널 동작 일부 생략\n— BATCH_ATOMIC이면 커밋 경로 자체 교체\n\n장치 특성이 '성능 튜닝 인자'가 아니라\n'정확성 논증의 전제' — 11주 불변식과 같은 층위", { x: 8.55, y: 2.04, w: 4.05, h: 4.2, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.28, margin: 0 });
  s.addNotes("실측 0x9000의 두 비트 해부. 비트 플래그 = 계약 언어. BATCH_ATOMIC은 스토리지 ioctl 지원 시에만 — 정직한 성능 계단.");
})();

(function () { // 39. xRandomness·xSleep·xCurrentTime
  const s = newSlide();
  chrome(s, { kicker: "심화 — 잡동사니", title: "심화 — 파일시스템 아닌 것들이 VFS에 있는 이유", type: "T2 개념" });
  const trio = [
    ["xRandomness(nByte, zOut)", "PRNG 시드 바이트를 달라", "8주 회수: sqlite3_randomness의 첫 시드가 여기서 — 전역 PRNG 초기화. os_unix.c는 /dev/urandom을 연다"],
    ["xSleep(microseconds)", "지정 마이크로초 재우기", "busy 대기의 물리적 단위 — 11주 busy_timeout의 딜레이가 결국 이 함수. osUnix.c는 nanosleep"],
    ["xCurrentTime / ...Int64", "줄리안 데이 반환", "current_time·current_date SQL 함수의 원천. Int64는 밀리초 정수 — v2에서 추가, 있으면 코어가 이걸 쓴다"]
  ];
  trio.forEach(function (t, i) {
    const y = 1.6 + i * 1.5;
    card(s, M, y, W - 2 * M, 1.32, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(t[0], { x: M + 0.26, y: y + 0.12, w: 11.6, h: 0.34, fontSize: 14, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : VFSC, margin: 0 });
    s.addText(t[1], { x: M + 0.26, y: y + 0.48, w: 3.6, h: 0.7, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: M + 4.1, y: y + 0.46, w: 7.8, h: 0.78, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 6.28, W - 2 * M, "헤더 주석 원문: \"not strictly a part of the filesystem, but included for completeness\" — OS 추상화의 '남는 서랍'까지 표가 흡수한다.");
  s.addNotes("8주 PRNG 시드의 출처 회수가 포인트. 12주가 끝나면 8주·11주의 떠 있는 질문 몇 개가 여기서 닫힌다.");
})();

(function () { // 40. robust_open
  const s = newSlide();
  chrome(s, { kicker: "심화 — 견고성", title: "심화 — robust_open: 시스템콜도 믿지 않는다", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 4.15, file: "src/os_unix.c : robust_open() : 834", fs: 12,
    lines: [
      ["static int robust_open(const char *z, int f, mode_t m){", 0],
      ["  int fd;", 0],
      ["  mode_t m2 = m ? m : SQLITE_DEFAULT_FILE_PERMISSIONS;", 0],
      ["  while(1){", 0],
      ["#if defined(O_CLOEXEC)", 2],
      ["    fd = osOpen(z,f|O_CLOEXEC,m2);", 1],
      ["#endif", 2],
      ["    if( fd<0 ){", 0],
      ["      if( errno==EINTR ) continue;   /* 끊겼으면 다시 */", 1],
      ["      break;", 0],
      ["    }", 0],
      ["  }", 0],
      ["  return fd;   /* fd<3 차단·재시도 처리는 생략 발췌 */", 2],
      ["}", 0]
    ],
    caption: "osOpen = aSyscall[0] 테이블 경유 (다음 장과 짝). #else 갈래(O_CLOEXEC 없음)도 생략."
  });
  bullets(s, [
    "EINTR: 시그널에 끊긴 시스템콜 — 재시도가 관용 (POSIX 만성 질환)",
    "O_CLOEXEC: fork+exec 후 우연히 열려 있는 fd 새는 것 방지",
    "fd 0·1·2 차단 — 표준입출력을 DB 파일로 바꿔버리는 사고 예방",
    "시스템콜 래퍼의 3계명: 끊김 재시도 · 권한 기본값 · 낮은 fd 거르기"
  ], 8.45, 1.7, 4.28, 4.3, { fs: 13, gap: 9 });
  s.addNotes("834행. 'robust_' 접두사 관롘. 시스템콜 하나에도 이만한 방어 — SQLite가 '어디서나 돌아가는' 진짜 이유는 이런 곳에.");
})();

(function () { // 41. xFullPathname & MAX_PATHNAME
  const s = newSlide();
  chrome(s, { kicker: "심화 — 경로", title: "심화 — xFullPathname과 MAX_PATHNAME", type: "T2 개념" });
  termCard(s, {
    x: M, y: 1.6, w: 7.5, h: 2.9, title: "terminal — vfstrace 실측", fs: 12,
    lines: [
      ["$ ./sqlite3 -vfstrace /tmp/w12.db \"SELECT 1;\" 2>&1 | head -3", 0],
      ["trace.enabled_for(\"unix\")", 1],
      ["trace.xFullPathname(\"w12.db\") -> SQLITE_OK, out=\"/tmp/w12.db\"", 1],
      ["trace.xOpen(w12.db,flags=0x106) -> SQLITE_OK, outFlags=0x106", 0],
      ["", 2],
      ["$ # 상대경로 w12.db → 절대경로 /tmp/w12.db 변환 목격", 2]
    ]
  });
  codeCard(s, {
    x: M, y: 4.75, w: 7.5, h: 1.5, file: "src/os_unix.c : 180", fs: 12.5,
    lines: [
      ["#define MAX_PATHNAME 512", 1],
      ["/* → mxPathname으로 노출 — 코어는 zOut[mxPathname+1] 보장 */", 2]
    ],
    caption: "버퍼 크기 계약: 8장 관리 필드와 정확히 여기서 만난다."
  });
  bullets(s, [
    "왜 VFS의 몫인가 — '절대 경로'의 정의가 OS마다 다르다 (드라이브 문자·대소문자·UNC)",
    "unix 구현: getcwd + 이어붙이기 — lockbydotfile 등 이름 기반 기능의 기초",
    "mxPathname이 짧으면 URI·경로 처리 전체가 실패 — 8장의 '왜 먼저인가' 회수",
    "층이 낮을수록 사소해 보이는 것이 계약이 된다"
  ], 8.35, 1.8, 4.38, 4.3, { fs: 13, gap: 9 });
  s.addNotes("실측 변환 목격이 포인트. 512 제한이 실제로 문제된 사례 — 긴 경로 + URI 파라미터. 8장 szOsFile·mxPathname 질문의 닫는 괄호.");
})();

(function () { // 42. os_unix.c 지형도
  const s = newSlide();
  chrome(s, { kicker: "심화 — 지형도", title: "심화 — os_unix.c 8,589줄의 지형도", type: "T4 구조" });
  const secs = [
    ["① 시스템콜 테이블", "~600", "aSyscall[] — open·read·fcntl을 함수 포인터로 (robust_* 도우미 포함)", "40장"],
    ["② 파일 ID·inode", "1190~1360", "POSIX 락 주석 + unixInodeInfo — 오늘의 20~21장", "21장"],
    ["③ 락 상태 머신", "1360~2360", "unixLock·unixUnlock·findLockInfo — 바이트 락의 실체", "23장"],
    ["④ io_methods 구현", "3400~4900", "seekAndRead/Write·unixRead/Write/Sync/Truncate·sector", "17~19장"],
    ["⑤ shm (WAL)", "4900~5800", "unixShmMap·unixShmLock — -shm 파일 32KB의 세계", "62장"],
    ["⑥ VFS 조립·등록", "5800~8589", "unixOpen·UNIXVFS 매크로·aVfs 배열·sqlite3_os_init", "15~16장"]
  ];
  secs.forEach(function (sec, i) {
    const x = M + (i % 3) * 4.15, y = 1.6 + Math.floor(i / 3) * 1.72;
    card(s, x, y, 3.95, 1.55, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(sec[0] + "  · " + sec[1], { x: x + 0.2, y: y + 0.12, w: 3.55, h: 0.3, fontSize: 12.5, bold: true, fontFace: MONO, color: i === 3 ? "7A4A05" : VFSC, margin: 0 });
    s.addText(sec[2], { x: x + 0.2, y: y + 0.46, w: 3.55, h: 0.75, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText("→ " + sec[3], { x: x + 0.2, y: y + 1.24, w: 3.55, h: 0.26, fontSize: 10.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 5.15, W - 2 * M, "전 파일이 ============== 구분 주석으로 6~7개 구획 — btree.c·pager.c 머리 주석과 함께 '주석이 목차'인 파일. 정독 과제의 출발점.");
  s.addNotes("wc -l 실측 8,589줄. 코어에서 가장 긴 파일 축에 속한다. 구획 경계는 실제 ==== 주석 라인 기준 대략값 — 리허설에서 재확인.");
})();

// ============================================================ T6 시연 (43~51)
(function () { // 43. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 목표 — 변경 4호: 모든 I/O를 로그로", type: "T6 시연" });
  const goals = [
    ["01", "바닥 실증", "3주 gdb 스택의 unixRead를\nvfstrace 로그에서 목격"],
    ["02", "헤더·페이지", "xRead(n=100) = 헤더,\nxRead(n=4096) = 페이지 — 10주 대응"],
    ["03", "xSync 세기", "COMMIT 한 번의 sync 수 —\n11주 예고의 실측 마무리"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.85, h = 3.0;
    card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.85, fontSize: 46, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.2, w: w - 0.56, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.68, w: w - 0.5, h: 1.1, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.35, W - 2 * M, "장비: ../sqlite/sqlite3 (3.54.1 기본 빌드 — vfstrace 포함) + /tmp/w12.db (수업 전 생성) + grep. 로그 필터는 71장.");
  s.addNotes("변경 시연 4호이자 마지막. '빌드 플래그형'으로 계획했으나 3.54.1에선 쉘 옵션으로 충분(44장) — 정직하게 기록. 43→44 준비 → 45 명령 → 46~47 기대 출력 → 48~49 관찰 → 50 질문 → 51 정리.");
})();

(function () { // 44. 시연 준비
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "준비 — 3.54.1 쉘은 이미 vfstrace를 품고 있다", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.6, h: 3.5, title: "terminal — 수업 전 완료·검증", fs: 12,
    lines: [
      ["$ cd ../sqlite && ./sqlite3 --version", 0],
      ["3.54.1 2026-10-16 14:45:20 555e07ef...", 1],
      ["$ grep -n vfstrace src/shell.c.in | head -3", 0],
      ["313:INCLUDE ../ext/misc/vfstrace.c", 1],
      ["14376:    }else if( cli_strcmp(z,\"-vfstrace\")==0 ){", 0],
      ["14517:    vfstrace_register(\"trace\",0,vfstraceOut, &data, 1);", 1],
      ["$ ./sqlite3 -vfstrace :memory: \"SELECT 1;\" | head -2", 0],
      ["trace.enabled_for(\"unix\")", 1]
    ]
  });
  bullets(s, [
    "별도 빌드 플래그 불필요 — 기본 ./configure && make 쉘에 포함 (shell.c.in:313 INCLUDE)",
    "구버전 문서의 '-DSQLITE_ENABLE_VFSTRACE 별도 빌드'는 이 버전에 해당 없음",
    "/tmp/w12.db는 10주와 같은 모양: t(a INTEGER PRIMARY KEY, b TEXT) + (1,'hello') — 결정적",
    "vfstrace_register(\"trace\", ...) — makeDefault=1로 등록 → 열기마다 'trace'가 가로챈다"
  ], 8.45, 1.75, 4.28, 3.8, { fs: 12.5, gap: 8 });
  noteChip(s, M, 5.25, 7.6, "빌드 방법은 리허설에서 최종 확정할 사항(계획서 제작 메모) — 이 덱 기준 실측: 기본 빌드 + 쉘 옵션으로 충분.");
  s.addNotes("리허설 확정 항목 명시(계획서 제작 메모 지시): 44장과 55장 버전 노트에 기록. grep 행번호는 3.54.1 실측 — 다음 학기 갱신 절차 대상.");
})();

(function () { // 45. 시연 명령
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "명령 — 읽기 추적과 카운트", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: W - 2 * M, h: 4.0, title: "terminal — 실행 순서", fs: 12.5,
    lines: [
      ["$ ./sqlite3 /tmp/w12.db \"CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 0],
      ["   INSERT INTO t VALUES (1,'hello');\"          # 수업 전 준비(결정적)", 2],
      ["$ ./sqlite3 -vfstrace /tmp/w12.db \"SELECT b FROM t WHERE a=1;\" | tee /tmp/w12.log", 1],
      ["hello", 1],
      ["$ wc -l /tmp/w12.log", 0],
      ["32 /tmp/w12.log", 1],
      ["$ grep xRead /tmp/w12.log", 0],
      ["trace.xRead(w12.db,n=100,ofst=0) -> SQLITE_OK", 1],
      ["trace.xRead(w12.db,n=4096,ofst=0) -> SQLITE_OK", 1],
      ["trace.xRead(w12.db,n=16,ofst=24) -> SQLITE_OK", 1],
      ["trace.xRead(w12.db,n=4096,ofst=4096) -> SQLITE_OK", 1],
      ["$ grep -c xSync /tmp/w12.log ; grep -c xWrite /tmp/w12.log", 0],
      ["0", 1],
      ["0        # 읽기만 했다 — 쓰기·sync는 없다 (49장에서 쓰기로 반전)", 2]
    ]
  });
  bullets(s, [
    "관찰 스크립트: wc → grep xRead → 카운트 2개 — 미리 칠해 둔 명령 4줄이면 충분",
    "로그가 화면을 넘기 전에 tee로 저장 — 필터는 저장본에 (71장 대비)"
  ], M, 5.75, W - 2 * M, 1.1, { fs: 13.5, gap: 7 });
  s.addNotes("전 실측 출력(32행·grep 결과 그대로). '읽기엔 sync가 없다'가 49장 반전의 복선. 명령은 큐시트대로 — 오타 여지 없음.");
})();

(function () { // 46. 기대 출력 ①
  const s = newSlide();
  chrome(s, { kicker: "시연 — 배포용", title: "기대 출력 ① — 열기부터 헤더 읽기까지", type: "T6 시연" });
  termCard(s, { x: M, y: 1.45, w: W - 2 * M, h: 2.75, title: "vfstrace 실측 — /tmp/w12.log 앞부분", fs: 12, lines: LOG.open3 });
  const notes3 = [
    ["enabled_for(\"unix\")", "shim이 원본 unix를 감쌌다 — 26장 등록의 결과"],
    ["flags=0x106", "0x2 READWRITE | 0x4 CREATE | 0x100 MAIN_DB — 16장 변환표 회수"],
    ["0x00009000", "IOCAP 비트 — POWERSAFE_OVERWRITE|SUBPAGE_READ (38장)"],
    ["n=100,ofst=0", "파일 헤더 전체 100바이트 — 10주 hexdump 첫 6줄과 같은 바이트!"]
  ];
  const cw3 = (W - 2 * M - 0.6) / 3;
  notes3.forEach(function (n, i) {
    const x = M + (i % 3) * (cw3 + 0.3), y = 4.4 + Math.floor(i / 3) * 1.0;
    card(s, x, y, cw3, 0.9, C.tint2, C.lineC);
    s.addText(n[0], { x: x + 0.16, y: y + 0.06, w: cw3 - 0.32, h: 0.28, fontSize: 12, bold: true, fontFace: MONO, color: C.acc, margin: 0 });
    s.addText(n[1], { x: x + 0.16, y: y + 0.34, w: cw3 - 0.32, h: 0.5, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.05, margin: 0 });
  });
  noteChip(s, M, 6.45, W - 2 * M, "클라이맥스 연결: 3주 스택의 'prepare 직후 첫 읽기'가 바로 이 xRead(n=100) — 헤더를 읽어야 페이지 크기를 알 수 있다.");
  s.addNotes("배포판 1/2. 발표자: 빈 DB라면 이 첫 읽기가 SHORT_READ(17장 계약) — 수업 DB는 이미 채워져 SQLITE_OK. flags 비트 해석을 현장에서.");
})();

(function () { // 47. 기대 출력 ②
  const s = newSlide();
  chrome(s, { kicker: "시연 — 배포용", title: "기대 출력 ② — 페이지 단위 읽기 실증", type: "T6 시연" });
  termCard(s, { x: M, y: 1.45, w: W - 2 * M, h: 2.45, title: "vfstrace 실측 — grep xRead 결과 전체", fs: 12.5, lines: LOG.reads });
  const notes3 = [
    ["n=4096, ofst=0", "페이지 1(sqlite_schema) — 10주 48장 hexdump와 동일 페이지"],
    ["n=16, ofst=24", "변경 카운터 검사 — 11주 64장 '남의 커밋 감지'의 물리적 실체"],
    ["n=4096, ofst=4096", "페이지 2(t의 루트) — rowid=1 찾아 'hello' 반환 (3주 쿼리!)"]
  ];
  const cw3 = (W - 2 * M - 0.6) / 3;
  notes3.forEach(function (n, i) {
    const x = M + i * (cw3 + 0.3), y = 4.1;
    card(s, x, y, cw3, 1.25, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(n[0], { x: x + 0.16, y: y + 0.1, w: cw3 - 0.32, h: 0.3, fontSize: 12, bold: true, fontFace: MONO, color: C.acc, margin: 0 });
    s.addText(n[1], { x: x + 0.16, y: y + 0.44, w: cw3 - 0.32, h: 0.75, fontSize: 11.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
  });
  noteChip(s, M, 5.6, W - 2 * M, "읽기 4번 = 헤더 1 + 페이지 2 + 버전 검사 1 — 페이지 크기 4096이 '약속이 아니라 관측'임이 로그로 증명된다.");
  s.addNotes("배포판 2/2. '읽기 4번의 각각이 어느 주의 발췌인가'를 묻는 게 발표자 몫 — 10주·11주·3주가 한 로그에. WHERE a=1이 rowid 직행이므로 페이지 2 한 번으로 끝(9주 회수).");
})();

(function () { // 48. 관찰 ①
  const s = newSlide();
  chrome(s, { kicker: "시연 — 관찰", title: "관찰 ① — 로그 순서 = 3주 스택 순서", type: "T6 시연" });
  const pairs = [
    ["sqlite3PagerGet", "pager.c ⑦ — 11주 13장", "xLock(SHARED) 후 xRead", "읽기 전에 락부터"],
    ["readDbPage", "pager.c ⑦ — 11주 15장", "xRead(n=4096,ofst=...)", "캐시 미스만 내려온다"],
    ["unixRead", "os_unix.c ⑧ — 오늘 17장", "trace.xRead(...) 로그 행", "shim이 목격한 같은 순간"]
  ];
  pairs.forEach(function (pr, i) {
    const y = 1.7 + i * 1.3;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 4.6, h: 1.1, rectRadius: 0.05, fill: { color: C.tint }, line: { color: PGC, width: 1 } });
    s.addText(pr[0], { x: M + 0.2, y: y + 0.12, w: 4.2, h: 0.34, fontSize: 14, bold: true, fontFace: MONO, color: PGC, margin: 0 });
    s.addText(pr[1], { x: M + 0.2, y: y + 0.52, w: 4.2, h: 0.44, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
    arrowR(s, M + 4.72, y + 0.55, 0.55);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 5.45, y: y, w: 4.6, h: 1.1, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 1 } });
    s.addText(pr[2], { x: M + 5.65, y: y + 0.12, w: 4.2, h: 0.34, fontSize: 13, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
    s.addText(pr[3], { x: M + 5.65, y: y + 0.52, w: 4.2, h: 0.44, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  card(s, 10.95, 1.7, 1.78, 3.7, C.tint2, C.lineC);
  s.addText("29장 그림\n실증 완료", { x: 10.95, y: 2.6, w: 1.78, h: 1.0, align: "center", fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("위·아래 뷰가\n같은 사건을\n본다", { x: 10.95, y: 3.7, w: 1.78, h: 1.2, align: "center", fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  noteChip(s, M, 5.75, W - 2 * M, "종합: gdb(3주)는 '누가 누구를 부르나', vfstrace(오늘)는 '무슨 I/O가 일어나나' — 둘을 겹치면 8계층 완주가 한 장에.");
  s.addNotes("관찰 1/2. 29장 클라이맥스의 시연 판. 매핑 3쌍을 현장에서 로그에 형광펜으로 칠하게 하는 구성.");
})();

(function () { // 49. 관찰 ② — xSync 세기
  const s = newSlide();
  chrome(s, { kicker: "시연 — 관찰", title: "관찰 ② — COMMIT 한 번의 xSync 수", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.4, h: 3.6, title: "terminal — 쓰기 트랜잭션 실측", fs: 12,
    lines: [
      ["$ ./sqlite3 /tmp/w12c.db \"CREATE TABLE t(a INT KEY PRIMARY);\"", 2],
      ["$ ./sqlite3 -vfstrace /tmp/w12c.db \"INSERT INTO t VALUES(42); \\", 0],
      ["  COMMIT;\" | tee /tmp/w12c.log >/dev/null", 0],
      ["$ grep -c xSync /tmp/w12c.log", 0],
      ["3", 1],
      ["$ grep xSync /tmp/w12c.log", 0],
      ["trace.xSync(w12c.db-journal,FULL) -> 0", 1],
      ["trace.xSync(w12c.db-journal,FULL) -> 0", 1],
      ["trace.xSync(w12c.db,FULL) -> 0", 1]
    ]
  });
  card(s, 8.25, 1.5, 4.48, 3.6, C.accSoft, C.acc);
  s.addText("11주 34장 예고 회수", { x: 8.45, y: 1.66, w: 4.1, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addText("예고했던 값: \"저널 sync + DB sync\"\n실측: 저널 2회 + DB 1회 = 3회\n\n— 저널은 헤더 sync와\n  내용 sync가 분리되어 있다\n  (11주 24장의 두 번째 관문)\n\n기본 synchronous=FULL 기준.\nWAL로 바꾸면 과제(50장 ①)", { x: 8.45, y: 2.0, w: 4.12, h: 3.0, fontSize: 12, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.25, margin: 0 });
  noteChip(s, M, 5.35, W - 2 * M, "읽기는 xSync 0회(45장) — sync는 '쓰기 트랜잭션의 관문'이라는 11주 결론이 카운트로 확정된다. -> 0은 vfstrace의 rc==SQLITE_OK 표기.");
  s.addNotes("관찰 2/2. 11주 예고의 정밀화 — 2회가 아니라 3회. 어느 두 개가 같은 파일(저널)인지 grep 결과에서 읽어내는 게 관찰 포인트.");
})();

(function () { // 50. 돌아와서 질문
  const s = newSlide();
  chrome(s, { kicker: "시연 — 질문", title: "돌아와서 — 두 가지 질문", type: "T6 시연" });
  const qs = [
    ["질문 ①", "로그에서 WAL 프레임 쓰기를 찾을 수 있나?", [
      "journal_mode=WAL로 바꾸고 다시 추적하면 — xWrite(w12.db-wal, ofst=..., n=4120) 형태의 행",
      "프레임 = 페이지 4096 + 헤더 24 — 11주 27장 숫자가 n 값으로 보인다",
      "정답은 '있다' — 과제(69장)로: 내 쿼리의 WAL 프레임 수 세기"
    ]],
    ["질문 ②", "vfstrace는 정확히 어느 계층에 끼었나?", [
      "⑧ 내부 shim — 등록 테이블(vfsList)의 머리만 바꿨다 (26장 겹침도)",
      "⑦ Pager의 코드는 한 글자도 안 바뀜 — sqlite3OsRead가 그대로 trace를 호출",
      "정답은 '⑧ 안' — 계층 추가가 아니라 구현 교체"
    ]]
  ];
  qs.forEach(function (q, i) {
    const x = M + i * 6.2;
    card(s, x, 1.6, 5.93, 4.6, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: x + 0.26, y: 1.78, w: 2, h: 0.32, fontSize: 12.5, bold: true, fontFace: KR, color: i === 1 ? C.acc : C.pri, charSpacing: 2, margin: 0 });
    s.addText(q[1], { x: x + 0.26, y: 2.14, w: 5.4, h: 0.72, fontSize: 15, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
    s.addText(q[2].map(function (t) { return { text: t, options: { bullet: bu(), breakLine: true } }; }),
      { x: x + 0.26, y: 3.0, w: 5.45, h: 3.0, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "top", paraSpaceAfter: 9, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addNotes("질문 2개를 먼저 열어두고 3~5분 토론. ①은 과제로 이어지고 ②는 51장 정리의 복선 — '계층이 아니라 슬롯'이라는 말로 닫는다.");
})();

(function () { // 51. 시연 정리
  const s = newSlide();
  chrome(s, { kicker: "시연 — 정리", title: "시연 정리 — 테이블만 바꿔 끼웠다", type: "T6 시연" });
  card(s, M, 1.6, W - 2 * M, 1.5, C.tint, C.lineC);
  s.addText("오늘의 변경 4호 — 무엇을 바꿨나?", { x: M + 0.26, y: 1.74, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("소스 코드 수정 0줄 · 빌드 플래그 0개 — 쉘 옵션 -vfstrace 하나(vfstrace_register 호출)로\n코어가 보는 파일 I/O의 세계가 통째로 관찰 가능한 세계로 바뀌었다.", { x: M + 0.26, y: 2.08, w: 11.6, h: 0.9, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  const exts = [
    ["변경 1호 (4주)", "키워드 +1", "tokenize.c"],
    ["변경 2호 (5주)", "문법 +1", "parse.y"],
    ["변경 3호 (8주)", "함수 +1", "func.c"],
    ["변경 4호 (오늘)", "구현 교체", "VFS 등록"]
  ];
  exts.forEach(function (e, i) {
    const x = M + i * 3.08;
    card(s, x, 3.4, 2.88, 1.15, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(e[0], { x: x + 0.18, y: 3.52, w: 2.5, h: 0.28, fontSize: 11.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(e[1], { x: x + 0.18, y: 3.82, w: 2.5, h: 0.36, fontSize: 14.5, bold: true, fontFace: KR, color: i === 3 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(e[2], { x: x + 0.18, y: 4.2, w: 2.5, h: 0.26, fontSize: 10.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "네 변경의 공통점: '이미 열려 있는 슬롯에 무언가를 끼웠다' — 슬롯이 먼저다, 코드가 나중이다",
    "15주 3대 확장점(함수·VFS·vtab) 중 둘째 완주 — 셋째는 다음 주",
    "관찰·파괴·보호 — 같은 슬롯에 끼우는 것은 로그만이 아니다 (28장)"
  ], M, 4.85, 12.1, 1.8, { fs: 14, gap: 8 });
  s.addNotes("변경 시연 4부작의 피날레. '빌드 플래그형' 계획이었으나 실측상 쉘 옵션이면 충분했다는 정직 기록 포함(55장).");
})();

// ============================================================ T7 정리 (52~55)
(function () { // 52. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [
    ["OS 의존 코드 = 포인터 테이블 2개 뒤", "sqlite3_vfs(시스템) · sqlite3_io_methods(열린 파일) — 메서드 16 + 18 실측 (7~10장)"],
    ["shim으로 무엇이든 끼운다", "vfstrace(관찰) · test_vfs(파괴) · 암호화(보호) — 코드 수정 0줄 (24~28장)"],
    ["3주 스택의 바닥 = pread(2) 한 줄", "xRead(n=100)=헤더 · xRead(n=4096)=페이지 — 위·아래 뷰 일치 (29·46~48장)"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.6;
    card(s, M, y, 12.13, 1.42, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.3, y: y + 0.18, w: 1.0, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.5, y: y + 0.2, w: 10.4, h: 0.46, fontSize: 19, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.5, y: y + 0.72, w: 10.4, h: 0.6, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("계획서 3문장 + 실측 근거 괄호. 3번 문장은 시연 직후라 기억이 생생할 때 — 29장 그림을 다시 보여주며 마무리.");
})();

(function () { // 53. 다음 주 예고
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "다음 주 예고 — 13주: 중간 계층의 플러그인", type: "T7 정리" });
  card(s, M, 1.7, 12.13, 1.65, C.tint, C.lineC);
  s.addText("오늘의 그림이 위로 옮겨 간다", { x: M + 0.26, y: 1.86, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("가상 테이블(vtab) — sqlite3_module이라는 함수 포인터 테이블을 ④/⑤ 사이에 끼운다.\n오늘 VFS가 '아래쪽 플러그인'이면 13주는 '중간쪽 플러그인' — 같은 아이디어, 다른 계층.", { x: M + 0.26, y: 2.2, w: 11.6, h: 1.05, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  bullets(s, [
    "13주 예고 ①: sqlite3_create_module — 이름+메서드 테이블 등록 (오늘 vfs_register와 같은 패턴)",
    "13주 예고 ②: generate_series로 직접 따라가는 커서 — xFilter·xNext가 OP_V*로 치환되는 실행",
    "13주 예고 ③: 확장점 3종 지도(함수·VFS·vtab)의 초안 — 15주에 완성판",
    "미리 볼 거리: .readfile 같은 쉘 확장이 vtab로 되어 있는지 둘러보기 (.tables에서 가상 테이블 찾기)"
  ], M, 3.7, 12.1, 2.6, { fs: 14, gap: 9 });
  s.addNotes("7장 시리즈 판 2/3 예고. sqlite3_module도 iVersion 확장 — 오늘 10장 패턴 3연속. '옆 계층' 개념 전환 강조.");
})();

(function () { // 54. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 3가지", type: "T7 정리" });
  const its = [
    ["src/os_unix.c\n1190~1280", "POSIX advisory locks 주석 —\ntoday 20~21장 원문 전체.\n구획 주석(====)을 목차 삼아\n이웃 함수까지", "주석"],
    ["ext/misc/vfstrace.c", "1,211줄 전체 — 메서드 래퍼\n30여 개가 같은 모양.\n다른 shim(test_vfs 등)의\n독해법이 여기서 훈련됨", "코드"],
    ["src/sqlite.h.in\n830~1580", "vfs 섹션 — 구조체 2개 +\nFCNTL opcode + IOCAP.\n계약 문서의 원본", "헤더"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 3.3, C.tint2, C.lineC);
    s.addText(it[2], { x: x + 0.26, y: 2.0, w: 1.6, h: 0.34, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(it[0], { x: x + 0.26, y: 2.4, w: w - 0.52, h: 0.8, fontSize: 14, bold: true, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: 3.3, w: w - 0.52, h: 1.6, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 5.5, W - 2 * M, "읽기 순서: 락 주석(교재) → vfstrace.c(패턴 훈련) → 헤더(계약). 온라인 문서 'Virtual File System' 절은 헤더 주석의 편집판.");
  s.addNotes("세 가지 전부 발췌해 본 곳 — '다시 읽기' 과제. os_unix.c 주석이 파일에서 가장 길게 문서화된 구획이라는 점 재강조.");
})();

(function () { // 55. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1에서의 확인 기록", type: "T7 정리" });
  card(s, M, 1.6, 12.13, 2.75, C.tint, C.lineC);
  s.addText("실측 (grep · awk — 이 덱 제작 시점, 전부 3.54.1)", { x: M + 0.26, y: 1.74, w: 9, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "sqlite3.h.in:854  — io_methods 메서드 18개 = v1 12 + v2 4 + v3 2 (awk 계수)", options: { breakLine: true, color: C.txt } },
    { text: "sqlite3.h.in:1513 — vfs 메서드 16개 = v1 12 + v2 1 + v3 3 · 관리 필드 6", options: { breakLine: true, color: C.txt } },
    { text: "os_unix.c — unixRead:3512 unixSync:3911 unixOpen:6526 unixLock:1866", options: { breakLine: true, color: C.txt } },
    { text: "           unixInodeInfo:1323 POSIX 주석:~1190 UNIXVFS:8473 robust_open:834", options: { breakLine: true, color: C.txt } },
    { text: "vfstrace.c — vfstraceRead:390 vfstrace_register:1138 (총 1,211줄)", options: { breakLine: true, color: C.txt } },
    { text: "실측 로그 — SELECT 32행 · COMMIT xSync 3회 · IOCAP 0x9000 · flags 0x106", options: { breakLine: true, color: C.txt } }
  ], { x: M + 0.26, y: 2.1, w: 11.6, h: 2.1, fontSize: 12, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.35, margin: 0 });
  bullets(s, [
    "vfstrace 빌드법(리허설 확정 사항): 3.54.1 쉘은 shell.c.in:313에서 vfstrace.c를 INCLUDE — 기본 빌드에 포함, 별도 플래그 불필요. 구버전식 -DSQLITE_ENABLE_VFSTRACE 문서는 이 버전에 해당 없음",
    "계획서의 '변경 4호(빌드 플래그형)'는 실측상 '쉘 옵션형'(-vfstrace)으로 확정 기록 — 43·44·51장과 일치",
    "행 번호는 안내용 — 발췌 검증은 항상 함수명 기준(부록 2 절차): 다음 학기 갱신 대상"
  ], M, 4.6, 12.1, 2.2, { fs: 13.5, gap: 8 });
  s.addNotes("버전 노트의 약속: grep·awk로 센 숫자를 그대로 기록. 18/16 메서드 수가 8·9장 표와 정확히 일치하는지 교차 확인용 슬라이드.");
})();

// ============================================================ 심화·예비 2 (56~70)
(function () { // 56. os_win ①
  const s = newSlide();
  chrome(s, { kicker: "예비 — Windows", title: "예비 — os_win.c ① 같은 계약, 다른 시스템콜", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 3.15, file: "src/os_win.c : winRead() : 1820 — 대응 관계", fs: 12,
    lines: [
      ["static int winRead(sqlite3_file *id, void *pBuf, int amt,", 0],
      ["                    sqlite3_int64 offset){", 0],
      ["  ...", 2],
      ["  if( winSeekFile(pFile, offset) ){", 2],
      ["    ...", 2],
      ["  }", 2],
      ["  while( nRead>0 ){   /* ReadFile로 채운다 */", 2],
      ["    ...  if( !osReadFile(pFile->h, ...", 1],
      ["  ...", 2],
      ["  /* SHORT_READ → 0 채움 — unixRead와 같은 계약 */", 1]
    ],
    caption: "winSeekFile+osReadFile = lseek+pread의 Win32 대응 — 0 채움 규약은 동일 (계약은 하나)."
  });
  bullets(s, [
    "osReadFile = aSyscall 테이블 경유 — os_unix.c와 같은 '시스템콜 테이블' 관습",
    "SHORT_READ 처리가 동일한 이유: 계약(sqlite3.h)이 하나이고 구현이 둘일 뿐",
    "5,370줄 실측 — os_unix.c(8,589)와 함께 'OS 백과사전' 2권"
  ], 8.45, 1.7, 4.28, 3.3, { fs: 13, gap: 9 });
  noteChip(s, M, 5.19, 7.6, "컴파일 갈래: SQLITE_OS_WIN — 같은 소스 트리에서 두 파일 중 하나만 코어로 편입된다 (configure가 결정).");
  s.addNotes("Windows 시리즈 1/3. 코드는 대응 관계 중심 축약 발췌 — 리허설에서 winRead 실제 행 범위 확인. 핵심은 '계약 1 : 구현 2'.");
})();

(function () { // 57. os_win ② 락
  const s = newSlide();
  chrome(s, { kicker: "예비 — Windows", title: "예비 — os_win.c ② 락: LockFileEx와 fcntl", type: "T2 개념" });
  const cmp = [
    ["항목", "POSIX (os_unix.c)", "Win32 (os_win.c)"],
    ["락 API", "fcntl(F_SETLK) + 바이트 범위", "LockFileEx / UnlockFileEx"],
    ["락의 주체", "프로세스 (문제의 근원 — 20장)", "파일 핸들 (핸들 닫으면 해제)"],
    ["공유 락", "SHARED 510바이트 read-lock", "LOCKFILE_EXCLUSIVE_LOCK 비트로 구분"],
    ["같은 파일 2회 열기", "서로 못 막음 → inode 장부로 우회", "핸들마다 독립 — 장부 불필요"]
  ];
  cmp.forEach(function (r, i) {
    const y = 1.6 + i * 0.92;
    const hl = i === 3;
    const xs = [M, M + 2.82, M + 7.58], ws = [2.62, 4.62, 4.62];
    [0, 1, 2].forEach(function (c) {
      const x = xs[c], w = ws[c];
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.8, rectRadius: 0.04, fill: { color: i === 0 ? C.tint : (hl && c === 2 ? C.accSoft : (i % 2 ? C.tint2 : C.tint)) }, line: { color: (hl && c === 2) ? C.acc : C.lineC, width: (hl && c === 2) ? 1 : 0.6 } });
      s.addText(r[c], { x: x + 0.16, y: y, w: w - 0.32, h: 0.8, fontSize: i === 0 ? 12.5 : 12, bold: i === 0 || hl, fontFace: KR, color: i === 0 ? C.pri : C.txt, valign: "middle", lineSpacingMultiple: 1.05, margin: 0 });
    });
  });
  noteChip(s, M, 6.3, W - 2 * M, "흥미로운 반전: POSIX 쪽 결함(프로세스 단위 락) 때문에 unixInodeInfo라는 '추가 기계'가 생겼다 — Win32는 그 기계가 필요 없다.");
  s.addNotes("Windows 시리즈 2/3. 표로 대조. '결함이 설계를 만든다'는 관점 — os_unix.c의 복잡도 상당량이 POSIX 락 모델 탓.");
})();

(function () { // 58. 윈도우 락 바이트 배치
  const s = newSlide();
  chrome(s, { kicker: "예비 — Windows", title: "예비 — 윈도우의 락 바이트 배치 차이", type: "T2 개념" });
  const rows2 = [
    ["SHARED", "unix: SHARED_FIRST..+509 510바이트 read-lock", "win: SHARED_FIRST+해시(연결별 1바이트) — Windows95 호환 유산"],
    ["RESERVED", "reserved 1바이트 write-lock", "reserved 1바이트 write-lock — 동일"],
    ["PENDING", "pending 1바이트 write-lock", "pending 1바이트 — 단, SHARED 점유자가 잡는 방향 동일"],
    ["EXCLUSIVE", "SHARED 범위 전체 write-lock", "SHARED 범위 전체 write-lock — 동일"]
  ];
  rows2.forEach(function (r, i) {
    const y = 1.6 + i * 0.98;
    card(s, M, y, W - 2 * M, 0.86, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.22, y: y, w: 1.9, h: 0.86, fontSize: 13.5, bold: true, fontFace: MONO, color: i === 0 ? "7A4A05" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.25, y: y, w: 4.9, h: 0.86, fontSize: 12, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.08, margin: 0 });
    s.addText(r[2], { x: M + 7.3, y: y, w: 4.6, h: 0.86, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.08, margin: 0 });
  });
  noteChip(s, M, 5.75, W - 2 * M, "unixLock 주석 원문 회수: \"When SQLite was first developed, Windows95 systems were still very common\" — 1바이트 해시 공유 락은 그 시절의 호환 흔적.");
  s.addNotes("Windows 시리즈 3/3. 23장 주석의 'Legacy note' 부분이 여기서 완결. 두 OS가 같은 파일 포맷을 공유하려면 이 미세 조정이 필수 — 포맷 문서의 'lock adaptor' 개념.");
})();

(function () { // 59. 데드락 회피 ①
  const s = newSlide();
  chrome(s, { kicker: "예비 — 데드락", title: "예비 — 데드락 회피 ① 교차 시나리오", type: "T4 다이어그램" });
  const steps = [
    ["t=1", "연결 A: SHARED 획득 (읽기 시작)", C.tint],
    ["t=2", "연결 B: SHARED 획득 (읽기 동시)", C.tint],
    ["t=3", "A: RESERVED 요청 — 성공 (쓰기 예약)", "F6DCDA"],
    ["t=4", "B: RESERVED 요청 — 거절 (A가 가짐) → 기다림", "F6DCDA"],
    ["t=5", "A: EXCLUSIVE 요청 — B의 SHARED 때문에 불가!", "9E241E"],
    ["t=6", "서로 기다린다? — 아니오: A는 PENDING을 잡고 B의 퇴장을 기다린다", C.accSoft]
  ];
  steps.forEach(function (st, i) {
    const y = 1.55 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 8.6, h: 0.68, rectRadius: 0.04, fill: { color: st[2] }, line: { color: i === 4 ? "9E241E" : (i === 5 ? C.acc : C.lineC), width: i >= 4 ? 1.2 : 0.7 } });
    s.addText(st[0], { x: M + 0.16, y: y, w: 0.7, h: 0.68, fontSize: 12, bold: true, fontFace: MONO, color: i === 4 ? "FFFFFF" : C.mut, valign: "middle", margin: 0 });
    s.addText(st[1], { x: M + 0.95, y: y, w: 7.5, h: 0.68, fontSize: 12.5, fontFace: KR, color: i === 4 ? "FFFFFF" : C.txt, valign: "middle", margin: 0 });
  });
  card(s, 9.55, 1.55, 3.18, 4.6, C.tint2, C.lineC);
  s.addText("왜 교착이 아닌가", { x: 9.75, y: 1.72, w: 2.8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("PENDING이 비대칭을 만든다:\n\n① 새 SHARED 진입 차단 (B 같은 신규 없음)\n② 기존 SHARED는 유지 (B의 읽기는 안전하게 끝)\n③ B가 퇴장하면 A가 EXCLUSIVE\n\n— 기다림에 '방향'이 생겨\n  순환이 불가능해진다", { x: 9.75, y: 2.1, w: 2.8, h: 3.9, fontSize: 12, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  s.addNotes("데드락 시리즈 1/2. 11주 7장 PENDING 설명의 물리적 근거. 표는 시나리오 — 2연결 터미널로 재현 가능(시간 나면 61장과 함께 미니 시연).");
})();

(function () { // 60. 데드락 회피 ②
  const s = newSlide();
  chrome(s, { kicker: "예비 — 데드락", title: "예비 — 데드락 회피 ② 코드의 게이트", type: "T3 발췌" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 3.3, file: "src/os_unix.c : unixLock() — RESERVED/EXCLUSIVE 갈래", fs: 12,
    lines: [
      ["  }else{", 0],
      ["    /* RESERVED or EXCLUSIVE — SHARED 이상 보유 가정 */", 2],
      ["    assert( 0!=pFile->eFileLock );", 0],
      ["    lock.l_type = F_WRLCK;", 1],
      ["    ...", 2],
      ["    if( eFileLock==RESERVED_LOCK ){", 0],
      ["      lock.l_start = RESERVED_BYTE;  lock.l_len = 1L;", 1],
      ["    }else{", 0],
      ["      lock.l_start = SHARED_FIRST;  lock.l_len = SHARED_SIZE;", 1],
      ["    }", 0]
    ],
    caption: "EXCLUSIVE = SHARED 범위 전체 write-lock — 다른 모든 락과 반드시 충돌하는 설계."
  });
  bullets(s, [
    "충돌이 '설계된' 이유: SHARED 범위를 write-lock하면 read-lock 전부와 겹친다",
    "단계 상승만 허용(assert) — 하강은 별도 함수(unixUnlock) — 상태 머신의 규율",
    "실패하면 그 자리에 PENDING을 남긴다 — '나 여기 대기 중' 표식 (23장 주석)",
    "OS 락의 원초적 도구 2개(read/write × 바이트 범위)만으로 5단계를 짓는 조합론"
  ], 8.45, 1.7, 4.28, 4.5, { fs: 13, gap: 9 });
  s.addNotes("데드락 시리즈 2/2 — 23장과 짝. F_WRLCK/SHARED 범위가 '모든 것과 충돌'하는 게 EXCLUSIVE의 정의라는 점.");
})();

(function () { // 61. SQLITE_BUSY와 busy_timeout
  const s = newSlide();
  chrome(s, { kicker: "예비 — 충돌", title: "예비 — SQLITE_BUSY: 충돌을 사용자가 만나는 순간", type: "T2 개념" });
  termCard(s, {
    x: M, y: 1.6, w: 7.4, h: 3.3, title: "terminal — 두 연결 실험 (재현 스크립트)", fs: 12,
    lines: [
      ["$ # 터미널 1: 쓰기 트랜잭션을 열어 둔다", 2],
      ["sqlite> BEGIN; INSERT INTO t VALUES(2,'x');", 0],
      ["$ # 터미널 2: 같은 DB에 쓰기 시도", 2],
      ["sqlite> INSERT INTO t VALUES(3,'y');", 0],
      ["Runtime error: database is locked", 1],
      ["sqlite> .timeout 5000", 0],
      ["sqlite> INSERT INTO t VALUES(3,'y');   /* 5초 안에 1이 커밋하면 성공 */", 2]
    ]
  });
  bullets(s, [
    "SQLITE_BUSY는 VFS의 IOERR이 아니라 SQLite의 '상황 보고' — 18장 SQLITE_FULL과 같은 취급",
    ".timeout = busy_timeout — VFS의 xSleep으로 기다리는 루프가 코어에 있다",
    "기다림의 물리가 12주에 있다: 락 재시도 사이의 sleep이 xSleep(마이크로초)",
    "교착(59장)과 혼동 금지 — BUSY는 방향이 있는 정상 대기"
  ], 8.25, 1.8, 4.48, 4.3, { fs: 13, gap: 9 });
  noteChip(s, M, 5.15, 7.4, "11주 65장·오늘 49장과 잇는다: 충돌·대기·sync — '동시성의 삼각'이 전부 관측 가능해졌다.");
  s.addNotes("학생이 실제로 만나는 에러 1순위. 왜 'database is locked'인지 이제 답할 수 있다 — RESERVED 1바이트의 write-lock. .timeout의 실체가 xSleep 재시도 루프라는 연결.");
})();

(function () { // 62. WAL의 락 — shm
  const s = newSlide();
  chrome(s, { kicker: "예비 — WAL", title: "예비 — WAL의 락: xShmLock과 -shm 파일", type: "T2 개념" });
  bullets(s, [
    "11주 복습: WAL 모드는 DB 파일 대신 -wal에 기록, -shm(32KB)이 색인·슬롯 관리",
    "-shm의 락도 io_methods(v2)가 책임진다 — xShmMap(매핑)·xShmLock(슬롯 락)·xShmBarrier",
    "os_unix.c 주석(:8560 부근)의 지도: WRITE 120 · CKPT 121 · RECOVER 122 · READ 0-5 123~127 · DMS 128",
    "바이트 오프셋 120~128 — DB 파일의 1GB 지점(22장)과 같은 '약속된 주소' 관습이 shm에도",
    "같은 inode 장부(21장)에 매달려 관리 — WAL 동시성의 밑천도 오늘 구조 위에"
  ], M, 1.7, 12.1, 2.2, { fs: 14, gap: 14 });
  codeCard(s, {
    x: M, y: 3.95, w: W - 2 * M, h: 2.3, file: "src/os_unix.c : 8560 (shm 락 지도 주석 발췌)", fs: 12,
    lines: [
      ["**    WRITE      UNIX_SHM_BASE+0    120", 1],
      ["**    CKPT       UNIX_SHM_BASE+1    121   **    RECOVER  +2  122", 0],
      ["**    READ-0..4  UNIX_SHM_BASE+3..7 123..127  (독자 슬롯)", 0],
      ["**    DMS        UNIX_SHM_BASE+8    128   (deadman-switch)", 0]
    ],
    caption: "주석이 곧 프로토콜 명세 — 11주 WAL 슬롯 그림의 물리적 주소."
  });
  s.addNotes("io_methods v2(10장)가 왜 있는지 완결. shm 주석의 ASCII 지도는 리허설에서 원문 폭 확인용. DMS(deadman-switch)는 13~15주에 다시.");
})();

(function () { // 63. memdb
  const s = newSlide();
  chrome(s, { kicker: "예비 — memdb", title: "예비 — memdb.c: 인메모리 DB도 VFS다", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 2.5, file: "src/memdb.c : sqlite3MemdbInit() : 923", fs: 12,
    lines: [
      ["int sqlite3MemdbInit(void){", 0],
      ["  ...", 2],
      ["  sqlite3_vfs_register(&memdb_vfs, 0);", 1],
      ["  return SQLITE_OK;", 0],
      ["}", 0],
      ["/* memdb_vfs — xRead/xWrite가 malloc 버퍼를 memcpy */", 2]
    ],
    caption: "등록 한 줄이면 끝 — 나머지는 평범한 io_methods 구현."
  });
  bullets(s, [
    ":memory: 연결의 실체 — 디스크 없는 '파일'을 흉내 내는 VFS",
    "sqlite3_serialize/deserialize의 엔진 — 메모리 덩어리를 통째로 DB로",
    "xSync는 사실상 무연산 — 그래도 호출된다 (계약의 균일성)",
    "VFS = 'I/O 계약'이지 '디스크'가 아니다 — 27장 논점의 심화판"
  ], 8.45, 1.7, 4.28, 4.4, { fs: 13, gap: 9 });
  noteChip(s, M, 4.54, 7.6, "응용: 대용량 읽기 전용 데이터를 deserialize로 즉시 장착 — 디스크 I/O 0의 극단이 같은 인터페이스 안에 있다.");
  s.addNotes("937줄짜리 작은 파일로 'VFS 관념'을 증명. 15주 아카이빙·온전성 사례에서 다시 등장할 이야기.");
})();

(function () { // 64. test_vfs 상세
  const s = newSlide();
  chrome(s, { kicker: "예비 — test_vfs", title: "예비 — test_vfs.c: 무엇까지 부술 수 있나", type: "T2 개념" });
  const caps = [
    ["I/O 에러 주입", "n번째 xWrite/xSync를 강제 실패 — 크래시 지점 재현 (11주 22장 표를 직접 만든다)"],
    ["지연·재정렬", "xSync 순서를 미루거나 바꾸기 — 'sync 뒤 크래시'와 'sync 전 크래시'의 구분"],
    ["OOM", "할당 실패 시점 지정 — DO_OS_MALLOC_TEST 칩이 정확히 여기 연결"],
    ["파일 감시", "journal 삭제·크기·잠금 상태 검사 인터페이스 — TCL 테스트의 눈"]
  ];
  caps.forEach(function (cp, i) {
    const x = M + (i % 2) * 6.2, y = 1.65 + Math.floor(i / 2) * 1.62;
    card(s, x, y, 5.93, 1.45, C.tint2, C.lineC);
    s.addText(cp[0], { x: x + 0.22, y: y + 0.14, w: 5.5, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: VFSC, margin: 0 });
    s.addText(cp[1], { x: x + 0.22, y: y + 0.5, w: 5.5, h: 0.85, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 5.15, W - 2 * M, "1,697줄 — 오늘 배운 shim 구조(vfstrace와 동형)로 되어 있다: vfstrace.c를 먼저 읽었으면 이 파일도 읽을 수 있다.");
  s.addNotes("14주 브리지. 11주 '크래시 시점별 결과표'가 이 도구로 만들어진 표임을 밝히는 순간 — 표의 출처가 궁금했을 학생을 위한 예비.");
})();

(function () { // 65. vfstrace 로그 해부 연습
  const s = newSlide();
  chrome(s, { kicker: "예비 — 연습", title: "예비 — 로그 해부 연습: 32행 전체 구조", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.3, h: 4.35, title: "vfstrace 실측 — /tmp/w12.log 요약 구조 (32행)", fs: 11,
    lines: [
      [" 1- 2  enabled_for · xFullPathname      ← 열기 문턱", 1],
      [" 3     xOpen(flags=0x106)               ← 파일 객체 생성", 1],
      [" 4- 8  xDeviceCharacteristics·xFileControl ×5  ← 초기 협상", 0],
      [" 9     xRead(n=100,ofst=0)              ← 헤더! (46장)", 1],
      ["10-14  xFileControl·xLock(SHARED)·xAccess ×2  ← 읽기 준비", 0],
      ["15     xRead(n=4096,ofst=0)             ← 페이지 1 (47장)", 1],
      ["16-21  xDeviceChars·xUnlock/xLock·xFileSize  ← 스키마 재검증", 0],
      ["22     xRead(n=16,ofst=24)              ← 변경 카운터", 1],
      ["23-27  xAccess·xFileSize·xRead(n=4096,ofst=4096) ← 데이터 페이지", 1],
      ["28     hello                            ← 결과 행!", 1],
      ["29-32  xDeviceChars·xUnlock(NONE)·HAS_MOVED·xDeviceChars  ← 마무리", 0],
      ["────────────────── 실측 원문 발췌 (grep xRead) ──────────────────", 2],
      ["trace.xRead(w12.db,n=100,ofst=0) -> SQLITE_OK", 1],
      ["trace.xRead(w12.db,n=4096,ofst=0) -> SQLITE_OK", 1],
      ["trace.xRead(w12.db,n=16,ofst=24) -> SQLITE_OK", 1],
      ["trace.xRead(w12.db,n=4096,ofst=4096) -> SQLITE_OK", 1],
      ["hello", 2]
    ]
  });
  bullets(s, [
    "연습: 로그 복사본에 8계층 이름을 달아 보기 — 각 행이 어느 계층의 요청인가",
    "xUnlock(NONE) 후 다시 xLock(SHARED) — 트랜잭션 경계의 흔적 (11주)",
    "HAS_MOVED는 닫기 직전 — 다음 열기에서 저널을 찾을 경로 확인 (41장)",
    "xDeviceCharacteristics가 유독 잦은 이유 — 캐시 무결성 재확인 (38장 회수)",
    "숫자 요약: xRead 정확히 4행 — 나머지 28행은 열기·협상·락·마무리",
    "완성본은 과제 69장의 모범 답안 — 강의록에 해답판 첨부"
  ], 8.15, 1.7, 4.58, 4.4, { fs: 12.5, gap: 10 });
  s.addNotes("실측 32행을 11구획으로 요약한 판. 'hello'가 로그 사이에 끼는 순간(28행)이 웃픈 클라이맥스 — 결과 행도 출력 스트림의 한 행일 뿐.");
})();

(function () { // 66. misc의 다른 shim
  const s = newSlide();
  chrome(s, { kicker: "예비 — 생태계", title: "예비 — misc/의 다른 shim들: 같은 문법의 다른 문장", type: "T2 개념" });
  const shims = [
    ["appendvfs.c", "URI 'file:...?append=1' — 기존 파일 뒤에 DB 추가 (발표·아카이브용)"],
    ["vfslog.c", "vfstrace의 로그파일판 — 회전·시간 기록, 장기 관찰용"],
    ["cksumvfs.c", "모든 쓰기에 체크섬 — 손상 탐지를 VFS 계층에서 (I/O 검증)"],
    ["memtrace.c", "malloc 추적을 VFS처럼 등록 — 사고 패턴의 재활용 (8주 회수)"],
    ["vfsstat.c", "I/O 통계 수집 — 어느 파일에 읽기가 몇 번? (성능 프로파일)"],
    ["tmstmpvfs.c", "타임스탬프 찍기 — 회귀 테스트용 시간 제어"]
  ];
  shims.forEach(function (sm, i) {
    const x = M + (i % 2) * 6.2, y = 1.65 + Math.floor(i / 2) * 1.08;
    card(s, x, y, 5.93, 0.92, C.tint2, C.lineC);
    s.addText(sm[0], { x: x + 0.22, y: y + 0.1, w: 5.5, h: 0.3, fontSize: 13, bold: true, fontFace: MONO, color: VFSC, margin: 0 });
    s.addText(sm[1], { x: x + 0.22, y: y + 0.44, w: 5.55, h: 0.42, fontSize: 12, fontFace: KR, color: C.txt, margin: 0 });
  });
  noteChip(s, M, 5.1, W - 2 * M, "전부 ext/misc의 한 파일씩 — vfstrace.c 하나를 읽으면 이 여섯 파일의 '골격'은 이미 안다. 읽기 투자의 복리.");
  s.addNotes("생태계 투어. cksumvfs가 손상 탐지(15주 integrity)와, tmstmpvfs가 결정적 테스트(14주)와 연결 — 각각 한 문장으로 예고.");
})();

(function () { // 67. VFS 문서·직접 쓰기
  const s = newSlide();
  chrome(s, { kicker: "예비 — 실무", title: "예비 — 직접 VFS를 쓰는 때: 언제, 왜", type: "T2 개념" });
  const uses = [
    ["번들 배포", "앱 안의 읽기 전용 자산을 DB로 — 압축 포맷을 xRead로 풀어 제공 (appendvfs 응용)"],
    ["암호화", "페이지 단위 암호화를 VFS에 — 코어는 모른 채 디스크엔 암호문 (seeurl·SEE 계열)"],
    ["원격·클라우드 스토리지", "xRead/xWrite를 네트워크로 — latent가 큰 저장소의 실험 (litestream류는 다른 접근)"],
    ["테스트·검증", "오늘 본 대로 — 관찰·파괴·시간 제어"]
  ];
  uses.forEach(function (u, i) {
    const y = 1.65 + i * 1.08;
    card(s, M, y, W - 2 * M, 0.92, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(u[0], { x: M + 0.26, y: y, w: 3.3, h: 0.92, fontSize: 13.5, bold: true, fontFace: KR, color: i === 1 ? "7A4A05" : C.pri, valign: "middle", margin: 0 });
    s.addText(u[1], { x: M + 3.75, y: y, w: 8.1, h: 0.92, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.12, margin: 0 });
  });
  bullets(s, [
    "출발점은 sqlite3.h vfs 섹션 주석 — 공식 문서 'Virtual File System' 절이 그 편집판",
    "필독 계약 3개: 짧은 읽기 0 채움(17장) · mxPathname 버퍼(41장) · iVersion 규칙(10장)",
    "첫 shim은 vfstrace.c 복제부터 — 로그 형식만 바꿔도 나만의 VFS가 된다"
  ], M, 6.05, 12.1, 1.0, { fs: 13, gap: 7 });
  s.addNotes("실무 연결 장. 페이지 암호화가 VFS에서 가능한 이유 — xWrite가 '페이지 크기 쓰기'의 관문이기 때문 (10주 페이지 규칙과 만나는 지점).");
})();

(function () { // 68. 변경 시연 4호 회고
  const s = newSlide();
  chrome(s, { kicker: "예비 — 회고", title: "예비 — 변경 시연 4부작 회고: 무엇을 증명했나", type: "T2 개념" });
  const rows3 = [
    ["4주", "키워드 +1", "tokenizer 테이블 슬롯", "데이터 테이블 교체"],
    ["5주", "문법 규칙 +1", "parse.y → 재생성", "생성기 파이프라인"],
    ["8주", "SQL 함수 +1", "FUNCTION 매크로 등록", "함수 포인터 등록"],
    ["12주", "VFS 교체", "vfs_register 머리 교체", "오늘 — 옵션 한 줄"]
  ];
  rows3.forEach(function (r, i) {
    const x = M + i * 3.08;
    card(s, x, 1.7, 2.88, 2.3, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(r[0], { x: x + 0.2, y: 1.86, w: 2.5, h: 0.3, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(r[1], { x: x + 0.2, y: 2.18, w: 2.5, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: i === 3 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(r[2], { x: x + 0.2, y: 2.64, w: 2.5, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText(r[3], { x: x + 0.2, y: 3.42, w: 2.5, h: 0.4, fontSize: 11, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
  });
  bullets(s, [
    "네 변경 모두 '슬롯이 이미 열려 있었다' — 확장점을 먼저 설계하면 변경은 등록이다",
    "관찰 도구도 함께 자랐다: make 도구(1주) → gdb(3주) → 로그(8주) → shim(12주)",
    "15주 종합에서 이 표가 '3대 확장점' 지도로 확장 — 오늘이 그 마지막 조각"
  ], M, 4.35, 12.1, 2.0, { fs: 14, gap: 9 });
  s.addNotes("51장의 시각적 요약 판(예비). 각 변경 슬라이드 번호를 리허설에서 확인해 채워 넣을 것.");
})();

(function () { // 69. 과제
  const s = newSlide();
  chrome(s, { kicker: "예비 — 과제", title: "과제 — 내 쿼리의 I/O 해석 달기", type: "T2 개념" });
  card(s, M, 1.6, 12.13, 1.5, C.tint, C.lineC);
  s.addText("과제 (제출: 로그 파일 + 주석)", { x: M + 0.26, y: 1.74, w: 8, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("내 쿼리 하나(예: SELECT b FROM t WHERE b LIKE '%o%' — 인덱스 없는 열)를 -vfstrace로 추적해\n65장 서식의 '구획 + 어느 계층의 요청인지' 주석을 단다. 예상 행 수를 먼저 적고 로그와 대조.", { x: M + 0.26, y: 2.08, w: 11.6, h: 0.9, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  const parts = [
    ["채점 포인트 ①", "xRead 횟수와 페이지 수의 관계 — 풀스캔이면? rowid 직행이면? (9주 회수)"],
    ["채점 포인트 ②", "xWrite/xSync의 부재 이유 — 읽기 트랜잭션의 관문 (49장)"],
    ["도전 ①", "WAL 모드에서 반복 — xWrite(-wal) 프레임 수 세기 (50장 질문 ①)"],
    ["도전 ②", "COUNT(*) vs COUNT(1) vs full scan — 로그로 성능 이야기 만들기"]
  ];
  parts.forEach(function (pt, i) {
    const x = M + (i % 2) * 6.2, y = 3.4 + Math.floor(i / 2) * 1.15;
    card(s, x, y, 5.93, 1.0, i >= 2 ? C.accSoft : C.tint2, i >= 2 ? C.acc : C.lineC);
    s.addText(pt[0], { x: x + 0.22, y: y + 0.1, w: 5.5, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: i >= 2 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(pt[1], { x: x + 0.22, y: y + 0.42, w: 5.5, h: 0.5, fontSize: 12, fontFace: KR, color: C.txt, margin: 0 });
  });
  noteChip(s, M, 5.85, W - 2 * M, "도구가 아니라 읽기 능력을 채점한다 — 10주 hexdump 과제와 같은 원칙. 마감: 13주 시작 전.");
  s.addNotes("10주 과제 원칙의 재적용. 예상→대조 순서를 지키게 하는 것이 핵심 — 로그 읽기가 '추측 검증'이 되게.");
})();

(function () { // 70. 13주 예습
  const s = newSlide();
  chrome(s, { kicker: "예비 — 예습", title: "예비 — 13주 예습: sqlite3_module 미리보기", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 3.6, file: "src/sqlite3.h : struct sqlite3_module (머리만)", fs: 12,
    lines: [
      ["struct sqlite3_module {", 0],
      ["  int iVersion;", 1],
      ["  int (*xCreate)(sqlite3*, void *pAux, ...);", 0],
      ["  int (*xConnect)(sqlite3*, void *pAux, ...);", 0],
      ["  ...   /* xBestIndex · xOpen · xClose · xFilter", 2],
      ["          xNext · xEof · xColumn ... */", 2],
      ["};", 0]
    ],
    caption: "익숙한 얼굴 — iVersion 시작, 함수 포인터 나열, 끝에 추가 확장."
  });
  bullets(s, [
    "오늘 7장 그림의 2/3판 — 테이블 밑이 VFS 대신 '커서 함수들'",
    "xBestIndex는 플래너(9주)와 협상 — 제약을 넘기고 비용을 돌려받는다",
    "xFilter·xNext·xEof가 OP_VFilter·OP_VNext로 치환 — 7주 VDBE와 직결",
    "예습: .schema sqlite_schema 대신 generate_series 테이블 열어보기 (.series 가 있는지)"
  ], 8.45, 1.7, 4.28, 4.4, { fs: 13, gap: 9 });
  noteChip(s, M, 5.64, 7.6, "관찰 질문: series 테이블은 어느 파일에 '저장'되어 있을까? — 없다. 그게 다음 주의 첫 문장이다.");
  s.addNotes("예습 판(예비). 시리즈 판 연결로 마무리 — 학생이 다음 주 덱의 7장을 미리 상상하게 하는 장치.");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 로그 폭주 대비
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "로그 폭주 대비 — grep 필터 화면", type: "예비" });
  termCard(s, {
    x: M, y: 1.55, w: 7.6, h: 3.95, title: "terminal — 필터 카드 (크게 띄워 두기)", fs: 12,
    lines: [
      ["$ grep xRead /tmp/w12.log            # 읽기만", 0],
      ["$ grep xWrite /tmp/w12.log           # 쓰기만", 0],
      ["$ grep xSync /tmp/w12.log | wc -l    # sync 수", 0],
      ["$ grep -v xDeviceCharacteristics /tmp/w12.log", 1],
      ["$ #   ↑ 잡담(IOCAP) 제거 — 행수 32→25 (실측)", 1],
      ["$ grep xDeviceCharacteristics /tmp/w12.log | tail -1", 0],
      ["trace.xDeviceCharacteristics(w12.db) -> 0x00009000", 1],
      ["$ awk '/xWrite/{n++} END{print n}' /tmp/w12.log", 2],
      ["$ grep xLock /tmp/w12.log            # 락 전이", 0],
      ["", 2],
      ["$ grep xSync /tmp/w12c.log           # 커밋 로그 (실측 49장)", 0],
      ["trace.xSync(w12c.db-journal,FULL) -> 0", 1],
      ["trace.xSync(w12c.db-journal,FULL) -> 0", 1],
      ["trace.xSync(w12c.db,FULL) -> 0", 1]
    ]
  });
  bullets(s, [
    "CREATE가 섞인 로그는 수백 행 — 스크롤하지 말고 필터한다 (계획서 부록 시연 4 지시)",
    "조합의 기본기: grep -v (제외) · grep -c (카운트) · 파이프 tee (보존)",
    "제일 좋은 방어: 45장처럼 SELECT(32행)로 먼저 — 쓰기는 두 번째 액트로",
    "카운트가 곧 증거 — sync 3회(저널×2 + DB×1)·읽기 32행, 숫자로 말한다 (49장)",
    "grep -v 하나로 32→25행 — '지울 대상'을 아는 것도 읽기 능력 (38장 IOCAP)",
    "프로젝터 인코딩 깨지면 슬라이드 46·47장이 곧 로그 — 배포판으로 대체"
  ], 8.45, 1.75, 4.28, 3.2, { fs: 12.5, color: C.lmut, gap: 10 });
  s.addNotes("다크 예비 1 — 계획서 지정: '로그 폭주 대비 grep 필터 화면'. 실측 행수(32→25)도 기록. 필터 카드를 화면에 띄워 두는 것이 관건.");
})();

(function () { // 72. 다크 예비 — 예비 종료
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 남은 시간 질문 받기", type: "예비" });
  s.addText("오늘 배운 것으로 이미 답할 수 있는 질문들", { x: M, y: 1.8, w: 9, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  const qs = [
    "내 앱에서 DB 파일을 SSD가 아닌 메모리에 두면? — VFS 입장에선 경로 문제 (sector·sync 의미만 변화)",
    "mmap을 켜면 얼마나 빨라지나? — '읽기 많고 캐시 미스 많은' 경우에 유의미, 기본은 꺼져 있다 (33장)",
    "데이터베이스는_locked 에러는 언제 났었죠? — RESERVED 1바이트의 write-lock 충돌 (61장)",
    "SQLite를 브라우저(wasm)에서도? — VFS만 바꾸면 그만 — 실제로 OS abstraction이 그렇게 쓰였다 (27장)",
    "왜 헤더 100바이트를 매번 읽죠? — 페이지 크기·변경 카운터, 연 결결마다 재확인 (46·47장)"
  ];
  qs.forEach(function (q, i) {
    const y = 2.4 + i * 0.82;
    card(s, M, y, 12.13, 0.7, C.inkCard, C.inkSoft);
    s.addText(q, { x: M + 0.28, y: y, w: 11.6, h: 0.7, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("다크 예비 2 — 남는 시간 Q&A 유도용. 각 질문 오른쪽 괄호가 오늘 몇 장으로 답되는지 표기.");
})();

p.writeFile({ fileName: "../decks/week12.pptx" }).then(function () {
  console.log("week12 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
