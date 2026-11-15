// week12_sqlite_3.54.1.pptx — 12주: OS 인터페이스와 VFS (66장)
// 발죽·줄번호·상수는 전부 version-3.54.1 실측 (upstream/src + upstream/build/sqlite3.h)
// 시연 로그는 실측 형식 문자열(vfstrace.c) 기반 '예상 출력(구조)' — 별도 빌드 금지 규칙 준수
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "12주 — OS 인터페이스와 VFS";
const T = 72, WK = "12주/15";

// ⑧ VFS 청회색 팔레트 (deck-lib LAYERS[7].c "6E7F94" 계열)
const VT = {
  main: "6E7F94", deep: "465468", mid: "9FB0C2", pale: "DFE5EC",
  soft: "EEF2F6", hi: "C4D2DF", tx: "2A3440",
};
// ⑦ Pager 레드 계열 — 11주 락 5단계 그림과 짝인 팔레트
const LK = {
  shared: "E89A96", reserved: "D9635C", pending: "D2372F", excl: "9E241E",
  none: "F6DCDA", data: "EEF2F6", txDeep: "5A2320",
};

// 그림용 헬퍼
function gbox(s, { x, y, w, h, txt, fill, mono = true, fs = 12, tc, dash, lineC }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: fill }, line: dash ? { color: C.muted, width: 1, dashType: "dash" } : (lineC ? { color: lineC, width: 1.5 } : undefined), shadow: dash ? undefined : shadow() });
  s.addText(txt, { x: x + 0.05, y, w: w - 0.1, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color: tc || (fill === VT.main || fill === VT.deep || fill === C.prim || fill === C.primDeep || fill === LK.pending ? "FFFFFF" : VT.tx), margin: 0 });
}
function glab(s, { x, y, w, txt, c, fs = 10, mono = true, align = "center", bold = true }) {
  s.addText(txt, { x, y, w, h: 0.28, align, fontFace: mono ? MONO : F, fontSize: fs, bold, color: c || C.accentText, margin: 0 });
}
// 주차 칩
function wchip(s, { x, y, t, w = 1.15, fill, tc }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.32, rectRadius: 0.05, fill: { color: fill || C.tint } });
  s.addText(t, { x, y, w, h: 0.32, align: "center", valign: "middle", fontFace: F, fontSize: 10, bold: true, color: tc || C.primDeep, margin: 0 });
}
// 타이트한 공간용 미니 카드 — 제목(1줄)+본문, card tY 규칙 회피용
function mini(s, { x, y, w, h, title, desc, fill = C.tint2, line = VT.mid, ts = 13.5, bs = 11.5, tc }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: line, width: 1 }, shadow: shadow() });
  if (title) s.addText(title, { x: x + 0.22, y: y + 0.13, w: w - 0.44, h: 0.42, fontFace: F, fontSize: ts, bold: true, color: tc || VT.deep, margin: 0 });
  if (desc) s.addText(desc, { x: x + 0.22, y: y + 0.58, w: w - 0.44, h: h - 0.72, fontFace: F, fontSize: bs, color: C.muted, margin: 0, lineSpacingMultiple: 1.12 });
}

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, type: "T1", n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의 · Ⅲ 아래에서 위로 (마지막)", { x: MAR, y: 0.95, w: 10, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: VT.main } });
  s.addText("12주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("OS 인터페이스와 VFS —\n함수 포인터 테이블 두 개", { x: MAR, y: 2.35, w: 11.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("어디서나 돌아가는 이유는 OS 의존 코드가 테이블 두 개 뒤에 숨어 있기 때문 — 갈아끼우면 코드 수정 0줄로 동작이 바뀐다", { x: MAR, y: 4.45, w: 11.6, h: 0.45, fontFace: F, fontSize: 17, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: Pager·WAL (sqlite3OsRead 호출점까지)      교재: os.c · os_unix.c · ext/misc/vfstrace.c", { x: MAR, y: 5.02, w: 11, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16 · 변경 시연 4호: -DSQLITE_ENABLE_VFSTRACE", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 10.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("⑧ OS Interface ● 담당 주간. 3주 gdb 시연의 짝 — 바닥(unixRead)에서 올려다보는 주. 변경 4호는 소스 수정이 아닌 빌드 플래그.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 아래에서 위로 완주: VFS", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 12, {
    note: "⑧ VFS ● · Ⅲ구간 마지막 — 3주 gdb 스택의 바닥(unixRead)을 완성한다 · 오늘의 산출물: 두 테이블 기준 표 + 락 바이트 지도 + shim 그림",
    agenda: ["두 테이블", "os.c 래퍼", "등록·조회", "os_unix.c", "POSIX 락", "shim·vfstrace", "시연·정리"],
    inherit: "지난주가 넘겨준 것: 페이지 버퍼 규약 · sqlite3OsRead 호출점(readDbPage)  →  이번 주가 넘길 것: 3주 스택의 바닥 완성(unixRead) — 13주부턴 계층 바깥(옆)의 확장",
  });
  s.addNotes("12/15주, Ⅲ단계 4/4 완주. 로드맵 칩 주황색. '아래에서 위로' 9→10→11→12 마지막 칸임을 강조.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "어디서나 돌아가는 비밀은 함수 포인터 테이블 두 장 — 갈아끼우면 관찰 도구가 된다", beats: [["두 테이블","sqlite3_vfs와 sqlite3_io_methods"],["os_unix","pread·fsync·POSIX 락의 현실"],["shim","VFS가 VFS를 감싼다 — vfstrace"],["시연 4호","빌드 플래그만으로 I/O 로그"],["다음 주","계층을 뚫지 않고 옆으로 — vtab"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 두 장의 테이블 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 5, title: '두 장의 테이블', bridge: 'Pager가 xRead을 부르던 걸 봤다', q: 'OS 의존은 어디까지 숨겨져 있나?', n: 4, total: T, weekLabel: WK });
}

// ---------- S3 VFS란
{
  const s = p.addSlide();
  frame(p, s, { block: "VFS란", type: "T2", title: "VFS — OS 의존 코드를 숨기는 함수 포인터 테이블", n: 5, total: T, weekLabel: WK });
  s.addText("테이블\n두 개.", { x: MAR, y: 1.85, w: 4.4, h: 2.2, fontFace: F, fontSize: 54, bold: true, color: VT.main, margin: 0, lineSpacingMultiple: 1.05 });
  s.addText("sqlite3_vfs (연결 단위: 열기·삭제·난수·시계)\nsqlite3_io_methods (파일 단위: 읽기·쓰기·락)", { x: MAR + 0.05, y: 4.15, w: 4.9, h: 0.85, fontFace: MONO, fontSize: 12, bold: true, color: VT.deep, margin: 0, lineSpacingMultiple: 1.25 });
  rows3(p, s, [
    { lead: "이식성의 원리", desc: "core(pager·btree)는 OS를 부르지 않는다 — 테이블의 함수 포인터만 부른다 (os.h:13-15 \"abstract the underlying operating system\")" },
    { lead: "교체 가능성의 원리", desc: "테이블만 바꾸면 unix → win → memdb → 로그 찍는 shim — 같은 core, 다른 바닥" },
    { lead: "오늘의 증명", desc: "변경 4호: 빌드 플래그 하나로 vfstrace shim을 끼워 I/O 로그를 낸다 — core 0줄 수정" },
  ], { x: 5.55, y: 1.8, w: 7.3, rowH: 1.28 });
  band(p, s, "8계층의 맨 아래 — 2주 27장 표의 마지막 줄이 오늘 본문이다", { y: 6.0 });
  s.addNotes("계층 ⑧ 소개. '함수 포인터 테이블'이라는 단어를 이 장에서 확정 — 이후 60장까지 재사용.");
}

// ---------- S4 sqlite3_vfs 전체 표 (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T4", title: "struct sqlite3_vfs — 메서드 전체 (기준 표)", n: 6, total: T, weekLabel: WK });
  const flds = [
    ["iVersion", "= 3 (현재)"], ["szOsFile", "파일 객체 크기"], ["mxPathname", "최대 경로 길이"],
    ["pNext", "다음 등록 VFS"], ["zName", "VFS 이름"], ["pAppData", "구현 데이터"],
  ];
  flds.forEach((f2, i) => {
    const x = MAR + i * 2.06;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.56, w: 1.95, h: 0.62, rectRadius: 0.05, fill: { color: VT.soft }, line: { color: VT.mid, width: 1 } });
    s.addText([
      { text: f2[0], options: { fontFace: MONO, fontSize: 11, bold: true, color: VT.deep, breakLine: true } },
      { text: f2[1], options: { fontFace: F, fontSize: 9.5, color: C.muted } },
    ], { x: x + 0.1, y: 1.56, w: 1.8, h: 0.62, valign: "middle", margin: 0 });
  });
  s.addText("앞의 6필드(메서드 아님) · 아래는 메서드 16개 — 순서·이름 전부 원문 그대로 (sqlite3.h:1513)", { x: MAR, y: 2.28, w: 12.33, h: 0.28, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  tbl(p, s, {
    y: 2.62, rowH: 0.237, fs: 10.5,
    head: ["메서드", "인자 (원문 순서)", "하는 일", "ver"],
    colW: [2.5, 5.03, 3.8, 1.0],
    rows: [
      ["xOpen", "(pVfs, zName, sqlite3_file*, flags, pOutFlags)", "파일 열기 → io_methods 연결", "1"],
      ["xDelete", "(pVfs, zName, syncDir)", "삭제 (+디렉터리 sync 선택)", "1"],
      ["xAccess", "(pVfs, zName, flags, pResOut)", "존재·읽기·쓰기 가능 확인", "1"],
      ["xFullPathname", "(pVfs, zName, nOut, zOut)", "절대 경로로 정규화", "1"],
      ["xDlOpen / xDlError", "(pVfs, zFilename …)", "확장 로딩 (dlopen 계열)", "1"],
      ["xDlSym / xDlClose", "(pVfs, handle …)", "확장 기호 조회·해제", "1"],
      ["xRandomness", "(pVfs, nByte, zOut)", "난수 바이트 — 시드 공급", "1"],
      ["xSleep", "(pVfs, microseconds)", "마이크로초 대기", "1"],
      ["xCurrentTime", "(pVfs, double*)", "율리우스일 시각 (실수)", "1"],
      ["xGetLastError", "(pVfs, int, char*)", "마지막 OS 에러 문자열", "1"],
      ["xCurrentTimeInt64", "(pVfs, sqlite3_int64*)", "시각 (ms 정수) — 폴백 있음", "2"],
      ["xSetSystemCall", "(pVfs, zName, syscall_ptr)", "시스템콜 교체 (테스트용)", "3"],
      ["xGetSystemCall", "(pVfs, zName)", "시스템콜 조회", "3"],
      ["xNextSystemCall", "(pVfs, zName)", "시스템콜 순회", "3"],
    ],
  });
  s.addNotes("기준 표 1호. build/sqlite3.h:1513-1562 실측 — v1 12개 + v2 1개 + v3 3개 = 16 메서드. 인자 순서 그대로. 시험 범위 표로 인쇄 배포.");
}

// ---------- S5 파일 조작 메서드
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T2", title: "파일 조작 4형제 — xOpen · xDelete · xAccess · xFullPathname", n: 7, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.85, size: 12,
    header: "sqlite3.h : sqlite3_vfs 메서드 선언 · v3.54.1",
    lines: [
      "int (*xOpen)(sqlite3_vfs*, sqlite3_filename zName, sqlite3_file*,",
      "             int flags, int *pOutFlags);",
      "int (*xDelete)(sqlite3_vfs*, const char *zName, int syncDir);",
      "int (*xAccess)(sqlite3_vfs*, const char *zName, int flags, int *pResOut);",
      "int (*xFullPathname)(sqlite3_vfs*, const char *zName, int nOut, char *zOut);",
    ],
    hl: [0],
    note: "이름 다루는 4개는 전부 VFS에 — 경로 표기(OS별)를 core가 모르게 한다",
  });
  card(p, s, { x: MAR, y: 4.35, w: 6.0, h: 1.6, fill: C.tint, title: "xOpen이 계약의 심장", body: "성공·실패 무관 pMethods를 채운다(주석 실측) — 여기서 io_methods와 만난다 (11장 그림)", tY: 4.55, ts: 14.5 });
  card(p, s, { x: 6.8, y: 4.35, w: 6.03, h: 1.6, fill: C.tint2, title: "SQLITE_OPEN_* 플래그", body: "READONLY·READWRITE·CREATE·EXCLUSIVE·DELETEONCLOSE … 24장 unixOpen에서 open(2)으로 번역", tY: 4.55, ts: 14.5 });
  s.addNotes("xOpen 주석: pMethods는 open 실패에도 유효해야 함(sqlite3.h 실측). 24~25장 unixOpen과 연결.");
}

// ---------- S6 왜 난수·시간이 VFS에
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T2", title: "왜 난수·시계가 VFS에 있나 — OS에 의존하는 everything", n: 8, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.5, size: 11.5,
    header: "sqlite3.h : sqlite3_vfs 주석 · v3.54.1",
    lines: [
      "The xRandomness(), xSleep(), xCurrentTime(), and xCurrentTimeInt64()",
      "interfaces are not strictly a part of the filesystem, but they are",
      "included in the VFS structure for completeness.",
    ],
    hl: [2],
    note: "\"엄밀히는 파일시스템이 아니지만 편의상 포함\" — 원문 세 줄 그대로",
  });
  const items = [
    ["xRandomness", "시드 바이트 — tmp 파일명, sqlite3_randomness()", "재현성: PRNG 시드 고정 시 로그 재현 (14주)"],
    ["xSleep", "마이크로초 대기 — busy 처리", "모의 지연: 슬로우 디스크 흉내"],
    ["xCurrentTime(Int64)", "율리우스일 — now(), datetime()", "모의 시계: 시간 의존 쿼리 테스트"],
  ];
  items.forEach((it, i) => {
    const x = MAR + i * 4.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.75, w: 3.98, h: 1.9, rectRadius: 0.08, fill: { color: i === 0 ? VT.soft : C.tint2 }, line: { color: VT.mid, width: 1 }, shadow: shadow() });
    s.addText(it[0], { x: x + 0.22, y: 3.95, w: 3.55, h: 0.4, fontFace: MONO, fontSize: 13.5, bold: true, color: VT.deep, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: 4.42, w: 3.55, h: 0.55, fontFace: F, fontSize: 11.5, color: C.text, margin: 0 });
    s.addText(it[2], { x: x + 0.22, y: 5.05, w: 3.55, h: 0.5, fontFace: F, fontSize: 10.5, color: C.accentText, margin: 0 });
  });
  band(p, s, "\"OS에 물어봐야 하는 것\"은 전부 이 테이블로 — 시계와 주사위도 OS 자원이다 (14주 테스트 인프라)", { y: 6.1 });
  s.addNotes("os.c:273 실측 — sqlite3OsRandomness는 sqlite3Config.iPrngSeed가 있으면 VFS를 안 부르고 시드 복사. 재현 테스트의 뿌리.");
}

// ---------- S7 sqlite3_io_methods 전체 표 (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T4", title: "struct sqlite3_io_methods — 열린 파일의 메서드 (기준 표)", n: 9, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.5, w: 3.1, h: 0.5, rectRadius: 0.05, fill: { color: VT.soft }, line: { color: VT.mid, width: 1 } });
  s.addText("sqlite3_file { pMethods } — 748행", { x: MAR + 0.15, y: 1.5, w: 2.9, h: 0.5, valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: VT.deep, margin: 0 });
  s.addText("파일 객체의 첫 필드가 이 테이블을 가리킨다 · iVersion = 3 · 메서드 18개 순서·이름 원문 그대로 (sqlite3.h:854)", { x: 3.85, y: 1.5, w: 9.0, h: 0.5, valign: "middle", fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  tbl(p, s, {
    y: 2.14, rowH: 0.236, fs: 10.5,
    head: ["메서드", "시그니처 요약", "하는 일", "ver"],
    colW: [2.75, 4.78, 3.8, 1.0],
    rows: [
      ["xClose", "(id)", "닫기 (fd 지연 가능 — 37장)", "1"],
      ["xRead", "(id, pBuf, iAmt, iOfst)", "읽기 — offset 지정 (27장)", "1"],
      ["xWrite", "(id, pBuf, iAmt, iOfst)", "쓰기 — offset 지정 (29장)", "1"],
      ["xTruncate", "(id, size)", "크기 자르기", "1"],
      ["xSync", "(id, flags)", "내구화 fsync (30장)", "1"],
      ["xFileSize", "(id, pSize)", "현재 크기", "1"],
      ["xLock / xUnlock", "(id, eLock)", "범위 락 — 5단계 (36·37장)", "1"],
      ["xCheckReservedLock", "(id, pResOut)", "RESERVED 락 검사", "1"],
      ["xFileControl", "(id, op, pArg)", "제어 코드 (VACUUM 힌트 등)", "1"],
      ["xSectorSize", "(id)", "섹터 크기 (쓰기 결합)", "1"],
      ["xDeviceCharacteristics", "(id)", "장치 특성 (배치 원자성 등)", "1"],
      ["xShmMap", "(id, iPg, pgsz, …)", "WAL 공유메모리 매핑 (11주)", "2"],
      ["xShmLock", "(id, ofst, n, flags)", "WAL 락 — 8개 슬롯", "2"],
      ["xShmBarrier / xShmUnmap", "(id …)", "동기화 펜스 / 해제", "2"],
      ["xFetch / xUnfetch", "(id, iOfst, iAmt …)", "mmap 창 (선택)", "3"],
    ],
  });
  s.addNotes("기준 표 2호. build/sqlite3.h:854-878 실측 — v1 12 + v2 4 + v3 2 = 18 메서드. v1 12개가 다음 장(12장 요약)의 'OS가 하는 일 목록'.");
}

// ---------- S8 xRead/xWrite 시그니처
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T3", title: "xRead / xWrite — offset·amt 시그니처", n: 10, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.95, size: 12,
    header: "sqlite3.h : io_methods 선언 + src/pager.c : readDbPage 3095행 · v3.54.1",
    lines: [
      "int (*xRead)(sqlite3_file*, void*, int iAmt, sqlite3_int64 iOfst);",
      "int (*xWrite)(sqlite3_file*, const void*, int iAmt,",
      "              sqlite3_int64 iOfst);",
      "",
      "/* pager.c : readDbPage — 11주 24장의 그 호출점 */",
      "i64 iOffset = (pPg->pgno-1)*(i64)pPager->pageSize;",
      "rc = sqlite3OsRead(pPager->fd, pPg->pData,",
      "                   pPager->pageSize, iOffset);",
      "if( rc==SQLITE_IOERR_SHORT_READ ){",
      "  rc = SQLITE_OK;",
      "}",
    ],
    hl: [0, 6, 7],
    note: "iOfst = (페이지번호−1) × 페이지크기 — 10주 '파일=페이지 배열'이 그대로 인자로 온다",
  });
  card(p, s, { x: MAR, y: 5.2, w: 6.0, h: 1.6, fill: C.tint, title: "읽기 주체는 Pager", body: "readDbPage가 부른다 — B-Tree는 페이지 번호만 넘김 (13장 표)", tY: 5.4, ts: 14.5 });
  card(p, s, { x: 6.8, y: 5.2, w: 6.03, h: 1.6, fill: C.tint2, title: "짧은 읽기는 정상 취급", body: "파일 끝 넘어 읽으면 0으로 채움 — 28장에서 규약의 이유", tY: 5.4, ts: 14.5 });
  s.addNotes("인자 4개(핸들·버퍼·크기·오프셋)가 pread(2)와 1:1 — 27장 unixRead에서 확인. SHORT_READ→OK 변환도 실측(pager.c:3096).");
}

// ---------- S9 xSync·xLock·xShm*
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T2", title: "xSync · xLock/xUnlock · xShm* — 내구성·동시성·WAL", n: 11, total: T, weekLabel: WK });
  const cards9 = [
    ["xSync(id, flags)", "내구성", "SQLITE_SYNC_NORMAL / FULL (+DATAONLY) — 11주 커밋 파이프라인의 sync 두 번이 이걸 부른다 (30장 unixSync)", C.tint],
    ["xLock / xUnlock(id, eLock)", "동시성", "eLock 5단계 NONE→SHARED→RESERVED→PENDING→EXCLUSIVE — 11주 6장 상태머신의 실체 (32~37장)", VT.soft],
    ["xShmMap/xShmLock/…", "WAL", "-shm 공유메모리 8개 락 슬롯 (SQLITE_SHM_NLOCK=8) — 11주 wal-index의 기반 (os_unix.c:8558 assert 실측)", C.tint2],
  ];
  cards9.forEach((cd, i) => {
    const x = MAR + i * 4.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.75, w: 3.98, h: 2.6, rectRadius: 0.08, fill: { color: cd[3] }, line: { color: VT.mid, width: 1 }, shadow: shadow() });
    s.addText(cd[0], { x: x + 0.22, y: 1.95, w: 3.55, h: 0.62, fontFace: MONO, fontSize: 12.5, bold: true, color: VT.deep, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.22, y: 2.62, w: 1.3, h: 0.36, rectRadius: 0.05, fill: { color: VT.main } });
    s.addText(cd[1], { x: x + 0.22, y: 2.62, w: 1.3, h: 0.36, align: "center", valign: "middle", fontFace: F, fontSize: 11.5, bold: true, color: "FFFFFF", margin: 0 });
    s.addText(cd[2], { x: x + 0.22, y: 3.12, w: 3.55, h: 1.1, fontFace: F, fontSize: 11.5, color: C.text, margin: 0, lineSpacingMultiple: 1.12 });
  });
  rows3(p, s, [
    { lead: "ACID의 절반은 이 메서드들 위에", desc: "D(내구성)=xSync · I(격리)=xLock/xShmLock — 11주 개념이 전부 파일 연산으로 착지" },
  ], { y: 4.65, rowH: 0.85 });
  band(p, s, "Pager는 'sync하라·잠가라'라고만 말한다 — 무엇이 내구성인지는 VFS가 안다", { y: 6.0 });
  s.addNotes("11주와의 접점 3개 정리. SHM 락 WRITE/CKPT/RECOVER/READ0-4/DMS는 34장 지도의 -shm 영역과 연결.");
}

// ---------- S10 iVersion 후방 호환
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T2", title: "iVersion — 구조체 끝에만 추가하는 후방 호환 관례", n: 12, total: T, weekLabel: WK });
  const steps10 = [
    ["버전 1", "v1 메서드 블록 (vfs 12 · io 12)", VT.pale, VT.tx, 7.2],
    ["버전 2 추가", "xCurrentTimeInt64 · xShm* 4개", VT.mid, "FFFFFF", 9.0],
    ["버전 3 추가", "x*SystemCall 3개 · xFetch/xUnfetch", VT.main, "FFFFFF", 10.73],
  ];
  steps10.forEach((st, i) => {
    const y = 1.8 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR + i * 0.55, y, w: st[4], h: 0.64, rectRadius: 0.06, fill: { color: st[2] }, shadow: shadow() });
    s.addText(st[0], { x: MAR + i * 0.55 + 0.2, y: y + 0.05, w: st[4] - 0.4, h: 0.26, fontFace: F, fontSize: 12.5, bold: true, color: st[3], margin: 0 });
    s.addText(st[1], { x: MAR + i * 0.55 + 0.2, y: y + 0.33, w: st[4] - 0.4, h: 0.28, fontFace: MONO, fontSize: 10.5, color: st[3], margin: 0 });
  });
  s.addText("iVersion 필드가 어디까지 읽어도 되는지 알린다 — 끝에 붙이기만 하면 예전 코드는 그 아래를 안 본다", { x: MAR, y: 4.08, w: 12.33, h: 0.28, fontFace: F, fontSize: 12.5, bold: true, color: C.muted, margin: 0 });
  codePanel(p, s, {
    y: 5.05, h: 1.15, size: 11.5,
    header: "sqlite3.h : struct sqlite3_vfs 끝 주석 · v3.54.1",
    lines: [
      "** New fields may be appended in future versions.  The iVersion",
      "** value will increment whenever this happens.",
    ],
    hl: [1],
    note: "필드 삽입 금지·삭제 금지 — C 구조체로 만드는 API 진화 규칙 (io_methods 끝에도 동일 문구 실측)",
  });
  s.addNotes("os.c:295 실측 — iVersion>=2 && 포인터 NULL 검사 후 xCurrentTimeInt64, 아니면 xCurrentTime 폴백. NULL 허용이 관례의 일부.");
}

// ---------- S11 두 테이블 관계 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T4", title: "두 테이블의 관계 — vfs → xOpen → 파일 → io_methods", n: 13, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 2.0, w: 2.35, h: 0.85, txt: "sqlite3 (db)", fill: C.primDeep, fs: 13 });
  glab(s, { x: 0.75, y: 2.9, w: 2.2, txt: "db->pVfs", align: "center" });
  arrow(p, s, 3.05, 2.42, 3.75, 2.42, { width: 2.5 });
  gbox(s, { x: 3.75, y: 1.62, w: 3.3, h: 1.6, txt: "sqlite3_vfs  (16 메서드)\niVersion 3 · zName \"unix\"", fill: VT.main, fs: 12 });
  glab(s, { x: 7.08, y: 2.03, w: 1.25, txt: "xOpen(zName…)", fs: 9 });
  arrow(p, s, 7.05, 2.42, 8.35, 2.42, { width: 2.5 });
  gbox(s, { x: 8.35, y: 1.62, w: 2.15, h: 1.6, txt: "sqlite3_file (+서브클래스)\npMethods — 첫 필드", fill: VT.soft, fs: 11, lineC: VT.mid });
  arrow(p, s, 10.5, 2.42, 11.35, 2.42, { width: 2.5 });
  gbox(s, { x: 11.35, y: 1.62, w: 1.48, h: 1.6, txt: "io_methods\n18 메서드", fill: VT.main, fs: 10.5 });
  glab(s, { x: 10.5, y: 2.56, w: 0.85, txt: "pMethods", fs: 9 });
  const flow11 = [
    ["Pager", "readDbPage (11주)", C.tint, null],
    ["sqlite3OsRead", "os.c 한 줄 래퍼 (14장)", C.tint, null],
    ["xRead", "io_methods 슬롯", VT.main, "FFFFFF"],
    ["unixRead", "os_unix.c (27장)", VT.deep, "FFFFFF"],
    ["pread(2)", "Linux", C.codeBg, C.codeHl],
  ];
  flow11.forEach((f2, i) => {
    const x = 0.7 + i * 2.55;
    gbox(s, { x, y: 4.15, w: 2.3, h: 0.95, txt: f2[0], fill: f2[2], fs: 12.5, tc: f2[3] || VT.tx });
    glab(s, { x, y: 5.15, w: 2.3, txt: f2[1], mono: false, c: C.muted, fs: 9.5 });
    if (i < 4) arrow(p, s, x + 2.31, 4.62, x + 2.54, 4.62, { width: 2 });
  });
  band(p, s, "vfs는 '어떻게 열까', io_methods는 '열린 파일에 뭘 할까' — 생성(xOpen)과 사용(xRead)의 두 단계", { y: 5.85 });
  s.addNotes("기준 그림 3호. 두 테이블이 만나는 유일한 접점 = xOpen이 채우는 pMethods. 19장(전역 리스트)·40장(shim 겹침)에서 같은 그림이 진화.");
}

// ---------- S12 요약: 12개 메서드
{
  const s = p.addSlide();
  frame(p, s, { block: "sqlite3_vfs · io_methods", type: "T2", title: "\"OS가 하는 일의 목록\" — io_methods 버전 1의 12개", n: 14, total: T, weekLabel: WK });
  const m12 = [
    ["xClose", "닫기"], ["xRead", "읽기"], ["xWrite", "쓰기"], ["xTruncate", "자르기"],
    ["xSync", "내구화"], ["xFileSize", "크기"], ["xLock", "잠그기"], ["xUnlock", "풀기"],
    ["xCheckReservedLock", "예약 검사"], ["xFileControl", "제어"], ["xSectorSize", "섹터"], ["xDeviceCharacteristics", "장치 특성"],
  ];
  m12.forEach((m, i) => {
    const x = MAR + (i % 4) * 3.12, y = 1.7 + Math.floor(i / 4) * 1.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.95, h: 0.88, rectRadius: 0.07, fill: { color: i % 4 === 1 ? VT.soft : C.tint2 }, line: { color: VT.mid, width: 1 }, shadow: shadow() });
    s.addText(m[0], { x: x + 0.18, y: y + 0.12, w: 2.6, h: 0.4, fontFace: MONO, fontSize: 12.5, bold: true, color: VT.deep, margin: 0 });
    s.addText(m[1], { x: x + 0.18, y: y + 0.5, w: 2.6, h: 0.32, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  rows3(p, s, [
    { lead: "12개면 파일의 전부", desc: "열린 파일에 대해 할 수 있는 일 — 생성·삭제는 vfs 쪽 4형제(5장)가 담당" },
    { lead: "v2·v3는 부록", desc: "xShm*(WAL)과 xFetch(mmap)는 성능·기능 추가 — 없어도 rollback 모드는 완전 동작" },
  ], { y: 4.7, rowH: 0.8 });
  band(p, s, "읽고 쓰고 sync하고 잠근다 — 데이터베이스 파일 I/O의 전체 목록", { y: 6.4 });
  s.addNotes("v1 12개 암기 목록. xRead 강조(다음 장 os.c 래퍼로 바로 연결).");
}

// ---------- D2 섹션: os.c — 한 줄 래퍼와 등록 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 5, title: "os.c — 한 줄 래퍼와 등록", bridge: "테이블의 생김새를 봤다", q: "호출은 어떻게 테이블로 흘러가나?", n: 15, total: T, weekLabel: WK });
}

// ---------- S13 메서드 호출 주체 표 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "os.c · 래퍼 층", type: "T2", title: "누가 언제 부르나 — 계층 × 메서드 호출 주체", n: 16, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, rowH: 0.44, fs: 11.5,
    head: ["메서드", "부르는 주체 (실측)", "시점"],
    colW: [2.7, 5.83, 3.8],
    rows: [
      ["xOpen", "sqlite3PagerOpen ← sqlite3BtreeOpen ← openDatabase", "연결 열 때 (2주 36장)"],
      ["xRead", "readDbPage (pager.c:3095)", "캐시 미스 — 페이지 읽기"],
      ["xWrite", "pager_write_pagelist (pager.c)", "커밋 1단계·체크포인트"],
      ["xSync", "CommitPhaseOne (pager.c:1451·2135)", "커밋 sync — 저널·DB 순"],
      ["xLock / xUnlock", "pagerLockCb… pager.c:1166·1141", "트랜잭션 시작·종료"],
      ["xFileSize", "sqlite3PagerSharedLock (헤더 판별)", "첫 읽기 — 파일 인식"],
      ["xDelete / xAccess", "저널 삭제·존재 확인 (pager.c)", "커밋 2단계·롤백"],
    ],
  });
  band(p, s, "호출 주체는 죄다 ⑦ Pager — B-Tree 이상은 파일이 없는 세계 (13장 원칙: 단방향)", { y: 6.15 });
  s.addNotes("전 줄 grep 실측(pager.c). xOpen 경로는 2주 35~36장 회상 — VFS 선택 후 BtreeOpen이 pVfs를 넘김.");
}

// ---------- S14 sqlite3OsRead (T5)
{
  const s = p.addSlide();
  frame(p, s, { block: "os.c · 래퍼 층", type: "T5", title: "sqlite3OsRead — 전체가 한 줄인 디스패처", n: 17, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["readDbPage (pager.c)", "sqlite3OsRead", "xRead ← pMethods", "unixRead (os_unix.c)"],
    cur: 1,
    header: "src/os.c : sqlite3OsRead 88행 · v3.54.1",
    lines: [
      "int sqlite3OsRead(sqlite3_file *id, void *pBuf,",
      "                  int amt, i64 offset){",
      "  DO_OS_MALLOC_TEST(id);",
      "  return id->pMethods->xRead(id, pBuf, amt, offset);",
      "}",
      "",
      "// DO_OS_MALLOC_TEST: OOM 주입 후크 — SQLITE_TEST 빌드만",
      "// (os.c:59-78, 14주 회수 예정)",
    ],
    hl: [3],
    note: "조건문 없음 — if(os)도 없고 switch(플랫폼)도 없다. 함수 포인터 한 번으로 유닉스든 윈도든 shim이든 같은 코드",
  });
  s.addNotes("11주 24장이 부르던 바로 그 함수의 몸통. 4줄짜리 함수가 계층 경계 전부 — stack의 3층(xRead)은 테이블 슬롯임을 설명.");
}

// ---------- S15 래퍼 가족 표
{
  const s = p.addSlide();
  frame(p, s, { block: "os.c · 래퍼 층", type: "T2", title: "래퍼 가족 — os.c의 sqlite3Os* 전부 (실측)", n: 18, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, rowH: 0.335, fs: 11,
    head: ["os.c 래퍼 (줄)", "위임", "하는 일"],
    colW: [4.53, 3.6, 4.2],
    rows: [
      ["sqlite3OsClose (82)", "xClose", "닫기 + pMethods=0 (더블 클로즈 방지)"],
      ["sqlite3OsRead (88)", "xRead", "읽기 — 14장 주인공"],
      ["sqlite3OsWrite (92)", "xWrite", "쓰기"],
      ["sqlite3OsTruncate (96)", "xTruncate", "자르기"],
      ["sqlite3OsSync (99)", "xSync", "flags==0이면 부르지도 않는 절약"],
      ["sqlite3OsFileSize (103)", "xFileSize", "크기"],
      ["sqlite3OsLock (107) / Unlock (112)", "xLock/xUnlock", "assert로 5단계 순서 검증"],
      ["sqlite3OsOpen (215)", "xOpen", "flags & 0x1087f7f 마스크 실측"],
      ["sqlite3OsDelete (233) / Access (238)", "xDelete/xAccess", "삭제·존재 확인"],
      ["sqlite3OsFullPathname (247)", "xFullPathname", "zPathOut[0]=0 초기화 후 위임"],
      ["sqlite3OsRandomness (273) / Sleep (284)", "xRandomness/xSleep", "시드 고정 시 VFS 우회(실측)"],
      ["sqlite3OsCurrentTimeInt64 (290)", "xCurrentTimeInt64", "iVersion<2면 xCurrentTime 폴백"],
    ],
  });
  s.addNotes("os.c 447줄의 거의 전부가 이 표 — 각 3~5줄. sqlite3OsSync의 flags 검사, OsLock의 assert가 읽을거리.");
}

// ---------- S16 os.c의 역할
{
  const s = p.addSlide();
  frame(p, s, { block: "os.c · 래퍼 층", type: "T2", title: "os.c의 역할 — 조건문 없는 인라인 디스패치", n: 19, total: T, weekLabel: WK });
  s.addText("447줄", { x: MAR, y: 1.75, w: 4.6, h: 1.2, fontFace: F, fontSize: 66, bold: true, color: VT.main, margin: 0 });
  s.addText("os.c 전체 — #if SQLITE_OS_* 하나 없음", { x: MAR + 0.05, y: 3.0, w: 4.8, h: 0.4, fontFace: F, fontSize: 14, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "컴파일 벽이 아니라 런타임 벽", desc: "플랫폼 갈래는 os_setup.h(#if) — os.c는 어떤 OS인지 묻지 않고 포인터만 따라간다" },
    { lead: "테스트 후크 한 곳", desc: "DO_OS_MALLOC_TEST — SQLITE_TEST 빌드에서 malloc 실패를 흉내 (14주 OOM 주입의 씨앗)" },
    { lead: "VFS 등록부도 여기", desc: "vfsList 연결 리스트 + sqlite3_vfs_register/find — 17~19장 주제" },
  ], { x: 5.55, y: 1.8, w: 7.3, rowH: 1.28 });
  band(p, s, "core와 OS 사이의 접착제는 447줄이면 충분하다 — 나머지는 전부 os_unix.c(8,589줄)", { y: 6.0 });
  s.addNotes("os.c 규모 실측(wc -l). os_unix.c와 대비 — '래퍼는 얇고 구현은 두껍다'.");
}

// ---------- S17 sqlite3_vfs_register
{
  const s = p.addSlide();
  frame(p, s, { block: "등록과 선택", type: "T5", title: "sqlite3_vfs_register — 연결 리스트에 끼우기", n: 20, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 3.3, size: 11.5,
    header: "src/os.c : sqlite3_vfs_register 408행 · v3.54.1 (핵심부)",
    lines: [
      "static sqlite3_vfs * SQLITE_WSD vfsList = 0;   /* 355행 */",
      "",
      "int sqlite3_vfs_register(sqlite3_vfs *pVfs, int makeDflt){",
      "  sqlite3_mutex_enter(mutex);",
      "  vfsUnlink(pVfs);              /* 중복 등록 방지 */",
      "  if( makeDflt || vfsList==0 ){",
      "    pVfs->pNext = vfsList;      /* 머리 삽입 */",
      "    vfsList = pVfs;",
      "  }else{",
      "    pVfs->pNext = vfsList->pNext;  /* 두 번째 자리 */",
      "    vfsList->pNext = pVfs;",
      "  }",
      "  sqlite3_mutex_leave(mutex);",
      "  return SQLITE_OK;",
    ],
    hl: [6, 7, 10],
    note: "makeDflt=1이면 머리에(=기본), 아니면 기본을 해치지 않게 두 번째에 — 리스트 순서 자체가 우선순위",
  });
  mini(s, { x: MAR, y: 5.6, w: 6.0, h: 1.3, title: "뮤텍스로 보호", desc: "STATIC_MAIN 뮤텍스 — 여러 스레드가 동시 등록해도 리스트가 안 깨진다 (find도 같은 락)", fill: C.tint2 });
  mini(s, { x: 6.8, y: 5.6, w: 6.03, h: 1.3, title: "공개 API이기도", desc: "응용이 직접 커스텀 VFS를 등록하는 정식 문 — vfstrace가 시연에서 쓸 바로 그 문 (42장)", fill: VT.soft });
  s.addNotes("14줄 발췌. vfsUnlink가 먼저 — 같은 VFS 재등록은 이동 취급. 19장 그림의 데이터가 되는 리스트.");
}

// ---------- S18 sqlite3_vfs_find
{
  const s = p.addSlide();
  frame(p, s, { block: "등록과 선택", type: "T5", title: "sqlite3_vfs_find — 이름 또는 기본 조회", n: 21, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.9, size: 11.5,
    header: "src/os.c : sqlite3_vfs_find 362행 · v3.54.1 (핵심부)",
    lines: [
      "sqlite3_vfs *sqlite3_vfs_find(const char *zVfs){",
      "  sqlite3_mutex_enter(mutex);",
      "  for(pVfs = vfsList; pVfs; pVfs=pVfs->pNext){",
      "    if( zVfs==0 ) break;      /* 이름 없음 = 머리 = 기본 */",
      "    if( strcmp(zVfs, pVfs->zName)==0 ) break;",
      "  }",
      "  sqlite3_mutex_leave(mutex);",
      "  return pVfs;   /* 못 찾으면 0 */",
      "}",
      "",
      "/* 2주 35장 회상 — openDatabase 안에서 */",
      "*ppVfs = sqlite3_vfs_find(zVfs);   /* main.c:3351 */",
    ],
    hl: [3, 4],
    note: "\"unix\" \"win\" \"memdb\"… zName과 문자열 비교 — 2주 openDatabase가 부르던 함수의 실체",
  });
  card(p, s, { x: MAR, y: 5.15, w: 6.0, h: 1.6, fill: C.tint, title: "zVfs==0의 의미", body: "기본 VFS(리스트 머리) — open_v2의 4번째 인자를 안 주면 이 경로", tY: 5.35, ts: 14.5 });
  card(p, s, { x: 6.8, y: 5.15, w: 6.03, h: 1.6, fill: C.tint2, title: "URI로도 지정", body: "file:test.db?vfs=unix-excl — sqlite3ParseUri가 같은 find를 부른다 (22장)", tY: 5.35, ts: 14.5 });
  s.addNotes("2주 35장의 약속 상환. find가 0을 반환하면 CANTOPEN — 17장 register와 같은 뮤텍스로 리스트 보호.");
}

// ---------- S19 VFS 전역 상태 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "등록과 선택", type: "T4", title: "전역 상태 — 등록된 VFS 리스트 (기준 그림)", n: 22, total: T, weekLabel: WK });
  s.addText("vfsList (os.c:355 전역 static) →", { x: MAR, y: 1.72, w: 5.5, h: 0.32, fontFace: MONO, fontSize: 12, bold: true, color: C.accentText, margin: 0 });
  const chain = [
    ["trace\n(shim)", "시연에서 등록", VT.pale, VT.tx, true],
    ["unix", "기본 ●", VT.main, "FFFFFF", false],
    ["unix-none", "락 없음", VT.soft, VT.tx, false],
    ["unix-excl", "배타 락", VT.soft, VT.tx, false],
    ["unix-posix …", "변형들", VT.soft, VT.tx, false],
  ];
  chain.forEach((n2, i) => {
    const x = MAR + i * 2.52;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.15, w: 2.25, h: 1.0, rectRadius: 0.07, fill: { color: n2[2] }, line: n2[4] ? { color: C.accent, width: 1.5, dashType: "dash" } : undefined, shadow: n2[4] ? undefined : shadow() });
    s.addText(n2[0], { x, y: 2.15, w: 2.25, h: 1.0, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: n2[3], margin: 0 });
    glab(s, { x, y: 3.34, w: 2.25, txt: n2[1], mono: false, c: n2[4] ? C.accentText : C.muted, fs: 10 });
    if (i < chain.length - 1) arrow(p, s, x + 2.26, 2.65, x + 2.51, 2.65, { width: 2 });
  });
  rows3(p, s, [
    { lead: "누가 채우나", desc: "sqlite3_os_init (os_unix.c:8451) — aVfs[] 배열을 for 루프로 등록, i==0이 기본 (os_unix.c:8536 실측)" },
    { lead: "머리 = 기본", desc: "register(makeDflt=1)는 머리 삽입 — 시연에서 trace가 unix 앞에 서는 이유" },
    { lead: "조회는 순회", desc: "find는 strcmp로 끝까지 — 이름 하나가 리스트 전체의 키" },
  ], { y: 3.85, rowH: 0.8 });
  band(p, s, "OS마다 다른 초기 묶음: unix계열 4개+ · win 1개 — 같은 리스트, 다른 내용물", { y: 6.35 });
  s.addNotes("기준 그림 4호. 점선 trace는 시연(53장)에서 등장할 예정임을 표시. 9~12주에서 본 '기본 VFS'의 실체가 이 리스트 머리.");
}

// ---------- S20 빌드 타임 선택
{
  const s = p.addSlide();
  frame(p, s, { block: "등록과 선택", type: "T2", title: "빌드 타임 갈래 — os_setup.h의 #if 4줄", n: 23, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.7, size: 11.5,
    header: "src/os_setup.h : 플랫폼 판별 · v3.54.1",
    lines: [
      "#if SQLITE_OS_KV+1<=1  && SQLITE_OS_OTHER+1<=1 && \\",
      "    SQLITE_OS_WIN+1<=1 && SQLITE_OS_UNIX+1<=1",
      "#  if defined(_WIN32) || defined(WIN32) || defined(__CYGWIN__) …",
      "#    define SQLITE_OS_WIN 1",
      "#    define SQLITE_OS_UNIX 0",
      "#  else",
      "#    define SQLITE_OS_WIN 0",
      "#    define SQLITE_OS_UNIX 1",
      "#  endif",
      "#endif",
      "/* SQLITE_OS_OTHER=1이면 응용이 VFS를 직접 제공 */",
    ],
    hl: [3, 7],
    note: "매크로 4개 중 정확히 하나만 1 — os_unix.c:47 \"#if SQLITE_OS_UNIX\"가 파일 전체를 감싼다 (8,589행)",
  });
  card(p, s, { x: MAR, y: 5.0, w: 6.0, h: 1.6, fill: C.tint, title: "T3 매크로 갈래 규칙 회상", body: "\"#if는 갈래에만\" — 5주 파서 갈래와 같은 규칙: 컴파일 세계를 가르는 결정만 전처리기에", tY: 5.2, ts: 14 });
  card(p, s, { x: 6.8, y: 5.0, w: 6.03, h: 1.6, fill: C.tint2, title: "빌드 세계 2개", body: "① 이식 갈래(SQLITE_OS_*) — 컴파일 타임  ② VFS 교체(register) — 런타임. 같은 '갈아끼우기'의 두 층", tY: 5.2, ts: 14 });
  s.addNotes("원문 규칙 회상 슬라이드. os_setup.h:41-49 실측. SQLITE_OS_KV(로우스토어 kvvfs)도 이름만 소개.");
}

// ---------- S21 os.h 인터페이스
{
  const s = p.addSlide();
  frame(p, s, { block: "등록과 선택", type: "T2", title: "os.h — 컴파일 벽: 나머지 코드는 unix/win을 모른다", n: 24, total: T, weekLabel: WK });
  const files21 = ["pager.c", "btree.c", "vdbe.c", "select.c", "main.c"];
  files21.forEach((f2, i) => {
    const x = 0.7 + i * 2.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.7, w: 1.85, h: 0.52, rectRadius: 0.06, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(f2, { x, y: 1.7, w: 1.85, h: 0.52, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
    arrow(p, s, x + 0.92, 2.24, 6.665 + (i % 3 - 1) * 0.5, 2.85, { color: VT.mid, width: 1.25 });
  });
  s.addText("src/의 모든 .c — sqliteInt.h가 os.h를 포함", { x: 0.7, y: 1.38, w: 6.5, h: 0.28, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  gbox(s, { x: 3.4, y: 2.88, w: 6.5, h: 0.95, txt: "os.h  —  sqlite3Os* 래퍼 원형 + 락 상수", fill: VT.main, fs: 13.5 });
  const impl = [["os_unix.c", "SQLITE_OS_UNIX=1", VT.deep], ["os_win.c", "SQLITE_OS_WIN=1", VT.deep], ["(응용 제공)", "SQLITE_OS_OTHER=1", "8B98A8"]];
  impl.forEach((im, i) => {
    const x = 1.7 + i * 3.3;
    arrow(p, s, 6.65 - 1.4 + i * 1.4, 3.85, x + 1.35, 4.45, { color: VT.mid, width: 1.5 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 4.5, w: 2.7, h: 0.85, rectRadius: 0.07, fill: { color: im[2] }, shadow: shadow() });
    s.addText([
      { text: im[0], options: { fontFace: MONO, fontSize: 12.5, bold: true, color: "FFFFFF", breakLine: true } },
      { text: im[1], options: { fontFace: MONO, fontSize: 10, color: VT.pale } },
    ], { x, y: 4.5, w: 2.7, h: 0.85, align: "center", valign: "middle", margin: 0 });
  });
  s.addText("벽 아래 파일들은 sqlite3_file/sqlite3_vfs 이상은 서로 모른다 — 심볼·헤더·개념 전부 아래로만 (2주 31장 원칙의 VFS판)", { x: 1.3, y: 5.6, w: 10.7, h: 0.35, align: "center", fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  band(p, s, "os.h:13-15 실측 — \"attempt to abstract the underlying operating system\"", { y: 6.15 });
  s.addNotes("컴파일 벽 그림. pager.c가 os_unix.c 심볼을 참조할 방법이 없음 — 링크 의존성도 단방향. 2주 31장 단방향 원칙 회수.");
}

// ---------- S22 VFS 선택 우선순위 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "등록과 선택", type: "T2", title: "VFS 선택 우선순위 — 누가 정하나", n: 25, total: T, weekLabel: WK });
  const pri = [
    ["① URI 파라미터", "file:test.db?vfs=memdb", "sqlite3ParseUri가 zVfs를 뽑아 find", C.tint],
    ["② open_v2 4번째 인자", "sqlite3_open_v2(…, \"unix-excl\")", "직접 이름 지정 — 2주 33장 원형의 마지막 인자", VT.soft],
    ["③ 기본 VFS", "zVfs==0 → 리스트 머리", "register(makeDflt=1)이 정한 머리 (unix)", C.tint2],
  ];
  pri.forEach((pr, i) => {
    const y = 1.75 + i * 1.25;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.08, rectRadius: 0.08, fill: { color: pr[3] }, line: { color: VT.mid, width: 1 }, shadow: shadow() });
    s.addText(pr[0], { x: MAR + 0.3, y: y + 0.12, w: 3.6, h: 0.45, fontFace: F, fontSize: 16, bold: true, color: VT.deep, margin: 0 });
    s.addText(pr[2], { x: MAR + 0.3, y: y + 0.58, w: 8.5, h: 0.4, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
    s.addText(pr[1], { x: 9.0, y, w: 3.13, h: 1.08, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: VT.deep, margin: 0 });
    if (i < 2) arrow(p, s, 1.0, y + 1.09, 1.0, y + 1.24, { width: 1.5 });
  });
  rows3(p, s, [
    { lead: "셋 다 같은 곳에서 만난다", desc: "sqlite3ParseUri → sqlite3_vfs_find (main.c) — 2주 open 추적 35장의 그림이 완성되는 자리" },
  ], { y: 5.48, rowH: 0.75 });
  band(p, s, "\"어떤 VFS?\"는 여는 순간 딱 한번 — 이후 모든 I/O는 그 결정을 따른다", { y: 6.55 });
  s.addNotes("2주 그림과 연결(과제 이행). 셸에서 -vfs NAME 옵션도 ②경로(실측 shell.c.in). PRAGMA database_list의 file열에 vfs=가 보이는 이유.");
}

// ---------- D3 섹션: os_unix.c — 실제 시스템콜 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 5, title: "os_unix.c — 실제 시스템콜", bridge: "디스패치의 원리를 봤다", q: "리눅스에서 실제로 무슨 일이 나나?", n: 26, total: T, weekLabel: WK });
}

// ---------- S23 os_unix.c 개관
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T2", title: "os_unix.c 개관 — 플랫폼 파일의 생김새", n: 27, total: T, weekLabel: WK });
  s.addText("8,589줄", { x: MAR, y: 1.72, w: 5.2, h: 1.15, fontFace: F, fontSize: 60, bold: true, color: VT.main, margin: 0 });
  s.addText("src/ 5위 (2주 41장 실측와 동일) · #if SQLITE_OS_UNIX로 전체가 감싸인 한 덩어리", { x: MAR + 0.05, y: 2.92, w: 5.4, h: 0.6, fontFace: F, fontSize: 12.5, color: C.muted, margin: 0 });
  const parts = [
    ["aSyscall[29]", "시스템콜 재정의 테이블 — open·pread·fsync… 함수 포인터로 (xSetSystemCall로 교체 가능)"],
    ["division(주석 장)", "헤더·syscalls·Inode·Locking·Shm·I/O 메서드… 섹션 주석이 목차"],
    ["unixVfs aVfs[]", "unix·unix-none·unix-excl·unix-dotfile… 여러 VFS가 한 파일에 (19장)"],
  ];
  parts.forEach((pt, i) => {
    const y = 1.72 + i * 0.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.1, y, w: 6.73, h: 0.82, rectRadius: 0.07, fill: { color: i === 0 ? VT.soft : C.tint2 }, line: { color: VT.mid, width: 1 } });
    s.addText(pt[0], { x: 6.32, y: y + 0.08, w: 6.3, h: 0.34, fontFace: MONO, fontSize: 12.5, bold: true, color: VT.deep, margin: 0 });
    s.addText(pt[1], { x: 6.32, y: y + 0.42, w: 6.3, h: 0.36, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  codePanel(p, s, {
    y: 4.7, h: 1.0, size: 11.5,
    header: "src/os_unix.c : aSyscall 검증 · v3.54.1",
    lines: [
      "assert( ArraySize(aSyscall)==29 );   /* 8552행 — 티켓 bb3a86e890c8e96ab */",
    ],
    hl: [0],
    note: "시스템콜도 함수 포인터다 — \"테이블 두 개\"의 셋째 테이블(교체용)",
  });
  s.addNotes("규모·구성 소개. 큰 파일은 장(division)으로 읽는다(2주 전략 회상). aSyscall 29개 — osOpen 등으로 재정의해 포팅 흔적 제거.");
}

// ---------- S24 unixOpen ① 플래그 변환 표
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T5", title: "unixOpen ① — SQLITE_OPEN_* → open(2) 플래그 번역표", n: 28, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, rowH: 0.42, fs: 11.5,
    head: ["SQLITE_OPEN_* (isXxx 변수)", "open(2) 플래그", "의미"],
    colW: [4.63, 3.3, 4.4],
    rows: [
      ["isReadonly →", "O_RDONLY", "읽기 전용"],
      ["isReadWrite →", "O_RDWR", "읽기·쓰기"],
      ["isCreate →", "O_CREAT", "없으면 생성"],
      ["isExclusive →", "O_EXCL | O_NOFOLLOW", "생성 강제 + 심볼릭 링크 거부"],
      ["(항상) →", "O_LARGEFILE | O_BINARY | O_NOFOLLOW", "대용량·이식·보안 기본값"],
    ],
    hlRow: 4,
  });
  codePanel(p, s, {
    y: 4.62, h: 1.35, size: 11.5,
    header: "src/os_unix.c : unixOpen 6667-6672행 · v3.54.1",
    lines: [
      "if( isReadonly )  openFlags |= O_RDONLY;",
      "if( isReadWrite ) openFlags |= O_RDWR;",
      "if( isCreate )    openFlags |= O_CREAT;",
      "if( isExclusive ) openFlags |= (O_EXCL|O_NOFOLLOW);",
      "openFlags |= (O_LARGEFILE|O_BINARY|O_NOFOLLOW);",
    ],
    hl: [4],
    note: "if 5줄이 번역의 전부 — O_NOFOLLOW는 심볼릭 링크 공격 차단 (원문 그대로)",
  });
  s.addNotes("6667-6672행 실측. '번역' 은유 — 코어 플래그와 OS 플래그가 1:1 대응 안 되는 부분(OR 결합)이 포인트.");
}

// ---------- S25 unixOpen ②
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T5", title: "unixOpen ② — robust_open 호출과 실패 처리", n: 29, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3OsOpen", "xOpen (unixVfs)", "unixOpen"],
    cur: 2,
    header: "src/os_unix.c : unixOpen 6712행 부근 · v3.54.1",
    lines: [
      "fd = robust_open(zName, openFlags, openMode);",
      "if( fd<0 ){",
      "  int rc2 = unixLogError(SQLITE_CANTOPEN_BKPT,",
      "                          \"open\", zName);",
      "  if( rc==SQLITE_OK ) rc = rc2;",
      "  goto open_finished;",
      "}",
      "…",
      "/* 쓰기 실패 시 읽기 전용으로 강등 (6715-) */",
      "flags  &= ~(SQLITE_OPEN_READWRITE|SQLITE_OPEN_CREATE);",
      "flags  |= SQLITE_OPEN_READONLY;",
      "if( pOutFlags ){ *pOutFlags = flags; }  /* 결과 보고 */",
    ],
    hl: [0, 9, 10],
    note: "robust_open은 EINTR 재시도 루프 — open도 '그냥' 부르지 않는다. 강등된 사실은 outFlags로 코어에 통보",
  });
  s.addNotes("6712행 호출과 6715-6719 강등 실측. read-only 파일 열기 성공 경로. 다음 장: 성공하면 unixFile 핸들이 만들어진다.");
}

// ---------- S26 unixFile 구조체
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T2", title: "unixFile — 메서드 테이블이 붙은 핸들 (이름만)", n: 30, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.6, size: 12,
    header: "src/os_unix.c : struct unixFile 257행 · v3.54.1 (앞부분)",
    lines: [
      "struct unixFile {",
      "  sqlite3_io_methods const *pMethod;  /* Always the first entry */",
      "  sqlite3_vfs *pVfs;                  /* The VFS that created */",
      "  unixInodeInfo *pInode;              /* locks on this inode */",
      "  int h;                              /* The file descriptor */",
      "  unsigned char eFileLock;            /* lock held on this fd */",
      "  ...  /* zPath · pShm · mmap 영역 등 */",
      "};",
    ],
    hl: [1, 3, 4],
    note: "sqlite3_file의 서브클래스 — 첫 필드가 pMethods(업캐스트 규칙), 그 옆에 fd와 락 상태가 산다",
  });
  card(p, s, { x: MAR, y: 4.85, w: 6.0, h: 1.6, fill: C.tint, title: "\"Always the first entry\"", body: "C 상속 관례 — (sqlite3_file*)로 캐스팅해도 pMethods를 찾을 수 있어야 (vfstrace_file도 같은 규칙, 41장)", tY: 5.05, ts: 14 });
  card(p, s, { x: 6.8, y: 4.85, w: 6.03, h: 1.6, fill: C.tint2, title: "szOsFile의 존재 이유", body: "vfs.szOsFile = sizeof(unixFile) — 코어가 연결마다 이 크기만큼 미리 할당 (실측 UNIXVFS 8476)", tY: 5.05, ts: 14 });
  s.addNotes("필드 5개 규칙 적용(2주 23장). pInode는 33장 주인공. '이름만' 슬라이드 — 나머지 필드는 필요한 장에서.");
}

// ---------- S27 unixRead
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T5", title: "unixRead — pread(2)로 정확히 그 오프셋 읽기", n: 31, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["readDbPage (pager.c)", "sqlite3OsRead", "unixRead", "seekAndRead → osPread"],
    cur: 2,
    header: "src/os_unix.c : seekAndRead 3463행 + unixRead 3512행 · v3.54.1",
    lines: [
      "/* seekAndRead */",
      "#if defined(USE_PREAD)",
      "    got = osPread(id->h, pBuf, cnt, offset);",
      "#endif",
      "/* unixRead 본체 */",
      "  got = seekAndRead(pFile, offset, pBuf, amt);",
      "  if( got==amt ){",
      "    return SQLITE_OK;",
      "  }else if( got<0 ){",
      "    … return SQLITE_IOERR_READ;",
      "  }else{",
      "    /* Unread parts of the buffer must be zero-filled */",
      "    memset(&((char*)pBuf)[got], 0, amt-got);",
      "    return SQLITE_IOERR_SHORT_READ;",
      "  }",
    ],
    hl: [2, 12],
    note: "lseek+read가 아니라 pread — 탐색 없이 오프셋 지정, 멀티스레드 안전. 이 한 줄이 3주 스택의 바닥 (51장)",
  });
  s.addNotes("pread 실측(USE_PREAD 정의 시). 3주 46장 예고 'offset·크기로 파일을 읽는다' 상환. mmap 경로(offset<mmapSize)는 이름만 언급.");
}

// ---------- S28 짧은 읽기 0 채우기
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T2", title: "짧은 읽기 — 안 읽힌 부분은 0으로 채운다", n: 32, total: T, weekLabel: WK });
  s.addText("요청 amt=100", { x: MAR, y: 1.72, w: 2.2, h: 0.3, fontFace: MONO, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: 2.8, y: 1.7, w: 6.4, h: 0.44, fill: { color: VT.main } });
  s.addShape(p.shapes.RECTANGLE, { x: 2.8, y: 2.24, w: 4.2, h: 0.44, fill: { color: VT.mid } });
  s.addShape(p.shapes.RECTANGLE, { x: 7.0, y: 2.24, w: 2.2, h: 0.44, fill: { color: "FFFFFF" }, line: { color: C.accent, width: 2, dashType: "dash" } });
  s.addText("실제 got=70 (파일 끝)", { x: MAR, y: 2.28, w: 2.2, h: 0.3, fontFace: MONO, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  s.addText("읽힘", { x: 2.8, y: 2.24, w: 4.2, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 11, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("0으로 채움 (memset)", { x: 7.0, y: 2.24, w: 2.2, h: 0.44, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  codePanel(p, s, {
    y: 3.05, h: 2.15, size: 11.5,
    header: "src/os_unix.c : unixRead 끝부분 + src/pager.c : readDbPage · v3.54.1",
    lines: [
      "/* os_unix.c 3575-3578 */",
      "memset(&((char*)pBuf)[got], 0, amt-got);",
      "return SQLITE_IOERR_SHORT_READ;",
      "",
      "/* pager.c 3096-3098 — 호출자는 이를 정상으로 바꾼다 */",
      "if( rc==SQLITE_IOERR_SHORT_READ ){",
      "  rc = SQLITE_OK;",
      "}",
    ],
    hl: [1, 6],
    note: "\"파일이 짧다\"는 에러가 아니라 계약 — 왜?",
  });
  mini(s, { x: MAR, y: 5.75, w: 6.0, h: 1.15, title: "새 페이지 = 0의 바다", desc: "파일을 늘린 직후 페이지는 전부 0 — 10주 \"빈 페이지\"와 같은 규약", fill: C.tint });
  mini(s, { x: 6.8, y: 5.75, w: 6.03, h: 1.15, title: "partial write와의 대칭", desc: "쓰기는 부분 쓰기를 루프로 메운다(29장) — 읽기는 채움, 쓰기는 반복", fill: C.tint2 });
  s.addNotes("SQLITE_IOERR_SHORT_READ는 '에러 코드지만 에러 아님' — 반환값 설계의 예외. 10주 프리리스트/확장 페이지 회상.");
}

// ---------- S29 unixWrite
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T5", title: "unixWrite — 부분 쓰기는 루프로 메운다", n: 33, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["pager_write_pagelist", "sqlite3OsWrite", "unixWrite", "seekAndWrite → osPwrite"],
    cur: 2,
    header: "src/os_unix.c : unixWrite 3702-3718행 · v3.54.1",
    lines: [
      "while( (wrote = seekAndWrite(pFile, offset, pBuf,",
      "                             amt))<amt && wrote>0 ){",
      "  amt -= wrote;            /* 쓴 만큼 빼고 */",
      "  offset += wrote;         /* 옮겨서 */",
      "  pBuf = &((char*)pBuf)[wrote];",
      "}                          /* 다시 쓴다 */",
      "",
      "if( amt>wrote ){",
      "  if( wrote<0 && pFile->lastErrno!=ENOSPC ){",
      "    return SQLITE_IOERR_WRITE;",
      "  }else{",
      "    storeLastErrno(pFile, 0);",
      "    return SQLITE_FULL;    /* 디스크 가득 */",
      "  }",
      "}",
    ],
    hl: [0, 11],
    note: "pread의 짝 pwrite — 읽기와 정확히 대칭(함수명까지). SQLITE_FULL은 11주 rollback 시나리오의 실체",
  });
  s.addNotes("while 조건 실측. 부분 쓰기는 디스크 가득·신호 등에서 발생 — 몇 바이트 쓰고 멈추는 경우. 시험 후보: 읽기-쓰기 비대칭.");
}

// ---------- S30 unixSync
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T5", title: "unixSync — fsync 계열 선택", n: 34, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["CommitPhaseOne (11주)", "sqlite3OsSync", "unixSync", "full_fsync → fsync/fdatasync"],
    cur: 2,
    header: "src/os_unix.c : unixSync 3911행 + full_fsync 3776행 · v3.54.1",
    lines: [
      "int isDataOnly = (flags&SQLITE_SYNC_DATAONLY);",
      "int isFullsync = (flags&0x0F)==SQLITE_SYNC_FULL;",
      "…",
      "rc = full_fsync(pFile->h, isFullsync, isDataOnly);",
      "",
      "/* full_fsync — 리눅스에서는 */",
      "#if !defined(fdatasync) && !HAVE_FDATASYNC",
      "# define fdatasync fsync   /* 안전 쪽으로 */",
      "#endif",
      "  rc = fsync(fd);          /* HAVE_FULLFSYNC는 mac 전용 */",
    ],
    hl: [3, 8],
    note: "F_FULLFSYNC(mac)→fsync(리눅스) 단계적 강등 — \"믿을 수 있는 만큼만\" 내구화, 11주 synchronous=NORMAL/FULL의 실체",
  });
  s.addNotes("3735-3739 fdatasync→fsync 관례와 full_fsync 3776+ 실측. Ted Ts'o 조언 인용 주석(fdatasync도 inode 씀)이 원문의 백미 — 이름만 언급.");
}

// ---------- S31 디렉터리 sync
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T2", title: "디렉터리 sync — 파일 '생성'의 원자성", n: 35, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.2, size: 11.5,
    header: "src/os_unix.c : unixSync 3941-3953행 · v3.54.1",
    lines: [
      "/* Also fsync the directory containing the file if the",
      "** DIRSYNC flag is set.  This is a one-time occurrence. */",
      "if( pFile->ctrlFlags & UNIXFILE_DIRSYNC ){",
      "  int dirfd;",
      "  rc = osOpenDirectory(pFile->zPath, &dirfd);",
      "  if( rc==SQLITE_OK ){",
      "    full_fsync(dirfd, 0, 0);      /* 디렉터리를 sync */",
      "    robust_close(pFile, dirfd, __LINE__);",
      "  }",
      "  pFile->ctrlFlags &= ~UNIXFILE_DIRSYNC;  /* 1회만 */",
      "}",
    ],
    hl: [2, 6],
    note: "새 저널·WAL 파일을 만들었을 때만 — 파일 내용이 아니라 '이름'이 디스크에 남아야 롤백이 가능하다",
  });
  card(p, s, { x: MAR, y: 4.45, w: 6.0, h: 1.6, fill: C.tint, title: "11주 커밋 그림 연결", body: "핫 저널 판별은 '-journal 파일이 존재하는가' — 크래시 후에도 이름이 살아있어야 재생이 돈다", tY: 4.65, ts: 14 });
  card(p, s, { x: 6.8, y: 4.45, w: 6.03, h: 1.6, fill: C.tint2, title: "AIX·일부 FS는 디렉터리 sync 불가", body: "원문: 에러를 무시한다 — 못 하는 시스템은 못 하는 대로(주석 실측)", tY: 4.65, ts: 14 });
  s.addNotes("isNewJrnl(unixOpen 6565-)이 DIRSYNC 플래그를 심음 — 생성 순간과 sync 순간이 다른 함수에서 연결되는 설계.");
}

// ---------- S32 POSIX 락의 문제 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T4", title: "POSIX 락의 문제 — 잠금 주체가 '프로세스'다 (기준 그림)", n: 36, total: T, weekLabel: WK });
  s.addText("서로 다른 프로세스 — 잘 막힌다", { x: MAR, y: 1.66, w: 5.9, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: C.muted, margin: 0 });
  gbox(s, { x: 0.7, y: 2.05, w: 2.6, h: 1.5, txt: "프로세스 A\nconn1 — WRLCK", fill: VT.soft, fs: 11.5, lineC: VT.mid });
  gbox(s, { x: 3.75, y: 2.05, w: 2.6, h: 1.5, txt: "프로세스 B\nconn2 — 시도 ✗", fill: VT.soft, fs: 11.5, lineC: VT.mid });
  arrow(p, s, 3.3, 2.8, 3.74, 2.8, { color: LK.pending, width: 2.5 });
  glab(s, { x: 2.35, y: 3.6, w: 3.0, txt: "EACCES/EAGAIN — 차단 OK", c: LK.pending, fs: 9.5, mono: false });
  s.addText("같은 프로세스의 두 연결 — 안 막힌다!", { x: 6.95, y: 1.66, w: 5.9, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: LK.pending, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.0, y: 2.05, w: 5.85, h: 1.5, rectRadius: 0.08, fill: { color: "FBEDEC" }, line: { color: LK.pending, width: 1.5, dashType: "dash" } });
  s.addText("프로세스 A", { x: 7.2, y: 2.12, w: 5.4, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: LK.txDeep, margin: 0 });
  gbox(s, { x: 7.35, y: 2.5, w: 2.35, h: 0.85, txt: "conn1 — WRLCK", fill: VT.mid, fs: 11 });
  gbox(s, { x: 10.1, y: 2.5, w: 2.35, h: 0.85, txt: "conn2 — 성공?!", fill: LK.pending, fs: 11 });
  arrow(p, s, 9.72, 2.92, 10.09, 2.92, { color: LK.pending, width: 2.5 });
  glab(s, { x: 7.1, y: 3.62, w: 5.6, txt: "새 락이 같은 프로세스의 옛 락을 '덮어쓴다' — 표준 1003.1 §6.5.2.2", c: LK.pending, fs: 9.5, mono: false });
  codePanel(p, s, {
    y: 4.25, h: 1.5, size: 13,
    header: "src/os_unix.c : Posix Advisory Locking division 1191행 · v3.54.1",
    lines: [
      "POSIX advisory locks are broken by design.",
      "… we cannot use POSIX locks to synchronize file access",
      "  among competing threads of the same process.",
    ],
    hl: [0],
    note: "유명한 첫 문장 — 33장의 우회 설계가 이 문장에서 나온다",
  });
  s.addNotes("기준 그림 5호(11주 락 그림과 팔레트 짝). advisory=협조적 락 — 협조 안 하는 프로세스는 원래 못 막음(문서 lockingv3).");
}

// ---------- S33 unixInodeInfo
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T3", title: "unixInodeInfo — 직접 관리하는 락 장부로 우회", n: 37, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.9, size: 11.5,
    header: "src/os_unix.c : 1214-1220행 주석 + struct 1323행 · v3.54.1",
    lines: [
      "/* 원문 주석 — To work around the problem: */",
      "Whenever a new database is opened, we have to find the",
      "specific inode of the database file … and check for locks",
      "already existing on that inode.",
      "",
      "struct unixInodeInfo {",
      "  struct unixFileId fileId;   /* dev + ino — 조회 키 */",
      "  int nShared;                /* SHARED 락 수 */",
      "  int nLock;                  /* 걸린 파일 락 수 */",
      "  unsigned char eFileLock;    /* 현재 단계 */",
      "  int nRef;                   /* 이 장부를 가리키는 수 */",
      "  unixInodeInfo *pNext, *pPrev;  /* 전역 inodeList */",
      "};",
    ],
    hl: [5, 7, 8],
    note: "fcntl을 부르기 전에 내 장부를 먼저 본다 — 같은 프로세스의 conn2는 장부에서 '이미 잠김'을 발견 (32장 해결)",
  });
  mini(s, { x: MAR, y: 5.2, w: 6.0, h: 1.35, title: "왜 inode(파일) 키인가", desc: "같은 파일이면 이름이 달라도(하드링크) 하나의 장부 — st_dev+st_ino로 식별", fill: C.tint });
  mini(s, { x: 6.8, y: 5.2, w: 6.03, h: 1.35, title: "fd 닫기 문제까지", desc: "락 보유 중 close()하면 프로세스 락 전체 해제 — 닫기를 미루고 nLock==0에 수행(pUnused 리스트)", fill: C.tint2 });
  s.addNotes("주석 1185-1240대 'broken by design' division의 핵심 3줄 + 구조체 필드 발췌. inodeList는 전역 이중연결(1349행).");
}

// ---------- S34 락 바이트 지도 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T4", title: "락 바이트 지도 — 파일 1GB 위쪽에 숨은 잠금 구역", n: 38, total: T, weekLabel: WK });
  const y0 = 2.2, bh = 0.85;
  s.addShape(p.shapes.RECTANGLE, { x: 0.8, y: y0, w: 6.4, h: bh, fill: { color: LK.data }, line: { color: C.line, width: 1 } });
  s.addText("데이터 영역 — 페이지 1, 2, 3 … (10주 파일 포맷)", { x: 0.9, y: y0, w: 6.2, h: bh, valign: "middle", fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  s.addShape(p.shapes.RECTANGLE, { x: 7.2, y: y0, w: 1.5, h: bh, fill: { color: LK.pending } });
  s.addShape(p.shapes.RECTANGLE, { x: 8.7, y: y0, w: 1.5, h: bh, fill: { color: LK.reserved } });
  s.addShape(p.shapes.RECTANGLE, { x: 10.2, y: y0, w: 2.3, h: bh, fill: { color: LK.shared } });
  s.addText("PENDING\n1바이트", { x: 7.2, y: y0, w: 1.5, h: bh, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("RESERVED\n1바이트", { x: 8.7, y: y0, w: 1.5, h: bh, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: "FFFFFF", margin: 0 });
  s.addText("SHARED 구간\n510바이트", { x: 10.2, y: y0, w: 2.3, h: bh, align: "center", valign: "middle", fontFace: F, fontSize: 10.5, bold: true, color: LK.txDeep, margin: 0 });
  glab(s, { x: 0.8, y: 1.86, w: 6.4, txt: "0바이트", c: C.muted, fs: 9.5, align: "left" });
  glab(s, { x: 6.0, y: 3.1, w: 6.5, txt: "0x40000000 (1GB 경계) — PENDING_BYTE부터 시작", c: C.accentText, fs: 10, align: "left" });
  arrow(p, s, 7.95, 3.38, 7.95, y0 + bh + 0.02, { color: C.accent, width: 2 });
  const usage = [
    ["SHARED", "SHARED 구간 중 한 바이트 read lock", LK.shared],
    ["RESERVED", "RESERVED_BYTE 1바이트 write lock", LK.reserved],
    ["PENDING", "PENDING_BYTE write lock — 새 SHARED 차단", LK.pending],
    ["EXCLUSIVE", "SHARED 구간 510바이트 전체 write lock", LK.excl],
  ];
  usage.forEach((u, i) => {
    const x = 0.8 + i * 3.05;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.95, w: 2.85, h: 1.05, rectRadius: 0.07, fill: { color: u[2] }, shadow: shadow() });
    s.addText([
      { text: u[0], options: { fontFace: F, fontSize: 13, bold: true, color: i === 0 ? LK.txDeep : "FFFFFF", breakLine: true } },
      { text: u[1], options: { fontFace: F, fontSize: 10, color: i === 0 ? LK.txDeep : "FBEDEC" } },
    ], { x: x + 0.15, y: 3.95, w: 2.55, h: 1.05, valign: "middle", margin: 0 });
  });
  band(p, s, "11주 5단계(NONE→SHARED→RESERVED→PENDING→EXCL)가 정확히 어떤 바이트를 쓰는지 — 같은 빨강 팔레트로 짝 (기준 그림)", { y: 5.45 });
  s.addText("데이터 영역과 잠금 영역이 같은 파일 안 — 페이지는 PENDING_BYTE를 중심으로 한 칸 건너뛴다 (btreeInt.h PENDING_BYTE_PAGE 실측) · 축척 아님", { x: MAR, y: 6.18, w: 12.33, h: 0.5, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  s.addNotes("기준 그림 6호. 11주 6장 상태머신(빨강 팔레트)과 짝. 510바이트=최소 페이지(512B) 한 칸 안에 들어오도록(원문 주석).");
}

// ---------- S35 락 바이트 상수 표 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T2", title: "락 바이트 상수 — 원문 define 그대로", n: 39, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.7, size: 12,
    header: "src/os.h : 160-166행 · v3.54.1",
    lines: [
      "# define PENDING_BYTE      sqlite3PendingByte   /* global.c:360 */",
      "#define RESERVED_BYTE     (PENDING_BYTE+1)",
      "#define SHARED_FIRST      (PENDING_BYTE+2)",
      "#define SHARED_SIZE       510",
      "/* int sqlite3PendingByte = 0x40000000; — 첫 1GB 경계 */",
    ],
    hl: [0, 3],
    note: "변수다 — 테스트 회귀 시 낮은 값으로 바꿔 페이지 건너뜀을 검증 (main.c:4433 testctrl, 실측)",
  });
  tbl(p, s, {
    y: 3.95, rowH: 0.4, fs: 11.5,
    head: ["상수", "값 (기본)", "쓰는 주체 — 11주 5단계와 대응"],
    colW: [3.1, 2.63, 6.6],
    rows: [
      ["PENDING_BYTE", "0x40000000", "PENDING 단계 — write lock 1B"],
      ["RESERVED_BYTE", "PENDING+1", "RESERVED 단계 — write lock 1B"],
      ["SHARED_FIRST", "PENDING+2", "SHARED 단계 — read lock (구간 시작)"],
      ["SHARED_SIZE", "510", "SHARED 구간 폭 — EXCLUSIVE는 전체 write lock"],
      ["UNIX_SHM_BASE", "120", "WAL -shm 파일의 8개 락 슬롯 시작 (os_unix.c:4602)"],
    ],
  });
  band(p, s, "\"왜 하필 1GB?\" — 아주 큰 DB가 아니면 잠금용으로 페이지 하나 낭비하지 않기 위해서 (os.h 주석 실측)", { y: 6.42 });
  s.addNotes("os.h 160-166 실측 + global.c:360. 11주 5단계 표와 나란히 붙일 배포용. shm 120은 34장 확장(WAL).");
}

// ---------- S36 SHARED 락 획득
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T5", title: "SHARED 락 획득 — 딱 3단계 (unixLock 실측)", n: 40, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerSharedLock", "sqlite3OsLock", "unixLock", "unixFileLock → fcntl F_SETLK"],
    cur: 2,
    header: "src/os_unix.c : unixLock 2000-2015행 · v3.54.1",
    lines: [
      "/* 1) 입구 확보 — PENDING read lock */",
      "lock.l_start = PENDING_BYTE;",
      "if( unixFileLock(pFile, &lock) ){ … }",
      "",
      "/* 2) SHARED 구간 read lock */",
      "lock.l_start = SHARED_FIRST;",
      "lock.l_len = SHARED_SIZE;",
      "if( unixFileLock(pFile, &lock) ){ … }",
      "",
      "/* 3) 입구 반환 — PENDING 해제 */",
      "lock.l_start = PENDING_BYTE;",
      "lock.l_type = F_UNLCK;",
      "unixFileLock(pFile, &lock);",
    ],
    hl: [1, 5, 6],
    note: "read lock끼리는 공존 — 여러 프로세스가 동시 SHARED 가능. PENDING은 문지기: 문 열고 나서 돌려준다",
  });
  s.addNotes("2000-2015행 실측. 3단계 순서가 왜 필요한지 질문 던지기 — PENDING write lock이 열려있는 동안은 다른 writer가 진입 막음(기아 방지).");
}

// ---------- S37 unlock
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T5", title: "unlock — 잠금 해제 청산과 inode 참조계수", n: 41, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerUnlock", "sqlite3OsUnlock", "unixUnlock → posixUnlock"],
    cur: 2,
    header: "src/os_unix.c : posixUnlock 2229-2252행 · v3.54.1",
    lines: [
      "/* SHARED로 내려갈 때: PENDING+RESERVED 2바이트 해제 */",
      "lock.l_start = PENDING_BYTE;  lock.l_len = 2L;",
      "assert( PENDING_BYTE+1==RESERVED_BYTE );",
      "",
      "if( eFileLock==NO_LOCK ){",
      "  pInode->nShared--;      /* 내 연결의 점유 해제 */",
      "  if( pInode->nShared==0 ){   /* 이 프로세스 마지막이면 */",
      "    unixFileLock(pFile, &lock);  /* OS에도 알림 */",
      "  }",
      "  pInode->nLock--;",
      "  if( pInode->nLock==0 ) closePendingFds(pFile);",
      "}",
    ],
    hl: [5, 7, 10],
    note: "OS 호출은 프로세스 마지막 연결이 나갈 때 한 번 — 장부(33장)가 있으니 가능한 절약. 미뤄둔 fd도 이때 닫는다",
  });
  s.addNotes("nShared=이 파일 공유 락 수, nLock=락 건 파일 수 — 두 계수의 차이가 관전포인트. closePendingFds가 33장 pUnused 청산.");
}

// ---------- S38 다른 통신 채널
{
  const s = p.addSlide();
  frame(p, s, { block: "POSIX 락", type: "T2", title: "POSIX 락이 못 쓰는 곳 — 다른 통신 채널 (이름 소개)", n: 42, total: T, weekLabel: WK });
  const others = [
    ["unix-dotfile", "옆에 잠금용 점파일 — 구식 NFS 등", "dotlockIoFinder"],
    ["unix-flock", "flock(2) 전용 — 일부 NFS/가상FS", "flockIoFinder"],
    ["unix-none", "락 없음 — 읽기 전용·단독 사용", "nolockIoFinder"],
    ["unix-proxy", "프록시 파일 락 — 애플 네트워크 볼륨", "proxyIoFinder"],
  ];
  others.forEach((o, i) => {
    const x = MAR + (i % 2) * 6.3, y = 1.75 + Math.floor(i / 2) * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 6.03, h: 1.3, rectRadius: 0.08, fill: { color: C.tint2 }, line: { color: VT.mid, width: 1 }, shadow: shadow() });
    s.addText(o[0], { x: x + 0.25, y: y + 0.14, w: 3.4, h: 0.42, fontFace: MONO, fontSize: 14, bold: true, color: VT.deep, margin: 0 });
    s.addText(o[2], { x: x + 3.5, y: y + 0.18, w: 2.35, h: 0.36, align: "right", fontFace: MONO, fontSize: 10, color: C.muted, margin: 0 });
    s.addText(o[1], { x: x + 0.25, y: y + 0.62, w: 5.55, h: 0.55, fontFace: F, fontSize: 12, color: C.muted, margin: 0 });
  });
  rows3(p, s, [
    { lead: "모두 같은 sqlite3_vfs 인터페이스", desc: "aVfs[] 배열의 한 줄 차이 (os_unix.c:8506-8527 실측) — 갈아끼우면 통신 방식만 바뀐다" },
  ], { y: 4.95, rowH: 0.8 });
  band(p, s, "락 통신의 지도: lockingv3.html 문서 — 다음 주 읽을거리에 포함", { y: 6.15 });
  s.addNotes("이름만 소개(계획 준수). vfs 목록 19장과 연결. lockingv3.html은 64장 읽어볼 것에 재등장.");
}

// ---------- S39 os_unix 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "os_unix.c · 구현", type: "T2", title: "os_unix 요약 — 메서드 × 시스템콜 × 주의점", n: 43, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, rowH: 0.44, fs: 11.5,
    head: ["메서드", "시스템콜", "주의점 (실측)"],
    colW: [2.7, 3.23, 6.4],
    rows: [
      ["xOpen", "open(2) (+O_NOFOLLOW)", "플래그 번역 5줄 · EINTR 재시도 · 읽기전용 강등"],
      ["xRead", "pread(2)", "짧은 읽기 0 채움 → SHORT_READ"],
      ["xWrite", "pwrite(2)", "부분 쓰기 while 루프 · SQLITE_FULL"],
      ["xSync", "fsync(2) / F_FULLFSYNC", "fdatasync는 fsync로 강등 · 디렉터리 sync 1회"],
      ["xLock/xUnlock", "fcntl(2) F_SETLK", "PENDING→SHARED구간→해제 3단계 · inode 장부"],
      ["xFileSize", "fstat(2)", "파일 인식·핫저널 판별에 사용"],
      ["xShm*", "mmap(2) + fcntl", "-shm 8슬롯 (UNIX_SHM_BASE 120)"],
      ["xFetch/xUnfetch", "mmap(2)/munmap(2)", "mmapSize 안이면 memcpy로 읽기 대체"],
    ],
  });
  band(p, s, "메서드 하나 = 시스템콜 하나가 원칙 — 예외는 락(장부 우선)과 sync(디렉터리)뿐", { y: 6.15 });
  s.addNotes("24~37장 압축 표. '주의점' 열이 각 장의 핵심 규약 — 시험 정리용.");
}

// ---------- D4 섹션: shim — 감싸는 VFS (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 5, title: "shim — 감싸는 VFS", bridge: "진짜 구현을 봤다", q: "구현을 안 바꾸고 관찰할 수는 없나?", n: 44, total: T, weekLabel: WK });
}

// ---------- S40 VFS shim 패턴 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "shim · vfstrace", type: "T4", title: "shim — VFS가 VFS를 감싼다 (기준 그림)", n: 45, total: T, weekLabel: WK });
  gbox(s, { x: 4.4, y: 1.7, w: 4.5, h: 0.8, txt: "SQLite core (pager · btree)", fill: C.primDeep, fs: 13 });
  arrow(p, s, 6.65, 2.52, 6.65, 2.92, { width: 2.5 });
  gbox(s, { x: 3.4, y: 2.95, w: 6.5, h: 0.85, txt: "trace VFS  —  로그 찍고 위임 (vfstrace.c)", fill: VT.main, fs: 13 });
  glab(s, { x: 7.3, y: 3.0, w: 3.2, txt: "\"xRead야!\" → 기록 → 전가", mono: false, c: C.accentText, fs: 10.5, align: "left" });
  arrow(p, s, 6.65, 3.82, 6.65, 4.22, { width: 2.5 });
  gbox(s, { x: 3.4, y: 4.25, w: 6.5, h: 0.85, txt: "unix VFS  —  실제 일 (os_unix.c)", fill: VT.deep, fs: 13 });
  arrow(p, s, 6.65, 5.12, 6.65, 5.5, { width: 2.5 });
  gbox(s, { x: 3.4, y: 5.53, w: 6.5, h: 0.75, txt: "Linux 파일시스템", fill: C.codeBg, fs: 12, tc: C.codeHl });
  mini(s, { x: 0.55, y: 2.95, w: 2.6, h: 2.15, title: "겹치는 두 껍질", desc: "sqlite3_vfs도 겹치고\nsqlite3_file도 겹친다\n(vfstrace_file 안에\nreal file)", fill: C.tint2, ts: 13, bs: 10.5 });
  mini(s, { x: 10.2, y: 2.95, w: 2.6, h: 2.15, title: "핵심 속임수", desc: "szOsFile =\nreal.szOsFile +\nsizeof(vfstrace_file)\n— 한 덩어리 할당", fill: C.tint, ts: 13, bs: 10.5 });
  s.addNotes("기준 그림 7호. 42장 register에서 szOsFile 계산 실측으로 재등장. 데코레이터/프록시 패턴의 C 구현 — 13주 vtab과 평행 구조 예고.");
}

// ---------- S41 vfstrace.c 구조
{
  const s = p.addSlide();
  frame(p, s, { block: "shim · vfstrace", type: "T3", title: "vfstrace.c — 모든 메서드가 같은 3단 구조", n: 46, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 3.2, size: 12,
    header: "ext/misc/vfstrace.c : vfstraceRead 390행 · v3.54.1",
    lines: [
      "static int vfstraceRead(",
      "  sqlite3_file *pFile, void *zBuf, int iAmt, sqlite3_int64 iOfst",
      "){",
      "  vfstrace_file *p = (vfstrace_file *)pFile;",
      "  vfstrace_info *pInfo = p->pInfo;",
      "  int rc;",
      "  vfstrace_printf(pInfo, \"%s.xRead(%s,n=%d,ofst=%lld)\",",
      "                  pInfo->zVfsName, p->zFName, iAmt,",
      "                  iOfst);                        /* 1) 기록 */",
      "  rc = p->pReal->pMethods->xRead(p->pReal,",
      "          zBuf, iAmt, iOfst);                    /* 2) 위임 */",
      "  vfstrace_print_errcode(pInfo,",
      "          \" -> %s\\n\", rc);                      /* 3) 결과 */",
      "  return rc;",
      "}",
    ],
    hl: [6, 9, 12],
    note: "printf → 원본 호출 → 결과 인쇄 — 18개 io 메서드·16개 vfs 메서드 전부 이 3단 (1,211줄 전체가 이 패턴)",
  });
  s.addNotes("발죽 그대로(주석만 붙임). p->pReal->pMethods->xRead — 14장의 한 줄과 같은 모양이 real 쪽에 또 있다. shim의 재귀성 포인트.");
}

// ---------- S42 vfstrace_register
{
  const s = p.addSlide();
  frame(p, s, { block: "shim · vfstrace", type: "T3", title: "vfstrace_register — 감쌀 상대를 찾아 복제하고 등록", n: 47, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 3.35, size: 11.5,
    header: "ext/misc/vfstrace.c : vfstrace_register 1138행 · v3.54.1 (핵심부)",
    lines: [
      "int vfstrace_register(",
      "   const char *zTraceName,   /* 새 VFS 이름 */",
      "   const char *zOldVfsName,  /* 감쌀 대상 (NULL=기본) */",
      "   int (*xOut)(const char*,void*),  /* 로그 싱크 */",
      "   void *pOutArg, int makeDefault ){",
      "  pRoot = sqlite3_vfs_find(zOldVfsName);",
      "  if( pRoot==0 ) return SQLITE_NOTFOUND;",
      "  pNew->iVersion  = pRoot->iVersion;      /* 계승 */",
      "  pNew->szOsFile  = pRoot->szOsFile",
      "                      + sizeof(vfstrace_file);",
      "  pNew->mxPathname= pRoot->mxPathname;",
      "  pNew->xOpen     = vfstraceOpen;          /* 갈아끼움 */",
      "  …",
      "  return sqlite3_vfs_register(pNew, makeDefault);",
      "}",
    ],
    hl: [5, 8, 13],
    note: "진짜 VFS를 find로 찾고 메타정보는 복사, 함수 포인터만 로깅판으로 교체 — 17장 register로 머리에 등록(=기본)",
  });
  s.addNotes("15줄 발췌. 셸은 vfstrace_register(\"trace\",0,vfstraceOut,&data,1) 호출(shell.c.in:14517 실측) — 로그 접두사가 'trace'인 이유.");
}

// ---------- S43 로그 출력 예 — 한 줄 해부
{
  const s = p.addSlide();
  frame(p, s, { block: "shim · vfstrace", type: "T2", title: "로그 한 줄 해부 — xRead(n=100, ofst=0)", n: 48, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 2.05, w: 12.33, h: 0.9, rectRadius: 0.08, fill: { color: C.codeBg }, shadow: shadow() });
  s.addText("trace.xRead(test.db, n=100, ofst=0)  ->  SQLITE_OK", { x: MAR + 0.3, y: 2.05, w: 11.7, h: 0.9, fontFace: MONO, fontSize: 19, bold: true, valign: "middle", color: C.codeHl, margin: 0 });
  const parts43 = [
    ["① trace", "shim VFS 이름 (zVfsName)", VT.hi, VT.deep],
    ["② xRead", "io 메서드 이름", C.codeHl, VT.deep],
    ["③ test.db", "파일 — fileTail()로 경로 말고 이름만", VT.main, "FFFFFF"],
    ["④ n=100", "iAmt 바이트 수", VT.main, "FFFFFF"],
    ["⑤ ofst=0", "iOfst 오프셋", VT.main, "FFFFFF"],
    ["⑥ SQLITE_OK", "반환 코드 — errcode 이름표로", VT.deep, "FFFFFF"],
  ];
  parts43.forEach((pp, i) => {
    const x = MAR + (i % 3) * 4.18, y = 3.35 + Math.floor(i / 3) * 1.1;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.98, h: 0.95, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.14, y: y + 0.28, w: 0.32, h: 0.32, rectRadius: 0.03, fill: { color: pp[2] } });
    s.addText(pp[0], { x: x + 0.55, y: y + 0.08, w: 3.3, h: 0.38, fontFace: MONO, fontSize: 12.5, bold: true, color: VT.deep, margin: 0 });
    s.addText(pp[1], { x: x + 0.55, y: y + 0.5, w: 3.3, h: 0.4, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  band(p, s, "형식 문자열 그대로 실측: \"%s.xRead(%s,n=%d,ofst=%lld)\" + \" -> %s\\n\" — 예쁨이 아니라 grep 잘 되는 설계", { y: 5.75 });
  s.addNotes("n=100은 파일 헤더 읽기(첫 100바이트), ofst는 페이지 공식과 대응 — 44장 목록과 56장 시연의 열쇠.");
}

// ---------- S44 쿼리 1번의 I/O 목록
{
  const s = p.addSlide();
  frame(p, s, { block: "shim · vfstrace", type: "T2", title: "SELECT 한 번이면 로그가 이만큼 — I/O 목록", n: 49, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 4.0, size: 11,
    header: "예상 출력 (구조) — ./sqlite3 -vfstrace test.db … : 형식은 실측, 행은 예시",
    lines: [
      "trace.enabled_for(\"unix\")            <- 등록 확인 (register가 인쇄)",
      "trace.xFullPathname(\"test.db\")",
      "trace.xOpen(test.db,flags=0x4) -> SQLITE_OK, outFlags=0x4",
      "trace.xRead(test.db,n=100,ofst=0) -> SQLITE_OK      <- 헤더",
      "trace.xLock(test.db,SHARED) -> SQLITE_OK            <- 읽기 트랜잭션",
      "trace.xRead(test.db,n=4096,ofst=0) -> SQLITE_OK     <- 1페이지 schema",
      "trace.xRead(test.db,n=4096,ofst=4096) -> SQLITE_OK  <- 2페이지 루트",
      "trace.xRead(test.db,n=4096,ofst=8192) -> SQLITE_OK  <- 리프 페이지",
      "…(스키마 파싱 중 반복)",
      "trace.xUnlock(test.db,NONE) -> SQLITE_OK",
      "trace.xClose(test.db) -> SQLITE_OK",
    ],
    hl: [3, 5, 6],
    note: "읽기만 하는 쿼리: Lock 1 · Unlock 1 · Read N — 쓰기가 없으니 Sync·Write·Delete는 전부 0 (11주와 대조)",
  });
  s.addNotes("예상 출력(구조) 명시 — 형식 문자열은 43장 실측, 줄 순서는 시연에서 확인(54장). ofst=4096*(pgno-1) 공식이 그대로 보임.");
}

// ---------- S45 shim의 힘
{
  const s = p.addSlide();
  frame(p, s, { block: "shim · vfstrace", type: "T2", title: "shim의 힘 — 동작 변경, 수정 0줄", n: 50, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "코어는 shim 존재를 모른다", desc: "pager·btree는 여전히 sqlite3Os*만 부른다 — 테이블이 trace로 갈아졌을 뿐 (40장 그림)" },
    { lead: "실제 VFS도 안 바꾼다", desc: "unix VFS는 그대로 — shim이 앞에서 복제·위임. 빌드 다시 안 해도 등록 함수 하나면 OK" },
    { lead: "관찰 가능성이 '설계'다", desc: "로깅·통계·장애 주입이 전부 이 패턴 — 오늘 로그, 14주 test_vfs, cksumvfs(체크섬)도 같은 골격" },
  ], { rowH: 1.25 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.5, w: 12.33, h: 1.05, rectRadius: 0.08, fill: { color: C.accentSoft }, shadow: shadow() });
  s.addText("변경 시연의 스펙트럼: ①키워드(4주·원문 수정) ②문법(5주·생성기) ③함수(8주·확장점) → ④VFS 로그(12주·빌드 플래그+shim)", { x: MAR + 0.3, y: 5.5, w: 11.7, h: 1.05, valign: "middle", fontFace: F, fontSize: 14, bold: true, color: C.accentText, margin: 0 });
  s.addNotes("변경 4호의 의미 정리 — 소스 수정에서 플래그까지 스펙트럼이 넓어짐. 52장 시연 안내로 연결.");
}

// ---------- S46 os_win.c
{
  const s = p.addSlide();
  frame(p, s, { block: "VFS 가족", type: "T2", title: "os_win.c — 같은 인터페이스, 다른 구현 (이름만)", n: 51, total: T, weekLabel: WK });
  s.addText("5,370줄", { x: MAR, y: 1.75, w: 4.8, h: 1.1, fontFace: F, fontSize: 56, bold: true, color: VT.main, margin: 0 });
  s.addText("os_unix.c(8,589)와 짝 — #if SQLITE_OS_WIN", { x: MAR + 0.05, y: 2.9, w: 5.2, h: 0.4, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  tbl(p, s, {
    x: 5.9, y: 1.75, w: 6.93, rowH: 0.46, fs: 11.5,
    head: ["관심사", "unix", "win"],
    colW: [2.23, 2.35, 2.35],
    rows: [
      ["열기", "open(2)", "CreateFileW"],
      ["읽기·쓰기", "pread / pwrite", "ReadFile / WriteFile"],
      ["내구화", "fsync", "FlushFileBuffers"],
      ["범위 락", "fcntl F_SETLK", "LockFileEx"],
    ],
  });
  rows3(p, s, [
    { lead: "다른 것은 시스템콜뿐", desc: "메서드 18개·계약·SHORT_READ 0 채움까지 동일 — os.h 락 주석 \"The same locking strategy … is used for Unix\" (실측)" },
  ], { y: 4.35, rowH: 0.85 });
  band(p, s, "이식성의 증명: 5,370줄을 다시 쓰면 윈도에서 돌아간다 — 나머지 26만 줄은 그대로", { y: 6.0 });
  s.addNotes("이름만 소개. LockFileEx 주석(os.h File Locking Notes) — win95와 unix가 같은 바이트 지도를 공유하는 역사.");
}

// ---------- S47 memdb.c
{
  const s = p.addSlide();
  frame(p, s, { block: "VFS 가족", type: "T2", title: "memdb.c — :memory:의 실체 (1주 회상)", n: 52, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.7, size: 12,
    header: "src/memdb.c : memdb_vfs · v3.54.1",
    lines: [
      "static const sqlite3_vfs memdb_vfs = {",
      "  1,                 /* iVersion */",
      "  sizeof(MemFile),   /* szOsFile */",
      "  0,                 /* mxPathname */",
      "  0, \"memdb\", 0,     /* pNext, zName, pAppData */",
      "  …",
      "};",
    ],
    hl: [4],
    note: "zName \"memdb\" — 937줄 전체. mxPathname=0: 경로라는 개념 자체가 없다",
  });
  mini(s, { x: MAR, y: 4.0, w: 6.0, h: 1.5, title: "xRead·xWrite의 행선지", desc: "파일이 아니라 메모리 버퍼(mem.c) — memcpy가 pread를 대신한다", fill: C.tint });
  mini(s, { x: 6.8, y: 4.0, w: 6.03, h: 1.5, title: "1주 회상", desc: "같은 SQL, 같은 페이지 포맷(10주) — \"디스크\"만 RAM으로 바뀐다. xSync는 사실상 no-op", fill: C.tint2 });
  band(p, s, "\"데이터베이스 파일이 꼭 파일이어야 하나?\" — VFS의 대답: 아니오", { y: 5.85 });
  s.addNotes("memdb.c:142 zName 실측. 내장 memdb와 ext/misc/memtrace·csv 등이 같은 발상의 확장 — 13주 예고 토대.");
}

// ---------- S48 test_vfs.c
{
  const s = p.addSlide();
  frame(p, s, { block: "VFS 가족", type: "T2", title: "test_vfs.c — 장애를 주입하는 VFS (이름만)", n: 53, total: T, weekLabel: WK });
  s.addText("1,697줄", { x: MAR, y: 1.75, w: 5.2, h: 1.1, fontFace: F, fontSize: 56, bold: true, color: VT.main, margin: 0 });
  s.addText("테스트 하네스 전용 VFS — 제품 코드에 안 들어간다", { x: MAR + 0.05, y: 2.9, w: 5.6, h: 0.4, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  const feats = [
    ["I/O 에러 주입", "n번째 xWrite가 실패 — 11주 크래시 표의 재현기"],
    ["지연·정지", "xSleep 후킹 — 경합 타이밍 강제"],
    ["관찰", "호출 순서 기록 — vfstrace와 동류"],
  ];
  feats.forEach((ft, i) => {
    const y = 1.72 + i * 1.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.1, y, w: 6.73, h: 0.86, rectRadius: 0.07, fill: { color: i === 0 ? VT.soft : C.tint2 }, line: { color: VT.mid, width: 1 } });
    s.addText(ft[0], { x: 6.32, y: y + 0.1, w: 6.3, h: 0.34, fontFace: F, fontSize: 13, bold: true, color: VT.deep, margin: 0 });
    s.addText(ft[1], { x: 6.32, y: y + 0.46, w: 6.3, h: 0.34, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  band(p, s, "\"에러가 나는 디스크\"를 시뮬레이션 — 크래시 테스트가 코드 밖에서 가능한 이유 (14주 본무대)", { y: 5.4 });
  s.addNotes("이름만 소개(계획 준수). 11주 크래시 표 38-39장의 '시험장'. 50장으로 바로 연결.");
}

// ---------- S49 VFS 목록 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "VFS 가족", type: "T2", title: "VFS 가족 요약 — 하나의 인터페이스, 여러 세계", n: 54, total: T, weekLabel: WK });
  tbl(p, s, {
    y: 1.7, rowH: 0.46, fs: 11.5,
    head: ["VFS (zName)", "파일", "성격", "만난 곳"],
    colW: [2.9, 3.13, 3.6, 2.7],
    rows: [
      ["unix (+unix-excl 등)", "os_unix.c", "기본 — POSIX 락·pread·fsync", "오늘 24~39장"],
      ["win32", "os_win.c", "윈도 구현 — LockFileEx", "46장"],
      ["memdb", "memdb.c", "인메모리 — :memory:", "47장"],
      ["(test_vfs)", "test_vfs.c", "장애 주입 — 테스트 전용", "48장 · 14주"],
      ["trace (shim)", "ext/misc/vfstrace.c", "로깅 — 다른 VFS를 감쌈", "40~45장 · 시연"],
      ["appendvfs 등", "ext/misc/*", "파일 뒤에 DB 붙이기 등", "13주 예고"],
    ],
  });
  band(p, s, "전부 같은 struct sqlite3_vfs — 4장 표가 여섯 세계에서 재사용된다", { y: 5.65 });
  s.addNotes("요약 표. 셸 .vfslist 명령으로 살아있는 목록 확인 가능 — 시연에서 한 줄 보여주면 좋음.");
}

// ---------- S50 크래시 테스트 가능성
{
  const s = p.addSlide();
  frame(p, s, { block: "VFS 가족", type: "T2", title: "\"VFS가 있어서 크래시 테스트가 가능하다\"", n: 55, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 2.5, size: 11.5,
    header: "src/os.c : 59-78행 (주석) · v3.54.1",
    lines: [
      "/* The following functions are instrumented for malloc()",
      "** failure testing:",
      "**     sqlite3OsRead()",
      "**     sqlite3OsWrite()",
      "**     sqlite3OsSync()",
      "**     sqlite3OsLock()  …",
      "*/",
      "#define DO_OS_MALLOC_TEST(x) \\",
      "  if( sqlite3_memdebug_vfs_oom_test && … ){ \\",
      "    void *pTstAlloc = sqlite3Malloc(10); \\",
      "    if (!pTstAlloc) return SQLITE_IOERR_NOMEM_BKPT; \\",
      "  }   /* SQLITE_TEST 빌드에서만 활성 */",
    ],
    hl: [7, 8],
    note: "래퍼마다 심어둔 OOM 후크 — 14장의 그 정체. I/O 경계가 곧 '주입 경계'다",
  });
  rows3(p, s, [
    { lead: "왜 경계인가", desc: "OS 호출은 언제 실패할지 모른다 — VFS에서만 실패를 '설계'할 수 있다 (test_vfs·DO_OS_MALLOC_TEST)" },
    { lead: "14주 예고", desc: "TH3·검증 철학: 커버리지 계기판(testcase, 2주 45장)과 장애 주입이 만나는 곳" },
  ], { y: 4.8, rowH: 0.85 });
  s.addNotes("2주 45장 testcase()의 짝 — I/O 쪽 주입 후크. VFS 없이는 크래시 테스트가 '진짜 크래시'밖에 없다는 논리.");
}

// ---------- S51 3주 스택의 바닥 (기준 그림 짝)
{
  const s = p.addSlide();
  frame(p, s, { block: "3주 스택의 바닥", type: "T4", title: "3주 gdb 스택의 바닥 — 이제 우리 땅이다", n: 56, total: T, weekLabel: WK });
  const frames51 = [
    ["sqlite3_step", "① 2~3주", false],
    ["sqlite3VdbeExec  OP_SeekRowid/OP_Column", "⑤ 7주", false],
    ["sqlite3BtreeTableMoveto", "⑥ 10주", false],
    ["sqlite3PagerGet", "⑦ 11주", false],
    ["readDbPage", "⑦ 11주", false],
    ["sqlite3OsRead", "⑧ 12주", true],
    ["unixRead", "⑧ 12주", true],
    ["pread(2)", "Linux", true],
  ];
  s.addText("3주 — 위에서 내려다보며 처음 만남 (bt 8)", { x: MAR, y: 1.56, w: 6.0, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  s.addText("12주 — 바닥에서 올려다보기 (vfstrace 로그)", { x: 6.85, y: 1.56, w: 6.0, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  frames51.forEach((f2, i) => {
    const y = 1.95 + i * 0.57;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 6.0, h: 0.47, rectRadius: 0.05, fill: { color: f2[2] ? VT.main : C.tint2 }, line: f2[2] ? undefined : { color: C.line, width: 1 } });
    s.addText(f2[0], { x: MAR + 0.2, y, w: 4.4, h: 0.47, valign: "middle", fontFace: MONO, fontSize: 11, bold: f2[2], color: f2[2] ? "FFFFFF" : C.muted, margin: 0 });
    s.addText(f2[1], { x: MAR + 4.6, y, w: 1.25, h: 0.47, valign: "middle", align: "right", fontFace: F, fontSize: 10, bold: true, color: f2[2] ? VT.pale : C.primDeep, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.85, y, w: 6.0, h: 0.47, rectRadius: 0.05, fill: { color: f2[2] ? VT.soft : C.tint2 }, line: { color: f2[2] ? VT.main : C.line, width: 1 } });
    s.addText(f2[0], { x: 7.05, y, w: 4.4, h: 0.47, valign: "middle", fontFace: MONO, fontSize: 11, bold: f2[2], color: f2[2] ? VT.deep : C.muted, margin: 0 });
  });
  s.addText("같은 스택, 반대 방향에서 읽는다 — 아래 3칸(vfs 2 + Linux)이 오늘의 성과", { x: MAR, y: 6.6, w: 12.33, h: 0.3, align: "center", fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  s.addNotes("기준 그림 짝(3주 53장 bt 8). 3주 명제 '스택 깊이=계층 깊이' 회상 — 아래 3칸을 오늘 설명했다. 58장 회수에서 로그와 대조.");
}

// ---------- D5 섹션: 실증 — I/O 로그 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 5, title: "실증 — I/O 로그", bridge: "감싸기의 원리를 봤다", q: "쿼리 한 줄의 파일 I/O를 세어보자", n: 57, total: T, weekLabel: WK });
}

// ---------- S52 시연 안내 (T6, 변경 4호)
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "시연 안내 — 빌드 플래그만 바꾸는 변경 4호", n: 58, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.7, w: 12.33, h: 0.95, rectRadius: 0.08, fill: { color: C.tint }, shadow: shadow() });
  s.addText("목표: 내 쿼리의 모든 파일 I/O를 로그로 본다 — 소스 수정 0줄 · 패치 아님 · CFLAGS 하나", { x: MAR + 0.3, y: 1.7, w: 11.7, h: 0.95, valign: "middle", fontFace: F, fontSize: 16, bold: true, color: C.primDeep, margin: 0 });
  const specs = [
    ["① 4주", "키워드 추가", "원문 소스 수정", C.tint2],
    ["② 5주", "문법 확장", "생성기 재실행", C.tint2],
    ["③ 8주", "SQL 함수", "확장점 등록", C.tint2],
    ["④ 12주", "VFS 로그", "빌드 플래그", VT.soft],
  ];
  specs.forEach((sp, i) => {
    const x = MAR + i * 3.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.0, w: 2.95, h: 1.3, rectRadius: 0.08, fill: { color: sp[3] }, line: i === 3 ? { color: VT.main, width: 2 } : { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(sp[0], { x: x + 0.2, y: 3.14, w: 2.55, h: 0.36, fontFace: F, fontSize: 13, bold: true, color: VT.deep, margin: 0 });
    s.addText(sp[1], { x: x + 0.2, y: 3.52, w: 2.55, h: 0.36, fontFace: F, fontSize: 13.5, bold: true, color: C.text, margin: 0 });
    s.addText(sp[2], { x: x + 0.2, y: 3.9, w: 2.55, h: 0.3, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  });
  rows3(p, s, [
    { lead: "삽입형 시연", desc: "강의 흐름에서 잠깐 빌드 → 로그 → 회수 — 53~57장 순서, 회수 질문은 58~59장" },
  ], { y: 4.7, rowH: 0.8 });
  band(p, s, "\"변경\"의 스펙트럼이 소스 수정부터 플래그까지 있음을 보여주는 마지막 시연", { y: 5.95 });
  s.addNotes("변경 4호 안내. 로그가 많으니 grep xRead 필터(57장) 준비 — 큐시트 참고.");
}

// ---------- S53 시연 ① 빌드
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "시연 ① — CFLAGS에 -DSQLITE_ENABLE_VFSTRACE 별도 빌드", n: 59, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.75, size: 12.5,
    lines: [
      "$ cd ~/lectures/sqlite-src/upstream",
      "$ mkdir -p build-vfs && cd build-vfs        # 기존 build/ 보존 — 별도 디렉터리",
      "$ ../configure CFLAGS=\"-DSQLITE_ENABLE_VFSTRACE\"   # 변경 4호: 플래그 하나",
      "$ make -j4 sqlite3",
    ],
  });
  codePanel(p, s, {
    y: 3.85, h: 1.55, size: 11,
    header: "예상 출력 (구조) — 별도 빌드 로그 요약 (실측 아님)",
    lines: [
      "…",
      "cc  -DSQLITE_ENABLE_VFSTRACE … -c shell.c",
      "cc  -DSQLITE_ENABLE_VFSTRACE … -c sqlite3.c",
      "cc -o sqlite3 …   # 완료",
    ],
    hl: [1],
    note: "플래그는 vfstrace.c 상단 컴파일 레시피의 관례(77행 실측) — 3.54.1 셸은 vfstrace.c를 이미 포함하므로 이중 확인",
  });
  band(p, s, "기존 upstream/build/는 그대로 — 시연 후 build-vfs/는 삭제 가능 (환경 분리 원칙)", { y: 6.05 });
  s.addNotes("실측 로그 없음 — '예상 출력(구조)'로 명시(과제 규칙). 3.54.1에서 shell.c.in:313이 vfstrace.c를 무조건 INCLUDE하는 실측 사실도 전달.");
}

// ---------- S54 시연 ② 실행
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "시연 ② — ./sqlite3 -vfstrace test.db", n: 60, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.5, size: 12.5,
    lines: [
      "$ ./sqlite3 -vfstrace test.db",
      "trace.enabled_for(\"unix\")            <- shim 가동 (42장)",
      "sqlite> CREATE TABLE t(a, b);",
      "sqlite> INSERT INTO t VALUES(2,'hello');",
      "sqlite> SELECT b FROM t WHERE a=2;    -- 3주의 그 쿼리",
      "hello",
      "sqlite>",
    ],
  });
  mini(s, { x: MAR, y: 4.55, w: 6.0, h: 1.5, title: "-vfstrace가 하는 일", desc: "vfstrace_register(\"trace\",0,vfstraceOut,&data,1) 한 번 (shell.c.in:14517 실측) — 이후 모든 연결이 trace 경유", fill: C.tint });
  mini(s, { x: 6.8, y: 4.55, w: 6.03, h: 1.5, title: "예시 쿼리 선택", desc: "3주 예시 쿼리(SELECT b FROM t WHERE a=2) — 58장에서 gdb 스택과 대조하기 위함", fill: C.tint2 });
  s.addNotes("enabled_for 한 줄이 42장 register 실측의 증거. 화면은 로그 바다 — 스크롤 속도 주의, 다음 장부터 잘라서 보여줌.");
}

// ---------- S55 시연 ③ 열기·락·헤더
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "시연 ③ — 여는 순간: xOpen · xLock · xRead(0,100)", n: 61, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.8, size: 12,
    header: "예상 출력 (구조) — 형식은 실측(vfstrace.c), 값은 예시",
    lines: [
      "trace.xOpen(test.db,flags=0x4) -> SQLITE_OK, outFlags=0x4",
      "trace.xFileControl(test.db,SIZE_HINT,1048576)",
      "trace.xRead(test.db,n=100,ofst=0) -> SQLITE_OK",
      "trace.xLock(test.db,SHARED) -> SQLITE_OK",
      "trace.xRead(test.db,n=4096,ofst=0) -> SQLITE_OK",
    ],
    hl: [2, 3],
    note: "n=100 = 파일 헤더(10주 100바이트 헤더 표 회상) · xLock(SHARED) = 읽기 트랜잭션 시작(11주 6장)",
  });
  const tag55 = [
    ["xOpen", "24장 unixOpen — open(2) 호출과 같은 순간"],
    ["xLock SHARED", "36장 — PENDING 확보→SHARED 구간→반환 3단계"],
    ["xRead n=100 ofst=0", "페이지 1 앞 100바이트 — 페이지 크기·포맷 판별"],
  ];
  tag55.forEach((t2, i) => {
    const x = MAR + i * 4.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 5.1, w: 3.98, h: 1.15, rectRadius: 0.07, fill: { color: C.tint2 }, line: { color: VT.mid, width: 1 } });
    s.addText([
      { text: t2[0], options: { fontFace: MONO, fontSize: 11.5, bold: true, color: VT.deep, breakLine: true } },
      { text: t2[1], options: { fontFace: F, fontSize: 10.5, color: C.muted } },
    ], { x: x + 0.18, y: 5.1, w: 3.65, h: 1.15, valign: "middle", margin: 0 });
  });
  s.addNotes("예상 출력(구조) 명시. 각 줄이 앞 장의 어디인지 — 학생이 장 번호를 맞추게 하는 질문 후보.");
}

// ---------- S56 시연 ④ 페이지 읽기
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "시연 ④ — xRead(n=4096) 페이지 읽기와 일치", n: 62, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 2.6, size: 12,
    header: "예상 출력 (구조) — 형식 실측, ofst는 예시",
    lines: [
      "trace.xRead(test.db,n=4096,ofst=0) -> SQLITE_OK      /* 페이지 1 */",
      "trace.xRead(test.db,n=4096,ofst=4096) -> SQLITE_OK   /* 페이지 2 */",
      "trace.xRead(test.db,n=4096,ofst=8192) -> SQLITE_OK   /* 페이지 3 */",
      "",
      "/* 대응 공식 — pager.c readDbPage (8장 발죽) */",
      "iOffset = (pgno-1) * pageSize;   /* 4096 */",
    ],
    hl: [1, 5],
    note: "로그의 ofst를 4096으로 나누면 페이지 번호 — 10주 '파일=페이지 배열'을 로그로 다시 본다",
  });
  mini(s, { x: MAR, y: 4.95, w: 6.0, h: 1.45, title: "n=4096 = pageSize", desc: "PRAGMA page_size 기본값 — 헤더 100바이트 다음 표기(10주 4장)와 같은 숫자", fill: C.tint });
  mini(s, { x: 6.8, y: 4.95, w: 6.03, h: 1.45, title: "읽기 순서 = 탐색 순서", desc: "루트(1) → … → 리프 — 10주 B-Tree 탐색이 로그에 그대로 찍힌다 (58장 회수)", fill: C.tint2 });
  s.addNotes("페이지 크기는 파일마다 다를 수 있음(512~65536) — 헤더에서 읽은 값이 n으로 나온다는 점 강조.");
}

// ---------- S57 시연 ⑤ grep 필터
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "시연 ⑤ — grep xRead : 로그 바다 다루는 법", n: 63, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 1.5, size: 12.5,
    lines: [
      "$ ./sqlite3 -vfstrace test.db 'SELECT b FROM t WHERE a=2' 2>&1 \\",
      "      | grep xRead | head -8",
      "$ ./sqlite3 -vfstrace test.db … | grep -c xSync     # xSync 세기",
    ],
  });
  codePanel(p, s, {
    y: 3.55, h: 1.55, size: 12,
    header: "예상 출력 (구조) — grep xRead 결과",
    lines: [
      "trace.xRead(test.db,n=100,ofst=0) -> SQLITE_OK",
      "trace.xRead(test.db,n=4096,ofst=0) -> SQLITE_OK",
      "trace.xRead(test.db,n=4096,ofst=4096) -> SQLITE_OK",
    ],
    hl: [1],
    note: "형식이 grep 친화적이었던 이유(43장) — 콤마 없는 key=value 토큰",
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.75, w: 12.33, h: 1.0, rectRadius: 0.08, fill: { color: VT.soft }, shadow: shadow() });
  s.addText("대안: PRAGMA vfstrace('-all, +Lock,Unlock,ShmLock') — 런타임에 특정 메서드만 남긴다 (vfstrace.c:113 실측)", { x: MAR + 0.3, y: 5.75, w: 11.7, h: 1.0, valign: "middle", fontFace: F, fontSize: 13.5, bold: true, color: VT.deep, margin: 0 });
  s.addNotes("필터는 두 가지(grep / PRAGMA) — 59장 xSync 세기 회수에 바로 사용. awk -F, 로 n·ofst 분리도 가능(정독 과제 힌트).");
}

// ---------- S58 회수 ①
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "회수 ① — 3주 gdb 스택과 로그가 일치하는가", n: 64, total: T, weekLabel: WK });
  const pairs = [
    ["gdb (3주)", "vfstrace (오늘)"],
    ["#0 unixRead", "xRead(test.db,n=4096,ofst=4096)"],
    ["#1 sqlite3OsRead", "… (래퍼는 로그에 안 찍힘 — os.c)"],
    ["#2 readDbPage", "n=4096 = pageSize · ofst 공식"],
    ["#3 sqlite3PagerGet", "페이지 순서 = 탐색 순서"],
    ["#4 sqlite3BtreeTableMoveto", "ofst=0 → 4096 → 8192 (내부→리프)"],
  ];
  pairs.forEach((pr, i) => {
    const y = 1.75 + i * 0.72;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 5.4, h: 0.6, rectRadius: 0.05, fill: { color: i === 0 ? C.prim : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(pr[0], { x: MAR + 0.2, y, w: 5.0, h: 0.6, valign: "middle", fontFace: MONO, fontSize: 12, bold: i === 0, color: i === 0 ? "FFFFFF" : VT.deep, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.9, y, w: 5.93, h: 0.6, rectRadius: 0.05, fill: { color: i === 0 ? VT.main : VT.soft }, line: { color: C.line, width: 1 } });
    s.addText(pr[1], { x: 7.1, y, w: 5.55, h: 0.6, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: i === 0, color: i === 0 ? "FFFFFF" : VT.deep, margin: 0 });
    if (i > 0 && i < 3) arrow(p, s, 6.25, y + 0.61, 6.25, y + 0.71, { width: 1.25 });
  });
  band(p, s, "같은 바닥을 두 창문(gdb·vfstrace)에서 — 3주의 약속 완전 상환, 51장 그림 실증", { y: 6.3 });
  s.addNotes("정답: 일치(래퍼 예외). gdb는 멈춰서 보고 로그는 흘러가며 본다 — 도구 차이일 뿐 구조는 하나(2주 58장 원칙 회상).");
}

// ---------- S59 회수 ②
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 (변경 4호)", type: "T6", title: "회수 ② — \"COMMIT 한 번에 xSync는 몇 번?\"", n: 65, total: T, weekLabel: WK });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.7, w: 12.33, h: 0.95, rectRadius: 0.08, fill: { color: C.accentSoft }, shadow: shadow() });
  s.addText("학생에게 먼저 걸기(큐시트): INSERT 하나를 COMMIT하면 로그에 xSync가 몇 줄일까? — 세어보게 하고 공개", { x: MAR + 0.3, y: 1.7, w: 11.7, h: 0.95, valign: "middle", fontFace: F, fontSize: 15, bold: true, color: C.accentText, margin: 0 });
  const steps59 = [
    ["①", "xSync(test.db-journal,DATAONLY)", "원본 페이지 저널 확보", LK.reserved],
    ["②", "xSync(test.db,FULL)", "DB 페이지 내구화", LK.pending],
    ["③", "xDelete(\"test.db-journal\",1)", "저널 삭제 — dirSync 포함", VT.main],
  ];
  steps59.forEach((st, i) => {
    const x = MAR + i * 4.18;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 3.0, w: 3.98, h: 1.5, rectRadius: 0.08, fill: { color: st[3] }, shadow: shadow() });
    s.addText(st[0] + " " + st[1], { x: x + 0.2, y: 3.12, w: 3.6, h: 0.75, fontFace: MONO, fontSize: 11, bold: true, color: "FFFFFF", margin: 0, lineSpacingMultiple: 1.15 });
    s.addText(st[2], { x: x + 0.2, y: 3.95, w: 3.6, h: 0.4, fontFace: F, fontSize: 11, color: "FBEDEC", margin: 0 });
    if (i < 2) arrow(p, s, x + 3.99, 3.75, x + 4.17, 3.75, { width: 2 });
  });
  rows3(p, s, [
    { lead: "정답: journal 모드에서 2번", desc: "11주 커밋 파이프라인(저널 sync → DB sync) 그림의 실측 — WAL 모드는 또 다르다(체크포인트와 합쳐짐)" },
    { lead: "PRAGMA synchronous=OFF면", desc: "xSync 호출 자체가 사라진다 — os.c:99 flags 검사와 pager의 조건이 만나는 지점" },
  ], { y: 4.85, rowH: 0.85 });
  s.addNotes("시험 인기 문제. journal 2회(+디렉터리는 xSync 아닌 osOpenDirectory — 31장 구분 질문). 11주 33~36장과 표 대조.");
}

// ---------- S60 핵심 3문장 (T7)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 66, total: T, weekLabel: WK });
  const stmts = [
    ["테이블 두 개", "sqlite3_vfs(연결·16 메서드) · sqlite3_io_methods(파일·18 메서드) — OS가 하는 일의 전부"],
    ["갈아끼우기", "같은 코어에서 unix ↔ win ↔ memdb ↔ trace — 등록(register)과 조회(find)가 전부다"],
    ["shim", "VFS가 VFS를 감싼다 — 로그·장애 주입·크래시 테스트가 코드 수정 0줄로 가능한 이유"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? VT.soft : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: VT.mid, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장. 3문장이 곧 3주 스택 바닥 완성 선언의 근거.");
}

// ---------- S61 완주 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T4", title: "\"아래에서 위로\" 완주 — disk에서 플래너까지 (9~12주 통합)", n: 67, total: T, weekLabel: WK });
  const ladder = [
    ["SELECT b FROM t WHERE a=2", "SQL", "3주", C.darkPanel, "FFFFFF"],
    ["플래너 — sqlite3WhereBegin", "비용·인덱스 선택", "9주", LAYERS[3].c, "FFFFFF"],
    ["sqlite3VdbeExec — OP_SeekRowid", "바이트코드 실행", "7주", LAYERS[4].c, "241D04"],
    ["sqlite3BtreeTableMoveto", "페이지·셀 탐색", "10주", LAYERS[5].c, "FFFFFF"],
    ["sqlite3PagerGet", "캐시 조회·트랜잭션", "11주", LAYERS[6].c, "FFFFFF"],
    ["readDbPage", "미스 → I/O", "11주", LAYERS[6].c, "FFFFFF"],
    ["sqlite3OsRead", "래퍼 — pMethods->xRead", "12주", VT.main, "FFFFFF"],
    ["unixRead → pread(2)", "바닥 — 3주 스택의 끝", "12주", VT.deep, "FFFFFF"],
    ["test.db (디스크)", "페이지 배열 — 4,096B", "10주", C.codeBg, C.codeHl],
  ];
  ladder.forEach((ld, i) => {
    const y = 1.58 + i * 0.54;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.2, y, w: 8.4, h: 0.45, rectRadius: 0.05, fill: { color: ld[3] }, shadow: shadow() });
    s.addText(ld[0], { x: 1.45, y, w: 6.3, h: 0.45, valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: ld[4], margin: 0 });
    s.addText(ld[1], { x: 7.0, y, w: 2.5, h: 0.45, valign: "middle", align: "right", fontFace: F, fontSize: 9.5, color: ld[4], margin: 0 });
    wchip(s, { x: 9.85, y: y + 0.065, t: ld[2], w: 0.95, fill: C.tint });
    if (i < ladder.length - 1) arrow(p, s, 5.4, y + 0.455, 5.4, y + 0.535, { width: 1.5 });
  });
  band(p, s, "9주(플래너)와 12주(VFS)가 스택 하나로 — '아래에서 위로' 4주 완주 (기준 그림)", { y: 6.5 });
  s.addNotes("기준 그림 8호. 각 칸 색 = 2주 계층색. 15주 종합에서 이 그림에 전체 라벨을 다는 것으로 재등장 예고.");
}

// ---------- S62 3주 스택 100% 선언 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T4", title: "3주 스택 100% 설명 선언 — 모든 칸에 주차가 붙었다", n: 68, total: T, weekLabel: WK });
  const frames62 = [
    ["#0 pread(2)", "OS — 강의 밖", "12주", VT.deep],
    ["#1 unixRead", "짧은 읽기 0 채움", "12주", VT.main],
    ["#2 sqlite3OsRead", "pMethods->xRead 한 줄", "12주", VT.main],
    ["#3 readDbPage", "(pgno-1)*pageSize", "11주", LAYERS[6].c],
    ["#4 sqlite3PagerGet", "캐시·트랜잭션", "11주", LAYERS[6].c],
    ["#5 sqlite3BtreeTableMoveto", "내부→리프 탐색", "10주", LAYERS[5].c],
    ["#6 OP_SeekRowid / VdbeExec", "바이트코드", "7주", LAYERS[4].c],
    ["#7 sqlite3_step", "한 줄 실행", "2~3주", LAYERS[0].c],
  ];
  frames62.forEach((f2, i) => {
    const y = 1.62 + i * 0.55;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 1.0, y, w: 9.2, h: 0.47, rectRadius: 0.05, fill: { color: f2[3] }, shadow: shadow() });
    s.addText(f2[0], { x: 1.25, y, w: 4.9, h: 0.47, valign: "middle", fontFace: MONO, fontSize: 12.5, bold: true, color: i === 0 ? C.codeHl : "FFFFFF", margin: 0 });
    s.addText(f2[1], { x: 6.2, y, w: 3.9, h: 0.47, valign: "middle", align: "right", fontFace: F, fontSize: 10.5, color: i === 0 ? VT.pale : "EAF2FB", margin: 0 });
    wchip(s, { x: 10.45, y: y + 0.075, t: f2[2], w: 1.0, fill: C.tint });
  });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 11.6, y: 1.62, w: 1.23, h: 0.47, rectRadius: 0.06, fill: { color: C.accent } });
  s.addText("100%", { x: 11.6, y: 1.62, w: 1.23, h: 0.47, align: "center", valign: "middle", fontFace: F, fontSize: 13, bold: true, color: C.white, margin: 0 });
  band(p, s, "3주 53장 bt 8의 모든 프레임 설명 완료 — 앞으로 남은 것은 '옆' (13주 vtab)과 '검증' (14주)", { y: 6.45 });
  s.addNotes("기준 그림 9호 — 51장의 완성판. 학생에게 3주 시절 스크린샷과 나란히 보여줄 장. 질의: 가장 오래 기다린 칸은?");
}

// ---------- S63 다음 주 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 — 확장: 가상 테이블 · FTS5 · JSON", n: 69, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "계층을 뚫지 않고 옆에서 끼어든다", desc: "vtab — B-Tree 대신 \"커서처럼 생긴 함수 포인터 테이블\"을 플래너·VDBE에 끼운다" },
    { lead: "오늘과 평행한 구조", desc: "VFS가 아래쪽 플러그인이면 vtab은 중간쪽 플러그인 — 같은 '테이블' 설계 (13주 핵심 메시지 예고)" },
    { lead: "FTS5 · JSON도 같은 골격", desc: "전문 검색·JSON 함수가 어떻게 확장점에 올라타는지 — ext/ 서브트리 견학 (2주 21장 회상)" },
  ], { rowH: 1.15 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 5.25, w: 12.33, h: 1.0, rectRadius: 0.08, fill: { color: C.accentSoft }, shadow: shadow() });
  s.addText("미리 해볼 것: CREATE VIRTUAL TABLE 문을 문서에서 찾아 문법만 훑어보기 (5주 문법 지식 재사용)", { x: MAR + 0.3, y: 5.25, w: 11.7, h: 1.0, valign: "middle", fontFace: F, fontSize: 14.5, bold: true, color: C.accentText, margin: 0 });
  s.addNotes("13주 표지 예고 — '플러그인의 시간'. 함수 포인터 테이블이라는 오늘의 어휘가 바로 재사용됨을 예고.");
}

// ---------- S64 읽어볼 것
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 다음 주까지", n: 70, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "os_unix.c 서두~Posix Advisory Locking 주석", desc: "1,100~1,240행 — 오늘 32~33장의 원문 전문. 이 주제에서 가장 유명한 주석 블록" },
    { lead: "ext/misc/vfstrace.c 전체", desc: "1,211줄 — 41장의 3단 패턴이 18번 반복되는 것 확인하기. 서두 컴파일 레시피(77행)도" },
    { lead: "문서: vfs.html · lockingv3.html", desc: "오늘 두 기준 표와 락 지도의 문서판 — 35장 상수의 설명이 더 자세하다" },
  ], { rowH: 1.15 });
  band(p, s, "셋 다 '오늘 본 것의 긴 버전' — 발죽 장 번호를 책갈피로", { y: 5.6 });
  s.addNotes("읽기 과제 — 특히 broken by design 주석 전문은 정독 권장. 문서 링크는 강의 위키에.");
}

// ---------- S65 정독 과제
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — 내 쿼리의 I/O 해석 달기", n: 71, total: T, weekLabel: WK });
  const steps65 = [
    ["1", "vfstrace으로 로그 남기기", "시연 53~57장 그대로 — 내 쿼리 3개 (읽기·쓰기·JOIN)"],
    ["2", "xRead 줄마다 주석 달기", "n은? ofst/4096은 몇 페이지? 누가 불렀나(10~12장 회상)"],
    ["3", "한 줄 해석 쓰기", "\"스키마를 읽었다\" \"리프 페이지 도착\" — 44장 목록과 대조"],
    ["4", "xSync 횟수 설명하기", "내 COMMIT은 몇 번? 왜? — 59장 회수 문제의 나의 판"],
  ];
  steps65.forEach((st, i) => {
    const y = 1.75 + i * 1.12;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 0.96, rectRadius: 0.07, fill: { color: i === 3 ? VT.soft : C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(st[0], { x: MAR + 0.25, y: y + 0.1, w: 0.7, h: 0.75, fontFace: F, fontSize: 26, bold: true, color: VT.mid, margin: 0 });
    s.addText(st[1], { x: MAR + 1.1, y: y + 0.1, w: 10.9, h: 0.42, fontFace: F, fontSize: 15, bold: true, color: C.text, margin: 0 });
    s.addText(st[2], { x: MAR + 1.1, y: y + 0.52, w: 10.9, h: 0.38, fontFace: F, fontSize: 11.5, color: C.muted, margin: 0 });
  });
  band(p, s, "산출물: 주석 달린 로그 파일 하나 — 13주 도입 때 서로 비교 (20분 과제)", { y: 6.3 });
  s.addNotes("과제는 '눈으로 읽기'가 아니라 '해석 쓰기'. 로그 원본과 주석 파일 제출. JOIN은 페이지 왕복이 늘어나는 관전 포인트.");
}

// ---------- S66 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "바닥에 닿았다 — 이제 옆으로 간다", n: 72, total: T, weekLabel: WK });
  s.addText("질의: 테이블 두 개 중 더 놀라운 쪽은?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· 12년(3주)째 기다리던 unixRead의 몸통\n· 같은 프로세스 두 연결을 막지 못하는 POSIX 락 — 그래서 장부\n· 로그 한 줄로 계층 전체가 보이는 shim", { x: MAR, y: 2.6, w: 10, h: 1.4, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주: 확장 · 가상 테이블 · FTS5 · JSON (\"플러그인의 시간\")", { x: MAR, y: 4.35, w: 10, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.0, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.17, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · 2026-10-16", { x: 8.1, y: 5.63, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("12 / 15주 · Ⅲ 아래에서 위로 — 완주", { x: 8.1, y: 6.0, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("13주 표지 예고로 마무리 — 가상 테이블. 투표: 함수 포인터 테이블 어디가 제일 인상적이었나.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week12_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 66 slides"));
