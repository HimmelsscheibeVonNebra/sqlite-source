// week11_sqlite_3.54.1.pptx — 11주: Pager, 저널, WAL, 트랜잭션 (72장)
// 발죽·줄번호·바이트·파일 크기는 전부 version-3.54.1 실측 (upstream/src + /tmp/wk11demo.db)
const pptxgen = require("pptxgenjs");
const { F, MONO, W, H, MAR, C, LAYERS, shadow, frame, rows3, codePanel, band, card, arrow, term, tbl, t5, layerStack, roadmap , section, storyArc } = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "11주 — Pager, 저널, WAL, 트랜잭션";
const T = 79, WK = "11주/15";

// ⑦ Pager 붉은 계열 팔레트
const RD = {
  main: "D2372F",   // ⑦ Pager 계층색
  deep: "8C1F18",   // 진한 적갈색
  mid: "E5766B",    // 중간
  pale: "F4B3AC",   // 연한
  soft: "FBE7E3",   // 아주 연한 배경
  tx: "4A0E0A",     // 밝은 배경 위 글자
};
const GRN = "1F7A3D";  // WAL 대비색 (저널=적, WAL=녹)

// 그림용 작은 박스/라벨
function gbox(s, { x, y, w, h, txt, fill, mono = true, fs = 12, tc, dash }) {
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: fill }, line: dash ? { color: C.muted, width: 1, dashType: "dash" } : undefined, shadow: dash ? undefined : shadow() });
  s.addText(txt, { x: x + 0.04, y, w: w - 0.08, h, align: "center", valign: "middle", fontFace: mono ? MONO : F, fontSize: fs, bold: true, color: tc || (fill === RD.main || fill === RD.deep || fill === C.prim || fill === C.primDeep || fill === GRN ? "FFFFFF" : RD.tx), margin: 0 });
}
function glab(s, { x, y, w, txt, c, fs = 10, mono = true, align = "center", bold = true }) {
  s.addText(txt, { x, y, w, h: 0.28, align, fontFace: mono ? MONO : F, fontSize: fs, bold, color: c || C.accentText, margin: 0 });
}

// ---------- S1 표지 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, type: "T1", n: 1, total: T, weekLabel: WK });
  s.addText("SQLite 소스 분석 · 15주 강의 · Ⅲ 아래에서 위로", { x: MAR, y: 0.95, w: 10, h: 0.35, fontFace: F, fontSize: 15, bold: true, color: C.primMid, charSpacing: 2, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y: 1.62, w: 1.5, h: 0.5, rectRadius: 0.06, fill: { color: RD.main } });
  s.addText("11주차", { x: MAR, y: 1.62, w: 1.5, h: 0.5, align: "center", valign: "middle", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
  s.addText("Pager · 저널 · WAL —\n트랜잭션", { x: MAR, y: 2.35, w: 11.5, h: 1.9, fontFace: F, fontSize: 42, bold: true, color: C.white, margin: 0, lineSpacingMultiple: 1.08 });
  s.addText("\"쓰기 전에 예전 내용을 다른 곳에 적어 둔다\"가 저널 — \"새 내용을 옆에 적고 나중에 옮긴다\"가 WAL", { x: MAR, y: 4.45, w: 11.8, h: 0.45, fontFace: F, fontSize: 16.5, color: C.onDarkMut, margin: 0 });
  s.addText("지난주: 페이지 모델 · MemPage · getAndInitPage      교재: pager.c · wal.c 서두 주석 + lockingv3.html", { x: MAR, y: 5.02, w: 11.2, h: 0.35, fontFace: F, fontSize: 12.5, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.95, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 6.12, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · pager.c 7,910줄 / wal.c 4,789줄 (실측)", { x: 8.1, y: 6.58, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addNotes("⑦ Pager ● 담당 주간. ACID의 A(원자성)와 D(지속성)가 산다. 오늘은 크래시 시연(두 터미널)이 하이라이트.");
}

// ---------- S2 로드맵 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "로드맵", type: "T1", title: "15주 중 오늘 — 아래에서 위로 ③: Pager", n: 2, total: T, weekLabel: WK });
  roadmap(p, s, 11, {
    note: "⑦ Pager ● — \"ACID의 A와 D가 산다\" · 오늘의 산출물: 기준 그림 4종(락 5단계·커밋 파이프라인·WAL 프레임·wal-index) + 크래시 표 2장",
    agenda: ["약속·ACID", "락 5단계", "구조체·pcache", "읽기 경로", "쓰기·커밋", "WAL", "시연·정리"],
    inherit: "지난주가 넘겨준 것: 페이지 모델 · MemPage  →  이번 주가 넘길 것: 페이지 버퍼 규약 · OP_Transaction의 실체 (7주 22장의 부채)",
  });
  s.addNotes("11/15주, Ⅲ단계 3/4. B-Tree가 문 두드렸던 sqlite3PagerGet의 안쪽. OP_Transaction이 무엇을 불렀는지 오늘 완결.");
}

// ---------- ST 오늘의 이야기 (서사 자동 삽입)
{
  const s = p.addSlide();
  storyArc(p, s, { logline: "ACID의 A와 D가 사는 층 — 쓰기 전에 과거를 적어두거나, 미래를 옆에 적는다", beats: [["두 약속","버퍼 제공과 커밋/롤백 보장"],["락 5단계","NONE에서 EXCLUSIVE까지"],["커밋 파이프라인","선저널 → sync → 쓰기 → sync → 삭제"],["WAL","옆에 쓰고 나중에 옮긴다"],["다음 주","sqlite3OsRead의 끝 — VFS"]], n: 3, total: T, weekLabel: WK });
}

// ---------- D1 섹션: 약속과 락 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 1, of: 6, title: '약속과 락', bridge: 'B-Tree가 페이지를 달라던 걸 봤다', q: '그 요청을 누가 어떻게 보증하나?', n: 4, total: T, weekLabel: WK });
}

// ---------- S3 Pager의 두 약속
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · pager.c", type: "T2", title: "Pager의 두 약속 — B-Tree와 맺은 계약", n: 5, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 6.0, h: 3.3, fill: C.tint, title: "약속 ① 페이지를 준다", ts: 19, tY: 2.05 });
  s.addText("페이지 번호만 내민다 →\n메모리 버퍼 포인터를 받는다", { x: MAR + 0.3, y: 2.75, w: 5.4, h: 0.85, fontFace: F, fontSize: 15.5, bold: true, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("sqlite3PagerGet(pPager, pgno, &pPg, flags)\n\nB-Tree는 파일 오픈도, read()도 모른다 —\n10주 getAndInitPage가 기대한 것은 전부 이것", { x: MAR + 0.3, y: 3.7, w: 5.4, h: 1.3, fontFace: F, fontSize: 13, color: C.muted, margin: 0, lineSpacingMultiple: 1.2 });
  card(p, s, { x: 6.8, y: 1.8, w: 6.03, h: 3.3, fill: RD.soft, title: "약속 ② 쓰기 예고에 생존을 보장한다", titleColor: RD.deep, ts: 19, tY: 2.05 });
  s.addText("\"이 페이지 고치겠다\"고 예고하면 →\n커밋 또는 롤백 둘 중 하나가 온전히 일어난다", { x: 7.1, y: 2.75, w: 5.45, h: 0.85, fontFace: F, fontSize: 15.5, bold: true, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("sqlite3PagerWrite(pPg)\n\n크래시가 나도 DB는 \"커밋 전 상태\" 아니면\n\"커밋 후 상태\" — 중간 지대가 없다", { x: 7.1, y: 3.7, w: 5.45, h: 1.3, fontFace: F, fontSize: 13, color: C.muted, margin: 0, lineSpacingMultiple: 1.2 });
  band(p, s, "이 두 약속이 ACID의 A(원자성)와 D(지속성) — 나머지는 오늘 종점(64장)에서 한 번 더", { y: 5.6 });
  s.addNotes("계약 중심 서술. 10주 B-Tree가 페이지 번호로 달라고 한 것이 약속 ①, OP_Transaction의 실체가 약속 ②.");
}

// ---------- S4 ACID 지도
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · pager.c", type: "T4", title: "ACID 지도 — 네 글자가 각각 어디 사나", n: 6, total: T, weekLabel: WK });
  const acids = [
    ["A", "Atomicity 원자성", "all or nothing — 크래시에도", "⑦ Pager (선저널 + 재생)", RD.main, true],
    ["C", "Consistency 일관성", "제약 위반은 거부", "④~⑥ 상위 계층 (NOT NULL·FK·체크)", C.tint, false],
    ["I", "Isolation 격리", "동시 트랜잭션 안 섞임", "⑦ 락 + VDBE 격리 수준", RD.mid, false],
    ["D", "Durability 지속성", "커밋했으면 남는다", "⑦ Pager (sync 순서 설계)", RD.deep, true],
  ];
  acids.forEach((a, i) => {
    const x = MAR + (i % 2) * 6.3, y = 1.75 + Math.floor(i / 2) * 1.95;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 6.03, h: 1.75, rectRadius: 0.08, fill: { color: a[4] }, line: a[5] ? undefined : { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(a[0], { x: x + 0.22, y: y + 0.18, w: 1.0, h: 1.0, fontFace: F, fontSize: 44, bold: true, color: a[5] ? C.white : C.primDeep, margin: 0 });
    s.addText(a[1], { x: x + 1.35, y: y + 0.22, w: 4.5, h: 0.42, fontFace: F, fontSize: 16.5, bold: true, color: a[5] ? C.white : C.text, margin: 0 });
    s.addText(a[2], { x: x + 1.35, y: y + 0.66, w: 4.5, h: 0.36, fontFace: F, fontSize: 12.5, color: a[5] ? "FFDCD8" : C.muted, margin: 0 });
    s.addText(a[3], { x: x + 1.35, y: y + 1.12, w: 4.5, h: 0.42, fontFace: MONO, fontSize: 11.5, bold: true, color: a[5] ? C.white : C.primDeep, margin: 0 });
  });
  band(p, s, "A와 D는 전부 이 계층 — 붉은 두 칸이 오늘의 강의 실화주의 범위", { y: 5.85 });
  s.addNotes("I의 절반(락)도 여기서 다룬다. C는 상위 계층의 검사(6주) — 강의 구분 명확히.");
}

// ---------- S5 트랜잭션 상태 머신
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · pager.c", type: "T4", title: "트랜잭션 상태 머신 — Vdbe와 Pager의 이중 계층", n: 7, total: T, weekLabel: WK });
  const vrow = [["OP_Transaction", "쓰기 시작 예고"], ["OP_Halt", "정리 지시"], ["OP_AutoCommit", "커밋/롤백 트리거"]];
  s.addText("⑤ VDBE (vdbe.c)", { x: 0.7, y: 1.72, w: 3.0, h: 0.3, fontFace: F, fontSize: 12, bold: true, color: LAYERS[4].c, margin: 0 });
  vrow.forEach((v, i) => {
    const x = 0.7 + i * 4.0;
    gbox(s, { x, y: 2.05, w: 3.7, h: 0.62, txt: v[0], fill: LAYERS[4].c, tc: "241D04", fs: 12.5 });
    s.addText(v[1], { x, y: 2.7, w: 3.7, h: 0.3, align: "center", fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  const brow = [["sqlite3BtreeBeginTrans", "⑥ B-Tree"], ["sqlite3BtreeCommit", "⑥ B-Tree"], ["sqlite3BtreeRollback", "⑥ B-Tree"]];
  brow.forEach((b, i) => {
    const x = 0.7 + i * 4.0;
    arrow(p, s, x + 1.85, 3.02, x + 1.85, 3.38, { width: 1.75, color: LAYERS[5].c });
    gbox(s, { x, y: 3.4, w: 3.7, h: 0.62, txt: b[0], fill: LAYERS[5].c, fs: 12 });
  });
  arrow(p, s, 2.55, 4.04, 2.55, 4.4, { width: 2, color: RD.main });
  arrow(p, s, 6.55, 4.04, 6.55, 4.4, { width: 2, color: RD.main });
  arrow(p, s, 10.55, 4.04, 10.55, 4.4, { width: 2, color: RD.main });
  gbox(s, { x: 0.7, y: 4.42, w: 3.7, h: 1.15, txt: "sqlite3PagerBegin\neLock: SHARED→RESERVED\neState: READER→WRITER_LOCKED", fill: RD.main, mono: true, fs: 10.5 });
  gbox(s, { x: 4.7, y: 4.42, w: 3.7, h: 1.15, txt: "CommitPhaseOne + Two\n선저널→sync→쓰기→sync→삭제\neState: …→FINISHED→READER", fill: RD.deep, fs: 10.5 });
  gbox(s, { x: 8.7, y: 4.42, w: 3.7, h: 1.15, txt: "sqlite3PagerRollback\npager_playback (핫 저널)\n또는 캐시 복원 (WAL)", fill: RD.main, fs: 10.5 });
  band(p, s, "Vdbe는 '명령'을, Pager는 '상태'를 소유 — 7주 OP_Transaction이 부르던 아래쪽이 전부 이 그림", { y: 6.1 });
  s.addNotes("명령 계층(VDBE opcode)과 상태 계층(Pager eState/eLock)의 대응. 71장에서 OP_Transaction 부채 갚음.");
}

// ---------- S6 락 상태 5단계 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T4", title: "파일 락 5단계 — NONE에서 EXCLUSIVE까지 (기준 그림)", n: 8, total: T, weekLabel: WK });
  const stages = [
    ["NONE", "0", "잠금 없음", "열기 직후", C.tint, C.primDeep],
    ["SHARED", "1", "읽기 시작", "여러 연결 공존", C.tint2, C.primDeep],
    ["RESERVED", "2", "쓰기 예약", "커밋 전 캐시 수정", RD.pale, RD.deep],
    ["PENDING", "3", "커밋 준비", "새 SHARED 차단", RD.mid, "FFFFFF"],
    ["EXCLUSIVE", "4", "커밋 실행", "혼자만 접근", RD.main, "FFFFFF"],
  ];
  const bw = 2.28, gap2 = 0.18, y0 = 2.15, fh = 1.9;
  stages.forEach((st, i) => {
    const x = MAR + i * (bw + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.08, fill: { color: st[4] }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.12, y: y0 + 0.16, w: bw - 0.24, h: 0.42, align: "center", fontFace: MONO, fontSize: 14.5, bold: true, color: st[5], margin: 0 });
    s.addText(st[1], { x: x + 0.12, y: y0 + 0.58, w: bw - 0.24, h: 0.52, align: "center", fontFace: F, fontSize: 26, bold: true, color: st[5] === "FFFFFF" ? "FFE1DC" : C.prim, margin: 0 });
    s.addText(st[2], { x: x + 0.12, y: y0 + 1.14, w: bw - 0.24, h: 0.32, align: "center", fontFace: F, fontSize: 12, bold: true, color: st[5] === "FFFFFF" ? C.white : C.text, margin: 0 });
    s.addText(st[3], { x: x + 0.12, y: y0 + 1.48, w: bw - 0.24, h: 0.3, align: "center", fontFace: F, fontSize: 10, color: st[5] === "FFFFFF" ? "FFDCD8" : C.muted, margin: 0 });
    if (i < 4) arrow(p, s, x + bw + 0.01, y0 + fh / 2, x + bw + gap2 - 0.01, y0 + fh / 2, { width: 2.25 });
  });
  s.addText("xLock 올라갈 때 →          xUnlock 내려올 때 ← (한 단계씩, 점프 없음)", { x: MAR, y: 4.35, w: 12.33, h: 0.3, align: "center", fontFace: F, fontSize: 12, bold: true, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "SHARED는 공존한다", desc: "읽기 여러 개 나란히 가능 — SQLite 동시성의 기본 (unixVFS SHARED_FIRST..+510 범위 락)" },
    { lead: "RESERVED는 하나뿐", desc: "쓰기를 '예약' — 이 단계에선 디스크를 안 건드려서 읽기와 공존 (8장)" },
  ], { y: 4.8, rowH: 0.78 });
  s.addNotes("기준 그림 1호 — 12주 lockingv3와 재사용. 값 0~4는 sqlite3.h 699-703행 실측 (SQLITE_LOCK_NONE=0 … EXCLUSIVE=4).");
}

// ---------- S7 각 단계 허용/차단 표
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T2", title: "단계 × 허용/차단 — 표 하나로 경합이 읽힌다", n: 9, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["단계", "이 연결은", "다른 연결 읽기", "다른 연결 쓰기 시작", "새 읽기 진입"],
    colW: [2.1, 3.0, 2.4, 2.9, 1.93],
    rows: [
      ["SHARED", "읽기 트랜잭션", "가능 (공존)", "가능 → RESERVED 획득", "가능"],
      ["RESERVED", "캐시 수정 (디스크 X)", "가능 (공존)", "불가 — 예약자는 1명", "가능"],
      ["PENDING", "EXCLUSIVE 행선지 확보", "기존 SHARED는 계속", "불가", "불가 — 여기가 핵심"],
      ["EXCLUSIVE", "저널 재생·DB 쓰기", "불가", "불가", "불가"],
    ],
    fs: 12, rowH: 0.66, hlRow: 2,
  });
  band(p, s, "PENDING의 '새 읽기 진입 불가' 한 칸이 기아(starvation)를 막는다 — 9장", { y: 5.75 });
  s.addNotes("기준 표. lockingv3 규칙: SHARED는 다수, RESERVED/PENDING/EXCLUSIVE는 단독. PENDING 행 강조.");
}

// ---------- S8 RESERVED의 비밀
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T2", title: "RESERVED의 비밀 — 커밋 전 쓰기는 전부 캐시 안", n: 10, total: T, weekLabel: WK });
  gbox(s, { x: 0.9, y: 1.9, w: 3.3, h: 1.0, txt: "BEGIN; INSERT …", fill: C.tint, mono: true, fs: 12 });
  arrow(p, s, 4.25, 2.4, 4.95, 2.4, { width: 2 });
  gbox(s, { x: 5.0, y: 1.9, w: 3.4, h: 1.0, txt: "Pager 캐시 (더티 페이지)", fill: RD.soft, mono: false, fs: 12.5, tc: RD.deep });
  [["p1", "O"], ["p2", "X"], ["p3", "X"]].forEach((c2, i) => {
    const cx = 5.05 + i * 0.92;
    s.addText(c2[0], { x: cx, y: 3.04, w: 0.8, h: 0.22, align: "center", fontFace: MONO, fontSize: 9, bold: true, color: C.muted, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: cx, y: 3.28, w: 0.8, h: 0.45, rectRadius: 0.05, fill: { color: c2[1] === "O" ? C.tint : RD.pale } });
    s.addText(c2[1], { x: cx, y: 3.28, w: 0.8, h: 0.45, align: "center", valign: "middle", fontFace: MONO, fontSize: 13, bold: true, color: c2[1] === "O" ? C.primDeep : RD.deep, margin: 0 });
  });
  s.addText("O = 원본 그대로 · X = 캐시에서 수정(더티)", { x: 7.85, y: 3.42, w: 3.7, h: 0.35, fontFace: F, fontSize: 10.5, bold: true, color: C.accentText, margin: 0 });
  arrow(p, s, 8.45, 2.4, 9.15, 2.4, { color: C.muted, width: 2 });
  glab(s, { x: 8.3, y: 1.6, w: 1.2, txt: "커밋 때만", c: C.muted });
  gbox(s, { x: 9.2, y: 1.9, w: 3.2, h: 1.0, txt: "demo.db (안 건드림)", fill: "FFFFFF", mono: true, fs: 11.5, tc: C.muted, dash: true });
  rows3(p, s, [
    { lead: "실측: BEGIN; INSERT 2행 후 ls", desc: "demo.db 8,192 B 그대로 — 변한 것은 demo.db-journal 4,616 B 등장뿐 (57장 시연)" },
    { lead: "그래서 읽기와 공존", desc: "디스크가 옛 날 그대로면 다른 연결의 읽기는 계속 옳다 — RESERVED 독점이 싸지 않은 이유" },
    { lead: "저널은 이미 쓰고 있다", desc: "수정 '예고' 시점에 원본 페이지가 저널로 복사됨 — 30장 pager_write" },
  ], { y: 3.95, rowH: 0.9 });
  s.addNotes("핵심 통찰: RESERVED 동안 DB 파일은 무변화(실측), 수정은 캐시의 더티 페이지에만. 저널=원본 보험.");
}

// ---------- S9 PENDING의 존재 이유
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T2", title: "PENDING의 존재 이유 — 기아 방지의 디딤돌", n: 11, total: T, weekLabel: WK });
  s.addText("문제: EXCLUSIVE가 되려면 지금 잡고 있는\nSHARED를 전부 반납해야 한다.", { x: MAR, y: 1.8, w: 7.3, h: 1.0, fontFace: F, fontSize: 16.5, bold: true, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("읽는 연결이 계속 새로 들어오면\nSHARED 개수가 0이 되는 순간이 오지 않는다\n→ 쓰기 연결이 영원히 굶는다 (기아)", { x: MAR, y: 2.85, w: 7.3, h: 1.2, fontFace: F, fontSize: 13.5, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  gbox(s, { x: 8.3, y: 1.9, w: 4.2, h: 0.85, txt: "RESERVED + PENDING", fill: RD.mid, fs: 12 });
  arrow(p, s, 10.4, 2.78, 10.4, 3.12, { width: 2.25 });
  s.addText("새 SHARED 진입 차단", { x: 8.3, y: 2.82, w: 1.9, h: 0.55, fontFace: F, fontSize: 11, bold: true, color: C.accentText, margin: 0 });
  gbox(s, { x: 8.3, y: 3.15, w: 4.2, h: 0.85, txt: "기존 SHARED는 자연 종료", fill: C.tint2, fs: 11.5 });
  arrow(p, s, 10.4, 4.03, 10.4, 4.37, { width: 2.25 });
  gbox(s, { x: 8.3, y: 4.4, w: 4.2, h: 0.85, txt: "EXCLUSIVE — 커밋", fill: RD.main, fs: 12 });
  band(p, s, "PENDING = \"문 닫는 중\" 팻말 — 안에 있던 손님은 마저 보고, 새 손님은 다음까지", { y: 5.75 });
  s.addNotes("기아 방지가 PENDING 존재의 이유. RESERVED→PENDING→EXCLUSIVE 경로는 쓰기 커밋 파이프라인(37장) 초입.");
}

// ---------- S10 EXCLUSIVE
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T2", title: "EXCLUSIVE — 커밋의 무대, 저널 재생의 전제", n: 12, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "DB 파일에 쓰는 유일한 순간", desc: "더티 페이지 → DB 파일 전이(pager_write_pagelist)는 EXCLUSIVE에서만 — 34장" },
    { lead: "핫 저널 재생도 여기서", desc: "재오픈 시 저널이 핫이면 SharedLock 안에서 EXCLUSIVE를 얻고 pager_playback — 40장" },
    { lead: "짧게 잡고 빨리 놓는다", desc: "sync 두 번(fsync)이 이 구간의 비용 — 42장 synchronous와 직결" },
  ], { y: 1.85, rowH: 1.0 });
  card(p, s, { x: MAR, y: 5.0, w: 12.33, h: 1.15, fill: RD.soft, title: "주석 원문 (pager.c 5355행 무렵): \"RESERVED를 거치지 않고 바로 EXCLUSIVE — 다른 연결이 커밋 중 파일을 읽는 것을 막는다\"", titleColor: RD.deep, ts: 13.5 });
  s.addNotes("EXCLUSIVE가 필요한 두 이유(쓰기·재생) 정리. 재생 경로에서 RESERVED를 건너뛰는 이유는 주석 원문대로.");
}

// ---------- S11 락은 파일의 어느 바이트? ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T2", title: "락은 파일의 어느 바이트에 사나 — 범위 락 (➕)", n: 13, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.62, size: 12.5,
    header: "src/os.h : 160-166행 · v3.54.1",
    lines: [
      "#define PENDING_BYTE   (0x40000000)   /* 1GB 지점 */",
      "#define RESERVED_BYTE  (PENDING_BYTE+1)",
      "#define SHARED_FIRST   (PENDING_BYTE+2)",
      "#define SHARED_SIZE    510",
    ],
    hl: [0],
    note: "DB 파일 안의 특정 바이트에 fcntl(F_SETLK) 범위 락 — 파일 3개가 아니라 '바이트 3구역'",
  });
  const bytes = [
    { w: 8.0, t: "0 … 0x3FFFFFFF  데이터 (1GB 미만 — 락과 무관)", c: "FFFFFF", tc: C.muted, ln: true },
    { w: 1.35, t: "PENDING\n1B", c: RD.main, tc: "FFFFFF" },
    { w: 1.35, t: "RESERVED\n1B", c: RD.deep, tc: "FFFFFF" },
    { w: 1.6, t: "SHARED\n510B", c: RD.pale, tc: RD.deep },
  ];
  let sx = 0.55;
  bytes.forEach((b) => {
    s.addShape(p.shapes.RECTANGLE, { x: sx, y: 4.0, w: b.w - 0.08, h: 0.95, fill: { color: b.c }, line: b.ln ? { color: C.line, width: 1 } : undefined });
    s.addText(b.t, { x: sx, y: 4.0, w: b.w - 0.08, h: 0.95, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: b.tc, margin: 0 });
    sx += b.w;
  });
  s.addText("SHARED는 510바이트 안의 아무 칸이나 1개 잠금 — 여러 연결이 각기 다른 칸으로 공존", { x: 0.55, y: 5.1, w: 12.2, h: 0.32, fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "1GB보다 큰 DB는? — 그 지점 한 페이지(락 페이지)는 DB 내용으로 못 씀 (btree.c PENDING_BYTE_PAGE) · 지도는 12주", { y: 5.75 });
  s.addNotes("➕ 확장 슬라이드. os.h 실측. lockingv3.html의 바이트 지도 예고 — 12주 os_unix.c unixLock에서 fcntl 실물.");
}

// ---------- S12 다중 연결 시나리오 그림 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · lockingv3", type: "T4", title: "두 연결의 경합 타임라인 — A는 읽고 B는 쓴다 (➕)", n: 14, total: T, weekLabel: WK });
  const lanes = [
    { y: 2.0, name: "A (읽기)", steps: [["SHARED", 0.0, 3.2, C.tint2], ["SHARED", 3.6, 3.4, C.tint2], ["SHARED", 7.4, 3.0, C.tint]] },
    { y: 3.75, name: "B (쓰기)", steps: [["SHARED", 0.0, 2.2, C.tint2], ["RESERVED", 2.6, 4.0, RD.pale], ["PENDING", 7.0, 1.1, RD.mid], ["EXCLUSIVE", 8.4, 2.0, RD.main]] },
  ];
  s.addText("시간 →", { x: 11.3, y: 1.62, w: 1.0, h: 0.3, fontFace: F, fontSize: 11, bold: true, color: C.muted, margin: 0 });
  lanes.forEach((ln) => {
    s.addText(ln.name, { x: 0.5, y: ln.y + 0.22, w: 1.35, h: 0.35, fontFace: MONO, fontSize: 12, bold: true, color: C.text, margin: 0 });
    ln.steps.forEach((st) => {
      const x = 1.95 + st[1], w2 = st[2];
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: ln.y, w: w2, h: 0.8, rectRadius: 0.06, fill: { color: st[3] }, line: { color: C.line, width: 1 }, shadow: shadow() });
      s.addText(st[0], { x, y: ln.y, w: w2, h: 0.8, align: "center", valign: "middle", fontFace: MONO, fontSize: 11.5, bold: true, color: st[3] === RD.main || st[3] === RD.mid ? "FFFFFF" : (st[3] === RD.pale ? RD.deep : C.primDeep), margin: 0 });
    });
  });
  const marks = [
    ["t1  A 읽기 시작 — B도 SHARED로 읽기 가능", 2.05],
    ["t2  B RESERVED — A 읽기 계속 (디스크 무변화)", 4.65],
    ["t3  B PENDING — A의 새 읽기 문 닫힘", 7.55],
    ["t4  B EXCLUSIVE — 혼자 커밋, 곧바로 해제", 9.55],
  ];
  marks.forEach((m, i) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: m[1], y: 4.85 + (i % 2) * 0.55, w: 0.1, h: 0.34, rectRadius: 0.02, fill: { color: RD.main } });
    s.addText(m[0], { x: m[1] + 0.18, y: 4.83 + (i % 2) * 0.55, w: 5.6, h: 0.38, fontFace: F, fontSize: 11.5, color: C.text, margin: 0 });
  });
  band(p, s, "A는 B의 쓰기 내내 읽았다 — RESERVED의 공존(8장)이 만든 풍경, 막힌 건 t3~t4 잠깐뿐", { y: 6.1 });
  s.addNotes("➕ 기준 그림 후보. lane 다이어그램. t3에서 A의 '새' 읽기만 막힘 — 이미 시작된 읽기는 계속.");
}

// ---------- D2 섹션: 자료구조 — Pager·PgHdr·캐시 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 2, of: 6, title: "자료구조 — Pager·PgHdr·캐시", bridge: "약속의 주인을 만났다", q: "페이지 버퍼의 생애는 어떤가?", n: 15, total: T, weekLabel: WK });
}

// ---------- S13 Pager 구조체
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T3", title: "struct Pager — 연결 하나 아래의 페이지 세계", n: 16, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.45, size: 12,
    header: "src/pager.c : struct Pager 619행 · v3.54.1 (앞부분 발췌)",
    lines: [
      "struct Pager {",
      "  sqlite3_vfs *pVfs;   /* OS functions to use for IO */",
      "  /* — 주석 원문: 아래부터 'state of the pager' 블록 — */",
      "  u8 eState;      /* Pager state (OPEN, READER, WRITER_LOCKED..) */",
      "  u8 eLock;       /* Current lock held on database file */",
      "  Pgno dbSize;    /* Number of pages in the database */",
      "  Bitvec *pInJournal; /* One bit for each page in the file */",
      "  sqlite3_file *fd;   /* File descriptor for database */",
      "  sqlite3_file *jfd;  /* File descriptor for main journal */",
      "  PCache *pPCache;    /* Pointer to page cache object */",
      "  Wal *pWal;      /* Write-ahead log used by \"wal\" */",
      "  ...             /* 약 60여 필드 — 이번 주 필요한 건 5개 */",
      "};",
    ],
    hl: [3, 6, 9],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.65, fill: RD.soft, title: "오늘 볼 필드 5개", titleColor: RD.deep, body: "eState · eLock · jfd(저널)\npInJournal · pPCache(+pWal)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.5, w: 4.38, h: 1.65, fill: C.tint2, title: "설계의 단서", body: "구성(불변)과 상태(가변)을\n주석으로 경계 지은 구조체", tY: 3.7, ts: 14.5 });
  band(p, s, "Pager 하나가 파일 3개(fd·jfd·pWal)와 캐시(pPCache)를 거느린다", { y: 5.45 });
  s.addNotes("619행 실측. 'configuration vs state' 주석 블록 경계가 원문에 있음 — 필드 5개 규칙(2주) 적용.");
}

// ---------- S14 eState 상태 표
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T2", title: "eState — Pager 자신의 7가지 상태와 전이", n: 17, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["eState", "값", "의미", "다음 단계 (전이 함수)"],
    colW: [3.0, 0.9, 4.43, 4.0],
    rows: [
      ["PAGER_OPEN", "0", "열렸으나 아직 아무 잠금 없음", "READER ← sqlite3PagerSharedLock"],
      ["PAGER_READER", "1", "SHARED 확보, 읽기 가능", "WRITER_LOCKED ← sqlite3PagerBegin"],
      ["PAGER_WRITER_LOCKED", "2", "RESERVED 획득, 저널 미개설", "CACHEMOD ← pager_open_journal"],
      ["PAGER_WRITER_CACHEMOD", "3", "저널 열고 캐시 수정 중", "DBMOD ← syncJournal"],
      ["PAGER_WRITER_DBMOD", "4", "DB 파일에 쓰는 중", "FINISHED ← CommitPhaseOne"],
      ["PAGER_WRITER_FINISHED", "5", "DB sync까지 완료, 저널 남음", "READER ← CommitPhaseTwo"],
      ["PAGER_ERROR", "6", "오류 — 재시도 전까지 유지", "(회복: SharedLock 재시도)"],
    ],
    fs: 11.5, rowH: 0.47,
  });
  band(p, s, "값·전이 전부 pager.c 351-357행·160행 주석 실측 — WRITER 4단계가 33~36장 커밋 이야기의 뼈대", { y: 6.15 });
  s.addNotes("기준 표. eLock(파일 락 단계)과 eState(pager 내부 상태)는 다른 값 — 혼동 주의 포인트.");
}

// ---------- S15 PgHdr
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T3", title: "struct PgHdr — 캐시 안의 페이지 한 장", n: 18, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.7, h: 3.6, size: 12,
    header: "src/pcache.h : struct PgHdr 26행 · v3.54.1 (발췌)",
    lines: [
      "struct PgHdr {",
      "  sqlite3_pcache_page *pPage; /* Pcache handle */",
      "  void *pData;     /* Page data — 4,096바이트 버퍼 */",
      "  PCache *pCache;  /* Cache that owns this page */",
      "  Pager *pPager;   /* The pager this page is part of */",
      "  Pgno pgno;       /* Page number for this page */",
      "  u16 flags;       /* PGHDR flags defined below */",
      "  /* — 아래는 pcache.c 전용(캡슐화) — */",
      "  i64 nRef;        /* Number of users of this page */",
      "  PgHdr *pDirtyNext; /* Next in list of dirty pages */",
      "  PgHdr *pDirtyPrev; /* Previous element */",
      "};",
      "#define PGHDR_DIRTY     0x002  /* 더티 목록에 있음 */",
      "#define PGHDR_WRITEABLE 0x004  /* 저널링됨 — 수정 가능 */",
    ],
    hl: [2, 5, 6],
  });
  card(p, s, { x: 8.45, y: 1.7, w: 4.38, h: 1.7, fill: RD.soft, title: "필드 5개", titleColor: RD.deep, body: "pData(버퍼) · pgno(번호)\nflags(더티·쓰기가능) · nRef\npDirtyNext/Prev(더티 리스트)", tY: 1.9, ts: 14.5 });
  card(p, s, { x: 8.45, y: 3.55, w: 4.38, h: 1.7, fill: C.tint2, title: "10주 MemPage와 짝", body: "MemPage는 pData를 '해석한 조망'\n— 같은 메모리, 다른 관점", tY: 3.75, ts: 14.5 });
  band(p, s, "flags의 2비트(PGHDR_DIRTY·WRITEABLE)가 19장 더티 관리와 30장 선저널의 핵심 플래그", { y: 5.6 });
  s.addNotes("pcache.h 26행 실측. WRITEABLE=0x004는 저널 기록 후에야 세팅 — pager_write 6176행에서 확인(30장).");
}

// ---------- S16 페이지 캐시 계층 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T4", title: "페이지 캐시 3층 — Pager ↔ pcache.c ↔ pcache1.c", n: 19, total: T, weekLabel: WK });
  gbox(s, { x: 2.3, y: 1.8, w: 8.7, h: 0.95, txt: "Pager (pager.c) — 트랜잭션·저널·락 담당, 캐시는 위임", fill: RD.main, mono: false, fs: 13.5 });
  arrow(p, s, 6.65, 2.78, 6.65, 3.18, { width: 2.5 });
  glab(s, { x: 7.4, y: 2.82, w: 3.6, txt: "pPCache 포인터 (13장)", c: C.accentText });
  gbox(s, { x: 2.3, y: 3.2, w: 8.7, h: 0.95, txt: "pcache.c — 공용 프론트(인터페이스) PgHdr 래핑·더티 목록", fill: RD.deep, mono: false, fs: 13.5 });
  arrow(p, s, 6.65, 4.18, 6.65, 4.58, { width: 2.5 });
  glab(s, { x: 7.4, y: 4.22, w: 3.9, txt: "sqlite3_pcache_methods2 (17·18장)", c: C.accentText });
  gbox(s, { x: 2.3, y: 4.6, w: 8.7, h: 0.95, txt: "pcache1.c — 기본 구현(해시 + LRU) · 교체 가능(다른 구현으로 갈아끼움)", fill: RD.mid, mono: false, fs: 13 });
  rows3(p, s, [
    { lead: "왜 층을 나눴나", desc: "Pager는 '정책'(언제 읽고 저널할지), pcache는 '수납'(어디에 어떻게 보관) — 12주 VFS와 같은 플러그인 구조" },
  ], { y: 5.7, rowH: 0.85 });
  s.addNotes("기준 그림 2호. pcache1은 sqlite3_config(SQLITE_CONFIG_PCACHE2)로 교체 가능 — 플러그인 경계 실물.");
}

// ---------- S17 pcache.c 인터페이스
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T2", title: "pcache.c 인터페이스 — 이름만으로 읽는 계약 (이름만)", n: 20, total: T, weekLabel: WK });
  const fns = [
    ["sqlite3PcacheOpen", "캐시 생성"],
    ["sqlite3PcacheFetch", "조회(슬롯 확보)"],
    ["sqlite3PcacheFetchStress", "미스 시 비용 처리"],
    ["sqlite3PcacheFetchFinish", "PgHdr로 포장"],
    ["sqlite3PcacheRelease", "참조 내려놓기"],
    ["sqlite3PcacheMakeDirty", "더티 표시"],
    ["sqlite3PcacheMakeClean", "클린 표시"],
    ["sqlite3PcacheDirtyList", "더티 목록 꺼내기"],
    ["sqlite3PcacheCleanAll", "전부 클린으로"],
    ["sqlite3PcacheTruncate", "n페이지 뒤 제거"],
    ["sqlite3PcachePagecount", "개수"],
    ["sqlite3PcacheClose", "캐시 해제"],
  ];
  fns.forEach((f2, i) => {
    const x = MAR + (i % 3) * 4.17, y = 1.8 + Math.floor(i / 3) * 0.98;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.99, h: 0.84, rectRadius: 0.06, fill: { color: i === 1 || i === 5 || i === 7 ? RD.soft : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(f2[0], { x: x + 0.18, y: y + 0.08, w: 3.65, h: 0.36, fontFace: MONO, fontSize: 12, bold: true, color: RD.deep, margin: 0 });
    s.addText(f2[1], { x: x + 0.18, y: y + 0.44, w: 3.65, h: 0.32, fontFace: F, fontSize: 11, color: C.muted, margin: 0 });
  });
  band(p, s, "붉은 3개가 이번 주 등장인물 — Fetch(22·23장) · MakeDirty(30장) · DirtyList(34장)", { y: 6.0 });
  s.addNotes("이름만 규칙(계획서). 12개 중 실제 밟는 건 3개 — 나머지는 눈에 익히기만.");
}

// ---------- S18 pcache1.c 기본 구현
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T2", title: "pcache1.c 기본 구현 — 해시 + LRU (이름만)", n: 21, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "찾기: 페이지 번호 해시", desc: "pcache1Fetch — pgno → 버킷 → PgHdr1 (충돌 체이닝)" },
    { lead: "밀어내기: LRU", desc: "purgeable 목록의 꼬리부터 회수 — nRef==0인 페이지만 후보" },
    { lead: "교체 가능한 기본값", desc: "pcache1Create/Fetch/Cachesize/Pagecount/Truncate/Destroy — sqlite3_pcache_methods2 슬롯에 장착" },
  ], { y: 1.85, rowH: 1.05 });
  card(p, s, { x: MAR, y: 5.05, w: 12.33, h: 1.05, fill: C.tint2, title: "전역 풀: 여러 연결의 캐시가 purgeable 목록 하나를 공유 — 메모리 총량을 sqlite3_config로 통제 (설계 원문 취지)", ts: 13.5 });
  s.addNotes("이름만 규칙. LRU=가장 오래 안 쓴 페이지부터 버림. week02 플러그인 이야기의 pcache 버전.");
}

// ---------- S19 더티 페이지 관리 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T4", title: "더티 페이지의 일생 — 수정에서 기록까지", n: 22, total: T, weekLabel: WK });
  const steps = [
    ["① 읽음", "Get → 캐시 적입\nnRef=1, CLEAN", C.tint2, C.primDeep],
    ["② 예고", "PagerWrite\n선저널 시작", RD.soft, RD.deep],
    ["③ 더티", "MakeDirty\npDirty 리스트행", RD.pale, RD.deep],
    ["④ 커밋", "DirtyList 순회\nDB 파일로 기록", RD.mid, "FFFFFF"],
    ["⑤ 클린", "CleanAll\n리스트 비움", C.tint, C.primDeep],
  ];
  const bw = 2.28, gap2 = 0.18, y0 = 2.1, fh = 1.7;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.08, fill: { color: st[2] }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.12, y: y0 + 0.14, w: bw - 0.24, h: 0.4, align: "center", fontFace: F, fontSize: 14.5, bold: true, color: st[3], margin: 0 });
    s.addText(st[1], { x: x + 0.12, y: y0 + 0.6, w: bw - 0.24, h: 0.95, align: "center", fontFace: MONO, fontSize: 10.5, bold: true, color: st[3] === "FFFFFF" ? "FFFFFF" : C.text, margin: 0, lineSpacingMultiple: 1.2 });
    if (i < 4) arrow(p, s, x + bw + 0.01, y0 + fh / 2, x + bw + gap2 - 0.01, y0 + fh / 2, { width: 2.25 });
  });
  s.addText("롤백이면?  ④ 대신 캐시의 더티 페이지를 버리고 저널 원본으로 되돌려 읽는다 — 리스트는 그냥 비워짐", { x: MAR, y: 4.15, w: 12.33, h: 0.35, align: "center", fontFace: F, fontSize: 12.5, bold: true, color: C.accentText, margin: 0 });
  rows3(p, s, [
    { lead: "플래그 2비트가 상태기계", desc: "PGHDR_DIRTY(목록 소속) + PGHDR_WRITEABLE(선저널 완료) — 15장 발죽의 그 비트들" },
    { lead: "캐시가 넘치면 (spill)", desc: "aStat[PAGER_STAT_SPILL] — 더티 페이지가 미리 DB로 흘러나갈 수도 있다 (42장·이름만)" },
  ], { y: 4.75, rowH: 0.85 });
  s.addNotes("기준 그림 3호. ③→④가 sqlite3PcacheDirtyList 순회(pager_write_pagelist) — 커밋 파이프라인 37장의 재료.");
}

// ---------- S20 자료구조 요약 표
{
  const s = p.addSlide();
  frame(p, s, { block: "⑦ Pager · 자료구조", type: "T2", title: "자료구조 요약 — 3층 각자의 소유물", n: 23, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["층", "구조체", "기억할 필드", "파일 (실측 위치)"],
    colW: [1.9, 2.5, 4.43, 3.5],
    rows: [
      ["정책", "Pager", "eState · eLock · jfd · pInJournal · pPCache", "src/pager.c:619"],
      ["프론트", "PgHdr", "pData · pgno · flags · nRef · pDirtyNext", "src/pcache.h:26"],
      ["구현", "PCache1/PgHdr1", "해시 버킷 · LRU 링크 (이름만)", "src/pcache1.c"],
      ["로그", "Wal", "hdr(WalIndexHdr) · readLock (51장)", "src/wal.c:328 무렵"],
    ],
    fs: 12.5, rowH: 0.62,
  });
  band(p, s, "4행의 Wal은 후반부(44장~) 주인공 — 미리 자리만", { y: 5.5 });
  s.addNotes("3층+Wal 표. 위치 전부 실측. 다음 장부터 읽기 경로 추적 시작.");
}

// ---------- D3 섹션: 읽기 — 캐시 적중과 미스 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 3, of: 6, title: "읽기 — 캐시 적중과 미스", bridge: "구조를 알았다", q: "3주 스택 한가운데의 그 함수의 실체는?", n: 24, total: T, weekLabel: WK });
}

// ---------- S21 sqlite3PagerGet 진입
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T5", title: "① sqlite3PagerGet — B-Tree가 페이지를 달라는 곳", n: 25, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3BtreeTableMoveto", "getAndInitPage (10주)", "sqlite3PagerGet"],
    cur: 2,
    header: "src/pager.c : sqlite3PagerGet 5788행 · v3.54.1",
    lines: [
      "int sqlite3PagerGet(",
      "  Pager *pPager,   /* The pager open on the database file */",
      "  Pgno pgno,       /* Page number to fetch */",
      "  DbPage **ppPage, /* Write a pointer to the page here */",
      "  int flags        /* PAGER_GET_XXX flags */",
      "){",
      "#if 0 /* Trace page fetch by setting to 1 */",
      "#else",
      "  /* Normal, high-speed version of sqlite3PagerGet() */",
      "  return pPager->xGet(pPager, pgno, ppPage, flags);",
      "#endif",
      "}",
    ],
    hl: [9],
    note: "몸체는 사실상 한 줄 — xGet 함수 포인터로 위임 (getPageNormal이 꽂혀 있음)",
  });
  s.addNotes("10주 getAndInitPage의 아래쪽 실체. xGet 간접 호출은 메모리 DB 등에서 다른 구현을 꽂기 위한 훅.");
}

// ---------- S22 pcache 조회 (적중)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T5", title: "② pcache 조회 — 있으면 바로 반환 (적중)", n: 26, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerGet", "getPageNormal", "sqlite3PcacheFetch"],
    cur: 2,
    header: "src/pager.c : getPageNormal 5597행 · v3.54.1 (적중 경로 발췌)",
    lines: [
      "pBase = sqlite3PcacheFetch(pPager->pPCache, pgno, 3);",
      "...",
      "pPg = *ppPage = sqlite3PcacheFetchFinish(",
      "                    pPager->pPCache, pgno, pBase);",
      "...",
      "if( pPg->pPager && !noContent ){",
      "  /* In this case the pcache already contains",
      "  ** an initialized copy of the page. */",
      "  pPager->aStat[PAGER_STAT_HIT]++;",
      "  return SQLITE_OK;      /* ← 적중: 추가 I/O 없음 */",
      "}",
    ],
    hl: [8, 9],
    note: "이미 초기화된 사본(pPager 필드 세팅됨)이면 통계만 올리고 반환 — 디스크 왕복 0회",
  });
  s.addNotes("aStat[HIT/MISS/WRITE/SPILL]는 pager.c 713-716행 실측 — PRAGMA가 아닌 내부 계기판.");
}

// ---------- S23 getPageNormal 개관 (미스 경로)
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T5", title: "③ getPageNormal 개관 — 미스 경로의 지도", n: 27, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerGet", "getPageNormal", "readDbPage"],
    cur: 1,
    header: "src/pager.c : getPageNormal 5597행 · v3.54.1 (뼈대)",
    size: 12,
    lines: [
      "if( pBase==0 ){                       /* 캐시에 없음 */",
      "  rc = sqlite3PcacheFetchStress(...); /* 슬롯 마련 */",
      "pPg = sqlite3PcacheFetchFinish(...);",
      "if( pPg->pPager && !noContent ){",
      "  aStat[PAGER_STAT_HIT]++; return OK; /* 적중 */",
      "}else{                    /* 새 페이지 — 초기화 필요 */",
      "  /* 락 페이지(pgno)는 CORRUPT — 11장 */",
      "  if( !isOpen(fd) || dbSize<pgno",
      "      || noContent ){",
      "    memset(pPg->pData, 0, pageSize); /* 빈 페이지 */",
      "  }else{",
      "    aStat[PAGER_STAT_MISS]++;",
      "    rc = readDbPage(pPg);   /* ← 미스: 디스크로 */",
      "  }",
    ],
    hl: [12, 13],
    note: "갈림길 2개 — 파일보다 큰 번호는 0으로 채우고(새 페이지), 아니면 readDbPage로 읽는다",
  });
  s.addNotes("지도 그림 역할의 발췌. PENDING_BYTE 페이지(pgno)는 DB에 못 쓰는 페이지 — 11장과 연결.");
}

// ---------- S24 readDbPage
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T5", title: "④ readDbPage — 실제 읽기, 여기서 WAL이 갈린다", n: 28, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["getPageNormal", "readDbPage", "sqlite3OsRead (12주)"],
    cur: 1,
    header: "src/pager.c : readDbPage 3075행 · v3.54.1 (발췌)",
    lines: [
      "static int readDbPage(PgHdr *pPg){",
      "  ...",
      "  if( pagerUseWal(pPager) ){",
      "    rc = sqlite3WalFindFrame(pPager->pWal,",
      "                             pPg->pgno, &iFrame);",
      "  }",
      "  if( iFrame ){",
      "    rc = sqlite3WalReadFrame(pWal, iFrame,",
      "                pageSize, pPg->pData);  /* WAL에서 */",
      "  }else",
      "  {",
      "    i64 iOffset = (pPg->pgno-1)*(i64)pPager->pageSize;",
      "    rc = sqlite3OsRead(pPager->fd, pPg->pData,",
      "                       pPager->pageSize, iOffset);",
      "  }",
    ],
    hl: [2, 11, 12],
    note: "WAL 모드면 프레임부터 찾고, 아니면 오프셋 = (pgno−1)×4,096 — sqlite3OsRead는 12주 첫 손님",
  });
  s.addNotes("읽기의 최종 분기. FindFrame은 49장에서 실물 발죽. (pgno-1)*pageSize는 10주 '오프셋 공식'의 실체.");
}

// ---------- S25 버퍼 채워 반환 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T4", title: "디스크에서 B-Tree까지 — 한 페이지의 여정", n: 29, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 2.0, w: 2.6, h: 0.95, txt: "demo.db\n오프셋 (pgno-1)×4096", fill: "FFFFFF", fs: 10.5, tc: C.muted, dash: true });
  arrow(p, s, 3.35, 2.47, 4.3, 2.47, { width: 2.5 });
  glab(s, { x: 3.2, y: 2.05, w: 1.3, txt: "read()" });
  gbox(s, { x: 4.35, y: 2.0, w: 2.6, h: 0.95, txt: "커널 페이지 캐시\n(OS — 12주)", fill: C.tint2, fs: 10.5 });
  arrow(p, s, 7.0, 2.47, 7.95, 2.47, { width: 2.5 });
  gbox(s, { x: 8.0, y: 2.0, w: 2.6, h: 0.95, txt: "PgHdr.pData\n4,096 B 버퍼", fill: RD.main, fs: 11 });
  arrow(p, s, 10.65, 2.47, 11.6, 2.47, { width: 2.5 });
  gbox(s, { x: 11.0, y: 1.72, w: 1.8, h: 0.62, txt: "MemPage", fill: LAYERS[5].c, fs: 10.5 });
  glab(s, { x: 11.0, y: 2.38, w: 1.8, txt: "같은 메모리", fs: 9 });
  rows3(p, s, [
    { lead: "캐시 2층", desc: "SQLite pcache(연결 단위) + 커널 페이지 캐시(OS 단위) — read()가 디스크까지 갈 필요는 또 없다" },
    { lead: "반환값은 포인터", desc: "*ppPage = pPg — B-Tree는 이 버퍼를 MemPage로 해석(10주) — 복사가 없다" },
    { lead: "다 쓰면 Release", desc: "nRef-- → 0이면 LRU 후보로 — 18장" },
  ], { y: 3.45, rowH: 0.9 });
  band(p, s, "\"B-Tree는 파일을 모른다\"는 문장이 이 여정 한 컷 — 28장에서 요약", { y: 6.2 });
  s.addNotes("기준 그림 4호. MemPage=pData 같은 메모리 다른 조망(10주 회상). 12주에서 read() 왼쪽을 연다.");
}

// ---------- S26 3주 스택 한가운데 토막
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T4", title: "3주 추적 스택의 한가운데 — 드디어 설명하는 토막", n: 30, total: T, weekLabel: WK });
  const stack = [
    ["shell.c : do_meta_command", C.tint, C.primDeep],
    ["prepare.c : sqlite3_prepare", C.tint, C.primDeep],
    ["vdbeapi.c : sqlite3_step", C.tint, C.primDeep],
    ["vdbe.c : OP_Column", LAYERS[4].c, "241D04"],
    ["btree.c : OP_Column → sqlite3BtreeTableMoveto", LAYERS[5].c, "FFFFFF"],
    ["btree.c : getAndInitPage", LAYERS[5].c, "FFFFFF"],
    ["pager.c : sqlite3PagerGet  ← 오늘", RD.main, "FFFFFF"],
    ["os_unix.c : unixRead (12주)", C.tint2, C.primDeep],
  ];
  stack.forEach((f2, i) => {
    const y = 1.74 + i * 0.54;
    const isCur = i === 6;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 2.0, y, w: 9.3, h: 0.48, rectRadius: 0.05, fill: { color: f2[1] }, shadow: isCur ? shadow() : undefined, line: isCur ? { color: RD.main, width: 2 } : undefined });
    s.addText(f2[0], { x: 2.2, y, w: 8.9, h: 0.48, valign: "middle", fontFace: MONO, fontSize: isCur ? 12.5 : 11.5, bold: isCur, color: f2[2], margin: 0 });
  });
  band(p, s, "3주가 약속했던 \"나중에 설명\"의 자리 — 남은 미지는 단 한 칸 unixRead (다음 주)", { y: 6.2 });
  s.addNotes("3주 기준 그림 회상 판. 토막이 채워지는 성취감 슬라이드 — 다음 주 표지(72장)로 이어짐.");
}

// ---------- S27 캐시 크기 기본값 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T2", title: "캐시 크기 기본값 — PRAGMA cache_size (➕)", n: 31, total: T, weekLabel: WK });
  s.addText("-2000", { x: MAR, y: 1.75, w: 5.2, h: 1.3, fontFace: MONO, fontSize: 60, bold: true, color: RD.main, margin: 0 });
  s.addText("기본값 (실측) — 단위 KiB → 약 2 MB", { x: MAR + 0.05, y: 3.05, w: 5.6, h: 0.38, fontFace: F, fontSize: 14.5, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "음수 = 키비바이트 예산", desc: "양수면 페이지 개수(예: 2000페이지 ≈ 7.8MB) — 두 모드가 존재" },
    { lead: "바꾸는 순간", desc: "sqlite3PcacheSetCachesize → pcache1Cachesize — nMax만 갱신, 재시작 없음" },
    { lead: "계기판", desc: "aStat[HIT·MISS·WRITE·SPILL] (pager.c:713) — sqlite3_db_status로 관찰 가능" },
  ], { x: 6.3, y: 1.8, w: 6.55, rowH: 1.3 });
  band(p, s, "기본 2MB면 4,096B 페이지 약 500장 — 오늘 시연 db(2페이지)는 전부 상주하고도 남는다", { y: 5.7 });
  s.addNotes("➕. 실측: PRAGMA cache_size → -2000, page_size → 4096. 60장 시연에서 -wal 4,152B가 1프레임인 것과도 연결.");
}

// ---------- S28 읽기 요약
{
  const s = p.addSlide();
  frame(p, s, { block: "읽기 경로 · sqlite3PagerGet", type: "T2", title: "읽기 요약 — B-Tree는 파일을 모른다, 계약의 힘", n: 32, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "호출 3개가 전부", desc: "PagerGet(xGet) → PcacheFetch → readDbPage — 적중이면 디스크 0회" },
    { lead: "계약의 힘", desc: "btree.c 어디에도 open/read/lseek이 없다 — 11주 내용을 btree.c가 전혀 모른 채 성립" },
    { lead: "이제 쓰기로", desc: "읽기엔 상태 변화가 없었다(eState=READER 그대로) — 쓰기는 상태 기계를 탄다: 29장부터", },
  ], { y: 1.9, rowH: 1.1 });
  band(p, s, "\"캡슐화는 문서가 아니라 호출 그래프로 증명된다\" — 오늘의 첫 결론", { y: 5.6 });
  s.addNotes("읽기 절반 정리. btree.c grep으로 open/read 없음을 보여주는 것도 좋은 앙코르.");
}

// ---------- D4 섹션: 쓰기와 커밋 — 저널 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 4, of: 6, title: "쓰기와 커밋 — 저널", bridge: "읽기의 저변을 봤다", q: "크래시가 나도 과거로 돌아가는 법은?", n: 33, total: T, weekLabel: WK });
}

// ---------- S29 sqlite3PagerWrite
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑤ sqlite3PagerWrite — \"이 페이지 고치겠다\"", n: 34, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_Insert", "sqlite3BtreeInsert (10주)", "sqlite3PagerWrite", "pager_write"],
    cur: 2,
    header: "src/pager.c : sqlite3PagerWrite 6296행 · v3.54.1",
    size: 12,
    lines: [
      "int sqlite3PagerWrite(PgHdr *pPg){",
      "  if( (pPg->flags & PGHDR_WRITEABLE)!=0",
      "       && pPager->dbSize>=pPg->pgno ){",
      "    if( pPager->nSavepoint )",
      "      return subjournalPageIfRequired(pPg);",
      "    return SQLITE_OK;    /* 이미 예고된 페이지 */",
      "  }else if( pPager->errCode ){",
      "    return pPager->errCode;",
      "  }else if( pPager->sectorSize > pageSize ){",
      "    return pagerWriteLargeSector(pPg);",
      "  }else{",
      "    return pager_write(pPg);   /* 첫 예고 본체 */",
      "  }",
      "}",
    ],
    hl: [1, 11],
    note: "두 번째 예고부터는 깎아 없던 셈치고 OK — 진짜 일은 첫 예고 때 pager_write에서",
  });
  s.addNotes("10주 insertCell 위쪽 호출자. PGHDR_WRITEABLE 플래그가 멱등성의 열쇠(15장 비트).");
}

// ---------- S30 pager_write (선저널)
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑥ pager_write — 원본 페이지를 저널에 먼저 (선저널)", n: 35, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerWrite", "pager_write", "pagerAddPageToRollbackJournal"],
    cur: 1,
    header: "src/pager.c : pager_write 6110행 · v3.54.1 (발췌)",
    size: 12,
    lines: [
      "if( pPager->eState==PAGER_WRITER_LOCKED ){",
      "  rc = pager_open_journal(pPager);  /* 저널 이때 연다 */",
      "}",
      "sqlite3PcacheMakeDirty(pPg);        /* 더티 표시 */",
      "if( pInJournal!=0 && !BitvecTest(pgno) ){",
      "  if( pPg->pgno<=pPager->dbOrigSize ){",
      "    rc = pagerAddPageToRollbackJournal(pPg);",
      "    /* ↑ pgno(4B) + 원본 페이지(4096B) + cksum(4B) */",
      "  }else{",
      "    pPg->flags |= PGHDR_NEED_SYNC;  /* 새 페이지 */",
      "  }",
      "}",
      "pPg->flags |= PGHDR_WRITEABLE;  /* 이제 수정 허가 */",
    ],
    hl: [1, 5, 6],
    note: "순서가 법이다: 저널 기록 → WRITEABLE — 아직 저널 안 된 페이지는 절대 못 고친다",
  });
  s.addNotes("선저널 = ACID 'A'의 코드상 근거. 새 페이지(dbOrigSize 초과)는 원본이 없으니 NEED_SYNC만 — 시연 57장 실측(첫 트랜잭션 저널=헤더만 512B)의 원인.");
}

// ---------- S31 저널 파일 구조 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T4", title: "저널 파일 구조 — 헤더 + (번호, 원본)들의 배열 (기준 그림)", n: 36, total: T, weekLabel: WK });
  s.addShape(p.shapes.RECTANGLE, { x: 0.7, y: 2.0, w: 2.35, h: 1.55, fill: { color: RD.main }, shadow: shadow() });
  s.addText("저널 헤더\n28B (섹터로 패딩)\n512B (실측)", { x: 0.7, y: 2.0, w: 2.35, h: 1.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: C.white, margin: 0 });
  const recs = [
    ["pgno\n4B", 0.95, RD.deep], ["원본 페이지\n4,096B", 2.3, RD.mid], ["cksum\n4B", 0.95, RD.deep],
    ["pgno\n4B", 0.95, RD.deep], ["원본 페이지\n4,096B", 2.3, RD.mid], ["cksum\n4B", 0.95, RD.deep],
  ];
  let sx = 3.25;
  recs.forEach((r) => {
    s.addShape(p.shapes.RECTANGLE, { x: sx, y: 2.0, w: r[1], h: 1.55, fill: { color: r[2] }, line: { color: "FFFFFF", width: 1.5 } });
    s.addText(r[0], { x: sx, y: 2.0, w: r[1], h: 1.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: r[2] === RD.mid ? RD.tx : "FFFFFF", margin: 0 });
    sx += r[1];
  });
  s.addText("…\n반복", { x: 11.72, y: 2.0, w: 0.8, h: 1.55, align: "center", valign: "middle", fontFace: F, fontSize: 10, bold: true, color: C.muted, margin: 0 });
  const hdrf = [["0", "매직 8B\nd9 d5 05 f9…"], ["8", "nRec 4B\n(또는 -1)"], ["12", "cksumInit 4B\n난수"], ["16", "초기 페이지수 4B"], ["20", "섹터크기 4B"], ["24", "페이지크기 4B"]];
  hdrf.forEach((f2, i) => {
    const x = 0.7 + i * 2.0;
    gbox(s, { x, y: 4.12, w: 0.95, h: 0.55, txt: f2[0], fill: RD.soft, fs: 10.5, tc: RD.deep });
    s.addText(f2[1], { x: x + 1.0, y: 4.12, w: 1.0, h: 0.55, fontFace: MONO, fontSize: 8.5, bold: true, color: C.muted, margin: 0 });
  });
  s.addText("헤더 28B 구성 (writeJournalHdr 주석 1470-1481행 실측) · JOURNAL_PG_SZ = pageSize+8 (765행)", { x: 0.7, y: 3.62, w: 12.0, h: 0.28, fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "실측 대조: INSERT 2행 저널 = 512B 헤더 + 4,104B 레코드 1개 = 4,616B — 그림 그대로 (57장)", { y: 5.3 });
  s.addNotes("기준 그림 5호. 매직은 커밋 sync 때 기입 — 커밋 전 크래시면 첫 바이트 0(38장 표의 재료). 12주 lockingv3에서 재사용.");
}

// ---------- S32 저널 헤더 체크섬
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T2", title: "저널 헤더의 체크섬 — 핫 저널 판별의 재료", n: 37, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "cksumInit는 트랜잭션마다 새 난수", desc: "writeJournalHdr가 sqlite3_randomness로 뽑는다 — 지난 저널 잔해가 새 레코드로 오인되는 걸 막음 (주석 원문)" },
    { lead: "레코드마다 cksum", desc: "pager_cksum: 페이지 내용 가중합 — 재생 때 원본 무결성 확인 재료" },
    { lead: "매직·nRec은 sync 때 기입", desc: "syncJournal(4385행)이 매직+nRec을 헤더에 씀 — 즉 '매직 있음 = 커밋 진입했다는 흔적'" },
  ], { y: 1.85, rowH: 1.05 });
  card(p, s, { x: MAR, y: 5.05, w: 12.33, h: 1.1, fill: RD.soft, title: "그래서 판별 규칙 (40장 발죽): 저널 존재 + 남이 RESERVED 안 잡음 + 첫 바이트 ≠ 0 → 핫 저널", titleColor: RD.deep, ts: 14 });
  s.addNotes("체크섬 3종(헤더 난수·레코드 cksum·매직) 구분 정리. 크래시 흔적 읽는 법 — 38장 표와 직결.");
}

// ---------- S33 CommitPhaseOne ① 저널 sync
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑦ CommitPhaseOne ① — 저널 sync, 안전점 확보", n: 38, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["OP_AutoCommit / OP_Halt", "sqlite3BtreeCommit", "sqlite3PagerCommitPhaseOne", "syncJournal"],
    cur: 3,
    header: "src/pager.c : sqlite3PagerCommitPhaseOne 6527행 · v3.54.1 (발췌)",
    lines: [
      "/* ① 변경 카운터 갱신 (page 1) */",
      "rc = pager_incr_changecounter(pPager, 0);",
      "",
      "/* ② super-journal 이름 기록 (있으면) */",
      "rc = writeSuperJournal(pPager, zSuper);",
      "",
      "/* ③ 저널 sync — 안전점 확보 */",
      "rc = syncJournal(pPager, 0);",
      "  /* syncJournal 내부(4385행):",
      "     매직 + nRec을 헤더에 기입 → xSync */",
      "",
      "/* ④⑤ DB 페이지 쓰기 → DB sync (다음 2장) */",
      "/* ⑥ 저널 삭제는 PhaseTwo (36장) */",
    ],
    hl: [7, 8],
    note: "저널이 온전히 디스크에 박히는 순간 — 이후 크래시는 '되돌릴 수 있는' 크래시가 된다",
  });
  s.addNotes("sync = write barrier(wal.c 82행 주석 용어). 순서가 안전성을 만든다 — 37장 파이프라인의 3번 칸.");
}

// ---------- S34 CommitPhaseOne ② DB 쓰기
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑧ CommitPhaseOne ② — 더티 페이지 전부 DB로", n: 39, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerCommitPhaseOne", "pager_write_pagelist", "sqlite3OsWrite"],
    cur: 1,
    header: "src/pager.c : 6649-6653행 · v3.54.1 (발췌)",
    lines: [
      "/* 더티 목록을 통째로 꺼낸다 */",
      "pList = sqlite3PcacheDirtyList(pPager->pPCache);",
      "if( bBatch==0 ){",
      "  rc = pager_write_pagelist(pPager, pList);",
      "}",
      "sqlite3PcacheCleanAll(pPager->pPCache);",
      "",
      "/* pager_write_pagelist 내부 (4520행 무렵) */",
      "  i64 offset = (pgno-1)*(i64)pPager->pageSize;",
      "  if( pgno==1 ) pager_write_changecounter(pList);",
      "  rc = sqlite3OsWrite(fd, pData, pageSize, offset);",
      "  /* — 페이지마다 반복, EXCLUSIVE 락 안에서 — */",
      "",
      "/* 파일이 커졌으면 truncate로 크기 맞춤 */",
    ],
    hl: [3, 10],
    note: "19장 ④의 실체 — 캐시의 더티가 파일로 옮겨지고 전부 클린으로 (여기서 아직 sync 아님)",
  });
  s.addNotes("쓰기 자체는 정렬된 더티 목록 순회. 이 단계 크래시 = 부분 쓰기 — 39장 표의 주인공.");
}

// ---------- S35 CommitPhaseOne ③ DB sync
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑨ CommitPhaseOne ③ — DB sync, 그리고 FINISHED", n: 40, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerCommitPhaseOne", "sqlite3PagerSync", "sqlite3OsSync (12주)"],
    cur: 1,
    header: "src/pager.c : 6671-6677행 · v3.54.1 (발췌)",
    lines: [
      "/* Finally, sync the database file. */",
      "if( !noSync ){",
      "  rc = sqlite3PagerSync(pPager, zSuper);",
      "}",
      "IOTRACE((\"DBSYNC %p\\n\", pPager))",
      "",
      "commit_phase_one_exit:",
      "if( rc==SQLITE_OK && !pagerUseWal(pPager) ){",
      "  pPager->eState = PAGER_WRITER_FINISHED;",
      "}",
      "return rc;",
      "",
      "/* 주석 원문: \"db는 완전히 갱신됐지만 저널이 남아",
      "   있다 — 여기서 실패하면 결국 핫 저널로 롤백된다\" */",
    ],
    hl: [2, 8],
    note: "주석 원문이 정의를 준다: 파일은 새 상태여도 저널이 살아 있으면 '아직 커밋 아님'",
  });
  s.addNotes("WRITER_FINISHED 상태의 의미. 커밋의 최종 결정은 저널 삭제(36장) — 이 순서가 39장 표를 만든다.");
}

// ---------- S36 CommitPhaseTwo
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑩ CommitPhaseTwo — 저널 삭제, 트랜잭션 종결", n: 41, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3BtreeCommit", "sqlite3PagerCommitPhaseTwo", "pager_end_transaction"],
    cur: 2,
    header: "src/pager.c : sqlite3PagerCommitPhaseTwo 6764행 · v3.54.1 (발췌)",
    lines: [
      "int sqlite3PagerCommitPhaseTwo(Pager *pPager){",
      "  ...",
      "  /* 최적화: 변경 없는 exclusive+persist는 no-op */",
      "  rc = pager_end_transaction(pPager,",
      "                    pPager->setSuper, 1);",
      "  return pager_error(pPager, rc);",
      "}",
      "",
      "/* pager_end_transaction (6156행 발췌):",
      "   저널 처리 — DELETE: 파일 삭제 /",
      "     TRUNCATE: 0B / PERSIST: 헤더 0 */",
      "   락 해제 → eState = PAGER_READER  */",
    ],
    hl: [4, 9],
    note: "저널이 무효화되는 이 순간이 커밋의 정의 — 돌이킬 수 없는 지점 (irrevocably committed)",
  });
  s.addNotes("주석 원문 'irrevocably committed' — 38장 표 마지막 줄의 근거. journalMode별 저널 처리 3종은 41장.");
}

// ---------- S37 커밋 파이프라인 통합 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T4", title: "커밋 파이프라인 — 예고에서 삭제까지 6단계 (기준 그림)", n: 42, total: T, weekLabel: WK });
  const steps = [
    ["① 예고", "PagerWrite\n선저널", RD.soft, RD.deep, "8장·RESERVED"],
    ["② 캐시 수정", "MakeDirty\n더티 목록", RD.pale, RD.deep, "RESERVED"],
    ["③ 저널 sync", "syncJournal\n매직+nRec", RD.mid, "FFFFFF", "PENDING"],
    ["④ DB 쓰기", "write_pagelist", RD.mid, "FFFFFF", "EXCLUSIVE"],
    ["⑤ DB sync", "PagerSync\n→ FINISHED", RD.main, "FFFFFF", "EXCLUSIVE"],
    ["⑥ 저널 삭제", "PhaseTwo\n→ READER", RD.deep, "FFFFFF", "커밋 확정"],
  ];
  const bw = 1.92, gap2 = 0.11, y0 = 2.15, fh = 1.85;
  steps.forEach((st, i) => {
    const x = MAR + i * (bw + gap2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: y0, w: bw, h: fh, rectRadius: 0.08, fill: { color: st[2] }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.08, y: y0 + 0.12, w: bw - 0.16, h: 0.36, align: "center", fontFace: F, fontSize: 12.5, bold: true, color: st[3], margin: 0 });
    s.addText(st[1], { x: x + 0.08, y: y0 + 0.52, w: bw - 0.16, h: 0.75, align: "center", fontFace: MONO, fontSize: 10, bold: true, color: st[3] === "FFFFFF" ? "FFFFFF" : RD.tx, margin: 0, lineSpacingMultiple: 1.15 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.16, y: y0 + 1.38, w: bw - 0.32, h: 0.32, rectRadius: 0.05, fill: { color: "FFFFFF" } });
    s.addText(st[4], { x: x + 0.16, y: y0 + 1.38, w: bw - 0.32, h: 0.32, align: "center", valign: "middle", fontFace: MONO, fontSize: 8.5, bold: true, color: RD.deep, margin: 0 });
    if (i < 5) arrow(p, s, x + bw + 0.005, y0 + fh / 2, x + bw + gap2 - 0.005, y0 + fh / 2, { width: 2 });
  });
  s.addShape(p.shapes.LINE, { x: MAR + 2 * (bw + gap2), y: 4.25, w: 4 * (bw + gap2) - gap2, h: 0, line: { color: RD.deep, width: 2.5, dashType: "dash", beginArrowType: "triangle" } });
  s.addText("③~⑥ = 커밋 확정 구간 — 이 안의 크래시는 저널이 처리 (38·39장)", { x: 4.6, y: 4.4, w: 8.2, h: 0.32, fontFace: F, fontSize: 12, bold: true, color: RD.deep, margin: 0 });
  rows3(p, s, [
    { lead: "fsync는 딱 2번 (synchronous=FULL)", desc: "③ 저널 sync + ⑤ DB sync — 42장 PRAGMA가 이 2개를 줄인다" },
  ], { y: 5.0, rowH: 0.8 });
  s.addNotes("기준 그림 6호 — 이 주의 대표 자산. 락 단계를 아래 칩에 병기: RESERVED→PENDING→EXCLUSIVE 흐름 주목.");
}

// ---------- S38 크래시 시점 × 결과 표 ① (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T2", title: "크래시 시점 × 결과 ① — 저널 단계 (기준 표)", n: 43, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["크래시 시점", "저널 모습 (실측 근거)", "DB 파일", "재오픈 결과"],
    colW: [2.9, 3.7, 2.3, 3.43],
    rows: [
      ["첫 수정 직전", "없음", "원본", "그냥 열림 — 트랜잭션 흔적 0"],
      ["캐시 수정 중 (sync 전)", "4,616B, 첫 바이트 0 (매직 미기입)", "원본 그대로", "not-hot — 재생 없이 정리 (실측: 57-58장)"],
      ["저널 sync 직후", "매직 d9d5.. + nRec 기입", "원본 그대로", "핫 저널 재생 — 원본을 다시 써서 무해"],
    ],
    fs: 12, rowH: 0.72,
  });
  band(p, s, "셋 다 결과는 '커밋 전 상태' — 중간 지대가 없다는 것이 원자성 (A)", { y: 5.0 });
  card(p, s, { x: MAR, y: 5.6, w: 12.33, h: 0.95, fill: C.tint2, title: "실측 힌트: 첫 CREATE TABLE 트랜잭션의 저널은 512B(헤더만) — 원본 없는 새 페이지라 기록할 게 없다 (30장 NEED_SYNC)", ts: 13 });
  s.addNotes("기준 표 1/2 — 시연(56~63장) 전 예고용. 2행이 시연 ②에서 실제로 보는 장면.");
}

// ---------- S39 크래시 시점 × 결과 표 ② (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T2", title: "크래시 시점 × 결과 ② — DB 쓰기 단계 (기준 표)", n: 44, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["크래시 시점", "DB 파일", "저널", "재오픈 결과"],
    colW: [3.1, 3.2, 2.2, 3.83],
    rows: [
      ["DB 쓰기 중 (④)", "일부 페이지만 새 것 — 부분 쓰기", "핫", "재생: 전부 원본 복원 (A 승리)"],
      ["DB 쓰기 완료, sync 전 (④와 ⑤ 사이)", "페이지는 새 것, 디스크엔 아직", "핫", "재생: 원복 — '거의 다 했는데'도 못 참는다"],
      ["DB sync 후, 저널 삭제 전 (⑤와 ⑥ 사이)", "새 상태", "아직 핫", "재생: 원복 — 커밋은 ⑥에서만 성립 (35장 주석)"],
      ["저널 삭제 후 (⑥)", "새 상태", "없음", "커밋 확정 — 돌이킬 수 없음"],
    ],
    fs: 12, rowH: 0.68, hlRow: 3,
  });
  band(p, s, "3행이 오늘의 가장 아름다운 줄 — sync까지 끝났어도 저널이 살면 롤백: 커밋 = 저널 삭제 순간", { y: 5.35 });
  s.addNotes("기준 표 2/2. 'DB sync가 커밋 아님'이 학생이 가장 놀라는 지점 — 35장 주석 원문과 대조.");
}

// ---------- S40 핫 저널 판별과 pager_playback
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T5", title: "⑪ 핫 저널 판별과 pager_playback — 롤백의 실체", n: 45, total: T, weekLabel: WK });
  t5(p, s, {
    stack: ["sqlite3PagerSharedLock (재오픈)", "hasHotJournal", "pager_playback"],
    cur: 1,
    header: "src/pager.c : hasHotJournal 5196행 · v3.54.1 (발췌)",
    lines: [
      "/* 저널 파일이 존재하는가 */",
      "rc = sqlite3OsAccess(pVfs, zJournal,",
      "           SQLITE_ACCESS_EXISTS, &exists);",
      "/* 남이 RESERVED를 안 잡고 있는가 */",
      "rc = sqlite3OsCheckReservedLock(fd, &locked);",
      "if( rc==SQLITE_OK && !locked ){",
      "  ...",
      "  /* 첫 1바이트를 읽는다 */",
      "  rc = sqlite3OsRead(jfd, (void*)&first, 1, 0);",
      "  *pExists = (first!=0);  /* ≠0 이면 핫 */",
      "}",
      "/* 핫이면: SharedLock 안에서",
      "   pagerLockDb(EXCLUSIVE) → pager_playback */",
    ],
    hl: [8, 9],
    note: "핫 = 존재 + 주인 없음 + 매직 흔적 — 세 조건의 교집합, 그리고 재생은 EXCLUSIVE에서",
  });
  s.addNotes("pager_playback(2872행)은 readJournalHdr 루프로 레코드마다 원본을 DB에 되돌려 씀. 시연 ②에서 이 경로 간접 확인.");
}

// ---------- S41 journal_mode 변형 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T2", title: "journal_mode 변형 — 삭제 대신 무엇을 하느냐의 문제 (➕)", n: 46, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["모드", "⑥ 단계의 처리", "특징"],
    colW: [2.4, 4.7, 5.23],
    rows: [
      ["DELETE (기본)", "저널 파일 삭제", "가장 단순 — 디렉터리 sync 비용(extraSync)"],
      ["TRUNCATE", "0바이트로 자름", "파일 생성/삭제 비용 회피 (실측 전환 OK)"],
      ["PERSIST", "헤더만 0으로 덮음", "파일 남김 — 일부 플래시에서 유리"],
      ["MEMORY", "저널을 메모리에", "속도↑, 크래시 안전↓ — :memory:가 아니어도 가능"],
      ["OFF", "저널 없음", "롤백 불가 — 크래시 시 DB 손상 감수"],
      ["WAL", "별도 파일에 append", "44장부터 — 파이프라인 자체가 달라진다"],
    ],
    fs: 12, rowH: 0.55, hlRow: 5,
  });
  s.addNotes("➕. 실측: 파일 db에서 DELETE/PERSIST/TRUNCATE 전환 확인. 36장 pager_end_transaction의 3갈래 실물.");
}

// ---------- S42 PRAGMA synchronous ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T2", title: "PRAGMA synchronous — fsync 횟수와 내구성의 거래 (➕)", n: 47, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["값", "이름", "③ 저널 sync", "⑤ DB sync", "커밋 1회 fsync"],
    colW: [1.3, 2.2, 3.0, 3.0, 2.83],
    rows: [
      ["0", "OFF", "생략", "생략", "0회 — 빠르지만 크래시=부패 가능"],
      ["1", "NORMAL", "함", "생략", "1회 — 저널 모드에서 드묾"],
      ["2", "FULL (기본 실측)", "함", "함", "2회 — 표준 안전"],
      ["3", "EXTRA", "함", "함+α", "3회 — extraSync(디렉터리까지)"],
    ],
    fs: 12, rowH: 0.55, hlRow: 2,
  });
  band(p, s, "37장 파이프라인의 ③·⑤ 두 칸이 이 표의 재료 — syncFlags 0x02/0x03 (pager.c 604행 주석 실측)", { y: 5.0 });
  card(p, s, { x: MAR, y: 5.6, w: 12.33, h: 0.95, fill: C.tint2, title: "WAL에서 NORMAL이 흔한 이유: 커밋 sync가 필요 없는 구조(44장~) — fsync 1회로 내구성 성립", ts: 13.5 });
  s.addNotes("➕. 실측 기본값 2(FULL). 거래의 축: 속도 ↔ 직전 커밋의 생존 보장.");
}

// ---------- S43 슈퍼 저널 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "쓰기와 커밋 · 저널", type: "T2", title: "슈퍼 저널 — 여러 DB 파일의 동시 커밋 (이름만) (➕)", n: 48, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "문제: ATTACH로 3개 파일 수정", desc: "파일마다 저널이 따로 — 한 파일만 커밋되면 어택 원자성 깨짐" },
    { lead: "해결: 슈퍼 저널 하나", desc: "writeSuperJournal(6607행 발죽에서 만난 그 함수) — 각 저널 헤더 뒤에 슈퍼 저널 '이름'을 기록" },
    { lead: "판정", desc: "pager_playback: 슈퍼 저널 파일이 살아 있으면 부저널은 핫 — 전부 롤백, 아니면 커밋 완료로 간주" },
  ], { y: 1.85, rowH: 1.05 });
  card(p, s, { x: MAR, y: 5.1, w: 12.33, h: 1.0, fill: C.tint2, title: "이름만 규칙 — 단일 파일 세계(오늘 시연)엔 등장하지 않는다 · 14주 커밋 읽기에서 실제 사례 예고", ts: 13.5 });
  s.addNotes("➕ 이름만. 다중 DB 트랜잭션 원자성. pager_playback의 readSuperJournal·res 체크(2898행)가 판정부.");
}

// ---------- D5 섹션: WAL — 미래를 옆에 적기 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 5, of: 6, title: "WAL — 미래를 옆에 적기", bridge: "저널의 논리를 봤다", q: "읽는 사람을 막지 않고 쓰는 법은?", n: 49, total: T, weekLabel: WK });
}

// ---------- S44 WAL의 발상
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T2", title: "WAL의 발상 — \"새 내용을 옆에 적는다\"", n: 50, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 6.0, h: 3.3, fill: RD.soft, title: "저널(rollback) 방식", titleColor: RD.deep, ts: 18, tY: 2.05 });
  s.addText("DB 파일에 먼저 쓰고\n실패 시 되돌린다", { x: MAR + 0.3, y: 2.7, w: 5.4, h: 0.75, fontFace: F, fontSize: 15.5, bold: true, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("· 쓰기 = EXCLUSIVE 독점\n· 커밋마다 DB sync\n· 읽기와 쓰기가 번갈아 차지", { x: MAR + 0.3, y: 3.6, w: 5.4, h: 1.3, fontFace: F, fontSize: 13, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  card(p, s, { x: 6.8, y: 1.8, w: 6.03, h: 3.3, fill: "E8F3EC", title: "WAL 방식", titleColor: GRN, ts: 18, tY: 2.05 });
  s.addText("새 내용을 -wal에 쌓고\n나중에 DB로 옮긴다", { x: 7.1, y: 2.7, w: 5.45, h: 0.75, fontFace: F, fontSize: 15.5, bold: true, color: C.text, margin: 0, lineSpacingMultiple: 1.15 });
  s.addText("· 쓰기는 append라 독점이 줄어듦\n· 커밋 = 커밋 프레임 1개 기록\n· 읽기는 옛 스냅샷을 보면 된다", { x: 7.1, y: 3.6, w: 5.45, h: 1.3, fontFace: F, fontSize: 13, color: C.muted, margin: 0, lineSpacingMultiple: 1.25 });
  band(p, s, "wal.c 22행 주석 원문: \"모든 변경은 WAL에 프레임을 쓰는 것으로 기록된다\" — 순서를 뒤집은 것이 전부", { y: 5.55 });
  s.addNotes("전환점 슬라이드. 여기부터 녹색(WAL)과 적색(저널) 대비. 발상의 역전: DB가 원본→WAL이 원본.");
}

// ---------- S45 -wal 파일 구조 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T4", title: "-wal 파일 구조 — 헤더 32B + 프레임들 (기준 그림)", n: 51, total: T, weekLabel: WK });
  s.addShape(p.shapes.RECTANGLE, { x: 0.7, y: 1.95, w: 2.7, h: 1.6, fill: { color: GRN }, shadow: shadow() });
  s.addText("WAL 헤더 32B\n(8 × 4B big-endian)", { x: 0.7, y: 1.95, w: 2.7, h: 1.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: C.white, margin: 0 });
  const frames = [["프레임 헤더\n24B", 1.3, "1F7A3D"], ["페이지 데이터\n4,096B", 2.7, "4FA97A"], ["프레임 헤더\n24B", 1.3, "1F7A3D"], ["페이지 데이터\n4,096B", 2.7, "4FA97A"]];
  let fx = 3.5;
  frames.forEach((f2) => {
    s.addShape(p.shapes.RECTANGLE, { x: fx, y: 1.95, w: f2[1], h: 1.6, fill: { color: f2[2] }, line: { color: "FFFFFF", width: 1.5 } });
    s.addText(f2[0], { x: fx + 0.05, y: 1.95, w: f2[1] - 0.1, h: 1.6, align: "center", valign: "middle", fontFace: MONO, fontSize: 9.5, bold: true, color: f2[2] === "4FA97A" ? "0E3D22" : "FFFFFF", margin: 0 });
    fx += f2[1];
  });
  s.addText("…", { x: 11.6, y: 2.55, w: 0.4, h: 0.4, fontFace: MONO, fontSize: 16, bold: true, color: C.muted, margin: 0 });
  const hfields = [["0", "매직 0x377f0682"], ["4", "버전 3007000"], ["8", "페이지 크기"], ["12", "체크포인트 번호"], ["16", "salt-1"], ["20", "salt-2"], ["24", "cksum-1"], ["28", "cksum-2"]];
  hfields.forEach((f2, i) => {
    const x = 0.7 + i * 1.55;
    gbox(s, { x, y: 4.0, w: 0.75, h: 0.5, txt: f2[0], fill: "E8F3EC", fs: 10, tc: GRN });
    s.addText(f2[1], { x, y: 4.52, w: 1.5, h: 0.3, fontFace: MONO, fontSize: 8, bold: true, color: C.muted, margin: 0 });
  });
  s.addText("WAL 헤더 32B 필드 (wal.c 33-46행 주석 실측) · WAL_FRAME_HDRSIZE=24 (477행)", { x: 0.7, y: 3.72, w: 12.0, h: 0.28, fontFace: F, fontSize: 11.5, bold: true, color: C.accentText, margin: 0 });
  band(p, s, "실측 대조: 커밋 1회 -wal = 32 + 24 + 4,096 = 4,152B (프레임 1개) — 62장 시연에서 그대로 관찰", { y: 5.25 });
  s.addNotes("기준 그림 7호. salt는 체크포인트마다 갱신 — 옛 프레임 무효화 장치(53장 복구와 연결).");
}

// ---------- S46 프레임 헤더 필드 표
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T2", title: "프레임 헤더 24B — 6개의 4B 정수 (wal.c 53-58행 주석 실측)", n: 52, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["오프셋", "필드", "역할"],
    colW: [1.7, 2.6, 8.03],
    rows: [
      ["0", "페이지 번호", "이 프레임이 담은 페이지 — wal-index 해시의 키"],
      ["4", "커밋 크기", "커밋 프레임이면 커밋 후 DB 페이지 수, 아니면 0 — '커밋 마커'"],
      ["8 / 12", "salt-1 / salt-2", "WAL 헤더에서 복사 — 일치해야 유효 프레임"],
      ["16 / 20", "cksum-1 / cksum-2", "헤더+직전 프레임까지 이어지는 누적 체크섬"],
    ],
    fs: 12.5, rowH: 0.62, hlRow: 1,
  });
  band(p, s, "2행이 핵심: '커밋 크기' 필드가 곧 커밋 마커 — 뒤에 커밋 프레임이 붙지 않은 프레임은 못 본다 (읽기 규칙)", { y: 5.15 });
  s.addNotes("유효 프레임 2조건(salt 일치 + 체크섬 연속)은 wal.c 51-58행 주석. 커밋 마커 개념은 50장 스냅샷의 재료.");
}

// ---------- S47 wal-index(-shm) 그림 (기준 그림)
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T4", title: "wal-index(-shm) — \"이 페이지의 최신 프레임은 어디\" (기준 그림)", n: 53, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 1.95, w: 3.1, h: 2.3, txt: "WalIndexHdr ×2\n(48B 사본 2개)\nmxFrame·nPage·salt…", fill: "1F7A3D", mono: true, fs: 10.5 });
  gbox(s, { x: 3.95, y: 1.95, w: 3.1, h: 2.3, txt: "WalCkptInfo\nnBackfill(96)\nread marks(100)\n락 8B(120)", fill: "4FA97A", mono: true, fs: 10.5, tc: "0E3D22" });
  gbox(s, { x: 7.2, y: 1.95, w: 2.6, h: 2.3, txt: "해시 블록 1\n(프레임 1~4096)", fill: "E8F3EC", mono: true, fs: 10.5, tc: GRN });
  gbox(s, { x: 9.95, y: 1.95, w: 2.6, h: 2.3, txt: "해시 블록 2\n(4097~8192) …", fill: "E8F3EC", mono: true, fs: 10.5, tc: GRN, dash: true });
  const facts = [
    ["헤더 사본 2개", "손상 대비 이중화 — mismatch면 재구성(53장)"],
    ["mxFrame (오프셋 16)", "유효 마지막 프레임 — 스냅샷 경계(50장)"],
    ["nBackfill", "체크포인트가 DB로 옮긴 프레임 수(52장)"],
    ["해시 1블록 = 프레임 4096개", "HASHTABLE_NPAGE=4096 · 절반 이하만 채움"],
  ];
  facts.forEach((f2, i) => {
    const x = MAR + (i % 2) * 6.3, y = 4.5 + Math.floor(i / 2) * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 6.03, h: 0.66, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
    s.addText(f2[0], { x: x + 0.18, y, w: 2.6, h: 0.66, valign: "middle", fontFace: MONO, fontSize: 10.5, bold: true, color: GRN, margin: 0 });
    s.addText(f2[1], { x: x + 2.85, y, w: 3.1, h: 0.66, valign: "middle", fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  band(p, s, "레이아웃 전부 wal.c 405-440행 주석 도면 실측 — 실측 크기 32,768B(60장 시연)", { y: 6.2 });
  s.addNotes("기준 그림 8호. -shm은 '인덱스(캐시)'일 뿐 원천이 아니다 — 53장 복구의 떡밥.");
}

// ---------- S48 프레임 조회 그림
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T4", title: "프레임 조회 — 페이지 번호 P의 최신 프레임 찾기", n: 54, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 2.1, w: 2.4, h: 0.85, txt: "읽고 싶은 페이지 P", fill: C.tint, fs: 12 });
  arrow(p, s, 3.15, 2.52, 3.95, 2.52, { width: 2.25 });
  glab(s, { x: 3.1, y: 2.12, w: 1.0, txt: "해시" });
  gbox(s, { x: 4.0, y: 2.1, w: 3.3, h: 0.85, txt: "iKey = (P*383) % 8192", fill: "E8F3EC", fs: 12, tc: GRN });
  arrow(p, s, 7.35, 2.52, 8.15, 2.52, { width: 2.25 });
  gbox(s, { x: 8.2, y: 2.1, w: 4.4, h: 0.85, txt: "슬롯 스캔 → iFrame (≤ mxFrame)", fill: "E8F3EC", fs: 11.5, tc: GRN });
  arrow(p, s, 10.4, 2.98, 10.4, 3.45, { width: 2.25 });
  gbox(s, { x: 6.2, y: 3.5, w: 6.4, h: 1.05, txt: "오프셋 = 32 + (iFrame-1) × (24+4,096)\nwalFrameOffset (wal.c:499)", fill: "1F7A3D", fs: 11.5 });
  rows3(p, s, [
    { lead: "뒤에서 앞으로", desc: "최신 블록(walFramePage(mxFrame))부터 역방향 — 최신 프레임이 먼저 걸리도록" },
    { lead: "반락 해시", desc: "슬롯 8,192개 = 프레임 4,096개의 2배 — 절반 이하만 차서 빈 칸=탐색 종료 (주석 원문: 기대 충돌 1회)" },
  ], { y: 4.8, rowH: 0.78 });
  s.addNotes("기준 그림 9호. (P*383)%HASHTABLE_NSLOT·역방향 스캔은 wal.c 194-230행 주석 실측 — 다음 장 코드와 대응.");
}

// ---------- S49 sqlite3WalFindFrame 발죽
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T3", title: "sqlite3WalFindFrame — 해시 조회의 실제 코드", n: 55, total: T, weekLabel: WK });
  codePanel(p, s, {
    x: MAR, y: 1.7, w: 7.9, h: 3.6, size: 12,
    header: "src/wal.c : walFindFrame 3607행 (래퍼 sqlite3WalFindFrame 3722행) · v3.54.1",
    size: 12,
    lines: [
      "static int walFindFrame(Wal *pWal, Pgno pgno,",
      "                        u32 *piRead){",
      "  u32 iLast = pWal->hdr.mxFrame; /* 이 읽기의 경계 */",
      "  if( iLast==0 || (pWal->readLock==0 ...) ){",
      "    *piRead = 0;  /* WAL 비었음 — DB에서 읽기 */",
      "    return SQLITE_OK;",
      "  }",
      "  /* 해시 블록 역방향 스캔 (최신 것부터) */",
      "  for(iHash=walFramePage(iLast); iHash>=iMinHash;",
      "      iHash--){",
      "    /* 조건 2개 (주석 원문):",
      "       (aPgno[iFrame]==pgno) — 충돌 제거",
      "       (iFrame<=iLast) — 스냅샷 뒤 차단 */",
      "  }",
    ],
    hl: [2, 11, 12],
  });
  card(p, s, { x: 8.65, y: 1.7, w: 4.18, h: 1.7, fill: "E8F3EC", title: "왜 ≤ iLast인가", titleColor: GRN, body: "읽기 시작 뒤 append된\n프레임은 안 보이게 — \n이것이 스냅샷(50장)", tY: 1.9, ts: 14 });
  card(p, s, { x: 8.65, y: 3.55, w: 4.18, h: 1.7, fill: C.tint2, title: "호출자", body: "readDbPage(24장)가 WAL\n모드일 때 맨 먼저 호출 — \n읽기 경로의 갈림점", tY: 3.75, ts: 14 });
  band(p, s, "48장 그림의 코드 원문 — 조건 2개가 그림의 '스캔'과 '경계' 칸", { y: 5.55 });
  s.addNotes("SEH_TRY 래퍼는 shm 접근 보호(이름만). 주석의 두 조건이 스냅샷 격리의 전부 — 다음 장 주제.");
}

// ---------- S50 읽기 트랜잭션 = 스냅샷
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T2", title: "읽기 트랜잭션 = 스냅샷 — mxFrame을 잡는 방식", n: 56, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.66, h: 1.85, size: 12,
    header: "src/wal.c : 110-113행 주석 · v3.54.1 (원문 번역 발췌)",
    lines: [
      "/* 읽기 시작 시 reader는 '마지막 유효 프레임'의 번호를 기록한다.",
      "** 이후 이 reader는 그때 기록한 mxFrame 값을 계속 쓴다.",
      "** 새 트랜잭션이 WAL에 append되어도, 원래 mxFrame만 보면",
      "** 시점 하나의 일관된 스냅샷을 보게 된다. */",
    ],
    hl: [2, 3],
  });
  rows3(p, s, [
    { lead: "기록 장소: aReadMark[5]", desc: "WAL_NREADER=5 (wal.c:299) — 읽기 5개가 저마다 다른 시점을 붙들 수 있다" },
    { lead: "writer와 충돌 없음", desc: "writer는 append만 한다 — reader가 붙든 구간을 건드리지 않는다 (51장)" },
    { lead: "격리 수준의 실체", desc: "\"repeatable read\"가 락이 아니라 '번호 붙들기'로 성립 — 저널 모드에 없던 풍경" },
  ], { y: 3.85, rowH: 0.9 });
  s.addNotes("주석 원문 실측(의역 표기). aReadMark 값=READMARK_NOT_USED(0xffffffff)면 빈 칸. 70장 투표 단골 논점.");
}

// ---------- S51 읽기·쓰기 동시 그림 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T4", title: "WAL에서 reader와 writer의 공존 (➕)", n: 57, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 1.95, w: 2.5, h: 1.5, txt: "reader A\nmxFrame=10\n스냅샷 고정", fill: "E8F3EC", mono: true, fs: 10.5, tc: GRN });
  gbox(s, { x: 0.7, y: 3.85, w: 2.5, h: 1.5, txt: "writer B\n프레임 append 중\n(11, 12, 13 …)", fill: GRN, mono: true, fs: 10.5 });
  s.addShape(p.shapes.RECTANGLE, { x: 3.7, y: 1.95, w: 8.9, h: 3.4, fill: { color: C.tint2 }, line: { color: C.line, width: 1 } });
  const fr = [["1", false], ["2", false], ["…", false], ["10", false], ["11", true], ["12", true], ["13", true]];
  fr.forEach((f2, i) => {
    const x = 3.95 + i * 1.24;
    s.addShape(p.shapes.RECTANGLE, { x, y: 3.0, w: 1.1, h: 1.25, fill: { color: f2[1] ? GRN : "4FA97A" } });
    s.addText("f\n" + f2[0], { x, y: 3.0, w: 1.1, h: 1.25, align: "center", valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: f2[1] ? "FFFFFF" : "0E3D22", margin: 0 });
  });
  s.addText("reader A의 세계 — 여기까지만 (≤10)", { x: 3.95, y: 2.15, w: 5.5, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: GRN, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 3.95, y: 2.5, w: 8.45, h: 0, line: { color: GRN, width: 2, dashType: "dash" } });
  s.addText("writer B가 붙이는 중 — 아무도 막지 않는다", { x: 3.95, y: 4.5, w: 8.4, h: 0.3, fontFace: F, fontSize: 11.5, bold: true, color: C.muted, margin: 0 });
  band(p, s, "저널 모드라면 B는 EXCLUSIVE 동안 A를 내보냈다(12장 t4) — WAL은 append라 경계선만 있을 뿐", { y: 5.75 });
  s.addNotes("➕ 기준 그림. 12장 타임라인과 나란히 비교 권장. 단, 체크포인트 순간엔 짧은 독점이 있음(52장).");
}

// ---------- S52 체크포인트 그림 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T4", title: "체크포인트 — wal에서 db로 이전 (이름만) (➕)", n: 58, total: T, weekLabel: WK });
  gbox(s, { x: 0.8, y: 2.1, w: 3.4, h: 1.3, txt: "-wal (프레임 1..mxFrame)", fill: GRN, fs: 12 });
  arrow(p, s, 4.3, 2.75, 5.4, 2.75, { width: 3 });
  glab(s, { x: 4.1, y: 2.32, w: 1.6, txt: "nBackfill++" });
  gbox(s, { x: 5.45, y: 2.1, w: 3.4, h: 1.3, txt: "demo.db 페이지에 덮어쓰기", fill: RD.main, fs: 12 });
  arrow(p, s, 8.95, 2.75, 10.0, 2.75, { width: 3, color: C.muted });
  gbox(s, { x: 10.05, y: 2.1, w: 2.75, h: 1.3, txt: "db sync\n→ salt 갱신", fill: C.tint2, fs: 11.5, tc: C.primDeep });
  const modes = [["PASSIVE", "기본 — reader 신경 안 씀, 가능한 만큼만"], ["FULL", "reader 전부 mxFrame 이상일 때까지 대기 후 완주"], ["RESTART", "FULL + 다음 reader도 처음부터 새 WAL"], ["TRUNCATE", "완주 후 -wal을 0B로"]];
  modes.forEach((m, i) => {
    const x = MAR + (i % 2) * 6.3, y = 4.0 + Math.floor(i / 2) * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y, w: 6.03, h: 0.66, rectRadius: 0.05, fill: { color: "E8F3EC" }, line: { color: C.line, width: 1 } });
    s.addText(m[0], { x: x + 0.18, y, w: 1.7, h: 0.66, valign: "middle", fontFace: MONO, fontSize: 11, bold: true, color: GRN, margin: 0 });
    s.addText(m[1], { x: x + 1.95, y, w: 4.0, h: 0.66, valign: "middle", fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  });
  band(p, s, "자동 체크포인트: WAL이 1,000페이지 넘으면 다음 커밋에 passive 수행 — 실측: 마지막 연결 종료 시 실행돼 -wal/-shm 소멸(62장)", { y: 5.75 });
  s.addNotes("➕ 이름만(모드 4종). 96행 nBackfill/128행 nBackfillAttempted(47장 지도). 종료 시 체크포인트는 실측 확인됨.");
}

// ---------- S53 wal-index 복구 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T2", title: "wal-index 복구 — -shm이 사라져도 안전한 이유 (➕)", n: 59, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "-shm은 캐시일 뿐", desc: "진실은 전부 -wal 안에 있다 — 헤더 salt + 프레임별 체크섬이 곧 '목차'" },
    { lead: "복구 = -wal 재주사", desc: "walIndexRecover — 프레임 1부터 체크섬을 이어 검증하며 해시 테이블 재구축 (시간은 WAL 크기에 비례)" },
    { lead: "언제 일어나나", desc: "-shm 첫 접근에서 헤더 2사본 불일치/빈 파일일 때 — kill -9 후 재오픈이 정확히 이 경로(61장 시연)" },
  ], { y: 1.85, rowH: 1.05 });
  card(p, s, { x: MAR, y: 5.1, w: 12.33, h: 1.05, fill: "E8F3EC", title: "그래서 WAL은 '로그가 원본' — 인덱스야 다시 그리면 그만이다 (헤더 2중화는 복구 트리거)", titleColor: GRN, ts: 14 });
  s.addNotes("➕. WAL 철학 정리: 원본/파생의 구분. 45장 salt 갱신이 옛 프레임 재혼합을 막는 장치.");
}

// ---------- S54 저널 vs WAL 비교 표 (기준 표)
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T2", title: "저널 vs WAL — 오늘의 전체를 한 표로 (기준 표)", n: 60, total: T, weekLabel: WK });
  tbl(p, s, {
    head: ["항목", "rollback 저널", "WAL"],
    colW: [2.9, 4.7, 4.73],
    rows: [
      ["쓰기 위치", "DB 파일 직접 (EXCLUSIVE)", "-wal에 append"],
      ["추가 파일", "db-journal 1개 (커밋 후 소멸)", "db-wal + db-shm 2개 (잔존)"],
      ["커밋 비용 (FULL)", "저널 sync + DB sync = 2 fsync", "프레임 append + 1 fsync"],
      ["읽기·쓰기 동시", "불가 — EXCLUSIVE 배타", "가능 — 스냅샷(50장)"],
      ["크래시 복구", "핫 저널 재생 (되돌리기)", "유효 프레임까지만 (잘라내기)"],
      ["좋은 쪽", "단순 · 읽기 위주 · 네트워크 FS", "동시 쓰기·읽기 · 대량 커밋"],
    ],
    fs: 12, rowH: 0.48, hlRow: 3, y: 1.7,
  });
  band(p, s, "실험(55~62장)에서 이 표의 2·3·4행을 전부 눈으로 확인한다 — 다음 장부터 전환", { y: 5.85 });
  s.addNotes("기준 표 3/3. 12주 lockingv3에서도 재사용. 네트워크 파일시스템에서 WAL 비권장은 파일 락 신뢰성 문제(12주).");
}

// ---------- S55 journal_mode 전환
{
  const s = p.addSlide();
  frame(p, s, { block: "WAL · wal.c", type: "T2", title: "journal_mode 전환 — 한 줄로 세계가 바뀐다", n: 61, total: T, weekLabel: WK });
  codePanel(p, s, {
    y: 1.7, h: 1.75, size: 13,
    header: "실측 셸 (upstream/build/sqlite3 · v3.54.1)",
    lines: [
      "$ sqlite3 demo.db \"PRAGMA journal_mode=WAL;\"",
      "wal                                    ← 모드 문자열 반환",
      "$ sqlite3 demo.db \"PRAGMA journal_mode;\"",
      "wal",
      "$ sqlite3 demo.db \"PRAGMA journal_mode=DELETE;\"",
      "delete                                 ← 되돌리기도 한 줄",
    ],
    hl: [0, 1],
    note: "첫 WAL 진입 시 -wal/-shm 생성, 마지막 연결 종료 시 체크포인트 후 정리 (실측 — 59~62장)",
  });
  rows3(p, s, [
    { lead: "전환 조건", desc: "트랜잭션 밖에서, 다른 연결이 없을 때 — 실패 시 원래 모드 문자열이 그대로 돌아온다" },
    { lead: "지속성", desc: "WAL은 DB 헤더 18·19번 바이트(읽기·쓰기 버전=2)에 기록 — 재오픈해도 유지" },
  ], { y: 4.35, rowH: 0.9 });
  s.addNotes("10주 파일 헤더 필드 18/19(값 2=WAL) 회상. 반환 문자열로 성공 여부를 확인하는 습관 — 시연에서 활용.");
}

// ---------- D6 섹션: 실증 — 크래시와 롤백 (서사 자동 삽입)
{
  const s = p.addSlide();
  section(p, s, { idx: 6, of: 6, title: "실증 — 크래시와 롤백", bridge: "두 방어법을 다 익혔다", q: "kill -9 후에도 DB가 사는 걸 보자", n: 62, total: T, weekLabel: WK });
}

// ---------- S56 시연 안내
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 안내 — 두 터미널, 그리고 kill -9", n: 63, total: T, weekLabel: WK });
  gbox(s, { x: 0.7, y: 1.8, w: 5.9, h: 2.6, txt: "터미널 1 — 클라이언트\n\nsqlite3 demo.db\nBEGIN; INSERT …;\n(연결을 열어 둔 채 대기)", fill: C.codeBg, mono: true, fs: 12, tc: C.codeHl });
  gbox(s, { x: 6.95, y: 1.8, w: 5.9, h: 2.6, txt: "터미널 2 — 관찰자\n\nls -la demo.db*\nkill -9 <pid>\nsqlite3 demo.db \"SELECT…\"", fill: C.tint, mono: true, fs: 12, tc: C.primDeep });
  arrow(p, s, 6.6, 3.1, 6.95, 3.1, { width: 2 });
  rows3(p, s, [
    { lead: "순서가 곧 극본", desc: "예고(38·39장 표) → 시연 → 회수(63장) — 결과를 먼저 적고 확인한다" },
    { lead: "week11.sh에 전 과정", desc: "fifo로 연결을 붙들고 ls·kill을 찍는 스크립트 — 69장 배포, 68장 과제" },
  ], { y: 4.7, rowH: 0.85 });
  s.addNotes("큐시트 원칙(계획서): 두 터미널 나란히. kill 대상 pid는 스크립트가 \$!로 캡처. 실측값은 다음 슬라이드부터 빨간 배지.");
}

// ---------- S57 시연 ① -journal 확인
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 ① — 쓰기 트랜잭션 중 ls: -journal 등장", n: 64, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.0, size: 11.5,
    lines: [
      "$ sqlite3 demo.db              # 터미널 1 (fifo로 홀딩)",
      "sqlite> BEGIN;",
      "sqlite> INSERT INTO t VALUES(4),(5);",
      "$ ls -l demo.db*               # 터미널 2",
      "  8192  demo.db        ← DB는 무변화 (RESERVED의 비밀, 8장)",
      "  4616  demo.db-journal ← 512(헤더) + 4,104(원본 1페이지)",
    ],
  });
  rows3(p, s, [
    { lead: "4,616B의 해부", desc: "31장 그림의 숫자 그대로 — 헤더(섹터 512B) + 레코드(pgno 4B + 페이지 4,096B + cksum 4B)" },
    { lead: "DB는 아직 0바이트 변화", desc: "수정은 캐시의 더티 페이지에만 — 디스크 쓰기는 커밋(④)부터" },
  ], { y: 3.95, rowH: 0.85 });
  band(p, s, "실측(v3.54.1, 4,096B 페이지): 여기서 kill -9 하면? — 다음 장", { y: 5.85 });
  s.addNotes("실측값 슬라이드. 빈 db 첫 트랜잭션은 저널이 512B뿐(새 페이지라 기록 없음, 30장) — 씨드된 db 사용이 포인트.");
}

// ---------- S58 시연 ② kill -9 → 롤백
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 ② — kill -9 후 재오픈: 미커밋은 없었다", n: 65, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.15, size: 11.5,
    lines: [
      "$ kill -9 465976               # 터미널 1 프로세스",
      "$ ls -l demo.db-journal",
      "  4616  demo.db-journal        ← 잔존 (크래시 흔적)",
      "$ sqlite3 demo.db \"SELECT count(*) FROM t;\"",
      "  3                            ← (4),(5) 소멸 — 원자성 확인",
      "$ # 다음 쓰기 커밋에서 저널은 삭제됨 (실측)",
    ],
  });
  rows3(p, s, [
    { lead: "왜 재생 장면이 안 보이나", desc: "커밋 전 크래시라 DB가 오염된 적 없음 + 저널 매직 0 = not-hot(38장 2행) — 결과는 '커밋 전'으로 동일" },
    { lead: "저널이 진짜 필요한 순간", desc: "④ DB 쓰기 도중 크래시 — 부분 쓰기를 원본으로 되돌리는 재생(40장)이 출동" },
  ], { y: 4.1, rowH: 0.88 });
  band(p, s, "\"중간 지대 없음\"을 파일 크기와 행 수로 확인 — 38장 표 2행의 실물", { y: 6.1 });
  s.addNotes("실측: 재오픈 SELECT=3, 저널은 다음 BEGIN..COMMIT(59장 전 단계)에서 소멸 관찰. 진짜 핫 재생은 39장 1행 시점 크래시에 발생.");
}

// ---------- S59 시연 ③ WAL 전환
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 ③ — PRAGMA journal_mode=WAL 전환", n: 66, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 1.5, size: 12,
    lines: [
      "$ sqlite3 demo.db \"PRAGMA journal_mode=WAL;\"",
      "wal",
      "$ ls -l demo.db*               # 연결 닫힌 직후",
      "  8192  demo.db                ← -wal/-shm 아직 없음 (빈 WAL은 정리됨)",
    ],
  });
  rows3(p, s, [
    { lead: "전환의 실체", desc: "DB 헤더 18·19바이트를 2로 — 다음 열림부터 pagerUseWal(pPager) 참이 된다 (24장 분기)" },
    { lead: "빈 WAL은 정리된다", desc: "마지막 연결 종료 시 체크포인트 + 파일 제거 — 파일이 보이려면 연결이 살아 있어야 한다 (60장)" },
  ], { y: 3.55, rowH: 0.9 });
  band(p, s, "저널 세계(적색)에서 WAL 세계(녹색)로 — 여기서부터 같은 실험을 반복한다", { y: 5.6 });
  s.addNotes("실측. 전환 즉시 -wal이 안 보이는 이유(빈 WAL 정리)를 짚으면 60장이 자연스러워짐.");
}

// ---------- S60 시연 ④ -wal/-shm 확인
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 ④ — WAL 트랜잭션 중 파일 관찰", n: 67, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.0, size: 11.5,
    lines: [
      "$ sqlite3 demo.db              # 터미널 1 (fifo 홀딩)",
      "sqlite> BEGIN; INSERT INTO t VALUES(10),(11);",
      "$ ls -l demo.db*               # 커밋 전",
      "  8192   demo.db",
      "     0   demo.db-wal           ← 프레임 0개 (아직 캐시에만)",
      " 32768   demo.db-shm           ← wal-index(47장 지도의 실물)",
    ],
  });
  rows3(p, s, [
    { lead: "-wal이 0바이트인 이유", desc: "프레임은 커밋 때 한 번에 append — 커밋 전 수정은 캐시의 더티 페이지(8장과 같은 원리)" },
    { lead: "-shm 32,768B", desc: "해시 블록 한 개 짜리 wal-index — 47장 그림의 첫 블록 크기" },
  ], { y: 3.95, rowH: 0.85 });
  band(p, s, "실측(v3.54.1): 쓰기 트랜잭션이 파일 두 개를 만들었다 — 여기서 kill -9 (61장)", { y: 5.85 });
  s.addNotes("실측값. 캐시가 넘치면(spill) 커밋 전에도 -wal이 커질 수 있음(42장 각주) — 시연 db는 2페이지라 안전.");
}

// ---------- S61 시연 ⑤ WAL 크래시
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 ⑤ — WAL에서 kill -9: 재오픈은 성공", n: 68, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 1.85, size: 11.5,
    lines: [
      "$ kill -9 <pid>",
      "$ sqlite3 demo.db \"SELECT count(*) FROM t;\"",
      "  5                            ← 재오픈 성공, 미커밋 (10),(11) 소멸",
      "$ # 저널 모드와 결과는 같다 — 하지만 기제가 다르다",
      "$ # 재생(되돌리기)이 아니라 '커밋 프레임 없음 = 못 본 프레임'",
    ],
  });
  rows3(p, s, [
    { lead: "복구 = 잘라내기", desc: "mxFrame까지 체크섬 검증 — 커밋 마커(46장) 없는 꼬리 프레임은 그냥 무시, 되돌릴 DB도 없다" },
    { lead: "-shm은 재구축", desc: "kill -9로 shm이 남았어도 첫 접근에서 walIndexRecover(53장) — 로그가 원본" },
  ], { y: 3.8, rowH: 0.88 });
  band(p, s, "\"재오픈이 성공\"의 의미: WAL은 크래시 후 첫 읽기가 저널 재생으로 멈추지 않는다", { y: 5.8 });
  s.addNotes("실측: 재오픈 SELECT 정상. 저널 모드 대비 복구 비용의 차이 — 되돌리기(write) vs 검증(read).");
}

// ---------- S62 시연 ⑥ COMMIT 후 관찰 ➕
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "시연 ⑥ — COMMIT 후 -wal 크기와 체크포인트 (➕)", n: 69, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.66, h: 2.15, size: 11.5,
    lines: [
      "sqlite> COMMIT;                # 터미널 1 (연결 살아 있음)",
      "$ ls -l demo.db-wal",
      "  4152  demo.db-wal            ← 32(헤더) + 24 + 4,096 = 프레임 1개",
      "$ sqlite3 demo.db \".dump\"      # reader도 커밋 내용을 봄 (51장)",
      "$ # 터미널 1 종료 → 마지막 연결 close",
      "$ ls -l demo.db*               #  -wal/-shm 소멸 (체크포인트 완료)",
      "  8192  demo.db                ← 프레임이 db로 이전됨",
    ],
  });
  rows3(p, s, [
    { lead: "4,152B 산수", desc: "45장 그림의 라인 하나 — 헤더 32 + 프레임 헤더 24 + 페이지 4,096, 딱 프레임 1개" },
    { lead: "close가 곧 체크포인트", desc: "마지막 연결 종료 시 자동 수행(52장) — -wal이 사라지는 순간이 전이 완료 신호" },
  ], { y: 4.05, rowH: 0.88 });
  band(p, s, "파일 크기 4개(8,192 / 4,616 / 4,152 / 32,768)가 오늘 저녁·WAL 강의의 전체 뼈대 — 실측", { y: 6.05 });
  s.addNotes("➕ 실측 마감. 크기 산수를 칠판에서 함께 계산하면 45·47장 그림이 닫힌다.");
}

// ---------- S63 시연 회수
{
  const s = p.addSlide();
  frame(p, s, { block: "시연 · 크래시", type: "T6", title: "회수 — 38·39장 표와 결과 대조", n: 70, total: T, weekLabel: WK });
  const flow = [
    ["예고했던 것", "저널: 중간 지대 없음\nWAL: 재오픈 즉시 성공", RD.main],
    ["본 것", "미커밋 소멸(3행)\n-wal 4,152B / -shm 32,768B", GRN],
    ["못 본 것", "진짜 핫 저널 재생 —\n④ DB 쓰기 중 크래시(39장 1행)", C.tint, C.primDeep],
  ];
  flow.forEach((f2, i) => {
    const x = 0.5 + i * 4.25;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 3.8, h: 1.6, rectRadius: 0.08, fill: { color: f2[2] }, shadow: shadow() });
    s.addText([
      { text: f2[0], options: { fontFace: F, fontSize: 13.5, bold: true, color: f2[3] || "FFFFFF", breakLine: true } },
      { text: f2[1], options: { fontFace: F, fontSize: 11, color: f2[3] ? C.muted : "FFEFE0" } },
    ], { x: x + 0.15, y: 1.85, w: 3.5, h: 1.6, align: "center", valign: "middle", margin: 0 });
    if (i < 2) arrow(p, s, x + 3.82, 2.65, x + 4.23, 2.65, { width: 2.5 });
  });
  rows3(p, s, [
    { lead: "왜 재생은 못 봤나", desc: "커밋 전 크래시라 DB가 더러워진 적이 없다 — 재생은 '④ 이후' 크래시의 이야기 (58장 각주)" },
    { lead: "다음 기회", desc: "대량 INSERT로 커밋을 늘려 ④ 구간에서 kill -9 — 68장 과제의 확장 코스" },
    { lead: "오늘의 확증", desc: "원자성은 어느 모드에서도 성립 — 차이는 동시성과 복구 비용(54장 표)" },
  ], { y: 3.85, rowH: 0.92 });
  s.addNotes("예고→확인→남은 질문 구조로 회수. 과제(68장)와 연결 — 스크립트에 확장 코스 포함.");
}

// ---------- S64 핵심 3문장
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "오늘의 핵심 3문장", n: 71, total: T, weekLabel: WK });
  const stmts = [
    ["쓰기 전에 원본을 먼저 적는다 — 선저널", "pager_write는 저널 기록 후에야 WRITEABLE — 이 순서가 원자성(A)의 전부 (30장)"],
    ["커밋 = 저널이 무효화되는 순간", "sync 순서(③저널→④쓰기→⑤sync→⑥삭제)가 정의한다 — ⑤ 직후 크래시도 롤백 (35·39장)"],
    ["WAL은 스냅샷 + 체크포인트", "reader는 mxFrame을 붙들고(50장), writer는 append — 주기적으로 db로 이전(52장)"],
  ];
  stmts.forEach((st, i) => {
    const y = 1.75 + i * 1.5;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: MAR, y, w: 12.33, h: 1.3, rectRadius: 0.08, fill: { color: i === 1 ? RD.soft : C.tint2 }, line: { color: C.line, width: 1 }, shadow: shadow() });
    s.addText(String(i + 1), { x: MAR + 0.3, y: y + 0.2, w: 0.9, h: 0.9, fontFace: F, fontSize: 34, bold: true, color: RD.main, margin: 0 });
    s.addText(st[0], { x: MAR + 1.4, y: y + 0.18, w: 10.6, h: 0.5, fontFace: F, fontSize: 18, bold: true, color: C.text, margin: 0 });
    s.addText(st[1], { x: MAR + 1.4, y: y + 0.7, w: 10.6, h: 0.45, fontFace: F, fontSize: 13, color: C.muted, margin: 0 });
  });
  s.addNotes("시험 후보 3문장. 각 문장 뒤 괄호는 그 증거 슬라이드 — 근거까지 암기하는 것이 이 강의의 방식.");
}

// ---------- S65 이번 주 그림 총집합 (3연판)
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "이번 주 그림 총집합 — 3연판", n: 72, total: T, weekLabel: WK });
  // 판 1: 락 5단계
  s.addText("① 락 5단계 (6장)", { x: 0.55, y: 1.7, w: 3.9, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: RD.deep, margin: 0 });
  const st5 = [["NONE", C.tint], ["SHARED", C.tint2], ["RESV", RD.pale], ["PEND", RD.mid], ["EXCL", RD.main]];
  st5.forEach((b, i) => {
    const x = 0.55 + i * 0.8;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 0.72, h: 0.55, rectRadius: 0.05, fill: { color: b[1] } });
    s.addText(b[0], { x, y: 2.1, w: 0.72, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 8, bold: true, color: b[1] === RD.mid || b[1] === RD.main ? "FFFFFF" : C.primDeep, margin: 0 });
    if (i < 4) arrow(p, s, x + 0.73, 2.37, x + 0.8, 2.37, { width: 1.25 });
  });
  s.addText("읽기 공존 → 예약 → 문닫기 → 독점", { x: 0.55, y: 2.75, w: 3.9, h: 0.3, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  // 판 2: 커밋 파이프라인
  s.addText("② 커밋 파이프라인 (37장)", { x: 4.75, y: 1.7, w: 4.2, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: RD.deep, margin: 0 });
  const pl = [["선저널", RD.soft], ["저널sync", RD.mid], ["DB쓰기", RD.mid], ["DBsync", RD.main], ["삭제", RD.deep]];
  pl.forEach((b, i) => {
    const x = 4.75 + i * 0.85;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 2.1, w: 0.78, h: 0.55, rectRadius: 0.05, fill: { color: b[1] } });
    s.addText(b[0], { x, y: 2.1, w: 0.78, h: 0.55, align: "center", valign: "middle", fontFace: MONO, fontSize: 7.5, bold: true, color: b[1] === RD.soft ? RD.deep : "FFFFFF", margin: 0 });
    if (i < 4) arrow(p, s, x + 0.79, 2.37, x + 0.85, 2.37, { width: 1.25 });
  });
  s.addText("fsync 2번 — 커밋은 마지막 칸에서 성립", { x: 4.75, y: 2.75, w: 4.3, h: 0.3, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  // 판 3: WAL 구조
  s.addText("③ WAL 구조 (45·47장)", { x: 9.35, y: 1.7, w: 3.4, h: 0.3, fontFace: F, fontSize: 12.5, bold: true, color: GRN, margin: 0 });
  const wf = [["hdr\n32B", "1F7A3D"], ["fh\n24B", "4FA97A"], ["page\n4096B", "4FA97A"], ["fh", "4FA97A"]];
  let wx = 9.35;
  wf.forEach((b) => {
    const w2 = b[0].includes("4096") ? 1.15 : 0.6;
    s.addShape(p.shapes.RECTANGLE, { x: wx, y: 2.05, w: w2, h: 0.65, fill: { color: b[1] } });
    s.addText(b[0], { x: wx, y: 2.05, w: w2, h: 0.65, align: "center", valign: "middle", fontFace: MONO, fontSize: 6.5, bold: true, color: b[1] === "4FA97A" ? "0E3D22" : "FFFFFF", margin: 0 });
    wx += w2 + 0.05;
  });
  s.addText("-shm 해시가 프레임을 찾아준다", { x: 9.35, y: 2.75, w: 3.5, h: 0.3, fontFace: F, fontSize: 10.5, color: C.muted, margin: 0 });
  rows3(p, s, [
    { lead: "세 그림의 공통분모", desc: "전부 '순서'의 그림이다 — 락 순서, sync 순서, append 순서 · 12주에서 락 그림이 확장 재사용" },
    { lead: "크래시 표 2장(38·39장)은 넷째 판", desc: "위 3그림 위에 크래시 시점을 얹으면 표가 된다 — 시연 63장에서 확인했음" },
  ], { y: 3.6, rowH: 0.95 });
  band(p, s, "붉은 계층(⑦)의 기준 그림 6종 확보 — 강의 남은 주차의 재료", { y: 5.8 });
  s.addNotes("3연판 회상 슬라이드. 각 판의 출처 장번호 표기. 12주 예고: 락 바이트 지도가 4번째 판으로 합류.");
}

// ---------- S66 다음 주 예고
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "다음 주 ⑧ VFS — sqlite3OsRead의 끝", n: 73, total: T, weekLabel: WK });
  const chain = [
    ["sqlite3OsRead", "24장에서 만난", RD.main],
    ["→ unixRead", "os_unix.c", C.tint2, C.primDeep],
    ["→ pread", "libc/OS", C.tint2, C.primDeep],
  ];
  let cx2 = 1.3;
  chain.forEach((c2, i) => {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: cx2, y: 1.9, w: 3.3, h: 0.95, rectRadius: 0.08, fill: { color: c2[2] }, shadow: shadow() });
    s.addText([
      { text: c2[0], options: { fontFace: MONO, fontSize: 14, bold: true, color: c2[3] || "FFFFFF", breakLine: true } },
      { text: c2[1], options: { fontFace: F, fontSize: 10.5, color: c2[3] ? C.muted : "FFDCD8" } },
    ], { x: cx2 + 0.15, y: 1.9, w: 3.0, h: 0.95, align: "center", valign: "middle", margin: 0 });
    if (i < 2) arrow(p, s, cx2 + 3.32, 2.37, cx2 + 3.85, 2.37, { width: 2.5 });
    cx2 += 3.95;
  });
  rows3(p, s, [
    { lead: "오늘의 벽을 연다", desc: "readDbPage가 부르던 sqlite3OsRead의 안 — os.c 래퍼 → VFS 메서드 테이블 → unixRead" },
    { lead: "파일 락의 실물", desc: "오늘 개념으로 본 5단계가 fcntl(F_SETLK) 바이트 범위로 어떻게 구현되는지 (11장 지도 완성)" },
    { lead: "8계층 완주", desc: "마지막 계층 — 3주 스택(26장)의 마지막 미지 칸이 채워진다" },
  ], { y: 3.2, rowH: 0.95 });
  band(p, s, "\"OS 추상화\" = 같은 SQLite가 Linux·Windows·안드로이드에서 도는 이유 — 다음 주 표지", { y: 6.2 });
  s.addNotes("26장 스택 그림의 마지막 칸 예고. 교재: os.c · os_unix.c · vfs.html.");
}

// ---------- S67 읽어볼 것
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "읽어볼 것 — 발췌 헤더로 찾아가기", n: 74, total: T, weekLabel: WK });
  rows3(p, s, [
    { lead: "src/pager.c 서두 주석 (1~400행)", desc: "오늘 배운 eState·전이·저널 규칙의 원문 — 주석만 따로 읽어도 한 시간짜리 논문" },
    { lead: "src/wal.c 서두 주석 (1~480행)", desc: "WAL 포맷·체크섬 알고리즘·READER ALGORITHM — 44~53장 슬라이드의 원천" },
    { lead: "lockingv3.html (문서)", desc: "락 5단계·바이트 지도의 정식 문서 — 11장의 1GB·510바이트 이야기 원문, 12주 교재 겸용" },
  ], { y: 1.85, rowH: 1.15 });
  band(p, s, "셋 다 오늘 슬라이드와 1:1 대응 — 슬라이드를 목차 삼아 원문을 읽는 것이 정독 과제의 방식", { y: 5.6 });
  s.addNotes("발죽 헤더 규칙의 실습. pager.c 주석의 상태 다이어그램(140행 무렵)은 14장 표와 대조하게 배포.");
}

// ---------- S68 정독 과제
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "정독 과제 — 내 노트북에서 크래시 시연 재현", n: 75, total: T, weekLabel: WK });
  card(p, s, { x: MAR, y: 1.8, w: 6.0, h: 3.3, fill: C.tint, title: "기본 코스 (필수)", ts: 16.5, tY: 2.05 });
  [["week11.sh 실행", "57~62장 순서 그대로 — 결과 6개 캡처"],
   ["크기 산수 검증", "4,616 / 4,152 / 32,768B를 스스로 유도"],
   ["크래시 표 대조", "38·39장 각 행에 '실측됨/미측' 표시"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13, color: C.primDeep, breakLine: true } },
      { text: r[1], options: { fontSize: 11.5, color: C.muted, breakLine: i < 2 } },
    ], { x: MAR + 0.3, y: 2.6 + i * 0.78, w: 5.4, h: 0.78, fontFace: F, margin: 0 });
  });
  card(p, s, { x: 6.8, y: 1.8, w: 6.03, h: 3.3, fill: RD.soft, title: "확장 코스 (선택) — 진짜 핫 저널 사냥", titleColor: RD.deep, ts: 16.5, tY: 2.05 });
  [["대량 INSERT 후 커밋 중 kill -9", "39장 1행(④ 중 크래시) 재현 시도"],
   ["journal_mode=PERSIST로 반복", "저널 잔존 모습 비교 (41장)"],
   ["synchronous=OFF의 파국 관찰", "42장 — 롤백 불가 상황 이해"]].forEach((r, i) => {
    s.addText([
      { text: r[0], options: { bold: true, fontSize: 13, color: RD.deep, breakLine: true } },
      { text: r[1], options: { fontSize: 11.5, color: C.muted, breakLine: i < 2 } },
    ], { x: 7.1, y: 2.6 + i * 0.78, w: 5.5, h: 0.78, fontFace: F, margin: 0 });
  });
  band(p, s, "다음 주 시작 때 캡처 2~3개 발표 — \"내 파일 크기가 다른데?\"가 제일 좋은 질문", { y: 5.5 });
  s.addNotes("확장 코스는 63장 '못 본 것'의 회수. 페이지 크기가 다른 기기(1,024B 등)에서 산수가 달라지는 것도 포인트.");
}

// ---------- S69 시연 스크립트 배포
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "week11.sh 배포 — 오늘 시연의 전 과정", n: 76, total: T, weekLabel: WK });
  term(p, s, {
    y: 1.7, h: 2.9, size: 11.5,
    lines: [
      "# week11.sh — 크래시 시연 재현 스크립트 (강의 페이지 배포)",
      "S=upstream/build/sqlite3 ; DB=/tmp/wk11demo.db",
      "seed       ) $S $DB \"CREATE TABLE t(a INT); INSERT ...\"   # 8,192B",
      "hold       ) $S $DB < fifo &          # 연결을 붙들고",
      "             echo \"BEGIN; INSERT ...\" > fifo",
      "watch      ) ls -l $DB*               # ① -journal 4,616B",
      "kill9      ) kill -9 $! ; ls -l $DB*  # ② 잔존 확인",
      "verify     ) $S $DB \"SELECT count(*) FROM t;\"   # 3 — 롤백",
      "towal      ) $S $DB \"PRAGMA journal_mode=WAL;\"  # ③~⑥ 반복",
    ],
    hl: [],
  });
  rows3(p, s, [
    { lead: "fifo가 열쇠", desc: "비대화형 셸에서 연결을 열어 두는 장치 — .quit를 보내기 전까지 트랜잭션이 산다" },
    { lead: "pid는 $!로", desc: "pgrep은 껍데기를 잡을 수 있다(실측 실패담) — 띄운 직후 변수에 저장" },
  ], { y: 4.8, rowH: 0.85 });
  s.addNotes("실제 제작 중 pgrep 실패(껍데기 프로세스 kill)로 저널이 사라진 사례를 각주로 — 큐시트 원칙: pid는 $!.");
}

// ---------- S70 질의
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "질의 — 저널 vs WAL, 당신의 선택은?", n: 77, total: T, weekLabel: WK });
  const votes = [
    ["저널(DELETE)", "단순함 · 파일 1개 · 읽기 위주", RD.main],
    ["WAL", "동시성 · 대량 쓰기 · 스냅샷", GRN],
    ["상황 따라", "네트워크 FS·짧은 커밋 → 돌아간다", C.prim],
  ];
  votes.forEach((v, i) => {
    const x = MAR + i * 4.17;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 3.99, h: 1.75, rectRadius: 0.08, fill: { color: v[2] }, shadow: shadow() });
    s.addText(v[0], { x: x + 0.2, y: 2.1, w: 3.6, h: 0.5, align: "center", fontFace: F, fontSize: 17, bold: true, color: C.white, margin: 0 });
    s.addText(v[1], { x: x + 0.2, y: 2.7, w: 3.6, h: 0.7, align: "center", fontFace: F, fontSize: 12, color: i === 0 ? "FFDCD8" : (i === 1 ? "DFF2E4" : "D6E4F0"), margin: 0 });
  });
  rows3(p, s, [
    { lead: "토론 재료 1", desc: "synchronous=NORMAL+WAL 조합 — fsync 1회의 유혹 (42장)" },
    { lead: "토론 재료 2", desc: "\"-wal/-shm이 남는 게 싫다\" — 배포·백업 관점에서의 파일 수 (54장 2행)" },
    { lead: "기준 답은 없다", desc: "트레이드오프를 언어로 설명할 수 있으면 오늘 합격 — 15주 종합의 예행" },
  ], { y: 3.95, rowH: 0.88 });
  s.addNotes("손들기 투표 → 3그룹 발표. SQLite 기본값이 DELETE라는 점(전환 필요)도 논점에.");
}

// ---------- S71 OP_Transaction 완결 선언
{
  const s = p.addSlide();
  frame(p, s, { block: "정리", type: "T7", title: "OP_Transaction 완결 — 7주 22장의 부채 갚음", n: 78, total: T, weekLabel: WK });
  const steps = [
    ["OP_Transaction\n(p2=1 쓰기)", "vdbe.c", LAYERS[4].c, "241D04"],
    ["sqlite3BtreeBeginTrans", "btree.c", LAYERS[5].c, "FFFFFF"],
    ["sqlite3PagerBegin", "pager.c", RD.main, "FFFFFF"],
    ["RESERVED 락 +\neState=WRITER_LOCKED", "파일", RD.deep, "FFFFFF"],
  ];
  steps.forEach((st, i) => {
    const x = 0.55 + i * 3.2;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x, y: 1.95, w: 2.9, h: 1.45, rectRadius: 0.08, fill: { color: st[2] }, shadow: shadow() });
    s.addText(st[0], { x: x + 0.12, y: 2.08, w: 2.66, h: 0.75, align: "center", fontFace: MONO, fontSize: 11.5, bold: true, color: st[3], margin: 0, lineSpacingMultiple: 1.1 });
    s.addText(st[1], { x: x + 0.12, y: 2.95, w: 2.66, h: 0.32, align: "center", fontFace: MONO, fontSize: 10, color: st[3] === "241D04" ? "3E3208" : "FFDCD8", margin: 0 });
    if (i < 3) arrow(p, s, x + 2.92, 2.67, x + 3.18, 2.67, { width: 2.25 });
  });
  rows3(p, s, [
    { lead: "7주에 약속한 것", desc: "\"OP_Transaction이 락을 잡는다\"고만 하고 넘어갔음 — 이제 그 아래 3칸을 전부 안다" },
    { lead: "OP_Halt·AutoCommit도 완결", desc: "Halt→Rollback/Commit (36·40장), AutoCommit→PhaseOne/Two (33~36장) — 5장 상태 머신 전체" },
  ], { y: 3.8, rowH: 0.95 });
  band(p, s, "이로써 VDBE의 트랜잭션 opcode는 설명 빚 0 — 남은 미지는 12주 VFS 하나", { y: 5.9 });
  s.addNotes("7주 22장 회수 장면. 강의의 '부채 갚기' 구조 하이라이트 — 다음 주면 3주 스택 전체 설명 완료.");
}

// ---------- S72 마무리 (dark)
{
  const s = p.addSlide(); s.background = { color: C.dark };
  frame(p, s, { dark: true, block: "정리", type: "T7", title: "ACID의 A와 D를 손에 넣었다 — 남은 질문", n: 79, total: T, weekLabel: WK });
  s.addText("질의: 오늘 가장 마음에 남은 순간은?", { x: MAR, y: 1.9, w: 10, h: 0.5, fontFace: F, fontSize: 20, bold: true, color: C.white, margin: 0 });
  s.addText("· kill -9 뒤에도 3행 — 중간 지대는 없다\n· 저널 4,616B = 512 + 4,104의 산수\n· 커밋은 sync가 아니라 저널 삭제 순간\n· -wal 4,152B = 프레임 1개의 정확한 크기", { x: MAR, y: 2.6, w: 10.5, h: 1.8, fontFace: F, fontSize: 15, color: C.onDarkMut, margin: 0, lineSpacingMultiple: 1.3 });
  s.addText("SQLite 소스 분석 — 다음 주 ⑧: OS 인터페이스와 VFS", { x: MAR, y: 4.55, w: 9, h: 0.4, fontFace: F, fontSize: 16, bold: true, color: C.white, margin: 0 });
  s.addText("sqlite3OsRead의 끝에서 만나자 — 3주 스택의 마지막 칸", { x: MAR, y: 4.98, w: 9, h: 0.35, fontFace: F, fontSize: 13, color: C.onDarkMut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: 8.1, y: 5.55, w: 4.7, h: 0, line: { color: C.darkLine, width: 1 } });
  s.addText("SQLite 3.54.1", { x: 8.1, y: 5.72, w: 4.7, h: 0.45, align: "right", fontFace: F, fontSize: 21, bold: true, color: C.accent, margin: 0 });
  s.addText("version-3.54.1 · pager.c 7,910줄 · wal.c 4,789줄", { x: 8.1, y: 6.18, w: 4.7, h: 0.32, align: "right", fontFace: F, fontSize: 11.5, color: C.onDarkMut, margin: 0 });
  s.addText("11 / 15주", { x: 8.1, y: 6.52, w: 4.7, h: 0.4, align: "right", fontFace: F, fontSize: 18, bold: true, color: C.accent, margin: 0 });
  s.addNotes("투표로 '가장 남은 순간' 수집 — 다음 주 도입 재료. 12주 표지 예고로 마감.");
}

p.writeFile({ fileName: "/home/mgkyung/lectures/sqlite-src/slides/week11_sqlite_3.54.1.pptx" })
  .then(() => console.log("DONE 72 slides"));
