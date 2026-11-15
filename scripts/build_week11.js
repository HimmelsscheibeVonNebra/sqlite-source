// week11 deck — SQLite 소스 분석 강의 11주차 (72장)
// 11주 — Pager, 저널, WAL, 트랜잭션 (계층 ⑦)
// 발췌: SQLite 3.54.1 src/pager.c · src/pcache.h · src/wal.c · src/os.c (grep 존재 확인 완료)
// 시연 실측(코디네이터 제공): /tmp/db — test.db 8,192B + -journal 4,616B / -wal 4,152B + -shm 32,768B
//   4,616 = 512(저널 헤더=섹터) + 4+4+4,096(페이지 레코드)  ·  4,152 = 32(WAL 헤더) + 24+4,096(프레임 1개)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
p.author = "SQLite 소스 분석";
p.title = "11주 — Pager, 저널, WAL, 트랜잭션";

const lib = makeLib(p, { week: 11, foot: "SQLite 소스 분석 · 11주 — Pager·저널·WAL", total: 72 });
const W = lib.W, H = lib.H, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh, bu = lib.bu;
const newSlide = lib.newSlide, chrome = lib.chrome, card = lib.card, codeCard = lib.codeCard,
  termCard = lib.termCard, bullets = lib.bullets, arrowR = lib.arrowR, arrowD = lib.arrowD,
  noteChip = lib.noteChip, weekTrack = lib.weekTrack, diagramA = lib.diagramA,
  diagramB = lib.diagramB, trace = lib.trace;
const PG = "B26135"; // ⑦ Pager 계층색 (deck-lib LAYERS[6])

// 표 행 헬퍼 (slides 22, 33, 62)
function tableRow(s, y, cells, widths, x0, hCell, hl) {
  let x = x0;
  cells.forEach(function (c, i) {
    const w = widths[i];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: hCell, rectRadius: 0.04, fill: { color: hl ? C.accSoft : (yIdx() ? C.tint2 : C.tint) }, line: { color: hl ? C.acc : C.lineC, width: hl ? 1 : 0.6 } });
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
  s.addText("Pager, 저널,\nWAL, 트랜잭션", { x: M, y: 2.08, w: 9.2, h: 1.95, fontSize: 48, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("11주 — ACID의 A와 D가 사는 곳 · 계층 ⑦", { x: M, y: 4.12, w: 9.4, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.80, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.80, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("주 파일 — src/pager.c · src/wal.c · src/pcache.c · src/pcache1.c    |    시연: 인위적 크래시로 ACID 눈으로 확인", { x: M, y: 5.70, w: 12.1, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("11", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("11주차 — 계층 ⑦ Pager. 10주까지 파일 '모양'을 봤다면 오늘은 그 파일을 안전하게 지키는 장치. 시연은 kill -9 크래시 실험 — 이 덱의 클라이맥스.");
})();

(function () { // 2. 그림 A
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — 오늘은 11주", type: "T1 로드맵" });
  diagramA(s, 11);
  noteChip(s, M, 6.42, 9.6, "P3 셋째 계층 — 10주 '페이지의 배열'을 읽고 쓰고 지키는 관리자. 다음은 ⑧ VFS(12주) — 바닥.");
  s.addNotes("아래에서 위로(P3)의 셋째. 10주가 디스크 위의 자료구조였다면 11주는 그 위의 '안전 장치' 계층. 12주에 바닥(VFS)에서 만난다.");
})();

(function () { // 3. 그림 B
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "계층 ⑦ Pager — ⑥에게 메모리, ⑧에게 파일", type: "T1 로드맵" });
  diagramB(s, [6], "⑦ pager.c wal.c pcache.c pcache1.c — 위(⑥ B-Tree)에는 페이지 버퍼를 주고, 아래(⑧ VFS)에는 파일 I/O를 맡긴다.");
  s.addNotes("⑥이 아는 것은 PgHdr(버퍼)뿐 — 파일·오프셋은 ⑦이 안다. ⑦이 ⑧을 부르는 한 줄이 sqlite3OsRead(15장). ACID의 A·D가 이 계층에 산다.");
})();

(function () { // 4. 지난주가 넘겨준 것
  const s = newSlide();
  chrome(s, { kicker: "로드맵", title: "지난주가 넘겨준 것 — 그 버퍼를 누가 채우나", type: "T1 로드맵" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.6, h: 1.75, file: "src/btreeInt.h : struct MemPage (10주 발췌)", fs: 12.5,
    lines: [
      ["struct MemPage {", 0],
      ["  u8 *aData;           /* Disk image of the page data */", 1],
      ["  /* aData가 가리키던 4,096바이트 — 오늘의 주인공 */", 2]
    ],
    caption: "10주 \"aData가 ⑦ Pager가 준 버퍼를 가리킨다\" — 오늘 그 약속의 내부로 들어간다."
  });
  card(s, 8.5, 1.5, 4.23, 1.75, C.tint, C.lineC);
  s.addText("10주 22장 각주 회수", { x: 8.72, y: 1.62, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("moveToRoot → getAndInitPage()\n→ sqlite3PagerGet() — 페이지\n버퍼를 달라는 그 한 줄", { x: 8.72, y: 1.94, w: 3.85, h: 1.2, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  bullets(s, [
    "10주: hexdump로 본 그 4,096바이트가 메모리로 오르고 내리는 길 — ⑦ Pager가 전부 관리한다",
    "오늘의 문제: ① 그 버퍼를 누가·어떻게 채우나 ② 고친 페이지는 언제 디스크로 ③ 도중에 죽으면?",
    "오늘의 목표 3가지: Pager의 약속 2개 / 읽기·쓰기·커밋 추적 / 크래시 실험으로 ACID 체감"
  ], M, 3.8, 12.1, 2.2, { fs: 14.5, gap: 9 });
  weekTrack(s, 11, "11주차 — P3 아래에서 위로(9~12주), 계층 ⑦ Pager");
  s.addNotes("4~8주 '지난주가 넘겨준 것' 전통. 10주의 aData·getAndInitPage 두 떡밥을 오늘 회수. 세 번째 목표(크래시)가 시연(43장~)이다.");
})();

// ============================================================ Pager의 약속과 락 (5~8)
(function () { // 5. 약속 ①
  const s = newSlide();
  chrome(s, { kicker: "개념 — Pager의 약속", title: "약속 ① 페이지 번호를 말하면 메모리 버퍼를 준다", type: "T2 개념" });
  const y0 = 2.0, cw = 2.9, gap = 0.75;
  card(s, M, y0, cw, 1.3, C.tint2, C.lineC);
  s.addText("Pgno 페이지 번호", { x: M, y: y0, w: cw, h: 1.3, align: "center", valign: "middle", fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  arrowR(s, M + cw + 0.12, y0 + 0.62, gap - 0.3);
  card(s, M + cw + gap, y0, 3.4, 1.3, C.accSoft, PG);
  s.addText("⑦ Pager\n+ pcache", { x: M + cw + gap, y: y0, w: 3.4, h: 1.3, align: "center", valign: "middle", fontSize: 15, bold: true, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.1, margin: 0 });
  arrowR(s, M + cw + gap + 3.5, y0 + 0.62, gap - 0.3);
  card(s, M + 2 * cw + 2 * gap + 1.0, y0, cw, 1.3, C.tint2, C.lineC);
  s.addText("PgHdr.pData\n4,096B 버퍼", { x: M + 2 * cw + 2 * gap + 1.0, y: y0, w: cw, h: 1.3, align: "center", valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: PG, lineSpacingMultiple: 1.12, margin: 0 });
  bullets(s, [
    "btree.c는 파일·오프셋·빅엔디안을 모른 채 aData만 본다 — 계층 분업의 핵심(10주 18장)",
    "캐시에 있으면 그대로(적중, I/O 없음) — 없으면 디스크에서 읽는다(미스) — 13장",
    "파일에서 읽는 순간의 오프셋 계산도 ⑦의 몫: (pgno−1)×페이지크기 — 14장"
  ], M, 4.0, 12.1, 2.3, { fs: 14.5, gap: 9 });
  s.addNotes("약속 ①은 인터페이스: sqlite3PagerGet(12장). 'B-Tree는 파일을 모른다'가 10주부터 반복한 문장 — 오늘 그 반대편을 완성.");
})();

(function () { // 6. 약속 ②
  const s = newSlide();
  chrome(s, { kicker: "개념 — Pager의 약속", title: "약속 ② 쓰겠다고 말하면, 커밋 아니면 롤백을 보장한다", type: "T2 개념" });
  const ac = [
    ["A — 원자성", "전부 반영되거나 전부 안 반영되거나\n둘 중 하나만 — 저널·WAL이 보장 (오늘의 주인공)", 1],
    ["D — 지속성", "커밋했다고 답한 순간부터는\n정전이 나도 살아 있다 — sync 순서가 보장", 0],
    ["C · I — 나머지", "C: 무결성 검사·제약(⑥·상위)\nI: 락 5단계 + 트랜잭션 + WAL 슬롯", 0]
  ];
  ac.forEach(function (a, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.4, a[2] ? C.accSoft : C.tint2, a[2] ? C.acc : C.lineC);
    s.addText(a[0], { x: x + 0.24, y: 2.0, w: w - 0.48, h: 0.4, fontSize: 16.5, bold: true, fontFace: KR, color: a[2] ? "7A4A05" : C.pri, margin: 0 });
    s.addText(a[1], { x: x + 0.24, y: 2.5, w: w - 0.48, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  });
  card(s, M, 4.55, 12.13, 1.7, C.ink, C.inkSoft);
  s.addText("\"쓰겠다(sqlite3PagerWrite)고 미리 말한 페이지는 — 커밋되지 않았으면 크래시 후에도 트랜잭션 시작 직전 모습 그대로.\"\n이 한 문장이 ⑦ 계층 전체 설계(저널 먼저·sync 순서·핫 저널 재생)를 이끈다.", { x: M + 0.32, y: 4.55, w: 11.5, h: 1.7, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("약속 ②는 트랜잭션의 실체. A·D가 ⑦에 살고 C·I는 공동(락 7장·WAL 슬롯 31장). 오늘 시연에서 A를 직접 위협(kill -9)해 본다.");
})();

(function () { // 7. 락 상태 5단계
  const s = newSlide();
  chrome(s, { kicker: "개념 — 동시성", title: "데이터베이스 락 5단계 — 하나의 파일, 다섯 상태", type: "T4 구조" });
  const names = ["NONE", "SHARED", "RESERVED", "PENDING", "EXCLUSIVE"];
  const trans = ["", "첫 읽기", "첫 쓰기", "커밋 시작", "즉시"];
  const bw = 2.12, gp = (12.13 - 5 * bw) / 4;
  names.forEach(function (n, i) {
    const x = M + i * (bw + gp), y = 1.85, hot = i >= 3;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: bw, h: 0.72, rectRadius: 0.06, fill: { color: i === 4 ? PG : (i === 0 ? C.light : C.tint) }, line: { color: i === 4 ? PG : (hot ? C.acc : C.lineC), width: i >= 3 ? 1.4 : 0.8 } });
    s.addText(n, { x: x, y: y, w: bw, h: 0.72, align: "center", valign: "middle", fontSize: 14.5, bold: true, fontFace: MONO, color: i === 0 ? C.mut : (i === 4 ? "FFFFFF" : C.txt), margin: 0 });
    if (i > 0) {
      arrowR(s, x - gp + 0.06, y + 0.34, gp - 0.14);
      s.addText(trans[i], { x: x - gp - 0.25, y: y - 0.32, w: gp + 0.5, h: 0.28, align: "center", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
    }
  });
  const desc = [
    ["아무 락 없음", "파일을 연 직후 · 모두 내려놓은 뒤"],
    ["읽기 락", "여러 연결이 동시에 쥘 수 있다\n파일을 읽는 동안 유지"],
    ["쓰기 예약", "저널 파일이 열리는 시점\n읽기(SHARED)는 계속 허용"],
    ["출입 통제", "새 SHARED 진입을 차단\nEXCLUSIVE 직전에 반드시 경유"],
    ["커밋의 순간", "DB 파일에 쓰는 유일한 상태\n이때만 디스크의 DB가 바뀐다"]
  ];
  desc.forEach(function (d, i) {
    const x = M + i * (bw + gp);
    card(s, x, 2.85, bw, 1.35, i === 4 ? C.accSoft : C.tint2, i === 4 ? C.acc : C.lineC);
    s.addText(d[0], { x: x + 0.12, y: 2.97, w: bw - 0.24, h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: i === 4 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(d[1], { x: x + 0.12, y: 3.3, w: bw - 0.24, h: 0.85, align: "center", fontSize: 11, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.12, margin: 0 });
  });
  codeCard(s, {
    x: M, y: 4.55, w: 6.7, h: 2.1, file: "src/os.h : 락 단계 상수", fs: 12.5,
    lines: [
      ["#define NO_LOCK         0", 0],
      ["#define SHARED_LOCK     1", 1],
      ["#define RESERVED_LOCK   2", 0],
      ["#define PENDING_LOCK    3", 1],
      ["#define EXCLUSIVE_LOCK  4", 0],
      ["/* 이름 5개가 이 계층의 동시성 어휘 전부 */", 2]
    ],
    caption: "정수 하나(eLock)로 표현 — 실체는 파일의 바이트 범위 잠금(12주)."
  });
  card(s, 7.55, 4.55, 5.18, 2.1, C.tint, C.lineC);
  s.addText("락은 '파일의 어떤 바이트'에 걸리나", { x: 7.77, y: 4.7, w: 4.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("PENDING_BYTE = 0x40000000(1GB 직후)\nRESERVED = +1 · SHARED = +2 … +511\n— 같은 파일의 서로 다른 바이트를 잠가\n5단계를 흉내 낸다. 실제 레이아웃은 12주\n(os_unix.c의 락 주석)에서 그림으로.", { x: 7.77, y: 5.04, w: 4.75, h: 1.55, fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.18, margin: 0 });
  s.addNotes("12주 재사용 자산(부록 1 '락 상태 5단계'). 여기선 상태 전이만 — 바이트 레이아웃은 os_unix.c 주석(69장·12주)에서. RESERVED에 '읽기 허용'이 있는 것이 성능의 열쇠.");
})();

(function () { // 8. 5단계가 지키는 것
  const s = newSlide();
  chrome(s, { kicker: "개념 — 동시성", title: "5단계가 지키는 것 — PENDING은 왜 존재하나", type: "T2 개념" });
  bullets(s, [
    "읽는 사람끼리는 공유: SHARED는 여러 연결이 동시에 — SELECT 여러 개가 나란히 돈다",
    "쓰는 사람은 배타: DB 파일에 실제로 쓰는 순간(EXCLUSIVE)은 단 한 연결 — 커밋의 짧은 순간",
    "RESERVED는 '쓸 예약'일 뿐 — 디스크엔 아직 반영 안 함. 이때도 읽기는 계속된다(저널에 원본 보관 중)",
    "PENDING의 존재 이유: 새 SHARED가 계속 들어오면 EXCLUSIVE 진입이 굶주린다(기아) — 문을 닫아 기다리던 순서를 지킨다"
  ], M, 1.75, 12.1, 2.9, { fs: 15, gap: 10 });
  card(s, M, 4.95, 12.13, 1.55, C.tint, C.lineC);
  s.addText("커밋 한 번이 걷는 길 (저널 모드)", { x: M + 0.25, y: 5.1, w: 6, h: 0.3, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const path = ["SHARED", "RESERVED", "PENDING", "EXCLUSIVE", "저널 삭제", "SHARED 복귀"];
  const bw2 = 1.72, gp2 = 0.2;
  path.forEach(function (st, i) {
    const x = M + 0.25 + i * (bw2 + gp2);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 5.5, w: bw2, h: 0.62, rectRadius: 0.05, fill: { color: i === 3 ? PG : C.tint2 }, line: { color: i === 3 ? PG : C.lineC, width: 0.8 } });
    s.addText(st, { x: x, y: 5.5, w: bw2, h: 0.62, align: "center", valign: "middle", fontSize: 11, bold: i === 3, fontFace: MONO, color: i === 3 ? "FFFFFF" : C.txt, margin: 0 });
    if (i < path.length - 1) arrowR(s, x + bw2 + 0.02, 5.81, gp2 - 0.05);
  });
  s.addNotes("기아 방지가 PENDING의 정답. RESERVED 중 읽기 허용 = '쓰는 동안에도 읽힌다'는 저널 모드의 설계. WAL은 이 그림 전체를 다르게 바꾼다(27장~).");
})();

// ============================================================ 자료구조 (9~11)
(function () { // 9. struct Pager
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct Pager — 파일 하나의 총괄 관리자", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 3.1, file: "src/pager.c : struct Pager", fs: 12.5,
    lines: [
      ["struct Pager {", 0],
      ["  u8 journalMode;       /* One of the PAGER_JOURNALMODE_* values */", 1],
      ["  u8 eState;            /* OPEN/READER/WRITER */", 0],
      ["  u8 eLock;             /* Current lock held on database file */", 1],
      ["  sqlite3_file *jfd;    /* File descriptor for main journal */", 1],
      ["  Pgno dbOrigSize;      /* dbSize before the current transaction */", 0],
      ["  /* ... fd·sjfd·pInJournal·pPCache·pWal 등", 2],
      ["      이하 생략 — 파일 3종·캐시·WAL 핸들까지 품는다 */", 2],
      ["};", 0]
    ],
    caption: "DB 파일 하나 = Pager 하나 — 상태(eState)·락(eLock)·저널 핸들이 한 지붕 아래."
  });
  noteChip(s, M, 5.15, 7.9, "eState(내부 상태머신, 40장)와 eLock(파일 락 5단계, 7장)은 별개의 축 — eLock=SHARED여도 eState는 READER/WRITER로 진화한다.");
  bullets(s, [
    "journalMode: DELETE·WAL 등 6종(38장) — 저널 전략이 여기서 갈린다",
    "fd·jfd·sjfd: DB·저널·서브저널 — 파일 핸들 셋(슈퍼저널은 37장)",
    "dbOrigSize: 트랜잭션 시작 시 크기 — 롤백 때 파일을 여기로 되돌린다(truncate)",
    "pPCache·pWal: 페이지 캐시와 WAL — 오늘의 두 갈래(11장·29장)"
  ], 8.75, 1.7, 3.98, 4.4, { fs: 13, gap: 8 });
  s.addNotes("필드 5개 이내 규칙(원문 주석 그대로). pager.c는 7,800줄 — 이 구조체와 머리 주석(불변식, 23장)이 지도다.");
})();

(function () { // 10. struct PgHdr
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "struct PgHdr — 캐시된 페이지 한 장의 신분증", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.9, h: 3.35, file: "src/pcache.h : struct PgHdr  (pager.h: typedef DbPage)", fs: 12.5,
    lines: [
      ["struct PgHdr {", 0],
      ["  void *pData;          /* Page data */", 1],
      ["  PgHdr *pDirty;        /* Transient list of dirty sorted by pgno */", 0],
      ["  Pager *pPager;        /* The pager this page is part of */", 0],
      ["  Pgno pgno;            /* Page number for this page */", 0],
      ["  u16 flags;            /* PGHDR flags defined below */", 1],
      ["  /* ... nRef·pDirtyNext·pDirtyPrev 이하 생략 */", 2],
      ["};", 0],
      ["#define PGHDR_DIRTY     0x002  /* Page is on the PCache.pDirty list */", 0],
      ["#define PGHDR_WRITEABLE 0x004  /* Journaled and ready to modify */", 1]
    ],
    caption: "10주 aData가 가리키던 버퍼의 실체가 이 구조체의 pData다."
  });
  bullets(s, [
    "pData: 4,096바이트 페이지 이미지 — ⑥ MemPage.aData가 받아 쓰던 바로 그 버퍼",
    "PGHDR_DIRTY: 고쳤는데 아직 디스크에 안 씀 — 더티 목록(19장)에 등재된다는 뜻",
    "PGHDR_WRITEABLE: \"원본이 저널에 있으니 마음대로 고쳐도 된다\" — 17장 관문의 자격 증명",
    "정의는 pcache.h에 — pager.h는 typedef DbPage로만 부른다(2주 '내부 계약' 사례)"
  ], 8.75, 1.7, 3.98, 4.5, { fs: 13, gap: 8 });
  s.addNotes("PgHdr는 pcache(캐시 계층) 소유 — Pager가 빌려 쓰는 모양. WRITEABLE 비트 하나가 'ACID 자격증'이다: 18장에서 이 비트를 켜는 순간을 본다.");
})();

(function () { // 11. 페이지 캐시
  const s = newSlide();
  chrome(s, { kicker: "자료구조", title: "페이지 캐시 — pcache.c의 계약, pcache1.c의 구현", type: "T4 구조" });
  const bx = M, bw3 = 12.13;
  card(s, bx, 1.7, bw3, 2.35, C.tint2, C.lineC);
  const cells = [
    ["btree.c", "getAndInitPage로 달라고 함", 1.4],
    ["sqlite3PagerGet", "약속 ①의 현관(12장)", 2.0],
    ["PCache (pcache.c)", "인터페이스 — Fetch/MakeDirty/DirtyList", 2.7],
    ["pcache1.c", "기본 구현 — 해시 버킷 + LRU + 풀", 2.5],
    ["미스→readDbPage", "⑧로 하강(14장)", 2.15]
  ];
  let cx = bx + 0.25;
  cells.forEach(function (c, i) {
    const w = c[2], y = 2.05 + (i % 2) * 0.0;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: cx, y: 2.05, w: w, h: 1.65, rectRadius: 0.05, fill: { color: i === 2 ? C.accSoft : C.tint }, line: { color: i === 2 ? C.acc : C.lineC, width: i === 2 ? 1.2 : 0.7 } });
    s.addText(c[0], { x: cx + 0.1, y: 2.2, w: w - 0.2, h: 0.55, align: "center", fontSize: 12.5, bold: true, fontFace: MONO, color: i === 2 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(c[1], { x: cx + 0.1, y: 2.85, w: w - 0.2, h: 0.7, align: "center", fontSize: 11, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < cells.length - 1) arrowR(s, cx + w + 0.02, 2.85, 0.1);
    cx += w + 0.14;
  });
  bullets(s, [
    "적중: 이미 초기화된 PgHdr면 그대로 반환 — aStat[조회]만 증가, I/O 0회(13장 분기)",
    "미스: 빈 PgHdr를 만들고 readDbPage로 디스크(또는 -wal)에서 채운다",
    "더티 페이지는 pgno 정렬 연결 리스트로 별도 관리 — 커밋이 이 명단대로 쓴다(19장)",
    "교체 정책은 LRU — 참조(nRef)가 0인 것부터 내쫓는다. 캐시가 커질수록 디스크 I/O는 줄어든다"
  ], M, 4.35, 12.1, 2.3, { fs: 14, gap: 8 });
  s.addNotes("pcache.c는 인터페이스(함수 포인터 테이블), pcache1.c가 기본 구현 — 12주 VFS·13주 vtab과 같은 '교체 가능한 구현' 패턴의 선례. Fetch→FetchStress→FetchFinish 3단은 13장 발췌에서.");
})();

// ============================================================ 읽기 경로 T5 (12~16)
(function () { // 12. 읽기 ① sqlite3PagerGet
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ① 관문 sqlite3PagerGet()", type: "T5 추적" });
  trace(s, {
    step: "1 / 4",
    stack: [
      ["sqlite3BtreeTableMoveto()", "btree.c — 10주 22장"],
      ["getAndInitPage()", "btree.c (static)"],
      ["sqlite3PagerGet()", "pager.c", "cur"],
      ["pPager->xGet(...)", "= getPageNormal (다음 장)"]
    ],
    file: "src/pager.c : sqlite3PagerGet()",
    fs: 12.5,
    lines: [
      ["/* Dispatch all page fetch requests to the appropriate", 2],
      ["** getter method. */", 2],
      ["int sqlite3PagerGet(", 0],
      ["  Pager *pPager,      /* The pager open on the database file */", 0],
      ["  Pgno pgno,          /* Page number to fetch */", 0],
      ["  DbPage **ppPage,    /* Write a pointer to the page here */", 0],
      ["  int flags           /* PAGER_GET_XXX flags */", 0],
      ["){", 0],
      ["  /* Normal, high-speed version of sqlite3PagerGet() */", 2],
      ["  return pPager->xGet(pPager, pgno, ppPage, flags);", 1],
      ["}", 0]
    ],
    caption: "문 하나짜리 디스패처 — xGet는 보통 getPageNormal, 오픈 시 배정된다."
  });
  noteChip(s, M, 5.66, 8.33, "3주 gdb 스택의 한가운데 토막 — 이 호출 하나가 10주의 '?'를 채운다. 완전한 그림은 16장.");
  s.addNotes("10주 moveToRoot의 getAndInitPage가 결국 부르는 함수. xGet 갈아끼우기(빌드 옵션별)가 함수 포인터 패턴의 또 하나의 예 — 15장 사상과 같다.");
})();

(function () { // 13. 읽기 ② getPageNormal
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ② getPageNormal — 적중/미스의 갈림길", type: "T5 추적" });
  trace(s, {
    step: "2 / 4",
    stack: [
      ["sqlite3PagerGet()", "pager.c"],
      ["getPageNormal()", "pager.c (static)", "cur"],
      ["sqlite3PcacheFetch()", "pcache.c — 캐시 조회"]
    ],
    file: "src/pager.c : getPageNormal()",
    fs: 12,
    lines: [
      ["static int getPageNormal(", 0],
      ["  Pager *pPager, Pgno pgno, DbPage **ppPage, int flags", 0],
      ["){", 0],
      ["  pBase = sqlite3PcacheFetch(pPager->pPCache, pgno, 3);", 1],
      ["  pPg = *ppPage = sqlite3PcacheFetchFinish(...);", 0],
      ["  noContent = (flags & PAGER_GET_NOCONTENT)!=0;", 0],
      ["  if( pPg->pPager && !noContent ){", 0],
      ["    /* pcache already contains an initialized copy */", 2],
      ["    pPager->aStat[PAGER_STAT_HIT]++;   /* 적중! */", 1],
      ["    return SQLITE_OK;", 0],
      ["  }else{     /* 새 페이지 — readDbPage로(미스) */", 0]
    ],
    caption: "적중이면 여기서 끝 — 미스면 다음 장 readDbPage로 내려간다."
  });
  s.addNotes("11장 그림의 분기 실체. pPg->pPager가 이미 채워져 있으면(=누가 읽은 적 있음) 그대로 반환. aStat은 적중/미스 카운터 — 진단의 기본.");
})();

(function () { // 14. 읽기 ③ readDbPage
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ③ readDbPage — 오프셋 계산과 ⑧로 하강", type: "T5 추적" });
  trace(s, {
    step: "3 / 4",
    stack: [
      ["getPageNormal()", "pager.c"],
      ["readDbPage()", "pager.c (static)", "cur"],
      ["sqlite3OsRead()", "os.c → ⑧ VFS (다음 장)"]
    ],
    file: "src/pager.c : readDbPage()",
    fs: 12,
    lines: [
      ["static int readDbPage(PgHdr *pPg){", 0],
      ["  Pager *pPager = pPg->pPager;", 0],
      ["  u32 iFrame = 0;    /* Frame of WAL containing pgno */", 0],
      ["  if( pagerUseWal(pPager) ){", 0],
      ["    rc = sqlite3WalFindFrame(pPager->pWal, pPg->pgno, &iFrame);", 0],
      ["  }", 0],
      ["  if( iFrame ){", 0],
      ["    rc = sqlite3WalReadFrame(...);        /* WAL — 30장 */", 2],
      ["  }else{", 0],
      ["    i64 iOffset = (pPg->pgno-1)*(i64)pPager->pageSize;", 1],
      ["    rc = sqlite3OsRead(pPager->fd, pPg->pData, pPager->pageSize, iOffset);", 1],
      ["    if( rc==SQLITE_IOERR_SHORT_READ ) rc = SQLITE_OK;", 0]
    ],
    caption: "(pgno−1)×페이지크기 — 10주 단면도의 오프셋 공식이 바로 이 한 줄. WAL이면 프레임에서 먼저(30장)."
  });
  s.addNotes("14줄. SHORT_READ 관대 처리는 '파일 끝 너머 읽기=빈 페이지'(새로 확장된 페이지). WAL 갈래는 30장에서 정식으로 — 여기선 존재만 표시.");
})();

(function () { // 15. 읽기 ④ sqlite3OsRead
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "읽기 ④ sqlite3OsRead — ⑦ 계층의 마지막 한 줄", type: "T5 추적" });
  trace(s, {
    step: "4 / 4",
    stack: [
      ["readDbPage()", "pager.c"],
      ["sqlite3OsRead()", "os.c", "cur"],
      ["id->pMethods->xRead()", "→ unixRead (⑧, 12주)"]
    ],
    file: "src/os.c : sqlite3OsRead()",
    fs: 13,
    lines: [
      ["int sqlite3OsRead(sqlite3_file *id, void *pBuf, int amt, i64 offset){", 0],
      ["  DO_OS_MALLOC_TEST(id);", 2],
      ["  return id->pMethods->xRead(id, pBuf, amt, offset);", 1],
      ["}", 0],
      ["/* os.c의 래퍼 가족: OsRead·OsWrite·OsLock·OsSync...", 2],
      ["   모두 같은 한 줄 패턴 — ⑧ 계층 전부가 이렇게 생겼다 */", 2]
    ],
    caption: "이중 포인터 pMethods->xRead — 여기까지가 ⑦, 여기서부터가 ⑧ (12주 본체)."
  });
  noteChip(s, M, 5.66, 8.33, "읽기 4단계 완주: PagerGet(관문) → getPageNormal(적중 분기) → readDbPage(오프셋) → OsRead(⑧ 위임).");
  s.addNotes("12주 오프닝의 재료: 'sqlite3OsRead의 끝'. pMethods는 파일마다 붙는 함수 포인터 테이블 — 미리 보여만 두고 12주에서 연다.");
})();

(function () { // 16. 3주 스택의 복권
  const s = newSlide();
  chrome(s, { kicker: "추적 — 읽기 경로", title: "3주 gdb 스택의 복권 — 한가운데 토막이 채워졌다", type: "T4 구조" });
  const frames = [
    ["sqlite3_step()", "vdbeapi.c", 0, "7주"],
    ["sqlite3VdbeExec()", "vdbe.c — OP_SeekRowid", 0, "7주"],
    ["sqlite3BtreeTableMoveto()", "btree.c", 0, "10주"],
    ["moveToRoot()", "btree.c — getAndInitPage", 0, "10주"],
    ["sqlite3PagerGet()", "pager.c", 1, "오늘 ①"],
    ["getPageNormal()", "pager.c — 적중 분기", 1, "오늘 ②"],
    ["readDbPage()", "pager.c — 오프셋 계산", 1, "오늘 ③"],
    ["sqlite3OsRead()", "os.c — 래퍼 한 줄", 1, "오늘 ④"],
    ["unixRead()", "os_unix.c — pread(2)", 2, "12주"]
  ];
  const bx = 1.55, bw4 = 7.0, fh2 = 0.5, fg2 = 0.085;
  frames.forEach(function (f, i) {
    const y = 1.5 + i * (fh2 + fg2);
    const st = f[2];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: bx, y: y, w: bw4, h: fh2, rectRadius: 0.05, fill: { color: st === 1 ? C.accSoft : (st === 2 ? C.tint : C.tint2) }, line: { color: st === 1 ? C.acc : C.lineC, width: st === 1 ? 1.2 : 0.7 } });
    s.addText(f[0], { x: bx + 0.18, y: y, w: 3.6, h: fh2, valign: "middle", fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(f[1], { x: bx + 3.7, y: y, w: 2.3, h: fh2, valign: "middle", fontSize: 10.5, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(f[3], { x: bx + bw4 - 0.85, y: y, w: 0.8, h: fh2, valign: "middle", align: "right", fontSize: 10.5, bold: st === 1, fontFace: KR, color: st === 1 ? C.acc : C.lmut, margin: 0 });
    if (i < frames.length - 1) arrowD(s, bx + 1.9, y + fh2 + 0.005, fg2 - 0.02);
  });
  card(s, 9.15, 1.5, 3.58, 4.95, C.tint, C.lineC);
  s.addText("3주 예언의 회수", { x: 9.35, y: 1.68, w: 3.2, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("3주 시연에서 unixRead\n바닥에서 올려다본 스택 —\n가운데 4프레임(pager 구간)이\n8주 동안 빈 칸으로 남아 있었다.\n\n오늘 그 토막이 전부 설명됐다.\n스택 깊이 = 계층 깊이(3주)의\n마지막 조각.", { x: 9.35, y: 2.04, w: 3.2, h: 3.4, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.3, margin: 0 });
  s.addText("12주: 맨 아래 unixRead를 열어 완성", { x: 9.35, y: 5.6, w: 3.2, h: 0.6, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("이 덱의 회수 서사 클라이맥스 중 하나. 3주 스택 캡처를 다시 띄워 주황 프레임을 짚어도 좋다. 아래 1프레임이 12주 예고.");
})();

// ============================================================ 쓰기·커밋 T5 (17~24)
(function () { // 17. 쓰기 ① sqlite3PagerWrite
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "쓰기 ① 관문 sqlite3PagerWrite()", type: "T5 추적" });
  trace(s, {
    step: "1 / 6",
    stack: [
      ["insertCell()", "btree.c — 10주 30장"],
      ["sqlite3PagerWrite()", "pager.c", "cur"],
      ["pager_write()", "pager.c (static) — 다음 장"]
    ],
    file: "src/pager.c : sqlite3PagerWrite()",
    fs: 12,
    lines: [
      ["int sqlite3PagerWrite(PgHdr *pPg){", 0],
      ["  Pager *pPager = pPg->pPager;", 0],
      ["  assert( pPager->eState>=PAGER_WRITER_LOCKED );", 0],
      ["  if( (pPg->flags & PGHDR_WRITEABLE)!=0", 1],
      ["   && pPager->dbSize>=pPg->pgno ){", 1],
      ["    if( pPager->nSavepoint ) return subjournalPageIfRequired(pPg);", 0],
      ["    return SQLITE_OK;    /* 원본 이미 저널에 — 통과 */", 1],
      ["  }else if( pPager->errCode ){", 0],
      ["    return pPager->errCode;", 0],
      ["  }else{", 0],
      ["    return pager_write(pPg);  /* 첫 수정 — 저널 기록하러 */", 0]
    ],
    caption: "aData를 고치기 전 반드시 지나야 하는 의식 — 10주 insertCell이 매 페이지마다 부르던 그 호출."
  });
  s.addNotes("10주 30장 발췌의 첫 줄이 바로 이 함수였다. WRITEABLE 비트(10장)가 켜져 있으면 두 번째부터 공짜 통과 — 저널 중복 기록 방지. 쓰기 6단계(17~21장+19장) 중 첫 번째.");
})();

(function () { // 18. 쓰기 ② pager_write
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "쓰기 ② pager_write — 원본을 저널에 \"먼저\"", type: "T5 추적" });
  trace(s, {
    step: "2 / 6",
    stack: [
      ["sqlite3PagerWrite()", "pager.c"],
      ["pager_write()", "pager.c (static)", "cur"],
      ["pagerAddPage…Journal()", "pager.c — 원본 기록"]
    ],
    file: "src/pager.c : pager_write()",
    fs: 12,
    lines: [
      ["static int pager_write(PgHdr *pPg){", 0],
      ["  if( pPager->eState==PAGER_WRITER_LOCKED ){", 0],
      ["    rc = pager_open_journal(pPager);  /* 저널 파일 연다 */", 1],
      ["  }", 0],
      ["  /* Mark the page that is about to be modified as dirty. */", 2],
      ["  sqlite3PcacheMakeDirty(pPg);", 1],
      ["  if( pPager->pInJournal!=0", 0],
      ["   && sqlite3BitvecTestNotNull(pPager->pInJournal, pPg->pgno)==0 ){", 0],
      ["    if( pPg->pgno<=pPager->dbOrigSize ){", 0],
      ["      rc = pagerAddPageToRollbackJournal(pPg);  /* 원본! */", 1],
      ["    }else{", 0],
      ["      pPg->flags |= PGHDR_NEED_SYNC; /* 파일 끝 새 페이지 */", 0]
    ],
    caption: "수정 전에 원본을 먼저 — 이 한 줄(pagerAddPageToRollbackJournal)이 ACID의 A 전부다."
  });
  s.addNotes("오늘의 가장 중요한 발췌. '쓰기 전에 옛 내용 복사'의 실체. 새 페이지(파일 끝 append)는 원본이 없으니 NEED_SYNC 플래그만 — 커밋 순서가 원본 없는 페이지를 보호한다(20장).");
})();

(function () { // 19. 쓰기 ③ 더티 리스트
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "쓰기 ③ 더티 리스트 — 커밋을 기다리는 명단", type: "T5 추적" });
  const y0 = 1.9;
  card(s, M, y0, 7.3, 1.5, C.tint2, C.lineC);
  s.addText("PCache.pDirty (pgno 오름차순)", { x: M + 0.2, y: y0 + 0.12, w: 6.9, h: 0.3, fontSize: 12.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  const chain = ["PgHdr#1 DIRTY", "PgHdr#2 DIRTY", "PgHdr#5 DIRTY"];
  let px = M + 0.2;
  chain.forEach(function (c, i) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: px, y: y0 + 0.52, w: 2.05, h: 0.7, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 1 } });
    s.addText(c, { x: px, y: y0 + 0.52, w: 2.05, h: 0.7, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
    if (i < 2) arrowR(s, px + 2.06, y0 + 0.86, 0.22);
    px += 2.28;
  });
  card(s, M, y0 + 1.7, 7.3, 1.0, C.tint, C.lineC);
  s.addText("pInJournal (Bitvec) — 페이지별 1비트: \"원본 이미 저널에 기록됨\"", { x: M + 0.2, y: y0 + 1.7, w: 6.9, h: 1.0, valign: "middle", fontSize: 12.5, fontFace: MONO, color: C.txt, margin: 0 });
  bullets(s, [
    "MakeDirty → pDirty 리스트 진입(PGHDR_DIRTY) — 수정은 메모리 버퍼에서만",
    "pInJournal 비트가 17장의 바이패스를 정당화한다 — 같은 페이지 두 번 저널 안 함",
    "디스크의 DB 파일은 커밋 순간까지 옛 모습 그대로 — 읽는 다른 연결은 옛 값을 본다(RESERVED의 여유)",
    "savepoint가 열려 있으면 서브저널(sjfd)에 추가 기록 — 중간 저장점으로 부분 롤백(36장)"
  ], 8.25, 1.9, 4.48, 4.5, { fs: 13, gap: 8 });
  s.addNotes("트랜잭션 = 메모리에서 조용히 진행 + 저널에만 흔적. '디스크가 옛 모습'이라는 사실이 7장 RESERVED 읽기 허용의 근거. 커밋(20장)이 이 명단을 소비한다.");
})();

(function () { // 20. 커밋 ① CommitPhaseOne
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "커밋 ① PhaseOne — 순서가 곧 안전", type: "T5 추적" });
  trace(s, {
    step: "4 / 6",
    stack: [
      ["sqlite3BtreeCommit()", "btree.c"],
      ["sqlite3PagerCommitPhaseOne()", "pager.c", "cur"],
      ["pager_write_pagelist()", "pager.c — 더티 목록 쓰기"]
    ],
    file: "src/pager.c : sqlite3PagerCommitPhaseOne() — 머리 주석",
    fs: 12.5,
    lines: [
      ["**   * The database file change-counter is updated,", 1],
      ["**   * the journal is synced (unless the atomic-write", 1],
      ["**     optimization is used),", 1],
      ["**   * all dirty pages are written to the database file,", 0],
      ["**   * the database file is truncated (if required), and", 0],
      ["**   * the database file synced.", 0],
      ["**", 0],
      ["** The only thing that remains to commit is to finalize", 2],
      ["** (delete, truncate or zero) the journal file.", 2],
      ["int sqlite3PagerCommitPhaseOne(", 0],
      ["  Pager *pPager, const char *zSuper, int noSync", 0]
    ],
    caption: "저널 sync → DB 쓰기 → DB sync — 이 순서를 어기면 커밋이 '반쪽'이 될 수 있다."
  });
  noteChip(s, M, 5.66, 8.33, "불변식 5(pager.c 머리 주석): \"DB 쓰기는 전부 저널 삭제보다 먼저 sync된다\" — 순서 자체가 보장이다.");
  s.addNotes("COMMIT이 걸리는 경로. 주석이 이미 순서를 문서화 — 발췌는 주석 그대로. sync의 물리적 의미(OS 버퍼 → 디스크)는 12주 fsync에서.");
})();

(function () { // 21. 커밋 ② CommitPhaseTwo
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "커밋 ② PhaseTwo — 커밋의 정의 = 저널 삭제", type: "T5 추적" });
  trace(s, {
    step: "5 / 6",
    stack: [
      ["sqlite3BtreeCommit()", "btree.c"],
      ["sqlite3PagerCommitPhaseTwo()", "pager.c", "cur"],
      ["pager_end_transaction()", "pager.c — 저널 처리·락 해제"]
    ],
    file: "src/pager.c : sqlite3PagerCommitPhaseTwo()",
    fs: 12.5,
    lines: [
      ["int sqlite3PagerCommitPhaseTwo(Pager *pPager){", 0],
      ["  int rc = SQLITE_OK;        /* Return code */", 0],
      ["  if( NEVER(pPager->errCode) ) return pPager->errCode;", 0],
      ["  pPager->iDataVersion++;", 0],
      ["  ...   /* exclusive+persist 최적화: 변경 없으면 no-op */", 2],
      ["  PAGERTRACE((\"COMMIT %d\\n\", PAGERID(pPager)));", 2],
      ["  rc = pager_end_transaction(pPager, pPager->setSuper, 1);", 1],
      ["  return pager_error(pPager, rc);", 0],
      ["}", 0],
      ["/* pager_end_transaction(): 저널 삭제(또는 헤더 0화·truncate)", 2],
      ["   + EXCLUSIVE 락 반환 + eState = READER 복귀 */", 2]
    ],
    caption: "저널이 사라지는 순간이 커밋이 완성되는 순간 — 놀랍게도 마지막 단계는 '파일 삭제'다."
  });
  s.addNotes("커밋의 마지막 행위가 unlink(2)라는 역설 — WAL(27장~)과 정확히 반대 방향. 이 대비가 22장 표와 24장을 통해 정리된다.");
})();

(function () { // 22. 크래시 시점별 결과표
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "크래시 시점별 결과표 — 어디서 죽느냐에 따라", type: "T4 구조" });
  const lw = [2.75, 1.85], lx = M, rw = [2.3, 1.55], rx = 6.55;
  s.addText("저널 모드 — 커밋 5단계 사이 크래시", { x: lx, y: 1.5, w: 5.9, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("WAL 모드 — 커밋 3시점 크래시", { x: rx, y: 1.5, w: 5.9, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  _ri = 0;
  const jrows = [
    ["① BEGIN 직후 (저널 없음)", "이전 상태", "DB에 아직 안 씀", 0],
    ["② 원본 저널 기록 중 (sync 전)", "이전 상태", "재생 — 불완전해도 원복", 0],
    ["③ 저널 sync 완료 직후", "이전 상태", "재생 — 원본이 저널에 온전", 0],
    ["④ DB 쓰기·DB sync 완료", "이전 상태!", "저널 살아 있으면 재생", 1],
    ["⑤ 저널 삭제 완료", "커 밋", "되돌릴 재료가 소멸", 2]
  ];
  jrows.forEach(function (r, i) {
    const y = 1.92 + i * 0.92;
    tableRow(s, y, [[r[0], 1, 12, 0], [r[1], 0, 12.5, 1, KR, r[2] === "커 밋" ? C.ok : (r[3] ? C.acc : C.txt)]], lw, lx, 0.82, r[3] === 2);
    s.addText(r[2], { x: lx + 0.12, y: y + 0.52, w: 5.38, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  const wrows = [
    ["A. 프레임 기록 중 (sync 전)", "이전 상태", "커밋 프레임 미완성 — 무효", 0],
    ["B. 커밋 프레임 sync 완료", "커 밋!", "프레임이 사실 — 체크포인트 전이라도", 1],
    ["C. 체크포인트 완료", "커 밋", "이미 DB 파일로 이동", 0]
  ];
  wrows.forEach(function (r, i) {
    const y = 1.92 + i * 1.22;
    tableRow(s, y, [[r[0], 1, 12, 0], [r[1], 0, 12.5, 1, KR, r[1].indexOf("커") === 0 ? C.ok : (r[3] ? C.acc : C.txt)]], rw, rx, 1.1, r[3] === 1);
    s.addText(r[2], { x: rx + 0.12, y: y + 0.62, w: 5.48, h: 0.4, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 6.5, 12.13, "시연(43장~) 예고: ②~④(저널·트랜잭션 중간 크래시)와 B(WAL·커밋 직후 크래시)를 직접 만들어 이 표와 대조한다.");
  s.addNotes("이 덱의 대표 표(부록 1 등록 자산). 강조점 2개: ④의 '이전 상태!'(DB sync했어도 저널 삭제 전이면 롤백)와 B의 '커밋!'(체크포인트 전이어도 커밋). 이 비대칭이 24장의 메시지.");
})();

(function () { // 23. 표 읽기 1
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "표 읽기 1 — 왜 어디서 나가도 \"이전 상태\"인가", type: "T2 개념" });
  bullets(s, [
    "저널의 내용 = 트랜잭션 시작 직전의 원본 페이지들 — PagerWrite가 수정 전에 기록해 둔 것(18장)",
    "pager.c 머리 주석 불변식 7: \"저널의 어떤 부분집합이 사라져도(비어 있어도), 재생 결과는 항상 트랜잭션 시작 상태와 논리적으로 동등\"",
    "즉 저널이 반쯤 썼거나 sync가 안 됐어도 — 재생의 결과는 언제나 '시작 직전' — ②③이 안전한 이유",
    "①은 DB에 쓴 것이 없으니 재생이 형식적인 확인에 그친다 — 그래서 결과가 같아 보인다"
  ], M, 1.75, 12.1, 2.9, { fs: 15, gap: 10 });
  card(s, M, 5.0, 12.13, 1.5, C.tint, C.lineC);
  s.addText("sync(fsync)의 역할", { x: M + 0.25, y: 5.14, w: 3, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("sync = OS 버퍼에서 디스크 플래터로 확정. sync 안 된 쓰기는 '없어도 되는' 쓰기로 취급된다 — 저널 sync(③)가 원본의 확정, DB sync(④)가 새 내용의 확정. 물리적 실체는 12주 시연에서 눈으로.", { x: M + 0.25, y: 5.46, w: 11.6, h: 0.95, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("불변식 7 인용은 원문 번역 요지 — 'logically equivalent'의 뜻(빈 페이지 내용은 달라도 됨)까지 구두로. sync는 아직 개념만 — 12주에서 실측.");
})();

(function () { // 24. 표 읽기 2
  const s = newSlide();
  chrome(s, { kicker: "추적 — 쓰기·커밋", title: "표 읽기 2 — 커밋의 정의는 \"표식 파일\"이 정한다", type: "T2 개념" });
  const cs2 = [
    ["저널 모드", "커밋 시점 = 저널 삭제 (⑤)", "DB sync가 끝났어도(④) 저널이 살아 있으면 재생되어 롤백 — '다 썼다'와 '커밋'은 다르다", 0],
    ["WAL 모드", "커밋 시점 = 커밋 프레임 sync (B)", "체크포인트 전(아직 DB에 안 옮김)이어도 -wal의 프레임이 사실 — 커밋은 이미 완성", 1]
  ];
  cs2.forEach(function (c, i) {
    const y = 1.75 + i * 1.9;
    card(s, M, y, 12.13, 1.72, c[3] ? C.accSoft : C.tint2, c[3] ? C.acc : C.lineC);
    s.addText(c[0], { x: M + 0.28, y: y + 0.16, w: 2.5, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: c[3] ? "7A4A05" : C.pri, margin: 0 });
    s.addText(c[1], { x: M + 2.9, y: y + 0.16, w: 9.0, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(c[2], { x: M + 2.9, y: y + 0.66, w: 9.0, h: 0.9, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  card(s, M, 5.7, 12.13, 1.0, C.ink, C.inkSoft);
  s.addText("저널은 파일의 '부재'가 커밋, WAL은 프레임의 '존재'가 커밋 — 정반대 방향의 표식.\n그래서 시연에서: 저널은 트랜잭션 중간에, WAL은 커밋 직후에 죽여 본다.", { x: M + 0.32, y: 5.7, w: 11.5, h: 1.0, fontSize: 13.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.25, margin: 0 });
  s.addNotes("이 덱의 핵심 대비. 계획서의 'DB sync 후·저널 삭제 전 → 커밋으로 간주'와 달리 실제 코드/불변식은 반대: 핫 저널이 살아 있으면 무조건 재생(불변식 5·7). 표(22장 ④행)를 소스 기준으로 교정한 슬라이드.");
})();

// ============================================================ 핫 저널 (25~26)
(function () { // 25. 핫 저널 판별
  const s = newSlide();
  chrome(s, { kicker: "추적 — 복구", title: "복구 ① 핫 저널 판별 — 재오픈의 첫 관문", type: "T5 추적" });
  trace(s, {
    stack: [
      ["sqlite3BtreeBeginTrans()", "btree.c — 첫 접근"],
      ["sqlite3PagerSharedLock()", "pager.c", "cur"],
      ["hasHotJournal()", "pager.c (static)"]
    ],
    file: "src/pager.c : sqlite3PagerSharedLock() — 진입부",
    fs: 12,
    lines: [
      ["int sqlite3PagerSharedLock(Pager *pPager){", 0],
      ["  if( !pagerUseWal(pPager) && pPager->eState==PAGER_OPEN ){", 0],
      ["    int bHotJournal = 1;   /* True if hot journal-file */", 0],
      ["    rc = pager_wait_on_lock(pPager, SHARED_LOCK);", 0],
      ["    /* If a journal file exists, and there is no RESERVED", 1],
      ["    ** lock on the database file, then it either needs to", 1],
      ["    ** be played back or deleted. */", 1],
      ["    if( pPager->eLock<=SHARED_LOCK ){", 0],
      ["      rc = hasHotJournal(pPager, &bHotJournal);", 0],
      ["    ...   /* bHotJournal이면 EXCLUSIVE 승격 후 재생 */", 2]
    ],
    caption: "읽기 락을 얻자마자 저널부터 검사 — 46장 시연에서 '-journal 사라짐'의 순간이 여기다."
  });
  bullets(s, [
    "hasHotJournal의 질문 셋: ① -journal 파일이 존재하나 ② 다른 연결이 RESERVED를 안 잡았나 ③ 첫 바이트가 0이 아닌가",
    "RESERVED 검사가 핵심: 살아 있는 쓰기 연결의 저널은 '핫'이 아니다 — 죽은 프로세스의 유물만 재생",
    "첫 바이트 0 = 이미 무효화된 저널(PERSIST 모드의 '커밋' 표식)"
  ], M, 5.64, 12.1, 1.35, { fs: 13, gap: 7 });
  s.addNotes("재오픈 즉시 실행되는 복구 입구. os_unix.c의 xCheckReservedLock이 실제 검사 — 12주 연결. PERSIST 모드와 만나는 부분은 38장.");
})();

(function () { // 26. pager_playback
  const s = newSlide();
  chrome(s, { kicker: "추적 — 복구", title: "복구 ② pager_playback — 되돌리기 테이프 재생", type: "T5 추적" });
  trace(s, {
    stack: [
      ["sqlite3PagerSharedLock()", "pager.c — 25장"],
      ["pager_playback()", "pager.c (static)", "cur"],
      ["pager_playback_one_page()", "pager.c — 원본 되찍기"]
    ],
    file: "src/pager.c : pager_playback()",
    fs: 12,
    lines: [
      ["static int pager_playback(Pager *pPager, int isHot){", 0],
      ["  /* Read the super-journal name from the journal, if", 2],
      ["  ** present.  If the file is not present on disk, then", 2],
      ["  ** the journal is not hot and is not played back. */", 2],
      ["  rc = readSuperJournal(pPager->jfd, ...&zSuper);", 0],
      ["  while( 1 ){", 1],
      ["    /* Read the next journal header... If there are not", 2],
      ["    ** enough bytes left, or it is corrupted, then a process", 2],
      ["    ** must have failed — nothing more needs to be rolled", 2],
      ["    ** back. */", 2],
      ["    rc = readJournalHdr(pPager, isHot, szJ, &nRec, &mxPg);", 1],
      ["    ...  /* 이어서 페이지 원본을 DB에 되찍는다 */", 1]
    ],
    caption: "저널 헤더 → 원본 페이지 순으로 DB에 되돌려 찍고, 끝나면 저널 삭제 + 파일 truncate(mxPg) — '저널 = 되돌리기 테이프'."
  });
  s.addNotes("재생 후 mxPg로 truncate — 트랜잭션 중 늘어난 페이지도 원상복구(불변식 8). 불완전한 저널 끝(바이트 부족)=쓰다 죽은 자리=거기까지만 복구. 시연 46장의 count=1이 이 함수의 결과.");
})();

// ============================================================ WAL (27~34)
(function () { // 27. WAL로 전환
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "WAL로 전환 — \"쓰기를 DB가 아닌 -wal에\"", type: "T2 개념" });
  const y0 = 2.0;
  card(s, M, y0, 5.9, 2.9, C.tint2, C.lineC);
  s.addText("롤백 저널 (지금까지)", { x: M + 0.2, y: y0 + 0.14, w: 5.5, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const jflow = [["쓰기", "DB에 곧장"], ["옛 내용", "-journal에"], ["커밋", "저널 삭제"]];
  jflow.forEach(function (f, i) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 0.25 + i * 1.85, y: y0 + 0.6, w: 1.6, h: 1.0, rectRadius: 0.05, fill: { color: i === 2 ? C.accSoft : C.tint }, line: { color: i === 2 ? C.acc : C.lineC, width: 0.8 } });
    s.addText(f[0] + "\n" + f[1], { x: M + 0.25 + i * 1.85, y: y0 + 0.6, w: 1.6, h: 1.0, align: "center", valign: "middle", fontSize: 11, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < 2) arrowR(s, M + 0.25 + i * 1.85 + 1.61, y0 + 1.1, 0.23);
  });
  s.addText("DB 파일에 직접 쓰고 — 위험할 때 되돌릴 재료만 따로 보관", { x: M + 0.25, y: y0 + 1.85, w: 5.4, h: 0.85, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  card(s, 6.85, y0, 5.9, 2.9, C.accSoft, C.acc);
  s.addText("WAL (Write-Ahead Log)", { x: 7.05, y: y0 + 0.14, w: 5.5, h: 0.32, fontSize: 13.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  const wflow = [["쓰기", "-wal에 추가"], ["커밋", "프레임 sync"], ["나중에", "DB로 체크포인트"]];
  wflow.forEach(function (f, i) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 7.1 + i * 1.85, y: y0 + 0.6, w: 1.6, h: 1.0, rectRadius: 0.05, fill: { color: C.tint }, line: { color: C.acc, width: 0.8 } });
    s.addText(f[0] + "\n" + f[1], { x: 7.1 + i * 1.85, y: y0 + 0.6, w: 1.6, h: 1.0, align: "center", valign: "middle", fontSize: 11, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < 2) arrowR(s, 7.1 + i * 1.85 + 1.61, y0 + 1.1, 0.23);
  });
  s.addText("새 내용을 별도 파일에 쌓고 — 한가할 때 DB로 옮긴다 (write-ahead)", { x: 7.1, y: y0 + 1.85, w: 5.4, h: 0.85, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  bullets(s, [
    "전환 한 줄: PRAGMA journal_mode=WAL; — Pager.journalMode 값 하나가 갈림길(9장)",
    "읽기는 이제 'DB + -wal 병합 뷰' — 최신 프레임이 이긴다(14장·30장)",
    "같은 페이지를 여러 프레임에 쓸 수 있다 — 마지막 것만 사실: 그걸 찾는 색인이 wal-index(다음 장)"
  ], M, 5.15, 12.1, 1.7, { fs: 13.5, gap: 7 });
  s.addNotes("write-ahead = '쓰기 전에 로그를 먼저'라는 데이터베이스 일반 개념의 SQLite 구현. 저널이 '옛것 보관'이면 WAL은 '새것 적립' — 53장 3문장의 1·2번.");
})();

(function () { // 28. WAL 프레임 포맷
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "WAL 프레임 포맷 — 24바이트 헤더 + 페이지", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 6.9, h: 3.7, file: "src/wal.c : 머리 주석 — WAL FILE FORMAT", fs: 12,
    lines: [
      ["** The WAL header is 32 bytes in size and consists of", 0],
      ["** the following eight big-endian 32-bit unsigned", 0],
      ["** integer values:  0: Magic (0x377f0682/83)", 0],
      ["**   4: File format version (3007000)", 2],
      ["**   8: Database page size · 12: Checkpoint seq", 2],
      ["**  16: Salt-1 · 20: Salt-2 · 24/28: Checksum-1/2", 2],
      ["** Each frame consists of a 24-byte frame-header", 1],
      ["** followed by <page-size> bytes of page data.", 1],
      ["** The frame-header is six big-endian 32-bit ints:", 1],
      ["**     0: Page number.", 0],
      ["**     4: For commit records, the size of the database", 0],
      ["**        image in pages after the commit. Others: 0.", 0]
    ],
    caption: "wal.c 머리 주석 — 포맷 문서가 곧 주석. 실측 -wal 4,152B = 32 + (24+4,096) — 프레임 1개."
  });
  const fx = 7.75, fw = 4.98;
  card(s, fx, 1.5, fw, 2.5, C.tint2, C.lineC);
  s.addText("-wal 파일의 모습", { x: fx + 0.2, y: 1.62, w: fw - 0.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: fx + 0.2, y: 2.0, w: 1.05, h: 1.7, rectRadius: 0.04, fill: { color: C.tint }, line: { color: C.lineC, width: 0.8 } });
  s.addText("WAL\n헤더\n32B", { x: fx + 0.2, y: 2.0, w: 1.05, h: 1.7, align: "center", valign: "middle", fontSize: 11, bold: true, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: fx + 1.45, y: 2.0, w: 0.95, h: 1.7, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 1 } });
  s.addText("프레임\n헤더\n24B", { x: fx + 1.45, y: 2.0, w: 0.95, h: 1.7, align: "center", valign: "middle", fontSize: 11, bold: true, fontFace: MONO, color: "7A4A05", lineSpacingMultiple: 1.15, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: fx + 2.6, y: 2.0, w: 2.1, h: 1.7, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 1 } });
  s.addText("페이지 데이터\n4,096B", { x: fx + 2.6, y: 2.0, w: 2.1, h: 1.7, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
  card(s, fx, 4.2, fw, 1.0, C.tint, C.lineC);
  s.addText("프레임 헤더 6칸 × 4B: 페이지번호 | 커밋크기 | salt-1 | salt-2 | cksum-1 | cksum-2", { x: fx + 0.18, y: 4.2, w: fw - 0.36, h: 1.0, valign: "middle", fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  noteChip(s, fx, 5.4, fw, "커밋크기 ≠ 0인 프레임 = 커밋 경계(22장 B행의 실체)");
  s.addNotes("주석은 원문 축약 인용(들여쓰기 유지). 4,152 실측과 정확히 일치 — 시연 47장에서 이 숫자를 다시 보게 된다. salt는 '체크포인트 이전 세대 프레임' 판별용.");
})();

(function () { // 29. wal-index (-shm)
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "wal-index (-shm) — \"이 페이지의 최신 프레임은?\"", type: "T4 구조" });
  codeCard(s, {
    x: M, y: 1.5, w: 6.4, h: 2.95, file: "src/wal.c : 머리 주석 — WAL-INDEX FORMAT", fs: 11.5,
    lines: [
      ["** In the default unix and windows implementation, the", 0],
      ["** wal-index is a mmapped file whose name is the database", 0],
      ["** name with a \"-shm\" suffix added. For that reason,", 1],
      ["** the wal-index is sometimes called the \"shm\" file.", 0],
      ["** The purpose of the wal-index is to answer this", 1],
      ["** question quickly: Given a page number P and a max", 1],
      ["** frame index M, return the index of the last frame", 0],
      ["** in the wal before M for page P ... or return NULL.", 0],
      ["** The wal-index header contains the total number of", 0],
      ["** frames within the WAL in the mxFrame field.", 0]
    ],
    caption: "\"페이지 P의, M 이전 마지막 프레임은?\" — 이 색인이 -shm의 전부다."
  });
  const ix = 7.25, iw = 5.48;
  card(s, ix, 1.5, iw, 3.3, C.tint2, C.lineC);
  s.addText("해시 테이블: 페이지번호 → 프레임번호", { x: ix + 0.2, y: 1.64, w: iw - 0.4, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const pairs = [["pgno 2", "frame 1"], ["pgno 1", "frame 2"], ["pgno 5", "frame 9"], ["...", "..."]];
  pairs.forEach(function (pr, i) {
    const y2 = 2.05 + i * 0.58;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: ix + 0.35, y: y2, w: 2.0, h: 0.48, rectRadius: 0.04, fill: { color: C.tint }, line: { color: C.lineC, width: 0.7 } });
    s.addText(pr[0], { x: ix + 0.35, y: y2, w: 2.0, h: 0.48, align: "center", valign: "middle", fontSize: 12, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText("→", { x: ix + 2.4, y: y2, w: 0.5, h: 0.48, align: "center", valign: "middle", fontSize: 13, bold: true, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: ix + 2.95, y: y2, w: 2.0, h: 0.48, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.8 } });
    s.addText(pr[1], { x: ix + 2.95, y: y2, w: 2.0, h: 0.48, align: "center", valign: "middle", fontSize: 12, bold: true, fontFace: MONO, color: "7A4A05", margin: 0 });
  });
  s.addText("헤더: mxFrame(유효 프레임 수) 등", { x: ix + 0.35, y: 4.45, w: 4.8, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.mut, margin: 0 });
  bullets(s, [
    "shm = 공유 메모리 매핑 — 모든 연결이 같은 색인을 본다. 네트워크 파일 시스템에서 WAL이 안 되는 이유",
    "transient: 크래시 후 -wal에서 다시 지을 수 있다 — 사실은 언제나 -wal에만 있다",
    "네이티브 바이트 순서를 쓴다 — DB·-wal(빅엔디안)과 달라도 되는 이유가 '어차피 재구축'"
  ], M, 5.0, 12.1, 1.85, { fs: 13.5, gap: 7 });
  s.addNotes("실측 -shm 32,768B(32KB) = wal-index 기본 할당(해시 블록 단위). '색인은 재구축 가능, 로그가 진실' 구조가 WAL 복구 설계의 핵심.");
})();

(function () { // 30. sqlite3WalFindFrame
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "sqlite3WalFindFrame — 색인을 뒤져 최신 프레임", type: "T5 추적" });
  trace(s, {
    stack: [
      ["readDbPage()", "pager.c — 14장"],
      ["sqlite3WalFindFrame()", "wal.c", "cur"],
      ["walFindFrame()", "wal.c (static) — 해시 검색"]
    ],
    file: "src/wal.c : walFindFrame()",
    fs: 12,
    lines: [
      ["static int walFindFrame(Wal *pWal, Pgno pgno, u32 *piRead){", 0],
      ["  u32 iRead = 0;               /* WAL frame to return */", 0],
      ["  u32 iLast = pWal->hdr.mxFrame; /* Last page for reader */", 1],
      ["  iMinHash = walFramePage(pWal->minFrame);", 0],
      ["  for(iHash=walFramePage(iLast); iHash>=iMinHash; iHash--){", 0],
      ["    ...   /* 해시 테이블 iHash를 가져온다 */", 2],
      ["    while( (iH = AtomicLoad(&sLoc.aHash[iKey]))!=0 ){", 0],
      ["      u32 iFrame = iH + sLoc.iZero;", 0],
      ["      if( iFrame<=iLast && iFrame>=pWal->minFrame", 1],
      ["       && sLoc.aPgno[(iH-1)&(HASHTABLE_NPAGE-1)]==pgno ){", 0],
      ["        iRead = iFrame;    /* 더 최신 것으로 갱신 */", 1]
    ],
    caption: "29장 그림의 질문을 실제로 답하는 루프 — iFrame<=iLast(스냅샷 경계) 조건이 다음 장의 열쇠."
  });
  s.addNotes("14장 readDbPage의 WAL 갈래가 부르는 함수(래퍼 sqlite3WalFindFrame이 SEH 예외 처리 후 이 본체 호출). 조건 3개: 페이지 일치·내 스냅샷 이내·minFrame 이상. AtomicLoad — 다른 프로세스가 색인을 동시에 쓰는 세계.");
})();

(function () { // 31. 읽기 스냅샷 mxFrame
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "읽기 스냅샷 = mxFrame — 동시 읽기의 비밀", type: "T2 개념" });
  const ty = 2.3, tw = 11.0, tx = 1.15;
  card(s, tx, ty, tw, 1.15, C.tint2, C.lineC);
  s.addText("프레임 1  2  3  4  5  |  6  7 (내가 시작한 뒤 남이 커밋)", { x: tx + 0.2, y: ty + 0.1, w: tw - 0.4, h: 0.4, fontSize: 13, fontFace: MONO, color: C.mut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: tx + 0.2, y: ty + 0.55, w: 5.15, h: 0.42, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 1 } });
  s.addText("내 읽기가 보는 세계 (mxFrame = 5)", { x: tx + 0.3, y: ty + 0.55, w: 4.9, h: 0.42, valign: "middle", fontSize: 12, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: tx + 5.5, y: ty + 0.55, w: 5.3, h: 0.42, rectRadius: 0.04, fill: { color: C.light }, line: { color: C.lineC, width: 0.7 } });
  s.addText("보이지 않는다 — 나의 스냅샷 밖", { x: tx + 5.6, y: ty + 0.55, w: 5.1, h: 0.42, valign: "middle", fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  bullets(s, [
    "읽기 트랜잭션이 시작될 때의 mxFrame이 내 세계의 끝 — 그 뒤로 붙는 프레임은 쿼리가 끝날 때까지 안 보인다",
    "walFindFrame의 iFrame<=iLast 조건(30장)이 바로 이것 — 코드로 구현된 일관된 스냅샷",
    "격리성(I): 내가 읽는 도중 남의 커밋이 결과를 흔들지 않는다 — WAL에서 읽기와 쓰기가 진짜로 나란히 돈다",
    "대가: 내 스냅샷이 사는 동안 체크포인트가 내 프레임을 못 지운다 — WAL이 커지는 원리(59장)"
  ], M, 3.9, 12.1, 2.5, { fs: 14, gap: 8 });
  s.addNotes("I(isolation)의 WAL식 구현. readLock 슬롯(0..N)이 스냅샷을 유지 — 60장에서 락 지도로. '긴 SELECT가 -wal을 못 줄게 한다'는 실무 FAQ의 원리.");
})();

(function () { // 32. 체크포인트
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "체크포인트 — -wal을 DB로 옮기고 되감기", type: "T5 추적" });
  trace(s, {
    stack: [
      ["sqlite3PagerCommitPhaseOne()", "pager.c — WAL 갈래"],
      ["sqlite3WalFrames()", "wal.c — 프레임追加"],
      ["sqlite3WalCheckpoint()", "wal.c", "cur"]
    ],
    file: "src/wal.c : sqlite3WalCheckpoint()",
    fs: 12,
    lines: [
      ["/* Implements sqlite3_wal_checkpoint() and friends.", 2],
      ["** Obtain a CHECKPOINT lock, backfill WAL into the database.", 1],
      ["*/", 0],
      ["int sqlite3WalCheckpoint(", 0],
      ["  Wal *pWal, sqlite3 *db,", 0],
      ["  int eMode,      /* PASSIVE, FULL, RESTART, or TRUNCATE */", 1],
      ["  ...", 2],
      ["){", 0],
      ["  /* All calls obtain an exclusive CHECKPOINT lock on the DB file. */", 0],
      ["  ...   /* 백필: 프레임 → DB 복사 → DB sync → wal 리셋 */", 2],
      ["}", 0]
    ],
    caption: "백필(backfill) — 쌓아 둔 새 내용을 DB로 정산. 이 순간만 WAL도 DB 파일에 쓴다."
  });
  bullets(s, [
    "자동: wal_autocheckpoint(기본 1,000페이지) — 커밋마다 임계값 검사",
    "수동: PRAGMA wal_checkpoint(PASSIVE|FULL|RESTART|TRUNCATE)",
    "리더가 있으면 프레임 일부만 옮기고 멈춘다(PASSIVE) — 31장 슬롯과 타협",
    "마지막 연결이 닫힐 때도 실행 — 시연에서 -wal이 사라진 이유(48장)"
  ], M, 5.64, 12.1, 1.4, { fs: 12.5, gap: 6 });
  s.addNotes("체크포인트조차 읽기를 막지 않는다(PASSIVE) — WAL의 동시성 약속 유지. 백필 후 mxFrame=0으로 리셋, 같은 -wal 파일을 재사용(순환 로그). salt 증가로 옛 프레임 구분.");
})();

(function () { // 33. 저널 vs WAL 비교표
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "저널 vs WAL — 비교표", type: "T4 구조" });
  const widths = [2.55, 4.7, 4.7], x0 = M;
  _ri = 0;
  s.addText("항목", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("롤백 저널 (기본)", { x: x0 + 2.63, y: 1.5, w: widths[1], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("WAL", { x: x0 + 7.41, y: 1.5, w: widths[2], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const rows = [
    [["쓰기 대상", 1, 12.5, 1], ["DB 파일에 곧장 (+옛 내용 -journal)", 1, 12], ["-wal에 추가 (DB는 그대로)", 1, 12], 0],
    [["커밋의 정의", 1, 12.5, 0], ["저널 삭제 (PhaseTwo)", 1, 12], ["커밋 프레임 sync", 1, 12], 1],
    [["fsync / 커밋(기본값)", 1, 12.5, 0], ["2회 — 저널 sync + DB sync", 1, 12], ["1회 — -wal sync (+체크포인트 시 DB sync)", 1, 12], 0],
    [["읽기-쓰기 동시", 1, 12.5, 0], ["커밋 순간(EXCLUSIVE) 읽기 잠깐 차단", 1, 12], ["커밋 중에도 읽기 계속 (스냅샷)", 1, 12], 1],
    [["파일 수", 1, 12.5, 0], ["DB (+-journal, 트랜잭션 중만)", 1, 12], ["DB + -wal + -shm (상시)", 1, 12], 0],
    [["크래시 복구", 1, 12.5, 0], ["핫 저널 재생 (26장)", 1, 12], ["-wal 재구축·체크섬 검증 (29장)", 1, 12], 0]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.7, r.slice(0, 3), widths, x0, 0.62, r[3]);
  });
  noteChip(s, M, 6.2, 12.13, "기억할 대비 하나: 저널은 \"옛것을 복사해 두고 되돌릴 준비\", WAL은 \"새것을 쌓아 두고 나중에 정산\" — 같은 안전, 반대 방향.");
  s.addNotes("계획서 지시 3항(동시성·fsync·파일 수)+α. fsync 횟수는 기본 synchronous=FULL 기준 대략값 — 다음 장에서 정확히. 커밋의 정의 행이 24장 연결.");
})();

(function () { // 34. 커밋 1회의 fsync 수
  const s = newSlide();
  chrome(s, { kicker: "변형 — WAL", title: "커밋 한 번의 fsync 수 — 세어 보기 예고", type: "T2 개념" });
  const rows2 = [
    ["롤백 저널 · synchronous=FULL", "저널 sync 1 + DB sync 1 = 2회", C.tint2, C.lineC],
    ["WAL · synchronous=FULL", "-wal sync 1회 (+체크포인트 시 DB sync)", C.accSoft, C.acc],
    ["WAL · synchronous=NORMAL", "커밋 시 sync 0 — 체크섬으로 크래시 복구 가능", C.tint2, C.lineC]
  ];
  rows2.forEach(function (r, i) {
    const y = 1.8 + i * 1.0;
    card(s, M, y, 12.13, 0.86, r[2], r[3]);
    s.addText(r[0], { x: M + 0.25, y: y, w: 4.8, h: 0.86, valign: "middle", fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(r[1], { x: M + 5.2, y: y, w: 6.7, h: 0.86, valign: "middle", fontSize: 13.5, fontFace: MONO, color: C.mut, margin: 0 });
  });
  bullets(s, [
    "fsync는 커밋 비용의 대부분 — 디스크 회전까지 기다리는 유일한 순간(12주 unixSync)",
    "WAL이 큰 트랜잭션·많은 커밋에서 유리한 첫 이유가 여기 — 같은 안전을 sync 1회로",
    "12주 시연 예고: vfstrace로 xSync 호출을 grep -c — 오늘의 숫자를 직접 확인한다",
    "정직한 각주: 횟수는 설정(35장)·섹터 크기·최적화에 따라 달라진다 — '기본 설정 대략값'"
  ], M, 5.0, 12.1, 1.9, { fs: 13.5, gap: 8 });
  s.addNotes("12주 관찰 ②(COMMIT의 xSync 카운트)와 직결. NORMAL이 위험해 보이지만 WAL에서는 안전 — 최근 커밋만 잃고 파일은 무결(체크섬). 저널 모드 NORMAL은 다른 의미라는 점 구두 보충.");
})();

// ============================================================ 예비·심화 1 (35~42)
(function () { // 35. PRAGMA synchronous
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — PRAGMA synchronous: 안전-속도 다이얼", type: "T2 개념" });
  const lv = [
    ["OFF (0)", "sync 생략 — 커밋이 OS 버퍼에서 끝\n가장 빠름, 정전 위험 최대", 0],
    ["NORMAL (1)", "필수 지점만 sync\nWAL: 커밋 sync 생략 가능(직전 커밋만 잃음)", 1],
    ["FULL (2)", "모든 약속 지점 sync — 기본값\n정전이 나도 커밋된 것은 무조건 생존", 0]
  ];
  lv.forEach(function (l, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 2.5, l[2] ? C.accSoft : C.tint2, l[2] ? C.acc : C.lineC);
    s.addText(l[0], { x: x + 0.24, y: 2.0, w: w - 0.48, h: 0.42, fontSize: 17, bold: true, fontFace: MONO, color: l[2] ? "7A4A05" : C.pri, margin: 0 });
    s.addText(l[1], { x: x + 0.24, y: 2.52, w: w - 0.48, h: 1.6, fontSize: 12.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.28, margin: 0 });
  });
  bullets(s, [
    "Pager의 syncFlags·fullSync·extraSync 비트(9장 struct)가 이 프라그마의 착지점",
    "pager.c 머리 주석: \"synchronous=OFF면 페이지는 쓰는 순간 sync된 것으로 간주\" — 불변식 서술 자체가 다이얼을 전제",
    "28장 salt·체크섬이 NORMAL을 가능하게 하는 장치 — 옛 세대·불완전 프레임 판별"
  ], M, 4.65, 12.1, 1.9, { fs: 13.5, gap: 8 });
  s.addNotes("EXTRA(3)도 있음(저널 삭제 후 디렉터리까지 sync). OFF로도 '앱 크래시'엔 안전 — 프로세스 죽음은 OS 버퍼와 무관. '정전'과 '크래시' 구분이 이 프라그마의 언어.");
})();

(function () { // 36. savepoint
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — SAVEPOINT: 트랜잭션 안의 트랜잭션", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.5, w: 7.4, h: 2.9, file: "src/pager.c : struct Pager — 저장점 필드", fs: 12.5,
    lines: [
      ["  sqlite3_backup *pBackup;    /* ongoing backups */", 2],
      ["  PagerSavepoint *aSavepoint; /* Array of active savepoints */", 1],
      ["  int nSavepoint;             /* # elements in aSavepoint[] */", 1],
      ["  u32 nSubRec;                /* Number of records in sub-journal */", 0],
      ["  ...", 2],
      ["/* SAVEPOINT s;  →  배열에 현재 크기·저널 오프셋 기록", 2],
      ["   ROLLBACK TO s;  →  그 지점 이후 페이지만 서브저널에서 원복 */", 2]
    ],
    caption: "서브저널(sjfd)이 부분 롤백의 재료 — 17장 subjournalPageIfRequired의 정체."
  });
  termCard(s, {
    x: 8.25, y: 1.5, w: 4.48, h: 2.9, title: "SQL — 3단 저장점", fs: 12,
    lines: [
      ["BEGIN;", 0],
      ["SAVEPOINT s1;  INSERT ...;", 0],
      ["SAVEPOINT s2;  DELETE ...;", 0],
      ["ROLLBACK TO s1;   -- s2 포함 폐기", 0],
      ["COMMIT;           -- s1 직후만 남음", 0]
    ]
  });
  bullets(s, [
    "구현은 놀랍게도 단순: 저장점 = (dbSize, 저널 오프셋) 스냅샷 배열 — 스택처럼 쌓이고 거기서 pop",
    "부분 롤백도 원리는 같다 — 고치기 전 원본을(이번엔 서브저널에) 남겨 둔다",
    "sqlite3BtreeSavepoint가 B-Tree 커서 위치까지 함께 복원 — 페이지뿐 아니라 위치도 롤백"
  ], M, 5.0, 12.1, 1.9, { fs: 13.5, gap: 8 });
  s.addNotes("SAVEPOINT가 공백 문제로 파서(5주)에도 나왔던 키워드 — 실체는 Pager의 배열 하나. 같은 아이디어(원본 보존)의 재귀적 적용이라는 점이 포인트.");
})();

(function () { // 37. 슈퍼저널
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 슈퍼저널: ATTACH로 묶은 다중 DB의 원자성", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.55, w: 7.6, h: 2.15, file: "src/pager.h : 슈퍼저널 예약 페이지", fs: 12.5,
    lines: [
      ["/* Page number PAGER_SJ_PGNO is never used in an SQLite database.", 2],
      ["** It is used in the journal to signify that the remainder of the", 2],
      ["** journal file is devoted to storing a super-journal name - there", 2],
      ["** are no more pages to roll back. */", 2],
      ["#define PAGER_SJ_PGNO(x)          ((x)->lckPgno)", 1]
    ],
    caption: "저널의 '마지막 페이지'는 슈퍼저널 이름을 싣는 특수 레코드."
  });
  bullets(s, [
    "ATTACH로 여러 DB 파일을 하나의 트랜잭션으로 쓰면 — 각자의 -journal + 별도 파일 슈퍼저널",
    "커밋: 저널들 sync → 슈퍼저널에 DB 파일 이름들 기록 + sync → DB들 쓰기·sync → 슈퍼저널 삭제 → 저널들 삭제",
    "판정 논리: 슈퍼저널 파일이 존재하면 = 어떤 다중 커밋이 완결 안 됨 → 재생 (26장 readSuperJournal이 검사하던 것)",
    "불변식 6: \"DB 쓰기는 슈퍼저널 삭제보다 먼저 sync\" — 20장 불변식 5의 다중 파일 판"
  ], 8.45, 1.75, 4.28, 4.3, { fs: 12.5, gap: 8 });
  noteChip(s, M, 4.15, 7.6, "단일 파일의 원자성을 다중 파일로 확장하는 장치 — 본질은 '삭제가 커밋' 원칙의 이중 적용.");
  s.addNotes("lckPgno = 락 페이지 직후 번호(파일에서 실제로 안 쓰는 페이지)를 특수 레코드 표지로 재활용. 26장 readSuperJournal의 존재 이유가 여기서 완결.");
})();

(function () { // 38. journal_mode 6종
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — journal_mode 6종: 커밋 마무리 방식의 차이", type: "T4 구조" });
  const widths = [1.95, 4.05, 6.0], x0 = M;
  _ri = 0;
  s.addText("모드", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("커밋 시 저널 처리", { x: x0 + 2.03, y: 1.5, w: widths[1], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("특징", { x: x0 + 6.16, y: 1.5, w: widths[2], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const rows = [
    [["DELETE (기본)", 0, 12, 1, MONO, C.acc], ["파일 삭제", 1, 12], ["지금까지 본 표준 — unlink(2)가 커밋", 1, 12], 1],
    [["TRUNCATE", 0, 12, 0, MONO], ["0바이트로 자름", 1, 12], ["삭제와 동일 효과, 메타데이터 I/O 절약", 1, 12], 0],
    [["PERSIST", 0, 12, 0, MONO], ["헤더만 0으로", 1, 12], ["파일 재생성 비용 회피 — '핫' 판정의 반대 표식", 1, 12], 0],
    [["MEMORY", 0, 12, 0, MONO], ["(저널이 메모리)", 1, 12], ["앱 크래시엔 안전, 정전엔 취약 — rollback journal 없음", 1, 12], 0],
    [["WAL", 0, 12, 1, MONO, C.acc], ["(저널 개념 자체가 다름)", 1, 12], ["27장~ — write-ahead log", 1, 12], 1],
    [["OFF", 0, 12, 0, MONO], ["없음", 1, 12], ["롤백 불가 — A·D 포기, 속도만", 1, 12], 0]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.66, r.slice(0, 3), widths, x0, 0.58, r[3]);
  });
  s.addNotes("PAGER_JOURNALMODE_* 6종(pager.h) — Pager.journalMode(9장)의 값들. DELETE·TRUNCATE·PERSIST의 차이는 '저널 무효화를 어떻게 표시하나'뿐 — 표식 파일 관점에서 보면 전부 같은 원리.");
})();

(function () { // 39. pcache1 심화
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — pcache1 내부: Fetch의 3단 여정", type: "T5 추적" });
  trace(s, {
    stack: [
      ["getPageNormal()", "pager.c — 13장"],
      ["sqlite3PcacheFetch()", "pcache.c", "cur"],
      ["pcache1Fetch()", "pcache1.c — 해시 조회"]
    ],
    file: "src/pager.c : getPageNormal() — 3단 호출",
    fs: 12,
    lines: [
      ["  pBase = sqlite3PcacheFetch(pPager->pPCache, pgno, 3);", 1],
      ["  if( pBase==0 ){              /* 캐시가 못 찾았다 */", 0],
      ["    rc = sqlite3PcacheFetchStress(pPager->pPCache, pgno,", 0],
      ["                            &pBase);   /* 자리 확보 — LRU 교체 */", 1],
      ["    if( rc!=SQLITE_OK ) goto pager_acquire_err;", 0],
      ["    if( pBase==0 ){", 0],
      ["      rc = SQLITE_NOMEM_BKPT;   /* 새로 만들 공간도 없음 */", 0],
      ["      goto pager_acquire_err;", 0],
      ["    }", 0],
      ["  }", 0],
      ["  pPg = *ppPage = sqlite3PcacheFetchFinish(...);", 1],
      ["        /* PgHdr 껍데기 붙이기 — 이제 초기화만 남음(13장 분기) */", 2]
    ],
    caption: "Fetch(찾기) → FetchStress(자리 만들기) → FetchFinish(껍데기 씌우기) — 캐시 계층의 3단 콜백."
  });
  s.addNotes("pcache.c가 인터페이스, pcache1.c가 구현(11장)의 실제 호출 모양. FetchStress 안에서 LRU 희생자 선정·전역 풀에서 회수가 일어난다. 이름이 'stress'인 이유 — 캐시 압박 구간.");
})();

(function () { // 40. Pager 상태머신
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — Pager 상태 머신: eState의 6상태", type: "T4 구조" });
  codeCard(s, {
    x: M, y: 1.55, w: 5.6, h: 2.9, file: "src/pager.c : eState 상수", fs: 12.5,
    lines: [
      ["#define PAGER_OPEN              0", 0],
      ["#define PAGER_READER            1", 0],
      ["#define PAGER_WRITER_LOCKED     2", 1],
      ["#define PAGER_WRITER_CACHEMOD   3", 1],
      ["#define PAGER_WRITER_DBMOD      4", 1],
      ["#define PAGER_WRITER_FINISHED   5", 0],
      ["#define PAGER_ERROR             6", 0]
    ],
    caption: "eLock(파일 락)과 별개의 축 — 내부 진행 단계."
  });
  const path = [["OPEN", "파일만 열림"], ["READER", "읽기 중 — 12~16장"], ["WRITER_LOCKED", "첫 쓰기 전 — 17장"], ["WRITER_CACHEMOD", "메모리 수정 중 — 18·19장"], ["WRITER_DBMOD", "DB에 쓰기 시작 — 20장"], ["FINISHED", "PhaseOne 끝 — 21장"]];
  path.forEach(function (st, i) {
    const y = 1.55 + i * 0.75;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 6.7, y: y, w: 3.3, h: 0.6, rectRadius: 0.05, fill: { color: i >= 2 && i <= 4 ? C.accSoft : C.tint2 }, line: { color: i >= 2 && i <= 4 ? C.acc : C.lineC, width: 0.8 } });
    s.addText(st[0], { x: 6.85, y: y, w: 3.0, h: 0.6, valign: "middle", fontSize: 11.5, bold: true, fontFace: MONO, color: i >= 2 && i <= 4 ? "7A4A05" : C.txt, margin: 0 });
    if (i < path.length - 1) arrowD(s, 8.3, y + 0.6, 0.14);
    s.addText(st[1], { x: 10.15, y: y, w: 2.55, h: 0.6, valign: "middle", fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 5.0, 5.6, "오늘 본 함수들의 assert(eState>=...)가 바로 이 전이 검증 — 17·18장 발췌의 조건들.");
  s.addNotes("assert_pager_state가 전이 합법성을 상시 검사 — SQLITE_DEBUG 빌드의 산(1주·14주). WRITER 3단계(CACHEMOD→DBMOD)가 '메모리에서 디스크로' 이동 순간의 경계.");
})();

(function () { // 41. 문서로 읽는 pager
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 문서로 읽는 Pager: doc/의 두 메모", type: "T2 개념" });
  const docs = [
    ["doc/pager-invariants.txt", "pager.c 머리 주석의 불변식 13조를 별도 문서로\n— 23장 불변식 7, 20장 불변식 5의 원문", "불변식"],
    ["doc/wal-lock.md", "-shm 파일의 락 바이트 지도 — WRITE·CKPT·RECOVER\n및 READ 0..N 슬롯(60장)의 공식 설명", "WAL 락"],
    ["doc/vfs-shm.txt", "VFS가 구현해야 할 공유메모리(xShm) 계약\n— wal-index가 'mmapped 파일'일 수 있는 이유", "계약"]
  ];
  docs.forEach(function (d, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 3.0, C.tint2, C.lineC);
    s.addText(d[2], { x: x + 0.26, y: 2.0, w: 1.6, h: 0.34, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(d[0], { x: x + 0.26, y: 2.4, w: w - 0.52, h: 0.72, fontSize: 14.5, bold: true, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.1, margin: 0 });
    s.addText(d[1], { x: x + 0.26, y: 3.2, w: w - 0.52, h: 1.4, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  });
  noteChip(s, M, 5.2, 12.13, "10주 btreeInt.h에 이어 '주석·문서가 곧 교재'의 계층 ⑦ 판 — 계획서의 wal.txt는 실제 저장소엔 없음(wal-lock.md가 그 역할).");
  s.addNotes("doc/ 디렉터리 실태 반영: wal.txt가 아니라 wal-lock.md·vfs-shm.txt·pager-invariants.txt. 계획서와 달라진 점은 버전 노트(56장)에도 기록.");
})();

(function () { // 42. in-memory·temp DB
  const s = newSlide();
  chrome(s, { kicker: "심화", title: "심화 — 저널 없는 Pager: :memory:와 temp", type: "T2 개념" });
  codeCard(s, {
    x: M, y: 1.55, w: 6.3, h: 2.5, file: "src/pager.c : struct Pager — 메모리 DB 플래그", fs: 12.5,
    lines: [
      ["  u8 tempFile;     /* zFilename is a temporary or", 0],
      ["                     immutable file */", 0],
      ["  u8 memDb;        /* True to inhibit all file I/O */", 1],
      ["  u8 noLock;       /* Do not lock (except in WAL mode) */", 0],
      ["  ...", 2],
      ["/* memDb=1: 파일 없음 → 저널도 필요 없음", 2],
      ["   → Pager는 '순수 캐시'가 된다 */", 2]
    ],
    caption: "1주 시연의 :memory:가 왜 파일을 안 만들었는지의 답."
  });
  bullets(s, [
    ":memory: — memDb=1: 모든 I/O 억제, 락도 없음 — Pager가 사실상 pcache 그 자체",
    "temp DB(TEMP 테이블·서브쿼리 중간 결과) — tempFile=1: 임시 파일 + 저널 없음 — 크래시에도 잃어도 되는 데이터",
    "계층 ⑦이 '선택적 장치'의 집합임을 보여주는 반대 사례 — 9장 구조체의 플래그 하나하나가 전략",
    "불변식도 조건부: \"lock이 필요 없는 DB엔 락이 없다\" — 13조가 전부 파일 DB 기준은 아니다"
  ], 7.05, 1.75, 5.68, 4.2, { fs: 13, gap: 8 });
  s.addNotes("2주 aDb[]의 temp 슬롯이 이 tempFile Pager를 썼다. '같은 계층이 설정으로 여러 얼굴' — 12주 VFS의 memdb.c로 이어지는 예고이기도.");
})();

// ============================================================ T6 시연 (43~52)
(function () { // 43. 시연 목표
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 목표 — 크래시를 내서 ACID를 위협해 본다", type: "T6 시연" });
  const goals = [
    ["01", "-journal의 출현", "트랜잭션이 열리면 저널 파일이\n살아 있는 것을 크기까지 확인"],
    ["02", "저널 모드 크래시", "kill -9 후 재오픈 — 핫 저널 재생,\nINSERT 롤백, integrity_check ok"],
    ["03", "WAL 모드 크래시", "커밋 직후 kill -9 — 커밋 프레임\n생존(count=2)과 파일 정리 목격"]
  ];
  goals.forEach(function (g, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.85, h = 3.0;
    card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(g[0], { x: x + 0.28, y: y + 0.22, w: 2, h: 0.85, fontSize: 46, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(g[1], { x: x + 0.28, y: y + 1.2, w: w - 0.56, h: 0.42, fontSize: 17, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(g[2], { x: x + 0.28, y: y + 1.68, w: w - 0.5, h: 1.1, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 5.35, 11.4, "장비: ../sqlite/sqlite3 (3.54.1) + /tmp/db + fifo 1개. 결과표(22장)를 시연 전에 다시 짚고 시작 — 무엇을 보려는지 먼저 예고한다(설계서 지시).");
  s.addNotes("시연의 관객 안내 슬라이드. 22장 표로 '예상 결과'를 먼저 공포하고 들어간다 — 49장에서 1:1 대조로 닫는 구조.");
})();

(function () { // 44. 시연 준비 — fifo 두 터미널
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "준비 — 두 터미널 나란히 + fifo로 연결 유지", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.4, h: 3.4, title: "terminal A — 쉘을 살린 채 명령 주입", fs: 12,
    lines: [
      ["$ mkfifo /tmp/f", 0],
      ["$ exec 9>/tmp/f        # fifo 쓰기 끝을 열어 둔다", 0],
      ["$ ./sqlite3 /tmp/db \"CREATE TABLE t(a INTEGER PRIMARY KEY,", 0],
      ["  b TEXT); INSERT INTO t VALUES(1,'seed');\"", 0],
      ["$ ./sqlite3 /tmp/db < /tmp/f &", 0],
      ["[1] 12345", 1],
      ["$ printf 'BEGIN;\\n' >&9        # 여기부터 SQL 주입", 0],
      ["$ printf \"INSERT INTO t VALUES(2,'x');\\n\" >&9", 0],
      ["$      # COMMIT 없음 = 트랜잭션 열린 채 대기", 2]
    ]
  });
  card(s, 8.25, 1.55, 4.48, 1.62, C.tint, C.lineC);
  s.addText("terminal B — 파일 감시", { x: 8.45, y: 1.67, w: 4.1, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("$ ls -l /tmp/db*   (또는 watch -n1)\n쉘 살아 있는 동안 파일 크기 변화를\n계속 관찰한다", { x: 8.45, y: 1.99, w: 4.1, h: 1.1, fontSize: 12, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.25, margin: 0 });
  bullets(s, [
    "fifo 기법: stdin을 닫지 않고 쉘을 대기시킨다 — kill -9 전까지 SQL을 계속 먹인다",
    "seed 1행(a=1) 준비 완료 — 이후 count 비교의 기준점",
    "크래시 시점표(22장)를 다시 띄우고 시작 — 저널 실험은 '②원본 저널 기록 후' 시점을 만든다"
  ], 8.25, 3.35, 4.48, 3.0, { fs: 12.5, gap: 8 });
  noteChip(s, M, 5.1, 7.4, "실패 대비: 녹화 영상 준비(71장). PID는 jobs -p로 — kill -9 $(jobs -p) 한 줄로도 가능.");
  s.addNotes("두 터미널 나란히 필수(설계서 지시). fifo가 막히면(읽는 쪽 죽음) printf가 멈춘다 — 그 자체도 관찰 포인트. 각 단계 전에 ls로 예측을 먼저 말하게 하기.");
})();

(function () { // 45. 명령 ① 저널 출현
  const s = newSlide();
  chrome(s, { kicker: "시연 — 명령 ①", title: "저널 모드: 트랜잭션 열림 → -journal 출현", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.7, h: 3.15, title: "terminal A → B — 실측 결과", fs: 12,
    lines: [
      ["$ printf 'BEGIN;\\n' >&9", 0],
      ["$ printf \"INSERT INTO t VALUES(2,'x');\\n\" >&9", 0],
      ["", 2],
      ["$ ls -l /tmp/db*            (terminal B)", 0],
      ["-rw-r--r-- 1 ... 8192 ... /tmp/db", 1],
      ["-rw-r--r-- 1 ... 4616 ... /tmp/db-journal   <- 출현!", 1],
      ["", 2],
      ["$ ./sqlite3 /tmp/db \"PRAGMA journal_mode;\"", 0],
      ["delete                       -- 저널 모드 확인", 1]
    ]
  });
  card(s, 8.55, 1.5, 4.18, 3.15, C.tint, C.lineC);
  s.addText("숫자 해부 (실측)", { x: 8.75, y: 1.64, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "test.db 8,192B — 아직 옛 모습 그대로", options: { breakLine: true, color: C.txt } },
    { text: "(INSERT는 메모리에서만 — 19장)", options: { breakLine: true, color: C.mut } },
    { text: " ", options: { breakLine: true, color: C.txt } },
    { text: "-journal 4,616B", options: { breakLine: true, color: C.acc, bold: true } },
    { text: "= 512 (저널 헤더 = 섹터 크기)", options: { breakLine: true, color: C.txt } },
    { text: "+ 4 + 4 + 4,096 (페이지 레코드)", options: { breakLine: true, color: C.txt } },
    { text: "→ 페이지 2의 옛 내용이 통째로!", options: { breakLine: true, color: "7A4A05", bold: true } }
  ], { x: 8.75, y: 1.98, w: 3.85, h: 2.55, fontSize: 12, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.25, margin: 0 });
  noteChip(s, M, 4.85, 12.13, "18장 발췌의 눈으로: INSERT가 페이지 2를 고치기 전에 PagerWrite가 원본을 저널에 기록했다 — 크기가 증거.");
  s.addNotes("코디네이터 실측 데이터 그대로(8,192+4,616). JOURNAL_HDR_SZ=sectorSize(512)와 JOURNAL_PG_SZ=pageSize+8로 4,616이 정확히 떨어진다는 점을 구두로 — 61장 심화 예고.");
})();

(function () { // 46. 명령 ② 저널 크래시
  const s = newSlide();
  chrome(s, { kicker: "시연 — 명령 ②", title: "저널 모드: kill -9 → 재오픈 → 롤백 확인", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.7, h: 3.6, title: "terminal A → B — 실측 결과", fs: 12,
    lines: [
      ["$ kill -9 %1               # 트랜잭션 열린 채 크래시", 0],
      ["[1]  + 12345 killed signal 9", 2],
      ["", 2],
      ["$ ls -l /tmp/db*           (terminal B)", 0],
      ["-rw-r--r-- 1 ... 8192 ... /tmp/db", 1],
      ["                              -- -journal 없음!", 1],
      ["", 2],
      ["$ ./sqlite3 /tmp/db \"PRAGMA integrity_check; \\", 0],
      ["  SELECT 'count='||count(*) FROM t;\"", 0],
      ["ok", 1],
      ["count=1                    -- seed만. INSERT는 롤백", 1]
    ]
  });
  bullets(s, [
    "재오픈 한 순간 무슨 일이(25장): SHARED 락 → -journal 발견 → RESERVED 없음 → 핫 저널 → 재생 → 삭제",
    "count=1 = 22장 표의 ②~④행 결과 — '이전 상태'의 실측",
    "integrity_check ok — 롤백이 페이지 단위로 정확히 되돌렸다는 증명(10주 42장 도구)"
  ], 8.55, 1.7, 4.18, 3.4, { fs: 12.5, gap: 8 });
  noteChip(s, M, 5.3, 12.13, "관찰 포인트: 우리는 COMMIT을 치지 않았다 — 하지만 크래시가 아니고 ROLLBACK을 쳤어도 결과는 같다. 저널은 '어떻게 죽었는가'를 묻지 않는다.");
  s.addNotes("A(원자성)의 실측 완료. 쉘이 죽는 순간 락이 풀리고(프로세스 종료 = 락 해제) 다음 여는 연결이 청소부가 된다. 재생 로그를 캡처해 두면 골드.");
})();

(function () { // 47. 명령 ③ WAL 전환
  const s = newSlide();
  chrome(s, { kicker: "시연 — 명령 ③", title: "WAL 전환: -wal과 -shm의 출현", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.7, h: 3.5, title: "terminal A → B — 실측 결과 (재접속 후)", fs: 12,
    lines: [
      ["$ ./sqlite3 /tmp/db < /tmp/f &     # 같은 기법 재접속", 0],
      ["$ printf 'PRAGMA journal_mode=WAL;\\n' >&9", 0],
      ["wal", 1],
      ["$ printf \"INSERT INTO t VALUES(2,'y');\\n\" >&9", 0],
      ["            # 자동 커밋 (COMMIT 프레임 sync까지 완료)", 2],
      ["", 2],
      ["$ ls -l /tmp/db*            (terminal B — 연결 열린 채)", 0],
      ["-rw-r--r-- 1 ...  4152 ... /tmp/db-wal", 1],
      ["-rw-r--r-- 1 ... 32768 ... /tmp/db-shm", 1]
    ]
  });
  card(s, 8.55, 1.5, 4.18, 3.5, C.tint, C.lineC);
  s.addText("숫자 해부 (실측)", { x: 8.75, y: 1.64, w: 3.8, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "-wal 4,152B", options: { breakLine: true, color: C.acc, bold: true } },
    { text: "= 32 (WAL 헤더)", options: { breakLine: true, color: C.txt } },
    { text: "+ 24 + 4,096 (프레임 1개)", options: { breakLine: true, color: C.txt } },
    { text: "= 28장 그림의 정확한 실측!", options: { breakLine: true, color: "7A4A05", bold: true } },
    { text: " ", options: { breakLine: true, color: C.txt } },
    { text: "-shm 32,768B", options: { breakLine: true, color: C.acc, bold: true } },
    { text: "wal-index 해시 블록 기본 할당", options: { breakLine: true, color: C.txt } },
    { text: "(29장 색인의 실체)", options: { breakLine: true, color: C.mut } }
  ], { x: 8.75, y: 1.98, w: 3.85, h: 2.9, fontSize: 12, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.25, margin: 0 });
  noteChip(s, M, 5.2, 12.13, "프레임 1개 = 페이지 1장 커밋 — 커밋크기 필드(≠0)가 찍힌 커밋 레코드. 다음 장에서 이 연결을 그대로 죽인다.");
  s.addNotes("실측 데이터(4,152+32,768) 그대로. 저널 실험과 대비: 쓰기가 DB 파일을 안 건드렸다(8,192 그대로) — 새 내용은 -wal에만. 이 관찰이 27장 개념도의 실사판.");
})();

(function () { // 48. 명령 ④ WAL 크래시
  const s = newSlide();
  chrome(s, { kicker: "시연 — 명령 ④", title: "WAL 모드: 커밋 후 kill -9 → 커밋 생존", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.5, w: 7.7, h: 3.6, title: "terminal A → B — 실측 결과", fs: 12,
    lines: [
      ["$ kill -9 %1               # 커밋된 상태로 크래시", 0],
      ["[1]  + 12346 killed signal 9", 2],
      ["", 2],
      ["$ ./sqlite3 /tmp/db \"SELECT 'count='||count(*) FROM t;\"", 0],
      ["count=2                    # seed + 'y' — 커밋 생존!", 1],
      ["", 2],
      ["$ ls -l /tmp/db*           (terminal B)", 0],
      ["-rw-r--r-- 1 ... 8192 ... /tmp/db", 1],
      ["            # -wal / -shm 정리됨 (마지막 연결 종료 시", 1],
      ["            #   체크포인트 + 파일 삭제 — 32장의 약속)", 2]
    ]
  });
  bullets(s, [
    "22장 표의 B행 실측 — 커밋 프레임이 sync돼 있으면 체크포인트 전이어도 커밋",
    "재오픈 시: -wal 헤더·체크섬 검사 → wal-index 재구축(29장 transient) → 프레임 반영",
    "그 연결이 닫히며 체크포인트 후 -wal·-shm 정리 — 시연의 마지막 장면"
  ], 8.55, 1.7, 4.18, 3.4, { fs: 12.5, gap: 8 });
  noteChip(s, M, 5.3, 12.13, "저널(46장)과 완벽히 대칭: 같은 kill -9인데 결과가 반대 — 죽은 '시점'이 아니라 '커밋 표식'이 결과를 정했다(24장).");
  s.addNotes("이 덱 시연의 클라이맥스. 46장 count=1 vs 48장 count=2 — 두 슬라이드를 나란히 띄워 마무리해도 좋다. WAL 복구가 조용하다(재생 로그 없음)는 점도 언급.");
})();

(function () { // 49. 기대 출력 — 표와 대조
  const s = newSlide();
  chrome(s, { kicker: "시연 — 정리", title: "기대 출력 — 22장 표와 1:1 대조", type: "T6 시연" });
  const widths = [3.3, 2.9, 2.9, 2.9], x0 = M;
  _ri = 0;
  s.addText("실험", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("크래시 시점 (표 행)", { x: x0 + 3.38, y: 1.5, w: widths[1], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("측정", { x: x0 + 6.36, y: 1.5, w: widths[2], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("예측과 일치?", { x: x0 + 9.34, y: 1.5, w: widths[3], h: 0.3, align: "center", fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const rows = [
    [["저널 — 트랜잭션 중", 1, 12, 0], ["②~④  이전 상태", 0, 12, 0, MONO], ["count=1 · -journal 소멸", 0, 12, 0, MONO], ["일치", 0, 12.5, 1, KR, C.ok], 0],
    [["저널 — 파일 크기", 1, 12, 0], ["원본 페이지 보관", 0, 12, 0, MONO], ["-journal 4,616B", 0, 12, 0, MONO], ["일치", 0, 12.5, 1, KR, C.ok], 0],
    [["WAL — 커밋 직후", 1, 12, 0], ["B  커밋", 0, 12, 0, MONO], ["count=2 · 프레임 1개", 0, 12, 0, MONO], ["일치", 0, 12.5, 1, KR, C.ok], 0],
    [["WAL — 파일 수", 1, 12, 0], ["색인·로그 상시", 0, 12, 0, MONO], ["-wal 4,152 · -shm 32,768", 0, 11.5, 0, MONO], ["일치", 0, 12.5, 1, KR, C.ok], 0]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.78, r.slice(0, 4), widths, x0, 0.68, r[4]);
  });
  noteChip(s, M, 5.2, 12.13, "전 행 '일치'가 나와야 정상 — 어긋나면 그 자체가 최고의 교재: 어느 시점에 죽었는지부터 다시 따진다.");
  s.addNotes("대조표로 시연 마무리(설계서 지시). '예측 먼저 → 실험 → 대조'가 과학 수업의 형식 — 22장을 다시 띄워 한 줄씩 체크.");
})();

(function () { // 50. 관찰 — 동시 읽기
  const s = newSlide();
  chrome(s, { kicker: "시연 — 관찰", title: "관찰 — 쓰는 동안 다른 터미널의 읽기", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.55, w: 7.4, h: 3.3, title: "terminal C — 세 번째 연결 (WAL 실험 중)", fs: 12,
    lines: [
      ["# 연결 A(살아 있음)가 INSERT·커밋한 뒤", 2],
      ["$ ./sqlite3 /tmp/db \"SELECT count(*) FROM t;\"", 0],
      ["2            # 즉시 성공 — 방금 커밋된 것까지", 1],
      ["", 2],
      ["# 저널 모드였다면: 커밋 순간(EXCLUSIVE)과", 2],
      ["# 겹치면 SQLITE_BUSY(잠깐)가 나올 수 있다", 2]
    ]
  });
  bullets(s, [
    "저널 모드: RESERVED 중엔 읽기 가능(옛 값) — 하지만 커밋 순간 EXCLUSIVE와 부딪히면 잠깐 기다린다",
    "WAL: 커밋 중에도 읽기 계속 — 쓰기는 -wal에, 읽기는 슬롯이 지킨 스냅샷(31장)",
    "33장 비교표 '읽기-쓰기 동시' 행의 실사판 — 동시성 차이는 체감이 먼저, 표가 나중"
  ], 8.25, 1.75, 4.48, 3.6, { fs: 12.5, gap: 8 });
  noteChip(s, M, 5.15, 12.13, "시간이 부족하면 이 관찰은 슬라이드로만 — 두 터미널 실험(46·48장)이 이미 클라이맥스를 다 썼다.");
  s.addNotes("터미널 3개 구성은 선택. 저널 모드에서 BUSY를 실제로 보려면 타이밍이 필요해 어렵다 — '이론상 잠깐 막힌다'로 전달하고 WAL의 '안 막힌다'만 실측.");
})();

(function () { // 51. 돌아와서 질문
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "돌아와서 — 물을 질문 3개", type: "T6 시연" });
  const qs = [
    ["Q1", "A(원자성)는 누가 지켰나?", "저널 — PagerWrite가 수정 전 원본을 남김(18장)\n재생(26장)이 트랜잭션 시작 상태로 되돌림 — count=1의 정체"],
    ["Q2", "D(지속성)는 어디서 확정되나?", "sync 순서 — 커밋 표식이 디스크에 닿는 순간(20·21장)\n저널은 '저널 삭제', WAL은 '커밋 프레임 sync'(24장)"],
    ["Q3", "I(격리성)는 무엇의 힘인가?", "락 5단계(저널) + 읽기 슬롯·mxFrame 스냅샷(WAL)\n방금 본 '쓰는 동안 읽기'가 그 증거(50장)"]
  ];
  qs.forEach(function (q, i) {
    const y = 1.7 + i * 1.62;
    card(s, M, y, 12.13, 1.46, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.25, y: y + 0.12, w: 0.9, h: 0.62, fontSize: 26, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(q[1], { x: M + 1.15, y: y + 0.14, w: 10.6, h: 0.4, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.15, y: y + 0.58, w: 10.7, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.18, margin: 0 });
  });
  s.addNotes("ACID 4글자 중 3개의 답이 오늘 계층 — C(무결성)는 10주 integrity_check·6주 제약이 담당. 정답은 카드에 미리: 질문 → 10초 → 가리키며 확인.");
})();

(function () { // 52. 시연 정리
  const s = newSlide();
  chrome(s, { kicker: "시연", title: "시연 정리 — ACID의 반은 파일 관리였다", type: "T6 시연" });
  bullets(s, [
    "목격한 것: 저널 출현(4,616B) → 크래시 → 재생 → 롤백(count=1) / WAL(4,152B) → 커밋 생존(count=2)",
    "두 실험의 차이는 코드 한 줄 차이가 아니라 설계 방향의 차이 — '옛것 보관' vs '새것 적립'",
    "죽음의 시점(kill을 언제)보다 커밋 표식(저널 삭제·커밋 프레임)이 결과를 결정했다"
  ], M, 1.75, 12.1, 2.3, { fs: 15, gap: 10 });
  card(s, M, 4.35, 12.13, 1.9, C.ink, C.inkSoft);
  s.addText("\"우리는 오늘 DBMS의 가장 오래된 두 가지 아이디어 — 로그로 되돌리기와 로그로 앞서가기 — 를\n소스 72장 안에서 전부 걸었다.\"  다음 주: 이 모든 sync·read·lock이 마지막에 부르는 ⑧ VFS로 내려간다.", { x: M + 0.32, y: 4.35, w: 11.5, h: 1.9, fontSize: 14, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", lineSpacingMultiple: 1.3, margin: 0 });
  s.addNotes("rollback journal = undo log, WAL = redo log — 데이터베이스 교과서의 두 축을 SQLite 이름으로 배웠다는 정리. 71장은 실패 대비 화면.");
})();

// ============================================================ T7 정리 (53~56)
(function () { // 53. 핵심 3문장
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const its = [
    ["쓰기 전에 옛 내용 복사 = 저널", "PagerWrite → pagerAddPageToRollbackJournal — 수정 전 원본이 먼저 (18장)"],
    ["새 내용을 따로 적립 = WAL", "-wal 프레임 + wal-index 색인 — 체크포인트로 나중에 정산 (27~32장)"],
    ["크래시 위치가 결과를 정한다", "정확히는 표식이: 저널 삭제 전/후, 커밋 프레임 전/후 — 22장 표가 전부"]
  ];
  its.forEach(function (it, i) {
    const y = 1.75 + i * 1.6;
    card(s, M, y, 12.13, 1.42, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(String(i + 1), { x: M + 0.3, y: y + 0.18, w: 1.0, h: 1.0, fontSize: 54, bold: true, fontFace: KR, color: i === 2 ? C.acc : C.pri, margin: 0 });
    s.addText(it[0], { x: M + 1.5, y: y + 0.2, w: 10.4, h: 0.46, fontSize: 19, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(it[1], { x: M + 1.5, y: y + 0.72, w: 10.4, h: 0.6, fontSize: 13.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addNotes("계획서의 3문장 + 실측 근거 괄호. 3번 문장은 실험(count 1 vs 2)으로 뒷받침 — 시연 직후라 기억이 생생할 때.");
})();

(function () { // 54. 다음 주 예고
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "다음 주 예고 — ⑧ VFS: sqlite3OsRead의 끝", type: "T7 정리" });
  card(s, M, 1.7, 12.13, 1.65, C.tint, C.lineC);
  s.addText("오늘 남은 한 줄", { x: M + 0.26, y: 1.86, w: 4, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("sqlite3OsRead() — pMethods->xRead 한 줄(15장). 이 줄의 끝에서 pread(2)·fsync·바이트 범위 락이 기다린다.\n오늘 'sync했다'고만 한 일들이 실제로 무슨 시스템콜인지 12주에서 전부 실측한다.", { x: M + 0.26, y: 2.2, w: 11.6, h: 1.05, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.22, margin: 0 });
  bullets(s, [
    "12주 예고 ①: vfstrace로 모든 I/O를 로그로 — COMMIT의 xSync 횟수 세기(34장 예고 회수)",
    "12주 예고 ②: 락 5단계의 물리적 실체 — 파일의 어떤 바이트를 잠그나(7장·69장 연결)",
    "12주 예고 ③: 3주 gdb 스택의 맨 아래 unixRead — 드디어 완성(16장 그림 마지막 칸)"
  ], M, 3.7, 12.1, 2.2, { fs: 14.5, gap: 9 });
  s.addNotes("P3 마지막 주 예고. 11주가 '무엇을' 지키면 12주는 '어떻게(시스템콜)'로 — 아래 계층일수록 물리적. 변경 시연 4호(vfstrace 빌드)가 있는 주.");
})();

(function () { // 55. 읽어볼 것
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "읽어볼 것 — 3가지", type: "T7 정리" });
  const its = [
    ["src/pager.c 머리 주석", "불변식 13조 — 이 주석 없이는\npager.c를 읽을 수 없다 (110줄)", "주석"],
    ["src/wal.c 머리 주석", "WAL·wal-index 포맷의 정식 서술\n— 28·29장 발췌의 원문 전체", "주석"],
    ["doc/wal-lock.md ·\ndoc/pager-invariants.txt", "저장소 안의 보조 문서 2종\n(계획서의 wal.txt는 없음 — 실제 이름)", "문서"]
  ];
  its.forEach(function (it, i) {
    const x = M + i * 4.15, w = 3.95;
    card(s, x, 1.8, w, 3.3, C.tint2, C.lineC);
    s.addText(it[2], { x: x + 0.26, y: 2.0, w: 1.6, h: 0.34, fontSize: 12, bold: true, fontFace: KR, color: C.acc, charSpacing: 2, margin: 0 });
    s.addText(it[0], { x: x + 0.26, y: 2.4, w: w - 0.52, h: 0.8, fontSize: 15, bold: true, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.12, margin: 0 });
    s.addText(it[1], { x: x + 0.26, y: 3.3, w: w - 0.52, h: 1.5, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  noteChip(s, M, 5.5, 11.5, "읽기 순서: pager.c 불변식 먼저(지도) → 오늘 발췌 함수 재방문 → wal.c 포맷 주석. btree.c보다 주석 밀도가 높은 파일.");
  s.addNotes("pager.c·wal.c는 머리 주석만으로 1시간 짜리 읽기 과제가 나온다. wal.txt 부재는 계획서 정오표 항목 — 56장 버전 노트에 기록.");
})();

(function () { // 56. 버전 노트
  const s = newSlide();
  chrome(s, { kicker: "정리", title: "버전 노트 — 3.54.1에서의 확인 기록", type: "T7 정리" });
  card(s, M, 1.6, 12.13, 2.6, C.tint, C.lineC);
  s.addText("함수명 확인 (git grep — 이 덱 제작 시점, 전부 3.54.1 존재)", { x: M + 0.26, y: 1.74, w: 9, h: 0.32, fontSize: 13, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "pager.c — sqlite3PagerGet · getPageNormal · readDbPage · sqlite3PagerWrite · pager_write", options: { breakLine: true, color: C.txt } },
    { text: "         sqlite3PagerCommitPhaseOne/Two · pager_playback · hasHotJournal · SharedLock", options: { breakLine: true, color: C.txt } },
    { text: "wal.c   — sqlite3WalFindFrame(래퍼) + walFindFrame(본체 static) · sqlite3WalCheckpoint", options: { breakLine: true, color: C.txt } },
    { text: "os.c/os.h — sqlite3OsRead · NO_LOCK..EXCLUSIVE_LOCK 상수 · PENDING_BYTE 0x40000000", options: { breakLine: true, color: C.txt } }
  ], { x: M + 0.26, y: 2.1, w: 11.6, h: 1.9, fontSize: 12, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.4, margin: 0 });
  bullets(s, [
    "PgHdr의 정의는 pcache.h — pager.h는 typedef DbPage만 (계획서 'pager.h:43'의 정확한 의미)",
    "프레임 헤더 24B·WAL 헤더 32B·저널 레이아웃은 포맷 문서 이후 불변 — 다음 버전에서도 유효",
    "doc/wal.txt는 저장소에 없음 — 실제 문서는 doc/wal-lock.md·doc/pager-invariants.txt (55장)"
  ], M, 4.45, 12.1, 2.0, { fs: 14 });
  s.addNotes("버전 노트의 약속: grep 확인 사실 자체를 슬라이드에. 내부 static 함수(getPageNormal·pager_write·walFindFrame·hasHotJournal)는 이름 기준 재검증 대상 — 다음 학기 갱신 절차(부록 2).");
})();

// ============================================================ 심화·예비 2 (57~70)
(function () { // 57. 멀티프로세스 동시성
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 두 프로세스가 쓰려 하면: RESERVED는 하나", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 7.3, h: 3.4, title: "terminal C — 두 번째 쓰기 연결 (저널 모드)", fs: 12,
    lines: [
      ["# 연결 A가 BEGIN; INSERT 후 대기 중일 때", 2],
      ["$ ./sqlite3 /tmp/db \"INSERT INTO t VALUES(9,'z');\"", 0],
      ["Runtime error: database is locked", 1],
      ["            # RESERVED는 하나뿐 — 두 번째 쓰기는 거절", 2],
      ["", 2],
      ["# busy_timeout을 걸면 A가 끝날 때까지 대기", 2],
      ["$ ./sqlite3 /tmp/db \"PRAGMA busy_timeout=5000; ...\"", 0]
    ]
  });
  bullets(s, [
    "RESERVED 락의 배타성 — 쓰기 예약은 동시에 하나 (7장)",
    "database is locked의 실체: sqlite3OsLock 실패 + busy 핸들러",
    "WAL에서는 쓰기도 -wal_APPEND로 직렬화되지만 커밋 순서만 경쟁 — 체감 차이",
    "같은 프로세스의 두 연결은? — 12주 POSIX 락의 함정 이야기로 이월"
  ], 8.15, 1.8, 4.58, 3.6, { fs: 12.5, gap: 8 });
  s.addNotes("50장(읽기 동시성)의 쓰기 판. busy_timeout·WAL의 busy 전략 차이까지 답해 줄 준비. '프로세스 단위 락' 함정은 12주 20장(POSIX 락)에서 정식.");
})();

(function () { // 58. journal_mode 전이
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — journal_mode 전이 규칙: WAL은 마지막에만 풀린다", type: "T2 개념" });
  const steps = [
    ["PRAGMA journal_mode=WAL", "-wal·-shm 생성, 즉시 wal 반환", 1],
    ["(WAL로 사용)", "모드는 DB 헤더 18·19번째 바이트에 저장 — 재오픈해도 유지", 0],
    ["PRAGMA journal_mode=DELETE", "첫 시도: 반환 'wal'(거부당함) — 다른 연결이 있으면 실패", 0],
    ["마지막 연결에서 재시도", "체크포인트 → -wal 삭제 → 'delete' 반환", 1]
  ];
  steps.forEach(function (st, i) {
    const y = 1.75 + i * 1.06;
    card(s, M, y, 12.13, 0.92, st[2] ? C.accSoft : C.tint2, st[2] ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.25, y: y, w: 5.3, h: 0.92, valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(st[1], { x: M + 5.7, y: y, w: 6.2, h: 0.92, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  });
  noteChip(s, M, 6.15, 12.13, "왜 끈질기나: WAL 상태의 DB에 저널 모드 연결이 섞이면 복구 규칙이 충돌한다 — 모드는 파일 단위 합의 사항.");
  s.addNotes("실무 FAQ: 'WAL이 안 풀려요'의 답. 저널 모드 '전환이 실패해도 에러가 아니라 현재 모드를 반환'하는 인터페이스 설계 — 반환값을 확인해야 한다는 교훈.");
})();

(function () { // 59. WAL 크기 관리
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — -wal은 언제까지 커지나", type: "T2 개념" });
  const chain = ["커밋마다 프레임 추가", "1,000페이지 도달(기본)", "자동 체크포인트 시도", "오래된 읽기 있으면 부분만", "완료 시 mxFrame=0 리셋"];
  const bw2 = 2.24, gap = 0.15;
  chain.forEach(function (c, i) {
    const x = M + i * (bw2 + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: 1.8, w: bw2, h: 1.25, rectRadius: 0.05, fill: { color: i >= 2 ? C.accSoft : C.tint2 }, line: { color: i >= 2 ? C.acc : C.lineC, width: i >= 2 ? 1.2 : 0.7 } });
    s.addText(c, { x: x + 0.08, y: 1.8, w: bw2 - 0.16, h: 1.25, align: "center", valign: "middle", fontSize: 11.5, bold: i >= 2, fontFace: KR, color: i >= 2 ? "7A4A05" : C.txt, lineSpacingMultiple: 1.1, margin: 0 });
    if (i < chain.length - 1) arrowR(s, x + bw2 + 0.01, 2.4, gap - 0.02);
  });
  bullets(s, [
    "wal_autocheckpoint 기본 1,000페이지(약 4MB) — PRAGMA로 조정",
    "살아 있는 스냅샷(31장 슬롯)은 체크포인트가 못 넘는 하한선 — 긴 SELECT가 -wal을 키운다",
    "폭주 사례: 24시간 돌던 읽기 연결 + 대량 쓰기 = 수 GB -wal — 해법은 슬롯 반납(연결 종료)",
    "WAL 파일은 재사용(순환) — 크기가 곧 최고 부하의 흔적 (10주 36장 고수위선과 같은 논리)"
  ], M, 3.5, 12.1, 2.6, { fs: 14, gap: 9 });
  s.addNotes("실무 장애 1위 주제. 'WAL 크기 = 체크포인트가 못 따라간 양'. journal_size_limit 프라그마도 언급. 리셋 후에도 파일 크기는 유지될 수 있음(재사용) — 4,152B 관찰과 연결.");
})();

(function () { // 60. WAL 락 지도
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — -shm의 락 지도: WRITE·CKPT·RECOVER + READ 0..N", type: "T4 구조" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.3, h: 2.35, file: "src/os_unix.c : 디버그 헬퍼 주석 (발췌)", fs: 12,
    lines: [
      ["**     AAA   ->  The main database locks. PENDING_BYTE,", 0],
      ["**                 RESERVED_BYTE, and SHARED_FIRST.", 0],
      ["**     B     ->  The deadman switch lock. Offset 128", 0],
      ["**                 of the -shm file.", 0],
      ["**     CCC   ->  WAL locks:  WRITE, CKPT, RECOVER", 1],
      ["**     DDDDD ->  WAL read-locks 0 through 5", 1]
    ],
    caption: "-shm 파일에도 나름의 락 지도가 있다 — WAL 동시성의 물리적 실체."
  });
  const lk = [
    ["WRITE", "쓰기(프레임 추가) 자격 — 동시 1개"],
    ["CKPT", "체크포인트 자격 — 백필 중 표시"],
    ["RECOVER", "wal-index 재구축 중 표시(29장)"],
    ["READ 0..N", "읽기 스냅샷 슬롯 — N개의 동시 읽기(31장)"]
  ];
  lk.forEach(function (l, i) {
    const x = 8.1 + (i % 2) * 2.35, y = 1.6 + Math.floor(i / 2) * 1.2;
    card(s, x, y, 2.25, 1.05, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(l[0], { x: x + 0.12, y: y + 0.1, w: 2.0, h: 0.3, fontSize: 11.5, bold: true, fontFace: MONO, color: i === 3 ? "7A4A05" : C.pri, margin: 0 });
    s.addText(l[1], { x: x + 0.12, y: y + 0.4, w: 2.0, h: 0.6, fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  bullets(s, [
    "읽기 스냅샷= 'READ n번 슬롯 점유' — 체크포인트는 점유된 슬롯 이전까지만 백필",
    "공식 문서: doc/wal-lock.md — 이 지도의 전체 설명 (55장 읽을거리)",
    "12주와의 연결: 메인 DB 락(7장)과 -shm 락이 파일 2개에 걸친 하나의 시스템"
  ], M, 4.3, 12.1, 2.0, { fs: 13.5, gap: 8 });
  s.addNotes("os_unix.c:614 근처의 unixPosixAdvisoryLocks 주석 — 디버그용 문자열 스키마가 락 지도를 그대로 문서화. READ 슬롯 개수는 보통 5(wx: 0 through 5).");
})();

(function () { // 61. 저널 파일 해부
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — -journal 4,616바이트 해부", type: "T3 코드" });
  codeCard(s, {
    x: M, y: 1.6, w: 7.3, h: 2.5, file: "src/pager.c : 저널 크기 매크로", fs: 12.5,
    lines: [
      ["#define JOURNAL_PG_SZ(pPager)  ((pPager->pageSize) + 8)", 1],
      ["#define JOURNAL_HDR_SZ(pPager) (pPager->sectorSize)", 1],
      ["", 2],
      ["/* 페이지 레코드 = 4B(페이지번호) + 4B(체크섬) + 페이지", 2],
      ["   저널 헤더 블록 = 섹터 크기만큼 패딩(512B) */", 2]
    ],
    caption: "실측 4,616 = 512(헤더) + 4+4+4,096(페이지 2의 원본) — 산수가 딱 맞는다."
  });
  card(s, 8.1, 1.6, 4.63, 2.5, C.tint, C.lineC);
  s.addText("-journal 단면 (실측값)", { x: 8.3, y: 1.74, w: 4.2, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText([
    { text: "0    저널 헤더 (512B 패딩)", options: { breakLine: true, color: C.txt } },
    { text: "      매직 D9D505F920A163D7 · nRec · 페이지크기", options: { breakLine: true, color: C.mut } },
    { text: "512  페이지 레코드: pgno=2", options: { breakLine: true, color: C.txt } },
    { text: "      + 체크섬 + 원본 페이지 4,096B", options: { breakLine: true, color: C.txt } },
    { text: "= 4,616  (INSERT 하나, 원본 페이지 하나)", options: { breakLine: true, color: "7A4A05", bold: true } }
  ], { x: 8.3, y: 2.08, w: 4.25, h: 1.9, fontSize: 11.5, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.25, margin: 0 });
  bullets(s, [
    "nRec 필드: 커밋 시작 시 확정(그 전엔 0xffffffff='모름') — 22장 ②행 재생이 불완전 저널도 처리하는 이유",
    "섹터 패딩의 이유: 부분 섹터 쓰기는 원자적이지 않다 — 헤더를 섹터 경계에 맞춰 안전하게(12주 섹터 이야기)",
    "저널 매직을 hexdump로 직접 보는 과제로 연결(70장)"
  ], M, 4.4, 12.1, 2.0, { fs: 13.5, gap: 8 });
  s.addNotes("시연 45장의 4,616이 매크로 2줄로 완전 설명됨 — 발췌와 실측의 산수 일치를 보여주는 게 이 장의 묘미. JOURNAL_PG_SZ의 +8 = pgno 4B + cksum 4B.");
})();

(function () { // 62. PGHDR 플래그 총정리
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — PGHDR 플래그 총정리", type: "T4 구조" });
  const widths = [2.7, 9.35], x0 = M;
  _ri = 0;
  s.addText("플래그", { x: x0, y: 1.5, w: widths[0], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("의미 — 오늘 어디서 봤나", { x: x0 + 2.78, y: 1.5, w: widths[1], h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const rows = [
    [["DIRTY 0x002", 0, 12, 1, MONO, C.acc], ["더티 목록 등재 — 커밋 대기 (19장)", 1, 12.5], 1],
    [["WRITEABLE 0x004", 0, 12, 0, MONO], ["저널에 원본 있음 — 수정 자격 (10·17장)", 1, 12.5], 0],
    [["NEED_SYNC 0x008", 0, 12, 0, MONO], ["새 페이지(원본 없음) — DB 쓰기 전 저널 sync 필요 (18장)", 1, 12.5], 0],
    [["DONT_WRITE 0x010", 0, 12, 0, MONO], ["다시 안 써도 됨 — 프리리스트 리프 등 (10주 34장)", 1, 12.5], 0],
    [["MMAP 0x020", 0, 12, 0, MONO], ["mmap 매핑 페이지 — readDbPage를 안 거침 (12주)", 1, 12.5], 0],
    [["WAL_APPEND 0x040", 0, 12, 0, MONO], ["이미 이 트랜잭션에서 -wal에 추가됨 (20장 WAL 갈래)", 1, 12.5], 0]
  ];
  rows.forEach(function (r, i) {
    tableRow(s, 1.86 + i * 0.66, r.slice(0, 2), widths, x0, 0.58, r[2]);
  });
  s.addNotes("pcache.h 뒤쪽 define 그대로. 오늘 본 3개(DIRTY·WRITEABLE·NEED_SYNC)가 핵심 — 나머지는 회수·예고. 2바이트(u16) 플래그가 페이지의 인생 전체를 기술.");
})();

(function () { // 63. sqlite3PagerOpen
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — Pager의 탄생: sqlite3PagerOpen", type: "T5 추적" });
  trace(s, {
    stack: [
      ["sqlite3BtreeOpen()", "btree.c — 2주 32장"],
      ["sqlite3PagerOpen()", "pager.c", "cur"],
      ["pPager->xGet = getPageNormal", "pager.c — 디스패처 배정"]
    ],
    file: "src/pager.c : sqlite3PagerOpen() — xGet 배정부",
    fs: 12.5,
    lines: [
      ["  ...", 2],
      ["  if( useWal ){", 0],
      ["    pPager->xGet = getPageWal;", 1],
      ["  }else", 0],
      ["#endif", 0],
      ["  {", 0],
      ["    pPager->xGet = getPageNormal;", 1],
      ["  }", 0],
      ["  ...", 2],
      ["/* 오픈 시 결정: 파일·저널 이름·페이지 크기 상한·", 2],
      ["   락 페이지 번호(lckPgno)·캐시 생성까지 맡는다 */", 2]
    ],
    caption: "12장 디스패처의 xGet가 어디서 배정되는지 — Pager의 탄생 순간."
  });
  s.addNotes("2주 openDatabase→BtreeOpen이 결국 이 함수까지 내려왔었다. getPageWal은 12장 각주의 다른 갈래(mmap/WAL 빌드) — 오늘 본 것은 아니지만 디스패처의 이유를 완성.");
})();

(function () { // 64. 변경 카운터
  const s = newSlide();
  chrome(s, { kicker: "심화 · 예비", title: "심화 — 변경 카운터: 남의 커밋을 어떻게 아나", type: "T5 추적" });
  trace(s, {
    stack: [
      ["sqlite3PagerSharedLock()", "pager.c — 25장"],
      ["버전 검사", "pager.c", "cur"],
      ["pager_reset()", "pcache.c — 캐시 전체 비움"]
    ],
    file: "src/pager.c : sqlite3PagerSharedLock() — 버전 검사부",
    fs: 12,
    lines: [
      ["      /* Database changes are detected by looking at 15 bytes", 2],
      ["      ** beginning at offset 24 into the file. */", 2],
      ["      char dbFileVers[sizeof(pPager->dbFileVers)];", 0],
      ["", 2],
      ["      rc = sqlite3OsRead(pPager->fd, &dbFileVers,", 1],
      ["                      sizeof(dbFileVers), 24);", 1],
      ["      ...", 2],
      ["      if( memcmp(pPager->dbFileVers, dbFileVers,", 0],
      ["                  sizeof(dbFileVers))!=0 ){", 0],
      ["        pager_reset(pPager);   /* 캐시가 낡았다 — flush */", 1],
      ["        ...", 2],
      ["      }", 0]
    ],
    caption: "파일 24..39번째 바이트(변경 카운터 포함)를 읽어 비교 — 다르면 내 캐시는 무효."
  });
  s.addNotes("10주 헤더 0x18(변경 카운터)의 진짜 용도 — 커밋마다 증가(불변식 9·10: 24..39 중 최소 1비트, 10억 트랜잭션 안 겹침). 여러 연결 캐시 일관성의 값싼 프로토콜.");
})();

(function () { // 65. synchronous=OFF 실험
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — synchronous=OFF에서 크래시하면?", type: "T6 시연" });
  termCard(s, {
    x: M, y: 1.6, w: 7.3, h: 3.15, title: "terminal — 위험 실험 (과제/녹화 권장)", fs: 12,
    lines: [
      ["$ ./sqlite3 /tmp/db \"PRAGMA synchronous=OFF; \\", 0],
      ["  INSERT INTO t VALUES(3,'fast');\"", 0],
      ["$ # kill -9 후 재오픈", 2],
      ["count=3            # 보통 살아 있다 (OS 버퍼에 있음)", 1],
      ["$ # 그러나 '전원 차단'을 시뮬레이션하면(VM 디스크 버리기)", 2],
      ["count=?            # 커밋했어도 사라질 수 있다", 1]
    ]
  });
  bullets(s, [
    "kill -9는 프로세스 죽음 — OS 페이지 캐시는 살아 있다 → OFF여도 대개 생존",
    "정전/커널 패닉은 OS 캐시까지 소멸 → sync 안 한 커밋은 증발 (35장)",
    "그래서 실험 설계가 중요: '크래시'와 '정전'은 다른 사건 — 시연 43장은 전자",
    "14주 test_vfs로 '정전'을 시뮬레이션하는 I/O 주입 소개(67장)"
  ], 8.15, 1.8, 4.58, 3.5, { fs: 12.5, gap: 8 });
  s.addNotes("학생이 자주 혼동하는 지점 — kill -9로는 sync OFF의 위험을 재현할 수 없다. 위험 재현은 VM 전원 차단이나 test_vfs(fault injection)여야. 정직한 실험 설계 수업.");
})();

(function () { // 66. VACUUM과 truncate
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — VACUUM: 파일을 되돌리는 유일한 길", type: "T2 개념" });
  bullets(s, [
    "10주 36장 회수: DELETE해도 파일은 안 줄어든다 — 프리리스트가 자리만 지킨다",
    "커밋의 truncate는 '되돌림 경계'까지만 — dbOrigSize(9장)보다 작아지지 않는다",
    "VACUUM: 새 파일에 페이지를 앞부터 다시 쓰고 이름을 바꾼다 — 사실상 '큰 트랜잭션 하나'",
    "저널·WAL 관점: VACUUM도 평범한 쓰기 트랜잭션 — 핫 저널·체크포인트 규칙이 그대로 적용",
    "incremental_vacuum(autovacuum)은 나눠서 조금씩 — 10주 41장과 한 세트"
  ], M, 1.75, 12.1, 3.2, { fs: 14.5, gap: 10 });
  card(s, M, 5.2, 12.13, 1.3, C.tint, C.lineC);
  s.addText("실험 아이디어", { x: M + 0.25, y: 5.34, w: 3, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("대량 INSERT→DELETE→VACUUM로 ls 크기 변화 3단계 관찰 — 저널 모드라면 VACUUM 순간 -journal이 매우 커지는 것도 함께(전 페이지 원본 보관).", { x: M + 0.25, y: 5.64, w: 11.6, h: 0.75, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("Pager 관점의 VACUUM — 특별한 마법이 아니라 거대한 트랜잭션. '저널이 페이지 수만큼 커진다'는 시연 45장 관찰(원본 통째)의 확장판.");
})();

(function () { // 67. test_vfs
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — 크래시 테스트의 원리: test_vfs와 I/O 주입", type: "T2 개념" });
  bullets(s, [
    "오늘 우리는 kill -9(프로세스 사망)만 시뮬레이션했다 — 정전·디스크 오류·부분 쓰기는 재현 불가",
    "SQLite의 답: ⑧ VFS를 감싸는 shim — test_vfs.c가 xWrite·xSync를 가로채고 실패·붕괴를 주입",
    "TH3·make test의 수백만 크래시 시나리오가 이 방식 — 'I/O 경계에서 모든 것을 통제'",
    "우리의 22장 표도 결국 이 장치로 증명된 명제들 — 테스트가 사양서다(14주 예고)"
  ], M, 1.75, 12.1, 2.9, { fs: 14.5, gap: 10 });
  card(s, M, 5.0, 12.13, 1.5, C.tint, C.lineC);
  s.addText("연결고리", { x: M + 0.25, y: 5.14, w: 3, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("12주 vfstrace(관찰용 shim) — 13주 vtab(중간 확장점) — 14주 OOM·I/O 에러 테스트(주입용 shim): 함수 포인터 테이블이라는 같은 뼈대의 세 가지 얼굴.", { x: M + 0.25, y: 5.46, w: 11.6, h: 0.9, fontSize: 13, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  s.addNotes("학생 질문 '어떻게 검증했나요?'의 답. crash-safe는 증명이 어려운 영역 — SQLite는 시뮬레이션 가능한 계층(VFS)을 열어 둔 것으로 해결. 14주 MC/DC와 이어짐.");
})();

(function () { // 68. WAL이 무조건 빠른가
  const s = newSlide();
  chrome(s, { kicker: "예비 · 질문 대응", title: "예비 — \"WAL이 무조건 빠르다?\" 세 가지 반례", type: "T2 개념" });
  const cases = [
    ["아주 긴 트랜잭션", "프레임 수백 개 → 커밋 sync 한 번이지만 -wal 수십 MB — 체크포인트 비용이 뒤에 몰린다"],
    ["읽기가 대부분 + -wal가 길 때", "읽기마다 wal-index 색인→프레임 읽기(30장) — DB만 읽을 때보다 I/O가 늘 수 있다"],
    ["쓰기→읽기→쓰기 반복(소 트랜잭션)", "매 커밋 프레임 추가 + 체크포인트 경쟁 — 저널 모드의 atomic-write 최적화가 유리한 경우도"]
  ];
  cases.forEach(function (c, i) {
    const y = 1.75 + i * 1.42;
    card(s, M, y, 12.13, 1.26, i === 0 ? C.accSoft : C.tint2, i === 0 ? C.acc : C.lineC);
    s.addText(c[0], { x: M + 0.25, y: y + 0.12, w: 4.6, h: 1.0, valign: "middle", fontSize: 14.5, bold: true, fontFace: KR, color: i === 0 ? "7A4A05" : C.txt, margin: 0 });
    s.addText(c[1], { x: M + 5.0, y: y + 0.12, w: 6.9, h: 1.0, valign: "middle", fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  noteChip(s, M, 6.2, 12.13, "정답은 '부하 패턴에 따라 다르다' — WAL은 동시성·커밋 비용에서, 저널은 단순함·짧은 읽기에서 각각 강하다(33장 표의 양면).");
  s.addNotes("9주 플래너처럼 '정답보다 트레이드오프'를 가르치는 장. 기본 권장(WAL)이 있는 이유 — 대다수 부하(읽기+간헐 쓰기)에서 WAL이 이기기 때문.");
})();

(function () { // 69. 12주 예고 심화 — 락 바이트 레이아웃
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 7장 다이어그램의 물리적 실체 (12주 연결)", type: "T4 구조" });
  codeCard(s, {
    x: M, y: 1.6, w: 6.9, h: 2.5, file: "src/os.h : 락 바이트 상수", fs: 12.5,
    lines: [
      ["# define PENDING_BYTE     (0x40000000)", 1],
      ["#define RESERVED_BYTE     (PENDING_BYTE+1)", 0],
      ["#define SHARED_FIRST      (PENDING_BYTE+2)", 0],
      ["#define SHARED_SIZE       510", 0],
      ["/* The default location of PENDING_BYTE is the", 2],
      ["   first byte past the 1GB boundary. */", 2]
    ],
    caption: "1GB 경계 직후의 바이트 3개(＋510)로 5단계를 만든다."
  });
  card(s, 7.7, 1.6, 5.03, 2.5, C.tint2, C.lineC);
  s.addText("파일 바이트 레이아웃 (12주 그림 예고)", { x: 7.9, y: 1.74, w: 4.6, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  const zones = [["PENDING (1B)", 1.1, C.accSoft, C.acc], ["RESERVED (1B)", 1.25, C.tint], ["SHARED (510B)", 2.2, C.tint]];
  let zx = 7.9;
  zones.forEach(function (z) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: zx, y: 2.2, w: z[1], h: 0.6, rectRadius: 0.04, fill: { color: z[2] }, line: { color: z[3] || C.lineC, width: 0.8 } });
    s.addText(z[0], { x: zx, y: 2.2, w: z[1], h: 0.6, align: "center", valign: "middle", fontSize: 10.5, bold: z[3] === C.acc, fontFace: MONO, color: z[3] === C.acc ? "7A4A05" : C.txt, margin: 0 });
    zx += z[1] + 0.08;
  });
  s.addText("오프셋 0x40000000 = 1GB — 페이지 데이터(그 앞 1GB)와 절대 안 겹친다\nSHARED가 510바이트인 이유: 읽기 락 충돌을 줄이기 위한 세분화(12주 해설)", { x: 7.9, y: 3.0, w: 4.7, h: 1.0, fontSize: 11.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  bullets(s, [
    "같은 파일의 '서로 다른 바이트'를 fcntl(F_SETLK)으로 잠근다 — 특수한 락 API가 아니라 파일 바이트 범위 락",
    "1GB 경계라서 페이지와 충돌 없음 + 원자성은 바이트 단위 락이 보장",
    "실제 잠금 코드 unixLock(os_unix.c)의 전이 차트가 7장 화살표의 원본 — 12주 23장에서 발췌"
  ], M, 4.4, 12.1, 2.0, { fs: 13.5, gap: 8 });
  s.addNotes("부록 1 '락 상태 5단계 ↔ 12주 바이트 레이아웃 연결'의 예비 판. 0x40000000=1,073,741,824. fcntl 락의 원자성: 커널이 보장하는 유일한 부분 — 여기서 '원자 커밋의 씨앗'이 시작.");
})();

(function () { // 70. 과제 — 크래시 매트릭스
  const s = newSlide();
  chrome(s, { kicker: "예비 · 심화", title: "예비 — 과제: 나만의 크래시 매트릭스", type: "T2 개념" });
  const steps = [
    ["1", "fifo 기법(44장)으로 저널 모드 2회 실험: ① INSERT 후 커밋 전 kill ② COMMIT까지 넣고 kill — count 결과 비교"],
    ["2", "WAL 모드로 동일 2회 — 총 4케이스의 count·integrity_check·남은 파일(-journal/-wal/-shm) 기록"],
    ["3", "22장 표의 어느 행에 해당했는지 표시 — 예측과 어긋난 경우 그 시점을 hexdump로 재현 설명"],
    ["4", "(보너스) 커밋 전 -journal를 cp로 떠 두고 hexdump — 61장 단면(매직·원본 페이지) 직접 확인"]
  ];
  steps.forEach(function (st, i) {
    const y = 1.75 + i * 1.08;
    card(s, M, y, 12.13, 0.94, i === 3 ? C.accSoft : C.tint2, i === 3 ? C.acc : C.lineC);
    s.addText(st[0], { x: M + 0.25, y: y, w: 0.7, h: 0.94, align: "center", valign: "middle", fontSize: 26, bold: true, fontFace: KR, color: i === 3 ? C.acc : C.pri, margin: 0 });
    s.addText(st[1], { x: M + 1.15, y: y, w: 10.8, h: 0.94, valign: "middle", fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.15, margin: 0 });
  });
  noteChip(s, M, 6.25, 11.5, "제출: 결과표 1장(텍스트 PDF). 채점 기준 = 예측(22장)과의 대조 정확성 — 오늘 배운 것의 복습이 전부다.");
  s.addNotes("핵심은 '① 커밋 전 vs ② 커밋 후' 비교 — 저널은 둘 다 count=1·2가 아니라 1·2? 아니, 저널 ②는 커밋 후니 count=2. 4케이스가 (1,2)/(1,2)? 저널 ①=1, 저널 ②=2, WAL ①=1, WAL ②=2로 같아 보이지만 '남는 파일'과 재생 로그가 다르다 — 그 차이를 보고하게 하는 것.");
})();

// ============================================================ 다크 예비 (71~72)
(function () { // 71. 다크 예비 — 시연 실패 대안
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "시연 여의치 않을 때 — 녹화와 슬라이드로", type: "예비" });
  const its = [
    ["kill 타이밍이 안 맞으면", "fifo가 막혔는지 확인(ls -l /tmp/f) 후 재주입 — 실패 시 녹화 영상(수업 전 촬영)으로 대체"],
    ["터미널 사고(잡 rebuild)", "jobs로 확인 후 kill -9 %1 대신 kill -9 $(jobs -p) — PID를 직접 지목"],
    ["/tmp/db 망가졌으면", "44장 준비 명령 3줄로 10초 재생성 — seed·실측 크기는 결정적(항상 같다)"],
    ["결과가 표와 안 맞으면", "그 자체가 교재: 어느 단계에서 죽었는지(22장)부터 함께 추론 — 정답 아닌 관찰이 목적"]
  ];
  its.forEach(function (it, i) {
    const x = M + (i % 2) * 6.2, y = 1.8 + Math.floor(i / 2) * 2.15;
    card(s, x, y, 5.93, 1.95, C.inkCard, C.inkSoft);
    s.addText(it[0], { x: x + 0.22, y: y + 0.16, w: 5.5, h: 0.36, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
    s.addText(it[1], { x: x + 0.22, y: y + 0.56, w: 5.55, h: 1.25, fontSize: 12.5, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.22, margin: 0 });
  });
  s.addNotes("다크 예비 1 — kill 타이밍 실패 대비 녹화(계획서 지시). 슬라이드의 실측 숫자가 이미 정답 기록 — 터미널은 확인용이라는 원칙(10주와 동일).");
})();

(function () { // 72. 다크 예비 — Q&A
  const s = newSlide(true);
  chrome(s, { dark: true, kicker: "예비", title: "예비 종료 — 남은 시간 질문 받기", type: "예비" });
  s.addText("오늘 배운 것으로 이미 답할 수 있는 질문들", { x: M, y: 1.8, w: 9, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  const qs = [
    "-journal 파일을 직접 열어볼 수 있나? — 예: 트랜잭션 중 cp 후 hexdump — 매직·원본 페이지가 보인다(61·70장)",
    "WAL 모드에서 SELECT는 어디서 읽나? — DB와 -wal의 병합: wal-index가 최신 프레임을 알려준다(29·30장)",
    "-wal이 계속 커지면 어쩌나? — 체크포인트(자동 1,000페이지)와 읽기 슬롯의 타협(32·59장)",
    "저널은 왜 '삭제'까지가 커밋인가? — 되돌릴 재료가 사라져야 확정 — 불변식 5·7(20·23장)",
    "두 프로세스가 동시에 쓰면? — RESERVED는 하나 — database is locked(57장)"
  ];
  qs.forEach(function (q, i) {
    const y = 2.4 + i * 0.82;
    card(s, M, y, 12.13, 0.7, C.inkCard, C.inkSoft);
    s.addText(q, { x: M + 0.28, y: y, w: 11.6, h: 0.7, valign: "middle", fontSize: 13, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.1, margin: 0 });
  });
  s.addNotes("다크 예비 2 — Q&A 유도용. 각 질문 오른쪽 괄호가 오늘 몇 장으로 답되는지 — 지목하며 복습 효과.");
})();

p.writeFile({ fileName: "../decks/week11.pptx" }).then(function () {
  console.log("week11 ok — slides:", lib.pageNo());
  if (lib.pageNo() !== 72) { console.error("SLIDE COUNT MISMATCH"); process.exit(1); }
});
