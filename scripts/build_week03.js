// week03 deck — SQLite 소스 분석 강의 3주차 "쿼리 하나의 일생" (72장)
// 데이터: deck-data.json + 3.54.1 빌드 실측 (EXPLAIN, gdb bt)
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");
const D = require("./deck-data.json");

const p = new pptxgen();
p.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
p.author = "SQLite 소스 분석";
p.title = "3주 — 쿼리 하나의 일생";

const lib = makeLib(p, { week: 3, foot: "SQLite 소스 분석 · 3주 — 쿼리 하나의 일생", total: 72 });
const W = lib.W, M = lib.M, C = lib.C, KR = lib.KR, MONO = lib.MONO;
const sh = lib.sh;

// ============================================================ 공통 자재
// 예시 쿼리 (15주 고정)
const Q3 = [
  ["CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 0],
  ["INSERT INTO t VALUES (1,'hello'),(2,'world');", 0],
  ["SELECT b FROM t WHERE a = 2;", 1]
];
// EXPLAIN 실측 (3.54.1, 주석 포함 빌드 그대로)
const EXPLAIN = [
  ["addr  opcode         p1    p2    p3    p4             p5  comment", 2],
  ["----  -------------  ----  ----  ----  -------------  --  -------------", 2],
  ["0     Init           0     7     0                    0   Start 7", 0],
  ["1     OpenRead       0     2     0     2              0   root=2", 0],
  ["2     Integer        2     1     0                    0   r[1]=2", 0],
  ["3     SeekRowid      0     6     1                    0   rowid=r1", 0],
  ["4     Column         0     1     2                    0   r2=col 1", 0],
  ["5     ResultRow      2     1     0                    0   out r2", 0],
  ["6     Halt           0     0     0                    0", 0],
  ["7     Transaction    0     0     1     0              1   no jrnl", 0],
  ["8     Goto           0     1     0                    0", 0]
];
// gdb 실측 (bt 8, -O2 -g 빌드) — 표시용 논리 프레임 (인라인 중복 제거)
const BT1 = ["main", "process_input", "runOneSqlLine", "shell_exec", "sqlite3_prepare_v2"];
const BT2 = ["sqlite3RunParser", "sqlite3Prepare", "sqlite3LockAndPrepare", "sqlite3_prepare_v2", "shell_exec", "runOneSqlLine", "process_input", "main"];
const BT3 = ["sqlite3VdbeExec", "sqlite3Step", "sqlite3_step", "sqlite3_format_query_result", "shell_exec", "runOneSqlLine", "process_input", "main"];
const BT4 = ["sqlite3BtreeTableMoveto", "sqlite3VdbeExec(OP_SeekRowid)", "sqlite3Step", "sqlite3_step", "sqlite3_format_query_result", "shell_exec", "runOneSqlLine", "process_input", "main"];
const BT5 = ["unixRead", "sqlite3OsRead", "readDbPage", "getPageNormal", "sqlite3PagerGet", "getAndInitPage", "moveToRoot", "sqlite3BtreeTableMoveto", "…(bp4와 동일하게 이어짐)"];

// 그림 C — 쿼리 하나의 일생. o = {weeks:bool, layer:bool, api:bool}
// 라벨 없는 판(기본): API 5단 + 변신 7단계 이름만. weeks=true 주차 스티커, layer=true 계층 번호
function diagramC(s, o) {
  o = o || {};
  const stages = ["SQL 텍스트", "토큰 배열", "Select/Expr 트리", "VDBE 바이트코드", "커서 이동", "페이지 버퍼", "pread(2)"];
  const stageFiles = ["(입력)", "tokenize.c", "parse.y", "vdbeaux.c", "vdbe.c", "pcache.c", "os_unix.c"];
  const apiBox = [
    ["쉘 — API 사용자", "shell.c : main() → process_input()"],
    ["컴파일", "sqlite3_prepare_v2()"],
    ["실행", "sqlite3_step()"],
    ["행 읽기", "sqlite3_column_text()"],
    ["정리", "sqlite3_finalize()"]
  ];
  // 상단 API 5박스
  const bw = 2.24, gap = 0.14, x0 = M, y1 = 1.62;
  apiBox.forEach(function (b, i) {
    const x = x0 + i * (bw + gap);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y1, w: bw, h: 0.92, rectRadius: 0.05, fill: { color: i === 0 ? C.tint : (i === 4 ? C.tint2 : "FFFFFF") }, line: { color: i === 0 ? C.pri : C.lineC, width: i === 0 ? 1.1 : 0.8 }, shadow: sh() });
    s.addText(b[0], { x: x, y: y1 + 0.08, w: bw, h: 0.34, align: "center", fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(b[1], { x: x + 0.06, y: y1 + 0.44, w: bw - 0.12, h: 0.42, align: "center", fontSize: 9.5, fontFace: MONO, color: C.mut, valign: "top", margin: 0 });
    if (i < 4) lib.arrowR(s, x + bw + 0.005, y1 + 0.46, gap - 0.01);
  });
  // 연결: prepare → 1~3단계, step → 4~6단계, column → 행, finalize → 종료
  const sw = 1.58, sgap = 0.155, sx0 = M, y2 = 3.3;
  function spanArrow(fromApiIdx, st, en, label) {
    const xa = x0 + fromApiIdx * (bw + gap) + bw / 2;
    const xs = sx0 + st * (sw + sgap), xe = sx0 + en * (sw + sgap) + sw;
    const xm = (xs + xe) / 2;
    s.addShape(p.shapes.LINE, { x: xa, y: y1 + 0.92, w: 0, h: 0.38, line: { color: C.mut, width: 1.1, endArrowType: "none" } });
    s.addShape(p.shapes.LINE, { x: xm, y: y1 + 1.3, w: 0, h: 0.34, line: { color: C.mut, width: 1.1, endArrowType: "triangle" } });
    s.addShape(p.shapes.LINE, { x: Math.min(xa, xm), y: y1 + 1.3, w: Math.abs(xm - xa), h: 0, line: { color: C.mut, width: 1.1 } });
    if (label) s.addText(label, { x: xm - 0.85, y: y1 + 0.98, w: 1.7, h: 0.26, align: "center", fontSize: 9.5, fontFace: KR, color: C.mut, margin: 0 });
  }
  spanArrow(1, 1, 3, "prepare가 만든다");
  spanArrow(2, 4, 6, "step이 내려간다");
  // 7단계 칩
  const layerNo = [null, 1, 2, 3, 4, 5, 6]; // ②③④⑤⑥⑦ (idx→LAYERS index)
  const weekStk = ["", "4주", "5주", "6·9주", "7주", "10주", "11주·12주"];
  stages.forEach(function (st, i) {
    const x = sx0 + i * (sw + sgap);
    const li = layerNo[i];
    const lc = li == null ? C.mut : lib.LAYERS[li][3];
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y2, w: sw, h: 0.78, rectRadius: 0.05, fill: { color: li == null ? C.tint2 : lc, transparency: o.layer ? 10 : 82 }, line: { color: lc, width: o.layer ? 1.3 : 0.8 } });
    s.addText(st, { x: x + 0.03, y: y2 + 0.06, w: sw - 0.06, h: 0.4, align: "center", fontSize: 11.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    if (o.layer && li != null) {
      s.addText("①②③④⑤⑥⑦⑧".substr(li * 2 + 2, 1), { x: x + 0.03, y: y2 + 0.44, w: sw - 0.06, h: 0.3, align: "center", fontSize: 11, bold: true, fontFace: KR, color: lc, margin: 0 });
    } else if (!o.weeks) {
      s.addText(stageFiles[i], { x: x + 0.03, y: y2 + 0.44, w: sw - 0.06, h: 0.3, align: "center", fontSize: 9, fontFace: MONO, color: C.mut, margin: 0 });
    }
    if (o.weeks) {
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + 0.14, y: y2 + 0.86, w: sw - 0.28, h: 0.32, rectRadius: 0.04, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.7 } });
      s.addText(weekStk[i] || "입력", { x: x + 0.14, y: y2 + 0.86, w: sw - 0.28, h: 0.32, align: "center", valign: "middle", fontSize: 9.5, bold: true, fontFace: KR, color: "7A4A05", margin: 0 });
    }
    if (i < 6) lib.arrowR(s, x + sw + 0.005, y2 + 0.39, sgap - 0.01);
  });
  // column/finalize 수직 연결 (행 소비·정리)
  s.addShape(p.shapes.LINE, { x: x0 + 3 * (bw + gap) + bw / 2, y: y1 + 0.92, w: 0, h: 0.72, line: { color: C.mut, width: 1.1, dashType: "dash", endArrowType: "triangle" } });
  s.addText("산출 행 소비", { x: x0 + 3 * (bw + gap) + 0.1, y: y1 + 1.42, w: 1.6, h: 0.26, fontSize: 9.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x0 + 4 * (bw + gap) + bw / 2, y: y1 + 0.92, w: 0, h: 0.72, line: { color: C.mut, width: 1.1, dashType: "dash", endArrowType: "triangle" } });
  s.addText("Vdbe 해제·재사용", { x: x0 + 4 * (bw + gap) + 0.06, y: y1 + 1.42, w: 1.7, h: 0.26, fontSize: 9.5, fontFace: KR, color: C.mut, margin: 0 });
}
// 미니 gdb 스택 카드 (T6/T4용): frames 문자열 배열, top=true면 #0을 강조색으로
function btCard(s, x, y, w, h, title, frames, fs) {
  fs = fs || 10.5;
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: h, rectRadius: 0.05, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
  s.addText(title, { x: x + 0.16, y: y + 0.09, w: w - 0.32, h: 0.28, fontSize: 10.5, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addShape(p.shapes.LINE, { x: x + 0.16, y: y + 0.4, w: w - 0.32, h: 0, line: { color: "22344B", width: 0.75 } });
  const items = frames.map(function (f, i) {
    return { text: "#" + i + "  " + f, options: { breakLine: true, color: i === 0 ? C.codeHl : (i === frames.length - 1 ? C.codeMut : C.codeTx) } };
  });
  s.addText(items, { x: x + 0.16, y: y + 0.46, w: w - 0.3, h: h - 0.56, fontSize: fs, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.1, margin: 0 });
}

// T5 추적 표준 레이아웃(높이 지정판) — deck-lib trace와 같은 모양, 코드 카드 h 조절 가능
function trace2(s, o) {
  const sx = M, sw = 3.0, cw = W - 2 * M - sw - 0.4, h = o.h || 4.45;
  s.addText("호출 스택", { x: sx, y: 1.5, w: sw, h: 0.32, fontSize: 12, bold: true, fontFace: KR, color: C.mut, margin: 0 });
  const n = o.stack.length, fh = 0.52, fg = 0.14, sy0 = 1.9;
  o.stack.forEach(function (f, i) {
    const y = sy0 + i * (fh + fg);
    const cur = f[2] === "cur";
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: sx, y: y, w: sw, h: fh, rectRadius: 0.05, fill: { color: cur ? C.acc : (i % 2 ? C.tint2 : C.tint) }, line: { color: cur ? C.acc : C.lineC, width: cur ? 1.2 : 0.6 } });
    s.addText(f[0], { x: sx + 0.14, y: y + 0.03, w: sw - 0.28, h: 0.26, fontSize: 11.5, bold: true, fontFace: MONO, color: cur ? "FFFFFF" : C.txt, margin: 0 });
    s.addText(f[1], { x: sx + 0.14, y: y + 0.28, w: sw - 0.28, h: 0.22, fontSize: 9.5, fontFace: MONO, color: cur ? "FFF6E8" : C.mut, margin: 0 });
    if (i < n - 1) lib.arrowD(s, sx + 0.35, y + fh + 0.005, fg - 0.02);
  });
  lib.codeCard(s, { x: sx + sw + 0.4, y: 1.5, w: cw, h: h, file: o.file, lines: o.lines, fs: o.fs || 13 });
  // 캡션은 우하단 단계칩(W-M-1.5=11.23) 좌측으로 폭 제한해 한 줄로
  if (o.caption) s.addText(o.caption, { x: sx + sw + 0.42, y: 1.5 + h + 0.09, w: cw - 1.62, h: 0.36, fontSize: 11.5, fontFace: KR, color: C.mut, valign: "top", margin: 0 });
  if (o.step) {
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, rectRadius: 0.05, fill: { color: C.ink } });
    s.addText("단계 " + o.step, { x: W - M - 1.5, y: 6.5, w: 1.5, h: 0.4, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  }
}

// ============================================================ T1 로드맵 (1~4)
(function () { // 1. 다크 제목
  const s = lib.newSlide(true);
  s.addText("SQLite 소스 분석 — 15주 코스 · P1 들어가기 (3/3)", { x: M, y: 1.72, w: 9, h: 0.4, fontSize: 14, fontFace: KR, color: C.codeHl, charSpacing: 2, margin: 0 });
  s.addText("쿼리 하나의\n일생", { x: M, y: 2.14, w: 9.2, h: 1.9, fontSize: 47, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.04, margin: 0 });
  s.addText("3주 — SELECT 한 줄이 텍스트에서 pread(2)까지 내려가는 전경", { x: M, y: 4.14, w: 9.6, h: 0.44, fontSize: 18, fontFace: KR, color: C.lmut, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.82, w: 6.15, h: 0.62, rectRadius: 0.07, fill: { color: C.inkCard }, line: { color: C.acc, width: 1.2 } });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M + 0.25, y: 4.82, w: 5.7, h: 0.62, fontSize: 13.5, fontFace: MONO, color: "FFFFFF", valign: "middle", margin: 0 });
  s.addText("이 추적 경로가 남은 12주의 목차다 — 모든 수치·스택은 오늘 빌드에서 실측", { x: M, y: 5.72, w: 10.5, h: 0.36, fontSize: 12.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addText("03", { x: 9.1, y: 1.15, w: 4.0, h: 4.2, fontSize: 210, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addText(lib.VER + " · 3주차/15 · 1/72", { x: W - M - 5.4, y: 7.08, w: 5.4, h: 0.28, align: "right", fontSize: 9.5, fontFace: MONO, color: C.lmut, margin: 0 });
  s.addText("SQLite 소스 분석 · 3주 — 쿼리 하나의 일생", { x: M, y: 7.08, w: 6.4, h: 0.28, fontSize: 9.5, fontFace: KR, color: C.lmut, margin: 0 });
  s.addNotes("P1의 마지막 주. 오늘 확립하는 T5 추적 레이아웃(좌 스택/우 코드/하단 단계)을 이후 12개 덱이 그대로 쓴다.");
})();

(function () { // 2. 그림 A — 순서
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "15주 진행 순서 — P1의 마지막 상자", type: "T1 로드맵" });
  lib.diagramA(s, 3);
  lib.noteChip(s, M, 6.42, 10.2, "P1 완료 주 — 오늘 지나온 경로(①→⑤, ⑥ 문턱)가 4~12주의 목차가 된다. 다음 주부터 P2: ②부터 한 칸씩.");
  s.addNotes("3주 상자만 주황. 4~8주가 오늘 경로를 계층별로 확대하는 주들임을 짚는다.");
})();

(function () { // 3. 그림 B — 계층 ①→⑤
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "오늘의 계층 — ① Interface에서 ⑤ VDBE까지", type: "T1 로드맵" });
  lib.diagramB(s, [0, 1, 2, 3, 4], "오늘은 ①~⑤ 관통, ⑥ B-Tree는 sqlite3BtreeTableMoveto() 호출에서 문턱만(37장). 파일·함수명은 3.54.1 기준.");
  s.addNotes("②③④는 prepare 안에서, ⑤는 step 안에서 지난다. 아래 3계층은 9~12주에 아래에서 위로 다시 만난다.");
})();

(function () { // 4. 지난주 질문 회수 + 예시 쿼리 공포
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "로드맵", title: "지난주 질문 회수 — 그리고 15주 내내 쓸 쿼리", type: "T1 로드맵" });
  const qs = [["Q1", "open은 SQL을 파싱하는가?", "안 한다 — open은 연결·VFS·B-tree만 (2주 openDatabase)"],
              ["Q2", "open은 계층 몇 개를 지나나?", "4개 — ①⑧⑥④를 동시에 (2주 그림 B 경로표시판)"]];
  qs.forEach(function (q, i) {
    const y = 1.58 + i * 0.78;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 6.1, h: 0.66, rectRadius: 0.05, fill: { color: C.tint2 }, line: { color: C.lineC, width: 0.7 } });
    s.addText(q[0] + "  " + q[1], { x: M + 0.2, y: y + 0.05, w: 5.7, h: 0.3, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 0.52, y: y + 0.34, w: 5.5, h: 0.3, fontSize: 11.5, fontFace: KR, color: C.ok, margin: 0 });
  });
  s.addText("그럼 파싱과 실행은 언제? — 오늘이 그 답이다", { x: M, y: 3.3, w: 6.1, h: 0.36, fontSize: 14.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  // 예시 쿼리 카드
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 3.82, w: 6.1, h: 1.62, rectRadius: 0.06, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
  s.addText("SQLite 3.54.1 — 예시 쿼리 (15주 고정)", { x: M + 0.22, y: 3.96, w: 5.6, h: 0.28, fontSize: 10.5, fontFace: MONO, color: C.codeHl, margin: 0 });
  const qItems = Q3.map(function (L) { return { text: L[0], options: { breakLine: true, color: L[1] ? C.codeHl : C.codeTx } }; });
  s.addText(qItems, { x: M + 0.22, y: 4.3, w: 5.7, h: 1.05, fontSize: 12, fontFace: MONO, valign: "top", lineSpacingMultiple: 1.18, margin: 0 });
  lib.bullets(s, [
    "이 테이블 t·이 SELECT가 15주 내내 재등장 — 오늘 이 한 줄을 끝까지 따라간다",
    "실측 도구: ./sqlite3 :memory: 의 EXPLAIN과 gdb 브레이크포인트 5개",
    "정답은 외울 게 아니라 경로에서 읽힌다 — 커서를 올리면 매주 다시 나온다"
  ], 7.05, 1.7, 5.7, 2.6, { fs: 13.5, gap: 9 });
  lib.weekTrack(s, 3, "3주차 — P1 들어가기 마지막 · 오늘 지나온 길이 4~12주의 목차");
})();

// ============================================================ T2 왜 (5~8)
(function () { // 5. 컴파일하고 실행한다
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "왜 이 관점인가", title: "\"컴파일하고 실행한다\" — SQL도 언어다", type: "T2 개념" });
  s.addText("SELECT는 명령이 아니라\n프로그램이다", { x: M, y: 1.75, w: 7.2, h: 1.5, fontSize: 34, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.08, margin: 0 });
  const two = [["prepare = 컴파일", "sqlite3_prepare_v2()", "SQL 텍스트 → VDBE 바이트코드\nEXPLAIN으로 보는 그 프로그램"],
               ["step = 실행", "sqlite3_step()", "바이트코드를 한 번 진행\n한 번에 행 하나 (SQLITE_ROW)"]];
  two.forEach(function (t, i) {
    const x = M + i * 6.15, y = 3.5, w = 5.95, h = 2.2;
    lib.card(s, x, y, w, h, i ? C.accSoft : C.tint, i ? C.acc : C.lineC);
    s.addText(t[0], { x: x + 0.3, y: y + 0.22, w: w - 0.6, h: 0.45, fontSize: 19, bold: true, fontFace: KR, color: i ? "9A5B08" : C.pri, margin: 0 });
    s.addText(t[1], { x: x + 0.3, y: y + 0.74, w: w - 0.6, h: 0.36, fontSize: 14, fontFace: MONO, color: C.txt, margin: 0 });
    s.addText(t[2], { x: x + 0.3, y: y + 1.18, w: w - 0.6, h: 0.85, fontSize: 13, fontFace: KR, color: i ? "7A4A05" : C.mut, lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("이 프레임 하나로 4~12주 전체가 읽힌다 — 토크나이저·파서·코드생성은 컴파일의 단계들, VDBE 이하는 실행의 단계들.", { x: M, y: 6.0, w: 11.6, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("C의 컴파일러와 비교해도 좋다: cc가 a.out을 만들듯 prepare가 Vdbe를 만든다. step은 a.out의 main 실행.");
})();

(function () { // 6. 그림 C — 라벨 없는 판
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "전체 경로", title: "그림 C — 쿼리 하나의 일생 (3주 판: 라벨 없음)", type: "T4 다이어그램" });
  diagramC(s, {});
  s.addText("위: 공개 API 5단 (2주 수명주기 회수) · 아래: 데이터의 7단 변신 — 3주판은 단계 이름까지만, 함수명 라벨은 미공개", { x: M, y: 5.6, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("같은 그림 3판의 첫 판 — 8주에 4~7주 라벨 추가, 15주에 전체 라벨 완성 (부록 다이어그램 재사용표)", { x: M, y: 6.0, w: 11.6, h: 0.35, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("파일·함수명은 3.54.1 기준", { x: W - M - 3.2, y: 6.45, w: 3.2, h: 0.28, align: "right", fontSize: 10, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 7. 그림 C + 계층 겹침
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "전체 경로", title: "같은 그림, 계층 겹쳐 보기 — ①→⑤·⑥ 문턱", type: "T4 다이어그램" });
  diagramC(s, { layer: true });
  lib.bullets(s, [
    "prepare 하나가 ②토크나이저 → ③파서 → ④코드생성을 차례로 지나 ⑤의 프로그램을 낳는다",
    "step은 ⑤VDBE가 ⑥커서를 통해 아래로 — 오늘은 sqlite3BtreeTableMoveto() 호출까지만 (⑥ 문턱)",
    "⑦⑧은 10~12주에 아래에서 위로 다시 만난다 — 같은 길, 반대 방향"
  ], M, 5.55, 11.7, 1.3, { fs: 12.5, gap: 5 });
})();

(function () { // 8. 오늘의 약속
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "오늘의 약속", title: "함수 이름을 외우지 말고 \"순서\"를 기억하라", type: "T2 개념" });
  s.addText("이름은 매주 다시 나온다.\n오래 남는 것은 흐름이다.", { x: M, y: 1.85, w: 8.6, h: 1.5, fontSize: 30, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "오늘 등장하는 함수 이름 약 20개 — 전부 4~12주에서 다시 만난다",
    "기억할 것은 3개 뿐: prepare가 프로그램을 만들고, step이 실행하고, 스택이 계층을 드러낸다",
    "EXPLAIN 표 한 장이면 오늘 배운 순서가 전부 코드로 남는다 (30~35장)"
  ], M, 3.65, 8.3, 1.9, { fs: 15 });
  lib.card(s, 9.35, 1.9, 3.4, 3.6, C.ink, C.ink);
  s.addText("T5", { x: 9.63, y: 2.15, w: 2.9, h: 0.55, fontSize: 26, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("오늘부터 추적(T5) 슬라이드가\n표준 레이아웃으로 고정된다\n\n좌: 호출 스택(현재 강조)\n우: 코드 발췌\n하단: 단계 n / m", { x: 9.63, y: 2.8, w: 2.9, h: 2.5, fontSize: 12.5, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.25, margin: 0 });
})();

// ============================================================ T5 추적 — 쉘 (9~12)
(function () { // 9. main
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 쉘에서 시작", title: "쉘은 API 사용자일 뿐 — main()", type: "T5 추적" });
  trace2(s, {
    h: 3.9,
    step: "1 / 16",
    stack: [["main()", "shell.c", "cur"]],
    file: "shell.c : main() — 꼬리 (대화형 진입부)",
    fs: 12.5,
    lines: [
      ["/* ...옵션 파싱·초기화 수백 줄 생략... */", 2],
      ["      data.in = 0;", 0],
      ["      open_db(&data, 0);", 0],
      ["      rc = process_input(&data, \"<stdin>\");", 1],
      ["      if( zHistory ){", 0],
      ["        shell_stifle_history(2000);", 0],
      ["        shell_write_history(zHistory);", 0],
      ["        sqlite3_free(zHistory);", 0],
      ["      }", 0],
      ["    }else{", 0],
      ["      data.in = stdin;", 0],
      ["      rc = process_input(&data, \"<stdin>\");", 1],
      ["    }", 0]
    ],
    caption: "해설: main()은 옵션을 파싱하고 open_db()로 연결을 연 뒤 process_input() 루프로 넘긴다 — 셸 스스로는 SQL을 이해하지 않는다."
  });
})();

(function () { // 10. process_input
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 쉘에서 시작", title: "한 줄의 여정 — process_input() → runOneSqlLine()", type: "T5 추적" });
  trace2(s, {
    h: 3.9,
    step: "2 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c", "cur"], ["runOneSqlLine()", "shell.c"]],
    file: "shell.c : process_input() — 문장 완성 지점",
    fs: 12.5,
    lines: [
      ["/* 입력 줄을 모아 ';'로 끝나는 문장을 완성 (루프 골격 생략) */", 2],
      ["    if( nSql && hasSemi && line_is_complete(zSql, nSql) ){", 0],
      ["      echo_group_input(p, zSql);", 0],
      ["      errCnt += runOneSqlLine(p, zSql, p->zInFile, startline);", 1],
      ["      nSql = 0;", 0],
      ["      ...", 2],
      ["    }else if( nSql && line_is_all_whitespace(zSql) ){", 0],
      ["      ...", 2],
      ["    }", 0],
      ["  if( nSql ){", 0],
      ["    /* This may be incomplete. Let the SQL parser deal with that. */", 2],
      ["    errCnt += runOneSqlLine(p, zSql, p->zInFile, startline);", 1],
      ["  }", 0]
    ],
    caption: "해설: 입력 줄 하나가 함수 하나로 대응된다 — 세미콜론을 만나면 문장 하나로 확정해 runOneSqlLine()에 넘긴다."
  });
})();

(function () { // 11. shell_exec
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 쉘에서 시작", title: "shell_exec() 도착 — 쉘의 심장", type: "T5 추적" });
  trace2(s, {
    h: 4.4,
    step: "3 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c", "cur"], ["shell_exec()", "shell.c"]],
    file: "shell.c : runOneSqlLine() — 실행 위임",
    fs: 12.5,
    lines: [
      ["static int runOneSqlLine(", 0],
      ["  ShellState *p,            /* Execution context */", 0],
      ["  char *zSql,               /* SQL to be run */", 0],
      ["  const char *zFilename,    /* Source file of the sql */", 0],
      ["  int startline             /* linenumber */", 0],
      ["){", 0],
      ["  int rc;", 0],
      ["  char *zErrMsg = 0;", 0],
      [" ", 0],
      ["  open_db(p, 0);", 0],
      ["  if( ShellHasFlag(p,SHFLG_Backslash) ) resolve_backslashes(zSql);", 0],
      ["  ...", 2],
      ["  BEGIN_TIMER(p);", 0],
      ["  rc = shell_exec(p, zSql, &zErrMsg);", 1],
      ["  END_TIMER(p);", 0]
    ],
    caption: "해설: 쉘의 모든 SQL은 shell_exec() 한 곳으로 모인다 — 이 함수가 prepare+step+출력을 묶는다. 다음 장에서 라이브러리로 들어간다."
  });
})();

(function () { // 12. 여기까지 스택
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · 쉘에서 시작", title: "여기까지의 스택 — 아직 ① Interface 안", type: "T4 다이어그램" });
  btCard(s, M, 1.7, 5.0, 1.65, "gdb bt — ① Interface (측정: bp1 진입 직전)", [
    "shell_exec()",
    "runOneSqlLine()",
    "process_input()",
    "main()"
  ], 12.5);
  lib.card(s, M, 3.62, 5.0, 0.95, C.tint, C.lineC);
  s.addText("측정 방법 — gdb에서 runOneSqlLine에 브레이크 후 bt (오늘 시연과 동일 스크립트)", { x: M + 0.25, y: 3.62, w: 4.5, h: 0.95, fontSize: 12.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
  lib.bullets(s, [
    "프레임 4개 전부 shell.c — 쉘은 아직 라이브러리(sqlite3.*) 밖에 있다",
    "2주 그림 B의 ① Interface 계층 안쪽에서만 움직이는 중",
    "다음 함수 호출(sqlite3_prepare_v2)이 경계를 넘는 순간이다"
  ], 6.1, 1.9, 6.6, 2.9, { fs: 14.5, gap: 12 });
  s.addText("쉘도 결국 'API를 쓰는 응용' — 여러분이 짜는 코드와 지위가 같다", { x: M, y: 5.05, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

// ============================================================ T5 추적 — prepare (13~23)
(function () { // 13. prepare_v2 진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "경계를 넘다 — sqlite3_prepare_v2()", type: "T5 추적" });
  trace2(s, {
    h: 4.2,
    step: "4 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c", "cur"]],
    file: "src/prepare.c : sqlite3_prepare_v2()",
    fs: 12.5,
    lines: [
      ["int sqlite3_prepare_v2(", 0],
      ["  sqlite3 *db,              /* Database handle. */", 0],
      ["  const char *zSql,         /* UTF-8 encoded SQL statement. */", 0],
      ["  int nBytes,               /* Length of zSql in bytes. */", 0],
      ["  sqlite3_stmt **ppStmt,    /* OUT: A pointer to the statement */", 0],
      ["  const char **pzTail       /* OUT: End of parsed string */", 0],
      ["){", 0],
      ["  int rc;", 0],
      ["  /* EVIDENCE-OF: R-37923-12173 ... works exactly the same as", 2],
      ["  ** sqlite3_prepare_v3() with a zero prepFlags parameter. */", 2],
      ["  rc = sqlite3LockAndPrepare(db,zSql,nBytes,SQLITE_PREPARE_SAVESQL,0,", 1],
      ["                             ppStmt,pzTail);", 1],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "해설: 래퍼다 — 실제 일은 sqlite3LockAndPrepare()에 위임. 위치는 vdbeapi.c가 아니라 prepare.c (3.54.1 실측, 63장 버전 노트)."
  });
})();

(function () { // 14. LockAndPrepare 1 — mutex
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "sqlite3LockAndPrepare() ① — 뮤텍스 획득", type: "T5 추적" });
  trace2(s, {
    h: 4.4,
    step: "5 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3LockAndPrepare()", "prepare.c", "cur"]],
    file: "src/prepare.c : sqlite3LockAndPrepare()",
    fs: 12.5,
    lines: [
      ["static int sqlite3LockAndPrepare(", 0],
      ["  sqlite3 *db, const char *zSql, int nBytes, u32 prepFlags,", 0],
      ["  Vdbe *pOld, sqlite3_stmt **ppStmt, const char **pzTail", 0],
      ["){", 0],
      ["  int rc;", 0],
      [" ", 0],
      ["  *ppStmt = 0;", 0],
      ["  if( !sqlite3SafetyCheckOk(db)||zSql==0 ){", 0],
      ["    return SQLITE_MISUSE_BKPT;", 0],
      ["  }", 0],
      ["  sqlite3_mutex_enter(db->mutex);", 1],
      ["  sqlite3BtreeEnterAll(db);", 1],
      ["  do{", 0],
      ["    /* Make multiple attempts to compile the SQL, ... */", 2],
      ["    rc = sqlite3Prepare(db, zSql, nBytes, prepFlags, pOld, ppStmt, pzTail);", 0]
    ],
    caption: "해설: 이름의 'Lock'이 뮤텍스 — 1주에 세운 가설 \"prepare는 뮤텍스를 잡을 것이다\"의 확인 장면."
  });
  lib.noteChip(s, M, 6.52, 8.3, "1주 13장 가설 회수 — grep mutex → prepare.c, 정확히 이 줄에서 적중");
})();

(function () { // 15. LockAndPrepare 2 — 재시도 루프
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "sqlite3LockAndPrepare() ② — 재시도 루프와 잠금 해제", type: "T5 추적" });
  lib.trace(s, {
    step: "6 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3LockAndPrepare()", "prepare.c", "cur"]],
    file: "src/prepare.c : sqlite3LockAndPrepare() — 루프와 퇴장",
    fs: 12.5,
    lines: [
      ["  do{", 0],
      ["    rc = sqlite3Prepare(db, zSql, nBytes, prepFlags, pOld, ppStmt, pzTail);", 0],
      ["    assert( rc==SQLITE_OK || *ppStmt==0 );", 0],
      ["    if( rc==SQLITE_OK || db->mallocFailed ) break;", 0],
      ["    cnt++;", 0],
      ["  }while( (rc==SQLITE_ERROR_RETRY && ALWAYS(cnt<=SQLITE_MAX_PREPARE_RETRY))", 1],
      ["       || (rc==SQLITE_SCHEMA && (sqlite3ResetOneSchema(db,-1), cnt)==1) );", 1],
      ["  sqlite3BtreeLeaveAll(db);", 0],
      ["  assert( rc!=SQLITE_ERROR_RETRY );", 0],
      ["  rc = sqlite3ApiExit(db, rc);", 0],
      ["  db->busyHandler.nBusy = 0;", 0],
      ["  sqlite3_mutex_leave(db->mutex);", 1],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "해설: 컴파일이 SQLITE_SCHEMA(스키마 변경)로 실패하면 스키마를 리셋하고 딱 한 번 더 — enter/leave 사이에서 모든 일이 일어난다."
  });
})();

(function () { // 16. sqlite3Prepare 1 — Parse 객체
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "sqlite3Prepare() ① — Parse 객체 기동", type: "T5 추적" });
  lib.trace(s, {
    step: "7 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3LockAndPrepare()", "prepare.c"], ["sqlite3Prepare()", "prepare.c", "cur"]],
    file: "src/prepare.c : sqlite3Prepare() — 머리",
    fs: 12.5,
    lines: [
      ["  int rc = SQLITE_OK;       /* Result code */", 0],
      ["  int i;                    /* Loop counter */", 0],
      ["  Parse sParse;             /* Parsing context */", 1],
      [" ", 0],
      ["  /* sqlite3ParseObjectInit(&sParse, db); // inlined for performance */", 2],
      ["  memset(PARSE_HDR(&sParse), 0, PARSE_HDR_SZ);", 1],
      ["  memset(PARSE_TAIL(&sParse), 0, PARSE_TAIL_SZ);", 1],
      ["  sParse.pOuterParse = db->pParse;", 0],
      ["  db->pParse = &sParse;", 0],
      ["  sParse.db = db;", 0],
      ["  if( pReprepare ){", 0],
      ["    sParse.pReprepare = pReprepare;", 0],
      ["    sParse.explain = sqlite3_stmt_isexplain((sqlite3_stmt*)pReprepare);", 0],
      ["  }else{", 0],
      ["    assert( sParse.pReprepare==0 );", 0]
    ],
    caption: "해설: 2주에 선언만 봤던 struct Parse가 스택 객체로 살아 움직이는 첫 순간 — 파싱+코드생성의 작업대."
  });
})();

(function () { // 17. sqlite3Prepare 2 — RunParser 기동
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "sqlite3Prepare() ② — 파서 기동 sqlite3RunParser()", type: "T5 추적" });
  trace2(s, {
    h: 4.3,
    step: "8 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3LockAndPrepare()", "prepare.c"], ["sqlite3Prepare()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c", "cur"]],
    file: "src/prepare.c : sqlite3Prepare() — 파서 호출부",
    fs: 12.5,
    lines: [
      ["  if( nBytes>=0 && (nBytes==0 || zSql[nBytes-1]!=0) ){", 0],
      ["    char *zSqlCopy;", 0],
      ["    ...", 2],
      ["    zSqlCopy = sqlite3DbStrNDup(db, zSql, nBytes);", 0],
      ["    if( zSqlCopy ){", 0],
      ["      sqlite3RunParser(&sParse, zSqlCopy);", 1],
      ["      sParse.zTail = &zSql[sParse.zTail-zSqlCopy];", 0],
      ["      sqlite3DbFree(db, zSqlCopy);", 0],
      ["    }else{", 0],
      ["      sParse.zTail = &zSql[nBytes];", 0],
      ["    }", 0],
      ["  }else{", 0],
      ["    sqlite3RunParser(&sParse, zSql);", 1],
      ["  }", 0],
      ["  assert( 0==sParse.nQueryLoop );", 0]
    ],
    caption: "해설: sqlite3RunParser()는 tokenize.c에 있다(3.54.1) — ②③ 문턱, 본체는 4·5주."
  });
})();

(function () { // 18. 스키마 지연 로드 (실측 순서)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "스키마는 지연 로드다 — 파서 안에서 읽힌다", type: "T5 추적" });
  trace2(s, {
    h: 4.05,
    step: "9 / 16",
    stack: [["sqlite3RunParser()", "tokenize.c", "cur"], ["sqlite3Parser()", "★parse.c"], ["yy_reduce()", "★parse.c"], ["sqlite3StartTable()", "build.c"], ["sqlite3ReadSchema()", "prepare.c"], ["sqlite3Init()", "prepare.c"], ["sqlite3InitOne()", "prepare.c"], ["sqlite3_exec()", "legacy.c"]],
    file: "src/prepare.c : sqlite3Prepare() — 파싱 후 검사",
    fs: 12.5,
    lines: [
      ["  if( sParse.rc!=SQLITE_OK && sParse.rc!=SQLITE_DONE ){", 0],
      ["    if( sParse.checkSchema && db->init.busy==0 ){", 0],
      ["      schemaIsValid(&sParse);", 1],
      ["    }", 0],
      ["    if( sParse.pVdbe ){", 0],
      ["      sqlite3VdbeFinalize(sParse.pVdbe);", 0],
      ["    }", 0],
      ["    ...", 2],
      ["  }else{", 0],
      ["    assert( sParse.zErrMsg==0 );", 0],
      ["    *ppStmt = (sqlite3_stmt*)sParse.pVdbe;", 1],
      ["    rc = SQLITE_OK;", 0],
      ["    sqlite3ErrorClear(db);", 0],
      ["  }", 0]
    ],
    caption: "해설(실측): 스키마 로드는 파서가 이름을 만난 순간 중첩 발생 — 6주 상세."
  });
})();

(function () { // 19. RunParser 개관
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "sqlite3RunParser() — 토큰 하나, 파서 하나", type: "T5 추적" });
  trace2(s, {
    h: 4.55,
    step: "10 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["sqlite3LockAndPrepare()", "prepare.c"], ["sqlite3Prepare()", "prepare.c"], ["sqlite3RunParser()", "tokenize.c", "cur"]],
    file: "src/tokenize.c : sqlite3RunParser() — 루프 핵심",
    fs: 12.5,
    lines: [
      ["int sqlite3RunParser(Parse *pParse, const char *zSql){", 0],
      ["  int nErr = 0;      /* Number of errors encountered */", 0],
      ["  ...", 2],
      ["  while( 1 ){", 0],
      ["    n = sqlite3GetToken((u8*)zSql, &tokenType);", 1],
      ["    ...   /* 공백·주석 건너뛰기, 길이 검사 (생략) */", 2],
      ["    pParse->sLastToken.z = zSql;", 0],
      ["    pParse->sLastToken.n = (u32)n;", 0],
      ["    sqlite3Parser(pEngine, tokenType, pParse->sLastToken);", 1],
      ["    lastTokenParsed = tokenType;", 0],
      ["    zSql += n;", 0],
      ["    if( pParse->rc!=SQLITE_OK ) break;", 0],
      ["  }", 0],
      ["  ...", 2],
      ["  return nErr;", 0],
      ["}", 0]
    ],
    caption: "해설: 'get→파서→get→파서' — 토크나이저가 당겨지는(pull) 유일한 자리, 4주에 전체를 연다."
  });
})();

(function () { // 20. 파서 액션의 도착지
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "파서 액션의 도착지 — yy_reduce() 안에서", type: "T5 추적" });
  trace2(s, {
    h: 3.25,
    step: "11 / 16",
    stack: [["yy_reduce()", "★parse.c", "cur"], ["sqlite3Parser()", "★parse.c"], ["sqlite3RunParser()", "tokenize.c"], ["sqlite3Prepare()", "prepare.c"], ["sqlite3LockAndPrepare()", "prepare.c"], ["sqlite3_prepare_v2()", "prepare.c"], ["shell_exec()", "shell.c"], ["runOneSqlLine()", "shell.c"]],
    file: "gdb 실측 — CREATE 문 재파싱 시의 액션 프레임",
    fs: 12,
    lines: [
      ["(gdb) break sqlite3RunParser ; continue", 2],
      ["Breakpoint 2, sqlite3RunParser (", 0],
      ["    zSql=\"CREATE TABLE x(type text,name text,tbl_name text,rootpage int,sql text)\")", 0],
      ["(gdb) bt 8", 0],
      ["#0  sqlite3RunParser      tokenize.c", 1],
      ["#1  sqlite3Prepare       prepare.c", 1],
      ["#2  sqlite3InitCallback  prepare.c   ← 스키마 행이 도착하는 곳", 0],
      ["#3  sqlite3InitOne        prepare.c", 0],
      ["#5  sqlite3ReadSchema    prepare.c", 0],
      ["#6  yy_reduce            parse.c     ← 문법 규칙 액션", 1],
      ["#7  sqlite3Parser        parse.c", 0]
    ],
    caption: "해설: reduce 때 C 액션 — CREATE→sqlite3StartTable(), SELECT→sqlite3Select()."
  });
})();

(function () { // 21. FinishCoding
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "마무리 — sqlite3FinishCoding(), OP_Init 부착", type: "T5 추적" });
  trace2(s, {
    h: 4.4,
    step: "12 / 16",
    stack: [["sqlite3RunParser()", "tokenize.c"], ["sqlite3FinishCoding()", "build.c", "cur"], ["sqlite3GetVdbe()→Vdbe", "vdbeaux.c"], ["OP_Init", "첫 명령"]],
    file: "src/build.c : sqlite3FinishCoding() — 머리",
    fs: 12.5,
    lines: [
      ["void sqlite3FinishCoding(Parse *pParse){", 0],
      ["  sqlite3 *db;", 0],
      ["  Vdbe *v;", 0],
      ["  ...", 2],
      ["  /* Begin by generating some termination code at the end of the", 2],
      ["  ** vdbe program */", 2],
      ["  v = pParse->pVdbe;", 0],
      ["  if( v==0 ){", 0],
      ["    if( db->init.busy ){", 0],
      ["      pParse->rc = SQLITE_DONE;", 0],
      ["      return;", 0],
      ["    }", 0],
      ["    v = sqlite3GetVdbe(pParse);", 1],
      ["    if( v==0 ) pParse->rc = SQLITE_ERROR;", 0],
      ["  }", 0]
    ],
    caption: "해설: EXPLAIN의 0번 줄 Init은 sqlite3VdbeCreate()가 프로그램 첫 명령으로 놓는 것(vdbeaux.c), Transaction·Goto는 이 마무리 단계에서 붙는다(6주 상세)."
  });
})();

(function () { // 22. prepare 스택 전체
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "prepare 스택 전체 — ②③④⑤가 한 스택 안에", type: "T4 다이어그램" });
  btCard(s, M, 1.66, 4.6, 2.15, "gdb bt (측정, 요약 12프레임)", [
    "sqlite3RunParser      tokenize.c ②③",
    "sqlite3Prepare        prepare.c",
    "sqlite3LockAndPrepare prepare.c",
    "sqlite3_prepare_v2    prepare.c ①",
    "shell_exec            shell.c    ①",
    "runOneSqlLine         shell.c    ①",
    "process_input         shell.c    ①",
    "main                  shell.c    ①"
  ], 10.5);
  lib.noteChip(s, M, 3.92, 4.6, "스키마 로드 중첩 시 최대 19프레임까지 실측 (51장)");
  const marks = [["② Tokenizer", "sqlite3GetToken이 RunParser 루프 안에서", lib.LAYERS[1][3]],
                 ["③ Parser", "sqlite3Parser / yy_reduce — ★parse.c", lib.LAYERS[2][3]],
                 ["④ Code Gen", "액션이 Select 트리 + 명령어 동시 생성", lib.LAYERS[3][3]],
                 ["⑤ VDBE", "sqlite3GetVdbe가 Vdbe 객체를 만든다", lib.LAYERS[4][3]]];
  marks.forEach(function (m, i) {
    const y = 1.75 + i * 0.98;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 5.55, y: y, w: 7.15, h: 0.84, rectRadius: 0.05, fill: { color: m[2], transparency: 86 }, line: { color: m[2], width: 1 } });
    s.addText(m[0], { x: 5.8, y: y + 0.07, w: 2.6, h: 0.36, fontSize: 13.5, bold: true, fontFace: KR, color: m[2], margin: 0 });
    s.addText(m[1], { x: 5.8, y: y + 0.42, w: 6.6, h: 0.34, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
  });
  s.addText("prepare가 반환되면 이 스택은 사라지고, 산출물 Vdbe만 남는다", { x: M, y: 4.6, w: 4.6, h: 0.7, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 23. prepare의 산출물
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · prepare — 컴파일", title: "prepare의 산출물 — Vdbe 하나", type: "T2 개념" });
  const parts = [["aOp[]", "프로그램", "명령 배열 — 오늘 쿼리는\n9개 (EXPLAIN 표 그대로)"],
                 ["aMem[]", "레지스터", "r[1]·r[2] … 번호로 부르는\n값 셀 (7주)"],
                 ["apCsr[]", "커서 슬롯", "테이블·인덱스를 가리키는\nB-Tree 문 (10주)"]];
  parts.forEach(function (t, i) {
    const x = M + i * 4.15, w = 3.95, y = 1.9, h = 2.9;
    lib.card(s, x, y, w, h, C.tint2, C.lineC);
    s.addText(t[0], { x: x + 0.28, y: y + 0.26, w: w - 0.56, h: 0.5, fontSize: 24, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(t[1], { x: x + 0.28, y: y + 0.92, w: w - 0.56, h: 0.4, fontSize: 16, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(t[2], { x: x + 0.28, y: y + 1.42, w: w - 0.5, h: 1.2, fontSize: 13, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.25, margin: 0 });
  });
  s.addText("프로그램이 곧 데이터 객체다 — 그래서 저장해 뒀다 n번 step할 수 있고, EXPLAIN으로 print도 된다.", { x: M, y: 5.2, w: 11.6, h: 0.4, fontSize: 14.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  lib.noteChip(s, M, 5.85, 9.2, "이 세 배열이 7주 Vdbe 단면도의 전부 — 오늘은 '있다'만 확인하고 넘어간다");
})();

// ============================================================ T5 추적 — step (24~29)
(function () { // 24. sqlite3_step 진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · step — 실행", title: "sqlite3_step() 진입 — 이번엔 뮤텍스가 아니라 재시도", type: "T5 추적" });
  trace2(s, {
    h: 4.05,
    step: "13 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["formatQueryResult()", "shell.c"], ["sqlite3_step()", "vdbeapi.c", "cur"], ["sqlite3Step()", "vdbeapi.c"]],
    file: "src/vdbeapi.c : sqlite3_step()",
    fs: 12.5,
    lines: [
      ["int sqlite3_step(sqlite3_stmt *pStmt){", 0],
      ["  int rc = SQLITE_OK;      /* Result from sqlite3Step() */", 0],
      ["  Vdbe *v = (Vdbe*)pStmt;  /* the prepared statement */", 0],
      ["  int cnt = 0;             /* Counter to prevent infinite loop */", 0],
      ["  ...", 2],
      ["  sqlite3_mutex_enter(db->mutex);", 0],
      ["  while( (rc = sqlite3Step(v))==SQLITE_SCHEMA", 1],
      ["         && cnt++ < SQLITE_MAX_SCHEMA_RETRY ){", 1],
      ["    rc = sqlite3Reprepare(v);", 0],
      ["    ...", 2],
      ["  }", 0],
      ["  sqlite3_mutex_leave(db->mutex);", 0],
      ["  return rc;", 0],
      ["}", 0]
    ],
    caption: "해설: 쉘 루프는 sqlite3_format_query_result() 안 — SQLITE_SCHEMA면 재실행."
  });
})();

(function () { // 25. VdbeExec 진입
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · step — 실행", title: "sqlite3VdbeExec() — 거대한 switch 첫 모습", type: "T5 추적" });
  trace2(s, {
    h: 4.05,
    step: "14 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["formatQueryResult()", "shell.c"], ["sqlite3_step()", "vdbeapi.c"], ["sqlite3Step()", "vdbeapi.c"], ["sqlite3VdbeExec()", "vdbe.c", "cur"]],
    file: "src/vdbe.c : sqlite3VdbeExec() — 루프 골격",
    fs: 12.5,
    lines: [
      ["int sqlite3VdbeExec(", 0],
      ["  Vdbe *p                    /* The VDBE */", 0],
      ["){", 0],
      ["  Op *aOp = p->aOp;          /* Copy of p->aOp */", 0],
      ["  Op *pOp = aOp;             /* Current operation */", 0],
      ["  ...", 2],
      ["  Mem *aMem = p->aMem;       /* Copy of p->aMem */", 0],
      ["  ...", 2],
      ["  for(pOp=&aOp[p->pc]; 1; pOp++){", 1],
      ["    ...", 2],
      ["    switch( pOp->opcode ){", 1],
      [" ", 0],
      ["    /* What follows is a massive switch statement where each case", 2],
      ["    ** implements a separate instruction in the virtual machine. */", 2]
    ],
    caption: "해설: 준비된 프로그램을 pc부터 한 칸씩 — '명령어 하나=case 하나'. 본체(약 200 case)는 7주."
  });
})();

(function () { // 26. SQLITE_ROW 구조
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · step — 실행", title: "SQLITE_ROW로 나오는 구조 — 한 번 step, 한 행", type: "T2 개념" });
  const flow = [["step 1", "OP_Transaction\nOP_OpenRead", "프로그램 시작"],
                ["…", "OP_SeekRowid\nOP_Column", "a=2 행 도착"],
                ["SQLITE_ROW", "OP_ResultRow\n(pc 보존 후 복귀)", "'world' 산출"],
                ["step 2", "OP_Halt", "SQLITE_DONE — 끝"]];
  flow.forEach(function (f, i) {
    const x = M + i * 3.14, w = 2.86, y = 2.0, h = 2.6;
    lib.card(s, x, y, w, h, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(f[0], { x: x + 0.2, y: y + 0.16, w: w - 0.4, h: 0.4, fontSize: 15.5, bold: true, fontFace: MONO, color: i === 2 ? "9A5B08" : C.pri, margin: 0 });
    s.addText(f[1], { x: x + 0.2, y: y + 0.68, w: w - 0.4, h: 0.85, fontSize: 11.5, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
    s.addText(f[2], { x: x + 0.2, y: y + 1.7, w: w - 0.4, h: 0.7, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) lib.arrowR(s, x + w + 0.02, y + 1.3, 0.24);
  });
  lib.bullets(s, [
    "코루틴처럼 동작 — ResultRow에서 pc를 기억한 채 호출자에게 돌려주고, 다음 step에서 같은 pc에서 재개",
    "우리 쿼리는 행이 하나뿐 — step 2번(ROW + DONE)으로 끝난다",
    "호출자(쉘)는 result를 소비할 뿐, 진행 위치는 전부 Vdbe가 기억"
  ], M, 4.95, 11.6, 1.5, { fs: 14 });
})();

(function () { // 27. column_text
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · step — 실행", title: "sqlite3_column_text() — 산출 행에서 값 꺼내기", type: "T5 추적" });
  trace2(s, {
    h: 2.0,
    step: "15 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["formatQueryResult()", "shell.c"], ["sqlite3_column_text()", "vdbeapi.c", "cur"]],
    file: "src/vdbeapi.c : sqlite3_column_text()",
    fs: 13,
    lines: [
      ["const unsigned char *sqlite3_column_text(sqlite3_stmt *pStmt, int i){", 0],
      ["  const unsigned char *val = sqlite3_value_text( columnMem(pStmt,i) );", 1],
      ["  columnMallocFailure(pStmt);", 0],
      ["  return val;", 0],
      ["}", 0]
    ],
    caption: "해설: ResultRow가 r[2]에 심어 둔 Mem 셀을 문자열로 — '동적 타입'이 Mem에 산다 (7주 vdbemem.c)."
  });
  lib.bullets(s, [
    "columnMem(pStmt, i) — 산출 행의 i번째 레지스터를 가리킨다",
    "Mem → UTF-8 문자열 변환은 sqlite3_value_text() 계열이 담당",
    "형변환 규칙 표(정수를 문자로 등)는 7주에"
  ], 4.0, 4.15, 8.7, 1.45, { fs: 13, gap: 6 });
})();

(function () { // 28. finalize
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · step — 실행", title: "sqlite3_finalize() — 자원 정리와 재시작 가능 설계", type: "T5 추적" });
  trace2(s, {
    h: 4.4,
    step: "16 / 16",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c"], ["sqlite3_finalize()", "vdbeapi.c", "cur"]],
    file: "src/vdbeapi.c : sqlite3_finalize()",
    fs: 12.5,
    lines: [
      ["int sqlite3_finalize(sqlite3_stmt *pStmt){", 0],
      ["  int rc;", 0],
      ["  if( pStmt==0 ){", 0],
      ["    rc = SQLITE_OK;", 0],
      ["  }else{", 0],
      ["    Vdbe *v = (Vdbe*)pStmt;", 0],
      ["    sqlite3 *db = v->db;", 0],
      ["    if( vdbeSafety(v) ) return SQLITE_MISUSE_BKPT;", 0],
      ["    sqlite3_mutex_enter(db->mutex);", 0],
      ["    rc = sqlite3VdbeReset(v);", 1],
      ["    sqlite3VdbeDelete(v);", 1],
      ["    rc = sqlite3ApiExit(db, rc);", 0],
      ["    sqlite3LeaveMutexAndCloseZombie(db);", 0],
      ["  }", 0],
      ["  return rc;", 0]
    ],
    caption: "해설: Reset(커서 닫고·bind 유지한 채 초기 상태로) 후 Delete — reset과 finalize가 나뉜 이유가 문 재사용(7주 35장)."
  });
})();

(function () { // 29. step 스택
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "추적 · step — 실행", title: "step 스택 — ⑥ 문턱까지 (측정: bp3·bp4)", type: "T4 다이어그램" });
  btCard(s, M, 1.66, 4.7, 2.4, "bp3 — sqlite3VdbeExec (깊이 9)", BT3.slice().reverse(), 11);
  btCard(s, 5.55, 1.66, 4.7, 2.4, "bp4 — sqlite3BtreeTableMoveto (깊이 10)", BT4.slice().reverse(), 11);
  lib.card(s, 10.5, 1.66, 2.25, 2.4, C.accSoft, C.acc);
  s.addText("⑥ 문턱", { x: 10.68, y: 1.86, w: 1.95, h: 0.38, fontSize: 15, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("bp4에서 VDBE가\nB-Tree를 부른다\n\nOP_SeekRowid\n→ TableMoveto\n\n여기부터 10주의 땅", { x: 10.68, y: 2.3, w: 1.95, h: 1.6, fontSize: 10.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.25, margin: 0 });
  s.addText("프레임 2개 증가 = 계층 1개 통과 — 스택이 곧 아키텍처 다이어그램이다", { x: M, y: 4.5, w: 11.6, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  lib.noteChip(s, M, 5.15, 11.6, "bp3과 bp4 사이 = OP_SeekRowid case 하나 — 33장 vdbe.c 발췌의 sqlite3BtreeTableMoveto() 호출이 바로 그 프레임");
})();

// ============================================================ EXPLAIN (30~38)
(function () { // 30. EXPLAIN 출력 전체
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN — 실측", title: "EXPLAIN — 3.54.1 빌드 출력 그대로 (9개 명령)", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.66, w: 7.9, h: 4.75, title: "$ ./sqlite3 :memory:  (예시 쿼리 실행 후)", fs: 11.5, lines: EXPLAIN });
  lib.bullets(s, [
    "명령 9개 — 이것이 오늘 쿼리의 전체 프로그램",
    "addr = 실행 순서 (점프 목적지) — Init이 7로 점프하는 걸 눈으로",
    "r[n] = 레지스터, cursor n = 커서 번호 (7주)",
    "comment 열은 SQLITE_ENABLE_EXPLAIN_COMMENTS — 기본 셸 빌드에 포함(1주 42장)"
  ], 8.85, 1.9, 3.9, 3.6, { fs: 12.5, gap: 8 });
  lib.noteChip(s, M, 6.55, 7.9, "31~35장에서 한 줄씩 읽는다 — 표 전체가 7주차의 교재다");
  s.addNotes("터미널에서 그대로 재현해 대조. opcode 순서는 버전에 따라 미세 변동 가능 — 이 덱은 3.54.1 실측 고정(63장).");
})();

(function () { // 31. Init / Goto
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN 읽기 1/5", title: "Init / Goto — 프로그램 진입 점프", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.75, w: 7.4, h: 1.85, title: "실측 발췌 (addr 0, 8)", fs: 12.5, lines: [
    ["0     Init           0     7     0                    0   Start 7", 1],
    ["8     Goto           0     1     0                    0", 1]
  ]});
  const flow = ["0 Init", "7 Transaction", "8 Goto", "1 OpenRead"];
  flow.forEach(function (f, i) {
    const x = M + i * 2.9, w = 2.6, y = 4.05;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.7, rectRadius: 0.06, fill: { color: C.tint }, line: { color: C.pri, width: 0.9 }, shadow: sh() });
    s.addText(f, { x: x, y: y, w: w, h: 0.7, align: "center", valign: "middle", fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    if (i < 3) lib.arrowR(s, x + w + 0.03, y + 0.35, 0.24);
  });
  s.addText("실행은 addr 0이 아니라 Init이 가리키는 7번부터 — 본문(1~6) 앞에 프롤로그(7~8)가 붙는 구조. Goto가 다시 1로 되돌아온다.", { x: M, y: 5.15, w: 11.6, h: 0.6, fontSize: 13.5, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  lib.noteChip(s, M, 6.1, 8.6, "이 프롤로그가 sqlite3FinishCoding()이 붙인 것 — 21장 회수");
})();

(function () { // 32. Transaction / OpenRead
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN 읽기 2/5", title: "Transaction / OpenRead — 트랜잭션과 커서", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.75, w: 7.4, h: 1.85, title: "실측 발췌 (addr 7, 1)", fs: 12.5, lines: [
    ["7     Transaction    0     0     1     0              1   no jrnl", 1],
    ["1     OpenRead       0     2     0     2              0   root=2", 1]
  ]});
  const facts = [["Transaction", "p1=iDb(0=main), p2=쓰기 여부(0=읽기)\np5=1 — 명령문 저널 없음(읽기 전용)"],
                 ["OpenRead", "p1=커서 0번 슬롯, p2=루트 페이지 번호\nt의 루트 = 페이지 2 — 10주 hexdump에서 재회!"]];
  facts.forEach(function (f, i) {
    const y = 3.95 + i * 1.15;
    lib.card(s, M, y, 7.4, 1.0, i ? C.accSoft : C.tint2, i ? C.acc : C.lineC);
    s.addText(f[0], { x: M + 0.24, y: y + 0.08, w: 2.0, h: 0.84, fontSize: 14.5, bold: true, fontFace: MONO, color: i ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(f[1], { x: M + 2.3, y: y, w: 4.95, h: 1.0, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  });
  lib.bullets(s, [
    "읽기 트랜잭션도 항상 열린다 — SELECT라고 공짜가 아니다",
    "p2=2: 't의 데이터는 페이지 2에서 시작'을 코드 생성기가 이미 알고 있었다"
  ], 8.3, 1.95, 4.45, 2.2, { fs: 13 });
})();

(function () { // 33. Integer / SeekRowid
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN 읽기 3/5", title: "Integer / SeekRowid — 예시 쿼리의 핵심 2행", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.4, h: 1.6, title: "실측 발췌 (addr 2, 3)", fs: 12.5, lines: [
    ["2     Integer        2     1     0                    0   r[1]=2", 1],
    ["3     SeekRowid      0     6     1                    0   rowid=r1", 1]
  ]});
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 8.35, y: 1.7, w: 4.35, h: 1.6, rectRadius: 0.06, fill: { color: C.codeBg }, line: { color: "22344B", width: 0.75 }, shadow: sh() });
  s.addText("SQLite 3.54.1 — src/vdbe.c : OP_SeekRowid", { x: 8.55, y: 1.82, w: 4.0, h: 0.28, fontSize: 10, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText([
    { text: "  pCrsr = pC->uc.pCursor;", options: { breakLine: true, color: C.codeTx } },
    { text: "  rc = sqlite3BtreeTableMoveto(pCrsr, iKey, 0, &res);", options: { breakLine: true, color: C.codeHl } }
  ], { x: 8.55, y: 2.16, w: 4.0, h: 0.95, fontSize: 11.5, fontFace: MONO, lineSpacingMultiple: 1.15, margin: 0 });
  lib.bullets(s, [
    "WHERE a = 2 가 명령 2개로 끝난다 — 상수 적재 + rowid 직행",
    "a INTEGER PRIMARY KEY = rowid 자체(6주 Table.iPKey)라 트리 탐색 한 번에 행 도착",
    "SeekRowid p2=6: 못 찾으면 addr 6(Halt)으로 점프 — 플래너 선택은 9주"
  ], M, 3.75, 11.6, 1.7, { fs: 13.5 });
  lib.noteChip(s, M, 5.7, 9.3, "이 두 줄이 9주 whereShortCut(직행 경로)의 실행 모습이자 10주 B-Tree 탐색의 호출 지점이다");
})();

(function () { // 34. Column / ResultRow
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN 읽기 4/5", title: "Column / ResultRow — b 열을 산출 행으로", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.75, w: 7.4, h: 1.85, title: "실측 발췌 (addr 4, 5)", fs: 12.5, lines: [
    ["4     Column         0     1     2                    0   r2=col 1", 1],
    ["5     ResultRow      2     1     0                    0   out r2", 1]
  ]});
  lib.bullets(s, [
    "Column p1=0 p2=1: 커서 0(테이블 t)의 1번 열(b) — 6주 해석이 번호로 굳은 결과",
    "레코드 바이트를 디코드해 aMem r[2]에 적재 — 포맷은 10주",
    "ResultRow p1=2 p2=1: r[2]부터 1개 = 산출 행 1열 — SQLITE_ROW 반환 준비 (7주)"
  ], M, 3.95, 11.6, 1.9, { fs: 14 });
  lib.noteChip(s, M, 6.1, 9.0, "SELECT 목록의 열 하나가 Column+ResultRow로 — 열이 늘면 p2(개수)만 커진다");
})();

(function () { // 35. Halt
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN 읽기 5/5", title: "Halt — 종료와 자동 커밋", type: "T3 코드" });
  lib.termCard(s, { x: M, y: 1.75, w: 7.4, h: 1.3, title: "실측 발췌 (addr 6)", fs: 12.5, lines: [
    ["6     Halt           0     0     0                    0   end", 1]
  ]});
  lib.bullets(s, [
    "VDBE 프로그램의 마침표 — 더 읽을 명령이 없다",
    "쓰기 문이면 자동 COMMIT이 여기서 (11주 커밋 파이프라인 예고)",
    "우리 SELECT는 읽기라 그냥 반납 — SQLITE_DONE"
  ], M, 3.6, 11.6, 1.7, { fs: 14 });
  lib.card(s, M, 5.45, 11.6, 0.95, C.tint, C.lineC);
  s.addText("9개 명령 전체 요약: 프롤로그(Init·Transaction·Goto) + 본문(OpenRead·Integer·SeekRowid·Column·ResultRow) + 종료(Halt)", { x: M + 0.28, y: 5.45, w: 11.0, h: 0.95, fontSize: 14, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
})();

(function () { // 36. 이 표가 7주차의 교재
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "EXPLAIN — 의미", title: "\"이 표가 7주차의 교재다\"", type: "T2 개념" });
  s.addText("EXPLAIN = ⑦ VDBE 프로그램의\nlisting 화면", { x: M, y: 1.85, w: 7.5, h: 1.5, fontSize: 30, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "오늘은 읽는 법만 — addr·p1~p5·comment가 무엇을 가리키는지",
    "7주에는 이 9줄이 switch case 9개로 대응됨을 코드로 본다",
    "8주에는 여기에 함수(OP_Function)가 끼어드는 것을 보고",
    "9주에는 같은 쿼리의 다른 프로그램(스캔 판)과 비교한다"
  ], M, 3.6, 7.3, 2.3, { fs: 14.5 });
  lib.card(s, 8.35, 1.9, 4.35, 3.5, C.ink, C.ink);
  s.addText("EXPLAIN\nQUERY PLAN", { x: 8.63, y: 2.2, w: 3.8, h: 1.1, fontSize: 21, bold: true, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("요약 판도 있다 (9주 본격):\n\n`-- SEARCH t USING\n    INTEGER PRIMARY KEY\n    (rowid=?)\n\n— 3.54.1 실측", { x: 8.63, y: 3.35, w: 3.8, h: 1.9, fontSize: 11.5, fontFace: MONO, color: C.codeTx, lineSpacingMultiple: 1.2, margin: 0 });
})();

(function () { // 37. 경로의 아래쪽 미리보기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "미리보기", title: "경로의 아래쪽 — 함수 이름 4개만 (10~12주 예고)", type: "T4 다이어그램" });
  const chain = [
    ["OP_SeekRowid", "src/vdbe.c", "⑤ VDBE — 7주", lib.LAYERS[4][3]],
    ["sqlite3BtreeTableMoveto", "src/btree.c", "⑥ B-Tree — 10주", lib.LAYERS[5][3]],
    ["sqlite3PagerGet", "src/pager.c", "⑦ Pager — 11주", lib.LAYERS[6][3]],
    ["unixRead", "src/os_unix.c", "⑧ OS 인터페이스 — 12주", lib.LAYERS[7][3]]
  ];
  chain.forEach(function (c, i) {
    const y = 1.7 + i * 1.12, w = 9.6;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + i * 0.55, y: y, w: w, h: 0.95, rectRadius: 0.05, fill: { color: c[3], transparency: 86 }, line: { color: c[3], width: 1.1 }, shadow: sh() });
    s.addText(c[0], { x: M + i * 0.55 + 0.3, y: y + 0.08, w: 5.4, h: 0.42, fontSize: 16, bold: true, fontFace: MONO, color: c[3], margin: 0 });
    s.addText(c[1] + "   ·   " + c[2], { x: M + i * 0.55 + 0.3, y: y + 0.52, w: 8.6, h: 0.34, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    if (i < 3) lib.arrowD(s, M + i * 0.55 + 2.2, y + 0.955, 0.165);
  });
  s.addText("아래 계층의 교재들은 전부 이 호출 사슬 한 줄씩 — 오늘은 이름 4개만 가져간다 (bp5 실측 스택과 1:1)", { x: M, y: 6.3, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("함수명은 3.54.1 기준 — btree.c의 TableMoveto 계열은 개명 이력 있음(10주 버전 노트)", { x: M, y: 6.72, w: 11.6, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 38. 스택 깊이 = 계층 깊이
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "미리보기", title: "스택 깊이 = 계층 깊이 — 실측 5 → 9 → 9 → 10 → 17", type: "T2 개념" });
  const data = [["sqlite3_prepare_v2", 5, "①"], ["sqlite3RunParser", 9, "②③④"], ["sqlite3VdbeExec", 9, "⑤"], ["sqlite3BtreeTableMoveto", 10, "⑥ 문턱"], ["unixRead", 17, "⑦⑧ 바닥"]];
  data.forEach(function (d, i) {
    const y = 1.8 + i * 0.86;
    s.addText(d[0], { x: M, y: y, w: 3.1, h: 0.6, fontSize: 12.5, bold: true, fontFace: MONO, color: C.txt, valign: "middle", margin: 0 });
    const bw = 0.55 + d[1] * 0.42;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: 3.85, y: y + 0.06, w: bw, h: 0.48, rectRadius: 0.05, fill: { color: i === 4 ? C.acc : C.pri }, shadow: sh() });
    s.addText(String(d[1]) + "프레임", { x: 3.95, y: y + 0.06, w: bw - 0.2, h: 0.48, fontSize: 12.5, bold: true, fontFace: KR, color: "FFFFFF", valign: "middle", margin: 0 });
    s.addText(d[2], { x: 4.0 + bw, y: y, w: 1.6, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  lib.bullets(s, [
    "gdb bt로 오늘 시연에서 직접 확인 (T6)",
    "측정값은 -O2 -g 빌드 — 인라인 복제 프레임 포함. -O0 수업 빌드에서는 1~2개 합쳐져 보인다",
    "12주 vfstrace의 I/O 로그가 이 스택의 '바닥 뷰'가 된다"
  ], 9.3, 1.9, 3.45, 3.4, { fs: 12.5, gap: 8 });
  s.addText("내려갈수록 깊어진다 — 계층 하나 지날 때마다 프레임이 쌓이는 것이 '계층화'의 물리적 증거", { x: M, y: 6.25, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 39. 오늘 다 못 한 것들
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리 전 다리", title: "오늘 다 못 한 것들 — 곧 목차다", type: "T2 개념" });
  const left = [["토큰 상세", "aiClass[] 분류표, keywordCode", "4주"],
                ["Select 트리", "parse.y 규칙과 액션", "5주"],
                ["이름 해석·코드화", "lookupName, sqlite3ExprCode", "6주"]];
  const right = [["명령어 실행", "case 9개를 한 줄씩", "7주"],
                 ["플래너", "왜 SeekRowid였는가 — whereShortCut", "9주"],
                 ["아래 4계층", "B-Tree·Pager·VFS의 실체", "10~12주"]];
  function col(items, x, w) {
    items.forEach(function (it, i) {
      const y = 1.9 + i * 1.35;
      lib.card(s, x, y, w, 1.18, C.tint2, C.lineC);
      s.addText(it[0], { x: x + 0.26, y: y + 0.12, w: w - 1.6, h: 0.42, fontSize: 15.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
      s.addText(it[1], { x: x + 0.26, y: y + 0.6, w: w - 1.6, h: 0.4, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
      s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x + w - 1.25, y: y + 0.37, w: 1.0, h: 0.44, rectRadius: 0.05, fill: { color: C.tint } });
      s.addText(it[2], { x: x + w - 1.25, y: y + 0.37, w: 1.0, h: 0.44, align: "center", valign: "middle", fontSize: 11.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
    });
  }
  col(left, M, 5.9);
  col(right, 6.85, 5.9);
  s.addText("오늘의 지도(그림 C)에 이 6칸이 얹히면 15주가 완성된다 — 다음 장에서 확인", { x: M, y: 6.1, w: 11.6, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 40. 목차로서의 그림 C
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리 전 다리", title: "목차로서의 그림 C — 주차 스티커 붙이기", type: "T4 다이어그램" });
  diagramC(s, { weeks: true });
  s.addText("P2(4~8주)가 앞 4칸을, P3(9~12주)가 뒤 3칸을 채운다 — 8주 중간정리 때 이 그림에 4~7주 라벨이 얹힌다", { x: M, y: 5.55, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
  s.addText("같은 그림 3판 중 오늘 배포판은 라벨 없는 판 — 커리큘럼의 빈 칸 채우기로 읽힌다", { x: M, y: 5.95, w: 11.6, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("함수명 라벨은 8주(절반)·15주(전체)에서 추가 — 부록 다이어그램 재사용표", { x: M, y: 6.4, w: 11.6, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
})();

// ============================================================ 예비 확장 추적 — .schema (41~52)
(function () { // 41. .schema의 정체
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: ".schema는 SQL이다 — 메타 명령의 정체", type: "T5 추적" });
  lib.termCard(s, { x: M, y: 1.7, w: 6.7, h: 2.0, title: "실측 — t.db에서 .schema 실행", fs: 13.5, lines: [
    ["$ ./sqlite3 t.db", 0],
    ["sqlite> .schema", 0],
    ["CREATE TABLE t(a INTEGER PRIMARY KEY, b TEXT);", 1],
    ["sqlite>", 2]
  ]});
  s.addText("교훈: 셀은 'API 사용자 + SQL 생성기'다 — 오늘 본 경로가 그대로 재사용된다", { x: M, y: 4.05, w: 6.7, h: 0.8, fontSize: 15, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
  lib.bullets(s, [
    "점(.) 명령은 특별한 마법이 아니다 — 쉘이 SQL을 만들어 실행한다",
    "경로: do_meta_command() → shell_exec( SELECT ... )",
    "CREATE 문 원문이 그대로 출력되는 이유가 다음 11장의 주제",
    "시간이 없으면 이 코너(41~52) 전체를 건너뛴다 — 본 경로 아님"
  ], 7.6, 1.9, 5.15, 3.2, { fs: 14, gap: 13 });
  lib.noteChip(s, M, 5.35, 11.6, "다음 장(42) — 여는 순간에도 SQL: isDatabaseFile()의 시제 쿼리 SELECT count(*) FROM sqlite_schema");
})();

(function () { // 42. isDatabaseFile
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "여는 순간에도 SQL — isDatabaseFile()", type: "T5 추적" });
  trace2(s, {
    h: 4.2,
    step: "보너스 1 / 4",
    stack: [["main()", "shell.c"], ["open_db()", "shell.c"], ["isDatabaseFile()", "shell.c", "cur"], ["sqlite3_prepare_v2()", "prepare.c"]],
    file: "shell.c : isDatabaseFile()",
    fs: 12,
    lines: [
      ["static int isDatabaseFile(const char *zFile, int openFlags){", 0],
      ["  sqlite3 *db = 0;", 0],
      ["  sqlite3_stmt *pStmt = 0;", 0],
      ["  int rc;", 0],
      ["  sqlite3_int64 sz = fileSize(zFile);", 0],
      ["  if( sz<512 || (sz%512)!=0 ) return 0;", 0],
      ["  if( sqlite3_open_v2(zFile, &db, openFlags, 0)==SQLITE_OK", 0],
      ["   && sqlite3_prepare_v2(db,\"SELECT count(*) FROM sqlite_schema\",-1,&pStmt,0)", 1],
      ["           ==SQLITE_OK", 1],
      ["   && sqlite3_step(pStmt)==SQLITE_ROW", 1],
      ["  ){", 0],
      ["    rc = 1;", 0],
      ["  }else{", 0],
      ["    rc = 0;", 0],
      ["  }", 0]
    ],
    caption: "해설(실측): gdb 첫 중단이 여기서 걸렸다 — 쉘이 파일 종류를 판별하려고 시제 쿼리를 돌린다. 3주 첫 측정에서 배운 사실."
  });
})();

(function () { // 43. .schema 처리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: ".schema 처리 — do_meta_command()의 SQL 조립", type: "T5 추적" });
  lib.trace(s, {
    step: "보너스 2 / 4",
    stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["do_meta_command()", "shell.c", "cur"], ["shell_exec()", "shell.c"]],
    file: "shell.c : do_meta_command() — .schema 조립부",
    fs: 12,
    lines: [
      ["  if( c=='s' && cli_strncmp(azArg[0], \"schema\", n)==0 ){", 1],
      ["    ...", 2],
      ["    pSql = sqlite3_str_new(p->db);", 0],
      ["    ...", 2],
      ["    sqlite3_str_appendf(pSql,", 0],
      ["       \"SELECT shell_format_schema(shell_add_schema(sql,%Q,name),%d)\");", 1],
      ["    ...", 2],
      ["    sqlite3_str_appendf(pSql,\" FROM \\\"%w\\\".sqlite_schema\", zDb);", 1],
      ["    ...", 2],
      ["    rc = shell_exec(p, sqlite3_str_value(pSql), &zErrMsg);", 1],
      ["  }", 0]
    ],
    caption: "해설: 조립된 SQL은 sqlite_schema(=sqlite_master 최신 이름)를 조회 — .schema의 출력은 SELECT 결과였다 (3.54.1 실측)."
  });
})();

(function () { // 44. sqlite3InitCallback
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "스키마 로드의 심장 — CREATE문을 다시 파싱", type: "T5 추적" });
  lib.trace(s, {
    step: "보너스 3 / 4",
    stack: [["sqlite3InitCallback()", "prepare.c", "cur"], ["sqlite3InitOne()", "prepare.c"], ["sqlite3_exec()", "legacy.c"], ["sqlite3ReadSchema()", "prepare.c"], ["yy_reduce()", "★parse.c"], ["sqlite3RunParser()", "tokenize.c"]],
    file: "src/prepare.c : sqlite3InitCallback() — 호출부 (측정 스택)",
    fs: 12,
    lines: [
      ["/* sqlite3InitOne() 안 — sqlite_schema를 읽는 콜백 등록 */", 2],
      ["    rc = sqlite3_exec(db, ", 0],
      ["      \"SELECT*FROM \\\"main\\\".sqlite_master ORDER BY rowid\",", 1],
      ["      sqlite3InitCallback, &initData, 0);", 1],
      [" ", 0],
      ["/* 콜백 도착: argv[4] = CREATE 문 원문 */", 2],
      ["static int sqlite3InitCallback(void *pInit, int argc, char **argv, ...){", 0],
      ["  ...", 2],
      ["    TESTONLY(rcp = ) sqlite3Prepare(db, argv[4], -1, 0, 0, &pStmt, &zEnd);", 1],
      ["  ...", 2]
    ],
    caption: "해설: 스키마 로드 = sqlite_schema SELECT + 그 행의 CREATE 문을 prepare.c의 sqlite3Prepare()로 재파싱 — '스키마는 SQL 그 자체'(6주)."
  });
})();

(function () { // 45. InitOne의 실행
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "스키마 스캔의 실행 — 익숙한 스택의 재등장", type: "T5 추적" });
  trace2(s, {
    h: 3.0,
    step: "보너스 4 / 4",
    stack: [["sqlite3VdbeExec()", "vdbe.c", "cur"], ["sqlite3_step()", "vdbeapi.c"], ["sqlite3_exec()", "legacy.c"], ["sqlite3InitOne()", "prepare.c"], ["sqlite3ReadSchema()", "prepare.c"], ["yy_reduce()", "★parse.c"], ["sqlite3RunParser()", "tokenize.c"]],
    file: "gdb 실측 — 스키마 스캔 시 sqlite3VdbeExec",
    fs: 12,
    lines: [
      ["(gdb) continue", 2],
      ["Breakpoint 3, sqlite3VdbeExec (p=...) at sqlite3.c", 0],
      ["(gdb) bt 6", 0],
      ["#0  sqlite3VdbeExec              vdbe.c      ⑤", 1],
      ["#1  sqlite3Step                  vdbeapi.c", 0],
      ["#2  sqlite3_step                 vdbeapi.c", 0],
      ["#3  sqlite3_exec                 legacy.c    ①", 1],
      ["#4  sqlite3InitOne               prepare.c", 0],
      ["#6  sqlite3ReadSchema            prepare.c", 0],
      ["#7  yy_reduce                    parse.c     ③④", 1]
    ],
    caption: "해설: prepare 중간에 '또 하나의 SELECT 실행'이 중첩됐다 — 같은 기계, 다른 프로그램."
  });
})();

(function () { // 46. 중첩 파싱 다이어그램
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "RunParser 안의 RunParser — 중첩의 구조", type: "T4 다이어그램" });
  const outer = [
    ["sqlite3_prepare_v2", "SELECT b FROM t WHERE a=2;", 0],
    ["sqlite3RunParser", "우리 쿼리 파싱 시작", 0],
    ["yy_reduce → 이름 해석", "스키마 필요!", 1],
    ["sqlite3ReadSchema → sqlite3InitOne", "sqlite_schema 스캔 준비", 0],
    ["sqlite3_exec → sqlite3_prepare_v2(내부)", "SELECT*FROM sqlite_master …", 2],
    ["sqlite3RunParser (내부)", "스키마 스캔 쿼리 + CREATE문 재파싱", 2]
  ];
  outer.forEach(function (r, i) {
    const y = 1.72 + i * 0.78, w = 8.6 + i * 0.0;
    const x = M + (i >= 4 ? 0.9 : 0);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: w, h: 0.64, rectRadius: 0.05, fill: { color: r[2] === 1 ? C.accSoft : (r[2] === 2 ? C.tint : C.tint2) }, line: { color: r[2] === 1 ? C.acc : C.lineC, width: r[2] === 1 ? 1.1 : 0.7 } });
    s.addText(r[0], { x: x + 0.22, y: y, w: 4.6, h: 0.64, fontSize: 12.5, bold: true, fontFace: MONO, color: r[2] ? (r[2] === 1 ? "9A5B08" : C.pri) : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: x + 4.9, y: y, w: w - 5.1, h: 0.64, fontSize: 11.5, fontFace: KR, color: r[2] === 1 ? "7A4A05" : C.mut, valign: "middle", margin: 0 });
    if (i < 5) lib.arrowD(s, x + 1.4, y + 0.645, 0.13);
  });
  s.addText("실측 최심: 이 중첩 지점에서 19프레임 — 안쪽 RunParser가 바깥 RunParser의 스택 위에 산다", { x: M, y: 6.5, w: 11.6, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 47. 왜 스키마는 SQL인가
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "왜 스키마는 SQL 텍스트인가", type: "T2 개념" });
  s.addText("CREATE 문 원문이\n스키마의 저장 형식이다", { x: M, y: 1.85, w: 7.6, h: 1.5, fontSize: 30, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.1, margin: 0 });
  lib.bullets(s, [
    "sqlite_schema의 sql 열 = CREATE 문 원문 — .schema는 이걸 그냥 인쇄한 것 (41장 출력의 수수께끼 해결)",
    "로드 시 그 문장을 다시 파싱해 Table/Index 객체 재건 — '재현 가능한 직렬화'로서의 SQL",
    "그래서 prepare 중에 파서가 두 번 도는 일이 생긴다 (46장)",
    "바이트 구조는 10주 hexdump에서, 로드 상세는 6주에서"
  ], M, 3.6, 7.4, 2.6, { fs: 14 });
  lib.card(s, 8.35, 1.9, 4.35, 3.7, C.tint, C.lineC);
  s.addText("sqlite_schema", { x: 8.63, y: 2.15, w: 3.8, h: 0.4, fontSize: 17, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
  s.addText("구 이름: sqlite_master\n(둘 다 사용 가능 — 3.54.1\n실측 쿼리는 새 이름 사용)\n\ntype·name·tbl_name·\nrootpage·sql 5열", { x: 8.63, y: 2.65, w: 3.8, h: 2.7, fontSize: 12.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.3, margin: 0 });
})();

(function () { // 48. sqlite3Reprepare
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "스키마가 바뀌면 — sqlite3Reprepare()", type: "T5 추적" });
  trace2(s, {
    h: 4.4,
    step: "보너스 5 / 6",
    stack: [["sqlite3_step()", "vdbeapi.c", "cur"], ["sqlite3Step()", "vdbeapi.c"], ["sqlite3Reprepare()", "prepare.c"]],
    file: "src/prepare.c : sqlite3Reprepare() — 머리 주석",
    fs: 12.5,
    lines: [
      ["/*", 2],
      ["** Rerun the compilation of a statement after a schema change.", 0],
      ["**", 2],
      ["** If the statement is successfully recompiled, return SQLITE_OK.", 0],
      ["** Otherwise, if the statement cannot be recompiled because another", 0],
      ["** connection has locked the sqlite3_schema table, return SQLITE_LOCKED.", 0],
      ["** If any other error occurs, return SQLITE_SCHEMA.", 0],
      ["*/", 2],
      ["int sqlite3Reprepare(Vdbe *p){", 0],
      ["  int rc;", 0],
      ["  sqlite3_stmt *pNew;", 0],
      ["  ...", 2],
      ["  assert( sqlite3_mutex_held(sqlite3VdbeDb(p)->mutex) );", 1],
      ["  zSql = sqlite3_sql((sqlite3_stmt *)p);      /* 원문 SQL 재사용 */", 1],
      ["  ...", 2]
    ],
    caption: "해설: 문은 원문 SQL을 기억해 둔다(SQLITE_PREPARE_SAVESQL — prepare_v2가 켰다) → 같은 텍스트로 재컴파일."
  });
})();

(function () { // 49. SQLITE_SCHEMA와 재시도
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "SQLITE_SCHEMA — 두 개의 재시도 루프가 지키는 것", type: "T2 개념" });
  const rows = [["prepare 중", "sqlite3LockAndPrepare()", "스키마 리셋 1회 후 재컴파일 (15장)"],
                ["실행 중", "sqlite3_step()", "SQLITE_MAX_SCHEMA_RETRY까지 재실행 (24장)"],
                ["재컴파일", "sqlite3Reprepare()", "원문 SQL로 문 갱신 (48장)"]];
  rows.forEach(function (r, i) {
    const y = 1.9 + i * 1.15;
    lib.card(s, M, y, 11.6, 0.98, i === 2 ? C.accSoft : C.tint2, i === 2 ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 2.3, h: 0.98, fontSize: 14, bold: true, fontFace: KR, color: i === 2 ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.75, y: y, w: 4.0, h: 0.98, fontSize: 13.5, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 6.9, y: y, w: 4.4, h: 0.98, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("다른 연결이 테이블을 바꿔도 우리 문은 알아서 살아난다 — 사용자는 모르는 협상", { x: M, y: 5.6, w: 11.6, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("스키마 쿠키 검사(schemaIsValid)가 변동 감지의 트리거 — 6주 상세", { x: M, y: 6.05, w: 11.6, h: 0.3, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 50. schemaIsValid
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "schemaIsValid() — 파싱 직후의 쿠키 대조", type: "T5 추적" });
  lib.trace(s, {
    step: "보너스 6 / 6",
    stack: [["sqlite3Prepare()", "prepare.c", "cur"], ["schemaIsValid()", "prepare.c"]],
    file: "src/prepare.c : sqlite3Prepare() — 호출부 + 동작",
    fs: 12.5,
    lines: [
      ["  if( sParse.rc!=SQLITE_OK && sParse.rc!=SQLITE_DONE ){", 0],
      ["    if( sParse.checkSchema && db->init.busy==0 ){", 0],
      ["      schemaIsValid(&sParse);      /* 파싱에 스키마 참조가 있었으면 */", 1],
      ["    }", 0],
      ["    ...", 2],
      ["  }", 0],
      [" ", 0],
      ["/* schemaIsValid: PRAGMA schema_version을 읽어 파싱에 쓴", 2],
      ["** 스키마와 파일의 스키마 쿠키가 같은지 대조 — 다르면 SQLITE_SCHEMA */", 2]
    ],
    caption: "해설: '방금 읽은 스키마가 아직 유효한가'를 즉시 확인 — 48장 재컴파일 체인의 시작점. 발췌는 호출부, 본체는 6주."
  });
})();

(function () { // 51. 중첩 스택 깊이
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "측정: 같은 순간 두 개의 RunParser", type: "T4 다이어그램" });
  btCard(s, M, 1.7, 4.5, 4.3, "히트 1 — 예시 쿼리 (깊이 9)", [
    "sqlite3RunParser",
    "  zSql=\"SELECT b FROM t WHERE a = 2;\"",
    "sqlite3Prepare",
    "sqlite3LockAndPrepare",
    "sqlite3_prepare_v2",
    "shell_exec",
    "runOneSqlLine",
    "process_input",
    "main"
  ], 10.5);
  btCard(s, 5.4, 1.7, 4.5, 4.3, "히트 2 — 중첩(스키마) 파싱", [
    "sqlite3RunParser",
    "  zSql=\"CREATE TABLE x(type text,name text,...)\"",
    "sqlite3Prepare",
    "sqlite3InitCallback   ← 스키마 행",
    "sqlite3InitOne",
    "sqlite3_exec",
    "… yy_reduce (바깥 파싱)",
    "sqlite3RunParser      ← 바깥 쪽",
    "(총 19프레임까지 실측)"
  ], 10.5);
  lib.card(s, 10.2, 1.7, 2.55, 4.3, C.accSoft, C.acc);
  s.addText("gdb로 본 사실", { x: 10.42, y: 1.95, w: 2.15, h: 0.4, fontSize: 14, bold: true, fontFace: KR, color: "9A5B08", margin: 0 });
  s.addText("RunParser가 먼저.\n스키마 로드는 그\n안에서 지연 발생.\n\n교재가 가정한 순서와\n다른 실측 — 이래서\n버전 고정이 필요하다", { x: 10.42, y: 2.45, w: 2.15, h: 3.3, fontSize: 11.5, fontFace: KR, color: "7A4A05", lineSpacingMultiple: 1.25, margin: 0 });
  s.addText("같은 함수, 두 문맥 — 스택이 어느 쪽 RunParser인지 말해 준다", { x: M, y: 6.3, w: 11.6, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 52. 예비 추적 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 확장 추적 — .schema", title: "정리 — .schema 한 줄의 전체 경로", type: "T4 다이어그램" });
  const steps = [".schema 입력", "do_meta_command", "SQL 조립 (sqlite_schema 조회)", "shell_exec → prepare", "스키마 로드 중첩 (CREATE 재파싱)", "step → 결과 = CREATE 원문"];
  steps.forEach(function (t, i) {
    const y = 1.75 + i * 0.8;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 9.2, h: 0.64, rectRadius: 0.05, fill: { color: i === 4 ? C.accSoft : C.tint2 }, line: { color: i === 4 ? C.acc : C.lineC, width: i === 4 ? 1.1 : 0.7 } });
    s.addText(String(i + 1) + ".  " + t, { x: M + 0.3, y: y, w: 8.6, h: 0.64, fontSize: 14.5, bold: true, fontFace: KR, color: i === 4 ? "9A5B08" : C.txt, valign: "middle", margin: 0 });
    if (i < 5) lib.arrowD(s, M + 1.3, y + 0.645, 0.15);
  });
  lib.card(s, 10.15, 1.75, 2.6, 4.45, C.tint, C.lineC);
  s.addText("오늘 본 것의 총합", { x: 10.38, y: 2.0, w: 2.15, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, margin: 0 });
  s.addText("• 메타 명령도 SQL\n• 스키마는 SQL 원문\n• 로드는 지연·중첩\n• 전부 3.54.1 실측", { x: 10.38, y: 2.5, w: 2.2, h: 3.4, fontSize: 12, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.4, margin: 0 });
  s.addText("본 경로(shell→prepare→step)와 같은 부품의 재조합 — 새 함수는 없었다", { x: M, y: 6.65, w: 11.6, h: 0.35, fontSize: 13, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

// ============================================================ T6 시연 (53~59)
(function () { // 53. 시연 목표
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연", title: "시연 목표 — gdb 5개 브레이크포인트로 스택=계층 체감", type: "T6 시연" });
  s.addText("브레이크포인트 5개, bt 8 다섯 번.\n스택이 내려갈수록 깊어진다.", { x: M, y: 1.8, w: 10.5, h: 1.3, fontSize: 27, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.12, margin: 0 });
  const bps = [["bp1", "sqlite3_prepare_v2", "prepare.c", "컴파일 시작"],
               ["bp2", "sqlite3RunParser", "tokenize.c", "②③ 문턱"],
               ["bp3", "sqlite3VdbeExec", "vdbe.c", "⑤ 실행기"],
               ["bp4", "sqlite3BtreeTableMoveto", "btree.c", "⑥ 문턱"],
               ["bp5", "unixRead", "os_unix.c", "⑧ 바닥"]];
  bps.forEach(function (b, i) {
    const x = M + i * 2.47, y = 3.4, w = 2.3, h = 1.9;
    lib.card(s, x, y, w, h, i === 4 ? C.accSoft : C.tint2, i === 4 ? C.acc : C.lineC);
    s.addText(b[0], { x: x + 0.16, y: y + 0.12, w: w - 0.32, h: 0.32, fontSize: 12, bold: true, fontFace: MONO, color: i === 4 ? "9A5B08" : C.acc, margin: 0 });
    s.addText(b[1], { x: x + 0.16, y: y + 0.46, w: w - 0.3, h: 0.62, fontSize: 11, bold: true, fontFace: MONO, color: C.txt, lineSpacingMultiple: 1.05, margin: 0 });
    s.addText(b[2] + "\n" + b[3], { x: x + 0.16, y: y + 1.12, w: w - 0.3, h: 0.66, fontSize: 10.5, fontFace: KR, color: C.mut, lineSpacingMultiple: 1.15, margin: 0 });
  });
  s.addText("준비물: t.db(예시 쿼리로 생성) + sel.sql(한 줄) — 시나리오에 따라 스택 캡처 5장을 슬라이드와 대조", { x: M, y: 5.65, w: 11.6, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
  s.addNotes("큐시트: 터미널 15분. 각 bp에서 bt 8만 찍고 continue. 파일 DB여야 unixRead가 걸린다(:memory:는 VFS 파일 읽기가 없음 — 66장).");
})();

(function () { // 54. 시연 명령
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 명령", title: "시연 명령 — week03.gdb 스크립트", type: "T6 시연" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.6, h: 4.8, title: "week03.gdb — SQLite 3.54.1 (version-3.54.1)", fs: 11.5, lines: [
    ["# week03.gdb — SQLite 3.54.1 (version-3.54.1)", 2],
    ["# 실행: gdb -batch -x week03.gdb --args ./sqlite3 t.db < sel.sql", 2],
    ["set pagination off", 0],
    ["break runOneSqlLine          # 예시 쿼리 줄로 진입 보조", 0],
    ["run t.db < sel.sql", 0],
    ["disable 1", 0],
    ["break sqlite3_prepare_v2", 1],
    ["continue ; bt 8              # bp1", 0],
    ["break sqlite3RunParser ; disable 2", 1],
    ["continue ; bt 8              # bp2 (첫 히트 = 예시 쿼리)", 0],
    ["break sqlite3VdbeExec ; ignore 4 2 ; disable 3", 1],
    ["continue ; bt 8              # bp3 (스키마 스캔 2회 건너뜀)", 0],
    ["break sqlite3BtreeTableMoveto ; disable 4", 1],
    ["continue ; bt 8              # bp4", 0],
    ["break unixRead ; disable 5", 1],
    ["continue ; bt 8              # bp5", 0],
    ["kill ; quit", 2]
  ]});
  lib.bullets(s, [
    "sel.sql = SELECT 문 한 줄 — runOneSqlLine가 곧 예시 쿼리",
    "ignore 카운트가 핵심: 스키마 로드의 내부 실행(2회)을 건너뛴다",
    "이 순서는 전부 실측으로 맞춘 값 — 다른 버전이면 재검증",
    "스크립트 머리 주석에 버전 기록 (배지 규칙)"
  ], 8.5, 1.9, 4.25, 3.4, { fs: 12.5, gap: 8 });
  s.addNotes("큐시트: 스크립트 그대로 배포. bt 8 출력을 55장 슬라이드와 나란히 놓고 대조. -O0 빌드라면 ignore 카운트가 달라질 수 있음을 미리 경고.");
})();

(function () { // 55. 각 bp의 스택 (실측)
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 기대 출력 1/2", title: "bt 8 — 5개 스택 (3.54.1 실측, 요약)", type: "T6 시연" });
  btCard(s, M, 1.66, 6.05, 2.45, "bp1 sqlite3_prepare_v2 — 깊이 5", [
    "sqlite3_prepare_v2   prepare.c",
    "shell_exec           shell.c",
    "runOneSqlLine        shell.c",
    "process_input        shell.c",
    "main                 shell.c"
  ], 10.5);
  btCard(s, 6.85, 1.66, 5.9, 2.45, "bp2 sqlite3RunParser — 깊이 9", [
    "sqlite3RunParser     tokenize.c",
    "sqlite3Prepare       prepare.c",
    "sqlite3LockAndPrepare prepare.c",
    "sqlite3_prepare_v2   prepare.c",
    "shell_exec / runOneSqlLine / process_input / main"
  ], 10.5);
  btCard(s, M, 4.3, 3.9, 2.45, "bp3 sqlite3VdbeExec — 깊이 9", [
    "sqlite3VdbeExec      vdbe.c",
    "sqlite3Step          vdbeapi.c",
    "sqlite3_step         vdbeapi.c",
    "sqlite3_format_query_result shell.c",
    "shell_exec / … / main"
  ], 10);
  btCard(s, 4.65, 4.3, 3.9, 2.45, "bp4 sqlite3BtreeTableMoveto — 10", [
    "sqlite3BtreeTableMoveto btree.c",
    "sqlite3VdbeExec      vdbe.c  (OP_SeekRowid)",
    "sqlite3Step / sqlite3_step",
    "sqlite3_format_query_result shell.c",
    "shell_exec / … / main"
  ], 10);
  btCard(s, 9.4, 4.3, 3.35, 2.45, "bp5 unixRead — 깊이 17", [
    "unixRead             os_unix.c",
    "sqlite3OsRead        os.c",
    "readDbPage           pager.c",
    "getPageNormal        pager.c",
    "sqlite3PagerGet …(이하 ⑧→①)"
  ], 10);
  s.addText("위 프레임 = #0(현재 함수). 실제 -O2 -g 출력에는 인라인 복제 프레임(sqlite3_step·LockAndPrepare 2줄)이 섞인다", { x: M, y: 6.85, w: 11.6, h: 0.3, fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 56. 기대 출력 — 깊이 변화
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 기대 출력 2/2", title: "기대 출력 — 깊이 5 → 9 → 9 → 10 → 17", type: "T6 시연" });
  const pts = [[5, "prepare_v2"], [9, "RunParser"], [9, "VdbeExec"], [10, "TableMoveto"], [17, "unixRead"]];
  pts.forEach(function (pt, i) {
    const x = M + i * 2.35, maxH = 3.3, h = maxH * pt[0] / 17;
    const y = 2.2 + (maxH - h);
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: x, y: y, w: 1.95, h: h, rectRadius: 0.05, fill: { color: i === 4 ? C.acc : C.pri }, shadow: sh() });
    s.addText(String(pt[0]), { x: x, y: y - 0.5, w: 1.95, h: 0.45, align: "center", fontSize: 21, bold: true, fontFace: MONO, color: i === 4 ? C.acc : C.pri, margin: 0 });
    s.addText(pt[1], { x: x - 0.05, y: y + h + 0.08, w: 2.05, h: 0.32, align: "center", fontSize: 10.5, fontFace: MONO, color: C.txt, margin: 0 });
    s.addShape(p.shapes.LINE, { x: x, y: 2.2 + maxH, w: 1.95, h: 0, line: { color: C.lineC, width: 1 } });
  });
  s.addText("프레임 수", { x: W - M - 1.6, y: 1.75, w: 1.6, h: 0.3, align: "right", fontSize: 11, fontFace: KR, color: C.mut, margin: 0 });
  lib.bullets(s, [
    "prepare 구간(5→9): ②③④가 프레임을 쌓는다",
    "step 재진입(9): 스택은 리셋되고 ⑤부터 다시",
    "아래로 갈수록 1~2프레임씩 — 계층의 물리적 흔적",
    "17프레임: 8계층 + 쉘 4 + 인라인 복제 5 (-O2 -g 실측)"
  ], M, 6.0, 11.6, 1.0, { fs: 12.5, gap: 4 });
  s.addNotes("큐시트: 터미널에서 숫자를 소리 내어 세어보기 — '다섯… 아홉… 열… 열일곱'. -O0 수업 빌드에서는 복제 프레임이 합쳐져 16~15로 잡힐 수 있다(63장).");
})();

(function () { // 57. 관찰 포인트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 관찰", title: "관찰 포인트 — 바닥에서 올려다본 스택", type: "T6 시연" });
  btCard(s, M, 1.7, 5.6, 3.5, "bp5 unixRead — 아래에서 위로 (실측 역방향)", [
    "unixRead            os_unix.c     ⑧",
    "sqlite3OsRead       os.c          ⑧",
    "readDbPage          pager.c       ⑦",
    "getPageNormal       pager.c       ⑦",
    "sqlite3PagerGet     pager.c       ⑦",
    "getAndInitPage      btree.c       ⑥",
    "moveToRoot          btree.c       ⑥",
    "sqlite3BtreeTableMoveto btree.c   ⑥"
  ], 11);
  lib.bullets(s, [
    "이 목록을 거꾸로 읽으면 그림 C의 오른쪽 절반 — 위에서 본 지도와 아래에서 본 스택이 같다",
    "실측 디테일: unixRead(…, amt=4096, offset=4096) — 페이지 크기 4KB와 '페이지 2'가 인자로 보인다!",
    "12주 vfstrace 로그의 xRead(offset,n)이 바로 이 호출 — 이번 스택이 예고편",
    "10주 hexdump에서 같은 오프셋을 바이트로 다시 만난다"
  ], 6.55, 1.95, 6.2, 3.3, { fs: 13, gap: 8 });
  s.addText("offset=4096 = 파일의 두 번째 4KB 블록 = t의 루트 페이지(32장 OpenRead p2=2) — EXPLAIN·스택·파일이 하나로 이어지는 순간", { x: M, y: 5.6, w: 11.6, h: 0.6, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, lineSpacingMultiple: 1.2, margin: 0 });
})();

(function () { // 58. 돌아와서 질문
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 마무리", title: "돌아와서 — 물을 질문 2개", type: "T6 시연" });
  const qs = [["Q1", "가장 깊은 곳에서 파일을 읽은 함수는?", "unixRead — amt=4096(페이지 크기), offset=4096(페이지 2)을 인자로 실측"],
              ["Q2", "prepare와 step 중 파일을 읽는 쪽은?", "본문 데이터는 step. 단 첫 prepare가 스키마 페이지(1페이지)를 읽는다 — bt에서 sqlite3InitOne 프레임으로 목격"]];
  qs.forEach(function (q, i) {
    const y = 2.0 + i * 1.75;
    lib.card(s, M, y, 11.6, 1.5, i === 1 ? C.accSoft : C.tint2, i === 1 ? C.acc : C.lineC);
    s.addText(q[0], { x: M + 0.32, y: y, w: 0.95, h: 1.5, fontSize: 26, bold: true, fontFace: MONO, color: i === 1 ? C.acc : C.pri, valign: "middle", margin: 0 });
    s.addText(q[1], { x: M + 1.4, y: y + 0.2, w: 9.9, h: 0.5, fontSize: 16.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
    s.addText(q[2], { x: M + 1.4, y: y + 0.75, w: 9.9, h: 0.55, fontSize: 13, fontFace: KR, color: i === 1 ? "7A4A05" : C.mut, margin: 0 });
  });
  s.addText("보너스 질문 — :memory: DB에서 bp5가 안 걸리는 이유는? (66장에서 정답)", { x: M, y: 5.75, w: 11.6, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 59. 시연 정리
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "시연 · 마무리", title: "시연 정리 — 스택은 살아있는 아키텍처 다이어그램", type: "T6 시연" });
  s.addText("2주에 배운 8계층 그림을\n오늘 스택 17프레임으로\n직접 밟아봤다", { x: M, y: 1.85, w: 8.2, h: 2.2, fontSize: 28, bold: true, fontFace: KR, color: C.pri, lineSpacingMultiple: 1.15, margin: 0 });
  lib.bullets(s, [
    "지도(그림 B) ↔ 실체(bt)가 대응한다는 확인 — 방법론 3단계 '계층'의 증명",
    "같은 스택의 바닥을 12주 vfstrace가 I/O 로그로, 10주 hexdump가 바이트로 채운다",
    "EXPLAIN 9줄·스택 5장이면 3주 전체를 언제든 복습할 수 있다"
  ], M, 4.25, 8.3, 1.9, { fs: 14.5 });
  lib.card(s, 9.1, 1.9, 3.65, 3.6, C.ink, C.ink);
  s.addText("다음 시연 예고", { x: 9.38, y: 2.2, w: 3.1, h: 0.4, fontSize: 15, bold: true, fontFace: KR, color: C.codeHl, margin: 0 });
  s.addText("7주 — gdb next로\n한 opcode씩 밟으며\naMem의 변화를 봄\n\n12주 — vfstrace로\n이 스택 바닥의\nI/O를 전부 로깅", { x: 9.38, y: 2.75, w: 3.1, h: 2.6, fontSize: 13, fontFace: KR, color: C.codeTx, lineSpacingMultiple: 1.35, margin: 0 });
})();

// ============================================================ T7 정리 (60~63)
(function () { // 60. 핵심 3문장
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "핵심 3문장", type: "T7 정리" });
  const ks = [["1", "SQL은 컴파일 후 실행된다 — prepare가 Vdbe 프로그램을 만들고 step이 그것을 돌린다"],
              ["2", "스택 깊이 = 계층 깊이 — 실측 5 → 9 → 9 → 10 → 17, gdb bt가 아키텍처를 증명한다"],
              ["3", "EXPLAIN이 프로그램 listing이다 — 오늘 쿼리는 9개 명령, 이 표가 7주의 교재다"]];
  ks.forEach(function (k, i) {
    const y = 1.95 + i * 1.5;
    s.addText(k[0], { x: M, y: y, w: 0.85, h: 1.2, fontSize: 46, bold: true, fontFace: KR, color: C.acc, margin: 0 });
    s.addText(k[1], { x: M + 1.05, y: y + 0.08, w: 10.6, h: 1.05, fontSize: 19, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
    if (i < 2) s.addShape(p.shapes.LINE, { x: M + 1.05, y: y + 1.32, w: 10.6, h: 0, line: { color: C.lineC, width: 0.75 } });
  });
})();

(function () { // 61. 다음 주 예고 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "정리", title: "다음 주 예고 — P2 시작", type: "T7 정리", dark: true });
  s.addText("4주 — 토크나이저\n문자를 토큰으로", { x: M, y: 1.9, w: 9, h: 1.6, fontSize: 36, bold: true, fontFace: KR, color: "FFFFFF", lineSpacingMultiple: 1.08, margin: 0 });
  s.addText("오늘 sqlite3RunParser() 루프에서 딱 한 줄이었던\nsqlite3GetToken()을 끝까지 연다 — 분류표 256바이트와 switch 하나.", { x: M, y: 3.7, w: 9.4, h: 0.95, fontSize: 16, fontFace: KR, color: C.lmut, lineSpacingMultiple: 1.3, margin: 0 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.95, w: 6.4, h: 0.62, rectRadius: 0.06, fill: { color: C.inkCard }, line: { color: C.acc, width: 1 } });
  s.addText("첫 변경 시연도 4주 — 키워드 1개 추가", { x: M + 0.25, y: 4.95, w: 6.0, h: 0.62, fontSize: 14, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
  s.addText("04", { x: 9.4, y: 1.3, w: 3.3, h: 4.0, fontSize: 200, bold: true, fontFace: KR, color: C.inkSoft, align: "right", margin: 0 });
  s.addNotes("P2(위→아래) 시작 — 4주 T1의 '지난주가 넘겨준 것'은 오늘의 EXPLAIN 표(19장 재게시 예정).");
})();

(function () { // 62. 읽어볼 것
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "읽어볼 것 — 다음 주까지", type: "T7 정리" });
  const rs = [["src/shell.c : main() 주변", "process_input·runOneSqlLine·shell_exec 흐름만 (전체 4만 줄 아님)", "필수"],
              ["src/prepare.c : sqlite3LockAndPrepare()", "오늘 14·15장 발췌를 직접 열어 확인 — 뮤텍스와 재시도", "필수"],
              ["src/vdbeapi.c : sqlite3_step()", "mutex-retry 구조 비교 — prepare와 같은 패턴", "권장"],
              ["직접: ./sqlite3 t.db + EXPLAIN", "예시 쿼리로 9줄 재현해 보기 — 교재와 눈으로 대조", "권장"]];
  rs.forEach(function (r, i) {
    const y = 1.9 + i * 1.15;
    lib.card(s, M, y, 11.6, 0.98, C.tint2, C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y + 0.1, w: 6.4, h: 0.42, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, margin: 0 });
    s.addText(r[1], { x: M + 0.3, y: y + 0.55, w: 8.6, h: 0.38, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M + 10.15, y: y + 0.28, w: 1.15, h: 0.42, rectRadius: 0.05, fill: { color: i < 2 ? C.accSoft : C.tint } });
    s.addText(r[2], { x: M + 10.15, y: y + 0.28, w: 1.15, h: 0.42, align: "center", valign: "middle", fontSize: 11, bold: true, fontFace: KR, color: i < 2 ? "9A5B08" : C.pri, margin: 0 });
  });
})();

(function () { // 63. 버전 노트
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "정리", title: "버전 노트 — 이 덱의 실측과 대체 식별자", type: "T7 정리" });
  lib.termCard(s, { x: M, y: 1.7, w: 7.3, h: 2.5, title: "제작 검증 명령 (전부 3.54.1에서 실측)", fs: 12, lines: [
    ["$ ./sqlite3 --version   # 3.54.1 2026-10-16 ...", 0],
    ["$ ./sqlite3 :memory: ... EXPLAIN SELECT ...   # 9 opcode", 1],
    ["$ grep -n 'process_input\\|runOneSqlLine\\|shell_exec' shell.c", 0],
    ["$ grep -n 'sqlite3RunParser' src/tokenize.c   # :600", 1],
    ["$ gdb -batch -x week03.gdb ./sqlite3          # bt 5종", 1]
  ]});
  lib.bullets(s, [
    "EXPLAIN opcode 9종·순서는 3.54.1 실측 그대로 — 인접 버전에서 미세 변동 가능",
    "쉘 스텝 루프가 sqlite3_format_query_result() 안에 있음 (3.54 신규 QRF 구조 — 구교재의 shell_exec 직접 루프와 다름)",
    "스택 깊이는 -O2 -g 빌드 기준 — 인라인 복제 프레임 포함 (-O0 수업 빌드는 1~2개 적게 잡힘)",
    "gdb 주소창 sqlite3.c 줄번호는 amalgamation 빌드 — 분리 트리 함수명으로 읽는다"
  ], 8.15, 1.85, 4.55, 4.0, { fs: 12, gap: 7 });
  s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: 4.42, w: 7.3, h: 0.88, rectRadius: 0.05, fill: { color: C.accSoft }, line: { color: C.acc, width: 0.75 } });
  s.addText("발췌 함수 전부 grep 확인: main/process_input/runOneSqlLine/shell_exec/prepare_v2/LockAndPrepare/RunParser/VdbeExec/TableMoveto/unixRead", { x: M + 0.18, y: 4.42, w: 6.95, h: 0.88, fontSize: 11.5, fontFace: KR, color: "7A4A05", valign: "middle", lineSpacingMultiple: 1.15, margin: 0 });
  s.addText("3.55가 나와도 이 덱은 3.54.1 고정 — 갱신 절차는 계획서 부록 2", { x: M, y: 5.55, w: 7.3, h: 0.35, fontSize: 12.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addNotes("대체 식별자 목록: sqlite3RunParser는 tokenize.c:600 (확인), sqlite3_prepare_v2는 prepare.c:958 (vdbeapi 아님), 쉘 스텝 루프는 sqlite3_format_query_result (shell.c:4083).");
})();

// ============================================================ 예비·심화 (64~70)
(function () { // 64. sqlite3_exec와의 차이
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — sqlite3_exec와의 차이", type: "T2 개념" });
  const rows = [["sqlite3_exec (legacy.c)", "한 번에 끝 — 콜백으로 행 전달", "SELECT*FROM sqlite_master 스캔(44장)·isDatabaseFile(42장)처럼 '내부'에서 씀"],
                ["prepare + step + column", "문을 저장해 두고 한 행씩 — 값 접근·bind·재실행 가능", "응용 코드의 표준 경로 — 오늘 우리가 걷은 길"]];
  rows.forEach(function (r, i) {
    const y = 1.9 + i * 1.6;
    lib.card(s, M, y, 11.6, 1.4, i ? C.accSoft : C.tint2, i ? C.acc : C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y + 0.12, w: 4.3, h: 0.46, fontSize: 14.5, bold: true, fontFace: MONO, color: i ? "9A5B08" : C.pri, margin: 0 });
    s.addText(r[1], { x: M + 0.3, y: y + 0.62, w: 4.6, h: 0.6, fontSize: 12, fontFace: KR, color: C.mut, margin: 0 });
    s.addText(r[2], { x: M + 5.1, y: y + 0.12, w: 6.2, h: 1.15, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("exec도 안에서는 prepare_v2 + step이다 (실측 스택: sqlite3_exec → prepare_v2) — 2주 '구식 인터페이스의 결정' 회수", { x: M, y: 5.35, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 65. 재사용과 재컴파일
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — 문 재사용과 재컴파일 조건", type: "T2 개념" });
  lib.bullets(s, [
    "같은 문장은 다시 prepare하지 않고 sqlite3_reset() 후 재실행 — pc만 처음으로 (7주 35장)",
    "재컴파일 트리거 3가지: SQLITE_SCHEMA 감지 · sqlite3_prepare 대신 새 문 필요 · expired 플래그",
    "prepare_v2/v3는 원문 SQL을 저장(SQLITE_PREPARE_SAVESQL)해 재컴파일을 가능하게 — 48장 발췌",
    "빈번한 질의의 답: '매번 prepare하면 느린가?' — 문 캐시가 응답하지만 원리는 위 3가지"
  ], M, 1.95, 11.5, 2.6, { fs: 15, gap: 11 });
  lib.card(s, M, 4.85, 11.6, 1.15, C.tint, C.lineC);
  s.addText("실습 제안 — t.db에서 같은 SELECT를 100번 step할 때 sqlite3_prepare_v2가 몇 번 걸리는지 gdb로 세어 보라 (답: 1번)", { x: M + 0.3, y: 4.85, w: 11.0, h: 1.15, fontSize: 13.5, bold: true, fontFace: KR, color: C.pri, valign: "middle", margin: 0 });
})();

(function () { // 66. :memory:와 파일 DB
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — :memory:와 파일 DB (실측 교훈)", type: "T2 개념" });
  const cmp = [[":memory:", "메모리 DB — VFS가 memdb", "unixRead 무히트(실측) — 페이지 I/O가 없다", C.tint2],
               ["t.db (파일)", "unix VFS — os_unix.c", "bp5에서 unixRead(amt=4096, offset=4096) 적중", C.accSoft]];
  cmp.forEach(function (c, i) {
    const y = 1.95 + i * 1.5;
    lib.card(s, M, y, 11.6, 1.3, c[3], i ? C.acc : C.lineC);
    s.addText(c[0], { x: M + 0.3, y: y, w: 2.6, h: 1.3, fontSize: 15, bold: true, fontFace: MONO, color: i ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(c[1], { x: M + 3.1, y: y + 0.18, w: 3.6, h: 0.95, fontSize: 12.5, fontFace: KR, color: C.mut, valign: "middle", margin: 0 });
    s.addText(c[2], { x: M + 6.9, y: y, w: 4.4, h: 1.3, fontSize: 13, bold: true, fontFace: KR, color: C.txt, valign: "middle", lineSpacingMultiple: 1.2, margin: 0 });
  });
  s.addText("EXPLAIN은 둘 다 같다(프로그램은 동일) — 달라지는 것은 실행의 아래 3계층뿐. 계층화의 이점을 실측으로 확인한 사례", { x: M, y: 5.2, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
  s.addText("58장 보너스 질문의 정답 — :memory:는 파일 읽기가 없어 bp5가 걸리지 않는다", { x: M, y: 5.68, w: 11.6, h: 0.35, fontSize: 12.5, fontFace: KR, color: C.mut, margin: 0 });
})();

(function () { // 67. EQP vs EXPLAIN
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — EXPLAIN QUERY PLAN vs EXPLAIN", type: "T2 개념" });
  lib.termCard(s, { x: M, y: 1.8, w: 6.6, h: 2.5, title: "실측 — 3.54.1", fs: 12.5, lines: [
    ["sqlite> EXPLAIN QUERY PLAN SELECT b FROM t WHERE a=2;", 0],
    ["QUERY PLAN", 1],
    ["`--SEARCH t USING INTEGER PRIMARY KEY (rowid=?)", 1],
    [" ", 2],
    ["sqlite> EXPLAIN SELECT b FROM t WHERE a=2;", 0],
    ["(9줄 전체 listing — 30장)", 2]
  ]});
  lib.bullets(s, [
    "EQP = 플래너의 결정 요약 — 디버깅 첫 관문 (9주 본격)",
    "EXPLAIN = VDBE 프로그램 전체 — 실행까지 포함",
    "SEARCH … INTEGER PRIMARY KEY가 오늘 SeekRowid의 정체",
    "SCAN이면 전체 훑기 — 같은 쿼리, 다른 프로그램 (9주 비교판)"
  ], 7.55, 1.95, 5.2, 2.6, { fs: 13, gap: 8 });
  s.addText("관례: 성능 문제는 EQP 먼저, 이상하면 EXPLAIN, 그래도 모르면 gdb — 오늘 배운 3단계 무기", { x: M, y: 5.55, w: 11.6, h: 0.4, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 68. 커서와 레지스터 미리보기
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — EXPLAIN 표기 미리 읽기 (7주 예고)", type: "T2 개념" });
  const rows = [["cursor 0", "OpenRead가 연 커서 0번 = 테이블 t", "Vdbe.apCsr[0]"],
                ["r[1], r[2]", "레지스터 1번·2번 — 값 셀", "Vdbe.aMem[1..2]"],
                ["p1/p2/p3", "명령의 인자 — 커서·점프처·대상 레지스터", "VdbeOp.p1..p3"],
                ["comment", "사람용 해설 — 생성 시각에 문자열로 심음", "p4 (EXPLAIN_COMMENTS)"]];
  rows.forEach(function (r, i) {
    const y = 1.9 + i * 0.95;
    lib.card(s, M, y, 11.6, 0.8, i % 2 ? C.tint2 : "FFFFFF", C.lineC);
    s.addText(r[0], { x: M + 0.3, y: y, w: 2.2, h: 0.8, fontSize: 14, bold: true, fontFace: MONO, color: C.pri, valign: "middle", margin: 0 });
    s.addText(r[1], { x: M + 2.7, y: y, w: 6.0, h: 0.8, fontSize: 12.5, fontFace: KR, color: C.txt, valign: "middle", margin: 0 });
    s.addText(r[2], { x: M + 8.9, y: y, w: 2.5, h: 0.8, fontSize: 11.5, fontFace: MONO, color: C.mut, valign: "middle", margin: 0 });
  });
  s.addText("오늘 표의 모든 수가 7주 struct Vdbe 필드로 대응 — 이름을 먼저 봐 두면 7주가 반칩니다", { x: M, y: 5.9, w: 11.6, h: 0.35, fontSize: 13.5, bold: true, fontFace: KR, color: C.txt, margin: 0 });
})();

(function () { // 69. Q&A
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "질의응답", type: "T2 개념" });
  s.addText("Q&A", { x: M, y: 2.2, w: 6, h: 1.7, fontSize: 88, bold: true, fontFace: KR, color: C.tint, margin: 0 });
  lib.bullets(s, [
    "예상 1 — \"왜 준비된 문(prepared)이 필요한가?\" → 같은 프로그램 n번 실행 + bind + 재컴파일 관리 (65장)",
    "예상 2 — \"EXPLAIN의 주석은 누가 쓰나?\" → 코드 생성기가 p4 문자열로 — 1주 빌드 옵션 회수 (68장)",
    "예상 3 — \"이 경로는 버전마다 같나?\" → 순서는 같아도 세부(스텝 루프 위치 등)는 다르다 — 그래서 3.54.1 고정 (63장)"
  ], M, 4.2, 11.4, 1.9, { fs: 14 });
})();

(function () { // 70. PREPARE 플래그
  const s = lib.newSlide();
  lib.chrome(s, { kicker: "예비 · 심화", title: "심화 — SQLITE_PREPARE_* 플래그", type: "T2 개념" });
  const fl = [["SQLITE_PREPARE_SAVESQL", "원문 SQL 저장 — prepare_v2가 암묵 사용 (13장 발췌에서 목격)", 1],
              ["SQLITE_PREPARE_PERSISTENT", "장기 문 전용 — lookaside 끄고 튼튼히 (prepare_v3용)"],
              ["SQLITE_PREPARE_NORMALIZE", "정규화된 문 저장 — 문 캐시용"],
              ["SQLITE_PREPARE_NO_VTAB", "가상테이블 참조 금지 — 스키마 로딩 중 내부용 (44장과 연결)"]];
  fl.forEach(function (f, i) {
    const y = 1.9 + i * 1.0;
    lib.card(s, M, y, 11.6, 0.86, f[2] ? C.accSoft : C.tint2, f[2] ? C.acc : C.lineC);
    s.addText(f[0], { x: M + 0.3, y: y, w: 4.6, h: 0.86, fontSize: 13, bold: true, fontFace: MONO, color: f[2] ? "9A5B08" : C.pri, valign: "middle", margin: 0 });
    s.addText(f[1], { x: M + 5.1, y: y, w: 6.2, h: 0.86, fontSize: 12.5, fontFace: KR, color: f[2] ? "7A4A05" : C.mut, valign: "middle", margin: 0 });
  });
  s.addText("v2와 v3의 차이가 정확히 이 플래그 하나 — 2주 API 표의 복습", { x: M, y: 6.0, w: 11.6, h: 0.35, fontSize: 13, fontFace: KR, color: C.mut, margin: 0 });
})();

// ============================================================ 예비 (71~72)
(function () { // 71. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 71 — gdb 실패 시 진행 순서", type: "예비", dark: true });
  const st = [["1", "55장 실측 스택 5장으로 대체", "이 덱의 출력이 곧 기대 출력"],
              ["2", "녹화 영상 재생 (2분)", "week03.gdb 배치 실행 화면"],
              ["3", "EXPLAIN 실습으로 전환", "터미널 1개로도 30~35장 검증 가능"]];
  st.forEach(function (t, i) {
    const y = 2.2 + i * 1.2;
    s.addShape(p.shapes.ROUNDED_RECTANGLE, { x: M, y: y, w: 10.5, h: 1.0, rectRadius: 0.05, fill: { color: C.inkCard }, line: { color: C.inkSoft, width: 0.8 } });
    s.addText(t[0], { x: M + 0.3, y: y, w: 0.7, h: 1.0, fontSize: 24, bold: true, fontFace: KR, color: C.codeHl, valign: "middle", margin: 0 });
    s.addText(t[1], { x: M + 1.2, y: y + 0.12, w: 9.0, h: 0.45, fontSize: 15, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
    s.addText(t[2], { x: M + 1.2, y: y + 0.58, w: 9.0, h: 0.38, fontSize: 12, fontFace: KR, color: C.lmut, margin: 0 });
  });
})();

(function () { // 72. 예비 카드 (dark)
  const s = lib.newSlide(true);
  lib.chrome(s, { kicker: "예비", title: "예비 슬라이드 72 — 종료", type: "예비", dark: true });
  s.addText("3주 완료 — 다음 주 \"토크나이저\"", { x: M, y: 2.9, w: 11, h: 0.9, fontSize: 30, bold: true, fontFace: KR, color: "FFFFFF", margin: 0 });
  s.addText("SQLite 3.54.1 · version-3.54.1 · 2026-10-16", { x: M, y: 3.9, w: 10, h: 0.5, fontSize: 15, fontFace: MONO, color: C.codeHl, margin: 0 });
  s.addText("예시 쿼리와 EXPLAIN 9줄은 15주 내내 함께한다 — 복습은 30장부터", { x: M, y: 4.6, w: 10.5, h: 0.4, fontSize: 13, fontFace: KR, color: C.lmut, margin: 0 });
})();

p.writeFile({ fileName: "../decks/week03.pptx" }).then(function () {
  console.log("written: decks/week03.pptx, slides =", lib.pageNo());
});
