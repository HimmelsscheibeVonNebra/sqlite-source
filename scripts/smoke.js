// smoke.js — deck-lib.js 검증용 5장 스모크 덱
const pptxgen = require("pptxgenjs");
const makeLib = require("./deck-lib");
const p = new pptxgen();
p.layout = "LAYOUT_WIDE";
const lib = makeLib(p, { week: 7, foot: "SQLite 소스 분석 · 7주 — VDBE", total: 72 });

// 1. diagramA
let s = lib.newSlide();
lib.chrome(s, { kicker: "로드맵", title: "그림 A 스모크 — 15주 진행 순서", type: "T1 로드맵" });
lib.diagramA(s, 7);

// 2. diagramB 강조
s = lib.newSlide();
lib.chrome(s, { kicker: "로드맵", title: "그림 B 스모크 — ⑤ VDBE 강조", type: "T1 로드맵" });
lib.diagramB(s, [4], "★ = 생성 파일. 오늘은 ⑤ 계층.");

// 3. diagramB 다중 강조 + 무강조
s = lib.newSlide();
lib.chrome(s, { kicker: "로드맵", title: "그림 B 스모크 — ④+⑥ 동시 강조 / 무강조", type: "T1 로드맵" });
lib.diagramB(s, [3, 5], "9주: 플래너(④)가 B-Tree(⑥)의 비용을 안다.");

// 4. trace
s = lib.newSlide();
lib.chrome(s, { kicker: "추적", title: "T5 trace 스모크", type: "T5 추적" });
lib.trace(s, {
  step: "2 / 6",
  stack: [["main()", "shell.c"], ["process_input()", "shell.c"], ["runOneSqlLine()", "shell.c"], ["shell_exec()", "shell.c", "cur"], ["sqlite3_prepare_v2()", "prepare.c"]],
  file: "src/prepare.c : sqlite3LockAndPrepare()",
  lines: [
    ["int sqlite3LockAndPrepare(", 0],
    ["  sqlite3 *db, const char *zSql, ...", 0],
    ["){", 0],
    ["  sqlite3_mutex_enter(db->mutex);   /* 2주 가설 확인 */", 1],
    ["  do{", 0],
    ["    rc = sqlite3Prepare(db, ...);", 1],
    ["  }while( rc==SQLITE_SCHEMA );      /* 재시도 루프 */", 0],
    ["  ...", 2]
  ],
  caption: "해설: 뮤텍스 획득 → 스키마 변경 시 재시도. 3주 본무대."
});

// 5. weekTrack + noteChip + termCard
s = lib.newSlide();
lib.chrome(s, { kicker: "로드맵", title: "weekTrack 스모크", type: "T1 로드맵" });
lib.weekTrack(s, 7, "7주차 — P2 위에서 아래로(4~8주), 계층 ⑤ VDBE");
lib.termCard(s, { x: lib.M, y: 1.8, w: 6.5, h: 2.2, title: "터미널", fs: 13, lines: [["$ ./sqlite3 :memory:", 0], ["sqlite> .version", 0], ["3.54.1 2026-10-16 14:45:20 ...", 1], ["(관찰)", 2]] });
lib.noteChip(s, lib.M, 4.4, 9.0, "noteChip 스모크 — 주황 배지 확인용 문장입니다.");

p.writeFile({ fileName: "../decks/smoke.pptx" }).then(function () { console.log("smoke ok", lib.pageNo()); });
