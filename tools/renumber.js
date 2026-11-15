// renumber.js v2 — 슬라이드 생성 헬퍼 인식 + 전체 n: 재번호릿 + T 갱신 (idempotent, 마커 무관)
// 헬퍼: function NAME(...) { ... p.addSlide(...) ... } → 본문의 addSlide는 제외, NAME(숫자 호출부를 생성 지점으로 간주
const fs = require("fs");

function renumber(w) {
  const file = `${__dirname}/week${String(w).padStart(2, "0")}.js`;
  if (!fs.existsSync(file)) return;
  let t = fs.readFileSync(file, "utf8");
  const helpers = [];
  const fre = /function\s+(\w+)\s*\([^)]*\)\s*\{/g;
  let m;
  while ((m = fre.exec(t))) {
    const add = t.indexOf("p.addSlide(", m.index);
    const close = t.indexOf("\n}", m.index);
    if (add > 0 && close > 0 && add < close) helpers.push({ name: m[1], start: m.index, end: close });
  }
  const sites = [];
  let i = 0;
  while ((i = t.indexOf("p.addSlide(", i)) >= 0) {
    if (!helpers.some((h) => i > h.start && i < h.end)) sites.push({ pos: i, kind: "add" });
    i += 12;
  }
  for (const h of helpers) {
    const cre = new RegExp(`${h.name}\\(\\s*\\d+`, "g");
    let c;
    while ((c = cre.exec(t))) sites.push({ pos: c.index, kind: "call", name: h.name });
  }
  sites.sort((a, b) => a.pos - b.pos);
  for (let k = sites.length - 1; k >= 0; k--) {
    const st = sites[k], n = k + 1;
    if (st.kind === "add") {
      const seg = t.slice(st.pos, st.pos + 900);
      const mm = seg.match(/\bn:\s*\d+/);
      if (mm) t = t.slice(0, st.pos + mm.index) + `n: ${n}` + t.slice(st.pos + mm.index + mm[0].length);
    } else {
      const seg = t.slice(st.pos, st.pos + 120);
      const mm = seg.match(/\d+/);
      if (mm) t = t.slice(0, st.pos + mm.index) + String(n) + t.slice(st.pos + mm.index + mm[0].length);
    }
  }
  t = t.replace(/const (T|TOTAL) = \d+/, (mm, g1) => `const ${g1} = ${sites.length}`);
  fs.writeFileSync(file, t, "utf8");
  console.log(`week${w}: ${sites.length} slides (helpers: ${helpers.map((h) => h.name).join(",") || "none"})`);
}

const args = process.argv.slice(2).map(Number).filter(Boolean);
(args.length ? args : [1, 2, 3, 4, 9, 15]).forEach(renumber);
