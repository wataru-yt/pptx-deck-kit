// record_parts.js : 見本を作るときに、どのページでどの部品を呼んだかを控える（部品の一覧を作るため。build_samples.py が使う）
// 使い方: PARTS_LOG=<出力.json> node -r ./record_parts.js sample-xxx.js out.pptx
const Module = require("module");
const fs = require("fs");
const used = {}; // 部品の名前 → 呼んだページ（1 から）
let names = [];
let pending = []; // ページを持たない下ごしらえ（timeline など）は、次に描いたページに数える
const record = (name, pages) => {
  if (!pages.length) { pending.push(name); return; }
  for (const n of [name, ...pending.splice(0)]) used[n] = [...new Set([...(used[n] || []), ...pages])];
};
const wrap = (pres, d) => {
  names = Object.keys(d);
  const count = () => pres._slides.length;
  const run = (name, fn, self, args) => {
    const before = count(), at = pres._slides.indexOf(args[0]);
    const r = fn.apply(self, args);
    record(name, at >= 0 ? [at + 1] : Array.from({ length: count() - before }, (_, i) => before + 1 + i));
    return r;
  };
  for (const name of names) {
    const fn = d[name];
    if (typeof fn !== "function") continue;
    d[name] = function (...args) {
      const r = run(name, fn, this, args);
      if (name !== "series") return r;
      // 続きのページは、返した page / pages が作る。前面の箱と札は、部品の内側で描くので、ここで数える
      const page = r.page;
      const one = p => {
        const s = page(p);
        const at = [count()];
        record("series", at);
        if (p.box) record("messageBox", at);
        if (p.overlay) record("frontCard", at);
        return s;
      };
      return { ...r, page: one, pages: ps => ps.map(one) };
    };
  }
  return d;
};
const original = Module.prototype.require;
Module.prototype.require = function (id) {
  const m = original.apply(this, arguments);
  if (!/deck-parts(\.js)?$/.test(id) || !m || !m.createDeck) return m;
  return { ...m, createDeck: (pres, opts) => wrap(pres, m.createDeck(pres, opts)) };
};
process.on("exit", () => { if (process.env.PARTS_LOG) fs.writeFileSync(process.env.PARTS_LOG, JSON.stringify({ names, used })); });
