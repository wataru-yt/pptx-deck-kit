// theme_preview.js : テーマ（theme.json）の見た目を、2ページの見本で確かめる（棒グラフ・工程の流れ。内容は架空）
//   テーマに表紙・章扉の背景（master.cover・master.chapter。会社のテンプレートから読んだもの）があるときだけ、その背景を確かめるページを前に足す（置き場所どおりに仮の文字を書く）
// 使い方: node theme_preview.js <theme.json のパス | 既成のテーマの名前 | auto> <出力.pptx>
//   保存する前の theme.json を、そのファイルだけで描く（個人・プロジェクトの theme.json は読まない）
//   pptxgenjs はプラグインの node_modules から読む（プラグインの中で動かせば自動で見つかる）
const path = require("path");
const pptxgen = require("pptxgenjs");
const { createDeck } = require(path.join(__dirname, "..", "..", "pptx-deck-design", "assets", "deck-parts.js"));
const [themeArg, outArg] = process.argv.slice(2);
if (!themeArg || !outArg) { console.error("使い方: node theme_preview.js <theme.json | 名前 | auto> <出力.pptx>"); process.exit(1); }
const theme = themeArg === "auto" ? "blue" : (/\.json$/i.test(themeArg) ? path.resolve(themeArg) : themeArg);
const pres = new pptxgen();
const d = createDeck(pres, { theme, themeFiles: false, soWhat: false, audience: "insider", footerText: "見た目の確認", nav: [{ name: "売上の推移", ch: 1 }, { name: "業務の流れ", ch: 2 }, { name: "今後の計画", ch: 3 }] }); // 章ナビは、テーマに nav があるときだけ出る
const LEAD = d.theme.lead; // リード文なしのテーマ（"lead": false）では、リードの代わりに要点を図の中に大きく書く
// 会社の背景の上に、仮の文字を置き場所（boxes）どおりに書く。置き場所の無い文字は書かない（題だけは、無ければ左の中ほどに書く）
const SAMPLE = {
  cover: { title: ["見た目の確認", 40], sub: ["表紙の副題の例", 18], date: ["2026年11月", 14], affil: [d.theme.cover.affil, 14] },
  chapter: { num: ["01", 20], title: ["売上の推移", 30] },
};
for (const type of ["cover", "chapter"]) {
  const m = d.theme.master[type];
  if (!m) continue;
  const s = d.blank(type);
  const boxes = { ...m.boxes, title: { x: d.M, y: 2.8, w: d.BW, h: 1.2, ...m.boxes.title } };
  const bg = String((m.background || {}).color || "").replace(/^#/, ""), dark = /^[0-9A-F]{6}$/i.test(bg) && [0, 2, 4].every(i => parseInt(bg.slice(i, i + 2), 16) < 110);
  const ink = dark && [0, 2, 4].every(i => parseInt(d.C.ink.slice(i, i + 2), 16) < 110) ? "FFFFFF" : d.C.ink; // 置き場所に色が無いとき
  for (const [name, [text, size]] of Object.entries(SAMPLE[type])) {
    const b = boxes[name];
    if (!b || !text) continue;
    d.T(s, text, { objectName: `dk:${type}:${name}`, x: b.x ?? d.M, y: b.y ?? 2.8, w: b.w ?? d.BW, h: b.h ?? 0.5, fontSize: b.size ?? size, color: b.color ?? ink, align: b.align ?? "left", valign: b.valign ?? "middle", bold: b.bold ?? name === "title", fontFace: b.font ?? (name === "title" ? d.FHEAD : d.F) });
  }
}
d.setChapter(1);
{
  const s = d.base("売上の推移", LEAD ? "売上は2023年度の86億円から、2026年度は120億円に伸びる見込み。" : null, { point: "売上は3年で34億円の増加", focus: "2026年度の棒", ask: "どれくらい伸びる？ → 図の86から120" });
  d.figHead(s, "売上（億円、各年度）");
  d.colBars(s, { cats: ["2023年度", "2024年度", "2025年度", "2026年度"], series: [{ name: "売上", color: d.C.bar, values: [86, 97, 108, 120] }], focus: [[0, 3]], fmt: v => String(v), ...(LEAD ? {} : { top: d.BODY + 1.75 }) });
  if (!LEAD) d.keyPoint(s, "売上は3年で34億円の増加", { x: d.M, y: d.BODY + 0.45, w: 7, h: 0.8 });
}
d.setChapter(2);
{
  const s = d.base("業務の流れ", LEAD ? "業務の4工程のうち、最も時間がかかるのは約5日の確認。" : null, { point: "業務で先に直すのは、約5日の確認", focus: "3 確認の列", ask: "どこが遅い？ → 図の確認の列" });
  d.processFlow(s, {
    steps: [{ name: "申請", work: 0.5, wait: 0.5 }, { name: "承認", work: 0.3, wait: 0.7 }, { name: "確認", work: 0.5, wait: 4.5, problem: true }, { name: "発注", work: 1, wait: 1 }],
    rows: [{ label: "担当", cells: ["申請者", "上長", "購買部", "購買部"] }],
    ...(LEAD ? {} : { bottom: d.BOTTOM - 1.0 }),
  });
  if (!LEAD) d.keyPoint(s, "業務で先に直すのは、約5日の確認", { x: d.M, y: d.BOTTOM - 0.8, w: d.BW, h: 0.8 }, { align: "center" });
}
d.finalize(path.resolve(outArg));
