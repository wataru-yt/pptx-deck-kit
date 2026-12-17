// sample-analysis.js : 経営会議の分析報告の見本（提案 → 推移 → 指標の分解 → 内訳 → 原因 → 施策 → 計画と決裁。会社も数値もすべて架空）
// 実行: NODE_PATH=<pptxgenjs と jszip の入った node_modules> node sample-analysis.js <出力先.pptx>
//
// 論旨：売上の横ばいは、郊外の店の客数減を値上げと新店が埋めた結果で、投資を新店から郊外の店へ移す判断を経営会議に求める。
// 読み手：経営会議の出席者（会社の事情を知っている人）。
//
// 色の組：green。食品と日用品の小売チェーンの報告。問題（客数の減少、手を打つ原因）は赤。
//
// 形の割り当て（1つの形は1つの意味にだけ使う）
//   自作の図（箱と矢印） … 投資をどこからどこへ移すか
//   lineChart     … 全社の売上と中期計画の推移
//   bridge        … 2年間の売上の増減の要因
//   kpiTree       … 売上の指標の分解。図だけのページ → 同じ図を敷いて値上げの影響
//   hBars         … 区分ごとの増減や差（立地、品目）
//   colBars       … 商品区分ごとの増減（郊外と、それ以外の対の棒）
//   scatter       … 競合までの距離と客数の増減の関係
//   logicTree     … 原因の分解
//   matrix2x2     … 施策の位置づけ
//   metricBars    … 投資の配分の案の比較
//   projectGantt  … 実行の計画
//   自作の図      … 決裁する1件の、金額の比較
const path = require("path");
const pptxgen = require("pptxgenjs");
const { createDeck } = require("./deck-parts");

const OUT = path.resolve(process.argv[2] || path.join(__dirname, "sample-analysis.pptx"));
const pres = new pptxgen();
const TITLE = "売上の伸び悩みの原因と打つべき手";
// 資料の目的（読み手が読後にできること）と、読み手の問い。各ページの base の answers に、そのページが答える問いを書く
const QS = [
  "何を決めればよいか",
  "売上が中期計画に届かないのはなぜか",
  "どの店・どの商品から手を打つか",
  "打ち手で、どこまで戻るか",
  "いつ、どう進め、どこで見直すか",
];
const d = createDeck(pres, {
  purpose: "経営会議の出席者が、新店から既存の店への投資の振り向け（案B）と、中期計画の見直しを決裁できる",
  questions: QS,
  audience: "insider",
  theme: "green",
  title: `${TITLE}（株式会社ABC）`,
  footerText: "株式会社ABC　経営会議 報告資料",
  nav: [
    { name: "投資の提案", ch: 1 }, { name: "売上の推移", ch: 2 }, { name: "客数と客単価", ch: 3 }, { name: "店と商品の内訳", ch: 4 },
    { name: "原因", ch: 5 }, { name: "打つべき手", ch: 6 }, { name: "計画と決裁", ch: 7 },
  ],
});
const { C, M, W, BW, FS, T } = d;
const pm = (v, digits = 1, unit = "") => d.fmtNum(v, { plus: true, digits, unit });

// ===== 数値（すべて架空） =====
// 全社の売上（億円）。中期計画は、2023年度の実績を起点に年+4%
const SALES = { years: ["2021年度", "2022年度", "2023年度", "2024年度", "2025年度"], actual: [441.0, 462.0, 480.0, 484.0, 483.0], plan: [null, null, 480.0, 499.2, 519.2] };
// 中期計画を2027年度まで年+4%で延ばした値と、案ごとの2027年度の売上の不足（億円）
const PLAN27 = 480.0 * 1.04 ** 4;
const SALES27 = { 現行: 493.0, 案A: 516.0, 案B: 499.3, 案C: 509.7 };
const GAP = k => (PLAN27 - SALES27[k]).toFixed(1);
// 既存の店の増減の要因（2023年度 → 2025年度、億円）と、新店の売上
const BRIDGE = { start: 480.0, visits: -37.4, unit: 15.4, newA: 14.5, newB: 10.5 };
// 郊外以外も含む10店：最も近い競合のディスカウント店までの距離（km）と、客数の増減率（%）
const STORES = [
  ["中央駅前店", 5.8, -1.3], ["北口店", 4.8, -2.1], ["大学前店", 6.2, 1.9], ["緑町店", 4.1, -4.1], ["桜台店", 5.0, 0.5],
  ["川沿い店", 3.6, -6.1], ["国道店", 1.2, -15.3], ["西バイパス店", 0.8, -16.5], ["南インター店", 1.9, -12.7], ["東ニュータウン店", 2.6, -8.5],
];
// 郊外の店の、商品区分ごとの売上の増減率（%）
const CATS = ["生鮮", "惣菜", "日配", "加工食品・飲料", "日用品"];
const RATE = [-16.0, -14.0, -7.0, -4.0, -2.6];
// 主要な品目の売価と、競合との差（%）
const PRICE = [["鶏むね肉", 34], ["豚こま切れ", 31], ["キャベツ", 29], ["幕の内弁当", 25], ["卵", 20], ["食パン", 18], ["牛乳", 17], ["バナナ", 10]];

d.cover({ kicker: "経営会議 報告資料", title: TITLE, sub: "2023〜2025年度の売上・客数・客単価の分析", date: "2026年5月", affil: "株式会社ABC　経営企画部" });

// ===== 1. 投資の提案 =====
// 伝えたいこと：新店をやめて既存の店に投資する／持ち帰る1つ：既存の店への13億円／支える情報：今の計画の24億円、利益と中期計画への効き目
d.setChapter(1);
{
  const s = d.base("既存の店への投資", "郊外の店の客数を戻すため、新店を2年止め、既存の店への13億円の投資を提案。中期計画には未達。", { answers: QS[0], so: { 次の行動: "新店を2年止め、既存の店への13億円の投資を提案", 目標との差: "中期計画には未達" }, ask: "今の計画の投資は？ → 左の箱の24億円／どれだけ足りない？ → 下の行の62.2億円", focus: "右の箱の「13億円」" });
  const G = 1.1, PW = (BW - G) / 2, Y = 2.3, H = 2.5, X2 = M + PW + G;
  d.rect(s, M, Y, PW, H, d.TINT);
  T(s, "今の計画：2年で新店2店", { x: M, y: Y + 0.5, w: PW, h: 0.45, fontSize: FS.block, color: C.soft, align: "center", valign: "middle", wrap: false });
  T(s, "24億円", { x: M, y: Y + 1.2, w: PW, h: 0.6, fontSize: FS.title, color: C.soft, align: "center", valign: "middle", wrap: false });
  d.arrowR(s, M + PW + 0.25, Y + H / 2 - 0.25, G - 0.5, 0.5);
  d.rect(s, X2, Y, PW, H, d.TINT_STRONG);
  T(s, "提案：2年で既存の店の施策と改装", { x: X2, y: Y + 0.5, w: PW, h: 0.45, fontSize: FS.block, bold: true, align: "center", valign: "middle", wrap: false });
  d.focusValue(s, "13億円", { x: X2, y: Y + 1.15, w: PW, h: 0.7, align: "center" });
  [["営業利益", "今の計画より4.9億円の増加（2027年度）"], ["売上", `中期計画に${GAP("案B")}億円の不足（2027年度）`]].forEach(([name, text], i) => {
    const y = 5.2 + i * 0.65;
    T(s, name, { x: M, y, w: 1.8, h: 0.5, fontSize: FS.block, color: C.soft, valign: "middle", wrap: false });
    T(s, text, { x: M + 1.8, y, w: BW - 1.8, h: 0.5, fontSize: FS.block, bold: true, valign: "middle", wrap: false });
  });
}

// ===== 2. 売上の推移 =====
// 伝えたいこと：計画から離れている／持ち帰る1つ：計画との差／支える情報：5年の実績と計画
d.setChapter(2);
{
  const s = d.base("売上と中期計画", "売上は480億円台で停滞し、中期計画との差は36.2億円。今の延長では未達で、打ち手の追加が必要。", { answers: QS[1], so: { 目標との差: "今の延長では未達で、打ち手の追加が必要" }, ask: "計画は？ → 図の破線（年+4%）", focus: "右端の「36.2億円」" });
  d.figHead(s, "全社の売上（億円）。破線は中期計画（年+4%）");
  const r = d.lineChart(s, {
    cats: SALES.years, min: 420, max: 526, top: 2.9, bottom: 6.05, labelW: 4.0, fmt: v => v.toFixed(1),
    series: [
      { name: "中期計画", values: SALES.plan, from: 2, labelAt: [3] },
      { name: "実績", values: SALES.actual, main: true, below: true },
    ],
  });
  const xe = r.xOf(4), ya = r.yOf(SALES.plan[4]), yb = r.yOf(SALES.actual[4]);
  d.segLine(s, xe, ya + 0.1, xe, yb - 0.1, { color: C.soft, width: 1 });
  T(s, [{ text: "計画との差　", options: { fontSize: FS.block } }, { text: "36.2億円", options: { fontSize: d.FOCUS_FS, bold: true, color: C.emph } }],
    { x: xe + 0.16, y: (ya + yb) / 2 - 0.32, w: 3.5, h: 0.64, valign: "middle", wrap: false });
}
// 伝えたいこと：客数の減少が大きい／持ち帰る1つ：−37.4／支える情報：客単価と新店の増加
{
  const s = d.base("売上の増減の要因", "最大の減収の要因は、既存の店の客数の減少による37.4億円。優先するのは客数の回復。", { answers: QS[1], so: { 結論: "優先するのは客数の回復" }, ask: "何が補った？ → 図の客単価と新店の棒", focus: "「既存の店の客数」の棒と−37.4" });
  d.figHead(s, "全社の売上の増減（2023年度 → 2025年度、億円）");
  d.bridge(s, {
    fmt: v => v.toFixed(1), digits: 1, min: 400, top: 3.0, base: 6.05,
    start: { label: "2023年度", value: BRIDGE.start },
    steps: [
      { label: "客数", value: BRIDGE.visits, problem: true, focusValue: true },
      { label: "客単価", value: BRIDGE.unit },
      { label: "港北店", value: BRIDGE.newA },
      { label: "新都心店", value: BRIDGE.newB },
    ],
    subtotals: [{ after: 1, label: "既存の店" }],
    end: { label: "2025年度" },
  });
}

// ===== 3. 客数と客単価：指標の分解。図だけのページ → 同じ図を敷いて値上げの影響 =====
// 伝えたいこと：減収の原因は客数／持ち帰る1つ：−7.8%／支える情報：客単価の中身
d.setChapter(3);
const TREE = () => ({
  root: { name: "既存の店の売上", value: "458億円", chg: "−4.6%", op: "×", children: [
    { name: "客数（万人）", value: "2,213", chg: "−7.8%", problem: true },
    { name: "客単価", value: "2,070円", chg: "+3.5%", op: "×", children: [
      { name: "買上点数", value: "9.5点", chg: "−5.0%" },
      { name: "1点単価", value: "218円", chg: "+8.9%" },
    ] },
  ] },
});
const kpi = d.series((s, x) => { d.figHead(s, "2025年度の値と、2023年度からの増減"); return d.kpiTree(s, { ...TREE(), y0: 2.6, colGap: 0.6, ...x }); });
kpi.page({ title: "客数と客単価", answers: QS[1], lead: "既存の店の減収の原因は、客数の7.8%減。客単価の上昇では不足。", so: { 示唆: "客単価の上昇では不足" }, ask: "客単価はなぜ上昇？ → 右の列の1点単価の増加", focus: "「客数」の箱の−7.8%" });
kpi.page({
  title: "値上げと買上点数", answers: QS[1], lead: "客単価は値上げで上昇した一方、買上点数は減少。値上げの継続より、点数の回復が必要。", so: { 示唆: "値上げの継続より、点数の回復が必要" }, ask: "どれだけ？ → 右の列の増減", focus: "右の列の「買上点数」と「1点単価」",
  spot: r => { const a = r.nodes.find(n => n.name === "買上点数"), b = r.nodes.find(n => n.name === "1点単価"); return { x: a.x, y: a.y, w: a.w, h: b.y + b.h - a.y }; },
  box: r => { const p = r.nodes.find(n => n.name === "既存の店の売上"), b = r.nodes.find(n => n.name === "1点単価"); return { x: p.x, y: b.y, w: p.w, h: b.h, tone: "plain", head: "値上げ頼みは限界", body: "点数の減少が続けば減収。" }; },
});

// ===== 4. 店と商品の内訳 =====
// 伝えたいこと：減少は郊外の店／持ち帰る1つ：−164万人／支える情報：他の立地は小幅
d.setChapter(4);
{
  const s = d.base("立地ごとの客数", "客数の減少187万人のうち、164万人が郊外の店。対策の対象は郊外の4店。", { answers: QS[2], so: { 結論: "対策の対象は郊外の4店" }, ask: "ほかの立地は？ → 図の住宅地と駅前の棒", focus: "郊外の店の棒と−164万人" });
  d.figHead(s, "既存の店の客数の増減（2023年度 → 2025年度、万人。計 −187万人）");
  d.hBars(s, { y0: 2.7, fmt: v => pm(v, 0) + "万人", rows: [
    { label: "郊外の4店", value: -164, focusValue: true }, { label: "住宅地の3店", value: -19 }, { label: "駅前の3店", value: -4 },
  ] });
}
// 伝えたいこと：生鮮の落ち込みが最も大きい／持ち帰る1つ：−16.0%／支える情報：ほかの区分
{
  const s = d.base("商品区分の売上", "郊外の店で減少が最も大きい商品区分は、生鮮の16.0%減。立て直しは生鮮と惣菜が先。", { answers: QS[2], so: { 結論: "立て直しは生鮮と惣菜が先" }, ask: "ほかの区分は？ → 図の4つの区分の棒", focus: "「生鮮」の棒と−16.0%" });
  d.figHead(s, "郊外の4店の、商品区分ごとの売上の増減率（2023→2025年度）");
  d.colBars(s, {
    cats: CATS, top: 2.85, bottom: 5.9, fmt: v => pm(v, 1) + "%", focus: [[0, 0]],
    series: [{ name: "郊外の4店", color: C.bar, values: RATE }],
  });
}

// ===== 5. 原因 =====
// 伝えたいこと：競合の近くの店だけ大きく減った／持ち帰る1つ：9%以上の減少／支える情報：距離と増減の関係
d.setChapter(5);
{
  const s = d.base("競合との距離", "競合のディスカウント店から3km以内の店は、客数が8.5%以上の減少。対策は競合に近い店を優先。", { answers: QS[2], so: { 結論: "対策は競合に近い店を優先" }, ask: "遠い店は？ → 図の3kmより右の点", focus: "左上の「−8.5〜−16.5%」" });
  d.figHead(s, "最も近い競合までの距離と、客数の増減率（2023年度 → 2025年度、既存の10店）");
  const r = d.scatter(s, {
    points: STORES.map(([name, km, rate]) => ({ name, x: km, y: rate, strong: km < 3, label: false })),
    xName: "競合までの距離", yName: "客数の増減率",
    xMin: 0, xMax: 7.5, yMin: -20, yMax: 5, ticks: 6, xFmt: v => `${v.toFixed(1)}km`, yFmt: v => (v ? pm(v, 0, "%") : "0%"),
    refX: { value: 3, label: "3km" }, area: { x: M + 0.95, y: 3.05, w: BW - 1.6, h: 3.0 },
  });
  T(s, [{ text: "3km以内の4店", options: { fontSize: FS.block, breakLine: true } }, { text: "−8.5〜−16.5%", options: { fontSize: d.FOCUS_FS, bold: true, color: C.emph } }],
    { x: r.px(0.12), y: r.py(3.5), w: 3.9, h: 1.0, valign: "top", wrap: false });
  T(s, "3kmより遠い6店　−6.1〜+1.9%", { x: r.px(4.0), y: r.py(-10), w: 4.0, h: 0.36, fontSize: FS.block, valign: "middle", wrap: false });
}
// 伝えたいこと：売価の差が大きい／持ち帰る1つ：+23%／支える情報：品目ごとの差
{
  const s = d.base("競合との売価の差", "主要な品目の売価は、競合より平均で23%の割高。客を戻すには、生鮮の値下げが必要。", { answers: QS[2], so: { 示唆: "客を戻すには、生鮮の値下げが必要" }, ask: "どの品目？ → 図の品目ごとの棒", focus: "一番上の「平均」の+23%" });
  d.figHead(s, "競合のディスカウント店の同じ品目と比べた売価の差（郊外の店の周り、2026年3月）");
  d.hBars(s, { y0: 2.62, fmt: v => "+" + v + "%", oneCut: "競合との売価の差", rows: [
    { label: "主要な品目の平均", value: 23, focusValue: true }, null, ...PRICE.map(([label, value]) => ({ label, value })),
  ] });
}
// 伝えたいこと：手を打てる原因は3つ／持ち帰る1つ：赤い3つの原因／支える情報：原因のつながり
{
  const s = d.base("客数減少の原因", "手を打てる根本の原因は、生鮮の売価、来店の促進、夕方の品切れ。", { answers: QS[2], so: { 結論: "手を打てる根本の原因は、生鮮の売価、来店の促進、夕方の品切れ" }, ask: "ほかの原因は？ → 図の灰色の項目", focus: "赤枠の根本の原因" });
  d.logicTree(s, {
    heads: ["問題", "直接の原因", "根本の原因"], y0: 2.65, colW: [2.5, 2.7, 6.2],
    root: { text: "既存の店の\n売上の減少", children: [
      { text: "客数の減少", children: [
        { text: "競合が3km以内に出店" },
        { text: "生鮮の売価が競合より割高", problem: true },
        { text: "来店の促進が紙のチラシだけ", problem: true },
      ] },
      { text: "買上点数の減少", children: [
        { text: "値上げの後の買い控え" },
        { text: "夕方の惣菜と生鮮の品切れ", problem: true },
      ] },
    ] },
  });
}

// ===== 6. 打つべき手 =====
// 伝えたいこと：すぐ始められて効く施策がある／持ち帰る1つ：+100万人／支える情報：他の施策の位置
d.setChapter(6);
{
  const s = d.base("施策の効果", "すぐ始める3施策の回復は年100万人で、郊外の減少164万人に64万人の不足。改装の設計も並行。", { answers: QS[3], so: { 目標との差: "郊外の減少164万人に64万人の不足", 次の行動: "改装の設計も並行" }, ask: "どの施策？ → 右上の3つの点", focus: "右上の3つの点と「+100万人」" });
  d.figHead(s, "施策ごとの、客数の回復と着手までの準備");
  const r = d.matrix2x2(s, {
    xAxis: { low: "準備に3か月超", high: "3か月以内" },
    yAxis: { low: "効果が小さい", high: "効果が大きい" },
    quads: ["設計から", "すぐ着手", "見送り", "各店の判断"], y: 2.7,
    points: [
      { name: "生鮮の値下げ", x: 0.66, y: 0.84, self: true },
      { name: "アプリの来店促進", x: 0.7, y: 0.72, self: true },
      { name: "惣菜の増産", x: 0.8, y: 0.6, self: true },
      { name: "店の改装", x: 0.3, y: 0.82 },
      { name: "自社の低価格商品", x: 0.1, y: 0.71 },
      { name: "ネットスーパー", x: 0.18, y: 0.32 },
      { name: "ポイント5倍の日", x: 0.76, y: 0.26 },
    ],
  });
  const q = r.quad(1);
  T(s, [{ text: "3つの計　", options: { fontSize: FS.block } }, { text: "+100万人", options: { fontSize: d.FOCUS_FS, bold: true, color: C.emph } }],
    { x: q.x + q.w - 4.2, y: 2.1, w: 4.2, h: 0.58, align: "right", valign: "middle", wrap: false });
  const q0 = r.quad(0);
  T(s, "郊外の減少164万人に、64万人の不足", { x: q0.x + 0.15, y: q0.y + q0.h - 0.5, w: q0.w - 0.3, h: 0.4, fontSize: FS.body, bold: true, valign: "middle", wrap: false });
}
// 伝えたいこと：案Bが投資最小で利益最大／持ち帰る1つ：+4.9／支える情報：売上と投資
{
  const s = d.base("投資の配分の案", "営業利益が最大で投資が最小の案は、案B。論点は、中期計画に届かない売上。", { answers: QS[3], so: { 結論: "営業利益が最大で投資が最小の案は、案B", 論点: "論点は、中期計画に届かない売上" }, answer: "中期計画との差", ask: "いつの値？ → 図の見出しの2027年度と2年間", focus: "案Bの営業利益の+4.9" });
  d.figHead(s, "売上と営業利益の差は2027年度、投資は2年間の計（億円）");
  d.metricBars(s, {
    y0: 2.65, items: ["現行（新店2店）", "案A（新店と施策）", "案B（施策と改装）", "案C（新店1店）"], focus: 2, key: [2, 1],
    metrics: [
      { label: "売上", values: Object.values(SALES27), fmt: v => v.toFixed(1) },
      { label: "営業利益の差", values: [0, 1.9, 4.9, 3.9], fmt: v => (v ? pm(v) : "±0.0") },
      { label: "投資", values: [24.0, 25.0, 13.0, 19.0], fmt: v => v.toFixed(1) },
    ],
  });
}

// 伝えたいこと：推す案Bでも中期計画に届かない／持ち帰る1つ：62.2億円／支える情報：ほかの案の不足
{
  const s = d.base("中期計画との差", `案Bの2027年度の売上は、中期計画に${GAP("案B")}億円の不足。計画の見直しを経営会議に提起。`, { answers: QS[3], so: { 目標との差: `中期計画に${GAP("案B")}億円の不足`, 次の行動: "計画の見直しを経営会議に提起" }, ask: "中期計画はいくら？ → 図の見出しの561.5億円／ほかの案なら？ → 図の3本の棒", focus: "案Bの不足の棒と値" });
  d.figHead(s, `中期計画（2027年度 ${PLAN27.toFixed(1)}億円。年+4%を延長）に足りない売上（億円）`);
  d.hBars(s, { y0: 2.8, fmt: v => v.toFixed(1) + "億円", rows: [
    { label: "案A（新店と施策）", value: Number(GAP("案A")) }, { label: "案B（施策と改装）", value: Number(GAP("案B")), focusValue: true },
    { label: "案C（新店1店）", value: Number(GAP("案C")) }, { label: "現行（新店2店）", value: Number(GAP("現行")) },
  ] });
}

// ===== 7. 計画と決裁 =====
// 伝えたいこと：始める時期と判断の時期／持ち帰る1つ：継続の判断／支える情報：準備と改装
d.setChapter(7);
{
  const s = d.base("実行の計画", "郊外の店で8月に施策を実行し、11月の経営会議で継続を判断。客数が前年割れなら施策を入替。", { answers: QS[4], so: { 次の行動: "11月の経営会議で継続を判断", 条件: "客数が前年割れなら施策を入替" }, ask: "いつ判断？ → 図の「継続の判断」の帯", focus: "施策の帯と「継続の判断」" });
  d.projectGantt(s, {
    from: "2026.06", to: "2027.03", labelW: 3.3, ownerW: 1.7, y0: 2.25,
    groups: [
      { name: "準備", tasks: [
        { name: "値下げする品目の選定", owner: "商品部", bar: ["2026.06.01", "2026.07.31"] },
        { name: "クーポン配信の設計", owner: "販促部", bar: ["2026.06.01", "2026.07.15"] },
      ] },
      { name: "郊外の店で実施", tasks: [
        { focus: true, name: "生鮮の値下げ", owner: "商品部", bar: ["2026.08.01", "2027.03.31"] },
        { focus: true, name: "アプリの来店促進", owner: "販促部", bar: ["2026.08.01", "2027.03.31"] },
        { focus: true, name: "夕方の惣菜の増産", owner: "店舗運営部", bar: ["2026.08.01", "2027.03.31"] },
      ] },
      { name: "改装と判断", tasks: [
        { name: "改装の設計と工事", owner: "店舗開発部", bar: ["2026.06.15", "2027.02.28"] },
        { focus: true, name: "継続の判断", owner: "経営企画部", bar: ["2026.11.01", "2026.11.30"] },
      ] },
    ],
  });
}
// 伝えたいこと：この場で決めてほしいのは投資の切り替え／持ち帰る1つ：13億円／支える情報：現行の計画の投資
{
  const s = d.base("投資の決裁", "新店を2年止め、投資13億円の案Bへの切り替えと、中期計画の見直しの決裁を依頼。", { answers: QS[0], so: { 次の行動: "投資13億円の案Bへの切り替えと、中期計画の見直しの決裁を依頼" }, ask: "何と比べる？ → 図の現行の計画の24億円／なぜ中期計画の見直し？ → 図の下の不足62.2億円", focus: "案Bの「13億円」" });
  d.figHead(s, "2年間の投資（億円）");
  d.hBars(s, { y0: 2.8, fmt: v => v + "億円", rows: [
    { label: "案B（施策と改装）", value: 13, focusValue: true }, { label: "現行の計画（新店2店）", value: 24 },
  ], bottom: 5.7 });
  T(s, `案Bでも、2027年度の売上は中期計画に${GAP("案B")}億円の不足`, { x: M, y: 5.95, w: BW, h: 0.45, fontSize: FS.block, align: "center", valign: "middle", wrap: false });
}

d.finalize(OUT);
