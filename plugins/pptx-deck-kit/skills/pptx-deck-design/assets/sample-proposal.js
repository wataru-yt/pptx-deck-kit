// sample-proposal.js : 企画書の見本（駅前のカフェの朝の新メニュー。朝の客数 → 入らない理由 → 新メニュー → 値段と収支 → 試験販売と承認。店も数値もすべて架空）
// 実行: NODE_PATH=<pptxgenjs と jszip の入った node_modules> node sample-proposal.js <出力先.pptx>
//
// 論旨：駅前の店は朝の通勤客を逃している。受け取りを3分にする作り置きの新メニューを、1店で試してから広げる。
// 読み手：承認する店舗事業の責任者（社内の人）。
//
// 色の組：orange。飲食の店の企画。問題（時間のかかる工程）は赤。
//
// 形の割り当て（1つの形は1つの意味にだけ使う）
//   colBars          … 区分ごとの分布（時間帯ごとの客数、朝食に払う額）
//   metricBars       … 単位の違う数値で、時間帯を比べる
//   hBars            … 順位（入らない理由）と、大小の比較（黒字の客数、承認）
//   processFlow      … 今の朝の注文から受け取りまで。図だけのページ → 同じ図を敷いて原因
//   自作の図（時間の帯） … 今の朝と新メニューの受け取りの時間を、同じ縮尺の帯で
//   自作の図（2列）  … 今の朝と新メニューの作り方の違い（同じ段を同じ位置に置く）
//   matrix2x2        … 駅前の朝食の選び先の位置
//   bridge           … 1か月の収支の組み立て
//   roadmap          … 試験販売の段階と、次へ進む条件
const path = require("path");
const pptxgen = require("pptxgenjs");
const { createDeck } = require("./deck-parts");

const OUT = path.resolve(process.argv[2] || path.join(__dirname, "sample-proposal.pptx"));
const pres = new pptxgen();
// 資料の目的（読み手が読後にできること）と、読み手の問い。各ページの base の answers に、そのページが答える問いを書く
const QS = [
  "なぜ朝の通勤客を狙うのか",
  "朝の受け取りを、どう早くするか",
  "何を、いくらで売るか",
  "採算は合うか",
  "どう試し、何で続けるかを決めるか",
  "何を承認すればよいか",
];
const d = createDeck(pres, {
  purpose: "店舗の責任者が、駅前店での朝食の試験販売と、初期費用の承認を決められる",
  questions: QS,
  audience: "insider",
  theme: "orange",
  title: "カフェの朝の新メニュー",
  footerText: "株式会社ABC　企画書",
  nav: [
    { name: "朝の客数", ch: 1 }, { name: "朝に入らない理由", ch: 2 }, { name: "新メニュー", ch: 3 },
    { name: "値段と収支", ch: 4 }, { name: "試験販売と承認", ch: 5 },
  ],
});
const { C, M, W, BW, FS, T, TINT, TINT_STRONG, rect, segLine } = d;

d.cover({ kicker: "企画書", title: "カフェの朝の新メニュー", sub: "通勤客に3分で渡す朝食の試験販売", date: "2026年11月", affil: "株式会社ABC　駅前店" });

// ===== 1. 朝の客数 =====
// 伝えたいこと：朝の客が少ない／持ち帰る1つ：42人／支える情報：昼の150人
d.setChapter(1);
{
  const s = d.base("時間帯ごとの客数", "8時台の客は42人で、12時台は150人。客数を伸ばす対象は、昼より空いている朝。", { answers: QS[0], so: { 結論: "客数を伸ばす対象は、昼より空いている朝" }, ask: "ほかの時間は？ → 図の時間帯ごとの棒", focus: "8時台の棒と42人" });
  d.figHead(s, "駅前店の時間帯ごとの客数（人、2026年10月の平日の平均）");
  d.colBars(s, {
    cats: ["7時台", "8時台", "9時台", "10時台", "11時台", "12時台", "13時台", "14時台"],
    series: [{ name: "客数", color: C.bar, values: [21, 42, 38, 55, 82, 150, 128, 72] }],
    focus: [[0, 1]], fmt: v => v + "人",
  });
}
// 伝えたいこと：人は通っているのに入らない／持ち帰る1つ：2.0%／支える情報：通行と来店の数
{
  const s = d.base("通行と入店の割合", "8時台は昼より多い2,100人が通る一方、入店は2.0%。狙うべきは入店の割合の改善。", { answers: QS[0], so: { 結論: "狙うべきは入店の割合の改善" }, ask: "昼は？ → 図の12時台の行の12.0%", focus: "8時台の入店の割合の2.0%" });
  d.metricBars(s, {
    y0: 2.7, labelW: 1.8, items: ["8時台", "12時台"], focus: 0, key: [0, 2],
    metrics: [
      { label: "店の前の通行", unit: "人", values: [2100, 1250], fmt: v => d.fmtNum(v) },
      { label: "来店", unit: "人", values: [42, 150] },
      { label: "入店の割合", unit: "%", values: [2.0, 12.0], fmt: v => v.toFixed(1) },
    ],
  });
}

// ===== 2. 朝に入らない理由 =====
// 伝えたいこと：時間が最大の理由／持ち帰る1つ：46%／支える情報：ほかの理由
d.setChapter(2);
{
  const s = d.base("朝に入らない理由", "通勤客が朝に入らない理由の最多は、受け取りの時間で46%。値下げより時間の短縮が先。", { answers: QS[0], so: { 示唆: "値下げより時間の短縮が先" }, ask: "誰の回答？ → 図の見出しの通勤客300人", focus: "一番上の「受け取りに時間がかかる」の46%" });
  d.figHead(s, "朝に店へ入らない一番の理由（駅の通勤客300人、2026年10月）");
  d.hBars(s, { y0: 2.7, fmt: v => v + "%", rows: [
    { label: "受け取りに時間がかかる", value: 46, focusValue: true }, { label: "値段が高い", value: 21 },
    { label: "食べたい物がない", value: 18 }, { label: "席が空いていない", value: 9 }, { label: "その他", value: 6 },
  ] });
}
// 伝えたいこと：時間がかかるのは調理／持ち帰る1つ：3.5分／支える情報：ほかの工程の時間
const FLOW = {
  timeLabel: "かかる時間", unit: "分", y0: 2.4,
  steps: [
    { name: "列に並ぶ", wait: 2 },
    { name: "注文", work: 0.5 },
    { name: "会計", work: 0.5 },
    { name: "調理", work: 1.5, wait: 2, time: "約3.5分", problem: true },
    { name: "受け取り", work: 0.5 },
  ],
  rows: [
    { label: "困りごと", h: 0.8, cells: ["列が通路まで", "品選びに迷う", "現金が多い", "!注文ごとに作る", "呼び出し待ち"] },
  ],
};
const flow = d.series((s, x) => d.processFlow(s, { ...FLOW, ...x }));
flow.page({ title: "受け取りまでの時間", answers: QS[1], lead: "受け取りまでで最長の調理は、約3.5分のうち2分が待ち。短縮の対象は待ち。", so: { 結論: "短縮の対象は待ち" }, ask: "ほかの工程は？ → 図のかかる時間の行", focus: "「調理」の列（赤枠）" });
flow.page({
  title: "受け取りまでの時間", answers: QS[1],
  lead: "朝も昼と同じく、全ての品を注文の後に調理。朝は、注文の前に作る手順への変更が必要。", so: { 次の行動: "朝は、注文の前に作る手順への変更が必要" }, ask: "昼と同じ手順とは？ → 箱の説明", focus: "「調理」の列（赤枠）",
  only: [3],
  box: r => { const c = r.col(3), w = 4.6, x = c.x - 0.5 - w, y = 3.7; return { x, y, w, h: 1.4, tone: "plain", head: "作り置きの品が無い", body: "全ての品を、注文の後に調理。", from: [x + w, y + 0.7], to: [c.x - 0.06, y + 0.7] }; },
});

// ===== 3. 新メニュー =====
// 伝えたいこと：受け取りが半分以下になる／持ち帰る1つ：3分／支える情報：今の約7分
d.setChapter(3);
// 2本の帯は同じ縮尺（1分の幅が同じ）。今の朝の内訳は、前のページの工程の時間（FLOW）から計算する
{
  const s = d.base("朝の受け取りの時間", "今は約7分の受け取りの時間を、作り置きの新メニューで3分に短縮。", { answers: QS[1], so: { 結論: "作り置きの新メニューで3分に短縮" }, ask: "7分の内訳は？ → 上の帯の区切り", focus: "新メニューの帯の「3分」" });
  const now = FLOW.steps.map(p => ({ name: p.name, min: (p.work || 0) + (p.wait || 0) }));
  const X0 = M + 2.1, IN = 8.4 / now.reduce((a, p) => a + p.min, 0), H = 1.35, Y1 = 2.75, Y2 = 4.75;
  const label = (y, name, o) => T(s, name, { x: M, y, w: X0 - M - 0.25, h: H, fontSize: FS.block, bold: true, align: "right", valign: "middle", ...o });
  label(Y1, "今の朝", { color: C.soft });
  let x = X0;
  rect(s, X0, Y1, 8.4, H, C.line);
  now.forEach((p, i) => {
    const w = p.min * IN, narrow = w < 1;
    if (i) segLine(s, x, Y1, x, Y1 + H, { color: C.white, width: 2 });
    T(s, narrow ? p.name.replace("受け取り", "受け\n取り") : `${p.name}\n${p.min}分`, { x, y: Y1, w, h: H, fontSize: FS.body, align: "center", valign: "middle", wrap: false });
    x += w;
  });
  T(s, "約7分", { x: x + 0.15, y: Y1, w: M + BW - x - 0.15, h: H, fontSize: FS.lead, bold: true, color: C.soft, valign: "middle", wrap: false });
  label(Y2, "朝の\n新メニュー", { color: C.ink });
  rect(s, X0, Y2, 3 * IN, H, C.emph);
  d.focusValue(s, "3分", { x: X0 + 3 * IN + 0.2, y: Y2, w: 2, h: H });
}
// 伝えたいこと：作る順番を変える／持ち帰る1つ：開店前の作り置き／支える情報：今と同じ段の違い
{
  const s = d.base("作る順番", "調理の待ちは、開店前に3種類を作り置きする順番で解消。", { answers: QS[1], so: { 結論: "調理の待ちは、開店前に3種類を作り置きする順番で解消" }, ask: "何の3種類？ → 右の1段目のたまご・ハム・あん", focus: "右の「開店前に作り置き」の箱" });
  const G = 0.5, PW = (W - 2 * M - G) / 2, PY = 2.15, PH = 4.4;
  const panel = (x, head, after) => {
    rect(s, x, PY, PW, PH, after ? TINT_STRONG : TINT);
    T(s, head, { x: x + 0.35, y: PY + 0.2, w: PW - 0.7, h: 0.4, fontSize: FS.block, bold: true, color: after ? C.emph : C.soft, valign: "middle", wrap: false });
  };
  const SH = 0.66, SG = 0.22, Y0 = PY + 0.8;
  const step = (x, w, i, name, o = {}) => {
    const y = Y0 + i * (SH + SG);
    if (o.empty) rect(s, x, y, w, SH, null, { color: C.gray, width: 1, dashType: "dash" });
    else rect(s, x, y, w, SH, C.white, o.on ? { color: C.emph, width: 2.25 } : o.bad ? { color: C.accent, width: 1.75 } : { color: C.line, width: 1 });
    T(s, name, { x: x + 0.1, y, w: w - 0.2, h: SH, fontSize: o.empty ? FS.body : FS.block, bold: !!(o.on || o.bad), color: o.bad ? C.accent : o.empty ? C.soft : C.ink, align: "center", valign: "middle", wrap: false });
    if (i < 3) d.PT(s, "d", x + w / 2 - 0.08, y + SH + SG / 2 - 0.06, 0.16, 0.12, C.gray);
  };
  const side = (x, after) => {
    const bx = x + 0.4, bw = PW - 0.8;
    if (after) step(bx, bw, 0, "開店前に作り置き：たまご・ハム・あん", { on: true });
    else step(bx, bw, 0, "作り置きなし", { empty: true });
    step(bx, bw, 1, after ? "3種類から選んで会計" : "品を選んで注文と会計");
    step(bx, bw, 2, after ? "袋に入れる" : "注文を受けてから調理（3.5分）", after ? {} : { bad: true });
    step(bx, bw, 3, "受け取る");
  };
  panel(M, "今の朝", false); side(M, false);
  d.arrowR(s, M + PW + 0.08, PY + PH / 2 - 0.17, G - 0.16, 0.34);
  panel(M + PW + G, "朝の新メニュー", true); side(M + PW + G, true);
}
// 伝えたいこと：早くて座れる朝食は空いている／持ち帰る1つ：右上の新メニュー／支える情報：他の選び先の位置
{
  const s = d.base("駅前の朝食", "早さはコンビニ、座席は喫茶店と競合。朝食の訴求点は、3分で受け取れて座れる両立。", { answers: QS[2], so: { 結論: "朝食の訴求点は、3分で受け取れて座れる両立" }, ask: "ほかの店は？ → 図の灰色の点", focus: "右上の新メニューの点と「3分」" });
  const r = d.matrix2x2(s, {
    xAxis: { low: "受け取りが遅い", high: "受け取りが早い" },
    yAxis: { low: "座れない", high: "座れる" },
    quads: ["座れるが遅い", "早くて座れる", "遅くて座れない", "早くて座れない"], y: 2.3,
    points: [
      { name: "朝の新メニュー", x: 0.78, y: 0.74, self: true },
      { name: "今の駅前店", x: 0.22, y: 0.82 },
      { name: "喫茶店", x: 0.12, y: 0.64 },
      { name: "弁当の店", x: 0.28, y: 0.26 },
      { name: "コンビニ", x: 0.72, y: 0.36 },
      { name: "立ち食いそば", x: 0.62, y: 0.22 },
    ],
  });
  T(s, [{ text: "受け取り　", options: { fontSize: FS.block } }, { text: "3分", options: { fontSize: d.FOCUS_FS, bold: true, color: C.emph } }],
    { x: r.px(0.78) - 2.9, y: r.py(0.74) + 0.2, w: 3.1, h: 0.62, align: "right", valign: "middle", wrap: false });
}

// ===== 4. 値段と収支 =====
// 伝えたいこと：480円はいちばん多い価格帯／持ち帰る1つ：38%／支える情報：他の価格帯
d.setChapter(4);
{
  const s = d.base("朝食の値段", "通勤客が朝に払う額で最も多いのは400円台の38%。値段は480円に設定。", { answers: QS[2], so: { 次の行動: "値段は480円に設定" }, ask: "誰の回答？ → 図の見出しの通勤客300人", focus: "「400円台」の棒と38%" });
  d.figHead(s, "朝食に払ってもよい額（駅の通勤客300人、2026年10月）");
  const r = d.colBars(s, {
    cats: ["300円未満", "300円台", "400円台", "500円台", "600円以上"],
    series: [{ name: "回答", color: C.bar, values: [14, 27, 38, 15, 6] }],
    focus: [[0, 2]], fmt: v => v + "%", top: 3.2,
  });
  T(s, "新メニュー　480円", { x: r.barX(0, 2) + r.bw + 0.12, y: r.barTop(0, 2) + 0.05, w: 2.8, h: 0.4, fontSize: FS.block, bold: true, color: C.emph, valign: "middle", wrap: false });
}
// 伝えたいこと：1日60人増えれば利益が出る／持ち帰る1つ：+27.8万円／支える情報：費用の内訳
const PL = () => ({
  fmt: v => v.toFixed(1) + "万円", stepFmt: v => d.fmtNum(v, { plus: true, digits: 1 }), min: 0,
  start: { label: "朝の売上の増加", value: 72.0 },
  steps: [
    { label: "材料費", value: -25.2 },
    { label: "人件費", value: -15.0 },
    { label: "包材と電気", value: -4.0 },
  ],
  end: { label: "営業利益の増加", focusValue: true },
});
{
  const s = d.base("1か月の収支", "朝の客が1日60人増えれば、営業利益は月27.8万円の増加。論点は、60人に届かない場合の採算。", { answers: QS[3], so: { 論点: "論点は、60人に届かない場合の採算" }, answer: "黒字になる客数", ask: "何を引く？ → 図の材料費・人件費・包材と電気", focus: "右端の「27.8万円」" });
  d.figHead(s, "1か月の収支（朝の客が1日60人増、1人480円、営業25日、万円）");
  d.bridge(s, PL());
}
// 伝えたいこと：想定より少なくても赤字にならない／持ち帰る1つ：25人／支える情報：判断の基準と試算の前提
{
  const s = d.base("黒字になる客数", "朝の客の増加が1日25人以上なら黒字。継続の基準は30人で、論点は初期費用の回収の期間。", { answers: QS[3], so: { 次の行動: "継続の基準は30人", 論点: "論点は初期費用の回収の期間" }, answer: "初期費用の回収", ask: "どう計算？ → 図の見出しの1人312円と月19万円", focus: "一番上の「25人」" });
  d.figHead(s, "朝の客の1日の増加。材料費を引いた1人312円で、月の費用19万円を回収する数が黒字の境目");
  d.hBars(s, { y0: 2.8, fmt: v => v + "人", rows: [
    { label: "黒字の境目", value: 25, focusValue: true }, { label: "継続を判断する基準", value: 30 }, { label: "収支の試算の前提", value: 60 },
  ] });
}

// 伝えたいこと：基準ぎりぎりでは初期費用の回収が長い／持ち帰る1つ：約41か月／支える情報：客数ごとの回収の期間
{
  // 回収の月数＝初期費用180万円 ÷ 月の営業利益（1日の客数×312円×25日−19万円）
  const months = n => 180 / (n * 0.0312 * 25 - 19);
  const s = d.base("初期費用の回収", "基準の30人では、初期費用180万円の回収に約41か月。展開の条件は、1年で回収できる45人以上。", { answers: QS[3], so: { 示唆: "初期費用180万円の回収に約41か月", 条件: "展開の条件は、1年で回収できる45人以上" }, ask: "45人なら何か月？ → 図の2本目の棒／どう計算？ → 図の見出し", focus: "一番上の「約41か月」" });
  d.figHead(s, "初期費用180万円を、月の営業利益（1人312円×25日−月19万円）で回収する期間");
  d.hBars(s, { y0: 2.8, fmt: v => "約" + (v < 10 ? v.toFixed(1) : Math.round(v)) + "か月", rows: [
    { label: "30人（継続の基準）", value: months(30), focusValue: true }, { label: "45人（展開の条件）", value: months(45) }, { label: "60人（試算の前提）", value: months(60) },
  ] });
}

// ===== 5. 試験販売と承認 =====
// 伝えたいこと：1店で試して条件で広げる／持ち帰る1つ：+45人／支える情報：段階と時期
d.setChapter(5);
{
  const s = d.base("試験販売の計画", "駅前店で2か月試し、朝の客が1日45人増えれば残りの3店へ展開。30人未満なら終了。", { answers: QS[4], so: { 次の行動: "朝の客が1日45人増えれば残りの3店へ展開", 条件: "30人未満なら終了" }, ask: "いつ判断？ → 図の2027年4月", focus: "試験販売の段階の「+45人」" });
  d.roadmap(s, {
    stages: [
      { name: "準備", when: "2027年1月" },
      { name: "駅前店で試験", when: "2027年2〜3月", strong: true, kpis: [["+45人", "展開の条件（1日）", { key: true }]] },
      { name: "継続の判断", when: "2027年4月", kpis: [["30〜44人", "継続"], ["30人未満", "終了"]] },
      { name: "3店へ展開", when: "2027年5月から" },
    ],
    bands: [{ from: 0, to: 2, label: "初期費用 180万円" }, { from: 3, to: 3, label: "追加の費用 540万円" }],
  });
}
// 伝えたいこと：1店なら小さい費用で試せる／持ち帰る1つ：180万円／支える情報：全店の場合の費用
{
  const s = d.base("初期費用の承認", "駅前店の試験販売にかかる初期費用180万円の承認を依頼。", { answers: QS[5], so: { 次の行動: "初期費用180万円の承認を依頼" }, ask: "何と比べる？ → 図の4店で始める場合の720万円", focus: "駅前店の「180万円」" });
  d.figHead(s, "初期費用（冷蔵ケースと会計の機器）");
  d.hBars(s, { y0: 2.8, fmt: v => v + "万円", rows: [
    { label: "駅前店で試験販売", value: 180, focusValue: true }, { label: "4店で一斉に開始", value: 720 },
  ] });
}

d.finalize(OUT);
