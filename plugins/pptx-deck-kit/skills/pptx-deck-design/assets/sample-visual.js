// sample-visual.js : リード文なし（lead: false）の資料の見本。絵で見せる5つの形（構成図・画面への注釈・数える絵・長さの比較・大きな数字。内容はすべて架空）
// 実行: NODE_PATH=<pptxgenjs と jszip の入った node_modules> node sample-visual.js <出力先.pptx>
//
// 論旨：街のパン屋が、予約の受付をAIに任せた。店の人は予約表を見るだけになり、50件のうち46件はAIだけで完了した。
//       電話の対応は1日90分から15分に減り、受け間違いも無くなった。
//
// 色の組：blue（強調 2F6BFF）。AIの話で、同梱のアイコンの色とそろうため。問題を示すページは無いので、赤は使わない。
//
// 形の割り当て（1つの形は1つの意味にだけ使う）
//   構成図       … 注文 → AI → 予約表を、矢印でつなぐ（P.1）。代表の1件だけを強調の色でつなぎ、書き込む行まで線を通す
//   画面への注釈 … 画面の見てほしい所を枠で囲み、線で要点とつなぐ（P.2）
//   数える絵     … 1人の絵を1件として、50件を並べる（P.3）
//   長さの比較   … 同じ物差しの上で、前と後の長さを比べる（P.4）
//   大きな数字   … 0件を大きく書き、その正体が分かる絵を隣に置く（P.5）
//
// 見本の約束（リードなしの資料）
// - base の lead は null。そのページで伝えることは point に書き、同じ言葉を keyPoint（20pt 以上）で図の空いた所か、指す対象のすぐ隣に置く
// - 図は本文の領域（y d.BODY 〜 d.BOTTOM）を使い切る。リードが無い分、上が広い
// - 強調の色は、1ページに1つの道筋か1か所だけ。ほかは灰
// - 実物の写真や画面があれば、描いた絵より実物を使う。この見本は架空の店なので、画面も基本の図形で描く
// - 線は水平・垂直と鉤線だけ。図の中の文字は 18pt 以上
const path = require("path");
const pptxgen = require("pptxgenjs");
const { createDeck } = require("./deck-parts");

const OUT = path.resolve(process.argv[2] || path.join(__dirname, "sample-visual.pptx"));
const pres = new pptxgen();
// 資料の目的（読み手が読後にできること）と、読み手の問い。各ページの base の answers に、そのページが答える問いを書く
const QS = [
  "AIに何を任せたか",
  "AIだけでどこまで受けられるか",
  "店の仕事はどう変わったか",
];
const d = createDeck(pres, {
  lead: false, // リード文なし。本文の上端が題のすぐ下に上がる
  purpose: "近所の店主が、自分の店の予約の受付をAIに任せるかを決められる",
  questions: QS,
  audience: "first-time",
  title: "AIに任せた予約の受付",
  theme: "blue",
  footerText: "AIに任せた予約の受付",
});
const { C, FS, M, W, BW, BODY, BOTTOM, TINT, TINT_STRONG, T, rect, hline } = d;
const NONE = { type: "none" };
const EMPH = { color: C.emph, width: 2.5 };
// 図の中の文字（1行・上下中央）
const word = (s, text, x, y, w, h, o = {}) => T(s, text, { x, y, w, h, fontSize: FS.body, valign: "middle", wrap: false, ...o });

// 伝えたいこと：店の人の仕事は、予約表を見ることだけになった／持ち帰る1つ：注文から予約表までの道筋／支える情報：ほかの注文の例
{
  const s = d.base("注文から予約表まで", null, { answers: QS[0], point: "店の人は、予約表を見るだけ", focus: "強調の枠の注文から、AIを通って、予約表の10時の行までの線" });
  const top = BODY + 0.55, cy = top + 1.47; // cy：代表の注文・AI・書き込む行の中心。線をまっすぐ通す
  const lw = 3.7, q = 1.15, qc = 5.95, sx = 7.6, sw = W - M - sx;
  const head = (t, x, w, align = "left") => word(s, t, x, BODY, w, 0.42, { fontSize: 20, bold: true, align });
  head("お客さんの注文", M, lw); head("予約表", sx, sw);
  // 左：頼んだ文。代表の1件だけ高くして、中心を AI の高さに合わせる
  const orders = [["「あんパンを5個、明日」", 0.75], ["「土曜の10時に、\n食パンを2つお願いします」", 1.2], ["「昼に、サンドイッチを3つ」", 0.75]];
  let y = cy - 0.6 - 0.12 - 0.75;
  orders.forEach(([t, h], i) => {
    const on = i === 1;
    rect(s, M, y, lw, h, on ? null : TINT, on ? EMPH : undefined);
    T(s, t, { x: M + 0.15, y, w: lw - 0.25, h, fontSize: FS.body, bold: on, color: on ? C.ink : C.soft, valign: "middle", lineSpacingMultiple: 1.15 });
    y += h + 0.12;
  });
  const leftEnd = y - 0.12;
  // 中央：AI
  s.addShape("roundRect", { x: qc - q / 2, y: cy - q / 2, w: q, h: q, rectRadius: 0.16, fill: { color: C.emph }, line: NONE });
  d.icon(s, "bot", qc, cy, 0.78, "w");
  word(s, "AI", qc - 0.6, cy + q / 2 + 0.05, 1.2, 0.36, { bold: true, align: "center" });
  // 右：予約表の画面（基本の図形で描く）。書き込む行を cy に合わせる
  const rh = 0.6, r0 = cy - rh * 1.5, rows = [["9:00", "クロワッサン", "4個"], ["10:00", "食パン", "2つ"], ["11:30", "バゲット", "1本"], ["13:00", "カレーパン", "6個"]];
  rect(s, sx, top, sw, r0 - top, C.line);
  word(s, "2月13日（土）", sx + 0.2, top, sw - 0.4, r0 - top, { bold: true });
  rows.forEach(([t, name, n], i) => {
    const ry = r0 + i * rh, on = i === 1, o = { bold: on, color: on ? C.ink : C.soft };
    if (on) rect(s, sx, ry, sw, rh, TINT_STRONG);
    else if (i !== 0) hline(s, sx, ry + rh, sw);
    word(s, t, sx + 0.2, ry, 0.95, rh, o); word(s, name, sx + 1.4, ry, 2.2, rh, o); word(s, n, sx + sw - 1.1, ry, 0.9, rh, { ...o, align: "right" });
  });
  rect(s, sx, top, sw, r0 + rows.length * rh - top, null, { color: C.gray, width: 1.25 });
  rect(s, sx, r0 + rh, sw, rh, null, EMPH);
  // 主役の道筋：入力 → 記入
  const arrow = (x1, x2, t) => { d.arrowSeg(s, x1, cy, x2, cy, EMPH); word(s, t, x1, cy - 0.45, x2 - x1, 0.36, { bold: true, align: "center" }); };
  arrow(M + lw, qc - q / 2, "入力"); arrow(qc + q / 2, sx, "記入");
  // 戻り：予約の確認を、お客さんへ（下を通る灰の破線）
  const by = leftEnd + 0.5;
  d.polyArrow(s, [[qc, cy + q / 2 + 0.45], [qc, by], [M + lw / 2, by], [M + lw / 2, leftEnd + 0.04]], { color: C.gray, width: 2, dashType: "dash" });
  word(s, "受けた内容を返信", M + lw / 2 + 0.15, by - 0.42, qc - M - lw / 2 - 0.3, 0.36, { color: C.soft, align: "center" });
  d.keyPoint(s, "店の人は、予約表を見るだけ", { x: M, y: by + 0.25, w: BW, h: BOTTOM - by - 0.25 }, { align: "center" });
}

// 伝えたいこと：決めつけずに確かめるので任せられる／持ち帰る1つ：聞き返しの1文／支える情報：前後のやり取り
{
  const s = d.base("あいまいな注文への返事", null, { answers: QS[1], point: "分からない時は、AIが聞き返す", focus: "枠で囲んだAIの返事（2斤で合っていますか？）" });
  const x = M, y = BODY + 0.05, w = 7.7, h = BOTTOM - y, pad = 0.35;
  s.addShape("roundRect", { x, y, w, h, rectRadius: 0.2, fill: NONE, line: { color: C.gray, width: 2 } });
  word(s, "注文のやり取り", x + pad, y + 0.15, w - 2 * pad, 0.45, { bold: true });
  hline(s, x, y + 0.72, w, { color: C.gray });
  // 吹き出し：お客さんは左、AI は右に寄せる。1つの高さと間は、残りの高さから決める
  const y0 = y + 0.95, gap = 0.25, bh = (h - 0.95 - 0.3 - 2 * gap) / 3;
  const bubble = (i, who, t, bw, on) => {
    const by = y0 + i * (bh + gap), ai = who === "bot", bx = ai ? x + w - pad - bw : x + pad + 0.85;
    d.icon(s, who, bx - 0.5, by + bh / 2, 0.6);
    rect(s, bx, by, bw, bh, on ? TINT_STRONG : TINT, on ? EMPH : undefined);
    T(s, t, { x: bx + 0.25, y: by, w: bw - 0.4, h: bh, fontSize: 20, bold: !!on, color: on ? C.ink : C.soft, valign: "middle", lineSpacingMultiple: 1.2 });
    return { cy: by + bh / 2, right: bx + bw };
  };
  bubble(0, "user", "いつもの食パンを、\n土曜にお願いします", 4.2);
  const b = bubble(1, "bot", "「いつもの」は、\n2斤で合っていますか？", 4.4, true);
  bubble(2, "user", "はい、2斤です", 3.0);
  // 引き出し線：枠からまっすぐ画面の外へ出し、同じ高さに要点を置く
  const kx = x + w + 0.75;
  d.segLine(s, b.right, b.cy, kx - 0.2, b.cy, EMPH);
  d.keyPoint(s, "分からない時は、\nAIが聞き返す", { x: kx, y: b.cy - 0.6, w: W - M - kx, h: 1.2 });
}

// 伝えたいこと：ほとんどをAIだけで受けられる／持ち帰る1つ：46件／支える情報：全体の50件と、残りの4件
{
  const s = d.base("AIが受けた予約", null, { answers: QS[1], point: "店の人が出たのは、残りの4件", focus: "色の付いた46人と、46件の数字" });
  d.figHead(s, "1週間の予約の50件。1人が1件");
  const cols = 10, n = 50, done = 46, x0 = M, y0 = BODY + 0.55, cw = 0.82, rh = (BOTTOM - y0) / (n / cols), pd = 0.36;
  for (let i = 0; i < n; i++) d.person(s, x0 + cw * (i % cols + 0.5), y0 + rh * Math.floor(i / cols), pd, i < done ? C.emph : C.bar);
  const x = x0 + cols * cw + 0.55, w = W - M - x;
  word(s, "AIだけで完了", x, y0, w, 0.42, { fontSize: 20, bold: true });
  d.focusValue(s, "46件", { x, y: y0 + 0.45, w, h: 1.2, fontSize: 66 });
  d.keyPoint(s, "店の人が出たのは、\n残りの4件", { x, y: y0 + rh * 4 - 0.4, w, h: 1.2 }, { fs: 24 }); // 最後の段（灰の4人）の高さに置く
}

// 伝えたいこと：電話の時間が焼く時間に変わった／持ち帰る1つ：15分（75分が空いた）／支える情報：前の月の90分
{
  const s = d.base("電話の対応の時間", null, { answers: QS[2], point: "空いた75分は、パンを焼く時間", focus: "任せた月の15分の帯" });
  d.figHead(s, "店の人が、電話の対応に使う時間（1日の平均）");
  const x0 = M + 2.3, x1 = W - M - 0.4, px = v => x0 + (x1 - x0) * v / 90, bh = 1.45, yA = BODY + 0.75, yB = yA + bh + 0.55, ax = yB + bh + 0.3;
  // 同じ物差し：0〜90分。値は下に1回だけ。線は帯の外だけに引く（文字を横切らせない）
  [0, 30, 60, 90].forEach(v => {
    [[yA - 0.15, yA], [yA + bh, yB], [yB + bh, ax]].forEach(([a, b]) => d.segLine(s, px(v), a, px(v), b, { color: C.gray, width: 0.75 }));
    word(s, `${v}分`, px(v) - 0.6, ax + 0.05, 1.2, 0.36, { color: C.soft, align: "center" });
  });
  const label = (t, y) => word(s, t, M, y + 0.1, 2.1, 0.42, { fontSize: 20, bold: true });
  label("前の月", yA); word(s, "90分", M, yA + 0.6, 2.1, 0.6, { fontSize: 28, bold: true, color: C.soft });
  label("任せた月", yB); d.focusValue(s, "15分", { x: M, y: yB + 0.6, w: 2.1, h: 0.6 });
  rect(s, px(0), yA, px(90) - px(0), bh, C.bar);
  d.icon(s, "pic-phone", px(7.5), yA + bh / 2, 0.75);
  rect(s, px(0), yB, px(15) - px(0), bh, C.emph);
  d.icon(s, "pic-phone", px(7.5), yB + bh / 2, 0.75, "w");
  rect(s, px(15), yB, px(90) - px(15), bh, null, { color: C.gray, width: 1.5, dashType: "dash" }); // 空いた時間
  d.keyPoint(s, "空いた75分は、パンを焼く時間", { x: px(15) + 0.2, y: yB, w: px(90) - px(15) - 0.4, h: bh }, { align: "center" });
}

// 伝えたいこと：受け間違いも無くなった／持ち帰る1つ：0件／支える情報：前の月に間違いがあった5日
{
  const s = d.base("予約の受け間違い", null, { answers: QS[2], point: "日付と個数は、AIが毎回読み返す", focus: "左の0件" });
  const lw = 4.6, y0 = BODY + 0.05;
  word(s, "任せた月の受け間違い", M, y0, lw, 0.42, { fontSize: 20, bold: true });
  d.focusValue(s, "0件", { x: M, y: y0 + 0.6, w: lw, h: 1.7, fontSize: 96 });
  d.keyPoint(s, "日付と個数は、\nAIが毎回読み返す", { x: M, y: BOTTOM - 1.35, w: lw, h: 1.2 });
  // 同じ暦を前と後で並べる。間違いがあった日だけ印を付ける
  const gx = M + lw + 0.3, g = 0.6, cw = (W - M - gx - g) / 2, cols = 7, rows = 5, sz = cw / cols, ch = (BOTTOM - y0 - 0.55) / rows;
  const month = (x, name, days, miss) => {
    word(s, name, x, y0, cw, 0.42, { fontSize: 20, bold: true, color: C.soft });
    for (let i = 0; i < days; i++) {
      const bx = x + sz * (i % cols), by = y0 + 0.55 + ch * Math.floor(i / cols), bad = miss.includes(i + 1);
      rect(s, bx + 0.03, by + 0.03, sz - 0.06, ch - 0.06, bad ? C.soft : C.line);
      if (bad) word(s, "×", bx, by, sz, ch, { fontSize: 24, bold: true, color: C.white, align: "center" });
    }
  };
  month(gx, "前の月　5件", 31, [3, 9, 16, 20, 28]);
  month(gx + cw + g, "任せた月", 28, []);
}

d.finalize(OUT);
