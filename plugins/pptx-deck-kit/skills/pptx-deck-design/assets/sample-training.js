// sample-training.js : 研修の見本（はじめてのアプリ開発。持ち物の確認アプリを例に、一言 → 作り始める大きさ → 仕組み → 作る順番 → 工程ごと → つまずき → 演習。会社も数値もすべて架空）
// 実行: NODE_PATH=<pptxgenjs と jszip の入った node_modules> node sample-training.js <出力先.pptx>
//
// 論旨：アプリを作ったことがない人が、小さく作って人に試してもらうところまで、1人で進められるようにする。
// 読み手：アプリ開発が初めての受講者（初めて聞く人）。専門の言葉は使わない。
//
// 色の組：blue。ものづくりの入門の研修。同梱の絵の色にそろえる。問題（困りごと、まずいやり方）は赤。
//
// 形の割り当て（1つの形は1つの意味にだけ使う）
//   concept          … 研修で持ち帰る一言
//   自作の図（2列）  … 作り始め方・頼み方の、まずい形とよい形（同じ段を同じ位置に置く）
//   archDiagram      … アプリの3つの部品と、操作が流れる道筋
//   roadmap          … 作る順番
//   自作の図（文の部品） … 困りごとを短い文にする（1文を続けて大きく、部品は語の下の線と名前で）
//   自作の図（画面）  … 紙に描く画面
//   cycleDiagram     … 試して直す繰り返し
//   hBars            … つまずきの多い順
//   自作の図（番号の行） … 演習の手順
const path = require("path");
const pptxgen = require("pptxgenjs");
const { createDeck } = require("./deck-parts");

const OUT = path.resolve(process.argv[2] || path.join(__dirname, "sample-training.pptx"));
const pres = new pptxgen();
// 資料の目的（読み手が読後にできること）と、読み手の問い。各ページの base の answers に、そのページが答える問いを書く
const QS = [
  "最初は、どれくらいの大きさで作るか",
  "アプリは、どう動くか",
  "何から順に進めるか",
  "どこでつまずきやすいか",
  "演習で何をするか",
];
const d = createDeck(pres, {
  purpose: "アプリ開発が初めての受講者が、持ち物の確認アプリを小さく作り、人に試してもらうところまで1人で進められる",
  questions: QS,
  audience: "first-time",
  theme: "blue",
  title: "はじめてのアプリ開発",
  footerText: "株式会社ABC　入門研修",
  nav: [
    { name: "ねらい", ch: 1 }, { name: "アプリの仕組み", ch: 2 }, { name: "作る順番", ch: 3 },
    { name: "工程ごとの進め方", ch: 4 }, { name: "よくあるつまずき", ch: 5 }, { name: "演習", ch: 6 },
  ],
});
const { M, W, C, T, FS, TINT, TINT_STRONG, rect, segLine, BW } = d;

d.cover({ kicker: "入門研修", title: "はじめてのアプリ開発", sub: "持ち物の確認アプリを、小さく作って試す", date: "2026年11月" });
d.agendaPage();

// ===== 1. ねらい：一言で言う → 作り始める大きさ =====
// 伝えたいこと：最初は小さく／持ち帰る1つ：「1つだけ」／支える情報：なし（次のページで違いを見せる）
d.setChapter(1);
d.concept(d.base("最初に作るアプリ", "初めて作るアプリは、困りごとを解く機能を1つだけに絞った小さな形が基本。", { answers: QS[0], so: { 結論: "困りごとを解く機能を1つだけに絞った小さな形が基本" }, ask: "どこまで絞る？ → 中央の一言の「1つだけ」", focus: "中央の「1つだけ」" }), {
  statement: "最初の機能は、1つだけ。",
  key: "1つだけ",
});
// 同じ段を左右の同じ位置に置く2列の図。bad＝まずい段（赤枠）、on＝見る所（強調の色の枠）、empty＝段が無い（破線）
const compare = (s, heads, left, right) => {
  const G = 0.5, PW = (W - 2 * M - G) / 2, PY = 2.15, PH = 4.4, n = left.length;
  const SG = 0.24, SH = Math.min(0.9, (PH - 0.95 - SG * (n - 1)) / n), Y0 = PY + 0.8;
  [[M, heads[0], left, false], [M + PW + G, heads[1], right, true]].forEach(([x, head, steps, after]) => {
    rect(s, x, PY, PW, PH, after ? TINT_STRONG : TINT);
    T(s, head, { x: x + 0.35, y: PY + 0.2, w: PW - 0.7, h: 0.4, fontSize: FS.block, bold: true, color: after ? C.emph : C.soft, valign: "middle", wrap: false });
    steps.forEach((o, i) => {
      const bx = x + 0.4, bw = PW - 0.8, y = Y0 + i * (SH + SG);
      if (o.empty) rect(s, bx, y, bw, SH, null, { color: C.gray, width: 1, dashType: "dash" });
      else rect(s, bx, y, bw, SH, C.white, o.on ? { color: C.emph, width: 2.25 } : o.bad ? { color: C.accent, width: 1.75 } : { color: C.line, width: 1 });
      T(s, o.text, { x: bx + 0.1, y, w: bw - 0.2, h: SH, fontSize: o.empty ? FS.body : FS.block, bold: !!(o.on || o.bad), color: o.bad ? C.accent : o.empty ? C.soft : C.ink, align: "center", valign: "middle" });
      if (i < n - 1) d.PT(s, "d", bx + bw / 2 - 0.08, y + SH + SG / 2 - 0.06, 0.16, 0.12, C.gray);
    });
  });
  d.arrowR(s, M + PW + 0.08, PY + PH / 2 - 0.17, G - 0.16, 0.34);
};
// 伝えたいこと：小さく作ると早く直せる／持ち帰る1つ：初週に人が試す／支える情報：左右で同じ段
{
  const s = d.base("機能の数", "作る機能の数を絞れば、初週に人が試し、感想で改善が可能。", { answers: QS[0], so: { 示唆: "初週に人が試し、感想で改善が可能" }, ask: "大きく作ると？ → 左の列の3か月と赤枠", focus: "右の「初週に人が試す」の箱" });
  compare(s, ["全部入りで作り始める", "機能1つで作り始める"],
    [{ text: "機能を10個考える" }, { text: "3か月作り続ける" }, { text: "試す機会が無い", empty: true }, { text: "使われない機能が残る", bad: true }],
    [{ text: "機能を1つ選ぶ" }, { text: "数日で作る" }, { text: "初週に人が試す", on: true }, { text: "感想を聞いて直す" }]);
}

// ===== 2. アプリの仕組み：3つの部品と、操作の流れ =====
// 伝えたいこと：画面・サーバー・データの3つ／持ち帰る1つ：サーバー／支える情報：操作と結果の流れ
d.setChapter(2);
{
  const s = d.base("アプリの仕組み", "アプリは、画面の操作をサーバーが処理し、データベースに保存。動かない時は、この順に原因を確認。", { answers: QS[1], so: { 次の行動: "動かない時は、この順に原因を確認" }, ask: "結果はどう戻る？ → 図の下の「表示」の線", focus: "「サーバー」の札" });
  d.archDiagram(s, {
    cols: 4, rows: 3, iconSize: 0.6,
    groups: [
      { id: "near", name: "手元", icon: "smartphone", c: [0, 1], r: [0, 2], style: "fill" },
      { id: "far", name: "インターネットの先", icon: "cloud", c: [2, 3], r: [0, 2], style: "fill" },
    ],
    nodes: [
      { id: "me", c: 0, r: 0.9, icon: "user", name: "使う人" },
      { id: "view", c: 1, r: 0.9, icon: "smartphone", name: "画面" },
      { id: "server", c: 2, r: 0.9, icon: "server", name: "サーバー", strong: true },
      { id: "db", c: 3, r: 0.9, icon: "database", name: "データベース" },
    ],
    edges: [
      { from: "me", to: "view", label: "操作" },
      { from: "view", to: "server", label: "依頼" },
      { from: "server", to: "db", label: "保存" },
      { from: "server", to: "view", via: [[2, 2.1], [1, 2.1]], label: "表示", labelPos: "a" },
    ],
  });
}

// ===== 3. 作る順番 =====
// 伝えたいこと：描いてから作り、人に試してもらう／持ち帰る1つ：3枚と3人／支える情報：工程の名前
d.setChapter(3);
{
  const s = d.base("作る順番", "パソコンを開く前に画面を3枚描く順番。公開の前には、3人の試用が必須。", { answers: QS[2], so: { 条件: "公開の前には、3人の試用が必須" }, ask: "最初は何？ → 図の1番目の「困りごとを決める」", focus: "「画面を描く」の段階の「3枚」" });
  d.roadmap(s, {
    stages: [
      { name: "困りごとを決める", when: "1日目", icon: "search" },
      { name: "画面を描く", when: "2日目", icon: "file", strong: true, kpis: [["3枚", "紙に描く画面", { key: true }]] },
      { name: "AIと作る", when: "3〜4日目", icon: "bot" },
      { name: "人が試す", when: "5日目", icon: "users", kpis: [["3人", "試してもらう人", { key: true }]] },
      { name: "公開する", when: "6日目", icon: "pic-launch" },
    ],
    bands: [{ from: 0, to: 1, label: "紙とペン" }, { from: 2, to: 4, label: "パソコンとAI" }],
  });
}

// ===== 4. 工程ごとの進め方：困りごと → 画面 → 頼み方 → 試して直す =====
d.setChapter(4);
// 伝えたいこと：困りごとは短い1文／持ち帰る1つ：持ち物を忘れる／支える情報：誰が・いつ
{
  const s = d.base("解く困りごと", "作る前に、解く困りごとを「誰がいつ何に困る」の短い文で決定。", { answers: QS[2], so: { 次の行動: "解く困りごとを「誰がいつ何に困る」の短い文で決定" }, ask: "何を作る？ → 図の下の解く機能", focus: "上の段の「誰がいつ何に困る」の1文" });
  // 困りごとは1つの文として、続けて大きく書く。3つの部品は箱に分けず（カードの横並びにしない）、語の下の線と名前で示す
  // 強調の色・赤は使わない（3つの部品は同格。どれか1つを名指しする理由が無い。決まり31）
  const parts = [["誰が", "小学生の親が"], ["いつ", "朝の出がけに"], ["何に困る", "持ち物を忘れる"]], FSZ = 36, GAPW = 0.35;
  const ws = parts.map(([, t]) => d.textW(t, FSZ) + 0.1), total = ws.reduce((a, b) => a + b, 0) + GAPW * (parts.length - 1);
  let x = (W - total) / 2; const y = 2.35;
  parts.forEach(([head, text], i) => {
    T(s, text, { x, y, w: ws[i], h: 0.8, fontSize: FSZ, bold: true, color: C.ink, align: "center", valign: "middle", wrap: false });
    d.segLine(s, x + 0.05, y + 0.86, x + ws[i] - 0.05, y + 0.86, { color: C.gray, width: 2 });
    T(s, head, { x, y: y + 0.96, w: ws[i], h: 0.4, fontSize: FS.body, color: C.soft, align: "center", valign: "middle", wrap: false });
    x += ws[i] + GAPW;
  });
  d.PT(s, "d", W / 2 - 0.2, 4.4, 0.4, 0.28, C.gray);
  T(s, "解く機能", { x: M, y: 4.9, w: BW, h: 0.4, fontSize: FS.body, color: C.soft, align: "center", valign: "middle", wrap: false });
  T(s, "出かける前に、持ち物を確認する", { x: M, y: 5.4, w: BW, h: 1.0, fontSize: 28, bold: true, color: C.ink, align: "center", valign: "middle", wrap: false });
}
// 伝えたいこと：画面は少なく描く／持ち帰る1つ：3枚／支える情報：各画面の中身
{
  const s = d.base("紙に描く画面", "最初に描くのは、一覧と追加と確認の3枚。これ以外の画面は後回し。", { answers: QS[2], so: { 結論: "これ以外の画面は後回し" }, ask: "何を描く？ → 図の各画面の並ぶ物", focus: "右の「3枚」" });
  const PW = 2.65, PH = 4.3, y = 2.2, G = 0.55;
  const phone = (i, name, rows, button) => {
    const x = M + i * (PW + G);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: PW, h: PH, rectRadius: 0.22, fill: { color: C.white }, line: { color: C.ink, width: 1.75 } });
    rect(s, x + 0.14, y + 0.22, PW - 0.28, 0.62, TINT_STRONG);
    T(s, name, { x: x + 0.14, y: y + 0.22, w: PW - 0.28, h: 0.62, fontSize: FS.block, bold: true, align: "center", valign: "middle", wrap: false });
    rows.forEach((t, k) => {
      const ry = y + 1.04 + k * 0.62;
      segLine(s, x + 0.2, ry + 0.58, x + PW - 0.2, ry + 0.58, { color: C.line, width: 0.75 });
      T(s, t, { x: x + 0.22, y: ry, w: PW - 0.4, h: 0.56, fontSize: FS.body, valign: "middle", wrap: false });
    });
    rect(s, x + 0.35, y + PH - 0.92, PW - 0.7, 0.6, C.emph);
    T(s, button, { x: x + 0.35, y: y + PH - 0.92, w: PW - 0.7, h: 0.6, fontSize: FS.body, bold: true, color: C.white, align: "center", valign: "middle", wrap: false });
    if (i < 2) d.arrowR(s, x + PW + 0.1, y + PH / 2 - 0.15, G - 0.2, 0.3);
  };
  phone(0, "持ち物の一覧", ["□ 水筒", "□ 体操服", "□ 連絡帳"], "追加する");
  phone(1, "持ち物の追加", ["名前を入力", "曜日を選ぶ"], "保存する");
  phone(2, "出発前の確認", ["■ 水筒", "■ 体操服", "□ 連絡帳"], "確認した");
  const rx = M + 3 * PW + 2 * G + 0.25;
  T(s, "紙とペンで", { x: rx, y: 3.35, w: W - M - rx, h: 0.4, fontSize: FS.block, bold: true, align: "center", valign: "middle", wrap: false });
  T(s, "3枚", { x: rx, y: 3.8, w: W - M - rx, h: 1.0, fontSize: 60, bold: true, color: C.emph, align: "center", valign: "middle", wrap: false });
}
// 伝えたいこと：画面ごとに具体的に頼む／持ち帰る1つ：右の頼み方／支える情報：結果の違い
{
  const s = d.base("AIへの頼み方", "AIには、画面ごとに並べる物と動きを伝える頼み方が基本。", { answers: QS[2], so: { 結論: "画面ごとに並べる物と動きを伝える頼み方が基本" }, ask: "どう書く？ → 右の列の頼む文の例", focus: "右の頼む文の箱" });
  compare(s, ["まとめて頼む", "画面ごとに頼む"],
    [{ text: "「忘れ物をなくすアプリを作って」" }, { text: "並べる物と動きの指定なし", empty: true }, { text: "思った画面と違う物ができる", bad: true }],
    [{ text: "「持ち物の一覧の画面を作って」" }, { text: "「名前と印の欄を並べ、押すと灰色に」", on: true }, { text: "描いたとおりの画面ができる" }]);
}
// 伝えたいこと：作って終わりにしない／持ち帰る1つ：触ってもらう／支える情報：前後の工程
{
  const s = d.base("完成までの繰り返し", "使う人に触ってもらい、困った所を直す繰り返しで完成。", { answers: QS[2], so: { 結論: "困った所を直す繰り返しで完成" }, ask: "何回回す？ → 図の中央の3回", focus: "「触ってもらう」の区画" });
  d.cycleDiagram(s, {
    steps: [
      { name: "作る", body: "画面を1枚" },
      { name: "触ってもらう", body: "説明せずに見る", strong: true },
      { name: "困った所を聞く", body: "迷った所を記録" },
      { name: "直す", body: "1回に1か所" },
    ],
    center: { label: "公開の前に", value: "3回" },
  });
}

// ===== 5. よくあるつまずき =====
// 伝えたいこと：詰め込みが最大のつまずき／持ち帰る1つ：45%／支える情報：ほかのつまずき
d.setChapter(5);
{
  const s = d.base("つまずいた所", "過去の受講者のつまずきの最多は、機能の詰め込みで45%。演習で作る機能は、最小限に限定。", { answers: QS[3], so: { 次の行動: "演習で作る機能は、最小限に限定" }, ask: "誰の回答？ → 図の見出しの受講者60人", focus: "一番上の「機能の詰め込み」の45%" });
  d.figHead(s, "一番つまずいた所（過去の受講者60人、2026年度）");
  d.hBars(s, { y0: 2.7, fmt: v => v + "%", rows: [
    { label: "機能の詰め込み", value: 45, focusValue: true }, { label: "画面を描かずに作る", value: 25 },
    { label: "分からないまま抱える", value: 18 }, { label: "その他", value: 12 },
  ] });
}

// ===== 6. 演習：作って見せる =====
// 伝えたいこと：最後は人前で動かす／持ち帰る1つ：6番目の発表／支える情報：そこまでの手順
d.setChapter(6);
{
  const s = d.base("演習の手順", "発表の前に、隣の人の試用と直しを1回通す手順が必須。", { answers: QS[4], so: { 条件: "隣の人の試用と直しを1回通す手順が必須" }, ask: "最初は何？ → 手順1の困りごとの文", focus: "4と5の「試用と直し」の2行（飛ばしやすい所）" });
  const rows = [
    "身近な困りごとを、短い文にする",
    "画面を紙に3枚描く",
    "一覧の画面を、AIに頼んで作る",
    "隣の人に触ってもらい、迷った所を聞く",
    "迷った所を1つ直す",
    "全員の前で動かして、発表する",
  ];
  const y0 = 2.25, rh = 0.72;
  rows.forEach((t, i) => {
    // 強調するのは、リードが名指しした「隣の人の試用と直し」（手順4・5）の1か所だけ。2行を1つの枠で囲み、右に理由を短く書く（決まり31）
    const y = y0 + i * rh, on = i === 3 || i === 4;
    if (i === 3) {
      rect(s, M, y + 0.05, BW, rh * 2 - 0.1, TINT_STRONG, { color: C.emph, width: 2 });
      T(s, "飛ばしやすい所", { x: M + BW - 2.6, y: y + 0.05, w: 2.45, h: rh * 2 - 0.1, fontSize: FS.body, bold: true, color: C.emph, align: "right", valign: "middle", wrap: false });
    }
    if (!on && i !== 2) segLine(s, M, y + rh, M + BW, y + rh, { color: C.line, width: 0.75 });
    s.addShape(pres.shapes.OVAL, { x: M + 0.21, y: y + rh / 2 - 0.24, w: 0.48, h: 0.48, fill: { color: on ? C.emph : C.soft }, line: { type: "none" } });
    T(s, String(i + 1), { x: M + 0.21, y: y + rh / 2 - 0.24, w: 0.48, h: 0.48, fontSize: 18, bold: true, color: C.white, align: "center", valign: "middle", wrap: false });
    T(s, t, { x: M + 0.95, y, w: BW - 3.8, h: rh, fontSize: FS.block, bold: on, valign: "middle", wrap: false });
  });
}

d.finalize(OUT);
