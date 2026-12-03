// catalog_rest.js : 同梱の見本（sample-*.js）に出てこない部品を描く。部品の一覧を作るためのもの（内容は架空。点検の警告は見ない）
// 使い方: ASSETS=<assets のフォルダ> node catalog_rest.js <出力.pptx>（build_samples.py が呼ぶ）
const path = require("path");
const assets = process.env.ASSETS || path.join(__dirname, "..", "plugins", "pptx-deck-kit", "skills", "pptx-deck-design", "assets");
const pptxgen = require("pptxgenjs");
const { createDeck } = require(path.join(assets, "deck-parts"));
const pres = new pptxgen();
const d = createDeck(pres, { audience: "insider", title: "部品の確認", footerText: "部品の確認", theme: process.env.THEME || "blue", themeFiles: false, nav: [{ name: "骨格", ch: 1 }, { name: "文章", ch: 2 }, { name: "図", ch: 3 }] });
const page = (t, lead = "部品の見え方を確かめるページ。") => d.base(t, lead, { focus: false });

d.chapter("01", "章扉の例");
d.divider("区切りページの例");
d.agenda([{ no: "1", head: "本編", items: [{ no: "1", title: "骨格の部品", key: "a" }, { no: "2", title: "文章の部品", key: "b" }] }, { no: "2", head: "付録", items: [{ no: "A", title: "図の部品", key: "c" }] }]);

let s = page("箇条書きと小部品");
d.mark("a");
d.bullets(s, [{ head: "小見出し", items: ["1つ目の項目の文", "2つ目の項目の文"] }, "見出しの無い項目"], { w: 6 });
d.arrowR(s, 7, 2.5); d.numDot(s, 1, 8, 2.5); d.redDot(s, 2, 9, 2.65); d.person(s, 10, 2.4); d.harvey(s, 11, 2.65, 3, 0.4); d.PT(s, "r", 11.6, 2.58, 0.18, 0.24);
d.arrowSeg(s, 7, 4.3, 9, 4.3); d.polyArrow(s, [[9.4, 4.3], [10.4, 4.3], [10.4, 4.9]]);
d.source(s, "出典：社内の調査（2026年）");

s = page("要点と根拠", "要点は3つ、それぞれに根拠を1文。");
d.mark("b");
d.points(s, [{ head: "待ちが長いのは確認の工程", body: "4工程のうち確認だけが約5日。" }, { head: "原因は週2回のまとめ処理", body: "届いた申請が次の処理日まで止まる。" }, { head: "当日の確認に切り替える", body: "担当を1人増やせば回る。" }]);

s = page("要約", "試行で確認の待ちが約1日に短縮。全社展開の費用480万円の承認を依頼。");
d.summary(s, { decision: { label: "決めていただくこと", text: "全社展開の費用", value: "480万円", ask: "の承認" }, reasons: [{ head: "試行で確認の待ちが短縮", value: "約1日" }, { head: "全社展開で使う部署が増加", value: "12部署" }, { head: "窓口の担当は1人の増員で対応", value: "1人" }] });

s = page("主体と矢印");
d.bizModel(s, { cols: 3, rows: 2, nodes: [{ id: "a", col: 0, row: 0, name: "利用者", icon: "pic-people" }, { id: "b", col: 1, row: 0, name: "当社", strong: true }, { id: "c", col: 2, row: 0, name: "取引先" }, { id: "d", col: 1, row: 1, name: "決済会社" }], flows: [{ from: "a", to: "b", label: "利用料", kind: "money", strong: true }, { from: "b", to: "c", label: "発注", kind: "goods" }, { from: "d", to: "b", label: "入金の情報", kind: "info" }] });

// 下に敷く図（重ねる部品の見本は、本文の幅いっぱいのグラフの上で見せる）
const YEARS = ["2023年度", "2024年度", "2025年度", "2026年度"];
const under = (s2, o = {}) => d.colBars(s2, { cats: YEARS, series: [{ name: "売上", color: d.C.bar, values: [86, 97, 108, 120] }], focus: [[0, 3]], fmt: v => String(v), ...o });

s = page("根拠のページ番号", "売上は4年で86億円から120億円へ増加。");
d.mark("c2");
under(s, { y0: 2.95 });
d.ref(s, "b", { x: 0.6, y: 2.45, w: 1.7, prefix: "根拠 " });

s = page("付箋のボード");
d.mark("c");
d.stickyBoard(s, { y0: 2.3, bands: [{ key: "k", name: "課題", color: "FFE89A", rows: 2 }, { key: "i", name: "案", color: "BFE3FF", rows: 2 }], items: ["待ちが長い", "差し戻し", "手で転記", "書式が違う", "照合が手作業", "承認が遅い"].map((t, i) => ({ band: i < 4 ? "k" : "i", group: i % 2 ? "申請" : "確認", text: t, pick: i === 0 ? 1 : undefined })) });

s = page("日程と吹き出し");
const tl = d.timeline("2026.04", "2026.09", { x0: 3, x1: 12.6 });
d.drawGantt(s, tl, { rows: [{ label: "準備", color: d.CAT[0], bars: [["2026.04", "2026.05", "調査"]] }, { label: "試行", color: d.CAT[1], bars: [["2026.06", "2026.07", "2部署"]] }, { label: "展開", color: d.CAT[2], bars: [["2026.08", "2026.09", "全社"]] }], milestones: [{ at: "2026.08", edge: "start", label: "承認", side: "l" }], compact: true });
d.callout(s, { x: 7.6, y: 5.4, w: 4.4, h: 1.0, no: 1, head: "承認は8月の初め", body: "試行の結果で決める。", to: [8.1, 4.8] });

s = page("重ねる箱", "売上は4年で86億円から120億円へ増加。");
d.echo(s, s2 => under(s2));
d.messageBox(s, { x: 1.4, y: 2.25, w: 5, head: "前面の箱の見出し", body: "箱の本文の文。", to: [7.4, 4.4] });

s = page("薄く敷く重ね", "売上は4年で86億円から120億円へ増加。");
under(s);
d.overlay(s);
d.messageBox(s, { x: 4.1, y: 3.6, w: 5.2, head: "薄くした上に置く箱", body: "下の図を白で薄くしてから重ねる。" });

s = page("前面の札", "2023年度から伸びたのは、直販の売上。");
const g = d.colBars(s, { cats: ["2023年度", "2024年度", "2025年度", "2026年度"], series: [{ name: "売上", color: d.C.bar, values: [86, 97, 108, 120] }], focus: [[0, 3]], fmt: v => String(v), x0: d.M, x1: 6.4 });
d.overlay(s);
d.frontCard(s, { x: 7.4, y: 2.7, w: 5.0, h: 3.4, title: "2026年度の内訳", from: { x: 5.0, y: 3.0, w: 1.2, h: 3.0, name: "2026年度の棒" }, draw: (s2, r) => d.colBars(s2, { ...r.cols, cats: ["直販", "代理店"], series: [{ name: "売上", color: d.C.bar, values: [74, 46] }], focus: [[0, 0]], fmt: v => String(v) }) });

s = page("PowerPoint のグラフの棒", "売上は8年で52億円から120億円へ増加。");
d.barChart(s, [{ name: "売上", values: [52, 58, 63, 71, 86, 97, 108, 120], color: d.C.bar }], { x: d.M, y: 2.35, w: d.W - 2 * d.M, h: 4.15, gapPct: 55, grouping: "clustered", labels: ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026"], values: { format: "0" }, highlight: { series: "売上", points: [7], mode: "focus" } });

d.finalize(process.argv[2]);
