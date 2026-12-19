# 紹介画像の出どころと、使った AI のモデル

このファイルは `scripts/build_samples.py` が書く。手で直さない。

- プラグインの版: 0.10.0
- 作り直した日: 2026-12-20
- 中身の指紋: 35c278725a468429
- 画像の描画: LibreOffice 26.8.3.1（PowerPoint の表示とは、細部が違うことがある）
- 画像の作り直しに生成 AI は使わない（node で pptx を作り、描画ソフトで画像にする）
- 内容は架空

## 画像

| 画像 | もとにしたページ |
|---|---|
| `showcase.png` | `sample-showcase.js` の 1 ページ、`sample-charts.js` の 31 ページ、`sample-flow.js` の 7 ページ、`sample-map.js` の 3 ページ、`sample-map.js` の 5 ページ、`sample-diagrams.js` の 3 ページ |
| `theme-before.png` | `sample-showcase.js` の 1・3・5 ページ |
| `theme-after.png` | 同じページに `docs/example-theme/theme.json` を当てたもの |
| `theme-preview.png` | `theme_preview.js` の2ページ（`docs/example-theme/theme.json`） |

## 見本と部品の作成・修正に使った AI のモデル

Claude Code で作成・修正した。コミットの `Co-Authored-By` の記録による（古い順）。

| ファイル | モデル |
|---|---|
| `sample-showcase.js` | Claude Opus 5.5、Claude Sonnet 5.5 |
| `sample-flow.js` | Claude Opus 5.5、Claude Sonnet 5.5 |
| `sample-map.js` | Claude Opus 5.5、Claude Sonnet 5.5 |
| `sample-diagrams.js` | Claude Opus 5.5、Claude Sonnet 5.5 |
| `sample-charts.js` | Claude Opus 5.5、Claude Sonnet 5.5 |
| `sample-proposal.js` | Claude Sonnet 5.5、Claude Opus 5.5 |
| `sample-training.js` | Claude Sonnet 5.5、Claude Opus 5.5 |
| `sample-analysis.js` | Claude Sonnet 5.5、Claude Opus 5.5 |
| `sample-visual.js` | Claude Opus 5.5 |
| `theme_preview.js` | Claude Opus 5.5、Claude Sonnet 5.5 |
| `deck-parts.js` | Claude Opus 5.5、Claude Sonnet 5.5、Claude Fable 5.2 |
| `into_template.py` | Claude Sonnet 5.5、Claude Opus 5.5 |
| `catalog_rest.js` | Claude Sonnet 5.5、Claude Opus 5.5 |
