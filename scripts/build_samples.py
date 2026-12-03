#!/usr/bin/env python3
"""公開の前に、見本と紹介画像を全部作り直す。部品の一覧（全部の部品の画像）も作る。

使い方:
  python3 scripts/build_samples.py --model "Claude Sonnet 5.5"
    --model  : まだコミットしていない直しに使った AI のモデル（直しがあるときは必須）

作るもの:
  docs/images/*.png        README の紹介画像（作り直して上書きする。公開に入れる）
  docs/images/SOURCES.md   画像の出どころと、見本・部品の作成に使った AI のモデル（公開に入れる）
  build/                   見本の pptx と全ページの画像、部品の一覧（parts-light.pdf・parts-dark.pdf。公開しない）

作り直しに生成 AI は使わない（node で pptx を作り、LibreOffice で画像にする）。
個人の設定（~/.claude/pptx-deck など）は読まない。
準備: plugins/pptx-deck-kit で npm install（または NODE_PATH を指定）、LibreOffice、python の PyMuPDF と Pillow。
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import date
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
PLUGIN = REPO / "plugins/pptx-deck-kit"
SKILL = PLUGIN / "skills/pptx-deck-design"
ASSETS = SKILL / "assets"
RENDER = PLUGIN / "skills/pptx-build-sync/scripts/render_pptx.sh"
IMAGES = REPO / "docs/images"
MANIFEST = IMAGES / "SOURCES.md"
BUILD = REPO / "build"
EXAMPLE = REPO / "docs/example-theme/theme.json"
DARK = REPO / "scripts/dark-theme.json"

SAMPLES = ["showcase", "flow", "map", "diagrams", "charts", "proposal", "training", "analysis"]
# README の紹介画像。(見本, ページ)
SHOWCASE = [("showcase", 3), ("charts", 33), ("flow", 9), ("map", 5), ("map", 7), ("diagrams", 6)]
THEME_PAGES = [1, 5, 7]  # sample-showcase のページ

# 部品の一覧。(まとまり, [(名前, 説明, 注)])
PARTS = [
    ("骨格", [("cover", "表紙"), ("agendaPage", "アジェンダ"), ("agenda", "目次"), ("chapter", "章扉"), ("divider", "区切りのページ"),
             ("base", "本文のページ（タイトルとリード）"), ("source", "出典の1行")]),
    ("文章と結論", [("concept", "コンセプト（価値を一目で）"), ("summary", "要約（結論と根拠）"), ("points", "要点と根拠"), ("bullets", "箇条書き"),
                  ("focusValue", "見る所の大きな値"), ("figHead", "図の見出し")]),
    ("表と比較", [("compareTable", "比較の表"), ("metricBars", "指標ごとの棒"), ("raciTable", "役割の分担（RACI）"), ("harvey", "評価の丸"),
                ("heatmap", "ヒートマップ")]),
    ("計画と時系列", [("roadmap", "段階の道"), ("projectGantt", "プロジェクトのガント"), ("timeline", "時間の軸"), ("drawGantt", "経緯のガント"),
                    ("eventTimeline", "時期の点")]),
    ("流れと構造", [("processFlow", "工程の流れ"), ("swimlane", "スイムレーン"), ("cycleDiagram", "循環"), ("funnel", "ファネル"),
                  ("logicTree", "ロジックツリー"), ("kpiTree", "指標の分解"), ("orgChart", "体制図"), ("bizModel", "主体と矢印"),
                  ("archDiagram", "仕組みの構成図"), ("matrix2x2", "2軸の位置づけ"), ("stateMap", "状態のマップ"), ("stickyBoard", "付箋のボード")]),
    ("重ねる", [("series", "同じ図の続きのページ"), ("echo", "同じ図を後ろに敷く"), ("overlay", "図を薄くする"), ("messageBox", "前面の箱"),
              ("frontCard", "前面の札（2つ目の図）"), ("callout", "吹き出し")]),
    ("グラフ：比較と内訳", [("colBars", "縦棒"), ("hBars", "横棒"), ("barChart", "PowerPoint のグラフの棒"), ("stackBars", "積み上げ棒"),
                         ("hStackBars", "横の100%積み上げ"), ("ribbonBars", "帯でつなぐ積み上げ"), ("pieChart", "円・ドーナツ"), ("treemap", "ツリーマップ"),
                         ("mekko", "マリメッコ"), ("butterfly", "左右対称の横棒"), ("bulletChart", "実績と目標"), ("radarChart", "レーダー")]),
    ("グラフ：推移と関係", [("lineChart", "折れ線"), ("areaChart", "積み上げ面"), ("areaBars", "面積の棒"), ("comboChart", "棒と折れ線"),
                         ("slopeChart", "2時点の変化"), ("bridge", "増減の分解"), ("waterfall", "滝グラフ"), ("scatter", "散布図・バブル"),
                         ("refLine", "基準の線")]),
    ("市場", [("tamSamSom", "市場の絞り込み（TAM・SAM・SOM）")]),
    ("小部品", [("icon", "アイコン"), ("person", "人の絵"), ("arrowR", "塗りの矢印"), ("PT", "流れの小三角"), ("arrowSeg", "直線の矢印"),
              ("polyArrow", "折れ線の矢印"), ("numDot", "番号の丸"), ("redDot", "赤の番号丸"), ("ref", "根拠のページ番号")]),
]
# 一覧に入れないもの（色・寸法の定数、下ごしらえの関数、削除した部品）
NOT_PARTS = set("smallMultiples kpiTiles blockTable journeyMap decisionPage C TINT TINT_STRONG BA_BG CAT CAT_ALT STICKY FS FS_DISPLAY GAP PAD W H M BW BODY BOTTOM FH Y F FHEAD FNUM LEAD_FS theme PAGE "
                "setChapter mark later T hline segLine rect link leadBreak textW lineCount FOCUS_FS FOCUS_LW iconPath fmtNum finalize page dumbbell".split())


def git(*args):
    return subprocess.run(["git", "-C", str(REPO), *args], check=True, capture_output=True, text=True).stdout


def fingerprint():
    """見本と画像のもとになるファイルの指紋。直したのに作り直していないことを、check_output.py が見つける。"""
    names = git("ls-files", "-co", "--exclude-standard", "--", "plugins/pptx-deck-kit/skills", "plugins/pptx-deck-kit/.claude-plugin/plugin.json",
                "docs/example-theme", "scripts").split("\n")
    h = hashlib.sha256()
    for name in sorted(filter(None, names)):
        if (REPO / name).is_file():
            h.update(name.encode() + b"\0" + (REPO / name).read_bytes() + b"\0")
    return h.hexdigest()[:16]


def models(path, current):
    """そのファイルの作成と修正に使った AI のモデル（コミットの Co-Authored-By の記録。未コミットの直しは --model）。"""
    log = git("log", "--follow", "--reverse", "--format=%(trailers:key=Co-Authored-By,valueonly,separator=%x2C)", "--", path)
    found = []
    for name in re.findall(r"(Claude [^<,\n]+?)\s*<", log):
        if name not in found:
            found.append(name)
    if git("status", "--porcelain", "--", path).strip() and current:
        for name in re.split(r"\s*[,、]\s*", current):  # 直しに2つのモデルを使ったときは「、」でつなぐ
            if name and name not in found:
                found.append(name)
    return found


def run(cmd, cwd, env):
    r = subprocess.run(cmd, cwd=cwd, env=env, capture_output=True, text=True)
    return r.returncode, r.stdout + r.stderr


def build_deck(name, script, cwd, out, env, extra=None):
    log_json = out.with_suffix(".parts.json")
    e = {**env, "PARTS_LOG": str(log_json), **(extra or {})}
    code, log = run(["node", "-r", str(REPO / "scripts/record_parts.js"), str(script), str(out)], cwd, e)
    out.with_suffix(".log").write_text(log, encoding="utf-8")
    if code or not out.exists():
        sys.exit(f"× {name}: 作れない\n{log[-2000:]}")
    return json.loads(log_json.read_text(encoding="utf-8")) if log_json.exists() else None


def render(pptx, env):
    """pptx を PDF にする（LibreOffice）。"""
    out = pptx.parent / f"{pptx.stem}-render"
    out.mkdir(exist_ok=True)
    _, log = run(["zsh", str(RENDER), str(pptx), str(out)], pptx.parent, {**env, "HOME": os.environ["HOME"], "RENDER_WITH": "libreoffice"})
    pdf = out / f"{pptx.stem}.pdf"
    if not pdf.exists():
        sys.exit(f"× {pptx.name}: 画像にできない\n{log[-2000:]}")
    return pdf


def slide(pdf, number, width, height):
    import fitz
    from PIL import Image
    page = fitz.open(pdf)[number - 1]
    pix = page.get_pixmap(matrix=fitz.Matrix(width * 2 / page.rect.width, height * 2 / page.rect.height), alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples).resize((width, height), Image.LANCZOS)


def grid(slides, cols, cell, pad, gap, size, out):
    """紹介画像：薄い灰の地に、枠つきのスライドを並べる。"""
    from PIL import Image, ImageDraw
    sheet = Image.new("RGB", size, "#EFF0F4")
    draw = ImageDraw.Draw(sheet)
    w, h = cell
    for i, (pdf, number) in enumerate(slides):
        x, y = pad + (i % cols) * (w + gap), pad + (i // cols) * (h + gap)
        draw.rectangle([x, y, x + w - 1, y + h - 1], fill="#D3D6DC")
        sheet.paste(slide(pdf, number, w - 2, h - 2), (x + 1, y + 1))
    sheet.save(out, optimize=True)


def font(size, bold=False):
    from PIL import ImageFont
    style = "Bold" if bold else "Regular"
    for p in (Path.home() / f"Library/Fonts/BIZUDPGothic-{style}.ttf",
              Path(f"/System/Library/Fonts/ヒラギノ角ゴシック W{6 if bold else 3}.ttc"),
              Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")):
        if p.exists():
            return ImageFont.truetype(str(p), size)
    sys.exit("一覧の文字に使う日本語の書体が見つからない")


def fit(items, draw, width):
    """部品の名前と説明を、3行に入る大きさで詰める。"""
    for size in range(23, 13, -1):
        f = font(size, True)
        lines = []
        for item in items:
            joined = f"{lines[-1]}　／　{item}" if lines else item
            if lines and draw.textlength(joined, font=f) <= width:
                lines[-1] = joined
            else:
                lines.append(item)
        if len(lines) <= 3 and all(draw.textlength(line, font=f) <= width for line in lines):
            return f, lines
    sys.exit(f"× 部品の名前が1枚の見出しに入らない: {items}")


def catalog(cards, pdfs, label, footer, folder, out):
    """部品の一覧：1枚に6ページ。各ページの上に、部品の名前と説明。"""
    from PIL import Image, ImageDraw
    folder.mkdir(parents=True, exist_ok=True)
    w, h, cap, pad, top = 760, 428, 112, 32, 84
    size = (pad * 3 + w * 2, top + 3 * (cap + h + 12) + 56)
    sheets = []
    total = (len(cards) + 5) // 6
    for n in range(total):
        sheet = Image.new("RGB", size, "#EFF0F4")
        draw = ImageDraw.Draw(sheet)
        draw.text((pad, 26), f"pptx-deck-kit の部品一覧（{label}）  {n + 1}/{total}", font=font(32, True), fill="#1A1F2B")
        for i, (group, deck, number, items) in enumerate(cards[n * 6:n * 6 + 6]):
            x, y = pad + (i % 2) * (w + pad), top + (i // 2) * (cap + h + 12)
            draw.text((x, y + 2), f"{group}　｜　{'sample-' + deck if deck in SAMPLES else '一覧用の試し描き'} P.{number}", font=font(17), fill="#6B7280")
            f, lines = fit([f"{name} {desc}" + (f"【{note}】" if note else "") for name, desc, note in items], draw, w)
            for k, line in enumerate(lines):
                draw.text((x, y + 28 + k * 27), line, font=f, fill="#C5221F" if any(note for _, _, note in items) else "#1A1F2B")
            draw.rectangle([x - 1, y + cap - 1, x + w, y + cap + h], fill="#D3D6DC")
            sheet.paste(slide(pdfs[deck], number, w, h), (x, y + cap))
        draw.text((pad, size[1] - 40), footer, font=font(18), fill="#6B7280")
        sheet.save(folder / f"{n + 1:02d}.png", optimize=True)
        sheets.append(sheet)
    sheets[0].save(out, save_all=True, append_images=sheets[1:], resolution=110)
    return total


def pick_cards(logs):
    """部品ごとに見せるページを1つ選び、同じページの部品はまとめる。"""
    order = SAMPLES + ["rest"]
    names = {n for log in logs.values() for n in log["names"]}
    listed = {p[0] for _, ps in PARTS for p in ps}
    unknown = names - listed - NOT_PARTS
    if unknown:
        sys.exit(f"× 一覧に無い部品がある（build_samples.py の PARTS か NOT_PARTS に足す）: {' '.join(sorted(unknown))}")
    common = {"base", "figHead", "focusValue", "icon", "source", "ref"}
    crowd = {}
    for deck, log in logs.items():
        for name, pages in log["used"].items():
            for p in pages:
                if name not in common:
                    crowd[(deck, p)] = crowd.get((deck, p), 0) + 1
    cards, at, missing = [], {}, []
    for group, parts in PARTS:
        for part in parts:
            name, desc, note = (*part, "")[:3]
            found = [(order.index(deck), crowd.get((deck, p), 0), p, deck) for deck, log in logs.items() for p in log["used"].get(name, [])]
            if not found:
                missing.append(name)
                continue
            reuse = [c for c in found if (c[3], c[2]) in at and name in common]
            _, _, number, deck = min(reuse or found)
            key = (deck, number)
            if key not in at:
                at[key] = len(cards)
                cards.append((group, deck, number, []))
            cards[at[key]][3].append((name, desc, note))
    if missing:
        sys.exit(f"× どのページにも出てこない部品がある（scripts/catalog_rest.js に足す）: {' '.join(missing)}")
    return cards, sum(len(ps) for _, ps in PARTS)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--model", help="未コミットの直しに使った AI のモデル（例 \"Claude Sonnet 5.5\"。2つなら「、」でつなぐ）")
    args = parser.parse_args()

    dirty = git("status", "--porcelain", "--", "plugins/pptx-deck-kit", "scripts").strip()
    if dirty and not args.model:
        sys.exit('まだコミットしていない直しがある。--model "<直しに使った AI のモデル>" を付ける')
    modules = Path(os.environ.get("NODE_PATH") or PLUGIN / "node_modules")
    if not (modules / "pptxgenjs").is_dir():
        sys.exit(f"pptxgenjs が無い。先に: (cd {PLUGIN.relative_to(REPO)} && npm install)")

    if BUILD.exists():
        shutil.rmtree(BUILD)
    home = BUILD / "home"
    home.mkdir(parents=True)
    env = {k: v for k, v in os.environ.items() if k not in ("CLAUDE_CONFIG_DIR", "CODEX_HOME", "CLAUDE_PLUGIN_ROOT", "THEME")}
    env.update(HOME=str(home), NODE_PATH=str(modules), PPTX_DECK_THEME_FILES="0")

    pdfs, logs, warnings = {}, {}, {}
    for tone in ("light", "dark"):
        root = BUILD / tone
        shutil.copytree(ASSETS, root / "assets", ignore=shutil.ignore_patterns("node_modules", "*.pptx", "*.focus.md", "*.leads.md"))
        out = root / "out"
        out.mkdir()
        if tone == "dark":  # 濃い地は、線の絵を地に合わせて塗り直してから作る（利用者の手順と同じ）
            c = json.loads(DARK.read_text(encoding="utf-8"))["colors"]
            code, log = run([sys.executable, str(SKILL / "scripts/tint_icons.py"), str(root / "assets/icons"), "--ink", c["ink"],
                             "--emph", c["emph"], "--accent", c["accent"], "--white", c["white"]], root, dict(os.environ))  # Pillow は利用者の HOME にある
            if code:
                sys.exit(f"× 絵を塗り直せない\n{log}")
        for deck in SAMPLES + ["rest"]:
            if deck == "rest":
                script, extra = REPO / "scripts/catalog_rest.js", {"ASSETS": str(root / "assets"), **({"THEME": str(DARK)} if tone == "dark" else {})}
            else:
                script, extra = root / "assets" / f"sample-{deck}.js", None
                if tone == "dark":
                    text = script.read_text(encoding="utf-8")
                    text, n = re.subn(r"(?m)^(\s*)theme: [^,]+,", lambda m: f"{m[1]}theme: {json.dumps(str(DARK))},", text, count=1)
                    if n != 1:
                        sys.exit(f"× sample-{deck}.js の theme の行が見つからない")
                    script.write_text(text, encoding="utf-8")
            pptx = out / f"{deck}.pptx"
            log = build_deck(f"{deck}（{tone}）", script, root / "assets", pptx, env, extra)
            pdfs[(tone, deck)] = render(pptx, env)
            if tone == "light":
                logs[deck] = log
                warnings[deck] = len(re.findall(r"(?m)^\[deck-parts\] P\.\d+", pptx.with_suffix(".log").read_text(encoding="utf-8")))
            print(f"= {tone} {deck}: 作った")

    # テーマの例（設定の後）と、保存の前に見せる見本
    root = BUILD / "light"
    after = root / "assets/zz-theme-after.js"
    text, n = re.subn(r"(?m)^(\s*)theme: [^,]+,", lambda m: f"{m[1]}theme: {json.dumps(str(EXAMPLE))},", (root / "assets/sample-showcase.js").read_text(encoding="utf-8"), count=1)
    if n != 1:
        sys.exit("× sample-showcase.js の theme の行が見つからない")
    after.write_text(text, encoding="utf-8")
    build_deck("theme-after", after, root / "assets", root / "out/theme-after.pptx", env)
    code, log = run(["node", str(PLUGIN / "skills/theme/scripts/theme_preview.js"), str(EXAMPLE), str(root / "out/theme-preview.pptx")], root, env)
    if code:
        sys.exit(f"× theme-preview: 作れない\n{log[-2000:]}")
    after_pdf = render(root / "out/theme-after.pptx", env)
    preview_pdf = render(root / "out/theme-preview.pptx", env)

    light = {deck: pdfs[("light", deck)] for deck in SAMPLES + ["rest"]}
    grid([(light[d], p) for d, p in SHOWCASE], 3, (620, 348), 20, 20, (1940, 756), IMAGES / "showcase.png")
    grid([(light["showcase"], p) for p in THEME_PAGES], 1, (900, 506), 16, 16, (932, 1582), IMAGES / "theme-before.png")
    grid([(after_pdf, p) for p in THEME_PAGES], 1, (900, 506), 16, 16, (932, 1582), IMAGES / "theme-after.png")
    grid([(preview_pdf, p) for p in (1, 2, 3, 4)], 2, (939, 528), 16, 19, (1929, 1107), IMAGES / "theme-preview.png")
    print("= 紹介画像 4 枚: 作り直した")

    version = json.loads((PLUGIN / ".claude-plugin/plugin.json").read_text(encoding="utf-8"))["version"]
    files = [f"plugins/pptx-deck-kit/skills/pptx-deck-design/assets/sample-{d}.js" for d in SAMPLES]
    files += ["plugins/pptx-deck-kit/skills/theme/scripts/theme_preview.js", "plugins/pptx-deck-kit/skills/pptx-deck-design/assets/deck-parts.js",
              "plugins/pptx-deck-kit/skills/pptx-deck-design/scripts/into_template.py", "scripts/catalog_rest.js"]
    by_file = {f: models(f, args.model) for f in files}
    everyone = []
    for names in by_file.values():
        everyone += [n for n in names if n not in everyone]
    soffice = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    office = subprocess.run([soffice, "--version"], capture_output=True, text=True).stdout.split()
    engine = " ".join(office[:2]) or "LibreOffice"

    cards, count = pick_cards(logs)
    footer = f"版 {version}　{date.today()}　見本と部品の作成：{'・'.join(everyone)}（Claude Code）　画像の描画：{engine}　内容は架空"
    for tone, label in (("light", "薄い地"), ("dark", "濃い地")):
        n = catalog(cards, {deck: pdfs[(tone, deck)] for deck in SAMPLES + ["rest"]}, f"{label}・{count}部品", footer, BUILD / f"parts-{tone}", BUILD / f"parts-{tone}.pdf")
        print(f"= 部品の一覧（{label}）: {count}部品 / {len(cards)}ページ分 / {n}枚 → build/parts-{tone}.pdf")

    rows = "\n".join(f"| `{Path(f).name}` | {'、'.join(m) or '記録なし'} |" for f, m in by_file.items())
    MANIFEST.write_text(f"""# 紹介画像の出どころと、使った AI のモデル

このファイルは `scripts/build_samples.py` が書く。手で直さない。

- プラグインの版: {version}
- 作り直した日: {date.today()}
- 中身の指紋: {fingerprint()}
- 画像の描画: {engine}（PowerPoint の表示とは、細部が違うことがある）
- 画像の作り直しに生成 AI は使わない（node で pptx を作り、描画ソフトで画像にする）
- 内容は架空

## 画像

| 画像 | もとにしたページ |
|---|---|
| `showcase.png` | {"、".join(f"`sample-{d}.js` の {p} ページ" for d, p in SHOWCASE)} |
| `theme-before.png` | `sample-showcase.js` の {"・".join(map(str, THEME_PAGES))} ページ |
| `theme-after.png` | 同じページに `docs/example-theme/theme.json` を当てたもの |
| `theme-preview.png` | `theme_preview.js` の4ページ（`docs/example-theme/theme.json`） |

## 見本と部品の作成・修正に使った AI のモデル

Claude Code で作成・修正した。コミットの `Co-Authored-By` の記録による（古い順）。

| ファイル | モデル |
|---|---|
{rows}
""", encoding="utf-8")
    print(f"= 出どころ: {MANIFEST.relative_to(REPO)}（モデル: {'・'.join(everyone)}）")
    print("警告の数（見本）: " + "、".join(f"{d} {warnings[d]}" for d in SAMPLES))
    print("終わり。docs/images の画像と build/parts-*.pdf を目で確かめる")


if __name__ == "__main__":
    main()
