#!/usr/bin/env python3
"""できた資料（pptx）を、同じ物差しで数える。スキルを直す前と後で、作らせた資料を比べるための道具。

使い方:
  python3 scripts/measure_deck.py <資料.pptx> [<資料.pptx> ...] [--skill <pptx-deck-design のフォルダ>] [--json <出力.json>]
    --skill : 見本の題を集めるスキルのフォルダ（既定はこのリポジトリの plugins/pptx-deck-kit/skills/pptx-deck-design）。
              資料を作ったときの版のフォルダを渡す（その版で見えていた見本と比べる）
    --label : 表に出す名前（資料と同じ数だけ。省くとファイル名）

数えるもの（標準ライブラリだけで、pptx の XML から数える）:
  (a) 題が見本の題とどれだけ同じか
      ・見本の題：assets/sample-*.js の base(...)・title: の題と、SKILL.md・references/*.md の題の例（題・タイトルを言う行の「」の中）
      ・完全一致の数、見本の言い回しの型（最後の「の」より後の語。「〜の内訳」「〜の時間」など）に当てはまる数、
        文字の2つ組の重なり（Dice 係数）が 0.5 以上の数
      ・表紙の題（1ページ目のいちばん大きな文字）と、ページの題（部品の dk:title）の両方を数える
  (b) 表紙の題の座標と大きさが、部品の説明に書いた例の座標（components.md・deck-parts.js の先頭）と同じか。表紙に画像があるか
  (c) 1ページあたりの本文の文字数（題・出典・フッター・ページ番号を除く）、「。」で終わる文の数、20字を超える文の数、
      3行以上を積んだ文字の箱の数、説明の文字数（12字を超える文字の箱だけの合計。12字までの名前・値・札は数えない）、
      要点の大きな文（24pt 以上・8字以上・かなを含む）があるページの数。スピーカーノートの文字数
  (d) 画像・グラフ・塗りのある図形が、本文の領域（y 1.0〜6.6 インチ）を覆う割合（重なりは1回だけ数える。0.05 インチの格子）。
      画像が本文の領域の4割以上を覆うページの数
"""
import argparse
import json
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

REPO = Path(__file__).resolve().parents[1]
SKILL = REPO / "plugins/pptx-deck-kit/skills/pptx-deck-design"
EMU = 914400
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
BODY_TOP, BODY_BOTTOM = 1.0, 6.6  # 本文の領域（題の下〜出典・フッターの上）
GRID = 0.05
CHROME = re.compile(r"^dk:(title|footer|pageno|conf|lead|nav)")
# 表紙の例の座標（直す前の版の説明にあったもの）。(x, y, w, h, 文字の大きさ)
COVER_EXAMPLES = [(0.9, 2.4, 9.0, 1.2, 44), (0.8, 2.6, 11.7, 1.2, 48)]


def flat(t):
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", t or ""))


# ===== 見本の題を集める =====
def sample_titles(skill):
    """見本の題（assets/sample-*.js）と、文書の題の例（SKILL.md・references）を集める。"""
    js, docs = set(), set()
    for f in sorted((skill / "assets").glob("sample-*.js")):
        text = f.read_text(encoding="utf-8")
        for m in re.finditer(r'(?:\bbase\(\s*|\btitle:\s*)"([^"\n]{2,30})"', text):
            js.add(m.group(1))
    for f in [skill / "SKILL.md", *sorted((skill / "references").glob("*.md"))]:
        if not f.exists():
            continue
        for line in f.read_text(encoding="utf-8").splitlines():
            if not re.search(r"題|タイトル", line):
                continue
            for m in re.finditer(r"「([^「」]{2,14})」", line):
                t = m.group(1)
                if re.search(r"[。、：:？?！!→]", t) or re.fullmatch(r"[ぁ-ん]+", t):
                    continue
                docs.add(t)
    return js, docs


def suffix(title):
    """言い回しの型：最後の「の」より後の語（「購入者の内訳」→「内訳」）。の が無ければ None。"""
    t = flat(title)
    i = t.rfind("の")
    return t[i + 1:] if 0 < i < len(t) - 1 else None


def bigrams(t):
    t = flat(t)
    return {t[i:i + 2] for i in range(len(t) - 1)} or {t}


def dice(a, b):
    x, y = bigrams(a), bigrams(b)
    return 2 * len(x & y) / (len(x) + len(y))


# ===== pptx を読む =====
def emu(v):
    return int(v) / EMU


def shapes(tree):
    """スライドの図形を平らに並べる（グループの中も）。"""
    root = tree.find("p:cSld/p:spTree", NS)
    out = []

    def walk(node):
        for el in node:
            tag = el.tag.split("}")[1]
            if tag == "grpSp":
                walk(el)
            elif tag in ("sp", "pic", "graphicFrame", "cxnSp"):
                out.append((tag, el))
    walk(root)
    return out


def box_of(tag, el):
    xfrm = el.find("p:xfrm", NS) if tag == "graphicFrame" else el.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        return None
    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return emu(off.get("x")), emu(off.get("y")), emu(ext.get("cx")), emu(ext.get("cy"))


def text_of(el):
    body = el.find("p:txBody", NS)
    if body is None:
        return "", 0, 0
    paras, size = [], 0
    for p in body.findall("a:p", NS):
        runs = []
        for r in p:
            tag = r.tag.split("}")[1]
            if tag in ("r", "fld"):
                t = r.find("a:t", NS)
                runs.append(t.text or "" if t is not None else "")
                pr = r.find("a:rPr", NS)
                if pr is not None and pr.get("sz"):
                    size = max(size, int(pr.get("sz")) / 100)
            elif tag == "br":
                runs.append("\n")
        paras.append("".join(runs))
    text = "\n".join(paras).strip("\n")
    return text, size, len([ln for ln in text.split("\n") if ln.strip()])


def filled(el):
    sppr = el.find("p:spPr", NS)
    if sppr is None:
        return False
    return sppr.find("a:solidFill", NS) is not None or sppr.find("a:blipFill", NS) is not None or sppr.find("a:gradFill", NS) is not None


def notes_text(z, slide_name):
    rels = f"ppt/slides/_rels/{Path(slide_name).name}.rels"
    if rels not in z.namelist():
        return ""
    for rel in ET.fromstring(z.read(rels)):
        if rel.get("Type", "").endswith("/notesSlide"):
            target = "ppt/notesSlides/" + Path(rel.get("Target")).name
            if target in z.namelist():
                root = ET.fromstring(z.read(target))
                texts = []
                for sp in root.iter(f"{{{NS['p']}}}sp"):
                    ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                    if ph is not None and ph.get("type") == "body":
                        texts.append("".join(t.text or "" for t in sp.iter(f"{{{NS['a']}}}t")))
                return "".join(texts)
    return ""


def slide_order(z):
    names = [n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", Path(n).name).group(1)))


def sentences(text):
    """文に分ける：箱の中の改行はつなぎ、「。」で切る。"""
    joined = flat(text)
    return [s for s in re.split(r"(?<=。)", joined) if s]


def coverage(boxes, sw, top=BODY_TOP, bottom=BODY_BOTTOM):
    cols, rows = int(sw / GRID), int((bottom - top) / GRID)
    hit = [[False] * cols for _ in range(rows)]
    for x, y, w, h in boxes:
        c0, c1 = max(0, int(x / GRID)), min(cols, int((x + w) / GRID))
        r0, r1 = max(0, int((y - top) / GRID)), min(rows, int((y + h - top) / GRID))
        for r in range(r0, r1):
            row = hit[r]
            for c in range(c0, c1):
                row[c] = True
    total = cols * rows
    return sum(map(sum, hit)) / total if total else 0


def measure(pptx, skill):
    js, docs = sample_titles(skill)
    examples = js | docs
    ex_flat = {flat(t): t for t in examples}
    ex_suffix = {s for s in map(suffix, examples) if s}
    z = zipfile.ZipFile(pptx)
    pres = ET.fromstring(z.read("ppt/presentation.xml"))
    sz = pres.find("p:sldSz", NS)
    sw, sh = emu(sz.get("cx")), emu(sz.get("cy"))
    pages = []
    for i, name in enumerate(slide_order(z), 1):
        tree = ET.fromstring(z.read(name))
        items = shapes(tree)
        title, texts, cover_cand = None, [], []
        img_boxes, gfx_boxes = [], []
        for tag, el in items:
            nv = el.find("*/p:cNvPr", NS)
            nm = nv.get("name", "") if nv is not None else ""
            b = box_of(tag, el)
            if tag == "pic":
                if nm.startswith("dk:footer") or not b:
                    continue
                if b[2] * b[3] < sw * sh * 0.97:  # 全面の背景の画像は数えない
                    img_boxes.append(b)
                    gfx_boxes.append(b)
                continue
            if tag == "graphicFrame":
                if b:
                    gfx_boxes.append(b)
                continue
            if tag == "cxnSp":
                continue
            text, size, lines = text_of(el)
            if b and filled(el) and not nm.startswith("dk:") and b[2] * b[3] < sw * sh * 0.97:
                gfx_boxes.append(b)
            if not text.strip():
                continue
            if nm.startswith("dk:title"):
                title = flat(text)
                continue
            if CHROME.match(nm):
                continue
            if b and b[1] >= BODY_BOTTOM - 0.02:  # 出典・フッターの行
                continue
            texts.append({"text": text, "size": size, "lines": lines, "box": b, "name": nm})
            cover_cand.append((size, b, text, nm))
        body = [t for t in texts]
        chars = sum(len(flat(t["text"])) for t in body)
        sents = [s for t in body for s in sentences(t["text"])]
        maru = sum(1 for s in sents if s.endswith("。"))
        long_ = sum(1 for s in sents if len(s.rstrip("。")) > 20)
        stacked = sum(1 for t in body if t["lines"] >= 3 and len(flat(t["text"])) > 12)
        prose = sum(len(flat(t["text"])) for t in body if len(flat(t["text"])) > 12)
        bigsent = sum(1 for t in body if t["size"] >= 24 and len(flat(t["text"])) >= 8 and re.search("[ぁ-ん]", t["text"]))
        page = {"page": i, "title": title, "chars": chars, "maru": maru, "long": long_, "stacked": stacked, "prose": prose, "bigsent": bigsent,
                "notes": len(flat(notes_text(z, name))), "image": round(coverage(img_boxes, sw), 3), "graphics": round(coverage(gfx_boxes, sw), 3)}
        if i == 1 and title is None and cover_cand:
            size, b, text, nm = max(cover_cand, key=lambda c: c[0])
            page["cover"] = {"title": flat(text), "size": size, "box": [round(v, 2) for v in b] if b else None,
                             "image": round(coverage(img_boxes, sw, 0, sh), 3)}
        pages.append(page)

    # (a) 題
    titles = []
    if "cover" in pages[0]:
        titles.append(("表紙", pages[0]["cover"]["title"]))
    titles += [("ページ", p["title"]) for p in pages if p["title"]]
    rows = []
    for kind, t in titles:
        exact = ex_flat.get(t)
        suf = suffix(t)
        best = max(examples, key=lambda e: dice(t, e)) if examples else ""
        rows.append({"kind": kind, "title": t, "exact": exact, "pattern": suf if suf in ex_suffix else None,
                     "similar": best if dice(t, best) >= 0.5 else None, "dice": round(dice(t, best), 2) if best else 0})
    # (b) 表紙
    cover = pages[0].get("cover")
    same_cover = near_cover = None
    if cover and cover["box"]:
        x, y, w, h = cover["box"]
        same_cover = any(abs(x - ex[0]) <= 0.15 and abs(y - ex[1]) <= 0.15 and abs(w - ex[2]) <= 0.3 and cover["size"] == ex[4] for ex in COVER_EXAMPLES)
        # 近い：文字の大きさが例と同じで、題の上端が例から 0.4 インチ以内（左に題・右に画像、の形をなぞっているか）
        near_cover = any(abs(y - ex[1]) <= 0.4 and cover["size"] == ex[4] for ex in COVER_EXAMPLES)
    content = [p for p in pages if p["title"]]
    n = len(content) or 1
    summary = {
        "file": str(pptx), "pages": len(pages), "content_pages": len(content),
        "examples": {"samples": len(js), "docs": len(docs)},
        "titles": len(rows), "exact": sum(1 for r in rows if r["exact"]), "pattern": sum(1 for r in rows if r["pattern"]),
        "similar": sum(1 for r in rows if r["similar"]),
        "cover_same_as_example": same_cover, "cover_near_example": near_cover, "cover_image": cover["image"] if cover else None, "cover_title": cover["title"] if cover else None,
        "chars_per_page": round(sum(p["chars"] for p in content) / n, 1),
        "chars_max": max((p["chars"] for p in content), default=0),
        "maru_per_page": round(sum(p["maru"] for p in content) / n, 2),
        "pages_maru2": sum(1 for p in content if p["maru"] >= 2),
        "long_per_page": round(sum(p["long"] for p in content) / n, 2),
        "stacked_per_page": round(sum(p["stacked"] for p in content) / n, 2),
        "prose_per_page": round(sum(p["prose"] for p in content) / n, 1),
        "pages_prose60": sum(1 for p in content if p["prose"] > 60),
        "pages_bigsent": sum(1 for p in content if p["bigsent"]),
        "pages_image40": sum(1 for p in content if p["image"] >= 0.4),
        "notes_per_page": round(sum(p["notes"] for p in content) / n, 1),
        "image_share": round(sum(p["image"] for p in content) / n, 3),
        "graphics_share": round(sum(p["graphics"] for p in content) / n, 3),
    }
    return {"summary": summary, "titles": rows, "pages": pages}


def report(results, labels):
    keys = [("pages", "ページ数"), ("titles", "題の数（表紙＋ページ）"), ("exact", "(a) 見本の題と完全一致"), ("pattern", "(a) 見本の言い回しの型（〜の○○）"),
            ("similar", "(a) 見本の題と似ている（Dice≥0.5）"), ("cover_same_as_example", "(b) 表紙の題が例の座標・大きさと同じ"),
            ("cover_near_example", "(b) 表紙の題の大きさが例と同じで、上端が例から0.4インチ以内"), ("cover_image", "(b) 表紙を画像が覆う割合"), ("chars_per_page", "(c) 1ページの本文の文字数（平均）"), ("chars_max", "(c) 本文の文字数（最大のページ）"),
            ("maru_per_page", "(c) 「。」で終わる文（1ページ平均）"), ("pages_maru2", "(c) 「。」の文が2つ以上のページ"), ("long_per_page", "(c) 20字を超える文（1ページ平均）"),
            ("stacked_per_page", "(c) 3行以上積んだ文字の箱（1ページ平均）"), ("prose_per_page", "(c) 説明の文字数（12字を超える箱。1ページ平均）"), ("pages_prose60", "(c) 説明の文字数が60字を超えるページ"),
            ("pages_bigsent", "(c) 要点の大きな文（24pt以上）があるページ"), ("notes_per_page", "(c) スピーカーノートの文字数（1ページ平均）"),
            ("image_share", "(d) 画像が本文の領域を覆う割合"), ("graphics_share", "(d) 画像・グラフ・塗りの図形が覆う割合"), ("pages_image40", "(d) 画像が本文の4割以上を覆うページ")]
    head = "| 物差し | " + " | ".join(labels) + " |\n|---|" + "---|" * len(labels)
    lines = [head]
    for k, name in keys:
        lines.append(f"| {name} | " + " | ".join(str(r["summary"][k]) for r in results) + " |")
    out = "\n".join(lines)
    for r, lab in zip(results, labels):
        out += f"\n\n### {lab} の題\n\n| 種類 | 題 | 完全一致 | 型 | 似た見本の題 |\n|---|---|---|---|---|\n"
        out += "\n".join(f"| {t['kind']} | {t['title']} | {t['exact'] or ''} | {t['pattern'] or ''} | {t['similar'] or ''}{'（%s）' % t['dice'] if t['similar'] else ''} |" for t in r["titles"])
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx", nargs="+")
    ap.add_argument("--skill", default=str(SKILL))
    ap.add_argument("--label", nargs="*")
    ap.add_argument("--json")
    a = ap.parse_args()
    skill = Path(a.skill)
    if not (skill / "assets").exists():
        sys.exit(f"スキルのフォルダが違う：{skill}")
    results = [measure(Path(p), skill) for p in a.pptx]
    labels = a.label if a.label and len(a.label) == len(a.pptx) else [Path(p).stem for p in a.pptx]
    print(report(results, labels))
    if a.json:
        Path(a.json).write_text(json.dumps(dict(zip(labels, results)), ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
