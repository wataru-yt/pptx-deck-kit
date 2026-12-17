#!/usr/bin/env python3
"""build.js で作った資料を、会社のテンプレート（pptx・potx）のレイアウトの上に作り直す。

使い方:
  python3 into_template.py <資料.pptx> <テンプレート.pptx|potx> <出力.pptx> [--theme theme.json]
          [--cover <レイアウト名>] [--chapter <名前>] [--content <名前>] [--agenda <名前>] [--back <名前>] [--add-back]

すること:
  - テンプレートの見本スライドを外し、資料の各ページを、役割の合うレイアウト（表紙・章扉・目次・本文）で足し直す
  - タイトル・結論（リード）・表紙の文字は、レイアウトの入力欄に入れる（書体・色は型に従う）
  - ページ番号は、型のスライド番号の欄にする（欄が無い型では、打ち込みの数字を自動の番号にする）
  - 図の図形・画像・グラフ・ノートは、そのまま写す（スライドの大きさが違えば、比を保って拡大・縮小する）
  - 部品が描いたフッターは外す（型のフッターを使う）。「社外秘」などの表記は残す
役割は、deck-parts.js が図形に付ける名前（dk:title・dk:lead・dk:pageno など）で見分ける。
元の資料とテンプレートは書き換えない。python-pptx が要る（pip install python-pptx）。
16:9 以外のテンプレートには対応しない。型の入力欄が足りないページは、部品の文字をそのまま置き、そのことを表示する。
--theme を渡すと、テーマの背景の画像を使い、型の絵・帯・線に文字が重なるページも表示する（PIL が要る）。
終了コード: 0 = 書き出した / 2 = この型へは移せない（理由を表示する）
"""
import argparse
import copy
import io
import json
import math
import os
import re
import sys
import unicodedata
import zipfile
from collections import Counter

try:
    from pptx import Presentation
    from pptx.opc.packuri import PackURI
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.oxml.ns import qn
except ImportError:
    sys.exit("python-pptx が要る: pip install python-pptx")
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pptx_design as D  # レイアウトの選び方は、テーマを読むときと同じにする

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
AGENDA_RE = r"目次|アジェンダ|agenda|table of contents"
BACK_RE = r"裏表紙|back ?cover|closing|thank"
W_IN, BODY_TOP = 13.333, 2.2
SLDNUM_FIELD = "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"


def die(msg):
    print("移せない: " + msg, file=sys.stderr)
    sys.exit(2)


def open_template(path):
    """potx は、中身の種類を pptx に書き換えた写しを開く"""
    if path.lower().endswith(".thmx"):
        die("thmx にはスライドの型が入っていない。同じ見た目の pptx か potx を渡す")
    zin = zipfile.ZipFile(path)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename == "[Content_Types].xml":
                data = data.replace(b"presentationml.template.main+xml", b"presentationml.presentation.main+xml")
            zout.writestr(it, data)
    buf.seek(0)
    return Presentation(buf)


def all_layouts(prs):
    return [l for m in prs.slide_masters for l in m.slide_layouts]


def pick_layouts(path, prs, a):
    deck = D.Deck(path)
    picked = deck.pick({"cover": a.cover, "chapter": a.chapter, "content": a.content})
    by_part = {str(l.part.partname).lstrip("/"): l for l in all_layouts(prs)}
    out = {k: by_part.get(v["part"]) for k, v in picked.items()}
    for kind, want, pattern in (("agenda", a.agenda, AGENDA_RE), ("back", a.back, BACK_RE)):
        if want:
            out[kind] = next((l for l in all_layouts(prs) if l.name == want), None)
            if out[kind] is None:
                die("レイアウト「%s」が無い。使える名前: %s" % (want, "、".join(l.name for l in all_layouts(prs))))
        else:
            out[kind] = next((l for l in all_layouts(prs) if re.search(pattern, l.name, re.I)), None)
    if not out.get("content"):
        die("本文に使うレイアウトを選べない。--content <名前> で指定する。使える名前: %s" % "、".join(l.name for l in all_layouts(prs)))
    return out


def remove_slides(prs):
    lst = prs.slides._sldIdLst
    n = 0
    for sid in list(lst):
        prs.part.drop_rel(sid.rId)
        lst.remove(sid)
        n += 1
    # 見本スライドの番号を指す、区分けと目的別スライドショーも外す（残すと PowerPoint が開けない）
    root = prs.part._element
    for el in list(root.iter()):
        tag = etree.QName(el).localname if isinstance(el.tag, str) else ""
        if tag == "sectionLst":
            ext = el.getparent()
            ext.getparent().remove(ext)
        elif tag == "custShowLst":
            el.getparent().remove(el)
    return n


def unique_placeholder_ids(prs):
    """レイアウトの中で番号（idx。省くと 0）が重なる入力欄に、使っていない番号を振る。振った数を返す。
    別のソフトから変換した型では、題と本文の欄がどちらも 0 のことがある。そのまま両方に文字を入れると、
    PowerPoint が「内容に問題がある」として修復を求める。見本スライドを外した後に呼ぶ（古い番号を指すスライドが無い）"""
    fixed = 0
    for layout in all_layouts(prs):
        phs = [ph for el in (layout.element, layout.slide_master.element) for ph in el.iter(qn("p:ph"))]
        used = {int(ph.get("idx", "0")) for ph in phs}
        own = sorted(layout.element.iter(qn("p:ph")), key=lambda ph: ph.get("type") not in ("title", "ctrTitle"))
        seen, n = set(), 1
        for ph in own:  # 題の欄の番号は変えない
            i = int(ph.get("idx", "0"))
            if i not in seen:
                seen.add(i)
                continue
            while n in used:
                n += 1
            ph.set("idx", str(n))
            used.add(n)
            seen.add(n)
            fixed += 1
    return fixed


def art_count(el):
    """入力欄ではない絵・図形・背景の画像の数"""
    tree = el.find(qn("p:cSld") + "/" + qn("p:spTree"))
    n = 0
    for ch in (tree if tree is not None else []):
        if ch.tag in (qn("p:pic"), qn("p:grpSp")):
            n += 1
        elif ch.tag == qn("p:sp") and ch.find(".//" + qn("p:nvPr") + "/" + qn("p:ph")) is None:
            sppr = ch.find(qn("p:spPr"))
            if sppr is not None and (sppr.find(qn("a:solidFill")) is not None or sppr.find(qn("a:gradFill")) is not None or ch.find(qn("p:style")) is not None):
                n += 1
    bg = el.find(qn("p:cSld") + "/" + qn("p:bg"))
    if bg is not None and (bg.find(".//" + qn("a:blip")) is not None or bg.find(".//" + qn("a:gradFill")) is not None):
        n += 1
    return n


def design_only_on_samples(prs, layouts):
    """型の見た目が、レイアウトにもマスターにも無く、見本スライドの上にだけ描かれているか"""
    used = [l for k, l in layouts.items() if k in ("cover", "content", "chapter") and l is not None]
    if any(art_count(l.element) or art_count(l.slide_master.element) for l in used):
        return False
    return any(art_count(s.element) >= 2 or s.element.find(".//" + qn("p:pic")) is not None for s in list(prs.slides)[:2])


# ---- 入力欄 ----
def ph_type(sp):
    ph = sp.element.find(".//" + qn("p:nvPr") + "/" + qn("p:ph"))
    return (ph.get("type") or "obj") if ph is not None else None


def layout_phs(layout, *types):
    return [s for s in layout.placeholders if ph_type(s) in types]


def draws_number(layout):
    """型が、入力欄ではない固定の図形でスライド番号を描いているか（その場合、スライドには何も足さない）"""
    parts = [layout.element]
    if layout.element.get("showMasterSp") not in ("0", "false"):
        parts.append(layout.slide_master.element)
    for el in parts:
        for f in el.iter(qn("a:fld")):
            if f.get("type") != "slidenum":
                continue
            node = f
            while node is not None and node.tag != qn("p:sp"):
                node = node.getparent()
            if node is not None and node.find(".//" + qn("p:nvPr") + "/" + qn("p:ph")) is None:
                return True
    return False


def own_picture_background(slide):
    """ページ自身に指定した背景の画像（型の背景ではなく、build.js がそのページに敷いた絵）"""
    bg = slide.element.find(qn("p:cSld") + "/" + qn("p:bg"))
    return bg if bg is not None and bg.find(".//" + qn("a:blip")) is not None else None


def inches(prs, v):
    return v / prs.slide_width * W_IN


def geom(prs, s):
    """13.333in の幅にそろえた (x, y, w, h)"""
    return tuple(inches(prs, v or 0) for v in (s.left, s.top, s.width, s.height))


def inherited_size(layout, sp):
    """入力欄の文字の大きさ（pt）。レイアウト → マスターの欄 → マスターの文字の書式"""
    def first(el):
        if el is None:
            return None
        for path in (".//" + qn("a:lstStyle") + "/" + qn("a:lvl1pPr") + "/" + qn("a:defRPr"), ".//" + qn("a:r") + "/" + qn("a:rPr")):
            for r in el.findall(path):
                if r.get("sz"):
                    return int(r.get("sz")) / 100
        return None
    t = ph_type(sp)
    got = first(sp.element)
    if got:
        return got
    master = layout.slide_master
    group = "title" if t in ("title", "ctrTitle") else "body"
    for m in master.placeholders:
        mt = ph_type(m)
        if (group == "title" and mt in ("title", "ctrTitle")) or (group == "body" and mt in ("body", "obj")):
            got = first(m.element)
            if got:
                return got
    styles = master.element.find(qn("p:txStyles"))
    if styles is not None:
        d = styles.find(qn("p:%sStyle" % group) if group == "title" else qn("p:bodyStyle"))
        r = d.find(qn("a:lvl1pPr") + "/" + qn("a:defRPr")) if d is not None else None
        if r is not None and r.get("sz"):
            return int(r.get("sz")) / 100
    return 18


def em_width(text):
    return sum(1.0 if unicodedata.east_asian_width(c) in "WFA" else 0.55 for c in text)


def lines_needed(texts, size, width_in):
    usable = max(0.5, width_in - 0.2)
    return sum(max(1, math.ceil(em_width(t) * size / 72 / usable - 0.02)) for t in texts)


def fitted_size(texts, size, w_in, h_in, floor):
    """欄に収まる大きさ。収まるなら None（型の大きさのまま）"""
    s = size
    while s > floor and lines_needed(texts, s, w_in) * s * 1.2 / 72 > h_in + 0.06:
        s -= 1
    return None if s == size else s


def para_runs(shape):
    """文字の図形の段落 → [(文字, rPr)] の並び"""
    out = []
    for p in shape.element.findall(".//" + qn("p:txBody") + "/" + qn("a:p")):
        runs = [(r.findtext(qn("a:t")) or "", r.find(qn("a:rPr"))) for r in p.findall(qn("a:r"))]
        if runs:
            out.append(runs)
    return out


def run_key(rpr):
    if rpr is None:
        return (None, None)
    c = rpr.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
    return (rpr.get("b"), c.get("val") if c is not None else None)


def smaller_size(v):
    """スライドの大きさを変えたときの文字の大きさ（1/100pt）。切り上げると、幅ぎりぎりの箱で折り返しが増えるので、0.5pt 刻みで切り下げる"""
    return int(v // 50 * 50)


def make_paragraphs(paras, keep_all=False, scale=1.0, size=None, ppr=None):
    """部品の段落を、入力欄の段落にする。keep_all でなければ、書式は型に任せ、まわりと違う強調だけ残す"""
    keys = Counter()
    for runs in paras:
        for t, rpr in runs:
            keys[run_key(rpr)] += len(t)
    base = keys.most_common(1)[0][0] if keys else (None, None)
    out = []
    for runs in paras:
        p = etree.Element(qn("a:p"))
        if ppr is not None:
            p.append(copy.deepcopy(ppr))
        for t, rpr in runs:
            r = etree.SubElement(p, qn("a:r"))
            new = etree.SubElement(r, qn("a:rPr"))
            new.set("lang", "ja-JP")
            if keep_all and rpr is not None:
                r.remove(new)
                new = copy.deepcopy(rpr)
                r.insert(0, new)
                if new.get("sz"):
                    new.set("sz", str(smaller_size(int(new.get("sz")) * scale) if scale != 1.0 else int(new.get("sz"))))
            elif rpr is not None:
                b, color = run_key(rpr)
                if b != base[0] and b is not None:
                    new.set("b", b)
                if color != base[1] and color is not None:
                    fill = etree.SubElement(new, qn("a:solidFill"))
                    etree.SubElement(fill, qn("a:srgbClr")).set("val", color)
            if size:
                new.set("sz", str(int(size * 100)))
            etree.SubElement(r, qn("a:t")).text = t
        out.append(p)
    return out


def no_bullet():
    ppr = etree.Element(qn("a:pPr"))
    ppr.set("marL", "0")
    ppr.set("indent", "0")
    etree.SubElement(ppr, qn("a:buNone"))
    return ppr


def add_placeholder(slide, layout_ph, paragraphs, xfrm=None, name=None):
    """レイアウトの欄に対応する入力欄を、スライドに足す。位置は型から引き継ぐ（xfrm を渡すと、そのページだけ動かす）"""
    src_ph = layout_ph.element.find(".//" + qn("p:nvPr") + "/" + qn("p:ph"))
    sp = etree.SubElement(slide.shapes._spTree, qn("p:sp"))
    nv = etree.SubElement(sp, qn("p:nvSpPr"))
    c = etree.SubElement(nv, qn("p:cNvPr"))
    c.set("id", "0")
    c.set("name", name or layout_ph.name)
    etree.SubElement(etree.SubElement(nv, qn("p:cNvSpPr")), qn("a:spLocks")).set("noGrp", "1")
    etree.SubElement(nv, qn("p:nvPr")).append(copy.deepcopy(src_ph))
    sppr = etree.SubElement(sp, qn("p:spPr"))
    if xfrm:
        x = etree.SubElement(sppr, qn("a:xfrm"))
        off, ext = etree.SubElement(x, qn("a:off")), etree.SubElement(x, qn("a:ext"))
        for el, keys, vals in ((off, ("x", "y"), xfrm[:2]), (ext, ("cx", "cy"), xfrm[2:])):
            for k, v in zip(keys, vals):
                el.set(k, str(int(v)))
    body = etree.SubElement(sp, qn("p:txBody"))
    etree.SubElement(body, qn("a:bodyPr"))
    etree.SubElement(body, qn("a:lstStyle"))
    for p in paragraphs:
        body.append(p)


def slide_number_paragraph():
    p = etree.Element(qn("a:p"))
    f = etree.SubElement(p, qn("a:fld"))
    f.set("id", SLDNUM_FIELD)
    f.set("type", "slidenum")
    etree.SubElement(f, qn("a:rPr")).set("lang", "ja-JP")
    etree.SubElement(f, qn("a:t")).text = "‹#›"
    return p


def to_field(el):
    """打ち込みのページ番号を、自動で振り直される番号にする（書式はそのまま）"""
    for r in el.findall(".//" + qn("a:r")):
        t = r.findtext(qn("a:t")) or ""
        if t.strip().isdigit():
            f = etree.Element(qn("a:fld"))
            f.set("id", SLDNUM_FIELD)
            f.set("type", "slidenum")
            for ch in r:
                f.append(copy.deepcopy(ch))
            r.addprevious(f)
            r.getparent().remove(r)


# ---- 図形を写す ----
class Copier:
    def __init__(self, k):
        self.k = k
        self.serial = 0
        self.warn = []

    def rename(self, part):
        """別のファイルから持ち込む部品の名前が、型の中の部品と重ならないようにする"""
        if getattr(part, "_dk_renamed", False):
            return
        part._dk_renamed = True
        self.serial += 1
        d, b = str(part.partname).rsplit("/", 1)
        stem, ext = b.rsplit(".", 1)
        part.partname = PackURI("%s/%s_dk%d.%s" % (d, re.sub(r"\d+$", "", stem), self.serial, ext))
        for rel in part.rels.values():
            if not rel.is_external:
                self.rename(rel.target_part)

    def relink(self, el, src, dst):
        for node in el.iter():
            if not isinstance(node.tag, str):
                continue
            for key, val in list(node.attrib.items()):
                if not key.startswith("{%s}" % R_NS) or val not in src.part.rels:
                    continue
                rel = src.part.rels[val]
                if rel.is_external:
                    new = dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                elif rel.reltype == RT.IMAGE and not str(rel.target_part.partname).lower().endswith(".svg"):
                    _, new = dst.part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
                elif rel.reltype == RT.SLIDE:
                    self.warn.append("ページ内の別のスライドへのリンクは外した")
                    node.getparent().remove(node)
                    break
                else:
                    self.rename(rel.target_part)
                    new = dst.part.relate_to(rel.target_part, rel.reltype)
                node.set(key, new)

    def scale(self, el):
        k = self.k
        if abs(k - 1) < 0.001:
            return
        def mul(node, *keys):
            for key in keys:
                v = node.get(key)
                if v is not None and re.fullmatch(r"-?\d+", v):
                    node.set(key, str(int(round(int(v) * k))))
        for node in el.iter():
            if not isinstance(node.tag, str):
                continue
            name = etree.QName(node).localname
            parent = node.getparent()
            pname = etree.QName(parent).localname if parent is not None else ""
            if pname == "xfrm" and name in ("off", "chOff"):
                mul(node, "x", "y")
            elif pname == "xfrm" and name in ("ext", "chExt"):
                mul(node, "cx", "cy")
            elif name in ("rPr", "defRPr", "endParaRPr"):
                mul(node, "spc")
                if node.get("sz"):
                    node.set("sz", str(smaller_size(int(node.get("sz")) * k)))
            elif name == "ln":
                mul(node, "w")
            elif name == "bodyPr":
                # 書いていない余白は既定の大きさのまま残り、小さいスライドでは折り返しが増えるので、書いてから縮める
                for key, v in (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720)):
                    if node.get(key) is None:
                        node.set(key, str(v))
                mul(node, "lIns", "tIns", "rIns", "bIns")
            elif name == "pPr":
                mul(node, "marL", "indent")
            elif name == "spcPts":
                mul(node, "val")
            elif name == "gridCol":
                mul(node, "w")
            elif name == "tr":
                mul(node, "h")
            elif name == "tcPr":
                mul(node, "marL", "marR", "marT", "marB")
            elif name in ("outerShdw", "innerShdw"):
                mul(node, "blurRad", "dist")

    def copy(self, shape_el, src, dst):
        el = copy.deepcopy(shape_el)
        self.relink(el, src, dst)
        self.scale(el)
        dst.shapes._spTree.append(el)
        return el


def renumber(slide):
    """図形の番号を振り直す（線のつなぎ先も合わせる）"""
    tree = slide.shapes._spTree
    mapping, n = {}, 1
    for c in tree.iter(qn("p:cNvPr")):
        n += 1
        old = c.get("id")
        c.set("id", str(n))
        mapping.setdefault(old, str(n))
    for tag in ("a:stCxn", "a:endCxn"):
        for c in tree.iter(qn(tag)):
            if c.get("id") in mapping:
                c.set("id", mapping[c.get("id")])


# ---- 型の絵と、文字の重なり ----
def ink_box(sh_el, w_slide):
    """文字の図形のうち、字が出る範囲の見積もり (x, y, w, h, 先頭の文字)。13.333in の幅にそろえる。文字が無ければ None"""
    off = sh_el.find(qn("p:spPr") + "/" + qn("a:xfrm") + "/" + qn("a:off"))
    ext = sh_el.find(qn("p:spPr") + "/" + qn("a:xfrm") + "/" + qn("a:ext"))
    body = sh_el.find(qn("p:txBody"))
    if off is None or ext is None or body is None:
        return None
    k = W_IN / w_slide
    x, y, w, h = int(off.get("x")) * k, int(off.get("y")) * k, int(ext.get("cx")) * k, int(ext.get("cy")) * k
    wide, tall, first, align = 0, 0, "", "l"
    for p in body.findall(qn("a:p")):
        text = "".join(t.text or "" for t in p.iter(qn("a:t")))
        sizes = [int(r.get("sz")) / 100 for r in p.iter(qn("a:rPr")) if r.get("sz")]
        size = (max(sizes) if sizes else 18) * W_IN / (w_slide / 914400)  # 幅 13.33in にそろえた大きさ
        line = em_width(text) * size / 72
        rows = max(1, math.ceil(line / max(0.3, w - 0.1) - 0.02))
        wide, tall = max(wide, min(line, w)), tall + rows * size * 1.2 / 72
        if text.strip() and not first:
            first = text.strip()
            ppr = p.find(qn("a:pPr"))
            align = ppr.get("algn", "l") if ppr is not None else "l"
    if not first:
        return None
    bp = body.find(qn("a:bodyPr"))
    anchor = bp.get("anchor", "t") if bp is not None else "t"
    tall = min(tall, h)
    x += {"ctr": (w - wide) / 2, "r": w - wide}.get(align, 0)
    y += {"ctr": (h - tall) / 2, "b": h - tall}.get(anchor, 0)
    return x, y, wide, tall, first


class Decor:
    """テーマを読んだときの背景の画像で、文字の下に型の絵・帯・線があるかを見る（PIL が要る）"""
    def __init__(self, theme_path, master):
        self.images, self.why = {}, None
        if not theme_path:
            self.why = "--theme が無い"
            return
        try:
            from PIL import Image
        except ImportError:
            self.why = "PIL が無い"
            return
        for kind, page in (master or {}).items():
            path = os.path.join(os.path.dirname(os.path.abspath(theme_path)), page.get("background") or "")
            if os.path.isfile(path):
                im = Image.open(path).convert("RGB").resize((666, 375))
                px = im.load()
                lums = sorted(D.lum(px[x, y]) for y in range(110, 280, 3) for x in range(30, 636, 3))
                self.images[kind] = (px, lums[len(lums) // 2])
        if not self.images:
            self.why = "テーマに背景の画像が無い"

    def covered(self, kind, box):
        """字の範囲のうち、地と違う絵が占める割合"""
        if kind not in self.images:
            return 0
        px, base = self.images[kind]
        x, y, w, h = box
        k = 666 / W_IN
        xs = range(max(0, int(x * k)), min(666, int((x + w) * k) + 1))
        ys = range(max(0, int((y + h * 0.1) * k)), min(375, int((y + h * 0.9) * k) + 1))
        pts = [px[i, j] for j in ys for i in xs]
        if not pts:
            return 0
        return sum(1 for p in pts if (max(D.lum(p), base) + 0.05) / (min(D.lum(p), base) + 0.05) > 1.25) / len(pts)


# ---- ページを作る ----
def role_of(name):
    return name if name.startswith("dk:") else None


# 目次のページの部品は 0.8.0 で削除した。dk:agenda の図形は、0.7.0 までに作った資料を移すために読む
def agenda_body(layout):
    return next(iter(sorted(layout_phs(layout, "body", "obj"), key=lambda p: -p.width * p.height)), None)


def kind_of(slide):
    """ページの種類：図形の名前（dk:cover:title など）→ スライドの名前（build.js の d.blank の種類。dk:cover:1 など）の順に見る"""
    names = [s.name for s in slide.shapes]
    for prefix, kind in (("dk:cover:", "cover"), ("dk:chapter:", "chapter"), ("dk:divider:", "chapter"), ("dk:agenda:", "agenda")):
        if any(n.startswith(prefix) for n in names):
            return kind
    m = re.match(r"dk:(cover|chapter|divider):", slide.element.find(qn("p:cSld")).get("name") or "")
    if m:
        return "cover" if m.group(1) == "cover" else "chapter"
    if not any(n not in ("dk:pageno", "dk:footer", "dk:conf") for n in names):
        return "back"  # 文字も図も無いページ（裏表紙・締めの絵）
    return "content"


class Builder:
    def __init__(self, src, prs, layouts, decor):
        self.src, self.prs, self.layouts, self.decor = src, prs, layouts, decor
        self.copier = Copier(prs.slide_width / src.slide_width)
        self.notes = []  # 対応できなかったこと
        self.log = []

    def say(self, page, msg):
        self.notes.append("P.%d %s" % (page, msg))

    def deck_box(self, s):
        k = self.copier.k
        return (s.left * k, s.top * k, s.width * k, s.height * k)

    def fill(self, page, new, layout, ph, shapes, label, floor, plain=False):
        """部品の文字（1つ以上）を、型の欄に入れる。欄の位置が本文に重なるときは、部品の位置にそろえる"""
        paras = [p for s in shapes for p in para_runs(s)]
        texts = ["".join(t for t, _ in runs) for runs in paras]
        x, y, w, h = geom(self.prs, ph)
        size = inherited_size(layout, ph) * W_IN / (self.prs.slide_width / 914400)
        fit = fitted_size(texts, size, w, h, floor)
        if fit:
            fit = fit * (self.prs.slide_width / 914400) / W_IN
            self.say(page, "%sが型の欄の大きさ（%.0fpt）では収まらないので、%.0fpt にした" % (label, inherited_size(layout, ph), fit))
        # plain：本文用の欄を借りる文字（副題・日付・章の番号・結論）には、行頭の記号を付けない
        add_placeholder(new, ph, make_paragraphs(paras, size=fit, ppr=no_bullet() if plain else None))

    def title_and_lead(self, page, new, layout, shapes, keep_place=False):
        used = set()
        title = shapes.get("dk:title")
        lead = shapes.get("dk:lead")
        titles = layout_phs(layout, "title", "ctrTitle")
        tph = titles[0] if titles else None
        if title is not None:
            if tph is None:
                self.say(page, "型「%s」にタイトルの欄が無い。部品の文字をそのまま置いた" % layout.name)
            else:
                x, y, w, h = geom(self.prs, tph)
                low = not keep_place and (y + h > BODY_TOP - 0.2 or y > 1.55)
                if low:
                    self.say(page, "型のタイトルの欄が低く本文に重なるので、部品の位置に動かした")
                    add_placeholder(new, tph, make_paragraphs(para_runs(title[0])), xfrm=self.deck_box(title[0]))
                else:
                    self.fill(page, new, layout, tph, title, "タイトル", 20)
                used.add("dk:title")
        if lead is not None:
            ty = geom(self.prs, tph)[1] if tph is not None else 0
            cands = [p for p in layout_phs(layout, "body", "obj", "subTitle") if geom(self.prs, p)[2] >= 6]
            own = next((p for p in cands if ty <= geom(self.prs, p)[1] < BODY_TOP and geom(self.prs, p)[3] <= 1.3
                        and geom(self.prs, p)[1] + geom(self.prs, p)[3] <= BODY_TOP + 0.1), None)
            big = next((p for p in cands if geom(self.prs, p)[3] >= 2.5), None)
            if own is not None:
                self.fill(page, new, layout, own, lead, "結論", 14, plain=True)
                used.add("dk:lead")
            elif big is not None:
                # 本文用の大きな欄を、結論の位置に縮めて使う（行頭の記号は付けない。大きさと色は部品のまま）
                add_placeholder(new, big, make_paragraphs(para_runs(lead[0]), keep_all=True, scale=self.copier.k, ppr=no_bullet()), xfrm=self.deck_box(lead[0]))
                used.add("dk:lead")
            else:
                self.say(page, "型「%s」に結論を入れる欄が無い。部品の文字をそのまま置いた" % layout.name)
        return used

    def cover(self, page, new, layout, shapes):
        used = {"dk:cover:deco"}
        titles = layout_phs(layout, "title", "ctrTitle")
        if "dk:cover:title" in shapes:
            if titles:
                self.fill(page, new, layout, titles[0], shapes["dk:cover:title"], "表紙の題", 24)
                used.add("dk:cover:title")
            else:
                self.say(page, "型「%s」に表紙の題の欄が無い。部品の文字をそのまま置いた" % layout.name)
        others = sorted(layout_phs(layout, "subTitle", "body", "obj"), key=lambda p: (geom(self.prs, p)[1], geom(self.prs, p)[0]))
        first = [n for n in ("dk:cover:kicker", "dk:cover:sub") if n in shapes]
        last = [n for n in ("dk:cover:date", "dk:cover:affil") if n in shapes]
        groups = []
        if len(others) >= 2:
            groups = [(others[0], first, "副題"), (others[-1], last, "日付")]
        elif others:
            groups = [(others[0], first + last, "副題と日付")]
        elif first + last:
            self.say(page, "型「%s」に副題と日付の欄が無い。部品の文字をそのまま置いた" % layout.name)
        for ph, names, label in groups:
            if names:
                self.fill(page, new, layout, ph, [shapes[n][0] for n in names], label, 12, plain=True)
                used.update(names)
        has_art = any(True for el in (layout.element, layout.slide_master.element) for _ in el.iter(qn("p:pic"), qn("a:blipFill")))
        if has_art:
            used.add("dk:cover:logo")
        return used

    def chapter(self, page, new, layout, shapes):
        pre = "dk:divider:" if any(n.startswith("dk:divider:") for n in shapes) else "dk:chapter:"
        used = set()
        titles = layout_phs(layout, "title", "ctrTitle")
        others = sorted(layout_phs(layout, "body", "obj", "subTitle"), key=lambda p: geom(self.prs, p)[2])
        num, title, sub = (shapes.get(pre + n) for n in ("num", "title", "sub"))
        num_ph = sub_ph = None
        if num and sub and len(others) >= 2:
            num_ph, sub_ph = others[0], others[-1]
        elif sub and others:
            sub_ph = others[-1]
        elif num and others:
            num_ph = others[0]
        if title:
            if titles:
                if num and num_ph is None:
                    paras = para_runs(num[0])[:1]
                    joined = [paras[0] + [("　", paras[0][-1][1])] + para_runs(title[0])[0]] if paras else para_runs(title[0])
                    add_placeholder(new, titles[0], make_paragraphs([[(t, None) for t, _ in joined[0]]]))
                    used.add(pre + "num")
                else:
                    self.fill(page, new, layout, titles[0], title, "章の題", 24)
                used.add(pre + "title")
            else:
                self.say(page, "型「%s」に章の題の欄が無い。部品の文字をそのまま置いた" % layout.name)
        for ph, group, key, label in ((num_ph, num, "num", "章の番号"), (sub_ph, sub, "sub", "章の説明")):
            if ph is not None and group:
                self.fill(page, new, layout, ph, group, label, 12, plain=True)
                used.add(pre + key)
        return used

    def agenda(self, page, new, layout, shapes):
        """目次の型に本文の欄があれば、項目名を段落にして入れる"""
        body = agenda_body(layout)
        names = sorted((n for n in shapes if n.startswith("dk:agenda:name:")), key=lambda n: int(n.rsplit(":", 1)[1]))
        if body is None or not names:
            return set()
        paras = []
        for n in names:
            i = n.rsplit(":", 1)[1]
            runs = [(t, None) for t, _ in para_runs(shapes[n][0])[0]]
            pg = shapes.get("dk:agenda:page:" + i)
            if pg:
                runs.append(("　" + "".join(t for t, _ in para_runs(pg[0])[0]), None))
            paras.append(runs)
        auto = body.element.find(".//" + qn("a:buAutoNum")) is not None
        ppr = None
        if not auto:
            ppr = etree.Element(qn("a:pPr"))
            ppr.set("marL", "514350")
            ppr.set("indent", "-514350")
            etree.SubElement(ppr, qn("a:buFont")).set("typeface", "+mj-lt")
            etree.SubElement(ppr, qn("a:buAutoNum")).set("type", "arabicPeriod")
        add_placeholder(new, body, make_paragraphs(paras, ppr=ppr))
        return {n for n in shapes if n.startswith("dk:agenda:")}

    def check_decor(self, page, layout, new):
        """型の位置に任せた欄は型の設計どおりなので見ない。写した文字と、位置を動かした欄だけを見る"""
        theme_kind = next((k for k in ("content", "cover", "chapter") if self.layouts.get(k) is layout), None)
        if theme_kind is None:
            return  # テーマを読んだときの背景の画像が無いレイアウト（目次・裏表紙の専用の型）
        hit, boxes = [], []  # boxes：先に描いた、塗りのある図形（その上の字は、型の絵に重ならない）
        for el in new.shapes._spTree.iter(qn("p:sp")):
            sppr = el.find(qn("p:spPr"))
            xfrm = sppr.find(qn("a:xfrm")) if sppr is not None else None
            if el.find(".//" + qn("p:nvPr") + "/" + qn("p:ph")) is not None and xfrm is None:
                continue
            name = el.find(".//" + qn("p:cNvPr")).get("name", "")
            if name in ("dk:pageno", "dk:conf") or el.getparent().tag != qn("p:spTree"):
                continue
            got = ink_box(el, self.prs.slide_width)
            if got:
                cx, cy = got[0] + got[2] / 2, got[1] + got[3] / 2
                on_box = any(x <= cx <= x + w and y <= cy <= y + h for x, y, w, h in boxes)
                if sppr.find(qn("a:solidFill")) is None and not on_box and self.decor.covered(theme_kind, got[:4]) > 0.08:
                    hit.append(got[4][:12])
            if xfrm is not None and sppr.find(qn("a:solidFill")) is not None:
                k = W_IN / self.prs.slide_width
                off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
                boxes.append((int(off.get("x")) * k, int(off.get("y")) * k, int(ext.get("cx")) * k, int(ext.get("cy")) * k))
        if hit:
            more = " ほか %d か所" % (len(hit) - 1) if len(hit) > 1 else ""
            self.say(page, "型「%s」の絵・帯・線に文字が重なる（「%s」%s）" % (layout.name, hit[0], more))

    def page(self, page, s):
        kind = kind_of(s)
        layout = self.layouts.get(kind) or self.layouts["content"]
        if kind == "agenda" and agenda_body(layout) is None:
            layout = self.layouts["content"]  # 項目を入れる欄が無い目次の型は使わず、本文の型に部品の目次を置く
        use_agenda = kind == "agenda" and layout is self.layouts.get("agenda")
        if kind == "back" and not self.layouts.get("back"):
            self.say(page, "型に裏表紙のレイアウトが無いので、本文の型にした")
        if kind == "chapter" and not self.layouts.get("chapter"):
            self.say(page, "型に章扉のレイアウトが無いので、本文の型にした")
        if kind == "cover" and not self.layouts.get("cover"):
            self.say(page, "型に表紙のレイアウトが無いので、本文の型にした")
        new = self.prs.slides.add_slide(layout)
        for ph in list(new.placeholders):
            ph.element.getparent().remove(ph.element)
        shapes = {}
        for sh in s.shapes:
            if role_of(sh.name) and sh.has_text_frame:
                shapes.setdefault(sh.name, []).append(sh)
        if kind in ("cover", "chapter") and not any(re.match(r"dk:(cover|chapter|divider):", n) for n in shapes):
            self.say(page, "%sの文字に名前（objectName: dk:%s:title など）が無いので、型の欄に入れず、描いた位置のまま置いた" % ("表紙" if kind == "cover" else "章扉", kind))
        if kind == "cover":
            used = self.cover(page, new, layout, shapes)
        elif kind == "chapter":
            used = self.chapter(page, new, layout, shapes)
        elif kind == "back":
            used = set()
        else:
            used = self.title_and_lead(page, new, layout, shapes, keep_place=use_agenda)
            if use_agenda:
                used |= self.agenda(page, new, layout, shapes)
        bg = own_picture_background(s)
        if bg is not None and not (kind == "back" and self.layouts.get("back")):
            el = copy.deepcopy(bg)
            self.copier.relink(el, s, new)
            new.element.find(qn("p:cSld")).insert(0, el)
        fixed_number = draws_number(layout)
        nums = [] if fixed_number else layout_phs(layout, "sldNum")
        footers = layout_phs(layout, "ftr")
        foot_text = []
        typed_number = False
        for sh in s.shapes:
            name = sh.name
            if name in used:
                continue
            if name == "dk:footer":
                if sh.has_text_frame and sh.text_frame.text.strip():
                    foot_text.append(sh)
                continue
            if name == "dk:pageno":
                typed_number = True
                if nums or fixed_number:
                    continue
                to_field(self.copier.copy(sh.element, s, new))
                continue
            self.copier.copy(sh.element, s, new)
        if nums and (typed_number or kind in ("content", "agenda")):
            add_placeholder(new, nums[0], [slide_number_paragraph()])
        elif typed_number and not fixed_number:
            self.say(page, "型「%s」にスライド番号の欄が無いので、部品の位置に自動の番号を置いた" % layout.name)
        if foot_text:
            if footers:
                add_placeholder(new, footers[0], make_paragraphs([[(t, None) for t, _ in para_runs(foot_text[0])[0]]]))
            else:
                self.say(page, "型「%s」にフッターの欄が無いので、資料名「%s」は出さない" % (layout.name, foot_text[0].text_frame.text.strip()))
        if s.has_notes_slide:
            body = s.notes_slide.notes_text_frame
            if body is not None and body.text.strip():
                new.notes_slide.notes_text_frame.text = body.text
        renumber(new)
        self.check_decor(page, layout, new)
        self.log.append("P.%d %s → 型「%s」" % (page, {"cover": "表紙", "chapter": "章扉", "agenda": "目次", "back": "裏表紙", "content": "本文"}[kind], layout.name))


def main():
    ap = argparse.ArgumentParser(description="build.js で作った資料を、会社のテンプレートのレイアウトの上に作り直す")
    ap.add_argument("deck")
    ap.add_argument("template")
    ap.add_argument("out")
    ap.add_argument("--theme", help="資料を作ったときの theme.json（本文の型が図を置けるかを確かめる）")
    ap.add_argument("--cover")
    ap.add_argument("--chapter")
    ap.add_argument("--content")
    ap.add_argument("--agenda")
    ap.add_argument("--back")
    ap.add_argument("--add-back", action="store_true", help="型に裏表紙のレイアウトがあれば、最後に足す")
    a = ap.parse_args()
    if os.path.abspath(a.out) in (os.path.abspath(a.deck), os.path.abspath(a.template)):
        die("出力に、元の資料やテンプレートと同じ名前は使えない")

    src = Presentation(a.deck)
    prs = open_template(a.template)
    ratio = prs.slide_width / prs.slide_height
    if abs(ratio - 16 / 9) > 0.02:
        die("テンプレートのスライドが %.2f:1（16:9 ではない）。部品の図は 16:9 で作る" % ratio)
    master = {}
    if a.theme:
        with open(a.theme, encoding="utf-8") as f:
            master = json.load(f).get("master") or {}
        if not a.content and master and "content" not in master:
            die("テーマを読んだとき、本文の型の地は図を置けないと判定された（絵や模様がある、または中間の濃さ）。"
                "無地の本文レイアウトがあれば --content <名前> で指定する。無ければ、型へ移さずにそのまま納める")
    layouts = pick_layouts(a.template, prs, a)
    lost = design_only_on_samples(prs, layouts)
    removed = remove_slides(prs)
    renumbered = unique_placeholder_ids(prs)
    # レイアウトを名前で替えた役割は、テーマの背景の画像と合わないので、重なりを見ない
    replaced = [k for k in ("cover", "chapter", "content") if getattr(a, k)]
    decor = Decor(a.theme, {k: v for k, v in master.items() if k not in replaced})
    b = Builder(src, prs, layouts, decor)
    if lost:
        b.notes.append("テンプレートの飾り（絵・帯）が、レイアウトではなく見本スライドの上に描かれている。移した資料には出ない。"
                       "飾りをスライドマスターかレイアウトに移したテンプレートで作り直すか、型へ移さずに納める")
    for i, s in enumerate(src.slides, 1):
        b.page(i, s)
    if a.add_back:
        if layouts.get("back"):
            new = prs.slides.add_slide(layouts["back"])
            for ph in list(new.placeholders):
                ph.element.getparent().remove(ph.element)
            b.log.append("最後に裏表紙（型「%s」）を足した" % layouts["back"].name)
        else:
            b.notes.append("型に裏表紙のレイアウトが無いので、足していない")
    prs.save(a.out)

    print("テンプレートの見本スライド %d 枚を外し、%d ページを型の上に作った: %s" % (removed, len(src.slides), os.path.abspath(a.out)))
    for line in b.log:
        print("  " + line)
    if renumbered:
        print("型の入力欄の番号が重なっていたので、出力の中で %d か所を振り直した（型のファイルは書き換えない）" % renumbered)
    notes = list(dict.fromkeys(b.notes + b.copier.warn))
    print("型のとおりにできなかったこと: %d 件" % len(notes))
    for n in notes:
        print("  " + n)
    if decor.why:
        print("型の絵と文字の重なりは確かめていない（%s）。画像にして確かめる" % decor.why)
    elif replaced:
        print("レイアウトを名前で指定したページ（--%s）の、型の絵と文字の重なりは確かめていない。画像にして確かめる" % "・--".join(replaced))


if __name__ == "__main__":
    main()
