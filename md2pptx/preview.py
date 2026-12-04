"""生成したプレゼンテーションから、画面で描くための図形情報を取り出す。

ブラウザ側（docs/preview.js）はこの情報だけでスライドを描く。
実際に出力する .pptx をそのまま読むので、プレビューとダウンロード結果がずれない。
座標・大きさはインチ、文字サイズはポイント。
"""
from __future__ import annotations

import base64

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

EMU = 914400

SCHEME = {  # テンプレートで使う主なスキーム色（テーマの値）
    "dk1": "000000", "tx1": "000000", "lt1": "FFFFFF", "bg1": "FFFFFF",
    "dk2": "44546A", "tx2": "44546A", "lt2": "E7E6E6", "bg2": "E7E6E6",
}


def _in(v):
    return None if v is None else v / EMU


def _color(el):
    """a:solidFill などの中の色を 'RRGGBB' で返す。"""
    if el is None:
        return None
    c = el.find(qn("a:srgbClr"))
    if c is not None:
        return c.get("val")
    c = el.find(qn("a:schemeClr"))
    if c is not None:
        return SCHEME.get(c.get("val"), "000000")
    return None


class Styles:
    """プレースホルダーの文字書式を、スライド → レイアウト → マスターの順にたどって解決する。"""

    def __init__(self, prs):
        self.prs = prs
        self.master = prs.slide_master
        self._colors(prs)

    def _colors(self, prs):
        theme = None
        for rel in self.master.part.rels.values():
            if rel.reltype.endswith("/theme"):
                theme = etree.fromstring(rel.target_part.blob)
        if theme is None:
            return
        scheme = theme.find(".//" + qn("a:clrScheme"))
        if scheme is None:
            return
        for child in scheme:
            name = etree.QName(child).localname
            sys_ = child.find(qn("a:sysClr"))
            rgb = child.find(qn("a:srgbClr"))
            val = (rgb.get("val") if rgb is not None else (sys_.get("lastClr") if sys_ is not None else None))
            if val:
                SCHEME[name] = val
        SCHEME["tx1"], SCHEME["bg1"] = SCHEME.get("dk1", "000000"), SCHEME.get("lt1", "FFFFFF")
        SCHEME["tx2"], SCHEME["bg2"] = SCHEME.get("dk2", "44546A"), SCHEME.get("lt2", "E7E6E6")

    def chain(self, shape):
        """書式を探す要素の並び（優先順）。"""
        out = []
        el = shape._element
        out.append(el)
        if not shape.is_placeholder:
            return out
        ph = shape.placeholder_format
        ptype = el.find(".//" + qn("p:ph")).get("type", "body")
        idx = ph.idx
        layout = shape.part.slide_layout

        def find_in(tree):
            for sp in tree.iter(qn("p:sp")):
                p2 = sp.find(".//" + qn("p:ph"))
                if p2 is None:
                    continue
                t2 = p2.get("type", "body")
                if t2 == ptype or (ptype == "ctrTitle" and t2 == "title") or \
                        (ptype == "subTitle" and t2 == "body") or (idx not in (None, 4294967295) and p2.get("idx") == str(idx)):
                    return sp
            return None

        for tree in (layout._element, self.master._element):
            sp = find_in(tree)
            if sp is not None:
                out.append(sp)
        txs = self.master._element.find(qn("p:txStyles"))
        if txs is not None:
            key = "titleStyle" if ptype in ("title", "ctrTitle") else ("bodyStyle" if ptype in ("body", "subTitle", "obj") else "otherStyle")
            st = txs.find(qn("p:" + key))
            if st is not None:
                out.append(st)
        return out

    @staticmethod
    def _lvl(el, level):
        """要素の中の lvlNpPr を探す（lstStyle / txStyles）。"""
        tag = qn(f"a:lvl{level + 1}pPr")
        if el.tag in (qn("p:titleStyle"), qn("p:bodyStyle"), qn("p:otherStyle")):
            return el.find(tag)
        lst = el.find(".//" + qn("a:lstStyle"))
        return lst.find(tag) if lst is not None else None

    def para_default(self, chain, level, attr):
        for el in chain:
            lv = self._lvl(el, level)
            if lv is None:
                continue
            if attr in ("algn",) and lv.get(attr):
                return lv.get(attr)
            d = lv.find(qn("a:defRPr"))
            if d is None:
                continue
            if attr == "sz" and d.get("sz"):
                return int(d.get("sz")) / 100
            if attr == "color":
                c = _color(d.find(qn("a:solidFill")))
                if c:
                    return c
            if attr in ("b", "i") and d.get(attr):
                return d.get(attr) in ("1", "true")
        return None

    def body_default(self, chain, attr):
        for el in chain:
            bp = el.find(".//" + qn("a:bodyPr"))
            if bp is not None and bp.get(attr):
                return bp.get(attr)
        return None

    def autofit_scale(self, chain):
        for el in chain:
            bp = el.find(".//" + qn("a:bodyPr"))
            if bp is None:
                continue
            na = bp.find(qn("a:normAutofit"))
            if na is not None:
                return int(na.get("fontScale", "100000")) / 100000
        return 1.0


def _paragraphs(txBody, chain, styles, default_size=18, scale=1.0):
    paras = []
    for p in txBody.findall(qn("a:p")):
        pPr = p.find(qn("a:pPr"))
        level = int(pPr.get("lvl", "0")) if pPr is not None else 0
        algn = (pPr.get("algn") if pPr is not None else None) or styles.para_default(chain, level, "algn") or "l"
        bullet = None
        marL = indent = 0.0
        if pPr is not None:
            if pPr.find(qn("a:buChar")) is not None:
                bullet = pPr.find(qn("a:buChar")).get("char", "•")
            elif pPr.find(qn("a:buAutoNum")) is not None:
                bullet = "#"
            marL = int(pPr.get("marL", "0")) / EMU
            indent = int(pPr.get("indent", "0")) / EMU
        dsize = styles.para_default(chain, level, "sz") or default_size
        dcolor = styles.para_default(chain, level, "color") or "000000"
        dbold = styles.para_default(chain, level, "b") or False
        runs = []
        for child in p:
            tag = etree.QName(child).localname
            if tag in ("r", "fld"):
                rPr = child.find(qn("a:rPr"))
                t = child.find(qn("a:t"))
                text = t.text if t is not None and t.text else ""
                sz = dsize
                color = dcolor
                b, i, u, font = dbold, False, False, None
                if rPr is not None:
                    if rPr.get("sz"):
                        sz = int(rPr.get("sz")) / 100
                    b = rPr.get("b", "1" if dbold else "0") in ("1", "true")
                    i = rPr.get("i") in ("1", "true")
                    u = rPr.get("u") not in (None, "none")
                    c = _color(rPr.find(qn("a:solidFill")))
                    if c:
                        color = c
                    lat = rPr.find(qn("a:latin"))
                    if lat is not None and lat.get("typeface", "").lower().startswith("consolas"):
                        font = "mono"
                run = {"t": text, "sz": round(sz * scale, 2), "b": b, "i": i, "u": u, "c": color, "f": font}
                if rPr is not None and rPr.get("baseline") not in (None, "0"):
                    run["bl"] = int(rPr.get("baseline")) / 1000  # 上付き +30、下付き −25 など（%）
                runs.append(run)
            elif tag == "br":
                runs.append({"br": True})
        if not runs:
            end = p.find(qn("a:endParaRPr"))
            sz = int(end.get("sz")) / 100 if end is not None and end.get("sz") else dsize
            runs.append({"t": "", "sz": round(sz * scale, 2), "b": False, "i": False, "u": False, "c": dcolor, "f": None})
        paras.append({"runs": runs, "align": algn, "level": level, "bullet": bullet, "marL": marL, "indent": indent})
    # 番号付きの箇条書きに番号を振る
    n = 0
    for para in paras:
        if para["bullet"] == "#":
            n += 1
            para["bullet"] = f"{n}."
        elif para["bullet"] is None:
            n = 0
    return paras


def _line(spPr):
    ln = spPr.find(qn("a:ln")) if spPr is not None else None
    if ln is None or ln.find(qn("a:noFill")) is not None:
        return None
    return {"c": _color(ln.find(qn("a:solidFill"))) or "000000", "w": int(ln.get("w", "12700")) / 12700}


def _fill(spPr):
    if spPr is None or spPr.find(qn("a:noFill")) is not None:
        return None
    return _color(spPr.find(qn("a:solidFill")))


def _text_shape(shape, styles, kind="text"):
    el = shape._element
    chain = styles.chain(shape)
    spPr = el.find(qn("p:spPr"))
    geom = spPr.find(qn("a:prstGeom")) if spPr is not None else None
    txBody = el.find(qn("p:txBody"))
    bp = txBody.find(qn("a:bodyPr")) if txBody is not None else None

    def ins(name, default):
        v = bp.get(name) if bp is not None else None
        v = v or styles.body_default(chain[1:], name)
        return int(v) / EMU if v else default

    item = {
        "kind": kind,
        "x": _in(shape.left), "y": _in(shape.top), "w": _in(shape.width), "h": _in(shape.height),
        "geom": geom.get("prst") if geom is not None else "rect",
        "fill": _fill(spPr), "line": _line(spPr),
        "anchor": (bp.get("anchor") if bp is not None and bp.get("anchor") else styles.body_default(chain[1:], "anchor")) or "t",
        "wrap": (bp.get("wrap") if bp is not None else None) != "none",
        "ins": [ins("lIns", 0.1), ins("tIns", 0.05), ins("rIns", 0.1), ins("bIns", 0.05)],
        "paras": _paragraphs(txBody, chain, styles, scale=styles.autofit_scale(chain)) if txBody is not None else [],
    }
    return item


def _table(shape, styles):
    tbl = shape._element.find(".//" + qn("a:tbl"))
    cols = [int(g.get("w")) / EMU for g in tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol"))]
    rows = []
    for tr in tbl.findall(qn("a:tr")):
        cells = []
        for tc in tr.findall(qn("a:tc")):
            tcPr = tc.find(qn("a:tcPr"))
            borders = {}
            if tcPr is not None:
                for side, tag in (("l", "lnL"), ("r", "lnR"), ("t", "lnT"), ("b", "lnB")):
                    ln = tcPr.find(qn("a:" + tag))
                    if ln is not None and ln.find(qn("a:noFill")) is None:
                        borders[side] = {"c": _color(ln.find(qn("a:solidFill"))) or "000000",
                                         "w": int(ln.get("w", "12700")) / 12700}

            def mar(name, default):
                v = tcPr.get(name) if tcPr is not None else None
                return int(v) / EMU if v else default

            cells.append({
                "rowSpan": int(tc.get("rowSpan", "1")), "gridSpan": int(tc.get("gridSpan", "1")),
                "vMerge": tc.get("vMerge") in ("1", "true"), "hMerge": tc.get("hMerge") in ("1", "true"),
                "fill": _color(tcPr.find(qn("a:solidFill"))) if tcPr is not None else None,
                "anchor": (tcPr.get("anchor") if tcPr is not None else None) or "t",
                "mar": [mar("marL", 0.1), mar("marT", 0.05), mar("marR", 0.1), mar("marB", 0.05)],
                "borders": borders,
                "paras": _paragraphs(tc.find(qn("a:txBody")), [], styles),
            })
        rows.append({"h": int(tr.get("h")) / EMU, "cells": cells})
    return {"kind": "table", "x": _in(shape.left), "y": _in(shape.top), "cols": cols, "rows": rows}


def _connector(shape):
    el = shape._element
    spPr = el.find(qn("p:spPr"))
    ln = spPr.find(qn("a:ln"))
    tail = ln.find(qn("a:tailEnd")) if ln is not None else None
    head = ln.find(qn("a:headEnd")) if ln is not None else None
    line = _line(spPr) or {"c": "000000", "w": 1}
    return {
        "kind": "line",
        "x1": _in(shape.begin_x), "y1": _in(shape.begin_y), "x2": _in(shape.end_x), "y2": _in(shape.end_y),
        "c": line["c"], "w": line["w"],
        "tail": tail is not None and tail.get("type", "none") != "none",
        "head": head is not None and head.get("type", "none") != "none",
    }


MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _alternate(el, slide, styles):
    """mc:AlternateContent（PowerPoint の数式など）は、代わりの図形（Fallback）で描く。"""
    from pptx.shapes.autoshape import Shape
    sp = el.find(f"{{{MC_NS}}}Fallback/" + qn("p:sp"))
    if sp is None:
        raise ValueError("代わりの図形がありません")
    blip = sp.find(".//" + qn("a:blip"))
    shape = Shape(sp, slide.shapes)
    if blip is not None:
        part = slide.part.related_part(blip.get(qn("r:embed")))
        return {
            "kind": "image", "x": _in(shape.left), "y": _in(shape.top), "w": _in(shape.width),
            "h": _in(shape.height), "mime": part.content_type,
            "data": base64.b64encode(part.blob).decode("ascii"),
            "alt": sp.find(".//" + qn("p:cNvPr")).get("descr", ""),
        }
    return _text_shape(shape, styles)


def _picture(shape):
    img = shape.image
    return {
        "kind": "image", "x": _in(shape.left), "y": _in(shape.top), "w": _in(shape.width), "h": _in(shape.height),
        "mime": img.content_type, "data": base64.b64encode(img.blob).decode("ascii"),
        "alt": shape._element.nvPicPr.cNvPr.get("descr", ""),
    }


def describe(prs) -> dict:
    """プレゼンテーション全体を、描画用の辞書にする。"""
    styles = Styles(prs)
    slides = []
    for slide in prs.slides:
        items = []
        by_el = {id(sh._element): sh for sh in slide.shapes}
        for el in slide.shapes._spTree.iterchildren():
            if el.tag == f"{{{MC_NS}}}AlternateContent":
                try:
                    items.append(_alternate(el, slide, styles))
                except Exception as e:  # noqa: BLE001
                    items.append({"kind": "error", "text": f"数式: {e}"})
                continue
            shape = by_el.get(id(el))
            if shape is None:
                continue
            st = shape.shape_type
            try:
                if st == MSO_SHAPE_TYPE.TABLE:
                    items.append(_table(shape, styles))
                elif st == MSO_SHAPE_TYPE.PICTURE:
                    items.append(_picture(shape))
                elif shape._element.tag == qn("p:cxnSp"):
                    items.append(_connector(shape))
                elif shape._element.tag == qn("p:sp"):
                    if shape.left is None:
                        continue
                    items.append(_text_shape(shape, styles))
            except Exception as e:  # noqa: BLE001 - 1 つ描けなくてもプレビュー全体は出す
                items.append({"kind": "error", "text": f"{shape.name}: {e}"})
        slides.append(items)
    return {"w": prs.slide_width / EMU, "h": prs.slide_height / EMU, "slides": slides}
