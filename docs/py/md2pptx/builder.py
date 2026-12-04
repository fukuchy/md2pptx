"""テンプレート（進捗報告.pptx）の図形を複製して Markdown からスライドを組み立てる。

テンプレートの各スライドから「部品」（タイトル、ページ番号、本文、進捗表、
進捗バー、スケジュール表、矢印、マイルストーン三角形、今日の赤線…）を
取り出して複製するため、フォント・色・線の太さなどはテンプレートと同じになる。
"""
from __future__ import annotations

import calendar
import copy
import datetime as dt
import io
import os
import re
import unicodedata

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

from .parser import Block, Deck, Slide, TextItem, is_progress_table, parse, parse_pct, progress_column
from .parser import math_mode
from .texmath import to_omml, to_runs, UnsupportedTeX

EMU = 914400
HERE = os.path.dirname(os.path.abspath(__file__))
_TEMPLATES = os.path.join(os.path.dirname(HERE), "templates")
# 手元に元の進捗報告（default.pptx、非公開）があればそれを、なければ公開用（public.pptx）を使う
DEFAULT_TEMPLATE = next(
    (os.path.join(_TEMPLATES, n) for n in ("default.pptx", "public.pptx") if os.path.exists(os.path.join(_TEMPLATES, n))),
    os.path.join(_TEMPLATES, "public.pptx"))

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"

# 本文エリア（インチ）: タイトルの下からページ番号の上まで
CONTENT_X, CONTENT_Y, CONTENT_W, CONTENT_BOTTOM = 0.45, 1.25, 12.45, 6.9
MATH_EM = 1.15    # 数式画像の 1em（本文の文字サイズに対する倍率。MathJax の字は小ぶりなので少し大きく）
MATH_GAP = 0.15   # 数式ブロックの上下の間
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
P_NS_URI = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS_URI = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS_URI = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _xml_escape(t: str) -> str:
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def emu(inch: float) -> int:
    return int(round(inch * EMU))


# ---------------------------------------------------------------- 文字幅の見積り
def text_width_in(text: str, pt: float) -> float:
    w = 0.0
    for ch in text:
        w += 1.0 if unicodedata.east_asian_width(ch) in ("W", "F", "A") else 0.56
    return w * pt / 72.0


def wrapped_lines(text: str, pt: float, width_in: float) -> int:
    if width_in <= 0:
        return 1
    return max(1, -(-int(text_width_in(text, pt) * 100) // int(width_in * 100)))


CELL_PAD = 0.2 + 0.12  # セルの左右余白（0.1in ずつ）＋ 見積もり誤差のゆとり
TEXT_SLACK = 1.08      # 文字幅の見積もりに掛けるゆとり（太字・フォント差）
MIN_FONT_TABLE = 12    # 表の文字をここまで縮めても収まらなければ、折り返しを許す


def cell_width(text: str, pt: float) -> float:
    """セルの文字を折り返さずに入れるのに必要な列幅（インチ）。<br> の行ごとに測る。"""
    lines = plain(text).split("\n")
    return max(text_width_in(ln, pt) for ln in lines) * TEXT_SLACK + CELL_PAD


def cell_lines(text: str, pt: float, width_in: float) -> int:
    return sum(wrapped_lines(ln, pt, width_in - CELL_PAD) for ln in plain(text).split("\n"))


# ---------------------------------------------------------------- インライン書式
INLINE_RE = re.compile(r"(\*\*(.+?)\*\*|__(.+?)__|`([^`]+)`|\*(?!\s)(.+?)\*|\[([^\]]+)\]\(([^)]+)\)"
                       r"|(?<!\\)\$(?=\S)([^$\n]+?)(?<=\S)(?<!\\)\$(?!\d))")


BR_RE = re.compile(r"\s*<br\s*/?>\s*", re.I)


def inline_runs(text: str):
    """'**太字** と `code`' -> [(text, {"b":True}), ...]。<br> は ("\\n", {})（段落内の改行）になる"""
    runs = []
    for k, seg in enumerate(BR_RE.split(text)):
        if k:
            runs.append(("\n", {}))
        runs += _inline_segment(seg)
    return runs or [("", {})]


def _inline_segment(text: str):
    runs = []
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            runs.append((text[pos:m.start()], {}))
        if m.group(2) or m.group(3):
            runs.append((m.group(2) or m.group(3), {"b": True}))
        elif m.group(4):
            runs.append((m.group(4), {"code": True}))
        elif m.group(5):
            runs.append((m.group(5), {"i": True}))
        elif m.group(6):
            runs.append((m.group(6), {"link": m.group(7)}))
        elif m.group(8):
            runs += to_runs(m.group(8))  # 文中の数式は、上付き・下付きなどを使った文字にする
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], {}))
    return [(t.replace("\\$", "$"), st) for t, st in runs]


def plain(text: str) -> str:
    return "".join(t for t, _ in inline_runs(text))


# ---------------------------------------------------------------- XML ヘルパ
def _set_font(rPr, typeface):
    for tag in ("latin",):
        el = rPr.find(qn(f"a:{tag}"))
        if el is None:
            el = etree.SubElement(rPr, qn(f"a:{tag}"))
            # latin は ea/cs/sym より前に置く
            for later in ("ea", "cs", "sym", "hlinkClick"):
                ref = rPr.find(qn(f"a:{later}"))
                if ref is not None:
                    ref.addprevious(el)
                    break
        el.set("typeface", typeface)


def set_text(container, paragraphs, size_pt=None, color=None):
    """txBody（または a:tc の txBody）の段落を差し替える。

    paragraphs: [{"text": str, "level": int, "bullet": None|"bullet"|"number"|"none", "align": ...}]
    書式（フォントなど）は既存の最初の段落・ランから引き継ぐ。
    """
    txBody = container if container.tag == qn("p:txBody") or container.tag == qn("a:txBody") \
        else container.find(qn("p:txBody"))
    if txBody is None:
        txBody = container.find(qn("a:txBody"))
    ps = txBody.findall(qn("a:p"))
    proto_p = ps[0]
    proto_pPr = proto_p.find(qn("a:pPr"))
    r0 = txBody.find(".//" + qn("a:r") + "/" + qn("a:rPr"))
    if r0 is None:
        r0 = proto_p.find(qn("a:endParaRPr"))
    proto_rPr = copy.deepcopy(r0) if r0 is not None else etree.Element(qn("a:rPr"))
    proto_rPr.tag = qn("a:rPr")
    for k in ("dirty", "smtClean", "err"):
        proto_rPr.attrib.pop(k, None)
    end = proto_p.find(qn("a:endParaRPr"))
    for p in ps:
        txBody.remove(p)

    for para in paragraphs:
        p = etree.SubElement(txBody, qn("a:p"))
        pPr = copy.deepcopy(proto_pPr) if proto_pPr is not None else etree.Element(qn("a:pPr"))
        lvl = para.get("level", 0)
        if lvl:
            pPr.set("lvl", str(lvl))
        elif "lvl" in pPr.attrib:
            pPr.set("lvl", "0")
        if para.get("align"):
            pPr.set("algn", para["align"])
        bullet = para.get("bullet")
        if bullet is not None:
            for t in ("buNone", "buChar", "buAutoNum"):
                for el in pPr.findall(qn(f"a:{t}")):
                    pPr.remove(el)
            if bullet == "none":
                pPr.set("marL", "0")
                pPr.set("indent", "0")
                etree.SubElement(pPr, qn("a:buNone"))
            else:
                mar = 342900 + 457200 * lvl
                etree.SubElement(pPr, qn("a:buSzPct"), val="100000")
                pPr.set("marL", str(mar))
                pPr.set("indent", "-342900")
                if bullet == "number":
                    etree.SubElement(pPr, qn("a:buAutoNum"), type="arabicPeriod")
                else:
                    etree.SubElement(pPr, qn("a:buChar"), char="•" if lvl % 2 == 0 else "–")
        if len(pPr) or pPr.attrib:
            p.append(pPr)
        runs = para.get("runs") or inline_runs(para.get("text", ""))
        for text, st in runs:
            if text == "\n":
                br = etree.SubElement(p, qn("a:br"))
                br.append(copy.deepcopy(proto_rPr))
                continue
            r = etree.SubElement(p, qn("a:r"))
            rPr = copy.deepcopy(proto_rPr)
            sz = para.get("size", size_pt)
            if sz:
                rPr.set("sz", str(int(sz * 100)))
            if st.get("b"):
                rPr.set("b", "1")
            if st.get("i"):
                rPr.set("i", "1")
            if st.get("bl"):
                rPr.set("baseline", str(st["bl"]))
            if st.get("code"):
                _set_font(rPr, "Consolas")
            if color or st.get("link"):
                for f in rPr.findall(qn("a:solidFill")):
                    rPr.remove(f)
                fill = etree.Element(qn("a:solidFill"))
                etree.SubElement(fill, qn("a:srgbClr"), val=color or "0563C1")
                rPr.insert(0, fill) if not len(rPr) or rPr[0].tag != qn("a:ln") else rPr[0].addnext(fill)
            if st.get("link"):
                rPr.set("u", "sng")
            r.append(rPr)
            t = etree.SubElement(r, qn("a:t"))
            t.text = text
        if end is not None:
            e = copy.deepcopy(end)
            if para.get("size", size_pt):
                e.set("sz", str(int(para.get("size", size_pt) * 100)))
            p.append(e)


def set_xfrm(el, x, y, w, h, flip=False):
    """x, y, w, h はインチ。"""
    spPr = el.find(qn("p:spPr"))
    if spPr is None:  # graphicFrame
        xfrm = el.find(qn("p:xfrm"))
    else:
        xfrm = spPr.find(qn("a:xfrm"))
        if xfrm is None:
            xfrm = etree.Element(qn("a:xfrm"))
            spPr.insert(0, xfrm)
    for k in list(xfrm.attrib):
        if k in ("flipH", "flipV"):
            del xfrm.attrib[k]
    off = xfrm.find(qn("a:off"))
    ext = xfrm.find(qn("a:ext"))
    if off is None:
        off = etree.SubElement(xfrm, qn("a:off"))
    if ext is None:
        ext = etree.SubElement(xfrm, qn("a:ext"))
    off.set("x", str(emu(x)))
    off.set("y", str(emu(y)))
    ext.set("cx", str(max(0, emu(w))))
    ext.set("cy", str(max(0, emu(h))))


def strip_ext(el):
    """複製時に重複してはいけない creationId / rowId / colId を外す。"""
    for ext in el.iter(qn("a:extLst")):
        parent = ext.getparent()
        if parent is not None and parent.tag in (qn("p:cNvPr"), qn("a:tr"), qn("a:gridCol")):
            parent.remove(ext)
    return el


# PowerPoint の「フォントサイズの縮小」ボタンと同じ段階
FONT_STEPS = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72]
# 長期スケジュールのタスク名・マイルストーンを、テンプレートより何段階小さくするか（月見出しは変えない）
SCHEDULE_FONT_STEPS_DOWN = 2


def step_down(size, steps):
    """size から PowerPoint の段階で steps 段小さいサイズを返す。"""
    smaller = [f for f in FONT_STEPS if f < size]
    if not smaller:
        return size
    return smaller[-min(steps, len(smaller))] if steps > 0 else size


BORDER_W = 12700        # 1pt
BORDER_COLOR = "000000"


TABLE_LINE = 1.2  # 表の文字 1 行の高さ（文字サイズの倍率）。preview.js の表と同じ値


def _row_min_height(tr) -> float:
    """行 tr の文字が収まる最小の高さ（インチ）。PowerPoint はこれより低い行を自動で広げる。"""
    need = 0.0
    for tc in tr.findall(qn("a:tc")):
        if tc.get("vMerge") or int(tc.get("rowSpan", "1")) > 1:
            continue
        tcPr = tc.find(qn("a:tcPr"))
        mar = 0.0
        for k in ("marT", "marB"):
            v = tcPr.get(k) if tcPr is not None else None
            mar += int(v if v is not None else 45720) / EMU
        text_h = 0.0
        for p in tc.iter(qn("a:p")):
            sizes = [int(e.get("sz")) / 100 for e in p if e.get("sz")]
            sizes += [int(e.get("sz")) / 100 for r in p for e in r if e.tag == qn("a:rPr") and e.get("sz")]
            text_h += max(sizes or [18]) * TABLE_LINE / 72
        need = max(need, text_h + mar)
    return need


def _progress_widths(grid, total, need_name, need_remark, min_prog):
    """進捗表の列幅 [タスク, 進捗度, 備考]。文字が折り返さない配分がなければ None。

    足りている列はテンプレートの幅のまま。足りない列は進捗度の列（min_prog まで）や
    余裕のある列から幅を借りる。余った幅は備考の列に回す。
    """
    g0, g1, g2 = grid
    if total >= sum(grid) - 1e-6 and need_name <= g0 and need_remark <= g2:
        extra = total - sum(grid)
        return [g0 + extra, g1, g2] if extra > 1e-6 else list(grid)
    name_w = max(need_name, min(g0, total - need_remark - min_prog))
    prog_w = max(min_prog, min(g1, total - name_w - need_remark))
    rem_w = total - name_w - prog_w
    if rem_w < need_remark - 1e-6:
        return None
    return [name_w, prog_w, rem_w]


def add_borders(frame):
    """表の全セルに枠線を明示的に書く。

    テンプレートの表スタイルには枠線の定義がなく、PowerPoint 以外
    （Keynote・Google スライド・プレビュー）では枠が消えるため。
    """
    for tc in frame.iter(qn("a:tc")):
        tcPr = tc.find(qn("a:tcPr"))
        if tcPr is None:
            tcPr = etree.SubElement(tc, qn("a:tcPr"))
        for tag in ("lnL", "lnR", "lnT", "lnB"):
            for old in tcPr.findall(qn(f"a:{tag}")):
                tcPr.remove(old)
        for k, tag in enumerate(("lnL", "lnR", "lnT", "lnB")):
            ln = etree.Element(qn(f"a:{tag}"), w=str(BORDER_W), cap="flat", cmpd="sng", algn="ctr")
            fill = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(fill, qn("a:srgbClr"), val=BORDER_COLOR)
            etree.SubElement(ln, qn("a:prstDash"), val="solid")
            etree.SubElement(ln, qn("a:round"))
            etree.SubElement(ln, qn("a:headEnd"), type="none", w="med", len="med")
            etree.SubElement(ln, qn("a:tailEnd"), type="none", w="med", len="med")
            tcPr.insert(k, ln)


def set_fill(sp, hex_color):
    spPr = sp.find(qn("p:spPr"))
    f = spPr.find(qn("a:solidFill"))
    f.clear()
    etree.SubElement(f, qn("a:srgbClr"), val=hex_color)


# ---------------------------------------------------------------- テンプレート部品
class Parts:
    def __init__(self, prs):
        self.layout_title = None
        self.layout_content = None
        slides = list(prs.slides)
        for s in slides:
            tree = s.shapes._spTree
            xml = etree.tostring(tree, encoding="unicode")
            if s.slide_layout.name.upper().startswith("TITLE") and "ctrTitle" in xml and self.layout_title is None:
                self.layout_title = s.slide_layout
                self.cover_title = self._find(tree, lambda e: self._ph(e) == "ctrTitle")
                self.cover_sub = self._find(tree, lambda e: self._ph(e) == "subTitle")
            body = self._find(tree, lambda e: self._ph(e) == "body" and "<a:t>" in self._s(e))
            if body is not None and getattr(self, "body", None) is None:
                self.layout_content = s.slide_layout
                self.title = self._find(tree, lambda e: self._ph(e) == "title")
                self.sldnum = self._find(tree, lambda e: self._ph(e) == "sldNum")
                self.body = body
            if "rowSpan" in xml and "0070C0" in xml and not hasattr(self, "prog_table"):
                self.prog_table = self._find(tree, lambda e: e.tag == qn("p:graphicFrame"))
                self.prog_box = self._find(tree, lambda e: 'prst="roundRect"' in self._s(e))
                self.bar = self._find(tree, lambda e: e.tag == qn("p:sp") and 'val="0070C0"' in self._s(e))
                self.pct_label = self._find(
                    tree, lambda e: e.tag == qn("p:sp") and 'txBox="1"' in self._s(e) and "%</a:t>" in self._s(e))
            if "FF0000" in xml and "straightConnector1" in xml and not hasattr(self, "sched_table"):
                self.sched_table = self._find(tree, lambda e: e.tag == qn("p:graphicFrame"))
                self.arrow = self._find(tree, lambda e: 'prst="straightConnector1"' in self._s(e))
                self.today = self._find(tree, lambda e: e.tag == qn("p:cxnSp") and "FF0000" in self._s(e))
                self.triangle = self._find(tree, lambda e: 'prst="triangle"' in self._s(e))
                self.task_label = self._find(
                    tree, lambda e: e.tag == qn("p:sp") and 'txBox="1"' in self._s(e) and "<a:br>" not in self._s(e)
                    and "<p:ph" not in self._s(e))
        missing = [k for k in ("layout_title", "title", "body", "prog_table", "sched_table") if getattr(self, k, None) is None]
        if missing:
            raise ValueError("テンプレートから部品を見つけられませんでした: " + ", ".join(missing))

    @staticmethod
    def _s(e):
        return etree.tostring(e, encoding="unicode")

    @staticmethod
    def _ph(e):
        ph = e.find(".//" + qn("p:nvPr") + "/" + qn("p:ph"))
        if ph is None:
            return None
        return ph.get("type", "obj")

    @staticmethod
    def _find(tree, pred):
        for e in tree:
            if e.tag in (qn("p:sp"), qn("p:cxnSp"), qn("p:graphicFrame"), qn("p:pic")) and pred(e):
                return copy.deepcopy(e)
        return None

    def get(self, name):
        return strip_ext(copy.deepcopy(getattr(self, name)))


# ---------------------------------------------------------------- 日付
def reiwa(d: dt.date) -> str:
    return f"令和 {d.year - 2018} 年 {d.month} 月 {d.day} 日"


def parse_date(s: str, default_year=None):
    s = s.strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})$", s)
    if m and default_year:
        return dt.date(default_year, int(m.group(1)), int(m.group(2)))
    return None


# ---------------------------------------------------------------- 本体
class Builder:
    def __init__(self, template=None, images=None, base_dir=".", placeholders=False, math=None):
        self.prs = Presentation(template or DEFAULT_TEMPLATE)
        # 数式ブロックの画像（Web 画面が MathJax で描いたもの）: TeX -> {"png": bytes, "w": em, "h": em}
        self.math = math or {}
        self.math_mode = "image"
        self.parts = Parts(self.prs)
        self.n_orig = len(self.prs.slides._sldIdLst)
        self.images = images or {}   # ファイル名 -> bytes（Web アップロード）
        self.base_dir = base_dir
        self.warnings = []
        self.placeholders = placeholders   # プレビュー用: 見つからない画像の場所に枠を出す

    # -- スライドの土台
    def _new_slide(self, layout):
        s = self.prs.slides.add_slide(layout)
        tree = s.shapes._spTree
        for e in list(tree)[2:]:
            tree.remove(e)
        return s

    def _add(self, slide, el):
        slide.shapes._spTree.append(el)
        return el

    def _finish(self, slide, notes):
        # 図形 ID を振り直す
        nid = 2
        last = None
        for c in slide.shapes._spTree.iter(qn("p:cNvPr")):
            if c.get("id") == "1":
                continue
            # PowerPoint の数式（Choice）と代わりの画像（Fallback）は同じ図形なので同じ ID
            if last is not None and any(a.tag == f"{{{MC_NS}}}Fallback" for a in c.iterancestors()):
                c.set("id", last)
                continue
            c.set("id", str(nid))
            last = str(nid)
            nid += 1
        if notes:
            slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)

    def _content_slide(self, title):
        s = self._new_slide(self.parts.layout_content)
        t = self._add(s, self.parts.get("title"))
        set_text(t, [{"text": title}])
        num = self._add(s, self.parts.get("sldnum"))
        fld = num.find(".//" + qn("a:fld"))
        if fld is not None:
            fld.find(qn("a:t")).text = str(len(self.prs.slides._sldIdLst) - self.n_orig)
        return s

    # -- 表紙
    def cover(self, meta):
        s = self._new_slide(self.parts.layout_title)
        t = self._add(s, self.parts.get("cover_title"))
        set_text(t, [{"text": meta.get("title", "定期ミーティング")}])
        date = meta.get("date", "")
        d = parse_date(date) if date else dt.date.today()
        lines = [reiwa(d) if d else date]
        for k in ("subtitle", "author", "name", "affiliation"):
            if meta.get(k):
                lines.append(meta[k])
        sub = self._add(s, self.parts.get("cover_sub"))
        set_text(sub, [{"text": ln} for ln in lines])
        self._finish(s, [])

    # -- 本文テキスト
    def _text_paragraphs(self, items):
        paras = []
        for it in items:
            paras.append({
                "text": it.text,
                "level": it.level,
                "bullet": {"para": "none", "bullet": "bullet", "number": "number"}[it.kind],
            })
        return paras

    def _text_height(self, items, size, width):
        total = 0.0
        for it in items:
            sz = max(size - 2 * it.level, 12)
            indent = 0.0 if it.kind == "para" else 0.375 + 0.5 * it.level
            lines = sum(wrapped_lines(seg, sz, width - 0.2 - indent)
                        for seg in plain(it.text).split("\n"))
            total += lines * sz * 1.2 / 72 + 0.08
        return total + 0.15

    def _fit_text(self, items, width, height, base=24):
        for size in (base, 22, 20, 18, 16, 14, 12):
            used = self._text_height(items, size, width)
            if used <= height:
                return size, used
        self.warnings.append("本文が長いため 12pt でも収まらない可能性があります")
        return 12, height

    def add_text(self, slide, items, x, y, w, h, base=24, size=None):
        if size is None:
            size, used = self._fit_text(items, w, h, base)
        else:
            used = self._text_height(items, size, w)
        body = self._add(slide, self.parts.get("body"))
        set_xfrm(body, x, y, w, min(h, used))  # 下に画像などを置くので、枠は文字の高さに合わせる
        paras = self._text_paragraphs(items)
        for p, it in zip(paras, items):
            p["size"] = max(size - 2 * it.level, 12)
        set_text(body, paras)
        return used

    def add_code(self, slide, code, x, y, w, h):
        lines = code.split("\n") or [""]
        size = 16
        while size > 10 and (len(lines) * size * 1.2 / 72 + 0.2 > h or
                             max(text_width_in(l, size) for l in lines) > w - 0.3):
            size -= 1
        box = self._add(slide, self.parts.get("pct_label"))
        set_xfrm(box, x, y, w, min(h, len(lines) * size * 1.2 / 72 + 0.25))
        spPr = box.find(qn("p:spPr"))
        for f in spPr.findall(qn("a:noFill")):
            spPr.remove(f)
        fill = etree.Element(qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr"), val="F2F2F2")
        spPr.find(qn("a:prstGeom")).addnext(fill)
        bp = box.find(".//" + qn("a:bodyPr"))
        for a in bp.findall(qn("a:spAutoFit")):
            bp.remove(a)
        etree.SubElement(bp, qn("a:noAutofit"))
        set_text(box, [{"runs": [(l or " ", {"code": True})], "size": size} for l in lines])
        return min(h, len(lines) * size * 1.2 / 72 + 0.25)

    # -- 画像
    def _load_image(self, src):
        name = os.path.basename(src)
        if src in self.images:
            return self.images[src]
        if name in self.images:
            return self.images[name]
        path = src if os.path.isabs(src) else os.path.join(self.base_dir, src)
        if os.path.exists(path):
            with open(path, "rb") as f:
                return f.read()
        self.warnings.append(f"画像が見つかりません: {src}")
        return None

    def add_images(self, slide, blocks, x, y, w, h):
        datas = [(b, self._load_image(b.src)) for b in blocks]
        if self.placeholders:
            import dataclasses
            datas = [(b, d) if d else (dataclasses.replace(b, alt=f"画像がありません: {os.path.basename(b.src)}"),
                                       _placeholder_png(b.src)) for b, d in datas]
        datas = [(b, d) for b, d in datas if d]
        if not datas:
            return
        gap = 0.3
        cols = len(datas) if len(datas) <= 3 else 2
        rows = -(-len(datas) // cols)
        cw = (w - gap * (cols - 1)) / cols
        ch = (h - gap * (rows - 1)) / rows
        for k, (b, data) in enumerate(datas):
            im = Image.open(io.BytesIO(data))
            iw, ih = im.size
            cap_h = 0.4 if b.alt else 0.0
            # 自動の大きさ = 割り当てられた枠いっぱい。指定があればそこから変える（枠は超えない）
            fit = min(cw / iw, (ch - cap_h) / ih)
            scale = min(fit, self._image_scale(b, iw, ih, fit, w, h))
            pw, ph = iw * scale, ih * scale
            cx = x + (k % cols) * (cw + gap)
            cy = y + (k // cols) * (ch + gap)
            px = cx + (cw - pw) / 2
            py = cy  # 上に詰める（本文のすぐ下に置く）
            pic = slide.shapes.add_picture(io.BytesIO(data), emu(px), emu(py), emu(pw), emu(ph))
            pic.name = b.alt or os.path.basename(b.src)
            pic._element.nvPicPr.cNvPr.set("descr", b.alt or "")
            if b.alt:
                cap = self._add(slide, self.parts.get("pct_label"))
                set_xfrm(cap, cx, py + ph + 0.02, cw, 0.4)
                set_text(cap, [{"text": b.alt, "align": "ctr", "size": 14}], color="595959")

    def _image_scale(self, b, iw, ih, fit, w, h):
        """{scale=0.5} {width=50%} {width=6in} {height=8cm} などの指定から、画像の倍率を決める。

        scale: 自動の大きさに対する倍率（0.5 / 50%）。width・height: in / cm / mm / px、
        または本文エリアに対する %。単位を省くとインチ。両方あれば小さい方に合わせる。
        """
        name = os.path.basename(b.src)
        cands = []
        for key, val in b.opts.items():
            m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(%|in|cm|mm|px)?", val.lower())
            if key not in ("scale", "width", "height") or not m or float(m.group(1)) <= 0:
                self.warnings.append(f"画像 {name} の指定 {key}={val} は使えません（scale / width / height）")
                continue
            num, unit = float(m.group(1)), m.group(2) or ""
            if key == "scale":
                cands.append(fit * (num / 100 if unit == "%" else num))
                continue
            base = w if key == "width" else h
            inch = {"%": base * num / 100, "cm": num / 2.54, "mm": num / 25.4, "px": num / 96}.get(unit, num)
            cands.append(inch / (iw if key == "width" else ih))
        if not cands:
            return fit
        want = min(cands)
        if want > fit * 1.001:
            self.warnings.append(f"画像 {name} は指定の大きさだと入らないので、入る大きさまで縮めました")
        return want

    # -- 一般の表
    def add_table(self, slide, block, x, y, w, max_h):
        frame = self.parts.get("prog_table")
        tbl = frame.find(".//" + qn("a:tbl"))
        trs = tbl.findall(qn("a:tr"))
        head_tr, data_tr = trs[0], trs[1]
        ncol = len(block.header)
        nrow = len(block.rows) + 1
        # 折り返さずに収まる最大の文字サイズを選ぶ。どうしても無理なら折り返しを許す
        choice = None
        for size in (20, 18, 16, 14, 12):
            widths, fits = self._col_widths(block, w, size)
            if self._table_height(block, widths, size) > max_h:
                continue
            if fits:
                choice = (size, widths)
                break
            if choice is None:
                choice = (size, widths)
        if choice is None:
            size = 12
            widths, fits = self._col_widths(block, w, size)
        else:
            size, widths = choice
            fits = self._col_widths(block, w, size)[1]
        if not fits:
            self.warnings.append("表の文字が多いため、セル内で折り返しています")
        grid = tbl.find(qn("a:tblGrid"))
        for gc in list(grid):
            grid.remove(gc)
        for cw in widths:
            etree.SubElement(grid, qn("a:gridCol"), w=str(emu(cw)))
        for tr in trs:
            tbl.remove(tr)
        row_h = size * 1.2 / 72 + 0.1

        def make_row(proto, cells, bold=False):
            tr = copy.deepcopy(proto)
            tr.set("h", str(emu(row_h)))
            tcs = tr.findall(qn("a:tc"))
            proto_tc = tcs[0]
            for tc in tcs:
                tr.remove(tc)
            ext = tr.find(qn("a:extLst"))
            for c, text in enumerate(cells):
                tc = copy.deepcopy(proto_tc)
                for k in ("rowSpan", "vMerge", "gridSpan", "hMerge"):
                    tc.attrib.pop(k, None)
                paras = [{"text": t, "size": size} for t in re.split(r"<br\s*/?>", text)] or [{"text": ""}]
                set_text(tc.find(qn("a:txBody")), paras)
                if ext is not None:
                    ext.addprevious(tc)
                else:
                    tr.append(tc)
            if ext is not None:
                tr.remove(ext)
            return tr

        tbl.append(make_row(head_tr, block.header))
        for r in block.rows:
            tbl.append(make_row(data_tr, r))
        set_xfrm(frame, x, y, sum(widths), row_h * nrow)
        add_borders(frame)
        self._add(slide, frame)
        return self._table_height(block, widths, size)

    def _col_widths(self, block, w, size):
        """列幅（文字数に応じる）と、折り返さずに収まるかどうか。"""
        ncol = len(block.header)
        need = []
        for c in range(ncol):
            cells = [block.header[c]] + [r[c] for r in block.rows]
            need.append(max(cell_width(t, size) for t in cells))
        total = sum(need)
        if total <= w:
            # 小さすぎる表は、比率を保ったまま本文幅の 6 割まで広げる
            return (need if total > w * 0.6 else [n * (w * 0.6) / total for n in need]), True
        # 足りないときは最小幅を確保してから比例配分（折り返しが出る）
        mn = min(1.2, w / ncol)
        widths = [max(mn, n * w / total) for n in need]
        s = sum(widths)
        return [x * w / s for x in widths], False

    def _table_height(self, block, widths, size):
        lh = size * 1.2 / 72
        total = 0.0
        for cells in [block.header] + block.rows:
            lines = max(cell_lines(t, size, widths[c]) for c, t in enumerate(cells))
            total += lines * lh + 0.1
        return total

    # -- 進捗表
    def progress_slide(self, slide_md: Slide):
        s = self._content_slide(slide_md.title)
        table = next(b for b in slide_md.blocks if b.kind == "table" and is_progress_table(b))
        pc = progress_column(table)
        notes_text = [b for b in slide_md.blocks if b.kind in ("quote", "text")]

        frame = self.parts.get("prog_table")
        tbl = frame.find(".//" + qn("a:tbl"))
        trs = tbl.findall(qn("a:tr"))
        head_tr, tr1, tr2 = trs[0], trs[1], trs[2]
        grid = [int(g.get("w")) / EMU for g in tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol"))]
        xfrm = frame.find(qn("p:xfrm"))
        tx = int(xfrm.find(qn("a:off")).get("x")) / EMU
        ty = int(xfrm.find(qn("a:off")).get("y")) / EMU

        ncol = len(table.header)
        other = [c for c in range(ncol) if c != pc]
        # テンプレートは [タスク, 進捗度, 備考] の 3 列。列の対応を決める
        name_c = other[0] if other else None
        rest = other[1:]

        tasks = table.rows
        header_h = int(head_tr.get("h")) / EMU
        avail = 7.05 - ty - header_h
        sub_h = min(0.4337, avail / max(1, 2 * len(tasks)))
        # 行の最小高さ = 文字の高さ + セル余白。PowerPoint はこれより低くできないので、それに合わせて文字を縮める
        size = 20
        while size > 9 and size * 1.2 / 72 + 0.1 > sub_h:
            size -= 1
        row_size = size
        labels = [table.header[name_c] if name_c is not None else "タスク", table.header[pc],
                  " / ".join(table.header[c] for c in rest) if rest else "備考"]
        names = [row[name_c] if name_c is not None else "" for row in tasks]
        remarks = [" / ".join(row[c] for c in rest if row[c]) if rest else "" for row in tasks]

        # 列幅: タスク名・備考が折り返さないよう、文字数に応じて広げる（進捗度の列から借りる）。
        # 入らなければ表を左の枠の位置まで広げ、それでも無理なら文字を縮める
        box_x = int(self.parts.get("prog_box").find(".//" + qn("a:off")).get("x")) / EMU
        right = tx + sum(grid)
        head_size, layout = 20, None
        for sz in [s_ for s_ in (20, 18, 16, 14, 12, 11, 10, 9) if s_ <= row_size] or [row_size]:
            hs = 20 if sz == row_size else min(20, sz)
            nn = max([cell_width(labels[0], hs)] + [cell_width(t, sz) for t in names])
            nr = max([cell_width(labels[2], hs)] + [cell_width(t, sz) for t in remarks])
            pmin = max(2.0, cell_width(labels[1], hs))
            for left in (tx, box_x):
                layout = _progress_widths(grid, right - left, nn, nr, pmin)
                if layout:
                    tx, size, head_size = left, sz, hs
                    break
            if layout:
                break
        if layout:
            grid = layout
        else:
            self.warnings.append(f"「{slide_md.title}」: 表の文字が多いため、セル内で折り返しています")
        for gc, cw in zip(tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol")), grid):
            gc.set("w", str(emu(cw)))
        tight = size < 20
        if size < 20:
            why = "タスクが多い" if size == row_size else "表の文字が多い"
            self.warnings.append(f"「{slide_md.title}」: {why}ので文字を {size}pt に縮小しました")

        for tr in trs:
            tbl.remove(tr)
        # ヘッダー
        h = copy.deepcopy(head_tr)
        hcells = h.findall(qn("a:tc"))
        for tc, lab in zip(hcells, labels):
            set_text(tc.find(qn("a:txBody")), [{"text": lab} if head_size == 20 else {"text": lab, "size": head_size}])
        # テンプレートの見出し行は文字（20pt）に対して低く、PowerPoint が自動で広げてしまう。
        # 広がった後の高さを最初から指定して、バーの位置と行の境目を一致させる
        header_h = max(header_h, _row_min_height(h))
        h.set("h", str(emu(header_h)))
        tbl.append(h)

        for row, name, remark in zip(tasks, names, remarks):
            a = copy.deepcopy(tr1)
            b = copy.deepcopy(tr2)
            a.set("h", str(emu(sub_h)))
            b.set("h", str(emu(sub_h)))
            ca = a.findall(qn("a:tc"))
            set_text(ca[0].find(qn("a:txBody")), [{"text": t, "size": size} for t in re.split(r"<br\s*/?>", name)])
            set_text(ca[1].find(qn("a:txBody")), [{"text": "", "size": size}])
            set_text(ca[2].find(qn("a:txBody")), [{"text": t, "size": size} for t in re.split(r"<br\s*/?>", remark)])
            cb = b.findall(qn("a:tc"))
            set_text(cb[1].find(qn("a:txBody")), [{"text": "", "size": size}])
            for tc in ca + cb:
                tcPr = tc.find(qn("a:tcPr"))
                if tcPr is not None and "marT" in tcPr.attrib:
                    tcPr.set("marT", "45725" if not tight else "18288")
                    tcPr.set("marB", "45725" if not tight else "0")
            tbl.append(a)
            tbl.append(b)
        set_xfrm(frame, tx, ty, sum(grid), header_h + 2 * sub_h * len(tasks))

        # ひとことボックス（テンプレートの角丸枠）
        box = self.parts.get("prog_box")
        if notes_text:
            items = []
            for blk in notes_text:
                if blk.kind == "quote":
                    items += [TextItem(t) for t in blk.body.split("\n") if t.strip()]
                else:
                    items += blk.items
            set_text(box, [{"text": it.text, "size": 18 if len(items) > 1 else 20} for it in items])
        self._add(s, box)
        add_borders(frame)
        self._add(s, frame)

        # 進捗バー
        bar_x = tx + grid[0]
        col_w = grid[1]
        for k, row in enumerate(tasks):
            top, bottom = parse_pct(row[pc])
            for j, (val, color) in enumerate(((top, "0070C0"), (bottom, "00B050"))):
                yy = ty + header_h + (2 * k + j) * sub_h
                v = val or 0
                bw = col_w * v / 100.0
                label_w = text_width_in(f"{v}%", size) * 1.15 + 0.25
                if v > 0:
                    bar = self.parts.get("bar")
                    set_xfrm(bar, bar_x, yy, bw, sub_h)
                    set_fill(bar, color)
                    bbp = bar.find(".//" + qn("a:bodyPr"))
                    bbp.set("wrap", "none")
                    bbp.set("lIns", "45720")
                    bbp.set("rIns", "0")
                    if bw >= label_w:
                        set_text(bar, [{"text": f"{v}%", "size": size}])
                    else:
                        set_text(bar, [{"text": "", "size": size}])
                    self._add(s, bar)
                if v == 0 or bw < label_w:
                    lab = self.parts.get("pct_label")
                    lx = bar_x + (bw if v > 0 else 0)
                    set_xfrm(lab, lx, yy - 0.02, min(1.1, col_w - (lx - bar_x)) if v < 100 else 1.1, sub_h)
                    bp = lab.find(".//" + qn("a:bodyPr"))
                    bp.set("tIns", "0")
                    bp.set("bIns", "0")
                    bp.set("anchor", "ctr")
                    set_text(lab, [{"text": f"{v}%", "size": size}])
                    self._add(s, lab)
        self._finish(s, slide_md.notes)

    # -- 長期スケジュール
    def schedule_slide(self, slide_md: Slide, meta):
        s = self._content_slide(slide_md.title)
        blk = next(b for b in slide_md.blocks if b.kind == "schedule")
        cfg, tasks = {}, []
        for line in blk.body.split("\n"):
            line = line.strip().lstrip("-*").strip()
            if not line or line.startswith("#"):
                continue
            m = re.match(r"^(start|end|today|開始|終了|今日)\s*[:：]\s*(.+)$", line, re.I)
            if m:
                key = {"開始": "start", "終了": "end", "今日": "today"}.get(m.group(1), m.group(1).lower())
                cfg[key] = m.group(2).strip()
                continue
            if ":" in line or "：" in line:
                name, span = re.split(r"[:：]", line, maxsplit=1)
                tasks.append((name.strip(), span.strip()))

        today = parse_date(cfg.get("today", "")) or parse_date(meta.get("date", "")) or dt.date.today()

        def ym(sv):
            m = re.match(r"^(\d{4})[-/](\d{1,2})", sv or "")
            return (int(m.group(1)), int(m.group(2))) if m else None

        start = ym(cfg.get("start", ""))
        end = ym(cfg.get("end", ""))

        def resolve(sv):
            sv = sv.strip()
            d = parse_date(sv)
            if d:
                return d
            m = re.match(r"^(\d{1,2})[/-](\d{1,2})$", sv)
            if not m:
                m2 = re.match(r"^(\d{1,2})月\s*(\d{1,2})日?$", sv)
                if not m2:
                    return None
                m = m2
            mo, da = int(m.group(1)), int(m.group(2))
            base_y, base_m = start if start else (today.year, today.month)
            y = base_y if mo >= base_m else base_y + 1
            if not start and mo < today.month - 6:
                y = today.year + 1
            return dt.date(y, mo, min(da, calendar.monthrange(y, mo)[1]))

        items = []
        for name, span in tasks:
            parts = re.split(r"\s*(?:-|〜|~|～|→)\s*", span)
            d1 = resolve(parts[0])
            d2 = resolve(parts[1]) if len(parts) > 1 and parts[1] else None
            if d1 is None:
                self.warnings.append(f"スケジュールの日付を読めません: {name}: {span}")
                continue
            if d2 and d2 < d1:
                d2 = d2.replace(year=d2.year + 1)
            items.append((name, d1, d2))

        if not start:
            ds = [d for _, a, b in items for d in (a, b) if d] or [today]
            mn = min(ds)
            start = (mn.year, mn.month)
        if not end:
            ds = [d for _, a, b in items for d in (a, b) if d] or [today]
            mx = max(ds)
            end = (mx.year, mx.month)
        months = []
        y, mo = start
        while (y, mo) <= end and len(months) < 12:
            months.append((y, mo))
            mo += 1
            if mo > 12:
                y, mo = y + 1, 1

        # 表（月ヘッダー）
        frame = self.parts.get("sched_table")
        tbl = frame.find(".//" + qn("a:tbl"))
        xfrm = frame.find(qn("p:xfrm"))
        tx = int(xfrm.find(qn("a:off")).get("x")) / EMU
        ty = int(xfrm.find(qn("a:off")).get("y")) / EMU
        tw = sum(int(g.get("w")) for g in tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol"))) / EMU
        trs = tbl.findall(qn("a:tr"))
        hh = int(trs[0].get("h")) / EMU
        bh = int(trs[1].get("h")) / EMU
        colw = tw / len(months)
        grid = tbl.find(qn("a:tblGrid"))
        gproto = grid.find(qn("a:gridCol"))
        for g in list(grid):
            grid.remove(g)
        for _ in months:
            g = copy.deepcopy(gproto)
            g.set("w", str(emu(colw)))
            grid.append(g)
        for tr in trs:
            tcs = tr.findall(qn("a:tc"))
            proto = tcs[0]
            for tc in tcs:
                tr.remove(tc)
            ext = tr.find(qn("a:extLst"))
            for (yy, mm) in months:
                tc = copy.deepcopy(proto)
                if tr is trs[0]:
                    set_text(tc.find(qn("a:txBody")), [{"text": f"{mm}月"}])
                if ext is not None:
                    ext.addprevious(tc)
                else:
                    tr.append(tc)
        add_borders(frame)
        self._add(s, frame)

        def xpos(d, edge="end"):
            """日付の x 座標。テンプレートに合わせ、日付はその日の終わり（end）の位置に置く。
            例: 9/30 → 9月と10月の境目。期間の開始だけはその日の始まり（start）を使う。"""
            for k, (yy, mm) in enumerate(months):
                if (d.year, d.month) == (yy, mm):
                    days = calendar.monthrange(yy, mm)[1]
                    day = d.day if edge == "end" else d.day - 1
                    return tx + (k + day / days) * colw
            return tx if (d.year, d.month) < months[0] else tx + tw

        # レーン配置
        n = max(1, len(items))
        # 見出し行は文字に合わせて XML の値より高く描かれるので、
        # 本体の上端はテンプレートの赤線の始点（= 見出し行の下）を使う
        tl = self.parts.today.find(qn("p:spPr")).find(qn("a:xfrm"))
        body_top = int(tl.find(qn("a:off")).get("y")) / EMU
        body_bottom = body_top + int(tl.find(qn("a:ext")).get("cy")) / EMU
        lane = min(0.72, (body_bottom - body_top - 0.15) / n)
        size = step_down(20 if lane >= 0.62 else (16 if lane >= 0.5 else 12), SCHEDULE_FONT_STEPS_DOWN)
        lab_h = size * 1.55 / 72 + 0.1   # Meiryo は行の高さが大きいので余裕を持たせる
        for k, (name, d1, d2) in enumerate(items):
            top = body_top + 0.1 + k * lane
            if d2:
                x1, x2 = xpos(d1, "start"), xpos(d2, "end")
                ay = top + lab_h + 0.02
                ar = self.parts.get("arrow")
                set_xfrm(ar, x1, ay, max(0.05, x2 - x1), 0)
                self._add(s, ar)
                lw = text_width_in(name, size) + 0.25
                lx = x1 + max(0.0, (x2 - x1 - lw) / 2)
                lx = min(lx, tx + tw - lw)
                lab = self.parts.get("task_label")
                set_xfrm(lab, lx, ay - lab_h - 0.04, lw, lab_h)
                set_text(lab, [{"text": name, "size": size}])
                self._add(s, lab)
            else:
                x1 = xpos(d1)
                tri_w, tri_h = 0.2, 0.24
                tri_y = top + lab_h - tri_h + 0.08
                tri = self.parts.get("triangle")
                set_xfrm(tri, x1 - tri_w / 2, tri_y, tri_w, tri_h)
                self._add(s, tri)
                text = f"{d1.month}/{d1.day} {name}"
                lw = text_width_in(text, size) + 0.25
                right_side = x1 + 0.15 + lw <= tx + tw
                lx = x1 + 0.12 if right_side else x1 - 0.12 - lw
                lab = self.parts.get("task_label")
                set_xfrm(lab, lx, tri_y + tri_h / 2 - lab_h / 2, lw, lab_h)
                set_text(lab, [{"text": text, "size": size, "align": "l" if right_side else "r"}])
                self._add(s, lab)

        # 今日の赤線
        if (today.year, today.month) >= months[0] and (today.year, today.month) <= months[-1]:
            line = self.parts.get("today")
            # 縦方向の位置・長さはテンプレートの赤線のまま
            lx = line.find(qn("p:spPr")).find(qn("a:xfrm"))
            ly = int(lx.find(qn("a:off")).get("y")) / EMU
            lh = int(lx.find(qn("a:ext")).get("cy")) / EMU
            set_xfrm(line, xpos(today), ly, 0, lh)
            self._add(s, line)
        self._finish(s, slide_md.notes)

    # -- 一般スライド
    def general_slide(self, slide_md: Slide):
        s = self._content_slide(slide_md.title)
        x, y, w = CONTENT_X, CONTENT_Y, CONTENT_W
        bottom = CONTENT_BOTTOM
        images = [b for b in slide_md.blocks if b.kind == "image"]
        others = [b for b in slide_md.blocks if b.kind in ("table", "code")]

        # 文章と数式は書いた順に並べる: [("text", [TextItem]) | ("math", Block)]
        flow = []
        for b in slide_md.blocks:
            if b.kind in ("text", "quote"):
                its = [TextItem(t) for t in b.body.split("\n") if t.strip()] if b.kind == "quote" else b.items
                if flow and flow[-1][0] == "text":
                    flow[-1][1].extend(its)
                else:
                    flow.append(("text", list(its)))
            elif b.kind == "math":
                flow.append(("math", b))

        # 文章・数式・表・コードを上から並べ、画像はその下に置く
        cur = y
        remaining_blocks = len(others) + (1 if images else 0)
        if flow:
            max_h = (bottom - cur) if not remaining_blocks else (bottom - cur) * (0.45 if len(flow) == 1 else 0.6)
            size = self._fit_flow(flow, w, max_h)
            for kind, v in flow:
                if kind == "text":
                    used = self.add_text(s, v, x, cur, w, bottom - cur, size=size)
                    cur += used + 0.05
                else:
                    cur += self.add_math(s, v, x, cur, w, size) + MATH_GAP
            cur += 0.1
        for b in others:
            avail = bottom - cur
            if b.kind == "table":
                used = self.add_table(s, b, x + 0.2, cur, w - 0.4, avail if not images else avail * 0.5)
            else:
                used = self.add_code(s, b.body, x, cur, w, avail if not images else avail * 0.5)
            cur += used + 0.25
        if images:
            self.add_images(s, images, x, cur, w, max(1.0, bottom - cur))
        self._finish(s, slide_md.notes)

    # -- 数式ブロック
    def _math_box(self, tex, size, w):
        """数式ブロックの大きさ（インチ）。画面から画像の寸法が来ていればそれを使う。"""
        info = self.math.get(tex)
        em = size * MATH_EM / 72
        if info:
            mw, mh = float(info["w"]) * em, float(info["h"]) * em
        else:
            lines = tex.count("\\\\") + 1
            mw, mh = text_width_in(tex, size) * 0.55, lines * size * 1.5 / 72
        if mw > w:  # 横幅に入らなければ縮める
            mh, mw = mh * w / mw, w
        return mw, mh

    def _fit_flow(self, flow, w, max_h):
        """文章と数式がまとめて収まる文字サイズ。"""
        for size in (24, 22, 20, 18, 16, 14, 12):
            total = 0.0
            for kind, v in flow:
                total += self._text_height(v, size, w) + 0.05 if kind == "text" else \
                    self._math_box(v.body, size, w)[1] + MATH_GAP
            if total <= max_h:
                return size
        self.warnings.append("本文と数式が長いため 12pt でも収まらない可能性があります")
        return 12

    def add_math(self, slide, blk, x, y, w, size):
        """数式ブロックを置く。PowerPoint の数式か画像か（blk.lang ＞ 文書の math: 指定）。高さを返す。"""
        tex = blk.body
        mode = math_mode(blk.lang) or self.math_mode
        if blk.lang and not math_mode(blk.lang):
            self.warnings.append(f"数式の指定 {{{blk.lang}}} は使えません（image か powerpoint）")
        mw, mh = self._math_box(tex, size, w)
        px = x + (w - mw) / 2
        info = self.math.get(tex)
        png = bytes(info["png"]) if info and info.get("png") is not None else None
        short = tex if len(tex) <= 30 else tex[:30] + "…"
        if mode == "powerpoint":
            try:
                omml = to_omml(tex, size)  # PowerPoint の数式は本文と同じ大きさ
            except UnsupportedTeX as e:
                if png is None:
                    self.warnings.append(f"数式「{short}」を入れられないので TeX のまま載せました（{e}）")
                    self.add_code(slide, tex, x, y, w, mh + 0.3)
                    return mh + 0.3
                self.warnings.append(f"数式「{short}」は PowerPoint の数式にできないので画像にしました（{e}）")
                mode = "image"
            else:
                self._native_math(slide, tex, omml, px, y, mw, mh, png)
                return mh
        if png is None:
            # Web 版では書き方の誤り（画面に理由を表示済み）、コマンドライン版では画像を作る手段がない
            self.warnings.append(f"数式「{short}」を画像にできないので TeX のまま載せました"
                                 "（書き方の誤りか、コマンドライン版のため。画像の数式は Web 版で作れます）")
            self.add_code(slide, tex, x, y, w, mh + 0.3)
            return mh + 0.3
        pic = slide.shapes.add_picture(io.BytesIO(png), emu(px), emu(y), emu(mw), emu(mh))
        pic.name = "数式"
        pic._element.nvPicPr.cNvPr.set("descr", tex)
        return mh

    def _native_math(self, slide, tex, omml, x, y, w, h, png):
        """PowerPoint の数式。PowerPoint 以外（Keynote など）向けに、同じ式の画像を代わりに付ける。"""
        xfrm = (f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')
        body = ('<a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr">'
                '<a:noAutofit/></a:bodyPr><a:lstStyle/>')
        if png is not None:
            _, rid = slide.part.get_or_add_image_part(io.BytesIO(png))
            fb_fill = f'<a:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
            fb_text = '<a:p><a:endParaRPr lang="ja-JP"/></a:p>'
        else:
            fb_fill = "<a:noFill/>"
            fb_text = f'<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US"/><a:t>{_xml_escape(tex)}</a:t></a:r></a:p>'
        xml = (
            f'<mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:p="{P_NS_URI}" '
            f'xmlns:a="{A_NS_URI}" xmlns:r="{R_NS_URI}">'
            f'<mc:Choice xmlns:a14="{A14_NS}" Requires="a14"><p:sp>'
            f'<p:nvSpPr><p:cNvPr id="2" name="数式" descr="{_xml_escape(tex)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{xfrm}<a:noFill/></p:spPr>'
            f'<p:txBody>{body}<a:p><a:pPr algn="ctr"/><a14:m/><a:endParaRPr lang="en-US"/></a:p></p:txBody>'
            f'</p:sp></mc:Choice>'
            f'<mc:Fallback><p:sp>'
            f'<p:nvSpPr><p:cNvPr id="2" name="数式" descr="{_xml_escape(tex)}"/><p:cNvSpPr txBox="1">'
            f'<a:spLocks noRot="1" noChangeAspect="1" noMove="1" noResize="1" noEditPoints="1" '
            f'noAdjustHandles="1" noChangeArrowheads="1" noChangeShapeType="1" noTextEdit="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{xfrm}{fb_fill}</p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/>{fb_text}</p:txBody>'
            f'</p:sp></mc:Fallback></mc:AlternateContent>'
        )
        ac = etree.fromstring(xml)
        ac.find(f".//{{{A14_NS}}}m").append(omml)
        self._add(slide, ac)

    # -- 全体
    def build(self, deck: Deck):
        meta = deck.meta
        self.math_mode = math_mode(meta.get("math")) or "image"
        if meta.get("math") and not math_mode(meta.get("math")):
            self.warnings.append(f"math: {meta.get('math')} は使えません（image か powerpoint）。画像にします")
        if meta.get("title") and str(meta.get("cover", "true")).lower() not in ("false", "no", "0"):
            self.cover(meta)
        for sl in deck.slides:
            if not sl.title and not sl.blocks:
                continue
            if sl.has("schedule"):
                self.schedule_slide(sl, meta)
            elif any(is_progress_table(b) for b in sl.blocks):
                self.progress_slide(sl)
            else:
                self.general_slide(sl)
        self._drop_template_slides()
        return self.prs

    def _drop_template_slides(self):
        sldIdLst = self.prs.slides._sldIdLst
        for sldId in list(sldIdLst)[: self.n_orig]:
            self.prs.part.drop_rel(sldId.rId)
            sldIdLst.remove(sldId)
        # セクション情報が残っていれば消す（存在しないスライドを指してしまうため）
        for ext in self.prs.part._element.iter(qn("p:ext")):
            if ext.get("uri") == "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}":
                ext.getparent().remove(ext)


def _placeholder_png(src: str) -> bytes:
    """プレビューで、見つからない画像の代わりに出す灰色の枠。"""
    from PIL import ImageDraw
    im = Image.new("RGB", (1600, 900), "#F2F2F2")
    d = ImageDraw.Draw(im)
    d.rectangle([4, 4, 1595, 895], outline="#B0B0B0", width=8)
    d.line([(4, 4), (1595, 895)], fill="#D0D0D0", width=4)
    d.line([(4, 895), (1595, 4)], fill="#D0D0D0", width=4)
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()


def build_presentation(markdown: str, template=None, images=None, base_dir=".", placeholders=False, math=None):
    """Markdown から Presentation を組み立てる（保存はしない）。

    math: 数式ブロックの画像 {TeX: {"png": bytes, "w": 幅(em), "h": 高さ(em)}}（Web 画面が用意する）
    """
    deck = parse(markdown)
    b = Builder(template, images, base_dir, placeholders, math)
    return b.build(deck), b.warnings


def convert(markdown: str, template=None, images=None, base_dir=".", math=None) -> tuple[bytes, list]:
    prs, warnings = build_presentation(markdown, template, images, base_dir, math=math)
    out = io.BytesIO()
    prs.save(out)
    return out.getvalue(), warnings


def preview(markdown: str, template=None, images=None, base_dir=".", math=None) -> dict:
    """プレビュー用の図形情報（md2pptx.preview.describe の形）と警告を返す。"""
    from .preview import describe
    prs, warnings = build_presentation(markdown, template, images, base_dir, placeholders=True, math=math)
    data = describe(prs)
    data["warnings"] = warnings
    return data
