"""公開用テンプレートを作る。

元の進捗報告.pptx（templates/default.pptx）から、公開してはいけない情報を取り除いて
templates/public.pptx を書き出す。

取り除くもの:
  - 部品として使わないスライド（研究の図・ノート付きスライドなど）
  - 残すスライドの文字（決まった見出し以外はすべて汎用の文字に置き換え）
  - スピーカーノート
  - 作成者・最終更新者・タイトルなどの文書プロパティ
  - Google スライド由来の ppt/metadata
"""
import io
import os
import re
import sys
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SRC = os.path.join(ROOT, "templates", "default.pptx")
DST = os.path.join(ROOT, "templates", "public.pptx")

# そのまま残してよい文字（テンプレートの決まった見出しなど）
ALLOWED = re.compile(r"^(定期ミーティング|長期スケジュール|直近の進捗|研究の相談・報告|タスク|進捗度|備考|"
                     r"[0-9０-９]+|月|%|[0-9]+%|/|\s*|令和|年|日)$")

APP_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" \
xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>md2pptx</Application>\
<PresentationFormat>ワイド画面</PresentationFormat></Properties>"""


def keep_slide(xml: str) -> str | None:
    """部品として必要なスライドだけ残す。種類名を返す。"""
    if "ctrTitle" in xml:
        return "cover"
    if "FF0000" in xml and "straightConnector1" in xml:
        return "schedule"
    if "rowSpan" in xml and "0070C0" in xml:
        return "progress"
    if 'idx="4294967295"' in xml and "<a:t>" in xml and "r:embed" not in xml and "<a:blip" not in xml:
        return "body"
    return None


def main():
    prs = Presentation(SRC)
    sldIdLst = prs.slides._sldIdLst
    kept = set()
    for sldId, slide in zip(list(sldIdLst), list(prs.slides)):
        xml = etree.tostring(slide.shapes._spTree, encoding="unicode")
        kind = keep_slide(xml)
        if kind is None or kind in kept:
            prs.part.drop_rel(sldId.rId)
            sldIdLst.remove(sldId)
            continue
        kept.add(kind)
        # ノートを外す
        for rId, rel in list(slide.part.rels.items()):
            if rel.reltype.endswith("/notesSlide"):
                slide.part.drop_rel(rId)
        # 文字を汎用のものに置き換える
        counter = 0
        for t in slide.shapes._spTree.iter(qn("a:t")):
            if t.text is None or ALLOWED.match(t.text):
                continue
            counter += 1
            t.text = "本文" if kind == "body" else f"項目{counter}"
    missing = {"cover", "schedule", "progress", "body"} - kept
    if missing:
        sys.exit(f"必要なスライドが見つかりません: {missing}")

    # Google スライドのメタデータを外す（関係と、それを指す slidesCustomData の両方）
    for rId, rel in list(prs.part.rels.items()):
        if "customschemas.google.com" in rel.reltype:
            prs.part.drop_rel(rId)
    for el in list(prs.part._element.iter()):
        if etree.QName(el).localname == "slidesCustomData":
            ext = el.getparent()
            while ext is not None and etree.QName(ext).localname != "ext":
                ext = ext.getparent()
            target = ext if ext is not None else el
            parent = target.getparent()
            parent.remove(target)
            if etree.QName(parent).localname == "extLst" and len(parent) == 0:
                parent.getparent().remove(parent)

    cp = prs.core_properties
    cp.title = "進捗報告テンプレート"
    cp.author = ""
    cp.last_modified_by = ""
    cp.subject = ""
    cp.keywords = ""
    cp.comments = ""
    cp.category = ""
    cp.revision = 1
    import datetime as dt
    cp.created = cp.modified = dt.datetime(2026, 1, 1)

    buf = io.BytesIO()
    prs.save(buf)

    # app.xml（スライド名の一覧などが入る）を最小限のものに差し替える
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    with zipfile.ZipFile(DST, "w", zipfile.ZIP_DEFLATED) as out:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "docProps/app.xml":
                data = APP_XML.encode("utf-8")
            if item.filename == "[Content_Types].xml":
                data = re.sub(rb'<Override PartName="/ppt/metadata"[^>]*/>', b"", data)
            out.writestr(item, data)
    print(DST, "slides:", sorted(kept))


if __name__ == "__main__":
    main()
