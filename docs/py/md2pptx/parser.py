"""Markdown を「スライドの並び」に変換するパーサ。

書式の概要（詳しくは README.md）:
  - 先頭の --- で囲んだ部分はフロントマター（title / date / subtitle など）
  - `#` または `##` の見出しが 1 枚のスライドの始まり
  - 箇条書き・段落・表・画像・コードブロック・引用を本文として扱う
  - ```schedule ブロックは長期スケジュール（ガントチャート）
  - <!-- ... --> はスピーカーノート
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

MATH_OPEN_RE = re.compile(r"^\$\$(.*)$")
MATH_MODE_RE = re.compile(r"^(.*?)\$\$\s*(?:\{\s*(?:mode\s*=\s*)?([^}]*?)\s*\})?\s*$")
MATH_MODES = {"image": "image", "画像": "image", "img": "image", "png": "image",
              "powerpoint": "powerpoint", "pptx": "powerpoint", "native": "powerpoint",
              "omml": "powerpoint", "数式": "powerpoint", "ppt": "powerpoint"}


def math_mode(word: str | None) -> str | None:
    """'powerpoint' / 'image' などの書き方を正規化する。わからなければ None。"""
    return MATH_MODES.get((word or "").strip().lower())


BR_LINE_RE = re.compile(r"^<br\s*/?>$", re.I)
PCT_CELL = re.compile(r"^\s*(\d{1,3})\s*%\s*(?:/\s*(\d{1,3})\s*%\s*)?$")


@dataclass
class TextItem:
    text: str
    level: int = 0          # 箇条書きの深さ (0 始まり)
    kind: str = "para"      # "para" | "bullet" | "number"
    number: int = 0


@dataclass
class Block:
    kind: str               # text | table | image | code | quote | schedule
    items: list = field(default_factory=list)   # text: TextItem のリスト
    header: list = field(default_factory=list)  # table
    rows: list = field(default_factory=list)    # table
    alt: str = ""           # image
    src: str = ""           # image
    opts: dict = field(default_factory=dict)    # image: {scale=0.5 width=50%} などの指定
    lang: str = ""          # code
    body: str = ""          # code / quote / schedule


@dataclass
class Slide:
    title: str
    blocks: list = field(default_factory=list)
    notes: list = field(default_factory=list)

    def has(self, kind):
        return any(b.kind == kind for b in self.blocks)


@dataclass
class Deck:
    meta: dict
    slides: list


def is_progress_table(block: Block) -> bool:
    """「進捗度」列（45% や 45% / 90% だけの列）を持つ表かどうか。"""
    if block.kind != "table" or not block.rows:
        return False
    return progress_column(block) is not None


def progress_column(block: Block):
    ncol = len(block.header)
    for c in range(ncol):
        vals = [r[c] if c < len(r) else "" for r in block.rows]
        filled = [v for v in vals if v.strip()]
        if filled and all(PCT_CELL.match(v) for v in filled):
            return c
    for c, h in enumerate(block.header):
        if "進捗" in h:
            return c
    return None


def parse_pct(cell: str):
    """'45% / 90%' -> (45, 90)、'45%' -> (45, None)、'' -> (None, None)"""
    m = PCT_CELL.match(cell or "")
    if not m:
        return None, None
    a = int(m.group(1))
    b = int(m.group(2)) if m.group(2) is not None else None
    return min(a, 100), (min(b, 100) if b is not None else None)


def _split_row(line: str):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.strip().replace("\\|", "|") for c in cells]


def _parse_front_matter(lines):
    meta = {}
    if lines and lines[0].strip() == "---":
        for i in range(1, len(lines)):
            if lines[i].strip() in ("---", "..."):
                for ln in lines[1:i]:
                    if ":" in ln and not ln.lstrip().startswith("#"):
                        k, v = ln.split(":", 1)
                        meta[k.strip().lower()] = v.strip().strip('"').strip("'")
                return meta, lines[i + 1:]
    return meta, lines


LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")
IMG_RE = re.compile(r"^\s*!\[([^\]]*)\]\(\s*<?([^)>\s]+)>?(?:\s+\"[^\"]*\")?\s*\)\s*(?:\{([^}]*)\})?\s*$")


def parse_image_opts(text: str) -> dict:
    """'scale=0.5 width=50%' -> {"scale": "0.5", "width": "50%"}（区切りは空白かカンマ）"""
    opts = {}
    for part in re.split(r"[\s,]+", (text or "").strip()):
        if "=" in part:
            k, v = part.split("=", 1)
            opts[k.strip().lower()] = v.strip().strip('"').strip("'")
    return opts
HEAD_RE = re.compile(r"^(#{1,2})\s+(.*?)\s*#*\s*$")


def parse(md: str) -> Deck:
    md = md.replace("\r\n", "\n").replace("\t", "    ")
    lines = md.split("\n")
    meta, lines = _parse_front_matter(lines)

    slides: list[Slide] = []
    cur: Slide | None = None

    def ensure():
        nonlocal cur
        if cur is None:
            cur = Slide(title="")
            slides.append(cur)
        return cur

    def text_block():
        s = ensure()
        if s.blocks and s.blocks[-1].kind == "text":
            return s.blocks[-1]
        b = Block("text")
        s.blocks.append(b)
        return b

    i = 0
    n = len(lines)
    para_buf: list[str] = []

    def flush_para():
        if para_buf:
            text_block().items.append(TextItem(" ".join(x.strip() for x in para_buf), 0, "para"))
            para_buf.clear()

    while i < n:
        line = lines[i]
        stripped = line.strip()

        # HTML コメント = スピーカーノート
        if stripped.startswith("<!--"):
            flush_para()
            buf = [stripped[4:]]
            while "-->" not in buf[-1] and i + 1 < n:
                i += 1
                buf.append(lines[i])
            text = "\n".join(buf)
            text = text[: text.rfind("-->")] if "-->" in text else text
            text = re.sub(r"^\s*(note|notes|ノート)\s*:\s*", "", text.strip(), flags=re.I)
            if text:
                ensure().notes.append(text)
            i += 1
            continue

        m = HEAD_RE.match(line)
        if m:
            flush_para()
            cur = Slide(title=m.group(2).strip())
            slides.append(cur)
            i += 1
            continue

        # <br> だけの行 = 空行（何も書かれていない段落）
        if BR_LINE_RE.match(stripped):
            flush_para()
            text_block().items.append(TextItem("", 0, "para"))
            i += 1
            continue

        # 数式ブロック  $$ ... $$（1 行でも複数行でも）。閉じの後ろに {powerpoint} / {image}
        m = MATH_OPEN_RE.match(stripped)
        if m:
            flush_para()
            rest = m.group(1)
            body, mode = [], None
            while True:
                mm = MATH_MODE_RE.match(rest)
                if mm:
                    body.append(mm.group(1))
                    mode = mm.group(2)
                    break
                body.append(rest)
                i += 1
                if i >= n:
                    break
                rest = lines[i].strip()
            i += 1
            tex = "\n".join(b for b in body).strip()
            if tex:
                ensure().blocks.append(Block("math", body=tex, lang=mode or ""))
            continue

        # コードブロック
        if stripped.startswith("```") or stripped.startswith("~~~"):
            flush_para()
            fence = stripped[:3]
            lang = stripped[3:].strip().lower()
            body = []
            i += 1
            while i < n and not lines[i].strip().startswith(fence):
                body.append(lines[i])
                i += 1
            i += 1
            if lang.split()[:1] in (["math"], ["latex"], ["tex"], ["数式"]):
                tex = "\n".join(body).strip()
                if tex:
                    ensure().blocks.append(Block("math", body=tex, lang=" ".join(lang.split()[1:])))
                continue
            kind = "schedule" if lang in ("schedule", "gantt", "スケジュール") else "code"
            ensure().blocks.append(Block(kind, lang=lang, body="\n".join(body)))
            continue

        # 表
        if stripped.startswith("|") and i + 1 < n and re.match(r"^\s*\|?\s*:?-{2,}", lines[i + 1]):
            flush_para()
            header = _split_row(line)
            i += 2
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                r = _split_row(lines[i])
                r += [""] * (len(header) - len(r))
                rows.append(r[: len(header)])
                i += 1
            ensure().blocks.append(Block("table", header=header, rows=rows))
            continue

        # 画像（1 行に画像だけ）
        m = IMG_RE.match(line)
        if m:
            flush_para()
            ensure().blocks.append(Block("image", alt=m.group(1), src=m.group(2),
                                         opts=parse_image_opts(m.group(3))))
            i += 1
            continue

        # 引用
        if stripped.startswith(">"):
            flush_para()
            buf = []
            while i < n and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip()[1:].strip())
                i += 1
            ensure().blocks.append(Block("quote", body="\n".join(buf)))
            continue

        # 箇条書き
        m = LIST_RE.match(line)
        if m:
            flush_para()
            indent = len(m.group(1))
            level = min(indent // 2, 4)
            marker = m.group(2)
            kind = "bullet" if marker in "-*+" else "number"
            num = int(marker[:-1]) if kind == "number" else 0
            text_block().items.append(TextItem(m.group(3).strip(), level, kind, num))
            i += 1
            # 続き行（インデントされた非リスト行）
            while i < n and lines[i].strip() and not LIST_RE.match(lines[i]) \
                    and lines[i].startswith(" ") and not lines[i].strip().startswith(("|", "```", "!")):
                text_block().items[-1].text += " " + lines[i].strip()
                i += 1
            continue

        if stripped in ("", "---", "***", "___"):
            flush_para()
            i += 1
            continue

        para_buf.append(line)
        i += 1

    flush_para()
    return Deck(meta=meta, slides=slides)


def math_list(md: str) -> list:
    """数式ブロックの TeX の一覧（画面側で画像にしておくもの）。重複は除く。"""
    out = []
    for s in parse(md).slides:
        for b in s.blocks:
            if b.kind == "math" and b.body not in out:
                out.append(b.body)
    return out


def outline(md: str) -> list:
    """画面に出す「スライド構成」の一覧。"""
    deck = parse(md)
    out = []
    if deck.meta.get("title") and str(deck.meta.get("cover", "true")).lower() not in ("false", "no", "0"):
        out.append({"kind": "表紙", "title": deck.meta["title"]})
    names = {"text": "本文", "image": "画像", "table": "表", "code": "コード", "quote": "本文", "math": "数式"}
    for s in deck.slides:
        if not s.title and not s.blocks:
            continue
        if s.has("schedule"):
            kind = "スケジュール"
        elif any(is_progress_table(b) for b in s.blocks):
            kind = "進捗表"
        else:
            kinds = []
            for b in s.blocks:
                n = names.get(b.kind)
                if n and n not in kinds:
                    kinds.append(n)
            kind = " + ".join(kinds) or "タイトルのみ"
        out.append({"kind": kind, "title": s.title or "(無題)"})
    return out
