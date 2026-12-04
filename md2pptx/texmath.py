"""TeX の数式を、PowerPoint の数式（OMML）または普通の文字（上付き・下付きなど）に変換する。

LaTeX の数式のうち、スライドでよく使うものを扱う:
  分数 \\frac / 根号 \\sqrt / 添字 ^ _ / ギリシャ文字・記号 / \\sum \\int などの大型演算子 /
  \\sin \\lim などの関数 / \\left( \\right) / 行列・場合分け・複数行（aligned など）/
  アクセント \\hat \\vec \\bar / \\overline / \\mathbf \\mathrm \\mathbb / \\text など。
扱えない命令があると UnsupportedTeX を出す（呼び出し側で画像に切り替える）。
"""
from __future__ import annotations

import re
from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


class UnsupportedTeX(ValueError):
    pass


# ---------------------------------------------------------------- 記号表
GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ",
    "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ",
    "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}
# 関係・二項演算子（前後に少し間を空ける）
RELS = {
    "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠", "approx": "≈",
    "sim": "∼", "simeq": "≃", "cong": "≅", "equiv": "≡", "propto": "∝", "ll": "≪", "gg": "≫",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "subseteq": "⊆", "supset": "⊃",
    "supseteq": "⊇", "to": "→", "rightarrow": "→", "leftarrow": "←", "gets": "←",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "leftrightarrow": "↔",
    "longrightarrow": "⟶", "Longrightarrow": "⟹", "mapsto": "↦", "iff": "⟺", "implies": "⟹",
    "perp": "⊥", "parallel": "∥", "mid": "∣", "prec": "≺", "succ": "≻", "preceq": "⪯",
    "succeq": "⪰", "vdash": "⊢", "models": "⊨", "coloneqq": "≔", "doteq": "≐",
    "uparrow": "↑", "downarrow": "↓", "nearrow": "↗", "searrow": "↘",
}
BINOPS = {
    "pm": "±", "mp": "∓", "times": "×", "cdot": "⋅", "div": "÷", "ast": "∗", "circ": "∘",
    "cup": "∪", "cap": "∩", "land": "∧", "wedge": "∧", "lor": "∨", "vee": "∨",
    "oplus": "⊕", "otimes": "⊗", "odot": "⊙", "setminus": "∖", "star": "⋆", "bullet": "∙",
    "bmod": "mod",
}
SYMBOLS = {
    "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃", "nexists": "∄",
    "neg": "¬", "lnot": "¬", "emptyset": "∅", "varnothing": "∅", "ldots": "…", "dots": "…",
    "cdots": "⋯", "vdots": "⋮", "ddots": "⋱", "prime": "′", "angle": "∠", "hbar": "ℏ",
    "ell": "ℓ", "Re": "ℜ", "Im": "ℑ", "aleph": "ℵ", "top": "⊤", "bot": "⊥", "triangle": "△",
    "degree": "°", "langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈",
    "rceil": "⌉", "lvert": "|", "rvert": "|", "vert": "|", "lVert": "‖", "rVert": "‖",
    "Vert": "‖", "|": "‖", "{": "{", "}": "}", "lbrace": "{", "rbrace": "}", "backslash": "\\",
    "%": "%", "$": "$", "#": "#", "&": "&", "_": "_", "colon": ":", "square": "□", "checkmark": "✓",
    "dagger": "†", "therefore": "∴", "because": "∵", "sharp": "♯", "flat": "♭", "natural": "♮",
}
SPACES = {",": "\u2009", ":": "\u2005", ";": "\u2004", "!": "", " ": " ", "quad": "\u2003",
          "qquad": "\u2003\u2003", "enspace": "\u2002", "thinspace": "\u2009"}
NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭",
        "oint": "∮", "bigcup": "⋃", "bigcap": "⋂", "bigoplus": "⨁", "bigotimes": "⨂",
        "bigvee": "⋁", "bigwedge": "⋀", "bigsqcup": "⨆"}
INTEGRALS = {"∫", "∬", "∭", "∮"}
FUNCS = {"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh",
         "tanh", "coth", "log", "ln", "lg", "exp", "det", "arg", "dim", "ker", "deg", "gcd",
         "lcm", "hom", "Pr", "max", "min", "sup", "inf", "lim", "limsup", "liminf", "argmax",
         "argmin"}
LIMIT_FUNCS = {"lim", "max", "min", "sup", "inf", "limsup", "liminf", "argmax", "argmin", "Pr", "det", "gcd"}
FUNC_TEXT = {"limsup": "lim sup", "liminf": "lim inf", "argmax": "arg max", "argmin": "arg min"}
ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "check": "\u030C", "tilde": "\u0303",
           "widetilde": "\u0303", "bar": "\u0305", "vec": "\u20D7", "dot": "\u0307",
           "ddot": "\u0308", "breve": "\u0306", "acute": "\u0301", "grave": "\u0300",
           "overrightarrow": "\u20D7", "overleftarrow": "\u20D6"}
STYLES = {"mathrm": "rm", "mathbf": "bf", "mathit": "it", "mathsf": "sf", "mathtt": "tt",
          "mathcal": "cal", "mathscr": "cal", "mathbb": "bb", "mathfrak": "frak",
          "boldsymbol": "bfit", "bm": "bfit", "pmb": "bfit"}
TEXTS = {"text", "textrm", "mbox", "textnormal", "textbf", "textit", "textsf", "texttt", "hbox"}
IGNORED = {"limits", "nolimits", "displaystyle", "textstyle", "scriptstyle", "nonumber",
           "notag", "left.", "right.", "big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl",
           "Bigr", "biggl", "biggr", "Biggl", "Biggr", "middle", "mathop", "mathord", "mathbin",
           "mathrel", "strut", "label", "tag"}
MATRIX_ENVS = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"),
               "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"),
               "smallmatrix": ("", ""), "array": ("", ""), "cases": ("{", ""),
               "dcases": ("{", ""), "rcases": ("", "}")}
LINE_ENVS = {"aligned", "align", "align*", "gathered", "gather", "gather*", "split", "eqnarray",
             "eqnarray*", "multline", "multline*", "alignat", "alignat*", "equation", "equation*",
             "alignedat"}
DOUBLE_STRUCK = {"R": "ℝ", "N": "ℕ", "Z": "ℤ", "Q": "ℚ", "C": "ℂ", "P": "ℙ", "H": "ℍ", "E": "𝔼"}
ASCII_OPS = {"-": "−", "*": "∗", "'": "′"}
REL_CHARS = set("=<>") | set(RELS.values())
BIN_CHARS = set("+−") | set(BINOPS.values())


# ---------------------------------------------------------------- 字句解析
TOKEN_RE = re.compile(r"\\([A-Za-z]+\*?|.)|(\s+)|(.)", re.S)


def tokenize(tex: str):
    out = []
    for m in TOKEN_RE.finditer(tex):
        if m.group(1) is not None:
            out.append(("cmd", m.group(1)))
        elif m.group(2) is not None:
            out.append(("ws", m.group(2)))
        else:
            out.append(("ch", m.group(3)))
    return out


# ---------------------------------------------------------------- 構文木
# 節点はタプル:
#   ("seq", [節点])  ("ch", 文字列, 種類)  種類 = var/num/op/rel/bin/up/txt/sym
#   ("frac", 分子, 分母, 線の有無)  ("rad", 中身, 次数|None)  ("scr", 土台, 下|None, 上|None)
#   ("nary", 記号, 下|None, 上|None, 中身)  ("func", 名前の節点, 引数)
#   ("limlow"/"limupp", 土台, 添字)  ("delim", 左, 右, 中身)  ("mat", 行[[セル]], 左, 右, cases?)
#   ("lines", [行])  ("acc", 結合文字, 中身)  ("bar", 中身, "top"|"bot")
#   ("group", 中身, 記号, 位置)  ("style", 書体, 中身)  ("box", 中身)  ("space", 文字)
class Parser:
    def __init__(self, tex: str):
        self.toks = tokenize(tex)
        self.i = 0

    # -- 基本操作
    def peek(self, skip_ws=True):
        j = self.i
        while skip_ws and j < len(self.toks) and self.toks[j][0] == "ws":
            j += 1
        return self.toks[j] if j < len(self.toks) else None

    def next(self, skip_ws=True):
        while skip_ws and self.i < len(self.toks) and self.toks[self.i][0] == "ws":
            self.i += 1
        if self.i >= len(self.toks):
            return None
        t = self.toks[self.i]
        self.i += 1
        return t

    def expect_group_raw(self) -> str:
        """{...} の中身を、そのままの文字列で取り出す（\\text 用）。"""
        t = self.next()
        if t is None:
            raise UnsupportedTeX("引数がありません")
        if t != ("ch", "{"):
            return t[1]
        depth, buf = 1, []
        while True:
            t = self.next(skip_ws=False)
            if t is None:
                raise UnsupportedTeX("{ が閉じていません")
            if t == ("ch", "{"):
                depth += 1
            elif t == ("ch", "}"):
                depth -= 1
                if depth == 0:
                    break
            buf.append(("\\" + t[1]) if t[0] == "cmd" else t[1])
        return "".join(buf)

    def arg(self):
        """引数 1 つ（{...} か 1 文字・1 命令）。"""
        t = self.peek()
        if t is None:
            raise UnsupportedTeX("引数がありません")
        if t == ("ch", "{"):
            self.next()
            body = self.seq(("}",))
            self.next()
            return body
        return self.atom()

    def optarg(self):
        t = self.peek()
        if t == ("ch", "["):
            self.next()
            body = self.seq(("]",))
            self.next()
            return body
        return None

    # -- 並び
    def seq(self, stops=(), stop_cmds=()):
        items = []
        while True:
            t = self.peek()
            if t is None:
                break
            if t[0] == "ch" and t[1] in stops:
                break
            if t[0] == "cmd" and t[1] in stop_cmds:
                break
            a = self.atom()
            if a is None:
                continue
            items.append(self.scripts(a))
        return ("seq", _merge(items))

    def scripts(self, base):
        sub = sup = None
        while True:
            t = self.peek()
            if t == ("ch", "_") and sub is None:
                self.next()
                sub = self.arg()
            elif t == ("ch", "^") and sup is None:
                self.next()
                sup = self.arg()
            elif t == ("ch", "'"):
                n = 0
                while self.peek(skip_ws=False) == ("ch", "'"):
                    self.next(skip_ws=False)
                    n += 1
                p = ("ch", "′" * n if n < 4 else "′" * n, "op")
                sup = p if sup is None else ("seq", [sup, p])
            else:
                break
        if sub is None and sup is None:
            return base
        if base[0] == "nary" and base[2] is None and base[3] is None:
            return ("nary", base[1], sub, sup, base[4])
        if base[0] == "fname" and base[2]:  # lim_{x→0} など（下に付く）
            node = base
            if sub is not None:
                node = ("limlow", node, sub)
            if sup is not None:
                node = ("limupp", node, sup)
            return node
        if base[0] == "group":
            node = base
            if sub is not None:
                node = ("limlow", node, sub)
            if sup is not None:
                node = ("limupp", node, sup)
            return node
        return ("scr", base, sub, sup)

    # -- 1 要素
    def atom(self):
        t = self.next()
        if t is None:
            return None
        kind, v = t
        if kind == "ch":
            if v == "{":
                body = self.seq(("}",))
                self.next()
                return body
            if v == "}":
                raise UnsupportedTeX("} が多すぎます")
            if v in ("^", "_"):
                # 土台のない添字（{}^{14}C など）
                arg = self.arg()
                return ("scr", ("seq", []), arg if v == "_" else None, arg if v == "^" else None)
            if v == "&":
                return ("ch", "&", "amp")
            if v == "~":
                return ("space", " ")
            if v.isdigit() or (v == "." and self.peek(skip_ws=False) and self.peek(skip_ws=False)[1].isdigit()):
                num = v
                while True:
                    p = self.peek(skip_ws=False)
                    if p and p[0] == "ch" and (p[1].isdigit() or (p[1] == "." and num[-1].isdigit())):
                        num += p[1]
                        self.next(skip_ws=False)
                    else:
                        break
                if num.endswith("."):
                    num = num[:-1]
                    self.i -= 1
                return ("ch", num, "num")
            if v.isalpha():
                return ("ch", v, "var")
            if v in "=<>":
                return ("ch", v, "rel")
            if v in "+-":
                return ("ch", ASCII_OPS.get(v, v), "bin")
            return ("ch", ASCII_OPS.get(v, v), "op")
        # 命令
        name = v
        if name in ("frac", "dfrac", "tfrac", "cfrac"):
            return ("frac", self.arg(), self.arg(), True)
        if name in ("binom", "dbinom", "tbinom"):
            return ("delim", "(", ")", ("frac", self.arg(), self.arg(), False))
        if name == "sqrt":
            deg = self.optarg()
            return ("rad", self.arg(), deg)
        if name == "left":
            left = self._delim_char()
            body = self.seq((), ("right",))
            if self.next() != ("cmd", "right"):
                raise UnsupportedTeX("\\left に対応する \\right がありません")
            right = self._delim_char()
            return ("delim", left, right, body)
        if name == "right":
            raise UnsupportedTeX("\\right が多すぎます")
        if name == "begin":
            return self._env(self.expect_group_raw().strip())
        if name in GREEK:
            return ("ch", GREEK[name], "var" if name[0].islower() else "up")
        if name in RELS:
            return ("ch", RELS[name], "rel")
        if name in BINOPS:
            return ("ch", BINOPS[name], "bin" if name != "bmod" else "up")
        if name in SYMBOLS:
            return ("ch", SYMBOLS[name], "sym")
        if name in SPACES:
            return ("space", SPACES[name])
        if name in NARY:
            return ("nary", NARY[name], None, None, None)
        if name in FUNCS:
            return ("fname", FUNC_TEXT.get(name, name), name in LIMIT_FUNCS)
        if name in ("operatorname", "operatorname*"):
            return ("fname", self.expect_group_raw().strip(), name.endswith("*"))
        if name == "pmod":
            return ("seq", [("ch", "(", "op"), ("ch", "mod", "up"), ("space", " "), self.arg(), ("ch", ")", "op")])
        if name in ACCENTS:
            return ("acc", ACCENTS[name], self.arg())
        if name == "overline":
            return ("bar", self.arg(), "top")
        if name == "underline":
            return ("bar", self.arg(), "bot")
        if name in ("overbrace", "underbrace"):
            return ("group", self.arg(), "⏞" if name == "overbrace" else "⏟",
                    "top" if name == "overbrace" else "bot")
        if name in ("overset", "stackrel"):
            top = self.arg()
            return ("limupp", self.arg(), top)
        if name == "underset":
            bot = self.arg()
            return ("limlow", self.arg(), bot)
        if name == "boxed":
            return ("box", self.arg())
        if name in STYLES:
            return ("style", STYLES[name], self.arg())
        if name in TEXTS:
            st = {"textbf": "bf", "textit": "it"}.get(name, "rm")
            return ("style", st, ("ch", self.expect_group_raw(), "txt"))
        if name in ("mathstrut", "phantom", "vphantom", "hphantom"):
            if name != "mathstrut":
                self.arg()
            return None
        if name in IGNORED:
            return None
        if name == "\\":
            return ("ch", "\n", "newline")
        raise UnsupportedTeX(f"\\{name} には対応していません")

    def _delim_char(self):
        t = self.next()
        if t is None:
            raise UnsupportedTeX("括弧がありません")
        if t[0] == "ch":
            return "" if t[1] == "." else t[1]
        return SYMBOLS.get(t[1], RELS.get(t[1], "")) if t[1] != "." else ""

    def _env(self, env):
        if env in MATRIX_ENVS:
            if env == "array":
                self.expect_group_raw()  # 列の指定は使わない
            rows = self._rows(env)
            l, r = MATRIX_ENVS[env]
            return ("mat", rows, l, r, env in ("cases", "dcases", "rcases"))
        if env in LINE_ENVS:
            if env.startswith("alignat") or env == "alignedat":
                self.expect_group_raw()
            rows = self._rows(env)
            return ("lines", [("seq", [c for cell in row for c in cell[1]]) for row in rows])
        raise UnsupportedTeX(f"{env} 環境には対応していません")

    def _rows(self, env):
        rows, row = [], []
        while True:
            cell = self.seq(("&",), ("\\", "end"))
            row.append(cell)
            t = self.next()
            if t is None:
                raise UnsupportedTeX(f"\\end{{{env}}} がありません")
            if t == ("ch", "&"):
                continue
            if t == ("cmd", "\\"):
                self.optarg()  # \\[2pt] などの行間指定
                rows.append(row)
                row = []
                continue
            if t == ("cmd", "end"):
                self.expect_group_raw()
                if any(c[1] for c in row) or len(row) > 1:
                    rows.append(row)
                return rows


def _merge(items):
    """数字・文字のあとの関数・大型演算子に、続く要素を中身として取り込む。"""
    out = []
    k = 0
    while k < len(items):
        it = items[k]
        if it[0] == "nary" and it[4] is None:
            body, k = _take_operand(items, k + 1)
            out.append(("nary", it[1], it[2], it[3], body))
            continue
        if it[0] in ("fname", "limlow", "limupp", "scr") and _is_func(it):
            if k + 1 < len(items) and not _is_breaker(items[k + 1]):
                out.append(("func", it, items[k + 1]))
                k += 2
                continue
            out.append(("func", it, ("seq", [])))
            k += 1
            continue
        out.append(it)
        k += 1
    return out


def _is_func(node):
    while node[0] in ("limlow", "limupp", "scr"):
        node = node[1]
    return node[0] == "fname"


def _is_breaker(node):
    return node[0] == "ch" and node[2] in ("rel", "bin", "newline", "amp")


def _take_operand(items, k):
    """\\sum の中身: 次の + − = などの手前まで。"""
    body = []
    while k < len(items) and not _is_breaker(items[k]):
        body.append(items[k])
        k += 1
    return ("seq", _merge(body)), k


def parse(tex: str):
    p = Parser(tex)
    node = p.seq()
    if p.peek() is not None:
        raise UnsupportedTeX(f"読めない記号があります: {p.peek()[1]}")
    # 最上位の \\ は複数行の式
    items = node[1]
    if any(n[0] == "ch" and n[2] == "newline" for n in items):
        rows, cur = [], []
        for n in items:
            if n[0] == "ch" and n[2] == "newline":
                rows.append(("seq", cur))
                cur = []
            else:
                cur.append(n)
        if cur:
            rows.append(("seq", cur))
        return ("lines", rows)
    return node


# ---------------------------------------------------------------- OMML
def _m(tag, parent=None, **attrs):
    el = etree.Element(f"{{{M_NS}}}{tag}") if parent is None else etree.SubElement(parent, f"{{{M_NS}}}{tag}")
    for k, v in attrs.items():
        el.set(f"{{{M_NS}}}{k}", v)
    return el


class OMML:
    def __init__(self, size_pt: float, color: str | None = None):
        self.size = size_pt
        self.color = color

    def run(self, parent, text, kind="var", style=None):
        r = _m("r", parent)
        sty = None
        scr = None
        if style in ("rm", "sf", "tt") or kind in ("up", "txt", "num") and style is None:
            sty = "p"
        if style == "bf":
            sty = "b"
        if style == "bfit":
            sty = "bi"
        if style == "it":
            sty = "i"
        if style in ("cal", "bb", "frak", "sf", "tt"):
            scr = {"cal": "script", "bb": "double-struck", "frak": "fraktur", "sf": "sans-serif",
                   "tt": "monospace"}[style]
        if kind == "txt" or sty or scr:
            rpr = _m("rPr", r)
            if kind == "txt":
                _m("nor", rpr)
            if scr:
                _m("scr", rpr, val=scr)
            if sty and kind != "txt":
                _m("sty", rpr, val=sty)
        a = etree.SubElement(r, f"{{{A_NS}}}rPr", lang="en-US", sz=str(int(self.size * 100)))
        if kind not in ("up", "txt", "num") and style not in ("rm", "bf", "sf", "tt") and kind == "var":
            a.set("i", "1")
        if style in ("bf", "bfit"):
            a.set("b", "1")
        if self.color:
            fill = etree.SubElement(a, f"{{{A_NS}}}solidFill")
            etree.SubElement(fill, f"{{{A_NS}}}srgbClr", val=self.color)
        etree.SubElement(a, f"{{{A_NS}}}latin", typeface="Cambria Math", panose="02040503050406030204",
                         pitchFamily="18", charset="0")
        t = _m("t", r)
        t.text = text
        if text != text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return r

    def emit(self, node, parent, style=None):
        k = node[0]
        if k == "seq":
            for n in node[1]:
                self.emit(n, parent, style)
        elif k == "ch":
            if node[2] in ("newline", "amp"):
                return
            self.run(parent, node[1], node[2], style)
        elif k == "space":
            if node[1]:
                self.run(parent, node[1], "up", style)
        elif k == "frac":
            f = _m("f", parent)
            if not node[3]:
                pr = _m("fPr", f)
                _m("type", pr, val="noBar")
            self.emit(node[1], _m("num", f), style)
            self.emit(node[2], _m("den", f), style)
        elif k == "rad":
            r = _m("rad", parent)
            pr = _m("radPr", r)
            deg = _m("deg", r)
            if node[2] is None:
                _m("degHide", pr, val="1")
            else:
                self.emit(node[2], deg, style)
            self.emit(node[1], _m("e", r), style)
        elif k == "scr":
            base, sub, sup = node[1], node[2], node[3]
            tag = "sSubSup" if sub is not None and sup is not None else ("sSub" if sub is not None else "sSup")
            s = _m(tag, parent)
            self.emit(base, _m("e", s), style)
            if sub is not None:
                self.emit(sub, _m("sub", s), style)
            if sup is not None:
                self.emit(sup, _m("sup", s), style)
        elif k == "nary":
            n = _m("nary", parent)
            pr = _m("naryPr", n)
            _m("chr", pr, val=node[1])
            _m("limLoc", pr, val="subSup" if node[1] in INTEGRALS else "undOvr")
            if node[2] is None:
                _m("subHide", pr, val="1")
            if node[3] is None:
                _m("supHide", pr, val="1")
            sub, sup = _m("sub", n), _m("sup", n)
            if node[2] is not None:
                self.emit(node[2], sub, style)
            if node[3] is not None:
                self.emit(node[3], sup, style)
            self.emit(node[4] or ("seq", []), _m("e", n), style)
        elif k == "func":
            f = _m("func", parent)
            self.emit(node[1], _m("fName", f), style)
            self.emit(node[2], _m("e", f), style)
        elif k == "fname":
            self.run(parent, node[1], "up", "rm")
        elif k in ("limlow", "limupp"):
            el = _m("limLow" if k == "limlow" else "limUpp", parent)
            self.emit(node[1], _m("e", el), style)
            self.emit(node[2], _m("lim", el), style)
        elif k == "delim":
            d = _m("d", parent)
            pr = _m("dPr", d)
            _m("begChr", pr, val=node[1])
            _m("endChr", pr, val=node[2])
            self.emit(node[3], _m("e", d), style)
        elif k == "mat":
            rows, l, r = node[1], node[2], node[3]
            target = parent
            if l or r:
                d = _m("d", parent)
                pr = _m("dPr", d)
                _m("begChr", pr, val=l)
                _m("endChr", pr, val=r)
                target = _m("e", d)
            m = _m("m", target)
            ncol = max(len(row) for row in rows) if rows else 1
            mpr = _m("mPr", m)
            mcs = _m("mcs", mpr)
            for _ in range(ncol):
                mc = _m("mc", mcs)
                mcpr = _m("mcPr", mc)
                _m("count", mcpr, val="1")
                _m("mcJc", mcpr, val="left" if node[4] else "center")
            for row in rows:
                mr = _m("mr", m)
                for c in range(ncol):
                    cell = row[c] if c < len(row) else ("seq", [])
                    self.emit(cell, _m("e", mr), style)
        elif k == "lines":
            arr = _m("eqArr", parent)
            for row in node[1]:
                self.emit(row, _m("e", arr), style)
        elif k == "acc":
            a = _m("acc", parent)
            pr = _m("accPr", a)
            _m("chr", pr, val=node[1])
            self.emit(node[2], _m("e", a), style)
        elif k == "bar":
            b = _m("bar", parent)
            pr = _m("barPr", b)
            _m("pos", pr, val=node[2])
            self.emit(node[1], _m("e", b), style)
        elif k == "group":
            g = _m("groupChr", parent)
            pr = _m("groupChrPr", g)
            _m("chr", pr, val=node[2])
            _m("pos", pr, val=node[3])
            _m("vertJc", pr, val="top" if node[3] == "bot" else "bot")
            self.emit(node[1], _m("e", g), style)
        elif k == "style":
            if node[1] == "bb" and node[2][0] in ("ch", "seq"):
                self.emit(node[2], parent, "bb")
            else:
                self.emit(node[2], parent, node[1])
        elif k == "box":
            b = _m("borderBox", parent)
            self.emit(node[1], _m("e", b), style)
        else:
            raise UnsupportedTeX(f"内部エラー: {k}")


def to_omml(tex: str, size_pt: float, color: str | None = None):
    """TeX → <m:oMathPara>（中央揃え）。扱えなければ UnsupportedTeX。"""
    node = parse(tex)
    para = _m("oMathPara")
    ppr = _m("oMathParaPr", para)
    _m("jc", ppr, val="centerGroup")
    om = _m("oMath", para)
    OMML(size_pt, color).emit(node, om)
    return para


# ---------------------------------------------------------------- 文中の数式（普通の文字に）
SUP, SUB = 30000, -25000


def to_runs(tex: str):
    """TeX → [(文字, 書式)]。書式: {"i": 斜体, "b": 太字, "bl": 上付き/下付きの位置}。

    文中の $...$ 用。分数は a/b、根号は √ などで近似する。読めなければ TeX をそのまま返す。
    """
    try:
        node = parse(tex)
    except UnsupportedTeX:
        return [(tex, {"i": True})]
    runs = []
    _runs(node, runs, {})
    # 同じ書式の隣り合うものをまとめる
    out = []
    for t, st in runs:
        if not t:
            continue
        if out and out[-1][1] == st:
            out[-1] = (out[-1][0] + t, st)
        else:
            out.append((t, st))
    return out or [("", {})]


def _simple(node):
    if node[0] == "ch":
        return True
    if node[0] == "seq":
        return len(node[1]) == 1 and _simple(node[1][0])
    if node[0] == "style":
        return _simple(node[2])
    return node[0] in ("scr",) and _simple(node[1])


def _runs(node, out, st):
    k = node[0]
    if k == "seq":
        prev = None
        for n in node[1]:
            # 先頭や (・= の直後の − は符号なので、前後を空けない
            unary = n[0] == "ch" and n[2] == "bin" and (
                prev is None or (prev[0] == "ch" and (prev[2] in ("rel", "bin") or prev[1] in "([{,")))
            _runs(("ch", n[1], "op") if unary else n, out, st)
            prev = n
    elif k == "ch":
        text, kind = node[1], node[2]
        if kind in ("newline",):
            out.append(("; ", dict(st)))
            return
        if kind == "amp":
            return
        if st.get("style") == "bb":
            text = "".join(DOUBLE_STRUCK.get(c, c) for c in text)
        s = {kk: v for kk, v in st.items() if kk != "style"}
        if kind == "var" and st.get("style") not in ("rm", "bf", "sf", "tt", "bb", "txt"):
            s["i"] = True
        if st.get("style") in ("bf", "bfit"):
            s["b"] = True
        if kind in ("rel", "bin") and "bl" not in st:
            text = f" {text} "
        out.append((text, s))
    elif k == "space":
        out.append((" " if node[1] else "", {kk: v for kk, v in st.items() if kk != "style"}))
    elif k == "frac":
        num, den = node[1], node[2]
        if _simple(num) and _simple(den):
            _runs(num, out, st)
            out.append(("/", _plain(st)))
            _runs(den, out, st)
        else:
            out.append(("(", _plain(st)))
            _runs(num, out, st)
            out.append((")/(", _plain(st)))
            _runs(den, out, st)
            out.append((")", _plain(st)))
    elif k == "rad":
        if node[2] is not None:
            _runs(node[2], out, {**st, "bl": SUP})
        out.append(("√", _plain(st)))
        if _simple(node[1]):
            _runs(node[1], out, st)
        else:
            out.append(("(", _plain(st)))
            _runs(node[1], out, st)
            out.append((")", _plain(st)))
    elif k == "scr":
        _runs(node[1], out, st)
        if node[2] is not None:
            _runs(node[2], out, {**st, "bl": SUB})
        if node[3] is not None:
            _runs(node[3], out, {**st, "bl": SUP})
    elif k == "nary":
        out.append((node[1], _plain(st)))
        if node[2] is not None:
            _runs(node[2], out, {**st, "bl": SUB})
        if node[3] is not None:
            _runs(node[3], out, {**st, "bl": SUP})
        if node[4] is not None:
            _runs(node[4], out, st)
    elif k == "func":
        _runs(node[1], out, st)
        if node[2][1]:
            out.append((" ", _plain(st)))
        _runs(node[2], out, st)
    elif k == "fname":
        out.append((node[1], _plain(st)))
    elif k == "limlow":
        _runs(node[1], out, st)
        _runs(node[2], out, {**st, "bl": SUB})
    elif k == "limupp":
        _runs(node[1], out, st)
        _runs(node[2], out, {**st, "bl": SUP})
    elif k == "delim":
        out.append((node[1], _plain(st)))
        _runs(node[3], out, st)
        out.append((node[2], _plain(st)))
    elif k == "mat":
        out.append((node[2] or "(", _plain(st)))
        for r, row in enumerate(node[1]):
            if r:
                out.append(("; ", _plain(st)))
            for c, cell in enumerate(row):
                if c:
                    out.append((", ", _plain(st)))
                _runs(cell, out, st)
        out.append((node[3] or ")", _plain(st)))
    elif k == "lines":
        for r, row in enumerate(node[1]):
            if r:
                out.append(("; ", _plain(st)))
            _runs(row, out, st)
    elif k == "acc":
        start = len(out)
        _runs(node[2], out, st)
        if len(out) > start:
            t, s = out[-1]
            out[-1] = (t + node[1], s)
    elif k == "bar":
        start = len(out)
        _runs(node[1], out, st)
        mark = "\u0305" if node[2] == "top" else "\u0332"
        for j in range(start, len(out)):
            t, s = out[j]
            out[j] = ("".join(c + mark for c in t), s)
    elif k == "group":
        _runs(node[1], out, st)
    elif k == "style":
        inner = node[2]
        if inner[0] == "ch" and inner[2] == "txt":
            s = _plain(st)
            if node[1] == "bf":
                s["b"] = True
            if node[1] == "it":
                s["i"] = True
            out.append((inner[1], s))
        else:
            _runs(inner, out, {**st, "style": node[1]})
    elif k == "box":
        out.append(("[", _plain(st)))
        _runs(node[1], out, st)
        out.append(("]", _plain(st)))


def _plain(st):
    return {k: v for k, v in st.items() if k == "bl"}
