r"""纯 Python 原生可编辑 OMML 数学公式（<m:oMath>）与多 Run 语法高亮代码块引擎。

设计原则：
1. 零 TeXLive / 零 Pandoc / 零 Pygments 外部依赖，解析、OMML 生成、网页槽位注入与渲染 100% 纯标准库（兼容 python -S）；
2. 内置最大长度、最大递归深度（24）、最大 AST 节点数（500）及 XML 1.0 控制字符清洗护栏；
3. 矩阵与 \left...\right 严格透传多停止符；<m:nary> 绑定后续主项并附 <m:ctrlPr>；
4. 代码分词按语言分别编译注释规则并支持跨行三引号/块注释，杜绝 Rust #、Python //、JS -- 误吞。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from html import escape as html_escape
from html.parser import HTMLParser
import re
from typing import Any
from xml.sax.saxutils import escape as xml_escape

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
_NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

_MAX_LATEX_CHARS = 4096
_MAX_RECURSION_DEPTH = 24
_MAX_AST_NODES = 500
_MAX_CODE_CHARS = 32_000
_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _clean_xml_text(raw: Any) -> str:
    return _XML_CTRL_RE.sub("", str(raw if raw is not None else ""))


_GREEK_AND_SYMBOLS: dict[str, str] = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ",
    "tau": "τ", "upsilon": "υ", "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    "pm": "±", "mp": "∓", "times": "×", "cdot": "·", "div": "÷", "neq": "≠", "ne": "≠",
    "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "approx": "≈", "equiv": "≡", "sim": "∼",
    "propto": "∝", "infty": "∞", "partial": "∂", "nabla": "∇", "in": "∈", "notin": "∉",
    "subset": "⊂", "subseteq": "⊆", "supset": "⊃", "supseteq": "⊇", "cup": "∪", "cap": "∩",
    "forall": "∀", "exists": "∃", "to": "→", "rightarrow": "→", "leftarrow": "←",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "leftrightarrow": "↔", "Leftrightarrow": "⇔",
    "dots": "…", "ldots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱",
    "quad": "  ", "qquad": "    ", ",": " ", ";": " ", " ": " ",
    "{": "{", "}": "}", "%": "%", "_": "_", "&": "&", "|": "‖",
}
_NARY_OPS: dict[str, str] = {
    "sum": "∑", "int": "∫", "iint": "∬", "oint": "∮", "prod": "∏", "bigcup": "⋃", "bigcap": "⋂",
}
_ACCENT_OPS: dict[str, str] = {
    "hat": "^", "bar": "¯", "vec": "→", "tilde": "~", "dot": "˙", "ddot": "¨", "overline": "¯",
}
_TEXT_FUNCS: frozenset[str] = frozenset({
    "lim", "log", "ln", "exp", "sin", "cos", "tan", "cot", "sec", "csc",
    "max", "min", "sup", "inf", "arg", "det", "dim", "Pr", "softmax",
})
_MATRIX_DELIMS: dict[str, tuple[str, str]] = {
    "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"),
    "vmatrix": ("|", "|"), "matrix": ("", ""),
}


@dataclass
class _Node:
    kind: str
    value: str = ""
    children: list[_Node] = field(default_factory=list)
    meta: dict[str, str] = field(default_factory=dict)


class _LatexParser:
    def __init__(self, src: str) -> None:
        cleaned = _clean_xml_text(src)
        if len(cleaned) > _MAX_LATEX_CHARS:
            raise ValueError(f"LaTeX 公式长度超过安全上限（{_MAX_LATEX_CHARS} 字符）。")
        self.src = cleaned
        self.n = len(cleaned)
        self.pos = 0
        self.node_count = 0
        self.unsupported: list[str] = []

    def _mk(self, kind: str, value: str = "", children: list[_Node] | None = None, **meta: str) -> _Node:
        self.node_count += 1
        if self.node_count > _MAX_AST_NODES:
            raise ValueError(f"LaTeX 公式 AST 节点数超过安全上限（{_MAX_AST_NODES}）。")
        return _Node(kind=kind, value=value, children=list(children or ()), meta=meta)

    def _skip_ws(self) -> None:
        while self.pos < self.n and self.src[self.pos] in " \t\r\n":
            self.pos += 1

    def _read_cmd(self) -> str:
        self.pos += 1
        if self.pos >= self.n:
            return ""
        if not self.src[self.pos].isalpha():
            ch = self.src[self.pos]
            self.pos += 1
            return ch
        start = self.pos
        while self.pos < self.n and self.src[self.pos].isalpha():
            self.pos += 1
        return self.src[start:self.pos]

    def _read_braced_raw(self) -> str:
        self._skip_ws()
        if self.pos >= self.n or self.src[self.pos] != "{":
            return ""
        self.pos += 1
        depth = 1
        start = self.pos
        while self.pos < self.n and depth > 0:
            ch = self.src[self.pos]
            if ch == "\\" and self.pos + 1 < self.n:
                self.pos += 2
                continue
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    res = self.src[start:self.pos]
                    self.pos += 1
                    return res
            self.pos += 1
        return self.src[start:self.pos]

    def _at_stop(self, stop_chars: str, stop_tokens: tuple[str, ...]) -> bool:
        if self.pos >= self.n:
            return True
        if stop_chars and self.src[self.pos] in stop_chars:
            return True
        return any(tok and self.src.startswith(tok, self.pos) for tok in stop_tokens)

    def _parse_single_unit(self, depth: int, stop_chars: str = "", stop_tokens: tuple[str, ...] = ()) -> _Node | None:
        self._skip_ws()
        if self._at_stop(stop_chars, stop_tokens):
            return None
        atom = self._parse_atom(depth + 1, outer_stop_chars=stop_chars)
        if atom is None:
            return None
        sub_node: _Node | None = None
        sup_node: _Node | None = None
        while True:
            self._skip_ws()
            if self.pos < self.n and self.src[self.pos] == "_" and sub_node is None:
                self.pos += 1
                sub_node = self._parse_arg(depth + 1)
            elif self.pos < self.n and self.src[self.pos] == "^" and sup_node is None:
                self.pos += 1
                sup_node = self._parse_arg(depth + 1)
            else:
                break
        if atom.kind == "nary":
            # 绑定紧随其后的首个被积/被求和主项到 <m:e>（防 PowerPoint 显示空虚线框）
            body_el: _Node | None = None
            self._skip_ws()
            if not self._at_stop(stop_chars, stop_tokens) and self.pos < self.n and self.src[self.pos] not in "+-=<>,;)":
                body_el = self._parse_single_unit(depth + 1, stop_chars=stop_chars, stop_tokens=stop_tokens)
            atom.children = [
                sub_node or self._mk("seq"),
                sup_node or self._mk("seq"),
                body_el or self._mk("seq"),
            ]
            return atom
        if sub_node and sup_node:
            return self._mk("subsup", children=[atom, sub_node, sup_node])
        if sub_node:
            return self._mk("sub", children=[atom, sub_node])
        if sup_node:
            return self._mk("sup", children=[atom, sup_node])
        return atom

    def parse_seq(self, depth: int = 0, stop_chars: str = "", stop_tokens: tuple[str, ...] = ()) -> _Node:
        if depth > _MAX_RECURSION_DEPTH:
            raise ValueError(f"LaTeX 公式嵌套深度超过安全上限（{_MAX_RECURSION_DEPTH} 层）。")
        items: list[_Node] = []
        while self.pos < self.n:
            self._skip_ws()
            if self._at_stop(stop_chars, stop_tokens):
                break
            unit = self._parse_single_unit(depth, stop_chars=stop_chars, stop_tokens=stop_tokens)
            if unit is not None:
                items.append(unit)
        return self._mk("seq", children=items)

    def _parse_arg(self, depth: int) -> _Node:
        self._skip_ws()
        if self.pos >= self.n:
            return self._mk("seq")
        if self.src[self.pos] == "{":
            self.pos += 1
            node = self.parse_seq(depth + 1, stop_chars="}")
            if self.pos < self.n and self.src[self.pos] == "}":
                self.pos += 1
            return node
        atom = self._parse_atom(depth + 1)
        return atom if atom is not None else self._mk("seq")

    def _parse_optional_bracket(self, depth: int) -> _Node | None:
        self._skip_ws()
        if self.pos < self.n and self.src[self.pos] == "[":
            self.pos += 1
            node = self.parse_seq(depth + 1, stop_chars="]")
            if self.pos < self.n and self.src[self.pos] == "]":
                self.pos += 1
            return node
        return None

    def _parse_atom(self, depth: int, outer_stop_chars: str = "") -> _Node | None:
        if depth > _MAX_RECURSION_DEPTH:
            raise ValueError(f"LaTeX 公式嵌套深度超过安全上限（{_MAX_RECURSION_DEPTH} 层）。")
        self._skip_ws()
        if self.pos >= self.n:
            return None
        ch = self.src[self.pos]
        if ch == "{":
            self.pos += 1
            node = self.parse_seq(depth + 1, stop_chars="}")
            if self.pos < self.n and self.src[self.pos] == "}":
                self.pos += 1
            return node
        if ch == "}":
            # 若属于外层停止符，留给调用方闭合
            if "}" in outer_stop_chars:
                return None
            self.pos += 1
            return None
        if ch == "\\":
            cmd = self._read_cmd()
            if cmd in ("frac", "dfrac", "tfrac"):
                num = self._parse_arg(depth + 1)
                den = self._parse_arg(depth + 1)
                return self._mk("frac", children=[num, den])
            if cmd == "sqrt":
                deg = self._parse_optional_bracket(depth + 1)
                rad = self._parse_arg(depth + 1)
                return self._mk("rad", children=[rad, deg] if deg is not None else [rad])
            if cmd in _NARY_OPS:
                return self._mk("nary", value=_NARY_OPS[cmd])
            if cmd in _ACCENT_OPS:
                arg = self._parse_arg(depth + 1)
                return self._mk("acc", value=_ACCENT_OPS[cmd], children=[arg])
            if cmd in ("text", "mathrm", "mathbf", "operatorname"):
                raw = self._read_braced_raw()
                return self._mk("text", value=raw, style=("bold" if cmd == "mathbf" else "normal"))
            if cmd == "left":
                self._skip_ws()
                beg = self._read_delim()
                # 透传外层 stop_chars（如 '}'），避免缺 \right 时吞掉外层 \frac 闭合括号
                inner = self.parse_seq(depth + 1, stop_chars=outer_stop_chars, stop_tokens=("\\right",))
                end = ""
                if self.src.startswith("\\right", self.pos):
                    self.pos += 6
                    self._skip_ws()
                    end = self._read_delim()
                else:
                    self.unsupported.append("\\left(unclosed)")
                return self._mk("delim", children=[inner], beg=beg, end=end)
            if cmd == "begin":
                env = self._read_braced_raw().strip()
                end_tok = f"\\end{{{env}}}"
                if env in _MATRIX_DELIMS:
                    rows = self._parse_matrix_rows(depth + 1, end_tok)
                    if self.src.startswith(end_tok, self.pos):
                        self.pos += len(end_tok)
                    else:
                        self.unsupported.append(f"\\begin{{{env}}}(unclosed)")
                    if not rows:
                        rows = [self._mk("mrow", children=[self._mk("seq")])]
                    beg, end = _MATRIX_DELIMS[env]
                    mat = self._mk("matrix", children=rows)
                    return self._mk("delim", children=[mat], beg=beg, end=end) if (beg or end) else mat
                self.unsupported.append(f"\\begin{{{env}}}")
                inner = self.parse_seq(depth + 1, stop_chars=outer_stop_chars, stop_tokens=(end_tok,))
                if self.src.startswith(end_tok, self.pos):
                    self.pos += len(end_tok)
                return inner
            if cmd in _GREEK_AND_SYMBOLS:
                return self._mk("run", value=_GREEK_AND_SYMBOLS[cmd])
            if cmd in _TEXT_FUNCS:
                return self._mk("text", value=cmd, style="normal")
            if cmd == "\\":
                return self._mk("run", value=" ")
            if cmd:
                self.unsupported.append(f"\\{cmd}")
                return self._mk("text", value=f"\\{cmd}", style="normal")
            return None

        self.pos += 1
        return self._mk("run", value=ch)

    def _read_delim(self) -> str:
        if self.pos >= self.n:
            return ""
        ch = self.src[self.pos]
        if ch == ".":
            self.pos += 1
            return ""
        if ch == "\\":
            cmd = self._read_cmd()
            return _GREEK_AND_SYMBOLS.get(cmd, cmd)
        self.pos += 1
        return ch

    def _parse_matrix_rows(self, depth: int, end_tok: str) -> list[_Node]:
        rows: list[_Node] = []
        cur_cells: list[_Node] = []
        while self.pos < self.n:
            self._skip_ws()
            if self.src.startswith(end_tok, self.pos):
                break
            # 同时传 "\\" 与 end_tok 作为停止符，杜绝矩阵吞噬 \end{...} 之后内容
            cell = self.parse_seq(depth + 1, stop_chars="&", stop_tokens=("\\\\", end_tok))
            cur_cells.append(cell)
            self._skip_ws()
            if self.pos < self.n and self.src[self.pos] == "&":
                self.pos += 1
                continue
            if self.src.startswith("\\\\", self.pos):
                self.pos += 2
                rows.append(self._mk("mrow", children=cur_cells))
                cur_cells = []
                continue
            break
        if cur_cells:
            rows.append(self._mk("mrow", children=cur_cells))
        return rows


def _omml_run(text: str, *, normal: bool = False, bold: bool = False) -> str:
    safe = xml_escape(_clean_xml_text(text))
    rpr = ""
    if normal or bold:
        sty = "b" if bold else "p"
        rpr = f'<m:rPr><m:sty m:val="{sty}"/></m:rPr>'
    return f"<m:r>{rpr}<m:t>{safe}</m:t></m:r>"


def _ast_to_omml(node: _Node) -> str:
    k = node.kind
    if k == "seq":
        return "".join(_ast_to_omml(ch) for ch in node.children)
    if k == "run":
        return _omml_run(node.value)
    if k == "text":
        return _omml_run(node.value, normal=True, bold=(node.meta.get("style") == "bold"))
    if k == "frac":
        num = _ast_to_omml(node.children[0])
        den = _ast_to_omml(node.children[1])
        return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"
    if k == "rad":
        rad = _ast_to_omml(node.children[0])
        if len(node.children) == 2:
            deg = _ast_to_omml(node.children[1])
            return f"<m:rad><m:deg>{deg}</m:deg><m:e>{rad}</m:e></m:rad>"
        return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{rad}</m:e></m:rad>'
    if k == "sub":
        return f"<m:sSub><m:e>{_ast_to_omml(node.children[0])}</m:e><m:sub>{_ast_to_omml(node.children[1])}</m:sub></m:sSub>"
    if k == "sup":
        return f"<m:sSup><m:e>{_ast_to_omml(node.children[0])}</m:e><m:sup>{_ast_to_omml(node.children[1])}</m:sup></m:sSup>"
    if k == "subsup":
        return (
            f"<m:sSubSup><m:e>{_ast_to_omml(node.children[0])}</m:e>"
            f"<m:sub>{_ast_to_omml(node.children[1])}</m:sub>"
            f"<m:sup>{_ast_to_omml(node.children[2])}</m:sup></m:sSubSup>"
        )
    if k == "nary":
        op = xml_escape(_clean_xml_text(node.value))
        sub_s = _ast_to_omml(node.children[0]) if len(node.children) >= 1 else ""
        sup_s = _ast_to_omml(node.children[1]) if len(node.children) >= 2 else ""
        body_s = _ast_to_omml(node.children[2]) if len(node.children) >= 3 else ""
        sub_hide = '<m:subHide m:val="1"/>' if not sub_s else ""
        sup_hide = '<m:supHide m:val="1"/>' if not sup_s else ""
        return (
            f'<m:nary><m:naryPr><m:chr m:val="{op}"/>{sub_hide}{sup_hide}</m:naryPr>'
            f"<m:sub>{sub_s}</m:sub><m:sup>{sup_s}</m:sup><m:e>{body_s}</m:e></m:nary>"
        )
    if k == "acc":
        ch = xml_escape(_clean_xml_text(node.value))
        return f'<m:acc><m:accPr><m:chr m:val="{ch}"/></m:accPr><m:e>{_ast_to_omml(node.children[0])}</m:e></m:acc>'
    if k == "delim":
        beg = xml_escape(_clean_xml_text(node.meta.get("beg", "(")))
        end = xml_escape(_clean_xml_text(node.meta.get("end", ")")))
        return f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{_ast_to_omml(node.children[0])}</m:e></m:d>'
    if k == "matrix":
        rows_xml = "".join(
            "<m:mr>" + "".join(f"<m:e>{_ast_to_omml(c)}</m:e>" for c in r.children) + "</m:mr>"
            for r in node.children
        )
        return f"<m:m>{rows_xml}</m:m>"
    return ""


def _ast_to_html(node: _Node) -> str:
    k = node.kind
    if k == "seq":
        return "".join(_ast_to_html(ch) for ch in node.children)
    if k == "run":
        v = _clean_xml_text(node.value)
        if v.isalpha() and len(v) == 1 and ord(v) < 128:
            return f"<i>{html_escape(v)}</i>"
        return html_escape(v)
    if k == "text":
        tag = "b" if node.meta.get("style") == "bold" else "span"
        return f'<{tag} style="font-style:normal;">{html_escape(_clean_xml_text(node.value))}</{tag}>'
    if k == "frac":
        return (
            '<span class="yf-mfrac" style="display:inline-flex;flex-direction:column;align-items:center;vertical-align:middle;margin:0 0.14em;line-height:1.05;">'
            f'<span style="border-bottom:1.5px solid currentColor;padding:0 0.2em;">{_ast_to_html(node.children[0])}</span>'
            f'<span style="padding:0 0.2em;">{_ast_to_html(node.children[1])}</span></span>'
        )
    if k == "rad":
        deg = f'<sup style="font-size:0.65em;">{_ast_to_html(node.children[1])}</sup>' if len(node.children) == 2 else ""
        return f'{deg}√<span style="border-top:1.5px solid currentColor;padding:0 0.14em;">{_ast_to_html(node.children[0])}</span>'
    if k == "sub":
        return f"{_ast_to_html(node.children[0])}<sub>{_ast_to_html(node.children[1])}</sub>"
    if k == "sup":
        return f"{_ast_to_html(node.children[0])}<sup>{_ast_to_html(node.children[1])}</sup>"
    if k == "subsup":
        return f"{_ast_to_html(node.children[0])}<sub>{_ast_to_html(node.children[1])}</sub><sup>{_ast_to_html(node.children[2])}</sup>"
    if k == "nary":
        sub_h = f"<sub>{_ast_to_html(node.children[0])}</sub>" if len(node.children) >= 1 and node.children[0].children else ""
        sup_h = f"<sup>{_ast_to_html(node.children[1])}</sup>" if len(node.children) >= 2 and node.children[1].children else ""
        body_h = _ast_to_html(node.children[2]) if len(node.children) >= 3 else ""
        return f'<span style="font-size:1.25em;">{html_escape(_clean_xml_text(node.value))}</span>{sub_h}{sup_h}{body_h}'
    if k == "acc":
        return f"{_ast_to_html(node.children[0])}{html_escape(_clean_xml_text(node.value))}"
    if k == "delim":
        return f"{html_escape(_clean_xml_text(node.meta.get('beg', '')))}{_ast_to_html(node.children[0])}{html_escape(_clean_xml_text(node.meta.get('end', '')))}"
    if k == "matrix":
        rows = "".join(
            "<tr>" + "".join(f'<td style="padding:2px 8px;text-align:center;">{_ast_to_html(c)}</td>' for c in r.children) + "</tr>"
            for r in node.children
        )
        return f'<table style="display:inline-table;vertical-align:middle;border-collapse:collapse;">{rows}</table>'
    return ""


def latex_to_omml_xml(latex: str) -> dict[str, Any]:
    """将常见 LaTeX 数学公式转为标准 ECMA-376 `<a14:m><m:oMathPara><m:oMath>` 片段（纯标准库）。"""
    clean = _clean_xml_text(latex).strip()
    if clean.startswith("$$") and clean.endswith("$$") and len(clean) >= 4:
        clean = clean[2:-2].strip()
    elif clean.startswith("$") and clean.endswith("$") and len(clean) >= 2:
        clean = clean[1:-1].strip()
    if not clean:
        raise ValueError("LaTeX 公式为空。")
    parser = _LatexParser(clean)
    ast = parser.parse_seq()
    inner = _ast_to_omml(ast)
    omml = (
        f'<a14:m xmlns:a14="{_NS_A14}" xmlns:m="{_NS_M}">'
        f"<m:oMathPara><m:oMath>{inner}</m:oMath></m:oMathPara>"
        "</a14:m>"
    )
    return {
        "ok": True,
        "latex": clean,
        "omml_xml": omml,
        "html": _ast_to_html(ast),
        "unsupported_macros": list(dict.fromkeys(parser.unsupported)),
        "node_count": parser.node_count,
    }


def render_math_html(latex: str, *, display: bool = True, caption: str = "") -> str:
    """将 LaTeX 渲染为离线网页零外链安全 HTML 数学排版块。"""
    parsed = latex_to_omml_xml(latex)
    cap_clean = _clean_xml_text(caption).strip()
    cap_html = (
        f'<div style="font-size:0.62em;opacity:0.75;margin-top:8px;">{html_escape(cap_clean)}</div>'
        if cap_clean
        else ""
    )
    if display:
        return (
            '<div class="yf-math-block" style="font-family:\'Cambria Math\',Georgia,serif;'
            'text-align:center;padding:12px 18px;font-size:34px;line-height:1.35;">'
            f'{parsed["html"]}{cap_html}</div>'
        )
    return f'<span class="yf-math-inline" style="font-family:\'Cambria Math\',Georgia,serif;">{parsed["html"]}</span>'


def _make_math_rpr(etree_mod: Any, font_sz: int, ink_hex: str) -> Any:
    a_rpr = etree_mod.Element(f"{{{_NS_A}}}rPr")
    a_rpr.set("sz", str(font_sz))
    sf = etree_mod.SubElement(a_rpr, f"{{{_NS_A}}}solidFill")
    sc = etree_mod.SubElement(sf, f"{{{_NS_A}}}srgbClr")
    sc.set("val", ink_hex)
    lat = etree_mod.SubElement(a_rpr, f"{{{_NS_A}}}latin")
    lat.set("typeface", "Cambria Math")
    return a_rpr


def add_native_math_block(
    slide: Any,
    spec: dict[str, Any],
    px: float,
    py: float,
    *,
    palette: dict[str, Any] | None = None,
) -> Any:
    """向幻灯片写入 PowerPoint/WPS 原生可双击编辑的 OMML 数学公式文本框（附 <m:ctrlPr> 字号缩放）。"""
    from lxml import etree
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Pt

    latex = _clean_xml_text(spec.get("latex") or "").strip()
    box = spec.get("box")
    if not isinstance(box, (list, tuple)) or len(box) != 4:
        raise ValueError(f"数学公式 {spec.get('id') or ''} 缺少合法 box 坐标。")
    parsed = latex_to_omml_xml(latex)
    x, y, w, h = [float(v) for v in box]
    tb = slide.shapes.add_textbox(round(x * px), round(y * py), max(1, round(w * px)), max(1, round(h * py)))
    tb.name = f"math-{_clean_xml_text(spec.get('id') or 'eq')}"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER

    omml_el = etree.fromstring(parsed["omml_xml"])
    sem = (palette or {}).get("semantic") or {}
    ink_hex = str(spec.get("color") or sem.get("text_primary") or "#181615").strip().lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", ink_hex):
        ink_hex = "181615"
    font_sz = max(1400, round(float(spec.get("font_pt") or 22.0) * 100))

    # 为 run 与大型结构 pr 写入字号/色值（让 ∑/√/分式线/括号随 font_pt 等比缩放）
    for mr in omml_el.findall(f".//{{{_NS_M}}}r"):
        insert_pos = 1 if (len(mr) > 0 and mr[0].tag == f"{{{_NS_M}}}rPr") else 0
        mr.insert(insert_pos, _make_math_rpr(etree, font_sz, ink_hex))
    for pr_tag in ("fPr", "naryPr", "radPr", "dPr", "sSubPr", "sSupPr", "sSubSupPr"):
        for pr_el in omml_el.findall(f".//{{{_NS_M}}}{pr_tag}"):
            if pr_el.find(f"{{{_NS_M}}}ctrlPr") is None:
                ctrl = etree.SubElement(pr_el, f"{{{_NS_M}}}ctrlPr")
                ctrl.append(_make_math_rpr(etree, font_sz, ink_hex))

    # 桌面 Microsoft PowerPoint 2016–365 实测：<a:p> 内若外包 <mc:AlternateContent> 会导致整段公式渲染为空白，
    # 直接在 <a:p> 内挂载 <a14:m><m:oMathPara>...</m:oMathPara></a14:m> 并补 <a:endParaRPr> 可 100% 原生清晰渲染与双击编辑。
    math_para = omml_el.find(f"{{{_NS_M}}}oMathPara")
    if math_para is not None and math_para.find(f"{{{_NS_M}}}oMathParaPr") is None:
        m_pr = etree.Element(f"{{{_NS_M}}}oMathParaPr")
        jc = etree.SubElement(m_pr, f"{{{_NS_M}}}jc")
        jc.set(f"{{{_NS_M}}}val", "centerGroup")
        math_para.insert(0, m_pr)
    for rpr in omml_el.findall(f".//{{{_NS_A}}}rPr"):
        if not rpr.get("lang"):
            rpr.set("lang", "en-US")
    p._p.append(omml_el)
    end_rpr = etree.Element(f"{{{_NS_A}}}endParaRPr", lang="en-US", sz=str(font_sz))
    p._p.append(end_rpr)

    caption = _clean_xml_text(spec.get("caption") or "").strip()
    if caption:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = caption
        r2.font.size = Pt(14.0)
        r2.font.color.rgb = RGBColor.from_string(ink_hex)
    return tb


# ---------------------------------------------------------------------------
# 原生语法高亮代码块引擎（按语言编译词法规则 + 跨行三引号/块注释状态机）
# ---------------------------------------------------------------------------

_LANG_KEYWORDS: dict[str, frozenset[str]] = {
    "python": frozenset({
        "def", "class", "return", "if", "elif", "else", "for", "while", "in", "import", "from", "as",
        "try", "except", "finally", "with", "yield", "async", "await", "pass", "break", "continue",
        "True", "False", "None", "and", "or", "not", "is", "lambda", "raise", "assert",
    }),
    "javascript": frozenset({
        "function", "const", "let", "var", "return", "if", "else", "for", "while", "of", "in", "import",
        "export", "from", "default", "class", "extends", "new", "try", "catch", "finally", "async",
        "await", "true", "false", "null", "undefined", "throw", "switch", "case", "break",
    }),
    "typescript": frozenset({
        "function", "const", "let", "var", "return", "if", "else", "for", "while", "of", "in", "import",
        "export", "from", "default", "class", "interface", "type", "enum", "extends", "implements", "new",
        "try", "catch", "async", "await", "true", "false", "null", "undefined", "readonly", "as",
    }),
    "rust": frozenset({
        "fn", "let", "mut", "pub", "struct", "enum", "impl", "trait", "for", "in", "while", "loop",
        "if", "else", "match", "return", "use", "mod", "crate", "self", "Self", "async", "await",
        "true", "false", "Some", "None", "Ok", "Err", "where", "const", "static",
    }),
    "go": frozenset({
        "func", "package", "import", "type", "struct", "interface", "var", "const", "return", "if", "else",
        "for", "range", "switch", "case", "default", "go", "defer", "chan", "select", "map", "true", "false", "nil",
    }),
    "sql": frozenset({
        "SELECT", "FROM", "WHERE", "JOIN", "LEFT", "RIGHT", "INNER", "ON", "GROUP", "BY", "ORDER",
        "HAVING", "LIMIT", "INSERT", "INTO", "VALUES", "UPDATE", "SET", "DELETE", "CREATE", "TABLE",
        "AS", "AND", "OR", "NOT", "IN", "NULL", "COUNT", "SUM", "AVG", "DISTINCT",
    }),
    "bash": frozenset({
        "if", "then", "else", "elif", "fi", "for", "in", "do", "done", "while", "case", "esac",
        "function", "export", "local", "return", "exit", "echo", "set", "cd",
    }),
    "c": frozenset({
        "int", "float", "double", "char", "void", "bool", "const", "static", "struct", "enum", "typedef",
        "return", "if", "else", "for", "while", "switch", "case", "break", "continue", "sizeof", "NULL",
    }),
}
_LANG_ALIASES = {
    "py": "python", "js": "javascript", "ts": "typescript", "rs": "rust",
    "sh": "bash", "shell": "bash", "powershell": "bash", "ps1": "bash",
    "cpp": "c", "c++": "c", "json": "json",
}

_SYNTAX_DARK = {
    "bg": "171513", "border": "38332E", "hl_row": "2C251E", "lineno": "8C857B",
    "plain": "F3EFE7", "keyword": "E88D5A", "string": "87C38F", "comment": "9A9389",
    "number": "E5C07B", "type": "7CB7D9", "operator": "D9A066",
}
_SYNTAX_LIGHT = {
    "bg": "F7F4EE", "border": "D5CFC4", "hl_row": "EFE6D8", "lineno": "7A746C",
    "plain": "1D1916", "keyword": "A63A1F", "string": "1E664B", "comment": "6E6962",
    "number": "1F4E8C", "type": "6B3D7A", "operator": "8C4A1D",
}

_LANG_REGEX_CACHE: dict[str, re.Pattern[str]] = {}


def _get_lang_regex(lang_key: str) -> re.Pattern[str]:
    if lang_key in _LANG_REGEX_CACHE:
        return _LANG_REGEX_CACHE[lang_key]
    parts: list[str] = []
    # 字符串必须先于注释（保住字符串内 # / // / --），按语言仅纳入合法注释语法
    if lang_key == "sql":
        parts.append(r"(?P<string>'(?:''|[^'\n])*'|\"(?:\\.|[^\"\\\n])*\")")
        parts.append(r"(?P<comment>--[^\n]*)")
    elif lang_key in ("python", "bash", "yaml"):
        parts.append(r'(?P<string>"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')')
        parts.append(r"(?P<comment>#[^\n]*)")
    elif lang_key in ("javascript", "typescript", "rust", "go", "c"):
        parts.append(r'(?P<string>"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\'|`(?:\\.|[^`\\\n])*`)')
        # 仅匹配非协议头后的 //（避免裸 https:// 误判）
        parts.append(r"(?P<comment>(?<!:)//[^\n]*)")
    else:
        parts.append(r'(?P<string>"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\')')
    parts.append(r"(?P<number>\b0x[0-9a-fA-F]+\b|\b\d+(?:\.\d+)?\b)")
    parts.append(r"(?P<ident>\b[A-Za-z_][A-Za-z0-9_]*\b)")
    rx = re.compile("|".join(parts))
    _LANG_REGEX_CACHE[lang_key] = rx
    return rx


def _tokenize_single_line(line: str, lang_key: str, kws: frozenset[str], is_sql: bool) -> list[tuple[str, str]]:
    rx = _get_lang_regex(lang_key)
    toks: list[tuple[str, str]] = []
    pos = 0
    for m in rx.finditer(line):
        if m.start() > pos:
            toks.append(("plain", line[pos : m.start()]))
        kind = m.lastgroup or "plain"
        txt = m.group(0)
        if kind == "ident":
            if (txt.upper() in kws) if is_sql else (txt in kws):
                toks.append(("keyword", txt))
            elif txt[0].isupper() and len(txt) >= 2 and not txt.isupper():
                toks.append(("type", txt))
            else:
                toks.append(("plain", txt))
        else:
            toks.append((kind, txt))
        pos = m.end()
    if pos < len(line):
        toks.append(("plain", line[pos:]))
    return toks or [("plain", "")]


def tokenize_code(code: str, language: str = "python") -> list[list[tuple[str, str]]]:
    """按语言准确词法着色（含跨行 Python 三引号与 C/JS/Rust /*...*/ 块注释状态机，清洗控制符）。"""
    raw = _clean_xml_text(code).replace("\r\n", "\n").replace("\r", "\n")[:_MAX_CODE_CHARS]
    lang_key = _LANG_ALIASES.get(str(language or "text").strip().lower(), str(language or "text").strip().lower())
    kws = _LANG_KEYWORDS.get(lang_key, frozenset())
    is_sql = lang_key == "sql"
    has_triple = lang_key == "python"
    has_block_comment = lang_key in ("javascript", "typescript", "rust", "go", "c", "sql")

    lines_out: list[list[tuple[str, str]]] = []
    state: str | None = None  # '"""' | "'''" | '/*'

    for line in raw.split("\n"):
        if state is not None:
            end_tok = "*/" if state == "/*" else state
            end_idx = line.find(end_tok)
            tok_kind = "comment" if state == "/*" else "string"
            if end_idx == -1:
                lines_out.append([(tok_kind, line)])
                continue
            head = line[: end_idx + len(end_tok)]
            tail = line[end_idx + len(end_tok) :]
            state = None
            row = [(tok_kind, head)]
            if tail:
                row.extend(_tokenize_single_line(tail, lang_key, kws, is_sql))
            lines_out.append(row)
            continue

        # 检测本行是否开启跨行三引号或 /* 块注释
        entered = False
        if has_triple:
            for tq in ('"""', "'''"):
                p0 = line.find(tq)
                if p0 != -1:
                    p1 = line.find(tq, p0 + 3)
                    if p1 == -1:
                        row = _tokenize_single_line(line[:p0], lang_key, kws, is_sql) if p0 > 0 else []
                        row.append(("string", line[p0:]))
                        lines_out.append(row)
                        state = tq
                        entered = True
                        break
        if entered:
            continue
        if has_block_comment:
            p0 = line.find("/*")
            if p0 != -1:
                p1 = line.find("*/", p0 + 2)
                if p1 == -1:
                    row = _tokenize_single_line(line[:p0], lang_key, kws, is_sql) if p0 > 0 else []
                    row.append(("comment", line[p0:]))
                    lines_out.append(row)
                    state = "/*"
                    continue

        lines_out.append(_tokenize_single_line(line, lang_key, kws, is_sql))
    return lines_out or [[("plain", "")]]


def _parse_hl_lines(raw: Any) -> set[int]:
    return {int(n) for n in (raw or ()) if isinstance(n, int) and not isinstance(n, bool) and n > 0}


def render_code_html(
    code: str,
    *,
    language: str = "python",
    title: str = "",
    polarity: str = "dark",
    highlight_lines: list[int] | None = None,
) -> str:
    """将源码渲染为离线网页零外链、严格 XSS 转义的高亮代码块。"""
    theme = _SYNTAX_DARK if str(polarity).lower() == "dark" else _SYNTAX_LIGHT
    hl_set = _parse_hl_lines(highlight_lines)
    lines = tokenize_code(code, language)
    rows_html: list[str] = []
    for idx, toks in enumerate(lines, start=1):
        bg_style = f"background:#{theme['hl_row']};" if idx in hl_set else ""
        spans = "".join(f'<span style="color:#{theme.get(k, theme["plain"])};">{html_escape(t)}</span>' for k, t in toks)
        rows_html.append(
            f'<div style="display:flex;padding:1px 16px;{bg_style}">'
            f'<span style="min-width:2.4em;color:#{theme["lineno"]};user-select:none;">{idx}</span>'
            f'<span style="white-space:pre;">{spans or " "}</span></div>'
        )
    hdr = (
        f'<div style="display:flex;justify-content:space-between;padding:8px 16px;'
        f'border-bottom:1px solid #{theme["border"]};font-size:14px;color:#{theme["lineno"]};">'
        f'<span>{html_escape(_clean_xml_text(title or language))}</span><span>{html_escape(_clean_xml_text(language).upper())}</span></div>'
    )
    return (
        f'<div class="yf-code-block" style="background:#{theme["bg"]};border:1px solid #{theme["border"]};'
        f'border-radius:10px;font-family:\'Cascadia Code\',Consolas,monospace;font-size:24px;line-height:1.45;overflow:hidden;">'
        f'{hdr}<div style="padding:10px 0;">{"".join(rows_html)}</div></div>'
    )


def _clear_shape_shadow(shape: Any) -> None:
    from lxml import etree

    shape.shadow.inherit = False
    style = shape._element.find(f"{{{_NS_P}}}style")
    if style is not None:
        eff_ref = style.find(f"{{{_NS_A}}}effectRef")
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    sp_pr = shape._element.spPr
    old_eff = sp_pr.find(f"{{{_NS_A}}}effectLst")
    if old_eff is not None:
        sp_pr.remove(old_eff)
    etree.SubElement(sp_pr, f"{{{_NS_A}}}effectLst")


def add_native_code_block(
    slide: Any,
    spec: dict[str, Any],
    px: float,
    py: float,
    *,
    palette: dict[str, Any] | None = None,
) -> list[Any]:
    """向幻灯片写入 100% 原生可编辑、可复制的多 Run 语法高亮代码块（清阴影 + 可选标题栏）。"""
    from lxml import etree
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR
    from pptx.oxml.ns import qn
    from pptx.util import Pt

    box = spec.get("box")
    if not isinstance(box, (list, tuple)) or len(box) != 4:
        raise ValueError(f"代码块 {spec.get('id') or ''} 缺少合法 box 坐标。")
    x, y, w, h = [float(v) for v in box]
    pol = str(spec.get("polarity") or (palette or {}).get("polarity") or "dark").lower()
    theme = _SYNTAX_DARK if pol == "dark" else _SYNTAX_LIGHT
    lang = _clean_xml_text(spec.get("language") or "python")
    title = _clean_xml_text(spec.get("title") or "").strip()
    code = _clean_xml_text(spec.get("code") or "")
    hl_set = _parse_hl_lines(spec.get("highlight_lines"))
    cid = _clean_xml_text(spec.get("id") or "code")
    font_pt = max(14.0, float(spec.get("font_pt") or 14.0))
    created: list[Any] = []

    bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, round(x * px), round(y * py), max(1, round(w * px)), max(1, round(h * py)))
    bg.name = f"code-{cid}-bg"
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor.from_string(theme["bg"])
    bg.line.color.rgb = RGBColor.from_string(theme["border"])
    bg.line.width = Pt(1.0)
    _clear_shape_shadow(bg)
    created.append(bg)

    code_top = y + 14.0
    if title:
        hdr = slide.shapes.add_textbox(round((x + 18) * px), round((y + 8) * py), max(1, round((w - 36) * px)), max(1, round(30 * py)))
        hdr.name = f"code-{cid}-title"
        hp = hdr.text_frame.paragraphs[0]
        hr = hp.add_run()
        hr.text = f"{title}  [{lang.upper()}]"
        hr.font.name = "Consolas"
        hr.font.size = Pt(14.0)
        hr.font.color.rgb = RGBColor.from_string(theme["lineno"])
        created.append(hdr)
        code_top = y + 42.0

    lines = tokenize_code(code, lang)
    tb = slide.shapes.add_textbox(
        round((x + 18) * px), round(code_top * py),
        max(1, round((w - 36) * px)), max(1, round(max(40.0, (y + h) - code_top - 12.0) * py)),
    )
    tb.name = f"code-{cid}-text"
    tf = tb.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    for idx, toks in enumerate(lines, start=1):
        p = tf.paragraphs[0] if idx == 1 else tf.add_paragraph()
        p.line_spacing = Pt(round(font_pt * 1.42, 1))
        r_no = p.add_run()
        marker = "▸ " if idx in hl_set else "  "
        r_no.text = f"{marker}{idx:2d}  "
        r_no.font.name = "Consolas"
        r_no.font.size = Pt(font_pt)
        r_no.font.color.rgb = RGBColor.from_string(theme["keyword"] if idx in hl_set else theme["lineno"])
        for kind, txt in toks:
            if not txt:
                continue
            r = p.add_run()
            r.text = txt
            r.font.name = "Consolas"
            r.font.size = Pt(font_pt)
            r.font.bold = (kind == "keyword") or (idx in hl_set)
            r.font.color.rgb = RGBColor.from_string(theme.get(kind, theme["plain"]))
            rpr = r._r.get_or_add_rPr()
            ea = rpr.find(qn("a:ea"))
            if ea is None:
                ea = etree.SubElement(rpr, qn("a:ea"))
            ea.set("typeface", "Microsoft YaHei")
    created.append(tb)
    return created


# ---------------------------------------------------------------------------
# 离线网页 [data-yf-math] / [data-yf-code] 槽位 HTML 预览注入器（纯标准库）
# ---------------------------------------------------------------------------

class _MathCodeSlots(HTMLParser):
    VOID = {"area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}

    def __init__(self, source: str):
        super().__init__(convert_charrefs=False)
        self.lines = [0]
        for line in source.splitlines(keepends=True):
            self.lines.append(self.lines[-1] + len(line))
        self.count = 0
        self.stack: list[list[Any]] = []
        self.slots: list[tuple[int, str, str, int, int, bool, str]] = []

    def _source_pos(self) -> int:
        line, col = self.getpos()
        return self.lines[line - 1] + col

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        info = dict(attrs)
        for attr, kind in (("data-yf-math", "math"), ("data-yf-code", "code")):
            if attr in info:
                pos = self._source_pos()
                raw = self.get_starttag_text() or ""
                self.slots.append((self.count, kind, str(info.get(attr) or "").strip(), pos, pos + len(raw), True, tag))

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        info = dict(attrs)
        classes = (info.get("class") or "").split()
        is_slide = bool(info.get("data-slide") or "slide" in classes)
        if is_slide:
            self.count += 1
        start = self._source_pos() + len(self.get_starttag_text() or "")
        tracked = None
        if "data-yf-math" in info:
            tracked = (self.count, "math", str(info.get("data-yf-math") or "").strip(), start, tag)
        elif "data-yf-code" in info:
            tracked = (self.count, "code", str(info.get("data-yf-code") or "").strip(), start, tag)
        if tag in self.VOID:
            return
        self.stack.append([tag, is_slide, tracked])

    def handle_endtag(self, tag: str) -> None:
        for idx in range(len(self.stack) - 1, -1, -1):
            if self.stack[idx][0] == tag:
                item = self.stack[idx][2]
                del self.stack[idx:]
                if item:
                    self.slots.append((item[0], item[1], item[2], item[3], self._source_pos(), False, item[4]))
                return


def prepare_math_code_blocks(
    source: str,
    meta: dict[str, Any],
    *,
    palette: dict[str, Any] | None = None,
    slide_palettes: dict[int, dict[str, Any]] | None = None,
) -> tuple[str, set[str]]:
    """向离线网页中空的 [data-yf-math] / [data-yf-code] 容器注入安全 HTML 预览。"""
    specs: dict[tuple[str, str], dict[str, Any]] = {}
    pages: dict[tuple[str, str], int] = {}
    for page, slide in enumerate(meta.get("slides") or [], 1):
        for kind, key in (("math", "math_blocks"), ("code", "code_blocks")):
            for sp in slide.get(key) or []:
                bid = str(sp.get("id") or "").strip()
                if not bid:
                    raise ValueError(f"第 {page} 页 {key} 条目缺少 id。")
                if (kind, bid) in specs:
                    raise ValueError(f"{key} id 重复：{bid}")
                specs[(kind, bid)] = sp
                pages[(kind, bid)] = page
    if not specs and ("data-yf-math" not in source.lower() and "data-yf-code" not in source.lower()):
        return source, set()

    pol = str((palette or {}).get("polarity") or "dark")
    parser = _MathCodeSlots(source)
    parser.feed(source)
    parser.close()
    found: set[str] = set()
    changes: list[tuple[int, int, str]] = []
    for page, kind, bid, left, right, is_self_closing, tag in sorted(parser.slots, key=lambda s: s[3]):
        page = page or (1 if not parser.count and len(meta.get("slides") or []) == 1 else 0)
        key = (kind, bid)
        if f"{kind}:{bid}" in found or pages.get(key) != page:
            raise ValueError(f"第 {page} 页 {kind} 块 {bid} 重复、错页或未在清单登记。")
        found.add(f"{kind}:{bid}")
        sp = specs[key]
        page_pal = (slide_palettes or {}).get(page) or palette
        page_pol = str((page_pal or {}).get("polarity") or pol)
        if kind == "math":
            rendered = render_math_html(str(sp.get("latex") or ""), caption=str(sp.get("caption") or ""))
        else:
            rendered = render_code_html(
                str(sp.get("code") or ""),
                language=str(sp.get("language") or "python"),
                title=str(sp.get("title") or ""),
                polarity=str(sp.get("polarity") or page_pol),
                highlight_lines=sp.get("highlight_lines"),
            )
        if is_self_closing:
            open_tag = re.sub(r"\s*/\s*>$", ">", source[left:right])
            changes.append((left, right, f"{open_tag}{rendered}</{tag}>"))
        else:
            body = source[left:right]
            if not re.sub(r"<!--.*?-->", "", body, flags=re.S).strip():
                changes.append((left, right, rendered))
    if not changes:
        return source, found
    chunks: list[str] = []
    start = 0
    for a, b, val in changes:
        chunks.extend((source[start:a], val))
        start = b
    chunks.append(source[start:])
    return "".join(chunks), found
