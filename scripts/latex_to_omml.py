r"""
Lightweight pure-Python LaTeX math -> Word OMML (<m:oMath>) converter.

Supports common thesis mathematics without requiring Pandoc or external binaries:
- Fractions (\frac, \dfrac, \tfrac)
- Square / n-th roots (\sqrt{x}, \sqrt[n]{x})
- Subscripts and superscripts (_, ^, combined _ and ^)
- N-ary operators (\sum, \prod, \int, \iint, \oint, \bigcup, \bigcap) with limits
- Delimiters (\left( ... \right), \left[ ... \right], \left\{ ... \right\}, \left| ... \right|)
- Accents (\hat, \bar, \tilde, \vec, \dot, \ddot, \overline)
- Font commands (\mathrm, \text, \mathbf, \boldsymbol, \mathcal, \mathbb, \operatorname)
- Greek letters, relations, arrows, and standard operators
"""

from __future__ import annotations

import re
from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

def _m(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"

def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


SYMBOLS = {
    # Lowercase Greek
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ",
    "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ", "varphi": "φ",
    "chi": "χ", "psi": "ψ", "omega": "ω",
    # Uppercase Greek
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    # Operators & relations
    "times": "×", "cdot": "·", "cdots": "⋯", "ldots": "…", "dots": "…",
    "vdots": "⋮", "ddots": "⋱", "pm": "±", "mp": "∓", "div": "÷", "ast": "∗",
    "star": "⋆", "circ": "∘", "bullet": "•", "oplus": "⊕", "otimes": "⊗",
    "odot": "⊙", "approx": "≈", "sim": "∼", "simeq": "≃", "equiv": "≡",
    "cong": "≅", "neq": "≠", "ne": "≠", "leq": "≤", "le": "≤", "geq": "≥",
    "ge": "≥", "ll": "≪", "gg": "≫", "propto": "∝", "in": "∈", "notin": "∉",
    "ni": "∋", "subset": "⊂", "subseteq": "⊆", "supset": "⊃", "supseteq": "⊇",
    "cup": "∪", "cap": "∩", "setminus": "∖", "emptyset": "∅", "varnothing": "∅",
    "forall": "∀", "exists": "∃", "nabla": "∇", "partial": "∂", "infty": "∞",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "mapsto": "↦",
    "implies": "⟹", "iff": "⟺", "perp": "⊥", "parallel": "∥", "angle": "∠",
    "prime": "′", "ell": "ℓ", "hbar": "ℏ", "Re": "ℜ", "Im": "ℑ",
    "langle": "⟨", "rangle": "⟩", "lceil": "⌈", "rceil": "⌉", "lfloor": "⌊",
    "rfloor": "⌋", "mid": "|", "Vert": "‖", "|": "‖",
    # Spacing
    ",": "\u2009", ";": "\u2005", ":": "\u2005", "!": "", "quad": "\u2001", "qquad": "\u2001\u2001",
    " ": " ",
}

NARY_OPS = {
    "sum": "∑",
    "prod": "∏",
    "coprod": "∐",
    "int": "∫",
    "iint": "∬",
    "iiint": "∭",
    "oint": "∮",
    "bigcup": "⋃",
    "bigcap": "⋂",
    "bigoplus": "⨁",
    "bigotimes": "⨂",
}

FUNCTIONS = {
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
    "sinh", "cosh", "tanh", "log", "ln", "lg", "exp", "lim", "limsup", "liminf",
    "sup", "inf", "max", "min", "arg", "det", "dim", "gcd", "hom", "ker",
    "deg", "Pr", "softmax", "sigmoid", "ReLU",
}

ACCENTS = {
    "hat": "\u0302",
    "widehat": "\u0302",
    "bar": "\u0304",
    "overline": "\u0304",
    "tilde": "\u0303",
    "widetilde": "\u0303",
    "vec": "\u20D7",
    "dot": "\u0307",
    "ddot": "\u0308",
    "check": "\u030C",
    "acute": "\u0301",
    "grave": "\u0300",
}

MATHCAL_MAP = {
    "A": "𝒜", "B": "ℬ", "C": "𝒞", "D": "𝒟", "E": "ℰ", "F": "ℱ", "G": "𝒢",
    "H": "ℋ", "I": "ℐ", "J": "𝒥", "K": "𝒦", "L": "ℒ", "M": "ℳ", "N": "𝒩",
    "O": "𝒪", "P": "𝒫", "Q": "𝒬", "R": "ℛ", "S": "𝒮", "T": "𝒯", "U": "𝒰",
    "V": "𝒱", "W": "𝒲", "X": "𝒳", "Y": "𝒴", "Z": "𝒵",
}

MATHBB_MAP = {
    "C": "ℂ", "H": "ℍ", "N": "ℕ", "P": "ℙ", "Q": "ℚ", "R": "ℝ", "Z": "ℤ", "E": "𝔼",
}

TOKEN_RE = re.compile(
    r"\\([a-zA-Z]+|[^a-zA-Z\s])|([\{\}\[\]\(\)\^_&'])|(\s+)|([^\\\{\}\[\]\(\)\^_&'\s])"
)


def _tokenize(latex: str) -> list[tuple[str, str]]:
    tokens: list[tuple[str, str]] = []
    for m in TOKEN_RE.finditer(latex):
        if m.group(1) is not None:
            tokens.append(("CMD", m.group(1)))
        elif m.group(2) is not None:
            tokens.append(("SYM", m.group(2)))
        elif m.group(3) is not None:
            continue  # ignore whitespace in math mode
        elif m.group(4) is not None:
            tokens.append(("CHAR", m.group(4)))
    return tokens


def _make_run(text: str, normal: bool = False, bold: bool = False) -> etree._Element:
    r = etree.Element(_m("r"))
    rPr = etree.SubElement(r, _m("rPr"))
    if normal and bold:
        sty = etree.SubElement(rPr, _m("sty"))
        sty.set(_m("val"), "b")
    elif normal:
        sty = etree.SubElement(rPr, _m("sty"))
        sty.set(_m("val"), "p")
    elif bold:
        sty = etree.SubElement(rPr, _m("sty"))
        sty.set(_m("val"), "bi")
    wrPr = etree.SubElement(r, _w("rPr"))
    rFonts = etree.SubElement(wrPr, _w("rFonts"))
    rFonts.set(_w("ascii"), "Cambria Math")
    rFonts.set(_w("hAnsi"), "Cambria Math")
    t = etree.SubElement(r, _m("t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


class _Parser:
    def __init__(self, tokens: list[tuple[str, str]]):
        self.tokens = tokens
        self.pos = 0

    def peek(self) -> tuple[str, str] | None:
        if self.pos < len(self.tokens):
            return self.tokens[self.pos]
        return None

    def next(self) -> tuple[str, str] | None:
        tok = self.peek()
        if tok is not None:
            self.pos += 1
        return tok

    def parse_seq(self, stop_syms: set[str] | None = None, stop_cmds: set[str] | None = None) -> list[etree._Element]:
        elems: list[etree._Element] = []
        while self.pos < len(self.tokens):
            tok = self.peek()
            assert tok is not None
            kind, val = tok
            if stop_syms and kind == "SYM" and val in stop_syms:
                break
            if stop_cmds and kind == "CMD" and val in stop_cmds:
                break
            node = self.parse_atom_with_scripts()
            if node is not None:
                elems.append(node)
        return elems

    def parse_group(self) -> list[etree._Element]:
        tok = self.peek()
        if tok == ("SYM", "{"):
            self.next()
            elems = self.parse_seq(stop_syms={"}"})
            if self.peek() == ("SYM", "}"):
                self.next()
            return elems
        node = self.parse_atom()
        return [node] if node is not None else []

    def parse_raw_group_text(self) -> str:
        tok = self.peek()
        if tok == ("SYM", "{"):
            self.next()
            depth = 1
            out: list[str] = []
            while self.pos < len(self.tokens) and depth > 0:
                k, v = self.next()  # type: ignore[misc]
                if k == "SYM" and v == "{":
                    depth += 1
                elif k == "SYM" and v == "}":
                    depth -= 1
                    if depth == 0:
                        break
                elif k == "CMD":
                    out.append(SYMBOLS.get(v, v))
                else:
                    out.append(v)
            return "".join(out)
        tok2 = self.next()
        if tok2 is None:
            return ""
        return SYMBOLS.get(tok2[1], tok2[1]) if tok2[0] == "CMD" else tok2[1]

    def parse_atom_with_scripts(self) -> etree._Element | None:
        base = self.parse_atom()
        if base is None:
            return None

        # Handle N-ary operators (\sum, \int, etc.) specially
        if base.tag == "_NARY_PLACEHOLDER_":
            op_char = base.attrib["chr"]
            sub_nodes: list[etree._Element] | None = None
            sup_nodes: list[etree._Element] | None = None
            while self.peek() in {("SYM", "_"), ("SYM", "^"), ("CMD", "limits"), ("CMD", "nolimits")}:
                t = self.next()
                if t == ("SYM", "_"):
                    sub_nodes = self.parse_group()
                elif t == ("SYM", "^"):
                    sup_nodes = self.parse_group()
            # Operand: next atom_with_scripts (or empty)
            nary = etree.Element(_m("nary"))
            naryPr = etree.SubElement(nary, _m("naryPr"))
            ch = etree.SubElement(naryPr, _m("chr"))
            ch.set(_m("val"), op_char)
            limLoc = etree.SubElement(naryPr, _m("limLoc"))
            limLoc.set(_m("val"), "undOvr" if op_char != "∫" else "subSup")
            if sub_nodes is None:
                etree.SubElement(naryPr, _m("subHide")).set(_m("val"), "1")
            if sup_nodes is None:
                etree.SubElement(naryPr, _m("supHide")).set(_m("val"), "1")
            sub_el = etree.SubElement(nary, _m("sub"))
            for n in (sub_nodes or []):
                sub_el.append(n)
            sup_el = etree.SubElement(nary, _m("sup"))
            for n in (sup_nodes or []):
                sup_el.append(n)
            e_el = etree.SubElement(nary, _m("e"))
            # Attach following atom if available and not a binary op
            nxt = self.peek()
            if nxt is not None and not (nxt[0] == "SYM" and nxt[1] in {"}", ")", "]"}):
                operand = self.parse_atom_with_scripts()
                if operand is not None:
                    e_el.append(operand)
            return nary

        # Collect prime (') and _ / ^ scripts
        sub_nodes = None
        sup_nodes = None
        primes = ""
        while self.peek() is not None:
            tok = self.peek()
            if tok == ("SYM", "'"):
                self.next()
                primes += "′"
            elif tok == ("SYM", "_"):
                self.next()
                sub_nodes = self.parse_group()
            elif tok == ("SYM", "^"):
                self.next()
                sup_nodes = self.parse_group()
            else:
                break

        if primes:
            if sup_nodes is None:
                sup_nodes = [_make_run(primes, normal=True)]
            else:
                sup_nodes = [_make_run(primes, normal=True)] + sup_nodes

        if sub_nodes is not None and sup_nodes is not None:
            el = etree.Element(_m("sSubSup"))
            e = etree.SubElement(el, _m("e"))
            e.append(base)
            s = etree.SubElement(el, _m("sub"))
            for n in sub_nodes:
                s.append(n)
            p = etree.SubElement(el, _m("sup"))
            for n in sup_nodes:
                p.append(n)
            return el
        if sub_nodes is not None:
            el = etree.Element(_m("sSub"))
            e = etree.SubElement(el, _m("e"))
            e.append(base)
            s = etree.SubElement(el, _m("sub"))
            for n in sub_nodes:
                s.append(n)
            return el
        if sup_nodes is not None:
            el = etree.Element(_m("sSup"))
            e = etree.SubElement(el, _m("e"))
            e.append(base)
            p = etree.SubElement(el, _m("sup"))
            for n in sup_nodes:
                p.append(n)
            return el
        return base

    def parse_atom(self) -> etree._Element | None:
        tok = self.next()
        if tok is None:
            return None
        kind, val = tok

        if kind == "SYM":
            if val == "{":
                elems = self.parse_seq(stop_syms={"}"})
                if self.peek() == ("SYM", "}"):
                    self.next()
                if len(elems) == 1:
                    return elems[0]
                box = etree.Element(_m("box"))
                e = etree.SubElement(box, _m("e"))
                for n in elems:
                    e.append(n)
                return box
            if val in {"(", ")", "[", "]"}:
                return _make_run(val, normal=True)
            if val == "'":
                return _make_run("′", normal=True)
            return _make_run(val, normal=True)

        if kind == "CHAR":
            is_num_or_op = not val.isalpha()
            return _make_run(val, normal=is_num_or_op)

        # kind == "CMD"
        if val in {"frac", "dfrac", "tfrac"}:
            num = self.parse_group()
            den = self.parse_group()
            f = etree.Element(_m("f"))
            num_el = etree.SubElement(f, _m("num"))
            for n in num:
                num_el.append(n)
            den_el = etree.SubElement(f, _m("den"))
            for n in den:
                den_el.append(n)
            return f

        if val == "sqrt":
            deg_nodes: list[etree._Element] | None = None
            if self.peek() == ("SYM", "["):
                self.next()
                deg_nodes = self.parse_seq(stop_syms={"]"})
                if self.peek() == ("SYM", "]"):
                    self.next()
            body = self.parse_group()
            rad = etree.Element(_m("rad"))
            radPr = etree.SubElement(rad, _m("radPr"))
            if deg_nodes is None:
                etree.SubElement(radPr, _m("degHide")).set(_m("val"), "1")
            deg_el = etree.SubElement(rad, _m("deg"))
            for n in (deg_nodes or []):
                deg_el.append(n)
            e_el = etree.SubElement(rad, _m("e"))
            for n in body:
                e_el.append(n)
            return rad

        if val in NARY_OPS:
            ph = etree.Element("_NARY_PLACEHOLDER_")
            ph.set("chr", NARY_OPS[val])
            return ph

        if val == "left":
            beg_tok = self.next()
            beg_chr = self._delim_char(beg_tok)
            inner = self.parse_seq(stop_cmds={"right"})
            end_chr = ""
            if self.peek() == ("CMD", "right"):
                self.next()
                end_tok = self.next()
                end_chr = self._delim_char(end_tok)
            d = etree.Element(_m("d"))
            dPr = etree.SubElement(d, _m("dPr"))
            etree.SubElement(dPr, _m("begChr")).set(_m("val"), beg_chr)
            etree.SubElement(dPr, _m("endChr")).set(_m("val"), end_chr)
            e_el = etree.SubElement(d, _m("e"))
            for n in inner:
                e_el.append(n)
            return d

        if val in {"big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr", "limits", "nolimits", "displaystyle"}:
            return self.parse_atom()

        if val in ACCENTS:
            inner = self.parse_group()
            acc = etree.Element(_m("acc"))
            accPr = etree.SubElement(acc, _m("accPr"))
            etree.SubElement(accPr, _m("chr")).set(_m("val"), ACCENTS[val])
            e_el = etree.SubElement(acc, _m("e"))
            for n in inner:
                e_el.append(n)
            return acc

        if val in {"mathrm", "text", "textrm", "operatorname", "mbox"}:
            txt = self.parse_raw_group_text()
            return _make_run(txt, normal=True)

        if val in {"mathbf", "textbf", "bm", "boldsymbol"}:
            txt = self.parse_raw_group_text()
            return _make_run(txt, normal=(val in {"mathbf", "textbf"}), bold=True)

        if val == "mathcal":
            txt = self.parse_raw_group_text()
            mapped = "".join(MATHCAL_MAP.get(c, c) for c in txt)
            return _make_run(mapped, normal=True)

        if val == "mathbb":
            txt = self.parse_raw_group_text()
            mapped = "".join(MATHBB_MAP.get(c, c) for c in txt)
            return _make_run(mapped, normal=True)

        if val in FUNCTIONS:
            return _make_run(val, normal=True)

        if val in SYMBOLS:
            return _make_run(SYMBOLS[val], normal=True)

        if val in {"{", "}"}:
            return _make_run(val, normal=True)

        return _make_run(val, normal=True)

    @staticmethod
    def _delim_char(tok: tuple[str, str] | None) -> str:
        if tok is None:
            return ""
        kind, val = tok
        if val == ".":
            return ""
        if kind == "CMD":
            return SYMBOLS.get(val, val)
        return val


def latex_to_omml(latex: str) -> etree._Element:
    """Convert a LaTeX math expression string to an <m:oMath> lxml element."""
    cleaned = latex.strip()
    # Strip \label{...} or \tag{...} inside display equations
    cleaned = re.sub(r"\\label\{[^}]*\}", "", cleaned)
    cleaned = re.sub(r"\\tag\{[^}]*\}", "", cleaned)
    tokens = _tokenize(cleaned)
    parser = _Parser(tokens)
    nodes = parser.parse_seq()
    omath = etree.Element(_m("oMath"))
    for n in nodes:
        omath.append(n)
    return omath
